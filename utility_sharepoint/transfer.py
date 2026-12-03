"""Upload and download logic: file selection, conflict handling, and transfer summaries."""

from __future__ import annotations

import fnmatch
import logging
import os
import tempfile
from dataclasses import dataclass, field
from datetime import datetime, timezone
from pathlib import Path
from typing import TYPE_CHECKING, Any

from utility_sharepoint.client import DriveItem, SharePointError, join_path, not_found_message

if TYPE_CHECKING:
    from collections.abc import Iterator, Mapping, Sequence

    from utility_sharepoint.client import GraphClient

logger = logging.getLogger("sharepoint")

# Graph upload session chunks must be a multiple of 320 KiB.
UPLOAD_CHUNK_MULTIPLE = 320 * 1024
# Files up to this size are uploaded in one request; larger ones through an upload session.
SIMPLE_UPLOAD_LIMIT = 4 * 1024 * 1024
GLOB_CHARACTERS = frozenset("*?[")


@dataclass
class TransferSummary:
    """Counts reported at the end of a transfer."""

    transferred: int = 0
    skipped: int = 0
    bytes: int = 0
    files: list[str] = field(default_factory=list)

    def log(self, verb: str, *, dry_run: bool) -> None:
        """Log the totals.

        Args:
            verb: What happened to each file, e.g. `Downloaded`.
            dry_run: Whether nothing was actually transferred.
        """
        prefix = "Dry run: would have " + verb.lower() if dry_run else verb
        logger.info(
            "%s %d file(s), %d byte(s); skipped %d file(s)",
            prefix,
            self.transferred,
            self.bytes,
            self.skipped,
        )


def chunk_size_bytes(config: Mapping[str, Any]) -> int:
    """Return the configured chunk size in bytes, rounded down to a multiple of 320 KiB.

    Args:
        config: The utility config.

    Returns:
        The chunk size in bytes, at least 320 KiB.
    """
    requested = int(config["chunk_size_mb"]) * 1024 * 1024
    return max(UPLOAD_CHUNK_MULTIPLE, requested - requested % UPLOAD_CHUNK_MULTIPLE)


def is_selected(relative_path: str, config: Mapping[str, Any]) -> bool:
    """Check a file against `include_patterns` and `exclude_patterns`.

    Each pattern is matched, case-insensitively, against both the file name and the path
    relative to the folder being transferred, so `*.csv` matches at any depth and
    `exports/*.csv` matches only inside `exports`.

    Args:
        relative_path: The `/`-separated path relative to the folder being transferred.
        config: The utility config.

    Returns:
        Whether the file should be transferred.
    """
    candidates = {relative_path.casefold(), relative_path.rsplit("/", 1)[-1].casefold()}

    def matches(patterns: Sequence[str]) -> bool:
        return any(fnmatch.fnmatchcase(c, p.casefold()) for c in candidates for p in patterns)

    include = config.get("include_patterns") or []
    exclude = config.get("exclude_patterns") or []
    return (not include or matches(include)) and not matches(exclude)


def parse_timestamp(value: str) -> datetime:
    """Parse an ISO 8601 date or date-time. Values without a time zone are taken as UTC.

    Args:
        value: The value to parse, e.g. `2026-01-31` or `2026-01-31T09:00:00Z`.

    Returns:
        A timezone-aware datetime.
    """
    parsed = datetime.fromisoformat(value.replace("Z", "+00:00"))
    return parsed if parsed.tzinfo else parsed.replace(tzinfo=timezone.utc)


def rename_target(path: Path) -> Path:
    """Return the first free name of the form `name (1).ext`, `name (2).ext`, ...

    Args:
        path: The path that is already taken.

    Returns:
        A path that does not exist yet.
    """
    counter = 1
    while True:
        candidate = path.with_name(f"{path.stem} ({counter}){path.suffix}")
        if not candidate.exists():
            return candidate
        counter += 1


def check_destinations(
    pairs: Sequence[tuple[str, str]], config: Mapping[str, Any], *, ignore_case: bool
) -> None:
    """Stop before transferring anything when two source files share a destination.

    This happens when `preserve_folder_structure` is false and files in different sub-folders
    have the same name. With `replace` (or `fail`), the second file would overwrite (or stop
    the run after) the first one, and `delete_source_after_transfer` would then have deleted
    both sources, losing the first file. `rename` and `skip` handle a repeated destination
    like any other existing file, so they are let through.

    Args:
        pairs: Each source file and its destination, in transfer order.
        config: The utility config.
        ignore_case: Whether destinations differing only in case are the same file, as they
            are in SharePoint.

    Raises:
        SharePointError: If two sources share a destination and `conflict_behavior` is
            `replace` or `fail`.
    """
    if config["conflict_behavior"] not in {"replace", "fail"}:
        return
    seen: dict[str, str] = {}
    clashes: list[str] = []
    for source, destination in pairs:
        key = destination.casefold() if ignore_case else destination
        if key in seen:
            clashes.append(f"'{seen[key]}' and '{source}' -> '{destination}'")
        else:
            seen[key] = source
    if clashes:
        msg = (
            "Several files would be written to the same destination, so one would overwrite "
            f"another: {'; '.join(clashes)}. Nothing was transferred. Turn on "
            "`preserve_folder_structure`, or set `conflict_behavior` to `rename` or `skip`"
        )
        raise SharePointError(msg)


def _finish(
    summary: TransferSummary,
    verb: str,
    config: Mapping[str, Any],
    *,
    found: int,
) -> TransferSummary:
    """Log the summary and enforce `fail_on_no_files`."""
    summary.log(verb, dry_run=config["dry_run"])
    if found == 0:
        message = "No files matched the configured path and patterns"
        if config["fail_on_no_files"]:
            raise SharePointError(message)
        logger.warning(message)
    return summary


def _umask() -> int:
    """Return the process umask, which can only be read by setting it."""
    mask = os.umask(0)
    os.umask(mask)
    return mask


# Download


def _remote_files(
    client: GraphClient, config: Mapping[str, Any]
) -> Iterator[tuple[DriveItem, str]]:
    """Yield each remote file to download with its path relative to `remote_path`."""
    remote_path = config["remote_path"]
    root = client.get_item(remote_path)
    if root is None:
        raise SharePointError(not_found_message(client, remote_path))

    if not root.is_folder:
        # A single file named explicitly is downloaded without applying the patterns.
        yield root, root.name
        return

    modified_since = config.get("modified_since")
    cutoff = parse_timestamp(modified_since) if modified_since else None
    for item in client.walk(root, recursive=config["recursive"]):
        if item.is_folder:
            continue
        relative = item.path.removeprefix(root.path).strip("/")
        if not is_selected(relative, config):
            continue
        if cutoff and item.last_modified and parse_timestamp(item.last_modified) < cutoff:
            logger.debug("Skipping '%s': not modified since %s", item.path, modified_since)
            continue
        yield item, relative


def download(client: GraphClient, config: Mapping[str, Any]) -> TransferSummary:
    """Download the file or folder at `remote_path` into the `local_path` directory.

    Args:
        client: The Graph client.
        config: The validated utility config, with `local_path` set.

    Returns:
        The transfer summary.

    Raises:
        SharePointError: If `conflict_behavior` is `fail` and a local file already exists.
    """
    local_dir = Path(config["local_path"])
    conflict = config["conflict_behavior"]
    dry_run = config["dry_run"]
    chunk_size = chunk_size_bytes(config)
    summary = TransferSummary()
    found = 0

    files = [
        (item, local_dir / (relative if config["preserve_folder_structure"] else item.name))
        for item, relative in _remote_files(client, config)
    ]
    check_destinations(
        [(item.path, str(target)) for item, target in files], config, ignore_case=False
    )

    for item, planned_target in files:
        found += 1
        target = planned_target

        if target.exists():
            if conflict == "skip":
                logger.info("Skipping '%s': '%s' already exists", item.path, target)
                summary.skipped += 1
                continue
            if conflict == "fail":
                msg = f"'{target}' already exists and `conflict_behavior` is `fail`"
                raise SharePointError(msg)
            if conflict == "rename":
                target = rename_target(target)

        if dry_run:
            logger.info("Would download '%s' to '%s' (%d bytes)", item.path, target, item.size)
        else:
            logger.info("Downloading '%s' to '%s' (%d bytes)", item.path, target, item.size)
            target.parent.mkdir(parents=True, exist_ok=True)
            # Write to a temporary file first so that a failed download never leaves a
            # partial file at the target path.
            fd, tmp_name = tempfile.mkstemp(dir=target.parent, prefix=f".{target.name}.")
            try:
                with os.fdopen(fd, "wb") as fh:
                    for chunk in client.download(item, chunk_size):
                        fh.write(chunk)
                # mkstemp creates the file readable by the owner only; give the download
                # the same permissions as any other new file.
                Path(tmp_name).chmod(0o666 & ~_umask())
                Path(tmp_name).replace(target)
            except BaseException:
                Path(tmp_name).unlink(missing_ok=True)
                raise
            if config["delete_source_after_transfer"]:
                logger.info("Deleting '%s' from SharePoint (moved to the recycle bin)", item.path)
                client.delete(item)

        summary.transferred += 1
        summary.bytes += item.size
        summary.files.append(str(target))

    return _finish(summary, "Downloaded", config, found=found)


# Upload


def _glob_base(pattern: str) -> Path:
    """Return the directory part of a glob pattern before the first wildcard."""
    parts = Path(pattern).parts
    base: list[str] = []
    for part in parts:
        if GLOB_CHARACTERS & set(part):
            break
        base.append(part)
    return Path(*base) if base else Path()


def _local_files(config: Mapping[str, Any]) -> Iterator[tuple[Path, str]]:
    """Yield each local file to upload with its `/`-separated path relative to the source."""
    local_path = config["local_path"]

    if GLOB_CHARACTERS & set(local_path):
        base = _glob_base(local_path)
        for path in sorted(base.glob(Path(local_path).relative_to(base).as_posix())):
            if path.is_file():
                relative = path.relative_to(base).as_posix()
                if is_selected(relative, config):
                    yield path, relative
        return

    source = Path(local_path)
    if source.is_file():
        # A single file named explicitly is uploaded without applying the patterns.
        yield source, source.name
        return
    if not source.is_dir():
        msg = f"Local path '{local_path}' does not exist"
        raise SharePointError(msg)

    paths = source.rglob("*") if config["recursive"] else source.iterdir()
    for path in sorted(paths):
        if path.is_file():
            relative = path.relative_to(source).as_posix()
            if is_selected(relative, config):
                yield path, relative


def upload(client: GraphClient, config: Mapping[str, Any]) -> TransferSummary:
    """Upload the file, directory or glob at `local_path` into the `remote_path` folder.

    Args:
        client: The Graph client.
        config: The validated utility config, with `local_path` set.

    Returns:
        The transfer summary.
    """
    remote_root = config["remote_path"].strip("/")
    conflict = config["conflict_behavior"]
    dry_run = config["dry_run"]
    chunk_size = chunk_size_bytes(config)
    summary = TransferSummary()
    ready_folders: set[str] = set()
    found = 0

    files = [
        (
            path,
            join_path(remote_root, relative if config["preserve_folder_structure"] else path.name),
        )
        for path, relative in _local_files(config)
    ]
    # SharePoint file names are case-insensitive.
    check_destinations([(str(p), d) for p, d in files], config, ignore_case=True)

    for path, destination in files:
        found += 1
        folder = destination.rpartition("/")[0]
        size = path.stat().st_size

        if conflict == "skip" and client.get_item(destination) is not None:
            logger.info("Skipping '%s': '%s' already exists in SharePoint", path, destination)
            summary.skipped += 1
            continue

        if dry_run:
            logger.info("Would upload '%s' to '%s' (%d bytes)", path, destination, size)
        else:
            if folder not in ready_folders:
                client.ensure_folder(folder, create=config["create_missing_folders"])
                ready_folders.add(folder)
            logger.info("Uploading '%s' to '%s' (%d bytes)", path, destination, size)
            # Graph has no `skip`; the existence check above already handled it.
            graph_conflict = "fail" if conflict == "skip" else conflict
            if size <= SIMPLE_UPLOAD_LIMIT:
                item = client.upload_small(destination, path.read_bytes(), graph_conflict)
            else:
                item = client.upload_large(destination, path, size, graph_conflict, chunk_size)
            if item.path != destination:
                logger.info("Saved as '%s' because the name was taken", item.path)
            if config["delete_source_after_transfer"]:
                logger.info("Deleting local file '%s'", path)
                path.unlink()

        summary.transferred += 1
        summary.bytes += size
        summary.files.append(destination)

    return _finish(summary, "Uploaded", config, found=found)


# List


def list_items(client: GraphClient, config: Mapping[str, Any]) -> Iterator[DriveItem]:
    """Yield the item at `remote_path`, or the items inside it if it is a folder.

    Folders are always listed; files are filtered by `include_patterns` and
    `exclude_patterns`.

    Args:
        client: The Graph client.
        config: The validated utility config.

    Yields:
        Each item.

    Raises:
        SharePointError: If `remote_path` does not exist.
    """
    remote_path = config["remote_path"]
    root = client.get_item(remote_path)
    if root is None:
        raise SharePointError(not_found_message(client, remote_path))
    if not root.is_folder:
        yield root
        return
    for item in client.walk(root, recursive=config["recursive"]):
        relative = item.path.removeprefix(root.path).strip("/")
        if item.is_folder or is_selected(relative, config):
            yield item
