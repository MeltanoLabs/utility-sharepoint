"""Tests for downloading, uploading and listing against the fake library."""

from __future__ import annotations

from pathlib import Path
from typing import TYPE_CHECKING, Any

import pytest

from utility_sharepoint import transfer
from utility_sharepoint.client import SharePointError
from utility_sharepoint.utility import SharePointUtility

if TYPE_CHECKING:
    from collections.abc import Mapping

    from utility_sharepoint.client import GraphClient

    from .conftest import FakeGraph


def make(config: dict[str, Any], **overrides: Any) -> tuple[GraphClient, Mapping[str, Any]]:
    """Validate a config, filling in defaults, and build a client for it."""
    utility = SharePointUtility(config={**config, **overrides}, parse_env_config=False)
    return utility.client(), utility.config


def local_files(root: Path) -> dict[str, bytes]:
    """Every file under a local directory, by `/`-separated relative path."""
    return {
        p.relative_to(root).as_posix(): p.read_bytes()
        for p in sorted(root.rglob("*"))
        if p.is_file()
    }


# Download


def test_download_folder_top_level_only(graph: FakeGraph, config: dict[str, Any]) -> None:
    """A folder download takes only top-level files by default."""
    graph.add_file("Reports/a.csv", b"a")
    graph.add_file("Reports/b.xlsx", b"b")
    graph.add_file("Reports/2026/c.csv", b"c")

    summary = transfer.download(*make(config, remote_path="Reports"))

    assert local_files(Path(config["local_path"])) == {"a.csv": b"a", "b.xlsx": b"b"}
    assert (summary.transferred, summary.bytes) == (2, 2)


def test_download_recursive_preserves_folders(graph: FakeGraph, config: dict[str, Any]) -> None:
    """A recursive download recreates sub-folders locally."""
    graph.add_file("Reports/a.csv", b"a")
    graph.add_file("Reports/2026/01/c.csv", b"c")

    transfer.download(*make(config, remote_path="/Reports/", recursive=True))

    assert local_files(Path(config["local_path"])) == {"a.csv": b"a", "2026/01/c.csv": b"c"}


def test_download_recursive_flattened(graph: FakeGraph, config: dict[str, Any]) -> None:
    """Without `preserve_folder_structure`, files land in one directory."""
    graph.add_file("Reports/2026/c.csv", b"c")

    transfer.download(
        *make(config, remote_path="Reports", recursive=True, preserve_folder_structure=False)
    )

    assert local_files(Path(config["local_path"])) == {"c.csv": b"c"}


def test_download_patterns(graph: FakeGraph, config: dict[str, Any]) -> None:
    """Include and exclude patterns match names and relative paths, ignoring case."""
    graph.add_file("Reports/a.CSV")
    graph.add_file("Reports/~$a.csv")
    graph.add_file("Reports/b.pdf")
    graph.add_file("Reports/exports/c.csv")
    graph.add_file("Reports/other/d.csv")

    transfer.download(
        *make(
            config,
            remote_path="Reports",
            recursive=True,
            include_patterns=["*.csv"],
            exclude_patterns=["~$*", "other/*"],
        )
    )

    assert set(local_files(Path(config["local_path"]))) == {"a.CSV", "exports/c.csv"}


def test_download_single_file_ignores_patterns(graph: FakeGraph, config: dict[str, Any]) -> None:
    """A file named in `remote_path` is downloaded whatever the patterns."""
    graph.add_file("Reports/report.pdf", b"pdf")

    transfer.download(*make(config, remote_path="Reports/report.pdf", include_patterns=["*.csv"]))

    assert local_files(Path(config["local_path"])) == {"report.pdf": b"pdf"}


def test_download_modified_since(graph: FakeGraph, config: dict[str, Any]) -> None:
    """Files last modified before `modified_since` are skipped."""
    graph.add_file("old.csv", modified="2025-12-31T23:59:59Z")
    graph.add_file("new.csv", modified="2026-01-01T00:00:00Z")

    transfer.download(*make(config, modified_since="2026-01-01"))

    assert set(local_files(Path(config["local_path"]))) == {"new.csv"}


@pytest.mark.parametrize(
    ("behavior", "expected"),
    [
        ("replace", {"a.csv": b"new"}),
        ("skip", {"a.csv": b"old"}),
        ("rename", {"a.csv": b"old", "a (1).csv": b"new"}),
    ],
)
def test_download_conflicts(
    graph: FakeGraph,
    config: dict[str, Any],
    behavior: str,
    expected: dict[str, bytes],
) -> None:
    """An existing local file is replaced, kept, or kept alongside a renamed copy."""
    graph.add_file("a.csv", b"new")
    local = Path(config["local_path"])
    local.mkdir()
    (local / "a.csv").write_bytes(b"old")

    transfer.download(*make(config, conflict_behavior=behavior))

    assert local_files(local) == expected


def test_download_conflict_fail(graph: FakeGraph, config: dict[str, Any]) -> None:
    """With `fail`, an existing local file stops the download and is left alone."""
    graph.add_file("a.csv", b"new")
    local = Path(config["local_path"])
    local.mkdir()
    (local / "a.csv").write_bytes(b"old")

    with pytest.raises(SharePointError, match="already exists"):
        transfer.download(*make(config, conflict_behavior="fail"))
    assert (local / "a.csv").read_bytes() == b"old"


def test_download_delete_source(graph: FakeGraph, config: dict[str, Any]) -> None:
    """Downloaded files are deleted from SharePoint, leaving their folder."""
    graph.add_file("In/a.csv", b"a")

    transfer.download(*make(config, remote_path="In", delete_source_after_transfer=True))

    assert local_files(Path(config["local_path"])) == {"a.csv": b"a"}
    assert graph.files() == {}
    assert "In" in graph.items  # The folder itself stays


def test_download_dry_run_changes_nothing(graph: FakeGraph, config: dict[str, Any]) -> None:
    """A dry run writes no files and deletes nothing."""
    graph.add_file("a.csv")

    summary = transfer.download(*make(config, dry_run=True, delete_source_after_transfer=True))

    assert summary.transferred == 1
    assert not Path(config["local_path"]).exists()
    assert set(graph.files()) == {"a.csv"}
    assert graph.calls("DELETE") == []


def test_download_follows_pagination(graph: FakeGraph, config: dict[str, Any]) -> None:
    """Folder listings follow `@odata.nextLink` across pages."""
    graph.page_size = 2
    for n in range(5):
        graph.add_file(f"Many/{n}.csv")

    summary = transfer.download(*make(config, remote_path="Many"))

    assert summary.transferred == 5


def test_download_missing_path(graph: FakeGraph, config: dict[str, Any]) -> None:
    """A `remote_path` that does not exist fails with its name."""
    with pytest.raises(SharePointError, match="'Nope' does not exist"):
        transfer.download(*make(config, remote_path="Nope"))
    assert graph.calls("GET")


def test_download_path_starting_with_library_name(graph: FakeGraph, config: dict[str, Any]) -> None:
    """A `remote_path` that starts with the library's name fails with a hint to drop it."""
    graph.add_file("a.csv")

    with pytest.raises(SharePointError, match=r"leave its name out: use 'a\.csv'"):
        transfer.download(*make(config, remote_path="Documents/a.csv"))
    with pytest.raises(SharePointError, match="library 'Shared Documents'"):
        list(transfer.list_items(*make(config, remote_path="Shared Documents/a.csv")))
    with pytest.raises(SharePointError, match="empty `remote_path`"):
        transfer.download(*make(config, remote_path="Documents"))


def test_download_has_default_permissions(
    graph: FakeGraph, config: dict[str, Any], tmp_path: Path
) -> None:
    """A downloaded file gets the same permissions as any other new file."""
    graph.add_file("a.csv")
    reference = tmp_path / "reference"
    reference.touch()

    transfer.download(*make(config, remote_path="a.csv"))

    downloaded = Path(config["local_path"]) / "a.csv"
    assert downloaded.stat().st_mode == reference.stat().st_mode


def test_download_no_files(graph: FakeGraph, config: dict[str, Any]) -> None:
    """No matching files warns, or fails with `fail_on_no_files`."""
    graph.add_folder("Empty")

    assert transfer.download(*make(config, remote_path="Empty")).transferred == 0
    with pytest.raises(SharePointError, match="No files matched"):
        transfer.download(*make(config, remote_path="Empty", fail_on_no_files=True))


# Upload


def write(root: Path, files: dict[str, bytes]) -> None:
    """Create local files under a directory."""
    for name, content in files.items():
        path = root / name
        path.parent.mkdir(parents=True, exist_ok=True)
        path.write_bytes(content)


def test_upload_directory_creates_folders(graph: FakeGraph, config: dict[str, Any]) -> None:
    """A recursive upload creates the remote folder and sub-folders."""
    local = Path(config["local_path"])
    write(local, {"a.csv": b"a", "sub/b.csv": b"b"})

    summary = transfer.upload(*make(config, remote_path="Out/2026", recursive=True))

    assert graph.files() == {"Out/2026/a.csv": b"a", "Out/2026/sub/b.csv": b"b"}
    assert summary.files == ["Out/2026/a.csv", "Out/2026/sub/b.csv"]


def test_upload_directory_top_level_only(graph: FakeGraph, config: dict[str, Any]) -> None:
    """A directory upload takes only top-level files by default."""
    write(Path(config["local_path"]), {"a.csv": b"a", "sub/b.csv": b"b"})

    transfer.upload(*make(config))

    assert graph.files() == {"a.csv": b"a"}


def test_upload_glob(graph: FakeGraph, config: dict[str, Any]) -> None:
    """A glob uploads matching files, keeping paths relative to the glob's base."""
    local = Path(config["local_path"])
    write(local, {"a.csv": b"a", "b.txt": b"b", "x/c.csv": b"c"})

    transfer.upload(*make(config, local_path=f"{local}/**/*.csv", remote_path="Out"))

    assert graph.files() == {"Out/a.csv": b"a", "Out/x/c.csv": b"c"}


def test_upload_missing_folder_without_create(graph: FakeGraph, config: dict[str, Any]) -> None:
    """Without `create_missing_folders`, a missing folder fails the upload."""
    write(Path(config["local_path"]), {"a.csv": b"a"})

    with pytest.raises(SharePointError, match="does not exist"):
        transfer.upload(*make(config, remote_path="Out", create_missing_folders=False))
    assert graph.files() == {}


@pytest.mark.parametrize(
    ("behavior", "expected"),
    [
        ("replace", {"a.csv": b"new"}),
        ("skip", {"a.csv": b"old"}),
        ("rename", {"a.csv": b"old", "a 1.csv": b"new"}),
    ],
)
def test_upload_conflicts(
    graph: FakeGraph,
    config: dict[str, Any],
    behavior: str,
    expected: dict[str, bytes],
) -> None:
    """An existing remote file is replaced, kept, or kept alongside a renamed copy."""
    graph.add_file("a.csv", b"old")
    write(Path(config["local_path"]), {"a.csv": b"new"})

    transfer.upload(*make(config, conflict_behavior=behavior))

    assert graph.files() == expected


def test_upload_conflict_fail(graph: FakeGraph, config: dict[str, Any]) -> None:
    """With `fail`, an existing remote file stops the upload."""
    graph.add_file("a.csv", b"old")
    write(Path(config["local_path"]), {"a.csv": b"new"})

    with pytest.raises(SharePointError, match="409"):
        transfer.upload(*make(config, conflict_behavior="fail"))


def test_upload_large_file_uses_session(graph: FakeGraph, config: dict[str, Any]) -> None:
    """Files over 4 MiB are sent in 320 KiB-aligned chunks via an upload session."""
    size = 5 * 1024 * 1024 + 7
    content = bytes(range(256)) * (size // 256) + b"x" * (size % 256)
    write(Path(config["local_path"]), {"big.bin": content})

    transfer.upload(*make(config, chunk_size_mb=2))

    assert graph.files() == {"big.bin": content}
    chunk = 1966080  # 2 MiB rounded down to a multiple of 320 KiB
    assert graph.upload_chunks == [
        f"bytes 0-{chunk - 1}/{size}",
        f"bytes {chunk}-{2 * chunk - 1}/{size}",
        f"bytes {2 * chunk}-{size - 1}/{size}",
    ]


def test_upload_delete_source(graph: FakeGraph, config: dict[str, Any]) -> None:
    """Uploaded files are deleted from the local disk."""
    local = Path(config["local_path"])
    write(local, {"a.csv": b"a"})

    transfer.upload(*make(config, delete_source_after_transfer=True))

    assert graph.files() == {"a.csv": b"a"}
    assert local_files(local) == {}


def test_upload_dry_run_changes_nothing(graph: FakeGraph, config: dict[str, Any]) -> None:
    """A dry run uploads nothing and creates no folders."""
    write(Path(config["local_path"]), {"a.csv": b"a"})

    transfer.upload(*make(config, remote_path="Out", dry_run=True))

    assert graph.files() == {}
    assert graph.calls("POST") == []
    assert graph.calls("PUT") == []


def test_upload_missing_local_path(graph: FakeGraph, config: dict[str, Any]) -> None:
    """A `local_path` that does not exist fails before calling Graph."""
    with pytest.raises(SharePointError, match="does not exist"):
        transfer.upload(*make(config, local_path="/nonexistent/dir"))
    assert graph.requests == []


def test_upload_denied_names_folder(graph: FakeGraph, config: dict[str, Any]) -> None:
    """A read-only app fails to create a folder with the folder's name and a hint."""
    write(Path(config["local_path"]), {"a.csv": b"a"})
    graph.deny_writes = True

    with pytest.raises(SharePointError) as error:
        transfer.upload(*make(config, remote_path="Out/2026"))

    message = str(error.value)
    assert message.startswith("Creating folder 'Out' failed with 403: accessDenied")
    assert "Sites.ReadWrite.All" in message
    assert "drive-1" not in message


# List


def test_list_items(graph: FakeGraph, config: dict[str, Any]) -> None:
    """`list` shows every folder and the files that match the patterns."""
    graph.add_file("Reports/a.csv")
    graph.add_file("Reports/b.pdf")
    graph.add_file("Reports/2026/c.csv")

    items = list(
        transfer.list_items(
            *make(config, remote_path="Reports", recursive=True, include_patterns=["*.csv"])
        )
    )

    assert [(i.path, i.is_folder) for i in items] == [
        ("Reports/a.csv", False),
        ("Reports/2026", True),
        ("Reports/2026/c.csv", False),
    ]


# Helpers


@pytest.mark.parametrize(
    ("megabytes", "expected"),
    [(1, 983040), (10, 10485760), (60, 62914560)],
)
def test_chunk_size_is_multiple_of_320_kib(megabytes: int, expected: int) -> None:
    """The chunk size is rounded down to a multiple of 320 KiB."""
    assert transfer.chunk_size_bytes({"chunk_size_mb": megabytes}) == expected
    assert expected % (320 * 1024) == 0
