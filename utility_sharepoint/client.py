"""Microsoft Graph client: authentication, retries, and SharePoint drive item operations."""

from __future__ import annotations

import logging
import sys
import time
from dataclasses import dataclass
from typing import TYPE_CHECKING, Any
from urllib.parse import quote, unquote, urlparse

import requests
from requests.adapters import HTTPAdapter
from urllib3.util.retry import Retry

if sys.version_info >= (3, 12):
    from typing import override
else:
    from typing_extensions import override

if TYPE_CHECKING:
    from collections.abc import Iterator, Mapping
    from pathlib import Path

GRAPH_URL = "https://graph.microsoft.com/v1.0"
LOGIN_URL = "https://login.microsoftonline.com"
GRAPH_SCOPE = "https://graph.microsoft.com/.default"

# Refresh the access token this many seconds before it expires, so that a request sent just
# before expiry does not fail mid-transfer.
TOKEN_EXPIRY_MARGIN = 300

# Graph answers `429` and `503` without acting on the request, so a request of any method can
# be sent again after them.
THROTTLED_STATUSES = frozenset({429, 503})
# A `500`, `502` or `504`, or a lost response, can come after Graph has acted on the request,
# so only requests that are safe to repeat are sent again then. A repeated `DELETE` of an item
# that is already gone answers `404`, which `GraphClient.delete` treats as success.
REPEATABLE_METHODS = frozenset({"GET", "HEAD", "OPTIONS", "DELETE"})
# Upload session chunk responses after which the session is asked where to resume: server
# errors, and `416` when a chunk that was already received is sent again.
RESUMABLE_UPLOAD_STATUSES = frozenset({416, 500, 502, 503, 504})
MAX_BACKOFF_SECONDS = 60

logger = logging.getLogger("sharepoint")


class GraphRetry(Retry):
    """Retry throttled requests of any method, and other failures of repeatable ones only."""

    @override
    def is_retry(self, method: str, status_code: int, has_retry_after: bool = False) -> bool:
        """Whether a response should be retried.

        Args:
            method: The request method.
            status_code: The response status.
            has_retry_after: Whether the response has a `Retry-After` header.

        Returns:
            Whether to send the request again.
        """
        if status_code in THROTTLED_STATUSES:
            return True
        return super().is_retry(method, status_code, has_retry_after)


class SharePointError(Exception):
    """An error the user can act on, such as a missing path or a bad setting."""


@dataclass(frozen=True)
class DriveItem:
    """A file or folder in a SharePoint document library.

    Attributes:
        id: The Graph drive item ID.
        name: The file or folder name.
        path: The path relative to the root of the document library, using `/` separators.
        is_folder: Whether the item is a folder.
        size: The size in bytes (the total size of the contents for a folder).
        last_modified: The last modified time as an ISO 8601 string, as returned by Graph.
    """

    id: str
    name: str
    path: str
    is_folder: bool
    size: int
    last_modified: str

    @classmethod
    def from_graph(cls, data: Mapping[str, Any], parent_path: str) -> DriveItem:
        """Build an item from a Graph `driveItem` resource.

        Args:
            data: The `driveItem` JSON returned by Graph.
            parent_path: The library-relative path of the folder that holds the item.

        Returns:
            The drive item.
        """
        name = data["name"]
        return cls(
            id=data["id"],
            name=name,
            path=join_path(parent_path, name),
            is_folder="folder" in data,
            size=int(data.get("size", 0)),
            last_modified=data.get("lastModifiedDateTime", ""),
        )


def join_path(*parts: str) -> str:
    """Join library-relative path segments with `/`, dropping empty and outer slashes.

    Args:
        parts: Path segments, each of which may itself contain `/`.

    Returns:
        The joined path, without a leading or trailing slash.
    """
    return "/".join(p.strip("/") for p in parts if p and p.strip("/"))


def encode_path(path: str) -> str:
    """Percent-encode a library-relative path for use in a Graph path-based URL.

    Args:
        path: The path relative to the root of the document library.

    Returns:
        The encoded path, keeping `/` separators.
    """
    return quote(path.strip("/"), safe="/")


class GraphClient:
    """A minimal Microsoft Graph client for one SharePoint document library.

    Authenticates with one of three methods, in this order of precedence:

    1. `refresh_token` and `refresh_proxy_url`: the refresh token is exchanged through an OAuth
       refresh proxy, which holds the app's client secret.
    2. `refresh_token`: delegated access, exchanged directly with Microsoft Entra ID using
       `client_id` (and `client_secret` for a confidential app).
    3. `client_id` and `client_secret`: app-only access with the client credentials grant.
    """

    def __init__(self, config: Mapping[str, Any]) -> None:
        """Create the client and an HTTP session with retries.

        Args:
            config: The validated utility config.
        """
        self.config = config
        self.timeout = int(config["request_timeout"])
        self.max_retries = int(config["max_retries"])
        self._access_token: str | None = None
        self._token_expires_at = 0.0
        self._refresh_token: str | None = config.get("refresh_token")

        retry = GraphRetry(
            total=self.max_retries,
            backoff_factor=1,
            status_forcelist=(429, 500, 502, 503, 504),
            allowed_methods=REPEATABLE_METHODS,
            respect_retry_after_header=True,
            raise_on_status=False,
        )
        self.session = requests.Session()
        adapter = HTTPAdapter(max_retries=retry)
        self.session.mount("https://", adapter)
        self.session.mount("http://", adapter)

        self._drive_id: str | None = config.get("drive_id")
        # Names of the document library (API name and URL name), known once it is looked up.
        self.drive_names: set[str] = set()

    # Authentication

    def _token_request(self) -> tuple[str, dict[str, Any], dict[str, str]]:
        """Return the URL, form or JSON body, and headers for the next token request."""
        tenant = self.config.get("tenant_id") or "common"
        token_url = f"{LOGIN_URL}/{tenant}/oauth2/v2.0/token"
        client_id = self.config.get("client_id")
        client_secret = self.config.get("client_secret")

        body: dict[str, Any]
        if self._refresh_token and self.config.get("refresh_proxy_url"):
            headers = {"Content-Type": "application/json", "Accept": "application/json"}
            if auth := self.config.get("refresh_proxy_url_auth"):
                headers["Authorization"] = auth
            body = {"grant_type": "refresh_token", "refresh_token": self._refresh_token}
            return self.config["refresh_proxy_url"], body, headers

        if self._refresh_token:
            if not client_id:
                # Without it Entra ID answers with the unhelpful `AADSTS900144`.
                msg = (
                    "`refresh_token` also needs `client_id`: the Application (client) ID of the "
                    "app registration the token was issued to (plus `client_secret` for a web "
                    "app, and `tenant_id` for a single-tenant app), or set `refresh_proxy_url`"
                )
                raise SharePointError(msg)
            body = {
                "grant_type": "refresh_token",
                "refresh_token": self._refresh_token,
                "client_id": client_id,
                "scope": f"{GRAPH_SCOPE} offline_access",
            }
            if client_secret:
                body["client_secret"] = client_secret
            return token_url, body, {}

        if client_id and client_secret:
            body = {
                "grant_type": "client_credentials",
                "client_id": client_id,
                "client_secret": client_secret,
                "scope": GRAPH_SCOPE,
            }
            return token_url, body, {}

        msg = (
            "No usable credentials: set `tenant_id`, `client_id` and `client_secret`, "
            "or `refresh_token` (with `client_id`, or with `refresh_proxy_url`)"
        )
        raise SharePointError(msg)

    def _refresh_access_token(self) -> None:
        """Get a new access token and record when it expires.

        Raises:
            SharePointError: If the token endpoint rejects the credentials.
        """
        url, body, headers = self._token_request()
        is_proxy = url == self.config.get("refresh_proxy_url")
        response = self.session.post(
            url,
            json=body if is_proxy else None,
            data=None if is_proxy else body,
            headers=headers,
            timeout=self.timeout,
        )
        if not response.ok:
            detail = response.text[:500]
            msg = f"Authentication failed ({response.status_code}): {detail}"
            raise SharePointError(msg)

        result = response.json()
        self._access_token = result["access_token"]
        self._token_expires_at = time.monotonic() + int(result.get("expires_in", 3600))
        # Entra ID may rotate the refresh token; keep the newest one for later refreshes.
        if new_refresh_token := result.get("refresh_token"):
            self._refresh_token = new_refresh_token
        logger.debug("Obtained a new access token")

    def _auth_header(self) -> dict[str, str]:
        """Return the bearer header, refreshing the token if it is missing or about to expire."""
        if (
            self._access_token is None
            or time.monotonic() >= self._token_expires_at - TOKEN_EXPIRY_MARGIN
        ):
            self._refresh_access_token()
        return {"Authorization": f"Bearer {self._access_token}"}

    # HTTP

    def request(
        self,
        method: str,
        url: str,
        *,
        authenticated: bool = True,
        expected: tuple[int, ...] = (200, 201, 202, 204),
        action: str | None = None,
        **kwargs: Any,
    ) -> requests.Response:
        """Send a request, retrying once with a new token on `401 Unauthorized`.

        Args:
            method: The HTTP method.
            url: An absolute URL, or a path relative to the Graph v1.0 root.
            authenticated: Whether to send the bearer token. Upload session URLs are
                pre-authenticated and must be sent without it.
            expected: Status codes that count as success.
            action: What the request does, e.g. "Creating folder 'Reports'", used in the
                error message in place of the request URL.
            kwargs: Passed to `requests.Session.request`.

        Returns:
            The response.

        Raises:
            SharePointError: If the response status is not one of `expected`.
        """
        if not url.startswith("http"):
            url = f"{GRAPH_URL}{url}"
        kwargs.setdefault("timeout", self.timeout)
        headers = dict(kwargs.pop("headers", {}) or {})

        for attempt in range(2):
            if authenticated:
                headers.update(self._auth_header())
            response = self.session.request(method, url, headers=headers, **kwargs)
            if response.status_code == 401 and authenticated and attempt == 0:  # noqa: PLR2004
                self._access_token = None
                continue
            break

        if response.status_code not in expected:
            raise SharePointError(graph_error_message(response, action))
        return response

    def get_json(self, url: str, **kwargs: Any) -> dict[str, Any]:
        """Send a GET request and return the JSON body.

        Args:
            url: An absolute URL, or a path relative to the Graph v1.0 root.
            kwargs: Passed to `request`.

        Returns:
            The decoded JSON body.
        """
        return self.request("GET", url, **kwargs).json()

    # Site and drive resolution

    def site_id(self) -> str:
        """Return the Graph site ID from `site_id`, or look it up from `site_url`.

        Returns:
            The site ID.

        Raises:
            SharePointError: If neither setting is set, or the site cannot be found.
        """
        if site_id := self.config.get("site_id"):
            return site_id
        site_url = self.config.get("site_url")
        if not site_url:
            msg = "Set either `site_url` or `site_id`"
            raise SharePointError(msg)

        parsed = urlparse(site_url)
        site_path = parsed.path.strip("/")
        lookup = (
            f"/sites/{parsed.hostname}:/{site_path}" if site_path else f"/sites/{parsed.hostname}"
        )
        return self.get_json(lookup)["id"]

    @property
    def drive_id(self) -> str:
        """The ID of the document library, from `drive_id` or looked up by `drive_name`.

        Raises:
            SharePointError: If no library on the site has the configured name.
        """
        if self._drive_id:
            return self._drive_id

        site_id = self.site_id()
        wanted = self.config["drive_name"].strip("/").casefold()
        drives = list(self._paginate(f"/sites/{site_id}/drives"))
        for drive in drives:
            # The API name of the default library is "Documents", while its URL ends in
            # "Shared Documents", so accept either.
            url_name = drive.get("webUrl", "").rstrip("/").rsplit("/", 1)[-1]
            names = {drive["name"], unquote(url_name)}
            if wanted in {n.casefold() for n in names}:
                self._drive_id = drive["id"]
                self.drive_names = names
                logger.info("Using document library '%s'", drive["name"])
                return drive["id"]

        available = ", ".join(sorted(d["name"] for d in drives)) or "none"
        msg = (
            f"No document library named '{self.config['drive_name']}' on the site. "
            f"Available libraries: {available}"
        )
        raise SharePointError(msg)

    def _item_url(self, path: str) -> str:
        """Return the Graph URL of the item at a library-relative path."""
        path = path.strip("/")
        if not path:
            return f"/drives/{self.drive_id}/root"
        return f"/drives/{self.drive_id}/root:/{encode_path(path)}:"

    def _paginate(self, url: str, **kwargs: Any) -> Iterator[dict[str, Any]]:
        """Yield every element of a paginated Graph collection, following `@odata.nextLink`."""
        next_url: str | None = url
        while next_url:
            page = self.get_json(next_url, **kwargs)
            yield from page.get("value", [])
            next_url = page.get("@odata.nextLink")
            kwargs.pop("params", None)  # The next link already carries the query

    # Drive item operations

    def get_item(self, path: str) -> DriveItem | None:
        """Return the item at a library-relative path, or `None` if it does not exist.

        Args:
            path: The path relative to the root of the document library.

        Returns:
            The item, or `None`.
        """
        response = self.request("GET", self._item_url(path), expected=(200, 404))
        if response.status_code == 404:  # noqa: PLR2004
            return None
        parent = path.strip("/").rpartition("/")[0]
        item = DriveItem.from_graph(response.json(), parent)
        if not path.strip("/"):
            # The library root has a name such as "root"; report it as the empty path.
            return DriveItem(item.id, item.name, "", item.is_folder, item.size, item.last_modified)
        return item

    def list_children(self, folder: DriveItem) -> Iterator[DriveItem]:
        """Yield the files and folders directly inside a folder.

        Args:
            folder: The folder to list.

        Yields:
            Each child item.
        """
        url = f"/drives/{self.drive_id}/items/{folder.id}/children"
        params = {"$top": 999, "$select": "id,name,size,lastModifiedDateTime,folder,file"}
        for data in self._paginate(url, params=params):
            yield DriveItem.from_graph(data, folder.path)

    def walk(self, folder: DriveItem, *, recursive: bool) -> Iterator[DriveItem]:
        """Yield the items inside a folder, descending into sub-folders if `recursive`.

        Args:
            folder: The folder to list.
            recursive: Whether to include the contents of sub-folders.

        Yields:
            Each item, folders before their contents.
        """
        for child in self.list_children(folder):
            yield child
            if recursive and child.is_folder:
                yield from self.walk(child, recursive=recursive)

    def download(self, item: DriveItem, chunk_size: int) -> Iterator[bytes]:
        """Stream the contents of a file.

        Args:
            item: The file to download.
            chunk_size: The number of bytes to read at a time.

        Yields:
            Chunks of the file contents.
        """
        url = f"/drives/{self.drive_id}/items/{item.id}/content"
        with self.request("GET", url, stream=True) as response:
            yield from response.iter_content(chunk_size=chunk_size)

    def delete(self, item: DriveItem) -> None:
        """Delete an item. SharePoint moves it to the site recycle bin.

        An item that is already gone counts as deleted: a `DELETE` sent again after a lost
        response finds nothing to delete.

        Args:
            item: The item to delete.
        """
        response = self.request(
            "DELETE",
            f"/drives/{self.drive_id}/items/{item.id}",
            expected=(200, 204, 404),
            action=f"Deleting '{item.path}'",
        )
        if response.status_code == 404:  # noqa: PLR2004
            logger.info("'%s' was already deleted", item.path)

    def ensure_folder(self, path: str, *, create: bool) -> None:
        """Make sure a folder exists at a library-relative path.

        Args:
            path: The folder path relative to the root of the document library.
            create: Whether to create missing folders, including missing parents.

        Raises:
            SharePointError: If the path is a file, or the folder is missing and `create` is
                false.
        """
        path = path.strip("/")
        if not path:
            return
        existing = self.get_item(path)
        if existing is not None:
            if not existing.is_folder:
                msg = f"'{path}' is a file, not a folder"
                raise SharePointError(msg)
            return
        if not create:
            msg = f"Folder '{path}' does not exist and `create_missing_folders` is false"
            raise SharePointError(msg)

        parent, _, name = path.rpartition("/")
        self.ensure_folder(parent, create=create)
        logger.info("Creating folder '%s'", path)
        self.request(
            "POST",
            f"{self._item_url(parent)}/children",
            json={"name": name, "folder": {}, "@microsoft.graph.conflictBehavior": "fail"},
            expected=(200, 201, 409),  # 409: created concurrently, which is fine
            action=f"Creating folder '{path}'",
        )

    def upload_small(self, path: str, data: bytes, conflict_behavior: str) -> DriveItem:
        """Upload a file in a single request. Graph accepts up to 250 MB this way.

        Args:
            path: The destination path relative to the root of the document library.
            data: The file contents.
            conflict_behavior: `replace`, `rename` or `fail`.

        Returns:
            The uploaded item.
        """
        response = self.request(
            "PUT",
            f"{self._item_url(path)}/content",
            params={"@microsoft.graph.conflictBehavior": conflict_behavior},
            data=data,
            headers={"Content-Type": "application/octet-stream"},
        )
        return DriveItem.from_graph(response.json(), path.rpartition("/")[0])

    def upload_large(
        self,
        path: str,
        source: Path,
        total_size: int,
        conflict_behavior: str,
        chunk_size: int,
    ) -> DriveItem:
        """Upload a file in chunks through a Graph upload session.

        If a chunk fails with a server error or a lost response, the session is asked which
        bytes it still needs and the upload resumes from there, up to `max_retries` times in a
        row. A chunk is never simply sent again, as Graph may already have stored it.

        Args:
            path: The destination path relative to the root of the document library.
            source: The local file to upload.
            total_size: The file size in bytes.
            conflict_behavior: `replace`, `rename` or `fail`.
            chunk_size: The chunk size in bytes, a multiple of 320 KiB.

        Returns:
            The uploaded item.
        """
        session = self.request(
            "POST",
            f"{self._item_url(path)}/createUploadSession",
            json={"item": {"@microsoft.graph.conflictBehavior": conflict_behavior}},
        ).json()
        upload_url = session["uploadUrl"]

        try:
            return self._send_chunks(upload_url, path, source, total_size, chunk_size)
        except BaseException:
            # Cancel the session so the partial upload does not linger on the server.
            self.session.delete(upload_url, timeout=self.timeout)
            raise

    def _send_chunks(
        self,
        upload_url: str,
        path: str,
        source: Path,
        total_size: int,
        chunk_size: int,
    ) -> DriveItem:
        """Send a file to an upload session, resuming after interrupted chunks.

        Raises:
            SharePointError: If a chunk is refused, or keeps failing, or the session ends
                without creating the file.
        """
        parent = path.rpartition("/")[0]
        offset = 0
        failures = 0
        with source.open("rb") as fh:
            while offset < total_size:
                fh.seek(offset)
                chunk = fh.read(chunk_size)
                end = offset + len(chunk) - 1
                try:
                    # Upload session URLs are pre-authenticated and take no bearer token.
                    response = self.session.put(
                        upload_url,
                        data=chunk,
                        headers={
                            "Content-Length": str(len(chunk)),
                            "Content-Range": f"bytes {offset}-{end}/{total_size}",
                        },
                        timeout=self.timeout,
                    )
                except (requests.ConnectionError, requests.Timeout) as exc:
                    problem = f"{type(exc).__name__}: {exc}"
                else:
                    if response.status_code in {200, 201}:
                        return DriveItem.from_graph(response.json(), parent)
                    if response.status_code == 202:  # noqa: PLR2004
                        offset = _next_expected_byte(response.json(), end + 1)
                        failures = 0
                        logger.debug("Uploaded %d of %d bytes of '%s'", offset, total_size, path)
                        continue
                    if response.status_code not in RESUMABLE_UPLOAD_STATUSES:
                        raise SharePointError(graph_error_message(response, f"Uploading '{path}'"))
                    problem = f"status {response.status_code}"

                failures += 1
                if failures > self.max_retries:
                    msg = f"Uploading '{path}' failed at byte {offset} of {total_size}: {problem}"
                    raise SharePointError(msg)
                logger.warning(
                    "Upload of '%s' interrupted at byte %d (%s); resuming", path, offset, problem
                )
                time.sleep(min(2 ** (failures - 1), MAX_BACKOFF_SECONDS))
                status = self._upload_status(upload_url)
                if status is None:
                    # The session is gone: the last chunk completed the file, but its
                    # response was lost.
                    return self._uploaded_item(path, total_size)
                offset = _next_expected_byte(status, offset)

        return self._uploaded_item(path, total_size)

    def _upload_status(self, upload_url: str) -> dict[str, Any] | None:
        """Return an upload session's status, or `None` if the session no longer exists."""
        response = self.session.get(upload_url, timeout=self.timeout)
        if response.status_code == 404:  # noqa: PLR2004
            return None
        if not response.ok:
            raise SharePointError(graph_error_message(response, "Checking the upload session"))
        return response.json()

    def _uploaded_item(self, path: str, total_size: int) -> DriveItem:
        """Return the file an upload session created, after its last response was lost.

        Raises:
            SharePointError: If no file of the uploaded size is at the path.
        """
        item = self.get_item(path)
        if item is None or item.is_folder or item.size != total_size:
            msg = f"Upload session for '{path}' ended without creating the file"
            raise SharePointError(msg)
        return item


def _next_expected_byte(status: Mapping[str, Any], default: int) -> int:
    """Return the first byte an upload session still expects, from its `nextExpectedRanges`.

    Args:
        status: An upload session status, or a `202` chunk response.
        default: The offset to use when the session lists no ranges.

    Returns:
        The byte offset to send next.
    """
    ranges = status.get("nextExpectedRanges") or []
    if not ranges:
        return default
    return int(str(ranges[0]).split("-", 1)[0])


def graph_error_message(response: requests.Response, action: str | None = None) -> str:
    """Build a readable message from a failed Graph response.

    Args:
        response: The failed response.
        action: What the request was doing. Defaults to the request method and path.

    Returns:
        The action or request, the status code, the Graph error code and message when
        present, and a hint when a write was denied.
    """
    try:
        error = response.json().get("error", {})
        detail = f"{error.get('code', '')}: {error.get('message', '')}".strip(": ")
    except ValueError:
        detail = response.text[:500]
    request = response.request
    target = action or f"{request.method} {urlparse(request.url or '').path}"
    message = f"{target} failed with {response.status_code}: {detail or response.reason}"
    if response.status_code == 403 and request.method != "GET":  # noqa: PLR2004
        message += (
            ". The app may only have read access: writing needs the Graph application "
            "permission `Sites.ReadWrite.All`, or `Sites.Selected` with a `write` grant on "
            "the site"
        )
    return message


def not_found_message(client: GraphClient, path: str) -> str:
    """Build the error for a `remote_path` that does not exist.

    Args:
        client: The Graph client, after it has looked up the document library.
        path: The library-relative path that was not found.

    Returns:
        The message, with a hint when the path starts with the library's own name.
    """
    message = f"'{path or '/'}' does not exist in the document library"
    first = path.strip("/").split("/", 1)[0].casefold()
    library = next((n for n in sorted(client.drive_names) if n.casefold() == first), None)
    if library:
        rest = path.strip("/").split("/", 1)[1:]
        suggestion = f"'{rest[0]}'" if rest else "an empty `remote_path` for the library root"
        message += (
            f". Paths are relative to the library '{library}', so leave its name out:"
            f" use {suggestion}"
        )
    return message
