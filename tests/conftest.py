"""Shared fixtures: an in-memory SharePoint library behind a mocked Graph API.

No test makes a real request.
"""

from __future__ import annotations

import itertools
import json
import os
import re
from dataclasses import dataclass, field
from typing import TYPE_CHECKING, Any
from urllib.parse import parse_qs, unquote, urlparse

import pytest
import requests
import responses
from singer_sdk.configuration import _dict_config

from utility_sharepoint.client import GRAPH_URL, LOGIN_URL

if TYPE_CHECKING:
    from collections.abc import Iterator

    from requests import PreparedRequest

SITE_URL = "https://example.sharepoint.com/sites/team"
SITE_ID = "example.sharepoint.com,site-collection,web"
DRIVE_ID = "drive-1"
UPLOAD_URL = "https://upload.example.com/session"

Response = tuple[int, dict[str, str], str | bytes]


@dataclass
class FakeItem:
    """A file or folder in the fake library."""

    id: str
    path: str
    content: bytes | None = None  # None for a folder
    modified: str = "2026-06-01T00:00:00Z"

    @property
    def name(self) -> str:
        """The last path segment."""
        return self.path.rsplit("/", 1)[-1] if self.path else "root"

    def resource(self) -> dict[str, Any]:
        """The Graph `driveItem` JSON."""
        data: dict[str, Any] = {
            "id": self.id,
            "name": self.name,
            "lastModifiedDateTime": self.modified,
        }
        if self.content is None:
            data["folder"] = {"childCount": 0}
            data["size"] = 0
        else:
            data["file"] = {}
            data["size"] = len(self.content)
        return data


@dataclass
class FakeGraph:
    """An in-memory SharePoint document library that answers Graph requests."""

    items: dict[str, FakeItem] = field(default_factory=dict)
    requests: list[tuple[str, str]] = field(default_factory=list)
    token_requests: list[dict[str, list[str]] | dict[str, Any]] = field(default_factory=list)
    upload_chunks: list[str] = field(default_factory=list)
    # Faults for the next upload session chunks, as (when, status): "before" answers `status`
    # without storing the chunk; "after" stores it, then answers `status`, or drops the
    # connection when `status` is 0, so the response is lost.
    chunk_faults: list[tuple[str, int]] = field(default_factory=list)
    fail_next: list[int] = field(default_factory=list)
    deny_writes: bool = False  # answer every non-GET Graph request with 403, like a read-only app
    page_size: int = 1000
    _ids: Iterator[int] = field(default_factory=lambda: itertools.count(1))
    _upload: dict[str, Any] = field(default_factory=dict)

    def __post_init__(self) -> None:
        """Create the library root."""
        self.items[""] = FakeItem("root-id", "")

    # Test helpers

    def add_file(
        self, path: str, content: bytes = b"data", modified: str | None = None
    ) -> FakeItem:
        """Add a file, and any missing parent folders."""
        self.add_folder(path.rpartition("/")[0])
        item = FakeItem(f"id-{next(self._ids)}", path, content)
        if modified:
            item.modified = modified
        self.items[path] = item
        return item

    def add_folder(self, path: str) -> None:
        """Add a folder and its parents."""
        if not path or path in self.items:
            return
        self.add_folder(path.rpartition("/")[0])
        self.items[path] = FakeItem(f"id-{next(self._ids)}", path)

    def files(self) -> dict[str, bytes]:
        """Every file in the library, by path."""
        return {p: i.content for p, i in self.items.items() if i.content is not None}

    def calls(self, method: str) -> list[str]:
        """The Graph paths requested with a method."""
        return [path for m, path in self.requests if m == method]

    # Routing

    def _by_id(self, item_id: str) -> FakeItem | None:
        return next((i for i in self.items.values() if i.id == item_id), None)

    def _store(self, path: str, content: bytes, conflict: str) -> Response:
        if path in self.items:
            if conflict == "fail":
                return 409, {}, json.dumps({"error": {"code": "nameAlreadyExists"}})
            if conflict == "rename":
                stem, dot, ext = path.rpartition(".")
                path = f"{stem} 1.{ext}" if dot else f"{path} 1"
        self.add_folder(path.rpartition("/")[0])
        existing = self.items.get(path)
        item = FakeItem(existing.id if existing else f"id-{next(self._ids)}", path, content)
        self.items[path] = item
        return 201, {}, json.dumps(item.resource())

    def token(self, request: PreparedRequest) -> Response:
        """Answer a token request."""
        body = request.body or ""
        if isinstance(body, bytes):
            body = body.decode()
        content_type = request.headers.get("Content-Type", "")
        self.token_requests.append(json.loads(body) if "json" in content_type else parse_qs(body))
        return 200, {}, json.dumps({"access_token": "token", "expires_in": 3600})

    def upload_session(self, request: PreparedRequest) -> Response:
        """Answer a chunk sent to the upload session URL."""
        content_range = request.headers["Content-Range"]
        self.upload_chunks.append(content_range)
        assert "Authorization" not in request.headers
        body = request.body if isinstance(request.body, bytes) else b""
        start = int(content_range.split()[1].split("-", 1)[0])
        if start != len(self._upload["data"]):
            # Like Graph, refuse a chunk that does not start at the next expected byte
            return 416, {}, json.dumps({"error": {"code": "invalidRange"}})
        when, status = self.chunk_faults.pop(0) if self.chunk_faults else ("", 0)
        if when == "before":
            return status, {}, json.dumps({"error": {"code": "serviceNotAvailable"}})

        self._upload["data"] += body
        total = int(content_range.rsplit("/", 1)[1])
        result: Response
        if len(self._upload["data"]) < total:
            result = 202, {}, json.dumps({"nextExpectedRanges": [f"{len(self._upload['data'])}-"]})
        else:
            result = self._store(
                self._upload["path"], self._upload["data"], self._upload["conflict"]
            )
            self._upload["done"] = True

        if when == "after":
            if status == 0:
                msg = "Connection reset by peer"
                raise requests.ConnectionError(msg)
            return status, {}, json.dumps({"error": {"code": "generalException"}})
        return result

    def upload_status(self, _request: PreparedRequest) -> Response:
        """Answer a request for the upload session's status."""
        if self._upload.get("done"):
            return 404, {}, json.dumps({"error": {"code": "itemNotFound"}})
        expected = [f"{len(self._upload['data'])}-"]
        return 200, {}, json.dumps({"nextExpectedRanges": expected})

    def graph(self, request: PreparedRequest) -> Response:  # noqa: C901, PLR0911, PLR0912
        """Answer a Graph API request."""
        parsed = urlparse(str(request.url))
        path = unquote(parsed.path.removeprefix("/v1.0"))
        query = parse_qs(parsed.query)
        method = request.method or ""
        self.requests.append((method, path))
        assert request.headers.get("Authorization") == "Bearer token"

        if self.fail_next:
            return self.fail_next.pop(0), {}, json.dumps({"error": {"code": "throttled"}})
        if self.deny_writes and method != "GET":
            error = {"code": "accessDenied", "message": "Access denied"}
            return 403, {}, json.dumps({"error": error})

        if path == "/sites/example.sharepoint.com:/sites/team":
            return 200, {}, json.dumps({"id": SITE_ID})
        if path == f"/sites/{SITE_ID}/drives":
            drives = [
                {"id": "drive-other", "name": "Archive", "webUrl": f"{SITE_URL}/Archive"},
                {"id": DRIVE_ID, "name": "Documents", "webUrl": f"{SITE_URL}/Shared%20Documents"},
            ]
            return 200, {}, json.dumps({"value": drives})

        prefix = f"/drives/{DRIVE_ID}"
        if not path.startswith(prefix):
            return 404, {}, json.dumps({"error": {"code": "itemNotFound"}})
        path = path.removeprefix(prefix)

        if match := re.fullmatch(r"/root(?::/(.+):)?(/.*)?", path):
            item_path, action = match.group(1) or "", match.group(2) or ""
            conflict = query.get("@microsoft.graph.conflictBehavior", ["replace"])[0]
            if method == "GET" and not action:
                item = self.items.get(item_path)
                if item is None:
                    return 404, {}, json.dumps({"error": {"code": "itemNotFound"}})
                return 200, {}, json.dumps(item.resource())
            if method == "PUT" and action == "/content":
                body = request.body if isinstance(request.body, bytes) else b""
                return self._store(item_path, body, conflict)
            if method == "POST" and action == "/children":
                body = json.loads(request.body or "{}")
                folder = "/".join(p for p in (item_path, body["name"]) if p)
                if folder in self.items:
                    return 409, {}, json.dumps({"error": {"code": "nameAlreadyExists"}})
                self.add_folder(folder)
                return 201, {}, json.dumps(self.items[folder].resource())
            if method == "POST" and action == "/createUploadSession":
                body = json.loads(request.body or "{}")
                self._upload = {
                    "path": item_path,
                    "data": b"",
                    "conflict": body["item"]["@microsoft.graph.conflictBehavior"],
                }
                return 200, {}, json.dumps({"uploadUrl": UPLOAD_URL})

        if match := re.fullmatch(r"/items/([^/]+)(/children|/content)?", path):
            item = self._by_id(match.group(1))
            if item is None:
                return 404, {}, json.dumps({"error": {"code": "itemNotFound"}})
            if match.group(2) == "/children":
                children = [
                    i.resource()
                    for p, i in self.items.items()
                    if p and p.rpartition("/")[0] == item.path
                ]
                start = int(query.get("skip", ["0"])[0])
                page: dict[str, Any] = {"value": children[start : start + self.page_size]}
                if (end := start + self.page_size) < len(children):
                    page["@odata.nextLink"] = (
                        f"{GRAPH_URL}{prefix}/items/{item.id}/children?skip={end}"
                    )
                return 200, {}, json.dumps(page)
            if match.group(2) == "/content":
                return 200, {}, item.content or b""
            if method == "DELETE":
                del self.items[item.path]
                return 204, {}, ""

        return 400, {}, json.dumps({"error": {"code": "unexpectedRequest", "message": path}})


@pytest.fixture(autouse=True)
def isolated_env(monkeypatch: pytest.MonkeyPatch, tmp_path: Any) -> None:  # noqa: ANN401
    """Keep a developer's `.env` and `SHAREPOINT_*` variables out of every test."""
    for name in list(os.environ):
        if name.startswith("SHAREPOINT_"):
            monkeypatch.delenv(name)
    monkeypatch.setattr(_dict_config, "find_dotenv", lambda: str(tmp_path / "no.env"))


@pytest.fixture
def graph() -> Iterator[FakeGraph]:
    """An empty fake library, with every Graph, token and upload URL mocked."""
    fake = FakeGraph()
    with responses.RequestsMock(assert_all_requests_are_fired=False) as mock:
        mock.add_callback(responses.POST, re.compile(rf"{LOGIN_URL}/.*"), callback=fake.token)
        mock.add_callback(responses.POST, "https://proxy.example.com/token", callback=fake.token)
        mock.add_callback(responses.PUT, UPLOAD_URL, callback=fake.upload_session)
        mock.add_callback(responses.GET, UPLOAD_URL, callback=fake.upload_status)
        mock.add_callback(responses.DELETE, UPLOAD_URL, callback=lambda _: (204, {}, ""))
        for method in (responses.GET, responses.PUT, responses.POST, responses.DELETE):
            mock.add_callback(method, re.compile(rf"{GRAPH_URL}/.*"), callback=fake.graph)
        yield fake


@pytest.fixture
def config(tmp_path: Any) -> dict[str, Any]:  # noqa: ANN401
    """A complete config with client credentials, using the defaults for everything else."""
    return {
        "tenant_id": "tenant",
        "client_id": "client",
        "client_secret": "secret",
        "site_url": SITE_URL,
        "local_path": str(tmp_path / "local"),
        "max_retries": 0,
    }
