"""Tests for authentication, site and library lookup, and retries."""

from __future__ import annotations

from typing import TYPE_CHECKING, Any

import pytest

from utility_sharepoint.client import GraphClient, SharePointError, encode_path, join_path
from utility_sharepoint.utility import SharePointUtility

from .conftest import DRIVE_ID, SITE_ID

if TYPE_CHECKING:
    from .conftest import FakeGraph


def client_for(config: dict[str, Any], **overrides: Any) -> GraphClient:
    """Build a client from a validated config with defaults filled in."""
    return SharePointUtility(config={**config, **overrides}, parse_env_config=False).client()


AUTH_KEYS = ("tenant_id", "client_id", "client_secret")


def without_auth(config: dict[str, Any]) -> dict[str, Any]:
    """The config with the client credentials removed."""
    return {k: v for k, v in config.items() if k not in AUTH_KEYS}


def test_client_credentials(graph: FakeGraph, config: dict[str, Any]) -> None:
    """Client credentials are exchanged with the client credentials grant."""
    client_for(config).get_item("")

    assert graph.token_requests == [
        {
            "grant_type": ["client_credentials"],
            "client_id": ["client"],
            "client_secret": ["secret"],
            "scope": ["https://graph.microsoft.com/.default"],
        }
    ]


def test_refresh_token_takes_precedence(graph: FakeGraph, config: dict[str, Any]) -> None:
    """A refresh token is used in place of the client credentials grant."""
    client_for(config, refresh_token="refresh").get_item("")

    request = graph.token_requests[0]
    assert isinstance(request, dict)
    assert request["grant_type"] == ["refresh_token"]
    assert request["refresh_token"] == ["refresh"]
    assert request["client_secret"] == ["secret"]


def test_refresh_proxy(graph: FakeGraph, config: dict[str, Any]) -> None:
    """A refresh proxy receives the refresh token as JSON, without the app's secret."""
    client_for(
        without_auth(config),
        refresh_token="refresh",
        refresh_proxy_url="https://proxy.example.com/token",
        refresh_proxy_url_auth="Bearer proxy",
    ).get_item("")

    assert graph.token_requests == [{"grant_type": "refresh_token", "refresh_token": "refresh"}]


def test_refresh_token_without_client_id(graph: FakeGraph, config: dict[str, Any]) -> None:
    """A refresh token without `client_id` fails before calling Entra ID, naming the setting.

    Entra ID needs the ID of the app the token was issued to, and rejects the request with the
    cryptic `AADSTS900144` when it is left out.
    """
    with pytest.raises(SharePointError, match="`refresh_token` also needs `client_id`"):
        client_for(without_auth(config), refresh_token="refresh").get_item("")
    assert graph.token_requests == []
    assert graph.requests == []


def test_missing_credentials(graph: FakeGraph, config: dict[str, Any]) -> None:
    """A config without usable credentials fails before calling Graph."""
    with pytest.raises(SharePointError, match="No usable credentials"):
        client_for(without_auth(config)).get_item("")
    assert graph.requests == []


def test_token_is_reused(graph: FakeGraph, config: dict[str, Any]) -> None:
    """The access token is reused until it is about to expire."""
    client = client_for(config)
    client.get_item("")
    client.get_item("")

    assert len(graph.token_requests) == 1


def test_unauthorized_gets_new_token_once(graph: FakeGraph, config: dict[str, Any]) -> None:
    """A `401` response gets a new token and the request is sent again."""
    graph.fail_next = [401]

    client_for(config).get_item("")

    assert len(graph.token_requests) == 2


def test_drive_found_by_api_name(graph: FakeGraph, config: dict[str, Any]) -> None:
    """The library is found by its API name after looking up the site."""
    assert client_for(config).drive_id == DRIVE_ID
    assert graph.calls("GET")[:2] == [
        "/sites/example.sharepoint.com:/sites/team",
        f"/sites/{SITE_ID}/drives",
    ]


def test_drive_found_by_url_name(graph: FakeGraph, config: dict[str, Any]) -> None:
    """The library is also found, case-insensitively, by the name in its URL."""
    assert client_for(config, drive_name="shared documents").drive_id == DRIVE_ID
    assert graph.requests


def test_drive_not_found_lists_libraries(graph: FakeGraph, config: dict[str, Any]) -> None:
    """An unknown library name fails with the names that exist."""
    with pytest.raises(SharePointError, match="Available libraries: Archive, Documents"):
        _ = client_for(config, drive_name="Missing").drive_id
    assert graph.requests


def test_drive_id_skips_lookup(graph: FakeGraph, config: dict[str, Any]) -> None:
    """`drive_id` skips the site and library lookups."""
    client_for(without_auth(config) | dict.fromkeys(AUTH_KEYS, "x"), drive_id=DRIVE_ID).get_item("")

    assert graph.calls("GET") == [f"/drives/{DRIVE_ID}/root"]


def test_site_id_skips_site_lookup(graph: FakeGraph, config: dict[str, Any]) -> None:
    """`site_id` skips the site lookup."""
    _ = client_for(config, site_id=SITE_ID, site_url=None).drive_id

    assert graph.calls("GET") == [f"/sites/{SITE_ID}/drives"]


def test_missing_site(graph: FakeGraph, config: dict[str, Any]) -> None:
    """A config with no site and no drive fails before calling Graph."""
    del config["site_url"]
    with pytest.raises(SharePointError, match="site_url"):
        _ = client_for(config).drive_id
    assert graph.requests == []


def test_error_message_includes_graph_error(graph: FakeGraph, config: dict[str, Any]) -> None:
    """Errors include the request and the Graph error code."""
    graph.fail_next = [500, 500]
    client = client_for(config)

    with pytest.raises(SharePointError, match=r"GET .* failed with 500: throttled"):
        _ = client.drive_id


def test_special_characters_in_paths(graph: FakeGraph, config: dict[str, Any]) -> None:
    """Paths with spaces and URL-reserved characters are encoded."""
    graph.add_file("Team #1/Q1 & Q2 (draft)%.xlsx", b"x")

    item = client_for(config).get_item("Team #1/Q1 & Q2 (draft)%.xlsx")

    assert item is not None
    assert item.name == "Q1 & Q2 (draft)%.xlsx"


def test_path_helpers() -> None:
    """Paths are joined without extra slashes and encoded segment by segment."""
    assert join_path("/a/", "", "b/c", "/d") == "a/b/c/d"
    assert encode_path("/Team #1/a b.csv") == "Team%20%231/a%20b.csv"


def test_throttled_request_is_retried(graph: FakeGraph, config: dict[str, Any]) -> None:
    """A throttled (`429`) request is retried."""
    graph.fail_next = [429]

    assert client_for(config, max_retries=2).get_item("") is not None
    # The first request, the site lookup, was throttled and sent again
    assert graph.calls("GET").count("/sites/example.sharepoint.com:/sites/team") == 2


def test_server_error_on_read_is_retried(graph: FakeGraph, config: dict[str, Any]) -> None:
    """A `GET` that fails with a server error is sent again."""
    graph.fail_next = [500]

    assert client_for(config, max_retries=2, drive_id=DRIVE_ID).get_item("") is not None
    assert graph.calls("GET") == [f"/drives/{DRIVE_ID}/root", f"/drives/{DRIVE_ID}/root"]


def test_server_error_on_write_is_not_resent(graph: FakeGraph, config: dict[str, Any]) -> None:
    """A `PUT` that fails with a server error is not sent again, as Graph may have acted on it.

    Sending an upload again after a lost response could save a second, renamed copy.
    """
    graph.fail_next = [500]
    client = client_for(config, max_retries=2, drive_id=DRIVE_ID)

    with pytest.raises(SharePointError, match="failed with 500"):
        client.upload_small("a.csv", b"a", "rename")
    assert graph.calls("PUT") == [f"/drives/{DRIVE_ID}/root:/a.csv:/content"]


def test_throttled_write_is_resent(graph: FakeGraph, config: dict[str, Any]) -> None:
    """A throttled (`429`) `PUT` is sent again, as Graph did not act on it."""
    graph.fail_next = [429]
    client = client_for(config, max_retries=2, drive_id=DRIVE_ID)

    client.upload_small("a.csv", b"a", "rename")

    assert graph.files() == {"a.csv": b"a"}
    assert len(graph.calls("PUT")) == 2


def test_delete_of_missing_item_succeeds(graph: FakeGraph, config: dict[str, Any]) -> None:
    """Deleting an item that is already gone, e.g. after a lost response, is not an error."""
    item = graph.add_file("a.csv")
    client = client_for(config, drive_id=DRIVE_ID)
    drive_item = client.get_item("a.csv")
    assert drive_item is not None
    del graph.items[item.path]

    client.delete(drive_item)

    assert graph.calls("DELETE") == [f"/drives/{DRIVE_ID}/items/{item.id}"]
