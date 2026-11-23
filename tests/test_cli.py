"""Tests for the command line interface and the Meltano plugin definition."""

from __future__ import annotations

import json
from pathlib import Path
from typing import TYPE_CHECKING, Any

import yaml
from click.testing import CliRunner
from singer_sdk.plugin_base import _ConfigInput

from utility_sharepoint.utility import SharePointUtility, main

if TYPE_CHECKING:
    import pytest

    from .conftest import FakeGraph

ROOT = Path(__file__).parent.parent


def run(*args: str) -> Any:  # noqa: ANN401
    """Invoke the CLI and return the click result."""
    return CliRunner().invoke(main, list(args), catch_exceptions=False)


def config_file(tmp_path: Path, config: dict[str, Any]) -> str:
    """Write a config to a JSON file and return its path."""
    path = tmp_path / "config.json"
    path.write_text(json.dumps(config))
    return str(path)


def test_list(graph: FakeGraph, config: dict[str, Any], tmp_path: Path) -> None:
    """`list` prints one tab-separated line per item."""
    graph.add_file("Reports/a.csv", b"abc", modified="2026-01-02T03:04:05Z")

    result = run("list", "--config", config_file(tmp_path, config), "--remote-path", "Reports")

    assert result.exit_code == 0
    assert result.stdout == "file\t3\t2026-01-02T03:04:05Z\tReports/a.csv\n"


def test_download_with_overrides(graph: FakeGraph, config: dict[str, Any], tmp_path: Path) -> None:
    """`--remote-path` and `--local-path` override the config."""
    graph.add_file("In/a.csv", b"a")
    target = tmp_path / "elsewhere"

    result = run(
        "download",
        "--config",
        config_file(tmp_path, config),
        "--remote-path",
        "In",
        "--local-path",
        str(target),
    )

    assert result.exit_code == 0
    assert (target / "a.csv").read_bytes() == b"a"


def test_upload_dry_run_flag(graph: FakeGraph, config: dict[str, Any], tmp_path: Path) -> None:
    """`--dry-run` turns on a dry run without changing the config."""
    local = Path(config["local_path"])
    local.mkdir()
    (local / "a.csv").write_bytes(b"a")

    result = run("upload", "--config", config_file(tmp_path, config), "--dry-run")

    assert result.exit_code == 0
    assert graph.files() == {}


def test_missing_local_path_fails(graph: FakeGraph, config: dict[str, Any], tmp_path: Path) -> None:
    """`download` without `local_path` exits with status 1 before any request."""
    del config["local_path"]

    result = run("download", "--config", config_file(tmp_path, config))

    assert result.exit_code == 1
    assert graph.requests == []


def test_invalid_config_fails(graph: FakeGraph, config: dict[str, Any], tmp_path: Path) -> None:
    """A value outside a setting's allowed values exits with status 1."""
    config["conflict_behavior"] = "overwrite"

    result = run("download", "--config", config_file(tmp_path, config))

    assert result.exit_code == 1
    assert graph.requests == []


def test_about() -> None:
    """`--about` reports the utility's name and capabilities."""
    result = run("--about", "--format", "json")

    assert result.exit_code == 0
    about = json.loads(result.stdout)
    assert about["name"] == "sharepoint"
    assert about["capabilities"] == ["about"]


def test_help_without_command() -> None:
    """Running without a command prints the help."""
    result = run()

    assert result.exit_code == 0
    assert "download" in result.stdout


def test_env_is_used_without_config(monkeypatch: pytest.MonkeyPatch) -> None:
    """Without `--config`, settings come from env vars, and CLI options win."""
    monkeypatch.setenv("SHAREPOINT_REMOTE_PATH", "from-env")
    monkeypatch.setenv("SHAREPOINT_RECURSIVE", "true")

    config = SharePointUtility.build_config(None, {"remote_path": "from-cli", "dry_run": None})

    assert config == {"remote_path": "from-cli", "recursive": True}


def test_env_is_ignored_with_config_file(monkeypatch: pytest.MonkeyPatch) -> None:
    """With only a config file, env vars are not read."""
    monkeypatch.setenv("SHAREPOINT_REMOTE_PATH", "from-env")

    config = SharePointUtility.build_config(_ConfigInput(config={"remote_path": "file"}), {})

    assert config == {"remote_path": "file"}


def test_meltano_yml_matches_settings() -> None:
    """The settings in meltano.yml mirror the utility's config schema."""
    meltano = yaml.safe_load((ROOT / "meltano.yml").read_text())
    plugin = meltano["plugins"]["utilities"][0]
    schema = SharePointUtility.config_jsonschema["properties"]

    settings = {s["name"]: s for s in plugin["settings"]}
    assert list(settings) == list(schema)
    for name, setting in settings.items():
        prop = schema[name]
        assert setting["label"] == prop["title"], name
        assert setting["description"] == prop["description"], name
        assert setting.get("value") == prop.get("default"), name
        assert setting.get("sensitive", False) == prop.get("secret", False), name
        if "enum" in prop:
            assert [o["value"] for o in setting["options"]] == prop["enum"], name
    assert set(plugin["commands"]) == {"download", "upload", "list"}
