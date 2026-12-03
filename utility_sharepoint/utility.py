"""The `sharepoint` utility: settings and command line interface."""

from __future__ import annotations

import sys
from typing import TYPE_CHECKING, Any, ClassVar

import click
from singer_sdk import typing as th
from singer_sdk.exceptions import ConfigValidationError
from singer_sdk.helpers.capabilities import PluginCapabilities
from singer_sdk.plugin_base import PluginBase, _ConfigInput

from utility_sharepoint import transfer
from utility_sharepoint.client import GraphClient, SharePointError

if sys.version_info >= (3, 12):
    from typing import override
else:
    from typing_extensions import override

if TYPE_CHECKING:
    from collections.abc import Mapping

CONFLICT_BEHAVIORS = ["replace", "rename", "skip", "fail"]


class SharePointUtility(PluginBase):
    """Upload files to, and download files from, a SharePoint document library."""

    name = "sharepoint"
    package_name = "utility-sharepoint"

    # Stream maps, flattening and batching do not apply to a file transfer utility.
    capabilities: ClassVar = [PluginCapabilities.ABOUT]

    config_jsonschema: ClassVar[dict] = th.PropertiesList(
        # Authentication
        th.Property(
            "tenant_id",
            th.StringType,
            title="Tenant ID",
            description=(
                "Directory (tenant) ID of the Microsoft Entra ID tenant that owns the "
                "SharePoint site, e.g. `00000000-0000-0000-0000-000000000000`. Required for "
                "client credentials. For refresh tokens, defaults to `common`."
            ),
        ),
        th.Property(
            "client_id",
            th.StringType,
            title="Client ID",
            description=(
                "Application (client) ID of the Microsoft Entra ID app registration used to "
                "call Microsoft Graph. Required unless a `refresh_proxy_url` is set."
            ),
        ),
        th.Property(
            "client_secret",
            th.StringType,
            secret=True,
            title="Client Secret",
            description=(
                "Client secret value of the app registration. Required for app-only access "
                "(client credentials grant), which needs the Graph application permission "
                "`Sites.ReadWrite.All`, or `Sites.Selected` with access granted to the site."
            ),
        ),
        th.Property(
            "refresh_token",
            th.StringType,
            secret=True,
            title="Refresh Token",
            description=(
                "OAuth refresh token for delegated access as a user, with the scopes "
                "`Files.ReadWrite.All` and `offline_access`. Needs the `client_id` of the app "
                "the token was issued to (plus `client_secret` for a web app, and `tenant_id` "
                "for a single-tenant app), unless `refresh_proxy_url` is set. When set, it is "
                "used instead of the client credentials grant."
            ),
        ),
        th.Property(
            "refresh_proxy_url",
            th.URIType,
            title="Refresh Proxy URL",
            description=(
                "URL of an OAuth refresh proxy that exchanges `refresh_token` for an access "
                "token, so the app's client secret does not need to be configured here. The "
                "proxy is sent a JSON body with `grant_type` and `refresh_token`."
            ),
        ),
        th.Property(
            "refresh_proxy_url_auth",
            th.StringType,
            secret=True,
            title="Refresh Proxy URL Auth",
            description=(
                "Value of the `Authorization` header sent to `refresh_proxy_url`, e.g. "
                "`Bearer <token>`."
            ),
        ),
        # Location
        th.Property(
            "site_url",
            th.URIType,
            title="Site URL",
            description=(
                "URL of the SharePoint site, e.g. `https://<tenant>.sharepoint.com/sites/<site>`. "
                "Use the root URL `https://<tenant>.sharepoint.com` for the root site. "
                "Either this or `site_id` is required, unless `drive_id` is set."
            ),
        ),
        th.Property(
            "site_id",
            th.StringType,
            title="Site ID",
            description=(
                "Microsoft Graph ID of the SharePoint site, in the form "
                "`<hostname>,<site-collection-id>,<web-id>`. Takes precedence over `site_url`."
            ),
        ),
        th.Property(
            "drive_name",
            th.StringType,
            default="Documents",
            title="Document Library",
            description=(
                "Name of the document library on the site. The default library is called "
                "`Documents` (its URL ends in `Shared Documents`); either name is accepted. "
                "Ignored when `drive_id` is set."
            ),
        ),
        th.Property(
            "drive_id",
            th.StringType,
            title="Drive ID",
            description=(
                "Microsoft Graph ID of the document library. When set, the site and "
                "`drive_name` are not looked up."
            ),
        ),
        # Paths
        th.Property(
            "remote_path",
            th.StringType,
            default="",
            title="Remote Path",
            description=(
                "Path in the document library, relative to its root, e.g. `Reports/2026`. "
                "`download` and `list` read the file or folder at this path; `upload` writes "
                "into this folder. Leave empty for the root of the library. Can be "
                "overridden with `--remote-path`."
            ),
        ),
        th.Property(
            "local_path",
            th.StringType,
            title="Local Path",
            description=(
                "Path on the local machine, required for `download` and `upload` (not for "
                "`list`). `download` writes into this directory, creating "
                "it if needed. `upload` reads this file, directory, or glob pattern (e.g. "
                "`output/*.csv` or `output/**/*.parquet`). Relative paths are resolved "
                "from the working directory, which is the project root under Meltano. Can "
                "be overridden with `--local-path`."
            ),
        ),
        # Selection
        th.Property(
            "include_patterns",
            th.ArrayType(th.StringType),
            title="Include Patterns",
            description=(
                "Glob patterns of files to transfer when the source is a folder, e.g. "
                '`["*.csv", "*.xlsx"]`. Each is matched, case-insensitively, against the file '
                "name and the path relative to the source folder. Defaults to every file."
            ),
        ),
        th.Property(
            "exclude_patterns",
            th.ArrayType(th.StringType),
            title="Exclude Patterns",
            description=(
                "Glob patterns of files to leave out when the source is a folder, e.g. "
                '`["~$*", "*.tmp"]`. Matched like `include_patterns`, and applied after them.'
            ),
        ),
        th.Property(
            "recursive",
            th.BooleanType,
            default=False,
            title="Recursive",
            description=(
                "Whether to include files in sub-folders when the source is a folder. Has no "
                "effect on glob patterns, where `**` controls depth."
            ),
        ),
        th.Property(
            "preserve_folder_structure",
            th.BooleanType,
            default=True,
            title="Preserve Folder Structure",
            description=(
                "Whether to recreate sub-folders at the destination. When false, every file "
                "is written directly into the destination folder, and files with the same "
                "name are handled by `conflict_behavior`."
            ),
        ),
        th.Property(
            "modified_since",
            th.DateTimeType,
            title="Modified Since",
            description=(
                "Download only: skip files last modified before this ISO 8601 date or "
                "date-time, e.g. `2026-01-01` or `2026-01-01T09:00:00Z`. Values without a "
                "time zone are taken as UTC."
            ),
        ),
        # Behaviour
        th.Property(
            "conflict_behavior",
            th.StringType(allowed_values=CONFLICT_BEHAVIORS),
            default="replace",
            title="Conflict Behavior",
            description=(
                "What to do when a file already exists at the destination: `replace` "
                "overwrites it, `rename` keeps both by saving the new file as `name (1).ext`, "
                "`skip` leaves the existing file and moves on, and `fail` stops with an error."
            ),
        ),
        th.Property(
            "create_missing_folders",
            th.BooleanType,
            default=True,
            title="Create Missing Folders",
            description=(
                "Upload only: whether to create `remote_path` and any sub-folders that do not "
                "exist yet. When false, uploading into a missing folder fails."
            ),
        ),
        th.Property(
            "delete_source_after_transfer",
            th.BooleanType,
            default=False,
            title="Delete Source After Transfer",
            description=(
                "Whether to delete each source file once it has been transferred, to move "
                "files rather than copy them. Downloaded files are deleted from SharePoint "
                "(to the site recycle bin); uploaded files are deleted from the local disk."
            ),
        ),
        th.Property(
            "fail_on_no_files",
            th.BooleanType,
            default=False,
            title="Fail On No Files",
            description=(
                "Whether to exit with an error when no files match the path and patterns. "
                "When false, a warning is logged and the command succeeds."
            ),
        ),
        th.Property(
            "dry_run",
            th.BooleanType,
            default=False,
            title="Dry Run",
            description=(
                "Whether to only log what would be transferred, without uploading, "
                "downloading, creating folders or deleting anything. Can be turned on with "
                "`--dry-run`."
            ),
        ),
        # Performance and reliability
        th.Property(
            "chunk_size_mb",
            th.IntegerType(minimum=1, maximum=60),
            default=10,
            title="Chunk Size (MB)",
            description=(
                "Size of each chunk, in MiB, when streaming downloads and when uploading "
                "files larger than 4 MiB through an upload session. Rounded down to a "
                "multiple of 320 KiB, as Graph requires. Maximum 60."
            ),
        ),
        th.Property(
            "request_timeout",
            th.IntegerType(minimum=1),
            default=300,
            title="Request Timeout",
            description="Seconds to wait for each request to Microsoft Graph before failing.",
        ),
        th.Property(
            "max_retries",
            th.IntegerType(minimum=0),
            default=5,
            title="Max Retries",
            description=(
                "How many times to retry a request after throttling (`429`) or a server "
                "error (`5xx`), honouring the `Retry-After` header."
            ),
        ),
    ).to_dict()

    # Commands

    @classmethod
    def build_config(
        cls,
        config_input: _ConfigInput | None,
        overrides: dict[str, Any],
    ) -> dict[str, Any]:
        """Merge config files, environment variables and command line overrides.

        Environment variables (prefixed `SHAREPOINT_`, and read from a `.env` file if
        present) are used when `--config=ENV` is passed or when no `--config` is passed at
        all. Command line options take precedence over both.

        Args:
            config_input: The parsed `--config` options.
            overrides: Command line options that were set.

        Returns:
            The merged config.
        """
        config_input = config_input or _ConfigInput()
        config = dict(config_input.config)
        if config_input.parse_env or not (config_input.config or config_input.parse_env):
            config.update(cls._env_var_config)
        config.update({k: v for k, v in overrides.items() if v is not None})
        return config

    @override
    @classmethod
    def get_singer_command(cls) -> click.Command:
        """Return the `sharepoint` command group in place of the SDK's single command.

        Returns:
            The command group.
        """
        return main

    def client(self) -> GraphClient:
        """Return a Graph client for this utility's config.

        Returns:
            The client.
        """
        return GraphClient(self.config)


def _require_local_path(config: Mapping[str, Any]) -> None:
    """Fail with a clear message when `download` or `upload` has no `local_path`."""
    if not config.get("local_path"):
        msg = "`local_path` is required: set it in the config or pass `--local-path`"
        raise SharePointError(msg)


def _execute(
    action: str,
    config_input: _ConfigInput | None,
    overrides: dict[str, Any],
) -> None:
    """Validate the config and run one command, exiting with status 1 on a handled error."""
    logger = SharePointUtility.logger
    try:
        utility = SharePointUtility(
            config=SharePointUtility.build_config(config_input, overrides),
            parse_env_config=False,
            validate_config=True,
        )
        config = utility.config
        client = utility.client()
        if action == "list":
            for item in transfer.list_items(client, config):
                kind = "folder" if item.is_folder else "file"
                click.echo(f"{kind}\t{item.size}\t{item.last_modified}\t{item.path or '/'}")
            return
        _require_local_path(config)
        if action == "download":
            transfer.download(client, config)
        else:
            transfer.upload(client, config)
    except ConfigValidationError as exc:
        for error in exc.errors:
            logger.error(error)  # noqa: TRY400
        logger.error("Config validation failed")  # noqa: TRY400
        sys.exit(1)
    except SharePointError as exc:
        logger.error("%s", exc)  # noqa: TRY400
        sys.exit(1)


CONFIG_OPTION = click.option(
    "--config",
    "config_input",
    multiple=True,
    type=click.STRING,
    callback=SharePointUtility.cb_config,
    help=(
        "Configuration file location, or 'ENV' to use environment variables. Can be "
        "repeated. Defaults to environment variables when omitted."
    ),
)
REMOTE_PATH_OPTION = click.option(
    "--remote-path",
    default=None,
    help="Path in the document library. Overrides the `remote_path` setting.",
)
LOCAL_PATH_OPTION = click.option(
    "--local-path",
    default=None,
    help="Local file, directory or glob. Overrides the `local_path` setting.",
)
DRY_RUN_OPTION = click.option(
    "--dry-run",
    is_flag=True,
    default=None,
    help="Only log what would be transferred. Overrides the `dry_run` setting.",
)


@click.group(
    name=SharePointUtility.name,
    invoke_without_command=True,
    context_settings={"help_option_names": ["--help"]},
)
@click.option(
    "--version",
    is_flag=True,
    is_eager=True,
    expose_value=False,
    callback=SharePointUtility.cb_version,
    help="Display the package version.",
)
@click.option("--about", is_flag=True, help="Display package metadata and settings.")
@click.option(
    "--format",
    "about_format",
    type=click.Choice(["json", "markdown"], case_sensitive=False),
    default=None,
    help="Specify output style for --about.",
)
@click.pass_context
def main(ctx: click.Context, *, about: bool, about_format: str | None) -> None:
    """Upload files to, and download files from, a SharePoint document library."""
    if about:
        SharePointUtility.print_about(about_format)
        ctx.exit()
    if ctx.invoked_subcommand is None:
        click.echo(ctx.get_help())


@main.command()
@CONFIG_OPTION
@REMOTE_PATH_OPTION
@LOCAL_PATH_OPTION
@DRY_RUN_OPTION
def download(
    config_input: _ConfigInput,
    remote_path: str | None,
    local_path: str | None,
    dry_run: bool | None,  # noqa: FBT001
) -> None:
    """Download the file or folder at `remote_path` into the `local_path` directory."""
    _execute(
        "download",
        config_input,
        {"remote_path": remote_path, "local_path": local_path, "dry_run": dry_run},
    )


@main.command()
@CONFIG_OPTION
@REMOTE_PATH_OPTION
@LOCAL_PATH_OPTION
@DRY_RUN_OPTION
def upload(
    config_input: _ConfigInput,
    remote_path: str | None,
    local_path: str | None,
    dry_run: bool | None,  # noqa: FBT001
) -> None:
    """Upload the file, directory or glob at `local_path` into the `remote_path` folder."""
    _execute(
        "upload",
        config_input,
        {"remote_path": remote_path, "local_path": local_path, "dry_run": dry_run},
    )


@main.command(name="list")
@CONFIG_OPTION
@REMOTE_PATH_OPTION
@click.option(
    "--recursive",
    is_flag=True,
    default=None,
    help="Include the contents of sub-folders. Overrides the `recursive` setting.",
)
def list_command(
    config_input: _ConfigInput,
    remote_path: str | None,
    recursive: bool | None,  # noqa: FBT001
) -> None:
    """List the file or folder contents at `remote_path` as tab-separated lines.

    Each line holds the type (`file` or `folder`), size in bytes, last modified time and
    path relative to the library root.
    """
    _execute("list", config_input, {"remote_path": remote_path, "recursive": recursive})
