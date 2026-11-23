# utility-sharepoint

`utility-sharepoint` is a [Meltano](https://meltano.com) utility that uploads files to, and downloads files from, SharePoint Online document libraries through the [Microsoft Graph API](https://learn.microsoft.com/en-us/graph/api/resources/sharepoint). It is built on the [Meltano Singer SDK](https://sdk.meltano.com) for settings, validation and `--about`.

It copies files byte for byte, so any file type works: CSV, Excel, Parquet, PDF, images, archives, and so on. It is not an extractor or a loader and does not emit Singer messages; run it as a step before or after a pipeline, e.g. download source files for a file tap, or upload a target's output.

## Installation

Add it to a Meltano project:

```yaml
plugins:
  utilities:
  - name: sharepoint
    namespace: sharepoint
    pip_url: git+https://github.com/MeltanoLabs/utility-sharepoint.git
    executable: sharepoint
    commands:
      download:
        args: download
        description: Download the file or folder at `remote_path` into the `local_path` directory.
      upload:
        args: upload
        description: Upload the file, directory or glob at `local_path` into the `remote_path` folder.
      list:
        args: list
        description: List the file or folder contents at `remote_path`, to check paths and credentials without transferring anything.
```

Copy the `settings` block from this repository's [`meltano.yml`](meltano.yml) so that the settings are listed and validated, then install:

```bash
meltano install utility sharepoint
```

Or install the CLI on its own:

```bash
uv tool install git+https://github.com/MeltanoLabs/utility-sharepoint.git
```

## Usage

The command decides the direction; the same settings serve both:

| Command | What it does |
|:--|:--|
| `meltano invoke sharepoint:download` | Downloads the file or folder at `remote_path` into the `local_path` directory |
| `meltano invoke sharepoint:upload` | Uploads the file, directory or glob at `local_path` into the `remote_path` folder |
| `meltano invoke sharepoint:list` | Lists the file or folder contents at `remote_path` as tab-separated `type`, `size`, `last modified`, `path` lines |

`remote_path` is always the SharePoint side and `local_path` always the local side. Both can be overridden for one run, and `--dry-run` logs what would happen without changing anything:

```bash
meltano invoke sharepoint download --remote-path Inbound/2026 --local-path data/in --dry-run
```

Use it in a job or schedule like any other plugin:

```bash
meltano run sharepoint:download tap-csv target-postgres
```

```bash
meltano run tap-postgres target-csv sharepoint:upload
```

### Several folders in one project

To download from one folder and upload to another, or to transfer several folders, use [plugin inheritance](https://docs.meltano.com/concepts/plugins#plugin-inheritance) so the credentials are set once:

```yaml
plugins:
  utilities:
  - name: sharepoint
    pip_url: git+https://github.com/MeltanoLabs/utility-sharepoint.git
    config:
      site_url: https://<tenant>.sharepoint.com/sites/<site>
  - name: sharepoint-inbound
    inherit_from: sharepoint
    config:
      remote_path: Inbound
      local_path: data/in
      include_patterns: ["*.csv"]
  - name: sharepoint-outbound
    inherit_from: sharepoint
    config:
      remote_path: Outbound
      local_path: output
```

```bash
meltano run sharepoint-inbound:download tap-csv target-postgres
```

```bash
meltano invoke sharepoint-outbound:upload
```

Inherited plugins share the `sharepoint` namespace, so `SHAREPOINT_*` environment variables apply to all of them.

### Without Meltano

Settings are read from `SHAREPOINT_<SETTING>` environment variables (and a `.env` file) when no `--config` is passed, or from one or more JSON files:

```bash
sharepoint download --config config.json
```

```bash
sharepoint upload --config config.json --config ENV --local-path "output/*.csv"
```

Run `sharepoint --about` for the full list of settings.

## Authentication

Register an app in [Microsoft Entra ID](https://entra.microsoft.com) and use one of these methods. The utility picks the first that is configured, in this order:

1. **Refresh proxy:** `refresh_token` and `refresh_proxy_url` (plus `refresh_proxy_url_auth` if the proxy needs it). The refresh token is exchanged through an OAuth refresh proxy, so the client secret is not stored with the utility.
1. **Delegated:** `refresh_token` and `client_id` (plus `client_secret` for a confidential app), acting as the user who signed in. Needs the delegated Graph permissions `Files.ReadWrite.All` and `offline_access`.
1. **App-only (recommended for scheduled runs):** `tenant_id`, `client_id` and `client_secret`. Needs the Graph *application* permission `Sites.ReadWrite.All` with admin consent, or `Sites.Selected` with the app granted `write` access to just the sites it should reach. For download-only use, `Sites.Read.All` (or a `read` grant with `Sites.Selected`) is enough.

Access tokens are refreshed automatically before they expire, so long transfers do not fail part-way.

## Settings

| Setting | Required | Default | Description |
|:--|:--|:--|:--|
| `tenant_id` | For app-only | `common` | Directory (tenant) ID of the Microsoft Entra ID tenant that owns the SharePoint site |
| `client_id` | Unless using a proxy | | Application (client) ID of the app registration |
| `client_secret` | For app-only | | Client secret value of the app registration |
| `refresh_token` | For delegated or proxy | | OAuth refresh token for delegated access. Used instead of client credentials when set |
| `refresh_proxy_url` | No | | URL of an OAuth refresh proxy that exchanges `refresh_token` for an access token |
| `refresh_proxy_url_auth` | No | | `Authorization` header value sent to `refresh_proxy_url` |
| `site_url` | One of `site_url`, `site_id`, `drive_id` | | Site URL, e.g. `https://<tenant>.sharepoint.com/sites/<site>` |
| `site_id` | | | Graph site ID (`<hostname>,<site-collection-id>,<web-id>`). Takes precedence over `site_url` |
| `drive_name` | No | `Documents` | Document library name. The default library is `Documents` (URL `Shared Documents`); either works |
| `drive_id` | No | | Graph ID of the document library. Skips the site and library lookup |
| `remote_path` | No | Library root | Path in the library, e.g. `Reports/2026`: the source for `download` and `list`, the destination folder for `upload` |
| `local_path` | For `download` and `upload` | | Local directory for `download`; local file, directory or glob (e.g. `output/**/*.csv`) for `upload` |
| `include_patterns` | No | All files | Glob patterns of files to transfer from a folder, e.g. `["*.csv"]` |
| `exclude_patterns` | No | | Glob patterns of files to leave out, e.g. `["~$*"]`. Applied after `include_patterns` |
| `recursive` | No | `false` | Whether to include files in sub-folders of a source folder |
| `preserve_folder_structure` | No | `true` | Whether to recreate sub-folders at the destination, or write every file into one folder |
| `modified_since` | No | | Download only: skip files last modified before this date or date-time |
| `conflict_behavior` | No | `replace` | When the destination file exists: `replace`, `rename` (save as `name (1).ext`), `skip`, or `fail` |
| `create_missing_folders` | No | `true` | Upload only: create `remote_path` and sub-folders that do not exist |
| `delete_source_after_transfer` | No | `false` | Delete each source file after it is transferred, to move rather than copy |
| `fail_on_no_files` | No | `false` | Exit with an error when no files match, instead of logging a warning |
| `dry_run` | No | `false` | Only log what would be transferred |
| `chunk_size_mb` | No | `10` | Chunk size in MiB for streaming downloads and upload sessions (1 to 60) |
| `request_timeout` | No | `300` | Seconds to wait for each Graph request |
| `max_retries` | No | `5` | Retries after throttling (`429`) or server errors (`5xx`), honouring `Retry-After` |

Settings can be supplied through environment variables prefixed with `SHAREPOINT_` (see [`.env.example`](.env.example)).

## Behaviour

- **Selecting files.** When the source is a folder, every file in it is transferred, filtered by `include_patterns` and `exclude_patterns`. Each pattern is matched, case-insensitively, against both the file name and the path relative to the source folder, so `*.csv` matches at any depth and `exports/*.csv` only inside `exports`. A single file named in `remote_path` or `local_path` is always transferred, without the patterns.
- **Large files.** Downloads are streamed to disk in `chunk_size_mb` chunks, and written to a temporary file that is renamed into place only once complete, so a failed run never leaves a partial file. Uploads up to 4 MiB use a single request; larger files use a Graph [upload session](https://learn.microsoft.com/en-us/graph/api/driveitem-createuploadsession), which is cancelled if the upload fails.
- **Conflicts.** `replace`, `rename` and `fail` are applied by SharePoint on upload and by the utility on download. `skip` checks whether the destination exists first.
- **Deleting sources.** With `delete_source_after_transfer`, each file is deleted only after it has been transferred successfully. Files deleted from SharePoint go to the site recycle bin and can be restored from there.
- **Throttling.** SharePoint throttles heavy use with `429` and `503` responses. Requests are retried up to `max_retries` times, waiting for the `Retry-After` interval.
- **Exit status.** The command exits with status `1` and logs the reason for a missing path, invalid settings, failed authentication or failed request, so a job stops at that step.

## Development

```bash
uv sync
```

```bash
uv run pytest
```

```bash
uvx --with=tox-uv tox -e typing
```

To try the utility against a real site, copy `.env.example` to `.env`, fill in the credentials, and run it through Meltano:

```bash
meltano install
```

```bash
meltano invoke sharepoint:list
```
