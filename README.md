# Power BI Report Inventory

[![License: MIT](https://img.shields.io/badge/License-MIT-yellow.svg)](LICENSE)
[![Python 3.10+](https://img.shields.io/badge/python-3.10%2B-blue.svg)](https://www.python.org/downloads/)

Exports every Power BI report a service principal can see across the tenant to a
timestamped CSV — including which workspace folder each report sits in and
whether it is included in a published app.

Built because the Power BI REST API has no single endpoint that answers "what
reports do we actually have, and where do they live?" — folders come from the
Fabric API, app membership from the admin API, and the three have to be joined
by hand.

## Features

- Every report across every workspace the service principal can reach, in one CSV
- Workspace folder paths, including nested folders
- Whether each report is included in a published app
- Optional semantic model size (needs Premium/Fabric capacity — see limitations)
- Parallel crawl with token refresh, retries, rate limiting and per-workspace
  error isolation, so a single bad workspace cannot abort the run
- Sovereign cloud support (US Government, China) via configuration alone

## Example output

| Index | WorkspaceName | FolderPath | ReportName | IncludedInApp | SizeInMB |
| --- | --- | --- | --- | --- | --- |
| 1 | Finance | Reports/Monthly | Cash Flow | Yes | 42.18 |
| 2 | Finance | Reports/Monthly | P&L Summary | No | 18.03 |
| 3 | Operations | | BOM Master | Yes | N/A |

## Requirements

- Python 3.10 or newer (the code uses `X | None` type syntax)
- A Microsoft Entra app registration (service principal) with access to the
  Power BI workspaces you want to inventory

```powershell
git clone https://github.com/rahulchenchugari/powerbi-report-info.git
cd powerbi-report-info
pip install -r requirements.txt
```

`pyarrow` is only needed if you turn on the optional model-size lookup; the
script runs fine without it.

## Setup

Configuration is split across two files, so the secrets stay separate from the
settings:

| File | Contents | Commit it? |
| --- | --- | --- |
| `.env` | The three service principal credentials | **Never** — it is in `.gitignore` |
| `config.txt` | Everything else: workers, timeouts, paths, labels, endpoints | Yes, it holds no secrets |

1. Copy the credential template:

   ```powershell
   Copy-Item .env.example .env
   ```

2. Edit `.env`:

   ```ini
   PBI_TENANT_ID=<directory (tenant) ID>
   PBI_CLIENT_ID=<application (client) ID>
   PBI_CLIENT_SECRET=<client secret value>
   ```

3. Optionally adjust `config.txt`. It ships with every setting at its default
   value and an explanatory comment, so nothing needs changing to get started.

Settings resolve in this order, first match winning:

1. real environment variables
2. `.env`
3. `config.txt`
4. the script's built-in defaults

That means a scheduled task or CI job can inject its own values with neither
file present, and deleting a line from `config.txt` simply restores the
built-in default.

### Tenant prerequisites

| Requirement | Where | Needed for |
| --- | --- | --- |
| *Allow service principals to use Power BI APIs* | Admin portal → Tenant settings → Developer settings | Everything |
| Service principal added to each workspace (Viewer or higher) | Workspace → Manage access | Everything |
| *Allow service principals to use read-only Power BI admin APIs* | Admin portal → Tenant settings → Admin API settings | `IncludedInApp` |
| Premium / PPU / Fabric capacity | Workspace settings | `SizeInMB` |

The script degrades gracefully when these are missing: the affected column
falls back to `Unknown` or `N/A` and the run still completes.

## Running

```powershell
python ".\Power Bi Reports.py"
```

Output is written next to the script as `PowerBI_Reports_<timestamp>.csv`,
UTF-8 with a BOM so Excel renders non-ASCII report names correctly.

Exit code is `0` on success and `1` if workspaces could not be listed or any
workspace failed, so a scheduler can detect a partial run.

## Output columns

| Column | Description |
| --- | --- |
| `Index` | Sequence number within the workspace, after sorting |
| `WorkspaceName` | Workspace the report lives in |
| `FolderPath` | Full folder path, e.g. `Sales/Y2024/Q1`; blank at workspace root |
| `FolderName` | Just the innermost folder name |
| `ReportName` | Report display name |
| `IncludedInApp` | `Yes` / `No` / `Unknown` — mirrors the "Included in app" column in the workspace UI |
| `ReportLink` | Direct app.powerbi.com URL |
| `DatasetName` | Semantic model the report is built on |
| `SizeInMB` | Model size, or `N/A` (see below) |

Rows are grouped by workspace, then by folder, then alphabetically by report.

## Configuration

Nothing is hardcoded. Every setting below lives in `config.txt`, annotated
in place, and falls back to the listed default if the line is removed.
Credentials are the exception — those stay in `.env`.

**Run behaviour**

| Variable | Default | Description |
| --- | --- | --- |
| `PBI_MAX_WORKERS` | `8` | Workspaces processed in parallel |
| `PBI_OUTPUT_DIR` | script directory | Where the CSV is written |
| `PBI_CSV_PREFIX` | `PowerBI_Reports_` | Output filename prefix |
| `PBI_TIMESTAMP_FORMAT` | `%Y%m%d_%H%M%S` | `strftime` pattern in the filename |
| `PBI_CSV_ENCODING` | `utf-8-sig` | Use `utf-8` if a downstream tool rejects the BOM |
| `PBI_LOG_LEVEL` | `INFO` | `DEBUG` also logs per-workspace Fabric failures |

**Output labels**

| Variable | Default | Description |
| --- | --- | --- |
| `PBI_ROOT_FOLDER_LABEL` | *(blank)* | Shown for reports not in a folder; `(root)` is a common alternative |
| `PBI_NA_LABEL` | `N/A` | Shown when a value could not be retrieved |

**Timeouts and paging**

| Variable | Default | Description |
| --- | --- | --- |
| `PBI_CONNECT_TIMEOUT` | `5` | Connect timeout, seconds |
| `PBI_READ_TIMEOUT` | `30` | Read timeout, seconds |
| `PBI_DAX_READ_TIMEOUT` | `90` | Longer, since the size lookup runs a DAX query |
| `PBI_PAGE_SIZE` | `500` | Rows per page for `/groups` |
| `PBI_ADMIN_PAGE_SIZE` | `5000` | Rows per page for `/admin/reports` |
| `PBI_TOKEN_REFRESH_MARGIN` | `120` | Refresh the token this many seconds early |

**Model size**

| Variable | Default | Description |
| --- | --- | --- |
| `PBI_FETCH_SIZE` | `false` | Enable the model-size lookup |
| `PBI_DAX_QPM` | `100` | DAX queries per minute ceiling |

**Endpoints** — commented out in `config.txt` by default so they track the
script. Uncomment and change all six together only for a sovereign cloud
(US Government, China), where every hostname differs.

| Variable | Default |
| --- | --- |
| `PBI_AUTHORITY_HOST` | `https://login.microsoftonline.com` |
| `PBI_BASE_URL` | `https://api.powerbi.com/v1.0/myorg` |
| `PBI_SCOPE` | `https://analysis.windows.net/powerbi/api/.default` |
| `PBI_APP_BASE_URL` | `https://app.powerbi.com` |
| `PBI_FABRIC_BASE_URL` | `https://api.fabric.microsoft.com/v1` |
| `PBI_FABRIC_SCOPE` | `https://api.fabric.microsoft.com/.default` |

Invalid numeric values log a warning and fall back to the default rather than
crashing the run. The only value still in code is the size DAX expression, which
is program logic rather than a setting.

## Known limitations

### `SizeInMB` requires Premium or Fabric capacity

Semantic model size is not a property of any Power BI REST endpoint. The
[Dataset object](https://learn.microsoft.com/en-us/rest/api/power-bi/datasets/get-dataset-in-group)
has no size field at all, so it must be computed by running a DAX query with
INFO functions against the model.

Only the `executeDaxQueries` endpoint accepts INFO functions, and it requires
Premium/PPU/Fabric capacity — on a Pro workspace every call returns
`401 PowerBINotLicensedException`. The older `executeQueries` endpoint does work
on Pro but rejects INFO and DMV queries with `400`.

The lookup is therefore off by default. Set `PBI_FETCH_SIZE=true` once a
workspace is on capacity; you will also need the *Dataset Execute Queries REST
API* and *Allow XMLA endpoints and Analyze in Excel with on-premises semantic
models* tenant settings, plus read + build permission on each model.

Sizes are the sum of compressed column data and dictionaries — the same basis
VertiPaq Analyzer uses, so treat them as an estimate of in-memory size.

### `IncludedInApp` requires the read-only admin API

Publishing an app creates a *copy* of each report, so app membership is not
visible on the workspace report — no field on `/groups/{id}/reports`, the
per-report detail call, or the Fabric item exposes it. The only public link
between the two is `/admin/reports`, where app copies carry an `appId` and an
`originalReportObjectId` pointing back at the workspace original.

That endpoint needs *Allow service principals to use read-only Power BI admin
APIs*. Without it the column reads `Unknown`. The admin API is throttled to
5 requests/minute and 50/hour per tenant, so the script fetches it once per run
in pages of 5000 rather than per report.

### Workspace folders come from the Fabric API

Power BI's `/reports` endpoint has no concept of folders. Folder data is read
from the Fabric API (`workspaces/{id}/folders` and
`workspaces/{id}/items?type=Report`) using a separately scoped token, and joined
on report ID. If that scope is refused, the folder columns are blank and the run
continues. Note the Folders API is currently a preview API.

## How it works

1. Acquire client-credentials tokens for the Power BI and Fabric scopes.
2. Page `/groups` to list every visible workspace.
3. Fetch `/admin/reports` once to build the set of reports included in an app.
4. For each workspace, in parallel: list reports, list datasets, resolve folder
   paths, and optionally query model sizes.
5. Sort deterministically and write the CSV.

Design notes worth knowing before editing:

- **Nothing raises out of a worker.** `http_get` returns `None` on any failure
  and every future is wrapped, so one unreachable workspace cannot discard the
  results already collected.
- **Every request has a timeout.** Without one a stalled socket hangs a worker
  thread forever.
- **Tokens refresh mid-run.** A full-tenant crawl can outlive the ~60 minute
  token lifetime, so each request asks `TokenProvider` for a header and a `401`
  triggers one refresh-and-retry.
- **A `401` from the size lookup is not an auth failure** — on Pro capacity it
  means "not licensed", so it must not be mistaken for an expired token.

## Troubleshooting

| Symptom | Cause |
| --- | --- |
| `Missing credentials: ...` | `.env` absent or a value is blank |
| A `config.txt` change had no effect | An environment variable of the same name is set and takes precedence |
| `Fabric API unavailable` | Fabric scope refused; folder columns will be blank |
| `Admin API unavailable` | Read-only admin API setting is off; `IncludedInApp` is `Unknown` |
| `SizeInMB` all `N/A` | `PBI_FETCH_SIZE` is off, or the workspace is not on capacity |
| Workspace missing from output | Service principal is not a member of it |
| `429` responses | Automatically retried with backoff; lower `PBI_MAX_WORKERS` if persistent |

## Security

- Never commit `.env`. `config.txt` is deliberately secret-free so it can be
  committed and reviewed; keep it that way — do not move credentials into it.
- Treat any secret that has been committed or shared as
  compromised and rotate it in Entra ID → App registrations → Certificates &
  secrets.
- The exported CSV lists report names, workspace names and dataset names for the
  whole tenant. Handle it accordingly.
- Grant the service principal the least access that works — Viewer on each
  workspace is enough for everything except the optional model-size lookup.

## Contributing

Issues and pull requests are welcome. When reporting a problem, please include
the log output (set `PBI_LOG_LEVEL=DEBUG` in `config.txt`) and your Power BI
licence tier, since several behaviours differ between Pro and Premium/Fabric.

Please never paste credentials, tenant IDs or a full CSV export into an issue.

## License

[MIT](LICENSE) — free for anyone to use, modify and distribute, commercially or
otherwise.

Copyright (c) 2026 Rahul Chenchugari
