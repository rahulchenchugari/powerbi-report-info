"""Export an inventory of every Power BI report the service principal can see. See README.md."""

import csv
import io
import logging
import os
import sys
import threading
import time
from concurrent.futures import ThreadPoolExecutor, as_completed
from dataclasses import dataclass
from datetime import datetime
from pathlib import Path

import msal
import requests
from dotenv import load_dotenv
from requests.adapters import HTTPAdapter
from urllib3.util.retry import Retry

SCRIPT_DIR = Path(__file__).parent

# Credentials in .env (secret), all other settings in config.txt (safe to commit).
ENV_FILE = SCRIPT_DIR / ".env"
CONFIG_FILE = SCRIPT_DIR / "config.txt"

# First source to define a key wins: environment > .env > config.txt > defaults below.
load_dotenv(ENV_FILE, override=False)
load_dotenv(CONFIG_FILE, override=False)

# =====================================
# Configuration
# =====================================


def env_str(name: str, default: str) -> str:
    """Read a string setting, honouring an explicitly empty value."""
    value = os.getenv(name)
    return default if value is None else value.strip()


def env_int(name: str, default: int, minimum: int = 1) -> int:
    """Read an integer setting, falling back to the default if it is not usable."""
    raw = os.getenv(name)
    if raw is None or not raw.strip():
        return default
    try:
        value = int(raw.strip())
    except ValueError:
        log.warning("%s=%r is not a whole number; using %d", name, raw, default)
        return default
    if value < minimum:
        log.warning("%s=%d is below the minimum; using %d", name, value, minimum)
        return minimum
    return value


def env_bool(name: str, default: bool) -> bool:
    """Read a boolean setting."""
    raw = os.getenv(name)
    if raw is None or not raw.strip():
        return default
    return raw.strip().lower() in {"1", "true", "yes", "on"}


log = logging.getLogger("pbi-inventory")

# Endpoints: override all six together only for a sovereign cloud.
AUTHORITY_HOST = env_str("PBI_AUTHORITY_HOST", "https://login.microsoftonline.com")
BASE_URL = env_str("PBI_BASE_URL", "https://api.powerbi.com/v1.0/myorg")
POWERBI_SCOPE = [env_str("PBI_SCOPE", "https://analysis.windows.net/powerbi/api/.default")]
APP_BASE_URL = env_str("PBI_APP_BASE_URL", "https://app.powerbi.com")

# Workspace folders exist only in the Fabric API, not the Power BI one.
FABRIC_BASE_URL = env_str("PBI_FABRIC_BASE_URL", "https://api.fabric.microsoft.com/v1")
FABRIC_SCOPE = [env_str("PBI_FABRIC_SCOPE", "https://api.fabric.microsoft.com/.default")]

MAX_WORKERS = env_int("PBI_MAX_WORKERS", 8)
OUTPUT_DIR = Path(env_str("PBI_OUTPUT_DIR", str(SCRIPT_DIR)) or SCRIPT_DIR)
CSV_PREFIX = env_str("PBI_CSV_PREFIX", "PowerBI_Reports_")
TIMESTAMP_FORMAT = env_str("PBI_TIMESTAMP_FORMAT", "%Y%m%d_%H%M%S")
LOG_LEVEL = env_str("PBI_LOG_LEVEL", "INFO").upper()

# (connect, read) seconds; without these a stalled socket hangs a worker forever.
REQUEST_TIMEOUT = (
    env_int("PBI_CONNECT_TIMEOUT", 5),
    env_int("PBI_READ_TIMEOUT", 30),
)
DAX_READ_TIMEOUT = env_int("PBI_DAX_READ_TIMEOUT", 90)

PAGE_SIZE = env_int("PBI_PAGE_SIZE", 500)
ADMIN_PAGE_SIZE = env_int("PBI_ADMIN_PAGE_SIZE", 5000)
TOKEN_REFRESH_MARGIN = env_int("PBI_TOKEN_REFRESH_MARGIN", 120)
ROOT_FOLDER_LABEL = env_str("PBI_ROOT_FOLDER_LABEL", "")
NA_LABEL = env_str("PBI_NA_LABEL", "N/A")
CSV_ENCODING = env_str("PBI_CSV_ENCODING", "utf-8-sig")

# Off by default: needs Premium/Fabric capacity, else one failing call per model.
FETCH_MODEL_SIZE = env_bool("PBI_FETCH_SIZE", False)
DAX_QUERIES_PER_MINUTE = env_int("PBI_DAX_QPM", 100)

# Compressed column data plus dictionaries, the basis VertiPaq Analyzer uses.
MODEL_SIZE_DAX = (
    'EVALUATE ROW("SizeInMB", DIVIDE('
    "SUMX(INFO.STORAGETABLECOLUMNSEGMENTS(), [USED_SIZE]) + "
    "SUMX(INFO.STORAGETABLECOLUMNS(), [DICTIONARY_SIZE]), 1048576))"
)


def load_config() -> tuple[str, str, str]:
    """Read credentials from .env / the environment, failing loudly if incomplete."""
    missing = []
    values = {}
    for name in ("PBI_TENANT_ID", "PBI_CLIENT_ID", "PBI_CLIENT_SECRET"):
        value = os.getenv(name, "").strip()
        if not value:
            missing.append(name)
        values[name] = value

    if missing:
        hint = (
            f"{ENV_FILE} was not found — copy .env.example to .env and fill it in."
            if not ENV_FILE.exists()
            else f"Add them to {ENV_FILE}."
        )
        raise SystemExit(f"Missing credentials: {', '.join(missing)}\n{hint}")

    return values["PBI_TENANT_ID"], values["PBI_CLIENT_ID"], values["PBI_CLIENT_SECRET"]


# =====================================
# Auth
# =====================================


def build_msal_app(
    tenant_id: str, client_id: str, client_secret: str
) -> msal.ConfidentialClientApplication:
    """Build the shared MSAL app both token providers draw from."""
    return msal.ConfidentialClientApplication(
        client_id,
        authority=f"{AUTHORITY_HOST}/{tenant_id}",
        client_credential=client_secret,
    )


class TokenProvider:
    """Thread-safe client-credentials token for one scope, refreshed before expiry."""

    def __init__(self, app: msal.ConfidentialClientApplication, scope: list[str]):
        self._app = app
        self._scope = scope
        self._lock = threading.Lock()
        self._token: str | None = None
        self._expires_at = 0.0

    def auth_header(self) -> dict[str, str]:
        """Return a bearer header, acquiring or refreshing the token as needed."""
        with self._lock:
            if self._token is None or time.monotonic() >= self._expires_at:
                self._acquire()
            return {"Authorization": f"Bearer {self._token}"}

    def invalidate(self) -> None:
        """Force the next request to acquire a fresh token (used after a 401)."""
        with self._lock:
            self._expires_at = 0.0

    def probe(self) -> str | None:
        """Return None if the scope is usable, else the error, to check it once up front."""
        try:
            self.auth_header()
        except RuntimeError as exc:
            return str(exc)
        return None

    def _acquire(self) -> None:
        result = self._app.acquire_token_for_client(scopes=self._scope)
        if "access_token" not in result:
            raise RuntimeError(
                "Authentication failed: "
                f"{result.get('error')}: {result.get('error_description')}"
            )
        self._token = result["access_token"]
        expires_in = int(result.get("expires_in", 3600))
        self._expires_at = time.monotonic() + max(expires_in - TOKEN_REFRESH_MARGIN, 60)


# =====================================
# API helpers
# =====================================


def build_session() -> requests.Session:
    """Session with pooled connections and retries on throttling and 5xx."""
    retry_strategy = Retry(
        total=5,
        backoff_factor=1,
        status_forcelist=[429, 500, 502, 503, 504],
        allowed_methods=["GET"],
        # Hand the failed response back instead of raising, so http_get can log it.
        raise_on_status=False,
        respect_retry_after_header=True,
    )
    adapter = HTTPAdapter(
        pool_connections=MAX_WORKERS,
        pool_maxsize=MAX_WORKERS,
        max_retries=retry_strategy,
    )
    session = requests.Session()
    session.mount("https://", adapter)
    return session


def http_get(
    session: requests.Session,
    tokens: TokenProvider,
    url: str,
    params: dict | None = None,
    quiet_statuses: tuple[int, ...] = (),
) -> dict | None:
    """GET a JSON endpoint, returning None on any failure so one workspace cannot abort the crawl."""
    path = url.replace(BASE_URL + "/", "").replace(FABRIC_BASE_URL + "/", "")

    for attempt in range(2):
        try:
            resp = session.get(
                url,
                headers=tokens.auth_header(),
                params=params,
                timeout=REQUEST_TIMEOUT,
            )
        except requests.RequestException as exc:
            log.warning("GET %s failed: %s", path, exc)
            return None

        # A 401 mid-crawl means the token aged out; refresh once and retry.
        if resp.status_code == 401 and attempt == 0:
            log.info("Token rejected on %s; refreshing", path)
            tokens.invalidate()
            continue

        if not resp.ok:
            level = (
                logging.DEBUG if resp.status_code in quiet_statuses else logging.WARNING
            )
            log.log(level, "GET %s -> %s: %s", path, resp.status_code, resp.text[:200])
            return None

        try:
            return resp.json()
        except ValueError:
            log.warning("GET %s returned non-JSON body", path)
            return None

    return None


def api_get(
    session: requests.Session,
    tokens: TokenProvider,
    path: str,
    params: dict | None = None,
) -> dict | None:
    """GET from the Power BI REST API."""
    return http_get(session, tokens, f"{BASE_URL}/{path}", params)


class RateLimiter:
    """Spaces calls out so N worker threads share one requests-per-minute budget."""

    def __init__(self, per_minute: int):
        self._interval = 60.0 / max(per_minute, 1)
        self._lock = threading.Lock()
        self._next_slot = 0.0

    def acquire(self) -> None:
        """Block until this thread's slot in the budget comes up."""
        with self._lock:
            now = time.monotonic()
            wait = max(0.0, self._next_slot - now)
            self._next_slot = max(now, self._next_slot) + self._interval
        if wait:
            time.sleep(wait)


def api_get_all(
    session: requests.Session, tokens: TokenProvider, path: str
) -> list[dict] | None:
    """Page a Power BI collection endpoint ($top/$skip) until it runs out of rows."""
    items: list[dict] = []
    skip = 0

    while True:
        payload = api_get(
            session, tokens, path, params={"$top": PAGE_SIZE, "$skip": skip}
        )
        if payload is None:
            # Partial results are worse than a clear failure for the caller.
            return None

        page = payload.get("value", [])
        items.extend(page)
        if len(page) < PAGE_SIZE:
            return items
        skip += len(page)


def fabric_get_all(
    session: requests.Session,
    tokens: TokenProvider,
    path: str,
    params: dict | None = None,
) -> list[dict] | None:
    """Page a Fabric collection endpoint, which uses continuationToken, not $skip."""
    items: list[dict] = []
    query = dict(params or {})

    while True:
        payload = http_get(
            session,
            tokens,
            f"{FABRIC_BASE_URL}/{path}",
            params=query,
            # 401/403/404 here just mean "no Fabric visibility on this workspace".
            quiet_statuses=(401, 403, 404),
        )
        if payload is None:
            return None

        items.extend(payload.get("value", []))
        token = payload.get("continuationToken")
        if not token:
            return items
        query["continuationToken"] = token


# =====================================
# Core logic
# =====================================


@dataclass(frozen=True)
class Crawl:
    """Everything a workspace worker needs, so signatures stay readable."""

    session: requests.Session
    tokens: TokenProvider
    fabric_tokens: TokenProvider | None
    limiter: RateLimiter
    # None when the admin API is unavailable, which separates "No" from "Unknown".
    app_report_ids: frozenset[str] | None


def fetch_app_report_ids(
    session: requests.Session, tokens: TokenProvider
) -> frozenset[str] | None:
    """Collect workspace report IDs published in an app, or None if the admin API is unavailable."""
    app_report_ids: set[str] = set()
    skip = 0

    while True:
        payload = api_get(
            session,
            tokens,
            "admin/reports",
            params={"$top": ADMIN_PAGE_SIZE, "$skip": skip},
        )
        if payload is None:
            return None

        page = payload.get("value", [])
        for report in page:
            # An app copy carries appId plus a pointer back at the workspace original.
            original_id = report.get("originalReportObjectId")
            if report.get("appId") and original_id:
                app_report_ids.add(original_id)

        if len(page) < ADMIN_PAGE_SIZE:
            return frozenset(app_report_ids)
        skip += len(page)


def parse_arrow_scalar(content: bytes) -> float | None:
    """Pull the single value out of an Apache Arrow IPC response."""
    import pyarrow as pa  # Lazy: only needed when FETCH_MODEL_SIZE is on.

    stream = io.BytesIO(content)
    while stream.tell() < len(content):
        try:
            reader = pa.ipc.open_stream(stream)
            table = reader.read_all()
        except pa.ArrowInvalid:
            break

        metadata = {
            k.decode(): v.decode() for k, v in (reader.schema.metadata or {}).items()
        }
        # Query errors arrive as an error rowset under HTTP 200, not as a bad status.
        if metadata.get("IsError") == "true":
            raise RuntimeError(metadata.get("FaultString", "DAX query failed"))

        columns = table.to_pydict()
        for values in columns.values():
            if values and values[0] is not None:
                return float(values[0])

    return None


def fetch_model_size(
    session: requests.Session,
    tokens: TokenProvider,
    limiter: RateLimiter,
    ws_id: str,
    dataset_id: str,
    dataset_name: str,
) -> float | str:
    """Run the VertiPaq size DAX against one semantic model, or NA_LABEL on any failure."""
    limiter.acquire()
    url = f"{BASE_URL}/groups/{ws_id}/datasets/{dataset_id}/executeDaxQueries"

    try:
        resp = session.post(
            url,
            headers=tokens.auth_header(),
            json={"query": MODEL_SIZE_DAX, "queryTimeout": 60},
            timeout=(REQUEST_TIMEOUT[0], DAX_READ_TIMEOUT),
        )
    except requests.RequestException as exc:
        log.warning("Size query failed for %s: %s", dataset_name, exc)
        return NA_LABEL

    if not resp.ok:
        # A 401 here means the workspace is Pro, not that the token is bad.
        log.warning(
            "Size query for %s -> %s: %s",
            dataset_name,
            resp.status_code,
            resp.text[:160],
        )
        return NA_LABEL

    try:
        size = parse_arrow_scalar(resp.content)
    except (RuntimeError, ImportError) as exc:
        log.warning("Size query for %s returned an error: %s", dataset_name, exc)
        return NA_LABEL

    return round(size, 2) if size is not None else NA_LABEL


def build_folder_paths(folders: list[dict]) -> dict[str, str]:
    """Map folderId to its full path, e.g. "Sales/Y2024/Q1"."""
    by_id = {f["id"]: f for f in folders if f.get("id")}
    paths: dict[str, str] = {}

    for folder_id in by_id:
        segments = []
        current: str | None = folder_id
        seen: set[str] = set()
        # `seen` makes a malformed parent cycle terminate rather than hang.
        while current and current in by_id and current not in seen:
            seen.add(current)
            segments.append(by_id[current].get("displayName") or current)
            current = by_id[current].get("parentFolderId")
        paths[folder_id] = "/".join(reversed(segments))

    return paths


def fetch_folder_map(
    session: requests.Session, fabric_tokens: TokenProvider, ws_id: str, ws_name: str
) -> dict[str, str]:
    """Map reportId to folder path, empty when there are no folders or no Fabric access."""
    folders = fabric_get_all(session, fabric_tokens, f"workspaces/{ws_id}/folders")
    if folders is None:
        log.debug("Workspace %s: folders unavailable via Fabric API", ws_name)
        return {}
    if not folders:
        # Nothing is foldered here, so the items call would tell us nothing.
        return {}

    items = fabric_get_all(
        session, fabric_tokens, f"workspaces/{ws_id}/items", {"type": "Report"}
    )
    if items is None:
        log.debug("Workspace %s: items unavailable via Fabric API", ws_name)
        return {}

    paths = build_folder_paths(folders)
    return {
        item["id"]: paths.get(item.get("folderId"), ROOT_FOLDER_LABEL)
        for item in items
        if item.get("id")
    }


def fetch_workspace_reports(crawl: Crawl, ws: dict) -> list[dict]:
    """Fetch, enrich, sort and index every report in a single workspace."""
    session, tokens = crawl.session, crawl.tokens
    ws_id = ws["id"]
    ws_name = ws.get("name") or ws_id
    log.info("Processing workspace: %s", ws_name)

    reports_payload = api_get(session, tokens, f"groups/{ws_id}/reports")
    if reports_payload is None:
        log.warning("Skipping workspace %s: reports could not be listed", ws_name)
        return []

    reports = reports_payload.get("value", [])
    if not reports:
        return []

    # Missing datasets cost sizes, not reports, so carry on with an empty map.
    datasets_payload = api_get(session, tokens, f"groups/{ws_id}/datasets")
    if datasets_payload is None:
        log.warning("Workspace %s: datasets unavailable", ws_name)
        datasets = []
    else:
        datasets = datasets_payload.get("value", [])

    dataset_dict = {ds["id"]: ds for ds in datasets if ds.get("id")}

    folder_map = (
        fetch_folder_map(session, crawl.fabric_tokens, ws_id, ws_name)
        if crawl.fabric_tokens is not None
        else {}
    )

    # One size query per model, not per report, since reports often share one.
    size_map: dict[str, float | str] = {}
    if FETCH_MODEL_SIZE:
        referenced = {
            r["datasetId"] for r in reports if r.get("datasetId") in dataset_dict
        }
        for dataset_id in referenced:
            size_map[dataset_id] = fetch_model_size(
                session,
                tokens,
                crawl.limiter,
                ws_id,
                dataset_id,
                dataset_dict[dataset_id].get("name", dataset_id),
            )

    rows = []
    for report in reports:
        report_id = report.get("id")
        if not report_id:
            continue

        folder_path = folder_map.get(report_id, ROOT_FOLDER_LABEL)
        dataset = dataset_dict.get(report.get("datasetId")) or {}

        # Mirrors the "Included in app" column in the Power BI workspace UI.
        if crawl.app_report_ids is None:
            included_in_app = "Unknown"
        else:
            included_in_app = "Yes" if report_id in crawl.app_report_ids else "No"

        rows.append(
            {
                "WorkspaceName": ws_name,
                "FolderPath": folder_path,
                "FolderName": folder_path.rsplit("/", 1)[-1],
                "ReportName": report.get("name", "(unnamed)"),
                "IncludedInApp": included_in_app,
                "ReportLink": f"{APP_BASE_URL}/groups/{ws_id}/reports/{report_id}",
                "DatasetName": dataset.get("name", ""),
                "SizeInMB": size_map.get(report.get("datasetId"), NA_LABEL),
            }
        )

    # Group folders together, then order reports alphabetically inside each.
    rows.sort(key=lambda row: (row["FolderPath"].lower(), row["ReportName"].lower()))

    for idx, row in enumerate(rows, start=1):
        row["Index"] = idx

    return rows


def write_csv(rows: list[dict], path: Path) -> None:
    """Write the inventory rows to CSV."""
    columns = [
        "Index",
        "WorkspaceName",
        "FolderPath",
        "FolderName",
        "ReportName",
        "IncludedInApp",
        "ReportLink",
        "DatasetName",
        "SizeInMB",
    ]
    with path.open("w", newline="", encoding=CSV_ENCODING) as handle:
        writer = csv.DictWriter(handle, fieldnames=columns, extrasaction="ignore")
        writer.writeheader()
        writer.writerows(rows)


# =====================================
# Main
# =====================================


def main() -> int:
    """Crawl every visible workspace and export the inventory. Returns the exit code."""
    logging.basicConfig(
        level=getattr(logging, LOG_LEVEL, logging.INFO),
        format="%(asctime)s %(levelname)-7s %(message)s",
        datefmt="%H:%M:%S",
    )

    tenant_id, client_id, client_secret = load_config()
    app = build_msal_app(tenant_id, client_id, client_secret)
    tokens = TokenProvider(app, POWERBI_SCOPE)
    session = build_session()

    # Probe the Fabric scope once rather than failing it per workspace.
    fabric_tokens: TokenProvider | None = TokenProvider(app, FABRIC_SCOPE)
    error = fabric_tokens.probe()
    if error:
        log.warning("Fabric API unavailable (%s) — folder columns will be blank", error)
        fabric_tokens = None

    limiter = RateLimiter(DAX_QUERIES_PER_MINUTE)
    if FETCH_MODEL_SIZE:
        log.info(
            "Model size lookup enabled — requires Premium/Fabric capacity, "
            "expect N/A on Pro workspaces"
        )

    app_report_ids = fetch_app_report_ids(session, tokens)
    if app_report_ids is None:
        log.warning(
            "Admin API unavailable — IncludedInApp will be 'Unknown'. To enable it, a "
            "Fabric admin must turn on 'Allow service principals to use read-only Power "
            "BI admin APIs' (Admin portal > Tenant settings > Admin API settings) and "
            "add this service principal to the permitted security group."
        )
    else:
        log.info("%d reports are published in an app", len(app_report_ids))

    crawl = Crawl(session, tokens, fabric_tokens, limiter, app_report_ids)

    workspaces = api_get_all(session, tokens, "groups")
    if workspaces is None:
        log.error("Failed to retrieve workspaces.")
        return 1
    if not workspaces:
        log.warning("No workspaces visible to this service principal.")
        return 0

    workspaces.sort(key=lambda w: (w.get("name") or "").lower())
    log.info("Found %d workspaces", len(workspaces))

    all_rows: list[dict] = []
    failed = 0

    with ThreadPoolExecutor(max_workers=MAX_WORKERS) as executor:
        futures = {
            executor.submit(fetch_workspace_reports, crawl, ws): ws
            for ws in workspaces
        }
        for future in as_completed(futures):
            ws = futures[future]
            try:
                all_rows.extend(future.result())
            except Exception:
                # One broken workspace must not discard everything else.
                failed += 1
                log.exception("Workspace %s failed", ws.get("name", ws.get("id")))

    if not all_rows:
        log.warning("No reports found.")
        return 0

    # as_completed returns out of order, so restore a deterministic ordering.
    all_rows.sort(key=lambda row: (row["WorkspaceName"].lower(), row["Index"]))

    foldered = sum(1 for row in all_rows if row["FolderPath"])
    log.info("%d of %d reports are inside a workspace folder", foldered, len(all_rows))

    if app_report_ids is not None:
        included = sum(1 for row in all_rows if row["IncludedInApp"] == "Yes")
        log.info("%d of %d reports are included in an app", included, len(all_rows))

    OUTPUT_DIR.mkdir(parents=True, exist_ok=True)
    timestamp = datetime.now().strftime(TIMESTAMP_FORMAT)
    output_path = OUTPUT_DIR / f"{CSV_PREFIX}{timestamp}.csv"
    write_csv(all_rows, output_path)

    log.info("Exported %d reports -> %s", len(all_rows), output_path)
    if failed:
        log.warning("%d workspace(s) failed; results are incomplete", failed)
        return 1
    return 0


if __name__ == "__main__":
    sys.exit(main())
