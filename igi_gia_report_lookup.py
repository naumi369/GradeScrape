"""
Certified Stone Inventory Application
-------------------------------------
Internal tool for certificate lookup, inventory management,
and media reference for certified stones.

Revision notes (vs. previous version)
  * Upserts now MERGE instead of overwrite: a failed/partial re-fetch can no
    longer blank existing grades; new non-empty values (e.g. a new video URL)
    now win over old ones; rows without a real certificate number are skipped;
    duplicates inside a batch are collapsed.
  * SQLite schema now stores the three media columns and auto-migrates.
  * Sheets are written with RAW input (no formula injection / no number
    coercion); Excel exports are sanitised; reads never numericise.
  * Header handling is name-based; unknown/extra sheet columns are preserved.
  * Outbound fetches go through `safe_get` (host allow-list for lab PDFs,
    private-address blocking for video URLs, redirect re-validation, size caps).
  * Drive files are private unless `[drive] public_link = true` in secrets.
  * Optional password gate via `[auth] password` in secrets.
  * Edit tab saves only changed cells and detects conflicting edits.
  * Add tab keeps results in session_state (row-click no longer wipes them);
    save status is honest (no false "saved" on quota fallback).
  * Parsers consolidated into one code path; lab detection / shape matching fixed.
  * Certificate ZIP and preview downloads are parallel / cached.
  * Item codes + standard $/ct are filled from Price_List_and_Code.xlsx on save
    (IGI lab-grown -> LCD 5L tier, GIA -> GIA Cert sheet); see "Pricing codes" tab.
  * Price For stone = $/ct x carat, kept in step automatically; Orders tab allocates customer orders to
    unassigned stones (one order number -> one stone, enforced in storage).
  * Redesigned UI: Inventory opens first, slim top bar, column presets, numeric sorting, full-width layout.
  * Dead Playwright code and Streamlit-compat fallbacks removed
    (requires a Streamlit version with st.dialog and dataframe selection).
"""
import streamlit as st
import pandas as pd
import requests
import re
import io
import difflib
import hmac
import ipaddress
import logging
import math
import socket
import sqlite3
import os
import zipfile
import time
from concurrent.futures import ThreadPoolExecutor, as_completed
from contextlib import contextmanager
from dataclasses import dataclass, field
from datetime import datetime, date, timedelta
from typing import Optional, Dict, Any, List, Tuple
from urllib.parse import urlparse, urljoin
from requests.adapters import HTTPAdapter
from urllib3.util.retry import Retry

# Optional: pdfplumber for better PDF text extraction
try:
    import pdfplumber
    HAS_PDFPLUMBER = True
except ImportError:
    HAS_PDFPLUMBER = False

def _safe_name(s: Any) -> str:
    return re.sub(r"[^\w\-]+", "_", str(s))


# Streamlit renamed use_container_width=True -> width="stretch" (around 1.50).
def _stretch_kwargs() -> Dict[str, Any]:
    try:
        ver = tuple(int(x) for x in st.__version__.split(".")[:2])
    except Exception:
        ver = (0, 0)
    return {"width": "stretch"} if ver >= (1, 50) else {"use_container_width": True}


_STRETCH = _stretch_kwargs()

logging.basicConfig(level=logging.INFO)
logger = logging.getLogger("stone_inventory")

APP_CSS = '''
<style>
/* ---- use the whole window; trim Streamlit's generous default padding ---- */
[data-testid="stMainBlockContainer"], .block-container {
    padding: 1.0rem 1.5rem 2rem 1.5rem !important; max-width: 100% !important;
}
header[data-testid="stHeader"] { background: transparent; }
footer, [data-testid="stFooter"] { visibility: hidden; height: 0; }
[data-testid="stVerticalBlock"] { gap: 0.7rem; }

/* ---- top bar ---- */
.fgi-topbar { display: flex; align-items: center; justify-content: space-between; gap: 1rem; flex-wrap: wrap;
              padding: 0 0 0.7rem 0; margin-bottom: 0.4rem; border-bottom: 1px solid rgba(128,128,128,.25); }
.fgi-title { font-size: 1.4rem; font-weight: 650; letter-spacing: .2px; line-height: 1.2; }
.fgi-sub   { font-size: .8rem; opacity: .65; margin-top: .1rem; }
.fgi-kpis  { display: flex; gap: .6rem; flex-wrap: wrap; }
.fgi-kpi   { border: 1px solid rgba(128,128,128,.28); border-radius: 10px; padding: .3rem .85rem; min-width: 96px; }
.fgi-kpi b { display: block; font-size: 1.2rem; line-height: 1.25; }
.fgi-kpi span { font-size: .68rem; text-transform: uppercase; letter-spacing: .6px; opacity: .65; }

/* ---- tabs ---- */
[data-baseweb="tab-list"] { gap: .2rem; border-bottom: 1px solid rgba(128,128,128,.25); }
button[data-baseweb="tab"] { padding: .55rem 1rem; font-weight: 600; }

/* ---- cards, tables, buttons ---- */
[data-testid="stMetric"] { border: 1px solid rgba(128,128,128,.25); border-radius: 10px; padding: .45rem .8rem; }
[data-testid="stMetricValue"] { font-size: 1.3rem; }
[data-testid="stDataFrame"], [data-testid="stDataEditor"] { border: 1px solid rgba(128,128,128,.25); border-radius: 10px; overflow: hidden; }
[data-testid="stExpander"] { border-radius: 10px; }
.stButton > button, .stDownloadButton > button, [data-testid="stLinkButton"] a { border-radius: 8px; }
label[data-testid="stWidgetLabel"] p { font-size: .78rem; opacity: .75; }

/* ---- smaller screens ---- */
@media (max-width: 900px) {
    [data-testid="stMainBlockContainer"], .block-container { padding: .6rem .7rem 1.5rem .7rem !important; }
    .fgi-title { font-size: 1.15rem; }
    .fgi-kpi { min-width: 78px; padding: .25rem .6rem; }
    button[data-baseweb="tab"] { padding: .45rem .6rem; font-size: .85rem; }
}
</style>
'''

st.set_page_config(
    page_title="FGI · Certified Stone Inventory",
    page_icon="◆",
    layout="wide",
    initial_sidebar_state="collapsed",
)
st.markdown(APP_CSS, unsafe_allow_html=True)

# -------------------------------------------------
# Optional password gate  ([auth] password = "..." in secrets)
# For real SSO use st.login(); this is a minimal guard for internal tools.
# -------------------------------------------------
def _require_login() -> None:
    try:
        expected = st.secrets.get("auth", {}).get("password")
    except Exception:
        expected = None
    if not expected:
        return
    if st.session_state.get("_authed"):
        return
    st.markdown("## Certified Stone Inventory")
    pw = st.text_input("Password", type="password", key="_login_pw")
    if pw:
        if hmac.compare_digest(str(pw), str(expected)):
            st.session_state["_authed"] = True
            st.rerun()
        else:
            st.error("Incorrect password.")
    st.stop()


_require_login()

# -------------------------------------------------
# Constants
# -------------------------------------------------
DB_PATH = os.path.join(os.path.dirname(os.path.abspath(__file__)), "inventory.db")

INVENTORY_COLUMNS = [
    "Certificate Number", "DESCRIPTION", "SHAPE AND CUT", "CARAT WEIGHT",
    "COLOR GRADE", "CLARITY GRADE", "MEASUREMENTS", "CUT", "POLISH",
    "SYMMETRY", "FLUORESCENCE", "Process",
    "FGI Item Number", "Date Shipped from India", "For stock or Customer",
    "Production Order #, if for stock", "Current Location/Status",
    "Price Per Carat", "Price For stone", "CERTIFICATE LINK", "Comment",
    "Video URL", "Image URL", "Video Backup Drive Link",
    "Certificate PDF Backup Drive Link",
    "Assigned Order #", "Order Status", "Stock Status", "Order Assigned On",
    "Lab", "Status", "Notes", "date_added", "last_updated"
]

EDITABLE_COLUMNS = [
    "FGI Item Number", "Date Shipped from India", "For stock or Customer",
    "Production Order #, if for stock", "Current Location/Status",
    "Price Per Carat", "Price For stone", "Comment",
    "Video URL", "Image URL", "Video Backup Drive Link",
    "Certificate PDF Backup Drive Link",
    "Assigned Order #", "Order Status", "Stock Status", "Order Assigned On",
]

# Fields that, when present, mean a row holds real certificate data
CORE_FIELDS = ["SHAPE AND CUT", "CARAT WEIGHT", "COLOR GRADE", "CLARITY GRADE", "MEASUREMENTS"]

# Mapping of sheet/app column name -> SQLite column name
DB_COLUMN_MAP = {
    "Certificate Number": "certificate_number",
    "DESCRIPTION": "description",
    "SHAPE AND CUT": "shape_and_cut",
    "CARAT WEIGHT": "carat_weight",
    "COLOR GRADE": "color_grade",
    "CLARITY GRADE": "clarity_grade",
    "MEASUREMENTS": "measurements",
    "CUT": "cut_grade",
    "POLISH": "polish",
    "SYMMETRY": "symmetry",
    "FLUORESCENCE": "fluorescence",
    "Process": "process",
    "FGI Item Number": "fgi_item_number",
    "Date Shipped from India": "date_shipped_from_india",
    "For stock or Customer": "for_stock_or_customer",
    "Production Order #, if for stock": "production_order",
    "Current Location/Status": "current_location_status",
    "Price Per Carat": "price_per_carat",
    "Price For stone": "price_for_stone",
    "CERTIFICATE LINK": "certificate_link",
    "Comment": "comment",
    "Video URL": "video_url",
    "Image URL": "image_url",
    "Video Backup Drive Link": "video_backup_drive_link",
    "Certificate PDF Backup Drive Link": "certificate_pdf_backup_drive_link",
    "Assigned Order #": "assigned_order",
    "Order Status": "order_status",
    "Stock Status": "stock_status",
    "Order Assigned On": "order_assigned_on",
    "Lab": "lab",
    "Status": "status",
    "Notes": "notes",
    "date_added": "date_added",
    "last_updated": "last_updated",
}
DB_COLUMNS = [DB_COLUMN_MAP[c] for c in INVENTORY_COLUMNS]

# Hosts we are willing to fetch lab certificates from (suffix match)
CERT_ALLOWED_HOST_SUFFIXES = ("igi.org", "gia.edu", "amazonaws.com")

MAX_PDF_BYTES = 25 * 1024 * 1024
MAX_VIDEO_BYTES = 300 * 1024 * 1024
CARAT_TOLERANCE = 0.12          # ± window used by "~1.5ct" / "about 1.5ct" in search

# Order allocation (see the Orders tab)
ORDER_COL = "Assigned Order #"
ORDER_STATUS_ASSIGNED = "Supplied"       # written to "Order Status" when a stone is assigned to an order
STOCK_STATUS_ASSIGNED = "In Stock"       # written to "Stock Status" (stone stays physically in stock until shipped)
UNAVAILABLE_WORDS = ("SOLD", "SHIPPED", "DELIVERED", "SUPPLIED", "ALLOCATED", "RESERVED")
ORDER_CARAT_ABOVE = 0.09                 # an order for 1.50 ct accepts 1.50–1.59 ct stones

FAILURE_STATUSES = {"Not Found", "Parse Error", "Link Ready", "Error", "Unknown Format"}


def _is_failure_status(status: str) -> bool:
    s = (status or "").strip()
    return s in FAILURE_STATUSES or s.startswith("HTTP ")


def _valid_cert(cert: Any) -> bool:
    c = str(cert or "").strip()
    return bool(c) and c.lower() not in ("unknown", "none", "nan")


def _blank(v: Any) -> bool:
    return v is None or (isinstance(v, float) and pd.isna(v)) or str(v).strip() == ""


# -------------------------------------------------
# Safe outbound HTTP
# -------------------------------------------------
_USER_AGENT = (
    "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 "
    "(KHTML, like Gecko) Chrome/122.0.0.0 Safari/537.36"
)


def _build_session() -> requests.Session:
    s = requests.Session()
    retry = Retry(
        total=2, backoff_factor=0.6,
        status_forcelist=(429, 500, 502, 503, 504),
        allowed_methods=("GET", "HEAD"), raise_on_status=False,
    )
    adapter = HTTPAdapter(max_retries=retry, pool_connections=10, pool_maxsize=10)
    s.mount("https://", adapter)
    s.mount("http://", adapter)
    s.headers.update({"User-Agent": _USER_AGENT})
    return s


_HTTP = _build_session()


def _host_allowed(host: str, suffixes: Optional[Tuple[str, ...]]) -> bool:
    host = (host or "").lower().rstrip(".")
    return any(host == s or host.endswith("." + s) for s in (suffixes or ()))


def _is_public_host(host: str) -> bool:
    """Reject loopback / private / link-local / reserved targets (SSRF guard).
    Note: does not defend against DNS rebinding between check and connect."""
    try:
        infos = socket.getaddrinfo(host, None)
    except socket.gaierror:
        return False
    for info in infos:
        ip = ipaddress.ip_address(info[4][0])
        if (ip.is_private or ip.is_loopback or ip.is_link_local
                or ip.is_reserved or ip.is_multicast or ip.is_unspecified):
            return False
    return True


class UnsafeURL(Exception):
    pass


def safe_get(
    url: str,
    *,
    allowed_host_suffixes: Optional[Tuple[str, ...]] = None,
    stream: bool = False,
    timeout: int = 30,
    headers: Optional[Dict[str, str]] = None,
    max_redirects: int = 5,
) -> requests.Response:
    """GET with scheme check, optional host allow-list, public-address check and
    per-hop redirect validation. Raises UnsafeURL if any hop is not permitted."""
    current = str(url).strip()
    for _ in range(max_redirects + 1):
        p = urlparse(current)
        if p.scheme != "https" and not (p.scheme == "http" and allowed_host_suffixes is None):
            raise UnsafeURL(f"Blocked URL scheme: {p.scheme or 'none'}")
        if not p.hostname:
            raise UnsafeURL("Invalid URL")
        if allowed_host_suffixes is not None and not _host_allowed(p.hostname, allowed_host_suffixes):
            raise UnsafeURL(f"Host not allowed: {p.hostname}")
        if not _is_public_host(p.hostname):
            raise UnsafeURL(f"Blocked non-public address: {p.hostname}")
        resp = _HTTP.get(current, timeout=timeout, headers=headers, stream=stream, allow_redirects=False)
        if resp.is_redirect or resp.status_code in (301, 302, 303, 307, 308):
            nxt = resp.headers.get("Location")
            resp.close()
            if not nxt:
                raise UnsafeURL("Redirect without Location")
            current = urljoin(current, nxt)
            continue
        return resp
    raise UnsafeURL("Too many redirects")


def read_capped(resp: requests.Response, max_bytes: int) -> bytes:
    """Read a streamed response body, aborting if it exceeds max_bytes."""
    buf = bytearray()
    for chunk in resp.iter_content(chunk_size=1024 * 256):
        if not chunk:
            continue
        buf.extend(chunk)
        if len(buf) > max_bytes:
            resp.close()
            raise ValueError(f"File exceeds {max_bytes // (1024 * 1024)} MB limit")
    return bytes(buf)


# -------------------------------------------------
# Excel export helpers (formula-injection safe, links clickable)
# -------------------------------------------------
def _xl_safe(v: Any) -> Any:
    if isinstance(v, str) and v[:1] in ("=", "+", "-", "@", "\t", "\r"):
        return "'" + v
    return v


@st.cache_data(show_spinner=False, max_entries=8)
def df_to_xlsx_bytes(df: pd.DataFrame, sheet_name: str = "Inventory") -> bytes:
    safe = df.copy()
    for c in safe.columns:
        if not pd.api.types.is_numeric_dtype(safe[c]) and not pd.api.types.is_bool_dtype(safe[c]):
            safe[c] = safe[c].map(_xl_safe)      # works for object and pandas>=3 string dtypes
    buf = io.BytesIO()
    with pd.ExcelWriter(buf, engine="openpyxl") as writer:
        safe.to_excel(writer, index=False, sheet_name=sheet_name)
        # clickable hyperlinks for report / video / image links (short label shown, full URL is the link target)
        from openpyxl.styles import Font
        ws = writer.sheets[sheet_name]
        link_font = Font(color="0563C1", underline="single")
        for ci, col in enumerate(safe.columns, start=1):
            if col not in LINK_LABELS:
                continue
            label = LINK_LABELS[col][0]
            for ri in range(2, ws.max_row + 1):
                cell = ws.cell(ri, ci)
                v = str(cell.value or "").strip()
                if v.lower().startswith(("http://", "https://")):
                    cell.hyperlink = v
                    cell.value = label
                    cell.font = link_font
            ws.column_dimensions[ws.cell(1, ci).column_letter].width = 14
    return buf.getvalue()


# -------------------------------------------------
# Database layer: Google Sheets (preferred) + SQLite fallback
# -------------------------------------------------
def _has_gsheets_secrets() -> bool:
    try:
        return bool(
            "gcp_service_account" in st.secrets
            and "sheets" in st.secrets
            and st.secrets["sheets"].get("spreadsheet_id")
        )
    except Exception:
        return False


def _has_gdrive_folder() -> bool:
    try:
        return bool(st.secrets.get("drive", {}).get("folder_id"))
    except Exception:
        return False


def _drive_public_link_enabled() -> bool:
    """Drive files are private unless [drive] public_link = true."""
    try:
        return bool(st.secrets.get("drive", {}).get("public_link", False))
    except Exception:
        return False


@st.cache_resource(show_spinner=False)
def _get_google_creds():
    from google.oauth2.service_account import Credentials
    # NOTE: "drive.file" is narrower than "drive" and is enough for files this
    # app creates in a folder shared with the service account. Switch back to
    # the full "drive" scope only if your folder setup requires it.
    scopes = [
        "https://www.googleapis.com/auth/spreadsheets",
        "https://www.googleapis.com/auth/drive.file",
    ]
    return Credentials.from_service_account_info(
        dict(st.secrets["gcp_service_account"]), scopes=scopes
    )


@st.cache_resource(show_spinner=False)
def _get_gspread_client():
    import gspread
    return gspread.authorize(_get_google_creds())


@st.cache_resource(show_spinner=False)
def _get_drive_service():
    from googleapiclient.discovery import build
    return build("drive", "v3", credentials=_get_google_creds(), cache_discovery=False)


@st.cache_resource(show_spinner=False)
def _open_worksheet():
    """Cached worksheet handle – avoids re-opening on every rerun."""
    client = _get_gspread_client()
    sid = st.secrets["sheets"]["spreadsheet_id"]
    ws_name = st.secrets["sheets"].get("worksheet_name", "Inventory")
    sh = client.open_by_key(sid)
    try:
        ws = sh.worksheet(ws_name)
    except Exception:
        ws = sh.add_worksheet(title=ws_name, rows=2000, cols=len(INVENTORY_COLUMNS))
        ws.append_row(INVENTORY_COLUMNS, value_input_option="RAW")
    return ws


def use_gsheets() -> bool:
    return _has_gsheets_secrets()


# ---------------- SQLite ----------------
@contextmanager
def db():
    conn = sqlite3.connect(DB_PATH, timeout=15)
    conn.row_factory = sqlite3.Row
    try:
        conn.execute("PRAGMA journal_mode=WAL")
        yield conn
        conn.commit()
    except Exception:
        conn.rollback()
        raise
    finally:
        conn.close()


def init_db():
    """Create the SQLite table and migrate older databases (adds missing columns)."""
    cols_sql = ",\n            ".join(
        f"{c} TEXT" + (" PRIMARY KEY" if c == "certificate_number" else "")
        for c in DB_COLUMNS
    )
    with db() as conn:
        conn.execute(f"CREATE TABLE IF NOT EXISTS inventory (\n            {cols_sql}\n        )")
        have = {r["name"] for r in conn.execute("PRAGMA table_info(inventory)")}
        for c in DB_COLUMNS:
            if c not in have:
                conn.execute(f"ALTER TABLE inventory ADD COLUMN {c} TEXT")
                logger.info("Migrated SQLite: added column %s", c)


# ---------------- Row merge logic ----------------
def _s(v: Any) -> str:
    return "" if _blank(v) else str(v).strip()


def _normalize_row(row: Dict[str, Any]) -> Dict[str, str]:
    return {c: _s(row.get(c)) for c in INVENTORY_COLUMNS}


def _now() -> str:
    return datetime.now().isoformat(timespec="seconds")


def merge_row(new: Dict[str, Any], old: Optional[Dict[str, Any]]) -> Optional[Dict[str, str]]:
    """
    Combine a freshly fetched/edited row with the stored one.

    * New row, nothing stored        -> insert as is.
    * Stored row exists              -> non-empty new values win; empty new
                                        values never blank stored ones.
    * New row is a failure status
      (Not Found / Link Ready / ...) and stored row already has certificate
      data                           -> only user-editable fields may change.
    Returns None when nothing would change.
    """
    now = _now()
    new = _normalize_row(new)
    if old is None:
        out = dict(new)
        out["date_added"] = out["date_added"] or now
        out["last_updated"] = now
        _autofill_derived(out, None)
        return out

    old = _normalize_row(old)
    old_has_data = any(old[c] for c in CORE_FIELDS)

    if _is_failure_status(new["Status"]) and old_has_data:
        out = dict(old)
        changed = False
        for col in EDITABLE_COLUMNS:
            if new[col] and new[col] != old[col]:
                out[col] = new[col]
                changed = True
        changed = _autofill_derived(out, old) or changed
        if not changed:
            return None
        out["last_updated"] = now
        return out

    out = dict(old)
    changed = False
    for col in INVENTORY_COLUMNS:
        if col in ("date_added", "last_updated"):
            continue
        if new[col] and new[col] != old[col]:
            out[col] = new[col]
            changed = True
    changed = _autofill_derived(out, old) or changed
    if not changed:
        return None
    out["date_added"] = old["date_added"] or new["date_added"] or now
    out["last_updated"] = now
    return out


def _collapse_batch(rows: List[Dict[str, Any]]) -> Tuple[List[Dict[str, str]], int]:
    """Drop rows with no real certificate number and merge duplicates inside the batch."""
    by_cert: Dict[str, Dict[str, str]] = {}
    skipped = 0
    for r in rows or []:
        n = _normalize_row(r)
        cert = n["Certificate Number"]
        if not _valid_cert(cert):
            skipped += 1
            continue
        if cert in by_cert:
            for col, val in n.items():
                if val and col not in ("date_added", "last_updated"):
                    by_cert[cert][col] = val
        else:
            by_cert[cert] = n
    return list(by_cert.values()), skipped


# ---------------- Google Sheets helpers ----------------
def _gspread_error_detail(e: Exception) -> str:
    """Pull status + body from gspread APIError when available."""
    parts = [str(e)]
    resp = getattr(e, "response", None)
    if resp is not None:
        try:
            parts.append(f"HTTP {getattr(resp, 'status_code', '?')}")
            text = getattr(resp, "text", None) or getattr(resp, "content", b"")
            if isinstance(text, bytes):
                text = text.decode("utf-8", errors="ignore")
            if text:
                parts.append(str(text)[:400])
        except Exception:
            logger.debug("Could not parse gspread error body", exc_info=True)
    return " | ".join(parts)[:600]


def _sheets_api_call(fn, retries: int = 3):
    """Run a Sheets API call with limited retry on quota / transient errors."""
    for attempt in range(retries):
        try:
            return fn()
        except Exception as e:
            msg = _gspread_error_detail(e)
            retryable = any(
                x in msg
                for x in ("429", "Quota", "RATE_LIMIT", "503", "500", "Backend Error", "Timeout", "timed out")
            )
            if not retryable or attempt >= retries - 1:
                raise
            time.sleep(3 + 2 ** attempt)


def _ws_update(ws, range_name: str, values_2d: List[List[Any]], value_input_option: str = "RAW"):
    """gspread v5/v6 compatible single-range update."""
    return _sheets_api_call(lambda: ws.update(
        values=values_2d, range_name=range_name, value_input_option=value_input_option,
    ))


def _ensure_sheet_headers(ws) -> List[str]:
    """
    Make sure every app column exists in row 1 WITHOUT reordering or overwriting
    what is already there (missing columns are appended on the right).
    Returns the header row as it now stands.
    """
    current = _sheets_api_call(lambda: ws.row_values(1))
    if not any((h or "").strip() for h in current):
        _ws_update(ws, "A1", [list(INVENTORY_COLUMNS)])
        return list(INVENTORY_COLUMNS)
    have = {(h or "").strip() for h in current}
    missing = [h for h in INVENTORY_COLUMNS if h not in have]
    if not missing:
        return list(current)
    new_header = list(current) + missing
    try:
        if getattr(ws, "col_count", 0) < len(new_header):
            _sheets_api_call(lambda: ws.resize(cols=len(new_header)))
    except Exception:
        logger.warning("Could not widen worksheet grid", exc_info=True)
    _ws_update(ws, "A1", [new_header])
    return new_header


def _header_index(header: List[str]) -> Dict[str, int]:
    idx: Dict[str, int] = {}
    for i, h in enumerate(header):
        idx.setdefault((h or "").strip(), i)   # first occurrence wins
    return idx


def _cell(row: List[str], idx: Dict[str, int], name: str) -> str:
    i = idx.get(name)
    return str(row[i]).strip() if i is not None and i < len(row) else ""


def _sheet_frame() -> pd.DataFrame:
    """Read the worksheet as strings, mapped by header NAME (never numericised)."""
    ws = _open_worksheet()
    try:
        header = _ensure_sheet_headers(ws)
    except Exception:
        logger.warning("Header check failed", exc_info=True)
        header = _sheets_api_call(lambda: ws.row_values(1))
    values = _sheets_api_call(lambda: ws.get_all_values())
    idx = _header_index(header)
    rows = []
    for raw in values[1:]:
        if not any(str(c).strip() for c in raw):
            continue
        rows.append({c: _cell(raw, idx, c) for c in INVENTORY_COLUMNS})
    df = pd.DataFrame(rows, columns=INVENTORY_COLUMNS)
    if not df.empty:
        df = df[df["Certificate Number"].astype(str).str.strip() != ""]
        df = df.drop_duplicates(subset="Certificate Number", keep="first")
    return df.reset_index(drop=True)


def _upsert_rows_gsheets(rows: List[Dict[str, str]]) -> Dict[str, int]:
    """Merge-upsert using one batch_update + one append_rows."""
    ws = _open_worksheet()
    header = _ensure_sheet_headers(ws)
    existing = _sheets_api_call(lambda: ws.get_all_values())
    idx = _header_index(header)

    index_by_cert: Dict[str, int] = {}
    for i, raw in enumerate(existing[1:], start=2):
        c = _cell(raw, idx, "Certificate Number")
        if c:
            index_by_cert.setdefault(c, i)

    batch_data, to_append = [], []
    counts = {"inserted": 0, "updated": 0, "unchanged": 0}

    for new in rows:
        cert = new["Certificate Number"]
        ridx = index_by_cert.get(cert)
        if ridx is not None:
            raw = existing[ridx - 1]
            old = {c: _cell(raw, idx, c) for c in INVENTORY_COLUMNS}
            merged = merge_row(new, old)
            if merged is None:
                counts["unchanged"] += 1
                continue
            values = list(raw) + [""] * max(0, len(header) - len(raw))   # keep unknown columns intact
            for c in INVENTORY_COLUMNS:
                if c in idx:
                    values[idx[c]] = merged[c]
            batch_data.append({"range": f"A{ridx}", "values": [values]})
            counts["updated"] += 1
        else:
            merged = merge_row(new, None)
            values = [""] * len(header)
            for c in INVENTORY_COLUMNS:
                if c in idx:
                    values[idx[c]] = merged[c]
            to_append.append(values)
            counts["inserted"] += 1

    if batch_data:
        _sheets_api_call(lambda: ws.batch_update(batch_data, value_input_option="RAW"))
    if to_append:
        _sheets_api_call(lambda: ws.append_rows(to_append, value_input_option="RAW", table_range="A1"))
    return counts


def _upsert_rows_sqlite(rows: List[Dict[str, str]]) -> Dict[str, int]:
    counts = {"inserted": 0, "updated": 0, "unchanged": 0}
    col_list = ", ".join(DB_COLUMNS)
    placeholders = ", ".join(f":{c}" for c in DB_COLUMNS)
    with db() as conn:
        for new in rows:
            cert = new["Certificate Number"]
            r = conn.execute("SELECT * FROM inventory WHERE certificate_number = ?", (cert,)).fetchone()
            old = None
            if r is not None:
                old = {c: r[DB_COLUMN_MAP[c]] for c in INVENTORY_COLUMNS}
            merged = merge_row(new, old)
            if merged is None:
                counts["unchanged"] += 1
                continue
            conn.execute(
                f"INSERT OR REPLACE INTO inventory ({col_list}) VALUES ({placeholders})",
                {DB_COLUMN_MAP[c]: merged[c] for c in INVENTORY_COLUMNS},
            )
            counts["updated" if old is not None else "inserted"] += 1
    return counts


def upsert_rows(rows: List[Dict[str, Any]]) -> Dict[str, Any]:
    """
    Insert or merge rows. Returns a result dict:
      inserted / updated / unchanged / skipped (no valid certificate number),
      warning (str | None)  – set when data was NOT written to the primary store,
      local_only (bool)     – True when only the local SQLite copy was written.
    """
    result: Dict[str, Any] = {
        "inserted": 0, "updated": 0, "unchanged": 0, "skipped": 0,
        "warning": None, "local_only": False,
    }
    valid, result["skipped"] = _collapse_batch(rows)
    if not valid:
        return result

    if not use_gsheets():
        result.update(_upsert_rows_sqlite(valid))
        clear_inventory_cache()
        return result

    try:
        result.update(_upsert_rows_gsheets(valid))
        clear_inventory_cache()
        return result
    except Exception as e:
        detail = _gspread_error_detail(e)
        logger.exception("Google Sheets upsert failed")
        sqlite_ok = False
        try:
            _upsert_rows_sqlite(valid)
            sqlite_ok = True
        except Exception:
            logger.exception("SQLite fallback also failed")
        hint = " A local copy was kept, but it will NOT sync back to the sheet automatically." if sqlite_ok else ""
        low = detail.lower()
        if "429" in detail or "quota" in low:
            msg = "Google Sheets write quota exceeded. Wait 1–2 minutes, then save a smaller batch." + hint
            if sqlite_ok:
                result.update(warning=msg, local_only=True, inserted=0, updated=0)
                return result
            raise RuntimeError(msg) from e
        if "403" in detail or "permission" in low:
            raise RuntimeError(
                "Google Sheets permission error. Share the spreadsheet with the service account as Editor." + hint
            ) from e
        if "404" in detail or "not found" in low:
            raise RuntimeError(
                "Google Sheet not found. Check spreadsheet_id / worksheet_name in secrets." + hint
            ) from e
        raise RuntimeError(f"Google Sheets save failed: {detail}" + hint) from e


def report_upsert(res: Dict[str, Any]) -> None:
    """Render an honest status line for an upsert result."""
    if res.get("warning"):
        st.warning(res["warning"])
        return
    n_in, n_up = res.get("inserted", 0), res.get("updated", 0)
    parts = []
    if n_in:
        parts.append(f"{n_in} added")
    if n_up:
        parts.append(f"{n_up} updated")
    if res.get("unchanged"):
        parts.append(f"{res['unchanged']} unchanged")
    if parts:
        st.success("Saved: " + ", ".join(parts) + ".")
    if res.get("skipped"):
        st.warning(
            f"{res['skipped']} row(s) not saved because no certificate number could be determined."
        )


# ---------------- Reads ----------------
@st.cache_data(ttl=90, show_spinner=False)
def _load_gsheets_inventory() -> pd.DataFrame:
    """Cached read from Google Sheets (90s) to stay under API quota."""
    return _sheet_frame()


@st.cache_data(ttl=30, show_spinner=False)
def _load_sqlite_inventory() -> pd.DataFrame:
    with db() as conn:
        raw = pd.read_sql_query("SELECT * FROM inventory ORDER BY date_added DESC", conn)
    inv = {v: k for k, v in DB_COLUMN_MAP.items()}
    df = raw.rename(columns=inv)
    for c in INVENTORY_COLUMNS:
        if c not in df.columns:
            df[c] = ""
    return df[INVENTORY_COLUMNS].fillna("").astype(str)


def _normalize_lab_column(df: pd.DataFrame) -> pd.DataFrame:
    """Ensure Lab is filled from certificate number when blank."""
    if df is None or df.empty:
        return df
    df = df.copy()
    df["Lab"] = [infer_lab(cert, lab) for cert, lab in zip(df["Certificate Number"], df["Lab"])]
    return df


def load_all_inventory() -> pd.DataFrame:
    if use_gsheets():
        try:
            return _normalize_lab_column(_load_gsheets_inventory())
        except Exception as e:
            logger.exception("Inventory load failed")
            msg = str(e)
            if "429" in msg or "Quota" in msg:
                st.warning("Data service is temporarily busy. Please try again shortly.")
            else:
                st.error("Unable to load inventory data.")
            return pd.DataFrame(columns=INVENTORY_COLUMNS)
    df = _load_sqlite_inventory()
    return _normalize_lab_column(df) if not df.empty else pd.DataFrame(columns=INVENTORY_COLUMNS)


def clear_inventory_cache():
    """Call after any write so the next read is fresh."""
    for fn in (_load_gsheets_inventory, _load_sqlite_inventory):
        try:
            fn.clear()
        except Exception:
            logger.debug("cache clear failed", exc_info=True)


def count_added_today(df: Optional[pd.DataFrame] = None) -> int:
    df = load_all_inventory() if df is None else df
    if df.empty or "date_added" not in df.columns:
        return 0
    return int(df["date_added"].astype(str).str.startswith(date.today().isoformat()).sum())


# ---------------- Edit tab: diff-based save with conflict detection ----------------
Changes = Dict[str, Dict[str, Tuple[str, str]]]   # cert -> {column: (old, new)}


def compute_edit_changes(original: pd.DataFrame, edited: pd.DataFrame) -> Changes:
    """Cells whose editable value differs between the table as loaded and as edited."""
    if original.empty or edited.empty:
        return {}
    orig = {
        _s(r["Certificate Number"]): r
        for r in original.to_dict("records") if _s(r.get("Certificate Number"))
    }
    changes: Changes = {}
    for r in edited.to_dict("records"):
        cert = _s(r.get("Certificate Number"))
        o = orig.get(cert)
        if not cert or o is None:
            continue
        for col in EDITABLE_COLUMNS:
            if col not in r:
                continue
            old, new = _s(o.get(col)), _s(r.get(col))
            if old != new:
                changes.setdefault(cert, {})[col] = (old, new)
    return changes


def update_editable_fields(changes: Changes) -> Dict[str, Any]:
    """
    Write only the changed editable cells. A cell is skipped as a CONFLICT when
    someone else changed it since this table was loaded (current value is
    neither the old nor the new value).

    An order number can sit on ONE stone only: writing "Assigned Order #" is refused if another stone
    already holds that order (or another stone in the same batch claims it). The order cell is handled
    first and, if refused, the rest of that stone's changes (status, date) are skipped with it.
    Returns {"updated": n_cells, "conflicts": [(cert, column), ...]}.
    """
    out: Dict[str, Any] = {"updated": 0, "conflicts": []}
    if not changes:
        return out
    now = _now()
    claimed: Dict[str, str] = {}                              # order number -> stone, within this call

    def ordered(cols):
        return sorted(cols.items(), key=lambda kv: kv[0] != ORDER_COL)      # order cell first

    if use_gsheets():
        import gspread
        ws = _open_worksheet()
        header = _ensure_sheet_headers(ws)
        existing = _sheets_api_call(lambda: ws.get_all_values())
        idx = _header_index(header)
        rows_by_cert: Dict[str, int] = {}
        order_owner: Dict[str, str] = {}
        for i, raw in enumerate(existing[1:], start=2):
            c = _cell(raw, idx, "Certificate Number")
            if c:
                rows_by_cert.setdefault(c, i)
                o = _cell(raw, idx, ORDER_COL).upper()
                if o:
                    order_owner.setdefault(o, c)
        cells, touched = [], set()
        for cert, cols in changes.items():
            ridx = rows_by_cert.get(cert)
            if ridx is None:
                out["conflicts"].append((cert, "(row no longer exists)"))
                continue
            raw = existing[ridx - 1]
            for col, (old, new) in ordered(cols):
                if col not in idx:
                    continue
                current = _cell(raw, idx, col)
                if current != old and current != new:
                    out["conflicts"].append((cert, col))
                    if col == ORDER_COL:
                        break
                    continue
                if col == ORDER_COL and new:
                    holder = order_owner.get(new.upper()) or claimed.get(new.upper())
                    if holder and holder != cert:
                        out["conflicts"].append((cert, f"{ORDER_COL} (already on {holder})"))
                        break
                    claimed[new.upper()] = cert
                cells.append(gspread.Cell(ridx, idx[col] + 1, new))
                touched.add(ridx)
                out["updated"] += 1
        for ridx in touched:
            cells.append(gspread.Cell(ridx, idx["last_updated"] + 1, now))
        if cells:
            _sheets_api_call(lambda: ws.update_cells(cells, value_input_option="RAW"))
    else:
        with db() as conn:
            for cert, cols in changes.items():
                r = conn.execute("SELECT * FROM inventory WHERE certificate_number = ?", (cert,)).fetchone()
                if r is None:
                    out["conflicts"].append((cert, "(row no longer exists)"))
                    continue
                sets, params = [], {}
                for col, (old, new) in ordered(cols):
                    dbc = DB_COLUMN_MAP[col]            # whitelisted via EDITABLE_COLUMNS
                    current = _s(r[dbc])
                    if current != old and current != new:
                        out["conflicts"].append((cert, col))
                        if col == ORDER_COL:
                            break
                        continue
                    if col == ORDER_COL and new:
                        row2 = conn.execute(
                            "SELECT certificate_number FROM inventory WHERE UPPER(assigned_order) = ? "
                            "AND certificate_number <> ?", (new.upper(), cert)).fetchone()
                        holder = (row2["certificate_number"] if row2 else None) or claimed.get(new.upper())
                        if holder and holder != cert:
                            out["conflicts"].append((cert, f"{ORDER_COL} (already on {holder})"))
                            break
                        claimed[new.upper()] = cert
                    sets.append(f"{dbc} = :{dbc}")
                    params[dbc] = new
                    out["updated"] += 1
                if sets:
                    params["_cert"], params["_now"] = cert, now
                    conn.execute(
                        f"UPDATE inventory SET {', '.join(sets)}, last_updated = :_now "
                        f"WHERE certificate_number = :_cert", params,
                    )
    clear_inventory_cache()
    return out


def add_derived_changes(changes: Changes, original: pd.DataFrame) -> Changes:
    """
    Follow-on edits for the Edit tab, added before saving:
      * typing a Price Per Carat also sets Price For stone (= $/ct x carat) when that cell is blank or still
        holds the previous calculation (a hand-typed stone price is left alone);
      * typing an Assigned Order # also sets Order Status / Stock Status / Order Assigned On when blank;
      * clearing an Assigned Order # also clears Order Status and Order Assigned On.
    """
    if not changes or original is None or original.empty:
        return changes
    orig = {_s(r.get("Certificate Number")): r for r in original.to_dict("records")}
    today = date.today().isoformat()
    for cert, cols in changes.items():
        o = orig.get(cert)
        if o is None:
            continue
        if "Price Per Carat" in cols and "Price For stone" not in cols:
            old_ppc, new_ppc = cols["Price Per Carat"]
            ct = _parse_carat(o.get("CARAT WEIGHT"))
            old_stone = _s(o.get("Price For stone"))
            prev_auto = _stone_price(old_ppc, ct)
            if not old_stone or (prev_auto and old_stone == prev_auto):
                new_stone = _stone_price(new_ppc, ct)
                if new_stone != old_stone:
                    cols["Price For stone"] = (old_stone, new_stone)
        if ORDER_COL in cols:
            _old_o, new_o = cols[ORDER_COL]
            if new_o:
                for col, val in (("Order Status", ORDER_STATUS_ASSIGNED), ("Stock Status", STOCK_STATUS_ASSIGNED),
                                 ("Order Assigned On", today)):
                    if col not in cols and not _s(o.get(col)):
                        cols[col] = ("", val)
            else:
                for col in ("Order Status", "Order Assigned On"):
                    if col not in cols and _s(o.get(col)):
                        cols[col] = (_s(o.get(col)), "")
    return changes


# -------------------------------------------------
# Inventory helpers
# -------------------------------------------------
def _parse_carat(val) -> float:
    try:
        m = re.search(r"[\d.]+", str(val))
        return float(m.group()) if m else 0.0
    except Exception:
        return 0.0


def _parse_money(val) -> float:
    try:
        s = re.sub(r"[^\d.]", "", str(val))
        return float(s) if s else 0.0
    except Exception:
        return 0.0


def inventory_subtotals(df: pd.DataFrame) -> Dict[str, Any]:
    """Compute summary stats for a filtered inventory dataframe."""
    if df is None or df.empty:
        return {
            "count": 0,
            "total_carat": 0.0,
            "avg_carat": 0.0,
            "total_price": 0.0,
            "by_shape": {},
            "by_color": {},
            "by_clarity": {},
            "with_video": 0,
        }
    carats = df["CARAT WEIGHT"].apply(_parse_carat) if "CARAT WEIGHT" in df.columns else pd.Series([0.0] * len(df))
    prices = df["Price For stone"].apply(_parse_money) if "Price For stone" in df.columns else pd.Series([0.0] * len(df))
    with_video = 0
    if "Video URL" in df.columns:
        with_video = int((df["Video URL"].fillna("").astype(str).str.strip() != "").sum())

    by_shape, by_color, by_clarity = {}, {}, {}
    if "SHAPE AND CUT" in df.columns:
        by_shape = df["SHAPE AND CUT"].fillna("").astype(str).str.strip().replace("", "Unknown").value_counts().head(8).to_dict()
    if "COLOR GRADE" in df.columns:
        by_color = df["COLOR GRADE"].fillna("").astype(str).str.strip().replace("", "Unknown").value_counts().to_dict()
    if "CLARITY GRADE" in df.columns:
        by_clarity = df["CLARITY GRADE"].fillna("").astype(str).str.strip().replace("", "Unknown").value_counts().to_dict()

    total_ct = float(carats.sum())
    return {
        "count": len(df),
        "total_carat": total_ct,
        "avg_carat": float(carats.mean()) if len(df) else 0.0,
        "total_price": float(prices.sum()),
        "by_shape": by_shape,
        "by_color": by_color,
        "by_clarity": by_clarity,
        "with_video": with_video,
    }


# -------------------------------------------------
# Certificate download / ZIP / preview
# -------------------------------------------------
def resolve_certificate_pdf_url(cert: str, cert_link: str = "") -> Optional[str]:
    """Build best-effort public PDF URL for a certificate."""
    cert = str(cert or "").strip()
    link = str(cert_link or "").strip()
    if link and (".pdf" in link.lower() or "pdf.igi.org" in link.lower() or "pdf.gia.edu" in link.lower()):
        return link
    if is_igi(cert):
        number_only = re.sub(r"^LG", "", cert, flags=re.I)
        return f"https://pdf.igi.org/FDR{number_only}.pdf"
    if link.startswith("http"):
        return link
    return None


def download_certificate_pdf(cert: str, cert_link: str = "") -> Dict[str, Any]:
    """Download certificate PDF bytes. Handles IGI FDR URLs and GIA token pages.
    Only hosts in CERT_ALLOWED_HOST_SUFFIXES are contacted (including redirects)."""
    url = resolve_certificate_pdf_url(cert, cert_link)
    if not url:
        return {"success": False, "error": "No PDF URL available for this certificate"}
    hdrs = {"Accept": "application/pdf,*/*"}
    try:
        resp = safe_get(url, allowed_host_suffixes=CERT_ALLOWED_HOST_SUFFIXES,
                        stream=True, timeout=40, headers=hdrs)
        if resp.status_code == 404:
            resp.close()
            return {"success": False, "error": "PDF not found (404) on lab server"}
        if resp.status_code != 200:
            code = resp.status_code
            resp.close()
            return {"success": False, "error": f"HTTP {code}"}

        ct = (resp.headers.get("Content-Type") or "").lower()
        content = read_capped(resp, MAX_PDF_BYTES)

        # GIA token pages return HTML that redirects to an S3 PDF
        if "pdf" not in ct and content[:4] != b"%PDF":
            html = content.decode("utf-8", errors="ignore")
            m = re.search(r'https://[^"\']+\.pdf[^"\']*', html)
            if not m:
                m = re.search(r'window\.location\s*=\s*\(\s*["\'](https://[^"\']+)["\']', html)
            if not m:
                return {"success": False, "error": "Response is not a PDF"}
            pdf_url = m.group(1) if m.lastindex else m.group(0)
            r2 = safe_get(pdf_url, allowed_host_suffixes=CERT_ALLOWED_HOST_SUFFIXES,
                          stream=True, timeout=40, headers=hdrs)
            if r2.status_code != 200:
                r2.close()
                return {"success": False, "error": "Could not download redirected PDF"}
            content = read_capped(r2, MAX_PDF_BYTES)

        if content[:4] != b"%PDF":
            return {"success": False, "error": "Downloaded file is not a valid PDF"}
        return {"success": True, "pdf_bytes": content, "source_url": url}
    except UnsafeURL as e:
        return {"success": False, "error": f"Blocked: {e}"}
    except Exception as e:
        logger.warning("Certificate download failed for %s: %s", cert, e)
        return {"success": False, "error": str(e)[:200]}


@st.cache_data(ttl=900, show_spinner=False, max_entries=64)
def _download_pdf_cached(cert: str, link: str) -> bytes:
    dl = download_certificate_pdf(cert, link)
    if not dl.get("success"):
        raise RuntimeError(dl.get("error", "download failed"))   # failures are not cached
    return dl["pdf_bytes"]


def get_certificate_pdf(cert: str, cert_link: str = "") -> Dict[str, Any]:
    """Cached wrapper (15 min) used by the preview and Drive backup."""
    try:
        return {"success": True, "pdf_bytes": _download_pdf_cached(str(cert), str(cert_link or ""))}
    except RuntimeError as e:
        return {"success": False, "error": str(e)}


def build_certificates_zip(
    df: pd.DataFrame,
    max_files: int = 80,
    workers: int = 5,
) -> Tuple[Optional[bytes], List[Dict[str, str]]]:
    """
    Download certificate PDFs for rows in df (in parallel) and pack into a ZIP.
    Returns (zip_bytes or None, status log rows).
    """
    if df is None or df.empty:
        return None, []

    jobs = []
    for _, row in df.head(max_files).iterrows():
        cert = _s(row.get("Certificate Number"))
        if cert:
            jobs.append((cert, _s(row.get("CERTIFICATE LINK"))))

    with ThreadPoolExecutor(max_workers=workers) as pool:
        downloads = list(pool.map(lambda j: download_certificate_pdf(*j), jobs))

    logs: List[Dict[str, str]] = []
    buf = io.BytesIO()
    ok_count = 0
    with zipfile.ZipFile(buf, mode="w", compression=zipfile.ZIP_DEFLATED) as zf:
        for (cert, _link), dl in zip(jobs, downloads):
            if dl.get("success") and dl.get("pdf_bytes"):
                zf.writestr(f"{_safe_name(cert)}_certificate.pdf", dl["pdf_bytes"])
                ok_count += 1
                logs.append({"Certificate": cert, "Status": "OK"})
            else:
                logs.append({
                    "Certificate": cert, "Status": "Failed",
                    "Note": str(dl.get("error") or "download failed")[:120],
                })
    if ok_count == 0:
        return None, logs
    return buf.getvalue(), logs


def pdf_to_preview_images(pdf_bytes: bytes, max_pages: int = 2, scale: float = 1.5) -> List[Any]:
    """Render PDF pages to PIL images for in-app preview."""
    images = []
    try:
        import pypdfium2 as pdfium
        doc = pdfium.PdfDocument(pdf_bytes)
        for i in range(min(len(doc), max_pages)):
            images.append(doc[i].render(scale=scale).to_pil())
        return images
    except Exception:
        logger.debug("pypdfium2 render failed", exc_info=True)
    # Fallback: text-only card via pdfplumber
    try:
        from PIL import Image, ImageDraw
        with pdfplumber.open(io.BytesIO(pdf_bytes)) as pdf:
            for page in pdf.pages[:max_pages]:
                txt = (page.extract_text() or "")[:1200]
                img = Image.new("RGB", (900, 1200), "white")
                draw = ImageDraw.Draw(img)
                y = 20
                for line in txt.splitlines()[:50]:
                    draw.text((20, y), line[:90], fill="black")
                    y += 18
                images.append(img)
        return images
    except Exception:
        logger.debug("pdfplumber fallback render failed", exc_info=True)
        return []


# -------------------------------------------------
# Google Drive
# -------------------------------------------------
def upload_fileobj_to_drive(filename: str, fileobj, mime: str = "application/pdf") -> Dict[str, Any]:
    """Upload a seekable file object to the configured Drive folder (private by default)."""
    if not _has_gdrive_folder():
        return {"success": False, "error": "Drive folder_id not configured in secrets"}
    try:
        from googleapiclient.http import MediaIoBaseUpload
        folder_id = str(st.secrets["drive"]["folder_id"]).strip()
        if not folder_id:
            return {"success": False, "error": "drive.folder_id is empty in secrets"}
        service = _get_drive_service()
        media = MediaIoBaseUpload(fileobj, mimetype=mime, resumable=True)
        f = (
            service.files()
            .create(body={"name": filename, "parents": [folder_id]}, media_body=media,
                    fields="id,webViewLink", supportsAllDrives=True)
            .execute()
        )
        if _drive_public_link_enabled():
            try:
                service.permissions().create(
                    fileId=f["id"], body={"type": "anyone", "role": "reader"}, supportsAllDrives=True,
                ).execute()
            except Exception:
                logger.warning("Could not set public link permission", exc_info=True)
        link = f.get("webViewLink") or f"https://drive.google.com/file/d/{f['id']}/view"
        return {"success": True, "drive_link": link, "file_id": f["id"], "filename": filename}
    except Exception as e:
        logger.exception("Drive upload failed")
        err = str(e)
        if "File not found" in err or "404" in err:
            err += " — Check folder_id and that the folder is shared with the service account as Editor."
        if "googleapiclient" in err or "No module" in err:
            err += " — Add google-api-python-client to requirements.txt and reboot the app."
        return {"success": False, "error": err[:400]}


def upload_bytes_to_drive(filename: str, data: bytes, mime: str = "application/pdf") -> Dict[str, Any]:
    return upload_fileobj_to_drive(filename, io.BytesIO(data), mime)


def backup_certificate_pdf_to_drive(cert: str, cert_link: str = "") -> Dict[str, Any]:
    """Download lab PDF and store a permanent copy on Google Drive."""
    try:
        dl = get_certificate_pdf(cert, cert_link)
        if not dl.get("success"):
            return {"success": False, "error": f"Download failed: {dl.get('error', 'unknown')}"}
        filename = f"{_safe_name(cert)}_certificate.pdf"
        return upload_bytes_to_drive(filename, dl["pdf_bytes"], "application/pdf")
    except Exception as e:
        logger.exception("Backup failed")
        return {"success": False, "error": f"Backup error: {str(e)[:300]}"}


# -------------------------------------------------
# Video and image links
# -------------------------------------------------
def _read_head(resp: requests.Response, n: int) -> bytes:
    buf = bytearray()
    for chunk in resp.iter_content(chunk_size=65536):
        buf.extend(chunk)
        if len(buf) >= n:
            break
    return bytes(buf[:n])


def probe_video_url(url: str) -> Dict[str, Any]:
    """Check (without downloading the body) whether a URL is a direct video, or
    find an mp4 inside an HTML page."""
    try:
        r = safe_get(url, stream=True, timeout=20)
        try:
            ct = (r.headers.get("Content-Type") or "").lower()
            size = r.headers.get("Content-Length")
            final = r.url
            ok = r.status_code == 200
            is_video = ("video/" in ct) or final.lower().endswith((".mp4", ".webm", ".mov"))
            found_mp4 = None
            if ok and "html" in ct:
                text = _read_head(r, 1_000_000).decode("utf-8", errors="ignore")
                mp4s = re.findall(r'https?://[^\s"\'<>]+\.mp4[^\s"\'<>]*', text, flags=re.I)
                if mp4s:
                    found_mp4 = mp4s[0].replace("&amp;", "&")
                    is_video = True
                    final = found_mp4
        finally:
            r.close()
        return {
            "ok": ok, "status": r.status_code, "content_type": ct,
            "size": int(size) if size and str(size).isdigit() else None,
            "is_direct_video": bool(is_video and ok),
            "final_url": final, "extracted_mp4": found_mp4,
        }
    except Exception as e:
        return {
            "ok": False, "status": 0, "content_type": "", "size": None,
            "is_direct_video": False, "final_url": url, "error": str(e),
        }


def download_and_upload_video_to_drive(cert: str, url: str) -> Dict[str, Any]:
    """Stream a direct video file (size-capped, via a temp file) to the Drive folder."""
    if not _has_gdrive_folder():
        return {"success": False, "error": "Drive folder_id not configured in secrets"}

    probe = probe_video_url(url)
    if probe.get("error"):
        return {"success": False, "error": f"Could not reach URL: {probe['error'][:150]}"}
    if not probe.get("is_direct_video"):
        return {
            "success": False,
            "error": f"Not a direct video file (type={probe.get('content_type') or 'unknown'}). "
                     "Vision360/DNA HTML cannot be converted to MP4 automatically.",
            "link_saved_only": True,
        }
    if probe.get("size") and probe["size"] > MAX_VIDEO_BYTES:
        return {"success": False, "error": f"Video larger than {MAX_VIDEO_BYTES // (1024 * 1024)} MB limit"}

    import tempfile
    download_url = probe.get("extracted_mp4") or probe.get("final_url") or url
    try:
        r = safe_get(download_url, stream=True, timeout=60)
        if r.status_code != 200:
            code = r.status_code
            r.close()
            return {"success": False, "error": f"Download HTTP {code}"}
        ct = (r.headers.get("Content-Type") or "").lower()
        ext = ".webm" if "webm" in ct else (".mov" if ("quicktime" in ct or "mov" in ct) else ".mp4")
        total = 0
        with tempfile.SpooledTemporaryFile(max_size=32 * 1024 * 1024) as tmp:
            for chunk in r.iter_content(chunk_size=1024 * 512):
                total += len(chunk)
                if total > MAX_VIDEO_BYTES:
                    r.close()
                    return {"success": False, "error": f"Video exceeds {MAX_VIDEO_BYTES // (1024 * 1024)} MB limit"}
                tmp.write(chunk)
            tmp.seek(0)
            return upload_fileobj_to_drive(f"{_safe_name(cert)}_video{ext}", tmp, ct if "video" in ct else "video/mp4")
    except UnsafeURL as e:
        return {"success": False, "error": f"Blocked: {e}"}
    except Exception as e:
        logger.exception("Video backup failed")
        return {"success": False, "error": str(e)[:200]}


def save_video_urls(pairs: List[tuple], try_drive_backup: bool = True) -> Tuple[List[Dict[str, Any]], Dict[str, Any]]:
    """
    pairs: list of (certificate_number, url). Image links go to "Image URL", others to "Video URL"
    (a new link replaces the old); direct videos are optionally backed up to Drive.
    Returns (per-item results, upsert result).
    """
    results: List[Dict[str, Any]] = []
    existing = load_all_inventory()
    existing_map: Dict[str, Dict[str, Any]] = {}
    if not existing.empty:
        for r in existing.to_dict("records"):
            existing_map[_s(r["Certificate Number"])] = r

    to_upsert: Dict[str, Dict[str, Any]] = {}
    for cert, url in pairs:
        cert, url = str(cert).strip(), str(url).strip()
        if not _valid_cert(cert) or not url:
            continue
        if not url.lower().startswith(("http://", "https://")):
            results.append({"Certificate Number": cert, "Video URL": url, "backup": "rejected (not an http/https URL)"})
            continue
        row = to_upsert.get(cert) or dict(existing_map.get(cert) or empty_inventory_row(cert, infer_lab(cert)))
        if cert not in existing_map:
            row["Status"] = "Media only"
        row["Certificate Number"] = cert
        row["Lab"] = infer_lab(cert, row.get("Lab") or "")
        is_image = _is_image_url(url)
        row["Image URL" if is_image else "Video URL"] = url
        info = {"Certificate Number": cert, ("Image URL" if is_image else "Video URL"): url, "backup": "skipped"}

        if is_image:
            info["backup"] = "image link saved"
        elif try_drive_backup and _has_gdrive_folder():
            up = download_and_upload_video_to_drive(cert, url)
            if up.get("success"):
                row["Video Backup Drive Link"] = up["drive_link"]
                info.update(backup="uploaded", **{"Video Backup Drive Link": up["drive_link"]})
            elif up.get("link_saved_only"):
                info.update(backup="link only (not direct video)", note=up.get("error", ""))
            else:
                info.update(backup="failed", note=up.get("error", ""))
        else:
            info["backup"] = "link saved (Drive not configured or disabled)"
        to_upsert[cert] = row
        results.append(info)

    res = upsert_rows(list(to_upsert.values())) if to_upsert else {"inserted": 0, "updated": 0, "unchanged": 0, "skipped": 0, "warning": None}
    return results, res


# -------------------------------------------------
# Certificate preview (dialog)
# -------------------------------------------------
def render_certificate_preview(cert: str, cert_link: str = ""):
    """Overlay: certificate image first, then compact specs and actions."""
    cert = str(cert or "").strip()
    if not cert:
        return
    existing = load_all_inventory()
    link = cert_link
    backup_link = ""
    match_row = None
    if not existing.empty:
        match = existing[existing["Certificate Number"].astype(str) == cert]
        if not match.empty:
            match_row = match.iloc[0].to_dict()
            link = link or str(match_row.get("CERTIFICATE LINK") or "")
            backup_link = str(match_row.get("Certificate PDF Backup Drive Link") or "").strip()

    def _v(key, default="—"):
        if not match_row:
            return default
        val = match_row.get(key)
        return str(val) if val not in (None, "") else default

    with st.spinner("Loading certificate…"):
        dl = get_certificate_pdf(cert, link)
    pdf_bytes = dl.get("pdf_bytes") if dl.get("success") else None
    if pdf_bytes:
        images = pdf_to_preview_images(pdf_bytes, max_pages=1, scale=1.6)
        if images:
            st.image(images[0], **_STRETCH)
        st.download_button(
            "Download PDF", data=pdf_bytes, file_name=f"{cert}_certificate.pdf",
            mime="application/pdf", key=f"prev_dl_{cert}",
        )
    else:
        st.warning(dl.get("error", "Certificate file is not available."))

    st.caption(
        f"{_v('Lab')} · {_v('SHAPE AND CUT')} · {_v('CARAT WEIGHT')} · "
        f"{_v('COLOR GRADE')} / {_v('CLARITY GRADE')} · {_v('MEASUREMENTS')} · {_v('Process')}"
    )

    c1, c2, c3 = st.columns(3)
    with c1:
        do_backup = st.button("Save PDF copy", key=f"prev_bak_{cert}", disabled=not _has_gdrive_folder())
    with c2:
        if _clean_url(link):
            st.link_button("Open report", link, **_STRETCH)
    with c3:
        if _clean_url(backup_link):
            st.link_button("Saved copy", backup_link, **_STRETCH)
    m1, m2 = st.columns(2)
    with m1:
        if _clean_url(_v("Video URL", "")):
            st.link_button("Watch video", _v("Video URL", ""), **_STRETCH)
    with m2:
        if _clean_url(_v("Image URL", "")):
            st.link_button("View image", _v("Image URL", ""), **_STRETCH)

    if do_backup and _has_gdrive_folder():
        with st.spinner("Saving certificate…"):
            res = backup_certificate_pdf_to_drive(cert, link)
        if res.get("success"):
            row = dict(match_row or empty_inventory_row(cert, infer_lab(cert)))
            if not match_row:
                row["Status"] = "Link only"
            row["Certificate Number"] = cert
            row["Certificate PDF Backup Drive Link"] = res["drive_link"]
            if link:
                row["CERTIFICATE LINK"] = link
            report_upsert(upsert_rows([row]))
        else:
            st.error(res.get("error", "Unable to save certificate copy."))


@st.dialog("Certificate preview", width="large")
def certificate_preview_dialog(cert: str, cert_link: str = ""):
    render_certificate_preview(cert, cert_link)


def open_certificate_preview(cert: str, cert_link: str = ""):
    cert = str(cert or "").strip()
    if cert:
        certificate_preview_dialog(cert, cert_link)


def maybe_open_preview(state_key: str, sel_rows, frame: pd.DataFrame) -> None:
    """Open the preview dialog once per newly selected row (not on every rerun)."""
    if sel_rows and sel_rows[0] < len(frame):
        crow = frame.iloc[sel_rows[0]]
        cert = _s(crow.get("Certificate Number"))
        link = _s(crow.get("CERTIFICATE LINK"))
        if st.session_state.get(state_key) != cert:
            st.session_state[state_key] = cert
            open_certificate_preview(cert, link)
    else:
        st.session_state[state_key] = None


def render_inventory_subtotals(df: pd.DataFrame, title: str = "Subtotals", expanded: bool = False):
    """Compact summary in an expander so the table stays primary."""
    s = inventory_subtotals(df)
    price_txt = f"{s['total_price']:,.0f}" if s["total_price"] else "—"
    label = (
        f"Σ {title}:  {s['count']} pcs · {s['total_carat']:.2f} ct · "
        f"avg {s['avg_carat']:.2f} · price {price_txt} · video {s['with_video']}"
    )
    with st.expander(label, expanded=expanded):
        c1, c2, c3, c4, c5 = st.columns(5)
        c1.metric("Pieces", s["count"])
        c2.metric("Total ct", f"{s['total_carat']:.2f}")
        c3.metric("Avg ct", f"{s['avg_carat']:.2f}")
        c4.metric("Price Σ", price_txt)
        c5.metric("Video", s["with_video"])
        if s["count"] == 0:
            return
        b1, b2, b3 = st.columns(3)
        with b1:
            if s["by_shape"]:
                st.dataframe(
                    pd.DataFrame({"Shape": list(s["by_shape"].keys()), "#": list(s["by_shape"].values())}),
                    hide_index=True, **_STRETCH, height=160,
                )
        with b2:
            if s["by_color"]:
                st.dataframe(
                    pd.DataFrame({"Color": list(s["by_color"].keys()), "#": list(s["by_color"].values())}),
                    hide_index=True, **_STRETCH, height=160,
                )
        with b3:
            if s["by_clarity"]:
                st.dataframe(
                    pd.DataFrame({"Clarity": list(s["by_clarity"].keys()), "#": list(s["by_clarity"].values())}),
                    hide_index=True, **_STRETCH, height=160,
                )


init_db()

# -------------------------------------------------
# Helper functions
# -------------------------------------------------

def clean_report_number(raw: str) -> str:
    """
    Clean and normalize report number.
    Handles formats like:
      LG833638417
      lg 833638417
      GIA# 1553362669
      GIA 6555540885
      1553362669
    """
    cleaned = raw.strip().upper()
    # Remove common prefixes and symbols (GIA#, GIA , IGI, etc.)
    cleaned = re.sub(r'^(GIA|IGI)[\s#:.\-]*', '', cleaned)
    cleaned = re.sub(r'[^A-Za-z0-9]', '', cleaned)
    return cleaned


def is_gia_token_url(text: str) -> bool:
    """Detect special GIA PDF token links."""
    text = text.strip()
    return (
        "pdf.gia.edu" in text.lower()
        or "report-check-objects" in text.lower()
        or (text.startswith("http") and "ReportNumber=" in text)
    )


def is_igi(report_no: str) -> bool:
    """Detect IGI report (starts with LG)."""
    return str(report_no).strip().upper().startswith("LG")


def is_gia(report_no: str) -> bool:
    """
    Detect GIA-style report.
    Accepts pure numeric strings of reasonable length (typical GIA reports are 9–12 digits).
    """
    s = str(report_no).strip()
    return s.isdigit() and 8 <= len(s) <= 13


def infer_lab(cert: str, current_lab: str = "") -> str:
    """Fill blank/unknown Lab from certificate number pattern."""
    lab = (current_lab or "").strip()
    if lab in ("IGI", "GIA"):
        return lab
    c = str(cert or "").strip()
    if is_igi(c):
        return "IGI"
    if is_gia(c):
        return "GIA"
    return lab or "Unknown"



def extract_text_from_pdf(content: bytes) -> str:
    """
    Robust multi-method text extraction from IGI PDF bytes.
    Tries pdfplumber first, then falls back to other strategies.
    """
    text = ""

    # Method 1: pdfplumber (best quality)
    if HAS_PDFPLUMBER:
        try:
            with pdfplumber.open(io.BytesIO(content)) as pdf:
                for page in pdf.pages:
                    page_text = page.extract_text() or ""
                    text += page_text + "\n"
            if len(text.strip()) > 200:
                return text
        except Exception:
            pass

    # Method 2: Try pypdf if available
    try:
        from pypdf import PdfReader
        reader = PdfReader(io.BytesIO(content))
        for page in reader.pages:
            page_text = page.extract_text() or ""
            text += page_text + "\n"
        if len(text.strip()) > 200:
            return text
    except Exception:
        pass

    # Method 3: Last-resort raw decode (captures a lot of the text stream)
    try:
        raw = content.decode("latin-1", errors="ignore")
        # Keep only printable-ish characters and normalize whitespace
        raw = re.sub(r'[^\x20-\x7E\n\r\t]', ' ', raw)
        text = re.sub(r'[ \t]+', ' ', raw)
        return text
    except Exception:
        return text


def empty_inventory_row(cert: str = "", lab: str = "") -> Dict[str, Any]:
    """Full inventory schema matching the Excel template."""
    return {
        "Certificate Number": cert,
        "DESCRIPTION": "LABORATORY GROWN DIAMOND" if lab == "IGI" else ("NATURAL DIAMOND" if lab == "GIA" else ""),
        "SHAPE AND CUT": None,
        "CARAT WEIGHT": None,
        "COLOR GRADE": None,
        "CLARITY GRADE": None,
        "MEASUREMENTS": None,
        "CUT": None,
        "POLISH": None,
        "SYMMETRY": None,
        "FLUORESCENCE": None,
        "Process": None,
        "FGI Item Number": "",
        "Date Shipped from India": "",
        "For stock or Customer": "",
        "Production Order #, if for stock": "",
        "Current Location/Status": "",
        "Price Per Carat": "",
        "Price For stone": "",
        "CERTIFICATE LINK": "",
        "Comment": "",
        "Video URL": "",
        "Video Backup Drive Link": "",
        "Certificate PDF Backup Drive Link": "",
        "Lab": lab,
        "Status": "Error",
        "Notes": "",
    }


# -------------------------------------------------
# PDF parsing (single shared path for IGI / GIA / uploaded PDFs)
# -------------------------------------------------
_SEP = r"[\s.:]*"     # GIA pads labels with dot leaders: "Carat Weight ....... 0.50 carat"
_CLARITY = r"((?:FL|IF|VVS\s*[12]|VS\s*[12]|SI\s*[12]|I\s*[123]))"


def normalize_pdf_text(text: str) -> str:
    """Upper-case and normalise punctuation so one set of regexes fits all labs."""
    t = (text or "").upper()
    t = t.replace("×", "X").replace("–", "-").replace("—", "-")
    t = re.sub(r"(?<=[A-Z])-(?=[A-Z])", " ", t)      # CUT-CORNERED -> CUT CORNERED
    return t


def detect_lab_from_pdf_text(text_upper: str) -> str:
    """Decide the lab by report-number shape first, then by whichever name appears first."""
    if re.search(r"\bLG\d{8,12}\b", text_upper):
        return "IGI"
    igi = re.search(r"INTERNATIONAL GEMOLOGICAL INSTITUTE|\bIGI\b", text_upper)
    gia = re.search(r"GEMOLOGICAL INSTITUTE OF AMERICA|\bGIA\b", text_upper)
    if igi and gia:
        return "IGI" if igi.start() < gia.start() else "GIA"
    if igi:
        return "IGI"
    if gia:
        return "GIA"
    return "Unknown"


def extract_report_number_from_pdf_text(text_upper: str, lab: str = "") -> str:
    m = re.search(r"\b(LG\d{8,12})\b", text_upper)
    if m:
        return m.group(1)
    m = re.search(rf"(?:IGI\s+)?REPORT\s+NUMBER{_SEP}(LG?\d{{8,12}})", text_upper)
    if m:
        val = m.group(1)
        if not val.startswith("LG") and lab == "IGI":
            return f"LG{val}" if val.isdigit() else val
        return val
    m = re.search(rf"GIA\s+REPORT\s+(?:NUMBER|#)?{_SEP}(\d{{8,13}})", text_upper)
    if m:
        return m.group(1)
    m = re.search(rf"REPORT\s+NUMBER{_SEP}(\d{{8,13}})", text_upper)
    if m:
        return m.group(1)
    return ""


def apply_grading_fields_from_text(result: Dict[str, Any], text: str) -> Dict[str, Any]:
    """Fill shape, measurements, carat, color, clarity, cut quality, process from PDF text."""
    text_upper = normalize_pdf_text(text)

    shape = parse_shape_and_cutting_style(text_upper)
    if shape:
        result["SHAPE AND CUT"] = shape

    for pat in [
        rf"MEASUREMENTS?{_SEP}([\d\.\-\sX]+?\s*MM)",
        r"([\d\.]+\s*-\s*[\d\.]+\s*X\s*[\d\.]+\s*MM)",
        r"([\d\.]+\s*X\s*[\d\.]+\s*X\s*[\d\.]+\s*MM)",
    ]:
        m = re.search(pat, text_upper)
        if m:
            size = re.sub(r"\s+", " ", m.group(1).strip().replace("X", "×"))
            size = size.replace("MM", "mm") if "MM" in size else size + " mm"
            result["MEASUREMENTS"] = size
            break

    for pat in [
        rf"CARAT\s+WEIGHT{_SEP}(\d+\.\d{{1,3}})\s*CARATS?",     # labelled value first
        r"(\d+\.\d{2})\s*CARATS?",
        r"(\d+\.\d{2})\s*CT\b",
    ]:
        m = re.search(pat, text_upper)
        if m:
            result["CARAT WEIGHT"] = f"{m.group(1)} ct"
            break

    color = parse_color_grade(text_upper)
    if color:
        result["COLOR GRADE"] = color

    for pat in [rf"\bCLARITY\s+GRADE{_SEP}{_CLARITY}", rf"\bCLARITY{_SEP}{_CLARITY}"]:
        m = re.search(pat, text_upper)
        if m:
            result["CLARITY GRADE"] = re.sub(r"\s+", "", m.group(1)).upper()
            break

    quality = r"(IDEAL|EXCELLENT|VERY GOOD|GOOD|FAIR|POOR)"
    for fld, label in (("CUT", r"CUT\s+GRADE"), ("POLISH", r"POLISH"), ("SYMMETRY", r"SYMMETRY")):
        m = re.search(rf"\b{label}{_SEP}{quality}", text_upper)
        if m:
            result[fld] = m.group(1).title()
    m = re.search(rf"\bFLUORESCENCE{_SEP}(NONE|FAINT|MEDIUM|STRONG|VERY STRONG)", text_upper)
    if m:
        result["FLUORESCENCE"] = m.group(1).title()

    if re.search(r"CHEMICAL\s+VAPOR\s+DEPOSITION|\bCVD\b", text_upper):
        result["Process"] = "CVD"
    elif re.search(r"HIGH\s+PRESSURE\s+HIGH\s+TEMPERATURE|\bHPHT\b", text_upper):
        result["Process"] = "HPHT"

    if "LABORATORY GROWN" in text_upper or "LAB GROWN" in text_upper:
        result["DESCRIPTION"] = "LABORATORY GROWN DIAMOND"
    elif "NATURAL" in text_upper and "DIAMOND" in text_upper:
        result["DESCRIPTION"] = "NATURAL DIAMOND"

    return result


def finalize_result(
    result: Dict[str, Any], source: str, success_at: int = 3,
    partial_at: int = 1, success_label: str = "Success",
) -> Dict[str, Any]:
    """Set Status / Notes from how many core fields were extracted."""
    filled = sum(1 for k in CORE_FIELDS if result.get(k))
    if filled >= success_at:
        result["Status"] = success_label
        result["Notes"] = f"{source} • {filled}/5 core fields"
    elif filled >= partial_at:
        result["Status"] = "Partial"
        result["Notes"] = f"{source} • partial {filled}/5 fields"
    else:
        result["Status"] = "Parse Error"
        result["Notes"] = f"{source} • key fields not found"
    return result


def parse_certificate_pdf_bytes(pdf_bytes: bytes, filename: str = "") -> Dict[str, Any]:
    """Parse an uploaded IGI/GIA certificate PDF into an inventory row."""
    if not pdf_bytes or pdf_bytes[:4] != b"%PDF":
        row = empty_inventory_row("", "Unknown")
        row.update(Status="Error", Notes="Not a valid PDF file")
        return row

    text = extract_text_from_pdf(pdf_bytes)
    if not text or len(text.strip()) < 40:
        row = empty_inventory_row("", "Unknown")
        row.update(Status="Parse Error", Notes="Could not extract text from PDF")
        return row

    text_upper = normalize_pdf_text(text)
    lab = detect_lab_from_pdf_text(text_upper)
    cert = extract_report_number_from_pdf_text(text_upper, lab)
    if not cert and filename:
        m = re.search(r"(LG\d{8,12}|\d{8,13})", filename.upper())
        if m:
            cert = m.group(1)

    lab = lab if lab != "Unknown" else infer_lab(cert or "")
    result = empty_inventory_row(cert or "Unknown", lab)
    result["Lab"] = lab
    if cert:
        if lab == "IGI" and cert.upper().startswith("LG"):
            result["CERTIFICATE LINK"] = f"https://pdf.igi.org/FDR{re.sub(r'^LG', '', cert, flags=re.I)}.pdf"
        elif lab == "GIA" and cert.isdigit():
            result["CERTIFICATE LINK"] = f"https://www.gia.edu/report-check?reportno={cert}"

    apply_grading_fields_from_text(result, text_upper)
    finalize_result(result, "Uploaded PDF")
    if not cert:
        result["Notes"] += " · report number not found (not saved)"
    return result


KNOWN_SHAPES = [
    "CUT CORNERED RECTANGULAR MODIFIED BRILLIANT",
    "CUT CORNERED SQUARE MODIFIED BRILLIANT",
    "SQUARE CUSHION MODIFIED BRILLIANT",
    "RECTANGULAR CUSHION MODIFIED BRILLIANT",
    "RECTANGULAR MODIFIED BRILLIANT",
    "SQUARE MODIFIED BRILLIANT",
    "CUSHION MODIFIED BRILLIANT",
    "PEAR MODIFIED BRILLIANT",
    "OVAL MODIFIED BRILLIANT",
    "HEART MODIFIED BRILLIANT",
    "MARQUISE MODIFIED BRILLIANT",
    "SQUARE EMERALD CUT",
    "ROUND BRILLIANT",
    "PRINCESS CUT",
    "CUSHION BRILLIANT",
    "OVAL BRILLIANT",
    "PEAR BRILLIANT",
    "MARQUISE BRILLIANT",
    "EMERALD CUT",
    "RADIANT CUT",
    "HEART BRILLIANT",
    "ASSCHER CUT",
    "TRIANGLE BRILLIANT",
    "TRILLIANT",
    "BAGUETTE",
    "TAPERED BAGUETTE",
]
_SHAPE_WORDS = {
    "CUT", "CORNERED", "RECTANGULAR", "SQUARE", "MODIFIED", "BRILLIANT",
    "ROUND", "PRINCESS", "CUSHION", "OVAL", "PEAR", "MARQUISE", "EMERALD",
    "RADIANT", "HEART", "ASSCHER", "TRIANGLE", "TRILLIANT", "BAGUETTE",
    "TAPERED", "STEP", "MIXED",
}


_SHAPE_QUALIFIERS = {"SQUARE", "RECTANGULAR", "ELONGATED", "CUT", "CORNERED"}


def _with_qualifiers(text: str, phrase: str) -> str:
    """Keep the words in front of a known phrase: 'SQUARE CUSHION BRILLIANT' must not become 'CUSHION BRILLIANT'."""
    lead: List[str] = []
    for word in reversed(text[:text.find(phrase)].split()):
        if word not in _SHAPE_QUALIFIERS:
            break
        lead.insert(0, word)
    while lead and lead[0] == "CUT" and lead[1:2] != ["CORNERED"]:   # a stray "CUT" is not part of the name
        lead.pop(0)
    return " ".join(lead + [phrase])


def parse_shape_and_cutting_style(text_upper: str) -> Optional[str]:
    """
    Extract the full shape name from lab PDF text. Searches the text that follows
    the "Shape and Cutting Style" label (multi-line safe, ignores % noise); the
    longest matching known phrase wins. Only when the label is absent does it
    fall back to scanning the whole document.
    """
    if not text_upper:
        return None

    m = re.search(
        r"SHAPE\s+AND\s+CUTTING\s+STYLE[\s.:]*(.{5,120}?)(?:"
        r"MEASUREMENTS?|GRADING\s+RESULTS|CARAT\s+WEIGHT|COLOR\s+GRADE|CLARITY\s+GRADE|"
        r"PROPORTIONS|ADDITIONAL\s+GRADING|$)",
        text_upper, flags=re.DOTALL,
    )
    if not m:
        hits = [p for p in KNOWN_SHAPES if p in text_upper]
        return _with_qualifiers(text_upper, max(hits, key=len)).title() if hits else None

    blob = re.sub(r"\s+", " ", re.sub(r"[\n\r]+", " ", m.group(1))).strip()
    blob = re.sub(r"\s+", " ", re.sub(r"\b\d+\.?\d*\s*%?", " ", blob)).strip()

    hits = [p for p in KNOWN_SHAPES if p in blob]
    if hits:
        return _with_qualifiers(blob, max(hits, key=len)).title()

    tokens: List[str] = []
    for tok in re.findall(r"[A-Z]+", blob):
        if tok in _SHAPE_WORDS:
            tokens.append(tok)
        elif tokens and tok in ("MM", "CARAT", "CARATS", "GRADING", "RESULTS"):
            break
        elif len(tokens) >= 2:
            break
    if len(tokens) >= 2:
        shape = " ".join(tokens)
        if 4 < len(shape) < 80:
            return shape.title()
    return None


# -------------------------------------------------
# Lab fetchers
# -------------------------------------------------
def fetch_igi_report(report_no: str) -> Dict[str, Any]:
    """Fetch a live IGI Laboratory Grown Diamond report from the official PDF."""
    number_only = re.sub(r"^LG", "", report_no, flags=re.IGNORECASE)
    cert = report_no if report_no.upper().startswith("LG") else f"LG{number_only}"
    pdf_url = f"https://pdf.igi.org/FDR{number_only}.pdf"

    result = empty_inventory_row(cert, "IGI")
    result["CERTIFICATE LINK"] = pdf_url
    try:
        resp = safe_get(pdf_url, allowed_host_suffixes=CERT_ALLOWED_HOST_SUFFIXES,
                        stream=True, timeout=25, headers={"Accept": "application/pdf,*/*"})
        if resp.status_code == 404:
            resp.close()
            result.update(
                Status="Not Found",
                Notes="Certificate PDF not available from laboratory at this time",
            )
            result["CERTIFICATE LINK"] = f"https://www.igi.org/Verify-Your-Report/?r={cert}"
            return result
        if resp.status_code != 200:
            result.update(Status=f"HTTP {resp.status_code}", Notes="Could not download PDF")
            resp.close()
            return result

        content = read_capped(resp, MAX_PDF_BYTES)
        text = extract_text_from_pdf(content) if content[:4] == b"%PDF" else ""
        if not text or len(text.strip()) < 100:
            result.update(Status="Parse Error", Notes="Could not extract readable text from PDF")
            return result

        apply_grading_fields_from_text(result, text)
        if not result.get("Process"):
            result["Process"] = "Unknown"
        finalize_result(result, "Fetched live")
    except UnsafeURL as e:
        result.update(Status="Error", Notes=f"Blocked: {e}")
    except Exception as e:
        logger.warning("IGI fetch failed for %s: %s", cert, e)
        result.update(Status="Error", Notes=str(e)[:150])
    return result


def fetch_gia_from_token(token_url: str) -> Dict[str, Any]:
    """
    Download a GIA report PDF using a special token link
    (https://pdf.gia.edu/?ReportNumber=HASH) and extract grading data.
    """
    result = empty_inventory_row("Unknown", "GIA")
    result["Process"] = "—"
    result["CERTIFICATE LINK"] = token_url
    hdrs = {"Accept": "application/pdf,text/html,*/*"}
    try:
        resp = safe_get(token_url, allowed_host_suffixes=CERT_ALLOWED_HOST_SUFFIXES,
                        stream=True, timeout=20, headers=hdrs)
        ct = (resp.headers.get("Content-Type") or "").lower()
        body = read_capped(resp, MAX_PDF_BYTES)

        pdf_url = None
        if body[:4] == b"%PDF" or "pdf" in ct:
            pdf_bytes = body
        else:
            html = body.decode("utf-8", errors="ignore")
            m = re.search(r'https://[^"\']+\.pdf[^"\']*', html) or \
                re.search(r'window\.location\s*=\s*\(\s*["\'](https://[^"\']+)["\']', html)
            if not m:
                result["Notes"] = "Could not find PDF URL in token page"
                return result
            pdf_url = m.group(1) if m.lastindex else m.group(0)
            r2 = safe_get(pdf_url, allowed_host_suffixes=CERT_ALLOWED_HOST_SUFFIXES,
                          stream=True, timeout=30, headers=hdrs)
            if r2.status_code != 200:
                result["Notes"] = f"PDF download failed (HTTP {r2.status_code})"
                r2.close()
                return result
            pdf_bytes = read_capped(r2, MAX_PDF_BYTES)

        text = extract_text_from_pdf(pdf_bytes)
        if not text or len(text.strip()) < 80:
            result.update(Status="Parse Error", Notes="Downloaded PDF but could not extract text")
            return result

        text_upper = normalize_pdf_text(text)
        num = re.search(r"/(\d{8,13})\.pdf", pdf_url or token_url)
        if num:
            result["Certificate Number"] = num.group(1)
        else:
            m = re.search(rf"GIA\s+REPORT\s+NUMBER{_SEP}(\d{{8,13}})", text_upper)
            if m:
                result["Certificate Number"] = m.group(1)

        apply_grading_fields_from_text(result, text_upper)
        if not result.get("Process"):
            result["Process"] = "—"
        finalize_result(result, "Extracted from GIA PDF", success_at=4, partial_at=2,
                        success_label="Success (Token PDF)")
        if not _valid_cert(result["Certificate Number"]):
            result["Notes"] += " · report number not found (not saved)"
    except UnsafeURL as e:
        result.update(Status="Error", Notes=f"Blocked: {e}")
    except Exception as e:
        logger.warning("GIA token fetch failed: %s", e)
        result.update(Status="Error", Notes=str(e)[:120])
    return result


def fetch_gia_info(report_no: str) -> Dict[str, Any]:
    """
    GIA lookup by number. GIA blocks scripted access to report data, so this
    returns a clean report-check link only; use a token link or PDF upload to
    capture grading fields.
    """
    result = empty_inventory_row(report_no, "GIA")
    result["Process"] = "—"
    result["DESCRIPTION"] = "NATURAL DIAMOND"
    result["CERTIFICATE LINK"] = f"https://www.gia.edu/report-check?reportno={report_no}"
    result["Status"] = "Link Ready"
    result["Notes"] = "Open laboratory report check link"
    return result


def parse_color_grade(text_upper: str) -> Optional[str]:
    """
    D–Z colorless scale OR fancy color descriptions, e.g.:
      FANCY INTENSE YELLOW, FANCY VIVID PINK, FANCY LIGHT BLUE
    """
    if not text_upper:
        return None

    # Fancy / colored grades (check before single-letter D–Z)
    fancy = re.search(
        r"COLOR\s+GRADE[\s.:]*"
        r"((?:FANCY\s+)?"
        r"(?:VIVID|INTENSE|DEEP|DARK|LIGHT|VERY\s+LIGHT|FAINT)?\s*"
        r"(?:YELLOW|ORANGE|PINK|BLUE|GREEN|PURPLE|VIOLET|BROWN|GRAY|GREY|"
        r"CHAMPAGNE|COGNAC|BLACK|WHITE|RED|GRAYISH|GREYISH|BROWNISH|GREENISH|"
        r"YELLOWISH|ORANGEY|PINKISH|BLUISH)?"
        r"(?:\s+(?:YELLOW|ORANGE|PINK|BLUE|GREEN|PURPLE|VIOLET|BROWN|GRAY|GREY|"
        r"CHAMPAGNE|COGNAC|BLACK|WHITE|RED))*"
        r")",
        text_upper,
    )
    if fancy:
        val = re.sub(r"\s+", " ", fancy.group(1)).strip()
        # Reject empty / noise
        if val and not re.fullmatch(r"[D-Z]", val):
            # Must contain FANCY or a color word
            if "FANCY" in val or re.search(
                r"YELLOW|ORANGE|PINK|BLUE|GREEN|PURPLE|BROWN|GRAY|GREY|BLACK|WHITE|RED|CHAMPAGNE|COGNAC",
                val,
            ):
                return val.title()

    # Explicit "FANCY …" anywhere near color section
    m2 = re.search(
        r"\b(FANCY\s+(?:VIVID|INTENSE|DEEP|DARK|LIGHT|VERY\s+LIGHT|FAINT)?\s*"
        r"(?:YELLOW|ORANGE|PINK|BLUE|GREEN|PURPLE|VIOLET|BROWN|GRAY|GREY|"
        r"CHAMPAGNE|COGNAC|BLACK|WHITE|RED|"
        r"(?:GRAYISH|GREYISH|BROWNISH|GREENISH|YELLOWISH|ORANGEY|PINKISH|BLUISH)\s+\w+)"
        r")\b",
        text_upper,
    )
    if m2:
        return re.sub(r"\s+", " ", m2.group(1)).strip().title()

    # Standard D–Z
    m = re.search(r"COLOR\s+GRADE[\s.:]*([D-Z])\b", text_upper)
    if m:
        return m.group(1)
    return None


# -------------------------------------------------
# Smart inventory search
#   parse_query()    -> understands trade shorthand, ranges, lists, negation
#   smart_filter()   -> applies it
#   describe_query() -> "Understood as: ..." chips shown under the search box
#   suggest_terms()  -> "Did you mean ...?" when a word matches nothing
# -------------------------------------------------
SEARCH_COLUMNS = [
    "Certificate Number", "SHAPE AND CUT", "CARAT WEIGHT", "COLOR GRADE", "CLARITY GRADE",
    "Process", "FGI Item Number", "Current Location/Status", "For stock or Customer",
    "Comment", "DESCRIPTION", "Lab", "Production Order #, if for stock",
    "CUT", "POLISH", "SYMMETRY", "FLUORESCENCE", "MEASUREMENTS",
    "Assigned Order #", "Order Status", "Stock Status",
]

CLARITY_ORDER = ["FL", "IF", "VVS1", "VVS2", "VS1", "VS2", "SI1", "SI2", "SI3", "I1", "I2", "I3"]
_CLARITY_TOK = r"(?:FL|IF|VVS[12]?|VS[12]?|SI[123]?|I[123])"
COLOR_LETTERS = "DEFGHIJKLMNOPQRSTUVWXYZ"
_COLOR_PAIRS = {"DE", "EF", "FG", "GH", "HI", "IJ", "JK", "KL"}

# canonical shape -> (regex on the stored "SHAPE AND CUT" text, accepted query words)
# GIA/IGI name some shapes by cut style, so "princess" must also find "Square Modified Brilliant".
SHAPE_DEFS: Dict[str, Tuple[str, set]] = {
    "ROUND": (r"\bROUND\b", {"ROUND", "RD", "RB", "RND"}),
    "OVAL": (r"\bOVAL\b", {"OVAL", "OV", "OVL"}),
    "PEAR": (r"\bPEAR\b", {"PEAR", "PS"}),
    "MARQUISE": (r"MARQUISE", {"MARQUISE", "MARQUIS", "MQ"}),
    "PRINCESS": (r"PRINCESS|(?<!CORNERED )SQUARE MODIFIED BRILLIANT", {"PRINCESS", "PR", "PRN"}),
    "CUSHION": (r"CUSHION", {"CUSHION", "CU", "CUS", "CB"}),
    "EMERALD": (r"(?<!SQUARE )EMERALD", {"EMERALD", "EM", "EMD"}),
    "ASSCHER": (r"ASSCHER|SQUARE EMERALD", {"ASSCHER", "AS", "ASH"}),
    "RADIANT": (r"RADIANT|CUT[ -]CORNERED (?:RECTANGULAR|SQUARE)(?! STEP)", {"RADIANT", "RAD"}),
    "HEART": (r"HEART", {"HEART", "HS", "HT"}),
    "TRIANGLE": (r"TRILLIANT|TRILLION|TRIANGL|TRIANGUL", {"TRILLIANT", "TRILLION", "TRIANGLE", "TR"}),
    "BAGUETTE": (r"BAGUETTE", {"BAGUETTE", "BAG"}),
}
SEARCH_HELP = (
    "Mix any of these in one box:\n"
    "• Shape: round, oval, pear… or trade codes RD, OV, PS, PR, EM, CU, MQ, RAD, AS, HS\n"
    "• Carat: 1.5ct (1.50–1.59), 1ct (1.00–1.99), 1.52ct (exact), 1-2ct, >1.5, under 2ct, 2ct+, ~1.5ct\n"
    "• Colour: F, D-F, DEF, 'color G'   • Clarity: VS1, VS (VS1+VS2), VS1-SI1, VS+ (VS or better)\n"
    "• Process/lab: cvd, hpht, igi, gia   • Grades: 3EX\n"
    "• Price: under $5000, $2k-4k, >$1000   • Media: video, 'no video'\n"
    "• Orders: unassigned / available, assigned, or an order number like FRD-T5Q4\n"
    "• Dates: today, yesterday, last 7 days, this month, 2026-11-01..2026-11-05 (start with updated / shipped to change the field)\n"
    "• Certificates: paste several (LG123, LG456) to match any   • Exclude: -hpht   • Exact phrase: \"in vault\""
)

_SHAPE_ALIAS = {a: name for name, (_, al) in SHAPE_DEFS.items() for a in al}

_STOPWORDS = {
    "SHOW", "ME", "IN", "THE", "WITH", "AND", "OF", "FOR", "ALL", "ANY", "LIST", "FIND", "SEARCH",
    "PLEASE", "STONE", "STONES", "DIAMOND", "DIAMONDS", "CT", "CTS", "CARAT", "CARATS", "COLOR",
    "CLARITY", "SHAPE", "CUT", "GRADE", "MM", "OR", "A", "AN", "TO",
}

_NUM = r"\d+(?:\.\d+)?"


# ---- Date filtering (shared by the date-range control and the search box) ----
DATE_FIELDS = {
    "Added": "date_added",
    "Updated": "last_updated",
    "Shipped from India": "Date Shipped from India",
}
SHIPPED_DATE_DAYFIRST = True     # free-text shipping dates like 05/11/2026 are read as day/month/year


def _date_series(df: pd.DataFrame, col: str) -> pd.Series:
    """Parse a text date column to midnight timestamps (NaT where blank/unreadable)."""
    if col not in df.columns:
        return pd.Series(pd.NaT, index=df.index, dtype="datetime64[ns]")
    raw = df[col].fillna("").astype(str).str.strip()
    dayfirst = SHIPPED_DATE_DAYFIRST if col == "Date Shipped from India" else False
    try:
        out = pd.to_datetime(raw, errors="coerce", dayfirst=dayfirst, format="mixed")
    except (TypeError, ValueError):               # older pandas without format="mixed"
        out = pd.to_datetime(raw, errors="coerce", dayfirst=dayfirst)
    return out.dt.normalize()


def filter_by_date(df: pd.DataFrame, col: str, lo: date, hi: date) -> pd.DataFrame:
    if df.empty:
        return df
    lo, hi = min(lo, hi), max(lo, hi)
    ds = _date_series(df, col)
    return df[(ds >= pd.Timestamp(lo)) & (ds <= pd.Timestamp(hi))]


def date_preset_range(label: str) -> Optional[Tuple[date, date]]:
    today = date.today()
    if label == "Today":
        return today, today
    if label == "Yesterday":
        y = today - timedelta(days=1)
        return y, y
    if label == "Last 7 days":
        return today - timedelta(days=6), today
    if label == "Last 30 days":
        return today - timedelta(days=29), today
    if label == "This week":
        return today - timedelta(days=today.weekday()), today
    if label == "This month":
        return today.replace(day=1), today
    if label == "Last month":
        first_this = today.replace(day=1)
        last_prev = first_this - timedelta(days=1)
        return last_prev.replace(day=1), last_prev
    return None


DATE_PRESETS = ["Any date", "Today", "Yesterday", "Last 7 days", "Last 30 days",
                "This week", "This month", "Last month", "Custom range"]


@dataclass
class ParsedQuery:
    raw: str = ""
    certs: List[str] = field(default_factory=list)
    carat: Optional[Tuple[float, float]] = None
    price: Optional[Tuple[float, float]] = None
    shapes: List[str] = field(default_factory=list)
    colors: List[str] = field(default_factory=list)
    clarities: List[str] = field(default_factory=list)
    processes: List[str] = field(default_factory=list)
    labs: List[str] = field(default_factory=list)
    three_ex: bool = False
    has_video: Optional[bool] = None
    unassigned: Optional[bool] = None
    date_field: str = "date_added"
    date_range: Optional[Tuple[date, date]] = None
    phrases: List[str] = field(default_factory=list)
    terms: List[str] = field(default_factory=list)
    negatives: List[str] = field(default_factory=list)
    ignored: List[str] = field(default_factory=list)

    @property
    def is_empty(self) -> bool:
        return not any([
            self.certs, self.carat, self.price, self.shapes, self.colors, self.clarities,
            self.processes, self.labs, self.three_ex, self.has_video is not None, self.unassigned is not None,
            self.date_range, self.phrases, self.terms, self.negatives,
        ])


def _carat_interval(txt: str) -> Tuple[float, float]:
    """Trade-style reading of a typed carat: '1' -> 1.00–1.99, '1.5' -> 1.50–1.59, '1.52' -> exactly 1.52."""
    v = float(txt)
    dec = len(txt.split(".")[1]) if "." in txt else 0
    if dec == 0:
        return v, v + 0.995
    if dec == 1:
        return v, v + 0.095
    return v - 0.005, v + 0.005


def _intersect(cur: Optional[Tuple[float, float]], new: Tuple[float, float]) -> Tuple[float, float]:
    return new if cur is None else (max(cur[0], new[0]), min(cur[1], new[1]))


def _expand_clarity(tok: str) -> List[str]:
    return {"VVS": ["VVS1", "VVS2"], "VS": ["VS1", "VS2"], "SI": ["SI1", "SI2", "SI3"]}.get(tok, [tok])


def _color_span(a: str, b: str) -> List[str]:
    i, j = sorted((COLOR_LETTERS.index(a), COLOR_LETTERS.index(b)))
    return list(COLOR_LETTERS[i:j + 1])


def parse_query(query: str) -> ParsedQuery:
    pq = ParsedQuery(raw=query or "")
    q = " " + (query or "").upper().replace("“", '"').replace("”", '"').replace("COLOUR", "COLOR") + " "
    q = re.sub(r"(?<=\d),(?=\d{3}(?!\d))", "", q)       # 5,000 -> 5000
    q = re.sub(r"(?<=\d),(?=\d{1,2}(?!\d))", ".", q)    # 1,5ct -> 1.5ct
    q = re.sub(r"\b(VVS|VS|SI|I)\s*-?\s*([123])\b", r"\1\2", q)   # "VS 1" / "VS-1" -> VS1

    def take(pattern: str):
        """Return all matches of pattern and blank them out of the working string."""
        nonlocal q
        found = list(re.finditer(pattern, q))
        if found:
            q = re.sub(pattern, " ", q)
        return found

    def kval(num: str, k: Optional[str]) -> float:
        return float(num) * (1000 if k else 1)

    # --- quoted phrases ---
    for m in take(r'"([^"]+)"'):
        pq.phrases.append(m.group(1).strip())

    # --- dates: "today", "last 14 days", "added 2026-11-01..2026-11-05", "shipped 2026-10-30" ---
    _fld = r"(ADDED|UPDATED|SHIPPED)"

    def _set_date(word: Optional[str], lo: date, hi: date) -> None:
        pq.date_field = {"UPDATED": "last_updated", "SHIPPED": "Date Shipped from India"}.get(word or "", "date_added")
        pq.date_range = (min(lo, hi), max(lo, hi))

    for m in take(rf"\b(?:{_fld}\s+)?(\d{{4}}-\d{{2}}-\d{{2}})(?:\s*(?:\.\.|TO)\s*(\d{{4}}-\d{{2}}-\d{{2}}))?\b"):
        try:
            d1 = date.fromisoformat(m.group(2))
            d2 = date.fromisoformat(m.group(3)) if m.group(3) else d1
        except ValueError:
            pq.ignored.append(m.group(0).strip())
            continue
        _set_date(m.group(1), d1, d2)
    for m in take(rf"\b(?:{_fld}\s+)?(TODAY|YESTERDAY|THIS\s+WEEK|THIS\s+MONTH|LAST\s+MONTH|LAST\s+(\d+)\s+(DAY|WEEK|MONTH)S?)\b"):
        phrase = re.sub(r"\s+", " ", m.group(2)).capitalize()
        rng = date_preset_range(phrase)
        if rng is None and m.group(3):
            n, unit, today = int(m.group(3)), m.group(4), date.today()
            if unit == "MONTH":
                lo = (pd.Timestamp(today) - pd.DateOffset(months=n)).date() + timedelta(days=1)
            else:
                lo = today - timedelta(days=(n * (7 if unit == "WEEK" else 1)) - 1)
            rng = (lo, today)
        if rng:
            _set_date(m.group(1), *rng)

    # --- order allocation: "unassigned" / "available" = no order yet; "assigned" = has an order ---
    if take(r"\bUNASSIGNED\b|\bAVAILABLE\b"):
        pq.unassigned = True
    if take(r"\bASSIGNED\b"):
        pq.unassigned = False if pq.unassigned is None else pq.unassigned

    # --- video flags ---
    if take(r"\bNO\s*VIDEOS?\b|\bWITHOUT\s+VIDEOS?\b|(?<!\S)-VIDEOS?\b"):
        pq.has_video = False
    if take(r"\bWITH\s+VIDEOS?\b|\bVIDEOS?\b"):
        pq.has_video = True if pq.has_video is None else pq.has_video

    # --- exclusions: -word (taken early so "-hpht" is not read as a process filter) ---
    for m in take(r"(?<!\S)-([A-Z0-9]{2,})\b"):
        pq.negatives.append(m.group(1))

    # --- price (needs a $ so it never collides with carat) ---
    for m in take(rf"\$\s*({_NUM})\s*(K)?\s*(?:-|TO)\s*\$?\s*({_NUM})\s*(K)?"):
        pq.price = _intersect(pq.price, (kval(m.group(1), m.group(2)), kval(m.group(3), m.group(4))))
    for m in take(rf"(?:UNDER|BELOW|MAX|<=?)\s*\$\s*({_NUM})\s*(K)?"):
        pq.price = _intersect(pq.price, (0.0, kval(m.group(1), m.group(2))))
    for m in take(rf"(?:OVER|ABOVE|MIN|>=?)\s*\$\s*({_NUM})\s*(K)?"):
        pq.price = _intersect(pq.price, (kval(m.group(1), m.group(2)), float("inf")))
    for m in take(rf"\$\s*({_NUM})\s*(K)?"):                       # lone $N -> around N (±10%)
        v = kval(m.group(1), m.group(2))
        pq.price = _intersect(pq.price, (v * 0.9, v * 1.1))

    # --- carat ---
    unit = r"(?:CTS?|CARATS?)"
    nb = r"(?<![A-Z0-9.])"
    for m in take(rf"{nb}({_NUM})\s*(?:-|TO)\s*({_NUM})\s*{unit}\b"):
        pq.carat = _intersect(pq.carat, (float(m.group(1)), float(m.group(2)) + 0.004))
    for m in take(rf"(?:UNDER|BELOW|MAX|<=?)\s*({_NUM})\s*(?:{unit}\b)?"):
        pq.carat = _intersect(pq.carat, (0.0, float(m.group(1)) + 0.004))
    for m in take(rf"(?:OVER|ABOVE|MIN|>=?)\s*({_NUM})\s*(?:{unit}\b)?"):
        pq.carat = _intersect(pq.carat, (float(m.group(1)) - 0.004, float("inf")))
    for m in take(rf"{nb}({_NUM})\s*(?:{unit})?\s*\+"):
        pq.carat = _intersect(pq.carat, (float(m.group(1)) - 0.004, float("inf")))
    for m in take(rf"(?:~|ABOUT|AROUND|APPROX\.?)\s*({_NUM})\s*(?:{unit}\b)?"):
        v = float(m.group(1))
        pq.carat = _intersect(pq.carat, (v - CARAT_TOLERANCE, v + CARAT_TOLERANCE))
    for m in take(rf"{nb}({_NUM})\s*{unit}\b"):
        pq.carat = _intersect(pq.carat, _carat_interval(m.group(1)))
    for m in take(rf"{nb}(\d{{1,2}}\.\d{{1,2}})(?![\d.]|\s*(?:MM|X)\b)"):   # bare "1.51" is a carat
        pq.carat = _intersect(pq.carat, _carat_interval(m.group(1)))

    # --- certificate numbers / fragments (several => match ANY, so pasted lists work) ---
    for m in take(r"\bLG\w{3,}\b|\b\d{4,}\b"):
        pq.certs.append(m.group(0))

    # --- clarity: ranges, "VS1+", groups ("VS"), singles ---
    for m in take(rf"\b({_CLARITY_TOK})\s*(?:-|TO)\s*({_CLARITY_TOK})\b"):
        a, b = _expand_clarity(m.group(1))[0], _expand_clarity(m.group(2))[-1]
        i, j = sorted((CLARITY_ORDER.index(a), CLARITY_ORDER.index(b)))
        pq.clarities += CLARITY_ORDER[i:j + 1]
    for m in take(rf"\b({_CLARITY_TOK})\s*(?:\+|OR\s+BETTER)"):
        pq.clarities += CLARITY_ORDER[:CLARITY_ORDER.index(_expand_clarity(m.group(1))[-1]) + 1]
    for m in take(rf"\b({_CLARITY_TOK})\b"):
        pq.clarities += _expand_clarity(m.group(1))

    # --- colour: "color G", "D-F", trade groups "DEF", bare letters ---
    for m in take(r"\bCOLOR\s*:?\s*([D-Z])\b|\b([D-Z])\s+COLOR\b"):
        pq.colors.append(m.group(1) or m.group(2))
    for m in take(r"\b([D-Z])\s*-\s*([D-Z])\b"):
        pq.colors += _color_span(m.group(1), m.group(2))

    def _color_group(m):
        s = m.group(1)
        consecutive = all(ord(s[i + 1]) - ord(s[i]) == 1 for i in range(len(s) - 1))
        if consecutive and (len(s) >= 3 or s in _COLOR_PAIRS):
            pq.colors.extend(s)
            return " "
        return m.group(0)

    q = re.sub(r"\b([D-Z]{2,4})\b", _color_group, q)
    for m in take(r"(?<![\w$])([D-Z])(?![\w$])"):
        pq.colors.append(m.group(1))

    # --- shapes (several => match ANY) ---
    alias_re = r"\b(" + "|".join(sorted(map(re.escape, _SHAPE_ALIAS), key=len, reverse=True)) + r")\b"
    for m in take(alias_re):
        pq.shapes.append(_SHAPE_ALIAS[m.group(1)])

    # --- process / lab / grades ---
    for m in take(r"\b(CVD|HPHT)\b"):
        pq.processes.append(m.group(1))
    for m in take(r"\b(IGI|GIA)\b"):
        pq.labs.append(m.group(1))
    if take(r"\b3\s*EX\b|\bEX\s+EX\s+EX\b|\b3X\b"):
        pq.three_ex = True

    # --- whatever is left: free-text terms (all must match) ---
    for tok in re.findall(r"[A-Z0-9][A-Z0-9#/.\-]*", q):
        tok = tok.strip(".-")
        if not tok or tok in _STOPWORDS:
            continue
        if len(tok) < 2:
            pq.ignored.append(tok)
        else:
            pq.terms.append(tok)

    # de-duplicate, keep order
    for attr in ("certs", "shapes", "colors", "clarities", "processes", "labs"):
        setattr(pq, attr, list(dict.fromkeys(getattr(pq, attr))))
    if pq.clarities:
        pq.clarities = [c for c in CLARITY_ORDER if c in set(pq.clarities)]
    return pq


def _blob(df: pd.DataFrame) -> pd.Series:
    cols = [c for c in SEARCH_COLUMNS if c in df.columns]
    if not cols:
        return pd.Series([""] * len(df), index=df.index)
    out = df[cols[0]].fillna("").astype(str)
    for c in cols[1:]:
        out = out + " | " + df[c].fillna("").astype(str)
    return out.str.upper()


def _col(df: pd.DataFrame, name: str) -> pd.Series:
    return df[name].fillna("").astype(str).str.strip().str.upper() if name in df.columns \
        else pd.Series([""] * len(df), index=df.index)


def apply_query(df: pd.DataFrame, pq: ParsedQuery) -> pd.DataFrame:
    if df.empty or pq.is_empty:
        return df
    mask = pd.Series(True, index=df.index)
    blob = _blob(df)

    if pq.certs:
        certcol = _col(df, "Certificate Number")
        hit = pd.Series(False, index=df.index)
        for c in pq.certs:
            hit |= certcol.str.contains(c, regex=False)
        mask &= hit

    if pq.carat and "CARAT WEIGHT" in df.columns:
        lo, hi = pq.carat
        num = df["CARAT WEIGHT"].map(_parse_carat)
        mask &= (num > 0) & (num >= lo - 1e-9) & (num <= hi + 1e-9)

    if pq.price:
        lo, hi = pq.price
        stone = df["Price For stone"].map(_parse_money) if "Price For stone" in df.columns else 0.0
        per_ct = df["Price Per Carat"].map(_parse_money) if "Price Per Carat" in df.columns else 0.0
        carat = df["CARAT WEIGHT"].map(_parse_carat) if "CARAT WEIGHT" in df.columns else 0.0
        price = stone.where(stone > 0, per_ct * carat) if hasattr(stone, "where") else stone
        mask &= (price > 0) & (price >= lo) & (price <= hi)

    if pq.shapes:
        shape_col = _col(df, "SHAPE AND CUT")
        hit = pd.Series(False, index=df.index)
        for s in pq.shapes:
            hit |= shape_col.str.contains(SHAPE_DEFS[s][0], regex=True)
        mask &= hit

    if pq.colors:
        mask &= _col(df, "COLOR GRADE").isin(pq.colors)
    if pq.clarities:
        mask &= _col(df, "CLARITY GRADE").str.replace(" ", "", regex=False).isin(pq.clarities)
    if pq.processes:
        proc = _col(df, "Process")
        hit = pd.Series(False, index=df.index)
        for p in pq.processes:
            hit |= proc.str.contains(p, regex=False)
        mask &= hit
    if pq.labs:
        mask &= _col(df, "Lab").isin(pq.labs)
    if pq.three_ex:
        cut_ok = _col(df, "CUT").isin(["EXCELLENT", "IDEAL", ""])      # fancy shapes carry no cut grade
        mask &= (_col(df, "POLISH") == "EXCELLENT") & (_col(df, "SYMMETRY") == "EXCELLENT") & cut_ok
    if pq.unassigned is not None:
        free = _col(df, ORDER_COL) == ""
        mask &= free if pq.unassigned else ~free
    if pq.has_video is not None:
        has = (_col(df, "Video URL") != "") | (_col(df, "Video Backup Drive Link") != "")
        mask &= has if pq.has_video else ~has

    if pq.date_range:
        ds = _date_series(df, pq.date_field)
        lo, hi = pq.date_range
        mask &= (ds >= pd.Timestamp(lo)) & (ds <= pd.Timestamp(hi))

    for ph in pq.phrases:
        mask &= blob.str.contains(ph, regex=False)
    for t in pq.terms:
        mask &= blob.str.contains(t, regex=False)
    for n in pq.negatives:
        mask &= ~blob.str.contains(n, regex=False)
    return df[mask]


def smart_filter(df: pd.DataFrame, query: str) -> pd.DataFrame:
    """Filter inventory by a free-text query (see parse_query for what is understood)."""
    if df is None or df.empty or not query or not query.strip():
        return df
    return apply_query(df, parse_query(query))


def describe_query(pq: ParsedQuery) -> List[str]:
    """Human-readable chips so the user can see exactly how the query was read."""
    chips: List[str] = []
    if pq.certs:
        chips.append("Certificate: " + " / ".join(pq.certs))
    if pq.shapes:
        chips.append("Shape: " + " or ".join(s.title() for s in pq.shapes))
    if pq.carat:
        lo, hi = pq.carat
        lo_c = math.ceil(max(lo, 0) * 100 - 1e-6) / 100          # show the range the way jewellers read it
        if hi == float("inf"):
            chips.append(f"Carat: {lo_c:.2f}+")
        else:
            chips.append(f"Carat: {lo_c:.2f}–{math.floor(hi * 100 + 1e-6) / 100:.2f}")
    if pq.colors:
        chips.append("Colour: " + ", ".join(sorted(set(pq.colors))))
    if pq.clarities:
        chips.append("Clarity: " + ", ".join(pq.clarities))
    if pq.price:
        lo, hi = pq.price
        chips.append(f"Price: ${lo:,.0f}+" if hi == float("inf") else f"Price: ${lo:,.0f}–${hi:,.0f}")
    if pq.processes:
        chips.append("Process: " + " / ".join(pq.processes))
    if pq.labs:
        chips.append("Lab: " + " / ".join(pq.labs))
    if pq.three_ex:
        chips.append("3EX (polish & symmetry Excellent, cut Excellent/Ideal if graded)")
    if pq.has_video is not None:
        chips.append("Has video" if pq.has_video else "No video")
    if pq.unassigned is not None:
        chips.append("No order assigned" if pq.unassigned else "Order assigned")
    if pq.date_range:
        label = {v: k for k, v in DATE_FIELDS.items()}.get(pq.date_field, "Added")
        lo, hi = pq.date_range
        chips.append(f"{label}: {lo}" if lo == hi else f"{label}: {lo} → {hi}")
    if pq.phrases:
        chips.append("Phrase: " + ", ".join(f'"{p.lower()}"' for p in pq.phrases))
    if pq.terms:
        chips.append("Contains: " + ", ".join(t.lower() for t in pq.terms))
    if pq.negatives:
        chips.append("Excluding: " + ", ".join(n.lower() for n in pq.negatives))
    return chips


def suggest_terms(df: pd.DataFrame, pq: ParsedQuery) -> List[str]:
    """For free-text words that match nothing, propose the closest word actually present in the data."""
    if df is None or df.empty or not pq.terms:
        return []
    blob = _blob(df)
    vocab = sorted(set(re.findall(r"[A-Z][A-Z]{3,}", " ".join(blob.head(3000).tolist()))))
    out = []
    for t in pq.terms:
        if len(t) >= 4 and not blob.str.contains(t, regex=False).any():
            close = difflib.get_close_matches(t, vocab, n=1, cutoff=0.72)
            if close:
                out.append(f"'{t.lower()}' → '{close[0].lower()}'")
    return out


# -------------------------------------------------
# Item codes & standard prices from the master price list (Price_List_and_Code.xlsx)
#
#   IGI lab-grown : <5L quality code for the shape> + roll-up range code      e.g. LR5L002000
#   GIA mined     : <tier prefix> + roll-up range code (+ "3X")               e.g. DRK002000G / DRK002000G3X
#
# Tiers, size bands and prices are READ FROM THE SHEET (nothing hard-coded), so a
# new price list can simply replace the file. Only the "Standard" columns are used.
# Auto-filled values never overwrite something typed by hand (see _autofill_pricing).
# -------------------------------------------------
PRICE_LIST_FILENAME = "Price_List_and_Code.xlsx"
ITEM_MASTER_FILENAME = "GIA_Item_Master.tsv"   # ERP item list (tab/comma separated) with extra GIA tiers such as DRX
GIA_REQUIRE_NO_FLUORESCENCE = True      # the GIA sheet is headed "No fluorescence"
LCD_QUALITY_SUFFIX = "5L"               # certificate-stone tier of the LCD sheets
ENFORCE_LCD_GRADE_WINDOW = True         # IGI stones must sit inside the 5L grade window (see below)

# "One level better still uses the tier": a stone at, or better than, a tier's benchmark colour and
# clarity uses that tier's code and price, up to one clarity GROUP better (SI->VS, VS->VVS).
CLARITY_GROUPS_BETTER_ALLOWED = 1
COLOUR_STEPS_BETTER_ALLOWED: Optional[int] = None    # None = any colour better than the benchmark (D..benchmark)

_GIA_CLARITY_ORDER = ["FL", "IF", "VVS1", "VVS2", "VS1", "VS2", "SI1", "SI2", "SI3", "I1", "I2", "I3"]
_CUT_RANK = {"POOR": 0, "FAIR": 1, "GOOD": 2, "VERY GOOD": 3, "EXCELLENT": 4, "IDEAL": 4}
_CUT_NAME = {0: "Poor", 1: "Fair", 2: "Good", 3: "Very Good", 4: "Excellent"}
_GROUP_BEST = {0: "I1", 1: "SI1", 2: "VS1", 3: "VVS1", 4: "FL"}

_SHEET_SHAPE_KEYS = [                   # sheet heading text -> canonical shape key
    ("ELONGATED", "ELONGATED_CUSHION"), ("ROUND", "ROUND"), ("OVAL", "OVAL"), ("EMERALD", "EMERALD"),
    ("PEAR", "PEAR"), ("PRINCESS", "PRINCESS"), ("MARQUISE", "MARQUISE"), ("ASSCHER", "ASSCHER"),
    ("CUSHION", "CUSHION"), ("HEART", "HEART"), ("RADIANT", "RADIANT"), ("TRILLION", "TRILLION"),
    ("TRIANGLE", "TRIANGLE"), ("STEP", "STEP_CUT"), ("HALF MOON", "HALF_MOON"),
]
_STONE_SHAPE_ORDER = ["ROUND", "OVAL", "PEAR", "MARQUISE", "HEART", "RADIANT", "PRINCESS",
                      "CUSHION", "ASSCHER", "EMERALD", "TRIANGLE", "BAGUETTE"]


def _price_list_path() -> str:
    try:
        custom = st.secrets.get("pricing", {}).get("file")
    except Exception:
        custom = None
    return str(custom) if custom else os.path.join(os.path.dirname(os.path.abspath(__file__)), PRICE_LIST_FILENAME)


def _sheet_shape_key(name: Any) -> str:
    t = str(name or "").upper()
    for needle, key in _SHEET_SHAPE_KEYS:
        if needle in t:
            return key
    return re.sub(r"\W+", "_", t.strip()) or "UNKNOWN"


def _band_from_row(ws, r: int, price_col: int) -> Optional[Tuple[float, float, str, Optional[float]]]:
    rng = str(ws.cell(r, 1).value or "")
    m = re.search(r"(\d*\.?\d+)\s*-\s*(\d*\.?\d+)", rng)
    code = ws.cell(r, 2).value
    if not m or code in (None, ""):
        return None
    code = str(code).strip()
    if code.isdigit() and len(code) < 6:
        code = code.zfill(6)
    price = ws.cell(r, price_col).value
    price = float(price) if isinstance(price, (int, float)) and not isinstance(price, bool) else None
    return float(m.group(1)), float(m.group(2)), code, price


def _read_bands(ws, header_row: int, price_col: int):
    bands, r = [], header_row + 1
    while r <= ws.max_row and str(ws.cell(r, 1).value or "").strip():
        b = _band_from_row(ws, r, price_col)
        if b:
            bands.append(b)
        r += 1
    return bands


def _find_row(ws, col: int, test, limit: int = 20) -> Optional[int]:
    for r in range(1, min(ws.max_row, limit) + 1):
        v = ws.cell(r, col).value
        if v is not None and test(str(v).strip().upper()):
            return r
    return None


def _group_start(starts: List[Tuple[int, str]], col: int) -> Optional[str]:
    name = None
    for c, n in starts:
        if c <= col:
            name = n
    return name


def _cut_floor(text: Any) -> Optional[int]:
    """Lowest grade named in a sheet cell: 'Very Good' -> 3, 'Good to very good' -> 2, 'Excellent' -> 4."""
    found = re.findall(r"VERY GOOD|GOOD|EXCELLENT|IDEAL|FAIR|POOR", str(text or "").upper())
    return min(_CUT_RANK[f] for f in found) if found else None


def _parse_lcd_sheet(ws, out: Dict[str, Any]) -> None:
    shape_row = _find_row(ws, 3, lambda v: v == "SHAPE")
    code_row = _find_row(ws, 3, lambda v: v == "QUALITY CODE")
    head_row = _find_row(ws, 1, lambda v: "SIZE RANGE" in v)
    grade_row = _find_row(ws, 3, lambda v: v.startswith("GIA GRADE"))
    cut_row = _find_row(ws, 3, lambda v: v.startswith("CUT GRADE"))
    if not (shape_row and code_row and head_row):
        return
    starts = [(c, ws.cell(shape_row, c).value) for c in range(4, ws.max_column + 1) if ws.cell(shape_row, c).value]
    for c in range(4, ws.max_column + 1):
        code = str(ws.cell(code_row, c).value or "").strip()
        if not code.upper().endswith(LCD_QUALITY_SUFFIX):
            continue
        shape = _sheet_shape_key(_group_start(starts, c))
        tier = {"quality": code, "bands": _read_bands(ws, head_row, c)}          # code column = "Standard"
        gm = re.search(r"\b([D-Z])\s*-\s*(FL|IF|VVS[12]|VS[12]|SI[123]|I[123])\b",
                       str(ws.cell(grade_row, c).value or "").upper()) if grade_row else None
        if gm:                                                                   # e.g. "F-VS2 (Certified)"
            tier["max_color"], tier["min_clarity"] = gm.group(1), gm.group(2)
        if cut_row:
            tier["min_cut"] = _cut_floor(ws.cell(cut_row, c).value)
        out["lcd"][shape] = tier


def _parse_gia_sheet(ws, out: Dict[str, Any]) -> None:
    # heading such as "GIA certified, very good cut or better, No fluroscence" (sic) applies to this sheet's tiers
    no_fluor = bool(re.search(r"NO\s+FLU", f"{ws['A1'].value or ''} {ws['A2'].value or ''}".upper()))
    shape_row = _find_row(ws, 3, lambda v: v == "SHAPE")
    code_row = _find_row(ws, 3, lambda v: v == "QUALITY CODE")
    color_row = _find_row(ws, 3, lambda v: v.startswith("COLOR"))
    clar_row = _find_row(ws, 3, lambda v: v.startswith("CLARITY"))
    cut_row = _find_row(ws, 3, lambda v: v.startswith("CUT"))
    head_row = _find_row(ws, 1, lambda v: "SIZE RANGE" in v)
    if not all([shape_row, code_row, color_row, clar_row, head_row]):
        return
    starts = [(c, ws.cell(shape_row, c).value) for c in range(4, ws.max_column + 1) if ws.cell(shape_row, c).value]
    for c in range(4, ws.max_column + 1):
        m = re.match(r"([A-Z]+)\((.*)\)", str(ws.cell(code_row, c).value or "").strip().upper())
        if not m:
            continue
        prefix, paren = m.group(1), m.group(2)
        variant = "3X" if "3X" in paren else ""
        color = str(ws.cell(color_row, c).value or "").strip().upper()
        clarity = str(ws.cell(clar_row, c).value or "").strip().upper()
        if not color or clarity not in _GIA_CLARITY_ORDER:
            continue
        shape = _sheet_shape_key(_group_start(starts, c))
        tiers = out["gia"].setdefault(shape, {})
        tier = tiers.setdefault(prefix, {"prefix": prefix, "max_color": color, "min_clarity": clarity,
                                         "min_cut": 3, "variants": {}, "source": "price list",
                                         "no_fluorescence": no_fluor})
        if variant == "" and cut_row:                       # the "3X" column's cut cell is a marker, not a grade
            tier["min_cut"] = _cut_floor(ws.cell(cut_row, c).value) or tier["min_cut"]
        tier["variants"][variant] = _read_bands(ws, head_row, c)


def _item_master_path() -> str:
    try:
        custom = st.secrets.get("pricing", {}).get("item_master_file")
    except Exception:
        custom = None
    return str(custom) if custom else os.path.join(os.path.dirname(os.path.abspath(__file__)), ITEM_MASTER_FILENAME)


def _parse_item_master(path: str, out: Dict[str, Any]) -> int:
    """
    Read GIA tiers from the ERP item list (tab- or comma-separated). Each row is one item, e.g.
    DRX002000G: shape, benchmark colour/clarity, cut range, min/max weight, unit cost ($/ct).
    Tiers whose prefix already exists in the price-list sheet are skipped (the sheet wins).
    """
    import csv
    with open(path, newline="", encoding="utf-8-sig") as f:
        first = f.readline()
        f.seek(0)
        rows = list(csv.reader(f, delimiter="\t" if "\t" in first else ","))
    if not rows:
        return 0
    norm = lambda h: re.sub(r"[^a-z0-9]", "", str(h).lower())
    head = [norm(h) for h in rows[0]]
    need = ["itemno", "shapecutstyle", "colorgrade", "claritygrade", "cut", "minweight", "maxweight", "unitcost"]
    if any(n not in head for n in need):
        logger.warning("Item master %s is missing columns: %s", path, [n for n in need if n not in head])
        return 0
    ix = {n: head.index(n) for n in need}
    nat = head.index("naturalcreated") if "naturalcreated" in head else None
    count = 0
    for r in rows[1:]:
        if len(r) <= max(ix.values()):
            continue
        item = r[ix["itemno"]].strip().upper()
        if nat is not None and not r[nat].strip().upper().startswith("NAT"):
            continue                                        # only mined stones belong to the GIA tiers
        colour = r[ix["colorgrade"]].strip().upper()[:1]
        clarity = r[ix["claritygrade"]].strip().upper().replace(" ", "")
        try:
            lo, hi = float(r[ix["minweight"]]), float(r[ix["maxweight"]])
            price = float(str(r[ix["unitcost"]]).replace(",", "").replace("$", ""))
        except ValueError:
            continue
        if len(item) < 4 or not colour or clarity not in _GIA_CLARITY_ORDER:
            continue
        shape, prefix, rollup = _sheet_shape_key(r[ix["shapecutstyle"]]), item[:3], item[3:]
        tiers = out["gia"].setdefault(shape, {})
        tier = tiers.get(prefix)
        if tier is not None and tier.get("source") == "price list":
            continue
        if tier is None:
            tier = tiers[prefix] = {"prefix": prefix, "max_color": colour, "min_clarity": clarity,
                                    "min_cut": _cut_floor(r[ix["cut"]]) or 3, "variants": {"": []},
                                    "source": "item master", "no_fluorescence": False}
        tier["variants"][""].append((lo, hi, rollup, price))
        count += 1
    for tiers in out["gia"].values():
        for t in tiers.values():
            if t.get("source") == "item master":
                t["variants"][""].sort(key=lambda b: b[0])
    return count


@st.cache_resource(show_spinner=False)       # same object every call (no per-row copying); keyed on file mtimes
def _load_price_tables(path: str, mtime: float, master_path: str, master_mtime: float) -> Dict[str, Any]:
    import openpyxl
    wb = openpyxl.load_workbook(path, data_only=True)
    out: Dict[str, Any] = {"lcd": {}, "gia": {}, "effective": {}, "source": os.path.basename(path), "item_master": None}
    for ws in wb.worksheets:
        head = f"{ws['A1'].value or ''} {ws['A2'].value or ''}".upper()
        m = re.search(r"EFFECTIVE\s+([\d./-]+)", head)
        title = (ws.title or "").upper()
        if "GIA" in title:
            _parse_gia_sheet(ws, out)
            if m:
                out["effective"]["GIA"] = m.group(1)
        elif "LCD" in title:
            _parse_lcd_sheet(ws, out)
            if m:
                out["effective"].setdefault("LCD", m.group(1))
    if master_mtime:
        try:
            n = _parse_item_master(master_path, out)
            out["item_master"] = {"file": os.path.basename(master_path), "items": n}
        except Exception:
            logger.exception("Could not read item master %s", master_path)
    return out


def get_price_tables() -> Optional[Dict[str, Any]]:
    path, mpath = _price_list_path(), _item_master_path()
    try:
        mtime = os.path.getmtime(path)
    except FileNotFoundError:
        return None
    try:
        mmtime = os.path.getmtime(mpath) if os.path.exists(mpath) else 0.0
        return _load_price_tables(path, mtime, mpath, mmtime)
    except Exception:
        logger.exception("Could not read price list %s", path)
        return None


def stone_shape_key(shape_text: str) -> str:
    t = str(shape_text or "").upper()
    if not t:
        return ""
    if "DUTCH" in t:
        return "DUTCH_MARQUISE"
    if "CUSHION" in t:
        # Lab naming: "Square Cushion Modified Brilliant" = Cushion (LU5L);
        #             "Cushion Modified Brilliant" / rectangular / elongated = Elongated Cushion (LEU5L).
        if "SQUARE CUSHION" in t:
            return "CUSHION"
        if "CUSHION MODIFIED" in t or "ELONGATED" in t:
            return "ELONGATED_CUSHION"
        return "CUSHION_UNCLEAR"          # e.g. plain "Cushion Brilliant": don't guess between the two
    if "ELONGATED" in t:
        return "ELONGATED_CUSHION"
    for key in _STONE_SHAPE_ORDER:
        if re.search(SHAPE_DEFS[key][0], t):
            return key
    return ""


def _clarity_group(c: str) -> int:
    if c in ("FL", "IF"):
        return 4
    if c.startswith("VVS"):
        return 3
    if c.startswith("VS"):
        return 2
    if c.startswith("SI"):
        return 1
    return 0


def _effective_cut_rank(cut: str, pol: str, sym: str) -> Optional[int]:
    """Cut grade rank; shapes without a cut grade use the lower of polish and symmetry."""
    if cut in _CUT_RANK:
        return _CUT_RANK[cut]
    if cut == "" and pol in _CUT_RANK and sym in _CUT_RANK:
        return min(_CUT_RANK[pol], _CUT_RANK[sym])
    return None


def _in_window(colour: str, clarity: str, cut_rank: Optional[int], tier: Dict[str, Any]) -> bool:
    bench_c, bench_clar = tier.get("max_color"), tier.get("min_clarity")
    if not bench_c or not bench_clar:
        return True
    if colour > bench_c:
        return False
    if COLOUR_STEPS_BETTER_ALLOWED is not None and ord(bench_c) - ord(colour) > COLOUR_STEPS_BETTER_ALLOWED:
        return False
    if _GIA_CLARITY_ORDER.index(clarity) > _GIA_CLARITY_ORDER.index(bench_clar):
        return False
    if _clarity_group(clarity) > _clarity_group(bench_clar) + CLARITY_GROUPS_BETTER_ALLOWED:
        return False
    need = tier.get("min_cut")
    return need is None or (cut_rank is not None and cut_rank >= need)


def _describe_window(tier: Dict[str, Any]) -> str:
    bench_c, bench_clar = tier.get("max_color", "?"), tier.get("min_clarity", "?")
    top = _GROUP_BEST.get(min(_clarity_group(bench_clar) + CLARITY_GROUPS_BETTER_ALLOWED, 4), "?")
    low_c = "D" if COLOUR_STEPS_BETTER_ALLOWED is None else chr(max(ord("D"), ord(bench_c) - COLOUR_STEPS_BETTER_ALLOWED))
    cut = _CUT_NAME.get(tier.get("min_cut"), "any")
    return f"{tier.get('prefix') or tier.get('quality')}: colour {low_c}–{bench_c}, clarity {bench_clar} to {top}, cut {cut}+"


def _find_band(bands, carat: float):
    """Band containing the carat weight. Where a band's rounding allowance overlaps the next band
    (e.g. 1.00 vs 0.90–0.999) the band with the higher lower bound wins."""
    hits = [b for b in bands if b[0] - 1e-9 <= carat <= b[1] + 0.004]
    return max(hits, key=lambda b: b[0]) if hits else None


@dataclass
class PricingResult:
    code: str = ""
    price: Optional[float] = None
    reason: str = ""          # why no code/price could be produced
    tier: str = ""


def derive_pricing(row: Dict[str, Any], tables: Optional[Dict[str, Any]] = None) -> PricingResult:
    """Work out the item code and standard $/ct for one stone from the price list."""
    tables = tables if tables is not None else get_price_tables()
    if not tables:
        return PricingResult(reason="Price list file not found")
    g = lambda k: str(row.get(k) or "").strip()
    cert = g("Certificate Number")
    lab = infer_lab(cert, g("Lab"))
    carat = _parse_carat(g("CARAT WEIGHT"))
    shape = stone_shape_key(g("SHAPE AND CUT"))
    desc = g("DESCRIPTION").upper()
    lab_grown = ("LABORATORY" in desc or "LAB GROWN" in desc or "LAB-GROWN" in desc
                 or cert.upper().startswith("LG") or g("Process").upper() in ("CVD", "HPHT"))

    if carat <= 0:
        return PricingResult(reason="No carat weight")
    if not shape:
        return PricingResult(reason=f"Shape not recognised ({g('SHAPE AND CUT') or 'blank'})")
    if shape == "CUSHION_UNCLEAR":
        return PricingResult(reason=f"Cushion style unclear ({g('SHAPE AND CUT')}): needs 'Square Cushion' "
                                    "or 'Cushion Modified Brilliant' to choose LU5L vs LEU5L")

    colour, clarity = g("COLOR GRADE").upper(), g("CLARITY GRADE").upper().replace(" ", "")
    cut, pol, sym = g("CUT").upper(), g("POLISH").upper(), g("SYMMETRY").upper()
    cut_rank = _effective_cut_rank(cut, pol, sym)

    def grades_usable() -> str:
        if not re.fullmatch(r"[D-Z]", colour):
            return f"Colour '{colour or 'blank'}' is not a D–Z grade"
        if clarity not in _GIA_CLARITY_ORDER:
            return f"Clarity '{clarity or 'blank'}' not recognised"
        if cut_rank is None:
            return "Cut grade missing (no cut grade, or no polish/symmetry to use instead)"
        return ""

    # ---------------- IGI lab-grown  ->  LCD sheets, 5L tier ----------------
    if lab == "IGI":
        if not lab_grown:
            return PricingResult(reason="IGI natural stones are not in the price list")
        tier = tables["lcd"].get(shape)
        if not tier:
            return PricingResult(reason=f"No {LCD_QUALITY_SUFFIX} price for {shape.replace('_', ' ').title()}")
        if ENFORCE_LCD_GRADE_WINDOW and tier.get("max_color") and tier.get("min_clarity"):
            bad = grades_usable()
            if bad:
                return PricingResult(reason=bad)
            if not _in_window(colour, clarity, cut_rank, tier):
                return PricingResult(reason=f"{colour}-{clarity} / {_CUT_NAME[cut_rank]} cut is outside "
                                            f"{_describe_window(tier)}")
        band = _find_band(tier["bands"], carat)
        if not band:
            return PricingResult(reason=f"{carat:g} ct is outside the listed sizes")
        if band[3] is None:
            return PricingResult(reason=f"No {tier['quality']} price for {band[0]:g}–{band[1]:g} ct")
        return PricingResult(code=f"{tier['quality']}{band[2]}", price=band[3], tier=tier["quality"])

    # ---------------- GIA mined  ->  GIA Cert sheet + item master tiers ----------------
    if lab == "GIA":
        if lab_grown:
            return PricingResult(reason="GIA lab-grown stones are not in the mined price list")
        tiers = tables["gia"].get(shape)
        if not tiers:
            return PricingResult(reason=f"No GIA price list for {shape.replace('_', ' ').title()}")
        bad = grades_usable()
        if bad:
            return PricingResult(reason=bad)
        fluo = g("FLUORESCENCE").upper()
        has_fluo = GIA_REQUIRE_NO_FLUORESCENCE and fluo not in ("", "NONE")
        usable = lambda t: not (has_fluo and t.get("no_fluorescence"))     # DRK/DRY are priced for "no fluorescence"

        # strictest clarity floor first (DRK, DRY before DRX), then colour
        ordered = sorted(tiers.values(), key=lambda t: (_GIA_CLARITY_ORDER.index(t["min_clarity"]), t["max_color"]))
        tier = next((t for t in ordered if usable(t) and _in_window(colour, clarity, cut_rank, t)), None)
        if tier is None:
            blocked = [t["prefix"] for t in ordered if not usable(t) and _in_window(colour, clarity, cut_rank, t)]
            if blocked:
                return PricingResult(reason=f"Fluorescence {fluo.title()}: {', '.join(blocked)} are priced for no "
                                            "fluorescence and no other tier fits")
            return PricingResult(reason=f"{colour}-{clarity} / {_CUT_NAME[cut_rank]} cut is outside the listed tiers: "
                                        + "; ".join(_describe_window(t) for t in ordered))

        is_3x = pol == "EXCELLENT" and sym == "EXCELLENT" and cut in ("EXCELLENT", "IDEAL", "")
        variant = "3X" if is_3x and "3X" in tier["variants"] else ""
        bands = tier["variants"].get(variant) or tier["variants"].get("")
        band = _find_band(bands or [], carat)
        if not band:
            return PricingResult(reason=f"{carat:g} ct is outside the listed {tier['prefix']} sizes")
        if band[3] is None:
            return PricingResult(reason=f"No GIA price for {band[0]:g}–{band[1]:g} ct")
        return PricingResult(code=f"{tier['prefix']}{band[2]}{variant}", price=band[3], tier=tier["prefix"])

    return PricingResult(reason=f"Lab '{lab}' not covered by the price list")


def format_price(v: float) -> str:
    return f"{v:.2f}".rstrip("0").rstrip(".")


def _stone_price(ppc: Any, carat: float) -> str:
    """Price for the stone = price per carat x carat weight ('' when either is missing)."""
    p = float(ppc) if isinstance(ppc, (int, float)) else _parse_money(ppc)
    if p <= 0 or carat <= 0:
        return ""
    return format_price(round(p * carat, 2))


def _autofill_stone_price(row: Dict[str, str], old: Optional[Dict[str, str]]) -> bool:
    """
    Keep "Price For stone" = "Price Per Carat" x carat. Fills a blank cell, and re-calculates a cell that
    still holds what the previous $/ct x carat produced; a hand-typed stone price is never overwritten.
    """
    new_val = _stone_price(row.get("Price Per Carat", ""), _parse_carat(row.get("CARAT WEIGHT", "")))
    if not new_val:
        return False
    cur = row.get("Price For stone", "")
    prev_auto = _stone_price(old.get("Price Per Carat", ""), _parse_carat(old.get("CARAT WEIGHT", ""))) if old else ""
    if (not cur or (prev_auto and cur == prev_auto)) and cur != new_val:
        row["Price For stone"] = new_val
        return True
    return False


def _autofill_derived(row: Dict[str, str], old: Optional[Dict[str, str]]) -> bool:
    a = _autofill_pricing(row, old)           # item code + standard $/ct from the price list
    b = _autofill_stone_price(row, old)       # stone price from whatever $/ct the row now has
    return a or b


def _autofill_pricing(row: Dict[str, str], old: Optional[Dict[str, str]]) -> bool:
    """
    Fill "FGI Item Number" and "Price Per Carat" from the price list. A cell is
    (re)filled only if it is blank OR still holds what the price list produced for the
    previous version of the row (i.e. nobody typed over it). Hand-typed values are kept.
    """
    res = derive_pricing(row)
    if not res.code:
        return False
    prev = derive_pricing(old) if old is not None else PricingResult()
    changed = False
    for col, new_val, prev_val in (
        ("FGI Item Number", res.code, prev.code),
        ("Price Per Carat", format_price(res.price), format_price(prev.price) if prev.price is not None else ""),
    ):
        cur = row.get(col, "")
        if (not cur or (prev_val and cur == prev_val)) and cur != new_val:
            row[col] = new_val
            changed = True
    return changed


# ---------------- bulk apply (Pricing tab) ----------------
def build_pricing_plan(df: pd.DataFrame, overwrite: bool = False) -> pd.DataFrame:
    """One row per stone: what the price list says, what is stored, and what would happen."""
    tables = get_price_tables()
    rows = []
    for rec in df.to_dict("records"):
        res = derive_pricing(rec, tables)
        cur_code, cur_price, cur_stone = _s(rec.get("FGI Item Number")), _s(rec.get("Price Per Carat")), _s(rec.get("Price For stone"))
        ct = _parse_carat(rec.get("CARAT WEIGHT"))
        new_price = format_price(res.price) if res.price is not None else ""
        if res.code:
            code_ok = cur_code == res.code
            price_ok = bool(cur_price) and _parse_money(cur_price) == (res.price or 0)
            need_code = not cur_code or (overwrite and not code_ok)
            need_price = not cur_price or (overwrite and not price_ok)
            eff_ppc = res.price if need_price else _parse_money(cur_price)
        else:
            code_ok = price_ok = need_code = need_price = False
            eff_ppc = _parse_money(cur_price)
        new_stone = _stone_price(eff_ppc, ct)
        stone_ok = (not new_stone) or (bool(cur_stone) and _parse_money(cur_stone) == _parse_money(new_stone))
        need_stone = bool(new_stone) and (not cur_stone or (overwrite and not stone_ok))

        why = ""
        if need_code or need_price or need_stone:
            action = "Fill" if not overwrite else "Fill / update"
            if not res.code:
                why = f"stone price only; {res.reason}"
        elif res.code and code_ok and price_ok and stone_ok:
            action = "Up to date"
        elif res.code:
            action = "Kept (typed value differs)"
        else:
            action, why = "Review", res.reason
        rows.append({
            "Certificate Number": _s(rec.get("Certificate Number")), "Lab": _s(rec.get("Lab")),
            "SHAPE AND CUT": _s(rec.get("SHAPE AND CUT")), "CARAT WEIGHT": _s(rec.get("CARAT WEIGHT")),
            "Grade": "/".join(x for x in (_s(rec.get("COLOR GRADE")), _s(rec.get("CLARITY GRADE"))) if x),
            "Proposed code": res.code, "Proposed $/ct": new_price, "Proposed stone $": new_stone,
            "Current code": cur_code, "Current $/ct": cur_price, "Current stone $": cur_stone,
            "Action": action, "Why": why,
        })
    return pd.DataFrame(rows)


def plan_to_changes(plan: pd.DataFrame, overwrite: bool = False) -> Changes:
    changes: Changes = {}
    for r in plan.to_dict("records"):
        if r["Action"] not in ("Fill", "Fill / update"):
            continue
        for col, cur, new in (("FGI Item Number", r["Current code"], r["Proposed code"]),
                              ("Price Per Carat", r["Current $/ct"], r["Proposed $/ct"]),
                              ("Price For stone", r["Current stone $"], r["Proposed stone $"])):
            if new and cur != new and (not cur or overwrite):
                changes.setdefault(r["Certificate Number"], {})[col] = (cur, new)
    return changes


# -------------------------------------------------
# Customer orders -> stone allocation
#
#   1. read the order sheet (upload .xlsx/.csv, or a Google Sheet set in secrets [orders])
#   2. for each open order pick ONE unassigned stone: same shape, carat in [ordered, ordered + 0.09],
#      same lab, and (optionally) grades that meet or beat the order. An order that names a certificate
#      gets exactly that certificate.
#   3. assign: the order number goes on the stone with Order Status = Supplied, Stock Status = In Stock
#
# One order number can sit on only one stone, and a stone carries only one order
# (enforced both when proposing and, again, when writing - see update_editable_fields).
# Customer names / e-mails from the order sheet are shown on screen only; they are never stored.
# -------------------------------------------------
def _norm_header(h: Any) -> str:
    return re.sub(r"[^a-z0-9]", "", str(h or "").lower())


def _detect_order_columns(header: List[Any]) -> Dict[str, int]:
    norm = [_norm_header(h) for h in header]

    def first(pred) -> Optional[int]:
        for i, n in enumerate(norm):
            if n and pred(n):
                return i
        return None

    exact_order = first(lambda n: re.fullmatch(r"order(number|no|num|nr|id)?", n) is not None)
    found = {
        "order": exact_order if exact_order is not None
                 else first(lambda n: n.startswith("order") and not any(x in n for x in ("date", "status", "total"))),
        "date": first(lambda n: n == "date" or n.startswith("orderdate") or n == "created"),
        "retailer": first(lambda n: "retailer" in n or n in ("store", "customerstore")),
        "carat": first(lambda n: n in ("carat", "carats", "ct", "cts") or n.startswith("carat")),
        "shape": first(lambda n: n == "shape" or n.startswith("shape")),
        "grades": first(lambda n: "clarity" in n and ("color" in n or "colour" in n)),
        "measure": first(lambda n: n.startswith("measure")),
        "lab": first(lambda n: n == "lab" or (n.startswith("lab") and "grown" not in n)),
        "customer": first(lambda n: n.startswith("customername") or n == "customer"),
        "email": first(lambda n: "email" in n),
        "status": first(lambda n: n in ("supplied", "orderstatus", "fulfilled", "fulfillment", "status")),
    }
    return {k: v for k, v in found.items() if v is not None}


def parse_order_grades(text: Any) -> Tuple[str, str, Optional[int]]:
    """
    'F / VS2 / Excellent' -> ('F', 'VS2', 4);  'DEF VS Very Good' -> ('F', 'VS2', 3).
    Ranges and groups use the lowest acceptable grade ('D-F' / 'DEF' -> F, 'VS' -> VS2); a dash means no requirement.
    """
    t = re.sub(r"\s+", " ", str(text or "").upper().replace("—", " ").replace("–", " ")).strip()
    colour = ""
    for tok in re.findall(r"(?<![A-Z0-9])([D-Z]{2,4})(?![A-Z0-9])", t):          # trade group such as DEF / GH
        if all(ord(tok[i + 1]) - ord(tok[i]) == 1 for i in range(len(tok) - 1)):
            colour = tok[-1]
            break
    if not colour:
        letters = re.findall(r"(?<![A-Z0-9])[D-Z](?![A-Z0-9])", t)
        colour = max(letters) if letters else ""
    clar = re.findall(r"(?<![A-Z0-9])(FL|IF|VVS[12]?|VS[12]?|SI[123]?|I[123])(?![A-Z0-9])", t)
    clarity = max((_expand_clarity(c)[-1] for c in clar), key=_GIA_CLARITY_ORDER.index) if clar else ""
    cuts = re.findall(r"VERY GOOD|GOOD|EXCELLENT|IDEAL|FAIR|POOR", t)
    cut_rank = min(_CUT_RANK[c] for c in cuts) if cuts else None
    return colour, clarity, cut_rank


def parse_orders_table(values: List[List[Any]]) -> Tuple[Optional[pd.DataFrame], Dict[str, Any]]:
    """Find the header row (needs Order number + Carat + Shape) and turn the rows below into orders."""
    cols: Dict[str, int] = {}
    hr = -1
    for i in range(min(len(values), 15)):
        found = _detect_order_columns(values[i])
        if {"order", "carat", "shape"} <= set(found):
            cols, hr = found, i
            break
    if hr < 0:
        return None, {}
    header = values[hr]
    last_known = max(cols.values())

    def get(row, key):
        i = cols.get(key)
        return str(row[i]).strip() if i is not None and i < len(row) and row[i] is not None else ""

    cert_re = r"LG\d{8,12}|\d{8,13}"
    recs, seen, dups = [], set(), 0
    for row in values[hr + 1:]:
        order = get(row, "order")
        if not order:
            continue
        if order.upper() in seen:
            dups += 1
            continue
        seen.add(order.upper())
        lab_text, grades_text = get(row, "lab"), get(row, "grades")
        retailer = re.sub(r"\s*\n\s*", " ", get(row, "retailer")).strip(" —-")
        customer = get(row, "customer")
        # a certificate the order already names: "GIA 1553609857" in the Lab column, or typed in an unlabelled column
        m = re.search(rf"(?<![A-Z0-9])({cert_re})(?![A-Z0-9])", lab_text.upper())
        named = m.group(1) if m else ""
        if not named:
            for j in range(last_known + 1, len(row)):
                if j < len(header) and str(header[j] or "").strip():
                    continue                                             # a labelled column (phone, notes...) is not a certificate
                v = str(row[j]).strip().upper() if row[j] is not None else ""
                if re.fullmatch(cert_re, v):
                    named = v
                    break
        colour, clarity, cut_rank = parse_order_grades(grades_text)
        lab_m = re.search(r"\b(IGI|GIA)\b", lab_text.upper())
        no_stone = ("CUSTOMER SUPPLIED" in re.sub(r"\s+", " ", grades_text.upper())
                    or re.search(r"NO CERT|\bBOM\b", lab_text.upper()) is not None)
        dt = pd.to_datetime(get(row, "date"), errors="coerce")
        recs.append({
            "Order": order,
            "Date": dt.date() if pd.notna(dt) else None,
            "Retailer": retailer,
            "Customer": customer,
            "Carat": _parse_carat(get(row, "carat")),
            "Shape": re.sub(r"[_\s]+", " ", get(row, "shape")).upper().strip(),
            "Colour": colour, "Clarity": clarity, "CutRank": cut_rank,
            "Lab": "" if no_stone else (lab_m.group(1) if lab_m else ""),
            "NamedCert": named,
            "NoStone": no_stone,
            "IsTest": re.search(r"\bTEST\b", f"{retailer} {customer}".upper()) is not None,
            "Measurements": re.sub(r"\s+", " ", get(row, "measure")),
            "SheetStatus": get(row, "status"),
        })
    info = {"header_row": hr + 1, "columns": {k: str(header[i]) for k, i in cols.items()}, "duplicates": dups}
    return pd.DataFrame(recs), info


def read_order_upload(uploaded) -> Tuple[Optional[pd.DataFrame], Dict[str, Any], str]:
    name, data = (uploaded.name or "").lower(), uploaded.getvalue()
    try:
        if name.endswith((".xlsx", ".xlsm")):
            sheets = pd.read_excel(io.BytesIO(data), sheet_name=None, header=None, dtype=str)
        else:
            sheets = {"csv": pd.read_csv(io.BytesIO(data), header=None, dtype=str, keep_default_na=False,
                                         encoding_errors="replace")}
    except Exception as e:
        return None, {}, f"Could not read the file: {str(e)[:200]}"
    for sheet_name, raw in sheets.items():
        df, info = parse_orders_table(raw.fillna("").astype(str).values.tolist())
        if df is not None and not df.empty:
            info["sheet"] = sheet_name
            info["ignored_sheets"] = [n for n in sheets if n != sheet_name]
            return df, info, ""
    return None, {}, "No header row with Order number, Carat and Shape columns was found."


def _orders_gsheet_config() -> Optional[Dict[str, Any]]:
    try:
        cfg = dict(st.secrets.get("orders", {}))
    except Exception:
        return None
    return cfg if cfg.get("spreadsheet_id") else None


@st.cache_data(ttl=60, show_spinner=False)
def _orders_gsheet_values(spreadsheet_id: str, worksheet_name: str) -> List[List[str]]:
    sh = _get_gspread_client().open_by_key(spreadsheet_id)
    ws = sh.worksheet(worksheet_name) if worksheet_name else sh.sheet1
    return _sheets_api_call(lambda: ws.get_all_values())


def read_orders_gsheet() -> Tuple[Optional[pd.DataFrame], Dict[str, Any], str]:
    cfg = _orders_gsheet_config()
    if not cfg:
        return None, {}, "No [orders] spreadsheet_id in secrets."
    try:
        df, info = parse_orders_table(_orders_gsheet_values(cfg["spreadsheet_id"], cfg.get("worksheet_name", "")))
    except Exception as e:
        logger.exception("Order sheet read failed")
        return None, {}, f"Could not read the order Google Sheet: {str(e)[:200]}"
    if df is None or df.empty:
        return None, {}, "No header row with Order number, Carat and Shape columns was found."
    return df, info, ""


def order_shape_keys(text: str) -> set:
    k = stone_shape_key(text)
    if k == "CUSHION_UNCLEAR":
        return {"CUSHION", "ELONGATED_CUSHION"}      # an order for a plain "Cushion" accepts either style
    return {k} if k else set()


def available_stones(inv: pd.DataFrame) -> pd.DataFrame:
    """Stones that can still be given to an order: no order yet, not sold/shipped, and not earmarked for a customer."""
    if inv is None or inv.empty:
        return inv
    cust = _col(inv, "For stock or Customer")
    status = _col(inv, "Current Location/Status") + " " + _col(inv, "Order Status")
    earmarked = ~((cust == "") | cust.str.contains("STOCK", regex=False))
    gone = status.str.contains("|".join(UNAVAILABLE_WORDS), regex=True)
    return inv[(_col(inv, ORDER_COL) == "") & ~earmarked & ~gone]


def _prep_stone(rec: Dict[str, Any]) -> Dict[str, Any]:
    shape = stone_shape_key(rec.get("SHAPE AND CUT", ""))
    colour = _s(rec.get("COLOR GRADE")).upper()
    clarity = _s(rec.get("CLARITY GRADE")).upper().replace(" ", "")
    grade = "/".join(x for x in (_s(rec.get("COLOR GRADE")), _s(rec.get("CLARITY GRADE"))) if x)
    return {
        "cert": _s(rec.get("Certificate Number")),
        "ct": _parse_carat(rec.get("CARAT WEIGHT")),
        "keys": {"CUSHION", "ELONGATED_CUSHION"} if shape == "CUSHION_UNCLEAR" else ({shape} if shape else set()),
        "lab": infer_lab(_s(rec.get("Certificate Number")), _s(rec.get("Lab"))),
        "colour": colour if re.fullmatch(r"[D-Z]", colour) else "",
        "clarity": clarity if clarity in _GIA_CLARITY_ORDER else "",
        "cut_rank": _effective_cut_rank(_s(rec.get("CUT")).upper(), _s(rec.get("POLISH")).upper(), _s(rec.get("SYMMETRY")).upper()),
        "added": _s(rec.get("date_added")),
        "text": f"{_s(rec.get('CARAT WEIGHT'))} · {_s(rec.get('SHAPE AND CUT'))} · {grade}"
                + (f" · {_s(rec.get('CUT'))}" if _s(rec.get("CUT")) else ""),
    }


def _meets(stone: Dict[str, Any], colour: str, clarity: str, cut_rank: Optional[int]) -> bool:
    if colour and not (stone["colour"] and stone["colour"] <= colour):
        return False
    if clarity and not (stone["clarity"] and _GIA_CLARITY_ORDER.index(stone["clarity"]) <= _GIA_CLARITY_ORDER.index(clarity)):
        return False
    if cut_rank is not None and not (stone["cut_rank"] is not None and stone["cut_rank"] >= cut_rank):
        return False
    return True


def _surplus(stone: Dict[str, Any], colour: str, clarity: str, cut_rank: Optional[int]) -> int:
    """How many notches better than ordered (0 = exactly as ordered) - used to prefer the closest stone."""
    n = 0
    if colour and stone["colour"]:
        n += ord(colour) - ord(stone["colour"])
    if clarity and stone["clarity"]:
        n += _GIA_CLARITY_ORDER.index(clarity) - _GIA_CLARITY_ORDER.index(stone["clarity"])
    if cut_rank is not None and stone["cut_rank"] is not None:
        n += stone["cut_rank"] - cut_rank
    return max(n, 0)


def _ordered_text(o: Dict[str, Any]) -> str:
    g = "/".join(x for x in (o["Colour"], o["Clarity"], _CUT_NAME.get(o["CutRank"], "")) if x)
    carat = f"{o['Carat']:.2f} ct" if o["Carat"] > 0 else ""
    return " · ".join(x for x in (carat, o["Shape"].title(), g, o["Lab"]) if x)


def propose_assignments(
    orders: pd.DataFrame, inventory: pd.DataFrame, *, require_grades: bool = True,
    carat_below: float = 0.0, carat_above: float = ORDER_CARAT_ABOVE, require_lab: bool = True,
    skip_tests: bool = True,
) -> pd.DataFrame:
    """
    One row per order. Status is one of:
      Proposed          a stone was found (the Stone column)
      No match          nothing suitable (see Reason)
      Already supplied  the order number is already on a stone
      Skipped           test order, or a customer-supplied / no-cert centre stone (nothing to allocate)
    An order that names a certificate ("GIA 1553609857") is matched to exactly that certificate; other orders
    take the closest unassigned stone. Orders are served oldest first; a stone goes to at most one order.
    """
    inv = inventory if inventory is not None else pd.DataFrame(columns=INVENTORY_COLUMNS)
    held: Dict[str, str] = {}
    inv_by_cert: Dict[str, Dict[str, Any]] = {}
    if not inv.empty:
        for r in inv.to_dict("records"):
            inv_by_cert[_s(r["Certificate Number"]).upper()] = r
            if _s(r.get(ORDER_COL)):
                held.setdefault(_s(r[ORDER_COL]).upper(), _s(r["Certificate Number"]))
    pool = [_prep_stone(r) for r in available_stones(inv).to_dict("records")] if not inv.empty else []
    free_certs = {s["cert"].upper() for s in pool}
    taken: set = set()
    reserved = {
        str(o.get("NamedCert") or "").upper() for o in orders.to_dict("records")
        if o.get("NamedCert") and not o.get("NoStone") and not (skip_tests and o.get("IsTest"))
    }
    pool = [s for s in pool if s["cert"].upper() not in reserved]       # kept for the order that names them

    od = orders.copy()
    od["_k"] = od["Date"].map(lambda d: d.toordinal() if d else 10 ** 9)
    od = od.sort_values("_k", kind="stable")
    out = []
    for o in od.to_dict("records"):
        cr = o.get("CutRank")            # pandas turns "no cut requirement" into NaN; treat that as None
        o["CutRank"] = None if cr is None or (isinstance(cr, float) and math.isnan(cr)) else int(cr)
        row = {"Assign": False, "Order": o["Order"], "Date": o["Date"].isoformat() if o["Date"] else "",
               "Retailer": o["Retailer"], "Customer": o["Customer"], "Ordered": _ordered_text(o),
               "Status": "", "Stone": "", "Stone details": "", "Reason": ""}
        sheet_done = re.search(r"SUPPLIED|SHIPPED|FULFILLED|DONE|COMPLETE", str(o["SheetStatus"]).upper())
        named = str(o.get("NamedCert") or "").upper()
        if o["Order"].upper() in held:
            row.update(Status="Already supplied", Stone=held[o["Order"].upper()])
        elif sheet_done:
            row.update(Status="Already supplied", Reason=f"marked '{o['SheetStatus']}' in the order sheet")
        elif skip_tests and o.get("IsTest"):
            row.update(Status="Skipped", Reason="Test order")
        elif o.get("NoStone"):
            row.update(Status="Skipped", Reason="Customer-supplied / no cert (centre stone not from inventory)")
        elif named:
            rec = inv_by_cert.get(named)
            keys = order_shape_keys(o["Shape"])
            if rec is None:
                row.update(Status="No match", Reason=f"Certificate {named} is not in inventory")
            else:
                st_ = _prep_stone(rec)
                if _s(rec.get(ORDER_COL)):
                    why = f"Certificate {named} is already assigned to order {_s(rec[ORDER_COL])}"
                elif named not in free_certs:
                    why = f"Certificate {named} is not available (marked for a customer, or sold/shipped)"
                elif st_["cert"] in taken:
                    why = f"Certificate {named} was already proposed to an earlier order"
                elif keys and not (st_["keys"] & keys):
                    why = f"Certificate {named} is a {_s(rec.get('SHAPE AND CUT'))}, the order says {o['Shape'].title()}"
                elif o["Carat"] > 0 and not (o["Carat"] - 0.05 <= st_["ct"] <= o["Carat"] + carat_above + 1e-6):
                    why = f"Certificate {named} is {st_['ct']:.2f} ct, the order says {o['Carat']:.2f} ct"
                else:
                    why = ""
                if why:
                    row.update(Status="No match", Reason=why)
                else:
                    taken.add(st_["cert"])
                    row.update({"Assign": True, "Status": "Proposed", "Stone": st_["cert"],
                                "Stone details": st_["text"], "Reason": "certificate named in the order"})
        elif o["Carat"] <= 0:
            row.update(Status="No match", Reason="No carat weight in the order")
        else:
            keys = order_shape_keys(o["Shape"])
            lo, hi = o["Carat"] - carat_below - 1e-6, o["Carat"] + carat_above + 1e-6
            s1 = [s for s in pool if s["keys"] & keys] if keys else []
            s2 = [s for s in s1 if lo <= s["ct"] <= hi]
            s3 = [s for s in s2 if not (require_lab and o["Lab"]) or s["lab"] == o["Lab"]]
            s4 = [s for s in s3 if not require_grades or _meets(s, o["Colour"], o["Clarity"], o["CutRank"])]
            free = [s for s in s4 if s["cert"] not in taken]
            if free:
                best = min(free, key=lambda s: (s["ct"] - o["Carat"], _surplus(s, o["Colour"], o["Clarity"], o["CutRank"]), s["added"]))
                taken.add(best["cert"])
                row.update({"Assign": True, "Status": "Proposed", "Stone": best["cert"], "Stone details": best["text"]})
            else:
                if not keys:
                    why = f"Shape '{o['Shape'].title()}' not recognised"
                elif not s1:
                    why = f"No unassigned {o['Shape'].title()} stones"
                elif not s2:
                    why = f"No unassigned {o['Shape'].title()} between {max(lo, 0):.2f} and {hi:.2f} ct"
                elif not s3:
                    why = f"No {o['Lab']} stones of that shape and size"
                elif not s4:
                    why = f"{len(s3)} stone(s) of that shape/size, none meets the ordered grades"
                else:
                    why = "Matching stones were already proposed to earlier orders"
                row.update(Status="No match", Reason=why)
        out.append(row)
    return pd.DataFrame(out)


def assign_orders(pairs: List[Tuple[str, str]]) -> Dict[str, Any]:
    """
    Give each stone its order: Assigned Order #, Order Status (Supplied), Stock Status (In Stock), Order Assigned On.
    Re-checks against fresh data, so an order or a stone that was taken meanwhile is skipped, never doubled up.
    Returns {"assigned": n, "skipped": [(order, cert, why)], "conflicts": [...]}.
    """
    clear_inventory_cache()
    inv = load_all_inventory()
    by_cert = {_s(r["Certificate Number"]): r for r in inv.to_dict("records")} if not inv.empty else {}
    used = {_s(r[ORDER_COL]).upper(): _s(r["Certificate Number"]) for r in by_cert.values() if _s(r[ORDER_COL])}
    today = date.today().isoformat()
    changes: Changes = {}
    skipped: List[Tuple[str, str, str]] = []
    for order, cert in pairs:
        order, cert = _s(order), _s(cert)
        row = by_cert.get(cert)
        if row is None:
            skipped.append((order, cert, "stone not found"))
        elif _s(row[ORDER_COL]):
            skipped.append((order, cert, f"stone already has order {_s(row[ORDER_COL])}"))
        elif order.upper() in used:
            skipped.append((order, cert, f"order already assigned to {used[order.upper()]}"))
        elif cert in changes:
            skipped.append((order, cert, "stone already given to another order in this batch"))
        else:
            changes[cert] = {
                ORDER_COL: ("", order),
                "Order Status": (_s(row["Order Status"]), ORDER_STATUS_ASSIGNED),
                "Stock Status": (_s(row["Stock Status"]), STOCK_STATUS_ASSIGNED),
                "Order Assigned On": (_s(row["Order Assigned On"]), today),
            }
            used[order.upper()] = cert
    res = update_editable_fields(changes) if changes else {"updated": 0, "conflicts": []}
    refused = {c for c, col in res["conflicts"] if str(col).startswith(ORDER_COL)}
    return {"assigned": len(changes) - len(refused), "skipped": skipped, "conflicts": res["conflicts"]}


# -------------------------------------------------
# Batch lookup (runs in worker threads – no Streamlit calls in here)
# -------------------------------------------------
def fetch_item(item_type: str, value: str) -> Dict[str, Any]:
    if item_type == "token":
        return fetch_gia_from_token(value)
    if is_igi(value):
        return fetch_igi_report(value)
    if is_gia(value):
        return fetch_gia_info(value)
    data = empty_inventory_row(value, "Unknown")
    data["Status"] = "Unknown Format"
    data["Notes"] = "Could not determine if IGI or GIA"
    return data


# Link columns are shown as clickable hyperlinks (short label instead of the long URL)
LINK_LABELS = {
    "CERTIFICATE LINK": ("Report", "Open report"),
    "Video URL": ("Video", "Watch video"),
    "Image URL": ("Image", "View image"),
    "Video Backup Drive Link": ("Video copy", "Open video copy"),
    "Certificate PDF Backup Drive Link": ("PDF copy", "Open PDF copy"),
}
_IMAGE_EXTS = (".jpg", ".jpeg", ".png", ".webp", ".gif", ".bmp", ".avif")


def link_columns_config(columns) -> Dict[str, Any]:
    """st.column_config entries that turn the URL columns present in a table into hyperlinks."""
    cols = set(columns)
    return {
        col: st.column_config.LinkColumn(label, display_text=text, width="small")
        for col, (label, text) in LINK_LABELS.items() if col in cols
    }


def _is_image_url(url: str) -> bool:
    return urlparse(str(url).strip()).path.lower().endswith(_IMAGE_EXTS)


def _clean_url(v: Any) -> str:
    s = _s(v)
    return s if s.lower().startswith(("http://", "https://")) else ""


def _clear_cert_input() -> None:
    st.session_state["cert_input"] = ""
    st.session_state.pop("batch_results", None)
    st.session_state["batch_preview_cert"] = None


# -------------------------------------------------
# Inventory view helpers (column presets, number formatting, top bar)
# -------------------------------------------------
INVENTORY_VIEWS: Dict[str, Optional[List[str]]] = {
    "Essential": [
        "Certificate Number", "Lab", "SHAPE AND CUT", "CARAT WEIGHT", "COLOR GRADE", "CLARITY GRADE",
        "CUT", "POLISH", "SYMMETRY", "FLUORESCENCE", "FGI Item Number", "Price Per Carat", "Price For stone",
        "Assigned Order #", "CERTIFICATE LINK", "Video URL", "Video Backup Drive Link", "Image URL",
    ],
    "Grading": [
        "Certificate Number", "Lab", "DESCRIPTION", "SHAPE AND CUT", "CARAT WEIGHT", "COLOR GRADE", "CLARITY GRADE",
        "MEASUREMENTS", "CUT", "POLISH", "SYMMETRY", "FLUORESCENCE", "Process",
    ],
    "Pricing": [
        "Certificate Number", "SHAPE AND CUT", "CARAT WEIGHT", "COLOR GRADE", "CLARITY GRADE",
        "FGI Item Number", "Price Per Carat", "Price For stone", "Comment",
    ],
    "Orders & stock": [
        "Certificate Number", "SHAPE AND CUT", "CARAT WEIGHT", "COLOR GRADE", "CLARITY GRADE",
        "Assigned Order #", "Order Status", "Stock Status", "Order Assigned On", "For stock or Customer",
        "Current Location/Status", "Production Order #, if for stock", "Date Shipped from India",
    ],
    "Links & media": [
        "Certificate Number", "SHAPE AND CUT", "CARAT WEIGHT", "CERTIFICATE LINK",
        "Certificate PDF Backup Drive Link", "Video URL", "Video Backup Drive Link", "Image URL",
    ],
    "All columns": None,
}

# column -> (header shown, width)
DISPLAY_LABELS: Dict[str, Tuple[str, str]] = {
    "Certificate Number": ("Certificate", "medium"), "Lab": ("Lab", "small"), "DESCRIPTION": ("Description", "medium"),
    "SHAPE AND CUT": ("Shape", "medium"), "CARAT WEIGHT": ("Carat", "small"), "COLOR GRADE": ("Colour", "small"),
    "CLARITY GRADE": ("Clarity", "small"), "MEASUREMENTS": ("Measurements", "medium"), "CUT": ("Cut", "small"),
    "POLISH": ("Polish", "small"), "SYMMETRY": ("Symmetry", "small"), "FLUORESCENCE": ("Fluor.", "small"),
    "Process": ("Process", "small"), "FGI Item Number": ("Item code", "medium"), "Price Per Carat": ("$/ct", "small"),
    "Price For stone": ("Stone $", "small"), "Assigned Order #": ("Order #", "medium"),
    "Order Status": ("Order status", "small"), "Stock Status": ("Stock", "small"), "Order Assigned On": ("Assigned on", "small"),
    "For stock or Customer": ("Stock / customer", "medium"), "Current Location/Status": ("Location", "medium"),
    "Production Order #, if for stock": ("Production order", "medium"), "Date Shipped from India": ("Shipped", "small"),
    "Comment": ("Comment", "large"), "Status": ("Lookup status", "small"),
    "Notes": ("Notes", "medium"), "date_added": ("Added", "small"), "last_updated": ("Updated", "small"),
}


def _text_column(label: str, width: str = "medium", pinned: bool = False):
    try:
        return st.column_config.TextColumn(label, width=width, pinned=pinned)
    except TypeError:                         # older Streamlit has no pinned columns
        return st.column_config.TextColumn(label, width=width)


def build_inventory_display(view: pd.DataFrame, columns: List[str]) -> Tuple[pd.DataFrame, Dict[str, Any]]:
    """
    The table the user sees: chosen columns, short headers, links as hyperlinks, and carat / prices as real numbers
    (so they sort numerically - as text, "10.00 ct" would sort before "2.00 ct"). Display only; stored data is unchanged.
    """
    cols = [c for c in columns if c in view.columns]
    d = view[cols].copy()
    for c in LINK_LABELS:
        if c in d.columns:
            d[c] = d[c].map(_clean_url)                           # blank anything that is not an http(s) link
    if "CARAT WEIGHT" in d.columns:
        d["CARAT WEIGHT"] = d["CARAT WEIGHT"].map(lambda v: _parse_carat(v) or None).astype("float64")
    for c in ("Price Per Carat", "Price For stone"):
        if c in d.columns:
            d[c] = d[c].map(lambda v: _parse_money(v) or None).astype("float64")
    cfg: Dict[str, Any] = {}
    for c in cols:
        if c in LINK_LABELS:
            continue
        label, width = DISPLAY_LABELS.get(c, (c, "medium"))
        if c == "CARAT WEIGHT":
            cfg[c] = st.column_config.NumberColumn(label, format="%.2f", width=width)
        elif c in ("Price Per Carat", "Price For stone"):
            cfg[c] = st.column_config.NumberColumn(label, format="$%.2f", width=width)
        else:
            cfg[c] = _text_column(label, width, pinned=(c == "Certificate Number"))
    cfg.update(link_columns_config(cols))
    return d, cfg


def render_topbar(df: pd.DataFrame) -> None:
    """Title and headline numbers in one slim bar (all values are our own integers / fixed words)."""
    n = 0 if df is None else len(df)
    free = len(available_stones(df)) if n else 0
    kpis = [("Stones", f"{n:,}"), ("Added today", f"{count_added_today(df):,}"),
            ("Available", f"{free:,}"), ("Storage", "Sheets" if use_gsheets() else "Local")]
    chips = "".join(f'<div class="fgi-kpi"><b>{v}</b><span>{k}</span></div>' for k, v in kpis)
    st.markdown(
        '<div class="fgi-topbar"><div><div class="fgi-title">Certified Stone Inventory</div>'
        '<div class="fgi-sub">FGI · Certificates · Pricing · Orders</div></div>'
        f'<div class="fgi-kpis">{chips}</div></div>',
        unsafe_allow_html=True,
    )


# -------------------------------------------------
# Media library sync: attach backed-up videos / photos / certificates by certificate number
# Source: <library>/stone-list.csv   (secrets: [media] library_url = "...", auto_sync = true/false)
# -------------------------------------------------
MEDIA_LIBRARY_URL = "https://super-bar-1b4c.caratkings.workers.dev"
MEDIA_SYNC_SECONDS = 300          # automatic check at most every 5 minutes while the app is in use
MAX_CSV_BYTES = 10 * 1024 * 1024


def _media_config() -> Tuple[str, bool]:
    try:
        cfg = dict(st.secrets.get("media", {}))
    except Exception:
        cfg = {}
    return str(cfg.get("library_url") or MEDIA_LIBRARY_URL).rstrip("/"), bool(cfg.get("auto_sync", True))


def _cert_key(value: Any) -> str:
    return re.sub(r"[^A-Z0-9]", "", str(value or "").upper())


def parse_media_csv(text: str) -> List[Dict[str, str]]:
    import csv
    reader = csv.DictReader(io.StringIO(text.lstrip("\ufeff")))
    if not reader.fieldnames or "Certificate no." not in reader.fieldnames:
        raise ValueError("The library list has no 'Certificate no.' column")
    return [{k: (v or "").strip() for k, v in row.items() if k} for row in reader]


def fetch_media_library(base: str) -> List[Dict[str, str]]:
    host = urlparse(base).hostname or ""
    r = safe_get(f"{base}/stone-list.csv", allowed_host_suffixes=(host,), stream=True, timeout=20)
    if r.status_code != 200:
        code = r.status_code
        r.close()
        raise ValueError(f"Library returned HTTP {code}")
    return parse_media_csv(read_capped(r, MAX_CSV_BYTES).decode("utf-8", errors="replace"))


def plan_media_links(rows: List[Dict[str, str]], inventory: pd.DataFrame, base: str) -> Tuple[Changes, List[str]]:
    """
    Work out which cells to fill. A cell is written when blank, or when it already holds a link to this library
    (so a newer backup replaces an older one). Links put there by anyone else are left alone.
    Returns (changes, certificate numbers in the library that are not in inventory).
    """
    by_key: Dict[str, Dict[str, str]] = {}
    absolute = lambda v: urljoin(base + "/", v) if v else ""
    for row in sorted(rows, key=lambda r: r.get("Saved on", "")):          # newest backup wins
        key = _cert_key(row.get("Certificate no."))
        if not key:
            continue
        found = by_key.setdefault(key, {})
        photos = [p for p in re.split(r"[\s;|]+", row.get("Photo links", "")) if p]
        backup = absolute(row.get("Backup link (online)", ""))
        if row.get("Type", "").lower() == "photos":
            found["Image URL"] = backup if len(photos) != 1 and backup else absolute(photos[0] if photos else "")
        else:
            found["Video Backup Drive Link"] = backup
            found["Video URL"] = row.get("Original link", "")
            if photos:
                found["Image URL"] = absolute(photos[0])
        if row.get("Certificate"):
            found["Certificate PDF Backup Drive Link"] = absolute(row["Certificate"])

    changes: Changes = {}
    matched = set()
    records = inventory.to_dict("records") if inventory is not None and not inventory.empty else []
    for rec in records:
        cert = _s(rec.get("Certificate Number"))
        found = by_key.get(_cert_key(cert))
        if found is None:
            continue
        matched.add(_cert_key(cert))
        for col, new in found.items():
            cur = _s(rec.get(col))
            if _clean_url(new) and cur != new and (not cur or cur.startswith(base + "/")):
                changes.setdefault(cert, {})[col] = (cur, new)
    return changes, sorted(k for k in by_key if k not in matched)


def sync_media_library() -> Dict[str, Any]:
    """Read the library list and attach links. Never raises: problems come back in "error"."""
    base, _auto = _media_config()
    out: Dict[str, Any] = {"stones": 0, "links": 0, "unmatched": [], "error": "", "at": _now()}
    try:
        rows = fetch_media_library(base)
        changes, out["unmatched"] = plan_media_links(rows, load_all_inventory(), base)
        if changes:
            res = update_editable_fields(changes)
            out["stones"], out["links"] = len(changes), res["updated"]
    except Exception as e:
        logger.warning("Media library sync failed: %s", e)
        out["error"] = str(e)[:200]
    return out


@st.cache_data(ttl=MEDIA_SYNC_SECONDS, show_spinner=False)
def _auto_media_sync(base: str) -> Dict[str, Any]:
    return sync_media_library()


# -------------------------------------------------
# Streamlit UI
# -------------------------------------------------
_media_base, _media_auto = _media_config()
if _media_auto:
    _auto_media_sync(_media_base)          # cached: really runs at most every few minutes
_stats_df = load_all_inventory()
render_topbar(_stats_df)

# Inventory is the first tab, so it is what opens by default
tab_all, tab_add, tab_orders, tab_edit, tab_price, tab_video = st.tabs([
    "Inventory",
    "Add certificates",
    "Orders",
    "Edit records",
    "Pricing codes",
    "Media links",
])

# =========================================================
# TAB 1 – Add new certificates
# =========================================================
with tab_add:
    st.markdown("##### Fetch by certificate number")
    report_text = st.text_area(
        "Certificate numbers",
        height=140,
        placeholder="Enter one certificate number per line (IGI or GIA)",
        key="cert_input",
    )
    col1, col2 = st.columns([1, 1])
    with col1:
        fetch_btn = st.button("Fetch & save", type="primary", **_STRETCH)
    with col2:
        st.button("Clear", on_click=_clear_cert_input, **_STRETCH)

    st.divider()
    st.markdown("##### Upload certificate PDF")
    st.caption("Use when live fetch is blocked (e.g. some IGI/GIA reports). Upload the PDF from your browser download.")
    uploaded_files = st.file_uploader(
        "Certificate PDF files", type=["pdf"], accept_multiple_files=True, key="cert_pdf_uploader",
    )
    upload_btn = st.button("Parse & save PDFs", type="primary", key="parse_pdfs_btn", **_STRETCH)

    if upload_btn and uploaded_files:
        results_upload = []
        progress = st.progress(0)
        for i, uf in enumerate(uploaded_files):
            results_upload.append(parse_certificate_pdf_bytes(uf.read(), filename=uf.name))
            progress.progress((i + 1) / len(uploaded_files))
        progress.empty()
        try:
            report_upsert(upsert_rows(results_upload))
        except RuntimeError as e:
            st.error(str(e))
        st.session_state["upload_results"] = pd.DataFrame(results_upload)
    elif upload_btn and not uploaded_files:
        st.warning("Please choose one or more PDF files first.")

    _up = st.session_state.get("upload_results")
    if _up is not None and not _up.empty:
        show_cols = [c for c in [
            "Certificate Number", "Lab", "SHAPE AND CUT", "CARAT WEIGHT", "COLOR GRADE",
            "CLARITY GRADE", "MEASUREMENTS", "Process", "Status", "Notes",
        ] if c in _up.columns]
        st.dataframe(_up[show_cols], hide_index=True, **_STRETCH)

    if fetch_btn and report_text.strip():
        raw_lines = [line.strip() for line in report_text.strip().splitlines() if line.strip()]
        seen, items = set(), []
        for line in raw_lines:
            if is_gia_token_url(line):
                if line not in seen:
                    seen.add(line)
                    items.append(("token", line))
            else:
                cleaned = clean_report_number(line)
                if cleaned and cleaned not in seen:
                    seen.add(cleaned)
                    items.append(("number", cleaned))

        progress = st.progress(0)
        status_text = st.empty()
        results: List[Optional[Dict[str, Any]]] = [None] * len(items)
        with ThreadPoolExecutor(max_workers=4) as pool:
            futures = {pool.submit(fetch_item, t, v): i for i, (t, v) in enumerate(items)}
            for n_done, fut in enumerate(as_completed(futures), start=1):
                i = futures[fut]
                try:
                    results[i] = fut.result()
                except Exception as e:           # never let one lookup kill the batch
                    logger.exception("Lookup failed")
                    row = empty_inventory_row(items[i][1], "Unknown")
                    row.update(Status="Error", Notes=str(e)[:150])
                    results[i] = row
                status_text.text(f"Retrieved {n_done}/{len(items)}")
                progress.progress(n_done / len(items))
        progress.empty()
        status_text.empty()

        # Save everything that has a usable certificate number (including "Not Found",
        # so grades can be filled later). Merge rules protect existing data.
        to_save = [r for r in results if r.get("Status") not in ("Unknown Format", "Error")]
        try:
            report_upsert(upsert_rows(to_save))
        except RuntimeError as e:
            st.error(str(e))

        df_new = pd.DataFrame(results)
        df_new["Saved"] = [
            r.get("Status") not in ("Unknown Format", "Error") and _valid_cert(r.get("Certificate Number"))
            for r in results
        ]
        st.session_state["batch_results"] = df_new[[c for c in INVENTORY_COLUMNS + ["Saved"] if c in df_new.columns]]
        st.session_state["batch_preview_cert"] = None

    _batch = st.session_state.get("batch_results")
    if _batch is not None and not _batch.empty:
        m1, m2, m3, m4 = st.columns(4)
        m1.metric("Processed", len(_batch))
        m2.metric("IGI", int((_batch["Lab"] == "IGI").sum()))
        m3.metric("GIA", int((_batch["Lab"] == "GIA").sum()))
        m4.metric("Added today", count_added_today())
        ev_new = st.dataframe(
            _batch, hide_index=True, on_select="rerun", selection_mode="single-row",
            key="batch_table_select", column_config=link_columns_config(_batch.columns) or None, **_STRETCH,
        )
        maybe_open_preview("batch_preview_cert", ev_new.selection.rows if ev_new else [], _batch)

        export = _batch.drop(columns=["Lab", "Status", "Notes", "date_added", "last_updated", "Saved"], errors="ignore")
        st.download_button(
            "Export Excel",
            data=df_to_xlsx_bytes(export, "Batch"),
            file_name=f"Batch_{date.today().isoformat()}.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        )

# =========================================================
# TAB 1 (default) – Inventory
# =========================================================
with tab_all:
    df_all = load_all_inventory()

    # ---- one toolbar row: search · columns view · lab · date ----
    t1, t2, t3, t4, t5 = st.columns([4, 1.5, 1.0, 1.5, 1.4], gap="small")
    with t1:
        search_q = st.text_input(
            "Search", value="",
            placeholder="Try: round 1.5ct F VS1  ·  oval 2-3ct D-F VS+ cvd  ·  emerald -hpht  ·  unassigned  ·  LG6123, LG6987",
            key="inventory_search", help=SEARCH_HELP,
        )
    with t2:
        _preset = st.selectbox("Columns", list(INVENTORY_VIEWS), key="inv_view",
                               help="Which columns to show. Fine-tune them, or the table height, in the sidebar (top-left arrow).")
    with t3:
        filter_lab = st.selectbox("Lab", ["All", "IGI", "GIA", "Unknown"], key="lab_filter")
    with t4:
        date_preset = st.selectbox("Date", DATE_PRESETS, key="date_preset")
    with t5:
        date_field_label = st.selectbox(
            "Date field", list(DATE_FIELDS), key="date_field",
            help="Which date the range applies to: when the record was added, last updated, or shipped from India.",
        )

    if date_preset == "Custom range":
        picked = st.date_input(
            "Custom range", value=(date.today() - timedelta(days=7), date.today()), key="date_custom",
        )
        if isinstance(picked, (tuple, list)):
            picked = tuple(picked)
            _drange = (picked[0], picked[-1]) if picked else None     # 1 date picked so far -> that single day
        else:
            _drange = (picked, picked)
    else:
        _drange = date_preset_range(date_preset)

    # ---- display settings live in the sidebar so the main window is all table ----
    _preset_cols = INVENTORY_VIEWS[_preset] or list(INVENTORY_COLUMNS)
    with st.sidebar:
        st.markdown("**Inventory display**")
        _max_h = st.slider("Max table height (px)", 360, 1400, 780, 20, key="inv_max_h",
                           help="The table is as tall as its rows, up to this limit. Use the table's full-screen icon for the biggest view.")
        _custom_cols = st.multiselect("Columns", options=list(INVENTORY_COLUMNS),
                                      default=[c for c in _preset_cols if c in INVENTORY_COLUMNS], key=f"inv_cols_{_preset}")
        st.caption("Storage: Google Sheets" if use_gsheets() else "Storage: local database (not shared with others)")
    _shown_cols = [c for c in INVENTORY_COLUMNS if c in _custom_cols] or _preset_cols
    if "Certificate Number" not in _shown_cols:
        _shown_cols = ["Certificate Number"] + _shown_cols

    # ---- filters ----
    _pq = parse_query(search_q) if search_q.strip() else None
    view = df_all.copy()
    if filter_lab != "All" and not view.empty:
        view = view[view["Lab"] == filter_lab]
    if _drange and not view.empty:
        view = filter_by_date(view, DATE_FIELDS[date_field_label], _drange[0], _drange[1])
    if search_q.strip() and not view.empty:
        view = smart_filter(view, search_q)

    # ---- one status line: how many, and how the search was understood ----
    _bits = [f"**{len(view):,}** of {len(df_all):,} stones"]
    if _drange:
        _lo, _hi = min(_drange), max(_drange)
        _bits.append(f"{date_field_label}: {_lo}" if _lo == _hi else f"{date_field_label}: {_lo} → {_hi}")
    if _pq is not None and not _pq.is_empty:
        _bits.append("Understood as: " + " · ".join(describe_query(_pq)))
    if _pq is not None and _pq.ignored:
        _bits.append("Ignored: " + ", ".join(_pq.ignored))
    st.caption("  ·  ".join(_bits))

    render_inventory_subtotals(view, title="Summary")
    if view.empty:
        st.info("No matching records.")
        if _pq is not None:
            _tips = suggest_terms(df_all, _pq)
            if _tips:
                st.caption("Did you mean: " + "; ".join(_tips) + "?")
    else:
        display_df, col_config = build_inventory_display(view, _shown_cols)
        _h = int(min(max(35 * (len(display_df) + 1) + 3, 180), _max_h))      # fits few rows snugly, grows to the limit
        event = st.dataframe(
            display_df, hide_index=True, height=_h,
            on_select="rerun", selection_mode="single-row",
            key="inventory_table_select", column_config=col_config or None, **_STRETCH,
        )
        maybe_open_preview("inv_preview_cert", event.selection.rows if event else [], view)

        # ---- actions under the table ----
        n_view, max_zip = len(view), 80
        zip_key = "|".join(view["Certificate Number"].astype(str).head(max_zip))
        x1, x2, x3, x4 = st.columns([1.3, 1.5, 1.3, 4], gap="small")
        with x1:
            export = view.drop(columns=[c for c in ["Lab", "Status", "Notes"] if c in view.columns], errors="ignore")
            st.download_button(
                "Export Excel", data=df_to_xlsx_bytes(export, "Inventory"),
                file_name="Filtered_Inventory.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", **_STRETCH,
            )
        with x2:
            if st.button("Prepare certificate ZIP", key="prep_cert_zip", disabled=n_view == 0,
                         help=f"Downloads the lab PDFs for the stones shown (up to {max_zip} per run) into one ZIP.", **_STRETCH):
                with st.spinner(f"Downloading up to {min(n_view, max_zip)} certificate PDF(s)…"):
                    zip_bytes, zip_logs = build_certificates_zip(view, max_files=max_zip)
                st.session_state.update(
                    cert_zip_bytes=zip_bytes, cert_zip_logs=zip_logs, cert_zip_key=zip_key,
                    cert_zip_name=f"Certificates_{date.today().isoformat()}.zip",
                )
        zip_ready = st.session_state.get("cert_zip_key") == zip_key
        logs = st.session_state.get("cert_zip_logs") or []
        with x3:
            if zip_ready and st.session_state.get("cert_zip_bytes"):
                st.download_button(
                    "Download ZIP", data=st.session_state["cert_zip_bytes"],
                    file_name=st.session_state.get("cert_zip_name") or "Certificates.zip",
                    mime="application/zip", key="dl_cert_zip", **_STRETCH,
                )
        with x4:
            if zip_ready and st.session_state.get("cert_zip_bytes"):
                st.caption(f"ZIP ready: {sum(1 for x in logs if x.get('Status') == 'OK')}/{len(logs)} PDF(s) included")
            elif zip_ready and logs:
                st.warning("No PDFs could be downloaded for this filter (lab block or missing files).")
            elif st.session_state.get("cert_zip_key"):
                st.caption("The filter changed since the ZIP was prepared — prepare it again.")
        if zip_ready and logs:
            with st.expander("ZIP download log"):
                st.dataframe(pd.DataFrame(logs), hide_index=True, **_STRETCH)

# =========================================================
# TAB 3 – Edit editable fields
# =========================================================
with tab_edit:
    _flash = st.session_state.pop("edit_flash", None)
    if _flash:
        getattr(st, _flash[0])(_flash[1])

    df_all = load_all_inventory()
    if df_all.empty:
        st.info("No inventory records available.")
    else:
        edit_cols = [
            "Certificate Number", "SHAPE AND CUT", "CARAT WEIGHT", "COLOR GRADE", "CLARITY GRADE",
        ] + EDITABLE_COLUMNS
        edit_cols = [c for c in edit_cols if c in df_all.columns]
        df_edit = df_all[edit_cols].reset_index(drop=True)

        edit_q = st.text_input(
            "Filter rows", value="", key="edit_filter",
            placeholder="Filter before editing (save pending edits first — changing the filter resets them)",
        )
        df_view = smart_filter(df_edit, edit_q).reset_index(drop=True) if edit_q.strip() else df_edit

        b1, b2, b3 = st.columns([1, 3, 1])
        with b1:
            save_clicked = st.button("Save", type="primary", **_STRETCH)
        with b2:
            pick_e = st.selectbox(
                "Preview", df_view["Certificate Number"].astype(str).tolist(),
                key="edit_preview_pick", label_visibility="collapsed",
            )
        with b3:
            preview_clicked = st.button("Preview", key="edit_preview_btn", **_STRETCH)

        editor_key = f"inventory_editor_{st.session_state.get('edit_gen', 0)}_{abs(hash(edit_q))}"
        edited = st.data_editor(
            df_view, hide_index=True, num_rows="fixed", height=560, key=editor_key,
            column_config={
                "Certificate Number": st.column_config.TextColumn(disabled=True, width="small"),
                "SHAPE AND CUT": st.column_config.TextColumn(disabled=True, width="medium"),
                "CARAT WEIGHT": st.column_config.TextColumn(disabled=True, width="small"),
                "COLOR GRADE": st.column_config.TextColumn(disabled=True, width="small"),
                "CLARITY GRADE": st.column_config.TextColumn(disabled=True, width="small"),
                **link_columns_config(df_view.columns),
            },
            **_STRETCH,
        )

        changes = add_derived_changes(compute_edit_changes(df_view, edited), df_view)
        n_cells = sum(len(v) for v in changes.values())
        if n_cells:
            st.caption(
                f"{n_cells} unsaved cell change(s) in {len(changes)} row(s) — includes automatic updates: "
                "stone price from $/ct × carat, and order status when an order number is set."
            )

        if save_clicked:
            if not changes:
                st.info("No changes to save.")
            else:
                try:
                    res = update_editable_fields(changes)
                except Exception as e:
                    logger.exception("Edit save failed")
                    st.error(f"Save failed: {str(e)[:300]}")
                else:
                    conflicts = res["conflicts"]
                    if conflicts:
                        sample = ", ".join(f"{c} · {col}" for c, col in conflicts[:5])
                        st.session_state["edit_flash"] = (
                            "warning",
                            f"Saved {res['updated']} cell(s). Skipped {len(conflicts)} cell(s) that someone "
                            f"else changed since you loaded the table ({sample}"
                            f"{'…' if len(conflicts) > 5 else ''}). Review and save again if needed.",
                        )
                    else:
                        st.session_state["edit_flash"] = ("success", f"Saved {res['updated']} cell(s).")
                    st.session_state["edit_gen"] = st.session_state.get("edit_gen", 0) + 1
                    st.rerun()

        if preview_clicked:
            open_certificate_preview(pick_e, "")

# =========================================================
# TAB 4 – Video links & Drive backup
# =========================================================
with tab_video:
    st.markdown("##### Media library")
    st.caption(
        f"Backed-up videos, photos and certificate copies on {_media_config()[0]} are attached to stones by "
        "certificate number. This runs automatically while the app is in use; use the button to run it now."
    )
    if st.button("Sync from library now", key="media_sync_now"):
        with st.spinner("Reading the library…"):
            _sync = sync_media_library()
        if _sync["error"]:
            st.error(f"Could not sync: {_sync['error']}")
        else:
            st.success(f"Attached {_sync['links']} link(s) to {_sync['stones']} stone(s).")
            if _sync["unmatched"]:
                with st.expander(f"{len(_sync['unmatched'])} certificate(s) in the library are not in inventory"):
                    st.code("\n".join(_sync["unmatched"]))
    st.divider()
    st.markdown("##### Add links by hand")
    video_text = st.text_area(
        "Certificate number and media URL", value="", height=180,
        placeholder="One pair per line: certificate number, then a video or image URL (tab or space separated)",
        key="video_bulk_input",
    )
    try_backup = st.checkbox("Upload direct video files to linked storage", value=False)

    if st.button("Save media links", type="primary", key="save_videos_btn"):
        pairs = []
        for line in video_text.strip().splitlines():
            parts = re.split(r"\s+", line.strip(), maxsplit=1)
            if len(parts) == 2:
                pairs.append((parts[0], parts[1]))

        if not pairs:
            st.error("No valid certificate / URL pairs found.")
        else:
            with st.spinner("Saving…"):
                try:
                    results, upsert_res = save_video_urls(pairs, try_drive_backup=try_backup)
                except RuntimeError as e:
                    results, upsert_res = [], {"warning": str(e)}
            report_upsert(upsert_res)
            if results:
                _mres = pd.DataFrame(results)
                st.dataframe(_mres, hide_index=True, column_config=link_columns_config(_mres.columns) or None, **_STRETCH)

# =========================================================
# TAB 5 – Item codes & standard prices from the price list
# =========================================================
with tab_price:
    _pflash = st.session_state.pop("pricing_flash", None)
    if _pflash:
        getattr(st, _pflash[0])(_pflash[1])

    _tables = get_price_tables()
    if not _tables:
        st.warning(
            f"Price list not found. Put '{PRICE_LIST_FILENAME}' next to the app, or set "
            "[pricing] file = \"path\" in secrets."
        )
    else:
        _eff = _tables.get("effective", {})
        _im = _tables.get("item_master")
        st.caption(
            f"{_tables['source']} · LCD effective {_eff.get('LCD', '?')} · GIA effective {_eff.get('GIA', '?')} "
            f"· IGI lab-grown uses the {LCD_QUALITY_SUFFIX} tier · Standard prices"
            + (f" · {_im['file']}: {_im['items']} GIA items" if _im else f" · {ITEM_MASTER_FILENAME} not found")
        )
        st.caption(
            "New and re-fetched stones are filled automatically on save. Use this tab to fill stones "
            "that were saved earlier, or to see which stones the price list cannot cover."
        )
        _dfp = load_all_inventory()
        if _dfp.empty:
            st.info("No inventory records yet.")
        else:
            _over = st.checkbox(
                "Also update existing codes / prices that differ from the price list", value=False, key="pricing_overwrite",
                help="Off: only blank cells are filled and anything typed by hand is kept. "
                     "On: use after a new price list to re-price everything.",
            )
            _plan = build_pricing_plan(_dfp, overwrite=_over)
            _n = _plan["Action"].value_counts()
            _fill = int(_n.get("Fill", 0) + _n.get("Fill / update", 0))
            m1, m2, m3, m4 = st.columns(4)
            m1.metric("To fill", _fill)
            m2.metric("Up to date", int(_n.get("Up to date", 0)))
            m3.metric("Kept (typed)", int(_n.get("Kept (typed value differs)", 0)))
            m4.metric("Needs review", int(_n.get("Review", 0)))

            _show = st.selectbox("Show", ["To fill", "Needs review", "Up to date", "All"], key="pricing_show")
            _mask = {
                "To fill": _plan["Action"].isin(["Fill", "Fill / update"]),
                "Needs review": _plan["Action"] == "Review",
                "Up to date": _plan["Action"] == "Up to date",
                "All": pd.Series(True, index=_plan.index),
            }[_show]
            _view_p = _plan[_mask]
            if _view_p.empty:
                st.info("Nothing to show here.")
            else:
                st.dataframe(_view_p, hide_index=True, height=420, **_STRETCH)

            a1, a2 = st.columns(2)
            with a1:
                if st.button(f"Apply to {_fill} stone(s)", type="primary", disabled=_fill == 0, key="pricing_apply", **_STRETCH):
                    try:
                        _res = update_editable_fields(plan_to_changes(_plan, overwrite=_over))
                    except Exception as e:
                        logger.exception("Pricing apply failed")
                        st.error(f"Could not apply: {str(e)[:300]}")
                    else:
                        _msg = f"Updated {_res['updated']} cell(s)."
                        if _res["conflicts"]:
                            st.session_state["pricing_flash"] = (
                                "warning", f"{_msg} Skipped {len(_res['conflicts'])} cell(s) changed by someone else meanwhile.")
                        else:
                            st.session_state["pricing_flash"] = ("success", _msg)
                        st.rerun()
            with a2:
                _review = _plan[_plan["Action"] == "Review"]
                if not _review.empty:
                    st.download_button(
                        "Download review list", data=df_to_xlsx_bytes(_review, "Needs review"),
                        file_name=f"Pricing_review_{date.today().isoformat()}.xlsx",
                        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", **_STRETCH,
                    )

# =========================================================
# TAB 6 – Customer orders -> stones
# =========================================================
with tab_orders:
    _oflash = st.session_state.pop("orders_flash", None)
    if _oflash:
        getattr(st, _oflash[0])(_oflash[1])

    st.caption(
        "Match open customer orders to stones that are not used yet: same shape, carat from the ordered size up to "
        f"+{ORDER_CARAT_ABOVE:.2f} ct, same lab. Assigning puts the order number on the stone and marks it "
        f"{ORDER_STATUS_ASSIGNED} / {STOCK_STATUS_ASSIGNED}. An order number can only ever sit on one stone."
    )
    _gs_cfg = _orders_gsheet_config()
    _src = "Upload order sheet"
    if _gs_cfg:
        _src = st.radio("Order source", ["Upload order sheet", "Shared Google Sheet"], horizontal=True, key="orders_src")
    _orders, _oinfo, _oerr = None, {}, ""
    if _src == "Upload order sheet":
        _up = st.file_uploader("Order sheet (.xlsx or .csv)", type=["xlsx", "xlsm", "csv"], key="orders_upload")
        if _up:
            _orders, _oinfo, _oerr = read_order_upload(_up)
    else:
        _orders, _oinfo, _oerr = read_orders_gsheet()
    if _oerr:
        st.error(_oerr)

    if _orders is not None:
        with st.expander("Columns detected in the order sheet"):
            st.dataframe(pd.DataFrame([{"Field": k, "Sheet column": v} for k, v in _oinfo["columns"].items()]),
                         hide_index=True, **_STRETCH)
        o1, o2, o3, o4, o5 = st.columns(5)
        with o1:
            _req_grades = st.checkbox("Grades must meet the order", value=True, key="orders_grades",
                                      help="Stone colour/clarity/cut must be the same as or better than ordered (e.g. F / VS2 / Excellent).")
        with o2:
            _above = st.number_input("Carat above ordered", min_value=0.0, max_value=1.0, value=ORDER_CARAT_ABOVE,
                                     step=0.01, key="orders_above", help="1.50 ct ordered + 0.09 accepts 1.50–1.59 ct")
        with o3:
            _below = st.number_input("Carat below ordered", min_value=0.0, max_value=1.0, value=0.0,
                                     step=0.01, key="orders_below")
        with o4:
            _req_lab = st.checkbox("Same lab as ordered", value=True, key="orders_lab")
        with o5:
            _skip_tests = st.checkbox("Skip test orders", value=True, key="orders_skip_tests",
                                      help="Orders whose retailer or customer name contains 'TEST' (e.g. 'Kay — Test Store').")

        _plan_o = propose_assignments(_orders, load_all_inventory(), require_grades=_req_grades,
                                      carat_below=_below, carat_above=_above, require_lab=_req_lab,
                                      skip_tests=_skip_tests)
        _cnt = _plan_o["Status"].value_counts()
        m1, m2, m3, m4, m5 = st.columns(5)
        m1.metric("Orders", len(_plan_o))
        m2.metric("Proposed", int(_cnt.get("Proposed", 0)))
        m3.metric("No match", int(_cnt.get("No match", 0)))
        m4.metric("Already supplied", int(_cnt.get("Already supplied", 0)))
        m5.metric("Skipped", int(_cnt.get("Skipped", 0)))
        _notes = []
        if _oinfo.get("sheet"):
            _notes.append(f"Read sheet '{_oinfo['sheet']}'")
        if _oinfo.get("ignored_sheets"):
            _notes.append("not used: " + ", ".join(map(str, _oinfo["ignored_sheets"])))
        if _oinfo.get("duplicates"):
            _notes.append(f"{_oinfo['duplicates']} duplicate order row(s) ignored")
        if _notes:
            st.caption(" · ".join(_notes))

        _oshow = st.selectbox("Show", ["Open orders", "Proposed", "No match", "Skipped", "Already supplied", "All"], key="orders_show")
        _omask = {
            "Open orders": _plan_o["Status"].isin(["Proposed", "No match"]),
            "Proposed": _plan_o["Status"] == "Proposed",
            "No match": _plan_o["Status"] == "No match",
            "Skipped": _plan_o["Status"] == "Skipped",
            "Already supplied": _plan_o["Status"] == "Already supplied",
            "All": pd.Series(True, index=_plan_o.index),
        }[_oshow]
        _oview = _plan_o[_omask].reset_index(drop=True)
        _okey = f"orders_editor_{st.session_state.get('orders_gen', 0)}_{abs(hash((_oshow, _req_grades, _above, _below, _req_lab, len(_plan_o))))}"
        _oedit = st.data_editor(
            _oview, hide_index=True, height=420, key=_okey,
            disabled=[c for c in _oview.columns if c != "Assign"],
            column_config={"Assign": st.column_config.CheckboxColumn("Assign", default=False)},
            **_STRETCH,
        )
        _pairs = [(r["Order"], r["Stone"]) for r in _oedit.to_dict("records") if r["Assign"] and r["Status"] == "Proposed"]

        a1, a2 = st.columns(2)
        with a1:
            if st.button(f"Assign {len(_pairs)} stone(s) to orders", type="primary", disabled=not _pairs,
                         key="orders_assign", **_STRETCH):
                try:
                    _ares = assign_orders(_pairs)
                except Exception as e:
                    logger.exception("Order assignment failed")
                    st.error(f"Could not assign: {str(e)[:300]}")
                else:
                    _msg = f"Assigned {_ares['assigned']} stone(s) as {ORDER_STATUS_ASSIGNED} / {STOCK_STATUS_ASSIGNED}."
                    _bad = _ares["skipped"] + [(c, "", str(col)) for c, col in _ares["conflicts"]]
                    if _bad:
                        _msg += f" Not assigned ({len(_bad)}): " + "; ".join(
                            f"{o} {('→ ' + c) if c else ''} ({w})" for o, c, w in _bad[:4]) + ("…" if len(_bad) > 4 else "")
                    st.session_state["orders_flash"] = ("warning" if _bad else "success", _msg)
                    st.session_state["orders_gen"] = st.session_state.get("orders_gen", 0) + 1
                    st.rerun()
        with a2:
            _exp = _plan_o.drop(columns=["Assign"]).rename(columns={"Stone": "Assigned certificate"})
            st.download_button(
                "Download order list with assigned certificates", data=df_to_xlsx_bytes(_exp, "Orders"),
                file_name=f"Orders_assigned_{date.today().isoformat()}.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", **_STRETCH,
            )

    _inv_o = load_all_inventory()
    _held = _inv_o[_col(_inv_o, ORDER_COL) != ""] if not _inv_o.empty else _inv_o
    with st.expander(f"Stones already assigned to orders ({len(_held)})"):
        if _held.empty:
            st.caption("None yet.")
        else:
            st.dataframe(
                _held[[c for c in [ORDER_COL, "Certificate Number", "SHAPE AND CUT", "CARAT WEIGHT", "COLOR GRADE",
                                   "CLARITY GRADE", "Order Status", "Stock Status", "Order Assigned On",
                                   "FGI Item Number", "Price Per Carat", "Price For stone"] if c in _held.columns]],
                hide_index=True, **_STRETCH,
            )
            st.caption("To release an order from a stone, clear its Assigned Order # in Edit records and save.")
