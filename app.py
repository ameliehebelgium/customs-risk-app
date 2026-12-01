import streamlit as st
import pandas as pd
from datetime import date, datetime
from pathlib import Path
import hashlib
import json
import io
import re

# ─── reportlab imports for PDF export ────────────────────────────────────────
from reportlab.lib.pagesizes import A4, landscape
from reportlab.lib import colors
from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
from reportlab.lib.units import cm
from reportlab.platypus import (
    SimpleDocTemplate, Paragraph, Spacer, Table, TableStyle, PageBreak
)

# ─── Google Sheets ────────────────────────────────────────────────────────────
import gspread
from google.oauth2.service_account import Credentials

SHEET_ID   = "1X6EGJDD3gmzAtR_VJF076Wlg-FuspiLsVyekGQ6fJG4"
SHEET_NAME = "Feuille 1"   # expected tab name — used as a hint only, not load-bearing
SHEET_GID  = None          # optional: stable numeric tab id (see .../edit#gid=NNNN in the
                           # sheet's browser URL). If set, this is tried first and survives
                           # the tab being renamed or reordered. Safe to leave as None.


class WorksheetLocateError(RuntimeError):
    """Raised when the reference-table worksheet can't be found by gid, name, or header."""


def _find_worksheet_by_header(spreadsheet):
    """Self-healing fallback: scan every tab in the spreadsheet and return the one
    whose header row matches our expected columns. This is what makes the app
    survive a tab being renamed — instead of silently reading an empty/wrong tab,
    it finds the real data wherever it currently lives."""
    candidates = [
        ws for ws in spreadsheet.worksheets()
        if ws.row_values(1)[:1] == REF_COLUMNS[:1]
    ]
    if not candidates:
        return None
    if len(candidates) == 1:
        return candidates[0]
    # More than one tab has a matching header (shouldn't normally happen) —
    # prefer the one that actually holds the most rows.
    return max(candidates, key=lambda w: w.row_count)


@st.cache_resource(ttl=30)
def _get_gclient():
    scopes = [
        "https://www.googleapis.com/auth/spreadsheets",
        "https://www.googleapis.com/auth/drive",
    ]
    if "gcp_service_account" in st.secrets:
        creds = Credentials.from_service_account_info(
            st.secrets["gcp_service_account"], scopes=scopes
        )
    else:
        creds = Credentials.from_service_account_file("credentials.json", scopes=scopes)
    return gspread.authorize(creds)


@st.cache_resource(ttl=30)
def _get_gsheet():
    gc = _get_gclient()
    spreadsheet = gc.open_by_key(SHEET_ID)

    # 1) Preferred: stable numeric gid — immune to renames/reordering.
    if SHEET_GID is not None:
        try:
            return spreadsheet.get_worksheet_by_id(SHEET_GID)
        except Exception:
            pass

    # 2) By configured tab name.
    try:
        return spreadsheet.worksheet(SHEET_NAME)
    except gspread.exceptions.WorksheetNotFound:
        pass

    # 3) Self-healing: locate the tab by its header row, whatever it's named.
    ws = _find_worksheet_by_header(spreadsheet)
    if ws is not None:
        return ws

    raise WorksheetLocateError(
        "Could not find the reference-table worksheet by gid, name, or header row. "
        f"Tabs currently in the sheet: {[w.title for w in spreadsheet.worksheets()]}. "
        "The tab may have been deleted — check the Google Sheet directly."
    )


# ─── Automatic backups ────────────────────────────────────────────────────────
# A full copy of the live spreadsheet, at most once per day, named to match the
# manual backup convention that already saved this database once ("Customs Risk
# Database BACKUP YYYY-MM-DD"). Purely additive — never touches or deletes
# existing data or older backups.
BACKUP_TITLE_PREFIX = "Customs Risk Database BACKUP "


def _today_backup_title() -> str:
    return f"{BACKUP_TITLE_PREFIX}{date.today().isoformat()}"


def backup_spreadsheet_if_due(force: bool = False) -> bool:
    """Create a dated full copy of the live spreadsheet (see app.py for full
    docstring — kept identical between the two files on purpose). Never raises."""
    try:
        gc = _get_gclient()
        if force:
            title = f"{_today_backup_title()} {datetime.now().strftime('%H-%M')}"
        else:
            title = _today_backup_title()
            if gc.list_spreadsheet_files(title=title):
                return False
        gc.copy(SHEET_ID, title=title, copy_permissions=True, copy_comments=False)
        return True
    except Exception as e:
        st.session_state["_last_backup_error"] = str(e)
        return False


def list_backups() -> list:
    try:
        gc = _get_gclient()
        files = gc.list_spreadsheet_files()
        backups = [f for f in files if f.get("name", "").startswith(BACKUP_TITLE_PREFIX)]
        backups.sort(key=lambda f: f.get("createdTime", ""), reverse=True)
        return backups
    except Exception:
        return []


# ─── File paths ───────────────────────────────────────────────────────────────
USERS_FILE = Path("users.json")
LOGO_FILE  = Path("vevor_logo.png")

# ─── Column definitions ───────────────────────────────────────────────────────
# Reference table: SKU | Corrected DESCRIPTION | Customs Commodity Code | Duty Rate
REF_COLUMNS = ["SKU", "Corrected DESCRIPTION", "Customs Commodity Code", "Duty Rate"]
HS_EXPECTED_LEN = 10   # EU CN/TARIC import codes are 10 digits; anything else is flagged

# Packing list parsed columns (internal use)
DOC_COLUMNS = ["Source File", "Current Container", "Job Number", "SKU Number",
               "Line No", "Product Description", "HS Code", "Qty"]


# ════════════════════════════════════════════════════════════════════════════════
# AUTH HELPERS  (unchanged)
# ════════════════════════════════════════════════════════════════════════════════

def _hash(password: str) -> str:
    return hashlib.sha256(password.encode()).hexdigest()


def load_users() -> dict:
    if USERS_FILE.exists():
        with open(USERS_FILE) as f:
            return json.load(f)
    default = {
        "admin":   {"password": _hash("admin123"),      "role": "admin",   "display": "Admin"},
        "broker1": {"password": _hash("broker2026"),    "role": "broker",  "display": "Broker User"},
        "visitor": {"password": _hash("visit2026"),     "role": "visitor", "display": "Visitor"},
        "geodis":  {"password": _hash("geodis123456!"), "role": "broker",  "display": "Geodis"},
        "rhenus":  {"password": _hash("rhenus123456!"), "role": "broker",  "display": "Rhenus"},
    }
    save_users(default)
    return default


def save_users(users: dict):
    with open(USERS_FILE, "w") as f:
        json.dump(users, f, indent=2)


def check_login(username: str, password: str):
    users = load_users()
    if username in users and users[username]["password"] == _hash(password):
        return users[username]
    return None


def login_screen():
    st.set_page_config(page_title="Customs Risk Database", layout="centered")
    st.markdown("""
        <div style='text-align:center; padding: 2rem 0 1rem 0;'>
            <h2 style='color:#1a3c6e;'>🛃 Customs Risk Database</h2>
            <p style='color:#666;'>Vevor EU — Internal Use Only</p>
        </div>
    """, unsafe_allow_html=True)
    with st.form("login_form"):
        username = st.text_input("Username")
        password = st.text_input("Password", type="password")
        submitted = st.form_submit_button("Log In", use_container_width=True)
    if submitted:
        user = check_login(username.strip(), password)
        if user:
            st.session_state["logged_in"] = True
            st.session_state["username"]  = username.strip()
            st.session_state["role"]      = user["role"]
            st.session_state["display"]   = user["display"]
            st.rerun()
        else:
            st.error("Incorrect username or password.")


# ════════════════════════════════════════════════════════════════════════════════
# DATA HELPERS
# ════════════════════════════════════════════════════════════════════════════════

def clean_text(value) -> str:
    if pd.isna(value) or value is None:
        return ""
    text = str(value).strip()
    if text.lower() in ["nan", "none", "nat"]:
        return ""
    return text


def clean_hs(value) -> str:
    value = clean_text(value)
    if value.endswith(".0"):
        value = value[:-2]
    return value.replace(" ", "")


def format_duty_rate(value) -> str:
    """Normalise a duty rate to e.g. '2,7%'. Accepts 0.027 (fraction), '2.7%' or '2,7%'."""
    text = clean_text(value)
    if text == "":
        return ""
    has_pct = "%" in text
    text = text.replace("%", "").replace(",", ".").strip()
    try:
        number = float(text)
    except Exception:
        return clean_text(value)
    if not has_pct and 0 <= number < 1:
        number = number * 100
    number = round(number, 2)
    out = str(int(number)) if number == int(number) else f"{number:.2f}".rstrip("0").rstrip(".")
    return out.replace(".", ",") + "%"


def hs_len_abnormal(value) -> bool:
    """True if an HS code is present but is not a 10-digit number (e.g. '0', or a
    leading zero lost on a 9-digit code)."""
    hs = clean_hs(value)
    return bool(hs) and (len(hs) != HS_EXPECTED_LEN or not hs.isdigit())


def status_series(df: pd.DataFrame) -> pd.Series:
    """Vectorised version of sku_status() — needed for a ~45k-row reference table."""
    has_desc = df["Corrected DESCRIPTION"].astype(str).str.strip() != ""
    has_hs   = df["Customs Commodity Code"].astype(str).str.strip() != ""
    out = pd.Series("empty", index=df.index)
    out[has_hs & ~has_desc] = "hs_only"
    out[has_desc & ~has_hs] = "desc_only"
    out[has_desc & has_hs]  = "confirmed"
    return out


@st.cache_data(ttl=120, show_spinner=False)
def load_reference_db() -> pd.DataFrame:
    """Load SKU reference table from Google Sheets."""
    try:
        ws = _get_gsheet()
    except WorksheetLocateError as e:
        st.error(
            f"⚠️ Could not locate the reference table sheet ({e}). "
            "This is different from having zero entries — please check the Google "
            "Sheet before assuming data is missing."
        )
        return pd.DataFrame(columns=REF_COLUMNS)
    try:
        data = ws.get_all_records(default_blank="")
        if not data:
            return pd.DataFrame(columns=REF_COLUMNS)
        df = pd.DataFrame(data, dtype=str)
        for col in REF_COLUMNS:
            if col not in df.columns:
                df[col] = ""
        df = df[REF_COLUMNS].fillna("")
        df["SKU"]                    = df["SKU"].str.strip()
        df["Corrected DESCRIPTION"]  = df["Corrected DESCRIPTION"].str.strip()
        df["Customs Commodity Code"] = df["Customs Commodity Code"].str.strip().str.replace(" ", "", regex=False)
        df["Duty Rate"]              = df["Duty Rate"].apply(format_duty_rate)
        # Drop fully empty rows
        df = df[df["SKU"] != ""]
        return df
    except Exception as e:
        st.error(f"Error loading reference database: {e}")
        return pd.DataFrame(columns=REF_COLUMNS)


def save_reference_db(df: pd.DataFrame):
    """Overwrite the Google Sheet with the reference table."""
    # Best-effort daily safety snapshot, taken before we overwrite anything.
    backup_spreadsheet_if_due()
    try:
        df = df.copy().fillna("")
        for _c in REF_COLUMNS:
            if _c not in df.columns:
                df[_c] = ""
        df["Duty Rate"]              = df["Duty Rate"].apply(format_duty_rate)
        df["SKU"]                    = df["SKU"].apply(clean_text)
        df["Corrected DESCRIPTION"]  = df["Corrected DESCRIPTION"].apply(clean_text)
        df["Customs Commodity Code"] = df["Customs Commodity Code"].apply(clean_hs)
        ws = _get_gsheet()

        # Safety guard: never let an accidentally-empty save silently wipe real data.
        existing_rows = max(0, len(ws.get_all_values()) - 1)
        if len(df) == 0 and existing_rows > 0:
            st.error(
                "⚠️ Refused to save: the new data is empty but the sheet currently "
                f"has {existing_rows} row(s). This looks like a lookup/display bug, "
                "not an intentional 'delete everything' — check the Google Sheet "
                "before retrying."
            )
            return

        ws.clear()
        # RAW: keep HS codes as text (USER_ENTERED would drop leading zeros)
        ws.update([REF_COLUMNS] + df[REF_COLUMNS].values.tolist(), value_input_option="RAW")
        load_reference_db.clear()
    except Exception as e:
        st.error(f"Error saving reference database: {e}")


def sku_status(row) -> str:
    """
    Return status of a reference row:
      'confirmed'  — has both description and HS code
      'hs_only'    — has HS but no description (inspected, awaiting confirmation)
      'desc_only'  — has description but no HS
      'empty'      — neither description nor HS
    """
    has_desc = bool(clean_text(row.get("Corrected DESCRIPTION", "")))
    has_hs   = bool(clean_hs(row.get("Customs Commodity Code", "")))
    if has_desc and has_hs:
        return "confirmed"
    if has_hs and not has_desc:
        return "hs_only"
    if has_desc and not has_hs:
        return "desc_only"
    return "empty"


def build_sku_lookup(ref_df: pd.DataFrame) -> dict:
    """
    Build a dict: SKU (upper) -> last row (as dict) + status.
    For conflicting SKUs the last occurrence wins (most recent data).
    """
    lookup = {}
    statuses = status_series(ref_df).tolist()
    for d, stt in zip(ref_df.to_dict("records"), statuses):
        sku = clean_text(d["SKU"]).upper()
        if sku:
            d["_status"] = stt
            lookup[sku] = d
    return lookup


# ════════════════════════════════════════════════════════════════════════════════
# PACKING LIST PARSING  (preserved from original, unchanged)
# ════════════════════════════════════════════════════════════════════════════════

def _looks_like_container(value: str) -> bool:
    return bool(re.match(r'^[A-Z]{3,4}\d{6,8}$', value.strip().upper()))


def extract_containers_from_header(raw_df) -> list:
    containers = []
    for i in range(min(len(raw_df), 20)):
        row_values = [clean_text(x) for x in raw_df.iloc[i].tolist()]
        row_text   = " ".join(row_values).upper()
        if "CONTAINER" not in row_text:
            continue
        full_text = " ".join(row_values)
        m = re.search(r'Container\s*NO\.?\s*:?\s*([A-Z0-9+\s]+)', full_text, re.IGNORECASE)
        if m:
            raw_ids = re.split(r'[+\s]+', m.group(1).strip())
            found = [x.strip().upper() for x in raw_ids if _looks_like_container(x)]
            if found:
                containers.extend(found)
                break
        for j, value in enumerate(row_values):
            if "CONTAINER" in value.upper():
                for k in range(j + 1, min(j + 4, len(row_values))):
                    candidate = clean_text(row_values[k])
                    parts = re.split(r'[+\s]+', candidate)
                    found = [p.strip().upper() for p in parts if _looks_like_container(p)]
                    if found:
                        containers.extend(found)
                        break
                if containers:
                    break
        if containers:
            break
    return containers


def extract_po_number(raw_df) -> str:
    for i in range(min(len(raw_df), 20)):
        row_values = [str(x).strip() for x in raw_df.iloc[i].tolist()]
        for j, val in enumerate(row_values):
            if not re.search(r'PO\s*NO', val, re.IGNORECASE):
                continue
            m = re.search(r'PO\s*NO\.?\s*:?\s*([A-Z]{1,4}-?\d{4,8})', val, re.IGNORECASE)
            if m:
                return m.group(1).strip()
            for k in range(j + 1, min(j + 4, len(row_values))):
                candidate = row_values[k].strip()
                if candidate and candidate.lower() not in ("", "none", "nan"):
                    return candidate
    return ""


def pick_packing_sheet(xls) -> str:
    """Which sheet holds the packing list. Single-sheet files: that sheet.
    Three-in-one files (发票 / 箱单 / 合同): the 箱单 sheet."""
    names = list(xls.sheet_names)
    if len(names) == 1:
        return names[0]
    for n in names:                      # 1) by sheet name
        nl = str(n).lower()
        if "箱单" in nl or "packing" in nl:
            return n
    for n in names:                      # 2) by content: has a 'Packing List' title
        try:
            head = xls.parse(n, header=None, dtype=str, nrows=6)
            if head.astype(str).apply(lambda c: c.str.contains("packing list", case=False, na=False)).any().any():
                return n
        except Exception:
            pass
    return names[0]                      # 3) fallback: first sheet (old behaviour)


def _normalize_document_file(uploaded_file):
    xls = pd.ExcelFile(uploaded_file)
    sheet = pick_packing_sheet(xls)
    raw = xls.parse(sheet, header=None, dtype=str)

    first_row = [str(x).strip().lower() for x in raw.iloc[0].tolist()]
    is_vevor_format1 = (
        any("sku" in c for c in first_row) and
        any("hs" in c for c in first_row) and
        any("job" in c for c in first_row)
    )
    is_vevor_format2 = (
        any("排柜单号" in c for c in first_row) and
        any("sku" in c for c in first_row) and
        any("英文申报名称" in c for c in first_row)
    )

    if is_vevor_format1:
        df = xls.parse(sheet, header=0, dtype=str)
        df.columns = [str(c).strip() for c in df.columns]
        job_col = sku_col = desc_col = hs_col = container_col = None
        for col in df.columns:
            col_l = col.lower()
            if job_col is None and "job" in col_l: job_col = col
            if sku_col is None and "sku" in col_l: sku_col = col
            if desc_col is None and "description" in col_l: desc_col = col
            if hs_col is None and "hs" in col_l: hs_col = col
            if container_col is None and "container" in col_l: container_col = col
        if not desc_col or not hs_col:
            return pd.DataFrame(columns=DOC_COLUMNS)
        def _extract_job(val):
            val = clean_text(val)
            m = re.search(r"(\d{6})$", val)
            return m.group(1) if m else val
        result = pd.DataFrame()
        result["Source File"]         = uploaded_file.name
        result["Line No"]             = range(1, len(df) + 1)
        result["Product Description"] = df[desc_col].apply(clean_text)
        result["HS Code"]             = df[hs_col].apply(clean_hs)
        result["Qty"]                 = ""
        result["SKU Number"]          = df[sku_col].apply(clean_text) if sku_col else ""
        result["Current Container"]   = df[container_col].apply(clean_text) if container_col else ""
        result["Job Number"]          = df[job_col].apply(_extract_job) if job_col else ""
        result = result[(result["Product Description"] != "") & (result["HS Code"] != "")]
        return result[DOC_COLUMNS]

    if is_vevor_format2:
        df = xls.parse(sheet, header=0, dtype=str)
        df.columns = [str(c).strip() for c in df.columns]
        job_col  = next((c for c in df.columns if "排柜单号" in c), None)
        sku_col  = next((c for c in df.columns if c.upper() == "SKU"), None)
        desc_col = next((c for c in df.columns if "英文申报名称" in c), None)
        hs_col   = next((c for c in df.columns if "中国出口HS" in c or "出口HS" in c), None)
        con_col  = next((c for c in df.columns if "箱号" in c), None)
        if not desc_col or not hs_col:
            return pd.DataFrame(columns=DOC_COLUMNS)
        def _extract_job2(val):
            val = clean_text(val)
            m = re.search(r"(\d{6})$", val)
            return m.group(1) if m else val
        result = pd.DataFrame()
        result["Source File"]         = uploaded_file.name
        result["Line No"]             = range(1, len(df) + 1)
        result["Product Description"] = df[desc_col].apply(clean_text)
        result["HS Code"]             = df[hs_col].apply(clean_hs)
        result["Qty"]                 = ""
        result["SKU Number"]          = df[sku_col].apply(clean_text) if sku_col else ""
        result["Current Container"]   = df[con_col].apply(clean_text) if con_col else ""
        result["Job Number"]          = df[job_col].apply(_extract_job2) if job_col else ""
        result = result[(result["Product Description"] != "") & (result["HS Code"] != "") & (result["HS Code"].str.len() >= 6)]
        return result[DOC_COLUMNS]

    # ── Standard packing list / invoice ──
    header_containers = extract_containers_from_header(raw)
    fallback_container = "+".join(header_containers) if header_containers else ""

    header_row = 0
    for i in range(len(raw)):
        row_text = " ".join([clean_text(x).upper() for x in raw.iloc[i].tolist()])
        if ("DESCRIPTION" in row_text or "ITEM" in row_text) and ("HS" in row_text or "HTS" in row_text):
            header_row = i
            break

    df = raw.iloc[header_row + 1:].copy()
    raw_headers = [str(c).replace("\n", " ").strip() for c in raw.iloc[header_row].tolist()]
    named_headers = []
    for idx, h in enumerate(raw_headers):
        if h.lower() in ("nan", "none", ""):
            named_headers.append(f"Unnamed: {idx}")
        else:
            named_headers.append(h)
    df.columns = named_headers
    df = df.reset_index(drop=True)
    df.columns = [str(c).replace("\n", " ").strip() for c in df.columns]

    product_col = hs_col = qty_col = container_col = sku_col_pl = None
    for col in df.columns:
        col_upper = col.upper()
        if product_col is None and ("DESCRIPTION" in col_upper or "ITEM" in col_upper or "PRODUCT" in col_upper):
            product_col = col
        if hs_col is None and ("HS" in col_upper or "HTS" in col_upper):
            hs_col = col
        if qty_col is None and ("QTY" in col_upper or "QUANTITY" in col_upper):
            qty_col = col
        if container_col is None and ("柜号" in col or "CONTAINER" in col_upper):
            container_col = col
        if sku_col_pl is None and "SKU" in col_upper:
            sku_col_pl = col

    if sku_col_pl is None:
        def _looks_like_sku(val):
            s = str(val).strip()
            return (len(s) >= 8 and bool(re.search(r'[A-Za-z]', s))
                    and bool(re.search(r'\d', s)))
        for col in df.columns:
            if "Unnamed" in str(col) or str(col).strip() in ("", "None", "nan"):
                sample = df[col].dropna().head(20).tolist()
                sku_like = sum(1 for v in sample if _looks_like_sku(v))
                if sku_like >= max(1, len(sample) * 0.5):
                    sku_col_pl = col
                    break

    if product_col is None or hs_col is None:
        return pd.DataFrame(columns=DOC_COLUMNS)

    po_number = extract_po_number(raw)
    if not po_number:
        m = re.search(r'(\d{6})', uploaded_file.name)
        po_number = m.group(1) if m else ""
    source_label = po_number if po_number else uploaded_file.name

    # Duty rate printed in the packing list: unnamed column right of the SKU/Qty columns,
    # numeric values between 0 and 1 (e.g. 0.060 = 6%). Detected by content, not position.
    duty_col = None
    if sku_col_pl is not None:
        _cols = list(df.columns)
        _pos = _cols.index(sku_col_pl)
        for _c in _cols[_pos + 1:_pos + 4]:
            _nums = pd.to_numeric(df[_c], errors="coerce").dropna()
            _filled = df[_c].replace("", pd.NA).dropna()
            if len(_nums) > 0 and len(_nums) >= 0.5 * len(_filled) and (_nums >= 0).all() and (_nums < 1).all():
                duty_col = _c
                break

    result = pd.DataFrame({
        "Line No":             range(1, len(df) + 1),
        "Duty Rate":           df[duty_col].apply(format_duty_rate).values if duty_col else "",
        "_HS_Row":             [header_row + 2 + i for i in range(len(df))],   # Excel row number
        "_HS_Col":             openpyxl_col_letter(list(df.columns).index(hs_col) + 1),
        "_Sheet":              sheet,
        "Product Description": df[product_col].apply(clean_text).values,
        "HS Code":             df[hs_col].apply(clean_hs).values,
        "Qty":                 df[qty_col].apply(clean_text).values if qty_col else "",
        "SKU Number":          df[sku_col_pl].apply(clean_text).values if sku_col_pl else "",
        "Job Number":          "",
    })
    result["Source File"] = source_label

    # Table body ends at the TOTAL / 合计 row: that row and everything below it (blank rows,
    # Signature / Date) are not goods lines. Without this cut, forward-fill gave them the
    # description + HS of the last product, and a blank row under the table then joined the
    # last merged HS cell as an extra "SKU line".
    _blank = df.apply(lambda r: all(clean_text(x) == "" for x in r.tolist()), axis=1).values
    _keep = ~_blank
    for _i in range(len(df)):
        _texts = [clean_text(x).lower() for x in df.iloc[_i].tolist()]
        if any(re.match(r"(grand\s*)?total\b|合计|总计", t) and len(t) < 30 for t in _texts):
            _keep[_i:] = False
            break

    result["Product Description"] = result["Product Description"].replace("", pd.NA).ffill().fillna("")
    result["HS Code"] = result["HS Code"].replace("", pd.NA).ffill().fillna("")

    if container_col:
        result["Current Container"] = df[container_col].apply(
            lambda x: clean_text(x) if clean_text(x) else fallback_container
        ).values
    else:
        result["Current Container"] = fallback_container

    result = result[_keep]
    result = result[(result["Product Description"] != "") & (result["HS Code"] != "")]
    return result[DOC_COLUMNS + ["Duty Rate", "_Sheet", "_HS_Row", "_HS_Col"]]


def openpyxl_col_letter(idx: int) -> str:
    from openpyxl.utils import get_column_letter
    return get_column_letter(idx)


def normalize_document_file(uploaded_file):
    d = _normalize_document_file(uploaded_file)
    for _c in ("Duty Rate", "_Sheet", "_HS_Row", "_HS_Col"):
        if _c not in d.columns:
            d[_c] = ""
    return d


# ════════════════════════════════════════════════════════════════════════════════
# RISK CHECK LOGIC  (new SKU-based)
# ════════════════════════════════════════════════════════════════════════════════

def check_packing_list_against_reference(doc_df: pd.DataFrame, ref_df: pd.DataFrame) -> pd.DataFrame:
    """
    For each line in doc_df, look up the SKU in the reference table.
    Returns a DataFrame of flagged lines with severity and reason.

    Severity levels:
      RED    — SKU confirmed (has desc + HS), but PL description or HS doesn't match
      YELLOW — SKU found but pending confirmation (HS only, no desc), any mismatch present
      ORANGE — SKU found but both description and HS are missing in reference
      INFO   — SKU not found in reference at all (unknown SKU — log for awareness)
    """
    lookup = build_sku_lookup(ref_df)
    results = []

    for _, doc_row in doc_df.iterrows():
        sku_raw  = clean_text(doc_row.get("SKU Number", ""))
        sku_key  = sku_raw.upper()
        pl_desc  = clean_text(doc_row.get("Product Description", "")).upper()
        pl_hs    = clean_hs(doc_row.get("HS Code", ""))

        if not sku_key:
            continue  # No SKU on this line — skip

        if sku_key not in lookup:
            continue  # SKU not in reference — no alert

        ref = lookup[sku_key]
        status   = ref["_status"]
        ref_desc = clean_text(ref.get("Corrected DESCRIPTION", "")).upper()
        ref_hs   = clean_hs(ref.get("Customs Commodity Code", ""))
        ref_duty = clean_text(ref.get("Duty Rate", ""))
        ref_hs_bad = hs_len_abnormal(ref_hs)

        # ── Determine mismatches ──
        pl_duty = format_duty_rate(doc_row.get("Duty Rate", ""))
        _norm = lambda s: " ".join(str(s).split()).upper()
        def _state(a, b):
            if not a or not b:
                return "na"
            return "ok" if a == b else "diff"
        cmp_hs   = _state(pl_hs, ref_hs)
        cmp_desc = _state(_norm(pl_desc), _norm(ref_desc))
        cmp_duty = _state(pl_duty, ref_duty)
        hs_mismatch   = cmp_hs == "diff"
        desc_mismatch = cmp_desc == "diff"

        if ref_hs_bad:
            # The reference HS itself is not a 10-digit code, so it cannot be
            # compared reliably — flag the reference data instead of the PL.
            severity = "HSLEN"
            reasons = [f"Reference HS '{ref_hs}' has {len(ref_hs)} digit(s), expected {HS_EXPECTED_LEN}"]
            if pl_hs:
                reasons.append(f"PL declares HS: {pl_hs}")
            if desc_mismatch:
                reasons.append(f"Description mismatch: PL has '{doc_row.get('Product Description','')}', reference is '{ref.get('Corrected DESCRIPTION','')}'")
            reason_str = " | ".join(reasons)
            action = "CHECK REFERENCE"
            message = "HS length abnormal - reference HS is not a 10-digit code, cannot be compared reliably."

        elif status == "confirmed":
            if not hs_mismatch and not desc_mismatch:
                continue  # All good
            severity = "RED"
            reasons = []
            if hs_mismatch:
                reasons.append(f"HS mismatch: PL has {pl_hs}, reference is {ref_hs}")
            if desc_mismatch:
                reasons.append(f"Description mismatch: PL has '{doc_row.get('Product Description','')}', reference is '{ref.get('Corrected DESCRIPTION','')}'")
            reason_str = " | ".join(reasons)
            action = "STOP & REVIEW"
            message = "SKU confirmed in reference — HS or description differs from validated data."

        elif status == "hs_only":
            # Has HS in reference but no confirmed description yet
            severity = "YELLOW"
            reasons = []
            if hs_mismatch:
                reasons.append(f"HS mismatch: PL has {pl_hs}, reference has {ref_hs}")
            if not ref_desc:
                reasons.append("Description not yet confirmed in reference")
            reason_str = " | ".join(reasons) if reasons else "SKU pending confirmation — description missing in reference"
            action = "PENDING REVIEW"
            message = "SKU previously inspected but description not yet confirmed by customs."

        elif status == "desc_only":
            # Has description but no HS confirmed yet
            severity = "YELLOW"
            reasons = [f"HS code not yet confirmed in reference"]
            if pl_hs:
                reasons.append(f"PL declares HS: {pl_hs}")
            reason_str = " | ".join(reasons)
            action = "PENDING REVIEW"
            message = "SKU previously inspected but HS code not yet confirmed by customs."

        else:  # empty
            severity = "ORANGE"
            reason_str = "Both description and HS code missing in reference — SKU registered but not yet processed"
            action = "LOG & MONITOR"
            message = "SKU exists in reference database but has no validated description or HS code yet."

        results.append({
            "Severity":           severity,
            "Action":             action,
            "Message":            message,
            "Reason":             reason_str,
            "Source File":        doc_row.get("Source File", ""),
            "Current Container":  doc_row.get("Current Container", ""),
            "Job Number":         doc_row.get("Job Number", ""),
            "Line No":            doc_row.get("Line No", ""),
            "SKU":                sku_raw,
            "PL Description":     doc_row.get("Product Description", ""),
            "PL HS Code":         pl_hs,
            "Qty":                doc_row.get("Qty", ""),
            "Ref Description":    ref.get("Corrected DESCRIPTION", ""),
            "Ref HS Code":        ref_hs,
            "Ref Duty Rate":      ref_duty,
            "PL Duty Rate":       pl_duty,
            "File Name":          doc_row.get("_File", ""),
            "Sheet":              doc_row.get("_Sheet", ""),
            "HS Row":             doc_row.get("_HS_Row", ""),
            "HS Col":             doc_row.get("_HS_Col", ""),
            "Cmp HS":             cmp_hs,
            "Cmp Desc":           cmp_desc,
            "Cmp Duty":           cmp_duty,
            "Ref Status":         status,
        })

    return pd.DataFrame(results)


# ════════════════════════════════════════════════════════════════════════════════
# PDF EXPORT
# ════════════════════════════════════════════════════════════════════════════════

def _merged_start_map(ws) -> dict:
    """{(row, col_idx): top-left coordinate of the merged block} for every cell inside a merged range."""
    out = {}
    for mr in ws.merged_cells.ranges:
        start = mr.start_cell.coordinate
        for r in range(mr.min_row, mr.max_row + 1):
            for c in range(mr.min_col, mr.max_col + 1):
                out[(r, c)] = start
    return out


def _hs_target_cell(ws, row, col, mmap=None) -> str:
    """The cell that really holds the HS value shown on `row` of column `col`:
    the top-left cell of a merged block, or the nearest filled cell above a blank one."""
    from openpyxl.utils import column_index_from_string
    r = int(row)
    if mmap is None:
        mmap = _merged_start_map(ws)
    hit = mmap.get((r, column_index_from_string(col)))
    if hit:
        return hit
    while r > 1 and ws[f"{col}{r}"].value in (None, ""):
        r -= 1
    return f"{col}{r}"


def apply_hs_corrections(file_bytes: bytes, sheet_name: str, edits: list, context: list = None):
    """Write corrected HS codes into the ORIGINAL workbook and paint those cells yellow.

    edits: list of (excel_row, column_letter, new_hs) — one per packing-list line.
    context: same shape, for lines that are NOT being changed but whose reference HS is known.
             If such a line shares the HS cell with an edited line and needs a different HS,
             the cell is left untouched (reported as a conflict) — otherwise fixing one line
             would break the other and every re-upload would flip the cell back and forth.
    Sub-SKU lines share the HS cell of their product row (merged or blank cells below it);
    the edit goes to that product-row cell. If SKUs under one product need different HS
    codes the cell is left untouched and reported as a conflict.

    The workbook XML is patched in place (one cell value + one new style), so formulas,
    other sheets, widths, merges and formatting are untouched.
    Returns (new_bytes, applied, skipped); applied = [(cell, old, new, n_lines)],
    skipped = [(cell, reason)].
    """
    import io, re, zipfile
    import openpyxl
    from xml.sax.saxutils import escape as _esc

    wb = openpyxl.load_workbook(io.BytesIO(file_bytes))
    ws = wb[sheet_name]

    # 1) resolve each edit to the cell that really holds the HS value
    _mmap = _merged_start_map(ws)

    def _target_cell(row, col):
        return _hs_target_cell(ws, row, col, _mmap)

    targets, ctx_targets = {}, {}
    for row, col, new_hs in edits:
        targets.setdefault(_target_cell(row, col), []).append(clean_hs(new_hs))
    for row, col, ref_hs in (context or []):
        ctx_targets.setdefault(_target_cell(row, col), []).append(clean_hs(ref_hs))

    applied, skipped, todo = [], [], {}
    for coord, vals in targets.items():
        old = clean_hs(ws[coord].value)
        allv = set(vals) | set(ctx_targets.get(coord, []))
        if len(allv) > 1:
            skipped.append((coord, "SKUs sharing this HS cell need different HS codes: " + ", ".join(sorted(allv))
                            + " — split the merged / shared HS cell by hand"))
        elif vals[0] == old:
            skipped.append((coord, "already has this HS"))
        elif not vals[0]:
            skipped.append((coord, "no new HS"))
        else:
            todo[coord] = vals[0]
            applied.append((coord, old, vals[0], len(vals)))

    if not todo:
        return file_bytes, applied, skipped

    # 2) patch the XML
    zin = zipfile.ZipFile(io.BytesIO(file_bytes))
    names = zin.namelist()
    wbxml = zin.read("xl/workbook.xml").decode("utf-8")
    rels  = zin.read("xl/_rels/workbook.xml.rels").decode("utf-8")
    m = None
    for sm in re.finditer(r"<sheet\b[^>]*>", wbxml):
        tag = sm.group(0)
        nm = re.search(r'\bname="([^"]*)"', tag)
        if nm and nm.group(1).replace("&amp;", "&") == sheet_name:
            m = tag
            break
    if m is None:
        raise RuntimeError(f"sheet '{sheet_name}' not found in workbook.xml")
    rid = re.search(r'r:id="([^"]+)"', m).group(1)
    target = None
    for rm in re.finditer(r"<Relationship\b[^>]*>", rels):
        if f'Id="{rid}"' in rm.group(0):
            target = re.search(r'Target="([^"]+)"', rm.group(0)).group(1)
    sheet_path = target.lstrip("/") if target.startswith("/") else "xl/" + target
    sheet_xml = zin.read(sheet_path).decode("utf-8")
    styles_xml = zin.read("xl/styles.xml").decode("utf-8")

    # yellow fill + a clone of each affected cell style with that fill
    fm = re.search(r'<fills count="(\d+)">(.*?)</fills>', styles_xml, re.S)
    fill_id = int(fm.group(1))
    new_fill = '<fill><patternFill patternType="solid"><fgColor rgb="FFFFFF00"/><bgColor indexed="64"/></patternFill></fill>'
    styles_xml = styles_xml.replace(fm.group(0), f'<fills count="{fill_id + 1}">{fm.group(2)}{new_fill}</fills>')
    xm = re.search(r'<cellXfs count="(\d+)">(.*?)</cellXfs>', styles_xml, re.S)
    xfs = re.findall(r"<xf\b[^>]*?(?:/>|>.*?</xf>)", xm.group(2), re.S)
    new_xfs, style_map = [], {}

    def yellow_style(s_idx: int) -> int:
        if s_idx not in style_map:
            xf = xfs[s_idx]
            head_end = xf.index(">")
            head, rest = xf[:head_end], xf[head_end:]
            head = re.sub(r'\sfillId="\d+"', "", head)
            head = re.sub(r'\sapplyFill="\d+"', "", head)
            head = head.replace("<xf", f'<xf fillId="{fill_id}" applyFill="1"', 1)
            if rest.startswith("/>") is False and head.endswith("/"):
                head = head[:-1]; rest = "/" + rest
            new_xfs.append(head + rest)
            style_map[s_idx] = len(xfs) + len(new_xfs) - 1
        return style_map[s_idx]

    for coord, new_hs in todo.items():
        cm = re.search(r'<c r="' + coord + r'"([^>]*?)(/>|>.*?</c>)', sheet_xml, re.S)
        if cm is None:
            raise RuntimeError(f"cell {coord} not found in sheet XML")
        attrs = cm.group(1)
        sm_ = re.search(r'\bs="(\d+)"', attrs)
        s_new = yellow_style(int(sm_.group(1)) if sm_ else 0)
        cell = f'<c r="{coord}" s="{s_new}" t="inlineStr"><is><t>{_esc(new_hs)}</t></is></c>'
        sheet_xml = sheet_xml[:cm.start()] + cell + sheet_xml[cm.end():]

    styles_xml = styles_xml.replace(
        xm.group(0),
        f'<cellXfs count="{len(xfs) + len(new_xfs)}">{xm.group(2)}{"".join(new_xfs)}</cellXfs>')

    out = io.BytesIO()
    with zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED) as zout:
        for item in zin.infolist():
            data = zin.read(item.filename)
            if item.filename == sheet_path:
                data = sheet_xml.encode("utf-8")
            elif item.filename == "xl/styles.xml":
                data = styles_xml.encode("utf-8")
            zout.writestr(item, data)
    return out.getvalue(), applied, skipped


def _merged_top_value(ws, coord):
    """Value of a cell; for a merged cell, the value of the merged block's top-left cell."""
    for mr in ws.merged_cells.ranges:
        if coord in mr:
            return ws[mr.start_cell.coordinate].value
    return ws[coord].value


def _find_doc_table(ws, max_scan: int = 40):
    """Locate the line-item table of an invoice / packing list / contract sheet.
    Returns dict(header_row, no_col, desc_col, hs_col) or None if the sheet has no such table."""
    from openpyxl.utils import get_column_letter
    for r in range(1, min(ws.max_row, max_scan) + 1):
        no_col = desc_col = hs_col = None
        for c in range(1, ws.max_column + 1):
            v = ws.cell(r, c).value
            if not isinstance(v, str):
                continue
            t = re.sub(r"\s+", " ", v).strip().lower()
            if re.fullmatch(r"no\.?", t) and no_col is None:
                no_col = get_column_letter(c)
            elif "desc" in t and desc_col is None:
                desc_col = get_column_letter(c)
            elif re.match(r"(hs|hts)\b", t) and hs_col is None:
                hs_col = get_column_letter(c)
        if no_col and desc_col and hs_col:
            return {"header_row": r, "no_col": no_col, "desc_col": desc_col, "hs_col": hs_col}
    return None


def _line_rows(ws, tbl) -> dict:
    """{line number: excel row} for the line-item rows below the header."""
    out = {}
    for r in range(tbl["header_row"] + 1, ws.max_row + 1):
        n = ws[f"{tbl['no_col']}{r}"].value
        try:
            n = int(float(str(n).strip()))
        except Exception:
            continue
        out.setdefault(n, r)
    return out


def apply_hs_corrections_all_sheets(file_bytes: bytes, pl_sheet: str, pl_edits: list, pl_context: list = None):
    """Apply the packing-list HS corrections AND mirror them on the other sheets of a
    three-in-one workbook (invoice / contract): same line No. -> same HS, cell painted yellow.

    A line is only mirrored when its description on the other sheet is identical to the
    packing-list description; anything that does not line up is left untouched and reported.
    Returns (new_bytes, applied, skipped) with sheet-qualified cell names, e.g. '发票!C16'.
    """
    import io, openpyxl

    new_bytes, applied_pl, skipped_pl = apply_hs_corrections(file_bytes, pl_sheet, pl_edits, pl_context)
    applied = [(f"{pl_sheet}!{c}", o, n, k) for c, o, n, k in applied_pl]
    skipped = [(f"{pl_sheet}!{c}", why) for c, why in skipped_pl]
    wb = openpyxl.load_workbook(io.BytesIO(file_bytes))
    if len(wb.sheetnames) < 2:
        return new_bytes, applied, skipped
    pl_ws  = wb[pl_sheet]
    pl_tbl = _find_doc_table(pl_ws)
    if pl_tbl is None:
        skipped.append((pl_sheet, "could not read the line numbers of the packing list, so the other sheets were not changed"))
        return new_bytes, applied, skipped

    def _norm(x):
        return re.sub(r"\s+", " ", str(x or "")).strip().lower()

    for name in wb.sheetnames:
        if name == pl_sheet:
            continue
        ws  = wb[name]
        tbl = _find_doc_table(ws)
        if tbl is None:
            continue                                   # not an invoice/contract-style sheet
        rows_by_no = _line_rows(ws, tbl)
        edits, _seen = [], set()
        for row, _col, new_hs in pl_edits:
            n = _merged_top_value(pl_ws, f"{pl_tbl['no_col']}{int(row)}")
            try:
                n = int(float(str(n).strip()))
            except Exception:
                skipped.append((f"{name}", f"packing-list row {row} has no line number — not mirrored"))
                continue
            r = rows_by_no.get(n)
            if r is None:
                skipped.append((name, f"line No. {n} not found — not mirrored"))
                continue
            d_pl  = _norm(_merged_top_value(pl_ws, f"{pl_tbl['desc_col']}{int(row)}"))
            d_oth = _norm(_merged_top_value(ws, f"{tbl['desc_col']}{r}"))
            if d_pl != d_oth:
                skipped.append((name, f"line No. {n}: description differs from the packing list — not changed, please check by hand"))
                continue
            top = _merged_top_value(ws, f"{tbl['hs_col']}{r}")
            if isinstance(top, str) and top.startswith("="):
                skipped.append((name, f"line No. {n}: HS is a formula — left unchanged"))
                continue
            if (r, new_hs) in _seen:                   # several SKU rows of one merged line -> one edit
                continue
            _seen.add((r, new_hs))
            edits.append((r, tbl["hs_col"], new_hs))
        ctx = []
        for row, _col, ref_hs in (pl_context or []):          # unchanged lines: only used to detect shared-cell conflicts
            try:
                n = int(float(str(_merged_top_value(pl_ws, f"{pl_tbl['no_col']}{int(row)}")).strip()))
            except Exception:
                continue
            r = rows_by_no.get(n)
            if r is not None and _norm(_merged_top_value(pl_ws, f"{pl_tbl['desc_col']}{int(row)}")) == \
                    _norm(_merged_top_value(ws, f"{tbl['desc_col']}{r}")):
                ctx.append((r, tbl["hs_col"], ref_hs))
        if not edits:
            continue
        try:
            new_bytes, a, sk = apply_hs_corrections(new_bytes, name, edits, ctx)
        except Exception as e:
            skipped.append((name, f"could not edit this sheet: {e}"))
            continue
        applied += [(f"{name}!{c}", o, n, k) for c, o, n, k in a]
        skipped += [(f"{name}!{c}", why) for c, why in sk]
    return new_bytes, applied, skipped


# ════════════════════════════════════════════════════════════════════════════════
# CACHED WRAPPERS — every click reruns the whole page; these keep the slow parts (reading 60+ workbooks,
# comparing, patching, building PDFs) from being redone when their inputs did not change.
# ════════════════════════════════════════════════════════════════════════════════

def _df_key(df: pd.DataFrame) -> int:
    try:
        return int(pd.util.hash_pandas_object(df.astype(str), index=False).sum())
    except Exception:
        return hash(df.to_csv(index=False))


@st.cache_data(show_spinner=False, max_entries=500)
def parse_upload_cached(name: str, data: bytes):
    """Parse one uploaded workbook -> (parsed lines, note about multi-sheet workbooks)."""
    f = _NamedBytes(data)
    f.name = name
    doc_df = normalize_document_file(f)
    doc_df["_File"] = name
    note = ""
    try:
        xls = pd.ExcelFile(io.BytesIO(data))
        if len(xls.sheet_names) > 1:
            note = f"📄 {name}: multi-sheet workbook — using sheet '{pick_packing_sheet(xls)}'"
    except Exception:
        pass
    return doc_df, note


@st.cache_data(show_spinner=False, max_entries=30)
def check_cached(_doc_df, _ref_df, doc_key: int, ref_key: int):
    return check_packing_list_against_reference(_doc_df, _ref_df)


@st.cache_data(show_spinner=False, max_entries=500)
def find_conflicts_cached(fname: str, file_bytes: bytes, _doc_rows, mini_lookup: dict):
    lookup = {k: {"Customs Commodity Code": v[0], "Duty Rate": v[1]} for k, v in mini_lookup.items()}
    return find_merged_hs_conflicts(file_bytes, fname, _doc_rows, lookup)


@st.cache_data(show_spinner=False, max_entries=500)
def apply_hs_cached(file_bytes: bytes, pl_sheet: str, edits: list, ctx: list):
    return apply_hs_corrections_all_sheets(file_bytes, pl_sheet, edits, ctx)


@st.cache_data(show_spinner=False, max_entries=500)
def split_cached(file_bytes: bytes, groups_json: str):
    return apply_merge_splits_json(file_bytes, groups_json)


@st.cache_data(show_spinner=False, max_entries=500)
def check_empty_cached(file_bytes: bytes, fname: str):
    return check_empty_cells(file_bytes, fname)


@st.cache_data(show_spinner=False, max_entries=10)
def build_pdf_cached(check_df: pd.DataFrame, files_info: str) -> bytes:
    return build_pdf_report(check_df, files_info)


# ════════════════════════════════════════════════════════════════════════════════
# MERGED-CELL (并格) HS CONFLICTS
# Several SKU lines share ONE HS cell (merged / blank-below) but the reference
# database gives them different HS codes. The user picks one HS for the whole
# merged cell (or leaves it alone). Nothing here ever touches the reference database:
# it only decides what is written into the uploaded file of this run.
# ════════════════════════════════════════════════════════════════════════════════

MERGE_KEEP = "__keep__"   # choice value: leave this merged cell exactly as it is


def find_merged_hs_conflicts(file_bytes: bytes, fname: str, doc_rows: pd.DataFrame, sku_lookup: dict) -> list:
    """Merged HS cells of one file whose SKUs have DIFFERENT valid reference HS codes.

    doc_rows: parsed lines of this file (document_df rows with _HS_Row / _HS_Col / _Sheet).
    Returns a list of dicts:
      gid, file, sheet, cell, pl_hs, lines=[{row, line, sku, desc, pl_hs, ref_hs, ref_duty, state}],
      options=[(hs, n_skus, duty_text)]   (distinct valid reference HS codes, most frequent first)
    """
    import openpyxl
    rows = doc_rows[doc_rows["_HS_Row"].astype(str) != ""]
    if rows.empty:
        return []
    try:
        wb = openpyxl.load_workbook(io.BytesIO(file_bytes))
    except Exception:
        return []
    groups = {}
    for sheet, g_sheet in rows.groupby("_Sheet", sort=False):
        if sheet not in wb.sheetnames:
            continue
        ws = wb[sheet]
        mmap = _merged_start_map(ws)
        for _, r in g_sheet.iterrows():
            try:
                row = int(r["_HS_Row"])
                cell = _hs_target_cell(ws, row, r["_HS_Col"], mmap)
            except Exception:
                continue
            groups.setdefault((sheet, cell), []).append((row, r))

    out = []
    for (sheet, cell), members in groups.items():
        if len(members) < 2:
            continue
        ws = wb[sheet]
        lines, ref_count, ref_duty = [], {}, {}
        for row, r in members:
            sku = clean_text(r.get("SKU Number", ""))
            pl_hs = clean_hs(r.get("HS Code", ""))
            ref = sku_lookup.get(sku.upper()) if sku else None
            ref_hs = clean_hs(ref.get("Customs Commodity Code", "")) if ref else ""
            duty = clean_text(ref.get("Duty Rate", "")) if ref else ""
            if not sku:
                state = "无 SKU"
            elif ref is None:
                state = "参照库无此 SKU"
            elif not ref_hs:
                state = "参照库无 HS"
            elif hs_len_abnormal(ref_hs):
                state = "⚠️ 参照 HS 位数异常"
            elif ref_hs == pl_hs:
                state = "✅ 与箱单一致"
            else:
                state = "❌ 与箱单不同"
            if ref_hs and not hs_len_abnormal(ref_hs):
                ref_count[ref_hs] = ref_count.get(ref_hs, 0) + 1
                if duty:
                    ref_duty.setdefault(ref_hs, set()).add(duty)
            sku_qty = ""
            if sku:                 # each SKU's own quantity: the number right of the SKU cell (no header)
                for c in range(1, ws.max_column):
                    if str(ws.cell(row, c).value or "").strip().upper() == sku.upper():
                        v = ws.cell(row, c + 1).value
                        try:
                            sku_qty = int(float(v)) if float(v).is_integer() else float(v)
                        except Exception:
                            pass
                        break
            lines.append({"row": row, "col": r.get("_HS_Col", ""), "line": r.get("Line No", ""), "sku": sku,
                          "sku_qty": sku_qty,
                          "desc": clean_text(r.get("Product Description", "")),
                          "pl_hs": pl_hs, "ref_hs": ref_hs, "ref_duty": duty, "state": state})
        if len(ref_count) < 2:
            continue          # all known SKUs agree on one HS -> the normal automatic correction handles it
        options = [(hs, n, " / ".join(sorted(ref_duty.get(hs, []))))
                   for hs, n in sorted(ref_count.items(), key=lambda kv: (-kv[1], kv[0]))]
        out.append({"gid": f"{fname}|{sheet}|{cell}", "file": fname, "sheet": sheet, "cell": cell,
                    "pl_hs": lines[0]["pl_hs"], "lines": lines, "options": options})
    return out


def merge_option_label(hs: str, n: int, duty: str, pl_hs: str) -> str:
    txt = f"统一写 {hs}　（参照库里 {n} 个 SKU 是这个 HS"
    if duty:
        txt += f"，税率 {duty}"
    txt += "）"
    if hs == pl_hs:
        txt += " · 即箱单当前 HS"
    return txt


MERGE_KEEP_LABEL = "不改这个并格（保持原样 / 我自己手动拆分）"
MERGE_CUSTOM_LABEL = "统一改成 → 我自己填写（在下面的框里输入 HS）"


# ════════════════════════════════════════════════════════════════════════════════
# AUTO SPLIT (自动分格) — cut ONE merged cell into one merged cell per reference HS
# Layout this relies on (both formats: packing list only, and invoice + packing list + contract):
#   every SKU has its own row with its own line No.; description / HS / qty / CTNS / weights /
#   amounts are merged over the SKU rows of one product; the same line Nos exist on every sheet.
# So nothing is inserted and nothing is renumbered: the merged block is cut into sub-blocks,
# the new top cells get the HS of their SKUs and their share of qty / CTNS / weights / amounts
# (by each SKU's own quantity on the packing list). The workbook XML is patched in place.
# ════════════════════════════════════════════════════════════════════════════════

MERGE_SPLIT = "__split__"   # choice value: split the merged cell, one merged cell per reference HS


def merge_split_groups(g: dict) -> list:
    """How auto split would cut a merged cell: [(hs, [line dicts])], in order of first appearance.
    SKUs without a usable reference HS stay with the HS currently in the packing list."""
    order, buckets = [], {}
    for l in sorted(g["lines"], key=lambda x: int(x["row"])):
        hs = l["ref_hs"] if (l["ref_hs"] and not hs_len_abnormal(l["ref_hs"])) else l["pl_hs"]
        if hs not in buckets:
            buckets[hs] = []
            order.append(hs)
        buckets[hs].append(l)
    return [(hs, buckets[hs]) for hs in order]


def merge_split_label(g: dict) -> str:
    parts = merge_split_groups(g)
    txt = " ｜ ".join(f"{hs} × {len(ls)} 个 SKU" for hs, ls in parts)
    return (f"自动分格（不统一 HS）→ 拆成 {len(parts)} 个并格：{txt}　"
            f"· 数量/箱数/重量/金额按每个 SKU 的数量比例拆分，三合一文件三张表同步拆")


class _XlsxPatch:
    """Small in-place editor for an .xlsx: replaces single cells, merged ranges and adds yellow styles.
    Everything it does not touch (other cells, formats, widths, print setup, other sheets) stays byte-identical."""

    def __init__(self, file_bytes: bytes):
        import zipfile, html
        zin = zipfile.ZipFile(io.BytesIO(file_bytes))
        self.infos = zin.infolist()
        self.files = {i.filename: zin.read(i.filename) for i in self.infos}
        wbxml = self.files["xl/workbook.xml"].decode("utf-8")
        rels = self.files["xl/_rels/workbook.xml.rels"].decode("utf-8")
        target_of = {}
        for rm in re.finditer(r"<Relationship\b[^>]*>", rels):
            i = re.search(r'\bId="([^"]+)"', rm.group(0))
            t = re.search(r'\bTarget="([^"]+)"', rm.group(0))
            if i and t:
                target_of[i.group(1)] = t.group(1)
        self.path_of = {}
        for sm in re.finditer(r"<sheet\b[^>]*>", wbxml):
            nm = re.search(r'\bname="([^"]*)"', sm.group(0))
            rid = re.search(r'\br:id="([^"]+)"', sm.group(0))
            if nm and rid and rid.group(1) in target_of:
                t = target_of[rid.group(1)]
                self.path_of[html.unescape(nm.group(1))] = t.lstrip("/") if t.startswith("/") else "xl/" + t
        self.xml = {}
        self.styles = self.files["xl/styles.xml"].decode("utf-8")
        self._fill_id, self._xfs, self._new_xfs, self._yellow = None, None, [], {}
        self.drop_calc_chain = False

    # ── sheet XML ──
    def sheet(self, name):
        if name not in self.xml:
            self.xml[name] = self.files[self.path_of[name]].decode("utf-8")
        return self.xml[name]

    @staticmethod
    def _cell_re(coord):
        return re.compile(r'<c r="' + coord + r'"(?=[\s/>])([^>]*?)(/>|>(.*?)</c>)', re.S)

    def get_cell(self, name, coord):
        """(attributes without r, inner xml or '') of a cell, or None if the cell is not in the XML."""
        m = self._cell_re(coord).search(self.sheet(name))
        if m is None:
            return None
        return m.group(1), (m.group(3) or "")

    def put_cell(self, name, coord, attrs: str, inner: str):
        """Write a whole cell. attrs: everything after r="..." (e.g. ' s="27" t="inlineStr"')."""
        new = f'<c r="{coord}"{attrs}' + (f">{inner}</c>" if inner else "/>")
        xml = self.sheet(name)
        m = self._cell_re(coord).search(xml)
        if m:
            self.xml[name] = xml[:m.start()] + new + xml[m.end():]
            return
        from openpyxl.utils.cell import coordinate_from_string, column_index_from_string
        col, row = coordinate_from_string(coord)
        rm = re.search(r'<row r="' + str(row) + r'"(?=[\s/>])([^>]*?)(/>|>(.*?)</row>)', xml, re.S)
        if rm is None:
            raise RuntimeError(f"row {row} not found in sheet XML")
        body = rm.group(3) or ""
        pos = len(body)
        for cm in re.finditer(r'<c r="([A-Z]+)\d+"', body):        # keep the cells in column order
            if column_index_from_string(cm.group(1)) > column_index_from_string(col):
                pos = cm.start()
                break
        body = body[:pos] + new + body[pos:]
        self.xml[name] = xml[:rm.start()] + f'<row r="{row}"{rm.group(1)}>{body}</row>' + xml[rm.end():]

    def set_merges(self, name, remove: list, add: list):
        xml = self.sheet(name)
        mm = re.search(r'<mergeCells\b[^>]*>(.*?)</mergeCells>', xml, re.S)
        if mm is None:
            raise RuntimeError("no merged cells in sheet XML")
        body = mm.group(1)
        for ref in remove:
            body, n = re.subn(r'<mergeCell ref="' + ref + r'"\s*/>', "", body)
            if n != 1:
                raise RuntimeError(f"merged range {ref} not found in sheet XML")
        body += "".join(f'<mergeCell ref="{ref}"/>' for ref in add)
        cnt = len(re.findall(r"<mergeCell\b", body))
        self.xml[name] = xml[:mm.start()] + f'<mergeCells count="{cnt}">{body}</mergeCells>' + xml[mm.end():]

    # ── styles ──
    def yellow(self, s_idx: int) -> int:
        """Index of a copy of cell style s_idx with a yellow fill (same look as the HS correction)."""
        if self._xfs is None:
            fm = re.search(r'<fills count="(\d+)">(.*?)</fills>', self.styles, re.S)
            self._fill_id = int(fm.group(1))
            new_fill = '<fill><patternFill patternType="solid"><fgColor rgb="FFFFFF00"/><bgColor indexed="64"/></patternFill></fill>'
            self.styles = self.styles.replace(fm.group(0), f'<fills count="{self._fill_id + 1}">{fm.group(2)}{new_fill}</fills>')
            xm = re.search(r'<cellXfs count="(\d+)">(.*?)</cellXfs>', self.styles, re.S)
            self._xfs = re.findall(r"<xf\b[^>]*?(?:/>|>.*?</xf>)", xm.group(2), re.S)
        if s_idx not in self._yellow:
            xf = self._xfs[s_idx]
            head_end = xf.index(">")
            head, rest = xf[:head_end], xf[head_end:]
            head = re.sub(r'\sfillId="\d+"', "", head)
            head = re.sub(r'\sapplyFill="\d+"', "", head)
            head = head.replace("<xf", f'<xf fillId="{self._fill_id}" applyFill="1"', 1)
            if not rest.startswith("/>") and head.endswith("/"):
                head = head[:-1]; rest = "/" + rest
            self._new_xfs.append(head + rest)
            self._yellow[s_idx] = len(self._xfs) + len(self._new_xfs) - 1
        return self._yellow[s_idx]

    def save(self) -> bytes:
        import zipfile
        files = dict(self.files)
        for name, xml in self.xml.items():
            files[self.path_of[name]] = xml.encode("utf-8")
        styles = self.styles
        if self._new_xfs:
            xm = re.search(r'<cellXfs count="(\d+)">(.*?)</cellXfs>', styles, re.S)
            styles = styles.replace(xm.group(0), f'<cellXfs count="{len(self._xfs) + len(self._new_xfs)}">'
                                                 f'{xm.group(2)}{"".join(self._new_xfs)}</cellXfs>')
        files["xl/styles.xml"] = styles.encode("utf-8")
        # values changed -> let Excel recalculate every formula (totals, unit prices) when the file is opened
        wbxml = files["xl/workbook.xml"].decode("utf-8")
        cm = re.search(r"<calcPr\b[^>]*?/?>", wbxml)
        if cm and "fullCalcOnLoad" not in cm.group(0):
            wbxml = wbxml.replace(cm.group(0), cm.group(0).replace("<calcPr", '<calcPr fullCalcOnLoad="1"', 1))
        elif cm is None:
            anchor = "</sheets>" if "</definedNames>" not in wbxml else "</definedNames>"
            wbxml = wbxml.replace(anchor, anchor + '<calcPr fullCalcOnLoad="1"/>', 1)
        files["xl/workbook.xml"] = wbxml.encode("utf-8")
        drop = set()
        if self.drop_calc_chain and "xl/calcChain.xml" in files:     # formula cells moved: Excel rebuilds the chain
            drop.add("xl/calcChain.xml")
            rels = files["xl/_rels/workbook.xml.rels"].decode("utf-8")
            rels = re.sub(r'<Relationship\b[^>]*Target="[^"]*calcChain\.xml"[^>]*/>', "", rels)
            files["xl/_rels/workbook.xml.rels"] = rels.encode("utf-8")
            ct = files["[Content_Types].xml"].decode("utf-8")
            ct = re.sub(r'<Override\b[^>]*PartName="/xl/calcChain\.xml"[^>]*/>', "", ct)
            files["[Content_Types].xml"] = ct.encode("utf-8")
        out = io.BytesIO()
        with zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED) as zout:
            for item in self.infos:
                if item.filename not in drop:
                    zout.writestr(item, files[item.filename])
        return out.getvalue()


def _split_num_text(v) -> str:
    if isinstance(v, float) and v.is_integer():
        v = int(v)
    return repr(v) if isinstance(v, float) else str(v)


def _decimals(v) -> int:
    s = f"{float(v):.6f}".rstrip("0")
    return len(s.split(".")[1]) if "." in s else 0


def _split_by_share(total, weights: list, decimals: int) -> list:
    """total cut in proportion to weights, rounded; the last part takes the rounding rest so the sum is exact."""
    W = float(sum(weights))
    parts = [round(total * w / W, decimals) for w in weights[:-1]]
    parts.append(round(total - sum(parts), decimals))
    if decimals == 0:
        parts = [int(p) for p in parts]
    return parts


def _split_int_by_share(total: int, weights: list) -> list:
    """Whole numbers (cartons) in proportion to weights, largest remainder, sum stays exact."""
    W = float(sum(weights))
    raw = [total * w / W for w in weights]
    out = [int(x) for x in raw]
    for i in sorted(range(len(raw)), key=lambda i: -(raw[i] - out[i]))[:total - sum(out)]:
        out[i] += 1
    return out


def _translate_formula(f_xml: str, src: str, dst: str) -> str:
    """Formula text of an XML <f> element moved from cell src to cell dst."""
    import html
    from openpyxl.formula.translate import Translator
    from xml.sax.saxutils import escape as _esc
    return _esc(Translator("=" + html.unescape(f_xml), origin=src).translate_formula(dst)[1:])


def _plan_sheet_split(ws, patch, sheet, rows, field_of_col, no_col, sub_sizes, perm, sub_hs, sub_qty, total_qty,
                      collect=None):
    """Write the split of one merged block on one sheet into `patch`.
    rows: the block's Excel rows (contiguous, top to bottom); perm[k] = which old row offset goes to new offset k;
    sub_sizes / sub_hs / sub_qty: per new merged cell. Returns [(cell, old, new)] for the report.
    Raises RuntimeError (nothing is written by the caller) when the block does not have the expected shape."""
    from openpyxl.utils import get_column_letter, column_index_from_string
    from xml.sax.saxutils import escape as _esc
    R0, R1, n = rows[0], rows[-1], len(rows)
    no_idx = column_index_from_string(no_col)

    # merged ranges of this block: one per column, exactly over the block's rows
    block_merges, mcols = [], set()
    for mr in ws.merged_cells.ranges:
        if mr.max_row < R0 or mr.min_row > R1:
            continue
        if mr.min_row == R0 and mr.max_row == R1 and mr.min_col == mr.max_col:
            block_merges.append(mr)
            mcols.add(mr.min_col)
        else:
            raise RuntimeError(f"{sheet}!{mr.coord}: 这个并格里还有形状不一样的合并单元格，不能自动拆")
    if no_idx in mcols:
        raise RuntimeError(f"{sheet}: 行号 No. 也被合并了，和预期的格式不一样")
    if not any(field_of_col.get(c) == "hs" for c in mcols):
        raise RuntimeError(f"{sheet}: HS 列不是这个并格的合并单元格")

    changes = []
    starts = [R0 + sum(sub_sizes[:k]) for k in range(len(sub_sizes))]

    # 1) SKU rows whose HS groups are not next to each other: move their own (unmerged) cells, line No. stays
    if perm != list(range(n)):
        patch.drop_calc_chain = True
        own_cols = [c for c in range(1, ws.max_column + 1) if c not in mcols and c != no_idx]
        saved = {}
        for k in range(n):
            for c in own_cols:
                saved[(k, c)] = patch.get_cell(sheet, f"{get_column_letter(c)}{rows[k]}")
        for k in range(n):
            src_k = perm[k]
            if src_k == k:
                continue
            for c in own_cols:
                L = get_column_letter(c)
                src = saved[(src_k, c)]
                dst_coord, src_coord = f"{L}{rows[k]}", f"{L}{rows[src_k]}"
                if src is None:
                    dst = saved[(k, c)]
                    if dst is not None:          # keep the cell's format, empty it
                        sm = re.search(r'\ss="\d+"', dst[0])
                        patch.put_cell(sheet, dst_coord, sm.group(0) if sm else "", "")
                    continue
                attrs, inner = src
                if 't="shared"' in inner:
                    raise RuntimeError(f"{sheet}!{src_coord}: 共享公式，不能自动移动")
                inner = re.sub(r"<f>(.*?)</f>", lambda m: f"<f>{_translate_formula(m.group(1), src_coord, dst_coord)}</f>",
                               inner, flags=re.S)
                inner = re.sub(r"<v>.*?</v>", "", inner, flags=re.S) if "<f>" in inner else inner
                patch.put_cell(sheet, dst_coord, attrs, inner)

    # 2) the merged columns: new merged ranges + the values of every new top cell
    for mr in block_merges:
        c = mr.min_col
        L = get_column_letter(c)
        field = field_of_col.get(c, "")
        top_coord = f"{L}{R0}"
        orig = ws.cell(R0, c).value
        raw = patch.get_cell(sheet, top_coord)
        if raw is None:
            raise RuntimeError(f"{sheet}!{top_coord}: 单元格不在文件里")
        sm = re.search(r'\ss="(\d+)"', raw[0])
        s_idx = int(sm.group(1)) if sm else 0
        is_formula = isinstance(orig, str) and orig.startswith("=")
        num = None
        if not is_formula and field not in ("hs", "desc", "no", "sku"):
            if isinstance(orig, (int, float)) and not isinstance(orig, bool):
                num = float(orig)
            elif isinstance(orig, str) and re.fullmatch(r"\s*-?\d+(\.\d+)?\s*", orig):
                num = float(orig)

        if field == "hs":
            old = clean_hs(orig)
            vals = [("str", h, h != old) for h in sub_hs]
        elif is_formula:
            vals = [("formula", k, False) for k in range(len(sub_sizes))]
        elif num is not None and field == "qty":
            if abs(num - total_qty) > 1e-6:
                raise RuntimeError(f"{sheet}!{top_coord}: 并格数量 {orig} 和每个 SKU 的数量合计 {total_qty:g} 对不上")
            vals = [("num", q, True) for q in sub_qty]
        elif num is not None and field == "ctns":
            if abs(num - total_qty) < 1e-6:
                parts = list(sub_qty)                      # 1 SKU piece = 1 carton
            elif float(num).is_integer():
                parts = _split_int_by_share(int(num), sub_qty)
            else:
                parts = _split_by_share(num, sub_qty, _decimals(num))
            vals = [("num", p, True) for p in parts]
        elif num is not None and field == "unit":
            vals = [("num", orig, False) for _ in sub_sizes]    # same unit price on every part
        elif num is not None:                                    # total, G.W., N.W., CBM and other numbers
            d = {"total": 2, "gw": min(max(_decimals(num), 2), 3), "nw": min(max(_decimals(num), 2), 3),
                 "cbm": min(max(_decimals(num), 3), 4)}.get(field, _decimals(num))
            parts = _split_by_share(num, sub_qty, d)
            if any(p < 0 for p in parts):
                raise RuntimeError(f"{sheet}!{top_coord}: 按比例拆出负数，停止")
            vals = [("num", p, True) for p in parts]
        else:                                                    # description, origin, other text: same on every part
            vals = [("copy", None, False) for _ in sub_sizes]

        new_refs = []
        for k, (kind, v, yellow) in enumerate(vals):
            s0, z = starts[k], sub_sizes[k]
            if collect is not None and kind in ("str", "num"):
                collect.append((sheet, k, field, v))
            if z > 1:
                new_refs.append(f"{L}{s0}:{L}{s0 + z - 1}")
            coord = f"{L}{s0}"
            s_new = patch.yellow(s_idx) if yellow else s_idx
            if kind == "str":
                patch.put_cell(sheet, coord, f' s="{s_new}" t="inlineStr"', f"<is><t>{_esc(str(v))}</t></is>")
                changes.append((f"{sheet}!{coord}", clean_hs(orig), str(v)))
            elif kind == "num":
                patch.put_cell(sheet, coord, f' s="{s_new}"', f"<v>{_split_num_text(v)}</v>")
                if field in ("qty", "ctns", "gw", "nw", "cbm", "total"):
                    changes.append((f"{sheet}!{coord}", _split_num_text(orig) if k == 0 else "", _split_num_text(v)))
            elif kind == "formula":
                if k == 0:
                    continue                                     # the top formula stays where it is
                f = re.search(r"<f>(.*?)</f>", raw[1], re.S)
                if f is None:
                    raise RuntimeError(f"{sheet}!{top_coord}: 共享公式，不能自动拆")
                patch.put_cell(sheet, coord, f' s="{s_new}"', f"<f>{_translate_formula(f.group(1), top_coord, coord)}</f>")
            else:
                if k == 0:
                    continue
                attrs = re.sub(r'\ss="\d+"', "", raw[0])
                patch.put_cell(sheet, coord, f' s="{s_new}"{attrs}', raw[1])
        patch.set_merges(sheet, [mr.coord], new_refs)
    return changes


def apply_merge_splits(file_bytes: bytes, groups: list, collect=None):
    """Auto split (自动分格) of the chosen merged HS cells of ONE file, on the packing list and, in a
    three-in-one workbook, on the invoice and contract as well (same line Nos).
    groups: conflict-group dicts (from find_merged_hs_conflicts) the user chose to split.
    A merged cell is split on every sheet or on none: if any sheet does not line up, that cell is left alone.
    Returns (new_bytes, applied [(cell, old, new, n)], skipped [(where, why)], row_hs {(sheet, pl row): hs})."""
    import openpyxl
    from openpyxl.utils import column_index_from_string, get_column_letter
    wb = openpyxl.load_workbook(io.BytesIO(file_bytes))
    applied, skipped, row_hs = [], [], {}
    good_bytes = file_bytes

    def _norm(x):
        return re.sub(r"\s+", " ", str(x or "")).strip().lower()

    for g in groups:
        where = f"{g['sheet']}!{g['cell']}"
        try:
            patch = _XlsxPatch(good_bytes)
            ws = wb[g["sheet"]]
            mr = next((m for m in ws.merged_cells.ranges if g["cell"] in m), None)
            if mr is None:
                raise RuntimeError("HS 单元格不是合并单元格（空白向下共用的格式不能自动拆）")
            rows = list(range(mr.min_row, mr.max_row + 1))
            if sorted(int(l["row"]) for l in g["lines"]) != rows:
                raise RuntimeError("并格的行和箱单解析出来的 SKU 行对不上")
            tbl = _find_doc_table(ws)
            if tbl is None:
                raise RuntimeError("找不到箱单表头（No. / Description / HS）")

            def fields(sheet_ws, header_row):
                return {c: _cc_classify(sheet_ws.cell(header_row, c).value) for c in range(1, sheet_ws.max_column + 1)}

            # each SKU's own quantity: the number right of the SKU cell (column without header on the packing list)
            line_of_row = {int(l["row"]): l for l in g["lines"]}
            sku_col = None
            for r in rows:
                sku = line_of_row[r]["sku"].strip().upper()
                if sku:
                    sku_col = next((c for c in range(1, ws.max_column + 1)
                                    if str(ws.cell(r, c).value or "").strip().upper() == sku), None)
                    break
            if sku_col is None:
                raise RuntimeError("找不到 SKU 列")
            qty = {}
            for r in rows:
                v = ws.cell(r, sku_col + 1).value
                try:
                    qty[r] = float(v)
                except Exception:
                    raise RuntimeError(f"第 {r} 行找不到这个 SKU 自己的数量（SKU 右边一格），无法按比例拆")
            total_qty = sum(qty.values())
            if total_qty <= 0:
                raise RuntimeError("SKU 数量合计为 0，无法按比例拆")

            parts = merge_split_groups(g)
            new_order = [int(l["row"]) for _, ls in parts for l in ls]          # old rows, in their new order
            perm = [rows.index(r) for r in new_order]
            sub_sizes = [len(ls) for _, ls in parts]
            sub_hs = [hs for hs, _ in parts]
            sub_qty = [sum(qty[int(l["row"])] for l in ls) for _, ls in parts]
            sub_qty = [int(q) if float(q).is_integer() else q for q in sub_qty]

            # line Nos of the block (they stay where they are) -> same lines on the other sheets
            nos = []
            for r in rows:
                try:
                    nos.append(int(float(str(ws[f"{tbl['no_col']}{r}"].value).strip())))
                except Exception:
                    raise RuntimeError(f"第 {r} 行没有行号 No.")
            pl_desc = _norm(_merged_top_value(ws, f"{tbl['desc_col']}{rows[0]}"))

            changes = _plan_sheet_split(ws, patch, g["sheet"], rows, fields(ws, tbl["header_row"]), tbl["no_col"],
                                        sub_sizes, perm, sub_hs, sub_qty, total_qty, collect)
            others = []
            for name in wb.sheetnames:
                if name == g["sheet"]:
                    continue
                ows = wb[name]
                otbl = _find_doc_table(ows)
                if otbl is None:
                    continue                                    # not an invoice / contract sheet
                by_no = _line_rows(ows, otbl)
                orows = [by_no.get(n) for n in nos]
                if None in orows:
                    raise RuntimeError(f"「{name}」里找不到行号 {nos[orows.index(None)]}")
                if orows != list(range(orows[0], orows[0] + len(orows))):
                    raise RuntimeError(f"「{name}」里行号 {nos[0]}–{nos[-1]} 不是连续的行")
                if _norm(_merged_top_value(ows, f"{otbl['desc_col']}{orows[0]}")) != pl_desc:
                    raise RuntimeError(f"「{name}」行号 {nos[0]} 的描述和箱单不一样")
                changes += _plan_sheet_split(ows, patch, name, orows, fields(ows, otbl["header_row"]), otbl["no_col"],
                                             sub_sizes, perm, sub_hs, sub_qty, total_qty, collect)
                others.append(name)
            good_bytes = patch.save()                           # this merged cell is done on every sheet
        except Exception as e:
            skipped.append((where, f"自动分格没有做（这个并格保持原样）：{e}"))
            continue
        summary = " ｜ ".join(f"{h} × {z} 行" for h, z in zip(sub_hs, sub_sizes))
        applied.append((where, g["pl_hs"], f"自动分格 → {summary}"
                        + (f"（{'、'.join(others)} 同步拆分）" if others else "（只有箱单）"), len(g["lines"])))
        applied += [(c, o or "—", n, 0) for c, o, n in changes if o != n]
        k = 0
        for size, hs in zip(sub_sizes, sub_hs):
            for r in rows[k:k + size]:
                row_hs[(g["sheet"], r)] = hs
            k += size
    return good_bytes, applied, skipped, row_hs


@st.cache_data(show_spinner=False, max_entries=500)
def merge_split_preview(file_bytes: bytes, group_json: str):
    """Dry run of auto split for ONE merged cell -> (DataFrame: one row per new merged cell per sheet, error text)."""
    g = json.loads(group_json)
    collect = []
    _b, applied, skipped, _r = apply_merge_splits(file_bytes, [g], collect)
    if skipped:
        return pd.DataFrame(), skipped[0][1]
    names = {"hs": "HS", "qty": "数量", "ctns": "箱数", "gw": "毛重 G.W.", "nw": "净重 N.W.", "cbm": "体积",
             "total": "金额", "unit": "单价"}
    parts = merge_split_groups(g)
    rows = {}
    for sheet, k, field, v in collect:
        d = rows.setdefault((sheet, k), {"工作表": sheet, "新并格": k + 1,
                                         "SKU": "、".join(f"{l['sku']}（{l.get('sku_qty', '')}）" for l in parts[k][1])})
        d[names.get(field, field or "其它")] = v
    order = {g["sheet"]: 0}
    df = pd.DataFrame(sorted(rows.values(), key=lambda d: (order.get(d["工作表"], 1), d["工作表"], d["新并格"])))
    cols = [c for c in ("工作表", "新并格", "HS", "SKU", "数量", "箱数", "毛重 G.W.", "净重 N.W.", "体积", "金额", "单价")
            if c in df.columns] + [c for c in df.columns if c not in ("工作表", "新并格", "HS", "SKU", "数量", "箱数",
                                                                       "毛重 G.W.", "净重 N.W.", "体积", "金额", "单价")]
    return df[cols].astype(object).where(df[cols].notna(), ""), ""


def apply_merge_splits_json(file_bytes: bytes, groups_json: str):
    return apply_merge_splits(file_bytes, json.loads(groups_json))


def _show_parsed_preview(document_df: pd.DataFrame):
    with st.expander("📄 Preview parsed packing list lines"):
        st.dataframe(document_df, use_container_width=True, hide_index=True)


def render_check_summary(check_df: pd.DataFrame, doc_files, key: str, pdf_prefix: str = "RiskReport"):
    """Counts + PDF download of one check result (the short 'conclusion' part, shown at the top)."""
    n = lambda sev: int((check_df["Severity"] == sev).sum())
    col_r, col_y, col_o, col_h = st.columns(4)
    col_r.error(f"🔴 RED: {n('RED')} line(s)")
    col_y.warning(f"🟡 YELLOW: {n('YELLOW')} line(s)")
    col_o.info(f"🟠 ORANGE: {n('ORANGE')} line(s)")
    col_h.warning(f"⚠️ HS 位数异常: {n('HSLEN')} line(s)")
    st.download_button(
        label="⬇️ Download PDF Report",
        data=build_pdf_cached(check_df, ", ".join([f.name for f in doc_files])),
        file_name=f"{pdf_prefix}_{datetime.now().strftime('%Y%m%d_%H%M')}.pdf",
        mime="application/pdf",
        key=f"dl_pdf_{key}",
    )


def render_check_cards(check_df: pd.DataFrame):
    """The side-by-side comparison cards of one check result (the detail part, shown at the bottom)."""
    def render_cards(df, color):
        border, bg, icon = {"red":    ("#c0392b", "#fff5f5", "🔴"),
                            "yellow": ("#b7770d", "#fffdf0", "🟡"),
                            "purple": ("#6c3483", "#f9f0ff", "⚠️")}.get(color, ("#d35400", "#fff8f0", "🟠"))
        st.markdown("".join(build_card_html(row, border, bg, icon) for _, row in df.iterrows()),
                    unsafe_allow_html=True)

    for sev, color, title in (
            ("RED",    "red",    "#### 🔴 Action Required — Confirmed Mismatches"),
            ("YELLOW", "yellow", "#### 🟡 Pending Review — Awaiting Customs Confirmation"),
            ("ORANGE", "orange", "#### 🟠 Log & Monitor — Unprocessed SKUs"),
            ("HSLEN",  "purple", "#### ⚠️ HS 位数异常 — Reference HS is not a 10-digit code")):
        sub = check_df[check_df["Severity"] == sev]
        if len(sub) > 0:
            st.markdown(title)
            render_cards(sub, color)


def render_merge_form(conflict_groups: list, merge_msgs: dict, file_bytes: dict = None):
    """Step 2 UI. Every merged HS cell has its own radio (+ a free-text HS box) and its own confirm button;
    a confirmed cell disappears from the list (it moves to the 'confirmed' list, where it can be undone).
    A second button confirms every cell that already has a choice in one go.
    Returns (choices {gid: HS or MERGE_KEEP}, ready) — ready only when every merged cell is confirmed."""
    dec = st.session_state.setdefault("merge_decisions", {})        # group key -> chosen HS / MERGE_KEEP

    def gkey(g):        # the options are part of the key: if the reference data changed, the old answer is void
        return g["gid"] + "|" + hashlib.md5(json.dumps(g["options"]).encode("utf-8")).hexdigest()[:6]

    def wkey(prefix, g):
        return f"{prefix}_{hashlib.md5(gkey(g).encode('utf-8')).hexdigest()[:10]}"

    pending = [g for g in conflict_groups if gkey(g) not in dec]
    decided = [g for g in conflict_groups if gkey(g) in dec]

    st.markdown("### 🧩 并格 HS 选择 / Merged-cell HS")
    for _msg in st.session_state.pop("_merge_flash", []):
        st.error(_msg)
    st.warning(f"共 **{len(conflict_groups)}** 个并格：同一个 HS 单元格下的 SKU，在参照数据库里的 HS **不一样**，自动改会互相打架。"
               f"为每个并格选一个处理方式：**自动分格**（按参照库 HS 拆成几个并格，各写各的 HS），或整格**统一写成一个 HS**，"
               f"然后点它下面的确认键，确认后这一项就会消失。"
               f"**还剩 {len(pending)} 个待确认。**  🔒 只改这次上传的单据文件，**不会修改参照数据库**。")

    if pending:
        clicked, picks, customs = {}, {}, {}
        _labels_of = {gkey(g): {merge_option_label(hs, n, duty, g["pl_hs"]): hs for hs, n, duty in g["options"]} for g in pending}
        with st.form("merge_hs_form"):
            with st.container(height=min(720, 660 * len(pending))):      # scroll window; the buttons stay in reach
                for g in pending:
                    gi = conflict_groups.index(g) + 1
                    with st.container(border=True):
                        st.markdown(f"**{gi}. 📄 {g['file']}** · 工作表 `{g['sheet']}` · HS 单元格 `{g['cell']}` · "
                                    f"箱单当前 HS **{g['pl_hs']}** · 共用此格的 {len(g['lines'])} 行")
                        st.dataframe(pd.DataFrame({
                            "Excel 行":       [l["row"] for l in g["lines"]],
                            "SKU":            [l["sku"] for l in g["lines"]],
                            "该 SKU 数量":     [l.get("sku_qty", "") for l in g["lines"]],
                            "箱单描述":        [l["desc"] for l in g["lines"]],
                            "箱单 HS (当前)":  [l["pl_hs"] for l in g["lines"]],
                            "参照库 HS":       [l["ref_hs"] for l in g["lines"]],
                            "参照税率":        [l["ref_duty"] for l in g["lines"]],
                            "对比":            [l["state"] for l in g["lines"]],
                        }), hide_index=True, use_container_width=True)
                        if file_bytes and g["file"] in file_bytes:
                            _pv, _err = merge_split_preview(
                                file_bytes[g["file"]],
                                json.dumps({k: g[k] for k in ("gid", "file", "sheet", "cell", "pl_hs", "lines")}, default=str))
                            if _err:
                                st.caption(f"⚠️ 这个并格不能自动分格：{_err}")
                            else:
                                st.caption("如果选「自动分格」，拆完后是这样（括号里是每个 SKU 的数量；金额、重量按数量比例拆）：")
                                st.dataframe(_pv, hide_index=True, use_container_width=True)
                        picks[gkey(g)] = st.radio(
                            "这个并格的 HS 怎么处理？",
                            [merge_split_label(g)] + list(_labels_of[gkey(g)]) + [MERGE_CUSTOM_LABEL, MERGE_KEEP_LABEL],
                            index=None,
                            key=wkey("mergepick", g))
                        customs[gkey(g)] = st.text_input(
                            "自定义 HS（只在选了「统一改成 → 我自己填写」时使用）", key=wkey("mergecustom", g),
                            placeholder="例如 7308300000（10 位数字）")
                        clicked[gkey(g)] = st.form_submit_button("✅ 确认这个并格", key=wkey("mergeok", g))
            _all = st.form_submit_button("✅ 确认上面所有已经选好的并格", type="primary", use_container_width=True)

        targets = [g for g in pending if clicked[gkey(g)]] or (pending if _all else [])
        if targets:
            flash, saved = [], 0
            for g in targets:
                gi, pick = conflict_groups.index(g) + 1, picks[gkey(g)]
                if pick is None:
                    if not _all:                       # 'confirm all' silently skips the ones without a choice
                        flash.append(f"第 {gi} 个并格还没有选择。")
                    continue
                if pick == MERGE_KEEP_LABEL:
                    dec[gkey(g)] = MERGE_KEEP
                elif pick == merge_split_label(g):
                    dec[gkey(g)] = MERGE_SPLIT
                elif pick == MERGE_CUSTOM_LABEL:
                    hs = clean_hs(customs[gkey(g)])
                    if not (hs.isdigit() and len(hs) == HS_EXPECTED_LEN):
                        flash.append(f"第 {gi} 个并格：自定义 HS「{customs[gkey(g)]}」不是 {HS_EXPECTED_LEN} 位数字，没有确认。")
                        continue
                    dec[gkey(g)] = hs
                else:
                    dec[gkey(g)] = _labels_of[gkey(g)][pick]
                saved += 1
            if _all and not saved and not flash:
                flash.append("还没有选好任何一个并格。")
            if flash:
                st.session_state["_merge_flash"] = flash
            st.rerun()

    if decided:
        with st.expander(f"✅ 已确认的并格（{len(decided)} 个）— 点开可以撤销重选", expanded=False):
            for g in decided:
                ch = dec[gkey(g)]
                c1, c2 = st.columns([5, 1])
                c1.markdown(f"**{conflict_groups.index(g) + 1}.** {g['file']} · `{g['cell']}` → "
                            + ("**不改，保持原样**" if ch == MERGE_KEEP
                               else "**自动分格**：" + " ｜ ".join(f"{h} × {len(ls)} 个 SKU" for h, ls in merge_split_groups(g))
                               if ch == MERGE_SPLIT else f"统一写 **{ch}**"))
                if c2.button("↩️ 撤销", key=wkey("mergeundo", g)):
                    dec.pop(gkey(g), None)
                    st.rerun()

    if not pending:
        st.success("✅ 所有并格都已确认，结果和下载见下方。")
        return {g["gid"]: dec[gkey(g)] for g in conflict_groups}, True
    for g in conflict_groups:
        for l in g["lines"]:
            merge_msgs[(g["file"], int(l["row"]))] = "并格 HS 待你在 Step 2 选择，尚未修改"
    return {}, False


# ════════════════════════════════════════════════════════════════════════════════
# EMPTY-CELL CHECK  (every sheet of every uploaded file, every product column)
# ════════════════════════════════════════════════════════════════════════════════

# field key -> label shown in the reminder (order = display order)
_CC_LABELS = {
    "no": "行号 No.", "sku": "SKU", "desc": "产品描述 Description", "hs": "HS",
    "origin": "原产国 Origin", "qty": "数量 Qty", "ctns": "箱数 CTNS",
    "gw": "毛重 GW", "nw": "净重 NW", "cbm": "体积 CBM",
    "unit": "单价 Unit price", "total": "总价 Total",
}


def _cc_classify(header) -> str:
    """Which product field a table-header cell stands for ('' = not a product column)."""
    if not isinstance(header, str):
        return ""
    t = re.sub(r"\s+", "", header).lower()
    if not t:
        return ""
    if re.fullmatch(r"(no\.?|序号|itemno\.?|line)", t):                      return "no"
    if t.startswith("sku"):                                                  return "sku"
    if "total" in t and re.search(r"value|price|amount|usd|eur", t) or t in ("amount", "总价", "金额"):
        return "total"
    if ("unit" in t and re.search(r"value|price", t)) or "单价" in t:         return "unit"
    if "desc" in t or "英文申报名称" in t or "品名" in t or "productname" in t: return "desc"
    if re.match(r"(hs|hts)\b|hscode|海关编码|commodity|出口hs", t):          return "hs"
    if "origin" in t or "原产" in t:                                         return "origin"
    if re.match(r"g\.?w\b|gross|毛重", t):                                   return "gw"
    if re.match(r"n\.?w\b|net|净重", t):                                     return "nw"
    if re.match(r"cbm|volume|体积|m3|m³", t):                                return "cbm"
    if re.match(r"(ctns?|cartons?|packages?|箱数|件数)", t):                  return "ctns"
    if re.match(r"(qty|quantity|pcs|pieces|数量)", t):                       return "qty"
    return ""


def _cc_is_empty(v) -> bool:
    return v is None or str(v).strip().lower() in ("", "nan", "none")


def _cc_check_sheet(ws):
    """Scan one sheet. Returns (rows, line_count) or None when it has no product table.
    rows = [{'row', 'line', 'desc', 'missing': [(field, cell address), ...]}]"""
    from openpyxl.utils import get_column_letter

    # merged cell -> the top-left cell that really holds the value
    top_of = {}
    for mr in ws.merged_cells.ranges:
        tl = mr.start_cell.coordinate
        for r in range(mr.min_row, mr.max_row + 1):
            for c in range(mr.min_col, mr.max_col + 1):
                top_of[(r, c)] = tl

    def cell_value(r, c):
        tl = top_of.get((r, c))
        return ws[tl].value if tl else ws.cell(r, c).value

    def cell_addr(r, c):
        return top_of.get((r, c)) or f"{get_column_letter(c)}{r}"

    # 1) header row: needs a description column and an HS column plus at least one more field
    header_row, cols = None, {}
    for r in range(1, min(ws.max_row, 40) + 1):
        found = {}
        for c in range(1, ws.max_column + 1):
            f = _cc_classify(cell_value(r, c))
            if f and f not in found:
                found[f] = c
        if "desc" in found and "hs" in found and len(found) >= 3:
            header_row, cols = r, found
            break
    if header_row is None:
        return None

    # 2) table body: down to the 'total' row, or the last numbered line
    last_row = ws.max_row
    for r in range(header_row + 1, ws.max_row + 1):
        texts = [str(cell_value(r, c)).strip().lower() for c in range(1, ws.max_column + 1)
                 if isinstance(cell_value(r, c), str)]
        if any(re.match(r"(grand\s*)?total\b|合计|总计", s) and len(s) < 30 for s in texts):
            last_row = r - 1
            break

    def line_no(r):
        if "no" not in cols:
            return None
        try:
            return int(float(str(cell_value(r, cols["no"])).strip()))
        except Exception:
            return None

    if "no" in cols:
        numbered = [r for r in range(header_row + 1, last_row + 1) if line_no(r) is not None]
        if numbered:
            last_row = numbered[-1]

    # 3) packing lists often carry the SKU in a column without a header, right of the table
    if "sku" not in cols and ({"gw", "nw", "ctns"} & set(cols)):
        for c in range(max(cols.values()) + 1, ws.max_column + 1):
            vals = [str(cell_value(r, c)).strip() for r in range(header_row + 1, last_row + 1)
                    if not _cc_is_empty(cell_value(r, c))]
            looks = [v for v in vals if len(v) >= 8 and re.search(r"[A-Za-z]", v) and re.search(r"\d", v)]
            if vals and len(looks) >= 0.8 * len(vals):
                cols["sku"] = c
                break

    # 4) line by line
    rows, n_lines, linemap = [], 0, {}
    order = [f for f in _CC_LABELS if f in cols]
    for r in range(header_row + 1, last_row + 1):
        vals = {f: cell_value(r, cols[f]) for f in order}
        if str(vals.get("no", "")).strip().lower() in ("no", "no.", "序号"):   # repeated header
            continue
        if all(_cc_is_empty(v) for v in vals.values()):
            continue                                                         # spacer row
        n_lines += 1
        linemap[r] = line_no(r)
        missing = [(f, cell_addr(r, cols[f])) for f in order if _cc_is_empty(vals[f])]
        if missing:
            d = vals.get("desc")
            rows.append({"row": r, "line": line_no(r),
                         "desc": "" if _cc_is_empty(d) else str(d).strip(), "missing": missing})
    return rows, n_lines, linemap


@st.cache_data(show_spinner=False)
def check_empty_cells(file_bytes: bytes, filename: str):
    """Empty-cell check of one uploaded workbook — every sheet that holds a product table
    (a three-in-one file: invoice, packing list and contract are all checked).
    Merged cells are judged by the merged block's top-left value.
    Returns (issues_df, sheet_line_counts {sheet: lines}, errors [text],
             linemaps {sheet: {excel row: line No.}})."""
    import openpyxl
    issues, counts, errors, linemaps = [], {}, [], {}
    try:
        wb = openpyxl.load_workbook(io.BytesIO(file_bytes))
    except Exception as e:
        return pd.DataFrame(), {}, [f"{filename}: cannot open for the empty-cell check ({e})"], {}
    for ws in wb.worksheets:
        try:
            res = _cc_check_sheet(ws)
        except Exception as e:
            errors.append(f"{filename} / {ws.title}: check failed ({e})")
            continue
        if res is None:
            continue
        rows, n_lines, lm = res
        counts[ws.title] = n_lines
        linemaps[ws.title] = {r: n for r, n in lm.items() if n is not None}
        for it in rows:
            issues.append({
                "File":        filename,
                "Sheet":       ws.title,
                "Excel row":   it["row"],
                "Line No":     "" if it["line"] is None else it["line"],
                "Description": it["desc"],
                "Empty":       "、".join(_CC_LABELS[f] for f, _ in it["missing"]),
                "Cells":       ", ".join(a for _, a in it["missing"]),
            })
    return pd.DataFrame(issues), counts, errors, linemaps


def hs_status_for_empty_row(fname, sheet, row, line, pl_sheet, linemaps, doc_idx, lookup, check_idx, fixed, ref_empty,
                            merge_msgs=None):
    """Why the HS of a line was (not) changed — shown next to its empty cells.
    merge_msgs: {(file, packing-list row): text} for lines inside a merged HS cell with conflicting reference HS."""
    if ref_empty:
        return "参照数据库为空，未核对 HS"
    if not pl_sheet:
        return "—"
    if sheet == pl_sheet:
        pl_row = row
    else:                                   # invoice / contract: find the same line No. on the packing list
        inv = {n: r for r, n in reversed(list(linemaps.get(pl_sheet, {}).items()))}
        pl_row = inv.get(line) if line != "" else None
    if pl_row is None:
        return "箱单里找不到对应行号，未核对 HS"
    if merge_msgs and (fname, pl_row) in merge_msgs:
        return merge_msgs[(fname, pl_row)]
    d = doc_idx.get((fname, pl_row))
    if d is None:
        return "该行未被解析（描述或 HS 为空），未核对 HS"
    sku = clean_text(d.get("SKU Number", "")).upper()
    if not sku:
        return "箱单该行无 SKU，未核对 HS"
    if sku not in lookup:
        return "参照数据库里无此 SKU（无信息，HS 未改）"
    if (fname, pl_row) in fixed:
        return "HS 已按参照数据库修改"
    c = check_idx.get((fname, pl_row))
    if c is None:
        return "HS 与参照数据库一致，无需修改"
    if c["Severity"] == "HSLEN":
        return "参照库里此 SKU 的 HS 位数异常，HS 未改"
    if c["Cmp HS"] == "diff":
        return "HS 与参照不同，但未修改（未勾选或无法自动改）"
    if c["Cmp HS"] == "na":
        return "参照库有此 SKU，但无 HS 信息，HS 未改"
    return "HS 与参照数据库一致，无需修改（仅描述有差异）"


def render_empty_cell_alert(results: list):
    """results = [(filename, issues_df, sheet_line_counts, errors)] → one reminder block."""
    total_cells = sum(int(df["Cells"].str.count(",").add(1).sum()) for _, df, _, _ in results if len(df))
    total_rows  = sum(len(df) for _, df, _, _ in results)
    bad_files   = [n for n, df, _, _ in results if len(df)]

    count_notes = []
    for fname, _df, counts, _e in results:
        if len(set(counts.values())) > 1:
            count_notes.append(f"**{fname}** — 各表产品行数不一致: "
                               + "，".join(f"{s} {n} 行" for s, n in counts.items()))
    errs = [e for _, _, _, e_list in results for e in e_list]
    errs += [f"{n}: 未识别到产品表格（表头需含描述和 HS 列），此文件未做空格检查"
             for n, _df, cnt, e_list in results if not cnt and not e_list]

    st.markdown("#### 🔍 Empty-cell check / 空格检查")
    st.caption("检查的是 HS 修改覆盖之后的文件（与下载的文件一致）；没有被修改的文件按原文件检查。")
    if not total_rows:
        st.success(f"✅ {len(results)} 个文件的所有表、所有产品行（行号、描述、HS、数量、箱数、GW、NW、SKU、价值…）均无空格。")
    else:
        st.warning(f"⚠️ 发现 **{total_cells}** 个空格，分布在 **{total_rows}** 行 / {len(bad_files)} 个文件 — 请先补全再清关。")
        for fname, df, counts, _e in results:
            if not len(df):
                continue
            with st.expander(f"📄 {fname} — {len(df)} 行有空格", expanded=True):
                st.dataframe(df.drop(columns=["File"]), use_container_width=True, hide_index=True)
    for note in count_notes:
        st.warning("📏 " + note)
    for e in errs:
        st.caption("ℹ️ " + e)


def _empty_cell_notes(results: list) -> list:
    """Table-structure remarks of the empty-cell check: [(file, remark)]."""
    out = []
    for fname, _df, counts, errs in results:
        for e in errs:
            out.append((fname, e))
        if not counts and not errs:
            out.append((fname, "未识别到产品表格（表头需含描述和 HS 列），此文件未做空格检查"))
        if len(set(counts.values())) > 1:
            out.append((fname, "各表产品行数不一致: " + "，".join(f"{sh} {n} 行" for sh, n in counts.items())))
    return out


def build_check_report_xlsx(check_df, empty_results, conflict_groups, merge_pick, check_eff, skipped) -> bytes:
    """ONE Excel with every problem the checks found, one sheet per reason (+ a summary sheet).
    skipped: [(file, cell, why)] — HS cells that could not be changed automatically."""
    from openpyxl.styles import Font, PatternFill, Alignment
    from openpyxl.utils import get_column_letter

    RISK_COLS = [("File Name", "文件 File"), ("Sheet", "工作表"), ("HS Row", "Excel 行"), ("Line No", "行号"),
                 ("SKU", "SKU"), ("PL Description", "箱单描述"), ("PL HS Code", "箱单 HS"),
                 ("Ref HS Code", "参照库 HS"), ("PL Duty Rate", "箱单税率"), ("Ref Duty Rate", "参照税率"),
                 ("Ref Description", "参照库描述"), ("Reason", "原因 Reason"),
                 ("Current Container", "柜号"), ("Job Number", "Job No"), ("Qty", "数量")]

    def risk_frame(df):
        cols = [(c, n) for c, n in RISK_COLS if c in df.columns]
        out = df[[c for c, _ in cols]].copy()
        out.columns = [n for _, n in cols]
        return out

    sheets = []      # (sheet name, explanation, DataFrame, header colour, highlight HS cells?)
    if check_df is not None and len(check_df):
        hs_diff = check_df["Cmp HS"] == "diff"
        for sev, name, why, colour, hl in (
                ("RED",    "红-HS与参照库不同", "SKU 已在参照库确认，但箱单 HS 与参照库不一致", "FFF4CCCC", True),
                ("RED",    "红-仅描述不同",     "SKU 已在参照库确认，HS 一致但箱单描述与参照库不一致", "FFF4CCCC", False),
                ("YELLOW", "黄-待海关确认",     "SKU 查验过但参照库信息还没经海关确认", "FFFFF2CC", True),
                ("ORANGE", "橙-未处理SKU",      "SKU 在参照库里登记了，但还没有描述/HS，需要跟进", "FFFCE5CD", False),
                ("HSLEN",  "HS位数异常",        "参照库里的 HS 不是 10 位，需先改参照库", "FFE4D7F0", False)):
            sub = check_df[check_df["Severity"] == sev]
            if sev == "RED":
                sub = sub[hs_diff.loc[sub.index]] if hl else sub[~hs_diff.loc[sub.index]]
            if len(sub):
                sheets.append((name, why, risk_frame(sub), colour, hl))

    empty_rows = [df for _, df, _, _ in empty_results if len(df)]
    if empty_rows:
        ed = pd.concat(empty_rows, ignore_index=True)
        ed = ed[["File"] + [c for c in ed.columns if c != "File"]]
        sheets.append(("空格", "单据里有空白的单元格，需补全后再清关", ed, "FFFFE699", False))

    if conflict_groups:
        rows = []
        for g in conflict_groups:
            ch = merge_pick.get(g["gid"])
            decision = ("未确认" if ch is None else "不改，保持原样" if ch == MERGE_KEEP
                        else "自动分格（按参照库 HS 拆开）" if ch == MERGE_SPLIT else f"统一写 {ch}")
            for l in g["lines"]:
                rows.append({"文件 File": g["file"], "工作表": g["sheet"], "HS 单元格": g["cell"],
                             "箱单当前 HS": g["pl_hs"], "Excel 行": l["row"], "SKU": l["sku"], "箱单描述": l["desc"],
                             "参照库 HS": l["ref_hs"], "参照税率": l["ref_duty"], "对比": l["state"], "你的处理": decision})
        sheets.append(("并格冲突", "同一个 HS 单元格下的 SKU，参照库 HS 不一样；右侧是你选的处理", pd.DataFrame(rows), "FFD9EAD3", False))
        if check_eff is not None and len(check_eff):
            keys = {(g["file"], str(l["row"])) for g in conflict_groups for l in g["lines"]
                    if merge_pick.get(g["gid"]) is not None}
            aff = check_eff[[(f, str(r)) in keys for f, r in zip(check_eff["File Name"], check_eff["HS Row"])]]
            if len(aff):
                sheets.append(("并格选择后差异", "按你的并格选择统一 HS 之后，仍与参照库不同的行", risk_frame(aff), "FFD9EAD3", True))

    if skipped:
        sheets.append(("HS未能自动修改", "这些 HS 单元格没有被自动改成功，需要手动处理",
                       pd.DataFrame(skipped, columns=["文件 File", "位置（工作表 / 单元格）", "原因"]), "FFF4CCCC", False))
    notes = _empty_cell_notes(empty_results)
    if notes:
        sheets.append(("其它提示", "单据结构方面的提示", pd.DataFrame(notes, columns=["文件 File", "提示"]), "FFD9D9D9", False))

    summary = pd.DataFrame([{"页签": n, "问题数（行）": len(df), "说明": why} for n, why, df, _, _ in sheets]
                           or [{"页签": "（没有发现问题）", "问题数（行）": 0, "说明": ""}])
    buf = io.BytesIO()
    with pd.ExcelWriter(buf, engine="openpyxl") as xw:
        summary.to_excel(xw, sheet_name="汇总", index=False)
        for name, _why, df, _c, _h in sheets:
            df.to_excel(xw, sheet_name=name[:31], index=False)
        colour_of = {n[:31]: (c, h) for n, _w, _d, c, h in sheets}
        for ws in xw.book.worksheets:
            colour, hl = colour_of.get(ws.title, ("FFD9D9D9", False))
            for c in ws[1]:
                c.font = Font(bold=True)
                c.fill = PatternFill("solid", fgColor=colour)
            ws.freeze_panes = "A2"
            if ws.max_row > 1:
                ws.auto_filter.ref = ws.dimensions
            for i, col in enumerate(ws.columns, 1):
                width = max((len(str(c.value)) if c.value is not None else 0) for c in col)
                ws.column_dimensions[get_column_letter(i)].width = min(60, max(10, width + 2))
            heads = {c.value: c.column for c in ws[1]}
            for row in ws.iter_rows(min_row=2):
                for c in row:
                    c.alignment = Alignment(vertical="top", wrap_text=True)
                if hl:      # same marking as the corrected files: yellow fill, red font on the HS that differs
                    for h in ("箱单 HS", "参照库 HS"):
                        if h in heads:
                            cell = row[heads[h] - 1]
                            cell.fill = PatternFill("solid", fgColor="FFFFFF00")
                            if h == "箱单 HS":
                                cell.font = Font(color="FFFF0000")
    return buf.getvalue()


class _NamedBytes(io.BytesIO):
    """In-memory file with a .name, like a Streamlit upload."""
    name = ""


def build_card_html(row, border: str, bg: str, icon: str) -> str:
    """Side-by-side comparison card: DATABASE (left) vs PACKING LIST (right), one aligned
    row per field. Differences are highlighted in red, matches in green."""
    import html as _h

    def _v(val):
        s = str(val).strip() if val is not None else ""
        return _h.escape(s) if s and s.lower() not in ("nan", "none", "") else "—"

    def _cells(ref_val, pl_val, state):
        if state == "diff":
            cell = "background:#fdecea; color:#c0392b; font-weight:700;"
            res = '<span style="color:#c0392b; font-weight:700;">≠ DIFF</span>'
        elif state == "ok":
            cell = "color:#1a6e3c; font-weight:600;"
            res = '<span style="color:#1a6e3c; font-weight:700;">✓</span>'
        else:
            cell = "color:#333; font-weight:600;"
            res = '<span style="color:#999;">—</span>'
        pad = "padding:7px 10px; border-bottom:1px solid #eee; word-break:break-word;"
        return (f'<div style="{pad}{cell}">{_v(ref_val)}</div>'
                f'<div style="{pad}{cell}">{_v(pl_val)}</div>'
                f'<div style="{pad}text-align:center;">{res}</div>')

    def _label(text):
        return ('<div style="padding:7px 10px; border-bottom:1px solid #eee; color:#666;'
                f' font-size:0.85rem;">{text}</div>')

    hd = "padding:8px 10px; font-weight:700; font-size:0.9rem; border-bottom:2px solid #ddd;"
    grid = (
        '<div style="display:grid; grid-template-columns:100px 1fr 1fr 70px; background:white;'
        ' border:1px solid #ddd; border-radius:8px; overflow:hidden; font-size:0.9rem;">'
        f'<div style="{hd}"></div>'
        f'<div style="{hd} color:#1a6e3c;">✅ DATABASE (reference)</div>'
        f'<div style="{hd} color:#1a3c6e;">📦 PACKING LIST</div>'
        f'<div style="{hd} text-align:center;"></div>'
        + _label("SKU")         + _cells(row.get("SKU"),             row.get("SKU"),           "ok")
        + _label("Description") + _cells(row.get("Ref Description"), row.get("PL Description"), row.get("Cmp Desc", "na"))
        + _label("HS Code")     + _cells(row.get("Ref HS Code"),     row.get("PL HS Code"),     row.get("Cmp HS", "na"))
        + _label("Duty Rate")   + _cells(row.get("Ref Duty Rate"),   row.get("PL Duty Rate"),   row.get("Cmp Duty", "na"))
        + '</div>'
    )

    ref_status = {
        "confirmed": "✅ Confirmed", "hs_only": "🟡 HS only — pending desc",
        "desc_only": "🟡 Desc only — pending HS", "empty": "⬜ Not yet processed",
    }.get(str(row.get("Ref Status", "")), str(row.get("Ref Status", "")))

    def _chip(label, val):
        return (f'<span style="display:inline-block; margin:2px 14px 2px 0; font-size:0.82rem;">'
                f'<span style="color:#777;">{label}:</span> <b>{_v(val)}</b></span>')

    meta = (_chip("PO / Source", row.get("Source File")) + _chip("Container", row.get("Current Container"))
            + _chip("Job", row.get("Job Number")) + _chip("Line", row.get("Line No"))
            + _chip("Qty", row.get("Qty")) + _chip("Reference status", ref_status))
    reason = (f'<div style="margin-top:6px; font-size:0.84rem; color:#555; font-style:italic;">'
              f'{_v(row.get("Reason"))}</div>')

    return (
        f'<div style="border:2px solid {border}; border-radius:10px; background:{bg};'
        f' padding:16px; margin-bottom:16px;">'
        f'<div style="font-weight:700; font-size:1.05rem; color:{border}; margin-bottom:12px;">'
        f'{icon} {_v(row.get("Action"))} &nbsp;|&nbsp; {_v(row.get("Message"))}</div>'
        + grid
        + f'<div style="margin-top:10px;">{meta}</div>' + reason
        + '</div>'
    )


def build_pdf_report(check_df: pd.DataFrame, doc_files_info: str) -> bytes:
    buf    = io.BytesIO()
    doc    = SimpleDocTemplate(buf, pagesize=landscape(A4),
                               leftMargin=1.5*cm, rightMargin=1.5*cm,
                               topMargin=1.5*cm, bottomMargin=1.5*cm)
    styles = getSampleStyleSheet()
    story  = []

    title_style = ParagraphStyle("title", parent=styles["Title"],
                                 fontSize=16, textColor=colors.HexColor("#1a3c6e"), spaceAfter=6)
    sub_style   = ParagraphStyle("sub",   parent=styles["Normal"],
                                 fontSize=9,  textColor=colors.grey)
    h2_style    = ParagraphStyle("h2",    parent=styles["Heading2"],
                                 fontSize=12, textColor=colors.HexColor("#1a3c6e"), spaceBefore=12)
    cell_style  = ParagraphStyle("cell",  parent=styles["Normal"], fontSize=7.5, leading=10)
    label_style = ParagraphStyle("label", parent=styles["Normal"],
                                 fontSize=7.5, textColor=colors.HexColor("#666666"))
    value_style = ParagraphStyle("value", parent=styles["Normal"],
                                 fontSize=7.5, fontName="Helvetica-Bold")
    red_val     = ParagraphStyle("redval", parent=styles["Normal"],
                                 fontSize=7.5, fontName="Helvetica-Bold",
                                 textColor=colors.HexColor("#c0392b"))
    yellow_val  = ParagraphStyle("yelval", parent=styles["Normal"],
                                 fontSize=7.5, fontName="Helvetica-Bold",
                                 textColor=colors.HexColor("#b7770d"))
    green_val   = ParagraphStyle("greenval", parent=styles["Normal"],
                                 fontSize=7.5, fontName="Helvetica-Bold",
                                 textColor=colors.HexColor("#1a6e3c"))
    section_style = ParagraphStyle("sect", parent=styles["Normal"],
                                   fontSize=8, fontName="Helvetica-Bold",
                                   textColor=colors.HexColor("#1a3c6e"))

    red_df    = check_df[check_df["Severity"] == "RED"]
    yellow_df = check_df[check_df["Severity"] == "YELLOW"]
    orange_df = check_df[check_df["Severity"] == "ORANGE"]
    hslen_df  = check_df[check_df["Severity"] == "HSLEN"]

    story.append(Paragraph("Customs Risk Check Report", title_style))
    story.append(Paragraph(
        f"Generated: {datetime.now().strftime('%Y-%m-%d %H:%M')} &nbsp;|&nbsp; "
        f"Files checked: {doc_files_info} &nbsp;|&nbsp; "
        f"Total alerts: {len(check_df)}",
        sub_style
    ))
    story.append(Spacer(1, 0.4*cm))

    summary_data = [
        ["RED - Action Required", "YELLOW - Pending Review", "ORANGE - Log & Monitor", "HS LENGTH ABNORMAL", "Total Flagged"],
        [str(len(red_df)), str(len(yellow_df)), str(len(orange_df)), str(len(hslen_df)), str(len(check_df))],
    ]
    summary_table = Table(summary_data, colWidths=[5*cm, 5*cm, 5*cm, 5*cm, 5*cm])
    summary_table.setStyle(TableStyle([
        ("BACKGROUND",   (0,0), (-1,0), colors.HexColor("#1a3c6e")),
        ("TEXTCOLOR",    (0,0), (-1,0), colors.white),
        ("BACKGROUND",   (0,1), (0,1),  colors.HexColor("#fde8e8")),
        ("BACKGROUND",   (1,1), (1,1),  colors.HexColor("#fffbe6")),
        ("BACKGROUND",   (2,1), (2,1),  colors.HexColor("#fff3e0")),
        ("BACKGROUND",   (3,1), (3,1),  colors.HexColor("#f4ecf7")),
        ("BACKGROUND",   (4,1), (4,1),  colors.HexColor("#e8f0fe")),
        ("FONTSIZE",     (0,1), (-1,1), 18),
        ("ALIGN",        (0,0), (-1,-1), "CENTER"),
        ("VALIGN",       (0,0), (-1,-1), "MIDDLE"),
        ("BOX",          (0,0), (-1,-1), 0.5, colors.HexColor("#cccccc")),
        ("INNERGRID",    (0,0), (-1,-1), 0.5, colors.HexColor("#cccccc")),
        ("TOPPADDING",   (0,0), (-1,-1), 8),
        ("BOTTOMPADDING",(0,0), (-1,-1), 8),
    ]))
    story.append(summary_table)
    story.append(Spacer(1, 0.5*cm))

    def v(row, key, style=None):
        val = str(row.get(key, "") or "—")
        if not val or val in ("", "None", "nan"):
            val = "—"
        return Paragraph(val, style or value_style)

    def make_card_section(section_df, heading, border_color, bg_color):
        if len(section_df) == 0:
            return
        story.append(Paragraph(heading, h2_style))
        story.append(Spacer(1, 0.2*cm))
        for _, row in section_df.iterrows():
            alert_msg = f"<b>{row.get('Action','')} | {row.get('Message','')}</b>"
            banner = Table([[Paragraph(alert_msg, ParagraphStyle(
                "banner", parent=styles["Normal"], fontSize=8,
                textColor=border_color))]],
                colWidths=[25*cm])
            banner.setStyle(TableStyle([
                ("BACKGROUND",    (0,0), (-1,-1), bg_color),
                ("TOPPADDING",    (0,0), (-1,-1), 6),
                ("BOTTOMPADDING", (0,0), (-1,-1), 6),
                ("LEFTPADDING",   (0,0), (-1,-1), 8),
            ]))
            story.append(banner)

            from xml.sax.saxutils import escape as _esc

            def _cell(val, state):
                s = str(val if val is not None else "").strip()
                if not s or s.lower() in ("nan", "none"):
                    s = "—"
                st_ = {"diff": red_val, "ok": green_val}.get(state, value_style)
                return Paragraph(_esc(s), st_)

            def _res(state):
                txt = {"diff": "DIFF", "ok": "OK"}.get(state, "—")
                return Paragraph(txt, {"diff": red_val, "ok": green_val}.get(state, value_style))

            fields = [
                ("SKU",         row.get("SKU"),             row.get("SKU"),            "ok"),
                ("Description", row.get("Ref Description"), row.get("PL Description"), row.get("Cmp Desc", "na")),
                ("HS Code",     row.get("Ref HS Code"),     row.get("PL HS Code"),     row.get("Cmp HS", "na")),
                ("Duty Rate",   row.get("Ref Duty Rate"),   row.get("PL Duty Rate"),   row.get("Cmp Duty", "na")),
            ]
            data = [[Paragraph("", label_style),
                     Paragraph("DATABASE (reference)", section_style),
                     Paragraph("PACKING LIST", section_style),
                     Paragraph("", label_style)]]
            for lab, ref_v, pl_v, state in fields:
                data.append([Paragraph(lab, label_style), _cell(ref_v, state), _cell(pl_v, state), _res(state)])
            card = Table(data, colWidths=[3*cm, 10.2*cm, 10.2*cm, 1.6*cm])
            style_cmds = [
                ("BACKGROUND",    (0,0), (-1,0),  colors.HexColor("#f0f4fa")),
                ("TOPPADDING",    (0,0), (-1,-1), 4),
                ("BOTTOMPADDING", (0,0), (-1,-1), 4),
                ("LEFTPADDING",   (0,0), (-1,-1), 6),
                ("INNERGRID",     (0,0), (-1,-1), 0.3, colors.HexColor("#dddddd")),
                ("BOX",           (0,0), (-1,-1), 1.5, border_color),
                ("VALIGN",        (0,0), (-1,-1), "MIDDLE"),
            ]
            for i, f in enumerate(fields, start=1):
                if f[3] == "diff":
                    style_cmds.append(("BACKGROUND", (1,i), (2,i), colors.HexColor("#fdecea")))
            card.setStyle(TableStyle(style_cmds))
            story.append(card)
            meta_txt = (
                f"<b>PO / Source:</b> {_esc(str(row.get('Source File','') or '—'))} &nbsp; "
                f"<b>Container:</b> {_esc(str(row.get('Current Container','') or '—'))} &nbsp; "
                f"<b>Job:</b> {_esc(str(row.get('Job Number','') or '—'))} &nbsp; "
                f"<b>Line:</b> {_esc(str(row.get('Line No','') or '—'))} &nbsp; "
                f"<b>Qty:</b> {_esc(str(row.get('Qty','') or '—'))} &nbsp; "
                f"<b>Reference status:</b> {_esc(str(row.get('Ref Status','') or '—'))}"
            )
            story.append(Spacer(1, 0.1*cm))
            story.append(Paragraph(meta_txt, cell_style))
            story.append(Paragraph(f"<b>Reason:</b> {_esc(str(row.get('Reason','') or '—'))}", cell_style))
            story.append(Spacer(1, 0.4*cm))

    make_card_section(red_df,    "🔴 RED — Confirmed SKU with mismatched HS or Description",
                      colors.HexColor("#c0392b"), colors.HexColor("#fdf0f0"))
    make_card_section(yellow_df, "🟡 YELLOW — SKU pending customs confirmation",
                      colors.HexColor("#b7770d"), colors.HexColor("#fffdf0"))
    make_card_section(orange_df, "🟠 ORANGE — SKU registered but not yet processed",
                      colors.HexColor("#d35400"), colors.HexColor("#fdf6ec"))
    make_card_section(hslen_df,  "HS LENGTH ABNORMAL - reference HS is not a 10-digit code",
                      colors.HexColor("#6c3483"), colors.HexColor("#f9f0ff"))

    story.append(Spacer(1, 0.5*cm))
    story.append(Paragraph(
        "Customs Risk Database — Vevor EU | Confidential — Internal Use Only",
        ParagraphStyle("footer", parent=styles["Normal"], fontSize=7,
                       textColor=colors.grey, alignment=1)
    ))
    doc.build(story)
    return buf.getvalue()


# ════════════════════════════════════════════════════════════════════════════════
# DASHBOARD TAB
# ════════════════════════════════════════════════════════════════════════════════

def render_dashboard(df: pd.DataFrame):
    st.subheader("📊 Reference Database Dashboard")
    if len(df) == 0:
        st.info("No SKU data in the reference database yet.")
        return

    _st        = status_series(df)
    confirmed  = df[_st == "confirmed"]
    hs_only    = df[_st == "hs_only"]
    desc_only  = df[_st == "desc_only"]
    empty      = df[_st == "empty"]
    hs_abnormal = df[df["Customs Commodity Code"].apply(hs_len_abnormal)]

    c1, c2, c3, c4, c5, c6 = st.columns(6)
    c6.metric("⚠️ HS 位数异常", len(hs_abnormal))
    c1.metric("Total SKUs",                len(df))
    c2.metric("✅ Confirmed",              len(confirmed))
    c3.metric("🟡 HS only (pending desc)", len(hs_only))
    c4.metric("🟡 Desc only (pending HS)", len(desc_only))
    c5.metric("⬜ Not yet processed",      len(empty))

    st.markdown("---")

    col_left, col_right = st.columns(2)
    with col_left:
        st.markdown("**Top 15 HS Codes in Reference**")
        hs_counts = (
            df[df["Customs Commodity Code"].str.len() > 0]["Customs Commodity Code"]
            .value_counts().head(15).reset_index()
        )
        hs_counts.columns = ["HS Code", "Count"]
        st.dataframe(hs_counts, use_container_width=True, hide_index=True)

    with col_right:
        st.markdown("**SKU Status Breakdown**")
        status_df = pd.DataFrame([
            {"Status": "✅ Confirmed (desc + HS)",    "Count": len(confirmed)},
            {"Status": "🟡 HS only — pending desc",   "Count": len(hs_only)},
            {"Status": "🟡 Desc only — pending HS",   "Count": len(desc_only)},
            {"Status": "⬜ No data yet",              "Count": len(empty)},
        ])
        st.dataframe(status_df, use_container_width=True, hide_index=True)

    st.markdown("---")
    st.markdown("**SKUs pending confirmation (HS only — no description)**")
    if len(hs_only) > 0:
        st.dataframe(hs_only[REF_COLUMNS], use_container_width=True, hide_index=True)
    else:
        st.success("No SKUs pending description confirmation.")

    st.markdown("**SKUs not yet processed (both fields empty)**")
    if len(empty) > 0:
        st.dataframe(empty[REF_COLUMNS].head(50), use_container_width=True, hide_index=True)
        if len(empty) > 50:
            st.caption(f"Showing 50 of {len(empty)} unprocessed SKUs.")
    else:
        st.success("All SKUs have at least partial data.")

    st.markdown(f"**⚠️ HS 位数异常 (HS is not {HS_EXPECTED_LEN} digits)**")
    if len(hs_abnormal) > 0:
        st.dataframe(hs_abnormal[REF_COLUMNS], use_container_width=True, hide_index=True)
        st.caption("Packing-list lines with these SKUs are reported as 'HS LENGTH ABNORMAL' until the reference HS is corrected.")
    else:
        st.success("All HS codes in the reference have 10 digits.")


# ════════════════════════════════════════════════════════════════════════════════
# ADMIN TAB  (unchanged)
# ════════════════════════════════════════════════════════════════════════════════

def render_admin():
    st.subheader("⚙️ Admin Panel")
    st.markdown("Manage user accounts. Only admins can access this panel.")
    users = load_users()

    st.markdown("**Current Users**")
    user_table = [{"Username": u, "Role": v["role"], "Display Name": v["display"]}
                  for u, v in users.items()]
    st.dataframe(pd.DataFrame(user_table), use_container_width=True, hide_index=True)

    st.markdown("---")
    st.markdown("**Add / Update User**")
    with st.form("add_user_form"):
        new_username = st.text_input("Username")
        new_display  = st.text_input("Display Name")
        new_password = st.text_input("Password", type="password")
        new_role     = st.selectbox("Role", ["broker", "visitor", "admin"])
        save_btn     = st.form_submit_button("Save User")
        if save_btn:
            if not new_username or not new_password:
                st.error("Username and password are required.")
            else:
                users[new_username] = {
                    "password": _hash(new_password),
                    "role":     new_role,
                    "display":  new_display or new_username,
                }
                save_users(users)
                st.success(f"User '{new_username}' saved successfully.")
                st.rerun()

    st.markdown("---")
    st.markdown("**Delete User**")
    deletable = [u for u in users if u != st.session_state["username"]]
    if deletable:
        del_user = st.selectbox("Select user to delete", deletable)
        if st.button("Delete User", type="secondary"):
            del users[del_user]
            save_users(users)
            st.success(f"User '{del_user}' deleted.")
            st.rerun()
    else:
        st.info("No other users to delete.")

    st.markdown("---")
    st.markdown("**Change My Password**")
    with st.form("change_pw_form"):
        old_pw  = st.text_input("Current Password", type="password")
        new_pw  = st.text_input("New Password",     type="password")
        new_pw2 = st.text_input("Confirm New Password", type="password")
        change_btn = st.form_submit_button("Change Password")
        if change_btn:
            me = st.session_state["username"]
            if users[me]["password"] != _hash(old_pw):
                st.error("Current password is incorrect.")
            elif new_pw != new_pw2:
                st.error("New passwords do not match.")
            elif len(new_pw) < 6:
                st.error("Password must be at least 6 characters.")
            else:
                users[me]["password"] = _hash(new_pw)
                save_users(users)
                st.success("Password changed successfully.")

    st.markdown("---")
    st.markdown("**Database Backups**")
    st.caption(
        "A full copy of the database is saved automatically, at most once per day, "
        "right before any edit is written — named 'Customs Risk Database BACKUP YYYY-MM-DD'."
    )
    if st.button("Back up now"):
        with st.spinner("Creating backup..."):
            ok = backup_spreadsheet_if_due(force=True)
        if ok:
            st.success("Backup created.")
        else:
            st.error(
                "Backup failed: "
                f"{st.session_state.get('_last_backup_error', 'unknown error')}"
            )
        st.rerun()

    backups = list_backups()
    if backups:
        backup_table = [
            {"Name": b.get("name", ""), "Created": b.get("createdTime", "")[:19].replace("T", " ")}
            for b in backups[:15]
        ]
        st.dataframe(pd.DataFrame(backup_table), use_container_width=True, hide_index=True)
        if len(backups) > 15:
            st.caption(f"...and {len(backups) - 15} older backup(s), all still kept in Drive.")
    else:
        st.info(
            "No backups found yet — one is created automatically on the next save, "
            "or click 'Back up now' above."
        )


# ════════════════════════════════════════════════════════════════════════════════
# MAIN APP
# ════════════════════════════════════════════════════════════════════════════════

def main():
    st.set_page_config(
        page_title="Customs Risk Database — Vevor EU",
        layout="wide",
        page_icon="🛃"
    )

    # ── Sidebar ──────────────────────────────────────────────────────────────
    with st.sidebar:
        if LOGO_FILE.exists():
            st.image(str(LOGO_FILE), use_container_width=True)
        else:
            st.markdown("""
                <div style='text-align:center; padding: 0.5rem 0;'>
                    <span style='font-size:1.5rem; font-weight:700; color:#1a3c6e;'>VEVOR</span>
                </div>
            """, unsafe_allow_html=True)

        st.markdown("---")
        role        = st.session_state.get("role", "")
        display     = st.session_state.get("display", "")
        role_colors = {"admin": "#c0392b", "broker": "#1a6e3c", "visitor": "#555555"}
        role_labels = {"admin": "Admin", "broker": "Broker", "visitor": "Visitor"}
        badge_color = role_colors.get(role, "#555555")
        badge_label = role_labels.get(role, role)
        st.markdown(f"""
            <div style='margin-bottom:0.3rem;'>
                <span style='font-size:1rem; font-weight:600;'>👤 {display}</span>
            </div>
            <div>
                <span style='background:{badge_color}; color:white; padding:2px 10px;
                             border-radius:12px; font-size:0.75rem; font-weight:600;'>
                    {badge_label}
                </span>
            </div>
        """, unsafe_allow_html=True)
        st.markdown("<br>", unsafe_allow_html=True)
        if st.button("🚪 Log Out", use_container_width=True):
            for key in list(st.session_state.keys()):
                del st.session_state[key]
            st.rerun()
        st.markdown("---")
        st.markdown("""
            <div style='font-size:0.72rem; color:#999; line-height:1.6;'>
                Customs Risk Database<br>
                Vevor EU — Internal Use Only<br><br>
                <span style='color:#bbb;'>Designed and created by<br>
                <b style='color:#888;'>Amelie — Vevor EU</b></span>
            </div>
        """, unsafe_allow_html=True)

    st.title("🛃 Customs Risk Database — Vevor EU")

    role      = st.session_state.get("role", "visitor")
    is_admin  = (role == "admin")
    is_broker = (role in ("admin", "broker"))

    tabs = ["📋 Risk Check", "📥 Manage Reference Data", "🗄️ Database", "📊 Dashboard"]
    if is_admin:
        tabs.append("⚙️ Admin")
    tab_objects = st.tabs(tabs)

    # ────────────────────────────────────────────────────────────────────────
    # TAB 1 — Risk Check
    # ────────────────────────────────────────────────────────────────────────
    with tab_objects[0]:
        st.subheader("1. Upload Packing List / Invoice for Risk Check")
        st.markdown("""
        Upload one or more Excel packing lists. Each line with a **SKU** will be checked
        against the reference database:

        | Alert | Meaning |
        |-------|---------|
        | 🔴 **RED** | SKU confirmed in reference — HS code or description differs |
        | 🟡 **YELLOW** | SKU inspected but awaiting customs confirmation — mismatch detected |
        | 🟠 **ORANGE** | SKU registered in reference but no data yet — flag for monitoring |
        | ⚠️ **HS 位数异常** | Reference HS is not a 10-digit code — reference data must be corrected first |
        """)

        # Changing the uploader's key is the only way to empty a Streamlit file_uploader.
        st.session_state.setdefault("doc_uploader_ver", 0)
        doc_files = st.file_uploader(
            "Upload Packing List Excel files",
            type=["xlsx"],
            accept_multiple_files=True,
            key=f"document_upload_{st.session_state['doc_uploader_ver']}"
        )

        if doc_files:
            if st.button(f"🗑️ Remove all uploaded files ({len(doc_files)})", key="clear_all_docs"):
                st.session_state["doc_uploader_ver"] += 1
                for _k in list(st.session_state.keys()):      # forget per-file ticks / download widgets
                    if str(_k).startswith(("fix_", "dl_fix_", "mergepick_", "mergecustom_", "mergeok_", "mergeundo_", "dl_pdf_")) \
                            or _k in ("merge_confirm", "merge_decisions", "_merge_flash", "_pl_files_sig"):
                        del st.session_state[_k]
                st.rerun()

        # Page layout, top to bottom — everything is filled in later, in this order:
        #   upload notes (small scroll window) -> Step 2 merged-cell choices -> RESULTS (counts, downloads,
        #   empty-cell check) -> DETAILS (comparison cards, tick tables, parsed lines).
        sheet_note_slot = st.container()
        merge_slot      = st.container()
        result_slot     = st.container()   # "Results" header + report counts
        zip_slot        = st.container()   # "download all corrected files"
        dl_slot         = st.container()   # per-file downloads + notes (scroll window)
        empty_slot      = st.container()   # empty-cell reminder

        if not doc_files:
            for _k in ("_pl_files_sig", "merge_confirm", "merge_decisions", "_merge_flash"):
                st.session_state.pop(_k, None)

        if doc_files:
            document_df, check_df, sku_lookup, ref_empty = None, None, {}, False
            fixed_rows = set()   # (file, packing-list Excel row) whose HS was changed
            merge_msgs = {}      # (file, packing-list row) -> note for lines inside a merged HS cell (Step 2)
            conflict_groups, merge_pick, check_eff, dl_entries = [], {}, None, []    # filled below; read by the Excel report
            # a different set of files means the Step 2 choices no longer apply
            _files_sig = tuple((f.name, f.size) for f in doc_files)
            if st.session_state.get("_pl_files_sig") != _files_sig:
                for _k in list(st.session_state.keys()):
                    if str(_k).startswith(("mergepick_", "mergecustom_", "mergeok_", "mergeundo_")) \
                            or _k in ("merge_confirm", "merge_decisions", "_merge_flash"):
                        del st.session_state[_k]
                st.session_state["_pl_files_sig"] = _files_sig
            all_doc_rows = []
            file_bytes = {}
            final_bytes = {}     # what the user will actually download: corrected file if HS was changed, else the original
            upload_notes = []    # shown in a small scroll window right under the uploader
            for file in doc_files:
                file_bytes[file.name] = file.getvalue()
                doc_df, _note = parse_upload_cached(file.name, file_bytes[file.name])
                if _note:
                    upload_notes.append(("caption", _note))
                if len(doc_df) > 0:
                    all_doc_rows.append(doc_df)
                else:
                    upload_notes.append(("warning", f"No valid product / HS lines detected in {file.name}."))
            if upload_notes:
                with sheet_note_slot:
                    with st.container(height=min(220, 38 * len(upload_notes) + 16)):
                        for _kind, _txt in upload_notes:
                            (st.warning if _kind == "warning" else st.caption)(_txt)
            with result_slot:
                st.markdown("---")
                st.markdown("## 📊 结论与下载 / Results")

            if all_doc_rows:
                document_df = pd.concat(all_doc_rows, ignore_index=True)

                ref_df = load_reference_db()
                if len(ref_df) == 0:
                    ref_empty = True
                    with result_slot:
                        st.warning("Reference database is empty. Please import data first (Tab 2).")
                    _show_parsed_preview(document_df)
                else:
                    sku_lookup = build_sku_lookup(ref_df)
                    _doc_key, _ref_key = _df_key(document_df), _df_key(ref_df)
                    check_df = check_cached(document_df, ref_df, _doc_key, _ref_key)

                    if len(check_df) == 0:
                        with result_slot:
                            st.success("✅ No issues detected — all SKUs match the reference data.")
                        _show_parsed_preview(document_df)
                    else:
                        # ════ Merged-cell (并格) HS conflicts: SKUs sharing ONE HS cell whose reference HS differ ════
                        conflict_groups = []
                        _hs_diff_files = set(check_df.loc[check_df["Cmp HS"] == "diff", "File Name"])
                        for _fn in file_bytes:
                            if _fn in _hs_diff_files:
                                _rows = document_df[document_df["_File"] == _fn]
                                _mini = {}
                                for _sk in set(_rows["SKU Number"].astype(str).map(lambda x: clean_text(x).upper())):
                                    _rf = sku_lookup.get(_sk) if _sk else None
                                    if _rf:
                                        _mini[_sk] = (_rf.get("Customs Commodity Code", ""), _rf.get("Duty Rate", ""))
                                conflict_groups += find_conflicts_cached(_fn, file_bytes[_fn], _rows, _mini)
                        group_rows = {(g["file"], int(l["row"])) for g in conflict_groups for l in g["lines"]}
                        merge_pick, merge_ready = {}, True
                        if conflict_groups:
                            with merge_slot:                 # right under the uploader
                                merge_pick, merge_ready = render_merge_form(conflict_groups, merge_msgs, file_bytes)

                        # ── RESULTS (top): report 1 counts ──
                        with result_slot:
                            st.markdown("#### 报告 1 · 原始比对 / Risk report" if conflict_groups else "#### 风险报告 / Risk report")
                            render_check_summary(check_df, doc_files, key="step1")

                        # ════ DETAILS (bottom): parsed lines + comparison cards ════
                        st.markdown("---")
                        st.markdown("## 🔎 明细 / Details")
                        _show_parsed_preview(document_df)
                        st.markdown("### 报告 1 明细 / Risk report — details" if conflict_groups else "### 风险报告明细 / Risk report — details")
                        render_check_cards(check_df)

                        if merge_ready:
                            # what the user decided, per file
                            group_edits, group_choice = {}, {}     # file -> [(row, col, hs)] ; (file, row) -> (hs, original hs)
                            _override, _kept = {}, set()
                            split_groups, _split_keys = {}, set()  # file -> [groups to auto split]
                            for g in conflict_groups:
                                _ch = merge_pick.get(g["gid"])
                                if _ch == MERGE_SPLIT:
                                    split_groups.setdefault(g["file"], []).append(g)
                                    for _hs, _ls in merge_split_groups(g):
                                        for l in _ls:
                                            _k = (g["file"], str(l["row"]))
                                            _override[_k] = (_hs, l["pl_hs"])
                                            _split_keys.add(_k)
                                    continue
                                for l in g["lines"]:
                                    _k = (g["file"], str(l["row"]))
                                    if _ch == MERGE_KEEP:
                                        _kept.add(_k)
                                        merge_msgs[(g["file"], int(l["row"]))] = "并格：你选择了不改，HS 保持原样"
                                    elif _ch:
                                        _override[_k] = (_ch, l["pl_hs"])
                                        group_edits.setdefault(g["file"], []).append((int(l["row"]), l["col"], _ch))
                                        group_choice[(g["file"], int(l["row"]))] = (_ch, l["pl_hs"])

                            # ── re-checked report: counts at the top (RESULTS), cards further down (DETAILS) ──
                            check_eff = None
                            if conflict_groups:
                                doc_eff = document_df.copy()
                                doc_eff["HS Code"] = [_override[(f, str(r))][0] if (f, str(r)) in _override else hs
                                                      for f, r, hs in zip(doc_eff["_File"], doc_eff["_HS_Row"], doc_eff["HS Code"])]
                                check_eff = check_cached(doc_eff, ref_df, _df_key(doc_eff), _ref_key)
                                with result_slot:
                                    st.markdown("#### 报告 2 · 并格选择后重新比对 / Re-checked report")
                                    st.caption("并格里的行：按你选的 HS 重新跟参照库比对（原因里会注明）；没有并格冲突的行与报告 1 相同。")
                                    if len(check_eff):
                                        _notes = []
                                        for _, _r in check_eff.iterrows():
                                            _k = (_r["File Name"], str(_r["HS Row"]))
                                            _rs = _r["Reason"]
                                            if _k in _split_keys:
                                                _rs += f" | 自动分格：此 SKU 所在新并格 HS {_override[_k][0]}（箱单原 HS {_override[_k][1]}）"
                                            elif _k in _override:
                                                _rs += f" | 并格统一：箱单原 HS {_override[_k][1]} → 统一写 {_override[_k][0]}（人工选择）"
                                            elif _k in _kept:
                                                _rs += " | 并格：你选择不改，箱单 HS 保持原样"
                                            _notes.append(_rs)
                                        check_eff["Reason"] = _notes
                                        render_check_summary(check_eff, doc_files, key="step3", pdf_prefix="RiskReport_after_merge")
                                    else:
                                        st.success("✅ 按你的选择处理后，所有 SKU 都与参照数据库一致。")

                            if check_eff is not None and len(check_eff):
                                st.markdown("---")
                                st.markdown("### 报告 2 明细 / Re-checked report — details")
                                render_check_cards(check_eff)

                            # ── corrected packing lists: tick tables here, downloads collected for the top ──
                            st.markdown("---")
                            st.markdown("### ✏️ 修改明细 / Corrected packing lists — what is changed")
                            st.caption("Replaces the HS in the packing list with the reference HS and marks each changed cell "
                                       "yellow. Everything else in the file stays as it was. Untick lines you do not want to change."
                                       + (" Merged cells are written with the HS you chose; auto-split cells are cut into one "
                                          "merged cell per HS (invoice / contract too), qty / CTNS / weights / amounts split "
                                          "by each SKU's quantity." if conflict_groups else ""))
                            fix_df = check_df[(check_df["Cmp HS"] == "diff") & (check_df["Severity"] != "HSLEN")]
                            fix_df = fix_df[fix_df["HS Row"].astype(str) != ""]
                            if group_rows and len(fix_df):      # merged-cell lines are handled by the merged-cell choice, not here
                                fix_df = fix_df[[(f, int(r)) not in group_rows for f, r in zip(fix_df["File Name"], fix_df["HS Row"])]]
                            if len(fix_df) == 0 and not group_edits and not split_groups:
                                with dl_slot:
                                    st.info("No HS differences that can be corrected automatically.")
                            corrected_files = []   # (download name, bytes) of every file actually changed
                            dl_entries = []        # (file, applied, skipped, download name, bytes)
                            _files_todo = list(fix_df["File Name"].unique()) if len(fix_df) else []
                            _files_todo += [f for f in group_edits if f not in _files_todo]
                            _files_todo += [f for f in split_groups if f not in _files_todo]
                            for fname in _files_todo:
                                sub = fix_df[fix_df["File Name"] == fname].reset_index(drop=True)
                                _gedits = group_edits.get(fname, [])
                                _gcells = [g for g in conflict_groups if g["file"] == fname
                                           and merge_pick.get(g["gid"]) not in (None, MERGE_KEEP, MERGE_SPLIT)]
                                _sgroups = split_groups.get(fname, [])
                                st.markdown(f"**{fname}** — {len(sub)} line(s) with a different HS"
                                            + (f" + {len(_gcells)} merged cell(s) unified" if _gcells else "")
                                            + (f" + {len(_sgroups)} merged cell(s) auto-split" if _sgroups else ""))
                                if len(sub):
                                    table = pd.DataFrame({
                                        "Apply":                  True,
                                        "Line":                   sub["Line No"].values,
                                        "SKU":                    sub["SKU"].values,
                                        "Description":            sub["PL Description"].values,
                                        "HS in packing list":     sub["PL HS Code"].values,
                                        "HS in reference (new)":  sub["Ref HS Code"].values,
                                        "Duty (ref)":             sub["Ref Duty Rate"].values,
                                    })
                                    edited_fix = st.data_editor(
                                        table, hide_index=True, use_container_width=True, key=f"fix_{fname}",
                                        disabled=[c for c in table.columns if c != "Apply"],
                                    )
                                    chosen = sub[edited_fix["Apply"].values]
                                else:
                                    chosen = sub
                                if _gcells:
                                    st.dataframe(pd.DataFrame({
                                        "并格 HS 单元格":   [g["cell"] for g in _gcells],
                                        "箱单原 HS":        [g["pl_hs"] for g in _gcells],
                                        "统一写成 (你的选择)": [merge_pick[g["gid"]] for g in _gcells],
                                        "涉及行数":          [len(g["lines"]) for g in _gcells],
                                        "其中与参照库不同的 SKU 数": [sum(1 for l in g["lines"] if l["ref_hs"] and l["ref_hs"] != merge_pick[g["gid"]])
                                                                for g in _gcells],
                                    }), hide_index=True, use_container_width=True)
                                if _sgroups:
                                    st.dataframe(pd.DataFrame({
                                        "并格 HS 单元格": [g["cell"] for g in _sgroups],
                                        "箱单原 HS":      [g["pl_hs"] for g in _sgroups],
                                        "自动分格 →":     [" ｜ ".join(f"{h} × {len(ls)} 个 SKU" for h, ls in merge_split_groups(g))
                                                          for g in _sgroups],
                                    }), hide_index=True, use_container_width=True)
                                if len(chosen) == 0 and not _gedits and not _sgroups:
                                    st.caption("No line selected.")
                                    continue
                                # 1) auto split first (changes merged ranges), 2) then the HS edits on the split file
                                _base, _s_app, _s_skip = file_bytes[fname], [], []
                                if _sgroups:
                                    try:
                                        _base, _s_app, _s_skip, _s_rows = split_cached(
                                            file_bytes[fname],
                                            json.dumps([{k: g[k] for k in ("gid", "file", "sheet", "cell", "pl_hs", "lines")}
                                                        for g in _sgroups], default=str))
                                    except Exception as e:
                                        _s_rows = {}
                                        _s_skip = [(fname, f"自动分格出错，文件没有拆：{e}")]
                                    for (_sh, _row), _hs in _s_rows.items():
                                        merge_msgs[(fname, _row)] = f"并格：已自动分格，此行所在新并格 HS 写成 {_hs}"
                                    _done = {a[0] for a in _s_app}
                                    for g in _sgroups:
                                        if f"{g['sheet']}!{g['cell']}" not in _done:
                                            for l in g["lines"]:
                                                merge_msgs[(fname, int(l["row"]))] = "并格：自动分格没有做成，HS 未改，见上方提示"
                                if len(chosen) == 0 and not _gedits:
                                    new_bytes, applied, skipped = _base, [], []
                                    applied, skipped = _s_app + applied, _s_skip + skipped
                                    _skipped = list(skipped)
                                    if applied:
                                        final_bytes[fname] = new_bytes
                                        corrected_files.append((f"{fname.rsplit('.', 1)[0]}_HS_corrected.xlsx", new_bytes))
                                    if applied or _skipped:
                                        dl_entries.append((fname, applied, _skipped,
                                                           f"{fname.rsplit('.', 1)[0]}_HS_corrected.xlsx" if applied else None, new_bytes))
                                    continue
                                _pl_sheet = chosen.iloc[0]["Sheet"] if len(chosen) else _gcells[0]["sheet"]
                                # lines of this file that are left as they are but have a known reference HS:
                                # they must not be broken by a change to a HS cell they share with a corrected line
                                _chosen_rows = {int(r["HS Row"]) for _, r in chosen.iterrows()}
                                _ctx = []
                                for _, _d in document_df[document_df["_File"] == fname].iterrows():
                                    try:
                                        _row = int(_d["_HS_Row"])
                                    except Exception:
                                        continue
                                    if (fname, _row) in group_rows:      # decided in the merged-cell step
                                        continue
                                    _ref = sku_lookup.get(clean_text(_d["SKU Number"]).upper())
                                    _h = clean_hs(_ref.get("Customs Commodity Code", "")) if _ref else ""
                                    if _row not in _chosen_rows and _h and not hs_len_abnormal(_h):
                                        _ctx.append((_row, _d["_HS_Col"], _h))
                                try:
                                    new_bytes, applied, skipped = apply_hs_cached(
                                        _base, _pl_sheet,
                                        [(int(r["HS Row"]), str(r["HS Col"]), str(r["Ref HS Code"])) for _, r in chosen.iterrows()] + _gedits,
                                        _ctx,
                                    )
                                except Exception as e:
                                    st.error(f"Could not edit {fname}: {e}")
                                    continue
                                applied, skipped = _s_app + list(applied), _s_skip + list(skipped)
                                _skipped = [(c, w) for c, w in skipped if w != "already has this HS"]
                                if applied:
                                    try:     # a line counts as fixed when its HS in the corrected file equals the new HS
                                        _nf = _NamedBytes(new_bytes); _nf.name = fname
                                        _nd = normalize_document_file(_nf)
                                        _now = {int(a): clean_hs(b) for a, b in zip(_nd["_HS_Row"], _nd["HS Code"]) if str(a) != ""}
                                        fixed_rows |= {(fname, int(r["HS Row"])) for _, r in chosen.iterrows()
                                                       if _now.get(int(r["HS Row"])) == clean_hs(r["Ref HS Code"])}
                                        for (_f, _row), (_hs, _old) in group_choice.items():
                                            if _f == fname and _now.get(_row) == _hs:
                                                merge_msgs[(_f, _row)] = f"并格：HS 已按你的选择统一写成 {_hs}"
                                    except Exception:
                                        pass
                                    final_bytes[fname] = new_bytes
                                    stem = fname.rsplit(".", 1)[0]
                                    corrected_files.append((f"{stem}_HS_corrected.xlsx", new_bytes))
                                if applied or _skipped:
                                    dl_entries.append((fname, applied, _skipped,
                                                       f"{fname.rsplit('.', 1)[0]}_HS_corrected.xlsx" if applied else None, new_bytes))
                                for (_f, _row), (_hs, _old) in group_choice.items():
                                    if _f == fname and (_f, _row) not in merge_msgs:
                                        merge_msgs[(_f, _row)] = (f"并格：你选的 HS {_hs} 就是箱单当前值，无需修改" if _hs == _old
                                                                  else "并格：未能修改，见上方提示")

                            # ── RESULTS (top): one ZIP + per-file downloads in a scroll window ──
                            if corrected_files:
                                import zipfile
                                zip_buf = io.BytesIO()
                                used_names = set()
                                with zipfile.ZipFile(zip_buf, "w", zipfile.ZIP_DEFLATED) as zf:
                                    for _name, _data in corrected_files:
                                        _n, _i = _name, 2
                                        while _n in used_names:          # never overwrite a same-named file
                                            _n = _name.replace(".xlsx", f"_{_i}.xlsx")
                                            _i += 1
                                        used_names.add(_n)
                                        zf.writestr(_n, _data)
                                with zip_slot:
                                    st.markdown("#### ⬇️ 修改后的单据 / Corrected packing lists")
                                    st.download_button(
                                        label=f"⬇️ Download ALL corrected packing lists ({len(corrected_files)} files, ZIP)",
                                        data=zip_buf.getvalue(),
                                        file_name=f"HS_corrected_packing_lists_{date.today().isoformat()}.zip",
                                        mime="application/zip",
                                        type="primary",
                                        use_container_width=True,
                                        key="dl_fix_all_zip",
                                    )
                            if dl_entries:
                                with dl_slot:
                                    st.caption("每个文件改了哪些格子（三合一文件的发票/合同页同步修改，改动格标黄），也可以单个下载：")
                                    with st.container(height=min(380, 130 * len(dl_entries) + 20)):
                                        for _fn, _app, _skp, _dname, _data in dl_entries:
                                            st.markdown(f"**{_fn}**")
                                            if _app:
                                                st.caption("Changed cells: " + ", ".join(f"{c} ({o} → {n})" for c, o, n, _ in _app))
                                            for _cell, _why in _skp:
                                                st.warning(f"{_cell}: 没有修改 — {_why}")
                                            if _dname:
                                                st.download_button(
                                                    label=f"⬇️ Download corrected packing list — {_fn}",
                                                    data=_data, file_name=_dname,
                                                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                                                    key=f"dl_fix_{_fn}",
                                                )

            # ── Empty-cell check: runs LAST, on the files after the HS correction ──
            doc_idx = {}
            if document_df is not None:
                for _r in document_df.to_dict("records"):
                    try:
                        doc_idx[(_r["_File"], int(_r["_HS_Row"]))] = _r
                    except Exception:
                        pass
            check_idx = {}
            if check_df is not None and len(check_df):
                for _r in check_df.to_dict("records"):
                    try:
                        check_idx[(_r["File Name"], int(_r["HS Row"]))] = _r
                    except Exception:
                        pass
            pl_sheet_of = {}
            if document_df is not None:
                for _f, _g in document_df.groupby("_File"):
                    _s = [x for x in _g["_Sheet"].astype(str).unique() if x]
                    pl_sheet_of[_f] = _s[0] if _s else ""

            empty_results = []
            for _fname, _orig in file_bytes.items():
                _iss, _cnt, _err, _lm = check_empty_cached(final_bytes.get(_fname, _orig), _fname)
                if len(_iss):
                    _iss = _iss.copy()
                    _iss["HS 核对结果"] = [
                        hs_status_for_empty_row(_fname, x["Sheet"], x["Excel row"], x["Line No"],
                                                pl_sheet_of.get(_fname, ""), _lm, doc_idx, sku_lookup,
                                                check_idx, fixed_rows, ref_empty, merge_msgs)
                        for _, x in _iss.iterrows()]
                empty_results.append((_fname, _iss, _cnt, _err))
            with empty_slot:
                render_empty_cell_alert(empty_results)
            _skipped_all = [(_f, _c, _w) for _f, _a, _sk, _n, _b in dl_entries for _c, _w in _sk]
            _any_problem = ((check_df is not None and len(check_df) > 0) or conflict_groups or _skipped_all
                            or any(len(_d) for _, _d, _, _ in empty_results) or _empty_cell_notes(empty_results))
            if _any_problem:        # one Excel with every problem found, one sheet per reason — next to the other reports
                with result_slot:
                    st.markdown("#### 📑 检查报告（全部问题，按原因分页）/ Full check report")
                    st.download_button(
                        label="⬇️ Download full check report (Excel)",
                        data=build_check_report_xlsx(check_df, empty_results, conflict_groups, merge_pick, check_eff, _skipped_all),
                        file_name=f"CheckReport_{datetime.now().strftime('%Y%m%d_%H%M')}.xlsx",
                        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                        key="dl_check_xlsx",
                    )

    # ────────────────────────────────────────────────────────────────────────
    # TAB 2 — Manage Reference Data
    # ────────────────────────────────────────────────────────────────────────
    with tab_objects[1]:
        if not is_broker:
            st.info("🔒 Visitors cannot modify the reference database. Please contact your broker or admin.")
        else:
            st.subheader("2a. Import Reference Data from Excel")
            st.markdown("""
            Upload an Excel file with columns: **SKU**, **Corrected DESCRIPTION** (or *Description*),
            **Customs Commodity Code** (or *Hscode*) and optionally **Duty Rate** (or *进口税率*).
            Existing SKUs will be updated; new SKUs will be added. HS codes are imported exactly as given —
            codes that are not 10 digits are flagged as **HS 位数异常**.
            """)
            uploaded_ref = st.file_uploader(
                "Upload Reference Excel (.xlsx)", type=["xlsx"], key="ref_import_upload"
            )
            if uploaded_ref is not None:
                try:
                    _xl = pd.ExcelFile(uploaded_ref)
                    _sheet = _xl.sheet_names[0]
                    if len(_xl.sheet_names) > 1:
                        st.warning(f"📑 This file has {len(_xl.sheet_names)} sheets — only ONE sheet is imported. "
                                   "Make sure it is the right one:")
                        _sheet = st.selectbox("Sheet to import", _xl.sheet_names, key="ref_import_sheet")
                    imp_df = pd.read_excel(_xl, sheet_name=_sheet, dtype=str)
                    imp_df.columns = [str(c).strip() for c in imp_df.columns]

                    # Try to auto-map columns
                    col_map = {}
                    for col in imp_df.columns:
                        cu = col.upper()
                        if "SKU" in cu and "SKU" not in col_map:
                            col_map["SKU"] = col
                        elif "DESCRIPTION" in cu and "Corrected DESCRIPTION" not in col_map:
                            col_map["Corrected DESCRIPTION"] = col
                        elif ("税率" in col or "DUTY" in cu or "RATE" in cu) and "Duty Rate" not in col_map:
                            col_map["Duty Rate"] = col
                        elif ("HS" in cu or "COMMODITY" in cu or "CODE" in cu) and "Customs Commodity Code" not in col_map:
                            col_map["Customs Commodity Code"] = col

                    if not all(k in col_map for k in ("SKU", "Corrected DESCRIPTION", "Customs Commodity Code")):
                        # Show manual mapping
                        st.warning("Could not auto-detect all columns. Please map them manually:")
                        all_cols = ["(skip)"] + list(imp_df.columns)
                        sku_col  = st.selectbox("SKU column",                all_cols, key="map_sku")
                        desc_col = st.selectbox("Corrected DESCRIPTION col", all_cols, key="map_desc")
                        hs_col   = st.selectbox("Customs Commodity Code col",all_cols, key="map_hs")
                        duty_col = st.selectbox("Duty Rate col",             all_cols, key="map_duty")
                        col_map = {}
                        if sku_col != "(skip)":
                            col_map["SKU"] = sku_col
                            if desc_col != "(skip)": col_map["Corrected DESCRIPTION"]  = desc_col
                            if hs_col   != "(skip)": col_map["Customs Commodity Code"] = hs_col
                            if duty_col != "(skip)": col_map["Duty Rate"]              = duty_col

                    if "SKU" in col_map:
                        st.caption("Columns used → " + " | ".join(f"{k}: «{v}»" for k, v in col_map.items())
                                   + f"  (sheet «{_sheet}»)")
                        preview = pd.DataFrame()
                        preview["SKU"] = imp_df[col_map["SKU"]].apply(clean_text)
                        preview["Corrected DESCRIPTION"] = (
                            imp_df[col_map["Corrected DESCRIPTION"]].apply(clean_text)
                            if "Corrected DESCRIPTION" in col_map else ""
                        )
                        preview["Customs Commodity Code"] = (
                            imp_df[col_map["Customs Commodity Code"]].apply(clean_hs)
                            if "Customs Commodity Code" in col_map else ""
                        )
                        preview["Duty Rate"] = (
                            imp_df[col_map["Duty Rate"]].apply(format_duty_rate)
                            if "Duty Rate" in col_map else ""
                        )
                        preview["Excel row"] = imp_df.index + 2        # row number in the Excel sheet
                        preview = preview[preview["SKU"] != ""]
                        _dup = preview[preview["SKU"].str.upper().duplicated(keep=False)].copy()
                        if len(_dup):
                            _dup["_k"] = _dup["SKU"].str.upper()
                            _conf = _dup.groupby("_k").filter(
                                lambda g: g["Customs Commodity Code"].nunique() > 1 or g["Duty Rate"].nunique() > 1)
                            st.warning(f"⚠️ {_dup['_k'].nunique()} SKU(s) appear more than once in this file "
                                       f"({_conf['_k'].nunique()} with DIFFERENT HS / duty). "
                                       "Only the LAST occurrence (lowest in the sheet) is imported.")
                            if len(_conf):
                                with st.expander("Show SKUs with conflicting HS / duty"):
                                    st.dataframe(_conf.drop(columns=["_k"]).sort_values(["SKU", "Excel row"]),
                                                 use_container_width=True, hide_index=True)
                        n_abn = int(preview["Customs Commodity Code"].apply(hs_len_abnormal).sum())
                        st.write(f"Preview — {len(preview)} valid rows detected:")
                        if n_abn:
                            st.warning(f"⚠️ HS 位数异常: {n_abn} row(s) have an HS that is not {HS_EXPECTED_LEN} digits. "
                                       "They will be imported as-is and flagged in the Dashboard and Risk Check.")
                        st.dataframe(preview.head(20), use_container_width=True, hide_index=True)

                        if st.button("📥 Import & Merge into Reference Database"):
                            mapped_cols = [c for c in REF_COLUMNS[1:] if c in col_map]
                            existing = load_reference_db().copy()
                            new = preview.copy()
                            new["_k"] = new["SKU"].str.upper()
                            new = new.drop_duplicates("_k", keep="last")
                            existing["_k"] = existing["SKU"].str.upper()
                            is_upd = existing["_k"].isin(set(new["_k"]))
                            new_by_key = new.set_index("_k")
                            for c in mapped_cols:
                                existing.loc[is_upd, c] = existing.loc[is_upd, "_k"].map(new_by_key[c])
                            to_add = new[~new["_k"].isin(set(existing["_k"]))]
                            updated = int(is_upd.sum())
                            added   = len(to_add)
                            existing = pd.concat(
                                [existing[REF_COLUMNS], to_add[REF_COLUMNS]], ignore_index=True
                            )
                            save_reference_db(existing)
                            st.success(f"Done — {added} new SKUs added, {updated} existing SKUs updated.")
                            st.rerun()
                except Exception as e:
                    st.error(f"Error reading file: {e}")
            st.markdown("---")

            st.subheader("2b. Add / Update a Single SKU")
            with st.form("add_sku_form"):
                new_sku  = st.text_input("SKU *")
                new_desc = st.text_input("Corrected DESCRIPTION")
                new_hs   = st.text_input("Customs Commodity Code (10-digit CN code)")
                new_duty = st.text_input("Duty Rate (e.g. 2,7%)")
                save_btn = st.form_submit_button("Save SKU")
                if save_btn:
                    if not new_sku.strip():
                        st.error("SKU is required.")
                    else:
                        existing = load_reference_db()
                        key = new_sku.strip().upper()
                        mask = existing["SKU"].str.upper() == key
                        if mask.any():
                            existing.loc[mask, "Corrected DESCRIPTION"]  = clean_text(new_desc)
                            existing.loc[mask, "Customs Commodity Code"] = clean_hs(new_hs)
                            if new_duty.strip():
                                existing.loc[mask, "Duty Rate"] = format_duty_rate(new_duty)
                            save_reference_db(existing)
                            st.success(f"SKU '{new_sku.strip()}' updated.")
                        else:
                            new_row = {
                                "SKU":                    new_sku.strip(),
                                "Corrected DESCRIPTION":  clean_text(new_desc),
                                "Customs Commodity Code": clean_hs(new_hs),
                                "Duty Rate":              format_duty_rate(new_duty),
                            }
                            existing = pd.concat(
                                [existing, pd.DataFrame([new_row])], ignore_index=True
                            )
                            save_reference_db(existing)
                            st.success(f"SKU '{new_sku.strip()}' added to reference database.")

    # ────────────────────────────────────────────────────────────────────────
    # TAB 3 — Database viewer / editor
    # ────────────────────────────────────────────────────────────────────────
    with tab_objects[2]:
        st.subheader("3. Reference Database")
        ref_df = load_reference_db()

        if len(ref_df) == 0:
            st.info("No data in reference database yet.")
        else:
            # Filters
            fc1, fc2, fc3 = st.columns(3)
            with fc1:
                filter_status = st.selectbox("Filter by Status", [
                    "All", "confirmed", "hs_only", "desc_only", "empty", "hs_len_abnormal"
                ])
            with fc2:
                filter_sku = st.text_input("Filter by SKU (contains)")
            with fc3:
                filter_hs = st.text_input("Filter by HS Code (contains)")

            filtered = ref_df.copy()
            filtered["_status"] = status_series(filtered)

            if filter_status == "hs_len_abnormal":
                filtered = filtered[filtered["Customs Commodity Code"].apply(hs_len_abnormal)]
            elif filter_status != "All":
                filtered = filtered[filtered["_status"] == filter_status]
            if filter_sku:
                filtered = filtered[filtered["SKU"].str.contains(filter_sku.strip(), case=False, na=False)]
            if filter_hs:
                filtered = filtered[filtered["Customs Commodity Code"].str.contains(filter_hs.strip(), case=False, na=False)]

            display_df = filtered[REF_COLUMNS + ["_status"]].copy()
            display_df = display_df.rename(columns={"_status": "Status"})
            display_df["HS Check"] = display_df["Customs Commodity Code"].apply(
                lambda h: "⚠️ HS 位数异常" if hs_len_abnormal(h) else "")
            MAX_ROWS = 1000   # the reference has ~45k rows — never render them all in an editor
            st.markdown(f"**{len(filtered)}** of **{len(ref_df)}** SKUs match the filters"
                        + (f" — showing the first {MAX_ROWS}. Use the filters to narrow down." if len(filtered) > MAX_ROWS else ""))
            display_df = display_df.head(MAX_ROWS)

            if is_broker:
                display_df.insert(0, "Delete", False)
                edited = st.data_editor(
                    display_df,
                    use_container_width=True,
                    num_rows="fixed",
                    hide_index=True,
                    column_config={
                        "Delete": st.column_config.CheckboxColumn("Delete"),
                        "Status": st.column_config.TextColumn("Status", disabled=True),
                        "HS Check": st.column_config.TextColumn("HS Check", disabled=True),
                        "SKU": st.column_config.TextColumn("SKU", disabled=True),
                    }
                )
                col_b1, col_b2 = st.columns(2)
                with col_b1:
                    if st.button("💾 Save Changes", use_container_width=True):
                        edit_cols = ["Corrected DESCRIPTION", "Customs Commodity Code", "Duty Rate"]
                        kept = edited[edited["Delete"] == False]
                        deleted_idx = edited.index[edited["Delete"] == True]
                        upd = ref_df.copy()
                        upd.loc[kept.index, "Corrected DESCRIPTION"]  = kept["Corrected DESCRIPTION"].apply(clean_text).values
                        upd.loc[kept.index, "Customs Commodity Code"] = kept["Customs Commodity Code"].apply(clean_hs).values
                        upd.loc[kept.index, "Duty Rate"]              = kept["Duty Rate"].apply(format_duty_rate).values
                        final_df = upd.drop(index=deleted_idx)
                        save_reference_db(final_df)
                        st.success("Changes saved.")
                        st.rerun()
                with col_b2:
                    if st.button(f"🗑️ Delete ALL {len(filtered)} filtered rows",
                                 type="secondary", use_container_width=True):
                        filtered_skus = set(filtered["SKU"].str.upper().tolist())
                        final_df = ref_df[~ref_df["SKU"].str.upper().isin(filtered_skus)]
                        save_reference_db(final_df)
                        st.success(f"Deleted {len(filtered)} rows.")
                        st.rerun()
            else:
                st.info("👁️ Visitor mode — read only.")
                st.dataframe(display_df, use_container_width=True, hide_index=True)

    # ────────────────────────────────────────────────────────────────────────
    # TAB 4 — Dashboard
    # ────────────────────────────────────────────────────────────────────────
    with tab_objects[3]:
        render_dashboard(load_reference_db())

    # ────────────────────────────────────────────────────────────────────────
    # TAB 5 — Admin
    # ────────────────────────────────────────────────────────────────────────
    if is_admin:
        with tab_objects[4]:
            render_admin()


# ════════════════════════════════════════════════════════════════════════════════
# Entry point
# ════════════════════════════════════════════════════════════════════════════════
if "logged_in" not in st.session_state:
    st.session_state["logged_in"] = False

if not st.session_state["logged_in"]:
    login_screen()
else:
    main()
