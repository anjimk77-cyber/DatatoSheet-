import uuid
import time
import base64
import requests
import pandas as pd
import streamlit as st
from datetime import datetime, date
from io import BytesIO

import gspread
from google.oauth2.service_account import Credentials
from gspread.utils import rowcol_to_a1

import smtplib
from email.mime.text import MIMEText

# =========================================================================
# CONFIG
# =========================================================================
import streamlit as st

st.set_page_config(page_title="Water Quality & Harvest Report - Data Collection", layout="wide", page_icon="🌐")

CUSTOMER_FILE = "Customer List.xlsx"
SCOPES = ["https://www.googleapis.com/auth/spreadsheets", "https://www.googleapis.com/auth/drive"]

# =========================================================================
# STYLE
# Only tables (st.dataframe) get horizontal scrolling — that's native
# Streamlit behavior and needs no extra CSS. Everything else (the
# customer/farm pickers, etc.) should stack into a single column, one
# field after another, on narrow / mobile screens.
# =========================================================================
st.markdown("""
<style>
/* Keep dropdown menus readable/wide enough on small screens */
ul[role="listbox"], div[role="listbox"] {
    width: max-content !important;
    min-width: 220px !important;
    max-width: 92vw !important;
}
[role="option"] {
    width: auto !important;
    white-space: normal !important;
    overflow: visible !important;
    text-overflow: unset !important;
    word-break: break-word !important;
}
[role="option"] * {
    white-space: normal !important;
    overflow: visible !important;
    text-overflow: unset !important;
}
div[data-baseweb="tag"] { white-space: normal !important; max-width: 100% !important; }
span[data-baseweb="tag"] { white-space: normal !important; }

/* Red "Save" buttons (Streamlit primary-type buttons) */
button[kind="primary"], button[kind="primaryFormSubmit"] {
    background-color: #e63946 !important;
    border-color: #e63946 !important;
    color: #ffffff !important;
}
button[kind="primary"]:hover, button[kind="primaryFormSubmit"]:hover {
    background-color: #c1121f !important;
    border-color: #c1121f !important;
    color: #ffffff !important;
}

/* "Saved" status pill (kept for other parts of the app that may use it) */
.status-saved {
    display: inline-block;
    width: 100%;
    text-align: center;
    background-color: #2a9d8f;
    color: #ffffff;
    font-weight: 600;
    padding: 0.45rem 0.6rem;
    border-radius: 0.5rem;
}

.pond-card {
    border: 1px solid rgba(128,128,128,0.25);
    border-radius: 10px;
    padding: 0.9rem 1rem 0.3rem 1rem;
    margin-bottom: 0.9rem;
    background-color: rgba(128,128,128,0.03);
}

/* Mobile: stack every row of widgets into a single column, one field
   after another. Tables (st.dataframe / st.data_editor) are NOT built
   from these horizontal blocks, so they are untouched and keep their
   own native horizontal scrollbar. */
@media (max-width: 700px) {
    div[data-testid="stHorizontalBlock"] {
        flex-direction: column !important;
    }
    div[data-testid="stHorizontalBlock"] > div[data-testid="column"] {
        width: 100% !important;
        min-width: 100% !important;
    }
}
</style>
""", unsafe_allow_html=True)

st.markdown("<h1 style='text-align: center;'>Water Quality & Harvest Report - Data Collection</h1>",
            unsafe_allow_html=True)
st.subheader("KMN Aqua Services")
st.markdown("---")

# =========================================================================
# STATIC SELECTION OPTIONS
# =========================================================================
SPECIES_CULTURE = ["Vannamei", "Monodon", "Other"]
CYCLE_TYPE = ["Soon to be", "Running"]
WATER_COLOR_OPTIONS = ["Milky Color", "Light Green", "Dark Green", "Light Yellow",
                       "Light Brown", "Dark Brown", "Other"]
GRADE_OPTIONS = ["A", "B", "C"]
TECHNICIAN_OPTIONS = ["Mr. Vishmika", "Mr. Ashen", "Mr. Janaka", "Mr. Shashika", "Mr. Janushan"]

DISEASES_OPTIONS = ["WSS", "EHP", "WHITE FECES", "BLACK GILLS", "SOFT SHELL",
                     "MORTALITY ISSUE", "OXYGEN DROP", "GROWTH ISSUE", "ZOOTHAMNIUM", "Other"]
FEED_ISSUE_OPTIONS = ["Over feeding", "Under feeding", "Feed Drop", "Other"]
WATER_QUALITY_OPTIONS = ["PH issue", "Salinity issue", "Alkalinity issue", "Ammonia issue",
                          "Calcium Hardness Issue", "Magnesium Hardness Issue", "Other"]
ENVIRONMENT_ISSUE_OPTIONS = ["Heavy Rain", "High Temperature", "Other"]
MANAGEMENT_ISSUE_OPTIONS = ["Aeration System Failure", "Water Exchange Problem",
                             "Sludge & Bottom Soil Issue", "Chemical/Probiotic Overdose",
                             "Predator Attack", "Other"]

# All issue categories combined, used as the selectable options for the
# "Issues" column directly inside the pond spreadsheet.
ISSUES_OPTIONS = (
    [f"Disease: {x}" for x in DISEASES_OPTIONS] +
    [f"Feed: {x}" for x in FEED_ISSUE_OPTIONS] +
    [f"Water Quality: {x}" for x in WATER_QUALITY_OPTIONS] +
    [f"Environment: {x}" for x in ENVIRONMENT_ISSUE_OPTIONS] +
    [f"Management: {x}" for x in MANAGEMENT_ISSUE_OPTIONS]
)
ISSUES_SEP = ", "

# Options for the new Harvest Details section.
HARVEST_TYPE_OPTIONS = ["Full H", "Partial H"]

# =========================================================================
# FCR REFERENCE TABLE (from FCR.xlsx) — used to auto-calculate
# "Expect Harvest (KG)" and "Survival QTY" from ABW + Feed Per Day +
# Species Culture, the same way the spreadsheet does it with VLOOKUP.
#
# FCR.xlsx layout:
#   Table1 columns:  ABW (g) | F.P. (%) | Feed per day for PL 1lax (KG)
#   I5 (Expect Harvest KG) = H5/VLOOKUP(G5,Table1[],3,FALSE)*100000*G5/1000
#   J5 (Survival QTY)      = H5/VLOOKUP(G5,Table1[],3,FALSE)*100000
#   J11:J18 (Monodon)      = 0.9 * I11:I18 (Vannamei) -> Monodon uses a 0.9
#   factor versus the Vannamei baseline; the sheet has no separate table
#   for "Other", so it also uses the Vannamei baseline.
# =========================================================================
FEED_LOOKUP_TABLE = {
    3: 15.78, 4: 20, 5: 23.75, 6: 27, 7: 29.75, 8: 32, 9: 35.1, 10: 38,
    11: 40.7, 12: 43.2, 13: 45.5, 14: 47.6, 15: 49.5, 16: 51.2, 17: 52.7,
    18: 54, 19: 55.1, 20: 56, 21: 56.7, 22: 57.2, 23: 57.5, 24: 57.6,
    25: 57.5, 26: 57.2, 27: 56.7, 28: 56, 29: 55.1, 30: 54,
}
SPECIES_HARVEST_FACTOR = {"Vannamei": 1.0, "Monodon": 0.9, "Other": 1.0}

def _feed_rate_for_abw(abw):
    """Mirrors the Excel VLOOKUP(ABW, Table1[], 3, FALSE) lookup: exact match
    against the ABW(g) -> Feed/day(KG) reference table. ABW is rounded to
    the nearest whole gram and clamped to the table's 3-30g range, since
    the sheet's table only has whole-gram rows."""
    try:
        abw_val = float(abw)
    except (TypeError, ValueError):
        return None
    if abw_val <= 0:
        return None
    abw_int = max(3, min(30, round(abw_val)))
    return FEED_LOOKUP_TABLE.get(abw_int)

def calc_expected_harvest_and_survival(abw, feed_per_day, species):
    """Returns (Expect Harvest KG, Survival QTY), or (None, None) if ABW /
    Feed Per Day aren't usable numbers yet. Formulas match FCR.xlsx (see
    comment above the FEED_LOOKUP_TABLE definition)."""
    feed_rate = _feed_rate_for_abw(abw)
    if not feed_rate:
        return None, None
    try:
        feed_val = float(feed_per_day)
        abw_val = float(abw)
    except (TypeError, ValueError):
        return None, None
    if feed_val <= 0 or abw_val <= 0:
        return None, None
    factor = SPECIES_HARVEST_FACTOR.get(str(species).strip(), 1.0)
    survival_qty = (feed_val / feed_rate) * 100000 * factor
    expected_harvest_kg = survival_qty * abw_val / 1000
    return round(expected_harvest_kg, 2), round(survival_qty, 0)

def calc_survival_rate(survival_qty, density):
    """Returns Survival Rate = (Survival QTY / Density) * 100, rounded to a
    whole percent — or None if Density isn't a usable positive number
    (e.g. the user hasn't entered a Density yet) or Survival QTY isn't
    available. None means the "Survival Rate" cell is left blank rather
    than showing 0% or an error."""
    try:
        density_val = float(density)
    except (TypeError, ValueError):
        return None
    if density_val <= 0:
        return None
    try:
        survival_val = float(survival_qty)
    except (TypeError, ValueError):
        return None
    return round(survival_val / density_val * 100, 0)

COLUMN_ORDER = [
    "Timestamp", "Customer", "Farm Name with Code", "Zone", "Area",
    "Pond Number", "Date", "Species Culture", "Cycle Type",
    "DOC", "Density", "Feed Per Day", "ABW",
    "Expect Harvest (KG)", "Survival QTY", "Survival Rate",
    "Issues", "Water Color", "Grade", "Remark", "Technician",
    "Harvest Date", "Harvest Type", "Harvest KG", "Harvest ABW",
    "Harvest Date 2", "Harvest Type 2", "Harvest KG 2", "Harvest ABW 2",
    "Deleted",
    "Harvest Submitted Date",
]

# Columns shown/edited in the pond spreadsheet (the rest — Customer, Farm,
# Zone, Area, Pond, Technician, Timestamp — come from the selectors above
# the table and are attached automatically when a row is saved).
POND_COLS = ["Date", "DOC", "Species Culture", "Density", "Feed Per Day", "ABW",
             "Expect Harvest (KG)", "Survival QTY", "Survival Rate",
             "Cycle Type", "Issues", "Water Color", "Grade", "Remark"]

# =========================================================================
# COMPETITOR DETAILS / RETURN DETAILS — column layouts for their own
# Google Sheet tabs (kept separate from the main Pond Details tab since
# these are farm-level records, not per-pond ones).
# =========================================================================
COMPETITOR_COLUMN_ORDER = [
    "Timestamp", "Customer", "Farm Name with Code", "Zone", "Area", "Technician",
    "Date", "Competitor Feeds", "Competitor Health Care Products", "Image Links",
]

RETURN_COLUMN_ORDER = [
    "Timestamp", "Customer", "Farm Name with Code", "Zone", "Area", "Technician",
    "Date", "Remark",
]

# =========================================================================
# GOOGLE SHEETS BACKEND
# =========================================================================
def _gsheet_configured():
    return "gcp_service_account" in st.secrets and "gsheet" in st.secrets and "sheet_id" in st.secrets["gsheet"]

@st.cache_resource(show_spinner=False)
def get_worksheet():
    creds_dict = dict(st.secrets["gcp_service_account"])
    creds = Credentials.from_service_account_info(creds_dict, scopes=SCOPES)
    client = gspread.authorize(creds)
    sheet_id = st.secrets["gsheet"]["sheet_id"]
    worksheet_name = st.secrets["gsheet"].get("worksheet_name", "WaterQualityData")
    sh = client.open_by_key(sheet_id)
    try:
        ws = sh.worksheet(worksheet_name)
    except gspread.WorksheetNotFound:
        ws = sh.add_worksheet(title=worksheet_name, rows=2000, cols=len(COLUMN_ORDER) + 2)
        ws.append_row(COLUMN_ORDER, value_input_option="USER_ENTERED")
    # Make sure the header row matches what we expect (self-heals a blank sheet,
    # and adds any new columns — e.g. Harvest Date / Harvest Type / Harvest KG
    # / Harvest ABW / Harvest Date 2 / Harvest Type 2 / Harvest KG 2 /
    # Harvest ABW 2 / Expect Harvest (KG) / Survival QTY / Survival Rate /
    # Harvest Submitted Date — to a sheet that was created before they existed).
    header = ws.row_values(1)
    if header != COLUMN_ORDER:
        ws.update("A1", [COLUMN_ORDER])
    return ws

@st.cache_resource(show_spinner=False)
def get_competitor_worksheet():
    """Separate tab ('CompetitorDetails' by default) for the Competitor
    Details section — created/self-healed the same way as the main
    worksheet above, but with its own column layout."""
    creds_dict = dict(st.secrets["gcp_service_account"])
    creds = Credentials.from_service_account_info(creds_dict, scopes=SCOPES)
    client = gspread.authorize(creds)
    sheet_id = st.secrets["gsheet"]["sheet_id"]
    worksheet_name = st.secrets["gsheet"].get("competitor_worksheet_name", "CompetitorDetails")
    sh = client.open_by_key(sheet_id)
    try:
        ws = sh.worksheet(worksheet_name)
    except gspread.WorksheetNotFound:
        ws = sh.add_worksheet(title=worksheet_name, rows=2000, cols=len(COMPETITOR_COLUMN_ORDER) + 2)
        ws.append_row(COMPETITOR_COLUMN_ORDER, value_input_option="USER_ENTERED")
    header = ws.row_values(1)
    if header != COMPETITOR_COLUMN_ORDER:
        ws.update("A1", [COMPETITOR_COLUMN_ORDER])
    return ws

@st.cache_resource(show_spinner=False)
def get_return_worksheet():
    """Separate tab ('ReturnDetails' by default) for the Return Details
    section — created/self-healed the same way as the main worksheet
    above, but with its own column layout."""
    creds_dict = dict(st.secrets["gcp_service_account"])
    creds = Credentials.from_service_account_info(creds_dict, scopes=SCOPES)
    client = gspread.authorize(creds)
    sheet_id = st.secrets["gsheet"]["sheet_id"]
    worksheet_name = st.secrets["gsheet"].get("return_worksheet_name", "ReturnDetails")
    sh = client.open_by_key(sheet_id)
    try:
        ws = sh.worksheet(worksheet_name)
    except gspread.WorksheetNotFound:
        ws = sh.add_worksheet(title=worksheet_name, rows=2000, cols=len(RETURN_COLUMN_ORDER) + 2)
        ws.append_row(RETURN_COLUMN_ORDER, value_input_option="USER_ENTERED")
    header = ws.row_values(1)
    if header != RETURN_COLUMN_ORDER:
        ws.update("A1", [RETURN_COLUMN_ORDER])
    return ws

@st.cache_data(ttl=30, show_spinner=False)
def _load_data_cached(data_version, sheet_id):
    # Cached for 30 seconds so the page doesn't re-read the whole Google
    # Sheet several times on every widget interaction (that was what kept
    # the "Running" indicator on, especially on mobile connections).
    # Saves / deletes / harvest updates call bump_data_version(), which
    # changes data_version and forces a fresh read right away. Edits made
    # directly in the Google Sheet show up within the TTL (30 seconds).
    ws = get_worksheet()
    records = ws.get_all_records()
    df = pd.DataFrame(records)
    for c in COLUMN_ORDER:
        if c not in df.columns:
            df[c] = ""
    if len(df) > 0:
        df = df[COLUMN_ORDER]
    df = df.astype(str).replace("nan", "")
    return df

def bump_data_version():
    # A unique value (not +1) so the cache key is never shared with another
    # user's session, which could otherwise return their older cached copy.
    st.session_state["_data_version"] = uuid.uuid4().hex

def load_data():
    """Returns the sheet's data with any soft-deleted rows filtered out. The
    rows themselves are never removed from the Google Sheet — the Deleted
    column just flags them, so this is the single place that hides them
    from the rest of the app (pond dropdown, history table, full export)."""
    sheet_id = st.secrets["gsheet"]["sheet_id"]
    df = _load_data_cached(st.session_state.get("_data_version", 0), sheet_id)
    if "Deleted" in df.columns:
        is_deleted = df["Deleted"].astype(str).str.strip().str.lower().isin(["yes", "true", "1"])
        df = df[~is_deleted].reset_index(drop=True)
    return df

def mark_deleted_by_timestamp(timestamp):
    """Soft-delete: flag the row as Deleted='Yes' in the Google Sheet. The
    row and all its data stay in the sheet permanently for audit purposes —
    it just gets hidden from the app (see load_data above) so it disappears
    from the screen and never reappears, even after a refresh."""
    ws = get_worksheet()
    cell = ws.find(str(timestamp), in_column=1)
    if cell:
        deleted_col_index = COLUMN_ORDER.index("Deleted") + 1
        ws.update_cell(cell.row, deleted_col_index, "Yes")
        bump_data_version()

def mark_deleted_by_timestamps(timestamps):
    """Batched soft-delete for one or MANY rows at once (e.g. when someone
    selects several / all rows in the pond grid and deletes them together).
    Reads the sheet ONCE and flags every matching row with a SINGLE batched
    write, instead of one find + one update per row — deleting a whole
    pond's records one API call at a time could hit Google's per-minute API
    limit and fail halfway, leaving some rows deleted and some not.

    Returns the set of timestamps that are safe to remove from the screen:
    rows that were flagged now, plus rows that no longer exist in the sheet
    (or are already flagged as deleted). Raises if the Google Sheets call
    fails, so the caller can keep the rows on screen instead of hiding rows
    that were never actually flagged."""
    wanted = [str(t).strip() for t in timestamps if str(t).strip()]
    if not wanted:
        return set()
    ws = get_worksheet()
    deleted_col_index = COLUMN_ORDER.index("Deleted") + 1
    all_values = ws.get_all_values()

    # Timestamp -> sheet row numbers (1-based) not already flagged Deleted.
    ts_rows = {}
    for row_num, row_vals in enumerate(all_values[1:], start=2):
        if not row_vals:
            continue
        key = str(row_vals[0]).strip()
        if not key:
            continue
        already_deleted = (
            len(row_vals) >= deleted_col_index
            and str(row_vals[deleted_col_index - 1]).strip().lower() in ("yes", "true", "1")
        )
        if already_deleted:
            continue
        ts_rows.setdefault(key, []).append(row_num)

    updates = []
    for ts in wanted:
        rows_for_ts = ts_rows.get(ts)
        if rows_for_ts:
            row_num = rows_for_ts.pop(0)
            updates.append({
                "range": rowcol_to_a1(row_num, deleted_col_index),
                "values": [["Yes"]],
            })
    if updates:
        ws.batch_update(updates, value_input_option="USER_ENTERED")
    bump_data_version()
    return set(wanted)

def update_harvest_by_timestamp(timestamp, harvest_date, harvest_type, harvest_kg="", harvest_abw="", slot=1):
    """Writes Harvest Date/Type/KG/ABW onto the existing saved row that
    matches this Timestamp (i.e. an existing Pond Details record), instead
    of creating a brand-new row. Harvest KG and Harvest ABW are optional —
    an empty string just clears that cell. `slot` picks which set of
    Harvest columns to write: 1 -> "Harvest Date/Type/KG/ABW" (the first
    harvest), 2 -> "Harvest Date 2/Type 2/KG 2/ABW 2" (a second harvest for
    the same pond row, e.g. a partial harvest followed by a later one).

    Also stamps the single "Harvest Submitted Date" column with today's
    date every time this is called, regardless of slot — this tracks the
    date the most recent Harvest Details submission (Partial H or Full H)
    was actually made, and simply gets overwritten by whichever harvest
    submission (slot 1 or slot 2) happens most recently."""
    ws = get_worksheet()
    cell = ws.find(str(timestamp), in_column=1)
    if not cell:
        return False
    suffix = "" if slot == 1 else " 2"
    harvest_date_col = COLUMN_ORDER.index(f"Harvest Date{suffix}") + 1
    harvest_type_col = COLUMN_ORDER.index(f"Harvest Type{suffix}") + 1
    harvest_kg_col = COLUMN_ORDER.index(f"Harvest KG{suffix}") + 1
    harvest_abw_col = COLUMN_ORDER.index(f"Harvest ABW{suffix}") + 1
    harvest_submitted_col = COLUMN_ORDER.index("Harvest Submitted Date") + 1
    # One batched request instead of 5 separate update_cell calls (much
    # faster on slow mobile connections). Harvest Date/Type/KG/ABW are
    # adjacent columns, so they go in a single range.
    ws.batch_update(
        [
            {
                "range": f"{rowcol_to_a1(cell.row, harvest_date_col)}:{rowcol_to_a1(cell.row, harvest_abw_col)}",
                "values": [[harvest_date, harvest_type, harvest_kg, harvest_abw]],
            },
            {
                "range": rowcol_to_a1(cell.row, harvest_submitted_col),
                "values": [[date.today().isoformat()]],
            },
        ],
        value_input_option="USER_ENTERED",
    )
    bump_data_version()
    return True

def append_record(record):
    ws = get_worksheet()
    row = [str(record.get(c, "")) for c in COLUMN_ORDER]
    ws.append_row(row, value_input_option="USER_ENTERED")
    bump_data_version()

def append_records(records):
    """Append several records to the sheet in a single batched call."""
    if not records:
        return
    ws = get_worksheet()
    rows = [[str(r.get(c, "")) for c in COLUMN_ORDER] for r in records]
    ws.append_rows(rows, value_input_option="USER_ENTERED")
    bump_data_version()

def append_competitor_record(record):
    """Appends one row to the CompetitorDetails tab."""
    ws = get_competitor_worksheet()
    row = [str(record.get(c, "")) for c in COMPETITOR_COLUMN_ORDER]
    ws.append_row(row, value_input_option="USER_ENTERED")

def append_return_record(record):
    """Appends one row to the ReturnDetails tab."""
    ws = get_return_worksheet()
    row = [str(record.get(c, "")) for c in RETURN_COLUMN_ORDER]
    ws.append_row(row, value_input_option="USER_ENTERED")

def update_record_by_timestamp(timestamp, record):
    ws = get_worksheet()
    cell = ws.find(str(timestamp), in_column=1)
    row = [str(record.get(c, "")) for c in COLUMN_ORDER]
    if cell:
        end_a1 = rowcol_to_a1(cell.row, len(COLUMN_ORDER))
        ws.update(f"A{cell.row}:{end_a1}", [row], value_input_option="USER_ENTERED")
    else:
        ws.append_row(row, value_input_option="USER_ENTERED")
    bump_data_version()

def delete_record_by_timestamp(timestamp):
    ws = get_worksheet()
    cell = ws.find(str(timestamp), in_column=1)
    if cell:
        ws.delete_rows(cell.row)
        bump_data_version()

def to_number(value, as_int=False):
    value = str(value).strip()
    if value == "" or value.lower() == "nan":
        return 0 if as_int else 0.0
    try:
        return int(float(value)) if as_int else float(value)
    except ValueError:
        return 0 if as_int else 0.0

# =========================================================================
# IMAGE UPLOAD (imgbb)
# Used by the Competitor Details section to store multiple uploaded images.
# Google Sheets cells can't hold binary data, and Google service accounts
# don't get their own Drive storage quota (uploading as the service
# account fails with "storageQuotaExceeded", and Shared Drives require a
# paid Google Workspace plan) — so images are instead uploaded to imgbb
# (https://imgbb.com), a free image-hosting service with a simple API and
# no billing/Workspace requirement. The resulting public image URL is what
# actually gets written into the sheet cell.
#
# Required secret: [imgbb] api_key = "..." — get a free key at
# https://api.imgbb.com/ (sign in, click "Get API key"). Without it, image
# uploads are skipped (a warning is shown) but the rest of the Competitor
# Details record still saves fine.
# =========================================================================
IMGBB_UPLOAD_URL = "https://api.imgbb.com/1/upload"

def _imgbb_configured():
    return "imgbb" in st.secrets and "api_key" in st.secrets["imgbb"]

def upload_image(uploaded_file):
    """Uploads a single st.file_uploader file to imgbb and returns its
    public image URL — or None (with a small warning shown) if the upload
    didn't succeed. Never raises, so a failed image upload can't block
    saving the rest of the Competitor Details record."""
    if not _imgbb_configured():
        st.warning(
            f"⚠️ Image hosting isn't configured yet (missing [imgbb] api_key in secrets) — "
            f"'{uploaded_file.name}' was not uploaded."
        )
        return None
    try:
        api_key = st.secrets["imgbb"]["api_key"]
        b64_data = base64.b64encode(uploaded_file.getvalue()).decode("utf-8")
        resp = requests.post(
            IMGBB_UPLOAD_URL,
            data={"key": api_key, "image": b64_data, "name": uploaded_file.name},
            timeout=30,
        )
        resp.raise_for_status()
        payload = resp.json()
        if payload.get("success") and payload.get("data", {}).get("url"):
            return payload["data"]["url"]
        st.warning(f"⚠️ Could not upload image '{uploaded_file.name}': {payload}")
        return None
    except Exception as e:
        st.warning(f"⚠️ Could not upload image '{uploaded_file.name}': {e}")
        return None

def upload_images(uploaded_files):
    """Uploads every file in uploaded_files (a list from a multi-file
    st.file_uploader) and returns the list of public URLs that actually
    succeeded."""
    links = []
    for f in (uploaded_files or []):
        link = upload_image(f)
        if link:
            links.append(link)
    return links

# =========================================================================
# HARVEST ALERT EMAIL
# Sends a "New Harvest Record Alert" email via Gmail SMTP whenever a
# harvest (Partial H or Full H) is successfully submitted. Configured
# through st.secrets, same pattern as the Google Sheets credentials above
# — see the [email] block documented in the setup notice below. If it's
# not configured, this quietly no-ops (the harvest itself still saves
# fine) instead of blocking the save or crashing the app.
# =========================================================================
HARVEST_ALERT_RECIPIENT = ["methmaduanjitha1@gmail.com", "anjimk77@gmail.com","mdeepikasandamalisilva@gmail.com","nmpcfernando@gmail.com","kmnaquaacc@gmail.com"]

def _email_configured():
    return "email" in st.secrets and "sender_email" in st.secrets["email"] and "app_password" in st.secrets["email"]

def _farm_pond_status_summary(customer, farm):
    """Internal helper for the harvest alert email only (not used anywhere
    else in the app). Loads this Customer + Farm's saved records fresh from
    the Google Sheet, computes each row's live DOC Today, and returns
    (still_running, partial_harvest) — two lists of {"pond", "doc_today"}
    dicts, one entry per pond:
      - still_running: EVERY pond that doesn't have a "Full H" recorded on
        its LATEST saved row yet — this includes ponds that already have
        a "Partial H" recorded (a pond isn't done "running" just because
        it had a partial harvest; it's only done once a Full H lands).
      - partial_harvest: "Partial H" recorded in slot 1 or 2 of ANY of
        that pond's saved rows, and no "Full H" recorded on that pond's
        latest row. A pond in this list is therefore ALSO in
        still_running, not instead of it.
    Partial H is checked across ALL of a pond's saved rows, not just its
    latest one — a harvest is written onto whichever row happened to be
    "latest" at the moment it was submitted, and that row is no longer
    the pond's latest once a newer water-quality row gets added
    afterwards, so checking only the latest row was missing
    already-recorded Partial H's. Full H detection is intentionally left
    checking only the pond's latest row (unchanged/original behavior).
    DOC Today is taken from the pond's most recent row."""
    still_running, partial_harvest = [], []
    df = load_data()
    required = {"Customer", "Farm Name with Code", "Pond Number", "Date"}
    if len(df) == 0 or not required.issubset(df.columns):
        return still_running, partial_harvest
    df = df[(df["Customer"] == customer) & (df["Farm Name with Code"] == farm)].copy()
    if len(df) == 0:
        return still_running, partial_harvest

    df["_ParsedDate"] = pd.to_datetime(df["Date"], errors="coerce")

    def _doc_today_for_row(row):
        if str(row.get("Cycle Type") or "").strip() == "Soon to be":
            return "0"
        parsed = row.get("_ParsedDate")
        if pd.isna(parsed):
            return ""
        try:
            doc_num = int(float(row.get("DOC")))
        except (TypeError, ValueError):
            return ""
        days_passed = (pd.Timestamp(date.today()) - parsed).days
        return str(doc_num + days_passed)

    df["DOC Today"] = df.apply(_doc_today_for_row, axis=1)

    latest_per_pond = (
        df.dropna(subset=["_ParsedDate"])
        .sort_values("_ParsedDate")
        .groupby("Pond Number", as_index=False)
        .last()
    )

    for _, latest_row in latest_per_pond.iterrows():
        pond = str(latest_row.get("Pond Number") or "").strip()
        if not pond:
            continue
        doc_today = str(latest_row.get("DOC Today") or "").strip()

        # Full H: only checked on the pond's latest row (unchanged/original
        # behavior).
        latest_h1 = str(latest_row.get("Harvest Type") or "").strip()
        latest_h2 = str(latest_row.get("Harvest Type 2") or "").strip()
        has_full = (latest_h1 == "Full H") or (latest_h2 == "Full H")

        # Partial H: checked across EVERY saved row for this pond, since a
        # Partial H can be written onto an earlier row that's no longer
        # the pond's latest once a newer water-quality row gets added.
        pond_rows = df[df["Pond Number"] == pond]
        h1_vals = pond_rows.get("Harvest Type", pd.Series(dtype=str)).astype(str).str.strip()
        h2_vals = pond_rows.get("Harvest Type 2", pd.Series(dtype=str)).astype(str).str.strip()
        has_partial = (h1_vals == "Partial H").any() or (h2_vals == "Partial H").any()

        if has_full:
            continue
        # Still Running = every pond without a Full H yet, including ones
        # that already have a Partial H recorded.
        still_running.append({"pond": pond, "doc_today": doc_today})
        if has_partial:
            partial_harvest.append({"pond": pond, "doc_today": doc_today})

    return still_running, partial_harvest

def _farm_all_ponds_full_harvested(customer, farm):
    """True only when EVERY saved pond of this Customer + Farm has "Full H"
    on its latest row. Used only by the harvest alert email."""
    df = load_data()
    required = {"Customer", "Farm Name with Code", "Pond Number", "Date"}
    if len(df) == 0 or not required.issubset(df.columns):
        return False
    df = df[(df["Customer"] == customer) & (df["Farm Name with Code"] == farm)]
    all_ponds = {str(p).strip() for p in df["Pond Number"]} - {""}
    dated = df[pd.to_datetime(df["Date"], errors="coerce").notna()]
    dated_ponds = {str(p).strip() for p in dated["Pond Number"]} - {""}
    # A pond with no readable Date can't be checked, so don't claim "all".
    if not all_ponds or all_ponds != dated_ponds:
        return False
    still_running, _ = _farm_pond_status_summary(customer, farm)
    return not still_running

def send_harvest_alert(customer, farm, pond_numbers, harvest_type, harvest_date,
                        harvest_kg="", harvest_abw=""):
    """Best-effort email notification, sent once per Harvest Details
    submission — a single submission can now cover several ponds at once
    (e.g. "Full H from 3 ponds"), so `pond_numbers` is a list of every pond
    number included in that submission, and harvest_kg / harvest_abw are
    the single shared values entered for the whole batch. Returns
    (success: bool, message: str) so the caller can show a small status
    note without ever blocking or failing the harvest save itself."""
    if not _email_configured():
        return False, "Email alerts aren't configured yet (missing [email] secrets)."

    sender_email = st.secrets["email"]["sender_email"]
    app_password = st.secrets["email"]["app_password"]

    pond_numbers = list(pond_numbers or [])
    pond_count = len(pond_numbers)
    pond_list_str = ", ".join(pond_numbers) if pond_numbers else "(none)"

    subject = f"New Harvest Record Alert - {harvest_type} - {pond_count} Pond(s)"
    lines = [
        "A new harvest record has been submitted.",
        "",
        "Harvest Record Details:",
        f"Customer: {customer}",
        f"Farm: {farm}",
        f"Harvest Type: {harvest_type}",
        f"{harvest_type} from {pond_count} pond(s): {pond_list_str}",
        f"Harvest Date: {harvest_date}",
    ]
    if str(harvest_kg).strip():
        lines.append(f"Harvest KG: {harvest_kg}")
    if str(harvest_abw).strip():
        lines.append(f"Harvest ABW: {harvest_abw}")

    still_running, partial_harvest = _farm_pond_status_summary(customer, farm)
    lines.append("")
    lines.append(f"Farm Status Summary - {farm}:")
    lines.append(f"Still Running Ponds: {len(still_running)}")
    lines.append(f"Partially Harvested Ponds (awaiting Full Harvest): {len(partial_harvest)}")
    if still_running:
        lines.append("")
        lines.append("Still Running - Pond No. (DOC Today):")
        for item in still_running:
            lines.append(f"  - Pond {item['pond']}: DOC Today {item['doc_today']}")
    if partial_harvest:
        lines.append("")
        lines.append("Partially Harvested, No Full Harvest Yet - Pond No. (DOC Today):")
        for item in partial_harvest:
            lines.append(f"  - Pond {item['pond']}: DOC Today {item['doc_today']}")

    lines.append("")
    lines.append("- KMN Aqua Services Water Quality & Harvest Details Monitoring System")

    # Only when this Full H completes the whole farm: special subject and
    # action notice. All other harvest emails stay exactly as before.
    if harvest_type == "Full H" and _farm_all_ponds_full_harvested(customer, farm):
        action = ("All Ponds Harvested – Stop Further Feed Supply, "
                  "Finalize Billing & Collect Outstanding Payment.")
        subject = f"{action.rstrip('.')} - {farm}"
        lines = [action, f"All ponds of {farm} are now Full Harvested.", ""] + lines

    body = "\n".join(lines)

    msg = MIMEText(body)
    msg["Subject"] = subject
    msg["From"] = sender_email
    msg["To"] = ", ".join(HARVEST_ALERT_RECIPIENT)

    try:
        with smtplib.SMTP_SSL("smtp.gmail.com", 465) as server:
            server.login(sender_email, app_password)
            server.sendmail(sender_email, HARVEST_ALERT_RECIPIENT, msg.as_string())
        return True, "Alert email sent."
    except Exception as e:
        return False, f"Could not send alert email: {e}"

# =========================================================================
# COMPETITOR DETAILS ALERT EMAIL
# Sends a "Competitor Product Detective Alert" email whenever a Competitor
# Details record is submitted. Same best-effort pattern as the harvest
# alert above — never blocks or fails the save itself.
# =========================================================================
COMPETITOR_ALERT_RECIPIENTS = ["methmaduanjitha1@gmail.com", "nmpcfernando@gmail.com"]

def send_competitor_alert(customer, farm, zone, area, technician, comp_date,
                           competitor_feeds, competitor_health, image_links):
    if not _email_configured():
        return False, "Email alerts aren't configured yet (missing [email] secrets)."

    sender_email = st.secrets["email"]["sender_email"]
    app_password = st.secrets["email"]["app_password"]

    subject = f"Competitor Product Detective Alert - {farm}"
    lines = [
        "A new Competitor Details record has been submitted.",
        "",
        "Competitor Details:",
        f"Customer: {customer}",
        f"Farm: {farm}",
        f"Zone: {zone}",
        f"Area: {area}",
        f"Technician: {technician}",
        f"Date: {comp_date}",
        f"Competitor Feeds: {competitor_feeds}",
        f"Competitor Health Care Products: {competitor_health}",
    ]
    if image_links:
        lines.append(f"Images Attached: {len(image_links)}")
        for link in image_links:
            lines.append(f"  - {link}")
    else:
        lines.append("Images Attached: None")

    lines.append("")
    lines.append("- KMN Aqua Services Water Quality & Harvest Details Monitoring System")
    body = "\n".join(lines)

    msg = MIMEText(body)
    msg["Subject"] = subject
    msg["From"] = sender_email
    msg["To"] = ", ".join(COMPETITOR_ALERT_RECIPIENTS)

    try:
        with smtplib.SMTP_SSL("smtp.gmail.com", 465) as server:
            server.login(sender_email, app_password)
            server.sendmail(sender_email, COMPETITOR_ALERT_RECIPIENTS, msg.as_string())
        return True, "Alert email sent."
    except Exception as e:
        return False, f"Could not send alert email: {e}"

# =========================================================================
# RETURN DETAILS ALERT EMAIL
# Sends a "Return Available Alert" email whenever a Return Details record
# is submitted. Same best-effort pattern as the other alerts above.
# =========================================================================
RETURN_ALERT_RECIPIENTS = ["methmaduanjitha1@gmail.com", "nmpcfernando@gmail.com"]

def send_return_alert(customer, farm, zone, area, technician, return_date, remark):
    if not _email_configured():
        return False, "Email alerts aren't configured yet (missing [email] secrets)."

    sender_email = st.secrets["email"]["sender_email"]
    app_password = st.secrets["email"]["app_password"]

    subject = f"Return Available Alert - {farm}"
    lines = [
        "A new Return Details record has been submitted.",
        "",
        "Return Details:",
        f"Customer: {customer}",
        f"Farm: {farm}",
        f"Zone: {zone}",
        f"Area: {area}",
        f"Technician: {technician}",
        f"Date: {return_date}",
        f"Remark: {remark}" if str(remark).strip() else "Remark: (none)",
        "",
        "- KMN Aqua Services Water Quality & Harvest Details Monitoring System",
    ]
    body = "\n".join(lines)

    msg = MIMEText(body)
    msg["Subject"] = subject
    msg["From"] = sender_email
    msg["To"] = ", ".join(RETURN_ALERT_RECIPIENTS)

    try:
        with smtplib.SMTP_SSL("smtp.gmail.com", 465) as server:
            server.login(sender_email, app_password)
            server.sendmail(sender_email, RETURN_ALERT_RECIPIENTS, msg.as_string())
        return True, "Alert email sent."
    except Exception as e:
        return False, f"Could not send alert email: {e}"

# =========================================================================
# GOOGLE SHEETS SETUP CHECK
# =========================================================================
if not _gsheet_configured():
    st.error("❌ Google Sheets is not configured yet.")
    with st.expander("⚙️ How to connect this app to a Google Sheet", expanded=True):
        st.markdown(
            "1. Create a Google Cloud project, enable the **Google Sheets API** and "
            "**Google Drive API**, and create a **Service Account**.\n"
            "2. Create a JSON key for that service account and copy its contents.\n"
            "3. Create a Google Sheet, and share it (Editor access) with the service "
            "account's `client_email` address.\n"
            "4. Add the following to your app's `.streamlit/secrets.toml`:\n"
        )
        st.code(
            '[gcp_service_account]\n'
            'type = "service_account"\n'
            'project_id = "..."\n'
            'private_key_id = "..."\n'
            'private_key = "-----BEGIN PRIVATE KEY-----\\n...\\n-----END PRIVATE KEY-----\\n"\n'
            'client_email = "...@....iam.gserviceaccount.com"\n'
            'client_id = "..."\n'
            'auth_uri = "https://accounts.google.com/o/oauth2/auth"\n'
            'token_uri = "https://oauth2.googleapis.com/token"\n'
            'auth_provider_x509_cert_url = "https://www.googleapis.com/oauth2/v1/certs"\n'
            'client_x509_cert_url = "..."\n\n'
            '[gsheet]\n'
            'sheet_id = "the-id-from-the-sheet-url"\n'
            'worksheet_name = "WaterQualityData"\n'
            '# Optional — separate tabs for the Competitor / Return sections;\n'
            '# they default to these names if not set:\n'
            'competitor_worksheet_name = "CompetitorDetails"\n'
            'return_worksheet_name = "ReturnDetails"\n\n'
            '[imgbb]\n'
            '# Required for Competitor Details image uploads — free key from\n'
            '# https://api.imgbb.com/ (Google service accounts have no Drive\n'
            '# storage quota of their own, so images are hosted on imgbb instead).\n'
            'api_key = "..."\n',
            language="toml",
        )
    st.stop()

try:
    get_worksheet()
except Exception as e:
    st.error(f"❌ Could not connect to the Google Sheet. Check your secrets and sharing settings.\n\n{e}")
    st.stop()

# =========================================================================
# LOAD CUSTOMER LIST
# =========================================================================
@st.cache_data
def load_customer_data():
    return pd.read_excel(CUSTOMER_FILE)

try:
    customer_df = load_customer_data()
except Exception as e:
    st.error(f"❌ Could not load '{CUSTOMER_FILE}'. Make sure it's in the app folder. ({e})")
    st.stop()

REQUIRED_COLS = ["Customer Name", "Farm Name with Code", "Zone", "Area"]
missing_cols = [c for c in REQUIRED_COLS if c not in customer_df.columns]
if missing_cols:
    st.error(f"❌ 'Customer List.xlsx' is missing required column(s): {', '.join(missing_cols)}")
    st.stop()

for _col in REQUIRED_COLS:
    customer_df[_col] = customer_df[_col].apply(
        lambda v: "" if pd.isna(v) else (str(int(v)) if isinstance(v, float) and v.is_integer() else str(v))
    )

all_customers = sorted(customer_df["Customer Name"].replace("", pd.NA).dropna().unique().tolist())
all_zones = sorted(customer_df["Zone"].replace("", pd.NA).dropna().unique().tolist())
all_areas = sorted(customer_df["Area"].replace("", pd.NA).dropna().unique().tolist())

# =========================================================================
# EXISTING PONDS LOOKUP
# =========================================================================
def get_existing_ponds(customer, farm):
    df = load_data()
    required = {"Customer", "Farm Name with Code", "Pond Number"}
    if len(df) > 0 and required.issubset(df.columns):
        farm_hist = df[(df["Customer"] == customer) & (df["Farm Name with Code"] == farm)]
        if len(farm_hist) > 0:
            return sorted(
                [p for p in farm_hist["Pond Number"].dropna().unique().tolist() if str(p).strip() != ""]
            )
    return []

# =========================================================================
# STEP 1: CUSTOMER
# =========================================================================
st.subheader("📋 Enter Water Quality Data")

col1, col2 = st.columns(2)
with col1:
    customer = st.selectbox("Customer Name *", all_customers, key="customer_select")

farm_options = sorted(
    customer_df.loc[customer_df["Customer Name"] == customer, "Farm Name with Code"]
    .dropna().unique().tolist()
)
if not farm_options:
    farm_options = ["-- No farms found for this customer --"]

with col2:
    farm = st.selectbox("Farm Name with Code *", farm_options, key=f"farm_select_{customer}")

farm_row_match = customer_df[
    (customer_df["Customer Name"] == customer) & (customer_df["Farm Name with Code"] == farm)
]
if len(farm_row_match) > 0 and "Marketing Manager" in customer_df.columns:
    mm = farm_row_match.iloc[0].get("Marketing Manager", "")
    if str(mm).strip():
        st.caption(f"Marketing Manager: {mm}")

# =========================================================================
# STEP 2: ZONE / AREA
# =========================================================================
default_zone = farm_row_match.iloc[0]["Zone"] if len(farm_row_match) > 0 else (all_zones[0] if all_zones else "")
default_area = farm_row_match.iloc[0]["Area"] if len(farm_row_match) > 0 else (all_areas[0] if all_areas else "")

col3, col4 = st.columns(2)
with col3:
    zone_index = all_zones.index(default_zone) if default_zone in all_zones else 0
    zone = st.selectbox("Zone *", all_zones, index=zone_index, key=f"zone_select_{farm}")
with col4:
    area_index = all_areas.index(default_area) if default_area in all_areas else 0
    area = st.selectbox("Area *", all_areas, index=area_index, key=f"area_select_{farm}")

# =========================================================================
# STEP 3: TECHNICIAN
# =========================================================================
technician = st.selectbox("Technician *", TECHNICIAN_OPTIONS, key="technician_select")

# =========================================================================
# POND LAYOUT — one card per Pond Number (that pond's most recent saved
# record) for the selected Customer + Farm. (Moved up: now shown right
# after "Enter Water Quality Data" and before "Pond Details".) Same cards
# as the manager app (manager.py): big DOC Today / Full H / Soon to be
# status, Stocking Density, L.V.D (that pond's own saved Date), Feed/Day,
# ABW, Expecting Harvest (KG) / Harvest Weight, Survival Rate, Issues, and
# the pond's Total Harvest KG. Always reads fresh from the Google Sheet
# via load_data(), so it reflects new saves, direct Sheet edits and
# soft-deletes. View only — nothing here writes to the Sheet.
# =========================================================================
import re

st.markdown("---")
st.markdown(f"#### 🟦 Pond Layout — {farm}")

df_farm_summary = load_data()
_farm_required = {"Customer", "Farm Name with Code"}
if len(df_farm_summary) > 0 and _farm_required.issubset(df_farm_summary.columns):
    df_farm_summary = df_farm_summary[
        (df_farm_summary["Customer"] == customer) & (df_farm_summary["Farm Name with Code"] == farm)
    ].copy()
else:
    df_farm_summary = pd.DataFrame(columns=COLUMN_ORDER)

if len(df_farm_summary) > 0 and "Pond Number" in df_farm_summary.columns and "Date" in df_farm_summary.columns:

    # "DOC Today" = this row's saved DOC + however many days have passed
    # between its Date and today. Rows whose Cycle Type is "Soon to be"
    # stay 0. A row with a Full Harvest stops advancing at its Full
    # Harvest date.
    def _compute_doc_today(row):
        if str(row.get("Cycle Type") or "").strip() == "Soon to be":
            return "0"
        parsed = pd.to_datetime(row.get("Date"), errors="coerce")
        if pd.isna(parsed):
            return ""
        try:
            doc_num = int(float(row.get("DOC")))
        except (TypeError, ValueError):
            return ""
        _t2 = str(row.get("Harvest Type 2", "")).strip().lower()
        _t1 = str(row.get("Harvest Type", "")).strip().lower()
        _full_harvest_date_str = ""
        if "full" in _t2:
            _full_harvest_date_str = str(row.get("Harvest Date 2", "")).strip()
        elif "full" in _t1:
            _full_harvest_date_str = str(row.get("Harvest Date", "")).strip()
        if _full_harvest_date_str:
            _full_harvest_date = pd.to_datetime(_full_harvest_date_str, errors="coerce")
            if pd.notna(_full_harvest_date):
                return str(doc_num + (_full_harvest_date - parsed).days)
        days_passed = (pd.Timestamp(date.today()) - parsed).days
        return str(doc_num + days_passed)

    df_farm_summary["DOC Today"] = df_farm_summary.apply(_compute_doc_today, axis=1)

    # ---- Current-season helpers ------------------------------------------
    # A pond can be re-stocked after a Full H (new season) while its old
    # rows stay in the Sheet. A pond's history is cut at its LAST Full H:
    # only rows saved AFTER it belong to the current season.
    def _current_season_rows(group):
        g = group.sort_values("Timestamp", kind="mergesort").reset_index(drop=True)
        full_flag = (
            g["Harvest Type"].astype(str).str.lower().str.contains("full")
            | g["Harvest Type 2"].astype(str).str.lower().str.contains("full")
        )
        full_positions = [i for i, f in enumerate(full_flag.tolist()) if f]
        if full_positions:
            g = g.iloc[full_positions[-1] + 1:]
        return g

    def _has_partial_current_season(group):
        g = _current_season_rows(group)
        return bool((
            g["Harvest Type"].astype(str).str.lower().str.contains("partial")
            | g["Harvest Type 2"].astype(str).str.lower().str.contains("partial")
        ).any())

    _pond_latest = (
        df_farm_summary.assign(_PondSortDate=pd.to_datetime(df_farm_summary["Date"], errors="coerce"))
        .dropna(subset=["_PondSortDate"])
        .sort_values("_PondSortDate")
        .groupby("Pond Number", as_index=False)
        .last()
        .sort_values("Pond Number")
    )

    def _escape_html_pond(v):
        return str(v).replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;")

    def _pond_harvest_type(prow):
        return str(prow.get("Harvest Type 2", "")).strip() or str(prow.get("Harvest Type", "")).strip()

    # A pond keeps showing Partial H if it had a Partial harvest in its
    # CURRENT SEASON (rows after its last Full H) — not just its most
    # recent row. Full H only reflects the pond's latest record.
    _partial_history_by_pond = {
        _pn: _has_partial_current_season(_g)
        for _pn, _g in df_farm_summary.groupby("Pond Number")
    }

    # A Harvest KG cell is normally a plain number, but a multi-pond
    # harvest is entered as the COMBINED total with the pond count in
    # brackets, e.g. "2000 (2)" -> each pond's share = 2000 / 2 = 1000.
    def _parse_pond_harvest_kg(raw_value):
        _s = str(raw_value).strip()
        if not _s:
            return float("nan")
        _match = re.match(r"^([\d,]+(?:\.\d+)?)\s*\(\s*(\d+)\s*\)\s*$", _s)
        if _match:
            _total = pd.to_numeric(_match.group(1).replace(",", ""), errors="coerce")
            _count = pd.to_numeric(_match.group(2), errors="coerce")
            if pd.notna(_total) and pd.notna(_count) and _count > 0:
                return _total / _count
            return float("nan")
        return pd.to_numeric(_s.replace(",", ""), errors="coerce")

    # Total Harvest KG per pond — summed across every harvest slot (with a
    # filled-in Type) of the pond's CURRENT season rows.
    def _harvest_kg_sum_row(row):
        _row_total = 0.0
        _t1 = str(row.get("Harvest Type", "")).strip()
        _kg1 = _parse_pond_harvest_kg(row.get("Harvest KG", ""))
        if _t1 and pd.notna(_kg1):
            _row_total += _kg1
        _t2 = str(row.get("Harvest Type 2", "")).strip()
        _kg2 = _parse_pond_harvest_kg(row.get("Harvest KG 2", ""))
        if _t2 and pd.notna(_kg2):
            _row_total += _kg2
        return _row_total

    # The "Total: X KG" on a card counts the harvests of the pond's CURRENT
    # season only, so a restocked pond doesn't carry the previous season's
    # harvest total.
    def _display_season_rows(group):
        g = group.sort_values("Timestamp", kind="mergesort").reset_index(drop=True)
        _full_flag = (
            g["Harvest Type"].astype(str).str.lower().str.contains("full")
            | g["Harvest Type 2"].astype(str).str.lower().str.contains("full")
        )
        _full_pos = [i for i, f in enumerate(_full_flag.tolist()) if f]
        if not _full_pos:
            return g
        if _full_pos[-1] == len(g) - 1:
            _start = _full_pos[-2] + 1 if len(_full_pos) > 1 else 0
            return g.iloc[_start:]
        return g.iloc[_full_pos[-1] + 1:]

    _total_harvest_kg_by_pond = {
        _pn: sum(_harvest_kg_sum_row(_r) for _, _r in _display_season_rows(_g).iterrows())
        for _pn, _g in df_farm_summary.groupby("Pond Number")
    }

    def _pond_status(prow):
        _pond_no_status = prow.get("Pond Number", "")
        _h_type_lower = _pond_harvest_type(prow).lower()
        _has_partial_history = bool(_partial_history_by_pond.get(_pond_no_status, False))
        if "full" in _h_type_lower:
            return "Full H"
        elif "partial" in _h_type_lower or _has_partial_history:
            return "Partial H"
        elif str(prow.get("Cycle Type", "")).strip() == "Soon to be":
            return "Soon to be"
        else:
            return "Running"

    def _pond_box_color(prow):
        _status = _pond_status(prow)
        if _status == "Partial H":
            return "#fff3cd"  # yellow — Partial Harvest
        elif _status == "Full H":
            return "#d4edda"  # green — Full Harvest
        elif _status == "Soon to be":
            return "#e2e2e2"  # gray — cycle hasn't started yet
        else:
            return "#eaf4ff"  # default blue — no harvest yet

    def _species_letter(prow):
        _species = str(prow.get("Species Culture", "")).strip().lower()
        if "vannamei" in _species:
            return "V"
        elif "monodon" in _species:
            return "M"
        else:
            return ""

    _pond_boxes_html = ""
    for _, _prow in _pond_latest.iterrows():
        _pond_no = _escape_html_pond(_prow.get("Pond Number", ""))
        _box_color = _pond_box_color(_prow)
        _status_box = _pond_status(_prow)

        # ---- Detail lines shown on every card: Stocking Density, L.V.D
        # (this pond's own saved Date), Feed/Day, ABW.
        _density_val = pd.to_numeric(_prow.get("Density", ""), errors="coerce")
        _density_str = f"{_density_val:,.0f}" if pd.notna(_density_val) else "-"
        _lvd_str = _escape_html_pond(str(_prow.get("Date", "")).strip() or "-")
        _feed_day_str = _escape_html_pond(_prow.get("Feed Per Day", "") or "-")
        _abw_str = _escape_html_pond(_prow.get("ABW", "") or "-")
        _extra_details_html = (
            "<div style='font-size:0.85rem;color:#333;text-align:left;width:100%;"
            "padding:0 8px;margin-top:4px;line-height:1.4;'>"
            f"<div>Stocking Density - {_density_str}</div>"
            f"<div>L.V.D - {_lvd_str}</div>"
            f"<div>Feed/Day - {_feed_day_str} &nbsp;|&nbsp; ABW - {_abw_str}</div>"
            "</div>"
        )

        # Issues (from this pond's latest saved record) — shown at the
        # bottom inside the box, issue text in red.
        _issues_val = str(_prow.get("Issues", "")).strip()
        _issues_html = (
            "<div style='margin-top:auto;width:100%;text-align:center;font-size:0.85rem;"
            "font-weight:bold;border-top:1px dashed #bbb;padding-top:3px;'>"
            "<span style='color:#333;'></span>"
            f"<span style='color:red;'>{_escape_html_pond(_issues_val)}</span></div>"
            if _issues_val and _issues_val.lower() != "nan" else ""
        )

        if _status_box == "Full H":
            # Full H ponds: show "Full H" + its Harvest Date, plus the
            # pond's Total Harvest KG instead of DOC Today.
            _h_date = str(_prow.get("Harvest Date 2", "")).strip() or str(_prow.get("Harvest Date", "")).strip()
            _h_date = _escape_html_pond(_h_date or "-")
            _total_kg_box = _total_harvest_kg_by_pond.get(_prow.get("Pond Number", ""), 0)
            _total_kg_html = (
                f"<div style='font-size:0.75rem;color:#333;'>Total: {_total_kg_box:,.2f} KG</div>"
                if _total_kg_box else ""
            )
            _box_middle_html = (
                "<div style='font-size:1.2rem;font-weight:bold;color:red;'>Full H</div>"
                f"<div style='font-size:0.75rem;color:#333;'>Harvest Date - {_h_date}</div>"
                f"{_total_kg_html}"
            )
        elif _status_box == "Soon to be":
            _box_middle_html = (
                "<div style='font-size:1.1rem;font-weight:bold;color:#555;'>Soon to be</div>"
            )
        else:
            # Running / Partial H ponds: DOC Today number, with the pond's
            # Started Date (today minus DOC Today days) under it. Partial H
            # ponds also show the Total Harvest KG so far.
            if _status_box == "Partial H":
                _total_kg_box = _total_harvest_kg_by_pond.get(_prow.get("Pond Number", ""), 0)
                _total_kg_html = (
                    f"<div style='font-size:0.7rem;color:#333;'>Total: {_total_kg_box:,.2f} KG</div>"
                    if _total_kg_box else ""
                )
            else:
                _total_kg_html = ""

            _doc_today_raw = _prow.get("DOC Today", "")
            _doc_today_val = _escape_html_pond(_doc_today_raw or "-")
            try:
                _started_date = (
                    pd.Timestamp(date.today()) - pd.Timedelta(days=int(float(_doc_today_raw)))
                ).strftime("%Y-%m-%d")
            except (TypeError, ValueError):
                _started_label = "Started on ---"
                _started_date = None
            if _started_date is not None:
                _started_label = f"Started on {_started_date}"
            _box_middle_html = (
                f"<div style='font-size:1.4rem;font-weight:bold;color:red;'>{_doc_today_val}</div>"
                f"<div style='font-size:0.7rem;color:#777;'>{_escape_html_pond(_started_label)}</div>"
                f"{_total_kg_html}"
            )

        # Expecting Harvest (KG) / Harvest Weight line ("2nd slot wins").
        if _status_box == "Full H":
            _t2_expect = str(_prow.get("Harvest Type 2", "")).strip().lower()
            _kg2_expect = _parse_pond_harvest_kg(_prow.get("Harvest KG 2", ""))
            _kg1_expect = _parse_pond_harvest_kg(_prow.get("Harvest KG", ""))
            _harvest_kg_val = _kg2_expect if ("full" in _t2_expect and pd.notna(_kg2_expect)) else _kg1_expect
            _expect_label = "Harvest Weight"
            _expect_val = f"{_harvest_kg_val:,.2f} KG" if pd.notna(_harvest_kg_val) else "-"
        elif _status_box == "Soon to be":
            _expect_label = "Expecting Harvest"
            _expect_val = "-"
        else:
            _expect_label = "Expecting Harvest"
            _expect_kg = pd.to_numeric(_prow.get("Expect Harvest (KG)", ""), errors="coerce")
            _expect_val = f"{_expect_kg:,.2f} KG" if pd.notna(_expect_kg) else "-"

        _expect_html = (
            "<div style='font-size:0.85rem;color:#333;text-align:center;width:100%;margin-top:4px;"
            "border-top:1px dashed #bbb;padding-top:3px;'>"
            f"<b>{_expect_label}:</b> {_escape_html_pond(_expect_val)}</div>"
        )

        # Survival Rate line — Survival QTY as a percentage of this pond's
        # Density. Blank/zero/non-numeric values show "-".
        _density_for_survival = pd.to_numeric(_prow.get("Density", ""), errors="coerce")
        _survival_qty_val = pd.to_numeric(_prow.get("Survival QTY", ""), errors="coerce")
        if pd.notna(_density_for_survival) and _density_for_survival > 0 and pd.notna(_survival_qty_val):
            _survival_rate_str = f"{(_survival_qty_val / _density_for_survival) * 100:,.2f}%"
        else:
            _survival_rate_str = "-"
        _survival_rate_html = (
            "<div style='font-size:0.85rem;color:#333;text-align:center;width:100%;margin-top:2px;'>"
            f"<b>Survival Rate:</b> {_escape_html_pond(_survival_rate_str)}</div>"
        )

        _species_label = _species_letter(_prow)
        _species_html = (
            f"<div style='font-size:0.75rem;font-weight:bold;color:#444;margin-top:2px;'>{_species_label}</div>"
            if _species_label else ""
        )

        _pond_boxes_html += (
            "<div style='display:flex;flex-direction:column;align-items:center;margin:6px;'>"
            f"<div style='position:relative;width:210px;min-height:175px;border:2px solid #333;"
            "border-radius:6px;display:flex;flex-direction:column;align-items:center;"
            f"justify-content:flex-start;padding:8px 0;background:{_box_color};'>"
            f"<div style='font-size:0.8rem;color:#555;'>Pond {_pond_no}</div>"
            f"{_box_middle_html}"
            f"{_expect_html}"
            f"{_survival_rate_html}"
            f"{_extra_details_html}"
            f"{_issues_html}"
            "</div>"
            f"{_species_html}"
            "</div>"
        )

    st.markdown(
        "<div style='display:flex;gap:18px;justify-content:center;margin-bottom:8px;font-size:0.85rem;'>"
        "<div><span style='display:inline-block;width:14px;height:14px;background:#eaf4ff;"
        "border:1px solid #333;border-radius:3px;vertical-align:middle;margin-right:6px;'></span>Running</div>"
        "<div><span style='display:inline-block;width:14px;height:14px;background:#fff3cd;"
        "border:1px solid #333;border-radius:3px;vertical-align:middle;margin-right:6px;'></span>Partial H</div>"
        "<div><span style='display:inline-block;width:14px;height:14px;background:#d4edda;"
        "border:1px solid #333;border-radius:3px;vertical-align:middle;margin-right:6px;'></span>Full H</div>"
        "</div>",
        unsafe_allow_html=True,
    )

    st.markdown(
        f"<div style='display:flex;flex-wrap:wrap;justify-content:center;'>{_pond_boxes_html}</div>",
        unsafe_allow_html=True,
    )
else:
    st.info(f"No saved records yet for {farm}.")

# =========================================================================
# STEP 4: POND DETAILS — pond selection bar, saved (read-only) history,
# then a small spreadsheet for adding new records
# =========================================================================
st.markdown("---")
st.markdown("#### 🐟 Pond Details")

ADD_NEW_LABEL = "➕ Add New Pond"
existing_ponds = get_existing_ponds(customer, farm)

if existing_ponds:
    st.caption(f"{len(existing_ponds)} pond(s) on record for this farm.")
    pond_bar_options = existing_ponds + [ADD_NEW_LABEL]
else:
    st.info("No ponds found for this farm yet. Choose **Add New Pond** below to add the first one.")
    pond_bar_options = [ADD_NEW_LABEL]

selected_pond_choice = st.selectbox("Select Pond *", pond_bar_options, key=f"pond_bar_{farm}")

if selected_pond_choice == ADD_NEW_LABEL:
    pond_number = st.text_input("New Pond Number *", key=f"new_pond_number_{farm}").strip()
else:
    pond_number = selected_pond_choice
    st.caption(f"Adding / editing records for Pond **{pond_number}**")

widget_scope = f"{farm}_{selected_pond_choice}"

# =========================================================================
# LOAD THIS POND'S HISTORY FROM THE GOOGLE SHEET
# (this always reflects only the selected customer + farm + pond; switching
# ponds never touches any other pond's saved data)
# =========================================================================
df_pond_hist_full = load_data()
required_cols = {"Customer", "Farm Name with Code", "Pond Number"}
if pond_number and len(df_pond_hist_full) > 0 and required_cols.issubset(df_pond_hist_full.columns):
    df_pond_hist_full = df_pond_hist_full[
        (df_pond_hist_full["Customer"] == customer)
        & (df_pond_hist_full["Farm Name with Code"] == farm)
        & (df_pond_hist_full["Pond Number"] == pond_number)
    ].copy()
else:
    df_pond_hist_full = pd.DataFrame(columns=COLUMN_ORDER)

prev_date = None
prev_doc = None
prev_species = None
prev_cycle = None
prev_density = None
if len(df_pond_hist_full) > 0 and "Date" in df_pond_hist_full.columns:
    df_pond_hist_full["_ParsedDate"] = pd.to_datetime(df_pond_hist_full["Date"], errors="coerce")
    df_pond_hist_full = df_pond_hist_full.sort_values(by="_ParsedDate").reset_index(drop=True)
    if df_pond_hist_full["_ParsedDate"].notna().any():
        latest_idx = df_pond_hist_full["_ParsedDate"].last_valid_index()
        prev_date = df_pond_hist_full.loc[latest_idx, "_ParsedDate"].date()
        prev_doc = to_number(df_pond_hist_full.loc[latest_idx, "DOC"], as_int=True)
        prev_species = str(df_pond_hist_full.loc[latest_idx].get("Species Culture") or "").strip() or None
        prev_cycle = str(df_pond_hist_full.loc[latest_idx].get("Cycle Type") or "").strip() or None
        prev_density = to_number(df_pond_hist_full.loc[latest_idx, "Density"], as_int=True)
        # A "Soon to be" row does not seed the DOC auto-calc chain for the
        # next row that gets added after it — the cycle hasn't actually
        # started yet, so there's nothing to count days-of-culture from.
        if prev_cycle == "Soon to be":
            prev_date, prev_doc = None, None

default_species = prev_species if prev_species in SPECIES_CULTURE else SPECIES_CULTURE[0]
default_cycle = prev_cycle if prev_cycle in CYCLE_TYPE else "Running"
default_density = prev_density if prev_density else 0

st.markdown(f"##### 📜 History — Pond {pond_number}" if pond_number else "##### 📜 History")

def _load_pond_context(cust, frm, pond):
    """Re-reads this pond's history from the Google Sheet (through the
    normal cached/versioned load_data()) and re-derives the "previous row"
    values (prev_date / prev_doc / ...) plus the new-row defaults.

    Needed because the pond editor below is an @st.fragment: when a cell is
    edited or a row is deleted, ONLY the fragment re-runs, and it would
    otherwise keep using the pond history that was loaded during the last
    FULL page run — so a row that was just deleted would still be in that
    stale history and reappear on screen (and the DOC auto-calc would chain
    off stale rows). Same logic as the block above, just callable."""
    df_hist = load_data()
    _req = {"Customer", "Farm Name with Code", "Pond Number"}
    if pond and len(df_hist) > 0 and _req.issubset(df_hist.columns):
        df_hist = df_hist[
            (df_hist["Customer"] == cust)
            & (df_hist["Farm Name with Code"] == frm)
            & (df_hist["Pond Number"] == pond)
        ].copy()
    else:
        df_hist = pd.DataFrame(columns=COLUMN_ORDER)

    p_date = None
    p_doc = None
    p_species = None
    p_cycle = None
    p_density = None
    if len(df_hist) > 0 and "Date" in df_hist.columns:
        df_hist["_ParsedDate"] = pd.to_datetime(df_hist["Date"], errors="coerce")
        df_hist = df_hist.sort_values(by="_ParsedDate").reset_index(drop=True)
        if df_hist["_ParsedDate"].notna().any():
            _latest_idx = df_hist["_ParsedDate"].last_valid_index()
            p_date = df_hist.loc[_latest_idx, "_ParsedDate"].date()
            p_doc = to_number(df_hist.loc[_latest_idx, "DOC"], as_int=True)
            p_species = str(df_hist.loc[_latest_idx].get("Species Culture") or "").strip() or None
            p_cycle = str(df_hist.loc[_latest_idx].get("Cycle Type") or "").strip() or None
            p_density = to_number(df_hist.loc[_latest_idx, "Density"], as_int=True)
            if p_cycle == "Soon to be":
                p_date, p_doc = None, None

    d_species = p_species if p_species in SPECIES_CULTURE else SPECIES_CULTURE[0]
    d_cycle = p_cycle if p_cycle in CYCLE_TYPE else "Running"
    d_density = p_density if p_density else 0
    return df_hist, p_date, p_doc, p_species, p_cycle, p_density, d_species, d_cycle, d_density

@st.fragment
def _pond_editor_fragment():
    # Wrapped in @st.fragment so that editing a cell only reruns this piece
    # of the page instead of the entire script (customer/farm lookups,
    # Google Sheet reads, etc.) — this cuts down on how much of the page
    # gets touched per keystroke, which helps with the grid resetting its
    # scroll position (a known Streamlit limitation with dependent columns
    # like our DOC auto-calc / Status: https://github.com/streamlit/streamlit/issues/10181).
    # "Timestamp" is kept as a hidden internal column so we know which rows
    # are already saved (non-blank Timestamp -> locked, Status = Saved) vs.
    # brand-new rows added in this session (blank Timestamp -> editable,
    # Status = New (unsaved)).
    # The Sheet stores one "Issues" cell per row (issues joined with
    # ISSUES_SEP). The spreadsheet lets you pick more than one issue via a
    # single Multiselect column — so here the saved "Issues" string is
    # split back out into a Python list for display/editing.

    # A fragment-only rerun (cell edit / row delete) does NOT re-execute the
    # page script above, so the pond history variables it closes over would
    # be whatever they were at the last FULL run — i.e. rows deleted a
    # moment ago would still be in them and reappear in the grid. Refresh
    # them here from the Google Sheet on every run of the fragment.
    (df_pond_hist_full, prev_date, prev_doc, prev_species, prev_cycle, prev_density,
     default_species, default_cycle, default_density) = _load_pond_context(customer, farm, pond_number)

    EDITOR_POND_COLS = ["Date", "DOC", "Density", "Feed Per Day", "ABW",
                         "Expect Harvest (KG)", "Survival QTY", "Survival Rate", "Species Culture",
                         "Cycle Type", "Issues", "Water Color", "Grade", "Remark"]
    display_cols = ["Timestamp"] + EDITOR_POND_COLS
    if len(df_pond_hist_full) > 0:
        _src = df_pond_hist_full.copy()
        if "Issues" in _src.columns:
            _src["Issues"] = _src["Issues"].fillna("").astype(str).apply(
                lambda s: [p.strip() for p in s.split(ISSUES_SEP) if p.strip()]
            )
        else:
            _src["Issues"] = [[] for _ in range(len(_src))]
        existing_pond_cols = [c for c in display_cols if c in _src.columns]
        df_pond_hist_display = _src[existing_pond_cols].copy()
    else:
        df_pond_hist_display = pd.DataFrame(columns=display_cols)
    original_row_count = len(df_pond_hist_display)

    if original_row_count == 0:
        st.info(f"No history yet for Pond {pond_number}. Add its first record in the spreadsheet below.")

    _TEXT_COLS = ["Timestamp", "ABW", "Species Culture", "Cycle Type",
                  "Water Color", "Grade", "Remark"]
    _NUM_COLS = ["DOC", "Density", "Feed Per Day", "Expect Harvest (KG)", "Survival QTY", "Survival Rate"]

    def _normalize_issues_cell(v):
        if isinstance(v, list):
            return [str(x).strip() for x in v if str(x).strip()]
        if v is None:
            return []
        try:
            if pd.isna(v):
                return []
        except (TypeError, ValueError):
            pass
        v = str(v).strip()
        return [p.strip() for p in v.split(ISSUES_SEP) if p.strip()] if v else []

    def _normalize_pond_dtypes(df):
        df = df.copy()
        df["Date"] = pd.to_datetime(df["Date"], errors="coerce")
        for numcol in _NUM_COLS:
            if numcol in df.columns:
                df[numcol] = pd.to_numeric(df[numcol], errors="coerce")
        for c in _TEXT_COLS:
            if c in df.columns:
                df[c] = df[c].fillna("").astype(str)
        if "Issues" in df.columns:
            df["Issues"] = df["Issues"].apply(_normalize_issues_cell)
        return df

    if len(df_pond_hist_display) > 0:
        editor_df = _normalize_pond_dtypes(df_pond_hist_display)
    else:
        _empty_dtypes = {
            "Timestamp": "object", "Date": "object",
            "DOC": "float64", "Density": "float64", "Feed Per Day": "float64",
            "ABW": "object",
            "Expect Harvest (KG)": "float64", "Survival QTY": "float64", "Survival Rate": "float64",
            "Species Culture": "object", "Cycle Type": "object",
            "Issues": "object",
            "Water Color": "object", "Grade": "object",
            "Remark": "object",
        }
        editor_df = pd.DataFrame({c: pd.Series(dtype=_empty_dtypes.get(c, "object")) for c in display_cols})
        editor_df = _normalize_pond_dtypes(editor_df)

    editor_df["Status"] = editor_df["Timestamp"].apply(
        lambda t: "✅ Saved" if str(t).strip() else "🆕 New (unsaved)"
    )

    st.caption("Rows marked **✅ Saved** are already in the Google Sheet — their fields can't be "
               "edited here, but you can delete one (🗑️ row menu) and it will disappear from this "
               "screen for good, even after a refresh. The underlying data stays in the Google Sheet "
               "(it's flagged, not erased). Add new rows at the bottom (**🆕 New (unsaved)**) and "
               "click Save to write them.")

    column_config = {
        "Date": st.column_config.DateColumn("Date *", required=True),
        "DOC": st.column_config.NumberColumn("DOC (auto)", help="Filled in automatically once you pick a Date — edit it to override", step=1),
        "Density": st.column_config.NumberColumn("Density", step=1, default=default_density),
        "Feed Per Day": st.column_config.NumberColumn("Feed/Day"),
        "ABW": st.column_config.TextColumn("ABW"),
        "Expect Harvest (KG)": st.column_config.NumberColumn(
            "Expect Harvest (KG) (auto)", format="%.2f",
            help="Auto-calculated from ABW, Feed/Day & Species Culture (FCR.xlsx reference) — edit to override"),
        "Survival QTY": st.column_config.NumberColumn(
            "Survival QTY (auto)", format="%.0f",
            help="Auto-calculated from ABW, Feed/Day & Species Culture (FCR.xlsx reference) — edit to override"),
        "Survival Rate": st.column_config.NumberColumn(
            "Survival Rate (auto)", format="%.0f%%",
            help="Auto-calculated as (Survival QTY / Density) * 100 — left blank until a Density is entered; edit to override"),
        "Species Culture": st.column_config.SelectboxColumn("Species Culture *", options=SPECIES_CULTURE,
                                                              required=True, default=default_species),
        "Cycle Type": st.column_config.SelectboxColumn("Cycle Type *", options=CYCLE_TYPE,
                                                         required=True, default=default_cycle),
        "Issues": st.column_config.MultiselectColumn("Issues", options=ISSUES_OPTIONS, default=[]),
        "Water Color": st.column_config.SelectboxColumn("Water Color", options=WATER_COLOR_OPTIONS, required=False),
        "Grade": st.column_config.SelectboxColumn("Grade", options=GRADE_OPTIONS, required=False),
        "Remark": st.column_config.TextColumn("Remark"),
        "Status": st.column_config.TextColumn("Status", disabled=True),
    }
    # "Timestamp" is deliberately left out of column_order so it stays in
    # the underlying data (for locking rows / matching to sheet rows)
    # without being shown or editable — "Status" is shown last instead.
    # This is purely the VISUAL order the grid displays columns in — it's
    # independent of EDITOR_POND_COLS / the working dataframe's own column
    # order and of the Google Sheet's COLUMN_ORDER (data storage is
    # unaffected). Species Culture is placed 3rd, right after Date/DOC.
    column_order = ["Date", "DOC", "Species Culture", "Density", "Feed Per Day",
                     "ABW", "Expect Harvest (KG)", "Survival QTY", "Survival Rate",
                     "Cycle Type", "Issues", "Water Color", "Grade", "Remark", "Status"]

    # The editor's key carries a small version number that is bumped ONLY
    # when rows are deleted. A changed key makes Streamlit build a brand-new
    # grid (clean front-end state) from our working copy, so the grid's old
    # "row N was deleted" bookkeeping can never be re-applied on top of a
    # table whose rows have already shifted. Normal typing never changes it,
    # so the grid still doesn't reset while editing.
    editor_ver_key = f"__pond_editor_ver_{widget_scope}"
    delete_error_key = f"__pond_delete_error_{widget_scope}"
    editor_key = f"editor_{widget_scope}_{st.session_state.get(editor_ver_key, 0)}"
    working_key = f"__pond_working_{widget_scope}"
    working_sig_key = f"__pond_working_sig_{widget_scope}"
    # Tracks how many trailing rows in `working_key` came from the widget's
    # own `added_rows` list the last time we folded it in. `added_rows`
    # is NOT a "what's new since last time" delta — it's Streamlit's
    # running list of every row added since the grid was last remounted,
    # and each entry keeps gaining fields as more of its cells are typed
    # into. Blindly appending everything in `added_rows` on every
    # on_change therefore appended the same new row again and again,
    # producing duplicate saved records. This counter lets us drop the
    # rows we appended last time and rebuild the tail fresh each time
    # instead of stacking on top of it.
    added_count_key = f"__pond_added_count_{widget_scope}"

    def _parse_cell_date(val):
        if val is None:
            return None
        try:
            if pd.isna(val):
                return None
        except (TypeError, ValueError):
            pass
        if isinstance(val, pd.Timestamp):
            return val.date()
        if isinstance(val, date):
            return val
        parsed = pd.to_datetime(val, errors="coerce")
        return parsed.date() if pd.notna(parsed) else None

    def _doc_is_blank(val):
        return val is None or val == "" or (isinstance(val, float) and pd.isna(val))

    def _recompute_docs(df, seed_date, seed_doc):
        """Return a copy of df with every blank DOC cell filled in, using
        (previous row's DOC + days since previous row's Date). Rows are
        chained in chronological (Date) order — NOT in whatever order they
        happen to sit in the grid — so DOC still auto-calculates correctly
        for "the next record" even if a new row is typed in with an
        earlier date than another still-unsaved row that was added before
        it (e.g. catching up on a couple of missed days out of order). A
        row whose Cycle Type is "Soon to be" does not seed the following
        row's auto-calculation — the running chain is reset right after
        such a row, so the following row needs its own DOC (or starts a
        fresh chain from its own Date/DOC) instead of inheriting days
        counted from a cycle that hasn't actually started yet."""
        df = df.reset_index(drop=True).copy()
        # Chronological processing order (stable: ties/blank dates keep
        # their original relative position instead of being reshuffled).
        dated_positions = [(pos, _parse_cell_date(df.at[pos, "Date"])) for pos in range(len(df))]
        chain_order = [pos for pos, _ in sorted(
            dated_positions, key=lambda item: (item[1] is None, item[1])
        )]
        first_pos = chain_order[0] if chain_order else None
        run_date, run_doc = seed_date, seed_doc
        for i in chain_order:
            row_date = _parse_cell_date(df.at[i, "Date"])
            if row_date is None:
                continue
            row_is_soon_to_be = str(df.at[i, "Cycle Type"]).strip() == "Soon to be"
            if run_date is None or run_doc is None:
                if not _doc_is_blank(df.at[i, "DOC"]):
                    try:
                        run_doc = int(df.at[i, "DOC"])
                        run_date = row_date
                    except Exception:
                        pass
                if row_is_soon_to_be:
                    run_date, run_doc = None, None
                continue
            if i == first_pos and not _doc_is_blank(df.at[i, "DOC"]):
                run_doc = int(df.at[i, "DOC"])
                run_date = row_date
                if row_is_soon_to_be:
                    run_date, run_doc = None, None
                continue
            computed = int(run_doc) + (row_date - run_date).days
            if _doc_is_blank(df.at[i, "DOC"]):
                df.at[i, "DOC"] = computed
                run_doc = computed
            else:
                try:
                    run_doc = int(df.at[i, "DOC"])
                except Exception:
                    df.at[i, "DOC"] = computed
                    run_doc = computed
            run_date = row_date
            if row_is_soon_to_be:
                run_date, run_doc = None, None
        return df

    def _recompute_harvest_survival_row(df, i):
        """Fill Expect Harvest (KG) / Survival QTY / Survival Rate for row i,
        in place, if still blank — using that same row's ABW, Feed Per Day,
        Species Culture and Density (see calc_expected_harvest_and_survival
        and calc_survival_rate, based on the FCR.xlsx reference sheet).
        Never overwrites a value the user already typed/edited. Survival
        Rate stays blank whenever Density hasn't been entered."""
        harvest_blank = _doc_is_blank(df.at[i, "Expect Harvest (KG)"])
        survival_blank = _doc_is_blank(df.at[i, "Survival QTY"])
        if harvest_blank or survival_blank:
            hv, surv = calc_expected_harvest_and_survival(
                df.at[i, "ABW"], df.at[i, "Feed Per Day"], df.at[i, "Species Culture"]
            )
            if harvest_blank and hv is not None:
                df.at[i, "Expect Harvest (KG)"] = hv
            if survival_blank and surv is not None:
                df.at[i, "Survival QTY"] = surv

        if "Survival Rate" in df.columns and _doc_is_blank(df.at[i, "Survival Rate"]):
            density_val = df.at[i, "Density"] if "Density" in df.columns else None
            rate = calc_survival_rate(df.at[i, "Survival QTY"], density_val)
            if rate is not None:
                df.at[i, "Survival Rate"] = rate

    def _recompute_harvest_survival(df):
        df = df.reset_index(drop=True).copy()
        for i in range(len(df)):
            _recompute_harvest_survival_row(df, i)
        return df

    def _recompute_status(df):
        df = df.copy()
        df["Status"] = df["Timestamp"].apply(
            lambda t: "✅ Saved" if str(t).strip() else "🆕 New (unsaved)"
        )
        return df

    # ------------------------------------------------------------------
    # HOW THE GRID STATE IS HANDLED (no remount while editing)
    #
    # Newer Streamlit versions do not allow clearing the data_editor's own
    # edit-tracking (edited_rows / added_rows / deleted_rows) from code, so
    # we no longer try. Instead:
    #   * The grid is always given the SAME base table on every run: the
    #     saved rows from the Google Sheet (+ any "carried over" unsaved
    #     rows, see below). The grid itself keeps remembering the user's
    #     edits and newly added rows, exactly like a normal data_editor, so
    #     typing never remounts it and it keeps its scroll position/focus.
    #   * After the grid is drawn, our own "logical" table (base + the
    #     grid's edits/added rows, with DOC / Expect Harvest / Survival
    #     auto-calculated) is rebuilt from scratch from the grid's state
    #     and stored in working_key. Save reads that table. Because it is
    #     rebuilt from scratch every run, nothing can be applied twice and
    #     no duplicate rows can appear.
    #   * The grid is remounted (new key) ONLY when rows are deleted — or
    #     when someone tries to edit an already-saved (locked) row, so the
    #     grid snaps back. Unsaved rows survive that remount: they are
    #     carried over in pending_key and become part of the new base.
    # ------------------------------------------------------------------
    pending_key = f"__pond_pending_{widget_scope}"
    base_key = f"__pond_base_{widget_scope}"
    switch_signature = (customer, farm, pond_number)
    st.session_state[working_sig_key] = switch_signature

    _pending_rows = st.session_state.get(pending_key)
    if _pending_rows is not None and len(_pending_rows) > 0:
        base_df = pd.concat(
            [editor_df, _pending_rows.reindex(columns=editor_df.columns)], ignore_index=True
        )
        base_df = _normalize_pond_dtypes(base_df)
        base_df = _recompute_status(base_df)
    else:
        base_df = editor_df.copy()
    # Remember exactly what the grid was given, so the on_change callback
    # (which runs before the next rerun) can rebuild the logical table
    # from the same base.
    st.session_state[base_key] = base_df.copy()

    def _logical_from_state(base, state):
        """Base table + the grid's current edits / added rows. Returns
        (df, rejected) where `rejected` is True if someone tried to edit an
        already-saved (locked) row — that edit is ignored here."""
        df = base.copy().reset_index(drop=True)
        rejected = False
        edited_rows = state.get("edited_rows", {}) or {}
        added_rows = state.get("added_rows", []) or []

        for idx, changes in edited_rows.items():
            idx = int(idx)
            if idx < len(df):
                if str(df.at[idx, "Timestamp"]).strip():
                    rejected = True  # locked: already saved, ignore the edit
                    continue
                for col, val in changes.items():
                    if col in df.columns and col not in ("Timestamp", "Status"):
                        df.at[idx, col] = val

        for new_row in added_rows:
            row = {c: new_row.get(c) for c in df.columns}
            row["Timestamp"] = ""  # brand-new row -> unsaved until Save is clicked
            if not isinstance(row.get("Issues"), list):
                row["Issues"] = []
            df = pd.concat([df, pd.DataFrame([row])], ignore_index=True)
        return df, rejected

    def apply_editor_changes():
        """on_change callback. Normal edits / added rows need nothing here
        (the logical table is rebuilt after the grid is drawn). This only
        handles the two cases that need a remount:
          1) rows were deleted -> saved rows are soft-deleted in the Google
             Sheet (flagged, data kept) in ONE batched call, and only rows
             that were really flagged are removed from the screen;
          2) an edit was attempted on an already-saved row -> the grid is
             remounted so that locked row snaps back to its saved value.
        Unsaved rows are carried over into the new grid via pending_key."""
        state = st.session_state.get(editor_key)
        base = st.session_state.get(base_key)
        if not state or base is None:
            return

        df, rejected = _logical_from_state(base, state)
        deleted_rows = state.get("deleted_rows", []) or []
        if not deleted_rows and not rejected:
            return

        if deleted_rows:
            _del_positions = []
            for _d in deleted_rows:
                _d = int(_d)
                if _d < len(df) and _d not in _del_positions:
                    _del_positions.append(_d)

            _ts_to_flag = []
            for _d in _del_positions:
                _ts = str(df.at[_d, "Timestamp"]).strip()
                if _ts:
                    _ts_to_flag.append(_ts)

            _safe_to_remove = set()
            if _ts_to_flag:
                try:
                    _safe_to_remove = mark_deleted_by_timestamps(_ts_to_flag)
                except Exception as _del_err:
                    st.session_state[delete_error_key] = (
                        "❌ Could not delete the selected record(s) from the Google Sheet "
                        f"(they were NOT deleted — please try again in a moment). Details: {_del_err}"
                    )

            _drop_positions = []
            for _d in _del_positions:
                _ts = str(df.at[_d, "Timestamp"]).strip()
                if (not _ts) or (_ts in _safe_to_remove):
                    _drop_positions.append(_d)
            if _drop_positions:
                df = df.drop(index=_drop_positions).reset_index(drop=True)

        df = _normalize_pond_dtypes(df)
        df = _recompute_docs(df, prev_date, prev_doc)
        df = _recompute_harvest_survival(df)
        df = _recompute_status(df)

        # Carry the not-yet-saved rows over into the freshly built grid, and
        # give the grid a new key so it starts with clean front-end state.
        st.session_state[pending_key] = df[df["Timestamp"].astype(str).str.strip() == ""].copy()
        st.session_state[working_key] = df
        st.session_state[added_count_key] = 0
        st.session_state[editor_ver_key] = st.session_state.get(editor_ver_key, 0) + 1

    _delete_error_msg = st.session_state.pop(delete_error_key, None)
    if _delete_error_msg:
        st.error(_delete_error_msg)

    edited_df = st.data_editor(
        base_df,
        column_config=column_config,
        column_order=column_order,
        num_rows="dynamic",
        use_container_width=True,
        height=320,
        key=editor_key,
        on_change=apply_editor_changes,
    )

    # Rebuild our logical table (what Save will read) from the base table +
    # whatever the grid currently holds, with the auto-calculated columns.
    _grid_state_now = st.session_state.get(editor_key) or {}
    _working_df, _ = _logical_from_state(base_df, _grid_state_now)
    _working_df = _normalize_pond_dtypes(_working_df)
    _working_df = _recompute_docs(_working_df, prev_date, prev_doc)
    _working_df = _recompute_harvest_survival(_working_df)
    _working_df = _recompute_status(_working_df)
    st.session_state[working_key] = _working_df

    saving_flag_key = f"__saving_{widget_scope}"
    save_in_progress = st.session_state.get(saving_flag_key, False)
    save_clicked = st.button(
        "💾 Save New Records", use_container_width=True,
        type="primary", key=f"save_{widget_scope}",
        disabled=save_in_progress,
    )

    if save_clicked and save_in_progress:
        # A save for this pond is already being processed (e.g. the person
        # double-clicked, or clicked again during the network round-trip
        # to Google Sheets) — ignore this second click instead of writing
        # the same rows to the sheet twice.
        save_clicked = False

    if save_clicked:
        # Lock the button immediately so a second click while this save is
        # still in flight (network calls to Google Sheets can take a few
        # seconds) can't append the same new rows a second time.
        st.session_state[saving_flag_key] = True

        errors = []
        if not customer or not farm or not zone or not area or not technician:
            errors.append("Please fill in all required top-level fields (marked with *)")
        if not pond_number:
            errors.append("Pond Number is required")

        new_records = []
        running_prev_date = prev_date
        running_prev_doc = prev_doc
        now_base = datetime.now()

        rows_all = st.session_state[working_key].reset_index(drop=True)
        # De-duplicate defensively: if, despite the added_rows fix above,
        # more than one row in the current unsaved batch is byte-for-byte
        # identical (every editable field the same), only keep the first
        # occurrence — a real duplicate save should never fall through to
        # the sheet write.
        _saved_mask0 = rows_all["Timestamp"].astype(str).str.strip() != ""
        _dedupe_cols = [c for c in rows_all.columns if c != "Timestamp"]

        def _hashable(v):
            return tuple(v) if isinstance(v, list) else v

        _keep_mask = pd.Series(True, index=rows_all.index)
        _seen = set()
        for idx, _r in rows_all[~_saved_mask0].iterrows():
            key = tuple(_hashable(_r[c]) for c in _dedupe_cols)
            if key in _seen:
                _keep_mask.loc[idx] = False
            else:
                _seen.add(key)
        rows_all = rows_all[_keep_mask].reset_index(drop=True)

        # Process rows in chronological (Date) order rather than grid/
        # insertion order: saved rows already come pre-sorted by Date, but
        # brand-new unsaved rows are simply appended to the bottom of the
        # grid in whatever order they were typed. If a person enters two
        # new rows out of date order (e.g. back-filling an earlier day
        # after already adding a later one), DOC needs to chain off the
        # true previous day, not off whichever row happens to sit above it
        # on screen — otherwise DOC for that "next" row comes out wrong or
        # never gets filled in.
        _saved_mask = rows_all["Timestamp"].astype(str).str.strip() != ""
        _saved_part = rows_all[_saved_mask]
        _unsaved_part = rows_all[~_saved_mask].copy()
        if len(_unsaved_part) > 0:
            _unsaved_part["_sort_date"] = _unsaved_part["Date"].apply(_parse_cell_date)
            _unsaved_part = _unsaved_part.sort_values(
                by="_sort_date", kind="stable", na_position="last"
            ).drop(columns=["_sort_date"])
        rows_all = pd.concat([_saved_part, _unsaved_part], ignore_index=True)

        any_new_rows = False

        for i, row in rows_all.iterrows():
            row_label = f"Row {i + 1}"
            is_saved = str(row.get("Timestamp") or "").strip() != ""

            row_date = _parse_cell_date(row.get("Date"))

            if is_saved:
                # Already in the sheet — skip re-saving it, but keep the
                # running DOC/Date chain going so any new rows after it
                # auto-calculate correctly. A "Soon to be" row does not
                # seed the chain for whatever row comes after it, since the
                # cycle hasn't actually started yet.
                doc_val = row.get("DOC")
                if row_date is not None and not _doc_is_blank(doc_val):
                    running_prev_date, running_prev_doc = row_date, int(doc_val)
                if str(row.get("Cycle Type") or "").strip() == "Soon to be":
                    running_prev_date, running_prev_doc = None, None
                continue

            any_new_rows = True

            # --- Date ---
            if row_date is None:
                errors.append(f"{row_label}: Date is required")
                continue

            # --- DOC (auto-calculate if blank) ---
            doc_raw = row.get("DOC")
            doc_blank = _doc_is_blank(doc_raw)
            if doc_blank:
                if running_prev_date is not None and running_prev_doc is not None:
                    doc_final = int(running_prev_doc) + (row_date - running_prev_date).days
                else:
                    errors.append(f"{row_label}: DOC is required (no earlier record to auto-calculate from)")
                    continue
            else:
                doc_final = to_number(doc_raw, as_int=True)

            # --- Required dropdown fields ---
            species_val_row = str(row.get("Species Culture") or "").strip()
            cycle_val_row = str(row.get("Cycle Type") or "").strip()
            water_color_val_row = str(row.get("Water Color") or "").strip()
            grade_val_row = str(row.get("Grade") or "").strip()
            if not species_val_row:
                errors.append(f"{row_label}: Species Culture is required"); continue
            if not cycle_val_row:
                errors.append(f"{row_label}: Cycle Type is required"); continue

            # --- Expect Harvest (KG) / Survival QTY (auto-calculate if
            # blank, from ABW + Feed Per Day + Species Culture — same
            # formula as the FCR.xlsx reference sheet) ---
            expect_harvest_val = row.get("Expect Harvest (KG)")
            survival_qty_val = row.get("Survival QTY")
            if _doc_is_blank(expect_harvest_val) or _doc_is_blank(survival_qty_val):
                calc_hv, calc_surv = calc_expected_harvest_and_survival(
                    row.get("ABW"), row.get("Feed Per Day"), species_val_row
                )
                if _doc_is_blank(expect_harvest_val):
                    expect_harvest_val = calc_hv
                if _doc_is_blank(survival_qty_val):
                    survival_qty_val = calc_surv
            expect_harvest_final = "" if _doc_is_blank(expect_harvest_val) else expect_harvest_val
            survival_qty_final = "" if _doc_is_blank(survival_qty_val) else survival_qty_val

            # --- Survival Rate (auto-calculate if blank, from Survival QTY
            # + Density — stays blank whenever Density hasn't been entered) ---
            survival_rate_val = row.get("Survival Rate")
            if _doc_is_blank(survival_rate_val):
                survival_rate_val = calc_survival_rate(survival_qty_val, row.get("Density"))
            survival_rate_final = "" if _doc_is_blank(survival_rate_val) else survival_rate_val

            # --- Combine the selected Issues (multiselect) into one string ---
            issues_val = row.get("Issues")
            if isinstance(issues_val, list):
                issues_picked = [str(x).strip() for x in issues_val if str(x).strip()]
            else:
                issues_picked = [str(issues_val).strip()] if str(issues_val or "").strip() else []
            issues_final = ISSUES_SEP.join(dict.fromkeys(issues_picked))

            row_timestamp = (now_base + pd.Timedelta(milliseconds=i)).strftime("%Y-%m-%d %H:%M:%S.%f")

            new_records.append({
                "Timestamp": row_timestamp,
                "Customer": customer,
                "Farm Name with Code": farm,
                "Zone": zone,
                "Area": area,
                "Pond Number": pond_number,
                "Date": row_date.isoformat(),
                "DOC": doc_final,
                "Density": to_number(row.get("Density"), as_int=True),
                "Feed Per Day": to_number(row.get("Feed Per Day")),
                "ABW": str(row.get("ABW") or "").strip(),
                "Expect Harvest (KG)": expect_harvest_final,
                "Survival QTY": survival_qty_final,
                "Survival Rate": survival_rate_final,
                "Species Culture": species_val_row,
                "Cycle Type": cycle_val_row,
                "Issues": issues_final,
                "Water Color": water_color_val_row,
                "Grade": grade_val_row,
                "Remark": str(row.get("Remark") or "").strip(),
                "Technician": technician,
            })

            # A "Soon to be" row does not seed the DOC auto-calc chain for
            # the next row in this same save batch — the cycle hasn't
            # actually started yet, so there's nothing to count days from.
            if cycle_val_row == "Soon to be":
                running_prev_date, running_prev_doc = None, None
            else:
                running_prev_date, running_prev_doc = row_date, doc_final

        if not any_new_rows and not errors:
            errors.append("Add at least one new row before saving")

        if errors:
            st.session_state[saving_flag_key] = False
            st.error("❌ " + "  \n❌ ".join(errors))
        else:
            append_records(new_records)

            st.success(f"✅ Saved {len(new_records)} new record(s) for Pond {pond_number}!")
            st.session_state.pop(working_key, None)
            st.session_state.pop(working_sig_key, None)
            st.session_state.pop(pending_key, None)
            st.session_state[added_count_key] = 0
            if editor_key in st.session_state:
                del st.session_state[editor_key]
            st.session_state[saving_flag_key] = False
            time.sleep(0.3)
            st.rerun()

if pond_number:
    _pond_editor_fragment()

# =========================================================================
# STEP 5: HARVEST DETAILS — a single Harvest Date / Harvest Type /
# Harvest KG / Harvest ABW submission can cover MULTIPLE ponds at once
# (e.g. "Full H from 3 ponds, 3000 KG total"), so ponds are picked here via
# a multiselect from every pond on record for this farm — independent of
# whichever single pond is selected up in Pond Details above.
#
# For every pond chosen, the submission is written onto that pond's own
# latest saved Pond Details row: Harvest Date/Type are the same for every
# selected pond, and Harvest KG / Harvest ABW are also the same shared
# values for every selected pond (Harvest KG additionally gets the pond
# COUNT for this batch appended in brackets, e.g. "3000 (3)", so it's
# clear at a glance how many ponds that KG figure was split across).
# Each pond still independently picks slot 1 ("Harvest Date/Type/KG/ABW")
# or slot 2 ("... 2") depending on whether it already has a first harvest
# recorded, exactly as before.
# =========================================================================
st.markdown("---")
st.markdown("#### 🌾 Harvest Details")

@st.fragment
def _harvest_fragment():
    if not existing_ponds:
        st.info("No saved Pond Details records yet for this farm. Add pond records above first, "
                "then come back here to record a harvest.")
    else:
        df_harvest_farm = load_data()
        _harvest_required = {"Customer", "Farm Name with Code", "Pond Number"}
        if len(df_harvest_farm) > 0 and _harvest_required.issubset(df_harvest_farm.columns):
            df_harvest_farm = df_harvest_farm[
                (df_harvest_farm["Customer"] == customer) & (df_harvest_farm["Farm Name with Code"] == farm)
            ].copy()
        else:
            df_harvest_farm = pd.DataFrame(columns=COLUMN_ORDER)

        def _latest_saved_row_for_pond(df_farm_scope, pond):
            """Returns this pond's most recently dated saved row (as a Series),
            or None if it has none. Mirrors the same "sort by parsed Date, take
            the last one" logic used for the single-pond history above."""
            sub = df_farm_scope[df_farm_scope["Pond Number"] == pond].copy()
            if len(sub) == 0:
                return None
            sub["_ParsedDate"] = pd.to_datetime(sub["Date"], errors="coerce")
            sub = sub.sort_values(by="_ParsedDate")
            return sub.iloc[-1]

        harvest_scope = f"{customer}_{farm}"

        selected_harvest_ponds = st.multiselect(
            "Select Pond(s) *", existing_ponds, key=f"harvest_ponds_{harvest_scope}",
            help="Pick every pond included in this harvest submission — e.g. pick 3 ponds for a "
                 "3000 KG Full Harvest spread across those 3 ponds.",
        )

        hv_col1, hv_col2 = st.columns(2)
        with hv_col1:
            harvest_date_input = st.date_input(
                "Harvest Date *", value=date.today(), key=f"harvest_date_{harvest_scope}",
            )
        with hv_col2:
            harvest_type = st.selectbox(
                "Harvest Type *", HARVEST_TYPE_OPTIONS, key=f"harvest_type_{harvest_scope}",
            )

        # Harvest KG and Harvest ABW are optional (not required) — one shared
        # value entered once and written to every selected pond's record.
        hv_col3, hv_col4 = st.columns(2)
        with hv_col3:
            harvest_kg_input = st.text_input(
                "Harvest KG (total across selected ponds)", key=f"harvest_kg_{harvest_scope}",
            )
        with hv_col4:
            harvest_abw_input = st.text_input(
                "Harvest ABW", key=f"harvest_abw_{harvest_scope}",
            )

        if selected_harvest_ponds:
            st.caption(
                f"📌 This will be saved as **{harvest_type}** for **{len(selected_harvest_ponds)} pond(s)**: "
                + ", ".join(selected_harvest_ponds)
            )

        if st.button("✅ Submit Harvest", key=f"harvest_submit_{harvest_scope}"):
            if not selected_harvest_ponds:
                st.error("❌ Please select at least one pond.")
            else:
                pond_count = len(selected_harvest_ponds)
                harvest_kg_clean = harvest_kg_input.strip()
                # Harvest KG carries the pond count for this batch in brackets,
                # e.g. "3000 (3)" for a 3000 KG harvest spread across 3 ponds —
                # this is written identically onto every selected pond's row.
                harvest_kg_final = f"{harvest_kg_clean} ({pond_count})" if harvest_kg_clean else ""
                harvest_abw_clean = harvest_abw_input.strip()

                saved_ponds, failed_ponds = [], []
                for p in selected_harvest_ponds:
                    latest_row = _latest_saved_row_for_pond(df_harvest_farm, p)
                    if latest_row is None:
                        failed_ponds.append(p)
                        continue
                    ts = str(latest_row.get("Timestamp") or "").strip()
                    if not ts:
                        failed_ponds.append(p)
                        continue

                    slot1_filled = bool(
                        str(latest_row.get("Harvest Date") or "").strip()
                        or str(latest_row.get("Harvest Type") or "").strip()
                    )
                    slot2_filled = bool(
                        str(latest_row.get("Harvest Date 2") or "").strip()
                        or str(latest_row.get("Harvest Type 2") or "").strip()
                    )
                    # Same per-pond slot logic as before: fill slot 1 if it's
                    # still empty, otherwise slot 2 (re-editing slot 2 again if
                    # both are already used).
                    target_slot = 1 if not slot1_filled else 2

                    ok = update_harvest_by_timestamp(
                        ts, harvest_date_input.isoformat(), harvest_type,
                        harvest_kg_final, harvest_abw_clean, slot=target_slot,
                    )
                    if ok:
                        saved_ponds.append(p)
                    else:
                        failed_ponds.append(p)

                if saved_ponds:
                    st.success(
                        f"✅ {harvest_type} saved for {len(saved_ponds)} pond(s) — "
                        f"{harvest_date_input.isoformat()}: {', '.join(saved_ponds)}."
                    )
                    # Fire off ONE "New Harvest Record Alert" email covering the
                    # whole batch (e.g. "Full H from 3 ponds"), plus the farm's
                    # still-running / partially-harvested summary with today's
                    # DOCs. This never blocks or fails the harvest save above —
                    # if it's not configured yet, or the send fails, we just
                    # show a small note and move on.
                    _email_ok, _email_msg = send_harvest_alert(
                        customer, farm, saved_ponds, harvest_type,
                        harvest_date_input.isoformat(), harvest_kg_final, harvest_abw_clean,
                    )
                    if _email_ok:
                        st.caption(f"📧 Alert email sent to {', '.join(HARVEST_ALERT_RECIPIENT)}")
                    else:
                        st.caption(f"⚠️ {_email_msg}")
                if failed_ponds:
                    st.error(f"❌ Could not save harvest for: {', '.join(failed_ponds)} (record not found).")
                if saved_ponds:
                    time.sleep(0.3)
                    st.rerun()

_harvest_fragment()

# =========================================================================
# STEP 6: COMPETITOR DETAILS — Date, a Yes/No toggle each for Competitor
# Feeds and Competitor Health Care Products, plus optional multiple image
# uploads. This is farm-level info (not tied to a specific pond), so it's
# keyed off Customer + Farm rather than the currently selected pond, and
# is saved to its own "CompetitorDetails" Google Sheet tab. Submitting
# fires a separate "Competitor Product Detective Alert" email.
# =========================================================================
st.markdown("---")
st.markdown("#### 🕵️ Competitor Details")

comp_scope = f"{customer}_{farm}"

@st.fragment
def _competitor_fragment():
    cd_col1, cd_col2 = st.columns(2)
    with cd_col1:
        competitor_date_input = st.date_input(
            "Date *", value=date.today(), key=f"competitor_date_{comp_scope}",
        )
    with cd_col2:
        st.caption(f"Customer: {customer}  \nFarm: {farm}")

    cd_col3, cd_col4 = st.columns(2)
    with cd_col3:
        competitor_feeds_toggle = st.toggle(
            "Competitor Feeds", value=False, key=f"competitor_feeds_{comp_scope}",
            help="Toggle ON for Yes, OFF for No",
        )
    with cd_col4:
        competitor_health_toggle = st.toggle(
            "Competitor Health Care Products", value=False, key=f"competitor_health_{comp_scope}",
            help="Toggle ON for Yes, OFF for No",
        )

    competitor_feeds_val = "Yes" if competitor_feeds_toggle else "No"
    competitor_health_val = "Yes" if competitor_health_toggle else "No"

    competitor_images = st.file_uploader(
        "Upload Images (optional, multiple allowed)",
        type=["png", "jpg", "jpeg", "webp"],
        accept_multiple_files=True,
        key=f"competitor_images_{comp_scope}",
    )

    if st.button("✅ Submit Competitor Details", key=f"competitor_submit_{comp_scope}"):
        if not customer or not farm or not zone or not area or not technician:
            st.error("❌ Please fill in all required top-level fields (marked with *) before submitting.")
        else:
            with st.spinner("Saving Competitor Details..."):
                image_links = upload_images(competitor_images)
                competitor_record = {
                    "Timestamp": datetime.now().strftime("%Y-%m-%d %H:%M:%S.%f"),
                    "Customer": customer,
                    "Farm Name with Code": farm,
                    "Zone": zone,
                    "Area": area,
                    "Technician": technician,
                    "Date": competitor_date_input.isoformat(),
                    "Competitor Feeds": competitor_feeds_val,
                    "Competitor Health Care Products": competitor_health_val,
                    "Image Links": ", ".join(image_links),
                }
                append_competitor_record(competitor_record)
            st.success("✅ Competitor Details saved!")
            _comp_ok, _comp_msg = send_competitor_alert(
                customer, farm, zone, area, technician,
                competitor_date_input.isoformat(),
                competitor_feeds_val, competitor_health_val, image_links,
            )
            if _comp_ok:
                st.caption(f"📧 Alert email sent to {', '.join(COMPETITOR_ALERT_RECIPIENTS)}")
            else:
                st.caption(f"⚠️ {_comp_msg}")
            time.sleep(0.3)
            st.rerun()

_competitor_fragment()

# =========================================================================
# STEP 7: RETURN DETAILS — Date + Remark, saved to its own "ReturnDetails"
# Google Sheet tab. Also farm-level (Customer + Farm), same as Competitor
# Details above. Submitting fires a separate "Return Available Alert"
# email.
# =========================================================================
st.markdown("---")
st.markdown("#### 🔁 Return Details")

@st.fragment
def _return_fragment():
    rd_col1, rd_col2 = st.columns(2)
    with rd_col1:
        return_date_input = st.date_input(
            "Date *", value=date.today(), key=f"return_date_{comp_scope}",
        )
    with rd_col2:
        st.caption(f"Customer: {customer}  \nFarm: {farm}")

    return_remark_input = st.text_area("Remark", key=f"return_remark_{comp_scope}")

    if st.button("✅ Submit Return Details", key=f"return_submit_{comp_scope}"):
        if not customer or not farm or not zone or not area or not technician:
            st.error("❌ Please fill in all required top-level fields (marked with *) before submitting.")
        else:
            return_record = {
                "Timestamp": datetime.now().strftime("%Y-%m-%d %H:%M:%S.%f"),
                "Customer": customer,
                "Farm Name with Code": farm,
                "Zone": zone,
                "Area": area,
                "Technician": technician,
                "Date": return_date_input.isoformat(),
                "Remark": return_remark_input.strip(),
            }
            append_return_record(return_record)
            st.success("✅ Return Details saved!")
            _ret_ok, _ret_msg = send_return_alert(
                customer, farm, zone, area, technician,
                return_date_input.isoformat(), return_remark_input.strip(),
            )
            if _ret_ok:
                st.caption(f"📧 Alert email sent to {', '.join(RETURN_ALERT_RECIPIENTS)}")
            else:
                st.caption(f"⚠️ {_ret_msg}")
            time.sleep(0.3)
            st.rerun()

_return_fragment()

st.markdown("---")
st.markdown("<p style='text-align: center; color: gray;'>KMN Aqua Services - Water Quality Monitoring System</p>",
            unsafe_allow_html=True)
