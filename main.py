import streamlit as st
import pandas as pd
import os
import re
import io
import time
import datetime
import warnings
import base64
import csv
import streamlit.components.v1 as components
from pathlib import Path
import openpyxl
from openpyxl.utils import get_column_letter

warnings.filterwarnings("ignore", category=UserWarning, module="openpyxl")

# ==================================================
# LOGO SETUP
# ==================================================
BASE_DIR = os.path.dirname(os.path.abspath(__file__))

def get_logo_path():
    for name in ["logo.png", "Logo.png", "LOGO.png", "logo.webp",
                 "SteelworksLogo.png", "SteelworksLogo.webp"]:
        p = Path(BASE_DIR) / name
        if p.exists():
            return p
    return None

LOGO_PATH = get_logo_path()

if LOGO_PATH:
    st.set_page_config(
        page_title="Fleet Compliance",
        page_icon=str(LOGO_PATH),
        layout="wide",
        initial_sidebar_state="collapsed",
    )
else:
    st.set_page_config(
        page_title="Fleet Compliance",
        page_icon="🚛",
        layout="wide",
        initial_sidebar_state="collapsed",
    )

if LOGO_PATH:
    with open(LOGO_PATH, "rb") as _f:
        LOGO_B64 = base64.b64encode(_f.read()).decode()
    ext = LOGO_PATH.suffix.lstrip(".").lower()
    LOGO_MIME = {
        "png": "image/png", "webp": "image/webp",
        "jpg": "image/jpeg", "jpeg": "image/jpeg",
    }.get(ext, "image/png")
else:
    LOGO_B64 = ""
    LOGO_MIME = "image/png"

# ==================================================
# CONFIG
# ==================================================
ADMIN_EMAIL = "utkarsh.kashyap@steelworks.in"
QUERY_FILE = "queries.csv"

EXCEL_FILE = "Steelworks_Fleet_Compliance_Dashboard.xlsm"
COMPLIANCE_SHEETS_ATTEMPT = {
    "SWPE": ["SWPE", "swpe", "Swpe", "SWPE ", " SWPE"],
    "SWIN": ["SWIN", "swin", "Swin", "SWIN ", " SWIN"],
}
FILE_PATH = os.path.join(BASE_DIR, EXCEL_FILE)
RC_COLUMN_LETTER = "H"

DOC_CONFIG = {
    "Insurance": {"expiry": "Insurance End Date",  "days": "Insurance Days Left", "col": "Q"},
    "Fitness":   {"expiry": "Fitness Expiry Date", "days": "Fitness Days Left",   "col": "V"},
    "MV Tax":    {"expiry": "MV Tax Expiry Date",  "days": "MV Tax Days Left",    "col": "AA"},
    "Permit":    {"expiry": "Permit Expiry Date",  "days": "Permit Days Left",    "col": "AE"},
    "TP":        {"expiry": "TP Expiry Date",      "days": "TP Days Left",        "col": "AL"},
}

SHAREPOINT_SEARCH_BASE = (
    "https://steelworkspower-my.sharepoint.com/personal/"
    "utkarsh_kashyap_steelworks_in/_layouts/15/onedrive.aspx?q="
)

DUE_DATE_ADVANCE_DAYS = 10

# ==================================================
# CSS - ENTERPRISE THEME
# ==================================================
st.markdown("""
<style>
@import url('https://fonts.googleapis.com/css2?family=Inter:wght@400;500;600;700&display=swap');

/* ============ GLOBAL RESET & THEME ============ */
html, body, [class*="css"] {
    font-family: 'Inter', -apple-system, sans-serif;
    background-color: #f9fafb !important;
    color: #111827;
}

/* Hide Streamlit default header/footer and sidebar */
#MainMenu {visibility: hidden;}
footer {visibility: hidden;}
header[data-testid="stHeader"] { display: none !important; }
section[data-testid="stSidebar"] { display: none !important; }

/* Hide the hidden trigger buttons */
div[class*="st-key-hidden_admin_btn"],
div[class*="st-key-hidden_home_btn"],
div[class*="st-key-hidden_dash_btn"],
div[class*="st-key-hidden_monthly_btn"] {
    display: none !important;
    height: 0 !important;
    margin: 0 !important;
    padding: 0 !important;
}

/* Adjust main container padding for fixed navbar */
.block-container {
    padding-top: 24px !important;
    padding-bottom: 2rem !important;
    max-width: 95% !important;
    margin: 0 auto !important;
}

/* ============ FIXED TOP NAVBAR ============ */
.top-navbar {
    position: fixed;
    top: 0; left: 0; right: 0;
    height: 60px;
    background: #ffffff;
    border-bottom: 1px solid #e5e7eb;
    display: flex;
    align-items: center;
    justify-content: space-between;
    padding: 0 24px;
    z-index: 9999;
}

.nav-left {
    display: flex;
    align-items: center;
    gap: 32px;
}

.nav-brand {
    display: flex;
    align-items: center;
    gap: 16px;
    cursor: pointer;
    text-decoration: none;
    padding-right: 16px;
    border-right: 1px solid #e5e7eb;
}

.nav-logo {
    height: 32px;
    width: auto;
}

.nav-title {
    font-size: 16px;
    font-weight: 600;
    color: #111827;
}

/* Inline Nav Tabs */
.nav-tabs-inline {
    display: flex;
    gap: 8px;
}
.nav-tab-btn {
    display: flex;
    align-items: center;
    gap: 8px;
    background: transparent;
    border: 1px solid transparent;
    padding: 6px 12px;
    font-size: 14px;
    font-weight: 500;
    color: #4b5563;
    cursor: pointer;
    border-radius: 6px;
    transition: all 0.2s;
}
.nav-tab-btn:hover {
    background: #f9fafb;
    color: #111827;
}
.nav-tab-btn.active {
    background: #e6f4ea;
    color: #065f46;
    border: 1px solid #e6f4ea;
}

.nav-right {
    display: flex;
    align-items: center;
    gap: 16px;
}

.nav-admin-btn {
    background: #ffffff;
    border: 1px solid #d1d5db;
    color: #374151;
    padding: 6px 16px;
    border-radius: 6px;
    font-size: 13px;
    font-weight: 500;
    cursor: pointer;
    transition: all 0.2s;
    display: flex;
    align-items: center;
    gap: 8px;
}
.nav-admin-btn:hover {
    background: #f3f4f6;
    border-color: #9ca3af;
}

/* ============ PAGE HEADER ============ */
.page-header {
    display: flex;
    justify-content: space-between;
    align-items: flex-end;
    margin-bottom: 24px;
}
.page-title {
    font-size: 24px;
    font-weight: 600;
    color: #111827;
    margin: 0 0 8px 0;
    display: flex;
    align-items: center;
    gap: 10px;
}
.page-subtitle {
    font-size: 13px;
    color: #6b7280;
    margin: 0;
}
.agent-status {
    font-size: 13px;
    color: #059669;
    background: #ecfdf5;
    padding: 4px 12px;
    border-radius: 100px;
    display: inline-flex;
    align-items: center;
    gap: 6px;
    border: 1px solid #d1fae5;
}

/* ============ KPI CARDS ============ */
.kpi-row {
    display: flex;
    gap: 16px;
    margin-bottom: 24px;
}
.kpi-card {
    flex: 1;
    background: #ffffff;
    border: 1px solid #e5e7eb;
    border-radius: 12px;
    padding: 16px 20px;
    box-shadow: 0 1px 2px rgba(0,0,0,0.02);
}
.kpi-title {
    font-size: 12px;
    font-weight: 500;
    color: #6b7280;
    display: flex;
    align-items: center;
    gap: 6px;
    margin-bottom: 8px;
}
.kpi-value {
    font-size: 28px;
    font-weight: 600;
    color: #111827;
    line-height: 1.2;
}
.kpi-sub {
    font-size: 12px;
    color: #6b7280;
    margin-top: 4px;
}
.kpi-sub-red {
    color: #ef4444;
    background: #fef2f2;
    padding: 2px 6px;
    border-radius: 4px;
    display: inline-block;
    margin-top: 4px;
}

/* ============ FILTERS & TABS ============ */
.filter-section {
    background: #ffffff;
    border: 1px solid #e5e7eb;
    border-radius: 12px;
    padding: 16px;
    margin-bottom: 24px;
}

div[data-testid="stRadio"] > div {
    display: flex;
    gap: 8px;
    flex-direction: row;
}
div[data-testid="stRadio"] label {
    background: #f3f4f6;
    padding: 8px 16px !important;
    border-radius: 8px;
    cursor: pointer;
    font-size: 13px;
    font-weight: 500;
    color: #4b5563;
    border: 1px solid transparent;
    margin: 0 !important;
    transition: all 0.2s;
}
div[data-testid="stRadio"] label[data-checked="true"] {
    background: #ffffff;
    border-color: #d1d5db;
    color: #111827;
    box-shadow: 0 1px 2px rgba(0,0,0,0.05);
}
div[data-testid="stRadio"] label > div:first-child {
    display: none !important;
}

div[data-testid="stSelectbox"] label {
    display: none !important;
}

/* ============ DATA TABLE ============ */
.table-container {
    background: #ffffff;
    border: 1px solid #e5e7eb;
    border-radius: 12px;
    overflow: hidden;
    box-shadow: 0 1px 3px rgba(0,0,0,0.02);
    margin-bottom: 24px;
}
.table-header {
    background: #f9fafb;
    border-bottom: 1px solid #e5e7eb;
    padding: 12px 16px;
    font-size: 12px;
    font-weight: 500;
    color: #6b7280;
}

.badge {
    display: inline-flex;
    align-items: center;
    padding: 4px 8px;
    border-radius: 6px;
    font-size: 12px;
    font-weight: 500;
}
.badge-green { background: #ecfdf5; color: #065f46; }
.badge-yellow { background: #fffbeb; color: #92400e; }
.badge-red { background: #fef2f2; color: #991b1b; }

/* Streamlit button overrides for table */
div[data-testid="stButton"] > button {
    background: transparent !important;
    border: 1px solid #d1d5db !important;
    color: #374151 !important;
    font-weight: 500 !important;
    padding: 4px 12px !important;
    min-height: 28px !important;
    height: 28px !important;
    box-shadow: none !important;
    font-size: 12px !important;
}
div[data-testid="stButton"] > button:hover {
    background: #f3f4f6 !important;
    color: #111827 !important;
    border-color: #9ca3af !important;
}

/* ============ RIGHT SIDE PANEL (DIALOG) ============ */
div[data-testid="stDialog"] > div:first-child {
    width: 550px !important;
    height: 100vh !important;
    position: fixed !important;
    top: 0 !important;
    right: 0 !important;
    bottom: 0 !important;
    margin: 0 !important;
    border-radius: 0 !important;
    border-left: 1px solid #e5e7eb !important;
    box-shadow: -10px 0 25px rgba(0,0,0,0.05) !important;
    transform: none !important;
    background: #ffffff !important;
    animation: slideInRight 0.25s ease-out;
}
@keyframes slideInRight {
    from { transform: translateX(100%); }
    to { transform: translateX(0); }
}
div[data-testid="stDialog"] button[aria-label="Close"] {
    display: none !important;
}
</style>
""", unsafe_allow_html=True)


# ==================================================
# ICON HELPER
# ==================================================
def icon(name, color="slate", size=16):
    paths = {
        "search":     '<circle cx="11" cy="11" r="8"/><path d="m21 21-4.3-4.3"/>',
        "filter":     '<polygon points="22 3 2 3 10 12.46 10 19 14 21 14 12.46 22 3"/>',
        "calendar":   '<rect width="18" height="18" x="3" y="4" rx="2"/><path d="M16 2v4M8 2v4M3 10h18"/>',
        "truck":      '<path d="M14 18V6a2 2 0 0 0-2-2H4a2 2 0 0 0-2 2v11a1 1 0 0 0 1 1h2"/><path d="M15 18H9"/><path d="M19 18h2a1 1 0 0 0 1-1v-3.65a1 1 0 0 0-.22-.624l-3.48-4.35A1 1 0 0 0 17.52 8H14"/><circle cx="17" cy="18" r="2"/><circle cx="7" cy="18" r="2"/>',
        "check-circle": '<path d="M22 11.08V12a10 10 0 1 1-5.93-9.14"/><path d="m9 11 3 3L22 4"/>',
        "alert":      '<path d="m21.73 18-8-14a2 2 0 0 0-3.48 0l-8 14A2 2 0 0 0 4 21h16a2 2 0 0 0 1.73-3Z"/><path d="M12 9v4M12 17h.01"/>',
        "x-circle":   '<circle cx="12" cy="12" r="10"/><path d="m15 9-6 6M9 9l6 6"/>',
        "file-text":  '<path d="M15 2H6a2 2 0 0 0-2 2v16a2 2 0 0 0 2 2h12a2 2 0 0 0 2-2V7Z"/><path d="M14 2v4a2 2 0 0 0 2 2h4"/><path d="M10 9H8M16 13H8M16 17H8"/>',
        "file":       '<path d="M15 2H6a2 2 0 0 0-2 2v16a2 2 0 0 0 2 2h12a2 2 0 0 0 2-2V7Z"/><path d="M14 2v4a2 2 0 0 0 2 2h4"/>',
        "clock":      '<circle cx="12" cy="12" r="10"/><path d="M12 6v6l4 2"/>',
        "shield":     '<path d="M20 13c0 5-3.5 7.5-7.66 8.95a1 1 0 0 1-.67-.01C7.5 20.5 4 18 4 13V6a1 1 0 0 1 1-1c2 0 4.5-1.2 6.24-2.72a1.17 1.17 0 0 1 1.52 0C14.51 3.81 17 5 19 5a1 1 0 0 1 1 1z"/>',
        "activity":   '<path d="M22 12h-4l-3 9L9 3l-3 9H2"/>',
        "list":       '<line x1="8" y1="6" x2="21" y2="6"></line><line x1="8" y1="12" x2="21" y2="12"></line><line x1="8" y1="18" x2="21" y2="18"></line><line x1="3" y1="6" x2="3.01" y2="6"></line><line x1="3" y1="12" x2="3.01" y2="12"></line><line x1="3" y1="18" x2="3.01" y2="18"></line>',
    }
    path = paths.get(name, paths["file"])
    colors = {
        "blue": "#3b82f6", "green": "#10b981", "yellow": "#f59e0b",
        "red": "#ef4444", "slate": "#6b7280", "white": "#ffffff", "dark-green": "#065f46"
    }
    c = colors.get(color, "#6b7280")
    return f'<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 24 24" width="{size}" height="{size}" fill="none" stroke="{c}" stroke-width="2" stroke-linecap="round" stroke-linejoin="round">{path}</svg>'


# ==================================================
# SESSION STATE
# ==================================================
if "dialog_open" not in st.session_state:
    st.session_state.dialog_open = False
if "dialog_vehicle" not in st.session_state:
    st.session_state.dialog_vehicle = None
if "search_query" not in st.session_state:
    st.session_state.search_query = ""
if "admin_trigger" not in st.session_state:
    st.session_state.admin_trigger = False
if "active_page" not in st.session_state:
    st.session_state.active_page = "Dashboard"


# ==================================================
# DIALOG FUNCTIONS
# ==================================================
@st.dialog("📬 Contact Admin", width="large")
def show_query_dialog():
    st.markdown("Submit your query and it will be sent directly to the admin.")
    with st.form("query_form", clear_on_submit=True):
        col1, col2 = st.columns(2)
        with col1: name = st.text_input("Your Name")
        with col2: email = st.text_input("Your Email")
        col3, col4 = st.columns(2)
        with col3:
            issue_type = st.selectbox("Issue Type", ["Incorrect Expiry Date", "Missing Document Link", "Vehicle Details Wrong", "System Error", "Other"])
        with col4:
            vehicle_no = st.text_input("Vehicle Number (Optional)")
        description = st.text_area("Describe the Issue", height=100)
        submitted = st.form_submit_button("📨 Submit Query", width="stretch", type="primary")
        if submitted:
            if not name or not description:
                st.error("⚠️ Please provide your Name and a Description.")
            else:
                try:
                    file_exists = os.path.isfile(QUERY_FILE)
                    with open(QUERY_FILE, mode='a', newline='', encoding='utf-8') as f:
                        writer = csv.writer(f)
                        if not file_exists:
                            writer.writerow(["Time", "Name", "Email", "Issue Type", "Vehicle No", "Description"])
                        writer.writerow([pd.Timestamp.now().strftime("%d-%b-%Y %I:%M %p"), name, email, issue_type, vehicle_no, description])
                    st.success("✅ Query submitted successfully!")
                    st.rerun()
                except Exception as e:
                    st.error(f"❌ Failed to save query. Error: {str(e)}")


@st.dialog("🛡️ Admin Portal", width="large")
def show_admin_portal():
    admin_password = st.text_input("Enter Admin Password", type="password", key="admin_pw")
    if admin_password == "admin123":
        st.success("✅ Access Granted")
        st.divider()
        st.markdown("#### 📬 Submitted Queries")
        if os.path.exists(QUERY_FILE):
            df_queries = pd.read_csv(QUERY_FILE)
            if not df_queries.empty:
                st.dataframe(df_queries, width="stretch", hide_index=True)
                csv_data = df_queries.to_csv(index=False).encode("utf-8")
                st.download_button("📥 Download Queries", data=csv_data, file_name="fleet_queries.csv", mime="text/csv")
            else: st.info("No queries have been submitted yet.")
        else: st.info("No queries have been submitted yet.")
        st.divider()
        st.markdown("#### 📊 Monthly Expiry Report")
        rc1, rc2 = st.columns([1, 1])
        with rc1: months_ahead = st.number_input("Months Ahead", min_value=1, max_value=24, value=12)
        with rc2: advance_days = st.number_input("Advance (days)", min_value=0, max_value=60, value=DUE_DATE_ADVANCE_DAYS)
        dfs_by_entity = {}
        actual_sheets = get_actual_sheets()
        for ent in ("SWPE", "SWIN"):
            resolved = None
            for cand in COMPLIANCE_SHEETS_ATTEMPT[ent]:
                for s in actual_sheets:
                    if s.strip().upper() == cand.strip().upper():
                        resolved = s; break
                if resolved: break
            if resolved: dfs_by_entity[ent] = load_sheet(resolved)
        if dfs_by_entity:
            report_df = build_merged_monthly_expiry_report(dfs_by_entity, months_ahead=int(months_ahead), advance_days=int(advance_days))
            if not report_df.empty:
                excel_bytes = to_excel_bytes(report_df, sheet_name="Monthly Expiry")
                fname = f"Fleet_Monthly_Expiry_Report_{pd.Timestamp.today().strftime('%Y-%m')}.xlsx"
                st.download_button("📥 Download Merged Report (.xlsx)", data=excel_bytes, file_name=fname, mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", width="stretch", type="primary")
                st.caption(f"Total rows: {len(report_df)}")
            else: st.info("No documents due in the selected window.")
        else: st.error("❌ Could not load sheets.")
    elif admin_password: st.error("❌ Incorrect Password")


# ==================================================
# LOAD HELPERS
# ==================================================
@st.cache_data(ttl=3600)
def get_actual_sheets():
    if not os.path.exists(FILE_PATH): return []
    try:
        with open(FILE_PATH, "rb") as f: data = f.read()
        wb = openpyxl.load_workbook(io.BytesIO(data), read_only=True)
        names = wb.sheetnames; wb.close()
        return names
    except Exception: return []

@st.cache_data(ttl=3600)
def load_sheet(sheet_name):
    if not os.path.exists(FILE_PATH): return None
    for attempt in range(3):
        try:
            with open(FILE_PATH, "rb") as f: data = f.read()
            df = pd.read_excel(io.BytesIO(data), sheet_name=sheet_name, header=0, engine="openpyxl")
            df.columns = df.columns.str.strip()
            return df
        except PermissionError: time.sleep(1)
        except Exception: return None
    return None

@st.cache_data(ttl=3600)
def load_hyperlinks(sheet_name):
    if not os.path.exists(FILE_PATH): return {}
    try:
        with open(FILE_PATH, "rb") as f: data = f.read()
        wb = openpyxl.load_workbook(io.BytesIO(data), data_only=False)
        ws = wb[sheet_name]
        links = {}
        for row in ws.iter_rows():
            for cell in row:
                url = None
                if cell.hyperlink and cell.hyperlink.target: url = cell.hyperlink.target
                elif isinstance(cell.value, str) and cell.value.upper().startswith("=HYPERLINK"):
                    m = re.match(r'=HYPERLINK\(\s*"([^"]+)"', cell.value, re.IGNORECASE)
                    if m: url = m.group(1)
                elif isinstance(cell.value, str) and cell.value.strip().lower().startswith(("http://", "https://")):
                    url = cell.value.strip()
                if url: links.setdefault(cell.row, {})[cell.column_letter] = url
        return links
    except Exception: return {}

def clean_days_left(series):
    def parse(v):
        if pd.isna(v): return None
        if isinstance(v, (int, float)): return int(v)
        s = str(v).strip().upper()
        if "EXPIRED" in s: return -1
        if s == "LTT": return 99999
        if s == "ACTIVE": return 9999
        if s == "EXPIRING SOON": return 15
        m = re.search(r"-?\d+", s)
        return int(m.group()) if m else None
    return series.apply(parse)

def status_badge(days):
    if days is None or (isinstance(days, float) and pd.isna(days)):
        return '<span class="badge badge-yellow">N/A</span>'
    d = int(days)
    if d < 0: return '<span class="badge badge-red">🔴 Expired</span>'
    if d <= 30: return '<span class="badge badge-yellow">🟡 Expiring</span>'
    return '<span class="badge badge-green">🟢 Active</span>'

def get_doc_url(doc_label, col_letter, hyperlinks, excel_row, vehicle, veh_col, sheet_name=None):
    url = hyperlinks.get(excel_row, {}).get(col_letter)
    if url: return url
    try:
        veh_no = str(vehicle[veh_col]).strip().replace(" ", "%20")
        return f"{SHAREPOINT_SEARCH_BASE}{doc_label}%20{veh_no}"
    except Exception: return None

def build_monthly_summary(df, months_ahead=12, advance_days=DUE_DATE_ADVANCE_DAYS):
    today = pd.Timestamp.today().normalize()
    cutoff = today + pd.DateOffset(months=months_ahead)
    summary = {}
    for doc_name, cfg in DOC_CONFIG.items():
        col = cfg["expiry"]
        if col not in df.columns: continue
        for _, row in df.iterrows():
            val = row.get(col)
            if pd.isna(val): continue
            try: expiry = pd.to_datetime(val)
            except Exception: continue
            due = expiry - pd.Timedelta(days=advance_days)
            if due < today or due > cutoff: continue
            key = (due.year, due.month)
            if key not in summary:
                summary[key] = {
                    "year": due.year, "month": due.month,
                    "month_name": due.strftime("%B %Y"),
                    "total": 0, "docs": {}, "days_left_min": None, "items": [],
                }
            summary[key]["total"] += 1
            summary[key]["docs"][doc_name] = summary[key]["docs"].get(doc_name, 0) + 1
            days_left = (due - today).days
            if summary[key]["days_left_min"] is None or days_left < summary[key]["days_left_min"]:
                summary[key]["days_left_min"] = days_left
            summary[key]["items"].append({
                "Vehicle No": row.get(df.columns[0], ""),
                "Vehicle Name": row.get(df.columns[1], ""),
                "Document": doc_name,
                "Expiry Date": expiry,
                "Due Date": due,
                "Days Until Due": days_left,
            })
    return [summary[k] for k in sorted(summary.keys())]

def build_monthly_summary_multi(dfs_by_entity, months_ahead=12, advance_days=DUE_DATE_ADVANCE_DAYS):
    """Build a monthly summary that merges data from multiple entities (SWPE + SWIN)."""
    today = pd.Timestamp.today().normalize()
    cutoff = today + pd.DateOffset(months=months_ahead)
    summary = {}
    for ent, df in dfs_by_entity.items():
        if df is None or df.empty:
            continue
        veh_col, name_col = df.columns[0], df.columns[1]
        for doc_name, cfg in DOC_CONFIG.items():
            col = cfg["expiry"]
            if col not in df.columns:
                continue
            for _, row in df.iterrows():
                val = row.get(col)
                if pd.isna(val):
                    continue
                try:
                    expiry = pd.to_datetime(val)
                except Exception:
                    continue
                due = expiry - pd.Timedelta(days=advance_days)
                if due < today or due > cutoff:
                    continue
                key = (due.year, due.month)
                if key not in summary:
                    summary[key] = {
                        "year": due.year, "month": due.month,
                        "month_name": due.strftime("%B %Y"),
                        "total": 0, "docs": {}, "days_left_min": None,
                        "items": [],
                    }
                summary[key]["total"] += 1
                summary[key]["docs"][doc_name] = summary[key]["docs"].get(doc_name, 0) + 1
                days_left = (due - today).days
                if summary[key]["days_left_min"] is None or days_left < summary[key]["days_left_min"]:
                    summary[key]["days_left_min"] = days_left
                summary[key]["items"].append({
                    "Entity": ent,
                    "Vehicle No": row.get(veh_col, ""),
                    "Vehicle Name": row.get(name_col, ""),
                    "Document": doc_name,
                    "Expiry Date": expiry,
                    "Due Date": due,
                    "Days Until Due": days_left,
                })
    return [summary[k] for k in sorted(summary.keys())]

def build_monthly_expiry_report(df, entity, months_ahead=12, advance_days=DUE_DATE_ADVANCE_DAYS):
    today = pd.Timestamp.today().normalize()
    cutoff = today + pd.DateOffset(months=months_ahead)
    rows = []
    veh_col, name_col = df.columns[0], df.columns[1]
    for doc_name, cfg in DOC_CONFIG.items():
        exp_col = cfg["expiry"]
        if exp_col not in df.columns: continue
        for _, row in df.iterrows():
            val = row.get(exp_col)
            if pd.isna(val): continue
            try: expiry = pd.to_datetime(val).normalize()
            except Exception: continue
            due = expiry - pd.Timedelta(days=advance_days)
            if due < today or due > cutoff: continue
            day_left = (expiry - today).days
            checked = day_left <= 30
            rows.append({
                "Status": "☑" if checked else "☐", "Serial No.": None, "Entity": entity,
                "Expiry Type": doc_name, "Vehicle No": row.get(veh_col, ""),
                "Vehicle Name": row.get(name_col, ""), "Expiry Date": expiry,
                "Due Date": due, "Day Left": f"{day_left} days", "_sort_due": due,
            })
    if not rows: return pd.DataFrame()
    out = pd.DataFrame(rows).sort_values("_sort_due").reset_index(drop=True)
    out["Serial No."] = range(1, len(out) + 1)
    out["Expiry Date"] = out["Expiry Date"].dt.strftime("%m/%d/%Y")
    out["Due Date"] = out["Due Date"].dt.strftime("%m/%d/%Y")
    return out.drop(columns="_sort_due")

def build_merged_monthly_expiry_report(dfs_by_entity, months_ahead=12, advance_days=DUE_DATE_ADVANCE_DAYS):
    parts = []
    for ent, df in dfs_by_entity.items():
        if df is not None and not df.empty:
            part = build_monthly_expiry_report(df, ent, months_ahead, advance_days)
            if not part.empty: parts.append(part)
    if not parts: return pd.DataFrame()
    merged = pd.concat(parts, ignore_index=True)
    merged["_sort_due"] = pd.to_datetime(merged["Due Date"], format="%m/%d/%Y")
    merged = merged.sort_values(["_sort_due", "Entity", "Vehicle No"]).reset_index(drop=True)
    merged["Serial No."] = range(1, len(merged) + 1)
    return merged.drop(columns="_sort_due")

def to_excel_bytes(df, sheet_name="Monthly Expiry"):
    from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
    from openpyxl.utils import get_column_letter as _gcl
    buf = io.BytesIO()
    with pd.ExcelWriter(buf, engine="openpyxl") as writer:
        df.to_excel(writer, index=False, sheet_name=sheet_name, startrow=1)
        ws = writer.sheets[sheet_name]
        ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(df.columns))
        tcell = ws.cell(row=1, column=1, value=f"Vehicle Compliance Report – {pd.Timestamp.today().strftime('%b %Y')}")
        tcell.font = Font(bold=True, size=14)
        tcell.alignment = Alignment(horizontal="center", vertical="center")
        ws.row_dimensions[1].height = 28
        header_fill = PatternFill("solid", fgColor="D9E1F2")
        thin = Side(style="thin", color="B0B0B0")
        border = Border(left=thin, right=thin, top=thin, bottom=thin)
        for c_idx, col_name in enumerate(df.columns, start=1):
            cell = ws.cell(row=2, column=c_idx, value=col_name)
            cell.font = Font(bold=True, size=11); cell.fill = header_fill
            cell.alignment = Alignment(horizontal="center", vertical="center"); cell.border = border
        for r in range(3, 3 + len(df)):
            for c in range(1, len(df.columns) + 1):
                ws.cell(row=r, column=c).border = border
                ws.cell(row=r, column=c).alignment = Alignment(horizontal="center", vertical="center")
        for c_idx, col_name in enumerate(df.columns, start=1):
            max_len = max([len(str(col_name))] + [len(str(v)) for v in df[col_name].astype(str).values])
            ws.column_dimensions[_gcl(c_idx)].width = min(max_len + 4, 42)
    buf.seek(0)
    return buf.getvalue()


# ==================================================
# DATA LOADING & NAVBAR
# ==================================================
actual_sheets = get_actual_sheets()

# 1. Render Navbar (Fixed with inline tabs matching Cairn)
logo_html = f'<img src="data:{LOGO_MIME};base64,{LOGO_B64}" class="nav-logo">' if LOGO_B64 else '<span style="font-weight:800;color:#111">FLEET</span>'

is_dash = "active" if st.session_state.active_page == "Dashboard" else ""
is_monthly = "active" if st.session_state.active_page == "Monthly Breakdown" else ""

icon_dash_color = "dark-green" if is_dash else "slate"
icon_monthly_color = "dark-green" if is_monthly else "slate"

# CSS/HTML Fix: Removing all leading spaces to prevent Streamlit from rendering it as a code block
navbar_html = f"""<div class="top-navbar">
<div class="nav-left">
<div class="nav-brand" id="nav-home-trigger">
{logo_html}
<span class="nav-title">Fleet Compliance</span>
</div>
<div class="nav-tabs-inline">
<button class="nav-tab-btn {is_dash}" id="nav-dash-trigger">
{icon("list", icon_dash_color, 16)} Dashboard
</button>
<button class="nav-tab-btn {is_monthly}" id="nav-monthly-trigger">
{icon("activity", icon_monthly_color, 16)} Monthly Breakdown
</button>
</div>
</div>
<div class="nav-right">
<div class="nav-admin-btn" id="nav-admin-trigger">
{icon("shield", "slate", 14)} Admin
</div>
</div>
</div>"""
st.markdown(navbar_html, unsafe_allow_html=True)

# JS to trigger the hidden buttons
components.html("""
<script>
    setTimeout(function() {
        const btnAdmin = window.parent.document.getElementById('nav-admin-trigger');
        if (btnAdmin) btnAdmin.addEventListener('click', () => {
            for (let b of window.parent.document.querySelectorAll('button')) {
                if (b.innerText.includes('TriggerAdmin')) { b.click(); break; }
            }
        });
        
        const btnHome = window.parent.document.getElementById('nav-home-trigger');
        if (btnHome) btnHome.addEventListener('click', () => {
            for (let b of window.parent.document.querySelectorAll('button')) {
                if (b.innerText.includes('TriggerHome')) { b.click(); break; }
            }
        });

        const btnDash = window.parent.document.getElementById('nav-dash-trigger');
        if (btnDash) btnDash.addEventListener('click', () => {
            for (let b of window.parent.document.querySelectorAll('button')) {
                if (b.innerText.includes('TriggerDash')) { b.click(); break; }
            }
        });

        const btnMonthly = window.parent.document.getElementById('nav-monthly-trigger');
        if (btnMonthly) btnMonthly.addEventListener('click', () => {
            for (let b of window.parent.document.querySelectorAll('button')) {
                if (b.innerText.includes('TriggerMonthly')) { b.click(); break; }
            }
        });
    }, 500);
</script>
""", height=0)

# Hidden triggers
if st.button("TriggerAdmin", key="hidden_admin_btn"):
    st.session_state.admin_trigger = True
    st.rerun()

if st.button("TriggerHome", key="hidden_home_btn"):
    st.session_state.active_page = "Dashboard"
    st.rerun()

if st.button("TriggerDash", key="hidden_dash_btn"):
    st.session_state.active_page = "Dashboard"
    st.rerun()

if st.button("TriggerMonthly", key="hidden_monthly_btn"):
    st.session_state.active_page = "Monthly Breakdown"
    st.rerun()

if not st.session_state.dialog_open and st.session_state.admin_trigger:
    st.session_state.admin_trigger = False
    show_admin_portal()


# 2. Render Page Content Based on State
if st.session_state.active_page == "Monthly Breakdown":
    # ==========================================
    # MONTHLY BREAKDOWN PAGE
    # ==========================================
    st.markdown(f"""
    <div class="page-header">
        <div>
            <h1 class="page-title">
                {icon("calendar", "slate", 24)} Monthly Breakdown
            </h1>
            <p class="page-subtitle">Upcoming document expirations grouped by month</p>
        </div>
    </div>
    """, unsafe_allow_html=True)

    # Entity Toggle for Monthly Breakdown (now includes "Both")
    entity_monthly = st.radio(
        "Entity", ["SWPE", "SWIN", "Both"],
        horizontal=True, label_visibility="collapsed", key="entity_monthly"
    )

    # ---- Resolve and load sheet(s) ----
    def _resolve_sheet(ent):
        for candidate in COMPLIANCE_SHEETS_ATTEMPT[ent]:
            for s in actual_sheets:
                if s.strip().upper() == candidate.strip().upper():
                    return s
        return None

    dfs_by_entity = {}
    if entity_monthly == "Both":
        for ent in ("SWPE", "SWIN"):
            real = _resolve_sheet(ent)
            if real:
                d = load_sheet(real)
                if d is not None:
                    dfs_by_entity[ent] = d
    else:
        real = _resolve_sheet(entity_monthly)
        if real:
            d = load_sheet(real)
            if d is not None:
                dfs_by_entity[entity_monthly] = d

    if not dfs_by_entity:
        st.error("❌ Could not load data. Ensure Excel file is not open elsewhere.")
    else:
        st.markdown(
            "<p style='color:#6b7280; font-size:13px; margin-top:16px; margin-bottom:16px;'>"
            "Due date = Expiry Date − 10 days · Click any month to see the vehicle list</p>",
            unsafe_allow_html=True,
        )

        monthly = build_monthly_summary_multi(
            dfs_by_entity, months_ahead=12, advance_days=DUE_DATE_ADVANCE_DAYS
        )

        if not monthly:
            st.info("No documents due in the next 12 months.")
        else:
            cols = st.columns(3)
            for i, item in enumerate(monthly):
                with cols[i % 3]:
                    days = item["days_left_min"] if item["days_left_min"] is not None else 999
                    if days < 0:
                        icon_char = "🔴"
                    elif days <= 30:
                        icon_char = "🟡"
                    else:
                        icon_char = "🟢"
                    pills_text = " · ".join(
                        f"{count} {doc}" for doc, count in item["docs"].items()
                    )
                    btn_label = (
                        f"{icon_char}  {item['month_name']}   ({item['total']})\n{pills_text}"
                    )

                    if st.button(
                        btn_label,
                        key=f"month_{item['year']}_{item['month']}",
                        width="stretch",
                    ):
                        st.session_state.selected_month = (item["year"], item["month"])
                        st.rerun()

            if st.session_state.get("selected_month") is not None:
                sel_year, sel_month = st.session_state.selected_month
                sel_data = next(
                    (m for m in monthly if m["year"] == sel_year and m["month"] == sel_month),
                    None,
                )
                if sel_data:
                    st.markdown("<div style='height:16px'></div>", unsafe_allow_html=True)
                    st.markdown(
                        f'<div style="display:flex;align-items:center;gap:10px;font-size:20px;'
                        f'font-weight:600;color:#111827;">{icon("file-text", "slate", 20)}'
                        f'<span>Vehicles due in {sel_data["month_name"]}</span></div>',
                        unsafe_allow_html=True,
                    )
                    colA, colB = st.columns([4, 1])
                    with colB:
                        if st.button("✖  Close", key="close_month", width="stretch"):
                            st.session_state.selected_month = None
                            st.rerun()

                    items_df = pd.DataFrame(sel_data["items"])
                    if not items_df.empty:
                        items_df["Expiry Date"] = pd.to_datetime(
                            items_df["Expiry Date"]
                        ).dt.strftime("%d-%b-%Y")
                        items_df["Due Date"] = pd.to_datetime(
                            items_df["Due Date"]
                        ).dt.strftime("%d-%b-%Y")

                        # Show Entity column only when "Both" is selected
                        if entity_monthly == "Both":
                            items_df = items_df[
                                ["Entity", "Vehicle No", "Vehicle Name", "Document",
                                 "Expiry Date", "Due Date", "Days Until Due"]
                            ]
                        else:
                            items_df = items_df[
                                ["Vehicle No", "Vehicle Name", "Document",
                                 "Expiry Date", "Due Date", "Days Until Due"]
                            ]

                        st.dataframe(
                            items_df,
                            width="stretch",
                            hide_index=True,
                            column_config={
                                "Days Until Due": st.column_config.NumberColumn(
                                    "Days Until Due", format="%d"
                                )
                            },
                        )

else:
    # ==========================================
    # DASHBOARD PAGE
    # ==========================================
    
    # Page Header
    st.markdown(f"""
    <div class="page-header">
        <div>
            <h1 class="page-title">
                {icon("truck", "slate", 24)} Dashboard Overview
            </h1>
            <p class="page-subtitle">Fleet compliance status as of {pd.Timestamp.today().strftime('%B %d, %Y')}</p>
        </div>
        <div class="agent-status">
            {icon("check-circle", "green", 14)} System active
        </div>
    </div>
    """, unsafe_allow_html=True)

    # Filter Section (MOVED BELOW KPIS - AWAITING DATA)
    with st.container():
        col_entity, col_doc, col_year, col_month, col_search = st.columns([1.5, 2, 1.5, 1.5, 3])
        
        with col_entity:
            entity = st.radio("Entity", ["SWPE", "SWIN"], horizontal=True, label_visibility="collapsed")

        real_sheet = None
        for candidate in COMPLIANCE_SHEETS_ATTEMPT[entity]:
            for s in actual_sheets:
                if s.strip().upper() == candidate.strip().upper():
                    real_sheet = s
                    break
            if real_sheet: break

        if real_sheet is None:
            st.error(f"❌ Sheet '{entity}' not found in Excel file.")
            st.stop()

        df_all = load_sheet(real_sheet)
        hyperlinks = load_hyperlinks(real_sheet)

        if df_all is None:
            st.error("❌ Could not load data. Ensure Excel file is not open elsewhere.")
            st.stop()

        with col_doc:
            doc_type = st.selectbox("Document Type", list(DOC_CONFIG.keys()), label_visibility="collapsed")
            cfg = DOC_CONFIG[doc_type]

        if cfg["expiry"] in df_all.columns:
            df_all["_Expiry"] = pd.to_datetime(df_all[cfg["expiry"]], errors="coerce")
            df_all["_DaysLeft"] = (df_all["_Expiry"] - pd.Timestamp.today()).dt.days
        else:
            df_all["_Expiry"] = pd.NaT
            df_all["_DaysLeft"] = None

        if df_all["_DaysLeft"].isna().all() and cfg["days"] in df_all.columns:
            df_all["_DaysLeft"] = clean_days_left(df_all[cfg["days"]])

        df_all["_DaysLeft"] = pd.to_numeric(df_all["_DaysLeft"], errors="coerce")
        df_all["_Year"] = df_all["_Expiry"].dt.year
        df_all["_Month"] = df_all["_Expiry"].dt.month

        with col_year:
            years = ["All Years"] + sorted(df_all["_Year"].dropna().unique().astype(int).tolist())
            year_sel = st.selectbox("Year", years, label_visibility="collapsed")

        with col_month:
            month_names = {1:"January",2:"February",3:"March",4:"April",5:"May",6:"June",7:"July",8:"August",9:"September",10:"October",11:"November",12:"December"}
            month_sel = st.selectbox("Month", ["All Months"] + list(month_names.values()), label_visibility="collapsed")
        
        with col_search:
            search_query = st.text_input("Search", placeholder="🔎 Search vehicle no, name...", label_visibility="collapsed")

    df_filtered = df_all.copy()
    if year_sel != "All Years":
        df_filtered = df_filtered[df_filtered["_Year"] == int(year_sel)]
    if month_sel != "All Months":
        m_num = [k for k, v in month_names.items() if v == month_sel][0]
        df_filtered = df_filtered[df_filtered["_Month"] == m_num]
    if search_query.strip():
        q = search_query.strip().lower()
        mask = df_filtered.apply(lambda row: q in " ".join(str(v).lower() for v in row.values if pd.notna(v)), axis=1)
        df_filtered = df_filtered[mask]

    # KPI Cards (NOW CALCULATED AFTER FILTERS)
    total_v = len(df_filtered)
    active_v = int((df_filtered["_DaysLeft"] > 30).sum())
    expiring_v = int(((df_filtered["_DaysLeft"] >= 0) & (df_filtered["_DaysLeft"] <= 30)).sum())
    expired_v = int((df_filtered["_DaysLeft"] < 0).sum())

    st.markdown(f"""
    <div class="kpi-row">
        <div class="kpi-card">
            <div class="kpi-title">{icon("truck", "slate", 14)} Total Vehicles</div>
            <div class="kpi-value">{total_v}</div>
        </div>
        <div class="kpi-card">
            <div class="kpi-title">{icon("check-circle", "green", 14)} Active</div>
            <div class="kpi-value">{active_v}</div>
            <div class="kpi-sub">Valid for > 30 days</div>
        </div>
        <div class="kpi-card">
            <div class="kpi-title">{icon("alert", "yellow", 14)} Expiring Soon</div>
            <div class="kpi-value">{expiring_v}</div>
            <div class="kpi-sub">Due within 30 days</div>
        </div>
        <div class="kpi-card">
            <div class="kpi-title">{icon("x-circle", "red", 14)} Expired</div>
            <div class="kpi-value">{expired_v}</div>
            {f'<div class="kpi-sub kpi-sub-red">Requires immediate action</div>' if expired_v > 0 else '<div class="kpi-sub">All clear</div>'}
        </div>
    </div>
    """, unsafe_allow_html=True)


    # Data Table
    st.markdown(f"### {doc_type} Records")

    if len(df_filtered) == 0:
        st.info("No vehicles match the current search or filters.")
    else:
        VEH_COL = df_filtered.columns[0]
        NAME_COL = df_filtered.columns[1]

        st.markdown('<div class="table-container">', unsafe_allow_html=True)
        
        h_c1, h_c2, h_c3, h_c4, h_c5, h_c6 = st.columns([1, 2, 3, 2, 1, 1.5])
        with h_c1: st.markdown("<div class='table-header' style='background:transparent; padding:0; border:none;'>Action</div>", unsafe_allow_html=True)
        with h_c2: st.markdown("<div class='table-header' style='background:transparent; padding:0; border:none;'>Vehicle No</div>", unsafe_allow_html=True)
        with h_c3: st.markdown("<div class='table-header' style='background:transparent; padding:0; border:none;'>Vehicle Name</div>", unsafe_allow_html=True)
        with h_c4: st.markdown("<div class='table-header' style='background:transparent; padding:0; border:none;'>Expiry Date</div>", unsafe_allow_html=True)
        with h_c5: st.markdown("<div class='table-header' style='background:transparent; padding:0; border:none;'>Days Left</div>", unsafe_allow_html=True)
        with h_c6: st.markdown("<div class='table-header' style='background:transparent; padding:0; border:none;'>Status</div>", unsafe_allow_html=True)
        
        st.markdown("<hr style='margin:0 0 10px 0; border-top:1px solid #e5e7eb;'>", unsafe_allow_html=True)

        for i, row in df_filtered.iterrows():
            c1, c2, c3, c4, c5, c6 = st.columns([1, 2, 3, 2, 1, 1.5])
            
            with c1:
                if st.button("View", key=f"view_{i}", width="stretch"):
                    st.session_state.dialog_vehicle = row[VEH_COL]
                    st.session_state.dialog_open = True
                    st.session_state.admin_trigger = False
                    st.rerun()
            
            with c2:
                st.markdown(f"<div style='padding-top:4px;font-weight:500;font-size:13px;'>{row[VEH_COL]}</div>", unsafe_allow_html=True)
            with c3:
                st.markdown(f"<div style='padding-top:4px;color:#4b5563;font-size:13px;'>{row[NAME_COL]}</div>", unsafe_allow_html=True)
            with c4:
                exp_val = row["_Expiry"]
                date_str = exp_val.strftime('%d-%b-%Y') if pd.notna(exp_val) else "—"
                st.markdown(f"<div style='padding-top:4px;font-size:13px;'>{date_str}</div>", unsafe_allow_html=True)
            with c5:
                dl = row["_DaysLeft"]
                dl_str = int(dl) if pd.notna(dl) else "—"
                st.markdown(f"<div style='padding-top:4px;font-size:13px;'>{dl_str}</div>", unsafe_allow_html=True)
            with c6:
                st.markdown(f"<div style='padding-top:2px;'>{status_badge(dl)}</div>", unsafe_allow_html=True)
                
            st.markdown("<hr style='margin:0; border-top:1px solid #f3f4f6;'>", unsafe_allow_html=True)
        
        st.markdown("</div>", unsafe_allow_html=True)


# ==================================================
# RIGHT SIDE PANEL (DIALOG)
# ==================================================
# We must ensure VEH_COL exists in the current scope before rendering the dialog.
# The easiest way is to check if it's in local variables (which it will be if on the Dashboard page).
if st.session_state.dialog_open and st.session_state.dialog_vehicle is not None and 'VEH_COL' in locals():
    veh_no_clicked = str(st.session_state.dialog_vehicle).strip().upper()
    match_rows = df_filtered[df_filtered[VEH_COL].astype(str).str.strip().str.upper() == veh_no_clicked]

    if match_rows.empty:
        st.session_state.dialog_open = False
        st.session_state.dialog_vehicle = None
        st.rerun()

    vehicle = match_rows.iloc[0]
    try: excel_row = match_rows.index[0] + 2
    except Exception: excel_row = 2

    @st.dialog(f"Vehicle Details", width="large")
    def show_vehicle_details():
        st.markdown(f"""
        <div style="margin-bottom: 24px; padding-bottom: 16px; border-bottom: 1px solid #e5e7eb;">
            <div style="font-size: 24px; font-weight: 600; color: #111827; margin-bottom: 4px;">
                {vehicle[VEH_COL]}
            </div>
            <div style="font-size: 14px; color: #6b7280;">
                {vehicle.get(NAME_COL, '')}
            </div>
        </div>
        """, unsafe_allow_html=True)

        st.markdown(f"""
        <div style="display: flex; gap: 12px; margin-bottom: 24px;">
            <div style="flex: 1; border: 1px solid #e5e7eb; border-radius: 8px; padding: 12px; background: #fafafa;">
                <div style="font-size: 11px; color: #6b7280; font-weight: 500;">RTO Location</div>
                <div style="font-size: 16px; font-weight: 600; margin-top: 4px;">{vehicle.get('RTO Location', 'N/A')}</div>
            </div>
            <div style="flex: 1; border: 1px solid #e5e7eb; border-radius: 8px; padding: 12px; background: #fafafa;">
                <div style="font-size: 11px; color: #6b7280; font-weight: 500;">Model</div>
                <div style="font-size: 16px; font-weight: 600; margin-top: 4px;">{vehicle.get('Model No.', 'N/A')}</div>
            </div>
            <div style="flex: 1; border: 1px solid #e5e7eb; border-radius: 8px; padding: 12px; background: #fafafa;">
                <div style="font-size: 11px; color: #6b7280; font-weight: 500;">Model Year</div>
                <div style="font-size: 16px; font-weight: 600; margin-top: 4px;">{vehicle.get('Model Year', 'N/A')}</div>
            </div>
        </div>
        """, unsafe_allow_html=True)

        st.markdown("#### Vehicle Specs")
        col1, col2 = st.columns(2)
        with col1:
            st.text_input("Chassis No.", str(vehicle.get('Chassis No.', '')), disabled=True)
            st.text_input("Engine No.", str(vehicle.get('Engine No', '')), disabled=True)
        with col2:
            st.text_input("Insurance Company", str(vehicle.get('Insurance Company', '')), disabled=True)
            st.text_input("Policy No.", str(vehicle.get('Policy No.', '')), disabled=True)

        st.markdown("#### Documents")
        rc_url = get_doc_url("RC", RC_COLUMN_LETTER, hyperlinks, excel_row, vehicle, VEH_COL, real_sheet)
        cols = st.columns(3)
        with cols[0]:
            if rc_url: st.link_button("📋 RC", rc_url, width="stretch")
            else: st.button("❌ RC", disabled=True, width="stretch")
                
        for idx, (doc_name, doc_cfg) in enumerate(DOC_CONFIG.items()):
            doc_url = get_doc_url(doc_name, doc_cfg["col"], hyperlinks, excel_row, vehicle, VEH_COL, real_sheet)
            with cols[(idx+1)%3]:
                if doc_url: st.link_button(f"📄 {doc_name}", doc_url, width="stretch")
                else: st.button(f"❌ {doc_name}", disabled=True, width="stretch")

        st.markdown("<div style='height:20px'></div>", unsafe_allow_html=True)
        if st.button("Close Panel", width="stretch"):
            st.session_state.dialog_open = False
            st.session_state.dialog_vehicle = None
            st.rerun()

    show_vehicle_details()

st.markdown(f"""
<div style="text-align:center; color:#9ca3af; font-size:12px; padding:40px 0 20px 0;">
    © {pd.Timestamp.now().year} Steelworks • Fleet Compliance System
</div>
""", unsafe_allow_html=True)