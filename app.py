"""VIT SCORE Project Review Evaluation Portal.

Required Streamlit secrets:
[gcp_service_account]  # standard Google service-account JSON fields
...
GOOGLE_SHEET_ID = "your_google_sheet_id"
ADMIN_USER = "your_admin_username"
ADMIN_PASS = "use-a-long-unique-password"

# SMTP Settings for Faculty Email OTP & Guide Remarks
SMTP_SERVER = "smtp.gmail.com"
SMTP_PORT = 587
SMTP_EMAIL = "your-sender-email@gmail.com"
SMTP_PASSWORD = "your-16-char-app-password"

Share the Google Sheet with the service-account email as Editor.
Google Sheet tab 'Guides' columns: Guide_ERP | Guide_Name | Guide_Email
"""
import io
import re
import time
import secrets
import smtplib
from email.message import EmailMessage
from datetime import datetime
import hashlib
import pandas as pd
import pdfplumber
import streamlit as st
import gspread
from gspread.exceptions import APIError, WorksheetNotFound
from google.oauth2.service_account import Credentials

# ---------------------------------------------------------
# 1. PAGE CONFIG & VIBRANT COLORFUL HIGH-CONTRAST CSS
# ---------------------------------------------------------
st.set_page_config(
    page_title="VIT SCORE — Project Review Evaluation Portal",
    page_icon="🎓",
    layout="wide",
    initial_sidebar_state="collapsed",
)

st.markdown(
    """
    <style>
    @import url('https://fonts.googleapis.com/css2?family=Plus+Jakarta+Sans:wght@400;500;600;700;800&display=swap');

    html, body, [class*="css"] {
        font-family: 'Plus Jakarta Sans', -apple-system, BlinkMacSystemFont, sans-serif !important;
    }

    .stApp, [data-testid="stAppViewContainer"], [data-testid="stHeader"], [data-testid="stToolbar"] {
        background: linear-gradient(135deg, #fdf2f8 0%, #ede9fe 32%, #e0f2fe 68%, #ecfdf5 100%) !important;
        color: #0f172a !important;
    }

    label, p, span, div, h1, h2, h3, h4,
    [data-testid="stWidgetLabel"] p,
    [data-testid="stMarkdownContainer"] p {
        color: #0f172a !important;
    }

    .banner-box {
        background: linear-gradient(125deg, #4c1d95 0%, #7c3aed 38%, #db2777 75%, #f59e0b 100%);
        padding: 26px 32px;
        border-radius: 18px;
        margin-bottom: 22px;
        border: 2px solid rgba(255, 255, 255, 0.35);
        box-shadow: 0 12px 28px rgba(109, 40, 217, 0.28);
        position: relative;
        overflow: hidden;
    }
    .banner-badge {
        display: inline-block;
        background: rgba(255, 255, 255, 0.2);
        backdrop-filter: blur(6px);
        color: #ffffff !important;
        padding: 4px 12px;
        border-radius: 999px;
        font-size: 0.78rem !important;
        font-weight: 700 !important;
        letter-spacing: 0.8px;
        text-transform: uppercase;
        margin-bottom: 8px;
        border: 1px solid rgba(255, 255, 255, 0.35);
    }
    .banner-box h2 {
        color: #ffffff !important;
        margin: 0 0 6px 0 !important;
        font-size: 1.85rem !important;
        font-weight: 800 !important;
        letter-spacing: 0.3px;
        text-shadow: 0 2px 10px rgba(0, 0, 0, 0.18);
    }
    .banner-box p {
        color: #fef3c7 !important;
        margin: 0 !important;
        font-size: 0.98rem !important;
        font-weight: 600 !important;
    }

    .section-card {
        background: linear-gradient(90deg, #ffffff 0%, #faf5ff 100%);
        border-left: 6px solid #7c3aed;
        border-top: 1px solid #e9d5ff;
        border-right: 1px solid #e9d5ff;
        border-bottom: 1px solid #e9d5ff;
        padding: 14px 20px;
        border-radius: 14px;
        margin: 10px 0 16px 0;
        box-shadow: 0 4px 14px rgba(124, 58, 237, 0.08);
    }
    .section-card h3 {
        margin: 0 !important;
        color: #5b21b6 !important;
        font-size: 1.18rem !important;
        font-weight: 800 !important;
    }

    .section-card-teal {
        background: linear-gradient(90deg, #ffffff 0%, #ecfdf5 100%);
        border-left: 6px solid #059669;
        border-top: 1px solid #a7f3d0;
        border-right: 1px solid #a7f3d0;
        border-bottom: 1px solid #a7f3d0;
        padding: 14px 20px;
        border-radius: 14px;
        margin: 12px 0 16px 0;
        box-shadow: 0 4px 14px rgba(5, 150, 105, 0.08);
    }
    .section-card-teal h3 {
        margin: 0 !important;
        color: #065f46 !important;
        font-size: 1.18rem !important;
        font-weight: 800 !important;
    }

    .section-card-amber {
        background: linear-gradient(90deg, #ffffff 0%, #fffbeb 100%);
        border-left: 6px solid #d97706;
        border-top: 1px solid #fde68a;
        border-right: 1px solid #fde68a;
        border-bottom: 1px solid #fde68a;
        padding: 14px 20px;
        border-radius: 14px;
        margin: 12px 0 16px 0;
        box-shadow: 0 4px 14px rgba(217, 119, 6, 0.08);
    }
    .section-card-amber h3 {
        margin: 0 !important;
        color: #92400e !important;
        font-size: 1.18rem !important;
        font-weight: 800 !important;
    }

    .ptype-pill-inhouse {
        display: inline-block;
        background: #dbeafe;
        color: #1e3a8a !important;
        border: 1px solid #93c5fd;
        padding: 3px 12px;
        border-radius: 999px;
        font-size: 0.82rem !important;
        font-weight: 800 !important;
        margin-bottom: 8px;
    }
    .ptype-pill-offcampus {
        display: inline-block;
        background: #ccfbf1;
        color: #115e59 !important;
        border: 1px solid #5eead4;
        padding: 3px 12px;
        border-radius: 999px;
        font-size: 0.82rem !important;
        font-weight: 800 !important;
        margin-bottom: 8px;
    }

    .otp-banner {
        background: linear-gradient(120deg, #eff6ff 0%, #f5f3ff 100%);
        border: 2px solid #8b5cf6;
        border-radius: 14px;
        padding: 14px 18px;
        margin: 10px 0 14px 0;
        font-weight: 700;
        color: #3b0764 !important;
    }

    .score-pill {
        display: inline-block;
        background: linear-gradient(135deg, #10b981 0%, #059669 100%);
        border: 2px solid #6ee7b7;
        color: #ffffff !important;
        padding: 8px 18px;
        border-radius: 999px;
        font-weight: 800;
        font-size: 0.98rem;
        margin: 6px 0 12px 0;
        box-shadow: 0 4px 12px rgba(16, 185, 129, 0.25);
    }
    .score-pill span {
        color: #ffffff !important;
    }
    .score-pill-ab {
        display: inline-block;
        background: linear-gradient(135deg, #f59e0b 0%, #ea580c 100%);
        border: 2px solid #fde68a;
        color: #ffffff !important;
        padding: 8px 18px;
        border-radius: 999px;
        font-weight: 800;
        font-size: 0.98rem;
        margin: 6px 0 12px 0;
        box-shadow: 0 4px 12px rgba(234, 88, 12, 0.25);
    }
    .score-pill-ab span {
        color: #ffffff !important;
    }

    .progress-banner {
        background: linear-gradient(120deg, #eff6ff 0%, #e0e7ff 50%, #fae8ff 100%);
        border: 2px solid #818cf8;
        border-radius: 14px;
        padding: 16px 20px;
        margin: 16px 0;
        font-weight: 800;
        color: #1e1b4b !important;
        box-shadow: 0 4px 14px rgba(99, 102, 241, 0.12);
    }
    .progress-track {
        width: 100%;
        height: 12px;
        background: #cbd5e1;
        border-radius: 999px;
        overflow: hidden;
        margin-top: 10px;
    }
    .progress-fill {
        height: 100%;
        background: linear-gradient(90deg, #6366f1 0%, #ec4899 55%, #10b981 100%);
        border-radius: 999px;
        transition: width 0.4s ease;
    }

    .kpi-card {
        padding: 18px 20px;
        border-radius: 16px;
        color: #ffffff !important;
        box-shadow: 0 8px 20px rgba(15, 23, 42, 0.12);
        margin-bottom: 12px;
    }
    .kpi-card .kpi-label {
        font-size: 0.85rem !important;
        font-weight: 700 !important;
        text-transform: uppercase;
        letter-spacing: 0.6px;
        color: rgba(255, 255, 255, 0.9) !important;
        margin-bottom: 4px;
    }
    .kpi-card .kpi-value {
        font-size: 1.9rem !important;
        font-weight: 800 !important;
        color: #ffffff !important;
        line-height: 1.1;
    }
    .kpi-indigo { background: linear-gradient(135deg, #4f46e5 0%, #7c3aed 100%); }
    .kpi-emerald { background: linear-gradient(135deg, #059669 0%, #10b981 100%); }
    .kpi-amber { background: linear-gradient(135deg, #d97706 0%, #f59e0b 100%); }
    .kpi-cyan { background: linear-gradient(135deg, #0284c7 0%, #06b6d4 100%); }

    [data-baseweb="tab-list"] {
        background: rgba(255, 255, 255, 0.9) !important;
        backdrop-filter: blur(8px);
        padding: 8px 12px;
        border-radius: 14px;
        border: 1.5px solid #ddd6fe;
        box-shadow: 0 4px 14px rgba(109, 40, 217, 0.08);
        gap: 10px;
    }
    button[data-baseweb="tab"] {
        border-radius: 10px !important;
        padding: 10px 20px !important;
        transition: all 0.2s ease !important;
    }
    button[data-baseweb="tab"] p {
        color: #475569 !important;
        font-weight: 700 !important;
        font-size: 0.98rem !important;
    }
    button[data-baseweb="tab"][aria-selected="true"] {
        background: linear-gradient(120deg, #6d28d9 0%, #2563eb 100%) !important;
        box-shadow: 0 4px 12px rgba(109, 40, 217, 0.28) !important;
    }
    button[data-baseweb="tab"][aria-selected="true"] p {
        color: #ffffff !important;
        font-weight: 800 !important;
    }

    input, textarea, select, [data-baseweb="input"] input, [data-baseweb="select"] div {
        background-color: #ffffff !important;
        color: #0f172a !important;
        border-color: #c4b5fd !important;
        border-radius: 10px !important;
    }
    [data-baseweb="input"]:focus-within {
        border-color: #7c3aed !important;
        box-shadow: 0 0 0 3px rgba(124, 58, 237, 0.22) !important;
    }

    [data-testid="stExpander"] {
        background-color: #ffffff !important;
        border: 2px solid #c4b5fd !important;
        border-radius: 14px !important;
        box-shadow: 0 4px 14px rgba(109, 40, 217, 0.07) !important;
        margin-bottom: 12px !important;
        overflow: hidden;
    }
    [data-testid="stExpander"] summary {
        background: linear-gradient(90deg, #f5f3ff 0%, #eff6ff 55%, #fdf2f8 100%) !important;
        padding: 12px 16px !important;
        font-weight: 700 !important;
    }
    [data-testid="stExpander"] summary:hover {
        background: linear-gradient(90deg, #ede9fe 0%, #dbeafe 55%, #fce7f3 100%) !important;
    }

    [data-testid="stFileUploaderDropzone"] {
        background: linear-gradient(135deg, #faf5ff 0%, #eff6ff 100%) !important;
        border: 2.5px dashed #7c3aed !important;
        border-radius: 14px !important;
    }

    [data-testid="stFileUploaderDropzone"] button,
    button[kind="secondary"],
    [data-testid="stDownloadButton"] button {
        background: linear-gradient(120deg, #0284c7 0%, #2563eb 100%) !important;
        color: #ffffff !important;
        border: none !important;
        border-radius: 10px !important;
        font-weight: 700 !important;
        box-shadow: 0 4px 10px rgba(37, 99, 235, 0.22) !important;
        transition: transform 0.15s ease, box-shadow 0.15s ease !important;
    }
    [data-testid="stDownloadButton"] button p,
    [data-testid="stDownloadButton"] button span,
    button[kind="secondary"] p,
    button[kind="secondary"] span,
    [data-testid="stFileUploaderDropzone"] button span {
        color: #ffffff !important;
    }
    button[kind="secondary"]:hover,
    [data-testid="stDownloadButton"] button:hover {
        background: linear-gradient(120deg, #0369a1 0%, #1d4ed8 100%) !important;
        transform: translateY(-1px);
        box-shadow: 0 6px 14px rgba(37, 99, 235, 0.3) !important;
    }

    button[kind="primary"] {
        background: linear-gradient(120deg, #e11d48 0%, #db2777 50%, #9333ea 100%) !important;
        color: #ffffff !important;
        border: none !important;
        border-radius: 10px !important;
        font-weight: 800 !important;
        box-shadow: 0 6px 16px rgba(219, 39, 119, 0.32) !important;
        transition: transform 0.15s ease, box-shadow 0.15s ease !important;
    }
    button[kind="primary"] p, button[kind="primary"] span, button[kind="primary"] div {
        color: #ffffff !important;
    }
    button[kind="primary"]:hover {
        background: linear-gradient(120deg, #be123c 0%, #be185d 50%, #7e22ce 100%) !important;
        transform: translateY(-1px);
        box-shadow: 0 8px 20px rgba(219, 39, 119, 0.4) !important;
    }
    button[kind="primary"]:disabled {
        background: #cbd5e1 !important;
        box-shadow: none !important;
    }

    [data-testid="stDataFrame"] {
        border: 2px solid #c4b5fd;
        border-radius: 12px;
        overflow: hidden;
        background: #ffffff;
    }
    div.stButton > button {
        min-height: 44px;
    }
    </style>
    """,
    unsafe_allow_html=True,
)

# ---------------------------------------------------------
# 2. EMAIL OTP, GUIDE REMARKS EMAIL & GOOGLE SHEETS HELPERS
# ---------------------------------------------------------
SCOPES = [
    "https://www.googleapis.com/auth/spreadsheets",
    "https://www.googleapis.com/auth/drive",
]

TYPE_INHOUSE = "In-House"
TYPE_OFFCAMPUS = "Off-Campus Internship"

SHEET_MARKS_INHOUSE = "Marks_InHouse"
SHEET_MARKS_OFFCAMPUS = "Marks_OffCampus"


def get_marks_sheet_name(project_type: str) -> str:
    """Return dedicated Google Sheet tab name based on Project Type."""
    return (
        SHEET_MARKS_OFFCAMPUS
        if normalize_project_type(project_type) == TYPE_OFFCAMPUS
        else SHEET_MARKS_INHOUSE
    )


def send_otp_email(recipient_email: str, panel_no: str, otp_code: str):
    """Sends a 6-digit verification OTP to the panel in-charge email."""
    smtp_server = st.secrets.get("SMTP_SERVER", "smtp.gmail.com")
    smtp_port = int(st.secrets.get("SMTP_PORT", 587))
    sender_email = st.secrets.get("SMTP_EMAIL", "")
    sender_password = st.secrets.get("SMTP_PASSWORD", "")

    if not sender_email or not sender_password:
        raise RuntimeError(
            "SMTP email secrets (SMTP_EMAIL and SMTP_PASSWORD) are not configured in Streamlit secrets."
        )

    msg = EmailMessage()
    msg["Subject"] = f"VIT SCORE OTP: {otp_code} (Panel {panel_no} Verification)"
    msg["From"] = f"VIT SCORE Portal <{sender_email}>"
    msg["To"] = recipient_email
    msg.set_content(
        f"Dear Panel In-charge,\n\n"
        f"Your One-Time Password (OTP) to access Panel {panel_no} on the VIT SCORE Project Review Evaluation Portal is:\n\n"
        f"    {otp_code}\n\n"
        f"This OTP is valid for 5 minutes. Do not share this code with anyone.\n\n"
        f"Regards,\nVIT SCORE Evaluation System"
    )

    with smtplib.SMTP(smtp_server, smtp_port, timeout=15) as server:
        server.starttls()
        server.login(sender_email, sender_password)
        server.send_message(msg)


def send_guide_remarks_email(guide_email: str, guide_name: str, guide_erp: str, student_rows: list[dict]):
    """Sends a consolidated email of panel review remarks to a project guide matched by ERP ID."""
    smtp_server = st.secrets.get("SMTP_SERVER", "smtp.gmail.com")
    smtp_port = int(st.secrets.get("SMTP_PORT", 587))
    sender_email = st.secrets.get("SMTP_EMAIL", "")
    sender_password = st.secrets.get("SMTP_PASSWORD", "")

    if not sender_email or not sender_password:
        raise RuntimeError(
            "SMTP email secrets (SMTP_EMAIL and SMTP_PASSWORD) are not configured in Streamlit secrets."
        )

    greeting_name = guide_name.strip() if guide_name and guide_name.strip() else f"Faculty (ERP: {guide_erp})"
    lines = [
        f"Dear {greeting_name},\n",
        f"Please find below the project review panel remarks for your guided student(s) (Guide ERP ID: {guide_erp}):\n",
    ]
    for r in student_rows:
        remark_text = str(r.get("Remarks", "")).strip() or "No specific remarks entered."
        lines.append(
            f"• {r['Reg_No']} — {r['Student_Name']} (Panel {r['Panel_No']} • {r['Project_Type']})\n"
            f"  Project Title: {r.get('Project_Title', 'N/A')}\n"
            f"  Attendance Status: {r.get('Status', 'PENDING')}\n"
            f"  Panel Remarks: {remark_text}\n"
        )
    lines.append("Regards,\nVIT SCORE Project Evaluation System")

    msg = EmailMessage()
    msg["Subject"] = f"VIT SCORE — Project Review Panel Remarks (Guide ERP: {guide_erp})"
    msg["From"] = f"VIT SCORE Portal <{sender_email}>"
    msg["To"] = guide_email
    msg.set_content("\n".join(lines))

    with smtplib.SMTP(smtp_server, smtp_port, timeout=15) as server:
        server.starttls()
        server.login(sender_email, sender_password)
        server.send_message(msg)


def hash_otp(otp: str, panel_no: str, username: str) -> str:
    salted = f"{panel_no}:{username}:{otp}".encode("utf-8")
    return hashlib.sha256(salted).hexdigest()


@st.cache_resource
def get_spreadsheet():
    creds_dict = dict(st.secrets["gcp_service_account"])
    creds = Credentials.from_service_account_info(creds_dict, scopes=SCOPES)
    client = gspread.authorize(creds)
    sheet_id = st.secrets["GOOGLE_SHEET_ID"]
    return client.open_by_key(sheet_id)


def run_with_retry(fn, retries=4, base_delay=2.0):
    """Retries Google Sheets API calls automatically on transient 429 rate limits."""
    for attempt in range(retries):
        try:
            return fn()
        except APIError as e:
            if "429" in str(e) and attempt < retries - 1:
                time.sleep(base_delay * (attempt + 1))
            else:
                raise


def get_or_create_worksheet(spreadsheet, title, headers):
    def _op():
        try:
            return spreadsheet.worksheet(title)
        except WorksheetNotFound:
            ws = spreadsheet.add_worksheet(title=title, rows=2000, cols=max(20, len(headers) + 5))
            ws.append_row(headers, value_input_option="USER_ENTERED")
            return ws

    return run_with_retry(_op)


def _fetch_sheet_raw(title, default_cols):
    ss = get_spreadsheet()

    def _op():
        try:
            ws = ss.worksheet(title)
        except WorksheetNotFound:
            return pd.DataFrame(columns=default_cols)
        values = ws.get_all_values()
        if not values or len(values) < 2:
            return pd.DataFrame(columns=default_cols)
        headers = [str(h).strip() for h in values[0]]
        df = pd.DataFrame(values[1:], columns=headers)
        for col in default_cols:
            if col not in df.columns:
                df[col] = ""
        return df

    return run_with_retry(_op)


@st.cache_data(ttl=300, show_spinner=False)
def read_static_sheet(title, default_cols):
    return _fetch_sheet_raw(title, list(default_cols))


@st.cache_data(ttl=30, show_spinner=False)
def read_live_sheet(title, default_cols):
    return _fetch_sheet_raw(title, list(default_cols))


def overwrite_sheet_df(spreadsheet, title, df):
    headers = list(df.columns)
    ws = get_or_create_worksheet(spreadsheet, title, headers)

    def _op():
        ws.clear()
        rows = [headers] + df.fillna("").astype(str).values.tolist()
        ws.update(values=rows, range_name="A1", value_input_option="USER_ENTERED")

    run_with_retry(_op)
    st.cache_data.clear()


def upsert_record(spreadsheet, title, headers, key_column, key_value, record):
    ws = get_or_create_worksheet(spreadsheet, title, headers)

    def _op():
        values = ws.get_all_values()
        if not values:
            ws.append_row(headers, value_input_option="USER_ENTERED")
            values = [headers]
        current_headers = [str(x).strip() for x in values[0]]
        if key_column not in current_headers:
            raise ValueError(f"Missing key column {key_column} in {title}.")
        key_idx = current_headers.index(key_column)
        matches = [
            row_num
            for row_num, row in enumerate(values[1:], start=2)
            if len(row) > key_idx
            and str(row[key_idx]).strip().lstrip("'") == str(key_value).strip().lstrip("'")
        ]
        row_values = [str(record.get(h, "")) for h in current_headers]
        if matches:
            ws.update(values=[row_values], range_name=f"A{matches[0]}", value_input_option="USER_ENTERED")
            for row_num in reversed(matches[1:]):
                ws.delete_rows(row_num)
        else:
            ws.append_row(row_values, value_input_option="USER_ENTERED")

    run_with_retry(_op)
    st.cache_data.clear()


def append_audit(spreadsheet, action, actor, panel="", reg_no="", details=""):
    headers = ["Timestamp", "Action", "Actor", "Panel_No", "Reg_No", "Details"]
    ws = get_or_create_worksheet(spreadsheet, "Audit_Log", headers)
    run_with_retry(
        lambda: ws.append_row(
            [datetime.now().strftime("%Y-%m-%d %H:%M:%S"), action, actor, panel, reg_no, details],
            value_input_option="USER_ENTERED",
        )
    )


def make_backup_workbook(spreadsheet):
    names = [
        "Panels",
        "Students",
        "Criteria",
        "Guides",
        SHEET_MARKS_INHOUSE,
        SHEET_MARKS_OFFCAMPUS,
        "Submitted_Marks",
        "Audit_Log",
    ]
    out = io.BytesIO()
    with pd.ExcelWriter(out, engine="openpyxl") as writer:
        for name in names:
            try:
                vals = spreadsheet.worksheet(name).get_all_values()
                if vals:
                    pd.DataFrame(vals[1:], columns=vals[0]).to_excel(
                        writer, index=False, sheet_name=name[:31]
                    )
                else:
                    pd.DataFrame().to_excel(writer, index=False, sheet_name=name[:31])
            except WorksheetNotFound:
                pd.DataFrame().to_excel(writer, index=False, sheet_name=name[:31])
    out.seek(0)
    return out.getvalue()


# ---------------------------------------------------------
# 3. NORMALIZATION, ERP ID EXTRACTION, PDF & CRITERIA PARSERS
# ---------------------------------------------------------
def extract_username(email_or_text):
    text = str(email_or_text).replace("'", "").replace('"', "").strip().lower()
    if "@" in text:
        return re.sub(r"[^a-z0-9._-]", "", text.split("@")[0])
    return re.sub(r"[^a-z0-9._-]", "", text)


def norm_panel(val):
    s = str(val).replace("'", "").replace('"', "").strip().upper()
    s = re.sub(r"\.0+$", "", s)
    s = re.sub(r"[^A-Z0-9]", "", s)
    s = re.sub(r"^PANEL", "", s)
    s = re.sub(r"^P(?=\d)", "", s)
    return s.lstrip("0") or "0"


def norm_erp(val) -> str:
    """Normalize Guide ERP ID consistently (strips quotes, spaces, decimal .0, leading zeros)."""
    if val is None or (isinstance(val, float) and pd.isna(val)):
        return ""
    s = str(val).replace("'", "").replace('"', "").strip().upper()
    s = re.sub(r"\.0+$", "", s)
    s = re.sub(r"[^A-Z0-9]", "", s)
    if s.isdigit():
        return s.lstrip("0") or "0"
    return s


def extract_erp_from_guide_text(guide_text: str) -> str:
    """Extract ERP ID embedded inside the Guide Name cell from the PDF."""
    text = str(guide_text or "").strip()
    if not text:
        return ""
    labeled = re.search(r"\bERP(?:\s*ID|\s*NO\.?)?\s*[:#-]?\s*([A-Z0-9]{4,12})\b", text, re.IGNORECASE)
    if labeled:
        return norm_erp(labeled.group(1))
    digits = re.search(r"\b(\d{4,10})\b", text)
    if digits:
        return norm_erp(digits.group(1))
    return ""


def normalize_project_type(val) -> str:
    """Canonicalize Project Type or Sheet Name into 'In-House' or 'Off-Campus Internship'."""
    if val is None or (isinstance(val, float) and pd.isna(val)):
        return TYPE_INHOUSE
    s = str(val).strip()
    if not s or s.lower() == "nan":
        return TYPE_INHOUSE
    norm = re.sub(r"[^a-z]", "", s.lower())
    if any(k in norm for k in ("offcampus", "internship", "offsite")):
        return TYPE_OFFCAMPUS
    if any(k in norm for k in ("inhouse", "internal")):
        return TYPE_INHOUSE
    return s


def detect_project_type_in_text(text: str):
    """Detect whether text explicitly mentions Off-Campus Internship or In-House."""
    norm = re.sub(r"[^a-z]", "", str(text).lower())
    if "offcampus" in norm or "offcampusinternship" in norm or "internship" in norm:
        return TYPE_OFFCAMPUS
    if "inhouse" in norm:
        return TYPE_INHOUSE
    return None


def parse_schedule_pdf(pdf_bytes):
    panels_dict = {}
    students_rows = []
    current_panel = "1"
    current_incharge_name = ""
    current_incharge_user = ""
    current_venue = ""
    current_slot = ""
    current_panel_type = TYPE_INHOUSE

    reg_pattern = re.compile(r"\b(2[0-9][A-Z]{2,4}[0-9]{4})\b", re.IGNORECASE)
    email_pattern = re.compile(r"([a-zA-Z0-9._-]+@[a-zA-Z0-9.-]+\.[a-zA-Z]{2,})", re.IGNORECASE)
    panel_pattern = re.compile(
        r"\b(?:PANEL\s*(?:NO\.?|NUMBER|:|-)?|P-)\s*0*(\d+[A-Z0-9_-]*)\b",
        re.IGNORECASE,
    )

    with pdfplumber.open(io.BytesIO(pdf_bytes)) as pdf:
        for page in pdf.pages:
            page_text = page.extract_text() or ""
            for line in page_text.splitlines():
                if "in-charge" not in line.lower() and "incharge" not in line.lower():
                    pm = panel_pattern.search(line)
                    if pm:
                        current_panel = norm_panel(pm.group(1))
                detected_line_type = detect_project_type_in_text(line)
                if detected_line_type:
                    current_panel_type = detected_line_type
                em = email_pattern.search(line)
                if em and not reg_pattern.search(line):
                    current_incharge_user = extract_username(em.group(1))
                    inc_name = (
                        re.sub(r"\(.*?\)", "", line)
                        .replace("Panel In-charge:", "")
                        .strip(" :-|")
                    )
                    if current_panel not in panels_dict:
                        panels_dict[current_panel] = {
                            "Panel_No": current_panel,
                            "Incharge_Name": inc_name,
                            "Incharge_Username": current_incharge_user,
                            "Venue": current_venue,
                            "Slot": current_slot,
                        }
                    else:
                        if not panels_dict[current_panel]["Incharge_Username"]:
                            panels_dict[current_panel]["Incharge_Username"] = current_incharge_user
                        if inc_name and not panels_dict[current_panel]["Incharge_Name"]:
                            panels_dict[current_panel]["Incharge_Name"] = inc_name

            tables = page.extract_tables() or []
            for table in tables:
                for row in table:
                    cells = [re.sub(r"\s+", " ", str(c or "")).strip() for c in row]
                    joined = " | ".join(cells)

                    if not reg_pattern.search(joined):
                        if "in-charge" not in joined.lower() and "incharge" not in joined.lower():
                            pm = panel_pattern.search(joined)
                            if pm:
                                current_panel = norm_panel(pm.group(1))
                        banner_type = detect_project_type_in_text(joined)
                        if banner_type:
                            current_panel_type = banner_type

                        em = email_pattern.search(joined)
                        if em:
                            current_incharge_user = extract_username(em.group(1))

                    if current_panel not in panels_dict:
                        panels_dict[current_panel] = {
                            "Panel_No": current_panel,
                            "Incharge_Name": current_incharge_name,
                            "Incharge_Username": current_incharge_user,
                            "Venue": current_venue,
                            "Slot": current_slot,
                        }
                    elif current_incharge_user and not panels_dict[current_panel]["Incharge_Username"]:
                        panels_dict[current_panel]["Incharge_Username"] = current_incharge_user

                    rm = reg_pattern.search(joined)
                    if rm:
                        reg_no = rm.group(1).upper()
                        row_panel = current_panel

                        row_proj_type = current_panel_type
                        for c in cells:
                            c_type = detect_project_type_in_text(c)
                            if c_type and len(c) <= 35:
                                row_proj_type = c_type
                                break

                        non_reg_cells = [
                            c
                            for c in cells
                            if c
                            and reg_no not in c.upper()
                            and not c.isdigit()
                            and "@" not in c
                            and not (detect_project_type_in_text(c) and len(c) <= 35)
                        ]
                        student_name = non_reg_cells[0] if len(non_reg_cells) >= 1 else ""
                        project_title = non_reg_cells[1] if len(non_reg_cells) >= 2 else ""
                        guide_raw = non_reg_cells[-1] if len(non_reg_cells) >= 3 else ""
                        guide_erp = extract_erp_from_guide_text(guide_raw)

                        students_rows.append(
                            {
                                "Panel_No": row_panel,
                                "Reg_No": reg_no,
                                "Student_Name": student_name,
                                "Project_Type": normalize_project_type(row_proj_type),
                                "Project_Title": project_title,
                                "Guide_ERP": guide_erp,
                                "Guide_Name": guide_raw,
                            }
                        )

    panels_df = pd.DataFrame(list(panels_dict.values()))
    if panels_df.empty:
        panels_df = pd.DataFrame(
            columns=["Panel_No", "Incharge_Name", "Incharge_Username", "Venue", "Slot"]
        )
    else:
        panels_df["Panel_No"] = panels_df["Panel_No"].apply(norm_panel)

    students_df = pd.DataFrame(students_rows).drop_duplicates(subset=["Reg_No"])
    if students_df.empty:
        students_df = pd.DataFrame(
            columns=[
                "Panel_No",
                "Reg_No",
                "Student_Name",
                "Project_Type",
                "Project_Title",
                "Guide_ERP",
                "Guide_Name",
            ]
        )
    else:
        students_df["Panel_No"] = students_df["Panel_No"].apply(norm_panel)

    return panels_df, students_df


def _parse_single_criteria_df(raw: pd.DataFrame, project_type: str, id_prefix: str) -> list[dict]:
    """Parse one criteria sheet DataFrame into normalized criterion records."""
    raw = raw.dropna(how="all").reset_index(drop=True)
    if raw.empty:
        return []
    raw.columns = [str(c).strip() for c in raw.columns]
    crit_col = raw.columns[0]
    max_col = raw.columns[1] if len(raw.columns) > 1 else None

    rows = []
    seq = 1
    for _, r in raw.iterrows():
        cname = str(r[crit_col]).strip()
        if not cname or cname.lower() in {"nan", "total", "grand total"}:
            continue
        try:
            mval = float(r[max_col]) if max_col is not None and pd.notna(r[max_col]) else 10.0
        except Exception:
            mval = 10.0
        rows.append(
            {
                "Project_Type": project_type,
                "Criterion_ID": f"{id_prefix}{seq}",
                "Criterion_Name": cname,
                "Max_Marks": mval,
            }
        )
        seq += 1
    return rows


def parse_criteria_file(uploaded_file) -> pd.DataFrame:
    """
    Parse an Excel workbook with two sheets ('In-House' and 'Off-Campus Internship').
    Matches sheet names flexibly (e.g., 'In House', 'In-House', 'Off-Campus Internship', 'Off Campus').
    """
    name = uploaded_file.name.lower()
    if name.endswith(".csv"):
        raise ValueError(
            "Please upload an Excel (.xlsx / .xls) Criteria file containing two sheets: "
            "'In-House' and 'Off-Campus Internship'."
        )

    xls = pd.ExcelFile(uploaded_file)
    sheet_by_type: dict[str, str] = {}

    for sheet_name in xls.sheet_names:
        norm = re.sub(r"[^a-z]", "", sheet_name.lower())
        if any(k in norm for k in ("offcampus", "internship", "offsite")):
            sheet_by_type[TYPE_OFFCAMPUS] = sheet_name
        elif any(k in norm for k in ("inhouse", "internal")):
            sheet_by_type[TYPE_INHOUSE] = sheet_name

    missing_sheets = [t for t in (TYPE_INHOUSE, TYPE_OFFCAMPUS) if t not in sheet_by_type]
    if missing_sheets:
        raise ValueError(
            f"Criteria Excel must contain sheets for both '{TYPE_INHOUSE}' and '{TYPE_OFFCAMPUS}'. "
            f"Missing: {', '.join(missing_sheets)}. Found sheets: {', '.join(xls.sheet_names)}."
        )

    all_rows = []
    inhouse_df = pd.read_excel(xls, sheet_name=sheet_by_type[TYPE_INHOUSE])
    offcampus_df = pd.read_excel(xls, sheet_name=sheet_by_type[TYPE_OFFCAMPUS])

    all_rows.extend(_parse_single_criteria_df(inhouse_df, TYPE_INHOUSE, "IH_C"))
    all_rows.extend(_parse_single_criteria_df(offcampus_df, TYPE_OFFCAMPUS, "OC_C"))

    return pd.DataFrame(all_rows, columns=["Project_Type", "Criterion_ID", "Criterion_Name", "Max_Marks"])


def build_criterion_col_label(row) -> str:
    """Format criterion column header consistently."""
    return f"{row['Criterion_Name']} (Max {row['Max_Marks']})"


def get_criteria_for_type(criteria_df: pd.DataFrame, project_type: str) -> pd.DataFrame:
    """Filter criteria rows for a specific Project Type ('In-House' or 'Off-Campus Internship')."""
    if criteria_df.empty:
        return criteria_df
    target = normalize_project_type(project_type)
    if "Project_Type" not in criteria_df.columns or (criteria_df["Project_Type"].astype(str).str.strip() == "").all():
        return criteria_df.copy()
    matched = criteria_df[criteria_df["Project_Type"].apply(normalize_project_type) == target].copy()
    return matched if not matched.empty else criteria_df.copy()


def build_marks_headers_for_type(criteria_df: pd.DataFrame, project_type: str) -> list[str]:
    """Build exact column headers for either Marks_InHouse or Marks_OffCampus."""
    type_crit_cols = [
        build_criterion_col_label(r)
        for _, r in get_criteria_for_type(criteria_df, project_type).iterrows()
    ]
    return [
        "Panel_No",
        "Reg_No",
        "Student_Name",
        "Project_Type",
        "Status",
        *type_crit_cols,
        "Total_Marks",
        "Remarks",
        "Updated_By",
        "Updated_At",
    ]


def clear_panel_auth_state():
    for k in [
        "active_panel",
        "active_user",
        "panel_login_at",
        "otp_pending_panel",
        "otp_pending_user",
        "otp_pending_email",
        "otp_hash",
        "otp_expires_at",
        "otp_sent_at",
        "otp_attempts",
    ]:
        st.session_state.pop(k, None)


# ---------------------------------------------------------
# 4. HEADER BANNER & TABS
# ---------------------------------------------------------
st.markdown(
    """
    <div class="banner-box">
        <div class="banner-badge">✨ VELLORE INSTITUTE OF TECHNOLOGY • OTP-SECURED EVALUATION SUITE</div>
        <h2>🎓 VIT SCORE — PROJECT REVIEW EVALUATION PORTAL</h2>
        <p>School of Computer Science and Engineering &amp; Information Systems • Category-Aware Panel Mark Submission</p>
    </div>
    """,
    unsafe_allow_html=True,
)

tab_panel, tab_admin = st.tabs(
    ["🧑‍🏫 Panel In-charge Mark Entry", "🔐 Admin Setup & Master Export"]
)

# ---------------------------------------------------------
# 5. TAB 1: PANEL IN-CHARGE MARK ENTRY (WITH OTP VERIFICATION)
# ---------------------------------------------------------
with tab_panel:
    if st.session_state.get("active_panel") and time.time() - st.session_state.get("panel_login_at", time.time()) > 1800:
        clear_panel_auth_state()
        st.warning("Panel session expired after 30 minutes. Please verify via OTP again.")

    active_panel = st.session_state.get("active_panel", "")
    active_user = st.session_state.get("active_user", "")

    if not (active_panel and active_user):
        st.markdown(
            '<div class="section-card"><h3>🔑 Panel In-charge OTP Authentication</h3></div>',
            unsafe_allow_html=True,
        )
        col1, col2, col3 = st.columns([2, 2, 1])
        with col1:
            panel_input = st.text_input("Panel Number (e.g., P1 or 1)", key="panel_no_input").strip().upper()
        with col2:
            user_input = st.text_input(
                "VIT Email or Username (e.g., abc or abc@vit.ac.in)", key="faculty_user_input"
            ).strip().lower()
        with col3:
            st.write("")
            st.write("")
            send_otp_btn = st.button("📧 Send OTP", type="primary", use_container_width=True)

        if send_otp_btn:
            if not panel_input or not user_input:
                st.error("Enter both Panel Number and Email/Username.")
            else:
                try:
                    panels_df = read_static_sheet(
                        "Panels", ("Panel_No", "Incharge_Name", "Incharge_Username", "Venue", "Slot")
                    )
                    if panels_df.empty:
                        st.error("No panels found in Google Sheets. Please ask Admin to upload the Panel Schedule PDF.")
                    else:
                        clean_user = extract_username(user_input)
                        clean_panel = norm_panel(panel_input)
                        panels_df["Panel_Norm"] = panels_df["Panel_No"].apply(norm_panel)
                        panels_df["User_Clean"] = panels_df["Incharge_Username"].apply(extract_username)

                        matched = panels_df[
                            (panels_df["Panel_Norm"] == clean_panel)
                            & (panels_df["User_Clean"] == clean_user)
                        ]
                        if matched.empty:
                            st.error("Invalid Panel Number or Email/Username. Check your assigned Panel Number and Email.")
                        else:
                            raw_sheet_email = str(matched.iloc[0]["Incharge_Username"]).replace("'", "").strip().lower()
                            if "@" in raw_sheet_email:
                                recipient = raw_sheet_email
                            elif "@" in user_input:
                                recipient = user_input
                            else:
                                recipient = f"{clean_user}@vit.ac.in"

                            otp_code = f"{secrets.randbelow(1000000):06d}"
                            with st.spinner(f"Sending 6-digit OTP to {recipient}..."):
                                send_otp_email(recipient, clean_panel, otp_code)

                            st.session_state["otp_pending_panel"] = clean_panel
                            st.session_state["otp_pending_user"] = clean_user
                            st.session_state["otp_pending_email"] = recipient
                            st.session_state["otp_hash"] = hash_otp(otp_code, clean_panel, clean_user)
                            st.session_state["otp_expires_at"] = time.time() + 300
                            st.session_state["otp_sent_at"] = time.time()
                            st.session_state["otp_attempts"] = 0
                            st.success(f"✅ A 6-digit OTP has been sent to **{recipient}** (valid for 5 minutes).")
                except Exception as e:
                    st.error(f"Failed to send OTP: {e}")

        if st.session_state.get("otp_hash"):
            pending_email = st.session_state.get("otp_pending_email", "")
            pending_panel = st.session_state.get("otp_pending_panel", "")
            pending_user = st.session_state.get("otp_pending_user", "")

            st.markdown(
                f'<div class="otp-banner">📩 Enter the 6-digit OTP sent to <b>{pending_email}</b> for Panel <b>{pending_panel}</b></div>',
                unsafe_allow_html=True,
            )

            o_col1, o_col2, o_col3 = st.columns([2, 1, 1])
            with o_col1:
                entered_otp = st.text_input(
                    "6-Digit Verification OTP", max_chars=6, placeholder="e.g., 482910", key="otp_code_input"
                ).strip()
            with o_col2:
                st.write("")
                st.write("")
                verify_otp_btn = st.button("🔓 Verify & Load Panel", type="primary", use_container_width=True)
            with o_col3:
                st.write("")
                st.write("")
                resend_btn = st.button("🔄 Resend OTP", use_container_width=True)

            if resend_btn:
                elapsed = time.time() - st.session_state.get("otp_sent_at", 0)
                if elapsed < 30:
                    st.warning(f"Please wait {int(30 - elapsed)}s before requesting a new OTP.")
                else:
                    try:
                        new_otp = f"{secrets.randbelow(1000000):06d}"
                        with st.spinner(f"Resending OTP to {pending_email}..."):
                            send_otp_email(pending_email, pending_panel, new_otp)
                        st.session_state["otp_hash"] = hash_otp(new_otp, pending_panel, pending_user)
                        st.session_state["otp_expires_at"] = time.time() + 300
                        st.session_state["otp_sent_at"] = time.time()
                        st.session_state["otp_attempts"] = 0
                        st.success(f"✅ New OTP sent to **{pending_email}**.")
                    except Exception as e:
                        st.error(f"Could not resend OTP: {e}")

            if verify_otp_btn:
                if time.time() > st.session_state.get("otp_expires_at", 0):
                    st.error("OTP has expired. Please click 'Resend OTP' to get a new code.")
                elif st.session_state.get("otp_attempts", 0) >= 5:
                    st.error("Too many incorrect OTP attempts. Please request a new OTP.")
                elif not entered_otp or len(entered_otp) != 6 or not entered_otp.isdigit():
                    st.error("Please enter a valid 6-digit numeric OTP.")
                else:
                    expected_hash = st.session_state.get("otp_hash", "")
                    actual_hash = hash_otp(entered_otp, pending_panel, pending_user)
                    if secrets.compare_digest(expected_hash, actual_hash):
                        st.session_state["active_panel"] = pending_panel
                        st.session_state["active_user"] = pending_user
                        st.session_state["panel_login_at"] = time.time()
                        for k in ["otp_hash", "otp_expires_at", "otp_sent_at", "otp_attempts", "otp_pending_panel", "otp_pending_user", "otp_pending_email"]:
                            st.session_state.pop(k, None)
                        st.rerun()
                    else:
                        st.session_state["otp_attempts"] = st.session_state.get("otp_attempts", 0) + 1
                        remaining = max(0, 5 - st.session_state["otp_attempts"])
                        st.error(f"❌ Incorrect OTP. {remaining} attempt(s) remaining.")

    if active_panel and active_user:
        if st.button("🚪 Logout from Panel", key="panel_logout"):
            clear_panel_auth_state()
            st.rerun()
        try:
            ss = get_spreadsheet()
            panels_df = read_static_sheet(
                "Panels", ("Panel_No", "Incharge_Name", "Incharge_Username", "Venue", "Slot")
            )
            if panels_df.empty:
                st.error("No panels found in Google Sheets. Please ask Admin to upload the Panel Schedule PDF.")
                st.stop()

            students_df = read_static_sheet(
                "Students",
                ("Panel_No", "Reg_No", "Student_Name", "Project_Type", "Project_Title", "Guide_ERP", "Guide_Name"),
            )
            criteria_df = read_static_sheet(
                "Criteria", ("Project_Type", "Criterion_ID", "Criterion_Name", "Max_Marks")
            )
            submitted_df = read_live_sheet(
                "Submitted_Marks", ("Panel_No", "Submitted_By", "Submitted_At", "Status")
            )

            panels_df["Panel_Norm"] = panels_df["Panel_No"].apply(norm_panel)
            panels_df["User_Clean"] = panels_df["Incharge_Username"].apply(extract_username)

            matched_panel = panels_df[
                (panels_df["Panel_Norm"] == norm_panel(active_panel))
                & (panels_df["User_Clean"] == active_user)
            ]

            if matched_panel.empty:
                st.error("Panel assignment could not be verified.")
            else:
                official_panel_no = norm_panel(matched_panel.iloc[0]["Panel_No"])
                incharge_name = str(matched_panel.iloc[0]["Incharge_Name"]).strip()
                st.success(
                    f"✅ OTP Verified | Panel **{official_panel_no}** | In-charge: **{incharge_name or active_user}** (`{active_user}`)"
                )

                is_locked = (
                    not submitted_df.empty
                    and (submitted_df["Panel_No"].apply(norm_panel) == official_panel_no).any()
                )
                if is_locked:
                    st.warning(
                        "🔒 Marks for this panel have already been finalized and submitted. Contact Admin to unlock if edits are required."
                    )

                panel_students = students_df[
                    students_df["Panel_No"].apply(norm_panel) == official_panel_no
                ].copy()

                if panel_students.empty:
                    st.info("No students assigned to this panel yet.")
                elif criteria_df.empty:
                    st.warning("Evaluation criteria have not been uploaded by Admin yet.")
                else:
                    inhouse_headers = build_marks_headers_for_type(criteria_df, TYPE_INHOUSE)
                    offcampus_headers = build_marks_headers_for_type(criteria_df, TYPE_OFFCAMPUS)

                    marks_inhouse_df = read_live_sheet(SHEET_MARKS_INHOUSE, tuple(inhouse_headers))
                    marks_offcampus_df = read_live_sheet(SHEET_MARKS_OFFCAMPUS, tuple(offcampus_headers))
                    guides_df = read_live_sheet("Guides", ("Guide_ERP", "Guide_Name", "Guide_Email"))

                    erp_lookup: dict[str, tuple[str, str]] = {}
                    if not guides_df.empty:
                        for _, gr in guides_df.iterrows():
                            erp_k = norm_erp(gr.get("Guide_ERP", ""))
                            g_em = str(gr.get("Guide_Email", "")).replace("'", "").strip().lower()
                            g_nm = str(gr.get("Guide_Name", "")).strip()
                            if erp_k and "@" in g_em:
                                erp_lookup[erp_k] = (g_em, g_nm)

                    st.markdown(
                        '<div class="section-card-teal"><h3>📝 Student Evaluation Entry (Separate Storage per Project Type)</h3></div>',
                        unsafe_allow_html=True,
                    )
                    st.caption(
                        "In-House marks save to 'Marks_InHouse' and Off-Campus Internship marks save to 'Marks_OffCampus'. Panel Remarks are mandatory."
                    )

                    saved_count = 0

                    for idx, stu in panel_students.iterrows():
                        reg_no = str(stu["Reg_No"]).strip()
                        stu_name = str(stu["Student_Name"]).strip()
                        proj_title = str(stu["Project_Title"]).strip()
                        stu_proj_type = normalize_project_type(stu.get("Project_Type", TYPE_INHOUSE))
                        stu_guide_raw = str(stu.get("Guide_Name", "")).strip()
                        stu_erp = norm_erp(stu.get("Guide_ERP", "")) or extract_erp_from_guide_text(stu_guide_raw)
                        matched_guide_email, sheet_guide_name = erp_lookup.get(stu_erp, ("", ""))
                        display_guide_name = sheet_guide_name or stu_guide_raw

                        target_sheet_name = get_marks_sheet_name(stu_proj_type)
                        target_headers = (
                            offcampus_headers
                            if stu_proj_type == TYPE_OFFCAMPUS
                            else inhouse_headers
                        )
                        target_marks_df = (
                            marks_offcampus_df
                            if stu_proj_type == TYPE_OFFCAMPUS
                            else marks_inhouse_df
                        )

                        stu_criteria_df = get_criteria_for_type(criteria_df, stu_proj_type)
                        crit_records = stu_criteria_df.to_dict("records")
                        num_cols = min(4, max(1, len(crit_records)))
                        max_possible = sum(float(c["Max_Marks"]) for c in crit_records)

                        existing = target_marks_df[
                            (target_marks_df["Reg_No"].astype(str).str.strip() == reg_no)
                            & (target_marks_df["Panel_No"].apply(norm_panel) == official_panel_no)
                        ]
                        prev_row = existing.iloc[0].to_dict() if not existing.empty else {}
                        prev_status = str(prev_row.get("Status", "")).upper()
                        if prev_row and prev_status in {"AB", "PRESENT"}:
                            saved_count += 1

                        status_badge = (
                            f"🟢 SAVED ({prev_row.get('Total_Marks', '')})"
                            if prev_status == "PRESENT"
                            else ("🟠 ABSENT (AB)" if prev_status == "AB" else "🟣 PENDING")
                        )

                        with st.expander(
                            f"{status_badge}  |  [{stu_proj_type}]  |  {reg_no} — {stu_name}  •  {proj_title[:55]}",
                            expanded=not bool(prev_row),
                        ):
                            pill_cls = (
                                "ptype-pill-offcampus"
                                if stu_proj_type == TYPE_OFFCAMPUS
                                else "ptype-pill-inhouse"
                            )
                            st.markdown(
                                f'<div class="{pill_cls}">📂 Rubric Loaded: {stu_proj_type} ({len(crit_records)} Criteria • Max {max_possible:.1f} → Sheet: {target_sheet_name})</div>',
                                unsafe_allow_html=True,
                            )

                            if matched_guide_email:
                                send_guide_mail_chk = st.checkbox(
                                    f"📧 Send Panel Remarks to Guide: {display_guide_name or 'Guide'} ({matched_guide_email})",
                                    value=False,
                                    key=f"mail_guide_{reg_no}",
                                    disabled=is_locked,
                                )
                            else:
                                send_guide_mail_chk = False
                                st.caption(
                                    f"👤 Guide: {display_guide_name or 'N/A'} (ERP: {stu_erp or 'N/A'}) — ⚠️ No Guide Email found in 'Guides' sheet"
                                )

                            is_absent = st.checkbox(
                                "Mark Student Absent (AB)",
                                value=(prev_status == "AB"),
                                key=f"ab_{reg_no}",
                                disabled=is_locked,
                            )

                            entered_scores = {}
                            total_val = 0.0

                            for row_start in range(0, len(crit_records), num_cols):
                                row_items = crit_records[row_start : row_start + num_cols]
                                cols = st.columns(num_cols)
                                for col_idx, crow in enumerate(row_items):
                                    c_idx = row_start + col_idx
                                    cname = build_criterion_col_label(crow)
                                    max_m = float(crow["Max_Marks"])
                                    try:
                                        default_m = float(prev_row.get(cname, 0.0))
                                    except Exception:
                                        default_m = 0.0

                                    with cols[col_idx]:
                                        val = st.number_input(
                                            cname,
                                            min_value=0.0,
                                            max_value=max_m,
                                            value=min(default_m, max_m),
                                            step=0.5,
                                            key=f"m_{reg_no}_{stu_proj_type}_{c_idx}",
                                            disabled=is_locked or is_absent,
                                        )
                                    entered_scores[cname] = "AB" if is_absent else val
                                    if not is_absent:
                                        total_val += val

                            remarks = st.text_input(
                                "Panel Remarks (Mandatory *)",
                                value=str(prev_row.get("Remarks", "")),
                                placeholder="Enter panel evaluation remarks (required)...",
                                key=f"rem_{reg_no}",
                                disabled=is_locked,
                            )

                            if is_absent:
                                st.markdown(
                                    '<div class="score-pill-ab">⚠️ Status: <span>AB (Absent)</span></div>',
                                    unsafe_allow_html=True,
                                )
                            else:
                                st.markdown(
                                    f'<div class="score-pill">🎯 Total Score: <span>{total_val:.1f} / {max_possible:.1f}</span></div>',
                                    unsafe_allow_html=True,
                                )

                            if not is_locked:
                                if st.button(f"💾 Save Marks for {reg_no}", key=f"save_{reg_no}"):
                                    if not remarks.strip():
                                        st.error("Panel Remarks are mandatory. Please enter remarks before saving.")
                                    else:
                                        invalid = []
                                        if not is_absent:
                                            for crow in crit_records:
                                                cname_check = build_criterion_col_label(crow)
                                                score = entered_scores.get(cname_check)
                                                try:
                                                    score_num = float(score)
                                                    if score_num < 0 or score_num > float(crow["Max_Marks"]):
                                                        invalid.append(cname_check)
                                                except (TypeError, ValueError):
                                                    invalid.append(cname_check)
                                        if invalid:
                                            st.error("Invalid marks detected. Check: " + ", ".join(invalid))
                                        else:
                                            new_record = {
                                                "Panel_No": official_panel_no,
                                                "Reg_No": reg_no,
                                                "Student_Name": stu_name,
                                                "Project_Type": stu_proj_type,
                                                "Status": "AB" if is_absent else "PRESENT",
                                                **entered_scores,
                                                "Total_Marks": "AB" if is_absent else round(total_val, 2),
                                                "Remarks": remarks.strip(),
                                                "Updated_By": active_user,
                                                "Updated_At": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
                                            }
                                            upsert_record(
                                                ss,
                                                target_sheet_name,
                                                target_headers,
                                                "Reg_No",
                                                reg_no,
                                                new_record,
                                            )
                                            append_audit(
                                                ss,
                                                "MARKS_SAVED",
                                                active_user,
                                                official_panel_no,
                                                reg_no,
                                                f"Sheet={target_sheet_name}; Type={stu_proj_type}; Status={new_record['Status']}; Total={new_record['Total_Marks']}",
                                            )

                                            if send_guide_mail_chk and matched_guide_email:
                                                try:
                                                    single_student_payload = [
                                                        {
                                                            "Panel_No": official_panel_no,
                                                            "Reg_No": reg_no,
                                                            "Student_Name": stu_name,
                                                            "Project_Type": stu_proj_type,
                                                            "Project_Title": proj_title,
                                                            "Status": new_record["Status"],
                                                            "Remarks": remarks.strip(),
                                                        }
                                                    ]
                                                    send_guide_remarks_email(
                                                        matched_guide_email,
                                                        display_guide_name,
                                                        stu_erp,
                                                        single_student_payload,
                                                    )
                                                    append_audit(
                                                        ss,
                                                        "GUIDE_REMARK_EMAILED_BY_PANEL",
                                                        active_user,
                                                        official_panel_no,
                                                        reg_no,
                                                        f"ERP={stu_erp}; To={matched_guide_email}",
                                                    )
                                                    st.success(
                                                        f"Saved marks to {target_sheet_name} for {reg_no} and emailed remarks to {matched_guide_email}!"
                                                    )
                                                except Exception as mail_err:
                                                    st.warning(
                                                        f"Marks saved to {target_sheet_name} for {reg_no}, but failed to send email to {matched_guide_email}: {mail_err}"
                                                    )
                                            else:
                                                st.success(
                                                    f"Saved {stu_proj_type} marks for {reg_no} ({stu_name}) in {target_sheet_name}."
                                                )
                                            time.sleep(0.8)
                                            st.rerun()

                    total_stu_count = len(panel_students)
                    pct = int((saved_count / total_stu_count) * 100) if total_stu_count > 0 else 0
                    st.markdown(
                        f"""
                        <div class="progress-banner">
                            📊 Evaluation Progress: {saved_count} / {total_stu_count} students saved for Panel {official_panel_no} ({pct}%)
                            <div class="progress-track">
                                <div class="progress-fill" style="width: {pct}%;"></div>
                            </div>
                        </div>
                        """,
                        unsafe_allow_html=True,
                    )

                    if not is_locked:
                        if st.button(
                            "✅ Final Submit & Lock Panel Marks",
                            type="primary",
                            disabled=(saved_count < len(panel_students)),
                        ):
                            fresh_sub = _fetch_sheet_raw(
                                "Submitted_Marks", ["Panel_No", "Submitted_By", "Submitted_At", "Status"]
                            )
                            if (
                                not fresh_sub.empty
                                and (fresh_sub["Panel_No"].apply(norm_panel) == official_panel_no).any()
                            ):
                                st.error("This panel has already been submitted. Refresh the page.")
                                st.stop()
                            submit_record = {
                                "Panel_No": official_panel_no,
                                "Submitted_By": active_user,
                                "Submitted_At": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
                                "Status": "SUBMITTED",
                            }
                            upsert_record(
                                ss,
                                "Submitted_Marks",
                                ["Panel_No", "Submitted_By", "Submitted_At", "Status"],
                                "Panel_No",
                                official_panel_no,
                                submit_record,
                            )
                            append_audit(
                                ss, "PANEL_SUBMITTED", active_user, official_panel_no, "", "Final submission"
                            )
                            st.success(f"Panel {official_panel_no} marks locked and submitted to Admin!")
                            st.rerun()
        except Exception as e:
            st.error(f"Connection error: {e}")

# ---------------------------------------------------------
# 6. TAB 2: ADMIN SETUP & MASTER EXPORT
# ---------------------------------------------------------
with tab_admin:
    st.markdown(
        '<div class="section-card"><h3>🔐 Administrator Authentication</h3></div>',
        unsafe_allow_html=True,
    )

    if st.session_state.get("admin_logged_in") and time.time() - st.session_state.get("admin_login_at", time.time()) > 3600:
        st.session_state["admin_logged_in"] = False
        st.warning("Administrator session expired after 60 minutes. Please log in again.")

    if st.session_state.get("admin_logged_in", False):
        if st.button("🚪 Admin Logout", key="admin_logout"):
            st.session_state["admin_logged_in"] = False
            st.session_state.pop("admin_login_at", None)
            st.rerun()

    if not st.session_state.get("admin_logged_in", False):
        a_col1, a_col2, a_col3 = st.columns([2, 2, 1])
        with a_col1:
            admin_u = st.text_input("Admin Username", key="adm_u")
        with a_col2:
            admin_p = st.text_input("Admin Password", type="password", key="adm_p")
        with a_col3:
            st.write("")
            st.write("")
            if st.button("🔓 Login", type="primary", use_container_width=True):
                attempts = st.session_state.get("admin_login_attempts", 0)
                if attempts >= 5 and time.time() - st.session_state.get("admin_lock_time", time.time()) < 300:
                    st.error("Too many failed attempts. Try again after five minutes.")
                else:
                    configured_user = st.secrets.get("ADMIN_USER", "")
                    configured_pass = st.secrets.get("ADMIN_PASS", "")
                    if not configured_user or not configured_pass:
                        st.error("Admin credentials are not configured in Streamlit secrets. Set ADMIN_USER and ADMIN_PASS.")
                    elif (
                        admin_u == configured_user
                        and hashlib.sha256(admin_p.encode()).digest()
                        == hashlib.sha256(configured_pass.encode()).digest()
                    ):
                        st.session_state["admin_logged_in"] = True
                        st.session_state["admin_user_saved"] = admin_u
                        st.session_state["admin_login_at"] = time.time()
                        st.session_state["admin_login_attempts"] = 0
                        st.rerun()
                    else:
                        st.session_state["admin_login_attempts"] = attempts + 1
                        if attempts + 1 >= 5:
                            st.session_state["admin_lock_time"] = time.time()
                        st.error("Invalid administrator credentials.")
    else:
        try:
            ss = get_spreadsheet()
            admin_actor = st.session_state.get("admin_user_saved", "admin")
            st.success("✅ Admin authenticated and connected to Google Sheets.")

            st.markdown(
                '<div class="section-card-amber"><h3>📂 Schedule &amp; Two-Sheet Criteria Configuration</h3></div>',
                unsafe_allow_html=True,
            )

            u_col1, u_col2 = st.columns(2)
            with u_col1:
                pdf_file = st.file_uploader("1. Upload Panel Schedule PDF", type=["pdf"])
            with u_col2:
                crit_file = st.file_uploader(
                    "2. Upload Criteria Excel (Sheets: 'In-House' & 'Off-Campus Internship')",
                    type=["xlsx", "xls"],
                )

            reset_marks_on_upload = st.checkbox(
                "Initialize fresh Marks_InHouse & Marks_OffCampus sheets (clear any previous review marks & panel locks)",
                value=True,
                key="reset_marks_on_upload",
            )

            act_col1, act_col2 = st.columns([2, 1])
            with act_col1:
                save_btn = st.button(
                    "💾 Parse & Save Schedule + Criteria to Google Sheets",
                    type="primary",
                    use_container_width=True,
                )
            with act_col2:
                reset_btn = st.button(
                    "🗑️ Reset / Clear All Google Sheet Tabs",
                    use_container_width=True,
                )

            if reset_btn:
                st.session_state["reset_confirmation_required"] = True
                st.session_state["reset_backup_bytes"] = make_backup_workbook(ss)

            if st.session_state.get("reset_confirmation_required"):
                st.error("DANGER: This permanently clears all evaluation data and configuration tabs.")
                st.download_button(
                    "⬇️ Download complete backup before reset",
                    data=st.session_state.get("reset_backup_bytes", b""),
                    file_name=f"VIT_SCORE_Backup_{datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx",
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                )
                confirm_reset = st.checkbox(
                    "I have downloaded the backup and understand that all listed tabs will be cleared.",
                    key="confirm_full_reset",
                )
                c_yes, c_no = st.columns(2)
                with c_yes:
                    if st.button("⚠️ Confirm permanent reset", type="primary", disabled=not confirm_reset):
                        for tname in [
                            "Panels",
                            "Students",
                            "Criteria",
                            SHEET_MARKS_INHOUSE,
                            SHEET_MARKS_OFFCAMPUS,
                            "Submitted_Marks",
                            "Audit_Log",
                        ]:
                            try:
                                run_with_retry(ss.worksheet(tname).clear)
                            except WorksheetNotFound:
                                pass
                        st.cache_data.clear()
                        st.session_state.pop("reset_confirmation_required", None)
                        st.session_state.pop("reset_backup_bytes", None)
                        st.session_state.pop("confirm_full_reset", None)
                        st.success("All selected tabs cleared after backup confirmation.")
                        st.rerun()
                with c_no:
                    if st.button("Cancel reset"):
                        st.session_state.pop("reset_confirmation_required", None)
                        st.session_state.pop("reset_backup_bytes", None)
                        st.rerun()

            if save_btn:
                if pdf_file is None or crit_file is None:
                    st.warning("Please upload both the Panel Schedule PDF and the two-sheet Evaluation Criteria Excel file.")
                else:
                    try:
                        with st.spinner("Parsing files and initializing separate Google Sheets..."):
                            panels_df, students_df = parse_schedule_pdf(pdf_file.read())
                            criteria_df = parse_criteria_file(crit_file)

                            inhouse_crit = get_criteria_for_type(criteria_df, TYPE_INHOUSE)
                            offcampus_crit = get_criteria_for_type(criteria_df, TYPE_OFFCAMPUS)

                            if panels_df.empty or students_df.empty or inhouse_crit.empty or offcampus_crit.empty:
                                st.error(
                                    "Upload cancelled: ensure the PDF has panels/students and BOTH criteria sheets "
                                    "('In-House' and 'Off-Campus Internship') contain valid criteria rows."
                                )
                                st.stop()
                            if students_df["Reg_No"].astype(str).str.strip().duplicated().any():
                                st.error("Upload cancelled: duplicate Register Numbers were detected in the parsed student list.")
                                st.stop()
                            for ptype_label, sub_crit in ((TYPE_INHOUSE, inhouse_crit), (TYPE_OFFCAMPUS, offcampus_crit)):
                                if sub_crit["Criterion_Name"].astype(str).str.strip().duplicated().any():
                                    st.error(f"Upload cancelled: criterion names inside '{ptype_label}' sheet must be unique.")
                                    st.stop()

                            overwrite_sheet_df(ss, "Panels", panels_df)
                            overwrite_sheet_df(ss, "Students", students_df)
                            overwrite_sheet_df(ss, "Criteria", criteria_df)
                            get_or_create_worksheet(ss, "Guides", ["Guide_ERP", "Guide_Name", "Guide_Email"])

                            inhouse_headers = build_marks_headers_for_type(criteria_df, TYPE_INHOUSE)
                            offcampus_headers = build_marks_headers_for_type(criteria_df, TYPE_OFFCAMPUS)
                            submitted_headers = ["Panel_No", "Submitted_By", "Submitted_At", "Status"]

                            if reset_marks_on_upload:
                                overwrite_sheet_df(ss, SHEET_MARKS_INHOUSE, pd.DataFrame(columns=inhouse_headers))
                                overwrite_sheet_df(ss, SHEET_MARKS_OFFCAMPUS, pd.DataFrame(columns=offcampus_headers))
                                overwrite_sheet_df(ss, "Submitted_Marks", pd.DataFrame(columns=submitted_headers))
                            else:
                                get_or_create_worksheet(ss, SHEET_MARKS_INHOUSE, inhouse_headers)
                                get_or_create_worksheet(ss, SHEET_MARKS_OFFCAMPUS, offcampus_headers)
                                get_or_create_worksheet(ss, "Submitted_Marks", submitted_headers)

                            append_audit(
                                ss,
                                "MASTER_DATA_UPLOADED",
                                admin_actor,
                                "",
                                "",
                                f"Panels={len(panels_df)}, Students={len(students_df)}, "
                                f"InHouseCriteria={len(inhouse_crit)}, OffCampusCriteria={len(offcampus_crit)}, "
                                f"FreshMarkSheets={reset_marks_on_upload}",
                            )

                        fresh_note = (
                            f" {SHEET_MARKS_INHOUSE} & {SHEET_MARKS_OFFCAMPUS} initialized as separate fresh sheets."
                            if reset_marks_on_upload
                            else ""
                        )
                        st.success(
                            f"Saved {len(panels_df)} Panels, {len(students_df)} Students, "
                            f"{len(inhouse_crit)} In-House Criteria, and {len(offcampus_crit)} Off-Campus Internship Criteria!{fresh_note}"
                        )
                    except Exception as parse_err:
                        st.error(f"Upload failed: {parse_err}")

            st.markdown(
                '<div class="section-card-teal"><h3>📊 Master Exports &amp; Panel Control</h3></div>',
                unsafe_allow_html=True,
            )

            panels_df = read_static_sheet(
                "Panels", ("Panel_No", "Incharge_Name", "Incharge_Username", "Venue", "Slot")
            )
            criteria_master = read_static_sheet(
                "Criteria", ("Project_Type", "Criterion_ID", "Criterion_Name", "Max_Marks")
            )
            submitted_df = read_live_sheet(
                "Submitted_Marks", ("Panel_No", "Submitted_By", "Submitted_At", "Status")
            )
            inhouse_headers_admin = (
                build_marks_headers_for_type(criteria_master, TYPE_INHOUSE)
                if not criteria_master.empty
                else ["Panel_No", "Reg_No", "Student_Name", "Project_Type", "Status", "Total_Marks", "Remarks"]
            )
            offcampus_headers_admin = (
                build_marks_headers_for_type(criteria_master, TYPE_OFFCAMPUS)
                if not criteria_master.empty
                else ["Panel_No", "Reg_No", "Student_Name", "Project_Type", "Status", "Total_Marks", "Remarks"]
            )
            marks_inhouse_admin = read_live_sheet(SHEET_MARKS_INHOUSE, tuple(inhouse_headers_admin))
            marks_offcampus_admin = read_live_sheet(SHEET_MARKS_OFFCAMPUS, tuple(offcampus_headers_admin))
            guides_df = read_live_sheet("Guides", ("Guide_ERP", "Guide_Name", "Guide_Email"))

            # Combine summary columns across both dedicated sheets for KPIs, search, and guide emails
            common_summary_cols = ["Panel_No", "Reg_No", "Student_Name", "Project_Type", "Status", "Total_Marks", "Remarks", "Updated_By", "Updated_At"]
            ih_sub = marks_inhouse_admin[[c for c in common_summary_cols if c in marks_inhouse_admin.columns]].copy()
            oc_sub = marks_offcampus_admin[[c for c in common_summary_cols if c in marks_offcampus_admin.columns]].copy()
            combined_marks_summary = pd.concat([ih_sub, oc_sub], ignore_index=True)

            submitted_norms = set(submitted_df["Panel_No"].apply(norm_panel).tolist())
            pending_df = panels_df[
                ~panels_df["Panel_No"].apply(norm_panel).isin(submitted_norms)
            ]

            students_master = read_static_sheet(
                "Students",
                ("Panel_No", "Reg_No", "Student_Name", "Project_Type", "Project_Title", "Guide_ERP", "Guide_Name"),
            )
            total_students = len(students_master)
            evaluated_students = (
                len(
                    combined_marks_summary[
                        combined_marks_summary.get("Status", pd.Series(dtype=str))
                        .astype(str)
                        .str.upper()
                        .isin(["PRESENT", "AB"])
                    ]
                )
                if not combined_marks_summary.empty and "Status" in combined_marks_summary.columns
                else 0
            )
            submitted_count = len(submitted_norms)
            pending_count = max(0, len(panels_df) - submitted_count)

            d1, d2, d3, d4 = st.columns(4)
            with d1:
                st.markdown(
                    f'<div class="kpi-card kpi-indigo"><div class="kpi-label">🏛️ Total Panels</div><div class="kpi-value">{len(panels_df)}</div></div>',
                    unsafe_allow_html=True,
                )
            with d2:
                st.markdown(
                    f'<div class="kpi-card kpi-emerald"><div class="kpi-label">✅ Submitted Panels</div><div class="kpi-value">{submitted_count}</div></div>',
                    unsafe_allow_html=True,
                )
            with d3:
                st.markdown(
                    f'<div class="kpi-card kpi-amber"><div class="kpi-label">⏳ Pending Panels</div><div class="kpi-value">{pending_count}</div></div>',
                    unsafe_allow_html=True,
                )
            with d4:
                st.markdown(
                    f'<div class="kpi-card kpi-cyan"><div class="kpi-label">🎓 Students Evaluated</div><div class="kpi-value">{evaluated_students} / {total_students}</div></div>',
                    unsafe_allow_html=True,
                )

            e_col1, e_col2, e_col3 = st.columns(3)
            with e_col1:
                excel_buf = io.BytesIO()
                with pd.ExcelWriter(excel_buf, engine="openpyxl") as writer:
                    marks_inhouse_admin.to_excel(writer, index=False, sheet_name="In_House_Marks")
                    marks_offcampus_admin.to_excel(writer, index=False, sheet_name="Off_Campus_Marks")
                    submitted_df.to_excel(writer, index=False, sheet_name="Submitted_Panels")
                    pending_df.to_excel(writer, index=False, sheet_name="Pending_Panels")
                st.download_button(
                    label=f"📥 Export Marks Workbook ({len(submitted_norms)} Submitted)",
                    data=excel_buf.getvalue(),
                    file_name=f"VIT_SCORE_Master_Marks_{datetime.now().strftime('%Y%m%d_%H%M')}.xlsx",
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    use_container_width=True,
                )

            with e_col2:
                pend_csv = pending_df.to_csv(index=False).encode("utf-8")
                st.download_button(
                    label=f"📋 Download Pending In-charges ({len(pending_df)})",
                    data=pend_csv,
                    file_name="VIT_SCORE_Pending_Panels.csv",
                    mime="text/csv",
                    use_container_width=True,
                )

            with e_col3:
                if st.button("🔄 Refresh Status", use_container_width=True):
                    st.cache_data.clear()
                    st.rerun()

            # ---------------------------------------------------------
            # ADMIN GUIDE REMARKS EMAIL DISPATCH (MATCHED BY GUIDE ERP)
            # ---------------------------------------------------------
            st.markdown(
                '<div class="section-card"><h3>📧 Send Panel Remarks to Guides (Matched via ERP ID)</h3></div>',
                unsafe_allow_html=True,
            )
            st.caption(
                "Combines evaluated remarks from both 'Marks_InHouse' and 'Marks_OffCampus', matches Guide ERP ID against the 'Guides' tab, and sends one consolidated email per guide."
            )

            if students_master.empty or combined_marks_summary.empty:
                st.info("Upload student schedule and wait for panel evaluations before emailing guides.")
            else:
                erp_lookup_admin: dict[str, tuple[str, str]] = {}
                if not guides_df.empty:
                    for _, gr in guides_df.iterrows():
                        erp_key = norm_erp(gr.get("Guide_ERP", ""))
                        g_email = str(gr.get("Guide_Email", "")).replace("'", "").strip().lower()
                        g_name = str(gr.get("Guide_Name", "")).strip()
                        if erp_key and "@" in g_email:
                            erp_lookup_admin[erp_key] = (g_email, g_name)

                stu_clean = students_master.copy()
                stu_clean["Reg_Clean"] = stu_clean["Reg_No"].astype(str).str.strip().str.upper()
                stu_clean["Panel_Norm"] = stu_clean["Panel_No"].apply(norm_panel)
                stu_clean["ERP_Norm"] = stu_clean.apply(
                    lambda r: norm_erp(r.get("Guide_ERP", "")) or extract_erp_from_guide_text(r.get("Guide_Name", "")),
                    axis=1,
                )

                marks_clean = combined_marks_summary.copy()
                marks_clean["Reg_Clean"] = marks_clean["Reg_No"].astype(str).str.strip().str.upper()
                if "Remarks" not in marks_clean.columns:
                    marks_clean["Remarks"] = ""
                if "Status" not in marks_clean.columns:
                    marks_clean["Status"] = ""

                merged_remarks = pd.merge(
                    stu_clean,
                    marks_clean[["Reg_Clean", "Status", "Remarks"]],
                    on="Reg_Clean",
                    how="inner",
                )
                merged_remarks = merged_remarks[
                    merged_remarks["Status"].astype(str).str.upper().isin(["PRESENT", "AB"])
                ].copy()

                g_col1, g_col2, g_col3 = st.columns([2, 1, 1])
                with g_col1:
                    available_panels = sorted(
                        {norm_panel(p) for p in merged_remarks["Panel_Norm"].tolist() if str(p).strip()}
                    )
                    scope_options = ["All Submitted Panels", "All Evaluated Panels"] + [
                        f"Panel {p}" for p in available_panels
                    ]
                    selected_scope = st.selectbox(
                        "Select Panels to Email Guides",
                        options=scope_options,
                        key="guide_email_scope",
                    )
                with g_col2:
                    only_non_empty_remarks = st.checkbox(
                        "Only students with remarks",
                        value=True,
                        key="only_non_empty_remarks",
                    )
                with g_col3:
                    st.write("")
                    st.write("")
                    send_guides_btn = st.button(
                        "📨 Send Remarks Emails",
                        type="primary",
                        use_container_width=True,
                    )

                filtered_df = merged_remarks.copy()
                if selected_scope == "All Submitted Panels":
                    filtered_df = filtered_df[filtered_df["Panel_Norm"].isin(submitted_norms)]
                elif selected_scope.startswith("Panel "):
                    target_p = norm_panel(selected_scope.replace("Panel ", ""))
                    filtered_df = filtered_df[filtered_df["Panel_Norm"] == target_p]

                if only_non_empty_remarks:
                    filtered_df = filtered_df[filtered_df["Remarks"].astype(str).str.strip() != ""]

                if filtered_df.empty:
                    st.warning("No evaluated student records match the selected filter.")
                else:
                    filtered_df["Matched_Email"] = filtered_df["ERP_Norm"].apply(
                        lambda e: erp_lookup_admin.get(e, ("", ""))[0]
                    )
                    filtered_df["Sheet_Guide_Name"] = filtered_df["ERP_Norm"].apply(
                        lambda e: erp_lookup_admin.get(e, ("", ""))[1]
                    )

                    matched_df = filtered_df[filtered_df["Matched_Email"] != ""].copy()
                    unmatched_df = filtered_df[filtered_df["Matched_Email"] == ""].copy()

                    with st.expander(
                        f"👀 Preview Guide Email Dispatch ({matched_df['Matched_Email'].nunique()} Guides Matched • {len(unmatched_df)} Unmatched Students)",
                        expanded=False,
                    ):
                        if not matched_df.empty:
                            st.markdown("**Matched Students Ready to Send:**")
                            st.dataframe(
                                matched_df[
                                    ["Panel_Norm", "Reg_No", "Student_Name", "Project_Type", "ERP_Norm", "Matched_Email", "Status", "Remarks"]
                                ].rename(columns={"Panel_Norm": "Panel_No", "ERP_Norm": "Guide_ERP"}),
                                use_container_width=True,
                                hide_index=True,
                            )
                        if not unmatched_df.empty:
                            st.warning(
                                "The following students could not be matched to a valid email in the 'Guides' tab. Add their Guide_ERP & Guide_Email to Google Sheets and click 'Refresh Status':"
                            )
                            st.dataframe(
                                unmatched_df[
                                    ["Panel_Norm", "Reg_No", "Student_Name", "Project_Type", "ERP_Norm", "Guide_Name", "Remarks"]
                                ].rename(columns={"Panel_Norm": "Panel_No", "ERP_Norm": "Extracted_ERP"}),
                                use_container_width=True,
                                hide_index=True,
                            )

                    if send_guides_btn:
                        if matched_df.empty:
                            st.error("No guides have a matched email in the 'Guides' Google Sheet tab.")
                        else:
                            grouped = list(matched_df.groupby(["Matched_Email", "ERP_Norm"], sort=False))
                            prog_bar = st.progress(0, text="Sending remarks emails to guides...")
                            sent_ok = 0
                            failed_list = []

                            for i, ((g_email, g_erp), grp) in enumerate(grouped):
                                g_display_name = (
                                    str(grp.iloc[0]["Sheet_Guide_Name"]).strip()
                                    or str(grp.iloc[0]["Guide_Name"]).strip()
                                )
                                rows_payload = grp.to_dict("records")
                                try:
                                    send_guide_remarks_email(g_email, g_display_name, g_erp, rows_payload)
                                    sent_ok += 1
                                    reg_list = ",".join(grp["Reg_No"].astype(str).tolist())
                                    append_audit(
                                        ss,
                                        "GUIDE_REMARKS_EMAILED",
                                        admin_actor,
                                        ",".join(sorted(set(grp["Panel_Norm"].tolist()))),
                                        reg_list,
                                        f"ERP={g_erp}; To={g_email}; Count={len(rows_payload)}",
                                    )
                                except Exception as mail_err:
                                    failed_list.append(f"{g_email} (ERP {g_erp}): {mail_err}")
                                prog_bar.progress((i + 1) / len(grouped), text=f"Processed {i + 1}/{len(grouped)} guides...")

                            prog_bar.empty()
                            if sent_ok:
                                st.success(f"✅ Successfully sent panel remarks emails to **{sent_ok}** guide(s)!")
                            if failed_list:
                                st.error("Failed to send to:\n- " + "\n- ".join(failed_list))

            if not panels_df.empty:
                st.markdown("#### Panel Submission Overview")
                overview = panels_df[["Panel_No", "Incharge_Name", "Incharge_Username"]].copy()
                overview["Panel_No"] = overview["Panel_No"].apply(norm_panel)
                overview["Submission_Status"] = overview["Panel_No"].apply(
                    lambda p: "✅ SUBMITTED" if norm_panel(p) in submitted_norms else "⏳ PENDING"
                )
                st.dataframe(overview, use_container_width=True, hide_index=True)
                search_student = st.text_input(
                    "Search student by Register Number or Name", key="admin_student_search"
                )
                if search_student.strip():
                    student_results = combined_marks_summary[
                        combined_marks_summary.apply(
                            lambda row: search_student.lower()
                            in " ".join(str(v).lower() for v in row.values),
                            axis=1,
                        )
                    ]
                    st.dataframe(student_results, use_container_width=True, hide_index=True)

            try:
                audit_df = _fetch_sheet_raw(
                    "Audit_Log", ["Timestamp", "Action", "Actor", "Panel_No", "Reg_No", "Details"]
                )
                if not audit_df.empty:
                    with st.expander("🧾 View Audit Log"):
                        st.dataframe(audit_df.tail(200).iloc[::-1], use_container_width=True, hide_index=True)
                        st.download_button(
                            "Download Audit Log CSV",
                            audit_df.to_csv(index=False).encode("utf-8"),
                            file_name="VIT_SCORE_Audit_Log.csv",
                            mime="text/csv",
                        )
            except Exception as audit_error:
                st.warning(f"Audit log unavailable: {audit_error}")

            if submitted_norms:
                st.markdown("#### Unlock a Submitted Panel")
                submitted_labels = sorted(
                    {norm_panel(p) for p in submitted_df["Panel_No"].tolist() if str(p).strip()}
                )
                u_p1, u_p2 = st.columns([3, 1])
                with u_p1:
                    panel_to_unlock = st.selectbox(
                        "Select Submitted Panel to Re-open", submitted_labels
                    )
                with u_p2:
                    st.write("")
                    st.write("")
                    if st.button("🔓 Unlock Panel"):
                        sub_ws = get_or_create_worksheet(
                            ss, "Submitted_Marks", ["Panel_No", "Submitted_By", "Submitted_At", "Status"]
                        )
                        values = sub_ws.get_all_values()
                        if values:
                            pidx = values[0].index("Panel_No")
                            delete_rows = [
                                i + 1
                                for i, row in enumerate(values[1:], start=1)
                                if len(row) > pidx and norm_panel(row[pidx]) == norm_panel(panel_to_unlock)
                            ]
                            for row_num in reversed(delete_rows):
                                sub_ws.delete_rows(row_num)
                        append_audit(
                            ss,
                            "PANEL_UNLOCKED",
                            admin_actor,
                            norm_panel(panel_to_unlock),
                            "",
                            "Admin reopened panel",
                        )
                        st.cache_data.clear()
                        st.success(f"Panel {panel_to_unlock} unlocked.")
                        st.rerun()

        except Exception as e:
            st.error(f"Google Sheets connection error: {e}")
