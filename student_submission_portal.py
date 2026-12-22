"""VIT SCORE Student Project Submission module.

Launched as a page by app.py; Google Sheets/Drive remain its own data store.
"""
import base64
import io
import re
import html
import threading
import time
from datetime import datetime, timedelta, timezone

import gspread
import pandas as pd
import requests
import streamlit as st
from fpdf import FPDF
from google.oauth2.service_account import Credentials
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter
from submission_guard import SubmissionGuard
import guide_selection_backend as guide_db
import guide_selection_portal as guide_portal

# --- PAGE CONFIGURATION ---
# Page configuration is controlled by app.py (integrated VIT SCORE entry point).

# --- CUSTOM COLORFUL THEME & CSS ---
CSS_STYLE = (
    "<style>"
    ".stApp { background: linear-gradient(135deg, #f0f4ff 0%, #fdf2f8 50%, #f0fdf4 100%); }"
    ".hero-banner { background: linear-gradient(120deg, #1e3a8a 0%, #4f46e5 55%, #9333ea 100%); padding: 2rem 2rem; border-radius: 18px; color: #ffffff; box-shadow: 0 10px 25px rgba(79, 70, 229, 0.25); margin-bottom: 1.5rem; text-align: center; }"
    ".hero-banner h1 { color: #ffffff !important; font-size: 2rem; font-weight: 800; margin: 0 0 0.4rem 0; letter-spacing: -0.5px; }"
    ".hero-banner p { color: #e0e7ff; font-size: 1rem; margin: 0; }"
    ".step-badge-1 { display: inline-block; background: linear-gradient(90deg, #2563eb, #06b6d4); color: white; padding: 6px 16px; border-radius: 999px; font-weight: 700; font-size: 0.95rem; margin-bottom: 0.8rem; box-shadow: 0 4px 10px rgba(37, 99, 235, 0.25); }"
    ".step-badge-2 { display: inline-block; background: linear-gradient(90deg, #7c3aed, #ec4899); color: white; padding: 6px 16px; border-radius: 999px; font-weight: 700; font-size: 0.95rem; margin-bottom: 0.8rem; box-shadow: 0 4px 10px rgba(124, 58, 237, 0.25); }"
    ".verified-card { background: linear-gradient(120deg, #059669 0%, #10b981 100%); color: #ffffff; padding: 1rem 1.4rem; border-radius: 14px; font-weight: 600; box-shadow: 0 6px 16px rgba(16, 185, 129, 0.25); margin-top: 0.5rem; }"
    ".receipt-card { background: #ffffff; border-left: 6px solid #4f46e5; border-radius: 14px; padding: 1.5rem; box-shadow: 0 8px 24px rgba(15, 23, 42, 0.08); margin: 1rem 0; color: #1e293b; line-height: 1.75; }"
    ".receipt-card h3 { color: #4f46e5; margin-top: 0; }"
    "div.stButton > button[kind='primary'], div.stFormSubmitButton > button[kind='primary'], div.stDownloadButton > button[kind='primary'] { background: linear-gradient(90deg, #4f46e5 0%, #9333ea 100%) !important; color: #ffffff !important; border: none !important; border-radius: 10px !important; padding: 0.6rem 1.5rem !important; font-weight: 700 !important; box-shadow: 0 6px 15px rgba(79, 70, 229, 0.3) !important; transition: transform 0.15s ease, box-shadow 0.15s ease !important; }"
    "div.stButton > button[kind='primary']:hover, div.stFormSubmitButton > button[kind='primary']:hover, div.stDownloadButton > button[kind='primary']:hover { transform: translateY(-1px); box-shadow: 0 8px 20px rgba(147, 51, 234, 0.4) !important; }"
    "div[data-testid='stForm'] { background-color: rgba(255, 255, 255, 0.88); border: 1px solid #e0e7ff; border-radius: 16px; padding: 1.5rem; box-shadow: 0 8px 24px rgba(30, 58, 138, 0.06); }"
    "</style>"
)
st.markdown(CSS_STYLE, unsafe_allow_html=True)

# --- GOOGLE SHEETS & DRIVE AUTHENTICATION ---
SCOPES = [
    "https://www.googleapis.com/auth/spreadsheets",
    "https://www.googleapis.com/auth/drive",
]


@st.cache_resource
def init_google_sheet():
    service_account_info = dict(st.secrets["gcp_service_account"])
    service_account_info["private_key"] = service_account_info[
        "private_key"
    ].replace("\\n", "\n")

    creds = Credentials.from_service_account_info(
        service_account_info, scopes=SCOPES
    )
    client = gspread.authorize(creds)
    return client.open("Student Project")


sheet = init_google_sheet()
DRIVE_FOLDER_ID = st.secrets["google"]["drive_folder_id"]
APPS_SCRIPT_URL = st.secrets["google"]["apps_script_url"]

# --- CONSTANTS ---
MAX_PDF_SIZE_MB = 5
MAX_PDF_SIZE_BYTES = MAX_PDF_SIZE_MB * 1024 * 1024

SUBMISSION_HEADERS = [
    "Programme",
    "Register_Number",
    "Student_Name",
    "Project_Type",
    "Project_Title",
    "Domain",
    "Guide_Name",
    "Guide_ERP_ID",
    "Abstract_Link",
]


# --- EXCEL EXPORT HELPER ---
def dfs_to_excel_bytes(sheets_dict):
    """Exports one or more DataFrames into a formatted .xlsx workbook in memory."""
    output = io.BytesIO()
    with pd.ExcelWriter(output, engine="openpyxl") as writer:
        for sheet_name, df in sheets_dict.items():
            safe_sheet = str(sheet_name)[:31]
            df.to_excel(writer, index=False, sheet_name=safe_sheet)
            ws = writer.sheets[safe_sheet]

            header_fill = PatternFill(
                start_color="1E3A8A", end_color="1E3A8A", fill_type="solid"
            )
            header_font = Font(color="FFFFFF", bold=True)

            for col_idx, col_name in enumerate(df.columns, start=1):
                cell = ws.cell(row=1, column=col_idx)
                cell.fill = header_fill
                cell.font = header_font
                cell.alignment = Alignment(horizontal="center", vertical="center")

                # Auto-adjust column width
                col_values = [str(col_name)] + [
                    str(v) for v in df[col_name].fillna("").tolist()
                ]
                max_len = max((len(v) for v in col_values), default=12)
                ws.column_dimensions[get_column_letter(col_idx)].width = min(
                    max_len + 4, 55
                )

            ws.freeze_panes = "A2"

    return output.getvalue()


# --- PDF RECEIPT GENERATOR ---
def generate_receipt_pdf(receipt):
    def safe_text(val):
        return str(val).encode("latin-1", "replace").decode("latin-1")

    pdf = FPDF()
    pdf.add_page()
    pdf.set_auto_page_break(auto=True, margin=15)

    pdf.set_fill_color(49, 46, 129)
    pdf.rect(10, 10, 190, 28, style="F")

    pdf.set_xy(10, 14)
    pdf.set_font("Helvetica", "B", 16)
    pdf.set_text_color(255, 255, 255)
    pdf.cell(190, 9, "STUDENT PROJECT SUBMISSION RECEIPT", ln=True, align="C")

    pdf.set_font("Helvetica", "", 10)
    pdf.set_text_color(224, 231, 255)
    pdf.cell(
        190,
        7,
        "Official Acknowledgement of Project Guide & Abstract Registration",
        ln=True,
        align="C",
    )

    pdf.ln(10)

    pdf.set_fill_color(220, 252, 231)
    pdf.set_text_color(22, 101, 52)
    pdf.set_font("Helvetica", "B", 10)
    pdf.cell(
        190,
        9,
        "  STATUS: VERIFIED & RECORDED SUCCESSFULLY",
        border=0,
        ln=True,
        fill=True,
    )
    pdf.ln(6)

    rows = [
        ("Submission Timestamp", safe_text(receipt["timestamp"])),
        ("Programme", safe_text(receipt["programme"])),
        ("Register Number", safe_text(receipt["reg_no"])),
        ("Student Name", safe_text(receipt["name"])),
        ("Project Type", safe_text(receipt["project_type"])),
        ("Project Title", safe_text(receipt["project_title"])),
        ("Project Domain", safe_text(receipt["domain"])),
        ("Assigned Faculty Guide", safe_text(receipt["guide"])),
        ("Guide ERP ID", safe_text(receipt.get("guide_erp_id", ""))),
        ("Uploaded Abstract Link", safe_text(receipt["drive_link"])),
    ]

    left_x = 10
    label_w = 62
    val_w = 128
    line_h = 7
    pad_y = 2.5

    pdf.set_draw_color(203, 213, 225)
    pdf.set_line_width(0.3)

    for idx, (label, value) in enumerate(rows):
        y_top = pdf.get_y()
        bg = (248, 250, 252) if idx % 2 == 0 else (255, 255, 255)

        pdf.set_font("Helvetica", "", 10)
        display_val = (
            "Open Uploaded Abstract PDF on Google Drive"
            if label == "Uploaded Abstract Link"
            else value
        )
        lines = pdf.multi_cell(
            val_w - 6, line_h, display_val, split_only=True
        )
        row_h = max(11, len(lines) * line_h + pad_y * 2)

        pdf.set_fill_color(*bg)
        pdf.rect(left_x, y_top, label_w, row_h, style="DF")
        pdf.rect(left_x + label_w, y_top, val_w, row_h, style="DF")

        pdf.set_xy(left_x + 3, y_top + pad_y)
        pdf.set_font("Helvetica", "B", 10)
        pdf.set_text_color(30, 41, 59)
        pdf.cell(label_w - 6, line_h, label)

        pdf.set_xy(left_x + label_w + 3, y_top + pad_y)
        if label == "Uploaded Abstract Link":
            pdf.set_font("Helvetica", "U", 9)
            pdf.set_text_color(37, 99, 235)
            pdf.cell(
                val_w - 6,
                line_h,
                display_val,
                link=receipt["drive_link"],
            )
        else:
            pdf.set_font("Helvetica", "", 10)
            pdf.set_text_color(15, 23, 42)
            pdf.multi_cell(val_w - 6, line_h, display_val)

        pdf.set_y(y_top + row_h)

    pdf.ln(10)
    pdf.set_font("Helvetica", "I", 9)
    pdf.set_text_color(100, 116, 139)
    pdf.multi_cell(
        190,
        6,
        "Note: This is a system-generated receipt. Please retain a copy for your project review and coordinator verification.",
        align="C",
    )

    return bytes(pdf.output())


# --- HELPER FUNCTIONS ---
@st.cache_data(ttl=15, max_entries=2)
def get_submissions_df():
    sub_ws = sheet.worksheet("Submissions")
    records = sub_ws.get_all_records()
    df = pd.DataFrame(records)
    if not df.empty:
        df.columns = df.columns.astype(str).str.strip()
    return df


@st.cache_resource
def get_submission_guard():
    # Shared across Streamlit sessions in this app process.
    return SubmissionGuard(refresh_seconds=30, min_write_interval=1.25)


def load_registered_numbers():
    sub_ws = sheet.worksheet("Submissions")
    values = sub_ws.col_values(2)  # Register_Number is column B.
    return {
        str(value).strip().upper()
        for value in values[1:]
        if str(value).strip()
    }


def check_already_submitted(reg_no):
    # Cached in-process lookup avoids reading the entire submissions sheet
    # for every student interaction. The final write rechecks under a lock.
    return get_submission_guard().contains(
        reg_no, load_registered_numbers
    )


def append_submission_once(reg_no, row_data):
    """
    Prevent duplicate register-number writes across concurrent sessions
    handled by this single Streamlit app process.
    """
    sub_ws = sheet.worksheet("Submissions")
    return get_submission_guard().append_once(
        reg_no,
        lambda: sub_ws.append_row(
            row_data,
            value_input_option="USER_ENTERED",
            insert_data_option="INSERT_ROWS",
        ),
        load_registered_numbers,
    )


# --- PORTAL AVAILABILITY CONTROLS (PERSISTED IN GOOGLE SHEETS) ---
def _get_or_create_settings_ws():
    try:
        return sheet.worksheet("Portal_Settings")
    except gspread.WorksheetNotFound:
        ws = sheet.add_worksheet(title="Portal_Settings", rows=20, cols=4)
        ws.append_row(["Setting_Key", "Setting_Value", "Updated_By", "Updated_At"])
        ws.append_row(["PORTAL_OPEN", "TRUE", "System", ""])
        return ws


@st.cache_data(ttl=15, max_entries=2)
def is_portal_open():
    """Check whether the Coordinator/Admin has enabled student submissions."""
    try:
        ws = _get_or_create_settings_ws()
        records = ws.get_all_records()
        for row in records:
            if str(row.get("Setting_Key", "")).strip().upper() == "PORTAL_OPEN":
                val = str(row.get("Setting_Value", "TRUE")).strip().upper()
                return val not in ("FALSE", "NO", "0", "CLOSED", "STOP")
        return True
    except Exception:
        return True


def set_portal_open(is_open, updated_by="Admin"):
    """Toggle global portal acceptance state in Google Sheets."""
    ws = _get_or_create_settings_ws()
    ist_now = datetime.now(timezone(timedelta(hours=5, minutes=30))).strftime(
        "%d-%b-%Y %I:%M:%S %p IST"
    )
    val_str = "TRUE" if is_open else "FALSE"
    records = ws.get_all_records()
    for idx, row in enumerate(records, start=2):
        if str(row.get("Setting_Key", "")).strip().upper() == "PORTAL_OPEN":
            ws.update(f"B{idx}:D{idx}", [[val_str, updated_by, ist_now]])
            is_portal_open.clear()
            return
    ws.append_row(["PORTAL_OPEN", val_str, updated_by, ist_now])
    is_portal_open.clear()


@st.cache_data(ttl=300, max_entries=2)
def load_available_guides_cached():
    """
    Return a mapping of:
        'Guide_Name (ERP ID)' -> {'name': Guide_Name, 'erp_id': ERP ID, 'email': Email}
    from the Guide List sheet (columns: ERP ID, Guide_Name, Designation, Email).
    """
    guide_ws = sheet.worksheet("Guide List")
    guides_df = pd.DataFrame(guide_ws.get_all_records())

    if guides_df.empty:
        return {}

    guides_df.columns = guides_df.columns.astype(str).str.strip()
    name_col = next(
        (c for c in guides_df.columns if c.lower() in ("guide_name", "name")),
        None,
    )
    erp_col = next(
        (c for c in guides_df.columns if "erp" in c.lower()),
        None,
    )
    email_col = next(
        (c for c in guides_df.columns if "email" in c.lower() or "mail" in c.lower()),
        None,
    )

    if not name_col:
        return {}

    guide_map = {}
    for _, row in guides_df.iterrows():
        g_name = str(row.get(name_col, "")).strip()
        if not g_name:
            continue

        raw_erp = str(row.get(erp_col, "")).strip() if erp_col else ""
        erp_id = raw_erp[:-2] if raw_erp.endswith(".0") else raw_erp
        g_email = str(row.get(email_col, "")).strip().lower() if email_col else ""

        label = f"{g_name} ({erp_id})" if erp_id else g_name
        if label in guide_map and g_email:
            label = f"{g_name} ({erp_id} - {g_email})" if erp_id else f"{g_name} ({g_email})"

        guide_map[label] = {
            "name": g_name,
            "erp_id": erp_id,
            "email": g_email,
        }

    return guide_map


def load_available_guides(bypass_cache=False):
    """Load the complete guide mapping; bypass_cache forces a fresh sheet read."""
    if bypass_cache:
        load_available_guides_cached.clear()
    return load_available_guides_cached()


@st.cache_data(ttl=300)
def get_programme_df(programme):
    try:
        prog_ws = sheet.worksheet(programme)
        df = pd.DataFrame(prog_ws.get_all_records())
        if not df.empty:
            df.columns = df.columns.astype(str).str.strip()
        return df
    except gspread.WorksheetNotFound:
        return pd.DataFrame()


def normalize_date_str(val):
    s = re.sub(r"[/.\s]", "-", str(val).strip())
    parts = s.split("-")
    if len(parts) == 3:
        if len(parts[0]) == 4:
            parts = [parts[2], parts[1], parts[0]]
        day = parts[0].lstrip("0") or "0"
        month = parts[1].lstrip("0") or "0"
        year = parts[2]
        return f"{day}-{month}-{year}"
    return s


def verify_student_optional_dob(programme, reg_no, dob_input=""):
    df = get_programme_df(programme)
    if df.empty:
        return None, f"Worksheet for **{programme}** not found or empty."

    reg_col = next((c for c in df.columns if "reg" in c.lower()), None)
    name_col = next((c for c in df.columns if "name" in c.lower()), None)
    dob_col = next(
        (
            c
            for c in df.columns
            if any(
                k in c.lower()
                for k in ("dob", "birth", "mobile", "phone", "pin")
            )
        ),
        None,
    )

    if not (reg_col and name_col):
        return (
            None,
            f"Sheet **{programme}** must have Register Number and Name columns.",
        )

    df[reg_col] = df[reg_col].astype(str).str.strip().str.upper()
    match = df[df[reg_col] == reg_no.strip().upper()]
    if match.empty:
        return (
            None,
            f"Register Number **{reg_no}** was not found under **{programme}**.",
        )

    row = match.iloc[0]

    if dob_input.strip():
        if not dob_col:
            return (
                None,
                f"Sheet **{programme}** does not contain a DOB column to verify against.",
            )
        sheet_dob = str(row[dob_col]).strip()
        if sheet_dob and normalize_date_str(sheet_dob) != normalize_date_str(dob_input):
            return None, "Date of Birth does not match our records."

    return {
        "reg_no": str(row[reg_col]).strip().upper(),
        "name": str(row[name_col]).strip(),
    }, ""


@st.cache_data(ttl=600)
def get_programmes():
    try:
        prog_ws = sheet.worksheet("Programme")
        vals = prog_ws.col_values(1)[1:]
        return [v.strip() for v in vals if v.strip()]
    except Exception:
        return ["MCA", "MIS", "MAG", "MCY", "BIT", "BCS", "BCA", "BYB"]


def validate_pdf(uploaded_file):
    if uploaded_file is None:
        return False, "Please upload your project abstract PDF."
    if uploaded_file.size > MAX_PDF_SIZE_BYTES:
        return False, f"File exceeds the {MAX_PDF_SIZE_MB} MB limit."
    header = uploaded_file.getvalue()[:5]
    if header != b"%PDF-":
        return False, "Invalid PDF file. Please upload a genuine PDF document."
    return True, ""


def sanitize_filename(name):
    return re.sub(r"[^A-Za-z0-9_.-]", "_", name)


def upload_pdf_to_drive(uploaded_file, filename):
    payload = {
        "folder_id": DRIVE_FOLDER_ID,
        "filename": filename,
        "file_base64": base64.b64encode(uploaded_file.getvalue()).decode(
            "utf-8"
        ),
    }
    response = requests.post(APPS_SCRIPT_URL, json=payload, timeout=(10, 60))
    response.raise_for_status()
    result = response.json()
    if "link" not in result:
        raise RuntimeError(f"Drive upload failed: {result}")
    return result["link"]


# --- ADMIN ANALYTICS HELPER ---
def build_programme_analytics(programmes, sub_df):
    submitted_regs = set()
    if not sub_df.empty and "Register_Number" in sub_df.columns:
        submitted_regs = set(
            sub_df["Register_Number"].astype(str).str.strip().str.upper()
        )

    summary_rows = []
    non_registered_records = []

    for prog in programmes:
        df = get_programme_df(prog)
        if df.empty:
            summary_rows.append(
                {
                    "Programme": prog,
                    "Total Students": 0,
                    "Registered": 0,
                    "Non-Registered": 0,
                    "Completion %": 0.0,
                }
            )
            continue

        reg_col = next((c for c in df.columns if "reg" in c.lower()), None)
        name_col = next((c for c in df.columns if "name" in c.lower()), None)

        if not reg_col:
            continue

        df[reg_col] = df[reg_col].astype(str).str.strip().str.upper()
        df = df[df[reg_col] != ""].drop_duplicates(subset=[reg_col])

        total_count = len(df)
        is_reg = df[reg_col].isin(submitted_regs)

        reg_df = df[is_reg]
        non_reg_df = df[~is_reg]

        reg_count = len(reg_df)
        non_reg_count = len(non_reg_df)
        pct = round((reg_count / total_count) * 100, 1) if total_count > 0 else 0.0

        summary_rows.append(
            {
                "Programme": prog,
                "Total Students": total_count,
                "Registered": reg_count,
                "Non-Registered": non_reg_count,
                "Completion %": pct,
            }
        )

        for _, row in non_reg_df.iterrows():
            non_registered_records.append(
                {
                    "Programme": prog,
                    "Register_Number": row[reg_col],
                    "Student_Name": str(row[name_col]).strip() if name_col else "N/A",
                }
            )

    summary_df = pd.DataFrame(summary_rows)
    non_reg_all_df = pd.DataFrame(non_registered_records)
    return summary_df, non_reg_all_df


# --- SESSION STATE INITIALIZATION ---
defaults = {
    "submission_verified": False,
    "submission_student_info": None,
    "submission_selected_programme": None,
    "submission_submitted": False,
    "submission_receipt_data": None,
    "submission_admin_logged_in": False,
}
for k, v in defaults.items():
    if k not in st.session_state:
        st.session_state[k] = v


# --- HORIZONTAL PORTAL NAVIGATION ---
# Keep Student Portal and Admin Dashboard controls in the main workspace;
# the left sidebar is intentionally not used so the portal can use full width.
nav_col, status_col, action_col = st.columns([5.2, 2.0, 2.8], vertical_alignment="center")
with nav_col:
    portal_mode = st.radio(
        "Portal Navigation",
        ["🎓 Student Portal", "🔐 Admin Dashboard"],
        horizontal=True,
        label_visibility="collapsed",
        key="submission_portal_mode",
    )

with status_col:
    if is_portal_open():
        st.success("🟢 Submissions: OPEN")
    else:
        st.error("🔴 Submissions: CLOSED")

with action_col:
    if portal_mode == "🔐 Admin Dashboard" and st.session_state.submission_admin_logged_in:
        refresh_col, logout_col = st.columns(2)
        with refresh_col:
            if st.button("🔄 Refresh Data", use_container_width=True):
                st.cache_data.clear()
                get_submissions_df.clear()
                is_portal_open.clear()
                st.rerun()
        with logout_col:
            if st.button("🚪 Logout", use_container_width=True):
                st.session_state.submission_admin_logged_in = False
                st.rerun()


# =====================================================================
# VIEW 1: ADMIN DASHBOARD
# =====================================================================
if portal_mode == "🔐 Admin Dashboard":
    st.markdown(
        '<div class="hero-banner">'
        "<h1>🔐 Coordinator Admin Dashboard</h1>"
        "<p>Monitor programme-wise registrations, pending students, and uploaded abstracts.</p>"
        "</div>",
        unsafe_allow_html=True,
    )

    if not st.session_state.submission_admin_logged_in:
        col_l, col_c, col_r = st.columns([1, 2, 1])
        with col_c:
            with st.form("admin_login_form"):
                st.subheader("Administrator Sign In")
                admin_user = st.text_input("Username")
                admin_pass = st.text_input("Password", type="password")
                login_btn = st.form_submit_button("🔓 Login", type="primary")

            if login_btn:
                expected_user = st.secrets["admin"]["username"]
                expected_pass = st.secrets["admin"]["password"]
                if admin_user == expected_user and admin_pass == expected_pass:
                    st.session_state.submission_admin_logged_in = True
                    st.rerun()
                else:
                    st.error("Invalid admin username or password.")
    else:
        programmes = get_programmes()
        sub_df = get_submissions_df()
        summary_df, non_reg_all_df = build_programme_analytics(programmes, sub_df)

        total_students = int(summary_df["Total Students"].sum())
        total_registered = int(summary_df["Registered"].sum())
        total_non_registered = int(summary_df["Non-Registered"].sum())
        overall_pct = (
            round((total_registered / total_students) * 100, 1)
            if total_students > 0
            else 0.0
        )

        # --- ADMIN PORTAL SUBMISSION CONTROL ---
        st.subheader("🎛️ Portal Submission Control")
        portal_currently_open = is_portal_open()
        ctrl_info_col, ctrl_btn_col = st.columns([2, 1])

        with ctrl_info_col:
            if portal_currently_open:
                st.success("🟢 **Student Portal is currently OPEN** — Students can verify and submit projects.")
            else:
                st.error("🔴 **Student Portal is currently STOPPED / CLOSED** — New student submissions are blocked.")

        with ctrl_btn_col:
            if portal_currently_open:
                if st.button(
                    "🛑 Stop Accepting Submissions",
                    type="primary",
                    use_container_width=True,
                ):
                    set_portal_open(False, updated_by="Admin")
                    st.rerun()
            else:
                if st.button(
                    "▶️ Re-Open Submissions",
                    type="primary",
                    use_container_width=True,
                ):
                    set_portal_open(True, updated_by="Admin")
                    st.rerun()

        st.markdown("---")

        m1, m2, m3, m4 = st.columns(4)
        m1.metric("👥 Total Students", total_students)
        m2.metric("✅ Registered", total_registered)
        m3.metric("⏳ Non-Registered", total_non_registered)
        m4.metric("📈 Overall Completion", f"{overall_pct}%")

        # Full Multi-Sheet Excel Report Download
        full_excel_bytes = dfs_to_excel_bytes(
            {
                "Programme_Summary": summary_df,
                "Registered_Students": sub_df,
                "Non_Registered_Students": non_reg_all_df,
            }
        )
        st.download_button(
            label="📥 Download Complete Report (Excel .xlsx)",
            data=full_excel_bytes,
            file_name="Project_Registration_Full_Report.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            type="primary",
        )

        st.markdown("---")

        col_tbl, col_cht = st.columns([1.2, 1])
        with col_tbl:
            st.subheader("📊 Programme-Wise Summary")
            st.dataframe(
                summary_df,
                use_container_width=True,
                hide_index=True,
            )

        with col_cht:
            st.subheader("📉 Registered vs Non-Registered")
            if not summary_df.empty:
                chart_df = summary_df.set_index("Programme")[
                    ["Registered", "Non-Registered"]
                ]
                st.bar_chart(chart_df, color=["#10b981", "#f43f5e"])

        st.markdown("---")

        tab_reg, tab_non_reg = st.tabs(
            [
                f"✅ Registered Students ({total_registered})",
                f"⏳ Non-Registered Students ({total_non_registered})",
            ]
        )

        with tab_reg:
            prog_filter_reg = st.selectbox(
                "Filter Registered Students by Programme",
                ["All Programmes"] + programmes,
                key="filter_reg",
            )
            if sub_df.empty:
                st.info("No student submissions recorded yet.")
            else:
                filtered_reg = (
                    sub_df
                    if prog_filter_reg == "All Programmes"
                    else sub_df[
                        sub_df["Programme"].astype(str).str.strip()
                        == prog_filter_reg
                    ]
                )
                st.dataframe(
                    filtered_reg,
                    use_container_width=True,
                    hide_index=True,
                    column_config={
                        "Abstract_Link": st.column_config.LinkColumn(
                            "Abstract PDF",
                            display_text="Open PDF ↗",
                        )
                    },
                )
                reg_excel = dfs_to_excel_bytes(
                    {f"Registered_{prog_filter_reg}": filtered_reg}
                )
                st.download_button(
                    label="⬇️ Download Registered List (Excel .xlsx)",
                    data=reg_excel,
                    file_name=f"Registered_{prog_filter_reg}.xlsx",
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                )

        with tab_non_reg:
            prog_filter_non = st.selectbox(
                "Filter Non-Registered Students by Programme",
                ["All Programmes"] + programmes,
                key="filter_non_reg",
            )
            if non_reg_all_df.empty:
                st.success("All students across all programmes have registered!")
            else:
                filtered_non_reg = (
                    non_reg_all_df
                    if prog_filter_non == "All Programmes"
                    else non_reg_all_df[
                        non_reg_all_df["Programme"] == prog_filter_non
                    ]
                )
                st.dataframe(
                    filtered_non_reg, use_container_width=True, hide_index=True
                )
                non_reg_excel = dfs_to_excel_bytes(
                    {f"Non_Registered_{prog_filter_non}": filtered_non_reg}
                )
                st.download_button(
                    label="⬇️ Download Non-Registered List (Excel .xlsx)",
                    data=non_reg_excel,
                    file_name=f"Non_Registered_{prog_filter_non}.xlsx",
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                )


# =====================================================================
# VIEW 2: STUDENT PORTAL
# =====================================================================
else:
    st.markdown(
        '<div class="hero-banner">'
        "<h1>🎓 Student Project Submission Portal</h1>"
        "<p>Verify your identity, select an available faculty guide, and upload your project abstract.</p>"
        "</div>",
        unsafe_allow_html=True,
    )

    if not is_portal_open() and not st.session_state.submission_submitted:
        st.error(
            "🛑 **Submissions Are Currently Closed:** The project coordinator has stopped accepting project submissions. Please contact your coordinator for further details."
        )
        st.stop()

    st.markdown(
        '<span class="step-badge-1">STEP 1 • STUDENT VERIFICATION</span>',
        unsafe_allow_html=True,
    )

    col1, col2 = st.columns([2, 1])
    with col1:
        reg_no = (
            st.text_input(
                "Register Number *",
                placeholder="Enter your Register Number",
                disabled=st.session_state.submission_verified,
            )
            .strip()
            .upper()
        )
    with col2:
        st.caption("Programme is retrieved automatically from the consolidated student master.")

    if not st.session_state.submission_verified:
        if st.button("✨ Verify Identity", type="primary"):
            if not reg_no:
                st.error("Please enter your Register Number.")
            elif check_already_submitted(reg_no):
                st.error(
                    f"Register Number **{reg_no}** has already submitted a project. Multiple submissions are not allowed."
                )
            else:
                try:
                    record = guide_db.find_student(reg_no)
                    if not record or record.get("enrollment_status") != "ACTIVE" or not record.get("guide_selection_eligible", True):
                        st.error("Register Number was not found in the active student master or is not eligible. Please contact the administrator.")
                    else:
                        student = {"reg_no": record["reg_no"], "name": record["student_name"]}
                        st.session_state.submission_verified = True
                        st.session_state.submission_student_info = student
                        st.session_state.submission_selected_programme = record["programme"]
                        st.rerun()
                except Exception as exc:
                    st.error(f"Student verification could not be completed: {exc}")
    else:
        student = st.session_state.submission_student_info
        st.markdown(
            f'<div class="verified-card">✅ Verified Student: <strong>{student["name"]}</strong> ({student["reg_no"]}) &nbsp;|&nbsp; Programme: <strong>{st.session_state.submission_selected_programme}</strong></div>',
            unsafe_allow_html=True,
        )

    if st.session_state.submission_verified:
        st.markdown("<br>", unsafe_allow_html=True)
        st.markdown(
            '<span class="step-badge-2">STEP 2 • PROJECT DETAILS & ABSTRACT UPLOAD</span>',
            unsafe_allow_html=True,
        )

        if st.session_state.submission_submitted and st.session_state.submission_receipt_data:
            r = st.session_state.submission_receipt_data
            st.balloons()
            st.success("🎉 Your project submission has been recorded successfully!")

            st.markdown(
                f'<div class="receipt-card">'
                f"<h3>📄 Official Submission Receipt</h3>"
                f"<strong>Submitted At (IST):</strong> {r['timestamp']}<br>"
                f"<strong>Programme:</strong> {r['programme']}<br>"
                f"<strong>Register Number:</strong> {r['reg_no']}<br>"
                f"<strong>Student Name:</strong> {r['name']}<br>"
                f"<strong>Project Type:</strong> {r['project_type']}<br>"
                f"<strong>Project Title:</strong> {r['project_title']}<br>"
                f"<strong>Domain:</strong> {r['domain']}<br>"
                f"<strong>Assigned Guide:</strong> {r['guide']}<br>"
                f"<strong>Guide ERP ID:</strong> {r.get('guide_erp_id', '')}<br>"
                f'<strong>Abstract PDF:</strong> <a href="{r["drive_link"]}" target="_blank">View Uploaded PDF on Google Drive ↗</a>'
                f"</div>",
                unsafe_allow_html=True,
            )

            pdf_bytes = generate_receipt_pdf(r)

            st.download_button(
                label="⬇️ Download Official Receipt (PDF)",
                data=pdf_bytes,
                file_name=f"Receipt_{r['reg_no']}.pdf",
                mime="application/pdf",
                type="primary",
            )

            # Existing student session can request a guide change without altering
            # the original submission sequence or receipt.
            st.markdown("### Request Guide Change")
            try:
                current_assignment = guide_db.student_assignment(r["reg_no"])
                if current_assignment:
                    st.caption(f"Current guide: {current_assignment['guide_name']} ({current_assignment['guide_erp']})")
                    available = guide_db.active_guides()
                    available = available[available.guide_erp != current_assignment["guide_erp"]]
                    if not available.empty:
                        target = st.selectbox(
                            "Select new target guide",
                            available.itertuples(index=False),
                            format_func=lambda x: f"{x.guide_name} ({x.guide_erp})",
                            key="submission_change_target",
                        )
                        if st.button("Submit Guide Change Request", key="submission_submit_change", type="primary"):
                            request_id = guide_db.request_guide_change(r["reg_no"], target.guide_erp)
                            st.success(f"Change request #{request_id} sent to the target guide. Your current guide remains unchanged until approval.")
                    else:
                        st.info("No other active guides are available.")
                else:
                    st.info("Your guide assignment is not available in the database. Please contact the administrator.")
            except Exception as exc:
                st.error(f"Guide-change request could not be loaded: {exc}")
        else:
            # Guide master is now read from Supabase; Google Sheets is no longer
            # used as the source of guide choices.
            guides_df = guide_db.active_guides()
            guide_map = {
                f"{row.guide_name} ({row.guide_erp})": {
                    "name": row.guide_name, "erp_id": row.guide_erp, "email": row.guide_email
                }
                for row in guides_df.itertuples(index=False)
            }

            if not guide_map:
                st.warning("No active guides are available in the database. Please contact the administrator.")
            else:
                student_reg_for_guide = (
                    st.session_state.submission_student_info.get("reg_no", "")
                    if isinstance(st.session_state.submission_student_info, dict)
                    else ""
                )
                selected_guide_label, guide_info = guide_portal.render_registration_guide_selection(
                    reg_no=student_reg_for_guide,
                    guide_map=guide_map,
                    key_prefix=f"reg_guide_{student_reg_for_guide}",
                )

                with st.form("project_submission_form"):
                    project_type = st.radio(
                        "🏷️ Project Type",
                        options=["In-House", "Internship"],
                        horizontal=True,
                    )

                    project_title = st.text_input(
                        "📌 Project Title",
                        placeholder="Enter your complete project title",
                    ).strip()

                    domain = st.text_input(
                        "💡 Project Domain",
                        placeholder="e.g., Artificial Intelligence, Cybersecurity, Cloud Computing",
                    ).strip()

                    abstract_pdf = st.file_uploader(
                        f"📎 Upload Project Abstract (PDF only, max {MAX_PDF_SIZE_MB} MB)",
                        type=["pdf"],
                    )

                    submit_btn = st.form_submit_button(
                        "🚀 Submit Project", type="primary"
                    )

                if submit_btn:
                    student = st.session_state.submission_student_info
                    guide_name_clean = guide_info["name"]
                    guide_erp_id_clean = guide_info["erp_id"]

                    is_valid_pdf, pdf_err = validate_pdf(abstract_pdf)
                    if not project_title or not domain:
                        st.error("Please fill in both Project Title and Domain.")
                    elif not is_valid_pdf:
                        st.error(pdf_err)
                    elif not is_portal_open():
                        st.error(
                            "🛑 Submissions were just closed by the coordinator. Your project was not submitted."
                        )
                    elif not guide_db.selection_window_open_now():
                        st.error("Guide selection is closed or has not started. Your project was not submitted.")
                    elif check_already_submitted(student["reg_no"]):
                        st.error(
                            "A submission already exists for your Register Number."
                        )
                    else:
                        with st.spinner(
                            "Uploading abstract PDF and saving submission..."
                        ):
                            try:
                                saved_filename = sanitize_filename(
                                    f"{prog}_{student['reg_no']}_{student['name']}.pdf"
                                )
                                drive_link = upload_pdf_to_drive(
                                    abstract_pdf, saved_filename
                                )

                                sub_ws = sheet.worksheet("Submissions")
                                existing_headers = sub_ws.row_values(1)
                                if not existing_headers:
                                    sub_ws.append_row(SUBMISSION_HEADERS)

                                row_data = [
                                    prog,
                                    student["reg_no"],
                                    student["name"],
                                    project_type,
                                    project_title,
                                    domain,
                                    guide_name_clean,
                                    guide_erp_id_clean,
                                    drive_link,
                                ]
                                # Persist the guide assignment in Supabase. If the legacy
                                # submission sheet write fails, remove this just-created
                                # assignment as a compensating action.
                                guide_db.make_initial_selection(student["reg_no"], guide_erp_id_clean)
                                try:
                                    appended = append_submission_once(student["reg_no"], row_data)
                                    if not appended:
                                        guide_db.remove_initial_selection_if_matches(student["reg_no"], guide_erp_id_clean)
                                        st.error(
                                            "A submission already exists for this Register Number. "
                                            "Your new record was not added."
                                        )
                                        st.stop()
                                except Exception:
                                    guide_db.remove_initial_selection_if_matches(student["reg_no"], guide_erp_id_clean)
                                    raise

                                # Refresh admin/dashboard caches after a successful write.
                                get_submissions_df.clear()

                                ist_now = datetime.now(
                                    timezone(timedelta(hours=5, minutes=30))
                                ).strftime("%d-%b-%Y %I:%M:%S %p IST")

                                st.session_state.submission_receipt_data = {
                                    "timestamp": ist_now,
                                    "programme": prog,
                                    "reg_no": student["reg_no"],
                                    "name": student["name"],
                                    "project_type": project_type,
                                    "project_title": project_title,
                                    "domain": domain,
                                    "guide": selected_guide_label,
                                    "guide_erp_id": guide_erp_id_clean,
                                    "drive_link": drive_link,
                                }
                                st.session_state.submission_submitted = True
                                st.rerun()
                            except Exception as e:
                                st.error(f"Submission could not be confirmed: {e}. Please wait a minute, verify with the coordinator before retrying, and do not submit repeatedly.")
