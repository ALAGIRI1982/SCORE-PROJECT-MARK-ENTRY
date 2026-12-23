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
import admin_auth
import portal_cache as pc
from portal_performance import measure
from file_contracts import submission_excel_bytes, PROGRAMME_CODES, programme_from_register, known_programme

# --- PAGE CONFIGURATION ---
# Page configuration is controlled by app.py (integrated VIT SCORE entry point).

# --- CUSTOM COLORFUL THEME & CSS ---
CSS_STYLE = (
    "<style>"
    ".stApp { background: linear-gradient(135deg, #f0f4ff 0%, #fdf2f8 50%, #f0fdf4 100%); }"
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


_admin_view = st.session_state.get("vit_active_section") == "Admin Submissions"
if _admin_view:
    admin_auth.require_admin()
sheet = init_google_sheet()

@st.cache_resource(ttl=600, max_entries=32, show_spinner=False)
def get_worksheet(title):
    return init_google_sheet().worksheet(title)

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
    sub_ws = get_worksheet("Submissions")
    records = sub_ws.get_all_records(numericise_ignore=["all"])
    df = pd.DataFrame(records)
    if not df.empty:
        df.columns = df.columns.astype(str).str.strip()
    return df


@st.cache_resource
def get_submission_guard():
    # Shared across Streamlit sessions in this app process.
    return SubmissionGuard(refresh_seconds=30, min_write_interval=1.25)


def load_registered_numbers():
    sub_ws = get_worksheet("Submissions")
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
    sub_ws = get_worksheet("Submissions")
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
        return get_worksheet("Portal_Settings")
    except gspread.WorksheetNotFound:
        ws = sheet.add_worksheet(title="Portal_Settings", rows=20, cols=4)
        ws.append_row(["Setting_Key", "Setting_Value", "Updated_By", "Updated_At"])
        ws.append_row(["PORTAL_OPEN", "TRUE", "System", ""])
        return ws


def read_portal_open():
    """Read the authoritative submission status; fail closed if unavailable."""
    try:
        ws = _get_or_create_settings_ws()
        records = ws.get_all_records()
        for row in records:
            if str(row.get("Setting_Key", "")).strip().upper() == "PORTAL_OPEN":
                val = str(row.get("Setting_Value", "TRUE")).strip().upper()
                return val not in ("FALSE", "NO", "0", "CLOSED", "STOP")
        return True
    except Exception:
        return False


@st.cache_data(ttl=15, max_entries=2)
def is_portal_open():
    """Cache status only for display, not for submission/change authorization."""
    return read_portal_open()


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
    guide_ws = get_worksheet("Guide List")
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
        prog_ws = get_worksheet(programme)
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
        prog_ws = get_worksheet("Programme")
        vals = prog_ws.col_values(1)[1:]
        programmes = list(dict.fromkeys(v.strip() for v in vals if v.strip()))
        if programmes:
            return programmes
    except Exception:
        pass
    return list(PROGRAMME_CODES)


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
    """Use the same Supabase student master as registration."""
    master = pc.active_students()
    submitted_regs = set()
    programme_by_reg = {}
    if not sub_df.empty:
        for row in sub_df.to_dict("records"):
            reg = guide_db.db.norm_reg_no(row.get("Register_Number", ""))
            if reg:
                submitted_regs.add(reg)
                programme_by_reg[reg] = str(row.get("Programme", "")).strip()
    master["Programme"] = [known_programme(reg) or p or programme_by_reg.get(reg) or "Not yet specified"
                           for reg, p in zip(master.reg_no, master.programme)]
    programmes = list(dict.fromkeys([*programmes, *PROGRAMME_CODES, *master["Programme"].unique()]))
    summary_rows, non_registered_records = [], []
    for prog in programmes:
        subset = master[master["Programme"] == prog]
        pending = subset[~subset.reg_no.isin(submitted_regs)]
        total = len(subset)
        registered = total - len(pending)
        summary_rows.append({"Programme": prog, "Total Students": total,
                             "Registered": registered, "Non-Registered": len(pending),
                             "Completion %": round(100 * registered / total, 1) if total else 0.0})
        for row in pending.itertuples():
            non_registered_records.append({"Programme": prog, "Register_Number": row.reg_no,
                                           "Student_Name": row.student_name})
    return (pd.DataFrame(summary_rows, columns=["Programme", "Total Students", "Registered", "Non-Registered", "Completion %"]),
            pd.DataFrame(non_registered_records, columns=["Programme", "Register_Number", "Student_Name"]))


# --- SESSION STATE INITIALIZATION ---
defaults = {
    "submission_verified": False,
    "submission_student_info": None,
    "submission_selected_programme": None,
    "submission_submitted": False,
    "submission_receipt_data": None,
}
for k, v in defaults.items():
    if k not in st.session_state:
        st.session_state[k] = v


# Student navigation is now exclusively handled by app.py.
if is_portal_open():
    st.success("🟢 Submissions: OPEN")
else:
    st.error("🔴 Submissions: CLOSED")

if _admin_view:
    admin_auth.require_admin()
    st.subheader("Student Submissions")
    if st.button("Refresh Data", key="adm_refresh_submissions"):
        get_worksheet.clear()
        get_submissions_df.clear()
        get_programmes.clear()
        is_portal_open.clear()
        pc.guide_change_enabled.clear()
        pc.invalidate(pc.active_students, pc.submission_assignments)
        st.session_state.pop("admin_submission_export", None)
        st.rerun()

    submissions_workspace = st.radio(
        "Submission Administration", ["Control & Export", "Registration Progress", "Guide Assignment Audit"],
        horizontal=True, key="adm_submission_workspace"
    )
    if submissions_workspace == "Control & Export":
        # Generate exactly the requested eight-column workbook only on demand.
        # Force a fresh snapshot when the admin requests one.
        if st.button("Prepare Student Submission File", key="adm_prepare_student_submissions", type="primary"):
            st.session_state.pop("admin_submission_export", None)
            try:
                with st.spinner("Preparing student submission file..."), measure("student submission export"):
                    get_submissions_df.clear()
                    st.session_state["admin_submission_export"] = submission_excel_bytes(
                        get_submissions_df(), guide_db.submission_assignments()
                    )
            except Exception as exc:
                st.error(f"Student Submission File could not be generated: {exc}")
        if st.session_state.get("admin_submission_export"):
            st.caption("Prepared snapshot — prepare again to include the latest submissions and guide changes.")
            st.download_button("Download Student Submission File (.xlsx)", data=st.session_state["admin_submission_export"],
                               file_name="Student_Submission_File.xlsx",
                               mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                               type="primary", key="adm_download_student_submissions")

        st.subheader("Portal Submission Control")
        st.caption("Controls new project submissions and initial guide assignments only.")
        portal_currently_open = is_portal_open()
        if st.button("Stop Accepting Submissions" if portal_currently_open else "Re-Open Submissions",
                     type="primary", key="adm_toggle_submissions"):
            set_portal_open(not portal_currently_open, updated_by=admin_auth.actor())
            st.rerun()

        st.divider()
        st.subheader("Guide Change Request Control")
        st.caption("Controls new guide-change requests independently of project submissions. Existing pending requests can still be decided by the target guide.")
        if st.session_state.get("adm_guide_change_status_message"):
            st.success(st.session_state.pop("adm_guide_change_status_message"))
        try:
            change_enabled = pc.guide_change_enabled()
            st.write(f"**Guide Change Requests:** {'🟢 ENABLED' if change_enabled else '🔴 DISABLED'}")
            if st.button("🔴 Disable Guide Change Requests" if change_enabled else "🟢 Enable Guide Change Requests",
                         type="primary", key="adm_toggle_guide_change"):
                # This branch is already protected by the shared admin login.
                admin_auth.require_admin()
                guide_db.set_guide_change_requests_enabled(not change_enabled, actor=admin_auth.actor())
                pc.guide_change_enabled.clear()
                st.session_state["adm_guide_change_status_message"] = (
                    "New guide-change requests disabled." if change_enabled else "New guide-change requests enabled."
                )
                st.rerun()
        except Exception as exc:
            st.error(f"Guide change control could not be loaded or saved: {exc}")

    elif submissions_workspace == "Guide Assignment Audit":
        from guide_selection_portal import render_assignment_audit
        render_assignment_audit()
    else:
        sub_df = get_submissions_df()
        if not sub_df.empty:
            sub_df = sub_df.copy()
            sub_df["Programme"] = [known_programme(reg) or prev
                                   for reg, prev in zip(sub_df["Register_Number"], sub_df["Programme"])]
        summary_df, non_reg_all_df = build_programme_analytics(get_programmes(), sub_df)
        total_students = int(summary_df["Total Students"].sum())
        total_registered = int(summary_df["Registered"].sum())
        total_non_registered = int(summary_df["Non-Registered"].sum())
        m1, m2, m3, m4 = st.columns(4)
        m1.metric("Total Students", total_students)
        m2.metric("Registered", total_registered)
        m3.metric("Non-Registered", total_non_registered)
        m4.metric("Overall Completion", f"{(100 * total_registered / total_students if total_students else 0):.1f}%")
        st.subheader("Programme-Wise Summary")
        st.dataframe(summary_df, use_container_width=True, hide_index=True)
        if not summary_df.empty:
            st.bar_chart(summary_df.set_index("Programme")[["Registered", "Non-Registered"]],
                         color=["#10b981", "#f43f5e"])
        registration_view = st.radio("Student Registration Status", ["Registered Students", "Non-Registered Students"],
                                     horizontal=True, key="adm_registration_view")
        if registration_view == "Registered Students":
            if sub_df.empty:
                st.info("No student submissions recorded yet.")
            else:
                prog_filter = st.selectbox("Filter Registered Students by Programme",
                                           ["All Programmes"] + sorted(sub_df["Programme"].astype(str).unique().tolist()),
                                           key="adm_registered_filter")
                filtered = sub_df if prog_filter == "All Programmes" else sub_df[sub_df["Programme"] == prog_filter]
                st.dataframe(filtered, use_container_width=True, hide_index=True,
                             column_config={"Abstract_Link": st.column_config.LinkColumn("Abstract PDF", display_text="Open PDF")})
        else:
            if non_reg_all_df.empty:
                st.info("No pending students in the active master.")
            else:
                prog_filter = st.selectbox("Filter Non-Registered Students by Programme",
                                           ["All Programmes"] + sorted(non_reg_all_df["Programme"].unique().tolist()),
                                           key="adm_pending_filter")
                filtered = non_reg_all_df if prog_filter == "All Programmes" else non_reg_all_df[non_reg_all_df["Programme"] == prog_filter]
                st.dataframe(filtered, use_container_width=True, hide_index=True)


# =====================================================================
# VIEW 2: STUDENT PORTAL
# =====================================================================
else:
    # The integrated app.py supplies the single, workspace-specific header.
    if not is_portal_open() and not st.session_state.submission_submitted:
        st.error(
            "🛑 **Submissions Are Currently Closed:** The project coordinator has stopped accepting project submissions. Please contact your coordinator for further details."
        )
        st.stop()

    st.markdown(
        '<span class="step-badge-1">STEP 1 • STUDENT VERIFICATION</span>',
        unsafe_allow_html=True,
    )

    if st.session_state.submission_verified and not st.session_state.submission_submitted:
        try:
            st.session_state.submission_selected_programme = programme_from_register(
                st.session_state.submission_student_info["reg_no"]
            )
        except (ValueError, KeyError, TypeError):
            st.session_state.submission_verified = False
            st.session_state.submission_student_info = None
            st.session_state.submission_selected_programme = None
            st.warning("Please verify your Register Number again.")

    if not st.session_state.submission_verified:
        with st.form("student_identity_form", clear_on_submit=False):
            reg_no = st.text_input(
                "Register Number *", placeholder="Example: 24BCA0001"
            ).strip().upper()
            st.caption("Your programme will be identified automatically from the Register Number.")
            verify_identity = st.form_submit_button("✨ Verify Identity", type="primary")
        if verify_identity:
            if not reg_no:
                st.error("Please enter your Register Number.")
            else:
                try:
                    reg_no = guide_db.db.norm_reg_no(reg_no)
                    # Validate the format and code before making any external reads.
                    programme_from_register(reg_no)
                    if check_already_submitted(reg_no):
                        st.error(f"Register Number **{reg_no}** has already submitted a project. Multiple submissions are not allowed.")
                    else:
                        record = guide_db.find_student(reg_no)
                        if not record or record.get("enrollment_status") != "ACTIVE" or not record.get("guide_selection_eligible", True):
                            st.error("Register Number was not found in the active student master or is not eligible. Please contact the administrator.")
                        else:
                            student = {"reg_no": record["reg_no"], "name": record["student_name"]}
                            derived_programme = programme_from_register(student["reg_no"])
                            st.session_state.submission_verified = True
                            st.session_state.submission_student_info = student
                            st.session_state.submission_selected_programme = derived_programme
                            st.rerun()
                except Exception as exc:
                    st.error(f"Student verification could not be completed: {exc}")
    else:
        student = st.session_state.submission_student_info
        st.markdown(
            f'<div class="verified-card">✅ Verified Student: <strong>{html.escape(student["name"])}</strong> ({html.escape(student["reg_no"])}) &nbsp;|&nbsp; Programme: <strong>{html.escape(st.session_state.submission_selected_programme)}</strong></div>',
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
            if not st.session_state.get("submission_receipt_celebrated"):
                st.balloons()
                st.session_state["submission_receipt_celebrated"] = True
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

            if not st.session_state.get("submission_receipt_pdf"):
                st.session_state["submission_receipt_pdf"] = generate_receipt_pdf(r)
            pdf_bytes = st.session_state["submission_receipt_pdf"]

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
                current_assignment = pc.student_assignment(r["reg_no"])
                if current_assignment:
                    st.caption(f"Current guide: {current_assignment['guide_name']} ({current_assignment['guide_erp']})")
                    if not pc.guide_change_enabled():
                        st.info("New guide-change requests are currently disabled by the administrator. Your current guide remains unchanged.")
                    else:
                        available = pc.active_guides()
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
                                pc.guide_requests.clear()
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
            guides_df = pc.active_guides()
            guide_map = {
                f"{row.guide_name} ({row.guide_erp})": {
                    "name": row.guide_name, "erp_id": row.guide_erp, "email": row.guide_email
                }
                for row in guides_df.itertuples(index=False)
            }

            if not guide_map:
                st.warning("No active guides are available in the database. Please contact the administrator.")
            else:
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

                    selected_guide_label = st.selectbox(
                        "👩‍🏫 Select Project Guide (Guide Name & ERP ID)",
                        list(guide_map.keys()),
                    )

                    abstract_pdf = st.file_uploader(
                        f"📎 Upload Project Abstract (PDF only, max {MAX_PDF_SIZE_MB} MB)",
                        type=["pdf"],
                    )

                    submit_btn = st.form_submit_button(
                        "🚀 Submit Project", type="primary"
                    )

                if submit_btn:
                    student = st.session_state.submission_student_info
                    prog = programme_from_register(student["reg_no"])
                    guide_info = guide_map.get(
                        selected_guide_label,
                        {"name": selected_guide_label, "erp_id": "", "email": ""},
                    )
                    guide_name_clean = guide_info["name"]
                    guide_erp_id_clean = guide_info["erp_id"]

                    is_valid_pdf, pdf_err = validate_pdf(abstract_pdf)
                    if not project_title or not domain:
                        st.error("Please fill in both Project Title and Domain.")
                    elif not is_valid_pdf:
                        st.error(pdf_err)
                    elif not read_portal_open():
                        st.error("Submissions are closed or portal status is unavailable. Your project was not submitted.")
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
                                with measure("Google Drive PDF upload"):
                                    drive_link = upload_pdf_to_drive(
                                        abstract_pdf, saved_filename
                                    )

                                sub_ws = get_worksheet("Submissions")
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
                                guide_db.make_initial_selection(student["reg_no"], guide_erp_id_clean, prog, submission_is_open=read_portal_open)
                                try:
                                    with measure("Google Sheets submission append"):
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
                                pc.invalidate_mapping(student["reg_no"], guide_erp_id_clean)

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
                                st.session_state.pop("submission_receipt_pdf", None)
                                st.session_state.submission_submitted = True
                                st.rerun()
                            except Exception as e:
                                st.error(f"Submission could not be confirmed: {e}. Please wait a minute, verify with the coordinator before retrying, and do not submit repeatedly.")
