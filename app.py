import io
import re
import time
from datetime import datetime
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
    /* Clean soft-tinted light background regardless of OS/Browser Dark Mode */
    .stApp, [data-testid="stAppViewContainer"], [data-testid="stHeader"], [data-testid="stToolbar"] {
        background: linear-gradient(180deg, #f3f0ff 0%, #f8fafc 28%, #f1f5f9 100%) !important;
        color: #0f172a !important;
    }

    /* High-contrast readable dark slate typography */
    label, p, span, div, h1, h2, h3, h4,
    [data-testid="stWidgetLabel"] p,
    [data-testid="stMarkdownContainer"] p {
        color: #0f172a !important;
    }

    /* Vibrant VIT SCORE Hero Banner */
    .banner-box {
        background: linear-gradient(120deg, #3b0764 0%, #6d28d9 52%, #1d4ed8 100%);
        padding: 22px 28px;
        border-radius: 14px;
        margin-bottom: 20px;
        border-bottom: 4px solid #f59e0b;
        box-shadow: 0 8px 20px rgba(76, 29, 149, 0.22);
    }
    .banner-box h2 {
        color: #ffffff !important;
        margin: 0 0 4px 0 !important;
        font-size: 1.65rem !important;
        font-weight: 800 !important;
        letter-spacing: 0.5px;
    }
    .banner-box p {
        color: #fde68a !important;
        margin: 0 !important;
        font-size: 0.95rem !important;
        font-weight: 600 !important;
    }

    /* Section Header Accent Cards */
    .section-card {
        background: #ffffff;
        border-left: 5px solid #6d28d9;
        padding: 12px 18px;
        border-radius: 10px;
        margin: 8px 0 14px 0;
        box-shadow: 0 2px 8px rgba(15, 23, 42, 0.06);
    }
    .section-card h3 {
        margin: 0 !important;
        color: #4c1d95 !important;
        font-size: 1.15rem !important;
        font-weight: 700 !important;
    }

    /* Total Score Pill */
    .score-pill {
        display: inline-block;
        background: linear-gradient(90deg, #ecfdf5 0%, #d1fae5 100%);
        border: 1.5px solid #10b981;
        color: #065f46 !important;
        padding: 6px 14px;
        border-radius: 999px;
        font-weight: 700;
        font-size: 0.95rem;
        margin: 4px 0 10px 0;
    }
    .score-pill span {
        color: #065f46 !important;
    }

    /* Progress Bar Card */
    .progress-banner {
        background: linear-gradient(90deg, #eff6ff 0%, #e0e7ff 100%);
        border: 1.5px solid #6366f1;
        border-radius: 10px;
        padding: 12px 18px;
        margin: 12px 0;
        font-weight: 700;
        color: #1e1b4b !important;
    }

    /* Navigation Tabs */
    [data-baseweb="tab-list"] {
        background-color: #ffffff !important;
        padding: 6px 10px;
        border-radius: 12px;
        box-shadow: 0 2px 8px rgba(15, 23, 42, 0.06);
        gap: 8px;
    }
    button[data-baseweb="tab"] {
        border-radius: 8px !important;
        padding: 8px 16px !important;
    }
    button[data-baseweb="tab"] p {
        color: #334155 !important;
        font-weight: 600 !important;
    }
    button[data-baseweb="tab"][aria-selected="true"] {
        background: linear-gradient(90deg, #ede9fe 0%, #dbeafe 100%) !important;
    }
    button[data-baseweb="tab"][aria-selected="true"] p {
        color: #4c1d95 !important;
        font-weight: 800 !important;
    }

    /* Inputs & Number Boxes */
    input, textarea, select, [data-baseweb="input"] input, [data-baseweb="select"] div {
        background-color: #ffffff !important;
        color: #0f172a !important;
        border-color: #cbd5e1 !important;
    }
    [data-baseweb="input"]:focus-within {
        border-color: #6d28d9 !important;
        box-shadow: 0 0 0 2px rgba(109, 40, 217, 0.2) !important;
    }

    /* Student Expanders */
    [data-testid="stExpander"] {
        background-color: #ffffff !important;
        border: 1.5px solid #ddd6fe !important;
        border-radius: 12px !important;
        box-shadow: 0 2px 8px rgba(109, 40, 217, 0.06) !important;
        margin-bottom: 10px !important;
    }
    [data-testid="stExpander"] summary {
        background: linear-gradient(90deg, #faf5ff 0%, #f8fafc 100%) !important;
        border-radius: 10px !important;
        font-weight: 700 !important;
    }

    /* File Uploader Dropzone */
    [data-testid="stFileUploaderDropzone"] {
        background: linear-gradient(180deg, #faf5ff 0%, #ffffff 100%) !important;
        border: 2px dashed #8b5cf6 !important;
        border-radius: 12px !important;
    }

    /* Secondary Buttons (Save Student, Refresh, Downloads) */
    [data-testid="stFileUploaderDropzone"] button,
    button[kind="secondary"],
    [data-testid="stDownloadButton"] button {
        background: linear-gradient(90deg, #eff6ff 0%, #e0e7ff 100%) !important;
        color: #1e3a8a !important;
        border: 1.5px solid #93c5fd !important;
        border-radius: 8px !important;
        font-weight: 700 !important;
    }
    [data-testid="stDownloadButton"] button p,
    button[kind="secondary"] p {
        color: #1e3a8a !important;
    }
    button[kind="secondary"]:hover,
    [data-testid="stDownloadButton"] button:hover {
        background: linear-gradient(90deg, #dbeafe 0%, #c7d2fe 100%) !important;
        border-color: #3b82f6 !important;
    }

    /* Primary Action Buttons (Load Panel, Final Submit, Parse & Save) */
    button[kind="primary"] {
        background: linear-gradient(90deg, #b91c1c 0%, #dc2626 100%) !important;
        color: #ffffff !important;
        border: none !important;
        border-radius: 8px !important;
        font-weight: 700 !important;
        box-shadow: 0 4px 10px rgba(185, 28, 28, 0.25) !important;
    }
    button[kind="primary"] p, button[kind="primary"] span, button[kind="primary"] div {
        color: #ffffff !important;
    }
    button[kind="primary"]:hover {
        background: linear-gradient(90deg, #991b1b 0%, #b91c1c 100%) !important;
    }
    </style>
    """,
    unsafe_allow_html=True,
)

# ---------------------------------------------------------
# 2. GOOGLE SHEETS CONNECTION, RETRY & CACHING HELPERS
# ---------------------------------------------------------
SCOPES = [
    "https://www.googleapis.com/auth/spreadsheets",
    "https://www.googleapis.com/auth/drive",
]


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
            ws.append_row(headers, value_input_option="RAW")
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
    """Caches Panels, Students, and Criteria for 5 minutes to prevent 429 quota limits."""
    return _fetch_sheet_raw(title, list(default_cols))


@st.cache_data(ttl=30, show_spinner=False)
def read_live_sheet(title, default_cols):
    """Caches Marks_Store and Submitted_Marks for 30s; cleared immediately on every save."""
    return _fetch_sheet_raw(title, list(default_cols))


def overwrite_sheet_df(spreadsheet, title, df):
    headers = list(df.columns)
    ws = get_or_create_worksheet(spreadsheet, title, headers)

    def _op():
        ws.clear()
        rows = [headers] + df.fillna("").astype(str).values.tolist()
        ws.update(values=rows, range_name="A1", value_input_option="RAW")

    run_with_retry(_op)
    st.cache_data.clear()


# ---------------------------------------------------------
# 3. NORMALIZATION, SCHEDULE PDF & CRITERIA PARSERS
# ---------------------------------------------------------
def extract_username(email_or_text):
    text = str(email_or_text).lstrip("'").strip().lower()
    m = re.search(r"([a-z0-9._-]+)@vit\.ac\.in", text)
    if m:
        return m.group(1)
    return re.sub(r"[^a-z0-9._-]", "", text.split("@")[0])


def norm_panel(val):
    """Normalizes \"'1\", '1', '1.0', '01', 'P1', 'P01', 'PANEL-1', 'Panel 1' -> '1'."""
    s = str(val).lstrip("'").strip().upper()
    s = re.sub(r"\.0+$", "", s)
    s = re.sub(r"[^A-Z0-9]", "", s)
    s = re.sub(r"^PANEL", "", s)
    s = re.sub(r"^P0*", "", s)
    return s.lstrip("0") or "0"


IGNORED_PANEL_TOKENS = {
    "IN",
    "IN-CHARGE",
    "INCHARGE",
    "MEMBERS",
    "DETAILS",
    "NO",
    "NUMBER",
}


def parse_schedule_pdf(pdf_bytes):
    panels_dict = {}
    students_rows = []
    current_panel = "1"
    current_incharge_name = ""
    current_incharge_user = ""
    current_venue = ""
    current_slot = ""

    reg_pattern = re.compile(r"\b(2[0-9][A-Z]{2,4}[0-9]{4})\b", re.IGNORECASE)
    email_pattern = re.compile(r"([a-zA-Z0-9._-]+@vit\.ac\.in)", re.IGNORECASE)
    panel_pattern = re.compile(r"Panel\s*(?:No\.?|Number|:|-)?\s*([A-Za-z0-9_-]+)", re.IGNORECASE)

    with pdfplumber.open(io.BytesIO(pdf_bytes)) as pdf:
        for page in pdf.pages:
            page_text = page.extract_text() or ""
            for line in page_text.splitlines():
                pm = panel_pattern.search(line)
                if pm:
                    cand = pm.group(1).strip().upper()
                    if cand not in IGNORED_PANEL_TOKENS:
                        current_panel = norm_panel(cand)
                em = email_pattern.search(line)
                if em:
                    current_incharge_user = extract_username(em.group(1))
                    if current_panel not in panels_dict:
                        panels_dict[current_panel] = {
                            "Panel_No": current_panel,
                            "Incharge_Name": line.replace(em.group(1), "").strip(" :-|"),
                            "Incharge_Username": current_incharge_user,
                            "Venue": current_venue,
                            "Slot": current_slot,
                        }
                    elif not panels_dict[current_panel]["Incharge_Username"]:
                        panels_dict[current_panel]["Incharge_Username"] = current_incharge_user

            tables = page.extract_tables() or []
            for table in tables:
                for row in table:
                    cells = [re.sub(r"\s+", " ", str(c or "")).strip() for c in row]
                    joined = " | ".join(cells)

                    pm = panel_pattern.search(joined)
                    if pm and not reg_pattern.search(joined):
                        cand = pm.group(1).strip().upper()
                        if cand not in IGNORED_PANEL_TOKENS:
                            current_panel = norm_panel(cand)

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
                        row_pm = panel_pattern.search(joined)
                        if row_pm:
                            cand = row_pm.group(1).strip().upper()
                            row_panel = (
                                norm_panel(cand)
                                if cand not in IGNORED_PANEL_TOKENS
                                else current_panel
                            )
                        else:
                            row_panel = current_panel

                        if row_panel not in panels_dict:
                            panels_dict[row_panel] = {
                                "Panel_No": row_panel,
                                "Incharge_Name": current_incharge_name,
                                "Incharge_Username": current_incharge_user,
                                "Venue": current_venue,
                                "Slot": current_slot,
                            }

                        non_reg_cells = [
                            c for c in cells
                            if c and reg_no not in c.upper() and not c.isdigit() and "@vit.ac.in" not in c.lower()
                        ]
                        student_name = non_reg_cells[0] if len(non_reg_cells) >= 1 else ""
                        project_title = non_reg_cells[1] if len(non_reg_cells) >= 2 else ""
                        guide_name = non_reg_cells[2] if len(non_reg_cells) >= 3 else ""

                        students_rows.append(
                            {
                                "Panel_No": row_panel,
                                "Reg_No": reg_no,
                                "Student_Name": student_name,
                                "Project_Title": project_title,
                                "Guide_Name": guide_name,
                            }
                        )

    panels_df = pd.DataFrame(list(panels_dict.values()))
    if panels_df.empty:
        panels_df = pd.DataFrame(
            columns=["Panel_No", "Incharge_Name", "Incharge_Username", "Venue", "Slot"]
        )

    students_df = pd.DataFrame(students_rows).drop_duplicates(subset=["Reg_No"])
    if students_df.empty:
        students_df = pd.DataFrame(
            columns=["Panel_No", "Reg_No", "Student_Name", "Project_Title", "Guide_Name"]
        )

    return panels_df, students_df


def parse_criteria_file(uploaded_file):
    name = uploaded_file.name.lower()
    if name.endswith(".csv"):
        raw = pd.read_csv(uploaded_file)
    else:
        raw = pd.read_excel(uploaded_file)

    raw.columns = [str(c).strip() for c in raw.columns]
    crit_col = raw.columns[0]
    max_col = raw.columns[1] if len(raw.columns) > 1 else None

    rows = []
    for idx, r in raw.iterrows():
        cname = str(r[crit_col]).strip()
        if not cname or cname.lower() in {"nan", "total"}:
            continue
        try:
            mval = float(r[max_col]) if max_col is not None else 10.0
        except Exception:
            mval = 10.0
        rows.append(
            {
                "Criterion_ID": f"C{idx + 1}",
                "Criterion_Name": cname,
                "Max_Marks": mval,
            }
        )
    return pd.DataFrame(rows)


# ---------------------------------------------------------
# 4. HEADER BANNER & TABS
# ---------------------------------------------------------
st.markdown(
    """
    <div class="banner-box">
        <h2>🎓 VIT SCORE — PROJECT REVIEW EVALUATION PORTAL</h2>
        <p>School of Computer Science and Engineering &amp; Information Systems • Automated Panel Mark Submission</p>
    </div>
    """,
    unsafe_allow_html=True,
)

tab_panel, tab_admin = st.tabs(
    ["🧑‍🏫 Panel In-charge Mark Entry", "🔐 Admin Setup & Master Export"]
)

# ---------------------------------------------------------
# 5. TAB 1: PANEL IN-CHARGE MARK ENTRY
# ---------------------------------------------------------
with tab_panel:
    st.markdown(
        '<div class="section-card"><h3>🔑 Panel In-charge Authentication</h3></div>',
        unsafe_allow_html=True,
    )
    col1, col2, col3 = st.columns([2, 2, 1])
    with col1:
        panel_input = st.text_input("Panel Number (e.g., P1 or 1)", key="panel_no_input").strip().upper()
    with col2:
        user_input = st.text_input(
            "VIT Email Username (part before @vit.ac.in)", key="faculty_user_input"
        ).strip().lower()
    with col3:
        st.write("")
        st.write("")
        load_panel_btn = st.button("🚀 Load Panel", type="primary", use_container_width=True)

    if load_panel_btn:
        st.session_state["active_panel"] = panel_input
        st.session_state["active_user"] = extract_username(user_input)

    active_panel = st.session_state.get("active_panel", "")
    active_user = st.session_state.get("active_user", "")

    if active_panel and active_user:
        try:
            ss = get_spreadsheet()
            panels_df = read_static_sheet(
                "Panels", ("Panel_No", "Incharge_Name", "Incharge_Username", "Venue", "Slot")
            )
            if panels_df.empty:
                st.error("No panels found in Google Sheets. Please ask Admin to upload the Panel Schedule PDF.")
                st.stop()

            students_df = read_static_sheet(
                "Students", ("Panel_No", "Reg_No", "Student_Name", "Project_Title", "Guide_Name")
            )
            criteria_df = read_static_sheet(
                "Criteria", ("Criterion_ID", "Criterion_Name", "Max_Marks")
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
                st.error(
                    "Invalid Panel Number or VIT Username. Please verify your assigned Panel Number and @vit.ac.in username."
                )
            else:
                official_panel_no = norm_panel(matched_panel.iloc[0]["Panel_No"])
                incharge_name = str(matched_panel.iloc[0]["Incharge_Name"]).strip()
                st.success(
                    f"✅ Authenticated: Panel **{official_panel_no}** | In-charge: **{incharge_name or active_user}**"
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
                    crit_cols = [
                        f"{r['Criterion_Name']} (Max {r['Max_Marks']})"
                        for _, r in criteria_df.iterrows()
                    ]
                    base_cols = tuple(
                        [
                            "Panel_No",
                            "Reg_No",
                            "Student_Name",
                            "Status",
                            *crit_cols,
                            "Total_Marks",
                            "Remarks",
                            "Updated_By",
                            "Updated_At",
                        ]
                    )
                    marks_df = read_live_sheet("Marks_Store", base_cols)

                    st.markdown(
                        '<div class="section-card"><h3>📝 Student Evaluation Entry</h3></div>',
                        unsafe_allow_html=True,
                    )
                    st.caption(
                        "Enter numeric marks per criterion (Tab moves left-to-right across A → B → C → D → E), or mark a student Absent (AB). Save each student individually, then click Final Submit at the bottom."
                    )

                    saved_count = 0
                    crit_records = criteria_df.to_dict("records")
                    num_cols = min(4, max(1, len(crit_records)))
                    max_possible = sum(float(c["Max_Marks"]) for c in crit_records)

                    for idx, stu in panel_students.iterrows():
                        reg_no = str(stu["Reg_No"]).strip()
                        stu_name = str(stu["Student_Name"]).strip()
                        proj_title = str(stu["Project_Title"]).strip()

                        existing = marks_df[marks_df["Reg_No"].astype(str).str.strip() == reg_no]
                        prev_row = existing.iloc[0].to_dict() if not existing.empty else {}
                        if prev_row:
                            saved_count += 1

                        with st.expander(
                            f"{'✅' if prev_row else '⏳'} {reg_no} — {stu_name} | {proj_title[:65]}",
                            expanded=not bool(prev_row),
                        ):
                            is_absent = st.checkbox(
                                "Mark Student Absent (AB)",
                                value=(str(prev_row.get("Status", "")).upper() == "AB"),
                                key=f"ab_{reg_no}",
                                disabled=is_locked,
                            )

                            entered_scores = {}
                            total_val = 0.0

                            # Render row-by-row so pressing Tab flows left-to-right (A -> B -> C -> D -> E)
                            for row_start in range(0, len(crit_records), num_cols):
                                row_items = crit_records[row_start : row_start + num_cols]
                                cols = st.columns(num_cols)
                                for col_idx, crow in enumerate(row_items):
                                    c_idx = row_start + col_idx
                                    cname = f"{crow['Criterion_Name']} (Max {crow['Max_Marks']})"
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
                                            key=f"m_{reg_no}_{c_idx}",
                                            disabled=is_locked or is_absent,
                                        )
                                    entered_scores[cname] = "AB" if is_absent else val
                                    if not is_absent:
                                        total_val += val

                            remarks = st.text_input(
                                "Panel Remarks (Optional)",
                                value=str(prev_row.get("Remarks", "")),
                                key=f"rem_{reg_no}",
                                disabled=is_locked,
                            )

                            score_text = "AB (Absent)" if is_absent else f"{total_val:.1f} / {max_possible:.1f}"
                            st.markdown(
                                f'<div class="score-pill">🎯 Total Score: <span>{score_text}</span></div>',
                                unsafe_allow_html=True,
                            )

                            if not is_locked:
                                if st.button(f"💾 Save Marks for {reg_no}", key=f"save_{reg_no}"):
                                    fresh_marks = _fetch_sheet_raw("Marks_Store", list(base_cols))
                                    fresh_marks = fresh_marks[
                                        fresh_marks["Reg_No"].astype(str).str.strip() != reg_no
                                    ]
                                    new_record = {
                                        "Panel_No": official_panel_no,
                                        "Reg_No": reg_no,
                                        "Student_Name": stu_name,
                                        "Status": "AB" if is_absent else "PRESENT",
                                        **entered_scores,
                                        "Total_Marks": "AB" if is_absent else round(total_val, 2),
                                        "Remarks": remarks,
                                        "Updated_By": active_user,
                                        "Updated_At": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
                                    }
                                    updated_df = pd.concat(
                                        [fresh_marks, pd.DataFrame([new_record])], ignore_index=True
                                    )
                                    overwrite_sheet_df(ss, "Marks_Store", updated_df)
                                    st.success(f"Saved marks for {reg_no} ({stu_name}).")
                                    st.rerun()

                    st.markdown(
                        f'<div class="progress-banner">📊 Evaluation Progress: {saved_count} / {len(panel_students)} students saved for Panel {official_panel_no}</div>',
                        unsafe_allow_html=True,
                    )

                    if not is_locked:
                        if st.button(
                            "✅ Final Submit & Lock Panel Marks",
                            type="primary",
                            disabled=(saved_count < len(panel_students)),
                        ):
                            fresh_sub = _fetch_sheet_raw(
                                "Submitted_Marks",
                                ["Panel_No", "Submitted_By", "Submitted_At", "Status"],
                            )
                            new_sub = pd.DataFrame(
                                [
                                    {
                                        "Panel_No": official_panel_no,
                                        "Submitted_By": active_user,
                                        "Submitted_At": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
                                        "Status": "SUBMITTED",
                                    }
                                ]
                            )
                            overwrite_sheet_df(
                                ss,
                                "Submitted_Marks",
                                pd.concat([fresh_sub, new_sub], ignore_index=True),
                            )
                            st.success(
                                f"Panel {official_panel_no} marks locked and submitted to Admin!"
                            )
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
                if (
                    admin_u == st.secrets.get("ADMIN_USER", "admin")
                    and admin_p == st.secrets.get("ADMIN_PASS", "score2026")
                ):
                    st.session_state["admin_logged_in"] = True
                    st.rerun()
                else:
                    st.error("Invalid Admin credentials.")
    else:
        try:
            ss = get_spreadsheet()
            st.success("✅ Admin authenticated and connected to Google Sheets.")

            u_col1, u_col2 = st.columns(2)
            with u_col1:
                pdf_file = st.file_uploader("1. Upload Panel Schedule PDF", type=["pdf"])
            with u_col2:
                crit_file = st.file_uploader(
                    "2. Upload Evaluation Criteria (Excel/CSV)", type=["xlsx", "xls", "csv"]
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
                with st.spinner("Clearing all Google Sheet tabs..."):
                    for tname in ["Panels", "Students", "Criteria", "Marks_Store", "Submitted_Marks"]:
                        try:
                            ws = ss.worksheet(tname)
                            run_with_retry(ws.clear)
                        except WorksheetNotFound:
                            pass
                    st.cache_data.clear()
                st.success("All tabs cleared! Upload your Schedule PDF and Criteria file above.")
                st.rerun()

            if save_btn:
                if pdf_file is None or crit_file is None:
                    st.warning("Please upload both the Panel Schedule PDF and Evaluation Criteria file.")
                else:
                    with st.spinner("Parsing files and overwriting Google Sheets..."):
                        panels_df, students_df = parse_schedule_pdf(pdf_file.read())
                        criteria_df = parse_criteria_file(crit_file)

                        overwrite_sheet_df(ss, "Panels", panels_df)
                        overwrite_sheet_df(ss, "Students", students_df)
                        overwrite_sheet_df(ss, "Criteria", criteria_df)

                        crit_cols = [
                            f"{r['Criterion_Name']} (Max {r['Max_Marks']})"
                            for _, r in criteria_df.iterrows()
                        ]
                        marks_headers = [
                            "Panel_No",
                            "Reg_No",
                            "Student_Name",
                            "Status",
                            *crit_cols,
                            "Total_Marks",
                            "Remarks",
                            "Updated_By",
                            "Updated_At",
                        ]
                        get_or_create_worksheet(ss, "Marks_Store", marks_headers)
                        get_or_create_worksheet(
                            ss,
                            "Submitted_Marks",
                            ["Panel_No", "Submitted_By", "Submitted_At", "Status"],
                        )

                    st.success(
                        f"Saved {len(panels_df)} Panels, {len(students_df)} Students, and {len(criteria_df)} Criteria to Google Sheets!"
                    )

            st.markdown(
                '<div class="section-card"><h3>📊 Master Exports &amp; Panel Control</h3></div>',
                unsafe_allow_html=True,
            )

            panels_df = read_static_sheet(
                "Panels", ("Panel_No", "Incharge_Name", "Incharge_Username", "Venue", "Slot")
            )
            submitted_df = read_live_sheet(
                "Submitted_Marks", ("Panel_No", "Submitted_By", "Submitted_At", "Status")
            )
            marks_df = read_live_sheet(
                "Marks_Store", ("Panel_No", "Reg_No", "Student_Name", "Total_Marks")
            )

            submitted_norms = set(submitted_df["Panel_No"].apply(norm_panel).tolist())
            pending_df = panels_df[
                ~panels_df["Panel_No"].apply(norm_panel).isin(submitted_norms)
            ]

            e_col1, e_col2, e_col3 = st.columns(3)
            with e_col1:
                excel_buf = io.BytesIO()
                with pd.ExcelWriter(excel_buf, engine="openpyxl") as writer:
                    marks_df.to_excel(writer, index=False, sheet_name="Master_Marks")
                    submitted_df.to_excel(writer, index=False, sheet_name="Submitted_Panels")
                    pending_df.to_excel(writer, index=False, sheet_name="Pending_Panels")
                st.download_button(
                    label=f"📥 Export Master Marks ({len(submitted_norms)} Submitted)",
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

            if not panels_df.empty:
                st.markdown("#### Panel Submission Overview")
                overview = panels_df[["Panel_No", "Incharge_Name", "Incharge_Username"]].copy()
                overview["Panel_No"] = overview["Panel_No"].apply(norm_panel)
                overview["Submission_Status"] = overview["Panel_No"].apply(
                    lambda p: "✅ SUBMITTED" if norm_panel(p) in submitted_norms else "⏳ PENDING"
                )
                st.dataframe(overview, use_container_width=True, hide_index=True)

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
                        remaining = submitted_df[
                            submitted_df["Panel_No"].apply(norm_panel) != norm_panel(panel_to_unlock)
                        ]
                        overwrite_sheet_df(ss, "Submitted_Marks", remaining)
                        st.success(f"Panel {panel_to_unlock} unlocked.")
                        st.rerun()

        except Exception as e:
            st.error(f"Google Sheets connection error: {e}")
