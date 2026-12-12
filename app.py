from datetime import datetime
import io
import re
import time
import gspread
from google.oauth2.service_account import Credentials
import pandas as pd
import pdfplumber
import streamlit as st

st.set_page_config(
    page_title="VIT SCORE — Review Evaluation Portal",
    page_icon="🎓",
    layout="wide",
)

# =====================================================================
# 1. CUSTOM THEME & STYLING
# =====================================================================
st.markdown(
    """
    <style>
    .stApp { background-color: #130f26; color: #ffffff; }
    .main-banner {
        background: linear-gradient(90deg, #7b2cbf, #5a189a);
        padding: 14px 20px;
        border-radius: 10px;
        color: #ffffff;
        font-size: 20px;
        font-weight: 700;
        margin-bottom: 14px;
    }
    .info-card {
        background-color: #1f193b;
        border: 1px solid #5b4d91;
        border-radius: 10px;
        padding: 14px 18px;
        margin-bottom: 12px;
    }
    .domain-badge {
        display: flex;
        align-items: center;
        justify-content: center;
        background-color: #1f193b;
        border: 1px solid #9b5de5;
        border-radius: 8px;
        color: #00f5d4;
        font-weight: 700;
        height: 40px;
        margin-top: 28px;
        padding: 0 10px;
    }
    .gold-label { color: #fee440; font-size: 11px; font-weight: 700; letter-spacing: 0.5px; }
    .cyan-val { color: #00f5d4; font-size: 16px; font-weight: 700; }
    .white-val { color: #ffffff; font-size: 16px; font-weight: 700; }
    </style>
    """,
    unsafe_allow_html=True,
)


# =====================================================================
# 2. GOOGLE SHEETS CONNECTION & WORKSHEET HELPERS
# =====================================================================

WORKSHEET_HEADERS = {
    "Panels": ["panel_no", "venue", "exam_date", "exam_time", "examiner", "incharge_name", "incharge_email", "submitted"],
    "Students": ["panel_no", "reg_no", "programme", "student_name", "project_title", "domain", "guide_name"],
    "Criteria": ["criterion_name", "max_marks"],
    "Marks_Store": ["panel_no", "reg_no", "criterion_name", "score"],
    "Submitted_Marks": [],
}


@st.cache_resource
def get_gsheet_client():
    scopes = [
        "https://www.googleapis.com/auth/spreadsheets",
        "https://www.googleapis.com/auth/drive",
    ]
    creds_dict = dict(st.secrets["gcp_service_account"])
    creds = Credentials.from_service_account_info(creds_dict, scopes=scopes)
    return gspread.authorize(creds)


def get_spreadsheet():
    client = get_gsheet_client()
    return client.open_by_key(st.secrets["GOOGLE_SHEET_ID"])


def ensure_worksheets(sh):
    existing = {ws.title: ws for ws in sh.worksheets()}
    for title, headers in WORKSHEET_HEADERS.items():
        if title not in existing:
            ws = sh.add_worksheet(title=title, rows=1000, cols=25)
            if headers:
                ws.update([headers])
            existing[title] = ws
    return existing


@st.cache_data(ttl=12)
def read_sheet_df(tab_name: str) -> pd.DataFrame:
    sh = get_spreadsheet()
    ws_map = ensure_worksheets(sh)
    ws = ws_map[tab_name]
    values = ws.get_all_values()
    if not values or len(values) < 2:
        cols = WORKSHEET_HEADERS.get(tab_name, [])
        return pd.DataFrame(columns=cols)
    df = pd.DataFrame(values[1:], columns=values[0])
    return df


def write_sheet_df(tab_name: str, df: pd.DataFrame):
    sh = get_spreadsheet()
    ws_map = ensure_worksheets(sh)
    ws = ws_map[tab_name]
    ws.clear()
    if df.empty:
        headers = WORKSHEET_HEADERS.get(tab_name, [])
        if headers:
            ws.update([headers])
    else:
        clean_df = df.fillna("").astype(str)
        ws.update([clean_df.columns.tolist()] + clean_df.values.tolist())
    read_sheet_df.clear()


def format_score_display(val) -> str:
    if val is None or str(val).strip() == "":
        return ""
    s = str(val).strip()
    if s.upper() == "AB":
        return "AB"
    try:
        num = float(s)
        return str(int(num)) if num.is_integer() else str(num)
    except ValueError:
        return s


# =====================================================================
# 3. PDF & CRITERIA PARSERS (REUSED FROM DESKTOP APP)
# =====================================================================

def parse_panel_schedule_pdf(pdf_file) -> tuple[pd.DataFrame, pd.DataFrame]:
    panels_data = []
    students_data = []

    with pdfplumber.open(pdf_file) as pdf:
        for page in pdf.pages:
            text = page.extract_text() or ""

            m_panel = re.search(r"PANEL\s+(\d+)", text, re.IGNORECASE)
            if not m_panel:
                continue
            panel_no = int(m_panel.group(1))

            m_dtv = re.search(r"DATE:\s*(.*?)\s*\|\s*TIME:\s*(.*?)\s*\|\s*VENUE:\s*(.*)", text)
            exam_date = m_dtv.group(1).strip() if m_dtv else ""
            exam_time = m_dtv.group(2).strip() if m_dtv else ""
            venue = m_dtv.group(3).strip() if m_dtv else ""

            m_exam = re.search(r"(?:Internal|External)\s+Examiner:\s*(.*)", text)
            examiner = m_exam.group(1).strip() if m_exam else ""

            m_pi = re.search(r"Panel In-charge:\s*(.*?)\s*\(.*?Mail:\s*([^\s\)]+)", text, re.DOTALL)
            incharge_name = m_pi.group(1).strip() if m_pi else ""
            incharge_email = m_pi.group(2).strip().lower() if m_pi else ""

            panels_data.append({
                "panel_no": panel_no,
                "venue": venue,
                "exam_date": exam_date,
                "exam_time": exam_time,
                "examiner": examiner,
                "incharge_name": incharge_name,
                "incharge_email": incharge_email,
                "submitted": 0,
            })

            tables = page.extract_tables()
            for tbl in tables:
                if not tbl or len(tbl) < 2:
                    continue
                header_joined = " ".join(str(c or "") for c in tbl[0]).upper()
                if "REGISTER" in header_joined and "STUDENT" in header_joined:
                    for row in tbl[1:]:
                        cells = [re.sub(r"\s+", " ", str(c or "")).strip() for c in row]
                        if len(cells) < 5 or not cells[0]:
                            continue
                        m_reg = re.match(r"^([A-Z0-9]+)\s*(?:\(([^)]+)\))?$", cells[0])
                        reg_no = m_reg.group(1) if m_reg else cells[0]
                        prog = m_reg.group(2) if (m_reg and m_reg.group(2)) else ""

                        students_data.append({
                            "panel_no": panel_no,
                            "reg_no": reg_no,
                            "programme": prog,
                            "student_name": cells[1],
                            "project_title": cells[2],
                            "domain": cells[3],
                            "guide_name": cells[4],
                        })

    if not panels_data:
        raise ValueError("No valid panels found in the uploaded PDF file.")
    return pd.DataFrame(panels_data), pd.DataFrame(students_data)


def load_criteria_file(uploaded_file) -> pd.DataFrame:
    if uploaded_file.name.lower().endswith(".csv"):
        df = pd.read_csv(uploaded_file)
    else:
        df = pd.read_excel(uploaded_file)

    df = df.dropna(how="all").reset_index(drop=True)
    df.columns = [str(c).strip() for c in df.columns]

    crit_col = next(
        (c for c in df.columns if "crit" in c.lower() or "comp" in c.lower() or "param" in c.lower()),
        df.columns[0],
    )
    mark_col = next(
        (c for c in df.columns if "mark" in c.lower() or "max" in c.lower() or "weight" in c.lower()),
        df.columns[-1],
    )

    out = pd.DataFrame({
        "criterion_name": df[crit_col].astype(str).str.strip(),
        "max_marks": pd.to_numeric(df[mark_col], errors="coerce").fillna(10.0),
    })
    out = out[out["criterion_name"] != ""].reset_index(drop=True)
    if out.empty:
        raise ValueError("No evaluation criteria rows found in the uploaded file.")
    return out


# =====================================================================
# 4. MASTER SHEET BUILDER (ONLY SUBMITTED PANELS, VALID MARKS OR 'AB')
# =====================================================================

def build_submitted_master_df(
    panels_df: pd.DataFrame,
    students_df: pd.DataFrame,
    crit_df: pd.DataFrame,
    marks_df: pd.DataFrame,
) -> pd.DataFrame:
    if panels_df.empty or students_df.empty or crit_df.empty:
        return pd.DataFrame()

    submitted_panels = panels_df[panels_df["submitted"].astype(str) == "1"].copy()
    if submitted_panels.empty:
        return pd.DataFrame()

    students_df = students_df.copy()
    students_df["panel_no_str"] = students_df["panel_no"].astype(str).str.strip()
    submitted_panels["panel_no_str"] = submitted_panels["panel_no"].astype(str).str.strip()

    merged = students_df.merge(
        submitted_panels[["panel_no_str", "venue", "incharge_name"]],
        on="panel_no_str",
        how="inner",
    )

    crit_list = [
        (str(r["criterion_name"]).strip(), float(r["max_marks"]))
        for _, r in crit_df.iterrows()
    ]
    total_max = sum(c[1] for c in crit_list)
    tmax_disp = int(total_max) if float(total_max).is_integer() else total_max

    score_lookup = {}
    if not marks_df.empty:
        for _, m in marks_df.iterrows():
            key = (str(m["panel_no"]).strip(), str(m["reg_no"]).strip(), str(m["criterion_name"]).strip())
            score_lookup[key] = str(m["score"]).strip()

    out_rows = []
    for _, s in merged.iterrows():
        p_str = str(s["panel_no"]).strip()
        reg_str = str(s["reg_no"]).strip()
        row = {
            "Panel No": int(p_str) if p_str.isdigit() else p_str,
            "Venue": s["venue"],
            "Panel In-charge": s["incharge_name"],
            "Status": "Submitted",
            "Register No": reg_str,
            "Programme": s["programme"],
            "Student Name": s["student_name"],
            "Project Title": s["project_title"],
            "Domain": s["domain"],
            "Guide Name": s["guide_name"],
        }

        numeric_scores = []
        is_complete = True
        has_ab = False

        for cname, cmax in crit_list:
            cmax_disp = int(cmax) if float(cmax).is_integer() else cmax
            raw_val = score_lookup.get((p_str, reg_str, cname), "")
            if raw_val == "":
                is_complete = False
                break
            elif raw_val.upper() == "AB":
                row[f"{cname} ({cmax_disp} Marks)"] = "AB"
                has_ab = True
            else:
                num = float(raw_val)
                row[f"{cname} ({cmax_disp} Marks)"] = int(num) if num.is_integer() else num
                numeric_scores.append(num)

        if not is_complete:
            continue

        if has_ab and not numeric_scores:
            row[f"Total ({tmax_disp} Marks)"] = "AB"
        else:
            tot = round(sum(numeric_scores), 2)
            row[f"Total ({tmax_disp} Marks)"] = int(tot) if tot.is_integer() else tot

        out_rows.append(row)

    return pd.DataFrame(out_rows)


def sync_submitted_master_sheet():
    panels_df = read_sheet_df("Panels")
    students_df = read_sheet_df("Students")
    crit_df = read_sheet_df("Criteria")
    marks_df = read_sheet_df("Marks_Store")
    master_df = build_submitted_master_df(panels_df, students_df, crit_df, marks_df)
    write_sheet_df("Submitted_Marks", master_df)
    return len(master_df)


def to_excel_bytes(df: pd.DataFrame) -> bytes:
    buf = io.BytesIO()
    with pd.ExcelWriter(buf, engine="openpyxl") as writer:
        df.to_excel(writer, index=False)
    return buf.getvalue()


# =====================================================================
# 5. STREAMLIT UI & APPLICATION LOGIC
# =====================================================================

st.markdown(
    '<div class="main-banner">🎓 VIT SCORE — PROJECT REVIEW EVALUATION PORTAL</div>',
    unsafe_allow_html=True,
)

if "verified_panel" not in st.session_state:
    st.session_state.verified_panel = None
if "student_idx" not in st.session_state:
    st.session_state.student_idx = 0
if "admin_auth" not in st.session_state:
    st.session_state.admin_auth = False

tab_faculty, tab_admin = st.tabs(["👩‍🏫 Panel In-charge Mark Entry", "🔐 Admin Setup & Master Export"])

# ---------------------------------------------------------------------
# TAB 1: PANEL IN-CHARGE MARK ENTRY
# ---------------------------------------------------------------------
with tab_faculty:
    st.markdown("##### STEP 1: VERIFY PANEL ACCESS")
    c_pno, c_user, c_dom, c_btn = st.columns([1.2, 2.3, 1.1, 1.8])
    with c_pno:
        panel_input = st.text_input("Panel Number", placeholder="e.g. 1")
    with c_user:
        username_input = st.text_input("Panel In-charge Username", placeholder="e.g. sivaranjini.n")
    with c_dom:
        st.markdown('<div class="domain-badge">@vit.ac.in</div>', unsafe_allow_html=True)
    with c_btn:
        st.markdown("<div style='height: 28px;'></div>", unsafe_allow_html=True)
        verify_clicked = st.button("🔓 Verify & Load Students", type="primary", use_container_width=True)

    if verify_clicked:
        if not panel_input.strip().isdigit():
            st.warning("Please enter a valid numeric Panel Number (e.g., 1).")
        elif not username_input.strip():
            st.warning("Please enter the Panel In-charge username.")
        else:
            p_no = int(panel_input.strip())
            clean_user = username_input.strip().lower().split("@")[0].strip()
            entered_email = f"{clean_user}@vit.ac.in"

            panels_df = read_sheet_df("Panels")
            crit_df = read_sheet_df("Criteria")

            if panels_df.empty or crit_df.empty:
                st.info("Schedule or Evaluation Criteria not uploaded yet. Please contact the Admin.")
            else:
                match = panels_df[panels_df["panel_no"].astype(str).str.strip() == str(p_no)]
                if match.empty:
                    st.error(f"Panel {p_no} does not exist in the uploaded schedule.")
                else:
                    expected_email = str(match.iloc[0]["incharge_email"]).strip().lower()
                    if entered_email != expected_email:
                        st.session_state.verified_panel = None
                        st.error(f"Mail ID mismatch for Panel {p_no}! Please enter the assigned Panel In-charge Mail ID.")
                    else:
                        st.session_state.verified_panel = p_no
                        st.session_state.student_idx = 0
                        st.rerun()

    if st.session_state.verified_panel is not None:
        p_no = st.session_state.verified_panel
        panels_df = read_sheet_df("Panels")
        students_df = read_sheet_df("Students")
        crit_df = read_sheet_df("Criteria")
        marks_df = read_sheet_df("Marks_Store")

        panel_row = panels_df[panels_df["panel_no"].astype(str).str.strip() == str(p_no)].iloc[0]
        is_locked = str(panel_row.get("submitted", "0")).strip() == "1"

        p_students = students_df[students_df["panel_no"].astype(str).str.strip() == str(p_no)].reset_index(drop=True)
        criteria_list = [
            (str(r["criterion_name"]).strip(), float(r["max_marks"]))
            for _, r in crit_df.iterrows()
        ]

        # Build lookup of saved marks for this panel
        saved_lookup = {}
        if not marks_df.empty:
            p_marks = marks_df[marks_df["panel_no"].astype(str).str.strip() == str(p_no)]
            for _, mr in p_marks.iterrows():
                saved_lookup[(str(mr["reg_no"]).strip(), str(mr["criterion_name"]).strip())] = format_score_display(mr["score"])

        def is_student_saved(reg_no: str) -> bool:
            return len(criteria_list) > 0 and all(
                saved_lookup.get((reg_no, cname), "") != "" for cname, _ in criteria_list
            )

        lock_banner = "  |  🔒 **SUBMITTED (EDITING LOCKED)**" if is_locked else ""
        st.success(
            f"✅ **Verified Panel {p_no}**  |  Venue: **{panel_row['venue']}**  |  "
            f"Panel In-charge: **{panel_row['incharge_name']}** ({panel_row['incharge_email']})  |  "
            f"Examiner: **{panel_row['examiner']}**{lock_banner}"
        )

        if p_students.empty:
            st.info("Reserve Panel — 0 Students Assigned.")
        else:
            total_students = len(p_students)
            if st.session_state.student_idx >= total_students:
                st.session_state.student_idx = 0

            saved_flags = [is_student_saved(str(r["reg_no"]).strip()) for _, r in p_students.iterrows()]
            saved_count = sum(saved_flags)

            # Navigation Bar: Prev | Dropdown Selector | Next Pending | Next
            nav1, nav2, nav3, nav4 = st.columns([1, 4.2, 1.4, 1])

            with nav1:
                if st.button("⬅ Prev", disabled=(st.session_state.student_idx == 0), use_container_width=True):
                    st.session_state.student_idx -= 1
                    st.rerun()

            options = []
            for idx, r in p_students.iterrows():
                icon = "🔒" if is_locked else ("✅" if saved_flags[idx] else "⏳")
                options.append(f"{idx + 1}/{total_students} — {r['reg_no']} • {r['student_name']}  {icon}")

            with nav2:
                selected_opt = st.selectbox(
                    "Select Student",
                    options=options,
                    index=st.session_state.student_idx,
                    label_visibility="collapsed",
                )
                chosen_idx = options.index(selected_opt)
                if chosen_idx != st.session_state.student_idx:
                    st.session_state.student_idx = chosen_idx
                    st.rerun()

            with nav3:
                has_other_pending = any(
                    not saved_flags[i] for i in range(total_students) if i != st.session_state.student_idx
                )
                if not is_locked and has_other_pending:
                    if st.button("⏭ Next Pending", use_container_width=True):
                        for offset in range(1, total_students + 1):
                            cand = (st.session_state.student_idx + offset) % total_students
                            if not saved_flags[cand]:
                                st.session_state.student_idx = cand
                                st.rerun()

            with nav4:
                if st.button("Next ➡", disabled=(st.session_state.student_idx >= total_students - 1), use_container_width=True):
                    st.session_state.student_idx += 1
                    st.rerun()

            # Current Student Details Card
            stu = p_students.iloc[st.session_state.student_idx]
            reg_no = str(stu["reg_no"]).strip()
            prog = str(stu["programme"]).strip()
            reg_disp = f"{reg_no} ({prog})" if prog else reg_no

            st.markdown(
                f"""
                <div class="info-card">
                    <div style="display:flex; justify-content:space-between; flex-wrap:wrap; gap:16px;">
                        <div style="flex:1; min-width:160px;">
                            <div class="gold-label">REG NO</div>
                            <div class="cyan-val">{reg_disp}</div>
                        </div>
                        <div style="flex:1.5; min-width:200px;">
                            <div class="gold-label">STUDENT NAME</div>
                            <div class="white-val">{stu['student_name']}</div>
                        </div>
                        <div style="flex:3; min-width:280px;">
                            <div class="gold-label">PROJECT TITLE</div>
                            <div class="white-val" style="font-size:15px;">{stu['project_title']}</div>
                            <div style="color:#a5b4fc; font-size:12px; margin-top:4px;">
                                🏷️ Domain: {stu['domain']} &nbsp;|&nbsp; 👨‍🏫 Guide: {stu['guide_name']}
                            </div>
                        </div>
                    </div>
                </div>
                """,
                unsafe_allow_html=True,
            )

            # Global Uppercase 'AB' Sync Callback
            def handle_ab_sync(changed_key: str, all_keys: list[str]):
                val = str(st.session_state.get(changed_key, "")).strip().upper()
                if val == "AB":
                    for k in all_keys:
                        st.session_state[k] = "AB"
                else:
                    other_has_ab = any(
                        str(st.session_state.get(k, "")).strip().upper() == "AB"
                        for k in all_keys
                        if k != changed_key
                    )
                    if other_has_ab:
                        for k in all_keys:
                            if k != changed_key and str(st.session_state.get(k, "")).strip().upper() == "AB":
                                st.session_state[k] = ""

            st.caption(
                f"Progress: **{saved_count}/{total_students} Students Saved** • "
                "Enter numeric marks within max limit, or type `AB` in any box for Absent."
            )

            crit_cols = st.columns(len(criteria_list) + 1)
            entry_keys = [f"mark_{p_no}_{reg_no}_{cname}" for cname, _ in criteria_list]

            for idx, (cname, cmax) in enumerate(criteria_list):
                k = entry_keys[idx]
                if k not in st.session_state:
                    st.session_state[k] = saved_lookup.get((reg_no, cname), "")

            raw_inputs = {}
            for idx, (cname, cmax) in enumerate(criteria_list):
                cmax_disp = int(cmax) if float(cmax).is_integer() else cmax
                k = entry_keys[idx]
                with crit_cols[idx]:
                    st.markdown(f"**{cname}**  \n`({cmax_disp} Marks)`")
                    val = st.text_input(
                        f"{cname} ({cmax_disp} Marks)",
                        key=k,
                        disabled=is_locked,
                        label_visibility="collapsed",
                        on_change=handle_ab_sync,
                        args=(k, entry_keys),
                    )
                    raw_inputs[cname] = val.strip()

            # Live Total Column
            total_max = sum(c[1] for c in criteria_list)
            tmax_disp = int(total_max) if float(total_max).is_integer() else total_max

            with crit_cols[-1]:
                st.markdown(f"**TOTAL**  \n`({tmax_disp} Marks)`")
                vals = []
                has_ab = False
                status_text = None

                for cname, cmax in criteria_list:
                    r_val = raw_inputs[cname]
                    if r_val == "":
                        status_text = "⏳ Pending"
                        break
                    if r_val.upper() == "AB":
                        has_ab = True
                        continue
                    try:
                        num = float(r_val)
                        if num < 0 or num > cmax:
                            status_text = "❌ Invalid"
                            break
                        vals.append(num)
                    except ValueError:
                        status_text = "❌ Invalid"
                        break

                if status_text:
                    st.markdown(f"### {status_text}")
                elif has_ab and not vals:
                    st.markdown("### :red[AB]")
                else:
                    tot = round(sum(vals), 2)
                    disp = int(tot) if tot.is_integer() else tot
                    st.markdown(f"### :green[{disp}]")

            st.markdown("---")

            # Action Buttons Footer
            b1, b2, b3, b4 = st.columns([1.3, 1.5, 1.8, 2.0])

            def save_current_student(advance: bool = False):
                validated_rows = []
                for cname, cmax in criteria_list:
                    r_val = raw_inputs[cname]
                    if r_val == "":
                        st.warning(f"Please enter marks (or 'AB') for '{cname}' before saving.")
                        return
                    if r_val.upper() == "AB":
                        validated_rows.append({"panel_no": str(p_no), "reg_no": reg_no, "criterion_name": cname, "score": "AB"})
                    else:
                        try:
                            num = float(r_val)
                            if num < 0 or num > cmax:
                                raise ValueError()
                            disp_v = str(int(num)) if num.is_integer() else str(num)
                            validated_rows.append({"panel_no": str(p_no), "reg_no": reg_no, "criterion_name": cname, "score": disp_v})
                        except ValueError:
                            st.error(f"Mark for '{cname}' must be between 0 and {cmax}, or 'AB'.")
                            return

                cur_marks_df = read_sheet_df("Marks_Store")
                if not cur_marks_df.empty:
                    keep_mask = ~(
                        (cur_marks_df["panel_no"].astype(str).str.strip() == str(p_no))
                        & (cur_marks_df["reg_no"].astype(str).str.strip() == reg_no)
                    )
                    cur_marks_df = cur_marks_df[keep_mask]

                updated_marks_df = pd.concat([cur_marks_df, pd.DataFrame(validated_rows)], ignore_index=True)
                write_sheet_df("Marks_Store", updated_marks_df)

                for item in validated_rows:
                    st.session_state[f"mark_{p_no}_{reg_no}_{item['criterion_name']}"] = item["score"]

                st.toast(f"✅ Saved {reg_no} ({stu['student_name']}) at {datetime.now().strftime('%I:%M:%S %p')}")
                if advance and st.session_state.student_idx < total_students - 1:
                    st.session_state.student_idx += 1
                time.sleep(0.3)
                st.rerun()

            with b1:
                if st.button("💾 Save Student", disabled=is_locked, use_container_width=True):
                    save_current_student(advance=False)

            with b2:
                has_next = st.session_state.student_idx < total_students - 1
                if st.button("💾 Save & Next ➡", disabled=(is_locked or not has_next), use_container_width=True):
                    save_current_student(advance=True)

            with b3:
                # Submit Panel Marks button appears ONLY when 100% of students in the panel are saved
                if not is_locked and saved_count == total_students:
                    if st.button("✅ Submit Panel Marks", type="primary", use_container_width=True):
                        all_panels_df = read_sheet_df("Panels")
                        all_panels_df.loc[
                            all_panels_df["panel_no"].astype(str).str.strip() == str(p_no),
                            "submitted",
                        ] = "1"
                        write_sheet_df("Panels", all_panels_df)
                        sync_submitted_master_sheet()
                        st.balloons()
                        st.success(f"🎉 Panel {p_no} marks submitted, locked, and synced to Google Sheets!")
                        time.sleep(0.6)
                        st.rerun()

            with b4:
                # Build Panel Excel Download
                panel_rows = []
                for _, s_row in p_students.iterrows():
                    s_reg = str(s_row["reg_no"]).strip()
                    r_dict = {
                        "Panel No": p_no,
                        "Register No": s_reg,
                        "Programme": s_row["programme"],
                        "Student Name": s_row["student_name"],
                        "Project Title": s_row["project_title"],
                        "Domain": s_row["domain"],
                        "Guide Name": s_row["guide_name"],
                    }
                    n_scores = []
                    complete = True
                    ab_flag = False
                    for cname, cmax in criteria_list:
                        cmax_disp = int(cmax) if float(cmax).is_integer() else cmax
                        sv = saved_lookup.get((s_reg, cname), "")
                        if sv == "":
                            r_dict[f"{cname} ({cmax_disp} Marks)"] = None
                            complete = False
                        elif sv.upper() == "AB":
                            r_dict[f"{cname} ({cmax_disp} Marks)"] = "AB"
                            ab_flag = True
                        else:
                            nv = float(sv)
                            r_dict[f"{cname} ({cmax_disp} Marks)"] = int(nv) if nv.is_integer() else nv
                            n_scores.append(nv)

                    if not complete:
                        r_dict[f"Total ({tmax_disp} Marks)"] = "Pending"
                    elif ab_flag and not n_scores:
                        r_dict[f"Total ({tmax_disp} Marks)"] = "AB"
                    else:
                        t_val = round(sum(n_scores), 2)
                        r_dict[f"Total ({tmax_disp} Marks)"] = int(t_val) if t_val.is_integer() else t_val
                    panel_rows.append(r_dict)

                st.download_button(
                    label="📥 Export Panel Mark Sheet (Excel)",
                    data=to_excel_bytes(pd.DataFrame(panel_rows)),
                    file_name=f"Panel_{p_no}_Evaluation_Marks.xlsx",
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    use_container_width=True,
                )


# ---------------------------------------------------------------------
# TAB 2: ADMIN SETUP, GOOGLE SHEETS SYNC & MASTER EXPORT
# ---------------------------------------------------------------------
with tab_admin:
    st.markdown("##### 🔐 ADMINISTRATOR AUTHENTICATION")
    if not st.session_state.admin_auth:
        ac1, ac2, ac3 = st.columns([2, 2, 1.5])
        with ac1:
            a_user = st.text_input("Admin Username", placeholder="admin")
        with ac2:
            a_pass = st.text_input("Admin Password", type="password", placeholder="••••••••")
        with ac3:
            st.markdown("<div style='height: 28px;'></div>", unsafe_allow_html=True)
            if st.button("Login as Admin", type="primary", use_container_width=True):
                expected_user = st.secrets.get("ADMIN_USER", "admin")
                expected_pass = st.secrets.get("ADMIN_PASS", "score2026")
                if a_user.strip() == expected_user and a_pass.strip() == expected_pass:
                    st.session_state.admin_auth = True
                    st.rerun()
                else:
                    st.error("Invalid Admin Username or Password.")
    else:
        st.success("✅ Admin authenticated and connected to Google Sheets.")

        u1, u2 = st.columns(2)
        with u1:
            pdf_upload = st.file_uploader("📄 1. Upload Panel Schedule PDF", type=["pdf"])
        with u2:
            crit_upload = st.file_uploader("📊 2. Upload Evaluation Criteria (Excel/CSV)", type=["xlsx", "xls", "csv"])

        if st.button("💾 Parse & Save Schedule + Criteria to Google Sheets", type="primary"):
            if not pdf_upload or not crit_upload:
                st.warning("Please upload both the Panel Schedule PDF and the Evaluation Criteria file.")
            else:
                try:
                    with st.spinner("Parsing files and initializing Google Sheets..."):
                        p_df, s_df = parse_panel_schedule_pdf(pdf_upload)
                        c_df = load_criteria_file(crit_upload)
                        write_sheet_df("Panels", p_df)
                        write_sheet_df("Students", s_df)
                        write_sheet_df("Criteria", c_df)
                        write_sheet_df("Marks_Store", pd.DataFrame(columns=WORKSHEET_HEADERS["Marks_Store"]))
                        write_sheet_df("Submitted_Marks", pd.DataFrame())
                    st.success(
                        f"🎉 Loaded {len(p_df)} panels, {len(s_df)} students, and {len(c_df)} evaluation criteria into Google Sheets!"
                    )
                except Exception as exc:
                    st.error(f"Setup failed: {exc}")

        st.markdown("---")
        st.markdown("##### 📊 MASTER EXPORTS & PANEL CONTROL")

        panels_df = read_sheet_df("Panels")
        students_df = read_sheet_df("Students")
        crit_df = read_sheet_df("Criteria")
        marks_df = read_sheet_df("Marks_Store")

        ex1, ex2, ex3 = st.columns(3)

        # 1. Master Marks Excel (Submitted Panels Only — Valid Marks or 'AB')
        with ex1:
            master_df = build_submitted_master_df(panels_df, students_df, crit_df, marks_df)
            st.download_button(
                label=f"📥 Export Master Marks ({len(master_df)} Submitted)",
                data=to_excel_bytes(master_df) if not master_df.empty else b"",
                file_name="Master_Evaluation_Marks_Submitted_Panels.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                disabled=master_df.empty,
                use_container_width=True,
            )

        # 2. Pending Panel In-charges Excel
        with ex2:
            pending_rows = []
            if not panels_df.empty:
                tot_crit = len(crit_df)
                for _, p in panels_df.iterrows():
                    if str(p.get("submitted", "0")).strip() == "1":
                        continue
                    p_str = str(p["panel_no"]).strip()
                    p_stus = students_df[students_df["panel_no"].astype(str).str.strip() == p_str]
                    if p_stus.empty:
                        continue
                    saved_s = 0
                    if tot_crit > 0 and not marks_df.empty:
                        pm = marks_df[
                            (marks_df["panel_no"].astype(str).str.strip() == p_str)
                            & (marks_df["score"].astype(str).str.strip() != "")
                        ]
                        for r_no in p_stus["reg_no"]:
                            if len(pm[pm["reg_no"].astype(str).str.strip() == str(r_no).strip()]) >= tot_crit:
                                saved_s += 1
                    pend_s = len(p_stus) - saved_s
                    prog_lbl = (
                        "Not Started"
                        if saved_s == 0
                        else ("In Progress (Draft)" if pend_s > 0 else "All Saved (Final Submit Pending)")
                    )
                    pending_rows.append({
                        "Panel No": int(p_str) if p_str.isdigit() else p_str,
                        "Venue": p["venue"],
                        "Exam Date": p["exam_date"],
                        "Exam Time": p["exam_time"],
                        "Panel In-charge Name": p["incharge_name"],
                        "Panel In-charge Mail ID": p["incharge_email"],
                        "Examiner": p["examiner"],
                        "Total Students": len(p_stus),
                        "Students Saved": saved_s,
                        "Students Pending": pend_s,
                        "Submission Status": prog_lbl,
                    })
            pend_df = pd.DataFrame(pending_rows)
            st.download_button(
                label=f"📋 Download Pending In-charges ({len(pend_df)})",
                data=to_excel_bytes(pend_df) if not pend_df.empty else b"",
                file_name=f"Pending_Panel_Incharges_{datetime.now().strftime('%Y%m%d_%H%M')}.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                disabled=pend_df.empty,
                use_container_width=True,
            )

        # 3. Force Refresh Google Sheet Master Tab
        with ex3:
            if st.button("🔄 Sync Google Sheet Master Tab", use_container_width=True):
                count = sync_submitted_master_sheet()
                st.success(f"Synced {count} verified student mark record(s) to 'Submitted_Marks' tab.")

        # Admin Unlock Submitted Panel
        if not panels_df.empty:
            locked_panels = panels_df[panels_df["submitted"].astype(str).str.strip() == "1"]["panel_no"].tolist()
            if locked_panels:
                st.markdown("##### 🔓 Re-open Submitted Panel")
                ul1, ul2 = st.columns([1.5, 2])
                with ul1:
                    panel_to_unlock = st.selectbox("Select Locked Panel", locked_panels)
                with ul2:
                    st.markdown("<div style='height: 28px;'></div>", unsafe_allow_html=True)
                    if st.button("Unlock Selected Panel"):
                        panels_df.loc[
                            panels_df["panel_no"].astype(str).str.strip() == str(panel_to_unlock).strip(),
                            "submitted",
                        ] = "0"
                        write_sheet_df("Panels", panels_df)
                        sync_submitted_master_sheet()
                        st.success(f"Unlocked Panel {panel_to_unlock} for re-evaluation.")
                        time.sleep(0.4)
                        st.rerun()
