"""VIT SCORE Dual-Stage Mark-Entry & DB-First Portal (app.py).

Full standalone Streamlit application wired to db.py:
- DB-First Admin Roster & Guide Upload (Guides file, Student file, Staging validation, Overrides)
- Scheduler PDF Hash Binding & Verification
- Dedicated Help & Column Reference Menu (Guides, Students, Staging, Panels, Marks, Views)
- OTP-authenticated Panel & Guide mark entry (with AB NULL-mark support & lock state)
- Embedded Review-1/2 & FAT Scheduler runners
"""

from __future__ import annotations

import hashlib
import io
import os
import re
import smtplib
import tempfile
import time
from email.mime.text import MIMEText
from pathlib import Path
from types import SimpleNamespace
from typing import Any

import pandas as pd
import streamlit as st

import db

st.set_page_config(page_title="VIT SCORE Mark-Entry & DB-First Portal", layout="wide")


def is_valid_saved_record(status: str | None, total_marks: Any) -> bool:
    st_val = str(status or "").strip().upper()
    if st_val == "AB":
        return (
            total_marks is None
            or (isinstance(total_marks, float) and pd.isna(total_marks))
            or str(total_marks).strip() in ("", "AB", "NONE", "NAN")
        )
    if total_marks is None or (isinstance(total_marks, float) and pd.isna(total_marks)):
        return False
    try:
        float(total_marks)
        return True
    except (TypeError, ValueError):
        return False


def extract_erp_from_guide_text(text_val: str | None) -> str:
    if not text_val:
        return ""
    m = re.search(r"(?:ERP[:\s-]*)?([A-Z]*\d{3,})", str(text_val).upper())
    return db.norm_erp(m.group(1)) if m else ""


def parse_schedule_pdf(pdf_bytes: bytes) -> tuple[pd.DataFrame, pd.DataFrame]:
    """Best-effort PDF text parser for panel & student rows."""
    text_chunks: list[str] = []
    try:
        import pypdf  # type: ignore

        reader = pypdf.PdfReader(io.BytesIO(pdf_bytes))
        for page in reader.pages:
            text_chunks.append(page.extract_text() or "")
    except Exception:
        pass

    full_text = "\n".join(text_chunks)
    panel_rows: list[dict[str, str]] = []
    student_rows: list[dict[str, str]] = []
    current_panel = "P1"

    for raw_line in full_text.splitlines():
        line = " ".join(raw_line.split()).strip()
        if not line:
            continue
        pm = re.search(r"\bPANEL\s*[-:]?\s*([A-Z0-9_-]+)\b", line, re.I)
        if pm:
            current_panel = pm.group(1).upper()
            panel_rows.append(
                {
                    "Panel_No": current_panel,
                    "Incharge_Name": "",
                    "Incharge_Username": "",
                    "Venue": "",
                    "Slot": "",
                }
            )
        rm = re.search(r"\b(\d{2}[A-Z]{3}\d{4})\b", line.upper())
        if rm:
            reg = db.norm_reg_no(rm.group(1))
            erp = extract_erp_from_guide_text(line)
            student_rows.append(
                {
                    "Panel_No": current_panel,
                    "Reg_No": reg,
                    "Student_Name": line[:60],
                    "Programme": reg[2:5] if len(reg) >= 5 else "",
                    "Project_Type": "CAPSTONE",
                    "Project_Title": "",
                    "Guide_ERP": erp,
                    "Guide_Name": "",
                }
            )

    panels_df = (
        pd.DataFrame(panel_rows).drop_duplicates(subset=["Panel_No"])
        if panel_rows
        else pd.DataFrame(columns=["Panel_No", "Incharge_Name", "Incharge_Username", "Venue", "Slot"])
    )
    students_df = (
        pd.DataFrame(student_rows).drop_duplicates(subset=["Reg_No"])
        if student_rows
        else pd.DataFrame(
            columns=[
                "Panel_No",
                "Reg_No",
                "Student_Name",
                "Programme",
                "Project_Type",
                "Project_Title",
                "Guide_ERP",
                "Guide_Name",
            ]
        )
    )
    return panels_df, students_df


def _read_tabular_upload(uploaded_file: Any) -> pd.DataFrame:
    name = uploaded_file.name.lower()
    if name.endswith(".csv"):
        return pd.read_csv(uploaded_file)
    return pd.read_excel(uploaded_file)


def send_otp_email(recipient: str, otp_code: str) -> tuple[bool, str]:
    smtp_server = os.getenv("SMTP_SERVER", "").strip()
    smtp_port = int(os.getenv("SMTP_PORT", "587"))
    smtp_email = os.getenv("SMTP_EMAIL", "").strip()
    smtp_password = os.getenv("SMTP_PASSWORD", "").strip()
    if not smtp_server or not smtp_email or not smtp_password:
        return False, "SMTP environment variables are not configured."
    msg = MIMEText(f"Your VIT SCORE OTP is: {otp_code}\nValid for 10 minutes.")
    msg["Subject"] = "VIT SCORE Verification OTP"
    msg["From"] = smtp_email
    msg["To"] = recipient
    try:
        with smtplib.SMTP(smtp_server, smtp_port, timeout=15) as srv:
            srv.starttls()
            srv.login(smtp_email, smtp_password)
            srv.send_message(msg)
        return True, "OTP sent."
    except Exception as exc:
        return False, f"SMTP send failed: {exc}"


class _StreamlitSchedulerAdapter:
    def __init__(self, out_dir: Path):
        self.output_dir = str(out_dir)
        self.generate_btn = SimpleNamespace(config=lambda **kw: None)
        self.sub_file_path = ""
        self.fac_file_path = ""
        self.prior_wb_file_path = ""
        self.logo_file_path = ""
        self.room_file_path = ""
        self.prog_sched_file_path = ""
        self.latest_export_context: dict[str, Any] = {}
        self.latest_panels: list[Any] = []

    def after(self, ms: int, fn: Any) -> None:
        return None


def _write_temp_upload(uploaded: Any, suffix: str) -> str:
    tmp = tempfile.NamedTemporaryFile(delete=False, suffix=suffix)
    tmp.write(uploaded.getvalue())
    tmp.flush()
    tmp.close()
    return tmp.name


def _render_help_menu() -> None:
    st.subheader("Help & Column Reference Guide")
    st.markdown(
        """
        Use this reference before uploading **Guides**, **Students**, or **Panel PDFs** in the Admin login tab.
        All uploads are normalized in `db.py` (uppercase alphanumeric `Reg_No`, zero-stripped `Guide_ERP`,
        and `ACTIVE` vs. `LEFT`/`WITHDRAWN` gating).
        """
    )

    with st.expander("1. Guides File Columns (`guides` table)", expanded=True):
        guides_cols = pd.DataFrame(
            [
                {"Column": "Guide_ERP", "Required": "Yes", "Example": "ERP1045", "Notes": "Primary key; normalized via norm_erp()."},
                {"Column": "Guide_Name", "Required": "Yes", "Example": "Dr. A. Kumar", "Notes": "Displayed in schedules and consolidated reports."},
                {"Column": "Guide_Email", "Required": "Recommended", "Example": "akumar@vit.ac.in", "Notes": "Used for Guide OTP authentication."},
                {"Column": "is_active", "Required": "Optional", "Example": "TRUE", "Notes": "Defaults to TRUE; inactive guides are excluded from staging checks."},
            ]
        )
        st.dataframe(guides_cols, use_container_width=True, hide_index=True)

    with st.expander("2. Student File Columns (`student_intake_staging` -> `students`)", expanded=True):
        student_cols = pd.DataFrame(
            [
                {"Column": "Reg_No", "Required": "Yes", "Example": "25BCA0005", "Notes": "Must match ^\d{2}[A-Z]{3}\d{4}$; duplicates per run_id are deduplicated."},
                {"Column": "Student_Name", "Required": "Yes", "Example": "Karthik R", "Notes": "Full student name as on university records."},
                {"Column": "Programme", "Required": "Yes", "Example": "BCA", "Notes": "Allowed set: BCA, MCA, BSC, MSC, BTECH, MTECH."},
                {"Column": "Project_Type", "Required": "Optional", "Example": "CAPSTONE", "Notes": "Category or track label."},
                {"Column": "Project_Title", "Required": "Optional", "Example": "AI Crop Advisory", "Notes": "Project title for review sheets."},
                {"Column": "Panel_No", "Required": "Optional", "Example": "P01", "Notes": "Panel identifier if pre-assigned; otherwise assigned by scheduler."},
                {"Column": "Guide_ERP", "Required": "Yes", "Example": "ERP1045", "Notes": "Must match an active guide in the guides table to avoid CONFLICT."},
                {"Column": "Guide_Name", "Required": "Optional", "Example": "Dr. A. Kumar", "Notes": "Reference guide label."},
                {"Column": "Enrollment_Status", "Required": "Recommended", "Example": "ACTIVE", "Notes": "ACTIVE | LEFT | WITHDRAWN | GRADUATED | TRANSFERRED | INACTIVE. Non-active rows are held unless Admin overrides."},
            ]
        )
        st.dataframe(student_cols, use_container_width=True, hide_index=True)

    with st.expander("3. Panels & PDF Hash Binding Columns (`panels` & `review_runs`)"):
        panel_cols = pd.DataFrame(
            [
                {"Column": "run_id", "Required": "Yes", "Example": "SCORE_2026_R1", "Notes": "Scopes panels, students, staging, and marks to one review run."},
                {"Column": "Panel_No", "Required": "Yes", "Example": "P01", "Notes": "Matches Panel OTP login identifier."},
                {"Column": "Incharge_Name", "Required": "Optional", "Example": "Prof. S. Devi", "Notes": "Panel chair/in-charge name."},
                {"Column": "Incharge_Username", "Required": "Optional", "Example": "sdevi", "Notes": "Optional portal handle."},
                {"Column": "Venue", "Required": "Optional", "Example": "SJT-304", "Notes": "Evaluation room/venue."},
                {"Column": "Slot", "Required": "Optional", "Example": "L1+L2", "Notes": "Timetable slot."},
                {"Column": "source_pdf_hash", "Required": "Auto", "Example": "sha256 hex", "Notes": "Bound when Admin uploads the scheduler-generated PDF."},
            ]
        )
        st.dataframe(panel_cols, use_container_width=True, hide_index=True)

    with st.expander("4. Marks & Consolidated Summary Columns (`panel_marks`, `guide_marks`)"):
        mark_cols = pd.DataFrame(
            [
                {"Column": "status", "Required": "Yes", "Example": "PRESENT / AB", "Notes": "When AB, total_marks is stored as NULL in PostgreSQL."},
                {"Column": "total_marks", "Required": "Conditional", "Example": "84.5", "Notes": "Numeric score for PRESENT; NULL for AB."},
                {"Column": "remarks", "Required": "Optional", "Example": "Good demo", "Notes": "Evaluator comments."},
                {"Column": "locked", "Required": "Yes", "Example": "TRUE / FALSE", "Notes": "Once TRUE, prevents further overwrites until Admin unlocks."},
            ]
        )
        st.dataframe(mark_cols, use_container_width=True, hide_index=True)


def _render_admin_tab(run_id: str) -> None:
    st.subheader("Admin Setup, DB-First Roster & PDF Binding")
    admin_user = os.getenv("ADMIN_USER", "admin")
    admin_pass = os.getenv("ADMIN_PASS", "")

    if not st.session_state.get("admin_authed"):
        u = st.text_input("Admin Username")
        p = st.text_input("Admin Password", type="password")
        if st.button("Login as Admin"):
            if admin_pass and u == admin_user and p == admin_pass:
                st.session_state["admin_authed"] = True
                db.log_audit(actor=u, action="ADMIN_LOGIN", run_id=run_id)
                st.rerun()
            else:
                st.error("Invalid credentials or ADMIN_PASS not set.")
        return

    active_review = db.get_setting("ACTIVE_REVIEW", "Review-1")
    guide_enabled = db.get_setting("GUIDE_ENTRY_ENABLED", "true").lower() == "true"

    c1, c2, c3 = st.columns(3)
    new_review = c1.selectbox(
        "Active Review",
        ["Review-1", "Review-2", "FAT"],
        index=["Review-1", "Review-2", "FAT"].index(active_review) if active_review in ["Review-1", "Review-2", "FAT"] else 0,
    )
    new_guide_flag = c2.checkbox("Enable Guide OTP Mark Entry", value=guide_enabled)
    if c3.button("Save Portal Settings"):
        db.set_setting("ACTIVE_REVIEW", new_review, actor=admin_user)
        db.set_setting("GUIDE_ENTRY_ENABLED", "true" if new_guide_flag else "false", actor=admin_user)
        st.success("Settings updated.")

    st.markdown("### 1. Upload Guides File & Student File (Database-First)")
    st.caption("Need column definitions? Open the **Help & Columns** tab at the top of the portal.")

    up_g, up_s = st.columns(2)
    with up_g:
        guide_file = st.file_uploader(
            "Guide File (CSV / XLSX)",
            type=["csv", "xlsx"],
            key="admin_guide_file_upload",
            help="Required columns: Guide_ERP, Guide_Name. Optional: Guide_Email, is_active.",
        )
        if guide_file is not None:
            gdf = _read_tabular_upload(guide_file)
            st.dataframe(gdf.head(5), use_container_width=True, hide_index=True)
            if st.button("Upload & Sync Guides to DB", key="btn_sync_guides"):
                cnt = db.upsert_guides_df(gdf, actor=admin_user)
                st.success(f"Upserted {cnt} guides into Supabase.")

    with up_s:
        student_file = st.file_uploader(
            "Student File (CSV / XLSX)",
            type=["csv", "xlsx"],
            key="admin_student_file_upload",
            help="Required columns: Reg_No, Student_Name, Programme, Guide_ERP. Optional: Enrollment_Status, Panel_No, Project_Title.",
        )
        submitted_by = st.text_input("Intake Source / Submitter Tag", value="ADMIN_ROSTER_UPLOAD", key="intake_submitter")
        if student_file is not None:
            sdf = _read_tabular_upload(student_file)
            st.dataframe(sdf.head(5), use_container_width=True, hide_index=True)
            if st.button("Upload & Stage Students to DB", key="btn_stage_students"):
                staged = db.stage_student_submissions(run_id, sdf, submitted_by_reg_no=submitted_by)
                st.success(f"Staged {len(staged)} student records for run {run_id}.")
                st.dataframe(staged, use_container_width=True, hide_index=True)

    st.markdown("### 2. Staging Review, Overrides & Commit to `students`")
    staging_df = db.read_staging(run_id)
    if not staging_df.empty:
        st.dataframe(staging_df, use_container_width=True, hide_index=True)
        override_text = st.text_input(
            "Override Reg_Nos (comma-separated, e.g., 25BCA0005 for approved LEFT/WITHDRAWN exceptions)",
            key="override_regs_input",
        )
        override_reason = st.text_input("Override Reason", value="Approved academic exception", key="override_reason_input")
        if st.button("Commit Approved Roster to `students` Table", key="btn_commit_students"):
            regs = [x.strip() for x in override_text.split(",") if x.strip()]
            committed = db.commit_approved_staging_to_students(
                run_id,
                actor=admin_user,
                override_reg_nos=regs,
                override_reason=override_reason,
            )
            st.success(f"Committed {committed} students into run {run_id}.")
    else:
        st.info("No staged student records yet for this run.")

    st.markdown("### 3. Scheduler Export & PDF Hash Binding")
    eligible_df = db.read_scheduler_eligible_students(run_id)
    st.caption(f"Scheduler-eligible students in DB for {run_id}: {len(eligible_df)}")
    if not eligible_df.empty:
        st.download_button(
            "Download Verified Scheduler Input CSV",
            eligible_df.to_csv(index=False).encode("utf-8"),
            file_name=f"{run_id}_verified_students.csv",
            mime="text/csv",
        )

    pdf_file = st.file_uploader("Upload Scheduler-Generated Official PDF", type=["pdf"], key="admin_pdf_upload")
    if pdf_file is not None:
        pdf_bytes = pdf_file.getvalue()
        st.info(f"SHA-256: `{db.sha256_bytes(pdf_bytes)}`")
        if st.button("Bind PDF Hash & Import Panels", key="btn_bind_pdf"):
            db.bind_run_pdf_hash(run_id, pdf_bytes, pdf_file.name, actor=admin_user)
            panels_df, parsed_students_df = parse_schedule_pdf(pdf_bytes)
            p_cnt = db.upsert_panels_df(run_id, panels_df, actor=admin_user)
            st.success(f"Bound PDF hash and upserted {p_cnt} panels (parsed {len(parsed_students_df)} student lines).")

    st.markdown("### 4. Consolidated Summary")
    summary_df = db.read_consolidated_summary(run_id)
    st.dataframe(summary_df, use_container_width=True, hide_index=True)


def _render_otp_mark_entry(run_id: str, role: str) -> None:
    st.subheader(f"{role} OTP Mark Entry")
    if role == "Guide" and db.get_setting("GUIDE_ENTRY_ENABLED", "true").lower() != "true":
        st.warning("Guide mark entry is currently disabled by Admin.")
        return

    email = st.text_input(f"{role} VIT Email", key=f"{role}_email").strip().lower()
    identifier = st.text_input("Panel_No" if role == "Panel" else "Guide_ERP", key=f"{role}_id").strip().upper()
    session_key = f"otp_verified_{role}_{identifier}"

    if st.button("Send OTP", key=f"send_{role}"):
        code = f"{int(time.time() * 1000) % 900000 + 100000:06d}"
        st.session_state[f"otp_code_{role}"] = hashlib.sha256(code.encode()).hexdigest()
        ok, msg = send_otp_email(email, code)
        st.info(msg if not ok else f"OTP dispatched to {email}.")

    entered = st.text_input("Enter 6-digit OTP", key=f"otp_in_{role}")
    if st.button("Verify OTP", key=f"verify_{role}"):
        expected = st.session_state.get(f"otp_code_{role}", "")
        if expected and hashlib.sha256(entered.strip().encode()).hexdigest() == expected:
            st.session_state[session_key] = True
            st.success("OTP verified.")
        else:
            st.error("Invalid or expired OTP.")

    if not st.session_state.get(session_key):
        return

    students_df = db.read_scheduler_eligible_students(run_id)
    if students_df.empty:
        st.warning("No eligible students found for this run.")
        return

    if role == "Panel":
        scoped = students_df[students_df["panel_no"].astype(str).str.upper() == identifier]
    else:
        norm_id = db.norm_erp(identifier)
        scoped = students_df[students_df["guide_erp"].astype(str).map(db.norm_erp) == norm_id]

    if scoped.empty:
        st.info(f"No students mapped to {identifier} in run {run_id}.")
        return

    for _, row in scoped.iterrows():
        reg = row["reg_no"]
        cols = st.columns([2, 3, 2, 2, 2])
        cols[0].write(f"**{reg}**")
        cols[1].write(row["student_name"])
        status = cols[2].selectbox("Status", ["PRESENT", "AB"], key=f"st_{role}_{reg}")
        marks = cols[3].number_input(
            "Marks",
            min_value=0.0,
            max_value=100.0,
            value=0.0,
            disabled=(status == "AB"),
            key=f"mk_{role}_{reg}",
        )
        lock = cols[4].checkbox("Lock", key=f"lk_{role}_{reg}")
        if st.button("Save", key=f"sv_{role}_{reg}"):
            if role == "Panel":
                db.upsert_panel_mark(run_id, identifier, reg, status, None if status == "AB" else marks, "", email, lock=lock)
            else:
                db.upsert_guide_mark(run_id, identifier, reg, status, None if status == "AB" else marks, "", email, lock=lock)
            st.success(f"Saved {reg}.")


def _render_scheduler_tab(run_id: str, mode: str) -> None:
    st.subheader(f"{mode} Scheduler Runner")
    semester = st.text_input("Semester", value="2026-27 FALL", key=f"sem_{mode}")
    exam_title = st.text_input("Exam / Review Title", value=f"VIT SCORE {mode}", key=f"title_{mode}")
    sub_upload = st.file_uploader("Submissions Excel/CSV (optional if using DB export)", type=["xlsx", "csv"], key=f"sub_{mode}")
    fac_upload = st.file_uploader("Faculty / Prior Workbook (optional)", type=["xlsx", "csv"], key=f"fac_{mode}")

    if st.button(f"Run {mode} Pipeline", key=f"run_{mode}"):
        out_dir = Path(tempfile.mkdtemp(prefix=f"vit_score_{mode.lower()}_"))
        adapter = _StreamlitSchedulerAdapter(out_dir)
        if sub_upload is not None:
            adapter.sub_file_path = _write_temp_upload(sub_upload, Path(sub_upload.name).suffix)
        else:
            elig = db.read_scheduler_eligible_students(run_id)
            p_csv = out_dir / f"{run_id}_eligible_students.csv"
            elig.to_csv(p_csv, index=False)
            adapter.sub_file_path = str(p_csv)

        if fac_upload is not None:
            p_fac = _write_temp_upload(fac_upload, Path(fac_upload.name).suffix)
            adapter.fac_file_path = p_fac
            adapter.prior_wb_file_path = p_fac

        try:
            if mode == "FAT":
                import fat_scheduler_backend as backend  # type: ignore

                backend.run_pipeline(adapter, semester, exam_title)
            else:
                import review_scheduler_backend as backend  # type: ignore

                backend.run_pipeline(adapter, semester, exam_title, mode)
            st.success(f"{mode} pipeline completed. Output directory: {out_dir}")
        except Exception as exc:
            st.error(f"Scheduler execution error: {exc}")


def main() -> None:
    db.ensure_schema()
    st.title("VIT SCORE Dual-Portal System (DB-First)")

    run_id = st.sidebar.text_input("Active Run ID", value=db.get_setting("ACTIVE_RUN_ID", "SCORE_2026_R1"))
    if st.sidebar.button("Set Active Run"):
        db.ensure_review_run(run_id, db.get_setting("ACTIVE_REVIEW", "Review-1"))
        db.set_setting("ACTIVE_RUN_ID", run_id)
        st.sidebar.success(f"Active run: {run_id}")

    tabs = st.tabs(
        [
            "Admin & DB-First",
            "Panel OTP Entry",
            "Guide OTP Entry",
            "Review Scheduler",
            "FAT Scheduler",
            "Help & Columns",
        ]
    )
    with tabs[0]:
        _render_admin_tab(run_id)
    with tabs[1]:
        _render_otp_mark_entry(run_id, "Panel")
    with tabs[2]:
        _render_otp_mark_entry(run_id, "Guide")
    with tabs[3]:
        _render_scheduler_tab(run_id, "Review-1")
    with tabs[4]:
        _render_scheduler_tab(run_id, "FAT")
    with tabs[5]:
        _render_help_menu()


if __name__ == "__main__":
    main()
