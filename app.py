"""VIT SCORE Dual-Stage Mark-Entry & DB-First Portal (app.py).

Full standalone Streamlit application wired to db.py:
1. Admin uploads master Guides & master Students files
2. Students submit project details in "Student Intake" (validated against master_students & guides)
3. Admin approves staging rows, commits to students, exports verified Excel (.xlsx) & binds hash
4. Scheduler generates review schedule PDF; Admin binds PDF SHA-256 hash
5. Panel & Guide OTP mark entry (with AB NULL-mark support & lock state)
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


def extract_erp_from_guide_text(text_val: str | None) -> str:
    if not text_val:
        return ""
    m = re.search(r"(?:ERP[:\s-]*)?([A-Z]*\d{3,})", str(text_val).upper())
    return db.norm_erp(m.group(1)) if m else ""


def parse_schedule_pdf(pdf_bytes: bytes) -> tuple[pd.DataFrame, pd.DataFrame]:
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
                {"Panel_No": current_panel, "Incharge_Name": "", "Incharge_Username": "", "Venue": "", "Slot": ""}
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
            columns=["Panel_No", "Reg_No", "Student_Name", "Programme", "Project_Type", "Project_Title", "Guide_ERP", "Guide_Name"]
        )
    )
    return panels_df, students_df


def _read_tabular_upload(uploaded_file: Any) -> pd.DataFrame:
    if uploaded_file.name.lower().endswith(".csv"):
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


def _render_student_intake_tab(run_id: str) -> None:
    st.subheader("Student Project Intake (Validated Against Admin Master Files)")
    st.caption("Enter your pre-registered Reg_No and project details. Unregistered or LEFT/WITHDRAWN records are held.")

    reg_no = st.text_input("Register Number (Reg_No)", placeholder="e.g., 24BCA0101").strip().upper()
    master_info = db.lookup_master_student(reg_no) if reg_no else None
    if reg_no:
        if master_info:
            st.success(f"Matched Master: {master_info['student_name']} ({master_info['programme']}) — Status: {master_info['enrollment_status']}")
        else:
            st.warning("Reg_No not found in Admin master_students list yet.")

    proj_type = st.selectbox("Project Type", ["CAPSTONE", "MINI_PROJECT", "INTERNSHIP", "RESEARCH"])
    proj_title = st.text_input("Project Title")
    guide_erp = st.text_input("Guide ERP", placeholder="e.g., ERP1045").strip().upper()

    if st.button("Submit Project Details for Verification"):
        res = db.submit_student_intake(
            run_id,
            reg_no=reg_no,
            project_type=proj_type,
            project_title=proj_title,
            guide_erp=guide_erp,
            submitted_by_reg_no=reg_no,
        )
        if res["validation_status"] == "PENDING_APPROVAL":
            st.success(f"Submitted to staging: {res['validation_notes']}")
        else:
            st.error(f"Held ({res['validation_status']}): {res['validation_notes']}")


def _render_admin_tab(run_id: str) -> None:
    st.subheader("Admin Setup, Master Uploads, Approval & PDF Binding")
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

    st.markdown("### 1. Upload Master Guides & Master Students Files")
    c_g, c_s = st.columns(2)
    with c_g:
        guide_file = st.file_uploader("Guides Master File (CSV/XLSX)", type=["csv", "xlsx"], key="admin_guides_master")
        if guide_file is not None and st.button("Sync Guides Master"):
            gdf = _read_tabular_upload(guide_file)
            cnt = db.upsert_guides_df(gdf, actor=admin_user)
            st.success(f"Upserted {cnt} guides.")

    with c_s:
        master_student_file = st.file_uploader("Students Master File (CSV/XLSX)", type=["csv", "xlsx"], key="admin_students_master")
        if master_student_file is not None and st.button("Sync Students Master"):
            mdf = _read_tabular_upload(master_student_file)
            cnt = db.upsert_master_students_df(mdf, actor=admin_user)
            st.success(f"Upserted {cnt} master students.")

    st.markdown("### 2. Approve Student Intake Staging & Commit to `students`")
    staging_df = db.read_staging(run_id)
    if not staging_df.empty:
        st.dataframe(staging_df, use_container_width=True, hide_index=True)
        pending_ids = staging_df[staging_df["validation_status"] == "PENDING_APPROVAL"]["id"].tolist()
        if pending_ids and st.button("Approve All Matched Pending Rows"):
            updated = db.set_staging_approval(pending_ids, "APPROVED", actor=admin_user)
            st.success(f"Approved {updated} staging rows.")
            st.rerun()

        override_text = st.text_input("Override Reg_Nos (comma-separated, e.g. for LEFT/WITHDRAWN exceptions)")
        override_reason = st.text_input("Override Reason", value="Approved academic exception")
        if st.button("Commit APPROVED Roster to `students` Table"):
            regs = [x.strip() for x in override_text.split(",") if x.strip()]
            committed = db.commit_approved_staging_to_students(
                run_id, actor=admin_user, override_reg_nos=regs, override_reason=override_reason
            )
            st.success(f"Committed {committed} students into run {run_id}.")

    st.markdown("### 3. Export Verified Excel (.xlsx) Snapshot & Bind PDF Hash")
    excel_bytes = db.build_verified_excel_bytes(run_id)
    st.download_button(
        "Download Verified Scheduler Excel (.xlsx)",
        excel_bytes,
        file_name=f"{run_id}_verified_students.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    )
    if st.button("Bind Excel Snapshot Hash & Lock Run"):
        h = db.bind_run_excel_hash(run_id, excel_bytes, actor=admin_user)
        db.lock_review_run(run_id, actor=admin_user)
        st.success(f"Locked run {run_id} with Excel SHA-256: {h[:16]}...")

    pdf_file = st.file_uploader("Upload Scheduler-Generated Official PDF", type=["pdf"], key="admin_pdf_upload")
    if pdf_file is not None:
        pdf_bytes = pdf_file.getvalue()
        st.info(f"SHA-256: `{db.sha256_bytes(pdf_bytes)}`")
        if st.button("Bind PDF Hash & Import Panels"):
            db.bind_run_pdf_hash(run_id, pdf_bytes, pdf_file.name, actor=admin_user)
            panels_df, parsed_students_df = parse_schedule_pdf(pdf_bytes)
            p_cnt = db.upsert_panels_df(run_id, panels_df, actor=admin_user)
            st.success(f"Bound PDF hash and upserted {p_cnt} panels (parsed {len(parsed_students_df)} student lines).")

    st.markdown("### 4. Consolidated Summary")
    st.dataframe(db.read_consolidated_summary(run_id), use_container_width=True, hide_index=True)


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

    scoped = (
        students_df[students_df["panel_no"].astype(str).str.upper() == identifier]
        if role == "Panel"
        else students_df[students_df["guide_erp"].astype(str).map(db.norm_erp) == db.norm_erp(identifier)]
    )
    if scoped.empty:
        st.info(f"No students mapped to {identifier} in run {run_id}.")
        return

    for _, row in scoped.iterrows():
        reg = row["reg_no"]
        cols = st.columns([2, 3, 2, 2, 2])
        cols[0].write(f"**{reg}**")
        cols[1].write(row["student_name"])
        status = cols[2].selectbox("Status", ["PRESENT", "AB"], key=f"st_{role}_{reg}")
        marks = cols[3].number_input("Marks", min_value=0.0, max_value=100.0, value=0.0, disabled=(status == "AB"), key=f"mk_{role}_{reg}")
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
    sub_upload = st.file_uploader("Verified Excel/CSV (optional; defaults to DB Excel export)", type=["xlsx", "csv"], key=f"sub_{mode}")
    fac_upload = st.file_uploader("Faculty / Prior Workbook (optional)", type=["xlsx", "csv"], key=f"fac_{mode}")

    if st.button(f"Run {mode} Pipeline", key=f"run_{mode}"):
        out_dir = Path(tempfile.mkdtemp(prefix=f"vit_score_{mode.lower()}_"))
        adapter = _StreamlitSchedulerAdapter(out_dir)
        if sub_upload is not None:
            adapter.sub_file_path = _write_temp_upload(sub_upload, Path(sub_upload.name).suffix)
        else:
            p_xlsx = out_dir / f"{run_id}_verified_students.xlsx"
            p_xlsx.write_bytes(db.build_verified_excel_bytes(run_id))
            adapter.sub_file_path = str(p_xlsx)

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


def _render_help_menu() -> None:
    st.subheader("Help & Column Reference Guide")
    st.dataframe(
        pd.DataFrame(
            [
                {"Table": "guides", "Columns": "Guide_ERP, Guide_Name, Guide_Email, is_active"},
                {"Table": "master_students", "Columns": "Reg_No, Student_Name, Programme, Enrollment_Status"},
                {"Table": "student_intake_staging", "Columns": "run_id, reg_no, project_type, project_title, guide_erp, validation_status"},
                {"Table": "students", "Columns": "run_id, reg_no, student_name, programme, project_title, panel_no, guide_erp, eligibility_override"},
                {"Table": "panel_marks / guide_marks", "Columns": "run_id, panel_no/guide_erp, reg_no, status, total_marks (NULL for AB), locked"},
            ]
        ),
        use_container_width=True,
        hide_index=True,
    )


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
            "Student Intake",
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
        _render_student_intake_tab(run_id)
    with tabs[2]:
        _render_otp_mark_entry(run_id, "Panel")
    with tabs[3]:
        _render_otp_mark_entry(run_id, "Guide")
    with tabs[4]:
        _render_scheduler_tab(run_id, "Review-1")
    with tabs[5]:
        _render_scheduler_tab(run_id, "FAT")
    with tabs[6]:
        _render_help_menu()


if __name__ == "__main__":
    main()
