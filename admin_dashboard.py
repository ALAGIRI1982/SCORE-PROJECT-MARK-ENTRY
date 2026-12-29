"""The only administrator workspace: imports, help, submissions and existing tools."""
from pathlib import Path
import runpy

import pandas as pd
import streamlit as st

import admin_auth
from admin_help import render_context, render_manual
from file_contracts import FILE_FORMATS, SUBMISSION_COLUMNS


def render_master_uploads():
    admin_auth.require_admin()
    import guide_selection_backend as gs
    import portal_cache as pc
    from portal_performance import measure
    st.subheader("Input file uploads")
    render_context("setup")
    st.caption("Excel (.xlsx) or CSV. Uploads update existing master records by ID; they do not delete other records or guide assignments.")
    for label, importer, key in (
        ("Faculty List", gs.import_guides, "faculty"),
        ("Student List", gs.import_students, "student"),
    ):
        with st.container(border=True):
            st.markdown(f"**{label}**")
            if key == "faculty":
                st.caption("ERP ID should be digits only, e.g. 10889. Rank is stored as supplied.")
            else:
                st.caption("Register_Number and Student_Name are required. DOB may be blank or omitted.")
            uploaded = st.file_uploader(label, type=["xlsx", "csv"], key=f"adm_master_{key}",
                                        label_visibility="collapsed")
            if st.button(f"Save {label}", type="primary", key=f"adm_save_{key}", disabled=uploaded is None):
                try:
                    with st.spinner(f"Saving {label}…"), measure(f"master import {key}"):
                        count = importer(uploaded.getvalue(), admin_auth.actor(), uploaded.name)
                    pc.invalidate_master(key)
                    st.success(f"{label}: {count} record(s) saved.")
                except Exception as exc:
                    st.error(f"Upload failed: {exc}")


def render_help():
    admin_auth.require_admin()
    render_manual()
    st.subheader("Help Menu — Input file formats")
    st.table(pd.DataFrame([
        {"File Name": name, "Columns": ", ".join(columns), "Notes": notes}
        for name, columns, notes in FILE_FORMATS
    ]))
    st.caption("Use the first row for column headers. Keep identifiers and mobile numbers as text to retain leading zeros. Blank or omitted DOB is accepted. Programme is identified automatically from the Register Number during verification. No manual selection is required.")
    st.subheader("Student Submission File — Output")
    st.code(", ".join(SUBMISSION_COLUMNS), language=None)
    st.caption("Guide mapping is saved automatically during project submission. The export uses the current approved mapping; no separate selection window is required.")
    st.subheader("Student sign-in and existing submissions")
    st.write("After uploading the Student List, students can sign in with their Register Number. DOB is optional; if entered, it must match the stored DOB (DD/MM/YYYY or YYYY-MM-DD).")
    st.write("All new submissions and abstracts are stored in Supabase. If replacing an older portal, close submissions and import an offline export of the old submissions first using Import Previous Submissions. Existing guide mappings are preserved.")
    with st.expander("Existing scheduler-specific formats"):
        st.write("The Program Schedule File and Room File above are used for Review 1 and Review 2. The existing FAT scheduler still requires its two-session schedule and its External Examiner / Internal Examiner workbook. Review 2 also uses the Review 1 allocation workbook and the schedulers require the institutional logo.")


def render():
    # The workspace title is already rendered in the shared header by app.py.
    if "portal_reset_success" in st.session_state:
        count = st.session_state.pop("portal_reset_success")
        st.success(f"Portal reset complete. {count:,} records cleared. Please sign in again.")
    if not admin_auth.is_authenticated():
        admin_auth.render_login()
        return
    left, right = st.columns([4, 1], vertical_alignment="center")
    left.success(f"Signed in as {admin_auth.actor()}")
    if right.button("Logout", key="unified_admin_logout", use_container_width=True):
        admin_auth.logout()
        st.rerun()

    options = ["File Uploads", "Help Menu", "Student Submissions",
               "Review 1 & 2 Scheduler", "Final Review / FAT Scheduler", "Mark Evaluation", "Clear All Portal Data"]
    # Safely migrate a session whose previously selected admin tab was removed.
    if st.session_state.get("unified_admin_workspace") not in options:
        st.session_state["unified_admin_workspace"] = (
            "Student Submissions" if st.session_state.get("unified_admin_workspace") == "Guide Selection" else "File Uploads"
        )
    workspace = st.radio("Admin Workspace", options, horizontal=True, key="unified_admin_workspace")
    if workspace == "File Uploads":
        render_master_uploads()
    elif workspace == "Help Menu":
        render_help()
    elif workspace == "Student Submissions":
        st.session_state.vit_active_section = "Admin Submissions"
        runpy.run_path(str(Path(__file__).with_name("student_submission_portal.py")))
    elif workspace == "Clear All Portal Data":
        from portal_reset import render as render_reset
        render_reset()
    else:
        st.session_state.vit_active_section = "Admin Setup"
        st.session_state.unified_mark_workspace = workspace
        runpy.run_path(str(Path(__file__).with_name("mark_report.py")))
