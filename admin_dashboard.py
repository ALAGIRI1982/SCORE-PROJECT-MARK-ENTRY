"""The only administrator workspace: imports, help, submissions and existing tools."""
from pathlib import Path
import runpy

import pandas as pd
import streamlit as st

import admin_auth
from admin_help import render_context, render_manual
from input_templates import download_excel_template, render_all_excel_templates
from file_contracts import FILE_FORMATS, SUBMISSION_COLUMNS
from portal_navigation import ADMIN_TASKS, TASK_LABELS, initial_admin_section, navigation_cards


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
                st.caption("Upload all faculty once. Guides use this same list; Review 1 can reuse it for panel scheduling. ERP ID must be numeric; rank is stored as supplied.")
            else:
                st.caption("Register_Number and Student_Name are required. DOB may be blank or omitted.")
            download_excel_template(key, f"master_{key}")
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
    render_all_excel_templates()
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

    # Keep one authenticated administrator session and expose only related
    # tasks. Internal workspace strings remain unchanged for the old modules.
    section_key = "admin_section_v2"
    old_workspace = st.session_state.get("unified_admin_workspace")
    if st.session_state.get(section_key) not in ADMIN_TASKS:
        st.session_state[section_key] = initial_admin_section(
            old_workspace, st.session_state.get("adm_mark_eval_section")
        )
    section = navigation_cards("Admin Workspace", list(ADMIN_TASKS), key=section_key)
    tasks = ADMIN_TASKS[section]
    if len(tasks) == 1:
        workspace = tasks[0]
    else:
        task_key = f"admin_task_{section.lower().replace(' ', '_')}_v2"
        if st.session_state.get(task_key) not in tasks:
            st.session_state[task_key] = old_workspace if old_workspace in tasks else tasks[0]
        workspace = navigation_cards("Task", tasks, format_func=lambda v: TASK_LABELS.get(v, v), key=task_key, compact=True)
    st.session_state["unified_admin_workspace"] = workspace
    st.session_state["unified_mark_section_group"] = section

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
