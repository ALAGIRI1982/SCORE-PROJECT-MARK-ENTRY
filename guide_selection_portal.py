"""Additive Streamlit UI for Admin, Student and Guide guide-selection tasks."""
from __future__ import annotations

from datetime import datetime, timedelta
from io import BytesIO

import pandas as pd
import streamlit as st

import guide_selection_backend as gs


def _admin_actor() -> str:
    return str(st.session_state.get("admin_username") or st.session_state.get("admin_user") or "admin")


def render() -> None:
    gs.ensure_guide_selection_schema()
    st.title("🎓 Student Guide Selection")
    st.caption("Database-backed guide selection. Existing project submission and evaluation workflows remain separate.")

    admin_ok = bool(st.session_state.get("admin_logged_in", False))
    guide_erp = str(st.session_state.get("active_guide_erp", "") or "").strip()

    admin_tab, guide_tab = st.tabs(["🔐 Admin", "👨‍🏫 Guide"])

    with admin_tab:
        if not admin_ok:
            st.info("Please sign in through the existing Admin Setup area before using admin controls here.")
        else:
            st.subheader("Master data import")
            left, right = st.columns(2)
            with left:
                students_file = st.file_uploader("Consolidated Students Excel (.xlsx)", type=["xlsx"], key="gs_students_xlsx")
                if st.button("Validate & Import Students", key="gs_import_students", type="primary"):
                    if not students_file:
                        st.error("Choose a student Excel file first.")
                    else:
                        try:
                            count = gs.import_students(students_file.getvalue(), _admin_actor())
                            st.success(f"Imported/updated {count} student records.")
                        except Exception as exc:
                            st.error(str(exc))
            with right:
                guides_file = st.file_uploader("Consolidated Guides Excel (.xlsx)", type=["xlsx"], key="gs_guides_xlsx")
                if st.button("Validate & Import Guides", key="gs_import_guides", type="primary"):
                    if not guides_file:
                        st.error("Choose a guide Excel file first.")
                    else:
                        try:
                            count = gs.import_guides(guides_file.getvalue(), _admin_actor())
                            st.success(f"Imported/updated {count} guide records.")
                        except Exception as exc:
                            st.error(str(exc))

            st.divider()
            st.subheader("Selection window")
            cfg = gs.get_window()
            c1, c2 = st.columns(2)
            with c1:
                opened = st.toggle("Selection window OPEN", value=bool(cfg.get("is_open")), key="gs_window_open")
                deadline_default = cfg.get("deadline_ts")
                if deadline_default is None:
                    deadline_default = datetime.now() + timedelta(days=7)
                if getattr(deadline_default, "tzinfo", None):
                    deadline_default = deadline_default.astimezone().replace(tzinfo=None)
                deadline_date = st.date_input("Deadline date", value=deadline_default.date(), key="gs_deadline_date")
                deadline_time = st.time_input("Deadline time", value=deadline_default.time().replace(tzinfo=None), key="gs_deadline_time")
            with c2:
                post_approval = st.checkbox("Allow target-guide approval after deadline", value=bool(cfg.get("allow_post_deadline_guide_approval", False)), key="gs_post_deadline_approval")
                st.caption("Student selections and new change requests always stop at the deadline. This option only controls decisions on already-pending requests.")
            b1, b2 = st.columns(2)
            with b1:
                if st.button("Save & Open Selection", type="primary", key="gs_open_window"):
                    try:
                        gs.set_window(True, datetime.combine(deadline_date, deadline_time), _admin_actor(), post_approval)
                        st.success("Selection window opened.")
                        st.rerun()
                    except Exception as exc:
                        st.error(str(exc))
            with b2:
                if st.button("STOP Selection", key="gs_stop_window"):
                    try:
                        gs.set_window(False, None, _admin_actor(), post_approval)
                        st.warning("Selection window stopped. New selections and change requests are blocked.")
                        st.rerun()
                    except Exception as exc:
                        st.error(str(exc))

            st.divider()
            st.subheader("Final Excel export")
            try:
                export = gs.export_final_workbook()
                st.download_button("⬇️ Download Final Assignments + Request Audit (.xlsx)", data=export,
                    file_name=f"Guide_Selection_Final_{datetime.now():%Y%m%d_%H%M}.xlsx",
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
            except Exception as exc:
                st.warning(f"Export will be available after the database migration is applied: {exc}")

    with guide_tab:
        if not guide_erp:
            st.info("Please log in through the existing Guide Mark Entry area first. The existing guide OTP login is reused.")
        else:
            st.success(f"Signed in guide: {st.session_state.get('active_guide_name', guide_erp)} ({guide_erp})")
            pending = gs.guide_pending_requests(guide_erp)
            if pending.empty:
                st.info("No pending guide-change requests.")
            else:
                st.dataframe(pending, use_container_width=True, hide_index=True)
                for row in pending.to_dict("records"):
                    with st.container(border=True):
                        st.write(f"**Request #{row['req_id']} · {row['student_name']} ({row['student_reg_no']})**")
                        st.write(f"Programme: {row['programme']} · Previous guide: {row['old_guide_name']} ({row['old_guide_erp']})")
                        note = st.text_input("Response note (optional)", key=f"gs_note_{row['req_id']}")
                        a, r = st.columns(2)
                        with a:
                            if st.button("Accept", key=f"gs_accept_{row['req_id']}", type="primary"):
                                try:
                                    gs.respond_to_change(row["req_id"], guide_erp, True, note)
                                    st.success("Request approved; final guide assignment updated.")
                                    st.rerun()
                                except Exception as exc:
                                    st.error(str(exc))
                        with r:
                            if st.button("Reject", key=f"gs_reject_{row['req_id']}"):
                                try:
                                    gs.respond_to_change(row["req_id"], guide_erp, False, note)
                                    st.success("Request rejected; original assignment retained.")
                                    st.rerun()
                                except Exception as exc:
                                    st.error(str(exc))




def render_registration_guide_selection(
    reg_no: str,
    guide_map: dict[str, dict[str, str]],
    key_prefix: str = "reg_guide_sel",
) -> tuple[str, dict[str, str]]:
    """Render guide selection as part of student registration.

    Returns (selected_guide_label, guide_info_dict).
    """
    reg_clean = str(reg_no or "").strip().upper()
    labels = list(guide_map.keys())
    if not labels:
        return "", {"name": "", "erp_id": "", "email": ""}

    default_idx = 0
    existing_assignment = None
    if reg_clean:
        try:
            existing_assignment = gs.student_assignment(reg_clean)
        except Exception:
            existing_assignment = None

    if existing_assignment:
        existing_erp = str(existing_assignment.get("guide_erp") or "").strip()
        existing_name = str(existing_assignment.get("guide_name") or "").strip()
        for idx, lbl in enumerate(labels):
            info = guide_map[lbl]
            if (existing_erp and info.get("erp_id") == existing_erp) or (
                existing_name and info.get("name") == existing_name
            ):
                default_idx = idx
                break
        st.info(
            f"Registered guide on file: **{existing_assignment.get('guide_name', '')}** "
            f"({existing_assignment.get('guide_erp', '')}). You can confirm or change it below."
        )

    selected_label = st.selectbox(
        "👩‍🏫 Project Guide (Part of Student Registration — Name & ERP ID)",
        labels,
        index=default_idx,
        key=f"{key_prefix}_selectbox",
    )
    guide_info = guide_map.get(
        selected_label,
        {"name": selected_label, "erp_id": "", "email": ""},
    )
    return selected_label, guide_info


if __name__ == "__main__":
    render()
