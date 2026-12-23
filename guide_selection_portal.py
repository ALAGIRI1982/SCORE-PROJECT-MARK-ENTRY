"""Guide selection controls inside the Admin Dashboard and authenticated Guide Mark Entry."""
from datetime import datetime, timedelta
from zoneinfo import ZoneInfo
import streamlit as st
import admin_auth
import guide_selection_backend as gs


def _admin_actor():
    return admin_auth.actor()


def render_admin():
    admin_auth.require_admin()
    gs.ensure_guide_selection_schema()
    st.subheader("Selection window")
    ist = ZoneInfo("Asia/Kolkata")
    cfg = gs.get_window()
    c1, c2 = st.columns(2)
    with c1:
        st.write("Status: " + ("OPEN" if cfg.get("is_open") else "CLOSED"))
        deadline_default = cfg.get("deadline_ts")
        if deadline_default is None:
            deadline_default = datetime.now(ist) + timedelta(days=7)
        if getattr(deadline_default, "tzinfo", None):
            deadline_default = deadline_default.astimezone(ist).replace(tzinfo=None)
        deadline_date = st.date_input("Deadline date", value=deadline_default.date(), key="gs_deadline_date")
        deadline_time = st.time_input("Deadline time (IST)", value=deadline_default.time().replace(tzinfo=None), key="gs_deadline_time")
    with c2:
        post_approval = st.checkbox("Allow target-guide approval after deadline", value=bool(cfg.get("allow_post_deadline_guide_approval", False)), key="gs_post_deadline_approval")
        st.caption("Student selections and new change requests always stop at the deadline. This option only controls decisions on already-pending requests.")
    b1, b2 = st.columns(2)
    with b1:
        if st.button("Save & Open Selection", type="primary", key="gs_open_window"):
            try:
                gs.set_window(True, datetime.combine(deadline_date, deadline_time, tzinfo=ist), _admin_actor(), post_approval)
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



def render_guide_requests():
    """Render approvals using only the existing, unexpired guide OTP session."""
    st.subheader("Guide Change Requests")
    guide_erp = str(st.session_state.get("active_guide_erp", "") or "").strip()
    if guide_erp and datetime.now().timestamp() - (st.session_state.get("guide_login_at") or 0) >= 1800:
        guide_erp = ""
        for key in ("active_guide_erp", "active_guide_email", "active_guide_name", "guide_login_at"):
            st.session_state.pop(key, None)
    if not (guide_erp and st.session_state.get("active_guide_email")):
        st.info("Please verify your guide login in Guide Mark Entry to view and respond to requests.")
    else:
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


def render():
    """Compatibility entry point for previous integrations; no separate login."""
    render_guide_requests()


if __name__ == "__main__":
    render_guide_requests()
