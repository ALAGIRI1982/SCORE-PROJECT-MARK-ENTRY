"""Guide-change approvals and optional assignment audit; no separate selection window."""
from datetime import datetime
import streamlit as st
from erp_ids import display_erp, display_erp_frame, display_erp_labels
import admin_auth
import guide_selection_backend as gs


def render_assignment_audit():
    """Retain the existing audit download without a separate admin tab."""
    admin_auth.require_admin()
    st.caption("Guide assignments are automatic. This optional report records final mappings and change-request history.")
    if st.button("Prepare Guide Assignment Audit", key="gs_prepare_audit"):
        try:
            st.session_state["gs_assignment_audit"] = gs.export_final_workbook()
        except Exception as exc:
            st.session_state.pop("gs_assignment_audit", None)
            st.error(f"Audit could not be prepared: {exc}")
    if data := st.session_state.get("gs_assignment_audit"):
        st.download_button("Download Guide Assignment Audit (.xlsx)", data=data,
            file_name=f"Guide_Selection_Final_{datetime.now():%Y%m%d_%H%M}.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            key="gs_download_audit")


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
        import portal_cache as pc
        pending = pc.guide_requests(guide_erp)
        if pending.empty:
            st.info("No pending guide-change requests.")
        else:
            st.dataframe(display_erp_frame(pending), use_container_width=True, hide_index=True)
            for row in pending.to_dict("records"):
                with st.container(border=True):
                    st.write(f"**Request #{row['req_id']} · {row['student_name']} ({row['student_reg_no']})**")
                    st.write(f"Programme: {row['programme']} · Previous guide: {display_erp_labels(row['old_guide_name'])} ({display_erp(row['old_guide_erp'])})")
                    note = st.text_input("Response note (optional)", key=f"gs_note_{row['req_id']}")
                    a, r = st.columns(2)
                    with a:
                        if st.button("Accept", key=f"gs_accept_{row['req_id']}", type="primary"):
                            try:
                                gs.respond_to_change(row["req_id"], guide_erp, True, note)
                                pc.invalidate_mapping()
                                st.success("Request approved; final guide assignment updated.")
                                st.rerun()
                            except Exception as exc:
                                st.error(str(exc))
                    with r:
                        if st.button("Reject", key=f"gs_reject_{row['req_id']}"):
                            try:
                                gs.respond_to_change(row["req_id"], guide_erp, False, note)
                                pc.guide_requests.clear()
                                st.success("Request rejected; original assignment retained.")
                                st.rerun()
                            except Exception as exc:
                                st.error(str(exc))


def render():
    """Compatibility entry point for previous integrations; no separate login."""
    render_guide_requests()


if __name__ == "__main__":
    render_guide_requests()
