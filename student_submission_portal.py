"""Student project submission and administration, backed exclusively by Supabase."""
import io
import time
import pandas as pd
import streamlit as st
from fpdf import FPDF
import db
import submission_backend as sb
import guide_selection_backend as guide_db
import admin_auth
import portal_cache as pc
from portal_performance import measure
from file_contracts import submission_excel_bytes, PROGRAMME_CODES, programme_from_register, known_programme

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


@st.cache_data(ttl=15,show_spinner=False)
def get_submissions_df():
    return sb.read_submissions()

def read_portal_open():
    try:
        return sb.read_portal_open()
    except Exception:
        return False

@st.cache_data(ttl=15,show_spinner=False)
def is_portal_open():
    return read_portal_open()

def set_portal_open(is_open,updated_by):
    sb.set_portal_open(is_open,updated_by)
    is_portal_open.clear()

def safe_excel(frame):
    out=io.BytesIO()
    with pd.ExcelWriter(out,engine="openpyxl") as writer:
        frame.to_excel(writer,index=False,sheet_name="Student_Access_Codes")
        ws=writer.sheets["Student_Access_Codes"]
        for cells in ws.iter_rows(min_row=2):
            for cell in cells:
                if cell.value is not None:
                    cell.data_type="s"
    return out.getvalue()

def generate_receipt_pdf(receipt):
    def safe(value):
        return str(value).encode("latin-1","replace").decode("latin-1")
    pdf=FPDF()
    pdf.add_page()
    pdf.set_auto_page_break(auto=True,margin=15)
    pdf.set_font("Helvetica","B",15)
    pdf.multi_cell(0,9,"VIT SCORE - PROJECT SUBMISSION RECEIPT",align="C")
    pdf.ln(5)
    pdf.set_font("Helvetica","",11)
    for label,key in (("Submitted at (IST)","timestamp"),("Programme","programme"),
                      ("Register Number","reg_no"),("Student Name","name"),("Project Type","project_type"),
                      ("Project Title","project_title"),("Domain","domain"),("Current Guide","guide"),
                      ("Guide ERP ID","guide_erp_id")):
        pdf.multi_cell(0,7,safe(f"{label}: {receipt[key]}"))
        pdf.set_x(pdf.l_margin)
    pdf.ln(4)
    pdf.multi_cell(0,7,"Your submission is recorded. Sign in to the project portal for the latest guide assignment and abstract.")
    return bytes(pdf.output())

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



def _show_abstract(reg, credential=None, admin=False):
    # PDFs are fetched only when requested, never bundled into roster reads.
    key=f"{'adm' if admin else 'student'}_abstract_{reg}"
    if st.button("Prepare abstract PDF",key=key+"_prepare"):
        if admin:
            admin_auth.require_admin()
        st.session_state[key]=sb.read_abstract(reg,credential,admin=admin)
    result=st.session_state.get(key)
    if result:
        st.download_button("Download abstract PDF",data=result[1],file_name=result[0],
                           mime="application/pdf",key=key+"_download")

def _controls():
    if st.button("Prepare Student Submission File",key="adm_prepare_student_submissions",type="primary"):
        st.session_state.pop("admin_submission_export",None)
        with st.spinner("Preparing student submission file..."),measure("student submission export"):
            get_submissions_df.clear()
            st.session_state["admin_submission_export"]=submission_excel_bytes(sb.read_submissions())
    if st.session_state.get("admin_submission_export"):
        st.caption("Prepared snapshot — prepare again after new submissions or guide changes.")
        st.download_button("Download Student Submission File (.xlsx)",data=st.session_state["admin_submission_export"],
                           file_name="Student_Submission_File.xlsx",type="primary",key="adm_download_student_submissions")
    st.subheader("Portal Submission Control")
    st.caption("Controls new project submissions only. Existing students can still sign in.")
    portal_currently_open=is_portal_open()
    if st.button("Stop Accepting Submissions" if portal_currently_open else "Re-Open Submissions",key="adm_toggle_submissions"):
        set_portal_open(not portal_currently_open,admin_auth.actor()); st.rerun()
    st.subheader("Guide Change Request Control")
    enabled=pc.guide_change_enabled()
    st.write(f"**Guide Change Requests:** {'ENABLED' if enabled else 'DISABLED'}")
    st.caption("Disabling new requests does not prevent decisions on existing requests.")
    if st.button("Disable Guide Change Requests" if enabled else "Enable Guide Change Requests",key="adm_toggle_guide_change"):
        guide_db.set_guide_change_requests_enabled(not enabled,admin_auth.actor())
        pc.guide_change_enabled.clear(); st.rerun()

def _access_codes():
    st.subheader("Student Access Codes")
    st.caption("Generate codes for students without a code. Distribute each code privately to the corresponding student. DOB remains optional.")
    if st.button("Generate missing access codes",key="adm_issue_codes"):
        admin_auth.require_admin()
        st.session_state.pop("adm_access_codes",None)
        codes=sb.issue_access_codes(admin_auth.actor())
        if codes.empty:
            st.info("All eligible students already have codes.")
        else:
            st.session_state["adm_access_codes"]=safe_excel(codes)
            st.success(f"Generated {len(codes)} new codes. Download and distribute securely now.")
    with st.form("adm_reset_student_code"):
        reg=st.text_input("Register Number — reset a lost code")
        confirm=st.checkbox("Invalidate this student's previous code and sessions")
        reset=st.form_submit_button("Reset access code")
    if reset:
        if not confirm or not reg.strip():
            st.error("Enter a Register Number and confirm the reset.")
        else:
            st.session_state.pop("adm_access_codes",None)
            codes=sb.issue_access_codes(admin_auth.actor(),reg)
            st.session_state["adm_access_codes"]=safe_excel(codes)
            st.success("New code generated. The old code is invalid.")
    if st.session_state.get("adm_access_codes"):
        st.download_button("Download access codes (.xlsx)",data=st.session_state["adm_access_codes"],
                           file_name="Student_Access_Codes.xlsx",key="adm_codes_download",type="primary")
        if st.button("Clear access code download",key="adm_clear_codes"):
            st.session_state.pop("adm_access_codes",None); st.rerun()

def _legacy_import():
    st.subheader("Import previous submission records (one time)")
    st.info("Before opening the Supabase-only portal, import an offline Excel or CSV export of prior submissions, if any. Upload faculty and student masters first. Existing database submissions and approved mappings are not overwritten.")
    uploaded=st.file_uploader("Previous submission export",type=["xlsx","csv"],key="adm_legacy_file")
    st.caption("Required: the eight Student Submission File columns. Abstract_Link is optional; old PDF links are retained but PDFs are not automatically copied.")
    if st.button("Import previous submissions",key="adm_import_legacy",disabled=uploaded is None):
        admin_auth.require_admin()
        if sb.read_portal_open():
            st.error("Close new submissions before importing legacy records.")
        else:
            count,skipped=sb.import_legacy_submissions(uploaded.getvalue(),uploaded.name,admin_auth.actor())
            get_submissions_df.clear()
            pc.invalidate_mapping()
            st.session_state.pop("admin_submission_export",None)
            st.success(f"Imported {count} submissions; skipped {skipped} already recorded.")

def _admin():
    admin_auth.require_admin()
    st.subheader("Student Submissions")
    if st.button("Refresh Data",key="adm_refresh_submissions"):
        get_submissions_df.clear(); is_portal_open.clear()
        pc.invalidate(pc.active_students,pc.submission_assignments,pc.guide_change_enabled)
        st.session_state.pop("admin_submission_export",None)
    workspace=st.radio("Submission Administration",["Control & Export","Registration Progress","Guide Assignment Audit",
                       "Student Access Codes","Import Previous Submissions"],horizontal=True,key="adm_submission_workspace")
    if workspace=="Control & Export":
        _controls()
    elif workspace=="Guide Assignment Audit":
        from guide_selection_portal import render_assignment_audit
        render_assignment_audit()
    elif workspace=="Student Access Codes":
        _access_codes()
    elif workspace=="Import Previous Submissions":
        _legacy_import()
    else:
        # Read the approved mapping fresh, not old registration data.
        sub_df=sb.read_submissions()
        summary,pending=build_programme_analytics(list(PROGRAMME_CODES),sub_df)
        total=int(summary["Total Students"].sum())
        registered=int(summary["Registered"].sum())
        c1,c2,c3,c4=st.columns(4)
        c1.metric("Total Students",total); c2.metric("Registered",registered)
        c3.metric("Non-Registered",total-registered)
        c4.metric("Completion",f"{100*registered/total if total else 0:.1f}%")
        st.dataframe(summary,use_container_width=True,hide_index=True)
        view=st.radio("Registration Status",["Registered Students","Non-Registered Students"],horizontal=True)
        frame=sub_df if view=="Registered Students" else pending
        prog=st.selectbox("Programme",["All Programmes"]+sorted(frame["Programme"].astype(str).unique().tolist()))
        if prog!="All Programmes":
            frame=frame[frame["Programme"]==prog]
        st.dataframe(frame,use_container_width=True,hide_index=True)
        if view=="Registered Students" and not frame.empty:
            reg=st.selectbox("Select student to download abstract",frame["Register_Number"].tolist())
            row=frame.loc[frame["Register_Number"]==reg].iloc[0]
            if row["Has_PDF"]:
                _show_abstract(reg,admin=True)
            else:
                if row["Legacy_Abstract_Link"]:
                    st.link_button("Open previously uploaded abstract",row["Legacy_Abstract_Link"])
                with st.form(f"adm_legacy_abstract_{reg}"):
                    old_pdf=st.file_uploader("Copy previous abstract into Supabase (PDF, maximum 5 MB)",type=["pdf"])
                    save_pdf=st.form_submit_button("Save previous abstract")
                if save_pdf:
                    admin_auth.require_admin()
                    if old_pdf is None:
                        st.error("Select a PDF first.")
                    else:
                        sb.attach_legacy_abstract(reg,old_pdf.getvalue(),admin_auth.actor())
                        get_submissions_df.clear(); st.rerun()

def _logout_student():
    for key in list(st.session_state):
        if key.startswith(("student_abstract_","submission_","student_identity_")):
            st.session_state.pop(key,None)

def _student():
    auth=st.session_state.get("submission_auth")
    if auth and time.time()-auth.get("at",0)>=1800:
        _logout_student(); auth=None
    if not auth:
        with st.form("student_identity_form",clear_on_submit=True):
            reg_no=st.text_input("Register Number *",placeholder="Example: 24MCA0001").strip().upper()
            code=st.text_input("Student Access Code *",type="password")
            st.caption("Use the individual code provided by your project coordinator. Programme is derived from the Register Number.")
            verify=st.form_submit_button("Verify Identity",type="primary")
        if verify:
            try:
                identity=sb.authenticate_student(reg_no,code)
                identity["at"]=time.time()
                st.session_state["submission_auth"]=identity
                st.rerun()
            except (ValueError,PermissionError) as exc:
                st.error(str(exc))
        return
    reg,credential=auth["reg_no"],auth["credential"]
    if st.button("Student Logout",key="submission_logout"):
        _logout_student(); st.rerun()
    try:
        r=sb.student_receipt(reg,credential)
    except PermissionError:
        _logout_student()
        st.warning("Student access has changed. Sign in again.")
        return
    student={"reg_no":reg,"name":auth["name"]}
    derived_programme = programme_from_register(student["reg_no"])
    st.success(f"Verified: {student['name']} | {reg} | {derived_programme}")
    if r:
        st.subheader("Project Submission Receipt")
        for label,key in (("Submitted at","timestamp"),("Project title","project_title"),("Domain","domain"),
                          ("Project type","project_type"),("Current guide","guide"),("Guide ERP ID","guide_erp_id")):
            st.write(f"**{label}:** {r[key]}")
        if st.button("Prepare receipt",key="submission_prepare_receipt"):
            st.session_state["submission_receipt_pdf"]=generate_receipt_pdf(r)
            st.session_state["submission_receipt_key"]=(reg,r["guide_erp_id"],r["guide"])
        if st.session_state.get("submission_receipt_key")== (reg,r["guide_erp_id"],r["guide"]):
            st.download_button("Download Official Receipt (PDF)",data=st.session_state["submission_receipt_pdf"],
                               file_name=f"Receipt_{reg}.pdf",mime="application/pdf")
        if r["has_pdf"]:
            _show_abstract(reg,credential)
        elif r["legacy_abstract_link"]:
            st.link_button("Open previously uploaded abstract",r["legacy_abstract_link"])
        st.subheader("Request Guide Change")
        if st.session_state.get("submission_request_notice"):
            st.success(st.session_state.pop("submission_request_notice"))
        requests=sb.student_change_requests(reg,credential)
        if not requests.empty:
            st.dataframe(requests,hide_index=True,use_container_width=True)
        if not requests.empty and (requests["Status"]=="PENDING").any():
            st.info("Your request is awaiting a decision from the requested guide.")
            return
        if not pc.guide_change_enabled():
            st.info("New guide-change requests are currently disabled by the administrator.")
        else:
            available=pc.active_guides()
            available=available[available.guide_erp!=r["guide_erp_id"]]
            if available.empty:
                st.info("No other active guides are available.")
            else:
                target=st.selectbox("Requested new guide",list(available.itertuples(index=False)),
                                    format_func=lambda x:f"{x.guide_name} ({x.guide_erp})")
                if st.button("Submit Guide Change Request",key="submission_submit_change",type="primary"):
                    req=sb.request_change(reg,credential,target.guide_erp)
                    pc.guide_requests.clear()
                    st.session_state["submission_request_notice"]=f"Request #{req} sent. Your guide changes only after approval."
                    st.rerun()
        return
    if not is_portal_open():
        st.info("New submissions are closed. You can return once the administrator opens them.")
        return
    guides=pc.active_guides()
    if guides.empty:
        st.warning("No active faculty guides are available.")
        return
    st.subheader("Project Details & Abstract")
    with st.form("project_submission_form"):
        project_type=st.radio("Project Type",["In-House","Internship"],horizontal=True)
        title=st.text_input("Project Title *")
        domain=st.text_input("Domain *")
        guide=st.selectbox("Faculty Guide",list(guides.itertuples(index=False)),
                           format_func=lambda x:f"{x.guide_name} ({x.guide_erp})")
        pdf=st.file_uploader("Project Abstract (PDF, maximum 5 MB)",type=["pdf"])
        submit=st.form_submit_button("Submit Project",type="primary")
    if submit:
        if pdf is None:
            st.error("Upload your project abstract PDF.")
        else:
            prog = programme_from_register(student["reg_no"])
            with st.spinner("Saving project and PDF to Supabase..."),measure("student project save"):
                sb.submit_project(reg,credential,guide.guide_erp,project_type,title,domain,pdf.getvalue())
            get_submissions_df.clear(); pc.invalidate_mapping()
            st.rerun()

_admin_view=st.session_state.get("vit_active_section")=="Admin Submissions"
if is_portal_open():
    st.success("Submissions: OPEN")
else:
    st.info("Submissions: CLOSED")
try:
    if _admin_view:
        _admin()
    else:
        _student()
except (ValueError,PermissionError) as exc:
    st.error(str(exc))
except Exception:
    st.error("The project database could not complete this operation. Refresh and verify the saved record before retrying.")
