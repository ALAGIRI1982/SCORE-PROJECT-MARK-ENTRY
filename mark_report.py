"""VIT SCORE Project Evaluation module.

Launched as a page by app.py; Supabase remains its own data store.
"""
# Configuration reference (kept in source code, not displayed to portal users):
# Required Streamlit secrets: DATABASE_URL, ADMIN_USER, ADMIN_PASS.
# Optional: OTP_SECRET, VIT_EMAIL_DOMAIN, SMTP_SERVER, SMTP_PORT,
# SMTP_EMAIL, SMTP_PASSWORD. Criteria workbook tabs: In-House,
# Off-Campus Internship, and Guide (or guide).
import io
import re
import html
import hmac
import time
import secrets
import smtplib
import hashlib
import math
import threading
from email.message import EmailMessage
from datetime import datetime
import pandas as pd
from erp_ids import display_erp, display_erp_frame, display_erp_labels, erp_text
import streamlit as st

import db
import admin_auth
from admin_help import render_context
from input_templates import download_excel_template, REVIEW2_WORKBOOK_NOTE
from portal_navigation import MARK_LABELS, mark_tasks, navigation_cards
from faculty_scheduler_input import faculty_scheduler_excel
import guide_selection_backend as guide_db


# -----------------------------------------------------------------------------
# Short-lived read cache: Streamlit reruns the active page after widget changes.
# These cached readers prevent repeated database round-trips while entering marks.
# Mutating workflows clear the relevant cache before refreshing the page.
# -----------------------------------------------------------------------------
import portal_cache as pc
from portal_performance import measure

_cached_get_active_review = pc.active_review
_cached_is_guide_entry_enabled = pc.guide_enabled
_cached_read_panels = pc.panels
_cached_read_students = pc.students
_cached_read_guide_roster = pc.guide_roster
_cached_read_guide_assignments = pc.guide_assignments
_cached_read_guides = pc.guides
_cached_read_criteria = pc.criteria
_cached_read_marks = pc.marks
_cached_read_submitted_panels = pc.panel_locks
_cached_read_submitted_guides = pc.guide_locks

def _clear_portal_read_cache() -> None:
    pc.invalidate_evaluation()


def _invalidate_saved_mark_cache(*, is_guide: bool, reg_nos: tuple[str, ...],
                                 review_name: str | None = None) -> None:
    """Refresh only the affected roster and the corresponding full marks report."""
    kwargs = {"is_guide": is_guide}
    if review_name is not None:
        kwargs["review_name"] = review_name
    try:
        _cached_read_marks.clear(**kwargs, reg_nos=reg_nos)
        _cached_read_marks.clear(**kwargs)
    except TypeError:
        # Older Streamlit versions may only support clearing the entire function.
        _cached_read_marks.clear()


def _marks_by_register(df: pd.DataFrame) -> dict:
    """Index saved records once instead of scanning the marks table per student."""
    records = {}
    for record in df.to_dict("records"):
        records.setdefault(db.norm_reg_no(record.get("Reg_No", "")), record)
    return records


def _guide_by_register(students: pd.DataFrame) -> dict[str, str]:
    """Canonical register -> current approved guide for scheduled students."""
    assignments = {}
    for row in students.to_dict("records"):
        reg = db.norm_reg_no(row.get("Reg_No", ""))
        guide = norm_erp(row.get("Guide_ERP", "")) or extract_erp_from_guide_text(row.get("Guide_Name", ""))
        if reg and guide:
            assignments[reg] = guide
    return assignments


def _guide_progress(students: pd.DataFrame, marks: pd.DataFrame, locks: pd.DataFrame) -> tuple[dict, dict, set]:
    """Count saved student records against the current scheduled guide mapping."""
    assignment_by_reg = _guide_by_register(students)
    totals = {}
    for guide in assignment_by_reg.values():
        totals[guide] = totals.get(guide, 0) + 1
    saved_regs = {db.norm_reg_no(reg) for reg in marks["Reg_No"]} if not marks.empty else set()
    counts = {}
    for reg in saved_regs:
        guide = assignment_by_reg.get(reg)
        if guide:
            counts[guide] = counts.get(guide, 0) + 1
    locked = {norm_erp(erp) for erp in locks["Guide_ERP"]} if not locks.empty else set()
    return totals, counts, locked


def _pending_guide_entries(students: pd.DataFrame, guides: pd.DataFrame,
                           marks: pd.DataFrame, locks: pd.DataFrame) -> pd.DataFrame:
    """Count guide progress by current student mapping, not original mark author.

    Preserve the same existing saved-row count semantics. A mark stays with
    its student, and the original recorded guide ERP stays in the mark record.
    """
    columns = ["Guide_ERP", "Guide_Name", "Guide_Email", "Evaluated / Total", "Status"]
    totals, counts, locked = _guide_progress(students, marks, locks)
    if not totals or guides.empty:
        return pd.DataFrame(columns=columns)
    rows = []
    for guide in guides.to_dict("records"):
        erp = norm_erp(guide.get("Guide_ERP", ""))
        total, evaluated = totals.get(erp, 0), counts.get(erp, 0)
        if not total:
            continue  # no current scheduled students, so nothing to post
        if erp in locked and evaluated >= total:
            continue
        rows.append({
            "Guide_ERP": guide.get("Guide_ERP", ""), "Guide_Name": guide.get("Guide_Name", ""),
            "Guide_Email": guide.get("Guide_Email", ""), "Evaluated / Total": f"{evaluated} / {total}",
            "Status": "LOCKED - Admin unlock required" if erp in locked else "PENDING",
        })
    return pd.DataFrame(rows, columns=columns)


def _build_guide_comment_rows(guide_students: pd.DataFrame, saved_comments: pd.DataFrame,
                              reviews_to_show: tuple[str, ...]) -> pd.DataFrame:
    """Combine scoped database remarks with roster metadata; never expose marks."""
    stu_meta_map = {}
    for row in guide_students.to_dict("records"):
        reg = db.norm_reg_no(row.get("Reg_No", ""))
        if not reg:
            continue
        stu_meta_map[reg] = {
            "Student_Name": str(row.get("Student_Name", "")).strip(),
            "Panel_No": norm_panel(row.get("Panel_No", "")),
            "Project_Type": normalize_project_type(row.get("Project_Type", TYPE_INHOUSE)),
            "Project_Title": str(row.get("Project_Title", "")).strip(),
        }
    by_review_reg = {
        (db.canonical_review_name(row["Review"]), db.norm_reg_no(row["Reg_No"])): row
        for row in saved_comments.to_dict("records")
    }
    rows = []
    for name in reviews_to_show:
        review = db.canonical_review_name(name)
        for reg in sorted(stu_meta_map):
            saved = by_review_reg.get((review, reg), {})
            rows.append({
                "Review": REVIEW_LABELS[review], "Reg_No": reg,
                **stu_meta_map[reg],
                "Status": str(saved.get("Status", "PENDING")).strip(),
                "Remarks": str(saved.get("Remarks", "")).strip(),
            })
    return pd.DataFrame(rows)


# -----------------------------------------------------------------------------
# Admin-integrated scheduling tools (backend allocation logic is kept separate)
# -----------------------------------------------------------------------------
import os
import tempfile
import zipfile
from pathlib import Path
from types import SimpleNamespace

# Scheduler libraries are imported only by their own workspace.
class _StreamlitSchedulerAdapter:
    """Small compatibility adapter for the original scheduler pipeline methods."""
    def __init__(self, output_dir):
        self.output_dir = output_dir
        self.logs = []
        self.progress_value = 0.0
        self.latest_panels = []
        self.latest_export_context = {}
        self.generate_btn = SimpleNamespace(configure=lambda **kwargs: None)
    def log(self, message):
        self.logs.append(str(message))
    def set_progress(self, value):
        self.progress_value = float(value)
    def after(self, delay, callback=None, *args):
        # Desktop-only popups/UI callbacks are intentionally not run in Streamlit.
        return None


def _scheduler_upload_path(uploaded, prefix):
    """Save an uploaded Streamlit file to a temporary path for the scheduler backend."""
    if uploaded is None:
        return None
    if not st.session_state.get('_scheduler_upload_dir'):
        st.session_state['_scheduler_upload_dir'] = tempfile.mkdtemp(prefix='vit_scheduler_uploads_')
    root = st.session_state['_scheduler_upload_dir']
    safe_name = re.sub(r'[^A-Za-z0-9._-]+', '_', uploaded.name or 'upload.bin')
    path = os.path.join(root, f'{prefix}_{safe_name}')
    with open(path, 'wb') as f:
        f.write(uploaded.getvalue())
    return path


def _scheduler_download_bundle(output_dir, title, key_prefix):
    """Package generated scheduler reports into a ZIP and expose individual downloads."""
    files = [p for p in Path(output_dir).glob('*') if p.is_file()]
    if not files:
        st.warning('The scheduler did not create output files. Review the processing log below.')
        return
    signature = (str(output_dir), tuple(sorted((p.name, p.stat().st_mtime_ns, p.stat().st_size) for p in files)))
    cache_key = f"adm_scheduler_bundle_{key_prefix}"
    cached = st.session_state.get(cache_key)
    if cached is None or cached[0] != signature:
        bundle = io.BytesIO()
        with measure("scheduler report ZIP packaging"):
            with zipfile.ZipFile(bundle, 'w', zipfile.ZIP_DEFLATED) as zf:
                for path in files:
                    zf.write(path, arcname=path.name)
        cached = (signature, bundle.getvalue())
        st.session_state[cache_key] = cached
    st.download_button(
        f'⬇️ Download all {title} reports (ZIP)',
        data=cached[1],
        file_name=f'{re.sub(r"[^A-Za-z0-9_-]+", "_", title)}_Reports.zip',
        mime='application/zip',
        key=f'{key_prefix}_download_zip',
        use_container_width=True,
    )
    if st.checkbox('Show individual generated files', key=f'{key_prefix}_show_files'):
        selected_file = st.selectbox('Generated report', files, format_func=lambda p: p.name,
                                     key=f'{key_prefix}_individual_report')
        st.download_button(
            f'⬇️ {selected_file.name}', selected_file.read_bytes(), file_name=selected_file.name,
            key=f'{key_prefix}_{selected_file.name}', use_container_width=True,
        )


def _show_scheduler_result(adapter, output_dir, title, key_prefix):
    """Display scheduler logs, a panel preview, and report downloads when all outputs exist."""
    if adapter.logs:
        st.text_area('Processing log', '\n'.join(adapter.logs), height=220, key=f'{key_prefix}_log')
    if adapter.latest_panels:
        preview_rows = []
        for p in adapter.latest_panels:
            preview_rows.append({
                'Panel': p.get('panel_no'), 'Programme': p.get('programme'),
                'Project Type': p.get('project_type'), 'Examiner': p.get('ie_name'),
                'Panel In-charge': p.get('pi_name'), 'Date': p.get('exam_date'),
                'Session': p.get('session_name', ''), 'Time': p.get('exam_time'),
                'Venue': p.get('venue'), 'Students/Projects': len(p.get('projects', [])),
            })
        st.subheader('Allocation preview')
        st.dataframe(pd.DataFrame(preview_rows).sort_values('Panel', kind='stable'), use_container_width=True, hide_index=True)
    expected_suffixes = ['_Panel_Schedule.pdf', '_Summary_Report.pdf', '_Panel_Schedule.docx', '_Summary_Report.docx', '_Allocation_Workbook.xlsx', '_Audit_Report.txt']
    complete = bool(adapter.latest_export_context) and all(any(p.name.endswith(suffix) for p in Path(output_dir).glob('*')) for suffix in expected_suffixes)
    if complete:
        st.success('Scheduling completed. All six reports are ready for download.')
        _scheduler_download_bundle(output_dir, title, key_prefix)
    elif adapter.logs:
        st.error('Scheduling did not complete all six reports. Check the processing log; partial files are not treated as a successful schedule.')


def _render_review_scheduler():
    try:
        import review_scheduler_backend as review_sched
        _scheduler_import_error_text = ""
    except Exception as exc:
        review_sched = None
        _scheduler_import_error_text = str(exc)
    """Render the Review 1/Review 2 scheduler form and run the selected review workflow."""
    if review_sched is None:
        st.error(f'Could not load Review 1 & 2 scheduler backend: {_scheduler_import_error_text}')
        return
    st.markdown('#### Review 1 & Review 2 Panel Scheduler')
    stage = navigation_cards('Review stage', ['Review-1 — create new panels', 'Review-2 — reuse Review-1 panels'], key='adm_review_stage', compact=True)
    # Stage-specific keys keep the Review-1 and Review-2 workbooks independent.
    # The institution logo is common to both stages, so it deliberately uses
    # one stable widget key and remains selected when the stage is switched.
    mode = 'Review-1' if stage.startswith('Review-1') else 'Review-2'
    render_context('review1' if mode == 'Review-1' else 'review2')
    stage_key = mode.lower().replace('-', '_')
    semester = st.text_input('Semester', key='adm_review_semester', placeholder='e.g. III Semester')
    exam_title = st.text_input('Exam title', value=mode, key=f'adm_review_title_{stage_key}')
    c1, c2 = st.columns(2)
    with c1:
        if mode == 'Review-1':
            download_excel_template('submission', f'review_sub_{stage_key}')
        else:
            st.info(REVIEW2_WORKBOOK_NOTE)
        sub = st.file_uploader('Student submission Excel/CSV' if mode == 'Review-1' else 'Review-1 Allocation Workbook (.xlsx)', type=['xlsx','xls','csv'], key=f'adm_review_sub_{stage_key}')
        fac = None
        use_saved_faculty = False
        if mode == 'Review-1':
            faculty_source = st.radio(
                'Faculty source', ['Saved Faculty List', 'Separate scheduler faculty file'],
                key='adm_review_faculty_source', horizontal=True,
            )
            use_saved_faculty = faculty_source == 'Saved Faculty List'
            if use_saved_faculty:
                st.caption('All active faculty in Master Data will be used. Use a separate file only for a restricted scheduling list.')
            else:
                download_excel_template('faculty', f'review_fac_{stage_key}')
                fac = st.file_uploader('Faculty Excel/CSV', type=['xlsx','xls','csv'], key=f'adm_review_fac_{stage_key}')
        logo = st.file_uploader('Institution logo (PNG/JPG) — shared by Review 1 & Review 2', type=['png','jpg','jpeg'], key='adm_review_logo_shared')
    with c2:
        download_excel_template('review_rooms', f'review_rooms_{stage_key}')
        rooms = st.file_uploader('Room list (Excel/CSV/TXT)', type=['xlsx','xls','csv','txt'], key=f'adm_review_rooms_{stage_key}')
        download_excel_template('review_schedule', f'review_schedule_{stage_key}')
        schedule = st.file_uploader('Programme review schedule (Excel/CSV)', type=['xlsx','xls','csv'], key=f'adm_review_schedule_{stage_key}')
    st.caption('Review 1 uses the saved Faculty List or a separate scheduling list. Review 2 reuses the Review 1 allocation workbook. Both require the logo, rooms and programme schedule.')
    if st.button('⚙️ Generate Review Schedule', type='primary', use_container_width=True, key='adm_generate_review'):
        required = [sub, logo, rooms, schedule] + ([fac] if mode == 'Review-1' and not use_saved_faculty else [])
        if not semester.strip() or not exam_title.strip() or any(x is None for x in required):
            st.error('Please enter Semester and Exam Title and upload every required file.')
        else:
            faculty_path = None
            if mode == 'Review-1' and use_saved_faculty:
                try:
                    # Read the current authoritative master on Generate, not a
                    # stale cached copy. Feed a private Excel snapshot to the
                    # original scheduler without changing its allocation logic.
                    faculty_bytes = faculty_scheduler_excel(guide_db.active_guides())
                    if not st.session_state.get('_scheduler_upload_dir'):
                        st.session_state['_scheduler_upload_dir'] = tempfile.mkdtemp(prefix='vit_scheduler_uploads_')
                    faculty_path = os.path.join(st.session_state['_scheduler_upload_dir'], 'review_faculty_master.xlsx')
                    with open(faculty_path, 'wb') as output:
                        output.write(faculty_bytes)
                except Exception as exc:
                    st.error(f'Could not prepare the saved Faculty List: {exc}')
                    return
            elif fac is not None:
                faculty_path = _scheduler_upload_path(fac, 'review_faculty')
            paths = {
                'sub': _scheduler_upload_path(sub, 'review_student'),
                'fac': faculty_path,
                'logo': _scheduler_upload_path(logo, 'review_logo'),
                'rooms': _scheduler_upload_path(rooms, 'review_rooms'),
                'schedule': _scheduler_upload_path(schedule, 'review_schedule'),
            }
            output_dir = tempfile.mkdtemp(prefix='vit_review_output_')
            adapter = _StreamlitSchedulerAdapter(output_dir)
            adapter.sub_file_path = paths['sub']
            adapter.fac_file_path = paths['fac']
            adapter.prior_wb_file_path = paths['sub'] if stage.startswith('Review-2') else None
            adapter.logo_file_path = paths['logo']
            adapter.room_file_path = paths['rooms']
            adapter.prog_sched_file_path = paths['schedule']
            try:
                with st.spinner('Generating panel allocation and reports...'):
                    with measure("Review 1/2 scheduler generation"):
                        review_sched.run_pipeline(adapter, semester.strip(), exam_title.strip(), mode)
            except Exception as exc:
                adapter.logs.append(f"ERROR: Scheduler failed: {type(exc).__name__}: {exc}")
                st.error("Review scheduler failed. Check the processing log for details.")
            st.session_state[f'_review_scheduler_result_{stage_key}'] = (adapter, output_dir)
    result_key = f'_review_scheduler_result_{stage_key}'
    if st.session_state.get(result_key):
        adapter, output_dir = st.session_state[result_key]
        _show_scheduler_result(adapter, output_dir, mode, f'adm_review_result_{stage_key}')


def _render_fat_scheduler():
    try:
        import fat_scheduler_backend as fat_sched
        _scheduler_import_error_text = ""
    except Exception as exc:
        fat_sched = None
        _scheduler_import_error_text = str(exc)
    """Render the FAT scheduler, validate examiner availability, and generate FAT reports."""
    if fat_sched is None:
        st.error(f'Could not load FAT scheduler backend: {_scheduler_import_error_text}')
        return
    st.markdown('#### Final Review / FAT Panel Scheduler')
    render_context('fat')
    semester = st.text_input('Semester', key='adm_fat_semester', placeholder='e.g. VI Semester')
    exam_title = st.text_input('Exam title', value='FAT', key='adm_fat_title')
    c1, c2 = st.columns(2)
    with c1:
        download_excel_template('submission', 'fat_sub')
        sub = st.file_uploader('Student submission Excel/CSV', type=['xlsx','xls','csv'], key='adm_fat_sub')
        download_excel_template('fat_faculty', 'fat_fac')
        fac = st.file_uploader('FAT Faculty Excel (External & Internal sheets)', type=['xlsx','xls','csv'], key='adm_fat_fac')
        logo = st.file_uploader('Institution logo (PNG/JPG)', type=['png','jpg','jpeg'], key='adm_fat_logo')
    with c2:
        download_excel_template('fat_rooms', 'fat_rooms')
        rooms = st.file_uploader('Room list (Excel/CSV/TXT)', type=['xlsx','xls','csv','txt'], key='adm_fat_rooms')
        download_excel_template('fat_schedule', 'fat_schedule')
        schedule = st.file_uploader('FAT programme schedule (Excel/CSV)', type=['xlsx','xls','csv'], key='adm_fat_schedule')
    st.caption('Upload all five inputs. The external-examiner availability check is performed before allocation, as in the original FAT scheduler.')
    if st.button('🔎 Run FAT Pre-Allocation Check', key='adm_fat_precheck', use_container_width=True):
        if any(x is None for x in [sub, fac, logo, rooms, schedule]):
            st.error('Please upload all five FAT input files.')
        else:
            paths = {
                'sub': _scheduler_upload_path(sub, 'fat_student'), 'fac': _scheduler_upload_path(fac, 'fat_faculty'),
                'logo': _scheduler_upload_path(logo, 'fat_logo'), 'rooms': _scheduler_upload_path(rooms, 'fat_rooms'),
                'schedule': _scheduler_upload_path(schedule, 'fat_schedule'),
            }
            try:
                df_sub = fat_sched.load_submissions_file(paths['sub'])
                errors = fat_sched.validate_submission_data(df_sub)
                if errors:
                    raise ValueError('Input validation failed:\n' + '\n'.join(errors[:40]))
                df_ext, df_int = fat_sched.load_fat_faculty_file(paths['fac'])
                schedule_map = fat_sched.load_programme_schedule_file(paths['schedule'])
                report, ok, _ = fat_sched.calculate_externals_needed_report(df_sub, schedule_map, df_ext=df_ext, df_int=df_int)
                st.session_state['_fat_precheck_paths'] = paths
                st.session_state['_fat_precheck_report'] = report
                st.session_state['_fat_precheck_ok'] = bool(ok)
            except Exception as exc:
                st.session_state.pop('_fat_precheck_paths', None)
                st.error(f'FAT pre-check failed: {exc}')
    if st.session_state.get('_fat_precheck_report'):
        st.text_area('External examiner availability report', st.session_state['_fat_precheck_report'], height=220, key='adm_fat_precheck_report_view')
        if st.session_state.get('_fat_precheck_ok'):
            confirm = st.checkbox('I reviewed the pre-allocation report and want to proceed with FAT allocation.', key='adm_fat_confirm')
            if st.button('⚙️ Generate FAT Schedule', type='primary', disabled=not confirm, use_container_width=True, key='adm_generate_fat'):
                if not semester.strip():
                    st.error('Please enter the Semester before generating the FAT schedule.')
                    st.stop()
                output_dir = tempfile.mkdtemp(prefix='vit_fat_output_')
                adapter = _StreamlitSchedulerAdapter(output_dir)
                paths = st.session_state['_fat_precheck_paths']
                adapter.sub_file_path, adapter.fac_file_path = paths['sub'], paths['fac']
                adapter.logo_file_path, adapter.room_file_path = paths['logo'], paths['rooms']
                adapter.prog_sched_file_path = paths['schedule']
                try:
                    with st.spinner('Generating FAT panel allocation and reports...'):
                        with measure('FAT scheduler generation'):
                            fat_sched.run_pipeline(adapter, semester.strip(), exam_title.strip() or 'FAT')
                except Exception as exc:
                    adapter.logs.append(f"ERROR: FAT scheduler failed: {type(exc).__name__}: {exc}")
                    st.error("FAT scheduler failed. Check the processing log for details.")
                st.session_state['_fat_scheduler_result'] = (adapter, output_dir)
        else:
            st.error('The pre-allocation check indicates insufficient external examiner availability. Update the faculty/schedule inputs before generating.')
    if st.session_state.get('_fat_scheduler_result'):
        adapter, output_dir = st.session_state['_fat_scheduler_result']
        _show_scheduler_result(adapter, output_dir, 'FAT', 'adm_fat_result')

# Optional Gemini integration used only to polish faculty/guide remarks.
def polish_remarks_with_ai(raw_text: str) -> tuple[str, str | None]:
    """Polish short faculty remarks into a clean academic sentence using Gemini API.

    Returns (polished_text, warning_or_error_message_if_any).
    """
    text = str(raw_text or "").strip()
    if not text or text.lower() in {"absent", "ab", "na", "n/a"}:
        return text, None
    api_key = str(st.secrets.get("GEMINI_API_KEY", "")).strip()
    if not api_key:
        return text, "GEMINI_API_KEY is not configured in Streamlit secrets."
    try:
        from google import genai
    except ImportError:
        return text, "The 'google-genai' package is not installed. Add it to requirements.txt."

    try:
        client = genai.Client(api_key=api_key)
        prompt = (
            "Rewrite the following short faculty evaluation remark into one concise, "
            "grammatically correct, professional academic sentence. "
            "Preserve all meaning, do not add extra facts, and return ONLY the rewritten sentence.\n\n"
            f"Remark: {text}"
        )
        with measure("AI remarks polish"):
            response = client.models.generate_content(
                model="gemini-3.5-flash-lite",
                contents=prompt,
            )
        polished = (response.text or "").strip()
        return (polished if polished else text), None
    except Exception as exc:
        return text, f"AI polish failed: {exc}"

# ---------------------------------------------------------
# 1. PAGE CONFIG & VIBRANT COLORFUL HIGH-CONTRAST CSS
# ---------------------------------------------------------
# Streamlit page setup and the shared visual theme for the complete portal.
# Page configuration is controlled by app.py (integrated VIT SCORE entry point).

st.markdown(
    """
    <style>
    @import url('https://fonts.googleapis.com/css2?family=Plus+Jakarta+Sans:wght@400;500;600;700;800&display=swap');

    html, body, [class*="css"] {
        font-family: 'Plus Jakarta Sans', -apple-system, BlinkMacSystemFont, sans-serif !important;
    }

    .stApp, [data-testid="stAppViewContainer"], [data-testid="stHeader"], [data-testid="stToolbar"] {
        background: linear-gradient(180deg, #e8f1fd 0%, #f1f6ff 55%, #dce9fa 100%) !important;
        color: #0f172a !important;
    }

    label, p, span, div, h1, h2, h3, h4,
    [data-testid="stWidgetLabel"] p,
    [data-testid="stMarkdownContainer"] p {
        color: #0f172a !important;
    }

    .vit-topbar {
        background: linear-gradient(180deg, #ffffff 0%, #edf4ff 100%);
        padding: 16px 28px 18px 28px;
        border-radius: 18px;
        margin-bottom: 16px;
        display: flex;
        justify-content: space-between;
        align-items: center;
        flex-wrap: wrap;
        gap: 16px;
        box-shadow: 0 8px 24px rgba(15, 42, 96, 0.10);
        border: 1px solid #d4e3f8;
        border-bottom: 6px solid #1d4ed8;
        position: relative;
        overflow: hidden;
    }
    .vit-brand {
        display: flex;
        align-items: center;
        gap: 18px;
    }
    .vit-seal {
        width: 68px;
        height: 68px;
        border-radius: 999px;
        border: 3px solid #0b2255;
        background: radial-gradient(circle at 35% 30%, #ffffff 0%, #e0ecff 100%);
        display: flex;
        flex-direction: column;
        align-items: center;
        justify-content: center;
        box-shadow: 0 4px 12px rgba(11, 34, 85, 0.16);
        flex-shrink: 0;
    }
    .vit-seal-top {
        font-size: 0.50rem;
        font-weight: 800;
        color: #0b2255 !important;
        letter-spacing: 0.5px;
    }
    .vit-seal-mid {
        font-size: 1.05rem;
        font-weight: 800;
        color: #0b2255 !important;
        line-height: 1.0;
    }
    .vit-brand-divider {
        width: 2px;
        height: 54px;
        background: #94a3b8;
        opacity: 0.5;
    }
    .vit-brand-logo {
        font-family: Georgia, 'Times New Roman', serif !important;
        font-size: 2.35rem;
        font-weight: 800;
        color: #0b2255 !important;
        letter-spacing: 2px;
        line-height: 1.0;
    }
    .vit-brand-logo sup {
        font-size: 0.85rem;
        color: #0b2255 !important;
    }
    .vit-brand-sub {
        font-family: Georgia, 'Times New Roman', serif !important;
        font-size: 0.96rem;
        font-weight: 700;
        color: #0b2255 !important;
        line-height: 1.25;
        margin-top: 2px;
    }
    .vit-brand-ugc {
        font-family: Georgia, 'Times New Roman', serif !important;
        font-size: 0.68rem;
        font-style: italic;
        font-weight: 600;
        color: #334155 !important;
    }
    .vit-topbar-pill {
        background: linear-gradient(90deg, #0b2255 0%, #163a8c 100%);
        border: 1.5px solid #93c5fd;
        color: #ffffff !important;
        padding: 9px 20px;
        border-radius: 999px;
        font-size: 0.85rem;
        font-weight: 700;
        letter-spacing: 0.2px;
        box-shadow: 0 4px 14px rgba(11, 34, 85, 0.22);
    }
    .vit-topbar-pill span {
        color: #fde047 !important;
    }
    .auth-card-head-blue {
        background: linear-gradient(90deg, #1d4ed8 0%, #2563eb 65%, #3b82f6 100%);
        color: #ffffff !important;
        padding: 12px 18px;
        border-radius: 14px 14px 0 0;
        font-weight: 700;
        font-size: 0.96rem;
        margin-bottom: -8px;
        box-shadow: 0 4px 12px rgba(29, 78, 216, 0.18);
    }
    .auth-card-head-green {
        background: linear-gradient(90deg, #15803d 0%, #16a34a 55%, #22c55e 100%);
        color: #ffffff !important;
        padding: 12px 18px;
        border-radius: 14px 14px 0 0;
        font-weight: 700;
        font-size: 0.96rem;
        margin-bottom: -8px;
        box-shadow: 0 4px 12px rgba(22, 163, 74, 0.18);
    }
    .banner-box {
        background: linear-gradient(90deg, #0b3c9d 0%, #1d4ed8 35%, #4f46e5 68%, #9333ea 100%);
        padding: 20px 30px;
        border-radius: 18px;
        margin-bottom: 18px;
        border: 1.5px solid rgba(255, 255, 255, 0.30);
        box-shadow: 0 12px 28px rgba(29, 78, 216, 0.28);
        position: relative;
        overflow: hidden;
        display: flex;
        align-items: center;
        gap: 22px;
    }
    .banner-icon {
        font-size: 3.1rem;
        line-height: 1;
        padding-right: 20px;
        border-right: 2px solid rgba(255, 255, 255, 0.45);
    }
    .banner-box h2 span.gold-title {
        color: #facc15 !important;
    }
    .banner-badge {
        display: inline-block;
        background: rgba(255, 255, 255, 0.2);
        backdrop-filter: blur(6px);
        color: #ffffff !important;
        padding: 4px 12px;
        border-radius: 999px;
        font-size: 0.78rem !important;
        font-weight: 700 !important;
        letter-spacing: 0.8px;
        text-transform: uppercase;
        margin-bottom: 8px;
        border: 1px solid rgba(255, 255, 255, 0.35);
    }
    .banner-box h2 {
        color: #ffffff !important;
        margin: 0 0 6px 0 !important;
        font-size: 1.85rem !important;
        font-weight: 800 !important;
        letter-spacing: 0.3px;
        text-shadow: 0 2px 10px rgba(0, 0, 0, 0.18);
    }
    .banner-box p {
        color: #fef3c7 !important;
        margin: 0 !important;
        font-size: 0.98rem !important;
        font-weight: 600 !important;
    }

    .section-card {
        background: linear-gradient(90deg, #ffffff 0%, #faf5ff 100%);
        border-left: 6px solid #7c3aed;
        border-top: 1px solid #e9d5ff;
        border-right: 1px solid #e9d5ff;
        border-bottom: 1px solid #e9d5ff;
        padding: 14px 20px;
        border-radius: 14px;
        margin: 10px 0 16px 0;
        box-shadow: 0 4px 14px rgba(124, 58, 237, 0.08);
    }
    .section-card h3 {
        margin: 0 !important;
        color: #5b21b6 !important;
        font-size: 1.18rem !important;
        font-weight: 800 !important;
    }

    .section-card-teal {
        background: linear-gradient(90deg, #ffffff 0%, #ecfdf5 100%);
        border-left: 4px solid #059669;
        border-top: 1px solid #a7f3d0;
        border-right: 1px solid #a7f3d0;
        border-bottom: 1px solid #a7f3d0;
        padding: 8px 14px;
        border-radius: 10px;
        margin: 4px 0 8px 0;
        box-shadow: 0 2px 8px rgba(5, 150, 105, 0.08);
    }
    .section-card-teal h3 {
        margin: 0 !important;
        color: #065f46 !important;
        font-size: 1.0rem !important;
        font-weight: 800 !important;
    }

    .section-card-amber {
        background: linear-gradient(90deg, #ffffff 0%, #fffbeb 100%);
        border-left: 6px solid #d97706;
        border-top: 1px solid #fde68a;
        border-right: 1px solid #fde68a;
        border-bottom: 1px solid #fde68a;
        padding: 14px 20px;
        border-radius: 14px;
        margin: 12px 0 16px 0;
        box-shadow: 0 4px 14px rgba(217, 119, 6, 0.08);
    }
    .section-card-amber h3 {
        margin: 0 !important;
        color: #92400e !important;
        font-size: 1.18rem !important;
        font-weight: 800 !important;
    }

    .ptype-pill-inhouse {
        display: inline-block;
        background: #dbeafe;
        color: #1e3a8a !important;
        border: 1px solid #93c5fd;
        padding: 3px 12px;
        border-radius: 999px;
        font-size: 0.82rem !important;
        font-weight: 800 !important;
        margin-bottom: 8px;
    }
    .ptype-pill-offcampus {
        display: inline-block;
        background: #ccfbf1;
        color: #115e59 !important;
        border: 1px solid #5eead4;
        padding: 3px 12px;
        border-radius: 999px;
        font-size: 0.82rem !important;
        font-weight: 800 !important;
        margin-bottom: 8px;
    }

    .otp-banner {
        background: linear-gradient(120deg, #eff6ff 0%, #f5f3ff 100%);
        border: 2px solid #8b5cf6;
        border-radius: 14px;
        padding: 14px 18px;
        margin: 10px 0 14px 0;
        font-weight: 700;
        color: #3b0764 !important;
    }

    .score-pill {
        display: inline-block;
        background: linear-gradient(135deg, #10b981 0%, #059669 100%);
        border: 2px solid #6ee7b7;
        color: #ffffff !important;
        padding: 5px 14px;
        border-radius: 999px;
        font-weight: 800;
        font-size: 0.88rem;
        margin: 4px 0 8px 0;
        box-shadow: 0 4px 12px rgba(16, 185, 129, 0.25);
    }
    .score-pill span { color: #ffffff !important; }
    .score-pill-ab {
        display: inline-block;
        background: linear-gradient(135deg, #f59e0b 0%, #ea580c 100%);
        border: 2px solid #fde68a;
        color: #ffffff !important;
        padding: 8px 18px;
        border-radius: 999px;
        font-weight: 800;
        font-size: 0.98rem;
        margin: 6px 0 12px 0;
        box-shadow: 0 4px 12px rgba(234, 88, 12, 0.25);
    }
    .score-pill-ab span { color: #ffffff !important; }
    .score-pill-error {
        display: inline-block;
        background: linear-gradient(135deg, #ef4444 0%, #b91c1c 100%);
        border: 2px solid #fca5a5;
        color: #ffffff !important;
        padding: 5px 14px;
        border-radius: 999px;
        font-weight: 800;
        font-size: 0.88rem;
        margin: 4px 8px 8px 0;
        box-shadow: 0 4px 12px rgba(220, 38, 38, 0.28);
    }
    .score-pill-error span { color: #ffffff !important; }
    .invalid-score-badge {
        display: inline-block;
        background: #fee2e2;
        border: 1.5px solid #f87171;
        color: #b91c1c !important;
        padding: 4px 12px;
        border-radius: 999px;
        font-weight: 800;
        font-size: 0.82rem;
        margin: 4px 0 8px 0;
    }
    /* Colorful rubric mark cards */
    .mark-card-wrap {
        border-radius: 12px;
        padding: 8px 10px 6px 10px;
        margin-bottom: 6px;
        transition: all 0.2s ease;
    }
    .mark-card-0 { background: linear-gradient(180deg, #f5f3ff 0%, #ede9fe 100%); border: 1.5px solid #c4b5fd; }
    .mark-card-1 { background: linear-gradient(180deg, #f0f9ff 0%, #e0f2fe 100%); border: 1.5px solid #7dd3fc; }
    .mark-card-2 { background: linear-gradient(180deg, #ecfdf5 0%, #d1fae5 100%); border: 1.5px solid #6ee7b7; }
    .mark-card-3 { background: linear-gradient(180deg, #eff6ff 0%, #dbeafe 100%); border: 1.5px solid #93c5fd; }
    .mark-card-4 { background: linear-gradient(180deg, #fdf2f8 0%, #fce7f3 100%); border: 1.5px solid #f9a8d4; }
    .mark-card-error {
        background: linear-gradient(180deg, #fee2e2 0%, #fecaca 100%) !important;
        border: 2px solid #dc2626 !important;
        box-shadow: 0 4px 14px rgba(220, 38, 38, 0.22) !important;
    }
    .mark-card-title {
        font-size: 0.80rem;
        font-weight: 800;
        line-height: 1.25;
        margin-bottom: 4px;
    }
    .mark-card-0 .mark-card-title { color: #5b21b6 !important; }
    .mark-card-1 .mark-card-title { color: #0369a1 !important; }
    .mark-card-2 .mark-card-title { color: #047857 !important; }
    .mark-card-3 .mark-card-title { color: #1d4ed8 !important; }
    .mark-card-4 .mark-card-title { color: #be185d !important; }
    .mark-card-error .mark-card-title { color: #991b1b !important; }
    .mark-card-err-msg {
        font-size: 0.75rem;
        font-weight: 800;
        color: #b91c1c !important;
        margin-top: 3px;
    }
    .mark-val-error-banner {
        background: linear-gradient(90deg, #ef4444 0%, #dc2626 100%);
        color: #ffffff !important;
        padding: 8px 14px;
        border-radius: 10px;
        font-weight: 700;
        font-size: 0.84rem;
        margin: 6px 0 8px 0;
        box-shadow: 0 4px 12px rgba(220, 38, 38, 0.25);
    }
    .mark-val-error-banner span { color: #ffffff !important; }

    .progress-banner {
        background: linear-gradient(120deg, #eff6ff 0%, #e0e7ff 50%, #fae8ff 100%);
        border: 1.5px solid #818cf8;
        border-radius: 8px;
        padding: 6px 12px;
        margin: 4px 0 8px 0;
        font-weight: 700;
        font-size: 0.84rem;
        color: #1e1b4b !important;
        box-shadow: 0 2px 8px rgba(99, 102, 241, 0.10);
    }
    .progress-track {
        width: 100%;
        height: 6px;
        background: #cbd5e1;
        border-radius: 999px;
        overflow: hidden;
        margin-top: 5px;
    }
    .progress-fill {
        height: 100%;
        background: linear-gradient(90deg, #6366f1 0%, #ec4899 55%, #10b981 100%);
        border-radius: 0px;
        transition: width 0.4s ease;
    }

    .kpi-card {
        padding: 18px 20px;
        border-radius: 16px;
        color: #ffffff !important;
        box-shadow: 0 8px 20px rgba(15, 23, 42, 0.12);
        margin-bottom: 12px;
    }
    .kpi-card .kpi-label {
        font-size: 0.85rem !important;
        font-weight: 700 !important;
        text-transform: uppercase;
        letter-spacing: 0.6px;
        color: rgba(255, 255, 255, 0.9) !important;
        margin-bottom: 4px;
    }
    .kpi-card .kpi-value {
        font-size: 1.9rem !important;
        font-weight: 800 !important;
        color: #ffffff !important;
        line-height: 1.1;
    }
    .kpi-indigo { background: linear-gradient(135deg, #4f46e5 0%, #7c3aed 100%); }
    .kpi-emerald { background: linear-gradient(135deg, #059669 0%, #10b981 100%); }
    .kpi-amber { background: linear-gradient(135deg, #d97706 0%, #f59e0b 100%); }
    .kpi-cyan { background: linear-gradient(135deg, #0284c7 0%, #06b6d4 100%); }

    /* Tab bar container */
    div[data-testid="stTabs"] div[data-baseweb="tab-list"] {
        background: #f1f5fe !important;
        padding: 6px 8px 0 8px !important;
        border-radius: 999px !important;
        border: 1px solid #dbeafe !important;
        box-shadow: 0 4px 14px rgba(30, 64, 175, 0.08) !important;
        gap: 6px !important;
        border-bottom: none !important;
        display: inline-flex !important;
        width: fit-content !important;
    }

    /* Hide Streamlit's default gray bottom line */
    div[data-testid="stTabs"] div[data-baseweb="tab-border"] {
        display: none !important;
        height: 0 !important;
        background: transparent !important;
    }

    /* Replace Streamlit's red active underline with blue */
    div[data-testid="stTabs"] div[data-baseweb="tab-highlight"] {
        background-color: #1d4ed8 !important;
        height: 3px !important;
        border-radius: 999px !important;
    }

    /* Inactive pill tabs */
    div[data-testid="stTabs"] button[data-baseweb="tab"] {
        background: transparent !important;
        border-radius: 999px 999px 0 0 !important;
        padding: 10px 22px 12px 22px !important;
        border: none !important;
        transition: all 0.2s ease !important;
    }
    div[data-testid="stTabs"] button[data-baseweb="tab"] p {
        color: #1e3a5f !important;
        font-weight: 700 !important;
        font-size: 0.96rem !important;
    }
    div[data-testid="stTabs"] button[data-baseweb="tab"]:hover {
        background: rgba(255, 255, 255, 0.65) !important;
    }

    /* Active pill tab (white pill + dark blue text) */
    div[data-testid="stTabs"] button[data-baseweb="tab"][aria-selected="true"] {
        background: #ffffff !important;
        box-shadow: 0 2px 10px rgba(37, 99, 235, 0.12) !important;
    }
    div[data-testid="stTabs"] button[data-baseweb="tab"][aria-selected="true"] p {
        color: #1e3a8a !important;
        font-weight: 800 !important;
    }

    input, textarea, select, [data-baseweb="input"] input, [data-baseweb="select"] div {
        background-color: #ffffff !important;
        color: #0f172a !important;
        border-color: #c4b5fd !important;
        border-radius: 10px !important;
    }
    [data-baseweb="input"]:focus-within {
        border-color: #7c3aed !important;
        box-shadow: 0 0 0 3px rgba(124, 58, 237, 0.22) !important;
    }

    [data-testid="stExpander"] {
        background-color: #ffffff !important;
        border: 2px solid #c4b5fd !important;
        border-radius: 14px !important;
        box-shadow: 0 4px 14px rgba(109, 40, 217, 0.07) !important;
        margin-bottom: 12px !important;
        overflow: hidden;
    }
    [data-testid="stExpander"] summary {
        background: linear-gradient(90deg, #f5f3ff 0%, #eff6ff 55%, #fdf2f8 100%) !important;
        padding: 12px 16px !important;
        font-weight: 700 !important;
    }
    [data-testid="stExpander"] summary:hover {
        background: linear-gradient(90deg, #ede9fe 0%, #dbeafe 55%, #fce7f3 100%) !important;
    }

    [data-testid="stFileUploaderDropzone"] {
        background: linear-gradient(135deg, #faf5ff 0%, #eff6ff 100%) !important;
        border: 2.5px dashed #7c3aed !important;
        border-radius: 14px !important;
    }

    [data-testid="stFileUploaderDropzone"] button,
    button[kind="secondary"],
    [data-testid="stDownloadButton"] button {
        background: linear-gradient(120deg, #0284c7 0%, #2563eb 100%) !important;
        color: #ffffff !important;
        border: none !important;
        border-radius: 10px !important;
        font-weight: 700 !important;
        box-shadow: 0 4px 10px rgba(37, 99, 235, 0.22) !important;
    }
    [data-testid="stDownloadButton"] button p,
    [data-testid="stDownloadButton"] button span,
    button[kind="secondary"] p,
    button[kind="secondary"] span,
    [data-testid="stFileUploaderDropzone"] button span {
        color: #ffffff !important;
    }

    button[kind="primary"] {
        background: linear-gradient(90deg, #7c3aed 0%, #a855f7 45%, #db2777 100%) !important;
        color: #ffffff !important;
        border: none !important;
        border-radius: 999px !important;
        font-weight: 800 !important;
        font-size: 0.96rem !important;
        box-shadow: 0 6px 18px rgba(147, 51, 234, 0.32) !important;
    }
    button[kind="primary"] p, button[kind="primary"] span, button[kind="primary"] div {
        color: #ffffff !important;
    }
    button[kind="primary"]:disabled {
        background: #cbd5e1 !important;
        box-shadow: none !important;
    }

    [data-testid="stDataFrame"] {
        border: 2px solid #c4b5fd;
        border-radius: 12px;
        overflow: visible !important;
        background: #ffffff;
    }
    div[data-testid="stHorizontalBlock"] [data-testid="column"] {
        min-width: 0 !important;
        overflow: visible !important;
    }
    div.stButton > button, div[data-testid="stFormSubmitButton"] > button {
        min-height: 34px;
        padding: 4px 12px !important;
        font-size: 0.86rem !important;
        max-width: 100% !important;
    }
    /* Hide the overlapping 'Press Enter to submit form' hint inside number inputs */
    [data-testid="InputInstructions"] {
        display: none !important;
    }
    /* Compact number input boxes for mark entry */
    [data-testid="stNumberInput"] {
        max-width: 190px;
    }
    [data-testid="stNumberInput"] label p {
        font-size: 0.82rem !important;
        line-height: 1.2 !important;
        margin-bottom: 2px !important;
    }
    [data-testid="stNumberInput"] [data-baseweb="input"] {
        height: 36px !important;
        min-height: 36px !important;
    }
    [data-testid="stNumberInput"] input {
        padding: 4px 8px !important;
        font-size: 0.9rem !important;
        height: 34px !important;
    }
    [data-testid="stNumberInput"] button {
        width: 28px !important;
        height: 34px !important;
        min-width: 28px !important;
        padding: 0 !important;
        background: linear-gradient(135deg, #ede9fe 0%, #dbeafe 100%) !important;
        color: #4c1d95 !important;
        border-radius: 6px !important;
    }
    [data-testid="stNumberInput"] button:hover {
        background: linear-gradient(135deg, #7c3aed 0%, #2563eb 100%) !important;
        color: #ffffff !important;
    }
    [data-testid="stNumberInput"] label p {
        color: #4c1d95 !important;
        font-weight: 700 !important;
    }
    [data-testid="stNumberInput"] [data-baseweb="input"] {
        background: linear-gradient(180deg, #ffffff 0%, #f5f3ff 100%) !important;
        border: 2px solid #8b5cf6 !important;
        box-shadow: 0 2px 6px rgba(139, 92, 246, 0.14) !important;
    }
    [data-testid="stNumberInput"] [data-baseweb="input"]:focus-within {
        border-color: #db2777 !important;
        box-shadow: 0 0 0 3px rgba(219, 39, 119, 0.2) !important;
    }
    /* Colorful Panel / Guide Remarks text input */
    [data-testid="stTextInput"] label p {
        color: #0f766e !important;
        font-weight: 700 !important;
    }
    [data-testid="stTextInput"] [data-baseweb="input"] {
        background: linear-gradient(180deg, #ffffff 0%, #f0fdfa 100%) !important;
        border: 2px solid #14b8a6 !important;
        box-shadow: 0 2px 6px rgba(20, 184, 166, 0.14) !important;
    }
    [data-testid="stTextInput"] [data-baseweb="input"]:focus-within {
        border-color: #7c3aed !important;
        box-shadow: 0 0 0 3px rgba(124, 58, 237, 0.2) !important;
    }
    /* Colorful Checkbox (Mark Student Absent) */
    [data-testid="stCheckbox"] {
        background: linear-gradient(90deg, #fff7ed 0%, #fef2f2 100%);
        border: 1.5px solid #fdba74;
        border-radius: 10px;
        padding: 6px 14px;
        display: inline-flex;
        margin: 4px 0 12px 0;
    }
    [data-testid="stCheckbox"] label p {
        color: #c2410c !important;
        font-weight: 700 !important;
    }
    /* Colorful Form Submit buttons (Polish with AI & Save Marks) */
    div[data-testid="stFormSubmitButton"] > button {
        background: linear-gradient(120deg, #7c3aed 0%, #db2777 55%, #f59e0b 100%) !important;
        color: #ffffff !important;
        border: none !important;
        border-radius: 10px !important;
        font-weight: 800 !important;
        box-shadow: 0 5px 14px rgba(124, 58, 237, 0.28) !important;
        transition: transform 0.15s ease, box-shadow 0.15s ease !important;
    }
    div[data-testid="stFormSubmitButton"] > button p,
    div[data-testid="stFormSubmitButton"] > button span,
    div[data-testid="stFormSubmitButton"] > button div {
        color: #ffffff !important;
    }
    div[data-testid="stFormSubmitButton"] > button:hover {
        transform: translateY(-1px);
        box-shadow: 0 7px 18px rgba(219, 39, 119, 0.35) !important;
    }
    div[data-testid="stFormSubmitButton"] > button:disabled {
        background: #cbd5e1 !important;
        box-shadow: none !important;
        transform: none;
    }
    /* ------------------------------------------------------------------
       Clean evaluation workspace: readable cards, consistent controls,
       and responsive spacing. Functional widgets and keys are unchanged.
       ------------------------------------------------------------------ */
    [data-testid="stVerticalBlockBorderWrapper"] {
        background: #ffffff !important;
        border: 1px solid #dbe3ef !important;
        border-radius: 16px !important;
        box-shadow: 0 5px 18px rgba(15, 23, 42, 0.055) !important;
    }
    .mark-card-wrap {
        min-height: 82px !important;
        display: flex !important;
        align-items: center !important;
        padding: 14px 14px !important;
        margin: 0 0 8px 0 !important;
        background: #f8fafc !important;
        border: 1px solid #dbe3ef !important;
        border-left: 4px solid #64748b !important;
        border-radius: 12px !important;
        box-shadow: none !important;
    }
    .mark-card-0 { border-left-color: #6366f1 !important; }
    .mark-card-1 { border-left-color: #0284c7 !important; }
    .mark-card-2 { border-left-color: #059669 !important; }
    .mark-card-3 { border-left-color: #2563eb !important; }
    .mark-card-4 { border-left-color: #d946ef !important; }
    .mark-card-title {
        color: #172554 !important;
        font-size: 0.98rem !important;
        font-weight: 800 !important;
        line-height: 1.4 !important;
        margin: 0 !important;
        overflow-wrap: anywhere !important;
    }
    .mark-card-error {
        background: #fff1f2 !important;
        border: 1px solid #fda4af !important;
        border-left: 4px solid #dc2626 !important;
        box-shadow: none !important;
    }
    [data-testid="stNumberInput"] {
        max-width: 100% !important;
        margin-bottom: 10px !important;
    }
    [data-testid="stNumberInput"] [data-baseweb="input"] {
        height: 44px !important;
        min-height: 44px !important;
        background: #ffffff !important;
        border: 1px solid #cbd5e1 !important;
        border-radius: 10px !important;
        box-shadow: none !important;
    }
    [data-testid="stNumberInput"] input {
        height: 42px !important;
        font-size: 1rem !important;
        font-weight: 700 !important;
        color: #0f172a !important;
    }
    [data-testid="stNumberInput"] button {
        height: 42px !important;
        background: #f1f5f9 !important;
        color: #334155 !important;
        border-radius: 7px !important;
    }
    [data-testid="stNumberInput"] [data-baseweb="input"]:focus-within {
        border-color: #2563eb !important;
        box-shadow: 0 0 0 3px rgba(37, 99, 235, 0.12) !important;
    }
    [data-testid="stTextInput"] [data-baseweb="input"] {
        min-height: 46px !important;
        background: #ffffff !important;
        border: 1px solid #cbd5e1 !important;
        border-radius: 10px !important;
        box-shadow: none !important;
    }
    [data-testid="stTextInput"] input {
        font-size: 0.98rem !important;
        color: #0f172a !important;
    }
    [data-testid="stCheckbox"] {
        background: #fff7ed !important;
        border: 1px solid #fed7aa !important;
        border-radius: 10px !important;
        padding: 9px 12px !important;
        margin: 4px 0 10px 0 !important;
    }
    div.stButton > button, div[data-testid="stFormSubmitButton"] > button {
        min-height: 42px !important;
        height: auto !important;
        padding: 9px 13px !important;
        border-radius: 10px !important;
        white-space: normal !important;
        line-height: 1.25 !important;
        font-size: 0.88rem !important;
        font-weight: 700 !important;
        box-shadow: none !important;
    }
    div.stButton > button[kind="primary"], button[kind="primary"] {
        background: #1d4ed8 !important;
        border: 1px solid #1d4ed8 !important;
        color: #ffffff !important;
    }
    div.stButton > button[kind="primary"] p, button[kind="primary"] p {
        color: #ffffff !important;
    }
    .score-pill, .score-pill-ab, .score-pill-error {
        display: inline-flex !important;
        align-items: center !important;
        min-height: 42px !important;
        padding: 9px 15px !important;
        border: 0 !important;
        border-radius: 10px !important;
        box-shadow: none !important;
        font-size: 0.95rem !important;
        font-weight: 800 !important;
    }
    .score-pill { background: #dcfce7 !important; color: #166534 !important; }
    .score-pill span { color: #166534 !important; }
    .score-pill-ab { background: #ffedd5 !important; color: #9a3412 !important; }
    .score-pill-ab span { color: #9a3412 !important; }
    .score-pill-error { background: #fee2e2 !important; color: #991b1b !important; }
    .score-pill-error span { color: #991b1b !important; }
    .ptype-pill-inhouse, .ptype-pill-offcampus {
        padding: 7px 12px !important;
        border-radius: 9px !important;
        font-size: 0.85rem !important;
        line-height: 1.35 !important;
        white-space: normal !important;
    }
    @media (max-width: 900px) {
        .mark-card-wrap { min-height: 72px !important; }
        .mark-card-title { font-size: 0.9rem !important; }
    }

    </style>
    """,
    unsafe_allow_html=True,
)

# ---------------------------------------------------------
# 2. CONSTANTS & SERVER-SIDE AUTH / OTP STATE
# ---------------------------------------------------------
TYPE_INHOUSE = "In-House"
TYPE_OFFCAMPUS = "Off-Campus Internship"
TYPE_ALL = "All"
REVIEW_OPTIONS = list(db.REVIEW_NAMES)
REVIEW_LABELS = {"Review-1": "Review 1", "Review-2": "Review 2", "Final": "Final Review"}

OTP_TTL_SECONDS = 300
OTP_COOLDOWN_SECONDS = 30
OTP_MAX_SENDS_WINDOW = 5
OTP_WINDOW_SECONDS = 900
OTP_MAX_ATTEMPTS = 5



# Shared text, rubric-label, and authentication helpers.
def esc(value) -> str:
    """HTML-escape a value before inserting it into HTML rendered by Streamlit."""
    return html.escape(str(value or ""), quote=True)


def clean_header_text(text: str) -> str:
    """Normalize whitespace in a heading or extracted PDF text fragment."""
    return re.sub(r"\s+", " ", str(text or "")).strip()


def norm_col_key(col_name: str) -> str:
    """Normalize a column label for case-insensitive matching."""
    return re.sub(r"\s+", " ", str(col_name or "")).strip().lower()


def get_criterion_icon(criterion_name: str) -> str:
    """Return a matching emoji icon based on keywords in the criterion name."""
    t = str(criterion_name or "").lower()
    if any(k in t for k in ("title", "abstract", "summary", "intro")):
        return "📄"
    if any(k in t for k in ("literature", "survey", "problem", "review", "background")):
        return "📖"
    if any(k in t for k in ("objective", "scope", "goal", "aim")):
        return "🎯"
    if any(k in t for k in ("architecture", "design", "system", "model", "diagram", "method", "approach")):
        return "⚙️"
    if any(k in t for k in ("report", "document", "paper", "publication", "thesis", "result", "analysis")):
        return "📊"
    if any(k in t for k in ("implement", "code", "coding", "demo", "prototype", "software", "module")):
        return "💻"
    if any(k in t for k in ("present", "viva", "oral", "slide", "ppt", "comm", "qa", "question")):
        return "🎤"
    if any(k in t for k in ("novel", "innovat", "original", "creativ")):
        return "💡"
    if any(k in t for k in ("test", "validat", "evaluat", "perform", "accuracy")):
        return "✅"
    if any(k in t for k in ("team", "contrib", "progress", "regular", "punctual", "diary")):
        return "👥"
    return "📌"


# Authentication state is cached at server scope so OTP limits survive Streamlit reruns.
@st.cache_resource
def _get_server_runtime():
    """Return shared in-process authentication state protected by a thread lock.

    This state is shared by sessions in one Python process. For multi-instance
    deployments, use a shared store (for example Redis) so rate limits and OTPs
    are consistent across workers.
    """
    return {
        "auth_lock": threading.Lock(),
        "otps": {},
        "otp_sends": {},
        "fallback_hmac_key": secrets.token_bytes(32),
    }


def _purge_auth_state_locked(runtime, now: float) -> None:
    """Remove expired OTPs and stale rate-limit/lockout entries while locked."""
    for key, entry in list(runtime["otps"].items()):
        if now > entry.get("expires_at", 0):
            runtime["otps"].pop(key, None)
    for key, timestamps in list(runtime["otp_sends"].items()):
        fresh = [stamp for stamp in timestamps if now - stamp < OTP_WINDOW_SECONDS]
        if fresh:
            runtime["otp_sends"][key] = fresh
        else:
            runtime["otp_sends"].pop(key, None)


def _get_hmac_key() -> bytes:
    """Choose the configured OTP signing key, deriving a fallback when necessary."""
    explicit = str(st.secrets.get("OTP_SECRET", "")).strip()
    if explicit:
        return explicit.encode("utf-8")
    seed = f"{st.secrets.get('ADMIN_PASS', '')}|{st.secrets.get('DATABASE_URL', '')}"
    if seed != "|":
        return hashlib.sha256(seed.encode("utf-8")).digest()
    return _get_server_runtime()["fallback_hmac_key"]


def hmac_otp(otp: str, scope_id: str, identifier: str) -> str:
    """Create a keyed digest for an OTP without storing the plain OTP value."""
    msg = f"{scope_id}:{identifier}:{otp}".encode("utf-8")
    return hmac.new(_get_hmac_key(), msg, hashlib.sha256).hexdigest()


def check_and_record_otp_send(scope_key: str) -> tuple[bool, str]:
    """Enforce the OTP resend cooldown and rolling request limit for one identity."""
    rt = _get_server_runtime()
    now = time.time()
    with rt["auth_lock"]:
        _purge_auth_state_locked(rt, now)
        timestamps = [t for t in rt["otp_sends"].get(scope_key, []) if now - t < OTP_WINDOW_SECONDS]
        if timestamps and (now - timestamps[-1]) < OTP_COOLDOWN_SECONDS:
            wait_s = int(OTP_COOLDOWN_SECONDS - (now - timestamps[-1])) + 1
            rt["otp_sends"][scope_key] = timestamps
            return False, f"Please wait {wait_s}s before requesting another OTP."
        if len(timestamps) >= OTP_MAX_SENDS_WINDOW:
            wait_m = max(1, int((OTP_WINDOW_SECONDS - (now - timestamps[0])) / 60) + 1)
            rt["otp_sends"][scope_key] = timestamps
            return False, f"Too many OTP requests. Try again in about {wait_m} minute(s)."
        timestamps.append(now)
        rt["otp_sends"][scope_key] = timestamps
        return True, ""


def store_server_otp(scope_key: str, otp_digest: str):
    """Store an OTP digest with its expiry time and failed-attempt counter."""
    rt = _get_server_runtime()
    now = time.time()
    with rt["auth_lock"]:
        _purge_auth_state_locked(rt, now)
        rt["otps"][scope_key] = {
            "digest": otp_digest,
            "expires_at": now + OTP_TTL_SECONDS,
            "attempts": 0,
        }


def verify_server_otp(scope_key: str, candidate_digest: str) -> tuple[bool, str]:
    """Check an OTP digest, enforce expiry/attempt limits, and consume a successful OTP."""
    rt = _get_server_runtime()
    now = time.time()
    with rt["auth_lock"]:
        _purge_auth_state_locked(rt, now)
        entry = rt["otps"].get(scope_key)
        if not entry:
            return False, "No active OTP found (it may have expired or already been used). Please request a new OTP."
        if now > entry["expires_at"]:
            rt["otps"].pop(scope_key, None)
            return False, "OTP has expired. Please request a new OTP."
        if entry["attempts"] >= OTP_MAX_ATTEMPTS:
            rt["otps"].pop(scope_key, None)
            return False, "Too many incorrect OTP attempts. This OTP has been invalidated; request a new OTP."
        if hmac.compare_digest(entry["digest"], candidate_digest):
            rt["otps"].pop(scope_key, None)
            return True, ""
        entry["attempts"] += 1
        remaining = max(0, OTP_MAX_ATTEMPTS - entry["attempts"])
        if remaining == 0:
            rt["otps"].pop(scope_key, None)
            return False, "❌ Incorrect OTP. Maximum attempts reached; OTP invalidated. Please request a new OTP."
        return False, f"❌ Incorrect OTP. {remaining} attempt(s) remaining."


def _send_smtp_message(msg: EmailMessage):
    """Send an email through configured SMTP, using SSL fallback when appropriate."""
    smtp_server = str(st.secrets.get("SMTP_SERVER", "smtp.gmail.com")).strip()
    smtp_port = int(st.secrets.get("SMTP_PORT", 587))
    sender_email = str(st.secrets.get("SMTP_EMAIL", "")).strip()
    sender_password = str(st.secrets.get("SMTP_PASSWORD", "")).replace(" ", "").strip()

    if not sender_email or not sender_password:
        raise RuntimeError("SMTP email secrets (SMTP_EMAIL and SMTP_PASSWORD) are not configured.")

    if smtp_port == 465:
        with smtplib.SMTP_SSL(smtp_server, 465, timeout=20) as server:
            server.ehlo()
            server.login(sender_email, sender_password)
            server.send_message(msg)
        return

    try:
        with smtplib.SMTP(smtp_server, smtp_port, timeout=20) as server:
            server.ehlo()
            server.starttls()
            server.ehlo()
            server.login(sender_email, sender_password)
            server.send_message(msg)
    except (smtplib.SMTPServerDisconnected, ConnectionResetError, TimeoutError):
        # Fallback to SSL on port 465 if port 587 drops the connection
        with smtplib.SMTP_SSL(smtp_server, 465, timeout=20) as server:
            server.ehlo()
            server.login(sender_email, sender_password)
            server.send_message(msg)


def send_otp_email(recipient_email: str, context_label: str, otp_code: str):
    """Build and send the one-time-password verification email."""
    sender_email = str(st.secrets.get("SMTP_EMAIL", "")).strip()
    msg = EmailMessage()
    msg["Subject"] = f"VIT SCORE OTP: {otp_code} ({context_label} Verification)"
    msg["From"] = f"VIT SCORE Portal <{sender_email}>"
    msg["To"] = recipient_email
    msg.set_content(
        f"Dear Faculty,\n\n"
        f"Your One-Time Password (OTP) to access {context_label} on the VIT SCORE Project Review Evaluation Portal is:\n\n"
        f"    {otp_code}\n\n"
        f"This OTP is valid for 5 minutes and can only be used once. Do not share this code with anyone.\n\n"
        f"Regards,\nVIT SCORE Evaluation System"
    )
    with measure("SMTP OTP delivery"):
        _send_smtp_message(msg)



def _strip_tz(df: pd.DataFrame) -> pd.DataFrame:
    """Remove timezone info from datetime columns so Excel (openpyxl) can export them."""
    if df.empty:
        return df
    out = df.copy()
    for col in out.columns:
        if pd.api.types.is_datetime64tz_dtype(out[col]):
            out[col] = out[col].dt.tz_convert(None)
    return display_erp_frame(out)


def make_backup_workbook() -> bytes:
    """Create a complete Excel backup of all Supabase tables and the consolidated 4-mark view."""
    out = io.BytesIO()
    with pd.ExcelWriter(out, engine="openpyxl") as writer:
        _strip_tz(db.read_panels()).to_excel(writer, index=False, sheet_name="Panels")
        _strip_tz(guide_db.guide_evaluation_roster()).to_excel(writer, index=False, sheet_name="Students")
        _strip_tz(db.read_students()).to_excel(writer, index=False, sheet_name="Original_Parsed_Students")
        _strip_tz(db.read_guides()).to_excel(writer, index=False, sheet_name="Guides")
        for rname in REVIEW_OPTIONS:
            slug = REVIEW_LABELS[rname].replace(" ", "_")
            _strip_tz(db.read_criteria(is_guide=False, review_name=rname)).to_excel(writer, index=False, sheet_name=f"Crit_{slug}"[:31])
            _strip_tz(db.read_marks(is_guide=False, review_name=rname)).to_excel(writer, index=False, sheet_name=f"Marks_{slug}"[:31])
            _strip_tz(db.read_submitted_panels(review_name=rname)).to_excel(writer, index=False, sheet_name=f"Lock_{slug}"[:31])
        _strip_tz(db.read_criteria(is_guide=True)).to_excel(writer, index=False, sheet_name="Guide_Criteria")
        _strip_tz(db.read_marks(is_guide=True)).to_excel(writer, index=False, sheet_name="Guide_Marks")
        _strip_tz(db.read_submitted_guides()).to_excel(writer, index=False, sheet_name="Guide_Locks")
        _strip_tz(db.read_consolidated_summary()).to_excel(writer, index=False, sheet_name="All_4_Marks_Summary")
        _strip_tz(db.read_audit_log()).to_excel(writer, index=False, sheet_name="Audit_Log")
    out.seek(0)
    return out.getvalue()


# ---------------------------------------------------------
# 3. NORMALIZATION, ERP ID EXTRACTION, PDF & CRITERIA PARSERS
# ---------------------------------------------------------
# Input normalization helpers used by the PDF, Excel, and login workflows.
def extract_username(email_or_text):
    """Extract and normalize the username portion of an email address or login text."""
    text = str(email_or_text).replace("'", "").replace('"', "").strip().lower()
    if "@" in text:
        return re.sub(r"[^a-z0-9._-]", "", text.split("@")[0])
    return re.sub(r"[^a-z0-9._-]", "", text)


def norm_panel(val):
    """Normalize panel identifiers so values such as P01 and 1 can be compared."""
    s = str(val).replace("'", "").replace('"', "").strip().upper()
    s = re.sub(r"\.0+$", "", s)
    s = re.sub(r"[^A-Z0-9]", "", s)
    s = re.sub(r"^PANEL", "", s)
    s = re.sub(r"^P(?=\d)", "", s)
    return s.lstrip("0") or "0"


def norm_erp(val) -> str:
    """Parse a numeric employee ID without turning arbitrary names into IDs."""
    try:
        return db.norm_erp(val)
    except ValueError:
        return ""


def extract_erp_from_guide_text(guide_text: str) -> str:
    """Find the numeric ERP identifier in labelled or parenthesized guide text."""
    text = str(guide_text or "").strip()
    if not text:
        return ""
    direct = norm_erp(text)
    if direct:
        return direct
    labeled = re.search(r"\bERP(?:[\s_-]*(?:ID|NO\.?))?[\s:#_-]*(\d+)\b", text, re.IGNORECASE)
    if labeled:
        return norm_erp(labeled.group(1))
    paren = re.search(r"\(\s*((?:ERP(?:[\s_-]*ID)?[\s:#_-]*|ID[\s:#_-]*)?\d+)\s*\)", text, re.IGNORECASE)
    if paren:
        return norm_erp(paren.group(1))
    digits = re.search(r"\b(\d{1,10})\b", text)
    if digits:
        return norm_erp(digits.group(1))
    return ""


def normalize_project_type(val) -> str:
    """Map common project-type labels to the portal standard values."""
    if val is None or (isinstance(val, float) and pd.isna(val)):
        return TYPE_INHOUSE
    s = str(val).strip()
    if not s or s.lower() == "nan":
        return TYPE_INHOUSE
    norm = re.sub(r"[^a-z]", "", s.lower())
    if norm == "all":
        return TYPE_ALL
    if any(k in norm for k in ("offcampus", "internship", "offsite")):
        return TYPE_OFFCAMPUS
    if any(k in norm for k in ("inhouse", "internal")):
        return TYPE_INHOUSE
    return s


def detect_project_type_in_text(text: str):
    """Detect whether a text fragment identifies an in-house or off-campus project."""
    norm = re.sub(r"[^a-z]", "", str(text).lower())
    if "offcampus" in norm or "offcampusinternship" in norm or "internship" in norm:
        return TYPE_OFFCAMPUS
    if "inhouse" in norm:
        return TYPE_INHOUSE
    return None


def _extract_venue_and_slot(text: str) -> tuple[str, str]:
    """Extract room/venue and session-time details from schedule text."""
    venue = ""
    slot = ""
    vm = re.search(r"\b(?:Venue|Room(?:\s*No\.?)?|Hall|Cabin|Location)\s*[:\-]\s*([^|\n;,]+)", text, re.IGNORECASE)
    if vm:
        venue = clean_header_text(vm.group(1))
    else:
        bldg = re.search(r"\b((?:SJT|TT|PRP|MGB|SMV|CDMM|GDN|MB|CBMR)\s*[- ]?\s*[A-Z]?\d{2,4}[A-Z]?)\b", text, re.IGNORECASE)
        if bldg:
            venue = clean_header_text(bldg.group(1).upper())

    sm = re.search(r"\b(?:Slot|Time|Timing|Session)\s*[:\-]\s*([^|\n;]+)", text, re.IGNORECASE)
    if sm:
        slot = clean_header_text(sm.group(1))
    else:
        tm = re.search(r"\b(\d{1,2}[:.]\d{2}\s*(?:AM|PM)?\s*(?:-|to|–)\s*\d{1,2}[:.]\d{2}\s*(?:AM|PM)?)\b", text, re.IGNORECASE)
        if tm:
            slot = clean_header_text(tm.group(1))
    return venue, slot


# Panel schedule PDF parser: extracts panel metadata and student roster entries.
def parse_schedule_pdf(pdf_bytes):
    """Read a panel schedule PDF and derive panel, student, project-type, venue, and slot records."""
    panels_dict = {}
    students_rows = []
    current_panel = "1"
    current_incharge_name = ""
    current_incharge_user = ""
    current_venue = ""
    current_slot = ""
    current_panel_type = TYPE_INHOUSE

    reg_pattern = re.compile(r"\b(2[0-9][A-Z]{2,4}[0-9]{4})\b", re.IGNORECASE)
    email_pattern = re.compile(r"([a-zA-Z0-9._-]+@[a-zA-Z0-9.-]+\.[a-zA-Z]{2,})", re.IGNORECASE)
    panel_pattern = re.compile(r"\b(?:PANEL\s*(?:NO\.?|NUMBER|:|-)?|P-)\s*0*(\d+[A-Z0-9_-]*)\b", re.IGNORECASE)

    def _ensure_panel_entry(p_no, inc_name="", inc_email="", venue="", slot=""):
        """Create or enrich one panel record without overwriting details already found."""
        if p_no not in panels_dict:
            panels_dict[p_no] = {
                "Panel_No": p_no,
                "Incharge_Name": inc_name,
                "Incharge_Username": inc_email,
                "Venue": venue,
                "Slot": slot,
            }
        else:
            if inc_email and not panels_dict[p_no]["Incharge_Username"]:
                panels_dict[p_no]["Incharge_Username"] = inc_email
            if inc_name and not panels_dict[p_no]["Incharge_Name"]:
                panels_dict[p_no]["Incharge_Name"] = inc_name
            if venue and not panels_dict[p_no]["Venue"]:
                panels_dict[p_no]["Venue"] = venue
            if slot and not panels_dict[p_no]["Slot"]:
                panels_dict[p_no]["Slot"] = slot

    import pdfplumber
    with pdfplumber.open(io.BytesIO(pdf_bytes)) as pdf:
        for page in pdf.pages:
            page_text = page.extract_text() or ""
            for line in page_text.splitlines():
                if "in-charge" not in line.lower() and "incharge" not in line.lower():
                    pm = panel_pattern.search(line)
                    if pm:
                        new_p = norm_panel(pm.group(1))
                        if new_p != current_panel:
                            current_panel = new_p
                            current_venue = ""
                            current_slot = ""
                detected_line_type = detect_project_type_in_text(line)
                if detected_line_type:
                    current_panel_type = detected_line_type
                if not reg_pattern.search(line):
                    v_found, s_found = _extract_venue_and_slot(line)
                    if v_found:
                        current_venue = v_found
                    if s_found:
                        current_slot = s_found
                em = email_pattern.search(line)
                if em and not reg_pattern.search(line):
                    current_incharge_user = em.group(1).strip().lower()
                    inc_name = re.sub(r"\(.*?\)", "", line).replace("Panel In-charge:", "").strip(" :-|")
                    _ensure_panel_entry(current_panel, inc_name, current_incharge_user, current_venue, current_slot)
                elif current_venue or current_slot:
                    if current_panel in panels_dict:
                        _ensure_panel_entry(current_panel, venue=current_venue, slot=current_slot)

            tables = page.extract_tables() or []
            for table in tables:
                for row in table:
                    cells = [re.sub(r"\s+", " ", str(c or "")).strip() for c in row]
                    joined = " | ".join(cells)
                    if not reg_pattern.search(joined):
                        if "in-charge" not in joined.lower() and "incharge" not in joined.lower():
                            pm = panel_pattern.search(joined)
                            if pm:
                                new_p = norm_panel(pm.group(1))
                                if new_p != current_panel:
                                    current_panel = new_p
                                    current_venue = ""
                                    current_slot = ""
                        banner_type = detect_project_type_in_text(joined)
                        if banner_type:
                            current_panel_type = banner_type
                        v_found, s_found = _extract_venue_and_slot(joined)
                        if v_found:
                            current_venue = v_found
                        if s_found:
                            current_slot = s_found
                        em = email_pattern.search(joined)
                        if em:
                            current_incharge_user = em.group(1).strip().lower()

                    _ensure_panel_entry(current_panel, current_incharge_name, current_incharge_user, current_venue, current_slot)
                    rm = reg_pattern.search(joined)
                    if rm:
                        reg_no = rm.group(1).upper()
                        row_proj_type = current_panel_type
                        for c in cells:
                            c_type = detect_project_type_in_text(c)
                            if c_type and len(c) <= 35:
                                row_proj_type = c_type
                                break
                        non_reg_cells = [
                            c for c in cells
                            if c and reg_no not in c.upper() and not c.isdigit() and "@" not in c
                            and not (detect_project_type_in_text(c) and len(c) <= 35)
                        ]
                        student_name = non_reg_cells[0] if len(non_reg_cells) >= 1 else ""
                        project_title = non_reg_cells[1] if len(non_reg_cells) >= 2 else ""
                        guide_raw = non_reg_cells[-1] if len(non_reg_cells) >= 3 else ""
                        students_rows.append(
                            {
                                "Panel_No": current_panel,
                                "Reg_No": reg_no,
                                "Student_Name": student_name,
                                "Project_Type": normalize_project_type(row_proj_type),
                                "Project_Title": project_title,
                                "Guide_ERP": extract_erp_from_guide_text(guide_raw),
                                "Guide_Name": guide_raw,
                            }
                        )

    panels_df = pd.DataFrame(list(panels_dict.values()))
    if panels_df.empty:
        panels_df = pd.DataFrame(columns=["Panel_No", "Incharge_Name", "Incharge_Username", "Venue", "Slot"])
    else:
        panels_df["Panel_No"] = panels_df["Panel_No"].apply(norm_panel)

    students_df = pd.DataFrame(students_rows).drop_duplicates(subset=["Reg_No"])
    if students_df.empty:
        students_df = pd.DataFrame(
            columns=["Panel_No", "Reg_No", "Student_Name", "Project_Type", "Project_Title", "Guide_ERP", "Guide_Name"]
        )
    else:
        students_df["Panel_No"] = students_df["Panel_No"].apply(norm_panel)

    return panels_df, students_df


# Rubric criteria loading, filtering, previous-score lookup, and mark validation.
def _parse_single_criteria_df(raw: pd.DataFrame, project_type: str, id_prefix: str) -> list[dict]:
    """Convert one criteria worksheet into normalized rubric records."""
    raw = raw.dropna(how="all").reset_index(drop=True)
    if raw.empty:
        return []
    raw.columns = [clean_header_text(c) for c in raw.columns]
    crit_col = raw.columns[0]
    max_col = raw.columns[1] if len(raw.columns) > 1 else None
    rows = []
    seq = 1
    for _, r in raw.iterrows():
        cname = clean_header_text(r[crit_col])
        if not cname or cname.lower() in {"nan", "total", "grand total"}:
            continue
        try:
            mval = float(r[max_col]) if max_col is not None and pd.notna(r[max_col]) else 10.0
        except Exception:
            mval = 10.0
        if not math.isfinite(mval) or mval <= 0:
            raise ValueError(f"Max_Marks must be a finite number greater than 0 for criterion '{cname}' in '{project_type}'.")
        if any(norm_col_key(existing["Criterion_Name"]) == norm_col_key(cname) for existing in rows):
            raise ValueError(f"Duplicate criterion name '{cname}' in '{project_type}'. Criterion names must be unique.")
        rows.append(
            {
                "Project_Type": project_type,
                "Criterion_ID": f"{id_prefix}{seq}",
                "Criterion_Name": cname,
                "Max_Marks": mval,
            }
        )
        seq += 1
    return rows


def panel_sheet_review(sheet_name: str) -> str | None:
    """Recognise optional explicit review labels without changing generic sheets."""
    name = sheet_name.lower()
    match = re.search(r"review[\s_-]*([123])(?!\d)|(?<![a-z0-9])r[\s_-]*([123])(?![a-z0-9])", name)
    if match:
        number = match.group(1) or match.group(2)
        return {"1": "Review-1", "2": "Review-2", "3": "Final"}[number]
    if re.search(r"(?<![a-z])final(?:[\s_-]*review)?(?![a-z])", name):
        return "Final"
    return None


def parse_criteria_file(uploaded_file, review_name=None, *, include_guide=True) -> tuple[pd.DataFrame, pd.DataFrame | None]:
    """Select the target review's panel sheets; guide criteria are common.

    Generic sheet names remain supported. Explicitly labelled sheets must
    match the selected review; never silently use a different review's sheet.
    """
    name = uploaded_file.name.lower()
    if name.endswith(".csv"):
        raise ValueError("Please upload an Excel (.xlsx / .xls) Criteria file.")
    xls = pd.ExcelFile(uploaded_file)
    panel_sheets: dict[str, str] = {}
    panel_candidates: dict[str, list[tuple[str | None, str]]] = {}
    guide_sheets: dict[str, str] = {}
    single_guide_sheet: str | None = None

    for sheet_name in xls.sheet_names:
        norm = re.sub(r"[^a-z]", "", sheet_name.lower())
        if norm in {"guide", "guiderubric", "guidecriteria", "guidemarks"}:
            single_guide_sheet = sheet_name
            continue
        is_guide_sheet = norm.startswith("guide")
        if any(k in norm for k in ("offcampus", "internship", "offsite")):
            if is_guide_sheet:
                guide_sheets[TYPE_OFFCAMPUS] = sheet_name
            else:
                panel_candidates.setdefault(TYPE_OFFCAMPUS, []).append((panel_sheet_review(sheet_name), sheet_name))
        elif any(k in norm for k in ("inhouse", "internal")):
            if is_guide_sheet:
                guide_sheets[TYPE_INHOUSE] = sheet_name
            else:
                panel_candidates.setdefault(TYPE_INHOUSE, []).append((panel_sheet_review(sheet_name), sheet_name))

    for project_type, candidates in panel_candidates.items():
        tagged = [(review, sheet) for review, sheet in candidates if review is not None]
        if tagged:
            choices = [sheet for review, sheet in tagged if review == review_name]
            if not choices:
                raise ValueError(f"No '{project_type}' rubric sheet specifically for {review_name or 'the selected review'}. "
                                 "Upload the correct review workbook or name its sheets for that review.")
        else:
            choices = [sheet for _, sheet in candidates]
        if len(choices) != 1:
            raise ValueError(f"Multiple '{project_type}' rubric sheets match {review_name or 'the workbook'}. Keep exactly one.")
        panel_sheets[project_type] = choices[0]

    missing_sheets = [t for t in (TYPE_INHOUSE, TYPE_OFFCAMPUS) if t not in panel_sheets]
    if missing_sheets:
        raise ValueError(
            f"Criteria Excel must contain sheets for '{TYPE_INHOUSE}' and '{TYPE_OFFCAMPUS}'. Missing: {', '.join(missing_sheets)}."
        )

    panel_rows = []
    panel_rows.extend(_parse_single_criteria_df(pd.read_excel(xls, sheet_name=panel_sheets[TYPE_INHOUSE]), TYPE_INHOUSE, "IH_C"))
    panel_rows.extend(_parse_single_criteria_df(pd.read_excel(xls, sheet_name=panel_sheets[TYPE_OFFCAMPUS]), TYPE_OFFCAMPUS, "OC_C"))
    if not panel_rows:
        raise ValueError("The criteria workbook contains no valid panel criteria rows.")
    for project_type in (TYPE_INHOUSE, TYPE_OFFCAMPUS):
        if not any(row["Project_Type"] == project_type for row in panel_rows):
            raise ValueError(f"No valid panel rubric rows for '{project_type}'.")

    cols = ["Project_Type", "Criterion_ID", "Criterion_Name", "Max_Marks"]
    if not include_guide:
        return pd.DataFrame(panel_rows, columns=cols), None

    guide_rows = []
    if single_guide_sheet is not None:
        g_rows = _parse_single_criteria_df(pd.read_excel(xls, sheet_name=single_guide_sheet), TYPE_ALL, "G_C")
        if not g_rows:
            raise ValueError(f"The '{single_guide_sheet}' tab has no valid criterion rows.")
        guide_rows.extend(g_rows)
    else:
        g_ih_sheet = guide_sheets.get(TYPE_INHOUSE, panel_sheets[TYPE_INHOUSE])
        g_oc_sheet = guide_sheets.get(TYPE_OFFCAMPUS, panel_sheets[TYPE_OFFCAMPUS])
        guide_rows.extend(_parse_single_criteria_df(pd.read_excel(xls, sheet_name=g_ih_sheet), TYPE_INHOUSE, "GIH_C"))
        guide_rows.extend(_parse_single_criteria_df(pd.read_excel(xls, sheet_name=g_oc_sheet), TYPE_OFFCAMPUS, "GOC_C"))
    if not guide_rows:
        raise ValueError("The criteria workbook contains no valid guide criteria rows.")

    return pd.DataFrame(panel_rows, columns=cols), pd.DataFrame(guide_rows, columns=cols)


def get_criteria_for_type(criteria_df: pd.DataFrame, project_type: str) -> pd.DataFrame:
    """Select the rubric rows applicable to a requested project type."""
    if criteria_df.empty:
        return criteria_df
    target_type = normalize_project_type(project_type)
    df = criteria_df.copy()
    if "Project_Type" not in df.columns or (df["Project_Type"].astype(str).str.strip() == "").all():
        return df.copy()
    matched = df[df["Project_Type"].apply(normalize_project_type) == target_type].copy()
    if not matched.empty:
        return matched
    universal = df[df["Project_Type"].apply(normalize_project_type) == TYPE_ALL].copy()
    if not universal.empty:
        return universal
    return df.copy()


def get_prev_score(prev_row: dict, criterion_name: str) -> float:
    """Retrieve a previously saved score for a criterion, defaulting safely when absent."""
    if not prev_row:
        return 0.0
    raw = prev_row.get(criterion_name, None)
    if raw is None:
        tk = norm_col_key(criterion_name)
        for k, v in prev_row.items():
            if norm_col_key(k) == tk:
                raw = v
                break
    try:
        value = float(raw) if raw not in (None, "", "AB") else 0.0
        return value if math.isfinite(value) else 0.0
    except Exception:
        return 0.0


def is_valid_saved_record(row_dict: dict, max_possible: float) -> bool:
    """Check whether a stored mark record has a valid status and score total."""
    if not row_dict:
        return False
    status = str(row_dict.get("Status", "")).strip().upper()
    remarks = str(row_dict.get("Remarks", "")).strip()
    if not remarks:
        return False
    if status == "AB":
        return str(row_dict.get("Total_Marks", "")).strip().upper() == "AB"
    if status == "PRESENT":
        try:
            tot = float(row_dict.get("Total_Marks", ""))
            return math.isfinite(tot) and 0.0 <= tot <= (max_possible + 1e-6)
        except Exception:
            return False
    return False


def validate_and_compute_scores(
    crit_records: list[dict], raw_scores: dict[str, float], is_absent: bool
) -> tuple[dict, str | float, list[str]]:
    """Validate criterion marks against limits and calculate the rounded total score."""
    final_scores = {}
    errors = []
    if is_absent:
        for crow in crit_records:
            cname = clean_header_text(crow["Criterion_Name"])
            final_scores[cname] = "AB"
        return final_scores, "AB", []

    computed_total = 0.0
    for crow in crit_records:
        cname = clean_header_text(crow["Criterion_Name"])
        max_m = float(crow["Max_Marks"])
        try:
            val = float(raw_scores.get(cname))
        except Exception:
            errors.append(f"{cname}: invalid numeric value")
            continue
        if pd.isna(val) or val < 0.0 or val > max_m:
            errors.append(f"{cname}: must be between 0 and {max_m}")
        else:
            val_rounded = round(val, 2)
            final_scores[cname] = val_rounded
            computed_total += val_rounded
    return final_scores, round(computed_total, 2), errors


# Session cleanup helpers used when panel or guide users log out or expire.
def clear_panel_auth_state():
    """Remove panel login and pending OTP values from Streamlit session state."""
    for k in [
        "active_panel", "active_user", "active_panel_review", "panel_login_at",
        "otp_pending_panel", "otp_pending_user", "otp_pending_email", "otp_pending_scope",
    ]:
        st.session_state.pop(k, None)


def clear_guide_auth_state():
    """Remove guide login and pending OTP values from Streamlit session state."""
    for k in [
        "active_guide_erp", "active_guide_email", "active_guide_name", "guide_login_at",
        "guide_otp_pending_erp", "guide_otp_pending_email", "guide_otp_pending_name", "guide_otp_pending_scope",
    ]:
        st.session_state.pop(k, None)


# ---------------------------------------------------------
# 4. HEADER BANNER & TABS
# ---------------------------------------------------------
# Only the panel and mark-evaluation setup need the current review.
# Guide status is fetched inside the authenticated Mark Entry workspace.
_active_vit_section = st.session_state.get("vit_active_section", "Panel In-charge")
_needs_review = _active_vit_section in {"Panel In-charge", "Project Evaluation"} or (
    _active_vit_section == "Admin Setup"
    and st.session_state.get("unified_mark_workspace", "Mark Evaluation") == "Mark Evaluation"
)
# Read the review switch authoritatively on evaluation-page reruns; a
# cache in another Streamlit worker must not retain the previous review.
active_review_global = db.get_active_review() if _needs_review else None

# The integrated app.py renders the single shared VIT SCORE header.
# Keep the active review settings here for the role tabs, without repeating banners.

is_panel_logged_in = bool(st.session_state.get("active_panel") and st.session_state.get("active_user"))
is_guide_logged_in = bool(st.session_state.get("active_guide_erp") and st.session_state.get("active_guide_email"))
is_admin_logged_in = bool(st.session_state.get("admin_logged_in", False))

# The integrated app.py owns the single four-option navigation bar.
# Render only the selected evaluation workspace here; all existing workflow
# forms, authentication, calculations, and nested tabs remain unchanged.
_active_vit_section = st.session_state.get("vit_active_section", "Panel In-charge")
tab_panel = st.container() if _active_vit_section == "Panel In-charge" else None
tab_guide = st.container() if _active_vit_section == "Guide Mark Entry" else None
tab_admin = st.container() if _active_vit_section == "Admin Setup" else None

# Project Evaluation is a landing route; default it to Panel In-charge when
# there is no explicit role selection.
if _active_vit_section == "Project Evaluation":
    tab_panel = st.container()

# ---------------------------------------------------------
# 5. TAB 1: PANEL IN-CHARGE MARK ENTRY (SCOPED TO ACTIVE REVIEW)
# ---------------------------------------------------------
if tab_panel is not None:
  with tab_panel:
      if st.session_state.get("_panel_save_message"):
          st.success(st.session_state.pop("_panel_save_message"))
      if st.session_state.get("active_panel") and st.session_state.get("active_panel_review") != active_review_global:
          clear_panel_auth_state()
          st.warning("The active review has changed. Please verify your panel login again for the selected review.")
      elif st.session_state.get("active_panel") and time.time() - st.session_state.get("panel_login_at", time.time()) > 1800:
          clear_panel_auth_state()
          st.warning("Panel session expired after 30 minutes. Please verify via OTP again.")
# PANEL WORKFLOW: OTP login, roster loading, mark entry, validation, save, and panel locking.

      active_panel = st.session_state.get("active_panel", "")
      active_user = st.session_state.get("active_user", "")

      if not (active_panel and active_user):
          st.markdown(
              f'<div class="section-card"><h3>🔑 &nbsp; Panel In-charge Login — {esc(REVIEW_LABELS.get(active_review_global, active_review_global))}</h3></div>',
              unsafe_allow_html=True,
          )
          with st.form("panel_login_details", clear_on_submit=False):
              col1, col2 = st.columns(2, gap="large")
              with col1:
                  st.markdown('<div class="auth-card-head-blue">⊞ &nbsp; Panel Number (e.g., P1 or 1)</div>', unsafe_allow_html=True)
                  panel_input = st.text_input(
                      "Panel Number (e.g., P1 or 1)",
                      placeholder="Enter Panel Number",
                      label_visibility="collapsed",
                      key="panel_no_input",
                  ).strip().upper()
              with col2:
                  st.markdown('<div class="auth-card-head-green">☑️ &nbsp; Registered Full VIT Email (with @domain)</div>', unsafe_allow_html=True)
                  user_input = st.text_input(
                      "Registered Full VIT Email (with @domain)",
                      placeholder="Enter your VIT Email ID",
                      label_visibility="collapsed",
                      key="faculty_user_input",
                  ).strip().lower()
              _, otp_btn_col = st.columns([3.2, 1.0])
              with otp_btn_col:
                  send_otp_btn = st.form_submit_button("📨 Send OTP", type="primary", use_container_width=True)

          if send_otp_btn:
              if not panel_input or not user_input:
                  st.error("Enter both Panel Number and full Email Address.")
              elif "@" not in user_input or "." not in user_input.split("@", 1)[-1]:
                  st.error("Please enter your full email address including the domain (e.g., name@vit.ac.in).")
              else:
                  try:
                      panels_df = _cached_read_panels()
                      if panels_df.empty:
                          st.error("No panels found in Supabase. Ask Admin to upload the Panel Schedule PDF.")
                      else:
                          clean_user = extract_username(user_input)
                          clean_panel = norm_panel(panel_input)
                          panels_df["Panel_Norm"] = panels_df["Panel_No"].apply(norm_panel)
                          panels_df["User_Clean"] = panels_df["Incharge_Username"].apply(extract_username)
                          matched = panels_df[
                              (panels_df["Panel_Norm"] == clean_panel) & (panels_df["User_Clean"] == clean_user)
                          ]
                          if matched.empty:
                              st.error("Invalid Panel Number or Email/Username.")
                          else:
                              vit_domain = str(st.secrets.get("VIT_EMAIL_DOMAIN", "vit.ac.in")).strip().lower()
                              sheet_recipients = set()
                              for _, mr in matched.iterrows():
                                  raw_val = str(mr["Incharge_Username"]).replace("'", "").strip().lower()
                                  sheet_recipients.add(raw_val if "@" in raw_val else f"{extract_username(raw_val)}@{vit_domain}")
                              if len(sheet_recipients) != 1:
                                  st.error("Ambiguous panel configuration detected. Contact Admin.")
                              else:
                                  recipient = next(iter(sheet_recipients))
                                  if "@" in user_input and user_input != recipient:
                                      st.error("Entered email does not match the registered email for this Panel.")
                                  else:
                                      scope_key = f"PANEL_{clean_panel}_{clean_user}"
                                      allowed, limit_msg = check_and_record_otp_send(scope_key)
                                      if not allowed:
                                          st.warning(limit_msg)
                                      else:
                                          otp_code = f"{secrets.randbelow(1000000):06d}"
                                          with st.spinner(f"Sending 6-digit OTP to {recipient}..."):
                                              send_otp_email(recipient, f"Panel {clean_panel} ({active_review_global})", otp_code)
                                          store_server_otp(scope_key, hmac_otp(otp_code, f"PANEL_{clean_panel}", clean_user))
                                          st.session_state["otp_pending_panel"] = clean_panel
                                          st.session_state["otp_pending_user"] = clean_user
                                          st.session_state["otp_pending_email"] = recipient
                                          st.session_state["otp_pending_scope"] = scope_key
                                          st.success(f"✅ A 6-digit OTP has been sent to **{recipient}** (valid for 5 minutes).")
                  except Exception as e:
                      st.error(f"Failed to send OTP: {e}")

          if st.session_state.get("otp_pending_scope"):
              pending_email = st.session_state.get("otp_pending_email", "")
              pending_panel = st.session_state.get("otp_pending_panel", "")
              pending_user = st.session_state.get("otp_pending_user", "")
              pending_scope = st.session_state.get("otp_pending_scope", "")
              st.markdown(
                  f'<div class="otp-banner">📩 Enter the 6-digit OTP sent to <b>{esc(pending_email)}</b> for Panel <b>{esc(pending_panel)}</b></div>',
                  unsafe_allow_html=True,
              )
              o_col1, o_col2, o_col3 = st.columns([2, 1, 1])
              with o_col1:
                  entered_otp = st.text_input("6-Digit Verification OTP", max_chars=6, key="otp_code_input").strip()
              with o_col2:
                  st.write("")
                  st.write("")
                  verify_otp_btn = st.button("🔓 Verify & Load Panel", type="primary", use_container_width=True, key="panel_verify_otp")
              with o_col3:
                  st.write("")
                  st.write("")
                  resend_btn = st.button("🔄 Resend OTP", use_container_width=True, key="panel_resend_otp")

              if resend_btn:
                  allowed, limit_msg = check_and_record_otp_send(pending_scope)
                  if not allowed:
                      st.warning(limit_msg)
                  else:
                      try:
                          new_otp = f"{secrets.randbelow(1000000):06d}"
                          with st.spinner(f"Resending OTP to {pending_email}..."):
                              send_otp_email(pending_email, f"Panel {pending_panel} ({active_review_global})", new_otp)
                          store_server_otp(pending_scope, hmac_otp(new_otp, f"PANEL_{pending_panel}", pending_user))
                          st.success(f"✅ New OTP sent to **{pending_email}**.")
                      except Exception as e:
                          st.error(f"Could not resend OTP: {e}")

              if verify_otp_btn:
                  if not entered_otp or len(entered_otp) != 6 or not entered_otp.isdigit():
                      st.error("Please enter a valid 6-digit numeric OTP.")
                  else:
                      ok, err_msg = verify_server_otp(pending_scope, hmac_otp(entered_otp, f"PANEL_{pending_panel}", pending_user))
                      if ok:
                          st.session_state["active_panel"] = pending_panel
                          st.session_state["active_user"] = pending_user
                          st.session_state["active_panel_review"] = active_review_global
                          st.session_state["panel_login_at"] = time.time()
                          for k in ["otp_pending_panel", "otp_pending_user", "otp_pending_email", "otp_pending_scope"]:
                              st.session_state.pop(k, None)
                          st.rerun()
                      else:
                          st.error(err_msg)

      if active_panel and active_user:
          hdr_c1, hdr_c2, hdr_c_lock, hdr_c3 = st.columns([3.8, 3.0, 1.6, 1.3], vertical_alignment="center")
          with hdr_c1:
              st.markdown(
                  f'<div class="section-card-teal" style="margin:0;"><h3>📝 Panel Student Evaluation Entry — {esc(active_review_global)}</h3></div>',
                  unsafe_allow_html=True,
              )
          with hdr_c3:
              if st.button("🚪 Logout from Panel", key="panel_logout", use_container_width=True):
                  clear_panel_auth_state()
                  st.rerun()
          try:
              panels_df = _cached_read_panels()
              students_df = _cached_read_students()
              # Use the latest saved criteria for the active review, not a
              # possibly stale copy cached in another Streamlit worker.
              criteria_df = db.read_criteria(is_guide=False, review_name=active_review_global)
              submitted_df = _cached_read_submitted_panels(review_name=active_review_global)

              panels_df["Panel_Norm"] = panels_df["Panel_No"].apply(norm_panel)
              panels_df["User_Clean"] = panels_df["Incharge_Username"].apply(extract_username)
              matched_panel = panels_df[
                  (panels_df["Panel_Norm"] == norm_panel(active_panel)) & (panels_df["User_Clean"] == active_user)
              ]

              if matched_panel.empty:
                  st.error("Panel assignment could not be verified.")
              else:
                  official_panel_no = norm_panel(matched_panel.iloc[0]["Panel_No"])
                  incharge_name = str(matched_panel.iloc[0]["Incharge_Name"]).strip()
                  venue_info = str(matched_panel.iloc[0].get("Venue", "")).strip()
                  slot_info = str(matched_panel.iloc[0].get("Slot", "")).strip()

                  is_locked = (
                      not submitted_df.empty
                      and (submitted_df["Panel_No"].apply(norm_panel) == official_panel_no).any()
                  )
                  if is_locked:
                      st.warning(
                          f"🔒 Marks for Panel **{official_panel_no}** in **{active_review_global}** are locked. Contact Admin to unlock."
                      )

                  panel_students = students_df[students_df["Panel_No"].apply(norm_panel) == official_panel_no].copy()

                  if panel_students.empty:
                      st.info("No students assigned to this panel yet.")
                  elif criteria_df.empty:
                      st.warning(f"Rubrics for **{active_review_global}** have not been uploaded by Admin yet.")
                  else:
                      panel_mark_regs = tuple(sorted({db.norm_reg_no(r) for r in panel_students["Reg_No"]}))
                      all_panel_marks = _cached_read_marks(
                          is_guide=False, review_name=active_review_global, reg_nos=panel_mark_regs
                      )
                      panel_marks_by_reg = _marks_by_register(all_panel_marks)

                      # Build compact roster summary for instant overview
                      roster_rows = []
                      student_lookup = {}
                      saved_count = 0
                      for _, stu in panel_students.iterrows():
                          reg_no = str(stu["Reg_No"]).strip().upper()
                          stu_name = str(stu["Student_Name"]).strip()
                          proj_title = str(stu["Project_Title"]).strip()
                          stu_proj_type = normalize_project_type(stu.get("Project_Type", TYPE_INHOUSE))
                          stu_criteria_df = get_criteria_for_type(criteria_df, stu_proj_type)
                          crit_records = stu_criteria_df.to_dict("records")
                          max_possible = sum(float(c["Max_Marks"]) for c in crit_records)

                          prev_row = panel_marks_by_reg.get(db.norm_reg_no(reg_no), {})
                          prev_status = str(prev_row.get("Status", "")).upper()
                          row_valid = is_valid_saved_record(prev_row, max_possible)
                          if row_valid:
                              saved_count += 1

                          status_label = (
                              "SAVED"
                              if row_valid and prev_status == "PRESENT"
                              else ("ABSENT (AB)" if row_valid and prev_status == "AB" else "PENDING")
                          )
                          status_icon = "🟢" if status_label == "SAVED" else ("🟠" if status_label == "ABSENT (AB)" else "🟣")
                          total_disp = str(prev_row.get("Total_Marks", "-")) if row_valid else "-"

                          roster_rows.append(
                              {
                                  "Status": f"{status_icon} {status_label}",
                                  "Reg_No": reg_no,
                                  "Student_Name": stu_name,
                                  "Project_Type": stu_proj_type,
                                  "Total_Marks": total_disp,
                              }
                          )
                          student_lookup[reg_no] = {
                              "reg_no": reg_no,
                              "stu_name": stu_name,
                              "proj_title": proj_title,
                              "stu_proj_type": stu_proj_type,
                              "crit_records": crit_records,
                              "max_possible": max_possible,
                              "prev_row": prev_row,
                              "prev_status": prev_status,
                              "row_valid": row_valid,
                              "status_label": status_label,
                              "status_icon": status_icon,
                          }

                      total_stu_count = len(panel_students)
                      present_saved_cnt = sum(1 for r in roster_rows if "🟢 SAVED" in r["Status"])
                      absent_saved_cnt = sum(1 for r in roster_rows if "🟠 ABSENT" in r["Status"])
                      pending_cnt_hdr = sum(1 for r in roster_rows if "PENDING" in r["Status"])
                      pct = int((saved_count / total_stu_count) * 100) if total_stu_count > 0 else 0
                      with hdr_c2:
                          st.markdown(
                              f"""
                              <div class="progress-banner" style="margin:0;">
                                  <div style="display:flex; justify-content:space-between; align-items:center; gap:6px;">
                                      <span>📊 {esc(active_review_global)} Progress: {saved_count} / {total_stu_count} saved for Panel {esc(official_panel_no)} ({pct}%)</span>
                                      <span style="background:#10b981; color:#ffffff; padding:2px 8px; border-radius:999px; font-size:0.75rem; font-weight:800;">{pct}%</span>
                                  </div>
                                  <div class="progress-track"><div class="progress-fill" style="width: {pct}%;"></div></div>
                                  <div style="font-size:0.72rem; font-weight:700; color:#334155; margin-top:4px;">
                                      <span style="color:#059669;">● Saved ({present_saved_cnt})</span> &bull;
                                      <span style="color:#d97706;">● Absent ({absent_saved_cnt})</span> &bull;
                                      <span style="color:#7c3aed;">● Pending ({pending_cnt_hdr})</span>
                                  </div>
                              </div>
                              """,
                              unsafe_allow_html=True,
                          )
                      with hdr_c_lock:
                          if not is_locked:
                              if st.button(
                                  "🔒 Lock & Final Submit",
                                  type="primary",
                                  disabled=(saved_count < total_stu_count),
                                  key="panel_final_submit",
                                  use_container_width=True,
                              ):
                                  db.submit_panel(official_panel_no, active_user, review_name=active_review_global)
                                  _clear_portal_read_cache()
                                  st.success(f"Panel {official_panel_no} locked for {active_review_global}!")
                                  st.rerun()
                          else:
                              st.button("🔒 Panel Locked", disabled=True, key="panel_locked_badge", use_container_width=True)

                      # Quick filter & searchable single-student selector (for random arrival order)
                      all_count = len(roster_rows)
                      pending_count = sum(1 for r in roster_rows if "PENDING" in r["Status"])
                      sel_c1, sel_prev, sel_next, sel_c2 = st.columns([2.6, 0.55, 0.55, 1.3], vertical_alignment="bottom")
                      with sel_c2:
                          status_filter = navigation_cards(
                              "Filter List",
                              ["All", "Pending Only"],
                              format_func=lambda opt: f"All ({all_count})" if opt == "All" else f"Pending Only ({pending_count})",
                              key=f"p_filter_{active_review_global}_{official_panel_no}",
                              compact=True,
                          )

                      filtered_regs = [
                          r["Reg_No"]
                          for r in roster_rows
                          if status_filter == "All" or "PENDING" in r["Status"]
                      ]
                      if not filtered_regs:
                          st.success("🎉 All students in this panel are saved! You can switch to 'All' to review/edit, or click Final Submit & Lock below.")
                      else:
                          option_labels = {
                              reg: f"{student_lookup[reg]['status_icon']} {reg} — {student_lookup[reg]['stu_name']} [{student_lookup[reg]['stu_proj_type']}]"
                              for reg in filtered_regs
                          }
                          sel_key = f"p_sel_{active_review_global}_{official_panel_no}_{status_filter}"
                          if sel_key in st.session_state and st.session_state[sel_key] not in filtered_regs:
                              st.session_state.pop(sel_key, None)
                          with sel_c1:
                              selected_reg = st.selectbox(
                                  f"🔍 Select Student to Evaluate — Showing {len(filtered_regs)} of {all_count} (type Reg No or Name to search)",
                                  options=filtered_regs,
                                  format_func=lambda r: option_labels[r],
                                  key=sel_key,
                              )
                          cur_idx = filtered_regs.index(selected_reg)
                          def _go_prev(_k=sel_key, _regs=filtered_regs, _i=cur_idx):
                              """Move the selected student to the previous item in the filtered roster."""
                              if _i > 0:
                                  st.session_state[_k] = _regs[_i - 1]

                          def _go_next(_k=sel_key, _regs=filtered_regs, _i=cur_idx):
                              """Move the selected student to the next item in the filtered roster."""
                              if _i < len(_regs) - 1:
                                  st.session_state[_k] = _regs[_i + 1]

                          with sel_prev:
                              st.button(
                                  "← Prev",
                                  disabled=(cur_idx <= 0),
                                  key=f"prev_{sel_key}",
                                  on_click=_go_prev,
                                  use_container_width=True,
                              )
                          with sel_next:
                              st.button(
                                  "Next →",
                                  disabled=(cur_idx >= len(filtered_regs) - 1),
                                  key=f"next_{sel_key}",
                                  on_click=_go_next,
                                  use_container_width=True,
                              )

                          info = student_lookup[selected_reg]
                          reg_no = info["reg_no"]
                          stu_name = info["stu_name"]
                          proj_title = info["proj_title"]
                          stu_proj_type = info["stu_proj_type"]
                          crit_records = info["crit_records"]
                          max_possible = info["max_possible"]
                          prev_row = info["prev_row"]
                          prev_status = info["prev_status"]
                          row_valid = info["row_valid"]
                          num_cols = min(3, max(1, len(crit_records)))
                          # Changed rubrics invalidate unsaved positional marks.
                          rubric_version = hashlib.sha256(repr(crit_records).encode("utf-8")).hexdigest()[:16]

                          status_badge = (
                              f"🟢 SAVED ({prev_row.get('Total_Marks', '')})"
                              if row_valid and prev_status == "PRESENT"
                              else ("🟠 ABSENT (AB)" if row_valid and prev_status == "AB" else "🟣 PENDING")
                          )

                          with st.container(border=True):
                              st.markdown(f"#### {status_badge}  |  {esc(reg_no)} — {esc(stu_name)}")
                              if proj_title:
                                  st.markdown(
                                      f"<div style='font-size:1.25rem; font-weight:700; color:#1e293b; margin:2px 0 8px 0;'>Project Title: {esc(proj_title)}</div>",
                                      unsafe_allow_html=True,
                                  )
                              pill_cls = "ptype-pill-offcampus" if stu_proj_type == TYPE_OFFCAMPUS else "ptype-pill-inhouse"
                              meta_c1, meta_c2, _ = st.columns([2.2, 1.8, 3.0], vertical_alignment="center")
                              with meta_c1:
                                  st.markdown(
                                      f'<div class="{pill_cls}" style="margin:0;">📂 {esc(active_review_global)} Rubric: {esc(stu_proj_type)} ({len(crit_records)} Criteria • Max {max_possible:.1f})</div>',
                                      unsafe_allow_html=True,
                                  )
                              with meta_c2:
                                  is_absent = st.checkbox(
                                      "Mark Student Absent (AB)",
                                      value=(prev_status == "AB"),
                                      key=f"ab_{active_review_global}_{reg_no}",
                                      disabled=is_locked,
                                  )

                              with st.container():
                                  raw_entered_scores = {}
                                  display_total = 0.0
                                  panel_exceed_errors = []
                                  for row_start in range(0, len(crit_records), num_cols):
                                      row_items = crit_records[row_start : row_start + num_cols]
                                      cols = st.columns(num_cols)
                                      for col_idx, crow in enumerate(row_items):
                                          c_idx = row_start + col_idx
                                          cname = clean_header_text(crow["Criterion_Name"])
                                          max_m = float(crow["Max_Marks"])
                                          w_key = f"m_{active_review_global}_{reg_no}_{rubric_version}_{c_idx}"
                                          prev_val = get_prev_score(prev_row, cname) if prev_row else None
                                          default_m = min(max(prev_val, 0.0), max_m) if prev_val is not None else None
                                          cur_val = st.session_state.get(w_key, default_m)
                                          is_exceeded = (not is_absent) and (cur_val is not None) and (float(cur_val) > max_m or float(cur_val) < 0.0)
                                          card_cls = "mark-card-error" if is_exceeded else f"mark-card-{c_idx % 5}"
                                          with cols[col_idx]:
                                              icon = get_criterion_icon(cname)
                                              st.markdown(
                                                  f'<div class="mark-card-wrap {card_cls}"><div class="mark-card-title">{icon} {esc(cname)}<br>(Max {max_m:.1f})</div></div>',
                                                  unsafe_allow_html=True,
                                              )
                                              val = st.number_input(
                                                  f"{cname} (Max {max_m})",
                                                  min_value=0.0,
                                                  value=default_m,
                                                  step=0.5,
                                                  placeholder=f"0 – {max_m}",
                                                  format="%.1f",
                                                  key=w_key,
                                                  label_visibility="collapsed",
                                                  disabled=is_locked or is_absent,
                                              )
                                              if (not is_absent) and (val is not None) and (float(val) > max_m):
                                                  st.markdown(f'<div class="mark-card-err-msg">⚠️ Exceeds Max {max_m:.1f}!</div>', unsafe_allow_html=True)
                                                  panel_exceed_errors.append(f"{cname} (Max {max_m:.1f})")
                                          raw_entered_scores[cname] = val
                                          if not is_absent and val is not None:
                                              display_total += val

                                  prev_rem_val = str(prev_row.get("Remarks", "")).strip()
                                  default_rem = (
                                      prev_rem_val if prev_rem_val else "Absent"
                                  ) if is_absent else (
                                      "" if prev_rem_val.lower() == "absent" else prev_rem_val
                                  )
                                  p_rem_key = f"rem_{active_review_global}_{reg_no}_{'ab' if is_absent else 'pr'}"
                                  p_pending_key = f"pending_{p_rem_key}"
                                  if p_pending_key in st.session_state:
                                      st.session_state[p_rem_key] = st.session_state.pop(p_pending_key)
                                  elif p_rem_key not in st.session_state:
                                      st.session_state[p_rem_key] = default_rem
                                  rem_lbl_c1, rem_lbl_c2, _ = st.columns([1.8, 1.4, 4.8], vertical_alignment="center")
                                  with rem_lbl_c1:
                                      st.markdown(
                                          "<div style='font-weight:800; font-size:0.92rem; color:#0f766e;'>"
                                          "💬 Panel Remarks <span style='color:#dc2626;'>(Mandatory *)</span></div>",
                                          unsafe_allow_html=True,
                                      )
                                  with rem_lbl_c2:
                                      polish_p_clicked = st.button(
                                          "✨ Polish with AI",
                                          key=f"polish_p_{active_review_global}_{reg_no}",
                                          disabled=is_locked or is_absent,
                                          use_container_width=True,
                                      )

                                  remarks = st.text_input(
                                      "Panel Remarks (Mandatory *)",
                                      placeholder="Enter panel evaluation remarks (required)...",
                                      key=p_rem_key,
                                      label_visibility="collapsed",
                                      disabled=is_locked,
                                  )

                                  # Clickable quick-fill chips (work alongside manual typing)
                                  chip_c1, chip_c2, chip_c3 = st.columns(3, gap="small")
                                  chip_clicked = None
                                  with chip_c1:
                                      if st.button("💬 Good progress", key=f"chip1_{active_review_global}_{reg_no}", disabled=is_locked or is_absent, use_container_width=True):
                                          chip_clicked = "Good progress"
                                  with chip_c2:
                                      if st.button("💬 Improve literature survey", key=f"chip2_{active_review_global}_{reg_no}", disabled=is_locked or is_absent, use_container_width=True):
                                          chip_clicked = "Improve literature survey"
                                  with chip_c3:
                                      if st.button("💬 Needs clearer architecture", key=f"chip3_{active_review_global}_{reg_no}", disabled=is_locked or is_absent, use_container_width=True):
                                          chip_clicked = "Needs clearer architecture"

                                  if panel_exceed_errors and not is_absent:
                                      st.markdown(
                                          f'<div class="mark-val-error-banner">⚠️ <span>Fix validation errors: Score exceeds maximum allowed ({esc(", ".join(panel_exceed_errors))})</span></div>',
                                          unsafe_allow_html=True,
                                      )

                                  bot_c1, bot_c2, _ = st.columns([2.2, 2.0, 3.8], vertical_alignment="center")
                                  with bot_c1:
                                      if is_absent:
                                          st.markdown('<div class="score-pill-ab" style="margin:0;">⚠️ Status: <span>AB (Absent)</span></div>', unsafe_allow_html=True)
                                      elif panel_exceed_errors:
                                          st.markdown(
                                              f'<div class="score-pill-error" style="margin:0;">🎯 Total Score: <span>-- / {max_possible:.1f}</span></div>'
                                              f'<div class="invalid-score-badge" style="margin-left:6px;">⚠️ Invalid Score entered</div>',
                                              unsafe_allow_html=True,
                                          )
                                      else:
                                          st.markdown(
                                              f'<div class="score-pill" style="margin:0;">🎯 Total Score: <span>{display_total:.1f} / {max_possible:.1f}</span></div>',
                                              unsafe_allow_html=True,
                                          )
                                  with bot_c2:
                                      save_btn_label = (
                                          "⚠️ Fix Exceeded Marks"
                                          if (panel_exceed_errors and not is_absent)
                                          else f"💾 Save {active_review_global} Marks"
                                      )
                                      save_clicked = st.button(
                                          save_btn_label,
                                          key=f"save_p_{active_review_global}_{reg_no}_{rubric_version}",
                                          type="primary",
                                          disabled=is_locked or (bool(panel_exceed_errors) and not is_absent),
                                          use_container_width=True,
                                      )

                              if chip_clicked and not is_locked and not is_absent:
                                  cur_r = str(st.session_state.get(p_rem_key, "")).strip()
                                  st.session_state[p_pending_key] = f"{cur_r}. {chip_clicked}" if cur_r else chip_clicked
                                  st.rerun()

                              if polish_p_clicked and not is_locked and not is_absent:
                                  raw_p_rem = str(st.session_state.get(p_rem_key, "")).strip()
                                  if not raw_p_rem:
                                      st.warning("Type a rough remark first, then click Polish with AI.")
                                  else:
                                      with st.spinner("Polishing remark with AI..."):
                                          polished_p, ai_err_p = polish_remarks_with_ai(raw_p_rem)
                                      if ai_err_p:
                                          st.warning(ai_err_p)
                                      else:
                                          st.session_state[p_pending_key] = polished_p
                                          st.success("✨ Remark polished! Review it and click Save.")
                                          st.rerun()

                              if save_clicked and not is_locked:
                                  clean_remarks = remarks.strip() or ("Absent" if is_absent else "")
                                  validated_scores, computed_total, val_errors = validate_and_compute_scores(
                                      crit_records, raw_entered_scores, is_absent
                                  )
                                  if not clean_remarks:
                                      st.error("Panel Remarks are mandatory.")
                                  elif val_errors:
                                      st.error("Invalid marks:\n- " + "\n- ".join(val_errors))
                                  else:
                                      record = {
                                          "Panel_No": official_panel_no,
                                          "Reg_No": reg_no,
                                          "Student_Name": stu_name,
                                          "Project_Type": stu_proj_type,
                                          "Status": "AB" if is_absent else "PRESENT",
                                          "Total_Marks": computed_total,
                                          "Remarks": clean_remarks,
                                          "Updated_By": active_user,
                                      }
                                      with st.spinner("Saving review marks..."), measure("panel marks save"):
                                          db.upsert_panel_mark(
                                              record, validated_scores, review_name=active_review_global,
                                              enforce_live_guard=True,
                                          )
                                      _invalidate_saved_mark_cache(
                                          is_guide=False, review_name=active_review_global, reg_nos=panel_mark_regs
                                      )
                                      st.session_state["_panel_save_message"] = f"Saved {active_review_global} marks for {reg_no} ({stu_name})."
                                      st.rerun()


          except Exception as e:
              st.error(f"Database error: {e}")

  # ---------------------------------------------------------
# 6. TAB 2: GUIDE PORTAL (MARK ENTRY + REVIEW COMMENTS + GUIDE CHANGE REQUESTS)
# ---------------------------------------------------------
# GUIDE WORKFLOW: guide OTP login, guided-student mark entry, panel-review comments, and guide-change requests.
if tab_guide is not None:
  with tab_guide:
      if st.session_state.get("_guide_save_message"):
          st.success(st.session_state.pop("_guide_save_message"))
      if st.session_state.get("active_guide_erp") and time.time() - (st.session_state.get("guide_login_at") or 0) >= 1800:
          clear_guide_auth_state()
          st.warning("Guide session expired after 30 minutes. Please verify via OTP again.")

      active_guide_erp = st.session_state.get("active_guide_erp", "")
      active_guide_email = st.session_state.get("active_guide_email", "")
      active_guide_name = st.session_state.get("active_guide_name", "")

      if not (active_guide_erp and active_guide_email):
          st.markdown('<div class="section-card"><h3>🔑 Guide Login — OTP Verification</h3></div>', unsafe_allow_html=True)
          with st.form("guide_login_details", clear_on_submit=False):
              g_col1, g_col2, g_col3 = st.columns([2, 2, 1])
              with g_col1:
                  guide_email_input = st.text_input("Registered Full VIT Email (with @domain)", key="guide_email_login_input").strip().lower()
              with g_col2:
                  guide_erp_input = st.text_input("Guide ERP ID", placeholder="10889", key="guide_erp_login_input").strip()
              with g_col3:
                  st.write("")
                  st.write("")
                  guide_send_otp_btn = st.form_submit_button("📧 Send OTP", type="primary", use_container_width=True)

          if guide_send_otp_btn:
              if not guide_email_input and not guide_erp_input:
                  st.error("Enter your registered full VIT Email and/or Guide ERP ID.")
              elif guide_email_input and ("@" not in guide_email_input or "." not in guide_email_input.split("@", 1)[-1]):
                  st.error("Please enter your full email address including the domain (e.g., name@vit.ac.in).")
              else:
                  try:
                      guides_df = _cached_read_guides()
                      if guides_df.empty:
                          st.error("No guides found in Supabase.")
                      else:
                          guides_df["ERP_Norm"] = guides_df["Guide_ERP"].apply(display_erp)
                          guides_df["Email_Clean"] = guides_df["Guide_Email"].astype(str).str.replace("'", "").str.strip().str.lower()
                          guides_df["User_Clean"] = guides_df["Email_Clean"].apply(extract_username)
                          matched_g = guides_df.copy()
                          if guide_email_input:
                              if "@" in guide_email_input:
                                  matched_g = matched_g[matched_g["Email_Clean"] == guide_email_input]
                              else:
                                  matched_g = matched_g[matched_g["User_Clean"] == extract_username(guide_email_input)]
                          if guide_erp_input:
                              matched_g = matched_g[matched_g["ERP_Norm"] == display_erp(guide_erp_input)]

                          unique_identities = matched_g[["Guide_ERP", "Email_Clean"]].drop_duplicates()
                          if matched_g.empty:
                              st.error("Guide Email / ERP ID not found.")
                          elif len(unique_identities) > 1:
                              st.error("Multiple records matched. Enter BOTH exact VIT Email and Guide ERP ID.")
                          else:
                              g_row = matched_g.iloc[0]
                              g_erp_found = erp_text(g_row["Guide_ERP"])
                              g_email_found = str(g_row["Email_Clean"]).strip()
                              g_name_found = str(g_row.get("Guide_Name", "")).strip()
                              g_scope_key = f"GUIDE_{g_erp_found}_{g_email_found}"
                              allowed, limit_msg = check_and_record_otp_send(g_scope_key)
                              if not allowed:
                                  st.warning(limit_msg)
                              else:
                                  otp_code = f"{secrets.randbelow(1000000):06d}"
                                  with st.spinner(f"Sending 6-digit OTP to {g_email_found}..."):
                                      send_otp_email(g_email_found, f"Guide ERP {display_erp(g_erp_found)}", otp_code)
                                  store_server_otp(g_scope_key, hmac_otp(otp_code, f"GUIDE_{g_erp_found}", g_email_found))
                                  st.session_state["guide_otp_pending_erp"] = g_erp_found
                                  st.session_state["guide_otp_pending_email"] = g_email_found
                                  st.session_state["guide_otp_pending_name"] = g_name_found
                                  st.session_state["guide_otp_pending_scope"] = g_scope_key
                                  st.success(f"✅ A 6-digit OTP has been sent to **{g_email_found}**.")
                  except Exception as e:
                      st.error(f"Failed to send Guide OTP: {e}")

          if st.session_state.get("guide_otp_pending_scope"):
              g_pend_email = st.session_state.get("guide_otp_pending_email", "")
              g_pend_erp = st.session_state.get("guide_otp_pending_erp", "")
              g_pend_name = st.session_state.get("guide_otp_pending_name", "")
              g_pend_scope = st.session_state.get("guide_otp_pending_scope", "")
              st.markdown(
                  f'<div class="otp-banner">📩 Enter the 6-digit OTP sent to <b>{esc(g_pend_email)}</b> (Guide ERP: <b>{esc(display_erp(g_pend_erp))}</b>)</div>',
                  unsafe_allow_html=True,
              )
              go_col1, go_col2, go_col3 = st.columns([2, 1, 1])
              with go_col1:
                  g_entered_otp = st.text_input("6-Digit Verification OTP", max_chars=6, key="guide_otp_code_input").strip()
              with go_col2:
                  st.write("")
                  st.write("")
                  g_verify_btn = st.button("🔓 Verify & Load Students", type="primary", use_container_width=True, key="guide_verify_otp")
              with go_col3:
                  st.write("")
                  st.write("")
                  g_resend_btn = st.button("🔄 Resend OTP", use_container_width=True, key="guide_resend_otp")

              if g_resend_btn:
                  allowed, limit_msg = check_and_record_otp_send(g_pend_scope)
                  if not allowed:
                      st.warning(limit_msg)
                  else:
                      try:
                          new_otp = f"{secrets.randbelow(1000000):06d}"
                          with st.spinner(f"Resending OTP to {g_pend_email}..."):
                              send_otp_email(g_pend_email, f"Guide ERP {display_erp(g_pend_erp)}", new_otp)
                          store_server_otp(g_pend_scope, hmac_otp(new_otp, f"GUIDE_{g_pend_erp}", g_pend_email))
                          st.success(f"✅ New OTP sent to **{g_pend_email}**.")
                      except Exception as e:
                          st.error(f"Could not resend OTP: {e}")

              if g_verify_btn:
                  if not g_entered_otp or len(g_entered_otp) != 6 or not g_entered_otp.isdigit():
                      st.error("Please enter a valid 6-digit numeric OTP.")
                  else:
                      ok, err_msg = verify_server_otp(g_pend_scope, hmac_otp(g_entered_otp, f"GUIDE_{g_pend_erp}", g_pend_email))
                      if ok:
                          st.session_state["active_guide_erp"] = g_pend_erp
                          st.session_state["active_guide_email"] = g_pend_email
                          st.session_state["active_guide_name"] = g_pend_name
                          st.session_state["guide_login_at"] = time.time()
                          for k in ["guide_otp_pending_erp", "guide_otp_pending_email", "guide_otp_pending_name", "guide_otp_pending_scope"]:
                              st.session_state.pop(k, None)
                          st.rerun()
                      else:
                          st.error(err_msg)

      if active_guide_erp and active_guide_email:
          g_top_c1, g_top_c2 = st.columns([5.2, 1.3], vertical_alignment="center")
          with g_top_c1:
              st.success(f"✅ OTP Verified | Guide: **{active_guide_name or active_guide_email}** | ERP ID: **{display_erp(active_guide_erp)}**")
          with g_top_c2:
              if st.button("🚪 Logout from Guide Portal", key="guide_logout", use_container_width=True):
                  clear_guide_auth_state()
                  st.rerun()

          try:
              guide_workspace = navigation_cards(
                  "Guide Workspace",
                  ["📝 Mark Entry", "💬 View Review Comments", "🔄 Guide Change Requests"],
                  label_visibility="collapsed",
                  format_func=lambda v: {"📝 Mark Entry": "Guide Marks", "💬 View Review Comments": "Review Comments", "🔄 Guide Change Requests": "Guide Change Requests"}[v],
                  key=f"guide_workspace_{active_guide_erp}",
              )
              if guide_workspace == "🔄 Guide Change Requests":
                  from guide_selection_portal import render_guide_requests
                  render_guide_requests()
              else:
                  students_df = guide_db.guide_evaluation_roster()
                  students_df["ERP_Norm"] = students_df.apply(
                      lambda r: norm_erp(r.get("Guide_ERP", "")) or extract_erp_from_guide_text(r.get("Guide_Name", "")),
                      axis=1,
                  )
                  guide_students = students_df[students_df["ERP_Norm"] == norm_erp(active_guide_erp)].copy()

              # Only render the selected guide workspace. Streamlit st.tabs()
              # evaluates every tab on every rerun, which caused extra DB reads.
              # --- SUB-TAB 1: GUIDE MARK ENTRY (PANEL-STYLE SINGLE STUDENT VIEW) ---
              if guide_workspace == "📝 Mark Entry":
                  # Show automatic assignments immediately, without bypassing the
                  # existing scheduling, rubric or mark-entry controls.
                  pending_roster = guide_db.unscheduled_guide_students(
                      _cached_read_guide_assignments(active_guide_erp), guide_students
                  )
                  if not pending_roster.empty:
                      with st.expander(f"Assigned students awaiting evaluation roster ({len(pending_roster)})", expanded=True):
                          st.dataframe(display_erp_frame(pending_roster), hide_index=True, use_container_width=True)
                          st.caption("Guide mapping is saved. Mark entry becomes available when the administrator loads the evaluation roster and criteria.")
                  if not _cached_is_guide_entry_enabled():
                      st.markdown('<div class="section-card-amber"><h3>🔒 Guide Mark Entry — Currently Closed</h3></div>', unsafe_allow_html=True)
                      st.warning("Guide Mark Entry is currently **disabled** by the Administrator. Review comments and guide-change requests remain available in their respective workspaces.")
                      if st.button("🔄 Check Again", key="guide_check_enabled_btn"):
                          _cached_is_guide_entry_enabled.clear()
                          st.rerun()
                  else:
                      guide_criteria_df = _cached_read_criteria(is_guide=True)
                      submitted_guide_df = _cached_read_submitted_guides()

                      is_guide_locked = (
                          not submitted_guide_df.empty
                          and (submitted_guide_df["Guide_ERP"].apply(norm_erp) == norm_erp(active_guide_erp)).any()
                      )
                      if is_guide_locked:
                          st.warning("🔒 Your guide marks have been finalized and locked.")

                      if guide_students.empty:
                          st.info(f"No students mapped to Guide ERP ID **{display_erp(active_guide_erp)}**.")
                      elif guide_criteria_df.empty:
                          st.warning("Guide evaluation criteria have not been uploaded by Admin yet.")
                      else:
                          guide_mark_regs = tuple(sorted({db.norm_reg_no(r) for r in guide_students["Reg_No"]}))
                          all_guide_marks = _cached_read_marks(is_guide=True, reg_nos=guide_mark_regs)
                          guide_marks_by_reg = _marks_by_register(all_guide_marks)

                          # Build compact roster summary for instant overview
                          g_roster_rows = []
                          g_student_lookup = {}
                          g_saved_count = 0
                          for _, stu in guide_students.iterrows():
                              reg_no = str(stu["Reg_No"]).strip().upper()
                              stu_name = str(stu["Student_Name"]).strip()
                              stu_panel = norm_panel(stu.get("Panel_No", ""))
                              proj_title = str(stu["Project_Title"]).strip()
                              stu_proj_type = normalize_project_type(stu.get("Project_Type", TYPE_INHOUSE))
                              stu_criteria_df = get_criteria_for_type(guide_criteria_df, stu_proj_type)
                              crit_records = stu_criteria_df.to_dict("records")
                              max_possible = sum(float(c["Max_Marks"]) for c in crit_records)

                              prev_row = guide_marks_by_reg.get(db.norm_reg_no(reg_no), {})
                              prev_status = str(prev_row.get("Status", "")).upper()
                              row_valid = is_valid_saved_record(prev_row, max_possible)
                              if row_valid:
                                  g_saved_count += 1

                              status_label = (
                                  "SAVED"
                                  if row_valid and prev_status == "PRESENT"
                                  else ("ABSENT (AB)" if row_valid and prev_status == "AB" else "PENDING")
                              )
                              status_icon = "🟢" if status_label == "SAVED" else ("🟠" if status_label == "ABSENT (AB)" else "🟣")

                              g_roster_rows.append(
                                  {
                                      "Status": f"{status_icon} {status_label}",
                                      "Reg_No": reg_no,
                                      "Student_Name": stu_name,
                                      "Panel_No": stu_panel,
                                      "Project_Type": stu_proj_type,
                                  }
                              )
                              g_student_lookup[reg_no] = {
                                  "reg_no": reg_no,
                                  "stu_name": stu_name,
                                  "stu_panel": stu_panel,
                                  "proj_title": proj_title,
                                  "stu_proj_type": stu_proj_type,
                                  "guide_name_raw": str(stu.get("Guide_Name", "")).strip(),
                                  "crit_records": crit_records,
                                  "max_possible": max_possible,
                                  "prev_row": prev_row,
                                  "prev_status": prev_status,
                                  "row_valid": row_valid,
                                  "status_label": status_label,
                                  "status_icon": status_icon,
                              }

                          g_total_count = len(guide_students)
                          g_present_saved_cnt = sum(1 for r in g_roster_rows if "🟢 SAVED" in r["Status"])
                          g_absent_saved_cnt = sum(1 for r in g_roster_rows if "🟠 ABSENT" in r["Status"])
                          g_pending_cnt_hdr = sum(1 for r in g_roster_rows if "PENDING" in r["Status"])
                          g_pct = int((g_saved_count / g_total_count) * 100) if g_total_count > 0 else 0

                          gh_c1, gh_c2, gh_c_lock = st.columns([3.8, 3.2, 1.8], vertical_alignment="center")
                          with gh_c1:
                              st.markdown(
                                  '<div class="section-card-teal" style="margin:0;"><h3>📝 Guided Students Evaluation Entry</h3></div>',
                                  unsafe_allow_html=True,
                              )
                          with gh_c2:
                              st.markdown(
                                  f"""
                                  <div class="progress-banner" style="margin:0;">
                                      <div style="display:flex; justify-content:space-between; align-items:center; gap:6px;">
                                          <span>📊 Guide Progress: {g_saved_count} / {g_total_count} saved ({g_pct}%)</span>
                                          <span style="background:#10b981; color:#ffffff; padding:2px 8px; border-radius:999px; font-size:0.75rem; font-weight:800;">{g_pct}%</span>
                                      </div>
                                      <div class="progress-track"><div class="progress-fill" style="width: {g_pct}%;"></div></div>
                                      <div style="font-size:0.72rem; font-weight:700; color:#334155; margin-top:4px;">
                                          <span style="color:#059669;">● Saved ({g_present_saved_cnt})</span> &bull;
                                          <span style="color:#d97706;">● Absent ({g_absent_saved_cnt})</span> &bull;
                                          <span style="color:#7c3aed;">● Pending ({g_pending_cnt_hdr})</span>
                                      </div>
                                  </div>
                                  """,
                                  unsafe_allow_html=True,
                              )
                          with gh_c_lock:
                              if not is_guide_locked:
                                  if st.button(
                                      "🔒 Lock & Final Submit",
                                      type="primary",
                                      disabled=(g_saved_count < g_total_count),
                                      key="guide_final_submit",
                                      use_container_width=True,
                                  ):
                                      db.submit_guide(active_guide_erp, active_guide_name, active_guide_email)
                                      _clear_portal_read_cache()
                                      st.success("Your guide marks have been locked and submitted!")
                                      st.rerun()
                              else:
                                  st.button("🔒 Guide Locked", disabled=True, key="guide_locked_badge", use_container_width=True)

                          # Quick filter & searchable single-student selector (same as Panel login)
                          g_all_count = len(g_roster_rows)
                          g_pending_count = sum(1 for r in g_roster_rows if "PENDING" in r["Status"])
                          gs_c1, gs_prev, gs_next, gs_c2 = st.columns([2.6, 0.55, 0.55, 1.3], vertical_alignment="bottom")
                          with gs_c2:
                              g_status_filter = navigation_cards(
                                  "Filter List",
                                  ["All", "Pending Only"],
                                  format_func=lambda opt: f"All ({g_all_count})" if opt == "All" else f"Pending Only ({g_pending_count})",
                                  key=f"g_filter_{active_guide_erp}",
                                  compact=True,
                              )

                          g_filtered_regs = [
                              r["Reg_No"]
                              for r in g_roster_rows
                              if g_status_filter == "All" or "PENDING" in r["Status"]
                          ]
                          if not g_filtered_regs:
                              st.success("🎉 All guided students are saved! You can switch to 'All' to review/edit, or click Lock & Final Submit above.")
                          else:
                              g_option_labels = {
                                  reg: f"{g_student_lookup[reg]['status_icon']} {reg} — {g_student_lookup[reg]['stu_name']} [Panel {g_student_lookup[reg]['stu_panel']} • {g_student_lookup[reg]['stu_proj_type']}]"
                                  for reg in g_filtered_regs
                              }
                              g_sel_key = f"g_sel_{active_guide_erp}_{g_status_filter}"
                              if g_sel_key in st.session_state and st.session_state[g_sel_key] not in g_filtered_regs:
                                  st.session_state.pop(g_sel_key, None)
                              with gs_c1:
                                  g_selected_reg = st.selectbox(
                                      f"🔍 Select Student to Evaluate — Showing {len(g_filtered_regs)} of {g_all_count} (type Reg No or Name to search)",
                                      options=g_filtered_regs,
                                      format_func=lambda r: g_option_labels[r],
                                      key=g_sel_key,
                                  )
                              g_cur_idx = g_filtered_regs.index(g_selected_reg)

                              def _g_go_prev(_k=g_sel_key, _regs=g_filtered_regs, _i=g_cur_idx):
                                  """Move the guide portal selection to the previous guided student."""
                                  if _i > 0:
                                      st.session_state[_k] = _regs[_i - 1]

                              def _g_go_next(_k=g_sel_key, _regs=g_filtered_regs, _i=g_cur_idx):
                                  """Move the guide portal selection to the next guided student."""
                                  if _i < len(_regs) - 1:
                                      st.session_state[_k] = _regs[_i + 1]

                              with gs_prev:
                                  st.button(
                                      "← Prev",
                                      disabled=(g_cur_idx <= 0),
                                      key=f"prev_{g_sel_key}",
                                      on_click=_g_go_prev,
                                      use_container_width=True,
                                  )
                              with gs_next:
                                  st.button(
                                      "Next →",
                                      disabled=(g_cur_idx >= len(g_filtered_regs) - 1),
                                      key=f"next_{g_sel_key}",
                                      on_click=_g_go_next,
                                      use_container_width=True,
                                  )

                              g_info = g_student_lookup[g_selected_reg]
                              reg_no = g_info["reg_no"]
                              stu_name = g_info["stu_name"]
                              stu_panel = g_info["stu_panel"]
                              proj_title = g_info["proj_title"]
                              stu_proj_type = g_info["stu_proj_type"]
                              crit_records = g_info["crit_records"]
                              max_possible = g_info["max_possible"]
                              prev_row = g_info["prev_row"]
                              prev_status = g_info["prev_status"]
                              row_valid = g_info["row_valid"]
                              num_cols = min(3, max(1, len(crit_records)))

                              status_badge = (
                                  f"🟢 SAVED ({prev_row.get('Total_Marks', '')})"
                                  if row_valid and prev_status == "PRESENT"
                                  else ("🟠 ABSENT (AB)" if row_valid and prev_status == "AB" else "🟣 PENDING")
                              )

                              with st.container(border=True):
                                  st.markdown(f"#### {status_badge}  |  Panel {esc(stu_panel)}  |  {esc(reg_no)} — {esc(stu_name)}")
                                  if proj_title:
                                      st.markdown(
                                          f"<div style='font-size:1.25rem; font-weight:700; color:#1e293b; margin:2px 0 8px 0;'>Project Title: {esc(proj_title)}</div>",
                                          unsafe_allow_html=True,
                                      )
                                  pill_cls = "ptype-pill-offcampus" if stu_proj_type == TYPE_OFFCAMPUS else "ptype-pill-inhouse"
                                  g_meta_c1, g_meta_c2, _ = st.columns([2.2, 1.9, 2.9], vertical_alignment="center")
                                  with g_meta_c1:
                                      st.markdown(
                                          f'<div class="{pill_cls}" style="margin:0;">📂 Guide Rubric ({esc(stu_proj_type)}): {len(crit_records)} Criteria • Max {max_possible:.1f}</div>',
                                          unsafe_allow_html=True,
                                      )
                                  with g_meta_c2:
                                      is_absent = st.checkbox(
                                          "Mark Student Absent / N/A (AB)",
                                          value=(prev_status == "AB"),
                                          key=f"g_ab_{active_guide_erp}_{reg_no}",
                                          disabled=is_guide_locked,
                                      )

                                  with st.container():
                                      raw_entered_scores = {}
                                      display_total = 0.0
                                      guide_exceed_errors = []
                                      for row_start in range(0, len(crit_records), num_cols):
                                          row_items = crit_records[row_start : row_start + num_cols]
                                          cols = st.columns(num_cols)
                                          for col_idx, crow in enumerate(row_items):
                                              c_idx = row_start + col_idx
                                              cname = clean_header_text(crow["Criterion_Name"])
                                              max_m = float(crow["Max_Marks"])
                                              w_key = f"gm_{active_guide_erp}_{reg_no}_{c_idx}"
                                              prev_val = get_prev_score(prev_row, cname) if prev_row else None
                                              default_m = min(max(prev_val, 0.0), max_m) if prev_val is not None else None
                                              cur_val = st.session_state.get(w_key, default_m)
                                              is_exceeded = (not is_absent) and (cur_val is not None) and (float(cur_val) > max_m or float(cur_val) < 0.0)
                                              card_cls = "mark-card-error" if is_exceeded else f"mark-card-{c_idx % 5}"
                                              with cols[col_idx]:
                                                  icon = get_criterion_icon(cname)
                                                  st.markdown(
                                                      f'<div class="mark-card-wrap {card_cls}"><div class="mark-card-title">{icon} {esc(cname)}<br>(Max {max_m:.1f})</div></div>',
                                                      unsafe_allow_html=True,
                                                  )
                                                  val = st.number_input(
                                                      f"{cname} (Max {max_m})",
                                                      min_value=0.0,
                                                      value=default_m,
                                                      step=0.5,
                                                      placeholder=f"0 – {max_m}",
                                                      format="%.1f",
                                                      key=w_key,
                                                      label_visibility="collapsed",
                                                      disabled=is_guide_locked or is_absent,
                                                  )
                                                  if (not is_absent) and (val is not None) and (float(val) > max_m):
                                                      st.markdown(f'<div class="mark-card-err-msg">⚠️ Exceeds Max {max_m:.1f}!</div>', unsafe_allow_html=True)
                                                      guide_exceed_errors.append(f"{cname} (Max {max_m:.1f})")
                                              raw_entered_scores[cname] = val
                                              if not is_absent and val is not None:
                                                  display_total += val

                                      prev_g_rem_val = str(prev_row.get("Remarks", "")).strip()
                                      default_g_rem = (
                                          prev_g_rem_val if prev_g_rem_val else "Absent"
                                      ) if is_absent else (
                                          "" if prev_g_rem_val.lower() == "absent" else prev_g_rem_val
                                      )
                                      g_rem_key = f"g_rem_{active_guide_erp}_{reg_no}_{'ab' if is_absent else 'pr'}"
                                      g_pending_key = f"pending_{g_rem_key}"
                                      if g_pending_key in st.session_state:
                                          st.session_state[g_rem_key] = st.session_state.pop(g_pending_key)
                                      elif g_rem_key not in st.session_state:
                                          st.session_state[g_rem_key] = default_g_rem

                                      grem_lbl_c1, grem_lbl_c2, _ = st.columns([1.8, 1.4, 4.8], vertical_alignment="center")
                                      with grem_lbl_c1:
                                          st.markdown(
                                              "<div style='font-weight:800; font-size:0.92rem; color:#0f766e;'>"
                                              "💬 Guide Remarks <span style='color:#dc2626;'>(Mandatory *)</span></div>",
                                              unsafe_allow_html=True,
                                          )
                                      with grem_lbl_c2:
                                          polish_g_clicked = st.button(
                                              "✨ Polish with AI",
                                              key=f"polish_g_{active_guide_erp}_{reg_no}",
                                              disabled=is_guide_locked or is_absent,
                                              use_container_width=True,
                                          )

                                      g_remarks = st.text_input(
                                          "Guide Remarks (Mandatory *)",
                                          placeholder="Enter guide evaluation remarks (required)...",
                                          key=g_rem_key,
                                          label_visibility="collapsed",
                                          disabled=is_guide_locked,
                                      )

                                      # Clickable quick-fill chips
                                      gchip_c1, gchip_c2, gchip_c3 = st.columns(3, gap="small")
                                      gchip_clicked = None
                                      with gchip_c1:
                                          if st.button("💬 Good progress", key=f"gchip1_{active_guide_erp}_{reg_no}", disabled=is_guide_locked or is_absent, use_container_width=True):
                                              gchip_clicked = "Good progress"
                                      with gchip_c2:
                                          if st.button("💬 Regular in meetings", key=f"gchip2_{active_guide_erp}_{reg_no}", disabled=is_guide_locked or is_absent, use_container_width=True):
                                              gchip_clicked = "Regular in meetings"
                                      with gchip_c3:
                                          if st.button("💬 Needs more testing", key=f"gchip3_{active_guide_erp}_{reg_no}", disabled=is_guide_locked or is_absent, use_container_width=True):
                                              gchip_clicked = "Needs more testing"

                                      if guide_exceed_errors and not is_absent:
                                          st.markdown(
                                              f'<div class="mark-val-error-banner">⚠️ <span>Fix validation errors: Score exceeds maximum allowed ({esc(", ".join(guide_exceed_errors))})</span></div>',
                                              unsafe_allow_html=True,
                                          )

                                      gbot_c1, gbot_c2, _ = st.columns([2.2, 2.0, 3.8], vertical_alignment="center")
                                      with gbot_c1:
                                          if is_absent:
                                              st.markdown('<div class="score-pill-ab" style="margin:0;">⚠️ Status: <span>AB (Absent)</span></div>', unsafe_allow_html=True)
                                          elif guide_exceed_errors:
                                              st.markdown(
                                                  f'<div class="score-pill-error" style="margin:0;">🎯 Guide Total: <span>-- / {max_possible:.1f}</span></div>'
                                                  f'<div class="invalid-score-badge" style="margin-left:6px;">⚠️ Invalid Score entered</div>',
                                                  unsafe_allow_html=True,
                                              )
                                          else:
                                              st.markdown(
                                                  f'<div class="score-pill" style="margin:0;">🎯 Guide Total Score: <span>{display_total:.1f} / {max_possible:.1f}</span></div>',
                                                  unsafe_allow_html=True,
                                              )
                                      with gbot_c2:
                                          g_save_label = (
                                              "⚠️ Fix Exceeded Marks"
                                              if (guide_exceed_errors and not is_absent)
                                              else f"💾 Save Guide Marks"
                                          )
                                          g_save_clicked = st.button(
                                              g_save_label,
                                              key=f"save_g_{active_guide_erp}_{reg_no}",
                                              type="primary",
                                              disabled=is_guide_locked or (bool(guide_exceed_errors) and not is_absent),
                                              use_container_width=True,
                                          )

                                  if gchip_clicked and not is_guide_locked and not is_absent:
                                      cur_gr = str(st.session_state.get(g_rem_key, "")).strip()
                                      st.session_state[g_pending_key] = f"{cur_gr}. {gchip_clicked}" if cur_gr else gchip_clicked
                                      st.rerun()

                                  if polish_g_clicked and not is_guide_locked and not is_absent:
                                      raw_g_rem = str(st.session_state.get(g_rem_key, "")).strip()
                                      if not raw_g_rem:
                                          st.warning("Type a rough remark first, then click Polish with AI.")
                                      else:
                                          with st.spinner("Polishing remark with AI..."):
                                              polished_g, ai_err_g = polish_remarks_with_ai(raw_g_rem)
                                          if ai_err_g:
                                              st.warning(ai_err_g)
                                          else:
                                              st.session_state[g_pending_key] = polished_g
                                              st.success("✨ Remark polished! Review it and click Save.")
                                              st.rerun()

                                  if g_save_clicked and not is_guide_locked:
                                      clean_g_remarks = g_remarks.strip() or ("Absent" if is_absent else "")
                                      validated_scores, computed_total, val_errors = validate_and_compute_scores(
                                          crit_records, raw_entered_scores, is_absent
                                      )
                                      if not clean_g_remarks:
                                          st.error("Guide Remarks are mandatory.")
                                      elif val_errors:
                                          st.error("Invalid marks:\n- " + "\n- ".join(val_errors))
                                      else:
                                          record = {
                                              "Guide_ERP": active_guide_erp,
                                              "Guide_Name": display_erp_labels(active_guide_name or g_info["guide_name_raw"]),
                                              "Panel_No": stu_panel,
                                              "Reg_No": reg_no,
                                              "Student_Name": stu_name,
                                              "Project_Type": stu_proj_type,
                                              "Status": "AB" if is_absent else "PRESENT",
                                              "Total_Marks": computed_total,
                                              "Remarks": clean_g_remarks,
                                              "Updated_By": active_guide_email,
                                              "Updated_At": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
                                          }
                                          with st.spinner("Saving guide marks..."), measure("guide marks save"):
                                              db.upsert_guide_mark(record, validated_scores, enforce_live_guard=True)
                                          _invalidate_saved_mark_cache(is_guide=True, reg_nos=guide_mark_regs)
                                          st.session_state["_guide_save_message"] = f"Saved Guide marks for {reg_no} ({stu_name})."
                                          st.rerun()

              # --- SUB-TAB 2: VIEW REVIEW COMMENTS (ALL STUDENTS, NO MARKS SHOWN) ---
              if guide_workspace == "💬 View Review Comments":
                  st.markdown('<div class="section-card"><h3>💬 Panel Review Comments for Your Guided Students</h3></div>', unsafe_allow_html=True)
                  if guide_students.empty:
                      st.info(f"No students mapped to Guide ERP ID **{display_erp(active_guide_erp)}**.")
                  else:
                      rev_key = f"g_comments_rev_filter_{active_guide_erp}"
                      # Migrate widget state from the previous label-only dropdown.
                      prior = st.session_state.get(rev_key)
                      if prior and prior != "All Reviews":
                          try:
                              canonical = db.canonical_review_name(prior)
                          except ValueError:
                              canonical = "All Reviews"
                          if prior != canonical:
                              st.session_state[rev_key] = canonical
                      rev_filter = navigation_cards(
                          "Select Review", ["All Reviews"] + REVIEW_OPTIONS,
                          format_func=lambda value: REVIEW_LABELS.get(value, value),
                          key=rev_key,
                          compact=True,
                      )
                      reviews_to_show = tuple(REVIEW_OPTIONS if rev_filter == "All Reviews" else [rev_filter])
                      st.button("🔄 Refresh Review Comments", key=f"refresh_review_comments_{active_guide_erp}")
                      st.caption("Saved panel comments are available after saving; refresh to see the latest remarks.")
                      my_regs = tuple(sorted({db.norm_reg_no(reg) for reg in guide_students["Reg_No"]}))
                      with st.spinner("Loading review comments..."), measure("guide review comments"):
                          saved_comments = db.read_review_comments(reviews_to_show, my_regs)
                      comments_df = _build_guide_comment_rows(guide_students, saved_comments, reviews_to_show)
                      if comments_df.empty:
                          st.info("No review comments found.")
                      else:
                          st.dataframe(display_erp_frame(comments_df), use_container_width=True, hide_index=True)
                          csv_bytes = display_erp_frame(comments_df).to_csv(index=False).encode("utf-8")
                          st.download_button(
                              "⬇️ Download Review Comments (.csv)",
                              data=csv_bytes,
                              file_name=f"VIT_SCORE_Review_Comments_{display_erp(active_guide_erp)}.csv",
                              mime="text/csv",
                              key=f"dl_g_comments_{active_guide_erp}",
                          )

          except Exception as e:
              st.error(f"Database error: {e}")

  # ---------------------------------------------------------
# 7. TAB 3: ADMIN SETUP, REVIEW SWITCHER, EMAILS & 4-MARK EXPORT
# ---------------------------------------------------------
# ADMIN WORKFLOW: administrator login, scheduling, review controls, imports, exports, and audit tools.
if tab_admin is not None:
  with tab_admin:
      admin_auth.require_admin()
      if admin_auth.is_authenticated():
          try:
              admin_actor = admin_auth.actor()
              admin_workspace = st.session_state.get("unified_mark_workspace", "Mark Evaluation")
              if admin_workspace == "Review 1 & 2 Scheduler":
                  _render_review_scheduler()
              elif admin_workspace == "Final Review / FAT Scheduler":
                  _render_fat_scheduler()
              else:
                  # All existing mark-evaluation administration actions are grouped here.
                  # Switching tabs keeps the other workspace's controls out of view.

                  mark_group = st.session_state.get("unified_mark_section_group")
                  options = mark_tasks(mark_group)
                  # Separate widget keys avoid a stale report selection when
                  # the administrator switches to Evaluation or vice versa.
                  selection_key = f"adm_mark_task_{mark_group or 'legacy'}_v2"
                  if st.session_state.get(selection_key) not in options:
                      previous = st.session_state.get("adm_mark_eval_section")
                      st.session_state[selection_key] = previous if previous in options else options[0]
                  mark_admin_section = navigation_cards(
                      "Task", options,
                      format_func=lambda v: MARK_LABELS.get(v, v),
                      key=selection_key,
                      compact=True,
                  )
                  st.session_state["adm_mark_eval_section"] = mark_admin_section
                  render_context({
                      "Settings & Uploads": "mark_settings",
                      "Live Progress & Export": "live",
                      "Pending Entries": "pending",
                      "Consolidated Summary": "summary",
                      "Unlock Entries": "unlock",
                      "Audit Log": "mark_audit",
                  }[mark_admin_section])
                  if mark_admin_section == "Settings & Uploads":
                      # --- GLOBAL 4-MARK CONTROLS ---
    # Global evaluation settings: choose the active review and open/close guide entry.
                      st.markdown('<div class="section-card"><h3>🎛️ Global 4-Mark Evaluation Controls</h3></div>', unsafe_allow_html=True)
                      controls = db.read_review_controls()
                      if controls["review"] != active_review_global:
                          st.rerun()
                      current_rev = controls["review"]
                      review_label = REVIEW_LABELS[current_rev]
                      st.caption(f"Current evaluation run: {controls['run_id']} • {review_label}")
                      progress_cols = st.columns(4)
                      progress_cols[0].metric("Roster Students", controls["total_students"])
                      progress_cols[1].metric("Valid Marks Saved", controls["valid_students"])
                      progress_cols[2].metric("Assigned Panels", controls["total_panels"])
                      progress_cols[3].metric("Completed Panels", controls["completed_panels"])
                      if controls["unassigned_students"]:
                          st.warning(f"{controls['unassigned_students']} students have no valid panel assignment.")
                      if controls["is_complete"]:
                          st.success(f"{review_label}: all assigned panels completed final submission.")
                      else:
                          st.info(f"{review_label} is incomplete. All assigned students need valid marks and all panels must finalize.")
                          if controls["pending_panels"]:
                              with st.expander("Pending Panels — marks and final submission", expanded=True):
                                  st.dataframe(pd.DataFrame(controls["pending_panels"]), use_container_width=True, hide_index=True)
                      if controls["missing_prerequisites"]:
                          st.warning("Earlier reviews incomplete: " + ", ".join(controls["missing_prerequisites"]) +
                                     ". Return to the earlier review and complete it before uploading another panel rubric.")
                      panel_upload_allowed = not controls["rubrics_locked"] and not controls["missing_prerequisites"]
                      c_rev, c_guide = st.columns(2)
                      with c_rev:
                          selected_rev = st.selectbox(
                              "Active Panel Review (Applies to all Panels)",
                              options=REVIEW_OPTIONS,
                              format_func=lambda value: REVIEW_LABELS[value],
                              index=REVIEW_OPTIONS.index(current_rev) if current_rev in REVIEW_OPTIONS else 0,
                          )
                          current_index = REVIEW_OPTIONS.index(current_rev)
                          selected_index = REVIEW_OPTIONS.index(selected_rev)
                          advancing = selected_index > current_index
                          blocked = advancing and (
                              selected_index != current_index + 1
                              or not controls["is_complete"]
                              or bool(controls["missing_prerequisites"])
                          )
                          if blocked:
                              st.warning("Complete all preceding panel submissions and advance one review at a time.")
                          if st.button("Update Active Panel Review", type="primary",
                                       use_container_width=True, disabled=blocked or selected_rev == current_rev):
                              try:
                                  db.set_active_review(selected_rev, actor=admin_actor)
                              except ValueError as review_error:
                                  st.error(str(review_error))
                              else:
                                  st.session_state.pop("pending_upload_preview", None)
                                  st.session_state.pop("last_save_status", None)
                                  _clear_portal_read_cache()
                                  st.success(f"Switched portal to **{selected_rev}**!")
                                  st.rerun()

                      with c_guide:
                          g_enabled = _cached_is_guide_entry_enabled()
                          st.write(f"**Guide Mark Entry Status:** {'🟢 ENABLED' if g_enabled else '🔴 DISABLED'}")
                          if g_enabled:
                              if st.button("🔴 Disable Guide Mark Entry", use_container_width=True, key="admin_disable_guide_btn"):
                                  db.set_guide_entry_enabled(False, actor=admin_actor)
                                  pc.guide_enabled.clear()
                                  st.rerun()
                          else:
                              if st.button("🟢 Enable Guide Mark Entry", type="primary", use_container_width=True, key="admin_enable_guide_btn"):
                                  db.set_guide_entry_enabled(True, actor=admin_actor)
                                  pc.guide_enabled.clear()
                                  st.rerun()

                      # --- UPLOAD SCHEDULE & CRITERIA ---
    # Import workflow: upload schedule/rubric files, preview parsed data, then explicitly save to Supabase.
                      st.markdown(
                          f'<div class="section-card-amber"><h3>📂 Schedule &amp; Criteria Upload (Panel Rubric → {esc(active_review_global)})</h3></div>',
                          unsafe_allow_html=True,
                      )
                      saved_panel_criteria = db.read_criteria(is_guide=False, review_name=active_review_global)
                      review_label = REVIEW_LABELS[active_review_global]
                      st.markdown(f"**Currently saved panel rubrics — {review_label}**")
                      if saved_panel_criteria.empty:
                          st.warning(f"No panel rubrics saved for {review_label}. Upload its criteria Excel below. "
                                     "Switching the active review does not copy rubrics from another review.")
                      else:
                          st.dataframe(saved_panel_criteria, use_container_width=True, hide_index=True)
                          totals = saved_panel_criteria.groupby("Project_Type")["Max_Marks"].sum()
                          st.caption("Maximum marks: " + " | ".join(f"{ptype}: {total:g}" for ptype, total in totals.items()))
                      if controls["rubrics_locked"]:
                          st.warning(f"{review_label} panel rubrics are locked because panel marks or submissions exist. "
                                     "Existing criteria cannot be replaced. Guide-only upload is still available.")
                      elif controls["missing_prerequisites"]:
                          st.warning("Panel rubric upload is blocked until all earlier reviews are complete. "
                                     "Guide-only upload remains independent.")
                      st.caption("To update only rubrics, leave the schedule PDF empty. Existing panel allocations and marks are not changed.")
                      u_col1, u_col2 = st.columns(2)
                      with u_col1:
                          pdf_file = st.file_uploader("1. Upload Panel Schedule PDF (Optional if only updating criteria)", type=["pdf"],
                                                      key=f"evaluation_schedule_{active_review_global}")
                      with u_col2:
                          download_excel_template("criteria", "evaluation_criteria")
                          crit_file = st.file_uploader(
                              f"2. Upload Panel Criteria Excel for {review_label} ('In-House', 'Off-Campus Internship')",
                              type=["xlsx", "xls"],
                              key=f"evaluation_criteria_{active_review_global}",
                          )
                          update_guide_rubrics = st.checkbox(
                              "Also update the common Guide rubrics" if panel_upload_allowed else "Update common Guide rubrics only",
                              value=active_review_global == "Review-1" and panel_upload_allowed,
                              key=f"evaluation_update_guide_{active_review_global}_{'panel' if panel_upload_allowed else 'guide_only'}",
                              help="Guide rubrics remain independent. If panel rubrics are locked, only explicitly selected Guide criteria can be saved.",
                          )

                      act_col1, act_col2 = st.columns([2, 1])
                      with act_col1:
                          preview_btn = st.button("🔍 Step 1: Parse & Preview", type="primary", use_container_width=True)
                      with act_col2:
                          reset_btn = st.button("🗑️ Clear Marks & Locks", use_container_width=True)

                      if reset_btn:
                          try:
                              backup_bytes = make_backup_workbook()
                              if not backup_bytes:
                                  raise RuntimeError("The backup workbook is empty.")
                              st.session_state["reset_confirmation_required"] = True
                              st.session_state["reset_backup_bytes"] = backup_bytes
                          except Exception as backup_err:
                              st.session_state.pop("reset_confirmation_required", None)
                              st.session_state.pop("reset_backup_bytes", None)
                              st.error(f"Backup could not be created. No data was cleared. Details: {backup_err}")

                      if st.session_state.get("reset_confirmation_required"):
                          st.error("DANGER: Clears marks & submission locks. Download backup first.")
                          st.download_button(
                              "⬇️ Download Backup (.xlsx)",
                              data=st.session_state.get("reset_backup_bytes", b""),
                              file_name=f"VIT_SCORE_Backup_{datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx",
                              mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                          )
                          scope_choice = st.radio(
                              "What do you want to clear?",
                              [f"Only {active_review_global} panel marks & locks", "ALL 4 marks & locks (Review 1, 2, Final & Guide)"],
                          )
                          confirm_reset = st.checkbox("I confirm I downloaded the backup.", key="confirm_full_reset")
                          c_yes, c_no = st.columns(2)
                          with c_yes:
                              if st.button("⚠️ Confirm Clear", type="primary", disabled=not confirm_reset):
                                  db.clear_all_marks_and_locks(
                                      review_name=active_review_global if scope_choice.startswith("Only") else None
                                  )
                                  _clear_portal_read_cache()
                                  db.append_audit("CLEAR_MARKS", admin_actor, "", "", scope_choice)
                                  st.session_state.pop("reset_confirmation_required", None)
                                  st.session_state.pop("reset_backup_bytes", None)
                                  st.success("Cleared successfully.")
                                  st.rerun()
                          with c_no:
                              if st.button("Cancel"):
                                  st.session_state.pop("reset_confirmation_required", None)
                                  st.session_state.pop("reset_backup_bytes", None)
                                  st.rerun()

                      if preview_btn:
                          if crit_file is None and pdf_file is None:
                              st.warning("Upload at least the Criteria Excel file (or both PDF and Excel).")
                          else:
                              try:
                                  if crit_file is not None and not panel_upload_allowed and not update_guide_rubrics:
                                      raise ValueError("Panel rubric upload is blocked. Enable Guide-only upload or remove the criteria file.")
                                  with st.spinner("Parsing uploaded files..."):
                                      panels_df_p, students_df_p = (
                                          parse_schedule_pdf(pdf_file.read()) if pdf_file is not None else (None, None)
                                      )
                                      panel_criteria_p, guide_criteria_p = (
                                          parse_criteria_file(crit_file, review_name=active_review_global,
                                                              include_guide=update_guide_rubrics)
                                          if crit_file is not None else (None, None)
                                      )
                                      if not panel_upload_allowed:
                                          panel_criteria_p = None
                                      st.session_state["pending_upload_preview"] = {
                                          "run_id": controls["run_id"],
                                          "review_name": active_review_global,
                                          "created_at": datetime.now().isoformat(timespec="seconds"),
                                          "panels_df": panels_df_p,
                                          "students_df": students_df_p,
                                          "panel_criteria_df": panel_criteria_p,
                                          "guide_criteria_df": guide_criteria_p,
                                      }
                                      st.success("✅ Files parsed! Review below and click Save.")
                              except Exception as parse_err:
                                  st.error(f"Parsing failed: {parse_err}")

                      last_save = st.session_state.get("last_save_status")
                      if last_save:
                          lvl, msg = last_save
                          if lvl == "success":
                              st.success(msg)
                          else:
                              st.error(msg)

                      preview_data = st.session_state.get("pending_upload_preview")
                      if preview_data:
                          preview_review = preview_data.get("review_name", active_review_global)
                          if preview_review != active_review_global:
                              st.warning(
                                  f"This preview was created for {preview_review}, but the active review is now {active_review_global}. "
                                  "Discard this preview and parse the files again before saving."
                              )
                          else:
                              st.caption(f"Preview prepared for {preview_review} on {preview_data.get('created_at', 'unknown time')}.")
                          if preview_data["panel_criteria_df"] is not None:
                              st.markdown(f"**Panel Criteria Preview ({preview_review}):**")
                              st.dataframe(preview_data["panel_criteria_df"], use_container_width=True, hide_index=True)
                          if preview_data["guide_criteria_df"] is not None:
                              st.markdown("**Guide Criteria Preview:**")
                              st.dataframe(preview_data["guide_criteria_df"], use_container_width=True, hide_index=True)
                          if preview_data["panels_df"] is not None:
                              st.markdown("**Panels Preview:**")
                              st.dataframe(preview_data["panels_df"], use_container_width=True, hide_index=True)
                          if preview_data["students_df"] is not None:
                              st.markdown("**Students Preview:**")
                              st.dataframe(display_erp_frame(preview_data["students_df"].head(20)), use_container_width=True, hide_index=True)

                          mismatch = (preview_review != active_review_global or preview_data.get("run_id") != controls["run_id"])
                          rubric_upload_blocked = preview_data["panel_criteria_df"] is not None and not panel_upload_allowed
                          if rubric_upload_blocked:
                              st.warning("Panel rubric upload is now blocked. Discard or re-parse this preview.")
                          if mismatch:
                              st.warning(
                                  f"Preview review or run ({preview_review} / {preview_data.get('run_id')}) no longer matches the active review and run. "
                                  "Re-run Step 1 after updating Active Panel Review, or discard this preview."
                              )
                          sv1, sv2 = st.columns([2, 1])
                          with sv1:
                              if st.button(
                                  "💾 Step 2: Confirm & Save to Supabase",
                                  type="primary", use_container_width=True,
                                  disabled=mismatch or rubric_upload_blocked,
                                  key=f"confirm_save_preview_{active_review_global}",
                              ):
                                  try:
                                      with st.spinner("Saving records to Supabase in optimized batches..."):
                                          db.replace_evaluation_upload(preview_data,admin_actor,active_review_global,
                                                                       expected_run_id=preview_data.get("run_id"))
                                          _clear_portal_read_cache()
                                      st.session_state.pop("pending_upload_preview", None)
                                      st.session_state["last_save_status"] = ("success", "✅ Saved to Supabase and rebuilt Excel-style SQL views!")
                                  except Exception as save_err:
                                      st.session_state["last_save_status"] = ("error", f"❌ Save failed: {type(save_err).__name__}: {save_err}")
                                  st.rerun()
                          with sv2:
                              if st.button("❌ Discard Preview", use_container_width=True, key=f"discard_preview_{active_review_global}"):
                                  st.session_state.pop("pending_upload_preview", None)
                                  st.rerun()

                  if mark_admin_section == "Live Progress & Export":
                      # --- KPIs & CONSOLIDATED 4-MARK EXPORT ---
    # Reporting workflow: show live completion, pending submissions, consolidated marks, and unlock controls.
                      st.markdown('<div class="section-card-teal"><h3>📊 Master Exports &amp; Live Progress</h3></div>', unsafe_allow_html=True)
                      panels_df = _cached_read_panels()
                      students_master = _cached_read_guide_roster()
                      submitted_df = _cached_read_submitted_panels(review_name=active_review_global)
                      submitted_guide_df = _cached_read_submitted_guides()
                      active_marks_df = _cached_read_marks(is_guide=False, review_name=active_review_global)

                      submitted_norms = set(submitted_df["Panel_No"].apply(norm_panel).tolist()) if not submitted_df.empty else set()
                      pending_count = max(0, len(panels_df) - len(submitted_norms))
                      guide_totals, guide_evaluated, guide_locks = _guide_progress(
                          students_master, _cached_read_marks(is_guide=True), submitted_guide_df)
                      guides_submitted_count = sum(
                          erp in guide_locks and guide_evaluated.get(erp, 0) >= total
                          for erp, total in guide_totals.items())
                      evaluated_students = len(active_marks_df) if not active_marks_df.empty else 0

                      d1, d2, d3, d4 = st.columns(4)
                      d1.markdown(f'<div class="kpi-card kpi-indigo"><div class="kpi-label">🏛️ Panels ({esc(active_review_global)})</div><div class="kpi-value">{len(submitted_norms)} / {len(panels_df)}</div></div>', unsafe_allow_html=True)
                      d2.markdown(f'<div class="kpi-card kpi-amber"><div class="kpi-label">⏳ Pending Panels</div><div class="kpi-value">{pending_count}</div></div>', unsafe_allow_html=True)
                      d3.markdown(f'<div class="kpi-card kpi-emerald"><div class="kpi-label">👨‍🏫 Guides Submitted</div><div class="kpi-value">{guides_submitted_count}</div></div>', unsafe_allow_html=True)
                      d4.markdown(f'<div class="kpi-card kpi-cyan"><div class="kpi-label">🎓 Evaluated ({esc(active_review_global)})</div><div class="kpi-value">{evaluated_students} / {len(students_master)}</div></div>', unsafe_allow_html=True)

                      e_col1, e_col2 = st.columns(2)
                      with e_col1:
                          if st.button("Prepare Complete 4-Mark Excel Workbook", key="adm_prepare_full_marks"):
                              st.session_state.pop("adm_full_marks_bytes", None)
                              with st.spinner("Preparing complete marks workbook..."), measure("complete marks export"):
                                  st.session_state["adm_full_marks_bytes"] = make_backup_workbook()
                          if st.session_state.get("adm_full_marks_bytes"):
                              st.caption("Prepared snapshot — prepare again to include the latest marks and approved guide changes.")
                              st.download_button(
                              "📥 Download Complete 4-Mark Excel Workbook (All Reviews + Guide + Consolidated)",
                              data=st.session_state["adm_full_marks_bytes"],
                              file_name=f"VIT_SCORE_All_4_Marks_{datetime.now().strftime('%Y%m%d_%H%M')}.xlsx",
                              mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                              use_container_width=True,
                          )
                      with e_col2:
                          if st.button("🔄 Refresh Live Status", use_container_width=True):
                              _clear_portal_read_cache()
                              st.session_state.pop("adm_full_marks_bytes", None)
                              st.rerun()

                  if mark_admin_section == "Pending Entries":
                      pending_actions = st.columns(2)
                      prepare_pending = pending_actions[0].button("Prepare all 4 not-posted lists", key="adm_prepare_pending")
                      refresh_pending = pending_actions[1].button("Refresh Pending Entries", key="adm_refresh_pending")
                      if prepare_pending or refresh_pending:
                          pc.invalidate(pc.panels, pc.guide_roster, pc.guides, pc.marks, pc.panel_locks, pc.guide_locks)
                          st.session_state.pop("adm_pending_bytes", None)
                      panels_df = _cached_read_panels()
                      students_master = _cached_read_guide_roster()
                      submitted_guide_df = _cached_read_submitted_guides()
                      # --- PENDING / NOT POSTED TRACKER (ALL 4 EVALUATIONS) ---
                      st.markdown(
                          '<div class="section-card-amber"><h3>⏳ Not Posted / Pending Details — All 4 Evaluations</h3></div>',
                          unsafe_allow_html=True,
                      )

                      guides_master = _cached_read_guides()
                      pending_sheets: dict[str, pd.DataFrame] = {}
                      panel_totals = (students_master["Panel_No"].map(norm_panel).value_counts().to_dict()
                                      if not students_master.empty else {})
                      panel_keys = panels_df["Panel_No"].map(norm_panel) if not panels_df.empty else pd.Series(dtype=str)

                      # 1–3. Pending Panels for Review 1, Review 2, Final Review
                      for rname in REVIEW_OPTIONS:
                          sub_r = _cached_read_submitted_panels(review_name=rname)
                          marks_r = _cached_read_marks(is_guide=False, review_name=rname)
                          sub_r_norms = (
                              set(sub_r["Panel_No"].apply(norm_panel).tolist())
                              if not sub_r.empty
                              else set()
                          )
                          pend_r = (
                              panels_df[~panel_keys.isin(sub_r_norms)].copy()
                              if not panels_df.empty
                              else pd.DataFrame()
                          )
                          if not pend_r.empty:
                              counts = (marks_r["Panel_No"].map(norm_panel).value_counts().to_dict()
                                        if not marks_r.empty else {})
                              pend_r["Evaluated / Total"] = pend_r["Panel_No"].map(norm_panel).map(
                                  lambda p: f"{counts.get(p, 0)} / {panel_totals.get(p, 0)}"
                              )
                              keep_cols = [
                                  c for c in ["Panel_No", "Incharge_Name", "Incharge_Username", "Venue", "Slot", "Evaluated / Total"]
                                  if c in pend_r.columns
                              ]
                              pend_r = pend_r[keep_cols]
                          pending_sheets[f"Pending_{REVIEW_LABELS[rname].replace(' ', '_')}"] = pend_r

                      # 4. Pending Guides: use CURRENT approved mapping, and
                      # count saved records by student (not the historical ERP).
                      guide_marks_all = _cached_read_marks(is_guide=True)
                      pend_g = _pending_guide_entries(students_master, guides_master, guide_marks_all, submitted_guide_df)
                      pending_sheets["Pending_Guide"] = pend_g

                      # Single Excel download containing all 4 pending lists
                      def _make_pending_excel(sheets_dict: dict[str, pd.DataFrame]) -> bytes:
                          """Write the supplied pending-entry dataframes into one multi-sheet Excel workbook."""
                          buf = io.BytesIO()
                          with pd.ExcelWriter(buf, engine="openpyxl") as writer:
                              for sname, sdf in sheets_dict.items():
                                  _strip_tz(sdf).to_excel(writer, index=False, sheet_name=sname[:31])
                          buf.seek(0)
                          return buf.getvalue()

                      if prepare_pending:
                          with st.spinner("Preparing pending report..."), measure("pending marks export"):
                              st.session_state["adm_pending_bytes"] = _make_pending_excel(pending_sheets)
                      if st.session_state.get("adm_pending_bytes"):
                          st.caption("Prepared snapshot — prepare again to include the latest status and approved guide changes.")
                          st.download_button(
                              "⬇️ Download All 4 Not-Posted Lists (.xlsx)",
                              data=st.session_state["adm_pending_bytes"],
                              file_name=f"VIT_SCORE_Not_Posted_All_4_{datetime.now().strftime('%Y%m%d_%H%M')}.xlsx",
                              mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                              use_container_width=True,
                              key="dl_all_4_pending",
                          )

                      pending_key = navigation_cards(
                          "Pending list",
                          list(pending_sheets),
                          format_func=lambda k: f"{k.replace('Pending_', '').replace('_', ' ')} ({len(pending_sheets[k])})",
                          key="adm_pending_view",
                          compact=True,
                      )
                      df_view = pending_sheets[pending_key]
                      if df_view.empty:
                          st.success("🎉 All entries have been submitted and locked!")
                      else:
                          st.dataframe(display_erp_frame(df_view), use_container_width=True, hide_index=True)

                  if mark_admin_section == "Consolidated Summary":
                      st.subheader("Consolidated 4-Mark Summary")
                      if st.button("Load Consolidated Summary", key="adm_load_consolidated"):
                          st.session_state.pop("adm_consolidated_df", None)
                          with st.spinner("Loading consolidated marks..."), measure("consolidated marks preview"):
                              st.session_state["adm_consolidated_df"] = db.read_consolidated_summary()
                      if "adm_consolidated_df" in st.session_state:
                          st.caption("Current approved guide is shown. Load again after changes. Guide_Marks_Recorded_ERP identifies the guide linked to the saved mark.")
                          st.dataframe(display_erp_frame(st.session_state["adm_consolidated_df"]), use_container_width=True, hide_index=True)
                  
                  if mark_admin_section == "Unlock Entries":
                      submitted_df = _cached_read_submitted_panels(review_name=active_review_global)
                      submitted_guide_df = _cached_read_submitted_guides()
                      submitted_norms = set(submitted_df["Panel_No"].apply(norm_panel)) if not submitted_df.empty else set()
                      if submitted_df.empty and submitted_guide_df.empty:
                          st.info("No finalized panels or guides to unlock.")
                      # --- UNLOCK CONTROLS ---
                      if not submitted_df.empty:
                          st.markdown(f"#### Unlock a Submitted Panel ({active_review_global})")
                          u_p1, u_p2, u_p3 = st.columns([2, 2, 1])
                          with u_p1:
                              panel_to_unlock = st.selectbox("Panel", sorted(submitted_norms), key="panel_unlock_select")
                          with u_p2:
                              panel_unlock_reason = st.text_input("Reason *", key="panel_unlock_reason").strip()
                          with u_p3:
                              st.write("")
                              st.write("")
                              if st.button("🔓 Unlock Panel", use_container_width=True):
                                  if not panel_unlock_reason:
                                      st.error("Enter a reason.")
                                  else:
                                      db.unlock_panel(norm_panel(panel_to_unlock), review_name=active_review_global)
                                      _clear_portal_read_cache()
                                      db.append_audit("PANEL_UNLOCKED", admin_actor, norm_panel(panel_to_unlock), "", f"{active_review_global}: {panel_unlock_reason}")
                                      st.success(f"Panel {panel_to_unlock} unlocked for {active_review_global}.")
                                      st.rerun()

                      if not submitted_guide_df.empty:
                          st.markdown("#### Unlock a Submitted Guide")
                          ug_1, ug_2, ug_3 = st.columns([2, 2, 1])
                          with ug_1:
                              guide_to_unlock = st.selectbox("Guide ERP", sorted(submitted_guide_df["Guide_ERP"].astype(str).unique()), format_func=display_erp, key="guide_unlock_select")
                          with ug_2:
                              guide_unlock_reason = st.text_input("Reason *", key="guide_unlock_reason").strip()
                          with ug_3:
                              st.write("")
                              st.write("")
                              if st.button("🔓 Unlock Guide", use_container_width=True):
                                  if not guide_unlock_reason:
                                      st.error("Enter a reason.")
                                  else:
                                      db.unlock_guide(guide_to_unlock)
                                      _clear_portal_read_cache()
                                      db.append_audit("GUIDE_UNLOCKED", admin_actor, "", guide_to_unlock, guide_unlock_reason)
                                      st.success(f"Guide {display_erp(guide_to_unlock)} unlocked.")
                                      st.rerun()

                  if mark_admin_section == "Audit Log":
                      st.subheader("Recent Audit Log")
                      if st.button("Load latest 200 audit records", key="adm_load_audit"):
                          with st.spinner("Reading audit records..."), measure("audit preview"):
                              st.session_state["adm_audit_df"] = db.read_audit_log(limit=200)
                      if "adm_audit_df" in st.session_state:
                          st.dataframe(st.session_state["adm_audit_df"], use_container_width=True, hide_index=True)

          except Exception as e:
              st.error(f"Database connection error: {e}")
