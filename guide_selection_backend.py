"""Supabase operations for the VIT SCORE guide-selection workflow.

This module is additive: it reuses public.master_students and public.guides,
leaves the project-submission/evaluation tables untouched, and uses the
existing db.py engine and audit logger.
"""
from __future__ import annotations

from io import BytesIO
from typing import Any, Callable
from threading import Lock

import pandas as pd
from sqlalchemy import text
from erp_ids import display_erp_frame, require_numeric_erp, resolve_erp_key

import db
from file_contracts import (FACULTY_COLUMNS, STUDENT_COLUMNS, clean as _clean, read_master_file, select_columns, validate_rows, programme_from_register)


_SCHEMA_READY = False
_SCHEMA_LOCK = Lock()

def ensure_guide_selection_schema() -> None:
    global _SCHEMA_READY
    with _SCHEMA_LOCK:
        if not _SCHEMA_READY:
            from portal_performance import measure
            with measure("guide schema initialization"):
                _apply_guide_selection_schema()
            _SCHEMA_READY = True

def _apply_guide_selection_schema() -> None:
    """Apply the additive guide-selection schema; safe to call repeatedly."""
    db.ensure_schema()
    statements = [
        "ALTER TABLE public.guides ADD COLUMN IF NOT EXISTS designation TEXT NOT NULL DEFAULT ''",
        "ALTER TABLE public.guides ADD COLUMN IF NOT EXISTS mobile_no TEXT NOT NULL DEFAULT ''",
        "ALTER TABLE public.guides ADD COLUMN IF NOT EXISTS rank TEXT NOT NULL DEFAULT ''",
        "ALTER TABLE public.master_students ADD COLUMN IF NOT EXISTS dob TEXT NOT NULL DEFAULT ''",
        "ALTER TABLE public.master_students ADD COLUMN IF NOT EXISTS student_email TEXT NOT NULL DEFAULT ''",
        "ALTER TABLE public.master_students ADD COLUMN IF NOT EXISTS guide_selection_eligible BOOLEAN NOT NULL DEFAULT TRUE",
        # Legacy configuration retained only for compatibility; no active workflow reads it.
        """CREATE TABLE IF NOT EXISTS public.selection_config (
            id SMALLINT PRIMARY KEY DEFAULT 1 CHECK (id = 1),
            is_open BOOLEAN NOT NULL DEFAULT FALSE,
            deadline_ts TIMESTAMPTZ,
            allow_post_deadline_guide_approval BOOLEAN NOT NULL DEFAULT FALSE,
            updated_by TEXT NOT NULL DEFAULT '', updated_at TIMESTAMPTZ NOT NULL DEFAULT NOW())""",
        "INSERT INTO public.selection_config (id,is_open) VALUES (1,FALSE) ON CONFLICT (id) DO NOTHING",
        """CREATE TABLE IF NOT EXISTS public.guide_selections (
            student_reg_no TEXT PRIMARY KEY REFERENCES public.master_students(reg_no) ON UPDATE CASCADE,
            guide_erp TEXT NOT NULL REFERENCES public.guides(guide_erp),
            selected_at TIMESTAMPTZ NOT NULL DEFAULT NOW(), updated_at TIMESTAMPTZ NOT NULL DEFAULT NOW())""",
        "CREATE INDEX IF NOT EXISTS ix_guide_selections_guide ON public.guide_selections(guide_erp)",
        """CREATE TABLE IF NOT EXISTS public.guide_change_requests (
            req_id BIGSERIAL PRIMARY KEY,
            student_reg_no TEXT NOT NULL REFERENCES public.master_students(reg_no) ON UPDATE CASCADE,
            old_guide_erp TEXT NOT NULL REFERENCES public.guides(guide_erp),
            new_guide_erp TEXT NOT NULL REFERENCES public.guides(guide_erp),
            status TEXT NOT NULL DEFAULT 'PENDING' CHECK (status IN ('PENDING','APPROVED','REJECTED')),
            requested_at TIMESTAMPTZ NOT NULL DEFAULT NOW(), responded_at TIMESTAMPTZ,
            responded_by TEXT, response_note TEXT NOT NULL DEFAULT '')""",
        "CREATE INDEX IF NOT EXISTS ix_guide_change_target_status ON public.guide_change_requests(new_guide_erp,status,requested_at DESC)",
        "CREATE INDEX IF NOT EXISTS ix_guide_change_student ON public.guide_change_requests(student_reg_no,requested_at DESC)",
        "CREATE UNIQUE INDEX IF NOT EXISTS uq_pending_student_target_guide ON public.guide_change_requests(student_reg_no,new_guide_erp) WHERE status='PENDING'",
    ]
    with db.get_engine().begin() as conn:
        for statement in statements:
            conn.execute(text(statement))


def validate_student_excel(data: bytes, filename="file.xlsx") -> pd.DataFrame:
    raw = read_master_file(data, filename)
    df = select_columns(raw, (*STUDENT_COLUMNS, "Programme", "Student_Email"),
                        optional=("DOB", "Programme", "Student_Email"),
                        aliases={"Register_Number": ("reg_no", "register_no", "roll_no"),
                                 "Student_Name": ("name",), "Programme": ("program", "branch"),
                                 "Student_Email": ("email",)})
    df = validate_rows(df, "Register_Number", "Student_Name", db.norm_reg_no)
    df["Programme"] = df["Programme"].str.upper()
    return df.rename(columns={"Register_Number": "reg_no", "Student_Name": "student_name",
                              "DOB": "dob", "Programme": "programme", "Student_Email": "student_email"})


def validate_guide_excel(data: bytes, filename="file.xlsx") -> pd.DataFrame:
    raw = read_master_file(data, filename)
    df = select_columns(raw, FACULTY_COLUMNS, aliases={
        "ERP ID": ("guide_erp", "erp", "faculty_id"),
        "Name": ("guide_name", "faculty_name"),
        "Email-ID": ("guide_email", "email", "vit_email"),
        "Mobile No": ("mobile", "phone"),
    })
    df = validate_rows(df, "ERP ID", "Name", lambda value: db.norm_erp(require_numeric_erp(value)))
    return df.rename(columns={"ERP ID": "guide_erp", "Name": "guide_name", "Email-ID": "guide_email",
                              "Designation": "designation", "Mobile No": "mobile_no", "Rank": "rank"})


def import_students(data: bytes, actor: str, filename="file.xlsx") -> int:
    df = validate_student_excel(data, filename)
    ensure_guide_selection_schema()
    with db.get_engine().begin() as conn:
        conn.execute(text("""INSERT INTO public.master_students
                (reg_no,student_name,programme,student_email,dob,enrollment_status,guide_selection_eligible,updated_at)
                VALUES (:reg_no,:student_name,:programme,:student_email,:dob,'ACTIVE',TRUE,NOW())
                ON CONFLICT (reg_no) DO UPDATE SET student_name=EXCLUDED.student_name,
                programme=COALESCE(NULLIF(EXCLUDED.programme,''),public.master_students.programme),
                student_email=COALESCE(NULLIF(EXCLUDED.student_email,''),public.master_students.student_email),
                dob=EXCLUDED.dob,
                enrollment_status='ACTIVE', guide_selection_eligible=TRUE, updated_at=NOW()"""),
                df.to_dict("records"))
    db.log_audit(actor=actor, action="GUIDE_SELECTION_STUDENT_MASTER_IMPORT", target_id=str(len(df)))
    return len(df)


def import_guides(data: bytes, actor: str, filename="file.xlsx") -> int:
    df = validate_guide_excel(data, filename)
    ensure_guide_selection_schema()
    with db.get_engine().begin() as conn:
        existing = db.existing_guide_erp_keys(conn)
        df["guide_erp"] = df["guide_erp"].map(lambda value: resolve_erp_key(value, existing))
        conn.execute(text("""INSERT INTO public.guides
            (guide_erp,guide_name,guide_email,designation,mobile_no,rank,is_active,updated_at)
            VALUES (:guide_erp,:guide_name,:guide_email,:designation,:mobile_no,:rank,TRUE,NOW())
            ON CONFLICT (guide_erp) DO UPDATE SET guide_name=EXCLUDED.guide_name,
            guide_email=EXCLUDED.guide_email,designation=EXCLUDED.designation,
            mobile_no=EXCLUDED.mobile_no,rank=EXCLUDED.rank,is_active=TRUE,updated_at=NOW()"""),
            df.to_dict("records"))
    db.log_audit(actor=actor, action="GUIDE_SELECTION_GUIDE_MASTER_IMPORT", target_id=str(len(df)))
    return len(df)


def active_students() -> pd.DataFrame:
    ensure_guide_selection_schema()
    with db.get_engine().connect() as conn:
        return pd.read_sql(text("""SELECT reg_no, student_name, programme FROM public.master_students
            WHERE enrollment_status='ACTIVE' AND guide_selection_eligible=TRUE ORDER BY programme,reg_no"""), conn)


def submission_assignments() -> pd.DataFrame:
    ensure_guide_selection_schema()
    with db.get_engine().connect() as conn:
        return pd.read_sql(text("""SELECT s.student_reg_no AS reg_no,s.guide_erp,g.guide_name
            FROM public.guide_selections s JOIN public.guides g ON s.guide_erp=g.guide_erp"""), conn)


def _require_open_submission_portal(submission_is_open: Callable[[], bool]) -> None:
    """The submission control governs new projects and their initial assignments."""
    if not submission_is_open():
        raise ValueError("Student submissions are closed. New project submissions and initial guide assignments are not accepted.")


def apply_current_guide_mapping(roster: pd.DataFrame, assignments: pd.DataFrame) -> pd.DataFrame:
    """Use current approved guide mappings without changing the evaluation roster.

    Existing scheduled students remain the only mark-entry-eligible rows; an
    unscheduled submission remains available in the master/assignment records
    until the existing evaluation roster is loaded.
    """
    result = roster.copy()
    if result.empty or assignments.empty:
        return result
    lookup = assignments.copy()
    lookup["reg_no"] = lookup["reg_no"].map(db.norm_reg_no)
    lookup = lookup.drop_duplicates("reg_no", keep="last").set_index("reg_no")
    reg_keys = result["Reg_No"].map(db.norm_reg_no)
    matched = reg_keys.isin(lookup.index)
    result.loc[matched, "Guide_ERP"] = reg_keys[matched].map(lookup["guide_erp"])
    result.loc[matched, "Guide_Name"] = reg_keys[matched].map(lookup["guide_name"])
    return result


def guide_evaluation_roster() -> pd.DataFrame:
    """Read the scheduled roster with the approved guide overlay in one query.

    Also used by current admin reports; the original parsed rows stay intact.
    """
    ensure_guide_selection_schema()
    return db._read_run_df(db.CURRENT_STUDENT_ROSTER_SQL)


def assigned_students_for_guide(guide_erp: str) -> pd.DataFrame:
    """Show the guide's current assignments even before panel roster import."""
    ensure_guide_selection_schema()
    with db.get_engine().connect() as conn:
        return pd.read_sql(text("""SELECT m.reg_no AS "Reg_No", m.student_name AS "Student_Name",
            m.programme AS "Programme" FROM public.guide_selections s
            JOIN public.master_students m ON m.reg_no=s.student_reg_no
            WHERE s.guide_erp=:erp AND m.enrollment_status='ACTIVE'
            ORDER BY m.reg_no"""), conn, params={"erp": db.resolve_guide_erp(conn, guide_erp)})


def unscheduled_guide_students(assigned: pd.DataFrame, scheduled: pd.DataFrame) -> pd.DataFrame:
    if assigned.empty:
        return assigned.copy()
    scheduled_regs = set(scheduled["Reg_No"].map(db.norm_reg_no)) if not scheduled.empty else set()
    return assigned[~assigned["Reg_No"].map(db.norm_reg_no).isin(scheduled_regs)].copy()


def find_student(reg_no: str) -> dict[str, Any] | None:
    ensure_guide_selection_schema()
    reg = db.norm_reg_no(reg_no)
    with db.get_engine().connect() as conn:
        row = conn.execute(text("""SELECT reg_no,student_name,programme,student_email,enrollment_status,guide_selection_eligible
            FROM public.master_students WHERE reg_no=:reg"""), {"reg": reg}).mappings().first()
    return dict(row) if row else None


def active_guides() -> pd.DataFrame:
    ensure_guide_selection_schema()
    with db.get_engine().connect() as conn:
        return pd.read_sql(text("SELECT guide_erp,guide_name,guide_email,designation,mobile_no,rank FROM public.guides WHERE is_active=TRUE ORDER BY guide_name"), conn)


def student_assignment(reg_no: str) -> dict[str, Any] | None:
    ensure_guide_selection_schema()
    with db.get_engine().connect() as conn:
        row = conn.execute(text("""SELECT s.student_reg_no,s.guide_erp,g.guide_name,s.selected_at,s.updated_at
            FROM public.guide_selections s JOIN public.guides g ON g.guide_erp=s.guide_erp
            WHERE s.student_reg_no=:reg"""), {"reg": db.norm_reg_no(reg_no)}).mappings().first()
    return dict(row) if row else None


def make_initial_selection(reg_no: str, guide_erp: str, programme: str = "", *,
                           submission_is_open: Callable[[], bool]) -> None:
    _require_open_submission_portal(submission_is_open)
    reg = db.norm_reg_no(reg_no)
    derived_programme = programme_from_register(reg)
    if programme and str(programme).strip().upper() != derived_programme:
        raise ValueError("Programme does not match the Register Number. Verify your identity again.")
    programme = derived_programme
    ensure_guide_selection_schema()
    with db.get_engine().begin() as conn:
        db._lock_roster(conn,exclusive=True)
        erp = db.resolve_guide_erp(conn, guide_erp)
        student = conn.execute(text("SELECT reg_no,programme FROM public.master_students WHERE reg_no=:reg AND enrollment_status='ACTIVE' AND guide_selection_eligible=TRUE FOR UPDATE"), {"reg": reg}).first()
        guide = conn.execute(text("SELECT guide_erp FROM public.guides WHERE guide_erp=:erp AND is_active=TRUE"), {"erp": erp}).first()
        if not student:
            raise ValueError("Student is not eligible for guide selection.")
        if not guide:
            raise ValueError("Selected guide is not active.")
        exists = conn.execute(text("SELECT 1 FROM public.guide_selections WHERE student_reg_no=:reg"), {"reg": reg}).first()
        if exists:
            raise ValueError("A guide is already assigned. Use Request Guide Change.")
        # The verified register-number code is authoritative for new submissions.
        # Correct a blank or stale manually selected programme; never change the
        # programme of a student who already has an initial assignment here.
        conn.execute(text("UPDATE public.master_students SET programme=:programme,updated_at=NOW() WHERE reg_no=:reg AND programme IS DISTINCT FROM :programme"),
                     {"reg": reg, "programme": programme})
        conn.execute(text("INSERT INTO public.guide_selections(student_reg_no,guide_erp) VALUES (:reg,:erp)"), {"reg": reg, "erp": erp})
    db.log_audit(actor=f"student:{reg}", action="GUIDE_SELECTED", reg_no=reg, details={"guide_erp": erp})


def remove_initial_selection_if_matches(reg_no: str, guide_erp: str) -> None:
    """Compensate if the legacy Google Sheets submission write fails."""
    ensure_guide_selection_schema()
    with db.get_engine().begin() as conn:
        db._lock_roster(conn,exclusive=True)
        conn.execute(text("DELETE FROM public.guide_selections WHERE student_reg_no=:reg AND guide_erp=:erp"),
                     {"reg": db.norm_reg_no(reg_no), "erp": db.resolve_guide_erp(conn, guide_erp)})


GUIDE_CHANGE_SETTING = "GUIDE_CHANGE_REQUESTS_ENABLED"

def is_guide_change_requests_enabled() -> bool:
    """Persistent, independent admin control (closed until explicitly enabled)."""
    db.ensure_schema()
    return db.get_setting(GUIDE_CHANGE_SETTING, "false").strip().lower() == "true"


def set_guide_change_requests_enabled(enabled: bool, actor: str) -> None:
    """Change the setting and write an audit event in the same transaction."""
    db.ensure_schema()
    value = "true" if enabled else "false"
    action = "GUIDE_CHANGE_REQUESTS_ENABLED" if enabled else "GUIDE_CHANGE_REQUESTS_DISABLED"
    with db.get_engine().begin() as conn:
        conn.execute(text("""WITH changed AS (
            INSERT INTO public.app_settings(key,value,updated_at)
            VALUES(:key,:value,NOW())
            ON CONFLICT(key) DO UPDATE SET value=EXCLUDED.value, updated_at=NOW()
            RETURNING key
        )
        INSERT INTO public.audit_log(event_type,actor,panel_no,reg_no,details,run_id,target_id,action)
        SELECT :action,:actor,'','',CAST(:details AS jsonb),'',key,:action FROM changed"""),
            {"key": GUIDE_CHANGE_SETTING, "value": value, "actor": str(actor), "action": action,
             "details": '{"enabled": ' + value + '}' })


def request_guide_change(reg_no: str, new_guide_erp: str, *, authorize=None, require_submission=False) -> int:
    """Create a request only while the admin's independent switch is enabled."""
    ensure_guide_selection_schema()
    reg = db.norm_reg_no(reg_no)
    with db.get_engine().begin() as conn:
        # Read and lock the live setting in the same transaction as the INSERT.
        # An admin disable waits for in-progress requests; cached UI state
        # cannot authorize a later request.
        setting = conn.execute(text("SELECT value FROM public.app_settings WHERE key=:key FOR SHARE"),
                               {"key": GUIDE_CHANGE_SETTING}).first()
        if not setting or str(setting[0]).strip().lower() != "true":
            raise ValueError("Guide change requests are currently disabled by the administrator.")
        if authorize is not None:
            authorize(conn)
        new_erp = db.resolve_guide_erp(conn, new_guide_erp)
        if require_submission and not conn.execute(text("SELECT 1 FROM public.project_submissions WHERE reg_no=:reg"), {"reg":reg}).first():
            raise ValueError("Submit or import the student's project before requesting a guide change.")
        current = conn.execute(text("SELECT guide_erp FROM public.guide_selections WHERE student_reg_no=:reg FOR UPDATE"), {"reg": reg}).first()
        if not current:
            raise ValueError("Select an initial guide before requesting a change.")
        old_erp = str(current[0])
        if old_erp == new_erp:
            raise ValueError("Choose a guide different from your current guide.")
        active = conn.execute(text("SELECT 1 FROM public.guides WHERE guide_erp=:erp AND is_active=TRUE"), {"erp": new_erp}).first()
        if not active:
            raise ValueError("Target guide is not active.")
        pending = conn.execute(text("SELECT 1 FROM public.guide_change_requests WHERE student_reg_no=:reg AND status='PENDING'"), {"reg": reg}).first()
        if pending:
            raise ValueError("You already have a pending guide-change request.")
        req = conn.execute(text("""INSERT INTO public.guide_change_requests(student_reg_no,old_guide_erp,new_guide_erp,status)
            VALUES (:reg,:old,:new,'PENDING') RETURNING req_id"""), {"reg": reg, "old": old_erp, "new": new_erp}).scalar_one()
        db._audit_in_transaction(conn,f"student:{reg}","GUIDE_CHANGE_REQUESTED",reg=reg,
                                 details={"request_id":int(req),"old_guide_erp":old_erp,"new_guide_erp":new_erp})
    return int(req)


def guide_pending_requests(guide_erp: str) -> pd.DataFrame:
    ensure_guide_selection_schema()
    with db.get_engine().connect() as conn:
        return pd.read_sql(text("""SELECT r.req_id,r.student_reg_no,m.student_name,m.programme,
            r.old_guide_erp,og.guide_name AS old_guide_name,r.new_guide_erp,ng.guide_name AS new_guide_name,r.requested_at
            FROM public.guide_change_requests r JOIN public.master_students m ON m.reg_no=r.student_reg_no
            JOIN public.guides og ON og.guide_erp=r.old_guide_erp JOIN public.guides ng ON ng.guide_erp=r.new_guide_erp
            WHERE r.new_guide_erp=:erp AND r.status='PENDING' ORDER BY r.requested_at"""), conn, params={"erp": db.resolve_guide_erp(conn, guide_erp)})


def respond_to_change(req_id: int, guide_erp: str, approve: bool, note: str = "") -> None:
    ensure_guide_selection_schema()
    with db.get_engine().begin() as conn:
        erp = db.resolve_guide_erp(conn, guide_erp)
        db._lock_roster(conn,exclusive=True)
        # A disabled request switch stops new requests only. Existing pending
        # requests may still be resolved by the target guide.
        req = conn.execute(text("SELECT * FROM public.guide_change_requests WHERE req_id=:id FOR UPDATE"), {"id": int(req_id)}).mappings().first()
        if not req or req["status"] != "PENDING":
            raise ValueError("This request is no longer pending.")
        if req["new_guide_erp"] != erp:
            raise PermissionError("Only the target guide can respond to this request.")
        if approve:
            active = conn.execute(text("SELECT 1 FROM public.guides WHERE guide_erp=:erp AND is_active=TRUE"),
                                  {"erp": erp}).first()
            if not active:
                raise ValueError("The target guide is no longer active.")
            current = conn.execute(text("SELECT guide_erp FROM public.guide_selections WHERE student_reg_no=:reg FOR UPDATE"),
                                   {"reg": req["student_reg_no"]}).first()
            if not current or current[0] != req["old_guide_erp"]:
                raise ValueError("The student's guide assignment has changed. Reject this outdated request.")
        status = "APPROVED" if approve else "REJECTED"
        conn.execute(text("UPDATE public.guide_change_requests SET status=:status,responded_at=NOW(),responded_by=:erp,response_note=:note WHERE req_id=:id AND status='PENDING'"), {"status": status, "erp": erp, "note": _clean(note), "id": int(req_id)})
        if approve:
            conn.execute(text("UPDATE public.guide_selections SET guide_erp=:new,updated_at=NOW() WHERE student_reg_no=:reg AND guide_erp=:old"), {"new": erp, "reg": req["student_reg_no"], "old": req["old_guide_erp"]})
        db._audit_in_transaction(conn,f"guide:{erp}","GUIDE_CHANGE_APPROVED" if approve else "GUIDE_CHANGE_REJECTED",
                                 reg=req["student_reg_no"],details={"request_id":int(req_id),"note":_clean(note)})


def export_final_workbook() -> bytes:
    ensure_guide_selection_schema()
    with db.get_engine().connect() as conn:
        final_df = pd.read_sql(text("""SELECT m.reg_no AS register_number,m.student_name,m.programme,m.student_email,
            COALESCE(g.guide_erp,'') AS final_guide_erp,COALESCE(g.guide_name,'') AS final_guide_name,
            s.selected_at,s.updated_at AS assignment_updated_at,
            CASE WHEN s.student_reg_no IS NULL THEN 'UNASSIGNED' ELSE 'ASSIGNED' END AS assignment_status
            FROM public.master_students m LEFT JOIN public.guide_selections s ON s.student_reg_no=m.reg_no
            LEFT JOIN public.guides g ON g.guide_erp=s.guide_erp
            WHERE m.enrollment_status='ACTIVE' ORDER BY m.programme,m.reg_no"""), conn)
        history_df = pd.read_sql(text("""SELECT r.req_id,r.student_reg_no,m.student_name,m.programme,
            r.old_guide_erp,og.guide_name AS old_guide_name,r.new_guide_erp,ng.guide_name AS new_guide_name,
            r.status,r.requested_at,r.responded_at,r.responded_by,r.response_note
            FROM public.guide_change_requests r JOIN public.master_students m ON m.reg_no=r.student_reg_no
            LEFT JOIN public.guides og ON og.guide_erp=r.old_guide_erp
            LEFT JOIN public.guides ng ON ng.guide_erp=r.new_guide_erp ORDER BY r.student_reg_no,r.requested_at"""), conn)
    for frame in (final_df, history_df):
        for col in frame.select_dtypes(include=["datetimetz"]).columns:
            frame[col] = frame[col].dt.tz_convert("Asia/Kolkata").dt.tz_localize(None)
    out = BytesIO()
    with pd.ExcelWriter(out, engine="openpyxl") as writer:
        display_erp_frame(final_df).to_excel(writer, sheet_name="Final Assignments", index=False)
        display_erp_frame(history_df).to_excel(writer, sheet_name="Change Request History", index=False)
        for ws in writer.book.worksheets:
            ws.freeze_panes = "A2"
            ws.auto_filter.ref = ws.dimensions
            for cells in ws.columns:
                width = min(max(len(str(c.value or "")) for c in cells) + 3, 48)
                ws.column_dimensions[cells[0].column_letter].width = max(width, 12)
    return out.getvalue()
