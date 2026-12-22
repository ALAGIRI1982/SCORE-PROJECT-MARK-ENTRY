"""Supabase operations for the VIT SCORE guide-selection workflow.

This module is additive: it reuses public.master_students and public.guides,
leaves the project-submission/evaluation tables untouched, and uses the
existing db.py engine and audit logger.
"""
from __future__ import annotations

from datetime import datetime, timezone
from io import BytesIO
from typing import Any

import pandas as pd
from sqlalchemy import text

import db


def ensure_guide_selection_schema() -> None:
    """Apply the additive guide-selection schema; safe to call repeatedly."""
    statements = [
        "ALTER TABLE public.master_students ADD COLUMN IF NOT EXISTS student_email TEXT NOT NULL DEFAULT ''",
        "ALTER TABLE public.master_students ADD COLUMN IF NOT EXISTS guide_selection_eligible BOOLEAN NOT NULL DEFAULT TRUE",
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


def _clean(value: Any) -> str:
    return str(value if value is not None else "").strip()


def _column_map(df: pd.DataFrame) -> dict[str, str]:
    return {str(c).strip().lower().replace(" ", "_"): c for c in df.columns}


def _find(columns: dict[str, str], *names: str) -> str | None:
    for name in names:
        if name in columns:
            return columns[name]
    return None


def validate_student_excel(data: bytes) -> pd.DataFrame:
    df = pd.read_excel(BytesIO(data), dtype=str).fillna("")
    cols = _column_map(df)
    reg = _find(cols, "reg_no", "register_number", "register_no", "regno", "roll_no")
    name = _find(cols, "student_name", "name")
    programme = _find(cols, "programme", "program", "department", "dept", "branch")
    email = _find(cols, "student_email", "email", "mail")
    if not reg or not name or not programme:
        raise ValueError("Student Excel must contain Register Number, Student Name and Programme columns.")
    out = pd.DataFrame({
        "reg_no": df[reg].map(db.norm_reg_no),
        "student_name": df[name].map(_clean),
        "programme": df[programme].map(_clean).str.upper(),
        "student_email": df[email].map(_clean).str.lower() if email else "",
    })
    invalid = out[(out.reg_no == "") | (out.student_name == "") | (out.programme == "")]
    if not invalid.empty:
        raise ValueError(f"Student Excel has {len(invalid)} row(s) missing Register Number, Name or Programme. No rows imported.")
    dupes = out[out.reg_no.duplicated(keep=False)]
    if not dupes.empty:
        values = ", ".join(dupes.reg_no.unique().tolist()[:10])
        raise ValueError(f"Duplicate Register Number(s) in student file: {values}. No rows imported.")
    return out


def validate_guide_excel(data: bytes) -> pd.DataFrame:
    df = pd.read_excel(BytesIO(data), dtype=str).fillna("")
    cols = _column_map(df)
    erp = _find(cols, "guide_erp", "erp", "erp_id", "guide_id", "faculty_id")
    name = _find(cols, "guide_name", "name", "faculty_name")
    email = _find(cols, "guide_email", "email", "vit_email")
    dept = _find(cols, "department", "dept", "programme", "school")
    if not erp or not name:
        raise ValueError("Guide Excel must contain Guide ERP/Guide ID and Guide Name columns.")
    out = pd.DataFrame({
        "guide_erp": df[erp].map(db.norm_erp),
        "guide_name": df[name].map(_clean),
        "guide_email": df[email].map(_clean).str.lower() if email else "",
        "department": df[dept].map(_clean) if dept else "",
    })
    invalid = out[(out.guide_erp == "") | (out.guide_name == "")]
    if not invalid.empty:
        raise ValueError(f"Guide Excel has {len(invalid)} row(s) missing Guide ERP/ID or Guide Name. No rows imported.")
    dupes = out[out.guide_erp.duplicated(keep=False)]
    if not dupes.empty:
        values = ", ".join(dupes.guide_erp.unique().tolist()[:10])
        raise ValueError(f"Duplicate Guide ERP/ID(s) in guide file: {values}. No rows imported.")
    return out


def import_students(data: bytes, actor: str) -> int:
    df = validate_student_excel(data)
    ensure_guide_selection_schema()
    with db.get_engine().begin() as conn:
        for row in df.to_dict("records"):
            conn.execute(text("""INSERT INTO public.master_students
                (reg_no,student_name,programme,student_email,enrollment_status,guide_selection_eligible,updated_at)
                VALUES (:reg,:name,:programme,:email,'ACTIVE',TRUE,NOW())
                ON CONFLICT (reg_no) DO UPDATE SET student_name=EXCLUDED.student_name,
                programme=EXCLUDED.programme, student_email=EXCLUDED.student_email,
                enrollment_status='ACTIVE', guide_selection_eligible=TRUE, updated_at=NOW()"""), {
                "reg": row["reg_no"], "name": row["student_name"], "programme": row["programme"], "email": row["student_email"]})
    db.log_audit(actor=actor, action="GUIDE_SELECTION_STUDENT_MASTER_IMPORT", target_id=str(len(df)))
    return len(df)


def import_guides(data: bytes, actor: str) -> int:
    df = validate_guide_excel(data)
    ensure_guide_selection_schema()
    with db.get_engine().begin() as conn:
        for row in df.to_dict("records"):
            conn.execute(text("""INSERT INTO public.guides (guide_erp,guide_name,guide_email,is_active,updated_at)
                VALUES (:erp,:name,:email,TRUE,NOW()) ON CONFLICT (guide_erp) DO UPDATE SET
                guide_name=EXCLUDED.guide_name, guide_email=EXCLUDED.guide_email,
                is_active=TRUE, updated_at=NOW()"""), {
                "erp": row["guide_erp"], "name": row["guide_name"], "email": row["guide_email"]})
    db.log_audit(actor=actor, action="GUIDE_SELECTION_GUIDE_MASTER_IMPORT", target_id=str(len(df)))
    return len(df)


def get_window() -> dict[str, Any]:
    ensure_guide_selection_schema()
    # Persist automatic closure when the database/server clock reaches the deadline.
    with db.get_engine().begin() as conn:
        conn.execute(text("""UPDATE public.selection_config SET is_open=FALSE,updated_at=NOW()
            WHERE id=1 AND is_open=TRUE AND deadline_ts IS NOT NULL AND NOW() >= deadline_ts"""))
        row = conn.execute(text("SELECT is_open,deadline_ts,allow_post_deadline_guide_approval,updated_by,updated_at FROM public.selection_config WHERE id=1")).mappings().first()
    return dict(row or {})


def selection_window_open_now() -> bool:
    ensure_guide_selection_schema()
    with db.get_engine().connect() as conn:
        return _window_allows_student_action(conn)


def set_window(is_open: bool, deadline: datetime | None, actor: str, allow_post_deadline_approval: bool = False) -> None:
    ensure_guide_selection_schema()
    with db.get_engine().begin() as conn:
        if is_open:
            counts = conn.execute(text("SELECT (SELECT COUNT(*) FROM public.master_students WHERE enrollment_status='ACTIVE' AND guide_selection_eligible=TRUE) AS students, (SELECT COUNT(*) FROM public.guides WHERE is_active=TRUE) AS guides")).mappings().one()
            if not counts["students"] or not counts["guides"]:
                raise ValueError("Upload at least one eligible student and one active guide before opening selection.")
            if deadline is None:
                raise ValueError("A selection deadline is required.")
            if deadline.tzinfo is None:
                deadline = deadline.replace(tzinfo=timezone.utc)
            if deadline <= datetime.now(timezone.utc):
                raise ValueError("Deadline must be in the future.")
        conn.execute(text("""UPDATE public.selection_config SET is_open=:opened,
            deadline_ts=COALESCE(:deadline,deadline_ts),
            allow_post_deadline_guide_approval=:post,updated_by=:actor,updated_at=NOW() WHERE id=1"""),
            {"opened": bool(is_open), "deadline": deadline, "post": bool(allow_post_deadline_approval), "actor": actor})
    db.log_audit(actor=actor, action="GUIDE_SELECTION_WINDOW_OPENED" if is_open else "GUIDE_SELECTION_WINDOW_STOPPED")


def _window_allows_student_action(conn) -> bool:
    row = conn.execute(text("SELECT is_open,deadline_ts,NOW() AS server_now FROM public.selection_config WHERE id=1")).mappings().first()
    return bool(row and row["is_open"] and row["deadline_ts"] and row["server_now"] < row["deadline_ts"])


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
        return pd.read_sql(text("SELECT guide_erp,guide_name,guide_email FROM public.guides WHERE is_active=TRUE ORDER BY guide_name"), conn)


def student_assignment(reg_no: str) -> dict[str, Any] | None:
    ensure_guide_selection_schema()
    with db.get_engine().connect() as conn:
        row = conn.execute(text("""SELECT s.student_reg_no,s.guide_erp,g.guide_name,s.selected_at,s.updated_at
            FROM public.guide_selections s JOIN public.guides g ON g.guide_erp=s.guide_erp
            WHERE s.student_reg_no=:reg"""), {"reg": db.norm_reg_no(reg_no)}).mappings().first()
    return dict(row) if row else None


def make_initial_selection(reg_no: str, guide_erp: str) -> None:
    ensure_guide_selection_schema()
    reg, erp = db.norm_reg_no(reg_no), db.norm_erp(guide_erp)
    with db.get_engine().begin() as conn:
        if not _window_allows_student_action(conn):
            raise ValueError("Selection is closed or has not started.")
        student = conn.execute(text("SELECT reg_no FROM public.master_students WHERE reg_no=:reg AND enrollment_status='ACTIVE' AND guide_selection_eligible=TRUE FOR UPDATE"), {"reg": reg}).first()
        guide = conn.execute(text("SELECT guide_erp FROM public.guides WHERE guide_erp=:erp AND is_active=TRUE"), {"erp": erp}).first()
        if not student:
            raise ValueError("Student is not eligible for guide selection.")
        if not guide:
            raise ValueError("Selected guide is not active.")
        exists = conn.execute(text("SELECT 1 FROM public.guide_selections WHERE student_reg_no=:reg"), {"reg": reg}).first()
        if exists:
            raise ValueError("A guide is already assigned. Use Request Guide Change.")
        conn.execute(text("INSERT INTO public.guide_selections(student_reg_no,guide_erp) VALUES (:reg,:erp)"), {"reg": reg, "erp": erp})
    db.log_audit(actor=f"student:{reg}", action="GUIDE_SELECTED", reg_no=reg, details={"guide_erp": erp})


def remove_initial_selection_if_matches(reg_no: str, guide_erp: str) -> None:
    """Compensate if the legacy Google Sheets submission write fails."""
    ensure_guide_selection_schema()
    with db.get_engine().begin() as conn:
        conn.execute(text("DELETE FROM public.guide_selections WHERE student_reg_no=:reg AND guide_erp=:erp"),
                     {"reg": db.norm_reg_no(reg_no), "erp": db.norm_erp(guide_erp)})


def request_guide_change(reg_no: str, new_guide_erp: str) -> int:
    ensure_guide_selection_schema()
    reg, new_erp = db.norm_reg_no(reg_no), db.norm_erp(new_guide_erp)
    with db.get_engine().begin() as conn:
        if not _window_allows_student_action(conn):
            raise ValueError("Selection is closed. New guide-change requests are not accepted.")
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
    db.log_audit(actor=f"student:{reg}", action="GUIDE_CHANGE_REQUESTED", reg_no=reg, details={"request_id": int(req), "old_guide_erp": old_erp, "new_guide_erp": new_erp})
    return int(req)


def guide_pending_requests(guide_erp: str) -> pd.DataFrame:
    ensure_guide_selection_schema()
    with db.get_engine().connect() as conn:
        return pd.read_sql(text("""SELECT r.req_id,r.student_reg_no,m.student_name,m.programme,
            r.old_guide_erp,og.guide_name AS old_guide_name,r.new_guide_erp,ng.guide_name AS new_guide_name,r.requested_at
            FROM public.guide_change_requests r JOIN public.master_students m ON m.reg_no=r.student_reg_no
            JOIN public.guides og ON og.guide_erp=r.old_guide_erp JOIN public.guides ng ON ng.guide_erp=r.new_guide_erp
            WHERE r.new_guide_erp=:erp AND r.status='PENDING' ORDER BY r.requested_at"""), conn, params={"erp": db.norm_erp(guide_erp)})


def respond_to_change(req_id: int, guide_erp: str, approve: bool, note: str = "") -> None:
    ensure_guide_selection_schema()
    erp = db.norm_erp(guide_erp)
    with db.get_engine().begin() as conn:
        cfg = conn.execute(text("SELECT is_open,deadline_ts,allow_post_deadline_guide_approval,NOW() AS server_now FROM public.selection_config WHERE id=1")).mappings().first()
        allowed = bool(cfg and cfg["is_open"] and cfg["deadline_ts"] and cfg["server_now"] < cfg["deadline_ts"])
        post_allowed = bool(cfg and cfg["allow_post_deadline_guide_approval"])
        if approve and not (allowed or post_allowed):
            raise ValueError("Guide approval is disabled after the selection deadline unless Admin explicitly permits post-deadline approval.")
        req = conn.execute(text("SELECT * FROM public.guide_change_requests WHERE req_id=:id FOR UPDATE"), {"id": int(req_id)}).mappings().first()
        if not req or req["status"] != "PENDING":
            raise ValueError("This request is no longer pending.")
        if req["new_guide_erp"] != erp:
            raise PermissionError("Only the target guide can respond to this request.")
        status = "APPROVED" if approve else "REJECTED"
        conn.execute(text("UPDATE public.guide_change_requests SET status=:status,responded_at=NOW(),responded_by=:erp,response_note=:note WHERE req_id=:id AND status='PENDING'"), {"status": status, "erp": erp, "note": _clean(note), "id": int(req_id)})
        if approve:
            conn.execute(text("UPDATE public.guide_selections SET guide_erp=:new,updated_at=NOW() WHERE student_reg_no=:reg AND guide_erp=:old"), {"new": erp, "reg": req["student_reg_no"], "old": req["old_guide_erp"]})
    db.log_audit(actor=f"guide:{erp}", action="GUIDE_CHANGE_APPROVED" if approve else "GUIDE_CHANGE_REJECTED", reg_no=req["student_reg_no"], details={"request_id": int(req_id), "note": _clean(note)})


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
        config_df = pd.read_sql(text("SELECT * FROM public.selection_config WHERE id=1"), conn)
    out = BytesIO()
    with pd.ExcelWriter(out, engine="openpyxl") as writer:
        final_df.to_excel(writer, sheet_name="Final Assignments", index=False)
        history_df.to_excel(writer, sheet_name="Change Request History", index=False)
        config_df.to_excel(writer, sheet_name="Selection Config", index=False)
        for ws in writer.book.worksheets:
            ws.freeze_panes = "A2"
            ws.auto_filter.ref = ws.dimensions
            for cells in ws.columns:
                width = min(max(len(str(c.value or "")) for c in cells) + 3, 48)
                ws.column_dimensions[cells[0].column_letter].width = max(width, 12)
    return out.getvalue()
