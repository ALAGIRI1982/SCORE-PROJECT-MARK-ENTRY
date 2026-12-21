"""Supabase PostgreSQL database layer for VIT SCORE portal (db.py).

Handles:
- Engine creation via DATABASE_URL / Streamlit secrets
- Self-healing schema migrations (ensure_schema)
- Audit logging compatible with live audit_log columns (including event_type)
- Run/cycle management & settings
- Master Guides & Master Students upserts
- Student intake staging, approval, and commit to students
- Verified Excel export & SHA-256 hash binding (Excel & PDF)
- Panel & Guide mark upserts with AB (NULL marks) and lock enforcement
"""

from __future__ import annotations

import hashlib
import io
import json
import os
import re
from typing import Any

import pandas as pd
from sqlalchemy import create_engine, text
from sqlalchemy.engine import Engine


def _get_database_url() -> str:
    url = os.getenv("DATABASE_URL", "").strip()
    if url:
        return url
    try:
        import streamlit as st  # type: ignore

        if "DATABASE_URL" in st.secrets:
            return str(st.secrets["DATABASE_URL"]).strip()
        if "connections" in st.secrets and "supabase" in st.secrets["connections"]:
            return str(st.secrets["connections"]["supabase"].get("url", "")).strip()
    except Exception:
        pass
    raise RuntimeError("DATABASE_URL is not configured in environment or Streamlit secrets.")


_ENGINE: Engine | None = None


def get_engine() -> Engine:
    global _ENGINE
    if _ENGINE is None:
        url = _get_database_url()
        if url.startswith("postgres://"):
            url = "postgresql://" + url[len("postgres://") :]
        if url.startswith("postgresql://") and "+psycopg" not in url and "+psycopg2" not in url:
            url = "postgresql+psycopg://" + url[len("postgresql://") :]
        _ENGINE = create_engine(url, pool_pre_ping=True, future=True)
    return _ENGINE


def norm_reg_no(val: Any) -> str:
    return re.sub(r"\s+", "", str(val or "")).upper()


def norm_erp(val: Any) -> str:
    s = re.sub(r"\s+", "", str(val or "")).upper()
    s = re.sub(r"^ERP[-:]?", "", s)
    return f"ERP{s}" if s.isdigit() else s


def sha256_bytes(data: bytes) -> str:
    return hashlib.sha256(data).hexdigest()


def ensure_schema() -> None:
    eng = get_engine()
    stmts = [
        """
        CREATE TABLE IF NOT EXISTS public.app_settings (
            key TEXT PRIMARY KEY,
            value TEXT NOT NULL DEFAULT '',
            updated_at TIMESTAMPTZ NOT NULL DEFAULT NOW()
        )
        """,
        """
        CREATE TABLE IF NOT EXISTS public.review_runs (
            run_id TEXT PRIMARY KEY,
            review_cycle TEXT NOT NULL DEFAULT 'Review-1',
            is_locked BOOLEAN NOT NULL DEFAULT FALSE,
            excel_sha256 TEXT DEFAULT '',
            pdf_sha256 TEXT DEFAULT '',
            pdf_filename TEXT DEFAULT '',
            created_at TIMESTAMPTZ NOT NULL DEFAULT NOW(),
            updated_at TIMESTAMPTZ NOT NULL DEFAULT NOW()
        )
        """,
        """
        CREATE TABLE IF NOT EXISTS public.guides (
            guide_erp TEXT PRIMARY KEY,
            guide_name TEXT NOT NULL DEFAULT '',
            guide_email TEXT NOT NULL DEFAULT '',
            is_active BOOLEAN NOT NULL DEFAULT TRUE,
            updated_at TIMESTAMPTZ NOT NULL DEFAULT NOW()
        )
        """,
        """
        CREATE TABLE IF NOT EXISTS public.master_students (
            reg_no TEXT PRIMARY KEY,
            student_name TEXT NOT NULL DEFAULT '',
            programme TEXT NOT NULL DEFAULT '',
            enrollment_status TEXT NOT NULL DEFAULT 'ACTIVE',
            updated_at TIMESTAMPTZ NOT NULL DEFAULT NOW()
        )
        """,
        """
        CREATE TABLE IF NOT EXISTS public.student_intake_staging (
            id BIGSERIAL PRIMARY KEY,
            run_id TEXT NOT NULL,
            reg_no TEXT NOT NULL,
            project_type TEXT NOT NULL DEFAULT 'CAPSTONE',
            project_title TEXT NOT NULL DEFAULT '',
            guide_erp TEXT NOT NULL DEFAULT '',
            validation_status TEXT NOT NULL DEFAULT 'PENDING_APPROVAL',
            validation_notes TEXT NOT NULL DEFAULT '',
            submitted_by_reg_no TEXT NOT NULL DEFAULT '',
            created_at TIMESTAMPTZ NOT NULL DEFAULT NOW(),
            updated_at TIMESTAMPTZ NOT NULL DEFAULT NOW()
        )
        """,
        """
        CREATE TABLE IF NOT EXISTS public.students (
            id BIGSERIAL PRIMARY KEY,
            run_id TEXT NOT NULL,
            reg_no TEXT NOT NULL,
            student_name TEXT NOT NULL DEFAULT '',
            programme TEXT NOT NULL DEFAULT '',
            project_type TEXT NOT NULL DEFAULT 'CAPSTONE',
            project_title TEXT NOT NULL DEFAULT '',
            panel_no TEXT NOT NULL DEFAULT '',
            guide_erp TEXT NOT NULL DEFAULT '',
            eligibility_override BOOLEAN NOT NULL DEFAULT FALSE,
            override_reason TEXT NOT NULL DEFAULT '',
            created_at TIMESTAMPTZ NOT NULL DEFAULT NOW(),
            updated_at TIMESTAMPTZ NOT NULL DEFAULT NOW(),
            UNIQUE (run_id, reg_no)
        )
        """,
        """
        CREATE TABLE IF NOT EXISTS public.panels (
            run_id TEXT NOT NULL,
            panel_no TEXT NOT NULL,
            incharge_name TEXT NOT NULL DEFAULT '',
            incharge_username TEXT NOT NULL DEFAULT '',
            venue TEXT NOT NULL DEFAULT '',
            slot TEXT NOT NULL DEFAULT '',
            updated_at TIMESTAMPTZ NOT NULL DEFAULT NOW(),
            PRIMARY KEY (run_id, panel_no)
        )
        """,
        """
        CREATE TABLE IF NOT EXISTS public.panel_marks (
            run_id TEXT NOT NULL,
            panel_no TEXT NOT NULL,
            reg_no TEXT NOT NULL,
            status TEXT NOT NULL DEFAULT 'PRESENT',
            total_marks DOUBLE PRECISION NULL,
            remarks TEXT NOT NULL DEFAULT '',
            entered_by TEXT NOT NULL DEFAULT '',
            locked BOOLEAN NOT NULL DEFAULT FALSE,
            updated_at TIMESTAMPTZ NOT NULL DEFAULT NOW(),
            PRIMARY KEY (run_id, reg_no)
        )
        """,
        """
        CREATE TABLE IF NOT EXISTS public.guide_marks (
            run_id TEXT NOT NULL,
            guide_erp TEXT NOT NULL,
            reg_no TEXT NOT NULL,
            status TEXT NOT NULL DEFAULT 'PRESENT',
            total_marks DOUBLE PRECISION NULL,
            remarks TEXT NOT NULL DEFAULT '',
            entered_by TEXT NOT NULL DEFAULT '',
            locked BOOLEAN NOT NULL DEFAULT FALSE,
            updated_at TIMESTAMPTZ NOT NULL DEFAULT NOW(),
            PRIMARY KEY (run_id, reg_no)
        )
        """,
        """
        CREATE TABLE IF NOT EXISTS public.audit_log (
            id BIGSERIAL PRIMARY KEY,
            timestamp TEXT DEFAULT NOW()::text,
            event_type TEXT NOT NULL DEFAULT 'GENERAL',
            actor TEXT NOT NULL DEFAULT '',
            panel_no TEXT NOT NULL DEFAULT '',
            reg_no TEXT NOT NULL DEFAULT '',
            details JSONB NOT NULL DEFAULT '{}'::jsonb,
            created_at TIMESTAMPTZ NOT NULL DEFAULT NOW(),
            run_id TEXT NOT NULL DEFAULT '',
            target_id TEXT NOT NULL DEFAULT '',
            action TEXT NOT NULL DEFAULT ''
        )
        """,
        "ALTER TABLE public.audit_log ADD COLUMN IF NOT EXISTS timestamp TEXT DEFAULT NOW()::text",
        "ALTER TABLE public.audit_log ADD COLUMN IF NOT EXISTS event_type TEXT NOT NULL DEFAULT 'GENERAL'",
        "ALTER TABLE public.audit_log ADD COLUMN IF NOT EXISTS actor TEXT NOT NULL DEFAULT ''",
        "ALTER TABLE public.audit_log ADD COLUMN IF NOT EXISTS panel_no TEXT NOT NULL DEFAULT ''",
        "ALTER TABLE public.audit_log ADD COLUMN IF NOT EXISTS reg_no TEXT NOT NULL DEFAULT ''",
        "ALTER TABLE public.audit_log ADD COLUMN IF NOT EXISTS details JSONB NOT NULL DEFAULT '{}'::jsonb",
        "ALTER TABLE public.audit_log ADD COLUMN IF NOT EXISTS created_at TIMESTAMPTZ NOT NULL DEFAULT NOW()",
        "ALTER TABLE public.audit_log ADD COLUMN IF NOT EXISTS run_id TEXT NOT NULL DEFAULT ''",
        "ALTER TABLE public.audit_log ADD COLUMN IF NOT EXISTS target_id TEXT NOT NULL DEFAULT ''",
        "ALTER TABLE public.audit_log ADD COLUMN IF NOT EXISTS action TEXT NOT NULL DEFAULT ''",
        "ALTER TABLE public.audit_log ALTER COLUMN event_type SET DEFAULT 'GENERAL'",
        "CREATE INDEX IF NOT EXISTS idx_audit_log_run_id ON public.audit_log (run_id, created_at DESC)",
        "ALTER TABLE public.students ADD COLUMN IF NOT EXISTS eligibility_override BOOLEAN NOT NULL DEFAULT FALSE",
        "ALTER TABLE public.students ADD COLUMN IF NOT EXISTS override_reason TEXT NOT NULL DEFAULT ''",
        "ALTER TABLE public.panel_marks ALTER COLUMN total_marks DROP NOT NULL",
        "ALTER TABLE public.guide_marks ALTER COLUMN total_marks DROP NOT NULL",
    ]
    with eng.begin() as conn:
        for stmt in stmts:
            conn.execute(text(stmt))


def log_audit(
    actor: str,
    action: str,
    run_id: str = "",
    target_id: str = "",
    panel_no: str = "",
    reg_no: str = "",
    details: dict[str, Any] | str | None = None,
    event_type: str | None = None,
) -> None:
    if isinstance(details, dict):
        details_json = json.dumps(details)
    elif isinstance(details, str) and details.strip():
        details_json = json.dumps({"message": details.strip()})
    else:
        details_json = "{}"

    evt = (event_type or action or "GENERAL").strip() or "GENERAL"
    eng = get_engine()
    with eng.begin() as conn:
        conn.execute(
            text(
                """
                INSERT INTO public.audit_log (
                    event_type, actor, panel_no, reg_no, details, run_id, target_id, action
                )
                VALUES (
                    :event_type, :actor, :panel_no, :reg_no, CAST(:details AS jsonb), :run_id, :target_id, :action
                )
                """
            ),
            {
                "event_type": evt,
                "actor": str(actor or ""),
                "panel_no": str(panel_no or ""),
                "reg_no": norm_reg_no(reg_no),
                "details": details_json,
                "run_id": str(run_id or ""),
                "target_id": str(target_id or ""),
                "action": str(action or evt),
            },
        )


def get_setting(key: str, default: str = "") -> str:
    eng = get_engine()
    with eng.connect() as conn:
        row = conn.execute(
            text("SELECT value FROM public.app_settings WHERE key = :k"),
            {"k": key},
        ).fetchone()
    return str(row[0]) if row and row[0] is not None else default


def set_setting(key: str, value: str) -> None:
    eng = get_engine()
    with eng.begin() as conn:
        conn.execute(
            text(
                """
                INSERT INTO public.app_settings (key, value, updated_at)
                VALUES (:k, :v, NOW())
                ON CONFLICT (key) DO UPDATE
                SET value = EXCLUDED.value, updated_at = NOW()
                """
            ),
            {"k": key, "v": str(value)},
        )


def ensure_review_run(run_id: str, review_cycle: str = "Review-1") -> None:
    eng = get_engine()
    with eng.begin() as conn:
        conn.execute(
            text(
                """
                INSERT INTO public.review_runs (run_id, review_cycle)
                VALUES (:run_id, :review_cycle)
                ON CONFLICT (run_id) DO UPDATE
                SET review_cycle = EXCLUDED.review_cycle, updated_at = NOW()
                """
            ),
            {"run_id": run_id, "review_cycle": review_cycle},
        )


def lock_review_run(run_id: str, actor: str = "admin") -> None:
    eng = get_engine()
    with eng.begin() as conn:
        conn.execute(
            text("UPDATE public.review_runs SET is_locked = TRUE, updated_at = NOW() WHERE run_id = :run_id"),
            {"run_id": run_id},
        )
    log_audit(actor=actor, action="LOCK_RUN", run_id=run_id, target_id=run_id)


def bind_run_excel_hash(run_id: str, excel_bytes: bytes, actor: str = "admin") -> str:
    digest = sha256_bytes(excel_bytes)
    ensure_review_run(run_id, get_setting("ACTIVE_REVIEW", "Review-1"))
    eng = get_engine()
    with eng.begin() as conn:
        conn.execute(
            text("UPDATE public.review_runs SET excel_sha256 = :h, updated_at = NOW() WHERE run_id = :run_id"),
            {"h": digest, "run_id": run_id},
        )
    log_audit(actor=actor, action="BIND_EXCEL_HASH", run_id=run_id, target_id=digest[:16])
    return digest


def bind_run_pdf_hash(run_id: str, pdf_bytes: bytes, filename: str, actor: str = "admin") -> str:
    digest = sha256_bytes(pdf_bytes)
    ensure_review_run(run_id, get_setting("ACTIVE_REVIEW", "Review-1"))
    eng = get_engine()
    with eng.begin() as conn:
        conn.execute(
            text(
                """
                UPDATE public.review_runs
                SET pdf_sha256 = :h, pdf_filename = :fn, updated_at = NOW()
                WHERE run_id = :run_id
                """
            ),
            {"h": digest, "fn": filename, "run_id": run_id},
        )
    log_audit(actor=actor, action="BIND_PDF_HASH", run_id=run_id, target_id=filename, details={"sha256": digest})
    return digest


def _pick_col(df: pd.DataFrame, candidates: list[str]) -> str | None:
    lower_map = {str(c).strip().lower(): c for c in df.columns}
    for cand in candidates:
        if cand.lower() in lower_map:
            return lower_map[cand.lower()]
    return None


def upsert_guides_df(df: pd.DataFrame, actor: str = "admin") -> int:
    erp_col = _pick_col(df, ["guide_erp", "erp", "emp_id", "faculty_id"])
    name_col = _pick_col(df, ["guide_name", "name", "faculty_name"])
    email_col = _pick_col(df, ["guide_email", "email", "vit_email"])
    if not erp_col:
        raise ValueError("Guides file must contain a Guide_ERP column.")

    eng = get_engine()
    count = 0
    with eng.begin() as conn:
        for _, row in df.iterrows():
            erp = norm_erp(row.get(erp_col))
            if not erp:
                continue
            name = str(row.get(name_col, "") if name_col else "").strip()
            email = str(row.get(email_col, "") if email_col else "").strip().lower()
            conn.execute(
                text(
                    """
                    INSERT INTO public.guides (guide_erp, guide_name, guide_email, is_active, updated_at)
                    VALUES (:erp, :name, :email, TRUE, NOW())
                    ON CONFLICT (guide_erp) DO UPDATE
                    SET guide_name = COALESCE(NULLIF(EXCLUDED.guide_name, ''), public.guides.guide_name),
                        guide_email = COALESCE(NULLIF(EXCLUDED.guide_email, ''), public.guides.guide_email),
                        is_active = TRUE,
                        updated_at = NOW()
                    """
                ),
                {"erp": erp, "name": name, "email": email},
            )
            count += 1
    log_audit(actor=actor, action="UPSERT_GUIDES", target_id=str(count))
    return count


def upsert_master_students_df(df: pd.DataFrame, actor: str = "admin") -> int:
    reg_col = _pick_col(df, ["reg_no", "regno", "register_number", "roll_no"])
    name_col = _pick_col(df, ["student_name", "name"])
    prog_col = _pick_col(df, ["programme", "program", "branch", "dept"])
    status_col = _pick_col(df, ["enrollment_status", "status"])
    if not reg_col:
        raise ValueError("Students master file must contain a Reg_No column.")

    eng = get_engine()
    count = 0
    with eng.begin() as conn:
        for _, row in df.iterrows():
            reg = norm_reg_no(row.get(reg_col))
            if not reg:
                continue
            name = str(row.get(name_col, "") if name_col else "").strip()
            prog = str(row.get(prog_col, "") if prog_col else "").strip().upper()
            status = str(row.get(status_col, "ACTIVE") if status_col else "ACTIVE").strip().upper() or "ACTIVE"
            conn.execute(
                text(
                    """
                    INSERT INTO public.master_students (reg_no, student_name, programme, enrollment_status, updated_at)
                    VALUES (:reg, :name, :prog, :status, NOW())
                    ON CONFLICT (reg_no) DO UPDATE
                    SET student_name = COALESCE(NULLIF(EXCLUDED.student_name, ''), public.master_students.student_name),
                        programme = COALESCE(NULLIF(EXCLUDED.programme, ''), public.master_students.programme),
                        enrollment_status = EXCLUDED.enrollment_status,
                        updated_at = NOW()
                    """
                ),
                {"reg": reg, "name": name, "prog": prog, "status": status},
            )
            count += 1
    log_audit(actor=actor, action="UPSERT_MASTER_STUDENTS", target_id=str(count))
    return count


def lookup_master_student(reg_no: str) -> dict[str, Any] | None:
    reg = norm_reg_no(reg_no)
    if not reg:
        return None
    eng = get_engine()
    with eng.connect() as conn:
        row = conn.execute(
            text(
                """
                SELECT reg_no, student_name, programme, enrollment_status
                FROM public.master_students
                WHERE reg_no = :reg
                """
            ),
            {"reg": reg},
        ).mappings().first()
    return dict(row) if row else None


def submit_student_intake(
    run_id: str,
    reg_no: str,
    project_type: str,
    project_title: str,
    guide_erp: str,
    submitted_by_reg_no: str = "",
) -> dict[str, str]:
    reg = norm_reg_no(reg_no)
    erp = norm_erp(guide_erp)
    master = lookup_master_student(reg)

    status = "PENDING_APPROVAL"
    notes = "Matched master_students; awaiting Admin approval."
    if not reg:
        status = "HELD_INVALID_REG"
        notes = "Register number is required."
    elif not master:
        status = "HELD_NOT_IN_MASTER"
        notes = f"{reg} not found in master_students."
    elif str(master.get("enrollment_status", "")).upper() in {"LEFT", "WITHDRAWN", "INACTIVE", "DEBARRED"}:
        status = "HELD_ENROLLMENT"
        notes = f"Enrollment status is {master.get('enrollment_status')}."

    eng = get_engine()
    with eng.begin() as conn:
        conn.execute(
            text(
                """
                INSERT INTO public.student_intake_staging (
                    run_id, reg_no, project_type, project_title, guide_erp,
                    validation_status, validation_notes, submitted_by_reg_no
                )
                VALUES (
                    :run_id, :reg_no, :project_type, :project_title, :guide_erp,
                    :status, :notes, :submitted_by
                )
                """
            ),
            {
                "run_id": run_id,
                "reg_no": reg,
                "project_type": project_type,
                "project_title": project_title.strip(),
                "guide_erp": erp,
                "status": status,
                "notes": notes,
                "submitted_by": norm_reg_no(submitted_by_reg_no or reg),
            },
        )
    log_audit(actor=reg or "student", action="INTAKE_SUBMIT", run_id=run_id, reg_no=reg, details={"status": status})
    return {"validation_status": status, "validation_notes": notes}


def read_staging(run_id: str) -> pd.DataFrame:
    eng = get_engine()
    with eng.connect() as conn:
        return pd.read_sql(
            text(
                """
                SELECT id, run_id, reg_no, project_type, project_title, guide_erp,
                       validation_status, validation_notes, created_at
                FROM public.student_intake_staging
                WHERE run_id = :run_id
                ORDER BY id DESC
                """
            ),
            conn,
            params={"run_id": run_id},
        )


def set_staging_approval(ids: list[int], status: str, actor: str = "admin") -> int:
    if not ids:
        return 0
    eng = get_engine()
    with eng.begin() as conn:
        res = conn.execute(
            text(
                """
                UPDATE public.student_intake_staging
                SET validation_status = :status, updated_at = NOW()
                WHERE id = ANY(:ids)
                """
            ),
            {"status": status, "ids": [int(i) for i in ids]},
        )
    count = int(res.rowcount or 0)
    log_audit(actor=actor, action="STAGING_APPROVAL", target_id=status, details={"count": count})
    return count


def commit_approved_staging_to_students(
    run_id: str,
    actor: str = "admin",
    override_reg_nos: list[str] | None = None,
    override_reason: str = "",
) -> int:
    overrides = {norm_reg_no(r) for r in (override_reg_nos or []) if norm_reg_no(r)}
    staging_df = read_staging(run_id)
    if staging_df.empty:
        return 0

    eng = get_engine()
    committed = 0
    with eng.begin() as conn:
        for _, row in staging_df.iterrows():
            reg = norm_reg_no(row["reg_no"])
            st_val = str(row["validation_status"])
            is_override = reg in overrides
            if st_val != "APPROVED" and not is_override:
                continue

            m_row = conn.execute(
                text("SELECT student_name, programme FROM public.master_students WHERE reg_no = :reg"),
                {"reg": reg},
            ).mappings().first()
            name = str(m_row["student_name"]) if m_row else ""
            prog = str(m_row["programme"]) if m_row else (reg[2:5] if len(reg) >= 5 else "")

            conn.execute(
                text(
                    """
                    INSERT INTO public.students (
                        run_id, reg_no, student_name, programme, project_type,
                        project_title, guide_erp, eligibility_override, override_reason, updated_at
                    )
                    VALUES (
                        :run_id, :reg_no, :name, :prog, :ptype,
                        :ptitle, :gerp, :override, :reason, NOW()
                    )
                    ON CONFLICT (run_id, reg_no) DO UPDATE
                    SET student_name = COALESCE(NULLIF(EXCLUDED.student_name, ''), public.students.student_name),
                        programme = COALESCE(NULLIF(EXCLUDED.programme, ''), public.students.programme),
                        project_type = EXCLUDED.project_type,
                        project_title = EXCLUDED.project_title,
                        guide_erp = EXCLUDED.guide_erp,
                        eligibility_override = public.students.eligibility_override OR EXCLUDED.eligibility_override,
                        override_reason = COALESCE(NULLIF(EXCLUDED.override_reason, ''), public.students.override_reason),
                        updated_at = NOW()
                    """
                ),
                {
                    "run_id": run_id,
                    "reg_no": reg,
                    "name": name,
                    "prog": prog,
                    "ptype": str(row.get("project_type") or "CAPSTONE"),
                    "ptitle": str(row.get("project_title") or ""),
                    "gerp": norm_erp(row.get("guide_erp")),
                    "override": is_override,
                    "reason": override_reason if is_override else "",
                },
            )
            committed += 1

    log_audit(actor=actor, action="COMMIT_STUDENTS", run_id=run_id, target_id=str(committed))
    return committed


def upsert_panels_df(run_id: str, df: pd.DataFrame, actor: str = "admin") -> int:
    if df is None or df.empty:
        return 0
    eng = get_engine()
    cnt = 0
    with eng.begin() as conn:
        for _, row in df.iterrows():
            panel_no = str(row.get("Panel_No") or row.get("panel_no") or "").strip().upper()
            if not panel_no:
                continue
            conn.execute(
                text(
                    """
                    INSERT INTO public.panels (run_id, panel_no, incharge_name, incharge_username, venue, slot, updated_at)
                    VALUES (:run_id, :panel_no, :iname, :iuser, :venue, :slot, NOW())
                    ON CONFLICT (run_id, panel_no) DO UPDATE
                    SET incharge_name = COALESCE(NULLIF(EXCLUDED.incharge_name, ''), public.panels.incharge_name),
                        incharge_username = COALESCE(NULLIF(EXCLUDED.incharge_username, ''), public.panels.incharge_username),
                        venue = COALESCE(NULLIF(EXCLUDED.venue, ''), public.panels.venue),
                        slot = COALESCE(NULLIF(EXCLUDED.slot, ''), public.panels.slot),
                        updated_at = NOW()
                    """
                ),
                {
                    "run_id": run_id,
                    "panel_no": panel_no,
                    "iname": str(row.get("Incharge_Name") or "").strip(),
                    "iuser": str(row.get("Incharge_Username") or "").strip(),
                    "venue": str(row.get("Venue") or "").strip(),
                    "slot": str(row.get("Slot") or "").strip(),
                },
            )
            cnt += 1
    log_audit(actor=actor, action="UPSERT_PANELS", run_id=run_id, target_id=str(cnt))
    return cnt


def read_scheduler_eligible_students(run_id: str) -> pd.DataFrame:
    eng = get_engine()
    with eng.connect() as conn:
        return pd.read_sql(
            text(
                """
                SELECT s.run_id, s.reg_no, s.student_name, s.programme, s.project_type,
                       s.project_title, s.panel_no, s.guide_erp, g.guide_name,
                       s.eligibility_override, s.override_reason
                FROM public.students s
                LEFT JOIN public.guides g ON g.guide_erp = s.guide_erp
                WHERE s.run_id = :run_id
                ORDER BY s.reg_no
                """
            ),
            conn,
            params={"run_id": run_id},
        )


def build_verified_excel_bytes(run_id: str) -> bytes:
    df = read_scheduler_eligible_students(run_id)
    buf = io.BytesIO()
    with pd.ExcelWriter(buf, engine="openpyxl") as writer:
        df.to_excel(writer, sheet_name="Verified_Students", index=False)
    return buf.getvalue()


def upsert_panel_mark(
    run_id: str,
    panel_no: str,
    reg_no: str,
    status: str,
    total_marks: float | None,
    remarks: str,
    entered_by: str,
    lock: bool = False,
) -> None:
    reg = norm_reg_no(reg_no)
    st_norm = "AB" if str(status).upper() == "AB" else "PRESENT"
    marks_val = None if st_norm == "AB" else total_marks
    eng = get_engine()
    with eng.begin() as conn:
        existing = conn.execute(
            text("SELECT locked FROM public.panel_marks WHERE run_id = :r AND reg_no = :reg"),
            {"r": run_id, "reg": reg},
        ).fetchone()
        if existing and bool(existing[0]):
            raise PermissionError(f"Panel mark for {reg} in {run_id} is locked.")
        conn.execute(
            text(
                """
                INSERT INTO public.panel_marks (
                    run_id, panel_no, reg_no, status, total_marks, remarks, entered_by, locked, updated_at
                )
                VALUES (
                    :run_id, :panel_no, :reg_no, :status, :marks, :remarks, :entered_by, :locked, NOW()
                )
                ON CONFLICT (run_id, reg_no) DO UPDATE
                SET panel_no = EXCLUDED.panel_no,
                    status = EXCLUDED.status,
                    total_marks = EXCLUDED.total_marks,
                    remarks = EXCLUDED.remarks,
                    entered_by = EXCLUDED.entered_by,
                    locked = public.panel_marks.locked OR EXCLUDED.locked,
                    updated_at = NOW()
                """
            ),
            {
                "run_id": run_id,
                "panel_no": panel_no.strip().upper(),
                "reg_no": reg,
                "status": st_norm,
                "marks": marks_val,
                "remarks": remarks,
                "entered_by": entered_by,
                "locked": bool(lock),
            },
        )
    log_audit(actor=entered_by, action="UPSERT_PANEL_MARK", run_id=run_id, panel_no=panel_no, reg_no=reg)


def upsert_guide_mark(
    run_id: str,
    guide_erp: str,
    reg_no: str,
    status: str,
    total_marks: float | None,
    remarks: str,
    entered_by: str,
    lock: bool = False,
) -> None:
    reg = norm_reg_no(reg_no)
    erp = norm_erp(guide_erp)
    st_norm = "AB" if str(status).upper() == "AB" else "PRESENT"
    marks_val = None if st_norm == "AB" else total_marks
    eng = get_engine()
    with eng.begin() as conn:
        existing = conn.execute(
            text("SELECT locked FROM public.guide_marks WHERE run_id = :r AND reg_no = :reg"),
            {"r": run_id, "reg": reg},
        ).fetchone()
        if existing and bool(existing[0]):
            raise PermissionError(f"Guide mark for {reg} in {run_id} is locked.")
        conn.execute(
            text(
                """
                INSERT INTO public.guide_marks (
                    run_id, guide_erp, reg_no, status, total_marks, remarks, entered_by, locked, updated_at
                )
                VALUES (
                    :run_id, :guide_erp, :reg_no, :status, :marks, :remarks, :entered_by, :locked, NOW()
                )
                ON CONFLICT (run_id, reg_no) DO UPDATE
                SET guide_erp = EXCLUDED.guide_erp,
                    status = EXCLUDED.status,
                    total_marks = EXCLUDED.total_marks,
                    remarks = EXCLUDED.remarks,
                    entered_by = EXCLUDED.entered_by,
                    locked = public.guide_marks.locked OR EXCLUDED.locked,
                    updated_at = NOW()
                """
            ),
            {
                "run_id": run_id,
                "guide_erp": erp,
                "reg_no": reg,
                "status": st_norm,
                "marks": marks_val,
                "remarks": remarks,
                "entered_by": entered_by,
                "locked": bool(lock),
            },
        )
    log_audit(actor=entered_by, action="UPSERT_GUIDE_MARK", run_id=run_id, target_id=erp, reg_no=reg)


def read_consolidated_summary(run_id: str) -> pd.DataFrame:
    eng = get_engine()
    with eng.connect() as conn:
        return pd.read_sql(
            text(
                """
                SELECT s.reg_no, s.student_name, s.programme, s.panel_no, s.guide_erp,
                       pm.status AS panel_status, pm.total_marks AS panel_marks, pm.locked AS panel_locked,
                       gm.status AS guide_status, gm.total_marks AS guide_marks, gm.locked AS guide_locked
                FROM public.students s
                LEFT JOIN public.panel_marks pm ON pm.run_id = s.run_id AND pm.reg_no = s.reg_no
                LEFT JOIN public.guide_marks gm ON gm.run_id = s.run_id AND gm.reg_no = s.reg_no
                WHERE s.run_id = :run_id
                ORDER BY s.reg_no
                """
            ),
            conn,
            params={"run_id": run_id},
        )
