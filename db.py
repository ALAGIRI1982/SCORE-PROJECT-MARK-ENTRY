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
        "ALTER TABLE public.review_runs ADD COLUMN IF NOT EXISTS updated_at TIMESTAMPTZ NOT NULL DEFAULT NOW()",
        """
        CREATE TABLE IF NOT EXISTS public.guides (
            guide_erp TEXT PRIMARY KEY,
            guide_name TEXT NOT NULL DEFAULT '',
            guide_email TEXT NOT NULL DEFAULT '',
            is_active BOOLEAN NOT NULL DEFAULT TRUE,
            updated_at TIMESTAMPTZ NOT NULL DEFAULT NOW()
        )
        """,
        # Existing installations may have an older guides table. CREATE TABLE IF NOT
        # EXISTS does not add columns, so migrate the live table explicitly.
        "ALTER TABLE public.guides ADD COLUMN IF NOT EXISTS is_active BOOLEAN NOT NULL DEFAULT TRUE",
        "ALTER TABLE public.guides ADD COLUMN IF NOT EXISTS updated_at TIMESTAMPTZ NOT NULL DEFAULT NOW()",
        "CREATE TABLE IF NOT EXISTS public.program_schedule (programme TEXT NOT NULL, review_date TEXT NOT NULL, review_time TEXT NOT NULL, updated_at TIMESTAMPTZ NOT NULL DEFAULT NOW(), PRIMARY KEY (programme, review_date, review_time))",
        "CREATE TABLE IF NOT EXISTS public.room_capacity (room_no TEXT PRIMARY KEY, no_of_panels INTEGER NOT NULL DEFAULT 1, updated_at TIMESTAMPTZ NOT NULL DEFAULT NOW())",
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
        "ALTER TABLE public.master_students ADD COLUMN IF NOT EXISTS dob TEXT NOT NULL DEFAULT ''",
        "ALTER TABLE public.guides ADD COLUMN IF NOT EXISTS designation TEXT NOT NULL DEFAULT ''",
        "ALTER TABLE public.guides ADD COLUMN IF NOT EXISTS mobile_no TEXT NOT NULL DEFAULT ''",
        "ALTER TABLE public.guides ADD COLUMN IF NOT EXISTS faculty_rank TEXT NOT NULL DEFAULT ''",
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
                    -- The live database currently has PRIMARY KEY (reg_no).
                    -- Target that actual key so this works with the deployed schema.
                    ON CONFLICT (reg_no) DO UPDATE
                    SET run_id = EXCLUDED.run_id,
                        student_name = COALESCE(NULLIF(EXCLUDED.student_name, ''), public.students.student_name),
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

# -----------------------------------------------------------------------------
# Backward-compatible API used by the existing 4-mark Project Evaluation page.
# These additions are deliberately additive: existing tables and records remain
# intact. Legacy rubric detail is stored in dedicated JSONB-backed tables.
# -----------------------------------------------------------------------------

_COMPAT_SCHEMA_READY = False


def _compat_ensure_schema() -> None:
    global _COMPAT_SCHEMA_READY
    if _COMPAT_SCHEMA_READY:
        return
    ensure_schema()
    ddl = [
        """CREATE TABLE IF NOT EXISTS public.panel_criteria (
            run_id TEXT NOT NULL, review_name TEXT NOT NULL, project_type TEXT NOT NULL DEFAULT '',
            criterion_id TEXT NOT NULL, criterion_name TEXT NOT NULL, max_marks DOUBLE PRECISION NOT NULL,
            updated_at TIMESTAMPTZ NOT NULL DEFAULT NOW(),
            PRIMARY KEY (run_id, review_name, project_type, criterion_id))""",
        """CREATE TABLE IF NOT EXISTS public.guide_criteria (
            run_id TEXT NOT NULL, project_type TEXT NOT NULL DEFAULT '', criterion_id TEXT NOT NULL,
            criterion_name TEXT NOT NULL, max_marks DOUBLE PRECISION NOT NULL,
            updated_at TIMESTAMPTZ NOT NULL DEFAULT NOW(),
            PRIMARY KEY (run_id, project_type, criterion_id))""",
        """CREATE TABLE IF NOT EXISTS public.panel_mark_details (
            run_id TEXT NOT NULL, review_name TEXT NOT NULL, panel_no TEXT NOT NULL, reg_no TEXT NOT NULL,
            student_name TEXT NOT NULL DEFAULT '', project_type TEXT NOT NULL DEFAULT '', status TEXT NOT NULL DEFAULT 'PRESENT',
            total_marks TEXT NOT NULL DEFAULT '0', remarks TEXT NOT NULL DEFAULT '', entered_by TEXT NOT NULL DEFAULT '',
            criteria_scores JSONB NOT NULL DEFAULT '{}'::jsonb, updated_at TIMESTAMPTZ NOT NULL DEFAULT NOW(),
            PRIMARY KEY (run_id, review_name, reg_no))""",
        """CREATE TABLE IF NOT EXISTS public.guide_mark_details (
            run_id TEXT NOT NULL, guide_erp TEXT NOT NULL, reg_no TEXT NOT NULL, panel_no TEXT NOT NULL DEFAULT '',
            student_name TEXT NOT NULL DEFAULT '', project_type TEXT NOT NULL DEFAULT '', status TEXT NOT NULL DEFAULT 'PRESENT',
            total_marks TEXT NOT NULL DEFAULT '0', remarks TEXT NOT NULL DEFAULT '', entered_by TEXT NOT NULL DEFAULT '',
            criteria_scores JSONB NOT NULL DEFAULT '{}'::jsonb, updated_at TIMESTAMPTZ NOT NULL DEFAULT NOW(),
            PRIMARY KEY (run_id, reg_no))""",
        """CREATE TABLE IF NOT EXISTS public.panel_submissions (
            run_id TEXT NOT NULL, review_name TEXT NOT NULL, panel_no TEXT NOT NULL,
            submitted_by TEXT NOT NULL DEFAULT '', submitted_at TIMESTAMPTZ NOT NULL DEFAULT NOW(),
            PRIMARY KEY (run_id, review_name, panel_no))""",
        """CREATE TABLE IF NOT EXISTS public.guide_submissions (
            run_id TEXT NOT NULL, guide_erp TEXT NOT NULL, guide_name TEXT NOT NULL DEFAULT '',
            guide_email TEXT NOT NULL DEFAULT '', submitted_at TIMESTAMPTZ NOT NULL DEFAULT NOW(),
            PRIMARY KEY (run_id, guide_erp))""",
    ]
    migration_ddl = [
        "ALTER TABLE public.guide_criteria ADD COLUMN IF NOT EXISTS run_id TEXT",
        "UPDATE public.guide_criteria SET run_id = 'SCORE_2026_R1' WHERE run_id IS NULL OR run_id = ''",
        "ALTER TABLE public.guide_criteria ALTER COLUMN run_id SET NOT NULL",
        "ALTER TABLE public.guide_criteria DROP CONSTRAINT IF EXISTS guide_criteria_pkey",
        "ALTER TABLE public.guide_criteria ADD PRIMARY KEY (run_id, project_type, criterion_id)",
        "ALTER TABLE public.panel_criteria ADD COLUMN IF NOT EXISTS run_id TEXT",
        "UPDATE public.panel_criteria SET run_id = 'SCORE_2026_R1' WHERE run_id IS NULL OR run_id = ''",
        "ALTER TABLE public.panel_criteria ALTER COLUMN run_id SET NOT NULL",
        "ALTER TABLE public.panel_criteria DROP CONSTRAINT IF EXISTS panel_criteria_pkey",
        "ALTER TABLE public.panel_criteria ADD PRIMARY KEY (run_id, review_name, project_type, criterion_id)",
    ]
    with get_engine().begin() as conn:
        for stmt in ddl:
            conn.execute(text(stmt))
        for stmt in migration_ddl:
            conn.execute(text(stmt))
    _COMPAT_SCHEMA_READY = True
def get_active_review() -> str:
    _compat_ensure_schema()
    return get_setting("ACTIVE_REVIEW", "Review-1") or "Review-1"


_REVIEW_ALIASES = {
    "review 1": "Review-1",
    "review-1": "Review-1",
    "r1": "Review-1",
    "review 2": "Review-2",
    "review-2": "Review-2",
    "r2": "Review-2",
    "final": "Final",
    "final review": "Final",
    "review-3": "Final",
}


def set_active_review(review_name: str, actor: str = "admin") -> None:
    raw = str(review_name or "").strip().lower()
    review = _REVIEW_ALIASES.get(raw)
    if not review:
        raise ValueError("Unsupported review name.")
    _compat_ensure_schema()
    set_setting("ACTIVE_REVIEW", review)
    log_audit(actor=actor, action="SWITCH_REVIEW", details={"review_name": review})


def _compat_run_id(review_name: str | None = None) -> str:
    _compat_ensure_schema()
    active = review_name or get_active_review()
    pinned = get_setting("ACTIVE_RUN_ID", "").strip()
    if pinned:
        return pinned
    with get_engine().connect() as conn:
        row = conn.execute(text("""SELECT run_id FROM public.review_runs
            WHERE review_cycle = :review ORDER BY created_at DESC LIMIT 1"""),
            {"review": active}).fetchone()
        if row:
            return str(row[0])
        # Existing installations may have used the review label itself as run_id.
        row = conn.execute(text("SELECT run_id FROM public.students ORDER BY updated_at DESC LIMIT 1")).fetchone()
        if row:
            return str(row[0])
    ensure_review_run(active, active)
    return active


def is_guide_entry_enabled() -> bool:
    _compat_ensure_schema()
    return get_setting("GUIDE_ENTRY_ENABLED", "true").strip().lower() in {"1", "true", "yes", "on"}


def set_guide_entry_enabled(enabled: bool, actor: str = "admin") -> None:
    _compat_ensure_schema()
    set_setting("GUIDE_ENTRY_ENABLED", "true" if enabled else "false")
    log_audit(actor=actor, action="GUIDE_ENTRY_ENABLED" if enabled else "GUIDE_ENTRY_DISABLED")


def read_panels() -> pd.DataFrame:
    _compat_ensure_schema()
    run_id = _compat_run_id()
    with get_engine().connect() as conn:
        df = pd.read_sql(text("""SELECT panel_no AS \"Panel_No\", incharge_name AS \"Incharge_Name\",
            incharge_username AS \"Incharge_Username\", venue AS \"Venue\", slot AS \"Slot\"
            FROM public.panels WHERE run_id=:r ORDER BY panel_no"""), conn, params={"r": run_id})
    return df


def read_students() -> pd.DataFrame:
    _compat_ensure_schema()
    run_id = _compat_run_id()
    with get_engine().connect() as conn:
        df = pd.read_sql(text("""SELECT s.reg_no AS \"Reg_No\", s.student_name AS \"Student_Name\",
            s.programme AS \"Programme\", s.project_type AS \"Project_Type\", s.project_title AS \"Project_Title\",
            s.panel_no AS \"Panel_No\", s.guide_erp AS \"Guide_ERP\", COALESCE(g.guide_name,'') AS \"Guide_Name\"
            FROM public.students s LEFT JOIN public.guides g ON g.guide_erp=s.guide_erp
            WHERE s.run_id=:r ORDER BY s.reg_no"""), conn, params={"r": run_id})
    return df


def read_guides() -> pd.DataFrame:
    _compat_ensure_schema()
    with get_engine().connect() as conn:
        return pd.read_sql(text("""SELECT guide_erp AS \"Guide_ERP\", guide_name AS \"Guide_Name\",
            guide_email AS \"Guide_Email\" FROM public.guides WHERE is_active=TRUE ORDER BY guide_name"""), conn)


def read_criteria(is_guide: bool = False, review_name: str | None = None) -> pd.DataFrame:
    _compat_ensure_schema()
    run_id = _compat_run_id(review_name)
    if is_guide:
        sql = """SELECT project_type AS \"Project_Type\", criterion_id AS \"Criterion_ID\",
            criterion_name AS \"Criterion_Name\", max_marks AS \"Max_Marks\"
            FROM public.guide_criteria WHERE run_id=:r ORDER BY project_type, criterion_id"""
    else:
        sql = """SELECT project_type AS \"Project_Type\", criterion_id AS \"Criterion_ID\",
            criterion_name AS \"Criterion_Name\", max_marks AS \"Max_Marks\"
            FROM public.panel_criteria WHERE run_id=:r AND review_name=:review ORDER BY project_type, criterion_id"""
    with get_engine().connect() as conn:
        return pd.read_sql(text(sql), conn, params={"r": run_id, "review": review_name or get_active_review()})


def read_marks(is_guide: bool = False, review_name: str | None = None) -> pd.DataFrame:
    _compat_ensure_schema()
    run_id = _compat_run_id(review_name)
    if is_guide:
        sql = """SELECT guide_erp AS \"Guide_ERP\", panel_no AS \"Panel_No\", reg_no AS \"Reg_No\",
            student_name AS \"Student_Name\", project_type AS \"Project_Type\", status AS \"Status\",
            total_marks AS \"Total_Marks\", remarks AS \"Remarks\", entered_by AS \"Updated_By\",
            updated_at AS \"Updated_At\", criteria_scores FROM public.guide_mark_details WHERE run_id=:r ORDER BY reg_no"""
        params = {"r": run_id}
    else:
        sql = """SELECT panel_no AS \"Panel_No\", reg_no AS \"Reg_No\", student_name AS \"Student_Name\",
            project_type AS \"Project_Type\", status AS \"Status\", total_marks AS \"Total_Marks\",
            remarks AS \"Remarks\", entered_by AS \"Updated_By\", updated_at AS \"Updated_At\",
            criteria_scores FROM public.panel_mark_details WHERE run_id=:r AND review_name=:review ORDER BY reg_no"""
        params = {"r": run_id, "review": review_name or get_active_review()}
    with get_engine().connect() as conn:
        df = pd.read_sql(text(sql), conn, params=params)
    if not df.empty and "criteria_scores" in df:
        for _, row in df.iterrows():
            scores = row.get("criteria_scores") or {}
            if isinstance(scores, str):
                try:
                    scores = json.loads(scores)
                except Exception:
                    scores = {}
            if isinstance(scores, dict):
                for key, value in scores.items():
                    df.at[row.name, key] = value
        df = df.drop(columns=["criteria_scores"])
    return df


def read_submitted_panels(review_name: str | None = None) -> pd.DataFrame:
    _compat_ensure_schema()
    review = review_name or get_active_review()
    run_id = _compat_run_id(review)
    with get_engine().connect() as conn:
        return pd.read_sql(text("""SELECT panel_no AS \"Panel_No\", submitted_by AS \"Submitted_By\",
            submitted_at AS \"Submitted_At\" FROM public.panel_submissions
            WHERE run_id=:r AND review_name=:review ORDER BY panel_no"""), conn,
            params={"r": run_id, "review": review})


def read_submitted_guides() -> pd.DataFrame:
    _compat_ensure_schema()
    run_id = _compat_run_id()
    with get_engine().connect() as conn:
        return pd.read_sql(text("""SELECT guide_erp AS \"Guide_ERP\", guide_name AS \"Guide_Name\",
            guide_email AS \"Guide_Email\", submitted_at AS \"Submitted_At\"
            FROM public.guide_submissions WHERE run_id=:r ORDER BY guide_erp"""), conn, params={"r": run_id})


def append_audit(action: str, actor: str = "", panel_no: str = "", reg_no: str = "", details: str = "") -> None:
    log_audit(actor=actor, action=action, panel_no=panel_no, reg_no=reg_no, details=details,
              run_id=_compat_run_id())


def read_audit_log() -> pd.DataFrame:
    _compat_ensure_schema()
    with get_engine().connect() as conn:
        return pd.read_sql(text("""SELECT id, timestamp, event_type, actor, panel_no, reg_no,
            details, run_id, target_id, action, created_at FROM public.audit_log ORDER BY id DESC"""), conn)


def submit_panel(panel_no: str, actor: str, review_name: str | None = None) -> None:
    _compat_ensure_schema()
    review = review_name or get_active_review(); run_id = _compat_run_id(review)
    with get_engine().begin() as conn:
        conn.execute(text("""INSERT INTO public.panel_submissions(run_id,review_name,panel_no,submitted_by)
            VALUES(:r,:v,:p,:a) ON CONFLICT(run_id,review_name,panel_no) DO UPDATE
            SET submitted_by=EXCLUDED.submitted_by, submitted_at=NOW()"""),
            {"r": run_id, "v": review, "p": str(panel_no).strip().upper(), "a": actor})
    log_audit(actor=actor, action="PANEL_SUBMITTED", run_id=run_id, panel_no=panel_no)


def submit_guide(guide_erp: str, guide_name: str = "", guide_email: str = "") -> None:
    _compat_ensure_schema(); run_id = _compat_run_id(); erp = norm_erp(guide_erp)
    with get_engine().begin() as conn:
        conn.execute(text("""INSERT INTO public.guide_submissions(run_id,guide_erp,guide_name,guide_email)
            VALUES(:r,:e,:n,:m) ON CONFLICT(run_id,guide_erp) DO UPDATE SET
            guide_name=EXCLUDED.guide_name, guide_email=EXCLUDED.guide_email, submitted_at=NOW()"""),
            {"r": run_id, "e": erp, "n": guide_name, "m": guide_email})
    log_audit(actor=guide_email or erp, action="GUIDE_SUBMITTED", run_id=run_id, target_id=erp)


def unlock_panel(panel_no: str, review_name: str | None = None) -> None:
    _compat_ensure_schema(); review = review_name or get_active_review(); run_id = _compat_run_id(review)
    with get_engine().begin() as conn:
        conn.execute(text("DELETE FROM public.panel_submissions WHERE run_id=:r AND review_name=:v AND panel_no=:p"),
                     {"r": run_id, "v": review, "p": str(panel_no).strip().upper()})
    log_audit(actor="admin", action="UNLOCK_PANEL", run_id=run_id, panel_no=panel_no)


def unlock_guide(guide_erp: str) -> None:
    _compat_ensure_schema(); run_id = _compat_run_id(); erp = norm_erp(guide_erp)
    with get_engine().begin() as conn:
        conn.execute(text("DELETE FROM public.guide_submissions WHERE run_id=:r AND guide_erp=:e"), {"r": run_id, "e": erp})
    log_audit(actor="admin", action="UNLOCK_GUIDE", run_id=run_id, target_id=erp)


def clear_all_marks_and_locks(review_name: str | None = None) -> None:
    _compat_ensure_schema(); run_id = _compat_run_id(review_name)
    with get_engine().begin() as conn:
        if review_name:
            conn.execute(text("DELETE FROM public.panel_mark_details WHERE run_id=:r AND review_name=:v"), {"r": run_id, "v": review_name})
            conn.execute(text("DELETE FROM public.panel_submissions WHERE run_id=:r AND review_name=:v"), {"r": run_id, "v": review_name})
            conn.execute(text("DELETE FROM public.panel_marks WHERE run_id=:r"), {"r": run_id})
        else:
            for table in ("panel_mark_details", "guide_mark_details", "panel_submissions", "guide_submissions", "panel_marks", "guide_marks"):
                conn.execute(text(f"DELETE FROM public.{table} WHERE run_id=:r"), {"r": run_id})


def replace_table_df(table_name: str, df: pd.DataFrame, review_name: str | None = None) -> int:
    """Replace one active-run dataset using batched PostgreSQL inserts.

    The previous implementation issued one SQL INSERT per DataFrame row. On
    Streamlit Cloud this creates many database round trips to Supabase. This
    version keeps the same delete/replace semantics but uses executemany so
    each table is uploaded in a batch within one transaction.
    """
    _compat_ensure_schema()
    table = str(table_name).strip().lower()
    run_id = _compat_run_id(review_name)
    if df is None:
        return 0

    data = df.copy()
    rows: list[dict[str, Any]] = []
    count = 0

    if table == "panels":
        for _, row in data.iterrows():
            panel_no = str(row.get("Panel_No", row.get("panel_no", "")) or "").strip().upper()
            if not panel_no:
                continue
            rows.append({
                "r": run_id, "p": panel_no,
                "n": str(row.get("Incharge_Name", row.get("incharge_name", "")) or ""),
                "u": str(row.get("Incharge_Username", row.get("incharge_username", "")) or ""),
                "v": str(row.get("Venue", row.get("venue", "")) or ""),
                "s": str(row.get("Slot", row.get("slot", "")) or ""),
            })
        delete_sql = "DELETE FROM public.panels WHERE run_id=:r"
        insert_sql = text("""INSERT INTO public.panels
            (run_id,panel_no,incharge_name,incharge_username,venue,slot,updated_at)
            VALUES(:r,:p,:n,:u,:v,:s,NOW())""")

    elif table == "students":
        for _, row in data.iterrows():
            reg = norm_reg_no(row.get("Reg_No", row.get("reg_no", "")))
            if not reg:
                continue
            rows.append({
                "r": run_id, "reg": reg,
                "name": str(row.get("Student_Name", row.get("student_name", "")) or ""),
                "prog": str(row.get("Programme", row.get("programme", "")) or ""),
                "ptype": str(row.get("Project_Type", row.get("project_type", "CAPSTONE")) or "CAPSTONE"),
                "title": str(row.get("Project_Title", row.get("project_title", "")) or ""),
                "panel": str(row.get("Panel_No", row.get("panel_no", "")) or ""),
                "guide": norm_erp(row.get("Guide_ERP", row.get("guide_erp", ""))),
            })
        delete_sql = "DELETE FROM public.students WHERE run_id=:r"
        insert_sql = text("""INSERT INTO public.students
            (run_id,reg_no,student_name,programme,project_type,project_title,panel_no,guide_erp,updated_at)
            VALUES(:r,:reg,:name,:prog,:ptype,:title,:panel,:guide,NOW())
            ON CONFLICT(reg_no) DO UPDATE SET run_id=EXCLUDED.run_id,
            student_name=EXCLUDED.student_name,programme=EXCLUDED.programme,
            project_type=EXCLUDED.project_type,project_title=EXCLUDED.project_title,
            panel_no=EXCLUDED.panel_no,guide_erp=EXCLUDED.guide_erp,updated_at=NOW()""")

    elif table in {"panel_criteria", "guide_criteria"}:
        review = review_name or get_active_review()
        for _, row in data.iterrows():
            cid = str(row.get("Criterion_ID", "") or "")
            cname = str(row.get("Criterion_Name", "") or "")
            if not cid or not cname:
                continue
            base = {
                "r": run_id,
                "ptype": str(row.get("Project_Type", "ALL") or "ALL"),
                "cid": cid,
                "cname": cname,
                "max": float(row.get("Max_Marks", 10)),
            }
            if table == "panel_criteria":
                base["review"] = review
            rows.append(base)

        if table == "panel_criteria":
            delete_sql = "DELETE FROM public.panel_criteria WHERE run_id=:r AND review_name=:v"
            delete_params = {"r": run_id, "v": review}
            insert_sql = text("""INSERT INTO public.panel_criteria
                (run_id,review_name,project_type,criterion_id,criterion_name,max_marks)
                VALUES(:r,:review,:ptype,:cid,:cname,:max)""")
        else:
            delete_sql = "DELETE FROM public.guide_criteria WHERE run_id=:r"
            delete_params = {"r": run_id}
            insert_sql = text("""INSERT INTO public.guide_criteria
                (run_id,project_type,criterion_id,criterion_name,max_marks)
                VALUES(:r,:ptype,:cid,:cname,:max)""")
    else:
        raise ValueError(f"Unsupported table for replacement: {table_name}")

    with get_engine().begin() as conn:
        if table in {"panel_criteria", "guide_criteria"}:
            conn.execute(text(delete_sql), delete_params)
        else:
            conn.execute(text(delete_sql), {"r": run_id})
        if rows:
            conn.execute(insert_sql, rows)
            count = len(rows)

    return count


def _compat_upsert_mark(record: dict, scores: dict, is_guide: bool, review_name: str | None = None) -> None:
    _compat_ensure_schema(); review = review_name or get_active_review(); run_id = _compat_run_id(review)
    reg = norm_reg_no(record.get("Reg_No", "")); status = "AB" if str(record.get("Status", "PRESENT")).upper() == "AB" else "PRESENT"
    total = "AB" if status == "AB" else str(record.get("Total_Marks", 0))
    score_json = json.dumps(scores or {})
    if is_guide:
        erp = norm_erp(record.get("Guide_ERP", "")); table = "guide_mark_details"
        sql = """INSERT INTO public.guide_mark_details(run_id,guide_erp,reg_no,panel_no,student_name,project_type,status,total_marks,remarks,entered_by,criteria_scores,updated_at)
            VALUES(:r,:erp,:reg,:panel,:name,:ptype,:status,:total,:remarks,:by,CAST(:scores AS jsonb),NOW())
            ON CONFLICT(run_id,reg_no) DO UPDATE SET guide_erp=EXCLUDED.guide_erp,panel_no=EXCLUDED.panel_no,
            student_name=EXCLUDED.student_name,project_type=EXCLUDED.project_type,status=EXCLUDED.status,total_marks=EXCLUDED.total_marks,
            remarks=EXCLUDED.remarks,entered_by=EXCLUDED.entered_by,criteria_scores=EXCLUDED.criteria_scores,updated_at=NOW()"""
        params = {"r":run_id,"erp":erp,"reg":reg,"panel":str(record.get("Panel_No", "")),"name":str(record.get("Student_Name", "")),
            "ptype":str(record.get("Project_Type", "")),"status":status,"total":total,"remarks":str(record.get("Remarks", "")),
            "by":str(record.get("Updated_By", record.get("Entered_By", ""))),"scores":score_json}
        core = """INSERT INTO public.guide_marks(run_id,guide_erp,reg_no,status,total_marks,remarks,entered_by,updated_at)
            VALUES(:r,:erp,:reg,:status,:marks,:remarks,:by,NOW()) ON CONFLICT(run_id,reg_no) DO UPDATE SET
            guide_erp=EXCLUDED.guide_erp,status=EXCLUDED.status,total_marks=EXCLUDED.total_marks,remarks=EXCLUDED.remarks,entered_by=EXCLUDED.entered_by,updated_at=NOW()"""
    else:
        panel = str(record.get("Panel_No", "")).strip().upper(); table = "panel_mark_details"
        sql = """INSERT INTO public.panel_mark_details(run_id,review_name,panel_no,reg_no,student_name,project_type,status,total_marks,remarks,entered_by,criteria_scores,updated_at)
            VALUES(:r,:review,:panel,:reg,:name,:ptype,:status,:total,:remarks,:by,CAST(:scores AS jsonb),NOW())
            ON CONFLICT(run_id,review_name,reg_no) DO UPDATE SET panel_no=EXCLUDED.panel_no,student_name=EXCLUDED.student_name,
            project_type=EXCLUDED.project_type,status=EXCLUDED.status,total_marks=EXCLUDED.total_marks,remarks=EXCLUDED.remarks,
            entered_by=EXCLUDED.entered_by,criteria_scores=EXCLUDED.criteria_scores,updated_at=NOW()"""
        params = {"r":run_id,"review":review,"panel":panel,"reg":reg,"name":str(record.get("Student_Name", "")),
            "ptype":str(record.get("Project_Type", "")),"status":status,"total":total,"remarks":str(record.get("Remarks", "")),
            "by":str(record.get("Updated_By", record.get("Entered_By", ""))),"scores":score_json}
        core = """INSERT INTO public.panel_marks(run_id,panel_no,reg_no,status,total_marks,remarks,entered_by,updated_at)
            VALUES(:r,:panel,:reg,:status,:marks,:remarks,:by,NOW()) ON CONFLICT(run_id,reg_no) DO UPDATE SET
            panel_no=EXCLUDED.panel_no,status=EXCLUDED.status,total_marks=EXCLUDED.total_marks,remarks=EXCLUDED.remarks,entered_by=EXCLUDED.entered_by,updated_at=NOW()"""
    # Keep legacy criterion-level review data isolated from the newer aggregate
    # mark tables, whose key does not include review_name.
    with get_engine().begin() as conn:
        conn.execute(text(sql), params)
    log_audit(actor=str(record.get("Updated_By", "user")), action="UPSERT_GUIDE_MARK" if is_guide else "UPSERT_PANEL_MARK",
              run_id=run_id, panel_no=str(record.get("Panel_No", "")), reg_no=reg)


def upsert_panel_mark(*args, **kwargs):
    if args and isinstance(args[0], dict):
        record = args[0]; scores = args[1] if len(args) > 1 else {}
        _compat_upsert_mark(record, scores, False, kwargs.get("review_name")); return
    return _original_upsert_panel_mark(*args, **kwargs)


def upsert_guide_mark(*args, **kwargs):
    if args and isinstance(args[0], dict):
        record = args[0]; scores = args[1] if len(args) > 1 else {}
        _compat_upsert_mark(record, scores, True); return
    return _original_upsert_guide_mark(*args, **kwargs)


# Preserve the newer API signatures for the student intake / scheduler workflows.
_original_upsert_panel_mark = globals()["upsert_panel_mark"]
_original_upsert_guide_mark = globals()["upsert_guide_mark"]


_original_read_consolidated_summary = read_consolidated_summary
def read_consolidated_summary(run_id: str | None = None) -> pd.DataFrame:
    """Return a consolidated view including review-specific criterion totals."""
    _compat_ensure_schema()
    rid = run_id or _compat_run_id()
    with get_engine().connect() as conn:
        students = pd.read_sql(text("""SELECT reg_no AS \"Reg_No\", student_name AS \"Student_Name\",
            programme AS \"Programme\", panel_no AS \"Panel_No\", guide_erp AS \"Guide_ERP\"
            FROM public.students WHERE run_id=:r ORDER BY reg_no"""), conn, params={"r": rid})
        panel = pd.read_sql(text("""SELECT review_name, reg_no, status, total_marks, remarks
            FROM public.panel_mark_details WHERE run_id=:r"""), conn, params={"r": rid})
        guide = pd.read_sql(text("""SELECT reg_no, status, total_marks, remarks
            FROM public.guide_mark_details WHERE run_id=:r"""), conn, params={"r": rid})
    if students.empty:
        return _original_read_consolidated_summary(rid)
    if not panel.empty:
        panel["review_name"] = panel["review_name"].astype(str)
        panel["total_marks"] = panel["total_marks"].astype(str)
        for review in ("Review-1", "Review-2", "Final"):
            part = panel[panel["review_name"] == review][["reg_no", "total_marks", "status", "remarks"]].copy()
            part = part.rename(columns={"total_marks": f"{review}_Total_Marks", "status": f"{review}_Status", "remarks": f"{review}_Remarks"})
            students = students.merge(part, left_on="Reg_No", right_on="reg_no", how="left").drop(columns=["reg_no"])
    if not guide.empty:
        guide = guide.rename(columns={"reg_no": "Reg_No", "total_marks": "Guide_Total_Marks", "status": "Guide_Status", "remarks": "Guide_Remarks"})
        students = students.merge(guide, on="Reg_No", how="left")
    return students


# --- Strict Admin Portal Helpers (Faculty List, Student List w/ optional DOB, Help Schemas, Submission Export) ---

def _pick_col_ci(df: pd.DataFrame, candidates: list[str]) -> str | None:
    norm_map = {re.sub(r"[^a-z0-9]+", "", str(c).strip().lower()): c for c in df.columns}
    for cand in candidates:
        key = re.sub(r"[^a-z0-9]+", "", cand.strip().lower())
        if key in norm_map:
            return norm_map[key]
    return None

def upsert_faculty_list_df(df: pd.DataFrame, actor: str = "admin") -> int:
    """Upsert Faculty List (Name, ERP ID, Designation, Mobile No, Email-ID, Rank). Rank stored as-is."""
    if df is None or df.empty:
        return 0
    erp_col = _pick_col_ci(df, ["ERP ID", "erp_id", "guide_erp", "erp", "emp_id", "faculty_id"])
    name_col = _pick_col_ci(df, ["Name", "guide_name", "faculty_name"])
    desig_col = _pick_col_ci(df, ["Designation", "role", "title"])
    mob_col = _pick_col_ci(df, ["Mobile No", "mobile", "phone", "contact"])
    email_col = _pick_col_ci(df, ["Email-ID", "email", "email_id", "guide_email"])
    rank_col = _pick_col_ci(df, ["Rank", "faculty_rank", "rank_no"])
    if not erp_col or not name_col:
        raise ValueError("Faculty List must contain Name and ERP ID columns.")

    rows = []
    for _, r in df.iterrows():
        erp = str(r.get(erp_col, "") or "").strip()
        name = str(r.get(name_col, "") or "").strip()
        if not erp or not name:
            continue
        desig = str(r.get(desig_col, "") or "").strip() if desig_col else ""
        mob = str(r.get(mob_col, "") or "").strip() if mob_col else ""
        email = str(r.get(email_col, "") or "").strip().lower() if email_col else ""
        rank_val = "" if (not rank_col or pd.isna(r.get(rank_col))) else str(r.get(rank_col)).strip()
        rows.append({
            "guide_erp": erp,
            "guide_name": name,
            "designation": desig,
            "mobile_no": mob,
            "guide_email": email,
            "faculty_rank": rank_val,
        })
    if not rows:
        return 0

    ensure_schema()
    sql = text("""
        INSERT INTO public.guides (guide_erp, guide_name, designation, mobile_no, guide_email, faculty_rank, is_active, updated_at)
        VALUES (:guide_erp, :guide_name, :designation, :mobile_no, :guide_email, :faculty_rank, TRUE, NOW())
        ON CONFLICT (guide_erp) DO UPDATE
        SET guide_name = COALESCE(NULLIF(EXCLUDED.guide_name, ''), public.guides.guide_name),
            designation = COALESCE(NULLIF(EXCLUDED.designation, ''), public.guides.designation),
            mobile_no = COALESCE(NULLIF(EXCLUDED.mobile_no, ''), public.guides.mobile_no),
            guide_email = COALESCE(NULLIF(EXCLUDED.guide_email, ''), public.guides.guide_email),
            faculty_rank = COALESCE(NULLIF(EXCLUDED.faculty_rank, ''), public.guides.faculty_rank),
            is_active = TRUE,
            updated_at = NOW()
    """)
    with get_engine().begin() as conn:
        conn.execute(sql, rows)
    return len(rows)

def upsert_student_list_df(df: pd.DataFrame, actor: str = "admin") -> int:
    """Upsert Student List (Register_Number, Student_Name, DOB - optional)."""
    if df is None or df.empty:
        return 0
    reg_col = _pick_col_ci(df, ["Register_Number", "reg_no", "register_no", "regno"])
    name_col = _pick_col_ci(df, ["Student_Name", "name", "studentname"])
    dob_col = _pick_col_ci(df, ["DOB", "date_of_birth", "birth_date"])
    if not reg_col or not name_col:
        raise ValueError("Student List must contain Register_Number and Student_Name columns (DOB is optional).")

    rows = []
    for _, r in df.iterrows():
        reg = norm_reg_no(r.get(reg_col, ""))
        name = str(r.get(name_col, "") or "").strip()
        if not reg or not name:
            continue
        dob_val = ""
        if dob_col and not pd.isna(r.get(dob_col)):
            raw_dob = r.get(dob_col)
            parsed = pd.to_datetime(raw_dob, errors="coerce")
            dob_val = parsed.strftime("%Y-%m-%d") if pd.notna(parsed) else str(raw_dob).strip()
        rows.append({"reg_no": reg, "student_name": name, "dob": dob_val})
    if not rows:
        return 0

    ensure_schema()
    sql = text("""
        INSERT INTO public.master_students (reg_no, student_name, dob, updated_at)
        VALUES (:reg_no, :student_name, :dob, NOW())
        ON CONFLICT (reg_no) DO UPDATE
        SET student_name = COALESCE(NULLIF(EXCLUDED.student_name, ''), public.master_students.student_name),
            dob = CASE WHEN EXCLUDED.dob <> '' THEN EXCLUDED.dob ELSE public.master_students.dob END,
            updated_at = NOW()
    """)
    with get_engine().begin() as conn:
        conn.execute(sql, rows)
    return len(rows)

def upsert_program_schedule_df(df: pd.DataFrame, actor: str = "admin") -> int:
    if df is None or df.empty:
        return 0
    prog_col = _pick_col_ci(df, ["Programme", "program", "course"])
    date_col = _pick_col_ci(df, ["Review Date", "review_date", "date"])
    time_col = _pick_col_ci(df, ["Review Time", "review_time", "time"])
    if not prog_col or not date_col or not time_col:
        raise ValueError("Program Schedule File must contain Programme, Review Date, and Review Time.")
    rows = []
    for _, r in df.iterrows():
        prog = str(r.get(prog_col, "") or "").strip()
        rdate = str(r.get(date_col, "") or "").strip()
        rtime = str(r.get(time_col, "") or "").strip()
        if prog and rdate and rtime:
            rows.append({"programme": prog, "review_date": rdate, "review_time": rtime})
    if not rows:
        return 0
    ensure_schema()
    sql = text("""
        INSERT INTO public.program_schedule (programme, review_date, review_time, updated_at)
        VALUES (:programme, :review_date, :review_time, NOW())
        ON CONFLICT (programme, review_date, review_time) DO UPDATE SET updated_at = NOW()
    """)
    with get_engine().begin() as conn:
        conn.execute(sql, rows)
    return len(rows)

def upsert_room_file_df(df: pd.DataFrame, actor: str = "admin") -> int:
    if df is None or df.empty:
        return 0
    room_col = _pick_col_ci(df, ["Room No", "room_no", "room", "venue"])
    panels_col = _pick_col_ci(df, ["No of panels", "no_of_panels", "panels", "panel_count"])
    if not room_col or not panels_col:
        raise ValueError("Room File must contain Room No and No of panels.")
    rows = []
    for _, r in df.iterrows():
        room = str(r.get(room_col, "") or "").strip()
        if not room:
            continue
        panels = int(pd.to_numeric(r.get(panels_col, 1), errors="coerce") or 1)
        rows.append({"room_no": room, "no_of_panels": max(1, panels)})
    if not rows:
        return 0
    ensure_schema()
    sql = text("""
        INSERT INTO public.room_capacity (room_no, no_of_panels, updated_at)
        VALUES (:room_no, :no_of_panels, NOW())
        ON CONFLICT (room_no) DO UPDATE
        SET no_of_panels = EXCLUDED.no_of_panels, updated_at = NOW()
    """)
    with get_engine().begin() as conn:
        conn.execute(sql, rows)
    return len(rows)

STUDENT_SUBMISSION_EXPORT_COLUMNS = [
    "Programme",
    "Register_Number",
    "Student_Name",
    "Project_Title",
    "Domain",
    "Guide_Name",
    "Project Type",
    "Guide_ERP_ID",
]

def build_student_submission_export_df() -> pd.DataFrame:
    """Build the downloadable Student Submission File DataFrame from DB tables."""
    ensure_schema()
    sql = text("""
        SELECT
            COALESCE(s.programme, m.programme, '') AS "Programme",
            COALESCE(s.reg_no, m.reg_no, '') AS "Register_Number",
            COALESCE(NULLIF(s.student_name, ''), m.student_name, '') AS "Student_Name",
            COALESCE(s.project_title, '') AS "Project_Title",
            COALESCE(s.domain, '') AS "Domain",
            COALESCE(NULLIF(g.guide_name, ''), s.guide_name, '') AS "Guide_Name",
            COALESCE(s.project_type, '') AS "Project Type",
            COALESCE(s.guide_erp, '') AS "Guide_ERP_ID"
        FROM public.students s
        FULL OUTER JOIN public.master_students m ON UPPER(TRIM(s.reg_no)) = UPPER(TRIM(m.reg_no))
        LEFT JOIN public.guides g ON UPPER(TRIM(s.guide_erp)) = UPPER(TRIM(g.guide_erp))
        ORDER BY 1, 2
    """)
    try:
        with get_engine().connect() as conn:
            df = pd.read_sql(sql, conn)
    except Exception:
        df = pd.DataFrame(columns=STUDENT_SUBMISSION_EXPORT_COLUMNS)
    for col in STUDENT_SUBMISSION_EXPORT_COLUMNS:
        if col not in df.columns:
            df[col] = ""
    return df[STUDENT_SUBMISSION_EXPORT_COLUMNS]
