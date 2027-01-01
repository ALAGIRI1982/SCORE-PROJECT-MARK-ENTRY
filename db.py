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
from threading import RLock

import pandas as pd
from sqlalchemy import create_engine, text
from sqlalchemy.engine import Engine
from erp_ids import display_erp, erp_text, storage_erp, resolve_erp_key, require_numeric_erp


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
_ENGINE_LOCK = RLock()


def get_engine() -> Engine:
    global _ENGINE
    if _ENGINE is None:
        with _ENGINE_LOCK:
            if _ENGINE is None:
                url = _get_database_url()
                if url.startswith("postgres://"):
                    url = "postgresql://" + url[len("postgres://") :]
                if url.startswith("postgresql://") and "+psycopg" not in url and "+psycopg2" not in url:
                    url = "postgresql+psycopg://" + url[len("postgresql://") :]
                engine = create_engine(url, pool_pre_ping=True, future=True)
                from portal_performance import attach_sql_timing
                attach_sql_timing(engine)
                _ENGINE = engine
    return _ENGINE


def norm_reg_no(val: Any) -> str:
    return re.sub(r"\s+", "", str(val or "")).upper()


def norm_erp(val: Any) -> str:
    return storage_erp(val)


def existing_guide_erp_keys(conn) -> list[str]:
    keys = list(conn.execute(text("SELECT guide_erp FROM public.guides")).scalars().all())
    if any(not str(k).isascii() or not str(k).isdigit() for k in keys):
        raise ValueError("Run the numeric ERP database migration before updating faculty or roster records.")
    return keys


def resolve_guide_erp(conn, value) -> str:
    """Resolve all guide inputs to the migrated numeric text ERP identifier."""
    return storage_erp(value)


def sha256_bytes(data: bytes) -> str:
    return hashlib.sha256(data).hexdigest()


_BASE_SCHEMA_READY = False
_SCHEMA_INIT_LOCK = RLock()

def ensure_schema() -> None:
    """Initialize base tables once per worker, including concurrent first requests."""
    global _BASE_SCHEMA_READY
    if _BASE_SCHEMA_READY:
        return
    with _SCHEMA_INIT_LOCK:
        if not _BASE_SCHEMA_READY:
            from portal_performance import measure
            with measure("base schema initialization"):
                _apply_base_schema()
            _BASE_SCHEMA_READY = True

def _apply_base_schema() -> None:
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
            guide_erp TEXT PRIMARY KEY CHECK (guide_erp ~ '^[0-9]+$'),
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
        "ALTER TABLE public.guides ADD COLUMN IF NOT EXISTS designation TEXT NOT NULL DEFAULT ''",
        "ALTER TABLE public.guides ADD COLUMN IF NOT EXISTS mobile_no TEXT NOT NULL DEFAULT ''",
        "ALTER TABLE public.guides ADD COLUMN IF NOT EXISTS rank TEXT NOT NULL DEFAULT ''",
        """
        CREATE TABLE IF NOT EXISTS public.master_students (
            reg_no TEXT PRIMARY KEY,
            student_name TEXT NOT NULL DEFAULT '',
            programme TEXT NOT NULL DEFAULT '',
            enrollment_status TEXT NOT NULL DEFAULT 'ACTIVE',
            updated_at TIMESTAMPTZ NOT NULL DEFAULT NOW()
        )
        """,
        "ALTER TABLE public.master_students ADD COLUMN IF NOT EXISTS dob TEXT NOT NULL DEFAULT ''",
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
        if conn.execute(text("SELECT 1 FROM public.guides WHERE guide_erp !~ '^[0-9]+$' LIMIT 1")).first():
            raise ValueError("Run numeric_erp_migration.sql in Supabase before starting this portal.")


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
        keys = existing_guide_erp_keys(conn)
        for _, row in df.iterrows():
            numeric = require_numeric_erp(row.get(erp_col))
            erp = resolve_erp_key(numeric, keys)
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
    with _SCHEMA_INIT_LOCK:
        if not _COMPAT_SCHEMA_READY:
            from portal_performance import measure
            with measure("review schema initialization"):
                _apply_compat_schema()
            _COMPAT_SCHEMA_READY = True

def _apply_compat_schema() -> None:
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
def get_active_review() -> str:
    _compat_ensure_schema()
    return canonical_review_name(get_setting("ACTIVE_REVIEW", "Review-1") or "Review-1")


REVIEW_NAMES = ("Review-1", "Review-2", "Final")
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
    "review 3": "Final",
    "r3": "Final",
}


def canonical_review_name(value: str) -> str:
    review = _REVIEW_ALIASES.get(str(value or "").strip().lower())
    if review is None:
        raise ValueError("Unsupported review name.")
    return review


def _review_sql(column: str) -> str:
    """SQL equivalent of the canonical review mapping, for known DB columns.

    Read old space-separated labels as well as canonical hyphenated names,
    without modifying existing saved rows.
    """
    clauses = " ".join(f"WHEN '{alias}' THEN '{review}'" for alias, review in _REVIEW_ALIASES.items())
    return f"(CASE LOWER(BTRIM({column})) {clauses} ELSE BTRIM({column}) END)"


def set_active_review(review_name: str, actor: str = "admin") -> None:
    review = canonical_review_name(review_name)
    _compat_ensure_schema()
    _set_evaluation_switch("ACTIVE_REVIEW",review,actor,"SWITCH_REVIEW",{"review_name":review})


def _resolve_compat_context(conn, review_name: str | None = None) -> tuple[str, str, str, bool]:
    """Resolve active review and run in one database call on the given connection.

    Preserve the previous priority: pinned run, latest run for the requested
    review, last student run, and finally a new run for that review.
    """
    active_setting = "COALESCE(NULLIF((SELECT value FROM public.app_settings WHERE key='ACTIVE_REVIEW'), ''), 'Review-1')"
    row = conn.execute(text(f"""WITH settings AS (
        SELECT {_review_sql(active_setting)} AS active_review,
               NULLIF(BTRIM((SELECT value FROM public.app_settings
                    WHERE key='ACTIVE_RUN_ID')), '') AS pinned_run,
               COALESCE((SELECT value FROM public.app_settings
                    WHERE key='GUIDE_ENTRY_ENABLED'), 'true') AS guide_enabled
    ), ctx AS (
        SELECT active_review, COALESCE(:requested_review, active_review) AS review,
               pinned_run, guide_enabled FROM settings
    )
    SELECT active_review, review,
        COALESCE(pinned_run,
            (SELECT rr.run_id FROM public.review_runs rr
             WHERE {_review_sql("rr.review_cycle")}=ctx.review ORDER BY rr.created_at DESC LIMIT 1),
            (SELECT s.run_id FROM public.students s ORDER BY s.updated_at DESC LIMIT 1)
        ) AS run_id, guide_enabled
    FROM ctx"""), {"requested_review": canonical_review_name(review_name) if review_name else None}).fetchone()
    active_review, review, run_id, guide_enabled = row
    active_review, review = canonical_review_name(active_review), canonical_review_name(review)
    if run_id is None:
        run_id = review
        # This is needed only for a genuinely uninitialized review.
        conn.execute(text("""INSERT INTO public.review_runs (run_id,review_cycle)
            VALUES (:run_id,:review) ON CONFLICT (run_id) DO UPDATE
            SET review_cycle=EXCLUDED.review_cycle, updated_at=NOW()"""),
            {"run_id": run_id, "review": review})
    return str(review), str(run_id), str(active_review), str(guide_enabled).strip().lower() in {"1", "true", "yes", "on"}


def _compat_run_id(review_name: str | None = None) -> str:
    _compat_ensure_schema()
    with get_engine().begin() as conn:
        _, run_id, _, _ = _resolve_compat_context(conn, review_name)
    return run_id


def is_guide_entry_enabled() -> bool:
    _compat_ensure_schema()
    return get_setting("GUIDE_ENTRY_ENABLED", "true").strip().lower() in {"1", "true", "yes", "on"}


def set_guide_entry_enabled(enabled: bool, actor: str = "admin") -> None:
    _compat_ensure_schema()
    _set_evaluation_switch("GUIDE_ENTRY_ENABLED","true" if enabled else "false",actor,
                           "GUIDE_ENTRY_ENABLED" if enabled else "GUIDE_ENTRY_DISABLED")


def _read_run_df(sql: str, review_name: str | None = None, params: dict | None = None) -> pd.DataFrame:
    """Resolve the current run and read its rows on one connection."""
    _compat_ensure_schema()
    with get_engine().begin() as conn:
        review, run_id, _, _ = _resolve_compat_context(conn, review_name)
        query_params = {"r": run_id, "review": review, **(params or {})}
        return pd.read_sql(text(sql), conn, params=query_params)


def read_panels() -> pd.DataFrame:
    return _read_run_df("""SELECT panel_no AS "Panel_No", incharge_name AS "Incharge_Name",
        incharge_username AS "Incharge_Username", venue AS "Venue", slot AS "Slot"
        FROM public.panels WHERE run_id=:r ORDER BY panel_no""")



CURRENT_STUDENT_ROSTER_SQL = """SELECT s.reg_no AS "Reg_No", s.student_name AS "Student_Name",
    s.programme AS "Programme", s.project_type AS "Project_Type", s.project_title AS "Project_Title",
    s.panel_no AS "Panel_No", COALESCE(a.guide_erp,s.guide_erp) AS "Guide_ERP",
    COALESCE(a.guide_name,g.guide_name,'') AS "Guide_Name"
    FROM public.students s
    LEFT JOIN public.guides g ON g.guide_erp=s.guide_erp
    LEFT JOIN (
        SELECT gs.student_reg_no,gs.guide_erp,gg.guide_name
        FROM public.guide_selections gs JOIN public.guides gg ON gg.guide_erp=gs.guide_erp
    ) a ON a.student_reg_no=UPPER(REGEXP_REPLACE(s.reg_no,'[[:space:]]+','','g'))
    WHERE s.run_id=:r ORDER BY s.reg_no"""

def _ensure_approved_mapping_schema() -> None:
    # Local import avoids a circular import at startup; the guide backend
    # initializes its additive mapping tables only once per worker.
    from guide_selection_backend import ensure_guide_selection_schema
    ensure_guide_selection_schema()


def read_students() -> pd.DataFrame:
    """Read the original parsed roster (not the current guide overlay)."""
    return _read_run_df("""SELECT s.reg_no AS "Reg_No", s.student_name AS "Student_Name",
        s.programme AS "Programme", s.project_type AS "Project_Type", s.project_title AS "Project_Title",
        s.panel_no AS "Panel_No", s.guide_erp AS "Guide_ERP", COALESCE(g.guide_name,'') AS "Guide_Name"
        FROM public.students s LEFT JOIN public.guides g ON g.guide_erp=s.guide_erp
        WHERE s.run_id=:r ORDER BY s.reg_no""")


def read_guides() -> pd.DataFrame:
    _compat_ensure_schema()
    with get_engine().connect() as conn:
        return pd.read_sql(text("""SELECT guide_erp AS "Guide_ERP", guide_name AS "Guide_Name",
            guide_email AS "Guide_Email" FROM public.guides WHERE is_active=TRUE ORDER BY guide_name"""), conn)


def read_criteria(is_guide: bool = False, review_name: str | None = None) -> pd.DataFrame:
    if is_guide:
        sql = """SELECT project_type AS "Project_Type", criterion_id AS "Criterion_ID",
            criterion_name AS "Criterion_Name", max_marks AS "Max_Marks"
            FROM public.guide_criteria WHERE run_id=:r ORDER BY project_type, criterion_id"""
    else:
        sql = f"""SELECT DISTINCT ON (project_type, criterion_id) project_type AS "Project_Type", criterion_id AS "Criterion_ID",
            criterion_name AS "Criterion_Name", max_marks AS "Max_Marks"
            FROM public.panel_criteria WHERE run_id=:r AND {_review_sql("review_name")}=:review
            ORDER BY project_type, criterion_id, (review_name=:review) DESC, review_name"""
    return _read_run_df(sql, review_name)


def _expand_criteria_scores(df: pd.DataFrame) -> pd.DataFrame:
    """Expand JSON rubric scores without pandas inferring a numeric-only dtype.

    A criterion can contain both numeric marks and the literal absence marker
    "AB". Construct the complete score columns with object dtype before adding
    them to the result. This keeps numeric values numeric for Excel exports,
    preserves AB, and works with strict pandas dtype assignment rules.
    """
    if "criteria_scores" not in df.columns:
        return df

    records = []
    for raw in df["criteria_scores"]:
        if isinstance(raw, str):
            try:
                raw = json.loads(raw)
            except (ValueError, TypeError):
                raw = {}
        records.append(raw if isinstance(raw, dict) else {})

    result = df.drop(columns=["criteria_scores"]).copy()
    if not records:
        return result

    # Use object-typed columns from the outset, not .at assignments into a
    # column that pandas may have inferred as float64 on an earlier row.
    expanded = pd.DataFrame(records, index=df.index, dtype=object)

    # Preserve the previous row-level behavior for the rare case of a rubric
    # name matching an existing metadata column; missing keys do not overwrite
    # metadata. Normal rubric columns are joined in a single operation.
    overlap = [key for key in expanded.columns if key in result.columns]
    for key in overlap:
        original = result[key].tolist()
        result[key] = pd.Series(
            [scores[key] if key in scores else value
             for scores, value in zip(records, original)],
            index=df.index,
            dtype=object,
        )
    return pd.concat([result, expanded.drop(columns=overlap)], axis=1)


def read_marks(is_guide: bool = False, review_name: str | None = None,
               reg_nos: tuple[str, ...] | None = None) -> pd.DataFrame:
    if is_guide:
        sql = """SELECT guide_erp AS \"Guide_ERP\", panel_no AS \"Panel_No\", reg_no AS \"Reg_No\",
            student_name AS \"Student_Name\", project_type AS \"Project_Type\", status AS \"Status\",
            total_marks AS \"Total_Marks\", remarks AS \"Remarks\", entered_by AS \"Updated_By\",
            updated_at AS \"Updated_At\", criteria_scores FROM public.guide_mark_details WHERE run_id=:r ORDER BY reg_no"""
        params = {}
    else:
        sql = f"""SELECT DISTINCT ON (reg_no) panel_no AS \"Panel_No\", reg_no AS \"Reg_No\", student_name AS \"Student_Name\",
            project_type AS \"Project_Type\", status AS \"Status\", total_marks AS \"Total_Marks\",
            remarks AS \"Remarks\", entered_by AS \"Updated_By\", updated_at AS \"Updated_At\",
            criteria_scores FROM public.panel_mark_details WHERE run_id=:r AND {_review_sql("review_name")}=:review ORDER BY reg_no, updated_at DESC NULLS LAST, (review_name=:review) DESC"""
        params = {}
    if reg_nos is not None:
        sql = sql.replace(" ORDER BY reg_no", " AND reg_no = ANY(CAST(:regs AS text[])) ORDER BY reg_no")
        params["regs"] = list(dict.fromkeys(norm_reg_no(reg) for reg in reg_nos))
    return _expand_criteria_scores(_read_run_df(sql, review_name, params))


def read_review_comments(review_names: tuple[str, ...], reg_nos: tuple[str, ...]) -> pd.DataFrame:
    """Read saved remarks for only the requested reviews and assigned students.

    No stale roster-scoped marks cache and no marks/rubric data in this query.
    Resolve all requested review runs in one query; never create a run just
    because a guide looked at a review that hasn't started yet.
    """
    reviews = list(dict.fromkeys(canonical_review_name(name) for name in review_names))
    regs = list(dict.fromkeys(norm_reg_no(reg) for reg in reg_nos if norm_reg_no(reg)))
    if not reviews or not regs:
        return pd.DataFrame(columns=["Review", "Reg_No", "Status", "Remarks"])
    _compat_ensure_schema()
    sql = f"""WITH requested AS (
        SELECT UNNEST(CAST(:reviews AS text[])) AS review
    ), settings AS (
        SELECT NULLIF(BTRIM((SELECT value FROM public.app_settings WHERE key='ACTIVE_RUN_ID')), '') AS pinned_run,
               (SELECT run_id FROM public.students ORDER BY updated_at DESC LIMIT 1) AS fallback_run
    ), resolved AS (
        SELECT requested.review, COALESCE(settings.pinned_run,
            (SELECT rr.run_id FROM public.review_runs rr WHERE {_review_sql("rr.review_cycle")}=requested.review
                ORDER BY rr.created_at DESC LIMIT 1),
            settings.fallback_run, requested.review) AS run_id
        FROM requested CROSS JOIN settings
    )
    SELECT DISTINCT ON (resolved.review, m.reg_no)
        resolved.review AS "Review", m.reg_no AS "Reg_No",
        m.status AS "Status", m.remarks AS "Remarks"
    FROM resolved JOIN public.panel_mark_details m
        ON m.run_id=resolved.run_id AND {_review_sql("m.review_name")}=resolved.review
    WHERE m.reg_no=ANY(CAST(:regs AS text[]))
    ORDER BY resolved.review, m.reg_no, m.updated_at DESC NULLS LAST, (m.review_name=resolved.review) DESC"""
    with get_engine().connect() as conn:
        return pd.read_sql(text(sql), conn, params={"reviews": reviews, "regs": regs})


def read_submitted_panels(review_name: str | None = None) -> pd.DataFrame:
    return _read_run_df(f"""SELECT DISTINCT ON (panel_no) panel_no AS "Panel_No", submitted_by AS "Submitted_By",
        submitted_at AS "Submitted_At" FROM public.panel_submissions
        WHERE run_id=:r AND {_review_sql("review_name")}=:review
        ORDER BY panel_no, submitted_at DESC NULLS LAST, (review_name=:review) DESC""", review_name)


def read_submitted_guides() -> pd.DataFrame:
    return _read_run_df("""SELECT guide_erp AS "Guide_ERP", guide_name AS "Guide_Name",
        guide_email AS "Guide_Email", submitted_at AS "Submitted_At"
        FROM public.guide_submissions WHERE run_id=:r ORDER BY guide_erp""")


def append_audit(action: str, actor: str = "", panel_no: str = "", reg_no: str = "", details: str = "") -> None:
    log_audit(actor=actor, action=action, panel_no=panel_no, reg_no=reg_no, details=details,
              run_id=_compat_run_id())


def read_audit_log(limit: int | None = None) -> pd.DataFrame:
    _compat_ensure_schema()
    sql = """SELECT id, timestamp, event_type, actor, panel_no, reg_no,
        details, run_id, target_id, action, created_at FROM public.audit_log ORDER BY id DESC"""
    params = {}
    if limit is not None:
        sql += " LIMIT :limit"
        params["limit"] = max(1, int(limit))
    with get_engine().connect() as conn:
        return pd.read_sql(text(sql), conn, params=params)


def _set_evaluation_switch(key,value,actor,action,details=None):
    with get_engine().begin() as conn:
        _lock_roster(conn,exclusive=True)
        conn.execute(text("""INSERT INTO public.app_settings(key,value,updated_at) VALUES(:k,:v,NOW())
            ON CONFLICT(key) DO UPDATE SET value=EXCLUDED.value,updated_at=NOW()"""),{"k":key,"v":value})
        _audit_in_transaction(conn,actor,action,details=details)


def _lock_roster(conn, *, exclusive=False):
    """Serialize roster changes against evaluation writes, without blocking
    unrelated panel/guide mark writers from each other."""
    fn = "pg_advisory_xact_lock" if exclusive else "pg_advisory_xact_lock_shared"
    conn.execute(text(f"SELECT {fn}(728314,1)"))


def norm_panel_id(value):
    panel=re.sub(r"\.0+$","",str(value or "").strip().upper())
    panel=re.sub(r"[^A-Z0-9]","",panel)
    panel=re.sub(r"^PANEL","",panel)
    panel=re.sub(r"^P(?=\d)","",panel)
    return panel.lstrip("0") or "0"


def _panel_sql(column):
    # Match the UI's canonical panel IDs even for legacy P01/Panel01 records.
    return (f"COALESCE(NULLIF(LTRIM(REGEXP_REPLACE(REGEXP_REPLACE("
            f"REGEXP_REPLACE(REGEXP_REPLACE(UPPER(BTRIM({column})), '[.]0+$', ''), "
            f"'[^A-Z0-9]', '', 'g'), '^PANEL', ''), '^P(?=[0-9])', ''), '0'), ''), '0')")


def _lock_mark_scope(conn, run_id, review, identifier, *, is_guide):
    key = f"{run_id}:guide:{identifier}" if is_guide else f"{run_id}:panel:{review}:{identifier}"
    conn.execute(text("SELECT pg_advisory_xact_lock(728315,hashtext(:scope))"), {"scope": key})


def _audit_in_transaction(conn, actor, action, run_id="", reg="", panel="", target="", details=None):
    conn.execute(text("""INSERT INTO public.audit_log(event_type,actor,panel_no,reg_no,details,run_id,target_id,action)
        VALUES(:action,:actor,:panel,:reg,CAST(:details AS jsonb),:r,:target,:action)"""),
        {"action": action, "actor": actor, "panel": panel, "reg": reg, "details": json.dumps(details or {}),
         "r": run_id, "target": target})


def _canonical_project_type(value):
    raw=str(value or "").strip()
    norm=re.sub(r"[^a-z]","",raw.lower())
    if norm=="all":
        return "ALL"
    if any(token in norm for token in ("offcampus","internship","offsite")):
        return "Off-Campus Internship"
    if not raw or raw.lower()=="nan" or any(token in norm for token in ("inhouse","internal")):
        return "In-House"
    return raw


def _validate_final_submission(conn, run_id, review, identifier, *, is_guide):
    """Recheck the latest marks, remarks, type-specific rubric and roster."""
    import math
    params={"r":run_id,"v":review,"id":identifier}
    if is_guide:
        roster = """SELECT s.reg_no,s.project_type FROM public.students s
            LEFT JOIN public.guide_selections a
                ON a.student_reg_no=UPPER(REGEXP_REPLACE(s.reg_no,'[[:space:]]+','','g'))
            JOIN public.guides g ON g.guide_erp=COALESCE(a.guide_erp,s.guide_erp) AND g.is_active=TRUE
            WHERE s.run_id=:r AND COALESCE(a.guide_erp,s.guide_erp)=:id"""
        marks = """SELECT reg_no,status,total_marks,remarks FROM public.guide_mark_details WHERE run_id=:r"""
        rubric = "SELECT project_type,max_marks FROM public.guide_criteria WHERE run_id=:r"
    else:
        roster = f"SELECT reg_no,project_type FROM public.students WHERE run_id=:r AND {_panel_sql('panel_no')}=:id"
        marks = f"""SELECT DISTINCT ON(reg_no) reg_no,status,total_marks,remarks,panel_no
            FROM public.panel_mark_details WHERE run_id=:r AND {_review_sql('review_name')}=:v
            ORDER BY reg_no,updated_at DESC NULLS LAST,(review_name=:v) DESC"""
        rubric = f"""SELECT DISTINCT ON(project_type,criterion_id) project_type,max_marks
            FROM public.panel_criteria WHERE run_id=:r AND {_review_sql('review_name')}=:v
            ORDER BY project_type,criterion_id,(review_name=:v) DESC,review_name"""
    join = "m.reg_no=r.reg_no" if is_guide else f"m.reg_no=r.reg_no AND {_panel_sql('m.panel_no')}=:id"
    rows=conn.execute(text(f"""WITH roster AS ({roster}), saved AS ({marks})
        SELECT r.reg_no,r.project_type,m.status,m.total_marks,m.remarks FROM roster r LEFT JOIN saved m ON {join}"""),
        params).mappings().all()
    if not rows:
        raise ValueError("Cannot finalize: no scheduled students in the current roster.")
    criteria=conn.execute(text(rubric),params).mappings().all()
    if not criteria:
        raise ValueError("Cannot finalize: evaluation criteria are missing.")
    limits={}
    for item in criteria:
        ptype=_canonical_project_type(item["project_type"])
        limits[ptype]=limits.get(ptype,0.0)+float(item["max_marks"])
    fallback=sum(limits.values())
    invalid=0
    for row in rows:
        status=str(row["status"] or "").strip().upper()
        remarks=str(row["remarks"] or "").strip()
        maximum=limits.get(_canonical_project_type(row["project_type"]),limits.get("ALL",fallback))
        if status=="AB":
            valid=bool(remarks) and str(row["total_marks"]).strip().upper()=="AB"
        elif status=="PRESENT":
            try:
                total=float(row["total_marks"])
                valid=bool(remarks) and math.isfinite(total) and 0<=total<=maximum+1e-6
            except (TypeError,ValueError):
                valid=False
        else:
            valid=False
        invalid+=not valid
    if invalid:
        raise ValueError(f"Cannot finalize: {invalid} of {len(rows)} scheduled students have missing or invalid saved marks.")



def submit_panel(panel_no: str, actor: str, review_name: str | None = None) -> None:
    _compat_ensure_schema()
    panel = norm_panel_id(panel_no)
    with get_engine().begin() as conn:
        _lock_roster(conn)
        review,run_id,active,_ = _resolve_compat_context(conn,review_name)
        if review!=active:
            raise ValueError("Active review changed. Sign in again.")
        _lock_mark_scope(conn,run_id,review,panel,is_guide=False)
        _validate_final_submission(conn,run_id,review,panel,is_guide=False)
        conn.execute(text("""INSERT INTO public.panel_submissions(run_id,review_name,panel_no,submitted_by)
            VALUES(:r,:v,:p,:a) ON CONFLICT(run_id,review_name,panel_no) DO UPDATE
            SET submitted_by=EXCLUDED.submitted_by, submitted_at=NOW()"""),
            {"r":run_id,"v":review,"p":panel,"a":actor})
        _audit_in_transaction(conn,actor,"PANEL_SUBMITTED",run_id,panel=panel)


def submit_guide(guide_erp: str, guide_name: str = "", guide_email: str = "") -> None:
    _compat_ensure_schema()
    _ensure_approved_mapping_schema()
    with get_engine().begin() as conn:
        erp = resolve_guide_erp(conn, guide_erp)
        _lock_roster(conn)
        review,run_id,_,enabled = _resolve_compat_context(conn)
        if not enabled:
            raise ValueError("Guide Mark Entry is currently closed.")
        _lock_mark_scope(conn,run_id,review,erp,is_guide=True)
        _validate_final_submission(conn,run_id,review,erp,is_guide=True)
        conn.execute(text("""INSERT INTO public.guide_submissions(run_id,guide_erp,guide_name,guide_email)
            VALUES(:r,:e,:n,:m) ON CONFLICT(run_id,guide_erp) DO UPDATE SET
            guide_name=EXCLUDED.guide_name,guide_email=EXCLUDED.guide_email,submitted_at=NOW()"""),
            {"r":run_id,"e":erp,"n":guide_name,"m":guide_email})
        _audit_in_transaction(conn,guide_email or erp,"GUIDE_SUBMITTED",run_id,target=erp)


def unlock_panel(panel_no: str, review_name: str | None = None) -> None:
    _compat_ensure_schema(); review = canonical_review_name(review_name) if review_name else get_active_review(); run_id = _compat_run_id(review)
    with get_engine().begin() as conn:
        _lock_roster(conn,exclusive=True)
        conn.execute(text(f"DELETE FROM public.panel_submissions WHERE run_id=:r AND {_review_sql('review_name')}=:v AND panel_no=:p"),
                     {"r": run_id, "v": review, "p": str(panel_no).strip().upper()})
    log_audit(actor="admin", action="UNLOCK_PANEL", run_id=run_id, panel_no=panel_no)


def unlock_guide(guide_erp: str) -> None:
    _compat_ensure_schema(); run_id = _compat_run_id()
    with get_engine().begin() as conn:
        erp = resolve_guide_erp(conn, guide_erp)
        _lock_roster(conn,exclusive=True)
        conn.execute(text("DELETE FROM public.guide_submissions WHERE run_id=:r AND guide_erp=:e"), {"r": run_id, "e": erp})
    log_audit(actor="admin", action="UNLOCK_GUIDE", run_id=run_id, target_id=erp)


def clear_all_marks_and_locks(review_name: str | None = None) -> None:
    _compat_ensure_schema(); run_id = _compat_run_id(review_name)
    with get_engine().begin() as conn:
        _lock_roster(conn,exclusive=True)
        if review_name:
            conn.execute(text(f"DELETE FROM public.panel_mark_details WHERE run_id=:r AND {_review_sql('review_name')}=:v"), {"r": run_id, "v": canonical_review_name(review_name)})
            conn.execute(text(f"DELETE FROM public.panel_submissions WHERE run_id=:r AND {_review_sql('review_name')}=:v"), {"r": run_id, "v": canonical_review_name(review_name)})
            conn.execute(text("DELETE FROM public.panel_marks WHERE run_id=:r"), {"r": run_id})
        else:
            for table in ("panel_mark_details", "guide_mark_details", "panel_submissions", "guide_submissions", "panel_marks", "guide_marks"):
                conn.execute(text(f"DELETE FROM public.{table} WHERE run_id=:r"), {"r": run_id})


def replace_table_df(table_name: str, df: pd.DataFrame, review_name: str | None = None,
                     *, _conn=None, _run_id=None) -> int:
    """Replace one active-run dataset using batched PostgreSQL inserts.

    The previous implementation issued one SQL INSERT per DataFrame row. On
    Streamlit Cloud this creates many database round trips to Supabase. This
    version keeps the same delete/replace semantics but uses executemany so
    each table is uploaded in a batch within one transaction.
    """
    if _conn is None:
        _compat_ensure_schema()
        with get_engine().begin() as conn:
            _lock_roster(conn,exclusive=True)
            review,run_id,active,_ = _resolve_compat_context(conn,review_name)
            if review!=active:
                raise ValueError("Active review changed. Parse the files again.")
            return replace_table_df(table_name,df,review,_conn=conn,_run_id=run_id)
    table = str(table_name).strip().lower()
    run_id = _run_id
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
        guide_keys = existing_guide_erp_keys(_conn)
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
                "guide": resolve_erp_key(row.get("Guide_ERP", row.get("guide_erp", "")), guide_keys),
            })
        delete_sql = "DELETE FROM public.students WHERE run_id=:r"
        insert_sql = text("""INSERT INTO public.students
            (run_id,reg_no,student_name,programme,project_type,project_title,panel_no,guide_erp,updated_at)
            VALUES(:r,:reg,:name,:prog,:ptype,:title,:panel,:guide,NOW())""")

    elif table in {"panel_criteria", "guide_criteria"}:
        review = canonical_review_name(review_name) if review_name else get_active_review()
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
            delete_sql = f"DELETE FROM public.panel_criteria WHERE run_id=:r AND {_review_sql('review_name')}=:v"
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

    if not rows:
        raise ValueError(f"No valid rows supplied for {table}; existing data was not deleted.")
    params=delete_params if table in {"panel_criteria","guide_criteria"} else {"r":run_id}
    _conn.execute(text(delete_sql),params)
    _conn.execute(insert_sql,rows)
    return len(rows)


def replace_evaluation_upload(preview, actor, review_name, expected_run_id=None):
    """One transaction for all parsed tables and their audit entry."""
    _compat_ensure_schema()
    with get_engine().begin() as conn:
        _lock_roster(conn,exclusive=True)
        review,run_id,active,_ = _resolve_compat_context(conn,review_name)
        if review!=active or (expected_run_id is not None and expected_run_id!=run_id):
            raise ValueError("Active review or run changed. Parse files again.")
        for table,key in (("panels","panels_df"),("students","students_df"),
                          ("panel_criteria","panel_criteria_df"),("guide_criteria","guide_criteria_df")):
            frame=preview.get(key)
            if frame is not None:
                replace_table_df(table,frame,review,_conn=conn,_run_id=run_id)
        _audit_in_transaction(conn,actor,"MASTER_DATA_UPLOADED",run_id,details={"review":review})


def _compat_upsert_mark(record: dict, scores: dict, is_guide: bool,
                        review_name: str | None = None, *, enforce_live_guard: bool = False) -> None:
    """Commit criterion marks and their audit event together.

    One context lookup and one SQL statement in one transaction replace
    repeated setting lookups plus a second independent audit transaction.
    """
    _compat_ensure_schema()
    reg = norm_reg_no(record.get("Reg_No", ""))
    status = "AB" if str(record.get("Status", "PRESENT")).upper() == "AB" else "PRESENT"
    total = "AB" if status == "AB" else str(record.get("Total_Marks", 0))
    panel = norm_panel_id(record.get("Panel_No", ""))
    actor = str(record.get("Updated_By", "user"))
    action = "UPSERT_GUIDE_MARK" if is_guide else "UPSERT_PANEL_MARK"
    common = {"reg": reg, "panel": panel, "name": str(record.get("Student_Name", "")),
              "ptype": str(record.get("Project_Type", "")), "status": status, "total": total,
              "remarks": str(record.get("Remarks", "")), "by": str(record.get("Updated_By", record.get("Entered_By", ""))),
              "scores": json.dumps(scores or {}), "actor": actor, "action": action,
              "audit_panel": str(record.get("Panel_No", "")), "guard": enforce_live_guard}

    if is_guide:
        _ensure_approved_mapping_schema()
        common["erp"] = erp_text(record.get("Guide_ERP", ""))
        upsert = f"""INSERT INTO public.guide_mark_details(run_id,guide_erp,reg_no,panel_no,student_name,project_type,status,total_marks,remarks,entered_by,criteria_scores,updated_at)
            SELECT :r,:erp,:reg,:panel,:name,:ptype,:status,:total,:remarks,:by,CAST(:scores AS jsonb),NOW()
            WHERE NOT :guard OR NOT EXISTS (
                SELECT 1 FROM public.guide_submissions WHERE run_id=:r AND guide_erp=:erp)
            AND EXISTS (SELECT 1 FROM public.students s
                LEFT JOIN public.guide_selections a ON a.student_reg_no=UPPER(REGEXP_REPLACE(s.reg_no,'[[:space:]]+','','g'))
                JOIN public.guides g ON g.guide_erp=COALESCE(a.guide_erp,s.guide_erp) AND g.is_active=TRUE
                WHERE s.run_id=:r AND s.reg_no=:reg AND {_panel_sql("s.panel_no")}=:panel
                    AND COALESCE(a.guide_erp,s.guide_erp)=:erp)
            ON CONFLICT(run_id,reg_no) DO UPDATE SET guide_erp=EXCLUDED.guide_erp,panel_no=EXCLUDED.panel_no,
            student_name=EXCLUDED.student_name,project_type=EXCLUDED.project_type,status=EXCLUDED.status,total_marks=EXCLUDED.total_marks,
            remarks=EXCLUDED.remarks,entered_by=EXCLUDED.entered_by,criteria_scores=EXCLUDED.criteria_scores,updated_at=NOW()
            RETURNING run_id, reg_no"""
    else:
        upsert = f"""INSERT INTO public.panel_mark_details(run_id,review_name,panel_no,reg_no,student_name,project_type,status,total_marks,remarks,entered_by,criteria_scores,updated_at)
            SELECT :r,:review,:panel,:reg,:name,:ptype,:status,:total,:remarks,:by,CAST(:scores AS jsonb),NOW()
            WHERE NOT :guard OR NOT EXISTS (
                SELECT 1 FROM public.panel_submissions WHERE run_id=:r AND {_review_sql("review_name")}=:review AND {_panel_sql("panel_no")}=:panel)
            AND EXISTS (SELECT 1 FROM public.students s WHERE s.run_id=:r AND s.reg_no=:reg AND {_panel_sql("s.panel_no")}=:panel)
            ON CONFLICT(run_id,review_name,reg_no) DO UPDATE SET panel_no=EXCLUDED.panel_no,student_name=EXCLUDED.student_name,
            project_type=EXCLUDED.project_type,status=EXCLUDED.status,total_marks=EXCLUDED.total_marks,
            remarks=EXCLUDED.remarks,entered_by=EXCLUDED.entered_by,criteria_scores=EXCLUDED.criteria_scores,updated_at=NOW()
            RETURNING run_id, reg_no"""

    # A mark that fails its lock check yields no rows, so no success audit
    # is created. Conversely, if the audit insert fails, the mark rolls back.
    sql = "WITH saved AS (" + upsert + """)
        INSERT INTO public.audit_log(event_type,actor,panel_no,reg_no,details,run_id,target_id,action)
        SELECT :action,:actor,:audit_panel,reg_no,CAST('{}' AS jsonb),run_id,'',:action
        FROM saved RETURNING 1"""
    with get_engine().begin() as conn:
        _lock_roster(conn)
        review, run_id, active_review, guide_enabled = _resolve_compat_context(conn, review_name)
        if enforce_live_guard:
            if is_guide and not guide_enabled:
                raise ValueError("Guide Mark Entry is currently closed.")
            if not is_guide and review != active_review:
                raise ValueError("The active review has changed. Please verify your panel login again.")
        if is_guide:
            common["erp"] = resolve_guide_erp(conn, common["erp"])
        _lock_mark_scope(conn,run_id,review,common["erp"] if is_guide else panel,is_guide=is_guide)
        common.update(r=run_id, review=review)
        saved = conn.execute(text(sql), common).scalar_one_or_none()
        if saved is None:
            raise ValueError("Marks are locked or the student assignment changed. Refresh and contact the administrator if needed.")



# Preserve the newer API signatures before defining compatibility wrappers.
_original_upsert_panel_mark = upsert_panel_mark
_original_upsert_guide_mark = upsert_guide_mark


def upsert_panel_mark(*args, **kwargs):
    if args and isinstance(args[0], dict):
        record = args[0]; scores = args[1] if len(args) > 1 else {}
        _compat_upsert_mark(record, scores, False, kwargs.get("review_name"), enforce_live_guard=kwargs.get("enforce_live_guard", False)); return
    return _original_upsert_panel_mark(*args, **kwargs)


def upsert_guide_mark(*args, **kwargs):
    if args and isinstance(args[0], dict):
        record = args[0]; scores = args[1] if len(args) > 1 else {}
        _compat_upsert_mark(record, scores, True, enforce_live_guard=kwargs.get("enforce_live_guard", False)); return
    return _original_upsert_guide_mark(*args, **kwargs)


_original_read_consolidated_summary = read_consolidated_summary
def read_consolidated_summary(run_id: str | None = None) -> pd.DataFrame:
    """Current guide assignment plus historical marks, without rewriting either."""
    _compat_ensure_schema()
    _ensure_approved_mapping_schema()
    with get_engine().begin() as conn:
        rid = run_id or _resolve_compat_context(conn)[1]
        roster = pd.read_sql(text(CURRENT_STUDENT_ROSTER_SQL), conn, params={"r": rid})
        students = roster[["Reg_No", "Student_Name", "Programme", "Panel_No", "Guide_ERP", "Guide_Name"]].copy()
        panel = pd.read_sql(text("""SELECT review_name, reg_no, status, total_marks, remarks, updated_at
            FROM public.panel_mark_details WHERE run_id=:r"""), conn, params={"r": rid})
        guide = pd.read_sql(text("""SELECT reg_no, guide_erp, status, total_marks, remarks
            FROM public.guide_mark_details WHERE run_id=:r"""), conn, params={"r": rid})
    if students.empty:
        return students
    if not panel.empty:
        panel["review_name"] = panel["review_name"].astype(str).map(lambda v: _REVIEW_ALIASES.get(v.strip().lower(), v))
        if "updated_at" in panel.columns:
            panel = panel.sort_values("updated_at", ascending=False, na_position="last")
        panel = panel.drop_duplicates(["review_name", "reg_no"], keep="first")
        panel["total_marks"] = panel["total_marks"].astype(str)
        for review in ("Review-1", "Review-2", "Final"):
            part = panel[panel["review_name"] == review][["reg_no", "total_marks", "status", "remarks"]].copy()
            part = part.rename(columns={"total_marks": f"{review}_Total_Marks", "status": f"{review}_Status", "remarks": f"{review}_Remarks"})
            students = students.merge(part, left_on="Reg_No", right_on="reg_no", how="left").drop(columns=["reg_no"])
    if not guide.empty:
        guide = guide.rename(columns={"reg_no": "Reg_No", "guide_erp": "Guide_Marks_Recorded_ERP",
                                      "total_marks": "Guide_Total_Marks", "status": "Guide_Status", "remarks": "Guide_Remarks"})
        students = students.merge(guide, on="Reg_No", how="left")
    return students
