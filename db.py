"""VIT SCORE DB-First Data Layer (db.py).

Full drop-in database layer for PostgreSQL / Supabase (SQLAlchemy + psycopg2),
supporting:
- DB-first review runs & SHA-256 PDF hash binding
- Staging intake & validation (blocks LEFT/WITHDRAWN like 25BCA0005 unless overridden)
- Guides, panels, and students roster queries + scoped upserts
- OTP-authenticated panel/guide mark upserts, locks, audit logging, and consolidated views
"""

from __future__ import annotations

import hashlib
import os
import re
from contextlib import contextmanager
from datetime import datetime, timezone
from typing import Any, Iterable

import pandas as pd
from sqlalchemy import create_engine, text
from sqlalchemy.engine import Engine
from sqlalchemy.pool import NullPool

REG_NO_PATTERN = re.compile(r"^\d{2}[A-Z]{3}\d{4}$")
ALLOWED_PROGRAMMES = {"BCA", "MCA", "BSC", "MSC", "BTECH", "MTECH"}
BLOCKED_STATUSES = {"LEFT", "WITHDRAWN", "GRADUATED", "TRANSFERRED", "INACTIVE"}

_ENGINE: Engine | None = None


def norm_reg_no(raw: Any) -> str:
    return re.sub(r"[^A-Z0-9]", "", str(raw or "").strip().upper())


def norm_erp(raw: Any) -> str:
    cleaned = re.sub(r"[^A-Z0-9]", "", str(raw or "").strip().upper())
    return cleaned.lstrip("0") or cleaned


def sha256_bytes(data: bytes) -> str:
    return hashlib.sha256(data).hexdigest()


def get_database_url() -> str:
    url = os.getenv("DATABASE_URL", "").strip()
    if not url:
        raise RuntimeError("DATABASE_URL environment variable is not set.")
    if url.startswith("postgres://"):
        url = "postgresql://" + url[len("postgres://") :]
    return url


def get_engine() -> Engine:
    global _ENGINE
    if _ENGINE is None:
        _ENGINE = create_engine(
            get_database_url(),
            poolclass=NullPool,
            future=True,
        )
    return _ENGINE


@contextmanager
def db_transaction():
    engine = get_engine()
    with engine.begin() as conn:
        yield conn


def ensure_schema() -> None:
    ddl = """
    CREATE TABLE IF NOT EXISTS review_runs (
        run_id TEXT PRIMARY KEY,
        review_cycle TEXT NOT NULL,
        source_pdf_hash TEXT,
        pdf_filename TEXT,
        status TEXT NOT NULL DEFAULT 'DRAFT',
        created_at TIMESTAMPTZ NOT NULL DEFAULT NOW(),
        locked_at TIMESTAMPTZ
    );

    CREATE TABLE IF NOT EXISTS guides (
        guide_erp TEXT PRIMARY KEY,
        guide_name TEXT NOT NULL,
        guide_email TEXT,
        is_active BOOLEAN NOT NULL DEFAULT TRUE,
        updated_at TIMESTAMPTZ NOT NULL DEFAULT NOW()
    );

    CREATE TABLE IF NOT EXISTS panels (
        run_id TEXT NOT NULL REFERENCES review_runs(run_id) ON DELETE CASCADE,
        panel_no TEXT NOT NULL,
        incharge_name TEXT,
        incharge_username TEXT,
        venue TEXT,
        slot TEXT,
        PRIMARY KEY (run_id, panel_no)
    );

    CREATE TABLE IF NOT EXISTS students (
        run_id TEXT NOT NULL REFERENCES review_runs(run_id) ON DELETE CASCADE,
        reg_no TEXT NOT NULL,
        student_name TEXT NOT NULL,
        programme TEXT NOT NULL,
        project_type TEXT,
        project_title TEXT,
        panel_no TEXT,
        guide_erp TEXT REFERENCES guides(guide_erp),
        guide_name TEXT,
        enrollment_status TEXT NOT NULL DEFAULT 'ACTIVE',
        eligibility_override BOOLEAN NOT NULL DEFAULT FALSE,
        override_reason TEXT,
        updated_at TIMESTAMPTZ NOT NULL DEFAULT NOW(),
        PRIMARY KEY (run_id, reg_no)
    );

    CREATE TABLE IF NOT EXISTS student_intake_staging (
        id BIGSERIAL PRIMARY KEY,
        run_id TEXT NOT NULL REFERENCES review_runs(run_id) ON DELETE CASCADE,
        submitted_by_reg_no TEXT,
        reg_no TEXT NOT NULL,
        student_name TEXT NOT NULL,
        programme TEXT NOT NULL,
        project_type TEXT,
        project_title TEXT,
        panel_no TEXT,
        guide_erp TEXT,
        guide_name TEXT,
        guide_email TEXT,
        enrollment_status TEXT NOT NULL DEFAULT 'ACTIVE',
        validation_status TEXT NOT NULL DEFAULT 'PENDING',
        validation_notes TEXT,
        reviewed_by TEXT,
        reviewed_at TIMESTAMPTZ,
        created_at TIMESTAMPTZ NOT NULL DEFAULT NOW()
    );

    CREATE TABLE IF NOT EXISTS panel_marks (
        run_id TEXT NOT NULL REFERENCES review_runs(run_id) ON DELETE CASCADE,
        panel_no TEXT NOT NULL,
        reg_no TEXT NOT NULL,
        status TEXT NOT NULL DEFAULT 'PRESENT',
        total_marks NUMERIC(6, 2),
        remarks TEXT,
        locked BOOLEAN NOT NULL DEFAULT FALSE,
        updated_by TEXT,
        updated_at TIMESTAMPTZ NOT NULL DEFAULT NOW(),
        PRIMARY KEY (run_id, panel_no, reg_no)
    );

    CREATE TABLE IF NOT EXISTS guide_marks (
        run_id TEXT NOT NULL REFERENCES review_runs(run_id) ON DELETE CASCADE,
        guide_erp TEXT NOT NULL REFERENCES guides(guide_erp),
        reg_no TEXT NOT NULL,
        status TEXT NOT NULL DEFAULT 'PRESENT',
        total_marks NUMERIC(6, 2),
        remarks TEXT,
        locked BOOLEAN NOT NULL DEFAULT FALSE,
        updated_by TEXT,
        updated_at TIMESTAMPTZ NOT NULL DEFAULT NOW(),
        PRIMARY KEY (run_id, guide_erp, reg_no)
    );

    CREATE TABLE IF NOT EXISTS portal_settings (
        key TEXT PRIMARY KEY,
        value TEXT NOT NULL,
        updated_at TIMESTAMPTZ NOT NULL DEFAULT NOW()
    );

    CREATE TABLE IF NOT EXISTS audit_log (
        id BIGSERIAL PRIMARY KEY,
        run_id TEXT,
        actor TEXT NOT NULL,
        action TEXT NOT NULL,
        target_id TEXT,
        details JSONB,
        created_at TIMESTAMPTZ NOT NULL DEFAULT NOW()
    );
    """
    with db_transaction() as conn:
        for stmt in [s.strip() for s in ddl.split(";") if s.strip()]:
            conn.execute(text(stmt))


def log_audit(
    actor: str,
    action: str,
    target_id: str | None = None,
    run_id: str | None = None,
    details: dict[str, Any] | None = None,
) -> None:
    import json

    with db_transaction() as conn:
        conn.execute(
            text(
                """
                INSERT INTO audit_log (run_id, actor, action, target_id, details)
                VALUES (:run_id, :actor, :action, :target_id, CAST(:details AS JSONB))
                """
            ),
            {
                "run_id": run_id,
                "actor": actor,
                "action": action,
                "target_id": target_id,
                "details": json.dumps(details or {}),
            },
        )


def get_setting(key: str, default: str = "") -> str:
    with get_engine().connect() as conn:
        row = conn.execute(
            text("SELECT value FROM portal_settings WHERE key = :k"),
            {"k": key},
        ).fetchone()
    return str(row[0]) if row else default


def set_setting(key: str, value: str, actor: str = "admin") -> None:
    with db_transaction() as conn:
        conn.execute(
            text(
                """
                INSERT INTO portal_settings (key, value, updated_at)
                VALUES (:k, :v, NOW())
                ON CONFLICT (key) DO UPDATE
                SET value = EXCLUDED.value, updated_at = NOW()
                """
            ),
            {"k": key, "v": str(value)},
        )
    log_audit(actor=actor, action="SET_SETTING", target_id=key, details={"value": str(value)})


def ensure_review_run(run_id: str, review_cycle: str, actor: str = "admin") -> None:
    with db_transaction() as conn:
        conn.execute(
            text(
                """
                INSERT INTO review_runs (run_id, review_cycle, status)
                VALUES (:run_id, :review_cycle, 'DRAFT')
                ON CONFLICT (run_id) DO NOTHING
                """
            ),
            {"run_id": run_id, "review_cycle": review_cycle},
        )
    log_audit(actor=actor, action="ENSURE_RUN", target_id=run_id, run_id=run_id, details={"review_cycle": review_cycle})


def bind_run_pdf_hash(run_id: str, pdf_bytes: bytes, filename: str, actor: str = "admin") -> str:
    digest = sha256_bytes(pdf_bytes)
    with db_transaction() as conn:
        conn.execute(
            text(
                """
                UPDATE review_runs
                SET source_pdf_hash = :digest, pdf_filename = :filename
                WHERE run_id = :run_id
                """
            ),
            {"run_id": run_id, "digest": digest, "filename": filename},
        )
    log_audit(
        actor=actor,
        action="BIND_PDF_HASH",
        target_id=filename,
        run_id=run_id,
        details={"sha256": digest},
    )
    return digest


def get_run_pdf_hash(run_id: str) -> str | None:
    with get_engine().connect() as conn:
        row = conn.execute(
            text("SELECT source_pdf_hash FROM review_runs WHERE run_id = :run_id"),
            {"run_id": run_id},
        ).fetchone()
    return str(row[0]) if row and row[0] else None


def verify_pdf_hash(run_id: str, pdf_bytes: bytes) -> tuple[bool, str]:
    expected = get_run_pdf_hash(run_id)
    actual = sha256_bytes(pdf_bytes)
    if not expected:
        return False, f"No bound PDF hash for run {run_id} (actual={actual[:12]}...)."
    if actual != expected.strip().lower():
        return False, "Uploaded PDF does not match the scheduler-generated PDF bound to this run."
    return True, "PDF SHA-256 verified."


def upsert_guides_df(df: pd.DataFrame, actor: str = "admin") -> int:
    if df is None or df.empty:
        return 0
    rows = []
    for _, r in df.iterrows():
        erp = norm_erp(r.get("Guide_ERP", r.get("guide_erp", "")))
        name = str(r.get("Guide_Name", r.get("guide_name", "")) or "").strip()
        email = str(r.get("Guide_Email", r.get("guide_email", "")) or "").strip().lower() or None
        is_active = bool(r.get("is_active", True))
        if not erp or not name:
            continue
        rows.append({"guide_erp": erp, "guide_name": name, "guide_email": email, "is_active": is_active})
    if not rows:
        return 0
    with db_transaction() as conn:
        conn.execute(
            text(
                """
                INSERT INTO guides (guide_erp, guide_name, guide_email, is_active, updated_at)
                VALUES (:guide_erp, :guide_name, :guide_email, :is_active, NOW())
                ON CONFLICT (guide_erp) DO UPDATE
                SET guide_name = EXCLUDED.guide_name,
                    guide_email = COALESCE(EXCLUDED.guide_email, guides.guide_email),
                    is_active = EXCLUDED.is_active,
                    updated_at = NOW()
                """
            ),
            rows,
        )
    log_audit(actor=actor, action="UPSERT_GUIDES", target_id=f"{len(rows)}_guides")
    return len(rows)


def read_guides() -> pd.DataFrame:
    with get_engine().connect() as conn:
        return pd.read_sql(text("SELECT * FROM guides ORDER BY guide_erp"), conn)


def stage_student_submissions(run_id: str, df: pd.DataFrame, submitted_by_reg_no: str | None = None) -> pd.DataFrame:
    if df is None or df.empty:
        return pd.DataFrame()
    with get_engine().connect() as conn:
        guide_rows = conn.execute(text("SELECT guide_erp FROM guides WHERE is_active = TRUE")).fetchall()
    known_guides = {norm_erp(r[0]) for r in guide_rows}

    records = []
    for _, r in df.iterrows():
        reg = norm_reg_no(r.get("Reg_No", r.get("reg_no", "")))
        name = str(r.get("Student_Name", r.get("student_name", "")) or "").strip()
        prog = str(r.get("Programme", r.get("programme", "")) or "").strip().upper()
        proj_type = str(r.get("Project_Type", r.get("project_type", "")) or "").strip()
        proj_title = str(r.get("Project_Title", r.get("project_title", "")) or "").strip()
        panel_no = str(r.get("Panel_No", r.get("panel_no", "")) or "").strip()
        erp = norm_erp(r.get("Guide_ERP", r.get("guide_erp", "")))
        guide_name = str(r.get("Guide_Name", r.get("guide_name", "")) or "").strip()
        guide_email = str(r.get("Guide_Email", r.get("guide_email", "")) or "").strip().lower() or None
        status = str(r.get("Enrollment_Status", r.get("enrollment_status", "ACTIVE")) or "ACTIVE").strip().upper()

        if not REG_NO_PATTERN.match(reg):
            v_status, notes = "REJECTED", "Invalid Reg_No format"
        elif prog not in ALLOWED_PROGRAMMES:
            v_status, notes = "CONFLICT", f"Unsupported programme: {prog}"
        elif status in BLOCKED_STATUSES:
            v_status, notes = "INELIGIBLE_LEFT", f"Status {status}; requires admin override"
        elif erp not in known_guides:
            v_status, notes = "CONFLICT", f"Guide ERP {erp} not in active guides table"
        else:
            v_status, notes = "PENDING", "Ready for admin approval"

        records.append(
            {
                "run_id": run_id,
                "submitted_by_reg_no": norm_reg_no(submitted_by_reg_no) or None,
                "reg_no": reg,
                "student_name": name,
                "programme": prog,
                "project_type": proj_type,
                "project_title": proj_title,
                "panel_no": panel_no,
                "guide_erp": erp,
                "guide_name": guide_name,
                "guide_email": guide_email,
                "enrollment_status": status,
                "validation_status": v_status,
                "validation_notes": notes,
            }
        )

    with db_transaction() as conn:
        conn.execute(
            text(
                """
                INSERT INTO student_intake_staging (
                    run_id, submitted_by_reg_no, reg_no, student_name, programme,
                    project_type, project_title, panel_no, guide_erp, guide_name,
                    guide_email, enrollment_status, validation_status, validation_notes
                )
                VALUES (
                    :run_id, :submitted_by_reg_no, :reg_no, :student_name, :programme,
                    :project_type, :project_title, :panel_no, :guide_erp, :guide_name,
                    :guide_email, :enrollment_status, :validation_status, :validation_notes
                )
                """
            ),
            records,
        )
    log_audit(actor=submitted_by_reg_no or "student_portal", action="STAGE_INTAKE", run_id=run_id, details={"count": len(records)})
    return pd.DataFrame(records)


def commit_approved_staging_to_students(
    run_id: str,
    actor: str = "admin",
    override_reg_nos: Iterable[str] | None = None,
    override_reason: str = "Admin eligibility override",
) -> int:
    overrides = {norm_reg_no(x) for x in (override_reg_nos or [])}
    with db_transaction() as conn:
        rows = conn.execute(
            text(
                """
                SELECT * FROM student_intake_staging
                WHERE run_id = :run_id
                  AND (
                    validation_status IN ('PENDING', 'APPROVED')
                    OR (validation_status = 'INELIGIBLE_LEFT' AND reg_no = ANY(:overrides))
                  )
                ORDER BY id DESC
                """
            ),
            {"run_id": run_id, "overrides": list(overrides)},
        ).mappings().all()

        seen: set[str] = set()
        committed = 0
        for r in rows:
            reg = norm_reg_no(r["reg_no"])
            if reg in seen:
                continue
            seen.add(reg)
            is_override = reg in overrides
            conn.execute(
                text(
                    """
                    INSERT INTO students (
                        run_id, reg_no, student_name, programme, project_type,
                        project_title, panel_no, guide_erp, guide_name,
                        enrollment_status, eligibility_override, override_reason, updated_at
                    )
                    VALUES (
                        :run_id, :reg_no, :student_name, :programme, :project_type,
                        :project_title, :panel_no, :guide_erp, :guide_name,
                        :enrollment_status, :eligibility_override, :override_reason, NOW()
                    )
                    ON CONFLICT (run_id, reg_no) DO UPDATE
                    SET student_name = EXCLUDED.student_name,
                        programme = EXCLUDED.programme,
                        project_type = EXCLUDED.project_type,
                        project_title = EXCLUDED.project_title,
                        panel_no = EXCLUDED.panel_no,
                        guide_erp = EXCLUDED.guide_erp,
                        guide_name = EXCLUDED.guide_name,
                        enrollment_status = EXCLUDED.enrollment_status,
                        eligibility_override = students.eligibility_override OR EXCLUDED.eligibility_override,
                        override_reason = COALESCE(EXCLUDED.override_reason, students.override_reason),
                        updated_at = NOW()
                    """
                ),
                {
                    "run_id": run_id,
                    "reg_no": reg,
                    "student_name": r["student_name"],
                    "programme": r["programme"],
                    "project_type": r["project_type"],
                    "project_title": r["project_title"],
                    "panel_no": r["panel_no"],
                    "guide_erp": norm_erp(r["guide_erp"]),
                    "guide_name": r["guide_name"],
                    "enrollment_status": r["enrollment_status"],
                    "eligibility_override": is_override,
                    "override_reason": override_reason if is_override else None,
                },
            )
            conn.execute(
                text(
                    """
                    UPDATE student_intake_staging
                    SET validation_status = 'APPROVED', reviewed_by = :actor, reviewed_at = NOW()
                    WHERE id = :id
                    """
                ),
                {"id": r["id"], "actor": actor},
            )
            committed += 1

    log_audit(actor=actor, action="COMMIT_STUDENTS", run_id=run_id, details={"committed": committed})
    return committed


def upsert_panels_df(run_id: str, df: pd.DataFrame, actor: str = "admin") -> int:
    if df is None or df.empty:
        return 0
    rows = []
    for _, r in df.iterrows():
        panel_no = str(r.get("Panel_No", r.get("panel_no", "")) or "").strip()
        if not panel_no:
            continue
        rows.append(
            {
                "run_id": run_id,
                "panel_no": panel_no,
                "incharge_name": str(r.get("Incharge_Name", r.get("incharge_name", "")) or "").strip(),
                "incharge_username": str(r.get("Incharge_Username", r.get("incharge_username", "")) or "").strip(),
                "venue": str(r.get("Venue", r.get("venue", "")) or "").strip(),
                "slot": str(r.get("Slot", r.get("slot", "")) or "").strip(),
            }
        )
    if not rows:
        return 0
    with db_transaction() as conn:
        conn.execute(
            text(
                """
                INSERT INTO panels (run_id, panel_no, incharge_name, incharge_username, venue, slot)
                VALUES (:run_id, :panel_no, :incharge_name, :incharge_username, :venue, :slot)
                ON CONFLICT (run_id, panel_no) DO UPDATE
                SET incharge_name = EXCLUDED.incharge_name,
                    incharge_username = EXCLUDED.incharge_username,
                    venue = EXCLUDED.venue,
                    slot = EXCLUDED.slot
                """
            ),
            rows,
        )
    log_audit(actor=actor, action="UPSERT_PANELS", run_id=run_id, details={"count": len(rows)})
    return len(rows)


def read_scheduler_eligible_students(run_id: str) -> pd.DataFrame:
    with get_engine().connect() as conn:
        return pd.read_sql(
            text(
                """
                SELECT * FROM students
                WHERE run_id = :run_id
                  AND (
                    UPPER(COALESCE(enrollment_status, 'ACTIVE')) NOT IN ('LEFT', 'WITHDRAWN', 'GRADUATED', 'TRANSFERRED', 'INACTIVE')
                    OR eligibility_override = TRUE
                  )
                ORDER BY panel_no, reg_no
                """
            ),
            conn,
            params={"run_id": run_id},
        )


def read_students(run_id: str) -> pd.DataFrame:
    with get_engine().connect() as conn:
        return pd.read_sql(
            text("SELECT * FROM students WHERE run_id = :run_id ORDER BY panel_no, reg_no"),
            conn,
            params={"run_id": run_id},
        )


def read_panels(run_id: str) -> pd.DataFrame:
    with get_engine().connect() as conn:
        return pd.read_sql(
            text("SELECT * FROM panels WHERE run_id = :run_id ORDER BY panel_no"),
            conn,
            params={"run_id": run_id},
        )


def read_staging(run_id: str) -> pd.DataFrame:
    with get_engine().connect() as conn:
        return pd.read_sql(
            text("SELECT * FROM student_intake_staging WHERE run_id = :run_id ORDER BY id DESC"),
            conn,
            params={"run_id": run_id},
        )


def upsert_panel_mark(
    run_id: str,
    panel_no: str,
    reg_no: str,
    status: str,
    total_marks: float | None,
    remarks: str,
    updated_by: str,
    lock: bool = False,
) -> None:
    st = (status or "PRESENT").strip().upper()
    marks_val = None if st == "AB" else total_marks
    with db_transaction() as conn:
        conn.execute(
            text(
                """
                INSERT INTO panel_marks (run_id, panel_no, reg_no, status, total_marks, remarks, locked, updated_by, updated_at)
                VALUES (:run_id, :panel_no, :reg_no, :status, :total_marks, :remarks, :locked, :updated_by, NOW())
                ON CONFLICT (run_id, panel_no, reg_no) DO UPDATE
                SET status = EXCLUDED.status,
                    total_marks = EXCLUDED.total_marks,
                    remarks = EXCLUDED.remarks,
                    locked = panel_marks.locked OR EXCLUDED.locked,
                    updated_by = EXCLUDED.updated_by,
                    updated_at = NOW()
                WHERE panel_marks.locked = FALSE
                """
            ),
            {
                "run_id": run_id,
                "panel_no": panel_no.strip(),
                "reg_no": norm_reg_no(reg_no),
                "status": st,
                "total_marks": marks_val,
                "remarks": remarks,
                "locked": bool(lock),
                "updated_by": updated_by,
            },
        )


def upsert_guide_mark(
    run_id: str,
    guide_erp: str,
    reg_no: str,
    status: str,
    total_marks: float | None,
    remarks: str,
    updated_by: str,
    lock: bool = False,
) -> None:
    st = (status or "PRESENT").strip().upper()
    marks_val = None if st == "AB" else total_marks
    erp = norm_erp(guide_erp)
    with db_transaction() as conn:
        conn.execute(
            text(
                """
                INSERT INTO guide_marks (run_id, guide_erp, reg_no, status, total_marks, remarks, locked, updated_by, updated_at)
                VALUES (:run_id, :guide_erp, :reg_no, :status, :total_marks, :remarks, :locked, :updated_by, NOW())
                ON CONFLICT (run_id, guide_erp, reg_no) DO UPDATE
                SET status = EXCLUDED.status,
                    total_marks = EXCLUDED.total_marks,
                    remarks = EXCLUDED.remarks,
                    locked = guide_marks.locked OR EXCLUDED.locked,
                    updated_by = EXCLUDED.updated_by,
                    updated_at = NOW()
                WHERE guide_marks.locked = FALSE
                """
            ),
            {
                "run_id": run_id,
                "guide_erp": erp,
                "reg_no": norm_reg_no(reg_no),
                "status": st,
                "total_marks": marks_val,
                "remarks": remarks,
                "locked": bool(lock),
                "updated_by": updated_by,
            },
        )


def read_consolidated_summary(run_id: str) -> pd.DataFrame:
    with get_engine().connect() as conn:
        return pd.read_sql(
            text(
                """
                SELECT
                    s.run_id,
                    s.panel_no,
                    s.reg_no,
                    s.student_name,
                    s.programme,
                    s.enrollment_status,
                    s.eligibility_override,
                    s.guide_erp,
                    s.guide_name,
                    pm.status AS panel_status,
                    pm.total_marks AS panel_marks,
                    pm.locked AS panel_locked,
                    gm.status AS guide_status,
                    gm.total_marks AS guide_marks,
                    gm.locked AS guide_locked
                FROM students s
                LEFT JOIN panel_marks pm
                  ON pm.run_id = s.run_id AND pm.panel_no = s.panel_no AND pm.reg_no = s.reg_no
                LEFT JOIN guide_marks gm
                  ON gm.run_id = s.run_id AND gm.guide_erp = s.guide_erp AND gm.reg_no = s.reg_no
                WHERE s.run_id = :run_id
                ORDER BY s.panel_no, s.reg_no
                """
            ),
            conn,
            params={"run_id": run_id},
        )
