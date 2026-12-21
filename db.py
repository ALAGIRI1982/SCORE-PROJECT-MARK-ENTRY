"""VIT SCORE DB-First Data Layer (db.py).

Full drop-in database layer for PostgreSQL / Supabase (SQLAlchemy + psycopg2),
supporting:
- Admin master upload for guides & students (source of truth)
- Student portal self-service submission validated against master roster & guides
- Strict staging approval before committing to students
- Excel (.xlsx) export for Review/FAT Scheduler
- SHA-256 PDF hash binding & run lock
- OTP-authenticated panel/guide mark upserts, locks, audit logging, and consolidated views
"""

from __future__ import annotations

import hashlib
import io
import json
import os
import re
from contextlib import contextmanager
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
        excel_snapshot_hash TEXT,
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

    CREATE TABLE IF NOT EXISTS master_students (
        reg_no TEXT PRIMARY KEY,
        student_name TEXT NOT NULL,
        programme TEXT NOT NULL,
        enrollment_status TEXT NOT NULL DEFAULT 'ACTIVE',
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
        validation_status TEXT NOT NULL DEFAULT 'PENDING_APPROVAL',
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
    log_audit(actor=actor, action="BIND_PDF_HASH", target_id=filename, run_id=run_id, details={"sha256": digest})
    return digest


def bind_run_excel_hash(run_id: str, excel_bytes: bytes, actor: str = "admin") -> str:
    digest = sha256_bytes(excel_bytes)
    with db_transaction() as conn:
        conn.execute(
            text(
                """
                UPDATE review_runs
                SET excel_snapshot_hash = :digest
                WHERE run_id = :run_id
                """
            ),
            {"run_id": run_id, "digest": digest},
        )
    log_audit(actor=actor, action="BIND_EXCEL_HASH", target_id=run_id, run_id=run_id, details={"sha256": digest})
    return digest


def lock_review_run(run_id: str, actor: str = "admin") -> None:
    with db_transaction() as conn:
        conn.execute(
            text(
                """
                UPDATE review_runs
                SET status = 'LOCKED', locked_at = NOW()
                WHERE run_id = :run_id
                """
            ),
            {"run_id": run_id},
        )
    log_audit(actor=actor, action="LOCK_RUN", target_id=run_id, run_id=run_id)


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


def upsert_master_students_df(df: pd.DataFrame, actor: str = "admin") -> int:
    if df is None or df.empty:
        return 0
    rows = []
    for _, r in df.iterrows():
        reg = norm_reg_no(r.get("Reg_No", r.get("reg_no", "")))
        name = str(r.get("Student_Name", r.get("student_name", "")) or "").strip()
        prog = str(r.get("Programme", r.get("programme", "")) or "").strip().upper()
        status = str(r.get("Enrollment_Status", r.get("enrollment_status", "ACTIVE")) or "ACTIVE").strip().upper()
        if not REG_NO_PATTERN.match(reg) or not name:
            continue
        rows.append({"reg_no": reg, "student_name": name, "programme": prog or "BCA", "enrollment_status": status})
    if not rows:
        return 0
    with db_transaction() as conn:
        conn.execute(
            text(
                """
                INSERT INTO master_students (reg_no, student_name, programme, enrollment_status, updated_at)
                VALUES (:reg_no, :student_name, :programme, :enrollment_status, NOW())
                ON CONFLICT (reg_no) DO UPDATE
                SET student_name = EXCLUDED.student_name,
                    programme = EXCLUDED.programme,
                    enrollment_status = EXCLUDED.enrollment_status,
                    updated_at = NOW()
                """
            ),
            rows,
        )
    log_audit(actor=actor, action="UPSERT_MASTER_STUDENTS", target_id=f"{len(rows)}_students")
    return len(rows)


def lookup_master_student(reg_no: str) -> dict[str, Any] | None:
    reg = norm_reg_no(reg_no)
    with get_engine().connect() as conn:
        row = conn.execute(
            text("SELECT * FROM master_students WHERE reg_no = :reg"),
            {"reg": reg},
        ).mappings().first()
    return dict(row) if row else None


def submit_student_intake(
    run_id: str,
    *,
    reg_no: str,
    project_type: str,
    project_title: str,
    guide_erp: str,
    submitted_by_reg_no: str | None = None,
) -> dict[str, Any]:
    reg = norm_reg_no(reg_no)
    erp = norm_erp(guide_erp)
    master = lookup_master_student(reg)

    with get_engine().connect() as conn:
        guide_row = conn.execute(
            text("SELECT guide_erp, guide_name, guide_email, is_active FROM guides WHERE guide_erp = :erp"),
            {"erp": erp},
        ).mappings().first()

    if not REG_NO_PATTERN.match(reg):
        v_status, notes = "REJECTED", "Invalid Reg_No format"
        name, prog, status = "", "", "UNKNOWN"
    elif not master:
        v_status, notes = "CONFLICT", "Reg_No not found in Admin master_students file"
        name, prog, status = "", "", "UNKNOWN"
    else:
        name = master["student_name"]
        prog = master["programme"]
        status = str(master["enrollment_status"] or "ACTIVE").upper()
        if status in BLOCKED_STATUSES:
            v_status, notes = "INELIGIBLE_LEFT", f"Master status is {status}; requires Admin override"
        elif not guide_row or not guide_row["is_active"]:
            v_status, notes = "CONFLICT", f"Guide ERP {erp} not found or inactive in guides master"
        else:
            v_status, notes = "PENDING_APPROVAL", "Matched master student & guide; awaiting Admin approval"

    record = {
        "run_id": run_id,
        "submitted_by_reg_no": norm_reg_no(submitted_by_reg_no) or reg,
        "reg_no": reg,
        "student_name": name,
        "programme": prog,
        "project_type": (project_type or "CAPSTONE").strip(),
        "project_title": (project_title or "").strip(),
        "panel_no": "",
        "guide_erp": erp,
        "guide_name": guide_row["guide_name"] if guide_row else "",
        "guide_email": guide_row["guide_email"] if guide_row else None,
        "enrollment_status": status,
        "validation_status": v_status,
        "validation_notes": notes,
    }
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
            record,
        )
    log_audit(actor=record["submitted_by_reg_no"], action="STUDENT_INTAKE", target_id=reg, run_id=run_id, details={"status": v_status})
    return record


def set_staging_approval(staging_ids: Iterable[int], status: str, actor: str = "admin") -> int:
    ids = [int(i) for i in staging_ids]
    if not ids:
        return 0
    with db_transaction() as conn:
        res = conn.execute(
            text(
                """
                UPDATE student_intake_staging
                SET validation_status = :status, reviewed_by = :actor, reviewed_at = NOW()
                WHERE id = ANY(:ids)
                """
            ),
            {"status": status, "actor": actor, "ids": ids},
        )
    log_audit(actor=actor, action="STAGING_REVIEW", run_id=None, details={"ids": ids, "status": status})
    return int(res.rowcount or 0)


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
                    validation_status = 'APPROVED'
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
                    SET validation_status = 'COMMITTED', reviewed_by = :actor, reviewed_at = NOW()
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


def build_verified_excel_bytes(run_id: str) -> bytes:
    df = read_scheduler_eligible_students(run_id)
    out = io.BytesIO()
    with pd.ExcelWriter(out, engine="openpyxl") as writer:
        df.to_excel(writer, sheet_name="Verified_Students", index=False)
    return out.getvalue()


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
                    s.project_title,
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
