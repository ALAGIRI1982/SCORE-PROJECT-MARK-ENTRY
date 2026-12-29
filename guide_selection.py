"""Strict Database-Backed Guide Selection Module (No Quota Restrictions).

Integrated as a separate Streamlit page in app.py without altering existing
Student Project Submission, Project Evaluation, Guide Mark Entry, or Admin Setup flows.
"""

from __future__ import annotations

from datetime import datetime, timezone
from io import BytesIO
from typing import Any

import pandas as pd
from erp_ids import display_erp_frame
import streamlit as st
from sqlalchemy import text

import db


def _now_utc() -> datetime:
    return datetime.now(timezone.utc)


def ensure_guide_selection_schema() -> None:
    """Create strict guide-selection tables if they do not already exist."""
    engine = db.get_engine()
    ddl_statements = [
        """
        CREATE TABLE IF NOT EXISTS guide_selection_config (
            id INTEGER PRIMARY KEY DEFAULT 1,
            is_open BOOLEAN NOT NULL DEFAULT FALSE,
            deadline_ts TIMESTAMPTZ NULL,
            updated_by TEXT NULL,
            updated_at TIMESTAMPTZ NOT NULL DEFAULT NOW()
        )
        """,
        """
        INSERT INTO guide_selection_config (id, is_open, deadline_ts, updated_by, updated_at)
        VALUES (1, FALSE, NULL, 'system', NOW())
        ON CONFLICT (id) DO NOTHING
        """,
        """
        CREATE TABLE IF NOT EXISTS gs_students (
            student_id TEXT PRIMARY KEY,
            name TEXT NOT NULL,
            email TEXT NOT NULL DEFAULT '',
            dept TEXT NOT NULL DEFAULT '',
            eligible BOOLEAN NOT NULL DEFAULT TRUE,
            updated_at TIMESTAMPTZ NOT NULL DEFAULT NOW()
        )
        """,
        """
        CREATE TABLE IF NOT EXISTS gs_guides (
            guide_id TEXT PRIMARY KEY CHECK (guide_id ~ '^[0-9]+$'),
            name TEXT NOT NULL,
            email TEXT NOT NULL DEFAULT '',
            dept TEXT NOT NULL DEFAULT '',
            active BOOLEAN NOT NULL DEFAULT TRUE,
            updated_at TIMESTAMPTZ NOT NULL DEFAULT NOW()
        )
        """,
        """
        CREATE TABLE IF NOT EXISTS gs_guide_selections (
            student_id TEXT PRIMARY KEY REFERENCES gs_students(student_id) ON DELETE CASCADE,
            guide_id TEXT NOT NULL REFERENCES gs_guides(guide_id),
            selected_at TIMESTAMPTZ NOT NULL DEFAULT NOW(),
            updated_at TIMESTAMPTZ NOT NULL DEFAULT NOW()
        )
        """,
        """
        CREATE TABLE IF NOT EXISTS gs_guide_change_requests (
            req_id BIGSERIAL PRIMARY KEY,
            student_id TEXT NOT NULL REFERENCES gs_students(student_id) ON DELETE CASCADE,
            old_guide_id TEXT NOT NULL REFERENCES gs_guides(guide_id),
            new_guide_id TEXT NOT NULL REFERENCES gs_guides(guide_id),
            status TEXT NOT NULL DEFAULT 'PENDING' CHECK (status IN ('PENDING', 'APPROVED', 'REJECTED')),
            reason TEXT NOT NULL DEFAULT '',
            requested_at TIMESTAMPTZ NOT NULL DEFAULT NOW(),
            responded_at TIMESTAMPTZ NULL,
            responded_by TEXT NULL
        )
        """,
    ]
    with engine.begin() as conn:
        for stmt in ddl_statements:
            conn.execute(text(stmt))


def get_config_and_enforce_deadline() -> dict[str, Any]:
    """Fetch selection config; if deadline reached while open, atomically close it."""
    ensure_guide_selection_schema()
    engine = db.get_engine()
    now_ts = _now_utc()
    with engine.begin() as conn:
        row = conn.execute(
            text("SELECT id, is_open, deadline_ts, updated_by, updated_at FROM guide_selection_config WHERE id = 1 FOR UPDATE")
        ).mappings().first()
        if not row:
            return {"is_open": False, "deadline_ts": None, "updated_by": None, "updated_at": now_ts}
        is_open = bool(row["is_open"])
        deadline_ts = row["deadline_ts"]
        if deadline_ts is not None and deadline_ts.tzinfo is None:
            deadline_ts = deadline_ts.replace(tzinfo=timezone.utc)
        if is_open and deadline_ts is not None and now_ts >= deadline_ts:
            conn.execute(
                text(
                    """
                    UPDATE guide_selection_config
                    SET is_open = FALSE, updated_by = 'deadline_enforcer', updated_at = :now_ts
                    WHERE id = 1
                    """
                ),
                {"now_ts": now_ts},
            )
            is_open = False
        return {
            "is_open": is_open,
            "deadline_ts": deadline_ts,
            "updated_by": row["updated_by"],
            "updated_at": row["updated_at"],
        }


def is_selection_window_open(cfg: dict[str, Any]) -> bool:
    if not cfg.get("is_open"):
        return False
    deadline_ts = cfg.get("deadline_ts")
    if deadline_ts is not None and _now_utc() >= deadline_ts:
        return False
    return True


def admin_set_window(is_open: bool, deadline_ts: datetime | None, actor: str) -> tuple[bool, str]:
    ensure_guide_selection_schema()
    engine = db.get_engine()
    now_ts = _now_utc()
    with engine.begin() as conn:
        if is_open:
            s_cnt = conn.execute(text("SELECT COUNT(*) FROM gs_students WHERE eligible = TRUE")).scalar() or 0
            g_cnt = conn.execute(text("SELECT COUNT(*) FROM gs_guides WHERE active = TRUE")).scalar() or 0
            if s_cnt == 0 or g_cnt == 0:
                return False, "Upload eligible students and active guides to the database before opening selection."
        conn.execute(
            text(
                """
                UPDATE guide_selection_config
                SET is_open = :is_open,
                    deadline_ts = :deadline_ts,
                    updated_by = :actor,
                    updated_at = :now_ts
                WHERE id = 1
                """
            ),
            {"is_open": is_open, "deadline_ts": deadline_ts, "actor": actor, "now_ts": now_ts},
        )
    return True, "Selection window updated."


def admin_upload_students_excel(file_bytes: bytes, actor: str) -> tuple[int, int, list[str]]:
    ensure_guide_selection_schema()
    df = pd.read_excel(BytesIO(file_bytes))
    df.columns = [str(c).strip().lower() for c in df.columns]
    required = {"student_id", "name"}
    if not required.issubset(set(df.columns)):
        raise ValueError("Student Excel must contain columns: student_id, name (optional: email, dept, eligible).")

    errors: list[str] = []
    rows: list[dict[str, Any]] = []
    seen: set[str] = set()
    for idx, r in df.iterrows():
        sid = db.norm_reg_no(r.get("student_id", ""))
        name = str(r.get("name", "") or "").strip()
        if not sid or not name:
            errors.append(f"Row {idx + 2}: missing student_id or name.")
            continue
        if sid in seen:
            errors.append(f"Row {idx + 2}: duplicate student_id {sid} in Excel.")
            continue
        seen.add(sid)
        elig_raw = r.get("eligible", True)
        eligible = str(elig_raw).strip().lower() not in {"false", "0", "no", "n", "inactive"}
        rows.append(
            {
                "student_id": sid,
                "name": name,
                "email": str(r.get("email", "") or "").strip(),
                "dept": str(r.get("dept", "") or "").strip(),
                "eligible": eligible,
                "updated_at": _now_utc(),
            }
        )

    if not rows:
        return 0, 0, errors

    engine = db.get_engine()
    inserted = 0
    updated = 0
    with engine.begin() as conn:
        for item in rows:
            existed = conn.execute(
                text("SELECT 1 FROM gs_students WHERE student_id = :student_id"),
                {"student_id": item["student_id"]},
            ).first()
            conn.execute(
                text(
                    """
                    INSERT INTO gs_students (student_id, name, email, dept, eligible, updated_at)
                    VALUES (:student_id, :name, :email, :dept, :eligible, :updated_at)
                    ON CONFLICT (student_id) DO UPDATE SET
                        name = EXCLUDED.name,
                        email = EXCLUDED.email,
                        dept = EXCLUDED.dept,
                        eligible = EXCLUDED.eligible,
                        updated_at = EXCLUDED.updated_at
                    """
                ),
                item,
            )
            if existed:
                updated += 1
            else:
                inserted += 1
    db.log_audit("GS_UPLOAD_STUDENTS", actor, details=f"inserted={inserted}, updated={updated}, errors={len(errors)}")
    return inserted, updated, errors


def admin_upload_guides_excel(file_bytes: bytes, actor: str) -> tuple[int, int, list[str]]:
    ensure_guide_selection_schema()
    df = pd.read_excel(BytesIO(file_bytes))
    df.columns = [str(c).strip().lower() for c in df.columns]
    required = {"guide_id", "name"}
    if not required.issubset(set(df.columns)):
        raise ValueError("Guide Excel must contain columns: guide_id, name (optional: email, dept, active).")

    errors: list[str] = []
    rows: list[dict[str, Any]] = []
    seen: set[str] = set()
    for idx, r in df.iterrows():
        gid = db.norm_erp(r.get("guide_id", ""))
        name = str(r.get("name", "") or "").strip()
        if not gid or not name:
            errors.append(f"Row {idx + 2}: missing guide_id or name.")
            continue
        if gid in seen:
            errors.append(f"Row {idx + 2}: duplicate guide_id {gid} in Excel.")
            continue
        seen.add(gid)
        act_raw = r.get("active", True)
        active = str(act_raw).strip().lower() not in {"false", "0", "no", "n", "inactive"}
        rows.append(
            {
                "guide_id": gid,
                "name": name,
                "email": str(r.get("email", "") or "").strip(),
                "dept": str(r.get("dept", "") or "").strip(),
                "active": active,
                "updated_at": _now_utc(),
            }
        )

    if not rows:
        return 0, 0, errors

    engine = db.get_engine()
    inserted = 0
    updated = 0
    with engine.begin() as conn:
        for item in rows:
            existed = conn.execute(
                text("SELECT 1 FROM gs_guides WHERE guide_id = :guide_id"),
                {"guide_id": item["guide_id"]},
            ).first()
            conn.execute(
                text(
                    """
                    INSERT INTO gs_guides (guide_id, name, email, dept, active, updated_at)
                    VALUES (:guide_id, :name, :email, :dept, :active, :updated_at)
                    ON CONFLICT (guide_id) DO UPDATE SET
                        name = EXCLUDED.name,
                        email = EXCLUDED.email,
                        dept = EXCLUDED.dept,
                        active = EXCLUDED.active,
                        updated_at = EXCLUDED.updated_at
                    """
                ),
                item,
            )
            if existed:
                updated += 1
            else:
                inserted += 1
    db.log_audit("GS_UPLOAD_GUIDES", actor, details=f"inserted={inserted}, updated={updated}, errors={len(errors)}")
    return inserted, updated, errors


def student_select_guide(student_id: str, guide_id: str) -> tuple[bool, str]:
    cfg = get_config_and_enforce_deadline()
    if not is_selection_window_open(cfg):
        return False, "Guide selection is closed or deadline has passed."

    sid = db.norm_reg_no(student_id)
    gid = db.norm_erp(guide_id)
    engine = db.get_engine()
    now_ts = _now_utc()
    with engine.begin() as conn:
        stu = conn.execute(
            text("SELECT student_id, eligible FROM gs_students WHERE student_id = :sid FOR UPDATE"),
            {"sid": sid},
        ).mappings().first()
        if not stu or not stu["eligible"]:
            return False, "Student is not registered or not eligible."

        existing = conn.execute(
            text("SELECT guide_id FROM gs_guide_selections WHERE student_id = :sid"),
            {"sid": sid},
        ).first()
        if existing:
            return False, "Guide already selected. Use 'Request Guide Change' to request a new guide."

        guide = conn.execute(
            text("SELECT guide_id, active FROM gs_guides WHERE guide_id = :gid"),
            {"gid": gid},
        ).mappings().first()
        if not guide or not guide["active"]:
            return False, "Selected guide is inactive or not found."

        conn.execute(
            text(
                """
                INSERT INTO gs_guide_selections (student_id, guide_id, selected_at, updated_at)
                VALUES (:sid, :gid, :now_ts, :now_ts)
                """
            ),
            {"sid": sid, "gid": gid, "now_ts": now_ts},
        )
    db.log_audit("GS_SELECT_GUIDE", sid, details=f"guide_id={gid}")
    return True, f"Guide {gid} confirmed."


def student_request_guide_change(student_id: str, new_guide_id: str, reason: str = "") -> tuple[bool, str]:
    cfg = get_config_and_enforce_deadline()
    if not is_selection_window_open(cfg):
        return False, "Guide change requests are closed or deadline has passed."

    sid = db.norm_reg_no(student_id)
    new_gid = db.norm_erp(new_guide_id)
    engine = db.get_engine()
    now_ts = _now_utc()
    with engine.begin() as conn:
        cur = conn.execute(
            text("SELECT guide_id FROM gs_guide_selections WHERE student_id = :sid"),
            {"sid": sid},
        ).mappings().first()
        if not cur:
            return False, "You must select an initial guide before requesting a change."
        old_gid = cur["guide_id"]
        if old_gid == new_gid:
            return False, "New guide must be different from your current guide."

        guide = conn.execute(
            text("SELECT guide_id, active FROM gs_guides WHERE guide_id = :gid"),
            {"gid": new_gid},
        ).mappings().first()
        if not guide or not guide["active"]:
            return False, "Requested guide is inactive or not found."

        dup = conn.execute(
            text(
                """
                SELECT req_id FROM gs_guide_change_requests
                WHERE student_id = :sid AND new_guide_id = :new_gid AND status = 'PENDING'
                """
            ),
            {"sid": sid, "new_gid": new_gid},
        ).first()
        if dup:
            return False, "A pending request to this guide already exists."

        conn.execute(
            text(
                """
                INSERT INTO gs_guide_change_requests
                    (student_id, old_guide_id, new_guide_id, status, reason, requested_at)
                VALUES (:sid, :old_gid, :new_gid, 'PENDING', :reason, :now_ts)
                """
            ),
            {"sid": sid, "old_gid": old_gid, "new_gid": new_gid, "reason": reason.strip(), "now_ts": now_ts},
        )
    db.log_audit("GS_CHANGE_REQUEST", sid, details=f"old={old_gid} -> new={new_gid}")
    return True, "Guide change request sent to the target guide's login."


def guide_respond_change_request(req_id: int, guide_id: str, accept: bool) -> tuple[bool, str]:
    gid = db.norm_erp(guide_id)
    engine = db.get_engine()
    now_ts = _now_utc()
    with engine.begin() as conn:
        req = conn.execute(
            text(
                """
                SELECT req_id, student_id, old_guide_id, new_guide_id, status
                FROM gs_guide_change_requests
                WHERE req_id = :req_id FOR UPDATE
                """
            ),
            {"req_id": req_id},
        ).mappings().first()
        if not req:
            return False, "Request not found."
        if req["new_guide_id"] != gid:
            return False, "Only the requested target guide can respond to this request."
        if req["status"] != "PENDING":
            return False, f"Request already {req['status']}."

        if accept:
            conn.execute(
                text(
                    """
                    UPDATE gs_guide_change_requests
                    SET status = 'APPROVED', responded_at = :now_ts, responded_by = :gid
                    WHERE req_id = :req_id
                    """
                ),
                {"now_ts": now_ts, "gid": gid, "req_id": req_id},
            )
            conn.execute(
                text(
                    """
                    UPDATE gs_guide_selections
                    SET guide_id = :new_gid, updated_at = :now_ts
                    WHERE student_id = :sid
                    """
                ),
                {"new_gid": req["new_guide_id"], "now_ts": now_ts, "sid": req["student_id"]},
            )
            db.log_audit("GS_CHANGE_APPROVED", gid, details=f"req_id={req_id}, student={req['student_id']}")
            return True, f"Accepted. Student {req['student_id']} is now assigned to {gid}."

        conn.execute(
            text(
                """
                UPDATE gs_guide_change_requests
                SET status = 'REJECTED', responded_at = :now_ts, responded_by = :gid
                WHERE req_id = :req_id
                """
            ),
            {"now_ts": now_ts, "gid": gid, "req_id": req_id},
        )
        db.log_audit("GS_CHANGE_REJECTED", gid, details=f"req_id={req_id}, student={req['student_id']}")
        return True, "Request rejected. Student's existing guide remains unchanged."


def build_export_excel_bytes(cfg: dict[str, Any]) -> bytes:
    engine = db.get_engine()
    alloc_df = pd.read_sql(
        text(
            """
            SELECT
                s.student_id,
                s.name AS student_name,
                s.email AS student_email,
                s.dept AS student_dept,
                COALESCE(gs.guide_id, '') AS assigned_guide_id,
                COALESCE(g.name, '') AS assigned_guide_name,
                CASE WHEN gs.guide_id IS NULL THEN 'NOT_SELECTED' ELSE 'ASSIGNED' END AS status,
                gs.selected_at,
                gs.updated_at
            FROM gs_students s
            LEFT JOIN gs_guide_selections gs ON gs.student_id = s.student_id
            LEFT JOIN gs_guides g ON g.guide_id = gs.guide_id
            ORDER BY s.student_id
            """
        ),
        engine,
    )
    req_df = pd.read_sql(
        text(
            """
            SELECT
                r.req_id,
                r.student_id,
                s.name AS student_name,
                r.old_guide_id,
                g_old.name AS old_guide_name,
                r.new_guide_id,
                g_new.name AS new_guide_name,
                r.status,
                r.reason,
                r.requested_at,
                r.responded_at,
                r.responded_by
            FROM gs_guide_change_requests r
            LEFT JOIN gs_students s ON s.student_id = r.student_id
            LEFT JOIN gs_guides g_old ON g_old.guide_id = r.old_guide_id
            LEFT JOIN gs_guides g_new ON g_new.guide_id = r.new_guide_id
            ORDER BY r.req_id DESC
            """
        ),
        engine,
    )
    meta_df = pd.DataFrame(
        [
            {
                "window_open": cfg.get("is_open"),
                "deadline_utc": cfg.get("deadline_ts"),
                "exported_at_utc": _now_utc(),
                "total_students": len(alloc_df),
                "assigned_count": int((alloc_df["status"] == "ASSIGNED").sum()) if len(alloc_df) else 0,
                "unassigned_count": int((alloc_df["status"] == "NOT_SELECTED").sum()) if len(alloc_df) else 0,
            }
        ]
    )
    buf = BytesIO()
    with pd.ExcelWriter(buf, engine="openpyxl") as writer:
        display_erp_frame(alloc_df).to_excel(writer, sheet_name="Guide_Selections", index=False)
        display_erp_frame(req_df).to_excel(writer, sheet_name="Change_Requests", index=False)
        meta_df.to_excel(writer, sheet_name="Metadata", index=False)
    return buf.getvalue()


def render_guide_selection_page() -> None:
    """Compatibility entry point; the single Admin Dashboard owns admin actions."""
    from guide_selection_portal import render
    render()
