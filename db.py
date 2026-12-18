"""Supabase (PostgreSQL) backend drop-in replacement for Google Sheets in VIT SCORE."""
import json
from datetime import datetime
import pandas as pd
import streamlit as st
from sqlalchemy import create_engine, text

@st.cache_resource
def get_engine():
    db_url = st.secrets["DATABASE_URL"]
    # Ensure SQLAlchemy uses psycopg2
    if db_url.startswith("postgres://"):
        db_url = db_url.replace("postgres://", "postgresql://", 1)
    return create_engine(db_url, pool_pre_ping=True, pool_size=5, max_overflow=10)


def _table_to_df(query: str, params: dict | None = None, default_cols=None) -> pd.DataFrame:
    with get_engine().connect() as conn:
        df = pd.read_sql(text(query), conn, params=params or {})
    if default_cols:
        for c in default_cols:
            if c not in df.columns:
                df[c] = ""
    return df


# --- Configuration / Master Tables ---
def read_panels() -> pd.DataFrame:
    return _table_to_df(
        'SELECT panel_no AS "Panel_No", incharge_name AS "Incharge_Name", '
        'incharge_username AS "Incharge_Username", venue AS "Venue", slot AS "Slot" '
        'FROM panels ORDER BY panel_no',
        default_cols=["Panel_No", "Incharge_Name", "Incharge_Username", "Venue", "Slot"],
    )


def read_students(panel_no: str | None = None, guide_erp: str | None = None) -> pd.DataFrame:
    base = (
        'SELECT panel_no AS "Panel_No", reg_no AS "Reg_No", student_name AS "Student_Name", '
        'project_type AS "Project_Type", project_title AS "Project_Title", '
        'guide_erp AS "Guide_ERP", guide_name AS "Guide_Name" FROM students'
    )
    if panel_no:
        return _table_to_df(f"{base} WHERE panel_no = :p ORDER BY reg_no", {"p": panel_no})
    if guide_erp:
        return _table_to_df(f"{base} WHERE guide_erp = :g ORDER BY reg_no", {"g": guide_erp})
    return _table_to_df(f"{base} ORDER BY panel_no, reg_no")


def read_criteria(is_guide: bool = False) -> pd.DataFrame:
    tbl = "guide_criteria" if is_guide else "panel_criteria"
    return _table_to_df(
        f'SELECT project_type AS "Project_Type", criterion_id AS "Criterion_ID", '
        f'criterion_name AS "Criterion_Name", max_marks AS "Max_Marks" FROM {tbl} '
        f'ORDER BY project_type, criterion_id',
        default_cols=["Project_Type", "Criterion_ID", "Criterion_Name", "Max_Marks"],
    )


def read_guides() -> pd.DataFrame:
    return _table_to_df(
        'SELECT guide_erp AS "Guide_ERP", guide_name AS "Guide_Name", guide_email AS "Guide_Email" '
        'FROM guides ORDER BY guide_erp',
        default_cols=["Guide_ERP", "Guide_Name", "Guide_Email"],
    )


def replace_table_df(table_name: str, df: pd.DataFrame):
    """Atomic truncate + bulk insert (used by Admin Step 2 Save)."""
    rename_map = {
        "Panel_No": "panel_no",
        "Incharge_Name": "incharge_name",
        "Incharge_Username": "incharge_username",
        "Venue": "venue",
        "Slot": "slot",
        "Reg_No": "reg_no",
        "Student_Name": "student_name",
        "Project_Type": "project_type",
        "Project_Title": "project_title",
        "Guide_ERP": "guide_erp",
        "Guide_Name": "guide_name",
        "Guide_Email": "guide_email",
        "Criterion_ID": "criterion_id",
        "Criterion_Name": "criterion_name",
        "Max_Marks": "max_marks",
    }
    clean_df = df.rename(columns={k: v for k, v in rename_map.items() if k in df.columns}).copy()
    with get_engine().begin() as conn:
        conn.execute(text(f"TRUNCATE TABLE {table_name}"))
        if not clean_df.empty:
            clean_df.to_sql(table_name, conn, if_exists="append", index=False)


# --- Portal Settings ---
def is_guide_entry_enabled() -> bool:
    df = _table_to_df(
        "SELECT value FROM portal_settings WHERE setting_key = 'GUIDE_ENTRY_ENABLED'"
    )
    if df.empty:
        return False
    return str(df.iloc[0]["value"]).strip().upper() in {"TRUE", "1", "YES", "ENABLED"}


def set_guide_entry_enabled(enabled: bool, actor: str):
    now_str = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    with get_engine().begin() as conn:
        conn.execute(
            text(
                """
                INSERT INTO portal_settings (setting_key, value, updated_by, updated_at)
                VALUES ('GUIDE_ENTRY_ENABLED', :val, :actor, :ts)
                ON CONFLICT (setting_key)
                DO UPDATE SET value = EXCLUDED.value,
                              updated_by = EXCLUDED.updated_by,
                              updated_at = EXCLUDED.updated_at
                """
            ),
            {"val": "TRUE" if enabled else "FALSE", "actor": actor, "ts": now_str},
        )


# --- Marks Read / Upsert (JSONB Criteria Scores) ---
def read_marks(project_type: str | None = None, is_guide: bool = False) -> pd.DataFrame:
    tbl = "guide_marks" if is_guide else "panel_marks"
    sql = f"SELECT * FROM {tbl}"
    params = {}
    if project_type:
        sql += " WHERE project_type = :pt"
        params["pt"] = project_type

    df = _table_to_df(sql, params)
    if df.empty:
        return pd.DataFrame()

    # Expand JSONB scores dictionary into flat criterion columns
    score_cols = df["scores"].apply(lambda s: s if isinstance(s, dict) else json.loads(s or "{}"))
    expanded = pd.json_normalize(score_cols)
    base_cols = {
        "guide_erp": "Guide_ERP",
        "guide_name": "Guide_Name",
        "panel_no": "Panel_No",
        "reg_no": "Reg_No",
        "student_name": "Student_Name",
        "project_type": "Project_Type",
        "status": "Status",
        "total_marks": "Total_Marks",
        "remarks": "Remarks",
        "updated_by": "Updated_By",
        "updated_at": "Updated_At",
    }
    out = df[[c for c in base_cols if c in df.columns]].rename(columns=base_cols)
    return pd.concat([out.reset_index(drop=True), expanded.reset_index(drop=True)], axis=1)


def upsert_panel_mark(record: dict, scores: dict):
    with get_engine().begin() as conn:
        conn.execute(
            text(
                """
                INSERT INTO panel_marks (
                    reg_no, panel_no, student_name, project_type, status,
                    scores, total_marks, remarks, updated_by, updated_at
                )
                VALUES (
                    :reg_no, :panel_no, :student_name, :project_type, :status,
                    CAST(:scores AS jsonb), :total_marks, :remarks, :updated_by, :updated_at
                )
                ON CONFLICT (reg_no) DO UPDATE SET
                    panel_no     = EXCLUDED.panel_no,
                    student_name = EXCLUDED.student_name,
                    project_type = EXCLUDED.project_type,
                    status       = EXCLUDED.status,
                    scores       = EXCLUDED.scores,
                    total_marks  = EXCLUDED.total_marks,
                    remarks      = EXCLUDED.remarks,
                    updated_by   = EXCLUDED.updated_by,
                    updated_at   = EXCLUDED.updated_at
                """
            ),
            {
                "reg_no": str(record["Reg_No"]).strip().upper(),
                "panel_no": str(record["Panel_No"]).strip(),
                "student_name": str(record["Student_Name"]).strip(),
                "project_type": str(record["Project_Type"]).strip(),
                "status": str(record["Status"]).strip().upper(),
                "scores": json.dumps(scores),
                "total_marks": str(record["Total_Marks"]),
                "remarks": str(record["Remarks"]).strip(),
                "updated_by": str(record["Updated_By"]),
                "updated_at": str(record["Updated_At"]),
            },
        )


def upsert_guide_mark(record: dict, scores: dict):
    with get_engine().begin() as conn:
        conn.execute(
            text(
                """
                INSERT INTO guide_marks (
                    reg_no, guide_erp, guide_name, panel_no, student_name,
                    project_type, status, scores, total_marks, remarks, updated_by, updated_at
                )
                VALUES (
                    :reg_no, :guide_erp, :guide_name, :panel_no, :student_name,
                    :project_type, :status, CAST(:scores AS jsonb), :total_marks, :remarks,
                    :updated_by, :updated_at
                )
                ON CONFLICT (reg_no) DO UPDATE SET
                    guide_erp    = EXCLUDED.guide_erp,
                    guide_name   = EXCLUDED.guide_name,
                    panel_no     = EXCLUDED.panel_no,
                    student_name = EXCLUDED.student_name,
                    project_type = EXCLUDED.project_type,
                    status       = EXCLUDED.status,
                    scores       = EXCLUDED.scores,
                    total_marks  = EXCLUDED.total_marks,
                    remarks      = EXCLUDED.remarks,
                    updated_by   = EXCLUDED.updated_by,
                    updated_at   = EXCLUDED.updated_at
                """
            ),
            {
                "reg_no": str(record["Reg_No"]).strip().upper(),
                "guide_erp": str(record["Guide_ERP"]).strip(),
                "guide_name": str(record["Guide_Name"]).strip(),
                "panel_no": str(record["Panel_No"]).strip(),
                "student_name": str(record["Student_Name"]).strip(),
                "project_type": str(record["Project_Type"]).strip(),
                "status": str(record["Status"]).strip().upper(),
                "scores": json.dumps(scores),
                "total_marks": str(record["Total_Marks"]),
                "remarks": str(record["Remarks"]).strip(),
                "updated_by": str(record["Updated_By"]),
                "updated_at": str(record["Updated_At"]),
            },
        )


# --- Submissions & Locks ---
def read_submitted_panels() -> pd.DataFrame:
    return _table_to_df(
        'SELECT panel_no AS "Panel_No", submitted_by AS "Submitted_By", '
        'submitted_at AS "Submitted_At", status AS "Status" FROM submitted_panels',
        default_cols=["Panel_No", "Submitted_By", "Submitted_At", "Status"],
    )


def submit_panel(panel_no: str, actor: str):
    now_str = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    with get_engine().begin() as conn:
        conn.execute(
            text(
                """
                INSERT INTO submitted_panels (panel_no, submitted_by, submitted_at, status)
                VALUES (:p, :actor, :ts, 'SUBMITTED')
                ON CONFLICT (panel_no) DO UPDATE SET
                    submitted_by = EXCLUDED.submitted_by,
                    submitted_at = EXCLUDED.submitted_at,
                    status = 'SUBMITTED'
                """
            ),
            {"p": panel_no, "actor": actor, "ts": now_str},
        )


def unlock_panel(panel_no: str):
    with get_engine().begin() as conn:
        conn.execute(text("DELETE FROM submitted_panels WHERE panel_no = :p"), {"p": panel_no})


def read_submitted_guides() -> pd.DataFrame:
    return _table_to_df(
        'SELECT guide_erp AS "Guide_ERP", guide_name AS "Guide_Name", '
        'submitted_by AS "Submitted_By", submitted_at AS "Submitted_At", status AS "Status" '
        'FROM submitted_guides',
        default_cols=["Guide_ERP", "Guide_Name", "Submitted_By", "Submitted_At", "Status"],
    )


def submit_guide(guide_erp: str, guide_name: str, actor: str):
    now_str = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    with get_engine().begin() as conn:
        conn.execute(
            text(
                """
                INSERT INTO submitted_guides (guide_erp, guide_name, submitted_by, submitted_at, status)
                VALUES (:g, :gn, :actor, :ts, 'SUBMITTED')
                ON CONFLICT (guide_erp) DO UPDATE SET
                    guide_name   = EXCLUDED.guide_name,
                    submitted_by = EXCLUDED.submitted_by,
                    submitted_at = EXCLUDED.submitted_at,
                    status       = 'SUBMITTED'
                """
            ),
            {"g": guide_erp, "gn": guide_name, "actor": actor, "ts": now_str},
        )


def unlock_guide(guide_erp: str):
    with get_engine().begin() as conn:
        conn.execute(text("DELETE FROM submitted_guides WHERE guide_erp = :g"), {"g": guide_erp})


# --- Audit Log & Reset ---
def append_audit(action: str, actor: str, panel: str = "", reg_no: str = "", details: str = ""):
    with get_engine().begin() as conn:
        conn.execute(
            text(
                """
                INSERT INTO audit_log (timestamp, action, actor, panel_no, reg_no, details)
                VALUES (:ts, :action, :actor, :panel, :reg, :details)
                """
            ),
            {
                "ts": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
                "action": action,
                "actor": actor,
                "panel": panel,
                "reg": reg_no,
                "details": details,
            },
        )


def read_audit_log() -> pd.DataFrame:
    return _table_to_df(
        'SELECT timestamp AS "Timestamp", action AS "Action", actor AS "Actor", '
        'panel_no AS "Panel_No", reg_no AS "Reg_No", details AS "Details" '
        'FROM audit_log ORDER BY id DESC LIMIT 200',
        default_cols=["Timestamp", "Action", "Actor", "Panel_No", "Reg_No", "Details"],
    )


def clear_all_marks_and_locks():
    with get_engine().begin() as conn:
        conn.execute(
            text("TRUNCATE TABLE panel_marks, guide_marks, submitted_panels, submitted_guides")
        )
