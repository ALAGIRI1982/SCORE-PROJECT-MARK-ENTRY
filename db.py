"""Supabase (PostgreSQL) database abstraction layer for VIT SCORE Portal."""
import json
import re
import pandas as pd
import streamlit as st
from sqlalchemy import create_engine, text


@st.cache_resource
def get_engine():
    db_url = str(st.secrets.get("DATABASE_URL", "")).strip()
    if not db_url:
        raise ValueError("DATABASE_URL is missing in Streamlit secrets (.streamlit/secrets.toml).")

    # Force psycopg2 driver (prevents SQLAlchemy 2.0 on Python 3.14 from importing psycopg3)
    if db_url.startswith("postgres://"):
        db_url = db_url.replace("postgres://", "postgresql+psycopg2://", 1)
    elif db_url.startswith("postgresql://"):
        db_url = db_url.replace("postgresql://", "postgresql+psycopg2://", 1)

    return create_engine(
        db_url,
        pool_pre_ping=True,
        pool_size=5,
        max_overflow=10,
        connect_args={"connect_timeout": 5},
    )


def _table_to_df(query: str, params: dict | None = None) -> pd.DataFrame:
    with get_engine().connect() as conn:
        result = conn.execute(text(query), params or {})
        rows = result.fetchall()
        cols = list(result.keys())
        return pd.DataFrame(rows, columns=cols)


def _expand_jsonb_scores(df: pd.DataFrame) -> pd.DataFrame:
    """Flatten JSONB `scores` column into top-level criterion columns for UI & Excel exports."""
    if df.empty or "scores" not in df.columns:
        return df
    expanded_rows = []
    for _, row in df.iterrows():
        base = row.drop("scores").to_dict()
        raw_scores = row.get("scores")
        if isinstance(raw_scores, str):
            try:
                raw_scores = json.loads(raw_scores)
            except Exception:
                raw_scores = {}
        if isinstance(raw_scores, dict):
            base.update(raw_scores)
        expanded_rows.append(base)
    return pd.DataFrame(expanded_rows)


def _safe_sql_alias(name: str) -> str:
    """Convert a criterion or project type name into a clean lowercase SQL identifier."""
    s = re.sub(r"[^a-zA-Z0-9]+", "_", str(name).strip()).strip("_").lower()
    return s or "criterion"


def rebuild_panel_marks_views():
    """Dynamically drop and recreate per-project-type SQL views from current panel_criteria."""
    crit_df = _table_to_df(
        "SELECT project_type, criterion_id, criterion_name "
        "FROM panel_criteria ORDER BY project_type, criterion_id"
    )
    if crit_df.empty:
        return

    with get_engine().begin() as conn:
        for proj_type, group in crit_df.groupby("project_type"):
            slug = _safe_sql_alias(proj_type)
            view_name = f"panel_marks_{slug}_view"

            score_cols = []
            for _, row in group.iterrows():
                raw_name = str(row["criterion_name"]).strip().replace("'", "''")
                alias = _safe_sql_alias(row["criterion_name"])
                score_cols.append(f"scores ->> '{raw_name}' AS \"{alias}\"")

            cols_sql = ",\n                        ".join(score_cols)
            pt_safe = str(proj_type).replace("'", "''")

            conn.execute(text(f"DROP VIEW IF EXISTS public.{view_name};"))
            conn.execute(
                text(
                    f"""
                    CREATE VIEW public.{view_name} AS
                    SELECT
                        panel_no,
                        reg_no,
                        student_name,
                        status,
                        total_marks,
                        {cols_sql},
                        remarks
                    FROM public.panel_marks
                    WHERE project_type = '{pt_safe}'
                    ORDER BY panel_no, reg_no;
                    """
                )
            )


# ---------------------------------------------------------
# READ HELPERS (CACHED FOR INSTANT UI RESPONSE)
# ---------------------------------------------------------
@st.cache_data(ttl=60, show_spinner=False)
def read_panels() -> pd.DataFrame:
    return _table_to_df(
        'SELECT panel_no AS "Panel_No", incharge_name AS "Incharge_Name", '
        'incharge_username AS "Incharge_Username", venue AS "Venue", slot AS "Slot" '
        "FROM panels ORDER BY panel_no"
    )


@st.cache_data(ttl=60, show_spinner=False)
def read_students(panel_no: str | None = None) -> pd.DataFrame:
    if panel_no is not None:
        return _table_to_df(
            'SELECT panel_no AS "Panel_No", reg_no AS "Reg_No", student_name AS "Student_Name", '
            'project_type AS "Project_Type", project_title AS "Project_Title", '
            'guide_erp AS "Guide_ERP", guide_name AS "Guide_Name" '
            "FROM students WHERE panel_no = :p ORDER BY reg_no",
            {"p": str(panel_no).strip()},
        )
    return _table_to_df(
        'SELECT panel_no AS "Panel_No", reg_no AS "Reg_No", student_name AS "Student_Name", '
        'project_type AS "Project_Type", project_title AS "Project_Title", '
        'guide_erp AS "Guide_ERP", guide_name AS "Guide_Name" '
        "FROM students ORDER BY panel_no, reg_no"
    )


@st.cache_data(ttl=60, show_spinner=False)
def read_criteria(is_guide: bool = False) -> pd.DataFrame:
    table = "guide_criteria" if is_guide else "panel_criteria"
    return _table_to_df(
        f'SELECT project_type AS "Project_Type", criterion_id AS "Criterion_ID", '
        f'criterion_name AS "Criterion_Name", max_marks AS "Max_Marks" '
        f"FROM {table} ORDER BY project_type, criterion_id"
    )


@st.cache_data(ttl=60, show_spinner=False)
def read_guides() -> pd.DataFrame:
    return _table_to_df(
        'SELECT guide_erp AS "Guide_ERP", guide_name AS "Guide_Name", '
        'guide_email AS "Guide_Email" FROM guides ORDER BY guide_erp'
    )


@st.cache_data(ttl=30, show_spinner=False)
def read_marks(project_type: str | None = None, is_guide: bool = False) -> pd.DataFrame:
    table = "guide_marks" if is_guide else "panel_marks"
    if is_guide:
        select_cols = (
            'guide_erp AS "Guide_ERP", guide_name AS "Guide_Name", panel_no AS "Panel_No", '
            'reg_no AS "Reg_No", student_name AS "Student_Name", project_type AS "Project_Type", '
            'status AS "Status", total_marks AS "Total_Marks", remarks AS "Remarks", '
            'updated_by AS "Updated_By", updated_at AS "Updated_At", scores'
        )
    else:
        select_cols = (
            'panel_no AS "Panel_No", reg_no AS "Reg_No", student_name AS "Student_Name", '
            'project_type AS "Project_Type", status AS "Status", total_marks AS "Total_Marks", '
            'remarks AS "Remarks", scores'
        )

    if project_type:
        df = _table_to_df(
            f"SELECT {select_cols} FROM {table} WHERE project_type = :pt ORDER BY panel_no, reg_no",
            {"pt": project_type},
        )
    else:
        df = _table_to_df(f"SELECT {select_cols} FROM {table} ORDER BY panel_no, reg_no")
    return _expand_jsonb_scores(df)


@st.cache_data(ttl=30, show_spinner=False)
def read_submitted_panels() -> pd.DataFrame:
    return _table_to_df(
        'SELECT panel_no AS "Panel_No", submitted_by AS "Submitted_By", '
        'submitted_at AS "Submitted_At" FROM submitted_panels ORDER BY panel_no'
    )


@st.cache_data(ttl=30, show_spinner=False)
def read_submitted_guides() -> pd.DataFrame:
    return _table_to_df(
        'SELECT guide_erp AS "Guide_ERP", guide_name AS "Guide_Name", '
        'submitted_by AS "Submitted_By", submitted_at AS "Submitted_At" '
        "FROM submitted_guides ORDER BY guide_erp"
    )


@st.cache_data(ttl=30, show_spinner=False)
def read_audit_log() -> pd.DataFrame:
    return _table_to_df(
        'SELECT id AS "ID", event_type AS "Event_Type", actor AS "Actor", '
        'panel_no AS "Panel_No", reg_no AS "Reg_No", details AS "Details", '
        'created_at AS "Created_At" FROM audit_log ORDER BY id DESC'
    )


@st.cache_data(ttl=30, show_spinner=False)
def is_guide_entry_enabled() -> bool:
    df = _table_to_df(
        "SELECT value FROM portal_settings WHERE setting_key = 'GUIDE_ENTRY_ENABLED'"
    )
    if df.empty:
        return False
    return str(df.iloc[0]["value"]).strip().lower() in ("true", "1", "yes", "enabled")


# ---------------------------------------------------------
# WRITE / UPSERT HELPERS (AUTO-CLEAR CACHE ON CHANGE)
# ---------------------------------------------------------
def set_guide_entry_enabled(enabled: bool, actor: str = "admin"):
    val = "true" if enabled else "false"
    with get_engine().begin() as conn:
        conn.execute(
            text(
                """
                INSERT INTO portal_settings (setting_key, value, updated_by, updated_at)
                VALUES ('GUIDE_ENTRY_ENABLED', :val, :actor, NOW())
                ON CONFLICT (setting_key) DO UPDATE
                SET value = EXCLUDED.value, updated_by = EXCLUDED.updated_by, updated_at = NOW()
                """
            ),
            {"val": val, "actor": actor},
        )
    st.cache_data.clear()


def upsert_panel_mark(record: dict, scores: dict):
    with get_engine().begin() as conn:
        conn.execute(
            text(
                """
                INSERT INTO panel_marks
                    (panel_no, reg_no, student_name, project_type, status, total_marks, remarks, scores)
                VALUES
                    (:panel_no, :reg_no, :student_name, :project_type, :status, :total_marks, :remarks, CAST(:scores AS JSONB))
                ON CONFLICT (reg_no) DO UPDATE SET
                    panel_no = EXCLUDED.panel_no,
                    student_name = EXCLUDED.student_name,
                    project_type = EXCLUDED.project_type,
                    status = EXCLUDED.status,
                    total_marks = EXCLUDED.total_marks,
                    remarks = EXCLUDED.remarks,
                    scores = EXCLUDED.scores
                """
            ),
            {
                "panel_no": str(record.get("Panel_No", "")),
                "reg_no": str(record.get("Reg_No", "")),
                "student_name": str(record.get("Student_Name", "")),
                "project_type": str(record.get("Project_Type", "")),
                "status": str(record.get("Status", "")),
                "total_marks": str(record.get("Total_Marks", "")),
                "remarks": str(record.get("Remarks", "")),
                "scores": json.dumps(scores),
            },
        )
    read_marks.clear()


def upsert_guide_mark(record: dict, scores: dict):
    with get_engine().begin() as conn:
        conn.execute(
            text(
                """
                INSERT INTO guide_marks
                    (guide_erp, guide_name, panel_no, reg_no, student_name, project_type, status, total_marks, remarks, updated_by, updated_at, scores)
                VALUES
                    (:guide_erp, :guide_name, :panel_no, :reg_no, :student_name, :project_type, :status, :total_marks, :remarks, :updated_by, :updated_at, CAST(:scores AS JSONB))
                ON CONFLICT (reg_no) DO UPDATE SET
                    guide_erp = EXCLUDED.guide_erp,
                    guide_name = EXCLUDED.guide_name,
                    panel_no = EXCLUDED.panel_no,
                    student_name = EXCLUDED.student_name,
                    project_type = EXCLUDED.project_type,
                    status = EXCLUDED.status,
                    total_marks = EXCLUDED.total_marks,
                    remarks = EXCLUDED.remarks,
                    updated_by = EXCLUDED.updated_by,
                    updated_at = EXCLUDED.updated_at,
                    scores = EXCLUDED.scores
                """
            ),
            {
                "guide_erp": str(record.get("Guide_ERP", "")),
                "guide_name": str(record.get("Guide_Name", "")),
                "panel_no": str(record.get("Panel_No", "")),
                "reg_no": str(record.get("Reg_No", "")),
                "student_name": str(record.get("Student_Name", "")),
                "project_type": str(record.get("Project_Type", "")),
                "status": str(record.get("Status", "")),
                "total_marks": str(record.get("Total_Marks", "")),
                "remarks": str(record.get("Remarks", "")),
                "updated_by": str(record.get("Updated_By", "")),
                "updated_at": str(record.get("Updated_At", "")),
                "scores": json.dumps(scores),
            },
        )
    read_marks.clear()


def submit_panel(panel_no: str, submitted_by: str):
    with get_engine().begin() as conn:
        conn.execute(
            text(
                """
                INSERT INTO submitted_panels (panel_no, submitted_by, submitted_at)
                VALUES (:panel_no, :submitted_by, NOW())
                ON CONFLICT (panel_no) DO UPDATE
                SET submitted_by = EXCLUDED.submitted_by, submitted_at = NOW()
                """
            ),
            {"panel_no": str(panel_no), "submitted_by": str(submitted_by)},
        )
    read_submitted_panels.clear()


def unlock_panel(panel_no: str):
    with get_engine().begin() as conn:
        conn.execute(
            text("DELETE FROM submitted_panels WHERE panel_no = :panel_no"),
            {"panel_no": str(panel_no)},
        )
    read_submitted_panels.clear()


def submit_guide(guide_erp: str, guide_name: str, submitted_by: str):
    with get_engine().begin() as conn:
        conn.execute(
            text(
                """
                INSERT INTO submitted_guides (guide_erp, guide_name, submitted_by, submitted_at)
                VALUES (:guide_erp, :guide_name, :submitted_by, NOW())
                ON CONFLICT (guide_erp) DO UPDATE
                SET guide_name = EXCLUDED.guide_name, submitted_by = EXCLUDED.submitted_by, submitted_at = NOW()
                """
            ),
            {
                "guide_erp": str(guide_erp),
                "guide_name": str(guide_name),
                "submitted_by": str(submitted_by),
            },
        )
    read_submitted_guides.clear()


def unlock_guide(guide_erp: str):
    with get_engine().begin() as conn:
        conn.execute(
            text("DELETE FROM submitted_guides WHERE guide_erp = :guide_erp"),
            {"guide_erp": str(guide_erp)},
        )
    read_submitted_guides.clear()


def append_audit(event_type: str, actor: str, panel_no: str, reg_no: str, details: str):
    with get_engine().begin() as conn:
        conn.execute(
            text(
                """
                INSERT INTO audit_log (event_type, actor, panel_no, reg_no, details, created_at)
                VALUES (:event_type, :actor, :panel_no, :reg_no, :details, NOW())
                """
            ),
            {
                "event_type": str(event_type),
                "actor": str(actor),
                "panel_no": str(panel_no),
                "reg_no": str(reg_no),
                "details": str(details),
            },
        )
    read_audit_log.clear()


def replace_table_df(table_name: str, df: pd.DataFrame):
    """Replace contents of a master configuration table (panels, students, panel_criteria, guide_criteria, guides)."""
    allowed_tables = {"panels", "students", "panel_criteria", "guide_criteria", "guides"}
    if table_name not in allowed_tables:
        raise ValueError(f"Table '{table_name}' is not allowed for replacement.")

    clean_df = df.copy()
    clean_df.columns = [c.strip().lower() for c in clean_df.columns]
    with get_engine().begin() as conn:
        conn.execute(text(f"TRUNCATE TABLE {table_name}"))
        if not clean_df.empty:
            clean_df.to_sql(table_name, conn, if_exists="append", index=False)

    if table_name == "panel_criteria":
        rebuild_panel_marks_views()
    st.cache_data.clear()


def clear_all_marks_and_locks():
    with get_engine().begin() as conn:
        conn.execute(text("TRUNCATE TABLE panel_marks"))
        conn.execute(text("TRUNCATE TABLE guide_marks"))
        conn.execute(text("TRUNCATE TABLE submitted_panels"))
        conn.execute(text("TRUNCATE TABLE submitted_guides"))
    st.cache_data.clear()
