"""Supabase (PostgreSQL) database abstraction layer for VIT SCORE Portal (4-Mark System)."""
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


def _quote_ident(ident: str) -> str:
    if not re.fullmatch(r"[a-zA-Z_][a-zA-Z0-9_]*", ident):
        raise ValueError(f"Unsafe SQL identifier: {ident!r}")
    return f'"{ident}"'


def _to_optional_float(val) -> float | None:
    if val is None or (isinstance(val, float) and pd.isna(val)):
        return None
    s = str(val).strip()
    if not s or s.upper() == "AB":
        return None
    try:
        return float(s)
    except (TypeError, ValueError):
        return None


def _to_optional_timestamp(val) -> str | None:
    if val is None or (isinstance(val, float) and pd.isna(val)):
        return None
    s = str(val).strip()
    return s or None


def _expand_jsonb_scores(df: pd.DataFrame) -> pd.DataFrame:
    """Flatten JSONB `scores` column into top-level criterion columns for UI & Excel exports."""
    if df.empty or "scores" not in df.columns:
        return df
    expanded_rows = []
    base_cols = set(df.columns) - {"scores"}
    for _, row in df.iterrows():
        base = row.drop("scores").to_dict()
        raw_scores = row.get("scores")
        if isinstance(raw_scores, str):
            try:
                raw_scores = json.loads(raw_scores)
            except Exception:
                raw_scores = {}
        if isinstance(raw_scores, dict):
            for k, v in raw_scores.items():
                target_key = f"score_{k}" if k in base_cols else k
                base[target_key] = v
        expanded_rows.append(base)
    return pd.DataFrame(expanded_rows)


def _safe_sql_alias(name: str) -> str:
    """Convert a criterion, review, or project type name into a clean lowercase SQL identifier."""
    s = re.sub(r"[^a-zA-Z0-9]+", "_", str(name).strip()).strip("_").lower()
    if not s or s[0].isdigit():
        s = f"c_{s}" if s else "criterion"
    return s


# ---------------------------------------------------------
# GLOBAL ADMIN SETTINGS
# ---------------------------------------------------------
@st.cache_data(ttl=30, show_spinner=False)
def get_active_review() -> str:
    df = _table_to_df(
        "SELECT value FROM portal_settings WHERE setting_key = 'ACTIVE_REVIEW'"
    )
    if df.empty or not str(df.iloc[0]["value"]).strip():
        return "Review 1"
    return str(df.iloc[0]["value"]).strip()


def set_active_review(review_name: str, actor: str = "admin"):
    with get_engine().begin() as conn:
        conn.execute(
            text(
                """
                INSERT INTO portal_settings (setting_key, value, updated_by, updated_at)
                VALUES ('ACTIVE_REVIEW', :val, :actor, NOW())
                ON CONFLICT (setting_key) DO UPDATE
                SET value = EXCLUDED.value, updated_by = EXCLUDED.updated_by, updated_at = NOW()
                """
            ),
            {"val": str(review_name).strip(), "actor": actor},
        )
    get_active_review.clear()
    read_criteria.clear()
    read_marks.clear()
    read_submitted_panels.clear()
    read_consolidated_summary.clear()


@st.cache_data(ttl=30, show_spinner=False)
def is_guide_entry_enabled() -> bool:
    df = _table_to_df(
        "SELECT value FROM portal_settings WHERE setting_key = 'GUIDE_ENTRY_ENABLED'"
    )
    if df.empty:
        return False
    return str(df.iloc[0]["value"]).strip().lower() in ("true", "1", "yes", "enabled")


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
    is_guide_entry_enabled.clear()


# ---------------------------------------------------------
# DYNAMIC SQL VIEWS (PANEL, GUIDE, & CONSOLIDATED SUMMARY)
# ---------------------------------------------------------
def rebuild_panel_marks_views(review_name: str | None = None):
    """Create/refresh Excel-style SQL views for panel_marks for the given (or active) review."""
    rname = review_name or get_active_review()
    crit_df = _table_to_df(
        "SELECT project_type, criterion_id, criterion_name "
        "FROM panel_criteria WHERE review_name = :rn ORDER BY project_type, criterion_id",
        {"rn": rname},
    )
    if crit_df.empty:
        return

    r_slug = _safe_sql_alias(rname)

    with get_engine().begin() as conn:
        for proj_type, group in crit_df.groupby("project_type"):
            p_slug = _safe_sql_alias(proj_type)
            view_name = _quote_ident(f"panel_marks_{r_slug}_{p_slug}_view")

            score_cols = []
            for _, row in group.iterrows():
                raw_name = str(row["criterion_name"]).strip()
                alias = _quote_ident(_safe_sql_alias(raw_name))
                score_cols.append(f"scores ->> :crit_{alias} AS {alias}")

            # Build parameterized JSONB key extraction safely using literal SQL-escaped keys
            # (PostgreSQL CREATE VIEW does not support bind parameters).
            escaped_cols = []
            for _, row in group.iterrows():
                raw_name = str(row["criterion_name"]).strip().replace("'", "''")
                alias = _quote_ident(_safe_sql_alias(row["criterion_name"]))
                escaped_cols.append(f"scores ->> '{raw_name}' AS {alias}")

            cols_sql = ",\n                        ".join(escaped_cols)
            rn_safe = str(rname).replace("'", "''")
            pt_safe = str(proj_type).replace("'", "''")

            conn.execute(text(f"DROP VIEW IF EXISTS public.{view_name};"))
            conn.execute(
                text(
                    f"""
                    CREATE VIEW public.{view_name} AS
                    SELECT
                        review_name,
                        panel_no,
                        reg_no,
                        student_name,
                        status,
                        total_marks,
                        {cols_sql},
                        remarks
                    FROM public.panel_marks
                    WHERE review_name = '{rn_safe}'
                      AND project_type = '{pt_safe}'
                    ORDER BY panel_no, reg_no;
                    """
                )
            )


def rebuild_guide_marks_views():
    """Create/refresh Excel-style SQL views for guide_marks per project_type."""
    crit_df = _table_to_df(
        "SELECT project_type, criterion_id, criterion_name "
        "FROM guide_criteria ORDER BY project_type, criterion_id"
    )
    if crit_df.empty:
        return

    with get_engine().begin() as conn:
        for proj_type, group in crit_df.groupby("project_type"):
            p_slug = _safe_sql_alias(proj_type)
            view_name = _quote_ident(f"guide_marks_{p_slug}_view")

            escaped_cols = []
            for _, row in group.iterrows():
                raw_name = str(row["criterion_name"]).strip().replace("'", "''")
                alias = _quote_ident(_safe_sql_alias(raw_name))
                escaped_cols.append(f"scores ->> '{raw_name}' AS {alias}")

            cols_sql = ",\n                        ".join(escaped_cols)
            pt_safe = str(proj_type).replace("'", "''")

            conn.execute(text(f"DROP VIEW IF EXISTS public.{view_name};"))
            conn.execute(
                text(
                    f"""
                    CREATE VIEW public.{view_name} AS
                    SELECT
                        guide_erp,
                        guide_name,
                        panel_no,
                        reg_no,
                        student_name,
                        status,
                        total_marks,
                        {cols_sql},
                        remarks
                    FROM public.guide_marks
                    WHERE project_type = '{pt_safe}'
                    ORDER BY guide_erp, reg_no;
                    """
                )
            )


def rebuild_consolidated_summary_view():
    """Rebuild student_all_four_marks_view with R1/R2/Final totals + every Guide rubric column."""
    g_crit_df = _table_to_df(
        "SELECT DISTINCT criterion_id, criterion_name "
        "FROM guide_criteria ORDER BY criterion_id, criterion_name"
    )

    guide_cols = []
    for _, row in g_crit_df.iterrows():
        raw_name = str(row["criterion_name"]).strip().replace("'", "''")
        alias = _quote_ident(f"guide_{_safe_sql_alias(row['criterion_name'])}")
        guide_cols.append(f"gm.scores ->> '{raw_name}' AS {alias}")

    guide_cols_sql = (",\n                        " + ",\n                        ".join(guide_cols)) if guide_cols else ""

    sql = f"""
        DROP VIEW IF EXISTS public.student_all_four_marks_view;
        CREATE VIEW public.student_all_four_marks_view AS
        SELECT
            s.panel_no,
            s.reg_no,
            s.student_name,
            s.project_type,
            r1.total_marks AS review_1_total,
            r2.total_marks AS review_2_total,
            fr.total_marks AS final_review_total{guide_cols_sql},
            gm.total_marks AS guide_marks_total
        FROM public.students s
        LEFT JOIN public.panel_marks r1
            ON s.reg_no = r1.reg_no AND r1.review_name = 'Review 1'
        LEFT JOIN public.panel_marks r2
            ON s.reg_no = r2.reg_no AND r2.review_name = 'Review 2'
        LEFT JOIN public.panel_marks fr
            ON s.reg_no = fr.reg_no AND fr.review_name = 'Final Review'
        LEFT JOIN public.guide_marks gm
            ON s.reg_no = gm.reg_no
        ORDER BY s.panel_no, s.reg_no;
    """
    with get_engine().begin() as conn:
        conn.execute(text(sql))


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
def _read_panel_criteria_cached(review_name: str) -> pd.DataFrame:
    return _table_to_df(
        'SELECT project_type AS "Project_Type", criterion_id AS "Criterion_ID", '
        'criterion_name AS "Criterion_Name", max_marks AS "Max_Marks", '
        'review_name AS "Review_Name" '
        "FROM panel_criteria WHERE review_name = :rn ORDER BY project_type, criterion_id",
        {"rn": review_name},
    )


@st.cache_data(ttl=60, show_spinner=False)
def _read_guide_criteria_cached() -> pd.DataFrame:
    return _table_to_df(
        'SELECT project_type AS "Project_Type", criterion_id AS "Criterion_ID", '
        'criterion_name AS "Criterion_Name", max_marks AS "Max_Marks" '
        "FROM guide_criteria ORDER BY project_type, criterion_id"
    )


def read_criteria(is_guide: bool = False, review_name: str | None = None) -> pd.DataFrame:
    if is_guide:
        return _read_guide_criteria_cached()
    rname = review_name or get_active_review()
    return _read_panel_criteria_cached(rname)


read_criteria.clear = lambda: (
    _read_panel_criteria_cached.clear(),
    _read_guide_criteria_cached.clear(),
)


@st.cache_data(ttl=60, show_spinner=False)
def read_guides() -> pd.DataFrame:
    return _table_to_df(
        'SELECT guide_erp AS "Guide_ERP", guide_name AS "Guide_Name", '
        'guide_email AS "Guide_Email" FROM guides ORDER BY guide_erp'
    )


@st.cache_data(ttl=30, show_spinner=False)
def _read_guide_marks_cached(project_type: str | None = None) -> pd.DataFrame:
    select_cols = (
        'guide_erp AS "Guide_ERP", guide_name AS "Guide_Name", '
        'panel_no AS "Panel_No", reg_no AS "Reg_No", student_name AS "Student_Name", '
        'project_type AS "Project_Type", status AS "Status", total_marks AS "Total_Marks", '
        'remarks AS "Remarks", updated_by AS "Updated_By", updated_at AS "Updated_At", scores'
    )
    if project_type:
        df = _table_to_df(
            f"SELECT {select_cols} FROM guide_marks WHERE project_type = :pt ORDER BY panel_no, reg_no",
            {"pt": project_type},
        )
    else:
        df = _table_to_df(f"SELECT {select_cols} FROM guide_marks ORDER BY panel_no, reg_no")
    return _expand_jsonb_scores(df)


@st.cache_data(ttl=30, show_spinner=False)
def _read_panel_marks_cached(review_name: str, project_type: str | None = None) -> pd.DataFrame:
    select_cols = (
        'review_name AS "Review_Name", panel_no AS "Panel_No", reg_no AS "Reg_No", '
        'student_name AS "Student_Name", project_type AS "Project_Type", '
        'status AS "Status", total_marks AS "Total_Marks", remarks AS "Remarks", scores'
    )
    if project_type:
        df = _table_to_df(
            f"SELECT {select_cols} FROM panel_marks "
            f"WHERE review_name = :rn AND project_type = :pt ORDER BY panel_no, reg_no",
            {"rn": review_name, "pt": project_type},
        )
    else:
        df = _table_to_df(
            f"SELECT {select_cols} FROM panel_marks WHERE review_name = :rn ORDER BY panel_no, reg_no",
            {"rn": review_name},
        )
    return _expand_jsonb_scores(df)


def read_marks(
    project_type: str | None = None,
    is_guide: bool = False,
    review_name: str | None = None,
) -> pd.DataFrame:
    if is_guide:
        return _read_guide_marks_cached(project_type)
    rname = review_name or get_active_review()
    return _read_panel_marks_cached(rname, project_type)


read_marks.clear = lambda: (
    _read_guide_marks_cached.clear(),
    _read_panel_marks_cached.clear(),
)


@st.cache_data(ttl=30, show_spinner=False)
def read_consolidated_summary() -> pd.DataFrame:
    return _table_to_df("SELECT * FROM public.student_all_four_marks_view")


@st.cache_data(ttl=30, show_spinner=False)
def _read_submitted_panels_cached(review_name: str) -> pd.DataFrame:
    return _table_to_df(
        'SELECT panel_no AS "Panel_No", submitted_by AS "Submitted_By", '
        'submitted_at AS "Submitted_At", review_name AS "Review_Name" '
        "FROM submitted_panels WHERE review_name = :rn ORDER BY panel_no",
        {"rn": review_name},
    )


def read_submitted_panels(review_name: str | None = None) -> pd.DataFrame:
    rname = review_name or get_active_review()
    return _read_submitted_panels_cached(rname)


read_submitted_panels.clear = _read_submitted_panels_cached.clear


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


# ---------------------------------------------------------
# WRITE / UPSERT HELPERS
# ---------------------------------------------------------
def upsert_panel_mark(record: dict, scores: dict, review_name: str | None = None):
    rname = review_name or get_active_review()
    status = str(record.get("Status", "")).strip().upper()
    total_marks = None if status == "AB" else _to_optional_float(record.get("Total_Marks"))
    with get_engine().begin() as conn:
        conn.execute(
            text(
                """
                INSERT INTO panel_marks
                    (review_name, panel_no, reg_no, student_name, project_type, status, total_marks, remarks, scores)
                VALUES
                    (:review_name, :panel_no, :reg_no, :student_name, :project_type, :status, :total_marks, :remarks, CAST(:scores AS JSONB))
                ON CONFLICT (reg_no, review_name) DO UPDATE SET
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
                "review_name": rname,
                "panel_no": str(record.get("Panel_No", "")),
                "reg_no": str(record.get("Reg_No", "")),
                "student_name": str(record.get("Student_Name", "")),
                "project_type": str(record.get("Project_Type", "")),
                "status": status,
                "total_marks": total_marks,
                "remarks": str(record.get("Remarks", "")),
                "scores": json.dumps(scores),
            },
        )
    read_marks.clear()
    read_consolidated_summary.clear()


def upsert_guide_mark(record: dict, scores: dict):
    status = str(record.get("Status", "")).strip().upper()
    total_marks = None if status == "AB" else _to_optional_float(record.get("Total_Marks"))
    updated_at = _to_optional_timestamp(record.get("Updated_At"))
    with get_engine().begin() as conn:
        conn.execute(
            text(
                """
                INSERT INTO guide_marks
                    (guide_erp, guide_name, panel_no, reg_no, student_name, project_type, status, total_marks, remarks, updated_by, updated_at, scores)
                VALUES
                    (:guide_erp, :guide_name, :panel_no, :reg_no, :student_name, :project_type, :status, :total_marks, :remarks, :updated_by, COALESCE(CAST(:updated_at AS TIMESTAMPTZ), NOW()), CAST(:scores AS JSONB))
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
                "status": status,
                "total_marks": total_marks,
                "remarks": str(record.get("Remarks", "")),
                "updated_by": str(record.get("Updated_By", "")),
                "updated_at": updated_at,
                "scores": json.dumps(scores),
            },
        )
    read_marks.clear()
    read_consolidated_summary.clear()


def submit_panel(panel_no: str, submitted_by: str, review_name: str | None = None):
    rname = review_name or get_active_review()
    with get_engine().begin() as conn:
        conn.execute(
            text(
                """
                INSERT INTO submitted_panels (panel_no, review_name, submitted_by, submitted_at)
                VALUES (:panel_no, :review_name, :submitted_by, NOW())
                ON CONFLICT (panel_no, review_name) DO UPDATE
                SET submitted_by = EXCLUDED.submitted_by, submitted_at = NOW()
                """
            ),
            {"panel_no": str(panel_no), "review_name": rname, "submitted_by": str(submitted_by)},
        )
    read_submitted_panels.clear()


def unlock_panel(panel_no: str, review_name: str | None = None):
    rname = review_name or get_active_review()
    with get_engine().begin() as conn:
        conn.execute(
            text("DELETE FROM submitted_panels WHERE panel_no = :panel_no AND review_name = :rn"),
            {"panel_no": str(panel_no), "rn": rname},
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


def replace_table_df(table_name: str, df: pd.DataFrame, review_name: str | None = None):
    """Replace master tables. Panel criteria is scoped per review; guide criteria rebuilds views."""
    allowed_tables = {"panels", "students", "panel_criteria", "guide_criteria", "guides"}
    if table_name not in allowed_tables:
        raise ValueError(f"Table '{table_name}' is not allowed for replacement.")
    quoted_table = _quote_ident(table_name)

    clean_df = df.copy()
    clean_df.columns = [c.strip().lower() for c in clean_df.columns]

    if table_name == "panel_criteria":
        rname = review_name or get_active_review()
        clean_df["review_name"] = rname
        with get_engine().begin() as conn:
            conn.execute(text("DELETE FROM panel_criteria WHERE review_name = :rn"), {"rn": rname})
            if not clean_df.empty:
                clean_df.to_sql(
                    "panel_criteria", conn, if_exists="append", index=False, method="multi", chunksize=500
                )
        rebuild_panel_marks_views(rname)
        read_criteria.clear()
        read_consolidated_summary.clear()

    elif table_name == "guide_criteria":
        with get_engine().begin() as conn:
            conn.execute(text(f"TRUNCATE TABLE {quoted_table}"))
            if not clean_df.empty:
                clean_df.to_sql(
                    "guide_criteria", conn, if_exists="append", index=False, method="multi", chunksize=500
                )
        rebuild_guide_marks_views()
        rebuild_consolidated_summary_view()
        read_criteria.clear()
        read_consolidated_summary.clear()

    else:
        with get_engine().begin() as conn:
            conn.execute(text(f"TRUNCATE TABLE {quoted_table}"))
            if not clean_df.empty:
                clean_df.to_sql(
                    table_name, conn, if_exists="append", index=False, method="multi", chunksize=500
                )
        if table_name == "panels":
            read_panels.clear()
        elif table_name == "students":
            read_students.clear()
            read_consolidated_summary.clear()
        elif table_name == "guides":
            read_guides.clear()


def clear_all_marks_and_locks(review_name: str | None = None):
    """Clear marks & locks. If review_name is passed, only clears that panel review."""
    with get_engine().begin() as conn:
        if review_name:
            conn.execute(text("DELETE FROM panel_marks WHERE review_name = :rn"), {"rn": review_name})
            conn.execute(text("DELETE FROM submitted_panels WHERE review_name = :rn"), {"rn": review_name})
        else:
            conn.execute(text("TRUNCATE TABLE panel_marks"))
            conn.execute(text("TRUNCATE TABLE guide_marks"))
            conn.execute(text("TRUNCATE TABLE submitted_panels"))
            conn.execute(text("TRUNCATE TABLE submitted_guides"))
    read_marks.clear()
    read_submitted_panels.clear()
    read_submitted_guides.clear()
    read_consolidated_summary.clear()
