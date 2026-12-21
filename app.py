"""VIT SCORE unified Streamlit portal — single banner, reliable logo, high contrast.

Run with: streamlit run app.py
The two application modules remain separate pages and retain separate data stores.
"""
import base64
import mimetypes
from pathlib import Path
import streamlit as st

st.set_page_config(
    page_title="VIT SCORE | Integrated Project Portal",
    page_icon="🎓",
    layout="wide",
    initial_sidebar_state="expanded",
)

st.session_state["_unified_banner_active"] = True


def _find_logo_path() -> Path | None:
    """Locate the official VIT logo file across common project paths."""
    for candidate in (
        Path("assets/logo_2.jpg"),
        Path("assets/logo.jpg"),
        Path("assets/logo_2.png"),
        Path("assets/logo.png"),
        Path("logo_2.jpg"),
        Path("logo.jpg"),
    ):
        if candidate.exists() and candidate.stat().st_size > 0:
            return candidate
    return None


def _load_logo_data_uri(logo_path: Path | None) -> str:
    """Return a data URI for optional CSS/HTML use."""
    if logo_path is None:
        return ""
    mime = mimetypes.guess_type(logo_path.name)[0] or "image/jpeg"
    encoded = base64.b64encode(logo_path.read_bytes()).decode("ascii")
    return f"data:{mime};base64,{encoded}"


logo_path = _find_logo_path()
_ = _load_logo_data_uri(logo_path)

st.markdown(
    """
    <style>
    @import url('https://fonts.googleapis.com/css2?family=Plus+Jakarta+Sans:wght@400;500;600;700;800&display=swap');

    :root {
        --glass-bg: rgba(255, 255, 255, 0.88);
        --glass-border: rgba(255, 255, 255, 0.75);
        --text-main: #0f172a;
    }

    html, body, [data-testid="stAppViewContainer"] {
        font-family: 'Plus Jakarta Sans', sans-serif;
        background:
            radial-gradient(circle at 12% 14%, rgba(34, 211, 238, 0.22), transparent 36%),
            radial-gradient(circle at 88% 18%, rgba(168, 85, 247, 0.22), transparent 38%),
            radial-gradient(circle at 50% 92%, rgba(244, 63, 94, 0.14), transparent 44%),
            linear-gradient(145deg, #f5f7ff 0%, #eef2ff 48%, #fdf2f8 100%);
        color: var(--text-main);
    }

    [data-testid="stHeader"] {
        background: rgba(255, 255, 255, 0.65);
        backdrop-filter: blur(12px);
    }

    /* High-contrast sidebar + st.navigation + headings + collapse control */
    [data-testid="stSidebar"] {
        background: linear-gradient(180deg, #0b1126 0%, #1b1749 55%, #2d0f3e 100%) !important;
        border-right: 1px solid rgba(255, 255, 255, 0.16);
    }
    [data-testid="stSidebar"] [data-testid="stSidebarNav"] {
        padding-top: 0.6rem;
    }
    [data-testid="stSidebar"] [data-testid="stSidebarNav"] > ul > div:first-child,
    [data-testid="stSidebar"] [data-testid="stSidebarNav"] li:first-child > div,
    [data-testid="stSidebar"] [data-testid="stSidebarNavSectionHeader"],
    [data-testid="stSidebar"] [data-testid="stSidebarNav"] h2,
    [data-testid="stSidebar"] [data-testid="stSidebarNav"] h3 {
        color: #e2e8f0 !important;
        -webkit-text-fill-color: #e2e8f0 !important;
        font-size: 0.78rem !important;
        font-weight: 700 !important;
        letter-spacing: 0.09em !important;
        opacity: 1 !important;
    }
    [data-testid="stSidebar"] h1,
    [data-testid="stSidebar"] h2,
    [data-testid="stSidebar"] h3,
    [data-testid="stSidebar"] [data-testid="stHeading"],
    [data-testid="stSidebar"] [data-testid="stHeading"] *,
    [data-testid="stSidebar"] [data-testid="stMarkdownContainer"] h1,
    [data-testid="stSidebar"] [data-testid="stMarkdownContainer"] h2,
    [data-testid="stSidebar"] [data-testid="stMarkdownContainer"] h3,
    [data-testid="stSidebar"] [data-testid="stMarkdownContainer"] p,
    [data-testid="stSidebar"] [data-testid="stSidebarNav"] p,
    [data-testid="stSidebar"] [data-testid="stSidebarNav"] span,
    [data-testid="stSidebar"] [data-testid="stSidebarNavLink"],
    [data-testid="stSidebar"] [data-testid="stSidebarNavLink"] *,
    [data-testid="stSidebar"] [data-testid="stWidgetLabel"],
    [data-testid="stSidebar"] [data-testid="stWidgetLabel"] *,
    [data-testid="stSidebar"] [data-testid="stRadio"] label,
    [data-testid="stSidebar"] [data-testid="stRadio"] label * {
        color: #ffffff !important;
        -webkit-text-fill-color: #ffffff !important;
        opacity: 1 !important;
    }
    [data-testid="stSidebarCollapseButton"],
    [data-testid="stSidebarCollapseButton"] button,
    [data-testid="stSidebarCollapseButton"] svg,
    [data-testid="stSidebar"] [data-testid="baseButton-headerNoPadding"] svg,
    [data-testid="stSidebar"] [data-testid="stSidebarNavLink"] svg {
        color: #f8fafc !important;
        fill: #f8fafc !important;
        opacity: 1 !important;
    }
    [data-testid="stSidebar"] [data-testid="stSidebarNavLink"] {
        border-radius: 12px;
        margin: 0.25rem 0.55rem;
        padding: 0.58rem 0.85rem;
        transition: all 0.2s ease;
    }
    [data-testid="stSidebar"] [data-testid="stSidebarNavLink"]:hover {
        background: rgba(255, 255, 255, 0.16) !important;
        transform: translateX(3px);
    }
    [data-testid="stSidebar"] [data-testid="stSidebarNavLink"][aria-current="page"] {
        background: linear-gradient(90deg, rgba(34, 211, 238, 0.34), rgba(168, 85, 247, 0.42)) !important;
        border: 1px solid rgba(255, 255, 255, 0.32);
        box-shadow: 0 6px 18px rgba(9, 13, 30, 0.45);
    }

    /* Single aurora banner container via Streamlit vertical block marker */
    .vit-banner-anchor {
        display: none;
    }
    [data-testid="stVerticalBlock"]:has(.vit-banner-anchor) {
        background: linear-gradient(125deg, #090f24 0%, #1d4ed8 38%, #7c3aed 72%, #be185d 100%);
        background-size: 200% 200%;
        animation: auroraFlow 14s ease infinite;
        border-radius: 22px;
        padding: 1.15rem 1.5rem;
        margin-bottom: 1.15rem;
        box-shadow: 0 16px 36px rgba(15, 23, 42, 0.22);
        border: 1px solid rgba(255, 255, 255, 0.3);
    }
    @keyframes auroraFlow {
        0%   { background-position: 0% 50%; }
        50%  { background-position: 100% 50%; }
        100% { background-position: 0% 50%; }
    }
    .vit-logo-card {
        background: #ffffff;
        border-radius: 16px;
        padding: 8px 12px;
        box-shadow: 0 8px 20px rgba(0, 0, 0, 0.28);
        display: flex;
        align-items: center;
        justify-content: center;
        min-height: 76px;
    }
    .vit-logo-card [data-testid="stImage"],
    .vit-logo-card img {
        max-height: 68px !important;
        width: auto !important;
        object-fit: contain !important;
        margin: 0 auto !important;
    }
    .vit-kicker {
        display: inline-block;
        font-size: 0.7rem;
        font-weight: 700;
        letter-spacing: 0.1em;
        text-transform: uppercase;
        color: #67e8f9 !important;
        -webkit-text-fill-color: #67e8f9 !important;
        background: rgba(9, 13, 30, 0.72);
        border: 1px solid rgba(103, 232, 249, 0.45);
        padding: 0.18rem 0.65rem;
        border-radius: 999px;
        margin-bottom: 0.3rem;
    }
    .vit-title {
        margin: 0;
        font-size: 1.9rem;
        font-weight: 800;
        line-height: 1.12;
        color: #ffffff !important;
        -webkit-text-fill-color: #ffffff !important;
        letter-spacing: -0.02em;
        text-shadow: 0 2px 12px rgba(0, 0, 0, 0.4);
    }
    .vit-sub {
        margin: 0.28rem 0 0 0;
        font-size: 0.92rem;
        font-weight: 500;
        color: #f1f5f9 !important;
        -webkit-text-fill-color: #f1f5f9 !important;
        white-space: nowrap;
        overflow: hidden;
        text-overflow: ellipsis;
    }
    .vit-status-pill {
        display: inline-block;
        white-space: nowrap;
        font-size: 0.84rem;
        font-weight: 600;
        color: #ffffff !important;
        -webkit-text-fill-color: #ffffff !important;
        background: rgba(9, 13, 30, 0.85);
        border: 1px solid rgba(255, 255, 255, 0.32);
        padding: 0.65rem 1.05rem;
        border-radius: 999px;
    }
    .vit-status-pill .gold {
        color: #fde047 !important;
        -webkit-text-fill-color: #fde047 !important;
        font-weight: 700;
    }

    /* Glassy cards & buttons */
    [data-testid="stMetric"], .stExpander, div[data-testid="stForm"] {
        background: var(--glass-bg) !important;
        backdrop-filter: blur(14px);
        border: 1px solid var(--glass-border) !important;
        border-radius: 16px !important;
        box-shadow: 0 8px 24px rgba(15, 23, 42, 0.06);
    }
    .stButton > button, .stFormSubmitButton > button {
        border-radius: 12px !important;
        border: 0 !important;
        font-weight: 600 !important;
        color: #ffffff !important;
        background: linear-gradient(135deg, #2563eb 0%, #7c3aed 55%, #db2777 100%) !important;
        box-shadow: 0 8px 20px rgba(124, 58, 237, 0.25);
    }
    </style>
    """,
    unsafe_allow_html=True,
)

with st.container():
    st.markdown('<span class="vit-banner-anchor"></span>', unsafe_allow_html=True)
    col_logo, col_title, col_status = st.columns([1.8, 6.2, 2.5], vertical_alignment="center")

    with col_logo:
        st.markdown('<div class="vit-logo-card">', unsafe_allow_html=True)
        if logo_path is not None:
            st.image(str(logo_path), use_container_width=True)
        else:
            st.markdown(
                '<div style="font-weight:800;font-size:1.35rem;color:#0f172a;">VIT</div>',
                unsafe_allow_html=True,
            )
        st.markdown("</div>", unsafe_allow_html=True)

    with col_title:
        st.markdown(
            """
            <div class="vit-kicker">Ambient Academic Suite</div>
            <h1 class="vit-title">VIT SCORE</h1>
            <p class="vit-sub">School of Computer Science &amp; Engineering &amp; Information Systems &bull; Project Portal</p>
            """,
            unsafe_allow_html=True,
        )

    with col_status:
        st.markdown(
            """
            <div style="text-align:right;">
              <div class="vit-status-pill">
                Active Review: <span class="gold">Review-1</span> &bull; Guide: <span class="gold">Open</span>
              </div>
            </div>
            """,
            unsafe_allow_html=True,
        )

student_page = st.Page(
    "student_submission_portal.py",
    title="Student Project Submission",
    icon="🎓",
    default=True,
)
evaluation_page = st.Page(
    "mark_report.py",
    title="Project Evaluation",
    icon="📝",
)

page = st.navigation(
    {
        "VIT SCORE PORTALS": [student_page, evaluation_page],
    },
    position="sidebar",
)
page.run()
