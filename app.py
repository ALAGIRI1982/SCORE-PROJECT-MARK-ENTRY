"""VIT SCORE unified Streamlit portal with the latest banner and high-contrast sidebar.

Run with: streamlit run app.py
The two application modules remain separate pages and retain separate data stores.
"""
from pathlib import Path
import streamlit as st

st.set_page_config(
    page_title="VIT SCORE | Integrated Project Portal",
    page_icon="🎓",
    layout="wide",
    initial_sidebar_state="expanded",
)

BANNER_PATH = Path("assets/vit_score_banner.png")

st.markdown(
    """
    <style>
    @import url('https://fonts.googleapis.com/css2?family=Plus+Jakarta+Sans:wght@400;500;600;700;800&display=swap');

    :root {
        --glass-bg: rgba(255, 255, 255, 0.84);
        --glass-border: rgba(255, 255, 255, 0.68);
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

    /* Sidebar styling + high-contrast text overrides */
    [data-testid="stSidebar"] {
        background: linear-gradient(180deg, #0f172a 0%, #1e1b4b 55%, #311042 100%) !important;
        border-right: 1px solid rgba(255, 255, 255, 0.14);
    }
    [data-testid="stSidebar"] [data-testid="stSidebarNav"] {
        padding-top: 0.5rem;
    }
    [data-testid="stSidebar"] [data-testid="stSidebarNav"] h2,
    [data-testid="stSidebar"] [data-testid="stSidebarNavSectionHeader"],
    [data-testid="stSidebar"] [data-testid="stSidebarNavLink"],
    [data-testid="stSidebar"] [data-testid="stSidebarNavLink"] span,
    [data-testid="stSidebar"] [data-testid="stSidebarNavLink"] p,
    [data-testid="stSidebar"] [data-testid="stSidebarNavLink"] svg,
    [data-testid="stSidebarCollapseButton"] svg {
        color: #f8fafc !important;
        fill: #f8fafc !important;
        opacity: 1 !important;
    }
    [data-testid="stSidebar"] [data-testid="stSidebarNavSectionHeader"] {
        color: #cbd5e1 !important;
        font-size: 0.78rem !important;
        font-weight: 700 !important;
        letter-spacing: 0.08em !important;
    }
    [data-testid="stSidebar"] [data-testid="stSidebarNavLink"] {
        border-radius: 12px;
        margin: 0.22rem 0.5rem;
        padding: 0.55rem 0.8rem;
        transition: all 0.22s ease;
    }
    [data-testid="stSidebar"] [data-testid="stSidebarNavLink"]:hover {
        background: rgba(255, 255, 255, 0.14) !important;
        transform: translateX(3px);
    }
    [data-testid="stSidebar"] [data-testid="stSidebarNavLink"][aria-current="page"] {
        background: linear-gradient(90deg, rgba(34, 211, 238, 0.30), rgba(168, 85, 247, 0.36)) !important;
        border: 1px solid rgba(255, 255, 255, 0.28);
        box-shadow: 0 6px 18px rgba(15, 23, 42, 0.35);
    }

    [data-testid="stHeader"] {
        background: rgba(255, 255, 255, 0.45);
        backdrop-filter: blur(12px);
    }

    /* Single banner image container */
    .vit-banner-wrap {
        border-radius: 22px;
        overflow: hidden;
        margin-bottom: 1.25rem;
        box-shadow: 0 16px 38px rgba(30, 27, 75, 0.22);
        border: 1px solid rgba(255, 255, 255, 0.32);
    }
    .vit-banner-wrap [data-testid="stImage"],
    .vit-banner-wrap img {
        width: 100% !important;
        max-height: 230px;
        object-fit: cover;
        display: block;
        border-radius: 22px;
    }

    /* Fallback single CSS banner with explicit white contrast */
    .vit-score-banner {
        display: flex;
        align-items: center;
        justify-content: space-between;
        gap: 1.5rem;
        padding: 1.5rem 2rem;
        border-radius: 22px;
        margin-bottom: 1.25rem;
        color: #ffffff !important;
        background: linear-gradient(125deg, #0b132b 0%, #1d4ed8 35%, #7c3aed 68%, #db2777 100%);
        box-shadow: 0 16px 38px rgba(30, 27, 75, 0.22);
        border: 1px solid rgba(255, 255, 255, 0.32);
    }
    .vit-score-banner,
    .vit-score-banner h1,
    .vit-score-banner p,
    .vit-score-banner div,
    .vit-score-banner strong {
        color: #ffffff !important;
    }
    .vit-score-banner h1 {
        font-size: 2rem;
        font-weight: 800;
        margin: 0;
        text-shadow: 0 2px 12px rgba(0, 0, 0, 0.35);
    }
    .vit-banner-sub {
        font-size: 0.94rem;
        margin: 0.3rem 0 0 0;
        color: #f1f5f9 !important;
    }
    .vit-banner-meta {
        flex-shrink: 0;
        text-align: right;
        font-size: 0.84rem;
        line-height: 1.45;
        padding: 0.7rem 1.05rem;
        border-radius: 14px;
        background: rgba(9, 13, 30, 0.72);
        border: 1px solid rgba(255, 255, 255, 0.28);
    }
    .vit-banner-meta strong {
        color: #fde047 !important;
    }

    /* Glassy cards and buttons */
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
        background: linear-gradient(135deg, #2563eb 0%, #7c3aed 55%, #ec4899 100%) !important;
        box-shadow: 0 8px 20px rgba(124, 58, 237, 0.25);
    }
    </style>
    """,
    unsafe_allow_html=True,
)

st.markdown('<div class="vit-banner-wrap">', unsafe_allow_html=True)
if BANNER_PATH.exists():
    st.image(str(BANNER_PATH), use_container_width=True)
else:
    st.markdown(
        """
        <div class="vit-score-banner">
          <div>
            <h1>VIT SCORE</h1>
            <p class="vit-banner-sub">
              School of Computer Science &amp; Engineering &amp; Information Systems &bull; Project Portal
            </p>
          </div>
          <div class="vit-banner-meta">
            <div><strong>Active Review:</strong> Review-1 &bull; Guide: Open</div>
            <div>4-Mark Multi-Review Evaluation System</div>
          </div>
        </div>
        """,
        unsafe_allow_html=True,
    )
st.markdown("</div>", unsafe_allow_html=True)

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
