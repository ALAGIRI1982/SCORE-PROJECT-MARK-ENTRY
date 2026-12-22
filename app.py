"""VIT SCORE unified Streamlit portal — single banner, reliable logo, high contrast.

Run with: streamlit run app.py
"""
from pathlib import Path
from PIL import Image
import streamlit as st

st.set_page_config(
    page_title="VIT SCORE | Integrated Project Portal",
    page_icon="🎓",
    layout="wide",
    initial_sidebar_state="collapsed",
)

st.session_state["_unified_banner_active"] = True


def _find_logo_path() -> Path | None:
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


logo_path = _find_logo_path()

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

    [data-testid="stMainBlockContainer"],
    [data-testid="stVerticalBlock"] {
        min-height: 0;
    }

    [data-testid="stDataFrame"] {
        border: 2px solid #c4b5fd;
        border-radius: 12px;
        overflow: clip;
        background: #ffffff;
    }

    [data-testid="stHeader"] {
        background: rgba(255, 255, 255, 0.65);
        backdrop-filter: blur(12px);
    }

    /* Main portal navigation is rendered by st.navigation(position="top"). */
    /* No left sidebar: both portal selectors are horizontal in the main area. */
    [data-testid="stSidebar"] {
        display: none !important;
    }
    [data-testid="stAppViewContainer"] > .main {
        margin-left: 0 !important;
    }
    [data-testid="stAppViewContainer"] [data-testid="stNavigation"] {
        margin-bottom: 0.8rem;
    }

    /* Official-style VIT SCORE institutional banner */
    .vit-banner-anchor { display: none; }
    [data-testid="stVerticalBlock"]:has(.vit-banner-anchor) {
        background: linear-gradient(112deg, #4338df 0%, #6635e8 52%, #9826bd 100%);
        border-radius: 0;
        padding: 1.65rem 2.4rem 1.35rem;
        margin: 0 0 1.1rem 0;
        min-height: 205px;
        box-shadow: 0 10px 28px rgba(49, 35, 130, 0.20);
        border-top: 2px solid rgba(255,255,255,.24);
        border-bottom: 2px solid rgba(255,255,255,.24);
    }
    [data-testid="stVerticalBlock"]:has(.vit-banner-anchor) [data-testid="stImage"] img {
        max-height: 155px;
        width: 100% !important;
        object-fit: contain;
        background: transparent;
        border: 0;
        border-radius: 0;
        padding: 0;
        box-shadow: none;
    }
    .vit-banner-left { display:flex; flex-direction:column; justify-content:center; min-height:165px; }
    .vit-kicker {
        display: inline-block;
        width: fit-content;
        font-size: 0.82rem;
        font-weight: 800;
        letter-spacing: 0.13em;
        text-transform: uppercase;
        color: #7df4ff !important;
        -webkit-text-fill-color: #7df4ff !important;
        background: rgba(8, 12, 47, 0.78);
        border: 1px solid rgba(125, 244, 255, 0.42);
        padding: 0.48rem 1.05rem;
        border-radius: 999px;
        margin-bottom: 1.05rem;
    }
    .vit-title {
        margin: 0;
        font-size: clamp(2.7rem, 5vw, 4.25rem);
        font-weight: 850;
        line-height: 1.02;
        color: #ffffff !important;
        -webkit-text-fill-color: #ffffff !important;
        letter-spacing: -0.035em;
        text-shadow: 0 3px 15px rgba(0, 0, 0, 0.20);
    }
    .vit-sub {
        margin: 1.1rem 0 0 0;
        font-size: clamp(0.95rem, 1.35vw, 1.35rem);
        font-weight: 600;
        line-height: 1.35;
        color: #f8f5ff !important;
        -webkit-text-fill-color: #f8f5ff !important;
        white-space: normal;
    }
    .vit-wordmark {
        text-align: center;
        color: #fff;
        font-family: Georgia, serif;
        line-height: 1;
        padding: 1rem 0;
    }
    .vit-wordmark strong { display:block; font-size: clamp(3.5rem, 6vw, 6rem); font-weight:700; letter-spacing:-.06em; }
    .vit-wordmark span { display:block; font-size: clamp(.8rem, 1.4vw, 1.25rem); font-weight:700; border-top:2px solid rgba(255,255,255,.9); padding-top:.3rem; }
    .vit-wordmark small { display:block; font-size:.7rem; margin-top:.25rem; }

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
    banner_left, banner_right = st.columns([1.45, 1.0], vertical_alignment="center")

    with banner_left:
        st.markdown(
            """
            <div class="vit-banner-left">
              <div class="vit-kicker">Ambient Academic Suite</div>
              <h1 class="vit-title">VIT SCORE</h1>
              <p class="vit-sub">School of Computer Science &amp; Engineering &amp; Information Systems &bull; Project Portal</p>
            </div>
            """,
            unsafe_allow_html=True,
        )

    with banner_right:
        if logo_path is not None:
            st.image(Image.open(logo_path), use_container_width=True)
        else:
            st.markdown(
                '<div class="vit-wordmark"><strong>VIT<sup>®</sup></strong>'
                '<span>Vellore Institute of Technology</span>'
                '<small>(Deemed to be University under section 3 of UGC Act, 1956)</small></div>',
                unsafe_allow_html=True,
            )

# Native Streamlit multipage navigation must be executed through the object
# returned by st.navigation(). Calling Page.run() directly raises
# StreamlitAPIException: "This page cannot be called directly".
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

# Render the two main portals as horizontal tabs across the top.
# Streamlit keeps st.session_state across page navigation, so each portal's
# in-progress form values and uploaded-file state are retained.
portal_navigation = st.navigation(
    [student_page, evaluation_page],
    position="top",
)
portal_navigation.run()
