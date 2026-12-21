"""VIT SCORE unified Streamlit portal.

Run with: streamlit run app.py
The two application modules remain separate pages and retain separate data stores.
"""
"""import streamlit as st

st.set_page_config(
    page_title="VIT SCORE | Integrated Project Portal",
    page_icon="🎓",
    layout="wide",
    initial_sidebar_state="expanded",
)

st.markdown(
    """
    <style>
    [data-testid="stSidebar"] { background: #f1f5fb; }
    .vit-score-home {
        padding: 1.5rem 1.8rem; border-radius: 18px; margin-bottom: 1.2rem;
        color: white; text-align: center;
        background: linear-gradient(120deg, #12366b 0%, #2563a6 55%, #5b4bd8 100%);
        box-shadow: 0 8px 24px rgba(15, 42, 96, .14);
    }
    .vit-score-home h1 { color: white !important; font-size: 2.1rem; font-weight: 850; margin: 0; }
    .vit-score-home p { color: #e5efff !important; margin: .35rem 0 0 0; }
    </style>
    <div class="vit-score-home">
      <h1>VIT SCORE</h1>
      <p>Integrated Student Project Submission &amp; Project Evaluation Portal</p>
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
page.run()"""
"""VIT SCORE unified Streamlit portal with a colorful ambient GUI.

Run with: streamlit run app.py
The two application modules remain separate pages and retain separate data stores.
"""
import streamlit as st

st.set_page_config(
    page_title="VIT SCORE | Integrated Project Portal",
    page_icon="🎓",
    layout="wide",
    initial_sidebar_state="expanded",
)

st.markdown(
    """
    <style>
    @import url('https://fonts.googleapis.com/css2?family=Plus+Jakarta+Sans:wght@400;500;600;700;800&display=swap');

    :root {
        --bg-1: #0b1026;
        --bg-2: #161d4a;
        --accent-cyan: #22d3ee;
        --accent-violet: #a855f7;
        --accent-rose: #f43f5e;
        --accent-amber: #f59e0b;
        --glass-bg: rgba(255, 255, 255, 0.78);
        --glass-border: rgba(255, 255, 255, 0.55);
        --text-main: #0f172a;
        --text-muted: #475569;
    }

    html, body, [data-testid="stAppViewContainer"] {
        font-family: 'Plus Jakarta Sans', sans-serif;
        background:
            radial-gradient(circle at 12% 14%, rgba(34, 211, 238, 0.24), transparent 36%),
            radial-gradient(circle at 88% 18%, rgba(168, 85, 247, 0.24), transparent 38%),
            radial-gradient(circle at 50% 92%, rgba(244, 63, 94, 0.16), transparent 44%),
            linear-gradient(145deg, #f5f7ff 0%, #eef2ff 48%, #fdf2f8 100%);
        color: var(--text-main);
    }

    /* Ambient floating orbs behind the main workspace */
    [data-testid="stAppViewContainer"]::before,
    [data-testid="stAppViewContainer"]::after {
        content: "";
        position: fixed;
        border-radius: 999px;
        filter: blur(80px);
        pointer-events: none;
        z-index: 0;
        animation: floatOrb 14s ease-in-out infinite alternate;
    }
    [data-testid="stAppViewContainer"]::before {
        width: 340px;
        height: 340px;
        top: -80px;
        right: 8%;
        background: rgba(99, 102, 241, 0.22);
    }
    [data-testid="stAppViewContainer"]::after {
        width: 300px;
        height: 300px;
        bottom: -70px;
        left: 20%;
        background: rgba(6, 182, 212, 0.20);
        animation-delay: -6s;
    }

    @keyframes floatOrb {
        0%   { transform: translate(0px, 0px) scale(1); }
        50%  { transform: translate(-24px, 18px) scale(1.06); }
        100% { transform: translate(18px, -16px) scale(0.97); }
    }

    /* Sidebar styling */
    [data-testid="stSidebar"] {
        background: linear-gradient(180deg, #0f172a 0%, #1e1b4b 55%, #311042 100%) !important;
        border-right: 1px solid rgba(255, 255, 255, 0.12);
    }
    [data-testid="stSidebar"] * {
        color: #f8fafc !important;
    }
    [data-testid="stSidebar"] [data-testid="stSidebarNavLink"] {
        border-radius: 12px;
        margin: 0.2rem 0.4rem;
        padding: 0.55rem 0.8rem;
        transition: all 0.22s ease;
    }
    [data-testid="stSidebar"] [data-testid="stSidebarNavLink"]:hover {
        background: rgba(255, 255, 255, 0.12);
        transform: translateX(3px);
    }
    [data-testid="stSidebar"] [aria-current="page"] {
        background: linear-gradient(90deg, rgba(34, 211, 238, 0.28), rgba(168, 85, 247, 0.32)) !important;
        border: 1px solid rgba(255, 255, 255, 0.24);
        box-shadow: 0 6px 18px rgba(15, 23, 42, 0.35);
    }

    /* Header / transparent toolbar */
    [data-testid="stHeader"] {
        background: rgba(255, 255, 255, 0.45);
        backdrop-filter: blur(12px);
    }

    /* Hero banner with animated aurora gradient */
    .vit-score-home {
        position: relative;
        overflow: hidden;
        padding: 1.8rem 2.2rem;
        border-radius: 22px;
        margin-bottom: 1.35rem;
        color: #ffffff;
        text-align: center;
        background: linear-gradient(125deg, #0f172a 0%, #1d4ed8 32%, #7c3aed 66%, #db2777 100%);
        background-size: 220% 220%;
        animation: auroraShift 12s ease infinite;
        box-shadow: 0 16px 38px rgba(30, 27, 75, 0.22);
        border: 1px solid rgba(255, 255, 255, 0.28);
    }
    .vit-score-home::before {
        content: "";
        position: absolute;
        inset: -40%;
        background: radial-gradient(circle, rgba(255, 255, 255, 0.22) 0%, transparent 60%);
        transform: translate(-25%, -25%);
        pointer-events: none;
    }
    @keyframes auroraShift {
        0%   { background-position: 0% 50%; }
        50%  { background-position: 100% 50%; }
        100% { background-position: 0% 50%; }
    }
    .vit-badge {
        display: inline-block;
        font-size: 0.72rem;
        font-weight: 700;
        letter-spacing: 0.12em;
        text-transform: uppercase;
        padding: 0.28rem 0.75rem;
        border-radius: 999px;
        background: rgba(255, 255, 255, 0.18);
        border: 1px solid rgba(255, 255, 255, 0.32);
        margin-bottom: 0.65rem;
        backdrop-filter: blur(6px);
    }
    .vit-score-home h1 {
        color: #ffffff !important;
        font-size: 2.35rem;
        font-weight: 800;
        letter-spacing: -0.02em;
        margin: 0;
        text-shadow: 0 4px 18px rgba(0, 0, 0, 0.25);
    }
    .vit-score-home p {
        color: #f1f5f9 !important;
        font-size: 1rem;
        margin: 0.45rem 0 0 0;
        opacity: 0.96;
    }

    /* Glassy cards, buttons, and inputs on subpages */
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
        transition: transform 0.18s ease, box-shadow 0.18s ease;
    }
    .stButton > button:hover, .stFormSubmitButton > button:hover {
        transform: translateY(-1px);
        box-shadow: 0 12px 26px rgba(236, 72, 153, 0.32);
    }
    </style>
    <div class="vit-score-home">
      <div class="vit-badge">Ambient Academic Suite</div>
      <h1>VIT SCORE</h1>
      <p>Integrated Student Project Submission &amp; Project Evaluation Portal</p>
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

