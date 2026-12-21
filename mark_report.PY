"""VIT SCORE unified Streamlit portal.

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
page.run()
