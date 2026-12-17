"""VIT SCORE Project Review Evaluation Portal.

Required Streamlit secrets:
[gcp_service_account]  # standard Google service-account JSON fields
...
GOOGLE_SHEET_ID = "your_google_sheet_id"
ADMIN_USER = "your_admin_username"
ADMIN_PASS = "use-a-long-unique-password"

# Optional Security Secrets:
# OTP_SECRET = "long-random-hmac-signing-key"
# VIT_EMAIL_DOMAIN = "vit.ac.in"

# SMTP Settings for Faculty/Guide Email OTP & Admin Guide Remarks Dispatch
SMTP_SERVER = "smtp.gmail.com"
SMTP_PORT = 587
SMTP_EMAIL = "your-sender-email@gmail.com"
SMTP_PASSWORD = "your-16-char-app-password"

Share the Google Sheet with the service-account email as Editor.
Google Sheet tab 'Guides' columns: Guide_ERP | Guide_Name | Guide_Email
Criteria Excel tabs: 'In-House', 'Off-Campus Internship', and 'Guide' (or 'guide')
Google Sheet rubric tabs: 'Criteria' (Panel) and 'Guide_Criteria' (Guide)
Master Sheet tab 'All_Marks_Master' is created automatically with generic Label_N - <Review> columns.
"""
import io
import re
import html
import hmac
import time
import random
import secrets
import smtplib
import hashlib
import threading
from email.message import EmailMessage
from datetime import datetime
import pandas as pd
import pdfplumber
import streamlit as st
import gspread
from gspread.exceptions import APIError, WorksheetNotFound
from google.oauth2.service_account import Credentials

try:
    from requests.exceptions import RequestException
except ImportError:
    RequestException = OSError

# ---------------------------------------------------------
# 1. PAGE CONFIG & VIBRANT COLORFUL HIGH-CONTRAST CSS
# ---------------------------------------------------------
st.set_page_config(
    page_title="VIT SCORE — Project Review Evaluation Portal",
    page_icon="🎓",
    layout="wide",
    initial_sidebar_state="collapsed",
)

st.markdown(
    """
    <style>
    @import url('https://fonts.googleapis.com/css2?family=Plus+Jakarta+Sans:wght@400;500;600;700;800&display=swap');

    html, body, [class*="css"] {
        font-family: 'Plus Jakarta Sans', -apple-system, BlinkMacSystemFont, sans-serif !important;
    }

    .stApp, [data-testid="stAppViewContainer"], [data-testid="stHeader"], [data-testid="stToolbar"] {
        background: linear-gradient(135deg, #fdf2f8 0%, #ede9fe 32%, #e0f2fe 68%, #ecfdf5 100%) !important;
        color: #0f172a !important;
    }

    label, p, span, div, h1, h2, h3, h4,
    [data-testid="stWidgetLabel"] p,
    [data-testid="stMarkdownContainer"] p {
        color: #0f172a !important;
    }

    .banner-box {
        background: linear-gradient(125deg, #4c1d95 0%, #7c3aed 38%, #db2777 75%, #f59e0b 100%);
        padding: 26px 32px;
        border-radius: 18px;
        margin-bottom: 22px;
        border: 2px solid rgba(255, 255, 255, 0.35);
        box-shadow: 0 12px 28px rgba(109, 40, 217, 0.28);
        position: relative;
        overflow: hidden;
    }
    .banner-badge {
        display: inline-block;
        background: rgba(255, 255, 255, 0.2);
        backdrop-filter: blur(6px);
        color: #ffffff !important;
        padding: 4px 12px;
        border-radius: 999px;
        font-size: 0.78rem !important;
        font-weight: 700 !important;
        letter-spacing: 0.8px;
        text-transform: uppercase;
        margin-bottom: 8px;
        border: 1px solid rgba(255, 255, 255, 0.35);
    }
    .banner-box h2 {
        color: #ffffff !important;
        margin: 0 0 6px 0 !important;
        font-size: 1.85rem !important;
        font-weight: 800 !important;
        letter-spacing: 0.3px;
        text-shadow: 0 2px 10px rgba(0, 0, 0, 0.18);
    }
    .banner-box p {
        color: #fef3c7 !important;
        margin: 0 !important;
        font-size: 0.98rem !important;
        font-weight: 600 !important;
    }

    .section-card {
        background: linear-gradient(90deg, #ffffff 0%, #faf5ff 100%);
        border-left: 6px solid #7c3aed;
        border-top: 1px solid #e9d5ff;
        border-right: 1px solid #e9d5ff;
        border-bottom: 1px solid #e9d5ff;
        padding: 14px 20px;
        border-radius: 14px;
        margin: 10px 0 16px 0;
        box-shadow: 0 4px 14px rgba(124, 58, 237, 0.08);
    }
    .section-card h3 {
        margin: 0 !important;
        color: #5b21b6 !important;
        font-size: 1.18rem !important;
        font-weight: 800 !important;
    }

    .section-card-teal {
        background: linear-gradient(90deg, #ffffff 0%, #ecfdf5 100%);
        border-left: 6px solid #059669;
        border-top: 1px solid #a7f3d0;
        border-right: 1px solid #a7f3d0;
        border-bottom: 1px solid #a7f3d0;
        padding: 14px 20px;
        border-radius: 14px;
        margin: 12px 0 16px 0;
        box-shadow: 0 4px 14px rgba(5, 150, 105, 0.08);
    }
    .section-card-teal h3 {
        margin: 0 !important;
        color: #065f46 !important;
        font-size: 1.18rem !important;
        font-weight: 800 !important;
    }

    .section-card-amber {
        background: linear-gradient(90deg, #ffffff 0%, #fffbeb 100%);
        border-left: 6px solid #d97706;
        border-top: 1px solid #fde68a;
        border-right: 1px solid #fde68a;
        border-bottom: 1px solid #fde68a;
        padding: 14px 20px;
        border-radius: 14px;
        margin: 12px 0 16px 0;
        box-shadow: 0 4px 14px rgba(217, 119, 6, 0.08);
    }
    .section-card-amber h3 {
        margin: 0 !important;
        color: #92400e !important;
        font-size: 1.18rem !important;
        font-weight: 800 !important;
    }

    .ptype-pill-inhouse {
        display: inline-block;
        background: #dbeafe;
        color: #1e3a8a !important;
        border: 1px solid #93c5fd;
        padding: 3px 12px;
        border-radius: 999px;
        font-size: 0.82rem !important;
        font-weight: 800 !important;
        margin-bottom: 8px;
    }
    .ptype-pill-offcampus {
        display: inline-block;
        background: #ccfbf1;
        color: #115e59 !important;
        border: 1px solid #5eead4;
        padding: 3px 12px;
        border-radius: 999px;
        font-size: 0.82rem !important;
        font-weight: 800 !important;
        margin-bottom: 8px;
    }

    .otp-banner {
        background: linear-gradient(120deg, #eff6ff 0%, #f5f3ff 100%);
        border: 2px solid #8b5cf6;
        border-radius: 14px;
        padding: 14px 18px;
        margin: 10px 0 14px 0;
        font-weight: 700;
        color: #3b0764 !important;
    }

    .score-pill {
        display: inline-block;
        background: linear-gradient(135deg, #10b981 0%, #059669 100%);
        border: 2px solid #6ee7b7;
        color: #ffffff !important;
        padding: 8px 18px;
        border-radius: 999px;
        font-weight: 800;
        font-size: 0.98rem;
        margin: 6px 0 12px 0;
        box-shadow: 0 4px 12px rgba(16, 185, 129, 0.25);
    }
    .score-pill span {
        color: #ffffff !important;
    }
    .score-pill-ab {
        display: inline-block;
        background: linear-gradient(135deg, #f59e0b 0%, #ea580c 100%);
        border: 2px solid #fde68a;
        color: #ffffff !important;
        padding: 8px 18px;
        border-radius: 999px;
        font-weight: 800;
        font-size: 0.98rem;
        margin: 6px 0 12px 0;
        box-shadow: 0 4px 12px rgba(234, 88, 12, 0.25);
    }
    .score-pill-ab span {
        color: #ffffff !important;
    }

    .progress-banner {
        background: linear-gradient(120deg, #eff6ff 0%, #e0e7ff 50%, #fae8ff 100%);
        border: 2px solid #818cf8;
        border-radius: 14px;
        padding: 16px 20px;
        margin: 16px 0;
        font-weight: 800;
        color: #1e1b4b !important;
        box-shadow: 0 4px 14px rgba(99, 102, 241, 0.12);
    }
    .progress-track {
        width: 100%;
        height: 12px;
        background: #cbd5e1;
        border-radius: 999px;
        overflow: hidden;
        margin-top: 10px;
    }
    .progress-fill {
        height: 100%;
        background: linear-gradient(90deg, #6366f1 0%, #ec4899 55%, #10b981 100%);
        border-radius: 999px;
        transition: width 0.4s ease;
    }

    .kpi-card {
        padding: 18px 20px;
        border-radius: 16px;
        color: #ffffff !important;
        box-shadow: 0 8px 20px rgba(15, 23, 42, 0.12);
        margin-bottom: 12px;
    }
    .kpi-card .kpi-label {
        font-size: 0.85rem !important;
        font-weight: 700 !important;
        text-transform: uppercase;
        letter-spacing: 0.6px;
        color: rgba(255, 255, 255, 0.9) !important;
        margin-bottom: 4px;
    }
    .kpi-card .kpi-value {
        font-size: 1.9rem !important;
        font-weight: 800 !important;
        color: #ffffff !important;
        line-height: 1.1;
    }
    .kpi-indigo { background: linear-gradient(135deg, #4f46e5 0%, #7c3aed 100%); }
    .kpi-emerald { background: linear-gradient(135deg, #059669 0%, #10b981 100%); }
    .kpi-amber { background: linear-gradient(135deg, #d97706 0%, #f59e0b 100%); }
    .kpi-cyan { background: linear-gradient(135deg, #0284c7 0%, #06b6d4 100%); }

    [data-baseweb="tab-list"] {
        background: rgba(255, 255, 255, 0.9) !important;
        backdrop-filter: blur(8px);
        padding: 8px 12px;
        border-radius: 14px;
        border: 1.5px solid #ddd6fe;
        box-shadow: 0 4px 14px rgba(109, 40, 217, 0.08);
        gap: 10px;
    }
    button[data-baseweb="tab"] {
        border-radius: 10px !important;
        padding: 10px 20px !important;
        transition: all 0.2s ease !important;
    }
    button[data-baseweb="tab"] p {
        color: #475569 !important;
        font-weight: 700 !important;
        font-size: 0.98rem !important;
    }
    button[data-baseweb="tab"][aria-selected="true"] {
        background: linear-gradient(120deg, #6d28d9 0%, #2563eb 100%) !important;
        box-shadow: 0 4px 12px rgba(109, 40, 217, 0.28) !important;
    }
    button[data-baseweb="tab"][aria-selected="true"] p {
        color: #ffffff !important;
        font-weight: 800 !important;
    }

    input, textarea, select, [data-baseweb="input"] input, [data-baseweb="select"] div {
        background-color: #ffffff !important;
        color: #0f172a !important;
        border-color: #c4b5fd !important;
        border-radius: 10px !important;
    }
    [data-baseweb="input"]:focus-within {
        border-color: #7c3aed !important;
        box-shadow: 0 0 0 3px rgba(124, 58, 237, 0.22) !important;
    }

    [data-testid="stExpander"] {
        background-color: #ffffff !important;
        border: 2px solid #c4b5fd !important;
        border-radius: 14px !important;
        box-shadow: 0 4px 14px rgba(109, 40, 217, 0.07) !important;
        margin-bottom: 12px !important;
        overflow: hidden;
    }
    [data-testid="stExpander"] summary {
        background: linear-gradient(90deg, #f5f3ff 0%, #eff6ff 55%, #fdf2f8 100%) !important;
        padding: 12px 16px !important;
        font-weight: 700 !important;
    }
    [data-testid="stExpander"] summary:hover {
        background: linear-gradient(90deg, #ede9fe 0%, #dbeafe 55%, #fce7f3 100%) !important;
    }

    [data-testid="stFileUploaderDropzone"] {
        background: linear-gradient(135deg, #faf5ff 0%, #eff6ff 100%) !important;
        border: 2.5px dashed #7c3aed !important;
        border-radius: 14px !important;
    }

    [data-testid="stFileUploaderDropzone"] button,
    button[kind="secondary"],
    [data-testid="stDownloadButton"] button {
        background: linear-gradient(120deg, #0284c7 0%, #2563eb 100%) !important;
        color: #ffffff !important;
        border: none !important;
        border-radius: 10px !important;
        font-weight: 700 !important;
        box-shadow: 0 4px 10px rgba(37, 99, 235, 0.22) !important;
        transition: transform 0.15s ease, box-shadow 0.15s ease !important;
    }
    [data-testid="stDownloadButton"] button p,
    [data-testid="stDownloadButton"] button span,
    button[kind="secondary"] p,
    button[kind="secondary"] span,
    [data-testid="stFileUploaderDropzone"] button span {
        color: #ffffff !important;
    }
    button[kind="secondary"]:hover,
    [data-testid="stDownloadButton"] button:hover {
        background: linear-gradient(120deg, #0369a1 0%, #1d4ed8 100%) !important;
        transform: translateY(-1px);
        box-shadow: 0 6px 14px rgba(37, 99, 235, 0.3) !important;
    }

    button[kind="primary"] {
        background: linear-gradient(120deg, #e11d48 0%, #db2777 50%, #9333ea 100%) !important;
        color: #ffffff !important;
        border: none !important;
        border-radius: 10px !important;
        font-weight: 800 !important;
        box-shadow: 0 6px 16px rgba(219, 39, 119, 0.32) !important;
        transition: transform 0.15s ease, box-shadow 0.15s ease !important;
    }
    button[kind="primary"] p, button[kind="primary"] span, button[kind="primary"] div {
        color: #ffffff !important;
    }
    button[kind="primary"]:hover {
        background: linear-gradient(120deg, #be123c 0%, #be185d 50%, #7e22ce 100%) !important;
        transform: translateY(-1px);
        box-shadow: 0 8px 20px rgba(219, 39, 119, 0.4) !important;
    }
    button[kind="primary"]:disabled {
        background: #cbd5e1 !important;
        box-shadow: none !important;
    }

    [data-testid="stDataFrame"] {
        border: 2px solid #c4b5fd;
        border-radius: 12px;
        overflow: hidden;
        background: #ffffff;
    }
    div.stButton > button, div[data-testid="stFormSubmitButton"] > button {
        min-height: 44px;
    }
    </style>
    """,
    unsafe_allow_html=True,
)

# ---------------------------------------------------------
# 2. CONSTANTS, SERVER-SIDE AUTH/RATE-LIMITING & SHEETS HELPERS
# ---------------------------------------------------------
SCOPES = [
    "https://www.googleapis.com/auth/spreadsheets",
    "https://www.googleapis.com/auth/drive",
]

TYPE_INHOUSE = "In-House"
TYPE_OFFCAMPUS = "Off-Campus Internship"
TYPE_ALL = "All"

SHEET_PANEL_CRITERIA = "Criteria"
SHEET_GUIDE_CRITERIA = "Guide_Criteria"

SHEET_MARKS_INHOUSE = "Marks_InHouse"
SHEET_MARKS_OFFCAMPUS = "Marks_OffCampus"

SHEET_GUIDE_MARKS_INHOUSE = "Guide_Marks_InHouse"
SHEET_GUIDE_MARKS_OFFCAMPUS = "Guide_Marks_OffCampus"
SHEET_SUBMITTED_GUIDE_MARKS = "Submitted_Guide_Marks"
SHEET_PORTAL_SETTINGS = "Portal_Settings"
SETTING_GUIDE_ENABLED = "GUIDE_ENTRY_ENABLED"

# Auto-created unified Master Sheet with generic Label_N - <Review> columns
MASTER_MARKS_SHEET = "All_Marks_Master"
REVIEW_PHASES = ["Review_1", "Review_2", "Final"]
ALL_REVIEW_LABELS = ["Review_1", "Review_2", "Final", "Guide"]
REVIEW_TOTAL_COLS = [f"Total - {r}" for r in ALL_REVIEW_LABELS]
SETTING_ACTIVE_REVIEW = "ACTIVE_REVIEW_PHASE"

OTP_TTL_SECONDS = 300
OTP_COOLDOWN_SECONDS = 30
OTP_MAX_SENDS_WINDOW = 5
OTP_WINDOW_SECONDS = 900
OTP_MAX_ATTEMPTS = 5

ADMIN_MAX_ATTEMPTS = 5
ADMIN_LOCKOUT_SECONDS = 300


def esc(value) -> str:
    """Escape dynamic text safely before rendering inside HTML templates."""
    return html.escape(str(value or ""), quote=True)


def clean_header_text(text: str) -> str:
    """Collapse internal newlines and repeated spaces so headers always match cleanly."""
    return re.sub(r"\s+", " ", str(text or "")).strip()


def norm_col_key(col_name: str) -> str:
    """Canonical lowercase single-spaced key for resilient column lookups."""
    return re.sub(r"\s+", " ", str(col_name or "")).strip().lower()


def get_marks_sheet_name(project_type: str, is_guide: bool = False) -> str:
    """Return dedicated Google Sheet tab name based on Project Type and Role (Panel vs Guide)."""
    is_oc = normalize_project_type(project_type) == TYPE_OFFCAMPUS
    if is_guide:
        return SHEET_GUIDE_MARKS_OFFCAMPUS if is_oc else SHEET_GUIDE_MARKS_INHOUSE
    return SHEET_MARKS_OFFCAMPUS if is_oc else SHEET_MARKS_INHOUSE


def get_opposite_marks_sheet_name(project_type: str, is_guide: bool = False) -> str:
    """Return the opposite project-type sheet name to prevent cross-type duplicate rows."""
    is_oc = normalize_project_type(project_type) == TYPE_OFFCAMPUS
    if is_guide:
        return SHEET_GUIDE_MARKS_INHOUSE if is_oc else SHEET_GUIDE_MARKS_OFFCAMPUS
    return SHEET_MARKS_INHOUSE if is_oc else SHEET_MARKS_OFFCAMPUS


def _build_default_master_headers(num_labels: int = 4) -> list[str]:
    headers = ["Reg_No", "Student_Name", "Panel_No", "Project_Type"]
    for rev in ALL_REVIEW_LABELS:
        headers.extend([f"Label_{i} - {rev}" for i in range(1, num_labels + 1)])
        headers.extend([f"Total - {rev}", f"Status - {rev}", f"Remarks - {rev}"])
    headers.append("Grand_Total")
    return headers


@st.cache_resource
def _get_server_runtime():
    """Shared process-level locks and persistent server-side auth/OTP state across sessions."""
    return {
        "write_lock": threading.Lock(),
        "auth_lock": threading.Lock(),
        "otps": {},
        "otp_sends": {},
        "admin_fails": {},
        "fallback_hmac_key": secrets.token_bytes(32),
    }


def _get_hmac_key() -> bytes:
    """Derive a stable server-side HMAC key from Streamlit secrets (or process fallback)."""
    explicit = str(st.secrets.get("OTP_SECRET", "")).strip()
    if explicit:
        return explicit.encode("utf-8")
    seed = f"{st.secrets.get('ADMIN_PASS', '')}|{st.secrets.get('GOOGLE_SHEET_ID', '')}"
    if seed != "|":
        return hashlib.sha256(seed.encode("utf-8")).digest()
    return _get_server_runtime()["fallback_hmac_key"]


def hmac_otp(otp: str, scope_id: str, identifier: str) -> str:
    """Compute a keyed HMAC-SHA256 digest for OTP storage and verification."""
    msg = f"{scope_id}:{identifier}:{otp}".encode("utf-8")
    return hmac.new(_get_hmac_key(), msg, hashlib.sha256).hexdigest()


def check_and_record_otp_send(scope_key: str) -> tuple[bool, str]:
    """Enforce server-side OTP send cooldown and rolling request limit across all sessions."""
    rt = _get_server_runtime()
    now = time.time()
    with rt["auth_lock"]:
        timestamps = [t for t in rt["otp_sends"].get(scope_key, []) if now - t < OTP_WINDOW_SECONDS]
        if timestamps and (now - timestamps[-1]) < OTP_COOLDOWN_SECONDS:
            wait_s = int(OTP_COOLDOWN_SECONDS - (now - timestamps[-1])) + 1
            rt["otp_sends"][scope_key] = timestamps
            return False, f"Please wait {wait_s}s before requesting another OTP."
        if len(timestamps) >= OTP_MAX_SENDS_WINDOW:
            wait_m = max(1, int((OTP_WINDOW_SECONDS - (now - timestamps[0])) / 60) + 1)
            rt["otp_sends"][scope_key] = timestamps
            return False, f"Too many OTP requests. Try again in about {wait_m} minute(s)."
        timestamps.append(now)
        rt["otp_sends"][scope_key] = timestamps
        return True, ""


def store_server_otp(scope_key: str, otp_digest: str):
    """Persist active OTP HMAC server-side, invalidating any previously issued OTP for this scope."""
    rt = _get_server_runtime()
    now = time.time()
    with rt["auth_lock"]:
        rt["otps"][scope_key] = {
            "digest": otp_digest,
            "expires_at": now + OTP_TTL_SECONDS,
            "attempts": 0,
        }


def verify_server_otp(scope_key: str, candidate_digest: str) -> tuple[bool, str]:
    """Verify OTP against server-side HMAC with persistent attempt limit and single-use invalidation."""
    rt = _get_server_runtime()
    now = time.time()
    with rt["auth_lock"]:
        entry = rt["otps"].get(scope_key)
        if not entry:
            return False, "No active OTP found (it may have expired or already been used). Please request a new OTP."
        if now > entry["expires_at"]:
            rt["otps"].pop(scope_key, None)
            return False, "OTP has expired. Please request a new OTP."
        if entry["attempts"] >= OTP_MAX_ATTEMPTS:
            rt["otps"].pop(scope_key, None)
            return False, "Too many incorrect OTP attempts. This OTP has been invalidated; request a new OTP."

        if hmac.compare_digest(entry["digest"], candidate_digest):
            rt["otps"].pop(scope_key, None)
            return True, ""

        entry["attempts"] += 1
        remaining = max(0, OTP_MAX_ATTEMPTS - entry["attempts"])
        if remaining == 0:
            rt["otps"].pop(scope_key, None)
            return False, "❌ Incorrect OTP. Maximum attempts reached; OTP invalidated. Please request a new OTP."
        return False, f"❌ Incorrect OTP. {remaining} attempt(s) remaining."


def check_admin_lockout(username: str) -> tuple[bool, str]:
    """Server-side persistent lockout check for Administrator login."""
    rt = _get_server_runtime()
    now = time.time()
    key = (username or "__default__").strip().lower()
    with rt["auth_lock"]:
        rec = rt["admin_fails"].get(key)
        if not rec:
            return False, ""
        lock_until = rec.get("lock_until", 0.0)
        if lock_until > now:
            wait_s = int(lock_until - now) + 1
            return True, f"Too many failed administrator attempts. Try again in {wait_s} seconds."
        if lock_until and lock_until <= now:
            rt["admin_fails"].pop(key, None)
        return False, ""


def record_admin_failure(username: str) -> int:
    """Record a failed admin login attempt server-side and return remaining attempts."""
    rt = _get_server_runtime()
    now = time.time()
    key = (username or "__default__").strip().lower()
    with rt["auth_lock"]:
        rec = rt["admin_fails"].get(key, {"count": 0, "lock_until": 0.0})
        rec["count"] += 1
        if rec["count"] >= ADMIN_MAX_ATTEMPTS:
            rec["lock_until"] = now + ADMIN_LOCKOUT_SECONDS
        rt["admin_fails"][key] = rec
        return max(0, ADMIN_MAX_ATTEMPTS - rec["count"])


def clear_admin_failures(username: str):
    """Clear server-side failure counter after a valid admin login."""
    rt = _get_server_runtime()
    key = (username or "__default__").strip().lower()
    with rt["auth_lock"]:
        rt["admin_fails"].pop(key, None)


def send_otp_email(recipient_email: str, context_label: str, otp_code: str):
    """Sends a 6-digit verification OTP to the Panel In-charge or Project Guide email."""
    smtp_server = st.secrets.get("SMTP_SERVER", "smtp.gmail.com")
    smtp_port = int(st.secrets.get("SMTP_PORT", 587))
    sender_email = st.secrets.get("SMTP_EMAIL", "")
    sender_password = st.secrets.get("SMTP_PASSWORD", "")

    if not sender_email or not sender_password:
        raise RuntimeError(
            "SMTP email secrets (SMTP_EMAIL and SMTP_PASSWORD) are not configured in Streamlit secrets."
        )

    msg = EmailMessage()
    msg["Subject"] = f"VIT SCORE OTP: {otp_code} ({context_label} Verification)"
    msg["From"] = f"VIT SCORE Portal <{sender_email}>"
    msg["To"] = recipient_email
    msg.set_content(
        f"Dear Faculty,\n\n"
        f"Your One-Time Password (OTP) to access {context_label} on the VIT SCORE Project Review Evaluation Portal is:\n\n"
        f"    {otp_code}\n\n"
        f"This OTP is valid for 5 minutes and can only be used once. Do not share this code with anyone.\n\n"
        f"Regards,\nVIT SCORE Evaluation System"
    )

    with smtplib.SMTP(smtp_server, smtp_port, timeout=15) as server:
        server.starttls()
        server.login(sender_email, sender_password)
        server.send_message(msg)


def send_guide_remarks_email(guide_email: str, guide_name: str, guide_erp: str, student_rows: list[dict]):
    """Sends a consolidated email of panel review remarks to a project guide matched by ERP ID."""
    smtp_server = st.secrets.get("SMTP_SERVER", "smtp.gmail.com")
    smtp_port = int(st.secrets.get("SMTP_PORT", 587))
    sender_email = st.secrets.get("SMTP_EMAIL", "")
    sender_password = st.secrets.get("SMTP_PASSWORD", "")

    if not sender_email or not sender_password:
        raise RuntimeError(
            "SMTP email secrets (SMTP_EMAIL and SMTP_PASSWORD) are not configured in Streamlit secrets."
        )

    greeting_name = guide_name.strip() if guide_name and guide_name.strip() else f"Faculty (ERP: {guide_erp})"
    lines = [
        f"Dear {greeting_name},\n",
        f"Please find below the project review panel remarks for your guided student(s) (Guide ERP ID: {guide_erp}):\n",
    ]
    for r in student_rows:
        remark_text = str(r.get("Remarks", "")).strip() or "No specific remarks entered."
        lines.append(
            f"• {r['Reg_No']} — {r['Student_Name']} (Panel {r['Panel_No']} • {r['Project_Type']})\n"
            f"  Project Title: {r.get('Project_Title', 'N/A')}\n"
            f"  Attendance Status: {r.get('Status', 'PENDING')}\n"
            f"  Panel Remarks: {remark_text}\n"
        )
    lines.append("Regards,\nVIT SCORE Project Evaluation System")

    msg = EmailMessage()
    msg["Subject"] = f"VIT SCORE — Project Review Panel Remarks (Guide ERP: {guide_erp})"
    msg["From"] = f"VIT SCORE Portal <{sender_email}>"
    msg["To"] = guide_email
    msg.set_content("\n".join(lines))

    with smtplib.SMTP(smtp_server, smtp_port, timeout=15) as server:
        server.starttls()
        server.login(sender_email, sender_password)
        server.send_message(msg)


@st.cache_resource
def get_spreadsheet():
    creds_dict = dict(st.secrets["gcp_service_account"])
    creds = Credentials.from_service_account_info(creds_dict, scopes=SCOPES)
    client = gspread.authorize(creds)
    sheet_id = st.secrets["GOOGLE_SHEET_ID"]
    return client.open_by_key(sheet_id)


def run_with_retry(fn, retries=5, base_delay=1.5):
    """Retries Google Sheets calls on transient HTTP 429/5xx and network/timeout failures."""
    retryable_codes = ("429", "500", "502", "503", "504")
    for attempt in range(retries):
        try:
            return fn()
        except APIError as e:
            err_str = str(e)
            if any(code in err_str for code in retryable_codes) and attempt < retries - 1:
                time.sleep(base_delay * (2 ** attempt) + random.uniform(0.1, 0.5))
            else:
                raise
        except (RequestException, ConnectionError, TimeoutError, OSError):
            if attempt < retries - 1:
                time.sleep(base_delay * (2 ** attempt) + random.uniform(0.1, 0.5))
            else:
                raise


def get_or_create_worksheet(spreadsheet, title, headers):
    clean_headers = [clean_header_text(h) for h in headers]

    def _op():
        try:
            return spreadsheet.worksheet(title)
        except WorksheetNotFound:
            ws = spreadsheet.add_worksheet(title=title, rows=2000, cols=max(20, len(clean_headers) + 5))
            ws.append_row(clean_headers, value_input_option="USER_ENTERED")
            return ws

    return run_with_retry(_op)


def _fetch_sheet_raw(title, default_cols):
    ss = get_spreadsheet()

    def _op():
        try:
            ws = ss.worksheet(title)
        except WorksheetNotFound:
            return pd.DataFrame(columns=default_cols)
        values = ws.get_all_values()
        if not values or len(values) < 2:
            return pd.DataFrame(columns=default_cols)
        headers = [clean_header_text(h) for h in values[0]]
        df = pd.DataFrame(values[1:], columns=headers)
        for col in default_cols:
            clean_c = clean_header_text(col)
            if clean_c not in df.columns:
                df[clean_c] = ""
        return df

    return run_with_retry(_op)


@st.cache_data(ttl=300, show_spinner=False)
def read_static_sheet(title, default_cols):
    return _fetch_sheet_raw(title, list(default_cols))


@st.cache_data(ttl=30, show_spinner=False)
def read_live_sheet(title, default_cols):
    return _fetch_sheet_raw(title, list(default_cols))


@st.cache_data(ttl=15, show_spinner=False)
def is_guide_entry_enabled() -> bool:
    """Checks Google Sheet Portal_Settings to see if Admin has enabled Guide Mark Entry."""
    try:
        df = _fetch_sheet_raw(
            SHEET_PORTAL_SETTINGS, ["Setting_Key", "Value", "Updated_By", "Updated_At"]
        )
        if df.empty:
            return False
        matched = df[df["Setting_Key"].astype(str).str.strip().str.upper() == SETTING_GUIDE_ENABLED]
        if matched.empty:
            return False
        val = str(matched.iloc[0]["Value"]).strip().upper()
        return val in {"TRUE", "1", "YES", "ENABLED"}
    except Exception:
        return False


def set_guide_entry_enabled(spreadsheet, enabled: bool, actor: str):
    """Persists the Admin's Guide Mark Entry Enable/Disable state in Google Sheets."""
    headers = ["Setting_Key", "Value", "Updated_By", "Updated_At"]
    record = {
        "Setting_Key": SETTING_GUIDE_ENABLED,
        "Value": "TRUE" if enabled else "FALSE",
        "Updated_By": actor,
        "Updated_At": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
    }
    upsert_record(spreadsheet, SHEET_PORTAL_SETTINGS, headers, "Setting_Key", SETTING_GUIDE_ENABLED, record)


@st.cache_data(ttl=15, show_spinner=False)
def get_active_review() -> str:
    """Reads the active review phase from Portal_Settings (defaults to Review_1)."""
    try:
        df = _fetch_sheet_raw(
            SHEET_PORTAL_SETTINGS, ["Setting_Key", "Value", "Updated_By", "Updated_At"]
        )
        if not df.empty:
            matched = df[df["Setting_Key"].astype(str).str.strip().str.upper() == SETTING_ACTIVE_REVIEW]
            if not matched.empty:
                val = str(matched.iloc[0]["Value"]).strip()
                if val in REVIEW_PHASES:
                    return val
    except Exception:
        pass
    return "Review_1"


def set_active_review(spreadsheet, review_phase: str, actor: str):
    """Persists the Admin's Active Review Phase (Review_1 / Review_2 / Final) in Portal_Settings."""
    headers = ["Setting_Key", "Value", "Updated_By", "Updated_At"]
    record = {
        "Setting_Key": SETTING_ACTIVE_REVIEW,
        "Value": review_phase,
        "Updated_By": actor,
        "Updated_At": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
    }
    upsert_record(spreadsheet, SHEET_PORTAL_SETTINGS, headers, "Setting_Key", SETTING_ACTIVE_REVIEW, record)


def write_to_auto_master_sheet(
    spreadsheet,
    review_label: str,        # "Review_1", "Review_2", "Final", or "Guide"
    reg_no: str,
    student_name: str,
    panel_no: str,
    project_type: str,
    status: str,
    validated_scores: dict,   # {"Presentation (Max 10.0)": 8.5, ...}
    computed_total,
    remarks: str,
):
    """
    Automatically creates 'All_Marks_Master' if it doesn't exist yet,
    maps criteria to 'Label_1 - <Review>', 'Label_2 - <Review>', etc.,
    adds any missing Label_N columns dynamically, updates 'Total - <Review>',
    and recalculates 'Grand_Total'.
    """
    lock = _get_server_runtime()["write_lock"]
    target_key = str(reg_no).strip().lstrip("'").upper()

    updates = {
        f"Label_{i} - {review_label}": str(val)
        for i, val in enumerate(validated_scores.values(), start=1)
    }
    updates[f"Total - {review_label}"] = str(computed_total)
    updates[f"Status - {review_label}"] = str(status)
    updates[f"Remarks - {review_label}"] = str(remarks)

    default_headers = _build_default_master_headers(num_labels=max(4, len(validated_scores)))

    with lock:
        ws = get_or_create_worksheet(spreadsheet, MASTER_MARKS_SHEET, default_headers)

        def _op():
            values = ws.get_all_values()
            if not values:
                ws.append_row(default_headers, value_input_option="USER_ENTERED")
                values = [default_headers]

            old_headers = [clean_header_text(h) for h in values[0]]
            headers = list(old_headers)

            headers_changed = False
            for col in [*updates.keys(), "Grand_Total"]:
                clean_col = clean_header_text(col)
                if clean_col not in headers:
                    if clean_col != "Grand_Total" and "Grand_Total" in headers:
                        headers.insert(headers.index("Grand_Total"), clean_col)
                    else:
                        headers.append(clean_col)
                    headers_changed = True

            if headers_changed:
                ws.resize(cols=max(ws.col_count, len(headers) + 2))
                ws.update(values=[headers], range_name="A1", value_input_option="USER_ENTERED")

            reg_idx = headers.index("Reg_No")

            match_row_num = None
            row_dict = {}
            for row_num, row in enumerate(values[1:], start=2):
                if len(row) > reg_idx and str(row[reg_idx]).strip().lstrip("'").upper() == target_key:
                    match_row_num = row_num
                    padded = row + [""] * max(0, len(old_headers) - len(row))
                    row_dict = dict(zip(old_headers, padded))
                    break

            row_dict["Reg_No"] = target_key
            row_dict["Student_Name"] = student_name or row_dict.get("Student_Name", "")
            row_dict["Panel_No"] = panel_no or row_dict.get("Panel_No", "")
            row_dict["Project_Type"] = project_type or row_dict.get("Project_Type", "")

            for col_name, val in updates.items():
                row_dict[clean_header_text(col_name)] = val

            grand = 0.0
            has_numeric = False
            for tcol in REVIEW_TOTAL_COLS:
                raw_val = str(row_dict.get(tcol, "")).strip().upper()
                if raw_val not in ("", "AB"):
                    try:
                        grand += float(raw_val)
                        has_numeric = True
                    except ValueError:
                        pass
            row_dict["Grand_Total"] = str(round(grand, 2)) if has_numeric else ""

            new_row = [str(row_dict.get(h, "")) for h in headers]
            if match_row_num is not None:
                ws.update(values=[new_row], range_name=f"A{match_row_num}", value_input_option="USER_ENTERED")
            else:
                ws.append_row(new_row, value_input_option="USER_ENTERED")

        run_with_retry(_op)

    st.cache_data.clear()


def overwrite_sheet_df(spreadsheet, title, df):
    headers = [clean_header_text(c) for c in df.columns]
    lock = _get_server_runtime()["write_lock"]
    with lock:
        ws = get_or_create_worksheet(spreadsheet, title, headers)

        def _op():
            ws.clear()
            rows = [headers] + df.fillna("").astype(str).values.tolist()
            ws.update(values=rows, range_name="A1", value_input_option="USER_ENTERED")

        run_with_retry(_op)
    st.cache_data.clear()


def delete_record_by_key(spreadsheet, title, key_column, key_value):
    """Remove any rows matching key_value from a worksheet (e.g., cross-type cleanup)."""
    lock = _get_server_runtime()["write_lock"]
    target = str(key_value).strip().lstrip("'").upper()
    with lock:
        def _op():
            try:
                ws = spreadsheet.worksheet(title)
            except WorksheetNotFound:
                return
            values = ws.get_all_values()
            if not values or len(values) < 2:
                return
            headers = [clean_header_text(h) for h in values[0]]
            if key_column not in headers:
                return
            key_idx = headers.index(key_column)
            matches = [
                row_num
                for row_num, row in enumerate(values[1:], start=2)
                if len(row) > key_idx
                and str(row[key_idx]).strip().lstrip("'").upper() == target
            ]
            for row_num in reversed(matches):
                ws.delete_rows(row_num)

        run_with_retry(_op)
    st.cache_data.clear()


def upsert_record(spreadsheet, title, headers, key_column, key_value, record):
    """Thread-safe upsert with duplicate cleanup and post-write verification."""
    clean_headers = [clean_header_text(h) for h in headers]
    lock = _get_server_runtime()["write_lock"]
    target_key = str(key_value).strip().lstrip("'").upper()

    with lock:
        ws = get_or_create_worksheet(spreadsheet, title, clean_headers)

        def _op():
            values = ws.get_all_values()
            if not values:
                ws.append_row(clean_headers, value_input_option="USER_ENTERED")
                values = [clean_headers]
            current_headers = [clean_header_text(x) for x in values[0]]
            if key_column not in current_headers:
                raise ValueError(f"Missing key column {key_column} in {title}.")
            key_idx = current_headers.index(key_column)

            norm_record = {norm_col_key(k): v for k, v in record.items()}

            matches = [
                row_num
                for row_num, row in enumerate(values[1:], start=2)
                if len(row) > key_idx
                and str(row[key_idx]).strip().lstrip("'").upper() == target_key
            ]
            row_values = [
                str(record[h] if h in record else norm_record.get(norm_col_key(h), ""))
                for h in current_headers
            ]
            if matches:
                ws.update(values=[row_values], range_name=f"A{matches[0]}", value_input_option="USER_ENTERED")
                for row_num in reversed(matches[1:]):
                    ws.delete_rows(row_num)
            else:
                ws.append_row(row_values, value_input_option="USER_ENTERED")

            # Post-write verification & race-duplicate deduplication
            verify_vals = ws.get_all_values()
            if verify_vals and len(verify_vals) >= 2:
                v_headers = [clean_header_text(x) for x in verify_vals[0]]
                if key_column in v_headers:
                    v_key_idx = v_headers.index(key_column)
                    v_matches = [
                        r_num
                        for r_num, row in enumerate(verify_vals[1:], start=2)
                        if len(row) > v_key_idx
                        and str(row[v_key_idx]).strip().lstrip("'").upper() == target_key
                    ]
                    if not v_matches:
                        raise RuntimeError(
                            f"Post-write verification failed for {key_column}={key_value} in '{title}'."
                        )
                    if len(v_matches) > 1:
                        ws.update(values=[row_values], range_name=f"A{v_matches[0]}", value_input_option="USER_ENTERED")
                        for r_num in reversed(v_matches[1:]):
                            ws.delete_rows(r_num)

        run_with_retry(_op)
    st.cache_data.clear()


def append_audit(spreadsheet, action, actor, panel="", reg_no="", details=""):
    headers = ["Timestamp", "Action", "Actor", "Panel_No", "Reg_No", "Details"]
    lock = _get_server_runtime()["write_lock"]
    with lock:
        ws = get_or_create_worksheet(spreadsheet, "Audit_Log", headers)
        run_with_retry(
            lambda: ws.append_row(
                [datetime.now().strftime("%Y-%m-%d %H:%M:%S"), action, actor, panel, reg_no, details],
                value_input_option="USER_ENTERED",
            )
        )


def make_backup_workbook(spreadsheet):
    names = [
        "Panels",
        "Students",
        SHEET_PANEL_CRITERIA,
        SHEET_GUIDE_CRITERIA,
        "Guides",
        SHEET_PORTAL_SETTINGS,
        MASTER_MARKS_SHEET,
        SHEET_MARKS_INHOUSE,
        SHEET_MARKS_OFFCAMPUS,
        SHEET_GUIDE_MARKS_INHOUSE,
        SHEET_GUIDE_MARKS_OFFCAMPUS,
        "Submitted_Marks",
        SHEET_SUBMITTED_GUIDE_MARKS,
        "Audit_Log",
    ]
    out = io.BytesIO()
    with pd.ExcelWriter(out, engine="openpyxl") as writer:
        for name in names:
            try:
                vals = run_with_retry(lambda n=name: spreadsheet.worksheet(n).get_all_values())
                if vals:
                    pd.DataFrame(vals[1:], columns=vals[0]).to_excel(
                        writer, index=False, sheet_name=name[:31]
                    )
                else:
                    pd.DataFrame().to_excel(writer, index=False, sheet_name=name[:31])
            except WorksheetNotFound:
                pd.DataFrame().to_excel(writer, index=False, sheet_name=name[:31])
    out.seek(0)
    return out.getvalue()


# ---------------------------------------------------------
# 3. NORMALIZATION, ERP ID EXTRACTION, PDF & CRITERIA PARSERS
# ---------------------------------------------------------
def extract_username(email_or_text):
    text = str(email_or_text).replace("'", "").replace('"', "").strip().lower()
    if "@" in text:
        return re.sub(r"[^a-z0-9._-]", "", text.split("@")[0])
    return re.sub(r"[^a-z0-9._-]", "", text)


def norm_panel(val):
    s = str(val).replace("'", "").replace('"', "").strip().upper()
    s = re.sub(r"\.0+$", "", s)
    s = re.sub(r"[^A-Z0-9]", "", s)
    s = re.sub(r"^PANEL", "", s)
    s = re.sub(r"^P(?=\d)", "", s)
    return s.lstrip("0") or "0"


def norm_erp(val) -> str:
    """Normalize Guide ERP ID consistently (strips quotes, spaces, decimal .0, leading zeros)."""
    if val is None or (isinstance(val, float) and pd.isna(val)):
        return ""
    s = str(val).replace("'", "").replace('"', "").strip().upper()
    s = re.sub(r"\.0+$", "", s)
    s = re.sub(r"[^A-Z0-9]", "", s)
    if s.isdigit():
        return s.lstrip("0") or "0"
    return s


def extract_erp_from_guide_text(guide_text: str) -> str:
    """Extract ERP ID embedded inside the Guide Name cell from the PDF."""
    text = str(guide_text or "").strip()
    if not text:
        return ""
    labeled = re.search(r"\bERP(?:\s*ID|\s*NO\.?)?\s*[:#-]?\s*([A-Z0-9]{4,12})\b", text, re.IGNORECASE)
    if labeled:
        return norm_erp(labeled.group(1))
    digits = re.search(r"\b(\d{4,10})\b", text)
    if digits:
        return norm_erp(digits.group(1))
    return ""


def normalize_project_type(val) -> str:
    """Canonicalize Project Type or Sheet Name into 'In-House', 'Off-Campus Internship', or 'All'."""
    if val is None or (isinstance(val, float) and pd.isna(val)):
        return TYPE_INHOUSE
    s = str(val).strip()
    if not s or s.lower() == "nan":
        return TYPE_INHOUSE
    norm = re.sub(r"[^a-z]", "", s.lower())
    if norm == "all":
        return TYPE_ALL
    if any(k in norm for k in ("offcampus", "internship", "offsite")):
        return TYPE_OFFCAMPUS
    if any(k in norm for k in ("inhouse", "internal")):
        return TYPE_INHOUSE
    return s


def detect_project_type_in_text(text: str):
    """Detect whether text explicitly mentions Off-Campus Internship or In-House."""
    norm = re.sub(r"[^a-z]", "", str(text).lower())
    if "offcampus" in norm or "offcampusinternship" in norm or "internship" in norm:
        return TYPE_OFFCAMPUS
    if "inhouse" in norm:
        return TYPE_INHOUSE
    return None


def _extract_venue_and_slot(text: str) -> tuple[str, str]:
    """Extract Venue/Room and Time/Slot metadata from schedule PDF header lines or banner cells."""
    venue = ""
    slot = ""
    vm = re.search(
        r"\b(?:Venue|Room(?:\s*No\.?)?|Hall|Cabin|Location)\s*[:\-]\s*([^|\n;,]+)",
        text,
        re.IGNORECASE,
    )
    if vm:
        venue = clean_header_text(vm.group(1))
    else:
        bldg = re.search(r"\b((?:SJT|TT|PRP|MGB|SMV|CDMM|GDN|MB|CBMR)\s*[- ]?\s*[A-Z]?\d{2,4}[A-Z]?)\b", text, re.IGNORECASE)
        if bldg:
            venue = clean_header_text(bldg.group(1).upper())

    sm = re.search(
        r"\b(?:Slot|Time|Timing|Session)\s*[:\-]\s*([^|\n;]+)",
        text,
        re.IGNORECASE,
    )
    if sm:
        slot = clean_header_text(sm.group(1))
    else:
        tm = re.search(
            r"\b(\d{1,2}[:.]\d{2}\s*(?:AM|PM)?\s*(?:-|to|–)\s*\d{1,2}[:.]\d{2}\s*(?:AM|PM)?)\b",
            text,
            re.IGNORECASE,
        )
        if tm:
            slot = clean_header_text(tm.group(1))
    return venue, slot


def parse_schedule_pdf(pdf_bytes):
    panels_dict = {}
    students_rows = []
    current_panel = "1"
    current_incharge_name = ""
    current_incharge_user = ""
    current_venue = ""
    current_slot = ""
    current_panel_type = TYPE_INHOUSE

    reg_pattern = re.compile(r"\b(2[0-9][A-Z]{2,4}[0-9]{4})\b", re.IGNORECASE)
    email_pattern = re.compile(r"([a-zA-Z0-9._-]+@[a-zA-Z0-9.-]+\.[a-zA-Z]{2,})", re.IGNORECASE)
    panel_pattern = re.compile(
        r"\b(?:PANEL\s*(?:NO\.?|NUMBER|:|-)?|P-)\s*0*(\d+[A-Z0-9_-]*)\b",
        re.IGNORECASE,
    )

    def _ensure_panel_entry(p_no, inc_name="", inc_email="", venue="", slot=""):
        if p_no not in panels_dict:
            panels_dict[p_no] = {
                "Panel_No": p_no,
                "Incharge_Name": inc_name,
                "Incharge_Username": inc_email,
                "Venue": venue,
                "Slot": slot,
            }
        else:
            if inc_email and not panels_dict[p_no]["Incharge_Username"]:
                panels_dict[p_no]["Incharge_Username"] = inc_email
            if inc_name and not panels_dict[p_no]["Incharge_Name"]:
                panels_dict[p_no]["Incharge_Name"] = inc_name
            if venue and not panels_dict[p_no]["Venue"]:
                panels_dict[p_no]["Venue"] = venue
            if slot and not panels_dict[p_no]["Slot"]:
                panels_dict[p_no]["Slot"] = slot

    with pdfplumber.open(io.BytesIO(pdf_bytes)) as pdf:
        for page in pdf.pages:
            page_text = page.extract_text() or ""
            for line in page_text.splitlines():
                if "in-charge" not in line.lower() and "incharge" not in line.lower():
                    pm = panel_pattern.search(line)
                    if pm:
                        new_p = norm_panel(pm.group(1))
                        if new_p != current_panel:
                            current_panel = new_p
                            current_venue = ""
                            current_slot = ""
                detected_line_type = detect_project_type_in_text(line)
                if detected_line_type:
                    current_panel_type = detected_line_type

                if not reg_pattern.search(line):
                    v_found, s_found = _extract_venue_and_slot(line)
                    if v_found:
                        current_venue = v_found
                    if s_found:
                        current_slot = s_found

                em = email_pattern.search(line)
                if em and not reg_pattern.search(line):
                    current_incharge_user = em.group(1).strip().lower()
                    inc_name = (
                        re.sub(r"\(.*?\)", "", line)
                        .replace("Panel In-charge:", "")
                        .strip(" :-|")
                    )
                    _ensure_panel_entry(
                        current_panel, inc_name, current_incharge_user, current_venue, current_slot
                    )
                elif current_venue or current_slot:
                    if current_panel in panels_dict:
                        _ensure_panel_entry(current_panel, venue=current_venue, slot=current_slot)

            tables = page.extract_tables() or []
            for table in tables:
                for row in table:
                    cells = [re.sub(r"\s+", " ", str(c or "")).strip() for c in row]
                    joined = " | ".join(cells)

                    if not reg_pattern.search(joined):
                        if "in-charge" not in joined.lower() and "incharge" not in joined.lower():
                            pm = panel_pattern.search(joined)
                            if pm:
                                new_p = norm_panel(pm.group(1))
                                if new_p != current_panel:
                                    current_panel = new_p
                                    current_venue = ""
                                    current_slot = ""
                        banner_type = detect_project_type_in_text(joined)
                        if banner_type:
                            current_panel_type = banner_type

                        v_found, s_found = _extract_venue_and_slot(joined)
                        if v_found:
                            current_venue = v_found
                        if s_found:
                            current_slot = s_found

                        em = email_pattern.search(joined)
                        if em:
                            current_incharge_user = em.group(1).strip().lower()

                    _ensure_panel_entry(
                        current_panel,
                        current_incharge_name,
                        current_incharge_user,
                        current_venue,
                        current_slot,
                    )

                    rm = reg_pattern.search(joined)
                    if rm:
                        reg_no = rm.group(1).upper()
                        row_panel = current_panel

                        row_proj_type = current_panel_type
                        for c in cells:
                            c_type = detect_project_type_in_text(c)
                            if c_type and len(c) <= 35:
                                row_proj_type = c_type
                                break

                        non_reg_cells = [
                            c
                            for c in cells
                            if c
                            and reg_no not in c.upper()
                            and not c.isdigit()
                            and "@" not in c
                            and not (detect_project_type_in_text(c) and len(c) <= 35)
                        ]
                        student_name = non_reg_cells[0] if len(non_reg_cells) >= 1 else ""
                        project_title = non_reg_cells[1] if len(non_reg_cells) >= 2 else ""
                        guide_raw = non_reg_cells[-1] if len(non_reg_cells) >= 3 else ""
                        guide_erp = extract_erp_from_guide_text(guide_raw)

                        students_rows.append(
                            {
                                "Panel_No": row_panel,
                                "Reg_No": reg_no,
                                "Student_Name": student_name,
                                "Project_Type": normalize_project_type(row_proj_type),
                                "Project_Title": project_title,
                                "Guide_ERP": guide_erp,
                                "Guide_Name": guide_raw,
                            }
                        )

    panels_df = pd.DataFrame(list(panels_dict.values()))
    if panels_df.empty:
        panels_df = pd.DataFrame(
            columns=["Panel_No", "Incharge_Name", "Incharge_Username", "Venue", "Slot"]
        )
    else:
        panels_df["Panel_No"] = panels_df["Panel_No"].apply(norm_panel)

    students_df = pd.DataFrame(students_rows).drop_duplicates(subset=["Reg_No"])
    if students_df.empty:
        students_df = pd.DataFrame(
            columns=[
                "Panel_No",
                "Reg_No",
                "Student_Name",
                "Project_Type",
                "Project_Title",
                "Guide_ERP",
                "Guide_Name",
            ]
        )
    else:
        students_df["Panel_No"] = students_df["Panel_No"].apply(norm_panel)

    return panels_df, students_df


def _parse_single_criteria_df(raw: pd.DataFrame, project_type: str, id_prefix: str) -> list[dict]:
    """Parse one criteria sheet DataFrame into normalized criterion records."""
    raw = raw.dropna(how="all").reset_index(drop=True)
    if raw.empty:
        return []
    raw.columns = [clean_header_text(c) for c in raw.columns]
    crit_col = raw.columns[0]
    max_col = raw.columns[1] if len(raw.columns) > 1 else None

    rows = []
    seq = 1
    for _, r in raw.iterrows():
        cname = clean_header_text(r[crit_col])
        if not cname or cname.lower() in {"nan", "total", "grand total"}:
            continue
        try:
            mval = float(r[max_col]) if max_col is not None and pd.notna(r[max_col]) else 10.0
        except Exception:
            mval = 10.0
        if mval <= 0:
            raise ValueError(f"Max_Marks must be > 0 for criterion '{cname}' in '{project_type}'.")
        rows.append(
            {
                "Project_Type": project_type,
                "Criterion_ID": f"{id_prefix}{seq}",
                "Criterion_Name": cname,
                "Max_Marks": mval,
            }
        )
        seq += 1
    return rows


def parse_criteria_file(uploaded_file) -> tuple[pd.DataFrame, pd.DataFrame]:
    name = uploaded_file.name.lower()
    if name.endswith(".csv"):
        raise ValueError(
            "Please upload an Excel (.xlsx / .xls) Criteria file containing 'In-House', 'Off-Campus Internship', and 'Guide' sheets."
        )

    xls = pd.ExcelFile(uploaded_file)
    panel_sheets: dict[str, str] = {}
    guide_sheets: dict[str, str] = {}
    single_guide_sheet: str | None = None

    for sheet_name in xls.sheet_names:
        norm = re.sub(r"[^a-z]", "", sheet_name.lower())
        if norm in {"guide", "guiderubric", "guidecriteria", "guidemarks"}:
            single_guide_sheet = sheet_name
            continue

        is_guide_sheet = norm.startswith("guide")
        if any(k in norm for k in ("offcampus", "internship", "offsite")):
            if is_guide_sheet:
                guide_sheets[TYPE_OFFCAMPUS] = sheet_name
            else:
                panel_sheets[TYPE_OFFCAMPUS] = sheet_name
        elif any(k in norm for k in ("inhouse", "internal")):
            if is_guide_sheet:
                guide_sheets[TYPE_INHOUSE] = sheet_name
            else:
                panel_sheets[TYPE_INHOUSE] = sheet_name

    missing_sheets = [t for t in (TYPE_INHOUSE, TYPE_OFFCAMPUS) if t not in panel_sheets]
    if missing_sheets:
        raise ValueError(
            f"Criteria Excel must contain sheets for both '{TYPE_INHOUSE}' and '{TYPE_OFFCAMPUS}'. "
            f"Missing: {', '.join(missing_sheets)}. Found sheets: {', '.join(xls.sheet_names)}."
        )

    panel_rows = []
    inhouse_df = pd.read_excel(xls, sheet_name=panel_sheets[TYPE_INHOUSE])
    offcampus_df = pd.read_excel(xls, sheet_name=panel_sheets[TYPE_OFFCAMPUS])

    panel_rows.extend(_parse_single_criteria_df(inhouse_df, TYPE_INHOUSE, "IH_C"))
    panel_rows.extend(_parse_single_criteria_df(offcampus_df, TYPE_OFFCAMPUS, "OC_C"))

    guide_rows = []
    if single_guide_sheet is not None:
        g_all_df = pd.read_excel(xls, sheet_name=single_guide_sheet)
        g_rows = _parse_single_criteria_df(g_all_df, TYPE_ALL, "G_C")
        if not g_rows:
            raise ValueError(f"The '{single_guide_sheet}' tab in the Criteria Excel has no valid criterion rows.")
        guide_rows.extend(g_rows)
    else:
        g_ih_sheet = guide_sheets.get(TYPE_INHOUSE, panel_sheets[TYPE_INHOUSE])
        g_oc_sheet = guide_sheets.get(TYPE_OFFCAMPUS, panel_sheets[TYPE_OFFCAMPUS])
        g_inhouse_df = pd.read_excel(xls, sheet_name=g_ih_sheet)
        g_offcampus_df = pd.read_excel(xls, sheet_name=g_oc_sheet)

        guide_rows.extend(_parse_single_criteria_df(g_inhouse_df, TYPE_INHOUSE, "GIH_C"))
        guide_rows.extend(_parse_single_criteria_df(g_offcampus_df, TYPE_OFFCAMPUS, "GOC_C"))

    cols = ["Project_Type", "Criterion_ID", "Criterion_Name", "Max_Marks"]
    return pd.DataFrame(panel_rows, columns=cols), pd.DataFrame(guide_rows, columns=cols)


def build_criterion_col_label(row) -> str:
    """Format criterion column header consistently with normalized whitespace."""
    cname = clean_header_text(row["Criterion_Name"])
    max_m = float(row["Max_Marks"])
    return f"{cname} (Max {max_m})"


def get_criteria_for_type(criteria_df: pd.DataFrame, project_type: str) -> pd.DataFrame:
    """Filter criteria rows for a specific Project Type (with 'All' fallback for Guide_Criteria)."""
    if criteria_df.empty:
        return criteria_df
    target_type = normalize_project_type(project_type)
    df = criteria_df.copy()

    if "Project_Type" not in df.columns or (df["Project_Type"].astype(str).str.strip() == "").all():
        return df.copy()

    matched = df[df["Project_Type"].apply(normalize_project_type) == target_type].copy()
    if not matched.empty:
        return matched

    universal = df[df["Project_Type"].apply(normalize_project_type) == TYPE_ALL].copy()
    if not universal.empty:
        return universal

    return df.copy()


def build_marks_headers_for_type(criteria_df: pd.DataFrame, project_type: str, is_guide: bool = False) -> list[str]:
    """Build exact column headers for Panel or Guide marks sheets."""
    type_crit_cols = [
        build_criterion_col_label(r)
        for _, r in get_criteria_for_type(criteria_df, project_type).iterrows()
    ]
    if is_guide:
        return [
            "Guide_ERP",
            "Guide_Name",
            "Panel_No",
            "Reg_No",
            "Student_Name",
            "Project_Type",
            "Status",
            *type_crit_cols,
            "Total_Marks",
            "Remarks",
            "Updated_By",
            "Updated_At",
        ]
    return [
        "Panel_No",
        "Reg_No",
        "Student_Name",
        "Project_Type",
        "Status",
        *type_crit_cols,
        "Total_Marks",
        "Remarks",
        "Updated_By",
        "Updated_At",
    ]


def get_prev_criterion_score(prev_row: dict, cname: str) -> float:
    """Safely retrieve a saved criterion score even if header spacing differed slightly."""
    if not prev_row:
        return 0.0
    raw = prev_row.get(cname, None)
    if raw is None:
        target_k = norm_col_key(cname)
        for k, v in prev_row.items():
            if norm_col_key(k) == target_k:
                raw = v
                break
    try:
        return float(raw) if raw not in (None, "", "AB") else 0.0
    except Exception:
        return 0.0


def is_valid_saved_record(row_dict: dict, max_possible: float) -> bool:
    """Verify whether a saved mark record is complete and valid (PRESENT with numeric total, or AB)."""
    if not row_dict:
        return False
    status = str(row_dict.get("Status", "")).strip().upper()
    remarks = str(row_dict.get("Remarks", "")).strip()
    if not remarks:
        return False
    if status == "AB":
        return str(row_dict.get("Total_Marks", "")).strip().upper() == "AB"
    if status == "PRESENT":
        try:
            tot = float(row_dict.get("Total_Marks", ""))
            return 0.0 <= tot <= (max_possible + 1e-6)
        except Exception:
            return False
    return False


def validate_and_compute_scores(
    crit_records: list[dict], raw_scores: dict[str, float], is_absent: bool
) -> tuple[dict, str | float, list[str]]:
    """Independently enforce [0, Max_Marks] server-side and compute Total_Marks (or 'AB')."""
    final_scores = {}
    errors = []
    if is_absent:
        for crow in crit_records:
            cname = build_criterion_col_label(crow)
            final_scores[cname] = "AB"
        return final_scores, "AB", []

    computed_total = 0.0
    for crow in crit_records:
        cname = build_criterion_col_label(crow)
        max_m = float(crow["Max_Marks"])
        val_raw = raw_scores.get(cname)
        try:
            val = float(val_raw)
        except Exception:
            errors.append(f"{cname}: invalid numeric value")
            continue
        if pd.isna(val) or val < 0.0 or val > max_m:
            errors.append(f"{cname}: must be between 0 and {max_m}")
        else:
            val_rounded = round(val, 2)
            final_scores[cname] = val_rounded
            computed_total += val_rounded

    return final_scores, round(computed_total, 2), errors


def verify_all_panel_students_saved(
    panel_students: pd.DataFrame,
    official_panel_no: str,
    criteria_df: pd.DataFrame,
    inhouse_headers: list[str],
    offcampus_headers: list[str],
) -> tuple[bool, list[str]]:
    """Re-fetch live panel mark sheets and verify every assigned student has a valid saved entry."""
    live_ih = _fetch_sheet_raw(SHEET_MARKS_INHOUSE, inhouse_headers)
    live_oc = _fetch_sheet_raw(SHEET_MARKS_OFFCAMPUS, offcampus_headers)
    missing = []
    for _, stu in panel_students.iterrows():
        reg_no = str(stu["Reg_No"]).strip().upper()
        stu_type = normalize_project_type(stu.get("Project_Type", TYPE_INHOUSE))
        target_df = live_oc if stu_type == TYPE_OFFCAMPUS else live_ih
        stu_crit = get_criteria_for_type(criteria_df, stu_type)
        max_possible = float(stu_crit["Max_Marks"].astype(float).sum()) if not stu_crit.empty else 0.0

        matched = target_df[
            (target_df["Reg_No"].astype(str).str.strip().str.upper() == reg_no)
            & (target_df["Panel_No"].apply(norm_panel) == official_panel_no)
        ]
        if matched.empty or not is_valid_saved_record(matched.iloc[0].to_dict(), max_possible):
            missing.append(reg_no)
    return len(missing) == 0, missing


def verify_all_guide_students_saved(
    guide_students: pd.DataFrame,
    guide_erp: str,
    guide_criteria_df: pd.DataFrame,
    g_inhouse_headers: list[str],
    g_offcampus_headers: list[str],
) -> tuple[bool, list[str]]:
    """Re-fetch live guide mark sheets and verify every mapped student has a valid saved entry."""
    live_ih = _fetch_sheet_raw(SHEET_GUIDE_MARKS_INHOUSE, g_inhouse_headers)
    live_oc = _fetch_sheet_raw(SHEET_GUIDE_MARKS_OFFCAMPUS, g_offcampus_headers)
    missing = []
    target_erp = norm_erp(guide_erp)
    for _, stu in guide_students.iterrows():
        reg_no = str(stu["Reg_No"]).strip().upper()
        stu_type = normalize_project_type(stu.get("Project_Type", TYPE_INHOUSE))
        target_df = live_oc if stu_type == TYPE_OFFCAMPUS else live_ih
        stu_crit = get_criteria_for_type(guide_criteria_df, stu_type)
        max_possible = float(stu_crit["Max_Marks"].astype(float).sum()) if not stu_crit.empty else 0.0

        matched = target_df[
            (target_df["Reg_No"].astype(str).str.strip().str.upper() == reg_no)
            & (target_df["Guide_ERP"].apply(norm_erp) == target_erp)
        ]
        if matched.empty or not is_valid_saved_record(matched.iloc[0].to_dict(), max_possible):
            missing.append(reg_no)
    return len(missing) == 0, missing


def enrich_marks_for_export(
    marks_df: pd.DataFrame, students_master: pd.DataFrame, guides_df: pd.DataFrame
) -> pd.DataFrame:
    """Attach complete Student + Guide mapping columns (Project_Title, Guide_ERP, Guide_Name, Guide_Email)."""
    if marks_df.empty or students_master.empty or "Reg_No" not in marks_df.columns:
        return marks_df.copy()

    stu = students_master.copy()
    stu["_reg_key"] = stu["Reg_No"].astype(str).str.strip().str.upper()
    stu["Mapped_Guide_ERP"] = stu.apply(
        lambda r: norm_erp(r.get("Guide_ERP", "")) or extract_erp_from_guide_text(r.get("Guide_Name", "")),
        axis=1,
    )
    stu["Mapped_Guide_Name"] = stu.get("Guide_Name", "")
    stu["Mapped_Project_Title"] = stu.get("Project_Title", "")

    if not guides_df.empty:
        g_map = guides_df.copy()
        g_map["_erp_key"] = g_map["Guide_ERP"].apply(norm_erp)
        g_map = g_map.drop_duplicates(subset=["_erp_key"])
        stu = pd.merge(
            stu,
            g_map[["_erp_key", "Guide_Email", "Guide_Name"]].rename(
                columns={"Guide_Email": "Mapped_Guide_Email", "Guide_Name": "_Sheet_Guide_Name"}
            ),
            left_on="Mapped_Guide_ERP",
            right_on="_erp_key",
            how="left",
        )
        stu["Mapped_Guide_Name"] = stu["_Sheet_Guide_Name"].fillna("").replace("", pd.NA).combine_first(
            stu["Mapped_Guide_Name"]
        ).fillna("")
    else:
        stu["Mapped_Guide_Email"] = ""

    out = marks_df.copy()
    out["_reg_key"] = out["Reg_No"].astype(str).str.strip().str.upper()
    add_cols = ["_reg_key", "Mapped_Project_Title", "Mapped_Guide_ERP", "Mapped_Guide_Name", "Mapped_Guide_Email"]
    merged = pd.merge(out, stu[add_cols].drop_duplicates(subset=["_reg_key"]), on="_reg_key", how="left")
    merged.drop(columns=["_reg_key"], inplace=True)
    return merged


def clear_panel_auth_state():
    for k in [
        "active_panel",
        "active_user",
        "panel_login_at",
        "otp_pending_panel",
        "otp_pending_user",
        "otp_pending_email",
        "otp_pending_scope",
    ]:
        st.session_state.pop(k, None)


def clear_guide_auth_state():
    for k in [
        "active_guide_erp",
        "active_guide_email",
        "active_guide_name",
        "guide_login_at",
        "guide_otp_pending_erp",
        "guide_otp_pending_email",
        "guide_otp_pending_name",
        "guide_otp_pending_scope",
    ]:
        st.session_state.pop(k, None)


# ---------------------------------------------------------
# 4. HEADER BANNER & TABS
# ---------------------------------------------------------
active_review_global = get_active_review()

st.markdown(
    f"""
    <div class="banner-box">
        <div class="banner-badge">✨ VELLORE INSTITUTE OF TECHNOLOGY • ACTIVE PHASE: {esc(active_review_global)}</div>
        <h2>🎓 VIT SCORE — PROJECT REVIEW EVALUATION PORTAL</h2>
        <p>School of Computer Science and Engineering &amp; Information Systems • Panel &amp; Guide Mark Submission</p>
    </div>
    """,
    unsafe_allow_html=True,
)

tab_panel, tab_guide, tab_admin = st.tabs(
    [
        "🧑‍🏫 Panel In-charge Mark Entry",
        "👨‍🏫 Guide Mark Entry",
        "🔐 Admin Setup & Master Export",
    ]
)

# ---------------------------------------------------------
# 5. TAB 1: PANEL IN-CHARGE MARK ENTRY (WITH HARDENED OTP)
# ---------------------------------------------------------
with tab_panel:
    active_review = get_active_review()

    if st.session_state.get("active_panel") and time.time() - st.session_state.get("panel_login_at", time.time()) > 1800:
        clear_panel_auth_state()
        st.warning("Panel session expired after 30 minutes. Please verify via OTP again.")

    active_panel = st.session_state.get("active_panel", "")
    active_user = st.session_state.get("active_user", "")

    if not (active_panel and active_user):
        st.markdown(
            f'<div class="section-card"><h3>🔑 Panel In-charge OTP Authentication ({esc(active_review)})</h3></div>',
            unsafe_allow_html=True,
        )
        col1, col2, col3 = st.columns([2, 2, 1])
        with col1:
            panel_input = st.text_input("Panel Number (e.g., P1 or 1)", key="panel_no_input").strip().upper()
        with col2:
            user_input = st.text_input(
                "Registered VIT Email or Username (e.g., abc or abc@vit.ac.in)", key="faculty_user_input"
            ).strip().lower()
        with col3:
            st.write("")
            st.write("")
            send_otp_btn = st.button("📧 Send OTP", type="primary", use_container_width=True, key="panel_send_otp")

        if send_otp_btn:
            if not panel_input or not user_input:
                st.error("Enter both Panel Number and Email/Username.")
            else:
                try:
                    panels_df = read_static_sheet(
                        "Panels", ("Panel_No", "Incharge_Name", "Incharge_Username", "Venue", "Slot")
                    )
                    if panels_df.empty:
                        st.error("No panels found in Google Sheets. Please ask Admin to upload the Panel Schedule PDF.")
                    else:
                        clean_user = extract_username(user_input)
                        clean_panel = norm_panel(panel_input)
                        panels_df["Panel_Norm"] = panels_df["Panel_No"].apply(norm_panel)
                        panels_df["User_Clean"] = panels_df["Incharge_Username"].apply(extract_username)

                        matched = panels_df[
                            (panels_df["Panel_Norm"] == clean_panel)
                            & (panels_df["User_Clean"] == clean_user)
                        ]
                        if matched.empty:
                            st.error("Invalid Panel Number or Email/Username. Check your assigned Panel Number and Email.")
                        else:
                            vit_domain = str(st.secrets.get("VIT_EMAIL_DOMAIN", "vit.ac.in")).strip().lower()
                            sheet_recipients = set()
                            for _, mr in matched.iterrows():
                                raw_val = str(mr["Incharge_Username"]).replace("'", "").strip().lower()
                                if "@" in raw_val:
                                    sheet_recipients.add(raw_val)
                                else:
                                    sheet_recipients.add(f"{extract_username(raw_val)}@{vit_domain}")

                            if len(sheet_recipients) != 1:
                                st.error(
                                    "Ambiguous panel configuration detected in the 'Panels' sheet. Contact Admin to resolve duplicate entries."
                                )
                            else:
                                recipient = next(iter(sheet_recipients))
                                if "@" in user_input and user_input != recipient:
                                    st.error(
                                        "The email address entered does not match the registered email for this Panel."
                                    )
                                else:
                                    scope_key = f"PANEL_{clean_panel}_{clean_user}"
                                    allowed, limit_msg = check_and_record_otp_send(scope_key)
                                    if not allowed:
                                        st.warning(limit_msg)
                                    else:
                                        otp_code = f"{secrets.randbelow(1000000):06d}"
                                        with st.spinner(f"Sending 6-digit OTP to {recipient}..."):
                                            send_otp_email(recipient, f"Panel {clean_panel}", otp_code)

                                        store_server_otp(scope_key, hmac_otp(otp_code, f"PANEL_{clean_panel}", clean_user))
                                        st.session_state["otp_pending_panel"] = clean_panel
                                        st.session_state["otp_pending_user"] = clean_user
                                        st.session_state["otp_pending_email"] = recipient
                                        st.session_state["otp_pending_scope"] = scope_key
                                        st.success(
                                            f"✅ A 6-digit OTP has been sent to **{recipient}** (valid for 5 minutes)."
                                        )
                except Exception as e:
                    st.error(f"Failed to send OTP: {e}")

        if st.session_state.get("otp_pending_scope"):
            pending_email = st.session_state.get("otp_pending_email", "")
            pending_panel = st.session_state.get("otp_pending_panel", "")
            pending_user = st.session_state.get("otp_pending_user", "")
            pending_scope = st.session_state.get("otp_pending_scope", "")

            st.markdown(
                f'<div class="otp-banner">📩 Enter the 6-digit OTP sent to <b>{esc(pending_email)}</b> for Panel <b>{esc(pending_panel)}</b></div>',
                unsafe_allow_html=True,
            )

            o_col1, o_col2, o_col3 = st.columns([2, 1, 1])
            with o_col1:
                entered_otp = st.text_input(
                    "6-Digit Verification OTP", max_chars=6, placeholder="e.g., 482910", key="otp_code_input"
                ).strip()
            with o_col2:
                st.write("")
                st.write("")
                verify_otp_btn = st.button("🔓 Verify & Load Panel", type="primary", use_container_width=True, key="panel_verify_otp")
            with o_col3:
                st.write("")
                st.write("")
                resend_btn = st.button("🔄 Resend OTP", use_container_width=True, key="panel_resend_otp")

            if resend_btn:
                allowed, limit_msg = check_and_record_otp_send(pending_scope)
                if not allowed:
                    st.warning(limit_msg)
                else:
                    try:
                        new_otp = f"{secrets.randbelow(1000000):06d}"
                        with st.spinner(f"Resending OTP to {pending_email}..."):
                            send_otp_email(pending_email, f"Panel {pending_panel}", new_otp)
                        store_server_otp(pending_scope, hmac_otp(new_otp, f"PANEL_{pending_panel}", pending_user))
                        st.success(f"✅ New OTP sent to **{pending_email}**.")
                    except Exception as e:
                        st.error(f"Could not resend OTP: {e}")

            if verify_otp_btn:
                if not entered_otp or len(entered_otp) != 6 or not entered_otp.isdigit():
                    st.error("Please enter a valid 6-digit numeric OTP.")
                else:
                    candidate = hmac_otp(entered_otp, f"PANEL_{pending_panel}", pending_user)
                    ok, err_msg = verify_server_otp(pending_scope, candidate)
                    if ok:
                        st.session_state["active_panel"] = pending_panel
                        st.session_state["active_user"] = pending_user
                        st.session_state["panel_login_at"] = time.time()
                        for k in ["otp_pending_panel", "otp_pending_user", "otp_pending_email", "otp_pending_scope"]:
                            st.session_state.pop(k, None)
                        st.rerun()
                    else:
                        st.error(err_msg)

    if active_panel and active_user:
        if st.button("🚪 Logout from Panel", key="panel_logout"):
            clear_panel_auth_state()
            st.rerun()
        try:
            ss = get_spreadsheet()
            panels_df = read_static_sheet(
                "Panels", ("Panel_No", "Incharge_Name", "Incharge_Username", "Venue", "Slot")
            )
            if panels_df.empty:
                st.error("No panels found in Google Sheets. Please ask Admin to upload the Panel Schedule PDF.")
                st.stop()

            students_df = read_static_sheet(
                "Students",
                ("Panel_No", "Reg_No", "Student_Name", "Project_Type", "Project_Title", "Guide_ERP", "Guide_Name"),
            )
            criteria_df = read_static_sheet(
                SHEET_PANEL_CRITERIA, ("Project_Type", "Criterion_ID", "Criterion_Name", "Max_Marks")
            )
            submitted_df = read_live_sheet(
                "Submitted_Marks", ("Panel_No", "Submitted_By", "Submitted_At", "Status")
            )

            panels_df["Panel_Norm"] = panels_df["Panel_No"].apply(norm_panel)
            panels_df["User_Clean"] = panels_df["Incharge_Username"].apply(extract_username)

            matched_panel = panels_df[
                (panels_df["Panel_Norm"] == norm_panel(active_panel))
                & (panels_df["User_Clean"] == active_user)
            ]

            if matched_panel.empty:
                st.error("Panel assignment could not be verified.")
            else:
                official_panel_no = norm_panel(matched_panel.iloc[0]["Panel_No"])
                incharge_name = str(matched_panel.iloc[0]["Incharge_Name"]).strip()
                venue_info = str(matched_panel.iloc[0].get("Venue", "")).strip()
                slot_info = str(matched_panel.iloc[0].get("Slot", "")).strip()
                extra_meta = " | ".join(
                    p for p in [f"Venue: **{venue_info}**" if venue_info else "", f"Slot: **{slot_info}**" if slot_info else ""] if p
                )
                st.success(
                    f"✅ OTP Verified | Phase: **{active_review}** | Panel **{official_panel_no}** | In-charge: **{incharge_name or active_user}** (`{active_user}`)"
                    + (f" | {extra_meta}" if extra_meta else "")
                )

                is_locked = (
                    not submitted_df.empty
                    and (submitted_df["Panel_No"].apply(norm_panel) == official_panel_no).any()
                )
                if is_locked:
                    st.warning(
                        "🔒 Marks for this panel have already been finalized and submitted. Contact Admin to unlock if edits are required."
                    )

                panel_students = students_df[
                    students_df["Panel_No"].apply(norm_panel) == official_panel_no
                ].copy()

                if panel_students.empty:
                    st.info("No students assigned to this panel yet.")
                elif criteria_df.empty:
                    st.warning("Panel evaluation criteria have not been uploaded by Admin yet.")
                else:
                    inhouse_headers = build_marks_headers_for_type(criteria_df, TYPE_INHOUSE, is_guide=False)
                    offcampus_headers = build_marks_headers_for_type(criteria_df, TYPE_OFFCAMPUS, is_guide=False)

                    marks_inhouse_df = read_live_sheet(SHEET_MARKS_INHOUSE, tuple(inhouse_headers))
                    marks_offcampus_df = read_live_sheet(SHEET_MARKS_OFFCAMPUS, tuple(offcampus_headers))

                    st.markdown(
                        f'<div class="section-card-teal"><h3>📝 Panel Student Evaluation Entry ({esc(active_review)})</h3></div>',
                        unsafe_allow_html=True,
                    )
                    st.caption(
                        f"Press Tab to move smoothly across criteria fields. Marks are automatically saved to '{MASTER_MARKS_SHEET}' under Label_N - {active_review} & Total - {active_review} so previous reviews are never overwritten."
                    )

                    saved_count = 0

                    for idx, stu in panel_students.iterrows():
                        reg_no = str(stu["Reg_No"]).strip().upper()
                        stu_name = str(stu["Student_Name"]).strip()
                        proj_title = str(stu["Project_Title"]).strip()
                        stu_proj_type = normalize_project_type(stu.get("Project_Type", TYPE_INHOUSE))

                        target_sheet_name = get_marks_sheet_name(stu_proj_type, is_guide=False)
                        opposite_sheet_name = get_opposite_marks_sheet_name(stu_proj_type, is_guide=False)
                        target_headers = (
                            offcampus_headers
                            if stu_proj_type == TYPE_OFFCAMPUS
                            else inhouse_headers
                        )
                        target_marks_df = (
                            marks_offcampus_df
                            if stu_proj_type == TYPE_OFFCAMPUS
                            else marks_inhouse_df
                        )

                        stu_criteria_df = get_criteria_for_type(criteria_df, stu_proj_type)
                        crit_records = stu_criteria_df.to_dict("records")
                        num_cols = min(4, max(1, len(crit_records)))
                        max_possible = sum(float(c["Max_Marks"]) for c in crit_records)

                        existing = target_marks_df[
                            (target_marks_df["Reg_No"].astype(str).str.strip().str.upper() == reg_no)
                            & (target_marks_df["Panel_No"].apply(norm_panel) == official_panel_no)
                        ]
                        prev_row = existing.iloc[0].to_dict() if not existing.empty else {}
                        prev_status = str(prev_row.get("Status", "")).upper()
                        row_valid = is_valid_saved_record(prev_row, max_possible)
                        if row_valid:
                            saved_count += 1

                        status_badge = (
                            f"🟢 SAVED ({prev_row.get('Total_Marks', '')})"
                            if row_valid and prev_status == "PRESENT"
                            else ("🟠 ABSENT (AB)" if row_valid and prev_status == "AB" else "🟣 PENDING")
                        )

                        with st.expander(
                            f"{status_badge}  |  [{stu_proj_type}]  |  {reg_no} — {stu_name}  •  {proj_title[:55]}",
                            expanded=not row_valid,
                        ):
                            pill_cls = (
                                "ptype-pill-offcampus"
                                if stu_proj_type == TYPE_OFFCAMPUS
                                else "ptype-pill-inhouse"
                            )
                            st.markdown(
                                f'<div class="{pill_cls}">📂 Panel Rubric ({esc(SHEET_PANEL_CRITERIA)}): {esc(stu_proj_type)} ({len(crit_records)} Criteria • Max {max_possible:.1f} → {esc(MASTER_MARKS_SHEET)} [{esc(active_review)}])</div>',
                                unsafe_allow_html=True,
                            )

                            is_absent = st.checkbox(
                                "Mark Student Absent (AB)",
                                value=(prev_status == "AB"),
                                key=f"ab_{reg_no}",
                                disabled=is_locked,
                            )

                            with st.form(key=f"eval_form_{reg_no}", border=False):
                                raw_entered_scores = {}
                                display_total = 0.0

                                for row_start in range(0, len(crit_records), num_cols):
                                    row_items = crit_records[row_start : row_start + num_cols]
                                    cols = st.columns(num_cols)
                                    for col_idx, crow in enumerate(row_items):
                                        c_idx = row_start + col_idx
                                        cname = build_criterion_col_label(crow)
                                        max_m = float(crow["Max_Marks"])
                                        default_m = min(max(get_prev_criterion_score(prev_row, cname), 0.0), max_m)

                                        with cols[col_idx]:
                                            val = st.number_input(
                                                cname,
                                                min_value=0.0,
                                                max_value=max_m,
                                                value=default_m,
                                                step=0.5,
                                                key=f"m_{reg_no}_{stu_proj_type}_{c_idx}",
                                                disabled=is_locked or is_absent,
                                            )
                                        raw_entered_scores[cname] = val
                                        if not is_absent:
                                            display_total += val

                                remarks = st.text_input(
                                    "Panel Remarks (Mandatory *)",
                                    value=str(prev_row.get("Remarks", "")),
                                    placeholder="Enter panel evaluation remarks (required)...",
                                    key=f"rem_{reg_no}",
                                    disabled=is_locked,
                                )

                                if is_absent:
                                    st.markdown(
                                        '<div class="score-pill-ab">⚠️ Status: <span>AB (Absent)</span></div>',
                                        unsafe_allow_html=True,
                                    )
                                else:
                                    st.markdown(
                                        f'<div class="score-pill">🎯 Total Score: <span>{display_total:.1f} / {max_possible:.1f}</span></div>',
                                        unsafe_allow_html=True,
                                    )

                                save_clicked = st.form_submit_button(
                                    f"💾 Save {active_review} Marks for {reg_no}",
                                    disabled=is_locked,
                                )

                            if save_clicked and not is_locked:
                                clean_remarks = remarks.strip()
                                validated_scores, computed_total, val_errors = validate_and_compute_scores(
                                    crit_records, raw_entered_scores, is_absent
                                )
                                if not clean_remarks:
                                    st.error("Panel Remarks are mandatory. Please enter remarks before saving.")
                                elif val_errors:
                                    st.error("Invalid marks detected:\n- " + "\n- ".join(val_errors))
                                else:
                                    new_record = {
                                        "Panel_No": official_panel_no,
                                        "Reg_No": reg_no,
                                        "Student_Name": stu_name,
                                        "Project_Type": stu_proj_type,
                                        "Status": "AB" if is_absent else "PRESENT",
                                        **validated_scores,
                                        "Total_Marks": computed_total,
                                        "Remarks": clean_remarks,
                                        "Updated_By": active_user,
                                        "Updated_At": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
                                    }
                                    # 1. Save to the auto-created unified master sheet under Label_N - <active_review>
                                    write_to_auto_master_sheet(
                                        ss,
                                        review_label=active_review,
                                        reg_no=reg_no,
                                        student_name=stu_name,
                                        panel_no=official_panel_no,
                                        project_type=stu_proj_type,
                                        status=new_record["Status"],
                                        validated_scores=validated_scores,
                                        computed_total=computed_total,
                                        remarks=clean_remarks,
                                    )
                                    # 2. Save to current working panel sheet for lock/export checks
                                    upsert_record(
                                        ss,
                                        target_sheet_name,
                                        target_headers,
                                        "Reg_No",
                                        reg_no,
                                        new_record,
                                    )
                                    delete_record_by_key(ss, opposite_sheet_name, "Reg_No", reg_no)
                                    append_audit(
                                        ss,
                                        "MARKS_SAVED",
                                        active_user,
                                        official_panel_no,
                                        reg_no,
                                        f"Phase={active_review}; Master={MASTER_MARKS_SHEET}; Type={stu_proj_type}; Status={new_record['Status']}; Total={new_record['Total_Marks']}",
                                    )
                                    st.success(
                                        f"Saved {active_review} marks for {reg_no} ({stu_name}) into '{MASTER_MARKS_SHEET}'."
                                    )
                                    time.sleep(0.4)
                                    st.rerun()

                    total_stu_count = len(panel_students)
                    pct = int((saved_count / total_stu_count) * 100) if total_stu_count > 0 else 0
                    st.markdown(
                        f"""
                        <div class="progress-banner">
                            📊 Evaluation Progress ({esc(active_review)}): {saved_count} / {total_stu_count} valid student records saved for Panel {esc(official_panel_no)} ({pct}%)
                            <div class="progress-track">
                                <div class="progress-fill" style="width: {pct}%;"></div>
                            </div>
                        </div>
                        """,
                        unsafe_allow_html=True,
                    )

                    if not is_locked:
                        if st.button(
                            "✅ Final Submit & Lock Panel Marks",
                            type="primary",
                            disabled=(saved_count < len(panel_students)),
                            key="panel_final_submit",
                        ):
                            fresh_sub = _fetch_sheet_raw(
                                "Submitted_Marks", ["Panel_No", "Submitted_By", "Submitted_At", "Status"]
                            )
                            if (
                                not fresh_sub.empty
                                and (fresh_sub["Panel_No"].apply(norm_panel) == official_panel_no).any()
                            ):
                                st.error("This panel has already been submitted. Refresh the page.")
                                st.stop()

                            all_ok, missing_regs = verify_all_panel_students_saved(
                                panel_students,
                                official_panel_no,
                                criteria_df,
                                inhouse_headers,
                                offcampus_headers,
                            )
                            if not all_ok:
                                st.error(
                                    "Cannot lock panel yet. Valid marks & remarks are missing in Google Sheets for: "
                                    + ", ".join(missing_regs)
                                )
                                st.stop()

                            submit_record = {
                                "Panel_No": official_panel_no,
                                "Submitted_By": active_user,
                                "Submitted_At": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
                                "Status": "SUBMITTED",
                            }
                            upsert_record(
                                ss,
                                "Submitted_Marks",
                                ["Panel_No", "Submitted_By", "Submitted_At", "Status"],
                                "Panel_No",
                                official_panel_no,
                                submit_record,
                            )
                            append_audit(
                                ss,
                                "PANEL_SUBMITTED",
                                active_user,
                                official_panel_no,
                                "",
                                f"Phase={active_review}; Final submission verified ({len(panel_students)} students)",
                            )
                            st.success(f"Panel {official_panel_no} marks locked and submitted to Admin!")
                            st.rerun()
        except Exception as e:
            st.error(f"Connection error: {e}")

# ---------------------------------------------------------
# 6. TAB 2: GUIDE MARK ENTRY (ADMIN-CONTROLLED + HARDENED OTP)
# ---------------------------------------------------------
with tab_guide:
    guide_portal_open = is_guide_entry_enabled()

    if not guide_portal_open:
        st.markdown(
            '<div class="section-card-amber"><h3>🔒 Guide Mark Entry — Currently Closed</h3></div>',
            unsafe_allow_html=True,
        )
        st.warning(
            "Guide Mark Entry is currently **disabled** by the Administrator. "
            "Please wait until the Admin enables Guide Mark Entry, then click Check Again below."
        )
        if st.button("🔄 Check Again", key="guide_check_enabled_btn"):
            st.cache_data.clear()
            st.rerun()
    else:
        if st.session_state.get("active_guide_erp") and time.time() - st.session_state.get("guide_login_at", time.time()) > 1800:
            clear_guide_auth_state()
            st.warning("Guide session expired after 30 minutes. Please verify via OTP again.")

        active_guide_erp = st.session_state.get("active_guide_erp", "")
        active_guide_email = st.session_state.get("active_guide_email", "")
        active_guide_name = st.session_state.get("active_guide_name", "")

        if not (active_guide_erp and active_guide_email):
            st.markdown(
                '<div class="section-card"><h3>🔑 Project Guide Email OTP Authentication</h3></div>',
                unsafe_allow_html=True,
            )
            st.caption(
                "Enter your registered Guide Email and Guide ERP ID from the 'Guides' directory to receive a 6-digit login OTP."
            )
            g_col1, g_col2, g_col3 = st.columns([2, 2, 1])
            with g_col1:
                guide_email_input = st.text_input(
                    "Registered VIT Email (e.g., faculty@vit.ac.in)", key="guide_email_login_input"
                ).strip().lower()
            with g_col2:
                guide_erp_input = st.text_input(
                    "Guide ERP ID (Recommended for unique verification)", key="guide_erp_login_input"
                ).strip()
            with g_col3:
                st.write("")
                st.write("")
                guide_send_otp_btn = st.button("📧 Send OTP", type="primary", use_container_width=True, key="guide_send_otp")

            if guide_send_otp_btn:
                if not guide_email_input and not guide_erp_input:
                    st.error("Enter your registered VIT Email and/or Guide ERP ID.")
                else:
                    try:
                        guides_df = read_live_sheet("Guides", ("Guide_ERP", "Guide_Name", "Guide_Email"))
                        if guides_df.empty:
                            st.error("No guides found in the 'Guides' tab. Please ask Admin to populate the Guides sheet.")
                        else:
                            guides_df["ERP_Norm"] = guides_df["Guide_ERP"].apply(norm_erp)
                            guides_df["Email_Clean"] = (
                                guides_df["Guide_Email"].astype(str).str.replace("'", "").str.strip().str.lower()
                            )
                            guides_df["User_Clean"] = guides_df["Email_Clean"].apply(extract_username)

                            matched_g = guides_df.copy()
                            if guide_email_input:
                                if "@" in guide_email_input:
                                    matched_g = matched_g[matched_g["Email_Clean"] == guide_email_input]
                                else:
                                    matched_g = matched_g[matched_g["User_Clean"] == extract_username(guide_email_input)]
                            if guide_erp_input:
                                matched_g = matched_g[matched_g["ERP_Norm"] == norm_erp(guide_erp_input)]

                            unique_identities = matched_g[["ERP_Norm", "Email_Clean"]].drop_duplicates()

                            if matched_g.empty:
                                st.error("Guide Email / ERP ID not found in the 'Guides' sheet. Please check your credentials.")
                            elif len(unique_identities) > 1:
                                st.error(
                                    "Multiple guide records matched your input. Please enter BOTH your exact **Registered VIT Email** and **Guide ERP ID** to uniquely identify your account (or contact Admin if duplicate entries exist)."
                                )
                            else:
                                g_row = matched_g.iloc[0]
                                g_erp_found = norm_erp(g_row["Guide_ERP"])
                                g_email_found = str(g_row["Email_Clean"]).strip()
                                g_name_found = str(g_row.get("Guide_Name", "")).strip()

                                if not g_erp_found or "@" not in g_email_found:
                                    st.error("Valid ERP ID and email are not configured for this guide in Google Sheets.")
                                else:
                                    g_scope_key = f"GUIDE_{g_erp_found}_{g_email_found}"
                                    allowed, limit_msg = check_and_record_otp_send(g_scope_key)
                                    if not allowed:
                                        st.warning(limit_msg)
                                    else:
                                        otp_code = f"{secrets.randbelow(1000000):06d}"
                                        with st.spinner(f"Sending 6-digit OTP to {g_email_found}..."):
                                            send_otp_email(g_email_found, f"Guide ERP {g_erp_found}", otp_code)

                                        store_server_otp(
                                            g_scope_key, hmac_otp(otp_code, f"GUIDE_{g_erp_found}", g_email_found)
                                        )
                                        st.session_state["guide_otp_pending_erp"] = g_erp_found
                                        st.session_state["guide_otp_pending_email"] = g_email_found
                                        st.session_state["guide_otp_pending_name"] = g_name_found
                                        st.session_state["guide_otp_pending_scope"] = g_scope_key
                                        st.success(
                                            f"✅ A 6-digit OTP has been sent to **{g_email_found}** (valid for 5 minutes)."
                                        )
                    except Exception as e:
                        st.error(f"Failed to send Guide OTP: {e}")

            if st.session_state.get("guide_otp_pending_scope"):
                g_pend_email = st.session_state.get("guide_otp_pending_email", "")
                g_pend_erp = st.session_state.get("guide_otp_pending_erp", "")
                g_pend_name = st.session_state.get("guide_otp_pending_name", "")
                g_pend_scope = st.session_state.get("guide_otp_pending_scope", "")

                st.markdown(
                    f'<div class="otp-banner">📩 Enter the 6-digit OTP sent to <b>{esc(g_pend_email)}</b> (Guide ERP: <b>{esc(g_pend_erp)}</b>)</div>',
                    unsafe_allow_html=True,
                )

                go_col1, go_col2, go_col3 = st.columns([2, 1, 1])
                with go_col1:
                    g_entered_otp = st.text_input(
                        "6-Digit Verification OTP", max_chars=6, placeholder="e.g., 482910", key="guide_otp_code_input"
                    ).strip()
                with go_col2:
                    st.write("")
                    st.write("")
                    g_verify_btn = st.button("🔓 Verify & Load Students", type="primary", use_container_width=True, key="guide_verify_otp")
                with go_col3:
                    st.write("")
                    st.write("")
                    g_resend_btn = st.button("🔄 Resend OTP", use_container_width=True, key="guide_resend_otp")

                if g_resend_btn:
                    allowed, limit_msg = check_and_record_otp_send(g_pend_scope)
                    if not allowed:
                        st.warning(limit_msg)
                    else:
                        try:
                            new_otp = f"{secrets.randbelow(1000000):06d}"
                            with st.spinner(f"Resending OTP to {g_pend_email}..."):
                                send_otp_email(g_pend_email, f"Guide ERP {g_pend_erp}", new_otp)
                            store_server_otp(
                                g_pend_scope, hmac_otp(new_otp, f"GUIDE_{g_pend_erp}", g_pend_email)
                            )
                            st.success(f"✅ New OTP sent to **{g_pend_email}**.")
                        except Exception as e:
                            st.error(f"Could not resend OTP: {e}")

                if g_verify_btn:
                    if not g_entered_otp or len(g_entered_otp) != 6 or not g_entered_otp.isdigit():
                        st.error("Please enter a valid 6-digit numeric OTP.")
                    else:
                        candidate = hmac_otp(g_entered_otp, f"GUIDE_{g_pend_erp}", g_pend_email)
                        ok, err_msg = verify_server_otp(g_pend_scope, candidate)
                        if ok:
                            st.session_state["active_guide_erp"] = g_pend_erp
                            st.session_state["active_guide_email"] = g_pend_email
                            st.session_state["active_guide_name"] = g_pend_name
                            st.session_state["guide_login_at"] = time.time()
                            for k in [
                                "guide_otp_pending_erp",
                                "guide_otp_pending_email",
                                "guide_otp_pending_name",
                                "guide_otp_pending_scope",
                            ]:
                                st.session_state.pop(k, None)
                            st.rerun()
                        else:
                            st.error(err_msg)

        if active_guide_erp and active_guide_email:
            if st.button("🚪 Logout from Guide Portal", key="guide_logout"):
                clear_guide_auth_state()
                st.rerun()
            try:
                ss = get_spreadsheet()
                students_df = read_static_sheet(
                    "Students",
                    ("Panel_No", "Reg_No", "Student_Name", "Project_Type", "Project_Title", "Guide_ERP", "Guide_Name"),
                )
                guide_criteria_df = read_static_sheet(
                    SHEET_GUIDE_CRITERIA, ("Project_Type", "Criterion_ID", "Criterion_Name", "Max_Marks")
                )
                submitted_guide_df = read_live_sheet(
                    SHEET_SUBMITTED_GUIDE_MARKS, ("Guide_ERP", "Guide_Name", "Submitted_By", "Submitted_At", "Status")
                )

                st.success(
                    f"✅ OTP Verified | Guide: **{active_guide_name or active_guide_email}** | ERP ID: **{active_guide_erp}** (`{active_guide_email}`)"
                )

                is_guide_locked = (
                    not submitted_guide_df.empty
                    and (submitted_guide_df["Guide_ERP"].apply(norm_erp) == norm_erp(active_guide_erp)).any()
                )
                if is_guide_locked:
                    st.warning(
                        "🔒 Guide marks have already been finalized and submitted. Contact Admin to unlock if edits are required."
                    )

                if students_df.empty:
                    st.info("No students uploaded in Google Sheets yet.")
                else:
                    students_df["ERP_Norm"] = students_df.apply(
                        lambda r: norm_erp(r.get("Guide_ERP", "")) or extract_erp_from_guide_text(r.get("Guide_Name", "")),
                        axis=1,
                    )
                    guide_students = students_df[students_df["ERP_Norm"] == norm_erp(active_guide_erp)].copy()

                    if guide_students.empty:
                        st.info(f"No students are currently mapped to Guide ERP ID **{active_guide_erp}**.")
                    elif guide_criteria_df.empty:
                        st.warning(f"Guide evaluation criteria ('{SHEET_GUIDE_CRITERIA}' tab) have not been uploaded by Admin yet.")
                    else:
                        g_inhouse_headers = build_marks_headers_for_type(guide_criteria_df, TYPE_INHOUSE, is_guide=True)
                        g_offcampus_headers = build_marks_headers_for_type(guide_criteria_df, TYPE_OFFCAMPUS, is_guide=True)

                        g_marks_inhouse_df = read_live_sheet(SHEET_GUIDE_MARKS_INHOUSE, tuple(g_inhouse_headers))
                        g_marks_offcampus_df = read_live_sheet(SHEET_GUIDE_MARKS_OFFCAMPUS, tuple(g_offcampus_headers))

                        st.markdown(
                            '<div class="section-card-teal"><h3>📝 Guided Students Evaluation Entry</h3></div>',
                            unsafe_allow_html=True,
                        )
                        st.caption(
                            f"Guide rubrics are loaded from '{SHEET_GUIDE_CRITERIA}' and automatically saved to '{MASTER_MARKS_SHEET}' under Label_N - Guide & Total - Guide."
                        )

                        g_saved_count = 0

                        for idx, stu in guide_students.iterrows():
                            reg_no = str(stu["Reg_No"]).strip().upper()
                            stu_name = str(stu["Student_Name"]).strip()
                            stu_panel = norm_panel(stu.get("Panel_No", ""))
                            proj_title = str(stu["Project_Title"]).strip()
                            stu_proj_type = normalize_project_type(stu.get("Project_Type", TYPE_INHOUSE))

                            target_sheet_name = get_marks_sheet_name(stu_proj_type, is_guide=True)
                            opposite_sheet_name = get_opposite_marks_sheet_name(stu_proj_type, is_guide=True)
                            target_headers = (
                                g_offcampus_headers
                                if stu_proj_type == TYPE_OFFCAMPUS
                                else g_inhouse_headers
                            )
                            target_marks_df = (
                                g_marks_offcampus_df
                                if stu_proj_type == TYPE_OFFCAMPUS
                                else g_marks_inhouse_df
                            )

                            stu_criteria_df = get_criteria_for_type(guide_criteria_df, stu_proj_type)
                            crit_records = stu_criteria_df.to_dict("records")
                            num_cols = min(4, max(1, len(crit_records)))
                            max_possible = sum(float(c["Max_Marks"]) for c in crit_records)

                            existing = target_marks_df[
                                (target_marks_df["Reg_No"].astype(str).str.strip().str.upper() == reg_no)
                                & (target_marks_df["Guide_ERP"].apply(norm_erp) == norm_erp(active_guide_erp))
                            ]
                            prev_row = existing.iloc[0].to_dict() if not existing.empty else {}
                            prev_status = str(prev_row.get("Status", "")).upper()
                            row_valid = is_valid_saved_record(prev_row, max_possible)
                            if row_valid:
                                g_saved_count += 1

                            status_badge = (
                                f"🟢 SAVED ({prev_row.get('Total_Marks', '')})"
                                if row_valid and prev_status == "PRESENT"
                                else ("🟠 ABSENT (AB)" if row_valid and prev_status == "AB" else "🟣 PENDING")
                            )

                            with st.expander(
                                f"{status_badge}  |  Panel {stu_panel}  |  [{stu_proj_type}]  |  {reg_no} — {stu_name}  •  {proj_title[:45]}",
                                expanded=not row_valid,
                            ):
                                pill_cls = (
                                    "ptype-pill-offcampus"
                                    if stu_proj_type == TYPE_OFFCAMPUS
                                    else "ptype-pill-inhouse"
                                )
                                st.markdown(
                                    f'<div class="{pill_cls}">📂 Guide Rubric ({esc(SHEET_GUIDE_CRITERIA)} • {esc(stu_proj_type)}): {len(crit_records)} Criteria • Max {max_possible:.1f} → {esc(MASTER_MARKS_SHEET)} [Guide]</div>',
                                    unsafe_allow_html=True,
                                )

                                is_absent = st.checkbox(
                                    "Mark Student Absent / Not Applicable (AB)",
                                    value=(prev_status == "AB"),
                                    key=f"g_ab_{reg_no}",
                                    disabled=is_guide_locked,
                                )

                                with st.form(key=f"guide_eval_form_{reg_no}", border=False):
                                    raw_entered_scores = {}
                                    display_total = 0.0

                                    for row_start in range(0, len(crit_records), num_cols):
                                        row_items = crit_records[row_start : row_start + num_cols]
                                        cols = st.columns(num_cols)
                                        for col_idx, crow in enumerate(row_items):
                                            c_idx = row_start + col_idx
                                            cname = build_criterion_col_label(crow)
                                            max_m = float(crow["Max_Marks"])
                                            default_m = min(max(get_prev_criterion_score(prev_row, cname), 0.0), max_m)

                                            with cols[col_idx]:
                                                val = st.number_input(
                                                    cname,
                                                    min_value=0.0,
                                                    max_value=max_m,
                                                    value=default_m,
                                                    step=0.5,
                                                    key=f"gm_{reg_no}_{stu_proj_type}_{c_idx}",
                                                    disabled=is_guide_locked or is_absent,
                                                )
                                            raw_entered_scores[cname] = val
                                            if not is_absent:
                                                display_total += val

                                    g_remarks = st.text_input(
                                        "Guide Remarks (Mandatory *)",
                                        value=str(prev_row.get("Remarks", "")),
                                        placeholder="Enter guide evaluation remarks (required)...",
                                        key=f"g_rem_{reg_no}",
                                        disabled=is_guide_locked,
                                    )

                                    if is_absent:
                                        st.markdown(
                                            '<div class="score-pill-ab">⚠️ Status: <span>AB (Absent)</span></div>',
                                            unsafe_allow_html=True,
                                        )
                                    else:
                                        st.markdown(
                                            f'<div class="score-pill">🎯 Guide Total Score: <span>{display_total:.1f} / {max_possible:.1f}</span></div>',
                                            unsafe_allow_html=True,
                                        )

                                    g_save_clicked = st.form_submit_button(
                                        f"💾 Save Guide Marks for {reg_no}",
                                        disabled=is_guide_locked,
                                    )

                                if g_save_clicked and not is_guide_locked:
                                    clean_g_remarks = g_remarks.strip()
                                    validated_scores, computed_total, val_errors = validate_and_compute_scores(
                                        crit_records, raw_entered_scores, is_absent
                                    )
                                    if not clean_g_remarks:
                                        st.error("Guide Remarks are mandatory. Please enter remarks before saving.")
                                    elif val_errors:
                                        st.error("Invalid marks detected:\n- " + "\n- ".join(val_errors))
                                    else:
                                        new_record = {
                                            "Guide_ERP": norm_erp(active_guide_erp),
                                            "Guide_Name": active_guide_name or str(stu.get("Guide_Name", "")).strip(),
                                            "Panel_No": stu_panel,
                                            "Reg_No": reg_no,
                                            "Student_Name": stu_name,
                                            "Project_Type": stu_proj_type,
                                            "Status": "AB" if is_absent else "PRESENT",
                                            **validated_scores,
                                            "Total_Marks": computed_total,
                                            "Remarks": clean_g_remarks,
                                            "Updated_By": active_guide_email,
                                            "Updated_At": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
                                        }
                                        # 1. Save to the auto-created unified master sheet under Label_N - Guide
                                        write_to_auto_master_sheet(
                                            ss,
                                            review_label="Guide",
                                            reg_no=reg_no,
                                            student_name=stu_name,
                                            panel_no=stu_panel,
                                            project_type=stu_proj_type,
                                            status=new_record["Status"],
                                            validated_scores=validated_scores,
                                            computed_total=computed_total,
                                            remarks=clean_g_remarks,
                                        )
                                        # 2. Save to working guide sheet for lock/export checks
                                        upsert_record(
                                            ss,
                                            target_sheet_name,
                                            target_headers,
                                            "Reg_No",
                                            reg_no,
                                            new_record,
                                        )
                                        delete_record_by_key(ss, opposite_sheet_name, "Reg_No", reg_no)
                                        append_audit(
                                            ss,
                                            "GUIDE_MARKS_SAVED",
                                            active_guide_email,
                                            stu_panel,
                                            reg_no,
                                            f"ERP={active_guide_erp}; Master={MASTER_MARKS_SHEET}; Status={new_record['Status']}; Total={new_record['Total_Marks']}",
                                        )
                                        st.success(
                                            f"Saved Guide marks for {reg_no} ({stu_name}) into '{MASTER_MARKS_SHEET}'."
                                        )
                                        time.sleep(0.4)
                                        st.rerun()

                        g_total_count = len(guide_students)
                        g_pct = int((g_saved_count / g_total_count) * 100) if g_total_count > 0 else 0
                        st.markdown(
                            f"""
                            <div class="progress-banner">
                                📊 Guide Evaluation Progress: {g_saved_count} / {g_total_count} valid student records saved ({g_pct}%)
                                <div class="progress-track">
                                    <div class="progress-fill" style="width: {g_pct}%;"></div>
                                </div>
                            </div>
                            """,
                            unsafe_allow_html=True,
                        )

                        if not is_guide_locked:
                            if st.button(
                                "✅ Final Submit & Lock Guide Marks",
                                type="primary",
                                disabled=(g_saved_count < len(guide_students)),
                                key="guide_final_submit",
                            ):
                                fresh_gsub = _fetch_sheet_raw(
                                    SHEET_SUBMITTED_GUIDE_MARKS,
                                    ["Guide_ERP", "Guide_Name", "Submitted_By", "Submitted_At", "Status"],
                                )
                                if (
                                    not fresh_gsub.empty
                                    and (fresh_gsub["Guide_ERP"].apply(norm_erp) == norm_erp(active_guide_erp)).any()
                                ):
                                    st.error("Your guide marks have already been submitted. Refresh the page.")
                                    st.stop()

                                all_g_ok, missing_g_regs = verify_all_guide_students_saved(
                                    guide_students,
                                    active_guide_erp,
                                    guide_criteria_df,
                                    g_inhouse_headers,
                                    g_offcampus_headers,
                                )
                                if not all_g_ok:
                                    st.error(
                                        "Cannot lock guide marks yet. Valid guide marks & remarks are missing in Google Sheets for: "
                                        + ", ".join(missing_g_regs)
                                    )
                                    st.stop()

                                submit_record = {
                                    "Guide_ERP": norm_erp(active_guide_erp),
                                    "Guide_Name": active_guide_name,
                                    "Submitted_By": active_guide_email,
                                    "Submitted_At": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
                                    "Status": "SUBMITTED",
                                }
                                upsert_record(
                                    ss,
                                    SHEET_SUBMITTED_GUIDE_MARKS,
                                    ["Guide_ERP", "Guide_Name", "Submitted_By", "Submitted_At", "Status"],
                                    "Guide_ERP",
                                    norm_erp(active_guide_erp),
                                    submit_record,
                                )
                                append_audit(
                                    ss,
                                    "GUIDE_MARKS_SUBMITTED",
                                    active_guide_email,
                                    "",
                                    "",
                                    f"Guide ERP {active_guide_erp} final submission verified ({len(guide_students)} students)",
                                )
                                st.success("Your guide marks have been locked and submitted to Admin!")
                                st.rerun()
            except Exception as e:
                st.error(f"Connection error: {e}")

# ---------------------------------------------------------
# 7. TAB 3: ADMIN SETUP, PREVIEW, ONE-CLICK EMAILS & MASTER EXPORT
# ---------------------------------------------------------
with tab_admin:
    st.markdown(
        '<div class="section-card"><h3>🔐 Administrator Authentication</h3></div>',
        unsafe_allow_html=True,
    )

    if st.session_state.get("admin_logged_in") and time.time() - st.session_state.get("admin_login_at", time.time()) > 3600:
        st.session_state["admin_logged_in"] = False
        st.warning("Administrator session expired after 60 minutes. Please log in again.")

    if st.session_state.get("admin_logged_in", False):
        if st.button("🚪 Admin Logout", key="admin_logout"):
            st.session_state["admin_logged_in"] = False
            st.session_state.pop("admin_login_at", None)
            st.session_state.pop("pending_upload_preview", None)
            st.rerun()

    if not st.session_state.get("admin_logged_in", False):
        a_col1, a_col2, a_col3 = st.columns([2, 2, 1])
        with a_col1:
            admin_u = st.text_input("Admin Username", key="adm_u")
        with a_col2:
            admin_p = st.text_input("Admin Password", type="password", key="adm_p")
        with a_col3:
            st.write("")
            st.write("")
            if st.button("🔓 Login", type="primary", use_container_width=True, key="admin_login_btn"):
                locked_out, lock_msg = check_admin_lockout(admin_u)
                if locked_out:
                    st.error(lock_msg)
                else:
                    configured_user = st.secrets.get("ADMIN_USER", "")
                    configured_pass = st.secrets.get("ADMIN_PASS", "")
                    if not configured_user or not configured_pass:
                        st.error("Admin credentials are not configured in Streamlit secrets. Set ADMIN_USER and ADMIN_PASS.")
                    elif (
                        hmac.compare_digest(admin_u, configured_user)
                        and hmac.compare_digest(
                            hashlib.sha256(admin_p.encode("utf-8")).digest(),
                            hashlib.sha256(configured_pass.encode("utf-8")).digest(),
                        )
                    ):
                        clear_admin_failures(admin_u)
                        st.session_state["admin_logged_in"] = True
                        st.session_state["admin_user_saved"] = admin_u
                        st.session_state["admin_login_at"] = time.time()
                        st.rerun()
                    else:
                        rem = record_admin_failure(admin_u)
                        if rem == 0:
                            st.error("Too many failed administrator attempts. Account locked for 5 minutes.")
                        else:
                            st.error(f"Invalid administrator credentials. {rem} attempt(s) remaining before lockout.")
    else:
        try:
            ss = get_spreadsheet()
            admin_actor = st.session_state.get("admin_user_saved", "admin")
            st.success("✅ Admin authenticated and connected to Google Sheets.")

            # ---------------------------------------------------------
            # ADMIN CONTROL: ACTIVE REVIEW PHASE SWITCHER
            # ---------------------------------------------------------
            st.markdown(
                '<div class="section-card"><h3>🔁 Active Review Phase Control</h3></div>',
                unsafe_allow_html=True,
            )
            current_review = get_active_review()
            r_col1, r_col2 = st.columns([3, 1])
            with r_col1:
                selected_review = st.selectbox(
                    f"Select Active Review Phase (currently writing to '{MASTER_MARKS_SHEET}')",
                    REVIEW_PHASES,
                    index=REVIEW_PHASES.index(current_review),
                    key="admin_review_selector",
                )
            with r_col2:
                st.write("")
                st.write("")
                if st.button(
                    "💾 Apply Review Phase",
                    type="primary",
                    use_container_width=True,
                    disabled=(selected_review == current_review),
                    key="admin_apply_review_btn",
                ):
                    set_active_review(ss, selected_review, admin_actor)
                    append_audit(ss, "REVIEW_PHASE_CHANGED", admin_actor, "", "", f"{current_review} -> {selected_review}")
                    st.cache_data.clear()
                    st.success(f"Active review phase switched to **{selected_review}**.")
                    st.rerun()

            # ---------------------------------------------------------
            # ADMIN CONTROL: ENABLE / DISABLE GUIDE MARK ENTRY PORTAL
            # ---------------------------------------------------------
            st.markdown(
                '<div class="section-card"><h3>🎛️ Guide Mark Entry Access Control</h3></div>',
                unsafe_allow_html=True,
            )
            current_guide_enabled = is_guide_entry_enabled()
            g_ctrl_col1, g_ctrl_col2 = st.columns([3, 1])
            with g_ctrl_col1:
                if current_guide_enabled:
                    st.success("🟢 **Guide Mark Entry Status: ENABLED** — Project guides can log in via OTP and submit marks.")
                else:
                    st.warning("🔴 **Guide Mark Entry Status: DISABLED** — Guide Mark Entry is locked until you click Enable.")
            with g_ctrl_col2:
                if current_guide_enabled:
                    if st.button("🔴 Disable Guide Mark Entry", use_container_width=True, key="admin_disable_guide_btn"):
                        set_guide_entry_enabled(ss, False, admin_actor)
                        append_audit(ss, "GUIDE_ENTRY_DISABLED", admin_actor, "", "", "Admin disabled Guide Mark Entry")
                        st.cache_data.clear()
                        st.rerun()
                else:
                    if st.button("🟢 Enable Guide Mark Entry", type="primary", use_container_width=True, key="admin_enable_guide_btn"):
                        set_guide_entry_enabled(ss, True, admin_actor)
                        append_audit(ss, "GUIDE_ENTRY_ENABLED", admin_actor, "", "", "Admin enabled Guide Mark Entry")
                        st.cache_data.clear()
                        st.rerun()

            st.markdown(
                '<div class="section-card-amber"><h3>📂 Schedule &amp; Criteria Configuration (Preview Before Saving)</h3></div>',
                unsafe_allow_html=True,
            )

            u_col1, u_col2 = st.columns(2)
            with u_col1:
                pdf_file = st.file_uploader("1. Upload Panel Schedule PDF", type=["pdf"])
            with u_col2:
                crit_file = st.file_uploader(
                    "2. Upload Criteria Excel (Sheets: 'In-House', 'Off-Campus Internship', and 'Guide')",
                    type=["xlsx", "xls"],
                )

            act_col1, act_col2 = st.columns([2, 1])
            with act_col1:
                preview_btn = st.button(
                    "🔍 Step 1: Parse & Preview Schedule + Criteria",
                    type="primary",
                    use_container_width=True,
                )
            with act_col2:
                reset_btn = st.button(
                    "🗑️ Reset / Clear All Google Sheet Tabs",
                    use_container_width=True,
                )

            if reset_btn:
                st.session_state["reset_confirmation_required"] = True
                st.session_state["reset_backup_bytes"] = make_backup_workbook(ss)

            if st.session_state.get("reset_confirmation_required"):
                st.error("DANGER: This permanently clears all evaluation data and configuration tabs.")
                st.download_button(
                    "⬇️ Download complete backup before reset",
                    data=st.session_state.get("reset_backup_bytes", b""),
                    file_name=f"VIT_SCORE_Backup_{datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx",
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                )
                confirm_reset = st.checkbox(
                    "I have downloaded the backup and understand that all listed tabs will be cleared.",
                    key="confirm_full_reset",
                )
                c_yes, c_no = st.columns(2)
                with c_yes:
                    if st.button("⚠️ Confirm permanent reset", type="primary", disabled=not confirm_reset):
                        for tname in [
                            "Panels",
                            "Students",
                            SHEET_PANEL_CRITERIA,
                            SHEET_GUIDE_CRITERIA,
                            SHEET_PORTAL_SETTINGS,
                            MASTER_MARKS_SHEET,
                            SHEET_MARKS_INHOUSE,
                            SHEET_MARKS_OFFCAMPUS,
                            SHEET_GUIDE_MARKS_INHOUSE,
                            SHEET_GUIDE_MARKS_OFFCAMPUS,
                            "Submitted_Marks",
                            SHEET_SUBMITTED_GUIDE_MARKS,
                            "Audit_Log",
                        ]:
                            try:
                                run_with_retry(lambda n=tname: ss.worksheet(n).clear())
                            except WorksheetNotFound:
                                pass
                        st.cache_data.clear()
                        st.session_state.pop("reset_confirmation_required", None)
                        st.session_state.pop("reset_backup_bytes", None)
                        st.session_state.pop("confirm_full_reset", None)
                        st.session_state.pop("pending_upload_preview", None)
                        st.success("All selected tabs cleared after backup confirmation.")
                        st.rerun()
                with c_no:
                    if st.button("Cancel reset"):
                        st.session_state.pop("reset_confirmation_required", None)
                        st.session_state.pop("reset_backup_bytes", None)
                        st.rerun()

            if preview_btn:
                if pdf_file is None or crit_file is None:
                    st.warning("Please upload both the Panel Schedule PDF and the Evaluation Criteria Excel file.")
                else:
                    try:
                        with st.spinner("Parsing uploaded files, validating records, and preparing safety backup..."):
                            panels_df_p, students_df_p = parse_schedule_pdf(pdf_file.read())
                            panel_criteria_p, guide_criteria_p = parse_criteria_file(crit_file)

                            inhouse_crit = get_criteria_for_type(panel_criteria_p, TYPE_INHOUSE)
                            offcampus_crit = get_criteria_for_type(panel_criteria_p, TYPE_OFFCAMPUS)

                            if panels_df_p.empty or students_df_p.empty or inhouse_crit.empty or offcampus_crit.empty:
                                st.error(
                                    "Validation failed: ensure the PDF has panels/students and BOTH criteria sheets "
                                    "('In-House' and 'Off-Campus Internship') contain valid criteria rows."
                                )
                                st.stop()
                            if students_df_p["Reg_No"].astype(str).str.strip().duplicated().any():
                                st.error("Validation failed: duplicate Register Numbers were detected in the parsed student list.")
                                st.stop()
                            for ptype_label, sub_crit in ((TYPE_INHOUSE, inhouse_crit), (TYPE_OFFCAMPUS, offcampus_crit)):
                                if sub_crit["Criterion_Name"].astype(str).str.strip().duplicated().any():
                                    st.error(f"Validation failed: criterion names inside '{ptype_label}' sheet must be unique.")
                                    st.stop()
                            for g_ptype, g_sub in guide_criteria_p.groupby("Project_Type"):
                                if g_sub["Criterion_Name"].astype(str).str.strip().duplicated().any():
                                    st.error(f"Validation failed: criterion names inside Guide ({g_ptype}) sheet must be unique.")
                                    st.stop()

                            backup_bytes = make_backup_workbook(ss)
                            st.session_state["pending_upload_preview"] = {
                                "panels_df": panels_df_p,
                                "students_df": students_df_p,
                                "panel_criteria_df": panel_criteria_p,
                                "guide_criteria_df": guide_criteria_p,
                                "backup_bytes": backup_bytes,
                                "parsed_at": datetime.now().strftime("%Y%m%d_%H%M%S"),
                            }
                            st.success(
                                "✅ Files parsed & validated! Review the extracted preview below before saving to Google Sheets."
                            )
                    except Exception as parse_err:
                        st.error(f"Parsing / validation failed: {parse_err}")

            preview_data = st.session_state.get("pending_upload_preview")
            if preview_data:
                p_panels = preview_data["panels_df"]
                p_students = preview_data["students_df"]
                p_crit = preview_data["panel_criteria_df"]
                p_gcrit = preview_data["guide_criteria_df"]

                st.info(
                    f"👀 **Parsed Preview Ready:** {len(p_panels)} Panels | {len(p_students)} Students | "
                    f"{len(p_crit)} Panel Criteria | {len(p_gcrit)} Guide Criteria"
                )
                pv1, pv2, pv3, pv4 = st.tabs(
                    ["Panels Preview", "Students Preview", "Panel Criteria", "Guide Criteria"]
                )
                with pv1:
                    st.dataframe(p_panels, use_container_width=True, hide_index=True)
                with pv2:
                    st.dataframe(p_students, use_container_width=True, hide_index=True)
                with pv3:
                    st.dataframe(p_crit, use_container_width=True, hide_index=True)
                with pv4:
                    st.dataframe(p_gcrit, use_container_width=True, hide_index=True)

                st.download_button(
                    "⬇️ Download Pre-Upload Safety Backup (.xlsx)",
                    data=preview_data["backup_bytes"],
                    file_name=f"VIT_SCORE_PreUpload_Backup_{preview_data['parsed_at']}.xlsx",
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                )

                reset_marks_on_upload = st.checkbox(
                    "⚠️ Clear working marks & submission locks to start a new review (All_Marks_Master is ALWAYS preserved)",
                    value=False,
                    key="reset_marks_on_upload",
                )
                confirm_wipe_marks = True
                if reset_marks_on_upload:
                    st.warning(
                        "Checking this clears Marks_InHouse, Marks_OffCampus, Guide_Marks_InHouse, "
                        "Guide_Marks_OffCampus, Submitted_Marks, and Submitted_Guide_Marks. "
                        f"Your unified '{MASTER_MARKS_SHEET}' sheet will NOT be cleared."
                    )
                    confirm_wipe_marks = st.checkbox(
                        "I confirm clearing the working mark sheets & locks for the new review.",
                        value=False,
                        key="confirm_wipe_marks_on_upload",
                    )

                sv_c1, sv_c2 = st.columns([2, 1])
                with sv_c1:
                    commit_upload_btn = st.button(
                        "💾 Step 2: Confirm & Save Parsed Data to Google Sheets",
                        type="primary",
                        disabled=not confirm_wipe_marks,
                        use_container_width=True,
                        key="confirm_commit_upload_btn",
                    )
                with sv_c2:
                    if st.button("❌ Discard Preview", use_container_width=True, key="discard_preview_btn"):
                        st.session_state.pop("pending_upload_preview", None)
                        st.rerun()

                if commit_upload_btn:
                    completed_tabs = []
                    try:
                        with st.spinner("Writing validated configuration to Google Sheets..."):
                            inhouse_headers = build_marks_headers_for_type(p_crit, TYPE_INHOUSE, is_guide=False)
                            offcampus_headers = build_marks_headers_for_type(p_crit, TYPE_OFFCAMPUS, is_guide=False)
                            g_inhouse_headers = build_marks_headers_for_type(p_gcrit, TYPE_INHOUSE, is_guide=True)
                            g_offcampus_headers = build_marks_headers_for_type(p_gcrit, TYPE_OFFCAMPUS, is_guide=True)
                            submitted_headers = ["Panel_No", "Submitted_By", "Submitted_At", "Status"]
                            g_submitted_headers = ["Guide_ERP", "Guide_Name", "Submitted_By", "Submitted_At", "Status"]

                            write_plan = [
                                ("Panels", p_panels),
                                ("Students", p_students),
                                (SHEET_PANEL_CRITERIA, p_crit),
                                (SHEET_GUIDE_CRITERIA, p_gcrit),
                            ]
                            if reset_marks_on_upload:
                                write_plan.extend(
                                    [
                                        (SHEET_MARKS_INHOUSE, pd.DataFrame(columns=inhouse_headers)),
                                        (SHEET_MARKS_OFFCAMPUS, pd.DataFrame(columns=offcampus_headers)),
                                        (SHEET_GUIDE_MARKS_INHOUSE, pd.DataFrame(columns=g_inhouse_headers)),
                                        (SHEET_GUIDE_MARKS_OFFCAMPUS, pd.DataFrame(columns=g_offcampus_headers)),
                                        ("Submitted_Marks", pd.DataFrame(columns=submitted_headers)),
                                        (SHEET_SUBMITTED_GUIDE_MARKS, pd.DataFrame(columns=g_submitted_headers)),
                                    ]
                                )

                            for tab_name, df_payload in write_plan:
                                overwrite_sheet_df(ss, tab_name, df_payload)
                                completed_tabs.append(tab_name)

                            get_or_create_worksheet(ss, "Guides", ["Guide_ERP", "Guide_Name", "Guide_Email"])
                            get_or_create_worksheet(ss, MASTER_MARKS_SHEET, _build_default_master_headers(4))

                            if reset_marks_on_upload:
                                set_guide_entry_enabled(ss, False, admin_actor)
                            else:
                                get_or_create_worksheet(ss, SHEET_MARKS_INHOUSE, inhouse_headers)
                                get_or_create_worksheet(ss, SHEET_MARKS_OFFCAMPUS, offcampus_headers)
                                get_or_create_worksheet(ss, SHEET_GUIDE_MARKS_INHOUSE, g_inhouse_headers)
                                get_or_create_worksheet(ss, SHEET_GUIDE_MARKS_OFFCAMPUS, g_offcampus_headers)
                                get_or_create_worksheet(ss, "Submitted_Marks", submitted_headers)
                                get_or_create_worksheet(ss, SHEET_SUBMITTED_GUIDE_MARKS, g_submitted_headers)

                            append_audit(
                                ss,
                                "MASTER_DATA_UPLOADED",
                                admin_actor,
                                "",
                                "",
                                f"Panels={len(p_panels)}, Students={len(p_students)}, "
                                f"PanelCriteria={len(p_crit)}, GuideCriteria={len(p_gcrit)}, "
                                f"FreshMarkSheets={reset_marks_on_upload}",
                            )

                        st.session_state.pop("pending_upload_preview", None)
                        st.success(
                            f"✅ Saved {len(p_panels)} Panels, {len(p_students)} Students, "
                            f"{len(p_crit)} Panel Criteria, and {len(p_gcrit)} Guide Criteria!"
                        )
                        st.rerun()
                    except Exception as write_err:
                        st.error(
                            f"⚠️ Partial upload error: {write_err}\n\n"
                            f"Tabs already written: {', '.join(completed_tabs) or 'None'}. "
                            "Your pre-upload safety backup remains available above."
                        )

            st.markdown(
                '<div class="section-card-teal"><h3>📊 Master Exports, Panel &amp; Guide Control</h3></div>',
                unsafe_allow_html=True,
            )

            panels_df = read_static_sheet(
                "Panels", ("Panel_No", "Incharge_Name", "Incharge_Username", "Venue", "Slot")
            )
            criteria_master = read_static_sheet(
                SHEET_PANEL_CRITERIA, ("Project_Type", "Criterion_ID", "Criterion_Name", "Max_Marks")
            )
            guide_criteria_master = read_static_sheet(
                SHEET_GUIDE_CRITERIA, ("Project_Type", "Criterion_ID", "Criterion_Name", "Max_Marks")
            )
            submitted_df = read_live_sheet(
                "Submitted_Marks", ("Panel_No", "Submitted_By", "Submitted_At", "Status")
            )
            submitted_guide_admin_df = read_live_sheet(
                SHEET_SUBMITTED_GUIDE_MARKS, ("Guide_ERP", "Guide_Name", "Submitted_By", "Submitted_At", "Status")
            )

            inhouse_headers_admin = (
                build_marks_headers_for_type(criteria_master, TYPE_INHOUSE, is_guide=False)
                if not criteria_master.empty
                else ["Panel_No", "Reg_No", "Student_Name", "Project_Type", "Status", "Total_Marks", "Remarks"]
            )
            offcampus_headers_admin = (
                build_marks_headers_for_type(criteria_master, TYPE_OFFCAMPUS, is_guide=False)
                if not criteria_master.empty
                else ["Panel_No", "Reg_No", "Student_Name", "Project_Type", "Status", "Total_Marks", "Remarks"]
            )
            g_inhouse_headers_admin = (
                build_marks_headers_for_type(guide_criteria_master, TYPE_INHOUSE, is_guide=True)
                if not guide_criteria_master.empty
                else ["Guide_ERP", "Guide_Name", "Panel_No", "Reg_No", "Student_Name", "Project_Type", "Status", "Total_Marks", "Remarks"]
            )
            g_offcampus_headers_admin = (
                build_marks_headers_for_type(guide_criteria_master, TYPE_OFFCAMPUS, is_guide=True)
                if not guide_criteria_master.empty
                else ["Guide_ERP", "Guide_Name", "Panel_No", "Reg_No", "Student_Name", "Project_Type", "Status", "Total_Marks", "Remarks"]
            )

            all_master_df = read_live_sheet(MASTER_MARKS_SHEET, tuple(_build_default_master_headers(4)))
            marks_inhouse_admin = read_live_sheet(SHEET_MARKS_INHOUSE, tuple(inhouse_headers_admin))
            marks_offcampus_admin = read_live_sheet(SHEET_MARKS_OFFCAMPUS, tuple(offcampus_headers_admin))
            g_marks_inhouse_admin = read_live_sheet(SHEET_GUIDE_MARKS_INHOUSE, tuple(g_inhouse_headers_admin))
            g_marks_offcampus_admin = read_live_sheet(SHEET_GUIDE_MARKS_OFFCAMPUS, tuple(g_offcampus_headers_admin))
            guides_df = read_live_sheet("Guides", ("Guide_ERP", "Guide_Name", "Guide_Email"))

            common_summary_cols = [
                "Panel_No",
                "Reg_No",
                "Student_Name",
                "Project_Type",
                "Status",
                "Total_Marks",
                "Remarks",
                "Updated_By",
                "Updated_At",
            ]
            ih_sub = marks_inhouse_admin[[c for c in common_summary_cols if c in marks_inhouse_admin.columns]].copy()
            oc_sub = marks_offcampus_admin[[c for c in common_summary_cols if c in marks_offcampus_admin.columns]].copy()
            combined_marks_summary = pd.concat([ih_sub, oc_sub], ignore_index=True)

            submitted_norms = set(submitted_df["Panel_No"].apply(norm_panel).tolist())
            pending_df = panels_df[
                ~panels_df["Panel_No"].apply(norm_panel).isin(submitted_norms)
            ]

            students_master = read_static_sheet(
                "Students",
                ("Panel_No", "Reg_No", "Student_Name", "Project_Type", "Project_Title", "Guide_ERP", "Guide_Name"),
            )
            total_students = len(students_master)
            evaluated_students = (
                len(
                    combined_marks_summary[
                        combined_marks_summary.get("Status", pd.Series(dtype=str))
                        .astype(str)
                        .str.upper()
                        .isin(["PRESENT", "AB"])
                    ]
                )
                if not combined_marks_summary.empty and "Status" in combined_marks_summary.columns
                else 0
            )
            submitted_count = len(submitted_norms)
            pending_count = max(0, len(panels_df) - submitted_count)
            guides_submitted_count = (
                submitted_guide_admin_df["Guide_ERP"].apply(norm_erp).nunique()
                if not submitted_guide_admin_df.empty
                else 0
            )

            d1, d2, d3, d4 = st.columns(4)
            with d1:
                st.markdown(
                    f'<div class="kpi-card kpi-indigo"><div class="kpi-label">🏛️ Panels Submitted</div><div class="kpi-value">{submitted_count} / {len(panels_df)}</div></div>',
                    unsafe_allow_html=True,
                )
            with d2:
                st.markdown(
                    f'<div class="kpi-card kpi-amber"><div class="kpi-label">⏳ Pending Panels</div><div class="kpi-value">{pending_count}</div></div>',
                    unsafe_allow_html=True,
                )
            with d3:
                st.markdown(
                    f'<div class="kpi-card kpi-emerald"><div class="kpi-label">👨‍🏫 Guides Submitted</div><div class="kpi-value">{guides_submitted_count}</div></div>',
                    unsafe_allow_html=True,
                )
            with d4:
                st.markdown(
                    f'<div class="kpi-card kpi-cyan"><div class="kpi-label">🎓 Panel Evaluated</div><div class="kpi-value">{evaluated_students} / {total_students}</div></div>',
                    unsafe_allow_html=True,
                )

            e_col1, e_col2, e_col3 = st.columns(3)
            with e_col1:
                excel_buf = io.BytesIO()
                exp_panel_ih = enrich_marks_for_export(marks_inhouse_admin, students_master, guides_df)
                exp_panel_oc = enrich_marks_for_export(marks_offcampus_admin, students_master, guides_df)
                exp_guide_ih = enrich_marks_for_export(g_marks_inhouse_admin, students_master, guides_df)
                exp_guide_oc = enrich_marks_for_export(g_marks_offcampus_admin, students_master, guides_df)
                master_map_df = enrich_marks_for_export(
                    students_master[["Panel_No", "Reg_No", "Student_Name", "Project_Type"]].copy()
                    if not students_master.empty
                    else pd.DataFrame(),
                    students_master,
                    guides_df,
                )

                with pd.ExcelWriter(excel_buf, engine="openpyxl") as writer:
                    all_master_df.to_excel(writer, index=False, sheet_name="All_Marks_Master")
                    exp_panel_ih.to_excel(writer, index=False, sheet_name="Panel_InHouse_Marks")
                    exp_panel_oc.to_excel(writer, index=False, sheet_name="Panel_OffCampus_Marks")
                    exp_guide_ih.to_excel(writer, index=False, sheet_name="Guide_InHouse_Marks")
                    exp_guide_oc.to_excel(writer, index=False, sheet_name="Guide_OffCampus_Marks")
                    master_map_df.to_excel(writer, index=False, sheet_name="Student_Guide_Mapping")
                    submitted_df.to_excel(writer, index=False, sheet_name="Submitted_Panels")
                    pending_df.to_excel(writer, index=False, sheet_name="Pending_Panels")
                    submitted_guide_admin_df.to_excel(writer, index=False, sheet_name="Submitted_Guides")
                st.download_button(
                    label=f"📥 Export Master Marks Workbook ({len(submitted_norms)} Panels • {guides_submitted_count} Guides)",
                    data=excel_buf.getvalue(),
                    file_name=f"VIT_SCORE_Master_Marks_{datetime.now().strftime('%Y%m%d_%H%M')}.xlsx",
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    use_container_width=True,
                )

            with e_col2:
                pend_csv = pending_df.to_csv(index=False).encode("utf-8")
                st.download_button(
                    label=f"📋 Download Pending In-charges ({len(pending_df)})",
                    data=pend_csv,
                    file_name="VIT_SCORE_Pending_Panels.csv",
                    mime="text/csv",
                    use_container_width=True,
                )

            with e_col3:
                if st.button("🔄 Refresh Status", use_container_width=True):
                    st.cache_data.clear()
                    st.rerun()

            if not all_master_df.empty:
                with st.expander(f"📋 Preview Unified '{MASTER_MARKS_SHEET}' ({len(all_master_df)} Students)", expanded=False):
                    st.dataframe(all_master_df, use_container_width=True, hide_index=True)

            # ---------------------------------------------------------
            # ADMIN: "NOT POSTED" (PENDING) LIST PER REVIEW PHASE
            # ---------------------------------------------------------
            st.markdown(
                '<div class="section-card-amber"><h3>⏳ Not Posted (Pending) Students List — All Reviews</h3></div>',
                unsafe_allow_html=True,
            )
            st.caption(
                f"Checks every student from the 'Students' sheet against '{MASTER_MARKS_SHEET}' "
                "to show who does NOT yet have a mark posted for Review 1, Review 2, Final Review, or Guide Review."
            )

            if students_master.empty:
                st.info("Upload the Panel Schedule PDF first to generate Not Posted lists.")
            else:
                def _get_not_posted_df(review_label: str) -> pd.DataFrame:
                    total_col = f"Total - {review_label}"
                    posted_regs = set()

                    if not all_master_df.empty and "Reg_No" in all_master_df.columns:
                        if total_col in all_master_df.columns:
                            posted_mask = all_master_df[total_col].astype(str).str.strip() != ""
                            posted_regs = set(
                                all_master_df.loc[posted_mask, "Reg_No"]
                                .astype(str)
                                .str.strip()
                                .str.upper()
                                .tolist()
                            )

                    stu_base = students_master.copy()
                    stu_base["_reg_key"] = stu_base["Reg_No"].astype(str).str.strip().str.upper()
                    not_posted = stu_base[~stu_base["_reg_key"].isin(posted_regs)].copy()
                    not_posted.drop(columns=["_reg_key"], inplace=True, errors="ignore")

                    cols_to_show = [
                        c
                        for c in ["Panel_No", "Reg_No", "Student_Name", "Project_Type", "Guide_ERP", "Guide_Name"]
                        if c in not_posted.columns
                    ]
                    out_df = not_posted[cols_to_show].copy()
                    out_df["Review_Phase"] = review_label
                    out_df["Status"] = "NOT POSTED"
                    return out_df

                np_r1 = _get_not_posted_df("Review_1")
                np_r2 = _get_not_posted_df("Review_2")
                np_final = _get_not_posted_df("Final")
                np_guide = _get_not_posted_df("Guide")

                m1, m2, m3, m4 = st.columns(4)
                m1.metric("Review 1 Not Posted", f"{len(np_r1)} / {len(students_master)}")
                m2.metric("Review 2 Not Posted", f"{len(np_r2)} / {len(students_master)}")
                m3.metric("Final Review Not Posted", f"{len(np_final)} / {len(students_master)}")
                m4.metric("Guide Review Not Posted", f"{len(np_guide)} / {len(students_master)}")

                np_t1, np_t2, np_t3, np_t4 = st.tabs(
                    [
                        f"Review 1 ({len(np_r1)})",
                        f"Review 2 ({len(np_r2)})",
                        f"Final Review ({len(np_final)})",
                        f"Guide Review ({len(np_guide)})",
                    ]
                )
                for tab_obj, df_np, label_name in [
                    (np_t1, np_r1, "Review_1"),
                    (np_t2, np_r2, "Review_2"),
                    (np_t3, np_final, "Final"),
                    (np_t4, np_guide, "Guide"),
                ]:
                    with tab_obj:
                        if df_np.empty:
                            st.success(f"All students have marks posted for **{label_name}**!")
                        else:
                            st.dataframe(df_np, use_container_width=True, hide_index=True)
                            st.download_button(
                                label=f"⬇️ Download {label_name} Not Posted CSV ({len(df_np)})",
                                data=df_np.to_csv(index=False).encode("utf-8"),
                                file_name=f"VIT_SCORE_Not_Posted_{label_name}_{datetime.now().strftime('%Y%m%d_%H%M')}.csv",
                                mime="text/csv",
                                key=f"dl_not_posted_{label_name}",
                            )

                np_excel_buf = io.BytesIO()
                with pd.ExcelWriter(np_excel_buf, engine="openpyxl") as writer:
                    np_r1.to_excel(writer, index=False, sheet_name="Not_Posted_Review_1")
                    np_r2.to_excel(writer, index=False, sheet_name="Not_Posted_Review_2")
                    np_final.to_excel(writer, index=False, sheet_name="Not_Posted_Final")
                    np_guide.to_excel(writer, index=False, sheet_name="Not_Posted_Guide")

                st.download_button(
                    label="📥 Download All 4 Not Posted Lists (Excel Workbook)",
                    data=np_excel_buf.getvalue(),
                    file_name=f"VIT_SCORE_Not_Posted_All_Reviews_{datetime.now().strftime('%Y%m%d_%H%M')}.xlsx",
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    use_container_width=True,
                    key="dl_not_posted_all_xlsx",
                )

            # ---------------------------------------------------------
            # ADMIN ONE-CLICK GUIDE REMARKS EMAIL DISPATCH
            # ---------------------------------------------------------
            st.markdown(
                '<div class="section-card"><h3>📧 One-Click Send Panel Remarks to Guides (Admin Control)</h3></div>',
                unsafe_allow_html=True,
            )
            st.caption(
                "Once all panels finalize their marks and remarks, click once below to match each student's Guide ERP ID against the 'Guides' tab and send one consolidated remarks email per guide."
            )

            all_panels_submitted = len(panels_df) > 0 and pending_count == 0
            if all_panels_submitted:
                st.success(
                    f"✅ All {len(panels_df)} panels have submitted their marks & remarks! Ready for one-click guide email dispatch."
                )
                allow_dispatch = True
            else:
                st.warning(
                    f"⏳ {pending_count} of {len(panels_df)} panel(s) are still pending final submission. "
                    "The one-click button unlocks automatically once all panels submit."
                )
                allow_dispatch = st.checkbox(
                    "Admin Override: Allow sending remarks for currently submitted panels before all panels finish",
                    value=False,
                    key="admin_override_guide_mail",
                )

            if students_master.empty or combined_marks_summary.empty:
                st.info("Upload student schedule and wait for panel evaluations before emailing guides.")
            else:
                erp_lookup_admin: dict[str, tuple[str, str]] = {}
                if not guides_df.empty:
                    for _, gr in guides_df.iterrows():
                        erp_key = norm_erp(gr.get("Guide_ERP", ""))
                        g_email = str(gr.get("Guide_Email", "")).replace("'", "").strip().lower()
                        g_name = str(gr.get("Guide_Name", "")).strip()
                        if erp_key and "@" in g_email:
                            erp_lookup_admin[erp_key] = (g_email, g_name)

                stu_clean = students_master.copy()
                stu_clean["Reg_Clean"] = stu_clean["Reg_No"].astype(str).str.strip().str.upper()
                stu_clean["Panel_Norm"] = stu_clean["Panel_No"].apply(norm_panel)
                stu_clean["ERP_Norm"] = stu_clean.apply(
                    lambda r: norm_erp(r.get("Guide_ERP", "")) or extract_erp_from_guide_text(r.get("Guide_Name", "")),
                    axis=1,
                )

                marks_clean = combined_marks_summary.copy()
                marks_clean["Reg_Clean"] = marks_clean["Reg_No"].astype(str).str.strip().str.upper()
                if "Remarks" not in marks_clean.columns:
                    marks_clean["Remarks"] = ""
                if "Status" not in marks_clean.columns:
                    marks_clean["Status"] = ""

                merged_remarks = pd.merge(
                    stu_clean,
                    marks_clean[["Reg_Clean", "Status", "Remarks"]],
                    on="Reg_Clean",
                    how="inner",
                )
                filtered_df = merged_remarks[
                    (merged_remarks["Panel_Norm"].isin(submitted_norms))
                    & (merged_remarks["Status"].astype(str).str.upper().isin(["PRESENT", "AB"]))
                ].copy()

                if filtered_df.empty:
                    st.info("No finalized panel evaluations available yet for guide email dispatch.")
                else:
                    filtered_df["Matched_Email"] = filtered_df["ERP_Norm"].apply(
                        lambda e: erp_lookup_admin.get(e, ("", ""))[0]
                    )
                    filtered_df["Sheet_Guide_Name"] = filtered_df["ERP_Norm"].apply(
                        lambda e: erp_lookup_admin.get(e, ("", ""))[1]
                    )

                    matched_df = filtered_df[filtered_df["Matched_Email"] != ""].copy()
                    unmatched_df = filtered_df[filtered_df["Matched_Email"] == ""].copy()

                    with st.expander(
                        f"👀 Preview Consolidated Guide Dispatch ({matched_df['Matched_Email'].nunique()} Guides Matched • {len(unmatched_df)} Unmatched Students)",
                        expanded=False,
                    ):
                        if not matched_df.empty:
                            st.markdown("**Matched Students Ready to Send:**")
                            st.dataframe(
                                matched_df[
                                    ["Panel_Norm", "Reg_No", "Student_Name", "Project_Type", "ERP_Norm", "Matched_Email", "Status", "Remarks"]
                                ].rename(columns={"Panel_Norm": "Panel_No", "ERP_Norm": "Guide_ERP"}),
                                use_container_width=True,
                                hide_index=True,
                            )
                        if not unmatched_df.empty:
                            st.warning(
                                "The following students could not be matched to an email in the 'Guides' tab. Add their Guide_ERP & Guide_Email to Google Sheets and click 'Refresh Status':"
                            )
                            st.dataframe(
                                unmatched_df[
                                    ["Panel_Norm", "Reg_No", "Student_Name", "Project_Type", "ERP_Norm", "Guide_Name", "Remarks"]
                                ].rename(columns={"Panel_Norm": "Panel_No", "ERP_Norm": "Extracted_ERP"}),
                                use_container_width=True,
                                hide_index=True,
                            )

                    if st.button(
                        f"📨 One-Click: Send All Panel Remarks to {matched_df['Matched_Email'].nunique()} Guide(s)",
                        type="primary",
                        disabled=(not allow_dispatch or matched_df.empty),
                        use_container_width=True,
                    ):
                        grouped = list(matched_df.groupby(["Matched_Email", "ERP_Norm"], sort=False))
                        prog_bar = st.progress(0, text="Sending consolidated remarks emails to guides...")
                        sent_ok = 0
                        failed_list = []

                        for i, ((g_email, g_erp), grp) in enumerate(grouped):
                            g_display_name = (
                                str(grp.iloc[0]["Sheet_Guide_Name"]).strip()
                                or str(grp.iloc[0]["Guide_Name"]).strip()
                            )
                            rows_payload = grp.to_dict("records")
                            try:
                                send_guide_remarks_email(g_email, g_display_name, g_erp, rows_payload)
                                sent_ok += 1
                                reg_list = ",".join(grp["Reg_No"].astype(str).tolist())
                                append_audit(
                                    ss,
                                    "GUIDE_REMARKS_EMAILED_ALL",
                                    admin_actor,
                                    ",".join(sorted(set(grp["Panel_Norm"].tolist()))),
                                    reg_list,
                                    f"ERP={g_erp}; To={g_email}; Count={len(rows_payload)}",
                                )
                            except Exception as mail_err:
                                failed_list.append(f"{g_email} (ERP {g_erp}): {mail_err}")
                            prog_bar.progress((i + 1) / len(grouped), text=f"Processed {i + 1}/{len(grouped)} guides...")

                        prog_bar.empty()
                        if sent_ok:
                            st.success(f"✅ Successfully sent consolidated panel remarks emails to **{sent_ok}** guide(s)!")
                        if failed_list:
                            st.error("Failed to send to:\n- " + "\n- ".join(failed_list))

            if not panels_df.empty:
                st.markdown("#### Panel Submission Overview")
                overview = panels_df[["Panel_No", "Incharge_Name", "Incharge_Username", "Venue", "Slot"]].copy()
                overview["Panel_No"] = overview["Panel_No"].apply(norm_panel)
                overview["Submission_Status"] = overview["Panel_No"].apply(
                    lambda p: "✅ SUBMITTED" if norm_panel(p) in submitted_norms else "⏳ PENDING"
                )
                st.dataframe(overview, use_container_width=True, hide_index=True)
                search_student = st.text_input(
                    "Search student by Register Number or Name", key="admin_student_search"
                )
                if search_student.strip():
                    student_results = combined_marks_summary[
                        combined_marks_summary.apply(
                            lambda row: search_student.lower()
                            in " ".join(str(v).lower() for v in row.values),
                            axis=1,
                        )
                    ]
                    st.dataframe(student_results, use_container_width=True, hide_index=True)

            try:
                audit_df = _fetch_sheet_raw(
                    "Audit_Log", ["Timestamp", "Action", "Actor", "Panel_No", "Reg_No", "Details"]
                )
                if not audit_df.empty:
                    with st.expander("🧾 View Audit Log"):
                        st.dataframe(audit_df.tail(200).iloc[::-1], use_container_width=True, hide_index=True)
                        st.download_button(
                            "Download Audit Log CSV",
                            audit_df.to_csv(index=False).encode("utf-8"),
                            file_name="VIT_SCORE_Audit_Log.csv",
                            mime="text/csv",
                        )
            except Exception as audit_error:
                st.warning(f"Audit log unavailable: {audit_error}")

            if submitted_norms:
                st.markdown("#### Unlock a Submitted Panel")
                submitted_labels = sorted(
                    {norm_panel(p) for p in submitted_df["Panel_No"].tolist() if str(p).strip()}
                )
                u_p1, u_p2, u_p3 = st.columns([2, 2, 1])
                with u_p1:
                    panel_to_unlock = st.selectbox(
                        "Select Submitted Panel to Re-open", submitted_labels, key="panel_unlock_select"
                    )
                with u_p2:
                    panel_unlock_reason = st.text_input(
                        "Unlock Reason (Mandatory *)",
                        placeholder="e.g., Correct absent status for 21BCE0123",
                        key="panel_unlock_reason",
                    ).strip()
                with u_p3:
                    st.write("")
                    st.write("")
                    if st.button("🔓 Unlock Panel", use_container_width=True, key="unlock_panel_btn"):
                        if not panel_unlock_reason:
                            st.error("Please enter a mandatory reason before unlocking a panel.")
                        else:
                            delete_record_by_key(ss, "Submitted_Marks", "Panel_No", norm_panel(panel_to_unlock))
                            append_audit(
                                ss,
                                "PANEL_UNLOCKED",
                                admin_actor,
                                norm_panel(panel_to_unlock),
                                "",
                                f"Admin={admin_actor}; Reason={panel_unlock_reason}",
                            )
                            st.cache_data.clear()
                            st.success(f"Panel {panel_to_unlock} unlocked.")
                            st.rerun()

            if not submitted_guide_admin_df.empty:
                st.markdown("#### Unlock a Submitted Guide")
                submitted_guide_erps = sorted(
                    {norm_erp(g) for g in submitted_guide_admin_df["Guide_ERP"].tolist() if str(g).strip()}
                )
                ug_1, ug_2, ug_3 = st.columns([2, 2, 1])
                with ug_1:
                    guide_to_unlock = st.selectbox(
                        "Select Submitted Guide ERP to Re-open", submitted_guide_erps, key="guide_unlock_select"
                    )
                with ug_2:
                    guide_unlock_reason = st.text_input(
                        "Unlock Reason (Mandatory *)",
                        placeholder="e.g., Guide requested revision for 21BCE0456",
                        key="guide_unlock_reason",
                    ).strip()
                with ug_3:
                    st.write("")
                    st.write("")
                    if st.button("🔓 Unlock Guide", use_container_width=True, key="unlock_guide_btn"):
                        if not guide_unlock_reason:
                            st.error("Please enter a mandatory reason before unlocking a guide.")
                        else:
                            delete_record_by_key(
                                ss, SHEET_SUBMITTED_GUIDE_MARKS, "Guide_ERP", norm_erp(guide_to_unlock)
                            )
                            append_audit(
                                ss,
                                "GUIDE_UNLOCKED",
                                admin_actor,
                                "",
                                "",
                                f"Admin={admin_actor}; Guide_ERP={norm_erp(guide_to_unlock)}; Reason={guide_unlock_reason}",
                            )
                            st.cache_data.clear()
                            st.success(f"Guide ERP {guide_to_unlock} unlocked.")
                            st.rerun()

        except Exception as e:
            st.error(f"Google Sheets connection error: {e}")
```[cite: 1]
