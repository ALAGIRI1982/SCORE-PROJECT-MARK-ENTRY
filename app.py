"""VIT SCORE Project Review Evaluation Portal — Supabase (PostgreSQL) Edition.

Required Streamlit secrets:
DATABASE_URL = "postgresql://postgres.[REF]:[PASSWORD]@aws-1-eu-west-1.pooler.supabase.com:5432/postgres"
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

Criteria Excel tabs: 'In-House', 'Off-Campus Internship', and 'Guide' (or 'guide')
"""
import io
import re
import html
import hmac
import time
import secrets
import smtplib
import hashlib
import threading
from email.message import EmailMessage
from datetime import datetime
import pandas as pd
import pdfplumber
import streamlit as st

import db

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
# 2. CONSTANTS, SERVER-SIDE AUTH/RATE-LIMITING & HELPERS
# ---------------------------------------------------------
TYPE_INHOUSE = "In-House"
TYPE_OFFCAMPUS = "Off-Campus Internship"
TYPE_ALL = "All"

OTP_TTL_SECONDS = 300
OTP_COOLDOWN_SECONDS = 30
OTP_MAX_SENDS_WINDOW = 5
OTP_WINDOW_SECONDS = 900
OTP_MAX_ATTEMPTS = 5

ADMIN_MAX_ATTEMPTS = 5
ADMIN_LOCKOUT_SECONDS = 300


def esc(value) -> str:
    return html.escape(str(value or ""), quote=True)


def clean_header_text(text: str) -> str:
    return re.sub(r"\s+", " ", str(text or "")).strip()


def norm_col_key(col_name: str) -> str:
    return re.sub(r"\s+", " ", str(col_name or "")).strip().lower()


@st.cache_resource
def _get_server_runtime():
    return {
        "auth_lock": threading.Lock(),
        "otps": {},
        "otp_sends": {},
        "admin_fails": {},
        "fallback_hmac_key": secrets.token_bytes(32),
    }


def _get_hmac_key() -> bytes:
    explicit = str(st.secrets.get("OTP_SECRET", "")).strip()
    if explicit:
        return explicit.encode("utf-8")
    seed = f"{st.secrets.get('ADMIN_PASS', '')}|{st.secrets.get('DATABASE_URL', '')}"
    if seed != "|":
        return hashlib.sha256(seed.encode("utf-8")).digest()
    return _get_server_runtime()["fallback_hmac_key"]


def hmac_otp(otp: str, scope_id: str, identifier: str) -> str:
    msg = f"{scope_id}:{identifier}:{otp}".encode("utf-8")
    return hmac.new(_get_hmac_key(), msg, hashlib.sha256).hexdigest()


def check_and_record_otp_send(scope_key: str) -> tuple[bool, str]:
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
    rt = _get_server_runtime()
    now = time.time()
    with rt["auth_lock"]:
        rt["otps"][scope_key] = {
            "digest": otp_digest,
            "expires_at": now + OTP_TTL_SECONDS,
            "attempts": 0,
        }


def verify_server_otp(scope_key: str, candidate_digest: str) -> tuple[bool, str]:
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
    rt = _get_server_runtime()
    key = (username or "__default__").strip().lower()
    with rt["auth_lock"]:
        rt["admin_fails"].pop(key, None)


def send_otp_email(recipient_email: str, context_label: str, otp_code: str):
    smtp_server = st.secrets.get("SMTP_SERVER", "smtp.gmail.com")
    smtp_port = int(st.secrets.get("SMTP_PORT", 587))
    sender_email = st.secrets.get("SMTP_EMAIL", "")
    sender_password = st.secrets.get("SMTP_PASSWORD", "")

    if not sender_email or not sender_password:
        raise RuntimeError("SMTP email secrets (SMTP_EMAIL and SMTP_PASSWORD) are not configured in Streamlit secrets.")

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
    smtp_server = st.secrets.get("SMTP_SERVER", "smtp.gmail.com")
    smtp_port = int(st.secrets.get("SMTP_PORT", 587))
    sender_email = st.secrets.get("SMTP_EMAIL", "")
    sender_password = st.secrets.get("SMTP_PASSWORD", "")

    if not sender_email or not sender_password:
        raise RuntimeError("SMTP email secrets (SMTP_EMAIL and SMTP_PASSWORD) are not configured in Streamlit secrets.")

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


def make_backup_workbook() -> bytes:
    """Export all Supabase tables into a multi-sheet .xlsx safety backup."""
    out = io.BytesIO()
    sheets = {
        "Panels": db.read_panels(),
        "Students": db.read_students(),
        "Criteria": db.read_criteria(is_guide=False),
        "Guide_Criteria": db.read_criteria(is_guide=True),
        "Guides": db.read_guides(),
        "Marks_InHouse": db.read_marks(project_type=TYPE_INHOUSE, is_guide=False),
        "Marks_OffCampus": db.read_marks(project_type=TYPE_OFFCAMPUS, is_guide=False),
        "Guide_Marks_InHouse": db.read_marks(project_type=TYPE_INHOUSE, is_guide=True),
        "Guide_Marks_OffCampus": db.read_marks(project_type=TYPE_OFFCAMPUS, is_guide=True),
        "Submitted_Marks": db.read_submitted_panels(),
        "Submitted_Guide_Marks": db.read_submitted_guides(),
        "Audit_Log": db.read_audit_log(),
    }
    with pd.ExcelWriter(out, engine="openpyxl") as writer:
        for name, df in sheets.items():
            (df if df is not None else pd.DataFrame()).to_excel(writer, index=False, sheet_name=name[:31])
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
    if val is None or (isinstance(val, float) and pd.isna(val)):
        return ""
    s = str(val).replace("'", "").replace('"', "").strip().upper()
    s = re.sub(r"\.0+$", "", s)
    s = re.sub(r"[^A-Z0-9]", "", s)
    if s.isdigit():
        return s.lstrip("0") or "0"
    return s


def extract_erp_from_guide_text(guide_text: str) -> str:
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
    norm = re.sub(r"[^a-z]", "", str(text).lower())
    if "offcampus" in norm or "offcampusinternship" in norm or "internship" in norm:
        return TYPE_OFFCAMPUS
    if "inhouse" in norm:
        return TYPE_INHOUSE
    return None


def _extract_venue_and_slot(text: str) -> tuple[str, str]:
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
        bldg = re.search(
            r"\b((?:SJT|TT|PRP|MGB|SMV|CDMM|GDN|MB|CBMR)\s*[- ]?\s*[A-Z]?\d{2,4}[A-Z]?)\b",
            text,
            re.IGNORECASE,
        )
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
    panel_rows.extend(_parse_single_criteria_df(pd.read_excel(xls, sheet_name=panel_sheets[TYPE_INHOUSE]), TYPE_INHOUSE, "IH_C"))
    panel_rows.extend(_parse_single_criteria_df(pd.read_excel(xls, sheet_name=panel_sheets[TYPE_OFFCAMPUS]), TYPE_OFFCAMPUS, "OC_C"))

    guide_rows = []
    if single_guide_sheet is not None:
        g_rows = _parse_single_criteria_df(pd.read_excel(xls, sheet_name=single_guide_sheet), TYPE_ALL, "G_C")
        if not g_rows:
            raise ValueError(f"The '{single_guide_sheet}' tab in the Criteria Excel has no valid criterion rows.")
        guide_rows.extend(g_rows)
    else:
        g_ih_sheet = guide_sheets.get(TYPE_INHOUSE, panel_sheets[TYPE_INHOUSE])
        g_oc_sheet = guide_sheets.get(TYPE_OFFCAMPUS, panel_sheets[TYPE_OFFCAMPUS])
        guide_rows.extend(_parse_single_criteria_df(pd.read_excel(xls, sheet_name=g_ih_sheet), TYPE_INHOUSE, "GIH_C"))
        guide_rows.extend(_parse_single_criteria_df(pd.read_excel(xls, sheet_name=g_oc_sheet), TYPE_OFFCAMPUS, "GOC_C"))

    cols = ["Project_Type", "Criterion_ID", "Criterion_Name", "Max_Marks"]
    return pd.DataFrame(panel_rows, columns=cols), pd.DataFrame(guide_rows, columns=cols)


def build_criterion_col_label(row) -> str:
    cname = clean_header_text(row["Criterion_Name"])
    max_m = float(row["Max_Marks"])
    return f"{cname} (Max {max_m})"


def get_criteria_for_type(criteria_df: pd.DataFrame, project_type: str) -> pd.DataFrame:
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


def get_prev_criterion_score(prev_row: dict, cname: str) -> float:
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
    final_scores = {}
    errors = []
    if is_absent:
        for crow in crit_records:
            final_scores[build_criterion_col_label(crow)] = "AB"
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
    panel_students: pd.DataFrame, official_panel_no: str, criteria_df: pd.DataFrame
) -> tuple[bool, list[str]]:
    live_marks = db.read_marks(is_guide=False)
    missing = []
    for _, stu in panel_students.iterrows():
        reg_no = str(stu["Reg_No"]).strip().upper()
        stu_type = normalize_project_type(stu.get("Project_Type", TYPE_INHOUSE))
        stu_crit = get_criteria_for_type(criteria_df, stu_type)
        max_possible = float(stu_crit["Max_Marks"].astype(float).sum()) if not stu_crit.empty else 0.0

        if live_marks.empty:
            missing.append(reg_no)
            continue
        matched = live_marks[
            (live_marks["Reg_No"].astype(str).str.strip().str.upper() == reg_no)
            & (live_marks["Panel_No"].apply(norm_panel) == official_panel_no)
        ]
        if matched.empty or not is_valid_saved_record(matched.iloc[0].to_dict(), max_possible):
            missing.append(reg_no)
    return len(missing) == 0, missing


def verify_all_guide_students_saved(
    guide_students: pd.DataFrame, guide_erp: str, guide_criteria_df: pd.DataFrame
) -> tuple[bool, list[str]]:
    live_marks = db.read_marks(is_guide=True)
    missing = []
    target_erp = norm_erp(guide_erp)
    for _, stu in guide_students.iterrows():
        reg_no = str(stu["Reg_No"]).strip().upper()
        stu_type = normalize_project_type(stu.get("Project_Type", TYPE_INHOUSE))
        stu_crit = get_criteria_for_type(guide_criteria_df, stu_type)
        max_possible = float(stu_crit["Max_Marks"].astype(float).sum()) if not stu_crit.empty else 0.0

        if live_marks.empty:
            missing.append(reg_no)
            continue
        matched = live_marks[
            (live_marks["Reg_No"].astype(str).str.strip().str.upper() == reg_no)
            & (live_marks["Guide_ERP"].apply(norm_erp) == target_erp)
        ]
        if matched.empty or not is_valid_saved_record(matched.iloc[0].to_dict(), max_possible):
            missing.append(reg_no)
    return len(missing) == 0, missing


def enrich_marks_for_export(
    marks_df: pd.DataFrame, students_master: pd.DataFrame, guides_df: pd.DataFrame
) -> pd.DataFrame:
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
        stu["Mapped_Guide_Name"] = (
            stu["_Sheet_Guide_Name"].fillna("").replace("", pd.NA).combine_first(stu["Mapped_Guide_Name"]).fillna("")
        )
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
st.markdown(
    """
    <div class="banner-box">
        <div class="banner-badge">✨ VELLORE INSTITUTE OF TECHNOLOGY • OTP-SECURED EVALUATION SUITE</div>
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
    if st.session_state.get("active_panel") and time.time() - st.session_state.get("panel_login_at", time.time()) > 1800:
        clear_panel_auth_state()
        st.warning("Panel session expired after 30 minutes. Please verify via OTP again.")

    active_panel = st.session_state.get("active_panel", "")
    active_user = st.session_state.get("active_user", "")

    if not (active_panel and active_user):
        st.markdown(
            '<div class="section-card"><h3>🔑 Panel In-charge OTP Authentication</h3></div>',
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
                    panels_df = db.read_panels()
                    if panels_df.empty:
                        st.error("No panels found in database. Please ask Admin to upload the Panel Schedule PDF.")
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
                                sheet_recipients.add(raw_val if "@" in raw_val else f"{extract_username(raw_val)}@{vit_domain}")

                            if len(sheet_recipients) != 1:
                                st.error("Ambiguous panel configuration detected. Contact Admin to resolve duplicate entries.")
                            else:
                                recipient = next(iter(sheet_recipients))
                                if "@" in user_input and user_input != recipient:
                                    st.error("The email address entered does not match the registered email for this Panel.")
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
                                        st.success(f"✅ A 6-digit OTP has been sent to **{recipient}** (valid for 5 minutes).")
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
            panels_df = db.read_panels()
            if panels_df.empty:
                st.error("No panels found in database. Please ask Admin to upload the Panel Schedule PDF.")
                st.stop()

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
                    f"✅ OTP Verified | Panel **{official_panel_no}** | In-charge: **{incharge_name or active_user}** (`{active_user}`)"
                    + (f" | {extra_meta}" if extra_meta else "")
                )

                submitted_df = db.read_submitted_panels()
                is_locked = (
                    not submitted_df.empty
                    and (submitted_df["Panel_No"].apply(norm_panel) == official_panel_no).any()
                )
                if is_locked:
                    st.warning(
                        "🔒 Marks for this panel have already been finalized and submitted. Contact Admin to unlock if edits are required."
                    )

                panel_students = db.read_students(panel_no=official_panel_no)
                criteria_df = db.read_criteria(is_guide=False)

                if panel_students.empty:
                    st.info("No students assigned to this panel yet.")
                elif criteria_df.empty:
                    st.warning("Panel evaluation criteria have not been uploaded by Admin yet.")
                else:
                    all_panel_marks = db.read_marks(is_guide=False)

                    st.markdown(
                        '<div class="section-card-teal"><h3>📝 Panel Student Evaluation Entry</h3></div>',
                        unsafe_allow_html=True,
                    )
                    st.caption(
                        "Press Tab to move smoothly across criteria fields. Bounds are enforced natively and verified server-side. Panel Remarks are mandatory."
                    )

                    saved_count = 0

                    for idx, stu in panel_students.iterrows():
                        reg_no = str(stu["Reg_No"]).strip().upper()
                        stu_name = str(stu["Student_Name"]).strip()
                        proj_title = str(stu["Project_Title"]).strip()
                        stu_proj_type = normalize_project_type(stu.get("Project_Type", TYPE_INHOUSE))

                        stu_criteria_df = get_criteria_for_type(criteria_df, stu_proj_type)
                        crit_records = stu_criteria_df.to_dict("records")
                        num_cols = min(4, max(1, len(crit_records)))
                        max_possible = sum(float(c["Max_Marks"]) for c in crit_records)

                        existing = (
                            all_panel_marks[
                                (all_panel_marks["Reg_No"].astype(str).str.strip().str.upper() == reg_no)
                                & (all_panel_marks["Panel_No"].apply(norm_panel) == official_panel_no)
                            ]
                            if not all_panel_marks.empty
                            else pd.DataFrame()
                        )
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
                                f'<div class="{pill_cls}">📂 Panel Rubric: {esc(stu_proj_type)} ({len(crit_records)} Criteria • Max {max_possible:.1f})</div>',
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
                                    f"💾 Save Marks for {reg_no}",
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
                                        "Total_Marks": computed_total,
                                        "Remarks": clean_remarks,
                                        "Updated_By": active_user,
                                        "Updated_At": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
                                    }
                                    db.upsert_panel_mark(new_record, validated_scores)
                                    db.append_audit(
                                        "MARKS_SAVED",
                                        active_user,
                                        official_panel_no,
                                        reg_no,
                                        f"Type={stu_proj_type}; Status={new_record['Status']}; Total={new_record['Total_Marks']}",
                                    )
                                    st.success(f"Saved {stu_proj_type} marks & remarks for {reg_no} ({stu_name}).")
                                    time.sleep(0.3)
                                    st.rerun()

                    total_stu_count = len(panel_students)
                    pct = int((saved_count / total_stu_count) * 100) if total_stu_count > 0 else 0
                    st.markdown(
                        f"""
                        <div class="progress-banner">
                            📊 Evaluation Progress: {saved_count} / {total_stu_count} valid student records saved for Panel {esc(official_panel_no)} ({pct}%)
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
                            fresh_sub = db.read_submitted_panels()
                            if (
                                not fresh_sub.empty
                                and (fresh_sub["Panel_No"].apply(norm_panel) == official_panel_no).any()
                            ):
                                st.error("This panel has already been submitted. Refresh the page.")
                                st.stop()

                            all_ok, missing_regs = verify_all_panel_students_saved(
                                panel_students, official_panel_no, criteria_df
                            )
                            if not all_ok:
                                st.error(
                                    "Cannot lock panel yet. Valid marks & remarks are missing for: "
                                    + ", ".join(missing_regs)
                                )
                                st.stop()

                            db.submit_panel(official_panel_no, active_user)
                            db.append_audit(
                                "PANEL_SUBMITTED",
                                active_
