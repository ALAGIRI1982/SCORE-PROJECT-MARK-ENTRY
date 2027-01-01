"""Single administrator identity and session shared by all admin workspaces."""
import hashlib
import hmac
import threading
import time

import streamlit as st

SESSION_SECONDS = 3600
LOCKOUT_SECONDS = 300
MAX_ATTEMPTS = 5


@st.cache_resource
def _attempts():
    return {}, threading.Lock()


def _credentials():
    # Prefer the existing evaluation credentials; legacy submission credentials
    # are a fallback only when neither primary setting is supplied.
    user = str(st.secrets.get("ADMIN_USER", ""))
    password = str(st.secrets.get("ADMIN_PASS", ""))
    if not user and not password:
        config = st.secrets.get("admin", {})
        user, password = str(config.get("username", "")), str(config.get("password", ""))
    return user, password


def logout():
    for key in list(st.session_state):
        if key in {"admin_logged_in", "admin_login_at", "admin_user_saved",
                   "submission_admin_logged_in", "pending_upload_preview", "admin_submission_export",
                   "reset_confirmation_required", "reset_backup_bytes", "last_save_status"} or key.startswith(("_review_scheduler_result_", "_fat_precheck_", "_fat_scheduler_result", "adm_", "gs_")):
            st.session_state.pop(key, None)


def is_authenticated():
    logged = bool(st.session_state.get("admin_logged_in", False))
    if logged and time.time() - st.session_state.get("admin_login_at", 0) >= SESSION_SECONDS:
        logout()
        return False
    return logged


def actor():
    return str(st.session_state.get("admin_user_saved", "admin"))


def require_admin():
    if not is_authenticated():
        st.error("Please sign in through Admin Setup.")
        st.stop()


def render_login():
    st.subheader("Administrator Sign In")
    _, center, _ = st.columns([1, 2, 1])
    with center:
        with st.form("unified_admin_login", clear_on_submit=True):
            user = st.text_input("Username")
            password = st.text_input("Password", type="password")
            submit = st.form_submit_button("Sign in", type="primary", use_container_width=True)
        if not submit:
            return
        expected, secret = _credentials()
        if not expected or not secret:
            st.error("Admin credentials are not configured in Streamlit secrets.")
            return
        attempts, lock = _attempts()
        key = expected.strip().casefold()
        now = time.time()
        with lock:
            failures, last_failure, until = attempts.get(key, (0, 0, 0))
            if until > now:
                st.error(f"Too many failed attempts. Try again in {int(until - now) + 1} seconds.")
                return
            if now - last_failure >= LOCKOUT_SECONDS:
                failures = 0
            valid = hmac.compare_digest(user.encode(), expected.encode()) and hmac.compare_digest(
                hashlib.sha256(password.encode()).digest(), hashlib.sha256(secret.encode()).digest())
            if not valid:
                failures += 1
                until = now + LOCKOUT_SECONDS if failures >= MAX_ATTEMPTS else 0
                attempts[key] = (failures, now, until)
                st.error("Account locked for 5 minutes." if until else f"Invalid credentials. {MAX_ATTEMPTS - failures} attempt(s) left.")
                return
            attempts.pop(key, None)
        st.session_state.update(admin_logged_in=True, admin_user_saved=expected, admin_login_at=now)
        st.rerun()
