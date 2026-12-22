# VIT SCORE Integrated Portal

## Run
1. Keep every Python file in this folder.
2. Add your existing `db.py` (the Supabase database module used by MARK REPORT.py).
3. Configure `.streamlit/secrets.toml` with BOTH existing applications' secrets (see below).
4. Install: `pip install -r requirements.txt`
5. Start: `streamlit run app.py`

## Integration design
- `app.py` is the only Streamlit entry point and owns `st.set_page_config`.
- `student_submission_portal.py` is the original Student Project Submission application, adapted as a page.
- `mark_report.py` is the original MARK REPORT evaluation application, adapted as a page.
- `submission_guard.py` supplies the duplicate-submission lock helper imported by the student portal.
- `review_scheduler_backend.py` and `fat_scheduler_backend.py` are the supplied scheduler backends.
- `originals/` contains unmodified copies of the two source files.

## Data separation (as requested)
- Student submissions continue to use Google Sheets and Google Drive.
- Project evaluation continues to use Supabase through your existing `db.py`.
- No automatic synchronization or copying between these databases is added.

## Required existing secrets
Keep your current secret values; do not paste credentials into Python files.
The Student Submission page expects the existing sections/keys:
- `[gcp_service_account]` (Google service-account fields)
- `[google]` with `drive_folder_id` and `apps_script_url`
- `[admin]` with `username` and `password`

The Evaluation page expects the keys documented in the header of `mark_report.py`
(e.g. `DATABASE_URL`, `ADMIN_USER`, `ADMIN_PASS`, and SMTP settings), plus any
optional OTP / AI keys used by your current deployment. Preserve your current
`db.py` and secrets configuration.

## Important deployment note
The uploaded source set did not include your existing `db.py` or its database schema,
so this package intentionally does not invent or replace it. Copy the exact `db.py`
from your working evaluation application into this folder. The submission guard
helper is included because the student portal imports it and its source was not
in the supplied files.

For multiple Streamlit server replicas, duplicate prevention should also be enforced
with a unique constraint in the Google Sheets write workflow or a shared database/lock;
the included guard coordinates sessions within one app process only.


PERFORMANCE UPDATE
- Master table uploads now use batched PostgreSQL inserts instead of one INSERT per row.
- The Save button no longer triggers an unnecessary second Streamlit rerun.
- The success message now confirms the Supabase table save only. This project archive
  does not contain CREATE VIEW / REFRESH MATERIALIZED VIEW statements, so it does
  not claim that SQL views are rebuilt.
