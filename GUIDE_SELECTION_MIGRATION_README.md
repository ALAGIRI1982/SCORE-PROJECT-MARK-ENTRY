# Guide Selection DB Migration – Integration Notes

This is an additive implementation for the supplied VIT SCORE Streamlit project.
It reuses the existing Supabase `master_students` and `guides` tables and the
existing Admin and Guide login session state. It does not rewrite the existing
student submission or project evaluation modules.

## Files added

- `guide_selection_migration.sql` – additive Supabase schema migration.
- `guide_selection_backend.py` – validated Excel import, selection window,
  selection/change-request transactions, and final Excel export.
- `guide_selection_portal.py` – Admin / Guide UI; student selection remains in the existing submission page.
- `app.py` – adds a separate Guide Selection navigation item.

## Apply migration

1. Back up the Supabase database.
2. Open Supabase SQL Editor.
3. Run `guide_selection_migration.sql`.
4. Deploy the updated project files together with the existing `db.py` and secrets.
5. Install the existing `requirements.txt` dependencies and start with
   `streamlit run app.py`.

The Python backend also calls the same idempotent DDL on first use. Running the
SQL file explicitly first is recommended so the schema change is visible and
reviewable before deployment.

## Excel formats

### Students master (.xlsx)
Required headers (case/spacing tolerant):
- Register Number (or `reg_no` / `register_number`)
- Student Name (or `name`)
- Programme (or `programme` / `department`)

Optional: Email / Student Email.

### Guides master (.xlsx)
Required headers:
- Guide ERP / ERP ID / Guide ID
- Guide Name

Optional: Guide Email, Department.

Imports reject the entire file if required values are missing or IDs are
repeated within the file. Existing rows are upserted; omitted rows are not
silently deleted or deactivated.

## Authentication integration

- Admin controls check the existing `st.session_state.admin_logged_in` flag.
- Guide decisions check the existing `st.session_state.active_guide_erp` flag,
  populated by the existing guide OTP login.
- Student identity lookup uses Register Number against `master_students` and
  retrieves Programme automatically. The previous optional DOB check depended
  on programme-specific Google Sheets and is no longer used by this consolidated
  master lookup. Register number alone is not a strong identity credential;
  before public deployment, add an OTP or authenticated student session.

## Important integration boundary

The existing Student Project Submission page remains the student entry point and keeps
its sequence: verify student → enter project details → select guide → upload PDF →
submit → receive PDF receipt. The Programme dropdown is removed; Programme is
retrieved automatically from the consolidated Supabase `master_students` table.
Guide choices are read from Supabase `guides`, and the initial assignment is saved
to `guide_selections`. The existing Google Sheets submission record and Google
Drive PDF upload remain in place to avoid changing the rest of the submission
and receipt workflow. A guide-change request is available after submission.

## Deadline semantics

- Student initial selections and new change requests are checked against
  PostgreSQL `NOW()` and are denied unless `is_open = TRUE` and server time is
  strictly earlier than `deadline_ts`.
- Manual STOP closes the window immediately.
- Pending requests remain in the audit history after closure.
- Post-deadline approvals are disabled by default and can be explicitly enabled
  by Admin in the window controls. This only affects already-pending requests.

## Verification checklist

- Existing student submission and Google Drive PDF receipt still work.
- Existing panel evaluation and guide mark entry still work.
- Admin import rejects duplicate or incomplete master rows without partial import.
- No quota/capacity check is performed for guides.
- Duplicate initial selection is blocked by the student primary key.
- Only one pending change request per student is allowed at a time.
- Only the target guide can approve/reject a request.
- Approval changes the final assignment in one transaction; rejection does not.
- Deadline and manual STOP prevent new student selections/requests.
- Export contains assigned and unassigned students plus full request history.
