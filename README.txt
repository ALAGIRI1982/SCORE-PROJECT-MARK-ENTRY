# VIT SCORE Integrated Portal — Unified Admin Dashboard

## Deploy
1. Back up the existing Supabase database and Google Sheets project data.
2. Keep the files in this package together. The updated db.py is included; do not
   replace it with the older copy because it contains the additive schema changes.
3. Keep your existing .streamlit/secrets.toml (not included in this ZIP).
4. In Supabase SQL Editor, run guide_selection_migration.sql on the existing
   master_students and guides tables. This is additive and safe to re-run;
   the application also initializes the schema on first use.
5. Install dependencies: python -m pip install -r requirements.txt
6. Start: streamlit run app.py
7. Use the top-level Admin Dashboard navigation to sign in.

The shared institutional header includes the official VIT artwork supplied with
the original project and switches its title to the active workspace.
The main menu has four entries: Student Project Submission, Project Evaluation,
Guide Mark Entry, and Admin Dashboard. The separate Guide Selection menu has
been removed. Students continue to select or request changes to guides in
Student Project Submission; target guides review requests within Guide Mark
Entry > Guide Change Requests after OTP authentication. The former admin
Guide Selection workspace is also removed. Admin Dashboard > Student Submissions
has a single OPEN/CLOSED control governing submissions and new guide changes.
Initial guide assignment is saved automatically as part of submission. Pending
guide-change requests can still be approved or rejected after closure.
Guides can see newly assigned students awaiting the evaluation roster. Guide
marks use the current approved mapping for scheduled students; the existing
scheduler/roster upload and rubric requirements remain unchanged. Guide changes
do not automatically regenerate previously allocated panels.

## One admin login
- Use ADMIN_USER and ADMIN_PASS from your existing secrets.
- Only if BOTH keys are absent/empty, the existing [admin] username/password
  settings may be used as a fallback. A second credential pair is not accepted.
- The same authenticated session covers all admin workspaces; it expires after
  60 minutes. Logout from Admin Dashboard ends the session.
- Five failed administrator attempts trigger a five-minute process-local lockout.
- Staff panel and guide OTP logins are unchanged.

## Admin Dashboard workspaces
- File Uploads: save Faculty List and Student List files (.xlsx or .csv).
- Help Menu: exact headers for all four input files and the submission export.
- Student Submissions: open/close the submissions portal and guide selection
  together, monitor master-based registration progress, and download
  Student_Submission_File.xlsx. The existing assignment/change-request audit
  is available in an optional expander; no separate selection tab or deadline.
- Review 1 & 2 Scheduler, Final Review / FAT Scheduler, and Mark Evaluation:
  existing controls and report downloads, with no extra administrator sign-in.

## File formats
Faculty List: Name, ERP ID, Designation, Mobile No, Email-ID, Rank
Student List: Register_Number, Student_Name, DOB
Program Schedule File: Programme, Review Date, Review Time
Room File: Room No, No of panels

Faculty master records are upserted by canonical ERP ID. Rank, designation and
mobile number are stored as supplied (rank is not calculated or checked).
Student records are upserted by Register_Number. Blank DOB or an absent DOB
column is accepted. Name and register number must be populated. Existing
programme and student email values are preserved when omitted. Duplicate
normalized IDs or missing required names/IDs reject the whole incoming file.
Uploads do not delete students, guides or guide assignments absent from the file.
Keep identifiers/mobile numbers as text in Excel to preserve leading zeros.

For newly imported students with no Programme, verification offers the existing
Google Sheets Programme list (with the portal's legacy default list as a fallback).
Ensure that list contains current programmes. The selected programme is saved
with the first guide assignment in Supabase. Existing programme values take
precedence. DOB is stored but is not currently required for student verification.

## Download
Admin Dashboard > Student Submissions > Download Student Submission File (.xlsx)
produces one worksheet, Submissions, with these exact headers in order:
Programme, Register_Number, Student_Name, Project_Title, Domain, Guide_Name,
Project Type, Guide_ERP_ID

The export uses the Google Sheets submission rows and the current approved guide
assignment from Supabase where one exists. Unassigned legacy rows retain their
submitted guide values. Pending guide changes do not override existing assignments.
The report excludes Abstract_Link and all extra columns; an empty submissions
sheet still exports the requested headers.

## Existing scheduling workflows
The Program Schedule File and Room File formats above apply to Review 1/2.
The existing FAT scheduler still requires its External Examiner / Internal
Examiner workbook and two-session schedule. Review 2 still requires the Review 1
allocation workbook. The logo and existing schedule generation/report downloads
remain in their original scheduler workspaces. Scheduler allocation logic is not
redesigned by this update.

## Required secrets
Retain your current settings:
- [gcp_service_account] Google service account
- [google] drive_folder_id and apps_script_url
- DATABASE_URL, ADMIN_USER, ADMIN_PASS (top-level)
- Existing SMTP/OTP and optional AI secrets used by mark_report.py.
No credentials are included in this package.

## Verification
Run the offline tests:
  python -m unittest discover -s tests -v
All 50 tests passed in the build environment with mocked services.
All Python sources were syntax-checked. The build environment did not have
Streamlit/SQLAlchemy/Google client dependencies or live service credentials, so
the actual browser workflow and Supabase/Google Sheets integration require
verification on your deployment. Test with a copy of the database before production.
See GUIDE_SELECTION_MIGRATION_README.md for the acceptance checklist.

Marks compatibility fix: criterion-level marks now use explicit mixed-value
(object) columns when reading from Supabase. Numeric scores remain numeric;
AB (Absent) remains text in reports. No database migration is required.

## Faster review and guide marks saving
- Normal saves invalidate only the affected marks cache, preserving cached setup,
  student rosters, rubrics and unrelated portal data until their regular TTL.
- Panel and guide evaluation load marks only for their assigned student register
  numbers. The full admin report still reads all marks.
- Mark and audit writes commit together in one transaction, using a single run
  context lookup. The portal confirms the save only after that transaction returns.
- The active review and guide-entry setting are checked again during a normal save;
  existing finalized-entry checks remain in place.
- The usual Streamlit post-save refresh remains, but unrelated database reads are
  no longer forced by every individual save.
- No additional SQL migration, dependencies or secrets are required for this update.
- 50 offline regression tests pass. Actual save latency must be measured on the
  deployed Streamlit/Supabase connection.


## All-menu performance update
This update retains the same four main navigation choices and works with the
existing database and secrets. Deploy the complete project: portal_cache.py and
portal_performance.py are new shared modules. No new dependencies or additional
SQL migration are required.

Student Project Submission:
- Verify Identity and OTP login details are batched into forms to avoid
  separate reruns for each input field.
- Google Sheets worksheet handles and reference/guide lists are reused.
- A duplicate-submission guard makes one fresh registered-number check after
  write throttling, under its existing lock; submission status and active
  guide eligibility are still checked live before committing.
- The receipt PDF is generated once per submitted project.

Project Evaluation and Guide Mark Entry:
- The previous fast mark-saving/AB fix is retained.
- Review/run lookup and roster/criteria/marks/lock reads use one checked-out
  database connection per read. Approved guide mappings are joined into the
  scheduled evaluation roster in SQL, rather than loading both full tables
  for a separate client-side mapping. Guide review comments read only the
  current guide's students.
- Unrelated scheduler, PDF-parser and AI SDK imports are delayed until needed.

Admin Dashboard:
- Mark Evaluation offers Settings & Uploads, Live Progress & Export, Pending
  Entries, Consolidated Summary, Unlock Entries and Audit Log. Only the
  selected tool executes.
- Student Submissions separates Control & Export, Registration Progress and
  Guide Assignment Audit. Prepare the Excel output, then click Download.
- Full marks/pending/summary/audit reporting runs on request. Generated
  downloads are session snapshots; prepare again to include newer records.
- Recent audit preview requests at most 200 rows. The complete export
  continues to include the complete audit history.
- Each scheduler generates reports as before, but ZIP packaging is reused
  for the same output and individual report contents are loaded on demand.
- Master data uploads clear only related reference caches.

Database initialization:
- The base schema and compatibility schema are initialized once per worker
  (with locking and a retry after a failed initialization). Existing schema
  migrations are retained, so a cold start may still take time.

Measuring production performance:
- Streamlit server logs contain VIT PERF entries for operations taking at least
  0.75 seconds, including the page render or the relevant measured task, elapsed
  seconds, SQL statement count and SQL execution time. Set the optional
  environment variable VIT_PERF_LOG=1 to log shorter measured operations too.
  SQL timing does not include all network/connection/pandas/rendering overhead.
  Logs do not print credentials, SQL text, parameters, or student details.
- PDF upload, Google Sheets writes, SMTP OTP delivery, AI polishing and
  scheduling/report generation must still wait for their real work to finish.
  Do not treat cached UI status or timing logs as save confirmation.
- Test each of the four menus with an actual deployment: login, upload,
  save panel and guide marks (including AB), check final lock, export students,
  prepare complete marks report, approve a test guide request. Compare warm and
  cold timings. This environment cannot access the live Supabase/Google Sheets/
  SMTP deployment; timings have not been benchmarked there.
