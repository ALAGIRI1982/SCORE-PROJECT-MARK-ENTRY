# VIT SCORE Integrated Portal — Simplified Interface

## CURRENT UPDATE — Simplified navigation (2027-01-01)

- Existing institutional banner, logo, titles, colours, layout and CSS are unchanged.
- Four separately accessible portals: Student Portal, Guide Evaluation, Panel
  Evaluation, Admin Dashboard. Guide and panel retain separate OTP sign-ins.
- Student login is a compact form with mandatory Register Number and optional DOB.
  Submission, title/domain confirmation, receipts and guide change workflows
  are preserved.
- The admin dashboard has five sections: Master Data (uploads, help and the
  protected full reset), Registration, Scheduling, Evaluation and Reports.
  Evaluation contains the existing review settings, criteria/schedule uploads
  and unlock tools. Reports contains live progress, all four mark exports,
  pending entries, consolidated summary and audit.
- One master Faculty List (existing public.guides table) supplies guide selection
  and can also supply Review 1 scheduler faculty. Select Saved Faculty List
  to take a current snapshot of ALL active faculty; choose Separate scheduler
  faculty file for a restricted pool. The allocation algorithm is unchanged.
  Review 2 still uses the Review 1 allocation workbook; FAT still needs its
  examiner availability workbook.
- Existing review selection remains admin-controlled. Panel in-charge
  authenticates with panel number and registered email; guide authenticates
  with ERP ID and/or registered email. Faculty may serve in both roles subject
  to existing allocation/authorization rules.
- No new database tables or migration required for this interface update.
  Existing public.panel_mark_details stores each Review 1, Review 2 and Final
  mark by (run_id, review_name, reg_no); public.guide_mark_details stores guide
  marks by (run_id, reg_no). Existing rubric, lock, audit and report logic is
  retained. Do not reset or rerun migrations merely to deploy this UI revision.
- For an existing working deployment: back up data, replace the application
  files (including new modules), keep Streamlit secrets and existing database
  configuration, and restart. Run python -m unittest -v test_simplified_portal
  for focused offline checks. Test registration, role authentication, schedule
  generation, review switching, saving and locking marks in staging first.
- Older release notes below document earlier changes; follow the instructions
  above for this update. Numeric ERP migration instructions apply only if the
  previous numeric ERP migration has not already been completed.


## Numeric ERP IDs in Supabase — CURRENT UPDATE

This package is not the prior display-only version. ERP fields are now stored as
numeric TEXT such as 10163, not ERP10163, so leading zeros remain meaningful.

Deployment order (important):
1. Stop all portal activity/writers and create a full, restorable Supabase backup.
   Test the migration on a staging database or restored backup first.
2. Optionally run numeric_erp_preflight.sql in the SQL Editor. Both
   invalid_or_blank and duplicate_numeric_ids must be zero.
3. Execute the entire numeric_erp_migration.sql as the trusted database owner.
   It runs in one transaction, checks aliases/collisions, locks related tables,
   captures/restores foreign keys, updates linked guide identifiers, verifies
   row counts and adds numeric-only checks. Unsupported schema extensions or
   duplicate IDs abort without committing. Never run only selected statements.
4. Verify the live count using
   SELECT count(*) AS total_faculty,
          count(*) FILTER (WHERE guide_erp !~ '^[0-9]+$') AS nonnumeric_erp_count
   FROM public.guides;
   The nonnumeric_erp_count must be zero. Verify mapping/mark counts as well.
5. Only after migration succeeds, deploy this complete GitHub project package
   and restart Streamlit. Existing ERP keys, selected guide sessions and old
   prefixed writes are incompatible with the old portal, so do not resume it.
   Sign in again and prepare fresh reports/schedules before downloading them.

The migration covers the faculty master, guide assignments and requests,
project submissions, student intake and scheduled rosters, both guide mark
tables, guide submission locks and optional legacy gs_* guide tables. It
discovers direct foreign keys and rejects unsupported dependencies rather than
guessing. Historical audit payloads, students, remarks, marks, PDFs, and all
non-ERP data are not intentionally rewritten. Mixed actor fields keep non-ERP
values such as email. Existing uploaded reports are not retroactively changed.
No record deletions or merges are performed. Successful migration is permanent
until restored from backup, so preserve the backup independently.

All 19 focused ERP tests and 12 optional-DOB tests passed offline. Python files
and ZIP passed syntax/integrity checks; the original 73-test regression suite
retains its previous 2 failures and 11 errors. PostgreSQL and live Supabase were
not available for execution: SQL migration is reviewed but UNTESTED against a
live or staging server. Do not assume compatibility with a modified live schema.
If the script reports an error, do not deploy the new code; share the exact error.
Check guide selection, a student receipt, guide marks and existing locks after
the migration. Strongly restrict student portal access when DOB is optional.

## Optional DOB student login — current update

- Register Number is required; DOB can be omitted even if it exists in the
  Student List. If supplied, the DOB must match the stored value.
- The access-code screen, generation/reset/download controls and backend
  dependency on access-code records have been removed.
- No destructive migration is needed. Existing access-code tables, if present,
  remain untouched but are not used by the new portal.
- Existing students must sign in again after deploying the update. Other
  administrator, guide and panel authentication methods are unchanged.
- Run the focused offline tests from this package directory:
  python -m unittest -v test_student_dob_workflow
  All 12 focused tests passed; all sources passed syntax compilation.
- The original archived regression suite (73 tests, with its root path adjusted
  only for the test run) had 2 failures and 11 errors before the DOB change.
  It had the same 13 failing/erroring tests afterward. This is not a verified
  live Supabase/Streamlit deployment; test on a staging database first.
- A blank DOB intentionally permits register-number-only login. Anyone who
  knows a valid eligible register number may be able to sign in. Use stronger
  authentication or restrict deployment access if confidentiality is required.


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
has separate switches for project submissions and new guide-change requests.
Initial guide assignment is saved automatically as part of submission. Pending
guide-change requests can still be approved or rejected after requests are disabled.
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
- Student Submissions: Control & Export contains separate controls for project
  submissions/initial guide assignments and new guide-change requests. Monitor
  master-based registration progress and download Student_Submission_File.xlsx.
  The existing assignment/change-request audit remains available separately.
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

Programme is derived automatically from the register number, for example
24BCA0001 -> BCA and 24MCA0001 -> MCA. No manual programme selection is shown.
Supported programme codes: BCA, BCS, BDE, BIT, BYB, MAG, MCA, MCY, MIS.
Register numbers must contain a two-digit cohort, a supported three-letter
programme code, and a numeric serial. The shared allow-list is in
file_contracts.py (PROGRAMME_CODES). Unknown/malformed IDs are rejected at
verification and before database submission. A non-empty manually supplied
programme that disagrees with the code is rejected by the backend. On the
first valid submission, the master programme is filled or corrected to match
the register number, without modifying any existing guide assignment.
An already submitted project is not edited by this change. Recognised IDs
are also classified by their number in the Excel export and registration
analytics; legacy unrecognised IDs retain their historical programme values.
Student login uses Register Number and optional DOB. Leave DOB blank even if the
Student List contains a DOB. When entered, DOB must match the stored value
(DD/MM/YYYY or YYYY-MM-DD; common Excel date formats are accepted). Individual
access codes and their administration menu are no longer used. The old database
table is not dropped, and existing projects, PDFs, marks and guide mappings are
unchanged. Existing student sessions must sign in again. Register-number-only
verification is weak and does not establish ownership of that number; restrict
access to trusted users or use stronger authentication before public deployment.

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
All 73 tests passed in the build environment with mocked services.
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
- 73 offline regression tests pass. Actual save latency must be measured on the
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


## Guide review-comment synchronization
The panel previously saved Review-1 / Review-2 / Final keys while the guide
view used Review 1 / Review 2 / Final Review as database keys. These labels
now map to the same canonical review identifiers throughout the portal.
Legacy labels are also recognised when reading existing review records,
without rewriting them. Existing entries under an older spelling remain
visible. If multiple mark rows for the same student and review exist under
different spellings, the latest updated record is used. Existing panel
locks also apply across the recognized aliases.

Guide Mark Entry > View Review Comments queries the saved remarks and status
directly for the guide's assigned students, not cached marks or rubric data.
Use Refresh Review Comments to fetch the latest saved records. Remarks are
visible as soon as the individual panel save commits, without requiring a
final panel submission. The response and CSV do not expose panel scores.

The same normalized review names apply to admin review selection, criteria,
pending reports, marks exports, panel locks, and consolidated summaries.
No new migration or database reset is required. The 73 offline tests include
the reported issue; the actual deployed database needs a live check.


## Independent Guide Change Request Control
Admin Dashboard > Student Submissions > Control & Export provides a separate
Enable / Disable Guide Change Requests button and status. The switch uses
the existing Supabase app_settings table, key GUIDE_CHANGE_REQUESTS_ENABLED;
it is disabled by default until explicitly enabled by an administrator.
Changes are committed with an audit event in the same transaction. The actual
request transaction checks and locks this setting, so a stale UI cannot
accept a new request after disabling. The switch does not affect project
submissions, initial assignments, marks, existing guide mappings, or pending
requests. The selected target guide can still approve/reject existing pending
requests. A verified student's existing receipt session can request a change
when this independent switch is enabled even if new submissions are closed.
The existing student login/receipt flow is unchanged; no new re-entry or
identity-verification method has been introduced. No additional migration is
required. Verify the two switches independently in a deployed test session.


## Current approved guide mapping in admin reports
After a guide-change request is approved, the Guide Mark Entry roster and
the admin's current reports use the same approved guide mapping from
guide_selections, falling back to the parsed guide for students without
an approved mapping. Re-parsing the panel PDF is not necessary.
- Live Progress and Pending Entries use the current scheduled roster.
  Saved guide marks are counted by student register number under the
  currently assigned guide, not the guide associated with the saved mark.
  A formerly assigned guide with no current scheduled students is excluded.
- If a new guide is already locked and a transferred student's guide mark
  is missing, Pending Entries shows LOCKED - Admin unlock required.
  Live Progress counts a guide as submitted only when all current scheduled
  students have saved marks and the guide is locked.
- Complete 4-Mark Excel Workbook: Students shows the current assignment;
  Original_Parsed_Students preserves the original parsed roster for reference.
  The Guide_Marks sheet retains the recorded guide ERP and existing marks.
  All_4_Marks_Summary and the on-screen Consolidated Summary display the
  current Guide_ERP and Guide_Name alongside Guide_Marks_Recorded_ERP
  (the guide ERP stored with the last saved mark, if one exists).
- The Student Submission File and Guide Assignment Audit already reflect
  approved guide assignments. Previously generated reports are snapshots;
  prepare or load the report again after approval to obtain the latest mapping.
No panel number, generated/hashes-bound schedule file, saved marks, remarks,
recorded guide ERP, or lock is rewritten by these reporting changes.
No extra SQL migration is required. The 73 offline regression tests include
transfer/progress, lock, consolidated summary and Excel workbook checks.
Test one approval and compare both guide logins and admin reports after
deployment; the live Supabase database has not been tested in this environment.

## Administrator: Clear All Portal Data
1. Sign in through Admin Dashboard using the existing administrator credentials.
2. Select Clear All Portal Data (separate from Clear Marks & Locks).
3. Stop other portal usage and preferably take a separate Supabase backup.
4. Select Prepare Full Data Backup and download the confidential ZIP. It
   contains restore.sql, manifest.json and restore guidance. Save it securely.
5. Check the download confirmation, type CLEAR ALL PORTAL DATA, and select
   Permanently Clear All Portal Data. The backup expires after 15 minutes;
   data changes require a new backup. An in-app backup is limited to 96 MiB
   of raw JSON rows. Larger databases require an external full backup and a
   database administrator-reviewed reset.
6. Sign in again; upload the Faculty List (numeric ERP IDs), then Student
   List (DOB optional). Reconfigure reviews and open submissions only when
   ready.

The reset uses a fixed allowlist of existing SCORE portal tables, checks a
content fingerprint while holding exclusive locks, then uses transactional
TRUNCATE RESTART IDENTITY RESTRICT and verifies that each table is empty.
Three safety settings are inserted as false. The current session is cleared;
other browser sessions must be closed manually. No schema, Supabase Auth,
Storage, secrets or source code are deleted. Marks-only reset is unchanged.
The backup is a data-only logical backup of the existing portal tables; it
includes database-stored PDF bytes and access hashes. Restore into an empty
compatible staging schema, not a live portal. Legacy prefixed ERP backups
require their original schema. This feature intentionally does not invoke the
numeric ERP migration or schema initialization. After clearing legacy data,
ordinary schema initialization can run; follow the numeric ERP migration
instructions if constraints or legacy schema still need to be updated.

Offline checks: 41 focused reset, DOB and ERP tests pass. The historical
73-test suite retains the same 2 failures and 11 errors as the preceding
version. No live Supabase reset, restore or Streamlit UI test was performed.

## Standardized Student Project Title
A new project title is automatically converted to a consistent title-case
format. Extra whitespace is removed. Common minor words stay lowercase except
at title/subtitle boundaries. Recognized technical names and abbreviations
(e.g., AI, IoT, CNN, YOLOv8, PyTorch, JavaScript) have canonical casing; unknown
mixed-case identifiers are preserved. The formatter does not translate,
rewrite wording, insert hyphens, or change existing punctuation.

In Student Project Portal:
1. Enter the title and other project details.
2. Click Preview Title & Domain. Read the standardized title and domain.
3. Click Submit Project. If either standardized value has changed since the
   last preview, the portal shows both new values and requires confirmation
   again. All existing PDF, eligibility, submission and guide selection
   checks apply.
4. The backend formats both values again before storing them in
   project_submissions. The project receipt and Student Submission File use
   these stored values; schedules generated from that file use the stored title.

Existing submissions, old imports and external scheduler inputs are not
rewritten. Add domain-specific technical spellings to project_title_format.py
as needed. No database migration is required.
Offline checks: 51 focused tests pass, including preview/save checks and a
mocked database write. The preceding 73-test regression suite retains its
same 2 failures and 11 errors. Live UI and database behavior have not been
tested here.

## Free-text Project Domain Autocorrection
Students continue to type their own domains, including combinations. The
Preview Title & Domain button uses the same deterministic formatter as the
backend. Known spelling variants, abbreviations and common explicit typos
are corrected using an editable dictionary in project_domain_format.py.
Examples:
  ml                         -> Machine Learning
  ml with depp laerning       -> Machine Learning with Deep Learning
  AI AND ML                  -> Artificial Intelligence and Machine Learning
  cyber securty              -> Cyber Security
  iot                        -> Internet of Things (IoT)
  computer vison             -> Computer Vision

There is no dropdown, API service, fuzzy guessing, or limit on the number of
domains. Unrecognized terms are not reclassified; standard casing and
whitespace normalization still apply. Add known domain aliases to the
dictionary as needed. Arbitrary spelling errors outside the dictionary
are not guaranteed to be corrected. Students can edit the input and preview
again before confirming. Old database records and legacy imports are not
rewritten. No database schema changes are required.

## Admin User Manual and Contextual Help
The existing Admin Dashboard > Help Menu now contains a complete operating
manual and an offline text download (SCORE_Admin_User_Manual.txt). Use
"When and How to Use" expandable guidance in each relevant admin workspace.
The original file-format help remains available. Guide changes, previous
imports, Review 2 exceptions, mark correction and both reset scopes are
explained with the current limitations and safety checks. Documentation is
shared in admin_help.py; it does not change database, guide-change, scheduler
or marks-entry behavior. No database migration is required.
Offline checks: 55 focused tests pass, with unchanged historical 73-test
suite results (2 pre-existing failures and 11 pre-existing errors).
Live Streamlit display and database workflows were not tested.

## Simplified-interface verification summary
- Source compilation succeeded for every Python module.
- 32 focused offline tests passed (simplified navigation, faculty snapshot,
  optional DOB, admin help, portal reset).
- The full regression run executed 134 tests: 121 passed and the same two
  failures and eleven errors seen in the original 128-test archive remained.
  No new failing/erroring test was introduced. These existing failures/errors
  involve guide mapping, mark-save mocks and old navigation assertions.
- Original banner stylesheet, embedded logo, workspace copy and markup were
  compared exactly. Database, scheduler, authentication and reset backend
  files were also verified byte-for-byte against the uploaded archive.
- Streamlit UI, live Supabase, OTP email and FAT scheduling were not executed
  against a real deployment here. Perform staging verification before production.
