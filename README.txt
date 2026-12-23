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
- Student Submissions: open/close the submissions portal, monitor master-based
  registration progress, and download Student_Submission_File.xlsx.
- Guide Selection: selection deadline, manual STOP, and existing assignment audit.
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
All 16 tests passed in the build environment with mocked services.
All Python sources were syntax-checked. The build environment did not have
Streamlit/SQLAlchemy/Google client dependencies or live service credentials, so
the actual browser workflow and Supabase/Google Sheets integration require
verification on your deployment. Test with a copy of the database before production.
See GUIDE_SELECTION_MIGRATION_README.md for the acceptance checklist.
