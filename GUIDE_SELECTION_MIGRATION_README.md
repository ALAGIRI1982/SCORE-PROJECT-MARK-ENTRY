# Unified Admin / Guide Selection Database Migration

The admin dashboard shares one session across master uploads, Help Menu,
student submission reporting, guide selection, scheduling and mark evaluation.

## Migration
1. Back up Supabase and the Google Sheets submission workbook.
2. Execute `guide_selection_migration.sql` in the Supabase SQL Editor. It adds
   master student DOB and guide designation, mobile and rank columns alongside
   the existing guide selection schema. It does not delete or replace records.
3. Deploy all updated files including db.py; retain the existing secrets.
4. Install requirements and launch `streamlit run app.py`.

The application also initializes the additive schema on first use. The DB
connection must have the appropriate privileges. If the database is new,
initialize the base schema via the application before manually applying the SQL.

## Acceptance checklist
- [ ] Top-level Admin Dashboard is the sole admin entry; Student Project
      Submission has no separate Admin Dashboard login.
- [ ] Sign in with ADMIN_USER/ADMIN_PASS; switch between admin workspaces without
      a new sign-in. Log out and verify that admin content is hidden.
- [ ] Wrong administrator credentials fail; attempts are limited.
- [ ] Upload a Faculty List containing Name, ERP ID, Designation, Mobile No,
      Email-ID, Rank; verify values in public.guides (guide_name, guide_erp,
      designation, mobile_no, guide_email, rank).
- [ ] Upload a Student List containing Register_Number, Student_Name, DOB;
      verify public.master_students (reg_no, student_name, dob).
- [ ] Confirm rows with empty DOB succeed. Test an empty/missing student name
      and duplicate register numbers; confirm no partial imports.
- [ ] Existing programme information remains intact after a Student List upload.
      A new student with no existing programme can choose one at verification.
- [ ] Confirm Help Menu contains all four exact file formats.
- [ ] Open selection for a future IST deadline, enable submissions, verify a
      student, select a guide, upload an abstract PDF and submit.
- [ ] Download Student_Submission_File.xlsx; inspect its only sheet and confirm:
      Programme, Register_Number, Student_Name, Project_Title, Domain,
      Guide_Name, Project Type, Guide_ERP_ID.
- [ ] Approve a guide-change request through the guide OTP session; a fresh
      submission export reflects the approved mapping. A pending request does
      not modify the export. Previously submitted projects without a Supabase
      assignment retain their original submitted guide.
- [ ] Review scheduling and mark entry still work using the existing formats,
      review settings and panel/guide OTP workflows.

## Important notes
Google Sheets and Google Drive continue to hold submission rows and abstracts.
Supabase holds the student/faculty masters and guide assignments. There is no
new destructive synchronization of these stores.

Master import uses normalized register/ERP IDs to match the existing database.
Rank is stored as text, not calculated from designation. DOB is stored as
optional text and is not checked at student login in this version. As in the
supplied portal, register-number verification alone is not a strong identity
credential; use authenticated student accounts/OTP before public deployment.

The existing duplicate guard, OTP attempt limits, and admin lockout are
process-local. Shared enforcement is needed for multi-instance deployment.
