"""Administrator operating guide and contextual help for the existing portal.

Pure documentation: no database writes, migrations or changes to workflow.
The full manual and inline help use the same text so instructions stay aligned.
"""
from __future__ import annotations

TOPICS = {
    "setup": ("Initial Setup & Master Lists", """
**Use when:** Starting a new registration cycle or correcting master details.

1. Admin Dashboard → Master Data → Upload Student & Faculty Lists → upload **Faculty List** and select **Save Faculty List**. Required: Name, ERP ID, Designation, Mobile No, Email-ID, Rank.
2. Upload **Student List** and select **Save Student List**. Required: Register_Number and Student_Name; DOB is optional (DD/MM/YYYY or YYYY-MM-DD).
3. Keep ERP IDs numeric (for example 10889), register numbers and mobile numbers as text in Excel. Rank is supplied in the Faculty file.
4. Verify the save counts before opening project submissions.

**Remember:** Faculty List = active Guide List. Faculty records are stored in `guides`; student master records in `master_students`. A re-upload updates existing IDs and adds new IDs. It does not remove omitted records. It can reactivate uploaded records. The student must exist in the eligible master list. Optional DOB means a student can verify using the register number alone; protect access to personal information and monitor unexpected registrations.
"""),
    "submissions": ("Student Registration & Student Submission File", """
**Use when:** Opening registration, closing collection, or obtaining the latest submission Excel.

1. Upload both master lists first. Admin Dashboard → Registration → Control & Export.
2. Select **Re-Open Submissions** to accept new registrations; select **Stop Accepting Submissions** to close them. Closing new submissions does not prevent existing students from signing in to see receipts.
3. Students enter their register number, optional DOB, title, domain, guide, project type and a PDF abstract (maximum 5 MB). They select **Preview Title & Domain**, review the formatted values, and select **Submit Project**. A changed title or domain must be reviewed again.
4. Select **Prepare Student Submission File**, then **Download Student Submission File (.xlsx)**. Use this file as input for Review 1 or Final Review.

**Remember:** The export is a prepared snapshot. After new registrations or an accepted guide change, prepare it again before downloading. The file lists the current approved guide. The formatting dictionary corrects known domain spelling variants and abbreviations; unknown terms are not guessed. Previously saved submissions are not reformatted.
"""),
    "progress": ("Registration Progress & Abstracts", """
**Use when:** Checking how many students registered, finding pending students, or retrieving an abstract.

1. Registration → **Registration Progress**.
2. Check Total Students, Registered, Non-Registered and Completion %. The summary is based on the eligible student master.
3. Choose **Registered Students** or **Non-Registered Students** and optionally filter by Programme.
4. For a registered student, select the register number, click **Prepare abstract PDF**, then download it.
5. If records appear stale, use **Refresh Data**. In the case of an imported old registration, an authorized admin may attach the previous PDF in the displayed upload form.

**Remember:** A student may sign in again to retrieve the receipt or abstract without creating another registration.
"""),
    "guide_changes": ("Guide Change Management", """
**Use when:** A registered student needs a different guide. New requests are controlled independently of project registration.

1. Registration → Control & Export → **Enable Guide Change Requests** when appropriate.
2. The student signs in, selects a different guide, and submits a request. The requested new guide signs in to Guide Evaluation and selects **Guide Change Requests → Accept / Reject**.
3. After approval, verify the request and current mapping using **Guide Assignment Audit**, then prepare a new Student Submission File. The student can sign in again for the latest receipt.
4. Before publishing a review schedule, disable new guide-change requests, resolve all pending requests, and prepare a fresh submission file.

**Important:** `guide_change_requests` records the status; `guide_selections` stores the current guide. Approval does not overwrite the original guide fields in `project_submissions`. Fresh reports and guide access use the approved mapping. Disabling requests blocks new requests, not decisions on existing pending requests.

**Review 1 / Review 2:** Keep the same panel and completed marks. Check manually that a proposed guide is not the student's examiner or panel in-charge. An approved mapping transfers current guide mark-entry/comment access; it does not regenerate any already exported schedule, change past marks automatically, or update an old workbook. Do not overwrite existing marks without authorization. This portal does not yet enforce automatic panel conflicts or offer a separate admin reassignment tool. For resignation or an exceptional approved change, coordinate a conflict-free replacement and any required deactivation with the authorized database administrator; do not delete historical records. An omitted faculty row in a re-upload is not a deactivation.
"""),
    "guide_audit": ("Guide Assignment Audit", """
**Use when:** Verifying assignments, especially after a guide change, or keeping an administrative record.

1. Registration → **Guide Assignment Audit**.
2. Select **Prepare Guide Assignment Audit**.
3. Download the Excel workbook. **Final Assignments** shows the current student-to-guide mapping; **Change Request History** shows old/new guides and pending, approved or rejected requests.

This is a read-only report, not an import or approval action. Prepare it again after changes. Use the current guide in Final Assignments rather than the original guide fields in the raw submission table.
"""),
    "legacy_import": ("Import Previous Submissions", """
**Use when:** Registrations were collected in an older system or manually and must be imported. Skip this for fresh registration.

1. Upload and verify the Faculty and Student master lists first. Close new submissions.
2. Prepare Excel/CSV with Programme, Register_Number, Student_Name, Project_Title, Domain, Guide_Name, Project Type, Guide_ERP_ID; Abstract_Link is optional (HTTPS).
3. Registration → **Import Previous Submissions** → upload the file → select **Import previous submissions**.
4. The import shows READY, STARTED, IN PROGRESS and COMPLETED or STOPPED. The importer validates the whole file, checks master records in bulk and saves in batches within one transaction. Stay on the import page until completion. While processing, counts are provisional until the transaction commits. Check imported/skipped totals and Registration Progress; resolve missing master records or incomplete rows before retrying.
5. Use Registration Progress to verify the records; previous PDFs are not automatically copied. If needed, attach the original PDF for that student using the admin abstract upload.

**Remember:** Existing project registrations and approved mappings are not overwritten. This is not a full database restore and is not the correct way to update a guide or panel.
"""),
    "review1": ("Review 1 Schedule — Create New Panels", """
**Use when:** Registration is complete and the first panel schedule must be prepared.

1. Finish all pending guide-change requests and close new requests. Close new project submissions when collection is complete.
2. In Control & Export, prepare and download a fresh Student Submission File.
3. Admin Dashboard → Scheduling → Review 1 / Review 2 → **Review-1 — create new panels**. Enter Semester and Exam title.
4. Upload the Student Submission Excel/CSV, saved Faculty List (or upload a separate scheduler faculty file), institution logo (PNG/JPG), Room List (Room No, No of panels) and Programme Review Schedule (Programme, Review Date, Review Time; Project Type optional where needed).
5. Select **Generate Review Schedule**. Check processing log, panel-member conflict checks, programme/project type, venue/date/time, panel sizes and total student count. Download all completed reports, especially the Allocation Workbook and Panel Schedule PDF.
6. Preserve the published original files. To launch evaluation, go to Evaluation → Review Settings & Files, choose Review 1, then parse/preview and save the correct Panel Schedule PDF and criteria.

The saved source uses every active faculty member; choose a separate file when the scheduling pool is a subset. A read-only snapshot is prepared at generation. The scheduler checks for guide/member conflicts when generating the schedule; guide change approval later does not run this check. Ensure current guide data is used.
"""),
    "review2": ("Review 2 Schedule — Reuse Review 1 Panels", """
**Use when:** Preparing the next review using the same panel teams and student allocation.

1. Retain the original published Review 1 Allocation Workbook and PDF. Verify the latest guide mappings using a fresh Student Submission File.
2. Admin Dashboard → Scheduling → Review 1 / Review 2 → **Review-2 — reuse Review-1 panels**. Enter Semester and Exam title.
3. Upload the Review 1 Allocation Workbook (.xlsx), institution logo, Room List and updated Programme Review Schedule. A separate Faculty file is not required.
4. Generate, check the processing log and verify the exact register-number set, total students, panel members, conflicts, dates/times and venues. Download the completed reports and upload the Review 2 Panel Schedule PDF/criteria under the correct active review.

**Guide changes / exceptional reassignment:** Normally preserve the same panel numbers and members. If guides changed, use a separate copy of the prior workbook and update the latest `guide_name` and `guide_erp_id` in **Project Details** before generating. Do not edit the historical Review 1 workbook. If an approved exception requires moving a student, change `Panel_No` in the copy to an existing compatible panel, confirm programme/project type, avoid own-guide examiners, do not empty the old panel, and compare the complete register-number set (no omissions or duplicates). Never silently revise completed Review 1 marks. The current loader can omit a project with a nonexistent Panel_No; count and roster verification are essential. Existing panel members and panel numbers come from the **Panel Allocation** sheet.
"""),
    "fat": ("Final Review / FAT Schedule", """
**Use when:** Preparing the final review with external and internal examiners.

1. Prepare/download a fresh Student Submission File; use the latest guide mappings.
2. Admin Dashboard → Scheduling → Final Review / FAT. Enter Semester and Exam title.
3. Upload Student Submission Excel/CSV, FAT Faculty workbook, institution logo, Room List, and FAT Programme Schedule.
4. FAT Faculty workbook must contain **External Examiner** (External Name, Date, Session 1, Session 2; ERP ID/Mobile optional) and **Internal Examiner** (Faculty Name, Rank) sheets. FAT programme schedule uses Programme, Review Date, Session 1, Session 2 (optional Project Type).
5. Select **Run FAT Pre-Allocation Check**. Review the examiner-availability report. If insufficient, correct the inputs and rerun pre-check. If any inputs change, rerun pre-check before generation.
6. Confirm the report and select **Generate FAT Schedule**. Verify student count, examiner conflicts, allocations and complete downloads. Use the correct Final Review schedule PDF and criteria in Evaluation → Review Settings & Files.

FAT scheduling is separate from reusing Review 1 panels for Review 2.
"""),
    "mark_settings": ("Marks Entry Setup, Active Review & Criteria", """
**Use when:** Opening Review 1, Review 2 or Final marks entry, preparing the Guide rubric, or uploading an approved schedule.

1. Admin Dashboard → Evaluation → **Review Settings & Files**. Choose the correct Active Panel Review and select **Update Active Panel Review**.
2. Upload the corresponding Panel Schedule PDF (not the summary PDF) and Criteria Excel as needed. For rubric-only updates the PDF is optional.
3. Criteria workbook: **In-House** and **Off-Campus Internship** sheets; add **Guide** for the common guide rubric (or Guide-specific In-House/Off-Campus sheets). Use criterion name and maximum marks in the first two columns, with a header row. Supply valid positive numeric maximum marks and unique criterion names; inspect the parsed values. If no dedicated Guide rubric is supplied, panel rubric sheets may be reused for guide criteria.
4. Select **Step 1: Parse & Preview**, check the panel/student rows and criteria for the correct active review, then **Step 2: Confirm & Save to Supabase**. Do not save a preview for another review.
5. Panel in-charge uses panel number and registered email with OTP in Panel Evaluation. Guides use registered ERP/email with OTP in Guide Evaluation. Enable or disable Guide Mark Entry independently as required.
6. Save student marks and remarks; check absent (AB) only when applicable; verify before final submission/locking.

**Caution:** Do not re-upload a completed review schedule or change criteria after marks are entered without checking the impact and keeping a backup. Guide criteria may also be updated by a criteria workbook. Clear Marks & Locks is a separate destructive operation, not part of ordinary setup.
"""),
    "live": ("Live Progress & Complete Marks Export", """
**Use when:** Monitoring current review completion or downloading the master marks backup/report.

1. Reports → **Progress & Download Marks**. Check the active review, submitted panels, pending panels, submitted guides and evaluated students.
2. Select **Refresh Live Status** after new marks or guide changes.
3. Select **Prepare Complete 4-Mark Excel Workbook**, then download it. The workbook includes Review 1, Review 2, Final and Guide marks plus consolidated information.

The prepared export is a snapshot. Refresh and prepare again after changes; use the current approved guide mapping. Keep the file securely because it contains personal and marks data.
"""),
    "pending": ("Pending Entries — All Evaluations", """
**Use when:** Following up with panels and guides who have not completed marks entry.

1. Reports → **Pending Marks**.
2. Select **Refresh Pending Entries** to update the status. Select a pending list for Review 1, Review 2, Final or Guide.
3. Select **Prepare all 4 not-posted lists**, then download the All 4 Not-Posted Lists workbook for follow-up.

The current approved guide is used to determine guide responsibility. A transferred student may be pending under the new guide. If a guide is already locked but has a missing required mark, review the record and use the authorized Unlock Submitted Marks process if needed.
"""),
    "summary": ("Consolidated Summary", """
**Use when:** Checking the overall marks for each student.

1. Reports → **Consolidated Marks**.
2. Select **Load Consolidated Summary**; load it again after new marks or guide changes.
3. Verify Review 1, Review 2, Final and Guide marks and the current approved guide. The recorded guide ERP for saved guide marks identifies the guide linked to that mark.

Do not assume a change of guide rewrites previously entered marks. Use Reports → Progress & Download Marks for the full four-mark workbook.
"""),
    "unlock": ("Unlock Entries & Authorized Corrections", """
**Use when:** A submitted/locked panel or guide needs an approved correction.

1. Evaluation → **Unlock Submitted Marks**. Confirm the active review for a panel correction.
2. Select the submitted Panel or Guide ERP. Enter the required reason.
3. Select **Unlock Panel** or **Unlock Guide**. Ask the authorized evaluator to make the correction and submit again. Verify completion and re-export marks.
4. Review the Audit Log if needed.

Unlocking is different from deleting marks. Do not clear all marks simply to correct one student's entry.
"""),
    "mark_audit": ("Audit Log", """
**Use when:** Reviewing administrative activity or changes for troubleshooting.

Reports → **Audit Log** → **Load latest 200 audit records**. Use the actor, event and details to investigate changes, locks and actions. For a guide change report by student, use Registration → Guide Assignment Audit.

Audit data is confidential; a full portal reset removes the portal audit records.
"""),
    "reset": ("Backup, Marks-Only Reset & Full Database Reset", """
**Use only when authorized.** These are destructive actions and are not normal registration or correction steps.

- **Marks-only reset:** Evaluation → Review Settings & Files → Clear Marks & Locks. Download its Excel backup, choose the active review's panel marks/locks or all four evaluations, review the scope, confirm backup and clear. Faculty/student masters and project registration are not the target of this reset.
- **Full portal reset:** Admin Dashboard → Master Data → Advanced: Clear All Portal Data. Pause portal usage and close other sessions. Take a separate database backup if available. Select Prepare Full Data Backup, download and secure the ZIP, confirm the download, type `CLEAR ALL PORTAL DATA` and confirm. A backup expires after 15 minutes; changed data requires a new backup. The in-app logical backup is limited to 96 MiB of raw rows; for larger databases consult the database administrator.
- Full reset clears portal masters, submissions/PDFs, mappings, marks, schedules, requests and audit records, while preserving tables, application code, Supabase Auth/Storage and Streamlit secrets. The three closed-state control settings are recreated as false.
- Verify the result, sign in again, upload master lists and configure the next cycle before reopening submissions. Restore only against a compatible empty database (prefer staging), with the supplied restore instructions and administrator assistance. The full reset is not a replacement for an independent full database backup.

**Never use either reset to correct a guide assignment, student spelling, or single mark.** No reset is performed by viewing this help.
"""),
    "troubleshooting": ("Troubleshooting — Common Issues", """
- **Register Number not found or not eligible:** Check the exact register number in `master_students`, upload the correct master file, verify eligibility and recognized programme code.
- **Faculty/Guide missing:** Verify the numeric ERP ID in `guides` and that the record is active. Do not type an ERP prefix into the faculty master.
- **Submissions closed:** New registrations are disabled; check Control & Export. Existing students can still sign in.
- **Guide not updated:** Check approved request and `guide_selections`. Refresh Registration and prepare a new Excel file. The original fields in `project_submissions` are not overwritten.
- **No panels / no criteria:** Select the correct active review, upload the correct schedule PDF / rubric, parse and preview, then explicitly confirm and save.
- **Missing OTP:** Verify registered email and panel/guide identity. Ask the administrator to check SMTP/OTP configuration; do not share login secrets.
- **Review 2 missing student:** Check the Project Details register number set and Panel_No values against Panel Allocation. An invalid panel number can cause omission in the current loader.
- **FAT allocation failed:** Review pre-check report, dates and session availability; check examiner names/ranks and input file formats.
- **Upload count unexpected:** Master uploads upsert by ID; missing rows are not deleted. Existing imports skip existing submissions. Inspect the result rather than clearing the database.
- **Database/migration error:** Check the correct Supabase project and connection; preserve a backup and consult the administrator. Do not run a destructive reset to troubleshoot.
"""),
}

QUICK_START = """For a fresh cycle: **Master Data → Registration → Scheduling → Evaluation → Reports.** Use Scheduling for Review 1, Review 2 and Final; use Evaluation to activate the correct review and upload its schedule/rubric. Use reset options only for an authorized reset, not routine corrections."""


def manual_text() -> str:
    """The same text can be downloaded and read offline."""
    parts = ["# VIT SCORE — Admin User Manual", QUICK_START]
    for label, body in TOPICS.values():
        parts.append(f"## {label}\n{body.strip()}")
    return "\n\n".join(parts) + "\n"


def render_context(topic: str) -> None:
    import streamlit as st

    label, body = TOPICS[topic]
    with st.expander(f"When and How to Use — {label}", expanded=False):
        st.markdown(body.strip())


def render_manual() -> None:
    import streamlit as st

    st.subheader("Admin User Manual")
    st.markdown(QUICK_START)
    st.download_button("Download Admin User Manual (.txt)",
                       data=manual_text().encode("utf-8"),
                       file_name="SCORE_Admin_User_Manual.txt",
                       mime="text/plain", key="adm_manual_download")
    for topic in TOPICS:
        render_context(topic)
