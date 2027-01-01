"""Downloadable, empty Excel input files for the existing portal parsers."""
from functools import lru_cache
from io import BytesIO

from openpyxl import Workbook
from openpyxl.comments import Comment
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

from file_contracts import FACULTY_COLUMNS, STUDENT_COLUMNS, SUBMISSION_COLUMNS, FILE_FORMATS

# (Download label, filename, worksheets, short instructions)
TEMPLATES = {
    "faculty": (
        "Faculty List", "Faculty_List_Template.xlsx",
        (("Faculty List", FACULTY_COLUMNS),),
        "Enter numeric ERP IDs (as text to preserve leading zeros) and the supplied faculty ranks.",
    ),
    "student": (
        "Student List", "Student_List_Template.xlsx",
        (("Student List", STUDENT_COLUMNS),),
        "Register_Number and Student_Name are required; DOB is optional (DD/MM/YYYY or YYYY-MM-DD).",
    ),
    "submission": (
        "Student Submission File", "Student_Submission_Template.xlsx",
        (("Submissions", (*SUBMISSION_COLUMNS, "Abstract_Link")),),
        "Eight submission columns are required. Abstract_Link is optional for previous submissions. Use the existing exported submission file if available.",
    ),
    "review_rooms": (
        "Review 1 / Review 2 Room List", "Review_Room_List_Template.xlsx",
        (("Rooms", FILE_FORMATS[1][1]),),
        "Enter each room and its positive integer panel capacity.",
    ),
    "review_schedule": (
        "Review 1 / Review 2 Programme Schedule", "Review_Programme_Schedule_Template.xlsx",
        (("Programme Schedule", (*FILE_FORMATS[0][1], "Project Type")),),
        "Enter the programme, date and review time; leave Project Type blank to apply to both types.",
    ),
    "fat_faculty": (
        "FAT Faculty (External & Internal)", "FAT_Faculty_Template.xlsx",
        (
            ("External Examiner", ("External Name", "Date", "Session 1", "Session 2", "ERP ID", "Mobile No")),
            ("Internal Examiner", ("Faculty Name", "Rank", "ERP ID", "Mobile No", "Email-ID")),
        ),
        "Complete both sheets. Each external examiner availability row needs a date and at least one session time. Internal examiner ranks are 1–4; ERP/contact fields are optional for FAT.",
    ),
    "fat_rooms": (
        "FAT Room List", "FAT_Room_List_Template.xlsx",
        (("Rooms", ("Room No",)),),
        "Enter one room per row.",
    ),
    "fat_schedule": (
        "FAT Programme Schedule", "FAT_Programme_Schedule_Template.xlsx",
        (("FAT Schedule", ("Programme", "Review Date", "Session 1", "Session 2", "Project Type")),),
        "Enter a date and at least one session time per programme. Project Type may be blank for both types.",
    ),
    "criteria": (
        "Panel & Guide Evaluation Criteria", "Evaluation_Criteria_Template.xlsx",
        (
            ("In-House", ("Criterion Name", "Max Marks")),
            ("Off-Campus Internship", ("Criterion Name", "Max Marks")),
            ("Guide", ("Criterion Name", "Max Marks")),
        ),
        "Fill the two panel sheets and the common Guide sheet with unique criterion names and positive maximum marks. To reuse the panel criteria for guides, remove the optional Guide sheet instead of leaving it empty.",
    ),
}

COMMENTS = {
    "DOB": "Optional. Date of birth; DD/MM/YYYY or YYYY-MM-DD.",
    "Abstract_Link": "Optional. Retain the previous abstract link, if any. Does not copy a PDF.",
    "Project Type": "In-House or Off-Campus Internship. For programme schedules only, leave blank to apply to both.",
    "ERP ID": "Enter the identifier as text. Faculty master ERP IDs must contain digits only.",
    "Guide_ERP_ID": "Numeric ERP identifier of the assigned guide; enter as text.",
    "Register_Number": "Enter the complete student register number as text.",
    "Mobile No": "Enter the phone number as text to preserve leading zeros.",
    "Room No": "Enter the complete room identifier.",
    "Review Date": "Enter the review date (DD-MM-YYYY).",
    "Date": "Enter the external examiner availability date (DD-MM-YYYY).",
    "Review Time": "Enter the review time or time range as text.",
    "Session 1": "Enter the session time or time range exactly as used in the corresponding FAT schedule.",
    "Session 2": "Enter the session time or time range exactly as used in the corresponding FAT schedule.",
    "No of panels": "Enter a positive integer.",
    "Max Marks": "Enter a positive number.",
    "Criterion Name": "Use a unique criterion name within this sheet.",
}
_TEXT_COLUMNS = {
    "Register_Number", "ERP ID", "Guide_ERP_ID", "Mobile No", "Room No",
    "Review Time", "Session 1", "Session 2",
}
_DATE_COLUMNS = {"DOB", "Review Date", "Date"}
_OPTIONAL_HEADERS = {
    "student": {"DOB"},
    "submission": {"Abstract_Link"},
    "review_schedule": {"Project Type"},
    "fat_schedule": {"Project Type"},
    "fat_faculty": {"ERP ID", "Mobile No", "Email-ID"},
}


@lru_cache(maxsize=len(TEMPLATES))
def excel_template_bytes(template_id: str) -> bytes:
    """Generate a blank workbook, with the exact input headers in row 1.

    Column-level formatting also applies to newly entered rows, without
    adding blank placeholder records that could confuse the input parsers.
    """
    _, _, sheets, _ = TEMPLATES[template_id]
    workbook = Workbook()
    workbook.remove(workbook.active)
    for sheet_name, headers in sheets:
        sheet = workbook.create_sheet(sheet_name)
        sheet.append(headers)
        sheet.freeze_panes = "A2"
        sheet.row_dimensions[1].height = 26
        for i, header in enumerate(headers, 1):
            cell = sheet.cell(row=1, column=i)
            optional = header in _OPTIONAL_HEADERS.get(template_id, set())
            cell.fill = PatternFill("solid", fgColor="0F766E" if optional else "1E3A8A")
            cell.font = Font(bold=True, color="FFFFFF")
            cell.alignment = Alignment(vertical="center")
            if header in COMMENTS:
                cell.comment = Comment(COMMENTS[header], "SCORE")
            col = sheet.column_dimensions[get_column_letter(i)]
            col.width = max(18, len(header) + 5)
            if header in {"Project_Title", "Abstract_Link", "Criterion Name"}:
                col.width = 48
            elif header in {"Name", "Student_Name", "Guide_Name", "External Name", "Faculty Name", "Email-ID", "Project Type", "Review Time", "Session 1", "Session 2"}:
                col.width = 28
            if header in _TEXT_COLUMNS:
                col.number_format = "@"
            elif header in _DATE_COLUMNS:
                col.number_format = "dd/mm/yyyy" if header == "DOB" else "dd-mm-yyyy"
            elif header in {"No of panels", "Rank"}:
                col.number_format = "0"
            elif header == "Max Marks":
                col.number_format = "0.##"
    out = BytesIO()
    workbook.save(out)
    workbook.close()
    return out.getvalue()


def download_excel_template(template_id: str, key: str):
    """Render the same template wherever an existing uploader needs it."""
    import streamlit as st

    label, filename, _, instructions = TEMPLATES[template_id]
    st.caption(instructions)
    options = {}
    # Modern Streamlit can download without rerunning the page. Keep older
    # supported Streamlit installations working without changing dependencies.
    version = tuple(int(p) for p in str(st.__version__).split(".")[:2] if p.isdigit())
    if version >= (1, 50):
        options["on_click"] = "ignore"
    st.download_button(
        f"Download {label} Template (.xlsx)",
        data=excel_template_bytes(template_id),
        file_name=filename,
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        key=f"input_template_{key}",
        **options,
    )


REVIEW2_WORKBOOK_NOTE = (
    "Use the actual Review 1 Allocation Workbook downloaded from the Review 1 "
    "scheduler results. It must contain the generated Panel Allocation and Project "
    "Details sheets. A blank template cannot preserve the Review 1 panel assignments."
)


def render_all_excel_templates():
    import streamlit as st

    st.subheader("Download Excel Input Templates")
    st.caption("Download the relevant blank workbook, fill in the data below the existing column headers, save a copy and upload it in the corresponding section. Do not rename columns or required worksheet tabs. Teal headers identify optional fields.")
    for template_id in TEMPLATES:
        download_excel_template(template_id, f"help_{template_id}")
    st.info(REVIEW2_WORKBOOK_NOTE)
