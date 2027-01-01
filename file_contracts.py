"""Canonical admin file layouts and spreadsheet helpers (no UI/database dependencies)."""
from io import BytesIO
import re

import pandas as pd
from erp_ids import display_erp_frame
from openpyxl.styles import Font, PatternFill
from openpyxl.utils import get_column_letter

FILE_FORMATS = (
    ("Program Schedule File", ("Programme", "Review Date", "Review Time"), "Review schedule per programme"),
    ("Room File", ("Room No", "No of panels"), "Room numbers and panel count"),
    ("Faculty List", ("Name", "ERP ID", "Designation", "Mobile No", "Email-ID", "Rank"), "Rank is pre-supplied in the file"),
    ("Student List", ("Register_Number", "Student_Name", "DOB"), "DOB is optional; if entered at sign-in, it is verified"),
)
FACULTY_COLUMNS = FILE_FORMATS[2][1]
STUDENT_COLUMNS = FILE_FORMATS[3][1]
SUBMISSION_COLUMNS = (
    "Programme", "Register_Number", "Student_Name", "Project_Title",
    "Domain", "Guide_Name", "Project Type", "Guide_ERP_ID",
)


# Register numbers use a two-digit cohort, three-letter programme and
# numeric serial. Keep this allow-list shared by verification and database writes.
PROGRAMME_CODES = ("BCA", "BCS", "BDE", "BIT", "BYB", "MAG", "MCA", "MCY", "MIS")

def programme_from_register(register_number):
    """Return the canonical programme encoded in a recognised register number."""
    reg = re.sub(r"\s+", "", str(register_number if register_number is not None else "")).upper()
    match = re.fullmatch(r"[0-9]{2}([A-Z]{3})[0-9]+", reg)
    if not match:
        raise ValueError("Invalid Register Number format. Example: 24BCA0001.")
    programme = match.group(1)
    if programme not in PROGRAMME_CODES:
        raise ValueError(f"Unrecognised programme code {programme}. Contact the administrator.")
    return programme

def known_programme(register_number):
    """For legacy reporting only: leave unrecognised IDs unchanged."""
    try:
        return programme_from_register(register_number)
    except ValueError:
        return None


def clean(value):
    return "" if pd.isna(value) else str(value).strip()


def column_key(value):
    return re.sub(r"[^a-z0-9]", "", str(value).lower())


def read_master_file(data, filename="file.xlsx"):
    if filename.lower().endswith(".csv"):
        df = pd.read_csv(BytesIO(data), dtype=str, keep_default_na=False, encoding="utf-8-sig")
    else:
        df = pd.read_excel(BytesIO(data), dtype=str, keep_default_na=False)
    return df.apply(lambda column: column.map(clean)).loc[lambda frame: (frame != "").any(axis=1)]


def select_columns(df, columns, optional=(), aliases=None):
    aliases = aliases or {}
    lookup = {column_key(col): col for col in df.columns}
    result = pd.DataFrame(index=df.index)
    missing = []
    for target in columns:
        source = next((lookup[k] for name in (target, *aliases.get(target, ()))
                       if (k := column_key(name)) in lookup), None)
        if source is None:
            if target not in optional:
                missing.append(target)
            result[target] = ""
        else:
            result[target] = df[source].map(clean)
    if missing:
        raise ValueError("Missing required column(s): " + ", ".join(missing))
    return result


def validate_rows(df, identity, name, normalize):
    if df.empty:
        raise ValueError("The file has no data rows.")
    df[identity] = df[identity].map(normalize)
    invalid = (df[identity] == "") | (df[name] == "")
    if invalid.any():
        rows = ", ".join(str(i + 2) for i in df.index[invalid][:10])
        raise ValueError(f"Missing {identity} or {name} in row(s): {rows}. No rows imported.")
    if df[identity].duplicated().any():
        raise ValueError(f"Duplicate {identity} values. No rows imported.")
    return df.reset_index(drop=True)


def submission_export_frame(submissions, assignments=None):
    # An empty worksheet is a valid report and must still contain the exact headers.
    if submissions.empty:
        return pd.DataFrame(columns=SUBMISSION_COLUMNS)
    output = select_columns(submissions, SUBMISSION_COLUMNS)
    output["Programme"] = [known_programme(reg) or previous
                           for reg, previous in zip(output["Register_Number"], output["Programme"])]
    if assignments is not None and not assignments.empty:
        by_reg = assignments.set_index("reg_no")
        for idx, reg in output["Register_Number"].items():
            key = re.sub(r"\s+", "", reg).upper()
            if key in by_reg.index:
                row = by_reg.loc[key]
                output.at[idx, "Guide_Name"] = clean(row["guide_name"])
                output.at[idx, "Guide_ERP_ID"] = clean(row["guide_erp"])
    return display_erp_frame(output)


def submission_excel_bytes(submissions, assignments=None):
    df = submission_export_frame(submissions, assignments)
    out = BytesIO()
    with pd.ExcelWriter(out, engine="openpyxl") as writer:
        df.to_excel(writer, sheet_name="Submissions", index=False)
        ws = writer.sheets["Submissions"]
        ws.freeze_panes = "A2"
        ws.auto_filter.ref = ws.dimensions
        for col_idx, cells in enumerate(ws.columns, 1):
            cells[0].font = Font(bold=True, color="FFFFFF")
            cells[0].fill = PatternFill("solid", fgColor="1E3A8A")
            for cell in cells[1:]:
                if cell.value is not None:
                    cell.data_type = "s"  # spreadsheet text, never an executable formula
            ws.column_dimensions[get_column_letter(col_idx)].width = min(55, max(14, max(len(str(c.value or "")) for c in cells) + 3))
    return out.getvalue()
