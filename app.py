import datetime
import io
import math
import os
import re
import threading
from collections import defaultdict
from tkinter import filedialog, messagebox, simpledialog, ttk
import customtkinter as ctk
import numpy as np
import pandas as pd
from PIL import Image
from fpdf import FPDF, XPos, YPos
from docx import Document
from docx.shared import Inches, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_ALIGN_VERTICAL
from docx.oxml import parse_xml
from docx.oxml.ns import nsdecls

DEFAULT_EXAM_TITLE = "FAT"


# =====================================================================
# 1. BACKEND DATA & VALIDATION HELPERS
# =====================================================================

def prepare_clean_logo(logo_path: str) -> Image.Image:
    """Convert black background to white and crop tightly in memory."""
    raw = Image.open(logo_path).convert("RGBA")
    arr = np.array(raw)
    r, g, b = arr[:, :, 0], arr[:, :, 1], arr[:, :, 2]

    mask_bg = (r < 25) & (g < 25) & (b < 25)
    arr[mask_bg] = [255, 255, 255, 0]

    clean = Image.fromarray(arr, "RGBA")
    bbox = clean.getbbox()
    if bbox:
        clean = clean.crop(bbox)

    white_bg = Image.new("RGBA", clean.size, (255, 255, 255, 255))
    return Image.alpha_composite(white_bg, clean).convert("RGB")


def natural_sort_key(text: str):
    """Sort strings with embedded numbers numerically (e.g. EXTERNAL 1, EXTERNAL 2, ..., EXTERNAL 10)."""
    return [int(part) if part.isdigit() else part.upper() for part in re.split(r"(\d+)", str(text))]


def normalize_name(name: str) -> str:
    """Normalize faculty names for conflict checking (ignores titles and parenthetical details)."""
    s = re.sub(r"\([^)]*\)", "", str(name)).upper().strip()
    s = re.sub(r"^(DR\.?|MRS\.?|MR\.?|MS\.?|PROF\.?)\s+", "", s)
    s = re.sub(r"[^A-Z0-9\s]", " ", s)
    return " ".join(s.split())


def normalize_prog_key(prog: str) -> str:
    """Normalize programme names (e.g. 'M.Sc (AI)' -> 'mscai') for matching."""
    return re.sub(r"[^a-z0-9]", "", str(prog).lower())


def get_programme_level(prog: str) -> str:
    """Classify programme as 'PG' if it starts with 'M' (case-insensitive), else 'UG'."""
    return "PG" if str(prog).strip().upper().startswith("M") else "UG"


def normalize_project_type(val) -> str:
    """Standardize Project Type into 'Off-Campus Internship' or 'In-House'."""
    if pd.isna(val) or not str(val).strip() or str(val).strip().lower() == "nan":
        raise ValueError("Project Type is blank. Enter 'In-House' or 'Off-Campus Internship'.")
    s = str(val).strip()
    norm = re.sub(r"[^a-z]", "", s.lower())
    if norm in {"inhouse", "inhousereview", "internal"}:
        return "In-House"
    if norm in {"offcampus", "offcampusinternship", "internship", "offsiteinternship"}:
        return "Off-Campus Internship"
    raise ValueError(f"Unrecognized Project Type '{s}'. Use 'In-House' or 'Off-Campus Internship'.")


def normalize_type_key(ptype: str) -> str:
    return "offcampus" if normalize_project_type(ptype) == "Off-Campus Internship" else "inhouse"


def normalize_date_key(date_str: str) -> str:
    s = re.sub(r"\s+", " ", str(date_str).strip().lower()).replace("/", "-").replace(".", "-")
    m = re.match(r"^(\d{1,2})-(\d{1,2})-(\d{2,4})$", s)
    if m:
        d, mo, y = m.groups()
        return f"{int(d):02d}-{int(mo):02d}-{y}"
    return s


def date_sort_key(date_str: str):
    """Chronological sort key for DD-MM-YYYY date strings."""
    norm = normalize_date_key(date_str)
    m = re.match(r"^(\d{2})-(\d{2})-(\d{2,4})$", norm)
    if m:
        d, mo, y = m.groups()
        yr = int(y) + 2000 if len(y) == 2 else int(y)
        return (0, yr, int(mo), int(d), norm)
    return (1, 0, 0, 0, norm)


def normalize_time_key(time_str: str) -> str:
    """
    Canonicalize time strings so variations like:
      '10:0 AM TO 1:00 PM', '10:00 AM - 01:00 PM', and '10 AM TO 1 PM'
    all produce the exact same normalized key ('10:00 am-1:00 pm').
    """
    s = str(time_str).strip().lower().replace("—", "-").replace("–", "-")
    s = re.sub(r"\s+to\s+", "-", s)
    s = re.sub(r"\s*-\s*", "-", s)
    s = re.sub(r":(\d)(?!\d)", r":\g<1>0", s)
    s = re.sub(r"(?<!:)(\b\d{1,2})\s*(am|pm)\b", r"\1:00 \2", s)
    s = re.sub(r"\b0(\d):", r"\1:", s)
    s = re.sub(r"(\d)(am|pm)\b", r"\1 \2", s)
    return re.sub(r"\s+", " ", s).strip()


def time_sort_key(time_str: str):
    """Chronological sort key for time strings like '10:00 AM TO 1:00 PM'."""
    norm = normalize_time_key(time_str)
    m = re.search(r"(\d{1,2}):(\d{2})\s*(am|pm)?", norm)
    if m:
        hr = int(m.group(1))
        mn = int(m.group(2))
        mer = m.group(3) or ""
        if mer == "pm" and hr != 12:
            hr += 12
        elif mer == "am" and hr == 12:
            hr = 0
        return (0, hr, mn, norm)
    return (1, 0, 0, norm)


def normalize_slot_key(date_str: str, time_str: str) -> tuple[str, str]:
    return (normalize_date_key(date_str), normalize_time_key(time_str))


def safe_str(val) -> str:
    if pd.isna(val):
        return ""
    s = (
        str(val)
        .replace("—", "-")
        .replace("–", "-")
        .replace("’", "'")
        .replace("‘", "'")
        .replace("“", '"')
        .replace("”", '"')
    )
    return s.encode("latin-1", "replace").decode("latin-1")


def sanitize_filename(text: str) -> str:
    clean = re.sub(r"[^A-Za-z0-9\-]+", "_", text.strip()).strip("_")
    return clean or "FAT"


def clean_mobile(val) -> str:
    if pd.isna(val):
        return ""
    s = str(val).strip()
    if s.endswith(".0"):
        s = s[:-2]
    return "" if s.lower() == "nan" else s


def clean_email(val) -> str:
    if pd.isna(val):
        return ""
    s = str(val).strip()
    return "" if s.lower() == "nan" else s


def clean_date_val(val) -> str:
    if pd.isna(val):
        return "TBD"
    if isinstance(val, (pd.Timestamp, datetime.datetime, datetime.date)):
        return val.strftime("%d-%m-%Y")
    s = str(val).strip()
    if not s or s.lower() == "nan":
        return "TBD"
    if re.match(r"^\d{4}-\d{2}-\d{2}\s+00:00:00$", s):
        parts = s.split()[0].split("-")
        return f"{parts[2]}-{parts[1]}-{parts[0]}"
    m = re.match(r"^(\d{1,2})[/.](\d{1,2})[/.](\d{2,4})$", s)
    if m:
        d, mo, y = m.groups()
        return f"{int(d):02d}-{int(mo):02d}-{y}"
    return s


def clean_time_val(val) -> str:
    if pd.isna(val):
        return "TBD"
    if isinstance(val, datetime.time):
        return val.strftime("%I:%M %p")
    s = str(val).strip()
    return "TBD" if not s or s.lower() == "nan" else s


def format_faculty_display(name: str, mob: str = "", email: str = "", is_incharge: bool = False) -> str:
    details = []
    if mob:
        details.append(f"Mob No: {mob}")
    if is_incharge and email:
        details.append(f"Mail: {email}")
    return f"{name} ({', '.join(details)})" if details else name


def find_col(columns, keywords):
    cleaned = {c: re.sub(r"[^a-z0-9]", "", str(c).lower()) for c in columns}
    for kw in keywords:
        kw_clean = re.sub(r"[^a-z0-9]", "", kw.lower())
        for orig_col, norm_col in cleaned.items():
            if kw_clean in norm_col:
                return orig_col
    return None


# =====================================================================
# 2. FILE LOADERS (STUDENTS, 2-SHEET FAT FACULTY, ROOMS, 2-SESSION SCHEDULE)
# =====================================================================

def load_submissions_file(file_path: str) -> pd.DataFrame:
    xls = pd.ExcelFile(file_path)
    best_df = None
    for sheet in xls.sheet_names:
        raw = pd.read_excel(file_path, sheet_name=sheet, header=None)
        for r_idx in range(min(15, len(raw))):
            row_vals = [str(v).strip().lower() for v in raw.iloc[r_idx].tolist()]
            has_reg = any("reg" in v or "roll" in v for v in row_vals)
            has_student = any("student" in v or "name" in v for v in row_vals)
            has_proj = any(k in v for v in row_vals for k in ("title", "guide", "gudie", "domain", "project"))
            if has_reg and has_student and has_proj:
                df = pd.read_excel(file_path, sheet_name=sheet, header=r_idx).dropna(how="all").reset_index(drop=True)
                if best_df is None or len(df) > len(best_df):
                    best_df = df
                break
    if best_df is None:
        target = "Submissions" if "Submissions" in xls.sheet_names else xls.sheet_names[0]
        best_df = pd.read_excel(file_path, sheet_name=target).dropna(how="all").reset_index(drop=True)
    best_df.columns = best_df.columns.astype(str).str.strip()
    return best_df


def load_fat_faculty_file(file_path: str) -> tuple[pd.DataFrame, pd.DataFrame]:
    """
    Load File 2 containing two sheets:
      1. 'External Examiner': External Name, Date, Session 1, Session 2
      2. 'Internal Examiner': Faculty Name, Rank (1 to 4)
    """
    xls = pd.ExcelFile(file_path)
    ext_sheet = None
    int_sheet = None

    for sheet in xls.sheet_names:
        s_norm = re.sub(r"[^a-z]", "", sheet.lower())
        if "external" in s_norm and ext_sheet is None:
            ext_sheet = sheet
        elif "internal" in s_norm and int_sheet is None:
            int_sheet = sheet

    if ext_sheet is None or int_sheet is None:
        raise ValueError(
            "FAT File 2 must contain two sheets named 'External Examiner' and 'Internal Examiner'. "
            f"Found sheets: {', '.join(xls.sheet_names)}"
        )

    raw_ext = pd.read_excel(file_path, sheet_name=ext_sheet, header=None)
    df_ext = None
    for r_idx in range(min(15, len(raw_ext))):
        row_vals = [str(v).strip().lower() for v in raw_ext.iloc[r_idx].tolist()]
        if any("name" in v or "external" in v for v in row_vals) and any("date" in v or "session" in v for v in row_vals):
            df_ext = pd.read_excel(file_path, sheet_name=ext_sheet, header=r_idx).dropna(how="all").reset_index(drop=True)
            break
    if df_ext is None:
        df_ext = pd.read_excel(file_path, sheet_name=ext_sheet).dropna(how="all").reset_index(drop=True)
    df_ext.columns = df_ext.columns.astype(str).str.strip()

    raw_int = pd.read_excel(file_path, sheet_name=int_sheet, header=None)
    df_int = None
    for r_idx in range(min(15, len(raw_int))):
        row_vals = [str(v).strip().lower() for v in raw_int.iloc[r_idx].tolist()]
        if any("name" in v for v in row_vals) and any("rank" in v for v in row_vals):
            df_int = pd.read_excel(file_path, sheet_name=int_sheet, header=r_idx).dropna(how="all").reset_index(drop=True)
            break
    if df_int is None:
        df_int = pd.read_excel(file_path, sheet_name=int_sheet).dropna(how="all").reset_index(drop=True)
    df_int.columns = df_int.columns.astype(str).str.strip()

    return df_ext, df_int


def load_rooms_file(file_path: str) -> list[str]:
    ext = os.path.splitext(file_path)[1].lower()
    if ext == ".txt":
        with open(file_path, "r", encoding="utf-8") as f:
            rooms = [line.strip() for line in f if line.strip()]
        return list(dict.fromkeys(rooms))

    df = pd.read_csv(file_path) if ext == ".csv" else pd.read_excel(file_path)
    df = df.dropna(how="all").reset_index(drop=True)
    df.columns = df.columns.astype(str).str.strip()

    room_col = find_col(df.columns, ["room", "venue", "hall", "classroom", "lab", "location"])
    block_col = find_col(df.columns, ["block", "building", "prefix"])

    rooms = []
    if room_col:
        for _, row in df.iterrows():
            r_val = str(row[room_col]).strip() if pd.notna(row[room_col]) else ""
            if not r_val or r_val.lower() == "nan":
                continue
            if block_col and pd.notna(row[block_col]):
                b_val = str(row[block_col]).strip()
                full_room = f"{b_val} {r_val}" if b_val and b_val.lower() not in r_val.lower() else r_val
            else:
                full_room = r_val
            rooms.append(full_room)
    else:
        target_col = df.columns[1] if len(df.columns) > 1 and "sno" in re.sub(r"[^a-z]", "", df.columns[0].lower()) else df.columns[0]
        header_str = str(target_col).strip()
        if re.search(r"\d", header_str) and not header_str.lower().startswith("unnamed"):
            rooms.append(header_str)
        for val in df[target_col].dropna():
            s = str(val).strip()
            if s and s.lower() != "nan":
                rooms.append(s)

    unique_rooms = list(dict.fromkeys(rooms))
    if not unique_rooms:
        raise ValueError("No valid room names found in the selected Room List file.")
    return unique_rooms


def load_programme_schedule_file(file_path: str) -> dict[tuple[str, str], dict]:
    """
    Load File 5 (FAT Schedule) containing:
      Programme | Review Date | Session 1 | Session 2  (plus optional Project Type)
    Also supports a single 'Time' column if Session 1 / Session 2 are not used.
    """
    ext = os.path.splitext(file_path)[1].lower()
    if ext == ".csv":
        raw_csv = pd.read_csv(file_path, header=None)
        df = None
        for r_idx in range(min(15, len(raw_csv))):
            row_vals = [str(v).strip().lower() for v in raw_csv.iloc[r_idx].tolist()]
            if any("prog" in v or "branch" in v or "course" in v for v in row_vals) and any("date" in v for v in row_vals):
                df = pd.read_csv(file_path, header=r_idx).dropna(how="all").reset_index(drop=True)
                break
        if df is None:
            df = pd.read_csv(file_path).dropna(how="all").reset_index(drop=True)
    else:
        xls = pd.ExcelFile(file_path)
        df = None
        for sheet in xls.sheet_names:
            raw = pd.read_excel(file_path, sheet_name=sheet, header=None)
            for r_idx in range(min(15, len(raw))):
                row_vals = [str(v).strip().lower() for v in raw.iloc[r_idx].tolist()]
                if any("prog" in v or "branch" in v or "course" in v for v in row_vals) and any("date" in v for v in row_vals):
                    df = pd.read_excel(file_path, sheet_name=sheet, header=r_idx).dropna(how="all").reset_index(drop=True)
                    break
            if df is not None:
                break
        if df is None:
            df = pd.read_excel(file_path).dropna(how="all").reset_index(drop=True)

    df.columns = df.columns.astype(str).str.strip()
    prog_col = find_col(df.columns, ["programme", "program", "branch", "course"])
    type_col = find_col(df.columns, ["projecttype", "category", "type"])
    date_col = find_col(df.columns, ["reviewdate", "examdate", "fatdate", "date"])
    s1_col = find_col(df.columns, ["session1", "s1", "fn", "morning", "slot1"])
    s2_col = find_col(df.columns, ["session2", "s2", "an", "afternoon", "slot2"])
    time_col = None if (s1_col or s2_col) else find_col(df.columns, ["reviewtime", "examtime", "fattime", "timeslot", "slot", "time"])

    if not prog_col or not date_col or (not s1_col and not s2_col and not time_col):
        raise ValueError(
            "File 5 (FAT Schedule) must contain columns for 'Programme', 'Review Date', and "
            "'Session 1' / 'Session 2' (or 'Time'). "
            f"Found columns: {', '.join(df.columns)}"
        )

    schedule_map: dict[tuple[str, str], dict] = {}
    for r_idx, row in df.iterrows():
        raw_prog = str(row[prog_col]).strip() if pd.notna(row[prog_col]) else ""
        if not raw_prog or raw_prog.lower() == "nan":
            continue
        norm_prog = normalize_prog_key(raw_prog)
        rev_date = clean_date_val(row[date_col])
        if rev_date == "TBD":
            raise ValueError(f"File 5 row {r_idx + 2} ('{raw_prog}') has a missing Review Date.")

        sessions: list[tuple[str, str]] = []
        if s1_col or s2_col:
            s1_val = clean_time_val(row[s1_col]) if s1_col else "TBD"
            s2_val = clean_time_val(row[s2_col]) if s2_col else "TBD"
            if s1_val != "TBD":
                sessions.append(("Session 1", s1_val))
            if s2_val != "TBD":
                sessions.append(("Session 2", s2_val))
        elif time_col:
            t_val = clean_time_val(row[time_col])
            if t_val != "TBD":
                sessions.append(("Session 1", t_val))

        if not sessions:
            raise ValueError(
                f"File 5 row {r_idx + 2} ('{raw_prog}' on {rev_date}) has no session time in Session 1 or Session 2."
            )

        entry = {"date": rev_date, "sessions": sessions}
        raw_type = str(row[type_col]).strip() if (type_col and pd.notna(row[type_col])) else ""
        if raw_type and raw_type.lower() != "nan":
            t_key = normalize_type_key(raw_type)
            schedule_map[(norm_prog, t_key)] = entry
            if (norm_prog, "*") not in schedule_map:
                schedule_map[(norm_prog, "*")] = entry
        else:
            schedule_map[(norm_prog, "*")] = entry

    if not schedule_map:
        raise ValueError("No valid programme schedules found in File 5.")
    return schedule_map


def validate_submission_data(df_sub: pd.DataFrame) -> list[str]:
    errors = []
    reg_col = find_col(df_sub.columns, ["registernumber", "regno", "register", "roll"])
    prog_col = find_col(df_sub.columns, ["programme", "program", "branch"])
    type_col = find_col(df_sub.columns, ["projecttype", "category", "type"])
    guide_col = find_col(df_sub.columns, ["guidename", "gudiename", "guide", "supervisor"])
    title_col = find_col(df_sub.columns, ["projecttitle", "papertitle", "title"])
    if df_sub.empty:
        errors.append("Student submission file contains no project records.")
    if not reg_col:
        errors.append("Register Number column was not found in the student file.")
    if not prog_col:
        errors.append("Programme column was not found in the student file.")
    if not guide_col:
        errors.append("Guide Name column was not found in the student file.")
    if type_col:
        for idx, value in df_sub[type_col].items():
            try:
                normalize_project_type(value)
            except ValueError as exc:
                errors.append(f"Excel row {idx + 2}: {exc}")
    if reg_col:
        duplicates = df_sub[reg_col].dropna().astype(str).str.strip()
        duplicates = duplicates[duplicates.duplicated(keep=False)].unique().tolist()
        if duplicates:
            errors.append("Duplicate Register Number(s): " + ", ".join(duplicates[:20]))
    if prog_col:
        blank = df_sub[prog_col].isna() | (df_sub[prog_col].astype(str).str.strip() == "")
        if blank.any():
            errors.append(f"{int(blank.sum())} row(s) have a blank Programme.")
    if title_col:
        blank_titles = df_sub[title_col].isna() | (df_sub[title_col].astype(str).str.strip() == "")
        if blank_titles.any():
            errors.append(f"{int(blank_titles.sum())} row(s) have a blank Project Title.")
    return errors


# =====================================================================
# 3. PRE-ALLOCATION EXTERNAL EXAMINER CALCULATOR & PANEL ENGINE
# =====================================================================

def _parse_fat_external_sheet(df_ext: pd.DataFrame) -> dict[str, list[dict]]:
    """
    Parse File 2 'External Examiner' sheet (External Name, Date, Session 1, Session 2, optional ERP ID & Mobile).
    If either Session 1 or Session 2 is blank, the External Examiner is willing for 1 session only.
    """
    name_col = find_col(df_ext.columns, ["externalname", "examinername", "facultyname", "name"])
    date_col = find_col(df_ext.columns, ["date", "examdate", "fatdate", "reviewdate"])
    s1_col = find_col(df_ext.columns, ["session1", "s1", "fn", "morning", "slot1"])
    s2_col = find_col(df_ext.columns, ["session2", "s2", "an", "afternoon", "slot2"])
    erp_col = find_col(df_ext.columns, ["erpid", "erp", "empid", "id"])
    mob_col = find_col(df_ext.columns, ["mobile", "mob", "phone", "contact"])

    if not name_col or not date_col or (not s1_col and not s2_col):
        raise ValueError(
            "File 2 'External Examiner' sheet must contain columns for 'External Name', 'Date', "
            "'Session 1', and 'Session 2'."
        )

    day_records: dict[tuple[str, str], dict] = {}
    order_keys: list[tuple[str, str]] = []

    for r_idx, row in df_ext.iterrows():
        raw_name = str(row[name_col]).strip() if pd.notna(row[name_col]) else ""
        if not raw_name or raw_name.lower() == "nan":
            continue

        date_disp = clean_date_val(row[date_col])
        if date_disp == "TBD":
            raise ValueError(f"External Examiner '{raw_name}' (row {r_idx + 2}) has a missing Date.")
        date_key = normalize_date_key(date_disp)

        s1_raw = clean_time_val(row[s1_col]) if s1_col else "TBD"
        s2_raw = clean_time_val(row[s2_col]) if s2_col else "TBD"
        s1_disp = "" if s1_raw == "TBD" else s1_raw
        s2_disp = "" if s2_raw == "TBD" else s2_raw

        if not s1_disp and not s2_disp:
            raise ValueError(
                f"External Examiner '{raw_name}' on {date_disp} has both Session 1 and Session 2 empty. "
                "Provide at least one session time."
            )

        ext_norm = normalize_name(raw_name)
        erp_str = clean_mobile(row[erp_col]) if erp_col else ""
        mob_str = clean_mobile(row[mob_col]) if mob_col else ""
        ext_display = format_faculty_display(raw_name, mob=mob_str, is_incharge=False)

        key = (date_key, ext_norm)
        if key not in day_records:
            day_records[key] = {
                "ext_name": ext_display,
                "ext_raw_name": raw_name,
                "ext_norm": ext_norm,
                "ext_erp_id": erp_str,
                "date_disp": date_disp,
                "date_key": date_key,
                "s1_time": s1_disp,
                "s1_key": normalize_time_key(s1_disp) if s1_disp else "",
                "s2_time": s2_disp,
                "s2_key": normalize_time_key(s2_disp) if s2_disp else "",
            }
            order_keys.append(key)
        else:
            if s1_disp and not day_records[key]["s1_time"]:
                day_records[key]["s1_time"] = s1_disp
                day_records[key]["s1_key"] = normalize_time_key(s1_disp)
            if s2_disp and not day_records[key]["s2_time"]:
                day_records[key]["s2_time"] = s2_disp
                day_records[key]["s2_key"] = normalize_time_key(s2_disp)
            if erp_str and not day_records[key]["ext_erp_id"]:
                day_records[key]["ext_erp_id"] = erp_str

    by_date: dict[str, list[dict]] = defaultdict(list)
    for k in order_keys:
        rec = day_records[k]
        by_date[rec["date_key"]].append(rec)

    if not by_date:
        raise ValueError("No valid External Examiner records found in File 2 'External Examiner' sheet.")
    return by_date


def _parse_fat_internal_sheet(df_int: pd.DataFrame) -> tuple[list[dict], dict[str, str]]:
    """
    Parse File 2 'Internal Examiner' sheet and sort from HIGHEST rank (4) down to LOWEST rank (1).
    Each Internal Faculty member can be used in ONLY ONE session across ALL days.
    """
    name_col = find_col(df_int.columns, ["facultyname", "internalname", "name"]) or df_int.columns[0]
    rank_col = find_col(df_int.columns, ["rank"]) or df_int.columns[-1]
    erp_col = find_col(df_int.columns, ["erpid", "erp", "empid", "id"])
    mob_col = find_col(df_int.columns, ["mobile", "mob", "phone", "contact"])
    mail_col = find_col(df_int.columns, ["email", "mail"])

    df_int = df_int[df_int[name_col].notna()].copy()
    df_int[name_col] = df_int[name_col].astype(str).str.strip()
    df_int = df_int[df_int[name_col] != ""].copy()
    df_int[rank_col] = pd.to_numeric(df_int[rank_col], errors="coerce").fillna(1).astype(int)
    df_int["Norm_Name"] = df_int[name_col].apply(normalize_name)

    faculty_erp_map: dict[str, str] = {}
    if erp_col:
        for _, f_row in df_int.iterrows():
            erp_str = clean_mobile(f_row[erp_col])
            if erp_str and f_row["Norm_Name"] not in faculty_erp_map:
                faculty_erp_map[f_row["Norm_Name"]] = erp_str

    if erp_col:
        df_int["_erp_num"] = pd.to_numeric(df_int[erp_col], errors="coerce").fillna(999999999)
        df_sorted = df_int.sort_values(
            by=[rank_col, "_erp_num", name_col],
            ascending=[False, True, True],
        ).reset_index(drop=True)
    else:
        df_sorted = df_int.sort_values(
            by=[rank_col, name_col],
            ascending=[False, True],
        ).reset_index(drop=True)

    internals: list[dict] = []
    seen_norms: set[str] = set()
    for _, row in df_sorted.iterrows():
        norm_n = row["Norm_Name"]
        if not norm_n or norm_n in seen_norms:
            continue
        seen_norms.add(norm_n)
        erp_str = clean_mobile(row[erp_col]) if erp_col else faculty_erp_map.get(norm_n, "")
        mob_str = clean_mobile(row[mob_col]) if mob_col else ""
        mail_str = clean_email(row[mail_col]) if mail_col else ""
        internals.append({
            "pi_name": format_faculty_display(row[name_col], mob=mob_str, email=mail_str, is_incharge=True),
            "pi_raw_name": row[name_col],
            "pi_norm": norm_n,
            "pi_erp_id": erp_str,
            "rank": int(row[rank_col]),
        })

    if not internals:
        raise ValueError("No valid faculty found in File 2 'Internal Examiner' sheet.")
    return internals, faculty_erp_map


def _compute_bucket_session_assignments(
    bucket_meta: list[dict],
    counts: list[int],
) -> list[list[tuple[str, str]]]:
    prog_date_session_counts: dict[tuple[str, str], list[int]] = defaultdict(lambda: [0, 0])
    result: list[list[tuple[str, str]]] = []

    for b_idx, bm in enumerate(bucket_meta):
        num_p = counts[b_idx]
        sessions = bm["sessions"]
        if len(sessions) == 1:
            result.append([sessions[0]] * num_p)
        else:
            key = (bm["prog_key"], bm["date_key"])
            assigned: list[tuple[str, str]] = []
            for _ in range(num_p):
                s_idx = 0 if prog_date_session_counts[key][0] <= prog_date_session_counts[key][1] else 1
                prog_date_session_counts[key][s_idx] += 1
                assigned.append(sessions[s_idx])
            result.append(assigned)

    return result


def _can_fit_slots_on_date(
    slots_needed: list[tuple[str, str]],
    ext_records: list[dict],
) -> bool:
    if not slots_needed:
        return True

    avail_nodes: list[tuple[int, str, str]] = []
    for e_idx, rec in enumerate(ext_records):
        if rec["s1_key"]:
            avail_nodes.append((e_idx, "s1", rec["s1_key"]))
        if rec["s2_key"]:
            avail_nodes.append((e_idx, "s2", rec["s2_key"]))

    if len(slots_needed) > len(avail_nodes):
        return False

    adj: list[list[int]] = []
    for t_key, _ in slots_needed:
        opts = [n_idx for n_idx, (_, _, node_t) in enumerate(avail_nodes) if node_t == t_key]
        if not opts:
            return False
        adj.append(opts)

    match_node = [-1] * len(avail_nodes)

    def dfs(u: int, visited: list[bool]) -> bool:
        for v in adj[u]:
            if visited[v]:
                continue
            visited[v] = True
            if match_node[v] == -1 or dfs(match_node[v], visited):
                match_node[v] = u
                return True
        return False

    for u in range(len(slots_needed)):
        visited = [False] * len(avail_nodes)
        if not dfs(u, visited):
            return False

    return True


def calculate_externals_needed_report(
    df_sub: pd.DataFrame,
    prog_schedule_map: dict[tuple[str, str], dict],
    df_ext: pd.DataFrame | None = None,
    df_int: pd.DataFrame | None = None,
) -> tuple[str, bool, int]:
    reg_col = find_col(df_sub.columns, ["registernumber", "regno", "register", "roll"])
    prog_col = find_col(df_sub.columns, ["programme", "program", "branch"])
    type_col = find_col(df_sub.columns, ["projecttype", "category", "type"])

    df_work = df_sub.copy()
    if reg_col:
        df_work = df_work[df_work[reg_col].notna() & (df_work[reg_col].astype(str).str.strip() != "")].reset_index(drop=True)

    df_work["_Prog"] = df_work[prog_col].fillna("General").astype(str).str.strip() if prog_col else "General"
    df_work["_ProjType"] = df_work[type_col].apply(normalize_project_type) if type_col else "In-House"

    type_order = {"In-House": 0, "Off-Campus Internship": 1}
    prog_order = {p: idx for idx, p in enumerate(dict.fromkeys(df_work["_Prog"]))}
    df_work["_p_ord"] = df_work["_Prog"].map(prog_order)
    df_work["_t_ord"] = df_work["_ProjType"].map(type_order).fillna(2)
    df_work = df_work.sort_values(by=["_p_ord", "_t_ord"], kind="mergesort").reset_index(drop=True)

    bucket_groups = list(df_work.groupby(["_Prog", "_ProjType"], sort=False))
    num_buckets = len(bucket_groups)
    bucket_meta = []
    buckets_by_date: dict[str, list[int]] = defaultdict(list)

    for b_idx, ((prog_name, proj_type), g_df) in enumerate(bucket_groups):
        p_key = normalize_prog_key(prog_name)
        t_key = normalize_type_key(proj_type)
        sched_entry = prog_schedule_map.get((p_key, t_key)) or prog_schedule_map.get((p_key, "*"))
        if not sched_entry:
            raise ValueError(
                f"Missing FAT schedule in File 5 for Programme '{prog_name}' ({proj_type})."
            )
        rev_date = sched_entry["date"]
        d_key = normalize_date_key(rev_date)
        bucket_meta.append({
            "b_idx": b_idx,
            "prog_name": prog_name,
            "prog_key": p_key,
            "proj_type": proj_type,
            "level": get_programme_level(prog_name),
            "rev_date": rev_date,
            "date_key": d_key,
            "sessions": sched_entry["sessions"],
            "size": len(g_df),
        })
        buckets_by_date[d_key].append(b_idx)

    ext_by_date = _parse_fat_external_sheet(df_ext) if df_ext is not None else None
    internals_cnt = None
    if df_int is not None:
        internals_list, _ = _parse_fat_internal_sheet(df_int)
        internals_cnt = len(internals_list)

    min_counts = [1] * num_buckets
    min_sess_assign = _compute_bucket_session_assignments(bucket_meta, min_counts)

    planned_counts = list(min_counts)
    if ext_by_date is not None:
        max_int_cap = internals_cnt if internals_cnt is not None else 9999

        def check_date_fit(d_key: str, trial_counts: list[int]) -> bool:
            ext_recs = ext_by_date.get(d_key, [])
            if not ext_recs:
                return False
            sess_assign = _compute_bucket_session_assignments(bucket_meta, trial_counts)
            slots = []
            for bi in buckets_by_date[d_key]:
                for _, st in sess_assign[bi]:
                    slots.append((normalize_time_key(st), bucket_meta[bi]["level"]))
            return _can_fit_slots_on_date(slots, ext_recs)

        two_sess_buckets = [
            i for i in range(num_buckets)
            if len(bucket_meta[i]["sessions"]) == 2 and bucket_meta[i]["size"] >= 2
        ]
        two_sess_buckets.sort(key=lambda i: (-bucket_meta[i]["size"], i))
        for b_idx in two_sess_buckets:
            if sum(planned_counts) >= max_int_cap:
                break
            trial = list(planned_counts)
            trial[b_idx] = 2
            if check_date_fit(bucket_meta[b_idx]["date_key"], trial):
                planned_counts = trial

        while sum(planned_counts) < max_int_cap:
            splittable = [i for i in range(num_buckets) if planned_counts[i] < bucket_meta[i]["size"]]
            if not splittable:
                break
            splittable.sort(
                key=lambda i: (
                    bucket_meta[i]["size"] / planned_counts[i],
                    math.ceil(bucket_meta[i]["size"] / planned_counts[i]),
                    bucket_meta[i]["size"],
                    -i,
                ),
                reverse=True,
            )
            expanded = False
            for cand_idx in splittable:
                trial = list(planned_counts)
                trial[cand_idx] += 1
                if check_date_fit(bucket_meta[cand_idx]["date_key"], trial):
                    planned_counts = trial
                    expanded = True
                    break
            if not expanded:
                break

    planned_sess_assign = _compute_bucket_session_assignments(bucket_meta, planned_counts)

    sorted_d_keys = sorted(
        buckets_by_date.keys(),
        key=lambda dk: date_sort_key(bucket_meta[buckets_by_date[dk][0]]["rev_date"]),
    )

    total_avail_externals_sum = 0
    total_min_externals_sum = 0
    total_rec_externals_sum = 0
    total_shortage_sum = 0
    total_panels_formed_sum = 0
    overall_feasible = True
    day_blocks: list[str] = []

    for day_idx, d_key in enumerate(sorted_d_keys, start=1):
        b_indices = buckets_by_date[d_key]
        disp_date = bucket_meta[b_indices[0]]["rev_date"]
        date_students = sum(bucket_meta[i]["size"] for i in b_indices)
        pg_buckets = sum(1 for i in b_indices if bucket_meta[i]["level"] == "PG")
        ug_buckets = sum(1 for i in b_indices if bucket_meta[i]["level"] == "UG")

        slot_panel_counts: dict[tuple[str, str], int] = defaultdict(int)
        s1_min_panels = 0
        s2_min_panels = 0

        for i in b_indices:
            for s_lbl, s_time in min_sess_assign[i]:
                t_key = normalize_time_key(s_time)
                slot_panel_counts[(s_lbl, t_key)] += 1
                if s_lbl == "Session 1":
                    s1_min_panels += 1
                else:
                    s2_min_panels += 1

        min_panels_date = len(b_indices)
        min_externals_date = max(s1_min_panels, s2_min_panels, math.ceil(min_panels_date / 2))
        rec_panels_date = max(min_panels_date, math.ceil(date_students / 15))
        rec_externals_date = math.ceil(rec_panels_date / 2)

        total_min_externals_sum += min_externals_date
        total_rec_externals_sum += rec_externals_date

        day_lines = [
            f"DAY {day_idx} ({disp_date})  —  Total Students: {date_students} | Groups: {min_panels_date} (PG: {pg_buckets}, UG: {ug_buckets})"
        ]

        if ext_by_date is not None:
            ext_recs = ext_by_date.get(d_key, [])
            avail_exts = len(ext_recs)
            both_sess_exts = sum(1 for r in ext_recs if r["s1_key"] and r["s2_key"])
            s1_only_exts = sum(1 for r in ext_recs if r["s1_key"] and not r["s2_key"])
            s2_only_exts = sum(1 for r in ext_recs if not r["s1_key"] and r["s2_key"])
            max_slot_capacity = both_sess_exts * 2 + s1_only_exts + s2_only_exts

            avail_s1_by_time: dict[str, int] = defaultdict(int)
            avail_s2_by_time: dict[str, int] = defaultdict(int)
            for rec in ext_recs:
                if rec["s1_key"]:
                    avail_s1_by_time[rec["s1_key"]] += 1
                if rec["s2_key"]:
                    avail_s2_by_time[rec["s2_key"]] += 1

            max_slot_short = 0
            for (s_lbl, t_key), req_cnt in slot_panel_counts.items():
                avail_cnt = avail_s1_by_time[t_key] if s_lbl == "Session 1" else avail_s2_by_time[t_key]
                max_slot_short = max(max_slot_short, max(0, req_cnt - avail_cnt))

            count_short = max(0, min_externals_date - avail_exts)
            day_shortage = max(count_short, max_slot_short)

            total_avail_externals_sum += avail_exts
            total_shortage_sum += day_shortage
            if day_shortage > 0:
                overall_feasible = False

            day_panels_formed = sum(planned_counts[i] for i in b_indices)
            total_panels_formed_sum += day_panels_formed
            avg_stud_day = (date_students / day_panels_formed) if day_panels_formed else 0.0

            if both_sess_exts == avail_exts and avail_exts > 0:
                cap_note = f"{avail_exts} x 2 sessions = {max_slot_capacity} max panels"
            else:
                cap_note = f"{both_sess_exts} both-session + {s1_only_exts + s2_only_exts} single-session = {max_slot_capacity} max panels"

            day_lines.append(f"  • Day {day_idx} Examiners Available : {avail_exts} ({cap_note})")
            day_lines.append(f"  • Day {day_idx} Examiners Needed    : {min_externals_date} Minimum (Recommended: {rec_externals_date}) | Shortage: {day_shortage}")
            day_lines.append(f"  • Day {day_idx} Panels Formed       : {day_panels_formed} panels | Avg Students/Panel: {avg_stud_day:.1f}")

            s1_panels_formed = 0
            s2_panels_formed = 0
            s1_students_total = 0
            s2_students_total = 0
            prog_lines: list[str] = []

            for i in b_indices:
                bm = bucket_meta[i]
                p_tot = planned_counts[i]
                sz = bm["size"]
                sess_list = planned_sess_assign[i]
                p_s1 = sum(1 for sl, _ in sess_list if sl == "Session 1")
                p_s2 = sum(1 for sl, _ in sess_list if sl != "Session 1")

                base_q, rem_q = divmod(sz, p_tot)
                panel_sizes = [base_q + (1 if k < rem_q else 0) for k in range(p_tot)]
                st_s1 = sum(panel_sizes[:p_s1])
                st_s2 = sum(panel_sizes[p_s1:])

                s1_panels_formed += p_s1
                s2_panels_formed += p_s2
                s1_students_total += st_s1
                s2_students_total += st_s2

                short_t = "Off-Campus" if bm["proj_type"] == "Off-Campus Internship" else "In-House"
                avg_p = sz / p_tot
                prog_lines.append(
                    f"      - {bm['prog_name']} [{short_t}]: {sz} stud | "
                    f"S1: {p_s1} panel(s) ({st_s1} stud) | "
                    f"S2: {p_s2} panel(s) ({st_s2} stud) | "
                    f"Total: {p_tot} panel(s) ({avg_p:.1f} stud/panel)"
                )

            s1_avg = (s1_students_total / s1_panels_formed) if s1_panels_formed else 0.0
            s2_avg = (s2_students_total / s2_panels_formed) if s2_panels_formed else 0.0
            day_lines.append(
                f"  • Session 1 Formed          : {s1_panels_formed} panel(s) | {s1_students_total} students ({s1_avg:.1f} stud/panel)"
            )
            day_lines.append(
                f"  • Session 2 Formed          : {s2_panels_formed} panel(s) | {s2_students_total} students ({s2_avg:.1f} stud/panel)"
            )
            day_lines.append(f"  • Programme-Wise Breakdown (Day {day_idx}):")
            day_lines.extend(prog_lines)
        else:
            day_lines.append(f"  • Day {day_idx} Examiners Available : N/A (Select File 2 to see exact panels formed)")
            day_lines.append(f"  • Day {day_idx} Examiners Needed    : {min_externals_date} Minimum (Recommended: {rec_externals_date})")
            day_lines.append(f"  • Programme-Wise Students (Day {day_idx}):")
            for i in b_indices:
                bm = bucket_meta[i]
                short_t = "Off-Campus" if bm["proj_type"] == "Off-Campus Internship" else "In-House"
                day_lines.append(f"      - {bm['prog_name']} [{short_t}]: {bm['size']} students")

        day_blocks.append("\n".join(day_lines))

    days_label = (
        "SINGLE DAY"
        if len(sorted_d_keys) == 1
        else ("BOTH DAYS" if len(sorted_d_keys) == 2 else f"ALL {len(sorted_d_keys)} DAYS")
    )

    header_lines = [
        "PRE-ALLOCATION EXTERNAL EXAMINER & PANEL SUMMARY",
        f"Total Students: {len(df_work)}  |  Groups: {len(bucket_meta)}  |  Days: {len(sorted_d_keys)}",
        "=" * 74,
        f"TOTAL EXTERNAL EXAMINERS ({days_label}):",
    ]

    if ext_by_date is not None:
        overall_avg = (len(df_work) / total_panels_formed_sum) if total_panels_formed_sum else 0.0
        header_lines.append(f"  • Total Available : {total_avail_externals_sum} examiner-days ({total_panels_formed_sum} panels formed | Avg: {overall_avg:.1f} stud/panel)")
        header_lines.append(f"  • Total Needed    : {total_min_externals_sum} Minimum (Recommended: {total_rec_externals_sum})")
        header_lines.append(f"  • Total Shortage  : {total_shortage_sum}")
    else:
        header_lines.append("  • Total Available : N/A (File 2 not selected)")
        header_lines.append(f"  • Total Needed    : {total_min_externals_sum} Minimum (Recommended: {total_rec_externals_sum})")
        header_lines.append("  • Total Shortage  : N/A")

    if internals_cnt is not None:
        min_internals_needed = len(bucket_meta)
        int_short = max(0, min_internals_needed - internals_cnt)
        if int_short > 0:
            overall_feasible = False
        header_lines.append("")
        header_lines.append(
            f"INTERNAL EXAMINERS (ALL DAYS): Available = {internals_cnt} | Minimum Needed = {min_internals_needed} | Shortage = {int_short}"
        )

    header_lines.append("=" * 74)
    header_lines.append("")

    footer_lines = [
        "",
        "=" * 74,
        "Rule: 1 External Examiner handles max 2 sessions/day (Session 1 + Session 2).",
    ]

    full_msg = "\n".join(header_lines) + "\n\n".join(day_blocks) + "\n".join(footer_lines)
    return full_msg, overall_feasible, total_min_externals_sum


def _assign_externals_balanced_for_date(
    date_panels: list[dict],
    ext_records: list[dict],
    cumulative_ext_students: dict[str, int],
) -> tuple[list[tuple[dict, str]] | None, bool]:
    if not date_panels:
        return [], False

    num_panels = len(date_panels)
    num_exts = len(ext_records)

    panel_times = [normalize_time_key(p["exam_time"]) for p in date_panels]
    panel_levels = [get_programme_level(p["programme"]) for p in date_panels]
    panel_sizes = [len(p["projects"]) for p in date_panels]
    panel_guides = [
        {normalize_name(proj.get("guide_name", "")) for proj in p["projects"] if proj.get("guide_name", "")}
        for p in date_panels
    ]

    slot_options: list[list[tuple[int, str]]] = []
    for p_idx in range(num_panels):
        t_key = panel_times[p_idx]
        guides = panel_guides[p_idx]
        opts = []
        for e_idx, rec in enumerate(ext_records):
            if rec["ext_norm"] in guides:
                continue
            if rec["s1_key"] and rec["s1_key"] == t_key:
                opts.append((e_idx, "s1"))
            if rec["s2_key"] and rec["s2_key"] == t_key:
                opts.append((e_idx, "s2"))
        if not opts:
            return None, False
        slot_options.append(opts)

    order = sorted(range(num_panels), key=lambda i: (len(slot_options[i]), -panel_sizes[i], i))

    base_loads = [cumulative_ext_students.get(rec["ext_norm"], 0) for rec in ext_records]
    total_students_all_exts = sum(base_loads) + sum(panel_sizes)
    ideal_avg = total_students_all_exts / max(1, num_exts)

    def score_assignment(ext_loads: list[int], same_level_penalties: int):
        spread = max(ext_loads) - min(ext_loads)
        sq_dev = sum((ld - ideal_avg) ** 2 for ld in ext_loads)
        return (same_level_penalties, spread, round(sq_dev, 4))

    best_score = None
    best_choice: list[tuple[dict, str] | None] = [None] * num_panels

    used_sessions: set[tuple[int, str]] = set()
    ext_levels: list[list[str]] = [[] for _ in range(num_exts)]
    ext_loads = list(base_loads)
    current_choice: list[tuple[dict, str] | None] = [None] * num_panels
    nodes_visited = 0
    MAX_NODES = 60000

    def backtrack(pos: int, current_same_lvl: int):
        nonlocal best_score, best_choice, nodes_visited
        if nodes_visited >= MAX_NODES:
            return
        nodes_visited += 1

        if best_score is not None and current_same_lvl > best_score[0]:
            return

        if pos == num_panels:
            sc = score_assignment(ext_loads, current_same_lvl)
            if best_score is None or sc < best_score:
                best_score = sc
                best_choice = list(current_choice)
            return

        p_idx = order[pos]
        lvl = panel_levels[p_idx]
        sz = panel_sizes[p_idx]

        ordered_opts = sorted(
            slot_options[p_idx],
            key=lambda opt: (
                1 if lvl in ext_levels[opt[0]] else 0,
                ext_loads[opt[0]],
                opt[0],
                opt[1],
            ),
        )

        for e_idx, sess_tag in ordered_opts:
            if (e_idx, sess_tag) in used_sessions:
                continue

            added_same = 1 if lvl in ext_levels[e_idx] else 0
            if best_score is not None and (current_same_lvl + added_same) > best_score[0]:
                continue

            used_sessions.add((e_idx, sess_tag))
            ext_levels[e_idx].append(lvl)
            ext_loads[e_idx] += sz
            sess_label = "Session 1" if sess_tag == "s1" else "Session 2"
            current_choice[p_idx] = (ext_records[e_idx], sess_label)

            backtrack(pos + 1, current_same_lvl + added_same)

            used_sessions.remove((e_idx, sess_tag))
            ext_levels[e_idx].pop()
            ext_loads[e_idx] -= sz
            current_choice[p_idx] = None

    backtrack(0, 0)

    if best_score is None:
        return None, False

    used_fallback = best_score[0] > 0
    return best_choice, used_fallback  # type: ignore


def _rebalance_bucket_panels(prog_panels: list[dict]) -> None:
    if len(prog_panels) <= 1:
        return

    def panel_has_guide(panel: dict, guide_norm: str) -> bool:
        if not guide_norm:
            return False
        ie_set = set(filter(None, panel["ie_norm"].split(" & ")))
        pi_set = set(filter(None, panel["pi_norm"].split(" & ")))
        return guide_norm in ie_set or guide_norm in pi_set

    while True:
        prog_panels.sort(key=lambda p: (len(p["projects"]), p["base_panel_no"]))
        least = prog_panels[0]
        most = prog_panels[-1]
        if len(most["projects"]) - len(least["projects"]) <= 1:
            break

        moved = False
        for target in prog_panels[:-1]:
            if len(most["projects"]) - len(target["projects"]) <= 1:
                continue
            for proj_idx in range(len(most["projects"]) - 1, -1, -1):
                proj = most["projects"][proj_idx]
                g_norm = normalize_name(proj.get("guide_name", ""))
                if not panel_has_guide(target, g_norm):
                    target["projects"].append(most["projects"].pop(proj_idx))
                    moved = True
                    break
            if moved:
                break

        if not moved:
            break


def assign_fat_projects_and_panels(
    df_sub: pd.DataFrame,
    df_ext: pd.DataFrame,
    df_int: pd.DataFrame,
    prog_schedule_map: dict[tuple[str, str], dict],
) -> tuple[list[dict], int, list[str], dict[str, str]]:
    """
    Build FAT panels using File 2 (2-sheet Faculty Excel) and File 5 (Programme, Review Date, Session 1, Session 2).
    Also returns combined faculty_erp_map (Internal + External ERP IDs).
    """
    ext_by_date = _parse_fat_external_sheet(df_ext)
    internals, faculty_erp_map = _parse_fat_internal_sheet(df_int)

    for recs in ext_by_date.values():
        for rec in recs:
            if rec.get("ext_erp_id") and rec["ext_norm"] not in faculty_erp_map:
                faculty_erp_map[rec["ext_norm"]] = rec["ext_erp_id"]

    total_ext_unique = len({rec["ext_norm"] for recs in ext_by_date.values() for rec in recs})
    total_faculty = total_ext_unique + len(internals)

    reg_col = find_col(df_sub.columns, ["registernumber", "regno", "register", "roll"])
    name_col = find_col(df_sub.columns, ["studentname", "name"])
    prog_col = find_col(df_sub.columns, ["programme", "program", "branch"])
    type_col = find_col(df_sub.columns, ["projecttype", "category", "type"])
    title_col = find_col(df_sub.columns, ["projecttitle", "papertitle", "title"])
    domain_col = find_col(df_sub.columns, ["domain", "area"])
    guide_col = find_col(df_sub.columns, ["guidename", "gudiename", "guide", "supervisor"])
    guide_erp_col = find_col(df_sub.columns, ["guideerpid", "erpid", "erp"])
    link_col = find_col(df_sub.columns, ["abstractlink", "link", "url"])

    df_sub = df_sub.copy()
    if reg_col:
        df_sub = df_sub[df_sub[reg_col].notna() & (df_sub[reg_col].astype(str).str.strip() != "")].reset_index(drop=True)

    df_sub["Norm_Guide"] = df_sub[guide_col].apply(normalize_name) if guide_col else ""
    df_sub["_Prog"] = df_sub[prog_col].fillna("General").astype(str).str.strip() if prog_col else "General"
    df_sub["_ProjType"] = df_sub[type_col].apply(normalize_project_type) if type_col else "In-House"

    type_order = {"In-House": 0, "Off-Campus Internship": 1}
    prog_order = {p: idx for idx, p in enumerate(dict.fromkeys(df_sub["_Prog"]))}
    df_sub["_p_ord"] = df_sub["_Prog"].map(prog_order)
    df_sub["_t_ord"] = df_sub["_ProjType"].map(type_order).fillna(2)
    df_sub = df_sub.sort_values(by=["_p_ord", "_t_ord"], kind="mergesort").reset_index(drop=True)

    bucket_groups = list(df_sub.groupby(["_Prog", "_ProjType"], sort=False))
    num_buckets = len(bucket_groups)

    if len(internals) < num_buckets:
        raise ValueError(
            f"FAT requires at least {num_buckets} Internal Examiners (1 per Programme/Project-Type group, "
            f"used in only 1 session across all days), but only {len(internals)} exist in File 2 'Internal Examiner' sheet."
        )

    bucket_meta = []
    buckets_by_date: dict[str, list[int]] = defaultdict(list)

    for b_idx, ((prog_name, proj_type), g_df) in enumerate(bucket_groups):
        p_key = normalize_prog_key(prog_name)
        t_key = normalize_type_key(proj_type)
        sched_entry = prog_schedule_map.get((p_key, t_key)) or prog_schedule_map.get((p_key, "*"))
        if not sched_entry:
            raise ValueError(
                f"Missing FAT schedule in File 5 for Programme '{prog_name}' ({proj_type})."
            )
        rev_date = sched_entry["date"]
        sessions = sched_entry["sessions"]
        d_key = normalize_date_key(rev_date)
        lvl = get_programme_level(prog_name)
        bucket_meta.append({
            "b_idx": b_idx,
            "prog_name": prog_name,
            "prog_key": p_key,
            "proj_type": proj_type,
            "level": lvl,
            "rev_date": rev_date,
            "date_key": d_key,
            "sessions": sessions,
            "size": len(g_df),
            "g_df": g_df,
        })
        buckets_by_date[d_key].append(b_idx)

    counts = [1] * num_buckets

    def check_date_slots_fit(d_key: str, trial_counts: list[int]) -> bool:
        ext_recs = ext_by_date.get(d_key, [])
        if not ext_recs:
            return False
        sess_assignments = _compute_bucket_session_assignments(bucket_meta, trial_counts)
        slots = []
        for b_idx in buckets_by_date[d_key]:
            bm = bucket_meta[b_idx]
            for _, s_time in sess_assignments[b_idx]:
                slots.append((normalize_time_key(s_time), bm["level"]))
        return _can_fit_slots_on_date(slots, ext_recs)

    for d_key, b_indices in buckets_by_date.items():
        if not check_date_slots_fit(d_key, counts):
            sample_date = bucket_meta[b_indices[0]]["rev_date"]
            details = ", ".join(
                f"{bucket_meta[i]['prog_name']} [{bucket_meta[i]['level']}] ({' & '.join(t for _, t in bucket_meta[i]['sessions'])})"
                for i in b_indices
            )
            raise ValueError(
                f"Insufficient External Examiner session slots on {sample_date} for: {details}.\n"
                "Verify that External Examiners in File 2 have matching Date and Session 1 / Session 2 times from File 5."
            )

    two_session_buckets = [
        i for i in range(num_buckets)
        if len(bucket_meta[i]["sessions"]) == 2 and bucket_meta[i]["size"] >= 2
    ]
    two_session_buckets.sort(key=lambda i: (-bucket_meta[i]["size"], i))
    for b_idx in two_session_buckets:
        if sum(counts) >= len(internals):
            break
        trial = list(counts)
        trial[b_idx] = 2
        d_key = bucket_meta[b_idx]["date_key"]
        if check_date_slots_fit(d_key, trial):
            counts = trial

    while sum(counts) < len(internals):
        splittable = [i for i in range(num_buckets) if counts[i] < bucket_meta[i]["size"]]
        if not splittable:
            break

        splittable.sort(
            key=lambda i: (
                bucket_meta[i]["size"] / counts[i],
                math.ceil(bucket_meta[i]["size"] / counts[i]),
                bucket_meta[i]["size"],
                -i,
            ),
            reverse=True,
        )

        expanded = False
        for candidate_idx in splittable:
            trial = list(counts)
            trial[candidate_idx] += 1
            d_key = bucket_meta[candidate_idx]["date_key"]
            if check_date_slots_fit(d_key, trial):
                counts = trial
                expanded = True
                break

        if not expanded:
            break

    final_sess_assignments = _compute_bucket_session_assignments(bucket_meta, counts)
    all_scheduled_panels: list[dict] = []
    panel_seq = 1

    for bm in bucket_meta:
        b_idx = bm["b_idx"]
        prog_name = bm["prog_name"]
        proj_type = bm["proj_type"]
        rev_date = bm["rev_date"]
        g_df = bm["g_df"].copy()
        num_p = counts[b_idx]
        panel_sessions = final_sess_assignments[b_idx]

        prog_panels = []
        for p_local_idx in range(num_p):
            sess_label, sess_time = panel_sessions[p_local_idx]
            prog_panels.append({
                "panel_no": 0,
                "base_panel_no": panel_seq,
                "venue": "TBD",
                "ie_name": "",
                "ie_norm": "",
                "ie_erp_id": "",
                "pi_name": "",
                "pi_norm": "",
                "pi_erp_id": "",
                "programme": prog_name,
                "project_type": proj_type,
                "exam_date": rev_date,
                "exam_time": sess_time,
                "session_name": sess_label,
                "projects": [],
            })
            panel_seq += 1

        sort_cols = [c for c in [guide_col, reg_col] if c]
        if sort_cols:
            g_df = g_df.sort_values(by=sort_cols).reset_index(drop=True)

        if guide_col:
            guide_counts = g_df["Norm_Guide"].value_counts()
            g_df["_g_freq"] = g_df["Norm_Guide"].map(guide_counts).fillna(0)
            g_df = g_df.sort_values(
                by=["_g_freq", guide_col, reg_col] if reg_col else ["_g_freq", guide_col],
                ascending=[False] + [True] * (2 if reg_col else 1),
            ).reset_index(drop=True)

        for idx, row in g_df.iterrows():
            chosen = min(prog_panels, key=lambda p: (len(p["projects"]), p["base_panel_no"]))

            raw_guide = str(row[guide_col]).strip().upper() if guide_col and pd.notna(row[guide_col]) else ""
            raw_erp = (
                clean_mobile(row[guide_erp_col])
                if guide_erp_col and pd.notna(row[guide_erp_col])
                else ""
            )
            if not raw_erp and row["Norm_Guide"]:
                raw_erp = faculty_erp_map.get(row["Norm_Guide"], "")

            guide_display = (
                f"{raw_guide} ({raw_erp})"
                if (raw_guide and raw_erp and f"({raw_erp})" not in raw_guide)
                else raw_guide
            )

            chosen["projects"].append({
                "programme": prog_name,
                "reg_no": str(row[reg_col]).strip() if reg_col and pd.notna(row[reg_col]) else f"STU{idx+1:04d}",
                "student_name": str(row[name_col]).strip().upper() if name_col and pd.notna(row[name_col]) else "",
                "project_type": proj_type,
                "project_title": str(row[title_col]).strip() if title_col and pd.notna(row[title_col]) else "",
                "domain": str(row[domain_col]).strip() if domain_col and pd.notna(row[domain_col]) else "",
                "guide_name": guide_display,
                "guide_erp_id": raw_erp,
                "abstract_link": str(row[link_col]).strip() if link_col and pd.notna(row[link_col]) else "",
            })

        _rebalance_bucket_panels(prog_panels)
        for p in prog_panels:
            p["projects"].sort(key=lambda item: item["reg_no"])

        active_panels = [p for p in prog_panels if len(p["projects"]) > 0]
        active_panels.sort(key=lambda p: (time_sort_key(p["exam_time"]), p["base_panel_no"]))
        all_scheduled_panels.extend(active_panels)

    panels_by_date: dict[str, list[dict]] = defaultdict(list)
    for panel in all_scheduled_panels:
        panels_by_date[normalize_date_key(panel["exam_date"])].append(panel)

    sorted_date_keys = sorted(
        panels_by_date.keys(),
        key=lambda dk: date_sort_key(panels_by_date[dk][0]["exam_date"]),
    )

    cumulative_ext_students: dict[str, int] = defaultdict(int)
    fallback_notes: list[str] = []

    for d_key in sorted_date_keys:
        d_panels = panels_by_date[d_key]
        matched, used_fallback = _assign_externals_balanced_for_date(
            d_panels,
            ext_by_date[d_key],
            cumulative_ext_students,
        )
        if matched is None:
            raise ValueError(
                f"Failed to assign External Examiners without guide conflicts on date {d_panels[0]['exam_date']}."
            )
        if used_fallback:
            fallback_notes.append(
                f"Date {d_panels[0]['exam_date']}: Worst-case fallback applied (allowed both sessions as UG or both PG for an External Examiner)."
            )
        for panel, (ext_rec, ext_sess_label) in zip(d_panels, matched):
            panel["ie_name"] = ext_rec["ext_name"]
            panel["ie_norm"] = ext_rec["ext_norm"]
            panel["ie_erp_id"] = ext_rec.get("ext_erp_id", "")
            if not panel["session_name"]:
                panel["session_name"] = ext_sess_label
            cumulative_ext_students[ext_rec["ext_norm"]] += len(panel["projects"])

    all_scheduled_panels.sort(key=lambda p: (date_sort_key(p["exam_date"]), time_sort_key(p["exam_time"]), p["base_panel_no"]))
    rank_order_indices = sorted(
        range(len(all_scheduled_panels)),
        key=lambda i: (-len(all_scheduled_panels[i]["projects"]), i),
    )

    used_internal_norms: set[str] = set()
    panel_guides_list = [
        {normalize_name(proj.get("guide_name", "")) for proj in p["projects"] if proj.get("guide_name", "")}
        for p in all_scheduled_panels
    ]

    for p_idx in rank_order_indices:
        panel = all_scheduled_panels[p_idx]
        p_guides = panel_guides_list[p_idx]

        chosen_int = next(
            (
                item
                for item in internals
                if item["pi_norm"] not in used_internal_norms
                and item["pi_norm"] not in p_guides
                and item["pi_norm"] not in panel["ie_norm"].split(" & ")
            ),
            None,
        )

        if chosen_int is None:
            for candidate in internals:
                if candidate["pi_norm"] in used_internal_norms:
                    continue
                if candidate["pi_norm"] in p_guides or candidate["pi_norm"] in panel["ie_norm"].split(" & "):
                    for prev_idx, prev_panel in enumerate(all_scheduled_panels):
                        if not prev_panel["pi_norm"]:
                            continue
                        prev_guides = panel_guides_list[prev_idx]
                        if (
                            candidate["pi_norm"] not in prev_guides
                            and candidate["pi_norm"] not in prev_panel["ie_norm"].split(" & ")
                            and prev_panel["pi_norm"] not in p_guides
                            and prev_panel["pi_norm"] not in panel["ie_norm"].split(" & ")
                        ):
                            panel["pi_name"] = prev_panel["pi_name"]
                            panel["pi_norm"] = prev_panel["pi_norm"]
                            panel["pi_erp_id"] = prev_panel.get("pi_erp_id", "")
                            prev_panel["pi_name"] = candidate["pi_name"]
                            prev_panel["pi_norm"] = candidate["pi_norm"]
                            prev_panel["pi_erp_id"] = candidate.get("pi_erp_id", "")
                            used_internal_norms.add(candidate["pi_norm"])
                            chosen_int = candidate
                            break
                if chosen_int is not None:
                    break

        if chosen_int is None:
            raise ValueError(
                f"Unable to assign a conflict-free Internal Examiner to {panel['programme']} - {panel['project_type']} "
                f"on {panel['exam_date']}. Add more Internal Examiners to File 2 Sheet 2."
            )

        if not panel["pi_norm"]:
            used_internal_norms.add(chosen_int["pi_norm"])
            panel["pi_name"] = chosen_int["pi_name"]
            panel["pi_norm"] = chosen_int["pi_norm"]
            panel["pi_erp_id"] = chosen_int.get("pi_erp_id", "")

    for idx, panel in enumerate(all_scheduled_panels, start=1):
        panel["panel_no"] = idx

    return all_scheduled_panels, total_faculty, fallback_notes, faculty_erp_map


def assign_rooms_by_date_slot(panels: list[dict], rooms: list[str]) -> None:
    if not rooms:
        raise ValueError("Room List is empty. Add at least one valid room.")
    slot_groups: dict[tuple[str, str], list[dict]] = defaultdict(list)
    for panel in panels:
        slot_groups[normalize_slot_key(panel["exam_date"], panel["exam_time"])].append(panel)
    for slot_panels in slot_groups.values():
        slot_panels.sort(key=lambda item: item["panel_no"])
        if len(slot_panels) > len(rooms):
            sample = slot_panels[0]
            raise ValueError(
                f"Room shortage on {sample['exam_date']} at {sample['exam_time']}: "
                f"{len(slot_panels)} panels require separate rooms, but only {len(rooms)} rooms are available."
            )
        for idx, panel in enumerate(slot_panels):
            panel["venue"] = rooms[idx]


def detect_fat_conflicts(panels: list[dict]) -> list[str]:
    issues = []
    faculty_slots = defaultdict(list)
    room_slots = defaultdict(list)
    ext_day_entries = defaultdict(list)
    internal_global_panels = defaultdict(list)

    for panel in panels:
        slot = normalize_slot_key(panel.get("exam_date", ""), panel.get("exam_time", ""))
        date_key = slot[0]
        level = get_programme_level(panel.get("programme", ""))
        ie = panel.get("ie_norm", "").strip()
        pi = panel.get("pi_norm", "").strip()

        if ie and pi:
            ie_names = set(filter(None, ie.split(" & ")))
            pi_names = set(filter(None, pi.split(" & ")))
            if ie_names & pi_names:
                issues.append(f"Panel {panel['panel_no']}: External Examiner and Panel In-charge overlap.")
            assigned_names = ie_names | pi_names
            for project in panel.get("projects", []):
                guide = normalize_name(project.get("guide_name", ""))
                if guide and guide in assigned_names:
                    issues.append(
                        f"Panel {panel['panel_no']}: Guide '{guide}' is assigned to their own project ({project.get('reg_no', '')})."
                    )

        for person in filter(None, ie.split(" & ")):
            faculty_slots[(slot, person)].append((panel["panel_no"], "External Examiner"))
            ext_day_entries[(date_key, person)].append((panel["panel_no"], level))

        for person in filter(None, pi.split(" & ")):
            faculty_slots[(slot, person)].append((panel["panel_no"], "Panel In-charge"))
            internal_global_panels[person].append(panel["panel_no"])

        venue = str(panel.get("venue", "")).strip()
        if venue and venue.upper() != "TBD":
            room_slots[(slot, venue.casefold())].append(panel["panel_no"])

    for (slot, person), assignments in faculty_slots.items():
        panel_ids = sorted({a[0] for a in assignments})
        if len(panel_ids) > 1:
            issues.append(f"Faculty '{person}' is assigned to multiple panels in the same slot: {panel_ids}.")

    for (slot, room), panel_ids in room_slots.items():
        if len(panel_ids) > 1:
            issues.append(f"Room '{room}' is double-booked in the same slot by panels {panel_ids}.")

    for (date_key, person), entries in ext_day_entries.items():
        if len(entries) > 2:
            issues.append(f"External Examiner '{person}' has {len(entries)} sessions on {date_key} (max 2).")

    for person, p_ids in internal_global_panels.items():
        if len(p_ids) > 1:
            issues.append(
                f"Internal Examiner '{person}' is used in {len(p_ids)} sessions ({p_ids}); "
                "must be used in only 1 session across all days."
            )

    return issues


def build_examiner_summary_df(
    panels: list[dict],
    role: str = "internal",
    erp_map: dict[str, str] | None = None,
) -> pd.DataFrame:
    """
    Build Examiner Summary table with columns:
    S.NO, ERP ID, NAME, PANEL COUNT, PANEL NUMBER, TOTAL STUDENTS
    for either 'internal' (Panel In-charge) or 'external' (External Examiner),
    sorted naturally by examiner NAME (e.g. EXTERNAL 1, EXTERNAL 2, ..., EXTERNAL 10).
    """
    erp_map = erp_map or {}
    if role == "external":
        raw_field, norm_field, erp_field = "ie_name", "ie_norm", "ie_erp_id"
    else:
        raw_field, norm_field, erp_field = "pi_name", "pi_norm", "pi_erp_id"

    data_map: dict[str, dict] = {}
    for panel in panels:
        p_no = int(panel["panel_no"])
        stud_cnt = len(panel.get("projects", []))
        raw_parts = [x.strip() for x in str(panel.get(raw_field, "")).split(" & ") if x.strip()]
        norm_parts = [x.strip() for x in str(panel.get(norm_field, "")).split(" & ") if x.strip()]
        direct_erp = str(panel.get(erp_field, "")).strip()

        for idx, n_name in enumerate(norm_parts):
            if not n_name:
                continue
            raw_label = raw_parts[idx] if idx < len(raw_parts) else n_name
            clean_name = re.sub(r"\([^)]*\)", "", raw_label).strip() or n_name
            erp_id = direct_erp if (idx == 0 and direct_erp) else erp_map.get(n_name, "")

            if n_name not in data_map:
                data_map[n_name] = {
                    "ERP ID": erp_id or erp_map.get(n_name, "") or "-",
                    "NAME": clean_name,
                    "panels": [],
                    "TOTAL STUDENTS": 0,
                }
            elif data_map[n_name]["ERP ID"] == "-" and erp_id:
                data_map[n_name]["ERP ID"] = erp_id

            data_map[n_name]["panels"].append(p_no)
            data_map[n_name]["TOTAL STUDENTS"] += stud_cnt

    rows = []
    for s_no, (_, info) in enumerate(
        sorted(data_map.items(), key=lambda x: natural_sort_key(x[1]["NAME"])),
        start=1,
    ):
        sorted_panels = sorted(set(info["panels"]))
        rows.append({
            "S.NO": s_no,
            "ERP ID": info["ERP ID"],
            "NAME": info["NAME"],
            "PANEL COUNT": len(sorted_panels),
            "PANEL NUMBER": ", ".join(f"P-{p}" for p in sorted_panels),
            "TOTAL STUDENTS": info["TOTAL STUDENTS"],
        })

    return pd.DataFrame(
        rows,
        columns=["S.NO", "ERP ID", "NAME", "PANEL COUNT", "PANEL NUMBER", "TOTAL STUDENTS"],
    )


def build_external_session_summary(panels: list[dict]) -> pd.DataFrame:
    rows = []
    for p in panels:
        lvl = get_programme_level(p["programme"])
        short_type = "Off-Campus" if p["project_type"] == "Off-Campus Internship" else "In-House"
        sess_tag = p.get("session_name", "")
        sess_time_disp = f"{sess_tag} ({p['exam_time']})" if sess_tag else p["exam_time"]
        rows.append({
            "Exam_Date": p["exam_date"],
            "Exam_Time": p["exam_time"],
            "Session_Name": sess_tag or "-",
            "Session_Time": sess_time_disp,
            "External_Examiner": p["ie_name"],
            "Level": lvl,
            "Panel_Programme": f"P-{p['panel_no']} ({p['programme']} - {short_type})",
            "Students_Allotted": len(p.get("projects", [])),
            "_d_sort": date_sort_key(p["exam_date"]),
            "_t_sort": time_sort_key(p["exam_time"]),
            "_e_sort": natural_sort_key(p["ie_name"]),
            "_p_no": p["panel_no"],
        })

    rows.sort(key=lambda r: (r["_d_sort"], r["_t_sort"], r["_e_sort"], r["_p_no"]))
    for r in rows:
        r.pop("_d_sort", None)
        r.pop("_t_sort", None)
        r.pop("_e_sort", None)
        r.pop("_p_no", None)

    return pd.DataFrame(
        rows,
        columns=[
            "Exam_Date",
            "Exam_Time",
            "Session_Name",
            "Session_Time",
            "External_Examiner",
            "Level",
            "Panel_Programme",
            "Students_Allotted",
        ],
    )


def build_external_total_balance_summary(panels: list[dict]) -> pd.DataFrame:
    ext_map = defaultdict(lambda: {
        "External_Examiner": "",
        "Sessions": 0,
        "UG_Sessions": 0,
        "PG_Sessions": 0,
        "Panels": [],
        "Total_Students": 0,
    })
    for p in panels:
        norm = p["ie_norm"]
        lvl = get_programme_level(p["programme"])
        item = ext_map[norm]
        item["External_Examiner"] = p["ie_name"]
        item["Sessions"] += 1
        if lvl == "PG":
            item["PG_Sessions"] += 1
        else:
            item["UG_Sessions"] += 1
        s_tag = p.get("session_name", "")
        tag_str = f"{s_tag}-" if s_tag else ""
        item["Panels"].append(f"P-{p['panel_no']} ({tag_str}{lvl}:{len(p['projects'])})")
        item["Total_Students"] += len(p["projects"])

    rows = []
    for _, data in sorted(ext_map.items(), key=lambda kv: natural_sort_key(kv[1]["External_Examiner"])):
        rows.append({
            "External_Examiner": data["External_Examiner"],
            "Sessions": data["Sessions"],
            "UG_PG_Split": f"UG: {data['UG_Sessions']} | PG: {data['PG_Sessions']}",
            "Session_Breakdown": ", ".join(data["Panels"]),
            "Total_Students": data["Total_Students"],
        })
    return pd.DataFrame(
        rows,
        columns=["External_Examiner", "Sessions", "UG_PG_Split", "Session_Breakdown", "Total_Students"],
    )


def build_faculty_workload(panels: list[dict]) -> pd.DataFrame:
    workload = defaultdict(lambda: {"External_Panels": 0, "Internal_Incharge_Panels": 0, "Students_Projects": 0, "Panel_Numbers": []})
    for panel in panels:
        for person in filter(None, panel.get("ie_norm", "").split(" & ")):
            item = workload[person]
            item["External_Panels"] += 1
            item["Students_Projects"] += len(panel.get("projects", []))
            item["Panel_Numbers"].append(panel["panel_no"])
        for person in filter(None, panel.get("pi_norm", "").split(" & ")):
            item = workload[person]
            item["Internal_Incharge_Panels"] += 1
            item["Students_Projects"] += len(panel.get("projects", []))
            item["Panel_Numbers"].append(panel["panel_no"])
    rows = []
    for name, data in sorted(workload.items(), key=lambda kv: natural_sort_key(kv[0])):
        rows.append({
            "Faculty_Name": name,
            **data,
            "Total_Sessions": data["External_Panels"] + data["Internal_Incharge_Panels"],
            "Panel_Numbers": ", ".join(map(str, sorted(set(data["Panel_Numbers"])))),
        })
    return pd.DataFrame(
        rows,
        columns=["Faculty_Name", "External_Panels", "Internal_Incharge_Panels", "Total_Sessions", "Students_Projects", "Panel_Numbers"],
    )


# =====================================================================
# 4. PDF, WORD (.DOCX) & EXCEL EXPORTERS
# =====================================================================

class PanelSchedulePDF(FPDF):
    def __init__(self, logo_img: Image.Image, semester: str, exam_title: str, subtitle_tag: str = "", *args, **kwargs):
        super().__init__(*args, **kwargs)
        self.logo_img = logo_img
        self.semester = semester
        self.exam_title = exam_title
        self.subtitle_tag = subtitle_tag

        img_w, img_h = self.logo_img.size
        self.logo_w = 68
        self.logo_h = self.logo_w * (img_h / img_w)
        self.header_bottom_y = 7 + self.logo_h + 3 + (23 if self.subtitle_tag else 18)

    def header(self):
        logo_y = 7
        logo_x = (210 - self.logo_w) / 2
        self.image(self.logo_img, x=logo_x, y=logo_y, w=self.logo_w)
        self.set_y(logo_y + self.logo_h + 3)

        self.set_font("Helvetica", "B", 10)
        self.set_text_color(40, 40, 40)
        self.cell(0, 5, "School of Computer Science Engineering and Information Systems (SCORE)", new_x=XPos.LMARGIN, new_y=YPos.NEXT, align="C")
        self.set_font("Helvetica", "", 9.5)
        self.cell(0, 5, safe_str(self.semester), new_x=XPos.LMARGIN, new_y=YPos.NEXT, align="C")
        self.set_font("Helvetica", "B", 10)
        self.cell(0, 5, safe_str(self.exam_title), new_x=XPos.LMARGIN, new_y=YPos.NEXT, align="C")

        if self.subtitle_tag:
            self.set_font("Helvetica", "B", 9.5)
            self.set_text_color(30, 58, 138)
            self.cell(0, 5, safe_str(self.subtitle_tag), new_x=XPos.LMARGIN, new_y=YPos.NEXT, align="C")
        self.ln(3)

    def footer(self):
        self.set_y(-12)
        self.set_font("Helvetica", "I", 8)
        self.set_text_color(110, 110, 110)
        self.cell(0, 8, f"Page {self.page_no()}", align="C")


def _pdf_draw_examiner_summary_table(pdf: PanelSchedulePDF, title: str, df: pd.DataFrame, banner_rgb: tuple, hdr_rgb: tuple):
    pdf.ln(6)
    if pdf.get_y() > 240:
        pdf.add_page()

    pdf.set_fill_color(*banner_rgb)
    pdf.set_text_color(255, 255, 255)
    pdf.set_font("Helvetica", "B", 9.0)
    pdf.cell(190, 7.5, title, new_x=XPos.LMARGIN, new_y=YPos.NEXT, align="C", fill=True)
    pdf.ln(1)

    widths = [12, 24, 66, 22, 42, 24]
    headers = ["S.NO", "ERP ID", "NAME", "PANEL COUNT", "PANEL NUMBER", "TOTAL STUDENTS"]
    aligns = ["C", "C", "L", "C", "C", "C"]

    pdf.set_fill_color(*hdr_rgb)
    pdf.set_text_color(15, 23, 42)
    pdf.set_font("Helvetica", "B", 7.3)
    for w, h in zip(widths, headers):
        pdf.cell(w, 7, h, border=1, align="C", fill=True)
    pdf.ln()

    pdf.set_font("Helvetica", "", 7.6)
    for idx, row in df.iterrows():
        vals = [
            str(row["S.NO"]),
            safe_str(row["ERP ID"]),
            safe_str(row["NAME"]),
            str(row["PANEL COUNT"]),
            safe_str(row["PANEL NUMBER"]),
            str(row["TOTAL STUDENTS"]),
        ]
        max_lines = max(len(pdf.multi_cell(w - 2, 4.1, val, dry_run=True, output="LINES")) for w, val in zip(widths, vals))
        row_h = max(6.5, max_lines * 4.1 + 2)
        if pdf.get_y() + row_h > 275:
            pdf.add_page()
            pdf.set_fill_color(*hdr_rgb)
            pdf.set_font("Helvetica", "B", 7.3)
            for w, h in zip(widths, headers):
                pdf.cell(w, 7, h, border=1, align="C", fill=True)
            pdf.ln()
            pdf.set_font("Helvetica", "", 7.6)

        bg = (248, 250, 252) if idx % 2 == 1 else (255, 255, 255)
        pdf.set_fill_color(*bg)
        y_start = pdf.get_y()
        x_curr = 10
        for w, val, al in zip(widths, vals, aligns):
            pdf.rect(x_curr, y_start, w, row_h, style="DF")
            pdf.set_xy(x_curr + 1, y_start + 1)
            pdf.multi_cell(w - 2, 4.1, val, align=al)
            x_curr += w
        pdf.set_y(y_start + row_h)


def export_summary_pdf(
    panels: list[dict],
    summary_df: pd.DataFrame,
    ext_session_df: pd.DataFrame,
    ext_balance_df: pd.DataFrame,
    room_summary_df: pd.DataFrame,
    internal_summary_df: pd.DataFrame,
    external_summary_df: pd.DataFrame,
    total_projects: int,
    total_faculty: int,
    total_rooms: int,
    logo_img: Image.Image,
    semester: str,
    exam_title: str,
    output_path: str,
):
    inhouse_cnt = sum(len(p["projects"]) for p in panels if p["project_type"] == "In-House")
    offcampus_cnt = sum(len(p["projects"]) for p in panels if p["project_type"] == "Off-Campus Internship")
    pg_cnt = sum(len(p["projects"]) for p in panels if get_programme_level(p["programme"]) == "PG")
    ug_cnt = sum(len(p["projects"]) for p in panels if get_programme_level(p["programme"]) == "UG")

    pdf = PanelSchedulePDF(
        logo_img=logo_img,
        semester=semester,
        exam_title=exam_title,
        subtitle_tag="ADMINISTRATIVE PROGRAMME, EXTERNAL SESSION (UG/PG) & BALANCED LOAD SUMMARY",
        orientation="P",
        unit="mm",
        format="A4",
    )
    pdf.set_top_margin(pdf.header_bottom_y)
    pdf.set_auto_page_break(auto=True, margin=15)
    pdf.add_page()

    pdf.set_fill_color(30, 58, 138)
    pdf.set_text_color(255, 255, 255)
    pdf.set_font("Helvetica", "B", 8.2)
    pdf.cell(
        190,
        8,
        f"TOTAL: {total_projects} STUDENTS (UG: {ug_cnt} | PG: {pg_cnt} | In-House: {inhouse_cnt} | Off-Campus: {offcampus_cnt})  |  "
        f"{len(panels)} PANELS  |  {total_rooms} ROOMS",
        new_x=XPos.LMARGIN,
        new_y=YPos.NEXT,
        align="C",
        fill=True,
    )
    pdf.ln(2)

    sum_widths = [12, 18, 22, 28, 22, 38, 39, 11]
    sum_headers = ["Panel", "Prog.", "Project Type", "Date & Session", "Venue", "External Examiner", "Panel In-charge", "Stud."]

    pdf.set_fill_color(219, 234, 254)
    pdf.set_text_color(15, 23, 42)
    pdf.set_font("Helvetica", "B", 7.0)
    for w, h in zip(sum_widths, sum_headers):
        pdf.cell(w, 7, h, border=1, align="C", fill=True)
    pdf.ln()

    line_h = 3.9
    for idx, r in summary_df.iterrows():
        sess_prefix = f"{r['Session']}: " if r.get("Session") else ""
        vals = [
            f"P-{r['Panel_No']}",
            safe_str(r["Programme"]),
            safe_str(r["Project_Type"]),
            safe_str(f"{r['Exam_Date']}\n{sess_prefix}{r['Exam_Time']}"),
            safe_str(f"{r['Venue']}"),
            safe_str(r["External_Examiner"]),
            safe_str(r["Panel_Incharge"]),
            str(r["Number_of_Projects_Assigned"]),
        ]
        aligns = ["C", "C", "C", "C", "C", "L", "L", "C"]

        pdf.set_font("Helvetica", "", 7.0)
        max_lines = max(len(pdf.multi_cell(w - 2, line_h, val, dry_run=True, output="LINES")) for w, val in zip(sum_widths, vals))
        row_h = max(7, max_lines * line_h + 2)

        if pdf.get_y() + row_h > 275:
            pdf.add_page()
            pdf.set_fill_color(219, 234, 254)
            pdf.set_font("Helvetica", "B", 7.0)
            for w, h in zip(sum_widths, sum_headers):
                pdf.cell(w, 7, h, border=1, align="C", fill=True)
            pdf.ln()
            pdf.set_font("Helvetica", "", 7.0)

        bg = (248, 250, 252) if idx % 2 == 1 else (255, 255, 255)
        pdf.set_fill_color(*bg)
        y_start = pdf.get_y()
        x_curr = 10
        for w, val, al in zip(sum_widths, vals, aligns):
            pdf.rect(x_curr, y_start, w, row_h, style="DF")
            pdf.set_xy(x_curr + 1, y_start + 1)
            pdf.multi_cell(w - 2, line_h, val, align=al)
            x_curr += w
        pdf.set_y(y_start + row_h)

    pdf.ln(6)
    if pdf.get_y() > 240:
        pdf.add_page()

    pdf.set_fill_color(88, 28, 135)
    pdf.set_text_color(255, 255, 255)
    pdf.set_font("Helvetica", "B", 9.0)
    pdf.cell(
        190,
        7.5,
        "EXTERNAL EXAMINER DATE & SESSION-WISE SUMMARY (UG / PG & STUDENTS ALLOTTED)",
        new_x=XPos.LMARGIN,
        new_y=YPos.NEXT,
        align="C",
        fill=True,
    )
    pdf.ln(1)

    ext_widths = [24, 38, 52, 16, 40, 20]
    ext_headers = ["Date", "Session & Time", "External Examiner", "UG / PG", "Panel & Programme", "Students"]

    pdf.set_fill_color(243, 232, 255)
    pdf.set_text_color(15, 23, 42)
    pdf.set_font("Helvetica", "B", 7.5)
    for w, h in zip(ext_widths, ext_headers):
        pdf.cell(w, 7, h, border=1, align="C", fill=True)
    pdf.ln()

    for idx, er in ext_session_df.iterrows():
        vals = [
            safe_str(er["Exam_Date"]),
            safe_str(er["Session_Time"]),
            safe_str(er["External_Examiner"]),
            safe_str(er["Level"]),
            safe_str(er["Panel_Programme"]),
            str(er["Students_Allotted"]),
        ]
        aligns = ["C", "C", "L", "C", "L", "C"]
        pdf.set_font("Helvetica", "", 7.4)
        max_lines = max(len(pdf.multi_cell(w - 2, 4.0, val, dry_run=True, output="LINES")) for w, val in zip(ext_widths, vals))
        row_h = max(6.8, max_lines * 4.0 + 2)

        if pdf.get_y() + row_h > 275:
            pdf.add_page()
            pdf.set_fill_color(243, 232, 255)
            pdf.set_font("Helvetica", "B", 7.5)
            for w, h in zip(ext_widths, ext_headers):
                pdf.cell(w, 7, h, border=1, align="C", fill=True)
            pdf.ln()
            pdf.set_font("Helvetica", "", 7.4)

        bg = (248, 250, 252) if idx % 2 == 1 else (255, 255, 255)
        pdf.set_fill_color(*bg)
        y_start = pdf.get_y()
        x_curr = 10
        for w, val, al in zip(ext_widths, vals, aligns):
            pdf.rect(x_curr, y_start, w, row_h, style="DF")
            pdf.set_xy(x_curr + 1, y_start + 1)
            pdf.multi_cell(w - 2, 4.0, val, align=al)
            x_curr += w
        pdf.set_y(y_start + row_h)

    pdf.ln(6)
    if pdf.get_y() > 240:
        pdf.add_page()

    pdf.set_fill_color(126, 34, 206)
    pdf.set_text_color(255, 255, 255)
    pdf.set_font("Helvetica", "B", 9.0)
    pdf.cell(
        190,
        7.5,
        "EXTERNAL EXAMINER BALANCED STUDENT LOAD SUMMARY",
        new_x=XPos.LMARGIN,
        new_y=YPos.NEXT,
        align="C",
        fill=True,
    )
    pdf.ln(1)

    bal_widths = [54, 18, 28, 66, 24]
    bal_headers = ["External Examiner", "Sessions", "UG / PG Split", "Session Breakdown (Students)", "Total Students"]
    pdf.set_fill_color(237, 233, 254)
    pdf.set_text_color(15, 23, 42)
    pdf.set_font("Helvetica", "B", 7.5)
    for w, h in zip(bal_widths, bal_headers):
        pdf.cell(w, 7, h, border=1, align="C", fill=True)
    pdf.ln()

    for idx, br in ext_balance_df.iterrows():
        vals = [
            safe_str(br["External_Examiner"]),
            str(br["Sessions"]),
            safe_str(br["UG_PG_Split"]),
            safe_str(br["Session_Breakdown"]),
            str(br["Total_Students"]),
        ]
        aligns = ["L", "C", "C", "L", "C"]
        pdf.set_font("Helvetica", "", 7.4)
        max_lines = max(len(pdf.multi_cell(w - 2, 4.0, val, dry_run=True, output="LINES")) for w, val in zip(bal_widths, vals))
        row_h = max(6.8, max_lines * 4.0 + 2)
        if pdf.get_y() + row_h > 275:
            pdf.add_page()

        bg = (248, 250, 252) if idx % 2 == 1 else (255, 255, 255)
        pdf.set_fill_color(*bg)
        y_start = pdf.get_y()
        x_curr = 10
        for w, val, al in zip(bal_widths, vals, aligns):
            pdf.rect(x_curr, y_start, w, row_h, style="DF")
            pdf.set_xy(x_curr + 1, y_start + 1)
            pdf.multi_cell(w - 2, 4.0, val, align=al)
            x_curr += w
        pdf.set_y(y_start + row_h)

    pdf.ln(6)
    if pdf.get_y() > 245:
        pdf.add_page()

    pdf.set_fill_color(15, 118, 110)
    pdf.set_text_color(255, 255, 255)
    pdf.set_font("Helvetica", "B", 9.0)
    pdf.cell(190, 7.5, "ROOM / VENUE-WISE PANEL DISTRIBUTION SUMMARY", new_x=XPos.LMARGIN, new_y=YPos.NEXT, align="C", fill=True)
    pdf.ln(1)

    r_widths = [38, 24, 100, 28]
    r_headers = ["Room / Venue", "Sessions", "Assigned Panels (Date)", "Total Students"]
    pdf.set_fill_color(204, 251, 241)
    pdf.set_text_color(15, 23, 42)
    pdf.set_font("Helvetica", "B", 8.2)
    for w, h in zip(r_widths, r_headers):
        pdf.cell(w, 7, h, border=1, align="C", fill=True)
    pdf.ln()

    pdf.set_font("Helvetica", "", 7.8)
    for idx, rr in room_summary_df.iterrows():
        vals = [safe_str(rr["Venue"]), str(rr["Panels_Count"]), safe_str(rr["Panels_List"]), str(rr["Total_Projects"])]
        aligns = ["C", "C", "L", "C"]
        max_lines = max(len(pdf.multi_cell(w - 2, 4.2, val, dry_run=True, output="LINES")) for w, val in zip(r_widths, vals))
        row_h = max(6.5, max_lines * 4.2 + 2)
        if pdf.get_y() + row_h > 275:
            pdf.add_page()

        bg = (248, 250, 252) if idx % 2 == 1 else (255, 255, 255)
        pdf.set_fill_color(*bg)
        y_start = pdf.get_y()
        x_curr = 10
        for w, val, al in zip(r_widths, vals, aligns):
            pdf.rect(x_curr, y_start, w, row_h, style="DF")
            pdf.set_xy(x_curr + 1, y_start + 1)
            pdf.multi_cell(w - 2, 4.2, val, align=al)
            x_curr += w
        pdf.set_y(y_start + row_h)

    _pdf_draw_examiner_summary_table(
        pdf,
        "INTERNAL EXAMINER SUMMARY (PANEL IN-CHARGE)",
        internal_summary_df,
        banner_rgb=(30, 58, 138),
        hdr_rgb=(219, 234, 254),
    )
    _pdf_draw_examiner_summary_table(
        pdf,
        "EXTERNAL EXAMINER SUMMARY",
        external_summary_df,
        banner_rgb=(88, 28, 135),
        hdr_rgb=(243, 232, 255),
    )

    pdf.output(output_path)


def export_schedule_pdf(panels: list[dict], logo_img: Image.Image, semester: str, exam_title: str, output_path: str):
    pdf = PanelSchedulePDF(logo_img=logo_img, semester=semester, exam_title=exam_title, orientation="P", unit="mm", format="A4")
    pdf.set_top_margin(pdf.header_bottom_y)
    pdf.set_auto_page_break(auto=True, margin=15)

    col_widths = [10, 24, 30, 50, 22, 22, 32]
    headers = ["S.NO", "REGISTER NO", "STUDENT NAME", "PROJECT TITLE", "PROJECT TYPE", "DOMAIN", "GUIDE NAME"]
    page_bottom_limit = 280

    def draw_table_headers(panel: dict, is_continuation: bool = False):
        if is_continuation:
            pdf.set_fill_color(230, 238, 248)
            pdf.set_draw_color(160, 175, 200)
            pdf.set_font("Helvetica", "B", 8.2)
            pdf.set_text_color(15, 23, 42)
            pdf.cell(
                190,
                6.5,
                f"PANEL {panel['panel_no']} ({safe_str(panel['programme'])} - {safe_str(panel['project_type'])}) - Continued   |   "
                f"VENUE: {safe_str(panel['venue'])}",
                border=1,
                new_x=XPos.LMARGIN,
                new_y=YPos.NEXT,
                align="C",
                fill=True,
            )
            pdf.ln(1.5)

        pdf.set_fill_color(219, 234, 254)
        pdf.set_text_color(15, 23, 42)
        pdf.set_font("Helvetica", "B", 7.2)
        for w, h in zip(col_widths, headers):
            pdf.cell(w, 7, h, border=1, align="C", fill=True)
        pdf.ln()

    def panel_number_sort_key(panel: dict):
        value = panel.get("panel_no", "")
        try:
            return (0, int(float(str(value).strip())))
        except (TypeError, ValueError):
            return (1, str(value).strip().casefold())

    panels_for_pdf = sorted(panels, key=panel_number_sort_key)

    for panel in panels_for_pdf:
        pdf.add_page()
        lvl = get_programme_level(panel["programme"])
        sess_tag = f"{panel['session_name']} | " if panel.get("session_name") else ""
        pdf.set_fill_color(230, 238, 248)
        pdf.set_draw_color(160, 175, 200)
        pdf.set_font("Helvetica", "B", 7.5)
        pdf.set_text_color(15, 23, 42)
        pdf.cell(
            190,
            7,
            f"PROGRAMME: {safe_str(panel['programme'])} ({lvl}) | {safe_str(panel['project_type'])} | "
            f"DATE: {safe_str(panel['exam_date'])} | {safe_str(sess_tag)}{safe_str(panel['exam_time'])} | "
            f"VENUE: {safe_str(panel['venue'])}",
            border=1,
            new_x=XPos.LMARGIN,
            new_y=YPos.NEXT,
            align="C",
            fill=True,
        )

        pdf.set_fill_color(15, 118, 110) if panel["project_type"] == "Off-Campus Internship" else pdf.set_fill_color(30, 58, 138)
        pdf.set_text_color(255, 255, 255)
        pdf.set_font("Helvetica", "B", 9)
        panel_title = (
            f"PANEL {panel['panel_no']} ({safe_str(panel['programme'])} [{lvl}] - {safe_str(panel['project_type'])})  |  "
            f"Students Allotted: {len(panel['projects'])}\n"
            f"External Examiner: {safe_str(panel['ie_name'])}\n"
            f"Panel In-charge: {safe_str(panel['pi_name'])}"
        )
        pdf.multi_cell(190, 5.8, panel_title, border=1, align="L", fill=True)
        pdf.ln(2)

        draw_table_headers(panel, is_continuation=False)
        line_h = 4.4
        for idx, proj in enumerate(panel["projects"]):
            row_vals = [
                str(idx + 1),
                safe_str(proj["reg_no"]),
                safe_str(proj["student_name"]),
                safe_str(proj["project_title"]),
                safe_str(proj["project_type"]),
                safe_str(proj["domain"]),
                safe_str(proj["guide_name"]),
            ]
            pdf.set_font("Helvetica", "", 7.6)
            max_lines = max(len(pdf.multi_cell(w - 2, line_h, val, dry_run=True, output="LINES")) for w, val in zip(col_widths, row_vals))
            row_h = max(9, max_lines * line_h + 2)

            if pdf.get_y() + row_h > page_bottom_limit:
                pdf.add_page()
                draw_table_headers(panel, is_continuation=True)

            y_start = pdf.get_y()
            x_curr = 10
            bg = (248, 250, 252) if idx % 2 == 1 else (255, 255, 255)
            pdf.set_fill_color(*bg)
            pdf.set_font("Helvetica", "", 7.6)
            pdf.set_text_color(15, 23, 42)

            for c_idx, (w, val) in enumerate(zip(col_widths, row_vals)):
                pdf.rect(x_curr, y_start, w, row_h, style="DF")
                pdf.set_xy(x_curr + 1, y_start + 1)
                align = "C" if c_idx in (0, 1, 4, 5) else "L"
                pdf.multi_cell(w - 2, line_h, val, align=align)
                x_curr += w
            pdf.set_y(y_start + row_h)

    pdf.output(output_path)


def _docx_set_cell_bg(cell, hex_color: str):
    shading = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{hex_color}"/>')
    cell._tc.get_or_add_tcPr().append(shading)


def _docx_style_table(table, col_widths, border_color="A0AFC8"):
    tblPr = table._tbl.tblPr
    borders = parse_xml(
        f'<w:tblBorders {nsdecls("w")}>'
        f'<w:top w:val="single" w:sz="6" w:space="0" w:color="{border_color}"/>'
        f'<w:left w:val="single" w:sz="6" w:space="0" w:color="{border_color}"/>'
        f'<w:bottom w:val="single" w:sz="6" w:space="0" w:color="{border_color}"/>'
        f'<w:right w:val="single" w:sz="6" w:space="0" w:color="{border_color}"/>'
        f'<w:insideH w:val="single" w:sz="4" w:space="0" w:color="{border_color}"/>'
        f'<w:insideV w:val="single" w:sz="4" w:space="0" w:color="{border_color}"/>'
        f'</w:tblBorders>'
    )
    cell_mar = parse_xml(
        f'<w:tblCellMar {nsdecls("w")}>'
        f'<w:top w:w="60" w:type="dxa"/><w:bottom w:w="60" w:type="dxa"/>'
        f'<w:left w:w="90" w:type="dxa"/><w:right w:w="90" w:type="dxa"/>'
        f'</w:tblCellMar>'
    )
    tblPr.append(borders)
    tblPr.append(cell_mar)
    for c_idx, w in enumerate(col_widths):
        table.columns[c_idx].width = w


def _docx_format_cell(cell, text: str, font_size: float = 8.5, bold: bool = False, color_rgb=(15, 23, 42), align=WD_ALIGN_PARAGRAPH.LEFT, bg_hex: str = None):
    cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
    if bg_hex and bg_hex != "FFFFFF":
        _docx_set_cell_bg(cell, bg_hex)
    p = cell.paragraphs[0]
    p.alignment = align
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(0)
    p.paragraph_format.line_spacing = 1.1
    run = p.add_run(str(text))
    run.font.name = "Calibri"
    run.font.size = Pt(font_size)
    run.bold = bold
    run.font.color.rgb = RGBColor(*color_rgb)


def _docx_add_examiner_summary_table(doc: Document, title: str, df: pd.DataFrame, banner_hex: str, hdr_hex: str):
    doc.add_paragraph().paragraph_format.space_before = Pt(6)

    banner = doc.add_table(rows=1, cols=1)
    banner.alignment = WD_TABLE_ALIGNMENT.CENTER
    banner.autofit = False
    _docx_style_table(banner, [Inches(7.37)], banner_hex)
    _docx_format_cell(
        banner.cell(0, 0),
        title,
        font_size=9.0,
        bold=True,
        color_rgb=(255, 255, 255),
        align=WD_ALIGN_PARAGRAPH.CENTER,
        bg_hex=banner_hex,
    )

    widths = [Inches(0.50), Inches(0.95), Inches(2.50), Inches(0.85), Inches(1.62), Inches(0.95)]
    headers = ["S.NO", "ERP ID", "NAME", "PANEL COUNT", "PANEL NUMBER", "TOTAL STUDENTS"]
    aligns = [
        WD_ALIGN_PARAGRAPH.CENTER,
        WD_ALIGN_PARAGRAPH.CENTER,
        WD_ALIGN_PARAGRAPH.LEFT,
        WD_ALIGN_PARAGRAPH.CENTER,
        WD_ALIGN_PARAGRAPH.CENTER,
        WD_ALIGN_PARAGRAPH.CENTER,
    ]

    tbl = doc.add_table(rows=1 + len(df), cols=6)
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    tbl.autofit = False
    _docx_style_table(tbl, widths)

    for c_idx, h in enumerate(headers):
        _docx_format_cell(tbl.rows[0].cells[c_idx], h, font_size=7.6, bold=True, align=WD_ALIGN_PARAGRAPH.CENTER, bg_hex=hdr_hex)

    for r_idx, row in df.iterrows():
        bg = "F8FAFC" if r_idx % 2 == 1 else "FFFFFF"
        vals = [
            str(row["S.NO"]),
            str(row["ERP ID"]),
            str(row["NAME"]),
            str(row["PANEL COUNT"]),
            str(row["PANEL NUMBER"]),
            str(row["TOTAL STUDENTS"]),
        ]
        for c_idx, (val, al) in enumerate(zip(vals, aligns)):
            _docx_format_cell(tbl.rows[r_idx + 1].cells[c_idx], val, font_size=7.8, align=al, bg_hex=bg)


def _create_styled_docx(logo_img: Image.Image, semester: str, exam_title: str, subtitle_tag: str = "") -> Document:
    doc = Document()
    section = doc.sections[0]
    section.page_width = Inches(8.27)
    section.page_height = Inches(11.69)
    section.top_margin = Inches(0.45)
    section.bottom_margin = Inches(0.45)
    section.left_margin = Inches(0.45)
    section.right_margin = Inches(0.45)
    section.header_distance = Inches(0.25)

    header = section.header
    p_logo = header.paragraphs[0]
    p_logo.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_logo.paragraph_format.space_before = Pt(0)
    p_logo.paragraph_format.space_after = Pt(2)
    img_stream = io.BytesIO()
    logo_img.save(img_stream, format="PNG")
    img_stream.seek(0)
    p_logo.add_run().add_picture(img_stream, width=Inches(2.4))

    lines = [
        ("School of Computer Science Engineering and Information Systems (SCORE)", 10.5, True, (40, 40, 40)),
        (semester, 9.5, False, (40, 40, 40)),
        (exam_title, 10.5, True, (40, 40, 40)),
    ]
    if subtitle_tag:
        lines.append((subtitle_tag, 9.5, True, (30, 58, 138)))

    for txt, sz, is_bold, col in lines:
        p = header.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(1.5)
        r = p.add_run(txt)
        r.font.name = "Calibri"
        r.font.size = Pt(sz)
        r.bold = is_bold
        r.font.color.rgb = RGBColor(*col)
    return doc


def export_summary_docx(
    panels: list[dict],
    summary_df: pd.DataFrame,
    ext_session_df: pd.DataFrame,
    ext_balance_df: pd.DataFrame,
    room_summary_df: pd.DataFrame,
    internal_summary_df: pd.DataFrame,
    external_summary_df: pd.DataFrame,
    total_projects: int,
    total_faculty: int,
    total_rooms: int,
    logo_img: Image.Image,
    semester: str,
    exam_title: str,
    output_path: str,
):
    inhouse_cnt = sum(len(p["projects"]) for p in panels if p["project_type"] == "In-House")
    offcampus_cnt = sum(len(p["projects"]) for p in panels if p["project_type"] == "Off-Campus Internship")
    pg_cnt = sum(len(p["projects"]) for p in panels if get_programme_level(p["programme"]) == "PG")
    ug_cnt = sum(len(p["projects"]) for p in panels if get_programme_level(p["programme"]) == "UG")

    doc = _create_styled_docx(logo_img, semester, exam_title, "ADMINISTRATIVE PROGRAMME, EXTERNAL SESSION (UG/PG) & BALANCED LOAD SUMMARY")

    banner_tbl = doc.add_table(rows=1, cols=1)
    banner_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    banner_tbl.autofit = False
    _docx_style_table(banner_tbl, [Inches(7.37)], "1E3A8A")
    _docx_format_cell(
        banner_tbl.cell(0, 0),
        f"TOTAL: {total_projects} STUDENTS (UG: {ug_cnt} | PG: {pg_cnt} | In-House: {inhouse_cnt} | Off-Campus: {offcampus_cnt})  |  "
        f"{len(panels)} PANELS  |  {total_rooms} ROOMS",
        font_size=8.6,
        bold=True,
        color_rgb=(255, 255, 255),
        align=WD_ALIGN_PARAGRAPH.CENTER,
        bg_hex="1E3A8A",
    )

    doc.add_paragraph().paragraph_format.space_after = Pt(2)

    col_widths = [Inches(0.46), Inches(0.68), Inches(0.88), Inches(1.12), Inches(0.80), Inches(1.48), Inches(1.49), Inches(0.46)]
    headers = ["Panel", "Prog.", "Project Type", "Date & Session", "Venue", "External Examiner", "Panel In-charge", "Stud."]

    sum_tbl = doc.add_table(rows=1 + len(summary_df), cols=8)
    sum_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    sum_tbl.autofit = False
    _docx_style_table(sum_tbl, col_widths)

    for c_idx, h in enumerate(headers):
        _docx_format_cell(sum_tbl.rows[0].cells[c_idx], h, font_size=7.6, bold=True, align=WD_ALIGN_PARAGRAPH.CENTER, bg_hex="DBEAFE")

    aligns = [
        WD_ALIGN_PARAGRAPH.CENTER, WD_ALIGN_PARAGRAPH.CENTER, WD_ALIGN_PARAGRAPH.CENTER, WD_ALIGN_PARAGRAPH.CENTER,
        WD_ALIGN_PARAGRAPH.CENTER, WD_ALIGN_PARAGRAPH.LEFT, WD_ALIGN_PARAGRAPH.LEFT, WD_ALIGN_PARAGRAPH.CENTER,
    ]
    for r_idx, r in summary_df.iterrows():
        bg = "F8FAFC" if r_idx % 2 == 1 else "FFFFFF"
        sess_prefix = f"{r['Session']}: " if r.get("Session") else ""
        vals = [
            f"P-{r['Panel_No']}", str(r["Programme"]), str(r["Project_Type"]),
            f"{r['Exam_Date']}\n{sess_prefix}{r['Exam_Time']}", f"{r['Venue']}",
            str(r["External_Examiner"]), str(r["Panel_Incharge"]), str(r["Number_of_Projects_Assigned"]),
        ]
        for c_idx, (val, al) in enumerate(zip(vals, aligns)):
            _docx_format_cell(sum_tbl.rows[r_idx + 1].cells[c_idx], val, font_size=7.4, align=al, bg_hex=bg)

    doc.add_paragraph().paragraph_format.space_before = Pt(6)

    ext_banner = doc.add_table(rows=1, cols=1)
    ext_banner.alignment = WD_TABLE_ALIGNMENT.CENTER
    ext_banner.autofit = False
    _docx_style_table(ext_banner, [Inches(7.37)], "581C87")
    _docx_format_cell(
        ext_banner.cell(0, 0),
        "EXTERNAL EXAMINER DATE & SESSION-WISE SUMMARY (UG / PG & STUDENTS ALLOTTED)",
        font_size=9.0,
        bold=True,
        color_rgb=(255, 255, 255),
        align=WD_ALIGN_PARAGRAPH.CENTER,
        bg_hex="581C87",
    )

    ext_widths = [Inches(0.90), Inches(1.45), Inches(2.05), Inches(0.62), Inches(1.60), Inches(0.75)]
    ext_headers = ["Date", "Session & Time", "External Examiner", "UG / PG", "Panel & Programme", "Students"]
    ext_tbl = doc.add_table(rows=1 + len(ext_session_df), cols=6)
    ext_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    ext_tbl.autofit = False
    _docx_style_table(ext_tbl, ext_widths)

    for c_idx, h in enumerate(ext_headers):
        _docx_format_cell(ext_tbl.rows[0].cells[c_idx], h, font_size=7.8, bold=True, align=WD_ALIGN_PARAGRAPH.CENTER, bg_hex="F3E8FF")

    ext_aligns = [
        WD_ALIGN_PARAGRAPH.CENTER, WD_ALIGN_PARAGRAPH.CENTER, WD_ALIGN_PARAGRAPH.LEFT,
        WD_ALIGN_PARAGRAPH.CENTER, WD_ALIGN_PARAGRAPH.LEFT, WD_ALIGN_PARAGRAPH.CENTER,
    ]
    for r_idx, er in ext_session_df.iterrows():
        bg = "F8FAFC" if r_idx % 2 == 1 else "FFFFFF"
        vals = [
            str(er["Exam_Date"]),
            str(er["Session_Time"]),
            str(er["External_Examiner"]),
            str(er["Level"]),
            str(er["Panel_Programme"]),
            str(er["Students_Allotted"]),
        ]
        for c_idx, (val, al) in enumerate(zip(vals, ext_aligns)):
            _docx_format_cell(ext_tbl.rows[r_idx + 1].cells[c_idx], val, font_size=7.6, align=al, bg_hex=bg)

    doc.add_paragraph().paragraph_format.space_before = Pt(6)

    bal_banner = doc.add_table(rows=1, cols=1)
    bal_banner.alignment = WD_TABLE_ALIGNMENT.CENTER
    bal_banner.autofit = False
    _docx_style_table(bal_banner, [Inches(7.37)], "7E22CE")
    _docx_format_cell(
        bal_banner.cell(0, 0),
        "EXTERNAL EXAMINER BALANCED STUDENT LOAD SUMMARY",
        font_size=9.0,
        bold=True,
        color_rgb=(255, 255, 255),
        align=WD_ALIGN_PARAGRAPH.CENTER,
        bg_hex="7E22CE",
    )

    bal_widths = [Inches(2.10), Inches(0.70), Inches(1.10), Inches(2.55), Inches(0.92)]
    bal_headers = ["External Examiner", "Sessions", "UG / PG Split", "Session Breakdown (Students)", "Total Students"]
    bal_tbl = doc.add_table(rows=1 + len(ext_balance_df), cols=5)
    bal_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    bal_tbl.autofit = False
    _docx_style_table(bal_tbl, bal_widths)

    for c_idx, h in enumerate(bal_headers):
        _docx_format_cell(bal_tbl.rows[0].cells[c_idx], h, font_size=7.8, bold=True, align=WD_ALIGN_PARAGRAPH.CENTER, bg_hex="EDE9FE")

    bal_aligns = [
        WD_ALIGN_PARAGRAPH.LEFT, WD_ALIGN_PARAGRAPH.CENTER, WD_ALIGN_PARAGRAPH.CENTER,
        WD_ALIGN_PARAGRAPH.LEFT, WD_ALIGN_PARAGRAPH.CENTER,
    ]
    for r_idx, br in ext_balance_df.iterrows():
        bg = "F8FAFC" if r_idx % 2 == 1 else "FFFFFF"
        vals = [
            str(br["External_Examiner"]),
            str(br["Sessions"]),
            str(br["UG_PG_Split"]),
            str(br["Session_Breakdown"]),
            str(br["Total_Students"]),
        ]
        for c_idx, (val, al) in enumerate(zip(vals, bal_aligns)):
            _docx_format_cell(bal_tbl.rows[r_idx + 1].cells[c_idx], val, font_size=7.6, align=al, bg_hex=bg)

    doc.add_paragraph().paragraph_format.space_before = Pt(6)

    r_banner = doc.add_table(rows=1, cols=1)
    r_banner.alignment = WD_TABLE_ALIGNMENT.CENTER
    r_banner.autofit = False
    _docx_style_table(r_banner, [Inches(7.37)], "0F766E")
    _docx_format_cell(r_banner.cell(0, 0), "ROOM / VENUE-WISE PANEL DISTRIBUTION SUMMARY", font_size=9.2, bold=True, color_rgb=(255, 255, 255), align=WD_ALIGN_PARAGRAPH.CENTER, bg_hex="0F766E")

    r_widths = [Inches(1.45), Inches(0.95), Inches(3.82), Inches(1.15)]
    r_headers = ["Room / Venue", "Sessions", "Assigned Panels (Date)", "Total Students"]
    r_tbl = doc.add_table(rows=1 + len(room_summary_df), cols=4)
    r_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    r_tbl.autofit = False
    _docx_style_table(r_tbl, r_widths)

    for c_idx, h in enumerate(r_headers):
        _docx_format_cell(r_tbl.rows[0].cells[c_idx], h, font_size=8.3, bold=True, align=WD_ALIGN_PARAGRAPH.CENTER, bg_hex="CCFBF1")

    r_aligns = [WD_ALIGN_PARAGRAPH.CENTER, WD_ALIGN_PARAGRAPH.CENTER, WD_ALIGN_PARAGRAPH.LEFT, WD_ALIGN_PARAGRAPH.CENTER]
    for r_idx, rr in room_summary_df.iterrows():
        bg = "F8FAFC" if r_idx % 2 == 1 else "FFFFFF"
        vals = [str(rr["Venue"]), str(rr["Panels_Count"]), str(rr["Panels_List"]), str(rr["Total_Projects"])]
        for c_idx, (val, al) in enumerate(zip(vals, r_aligns)):
            _docx_format_cell(r_tbl.rows[r_idx + 1].cells[c_idx], val, font_size=7.8, align=al, bg_hex=bg)

    _docx_add_examiner_summary_table(
        doc,
        "INTERNAL EXAMINER SUMMARY (PANEL IN-CHARGE)",
        internal_summary_df,
        banner_hex="1E3A8A",
        hdr_hex="DBEAFE",
    )
    _docx_add_examiner_summary_table(
        doc,
        "EXTERNAL EXAMINER SUMMARY",
        external_summary_df,
        banner_hex="581C87",
        hdr_hex="F3E8FF",
    )

    doc.save(output_path)


def export_schedule_docx(panels: list[dict], logo_img: Image.Image, semester: str, exam_title: str, output_path: str):
    doc = _create_styled_docx(logo_img, semester, exam_title)
    col_widths = [Inches(0.40), Inches(0.90), Inches(1.15), Inches(2.02), Inches(0.85), Inches(0.85), Inches(1.20)]
    headers = ["S.NO", "REGISTER NO", "STUDENT NAME", "PROJECT TITLE", "PROJECT TYPE", "DOMAIN", "GUIDE NAME"]

    for p_idx, panel in enumerate(panels):
        if p_idx > 0:
            doc.add_page_break()

        lvl = get_programme_level(panel["programme"])
        sess_tag = f"{panel['session_name']} | " if panel.get("session_name") else ""
        banner_hex = "0F766E" if panel["project_type"] == "Off-Campus Internship" else "1E3A8A"
        info_tbl = doc.add_table(rows=2, cols=1)
        info_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
        info_tbl.autofit = False
        _docx_style_table(info_tbl, [Inches(7.37)], banner_hex)

        _docx_format_cell(
            info_tbl.cell(0, 0),
            f"PROGRAMME: {panel['programme']} ({lvl}) | {panel['project_type']} | "
            f"DATE: {panel['exam_date']} | {sess_tag}{panel['exam_time']} | "
            f"VENUE: {panel['venue']}",
            font_size=7.8,
            bold=True,
            align=WD_ALIGN_PARAGRAPH.CENTER,
            bg_hex="E6EEF8",
        )
        _docx_format_cell(
            info_tbl.cell(1, 0),
            f"PANEL {panel['panel_no']} ({panel['programme']} [{lvl}] - {panel['project_type']})  |  Students Allotted: {len(panel['projects'])}\n"
            f"External Examiner: {panel['ie_name']}\n"
            f"Panel In-charge: {panel['pi_name']}",
            font_size=9.0,
            bold=True,
            color_rgb=(255, 255, 255),
            align=WD_ALIGN_PARAGRAPH.LEFT,
            bg_hex=banner_hex,
        )

        doc.add_paragraph().paragraph_format.space_after = Pt(2)

        proj_tbl = doc.add_table(rows=1 + len(panel["projects"]), cols=7)
        proj_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
        proj_tbl.autofit = False
        _docx_style_table(proj_tbl, col_widths)

        for c_idx, h in enumerate(headers):
            _docx_format_cell(proj_tbl.rows[0].cells[c_idx], h, font_size=7.5, bold=True, align=WD_ALIGN_PARAGRAPH.CENTER, bg_hex="DBEAFE")

        for r_idx, proj in enumerate(panel["projects"]):
            bg = "F8FAFC" if r_idx % 2 == 1 else "FFFFFF"
            row_vals = [str(r_idx + 1), proj["reg_no"], proj["student_name"], proj["project_title"], proj["project_type"], proj["domain"], proj["guide_name"]]
            for c_idx, val in enumerate(row_vals):
                align = WD_ALIGN_PARAGRAPH.CENTER if c_idx in (0, 1, 4, 5) else WD_ALIGN_PARAGRAPH.LEFT
                _docx_format_cell(proj_tbl.rows[r_idx + 1].cells[c_idx], val, font_size=7.8, align=align, bg_hex=bg)

    doc.save(output_path)


def export_allocation_excel(
    panels: list[dict],
    summary_df: pd.DataFrame,
    ext_session_df: pd.DataFrame,
    ext_balance_df: pd.DataFrame,
    room_summary_df: pd.DataFrame,
    internal_summary_df: pd.DataFrame,
    external_summary_df: pd.DataFrame,
    workload_df: pd.DataFrame,
    audit_rows: list[dict],
    output_path: str,
):
    panel_rows, project_rows = [], []
    for panel in panels:
        panel_rows.append({
            "Panel_No": panel["panel_no"],
            "Programme": panel["programme"],
            "Level": get_programme_level(panel["programme"]),
            "Project_Type": panel["project_type"],
            "Exam_Date": panel["exam_date"],
            "Session": panel.get("session_name", ""),
            "Exam_Time": panel["exam_time"],
            "Venue": panel["venue"],
            "External_Examiner": panel["ie_name"],
            "Panel_Incharge": panel["pi_name"],
            "Students_Allotted": len(panel.get("projects", [])),
        })
        for project in panel.get("projects", []):
            project_rows.append({
                "Panel_No": panel["panel_no"],
                "Venue": panel.get("venue", ""),
                "Exam_Date": panel.get("exam_date", ""),
                "Session": panel.get("session_name", ""),
                "Exam_Time": panel.get("exam_time", ""),
                **project,
            })

    with pd.ExcelWriter(output_path, engine="openpyxl") as writer:
        pd.DataFrame(panel_rows).to_excel(writer, sheet_name="Panel Allocation", index=False)
        pd.DataFrame(project_rows).to_excel(writer, sheet_name="Project Details", index=False)
        summary_df.to_excel(writer, sheet_name="Summary", index=False)
        internal_summary_df.to_excel(writer, sheet_name="Internal Examiner Summary", index=False)
        external_summary_df.to_excel(writer, sheet_name="External Examiner Summary", index=False)
        ext_session_df.to_excel(writer, sheet_name="External Session Summary", index=False)
        ext_balance_df.to_excel(writer, sheet_name="External Load Balance", index=False)
        room_summary_df.to_excel(writer, sheet_name="Room Utilization", index=False)
        workload_df.to_excel(writer, sheet_name="Faculty Workload", index=False)
        pd.DataFrame(audit_rows).to_excel(writer, sheet_name="Audit & Conflicts", index=False)
        for ws in writer.book.worksheets:
            ws.freeze_panes = "A2"
            ws.auto_filter.ref = ws.dimensions
            for col_cells in ws.columns:
                max_len = max((len(str(c.value)) if c.value is not None else 0 for c in col_cells), default=10)
                ws.column_dimensions[col_cells[0].column_letter].width = min(max(max_len + 2, 12), 48)


# =====================================================================
# 5. STANDALONE FAT SCHEDULER GUI (CUSTOMTKINTER)
# =====================================================================

ctk.set_appearance_mode("dark")


class VITFATSchedulerGUI(ctk.CTk):
    def __init__(self):
        super().__init__()

        self.title("🎓 VIT SCORE — FAT Panel Scheduler Studio")
        self.geometry("1060x760")
        self.minsize(780, 560)
        self.resizable(True, True)

        self.bg_main = "#130f26"
        self.card_bg = "#1f193b"
        self.accent_purple = "#7b2cbf"
        self.accent_pink = "#ff2a85"
        self.accent_cyan = "#00f5d4"
        self.accent_gold = "#fee440"
        self.accent_orange = "#ff6b35"
        self.accent_emerald = "#10b981"

        self.configure(fg_color=self.bg_main)

        self.sub_file_path = None
        self.fac_file_path = None
        self.logo_file_path = None
        self.room_file_path = None
        self.prog_sched_file_path = None
        self.output_dir = None
        self.latest_panels = []

        self.build_ui()

    def build_ui(self):
        self.scroll_container = ctk.CTkScrollableFrame(self, fg_color="transparent")
        self.scroll_container.pack(fill="both", expand=True, padx=10, pady=10)

        header = ctk.CTkFrame(self.scroll_container, fg_color=self.accent_purple, corner_radius=14, height=62)
        header.pack(fill="x", padx=15, pady=(6, 10))
        header.pack_propagate(False)

        ctk.CTkLabel(
            header,
            text="🎓 VIT SCORE — FAT PANEL SCHEDULER STUDIO",
            font=("Segoe UI", 20, "bold"),
            text_color="#ffffff",
        ).pack(side="left", padx=20)

        self.theme_switch = ctk.CTkSwitch(
            header,
            text="Dark Mode",
            command=self.toggle_theme,
            font=("Segoe UI", 12, "bold"),
            text_color="#ffffff",
            progress_color=self.accent_cyan,
            button_color=self.accent_gold,
        )
        self.theme_switch.select()
        self.theme_switch.pack(side="right", padx=20)

        files_card = ctk.CTkFrame(
            self.scroll_container,
            fg_color=self.card_bg,
            corner_radius=16,
            border_width=2,
            border_color=self.accent_pink,
        )
        files_card.pack(fill="x", padx=15, pady=8)

        picker_frame = ctk.CTkFrame(files_card, fg_color="transparent")
        picker_frame.pack(fill="both", expand=True, padx=18, pady=14)
        picker_frame.columnconfigure(0, weight=1)
        picker_frame.columnconfigure(1, weight=1)

        self.sub_label = self._create_file_tile(
            picker_frame, 0, 0, "📊 1. Student Excel", "#ff2a85", "#d91b6c",
            self.select_submissions, "No student file selected"
        )
        self.fac_label = self._create_file_tile(
            picker_frame, 0, 1, "👩‍🏫 2. FAT Faculty Excel", "#9b5de5", "#7b3fe4",
            self.select_faculty, "2 Sheets: External & Internal Examiner"
        )
        self.logo_label = self._create_file_tile(
            picker_frame, 1, 0, "🖼️ 3. VIT Logo Image", "#00bbf9", "#0096c7",
            self.select_logo, "No logo selected (PNG/JPG)"
        )
        self.room_label = self._create_file_tile(
            picker_frame, 1, 1, "🏫 4. Room List File", self.accent_emerald, "#059669",
            self.select_rooms, "No room list (XLSX/CSV/TXT)"
        )
        self.prog_sched_label = self._create_file_tile(
            picker_frame, 2, 0, "📅 5. FAT Schedule", "#f59e0b", "#d97706",
            self.select_prog_schedule, "Programme, Review Date, Session 1 & Session 2 (XLSX/CSV)", colspan=2
        )
        self.out_dir_label = self._create_file_tile(
            picker_frame, 3, 0, "📁 Output Folder", "#0ea5e9", "#0284c7",
            self.select_output_folder, "Same folder as script (click to browse & choose)", colspan=2
        )

        settings_card = ctk.CTkFrame(
            self.scroll_container,
            fg_color=self.card_bg,
            corner_radius=16,
            border_width=2,
            border_color=self.accent_cyan,
        )
        settings_card.pack(fill="x", padx=15, pady=8)

        ctk.CTkLabel(
            settings_card,
            text="⚙️ FAT RULES: Pre-Checks Externals Needed  |  2-Session Split (Session 1 & 2)  |  Internal: Rank 4→1 (1 session)",
            font=("Segoe UI", 11.2, "bold"),
            text_color=self.accent_gold,
        ).pack(anchor="w", padx=18, pady=(12, 6))

        grid_frame = ctk.CTkFrame(settings_card, fg_color="transparent")
        grid_frame.pack(fill="x", padx=18, pady=(0, 14))
        grid_frame.columnconfigure(1, weight=1)
        grid_frame.columnconfigure(3, weight=1)

        ctk.CTkLabel(grid_frame, text="Semester:", font=("Segoe UI", 12, "bold"), text_color="#e0aaff").grid(row=0, column=0, sticky="w", pady=6)
        self.sem_entry = ctk.CTkEntry(grid_frame, placeholder_text="Sample: Winter Semester 2026-27", fg_color="#130f26", border_color="#9b5de5")
        self.sem_entry.grid(row=0, column=1, sticky="ew", padx=(8, 20), pady=6)

        ctk.CTkLabel(grid_frame, text="Exam Title:", font=("Segoe UI", 12, "bold"), text_color="#e0aaff").grid(row=0, column=2, sticky="w", pady=6)
        self.title_entry = ctk.CTkEntry(grid_frame, placeholder_text="FAT", fg_color="#130f26", border_color="#9b5de5")
        self.title_entry.insert(0, DEFAULT_EXAM_TITLE)
        self.title_entry.grid(row=0, column=3, sticky="ew", padx=(8, 0), pady=6)

        self.status_box = ctk.CTkTextbox(
            self.scroll_container,
            height=145,
            corner_radius=12,
            fg_color="#1a1433",
            border_width=1,
            border_color="#4a3f75",
            font=("Consolas", 12),
            text_color=self.accent_cyan,
        )
        self.status_box.pack(fill="x", padx=15, pady=(10, 6))
        self.log("🚀 FAT Scheduler Ready! Select files, optionally pick an Output Folder, and click 'Calculate Externals Needed' or 'Generate'.")

        self.progress = ctk.CTkProgressBar(self.scroll_container, height=10, corner_radius=5, fg_color="#2a224d", progress_color=self.accent_cyan)
        self.progress.set(0)
        self.progress.pack(fill="x", padx=15, pady=6)

        btn_row = ctk.CTkFrame(self.scroll_container, fg_color="transparent")
        btn_row.pack(pady=12)

        self.calc_ext_btn = ctk.CTkButton(
            btn_row,
            text="🧮 Calculate Externals Needed",
            command=self.preview_externals_needed,
            font=("Segoe UI", 13, "bold"),
            fg_color="#f59e0b",
            hover_color="#d97706",
            text_color="#130f26",
            corner_radius=12,
            height=48,
            width=235,
        )
        self.calc_ext_btn.grid(row=0, column=0, padx=8)

        self.generate_btn = ctk.CTkButton(
            btn_row,
            text="⚡ GENERATE FAT PDF & WORD FILES",
            command=self.start_generation,
            font=("Segoe UI", 14, "bold"),
            fg_color=self.accent_cyan,
            hover_color="#00c4a9",
            text_color="#130f26",
            corner_radius=12,
            height=48,
            width=310,
        )
        self.generate_btn.grid(row=0, column=1, padx=8)

        self.preview_btn = ctk.CTkButton(
            btn_row,
            text="👁 Preview / Edit",
            command=self.open_latest_preview,
            font=("Segoe UI", 13, "bold"),
            fg_color="#7b2cbf",
            hover_color="#5a189a",
            text_color="#ffffff",
            corner_radius=12,
            height=48,
            width=155,
        )
        self.preview_btn.grid(row=0, column=2, padx=8)

        self.reset_btn = ctk.CTkButton(
            btn_row,
            text="🗑️ Reset",
            command=self.reset_all,
            font=("Segoe UI", 13, "bold"),
            fg_color=self.accent_orange,
            hover_color="#d95323",
            text_color="#ffffff",
            corner_radius=12,
            height=48,
            width=110,
        )
        self.reset_btn.grid(row=0, column=3, padx=8)

    def _create_file_tile(self, parent, row, col, btn_text, btn_color, hover_color, cmd, default_txt, colspan=1):
        tile = ctk.CTkFrame(parent, fg_color="#16112b", corner_radius=10)
        tile.grid(row=row, column=col, columnspan=colspan, padx=6, pady=6, sticky="ew")

        btn = ctk.CTkButton(
            tile,
            text=btn_text,
            command=cmd,
            font=("Segoe UI", 12, "bold"),
            fg_color=btn_color,
            hover_color=hover_color,
            text_color="#ffffff",
            corner_radius=8,
            width=175,
            height=34,
        )
        btn.pack(side="left", padx=8, pady=8)

        lbl = ctk.CTkLabel(tile, text=default_txt, font=("Segoe UI", 11), text_color="#b8b8d1", anchor="w")
        lbl.pack(side="left", padx=(4, 10), pady=8, fill="x", expand=True)
        return lbl

    def log(self, message: str):
        self.after(0, self._append_log, message)

    def _append_log(self, message: str):
        self.status_box.insert("end", message + "\n")
        self.status_box.see("end")

    def set_progress(self, val: float):
        self.after(0, self.progress.set, val)

    def select_submissions(self):
        path = filedialog.askopenfilename(title="Select File 1: Student Submissions Excel", filetypes=[("Excel Files", "*.xlsx *.xls"), ("All Files", "*.*")])
        if path:
            self.sub_file_path = path
            self.sub_label.configure(text=f"✅ {os.path.basename(path)}", text_color=self.accent_cyan)
            self.log(f"📊 Loaded Student File: {os.path.basename(path)}")

    def select_faculty(self):
        path = filedialog.askopenfilename(title="Select File 2: FAT Faculty Excel (2 Sheets)", filetypes=[("Excel Files", "*.xlsx *.xls"), ("All Files", "*.*")])
        if path:
            self.fac_file_path = path
            self.fac_label.configure(text=f"✅ {os.path.basename(path)}", text_color=self.accent_cyan)
            self.log(f"👩‍🏫 Loaded FAT Faculty File: {os.path.basename(path)}")

    def select_logo(self):
        path = filedialog.askopenfilename(title="Select File 3: VIT Logo Image", filetypes=[("Image Files", "*.png *.jpg *.jpeg *.webp"), ("All Files", "*.*")])
        if path:
            try:
                with Image.open(path) as img:
                    img.verify()
                self.logo_file_path = path
                self.logo_label.configure(text=f"✅ {os.path.basename(path)}", text_color=self.accent_cyan)
                self.log(f"🖼️ Loaded Logo Image: {os.path.basename(path)}")
            except Exception as exc:
                self.logo_file_path = None
                self.logo_label.configure(text="Invalid logo image", text_color=self.accent_orange)
                messagebox.showerror("Invalid Logo", f"Unable to open the selected image:\n{exc}")

    def select_rooms(self):
        path = filedialog.askopenfilename(title="Select File 4: Room List (Excel / CSV / TXT)", filetypes=[("Room Files", "*.xlsx *.xls *.csv *.txt"), ("All Files", "*.*")])
        if path:
            self.room_file_path = path
            self.room_label.configure(text=f"✅ {os.path.basename(path)}", text_color=self.accent_cyan)
            self.log(f"🏫 Loaded Room List File: {os.path.basename(path)}")

    def select_prog_schedule(self):
        path = filedialog.askopenfilename(title="Select File 5: FAT Schedule (Programme, Review Date, Session 1, Session 2)", filetypes=[("Schedule Files", "*.xlsx *.xls *.csv"), ("All Files", "*.*")])
        if path:
            self.prog_sched_file_path = path
            self.prog_sched_label.configure(text=f"✅ {os.path.basename(path)}", text_color=self.accent_cyan)
            self.log(f"📅 Loaded FAT Schedule File: {os.path.basename(path)}")

    def select_output_folder(self):
        folder = filedialog.askdirectory(title="Select Folder to Store FAT Output Files")
        if folder:
            self.output_dir = folder
            self.out_dir_label.configure(text=f"✅ {folder}", text_color=self.accent_cyan)
            self.log(f"📁 Output Folder Selected: {folder}")

    def show_preallocation_dialog(self, title: str, report_msg: str, is_ok: bool, ask_proceed: bool = False) -> bool:
        dialog = ctk.CTkToplevel(self)
        dialog.title(title)
        dialog.geometry("860x580")
        dialog.minsize(680, 440)
        dialog.configure(fg_color=self.bg_main)
        dialog.transient(self)
        dialog.grab_set()

        result = {"proceed": False}

        banner_color = "#0f766e" if is_ok else "#b91c1c"
        banner_text = (
            "✅ READY FOR ALLOCATION — Examiner & Panel Summary"
            if is_ok
            else "⚠️ SHORTAGE DETECTED — Review Examiner & Session Requirements"
        )
        banner = ctk.CTkFrame(dialog, fg_color=banner_color, corner_radius=10, height=44)
        banner.pack(fill="x", padx=14, pady=(14, 8))
        banner.pack_propagate(False)
        ctk.CTkLabel(
            banner,
            text=banner_text,
            font=("Segoe UI", 14, "bold"),
            text_color="#ffffff",
        ).pack(side="left", padx=14)

        txt_box = ctk.CTkTextbox(
            dialog,
            font=("Consolas", 12),
            fg_color="#1a1433",
            text_color="#e2e8f0",
            border_width=2,
            border_color=self.accent_cyan if is_ok else self.accent_orange,
            corner_radius=10,
            wrap="none",
        )
        txt_box.pack(fill="both", expand=True, padx=14, pady=6)
        txt_box.insert("1.0", report_msg)
        txt_box.configure(state="disabled")

        btn_bar = ctk.CTkFrame(dialog, fg_color="transparent")
        btn_bar.pack(fill="x", padx=14, pady=(6, 14))

        def copy_report():
            self.clipboard_clear()
            self.clipboard_append(report_msg)
            copy_btn.configure(text="✅ Copied!")
            dialog.after(1500, lambda: copy_btn.configure(text="📋 Copy Report"))

        copy_btn = ctk.CTkButton(
            btn_bar,
            text="📋 Copy Report",
            command=copy_report,
            font=("Segoe UI", 12, "bold"),
            fg_color="#7b2cbf",
            hover_color="#5a189a",
            width=140,
            height=38,
        )
        copy_btn.pack(side="left")

        if ask_proceed and is_ok:
            def on_proceed():
                result["proceed"] = True
                dialog.destroy()

            ctk.CTkButton(
                btn_bar,
                text="Cancel",
                command=dialog.destroy,
                font=("Segoe UI", 12, "bold"),
                fg_color="#475569",
                hover_color="#334155",
                width=110,
                height=38,
            ).pack(side="right", padx=(8, 0))

            ctk.CTkButton(
                btn_bar,
                text="⚡ Proceed to Allocate Panels",
                command=on_proceed,
                font=("Segoe UI", 13, "bold"),
                fg_color=self.accent_cyan,
                hover_color="#00c4a9",
                text_color="#130f26",
                width=230,
                height=38,
            ).pack(side="right")
        else:
            ctk.CTkButton(
                btn_bar,
                text="Close",
                command=dialog.destroy,
                font=("Segoe UI", 12, "bold"),
                fg_color=self.accent_cyan if is_ok else self.accent_orange,
                hover_color="#00c4a9" if is_ok else "#d95323",
                text_color="#130f26" if is_ok else "#ffffff",
                width=120,
                height=38,
            ).pack(side="right")

        dialog.update_idletasks()
        x = self.winfo_rootx() + max(20, (self.winfo_width() - 860) // 2)
        y = self.winfo_rooty() + max(20, (self.winfo_height() - 580) // 2)
        dialog.geometry(f"+{x}+{y}")
        dialog.lift()
        dialog.focus_force()
        self.wait_window(dialog)
        return result["proceed"]

    def preview_externals_needed(self):
        if not self.sub_file_path or not self.prog_sched_file_path:
            messagebox.showwarning(
                "Files Needed",
                "Select at least File 1 (Student Excel) and File 5 (FAT Schedule) to calculate External Examiners needed.",
            )
            return
        try:
            self.log("🧮 Calculating Day 1 & Day 2 Examiner and Panel breakdown...")
            self.update_idletasks()

            df_sub = load_submissions_file(self.sub_file_path)
            validation_errors = validate_submission_data(df_sub)
            if validation_errors:
                raise ValueError("Input validation failed:\n\n" + "\n".join(validation_errors[:25]))

            prog_schedule_map = load_programme_schedule_file(self.prog_sched_file_path)
            df_ext, df_int = (None, None)
            if self.fac_file_path:
                df_ext, df_int = load_fat_faculty_file(self.fac_file_path)

            report_msg, is_ok, _ = calculate_externals_needed_report(
                df_sub, prog_schedule_map, df_ext=df_ext, df_int=df_int
            )
            self.log("\n" + report_msg)
            self.show_preallocation_dialog(
                "Pre-Allocation External Examiner & Panel Report",
                report_msg,
                is_ok=is_ok,
                ask_proceed=False,
            )
        except Exception as exc:
            self.log(f"❌ CALCULATION ERROR: {exc}")
            messagebox.showerror("Calculation Error", str(exc))

    def start_generation(self):
        if not all([self.sub_file_path, self.fac_file_path, self.logo_file_path, self.room_file_path, self.prog_sched_file_path]):
            messagebox.showwarning("Missing Files", "Please select all 5 files before generating!")
            return

        semester = self.sem_entry.get().strip()
        exam_title = self.title_entry.get().strip() or DEFAULT_EXAM_TITLE

        if not semester:
            messagebox.showwarning("Missing Semester", "Please enter Semester before generating!")
            return

        try:
            self.log("🧮 Running Pre-Allocation Examiner & Panel Check...")
            self.update_idletasks()

            df_sub = load_submissions_file(self.sub_file_path)
            validation_errors = validate_submission_data(df_sub)
            if validation_errors:
                raise ValueError("Input validation failed:\n\n" + "\n".join(validation_errors[:40]))

            df_ext, df_int = load_fat_faculty_file(self.fac_file_path)
            prog_schedule_map = load_programme_schedule_file(self.prog_sched_file_path)
            report_msg, is_ok, _ = calculate_externals_needed_report(
                df_sub, prog_schedule_map, df_ext=df_ext, df_int=df_int
            )
            self.log("\n" + report_msg)

            if not is_ok:
                self.show_preallocation_dialog(
                    "Insufficient External Examiners — Allocation Stopped",
                    report_msg + "\n\nUpdate File 2 with the required External Examiners / matching session times and retry.",
                    is_ok=False,
                    ask_proceed=False,
                )
                return

            proceed = self.show_preallocation_dialog(
                "Pre-Allocation External Examiner Check",
                report_msg,
                is_ok=True,
                ask_proceed=True,
            )
            if not proceed:
                self.log("⏸️ Allocation cancelled by user after pre-allocation check.")
                return
        except Exception as exc:
            self.log(f"❌ PRE-CHECK ERROR: {exc}")
            messagebox.showerror("Pre-Allocation Check Error", str(exc))
            return

        self.generate_btn.configure(state="disabled", text="⏳ Generating FAT Schedule...")
        self.set_progress(0.15)
        threading.Thread(target=self.run_pipeline, args=(semester, exam_title), daemon=True).start()

    def run_pipeline(self, semester: str, exam_title: str):
        try:
            output_dir = self.output_dir or os.getcwd()
            os.makedirs(output_dir, exist_ok=True)

            prefix = sanitize_filename(exam_title)
            out_schedule_pdf = os.path.join(output_dir, f"{prefix}_Panel_Schedule.pdf")
            out_summary_pdf = os.path.join(output_dir, f"{prefix}_Summary_Report.pdf")
            out_schedule_docx = os.path.join(output_dir, f"{prefix}_Panel_Schedule.docx")
            out_summary_docx = os.path.join(output_dir, f"{prefix}_Summary_Report.docx")
            out_excel = os.path.join(output_dir, f"{prefix}_Allocation_Workbook.xlsx")
            out_audit = os.path.join(output_dir, f"{prefix}_Audit_Report.txt")

            self.log("✨ Cleaning & auto-cropping VIT logo in memory...")
            clean_logo_img = prepare_clean_logo(self.logo_file_path)
            self.set_progress(0.25)

            self.log("📖 Reading Student, 2-Sheet FAT Faculty, Room List, and 2-Session Schedule files...")
            df_sub = load_submissions_file(self.sub_file_path)
            df_ext, df_int = load_fat_faculty_file(self.fac_file_path)
            rooms = load_rooms_file(self.room_file_path)
            prog_schedule_map = load_programme_schedule_file(self.prog_sched_file_path)
            self.set_progress(0.40)

            validation_errors = validate_submission_data(df_sub)
            if validation_errors:
                raise ValueError("Input validation failed:\n\n" + "\n".join(validation_errors[:40]))

            total_projects = len(df_sub)
            total_rooms = len(rooms)

            self.log("⚖️ Splitting programmes across Session 1 & Session 2 and balancing student loads...")
            panels, total_faculty, fallback_notes, faculty_erp_map = assign_fat_projects_and_panels(
                df_sub, df_ext, df_int, prog_schedule_map
            )

            for note in fallback_notes:
                self.log(f"⚠️ {note}")

            assigned_count = sum(len(panel.get("projects", [])) for panel in panels)
            if assigned_count != total_projects:
                raise ValueError(f"Allocation incomplete: {total_projects - assigned_count} project(s) unassigned.")

            self.log("🏫 Allotting physical rooms per (Date, Time) slot...")
            assign_rooms_by_date_slot(panels, rooms)

            conflicts = detect_fat_conflicts(panels)
            self.latest_panels = panels
            if conflicts:
                raise ValueError("FAT Allocation conflict(s) detected; export stopped:\n\n" + "\n".join(conflicts[:40]))

            ext_balance_df = build_external_total_balance_summary(panels)
            ext_totals = ext_balance_df["Total_Students"].tolist()
            counts_list = [len(p["projects"]) for p in panels]
            s1_panels = sum(1 for p in panels if p.get("session_name") == "Session 1")
            s2_panels = sum(1 for p in panels if p.get("session_name") == "Session 2")
            unique_rooms_used = len({p["venue"] for p in panels})

            self.log(
                f"✅ Created {len(panels)} FAT panels (Session 1: {s1_panels}, Session 2: {s2_panels}) for {total_projects} students "
                f"(Panel Min: {min(counts_list)}, Max: {max(counts_list)} | "
                f"External Min: {min(ext_totals)}, Max: {max(ext_totals)} students/examiner) "
                f"using {unique_rooms_used}/{total_rooms} rooms."
            )

            summary_rows = []
            room_map = {r: {"panels": [], "projects": 0} for r in rooms}

            for p in panels:
                short_type = "Off-Campus" if p["project_type"] == "Off-Campus Internship" else "In-House"
                room_map[p["venue"]]["panels"].append(
                    f"P-{p['panel_no']} ({p['programme']} - {short_type} | {p['exam_date']} {p.get('session_name', '')})"
                )
                room_map[p["venue"]]["projects"] += len(p["projects"])

                summary_rows.append({
                    "Panel_No": p["panel_no"],
                    "Programme": p["programme"],
                    "Project_Type": p["project_type"],
                    "Exam_Date": p["exam_date"],
                    "Session": p.get("session_name", ""),
                    "Exam_Time": p["exam_time"],
                    "Venue": p["venue"],
                    "External_Examiner": p["ie_name"],
                    "Panel_Incharge": p["pi_name"],
                    "Number_of_Projects_Assigned": len(p["projects"]),
                })

            room_summary_rows = [
                {
                    "Venue": r,
                    "Panels_Count": len(room_map[r]["panels"]),
                    "Panels_List": ", ".join(room_map[r]["panels"]) if room_map[r]["panels"] else "Unused",
                    "Total_Projects": room_map[r]["projects"],
                }
                for r in rooms
            ]

            summary_df = pd.DataFrame(summary_rows).sort_values("Panel_No").reset_index(drop=True)
            ext_session_df = build_external_session_summary(panels)
            room_summary_df = pd.DataFrame(room_summary_rows)
            internal_summary_df = build_examiner_summary_df(panels, role="internal", erp_map=faculty_erp_map)
            external_summary_df = build_examiner_summary_df(panels, role="external", erp_map=faculty_erp_map)
            workload_df = build_faculty_workload(panels)

            audit_rows = [
                {
                    "Status": "WARN" if fallback_notes else "PASS",
                    "Check": "External PG/UG rule",
                    "Details": "; ".join(fallback_notes) if fallback_notes else "Every External Examiner has at most 1 PG ('M...') and 1 UG session per date.",
                },
                {
                    "Status": "PASS",
                    "Check": "2-Session Programme Schedule",
                    "Details": f"Panels distributed across Session 1 ({s1_panels} panel(s)) and Session 2 ({s2_panels} panel(s)) per File 5.",
                },
                {
                    "Status": "PASS",
                    "Check": "Examiner student balance",
                    "Details": f"Students allotted per External Examiner range from {min(ext_totals)} to {max(ext_totals)}.",
                },
                {"Status": "PASS", "Check": "Internal 1-session rule", "Details": "Every Internal Examiner (Rank 4→1) is used in at most 1 session across all days."},
                {"Status": "PASS", "Check": "Guide & Room conflicts", "Details": "Zero guide overlaps and zero simultaneous room/faculty double-bookings."},
                {"Status": "INFO", "Check": "Panel load balance", "Details": f"{total_projects} student(s) across {len(panels)} panel(s) (Min: {min(counts_list)}, Max: {max(counts_list)})."},
            ]

            self.latest_export_context = {
                "rooms": rooms,
                "faculty_erp_map": faculty_erp_map,
                "logo": clean_logo_img,
                "semester": semester,
                "exam_title": exam_title,
                "total_projects": total_projects,
                "total_faculty": total_faculty,
                "schedule_pdf": out_schedule_pdf,
                "summary_pdf": out_summary_pdf,
                "schedule_docx": out_schedule_docx,
                "summary_docx": out_summary_docx,
                "excel": out_excel,
                "audit": out_audit,
            }
            self.set_progress(0.55)

            self.log(f"📄 1/6 Exporting FAT Panel Schedule PDF -> {out_schedule_pdf}...")
            export_schedule_pdf(panels, clean_logo_img, semester, exam_title, out_schedule_pdf)
            self.set_progress(0.68)

            self.log(f"📋 2/6 Exporting FAT Summary Report PDF -> {out_summary_pdf}...")
            export_summary_pdf(
                panels, summary_df, ext_session_df, ext_balance_df, room_summary_df,
                internal_summary_df, external_summary_df,
                total_projects, total_faculty, total_rooms,
                clean_logo_img, semester, exam_title, out_summary_pdf
            )
            self.set_progress(0.80)

            self.log(f"📝 3/6 Exporting FAT Panel Schedule Word -> {out_schedule_docx}...")
            export_schedule_docx(panels, clean_logo_img, semester, exam_title, out_schedule_docx)
            self.set_progress(0.88)

            self.log(f"📑 4/6 Exporting FAT Summary Report Word -> {out_summary_docx}...")
            export_summary_docx(
                panels, summary_df, ext_session_df, ext_balance_df, room_summary_df,
                internal_summary_df, external_summary_df,
                total_projects, total_faculty, total_rooms,
                clean_logo_img, semester, exam_title, out_summary_docx
            )
            self.set_progress(0.94)

            self.log(f"📊 5/6 Exporting FAT Allocation Excel -> {out_excel}...")
            export_allocation_excel(
                panels, summary_df, ext_session_df, ext_balance_df, room_summary_df,
                internal_summary_df, external_summary_df, workload_df, audit_rows, out_excel
            )
            self.set_progress(0.97)

            self.log(f"🧾 6/6 Writing FAT Audit Report -> {out_audit}...")
            with open(out_audit, "w", encoding="utf-8") as audit_file:
                audit_file.write(f"VIT SCORE FAT PANEL ALLOCATION AUDIT\nExam: {exam_title} | Semester: {semester}\n")
                audit_file.write(f"Students: {total_projects} | Faculty: {total_faculty} | Panels: {len(panels)} | Rooms: {total_rooms}\n\n")
                for item in audit_rows:
                    audit_file.write(f"[{item['Status']}] {item['Check']}: {item['Details']}\n")
                audit_file.write("\nINTERNAL EXAMINER SUMMARY\n" + internal_summary_df.to_string(index=False) + "\n")
                audit_file.write("\nEXTERNAL EXAMINER SUMMARY\n" + external_summary_df.to_string(index=False) + "\n")
                audit_file.write("\nEXTERNAL EXAMINER BALANCED STUDENT TOTALS\n" + ext_balance_df.to_string(index=False) + "\n")
                audit_file.write("\nEXTERNAL EXAMINER SESSION SUMMARY\n" + ext_session_df.to_string(index=False) + "\n")
                audit_file.write("\nFACULTY WORKLOAD\n" + workload_df.to_string(index=False))

            self.set_progress(1.0)
            self.log(f"✅ ALL DONE! All 6 files saved in: {output_dir}")
            self.after(0, lambda: messagebox.showinfo(
                "FAT Generation Complete",
                f"Files generated for '{exam_title}' ({semester}) in:\n{output_dir}\n\n"
                f"1. {os.path.basename(out_schedule_pdf)}\n"
                f"2. {os.path.basename(out_summary_pdf)}\n"
                f"3. {os.path.basename(out_schedule_docx)}\n"
                f"4. {os.path.basename(out_summary_docx)}\n"
                f"5. {os.path.basename(out_excel)}\n"
                f"6. {os.path.basename(out_audit)}",
            ))

        except PermissionError as pe:
            msg = f"Close open PDF/Word/Excel file and retry:\n{pe}"
            self.log(f"❌ FILE LOCKED: {msg}")
            self.after(0, lambda: messagebox.showerror("File Open Error", msg))
        except Exception as e:
            err_msg = str(e)
            self.log(f"❌ ERROR: {err_msg}")
            self.after(0, lambda: messagebox.showerror("FAT Processing Error", err_msg))
        finally:
            self.after(0, lambda: self.generate_btn.configure(state="normal", text="⚡ GENERATE FAT PDF & WORD FILES"))

    def open_manual_allocation_editor(self, panels):
        win = ctk.CTkToplevel(self)
        win.title("FAT Allocation Preview & Manual Panel Editor")
        win.geometry("1120x560")
        win.transient(self)
        ctk.CTkLabel(win, text="FAT ALLOCATION PREVIEW — double-click a row to edit Venue / Date / Time", font=("Segoe UI", 15, "bold")).pack(padx=12, pady=10)

        frame = ctk.CTkFrame(win)
        frame.pack(fill="both", expand=True, padx=12, pady=8)
        cols = ("Panel", "Programme", "Project Type", "External Examiner", "Panel In-charge", "Date", "Session", "Time", "Venue", "Students")
        tree = ttk.Treeview(frame, columns=cols, show="headings", height=17)
        for col in cols:
            tree.heading(col, text=col)
            width = 82 if col in ("Panel", "Session", "Students") else 120
            if col in ("Programme", "Project Type", "External Examiner", "Panel In-charge"):
                width = 160
            tree.column(col, width=width, anchor="center")
        tree.pack(side="left", fill="both", expand=True)
        scroll = ttk.Scrollbar(frame, orient="vertical", command=tree.yview)
        scroll.pack(side="right", fill="y")
        tree.configure(yscrollcommand=scroll.set)

        def refresh():
            tree.delete(*tree.get_children())
            for p in panels:
                tree.insert("", "end", iid=str(p["panel_no"]), values=(
                    p["panel_no"], p["programme"], p["project_type"], p["ie_name"], p["pi_name"],
                    p["exam_date"], p.get("session_name", ""), p["exam_time"], p["venue"], len(p["projects"]),
                ))

        panel_snapshot = {}

        def edit_row(_event=None):
            selected = tree.selection()
            if not selected:
                return
            panel = next((x for x in panels if str(x["panel_no"]) == selected[0]), None)
            if not panel:
                return
            for field, label in (
                ("ie_norm", "External Examiner Name"),
                ("pi_norm", "Panel In-charge Name"),
                ("venue", "Venue"),
                ("exam_date", "FAT Date"),
                ("session_name", "Session (Session 1 / Session 2)"),
                ("exam_time", "FAT Time"),
            ):
                value = simpledialog.askstring("Edit FAT Panel", f"Panel {panel['panel_no']} — {label}:", initialvalue=str(panel.get(field, "")), parent=win)
                if value is None:
                    panel.update(panel_snapshot)
                    refresh()
                    return
                if not value.strip():
                    messagebox.showwarning("Invalid value", f"{label} cannot be blank.", parent=win)
                    panel.update(panel_snapshot)
                    refresh()
                    return
                if field in ("ie_norm", "pi_norm"):
                    panel[field] = " & ".join(normalize_name(part) for part in value.split("&") if part.strip())
                    panel["ie_name" if field == "ie_norm" else "pi_name"] = value.strip()
                else:
                    panel[field] = value.strip()

            issues = detect_fat_conflicts(panels)
            if issues:
                messagebox.showerror("FAT Conflict Detected", "Changes reverted due to conflicts:\n\n" + "\n".join(issues[:20]), parent=win)
                panel.update(panel_snapshot)
            refresh()

        def begin_edit(event):
            sel = tree.selection()
            if sel:
                target = next((x for x in panels if str(x["panel_no"]) == sel[0]), None)
                if target:
                    panel_snapshot.clear()
                    panel_snapshot.update({k: target.get(k) for k in ("venue", "exam_date", "session_name", "exam_time", "ie_norm", "pi_norm", "ie_name", "pi_name")})
            edit_row(event)

        tree.bind("<Double-1>", begin_edit)
        refresh()
        button_row = ctk.CTkFrame(win, fg_color="transparent")
        button_row.pack(pady=10)
        ctk.CTkButton(button_row, text="Save Edits & Regenerate Reports", command=lambda: self.save_manual_edits(win)).pack(side="left", padx=8)
        ctk.CTkButton(button_row, text="Close Preview", command=win.destroy).pack(side="left", padx=8)

    def save_manual_edits(self, preview_window=None):
        panels = getattr(self, "latest_panels", [])
        if not panels:
            messagebox.showwarning("No Allocation", "Generate an allocation first.")
            return
        issues = detect_fat_conflicts(panels)
        if issues:
            messagebox.showerror("FAT Conflict Detected", "Cannot save edited allocation:\n\n" + "\n".join(issues[:30]))
            return
        context = getattr(self, "latest_export_context", None)
        if not context:
            messagebox.showerror("Export Context Missing", "Generate the allocation again first.")
            return
        try:
            rooms = context["rooms"]
            faculty_erp_map = context.get("faculty_erp_map", {})
            room_map = {r: {"panels": [], "projects": 0} for r in rooms}
            summary_rows = []
            for panel in panels:
                room = panel.get("venue", "")
                if room not in room_map:
                    raise ValueError(f"Panel {panel['panel_no']} uses room '{room}', which is not in the uploaded Room List.")
                short_type = "Off-Campus" if panel["project_type"] == "Off-Campus Internship" else "In-House"
                room_map[room]["panels"].append(f"P-{panel['panel_no']} ({panel['programme']} - {short_type} | {panel['exam_date']} {panel.get('session_name', '')})")
                room_map[room]["projects"] += len(panel["projects"])
                summary_rows.append({
                    "Panel_No": panel["panel_no"],
                    "Programme": panel["programme"],
                    "Project_Type": panel["project_type"],
                    "Exam_Date": panel["exam_date"],
                    "Session": panel.get("session_name", ""),
                    "Exam_Time": panel["exam_time"],
                    "Venue": room,
                    "External_Examiner": panel["ie_name"],
                    "Panel_Incharge": panel["pi_name"],
                    "Number_of_Projects_Assigned": len(panel["projects"]),
                })
            summary_df = pd.DataFrame(summary_rows).sort_values("Panel_No").reset_index(drop=True)
            ext_session_df = build_external_session_summary(panels)
            ext_balance_df = build_external_total_balance_summary(panels)
            room_summary_df = pd.DataFrame([
                {"Venue": r, "Panels_Count": len(d["panels"]), "Panels_List": ", ".join(d["panels"]) if d["panels"] else "Unused", "Total_Projects": d["projects"]}
                for r, d in room_map.items()
            ])
            internal_summary_df = build_examiner_summary_df(panels, role="internal", erp_map=faculty_erp_map)
            external_summary_df = build_examiner_summary_df(panels, role="external", erp_map=faculty_erp_map)
            workload_df = build_faculty_workload(panels)
            audit_rows = [{"Status": "PASS", "Check": "Manual FAT review", "Details": "Revalidated all single-session internal, guide, and room rules."}]
            c = context
            export_schedule_pdf(panels, c["logo"], c["semester"], c["exam_title"], c["schedule_pdf"])
            export_summary_pdf(
                panels, summary_df, ext_session_df, ext_balance_df, room_summary_df,
                internal_summary_df, external_summary_df,
                c["total_projects"], c["total_faculty"], len(rooms), c["logo"], c["semester"], c["exam_title"], c["summary_pdf"]
            )
            export_schedule_docx(panels, c["logo"], c["semester"], c["exam_title"], c["schedule_docx"])
            export_summary_docx(
                panels, summary_df, ext_session_df, ext_balance_df, room_summary_df,
                internal_summary_df, external_summary_df,
                c["total_projects"], c["total_faculty"], len(rooms), c["logo"], c["semester"], c["exam_title"], c["summary_docx"]
            )
            export_allocation_excel(
                panels, summary_df, ext_session_df, ext_balance_df, room_summary_df,
                internal_summary_df, external_summary_df, workload_df, audit_rows, c["excel"]
            )
            with open(c["audit"], "w", encoding="utf-8") as f:
                f.write(f"MANUALLY UPDATED FAT AUDIT\nExam: {c['exam_title']} | Semester: {c['semester']}\n")
                for row in audit_rows:
                    f.write(f"[{row['Status']}] {row['Check']}: {row['Details']}\n")
                f.write("\nINTERNAL EXAMINER SUMMARY\n" + internal_summary_df.to_string(index=False) + "\n")
                f.write("\nEXTERNAL EXAMINER SUMMARY\n" + external_summary_df.to_string(index=False) + "\n")
                f.write("\nEXTERNAL EXAMINER BALANCED STUDENT TOTALS\n" + ext_balance_df.to_string(index=False) + "\n")
                f.write("\nEXTERNAL EXAMINER SESSION SUMMARY\n" + ext_session_df.to_string(index=False) + "\n")
                f.write("\nFACULTY WORKLOAD\n" + workload_df.to_string(index=False))
            messagebox.showinfo("Saved", "Manual FAT edits validated and all output files regenerated.")
            if preview_window is not None:
                preview_window.destroy()
        except Exception as exc:
            messagebox.showerror("Save Failed", str(exc))

    def open_latest_preview(self):
        if not getattr(self, "latest_panels", None):
            messagebox.showinfo("FAT Preview", "Generate a FAT allocation first.")
            return
        self.open_manual_allocation_editor(self.latest_panels)

    def reset_all(self):
        self.sub_file_path = None
        self.fac_file_path = None
        self.logo_file_path = None
        self.room_file_path = None
        self.prog_sched_file_path = None
        self.output_dir = None
        self.latest_panels = []

        self.sub_label.configure(text="No student file selected", text_color="#b8b8d1")
        self.fac_label.configure(text="2 Sheets: External & Internal Examiner", text_color="#b8b8d1")
        self.logo_label.configure(text="No logo selected (PNG/JPG)", text_color="#b8b8d1")
        self.room_label.configure(text="No room list (XLSX/CSV/TXT)", text_color="#b8b8d1")
        self.prog_sched_label.configure(text="Programme, Review Date, Session 1 & Session 2 (XLSX/CSV)", text_color="#b8b8d1")
        self.out_dir_label.configure(text="Same folder as script (click to browse & choose)", text_color="#b8b8d1")

        self.sem_entry.delete(0, "end")
        self.title_entry.delete(0, "end")
        self.title_entry.insert(0, DEFAULT_EXAM_TITLE)
        self.focus()

        self.set_progress(0)
        self.status_box.delete("1.0", "end")
        self.log("🔄 Reset complete. Ready for FAT files.")

    def toggle_theme(self):
        if self.theme_switch.get() == 1:
            ctk.set_appearance_mode("dark")
            self.configure(fg_color=self.bg_main)
        else:
            ctk.set_appearance_mode("light")
            self.configure(fg_color="#f3e8ff")


if __name__ == "__main__":
    app = VITFATSchedulerGUI()
    app.mainloop()
