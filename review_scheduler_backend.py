import io
import math
import os
import re
from collections import defaultdict
import numpy as np
import pandas as pd
from erp_ids import display_erp, display_erp_frame, display_erp_labels
from PIL import Image
from fpdf import FPDF, XPos, YPos
from docx import Document
from docx.shared import Inches, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_ALIGN_VERTICAL
from docx.oxml import parse_xml
from docx.oxml.ns import nsdecls

DEFAULT_MODE = "Offline"
DEFAULT_EXAM_TITLE = "Review-1"


# =====================================================================
# 1. BACKEND DATA, PDF & WORD (.DOCX) GENERATION LOGIC
# =====================================================================

def prepare_clean_logo(logo_path: str) -> Image.Image:
    """Convert black background to white and crop tightly in memory (no disk file created)."""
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
    final_img = Image.alpha_composite(white_bg, clean).convert("RGB")
    return final_img


def normalize_name(name: str) -> str:
    """Normalize faculty names for conflict checking (ignores titles and parenthetical ERP/details)."""
    s = re.sub(r"\([^)]*\)", "", str(name)).upper().strip()
    s = re.sub(r"^(DR\.?|MRS\.?|MR\.?|MS\.?|PROF\.?)\s+", "", s)
    s = re.sub(r"[^A-Z0-9\s]", " ", s)
    return " ".join(s.split())


def normalize_prog_key(prog: str) -> str:
    """Normalize programme names (e.g. 'M.Sc (AI)' -> 'MSCAI') for reliable matching."""
    return re.sub(r"[^a-z0-9]", "", str(prog).lower())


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
    """Compact key for matching project types in schedule lookup."""
    return "offcampus" if normalize_project_type(ptype) == "Off-Campus Internship" else "inhouse"


def normalize_slot_key(date_str: str, time_str: str) -> tuple[str, str]:
    """Normalize date and time strings so identical slots reuse rooms without collisions."""
    d_norm = re.sub(r"\s+", " ", str(date_str).strip().lower())
    t_norm = re.sub(r"\s+", " ", str(time_str).strip().lower())
    return (d_norm, t_norm)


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
    """Convert Exam Title into a safe filename prefix."""
    clean = re.sub(r"[^A-Za-z0-9\-]+", "_", text.strip()).strip("_")
    return clean or "Schedule"


def get_examiner_role_label(exam_title: str) -> str:
    """Return 'External Examiner' if Exam Title is Final Review, else 'Internal Examiner'."""
    norm_title = re.sub(r"[^a-z0-9]", "", str(exam_title).lower())
    return "External Examiner" if norm_title == "finalreview" else "Internal Examiner"


def clean_mobile(val) -> str:
    """Clean numeric string value such as Mobile or ERP ID (handles float '.0' from Excel)."""
    if pd.isna(val):
        return ""
    s = str(val).strip()
    if s.endswith(".0"):
        s = s[:-2]
    return "" if s.lower() == "nan" else s


def clean_email(val) -> str:
    """Clean email string."""
    if pd.isna(val):
        return ""
    s = str(val).strip()
    return "" if s.lower() == "nan" else s


def clean_date_val(val) -> str:
    """Format Excel date or string cleanly (e.g., DD-MM-YYYY)."""
    if pd.isna(val):
        return "TBD"
    if isinstance(val, (pd.Timestamp,)):
        return val.strftime("%d-%m-%Y")
    s = str(val).strip()
    if not s or s.lower() == "nan":
        return "TBD"
    if re.match(r"^\d{4}-\d{2}-\d{2}\s+00:00:00$", s):
        parts = s.split()[0].split("-")
        return f"{parts[2]}-{parts[1]}-{parts[0]}"
    return s


def clean_time_val(val) -> str:
    """Format Excel time or string cleanly."""
    if pd.isna(val):
        return "TBD"
    s = str(val).strip()
    return "TBD" if not s or s.lower() == "nan" else s


def format_faculty_display(name: str, mob: str = "", email: str = "", is_incharge: bool = False) -> str:
    """Format faculty name with Mob No (and Email for Panel In-charge)."""
    details = []
    if mob:
        details.append(f"Mob No: {mob}")
    if is_incharge and email:
        details.append(f"Mail: {email}")
    if details:
        return f"{name} ({', '.join(details)})"
    return name


def find_col(columns, keywords):
    """Find the first column matching any keyword (ignores case, spaces, underscores)."""
    cleaned = {c: re.sub(r"[^a-z0-9]", "", str(c).lower()) for c in columns}
    for kw in keywords:
        kw_clean = re.sub(r"[^a-z0-9]", "", kw.lower())
        for orig_col, norm_col in cleaned.items():
            if kw_clean in norm_col:
                return orig_col
    return None


def load_submissions_file(file_path: str) -> pd.DataFrame:
    """Locate the sheet and header row containing student project records."""
    xls = pd.ExcelFile(file_path)
    best_df = None

    for sheet in xls.sheet_names:
        raw = pd.read_excel(file_path, sheet_name=sheet, header=None)
        for r_idx in range(min(10, len(raw))):
            row_vals = [str(v).strip().lower() for v in raw.iloc[r_idx].tolist()]
            has_reg = any("reg" in v or "roll" in v for v in row_vals)
            has_student = any("student" in v or "name" in v for v in row_vals)
            has_proj = any(k in v for v in row_vals for k in ("title", "guide", "gudie", "domain", "project"))
            if has_reg and has_student and has_proj:
                df = pd.read_excel(file_path, sheet_name=sheet, header=r_idx, dtype=object)
                df = df.dropna(how="all").reset_index(drop=True)
                if best_df is None or len(df) > len(best_df):
                    best_df = df
                break

    if best_df is None:
        target = "Submissions" if "Submissions" in xls.sheet_names else xls.sheet_names[0]
        best_df = pd.read_excel(file_path, sheet_name=target, dtype=object).dropna(how="all").reset_index(drop=True)

    best_df.columns = best_df.columns.astype(str).str.strip()
    return best_df


def load_faculty_file(file_path: str) -> pd.DataFrame:
    """Locate the sheet and header row containing faculty names and ranks."""
    xls = pd.ExcelFile(file_path)
    for sheet in xls.sheet_names:
        raw = pd.read_excel(file_path, sheet_name=sheet, header=None)
        for r_idx in range(min(10, len(raw))):
            row_vals = [str(v).strip().lower() for v in raw.iloc[r_idx].tolist()]
            if any("name" in v for v in row_vals) and any("rank" in v for v in row_vals):
                df = pd.read_excel(file_path, sheet_name=sheet, header=r_idx, dtype=object)
                df = df.dropna(how="all").reset_index(drop=True)
                df.columns = df.columns.astype(str).str.strip()
                return df

    df = pd.read_excel(file_path, dtype=object).dropna(how="all").reset_index(drop=True)
    df.columns = df.columns.astype(str).str.strip()
    return df


def load_rooms_file(file_path: str) -> dict[str, int]:
    """Load rooms and their panel capacities {Room Name: No of panels} from Excel, CSV, or TXT."""
    ext = os.path.splitext(file_path)[1].lower()
    if ext == ".txt":
        with open(file_path, "r", encoding="utf-8") as f:
            rooms = [line.strip() for line in f if line.strip()]
        return {r: 1 for r in dict.fromkeys(rooms)}

    df = pd.read_csv(file_path) if ext == ".csv" else pd.read_excel(file_path)
    df = df.dropna(how="all").reset_index(drop=True)
    df.columns = df.columns.astype(str).str.strip()

    room_col = find_col(df.columns, ["roomno", "room", "venue", "hall", "classroom", "lab", "location"])
    cap_col = find_col(df.columns, ["noofpanels", "panels", "panelcount", "capacity", "count", "limit"])
    block_col = find_col(df.columns, ["block", "building", "prefix"])

    room_capacities: dict[str, int] = {}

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

            cap = 1
            if cap_col and pd.notna(row[cap_col]):
                try:
                    parsed = int(float(str(row[cap_col]).strip()))
                    cap = max(1, parsed)
                except ValueError:
                    raise ValueError(
                        f"Invalid 'No of panels' value '{row[cap_col]}' for room '{full_room}'. Use a positive integer."
                    )

            room_capacities[full_room] = cap
    else:
        target_col = df.columns[1] if len(df.columns) > 1 and "sno" in re.sub(r"[^a-z]", "", df.columns[0].lower()) else df.columns[0]
        header_str = str(target_col).strip()
        if re.search(r"\d", header_str) and not header_str.lower().startswith("unnamed"):
            room_capacities[header_str] = 1
        for val in df[target_col].dropna():
            s = str(val).strip()
            if s and s.lower() != "nan":
                room_capacities[s] = 1

    if not room_capacities:
        raise ValueError("No valid room names found in the selected Room List file.")
    return room_capacities


def load_programme_schedule_file(file_path: str) -> dict[tuple[str, str], tuple[str, str]]:
    """
    Load (Programme, Project Type) -> (Review Date, Review Time) mapping from Excel or CSV.
    Supports optional 'Project Type' column; if absent or blank for a row, stores ('prog_key', '*')
    as a fallback so both In-House and Off-Campus Internship for that programme inherit it.
    """
    ext = os.path.splitext(file_path)[1].lower()
    if ext == ".csv":
        df = pd.read_csv(file_path).dropna(how="all").reset_index(drop=True)
    else:
        xls = pd.ExcelFile(file_path)
        df = None
        for sheet in xls.sheet_names:
            raw = pd.read_excel(file_path, sheet_name=sheet, header=None)
            for r_idx in range(min(10, len(raw))):
                row_vals = [str(v).strip().lower() for v in raw.iloc[r_idx].tolist()]
                if any("prog" in v or "branch" in v for v in row_vals) and any("date" in v for v in row_vals):
                    df = pd.read_excel(file_path, sheet_name=sheet, header=r_idx).dropna(how="all").reset_index(drop=True)
                    break
            if df is not None:
                break
        if df is None:
            df = pd.read_excel(file_path).dropna(how="all").reset_index(drop=True)

    df.columns = df.columns.astype(str).str.strip()

    prog_col = find_col(df.columns, ["programme", "program", "branch", "course"])
    type_col = find_col(df.columns, ["projecttype", "category", "type"])
    date_col = find_col(df.columns, ["reviewdate", "examdate", "date"])
    time_col = find_col(df.columns, ["reviewtime", "examtime", "timeslot", "slot", "time"])

    if not prog_col or not date_col or not time_col:
        raise ValueError(
            "The Programme Schedule file must have columns for 'Programme', 'Review Date', and 'Review Time' "
            "(and optionally 'Project Type')."
        )

    schedule_map: dict[tuple[str, str], tuple[str, str]] = {}
    for _, row in df.iterrows():
        raw_prog = str(row[prog_col]).strip() if pd.notna(row[prog_col]) else ""
        if not raw_prog or raw_prog.lower() == "nan":
            continue
        norm_prog = normalize_prog_key(raw_prog)
        rev_date = clean_date_val(row[date_col])
        rev_time = clean_time_val(row[time_col])

        raw_type = str(row[type_col]).strip() if (type_col and pd.notna(row[type_col])) else ""
        if raw_type and raw_type.lower() != "nan":
            t_key = normalize_type_key(raw_type)
            schedule_map[(norm_prog, t_key)] = (rev_date, rev_time)
            if (norm_prog, "*") not in schedule_map:
                schedule_map[(norm_prog, "*")] = (rev_date, rev_time)
        else:
            schedule_map[(norm_prog, "*")] = (rev_date, rev_time)

    if not schedule_map:
        raise ValueError("No valid programme schedules found in the Programme Schedule file.")

    return schedule_map


def load_frozen_panels_for_next_review(
    workbook_path: str,
    prog_schedule_map: dict[tuple[str, str], tuple[str, str]],
) -> tuple[list[dict], int]:
    """
    Load exact panels & students from a prior Allocation_Workbook.xlsx (e.g., Review-1)
    and apply the new Review-2 dates and times from prog_schedule_map.
    """
    xls = pd.ExcelFile(workbook_path)
    if "Panel Allocation" not in xls.sheet_names or "Project Details" not in xls.sheet_names:
        raise ValueError(
            "Invalid Allocation Workbook: expected 'Panel Allocation' and 'Project Details' sheets "
            "generated from Review-1."
        )

    df_panels = pd.read_excel(workbook_path, sheet_name="Panel Allocation").dropna(how="all").reset_index(drop=True)
    df_projects = pd.read_excel(workbook_path, sheet_name="Project Details", dtype=object).dropna(how="all").reset_index(drop=True)

    if df_panels.empty or df_projects.empty:
        raise ValueError("The selected Allocation Workbook contains no panel or project records.")

    def _clean_cell(val, default=""):
        if pd.isna(val):
            return default
        s = str(val).strip()
        return default if s.lower() == "nan" else s

    projects_by_panel: dict[int, list[dict]] = defaultdict(list)
    for _, row in df_projects.iterrows():
        p_no = int(row["Panel_No"])
        projects_by_panel[p_no].append({
            "programme": _clean_cell(row.get("programme", "")),
            "reg_no": _clean_cell(row.get("reg_no", "")),
            "student_name": _clean_cell(row.get("student_name", "")),
            "project_type": normalize_project_type(row.get("project_type", "")),
            "project_title": _clean_cell(row.get("project_title", "")),
            "domain": _clean_cell(row.get("domain", "")),
            "guide_name": display_erp_labels(_clean_cell(row.get("guide_name", ""))),
            "guide_erp_id": display_erp(row.get("guide_erp_id", "")),
            "abstract_link": _clean_cell(row.get("abstract_link", "")),
            "mode": _clean_cell(row.get("mode", DEFAULT_MODE), DEFAULT_MODE),
        })

    panels: list[dict] = []
    faculty_set: set[str] = set()

    for _, row in df_panels.sort_values("panel_no").iterrows():
        p_no = int(row["panel_no"])
        prog_name = _clean_cell(row["programme"])
        proj_type = normalize_project_type(row["project_type"])
        ie_name = _clean_cell(row["ie_name"])
        pi_name = _clean_cell(row["pi_name"])
        mode_val = _clean_cell(row.get("mode", DEFAULT_MODE), DEFAULT_MODE)

        ie_norm = " & ".join(normalize_name(x) for x in ie_name.split(" & ") if x.strip())
        pi_norm = " & ".join(normalize_name(x) for x in pi_name.split(" & ") if x.strip())
        faculty_set.update(filter(None, ie_norm.split(" & ")))
        faculty_set.update(filter(None, pi_norm.split(" & ")))

        p_key = normalize_prog_key(prog_name)
        t_key = normalize_type_key(proj_type)
        new_date, new_time = prog_schedule_map.get(
            (p_key, t_key), prog_schedule_map.get((p_key, "*"), ("TBD", "TBD"))
        )

        panel_projects = projects_by_panel.get(p_no, [])
        if not panel_projects:
            raise ValueError(f"Panel {p_no} in the prior Allocation Workbook has no assigned projects.")

        for proj in panel_projects:
            proj["mode"] = mode_val

        panels.append({
            "panel_no": p_no,
            "base_panel_no": p_no,
            "venue": "TBD",
            "ie_name": ie_name,
            "ie_norm": ie_norm,
            "pi_name": pi_name,
            "pi_norm": pi_norm,
            "programme": prog_name,
            "project_type": proj_type,
            "mode": mode_val,
            "exam_date": new_date,
            "exam_time": new_time,
            "projects": panel_projects,
        })

    return panels, len(faculty_set)


def build_base_panels(df_fac: pd.DataFrame) -> tuple[list[dict], dict[str, str]]:
    """
    Pair faculty into base panel teams WITHOUT locking rooms yet.
    Rooms are assigned dynamically per (Date, Time) slot so different dates reuse the same rooms.
    - Examiner (ie) is picked from top (lower rank number / lower ERP ID on tie).
    - Panel In-charge (pi) is picked from bottom (higher rank number / highest ERP ID on tie).
    Also returns a normalized faculty name -> ERP ID lookup map as fallback.
    """
    name_col = find_col(df_fac.columns, ["facultyname", "name"]) or df_fac.columns[0]
    rank_col = find_col(df_fac.columns, ["rank"]) or df_fac.columns[-1]
    erp_col = find_col(df_fac.columns, ["erpid", "erp", "empid", "id"])
    mob_col = find_col(df_fac.columns, ["mobile", "mob", "phone", "contact"])
    mail_col = find_col(df_fac.columns, ["email", "mail"])

    df_fac = df_fac[df_fac[name_col].notna()].copy()
    df_fac[name_col] = df_fac[name_col].astype(str).str.strip()
    df_fac = df_fac[df_fac[name_col] != ""].copy()
    df_fac[rank_col] = pd.to_numeric(df_fac[rank_col], errors="coerce").fillna(4).astype(int)
    df_fac["Norm_Name"] = df_fac[name_col].apply(normalize_name)

    faculty_erp_map: dict[str, str] = {}
    if erp_col:
        for _, f_row in df_fac.iterrows():
            erp_str = display_erp(f_row[erp_col])
            if erp_str and f_row["Norm_Name"] not in faculty_erp_map:
                faculty_erp_map[f_row["Norm_Name"]] = erp_str

    if erp_col:
        df_fac["_erp_num"] = pd.to_numeric(df_fac[erp_col].map(display_erp), errors="coerce").fillna(-1)
        sort_cols = [rank_col, "_erp_num", name_col]
    else:
        sort_cols = [rank_col, name_col]

    df_sorted = df_fac.sort_values(by=sort_cols, ascending=[True] * len(sort_cols)).reset_index(drop=True)

    n = len(df_sorted)
    num_panels = n // 2
    base_panels = []

    for i in range(num_panels):
        ie = df_sorted.iloc[i]
        pi = df_sorted.iloc[n - 1 - i]

        if erp_col and ie[rank_col] == pi[rank_col] and ie["_erp_num"] > pi["_erp_num"]:
            ie, pi = pi, ie

        ie_mob = clean_mobile(ie[mob_col]) if mob_col else ""
        pi_mob = clean_mobile(pi[mob_col]) if mob_col else ""
        pi_mail = clean_email(pi[mail_col]) if mail_col else ""

        ie_display = format_faculty_display(ie[name_col], mob=ie_mob, is_incharge=False)
        pi_display = format_faculty_display(pi[name_col], mob=pi_mob, email=pi_mail, is_incharge=True)

        base_panels.append({
            "base_panel_no": i + 1,
            "venue": "TBD",
            "ie_name": ie_display,
            "ie_norm": ie["Norm_Name"],
            "pi_name": pi_display,
            "pi_norm": pi["Norm_Name"],
        })

    if n % 2 == 1 and base_panels:
        extra = df_sorted.iloc[num_panels]
        extra_mob = clean_mobile(extra[mob_col]) if mob_col else ""
        extra_mail = clean_email(extra[mail_col]) if mail_col else ""
        extra_display = format_faculty_display(extra[name_col], mob=extra_mob, email=extra_mail, is_incharge=True)

        base_panels[0]["pi_name"] += f" & {extra_display}"
        base_panels[0]["pi_norm"] += f" & {extra['Norm_Name']}"

    return base_panels, faculty_erp_map


def _allocate_equal_load_panels(group_sizes: list[int], total_available_panels: int) -> list[int]:
    """
    Allocate available panels across (Programme, Project Type) groups so that the
    maximum projects-per-panel across ALL groups is minimized (min-max fairness).
    """
    num_groups = len(group_sizes)
    if num_groups == 0:
        return []

    clean_sizes = [max(0, int(size)) for size in group_sizes]
    if any(size == 0 for size in clean_sizes):
        raise ValueError("Internal allocation error: empty Programme / Project Type group.")

    total_projects = sum(clean_sizes)
    if total_projects == 0:
        return [0] * num_groups

    if total_available_panels < num_groups:
        raise ValueError(
            f"Found {num_groups} (Programme + Project Type) groups, but only "
            f"{total_available_panels} faculty panels exist. Each group needs "
            "at least one dedicated panel. Add faculty or revise the grouping."
        )

    usable_panels = min(int(total_available_panels), total_projects)
    counts = [1] * num_groups

    while sum(counts) < usable_panels:
        splittable = [i for i in range(num_groups) if counts[i] < clean_sizes[i]]
        if not splittable:
            break

        best_idx = max(
            splittable,
            key=lambda i: (
                clean_sizes[i] / counts[i],
                math.ceil(clean_sizes[i] / counts[i]),
                clean_sizes[i],
                -i,
            ),
        )
        counts[best_idx] += 1

    return counts


def _rebalance_bucket_panels(prog_panels: list[dict]) -> None:
    """
    Rebalance projects across panels inside the same (Programme, Project Type) bucket
    so max(projects) - min(projects) <= 1 wherever guide constraints allow.
    """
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
            for mid in prog_panels[1:-1]:
                if len(mid["projects"]) - len(least["projects"]) >= 1:
                    for m_idx, m_proj in enumerate(mid["projects"]):
                        m_guide = normalize_name(m_proj.get("guide_name", ""))
                        if not panel_has_guide(least, m_guide):
                            for h_idx, h_proj in enumerate(most["projects"]):
                                h_guide = normalize_name(h_proj.get("guide_name", ""))
                                if not panel_has_guide(mid, h_guide):
                                    least["projects"].append(mid["projects"].pop(m_idx))
                                    mid["projects"].append(most["projects"].pop(h_idx))
                                    moved = True
                                    break
                        if moved:
                            break
                if moved:
                    break

        if not moved:
            break


def assign_rooms_by_date_slot(panels: list[dict], room_capacities: dict[str, int]) -> list[str]:
    """Assign physical rooms to panels based on each room's dynamic 'No of panels' capacity."""
    if not room_capacities:
        raise ValueError("Room List is empty. Add at least one valid room.")

    expanded_room_slots = []
    for room_name, cap in room_capacities.items():
        expanded_room_slots.extend([room_name] * max(1, int(cap)))

    total_slot_capacity = len(expanded_room_slots)
    slot_groups: dict[tuple[str, str], list[dict]] = defaultdict(list)
    for panel in panels:
        slot_groups[normalize_slot_key(panel["exam_date"], panel["exam_time"])].append(panel)

    for slot_key, slot_panels in slot_groups.items():
        slot_panels.sort(key=lambda item: item["panel_no"])
        if len(slot_panels) > total_slot_capacity:
            sample = slot_panels[0]
            raise ValueError(
                f"Room capacity shortage on {sample['exam_date']} at {sample['exam_time']}: "
                f"{len(slot_panels)} panels need to be scheduled, but total room capacity is only "
                f"{total_slot_capacity} across {len(room_capacities)} room(s). "
                "Add rooms, increase 'No of panels', or revise the programme schedule."
            )
        for idx, panel in enumerate(slot_panels):
            panel["venue"] = expanded_room_slots[idx]
    return []


def validate_submission_data(df_sub: pd.DataFrame) -> list[str]:
    """Validate essential submission fields and return blocking validation errors."""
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


def detect_allocation_conflicts(panels: list[dict], room_capacities: dict[str, int] | None = None) -> list[str]:
    """Return hard conflicts in faculty and room allocation."""
    issues = []
    faculty_slots = defaultdict(list)
    room_slots = defaultdict(list)
    cap_lookup = {r.strip().casefold(): int(c) for r, c in (room_capacities or {}).items()}
    for panel in panels:
        slot = normalize_slot_key(panel.get("exam_date", ""), panel.get("exam_time", ""))
        ie = panel.get("ie_norm", "").strip()
        pi = panel.get("pi_norm", "").strip()
        if ie and pi:
            ie_names = set(filter(None, ie.split(" & ")))
            pi_names = set(filter(None, pi.split(" & ")))
            if ie_names & pi_names:
                issues.append(f"Panel {panel['panel_no']}: Examiner and Panel In-charge overlap.")
            assigned_names = ie_names | pi_names
            for project in panel.get("projects", []):
                guide = normalize_name(project.get("guide_name", ""))
                if guide and guide in assigned_names:
                    issues.append(
                        f"Panel {panel['panel_no']}: Guide '{guide}' is assigned to assess their own project "
                        f"({project.get('reg_no', 'unknown register number')})."
                    )
        for role, raw in (("Examiner", ie), ("Panel In-charge", pi)):
            for person in filter(None, raw.split(" & ")):
                faculty_slots[(slot, person)].append((panel["panel_no"], role))
        venue = str(panel.get("venue", "")).strip()
        if venue and venue.upper() != "TBD":
            room_slots[(slot, venue.casefold())].append(panel["panel_no"])
    for (slot, person), assignments in faculty_slots.items():
        panel_ids = sorted({a[0] for a in assignments})
        if len(panel_ids) > 1:
            issues.append(f"Faculty '{person}' is assigned to multiple panels in the same date/time slot: {panel_ids}.")
    for (slot, room_lower), panel_ids in room_slots.items():
        max_allowed = cap_lookup.get(room_lower, 1)
        if len(panel_ids) > max_allowed:
            issues.append(
                f"Room '{room_lower}' is overbooked in slot {slot}: "
                f"{len(panel_ids)} panels assigned {panel_ids}, but max allowed is {max_allowed}."
            )
    return issues


def build_faculty_workload(panels: list[dict]) -> pd.DataFrame:
    """Count each faculty member's Examiner and Panel In-charge assignments."""
    workload = defaultdict(lambda: {"Examiner_Panels": 0, "Incharge_Panels": 0, "Projects": 0, "Panel_Numbers": []})
    for panel in panels:
        for person in filter(None, panel.get("ie_norm", "").split(" & ")):
            item = workload[person]
            item["Examiner_Panels"] += 1
            item["Projects"] += len(panel.get("projects", []))
            item["Panel_Numbers"].append(panel["panel_no"])
        for person in filter(None, panel.get("pi_norm", "").split(" & ")):
            item = workload[person]
            item["Incharge_Panels"] += 1
            item["Projects"] += len(panel.get("projects", []))
            item["Panel_Numbers"].append(panel["panel_no"])
    rows = []
    for name, data in sorted(workload.items()):
        rows.append({
            "Faculty_Name": name,
            **data,
            "Total_Role_Assignments": data["Examiner_Panels"] + data["Incharge_Panels"],
            "Panel_Numbers": ", ".join(map(str, sorted(set(data["Panel_Numbers"])))),
        })
    return pd.DataFrame(
        rows,
        columns=["Faculty_Name", "Examiner_Panels", "Incharge_Panels", "Total_Role_Assignments", "Projects", "Panel_Numbers"],
    )


def build_employee_summary(panels: list[dict], faculty_erp_map: dict[str, str] | None = None) -> pd.DataFrame:
    """Build Employee Summary: S.No, ERPID, Employee Name, Panel Count, Panel Number."""
    faculty_erp_map = faculty_erp_map or {}
    emp_data: dict[str, dict] = {}

    for panel in panels:
        p_no = int(panel["panel_no"])
        for raw_field, norm_field in (("ie_name", "ie_norm"), ("pi_name", "pi_norm")):
            raw_parts = [x.strip() for x in str(panel.get(raw_field, "")).split(" & ") if x.strip()]
            norm_parts = [x.strip() for x in str(panel.get(norm_field, "")).split(" & ") if x.strip()]

            for idx, n_name in enumerate(norm_parts):
                if not n_name:
                    continue
                # Strip "(Mob No: ..., Mail: ...)" to keep Employee Name clean
                raw_label = raw_parts[idx] if idx < len(raw_parts) else n_name
                clean_name = re.sub(r"\([^)]*\)", "", raw_label).strip() or n_name

                if n_name not in emp_data:
                    emp_data[n_name] = {
                        "ERPID": faculty_erp_map.get(n_name, ""),
                        "Employee Name": clean_name,
                        "panels": set(),
                    }
                emp_data[n_name]["panels"].add(p_no)

    rows = []
    for s_no, (_, info) in enumerate(sorted(emp_data.items(), key=lambda x: x[1]["Employee Name"].upper()), start=1):
        sorted_panels = sorted(info["panels"])
        rows.append({
            "S.No": s_no,
            "ERPID": display_erp(info["ERPID"]) or "-",
            "Employee Name": info["Employee Name"],
            "Panel Count": len(sorted_panels),
            "Panel Number": ", ".join(f"P-{p}" for p in sorted_panels),
        })

    return pd.DataFrame(rows, columns=["S.No", "ERPID", "Employee Name", "Panel Count", "Panel Number"])


def export_allocation_excel(
    panels: list[dict],
    summary_df: pd.DataFrame,
    room_summary_df: pd.DataFrame,
    workload_df: pd.DataFrame,
    audit_rows: list[dict],
    output_path: str,
    employee_summary_df: pd.DataFrame | None = None,
):
    """Create an Excel workbook with allocation, project details, workload and audit sheets."""
    panel_rows, project_rows = [], []
    for panel in panels:
        panel_rows.append(
            {k: panel.get(k, "") for k in ["panel_no", "programme", "project_type", "exam_date", "exam_time", "venue", "mode", "ie_name", "pi_name"]}
            | {"Project_Count": len(panel.get("projects", []))}
        )
        for project in panel.get("projects", []):
            project_rows.append({
                "Panel_No": panel["panel_no"],
                "Venue": panel.get("venue", ""),
                "Exam_Date": panel.get("exam_date", ""),
                "Exam_Time": panel.get("exam_time", ""),
                **project,
            })
    with pd.ExcelWriter(output_path, engine="openpyxl") as writer:
        display_erp_frame(pd.DataFrame(panel_rows)).to_excel(writer, sheet_name="Panel Allocation", index=False)
        display_erp_frame(pd.DataFrame(project_rows)).to_excel(writer, sheet_name="Project Details", index=False)
        display_erp_frame(summary_df).to_excel(writer, sheet_name="Summary", index=False)
        room_summary_df.to_excel(writer, sheet_name="Room Utilization", index=False)
        if employee_summary_df is not None:
            display_erp_frame(employee_summary_df).to_excel(writer, sheet_name="Employee Summary", index=False)
        display_erp_frame(workload_df).to_excel(writer, sheet_name="Faculty Workload", index=False)
        pd.DataFrame(audit_rows).to_excel(writer, sheet_name="Audit & Conflicts", index=False)
        pd.DataFrame(columns=["Register_Number", "Student_Name", "Programme", "Project_Title", "Reason"]).to_excel(
            writer, sheet_name="Unassigned Projects", index=False
        )
        for ws in writer.book.worksheets:
            ws.freeze_panes = "A2"
            ws.auto_filter.ref = ws.dimensions
            for col_cells in ws.columns:
                max_len = max((len(str(c.value)) if c.value is not None else 0 for c in col_cells), default=10)
                ws.column_dimensions[col_cells[0].column_letter].width = min(max(max_len + 2, 12), 48)


def assign_projects_by_programme_and_type(
    df_sub: pd.DataFrame,
    base_panels: list[dict],
    prog_schedule_map: dict[tuple[str, str], tuple[str, str]],
    faculty_erp_map: dict[str, str] | None = None,
) -> list[dict]:
    """
    1. Groups submissions by (Programme, Project Type) so 'In-House' and 'Off-Campus Internship'
       get completely separate, dedicated panels within every programme.
    2. Allocates panels to minimize peak project-load imbalance across all active panels.
    3. Rebalances projects within each bucket so every panel gets an equal count (diff <= 1).
    4. Prevents assigning any project to its own Guide.
    5. Appends Guide_ERP_ID alongside Guide_Name when available in File 1 (or Faculty Excel fallback).
    """
    faculty_erp_map = faculty_erp_map or {}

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

    # Order within each programme: In-House first, then Off-Campus Internship
    type_order = {"In-House": 0, "Off-Campus Internship": 1}
    prog_order = {p: idx for idx, p in enumerate(dict.fromkeys(df_sub["_Prog"]))}
    df_sub["_p_ord"] = df_sub["_Prog"].map(prog_order)
    df_sub["_t_ord"] = df_sub["_ProjType"].map(type_order).fillna(2)
    df_sub = df_sub.sort_values(by=["_p_ord", "_t_ord"], kind="mergesort").reset_index(drop=True)

    def lookup_dt(p_name: str, p_type: str):
        p_key = normalize_prog_key(p_name)
        t_key = normalize_type_key(p_type)
        return prog_schedule_map.get((p_key, t_key), prog_schedule_map.get((p_key, "*"), ("TBD", "TBD")))

    dt_list = [lookup_dt(p, t) for p, t in zip(df_sub["_Prog"], df_sub["_ProjType"])]
    df_sub["_Date"] = [d for d, _ in dt_list]
    df_sub["_Time"] = [t for _, t in dt_list]

    bucket_groups = list(df_sub.groupby(["_Prog", "_ProjType"], sort=False))
    counts = _allocate_equal_load_panels([len(g_df) for _, g_df in bucket_groups], len(base_panels))

    all_scheduled_panels: list[dict] = []
    panel_cursor = 0

    for ((prog_name, proj_type), g_df), alloc_count in zip(bucket_groups, counts):
        assigned_bases = base_panels[panel_cursor : panel_cursor + alloc_count]
        panel_cursor += alloc_count

        rev_date = g_df["_Date"].iloc[0]
        rev_time = g_df["_Time"].iloc[0]
        default_bucket_mode = "Online" if proj_type == "Off-Campus Internship" else DEFAULT_MODE

        prog_panels = []
        for bp in assigned_bases:
            prog_panels.append({
                "panel_no": 0,
                "base_panel_no": bp["base_panel_no"],
                "venue": "TBD",
                "ie_name": bp["ie_name"],
                "ie_norm": bp["ie_norm"],
                "pi_name": bp["pi_name"],
                "pi_norm": bp["pi_norm"],
                "programme": prog_name,
                "project_type": proj_type,
                "mode": default_bucket_mode,
                "exam_date": rev_date,
                "exam_time": rev_time,
                "projects": [],
            })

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
            guide_norm = row["Norm_Guide"]
            candidates = sorted(prog_panels, key=lambda p: (len(p["projects"]), p["base_panel_no"]))

            chosen = next(
                (
                    p
                    for p in candidates
                    if not guide_norm
                    or (
                        guide_norm not in p["ie_norm"].split(" & ")
                        and guide_norm not in p["pi_norm"].split(" & ")
                    )
                ),
                None,
            )
            if chosen is None:
                reg_value = str(row[reg_col]).strip() if reg_col and pd.notna(row[reg_col]) else f"row {idx + 1}"
                raise ValueError(
                    f"Guide conflict: no available panel can assess project {reg_value} "
                    f"because the guide is assigned to every candidate panel in {prog_name} / {proj_type}. "
                    "Add faculty panels or revise the faculty pairing. The project was not force-assigned."
                )

            raw_guide = display_erp_labels(str(row[guide_col]).strip().upper() if guide_col and pd.notna(row[guide_col]) else "")
            raw_erp = (
                display_erp(row[guide_erp_col])
                if guide_erp_col and pd.notna(row[guide_erp_col])
                else ""
            )
            if not raw_erp and guide_norm:
                raw_erp = faculty_erp_map.get(guide_norm, "")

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
                "mode": default_bucket_mode,
            })

        # Rebalance projects evenly across all panels in this (Programme, Project Type) bucket
        _rebalance_bucket_panels(prog_panels)

        # Sort projects inside each panel cleanly by Register Number
        for p in prog_panels:
            p["projects"].sort(key=lambda item: item["reg_no"])

        active_panels = [p for p in prog_panels if len(p["projects"]) > 0]
        active_panels.sort(key=lambda p: p["base_panel_no"])
        all_scheduled_panels.extend(active_panels)

    for idx, p in enumerate(all_scheduled_panels, start=1):
        p["panel_no"] = idx

    return all_scheduled_panels


# =====================================================================
# 1A. PDF EXPORT FUNCTIONS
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
        self.cell(
            0,
            5,
            "School of Computer Science Engineering and Information Systems (SCORE)",
            new_x=XPos.LMARGIN,
            new_y=YPos.NEXT,
            align="C",
        )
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


def export_summary_pdf(
    panels: list[dict],
    summary_df: pd.DataFrame,
    room_summary_df: pd.DataFrame,
    employee_summary_df: pd.DataFrame,
    total_projects: int,
    total_faculty: int,
    total_rooms: int,
    logo_img: Image.Image,
    semester: str,
    exam_title: str,
    output_path: str,
):
    """Export Panel Summary, Room-Wise Distribution, and Employee Summary tables into a PDF."""
    examiner_role = get_examiner_role_label(exam_title)
    examiner_col_key = examiner_role.replace(" ", "_")

    inhouse_cnt = sum(len(p["projects"]) for p in panels if p["project_type"] == "In-House")
    offcampus_cnt = sum(len(p["projects"]) for p in panels if p["project_type"] == "Off-Campus Internship")

    pdf = PanelSchedulePDF(
        logo_img=logo_img,
        semester=semester,
        exam_title=exam_title,
        subtitle_tag="ADMINISTRATIVE PROGRAMME & PROJECT-TYPE PANEL ALLOCATION SUMMARY",
        orientation="P",
        unit="mm",
        format="A4",
    )
    pdf.set_top_margin(pdf.header_bottom_y)
    pdf.set_auto_page_break(auto=True, margin=15)

    pdf.add_page()
    pdf.set_fill_color(30, 58, 138)
    pdf.set_text_color(255, 255, 255)
    pdf.set_font("Helvetica", "B", 8.8)
    pdf.cell(
        190,
        8,
        f"TOTAL: {total_projects} PROJECTS (In-House: {inhouse_cnt} | Off-Campus: {offcampus_cnt})  |  "
        f"{len(panels)} PANELS  |  {total_rooms} ROOMS  |  {total_faculty} FACULTY",
        new_x=XPos.LMARGIN,
        new_y=YPos.NEXT,
        align="C",
        fill=True,
    )
    pdf.ln(2)

    sum_widths = [12, 19, 23, 25, 22, 39, 39, 11]
    sum_headers = ["Panel", "Prog.", "Project Type", "Date & Time", "Venue (Mode)", examiner_role, "Panel In-charge", "Proj."]

    pdf.set_fill_color(219, 234, 254)
    pdf.set_text_color(15, 23, 42)
    pdf.set_font("Helvetica", "B", 7.0)
    for w, h in zip(sum_widths, sum_headers):
        pdf.cell(w, 7, h, border=1, align="C", fill=True)
    pdf.ln()

    line_h = 3.9
    for idx, r in summary_df.iterrows():
        dt_disp = f"{r['Exam_Date']}\n{r['Exam_Time']}"
        venue_mode_disp = f"{r['Venue']}\n({r['Mode']})"
        vals = [
            f"P-{r['Panel_No']}",
            safe_str(r["Programme"]),
            safe_str(r["Project_Type"]),
            safe_str(dt_disp),
            safe_str(venue_mode_disp),
            safe_str(r[examiner_col_key]),
            safe_str(r["Panel_Incharge"]),
            str(r["Number_of_Projects_Assigned"]),
        ]
        aligns = ["C", "C", "C", "C", "C", "L", "L", "C"]

        pdf.set_font("Helvetica", "", 7.0)
        max_lines = 1
        for w, val in zip(sum_widths, vals):
            lines = pdf.multi_cell(w - 2, line_h, val, dry_run=True, output="LINES")
            max_lines = max(max_lines, len(lines))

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
    if pdf.get_y() > 245:
        pdf.add_page()

    pdf.set_fill_color(15, 118, 110)
    pdf.set_text_color(255, 255, 255)
    pdf.set_font("Helvetica", "B", 9.5)
    pdf.cell(
        190,
        7.5,
        "ROOM / VENUE-WISE PANEL DISTRIBUTION SUMMARY (REUSED ACROSS DIFFERENT DATES)",
        new_x=XPos.LMARGIN,
        new_y=YPos.NEXT,
        align="C",
        fill=True,
    )
    pdf.ln(1)

    r_widths = [38, 24, 100, 28]
    r_headers = ["Room / Venue", "Sessions", "Assigned Panels (Date & Mode)", "Total Projects"]
    pdf.set_fill_color(204, 251, 241)
    pdf.set_text_color(15, 23, 42)
    pdf.set_font("Helvetica", "B", 8.2)
    for w, h in zip(r_widths, r_headers):
        pdf.cell(w, 7, h, border=1, align="C", fill=True)
    pdf.ln()

    pdf.set_font("Helvetica", "", 7.8)
    for idx, rr in room_summary_df.iterrows():
        vals = [
            safe_str(rr["Venue"]),
            str(rr["Panels_Count"]),
            safe_str(rr["Panels_List"]),
            str(rr["Total_Projects"]),
        ]
        aligns = ["C", "C", "L", "C"]
        max_lines = max(
            len(pdf.multi_cell(w - 2, 4.2, val, dry_run=True, output="LINES"))
            for w, val in zip(r_widths, vals)
        )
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

    pdf.ln(6)
    if pdf.get_y() > 245:
        pdf.add_page()

    pdf.set_fill_color(30, 58, 138)
    pdf.set_text_color(255, 255, 255)
    pdf.set_font("Helvetica", "B", 9.5)
    pdf.cell(
        190,
        7.5,
        "EMPLOYEE SUMMARY (FACULTY PANEL ASSIGNMENTS)",
        new_x=XPos.LMARGIN,
        new_y=YPos.NEXT,
        align="C",
        fill=True,
    )
    pdf.ln(1)

    e_widths = [14, 28, 72, 24, 52]
    e_headers = ["S.No", "ERPID", "Employee Name", "Panel Count", "Panel Number"]
    pdf.set_fill_color(219, 234, 254)
    pdf.set_text_color(15, 23, 42)
    pdf.set_font("Helvetica", "B", 8.0)
    for w, h in zip(e_widths, e_headers):
        pdf.cell(w, 7, h, border=1, align="C", fill=True)
    pdf.ln()

    pdf.set_font("Helvetica", "", 7.8)
    for idx, er in employee_summary_df.iterrows():
        vals = [
            str(er["S.No"]),
            safe_str(display_erp(er["ERPID"])),
            safe_str(er["Employee Name"]),
            str(er["Panel Count"]),
            safe_str(er["Panel Number"]),
        ]
        aligns = ["C", "C", "L", "C", "C"]
        max_lines = max(
            len(pdf.multi_cell(w - 2, 4.2, val, dry_run=True, output="LINES"))
            for w, val in zip(e_widths, vals)
        )
        row_h = max(6.5, max_lines * 4.2 + 2)
        if pdf.get_y() + row_h > 275:
            pdf.add_page()
            pdf.set_fill_color(219, 234, 254)
            pdf.set_font("Helvetica", "B", 8.0)
            for w, h in zip(e_widths, e_headers):
                pdf.cell(w, 7, h, border=1, align="C", fill=True)
            pdf.ln()
            pdf.set_font("Helvetica", "", 7.8)

        bg = (248, 250, 252) if idx % 2 == 1 else (255, 255, 255)
        pdf.set_fill_color(*bg)
        y_start = pdf.get_y()
        x_curr = 10
        for w, val, al in zip(e_widths, vals, aligns):
            pdf.rect(x_curr, y_start, w, row_h, style="DF")
            pdf.set_xy(x_curr + 1, y_start + 1)
            pdf.multi_cell(w - 2, 4.2, val, align=al)
            x_curr += w
        pdf.set_y(y_start + row_h)

    pdf.output(output_path)


def export_schedule_pdf(
    panels: list[dict],
    logo_img: Image.Image,
    semester: str,
    exam_title: str,
    output_path: str,
):
    """Export individual Panel Schedules separated by Programme & Project Type."""
    examiner_role = get_examiner_role_label(exam_title)

    pdf = PanelSchedulePDF(
        logo_img=logo_img,
        semester=semester,
        exam_title=exam_title,
        orientation="P",
        unit="mm",
        format="A4",
    )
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
                f"VENUE: {safe_str(panel['venue'])} ({safe_str(panel['mode'])})",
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

    for panel in panels:
        pdf.add_page()

        pdf.set_fill_color(230, 238, 248)
        pdf.set_draw_color(160, 175, 200)
        pdf.set_font("Helvetica", "B", 7.8)
        pdf.set_text_color(15, 23, 42)
        pdf.cell(
            190,
            7,
            f"PROGRAMME: {safe_str(panel['programme'])}  |  TYPE: {safe_str(panel['project_type'])}  |  "
            f"DATE: {safe_str(panel['exam_date'])}  |  TIME: {safe_str(panel['exam_time'])}  |  "
            f"VENUE: {safe_str(panel['venue'])} ({safe_str(panel['mode'])})",
            border=1,
            new_x=XPos.LMARGIN,
            new_y=YPos.NEXT,
            align="C",
            fill=True,
        )

        # Distinct header color for Off-Campus Internship vs In-House
        if panel["project_type"] == "Off-Campus Internship":
            pdf.set_fill_color(15, 118, 110)
        else:
            pdf.set_fill_color(30, 58, 138)

        pdf.set_text_color(255, 255, 255)
        pdf.set_font("Helvetica", "B", 9)
        panel_title = (
            f"PANEL {panel['panel_no']} ({safe_str(panel['programme'])} - {safe_str(panel['project_type'])})  |  "
            f"Projects: {len(panel['projects'])}\n"
            f"{examiner_role}: {safe_str(panel['ie_name'])}\n"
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
                safe_str(display_erp_labels(proj["guide_name"])),
            ]

            pdf.set_font("Helvetica", "", 7.6)
            max_lines = 1
            for w, val in zip(col_widths, row_vals):
                lines = pdf.multi_cell(w - 2, line_h, val, dry_run=True, output="LINES")
                max_lines = max(max_lines, len(lines))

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


# =====================================================================
# 1B. FAST WORD (.DOCX) EXPORT HELPERS & FUNCTIONS
# =====================================================================

def _docx_set_cell_bg(cell, hex_color: str):
    """Set background shading color of a Word table cell."""
    shading = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{hex_color}"/>')
    cell._tc.get_or_add_tcPr().append(shading)


def _docx_style_table(table, col_widths, border_color="A0AFC8"):
    """Apply grid borders, cell padding, and column widths ONCE at the table level (O(1))."""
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
        f'<w:top w:w="60" w:type="dxa"/>'
        f'<w:bottom w:w="60" w:type="dxa"/>'
        f'<w:left w:w="90" w:type="dxa"/>'
        f'<w:right w:w="90" w:type="dxa"/>'
        f'</w:tblCellMar>'
    )
    tblPr.append(borders)
    tblPr.append(cell_mar)

    for c_idx, w in enumerate(col_widths):
        table.columns[c_idx].width = w


def _docx_format_cell(
    cell,
    text: str,
    font_size: float = 8.5,
    bold: bool = False,
    italic: bool = False,
    color_rgb=(15, 23, 42),
    align=WD_ALIGN_PARAGRAPH.LEFT,
    bg_hex: str = None,
):
    """Populate and style a Word table cell cleanly."""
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
    run.italic = italic
    run.font.color.rgb = RGBColor(*color_rgb)


def _create_styled_docx(logo_img: Image.Image, semester: str, exam_title: str, subtitle_tag: str = "") -> Document:
    """Initialize an A4 Word document with repeating VIT logo and SCORE header."""
    doc = Document()
    section = doc.sections[0]
    section.page_width = Inches(8.27)    # A4 width
    section.page_height = Inches(11.69)  # A4 height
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
    room_summary_df: pd.DataFrame,
    employee_summary_df: pd.DataFrame,
    total_projects: int,
    total_faculty: int,
    total_rooms: int,
    logo_img: Image.Image,
    semester: str,
    exam_title: str,
    output_path: str,
):
    """Export Panel Summary, Room-Wise Distribution, and Employee Summary tables into a Word (.docx) file."""
    examiner_role = get_examiner_role_label(exam_title)
    examiner_col_key = examiner_role.replace(" ", "_")

    inhouse_cnt = sum(len(p["projects"]) for p in panels if p["project_type"] == "In-House")
    offcampus_cnt = sum(len(p["projects"]) for p in panels if p["project_type"] == "Off-Campus Internship")

    doc = _create_styled_docx(
        logo_img=logo_img,
        semester=semester,
        exam_title=exam_title,
        subtitle_tag="ADMINISTRATIVE PROGRAMME & PROJECT-TYPE PANEL ALLOCATION SUMMARY",
    )

    banner_tbl = doc.add_table(rows=1, cols=1)
    banner_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    banner_tbl.autofit = False
    _docx_style_table(banner_tbl, [Inches(7.37)], "1E3A8A")
    _docx_format_cell(
        banner_tbl.cell(0, 0),
        f"TOTAL: {total_projects} PROJECTS (In-House: {inhouse_cnt} | Off-Campus: {offcampus_cnt})  |  "
        f"{len(panels)} PANELS  |  {total_rooms} ROOMS  |  {total_faculty} FACULTY",
        font_size=9.0,
        bold=True,
        color_rgb=(255, 255, 255),
        align=WD_ALIGN_PARAGRAPH.CENTER,
        bg_hex="1E3A8A",
    )

    spacer = doc.add_paragraph()
    spacer.paragraph_format.space_before = Pt(2)
    spacer.paragraph_format.space_after = Pt(2)

    col_widths = [
        Inches(0.46),
        Inches(0.72),
        Inches(0.92),
        Inches(0.98),
        Inches(0.82),
        Inches(1.50),
        Inches(1.51),
        Inches(0.46),
    ]
    headers = ["Panel", "Prog.", "Project Type", "Date & Time", "Venue (Mode)", examiner_role, "Panel In-charge", "Proj."]

    sum_tbl = doc.add_table(rows=1 + len(summary_df), cols=8)
    sum_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    sum_tbl.autofit = False
    _docx_style_table(sum_tbl, col_widths)

    hdr_cells = sum_tbl.rows[0].cells
    for c_idx, h in enumerate(headers):
        _docx_format_cell(
            hdr_cells[c_idx],
            h,
            font_size=7.6,
            bold=True,
            color_rgb=(15, 23, 42),
            align=WD_ALIGN_PARAGRAPH.CENTER,
            bg_hex="DBEAFE",
        )

    aligns = [
        WD_ALIGN_PARAGRAPH.CENTER,
        WD_ALIGN_PARAGRAPH.CENTER,
        WD_ALIGN_PARAGRAPH.CENTER,
        WD_ALIGN_PARAGRAPH.CENTER,
        WD_ALIGN_PARAGRAPH.CENTER,
        WD_ALIGN_PARAGRAPH.LEFT,
        WD_ALIGN_PARAGRAPH.LEFT,
        WD_ALIGN_PARAGRAPH.CENTER,
    ]
    for r_idx, r in summary_df.iterrows():
        bg = "F8FAFC" if r_idx % 2 == 1 else "FFFFFF"
        dt_disp = f"{r['Exam_Date']}\n{r['Exam_Time']}"
        venue_mode_disp = f"{r['Venue']}\n({r['Mode']})"
        vals = [
            f"P-{r['Panel_No']}",
            str(r["Programme"]),
            str(r["Project_Type"]),
            dt_disp,
            venue_mode_disp,
            str(r[examiner_col_key]),
            str(r["Panel_Incharge"]),
            str(r["Number_of_Projects_Assigned"]),
        ]
        row_cells = sum_tbl.rows[r_idx + 1].cells
        for c_idx, (val, al) in enumerate(zip(vals, aligns)):
            _docx_format_cell(row_cells[c_idx], val, font_size=7.4, align=al, bg_hex=bg)

    spacer2 = doc.add_paragraph()
    spacer2.paragraph_format.space_before = Pt(6)
    spacer2.paragraph_format.space_after = Pt(4)

    r_banner = doc.add_table(rows=1, cols=1)
    r_banner.alignment = WD_TABLE_ALIGNMENT.CENTER
    r_banner.autofit = False
    _docx_style_table(r_banner, [Inches(7.37)], "0F766E")
    _docx_format_cell(
        r_banner.cell(0, 0),
        "ROOM / VENUE-WISE PANEL DISTRIBUTION SUMMARY (REUSED ACROSS DIFFERENT DATES)",
        font_size=9.2,
        bold=True,
        color_rgb=(255, 255, 255),
        align=WD_ALIGN_PARAGRAPH.CENTER,
        bg_hex="0F766E",
    )

    r_widths = [Inches(1.45), Inches(0.95), Inches(3.82), Inches(1.15)]
    r_headers = ["Room / Venue", "Sessions", "Assigned Panels (Date & Mode)", "Total Projects"]

    r_tbl = doc.add_table(rows=1 + len(room_summary_df), cols=4)
    r_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    r_tbl.autofit = False
    _docx_style_table(r_tbl, r_widths)

    r_hdr_cells = r_tbl.rows[0].cells
    for c_idx, h in enumerate(r_headers):
        _docx_format_cell(
            r_hdr_cells[c_idx],
            h,
            font_size=8.3,
            bold=True,
            color_rgb=(15, 23, 42),
            align=WD_ALIGN_PARAGRAPH.CENTER,
            bg_hex="CCFBF1",
        )

    r_aligns = [
        WD_ALIGN_PARAGRAPH.CENTER,
        WD_ALIGN_PARAGRAPH.CENTER,
        WD_ALIGN_PARAGRAPH.LEFT,
        WD_ALIGN_PARAGRAPH.CENTER,
    ]
    for r_idx, rr in room_summary_df.iterrows():
        bg = "F8FAFC" if r_idx % 2 == 1 else "FFFFFF"
        vals = [
            str(rr["Venue"]),
            str(rr["Panels_Count"]),
            str(rr["Panels_List"]),
            str(rr["Total_Projects"]),
        ]
        row_cells = r_tbl.rows[r_idx + 1].cells
        for c_idx, (val, al) in enumerate(zip(vals, r_aligns)):
            _docx_format_cell(row_cells[c_idx], val, font_size=7.8, align=al, bg_hex=bg)

    spacer3 = doc.add_paragraph()
    spacer3.paragraph_format.space_before = Pt(6)
    spacer3.paragraph_format.space_after = Pt(4)

    e_banner = doc.add_table(rows=1, cols=1)
    e_banner.alignment = WD_TABLE_ALIGNMENT.CENTER
    e_banner.autofit = False
    _docx_style_table(e_banner, [Inches(7.37)], "1E3A8A")
    _docx_format_cell(
        e_banner.cell(0, 0),
        "EMPLOYEE SUMMARY (FACULTY PANEL ASSIGNMENTS)",
        font_size=9.2,
        bold=True,
        color_rgb=(255, 255, 255),
        align=WD_ALIGN_PARAGRAPH.CENTER,
        bg_hex="1E3A8A",
    )

    e_widths = [Inches(0.55), Inches(1.10), Inches(2.77), Inches(0.95), Inches(2.00)]
    e_headers = ["S.No", "ERPID", "Employee Name", "Panel Count", "Panel Number"]

    e_tbl = doc.add_table(rows=1 + len(employee_summary_df), cols=5)
    e_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    e_tbl.autofit = False
    _docx_style_table(e_tbl, e_widths)

    e_hdr_cells = e_tbl.rows[0].cells
    for c_idx, h in enumerate(e_headers):
        _docx_format_cell(
            e_hdr_cells[c_idx],
            h,
            font_size=8.3,
            bold=True,
            color_rgb=(15, 23, 42),
            align=WD_ALIGN_PARAGRAPH.CENTER,
            bg_hex="DBEAFE",
        )

    e_aligns = [
        WD_ALIGN_PARAGRAPH.CENTER,
        WD_ALIGN_PARAGRAPH.CENTER,
        WD_ALIGN_PARAGRAPH.LEFT,
        WD_ALIGN_PARAGRAPH.CENTER,
        WD_ALIGN_PARAGRAPH.CENTER,
    ]
    for r_idx, er in employee_summary_df.iterrows():
        bg = "F8FAFC" if r_idx % 2 == 1 else "FFFFFF"
        vals = [
            str(er["S.No"]),
            str(display_erp(er["ERPID"])),
            str(er["Employee Name"]),
            str(er["Panel Count"]),
            str(er["Panel Number"]),
        ]
        row_cells = e_tbl.rows[r_idx + 1].cells
        for c_idx, (val, al) in enumerate(zip(vals, e_aligns)):
            _docx_format_cell(row_cells[c_idx], val, font_size=7.8, align=al, bg_hex=bg)

    doc.save(output_path)


def export_schedule_docx(
    panels: list[dict],
    logo_img: Image.Image,
    semester: str,
    exam_title: str,
    output_path: str,
):
    """Export individual Panel Schedules separated by Programme & Project Type into Word (.docx)."""
    examiner_role = get_examiner_role_label(exam_title)

    doc = _create_styled_docx(
        logo_img=logo_img,
        semester=semester,
        exam_title=exam_title,
    )

    col_widths = [Inches(0.40), Inches(0.90), Inches(1.15), Inches(2.02), Inches(0.85), Inches(0.85), Inches(1.20)]
    headers = ["S.NO", "REGISTER NO", "STUDENT NAME", "PROJECT TITLE", "PROJECT TYPE", "DOMAIN", "GUIDE NAME"]

    for p_idx, panel in enumerate(panels):
        if p_idx > 0:
            doc.add_page_break()

        banner_hex = "0F766E" if panel["project_type"] == "Off-Campus Internship" else "1E3A8A"

        info_tbl = doc.add_table(rows=2, cols=1)
        info_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
        info_tbl.autofit = False
        _docx_style_table(info_tbl, [Inches(7.37)], banner_hex)

        _docx_format_cell(
            info_tbl.cell(0, 0),
            f"PROGRAMME: {panel['programme']}  |  TYPE: {panel['project_type']}  |  "
            f"DATE: {panel['exam_date']}  |  TIME: {panel['exam_time']}  |  "
            f"VENUE: {panel['venue']} ({panel['mode']})",
            font_size=8.0,
            bold=True,
            color_rgb=(15, 23, 42),
            align=WD_ALIGN_PARAGRAPH.CENTER,
            bg_hex="E6EEF8",
        )

        panel_title = (
            f"PANEL {panel['panel_no']} ({panel['programme']} - {panel['project_type']})  |  "
            f"Projects: {len(panel['projects'])}\n"
            f"{examiner_role}: {panel['ie_name']}\n"
            f"Panel In-charge: {panel['pi_name']}"
        )
        _docx_format_cell(
            info_tbl.cell(1, 0),
            panel_title,
            font_size=9.0,
            bold=True,
            color_rgb=(255, 255, 255),
            align=WD_ALIGN_PARAGRAPH.LEFT,
            bg_hex=banner_hex,
        )

        spacer = doc.add_paragraph()
        spacer.paragraph_format.space_before = Pt(2)
        spacer.paragraph_format.space_after = Pt(2)

        num_rows = 1 + len(panel["projects"])
        proj_tbl = doc.add_table(rows=num_rows, cols=7)
        proj_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
        proj_tbl.autofit = False
        _docx_style_table(proj_tbl, col_widths)

        hdr_cells = proj_tbl.rows[0].cells
        for c_idx, h in enumerate(headers):
            _docx_format_cell(
                hdr_cells[c_idx],
                h,
                font_size=7.5,
                bold=True,
                color_rgb=(15, 23, 42),
                align=WD_ALIGN_PARAGRAPH.CENTER,
                bg_hex="DBEAFE",
            )

        for r_idx, proj in enumerate(panel["projects"]):
            bg = "F8FAFC" if r_idx % 2 == 1 else "FFFFFF"
            row_vals = [
                str(r_idx + 1),
                proj["reg_no"],
                proj["student_name"],
                proj["project_title"],
                proj["project_type"],
                proj["domain"],
                display_erp_labels(proj["guide_name"]),
            ]
            row_cells = proj_tbl.rows[r_idx + 1].cells
            for c_idx, val in enumerate(row_vals):
                align = WD_ALIGN_PARAGRAPH.CENTER if c_idx in (0, 1, 4, 5) else WD_ALIGN_PARAGRAPH.LEFT
                _docx_format_cell(row_cells[c_idx], val, font_size=7.8, align=align, bg_hex=bg)

    doc.save(output_path)




def run_pipeline(self, semester: str, exam_title: str, review_mode: str):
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

        examiner_role = get_examiner_role_label(exam_title)
        examiner_col_key = examiner_role.replace(" ", "_")

        self.log("✨ Cleaning & auto-cropping VIT logo in memory...")
        clean_logo_img = prepare_clean_logo(self.logo_file_path)
        self.set_progress(0.25)

        room_capacities = load_rooms_file(self.room_file_path)
        rooms = list(room_capacities.keys())
        prog_schedule_map = load_programme_schedule_file(self.prog_sched_file_path)
        total_rooms = len(rooms)
        self.set_progress(0.35)

        faculty_erp_map: dict[str, str] = {}

        if review_mode == "Review-1":
            self.log("📖 Reading Student, Faculty, Room List, and Programme Schedule files...")
            df_sub = load_submissions_file(self.sub_file_path)
            df_fac = load_faculty_file(self.fac_file_path)
            self.set_progress(0.42)

            validation_errors = validate_submission_data(df_sub)
            if validation_errors:
                raise ValueError("Input validation failed:\n\n" + "\n".join(validation_errors[:40]))

            total_projects = len(df_sub)
            total_faculty = len(df_fac)
            base_panels, faculty_erp_map = build_base_panels(df_fac)

            self.log(
                f"⚖️ Assigning & balancing In-House & Off-Campus Internship panels across "
                f"{len(base_panels)} panel teams..."
            )
            panels = assign_projects_by_programme_and_type(
                df_sub, base_panels, prog_schedule_map, faculty_erp_map=faculty_erp_map
            )
            assigned_count = sum(len(panel.get("projects", [])) for panel in panels)
            if assigned_count != total_projects:
                raise ValueError(
                    f"Allocation incomplete: {total_projects - assigned_count} project(s) remain unassigned. No reports were exported."
                )
        else:
            self.log("📂 Loading exact Review-1 panels & applying new Review-2 dates/times...")
            panels, total_faculty = load_frozen_panels_for_next_review(
                self.prior_wb_file_path, prog_schedule_map
            )
            total_projects = sum(len(panel.get("projects", [])) for panel in panels)
            self.set_progress(0.45)

        self.log("🏫 Allotting physical rooms to all panels & reusing across distinct dates/slots...")
        room_warnings = assign_rooms_by_date_slot(panels, room_capacities)
        for w in room_warnings:
            self.log(f"⚠️ {w}")

        counts_list = [len(p["projects"]) for p in panels]
        unique_rooms_used = len({p["venue"] for p in panels})
        if not panels:
            raise ValueError("No panels were generated. Check the input files.")
        conflicts = detect_allocation_conflicts(panels, room_capacities)
        self.latest_panels = panels
        if conflicts:
            raise ValueError("Allocation conflict(s) detected; export stopped:\n\n" + "\n".join(conflicts[:40]))
        self.log(
            f"✅ Ready: {len(panels)} panels for {total_projects} projects "
            f"(Min: {min(counts_list)}, Max: {max(counts_list)} projects/panel) using {unique_rooms_used}/{total_rooms} rooms."
        )

        summary_rows = []
        room_map = {r: {"panels": [], "projects": 0} for r in rooms}

        for p in panels:
            short_type = "Off-Campus" if p["project_type"] == "Off-Campus Internship" else "In-House"
            room_map[p["venue"]]["panels"].append(
                f"P-{p['panel_no']} ({p['programme']} - {short_type} | {p['exam_date']} | {p['mode']})"
            )
            room_map[p["venue"]]["projects"] += len(p["projects"])

            summary_rows.append({
                "Panel_No": p["panel_no"],
                "Programme": p["programme"],
                "Project_Type": p["project_type"],
                "Exam_Date": p["exam_date"],
                "Exam_Time": p["exam_time"],
                "Venue": p["venue"],
                "Mode": p["mode"],
                examiner_col_key: p["ie_name"],
                "Panel_Incharge": p["pi_name"],
                "Number_of_Projects_Assigned": len(p["projects"]),
            })

        room_summary_rows = []
        for r in rooms:
            p_list = room_map[r]["panels"]
            room_summary_rows.append({
                "Venue": r,
                "Panels_Count": len(p_list),
                "Panels_List": ", ".join(p_list) if p_list else "Unused",
                "Total_Projects": room_map[r]["projects"],
            })

        summary_df = pd.DataFrame(summary_rows).sort_values(by="Panel_No", ascending=True).reset_index(drop=True)
        room_summary_df = pd.DataFrame(room_summary_rows)
        employee_summary_df = build_employee_summary(panels, faculty_erp_map)
        workload_df = build_faculty_workload(panels)
        source_detail = (
            "Generated fresh from Student & Faculty Excel inputs."
            if review_mode == "Review-1"
            else f"Reused exact panels from '{os.path.basename(self.prior_wb_file_path)}' with updated schedule."
        )
        audit_rows = [
            {"Status": "PASS", "Check": "Panel source", "Details": source_detail},
            {"Status": "PASS", "Check": "Guide conflict", "Details": "No project assigned to its own Guide."},
            {"Status": "PASS", "Check": "Faculty/Room conflicts", "Details": "No simultaneous faculty or room double-booking detected."},
            {"Status": "PASS", "Check": "Project completeness", "Details": f"All {total_projects} project(s) assigned; 0 unassigned."},
            {
                "Status": "INFO",
                "Check": "Panel load balance",
                "Details": f"{total_projects} project(s) across {len(panels)} panel(s) (Min: {min(counts_list)}, Max: {max(counts_list)}).",
            },
        ]
        audit_rows.extend(
            {
                "Status": "PASS",
                "Check": "Room utilization",
                "Details": f"{r['Venue']}: {r['Panels_Count']} panel(s), {r['Total_Projects']} project(s).",
            }
            for r in room_summary_rows
        )
        self.latest_export_context = {
            "rooms": rooms,
            "room_capacities": room_capacities,
            "faculty_erp_map": faculty_erp_map,
            "examiner_col_key": examiner_col_key,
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

        self.log(f"📄 1/6 Exporting Panel Schedule PDF -> {out_schedule_pdf}...")
        export_schedule_pdf(panels, clean_logo_img, semester, exam_title, out_schedule_pdf)
        self.set_progress(0.68)

        self.log(f"📋 2/6 Exporting Summary Report PDF -> {out_summary_pdf}...")
        export_summary_pdf(
            panels, summary_df, room_summary_df, employee_summary_df,
            total_projects, total_faculty, total_rooms,
            clean_logo_img, semester, exam_title, out_summary_pdf
        )
        self.set_progress(0.80)

        self.log(f"📝 3/6 Exporting Panel Schedule Word -> {out_schedule_docx}...")
        export_schedule_docx(panels, clean_logo_img, semester, exam_title, out_schedule_docx)
        self.set_progress(0.88)

        self.log(f"📑 4/6 Exporting Summary Report Word -> {out_summary_docx}...")
        export_summary_docx(
            panels, summary_df, room_summary_df, employee_summary_df,
            total_projects, total_faculty, total_rooms,
            clean_logo_img, semester, exam_title, out_summary_docx
        )
        self.set_progress(0.94)

        self.log(f"📊 5/6 Exporting Allocation Excel -> {out_excel}...")
        export_allocation_excel(
            panels, summary_df, room_summary_df, workload_df, audit_rows, out_excel,
            employee_summary_df=employee_summary_df,
        )
        self.set_progress(0.97)

        self.log(f"🧾 6/6 Writing Audit Report -> {out_audit}...")
        with open(out_audit, "w", encoding="utf-8") as audit_file:
            audit_file.write(f"VIT SCORE PANEL ALLOCATION AUDIT\nExam: {exam_title} | Semester: {semester}\n")
            audit_file.write(
                f"Projects: {total_projects} | Faculty: {total_faculty} | Panels: {len(panels)} | Rooms: {total_rooms}\n\n"
            )
            for item in audit_rows:
                audit_file.write(f"[{item['Status']}] {item['Check']}: {item['Details']}\n")
            audit_file.write("\nFACULTY WORKLOAD\n")
            audit_file.write(workload_df.to_string(index=False) if not workload_df.empty else "No workload data.")
        self.set_progress(1.0)
        self.log(f"✅ ALL DONE! All 6 files saved in: {output_dir}")
        self.after(0, lambda: messagebox.showinfo(
            "Generation Complete",
            f"Files generated for '{exam_title}' ({semester}) in:\n{output_dir}\n\n"
            f"1. {os.path.basename(out_schedule_pdf)}\n"
            f"2. {os.path.basename(out_summary_pdf)}\n"
            f"3. {os.path.basename(out_schedule_docx)}\n"
            f"4. {os.path.basename(out_summary_docx)}\n"
            f"5. {os.path.basename(out_excel)}\n"
            f"6. {os.path.basename(out_audit)}",
        ))

    except PermissionError as pe:
        msg = f"File is currently open in Word/PDF viewer. Close it and try again:\n{pe}"
        self.log(f"❌ FILE LOCKED: {msg}")
        self.after(0, lambda: messagebox.showerror("File Open Error", msg))
    except Exception as e:
        err_msg = str(e)
        self.log(f"❌ ERROR: {err_msg}")
        self.after(0, lambda: messagebox.showerror("Processing Error", err_msg))
    finally:
        self.after(0, lambda: self.generate_btn.configure(state="normal", text="⚡ GENERATE PDF & WORD FILES"))

