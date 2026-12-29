"""ERP identifiers: numeric public representation; preserve existing database keys.

IDs are strings, never floats/integers in persisted reports (leading zeros matter).
Only recognised numeric prefixes are removed. Unrecognised legacy identifiers
are not guessed or rewritten.
"""
from __future__ import annotations
import re
import pandas as pd

_NUMERIC = re.compile(r"(?:ERP(?:[\s_-]*(?:ID|NO\.?))?[\s:#_-]*|ID[\s:#_-]*)?([0-9]+)(?:\.0+)?", re.I)
_ERP_COLUMNS = {
    "erp", "erpid", "erpno", "employeeid", "employeeerp", "employeeerpid",
    "empid", "facultyid", "facultyerp", "facultyerpid", "guideerp",
    "guideerpid", "guideid", "finalguideerp", "finalguideerpid",
    "oldguideerp", "newguideerp", "originalguideerp", "currentguideerp",
    "assignedguideid", "oldguideid", "newguideid", "finalguideid", "oldguideerpid",
    "newguideerpid", "originalguideerpid", "currentguideerpid", "guidemarksrecordederpid",
    "guidemarksrecordederp", "ieerpid", "pierpid", "exterpid",
    "internalexaminererp", "externalexaminererp", "internalexaminererpid",
    "externalexaminererpid",
}
_NAME_COLUMNS = {
    "guidename", "finalguidename", "oldguidename", "newguidename",
    "currentguidename", "originalguidename", "assignedguidename", "employeename", "facultyname",
}


def erp_text(value) -> str:
    if value is None or pd.isna(value):
        return ""
    return str(value).strip().strip("'").strip('"').strip()


def display_erp(value) -> str:
    """Show 10889 for ERP10889, ERPID10889, ERP ID:10889, legacy ID10889."""
    raw = erp_text(value)
    match = _NUMERIC.fullmatch(raw)
    return match.group(1) if match else raw


def require_numeric_erp(value) -> str:
    """Accept common prefixed input, but do not invent numeric IDs from words."""
    result = display_erp(value)
    if result and (not result.isascii() or not result.isdigit()):
        raise ValueError("ERP ID must contain only digits (e.g. 10889).")
    return result


def storage_erp(value) -> str:
    """Keep the established ERP-prefixed database convention for new records."""
    raw = erp_text(value).upper()
    numeric = display_erp(raw)
    if numeric.isascii() and numeric.isdigit():
        # Older versions could store ID123 after being given ERPID123.
        # Preserve that raw key when it comes from an existing row.
        if re.fullmatch(r"ID[0-9]+", raw):
            return raw
        return "ERP" + numeric
    return re.sub(r"^ERP[-:]?", "", re.sub(r"\s+", "", raw))


def resolve_erp_key(value, existing_keys, *, prefer_exact=False) -> str:
    """Look up an existing DB key by numeric ID without renaming it.

    Refuse ambiguous aliases rather than silently choosing one faculty record.
    Trusted callers may retain an exact, already selected database key.
    """
    raw = erp_text(value)
    shown = display_erp(raw)
    if not shown:
        return ""
    keys = [erp_text(k) for k in existing_keys]
    if prefer_exact and raw in keys:
        return raw
    matches = list(dict.fromkeys(k for k in keys if display_erp(k).upper() == shown.upper()))
    if len(matches) > 1:
        raise ValueError(f"Multiple faculty records match ERP ID {shown}. Reconcile the faculty master before continuing.")
    return matches[0] if matches else storage_erp(raw)


def display_erp_labels(value):
    """Convert a recognised ERP label embedded in a faculty/guide name only."""
    if not isinstance(value, str):
        return value
    # Preserve other name annotations (phone numbers, email, titles).
    value = re.sub(
        r"\bERP(?:[\s_-]*(?:ID|NO\.?))?[\s:#_-]*([0-9]+)(?:\.0+)?\b",
        lambda m: m.group(1), value, flags=re.I,
    )
    value = re.sub(r"\(\s*ID\s*([0-9]+)\s*\)", r"(\1)", value, flags=re.I)
    return value


def display_erp_frame(frame: pd.DataFrame) -> pd.DataFrame:
    """Format only explicit ERP/name columns on a report copy, not DB data."""
    if not isinstance(frame, pd.DataFrame):
        return frame
    output = frame.copy()
    for col in output.columns:
        key = re.sub(r"[^a-z0-9]", "", str(col).lower())
        if key in _ERP_COLUMNS:
            output[col] = output[col].map(display_erp)
        elif key in _NAME_COLUMNS:
            output[col] = output[col].map(display_erp_labels)
    return output
