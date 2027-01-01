"""Convert the existing active faculty master to the scheduler's Excel contract.

No database writes and no rank or identity computation are performed here.
The original scheduler parses this snapshot exactly like a manually uploaded
Faculty List; it continues to enforce its existing scheduling rules.
"""
from io import BytesIO
import pandas as pd

MASTER_COLUMNS = {
    "guide_name": "Name",
    "guide_erp": "ERP ID",
    "designation": "Designation",
    "mobile_no": "Mobile No",
    "guide_email": "Email-ID",
    "rank": "Rank",
}


def faculty_scheduler_frame(active_faculty: pd.DataFrame) -> pd.DataFrame:
    if active_faculty.empty:
        raise ValueError("No active faculty in the saved Faculty List. Upload it in Master Data first.")
    missing = [c for c in MASTER_COLUMNS if c not in active_faculty.columns]
    if missing:
        raise ValueError("Faculty master is missing fields: " + ", ".join(missing))
    return active_faculty.loc[:, list(MASTER_COLUMNS)].rename(columns=MASTER_COLUMNS).copy()


def faculty_scheduler_excel(active_faculty: pd.DataFrame) -> bytes:
    out = BytesIO()
    faculty_scheduler_frame(active_faculty).to_excel(out, index=False, engine="openpyxl")
    return out.getvalue()
