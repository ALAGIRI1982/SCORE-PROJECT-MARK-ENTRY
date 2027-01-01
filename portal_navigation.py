"""User-facing navigation groups; internal workflow identifiers stay stable."""

ADMIN_TASKS = {
    "Master Data": ("File Uploads", "Help Menu", "Clear All Portal Data"),
    "Registration": ("Student Submissions",),
    "Scheduling": ("Review 1 & 2 Scheduler", "Final Review / FAT Scheduler"),
    "Evaluation": ("Mark Evaluation",),
    "Reports": ("Mark Evaluation",),
}

MARK_TASKS = {
    "Evaluation": ("Settings & Uploads", "Unlock Entries"),
    "Reports": ("Live Progress & Export", "Pending Entries", "Consolidated Summary", "Audit Log"),
}

TASK_LABELS = {
    "File Uploads": "Upload Student & Faculty Lists",
    "Help Menu": "Help & Input Formats",
    "Clear All Portal Data": "Advanced: Clear All Portal Data",
    "Review 1 & 2 Scheduler": "Review 1 / Review 2",
    "Final Review / FAT Scheduler": "Final Review / FAT",
}

MARK_LABELS = {
    "Settings & Uploads": "Review Settings & Files",
    "Unlock Entries": "Unlock Submitted Marks",
    "Live Progress & Export": "Progress & Download Marks",
    "Pending Entries": "Pending Marks",
    "Consolidated Summary": "Consolidated Marks",
    "Audit Log": "Audit Log",
}


def initial_admin_section(old_workspace, old_mark_section=None):
    """Keep an existing browser session on its corresponding new workspace."""
    if old_workspace == "Guide Selection":
        return "Registration"
    if old_workspace == "Mark Evaluation":
        return "Reports" if old_mark_section in MARK_TASKS["Reports"] else "Evaluation"
    return next(
        (section for section, tasks in ADMIN_TASKS.items() if old_workspace in tasks),
        "Master Data",
    )


def mark_tasks(section):
    """Return only tasks relevant to the selected section (legacy callers see all)."""
    if section in MARK_TASKS:
        return MARK_TASKS[section]
    return (
        "Settings & Uploads", "Live Progress & Export", "Pending Entries",
        "Consolidated Summary", "Unlock Entries", "Audit Log",
    )
