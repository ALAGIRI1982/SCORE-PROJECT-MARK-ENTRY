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


# One colour system for role menus and all nested navigation menus.
_NAV_COLORS = (
    ("#2563EB", "#EFF6FF"),
    ("#047857", "#ECFDF5"),
    ("#C2410C", "#FFF7ED"),
    ("#6D28D9", "#F5F3FF"),
    ("#0F766E", "#F0FDFA"),
    ("#475569", "#F1F5F9"),
)


def navigation_cards(label, options, *, key, format_func=str, compact=False,
                     label_visibility="visible"):
    """Render accessible native navigation buttons without changing route IDs.

    The selection is application state (not a button's widget state), so it
    survives reruns, and each native button has its own independent key.
    Older Streamlit versions gracefully retain the native button appearance.
    """
    import hashlib
    import inspect
    import streamlit as st

    values = list(options)
    if not values:
        raise ValueError("Navigation requires at least one option")
    if st.session_state.get(key) not in values:
        st.session_state[key] = values[0]
    selected = st.session_state[key]
    digest = hashlib.sha256(key.encode("utf-8")).hexdigest()[:12]
    container_key = f"score_nav_{digest}"
    scope = f".st-key-{container_key}"
    height = 44 if compact else 68
    font_size = 13 if compact else 15

    # The CSS is scoped to this menu; submit, reset and form buttons are never
    # affected. Native Streamlit controls remain keyboard-operable.
    rules = [
        f"{scope} [data-testid='stHorizontalBlock'] {{ gap: .5rem !important; align-items: stretch; }}",
        f"{scope} [data-testid='stColumn'] {{ min-width: 0 !important; }}",
        f"{scope} [data-testid='stButton'] button {{ width: 100% !important; min-height: {height}px; "
        "height: auto !important; border-radius: 12px !important; padding: .55rem .5rem !important; "
        "box-shadow: 0 2px 5px rgba(30,41,59,.08); white-space: normal !important; "
        "transition: box-shadow .15s ease, transform .15s ease; }",
        f"{scope} [data-testid='stButton'] button p {{ font-size: {font_size}px !important; "
        "font-weight: 700 !important; line-height: 1.25 !important; color: inherit !important; "
        "white-space: normal !important; overflow-wrap: anywhere; text-align: center; }",
        f"{scope} [data-testid='stButton'] button:hover {{ box-shadow: 0 4px 10px rgba(30,41,59,.17); }}",
        f"{scope} [data-testid='stButton'] button:focus-visible {{ outline: 3px solid #64748B !important; outline-offset: 3px; }}",
        f"@media (max-width: 760px) {{ {scope} [data-testid='stHorizontalBlock'] {{ "
        "display: grid !important; grid-template-columns: repeat(2,minmax(0,1fr)); } "
        f"{scope} [data-testid='stColumn'] {{ width: 100% !important; max-width: 100% !important; }} }}",
        f"@media (max-width: 360px) {{ {scope} [data-testid='stHorizontalBlock'] {{ grid-template-columns: 1fr; }} }}",
    ]
    for i, value in enumerate(values):
        color, pale = _NAV_COLORS[i % len(_NAV_COLORS)]
        active = value == selected
        button_key = f"score_nav_btn_{digest}_{i}"
        # The column selector also handles Streamlit versions that provide a
        # keyed container but do not expose keyed classes for individual buttons.
        selector = (f"{scope} .st-key-{button_key} button, "
                    f"{scope} [data-testid='stHorizontalBlock'] > [data-testid='stColumn']:nth-child({i+1}) button")
        rules.append(
            f"{selector} {{ background: {color if active else pale} !important; "
            f"color: {'#FFFFFF' if active else color} !important; border: 1px solid {color} !important; }}"
        )
    st.markdown("<style>" + "\n".join(rules) + "</style>", unsafe_allow_html=True)

    def choose(value):
        st.session_state[key] = value

    # Streamlit >= 1.36 is supported; key= was added to container later.
    kwargs = {"key": container_key} if "key" in inspect.signature(st.container).parameters else {}
    with st.container(**kwargs):
        if label_visibility == "visible":
            st.caption(label)
        columns = st.columns(len(values), gap="small")
        for i, (column, value) in enumerate(zip(columns, values)):
            with column:
                st.button(
                    format_func(value),
                    key=f"score_nav_btn_{digest}_{i}",
                    type="primary" if value == selected else "secondary",
                    use_container_width=True,
                    on_click=choose,
                    args=(value,),
                )
    return selected
