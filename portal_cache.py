"""Shared short-lived reference-data reads for all four workspaces.

Only display/reference data is cached. Submit, login verification, authorization,
lock checks and writes remain authoritative in their backends.
"""
import streamlit as st
import db
import guide_selection_backend as gs

def cached(fn, ttl=30, max_entries=256):
    return st.cache_data(ttl=ttl, max_entries=max_entries, show_spinner=False)(fn)

active_review = cached(db.get_active_review, 15)
guide_enabled = cached(db.is_guide_entry_enabled, 15)
guide_change_enabled = cached(gs.is_guide_change_requests_enabled, 15)
panels = cached(db.read_panels)
students = cached(db.read_students)
guides = cached(db.read_guides)
criteria = cached(db.read_criteria)
marks = cached(db.read_marks, 15)
panel_locks = cached(db.read_submitted_panels, 15)
guide_locks = cached(db.read_submitted_guides, 15)
guide_roster = cached(gs.guide_evaluation_roster, 15)
guide_assignments = cached(gs.assigned_students_for_guide, 15)
active_guides = cached(gs.active_guides)
active_students = cached(gs.active_students)
student_assignment = cached(gs.student_assignment, 15)
submission_assignments = cached(gs.submission_assignments, 15)
guide_requests = cached(gs.guide_pending_requests, 15)

def invalidate(*readers):
    for reader in readers:
        reader.clear()

def invalidate_mapping(reg_no=None, guide_erp=None):
    invalidate(guide_roster, submission_assignments, active_students)
    if reg_no is None or guide_erp is None:
        invalidate(guide_assignments, student_assignment, guide_requests)
    else:
        try:
            student_assignment.clear(db.norm_reg_no(reg_no))
            guide_assignments.clear(db.norm_erp(guide_erp))
        except TypeError:
            invalidate(guide_assignments, student_assignment)

def invalidate_master(kind):
    if kind == "faculty":
        invalidate(active_guides, guides, students, guide_roster, student_assignment,
                   submission_assignments, guide_requests)
    else:
        invalidate(active_students, guide_assignments, guide_requests)

def invalidate_evaluation():
    invalidate(active_review, guide_enabled, panels, students, guides, criteria,
               marks, panel_locks, guide_locks, guide_roster, guide_assignments)
