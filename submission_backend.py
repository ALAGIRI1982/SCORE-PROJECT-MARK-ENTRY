"""Supabase-only student submissions, private PDF storage and student access."""
from __future__ import annotations

from datetime import date, datetime, timedelta, timezone
from hashlib import sha256
from hmac import compare_digest, new as hmac_new
import secrets
import json
from threading import Lock
from urllib.parse import urlsplit
import pandas as pd
from sqlalchemy import text
from erp_ids import resolve_erp_key
from project_title_format import standardize_project_title
from project_domain_format import standardize_project_domain

import db
import guide_selection_backend as gs
from file_contracts import (SUBMISSION_COLUMNS, programme_from_register, read_master_file,
                            select_columns, validate_rows, known_programme)

PORTAL_KEY = "PROJECT_SUBMISSIONS_OPEN"
MAX_PDF_SIZE_BYTES = 5 * 1024 * 1024
_ready = False
_schema_lock = Lock()
# Server-only signing key. Existing sessions automatically expire on a worker restart.
_SESSION_KEY = secrets.token_bytes(32)

def ensure_schema():
    global _ready
    if _ready:
        return
    with _schema_lock:
        if _ready:
            return
        gs.ensure_guide_selection_schema()
        with db.get_engine().begin() as conn:
            for sql in (
                """CREATE TABLE IF NOT EXISTS public.project_submissions (
                    reg_no TEXT PRIMARY KEY REFERENCES public.master_students(reg_no),
                    programme TEXT NOT NULL, student_name TEXT NOT NULL,
                    project_title TEXT NOT NULL, domain TEXT NOT NULL, project_type TEXT NOT NULL,
                    original_guide_erp TEXT NOT NULL REFERENCES public.guides(guide_erp),
                    original_guide_name TEXT NOT NULL, abstract_pdf BYTEA,
                    abstract_filename TEXT NOT NULL DEFAULT '', legacy_abstract_link TEXT NOT NULL DEFAULT '',
                    submitted_at TIMESTAMPTZ NOT NULL DEFAULT NOW())""",
                # Private data is accessible only via the trusted server DB connection.
                "ALTER TABLE public.project_submissions ENABLE ROW LEVEL SECURITY",
                "INSERT INTO public.app_settings(key,value) VALUES ('PROJECT_SUBMISSIONS_OPEN','false') ON CONFLICT(key) DO NOTHING",
            ):
                conn.execute(text(sql))
        _ready = True

def _audit(conn, actor, action, reg="", details="{}"):
    conn.execute(text("""INSERT INTO public.audit_log(event_type,actor,panel_no,reg_no,details,run_id,target_id,action)
        VALUES (:action,:actor,'',:reg,CAST(:details AS jsonb),'','',:action)"""),
        {"action":action,"actor":actor,"reg":reg,"details":details})

def read_portal_open():
    ensure_schema()
    return db.get_setting(PORTAL_KEY, "false").strip().lower() == "true"

def set_portal_open(enabled, actor):
    ensure_schema()
    with db.get_engine().begin() as conn:
        conn.execute(text("""INSERT INTO public.app_settings(key,value,updated_at) VALUES (:k,:v,NOW())
            ON CONFLICT(key) DO UPDATE SET value=EXCLUDED.value,updated_at=NOW()"""),
            {"k":PORTAL_KEY,"v":"true" if enabled else "false"})
        _audit(conn,actor,"PROJECT_SUBMISSIONS_OPENED" if enabled else "PROJECT_SUBMISSIONS_CLOSED")

def _dob_text(value):
    return "" if value is None else str(value).strip()


def _canonical_dob(value):
    """Accept Indian day-first dates, ISO dates and common Excel date strings."""
    raw = _dob_text(value)
    if not raw:
        return ""
    if isinstance(value, (date, datetime)):
        return value.strftime("%Y-%m-%d")
    # Excel date cells may be returned as ISO datetime strings with a time suffix.
    try:
        return datetime.fromisoformat(raw).date().isoformat()
    except ValueError:
        pass
    for fmt in ("%d/%m/%Y", "%d-%m-%Y", "%d.%m.%Y", "%d %b %Y",
                "%d-%b-%Y", "%d %B %Y", "%d-%B-%Y", "%Y/%m/%d"):
        try:
            return datetime.strptime(raw, fmt).date().isoformat()
        except ValueError:
            continue
    raise ValueError("Invalid DOB format. Enter DD/MM/YYYY or YYYY-MM-DD.")


def _session_credential(row):
    """Sign the current master identity without storing the DOB in session state."""
    payload = f"dob-login-v1\0{row['reg_no']}\0{_dob_text(row['dob'])}".encode()
    return hmac_new(_SESSION_KEY, payload, sha256).hexdigest()


def _find_student(conn, reg, lock=False):
    return conn.execute(text("""SELECT m.reg_no,m.student_name,m.dob
        FROM public.master_students m
        WHERE m.reg_no=:reg AND m.enrollment_status='ACTIVE'
        AND m.guide_selection_eligible=TRUE""" +
        (" FOR UPDATE OF m" if lock else "")),{"reg":reg}).mappings().first()


def authenticate_student(reg_no, dob=None):
    """DOB is optional. If supplied, verify it against the student master."""
    ensure_schema()
    reg = db.norm_reg_no(reg_no)
    programme_from_register(reg)
    with db.get_engine().connect() as conn:
        row = _find_student(conn, reg)
    if not row:
        raise ValueError("Register Number not found or not eligible. Contact the coordinator.")
    if _dob_text(dob):
        entered = _canonical_dob(dob)
        if not _dob_text(row["dob"]):
            raise ValueError("No DOB is stored for this student. Leave DOB blank or contact the coordinator.")
        try:
            stored = _canonical_dob(row["dob"])
        except ValueError:
            raise ValueError("The stored DOB has an invalid format. Contact the coordinator.") from None
        if not compare_digest(entered, stored):
            raise ValueError("Date of Birth does not match the student record.")
    return {"reg_no":reg,"name":row["student_name"],"credential":_session_credential(row)}


def _authorized_student(conn, reg, credential, lock=False):
    row = _find_student(conn, reg, lock)
    if not row or not isinstance(credential, str) or not compare_digest(credential, _session_credential(row)):
        raise PermissionError("Student session expired or changed. Sign in again.")
    return row

def _validate_pdf(data):
    if not isinstance(data,bytes) or len(data)>MAX_PDF_SIZE_BYTES or not data.startswith(b"%PDF-"):
        raise ValueError("Upload a genuine PDF no larger than 5 MB.")

def submit_project(reg_no, credential, guide_erp, project_type, title, domain, pdf):
    """Commit the abstract, registration, mapping and audit together or not at all."""
    reg=db.norm_reg_no(reg_no)
    programme=programme_from_register(reg)
    title,domain=standardize_project_title(title),standardize_project_domain(domain)
    if not title or not domain or project_type not in {"In-House","Internship"}:
        raise ValueError("Project title, domain and valid project type are required.")
    _validate_pdf(pdf)
    ensure_schema()
    with db.get_engine().begin() as conn:
        db._lock_roster(conn, exclusive=True)
        erp=db.resolve_guide_erp(conn, guide_erp)
        setting=conn.execute(text("SELECT value FROM public.app_settings WHERE key=:k FOR SHARE"),{"k":PORTAL_KEY}).first()
        if not setting or str(setting[0]).lower()!="true":
            raise ValueError("New project submissions are closed.")
        student=_authorized_student(conn,reg,credential,lock=True)
        if conn.execute(text("SELECT 1 FROM public.project_submissions WHERE reg_no=:reg"),{"reg":reg}).first():
            raise ValueError("Project already submitted. Sign in again to retrieve the receipt.")
        guide=conn.execute(text("SELECT guide_name FROM public.guides WHERE guide_erp=:erp AND is_active=TRUE FOR SHARE"),{"erp":erp}).first()
        if not guide:
            raise ValueError("Selected guide is no longer active.")
        current=conn.execute(text("SELECT guide_erp FROM public.guide_selections WHERE student_reg_no=:reg FOR UPDATE"),{"reg":reg}).first()
        if current:
            raise ValueError("An existing guide mapping was found without a submission. Ask admin to import your existing submission or reconcile the mapping.")
        conn.execute(text("UPDATE public.master_students SET programme=:p,updated_at=NOW() WHERE reg_no=:reg"),{"p":programme,"reg":reg})
        conn.execute(text("INSERT INTO public.guide_selections(student_reg_no,guide_erp) VALUES (:reg,:erp)"),{"reg":reg,"erp":erp})
        conn.execute(text("""INSERT INTO public.project_submissions(reg_no,programme,student_name,project_title,domain,project_type,
            original_guide_erp,original_guide_name,abstract_pdf,abstract_filename)
            VALUES (:reg,:p,:name,:title,:domain,:type,:erp,:guide,:pdf,:filename)"""),
            {"reg":reg,"p":programme,"name":student["student_name"],"title":title,"domain":domain,"type":project_type,
             "erp":erp,"guide":guide[0],"pdf":pdf,"filename":f"{reg}_Abstract.pdf"})
        _audit(conn,f"student:{reg}","PROJECT_SUBMITTED",reg)

def _receipt(conn,reg):
    row=conn.execute(text("""SELECT p.*, p.pdf_present AS has_pdf,
        COALESCE(gs.guide_erp,p.original_guide_erp) AS current_guide_erp,
        COALESCE(g.guide_name,p.original_guide_name) AS current_guide_name
        FROM (SELECT reg_no,programme,student_name,project_title,domain,project_type,
            original_guide_erp,original_guide_name,abstract_filename,legacy_abstract_link,submitted_at,
            (abstract_pdf IS NOT NULL) AS pdf_present FROM public.project_submissions WHERE reg_no=:reg) p
        LEFT JOIN public.guide_selections gs ON gs.student_reg_no=p.reg_no
        LEFT JOIN public.guides g ON g.guide_erp=COALESCE(gs.guide_erp,p.original_guide_erp)"""),{"reg":reg}).mappings().first()
    if not row:
        return None
    return {"timestamp":row["submitted_at"].astimezone(timezone(timedelta(hours=5,minutes=30))).strftime("%d-%b-%Y %I:%M:%S %p IST"),
        "programme":row["programme"],"reg_no":row["reg_no"],"name":row["student_name"],
        "project_type":row["project_type"],"project_title":row["project_title"],"domain":row["domain"],
        "guide":row["current_guide_name"],"guide_erp_id":row["current_guide_erp"],"has_pdf":row["has_pdf"],
        "legacy_abstract_link":row["legacy_abstract_link"]}

def student_receipt(reg,credential):
    ensure_schema()
    with db.get_engine().connect() as conn:
        _authorized_student(conn,reg,credential)
        return _receipt(conn,reg)

def read_abstract(reg,credential=None,*,admin=False):
    ensure_schema()
    with db.get_engine().connect() as conn:
        if not admin:
            _authorized_student(conn,reg,credential)
        row=conn.execute(text("SELECT abstract_filename,abstract_pdf FROM public.project_submissions WHERE reg_no=:reg"),{"reg":reg}).first()
        return (row[0],bytes(row[1])) if row and row[1] is not None else None

def attach_legacy_abstract(reg_no,pdf,actor):
    """Privately store a previously downloaded legacy PDF without overwriting an existing PDF."""
    reg=db.norm_reg_no(reg_no)
    _validate_pdf(pdf)
    ensure_schema()
    with db.get_engine().begin() as conn:
        row=conn.execute(text("""UPDATE public.project_submissions
            SET abstract_pdf=:pdf,abstract_filename=:filename
            WHERE reg_no=:reg AND abstract_pdf IS NULL RETURNING reg_no"""),
            {"reg":reg,"pdf":pdf,"filename":f"{reg}_Abstract.pdf"}).first()
        if not row:
            raise ValueError("Student not found or a PDF is already stored. No existing PDF was overwritten.")
        _audit(conn,actor,"LEGACY_ABSTRACT_IMPORTED",reg)


def request_change(reg,credential,new_erp):
    ensure_schema()
    # Authorization is checked again inside the request transaction.
    return gs.request_guide_change(reg,new_erp,authorize=lambda conn: _authorized_student(conn,reg,credential,lock=True),
                                   require_submission=True)

def student_change_requests(reg,credential):
    ensure_schema()
    with db.get_engine().connect() as conn:
        _authorized_student(conn,reg,credential)
        return pd.read_sql(text("""SELECT r.req_id AS "Request",g.guide_name AS "Requested Guide",
            r.status AS "Status",r.response_note AS "Response"
            FROM public.guide_change_requests r JOIN public.guides g ON g.guide_erp=r.new_guide_erp
            WHERE r.student_reg_no=:reg ORDER BY r.requested_at DESC"""),conn,params={"reg":reg})


def read_submissions():
    ensure_schema()
    with db.get_engine().connect() as conn:
        return pd.read_sql(text("""SELECT p.programme AS "Programme",p.reg_no AS "Register_Number",
            p.student_name AS "Student_Name",p.project_title AS "Project_Title",p.domain AS "Domain",
            COALESCE(g.guide_name,p.original_guide_name) AS "Guide_Name",p.project_type AS "Project Type",
            COALESCE(gs.guide_erp,p.original_guide_erp) AS "Guide_ERP_ID",
            (p.abstract_pdf IS NOT NULL) AS "Has_PDF",p.legacy_abstract_link AS "Legacy_Abstract_Link"
            FROM public.project_submissions p LEFT JOIN public.guide_selections gs ON gs.student_reg_no=p.reg_no
            LEFT JOIN public.guides g ON g.guide_erp=COALESCE(gs.guide_erp,p.original_guide_erp) ORDER BY p.reg_no"""),conn)

def import_legacy_submissions(data,filename,actor,progress=None):
    """Validate the entire file, then bulk-insert inside one atomic transaction.

    No individual student triggers a database round trip. Previous submissions
    are skipped; prior guide mappings are preserved. The roster lock and live
    registration guard are retained. All pending writes commit together or roll
    back together. Progress counts are provisional until this function returns.
    """
    def notify(stage, processed=0, total=0, pending=0, skipped=0):
        if progress is not None:
            progress(stage, processed, total, pending, skipped)

    notify("reading")
    frame=select_columns(read_master_file(data,filename),(*SUBMISSION_COLUMNS,"Abstract_Link"),
        optional=("Abstract_Link",))
    frame=validate_rows(frame,"Register_Number","Student_Name",db.norm_reg_no)
    rows=frame.to_dict("records")
    total=len(rows)
    notify("checking", total=total)
    ensure_schema()
    imported=0
    skipped=0
    with db.get_engine().begin() as conn:
        db._lock_roster(conn,exclusive=True)
        setting=conn.execute(text("SELECT value FROM public.app_settings WHERE key=:k FOR SHARE"),{"k":PORTAL_KEY}).first()
        if not setting or str(setting[0]).lower()!="false":
            raise ValueError("Close new submissions before importing previous records.")
        # Keep the existing ERP migration guard.
        guide_keys=db.existing_guide_erp_keys(conn)
        reg_ids=json.dumps([r["Register_Number"] for r in rows])
        existing=set(conn.execute(text("""
            SELECT reg_no FROM public.project_submissions
            WHERE reg_no IN (SELECT jsonb_array_elements_text(CAST(:ids AS jsonb)))
        """),{"ids":reg_ids}).scalars().all())
        skipped=len(existing)
        new_rows=[r for r in rows if r["Register_Number"] not in existing]

        # Lock only the matching student master entries and use their saved
        # names. Preserve the same eligibility/existence rule as the old import.
        if new_rows:
            student_ids=json.dumps([r["Register_Number"] for r in new_rows])
            students=dict(conn.execute(text("""
                SELECT reg_no,student_name FROM public.master_students
                WHERE reg_no IN (SELECT jsonb_array_elements_text(CAST(:ids AS jsonb)))
                ORDER BY reg_no FOR UPDATE
            """),{"ids":student_ids}).all())
            # Cache each unique ERP resolution rather than scanning the faculty
            # key list for every student.
            erp_cache={}
            for row in new_rows:
                raw=row["Guide_ERP_ID"]
                if raw not in erp_cache:
                    try:
                        erp_cache[raw]=resolve_erp_key(raw,guide_keys)
                    except ValueError as exc:
                        raise ValueError(f"{row['Register_Number']}: {exc}. No changes saved.") from exc
            guide_ids=json.dumps(sorted(set(erp_cache.values())))
            guides=dict(conn.execute(text("""
                SELECT guide_erp,guide_name FROM public.guides
                WHERE guide_erp IN (SELECT jsonb_array_elements_text(CAST(:ids AS jsonb)))
                ORDER BY guide_erp FOR SHARE
            """),{"ids":guide_ids}).all())
        else:
            students={}
            guides={}
            erp_cache={}

        # Complete field and master validation BEFORE the first write. The
        # existing transaction still protects against database-side failures.
        payload=[]
        notify("validating",0,total,0,skipped)
        for processed,row in enumerate(rows,start=1):
            reg=row["Register_Number"]
            if reg not in existing:
                erp=erp_cache[row["Guide_ERP_ID"]]
                if reg not in students or erp not in guides:
                    raise ValueError(f"Missing student or original faculty master record for {reg}. Import masters first. No changes saved.")
                if not row["Project_Title"] or not row["Domain"] or not row["Project Type"]:
                    raise ValueError(f"Incomplete legacy project record for {reg}. No changes saved.")
                prog=known_programme(reg) or row["Programme"]
                link=row["Abstract_Link"]
                if link and (urlsplit(link).scheme!="https" or not urlsplit(link).netloc):
                    raise ValueError(f"Invalid legacy abstract link for {reg}. No changes saved.")
                payload.append({"reg_no":reg,"programme":prog,"name":students[reg],
                                "title":row["Project_Title"],"domain":row["Domain"],
                                "ptype":row["Project Type"],"erp":erp,
                                "guide":guides[erp],"link":link})
            # Progress updates in local validation need not be sent for every
            # row. Counts here represent validation, not committed inserts.
            if processed==total or processed%100==0:
                notify("validating",processed,total,len(payload),skipped)

        # Bound each JSON parameter to 500 rows. PostgreSQL executes two
        # set-based INSERTs per batch instead of five statements per student.
        # Bind all values as data, including titles containing quotes.
        notify("writing",skipped,total,0,skipped)
        batch_size=500
        for offset in range(0,len(payload),batch_size):
            batch=payload[offset:offset+batch_size]
            params={"rows":json.dumps(batch,ensure_ascii=False)}
            conn.execute(text("""
                INSERT INTO public.guide_selections(student_reg_no,guide_erp)
                SELECT r.reg_no,r.erp FROM jsonb_to_recordset(CAST(:rows AS jsonb))
                    AS r(reg_no text,erp text)
                ON CONFLICT(student_reg_no) DO NOTHING
            """),params)
            conn.execute(text("""
                INSERT INTO public.project_submissions(reg_no,programme,student_name,project_title,domain,project_type,
                    original_guide_erp,original_guide_name,legacy_abstract_link)
                SELECT r.reg_no,r.programme,r.name,r.title,r.domain,r.ptype,r.erp,r.guide,r.link
                FROM jsonb_to_recordset(CAST(:rows AS jsonb))
                    AS r(reg_no text,programme text,name text,title text,domain text,
                         ptype text,erp text,guide text,link text)
            """),params)
            imported+=len(batch)
            notify("writing",imported+skipped,total,imported,skipped)

        _audit(conn,actor,"LEGACY_PROJECTS_IMPORTED")
        notify("committing",total,total,imported,skipped)
    return imported,skipped
