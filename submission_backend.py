"""Supabase-only student submissions, private PDF storage and student access."""
from __future__ import annotations

from datetime import timedelta, timezone
from hashlib import sha256
from hmac import compare_digest
import secrets
from threading import Lock
from urllib.parse import urlsplit
import pandas as pd
from sqlalchemy import text

import db
import guide_selection_backend as gs
from file_contracts import (SUBMISSION_COLUMNS, programme_from_register, read_master_file,
                            select_columns, validate_rows, known_programme)

PORTAL_KEY = "PROJECT_SUBMISSIONS_OPEN"
MAX_PDF_SIZE_BYTES = 5 * 1024 * 1024
_ready = False
_schema_lock = Lock()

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
                """CREATE TABLE IF NOT EXISTS public.student_project_access (
                    reg_no TEXT PRIMARY KEY REFERENCES public.master_students(reg_no),
                    access_hash TEXT NOT NULL)""",
                "ALTER TABLE public.student_project_access ENABLE ROW LEVEL SECURITY",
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

def _digest(code):
    return sha256(str(code).strip().encode()).hexdigest()

def issue_access_codes(actor, reset_reg=None):
    """Issue missing codes only; resetting one student's code invalidates old sessions."""
    ensure_schema()
    reg=db.norm_reg_no(reset_reg) if reset_reg else None
    with db.get_engine().begin() as conn:
        conn.execute(text("SELECT pg_advisory_xact_lock(728316,1)"))
        rows=conn.execute(text("""SELECT m.reg_no,m.student_name FROM public.master_students m
            LEFT JOIN public.student_project_access a ON a.reg_no=m.reg_no
            WHERE m.enrollment_status='ACTIVE' AND m.guide_selection_eligible=TRUE
            AND ((CAST(:reg AS text) IS NULL AND a.reg_no IS NULL) OR m.reg_no=:reg)
            ORDER BY m.reg_no FOR UPDATE OF m"""),{"reg":reg}).mappings().all()
        if reg and not rows:
            raise ValueError("Active eligible student not found.")
        records=[]
        params=[]
        for row in rows:
            code=secrets.token_urlsafe(16)
            records.append({"Register_Number":row["reg_no"],"Student_Name":row["student_name"],"Access_Code":code})
            params.append({"reg":row["reg_no"],"digest":_digest(code)})
        if params:
            conn.execute(text("""INSERT INTO public.student_project_access(reg_no,access_hash) VALUES (:reg,:digest)
                ON CONFLICT(reg_no) DO UPDATE SET access_hash=EXCLUDED.access_hash"""),params)
            _audit(conn,actor,"STUDENT_ACCESS_CODE_RESET" if reg else "STUDENT_ACCESS_CODES_ISSUED",reg or "")
    return pd.DataFrame(records,columns=["Register_Number","Student_Name","Access_Code"])

def authenticate_student(reg_no, code):
    ensure_schema()
    reg=db.norm_reg_no(reg_no)
    programme_from_register(reg)
    credential=_digest(code)
    with db.get_engine().connect() as conn:
        row=conn.execute(text("""SELECT m.reg_no,m.student_name,a.access_hash FROM public.master_students m
            JOIN public.student_project_access a ON a.reg_no=m.reg_no
            WHERE m.reg_no=:reg AND m.enrollment_status='ACTIVE' AND m.guide_selection_eligible=TRUE"""),{"reg":reg}).mappings().first()
    if not row or not row["access_hash"] or not compare_digest(credential,row["access_hash"]):
        raise ValueError("Invalid Register Number or access code. Contact the coordinator if you need a code.")
    return {"reg_no":reg,"name":row["student_name"],"credential":credential}

def _authorized_student(conn, reg, credential, lock=False):
    row=conn.execute(text("""SELECT m.reg_no,m.student_name,a.access_hash FROM public.master_students m
        JOIN public.student_project_access a ON a.reg_no=m.reg_no
        WHERE m.reg_no=:reg AND m.enrollment_status='ACTIVE' AND m.guide_selection_eligible=TRUE""" +
        (" FOR UPDATE OF m,a" if lock else "")),{"reg":reg}).mappings().first()
    if not row or not row["access_hash"] or not compare_digest(str(credential),row["access_hash"]):
        raise PermissionError("Student access expired or changed. Sign in again.")
    return row

def _validate_pdf(data):
    if not isinstance(data,bytes) or len(data)>MAX_PDF_SIZE_BYTES or not data.startswith(b"%PDF-"):
        raise ValueError("Upload a genuine PDF no larger than 5 MB.")

def submit_project(reg_no, credential, guide_erp, project_type, title, domain, pdf):
    """Commit the abstract, registration, mapping and audit together or not at all."""
    reg,erp=db.norm_reg_no(reg_no),db.norm_erp(guide_erp)
    programme=programme_from_register(reg)
    title,domain=str(title).strip(),str(domain).strip()
    if not title or not domain or project_type not in {"In-House","Internship"}:
        raise ValueError("Project title, domain and valid project type are required.")
    _validate_pdf(pdf)
    ensure_schema()
    with db.get_engine().begin() as conn:
        db._lock_roster(conn, exclusive=True)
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

def import_legacy_submissions(data,filename,actor):
    """One-time offline import, never calls Google or overwrites existing projects/mappings."""
    frame=select_columns(read_master_file(data,filename),(*SUBMISSION_COLUMNS,"Abstract_Link"),
        optional=("Abstract_Link",))
    frame=validate_rows(frame,"Register_Number","Student_Name",db.norm_reg_no)
    ensure_schema()
    imported=0
    skipped=0
    with db.get_engine().begin() as conn:
        db._lock_roster(conn,exclusive=True)
        setting=conn.execute(text("SELECT value FROM public.app_settings WHERE key=:k FOR SHARE"),{"k":PORTAL_KEY}).first()
        if not setting or str(setting[0]).lower()!="false":
            raise ValueError("Close new submissions before importing previous records.")
        for row in frame.to_dict("records"):
            reg=row["Register_Number"]
            if conn.execute(text("SELECT 1 FROM public.project_submissions WHERE reg_no=:reg"),{"reg":reg}).first():
                skipped+=1
                continue
            erp=db.norm_erp(row["Guide_ERP_ID"])
            student=conn.execute(text("SELECT student_name FROM public.master_students WHERE reg_no=:reg FOR UPDATE"),{"reg":reg}).first()
            guide=conn.execute(text("SELECT guide_name FROM public.guides WHERE guide_erp=:erp"),{"erp":erp}).first()
            if not student or not guide:
                raise ValueError(f"Missing student or original faculty master record for {reg}. Import masters first. No changes saved.")
            if not row["Project_Title"] or not row["Domain"] or not row["Project Type"]:
                raise ValueError(f"Incomplete legacy project record for {reg}. No changes saved.")
            prog=known_programme(reg) or row["Programme"]
            link=row["Abstract_Link"]
            if link and (urlsplit(link).scheme!="https" or not urlsplit(link).netloc):
                raise ValueError(f"Invalid legacy abstract link for {reg}. No changes saved.")
            conn.execute(text("""INSERT INTO public.guide_selections(student_reg_no,guide_erp)
                VALUES (:reg,:erp) ON CONFLICT(student_reg_no) DO NOTHING"""),{"reg":reg,"erp":erp})
            conn.execute(text("""INSERT INTO public.project_submissions(reg_no,programme,student_name,project_title,domain,project_type,
                original_guide_erp,original_guide_name,legacy_abstract_link)
                VALUES (:reg,:programme,:name,:title,:domain,:ptype,:erp,:guide,:link)"""),
                {"reg":reg,"programme":prog,"name":student[0],"title":row["Project_Title"],"domain":row["Domain"],
                 "ptype":row["Project Type"],"erp":erp,"guide":guide[0],"link":link})
            imported+=1
        _audit(conn,actor,"LEGACY_PROJECTS_IMPORTED")
    return imported,skipped
