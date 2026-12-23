-- Optional additive SQL setup; the Supabase-only app runs equivalent DDL
-- automatically after initializing the existing guide-selection schema.
-- Do not reset any existing table. Run using the trusted DB owner/server role.
BEGIN;
CREATE TABLE IF NOT EXISTS public.student_project_access (
    reg_no TEXT PRIMARY KEY REFERENCES public.master_students(reg_no),
    access_hash TEXT NOT NULL
);
ALTER TABLE public.student_project_access ENABLE ROW LEVEL SECURITY;
CREATE TABLE IF NOT EXISTS public.project_submissions (
    reg_no TEXT PRIMARY KEY REFERENCES public.master_students(reg_no),
    programme TEXT NOT NULL,
    student_name TEXT NOT NULL,
    project_title TEXT NOT NULL,
    domain TEXT NOT NULL,
    project_type TEXT NOT NULL,
    original_guide_erp TEXT NOT NULL REFERENCES public.guides(guide_erp),
    original_guide_name TEXT NOT NULL,
    abstract_pdf BYTEA,
    abstract_filename TEXT NOT NULL DEFAULT '',
    legacy_abstract_link TEXT NOT NULL DEFAULT '',
    submitted_at TIMESTAMPTZ NOT NULL DEFAULT NOW()
);
ALTER TABLE public.project_submissions ENABLE ROW LEVEL SECURITY;
INSERT INTO public.app_settings(key,value)
VALUES ('PROJECT_SUBMISSIONS_OPEN','false') ON CONFLICT(key) DO NOTHING;
COMMIT;
