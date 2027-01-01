-- VIT SCORE: database-backed guide selection migration.
-- Run once in Supabase SQL Editor. Safe to re-run.

ALTER TABLE public.master_students
  ADD COLUMN IF NOT EXISTS dob TEXT NOT NULL DEFAULT '',
  ADD COLUMN IF NOT EXISTS student_email TEXT NOT NULL DEFAULT '',
  ADD COLUMN IF NOT EXISTS guide_selection_eligible BOOLEAN NOT NULL DEFAULT TRUE;

ALTER TABLE public.guides
  ADD COLUMN IF NOT EXISTS designation TEXT NOT NULL DEFAULT '',
  ADD COLUMN IF NOT EXISTS mobile_no TEXT NOT NULL DEFAULT '',
  ADD COLUMN IF NOT EXISTS rank TEXT NOT NULL DEFAULT '';

CREATE TABLE IF NOT EXISTS public.selection_config (
  id SMALLINT PRIMARY KEY DEFAULT 1 CHECK (id = 1),
  is_open BOOLEAN NOT NULL DEFAULT FALSE,
  deadline_ts TIMESTAMPTZ,
  allow_post_deadline_guide_approval BOOLEAN NOT NULL DEFAULT FALSE,
  updated_by TEXT NOT NULL DEFAULT '',
  updated_at TIMESTAMPTZ NOT NULL DEFAULT NOW()
);
INSERT INTO public.selection_config (id, is_open)
VALUES (1, FALSE) ON CONFLICT (id) DO NOTHING;

CREATE TABLE IF NOT EXISTS public.guide_selections (
  student_reg_no TEXT PRIMARY KEY REFERENCES public.master_students(reg_no) ON UPDATE CASCADE,
  guide_erp TEXT NOT NULL REFERENCES public.guides(guide_erp),
  selected_at TIMESTAMPTZ NOT NULL DEFAULT NOW(),
  updated_at TIMESTAMPTZ NOT NULL DEFAULT NOW()
);
CREATE INDEX IF NOT EXISTS ix_guide_selections_guide ON public.guide_selections(guide_erp);

CREATE TABLE IF NOT EXISTS public.guide_change_requests (
  req_id BIGSERIAL PRIMARY KEY,
  student_reg_no TEXT NOT NULL REFERENCES public.master_students(reg_no) ON UPDATE CASCADE,
  old_guide_erp TEXT NOT NULL REFERENCES public.guides(guide_erp),
  new_guide_erp TEXT NOT NULL REFERENCES public.guides(guide_erp),
  status TEXT NOT NULL DEFAULT 'PENDING' CHECK (status IN ('PENDING','APPROVED','REJECTED')),
  requested_at TIMESTAMPTZ NOT NULL DEFAULT NOW(),
  responded_at TIMESTAMPTZ,
  responded_by TEXT,
  response_note TEXT NOT NULL DEFAULT ''
);
CREATE INDEX IF NOT EXISTS ix_guide_change_target_status
  ON public.guide_change_requests(new_guide_erp, status, requested_at DESC);
CREATE INDEX IF NOT EXISTS ix_guide_change_student
  ON public.guide_change_requests(student_reg_no, requested_at DESC);

-- The unique partial index prevents duplicate pending requests for the same target guide.
CREATE UNIQUE INDEX IF NOT EXISTS uq_pending_student_target_guide
  ON public.guide_change_requests(student_reg_no, new_guide_erp)
  WHERE status = 'PENDING';
