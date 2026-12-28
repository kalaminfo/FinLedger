-- =============================================================================
-- FinLedger – Supabase Migration: Document Basket & Short Ticket IDs
-- =============================================================================
-- Safe, idempotent migration to run in Supabase SQL Editor AFTER:
--   1. finledger_database.sql
--   2. 20261208_username_auth_migration.sql
--   3. 20261209_workflow_rules_and_admin_enhancements.sql
-- =============================================================================

BEGIN;

-- -----------------------------------------------------------------------------
-- 1. Create Document Basket table (`public.basket_files`)
--    Stores PDF, Excel (.xlsx/.xls/.csv), and supporting files collected in the
--    Dashboard Basket before users select 1 or multiple files to create
--    Queries, Drafts, or Requests.
-- -----------------------------------------------------------------------------
CREATE TABLE IF NOT EXISTS public.basket_files (
  id text PRIMARY KEY,
  file_name text NOT NULL,
  mime_type text NOT NULL DEFAULT 'application/octet-stream',
  byte_size bigint NOT NULL DEFAULT 0,
  file_kind text NOT NULL DEFAULT 'other' CHECK (file_kind IN ('pdf', 'excel', 'other')),
  storage_bucket text NOT NULL DEFAULT 'finledger-pdfs',
  storage_path text NOT NULL,
  pdf_id text NULL,
  status text NOT NULL DEFAULT 'pending' CHECK (status IN ('pending', 'assigned')),
  assigned_kind text NULL CHECK (assigned_kind IS NULL OR assigned_kind IN ('Query', 'Draft', 'Request')),
  assigned_ref text NULL,
  uploaded_by text NOT NULL DEFAULT '',
  uploaded_by_user_id uuid NULL REFERENCES auth.users(id) ON DELETE SET NULL,
  created_at timestamptz NOT NULL DEFAULT now()
);

CREATE INDEX IF NOT EXISTS idx_basket_files_status_created
  ON public.basket_files (status, created_at DESC);

ALTER TABLE public.basket_files ENABLE ROW LEVEL SECURITY;

DROP POLICY IF EXISTS basket_files_select_authorized ON public.basket_files;
CREATE POLICY basket_files_select_authorized
  ON public.basket_files
  FOR SELECT
  TO authenticated
  USING (
    EXISTS (
      SELECT 1 FROM public.user_profiles up
      WHERE up.id = auth.uid() AND up.active = true
    )
  );

DROP POLICY IF EXISTS basket_files_insert_authorized ON public.basket_files;
CREATE POLICY basket_files_insert_authorized
  ON public.basket_files
  FOR INSERT
  TO authenticated
  WITH CHECK (
    EXISTS (
      SELECT 1 FROM public.user_profiles up
      WHERE up.id = auth.uid() AND up.active = true
    )
  );

DROP POLICY IF EXISTS basket_files_update_authorized ON public.basket_files;
CREATE POLICY basket_files_update_authorized
  ON public.basket_files
  FOR UPDATE
  TO authenticated
  USING (
    EXISTS (
      SELECT 1 FROM public.user_profiles up
      WHERE up.id = auth.uid() AND up.active = true
    )
  )
  WITH CHECK (
    EXISTS (
      SELECT 1 FROM public.user_profiles up
      WHERE up.id = auth.uid() AND up.active = true
    )
  );

DROP POLICY IF EXISTS basket_files_delete_admin_or_owner ON public.basket_files;
DROP POLICY IF EXISTS basket_files_delete_authorized ON public.basket_files;
CREATE POLICY basket_files_delete_authorized
  ON public.basket_files
  FOR DELETE
  TO authenticated
  USING (
    EXISTS (
      SELECT 1 FROM public.user_profiles up
      WHERE up.id = auth.uid() AND up.active = true
    )
  );

-- -----------------------------------------------------------------------------
-- 2. Allow Excel/Office/Image MIME types in `finledger-pdfs` bucket (for basket/)
-- -----------------------------------------------------------------------------
UPDATE storage.buckets
   SET allowed_mime_types = ARRAY[
     'application/pdf',
     'application/vnd.ms-excel',
     'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
     'text/csv',
     'text/plain',
     'image/png',
     'image/jpeg',
     'application/msword',
     'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
     'application/octet-stream'
   ]
 WHERE id = 'finledger-pdfs';

-- -----------------------------------------------------------------------------
-- 3. Short & Concise Ticket IDs (`allocate_ticket_number`)
--    Generates exact AAMMJJ0001 format (e.g. 2612200001, 2612200002)
-- -----------------------------------------------------------------------------
CREATE TABLE IF NOT EXISTS public.ticket_sequences (
  seq_key text PRIMARY KEY,
  last_value bigint NOT NULL DEFAULT 0,
  updated_at timestamptz NOT NULL DEFAULT now()
);

CREATE OR REPLACE FUNCTION public.allocate_ticket_number(p_kind text)
RETURNS text
LANGUAGE plpgsql
SECURITY DEFINER
SET search_path = public
AS $$
DECLARE
  v_day text := to_char(now() AT TIME ZONE 'UTC', 'YYMMDD');
  v_seq_key text;
  v_next bigint;
BEGIN
  v_seq_key := 'TICKET_' || v_day;

  INSERT INTO public.ticket_sequences (seq_key, last_value, updated_at)
  VALUES (v_seq_key, 1, now())
  ON CONFLICT (seq_key) DO UPDATE
    SET last_value = public.ticket_sequences.last_value + 1,
        updated_at = now()
  RETURNING last_value INTO v_next;

  RETURN v_day || lpad(v_next::text, 4, '0');
END;
$$;

GRANT EXECUTE ON FUNCTION public.allocate_ticket_number(text) TO authenticated;

-- Make `team` nullable/optional on `queries` and `requests` so Responsible remains primary required field
ALTER TABLE public.queries
  ALTER COLUMN team DROP NOT NULL,
  ALTER COLUMN team SET DEFAULT '';

ALTER TABLE public.requests
  ALTER COLUMN team DROP NOT NULL,
  ALTER COLUMN team SET DEFAULT '';

COMMIT;
