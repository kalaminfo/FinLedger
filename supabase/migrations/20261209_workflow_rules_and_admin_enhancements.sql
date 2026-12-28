-- =============================================================================
-- FinLedger – Supabase Migration: Workflow Rules, Unified Matrix & Admin Control
-- =============================================================================
-- Non-destructive & idempotent migration to run in Supabase SQL Editor AFTER
-- `finledger_database.sql` and `20261208_username_auth_migration.sql`.
-- Preserves all existing tables, users, RLS rules, and operational data.
-- =============================================================================

BEGIN;

-- -----------------------------------------------------------------------------
-- 1. Support `ref_az`, `concern` and multi-line Tickets on `queries` & `requests`
-- -----------------------------------------------------------------------------
ALTER TABLE public.queries
  ADD COLUMN IF NOT EXISTS ref_az text NOT NULL DEFAULT '',
  ADD COLUMN IF NOT EXISTS concern text NOT NULL DEFAULT '';

ALTER TABLE public.requests
  ADD COLUMN IF NOT EXISTS ref_az text NOT NULL DEFAULT '',
  ADD COLUMN IF NOT EXISTS concern text NOT NULL DEFAULT '';

-- Allow multi-line queries & requests sharing a common QR.../REQ... ticket ID
ALTER TABLE public.queries DROP CONSTRAINT IF EXISTS queries_id_query_key;
ALTER TABLE public.requests DROP CONSTRAINT IF EXISTS requests_id_request_key;

CREATE INDEX IF NOT EXISTS idx_queries_id_query ON public.queries (id_query);
CREATE INDEX IF NOT EXISTS idx_requests_id_request ON public.requests (id_request);

-- Non-unique composite indexes to accelerate duplicate-invoice checks per supplier
CREATE INDEX IF NOT EXISTS idx_drafts_supplier_inv ON public.drafts (lower(supplier), lower(invoice_credit_no));
CREATE INDEX IF NOT EXISTS idx_queries_supplier_inv ON public.queries (lower(supplier), lower(n_invoice));
CREATE INDEX IF NOT EXISTS idx_requests_supplier_inv ON public.requests (lower(supplier), lower(n_invoice));

-- -----------------------------------------------------------------------------
-- 2. Extend `statuses` (`tblStatuts`) with per-status Exigible Rules
-- -----------------------------------------------------------------------------
ALTER TABLE public.statuses
  ADD COLUMN IF NOT EXISTS require_comment boolean NOT NULL DEFAULT true,
  ADD COLUMN IF NOT EXISTS min_comment_chars integer NOT NULL DEFAULT 25,
  ADD COLUMN IF NOT EXISTS require_ref_az boolean NOT NULL DEFAULT false,
  ADD COLUMN IF NOT EXISTS exigible_fields jsonb NOT NULL DEFAULT '[]'::jsonb;

-- Ensure "Drafted" status exists and enforces mandatory Ref AZ + 25-char comment
INSERT INTO public.statuses (id, type_statut, require_comment, min_comment_chars, require_ref_az, exigible_fields)
VALUES ('st-drafted', 'Drafted', true, 25, true, '["Comment (Min 25 chars)", "Ref AZ"]'::jsonb)
ON CONFLICT (type_statut) DO UPDATE
SET require_comment = true,
    min_comment_chars = GREATEST(public.statuses.min_comment_chars, 25),
    require_ref_az = true,
    exigible_fields = CASE
      WHEN jsonb_array_length(public.statuses.exigible_fields) = 0
      THEN '["Comment (Min 25 chars)", "Ref AZ"]'::jsonb
      ELSE public.statuses.exigible_fields
    END;

-- -----------------------------------------------------------------------------
-- 3. Unify Scenario Matrix & Field Rules (`scenario_matrix_rules` + `field_schemas`)
-- -----------------------------------------------------------------------------
-- Allow 'Draft' scope alongside 'Query', 'Request', 'Both'
DO $$
DECLARE
  v_con text;
BEGIN
  FOR v_con IN
    SELECT c.conname
    FROM pg_constraint c
    JOIN pg_class t ON c.conrelid = t.oid
    JOIN pg_namespace n ON t.relnamespace = n.oid
    WHERE n.nspname = 'public'
      AND t.relname = 'scenario_matrix_rules'
      AND c.contype = 'c'
      AND pg_get_constraintdef(c.oid) ILIKE '%applies_to%'
  LOOP
    EXECUTE format('ALTER TABLE public.scenario_matrix_rules DROP CONSTRAINT IF EXISTS %I;', v_con);
  END LOOP;
END $$;

ALTER TABLE public.scenario_matrix_rules
  DROP CONSTRAINT IF EXISTS scenario_matrix_rules_applies_to_check;

ALTER TABLE public.scenario_matrix_rules
  ADD CONSTRAINT scenario_matrix_rules_applies_to_check
  CHECK (applies_to IN ('Query', 'Request', 'Draft', 'Both'));

ALTER TABLE public.scenario_matrix_rules
  ADD COLUMN IF NOT EXISTS concern text NOT NULL DEFAULT '',
  ADD COLUMN IF NOT EXISTS field_metadata jsonb NOT NULL DEFAULT '{}'::jsonb,
  ADD COLUMN IF NOT EXISTS visible_to text NOT NULL DEFAULT 'All Users';

-- Replace old UNIQUE(type_query, applies_to) with UNIQUE(concern, type_query, applies_to)
ALTER TABLE public.scenario_matrix_rules
  DROP CONSTRAINT IF EXISTS scenario_matrix_rules_type_query_applies_to_key;

CREATE UNIQUE INDEX IF NOT EXISTS idx_scenario_matrix_concern_type_scope
  ON public.scenario_matrix_rules (lower(concern), lower(type_query), applies_to);

-- Allow 'PDF / File' type inside `field_schemas`
DO $$
DECLARE
  v_con text;
BEGIN
  FOR v_con IN
    SELECT c.conname
    FROM pg_constraint c
    JOIN pg_class t ON c.conrelid = t.oid
    JOIN pg_namespace n ON t.relnamespace = n.oid
    WHERE n.nspname = 'public'
      AND t.relname = 'field_schemas'
      AND c.contype = 'c'
      AND pg_get_constraintdef(c.oid) ILIKE '%data_type%'
  LOOP
    EXECUTE format('ALTER TABLE public.field_schemas DROP CONSTRAINT IF EXISTS %I;', v_con);
  END LOOP;
END $$;

ALTER TABLE public.field_schemas
  ADD CONSTRAINT field_schemas_data_type_check
  CHECK (data_type IN ('Text', 'Chart / Lookup', 'Date', 'Number / Amount', 'PDF / File'));

-- -----------------------------------------------------------------------------
-- 4. Ensure 'Invoice' Concern exists safely in `query_types` if missing
-- -----------------------------------------------------------------------------
INSERT INTO public.query_types (id, concern, type_query)
SELECT 'qt-inv-default', 'Invoice', 'Invoice Identification & Verification'
WHERE NOT EXISTS (
  SELECT 1 FROM public.query_types WHERE lower(btrim(concern)) = 'invoice'
)
ON CONFLICT (concern, type_query) DO NOTHING;

-- -----------------------------------------------------------------------------
-- 5. Safeguard `reports_500` Screen Restriction & Admin Delete Verification
-- -----------------------------------------------------------------------------
-- Remove `reports_500` from non-admin `user_profiles.permissions` so Admin-only enforcement
-- holds at both profile data and UI levels.
UPDATE public.user_profiles
   SET permissions = array_remove(permissions, 'reports_500')
 WHERE role <> 'admin'
   AND 'reports_500' = ANY(permissions);

COMMIT;
