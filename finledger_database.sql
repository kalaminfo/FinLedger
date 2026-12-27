-- =============================================================================
-- FinLedger – Query & Invoice Suite : Supabase PostgreSQL Setup Script
-- =============================================================================
-- Purpose:
--   Idempotent, non-destructive database, RLS security, and Storage setup for
--   connecting the existing FinLedger application to an existing Supabase project
--   shared across up to 9 authorized user accounts.
--
-- Safety Guarantees:
--   - Uses CREATE EXTENSION / CREATE TABLE / CREATE INDEX IF NOT EXISTS.
--   - Uses CREATE OR REPLACE FUNCTION and DROP TRIGGER/POLICY IF EXISTS before
--     re-creating triggers and policies.
--   - Never drops tables, truncates data, or deletes existing rows.
--   - Stores ZERO passwords, salts, hashes, or API keys in any table.
--   - Blocks all anonymous (anon) and unauthorized authenticated access via RLS.
-- =============================================================================

BEGIN;

-- -----------------------------------------------------------------------------
-- 0. Required Extensions
-- -----------------------------------------------------------------------------
CREATE EXTENSION IF NOT EXISTS pgcrypto;

-- -----------------------------------------------------------------------------
-- 1. Shared Timestamp Trigger Function
-- -----------------------------------------------------------------------------
CREATE OR REPLACE FUNCTION public.set_updated_at()
RETURNS trigger
LANGUAGE plpgsql
AS $$
BEGIN
  NEW.updated_at := now();
  RETURN NEW;
END;
$$;

-- -----------------------------------------------------------------------------
-- 2. User Profiles (Linked 1:1 to Supabase Auth, Maximum 9 Authorized Users)
-- -----------------------------------------------------------------------------
-- Replaces client-side `finledger_standalone_users_v2` localStorage records.
-- Passwords are NEVER stored here; authentication is handled exclusively by
-- Supabase Auth (`auth.users`).
CREATE TABLE IF NOT EXISTS public.user_profiles (
  id uuid PRIMARY KEY REFERENCES auth.users(id) ON DELETE CASCADE,
  username text NOT NULL UNIQUE,
  display_name text NOT NULL,
  email text NOT NULL UNIQUE,
  role text NOT NULL DEFAULT 'operator'
    CHECK (role IN ('admin', 'manager', 'operator', 'viewer')),
  -- Granular screen access (30 FinLedger screens)
  permissions text[] NOT NULL DEFAULT ARRAY['dashboard']::text[],
  -- Granular view/export permissions (7 FinLedger view flags)
  view_permissions text[] NOT NULL DEFAULT ARRAY[
    'ticket_cards', 'table_grid', 'seven_views', 'pdf_split'
  ]::text[],
  -- Synced UI state (replaces `finledger_standalone_ui_v2` & `finledger_dashboard_appearance_v1`)
  ui_preferences jsonb NOT NULL DEFAULT '{}'::jsonb,
  active boolean NOT NULL DEFAULT true,
  created_at timestamptz NOT NULL DEFAULT now(),
  updated_at timestamptz NOT NULL DEFAULT now()
);

COMMENT ON TABLE public.user_profiles IS
  'Authorized FinLedger user profiles linked 1:1 to auth.users (capped at 9 accounts; no password fields).';

CREATE INDEX IF NOT EXISTS idx_user_profiles_role ON public.user_profiles (role);
CREATE INDEX IF NOT EXISTS idx_user_profiles_active ON public.user_profiles (active);

DROP TRIGGER IF EXISTS trg_user_profiles_updated_at ON public.user_profiles;
CREATE TRIGGER trg_user_profiles_updated_at
  BEFORE UPDATE ON public.user_profiles
  FOR EACH ROW EXECUTE FUNCTION public.set_updated_at();

-- Enforce strict hard limit of 9 authorized users in `public.user_profiles`
CREATE OR REPLACE FUNCTION public.enforce_max_9_user_profiles()
RETURNS trigger
LANGUAGE plpgsql
AS $$
DECLARE
  v_count integer;
BEGIN
  SELECT count(*) INTO v_count FROM public.user_profiles;
  IF v_count >= 9 THEN
    RAISE EXCEPTION 'FinLedger license limit reached: maximum 9 authorized user profiles allowed.';
  END IF;
  RETURN NEW;
END;
$$;

DROP TRIGGER IF EXISTS trg_enforce_max_9_users ON public.user_profiles;
CREATE TRIGGER trg_enforce_max_9_users
  BEFORE INSERT ON public.user_profiles
  FOR EACH ROW EXECUTE FUNCTION public.enforce_max_9_user_profiles();

-- -----------------------------------------------------------------------------
-- 3. Authorization Helper Functions (SECURITY DEFINER for Safe RLS Evaluation)
-- -----------------------------------------------------------------------------
CREATE OR REPLACE FUNCTION public.is_authorized_user()
RETURNS boolean
LANGUAGE sql
STABLE
SECURITY DEFINER
SET search_path = public
AS $$
  SELECT EXISTS (
    SELECT 1
    FROM public.user_profiles up
    WHERE up.id = auth.uid()
      AND up.active = true
  );
$$;

CREATE OR REPLACE FUNCTION public.is_admin_user()
RETURNS boolean
LANGUAGE sql
STABLE
SECURITY DEFINER
SET search_path = public
AS $$
  SELECT EXISTS (
    SELECT 1
    FROM public.user_profiles up
    WHERE up.id = auth.uid()
      AND up.active = true
      AND up.role = 'admin'
  );
$$;

REVOKE ALL ON FUNCTION public.is_authorized_user() FROM PUBLIC;
GRANT EXECUTE ON FUNCTION public.is_authorized_user() TO authenticated;

REVOKE ALL ON FUNCTION public.is_admin_user() FROM PUBLIC;
GRANT EXECUTE ON FUNCTION public.is_admin_user() TO authenticated;

-- Prevent non-admin users from escalating their own role, permissions, or active flag
CREATE OR REPLACE FUNCTION public.protect_user_profile_privileges()
RETURNS trigger
LANGUAGE plpgsql
AS $$
BEGIN
  IF auth.uid() IS NOT NULL AND NOT public.is_admin_user() THEN
    IF NEW.role IS DISTINCT FROM OLD.role
       OR NEW.permissions IS DISTINCT FROM OLD.permissions
       OR NEW.view_permissions IS DISTINCT FROM OLD.view_permissions
       OR NEW.active IS DISTINCT FROM OLD.active
       OR NEW.username IS DISTINCT FROM OLD.username
       OR NEW.email IS DISTINCT FROM OLD.email THEN
      RAISE EXCEPTION 'Only FinLedger administrators may change role, permissions, username, email, or active status.';
    END IF;
  END IF;
  RETURN NEW;
END;
$$;

DROP TRIGGER IF EXISTS trg_protect_user_profile_privileges ON public.user_profiles;
CREATE TRIGGER trg_protect_user_profile_privileges
  BEFORE UPDATE ON public.user_profiles
  FOR EACH ROW EXECUTE FUNCTION public.protect_user_profile_privileges();

-- -----------------------------------------------------------------------------
-- 4. Application Settings & SQL Server Connector Metadata
-- -----------------------------------------------------------------------------
-- Singleton workspace configuration (SLA thresholds, behavior, branding, sequence counters)
CREATE TABLE IF NOT EXISTS public.app_settings (
  id integer PRIMARY KEY DEFAULT 1 CHECK (id = 1),
  -- SlaSettings
  query_warning_days integer NOT NULL DEFAULT 5 CHECK (query_warning_days >= 1),
  query_critical_days integer NOT NULL DEFAULT 10 CHECK (query_critical_days >= query_warning_days),
  draft_warning_days integer NOT NULL DEFAULT 3 CHECK (draft_warning_days >= 1),
  draft_critical_days integer NOT NULL DEFAULT 7 CHECK (draft_critical_days >= draft_warning_days),
  -- AppBehaviorSettings
  new_item_position text NOT NULL DEFAULT 'start'
    CHECK (new_item_position IN ('start', 'end')),
  post_add_target_screen text NOT NULL DEFAULT 'stay'
    CHECK (post_add_target_screen IN ('stay', 'dashboard', 'query_followup', 'draft', 'request_followup')),
  -- BrandConfig
  brand_group_name text NOT NULL DEFAULT 'FinLedger Corporate Group',
  brand_group_logo_url text NOT NULL DEFAULT '',
  brand_company_name text NOT NULL DEFAULT 'FinLedger',
  brand_tagline text NOT NULL DEFAULT 'Query & Invoice Suite',
  brand_logo_url text NOT NULL DEFAULT '',
  brand_air_image_url text NOT NULL DEFAULT '',
  brand_maritime_image_url text NOT NULL DEFAULT '',
  brand_terre_image_url text NOT NULL DEFAULT '',
  -- Multi-device sequence counters for QR... / REQ... numbering
  query_seq_counter bigint NOT NULL DEFAULT 1 CHECK (query_seq_counter >= 1),
  request_seq_counter bigint NOT NULL DEFAULT 1 CHECK (request_seq_counter >= 1),
  active_snapshot_id text NOT NULL DEFAULT '',
  updated_by_user_id uuid REFERENCES auth.users(id) ON DELETE SET NULL,
  created_at timestamptz NOT NULL DEFAULT now(),
  updated_at timestamptz NOT NULL DEFAULT now()
);

COMMENT ON TABLE public.app_settings IS
  'Singleton FinLedger SLA thresholds, add/navigation behavior, corporate branding, and ticket sequence counters.';

DROP TRIGGER IF EXISTS trg_app_settings_updated_at ON public.app_settings;
CREATE TRIGGER trg_app_settings_updated_at
  BEFORE UPDATE ON public.app_settings
  FOR EACH ROW EXECUTE FUNCTION public.set_updated_at();

-- Ensure the singleton configuration row exists without overwriting existing values
INSERT INTO public.app_settings (id) VALUES (1) ON CONFLICT (id) DO NOTHING;

-- Atomic sequence allocator RPC for collision-free QR/REQ numbers across all 9 users
CREATE OR REPLACE FUNCTION public.allocate_ticket_number(p_kind text)
RETURNS text
LANGUAGE plpgsql
SECURITY DEFINER
SET search_path = public
AS $$
DECLARE
  v_seq bigint;
  v_prefix text;
  v_stamp text;
BEGIN
  IF NOT public.is_authorized_user() THEN
    RAISE EXCEPTION 'Unauthorized';
  END IF;

  IF p_kind NOT IN ('query', 'request') THEN
    RAISE EXCEPTION 'Invalid ticket kind: %. Must be query or request.', p_kind;
  END IF;

  v_stamp := to_char(now() AT TIME ZONE 'UTC', 'YYYYMMDDHH24');

  IF p_kind = 'query' THEN
    UPDATE public.app_settings
       SET query_seq_counter = query_seq_counter + 1
     WHERE id = 1
    RETURNING query_seq_counter - 1 INTO v_seq;
    v_prefix := 'QR';
  ELSE
    UPDATE public.app_settings
       SET request_seq_counter = request_seq_counter + 1
     WHERE id = 1
    RETURNING request_seq_counter - 1 INTO v_seq;
    v_prefix := 'REQ';
  END IF;

  RETURN v_prefix || v_stamp || lpad(v_seq::text, 5, '0');
END;
$$;

REVOKE ALL ON FUNCTION public.allocate_ticket_number(text) FROM PUBLIC;
GRANT EXECUTE ON FUNCTION public.allocate_ticket_number(text) TO authenticated;

-- Non-secret DetailSQL connector configuration (NO password column)
CREATE TABLE IF NOT EXISTS public.detail_sql_config (
  id integer PRIMARY KEY DEFAULT 1 CHECK (id = 1),
  username text NOT NULL DEFAULT '',
  password_set boolean NOT NULL DEFAULT false,
  db_name text NOT NULL DEFAULT '',
  server_name text NOT NULL DEFAULT '',
  driver text NOT NULL DEFAULT 'ODBC Driver 17 for SQL Server',
  last_extract_at timestamptz,
  last_extract_summary jsonb,
  updated_by_user_id uuid REFERENCES auth.users(id) ON DELETE SET NULL,
  created_at timestamptz NOT NULL DEFAULT now(),
  updated_at timestamptz NOT NULL DEFAULT now()
);

COMMENT ON TABLE public.detail_sql_config IS
  'SQL Server connection metadata (DetailSQL). Credentials/passwords are never stored in client-accessible tables.';

DROP TRIGGER IF EXISTS trg_detail_sql_config_updated_at ON public.detail_sql_config;
CREATE TRIGGER trg_detail_sql_config_updated_at
  BEFORE UPDATE ON public.detail_sql_config
  FOR EACH ROW EXECUTE FUNCTION public.set_updated_at();

INSERT INTO public.detail_sql_config (id) VALUES (1) ON CONFLICT (id) DO NOTHING;

-- -----------------------------------------------------------------------------
-- 5. Master Data Directories (7 Tables)
-- -----------------------------------------------------------------------------
-- 5.1 Companies (`tblCompanies`)
CREATE TABLE IF NOT EXISTS public.companies (
  id text PRIMARY KEY DEFAULT gen_random_uuid()::text,
  company text NOT NULL UNIQUE,
  code_azyra text NOT NULL DEFAULT '',
  created_at timestamptz NOT NULL DEFAULT now(),
  updated_at timestamptz NOT NULL DEFAULT now()
);

COMMENT ON TABLE public.companies IS 'Legal/operating company codes (`tblCompanies`).';
DROP TRIGGER IF EXISTS trg_companies_updated_at ON public.companies;
CREATE TRIGGER trg_companies_updated_at
  BEFORE UPDATE ON public.companies
  FOR EACH ROW EXECUTE FUNCTION public.set_updated_at();

-- 5.2 Teams (`tblTeams`)
CREATE TABLE IF NOT EXISTS public.teams (
  id text PRIMARY KEY DEFAULT gen_random_uuid()::text,
  company text NOT NULL DEFAULT '',
  company_id text REFERENCES public.companies(id) ON DELETE SET NULL,
  code_azyra text NOT NULL,
  created_at timestamptz NOT NULL DEFAULT now(),
  updated_at timestamptz NOT NULL DEFAULT now(),
  UNIQUE (company, code_azyra)
);

COMMENT ON TABLE public.teams IS 'Accounts Payable / operations teams (`tblTeams`).';
CREATE INDEX IF NOT EXISTS idx_teams_company_id ON public.teams (company_id);
DROP TRIGGER IF EXISTS trg_teams_updated_at ON public.teams;
CREATE TRIGGER trg_teams_updated_at
  BEFORE UPDATE ON public.teams
  FOR EACH ROW EXECUTE FUNCTION public.set_updated_at();

-- 5.3 Suppliers (`tblSuppliers`)
CREATE TABLE IF NOT EXISTS public.suppliers (
  id text PRIMARY KEY DEFAULT gen_random_uuid()::text,
  company text NOT NULL DEFAULT '',
  company_id text REFERENCES public.companies(id) ON DELETE SET NULL,
  supplier_name text NOT NULL,
  email text NOT NULL DEFAULT '',
  code_azyra text NOT NULL DEFAULT '',
  created_at timestamptz NOT NULL DEFAULT now(),
  updated_at timestamptz NOT NULL DEFAULT now()
);

COMMENT ON TABLE public.suppliers IS 'Approved vendor/carrier directory (`tblSuppliers`).';
CREATE INDEX IF NOT EXISTS idx_suppliers_name ON public.suppliers (supplier_name);
CREATE INDEX IF NOT EXISTS idx_suppliers_company_id ON public.suppliers (company_id);
DROP TRIGGER IF EXISTS trg_suppliers_updated_at ON public.suppliers;
CREATE TRIGGER trg_suppliers_updated_at
  BEFORE UPDATE ON public.suppliers
  FOR EACH ROW EXECUTE FUNCTION public.set_updated_at();

-- 5.4 Responsible Owners (`tblResponsible`)
CREATE TABLE IF NOT EXISTS public.responsible (
  id text PRIMARY KEY DEFAULT gen_random_uuid()::text,
  team text NOT NULL DEFAULT '',
  team_id text REFERENCES public.teams(id) ON DELETE SET NULL,
  responsible text NOT NULL,
  email text NOT NULL DEFAULT '',
  created_at timestamptz NOT NULL DEFAULT now(),
  updated_at timestamptz NOT NULL DEFAULT now()
);

COMMENT ON TABLE public.responsible IS 'Assigned AP / Finance owners (`tblResponsible`).';
CREATE INDEX IF NOT EXISTS idx_responsible_team_id ON public.responsible (team_id);
CREATE INDEX IF NOT EXISTS idx_responsible_name ON public.responsible (responsible);
DROP TRIGGER IF EXISTS trg_responsible_updated_at ON public.responsible;
CREATE TRIGGER trg_responsible_updated_at
  BEFORE UPDATE ON public.responsible
  FOR EACH ROW EXECUTE FUNCTION public.set_updated_at();

-- 5.5 Charge Types (`tblChargeTypes`)
CREATE TABLE IF NOT EXISTS public.charge_types (
  id text PRIMARY KEY DEFAULT gen_random_uuid()::text,
  type_charge text NOT NULL UNIQUE,
  type_disperancy text NOT NULL DEFAULT '',
  created_at timestamptz NOT NULL DEFAULT now(),
  updated_at timestamptz NOT NULL DEFAULT now()
);

COMMENT ON TABLE public.charge_types IS 'Freight/invoice charge and discrepancy types (`tblChargeTypes`).';
DROP TRIGGER IF EXISTS trg_charge_types_updated_at ON public.charge_types;
CREATE TRIGGER trg_charge_types_updated_at
  BEFORE UPDATE ON public.charge_types
  FOR EACH ROW EXECUTE FUNCTION public.set_updated_at();

-- 5.6 Query Types (`tblQueryTypes`)
CREATE TABLE IF NOT EXISTS public.query_types (
  id text PRIMARY KEY DEFAULT gen_random_uuid()::text,
  concern text NOT NULL DEFAULT '',
  type_query text NOT NULL,
  created_at timestamptz NOT NULL DEFAULT now(),
  updated_at timestamptz NOT NULL DEFAULT now(),
  UNIQUE (concern, type_query)
);

COMMENT ON TABLE public.query_types IS 'Categorized query & request reason types (`tblQueryTypes`).';
DROP TRIGGER IF EXISTS trg_query_types_updated_at ON public.query_types;
CREATE TRIGGER trg_query_types_updated_at
  BEFORE UPDATE ON public.query_types
  FOR EACH ROW EXECUTE FUNCTION public.set_updated_at();

-- 5.7 Statuses (`tblStatuts`)
CREATE TABLE IF NOT EXISTS public.statuses (
  id text PRIMARY KEY DEFAULT gen_random_uuid()::text,
  type_statut text NOT NULL UNIQUE,
  created_at timestamptz NOT NULL DEFAULT now(),
  updated_at timestamptz NOT NULL DEFAULT now()
);

COMMENT ON TABLE public.statuses IS 'Workflow statuses shared by Drafts, Queries, Requests, and Identification (`tblStatuts`).';
DROP TRIGGER IF EXISTS trg_statuses_updated_at ON public.statuses;
CREATE TRIGGER trg_statuses_updated_at
  BEFORE UPDATE ON public.statuses
  FOR EACH ROW EXECUTE FUNCTION public.set_updated_at();

-- -----------------------------------------------------------------------------
-- 6. PDF Document Metadata Registry (Replaces `FinLedgerOfflinePDFs` IndexedDB)
-- -----------------------------------------------------------------------------
CREATE TABLE IF NOT EXISTS public.pdf_documents (
  id text PRIMARY KEY DEFAULT gen_random_uuid()::text,
  storage_bucket text NOT NULL DEFAULT 'finledger-pdfs',
  storage_path text NOT NULL UNIQUE,
  original_filename text NOT NULL,
  standardized_filename text NOT NULL DEFAULT '',
  mime_type text NOT NULL DEFAULT 'application/pdf'
    CHECK (mime_type = 'application/pdf'),
  byte_size bigint NOT NULL DEFAULT 0
    CHECK (byte_size >= 0 AND byte_size <= 20971520),
  record_kind text NOT NULL DEFAULT 'other'
    CHECK (record_kind IN ('draft', 'query', 'request', 'other')),
  uploaded_by_user_id uuid REFERENCES auth.users(id) ON DELETE SET NULL,
  created_at timestamptz NOT NULL DEFAULT now(),
  updated_at timestamptz NOT NULL DEFAULT now()
);

COMMENT ON TABLE public.pdf_documents IS
  'Tracks PDF attachments stored in private Supabase Storage bucket `finledger-pdfs`, replacing browser IndexedDB.';

CREATE INDEX IF NOT EXISTS idx_pdf_documents_record_kind ON public.pdf_documents (record_kind);
CREATE INDEX IF NOT EXISTS idx_pdf_documents_uploaded_by ON public.pdf_documents (uploaded_by_user_id);

DROP TRIGGER IF EXISTS trg_pdf_documents_updated_at ON public.pdf_documents;
CREATE TRIGGER trg_pdf_documents_updated_at
  BEFORE UPDATE ON public.pdf_documents
  FOR EACH ROW EXECUTE FUNCTION public.set_updated_at();

-- -----------------------------------------------------------------------------
-- 7. Core Transactional Modules: Drafts, Queries, Requests & Lifecycle History
-- -----------------------------------------------------------------------------
-- 7.1 Draft Invoices (`tblDraft`)
CREATE TABLE IF NOT EXISTS public.drafts (
  id text PRIMARY KEY DEFAULT gen_random_uuid()::text,
  company text NOT NULL DEFAULT '',
  company_id text REFERENCES public.companies(id) ON DELETE SET NULL,
  supplier text NOT NULL DEFAULT '',
  supplier_id text REFERENCES public.suppliers(id) ON DELETE SET NULL,
  invoice_credit_no text NOT NULL DEFAULT '',
  ref_az text NOT NULL DEFAULT '',
  direct_link text NOT NULL DEFAULT '',
  pdf_id text REFERENCES public.pdf_documents(id) ON DELETE SET NULL,
  pdf_file_name text NOT NULL DEFAULT '',
  amount numeric(14, 2) NOT NULL DEFAULT 0,
  job_number text NOT NULL DEFAULT '',
  statut text NOT NULL DEFAULT 'Draft',
  comment text NOT NULL DEFAULT '',
  created_at_label text NOT NULL DEFAULT '',
  created_by text NOT NULL DEFAULT '',
  created_by_user_id uuid REFERENCES auth.users(id) ON DELETE SET NULL,
  created_at timestamptz NOT NULL DEFAULT now(),
  updated_at timestamptz NOT NULL DEFAULT now()
);

COMMENT ON TABLE public.drafts IS 'Draft Invoices & credit notes awaiting posting (`tblDraft`).';

-- Enforce uniqueness on non-empty RefAZ identifiers while permitting blank entries
CREATE UNIQUE INDEX IF NOT EXISTS idx_drafts_ref_az_unique
  ON public.drafts (ref_az)
  WHERE btrim(ref_az) <> '';
CREATE INDEX IF NOT EXISTS idx_drafts_company ON public.drafts (company);
CREATE INDEX IF NOT EXISTS idx_drafts_supplier ON public.drafts (supplier);
CREATE INDEX IF NOT EXISTS idx_drafts_statut ON public.drafts (statut);
CREATE INDEX IF NOT EXISTS idx_drafts_invoice_no ON public.drafts (invoice_credit_no);
CREATE INDEX IF NOT EXISTS idx_drafts_pdf_id ON public.drafts (pdf_id);
CREATE INDEX IF NOT EXISTS idx_drafts_created_at ON public.drafts (created_at DESC);

DROP TRIGGER IF EXISTS trg_drafts_updated_at ON public.drafts;
CREATE TRIGGER trg_drafts_updated_at
  BEFORE UPDATE ON public.drafts
  FOR EACH ROW EXECUTE FUNCTION public.set_updated_at();

-- 7.2 Supplier Invoice Queries (`tblQueryFollowUp`)
CREATE TABLE IF NOT EXISTS public.queries (
  id text PRIMARY KEY DEFAULT gen_random_uuid()::text,
  id_query text NOT NULL UNIQUE,
  date_hour_query text NOT NULL DEFAULT '',
  company text NOT NULL DEFAULT '',
  company_id text REFERENCES public.companies(id) ON DELETE SET NULL,
  supplier text NOT NULL DEFAULT '',
  supplier_id text REFERENCES public.suppliers(id) ON DELETE SET NULL,
  team text NOT NULL DEFAULT '',
  team_id text REFERENCES public.teams(id) ON DELETE SET NULL,
  responsable text NOT NULL DEFAULT '',
  responsible_id text REFERENCES public.responsible(id) ON DELETE SET NULL,
  number_invoices_query integer NOT NULL DEFAULT 1 CHECK (number_invoices_query >= 0),
  browse_link_pdf text NOT NULL DEFAULT '',
  pdf_id text REFERENCES public.pdf_documents(id) ON DELETE SET NULL,
  pdf_file_name text NOT NULL DEFAULT '',
  n_invoice text NOT NULL DEFAULT '',
  date_invoice text NOT NULL DEFAULT '',
  amount numeric(14, 2) NOT NULL DEFAULT 0,
  type_query text NOT NULL DEFAULT '',
  job_number text NOT NULL DEFAULT '',
  type_charge text NOT NULL DEFAULT '',
  difference_amount numeric(14, 2) NOT NULL DEFAULT 0,
  comment text NOT NULL DEFAULT '',
  statut text NOT NULL DEFAULT 'Open',
  created_by text NOT NULL DEFAULT '',
  created_by_user_id uuid REFERENCES auth.users(id) ON DELETE SET NULL,
  created_at timestamptz NOT NULL DEFAULT now(),
  updated_at timestamptz NOT NULL DEFAULT now()
);

COMMENT ON TABLE public.queries IS 'Invoice discrepancy query lines (`tblQueryFollowUp`).';

CREATE INDEX IF NOT EXISTS idx_queries_company ON public.queries (company);
CREATE INDEX IF NOT EXISTS idx_queries_supplier ON public.queries (supplier);
CREATE INDEX IF NOT EXISTS idx_queries_statut ON public.queries (statut);
CREATE INDEX IF NOT EXISTS idx_queries_type_query ON public.queries (type_query);
CREATE INDEX IF NOT EXISTS idx_queries_n_invoice ON public.queries (n_invoice);
CREATE INDEX IF NOT EXISTS idx_queries_job_number ON public.queries (job_number);
CREATE INDEX IF NOT EXISTS idx_queries_pdf_id ON public.queries (pdf_id);
CREATE INDEX IF NOT EXISTS idx_queries_created_at ON public.queries (created_at DESC);

DROP TRIGGER IF EXISTS trg_queries_updated_at ON public.queries;
CREATE TRIGGER trg_queries_updated_at
  BEFORE UPDATE ON public.queries
  FOR EACH ROW EXECUTE FUNCTION public.set_updated_at();

-- 7.3 Internal & Operational Requests (`tblRequests`)
CREATE TABLE IF NOT EXISTS public.requests (
  id text PRIMARY KEY DEFAULT gen_random_uuid()::text,
  id_request text NOT NULL UNIQUE,
  date_hour_request text NOT NULL DEFAULT '',
  company text NOT NULL DEFAULT '',
  company_id text REFERENCES public.companies(id) ON DELETE SET NULL,
  supplier text NOT NULL DEFAULT '',
  supplier_id text REFERENCES public.suppliers(id) ON DELETE SET NULL,
  team text NOT NULL DEFAULT '',
  team_id text REFERENCES public.teams(id) ON DELETE SET NULL,
  responsable text NOT NULL DEFAULT '',
  responsible_id text REFERENCES public.responsible(id) ON DELETE SET NULL,
  number_documents integer NOT NULL DEFAULT 1 CHECK (number_documents >= 0),
  browse_link_pdf text NOT NULL DEFAULT '',
  pdf_id text REFERENCES public.pdf_documents(id) ON DELETE SET NULL,
  pdf_file_name text NOT NULL DEFAULT '',
  n_invoice text NOT NULL DEFAULT '',
  date_invoice text NOT NULL DEFAULT '',
  amount numeric(14, 2) NOT NULL DEFAULT 0,
  type_request text NOT NULL DEFAULT '',
  job_number text NOT NULL DEFAULT '',
  type_charge text NOT NULL DEFAULT '',
  difference_amount numeric(14, 2) NOT NULL DEFAULT 0,
  comment text NOT NULL DEFAULT '',
  statut text NOT NULL DEFAULT 'Open',
  created_by text NOT NULL DEFAULT '',
  created_by_user_id uuid REFERENCES auth.users(id) ON DELETE SET NULL,
  created_at timestamptz NOT NULL DEFAULT now(),
  updated_at timestamptz NOT NULL DEFAULT now()
);

COMMENT ON TABLE public.requests IS 'Operational/internal requests (`tblRequests`).';

CREATE INDEX IF NOT EXISTS idx_requests_company ON public.requests (company);
CREATE INDEX IF NOT EXISTS idx_requests_supplier ON public.requests (supplier);
CREATE INDEX IF NOT EXISTS idx_requests_statut ON public.requests (statut);
CREATE INDEX IF NOT EXISTS idx_requests_type_request ON public.requests (type_request);
CREATE INDEX IF NOT EXISTS idx_requests_n_invoice ON public.requests (n_invoice);
CREATE INDEX IF NOT EXISTS idx_requests_pdf_id ON public.requests (pdf_id);
CREATE INDEX IF NOT EXISTS idx_requests_created_at ON public.requests (created_at DESC);

DROP TRIGGER IF EXISTS trg_requests_updated_at ON public.requests;
CREATE TRIGGER trg_requests_updated_at
  BEFORE UPDATE ON public.requests
  FOR EACH ROW EXECUTE FUNCTION public.set_updated_at();

-- 7.4 Normalized Status Change History (`statusHistory` + Global Audit Trail / Lifecycle)
CREATE TABLE IF NOT EXISTS public.ticket_status_history (
  id text PRIMARY KEY DEFAULT gen_random_uuid()::text,
  record_kind text NOT NULL CHECK (record_kind IN ('draft', 'query', 'request')),
  draft_id text REFERENCES public.drafts(id) ON DELETE CASCADE,
  query_id text REFERENCES public.queries(id) ON DELETE CASCADE,
  request_id text REFERENCES public.requests(id) ON DELETE CASCADE,
  from_status text NOT NULL DEFAULT '',
  to_status text NOT NULL,
  changed_at text NOT NULL DEFAULT '',
  changed_at_ts timestamptz NOT NULL DEFAULT now(),
  changed_by text NOT NULL DEFAULT '',
  changed_by_user_id uuid REFERENCES auth.users(id) ON DELETE SET NULL,
  note text NOT NULL DEFAULT '',
  created_at timestamptz NOT NULL DEFAULT now(),
  CONSTRAINT chk_ticket_status_history_parent CHECK (
    (record_kind = 'draft'   AND draft_id IS NOT NULL   AND query_id IS NULL AND request_id IS NULL) OR
    (record_kind = 'query'   AND query_id IS NOT NULL   AND draft_id IS NULL AND request_id IS NULL) OR
    (record_kind = 'request' AND request_id IS NOT NULL AND draft_id IS NULL AND query_id IS NULL)
  )
);

COMMENT ON TABLE public.ticket_status_history IS
  'Timestamped status change audit trail for Drafts, Queries, and Requests (powers Paper Identification dossier & Audit Trail).';

CREATE INDEX IF NOT EXISTS idx_tsh_draft_id ON public.ticket_status_history (draft_id) WHERE draft_id IS NOT NULL;
CREATE INDEX IF NOT EXISTS idx_tsh_query_id ON public.ticket_status_history (query_id) WHERE query_id IS NOT NULL;
CREATE INDEX IF NOT EXISTS idx_tsh_request_id ON public.ticket_status_history (request_id) WHERE request_id IS NOT NULL;
CREATE INDEX IF NOT EXISTS idx_tsh_changed_at ON public.ticket_status_history (changed_at_ts DESC);

-- -----------------------------------------------------------------------------
-- 8. SQL Unposted Transactions & Dispatch Identification Modules
-- -----------------------------------------------------------------------------
-- 8.1 Unposted & SQL Staging (`Unposted` + `sqlStagingSource`)
CREATE TABLE IF NOT EXISTS public.unposted_transactions (
  id text PRIMARY KEY DEFAULT gen_random_uuid()::text,
  source_type text NOT NULL DEFAULT 'unposted'
    CHECK (source_type IN ('unposted', 'sql_staging')),
  ledger text NOT NULL DEFAULT '',
  transaction_description text NOT NULL DEFAULT '',
  their_reference text NOT NULL DEFAULT '',
  queried text NOT NULL DEFAULT '',
  name text NOT NULL DEFAULT '',
  account_number_source text NOT NULL DEFAULT '',
  created_date text NOT NULL DEFAULT '',
  txn_date text NOT NULL DEFAULT '',
  company_code text NOT NULL DEFAULT '',
  our_reference text NOT NULL DEFAULT '',
  created_at timestamptz NOT NULL DEFAULT now(),
  updated_at timestamptz NOT NULL DEFAULT now()
);

COMMENT ON TABLE public.unposted_transactions IS
  'Unposted ERP ledger rows and staged SQL extraction records (`Unposted` / `sqlStagingSource`).';

CREATE INDEX IF NOT EXISTS idx_unposted_source_type ON public.unposted_transactions (source_type);
CREATE INDEX IF NOT EXISTS idx_unposted_company_code ON public.unposted_transactions (company_code);
CREATE INDEX IF NOT EXISTS idx_unposted_our_ref ON public.unposted_transactions (our_reference);
CREATE INDEX IF NOT EXISTS idx_unposted_their_ref ON public.unposted_transactions (their_reference);

DROP TRIGGER IF EXISTS trg_unposted_transactions_updated_at ON public.unposted_transactions;
CREATE TRIGGER trg_unposted_transactions_updated_at
  BEFORE UPDATE ON public.unposted_transactions
  FOR EACH ROW EXECUTE FUNCTION public.set_updated_at();

-- 8.2 Identification IE (`IFQueryIE`)
CREATE TABLE IF NOT EXISTS public.identification_ie (
  id text PRIMARY KEY DEFAULT gen_random_uuid()::text,
  our_reference text NOT NULL DEFAULT '',
  their_reference text NOT NULL DEFAULT '',
  record_date text NOT NULL DEFAULT '',
  created_date text NOT NULL DEFAULT '',
  company_code text NOT NULL DEFAULT '',
  name text NOT NULL DEFAULT '',
  query_n text NOT NULL DEFAULT '',
  responsable text NOT NULL DEFAULT '',
  job_number text NOT NULL DEFAULT '',
  type_query text NOT NULL DEFAULT '',
  statut text NOT NULL DEFAULT '',
  push1 text NOT NULL DEFAULT '',
  push2 text NOT NULL DEFAULT '',
  push3 text NOT NULL DEFAULT '',
  linked_query_id text REFERENCES public.queries(id) ON DELETE SET NULL,
  created_at timestamptz NOT NULL DEFAULT now(),
  updated_at timestamptz NOT NULL DEFAULT now()
);

COMMENT ON TABLE public.identification_ie IS 'Identification dispatch queue for Ireland (`IFQueryIE`).';
CREATE INDEX IF NOT EXISTS idx_id_ie_our_ref ON public.identification_ie (our_reference);
CREATE INDEX IF NOT EXISTS idx_id_ie_statut ON public.identification_ie (statut);
DROP TRIGGER IF EXISTS trg_identification_ie_updated_at ON public.identification_ie;
CREATE TRIGGER trg_identification_ie_updated_at
  BEFORE UPDATE ON public.identification_ie
  FOR EACH ROW EXECUTE FUNCTION public.set_updated_at();

-- 8.3 Identification UK (`IFQueryUK`)
CREATE TABLE IF NOT EXISTS public.identification_uk (
  id text PRIMARY KEY DEFAULT gen_random_uuid()::text,
  our_reference text NOT NULL DEFAULT '',
  their_reference text NOT NULL DEFAULT '',
  record_date text NOT NULL DEFAULT '',
  created_date text NOT NULL DEFAULT '',
  company_code text NOT NULL DEFAULT '',
  name text NOT NULL DEFAULT '',
  query_n text NOT NULL DEFAULT '',
  responsable text NOT NULL DEFAULT '',
  job_number text NOT NULL DEFAULT '',
  type_query text NOT NULL DEFAULT '',
  statut text NOT NULL DEFAULT '',
  push1 text NOT NULL DEFAULT '',
  push2 text NOT NULL DEFAULT '',
  push3 text NOT NULL DEFAULT '',
  linked_query_id text REFERENCES public.queries(id) ON DELETE SET NULL,
  created_at timestamptz NOT NULL DEFAULT now(),
  updated_at timestamptz NOT NULL DEFAULT now()
);

COMMENT ON TABLE public.identification_uk IS 'Identification dispatch queue for United Kingdom (`IFQueryUK`).';
CREATE INDEX IF NOT EXISTS idx_id_uk_our_ref ON public.identification_uk (our_reference);
CREATE INDEX IF NOT EXISTS idx_id_uk_statut ON public.identification_uk (statut);
DROP TRIGGER IF EXISTS trg_identification_uk_updated_at ON public.identification_uk;
CREATE TRIGGER trg_identification_uk_updated_at
  BEFORE UPDATE ON public.identification_uk
  FOR EACH ROW EXECUTE FUNCTION public.set_updated_at();

-- 8.4 Identification EFS (`IFQueryEFS`)
CREATE TABLE IF NOT EXISTS public.identification_efs (
  id text PRIMARY KEY DEFAULT gen_random_uuid()::text,
  our_reference text NOT NULL DEFAULT '',
  their_reference text NOT NULL DEFAULT '',
  record_date text NOT NULL DEFAULT '',
  created_date text NOT NULL DEFAULT '',
  company_code text NOT NULL DEFAULT '',
  name text NOT NULL DEFAULT '',
  query_n text NOT NULL DEFAULT '',
  responsable text NOT NULL DEFAULT '',
  job_number text NOT NULL DEFAULT '',
  type_query text NOT NULL DEFAULT '',
  statut text NOT NULL DEFAULT '',
  push1 text NOT NULL DEFAULT '',
  push2 text NOT NULL DEFAULT '',
  push3 text NOT NULL DEFAULT '',
  linked_query_id text REFERENCES public.queries(id) ON DELETE SET NULL,
  created_at timestamptz NOT NULL DEFAULT now(),
  updated_at timestamptz NOT NULL DEFAULT now()
);

COMMENT ON TABLE public.identification_efs IS 'Identification dispatch queue for EFS (`IFQueryEFS`).';
CREATE INDEX IF NOT EXISTS idx_id_efs_our_ref ON public.identification_efs (our_reference);
CREATE INDEX IF NOT EXISTS idx_id_efs_statut ON public.identification_efs (statut);
DROP TRIGGER IF EXISTS trg_identification_efs_updated_at ON public.identification_efs;
CREATE TRIGGER trg_identification_efs_updated_at
  BEFORE UPDATE ON public.identification_efs
  FOR EACH ROW EXECUTE FUNCTION public.set_updated_at();

-- -----------------------------------------------------------------------------
-- 9. Enterprise Control: EDI, Decisions, Scenario Matrix, Schemas & Snapshots
-- -----------------------------------------------------------------------------
-- 9.1 EDI Transactions (`tblEDI`)
CREATE TABLE IF NOT EXISTS public.edi_transactions (
  id text PRIMARY KEY DEFAULT gen_random_uuid()::text,
  message_type text NOT NULL
    CHECK (message_type IN ('850', '855', '856', '810', '820', '846', '997', '999')),
  sender text NOT NULL DEFAULT '',
  receiver text NOT NULL DEFAULT '',
  reference text NOT NULL DEFAULT '',
  status text NOT NULL DEFAULT 'Processed'
    CHECK (status IN ('Processed', 'Acknowledged', 'Failed', 'Pending Ack')),
  ack_status text NOT NULL DEFAULT '',
  error_code text NOT NULL DEFAULT '',
  retry_count integer NOT NULL DEFAULT 0 CHECK (retry_count >= 0),
  duration_ms integer NOT NULL DEFAULT 0 CHECK (duration_ms >= 0),
  transmitted_at text NOT NULL DEFAULT '',
  amount numeric(14, 2),
  created_at timestamptz NOT NULL DEFAULT now(),
  updated_at timestamptz NOT NULL DEFAULT now()
);

COMMENT ON TABLE public.edi_transactions IS 'EDI X12/acknowledgement monitoring records (`tblEDI`).';
CREATE INDEX IF NOT EXISTS idx_edi_status ON public.edi_transactions (status);
CREATE INDEX IF NOT EXISTS idx_edi_msg_type ON public.edi_transactions (message_type);
CREATE INDEX IF NOT EXISTS idx_edi_reference ON public.edi_transactions (reference);
DROP TRIGGER IF EXISTS trg_edi_transactions_updated_at ON public.edi_transactions;
CREATE TRIGGER trg_edi_transactions_updated_at
  BEFORE UPDATE ON public.edi_transactions
  FOR EACH ROW EXECUTE FUNCTION public.set_updated_at();

-- 9.2 Executive Decisions (`tblDecisions`)
CREATE TABLE IF NOT EXISTS public.decisions (
  id text PRIMARY KEY DEFAULT gen_random_uuid()::text,
  ref text NOT NULL DEFAULT '',
  title text NOT NULL,
  problem text NOT NULL DEFAULT '',
  evidence text NOT NULL DEFAULT '',
  financial_impact text NOT NULL DEFAULT '',
  operational_impact text NOT NULL DEFAULT '',
  risk_level text NOT NULL DEFAULT 'MEDIUM'
    CHECK (risk_level IN ('CRITICAL', 'HIGH', 'MEDIUM', 'LOW')),
  options jsonb NOT NULL DEFAULT '[]'::jsonb,
  recommended_action text NOT NULL DEFAULT '',
  owner text NOT NULL DEFAULT '',
  status text NOT NULL DEFAULT 'Pending'
    CHECK (status IN ('Pending', 'Approved', 'Rejected', 'Escalated', 'Deferred', 'Info Requested')),
  deadline text NOT NULL DEFAULT '',
  updated_at_label text NOT NULL DEFAULT '',
  updated_by text NOT NULL DEFAULT '',
  decision_note text NOT NULL DEFAULT '',
  updated_by_user_id uuid REFERENCES auth.users(id) ON DELETE SET NULL,
  created_at timestamptz NOT NULL DEFAULT now(),
  updated_at timestamptz NOT NULL DEFAULT now()
);

COMMENT ON TABLE public.decisions IS 'Executive & Finance governance decisions (`tblDecisions`).';
CREATE INDEX IF NOT EXISTS idx_decisions_status ON public.decisions (status);
CREATE INDEX IF NOT EXISTS idx_decisions_risk_level ON public.decisions (risk_level);
DROP TRIGGER IF EXISTS trg_decisions_updated_at ON public.decisions;
CREATE TRIGGER trg_decisions_updated_at
  BEFORE UPDATE ON public.decisions
  FOR EACH ROW EXECUTE FUNCTION public.set_updated_at();

-- 9.3 Scenario Matrix Rules (`tblScenarioMatrix`)
CREATE TABLE IF NOT EXISTS public.scenario_matrix_rules (
  id text PRIMARY KEY DEFAULT gen_random_uuid()::text,
  type_query text NOT NULL,
  applies_to text NOT NULL DEFAULT 'Both'
    CHECK (applies_to IN ('Query', 'Request', 'Both')),
  browse_link_pdf text NOT NULL DEFAULT 'optional'
    CHECK (browse_link_pdf IN ('required', 'optional', 'hidden')),
  n_invoice text NOT NULL DEFAULT 'required'
    CHECK (n_invoice IN ('required', 'optional', 'hidden')),
  date_invoice text NOT NULL DEFAULT 'required'
    CHECK (date_invoice IN ('required', 'optional', 'hidden')),
  amount text NOT NULL DEFAULT 'required'
    CHECK (amount IN ('required', 'optional', 'hidden')),
  job_number text NOT NULL DEFAULT 'optional'
    CHECK (job_number IN ('required', 'optional', 'hidden')),
  type_charge text NOT NULL DEFAULT 'optional'
    CHECK (type_charge IN ('required', 'optional', 'hidden')),
  difference_amount text NOT NULL DEFAULT 'optional'
    CHECK (difference_amount IN ('required', 'optional', 'hidden')),
  comment text NOT NULL DEFAULT 'required'
    CHECK (comment IN ('required', 'optional', 'hidden')),
  created_at timestamptz NOT NULL DEFAULT now(),
  updated_at timestamptz NOT NULL DEFAULT now(),
  UNIQUE (type_query, applies_to)
);

COMMENT ON TABLE public.scenario_matrix_rules IS
  'Per-Type-Query field visibility & obligation rules (required/optional/hidden) for Queries and Requests.';
DROP TRIGGER IF EXISTS trg_scenario_matrix_rules_updated_at ON public.scenario_matrix_rules;
CREATE TRIGGER trg_scenario_matrix_rules_updated_at
  BEFORE UPDATE ON public.scenario_matrix_rules
  FOR EACH ROW EXECUTE FUNCTION public.set_updated_at();

-- 9.4 Field Schemas (`tblFieldSchemas`)
CREATE TABLE IF NOT EXISTS public.field_schemas (
  id text PRIMARY KEY DEFAULT gen_random_uuid()::text,
  sheet text NOT NULL,
  field_name text NOT NULL,
  data_type text NOT NULL DEFAULT 'Text'
    CHECK (data_type IN ('Text', 'Chart / Lookup', 'Date', 'Number / Amount')),
  max_digits_or_limit text NOT NULL DEFAULT '',
  exigible boolean NOT NULL DEFAULT false,
  visible_to text NOT NULL DEFAULT 'All',
  created_at timestamptz NOT NULL DEFAULT now(),
  updated_at timestamptz NOT NULL DEFAULT now(),
  UNIQUE (sheet, field_name)
);

COMMENT ON TABLE public.field_schemas IS 'Sheet/field schema governance metadata (`tblFieldSchemas`).';
DROP TRIGGER IF EXISTS trg_field_schemas_updated_at ON public.field_schemas;
CREATE TRIGGER trg_field_schemas_updated_at
  BEFORE UPDATE ON public.field_schemas
  FOR EACH ROW EXECUTE FUNCTION public.set_updated_at();

-- 9.5 Dataset Snapshots & Backups (`tblSavedSnapshots` / Documents & Snapshot Vault)
CREATE TABLE IF NOT EXISTS public.dataset_snapshots (
  id text PRIMARY KEY DEFAULT gen_random_uuid()::text,
  name text NOT NULL,
  saved_at_label text NOT NULL DEFAULT '',
  date_tag text NOT NULL DEFAULT '',
  summary text NOT NULL DEFAULT '',
  data jsonb NOT NULL DEFAULT '{}'::jsonb,
  created_by_user_id uuid REFERENCES auth.users(id) ON DELETE SET NULL,
  created_at timestamptz NOT NULL DEFAULT now(),
  updated_at timestamptz NOT NULL DEFAULT now()
);

COMMENT ON TABLE public.dataset_snapshots IS
  'Named point-in-time dataset snapshots for FinLedger Snapshot Vault & MDB/JSON restore points.';
CREATE INDEX IF NOT EXISTS idx_snapshots_date_tag ON public.dataset_snapshots (date_tag DESC);
DROP TRIGGER IF EXISTS trg_dataset_snapshots_updated_at ON public.dataset_snapshots;
CREATE TRIGGER trg_dataset_snapshots_updated_at
  BEFORE UPDATE ON public.dataset_snapshots
  FOR EACH ROW EXECUTE FUNCTION public.set_updated_at();

-- -----------------------------------------------------------------------------
-- 10. Row Level Security (RLS) Enablement & Policies
-- -----------------------------------------------------------------------------
-- Ensure RLS is enabled on EVERY FinLedger table
ALTER TABLE public.user_profiles ENABLE ROW LEVEL SECURITY;
ALTER TABLE public.app_settings ENABLE ROW LEVEL SECURITY;
ALTER TABLE public.detail_sql_config ENABLE ROW LEVEL SECURITY;
ALTER TABLE public.companies ENABLE ROW LEVEL SECURITY;
ALTER TABLE public.teams ENABLE ROW LEVEL SECURITY;
ALTER TABLE public.suppliers ENABLE ROW LEVEL SECURITY;
ALTER TABLE public.responsible ENABLE ROW LEVEL SECURITY;
ALTER TABLE public.charge_types ENABLE ROW LEVEL SECURITY;
ALTER TABLE public.query_types ENABLE ROW LEVEL SECURITY;
ALTER TABLE public.statuses ENABLE ROW LEVEL SECURITY;
ALTER TABLE public.pdf_documents ENABLE ROW LEVEL SECURITY;
ALTER TABLE public.drafts ENABLE ROW LEVEL SECURITY;
ALTER TABLE public.queries ENABLE ROW LEVEL SECURITY;
ALTER TABLE public.requests ENABLE ROW LEVEL SECURITY;
ALTER TABLE public.ticket_status_history ENABLE ROW LEVEL SECURITY;
ALTER TABLE public.unposted_transactions ENABLE ROW LEVEL SECURITY;
ALTER TABLE public.identification_ie ENABLE ROW LEVEL SECURITY;
ALTER TABLE public.identification_uk ENABLE ROW LEVEL SECURITY;
ALTER TABLE public.identification_efs ENABLE ROW LEVEL SECURITY;
ALTER TABLE public.edi_transactions ENABLE ROW LEVEL SECURITY;
ALTER TABLE public.decisions ENABLE ROW LEVEL SECURITY;
ALTER TABLE public.scenario_matrix_rules ENABLE ROW LEVEL SECURITY;
ALTER TABLE public.field_schemas ENABLE ROW LEVEL SECURITY;
ALTER TABLE public.dataset_snapshots ENABLE ROW LEVEL SECURITY;

-- 10.1 Policies for `public.user_profiles`
DROP POLICY IF EXISTS "Authorized users can view user_profiles" ON public.user_profiles;
CREATE POLICY "Authorized users can view user_profiles"
  ON public.user_profiles FOR SELECT
  TO authenticated
  USING (public.is_authorized_user());

DROP POLICY IF EXISTS "Admins can insert user_profiles" ON public.user_profiles;
CREATE POLICY "Admins can insert user_profiles"
  ON public.user_profiles FOR INSERT
  TO authenticated
  WITH CHECK (public.is_admin_user());

DROP POLICY IF EXISTS "Admins or self can update user_profiles" ON public.user_profiles;
CREATE POLICY "Admins or self can update user_profiles"
  ON public.user_profiles FOR UPDATE
  TO authenticated
  USING (
    public.is_admin_user()
    OR (auth.uid() = id AND public.is_authorized_user())
  )
  WITH CHECK (
    public.is_admin_user()
    OR (auth.uid() = id AND public.is_authorized_user())
  );

DROP POLICY IF EXISTS "Admins can delete user_profiles" ON public.user_profiles;
CREATE POLICY "Admins can delete user_profiles"
  ON public.user_profiles FOR DELETE
  TO authenticated
  USING (public.is_admin_user());

-- 10.2 Policies for Admin-Governed Configuration Tables
-- (Readable by all 9 authorized users; writable only by admins)
DO $$
DECLARE
  v_table text;
BEGIN
  FOREACH v_table IN ARRAY ARRAY[
    'app_settings',
    'detail_sql_config',
    'scenario_matrix_rules',
    'field_schemas'
  ] LOOP
    EXECUTE format('DROP POLICY IF EXISTS "Authorized users can read %1$s" ON public.%1$I;', v_table);
    EXECUTE format(
      'CREATE POLICY "Authorized users can read %1$s" ON public.%1$I FOR SELECT TO authenticated USING (public.is_authorized_user());',
      v_table
    );

    EXECUTE format('DROP POLICY IF EXISTS "Admins can insert %1$s" ON public.%1$I;', v_table);
    EXECUTE format(
      'CREATE POLICY "Admins can insert %1$s" ON public.%1$I FOR INSERT TO authenticated WITH CHECK (public.is_admin_user());',
      v_table
    );

    EXECUTE format('DROP POLICY IF EXISTS "Admins can update %1$s" ON public.%1$I;', v_table);
    EXECUTE format(
      'CREATE POLICY "Admins can update %1$s" ON public.%1$I FOR UPDATE TO authenticated USING (public.is_admin_user()) WITH CHECK (public.is_admin_user());',
      v_table
    );

    EXECUTE format('DROP POLICY IF EXISTS "Admins can delete %1$s" ON public.%1$I;', v_table);
    EXECUTE format(
      'CREATE POLICY "Admins can delete %1$s" ON public.%1$I FOR DELETE TO authenticated USING (public.is_admin_user());',
      v_table
    );
  END LOOP;
END $$;

-- Special allowance: any authorized user allocating QR/REQ IDs uses `allocate_ticket_number()`
-- (SECURITY DEFINER), so `app_settings` sequence counters remain protected against direct tampering.

-- 10.3 Policies for Shared Operational, Master Data & Vault Tables
-- (Full shared read/insert/update/delete for the 9 active authorized users; ZERO anon access)
DO $$
DECLARE
  v_table text;
BEGIN
  FOREACH v_table IN ARRAY ARRAY[
    'companies',
    'teams',
    'suppliers',
    'responsible',
    'charge_types',
    'query_types',
    'statuses',
    'pdf_documents',
    'drafts',
    'queries',
    'requests',
    'ticket_status_history',
    'unposted_transactions',
    'identification_ie',
    'identification_uk',
    'identification_efs',
    'edi_transactions',
    'decisions',
    'dataset_snapshots'
  ] LOOP
    EXECUTE format('DROP POLICY IF EXISTS "Authorized users can select %1$s" ON public.%1$I;', v_table);
    EXECUTE format(
      'CREATE POLICY "Authorized users can select %1$s" ON public.%1$I FOR SELECT TO authenticated USING (public.is_authorized_user());',
      v_table
    );

    EXECUTE format('DROP POLICY IF EXISTS "Authorized users can insert %1$s" ON public.%1$I;', v_table);
    EXECUTE format(
      'CREATE POLICY "Authorized users can insert %1$s" ON public.%1$I FOR INSERT TO authenticated WITH CHECK (public.is_authorized_user());',
      v_table
    );

    EXECUTE format('DROP POLICY IF EXISTS "Authorized users can update %1$s" ON public.%1$I;', v_table);
    EXECUTE format(
      'CREATE POLICY "Authorized users can update %1$s" ON public.%1$I FOR UPDATE TO authenticated USING (public.is_authorized_user()) WITH CHECK (public.is_authorized_user());',
      v_table
    );

    EXECUTE format('DROP POLICY IF EXISTS "Authorized users can delete %1$s" ON public.%1$I;', v_table);
    EXECUTE format(
      'CREATE POLICY "Authorized users can delete %1$s" ON public.%1$I FOR DELETE TO authenticated USING (public.is_authorized_user());',
      v_table
    );
  END LOOP;
END $$;

-- -----------------------------------------------------------------------------
-- 11. Supabase Storage Buckets & Policies (Private PDFs & Brand Assets)
-- -----------------------------------------------------------------------------
-- 11.1 Private PDFs bucket (max 20 MB, PDF only) — replaces `FinLedgerOfflinePDFs`
INSERT INTO storage.buckets (id, name, public, file_size_limit, allowed_mime_types)
VALUES (
  'finledger-pdfs',
  'finledger-pdfs',
  false,
  20971520,
  ARRAY['application/pdf']
)
ON CONFLICT (id) DO UPDATE
SET public = false,
    file_size_limit = EXCLUDED.file_size_limit,
    allowed_mime_types = EXCLUDED.allowed_mime_types;

-- 11.2 Private Corporate Brand Assets bucket (max 5 MB, images only)
INSERT INTO storage.buckets (id, name, public, file_size_limit, allowed_mime_types)
VALUES (
  'finledger-brand-assets',
  'finledger-brand-assets',
  false,
  5242880,
  ARRAY['image/png', 'image/jpeg', 'image/webp', 'image/svg+xml']
)
ON CONFLICT (id) DO UPDATE
SET public = false,
    file_size_limit = EXCLUDED.file_size_limit,
    allowed_mime_types = EXCLUDED.allowed_mime_types;

-- Storage RLS for `finledger-pdfs` (9 authorized users can read/upload/update/delete)
DROP POLICY IF EXISTS "Authorized users can read finledger-pdfs" ON storage.objects;
CREATE POLICY "Authorized users can read finledger-pdfs"
  ON storage.objects FOR SELECT
  TO authenticated
  USING (bucket_id = 'finledger-pdfs' AND public.is_authorized_user());

DROP POLICY IF EXISTS "Authorized users can upload finledger-pdfs" ON storage.objects;
CREATE POLICY "Authorized users can upload finledger-pdfs"
  ON storage.objects FOR INSERT
  TO authenticated
  WITH CHECK (bucket_id = 'finledger-pdfs' AND public.is_authorized_user());

DROP POLICY IF EXISTS "Authorized users can update finledger-pdfs" ON storage.objects;
CREATE POLICY "Authorized users can update finledger-pdfs"
  ON storage.objects FOR UPDATE
  TO authenticated
  USING (bucket_id = 'finledger-pdfs' AND public.is_authorized_user())
  WITH CHECK (bucket_id = 'finledger-pdfs' AND public.is_authorized_user());

DROP POLICY IF EXISTS "Authorized users can delete finledger-pdfs" ON storage.objects;
CREATE POLICY "Authorized users can delete finledger-pdfs"
  ON storage.objects FOR DELETE
  TO authenticated
  USING (bucket_id = 'finledger-pdfs' AND public.is_authorized_user());

-- Storage RLS for `finledger-brand-assets` (Authorized read; Admin write)
DROP POLICY IF EXISTS "Authorized users can read finledger-brand-assets" ON storage.objects;
CREATE POLICY "Authorized users can read finledger-brand-assets"
  ON storage.objects FOR SELECT
  TO authenticated
  USING (bucket_id = 'finledger-brand-assets' AND public.is_authorized_user());

DROP POLICY IF EXISTS "Admins can upload finledger-brand-assets" ON storage.objects;
CREATE POLICY "Admins can upload finledger-brand-assets"
  ON storage.objects FOR INSERT
  TO authenticated
  WITH CHECK (bucket_id = 'finledger-brand-assets' AND public.is_admin_user());

DROP POLICY IF EXISTS "Admins can update finledger-brand-assets" ON storage.objects;
CREATE POLICY "Admins can update finledger-brand-assets"
  ON storage.objects FOR UPDATE
  TO authenticated
  USING (bucket_id = 'finledger-brand-assets' AND public.is_admin_user())
  WITH CHECK (bucket_id = 'finledger-brand-assets' AND public.is_admin_user());

DROP POLICY IF EXISTS "Admins can delete finledger-brand-assets" ON storage.objects;
CREATE POLICY "Admins can delete finledger-brand-assets"
  ON storage.objects FOR DELETE
  TO authenticated
  USING (bucket_id = 'finledger-brand-assets' AND public.is_admin_user());

-- -----------------------------------------------------------------------------
-- 11.3 Idempotent Schema Extensions (Dynamic Matrix, Status Rules, Concern & RefAZ)
-- -----------------------------------------------------------------------------
ALTER TABLE public.statuses ADD COLUMN IF NOT EXISTS require_comment boolean NOT NULL DEFAULT true;
ALTER TABLE public.statuses ADD COLUMN IF NOT EXISTS min_comment_chars integer NOT NULL DEFAULT 25;
ALTER TABLE public.statuses ADD COLUMN IF NOT EXISTS require_ref_az boolean NOT NULL DEFAULT false;
ALTER TABLE public.statuses ADD COLUMN IF NOT EXISTS exigible_fields jsonb NOT NULL DEFAULT '[]'::jsonb;

ALTER TABLE public.queries ADD COLUMN IF NOT EXISTS concern text NOT NULL DEFAULT '';
ALTER TABLE public.queries ADD COLUMN IF NOT EXISTS ref_az text NOT NULL DEFAULT '';

ALTER TABLE public.requests ADD COLUMN IF NOT EXISTS concern text NOT NULL DEFAULT '';
ALTER TABLE public.requests ADD COLUMN IF NOT EXISTS ref_az text NOT NULL DEFAULT '';

ALTER TABLE public.scenario_matrix_rules ADD COLUMN IF NOT EXISTS concern text NOT NULL DEFAULT '';
ALTER TABLE public.scenario_matrix_rules ADD COLUMN IF NOT EXISTS visible_to text NOT NULL DEFAULT 'All Users';
ALTER TABLE public.scenario_matrix_rules ADD COLUMN IF NOT EXISTS field_metadata jsonb NOT NULL DEFAULT '{}'::jsonb;
ALTER TABLE public.scenario_matrix_rules DROP CONSTRAINT IF EXISTS scenario_matrix_rules_applies_to_check;
ALTER TABLE public.scenario_matrix_rules ADD CONSTRAINT scenario_matrix_rules_applies_to_check
  CHECK (applies_to IN ('Query', 'Request', 'Both', 'Draft'));

ALTER TABLE public.field_schemas DROP CONSTRAINT IF EXISTS field_schemas_data_type_check;
ALTER TABLE public.field_schemas ADD CONSTRAINT field_schemas_data_type_check
  CHECK (data_type IN ('Text', 'Chart / Lookup', 'Date', 'Number / Amount', 'PDF / File'));

COMMIT;

-- =============================================================================
-- 12. POST-SETUP: Authorize Your 9 Users (Run AFTER Creating Users in Auth UI)
-- =============================================================================
-- After creating up to 9 accounts in Supabase Dashboard -> Authentication -> Users
-- (with "Disable email signups" enabled in Authentication -> Sign In / Providers):
-- Replace the email addresses / roles below and run an INSERT like:
--
-- INSERT INTO public.user_profiles (id, username, display_name, email, role, permissions)
-- SELECT
--   au.id,
--   split_part(au.email, '@', 1),
--   initcap(split_part(au.email, '@', 1)),
--   au.email,
--   CASE WHEN au.email = 'admin@your-company.com' THEN 'admin' ELSE 'operator' END,
--   ARRAY[
--     'dashboard','draft','unposted','identification_ie','identification_uk',
--     'identification_efs','new_query','query_followup','query_search',
--     'new_request','request_followup','suppliers','companies','responsible',
--     'teams','charge_types','query_types','statuses','sql_config','finance_hub',
--     'edi_monitoring','erp_integration','workflow_diagrams','approvals_center',
--     'priorities_alerts','decision_center','reports_500','documents_vault',
--     'audit_trail','admin'
--   ]::text[]
-- FROM auth.users au
-- WHERE au.email IN (
--   'admin@your-company.com',
--   'user2@your-company.com',
--   'user3@your-company.com',
--   'user4@your-company.com',
--   'user5@your-company.com',
--   'user6@your-company.com',
--   'user7@your-company.com',
--   'user8@your-company.com',
--   'user9@your-company.com'
-- )
-- ON CONFLICT (id) DO NOTHING;
-- =============================================================================
