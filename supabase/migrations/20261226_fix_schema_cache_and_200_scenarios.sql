-- =============================================================================
-- FinLedger Consolidated Schema Cache Fix & 200 Varied Scenario Cases Migration
-- Run this ONCE in Supabase SQL Editor to resolve:
--   "Could not find the 'concern' column of 'queries' in the schema cache"
--   "Could not find the 'ref_az' column of 'queries' in the schema cache"
-- Safe & Idempotent (can be re-run without losing any data).
-- =============================================================================

-- 1. Fix QUERIES table (add all missing columns & relax team NOT NULL)
ALTER TABLE public.queries ADD COLUMN IF NOT EXISTS concern text DEFAULT '';
ALTER TABLE public.queries ADD COLUMN IF NOT EXISTS ref_az text DEFAULT '';
ALTER TABLE public.queries ADD COLUMN IF NOT EXISTS number_invoices_query integer DEFAULT 1;
ALTER TABLE public.queries ADD COLUMN IF NOT EXISTS browse_link_pdf text DEFAULT '';
ALTER TABLE public.queries ADD COLUMN IF NOT EXISTS pdf_id text;
ALTER TABLE public.queries ADD COLUMN IF NOT EXISTS pdf_file_name text DEFAULT '';
ALTER TABLE public.queries ADD COLUMN IF NOT EXISTS n_invoice text DEFAULT '';
ALTER TABLE public.queries ADD COLUMN IF NOT EXISTS date_invoice text DEFAULT '';
ALTER TABLE public.queries ADD COLUMN IF NOT EXISTS amount numeric(18,2) DEFAULT 0;
ALTER TABLE public.queries ADD COLUMN IF NOT EXISTS type_query text DEFAULT '';
ALTER TABLE public.queries ADD COLUMN IF NOT EXISTS job_number text DEFAULT '';
ALTER TABLE public.queries ADD COLUMN IF NOT EXISTS type_charge text DEFAULT '';
ALTER TABLE public.queries ADD COLUMN IF NOT EXISTS difference_amount numeric(18,2) DEFAULT 0;
ALTER TABLE public.queries ADD COLUMN IF NOT EXISTS comment text DEFAULT '';
ALTER TABLE public.queries ADD COLUMN IF NOT EXISTS statut text DEFAULT 'New';
ALTER TABLE public.queries ADD COLUMN IF NOT EXISTS team text DEFAULT '';
ALTER TABLE public.queries ADD COLUMN IF NOT EXISTS responsable text DEFAULT '';
ALTER TABLE public.queries ADD COLUMN IF NOT EXISTS created_by text DEFAULT '';
ALTER TABLE public.queries ADD COLUMN IF NOT EXISTS updated_at timestamptz DEFAULT now();
ALTER TABLE public.queries ALTER COLUMN team DROP NOT NULL;

-- 2. Fix REQUESTS table
ALTER TABLE public.requests ADD COLUMN IF NOT EXISTS concern text DEFAULT '';
ALTER TABLE public.requests ADD COLUMN IF NOT EXISTS ref_az text DEFAULT '';
ALTER TABLE public.requests ADD COLUMN IF NOT EXISTS number_documents integer DEFAULT 1;
ALTER TABLE public.requests ADD COLUMN IF NOT EXISTS browse_link_pdf text DEFAULT '';
ALTER TABLE public.requests ADD COLUMN IF NOT EXISTS pdf_id text;
ALTER TABLE public.requests ADD COLUMN IF NOT EXISTS pdf_file_name text DEFAULT '';
ALTER TABLE public.requests ADD COLUMN IF NOT EXISTS n_invoice text DEFAULT '';
ALTER TABLE public.requests ADD COLUMN IF NOT EXISTS date_invoice text DEFAULT '';
ALTER TABLE public.requests ADD COLUMN IF NOT EXISTS amount numeric(18,2) DEFAULT 0;
ALTER TABLE public.requests ADD COLUMN IF NOT EXISTS type_request text DEFAULT '';
ALTER TABLE public.requests ADD COLUMN IF NOT EXISTS job_number text DEFAULT '';
ALTER TABLE public.requests ADD COLUMN IF NOT EXISTS type_charge text DEFAULT '';
ALTER TABLE public.requests ADD COLUMN IF NOT EXISTS difference_amount numeric(18,2) DEFAULT 0;
ALTER TABLE public.requests ADD COLUMN IF NOT EXISTS comment text DEFAULT '';
ALTER TABLE public.requests ADD COLUMN IF NOT EXISTS statut text DEFAULT 'New';
ALTER TABLE public.requests ADD COLUMN IF NOT EXISTS team text DEFAULT '';
ALTER TABLE public.requests ADD COLUMN IF NOT EXISTS responsable text DEFAULT '';
ALTER TABLE public.requests ADD COLUMN IF NOT EXISTS created_by text DEFAULT '';
ALTER TABLE public.requests ADD COLUMN IF NOT EXISTS updated_at timestamptz DEFAULT now();
ALTER TABLE public.requests ALTER COLUMN team DROP NOT NULL;

-- 3. Fix DRAFTS table
ALTER TABLE public.drafts ADD COLUMN IF NOT EXISTS ref_az text DEFAULT '';
ALTER TABLE public.drafts ADD COLUMN IF NOT EXISTS invoice_credit_no text DEFAULT '';
ALTER TABLE public.drafts ADD COLUMN IF NOT EXISTS direct_link text DEFAULT '';
ALTER TABLE public.drafts ADD COLUMN IF NOT EXISTS pdf_id text;
ALTER TABLE public.drafts ADD COLUMN IF NOT EXISTS pdf_file_name text DEFAULT '';
ALTER TABLE public.drafts ADD COLUMN IF NOT EXISTS amount numeric(18,2);
ALTER TABLE public.drafts ADD COLUMN IF NOT EXISTS job_number text DEFAULT '';
ALTER TABLE public.drafts ADD COLUMN IF NOT EXISTS statut text DEFAULT 'New';
ALTER TABLE public.drafts ADD COLUMN IF NOT EXISTS comment text DEFAULT '';
ALTER TABLE public.drafts ADD COLUMN IF NOT EXISTS updated_at timestamptz DEFAULT now();

-- 4. Fix STATUSES exigible rules columns
ALTER TABLE public.statuses ADD COLUMN IF NOT EXISTS require_comment boolean DEFAULT true;
ALTER TABLE public.statuses ADD COLUMN IF NOT EXISTS min_comment_chars integer DEFAULT 25;
ALTER TABLE public.statuses ADD COLUMN IF NOT EXISTS require_ref_az boolean DEFAULT false;
ALTER TABLE public.statuses ADD COLUMN IF NOT EXISTS exigible_fields jsonb DEFAULT '[]'::jsonb;

-- 5. Fix BASKET_FILES table (Company -> Supplier hierarchy & identification metrics)
CREATE TABLE IF NOT EXISTS public.basket_files (
  id text PRIMARY KEY,
  file_name text NOT NULL,
  mime_type text DEFAULT 'application/octet-stream',
  byte_size bigint DEFAULT 0,
  uploaded_at text DEFAULT '',
  uploaded_by text DEFAULT '',
  file_kind text DEFAULT 'other',
  storage_path text DEFAULT '',
  pdf_id text,
  company text DEFAULT '',
  supplier text DEFAULT '',
  identified_at text DEFAULT '',
  identified_by text DEFAULT '',
  status text DEFAULT 'pending',
  assigned_kind text,
  assigned_ref text,
  created_at timestamptz DEFAULT now()
);
ALTER TABLE public.basket_files ADD COLUMN IF NOT EXISTS company text DEFAULT '';
ALTER TABLE public.basket_files ADD COLUMN IF NOT EXISTS supplier text DEFAULT '';
ALTER TABLE public.basket_files ADD COLUMN IF NOT EXISTS identified_at text DEFAULT '';
ALTER TABLE public.basket_files ADD COLUMN IF NOT EXISTS identified_by text DEFAULT '';

-- 6. Create SQL_EXTRACT_PRESETS table for DetailSQL saved Azyra table/header queries
CREATE TABLE IF NOT EXISTS public.sql_extract_presets (
  id text PRIMARY KEY,
  name text NOT NULL,
  table_name text NOT NULL,
  schema_name text DEFAULT 'dbo',
  columns jsonb DEFAULT '[]'::jsonb,
  where_clause text DEFAULT '',
  row_limit integer DEFAULT 500,
  created_by text DEFAULT '',
  created_at timestamptz DEFAULT now()
);

-- 7. Ensure SCENARIO_MATRIX_RULES table has all unified columns
CREATE TABLE IF NOT EXISTS public.scenario_matrix_rules (
  id text PRIMARY KEY,
  concern text DEFAULT '',
  type_query text NOT NULL,
  applies_to text DEFAULT 'Both',
  visible_to text DEFAULT 'All Users',
  cells jsonb DEFAULT '{}'::jsonb,
  field_metadata jsonb DEFAULT '{}'::jsonb,
  updated_at timestamptz DEFAULT now()
);
ALTER TABLE public.scenario_matrix_rules ADD COLUMN IF NOT EXISTS concern text DEFAULT '';
ALTER TABLE public.scenario_matrix_rules ADD COLUMN IF NOT EXISTS visible_to text DEFAULT 'All Users';
ALTER TABLE public.scenario_matrix_rules ADD COLUMN IF NOT EXISTS field_metadata jsonb DEFAULT '{}'::jsonb;

-- 8. Exact 10-Character Ticket ID Generator: YYMMDD0001 (aligned with 20261220 ticket_sequences schema)
CREATE TABLE IF NOT EXISTS public.ticket_sequences (
  seq_key text PRIMARY KEY,
  last_value bigint NOT NULL DEFAULT 0,
  updated_at timestamptz NOT NULL DEFAULT now()
);

CREATE OR REPLACE FUNCTION public.allocate_ticket_number(p_kind text DEFAULT 'query')
RETURNS text
LANGUAGE plpgsql
SECURITY DEFINER
SET search_path = public
AS $$
DECLARE
  v_day text := to_char(now() AT TIME ZONE 'UTC', 'YYMMDD');
  v_seq_key text := 'TICKET_' || v_day;
  v_next bigint;
BEGIN
  INSERT INTO public.ticket_sequences (seq_key, last_value, updated_at)
  VALUES (v_seq_key, 1, now())
  ON CONFLICT (seq_key) DO UPDATE
    SET last_value = public.ticket_sequences.last_value + 1,
        updated_at = now()
  RETURNING last_value INTO v_next;

  RETURN v_day || lpad(v_next::text, 4, '0');
END;
$$;

-- 9. Performance indexes
CREATE INDEX IF NOT EXISTS idx_queries_concern ON public.queries (concern);
CREATE INDEX IF NOT EXISTS idx_queries_ref_az ON public.queries (ref_az);
CREATE INDEX IF NOT EXISTS idx_queries_supplier_inv ON public.queries (lower(supplier), lower(n_invoice));
CREATE INDEX IF NOT EXISTS idx_requests_supplier_inv ON public.requests (lower(supplier), lower(n_invoice));
CREATE INDEX IF NOT EXISTS idx_basket_company_supplier ON public.basket_files (company, supplier, status);

-- 10. Seed 200 Varied Scenario Cases (idempotent)
INSERT INTO public.scenario_matrix_rules (id, concern, type_query, applies_to, visible_to, cells)
VALUES
  ('sc-200-001', 'Invoice', 'Missing Purchase Order — Standard', 'Query', 'All Users', '{"browseLinkPdf":"optional","nInvoice":"required","dateInvoice":"required","amount":"required","jobNumber":"required","typeCharge":"optional","differenceAmount":"optional","comment":"required"}'::jsonb),
  ('sc-200-002', 'Pricing', 'Missing Purchase Order — Urgent >48h', 'Query', 'All Users', '{"browseLinkPdf":"required","nInvoice":"required","dateInvoice":"required","amount":"required","jobNumber":"required","typeCharge":"required","differenceAmount":"required","comment":"required"}'::jsonb),
  ('sc-200-003', 'Operations', 'Missing Purchase Order — High Value (>5k)', 'Both', 'All Users', '{"browseLinkPdf":"required","nInvoice":"required","dateInvoice":"required","amount":"required","jobNumber":"required","typeCharge":"required","differenceAmount":"required","comment":"required"}'::jsonb),
  ('sc-200-004', 'Accounting', 'Missing Purchase Order — Multi-Line Batch', 'Request', 'All Users', '{"browseLinkPdf":"optional","nInvoice":"required","dateInvoice":"required","amount":"required","jobNumber":"required","typeCharge":"optional","differenceAmount":"required","comment":"required"}'::jsonb),
  ('sc-200-005', 'Compliance', 'Missing Purchase Order — Credit Offset', 'Query', 'All Users', '{"browseLinkPdf":"required","nInvoice":"required","dateInvoice":"required","amount":"required","jobNumber":"required","typeCharge":"optional","differenceAmount":"optional","comment":"required"}'::jsonb),
  ('sc-200-006', 'Commercial', 'Missing Purchase Order — Partial Hold', 'Both', 'All Users', '{"browseLinkPdf":"required","nInvoice":"required","dateInvoice":"required","amount":"required","jobNumber":"required","typeCharge":"optional","differenceAmount":"optional","comment":"required"}'::jsonb),
  ('sc-200-007', 'Customs', 'Missing Purchase Order — Repeat Supplier', 'Query', 'All Users', '{"browseLinkPdf":"optional","nInvoice":"required","dateInvoice":"required","amount":"required","jobNumber":"required","typeCharge":"optional","differenceAmount":"optional","comment":"required"}'::jsonb),
  ('sc-200-008', 'IT / EDI', 'Missing Purchase Order — Key Account', 'Request', 'All Users', '{"browseLinkPdf":"required","nInvoice":"required","dateInvoice":"required","amount":"required","jobNumber":"required","typeCharge":"optional","differenceAmount":"optional","comment":"required"}'::jsonb),
  ('sc-200-009', 'Treasury', 'Missing Purchase Order — Intercompany', 'Both', 'All Users', '{"browseLinkPdf":"required","nInvoice":"required","dateInvoice":"required","amount":"required","jobNumber":"required","typeCharge":"optional","differenceAmount":"optional","comment":"required"}'::jsonb),
  ('sc-200-010', 'Intercompany', 'Missing Purchase Order — Audit Sample', 'Draft', 'All Users', '{"browseLinkPdf":"required","nInvoice":"required","dateInvoice":"optional","amount":"required","jobNumber":"required","typeCharge":"optional","differenceAmount":"optional","comment":"required"}'::jsonb),
  ('sc-200-011', 'Pricing', 'Rate Discrepancy — Standard', 'Query', 'All Users', '{"browseLinkPdf":"optional","nInvoice":"required","dateInvoice":"required","amount":"required","jobNumber":"required","typeCharge":"required","differenceAmount":"required","comment":"required"}'::jsonb),
  ('sc-200-012', 'Operations', 'Rate Discrepancy — Urgent >48h', 'Request', 'All Users', '{"browseLinkPdf":"required","nInvoice":"required","dateInvoice":"required","amount":"required","jobNumber":"optional","typeCharge":"required","differenceAmount":"optional","comment":"required"}'::jsonb),
  ('sc-200-013', 'Accounting', 'Rate Discrepancy — High Value (>5k)', 'Query', 'All Users', '{"browseLinkPdf":"required","nInvoice":"required","dateInvoice":"required","amount":"required","jobNumber":"required","typeCharge":"optional","differenceAmount":"required","comment":"required"}'::jsonb),
  ('sc-200-014', 'Compliance', 'Rate Discrepancy — Multi-Line Batch', 'Query', 'All Users', '{"browseLinkPdf":"optional","nInvoice":"required","dateInvoice":"required","amount":"required","jobNumber":"optional","typeCharge":"optional","differenceAmount":"optional","comment":"required"}'::jsonb),
  ('sc-200-015', 'Commercial', 'Rate Discrepancy — Credit Offset', 'Both', 'All Users', '{"browseLinkPdf":"required","nInvoice":"required","dateInvoice":"required","amount":"required","jobNumber":"required","typeCharge":"optional","differenceAmount":"optional","comment":"required"}'::jsonb),
  ('sc-200-016', 'Customs', 'Rate Discrepancy — Partial Hold', 'Request', 'All Users', '{"browseLinkPdf":"required","nInvoice":"required","dateInvoice":"required","amount":"required","jobNumber":"optional","typeCharge":"optional","differenceAmount":"optional","comment":"required"}'::jsonb),
  ('sc-200-017', 'IT / EDI', 'Rate Discrepancy — Repeat Supplier', 'Query', 'All Users', '{"browseLinkPdf":"optional","nInvoice":"required","dateInvoice":"required","amount":"required","jobNumber":"required","typeCharge":"optional","differenceAmount":"optional","comment":"required"}'::jsonb),
  ('sc-200-018', 'Treasury', 'Rate Discrepancy — Key Account', 'Both', 'All Users', '{"browseLinkPdf":"required","nInvoice":"required","dateInvoice":"required","amount":"required","jobNumber":"optional","typeCharge":"optional","differenceAmount":"optional","comment":"required"}'::jsonb),
  ('sc-200-019', 'Intercompany', 'Rate Discrepancy — Intercompany', 'Query', 'All Users', '{"browseLinkPdf":"required","nInvoice":"required","dateInvoice":"required","amount":"required","jobNumber":"required","typeCharge":"optional","differenceAmount":"optional","comment":"required"}'::jsonb),
  ('sc-200-020', 'Invoice', 'Rate Discrepancy — Audit Sample', 'Draft', 'All Users', '{"browseLinkPdf":"required","nInvoice":"required","dateInvoice":"optional","amount":"required","jobNumber":"optional","typeCharge":"optional","differenceAmount":"optional","comment":"required"}'::jsonb),
  ('sc-200-021', 'Operations', 'Duplicate Invoice — Standard', 'Both', 'All Users', '{"browseLinkPdf":"optional","nInvoice":"required","dateInvoice":"required","amount":"required","jobNumber":"required","typeCharge":"required","differenceAmount":"optional","comment":"required"}'::jsonb),
  ('sc-200-022', 'Accounting', 'Duplicate Invoice — Urgent >48h', 'Query', 'All Users', '{"browseLinkPdf":"required","nInvoice":"required","dateInvoice":"required","amount":"required","jobNumber":"required","typeCharge":"optional","differenceAmount":"required","comment":"required"}'::jsonb),
  ('sc-200-023', 'Compliance', 'Duplicate Invoice — High Value (>5k)', 'Query', 'All Users', '{"browseLinkPdf":"required","nInvoice":"required","dateInvoice":"required","amount":"required","jobNumber":"required","typeCharge":"optional","differenceAmount":"required","comment":"required"}'::jsonb),
  ('sc-200-024', 'Commercial', 'Duplicate Invoice — Multi-Line Batch', 'Request', 'All Users', '{"browseLinkPdf":"optional","nInvoice":"required","dateInvoice":"required","amount":"required","jobNumber":"required","typeCharge":"optional","differenceAmount":"optional","comment":"required"}'::jsonb),
  ('sc-200-025', 'Customs', 'Duplicate Invoice — Credit Offset', 'Query', 'All Users', '{"browseLinkPdf":"required","nInvoice":"required","dateInvoice":"required","amount":"required","jobNumber":"required","typeCharge":"optional","differenceAmount":"optional","comment":"required"}'::jsonb),
  ('sc-200-026', 'IT / EDI', 'Duplicate Invoice — Partial Hold', 'Query', 'All Users', '{"browseLinkPdf":"required","nInvoice":"required","dateInvoice":"required","amount":"required","jobNumber":"required","typeCharge":"optional","differenceAmount":"optional","comment":"required"}'::jsonb),
  ('sc-200-027', 'Treasury', 'Duplicate Invoice — Repeat Supplier', 'Both', 'All Users', '{"browseLinkPdf":"optional","nInvoice":"required","dateInvoice":"required","amount":"required","jobNumber":"required","typeCharge":"optional","differenceAmount":"optional","comment":"required"}'::jsonb),
  ('sc-200-028', 'Intercompany', 'Duplicate Invoice — Key Account', 'Request', 'All Users', '{"browseLinkPdf":"required","nInvoice":"required","dateInvoice":"required","amount":"required","jobNumber":"required","typeCharge":"optional","differenceAmount":"optional","comment":"required"}'::jsonb),
  ('sc-200-029', 'Invoice', 'Duplicate Invoice — Intercompany', 'Query', 'All Users', '{"browseLinkPdf":"required","nInvoice":"required","dateInvoice":"required","amount":"required","jobNumber":"required","typeCharge":"optional","differenceAmount":"optional","comment":"required"}'::jsonb),
  ('sc-200-030', 'Pricing', 'Duplicate Invoice — Audit Sample', 'Draft', 'All Users', '{"browseLinkPdf":"required","nInvoice":"required","dateInvoice":"optional","amount":"required","jobNumber":"required","typeCharge":"required","differenceAmount":"required","comment":"required"}'::jsonb),
  ('sc-200-031', 'Accounting', 'Incorrect VAT Rate — Standard', 'Query', 'All Users', '{"browseLinkPdf":"optional","nInvoice":"required","dateInvoice":"required","amount":"required","jobNumber":"required","typeCharge":"optional","differenceAmount":"required","comment":"required"}'::jsonb),
  ('sc-200-032', 'Compliance', 'Incorrect VAT Rate — Urgent >48h', 'Request', 'All Users', '{"browseLinkPdf":"required","nInvoice":"required","dateInvoice":"required","amount":"required","jobNumber":"optional","typeCharge":"optional","differenceAmount":"optional","comment":"required"}'::jsonb),
  ('sc-200-033', 'Commercial', 'Incorrect VAT Rate — High Value (>5k)', 'Both', 'All Users', '{"browseLinkPdf":"required","nInvoice":"required","dateInvoice":"required","amount":"required","jobNumber":"required","typeCharge":"optional","differenceAmount":"required","comment":"required"}'::jsonb),
  ('sc-200-034', 'Customs', 'Incorrect VAT Rate — Multi-Line Batch', 'Query', 'All Users', '{"browseLinkPdf":"optional","nInvoice":"required","dateInvoice":"required","amount":"required","jobNumber":"optional","typeCharge":"optional","differenceAmount":"optional","comment":"required"}'::jsonb),
  ('sc-200-035', 'IT / EDI', 'Incorrect VAT Rate — Credit Offset', 'Query', 'All Users', '{"browseLinkPdf":"required","nInvoice":"required","dateInvoice":"required","amount":"required","jobNumber":"required","typeCharge":"optional","differenceAmount":"optional","comment":"required"}'::jsonb),
  ('sc-200-036', 'Treasury', 'Incorrect VAT Rate — Partial Hold', 'Request', 'All Users', '{"browseLinkPdf":"required","nInvoice":"required","dateInvoice":"required","amount":"required","jobNumber":"optional","typeCharge":"optional","differenceAmount":"optional","comment":"required"}'::jsonb),
  ('sc-200-037', 'Intercompany', 'Incorrect VAT Rate — Repeat Supplier', 'Query', 'All Users', '{"browseLinkPdf":"optional","nInvoice":"required","dateInvoice":"required","amount":"required","jobNumber":"required","typeCharge":"optional","differenceAmount":"optional","comment":"required"}'::jsonb),
  ('sc-200-038', 'Invoice', 'Incorrect VAT Rate — Key Account', 'Query', 'All Users', '{"browseLinkPdf":"required","nInvoice":"required","dateInvoice":"required","amount":"required","jobNumber":"optional","typeCharge":"optional","differenceAmount":"optional","comment":"required"}'::jsonb),
  ('sc-200-039', 'Pricing', 'Incorrect VAT Rate — Intercompany', 'Both', 'All Users', '{"browseLinkPdf":"required","nInvoice":"required","dateInvoice":"required","amount":"required","jobNumber":"required","typeCharge":"required","differenceAmount":"required","comment":"required"}'::jsonb),
  ('sc-200-040', 'Operations', 'Incorrect VAT Rate — Audit Sample', 'Draft', 'All Users', '{"browseLinkPdf":"required","nInvoice":"required","dateInvoice":"optional","amount":"required","jobNumber":"optional","typeCharge":"required","differenceAmount":"optional","comment":"required"}'::jsonb),
  ('sc-200-041', 'Compliance', 'Missing POD / GRN — Standard', 'Query', 'All Users', '{"browseLinkPdf":"optional","nInvoice":"required","dateInvoice":"required","amount":"required","jobNumber":"required","typeCharge":"optional","differenceAmount":"optional","comment":"required"}'::jsonb),
  ('sc-200-042', 'Commercial', 'Missing POD / GRN — Urgent >48h', 'Both', 'All Users', '{"browseLinkPdf":"required","nInvoice":"required","dateInvoice":"required","amount":"required","jobNumber":"required","typeCharge":"optional","differenceAmount":"optional","comment":"required"}'::jsonb),
  ('sc-200-043', 'Customs', 'Missing POD / GRN — High Value (>5k)', 'Query', 'All Users', '{"browseLinkPdf":"required","nInvoice":"required","dateInvoice":"required","amount":"required","jobNumber":"required","typeCharge":"optional","differenceAmount":"required","comment":"required"}'::jsonb),
  ('sc-200-044', 'IT / EDI', 'Missing POD / GRN — Multi-Line Batch', 'Request', 'All Users', '{"browseLinkPdf":"optional","nInvoice":"required","dateInvoice":"required","amount":"required","jobNumber":"required","typeCharge":"optional","differenceAmount":"optional","comment":"required"}'::jsonb),
  ('sc-200-045', 'Treasury', 'Missing POD / GRN — Credit Offset', 'Both', 'All Users', '{"browseLinkPdf":"required","nInvoice":"required","dateInvoice":"required","amount":"required","jobNumber":"required","typeCharge":"optional","differenceAmount":"optional","comment":"required"}'::jsonb),
  ('sc-200-046', 'Intercompany', 'Missing POD / GRN — Partial Hold', 'Query', 'All Users', '{"browseLinkPdf":"required","nInvoice":"required","dateInvoice":"required","amount":"required","jobNumber":"required","typeCharge":"optional","differenceAmount":"optional","comment":"required"}'::jsonb),
  ('sc-200-047', 'Invoice', 'Missing POD / GRN — Repeat Supplier', 'Query', 'All Users', '{"browseLinkPdf":"optional","nInvoice":"required","dateInvoice":"required","amount":"required","jobNumber":"required","typeCharge":"optional","differenceAmount":"optional","comment":"required"}'::jsonb),
  ('sc-200-048', 'Pricing', 'Missing POD / GRN — Key Account', 'Request', 'All Users', '{"browseLinkPdf":"required","nInvoice":"required","dateInvoice":"required","amount":"required","jobNumber":"required","typeCharge":"required","differenceAmount":"required","comment":"required"}'::jsonb),
  ('sc-200-049', 'Operations', 'Missing POD / GRN — Intercompany', 'Query', 'All Users', '{"browseLinkPdf":"required","nInvoice":"required","dateInvoice":"required","amount":"required","jobNumber":"required","typeCharge":"required","differenceAmount":"optional","comment":"required"}'::jsonb),
  ('sc-200-050', 'Accounting', 'Missing POD / GRN — Audit Sample', 'Draft', 'All Users', '{"browseLinkPdf":"required","nInvoice":"required","dateInvoice":"optional","amount":"required","jobNumber":"required","typeCharge":"optional","differenceAmount":"required","comment":"required"}'::jsonb),
  ('sc-200-051', 'Commercial', 'Credit Note Requested — Standard', 'Both', 'All Users', '{"browseLinkPdf":"optional","nInvoice":"required","dateInvoice":"required","amount":"required","jobNumber":"required","typeCharge":"optional","differenceAmount":"optional","comment":"required"}'::jsonb),
  ('sc-200-052', 'Customs', 'Credit Note Requested — Urgent >48h', 'Request', 'All Users', '{"browseLinkPdf":"required","nInvoice":"required","dateInvoice":"required","amount":"required","jobNumber":"optional","typeCharge":"optional","differenceAmount":"optional","comment":"required"}'::jsonb),
  ('sc-200-053', 'IT / EDI', 'Credit Note Requested — High Value (>5k)', 'Query', 'All Users', '{"browseLinkPdf":"required","nInvoice":"required","dateInvoice":"required","amount":"required","jobNumber":"required","typeCharge":"optional","differenceAmount":"required","comment":"required"}'::jsonb),
  ('sc-200-054', 'Treasury', 'Credit Note Requested — Multi-Line Batch', 'Both', 'All Users', '{"browseLinkPdf":"optional","nInvoice":"required","dateInvoice":"required","amount":"required","jobNumber":"optional","typeCharge":"optional","differenceAmount":"optional","comment":"required"}'::jsonb),
  ('sc-200-055', 'Intercompany', 'Credit Note Requested — Credit Offset', 'Query', 'All Users', '{"browseLinkPdf":"required","nInvoice":"required","dateInvoice":"required","amount":"required","jobNumber":"required","typeCharge":"optional","differenceAmount":"optional","comment":"required"}'::jsonb),
  ('sc-200-056', 'Invoice', 'Credit Note Requested — Partial Hold', 'Request', 'All Users', '{"browseLinkPdf":"required","nInvoice":"required","dateInvoice":"required","amount":"required","jobNumber":"optional","typeCharge":"optional","differenceAmount":"optional","comment":"required"}'::jsonb),
  ('sc-200-057', 'Pricing', 'Credit Note Requested — Repeat Supplier', 'Both', 'All Users', '{"browseLinkPdf":"optional","nInvoice":"required","dateInvoice":"required","amount":"required","jobNumber":"required","typeCharge":"required","differenceAmount":"required","comment":"required"}'::jsonb),
  ('sc-200-058', 'Operations', 'Credit Note Requested — Key Account', 'Query', 'All Users', '{"browseLinkPdf":"required","nInvoice":"required","dateInvoice":"required","amount":"required","jobNumber":"optional","typeCharge":"required","differenceAmount":"optional","comment":"required"}'::jsonb),
  ('sc-200-059', 'Accounting', 'Credit Note Requested — Intercompany', 'Query', 'All Users', '{"browseLinkPdf":"required","nInvoice":"required","dateInvoice":"required","amount":"required","jobNumber":"required","typeCharge":"optional","differenceAmount":"required","comment":"required"}'::jsonb),
  ('sc-200-060', 'Compliance', 'Credit Note Requested — Audit Sample', 'Draft', 'All Users', '{"browseLinkPdf":"required","nInvoice":"required","dateInvoice":"optional","amount":"required","jobNumber":"optional","typeCharge":"optional","differenceAmount":"optional","comment":"required"}'::jsonb),
  ('sc-200-061', 'Customs', 'Demurrage Free-Time Dispute — Standard', 'Query', 'All Users', '{"browseLinkPdf":"optional","nInvoice":"required","dateInvoice":"required","amount":"required","jobNumber":"required","typeCharge":"optional","differenceAmount":"optional","comment":"required"}'::jsonb),
  ('sc-200-062', 'IT / EDI', 'Demurrage Free-Time Dispute — Urgent >48h', 'Query', 'All Users', '{"browseLinkPdf":"required","nInvoice":"required","dateInvoice":"required","amount":"required","jobNumber":"required","typeCharge":"optional","differenceAmount":"optional","comment":"required"}'::jsonb),
  ('sc-200-063', 'Treasury', 'Demurrage Free-Time Dispute — High Value (>5k)', 'Both', 'All Users', '{"browseLinkPdf":"required","nInvoice":"required","dateInvoice":"required","amount":"required","jobNumber":"required","typeCharge":"optional","differenceAmount":"required","comment":"required"}'::jsonb),
  ('sc-200-064', 'Intercompany', 'Demurrage Free-Time Dispute — Multi-Line Batch', 'Request', 'All Users', '{"browseLinkPdf":"optional","nInvoice":"required","dateInvoice":"required","amount":"required","jobNumber":"required","typeCharge":"optional","differenceAmount":"optional","comment":"required"}'::jsonb),
  ('sc-200-065', 'Invoice', 'Demurrage Free-Time Dispute — Credit Offset', 'Query', 'All Users', '{"browseLinkPdf":"required","nInvoice":"required","dateInvoice":"required","amount":"required","jobNumber":"required","typeCharge":"optional","differenceAmount":"optional","comment":"required"}'::jsonb),
  ('sc-200-066', 'Pricing', 'Demurrage Free-Time Dispute — Partial Hold', 'Both', 'All Users', '{"browseLinkPdf":"required","nInvoice":"required","dateInvoice":"required","amount":"required","jobNumber":"required","typeCharge":"required","differenceAmount":"required","comment":"required"}'::jsonb),
  ('sc-200-067', 'Operations', 'Demurrage Free-Time Dispute — Repeat Supplier', 'Query', 'All Users', '{"browseLinkPdf":"optional","nInvoice":"required","dateInvoice":"required","amount":"required","jobNumber":"required","typeCharge":"required","differenceAmount":"optional","comment":"required"}'::jsonb),
  ('sc-200-068', 'Accounting', 'Demurrage Free-Time Dispute — Key Account', 'Request', 'All Users', '{"browseLinkPdf":"required","nInvoice":"required","dateInvoice":"required","amount":"required","jobNumber":"required","typeCharge":"optional","differenceAmount":"required","comment":"required"}'::jsonb),
  ('sc-200-069', 'Compliance', 'Demurrage Free-Time Dispute — Intercompany', 'Both', 'All Users', '{"browseLinkPdf":"required","nInvoice":"required","dateInvoice":"required","amount":"required","jobNumber":"required","typeCharge":"optional","differenceAmount":"optional","comment":"required"}'::jsonb),
  ('sc-200-070', 'Commercial', 'Demurrage Free-Time Dispute — Audit Sample', 'Draft', 'All Users', '{"browseLinkPdf":"required","nInvoice":"required","dateInvoice":"optional","amount":"required","jobNumber":"required","typeCharge":"optional","differenceAmount":"optional","comment":"required"}'::jsonb),
  ('sc-200-071', 'IT / EDI', 'Detention Charge Check — Standard', 'Query', 'All Users', '{"browseLinkPdf":"optional","nInvoice":"required","dateInvoice":"required","amount":"required","jobNumber":"required","typeCharge":"optional","differenceAmount":"optional","comment":"required"}'::jsonb),
  ('sc-200-072', 'Treasury', 'Detention Charge Check — Urgent >48h', 'Request', 'All Users', '{"browseLinkPdf":"required","nInvoice":"required","dateInvoice":"required","amount":"required","jobNumber":"optional","typeCharge":"optional","differenceAmount":"optional","comment":"required"}'::jsonb),
  ('sc-200-073', 'Intercompany', 'Detention Charge Check — High Value (>5k)', 'Query', 'All Users', '{"browseLinkPdf":"required","nInvoice":"required","dateInvoice":"required","amount":"required","jobNumber":"required","typeCharge":"optional","differenceAmount":"required","comment":"required"}'::jsonb),
  ('sc-200-074', 'Invoice', 'Detention Charge Check — Multi-Line Batch', 'Query', 'All Users', '{"browseLinkPdf":"optional","nInvoice":"required","dateInvoice":"required","amount":"required","jobNumber":"optional","typeCharge":"optional","differenceAmount":"optional","comment":"required"}'::jsonb),
  ('sc-200-075', 'Pricing', 'Detention Charge Check — Credit Offset', 'Both', 'All Users', '{"browseLinkPdf":"required","nInvoice":"required","dateInvoice":"required","amount":"required","jobNumber":"required","typeCharge":"required","differenceAmount":"required","comment":"required"}'::jsonb),
  ('sc-200-076', 'Operations', 'Detention Charge Check — Partial Hold', 'Request', 'All Users', '{"browseLinkPdf":"required","nInvoice":"required","dateInvoice":"required","amount":"required","jobNumber":"optional","typeCharge":"required","differenceAmount":"optional","comment":"required"}'::jsonb),
  ('sc-200-077', 'Accounting', 'Detention Charge Check — Repeat Supplier', 'Query', 'All Users', '{"browseLinkPdf":"optional","nInvoice":"required","dateInvoice":"required","amount":"required","jobNumber":"required","typeCharge":"optional","differenceAmount":"required","comment":"required"}'::jsonb),
  ('sc-200-078', 'Compliance', 'Detention Charge Check — Key Account', 'Both', 'All Users', '{"browseLinkPdf":"required","nInvoice":"required","dateInvoice":"required","amount":"required","jobNumber":"optional","typeCharge":"optional","differenceAmount":"optional","comment":"required"}'::jsonb),
  ('sc-200-079', 'Commercial', 'Detention Charge Check — Intercompany', 'Query', 'All Users', '{"browseLinkPdf":"required","nInvoice":"required","dateInvoice":"required","amount":"required","jobNumber":"required","typeCharge":"optional","differenceAmount":"optional","comment":"required"}'::jsonb),
  ('sc-200-080', 'Customs', 'Detention Charge Check — Audit Sample', 'Draft', 'All Users', '{"browseLinkPdf":"required","nInvoice":"required","dateInvoice":"optional","amount":"required","jobNumber":"optional","typeCharge":"optional","differenceAmount":"optional","comment":"required"}'::jsonb),
  ('sc-200-081', 'Treasury', 'Fuel Surcharge Variance (BAF) — Standard', 'Both', 'All Users', '{"browseLinkPdf":"optional","nInvoice":"required","dateInvoice":"required","amount":"required","jobNumber":"required","typeCharge":"optional","differenceAmount":"optional","comment":"required"}'::jsonb),
  ('sc-200-082', 'Intercompany', 'Fuel Surcharge Variance (BAF) — Urgent >48h', 'Query', 'All Users', '{"browseLinkPdf":"required","nInvoice":"required","dateInvoice":"required","amount":"required","jobNumber":"required","typeCharge":"optional","differenceAmount":"optional","comment":"required"}'::jsonb),
  ('sc-200-083', 'Invoice', 'Fuel Surcharge Variance (BAF) — High Value (>5k)', 'Query', 'All Users', '{"browseLinkPdf":"required","nInvoice":"required","dateInvoice":"required","amount":"required","jobNumber":"required","typeCharge":"optional","differenceAmount":"required","comment":"required"}'::jsonb),
  ('sc-200-084', 'Pricing', 'Fuel Surcharge Variance (BAF) — Multi-Line Batch', 'Request', 'All Users', '{"browseLinkPdf":"optional","nInvoice":"required","dateInvoice":"required","amount":"required","jobNumber":"required","typeCharge":"required","differenceAmount":"required","comment":"required"}'::jsonb),
  ('sc-200-085', 'Operations', 'Fuel Surcharge Variance (BAF) — Credit Offset', 'Query', 'All Users', '{"browseLinkPdf":"required","nInvoice":"required","dateInvoice":"required","amount":"required","jobNumber":"required","typeCharge":"required","differenceAmount":"optional","comment":"required"}'::jsonb),
  ('sc-200-086', 'Accounting', 'Fuel Surcharge Variance (BAF) — Partial Hold', 'Query', 'All Users', '{"browseLinkPdf":"required","nInvoice":"required","dateInvoice":"required","amount":"required","jobNumber":"required","typeCharge":"optional","differenceAmount":"required","comment":"required"}'::jsonb),
  ('sc-200-087', 'Compliance', 'Fuel Surcharge Variance (BAF) — Repeat Supplier', 'Both', 'All Users', '{"browseLinkPdf":"optional","nInvoice":"required","dateInvoice":"required","amount":"required","jobNumber":"required","typeCharge":"optional","differenceAmount":"optional","comment":"required"}'::jsonb),
  ('sc-200-088', 'Commercial', 'Fuel Surcharge Variance (BAF) — Key Account', 'Request', 'All Users', '{"browseLinkPdf":"required","nInvoice":"required","dateInvoice":"required","amount":"required","jobNumber":"required","typeCharge":"optional","differenceAmount":"optional","comment":"required"}'::jsonb),
  ('sc-200-089', 'Customs', 'Fuel Surcharge Variance (BAF) — Intercompany', 'Query', 'All Users', '{"browseLinkPdf":"required","nInvoice":"required","dateInvoice":"required","amount":"required","jobNumber":"required","typeCharge":"optional","differenceAmount":"optional","comment":"required"}'::jsonb),
  ('sc-200-090', 'IT / EDI', 'Fuel Surcharge Variance (BAF) — Audit Sample', 'Draft', 'All Users', '{"browseLinkPdf":"required","nInvoice":"required","dateInvoice":"optional","amount":"required","jobNumber":"required","typeCharge":"optional","differenceAmount":"optional","comment":"required"}'::jsonb),
  ('sc-200-091', 'Intercompany', 'Currency Exchange Variance — Standard', 'Query', 'All Users', '{"browseLinkPdf":"optional","nInvoice":"required","dateInvoice":"required","amount":"required","jobNumber":"required","typeCharge":"optional","differenceAmount":"optional","comment":"required"}'::jsonb),
  ('sc-200-092', 'Invoice', 'Currency Exchange Variance — Urgent >48h', 'Request', 'All Users', '{"browseLinkPdf":"required","nInvoice":"required","dateInvoice":"required","amount":"required","jobNumber":"optional","typeCharge":"optional","differenceAmount":"optional","comment":"required"}'::jsonb),
  ('sc-200-093', 'Pricing', 'Currency Exchange Variance — High Value (>5k)', 'Both', 'All Users', '{"browseLinkPdf":"required","nInvoice":"required","dateInvoice":"required","amount":"required","jobNumber":"required","typeCharge":"required","differenceAmount":"required","comment":"required"}'::jsonb),
  ('sc-200-094', 'Operations', 'Currency Exchange Variance — Multi-Line Batch', 'Query', 'All Users', '{"browseLinkPdf":"optional","nInvoice":"required","dateInvoice":"required","amount":"required","jobNumber":"optional","typeCharge":"required","differenceAmount":"optional","comment":"required"}'::jsonb),
  ('sc-200-095', 'Accounting', 'Currency Exchange Variance — Credit Offset', 'Query', 'All Users', '{"browseLinkPdf":"required","nInvoice":"required","dateInvoice":"required","amount":"required","jobNumber":"required","typeCharge":"optional","differenceAmount":"required","comment":"required"}'::jsonb),
  ('sc-200-096', 'Compliance', 'Currency Exchange Variance — Partial Hold', 'Request', 'All Users', '{"browseLinkPdf":"required","nInvoice":"required","dateInvoice":"required","amount":"required","jobNumber":"optional","typeCharge":"optional","differenceAmount":"optional","comment":"required"}'::jsonb),
  ('sc-200-097', 'Commercial', 'Currency Exchange Variance — Repeat Supplier', 'Query', 'All Users', '{"browseLinkPdf":"optional","nInvoice":"required","dateInvoice":"required","amount":"required","jobNumber":"required","typeCharge":"optional","differenceAmount":"optional","comment":"required"}'::jsonb),
  ('sc-200-098', 'Customs', 'Currency Exchange Variance — Key Account', 'Query', 'All Users', '{"browseLinkPdf":"required","nInvoice":"required","dateInvoice":"required","amount":"required","jobNumber":"optional","typeCharge":"optional","differenceAmount":"optional","comment":"required"}'::jsonb),
  ('sc-200-099', 'IT / EDI', 'Currency Exchange Variance — Intercompany', 'Both', 'All Users', '{"browseLinkPdf":"required","nInvoice":"required","dateInvoice":"required","amount":"required","jobNumber":"required","typeCharge":"optional","differenceAmount":"optional","comment":"required"}'::jsonb),
  ('sc-200-100', 'Treasury', 'Currency Exchange Variance — Audit Sample', 'Draft', 'All Users', '{"browseLinkPdf":"required","nInvoice":"required","dateInvoice":"optional","amount":"required","jobNumber":"optional","typeCharge":"optional","differenceAmount":"optional","comment":"required"}'::jsonb),
  ('sc-200-101', 'Invoice', 'Ocean Freight Tariff Mismatch — Standard', 'Query', 'All Users', '{"browseLinkPdf":"optional","nInvoice":"required","dateInvoice":"required","amount":"required","jobNumber":"required","typeCharge":"optional","differenceAmount":"optional","comment":"required"}'::jsonb),
  ('sc-200-102', 'Pricing', 'Ocean Freight Tariff Mismatch — Urgent >48h', 'Both', 'All Users', '{"browseLinkPdf":"required","nInvoice":"required","dateInvoice":"required","amount":"required","jobNumber":"required","typeCharge":"required","differenceAmount":"required","comment":"required"}'::jsonb),
  ('sc-200-103', 'Operations', 'Ocean Freight Tariff Mismatch — High Value (>5k)', 'Query', 'All Users', '{"browseLinkPdf":"required","nInvoice":"required","dateInvoice":"required","amount":"required","jobNumber":"required","typeCharge":"required","differenceAmount":"required","comment":"required"}'::jsonb),
  ('sc-200-104', 'Accounting', 'Ocean Freight Tariff Mismatch — Multi-Line Batch', 'Request', 'All Users', '{"browseLinkPdf":"optional","nInvoice":"required","dateInvoice":"required","amount":"required","jobNumber":"required","typeCharge":"optional","differenceAmount":"required","comment":"required"}'::jsonb),
  ('sc-200-105', 'Compliance', 'Ocean Freight Tariff Mismatch — Credit Offset', 'Both', 'All Users', '{"browseLinkPdf":"required","nInvoice":"required","dateInvoice":"required","amount":"required","jobNumber":"required","typeCharge":"optional","differenceAmount":"optional","comment":"required"}'::jsonb),
  ('sc-200-106', 'Commercial', 'Ocean Freight Tariff Mismatch — Partial Hold', 'Query', 'All Users', '{"browseLinkPdf":"required","nInvoice":"required","dateInvoice":"required","amount":"required","jobNumber":"required","typeCharge":"optional","differenceAmount":"optional","comment":"required"}'::jsonb),
  ('sc-200-107', 'Customs', 'Ocean Freight Tariff Mismatch — Repeat Supplier', 'Query', 'All Users', '{"browseLinkPdf":"optional","nInvoice":"required","dateInvoice":"required","amount":"required","jobNumber":"required","typeCharge":"optional","differenceAmount":"optional","comment":"required"}'::jsonb),
  ('sc-200-108', 'IT / EDI', 'Ocean Freight Tariff Mismatch — Key Account', 'Request', 'All Users', '{"browseLinkPdf":"required","nInvoice":"required","dateInvoice":"required","amount":"required","jobNumber":"required","typeCharge":"optional","differenceAmount":"optional","comment":"required"}'::jsonb),
  ('sc-200-109', 'Treasury', 'Ocean Freight Tariff Mismatch — Intercompany', 'Query', 'All Users', '{"browseLinkPdf":"required","nInvoice":"required","dateInvoice":"required","amount":"required","jobNumber":"required","typeCharge":"optional","differenceAmount":"optional","comment":"required"}'::jsonb),
  ('sc-200-110', 'Intercompany', 'Ocean Freight Tariff Mismatch — Audit Sample', 'Draft', 'All Users', '{"browseLinkPdf":"required","nInvoice":"required","dateInvoice":"optional","amount":"required","jobNumber":"required","typeCharge":"optional","differenceAmount":"optional","comment":"required"}'::jsonb),
  ('sc-200-111', 'Pricing', 'Air Freight Weight Break Error — Standard', 'Both', 'All Users', '{"browseLinkPdf":"optional","nInvoice":"required","dateInvoice":"required","amount":"required","jobNumber":"required","typeCharge":"required","differenceAmount":"required","comment":"required"}'::jsonb),
  ('sc-200-112', 'Operations', 'Air Freight Weight Break Error — Urgent >48h', 'Request', 'All Users', '{"browseLinkPdf":"required","nInvoice":"required","dateInvoice":"required","amount":"required","jobNumber":"optional","typeCharge":"required","differenceAmount":"optional","comment":"required"}'::jsonb),
  ('sc-200-113', 'Accounting', 'Air Freight Weight Break Error — High Value (>5k)', 'Query', 'All Users', '{"browseLinkPdf":"required","nInvoice":"required","dateInvoice":"required","amount":"required","jobNumber":"required","typeCharge":"optional","differenceAmount":"required","comment":"required"}'::jsonb),
  ('sc-200-114', 'Compliance', 'Air Freight Weight Break Error — Multi-Line Batch', 'Both', 'All Users', '{"browseLinkPdf":"optional","nInvoice":"required","dateInvoice":"required","amount":"required","jobNumber":"optional","typeCharge":"optional","differenceAmount":"optional","comment":"required"}'::jsonb),
  ('sc-200-115', 'Commercial', 'Air Freight Weight Break Error — Credit Offset', 'Query', 'All Users', '{"browseLinkPdf":"required","nInvoice":"required","dateInvoice":"required","amount":"required","jobNumber":"required","typeCharge":"optional","differenceAmount":"optional","comment":"required"}'::jsonb),
  ('sc-200-116', 'Customs', 'Air Freight Weight Break Error — Partial Hold', 'Request', 'All Users', '{"browseLinkPdf":"required","nInvoice":"required","dateInvoice":"required","amount":"required","jobNumber":"optional","typeCharge":"optional","differenceAmount":"optional","comment":"required"}'::jsonb),
  ('sc-200-117', 'IT / EDI', 'Air Freight Weight Break Error — Repeat Supplier', 'Both', 'All Users', '{"browseLinkPdf":"optional","nInvoice":"required","dateInvoice":"required","amount":"required","jobNumber":"required","typeCharge":"optional","differenceAmount":"optional","comment":"required"}'::jsonb),
  ('sc-200-118', 'Treasury', 'Air Freight Weight Break Error — Key Account', 'Query', 'All Users', '{"browseLinkPdf":"required","nInvoice":"required","dateInvoice":"required","amount":"required","jobNumber":"optional","typeCharge":"optional","differenceAmount":"optional","comment":"required"}'::jsonb),
  ('sc-200-119', 'Intercompany', 'Air Freight Weight Break Error — Intercompany', 'Query', 'All Users', '{"browseLinkPdf":"required","nInvoice":"required","dateInvoice":"required","amount":"required","jobNumber":"required","typeCharge":"optional","differenceAmount":"optional","comment":"required"}'::jsonb),
  ('sc-200-120', 'Invoice', 'Air Freight Weight Break Error — Audit Sample', 'Draft', 'All Users', '{"browseLinkPdf":"required","nInvoice":"required","dateInvoice":"optional","amount":"required","jobNumber":"optional","typeCharge":"optional","differenceAmount":"optional","comment":"required"}'::jsonb),
  ('sc-200-121', 'Operations', 'Road Haulage Mileage Diff — Standard', 'Query', 'All Users', '{"browseLinkPdf":"optional","nInvoice":"required","dateInvoice":"required","amount":"required","jobNumber":"required","typeCharge":"required","differenceAmount":"optional","comment":"required"}'::jsonb),
  ('sc-200-122', 'Accounting', 'Road Haulage Mileage Diff — Urgent >48h', 'Query', 'All Users', '{"browseLinkPdf":"required","nInvoice":"required","dateInvoice":"required","amount":"required","jobNumber":"required","typeCharge":"optional","differenceAmount":"required","comment":"required"}'::jsonb),
  ('sc-200-123', 'Compliance', 'Road Haulage Mileage Diff — High Value (>5k)', 'Both', 'All Users', '{"browseLinkPdf":"required","nInvoice":"required","dateInvoice":"required","amount":"required","jobNumber":"required","typeCharge":"optional","differenceAmount":"required","comment":"required"}'::jsonb),
  ('sc-200-124', 'Commercial', 'Road Haulage Mileage Diff — Multi-Line Batch', 'Request', 'All Users', '{"browseLinkPdf":"optional","nInvoice":"required","dateInvoice":"required","amount":"required","jobNumber":"required","typeCharge":"optional","differenceAmount":"optional","comment":"required"}'::jsonb),
  ('sc-200-125', 'Customs', 'Road Haulage Mileage Diff — Credit Offset', 'Query', 'All Users', '{"browseLinkPdf":"required","nInvoice":"required","dateInvoice":"required","amount":"required","jobNumber":"required","typeCharge":"optional","differenceAmount":"optional","comment":"required"}'::jsonb),
  ('sc-200-126', 'IT / EDI', 'Road Haulage Mileage Diff — Partial Hold', 'Both', 'All Users', '{"browseLinkPdf":"required","nInvoice":"required","dateInvoice":"required","amount":"required","jobNumber":"required","typeCharge":"optional","differenceAmount":"optional","comment":"required"}'::jsonb),
  ('sc-200-127', 'Treasury', 'Road Haulage Mileage Diff — Repeat Supplier', 'Query', 'All Users', '{"browseLinkPdf":"optional","nInvoice":"required","dateInvoice":"required","amount":"required","jobNumber":"required","typeCharge":"optional","differenceAmount":"optional","comment":"required"}'::jsonb),
  ('sc-200-128', 'Intercompany', 'Road Haulage Mileage Diff — Key Account', 'Request', 'All Users', '{"browseLinkPdf":"required","nInvoice":"required","dateInvoice":"required","amount":"required","jobNumber":"required","typeCharge":"optional","differenceAmount":"optional","comment":"required"}'::jsonb),
  ('sc-200-129', 'Invoice', 'Road Haulage Mileage Diff — Intercompany', 'Both', 'All Users', '{"browseLinkPdf":"required","nInvoice":"required","dateInvoice":"required","amount":"required","jobNumber":"required","typeCharge":"optional","differenceAmount":"optional","comment":"required"}'::jsonb),
  ('sc-200-130', 'Pricing', 'Road Haulage Mileage Diff — Audit Sample', 'Draft', 'All Users', '{"browseLinkPdf":"required","nInvoice":"required","dateInvoice":"optional","amount":"required","jobNumber":"required","typeCharge":"required","differenceAmount":"required","comment":"required"}'::jsonb),
  ('sc-200-131', 'Accounting', 'Terminal Handling Charge (THC) — Standard', 'Query', 'All Users', '{"browseLinkPdf":"optional","nInvoice":"required","dateInvoice":"required","amount":"required","jobNumber":"required","typeCharge":"optional","differenceAmount":"required","comment":"required"}'::jsonb),
  ('sc-200-132', 'Compliance', 'Terminal Handling Charge (THC) — Urgent >48h', 'Request', 'All Users', '{"browseLinkPdf":"required","nInvoice":"required","dateInvoice":"required","amount":"required","jobNumber":"optional","typeCharge":"optional","differenceAmount":"optional","comment":"required"}'::jsonb),
  ('sc-200-133', 'Commercial', 'Terminal Handling Charge (THC) — High Value (>5k)', 'Query', 'All Users', '{"browseLinkPdf":"required","nInvoice":"required","dateInvoice":"required","amount":"required","jobNumber":"required","typeCharge":"optional","differenceAmount":"required","comment":"required"}'::jsonb),
  ('sc-200-134', 'Customs', 'Terminal Handling Charge (THC) — Multi-Line Batch', 'Query', 'All Users', '{"browseLinkPdf":"optional","nInvoice":"required","dateInvoice":"required","amount":"required","jobNumber":"optional","typeCharge":"optional","differenceAmount":"optional","comment":"required"}'::jsonb),
  ('sc-200-135', 'IT / EDI', 'Terminal Handling Charge (THC) — Credit Offset', 'Both', 'All Users', '{"browseLinkPdf":"required","nInvoice":"required","dateInvoice":"required","amount":"required","jobNumber":"required","typeCharge":"optional","differenceAmount":"optional","comment":"required"}'::jsonb),
  ('sc-200-136', 'Treasury', 'Terminal Handling Charge (THC) — Partial Hold', 'Request', 'All Users', '{"browseLinkPdf":"required","nInvoice":"required","dateInvoice":"required","amount":"required","jobNumber":"optional","typeCharge":"optional","differenceAmount":"optional","comment":"required"}'::jsonb),
  ('sc-200-137', 'Intercompany', 'Terminal Handling Charge (THC) — Repeat Supplier', 'Query', 'All Users', '{"browseLinkPdf":"optional","nInvoice":"required","dateInvoice":"required","amount":"required","jobNumber":"required","typeCharge":"optional","differenceAmount":"optional","comment":"required"}'::jsonb),
  ('sc-200-138', 'Invoice', 'Terminal Handling Charge (THC) — Key Account', 'Both', 'All Users', '{"browseLinkPdf":"required","nInvoice":"required","dateInvoice":"required","amount":"required","jobNumber":"optional","typeCharge":"optional","differenceAmount":"optional","comment":"required"}'::jsonb),
  ('sc-200-139', 'Pricing', 'Terminal Handling Charge (THC) — Intercompany', 'Query', 'All Users', '{"browseLinkPdf":"required","nInvoice":"required","dateInvoice":"required","amount":"required","jobNumber":"required","typeCharge":"required","differenceAmount":"required","comment":"required"}'::jsonb),
  ('sc-200-140', 'Operations', 'Terminal Handling Charge (THC) — Audit Sample', 'Draft', 'All Users', '{"browseLinkPdf":"required","nInvoice":"required","dateInvoice":"optional","amount":"required","jobNumber":"optional","typeCharge":"required","differenceAmount":"optional","comment":"required"}'::jsonb),
  ('sc-200-141', 'Compliance', 'Customs Clearance Fee Error — Standard', 'Both', 'All Users', '{"browseLinkPdf":"optional","nInvoice":"required","dateInvoice":"required","amount":"required","jobNumber":"required","typeCharge":"optional","differenceAmount":"optional","comment":"required"}'::jsonb),
  ('sc-200-142', 'Commercial', 'Customs Clearance Fee Error — Urgent >48h', 'Query', 'All Users', '{"browseLinkPdf":"required","nInvoice":"required","dateInvoice":"required","amount":"required","jobNumber":"required","typeCharge":"optional","differenceAmount":"optional","comment":"required"}'::jsonb),
  ('sc-200-143', 'Customs', 'Customs Clearance Fee Error — High Value (>5k)', 'Query', 'All Users', '{"browseLinkPdf":"required","nInvoice":"required","dateInvoice":"required","amount":"required","jobNumber":"required","typeCharge":"optional","differenceAmount":"required","comment":"required"}'::jsonb),
  ('sc-200-144', 'IT / EDI', 'Customs Clearance Fee Error — Multi-Line Batch', 'Request', 'All Users', '{"browseLinkPdf":"optional","nInvoice":"required","dateInvoice":"required","amount":"required","jobNumber":"required","typeCharge":"optional","differenceAmount":"optional","comment":"required"}'::jsonb),
  ('sc-200-145', 'Treasury', 'Customs Clearance Fee Error — Credit Offset', 'Query', 'All Users', '{"browseLinkPdf":"required","nInvoice":"required","dateInvoice":"required","amount":"required","jobNumber":"required","typeCharge":"optional","differenceAmount":"optional","comment":"required"}'::jsonb),
  ('sc-200-146', 'Intercompany', 'Customs Clearance Fee Error — Partial Hold', 'Query', 'All Users', '{"browseLinkPdf":"required","nInvoice":"required","dateInvoice":"required","amount":"required","jobNumber":"required","typeCharge":"optional","differenceAmount":"optional","comment":"required"}'::jsonb),
  ('sc-200-147', 'Invoice', 'Customs Clearance Fee Error — Repeat Supplier', 'Both', 'All Users', '{"browseLinkPdf":"optional","nInvoice":"required","dateInvoice":"required","amount":"required","jobNumber":"required","typeCharge":"optional","differenceAmount":"optional","comment":"required"}'::jsonb),
  ('sc-200-148', 'Pricing', 'Customs Clearance Fee Error — Key Account', 'Request', 'All Users', '{"browseLinkPdf":"required","nInvoice":"required","dateInvoice":"required","amount":"required","jobNumber":"required","typeCharge":"required","differenceAmount":"required","comment":"required"}'::jsonb),
  ('sc-200-149', 'Operations', 'Customs Clearance Fee Error — Intercompany', 'Query', 'All Users', '{"browseLinkPdf":"required","nInvoice":"required","dateInvoice":"required","amount":"required","jobNumber":"required","typeCharge":"required","differenceAmount":"optional","comment":"required"}'::jsonb),
  ('sc-200-150', 'Accounting', 'Customs Clearance Fee Error — Audit Sample', 'Draft', 'All Users', '{"browseLinkPdf":"required","nInvoice":"required","dateInvoice":"optional","amount":"required","jobNumber":"required","typeCharge":"optional","differenceAmount":"required","comment":"required"}'::jsonb),
  ('sc-200-151', 'Commercial', 'Wrong Billing Legal Entity — Standard', 'Query', 'All Users', '{"browseLinkPdf":"optional","nInvoice":"required","dateInvoice":"required","amount":"required","jobNumber":"required","typeCharge":"optional","differenceAmount":"optional","comment":"required"}'::jsonb),
  ('sc-200-152', 'Customs', 'Wrong Billing Legal Entity — Urgent >48h', 'Request', 'All Users', '{"browseLinkPdf":"required","nInvoice":"required","dateInvoice":"required","amount":"required","jobNumber":"optional","typeCharge":"optional","differenceAmount":"optional","comment":"required"}'::jsonb),
  ('sc-200-153', 'IT / EDI', 'Wrong Billing Legal Entity — High Value (>5k)', 'Both', 'All Users', '{"browseLinkPdf":"required","nInvoice":"required","dateInvoice":"required","amount":"required","jobNumber":"required","typeCharge":"optional","differenceAmount":"required","comment":"required"}'::jsonb),
  ('sc-200-154', 'Treasury', 'Wrong Billing Legal Entity — Multi-Line Batch', 'Query', 'All Users', '{"browseLinkPdf":"optional","nInvoice":"required","dateInvoice":"required","amount":"required","jobNumber":"optional","typeCharge":"optional","differenceAmount":"optional","comment":"required"}'::jsonb),
  ('sc-200-155', 'Intercompany', 'Wrong Billing Legal Entity — Credit Offset', 'Query', 'All Users', '{"browseLinkPdf":"required","nInvoice":"required","dateInvoice":"required","amount":"required","jobNumber":"required","typeCharge":"optional","differenceAmount":"optional","comment":"required"}'::jsonb),
  ('sc-200-156', 'Invoice', 'Wrong Billing Legal Entity — Partial Hold', 'Request', 'All Users', '{"browseLinkPdf":"required","nInvoice":"required","dateInvoice":"required","amount":"required","jobNumber":"optional","typeCharge":"optional","differenceAmount":"optional","comment":"required"}'::jsonb),
  ('sc-200-157', 'Pricing', 'Wrong Billing Legal Entity — Repeat Supplier', 'Query', 'All Users', '{"browseLinkPdf":"optional","nInvoice":"required","dateInvoice":"required","amount":"required","jobNumber":"required","typeCharge":"required","differenceAmount":"required","comment":"required"}'::jsonb),
  ('sc-200-158', 'Operations', 'Wrong Billing Legal Entity — Key Account', 'Query', 'All Users', '{"browseLinkPdf":"required","nInvoice":"required","dateInvoice":"required","amount":"required","jobNumber":"optional","typeCharge":"required","differenceAmount":"optional","comment":"required"}'::jsonb),
  ('sc-200-159', 'Accounting', 'Wrong Billing Legal Entity — Intercompany', 'Both', 'All Users', '{"browseLinkPdf":"required","nInvoice":"required","dateInvoice":"required","amount":"required","jobNumber":"required","typeCharge":"optional","differenceAmount":"required","comment":"required"}'::jsonb),
  ('sc-200-160', 'Compliance', 'Wrong Billing Legal Entity — Audit Sample', 'Draft', 'All Users', '{"browseLinkPdf":"required","nInvoice":"required","dateInvoice":"optional","amount":"required","jobNumber":"optional","typeCharge":"optional","differenceAmount":"optional","comment":"required"}'::jsonb),
  ('sc-200-161', 'Customs', 'Illegible Scanned PDF — Standard', 'Query', 'All Users', '{"browseLinkPdf":"optional","nInvoice":"required","dateInvoice":"required","amount":"required","jobNumber":"required","typeCharge":"optional","differenceAmount":"optional","comment":"required"}'::jsonb),
  ('sc-200-162', 'IT / EDI', 'Illegible Scanned PDF — Urgent >48h', 'Both', 'All Users', '{"browseLinkPdf":"required","nInvoice":"required","dateInvoice":"required","amount":"required","jobNumber":"required","typeCharge":"optional","differenceAmount":"optional","comment":"required"}'::jsonb),
  ('sc-200-163', 'Treasury', 'Illegible Scanned PDF — High Value (>5k)', 'Query', 'All Users', '{"browseLinkPdf":"required","nInvoice":"required","dateInvoice":"required","amount":"required","jobNumber":"required","typeCharge":"optional","differenceAmount":"required","comment":"required"}'::jsonb),
  ('sc-200-164', 'Intercompany', 'Illegible Scanned PDF — Multi-Line Batch', 'Request', 'All Users', '{"browseLinkPdf":"optional","nInvoice":"required","dateInvoice":"required","amount":"required","jobNumber":"required","typeCharge":"optional","differenceAmount":"optional","comment":"required"}'::jsonb),
  ('sc-200-165', 'Invoice', 'Illegible Scanned PDF — Credit Offset', 'Both', 'All Users', '{"browseLinkPdf":"required","nInvoice":"required","dateInvoice":"required","amount":"required","jobNumber":"required","typeCharge":"optional","differenceAmount":"optional","comment":"required"}'::jsonb),
  ('sc-200-166', 'Pricing', 'Illegible Scanned PDF — Partial Hold', 'Query', 'All Users', '{"browseLinkPdf":"required","nInvoice":"required","dateInvoice":"required","amount":"required","jobNumber":"required","typeCharge":"required","differenceAmount":"required","comment":"required"}'::jsonb),
  ('sc-200-167', 'Operations', 'Illegible Scanned PDF — Repeat Supplier', 'Query', 'All Users', '{"browseLinkPdf":"optional","nInvoice":"required","dateInvoice":"required","amount":"required","jobNumber":"required","typeCharge":"required","differenceAmount":"optional","comment":"required"}'::jsonb),
  ('sc-200-168', 'Accounting', 'Illegible Scanned PDF — Key Account', 'Request', 'All Users', '{"browseLinkPdf":"required","nInvoice":"required","dateInvoice":"required","amount":"required","jobNumber":"required","typeCharge":"optional","differenceAmount":"required","comment":"required"}'::jsonb),
  ('sc-200-169', 'Compliance', 'Illegible Scanned PDF — Intercompany', 'Query', 'All Users', '{"browseLinkPdf":"required","nInvoice":"required","dateInvoice":"required","amount":"required","jobNumber":"required","typeCharge":"optional","differenceAmount":"optional","comment":"required"}'::jsonb),
  ('sc-200-170', 'Commercial', 'Illegible Scanned PDF — Audit Sample', 'Draft', 'All Users', '{"browseLinkPdf":"required","nInvoice":"required","dateInvoice":"optional","amount":"required","jobNumber":"required","typeCharge":"optional","differenceAmount":"optional","comment":"required"}'::jsonb),
  ('sc-200-171', 'IT / EDI', 'Short Delivery Quantity — Standard', 'Both', 'All Users', '{"browseLinkPdf":"optional","nInvoice":"required","dateInvoice":"required","amount":"required","jobNumber":"required","typeCharge":"optional","differenceAmount":"optional","comment":"required"}'::jsonb),
  ('sc-200-172', 'Treasury', 'Short Delivery Quantity — Urgent >48h', 'Request', 'All Users', '{"browseLinkPdf":"required","nInvoice":"required","dateInvoice":"required","amount":"required","jobNumber":"optional","typeCharge":"optional","differenceAmount":"optional","comment":"required"}'::jsonb),
  ('sc-200-173', 'Intercompany', 'Short Delivery Quantity — High Value (>5k)', 'Query', 'All Users', '{"browseLinkPdf":"required","nInvoice":"required","dateInvoice":"required","amount":"required","jobNumber":"required","typeCharge":"optional","differenceAmount":"required","comment":"required"}'::jsonb),
  ('sc-200-174', 'Invoice', 'Short Delivery Quantity — Multi-Line Batch', 'Both', 'All Users', '{"browseLinkPdf":"optional","nInvoice":"required","dateInvoice":"required","amount":"required","jobNumber":"optional","typeCharge":"optional","differenceAmount":"optional","comment":"required"}'::jsonb),
  ('sc-200-175', 'Pricing', 'Short Delivery Quantity — Credit Offset', 'Query', 'All Users', '{"browseLinkPdf":"required","nInvoice":"required","dateInvoice":"required","amount":"required","jobNumber":"required","typeCharge":"required","differenceAmount":"required","comment":"required"}'::jsonb),
  ('sc-200-176', 'Operations', 'Short Delivery Quantity — Partial Hold', 'Request', 'All Users', '{"browseLinkPdf":"required","nInvoice":"required","dateInvoice":"required","amount":"required","jobNumber":"optional","typeCharge":"required","differenceAmount":"optional","comment":"required"}'::jsonb),
  ('sc-200-177', 'Accounting', 'Short Delivery Quantity — Repeat Supplier', 'Both', 'All Users', '{"browseLinkPdf":"optional","nInvoice":"required","dateInvoice":"required","amount":"required","jobNumber":"required","typeCharge":"optional","differenceAmount":"required","comment":"required"}'::jsonb),
  ('sc-200-178', 'Compliance', 'Short Delivery Quantity — Key Account', 'Query', 'All Users', '{"browseLinkPdf":"required","nInvoice":"required","dateInvoice":"required","amount":"required","jobNumber":"optional","typeCharge":"optional","differenceAmount":"optional","comment":"required"}'::jsonb),
  ('sc-200-179', 'Commercial', 'Short Delivery Quantity — Intercompany', 'Query', 'All Users', '{"browseLinkPdf":"required","nInvoice":"required","dateInvoice":"required","amount":"required","jobNumber":"required","typeCharge":"optional","differenceAmount":"optional","comment":"required"}'::jsonb),
  ('sc-200-180', 'Customs', 'Short Delivery Quantity — Audit Sample', 'Draft', 'All Users', '{"browseLinkPdf":"required","nInvoice":"required","dateInvoice":"optional","amount":"required","jobNumber":"optional","typeCharge":"optional","differenceAmount":"optional","comment":"required"}'::jsonb),
  ('sc-200-181', 'Treasury', 'Damaged Cargo Claim Offset — Standard', 'Query', 'All Users', '{"browseLinkPdf":"optional","nInvoice":"required","dateInvoice":"required","amount":"required","jobNumber":"required","typeCharge":"optional","differenceAmount":"optional","comment":"required"}'::jsonb),
  ('sc-200-182', 'Intercompany', 'Damaged Cargo Claim Offset — Urgent >48h', 'Query', 'All Users', '{"browseLinkPdf":"required","nInvoice":"required","dateInvoice":"required","amount":"required","jobNumber":"required","typeCharge":"optional","differenceAmount":"optional","comment":"required"}'::jsonb),
  ('sc-200-183', 'Invoice', 'Damaged Cargo Claim Offset — High Value (>5k)', 'Both', 'All Users', '{"browseLinkPdf":"required","nInvoice":"required","dateInvoice":"required","amount":"required","jobNumber":"required","typeCharge":"optional","differenceAmount":"required","comment":"required"}'::jsonb),
  ('sc-200-184', 'Pricing', 'Damaged Cargo Claim Offset — Multi-Line Batch', 'Request', 'All Users', '{"browseLinkPdf":"optional","nInvoice":"required","dateInvoice":"required","amount":"required","jobNumber":"required","typeCharge":"required","differenceAmount":"required","comment":"required"}'::jsonb),
  ('sc-200-185', 'Operations', 'Damaged Cargo Claim Offset — Credit Offset', 'Query', 'All Users', '{"browseLinkPdf":"required","nInvoice":"required","dateInvoice":"required","amount":"required","jobNumber":"required","typeCharge":"required","differenceAmount":"optional","comment":"required"}'::jsonb),
  ('sc-200-186', 'Accounting', 'Damaged Cargo Claim Offset — Partial Hold', 'Both', 'All Users', '{"browseLinkPdf":"required","nInvoice":"required","dateInvoice":"required","amount":"required","jobNumber":"required","typeCharge":"optional","differenceAmount":"required","comment":"required"}'::jsonb),
  ('sc-200-187', 'Compliance', 'Damaged Cargo Claim Offset — Repeat Supplier', 'Query', 'All Users', '{"browseLinkPdf":"optional","nInvoice":"required","dateInvoice":"required","amount":"required","jobNumber":"required","typeCharge":"optional","differenceAmount":"optional","comment":"required"}'::jsonb),
  ('sc-200-188', 'Commercial', 'Damaged Cargo Claim Offset — Key Account', 'Request', 'All Users', '{"browseLinkPdf":"required","nInvoice":"required","dateInvoice":"required","amount":"required","jobNumber":"required","typeCharge":"optional","differenceAmount":"optional","comment":"required"}'::jsonb),
  ('sc-200-189', 'Customs', 'Damaged Cargo Claim Offset — Intercompany', 'Both', 'All Users', '{"browseLinkPdf":"required","nInvoice":"required","dateInvoice":"required","amount":"required","jobNumber":"required","typeCharge":"optional","differenceAmount":"optional","comment":"required"}'::jsonb),
  ('sc-200-190', 'IT / EDI', 'Damaged Cargo Claim Offset — Audit Sample', 'Draft', 'All Users', '{"browseLinkPdf":"required","nInvoice":"required","dateInvoice":"optional","amount":"required","jobNumber":"required","typeCharge":"optional","differenceAmount":"optional","comment":"required"}'::jsonb),
  ('sc-200-191', 'Intercompany', 'Late Delivery Penalty — Standard', 'Query', 'All Users', '{"browseLinkPdf":"optional","nInvoice":"required","dateInvoice":"required","amount":"required","jobNumber":"required","typeCharge":"optional","differenceAmount":"optional","comment":"required"}'::jsonb),
  ('sc-200-192', 'Invoice', 'Late Delivery Penalty — Urgent >48h', 'Request', 'All Users', '{"browseLinkPdf":"required","nInvoice":"required","dateInvoice":"required","amount":"required","jobNumber":"optional","typeCharge":"optional","differenceAmount":"optional","comment":"required"}'::jsonb),
  ('sc-200-193', 'Pricing', 'Late Delivery Penalty — High Value (>5k)', 'Query', 'All Users', '{"browseLinkPdf":"required","nInvoice":"required","dateInvoice":"required","amount":"required","jobNumber":"required","typeCharge":"required","differenceAmount":"required","comment":"required"}'::jsonb),
  ('sc-200-194', 'Operations', 'Late Delivery Penalty — Multi-Line Batch', 'Query', 'All Users', '{"browseLinkPdf":"optional","nInvoice":"required","dateInvoice":"required","amount":"required","jobNumber":"optional","typeCharge":"required","differenceAmount":"optional","comment":"required"}'::jsonb),
  ('sc-200-195', 'Accounting', 'Late Delivery Penalty — Credit Offset', 'Both', 'All Users', '{"browseLinkPdf":"required","nInvoice":"required","dateInvoice":"required","amount":"required","jobNumber":"required","typeCharge":"optional","differenceAmount":"required","comment":"required"}'::jsonb),
  ('sc-200-196', 'Compliance', 'Late Delivery Penalty — Partial Hold', 'Request', 'All Users', '{"browseLinkPdf":"required","nInvoice":"required","dateInvoice":"required","amount":"required","jobNumber":"optional","typeCharge":"optional","differenceAmount":"optional","comment":"required"}'::jsonb),
  ('sc-200-197', 'Commercial', 'Late Delivery Penalty — Repeat Supplier', 'Query', 'All Users', '{"browseLinkPdf":"optional","nInvoice":"required","dateInvoice":"required","amount":"required","jobNumber":"required","typeCharge":"optional","differenceAmount":"optional","comment":"required"}'::jsonb),
  ('sc-200-198', 'Customs', 'Late Delivery Penalty — Key Account', 'Both', 'All Users', '{"browseLinkPdf":"required","nInvoice":"required","dateInvoice":"required","amount":"required","jobNumber":"optional","typeCharge":"optional","differenceAmount":"optional","comment":"required"}'::jsonb),
  ('sc-200-199', 'IT / EDI', 'Late Delivery Penalty — Intercompany', 'Query', 'All Users', '{"browseLinkPdf":"required","nInvoice":"required","dateInvoice":"required","amount":"required","jobNumber":"required","typeCharge":"optional","differenceAmount":"optional","comment":"required"}'::jsonb),
  ('sc-200-200', 'Treasury', 'Late Delivery Penalty — Audit Sample', 'Draft', 'All Users', '{"browseLinkPdf":"required","nInvoice":"required","dateInvoice":"optional","amount":"required","jobNumber":"optional","typeCharge":"optional","differenceAmount":"optional","comment":"required"}'::jsonb)
ON CONFLICT (id) DO NOTHING;

-- 11. Force PostgREST to reload schema cache immediately
NOTIFY pgrst, 'reload schema';
