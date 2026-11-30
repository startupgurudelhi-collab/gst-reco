-- LEGOMARK GST SMART — Additive, Non-Destructive GSTR-1 Preparation & Credit/Debit Note Schema
-- Safe & repeatable on every startup; never drops tables or deletes existing records.

-- 1. Safely widen document_batches.category check constraint to support credit_note and debit_note batches
DO $$
DECLARE
  con_name TEXT;
BEGIN
  FOR con_name IN
    SELECT c.conname
    FROM pg_constraint c
    JOIN pg_class t ON c.conrelid = t.oid
    WHERE t.relname = 'document_batches'
      AND c.contype = 'c'
      AND pg_get_constraintdef(c.oid) ILIKE '%category%'
  LOOP
    EXECUTE format('ALTER TABLE document_batches DROP CONSTRAINT %I', con_name);
  END LOOP;

  ALTER TABLE document_batches
    ADD CONSTRAINT document_batches_category_check
    CHECK (category IN ('sales', 'purchase', 'credit_note', 'debit_note'));
EXCEPTION
  WHEN duplicate_object THEN NULL;
END $$;

ALTER TABLE document_batches
  ADD COLUMN IF NOT EXISTS processed_pages INTEGER NOT NULL DEFAULT 0,
  ADD COLUMN IF NOT EXISTS processing_stage TEXT;

-- 2. Optional GSTR-1 classification metadata on existing extracted_invoices (additive only)
ALTER TABLE extracted_invoices
  ADD COLUMN IF NOT EXISTS gstr1_supply_type TEXT,
  ADD COLUMN IF NOT EXISTS ecommerce_gstin TEXT,
  ADD COLUMN IF NOT EXISTS applicable_tax_rate_pct NUMERIC(6, 2);

-- 3. Configurable effective-date-aware GSTR-1 rules in app_settings
ALTER TABLE app_settings
  ADD COLUMN IF NOT EXISTS gstr1_rules JSONB;

-- 4. Master Admin official GSTR-1 Excel templates (versioned, historical versions retained)
CREATE TABLE IF NOT EXISTS gstr1_templates (
  id UUID PRIMARY KEY DEFAULT gen_random_uuid(),
  filename TEXT NOT NULL,
  version TEXT NOT NULL,
  stored_file_path TEXT NOT NULL,
  file_size_bytes BIGINT NOT NULL,
  status TEXT NOT NULL CHECK (status IN ('active', 'inactive')),
  validated_sheets JSONB NOT NULL DEFAULT '[]'::jsonb,
  validation_summary JSONB NOT NULL DEFAULT '{}'::jsonb,
  uploaded_by UUID REFERENCES users(id) ON DELETE SET NULL,
  uploaded_at TIMESTAMPTZ NOT NULL DEFAULT NOW(),
  activated_at TIMESTAMPTZ,
  deactivated_at TIMESTAMPTZ
);

CREATE INDEX IF NOT EXISTS idx_gstr1_templates_status ON gstr1_templates(status);

-- 5. Historical GSTR-1 Excel exports generated per client & return period (immutable once created)
CREATE TABLE IF NOT EXISTS gstr1_exports (
  id UUID PRIMARY KEY DEFAULT gen_random_uuid(),
  client_id UUID NOT NULL REFERENCES clients(id) ON DELETE CASCADE,
  financial_year TEXT NOT NULL,
  return_period TEXT NOT NULL,
  template_id UUID REFERENCES gstr1_templates(id) ON DELETE SET NULL,
  template_version TEXT NOT NULL,
  filename TEXT NOT NULL,
  stored_file_path TEXT NOT NULL,
  summary JSONB NOT NULL DEFAULT '{}'::jsonb,
  generated_by UUID REFERENCES users(id) ON DELETE SET NULL,
  created_at TIMESTAMPTZ NOT NULL DEFAULT NOW()
);

CREATE INDEX IF NOT EXISTS idx_gstr1_exports_client_period ON gstr1_exports(client_id, financial_year, return_period);

-- 6. Separate transaction table for Credit Notes and Debit Notes (never treated as normal sales invoices)
CREATE TABLE IF NOT EXISTS credit_debit_notes (
  id UUID PRIMARY KEY DEFAULT gen_random_uuid(),
  batch_id UUID NOT NULL REFERENCES document_batches(id) ON DELETE CASCADE,
  client_id UUID NOT NULL REFERENCES clients(id) ON DELETE CASCADE,
  note_type TEXT NOT NULL CHECK (note_type IN ('Credit Note', 'Debit Note')),
  financial_year TEXT NOT NULL,
  return_period TEXT NOT NULL,
  page_start INTEGER NOT NULL DEFAULT 1,
  page_end INTEGER NOT NULL DEFAULT 1,
  note_number TEXT NOT NULL,
  normalized_note_no TEXT NOT NULL,
  note_date TEXT NOT NULL,
  original_invoice_number TEXT NOT NULL DEFAULT '',
  original_invoice_date TEXT NOT NULL DEFAULT '',
  note_reason TEXT NOT NULL DEFAULT '',
  supplier_name TEXT NOT NULL DEFAULT '',
  supplier_gstin TEXT NOT NULL DEFAULT '',
  receiver_name TEXT NOT NULL DEFAULT '',
  receiver_gstin TEXT NOT NULL DEFAULT '',
  place_of_supply TEXT NOT NULL DEFAULT '',
  supply_classification TEXT NOT NULL DEFAULT 'auto',
  tax_treatment TEXT NOT NULL CHECK (tax_treatment IN ('intra', 'inter', 'unknown')),
  reverse_charge BOOLEAN NOT NULL DEFAULT FALSE,
  pre_gst BOOLEAN NOT NULL DEFAULT FALSE,
  additional_charges NUMERIC(14, 2) NOT NULL DEFAULT 0,
  discount_total NUMERIC(14, 2) NOT NULL DEFAULT 0,
  round_off NUMERIC(14, 2) NOT NULL DEFAULT 0,
  ai_taxable_total NUMERIC(14, 2) NOT NULL DEFAULT 0,
  ai_cgst_total NUMERIC(14, 2) NOT NULL DEFAULT 0,
  ai_sgst_total NUMERIC(14, 2) NOT NULL DEFAULT 0,
  ai_igst_total NUMERIC(14, 2) NOT NULL DEFAULT 0,
  ai_cess_total NUMERIC(14, 2) NOT NULL DEFAULT 0,
  ai_note_total NUMERIC(14, 2) NOT NULL DEFAULT 0,
  computed_taxable_total NUMERIC(14, 2) NOT NULL DEFAULT 0,
  computed_cgst_total NUMERIC(14, 2) NOT NULL DEFAULT 0,
  computed_sgst_total NUMERIC(14, 2) NOT NULL DEFAULT 0,
  computed_igst_total NUMERIC(14, 2) NOT NULL DEFAULT 0,
  computed_cess_total NUMERIC(14, 2) NOT NULL DEFAULT 0,
  computed_note_total NUMERIC(14, 2) NOT NULL DEFAULT 0,
  validation_issues JSONB NOT NULL DEFAULT '[]'::jsonb,
  review_status TEXT NOT NULL CHECK (review_status IN ('Verified', 'Needs Review', 'Error')),
  human_verified BOOLEAN NOT NULL DEFAULT FALSE,
  verified_by UUID REFERENCES users(id) ON DELETE SET NULL,
  verified_at TIMESTAMPTZ,
  notes TEXT,
  created_at TIMESTAMPTZ NOT NULL DEFAULT NOW(),
  updated_at TIMESTAMPTZ NOT NULL DEFAULT NOW()
);

CREATE INDEX IF NOT EXISTS idx_cdn_client_period ON credit_debit_notes(client_id, financial_year, return_period);
CREATE INDEX IF NOT EXISTS idx_cdn_norm_no ON credit_debit_notes(client_id, normalized_note_no);

CREATE TABLE IF NOT EXISTS credit_debit_note_items (
  id UUID PRIMARY KEY DEFAULT gen_random_uuid(),
  note_id UUID NOT NULL REFERENCES credit_debit_notes(id) ON DELETE CASCADE,
  sl_no INTEGER NOT NULL,
  description TEXT NOT NULL,
  hsn_code TEXT NOT NULL DEFAULT '',
  quantity NUMERIC(14, 4) NOT NULL DEFAULT 1,
  units TEXT NOT NULL DEFAULT 'NOS',
  rate NUMERIC(14, 2) NOT NULL DEFAULT 0,
  discount NUMERIC(14, 2) NOT NULL DEFAULT 0,
  taxable_value NUMERIC(14, 2) NOT NULL DEFAULT 0,
  gst_rate NUMERIC(6, 2) NOT NULL DEFAULT 0,
  cgst_rate NUMERIC(6, 2) NOT NULL DEFAULT 0,
  cgst_amount NUMERIC(14, 2) NOT NULL DEFAULT 0,
  sgst_rate NUMERIC(6, 2) NOT NULL DEFAULT 0,
  sgst_amount NUMERIC(14, 2) NOT NULL DEFAULT 0,
  igst_rate NUMERIC(6, 2) NOT NULL DEFAULT 0,
  igst_amount NUMERIC(14, 2) NOT NULL DEFAULT 0,
  cess_amount NUMERIC(14, 2) NOT NULL DEFAULT 0,
  line_total NUMERIC(14, 2) NOT NULL DEFAULT 0
);

CREATE INDEX IF NOT EXISTS idx_cdn_items_note_id ON credit_debit_note_items(note_id);
