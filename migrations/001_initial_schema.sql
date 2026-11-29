-- LEGOMARK GST SMART — PostgreSQL Initial Schema Migration (Coolify Self-Hosted)
-- Run against external PostgreSQL instance configured via DATABASE_URL

CREATE EXTENSION IF NOT EXISTS "pgcrypto";

CREATE TABLE IF NOT EXISTS users (
  id UUID PRIMARY KEY DEFAULT gen_random_uuid(),
  name TEXT NOT NULL,
  email TEXT NOT NULL UNIQUE,
  role TEXT NOT NULL CHECK (role IN ('admin', 'staff')),
  password_hash TEXT NOT NULL,
  active BOOLEAN NOT NULL DEFAULT TRUE,
  created_at TIMESTAMPTZ NOT NULL DEFAULT NOW(),
  updated_at TIMESTAMPTZ NOT NULL DEFAULT NOW()
);

CREATE TABLE IF NOT EXISTS clients (
  id UUID PRIMARY KEY DEFAULT gen_random_uuid(),
  name TEXT NOT NULL,
  gstin VARCHAR(15) NOT NULL,
  state_code VARCHAR(2) NOT NULL,
  default_financial_year TEXT NOT NULL,
  default_return_period TEXT NOT NULL,
  notes TEXT,
  created_by UUID REFERENCES users(id) ON DELETE SET NULL,
  created_at TIMESTAMPTZ NOT NULL DEFAULT NOW(),
  updated_at TIMESTAMPTZ NOT NULL DEFAULT NOW()
);

CREATE INDEX IF NOT EXISTS idx_clients_gstin ON clients(gstin);

CREATE TABLE IF NOT EXISTS staff_client_assignments (
  user_id UUID NOT NULL REFERENCES users(id) ON DELETE CASCADE,
  client_id UUID NOT NULL REFERENCES clients(id) ON DELETE CASCADE,
  assigned_at TIMESTAMPTZ NOT NULL DEFAULT NOW(),
  PRIMARY KEY (user_id, client_id)
);

CREATE TABLE IF NOT EXISTS document_batches (
  id UUID PRIMARY KEY DEFAULT gen_random_uuid(),
  client_id UUID NOT NULL REFERENCES clients(id) ON DELETE CASCADE,
  category TEXT NOT NULL CHECK (category IN ('sales', 'purchase')),
  financial_year TEXT NOT NULL,
  return_period TEXT NOT NULL,
  original_filename TEXT NOT NULL,
  stored_file_path TEXT NOT NULL,
  file_size_bytes BIGINT NOT NULL,
  page_count INTEGER NOT NULL DEFAULT 0,
  status TEXT NOT NULL CHECK (status IN ('processing', 'completed', 'failed')),
  error_message TEXT,
  invoice_count INTEGER NOT NULL DEFAULT 0,
  uploaded_by UUID REFERENCES users(id) ON DELETE SET NULL,
  created_at TIMESTAMPTZ NOT NULL DEFAULT NOW(),
  updated_at TIMESTAMPTZ NOT NULL DEFAULT NOW()
);

CREATE INDEX IF NOT EXISTS idx_batches_client_period ON document_batches(client_id, financial_year, return_period);

CREATE TABLE IF NOT EXISTS extracted_invoices (
  id UUID PRIMARY KEY DEFAULT gen_random_uuid(),
  batch_id UUID NOT NULL REFERENCES document_batches(id) ON DELETE CASCADE,
  client_id UUID NOT NULL REFERENCES clients(id) ON DELETE CASCADE,
  category TEXT NOT NULL CHECK (category IN ('sales', 'purchase')),
  financial_year TEXT NOT NULL,
  return_period TEXT NOT NULL,
  page_start INTEGER NOT NULL,
  page_end INTEGER NOT NULL,
  doc_type TEXT NOT NULL CHECK (doc_type IN ('Invoice', 'Credit Note', 'Debit Note')),
  invoice_number TEXT NOT NULL,
  normalized_invoice_no TEXT NOT NULL,
  invoice_date TEXT NOT NULL,
  supplier_name TEXT NOT NULL DEFAULT '',
  supplier_gstin VARCHAR(15) NOT NULL DEFAULT '',
  receiver_name TEXT NOT NULL DEFAULT '',
  receiver_gstin VARCHAR(15) NOT NULL DEFAULT '',
  ship_to_name TEXT NOT NULL DEFAULT '',
  ship_to_gstin VARCHAR(15) NOT NULL DEFAULT '',
  place_of_supply TEXT NOT NULL DEFAULT '',
  tax_treatment TEXT NOT NULL CHECK (tax_treatment IN ('intra', 'inter', 'unknown')),
  reverse_charge BOOLEAN NOT NULL DEFAULT FALSE,
  additional_charges NUMERIC(14, 2) NOT NULL DEFAULT 0,
  discount_total NUMERIC(14, 2) NOT NULL DEFAULT 0,
  round_off NUMERIC(14, 2) NOT NULL DEFAULT 0,
  ai_taxable_total NUMERIC(14, 2) NOT NULL DEFAULT 0,
  ai_cgst_total NUMERIC(14, 2) NOT NULL DEFAULT 0,
  ai_sgst_total NUMERIC(14, 2) NOT NULL DEFAULT 0,
  ai_igst_total NUMERIC(14, 2) NOT NULL DEFAULT 0,
  ai_cess_total NUMERIC(14, 2) NOT NULL DEFAULT 0,
  ai_invoice_total NUMERIC(14, 2) NOT NULL DEFAULT 0,
  computed_taxable_total NUMERIC(14, 2) NOT NULL DEFAULT 0,
  computed_cgst_total NUMERIC(14, 2) NOT NULL DEFAULT 0,
  computed_sgst_total NUMERIC(14, 2) NOT NULL DEFAULT 0,
  computed_igst_total NUMERIC(14, 2) NOT NULL DEFAULT 0,
  computed_cess_total NUMERIC(14, 2) NOT NULL DEFAULT 0,
  computed_invoice_total NUMERIC(14, 2) NOT NULL DEFAULT 0,
  validation_issues JSONB NOT NULL DEFAULT '[]'::jsonb,
  review_status TEXT NOT NULL CHECK (review_status IN ('Verified', 'Needs Review', 'Error')),
  human_verified BOOLEAN NOT NULL DEFAULT FALSE,
  verified_by UUID REFERENCES users(id) ON DELETE SET NULL,
  verified_at TIMESTAMPTZ,
  notes TEXT,
  created_at TIMESTAMPTZ NOT NULL DEFAULT NOW(),
  updated_at TIMESTAMPTZ NOT NULL DEFAULT NOW()
);

CREATE INDEX IF NOT EXISTS idx_invoices_client_cat_fy ON extracted_invoices(client_id, category, financial_year);
CREATE INDEX IF NOT EXISTS idx_invoices_norm_no ON extracted_invoices(client_id, normalized_invoice_no);

CREATE TABLE IF NOT EXISTS invoice_line_items (
  id UUID PRIMARY KEY DEFAULT gen_random_uuid(),
  invoice_id UUID NOT NULL REFERENCES extracted_invoices(id) ON DELETE CASCADE,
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

CREATE INDEX IF NOT EXISTS idx_items_invoice_id ON invoice_line_items(invoice_id);

CREATE TABLE IF NOT EXISTS busy_exports (
  id UUID PRIMARY KEY DEFAULT gen_random_uuid(),
  client_id UUID NOT NULL REFERENCES clients(id) ON DELETE CASCADE,
  category TEXT NOT NULL CHECK (category IN ('sales', 'purchase')),
  financial_year TEXT NOT NULL,
  return_period TEXT NOT NULL,
  filename TEXT NOT NULL,
  stored_file_path TEXT NOT NULL,
  invoice_count INTEGER NOT NULL,
  row_count INTEGER NOT NULL,
  generated_by UUID REFERENCES users(id) ON DELETE SET NULL,
  created_at TIMESTAMPTZ NOT NULL DEFAULT NOW()
);

CREATE TABLE IF NOT EXISTS reconciliation_runs (
  id UUID PRIMARY KEY DEFAULT gen_random_uuid(),
  client_id UUID NOT NULL REFERENCES clients(id) ON DELETE CASCADE,
  financial_year TEXT NOT NULL,
  return_period TEXT NOT NULL,
  books_filename TEXT NOT NULL,
  books_stored_path TEXT NOT NULL,
  ims_filename TEXT NOT NULL,
  ims_stored_path TEXT NOT NULL,
  report_filename TEXT NOT NULL,
  report_stored_path TEXT NOT NULL,
  summary JSONB NOT NULL,
  created_by UUID REFERENCES users(id) ON DELETE SET NULL,
  created_at TIMESTAMPTZ NOT NULL DEFAULT NOW()
);

CREATE TABLE IF NOT EXISTS reconciliation_rows (
  id UUID PRIMARY KEY DEFAULT gen_random_uuid(),
  run_id UUID NOT NULL REFERENCES reconciliation_runs(id) ON DELETE CASCADE,
  status TEXT NOT NULL,
  match_score INTEGER NOT NULL DEFAULT 0,
  reason TEXT NOT NULL,
  supplier_gstin VARCHAR(15) NOT NULL,
  supplier_name TEXT NOT NULL DEFAULT '',
  invoice_number TEXT NOT NULL DEFAULT '',
  book_record JSONB,
  ims_record JSONB,
  diff_taxable NUMERIC(14, 2) NOT NULL DEFAULT 0,
  diff_cgst NUMERIC(14, 2) NOT NULL DEFAULT 0,
  diff_sgst NUMERIC(14, 2) NOT NULL DEFAULT 0,
  diff_igst NUMERIC(14, 2) NOT NULL DEFAULT 0,
  diff_cess NUMERIC(14, 2) NOT NULL DEFAULT 0,
  diff_invoice_value NUMERIC(14, 2) NOT NULL DEFAULT 0
);

CREATE INDEX IF NOT EXISTS idx_recon_rows_run_id ON reconciliation_rows(run_id);

CREATE TABLE IF NOT EXISTS app_settings (
  id INTEGER PRIMARY KEY DEFAULT 1 CHECK (id = 1),
  company_name TEXT NOT NULL DEFAULT 'LEGOMARK INDIA',
  default_round_off_tolerance NUMERIC(6, 2) NOT NULL DEFAULT 1.00,
  backup_retention_days INTEGER NOT NULL DEFAULT 365,
  updated_at TIMESTAMPTZ NOT NULL DEFAULT NOW()
);
