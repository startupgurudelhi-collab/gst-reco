-- LEGOMARK GST SMART — Additive, Non-Destructive PostgreSQL Persistence Hardening
-- Safe & repeatable on every startup; never drops tables or deletes existing data.

ALTER TABLE document_batches
  ADD COLUMN IF NOT EXISTS model_used TEXT,
  ADD COLUMN IF NOT EXISTS attempted_model TEXT,
  ADD COLUMN IF NOT EXISTS alternative_model TEXT;

ALTER TABLE reconciliation_runs
  ADD COLUMN IF NOT EXISTS portal_format TEXT;

ALTER TABLE reconciliation_rows
  ADD COLUMN IF NOT EXISTS row_order INTEGER NOT NULL DEFAULT 0;

-- Widen fixed-length GSTIN/state columns to TEXT so imperfect OCR/Excel values
-- flagged for human review are persisted safely without string-truncation errors.
ALTER TABLE clients
  ALTER COLUMN gstin TYPE TEXT,
  ALTER COLUMN state_code TYPE TEXT;

ALTER TABLE extracted_invoices
  ALTER COLUMN supplier_gstin TYPE TEXT,
  ALTER COLUMN receiver_gstin TYPE TEXT,
  ALTER COLUMN ship_to_gstin TYPE TEXT;

ALTER TABLE reconciliation_rows
  ALTER COLUMN supplier_gstin TYPE TEXT;

-- Persistent revoked-token tracking across restarts
CREATE TABLE IF NOT EXISTS revoked_tokens (
  jti TEXT PRIMARY KEY,
  expires_at TIMESTAMPTZ NOT NULL
);

CREATE INDEX IF NOT EXISTS idx_revoked_tokens_expires ON revoked_tokens(expires_at);

-- Ensure singleton app_settings row exists without overwriting existing settings
INSERT INTO app_settings (id, company_name, default_round_off_tolerance, backup_retention_days)
VALUES (1, 'LEGOMARK INDIA', 1.00, 365)
ON CONFLICT (id) DO NOTHING;
