-- LEGOMARK GST SMART
-- Migration 004: Tax discrepancy resolution audit trail, immutable original extracted snapshots,
-- On Hold invoice review status, and large-PDF chunk progress persistence.
-- Additive and idempotent: never drops tables or truncates existing records.

ALTER TABLE document_batches
  ADD COLUMN IF NOT EXISTS chunk_states JSONB NOT NULL DEFAULT '[]'::jsonb;

ALTER TABLE extracted_invoices
  ADD COLUMN IF NOT EXISTS original_extracted_snapshot JSONB,
  ADD COLUMN IF NOT EXISTS tax_discrepancy_resolution JSONB,
  ADD COLUMN IF NOT EXISTS resolution_history JSONB NOT NULL DEFAULT '[]'::jsonb;

DO $$
DECLARE
  constraint_name TEXT;
BEGIN
  SELECT c.conname INTO constraint_name
  FROM pg_constraint c
  JOIN pg_class t ON c.conrelid = t.oid
  WHERE t.relname = 'extracted_invoices'
    AND c.contype = 'c'
    AND pg_get_constraintdef(c.oid) ILIKE '%review_status%'
  LIMIT 1;

  IF constraint_name IS NOT NULL THEN
    EXECUTE format('ALTER TABLE extracted_invoices DROP CONSTRAINT %I', constraint_name);
  END IF;

  ALTER TABLE extracted_invoices
    ADD CONSTRAINT extracted_invoices_review_status_check
    CHECK (review_status IN ('Verified', 'Needs Review', 'Error', 'On Hold'));
EXCEPTION
  WHEN duplicate_object THEN
    NULL;
END $$;
