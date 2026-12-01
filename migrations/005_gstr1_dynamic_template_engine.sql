-- LEGOMARK GST SMART — Additive, Idempotent Dynamic GSTR-1 Template Engine Schema
-- Safe & repeatable on every startup; never drops tables or deletes existing records.

-- 1. Safely widen gstr1_templates.status check constraint to support draft, active, and inactive lifecycle states
DO $$
DECLARE
  con_name TEXT;
BEGIN
  FOR con_name IN
    SELECT c.conname
    FROM pg_constraint c
    JOIN pg_class t ON c.conrelid = t.oid
    WHERE t.relname = 'gstr1_templates'
      AND c.contype = 'c'
      AND pg_get_constraintdef(c.oid) ILIKE '%status%'
  LOOP
    EXECUTE format('ALTER TABLE gstr1_templates DROP CONSTRAINT %I', con_name);
  END LOOP;

  ALTER TABLE gstr1_templates
    ADD CONSTRAINT gstr1_templates_status_check
    CHECK (status IN ('draft', 'active', 'inactive'));
EXCEPTION
  WHEN duplicate_object THEN NULL;
END $$;

-- 2. Add dynamic OOXML workbook discovery, mapping configuration, compatibility report, and audit metadata
ALTER TABLE gstr1_templates
  ADD COLUMN IF NOT EXISTS schema_version INTEGER NOT NULL DEFAULT 1,
  ADD COLUMN IF NOT EXISTS structure_fingerprint TEXT,
  ADD COLUMN IF NOT EXISTS discovered_schema JSONB,
  ADD COLUMN IF NOT EXISTS mapping_config JSONB,
  ADD COLUMN IF NOT EXISTS compatibility_report JSONB,
  ADD COLUMN IF NOT EXISTS compared_against_template_id UUID REFERENCES gstr1_templates(id) ON DELETE SET NULL,
  ADD COLUMN IF NOT EXISTS mapping_updated_by UUID REFERENCES users(id) ON DELETE SET NULL,
  ADD COLUMN IF NOT EXISTS mapping_updated_at TIMESTAMPTZ;

CREATE INDEX IF NOT EXISTS idx_gstr1_templates_fingerprint
  ON gstr1_templates(structure_fingerprint);

-- 3. Optional frozen mapping snapshot on historical gstr1_exports (additive only)
ALTER TABLE gstr1_exports
  ADD COLUMN IF NOT EXISTS mapping_snapshot JSONB;
