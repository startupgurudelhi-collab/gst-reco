import assert from 'node:assert/strict';
import crypto from 'node:crypto';
import { EventEmitter } from 'node:events';
import fs from 'node:fs/promises';
import http from 'node:http';
import os from 'node:os';
import path from 'node:path';
import type { AddressInfo } from 'node:net';
import ExcelJS from 'exceljs';
import type {
  ClientRecord,
  DocumentBatch,
  ExtractedInvoice,
  ReconciliationRun,
  UserRecord,
} from '../src/shared/types.ts';
import type { PgClientLike, PgPoolLike, PgQueryResult } from '../src/server/pgStore.ts';

/**
 * Lightweight relational in-memory PostgreSQL executor that validates parameterized SQL
 * and persists rows across simulated server/container restarts.
 */
class MockPersistentPgPool implements PgPoolLike {
  migrations = new Set<string>();
  users = new Map<string, Record<string, unknown>>();
  assignments = new Map<string, { user_id: string; client_id: string; assigned_at: string }>();
  clients = new Map<string, Record<string, unknown>>();
  batches = new Map<string, Record<string, unknown>>();
  invoices = new Map<string, Record<string, unknown>>();
  lineItems = new Map<string, Record<string, unknown>>();
  exports = new Map<string, Record<string, unknown>>();
  reconRuns = new Map<string, Record<string, unknown>>();
  reconRows = new Map<string, Record<string, unknown>>();
  notes = new Map<string, Record<string, unknown>>();
  noteItems = new Map<string, Record<string, unknown>>();
  gstr1Templates = new Map<string, Record<string, unknown>>();
  gstr1Exports = new Map<string, Record<string, unknown>>();
  settings: Record<string, unknown> = {
    id: 1,
    company_name: 'LEGOMARK INDIA',
    default_round_off_tolerance: '1.00',
    backup_retention_days: 365,
    gstr1_rules: null,
    updated_at: new Date().toISOString(),
  };
  executedStatements: string[] = [];
  failSelect1 = false;
  failNextGstr1TemplateInsert = false;

  async query<T = Record<string, unknown>>(
    text: string,
    values: unknown[] = []
  ): Promise<PgQueryResult<T>> {
    const sql = text.trim();
    const norm = sql.replace(/\s+/g, ' ');
    this.executedStatements.push(norm);

    if (/^SELECT 1$/i.test(norm)) {
      if (this.failSelect1) {
        throw new Error('terminating connection due to administrator command');
      }
      return { rows: [{ '?column?': 1 } as unknown as T] };
    }
    if (/^(BEGIN|COMMIT|ROLLBACK)$/i.test(norm)) return { rows: [] };
    if (/^SELECT pg_advisory_xact_lock\(/i.test(norm)) return { rows: [] };
    if (/^CREATE TABLE IF NOT EXISTS schema_migrations/i.test(norm)) return { rows: [] };

    // Migration SQL files (verify non-destructive — never DROP or TRUNCATE)
    if (/^--\s*LEGOMARK GST SMART/i.test(norm)) {
      assert.ok(!/\bDROP\s+TABLE\b/i.test(norm), 'Migrations must never drop tables');
      assert.ok(!/\bTRUNCATE\b/i.test(norm), 'Migrations must never truncate tables');
      return { rows: [] };
    }

    if (/^SELECT version FROM schema_migrations/i.test(norm)) {
      const rows = [...this.migrations].sort().map((version) => ({ version }));
      return { rows: rows as unknown as T[] };
    }
    if (/^INSERT INTO schema_migrations/i.test(norm)) {
      this.migrations.add(String(values[0]));
      return { rows: [] };
    }

    // SELECT queries
    if (/^SELECT \* FROM users/i.test(norm)) return { rows: [...this.users.values()] as T[] };
    if (/^SELECT user_id, client_id FROM staff_client_assignments/i.test(norm)) {
      return { rows: [...this.assignments.values()] as unknown as T[] };
    }
    if (/^SELECT \* FROM clients/i.test(norm)) return { rows: [...this.clients.values()] as T[] };
    if (/^SELECT \* FROM document_batches/i.test(norm)) {
      return { rows: [...this.batches.values()] as T[] };
    }
    if (/^SELECT \* FROM extracted_invoices/i.test(norm)) {
      return { rows: [...this.invoices.values()] as T[] };
    }
    if (/^SELECT \* FROM invoice_line_items/i.test(norm)) {
      const rows = [...this.lineItems.values()].sort(
        (a, b) => Number(a.sl_no) - Number(b.sl_no)
      );
      return { rows: rows as T[] };
    }
    if (/^SELECT \* FROM busy_exports/i.test(norm)) {
      return { rows: [...this.exports.values()] as T[] };
    }
    if (/^SELECT \* FROM reconciliation_runs/i.test(norm)) {
      return { rows: [...this.reconRuns.values()] as T[] };
    }
    if (/^SELECT \* FROM reconciliation_rows/i.test(norm)) {
      const rows = [...this.reconRows.values()].sort(
        (a, b) => Number(a.row_order) - Number(b.row_order)
      );
      return { rows: rows as T[] };
    }
    if (/^SELECT \* FROM credit_debit_notes/i.test(norm)) {
      return { rows: [...this.notes.values()] as T[] };
    }
    if (/^SELECT \* FROM credit_debit_note_items/i.test(norm)) {
      const rows = [...this.noteItems.values()].sort(
        (a, b) => Number(a.sl_no) - Number(b.sl_no)
      );
      return { rows: rows as T[] };
    }
    if (/^SELECT \* FROM gstr1_templates/i.test(norm)) {
      return { rows: [...this.gstr1Templates.values()] as T[] };
    }
    if (/^SELECT \* FROM gstr1_exports/i.test(norm)) {
      return { rows: [...this.gstr1Exports.values()] as T[] };
    }
    if (/^SELECT \* FROM app_settings WHERE id = 1$/i.test(norm)) {
      return { rows: [this.settings] as T[] };
    }

    // UPSERT queries
    if (/^INSERT INTO users /i.test(norm)) {
      const [id, name, email, role, password_hash, active, created_at, updated_at] = values;
      this.users.set(String(id), {
        id, name, email, role, password_hash, active, created_at, updated_at,
      });
      return { rows: [] };
    }
    if (/^INSERT INTO clients /i.test(norm)) {
      const [
        id, name, gstin, state_code, default_financial_year, default_return_period,
        notes, created_by, created_at, updated_at,
      ] = values;
      this.clients.set(String(id), {
        id, name, gstin, state_code, default_financial_year, default_return_period,
        notes, created_by, created_at, updated_at,
      });
      return { rows: [] };
    }
    if (/^INSERT INTO staff_client_assignments /i.test(norm)) {
      const [user_id, client_id] = values;
      this.assignments.set(`${user_id}::${client_id}`, {
        user_id: String(user_id),
        client_id: String(client_id),
        assigned_at: new Date().toISOString(),
      });
      return { rows: [] };
    }
    if (/^INSERT INTO document_batches /i.test(norm)) {
      const [
        id, client_id, category, financial_year, return_period, original_filename,
        stored_file_path, file_size_bytes, page_count, processed_pages, processing_stage,
        status, error_message, model_used, attempted_model, alternative_model,
        chunk_states, invoice_count, uploaded_by, created_at, updated_at,
      ] = values;
      this.batches.set(String(id), {
        id, client_id, category, financial_year, return_period, original_filename,
        stored_file_path, file_size_bytes, page_count, processed_pages, processing_stage,
        status, error_message, model_used, attempted_model, alternative_model,
        chunk_states: chunk_states ? JSON.parse(String(chunk_states)) : [],
        invoice_count, uploaded_by, created_at, updated_at,
      });
      return { rows: [] };
    }
    if (/^INSERT INTO extracted_invoices /i.test(norm)) {
      const [
        id, batch_id, client_id, category, financial_year, return_period,
        page_start, page_end, doc_type, invoice_number, normalized_invoice_no,
        invoice_date, supplier_name, supplier_gstin, receiver_name, receiver_gstin,
        ship_to_name, ship_to_gstin, place_of_supply, tax_treatment, reverse_charge,
        additional_charges, discount_total, round_off,
        ai_taxable_total, ai_cgst_total, ai_sgst_total, ai_igst_total, ai_cess_total, ai_invoice_total,
        computed_taxable_total, computed_cgst_total, computed_sgst_total, computed_igst_total, computed_cess_total, computed_invoice_total,
        validation_issues, review_status, human_verified, verified_by, verified_at, notes,
        gstr1_supply_type, ecommerce_gstin, applicable_tax_rate_pct,
        original_extracted_snapshot, tax_discrepancy_resolution, resolution_history,
        created_at, updated_at,
      ] = values;
      this.invoices.set(String(id), {
        id, batch_id, client_id, category, financial_year, return_period,
        page_start, page_end, doc_type, invoice_number, normalized_invoice_no,
        invoice_date, supplier_name, supplier_gstin, receiver_name, receiver_gstin,
        ship_to_name, ship_to_gstin, place_of_supply, tax_treatment, reverse_charge,
        additional_charges, discount_total, round_off,
        ai_taxable_total, ai_cgst_total, ai_sgst_total, ai_igst_total, ai_cess_total, ai_invoice_total,
        computed_taxable_total, computed_cgst_total, computed_sgst_total, computed_igst_total, computed_cess_total, computed_invoice_total,
        validation_issues: JSON.parse(String(validation_issues)),
        review_status, human_verified, verified_by, verified_at, notes,
        gstr1_supply_type, ecommerce_gstin, applicable_tax_rate_pct,
        original_extracted_snapshot: original_extracted_snapshot
          ? JSON.parse(String(original_extracted_snapshot))
          : null,
        tax_discrepancy_resolution: tax_discrepancy_resolution
          ? JSON.parse(String(tax_discrepancy_resolution))
          : null,
        resolution_history: resolution_history ? JSON.parse(String(resolution_history)) : [],
        created_at, updated_at,
      });
      return { rows: [] };
    }
    if (/^INSERT INTO invoice_line_items /i.test(norm)) {
      const [
        id, invoice_id, sl_no, description, hsn_code, quantity, units, rate, discount,
        taxable_value, gst_rate, cgst_rate, cgst_amount, sgst_rate, sgst_amount,
        igst_rate, igst_amount, cess_amount, line_total,
      ] = values;
      this.lineItems.set(String(id), {
        id, invoice_id, sl_no, description, hsn_code, quantity, units, rate, discount,
        taxable_value, gst_rate, cgst_rate, cgst_amount, sgst_rate, sgst_amount,
        igst_rate, igst_amount, cess_amount, line_total,
      });
      return { rows: [] };
    }
    if (/^INSERT INTO busy_exports /i.test(norm)) {
      const [
        id, client_id, category, financial_year, return_period, filename,
        stored_file_path, invoice_count, row_count, generated_by, created_at,
      ] = values;
      this.exports.set(String(id), {
        id, client_id, category, financial_year, return_period, filename,
        stored_file_path, invoice_count, row_count, generated_by, created_at,
      });
      return { rows: [] };
    }
    if (/^INSERT INTO reconciliation_runs /i.test(norm)) {
      const [
        id, client_id, financial_year, return_period, portal_format,
        books_filename, books_stored_path, ims_filename, ims_stored_path,
        report_filename, report_stored_path, summary, created_by, created_at,
      ] = values;
      this.reconRuns.set(String(id), {
        id, client_id, financial_year, return_period, portal_format,
        books_filename, books_stored_path, ims_filename, ims_stored_path,
        report_filename, report_stored_path,
        summary: JSON.parse(String(summary)),
        created_by, created_at,
      });
      return { rows: [] };
    }
    if (/^INSERT INTO reconciliation_rows /i.test(norm)) {
      const [
        id, run_id, row_order, status, match_score, reason,
        supplier_gstin, supplier_name, invoice_number,
        book_record, ims_record,
        diff_taxable, diff_cgst, diff_sgst, diff_igst, diff_cess, diff_invoice_value,
      ] = values;
      this.reconRows.set(String(id), {
        id, run_id, row_order, status, match_score, reason,
        supplier_gstin, supplier_name, invoice_number,
        book_record: book_record ? JSON.parse(String(book_record)) : null,
        ims_record: ims_record ? JSON.parse(String(ims_record)) : null,
        diff_taxable, diff_cgst, diff_sgst, diff_igst, diff_cess, diff_invoice_value,
      });
      return { rows: [] };
    }
    if (/^INSERT INTO credit_debit_notes /i.test(norm)) {
      const [
        id, batch_id, client_id, note_type, financial_year, return_period,
        page_start, page_end, note_number, normalized_note_no, note_date,
        original_invoice_number, original_invoice_date, note_reason,
        supplier_name, supplier_gstin, receiver_name, receiver_gstin,
        place_of_supply, supply_classification, tax_treatment, reverse_charge, pre_gst,
        additional_charges, discount_total, round_off,
        ai_taxable_total, ai_cgst_total, ai_sgst_total, ai_igst_total, ai_cess_total, ai_note_total,
        computed_taxable_total, computed_cgst_total, computed_sgst_total, computed_igst_total, computed_cess_total, computed_note_total,
        validation_issues, review_status, human_verified, verified_by, verified_at, notes,
        created_at, updated_at,
      ] = values;
      this.notes.set(String(id), {
        id, batch_id, client_id, note_type, financial_year, return_period,
        page_start, page_end, note_number, normalized_note_no, note_date,
        original_invoice_number, original_invoice_date, note_reason,
        supplier_name, supplier_gstin, receiver_name, receiver_gstin,
        place_of_supply, supply_classification, tax_treatment, reverse_charge, pre_gst,
        additional_charges, discount_total, round_off,
        ai_taxable_total, ai_cgst_total, ai_sgst_total, ai_igst_total, ai_cess_total, ai_note_total,
        computed_taxable_total, computed_cgst_total, computed_sgst_total, computed_igst_total, computed_cess_total, computed_note_total,
        validation_issues: JSON.parse(String(validation_issues)),
        review_status, human_verified, verified_by, verified_at, notes,
        created_at, updated_at,
      });
      return { rows: [] };
    }
    if (/^INSERT INTO credit_debit_note_items /i.test(norm)) {
      const [
        id, note_id, sl_no, description, hsn_code, quantity, units, rate, discount,
        taxable_value, gst_rate, cgst_rate, cgst_amount, sgst_rate, sgst_amount,
        igst_rate, igst_amount, cess_amount, line_total,
      ] = values;
      this.noteItems.set(String(id), {
        id, note_id, sl_no, description, hsn_code, quantity, units, rate, discount,
        taxable_value, gst_rate, cgst_rate, cgst_amount, sgst_rate, sgst_amount,
        igst_rate, igst_amount, cess_amount, line_total,
      });
      return { rows: [] };
    }
    if (/^INSERT INTO gstr1_templates /i.test(norm)) {
      if (this.failNextGstr1TemplateInsert) {
        this.failNextGstr1TemplateInsert = false;
        throw new Error('simulated PostgreSQL failure during gstr1_templates insert');
      }
      const [
        id, filename, version, stored_file_path, file_size_bytes, status,
        validated_sheets, validation_summary,
        schema_version, structure_fingerprint, discovered_schema, mapping_config,
        compatibility_report, compared_against_template_id, mapping_updated_by, mapping_updated_at,
        uploaded_by, uploaded_at, activated_at, deactivated_at,
      ] = values;
      assert.ok(
        status === 'draft' || status === 'active' || status === 'inactive',
        `gstr1_templates.status must match Migration 005 check constraint, got "${String(status)}"`
      );
      const existing = this.gstr1Templates.get(String(id));
      // Mirror Phase 4 ON CONFLICT (id) DO UPDATE: original binary binding stays immutable
      this.gstr1Templates.set(String(id), {
        id,
        filename,
        version,
        stored_file_path: existing ? existing.stored_file_path : stored_file_path,
        file_size_bytes: existing ? existing.file_size_bytes : file_size_bytes,
        status,
        validated_sheets: JSON.parse(String(validated_sheets)),
        validation_summary: JSON.parse(String(validation_summary)),
        schema_version,
        structure_fingerprint,
        discovered_schema: discovered_schema ? JSON.parse(String(discovered_schema)) : null,
        mapping_config: mapping_config ? JSON.parse(String(mapping_config)) : null,
        compatibility_report: compatibility_report ? JSON.parse(String(compatibility_report)) : null,
        compared_against_template_id,
        mapping_updated_by,
        mapping_updated_at,
        uploaded_by: existing ? existing.uploaded_by : uploaded_by,
        uploaded_at: existing ? existing.uploaded_at : uploaded_at,
        activated_at,
        deactivated_at,
      });
      return { rows: [] };
    }
    if (/^INSERT INTO gstr1_exports /i.test(norm)) {
      assert.ok(
        /ON CONFLICT \(id\) DO NOTHING/i.test(norm),
        'gstr1_exports INSERT must enforce ON CONFLICT (id) DO NOTHING for historical immutability'
      );
      const [
        id, client_id, financial_year, return_period, template_id, template_version,
        filename, stored_file_path, summary, mapping_snapshot, generated_by, created_at,
      ] = values;
      if (!this.gstr1Exports.has(String(id))) {
        this.gstr1Exports.set(String(id), {
          id, client_id, financial_year, return_period, template_id, template_version,
          filename, stored_file_path,
          summary: JSON.parse(String(summary)),
          mapping_snapshot: mapping_snapshot ? JSON.parse(String(mapping_snapshot)) : null,
          generated_by, created_at,
        });
      }
      return { rows: [] };
    }
    if (/^INSERT INTO app_settings /i.test(norm)) {
      const [company_name, default_round_off_tolerance, backup_retention_days, gstr1_rules] = values;
      this.settings = {
        id: 1,
        company_name,
        default_round_off_tolerance,
        backup_retention_days,
        gstr1_rules: gstr1_rules ? JSON.parse(String(gstr1_rules)) : null,
        updated_at: new Date().toISOString(),
      };
      return { rows: [] };
    }

    // DELETE queries (must always have WHERE)
    if (/^DELETE FROM staff_client_assignments WHERE user_id = \$1 AND client_id = \$2$/i.test(norm)) {
      this.assignments.delete(`${values[0]}::${values[1]}`);
      return { rows: [] };
    }
    if (/^DELETE FROM invoice_line_items WHERE id = \$1$/i.test(norm)) {
      this.lineItems.delete(String(values[0]));
      return { rows: [] };
    }
    if (/^DELETE FROM credit_debit_note_items WHERE id = \$1$/i.test(norm)) {
      this.noteItems.delete(String(values[0]));
      return { rows: [] };
    }
    if (/^DELETE FROM gstr1_exports WHERE id = \$1$/i.test(norm)) {
      this.gstr1Exports.delete(String(values[0]));
      return { rows: [] };
    }
    if (/^DELETE FROM gstr1_templates WHERE id = \$1$/i.test(norm)) {
      this.gstr1Templates.delete(String(values[0]));
      return { rows: [] };
    }
    if (/^DELETE FROM credit_debit_notes WHERE id = \$1$/i.test(norm)) {
      const noteId = String(values[0]);
      this.notes.delete(noteId);
      for (const [nid, it] of this.noteItems.entries()) {
        if (it.note_id === noteId) this.noteItems.delete(nid);
      }
      return { rows: [] };
    }
    if (/^DELETE FROM reconciliation_rows WHERE id = \$1$/i.test(norm)) {
      this.reconRows.delete(String(values[0]));
      return { rows: [] };
    }
    if (/^DELETE FROM reconciliation_runs WHERE id = \$1$/i.test(norm)) {
      const runId = String(values[0]);
      this.reconRuns.delete(runId);
      for (const [rid, r] of this.reconRows.entries()) {
        if (r.run_id === runId) this.reconRows.delete(rid);
      }
      return { rows: [] };
    }
    if (/^DELETE FROM busy_exports WHERE id = \$1$/i.test(norm)) {
      this.exports.delete(String(values[0]));
      return { rows: [] };
    }
    if (/^DELETE FROM extracted_invoices WHERE id = \$1$/i.test(norm)) {
      const invId = String(values[0]);
      this.invoices.delete(invId);
      for (const [iid, it] of this.lineItems.entries()) {
        if (it.invoice_id === invId) this.lineItems.delete(iid);
      }
      return { rows: [] };
    }
    if (/^DELETE FROM document_batches WHERE id = \$1$/i.test(norm)) {
      this.batches.delete(String(values[0]));
      return { rows: [] };
    }
    if (/^DELETE FROM clients WHERE id = \$1$/i.test(norm)) {
      this.clients.delete(String(values[0]));
      return { rows: [] };
    }
    if (/^DELETE FROM users WHERE id = \$1$/i.test(norm)) {
      this.users.delete(String(values[0]));
      return { rows: [] };
    }

    throw new Error(`Unexpected SQL statement in MockPersistentPgPool: ${norm}`);
  }

  async connect(): Promise<PgClientLike> {
    return {
      query: this.query.bind(this),
      release: () => {},
    };
  }

  async end(): Promise<void> {}
}

async function buildTinyPurchaseAndGstr2bBuffers(): Promise<{ booksBuf: Buffer; gstr2bBuf: Buffer }> {
  const bWb = new ExcelJS.Workbook();
  const bSheet = bWb.addWorksheet('Sheet1');
  bSheet.addRow(['PERSIST TEST CLIENT']);
  bSheet.addRow(['PURCHASE REGISTER']);
  bSheet.addRow(['Month', 'October', 'Year', 2026]);
  bSheet.addRow([
    'Date', 'GST No', 'Name of Supplier', 'Invoice No', 'Item Name', 'HSN Code',
    'Qty', 'Units', 'Price', 'Taxable Value', '%', 'CGST', '%', 'SGST', '%', 'IGST', 'Cess', 'Inv. Value',
  ]);
  bSheet.addRow([
    '03-10-2026', '09JFIPK9485R1ZY', 'SHIRI RADHE LOGISTICS', '476', 'FREIGHT', '996511',
    1, 'NOS', 62000, 62000, 0, 0, 0, 0, 18, 11160, 0, 73160,
  ]);
  const booksBuf = Buffer.from(await bWb.xlsx.writeBuffer());

  const gWb = new ExcelJS.Workbook();
  const gSheet = gWb.addWorksheet('B2B');
  gSheet.addRow(['Goods and Services Tax - GSTR-2B']);
  gSheet.addRow([
    'GSTIN of supplier', 'Trade/Legal name', 'Invoice number', 'Invoice type',
    'Invoice Date', 'Invoice Value(₹)', 'Place of supply', 'Supply Attract Reverse Charge',
    'Taxable Value (₹)', 'Integrated Tax(₹)', 'Central Tax(₹)', 'State/UT Tax(₹)', 'Cess(₹)',
    'GSTR-1/1A/IFF/GSTR-5 Period', 'GSTR-1/1A/IFF/GSTR-5 Filing Date', 'ITC Availability',
  ]);
  gSheet.addRow([
    '09JFIPK9485R1ZY', 'SHIRI RADHE LOGISTICS', '476', 'Regular',
    '03/10/2026', 73160, 'Delhi', 'No',
    62000, 11160, 0, 0, 0, "Oct'26", '09/11/2026', 'Yes',
  ]);
  const gstr2bBuf = Buffer.from(await gWb.xlsx.writeBuffer());

  return { booksBuf, gstr2bBuf };
}

async function runPersistenceTests() {
  const tmpRoot = await fs.mkdtemp(path.join(os.tmpdir(), 'legomark-pg-persist-'));
  const tmpDataDir = path.join(tmpRoot, 'data');
  const tmpStorageDir = path.join(tmpRoot, 'storage');

  process.env.DATA_DIR = tmpDataDir;
  process.env.STORAGE_DIR = tmpStorageDir;
  process.env.DISABLE_AUTO_START = '1';
  process.env.SUPER_ADMIN_EMAIL = 'superadmin@legomark.test';
  process.env.SUPER_ADMIN_PASSWORD = 'StrongPassword#2026';

  let httpServer: import('http').Server | null = null;
  const mockPg = new MockPersistentPgPool();

  try {
    const [{ app }, storage, auth] = await Promise.all([
      import('../server.ts'),
      import('../src/server/storage.ts'),
      import('../src/server/auth.ts'),
    ]);

    // Wire up our persistent PostgreSQL mock pool
    storage.setPgPoolForTesting(mockPg);
    const diag1 = await storage.initializeStorage();
    assert.equal(diag1.activeBackend, 'postgresql');
    assert.equal(diag1.databaseConnected, true);
    assert.equal(diag1.storageWritable, true);
    assert.ok(mockPg.migrations.has('001_initial_schema.sql'));
    assert.ok(mockPg.migrations.has('002_persistence_hardening.sql'));
    assert.ok(mockPg.migrations.has('003_gstr1_preparation.sql'));
    assert.ok(mockPg.migrations.has('004_tax_resolution_and_chunk_progress.sql'));
    assert.ok(mockPg.migrations.has('005_gstr1_dynamic_template_engine.sql'));

    await auth.syncEnvSuperAdminIfConfigured();

    const startTestServer = async () => {
      const srv = app.listen(0, '127.0.0.1');
      await new Promise<void>((resolve) => srv.once('listening', resolve));
      const port = (srv.address() as AddressInfo).port;
      return { srv, baseUrl: `http://127.0.0.1:${port}` };
    };

    const loginAs = async (baseUrl: string, email: string, password: string) => {
      const res = await fetch(`${baseUrl}/api/auth/login`, {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({ email, password }),
      });
      assert.equal(res.status, 200, `Login must succeed for ${email}`);
      return (await res.json()) as { token: string; user: UserRecord };
    };

    // === BOOT #1 ===
    const boot1 = await startTestServer();
    httpServer = boot1.srv;

    const health1 = await (await fetch(`${boot1.baseUrl}/api/health`)).json();
    assert.equal(health1.databaseMode, 'postgresql');
    assert.equal(health1.databaseConnected, true);

    const adminSession1 = await loginAs(
      boot1.baseUrl,
      'superadmin@legomark.test',
      'StrongPassword#2026'
    );

    // Scenario A: Create 2 test clients and verify dashboard reflects them
    const createClientRes1 = await fetch(`${boot1.baseUrl}/api/clients`, {
      method: 'POST',
      headers: {
        'Content-Type': 'application/json',
        Authorization: `Bearer ${adminSession1.token}`,
      },
      body: JSON.stringify({
        name: 'PERSISTENCE TEST CORP',
        gstin: '07DRCPS8617F2ZH',
        defaultFinancialYear: '2026-27',
        defaultReturnPeriod: '10/2026',
        notes: 'Dedicated persistence test client',
      }),
    });
    assert.equal(createClientRes1.status, 201);
    const { client: client1 } = (await createClientRes1.json()) as { client: ClientRecord };

    const createClientRes2 = await fetch(`${boot1.baseUrl}/api/clients`, {
      method: 'POST',
      headers: {
        'Content-Type': 'application/json',
        Authorization: `Bearer ${adminSession1.token}`,
      },
      body: JSON.stringify({
        name: 'ISOLATION SECOND CORP',
        gstin: '09AAQFK8058G1ZQ',
        defaultFinancialYear: '2026-27',
        defaultReturnPeriod: '10/2026',
      }),
    });
    assert.equal(createClientRes2.status, 201);
    const { client: client2 } = (await createClientRes2.json()) as { client: ClientRecord };

    // Create staff user assigned ONLY to client1
    const staffRes = await fetch(`${boot1.baseUrl}/api/staff`, {
      method: 'POST',
      headers: {
        'Content-Type': 'application/json',
        Authorization: `Bearer ${adminSession1.token}`,
      },
      body: JSON.stringify({
        name: 'Persistence Staff',
        email: 'staff@legomark.test',
        password: 'StaffPassword#2026',
        assignedClientIds: [client1.id],
      }),
    });
    assert.equal(staffRes.status, 201);

    // Scenario B: Store a real PDF file + processing batch + extracted invoice + verify + BUSY export
    const batchId = crypto.randomUUID();
    const invId = crypto.randomUUID();
    const itemId = crypto.randomUUID();
    const pdfDir = storage.resolveSafeStoragePath(storage.UPLOADS_DIR, client1.id);
    await fs.mkdir(pdfDir, { recursive: true });
    const pdfRelPath = path.join(client1.id, 'test_sales_persist.pdf');
    const samplePdfBytes = await fs.readFile(
      path.resolve(process.cwd(), 'public/assets/aistudio/Sales_Invoices_9826e059.pdf')
    );
    await fs.writeFile(
      storage.resolveSafeStoragePath(storage.UPLOADS_DIR, pdfRelPath),
      samplePdfBytes
    );

    const nowIso = new Date().toISOString();
    await storage.updateDb((state) => {
      const batch: DocumentBatch = {
        id: batchId,
        clientId: client1.id,
        category: 'sales',
        financialYear: '2026-27',
        returnPeriod: '10/2026',
        originalFilename: 'test_sales_persist.pdf',
        storedFilePath: pdfRelPath,
        fileSizeBytes: samplePdfBytes.length,
        pageCount: 9,
        status: 'completed',
        modelUsed: 'gemini-4-hydrogen',
        invoiceCount: 1,
        uploadedBy: adminSession1.user.id,
        createdAt: nowIso,
        updatedAt: nowIso,
      };
      const inv: ExtractedInvoice = {
        id: invId,
        batchId,
        clientId: client1.id,
        category: 'sales',
        financialYear: '2026-27',
        returnPeriod: '10/2026',
        pageStart: 1,
        pageEnd: 1,
        docType: 'Invoice',
        invoiceNumber: 'PERSIST-001',
        normalizedInvoiceNo: 'PERSIST001',
        invoiceDate: '2026-10-05',
        supplierName: 'PERSISTENCE TEST CORP',
        supplierGstin: '07DRCPS8617F2ZH',
        receiverName: 'KS EXPORT',
        receiverGstin: '09AAQFK8058G1ZQ',
        shipToName: 'KS EXPORT',
        shipToGstin: '09AAQFK8058G1ZQ',
        placeOfSupply: '09',
        taxTreatment: 'inter',
        reverseCharge: false,
        additionalCharges: '0.00',
        discountTotal: '0.00',
        roundOff: '0.00',
        aiTaxableTotal: '10000.00',
        aiCgstTotal: '0.00',
        aiSgstTotal: '0.00',
        aiIgstTotal: '1800.00',
        aiCessTotal: '0.00',
        aiInvoiceTotal: '11800.00',
        computedTaxableTotal: '10000.00',
        computedCgstTotal: '0.00',
        computedSgstTotal: '0.00',
        computedIgstTotal: '1800.00',
        computedCessTotal: '0.00',
        computedInvoiceTotal: '11800.00',
        items: [
          {
            id: itemId,
            slNo: 1,
            description: 'Agency Charges',
            hsnCode: '996712',
            quantity: '1',
            units: 'NOS',
            rate: '10000.00',
            discount: '0.00',
            taxableValue: '10000.00',
            gstRate: '18',
            cgstRate: '0',
            cgstAmount: '0.00',
            sgstRate: '0',
            sgstAmount: '0.00',
            igstRate: '18',
            igstAmount: '1800.00',
            cessAmount: '0.00',
            lineTotal: '11800.00',
          },
        ],
        validationIssues: [],
        reviewStatus: 'Needs Review',
        humanVerified: false,
        createdAt: nowIso,
        updatedAt: nowIso,
      };
      state.batches.push(batch);
      state.invoices.push(inv);
    });

    // Verify invoice via HTTP PATCH
    const verifyRes = await fetch(`${boot1.baseUrl}/api/clients/${client1.id}/invoices/${invId}`, {
      method: 'PATCH',
      headers: {
        'Content-Type': 'application/json',
        Authorization: `Bearer ${adminSession1.token}`,
      },
      body: JSON.stringify({ humanVerified: true }),
    });
    assert.equal(verifyRes.status, 200);

    // Generate BUSY Sales Excel export via HTTP
    const expRes = await fetch(`${boot1.baseUrl}/api/clients/${client1.id}/exports/busy`, {
      method: 'POST',
      headers: {
        'Content-Type': 'application/json',
        Authorization: `Bearer ${adminSession1.token}`,
      },
      body: JSON.stringify({
        category: 'sales',
        financialYear: '2026-27',
        returnPeriod: '10/2026',
      }),
    });
    assert.equal(expRes.status, 201);
    const { exportRecord } = (await expRes.json()) as { exportRecord: { id: string } };

    // Scenario C: Create reconciliation run via HTTP upload
    const { booksBuf, gstr2bBuf } = await buildTinyPurchaseAndGstr2bBuffers();
    const reconForm = new FormData();
    reconForm.append(
      'booksFile',
      new Blob([new Uint8Array(booksBuf)], {
        type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
      }),
      'Purchase_Register_Test.xlsx'
    );
    reconForm.append(
      'imsFile',
      new Blob([new Uint8Array(gstr2bBuf)], {
        type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
      }),
      'GSTR2B_Test.xlsx'
    );
    reconForm.append('financialYear', '2026-27');
    reconForm.append('returnPeriod', '10/2026');
    const reconRes = await fetch(`${boot1.baseUrl}/api/clients/${client1.id}/reconciliations`, {
      method: 'POST',
      headers: { Authorization: `Bearer ${adminSession1.token}` },
      body: reconForm,
    });
    assert.equal(reconRes.status, 201);
    const { reconciliation: reconRun } = (await reconRes.json()) as {
      reconciliation: ReconciliationRun;
    };
    assert.equal(reconRun.summary.exactMatch, 1);

    // Scenario D: Log out and log in again — ALL records must remain
    const logoutRes = await fetch(`${boot1.baseUrl}/api/auth/logout`, {
      method: 'POST',
      headers: { Authorization: `Bearer ${adminSession1.token}` },
    });
    assert.equal(logoutRes.status, 200);
    const revokedCheck = await fetch(`${boot1.baseUrl}/api/dashboard`, {
      headers: { Authorization: `Bearer ${adminSession1.token}` },
    });
    assert.equal(revokedCheck.status, 401, 'Logged out token must be rejected');

    const adminSession2 = await loginAs(
      boot1.baseUrl,
      'superadmin@legomark.test',
      'StrongPassword#2026'
    );
    const dashAfterLogout = await (
      await fetch(`${boot1.baseUrl}/api/dashboard`, {
        headers: { Authorization: `Bearer ${adminSession2.token}` },
      })
    ).json();
    assert.equal(dashAfterLogout.clientCount, 2);
    assert.equal(dashAfterLogout.batchCount, 1);
    assert.equal(dashAfterLogout.invoiceStats.total, 1);
    assert.equal(dashAfterLogout.invoiceStats.verified, 1);
    assert.equal(dashAfterLogout.exportCount, 1);
    assert.equal(dashAfterLogout.reconciliationCount, 1);

    // === SIMULATE CONTAINER RESTART / COOLIFY REDEPLOY (BOOT #2) ===
    await new Promise<void>((resolve) => httpServer!.close(() => resolve()));
    httpServer = null;

    // Wipe ALL in-memory storage state/cache — ONLY persistent PostgreSQL + persistent STORAGE_DIR remain!
    await storage.resetStorageRuntimeStateForTesting();
    storage.setPgPoolForTesting(mockPg);
    const diag2 = await storage.initializeStorage();
    assert.equal(diag2.activeBackend, 'postgresql');
    assert.equal(diag2.appliedMigrations.length, 0, 'Repeat startup migrations must be idempotent no-ops');
    await auth.syncEnvSuperAdminIfConfigured();

    const boot2 = await startTestServer();
    httpServer = boot2.srv;

    const adminSession3 = await loginAs(
      boot2.baseUrl,
      'superadmin@legomark.test',
      'StrongPassword#2026'
    );

    // Scenario E & G: Verify all dashboard counts, records, and uploaded/generated files persist after restart!
    const dashAfterRestart = await (
      await fetch(`${boot2.baseUrl}/api/dashboard`, {
        headers: { Authorization: `Bearer ${adminSession3.token}` },
      })
    ).json();
    assert.equal(dashAfterRestart.clientCount, 2);
    assert.equal(dashAfterRestart.batchCount, 1);
    assert.equal(dashAfterRestart.invoiceStats.total, 1);
    assert.equal(dashAfterRestart.invoiceStats.verified, 1);
    assert.equal(dashAfterRestart.exportCount, 1);
    assert.equal(dashAfterRestart.reconciliationCount, 1);

    // Verify PDF download, BUSY Excel download, and Reconciliation Report download after restart
    const pdfDl = await fetch(`${boot2.baseUrl}/api/clients/${client1.id}/batches/${batchId}/pdf`, {
      headers: { Authorization: `Bearer ${adminSession3.token}` },
    });
    assert.equal(pdfDl.status, 200);
    const pdfBytes = Buffer.from(await pdfDl.arrayBuffer());
    assert.equal(pdfBytes.subarray(0, 4).toString('utf8'), '%PDF');

    const expDl = await fetch(
      `${boot2.baseUrl}/api/clients/${client1.id}/exports/${exportRecord.id}/download`,
      {
        headers: { Authorization: `Bearer ${adminSession3.token}` },
      }
    );
    assert.equal(expDl.status, 200);
    assert.ok((await expDl.arrayBuffer()).byteLength > 1000);

    const reconDl = await fetch(
      `${boot2.baseUrl}/api/clients/${client1.id}/reconciliations/${reconRun.id}/report`,
      {
        headers: { Authorization: `Bearer ${adminSession3.token}` },
      }
    );
    assert.equal(reconDl.status, 200);
    assert.ok((await reconDl.arrayBuffer()).byteLength > 1000);

    // Scenario H: Verify staff/client isolation persists across restart
    const staffSession = await loginAs(
      boot2.baseUrl,
      'staff@legomark.test',
      'StaffPassword#2026'
    );
    const staffClientsRes = await (
      await fetch(`${boot2.baseUrl}/api/clients`, {
        headers: { Authorization: `Bearer ${staffSession.token}` },
      })
    ).json();
    assert.equal(staffClientsRes.clients.length, 1);
    assert.equal(staffClientsRes.clients[0].id, client1.id);

    const staffAllowed = await fetch(`${boot2.baseUrl}/api/clients/${client1.id}/invoices`, {
      headers: { Authorization: `Bearer ${staffSession.token}` },
    });
    assert.equal(staffAllowed.status, 200);
    const staffBlocked = await fetch(`${boot2.baseUrl}/api/clients/${client2.id}/invoices`, {
      headers: { Authorization: `Bearer ${staffSession.token}` },
    });
    assert.equal(staffBlocked.status, 403);

    // Scenario I (Phase 4): Dynamic GSTR-1 Persistence Hardening, Immutability, Rollback & Recovery Verification
    const sha256 = (buf: Buffer | ArrayBuffer): string =>
      crypto.createHash('sha256').update(Buffer.isBuffer(buf) ? buf : Buffer.from(buf)).digest('hex');

    // I.1 Verify Migration 005 SQL file is additive, idempotent, and defines every required column/constraint
    const mig005Sql = await fs.readFile(
      path.resolve(process.cwd(), 'migrations/005_gstr1_dynamic_template_engine.sql'),
      'utf8'
    );
    assert.ok(!/\bDROP\s+TABLE\b/i.test(mig005Sql), 'Migration 005 must never drop tables');
    assert.ok(!/\bTRUNCATE\b/i.test(mig005Sql), 'Migration 005 must never truncate tables');
    for (const requiredFragment of [
      "CHECK (status IN ('draft', 'active', 'inactive'))",
      'ADD COLUMN IF NOT EXISTS schema_version',
      'ADD COLUMN IF NOT EXISTS structure_fingerprint',
      'ADD COLUMN IF NOT EXISTS discovered_schema JSONB',
      'ADD COLUMN IF NOT EXISTS mapping_config JSONB',
      'ADD COLUMN IF NOT EXISTS compatibility_report JSONB',
      'ADD COLUMN IF NOT EXISTS compared_against_template_id UUID',
      'ADD COLUMN IF NOT EXISTS mapping_updated_by UUID',
      'ADD COLUMN IF NOT EXISTS mapping_updated_at TIMESTAMPTZ',
      'ADD COLUMN IF NOT EXISTS mapping_snapshot JSONB',
      'idx_gstr1_templates_fingerprint',
    ]) {
      assert.ok(
        mig005Sql.includes(requiredFragment),
        `Migration 005 must contain: ${requiredFragment}`
      );
    }

    const buildQuickTemplateBuf = async (mode: 'single' | 'split'): Promise<Buffer> => {
      const wb = new ExcelJS.Workbook();
      wb.addWorksheet('b2b,sez,de').getRow(4).values = [
        'GSTIN/UIN of Recipient', 'Receiver Name', 'Invoice Number', 'Invoice date',
        'Invoice Value', 'Place Of Supply', 'Reverse Charge', 'Invoice Type',
        'Rate', 'Taxable Value', 'Cess Amount',
      ];
      wb.addWorksheet('b2cl').getRow(4).values = [
        'Invoice Number', 'Invoice date', 'Invoice Value', 'Place Of Supply',
        'Rate', 'Taxable Value', 'Cess Amount',
      ];
      wb.addWorksheet('b2cs').getRow(4).values = [
        'Type', 'Place Of Supply', 'Rate', 'Taxable Value', 'Cess Amount',
      ];
      wb.addWorksheet('cdnr').getRow(4).values = [
        'GSTIN/UIN of Recipient', 'Note Number', 'Note Date', 'Note Type',
        'Place Of Supply', 'Note Value', 'Rate', 'Taxable Value', 'Cess Amount',
      ];
      wb.addWorksheet('cdnur').getRow(4).values = [
        'UR Type', 'Note Number', 'Note Date', 'Note Type',
        'Place Of Supply', 'Note Value', 'Rate', 'Taxable Value', 'Cess Amount',
      ];
      const hsnHeaders = [
        'HSN', 'Description', 'UQC', 'Total Quantity', 'Total Value',
        'Rate', 'Taxable Value', 'Integrated Tax Amount', 'Central Tax Amount',
        'State/UT Tax Amount', 'Cess Amount',
      ];
      if (mode === 'single') {
        wb.addWorksheet('hsn').getRow(4).values = hsnHeaders;
      } else {
        wb.addWorksheet('hsn(b2b)').getRow(4).values = hsnHeaders;
        wb.addWorksheet('hsn(b2c)').getRow(4).values = hsnHeaders;
        const extraUnk = wb.addWorksheet('future_schedule_x');
        extraUnk.getRow(4).values = ['Field 1', 'Field 2'];
        extraUnk.getRow(5).values = ['Sample', 10];
      }
      wb.addWorksheet('docs').getRow(4).values = [
        'Nature of Document', 'Sr. No. From', 'Sr. No. To', 'Total Number', 'Cancelled',
      ];
      return Buffer.from(await wb.xlsx.writeBuffer());
    };

    const pgV20Buf = await buildQuickTemplateBuf('single');
    const pgV22Buf = await buildQuickTemplateBuf('split');
    const pgV20Sha = sha256(pgV20Buf);
    const pgV22Sha = sha256(pgV22Buf);

    // I.2 Seed a pre-Migration-005 legacy V2.0 template record (schema_version=1, null discovered_schema/mapping_config)
    // and verify zero corruption or data loss after restart
    const legacyTplId = crypto.randomUUID();
    const legacyTplRel = `${legacyTplId}_legacy_v20.xlsx`;
    await fs.mkdir(storage.TEMPLATES_DIR, { recursive: true });
    await fs.writeFile(
      storage.resolveSafeStoragePath(storage.TEMPLATES_DIR, legacyTplRel),
      pgV20Buf
    );
    mockPg.gstr1Templates.set(legacyTplId, {
      id: legacyTplId,
      filename: 'GSTR1_Legacy_PreMig005.xlsx',
      version: 'V2.0-legacy',
      stored_file_path: legacyTplRel,
      file_size_bytes: pgV20Buf.length,
      status: 'inactive',
      validated_sheets: ['b2b,sez,de', 'b2cl', 'b2cs', 'cdnr', 'cdnur', 'hsn', 'docs'],
      validation_summary: {
        allSheetNames: ['b2b,sez,de', 'b2cl', 'b2cs', 'cdnr', 'cdnur', 'hsn', 'docs'],
        warnings: [],
      },
      schema_version: 1,
      structure_fingerprint: null,
      discovered_schema: null,
      mapping_config: null,
      compatibility_report: null,
      compared_against_template_id: null,
      mapping_updated_by: null,
      mapping_updated_at: null,
      uploaded_by: adminSession3.user.id,
      uploaded_at: nowIso,
      activated_at: null,
      deactivated_at: nowIso,
    });
    await storage.resetStorageRuntimeStateForTesting();
    storage.setPgPoolForTesting(mockPg);
    await storage.initializeStorage();
    const hydratedAfterLegacy = await storage.readDb();
    const legacyHydrated = hydratedAfterLegacy.gstr1Templates?.find((t) => t.id === legacyTplId);
    assert.ok(legacyHydrated, 'Legacy pre-Migration-005 V2.0 record must survive hydration');
    assert.equal(legacyHydrated.schemaVersion, 1);
    assert.equal(legacyHydrated.discoveredSchema, undefined);
    assert.equal(legacyHydrated.mappingConfig, undefined);
    assert.deepEqual(legacyHydrated.validatedSheets, [
      'b2b,sez,de', 'b2cl', 'b2cs', 'cdnr', 'cdnur', 'hsn', 'docs',
    ]);

    // I.3 Add a verified B2C sales invoice alongside PERSIST-001 (B2B) on client1
    // so both V2.0 single-HSN and V2.2 split-HSN exports contain real B2B + B2C data
    const b2cInvId = crypto.randomUUID();
    await storage.updateDb((state) => {
      state.invoices.push({
        id: b2cInvId,
        batchId,
        clientId: client1.id,
        category: 'sales',
        financialYear: '2026-27',
        returnPeriod: '10/2026',
        pageStart: 2,
        pageEnd: 2,
        docType: 'Invoice',
        invoiceNumber: 'PERSIST-B2C-002',
        normalizedInvoiceNo: 'PERSISTB2C002',
        invoiceDate: '2026-10-12',
        supplierName: 'PERSISTENCE TEST CORP',
        supplierGstin: '07DRCPS8617F2ZH',
        receiverName: 'WALK-IN CUSTOMER',
        receiverGstin: '',
        shipToName: 'WALK-IN CUSTOMER',
        shipToGstin: '',
        placeOfSupply: '07',
        taxTreatment: 'intra',
        reverseCharge: false,
        additionalCharges: '0.00',
        discountTotal: '0.00',
        roundOff: '0.00',
        aiTaxableTotal: '5000.00',
        aiCgstTotal: '450.00',
        aiSgstTotal: '450.00',
        aiIgstTotal: '0.00',
        aiCessTotal: '0.00',
        aiInvoiceTotal: '5900.00',
        computedTaxableTotal: '5000.00',
        computedCgstTotal: '450.00',
        computedSgstTotal: '450.00',
        computedIgstTotal: '0.00',
        computedCessTotal: '0.00',
        computedInvoiceTotal: '5900.00',
        items: [
          {
            id: crypto.randomUUID(),
            slNo: 1,
            description: 'Retail Service',
            hsnCode: '998314',
            quantity: '2',
            units: 'NOS',
            rate: '2500.00',
            discount: '0.00',
            taxableValue: '5000.00',
            gstRate: '18',
            cgstRate: '9',
            cgstAmount: '450.00',
            sgstRate: '9',
            sgstAmount: '450.00',
            igstRate: '0',
            igstAmount: '0.00',
            cessAmount: '0.00',
            lineTotal: '5900.00',
          },
        ],
        validationIssues: [],
        reviewStatus: 'Verified',
        humanVerified: true,
        verifiedBy: adminSession3.user.id,
        verifiedAt: nowIso,
        createdAt: nowIso,
        updatedAt: nowIso,
      });
    });

    // I.4 Upload V2.0 (draft) -> Activate V2.0 -> Generate V2.0 Export (single HSN)
    const pgV20Form = new FormData();
    pgV20Form.append(
      'file',
      new Blob([new Uint8Array(pgV20Buf)], {
        type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
      }),
      'GSTR1_V2.0_Persist.xlsx'
    );
    pgV20Form.append('version', 'V2.0');
    const pgV20Upload = await fetch(`${boot2.baseUrl}/api/admin/gstr1/templates/upload`, {
      method: 'POST',
      headers: { Authorization: `Bearer ${adminSession3.token}` },
      body: pgV20Form,
    });
    assert.equal(pgV20Upload.status, 201);
    const { template: pgTplV20 } = (await pgV20Upload.json()) as {
      template: { id: string; status: string; storedFilePath: string };
    };
    assert.equal(pgTplV20.status, 'draft');

    const pgV20Act = await fetch(
      `${boot2.baseUrl}/api/admin/gstr1/templates/${pgTplV20.id}/activate`,
      {
        method: 'POST',
        headers: { Authorization: `Bearer ${adminSession3.token}` },
      }
    );
    assert.equal(pgV20Act.status, 200);
    assert.equal(
      (await storage.readDb()).gstr1Templates?.filter((t) => t.status === 'active').length,
      1,
      'Single-active invariant must hold after V2.0 activation'
    );

    // Generate V2.0 Export (single-HSN)
    const expV20Res = await fetch(`${boot2.baseUrl}/api/clients/${client1.id}/gstr1/export`, {
      method: 'POST',
      headers: {
        'Content-Type': 'application/json',
        Authorization: `Bearer ${adminSession3.token}`,
      },
      body: JSON.stringify({ financialYear: '2026-27', returnPeriod: '10/2026' }),
    });
    assert.equal(expV20Res.status, 201);
    const { exportRecord: expV20 } = (await expV20Res.json()) as {
      exportRecord: {
        id: string;
        templateVersion: string;
        filename: string;
        mappingSnapshot?: { hsnMode: string; templateVersion: string; sheets: unknown[] };
      };
    };
    assert.equal(expV20.templateVersion, 'V2.0');
    assert.equal(expV20.mappingSnapshot?.hsnMode, 'single');
    const expV20DlBefore = await fetch(
      `${boot2.baseUrl}/api/clients/${client1.id}/gstr1/exports/${expV20.id}/download`,
      { headers: { Authorization: `Bearer ${adminSession3.token}` } }
    );
    assert.equal(expV20DlBefore.status, 200);
    const expV20ShaBefore = sha256(await expV20DlBefore.arrayBuffer());

    // Upload V2.2 draft -> compares against active V2.0 -> acknowledge unknown sheet -> save -> activate -> V2.2 Export -> rollback to V2.0
    const pgV22Form = new FormData();
    pgV22Form.append(
      'file',
      new Blob([new Uint8Array(pgV22Buf)], {
        type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
      }),
      'GSTR1_V2.2_Persist.xlsx'
    );
    pgV22Form.append('version', 'V2.2');
    const pgV22Upload = await fetch(`${boot2.baseUrl}/api/admin/gstr1/templates/upload`, {
      method: 'POST',
      headers: { Authorization: `Bearer ${adminSession3.token}` },
      body: pgV22Form,
    });
    assert.equal(pgV22Upload.status, 201);
    const pgV22UploadJson = (await pgV22Upload.json()) as {
      template: {
        id: string;
        status: string;
        mappingConfig: {
          hsnMode: string;
          sheets: Array<{ sheetName: string; acknowledgedByAdmin?: boolean }>;
        };
        compatibilityReport: { comparedAgainstVersion?: string; hsnModeAfter: string };
      };
    };
    const pgTplV22 = pgV22UploadJson.template;
    assert.equal(pgTplV22.status, 'draft');
    assert.equal(pgTplV22.compatibilityReport.comparedAgainstVersion, 'V2.0');
    assert.equal(pgTplV22.compatibilityReport.hsnModeAfter, 'split');

    const pgV22MappingUpdated = JSON.parse(JSON.stringify(pgTplV22.mappingConfig));
    const pgUnkSheet = pgV22MappingUpdated.sheets.find(
      (s: { sheetName: string }) => s.sheetName === 'future_schedule_x'
    );
    pgUnkSheet.acknowledgedByAdmin = true;

    const pgSaveMapRes = await fetch(
      `${boot2.baseUrl}/api/admin/gstr1/templates/${pgTplV22.id}/mapping`,
      {
        method: 'PUT',
        headers: {
          'Content-Type': 'application/json',
          Authorization: `Bearer ${adminSession3.token}`,
        },
        body: JSON.stringify({ mappingConfig: pgV22MappingUpdated }),
      }
    );
    assert.equal(pgSaveMapRes.status, 200);

    // Activate V2.2 (V2.0 -> inactive)
    assert.equal(
      (
        await fetch(`${boot2.baseUrl}/api/admin/gstr1/templates/${pgTplV22.id}/activate`, {
          method: 'POST',
          headers: { Authorization: `Bearer ${adminSession3.token}` },
        })
      ).status,
      200
    );
    assert.equal(
      (await storage.readDb()).gstr1Templates?.filter((t) => t.status === 'active').length,
      1,
      'Single-active invariant must hold after V2.2 activation'
    );

    // Generate V2.2 Export (split-HSN)
    const expV22Res = await fetch(`${boot2.baseUrl}/api/clients/${client1.id}/gstr1/export`, {
      method: 'POST',
      headers: {
        'Content-Type': 'application/json',
        Authorization: `Bearer ${adminSession3.token}`,
      },
      body: JSON.stringify({ financialYear: '2026-27', returnPeriod: '10/2026' }),
    });
    assert.equal(expV22Res.status, 201);
    const { exportRecord: expV22 } = (await expV22Res.json()) as {
      exportRecord: {
        id: string;
        templateVersion: string;
        filename: string;
        mappingSnapshot?: { hsnMode: string; templateVersion: string; sheets: unknown[] };
      };
    };
    assert.equal(expV22.templateVersion, 'V2.2');
    assert.equal(expV22.mappingSnapshot?.hsnMode, 'split');
    const expV22DlBefore = await fetch(
      `${boot2.baseUrl}/api/clients/${client1.id}/gstr1/exports/${expV22.id}/download`,
      { headers: { Authorization: `Bearer ${adminSession3.token}` } }
    );
    assert.equal(expV22DlBefore.status, 200);
    const expV22ShaBefore = sha256(await expV22DlBefore.arrayBuffer());

    // Rollback to V2.0 (V2.2 -> inactive, V2.0 -> active)
    assert.equal(
      (
        await fetch(`${boot2.baseUrl}/api/admin/gstr1/templates/${pgTplV20.id}/activate`, {
          method: 'POST',
          headers: { Authorization: `Bearer ${adminSession3.token}` },
        })
      ).status,
      200
    );
    assert.equal(
      (await storage.readDb()).gstr1Templates?.filter((t) => t.status === 'active').length,
      1,
      'Single-active invariant must hold after rollback to V2.0'
    );

    // I.5 Simulate a fresh PG hydrate (Boot #3) and verify all Migration 005 metadata,
    // template binaries (SHA-256), historical exports, and frozen mappingSnapshots survive!
    await storage.resetStorageRuntimeStateForTesting();
    storage.setPgPoolForTesting(mockPg);
    const diag3 = await storage.initializeStorage();
    assert.equal(diag3.appliedMigrations.length, 0, 'Migration 005 must remain idempotent on restart');

    const persistedTplsRes = await fetch(`${boot2.baseUrl}/api/admin/gstr1/templates`, {
      headers: { Authorization: `Bearer ${adminSession3.token}` },
    });
    assert.equal(persistedTplsRes.status, 200);
    const { templates: persistedTpls } = (await persistedTplsRes.json()) as {
      templates: Array<{
        id: string;
        version: string;
        status: string;
        schemaVersion?: number;
        structureFingerprint?: string;
        discoveredSchema?: { sheetCount: number };
        mappingConfig?: { hsnMode: string; acknowledgedUnmappedSheets: string[] };
        compatibilityReport?: { comparedAgainstVersion?: string };
        mappingUpdatedBy?: string;
        mappingUpdatedAt?: string;
        activatedAt?: string;
        deactivatedAt?: string;
        validatedSheets?: string[];
      }>;
    };
    assert.equal(
      persistedTpls.filter((t) => t.status === 'active').length,
      1,
      'Exactly one template must remain active after restart'
    );
    const pV20 = persistedTpls.find((t) => t.id === pgTplV20.id)!;
    const pV22 = persistedTpls.find((t) => t.id === pgTplV22.id)!;
    const pLegacy = persistedTpls.find((t) => t.id === legacyTplId)!;
    assert.equal(pV20.status, 'active');
    assert.equal(pV20.mappingConfig?.hsnMode, 'single');
    assert.ok(pV20.activatedAt);
    assert.equal(pV22.status, 'inactive');
    assert.equal(pV22.schemaVersion, 2);
    assert.ok(pV22.structureFingerprint);
    assert.equal(pV22.discoveredSchema?.sheetCount, 9);
    assert.equal(pV22.mappingConfig?.hsnMode, 'split');
    assert.deepEqual(pV22.mappingConfig?.acknowledgedUnmappedSheets, ['future_schedule_x']);
    assert.equal(pV22.compatibilityReport?.comparedAgainstVersion, 'V2.0');
    assert.equal(pV22.mappingUpdatedBy, adminSession3.user.id);
    assert.ok(pV22.mappingUpdatedAt);
    assert.ok(pV22.deactivatedAt);
    assert.equal(pLegacy.status, 'inactive');
    assert.equal(pLegacy.schemaVersion, 1);
    assert.equal(pLegacy.validatedSheets?.length, 7);

    // Verify original template binaries for BOTH V2.0 and V2.2 match exact SHA-256 after restart
    const tplV20DlRes = await fetch(
      `${boot2.baseUrl}/api/admin/gstr1/templates/${pgTplV20.id}/download`,
      { headers: { Authorization: `Bearer ${adminSession3.token}` } }
    );
    assert.equal(tplV20DlRes.status, 200);
    assert.equal(
      sha256(await tplV20DlRes.arrayBuffer()),
      pgV20Sha,
      'V2.0 template binary SHA-256 must match original upload after restart'
    );

    const tplV22DlRes = await fetch(
      `${boot2.baseUrl}/api/admin/gstr1/templates/${pgTplV22.id}/download`,
      { headers: { Authorization: `Bearer ${adminSession3.token}` } }
    );
    assert.equal(tplV22DlRes.status, 200);
    assert.equal(
      sha256(await tplV22DlRes.arrayBuffer()),
      pgV22Sha,
      'V2.2 template binary SHA-256 must match original upload after restart'
    );

    // Verify historical exports list preserves BOTH exports + frozen mappingSnapshots after restart
    const histExpRes = await fetch(
      `${boot2.baseUrl}/api/clients/${client1.id}/gstr1/exports`,
      { headers: { Authorization: `Bearer ${adminSession3.token}` } }
    );
    assert.equal(histExpRes.status, 200);
    const { exports: persistedGstr1Exports } = (await histExpRes.json()) as {
      exports: Array<{
        id: string;
        templateVersion: string;
        filename: string;
        mappingSnapshot?: { hsnMode: string; templateVersion: string; sheets: unknown[] };
      }>;
    };
    const pExpV20 = persistedGstr1Exports.find((e) => e.id === expV20.id)!;
    const pExpV22 = persistedGstr1Exports.find((e) => e.id === expV22.id)!;
    assert.ok(pExpV20 && pExpV22, 'Both historical V2.0 and V2.2 exports must persist across restart');
    assert.equal(pExpV20.templateVersion, 'V2.0');
    assert.equal(pExpV20.mappingSnapshot?.hsnMode, 'single');
    assert.equal(pExpV22.templateVersion, 'V2.2');
    assert.equal(pExpV22.mappingSnapshot?.hsnMode, 'split');

    // Verify BOTH historical export binaries remain downloadable with exact SHA-256 & intact worksheets
    const expV20DlAfter = await fetch(
      `${boot2.baseUrl}/api/clients/${client1.id}/gstr1/exports/${expV20.id}/download`,
      { headers: { Authorization: `Bearer ${adminSession3.token}` } }
    );
    assert.equal(expV20DlAfter.status, 200);
    const expV20BufAfter = Buffer.from(await expV20DlAfter.arrayBuffer());
    assert.equal(sha256(expV20BufAfter), expV20ShaBefore);
    const wbV20Check = new ExcelJS.Workbook();
    await wbV20Check.xlsx.load(expV20BufAfter as unknown as Parameters<typeof wbV20Check.xlsx.load>[0]);
    assert.ok(wbV20Check.getWorksheet('hsn'), 'Historical V2.0 export must still contain single hsn sheet');

    const expV22DlAfter = await fetch(
      `${boot2.baseUrl}/api/clients/${client1.id}/gstr1/exports/${expV22.id}/download`,
      { headers: { Authorization: `Bearer ${adminSession3.token}` } }
    );
    assert.equal(expV22DlAfter.status, 200);
    const expV22BufAfter = Buffer.from(await expV22DlAfter.arrayBuffer());
    assert.equal(sha256(expV22BufAfter), expV22ShaBefore);
    const wbV22Check = new ExcelJS.Workbook();
    await wbV22Check.xlsx.load(expV22BufAfter as unknown as Parameters<typeof wbV22Check.xlsx.load>[0]);
    assert.ok(wbV22Check.getWorksheet('hsn(b2b)'), 'Historical V2.2 export must still contain hsn(b2b)');
    assert.ok(wbV22Check.getWorksheet('hsn(b2c)'), 'Historical V2.2 export must still contain hsn(b2c)');

    // I.6 Historical export & template binary-path immutability at PostgreSQL layer
    const origExpV20Filename = pExpV20.filename;
    const origTplV20Path = pgTplV20.storedFilePath;
    await storage.updateDb((state) => {
      const targetExp = state.gstr1Exports?.find((e) => e.id === expV20.id);
      if (targetExp) {
        targetExp.templateVersion = 'TAMPERED';
        targetExp.filename = 'tampered.xlsx';
        if (targetExp.mappingSnapshot) {
          targetExp.mappingSnapshot.hsnMode = 'split';
        }
      }
      const targetTpl = state.gstr1Templates?.find((t) => t.id === pgTplV20.id);
      if (targetTpl) {
        targetTpl.storedFilePath = 'tampered_path.xlsx';
      }
    });
    // Re-hydrate from PG: immutable fields MUST remain untouched!
    await storage.resetStorageRuntimeStateForTesting();
    storage.setPgPoolForTesting(mockPg);
    await storage.initializeStorage();
    const afterTamperDb = await storage.readDb();
    const immutableExp = afterTamperDb.gstr1Exports?.find((e) => e.id === expV20.id)!;
    assert.equal(immutableExp.templateVersion, 'V2.0', 'Historical gstr1_exports row must be immutable in PG');
    assert.equal(immutableExp.filename, origExpV20Filename);
    assert.equal(immutableExp.mappingSnapshot?.hsnMode, 'single');
    const immutableTpl = afterTamperDb.gstr1Templates?.find((t) => t.id === pgTplV20.id)!;
    assert.equal(
      immutableTpl.storedFilePath,
      origTplV20Path,
      'Original template storedFilePath binding must remain immutable in PG'
    );

    // I.7 Interrupted Upload & Incomplete Draft Recovery
    // (a) Stale .tmp cleanup removes orphaned temp files without touching committed .xlsx binaries
    const { cleanupStaleGstr1TempFiles } = await import('../src/server/gstr1Template.ts');
    const staleTplTmp = path.join(storage.TEMPLATES_DIR, 'interrupted_upload.xlsx.9999.tmp');
    const staleExpDir = storage.resolveSafeStoragePath(storage.EXPORTS_DIR, client1.id);
    await fs.mkdir(staleExpDir, { recursive: true });
    const staleExpTmp = path.join(staleExpDir, 'interrupted_export.xlsx.9999.tmp');
    await fs.writeFile(staleTplTmp, Buffer.from('partial-upload'));
    await fs.writeFile(staleExpTmp, Buffer.from('partial-export'));
    const cleanedPaths = await cleanupStaleGstr1TempFiles();
    assert.ok(cleanedPaths.length >= 2, `Expected at least 2 stale .tmp files cleaned, got ${cleanedPaths.length}`);
    await assert.rejects(() => fs.access(staleTplTmp));
    await assert.rejects(() => fs.access(staleExpTmp));
    // Committed template binary is untouched
    const committedTplBuf = await fs.readFile(
      storage.resolveSafeStoragePath(storage.TEMPLATES_DIR, origTplV20Path)
    );
    assert.equal(sha256(committedTplBuf), pgV20Sha);

    // (b) Interrupted DB commit on template upload cleans up orphan .xlsx file and keeps active V2.0 intact
    const tplFilesBeforeFail = (await fs.readdir(storage.TEMPLATES_DIR)).sort();
    mockPg.failNextGstr1TemplateInsert = true;
    const failForm = new FormData();
    failForm.append(
      'file',
      new Blob([new Uint8Array(pgV22Buf)], {
        type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
      }),
      'GSTR1_Interrupted_DB_Fail.xlsx'
    );
    failForm.append('version', 'V2.3-fail');
    const failUploadRes = await fetch(`${boot2.baseUrl}/api/admin/gstr1/templates/upload`, {
      method: 'POST',
      headers: { Authorization: `Bearer ${adminSession3.token}` },
      body: failForm,
    });
    assert.equal(failUploadRes.status, 500);
    const tplFilesAfterFail = (await fs.readdir(storage.TEMPLATES_DIR)).sort();
    assert.deepEqual(
      tplFilesAfterFail,
      tplFilesBeforeFail,
      'Failed DB commit during template upload must clean up orphan .xlsx file from disk'
    );
    assert.equal(
      (await storage.readDb()).gstr1Templates?.find((t) => t.status === 'active')?.id,
      pgTplV20.id,
      'Active V2.0 template must remain unaffected after interrupted upload'
    );

    // (c) Incomplete draft record (binary exists on disk, discoveredSchema & mappingConfig missing, validatedSheets empty)
    const incompleteDraftId = crypto.randomUUID();
    const incompleteDraftRel = `${incompleteDraftId}_incomplete_draft.xlsx`;
    await fs.writeFile(
      storage.resolveSafeStoragePath(storage.TEMPLATES_DIR, incompleteDraftRel),
      pgV20Buf
    );
    await storage.updateDb((state) => {
      state.gstr1Templates = state.gstr1Templates || [];
      state.gstr1Templates.push({
        id: incompleteDraftId,
        filename: 'GSTR1_Incomplete_Draft.xlsx',
        version: 'V2.0-incomplete',
        storedFilePath: incompleteDraftRel,
        fileSizeBytes: pgV20Buf.length,
        status: 'draft',
        validatedSheets: [],
        validationSummary: { allSheetNames: [], warnings: [] },
        schemaVersion: 2,
        uploadedBy: adminSession3.user.id,
        uploadedAt: nowIso,
      });
    });
    const recoverValidateRes = await fetch(
      `${boot2.baseUrl}/api/admin/gstr1/templates/${incompleteDraftId}/validate-mapping`,
      {
        method: 'POST',
        headers: {
          'Content-Type': 'application/json',
          Authorization: `Bearer ${adminSession3.token}`,
        },
        body: JSON.stringify({}),
      }
    );
    assert.equal(recoverValidateRes.status, 200, 'Incomplete draft must recover cleanly via re-discovery');
    const recoverValidateJson = (await recoverValidateRes.json()) as {
      validation: { valid: boolean; errors: unknown[] };
      compatibilityReport: {
        hsnModeAfter: string;
        newSheetCount: number;
        readiness: string;
        blockers: string[];
      };
    };
    assert.equal(recoverValidateJson.validation.valid, true);
    assert.equal(recoverValidateJson.validation.errors.length, 0);
    assert.equal(recoverValidateJson.compatibilityReport.newSheetCount, 7);
    assert.equal(recoverValidateJson.compatibilityReport.hsnModeAfter, 'single');
    assert.equal(recoverValidateJson.compatibilityReport.blockers.length, 0);
    assert.notEqual(recoverValidateJson.compatibilityReport.readiness, 'blocked');

    // (d) Missing-binary draft record fails cleanly (400 on validate/activate, 404 on download) without disturbing active V2.0
    const missingBinDraftId = crypto.randomUUID();
    await storage.updateDb((state) => {
      state.gstr1Templates = state.gstr1Templates || [];
      state.gstr1Templates.push({
        id: missingBinDraftId,
        filename: 'GSTR1_Missing_Binary.xlsx',
        version: 'V2.0-missing',
        storedFilePath: `${missingBinDraftId}_does_not_exist.xlsx`,
        fileSizeBytes: 1234,
        status: 'draft',
        validatedSheets: [],
        validationSummary: { allSheetNames: [], warnings: [] },
        schemaVersion: 2,
        uploadedBy: adminSession3.user.id,
        uploadedAt: nowIso,
      });
    });
    const missingActRes = await fetch(
      `${boot2.baseUrl}/api/admin/gstr1/templates/${missingBinDraftId}/activate`,
      { method: 'POST', headers: { Authorization: `Bearer ${adminSession3.token}` } }
    );
    assert.equal(missingActRes.status, 400);
    const missingValRes = await fetch(
      `${boot2.baseUrl}/api/admin/gstr1/templates/${missingBinDraftId}/validate-mapping`,
      {
        method: 'POST',
        headers: {
          'Content-Type': 'application/json',
          Authorization: `Bearer ${adminSession3.token}`,
        },
        body: JSON.stringify({}),
      }
    );
    assert.equal(missingValRes.status, 400);
    const missingDlRes = await fetch(
      `${boot2.baseUrl}/api/admin/gstr1/templates/${missingBinDraftId}/download`,
      { headers: { Authorization: `Bearer ${adminSession3.token}` } }
    );
    assert.equal(missingDlRes.status, 404);
    assert.equal(
      (await storage.readDb()).gstr1Templates?.find((t) => t.status === 'active')?.id,
      pgTplV20.id,
      'Active V2.0 must stay active after failed missing-binary draft operations'
    );

    // Scenario: Safe one-time migration from legacy store.json -> empty PostgreSQL + backup creation + no overwrite
    const legacyJsonPath = path.join(tmpRoot, 'legacy_store.json');
    const legacyUserId = crypto.randomUUID();
    const legacyClientId = crypto.randomUUID();
    await fs.writeFile(
      legacyJsonPath,
      JSON.stringify({
        users: [
          {
            id: legacyUserId,
            name: 'Legacy Admin',
            email: 'legacy@test.local',
            role: 'admin',
            passwordHash: auth.hashPassword('LegacyPass#2026'),
            assignedClientIds: [],
            active: true,
            createdAt: nowIso,
            updatedAt: nowIso,
          },
        ],
        clients: [
          {
            id: legacyClientId,
            name: 'LEGACY CLIENT',
            gstin: '07DRCPS8617F2ZH',
            stateCode: '07',
            defaultFinancialYear: '2026-27',
            defaultReturnPeriod: '10/2026',
            createdBy: legacyUserId,
            createdAt: nowIso,
            updatedAt: nowIso,
          },
        ],
        batches: [],
        invoices: [],
        exports: [],
        reconciliations: [],
        settings: {
          companyName: 'LEGACY CO',
          defaultRoundOffTolerance: '1.00',
          backupRetentionDays: 365,
        },
      }),
      'utf8'
    );

    const pgStoreMod = await import('../src/server/pgStore.ts');
    const freshPg = new MockPersistentPgPool();
    await pgStoreMod.runPgMigrations(freshPg);
    const mig1 = await pgStoreMod.migrateLegacyJsonStoreToPgIfEmpty(freshPg, legacyJsonPath);
    assert.equal(mig1.migrated, true);
    assert.ok(mig1.backupPath);
    assert.equal(freshPg.clients.size, 1);

    // Calling migration a second time on already-populated PG must NEVER overwrite or duplicate!
    const mig2 = await pgStoreMod.migrateLegacyJsonStoreToPgIfEmpty(freshPg, legacyJsonPath);
    assert.equal(mig2.migrated, false);
    assert.equal(freshPg.clients.size, 1);

    // Fail-loudly test: unreachable DATABASE_URL must throw instead of silently falling back to local JSON
    await storage.resetStorageRuntimeStateForTesting();
    storage.setPgPoolForTesting(null);
    process.env.DATABASE_URL = 'postgresql://bad:SuperSecretBootPass@127.0.0.1:1/nonexistent';
    await assert.rejects(
      () => storage.initializeStorage(),
      (err: unknown) => {
        const msg = err instanceof Error ? err.message : String(err);
        assert.match(msg, /Refusing to fall back to ephemeral local JSON storage/);
        assert.ok(!msg.includes('SuperSecretBootPass'), 'Startup error must not leak DB password');
        return true;
      }
    );
    delete process.env.DATABASE_URL;

    // -------------------------------------------------------------------------
    // Production Safety Safeguard 1: Graceful Shutdown (SIGTERM / SIGINT)
    // -------------------------------------------------------------------------
    const { createGracefulShutdownController } = await import('../server.ts');

    let slowStartedResolve!: () => void;
    const slowStarted = new Promise<void>((r) => {
      slowStartedResolve = r;
    });
    let inFlightCompleted = false;
    let storageClosedAfterInFlight = false;
    let closeCalls = 0;
    const exitCodes: number[] = [];

    const drainServer = http.createServer((req, res) => {
      if (req.url === '/slow') {
        slowStartedResolve();
        setTimeout(() => {
          inFlightCompleted = true;
          res.writeHead(200, { 'Content-Type': 'text/plain' });
          res.end('completed-in-flight');
        }, 120);
        return;
      }
      res.writeHead(200);
      res.end('ok');
    });
    await new Promise<void>((resolve) => drainServer.listen(0, '127.0.0.1', resolve));
    const drainPort = (drainServer.address() as AddressInfo).port;

    const shutdownLogs: string[] = [];
    const silentLogger = {
      log: (msg: unknown) => shutdownLogs.push(String(msg)),
      error: (msg: unknown) => shutdownLogs.push(String(msg)),
    };

    const shutdown = createGracefulShutdownController({
      server: drainServer,
      timeoutMs: 3000,
      closeStorageFn: async () => {
        closeCalls++;
        storageClosedAfterInFlight = inFlightCompleted;
      },
      onComplete: (code) => exitCodes.push(code),
      logger: silentLogger,
    });

    // Start an in-flight request, wait until handler begins, then trigger duplicate SIGTERM + SIGINT
    const inFlightReq = fetch(`http://127.0.0.1:${drainPort}/slow`);
    await slowStarted;

    const p1 = shutdown('SIGTERM');
    const p2 = shutdown('SIGINT');
    assert.strictEqual(p1, p2, 'Duplicate shutdown signals must return the same in-flight promise');

    // New requests after shutdown started must be refused
    await assert.rejects(() => fetch(`http://127.0.0.1:${drainPort}/ok`));

    // In-flight request must still finish cleanly
    const slowRes = await inFlightReq;
    assert.equal(slowRes.status, 200);
    assert.equal(await slowRes.text(), 'completed-in-flight');

    const exitCode1 = await p1;
    assert.equal(exitCode1, 0);
    assert.equal(closeCalls, 1, 'Storage pool must be closed exactly once');
    assert.equal(storageClosedAfterInFlight, true, 'Pool must close after in-flight request completes');
    assert.deepEqual(exitCodes, [0]);

    // Timeout enforcement test: stalled connection must not hang shutdown indefinitely
    let stalledStartedResolve!: () => void;
    const stalledStarted = new Promise<void>((r) => {
      stalledStartedResolve = r;
    });
    const stalledServer = http.createServer((_req, _res) => {
      stalledStartedResolve();
      // Intentionally never responds to test graceful timeout fallback
    });
    await new Promise<void>((resolve) => stalledServer.listen(0, '127.0.0.1', resolve));
    const stalledPort = (stalledServer.address() as AddressInfo).port;
    let stalledPoolClosed = false;
    const stalledShutdown = createGracefulShutdownController({
      server: stalledServer,
      timeoutMs: 120,
      closeStorageFn: async () => {
        stalledPoolClosed = true;
      },
      logger: silentLogger,
    });

    const stalledFetch = fetch(`http://127.0.0.1:${stalledPort}/hang`).catch(() => null);
    await stalledStarted;
    const t0 = Date.now();
    const stalledCode = await stalledShutdown('SIGTERM');
    const elapsedMs = Date.now() - t0;
    await stalledFetch;
    assert.equal(stalledCode, 0);
    assert.equal(stalledPoolClosed, true, 'Storage pool must still close when drain times out');
    assert.ok(elapsedMs < 2000, `Shutdown timeout must bound waiting (took ${elapsedMs}ms)`);

    // -------------------------------------------------------------------------
    // Production Safety Safeguard 2: PostgreSQL Pool Error Listener & Redaction
    // -------------------------------------------------------------------------
    const realPool = pgStoreMod.createPgPool(
      'postgresql://realuser:NeverLeakThis99@127.0.0.1:5432/legomark_test'
    ) as PgPoolLike & EventEmitter;
    assert.ok(
      typeof realPool.listenerCount === 'function' && realPool.listenerCount('error') >= 1,
      'createPgPool must attach an idle-client error listener'
    );
    await realPool.end();

    const emitterPool = Object.assign(new EventEmitter(), {
      query: async () => ({ rows: [] }),
      connect: async () => ({ query: async () => ({ rows: [] }), release: () => {} }),
      end: async () => {},
    }) as unknown as PgPoolLike & EventEmitter;

    const loggedPoolErrors: string[] = [];
    const capturedSafeInfo: Array<{ code?: string; message: string }> = [];
    pgStoreMod.attachPgPoolErrorListener(emitterPool, {
      logger: { error: (...args: unknown[]) => loggedPoolErrors.push(args.map(String).join(' ')) },
      onPoolError: (info) => capturedSafeInfo.push(info),
    });

    const simulatedDbErr = Object.assign(
      new Error(
        'Connection terminated unexpectedly for postgresql://dbadmin:SuperSecretPass99@pg.coolify.internal:5432/legomark password=ExtraSecret42'
      ),
      { code: '57P01' }
    );
    emitterPool.emit('error', simulatedDbErr);

    assert.equal(loggedPoolErrors.length, 1);
    assert.ok(loggedPoolErrors[0].includes('[code=57P01]'), 'Must log actionable PG error code');
    assert.ok(
      loggedPoolErrors[0].includes('postgresql://[REDACTED]'),
      'Must redact PostgreSQL connection URI'
    );
    assert.ok(!loggedPoolErrors[0].includes('SuperSecretPass99'), 'Must never log URI password');
    assert.ok(!loggedPoolErrors[0].includes('ExtraSecret42'), 'Must never log password= value');
    assert.ok(!loggedPoolErrors[0].includes('dbadmin'), 'Must never log DB username from URI');
    assert.equal(capturedSafeInfo[0]?.code, '57P01');

    // -------------------------------------------------------------------------
    // Production Safety Safeguard 3: Production Fail-Closed & Live Health Check
    // -------------------------------------------------------------------------
    const prevNodeEnv = process.env.NODE_ENV;
    try {
      // 3a. NODE_ENV=production without DATABASE_URL MUST fail startup (never fall back to local JSON)
      await storage.resetStorageRuntimeStateForTesting();
      storage.setPgPoolForTesting(null);
      delete process.env.DATABASE_URL;
      process.env.NODE_ENV = 'production';
      await assert.rejects(
        () => storage.initializeStorage(),
        /DATABASE_URL is required when NODE_ENV=production/
      );

      // 3b. NODE_ENV=development without DATABASE_URL preserves local JSON behavior
      await storage.resetStorageRuntimeStateForTesting();
      process.env.NODE_ENV = 'development';
      const devDiag = await storage.initializeStorage();
      assert.equal(devDiag.activeBackend, 'local-json');
      assert.equal(devDiag.databaseConnected, false);

      // 3c. Live /api/health probe reflects actual PostgreSQL connectivity (200 healthy -> 503 outage -> 200 recovered)
      await storage.resetStorageRuntimeStateForTesting();
      storage.setPgPoolForTesting(mockPg);
      process.env.NODE_ENV = 'production';
      await storage.initializeStorage();

      mockPg.failSelect1 = false;
      const healthOkRes = await fetch(`${boot2.baseUrl}/api/health`);
      assert.equal(healthOkRes.status, 200);
      const healthOkJson = (await healthOkRes.json()) as {
        ok: boolean;
        databaseMode: string;
        databaseConnected: boolean;
        storageWritable: boolean;
      };
      assert.equal(healthOkJson.ok, true);
      assert.equal(healthOkJson.databaseMode, 'postgresql');
      assert.equal(healthOkJson.databaseConnected, true);
      assert.equal(healthOkJson.storageWritable, true);

      // Simulate PostgreSQL going offline after startup
      mockPg.failSelect1 = true;
      const healthDownRes = await fetch(`${boot2.baseUrl}/api/health`);
      assert.equal(healthDownRes.status, 503);
      const healthDownJson = (await healthDownRes.json()) as {
        ok: boolean;
        databaseMode: string;
        databaseConnected: boolean;
        storageWritable: boolean;
      };
      assert.equal(healthDownJson.ok, false);
      assert.equal(healthDownJson.databaseMode, 'postgresql');
      assert.equal(healthDownJson.databaseConnected, false);

      // Simulate PostgreSQL recovery
      mockPg.failSelect1 = false;
      const healthRecRes = await fetch(`${boot2.baseUrl}/api/health`);
      assert.equal(healthRecRes.status, 200);
      const healthRecJson = (await healthRecRes.json()) as {
        ok: boolean;
        databaseConnected: boolean;
      };
      assert.equal(healthRecJson.ok, true);
      assert.equal(healthRecJson.databaseConnected, true);
    } finally {
      mockPg.failSelect1 = false;
      if (prevNodeEnv === undefined) delete process.env.NODE_ENV;
      else process.env.NODE_ENV = prevNodeEnv;
    }

    console.log(
      '10. PostgreSQL persistence, migrations, logout/login, restart, file storage & production-safety tests PASSED!'
    );
  } finally {
    if (httpServer) {
      await new Promise<void>((resolve) => httpServer!.close(() => resolve()));
    }
    await fs.rm(tmpRoot, { recursive: true, force: true });
  }
}

runPersistenceTests().catch((err) => {
  console.error('Persistence test failed:', err);
  process.exit(1);
});
