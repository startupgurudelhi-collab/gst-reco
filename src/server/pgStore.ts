import fs from 'fs/promises';
import path from 'path';
import pg from 'pg';
import type {
  AppSettings,
  BusyExportRecord,
  ClientRecord,
  DocumentBatch,
  ExtractedInvoice,
  InvoiceLineItem,
  PortalSourceFormat,
  ReconciliationResultRow,
  ReconciliationRun,
  UserRecord,
} from '../shared/types.ts';
import type { DatabaseState } from './storage.ts';

const { Pool } = pg;

export interface PgQueryResult<T = Record<string, unknown>> {
  rows: T[];
  rowCount?: number | null;
}

export interface PgClientLike {
  query<T = Record<string, unknown>>(text: string, values?: unknown[]): Promise<PgQueryResult<T>>;
  release(): void;
}

export interface PgPoolLike {
  query<T = Record<string, unknown>>(text: string, values?: unknown[]): Promise<PgQueryResult<T>>;
  connect(): Promise<PgClientLike>;
  end(): Promise<void>;
  on?(event: 'error', listener: (err: Error) => void): unknown;
}

const UUID_REGEX = /^[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}$/i;
const ADVISORY_LOCK_KEY = 74829103;

const DEFAULT_SETTINGS: AppSettings = {
  companyName: 'LEGOMARK INDIA',
  defaultRoundOffTolerance: '1.00',
  backupRetentionDays: 365,
};

function toNullableUuid(val: string | undefined | null, validUserIds?: Set<string>): string | null {
  const trimmed = (val || '').trim();
  if (!trimmed || !UUID_REGEX.test(trimmed)) return null;
  if (validUserIds && !validUserIds.has(trimmed)) return null;
  return trimmed;
}

function toIsoString(val: unknown): string {
  if (!val) return new Date().toISOString();
  if (val instanceof Date) return val.toISOString();
  return String(val);
}

function toFixed2(val: unknown): string {
  const num = Number(val ?? 0);
  return Number.isFinite(num) ? num.toFixed(2) : '0.00';
}

function toCleanQty(val: unknown): string {
  if (val === null || val === undefined || val === '') return '1';
  const str = String(val);
  if (/^\d+\.\d+$/.test(str)) {
    return str.replace(/(\.\d*?[1-9])0+$/, '$1').replace(/\.0+$/, '');
  }
  return str;
}

function toCleanRate(val: unknown): string {
  if (val === null || val === undefined || val === '') return '0';
  const str = String(val);
  if (/^-?\d+\.\d+$/.test(str)) {
    return str.replace(/(\.\d*?[1-9])0+$/, '$1').replace(/\.0+$/, '');
  }
  return str;
}

function toNumericParam(val: string | number | undefined | null): string {
  const cleaned = String(val ?? '0').replace(/[,\s₹$]/g, '').trim();
  if (!cleaned || isNaN(Number(cleaned))) return '0';
  return cleaned;
}

export function sanitizeDatabaseErrorMessage(err: unknown): string {
  const raw = err instanceof Error ? err.message : String(err ?? 'Unknown database error');
  return raw
    .replace(/postgres(?:ql)?:\/\/[^\s'"`]+/gi, 'postgresql://[REDACTED]')
    .replace(/(password\s*[:=]\s*)([^\s,;'"`]+)/gi, '$1[REDACTED]');
}

export function attachPgPoolErrorListener(
  pool: PgPoolLike,
  options?: {
    logger?: Pick<typeof console, 'error'>;
    onPoolError?: (safeInfo: { code?: string; message: string }) => void;
  }
): void {
  if (typeof pool.on !== 'function') return;
  const logger = options?.logger ?? console;
  pool.on('error', (err: Error) => {
    const pgErr = err as Error & { code?: string };
    const safeMessage = sanitizeDatabaseErrorMessage(pgErr);
    const codeTag = pgErr.code ? ` [code=${pgErr.code}]` : '';
    logger.error(
      `[PostgreSQL Pool Error] Unexpected idle database client error${codeTag}: ${safeMessage}. ` +
        'Check PostgreSQL service availability; subsequent requests will attempt fresh connections from the pool.'
    );
    options?.onPoolError?.({ code: pgErr.code, message: safeMessage });
  });
}

export function createPgPool(databaseUrl: string): PgPoolLike {
  const sslForced =
    process.env.DATABASE_SSL === 'true' ||
    process.env.PGSSLMODE === 'require' ||
    /[?&]sslmode=(require|verify-ca|verify-full)/i.test(databaseUrl);

  const pool = new Pool({
    connectionString: databaseUrl,
    max: 10,
    idleTimeoutMillis: 30000,
    connectionTimeoutMillis: 15000,
    ...(sslForced
      ? {
          ssl: {
            rejectUnauthorized: process.env.DATABASE_SSL_REJECT_UNAUTHORIZED === 'true',
          },
        }
      : {}),
  }) as unknown as PgPoolLike;

  attachPgPoolErrorListener(pool);
  return pool;
}

export async function runPgMigrations(
  pool: PgPoolLike,
  migrationsDir = path.resolve(process.cwd(), 'migrations')
): Promise<string[]> {
  await pool.query(`
    CREATE TABLE IF NOT EXISTS schema_migrations (
      version TEXT PRIMARY KEY,
      applied_at TIMESTAMPTZ NOT NULL DEFAULT NOW()
    )
  `);

  const appliedRes = await pool.query<{ version: string }>(
    'SELECT version FROM schema_migrations ORDER BY version ASC'
  );
  const applied = new Set(appliedRes.rows.map((r) => r.version));

  const entries = await fs.readdir(migrationsDir);
  const sqlFiles = entries.filter((f) => f.endsWith('.sql')).sort();
  const newlyApplied: string[] = [];

  for (const filename of sqlFiles) {
    if (applied.has(filename)) continue;
    const sqlPath = path.resolve(migrationsDir, filename);
    const sql = await fs.readFile(sqlPath, 'utf8');
    const client = await pool.connect();
    try {
      await client.query('BEGIN');
      await client.query(sql);
      await client.query(
        'INSERT INTO schema_migrations (version) VALUES ($1) ON CONFLICT (version) DO NOTHING',
        [filename]
      );
      await client.query('COMMIT');
      newlyApplied.push(filename);
    } catch (err) {
      await client.query('ROLLBACK').catch(() => {});
      throw new Error(
        `PostgreSQL migration "${filename}" failed: ${err instanceof Error ? err.message : String(err)}`
      );
    } finally {
      client.release();
    }
  }

  return newlyApplied;
}

export async function loadStateFromPg(executor: Pick<PgClientLike, 'query'>): Promise<DatabaseState> {
  const [
    usersRes,
    assignRes,
    clientsRes,
    batchesRes,
    invoicesRes,
    itemsRes,
    exportsRes,
    runsRes,
    rowsRes,
    settingsRes,
  ] = await Promise.all([
    executor.query<Record<string, unknown>>('SELECT * FROM users ORDER BY created_at ASC, id ASC'),
    executor.query<{ user_id: string; client_id: string }>(
      'SELECT user_id, client_id FROM staff_client_assignments ORDER BY assigned_at ASC, client_id ASC'
    ),
    executor.query<Record<string, unknown>>('SELECT * FROM clients ORDER BY created_at ASC, id ASC'),
    executor.query<Record<string, unknown>>(
      'SELECT * FROM document_batches ORDER BY created_at ASC, id ASC'
    ),
    executor.query<Record<string, unknown>>(
      'SELECT * FROM extracted_invoices ORDER BY created_at ASC, id ASC'
    ),
    executor.query<Record<string, unknown>>(
      'SELECT * FROM invoice_line_items ORDER BY invoice_id ASC, sl_no ASC, id ASC'
    ),
    executor.query<Record<string, unknown>>(
      'SELECT * FROM busy_exports ORDER BY created_at ASC, id ASC'
    ),
    executor.query<Record<string, unknown>>(
      'SELECT * FROM reconciliation_runs ORDER BY created_at ASC, id ASC'
    ),
    executor.query<Record<string, unknown>>(
      'SELECT * FROM reconciliation_rows ORDER BY run_id ASC, row_order ASC, id ASC'
    ),
    executor.query<Record<string, unknown>>('SELECT * FROM app_settings WHERE id = 1'),
  ]);

  const assignmentsByUser = new Map<string, string[]>();
  for (const row of assignRes.rows) {
    const list = assignmentsByUser.get(row.user_id) || [];
    list.push(row.client_id);
    assignmentsByUser.set(row.user_id, list);
  }

  const users: UserRecord[] = usersRes.rows.map((r) => ({
    id: String(r.id),
    name: String(r.name),
    email: String(r.email),
    role: r.role as UserRecord['role'],
    passwordHash: String(r.password_hash),
    assignedClientIds: assignmentsByUser.get(String(r.id)) || [],
    active: Boolean(r.active),
    createdAt: toIsoString(r.created_at),
    updatedAt: toIsoString(r.updated_at),
  }));

  const clients: ClientRecord[] = clientsRes.rows.map((r) => ({
    id: String(r.id),
    name: String(r.name),
    gstin: String(r.gstin),
    stateCode: String(r.state_code),
    defaultFinancialYear: String(r.default_financial_year),
    defaultReturnPeriod: String(r.default_return_period),
    ...(r.notes !== null && r.notes !== undefined ? { notes: String(r.notes) } : {}),
    createdBy: r.created_by ? String(r.created_by) : '',
    createdAt: toIsoString(r.created_at),
    updatedAt: toIsoString(r.updated_at),
  }));

  const batches: DocumentBatch[] = batchesRes.rows.map((r) => ({
    id: String(r.id),
    clientId: String(r.client_id),
    category: r.category as DocumentBatch['category'],
    financialYear: String(r.financial_year),
    returnPeriod: String(r.return_period),
    originalFilename: String(r.original_filename),
    storedFilePath: String(r.stored_file_path),
    fileSizeBytes: Number(r.file_size_bytes || 0),
    pageCount: Number(r.page_count || 0),
    status: r.status as DocumentBatch['status'],
    ...(r.error_message ? { errorMessage: String(r.error_message) } : {}),
    ...(r.model_used ? { modelUsed: String(r.model_used) } : {}),
    ...(r.attempted_model ? { attemptedModel: String(r.attempted_model) } : {}),
    ...(r.alternative_model ? { alternativeModel: String(r.alternative_model) } : {}),
    invoiceCount: Number(r.invoice_count || 0),
    uploadedBy: r.uploaded_by ? String(r.uploaded_by) : '',
    createdAt: toIsoString(r.created_at),
    updatedAt: toIsoString(r.updated_at),
  }));

  const itemsByInvoice = new Map<string, InvoiceLineItem[]>();
  for (const r of itemsRes.rows) {
    const invId = String(r.invoice_id);
    const list = itemsByInvoice.get(invId) || [];
    list.push({
      id: String(r.id),
      slNo: Number(r.sl_no),
      description: String(r.description),
      hsnCode: String(r.hsn_code || ''),
      quantity: toCleanQty(r.quantity),
      units: String(r.units || 'NOS'),
      rate: toFixed2(r.rate),
      discount: toFixed2(r.discount),
      taxableValue: toFixed2(r.taxable_value),
      gstRate: toCleanRate(r.gst_rate),
      cgstRate: toCleanRate(r.cgst_rate),
      cgstAmount: toFixed2(r.cgst_amount),
      sgstRate: toCleanRate(r.sgst_rate),
      sgstAmount: toFixed2(r.sgst_amount),
      igstRate: toCleanRate(r.igst_rate),
      igstAmount: toFixed2(r.igst_amount),
      cessAmount: toFixed2(r.cess_amount),
      lineTotal: toFixed2(r.line_total),
    });
    itemsByInvoice.set(invId, list);
  }

  const invoices: ExtractedInvoice[] = invoicesRes.rows.map((r) => ({
    id: String(r.id),
    batchId: String(r.batch_id),
    clientId: String(r.client_id),
    category: r.category as ExtractedInvoice['category'],
    financialYear: String(r.financial_year),
    returnPeriod: String(r.return_period),
    pageStart: Number(r.page_start),
    pageEnd: Number(r.page_end),
    docType: r.doc_type as ExtractedInvoice['docType'],
    invoiceNumber: String(r.invoice_number),
    normalizedInvoiceNo: String(r.normalized_invoice_no),
    invoiceDate: String(r.invoice_date),
    supplierName: String(r.supplier_name || ''),
    supplierGstin: String(r.supplier_gstin || ''),
    receiverName: String(r.receiver_name || ''),
    receiverGstin: String(r.receiver_gstin || ''),
    shipToName: String(r.ship_to_name || ''),
    shipToGstin: String(r.ship_to_gstin || ''),
    placeOfSupply: String(r.place_of_supply || ''),
    taxTreatment: r.tax_treatment as ExtractedInvoice['taxTreatment'],
    reverseCharge: Boolean(r.reverse_charge),
    additionalCharges: toFixed2(r.additional_charges),
    discountTotal: toFixed2(r.discount_total),
    roundOff: toFixed2(r.round_off),
    aiTaxableTotal: toFixed2(r.ai_taxable_total),
    aiCgstTotal: toFixed2(r.ai_cgst_total),
    aiSgstTotal: toFixed2(r.ai_sgst_total),
    aiIgstTotal: toFixed2(r.ai_igst_total),
    aiCessTotal: toFixed2(r.ai_cess_total),
    aiInvoiceTotal: toFixed2(r.ai_invoice_total),
    computedTaxableTotal: toFixed2(r.computed_taxable_total),
    computedCgstTotal: toFixed2(r.computed_cgst_total),
    computedSgstTotal: toFixed2(r.computed_sgst_total),
    computedIgstTotal: toFixed2(r.computed_igst_total),
    computedCessTotal: toFixed2(r.computed_cess_total),
    computedInvoiceTotal: toFixed2(r.computed_invoice_total),
    items: itemsByInvoice.get(String(r.id)) || [],
    validationIssues: Array.isArray(r.validation_issues)
      ? (r.validation_issues as ExtractedInvoice['validationIssues'])
      : [],
    reviewStatus: r.review_status as ExtractedInvoice['reviewStatus'],
    humanVerified: Boolean(r.human_verified),
    ...(r.verified_by ? { verifiedBy: String(r.verified_by) } : {}),
    ...(r.verified_at ? { verifiedAt: toIsoString(r.verified_at) } : {}),
    ...(r.notes !== null && r.notes !== undefined ? { notes: String(r.notes) } : {}),
    createdAt: toIsoString(r.created_at),
    updatedAt: toIsoString(r.updated_at),
  }));

  const exportsList: BusyExportRecord[] = exportsRes.rows.map((r) => ({
    id: String(r.id),
    clientId: String(r.client_id),
    category: r.category as BusyExportRecord['category'],
    financialYear: String(r.financial_year),
    returnPeriod: String(r.return_period),
    filename: String(r.filename),
    storedFilePath: String(r.stored_file_path),
    invoiceCount: Number(r.invoice_count),
    rowCount: Number(r.row_count),
    generatedBy: r.generated_by ? String(r.generated_by) : '',
    createdAt: toIsoString(r.created_at),
  }));

  const rowsByRun = new Map<string, ReconciliationResultRow[]>();
  for (const r of rowsRes.rows) {
    const runId = String(r.run_id);
    const list = rowsByRun.get(runId) || [];
    list.push({
      id: String(r.id),
      status: r.status as ReconciliationResultRow['status'],
      matchScore: Number(r.match_score || 0),
      reason: String(r.reason),
      supplierGstin: String(r.supplier_gstin),
      supplierName: String(r.supplier_name || ''),
      invoiceNumber: String(r.invoice_number || ''),
      ...(r.book_record ? { bookRecord: r.book_record as ReconciliationResultRow['bookRecord'] } : {}),
      ...(r.ims_record ? { imsRecord: r.ims_record as ReconciliationResultRow['imsRecord'] } : {}),
      diffTaxable: toFixed2(r.diff_taxable),
      diffCgst: toFixed2(r.diff_cgst),
      diffSgst: toFixed2(r.diff_sgst),
      diffIgst: toFixed2(r.diff_igst),
      diffCess: toFixed2(r.diff_cess),
      diffInvoiceValue: toFixed2(r.diff_invoice_value),
    });
    rowsByRun.set(runId, list);
  }

  const reconciliations: ReconciliationRun[] = runsRes.rows.map((r) => ({
    id: String(r.id),
    clientId: String(r.client_id),
    financialYear: String(r.financial_year),
    returnPeriod: String(r.return_period),
    ...(r.portal_format ? { portalFormat: r.portal_format as PortalSourceFormat } : {}),
    booksFilename: String(r.books_filename),
    booksStoredPath: String(r.books_stored_path),
    imsFilename: String(r.ims_filename),
    imsStoredPath: String(r.ims_stored_path),
    reportFilename: String(r.report_filename),
    reportStoredPath: String(r.report_stored_path),
    summary: r.summary as ReconciliationRun['summary'],
    rows: rowsByRun.get(String(r.id)) || [],
    createdBy: r.created_by ? String(r.created_by) : '',
    createdAt: toIsoString(r.created_at),
  }));

  const sRow = settingsRes.rows[0];
  const settings: AppSettings = sRow
    ? {
        companyName: String(sRow.company_name || DEFAULT_SETTINGS.companyName),
        defaultRoundOffTolerance: toFixed2(
          sRow.default_round_off_tolerance ?? DEFAULT_SETTINGS.defaultRoundOffTolerance
        ),
        backupRetentionDays: Number(
          sRow.backup_retention_days ?? DEFAULT_SETTINGS.backupRetentionDays
        ),
      }
    : { ...DEFAULT_SETTINGS };

  return {
    users,
    clients,
    batches,
    invoices,
    exports: exportsList,
    reconciliations,
    settings,
  };
}

function indexById<T extends { id: string }>(items: T[]): Map<string, T> {
  const m = new Map<string, T>();
  for (const item of items) m.set(item.id, item);
  return m;
}

function sameJson(a: unknown, b: unknown): boolean {
  return JSON.stringify(a) === JSON.stringify(b);
}

/**
 * Surgically persists only the exact rows added, updated, or deleted between `before` and `after`
 * inside an active PostgreSQL transaction. Never truncates tables or wipes untouched records.
 */
export async function applyStateDiffToPg(
  client: Pick<PgClientLike, 'query'>,
  before: DatabaseState,
  after: DatabaseState
): Promise<void> {
  const validUserIds = new Set(after.users.map((u) => u.id).filter((id) => UUID_REGEX.test(id)));

  const beforeUsers = indexById(before.users);
  const afterUsers = indexById(after.users);
  const beforeClients = indexById(before.clients);
  const afterClients = indexById(after.clients);
  const beforeBatches = indexById(before.batches);
  const afterBatches = indexById(after.batches);
  const beforeInvoices = indexById(before.invoices);
  const afterInvoices = indexById(after.invoices);
  const beforeExports = indexById(before.exports);
  const afterExports = indexById(after.exports);
  const beforeRuns = indexById(before.reconciliations);
  const afterRuns = indexById(after.reconciliations);

  // 1. Upsert users (without assignments yet, since clients might be newly inserted below)
  for (const u of after.users) {
    const prev = beforeUsers.get(u.id);
    const prevCore = prev ? { ...prev, assignedClientIds: [] } : null;
    const nextCore = { ...u, assignedClientIds: [] };
    if (prevCore && sameJson(prevCore, nextCore)) continue;

    await client.query(
      `INSERT INTO users (id, name, email, role, password_hash, active, created_at, updated_at)
       VALUES ($1, $2, $3, $4, $5, $6, $7, $8)
       ON CONFLICT (id) DO UPDATE SET
         name = EXCLUDED.name,
         email = EXCLUDED.email,
         role = EXCLUDED.role,
         password_hash = EXCLUDED.password_hash,
         active = EXCLUDED.active,
         updated_at = EXCLUDED.updated_at`,
      [u.id, u.name, u.email, u.role, u.passwordHash, u.active, u.createdAt, u.updatedAt]
    );
  }

  // 2. Upsert clients
  for (const c of after.clients) {
    const prev = beforeClients.get(c.id);
    if (prev && sameJson(prev, c)) continue;

    await client.query(
      `INSERT INTO clients (
         id, name, gstin, state_code, default_financial_year, default_return_period,
         notes, created_by, created_at, updated_at
       ) VALUES ($1, $2, $3, $4, $5, $6, $7, $8, $9, $10)
       ON CONFLICT (id) DO UPDATE SET
         name = EXCLUDED.name,
         gstin = EXCLUDED.gstin,
         state_code = EXCLUDED.state_code,
         default_financial_year = EXCLUDED.default_financial_year,
         default_return_period = EXCLUDED.default_return_period,
         notes = EXCLUDED.notes,
         updated_at = EXCLUDED.updated_at`,
      [
        c.id,
        c.name,
        c.gstin,
        c.stateCode,
        c.defaultFinancialYear,
        c.defaultReturnPeriod,
        c.notes ?? null,
        toNullableUuid(c.createdBy, validUserIds),
        c.createdAt,
        c.updatedAt,
      ]
    );
  }

  // 3. Sync staff_client_assignments for changed users
  const validClientIds = new Set(after.clients.map((c) => c.id));
  for (const u of after.users) {
    const prev = beforeUsers.get(u.id);
    const prevSet = new Set(prev?.assignedClientIds || []);
    const nextList = u.assignedClientIds.filter((cid) => validClientIds.has(cid));
    const nextSet = new Set(nextList);

    for (const cid of prevSet) {
      if (!nextSet.has(cid)) {
        await client.query(
          'DELETE FROM staff_client_assignments WHERE user_id = $1 AND client_id = $2',
          [u.id, cid]
        );
      }
    }
    for (const cid of nextSet) {
      if (!prevSet.has(cid)) {
        await client.query(
          `INSERT INTO staff_client_assignments (user_id, client_id)
           VALUES ($1, $2) ON CONFLICT (user_id, client_id) DO NOTHING`,
          [u.id, cid]
        );
      }
    }
  }

  // 4. Upsert document_batches
  for (const b of after.batches) {
    const prev = beforeBatches.get(b.id);
    if (prev && sameJson(prev, b)) continue;

    await client.query(
      `INSERT INTO document_batches (
         id, client_id, category, financial_year, return_period, original_filename,
         stored_file_path, file_size_bytes, page_count, status, error_message,
         model_used, attempted_model, alternative_model,
         invoice_count, uploaded_by, created_at, updated_at
       ) VALUES ($1, $2, $3, $4, $5, $6, $7, $8, $9, $10, $11, $12, $13, $14, $15, $16, $17, $18)
       ON CONFLICT (id) DO UPDATE SET
         category = EXCLUDED.category,
         financial_year = EXCLUDED.financial_year,
         return_period = EXCLUDED.return_period,
         original_filename = EXCLUDED.original_filename,
         stored_file_path = EXCLUDED.stored_file_path,
         file_size_bytes = EXCLUDED.file_size_bytes,
         page_count = EXCLUDED.page_count,
         status = EXCLUDED.status,
         error_message = EXCLUDED.error_message,
         model_used = EXCLUDED.model_used,
         attempted_model = EXCLUDED.attempted_model,
         alternative_model = EXCLUDED.alternative_model,
         invoice_count = EXCLUDED.invoice_count,
         updated_at = EXCLUDED.updated_at`,
      [
        b.id,
        b.clientId,
        b.category,
        b.financialYear,
        b.returnPeriod,
        b.originalFilename,
        b.storedFilePath,
        b.fileSizeBytes,
        b.pageCount,
        b.status,
        b.errorMessage ?? null,
        b.modelUsed ?? null,
        b.attemptedModel ?? null,
        b.alternativeModel ?? null,
        b.invoiceCount,
        toNullableUuid(b.uploadedBy, validUserIds),
        b.createdAt,
        b.updatedAt,
      ]
    );
  }

  // 5. Upsert extracted_invoices + sync invoice_line_items for changed invoices
  for (const inv of after.invoices) {
    const prev = beforeInvoices.get(inv.id);
    if (prev && sameJson(prev, inv)) continue;

    await client.query(
      `INSERT INTO extracted_invoices (
         id, batch_id, client_id, category, financial_year, return_period,
         page_start, page_end, doc_type, invoice_number, normalized_invoice_no,
         invoice_date, supplier_name, supplier_gstin, receiver_name, receiver_gstin,
         ship_to_name, ship_to_gstin, place_of_supply, tax_treatment, reverse_charge,
         additional_charges, discount_total, round_off,
         ai_taxable_total, ai_cgst_total, ai_sgst_total, ai_igst_total, ai_cess_total, ai_invoice_total,
         computed_taxable_total, computed_cgst_total, computed_sgst_total, computed_igst_total, computed_cess_total, computed_invoice_total,
         validation_issues, review_status, human_verified, verified_by, verified_at, notes,
         created_at, updated_at
       ) VALUES (
         $1, $2, $3, $4, $5, $6,
         $7, $8, $9, $10, $11,
         $12, $13, $14, $15, $16,
         $17, $18, $19, $20, $21,
         $22, $23, $24,
         $25, $26, $27, $28, $29, $30,
         $31, $32, $33, $34, $35, $36,
         $37::jsonb, $38, $39, $40, $41, $42,
         $43, $44
       )
       ON CONFLICT (id) DO UPDATE SET
         batch_id = EXCLUDED.batch_id,
         category = EXCLUDED.category,
         financial_year = EXCLUDED.financial_year,
         return_period = EXCLUDED.return_period,
         page_start = EXCLUDED.page_start,
         page_end = EXCLUDED.page_end,
         doc_type = EXCLUDED.doc_type,
         invoice_number = EXCLUDED.invoice_number,
         normalized_invoice_no = EXCLUDED.normalized_invoice_no,
         invoice_date = EXCLUDED.invoice_date,
         supplier_name = EXCLUDED.supplier_name,
         supplier_gstin = EXCLUDED.supplier_gstin,
         receiver_name = EXCLUDED.receiver_name,
         receiver_gstin = EXCLUDED.receiver_gstin,
         ship_to_name = EXCLUDED.ship_to_name,
         ship_to_gstin = EXCLUDED.ship_to_gstin,
         place_of_supply = EXCLUDED.place_of_supply,
         tax_treatment = EXCLUDED.tax_treatment,
         reverse_charge = EXCLUDED.reverse_charge,
         additional_charges = EXCLUDED.additional_charges,
         discount_total = EXCLUDED.discount_total,
         round_off = EXCLUDED.round_off,
         ai_taxable_total = EXCLUDED.ai_taxable_total,
         ai_cgst_total = EXCLUDED.ai_cgst_total,
         ai_sgst_total = EXCLUDED.ai_sgst_total,
         ai_igst_total = EXCLUDED.ai_igst_total,
         ai_cess_total = EXCLUDED.ai_cess_total,
         ai_invoice_total = EXCLUDED.ai_invoice_total,
         computed_taxable_total = EXCLUDED.computed_taxable_total,
         computed_cgst_total = EXCLUDED.computed_cgst_total,
         computed_sgst_total = EXCLUDED.computed_sgst_total,
         computed_igst_total = EXCLUDED.computed_igst_total,
         computed_cess_total = EXCLUDED.computed_cess_total,
         computed_invoice_total = EXCLUDED.computed_invoice_total,
         validation_issues = EXCLUDED.validation_issues,
         review_status = EXCLUDED.review_status,
         human_verified = EXCLUDED.human_verified,
         verified_by = EXCLUDED.verified_by,
         verified_at = EXCLUDED.verified_at,
         notes = EXCLUDED.notes,
         updated_at = EXCLUDED.updated_at`,
      [
        inv.id,
        inv.batchId,
        inv.clientId,
        inv.category,
        inv.financialYear,
        inv.returnPeriod,
        inv.pageStart,
        inv.pageEnd,
        inv.docType,
        inv.invoiceNumber,
        inv.normalizedInvoiceNo,
        inv.invoiceDate,
        inv.supplierName,
        inv.supplierGstin,
        inv.receiverName,
        inv.receiverGstin,
        inv.shipToName,
        inv.shipToGstin,
        inv.placeOfSupply,
        inv.taxTreatment,
        inv.reverseCharge,
        toNumericParam(inv.additionalCharges),
        toNumericParam(inv.discountTotal),
        toNumericParam(inv.roundOff),
        toNumericParam(inv.aiTaxableTotal),
        toNumericParam(inv.aiCgstTotal),
        toNumericParam(inv.aiSgstTotal),
        toNumericParam(inv.aiIgstTotal),
        toNumericParam(inv.aiCessTotal),
        toNumericParam(inv.aiInvoiceTotal),
        toNumericParam(inv.computedTaxableTotal),
        toNumericParam(inv.computedCgstTotal),
        toNumericParam(inv.computedSgstTotal),
        toNumericParam(inv.computedIgstTotal),
        toNumericParam(inv.computedCessTotal),
        toNumericParam(inv.computedInvoiceTotal),
        JSON.stringify(inv.validationIssues || []),
        inv.reviewStatus,
        inv.humanVerified,
        toNullableUuid(inv.verifiedBy, validUserIds),
        inv.verifiedAt ?? null,
        inv.notes ?? null,
        inv.createdAt,
        inv.updatedAt,
      ]
    );

    if (!prev || !sameJson(prev.items, inv.items)) {
      const nextItemIds = new Set(inv.items.map((it) => it.id));
      for (const oldItem of prev?.items || []) {
        if (!nextItemIds.has(oldItem.id)) {
          await client.query('DELETE FROM invoice_line_items WHERE id = $1', [oldItem.id]);
        }
      }
      for (const it of inv.items) {
        await client.query(
          `INSERT INTO invoice_line_items (
             id, invoice_id, sl_no, description, hsn_code, quantity, units, rate, discount,
             taxable_value, gst_rate, cgst_rate, cgst_amount, sgst_rate, sgst_amount,
             igst_rate, igst_amount, cess_amount, line_total
           ) VALUES (
             $1, $2, $3, $4, $5, $6, $7, $8, $9,
             $10, $11, $12, $13, $14, $15,
             $16, $17, $18, $19
           )
           ON CONFLICT (id) DO UPDATE SET
             sl_no = EXCLUDED.sl_no,
             description = EXCLUDED.description,
             hsn_code = EXCLUDED.hsn_code,
             quantity = EXCLUDED.quantity,
             units = EXCLUDED.units,
             rate = EXCLUDED.rate,
             discount = EXCLUDED.discount,
             taxable_value = EXCLUDED.taxable_value,
             gst_rate = EXCLUDED.gst_rate,
             cgst_rate = EXCLUDED.cgst_rate,
             cgst_amount = EXCLUDED.cgst_amount,
             sgst_rate = EXCLUDED.sgst_rate,
             sgst_amount = EXCLUDED.sgst_amount,
             igst_rate = EXCLUDED.igst_rate,
             igst_amount = EXCLUDED.igst_amount,
             cess_amount = EXCLUDED.cess_amount,
             line_total = EXCLUDED.line_total`,
          [
            it.id,
            inv.id,
            it.slNo,
            it.description,
            it.hsnCode,
            toNumericParam(it.quantity),
            it.units,
            toNumericParam(it.rate),
            toNumericParam(it.discount),
            toNumericParam(it.taxableValue),
            toNumericParam(it.gstRate),
            toNumericParam(it.cgstRate),
            toNumericParam(it.cgstAmount),
            toNumericParam(it.sgstRate),
            toNumericParam(it.sgstAmount),
            toNumericParam(it.igstRate),
            toNumericParam(it.igstAmount),
            toNumericParam(it.cessAmount),
            toNumericParam(it.lineTotal),
          ]
        );
      }
    }
  }

  // 6. Upsert busy_exports
  for (const exp of after.exports) {
    const prev = beforeExports.get(exp.id);
    if (prev && sameJson(prev, exp)) continue;

    await client.query(
      `INSERT INTO busy_exports (
         id, client_id, category, financial_year, return_period, filename,
         stored_file_path, invoice_count, row_count, generated_by, created_at
       ) VALUES ($1, $2, $3, $4, $5, $6, $7, $8, $9, $10, $11)
       ON CONFLICT (id) DO UPDATE SET
         filename = EXCLUDED.filename,
         stored_file_path = EXCLUDED.stored_file_path,
         invoice_count = EXCLUDED.invoice_count,
         row_count = EXCLUDED.row_count`,
      [
        exp.id,
        exp.clientId,
        exp.category,
        exp.financialYear,
        exp.returnPeriod,
        exp.filename,
        exp.storedFilePath,
        exp.invoiceCount,
        exp.rowCount,
        toNullableUuid(exp.generatedBy, validUserIds),
        exp.createdAt,
      ]
    );
  }

  // 7. Upsert reconciliation_runs + reconciliation_rows
  for (const run of after.reconciliations) {
    const prev = beforeRuns.get(run.id);
    if (prev && sameJson(prev, run)) continue;

    await client.query(
      `INSERT INTO reconciliation_runs (
         id, client_id, financial_year, return_period, portal_format,
         books_filename, books_stored_path, ims_filename, ims_stored_path,
         report_filename, report_stored_path, summary, created_by, created_at
       ) VALUES ($1, $2, $3, $4, $5, $6, $7, $8, $9, $10, $11, $12::jsonb, $13, $14)
       ON CONFLICT (id) DO UPDATE SET
         portal_format = EXCLUDED.portal_format,
         books_filename = EXCLUDED.books_filename,
         books_stored_path = EXCLUDED.books_stored_path,
         ims_filename = EXCLUDED.ims_filename,
         ims_stored_path = EXCLUDED.ims_stored_path,
         report_filename = EXCLUDED.report_filename,
         report_stored_path = EXCLUDED.report_stored_path,
         summary = EXCLUDED.summary`,
      [
        run.id,
        run.clientId,
        run.financialYear,
        run.returnPeriod,
        run.portalFormat ?? null,
        run.booksFilename,
        run.booksStoredPath,
        run.imsFilename,
        run.imsStoredPath,
        run.reportFilename,
        run.reportStoredPath,
        JSON.stringify(run.summary),
        toNullableUuid(run.createdBy, validUserIds),
        run.createdAt,
      ]
    );

    if (!prev || !sameJson(prev.rows, run.rows)) {
      const nextRowIds = new Set(run.rows.map((rr) => rr.id));
      for (const oldRow of prev?.rows || []) {
        if (!nextRowIds.has(oldRow.id)) {
          await client.query('DELETE FROM reconciliation_rows WHERE id = $1', [oldRow.id]);
        }
      }
      for (let idx = 0; idx < run.rows.length; idx++) {
        const rr = run.rows[idx];
        await client.query(
          `INSERT INTO reconciliation_rows (
             id, run_id, row_order, status, match_score, reason,
             supplier_gstin, supplier_name, invoice_number,
             book_record, ims_record,
             diff_taxable, diff_cgst, diff_sgst, diff_igst, diff_cess, diff_invoice_value
           ) VALUES (
             $1, $2, $3, $4, $5, $6,
             $7, $8, $9,
             $10::jsonb, $11::jsonb,
             $12, $13, $14, $15, $16, $17
           )
           ON CONFLICT (id) DO UPDATE SET
             row_order = EXCLUDED.row_order,
             status = EXCLUDED.status,
             match_score = EXCLUDED.match_score,
             reason = EXCLUDED.reason,
             supplier_gstin = EXCLUDED.supplier_gstin,
             supplier_name = EXCLUDED.supplier_name,
             invoice_number = EXCLUDED.invoice_number,
             book_record = EXCLUDED.book_record,
             ims_record = EXCLUDED.ims_record,
             diff_taxable = EXCLUDED.diff_taxable,
             diff_cgst = EXCLUDED.diff_cgst,
             diff_sgst = EXCLUDED.diff_sgst,
             diff_igst = EXCLUDED.diff_igst,
             diff_cess = EXCLUDED.diff_cess,
             diff_invoice_value = EXCLUDED.diff_invoice_value`,
          [
            rr.id,
            run.id,
            idx,
            rr.status,
            rr.matchScore,
            rr.reason,
            rr.supplierGstin,
            rr.supplierName,
            rr.invoiceNumber,
            rr.bookRecord ? JSON.stringify(rr.bookRecord) : null,
            rr.imsRecord ? JSON.stringify(rr.imsRecord) : null,
            toNumericParam(rr.diffTaxable),
            toNumericParam(rr.diffCgst),
            toNumericParam(rr.diffSgst),
            toNumericParam(rr.diffIgst),
            toNumericParam(rr.diffCess),
            toNumericParam(rr.diffInvoiceValue),
          ]
        );
      }
    }
  }

  // 8. Delete explicitly removed records in child-first order
  for (const oldRun of before.reconciliations) {
    if (!afterRuns.has(oldRun.id)) {
      await client.query('DELETE FROM reconciliation_runs WHERE id = $1', [oldRun.id]);
    }
  }
  for (const oldExp of before.exports) {
    if (!afterExports.has(oldExp.id)) {
      await client.query('DELETE FROM busy_exports WHERE id = $1', [oldExp.id]);
    }
  }
  for (const oldInv of before.invoices) {
    if (!afterInvoices.has(oldInv.id)) {
      await client.query('DELETE FROM extracted_invoices WHERE id = $1', [oldInv.id]);
    }
  }
  for (const oldBatch of before.batches) {
    if (!afterBatches.has(oldBatch.id)) {
      await client.query('DELETE FROM document_batches WHERE id = $1', [oldBatch.id]);
    }
  }
  for (const oldClient of before.clients) {
    if (!afterClients.has(oldClient.id)) {
      await client.query('DELETE FROM clients WHERE id = $1', [oldClient.id]);
    }
  }
  for (const oldUser of before.users) {
    if (!afterUsers.has(oldUser.id)) {
      await client.query('DELETE FROM users WHERE id = $1', [oldUser.id]);
    }
  }

  // 9. Update app_settings if changed
  if (!sameJson(before.settings, after.settings)) {
    await client.query(
      `INSERT INTO app_settings (id, company_name, default_round_off_tolerance, backup_retention_days, updated_at)
       VALUES (1, $1, $2, $3, NOW())
       ON CONFLICT (id) DO UPDATE SET
         company_name = EXCLUDED.company_name,
         default_round_off_tolerance = EXCLUDED.default_round_off_tolerance,
         backup_retention_days = EXCLUDED.backup_retention_days,
         updated_at = NOW()`,
      [
        after.settings.companyName,
        toNumericParam(after.settings.defaultRoundOffTolerance),
        after.settings.backupRetentionDays,
      ]
    );
  }
}

export async function runPgTransaction<T>(
  pool: PgPoolLike,
  fn: (client: PgClientLike) => Promise<T>
): Promise<T> {
  const client = await pool.connect();
  try {
    await client.query('BEGIN');
    await client.query('SELECT pg_advisory_xact_lock($1)', [ADVISORY_LOCK_KEY]);
    const result = await fn(client);
    await client.query('COMMIT');
    return result;
  } catch (err) {
    await client.query('ROLLBACK').catch(() => {});
    throw err;
  } finally {
    client.release();
  }
}

/**
 * Safe, one-time migration from a legacy local `store.json` into an empty PostgreSQL database.
 * - Never overwrites an already-populated PostgreSQL database.
 * - Creates a timestamped backup copy of `store.json` before importing.
 */
export async function migrateLegacyJsonStoreToPgIfEmpty(
  pool: PgPoolLike,
  jsonFilePath: string
): Promise<{ migrated: boolean; backupPath?: string; counts?: Record<string, number> }> {
  let raw: string;
  try {
    raw = await fs.readFile(jsonFilePath, 'utf8');
  } catch (err: unknown) {
    if ((err as NodeJS.ErrnoException)?.code === 'ENOENT') {
      return { migrated: false };
    }
    throw err;
  }

  let parsed: Partial<DatabaseState>;
  try {
    parsed = JSON.parse(raw) as Partial<DatabaseState>;
  } catch {
    return { migrated: false };
  }

  const legacyState: DatabaseState = {
    users: Array.isArray(parsed.users) ? parsed.users : [],
    clients: Array.isArray(parsed.clients) ? parsed.clients : [],
    batches: Array.isArray(parsed.batches) ? parsed.batches : [],
    invoices: Array.isArray(parsed.invoices) ? parsed.invoices : [],
    exports: Array.isArray(parsed.exports) ? parsed.exports : [],
    reconciliations: Array.isArray(parsed.reconciliations) ? parsed.reconciliations : [],
    settings: {
      ...DEFAULT_SETTINGS,
      ...(parsed.settings || {}),
    },
  };

  const legacyHasRecords =
    legacyState.users.length > 0 ||
    legacyState.clients.length > 0 ||
    legacyState.batches.length > 0 ||
    legacyState.invoices.length > 0 ||
    legacyState.exports.length > 0 ||
    legacyState.reconciliations.length > 0;

  if (!legacyHasRecords) {
    return { migrated: false };
  }

  return runPgTransaction(pool, async (client) => {
    const current = await loadStateFromPg(client);
    const pgAlreadyPopulated =
      current.users.length > 0 ||
      current.clients.length > 0 ||
      current.batches.length > 0 ||
      current.invoices.length > 0 ||
      current.exports.length > 0 ||
      current.reconciliations.length > 0;

    if (pgAlreadyPopulated) {
      return { migrated: false };
    }

    const stamp = new Date().toISOString().replace(/[:.]/g, '-');
    const backupPath = `${jsonFilePath}.pre-pg-migration.${stamp}.bak`;
    await fs.copyFile(jsonFilePath, backupPath);

    await applyStateDiffToPg(client, current, legacyState);

    return {
      migrated: true,
      backupPath,
      counts: {
        users: legacyState.users.length,
        clients: legacyState.clients.length,
        batches: legacyState.batches.length,
        invoices: legacyState.invoices.length,
        exports: legacyState.exports.length,
        reconciliations: legacyState.reconciliations.length,
      },
    };
  });
}
