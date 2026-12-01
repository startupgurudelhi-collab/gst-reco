import crypto from 'crypto';
import dotenv from 'dotenv';
import express from 'express';
import fs from 'fs/promises';
import fsSync from 'fs';
import multer from 'multer';
import path from 'path';
import { fileURLToPath } from 'url';
import { createServer as createViteServer } from 'vite';
import {
  type AuthRequest,
  canUserAccessClient,
  createSessionToken,
  hashPassword,
  isInitialAdminSetupRequired,
  requireAdmin,
  requireAuth,
  revokeSessionToken,
  syncEnvSuperAdminIfConfigured,
  toSafeUser,
  verifyPassword,
} from './src/server/auth.ts';
import { generateBusyExcelBuffer, saveBusyExportFile } from './src/server/busyExcel.ts';
import {
  generateAndSaveGstr1Excel,
  previewAndValidateGstr1,
} from './src/server/gstr1Converter.ts';
import {
  discoverGstr1WorkbookSchema,
  reInspectGstr1WorksheetAtRow,
} from './src/server/gstr1OoxmlPatcher.ts';
import {
  cleanupStaleGstr1TempFiles,
  collectOverriddenHeaderColumns,
  deriveLegacyValidatedSheets,
  generateGstr1CompatibilityReport,
  hasXlsxZipSignature,
  inspectAndBuildDraftGstr1Template,
  proposeColumnsForDataset,
  readGstr1TemplateFile,
  removeGstr1TemplateFileQuietly,
  resolveTemplateMappingWithDraftRecovery,
  sanitizeGstr1MappingConfigInput,
  saveGstr1TemplateFile,
  validateGstr1TemplateMapping,
} from './src/server/gstr1Template.ts';
import { GSTR1_DATASET_REGISTRY } from './src/shared/gstr1DatasetRegistry.ts';
import {
  acquireBulkDeleteClientLock,
  applyBulkInvoiceDeletionToState,
  BulkDeleteHttpError,
  getCachedIdempotentBulkDelete,
  parseBulkDeleteRequest,
  previewBulkInvoiceDeletion,
  releaseBulkDeleteClientLock,
  storeIdempotentBulkDelete,
} from './src/server/invoiceBulkDelete.ts';
import { processNotePdfBatchWithGemini } from './src/server/noteExtractor.ts';
import {
  ChunkExtractionPartialError,
  classifyGeminiError,
  formatFriendlyGeminiError,
  isValidPdfBuffer,
  processPdfBatchWithGemini,
} from './src/server/pdfExtractor.ts';
import {
  generateReconciliationReportExcel,
  parsePortalFile,
  parsePurchaseRegisterExcel,
  reconcileBooksVsIms,
} from './src/server/reconciler.ts';
import {
  checkStorageHealth,
  closeStorage,
  createJsonBackup,
  ensureDirectoriesSync,
  EXPORTS_DIR,
  initializeStorage,
  readDb,
  resolveSafeStoragePath,
  TEMPLATES_DIR,
  UPLOADS_DIR,
  updateDb,
} from './src/server/storage.ts';
import {
  buildComputedTotalsSnapshot,
  buildPrintedTotalsSnapshot,
  captureOriginalExtractedSnapshot,
  detectDuplicatesInList,
  recalculateAndValidateInvoice,
  validateGstin,
} from './src/shared/gstValidator.ts';
import {
  DEFAULT_GSTR1_RULES,
  detectDuplicateNotesInList,
  recalculateAndValidateNote,
} from './src/shared/gstr1Rules.ts';
import {
  MAX_PDF_UPLOAD_BYTES,
  MAX_PDF_UPLOAD_MB,
  type BatchChunkState,
  type BusyExportRecord,
  type ClientRecord,
  type CreditDebitNoteRecord,
  type CreditDebitNoteType,
  type DocumentBatch,
  type DocumentCategory,
  type ExtractedInvoice,
  type ExtractionJobStatus,
  type Gstr1CancelledDocumentInput,
  type Gstr1DocsGapStatus,
  type Gstr1DocsNatureOfDocument,
  type Gstr1DocsRangeDecision,
  type Gstr1DocsSeriesOverride,
  type Gstr1ExportRecord,
  type Gstr1TemplateRecord,
  type ReconciliationRun,
  type TaxDiscrepancyResolution,
  type TaxDiscrepancyResolutionAction,
  type UserRecord,
} from './src/shared/types.ts';

dotenv.config();
ensureDirectoriesSync();

const app = express();
const PORT = Number(process.env.PORT || 3000);

app.use(express.json({ limit: '10mb' }));

const uploadMemory = multer({
  storage: multer.memoryStorage(),
  limits: {
    fileSize: MAX_PDF_UPLOAD_BYTES, // 50 MB max per document
  },
});

const PDF_UPLOAD_TMP_DIR = path.join(UPLOADS_DIR, '.tmp');
fsSync.mkdirSync(PDF_UPLOAD_TMP_DIR, { recursive: true });

const uploadPdfDisk = multer({
  storage: multer.diskStorage({
    destination: (_req, _file, cb) => {
      fsSync.mkdirSync(PDF_UPLOAD_TMP_DIR, { recursive: true });
      cb(null, PDF_UPLOAD_TMP_DIR);
    },
    filename: (_req, file, cb) => {
      cb(null, `${crypto.randomUUID()}_${sanitizeFilename(file.originalname || 'document.pdf')}`);
    },
  }),
  limits: {
    fileSize: MAX_PDF_UPLOAD_BYTES, // Exact 50 MB = 52,428,800 bytes
    files: 1,
  },
});

function singlePdfUploadMiddleware(
  req: express.Request,
  res: express.Response,
  next: express.NextFunction
) {
  uploadPdfDisk.single('file')(req, res, (err: unknown) => {
    if (!err) {
      next();
      return;
    }
    if (err instanceof multer.MulterError) {
      if (err.code === 'LIMIT_FILE_SIZE') {
        res.status(413).json({
          error: `PDF file exceeds the maximum allowed upload size of ${MAX_PDF_UPLOAD_MB} MB (${MAX_PDF_UPLOAD_BYTES.toLocaleString()} bytes).`,
        });
        return;
      }
      res.status(400).json({ error: `File upload rejected: ${err.message}` });
      return;
    }
    res.status(400).json({
      error: err instanceof Error ? err.message : 'PDF upload failed.',
    });
  });
}

async function validateUploadedPdfFileMagicBytes(filePath: string): Promise<boolean> {
  const handle = await fs.open(filePath, 'r');
  try {
    const headerBuf = Buffer.alloc(1024);
    const { bytesRead } = await handle.read(headerBuf, 0, 1024, 0);
    return isValidPdfBuffer(headerBuf.subarray(0, bytesRead));
  } finally {
    await handle.close();
  }
}

async function safeUnlinkTempFile(filePath: string | undefined) {
  if (!filePath) return;
  try {
    await fs.unlink(filePath);
  } catch {
    // Already moved or removed
  }
}

function sanitizeFilename(name: string): string {
  return path.basename(name).replace(/[^a-zA-Z0-9._-]/g, '_');
}

function getClientParam(req: express.Request): string {
  return String(req.params.clientId || '').trim();
}

function assertClientAccess(req: AuthRequest, res: express.Response): string | null {
  const clientId = getClientParam(req);
  if (!clientId || !req.user || !canUserAccessClient(req.user, clientId)) {
    res.status(403).json({ error: 'Forbidden: You do not have access to this client workspace.' });
    return null;
  }
  return clientId;
}

// Client-scoped live PDF extraction job tracker for UI progress loader
const extractionJobs = new Map<string, ExtractionJobStatus>();

function updateExtractionJob(
  jobId: string | undefined,
  patch: Partial<ExtractionJobStatus> & {
    clientId: string;
    category: DocumentCategory;
    filename: string;
  }
) {
  if (!jobId) return;
  const existing = extractionJobs.get(jobId);
  const next: ExtractionJobStatus = {
    jobId,
    clientId: patch.clientId,
    category: patch.category,
    filename: patch.filename,
    status: patch.status ?? existing?.status ?? 'uploading',
    stage: patch.stage ?? existing?.stage ?? 'Uploading PDF...',
    completedPages: patch.completedPages ?? existing?.completedPages ?? 0,
    totalPages: patch.totalPages ?? existing?.totalPages ?? 0,
    currentPageRange:
      patch.currentPageRange !== undefined ? patch.currentPageRange : existing?.currentPageRange,
    totalChunks: patch.totalChunks !== undefined ? patch.totalChunks : existing?.totalChunks,
    completedChunks:
      patch.completedChunks !== undefined ? patch.completedChunks : existing?.completedChunks,
    pendingChunks: patch.pendingChunks !== undefined ? patch.pendingChunks : existing?.pendingChunks,
    failedChunks: patch.failedChunks !== undefined ? patch.failedChunks : existing?.failedChunks,
    chunks: patch.chunks !== undefined ? patch.chunks : existing?.chunks,
    batchId: patch.batchId ?? existing?.batchId,
    extractedCount: patch.extractedCount ?? existing?.extractedCount,
    error: patch.error !== undefined ? patch.error : existing?.error,
    updatedAt: new Date().toISOString(),
  };
  extractionJobs.set(jobId, next);

  // Opportunistic cleanup of jobs older than 1 hour
  if (extractionJobs.size > 200) {
    const cutoff = Date.now() - 60 * 60 * 1000;
    for (const [key, job] of extractionJobs.entries()) {
      if (Date.parse(job.updatedAt) < cutoff) {
        extractionJobs.delete(key);
      }
    }
  }
}

// ---------------------------------------------------------------------------
// Health & Auth Routes
// ---------------------------------------------------------------------------

app.get('/api/health', async (_req, res) => {
  const diag = await checkStorageHealth();
  const isProduction = process.env.NODE_ENV === 'production';
  const dbHealthy =
    diag.activeBackend === 'postgresql' ? diag.databaseConnected : !isProduction;
  const healthy = diag.storageWritable && dbHealthy;
  res.status(healthy ? 200 : 503).json({
    ok: healthy,
    service: 'LEGOMARK GST SMART',
    databaseMode: diag.activeBackend,
    databaseConnected: diag.databaseConnected,
    storageWritable: diag.storageWritable,
  });
});

app.get('/api/auth/bootstrap-status', async (_req, res) => {
  try {
    const needsAdminSetup = await isInitialAdminSetupRequired();
    res.json({ needsAdminSetup });
  } catch (err) {
    console.error('Bootstrap status check failed:', err);
    res.status(500).json({ error: 'Failed to inspect initialization status.' });
  }
});

app.post('/api/auth/setup-admin', async (req, res) => {
  try {
    const needsSetup = await isInitialAdminSetupRequired();
    if (!needsSetup) {
      res.status(409).json({ error: 'Super Admin account is already configured.' });
      return;
    }
    const name = String(req.body?.name || '').trim();
    const email = String(req.body?.email || '').trim().toLowerCase();
    const password = String(req.body?.password || '');

    if (!name || !email || !email.includes('@')) {
      res.status(400).json({ error: 'Valid name and email are required.' });
      return;
    }
    if (password.length < 8) {
      res.status(400).json({ error: 'Password must be at least 8 characters.' });
      return;
    }

    const created = await updateDb((state) => {
      if (state.users.some((u) => u.role === 'admin')) {
        throw new Error('ALREADY_EXISTS');
      }
      const now = new Date().toISOString();
      const adminUser: UserRecord = {
        id: crypto.randomUUID(),
        name,
        email,
        role: 'admin',
        passwordHash: hashPassword(password),
        assignedClientIds: [],
        active: true,
        createdAt: now,
        updatedAt: now,
      };
      state.users.push(adminUser);
      return adminUser;
    });

    const session = createSessionToken(created.id);
    res.status(201).json({
      token: session.token,
      expiresAt: session.expiresAt,
      user: toSafeUser(created),
    });
  } catch (err) {
    if (err instanceof Error && err.message === 'ALREADY_EXISTS') {
      res.status(409).json({ error: 'Super Admin account is already configured.' });
      return;
    }
    console.error('Setup admin failed:', err);
    res.status(500).json({ error: 'Failed to create Super Admin account.' });
  }
});

app.post('/api/auth/login', async (req, res) => {
  try {
    const email = String(req.body?.email || '').trim().toLowerCase();
    const password = String(req.body?.password || '');
    if (!email || !password) {
      res.status(400).json({ error: 'Email and password are required.' });
      return;
    }

    const db = await readDb();
    const user = db.users.find((u) => u.email.toLowerCase() === email);
    if (!user || !user.active || !verifyPassword(password, user.passwordHash)) {
      res.status(401).json({ error: 'Invalid email or password.' });
      return;
    }

    const session = createSessionToken(user.id);
    res.json({
      token: session.token,
      expiresAt: session.expiresAt,
      user: toSafeUser(user),
    });
  } catch (err) {
    console.error('Login error:', err);
    res.status(500).json({ error: 'Authentication failed.' });
  }
});

app.post('/api/auth/logout', requireAuth, (req: AuthRequest, res) => {
  if (req.token) {
    revokeSessionToken(req.token);
  }
  res.json({ ok: true });
});

app.get('/api/auth/me', requireAuth, (req: AuthRequest, res) => {
  res.json({ user: toSafeUser(req.user!) });
});

// ---------------------------------------------------------------------------
// Dashboard Summary
// ---------------------------------------------------------------------------

app.get('/api/dashboard', requireAuth, async (req: AuthRequest, res) => {
  try {
    const db = await readDb();
    const user = req.user!;
    const accessibleClients = db.clients.filter((c) => canUserAccessClient(user, c.id));
    const accessibleIds = new Set(accessibleClients.map((c) => c.id));

    const invoices = db.invoices.filter((i) => accessibleIds.has(i.clientId));
    const batches = db.batches.filter((b) => accessibleIds.has(b.clientId));
    const exportsList = db.exports.filter((e) => accessibleIds.has(e.clientId));
    const reconciliations = db.reconciliations.filter((r) => accessibleIds.has(r.clientId));

    res.json({
      clientCount: accessibleClients.length,
      batchCount: batches.length,
      invoiceStats: {
        total: invoices.length,
        sales: invoices.filter((i) => i.category === 'sales').length,
        purchase: invoices.filter((i) => i.category === 'purchase').length,
        verified: invoices.filter((i) => i.reviewStatus === 'Verified').length,
        needsReview: invoices.filter((i) => i.reviewStatus === 'Needs Review').length,
        error: invoices.filter((i) => i.reviewStatus === 'Error').length,
        onHold: invoices.filter((i) => i.reviewStatus === 'On Hold').length,
      },
      exportCount: exportsList.length,
      reconciliationCount: reconciliations.length,
      recentBatches: batches.slice(-6).reverse(),
      recentReconciliations: reconciliations
        .slice(-5)
        .reverse()
        .map(({ rows: _rows, ...rest }) => rest),
    });
  } catch (err) {
    console.error('Dashboard error:', err);
    res.status(500).json({ error: 'Failed to load dashboard metrics.' });
  }
});

// ---------------------------------------------------------------------------
// Clients CRUD (Isolated by staff assignment)
// ---------------------------------------------------------------------------

app.get('/api/clients', requireAuth, async (req: AuthRequest, res) => {
  try {
    const db = await readDb();
    const user = req.user!;
    const list = db.clients.filter((c) => canUserAccessClient(user, c.id));
    res.json({ clients: list });
  } catch (err) {
    console.error('List clients error:', err);
    res.status(500).json({ error: 'Failed to fetch clients.' });
  }
});

app.post('/api/clients', requireAuth, async (req: AuthRequest, res) => {
  try {
    const user = req.user!;
    const name = String(req.body?.name || '').trim();
    const gstinRaw = String(req.body?.gstin || '').trim().toUpperCase();
    const defaultFinancialYear = String(req.body?.defaultFinancialYear || '2026-27').trim();
    const defaultReturnPeriod = String(req.body?.defaultReturnPeriod || '10/2026').trim();
    const notes = String(req.body?.notes || '').trim();

    if (!name) {
      res.status(400).json({ error: 'Client name is required.' });
      return;
    }
    const gstCheck = validateGstin(gstinRaw);
    if (!gstCheck.validFormat) {
      res.status(400).json({ error: 'Invalid 15-character GSTIN format.' });
      return;
    }

    const client = await updateDb((state) => {
      if (state.clients.some((c) => c.gstin === gstCheck.normalized)) {
        throw new Error('DUPLICATE_GSTIN');
      }
      const now = new Date().toISOString();
      const created: ClientRecord = {
        id: crypto.randomUUID(),
        name,
        gstin: gstCheck.normalized,
        stateCode: gstCheck.stateCode,
        defaultFinancialYear,
        defaultReturnPeriod,
        notes,
        createdBy: user.id,
        createdAt: now,
        updatedAt: now,
      };
      state.clients.push(created);

      // If staff created the client, auto-assign it to them so they can open it immediately
      if (user.role === 'staff') {
        const staffRecord = state.users.find((u) => u.id === user.id);
        if (staffRecord && !staffRecord.assignedClientIds.includes(created.id)) {
          staffRecord.assignedClientIds.push(created.id);
        }
      }
      return created;
    });

    res.status(201).json({ client });
  } catch (err) {
    if (err instanceof Error && err.message === 'DUPLICATE_GSTIN') {
      res.status(409).json({ error: 'A client with this GSTIN already exists.' });
      return;
    }
    console.error('Create client error:', err);
    res.status(500).json({ error: 'Failed to create client.' });
  }
});

app.patch('/api/clients/:clientId', requireAuth, async (req: AuthRequest, res) => {
  const clientId = assertClientAccess(req, res);
  if (!clientId) return;

  try {
    const name = req.body?.name !== undefined ? String(req.body.name).trim() : undefined;
    const gstinRaw = req.body?.gstin !== undefined ? String(req.body.gstin).trim().toUpperCase() : undefined;
    const defaultFinancialYear =
      req.body?.defaultFinancialYear !== undefined
        ? String(req.body.defaultFinancialYear).trim()
        : undefined;
    const defaultReturnPeriod =
      req.body?.defaultReturnPeriod !== undefined
        ? String(req.body.defaultReturnPeriod).trim()
        : undefined;
    const notes = req.body?.notes !== undefined ? String(req.body.notes).trim() : undefined;

    if (gstinRaw !== undefined) {
      const check = validateGstin(gstinRaw);
      if (!check.validFormat) {
        res.status(400).json({ error: 'Invalid 15-character GSTIN format.' });
        return;
      }
    }

    const updated = await updateDb((state) => {
      const target = state.clients.find((c) => c.id === clientId);
      if (!target) return null;
      if (name !== undefined && name) target.name = name;
      if (gstinRaw !== undefined) {
        const check = validateGstin(gstinRaw);
        target.gstin = check.normalized;
        target.stateCode = check.stateCode;
      }
      if (defaultFinancialYear !== undefined) target.defaultFinancialYear = defaultFinancialYear;
      if (defaultReturnPeriod !== undefined) target.defaultReturnPeriod = defaultReturnPeriod;
      if (notes !== undefined) target.notes = notes;
      target.updatedAt = new Date().toISOString();
      return target;
    });

    if (!updated) {
      res.status(404).json({ error: 'Client not found.' });
      return;
    }
    res.json({ client: updated });
  } catch (err) {
    console.error('Update client error:', err);
    res.status(500).json({ error: 'Failed to update client.' });
  }
});

app.delete('/api/clients/:clientId', requireAuth, requireAdmin, async (req: AuthRequest, res) => {
  const clientId = getClientParam(req);
  try {
    const removed = await updateDb((state) => {
      const idx = state.clients.findIndex((c) => c.id === clientId);
      if (idx === -1) return false;
      state.clients.splice(idx, 1);
      state.batches = state.batches.filter((b) => b.clientId !== clientId);
      state.invoices = state.invoices.filter((i) => i.clientId !== clientId);
      state.creditDebitNotes = (state.creditDebitNotes || []).filter((n) => n.clientId !== clientId);
      state.exports = state.exports.filter((e) => e.clientId !== clientId);
      state.gstr1Exports = (state.gstr1Exports || []).filter((e) => e.clientId !== clientId);
      state.reconciliations = state.reconciliations.filter((r) => r.clientId !== clientId);
      for (const u of state.users) {
        u.assignedClientIds = u.assignedClientIds.filter((id) => id !== clientId);
      }
      return true;
    });

    if (!removed) {
      res.status(404).json({ error: 'Client not found.' });
      return;
    }
    res.json({ ok: true });
  } catch (err) {
    console.error('Delete client error:', err);
    res.status(500).json({ error: 'Failed to delete client.' });
  }
});

// ---------------------------------------------------------------------------
// Document Batches & PDF Processing (Module A)
// ---------------------------------------------------------------------------

app.get('/api/clients/:clientId/batches', requireAuth, async (req: AuthRequest, res) => {
  const clientId = assertClientAccess(req, res);
  if (!clientId) return;

  try {
    const db = await readDb();
    const batches = db.batches
      .filter((b) => b.clientId === clientId)
      .sort((a, b) => b.createdAt.localeCompare(a.createdAt));
    res.json({ batches });
  } catch (err) {
    console.error('List batches error:', err);
    res.status(500).json({ error: 'Failed to fetch document batches.' });
  }
});

app.get(
  '/api/clients/:clientId/extraction-jobs/:jobId',
  requireAuth,
  (req: AuthRequest, res) => {
    const clientId = assertClientAccess(req, res);
    if (!clientId) return;
    const jobId = String(req.params.jobId || '').trim();
    const job = extractionJobs.get(jobId);
    if (!job || job.clientId !== clientId) {
      res.status(404).json({ error: 'Extraction job not found.' });
      return;
    }
    res.json({ job });
  }
);

function getExtractionHttpError(err: unknown): { status: number; error: string } {
  const rawErr = err instanceof Error && err.cause ? err.cause : err;
  const info = classifyGeminiError(rawErr);
  const error = formatFriendlyGeminiError(rawErr);
  if (info.statusCode === 503 || info.errorStatus === 'UNAVAILABLE') {
    return { status: 503, error };
  }
  if (info.statusCode === 429 || info.errorStatus === 'RESOURCE_EXHAUSTED') {
    return { status: 429, error };
  }
  return { status: 500, error };
}

const VERIFIED_BATCH_RETRY_BLOCKED_MESSAGE =
  'Cannot retry this batch because it contains verified invoices. Verified and manually corrected invoices are protected from overwrite.';

async function handlePdfBatchProcessing(params: {
  client: ClientRecord;
  userId: string;
  category: DocumentCategory;
  financialYear: string;
  returnPeriod: string;
  originalFilename: string;
  pdfBuffer?: Buffer;
  tempPdfPath?: string;
  fileSizeBytes?: number;
  existingBatchId?: string;
  jobId?: string;
  pdfProcessor?: typeof processPdfBatchWithGemini;
}) {
  const now = new Date().toISOString();
  const batchId = params.existingBatchId || crypto.randomUUID();

  updateExtractionJob(params.jobId, {
    clientId: params.client.id,
    category: params.category,
    filename: params.originalFilename,
    batchId,
    status: 'uploading',
    stage: 'Saving PDF to persistent storage...',
    completedPages: 0,
    totalPages: 0,
  });

  let initialChunks: BatchChunkState[] | undefined;
  let existingBatchInvoices: ExtractedInvoice[] = [];
  let isPartialChunkRetry = false;
  let resolvedPdfPath: string | null = null;

  if (params.existingBatchId) {
    const retryMeta = await updateDb((state) => {
      const existing = state.batches.find(
        (b) => b.id === batchId && b.clientId === params.client.id
      );
      if (!existing) {
        throw new Error('BATCH_NOT_FOUND');
      }
      if (existing.status === 'processing') {
        throw new Error('BATCH_ALREADY_PROCESSING');
      }
      const batchInvoices = state.invoices.filter(
        (inv) => inv.batchId === batchId && inv.clientId === params.client.id
      );
      const hasVerifiedInvoices = batchInvoices.some((inv) => inv.humanVerified === true);
      const hasRetryableChunkState =
        Array.isArray(existing.chunks) &&
        existing.chunks.some((c) => c.status === 'failed' || c.status === 'pending');

      // Preserve verified-batch protection for legacy/full-batch retries;
      // allow targeted failed-chunk-only retries without touching verified or completed-chunk records.
      if (hasVerifiedInvoices && !hasRetryableChunkState) {
        throw new Error('BATCH_HAS_VERIFIED_INVOICES');
      }

      const completedPages = hasRetryableChunkState
        ? (existing.chunks || [])
            .filter((c) => c.status === 'completed')
            .reduce((sum, c) => sum + (c.pageEnd - c.pageStart + 1), 0)
        : 0;

      existing.status = 'processing';
      existing.processedPages = completedPages;
      existing.processingStage = hasRetryableChunkState
        ? 'Retrying failed PDF chunks while preserving completed records...'
        : 'Preparing retry extraction...';
      delete existing.errorMessage;
      existing.updatedAt = now;

      return {
        storedFilePath: existing.storedFilePath,
        chunks: hasRetryableChunkState ? existing.chunks : undefined,
        existingInvoices: hasRetryableChunkState ? batchInvoices : [],
        partialRetry: hasRetryableChunkState,
      };
    });

    initialChunks = retryMeta.chunks;
    existingBatchInvoices = retryMeta.existingInvoices;
    isPartialChunkRetry = retryMeta.partialRetry;
    resolvedPdfPath = resolveSafeStoragePath(UPLOADS_DIR, retryMeta.storedFilePath);
  } else {
    const safeClientUploadDir = resolveSafeStoragePath(UPLOADS_DIR, params.client.id);
    await fs.mkdir(safeClientUploadDir, { recursive: true });
    const storedName = `${batchId}_${sanitizeFilename(params.originalFilename)}`;
    const fullPdfPath = resolveSafeStoragePath(safeClientUploadDir, storedName);
    let storedSize = params.fileSizeBytes ?? params.pdfBuffer?.length ?? 0;

    if (params.tempPdfPath) {
      try {
        await fs.rename(params.tempPdfPath, fullPdfPath);
      } catch {
        await fs.copyFile(params.tempPdfPath, fullPdfPath);
        await safeUnlinkTempFile(params.tempPdfPath);
      }
      if (!storedSize) {
        const st = await fs.stat(fullPdfPath);
        storedSize = st.size;
      }
    } else if (params.pdfBuffer) {
      await fs.writeFile(fullPdfPath, params.pdfBuffer);
      storedSize = params.pdfBuffer.length;
    } else {
      throw new Error('PDF file payload is missing.');
    }

    resolvedPdfPath = fullPdfPath;
    const relativeStoredPath = path.relative(UPLOADS_DIR, fullPdfPath);

    const initialBatch: DocumentBatch = {
      id: batchId,
      clientId: params.client.id,
      category: params.category,
      financialYear: params.financialYear,
      returnPeriod: params.returnPeriod,
      originalFilename: params.originalFilename,
      storedFilePath: relativeStoredPath,
      fileSizeBytes: storedSize,
      pageCount: 0,
      processedPages: 0,
      processingStage: 'Reading PDF pages...',
      status: 'processing',
      invoiceCount: 0,
      uploadedBy: params.userId,
      createdAt: now,
      updatedAt: now,
    };

    await updateDb((state) => {
      state.batches.push(initialBatch);
    });
  }

  try {
    const pdfBuffer =
      params.pdfBuffer ??
      (resolvedPdfPath ? await fs.readFile(resolvedPdfPath) : Buffer.alloc(0));

    const dbSnapshot = await readDb();
    const existingClientInvoices = dbSnapshot.invoices.filter(
      (inv) =>
        inv.clientId === params.client.id &&
        inv.category === params.category &&
        inv.financialYear === params.financialYear &&
        inv.batchId !== batchId
    );

    const runBatchProcessor = params.pdfProcessor || processPdfBatchWithGemini;
    const procResult = await runBatchProcessor({
      pdfBuffer,
      batchId,
      clientId: params.client.id,
      clientName: params.client.name,
      clientGstin: params.client.gstin,
      category: params.category,
      financialYear: params.financialYear,
      returnPeriod: params.returnPeriod,
      existingClientInvoices,
      existingBatchInvoices: isPartialChunkRetry ? existingBatchInvoices : undefined,
      initialChunks,
      onProgress: (prog) => {
        updateExtractionJob(params.jobId, {
          clientId: params.client.id,
          category: params.category,
          filename: params.originalFilename,
          batchId,
          status: prog.status,
          stage: prog.stage,
          completedPages: prog.completedPages,
          totalPages: prog.totalPages,
          currentPageRange: prog.currentPageRange,
          totalChunks: prog.totalChunks,
          completedChunks: prog.completedChunks,
          pendingChunks: prog.pendingChunks,
          failedChunks: prog.failedChunks,
          chunks: prog.chunks,
        });
      },
      onChunkStateChange: async ({ pageCount: pgCount, chunks, completedInvoicesSoFar }) => {
        const completedPages = chunks
          .filter((c) => c.status === 'completed')
          .reduce((sum, c) => sum + (c.pageEnd - c.pageStart + 1), 0);
        await updateDb((state) => {
          const b = state.batches.find((item) => item.id === batchId);
          if (b) {
            b.pageCount = pgCount;
            b.processedPages = completedPages;
            b.chunks = chunks;
            b.invoiceCount = completedInvoicesSoFar.length;
            b.updatedAt = new Date().toISOString();
          }
          // Preserve all humanVerified invoices for this batch while incrementally persisting completed chunk results
          const verifiedExisting = state.invoices.filter(
            (i) => i.batchId === batchId && i.humanVerified === true
          );
          const verifiedIds = new Set(verifiedExisting.map((v) => v.id));
          const otherBatchInvoices = state.invoices.filter((i) => i.batchId !== batchId);
          const mergedBatchInvoices = [
            ...verifiedExisting,
            ...completedInvoicesSoFar.filter((i) => !verifiedIds.has(i.id)),
          ].sort((a, bInv) => a.pageStart - bInv.pageStart || a.pageEnd - bInv.pageEnd);

          state.invoices = [...otherBatchInvoices, ...mergedBatchInvoices];
        });
      },
    });

    const { pageCount, invoices, warnings } = procResult;
    const finalChunks = 'chunks' in procResult && Array.isArray(procResult.chunks) ? procResult.chunks : undefined;

    updateExtractionJob(params.jobId, {
      clientId: params.client.id,
      category: params.category,
      filename: params.originalFilename,
      batchId,
      status: 'saving',
      stage: `Saving ${invoices.length} extracted invoice(s) to database...`,
      completedPages: pageCount,
      totalPages: pageCount,
      ...(finalChunks
        ? {
            totalChunks: finalChunks.length,
            completedChunks: finalChunks.filter((c) => c.status === 'completed').length,
            pendingChunks: finalChunks.filter((c) => c.status === 'pending' || c.status === 'processing').length,
            failedChunks: finalChunks.filter((c) => c.status === 'failed').length,
            chunks: finalChunks,
          }
        : {}),
    });

    const completedBatch = await updateDb((state) => {
      // Never delete or overwrite human-verified invoices; avoid duplicating them if already included in `invoices`
      const verifiedExisting = state.invoices.filter(
        (i) => i.batchId === batchId && i.humanVerified === true
      );
      const verifiedIds = new Set(verifiedExisting.map((v) => v.id));
      const nextBatchInvoices = [
        ...verifiedExisting,
        ...invoices.filter((i) => !verifiedIds.has(i.id)),
      ].sort((a, bInv) => a.pageStart - bInv.pageStart || a.pageEnd - bInv.pageEnd);

      const b = state.batches.find((item) => item.id === batchId);
      if (b) {
        b.pageCount = pageCount;
        b.processedPages = pageCount;
        b.processingStage = 'Completed';
        b.invoiceCount = nextBatchInvoices.length;
        b.status = 'completed';
        if (finalChunks) b.chunks = finalChunks;
        delete b.errorMessage;
        b.updatedAt = new Date().toISOString();
      }

      state.invoices = [
        ...state.invoices.filter((i) => i.batchId !== batchId),
        ...nextBatchInvoices,
      ];

      // Re-run duplicate detection across all client invoices in this category/FY
      const updatedAll = detectDuplicatesInList(
        state.invoices.filter(
          (i) => i.clientId === params.client.id && i.category === params.category
        )
      );
      const updatedMap = new Map(updatedAll.map((i) => [i.id, i]));
      state.invoices = state.invoices.map((i) => updatedMap.get(i.id) || i);
      return b!;
    });

    const savedBatchInvoices = (await readDb()).invoices
      .filter((i) => i.batchId === batchId && i.clientId === params.client.id)
      .sort((a, bInv) => a.pageStart - bInv.pageStart || a.pageEnd - bInv.pageEnd);

    updateExtractionJob(params.jobId, {
      clientId: params.client.id,
      category: params.category,
      filename: params.originalFilename,
      batchId,
      status: 'completed',
      stage: `Completed — ${savedBatchInvoices.length} invoice(s) extracted across ${pageCount} page(s).`,
      completedPages: pageCount,
      totalPages: pageCount,
      extractedCount: savedBatchInvoices.length,
      ...(finalChunks
        ? {
            totalChunks: finalChunks.length,
            completedChunks: finalChunks.filter((c) => c.status === 'completed').length,
            pendingChunks: 0,
            failedChunks: 0,
            chunks: finalChunks,
          }
        : {}),
    });

    return { batch: completedBatch, invoices: savedBatchInvoices, warnings };
  } catch (err) {
    if (
      err instanceof Error &&
      (err.message === 'BATCH_NOT_FOUND' ||
        err.message === 'BATCH_ALREADY_PROCESSING' ||
        err.message === 'BATCH_HAS_VERIFIED_INVOICES')
    ) {
      updateExtractionJob(params.jobId, {
        clientId: params.client.id,
        category: params.category,
        filename: params.originalFilename,
        batchId,
        status: 'failed',
        stage: 'Extraction blocked',
        error: err.message,
      });
      throw err;
    }

    const friendlyMsg = formatFriendlyGeminiError(
      err instanceof Error && err.cause ? err.cause : err
    );

    if (err instanceof ChunkExtractionPartialError) {
      const completedChunksCount = err.chunks.filter((c) => c.status === 'completed').length;
      const pendingChunksCount = err.chunks.filter(
        (c) => c.status === 'pending' || c.status === 'processing'
      ).length;
      const failedChunksCount = err.chunks.filter((c) => c.status === 'failed').length;
      const completedPages = err.chunks
        .filter((c) => c.status === 'completed')
        .reduce((sum, c) => sum + (c.pageEnd - c.pageStart + 1), 0);

      await updateDb((state) => {
        const verifiedExisting = state.invoices.filter(
          (i) => i.batchId === batchId && i.humanVerified === true
        );
        const verifiedIds = new Set(verifiedExisting.map((v) => v.id));
        const preservedBatchInvoices = [
          ...verifiedExisting,
          ...err.completedInvoices.filter((i) => !verifiedIds.has(i.id)),
        ].sort((a, bInv) => a.pageStart - bInv.pageStart || a.pageEnd - bInv.pageEnd);

        const b = state.batches.find((item) => item.id === batchId);
        if (b) {
          b.status = 'failed';
          b.pageCount = err.pageCount;
          b.processedPages = completedPages;
          b.chunks = err.chunks;
          b.invoiceCount = preservedBatchInvoices.length;
          b.processingStage = `Failed after ${completedChunksCount} of ${err.chunks.length} chunk(s) — completed invoices preserved for retry.`;
          b.errorMessage = friendlyMsg;
          b.updatedAt = new Date().toISOString();
        }
        state.invoices = [
          ...state.invoices.filter((i) => i.batchId !== batchId),
          ...preservedBatchInvoices,
        ];
      });

      updateExtractionJob(params.jobId, {
        clientId: params.client.id,
        category: params.category,
        filename: params.originalFilename,
        batchId,
        status: 'failed',
        stage: `Extraction paused — ${completedChunksCount} chunk(s) completed, ${failedChunksCount} failed, ${pendingChunksCount} pending. Retry failed chunks to continue.`,
        completedPages,
        totalPages: err.pageCount,
        totalChunks: err.chunks.length,
        completedChunks: completedChunksCount,
        pendingChunks: pendingChunksCount,
        failedChunks: failedChunksCount,
        chunks: err.chunks,
        extractedCount: err.completedInvoices.length,
        error: friendlyMsg,
      });
      throw err;
    }

    await updateDb((state) => {
      const b = state.batches.find((item) => item.id === batchId);
      if (b) {
        b.status = 'failed';
        b.processingStage = 'Failed';
        b.errorMessage = friendlyMsg;
        b.updatedAt = new Date().toISOString();
      }
      state.invoices = state.invoices.filter(
        (i) => i.batchId !== batchId || i.humanVerified === true
      );
    });
    updateExtractionJob(params.jobId, {
      clientId: params.client.id,
      category: params.category,
      filename: params.originalFilename,
      batchId,
      status: 'failed',
      stage: 'Extraction failed — uploaded PDF preserved for retry.',
      error: friendlyMsg,
    });
    throw err;
  }
}

app.post(
  '/api/clients/:clientId/batches/upload',
  requireAuth,
  singlePdfUploadMiddleware,
  async (req: AuthRequest, res) => {
    const clientId = assertClientAccess(req, res);
    if (!clientId) {
      await safeUnlinkTempFile(req.file?.path);
      return;
    }

    const file = req.file;
    try {
      if (!file) {
        res.status(400).json({ error: 'PDF file is required.' });
        return;
      }
      if (file.size > MAX_PDF_UPLOAD_BYTES) {
        await safeUnlinkTempFile(file.path);
        res.status(413).json({
          error: `PDF file exceeds the maximum allowed upload size of ${MAX_PDF_UPLOAD_MB} MB (${MAX_PDF_UPLOAD_BYTES.toLocaleString()} bytes).`,
        });
        return;
      }
      const isActualPdf = await validateUploadedPdfFileMagicBytes(file.path);
      if (!isActualPdf) {
        await safeUnlinkTempFile(file.path);
        res.status(400).json({
          error: 'Invalid file type: uploaded file is not a valid PDF document (missing %PDF- signature).',
        });
        return;
      }

      const category = String(req.body?.category || '').toLowerCase() as DocumentCategory;
      if (category !== 'sales' && category !== 'purchase') {
        await safeUnlinkTempFile(file.path);
        res.status(400).json({ error: 'Category must be "sales" or "purchase".' });
        return;
      }

      const db = await readDb();
      const client = db.clients.find((c) => c.id === clientId);
      if (!client) {
        await safeUnlinkTempFile(file.path);
        res.status(404).json({ error: 'Client not found.' });
        return;
      }

      const financialYear = String(req.body?.financialYear || client.defaultFinancialYear).trim();
      const returnPeriod = String(req.body?.returnPeriod || client.defaultReturnPeriod).trim();
      const jobId = req.body?.jobId ? String(req.body.jobId).trim() : undefined;

      const result = await handlePdfBatchProcessing({
        client,
        userId: req.user!.id,
        category,
        financialYear,
        returnPeriod,
        originalFilename: file.originalname,
        tempPdfPath: file.path,
        fileSizeBytes: file.size,
        jobId,
        pdfProcessor: req.app.locals.pdfProcessor as typeof processPdfBatchWithGemini | undefined,
      });

      res.status(201).json(result);
    } catch (err) {
      await safeUnlinkTempFile(file?.path);
      console.error('Upload batch error:', err);
      const { status, error } = getExtractionHttpError(err);
      res.status(status).json({ error });
    }
  }
);

app.post('/api/clients/:clientId/batches/sample', requireAuth, async (req: AuthRequest, res) => {
  const clientId = assertClientAccess(req, res);
  if (!clientId) return;

  try {
    const category = String(req.body?.category || '').toLowerCase() as DocumentCategory;
    if (category !== 'sales' && category !== 'purchase') {
      res.status(400).json({ error: 'Category must be "sales" or "purchase".' });
      return;
    }

    const db = await readDb();
    const client = db.clients.find((c) => c.id === clientId);
    if (!client) {
      res.status(404).json({ error: 'Client not found.' });
      return;
    }

    const sampleFilename =
      category === 'sales' ? 'Sales_Invoices_9826e059.pdf' : 'purchase_invoices_18fe5850.pdf';
    const sampleDir = path.resolve(process.cwd(), 'public/assets/aistudio');
    const samplePath = resolveSafeStoragePath(sampleDir, sampleFilename);

    if (!fsSync.existsSync(samplePath)) {
      res.status(404).json({ error: 'Sample reference PDF not found in workspace.' });
      return;
    }

    const pdfBuffer = await fs.readFile(samplePath);
    const financialYear = String(req.body?.financialYear || client.defaultFinancialYear).trim();
    const returnPeriod = String(
      req.body?.returnPeriod || (category === 'sales' ? '05/2026' : '10/2026')
    ).trim();

    const jobId = req.body?.jobId ? String(req.body.jobId).trim() : undefined;

    const result = await handlePdfBatchProcessing({
      client,
      userId: req.user!.id,
      category,
      financialYear,
      returnPeriod,
      originalFilename: sampleFilename,
      pdfBuffer,
      jobId,
    });

    res.status(201).json(result);
  } catch (err) {
    console.error('Sample batch error:', err);
    const { status, error } = getExtractionHttpError(err);
    res.status(status).json({ error });
  }
});

app.post(
  '/api/clients/:clientId/batches/:batchId/retry',
  requireAuth,
  async (req: AuthRequest, res) => {
    const clientId = assertClientAccess(req, res);
    if (!clientId) return;

    try {
      const batchId = String(req.params.batchId || '').trim();
      const db = await readDb();
      const client = db.clients.find((c) => c.id === clientId);
      if (!client) {
        res.status(404).json({ error: 'Client not found.' });
        return;
      }

      const batch = db.batches.find((b) => b.id === batchId && b.clientId === clientId);
      if (!batch) {
        res.status(404).json({ error: 'Document batch not found.' });
        return;
      }
      if (batch.status === 'processing') {
        res.status(409).json({ error: 'This batch is already being processed.' });
        return;
      }
      const hasVerifiedInvoices = db.invoices.some(
        (inv) =>
          inv.batchId === batch.id &&
          inv.clientId === clientId &&
          inv.humanVerified === true
      );
      const hasRetryableChunkState =
        Array.isArray(batch.chunks) &&
        batch.chunks.some((c) => c.status === 'failed' || c.status === 'pending');
      if (hasVerifiedInvoices && !hasRetryableChunkState) {
        res.status(409).json({ error: VERIFIED_BATCH_RETRY_BLOCKED_MESSAGE });
        return;
      }
      if (batch.status !== 'failed') {
        res.status(409).json({ error: 'Only failed batches can be retried.' });
        return;
      }

      const fullPath = resolveSafeStoragePath(UPLOADS_DIR, batch.storedFilePath);
      if (!fsSync.existsSync(fullPath)) {
        res.status(404).json({ error: 'Preserved source PDF file could not be found on disk.' });
        return;
      }

      const pdfBuffer = await fs.readFile(fullPath);
      const jobId = req.body?.jobId ? String(req.body.jobId).trim() : undefined;
      const result = await handlePdfBatchProcessing({
        existingBatchId: batch.id,
        client,
        userId: req.user!.id,
        category: batch.category,
        financialYear: batch.financialYear,
        returnPeriod: batch.returnPeriod,
        originalFilename: batch.originalFilename,
        pdfBuffer,
        jobId,
        pdfProcessor: req.app.locals.pdfProcessor as typeof processPdfBatchWithGemini | undefined,
      });

      res.json(result);
    } catch (err) {
      if (err instanceof Error && err.message === 'BATCH_ALREADY_PROCESSING') {
        res.status(409).json({ error: 'This batch is already being processed.' });
        return;
      }
      if (err instanceof Error && err.message === 'BATCH_HAS_VERIFIED_INVOICES') {
        res.status(409).json({ error: VERIFIED_BATCH_RETRY_BLOCKED_MESSAGE });
        return;
      }
      console.error('Retry batch error:', err);
      const { status, error } = getExtractionHttpError(err);
      res.status(status).json({ error });
    }
  }
);

app.get('/api/clients/:clientId/batches/:batchId/pdf', requireAuth, async (req: AuthRequest, res) => {
  const clientId = assertClientAccess(req, res);
  if (!clientId) return;

  try {
    const db = await readDb();
    const batch = db.batches.find((b) => b.id === req.params.batchId && b.clientId === clientId);
    if (!batch) {
      res.status(404).json({ error: 'Document batch not found.' });
      return;
    }
    const fullPath = resolveSafeStoragePath(UPLOADS_DIR, batch.storedFilePath);
    res.setHeader('Content-Type', 'application/pdf');
    res.setHeader('Content-Disposition', `inline; filename="${sanitizeFilename(batch.originalFilename)}"`);
    res.sendFile(fullPath);
  } catch (err) {
    console.error('Download batch PDF error:', err);
    res.status(500).json({ error: 'Failed to load source PDF.' });
  }
});

// ---------------------------------------------------------------------------
// Extracted Invoices Review & Editing
// ---------------------------------------------------------------------------

app.get('/api/clients/:clientId/invoices', requireAuth, async (req: AuthRequest, res) => {
  const clientId = assertClientAccess(req, res);
  if (!clientId) return;

  try {
    const db = await readDb();
    let list = db.invoices.filter((i) => i.clientId === clientId);
    if (req.query.batchId) list = list.filter((i) => i.batchId === String(req.query.batchId));
    if (req.query.category) list = list.filter((i) => i.category === String(req.query.category));
    if (req.query.financialYear)
      list = list.filter((i) => i.financialYear === String(req.query.financialYear));
    if (req.query.returnPeriod)
      list = list.filter((i) => i.returnPeriod === String(req.query.returnPeriod));
    if (req.query.reviewStatus)
      list = list.filter((i) => i.reviewStatus === String(req.query.reviewStatus));

    list.sort((a, b) => a.pageStart - b.pageStart || a.createdAt.localeCompare(b.createdAt));
    res.json({ invoices: list });
  } catch (err) {
    console.error('List invoices error:', err);
    res.status(500).json({ error: 'Failed to fetch extracted invoices.' });
  }
});

app.patch(
  '/api/clients/:clientId/invoices/:invoiceId',
  requireAuth,
  async (req: AuthRequest, res) => {
    const clientId = assertClientAccess(req, res);
    if (!clientId) return;

    try {
      const invoiceId = String(req.params.invoiceId);
      const body = req.body as Partial<ExtractedInvoice> & {
        resolutionAction?: TaxDiscrepancyResolutionAction;
        resolutionReason?: string;
      };

      const updated = await updateDb((state) => {
        const idx = state.invoices.findIndex((i) => i.id === invoiceId && i.clientId === clientId);
        if (idx === -1) return null;

        const existing = state.invoices[idx];
        const originalSnapshot = captureOriginalExtractedSnapshot(existing);
        const now = new Date().toISOString();

        // Original PDF-extracted AI totals are strictly preserved and never overwritten
        const merged: ExtractedInvoice = {
          ...existing,
          originalExtractedSnapshot: originalSnapshot,
          docType: body.docType ?? existing.docType,
          invoiceNumber: body.invoiceNumber !== undefined ? String(body.invoiceNumber) : existing.invoiceNumber,
          invoiceDate: body.invoiceDate !== undefined ? String(body.invoiceDate) : existing.invoiceDate,
          supplierName: body.supplierName !== undefined ? String(body.supplierName) : existing.supplierName,
          supplierGstin: body.supplierGstin !== undefined ? String(body.supplierGstin) : existing.supplierGstin,
          receiverName: body.receiverName !== undefined ? String(body.receiverName) : existing.receiverName,
          receiverGstin: body.receiverGstin !== undefined ? String(body.receiverGstin) : existing.receiverGstin,
          shipToName: body.shipToName !== undefined ? String(body.shipToName) : existing.shipToName,
          shipToGstin: body.shipToGstin !== undefined ? String(body.shipToGstin) : existing.shipToGstin,
          placeOfSupply: body.placeOfSupply !== undefined ? String(body.placeOfSupply) : existing.placeOfSupply,
          taxTreatment: body.taxTreatment ?? existing.taxTreatment,
          reverseCharge: body.reverseCharge !== undefined ? Boolean(body.reverseCharge) : existing.reverseCharge,
          additionalCharges:
            body.additionalCharges !== undefined ? String(body.additionalCharges) : existing.additionalCharges,
          discountTotal: body.discountTotal !== undefined ? String(body.discountTotal) : existing.discountTotal,
          roundOff: body.roundOff !== undefined ? String(body.roundOff) : existing.roundOff,
          // Keep original extracted totals immutable
          aiTaxableTotal: originalSnapshot.aiTaxableTotal,
          aiCgstTotal: originalSnapshot.aiCgstTotal,
          aiSgstTotal: originalSnapshot.aiSgstTotal,
          aiIgstTotal: originalSnapshot.aiIgstTotal,
          aiCessTotal: originalSnapshot.aiCessTotal,
          aiInvoiceTotal: originalSnapshot.aiInvoiceTotal,
          items: Array.isArray(body.items) ? body.items : existing.items,
          humanVerified: body.humanVerified !== undefined ? Boolean(body.humanVerified) : existing.humanVerified,
          notes: body.notes !== undefined ? String(body.notes) : existing.notes,
          gstr1SupplyType:
            body.gstr1SupplyType !== undefined ? body.gstr1SupplyType : existing.gstr1SupplyType,
          ecommerceGstin:
            body.ecommerceGstin !== undefined
              ? String(body.ecommerceGstin).trim().toUpperCase()
              : existing.ecommerceGstin,
          applicableTaxRatePct:
            body.applicableTaxRatePct !== undefined
              ? String(body.applicableTaxRatePct).trim()
              : existing.applicableTaxRatePct,
          updatedAt: now,
        };

        if (merged.humanVerified && merged.taxDiscrepancyResolution?.action === 'keep_on_hold') {
          throw new Error('CANNOT_VERIFY_ON_HOLD');
        }

        const tolerance = Number(state.settings.defaultRoundOffTolerance || 1.0);

        // If reviewer explicitly invoked a resolution action through PATCH (e.g. Correct Invoice Values)
        if (body.resolutionAction === 'correct_invoice_values') {
          const preCalc = recalculateAndValidateInvoice(
            { ...merged, taxDiscrepancyResolution: undefined, humanVerified: false },
            { roundOffTolerance: tolerance }
          );
          const resolutionEntry: TaxDiscrepancyResolution = {
            action: 'correct_invoice_values',
            reason:
              (body.resolutionReason || '').trim() ||
              'Reviewer corrected invoice/item values and recalculated GST.',
            resolvedBy: req.user!.id,
            resolvedByName: req.user!.name,
            resolvedAt: now,
            printedTotals: buildPrintedTotalsSnapshot(preCalc),
            approvedTotals: buildComputedTotalsSnapshot(preCalc),
          };
          merged.taxDiscrepancyResolution = resolutionEntry;
          merged.resolutionHistory = [...(existing.resolutionHistory || []), resolutionEntry];
        }

        const recalculated = recalculateAndValidateInvoice(merged, { roundOffTolerance: tolerance });

        if (body.humanVerified === true && recalculated.reviewStatus !== 'Verified') {
          throw new Error('CANNOT_VERIFY_WITH_ERRORS');
        }

        if (recalculated.humanVerified) {
          recalculated.verifiedBy = req.user!.id;
          recalculated.verifiedAt = now;
        }

        state.invoices[idx] = recalculated;

        // Re-check duplicates across same client + category
        const sameScope = detectDuplicatesInList(
          state.invoices.filter(
            (i) => i.clientId === clientId && i.category === recalculated.category
          )
        );
        const dupMap = new Map(sameScope.map((i) => [i.id, i]));
        state.invoices = state.invoices.map((i) => dupMap.get(i.id) || i);

        return state.invoices.find((i) => i.id === invoiceId) || recalculated;
      });

      if (!updated) {
        res.status(404).json({ error: 'Invoice not found.' });
        return;
      }

      res.json({ invoice: updated });
    } catch (err) {
      if (err instanceof Error && err.message === 'CANNOT_VERIFY_ON_HOLD') {
        res.status(400).json({
          error: 'This invoice is currently On Hold. Resolve the tax discrepancy before verifying.',
        });
        return;
      }
      if (err instanceof Error && err.message === 'CANNOT_VERIFY_WITH_ERRORS') {
        res.status(400).json({
          error: 'Resolve all critical validation errors before marking this invoice as Verified.',
        });
        return;
      }
      console.error('Update invoice error:', err);
      res.status(500).json({ error: 'Failed to update invoice.' });
    }
  }
);

app.post(
  '/api/clients/:clientId/invoices/:invoiceId/resolve-tax',
  requireAuth,
  async (req: AuthRequest, res) => {
    const clientId = assertClientAccess(req, res);
    if (!clientId) return;

    try {
      const invoiceId = String(req.params.invoiceId);
      const action = String(req.body?.action || '').trim() as TaxDiscrepancyResolutionAction;
      const reason = String(req.body?.reason || '').trim();
      const markVerified = Boolean(req.body?.markVerified);

      if (
        action !== 'accept_computed_tax' &&
        action !== 'correct_invoice_values' &&
        action !== 'keep_on_hold'
      ) {
        res.status(400).json({
          error:
            'Invalid resolution action. Must be "accept_computed_tax", "correct_invoice_values", or "keep_on_hold".',
        });
        return;
      }

      if (action === 'accept_computed_tax' && reason.length < 5) {
        res.status(400).json({
          error: 'A mandatory reviewer reason (at least 5 characters) is required to Accept Computed Tax.',
        });
        return;
      }

      if (action === 'keep_on_hold' && markVerified) {
        res.status(400).json({
          error: 'An invoice kept On Hold cannot be marked as Verified.',
        });
        return;
      }

      const body = (req.body?.invoice || req.body || {}) as Partial<ExtractedInvoice>;

      const updated = await updateDb((state) => {
        const idx = state.invoices.findIndex((i) => i.id === invoiceId && i.clientId === clientId);
        if (idx === -1) return null;

        const existing = state.invoices[idx];
        const originalSnapshot = captureOriginalExtractedSnapshot(existing);
        const now = new Date().toISOString();
        const tolerance = Number(state.settings.defaultRoundOffTolerance || 1.0);

        let working: ExtractedInvoice = {
          ...existing,
          originalExtractedSnapshot: originalSnapshot,
          // Always preserve original PDF-extracted printed totals immutably
          aiTaxableTotal: originalSnapshot.aiTaxableTotal,
          aiCgstTotal: originalSnapshot.aiCgstTotal,
          aiSgstTotal: originalSnapshot.aiSgstTotal,
          aiIgstTotal: originalSnapshot.aiIgstTotal,
          aiCessTotal: originalSnapshot.aiCessTotal,
          aiInvoiceTotal: originalSnapshot.aiInvoiceTotal,
          updatedAt: now,
        };

        if (action === 'correct_invoice_values') {
          working = {
            ...working,
            docType: body.docType ?? working.docType,
            invoiceNumber:
              body.invoiceNumber !== undefined ? String(body.invoiceNumber) : working.invoiceNumber,
            invoiceDate:
              body.invoiceDate !== undefined ? String(body.invoiceDate) : working.invoiceDate,
            supplierName:
              body.supplierName !== undefined ? String(body.supplierName) : working.supplierName,
            supplierGstin:
              body.supplierGstin !== undefined ? String(body.supplierGstin) : working.supplierGstin,
            receiverName:
              body.receiverName !== undefined ? String(body.receiverName) : working.receiverName,
            receiverGstin:
              body.receiverGstin !== undefined ? String(body.receiverGstin) : working.receiverGstin,
            shipToName: body.shipToName !== undefined ? String(body.shipToName) : working.shipToName,
            shipToGstin:
              body.shipToGstin !== undefined ? String(body.shipToGstin) : working.shipToGstin,
            placeOfSupply:
              body.placeOfSupply !== undefined ? String(body.placeOfSupply) : working.placeOfSupply,
            taxTreatment: body.taxTreatment ?? working.taxTreatment,
            reverseCharge:
              body.reverseCharge !== undefined ? Boolean(body.reverseCharge) : working.reverseCharge,
            additionalCharges:
              body.additionalCharges !== undefined
                ? String(body.additionalCharges)
                : working.additionalCharges,
            discountTotal:
              body.discountTotal !== undefined ? String(body.discountTotal) : working.discountTotal,
            roundOff: body.roundOff !== undefined ? String(body.roundOff) : working.roundOff,
            items: Array.isArray(body.items) ? body.items : working.items,
            notes: body.notes !== undefined ? String(body.notes) : working.notes,
          };
        }

        // Deterministically compute current totals before recording the resolution snapshot
        const preCalc = recalculateAndValidateInvoice(
          { ...working, taxDiscrepancyResolution: undefined, humanVerified: false },
          { roundOffTolerance: tolerance }
        );

        const defaultReason =
          action === 'keep_on_hold'
            ? 'Kept on hold pending supplier verification'
            : action === 'correct_invoice_values'
              ? 'Corrected invoice/item values and recalculated GST'
              : reason;

        const resolutionEntry: TaxDiscrepancyResolution = {
          action,
          reason: reason || defaultReason,
          resolvedBy: req.user!.id,
          resolvedByName: req.user!.name,
          resolvedAt: now,
          printedTotals: buildPrintedTotalsSnapshot(preCalc),
          approvedTotals: buildComputedTotalsSnapshot(preCalc),
        };

        const withResolution: ExtractedInvoice = {
          ...working,
          taxDiscrepancyResolution: resolutionEntry,
          resolutionHistory: [...(existing.resolutionHistory || []), resolutionEntry],
          humanVerified: action === 'keep_on_hold' ? false : markVerified,
          ...(action === 'keep_on_hold' ? { verifiedBy: undefined, verifiedAt: undefined } : {}),
        };

        const recalculated = recalculateAndValidateInvoice(withResolution, {
          roundOffTolerance: tolerance,
        });

        if (markVerified && recalculated.reviewStatus !== 'Verified') {
          throw new Error('CANNOT_VERIFY_WITH_ERRORS');
        }

        if (recalculated.humanVerified) {
          recalculated.verifiedBy = req.user!.id;
          recalculated.verifiedAt = now;
        }

        state.invoices[idx] = recalculated;

        const sameScope = detectDuplicatesInList(
          state.invoices.filter(
            (i) => i.clientId === clientId && i.category === recalculated.category
          )
        );
        const dupMap = new Map(sameScope.map((i) => [i.id, i]));
        state.invoices = state.invoices.map((i) => dupMap.get(i.id) || i);

        return state.invoices.find((i) => i.id === invoiceId) || recalculated;
      });

      if (!updated) {
        res.status(404).json({ error: 'Invoice not found.' });
        return;
      }

      res.json({ invoice: updated });
    } catch (err) {
      if (err instanceof Error && err.message === 'CANNOT_VERIFY_WITH_ERRORS') {
        res.status(400).json({
          error:
            'Other critical validation errors remain on this invoice. Resolve all blocking errors before marking Verified.',
        });
        return;
      }
      console.error('Resolve tax discrepancy error:', err);
      res.status(500).json({ error: 'Failed to apply tax discrepancy resolution.' });
    }
  }
);

app.post(
  '/api/clients/:clientId/invoices/verify-clean',
  requireAuth,
  async (req: AuthRequest, res) => {
    const clientId = assertClientAccess(req, res);
    if (!clientId) return;

    try {
      const batchId = req.body?.batchId ? String(req.body.batchId) : undefined;
      const category = req.body?.category ? (String(req.body.category) as DocumentCategory) : undefined;

      const count = await updateDb((state) => {
        let verifiedCount = 0;
        const now = new Date().toISOString();
        state.invoices = state.invoices.map((inv) => {
          if (inv.clientId !== clientId) return inv;
          if (batchId && inv.batchId !== batchId) return inv;
          if (category && inv.category !== category) return inv;
          if (inv.reviewStatus === 'Error' || inv.reviewStatus === 'On Hold') return inv;
          if (inv.reviewStatus === 'Needs Review') {
            verifiedCount++;
            return recalculateAndValidateInvoice({
              ...inv,
              humanVerified: true,
              verifiedBy: req.user!.id,
              verifiedAt: now,
              updatedAt: now,
            });
          }
          return inv;
        });
        return verifiedCount;
      });

      res.json({ verifiedCount: count });
    } catch (err) {
      console.error('Bulk verify error:', err);
      res.status(500).json({ error: 'Failed to verify invoices.' });
    }
  }
);

app.post(
  '/api/clients/:clientId/invoices/bulk-delete/preview',
  requireAuth,
  async (req: AuthRequest, res) => {
    const clientId = assertClientAccess(req, res);
    if (!clientId || !req.user) return;

    try {
      const db = await readDb();
      const preview = previewBulkInvoiceDeletion(db, clientId, req.user.role, req.body);
      res.json(preview);
    } catch (err) {
      if (err instanceof BulkDeleteHttpError) {
        res.status(err.status).json({ error: err.message });
        return;
      }
      console.error('Bulk delete preview error:', err);
      res.status(500).json({ error: 'Failed to prepare bulk deletion preview.' });
    }
  }
);

app.post(
  '/api/clients/:clientId/invoices/bulk-delete',
  requireAuth,
  async (req: AuthRequest, res) => {
    const clientId = assertClientAccess(req, res);
    if (!clientId || !req.user) return;

    let parsedReq;
    try {
      parsedReq = parseBulkDeleteRequest(req.body);
    } catch (err) {
      if (err instanceof BulkDeleteHttpError) {
        res.status(err.status).json({ error: err.message });
        return;
      }
      res.status(400).json({ error: 'Invalid bulk deletion request.' });
      return;
    }

    const cached = getCachedIdempotentBulkDelete(req.user.id, clientId, parsedReq.requestId);
    if (cached) {
      res.json(cached);
      return;
    }

    if (!acquireBulkDeleteClientLock(clientId)) {
      res.status(409).json({
        error: 'Another bulk deletion is already in progress for this client. Please wait a moment and try again.',
      });
      return;
    }

    try {
      const result = await updateDb((state) =>
        applyBulkInvoiceDeletionToState(state, clientId, req.user!.role, parsedReq)
      );
      storeIdempotentBulkDelete(req.user.id, clientId, parsedReq.requestId, result);
      res.json(result);
    } catch (err) {
      if (err instanceof BulkDeleteHttpError) {
        res.status(err.status).json({ error: err.message });
        return;
      }
      console.error('Bulk delete invoices error:', err);
      res.status(500).json({ error: 'Failed to bulk delete invoices.' });
    } finally {
      releaseBulkDeleteClientLock(clientId);
    }
  }
);

app.delete(
  '/api/clients/:clientId/invoices/:invoiceId',
  requireAuth,
  async (req: AuthRequest, res) => {
    const clientId = assertClientAccess(req, res);
    if (!clientId) return;

    try {
      const invoiceId = String(req.params.invoiceId);
      const removed = await updateDb((state) => {
        const target = state.invoices.find((i) => i.id === invoiceId && i.clientId === clientId);
        if (!target) return false;
        state.invoices = state.invoices.filter((i) => i.id !== invoiceId);
        const sameScope = detectDuplicatesInList(
          state.invoices.filter((i) => i.clientId === clientId && i.category === target.category)
        );
        const dupMap = new Map(sameScope.map((i) => [i.id, i]));
        state.invoices = state.invoices.map((i) => dupMap.get(i.id) || i);

        // Keep parent batch invoiceCount accurate without modifying PDF or other batch metadata
        const parentBatch = state.batches.find(
          (b) => b.id === target.batchId && b.clientId === clientId
        );
        if (parentBatch) {
          parentBatch.invoiceCount = state.invoices.filter(
            (i) => i.clientId === clientId && i.batchId === parentBatch.id
          ).length;
          parentBatch.updatedAt = new Date().toISOString();
        }
        return true;
      });

      if (!removed) {
        res.status(404).json({ error: 'Invoice not found.' });
        return;
      }
      res.json({ ok: true });
    } catch (err) {
      console.error('Delete invoice error:', err);
      res.status(500).json({ error: 'Failed to delete invoice.' });
    }
  }
);

// ---------------------------------------------------------------------------
// Module B: BUSY Excel Generation & Export History
// ---------------------------------------------------------------------------

app.get('/api/clients/:clientId/exports', requireAuth, async (req: AuthRequest, res) => {
  const clientId = assertClientAccess(req, res);
  if (!clientId) return;

  try {
    const db = await readDb();
    const exportsList = db.exports
      .filter((e) => e.clientId === clientId)
      .sort((a, b) => b.createdAt.localeCompare(a.createdAt));
    res.json({ exports: exportsList });
  } catch (err) {
    console.error('List exports error:', err);
    res.status(500).json({ error: 'Failed to fetch exports.' });
  }
});

app.post('/api/clients/:clientId/exports/busy', requireAuth, async (req: AuthRequest, res) => {
  const clientId = assertClientAccess(req, res);
  if (!clientId) return;

  try {
    const category = String(req.body?.category || '').toLowerCase() as DocumentCategory;
    if (category !== 'sales' && category !== 'purchase') {
      res.status(400).json({ error: 'Category must be "sales" or "purchase".' });
      return;
    }

    const batchId = req.body?.batchId ? String(req.body.batchId) : undefined;
    const financialYear = req.body?.financialYear ? String(req.body.financialYear) : undefined;
    const returnPeriod = req.body?.returnPeriod ? String(req.body.returnPeriod) : undefined;
    const invoiceIds = Array.isArray(req.body?.invoiceIds)
      ? req.body.invoiceIds.map((id: unknown) => String(id))
      : undefined;
    const allowNeedsReview = Boolean(req.body?.allowNeedsReview);
    const excludeErrors = Boolean(req.body?.excludeErrors);

    const db = await readDb();
    const client = db.clients.find((c) => c.id === clientId);
    if (!client) {
      res.status(404).json({ error: 'Client not found.' });
      return;
    }

    let targetInvoices = db.invoices.filter(
      (i) => i.clientId === clientId && i.category === category
    );
    if (batchId) targetInvoices = targetInvoices.filter((i) => i.batchId === batchId);
    if (financialYear) targetInvoices = targetInvoices.filter((i) => i.financialYear === financialYear);
    if (returnPeriod) targetInvoices = targetInvoices.filter((i) => i.returnPeriod === returnPeriod);
    if (invoiceIds && invoiceIds.length > 0) {
      const idSet = new Set(invoiceIds);
      targetInvoices = targetInvoices.filter((i) => idSet.has(i.id));
    }

    if (excludeErrors) {
      targetInvoices = targetInvoices.filter((i) => i.reviewStatus !== 'Error');
    }

    const fyLabel = financialYear || targetInvoices[0]?.financialYear || client.defaultFinancialYear;
    const rpLabel = returnPeriod || targetInvoices[0]?.returnPeriod || client.defaultReturnPeriod;

    const { buffer, rowCount } = await generateBusyExcelBuffer({
      category,
      companyName: client.name,
      financialYear: fyLabel,
      returnPeriod: rpLabel,
      invoices: targetInvoices,
      allowNeedsReview,
    });

    const { filename, storedFilePath } = await saveBusyExportFile({
      clientId,
      category,
      financialYear: fyLabel,
      returnPeriod: rpLabel,
      buffer,
    });

    const record: BusyExportRecord = {
      id: crypto.randomUUID(),
      clientId,
      category,
      financialYear: fyLabel,
      returnPeriod: rpLabel,
      filename,
      storedFilePath,
      invoiceCount: targetInvoices.length,
      rowCount,
      generatedBy: req.user!.id,
      createdAt: new Date().toISOString(),
    };

    await updateDb((state) => {
      state.exports.push(record);
    });

    res.status(201).json({ exportRecord: record });
  } catch (err) {
    console.error('Generate BUSY Excel error:', err);
    const msg = err instanceof Error ? err.message : 'Failed to generate BUSY Excel.';
    res.status(400).json({ error: msg });
  }
});

app.get(
  '/api/clients/:clientId/exports/:exportId/download',
  requireAuth,
  async (req: AuthRequest, res) => {
    const clientId = assertClientAccess(req, res);
    if (!clientId) return;

    try {
      const db = await readDb();
      const exp = db.exports.find((e) => e.id === req.params.exportId && e.clientId === clientId);
      if (!exp) {
        res.status(404).json({ error: 'Export file not found.' });
        return;
      }
      const fullPath = resolveSafeStoragePath(EXPORTS_DIR, exp.storedFilePath);
      res.setHeader(
        'Content-Type',
        'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
      );
      res.setHeader('Content-Disposition', `attachment; filename="${sanitizeFilename(exp.filename)}"`);
      res.sendFile(fullPath);
    } catch (err) {
      console.error('Download export error:', err);
      res.status(500).json({ error: 'Failed to download export file.' });
    }
  }
);

// ---------------------------------------------------------------------------
// Module D1: Dedicated Credit & Debit Note PDF Extraction & Management
// ---------------------------------------------------------------------------

const VERIFIED_NOTE_BATCH_RETRY_BLOCKED_MESSAGE =
  'Cannot retry this Credit/Debit Note batch because it contains verified notes. Verified notes are protected from overwrite.';

async function handleNotePdfBatchProcessing(params: {
  client: ClientRecord;
  userId: string;
  category: 'credit_note' | 'debit_note';
  financialYear: string;
  returnPeriod: string;
  originalFilename: string;
  pdfBuffer: Buffer;
  existingBatchId?: string;
  jobId?: string;
  noteProcessor?: typeof processNotePdfBatchWithGemini;
}) {
  const now = new Date().toISOString();
  const batchId = params.existingBatchId || crypto.randomUUID();
  const expectedNoteType: CreditDebitNoteType =
    params.category === 'debit_note' ? 'Debit Note' : 'Credit Note';

  updateExtractionJob(params.jobId, {
    clientId: params.client.id,
    category: params.category,
    filename: params.originalFilename,
    batchId,
    status: 'uploading',
    stage: `Saving ${expectedNoteType} PDF to persistent storage...`,
    completedPages: 0,
    totalPages: 0,
  });

  if (params.existingBatchId) {
    await updateDb((state) => {
      const existing = state.batches.find(
        (b) => b.id === batchId && b.clientId === params.client.id
      );
      if (!existing) throw new Error('BATCH_NOT_FOUND');
      if (existing.status === 'processing') throw new Error('BATCH_ALREADY_PROCESSING');
      const hasVerifiedNotes = (state.creditDebitNotes || []).some(
        (n) => n.batchId === batchId && n.clientId === params.client.id && n.humanVerified === true
      );
      if (hasVerifiedNotes) throw new Error('BATCH_HAS_VERIFIED_NOTES');
      existing.status = 'processing';
      existing.processedPages = 0;
      existing.processingStage = `Retrying ${expectedNoteType} extraction...`;
      delete existing.errorMessage;
      existing.updatedAt = now;
    });
  } else {
    const safeClientUploadDir = resolveSafeStoragePath(UPLOADS_DIR, params.client.id);
    await fs.mkdir(safeClientUploadDir, { recursive: true });
    const storedName = `${batchId}_${sanitizeFilename(params.originalFilename)}`;
    const fullPdfPath = resolveSafeStoragePath(safeClientUploadDir, storedName);
    await fs.writeFile(fullPdfPath, params.pdfBuffer);
    const relativeStoredPath = path.relative(UPLOADS_DIR, fullPdfPath);

    const initialBatch: DocumentBatch = {
      id: batchId,
      clientId: params.client.id,
      category: params.category,
      financialYear: params.financialYear,
      returnPeriod: params.returnPeriod,
      originalFilename: params.originalFilename,
      storedFilePath: relativeStoredPath,
      fileSizeBytes: params.pdfBuffer.length,
      pageCount: 0,
      processedPages: 0,
      processingStage: `Reading ${expectedNoteType} PDF pages...`,
      status: 'processing',
      invoiceCount: 0,
      uploadedBy: params.userId,
      createdAt: now,
      updatedAt: now,
    };

    await updateDb((state) => {
      state.batches.push(initialBatch);
    });
  }

  try {
    const dbSnapshot = await readDb();
    const existingClientNotes = (dbSnapshot.creditDebitNotes || []).filter(
      (n) =>
        n.clientId === params.client.id &&
        n.financialYear === params.financialYear &&
        n.batchId !== batchId
    );

    const runProcessor = params.noteProcessor || processNotePdfBatchWithGemini;
    const { pageCount, notes, warnings } = await runProcessor({
      pdfBuffer: params.pdfBuffer,
      batchId,
      clientId: params.client.id,
      clientName: params.client.name,
      clientGstin: params.client.gstin,
      expectedNoteType,
      financialYear: params.financialYear,
      returnPeriod: params.returnPeriod,
      existingClientNotes,
      onProgress: (prog) => {
        updateExtractionJob(params.jobId, {
          clientId: params.client.id,
          category: params.category,
          filename: params.originalFilename,
          batchId,
          status: prog.status,
          stage: prog.stage,
          completedPages: prog.completedPages,
          totalPages: prog.totalPages,
        });
      },
    });

    updateExtractionJob(params.jobId, {
      clientId: params.client.id,
      category: params.category,
      filename: params.originalFilename,
      batchId,
      status: 'saving',
      stage: `Saving ${notes.length} extracted ${expectedNoteType}(s) to database...`,
      completedPages: pageCount,
      totalPages: pageCount,
    });

    const completedBatch = await updateDb((state) => {
      const b = state.batches.find((item) => item.id === batchId);
      if (b) {
        b.pageCount = pageCount;
        b.processedPages = pageCount;
        b.processingStage = 'Completed';
        b.invoiceCount = notes.length;
        b.status = 'completed';
        delete b.errorMessage;
        b.updatedAt = new Date().toISOString();
      }
      state.creditDebitNotes = (state.creditDebitNotes || []).filter(
        (n) => n.batchId !== batchId || n.humanVerified === true
      );
      state.creditDebitNotes.push(...notes);
      const updatedAll = detectDuplicateNotesInList(
        state.creditDebitNotes.filter((n) => n.clientId === params.client.id)
      );
      const updatedMap = new Map(updatedAll.map((n) => [n.id, n]));
      state.creditDebitNotes = state.creditDebitNotes.map((n) => updatedMap.get(n.id) || n);
      return b!;
    });

    updateExtractionJob(params.jobId, {
      clientId: params.client.id,
      category: params.category,
      filename: params.originalFilename,
      batchId,
      status: 'completed',
      stage: `Completed — ${notes.length} ${expectedNoteType}(s) extracted across ${pageCount} page(s).`,
      completedPages: pageCount,
      totalPages: pageCount,
      extractedCount: notes.length,
    });

    return { batch: completedBatch, notes, warnings };
  } catch (err) {
    if (
      err instanceof Error &&
      (err.message === 'BATCH_NOT_FOUND' ||
        err.message === 'BATCH_ALREADY_PROCESSING' ||
        err.message === 'BATCH_HAS_VERIFIED_NOTES')
    ) {
      throw err;
    }
    const friendlyMsg = formatFriendlyGeminiError(
      err instanceof Error && err.cause ? err.cause : err
    );
    await updateDb((state) => {
      const b = state.batches.find((item) => item.id === batchId);
      if (b) {
        b.status = 'failed';
        b.processingStage = 'Failed';
        b.errorMessage = friendlyMsg;
        b.updatedAt = new Date().toISOString();
      }
      state.creditDebitNotes = (state.creditDebitNotes || []).filter(
        (n) => n.batchId !== batchId || n.humanVerified === true
      );
    });
    updateExtractionJob(params.jobId, {
      clientId: params.client.id,
      category: params.category,
      filename: params.originalFilename,
      batchId,
      status: 'failed',
      stage: 'Extraction failed — uploaded PDF preserved for retry.',
      error: friendlyMsg,
    });
    throw err;
  }
}

app.get('/api/clients/:clientId/notes', requireAuth, async (req: AuthRequest, res) => {
  const clientId = assertClientAccess(req, res);
  if (!clientId) return;

  try {
    const db = await readDb();
    let list = (db.creditDebitNotes || []).filter((n) => n.clientId === clientId);
    if (req.query.noteType) list = list.filter((n) => n.noteType === String(req.query.noteType));
    if (req.query.financialYear) {
      list = list.filter((n) => n.financialYear === String(req.query.financialYear));
    }
    if (req.query.returnPeriod) {
      list = list.filter((n) => n.returnPeriod === String(req.query.returnPeriod));
    }
    if (req.query.reviewStatus) {
      list = list.filter((n) => n.reviewStatus === String(req.query.reviewStatus));
    }
    list.sort((a, b) => b.createdAt.localeCompare(a.createdAt) || a.pageStart - b.pageStart);
    res.json({ notes: list });
  } catch (err) {
    console.error('List notes error:', err);
    res.status(500).json({ error: 'Failed to fetch Credit/Debit Notes.' });
  }
});

app.post(
  '/api/clients/:clientId/notes/upload',
  requireAuth,
  singlePdfUploadMiddleware,
  async (req: AuthRequest, res) => {
    const clientId = assertClientAccess(req, res);
    if (!clientId) {
      await safeUnlinkTempFile(req.file?.path);
      return;
    }

    const file = req.file;
    try {
      if (!file) {
        res.status(400).json({ error: 'PDF file is required.' });
        return;
      }
      if (file.size > MAX_PDF_UPLOAD_BYTES) {
        await safeUnlinkTempFile(file.path);
        res.status(413).json({
          error: `PDF file exceeds the maximum allowed upload size of ${MAX_PDF_UPLOAD_MB} MB (${MAX_PDF_UPLOAD_BYTES.toLocaleString()} bytes).`,
        });
        return;
      }
      const isActualPdf = await validateUploadedPdfFileMagicBytes(file.path);
      if (!isActualPdf) {
        await safeUnlinkTempFile(file.path);
        res.status(400).json({
          error: 'Invalid file type: uploaded file is not a valid PDF document (missing %PDF- signature).',
        });
        return;
      }

      const categoryRaw = String(req.body?.category || '').toLowerCase();
      if (categoryRaw !== 'credit_note' && categoryRaw !== 'debit_note') {
        await safeUnlinkTempFile(file.path);
        res.status(400).json({ error: 'Category must be "credit_note" or "debit_note".' });
        return;
      }

      const db = await readDb();
      const client = db.clients.find((c) => c.id === clientId);
      if (!client) {
        await safeUnlinkTempFile(file.path);
        res.status(404).json({ error: 'Client not found.' });
        return;
      }

      const financialYear = String(req.body?.financialYear || client.defaultFinancialYear).trim();
      const returnPeriod = String(req.body?.returnPeriod || client.defaultReturnPeriod).trim();
      const jobId = req.body?.jobId ? String(req.body.jobId).trim() : undefined;
      const pdfBuffer = await fs.readFile(file.path);
      await safeUnlinkTempFile(file.path);

      const result = await handleNotePdfBatchProcessing({
        client,
        userId: req.user!.id,
        category: categoryRaw,
        financialYear,
        returnPeriod,
        originalFilename: file.originalname,
        pdfBuffer,
        jobId,
        noteProcessor: req.app.locals.noteProcessor as typeof processNotePdfBatchWithGemini | undefined,
      });

      res.status(201).json(result);
    } catch (err) {
      await safeUnlinkTempFile(file?.path);
      console.error('Upload note batch error:', err);
      const { status, error } = getExtractionHttpError(err);
      res.status(status).json({ error });
    }
  }
);

app.post(
  '/api/clients/:clientId/notes/batches/:batchId/retry',
  requireAuth,
  async (req: AuthRequest, res) => {
    const clientId = assertClientAccess(req, res);
    if (!clientId) return;

    try {
      const batchId = String(req.params.batchId || '').trim();
      const db = await readDb();
      const client = db.clients.find((c) => c.id === clientId);
      if (!client) {
        res.status(404).json({ error: 'Client not found.' });
        return;
      }
      const batch = db.batches.find(
        (b) =>
          b.id === batchId &&
          b.clientId === clientId &&
          (b.category === 'credit_note' || b.category === 'debit_note')
      );
      if (!batch) {
        res.status(404).json({ error: 'Credit/Debit Note batch not found.' });
        return;
      }
      if (batch.status === 'processing') {
        res.status(409).json({ error: 'This batch is already being processed.' });
        return;
      }
      const hasVerifiedNotes = (db.creditDebitNotes || []).some(
        (n) => n.batchId === batch.id && n.clientId === clientId && n.humanVerified === true
      );
      if (hasVerifiedNotes) {
        res.status(409).json({ error: VERIFIED_NOTE_BATCH_RETRY_BLOCKED_MESSAGE });
        return;
      }
      if (batch.status !== 'failed') {
        res.status(409).json({ error: 'Only failed batches can be retried.' });
        return;
      }

      const fullPath = resolveSafeStoragePath(UPLOADS_DIR, batch.storedFilePath);
      if (!fsSync.existsSync(fullPath)) {
        res.status(404).json({ error: 'Preserved source PDF file could not be found on disk.' });
        return;
      }
      const pdfBuffer = await fs.readFile(fullPath);
      const jobId = req.body?.jobId ? String(req.body.jobId).trim() : undefined;

      const result = await handleNotePdfBatchProcessing({
        existingBatchId: batch.id,
        client,
        userId: req.user!.id,
        category: batch.category as 'credit_note' | 'debit_note',
        financialYear: batch.financialYear,
        returnPeriod: batch.returnPeriod,
        originalFilename: batch.originalFilename,
        pdfBuffer,
        jobId,
        noteProcessor: req.app.locals.noteProcessor as typeof processNotePdfBatchWithGemini | undefined,
      });

      res.json(result);
    } catch (err) {
      if (err instanceof Error && err.message === 'BATCH_HAS_VERIFIED_NOTES') {
        res.status(409).json({ error: VERIFIED_NOTE_BATCH_RETRY_BLOCKED_MESSAGE });
        return;
      }
      console.error('Retry note batch error:', err);
      const { status, error } = getExtractionHttpError(err);
      res.status(status).json({ error });
    }
  }
);

app.patch('/api/clients/:clientId/notes/:noteId', requireAuth, async (req: AuthRequest, res) => {
  const clientId = assertClientAccess(req, res);
  if (!clientId) return;

  try {
    const noteId = String(req.params.noteId);
    const body = req.body as Partial<CreditDebitNoteRecord>;

    const updated = await updateDb((state) => {
      const idx = (state.creditDebitNotes || []).findIndex(
        (n) => n.id === noteId && n.clientId === clientId
      );
      if (idx === -1) return null;

      const existing = state.creditDebitNotes[idx];
      const merged: CreditDebitNoteRecord = {
        ...existing,
        noteType: body.noteType ?? existing.noteType,
        noteNumber: body.noteNumber !== undefined ? String(body.noteNumber) : existing.noteNumber,
        noteDate: body.noteDate !== undefined ? String(body.noteDate) : existing.noteDate,
        originalInvoiceNumber:
          body.originalInvoiceNumber !== undefined
            ? String(body.originalInvoiceNumber)
            : existing.originalInvoiceNumber,
        originalInvoiceDate:
          body.originalInvoiceDate !== undefined
            ? String(body.originalInvoiceDate)
            : existing.originalInvoiceDate,
        noteReason: body.noteReason !== undefined ? String(body.noteReason) : existing.noteReason,
        supplierName: body.supplierName !== undefined ? String(body.supplierName) : existing.supplierName,
        supplierGstin:
          body.supplierGstin !== undefined ? String(body.supplierGstin) : existing.supplierGstin,
        receiverName: body.receiverName !== undefined ? String(body.receiverName) : existing.receiverName,
        receiverGstin:
          body.receiverGstin !== undefined ? String(body.receiverGstin) : existing.receiverGstin,
        placeOfSupply:
          body.placeOfSupply !== undefined ? String(body.placeOfSupply) : existing.placeOfSupply,
        supplyClassification: body.supplyClassification ?? existing.supplyClassification,
        taxTreatment: body.taxTreatment ?? existing.taxTreatment,
        reverseCharge:
          body.reverseCharge !== undefined ? Boolean(body.reverseCharge) : existing.reverseCharge,
        preGst: body.preGst !== undefined ? Boolean(body.preGst) : existing.preGst,
        additionalCharges:
          body.additionalCharges !== undefined
            ? String(body.additionalCharges)
            : existing.additionalCharges,
        discountTotal:
          body.discountTotal !== undefined ? String(body.discountTotal) : existing.discountTotal,
        roundOff: body.roundOff !== undefined ? String(body.roundOff) : existing.roundOff,
        aiNoteTotal: body.aiNoteTotal !== undefined ? String(body.aiNoteTotal) : existing.aiNoteTotal,
        items: Array.isArray(body.items) ? body.items : existing.items,
        humanVerified:
          body.humanVerified !== undefined ? Boolean(body.humanVerified) : existing.humanVerified,
        notes: body.notes !== undefined ? String(body.notes) : existing.notes,
        updatedAt: new Date().toISOString(),
      };

      if (merged.humanVerified) {
        merged.verifiedBy = req.user!.id;
        merged.verifiedAt = new Date().toISOString();
      }

      const tolerance = Number(state.settings.defaultRoundOffTolerance || 1.0);
      const recalculated = recalculateAndValidateNote(merged, { roundOffTolerance: tolerance });
      state.creditDebitNotes[idx] = recalculated;

      const sameClient = detectDuplicateNotesInList(
        state.creditDebitNotes.filter((n) => n.clientId === clientId)
      );
      const dupMap = new Map(sameClient.map((n) => [n.id, n]));
      state.creditDebitNotes = state.creditDebitNotes.map((n) => dupMap.get(n.id) || n);

      return state.creditDebitNotes.find((n) => n.id === noteId) || recalculated;
    });

    if (!updated) {
      res.status(404).json({ error: 'Credit/Debit Note not found.' });
      return;
    }
    res.json({ note: updated });
  } catch (err) {
    console.error('Update note error:', err);
    res.status(500).json({ error: 'Failed to update Credit/Debit Note.' });
  }
});

app.post('/api/clients/:clientId/notes/verify-clean', requireAuth, async (req: AuthRequest, res) => {
  const clientId = assertClientAccess(req, res);
  if (!clientId) return;

  try {
    const noteType = req.body?.noteType ? String(req.body.noteType) : undefined;
    const count = await updateDb((state) => {
      let verifiedCount = 0;
      const now = new Date().toISOString();
      state.creditDebitNotes = (state.creditDebitNotes || []).map((n) => {
        if (n.clientId !== clientId) return n;
        if (noteType && n.noteType !== noteType) return n;
        if (n.reviewStatus === 'Error') return n;
        if (n.reviewStatus === 'Needs Review') {
          verifiedCount++;
          return recalculateAndValidateNote({
            ...n,
            humanVerified: true,
            verifiedBy: req.user!.id,
            verifiedAt: now,
            updatedAt: now,
          });
        }
        return n;
      });
      return verifiedCount;
    });
    res.json({ verifiedCount: count });
  } catch (err) {
    console.error('Bulk verify notes error:', err);
    res.status(500).json({ error: 'Failed to verify Credit/Debit Notes.' });
  }
});

app.delete('/api/clients/:clientId/notes/:noteId', requireAuth, async (req: AuthRequest, res) => {
  const clientId = assertClientAccess(req, res);
  if (!clientId) return;

  try {
    const noteId = String(req.params.noteId);
    const removed = await updateDb((state) => {
      const target = (state.creditDebitNotes || []).find(
        (n) => n.id === noteId && n.clientId === clientId
      );
      if (!target) return false;
      state.creditDebitNotes = state.creditDebitNotes.filter((n) => n.id !== noteId);
      const sameClient = detectDuplicateNotesInList(
        state.creditDebitNotes.filter((n) => n.clientId === clientId)
      );
      const dupMap = new Map(sameClient.map((n) => [n.id, n]));
      state.creditDebitNotes = state.creditDebitNotes.map((n) => dupMap.get(n.id) || n);
      return true;
    });

    if (!removed) {
      res.status(404).json({ error: 'Credit/Debit Note not found.' });
      return;
    }
    res.json({ ok: true });
  } catch (err) {
    console.error('Delete note error:', err);
    res.status(500).json({ error: 'Failed to delete Credit/Debit Note.' });
  }
});

// ---------------------------------------------------------------------------
// Module D2: GSTR-1 Official Template Management (Master Admin Only)
// ---------------------------------------------------------------------------

app.get('/api/gstr1/active-template', requireAuth, async (_req, res) => {
  try {
    const db = await readDb();
    const active = (db.gstr1Templates || []).find((t) => t.status === 'active') || null;
    res.json({
      activeTemplate: active,
      rules: db.settings.gstr1Rules || DEFAULT_GSTR1_RULES,
    });
  } catch (err) {
    console.error('Get active GSTR-1 template error:', err);
    res.status(500).json({ error: 'Failed to check active GSTR-1 template.' });
  }
});

app.get('/api/admin/gstr1/templates', requireAuth, requireAdmin, async (_req, res) => {
  try {
    const db = await readDb();
    const templates = [...(db.gstr1Templates || [])].sort((a, b) =>
      b.uploadedAt.localeCompare(a.uploadedAt)
    );
    res.json({
      templates,
      rules: db.settings.gstr1Rules || DEFAULT_GSTR1_RULES,
    });
  } catch (err) {
    console.error('List GSTR-1 templates error:', err);
    res.status(500).json({ error: 'Failed to list GSTR-1 templates.' });
  }
});

app.post(
  '/api/admin/gstr1/templates/upload',
  requireAuth,
  requireAdmin,
  uploadMemory.single('file'),
  async (req: AuthRequest, res) => {
    try {
      const file = req.file;
      if (!file) {
        res.status(400).json({ error: 'Official GSTR-1 .xlsx template file is required.' });
        return;
      }
      if (!file.originalname.toLowerCase().endsWith('.xlsx')) {
        res.status(400).json({ error: 'Only official .xlsx Excel workbook templates are accepted.' });
        return;
      }
      if (!hasXlsxZipSignature(file.buffer)) {
        res.status(400).json({
          error:
            'Invalid file type: uploaded file is not a valid .xlsx Excel workbook (missing ZIP/OOXML signature).',
        });
        return;
      }

      const dbBefore = await readDb();
      const currentActive =
        (dbBefore.gstr1Templates || []).find((t) => t.status === 'active') || null;

      let inspection;
      try {
        inspection = await inspectAndBuildDraftGstr1Template(
          file.buffer,
          file.originalname,
          currentActive
        );
      } catch (inspectErr) {
        res.status(400).json({
          error:
            inspectErr instanceof Error
              ? inspectErr.message
              : 'Uploaded file could not be inspected as a valid .xlsx workbook.',
        });
        return;
      }

      const templateId = crypto.randomUUID();
      const versionLabel =
        String(req.body?.version || '').trim() || inspection.detectedVersion || 'Custom Official';

      const { storedFilePath } = await saveGstr1TemplateFile({
        templateId,
        originalFilename: file.originalname,
        buffer: file.buffer,
      });

      const now = new Date().toISOString();
      // Safeguard: ALL uploaded templates are saved strictly as DRAFT.
      // Existing active production template remains untouched until explicit validation & activation.
      const created: Gstr1TemplateRecord = {
        id: templateId,
        filename: file.originalname,
        version: versionLabel,
        storedFilePath,
        fileSizeBytes: file.buffer.length,
        status: 'draft',
        validatedSheets: inspection.validatedSheets,
        validationSummary: {
          allSheetNames: inspection.allSheetNames,
          warnings: inspection.validation.warnings,
        },
        schemaVersion: 2,
        structureFingerprint: inspection.discoveredSchema.structureFingerprint,
        discoveredSchema: inspection.discoveredSchema,
        mappingConfig: inspection.mappingConfig,
        compatibilityReport: inspection.compatibilityReport,
        ...(currentActive ? { comparedAgainstTemplateId: currentActive.id } : {}),
        uploadedBy: req.user!.id,
        uploadedAt: now,
      };

      try {
        await updateDb((state) => {
          if (!Array.isArray(state.gstr1Templates)) state.gstr1Templates = [];
          state.gstr1Templates.push(created);
        });
      } catch (dbErr) {
        await removeGstr1TemplateFileQuietly(storedFilePath);
        throw dbErr;
      }

      res.status(201).json({
        template: created,
        discoveredSchema: inspection.discoveredSchema,
        mappingConfig: inspection.mappingConfig,
        compatibilityReport: inspection.compatibilityReport,
        validation: inspection.validation,
        warnings: inspection.validation.warnings,
      });
    } catch (err) {
      console.error('Upload GSTR-1 template error:', err);
      res.status(500).json({ error: 'Failed to upload and inspect GSTR-1 template.' });
    }
  }
);

app.post(
  '/api/admin/gstr1/templates/:templateId/re-inspect-sheet',
  requireAuth,
  requireAdmin,
  async (req: AuthRequest, res) => {
    try {
      const templateId = String(req.params.templateId || '').trim();
      const sheetName = typeof req.body?.sheetName === 'string' ? req.body.sheetName : '';
      const headerRow = Number(req.body?.headerRow);
      const datasetKeyRaw =
        typeof req.body?.datasetKey === 'string' ? req.body.datasetKey.trim() : '';

      if (!sheetName) {
        res.status(400).json({ error: 'sheetName is required.' });
        return;
      }
      if (!Number.isInteger(headerRow) || headerRow < 1 || headerRow > 50) {
        res.status(400).json({ error: 'headerRow must be an integer between 1 and 50.' });
        return;
      }

      const db = await readDb();
      const tpl = (db.gstr1Templates || []).find((t) => t.id === templateId);
      if (!tpl) {
        res.status(404).json({ error: 'GSTR-1 template version not found.' });
        return;
      }

      const buffer = await readGstr1TemplateFile(
        tpl.storedFilePath,
        `${tpl.filename} (${tpl.version})`
      );
      const inspected = await reInspectGstr1WorksheetAtRow(buffer, sheetName, headerRow);
      const suggestedColumnMappings =
        datasetKeyRaw && datasetKeyRaw in GSTR1_DATASET_REGISTRY
          ? proposeColumnsForDataset(
              inspected.columns,
              datasetKeyRaw as keyof typeof GSTR1_DATASET_REGISTRY
            )
          : undefined;

      res.json({
        ...inspected,
        ...(suggestedColumnMappings ? { suggestedColumnMappings } : {}),
      });
    } catch (err) {
      const msg = err instanceof Error ? err.message : 'Failed to re-inspect worksheet.';
      res.status(400).json({ error: msg });
    }
  }
);

app.post(
  '/api/admin/gstr1/templates/:templateId/validate-mapping',
  requireAuth,
  requireAdmin,
  async (req: AuthRequest, res) => {
    try {
      const templateId = String(req.params.templateId || '').trim();
      const db = await readDb();
      const tpl = (db.gstr1Templates || []).find((t) => t.id === templateId);
      if (!tpl) {
        res.status(404).json({ error: 'GSTR-1 template version not found.' });
        return;
      }

      let discovered = tpl.discoveredSchema;
      if (!discovered) {
        let buffer: Buffer;
        try {
          buffer = await readGstr1TemplateFile(
            tpl.storedFilePath,
            `${tpl.filename} (${tpl.version})`
          );
        } catch (fileErr) {
          res.status(400).json({
            error:
              fileErr instanceof Error
                ? fileErr.message
                : 'Stored template binary is missing and cannot be inspected.',
          });
          return;
        }
        discovered = await discoverGstr1WorkbookSchema(buffer, tpl.filename);
      }

      let mappingConfig;
      try {
        mappingConfig = req.body?.mappingConfig
          ? sanitizeGstr1MappingConfigInput(req.body.mappingConfig, discovered)
          : resolveTemplateMappingWithDraftRecovery(tpl, discovered);
      } catch (sanErr) {
        res.status(400).json({
          error: sanErr instanceof Error ? sanErr.message : 'Invalid mapping configuration.',
        });
        return;
      }

      const liveColumns = await collectOverriddenHeaderColumns(
        tpl.storedFilePath,
        `${tpl.filename} (${tpl.version})`,
        discovered,
        mappingConfig
      );
      const validation = validateGstr1TemplateMapping(discovered, mappingConfig, liveColumns);
      const compareBaseline =
        (tpl.comparedAgainstTemplateId
          ? (db.gstr1Templates || []).find((t) => t.id === tpl.comparedAgainstTemplateId)
          : null) ||
        (tpl.status !== 'active'
          ? (db.gstr1Templates || []).find((t) => t.status === 'active')
          : null) ||
        null;
      const compatibilityReport = generateGstr1CompatibilityReport(
        discovered,
        mappingConfig,
        compareBaseline && compareBaseline.id !== tpl.id ? compareBaseline : null,
        validation
      );

      res.json({ validation, compatibilityReport });
    } catch (err) {
      console.error('Validate GSTR-1 template mapping error:', err);
      res.status(500).json({ error: 'Failed to validate GSTR-1 template mapping.' });
    }
  }
);

app.put(
  '/api/admin/gstr1/templates/:templateId/mapping',
  requireAuth,
  requireAdmin,
  async (req: AuthRequest, res) => {
    try {
      const templateId = String(req.params.templateId || '').trim();
      const db = await readDb();
      const tpl = (db.gstr1Templates || []).find((t) => t.id === templateId);
      if (!tpl) {
        res.status(404).json({ error: 'GSTR-1 template version not found.' });
        return;
      }

      let discovered = tpl.discoveredSchema;
      if (!discovered) {
        let buffer: Buffer;
        try {
          buffer = await readGstr1TemplateFile(
            tpl.storedFilePath,
            `${tpl.filename} (${tpl.version})`
          );
        } catch (fileErr) {
          res.status(400).json({
            error:
              fileErr instanceof Error
                ? fileErr.message
                : 'Stored template binary is missing and cannot be inspected.',
          });
          return;
        }
        discovered = await discoverGstr1WorkbookSchema(buffer, tpl.filename);
      }

      let sanitizedMapping;
      try {
        sanitizedMapping = sanitizeGstr1MappingConfigInput(req.body?.mappingConfig, discovered);
      } catch (sanErr) {
        res.status(400).json({
          error: sanErr instanceof Error ? sanErr.message : 'Invalid mapping configuration.',
        });
        return;
      }

      const liveColumns = await collectOverriddenHeaderColumns(
        tpl.storedFilePath,
        `${tpl.filename} (${tpl.version})`,
        discovered,
        sanitizedMapping
      );
      const validation = validateGstr1TemplateMapping(discovered, sanitizedMapping, liveColumns);

      if (tpl.status === 'active' && !validation.valid) {
        res.status(400).json({
          error:
            'Cannot save an invalid mapping onto the currently Active template. Fix all blockers first.',
          validationErrors: validation.errors,
          validation,
        });
        return;
      }

      const compareBaseline =
        (tpl.comparedAgainstTemplateId
          ? (db.gstr1Templates || []).find((t) => t.id === tpl.comparedAgainstTemplateId)
          : null) ||
        (tpl.status !== 'active'
          ? (db.gstr1Templates || []).find((t) => t.status === 'active')
          : null) ||
        null;
      const compatibilityReport = generateGstr1CompatibilityReport(
        discovered,
        sanitizedMapping,
        compareBaseline && compareBaseline.id !== tpl.id ? compareBaseline : null,
        validation
      );
      const updatedValidatedSheets = deriveLegacyValidatedSheets(
        discovered,
        sanitizedMapping,
        liveColumns
      );
      const now = new Date().toISOString();

      const updated = await updateDb((state) => {
        const target = (state.gstr1Templates || []).find((t) => t.id === templateId);
        if (!target) return null;
        target.schemaVersion = 2;
        target.structureFingerprint = discovered!.structureFingerprint;
        target.discoveredSchema = discovered;
        target.mappingConfig = sanitizedMapping;
        target.compatibilityReport = compatibilityReport;
        target.validatedSheets = updatedValidatedSheets;
        target.validationSummary = {
          allSheetNames: discovered!.sheets.map((s) => s.sheetName),
          warnings: validation.warnings,
        };
        target.mappingUpdatedBy = req.user!.id;
        target.mappingUpdatedAt = now;
        return target;
      });

      if (!updated) {
        res.status(404).json({ error: 'GSTR-1 template version not found.' });
        return;
      }

      res.json({
        template: updated,
        validation,
        compatibilityReport,
      });
    } catch (err) {
      console.error('Update GSTR-1 template mapping error:', err);
      res.status(500).json({ error: 'Failed to save GSTR-1 template mapping.' });
    }
  }
);

app.post(
  '/api/admin/gstr1/templates/:templateId/activate',
  requireAuth,
  requireAdmin,
  async (req: AuthRequest, res) => {
    try {
      const templateId = String(req.params.templateId || '').trim();
      const dbBefore = await readDb();
      const targetBefore = (dbBefore.gstr1Templates || []).find((t) => t.id === templateId);
      if (!targetBefore) {
        res.status(404).json({ error: 'GSTR-1 template version not found.' });
        return;
      }

      // Verify stored original workbook binary exists & run full server-side mapping validation before activating
      let buffer: Buffer;
      try {
        buffer = await readGstr1TemplateFile(
          targetBefore.storedFilePath,
          `${targetBefore.filename} (${targetBefore.version})`
        );
      } catch (fileErr) {
        res.status(400).json({
          error:
            fileErr instanceof Error
              ? fileErr.message
              : 'Stored template binary is missing and cannot be activated.',
        });
        return;
      }

      const discovered =
        targetBefore.discoveredSchema ??
        (await discoverGstr1WorkbookSchema(buffer, targetBefore.filename));
      const mappingConfig = resolveTemplateMappingWithDraftRecovery(targetBefore, discovered);
      const liveColumns = await collectOverriddenHeaderColumns(
        targetBefore.storedFilePath,
        `${targetBefore.filename} (${targetBefore.version})`,
        discovered,
        mappingConfig
      );
      const validation = validateGstr1TemplateMapping(discovered, mappingConfig, liveColumns);

      if (!validation.valid) {
        res.status(400).json({
          error:
            'Template mapping validation failed. Resolve all blockers and acknowledge unmapped worksheets before activating.',
          validationErrors: validation.errors,
          validation,
        });
        return;
      }

      const updatedValidatedSheets = deriveLegacyValidatedSheets(
        discovered,
        mappingConfig,
        liveColumns
      );
      const now = new Date().toISOString();

      const activationResult = await updateDb((state) => {
        const target = (state.gstr1Templates || []).find((t) => t.id === templateId);
        if (!target) return { outcome: 'not_found' as const };
        if ((target.mappingUpdatedAt || '') !== (targetBefore.mappingUpdatedAt || '')) {
          return { outcome: 'conflict' as const };
        }
        for (const t of state.gstr1Templates) {
          if (t.id === templateId) {
            t.status = 'active';
            t.activatedAt = now;
            delete t.deactivatedAt;
            t.schemaVersion = 2;
            t.structureFingerprint = discovered.structureFingerprint;
            t.discoveredSchema = discovered;
            t.mappingConfig = mappingConfig;
            t.validatedSheets = updatedValidatedSheets;
            t.validationSummary = {
              allSheetNames: discovered.sheets.map((s) => s.sheetName),
              warnings: validation.warnings,
            };
          } else if (t.status === 'active') {
            t.status = 'inactive';
            t.deactivatedAt = now;
          }
        }
        return { outcome: 'activated' as const, template: target };
      });

      if (activationResult.outcome === 'not_found') {
        res.status(404).json({ error: 'GSTR-1 template version not found.' });
        return;
      }
      if (activationResult.outcome === 'conflict') {
        res.status(409).json({
          error:
            'Template mapping was modified concurrently during activation. Reload and re-validate before activating.',
        });
        return;
      }
      res.json({ template: activationResult.template, validation });
    } catch (err) {
      console.error('Activate GSTR-1 template error:', err);
      res.status(500).json({ error: 'Failed to activate GSTR-1 template.' });
    }
  }
);

app.post(
  '/api/admin/gstr1/templates/:templateId/deactivate',
  requireAuth,
  requireAdmin,
  async (req: AuthRequest, res) => {
    try {
      const templateId = String(req.params.templateId || '').trim();
      const now = new Date().toISOString();

      const updated = await updateDb((state) => {
        const target = (state.gstr1Templates || []).find((t) => t.id === templateId);
        if (!target) return null;
        target.status = 'inactive';
        target.deactivatedAt = now;
        return target;
      });

      if (!updated) {
        res.status(404).json({ error: 'GSTR-1 template version not found.' });
        return;
      }
      res.json({ template: updated });
    } catch (err) {
      console.error('Deactivate GSTR-1 template error:', err);
      res.status(500).json({ error: 'Failed to deactivate GSTR-1 template.' });
    }
  }
);

app.get(
  '/api/admin/gstr1/templates/:templateId/download',
  requireAuth,
  requireAdmin,
  async (req: AuthRequest, res) => {
    try {
      const db = await readDb();
      const tpl = (db.gstr1Templates || []).find((t) => t.id === req.params.templateId);
      if (!tpl) {
        res.status(404).json({ error: 'GSTR-1 template not found.' });
        return;
      }
      const fullPath = resolveSafeStoragePath(TEMPLATES_DIR, tpl.storedFilePath);
      try {
        await fs.access(fullPath);
      } catch {
        res.status(404).json({
          error: `Stored binary for GSTR-1 template "${tpl.filename}" (${tpl.version}) is missing from server storage.`,
        });
        return;
      }
      res.setHeader(
        'Content-Type',
        'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
      );
      res.setHeader('Content-Disposition', `attachment; filename="${sanitizeFilename(tpl.filename)}"`);
      res.sendFile(fullPath);
    } catch (err) {
      console.error('Download GSTR-1 template error:', err);
      res.status(500).json({ error: 'Failed to download template file.' });
    }
  }
);

// ---------------------------------------------------------------------------
// Module D3: Client GSTR-1 Pre-Export Validation, Conversion & History
// ---------------------------------------------------------------------------

app.get('/api/clients/:clientId/gstr1/exports', requireAuth, async (req: AuthRequest, res) => {
  const clientId = assertClientAccess(req, res);
  if (!clientId) return;

  try {
    const db = await readDb();
    const exportsList = (db.gstr1Exports || [])
      .filter((e) => e.clientId === clientId)
      .sort((a, b) => b.createdAt.localeCompare(a.createdAt));
    res.json({ exports: exportsList });
  } catch (err) {
    console.error('List GSTR-1 exports error:', err);
    res.status(500).json({ error: 'Failed to load GSTR-1 export history.' });
  }
});

const ALLOWED_DOCS_NATURES = new Set<Gstr1DocsNatureOfDocument>([
  'Invoices for outward supply',
  'Credit Note',
  'Debit Note',
]);

const ALLOWED_DOCS_GAP_STATUSES = new Set<Gstr1DocsGapStatus>([
  'pending_review',
  'confirmed_cancelled',
  'unused_unissued',
  'unrecorded_missing',
]);

function parseGstr1DocsOverrides(raw: unknown): Gstr1DocsSeriesOverride[] {
  if (!Array.isArray(raw)) return [];
  const result: Gstr1DocsSeriesOverride[] = [];
  for (const item of raw.slice(0, 200)) {
    if (!item || typeof item !== 'object') continue;
    const rec = item as Record<string, unknown>;
    const seriesKey = typeof rec.seriesKey === 'string' ? rec.seriesKey.trim().slice(0, 240) : '';
    if (!seriesKey || !Array.isArray(rec.rangeDecisions)) continue;
    const rangeDecisions: Gstr1DocsRangeDecision[] = [];
    for (const rawDec of rec.rangeDecisions.slice(0, 500)) {
      if (!rawDec || typeof rawDec !== 'object') continue;
      const dec = rawDec as Record<string, unknown>;
      const rangeKey = typeof dec.rangeKey === 'string' ? dec.rangeKey.trim().slice(0, 200) : '';
      const status = typeof dec.status === 'string' ? dec.status.trim() : '';
      if (!rangeKey || !ALLOWED_DOCS_GAP_STATUSES.has(status as Gstr1DocsGapStatus)) continue;
      const hasCount = dec.confirmedCancelledCount !== undefined && dec.confirmedCancelledCount !== null;
      const countNum = hasCount ? Number(dec.confirmedCancelledCount) : NaN;
      rangeDecisions.push({
        rangeKey,
        status: status as Gstr1DocsGapStatus,
        ...(hasCount && Number.isFinite(countNum) && countNum >= 0
          ? { confirmedCancelledCount: Math.trunc(countNum) }
          : {}),
      });
    }
    if (rangeDecisions.length > 0) {
      result.push({ seriesKey, rangeDecisions });
    }
  }
  return result;
}

function parseGstr1CancelledDocuments(raw: unknown): Gstr1CancelledDocumentInput[] {
  if (!Array.isArray(raw)) return [];
  const result: Gstr1CancelledDocumentInput[] = [];
  for (const item of raw.slice(0, 2000)) {
    if (!item || typeof item !== 'object') continue;
    const rec = item as Record<string, unknown>;
    const nature = typeof rec.natureOfDocument === 'string' ? rec.natureOfDocument.trim() : '';
    const documentNumber =
      typeof rec.documentNumber === 'string' ? rec.documentNumber.trim().slice(0, 80) : '';
    const financialYear =
      typeof rec.financialYear === 'string' ? rec.financialYear.trim().slice(0, 20) : undefined;
    if (!ALLOWED_DOCS_NATURES.has(nature as Gstr1DocsNatureOfDocument) || !documentNumber) continue;
    result.push({
      natureOfDocument: nature as Gstr1DocsNatureOfDocument,
      documentNumber,
      ...(financialYear ? { financialYear } : {}),
    });
  }
  return result;
}

app.post('/api/clients/:clientId/gstr1/preview', requireAuth, async (req: AuthRequest, res) => {
  const clientId = assertClientAccess(req, res);
  if (!clientId) return;

  try {
    const financialYear = req.body?.financialYear ? String(req.body.financialYear).trim() : undefined;
    const returnPeriod = req.body?.returnPeriod ? String(req.body.returnPeriod).trim() : undefined;
    const docsOverrides = parseGstr1DocsOverrides(req.body?.docsOverrides);
    const cancelledDocuments = parseGstr1CancelledDocuments(req.body?.cancelledDocuments);

    const db = await readDb();
    const client = db.clients.find((c) => c.id === clientId);
    if (!client) {
      res.status(404).json({ error: 'Client not found.' });
      return;
    }

    let salesInvoices = db.invoices.filter((i) => i.clientId === clientId && i.category === 'sales');
    let notes = (db.creditDebitNotes || []).filter((n) => n.clientId === clientId);

    if (financialYear) {
      salesInvoices = salesInvoices.filter((i) => i.financialYear === financialYear);
      notes = notes.filter((n) => n.financialYear === financialYear);
    }
    if (returnPeriod) {
      salesInvoices = salesInvoices.filter((i) => i.returnPeriod === returnPeriod);
      notes = notes.filter((n) => n.returnPeriod === returnPeriod);
    }

    const activeTemplate = (db.gstr1Templates || []).find((t) => t.status === 'active') || null;
    const tolerance = Number(db.settings.defaultRoundOffTolerance || 1.0);

    const prepared = previewAndValidateGstr1({
      client,
      salesInvoices,
      creditDebitNotes: notes,
      activeTemplate,
      rules: db.settings.gstr1Rules || DEFAULT_GSTR1_RULES,
      roundOffTolerance: tolerance,
      cancelledDocuments,
      docsOverrides,
    });

    res.json({
      activeTemplate,
      summary: prepared.summary,
    });
  } catch (err) {
    console.error('GSTR-1 preview error:', err);
    res.status(500).json({ error: 'Failed to run GSTR-1 pre-export validation.' });
  }
});

app.post('/api/clients/:clientId/gstr1/export', requireAuth, async (req: AuthRequest, res) => {
  const clientId = assertClientAccess(req, res);
  if (!clientId) return;

  try {
    const financialYear = req.body?.financialYear ? String(req.body.financialYear).trim() : undefined;
    const returnPeriod = req.body?.returnPeriod ? String(req.body.returnPeriod).trim() : undefined;
    const docsOverrides = parseGstr1DocsOverrides(req.body?.docsOverrides);
    const cancelledDocuments = parseGstr1CancelledDocuments(req.body?.cancelledDocuments);

    const db = await readDb();
    const client = db.clients.find((c) => c.id === clientId);
    if (!client) {
      res.status(404).json({ error: 'Client not found.' });
      return;
    }

    const activeTemplate = (db.gstr1Templates || []).find((t) => t.status === 'active');
    if (!activeTemplate) {
      res.status(400).json({
        error:
          'No active official GSTR-1 Excel template is configured. Ask Master Admin to upload and activate the official template first.',
      });
      return;
    }

    let salesInvoices = db.invoices.filter((i) => i.clientId === clientId && i.category === 'sales');
    let notes = (db.creditDebitNotes || []).filter((n) => n.clientId === clientId);

    if (financialYear) {
      salesInvoices = salesInvoices.filter((i) => i.financialYear === financialYear);
      notes = notes.filter((n) => n.financialYear === financialYear);
    }
    if (returnPeriod) {
      salesInvoices = salesInvoices.filter((i) => i.returnPeriod === returnPeriod);
      notes = notes.filter((n) => n.returnPeriod === returnPeriod);
    }

    const fyLabel = financialYear || salesInvoices[0]?.financialYear || notes[0]?.financialYear || client.defaultFinancialYear;
    const rpLabel = returnPeriod || salesInvoices[0]?.returnPeriod || notes[0]?.returnPeriod || client.defaultReturnPeriod;
    const tolerance = Number(db.settings.defaultRoundOffTolerance || 1.0);

    const { exportId, filename, storedFilePath, prepared, mappingSnapshot } =
      await generateAndSaveGstr1Excel({
        client,
        financialYear: fyLabel,
        returnPeriod: rpLabel,
        salesInvoices,
        creditDebitNotes: notes,
        activeTemplate,
        rules: db.settings.gstr1Rules || DEFAULT_GSTR1_RULES,
        roundOffTolerance: tolerance,
        cancelledDocuments,
        docsOverrides,
      });

    const record: Gstr1ExportRecord = {
      id: exportId,
      clientId,
      financialYear: fyLabel,
      returnPeriod: rpLabel,
      templateId: activeTemplate.id,
      templateVersion: activeTemplate.version,
      filename,
      storedFilePath,
      summary: prepared.summary,
      mappingSnapshot,
      generatedBy: req.user!.id,
      createdAt: new Date().toISOString(),
    };

    try {
      await updateDb((state) => {
        if (!Array.isArray(state.gstr1Exports)) state.gstr1Exports = [];
        state.gstr1Exports.push(record);
      });
    } catch (dbErr) {
      try {
        await fs.unlink(resolveSafeStoragePath(EXPORTS_DIR, storedFilePath));
      } catch {
        // Best-effort cleanup of orphaned export file
      }
      throw dbErr;
    }

    res.status(201).json({ exportRecord: record });
  } catch (err) {
    console.error('GSTR-1 export error:', err);
    const msg = err instanceof Error ? err.message : 'Failed to generate GSTR-1 Excel workbook.';
    res.status(400).json({ error: msg });
  }
});

app.get(
  '/api/clients/:clientId/gstr1/exports/:exportId/download',
  requireAuth,
  async (req: AuthRequest, res) => {
    const clientId = assertClientAccess(req, res);
    if (!clientId) return;

    try {
      const db = await readDb();
      const exp = (db.gstr1Exports || []).find(
        (e) => e.id === req.params.exportId && e.clientId === clientId
      );
      if (!exp) {
        res.status(404).json({ error: 'GSTR-1 export file not found.' });
        return;
      }
      const fullPath = resolveSafeStoragePath(EXPORTS_DIR, exp.storedFilePath);
      try {
        await fs.access(fullPath);
      } catch {
        res.status(404).json({
          error: `Stored GSTR-1 export workbook "${exp.filename}" is missing from server storage.`,
        });
        return;
      }
      res.setHeader(
        'Content-Type',
        'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
      );
      res.setHeader('Content-Disposition', `attachment; filename="${sanitizeFilename(exp.filename)}"`);
      res.sendFile(fullPath);
    } catch (err) {
      console.error('Download GSTR-1 export error:', err);
      res.status(500).json({ error: 'Failed to download GSTR-1 export file.' });
    }
  }
);

// ---------------------------------------------------------------------------
// Module C: IMS Reconciliation
// ---------------------------------------------------------------------------

app.get('/api/clients/:clientId/reconciliations', requireAuth, async (req: AuthRequest, res) => {
  const clientId = assertClientAccess(req, res);
  if (!clientId) return;

  try {
    const db = await readDb();
    const runs = db.reconciliations
      .filter((r) => r.clientId === clientId)
      .sort((a, b) => b.createdAt.localeCompare(a.createdAt));
    res.json({ reconciliations: runs });
  } catch (err) {
    console.error('List reconciliations error:', err);
    res.status(500).json({ error: 'Failed to fetch reconciliation history.' });
  }
});

app.post(
  '/api/clients/:clientId/reconciliations',
  requireAuth,
  uploadMemory.fields([
    { name: 'booksFile', maxCount: 1 },
    { name: 'imsFile', maxCount: 1 },
  ]),
  async (req: AuthRequest, res) => {
    const clientId = assertClientAccess(req, res);
    if (!clientId) return;

    try {
      const files = req.files as Record<string, Express.Multer.File[]> | undefined;
      const booksUploaded = files?.booksFile?.[0];
      const imsUploaded = files?.imsFile?.[0];
      const exportId = req.body?.exportId ? String(req.body.exportId).trim() : '';
      const useSampleIms = String(req.body?.useSampleIms || '') === 'true';

      const db = await readDb();
      const client = db.clients.find((c) => c.id === clientId);
      if (!client) {
        res.status(404).json({ error: 'Client not found.' });
        return;
      }

      let booksBuffer: Buffer;
      let booksFilename: string;

      if (booksUploaded) {
        booksBuffer = booksUploaded.buffer;
        booksFilename = booksUploaded.originalname;
      } else if (exportId) {
        const exp = db.exports.find(
          (e) => e.id === exportId && e.clientId === clientId && e.category === 'purchase'
        );
        if (!exp) {
          res.status(404).json({ error: 'Selected Purchase Register export not found.' });
          return;
        }
        const expPath = resolveSafeStoragePath(EXPORTS_DIR, exp.storedFilePath);
        booksBuffer = await fs.readFile(expPath);
        booksFilename = exp.filename;
      } else {
        res.status(400).json({
          error: 'Upload a Purchase Register Excel file or select a previously generated Purchase Register export.',
        });
        return;
      }

      let imsBuffer: Buffer;
      let imsFilename: string;

      if (imsUploaded) {
        imsBuffer = imsUploaded.buffer;
        imsFilename = imsUploaded.originalname;
      } else if (useSampleIms) {
        const sampleName = 'IMS_B2B_A_07DRCPS8617F2ZH_29112026_54d162a1.csv';
        const samplePath = resolveSafeStoragePath(
          path.resolve(process.cwd(), 'public/assets/aistudio'),
          sampleName
        );
        imsBuffer = await fs.readFile(samplePath);
        imsFilename = sampleName;
      } else {
        res.status(400).json({
          error: 'Upload a GST Portal IMS (.csv/.xlsx) or GSTR-2B (.xlsx) file.',
        });
        return;
      }

      const financialYear = String(req.body?.financialYear || client.defaultFinancialYear).trim();
      const returnPeriod = String(req.body?.returnPeriod || client.defaultReturnPeriod).trim();

      const books = await parsePurchaseRegisterExcel(booksBuffer);
      const { portalFormat, records: imsRecords } = await parsePortalFile(imsBuffer, imsFilename);
      const { summary, rows } = reconcileBooksVsIms(books, imsRecords);

      // Persist uploaded source files and generated reconciliation report
      const runId = crypto.randomUUID();
      const safeReconUploadDir = resolveSafeStoragePath(UPLOADS_DIR, `${clientId}/recon_${runId}`);
      await fs.mkdir(safeReconUploadDir, { recursive: true });

      const booksPath = resolveSafeStoragePath(safeReconUploadDir, sanitizeFilename(booksFilename));
      const imsPath = resolveSafeStoragePath(safeReconUploadDir, sanitizeFilename(imsFilename));
      await fs.writeFile(booksPath, booksBuffer);
      await fs.writeFile(imsPath, imsBuffer);

      const report = await generateReconciliationReportExcel({
        clientId,
        clientName: client.name,
        clientGstin: client.gstin,
        financialYear,
        returnPeriod,
        portalFormat,
        summary,
        rows,
      });

      const run: ReconciliationRun = {
        id: runId,
        clientId,
        financialYear,
        returnPeriod,
        portalFormat,
        booksFilename,
        booksStoredPath: path.relative(UPLOADS_DIR, booksPath),
        imsFilename,
        imsStoredPath: path.relative(UPLOADS_DIR, imsPath),
        reportFilename: report.filename,
        reportStoredPath: report.storedFilePath,
        summary,
        rows,
        createdBy: req.user!.id,
        createdAt: new Date().toISOString(),
      };

      await updateDb((state) => {
        state.reconciliations.push(run);
      });

      res.status(201).json({ reconciliation: run });
    } catch (err) {
      console.error('Reconciliation error:', err);
      const msg = err instanceof Error ? err.message : 'IMS reconciliation failed.';
      res.status(400).json({ error: msg });
    }
  }
);

app.get(
  '/api/clients/:clientId/reconciliations/:runId/report',
  requireAuth,
  async (req: AuthRequest, res) => {
    const clientId = assertClientAccess(req, res);
    if (!clientId) return;

    try {
      const db = await readDb();
      const run = db.reconciliations.find(
        (r) => r.id === req.params.runId && r.clientId === clientId
      );
      if (!run) {
        res.status(404).json({ error: 'Reconciliation run not found.' });
        return;
      }
      const fullPath = resolveSafeStoragePath(EXPORTS_DIR, run.reportStoredPath);
      res.setHeader(
        'Content-Type',
        'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
      );
      res.setHeader(
        'Content-Disposition',
        `attachment; filename="${sanitizeFilename(run.reportFilename)}"`
      );
      res.sendFile(fullPath);
    } catch (err) {
      console.error('Download recon report error:', err);
      res.status(500).json({ error: 'Failed to download reconciliation report.' });
    }
  }
);

// ---------------------------------------------------------------------------
// Staff Management (Admin Only)
// ---------------------------------------------------------------------------

app.get('/api/staff', requireAuth, requireAdmin, async (_req, res) => {
  try {
    const db = await readDb();
    res.json({ users: db.users.map(toSafeUser) });
  } catch (err) {
    console.error('List staff error:', err);
    res.status(500).json({ error: 'Failed to fetch staff accounts.' });
  }
});

app.post('/api/staff', requireAuth, requireAdmin, async (req, res) => {
  try {
    const name = String(req.body?.name || '').trim();
    const email = String(req.body?.email || '').trim().toLowerCase();
    const password = String(req.body?.password || '');
    const assignedClientIds = Array.isArray(req.body?.assignedClientIds)
      ? req.body.assignedClientIds.map(String)
      : [];

    if (!name || !email || !email.includes('@')) {
      res.status(400).json({ error: 'Valid name and email are required.' });
      return;
    }
    if (password.length < 8) {
      res.status(400).json({ error: 'Staff password must be at least 8 characters.' });
      return;
    }

    const created = await updateDb((state) => {
      if (state.users.some((u) => u.email.toLowerCase() === email)) {
        throw new Error('DUPLICATE_EMAIL');
      }
      const validClientIds = new Set(state.clients.map((c) => c.id));
      const now = new Date().toISOString();
      const user: UserRecord = {
        id: crypto.randomUUID(),
        name,
        email,
        role: 'staff',
        passwordHash: hashPassword(password),
        assignedClientIds: assignedClientIds.filter((id: string) => validClientIds.has(id)),
        active: true,
        createdAt: now,
        updatedAt: now,
      };
      state.users.push(user);
      return user;
    });

    res.status(201).json({ user: toSafeUser(created) });
  } catch (err) {
    if (err instanceof Error && err.message === 'DUPLICATE_EMAIL') {
      res.status(409).json({ error: 'A user with this email already exists.' });
      return;
    }
    console.error('Create staff error:', err);
    res.status(500).json({ error: 'Failed to create staff account.' });
  }
});

app.patch('/api/staff/:userId', requireAuth, requireAdmin, async (req, res) => {
  try {
    const userId = String(req.params.userId);
    const updated = await updateDb((state) => {
      const user = state.users.find((u) => u.id === userId);
      if (!user) return null;

      if (req.body?.name !== undefined) {
        const n = String(req.body.name).trim();
        if (n) user.name = n;
      }
      if (req.body?.active !== undefined && user.role !== 'admin') {
        user.active = Boolean(req.body.active);
      }
      if (req.body?.password !== undefined && String(req.body.password).length > 0) {
        const pw = String(req.body.password);
        if (pw.length < 8) {
          throw new Error('WEAK_PASSWORD');
        }
        user.passwordHash = hashPassword(pw);
      }
      if (Array.isArray(req.body?.assignedClientIds)) {
        const validIds = new Set(state.clients.map((c) => c.id));
        user.assignedClientIds = req.body.assignedClientIds
          .map(String)
          .filter((id: string) => validIds.has(id));
      }
      user.updatedAt = new Date().toISOString();
      return user;
    });

    if (!updated) {
      res.status(404).json({ error: 'User not found.' });
      return;
    }
    res.json({ user: toSafeUser(updated) });
  } catch (err) {
    if (err instanceof Error && err.message === 'WEAK_PASSWORD') {
      res.status(400).json({ error: 'Password must be at least 8 characters.' });
      return;
    }
    console.error('Update staff error:', err);
    res.status(500).json({ error: 'Failed to update staff account.' });
  }
});

// ---------------------------------------------------------------------------
// Settings & Backup (Admin)
// ---------------------------------------------------------------------------

app.get('/api/settings', requireAuth, async (_req, res) => {
  try {
    const db = await readDb();
    const diag = await checkStorageHealth();
    res.json({
      settings: db.settings,
      deployment: {
        activeBackend: diag.activeBackend,
        databaseConfigured: diag.databaseConfigured,
        databaseConnected: diag.databaseConnected,
        databaseTarget: diag.databaseTarget,
        storageDir: diag.storageDir,
        storageWritable: diag.storageWritable,
        geminiConfigured: Boolean(process.env.GEMINI_API_KEY),
      },
    });
  } catch (err) {
    console.error('Get settings error:', err);
    res.status(500).json({ error: 'Failed to load settings.' });
  }
});

app.patch('/api/settings', requireAuth, requireAdmin, async (req, res) => {
  try {
    const updated = await updateDb((state) => {
      if (req.body?.companyName !== undefined) {
        state.settings.companyName = String(req.body.companyName).trim() || 'LEGOMARK INDIA';
      }
      if (req.body?.defaultRoundOffTolerance !== undefined) {
        const tol = Number(req.body.defaultRoundOffTolerance);
        if (!isNaN(tol) && tol >= 0 && tol <= 10) {
          state.settings.defaultRoundOffTolerance = tol.toFixed(2);
        }
      }
      if (req.body?.backupRetentionDays !== undefined) {
        const days = Number(req.body.backupRetentionDays);
        if (!isNaN(days) && days >= 7) {
          state.settings.backupRetentionDays = Math.round(days);
        }
      }
      return state.settings;
    });
    res.json({ settings: updated });
  } catch (err) {
    console.error('Update settings error:', err);
    res.status(500).json({ error: 'Failed to update settings.' });
  }
});

app.get('/api/settings/backup', requireAuth, requireAdmin, async (_req, res) => {
  try {
    const { filename, content } = await createJsonBackup();
    res.setHeader('Content-Type', 'application/json');
    res.setHeader('Content-Disposition', `attachment; filename="${filename}"`);
    res.send(content);
  } catch (err) {
    console.error('Backup export error:', err);
    res.status(500).json({ error: 'Failed to generate backup.' });
  }
});

// ---------------------------------------------------------------------------
// Frontend Serving (Vite Dev Middleware or Static Production Dist)
// ---------------------------------------------------------------------------

export interface GracefulShutdownOptions {
  server: import('http').Server | null;
  timeoutMs?: number;
  closeStorageFn?: () => Promise<void>;
  onComplete?: (exitCode: number) => void;
  logger?: Pick<typeof console, 'log' | 'error'>;
}

export function createGracefulShutdownController(options: GracefulShutdownOptions) {
  let shutdownPromise: Promise<number> | null = null;
  const timeoutMs = options.timeoutMs ?? 10_000;
  const closeStorageFn = options.closeStorageFn ?? closeStorage;
  const logger = options.logger ?? console;

  return function shutdown(signal: string): Promise<number> {
    if (shutdownPromise) {
      logger.log(`[Shutdown] Duplicate ${signal} received; shutdown already in progress.`);
      return shutdownPromise;
    }

    shutdownPromise = (async () => {
      logger.log(`[Shutdown] Received ${signal}. Stopping new HTTP requests...`);
      let exitCode = 0;

      if (options.server && options.server.listening) {
        let timer: ReturnType<typeof setTimeout> | null = null;
        try {
          await new Promise<void>((resolve, reject) => {
            let settled = false;
            timer = setTimeout(() => {
              if (settled) return;
              settled = true;
              logger.error(
                `[Shutdown] Timed out after ${timeoutMs}ms waiting for in-flight HTTP requests; force-closing remaining connections.`
              );
              if (typeof options.server?.closeAllConnections === 'function') {
                options.server.closeAllConnections();
              }
              resolve();
            }, timeoutMs);
            if (typeof timer.unref === 'function') timer.unref();

            options.server!.close((err) => {
              if (settled) return;
              settled = true;
              if (timer) clearTimeout(timer);
              if (err) reject(err);
              else resolve();
            });

            // Close idle keep-alive sockets immediately while allowing active requests to finish
            if (typeof options.server?.closeIdleConnections === 'function') {
              options.server.closeIdleConnections();
            }
          });
        } catch (err) {
          exitCode = 1;
          logger.error('[Shutdown] Error closing HTTP server:', err);
        } finally {
          if (timer) clearTimeout(timer);
        }
      }

      try {
        await closeStorageFn();
        logger.log('[Shutdown] PostgreSQL connection pool closed safely.');
      } catch (err) {
        exitCode = 1;
        logger.error('[Shutdown] Error closing PostgreSQL connection pool:', err);
      }

      options.onComplete?.(exitCode);
      return exitCode;
    })();

    return shutdownPromise;
  };
}

async function startServer() {
  await initializeStorage();
  await cleanupStaleGstr1TempFiles().catch(() => {});
  await syncEnvSuperAdminIfConfigured();

  if (process.env.NODE_ENV !== 'production') {
    const vite = await createViteServer({
      server: { middlewareMode: true },
      appType: 'spa',
    });
    app.use(vite.middlewares);
  } else {
    const distDir = path.resolve(process.cwd(), 'dist');
    app.use(express.static(distDir));
    app.get('*', (_req, res) => {
      res.sendFile(path.resolve(distDir, 'index.html'));
    });
  }

  const httpServer = app.listen(PORT, '0.0.0.0', () => {
    console.log(`LEGOMARK GST SMART running on http://0.0.0.0:${PORT}`);
  });

  const triggerShutdown = createGracefulShutdownController({
    server: httpServer,
    timeoutMs: 10_000,
    closeStorageFn: closeStorage,
    onComplete: (exitCode) => process.exit(exitCode),
  });

  process.on('SIGTERM', () => {
    void triggerShutdown('SIGTERM');
  });
  process.on('SIGINT', () => {
    void triggerShutdown('SIGINT');
  });
}

export { app, handlePdfBatchProcessing };

const isDirectExecution =
  Boolean(process.argv[1]) &&
  path.resolve(process.argv[1]) === path.resolve(fileURLToPath(import.meta.url));

if (isDirectExecution && process.env.DISABLE_AUTO_START !== '1') {
  startServer().catch((err) => {
    console.error('Fatal server startup error:', err);
    process.exit(1);
  });
}
