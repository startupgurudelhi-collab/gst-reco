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
  classifyGeminiError,
  formatFriendlyGeminiError,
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
  UPLOADS_DIR,
  updateDb,
} from './src/server/storage.ts';
import {
  detectDuplicatesInList,
  recalculateAndValidateInvoice,
  validateGstin,
} from './src/shared/gstValidator.ts';
import type {
  BusyExportRecord,
  ClientRecord,
  DocumentBatch,
  DocumentCategory,
  ExtractedInvoice,
  ReconciliationRun,
  UserRecord,
} from './src/shared/types.ts';

dotenv.config();
ensureDirectoriesSync();

const app = express();
const PORT = Number(process.env.PORT || 3000);

app.use(express.json({ limit: '10mb' }));

const uploadMemory = multer({
  storage: multer.memoryStorage(),
  limits: {
    fileSize: 50 * 1024 * 1024, // 50 MB max per document
  },
});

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
      state.exports = state.exports.filter((e) => e.clientId !== clientId);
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
  pdfBuffer: Buffer;
  existingBatchId?: string;
  pdfProcessor?: typeof processPdfBatchWithGemini;
}) {
  const now = new Date().toISOString();
  const batchId = params.existingBatchId || crypto.randomUUID();

  if (params.existingBatchId) {
    await updateDb((state) => {
      const existing = state.batches.find(
        (b) => b.id === batchId && b.clientId === params.client.id
      );
      if (!existing) {
        throw new Error('BATCH_NOT_FOUND');
      }
      if (existing.status === 'processing') {
        throw new Error('BATCH_ALREADY_PROCESSING');
      }
      const hasVerifiedInvoices = state.invoices.some(
        (inv) =>
          inv.batchId === batchId &&
          inv.clientId === params.client.id &&
          inv.humanVerified === true
      );
      if (hasVerifiedInvoices) {
        throw new Error('BATCH_HAS_VERIFIED_INVOICES');
      }
      existing.status = 'processing';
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
    const existingClientInvoices = dbSnapshot.invoices.filter(
      (inv) =>
        inv.clientId === params.client.id &&
        inv.category === params.category &&
        inv.financialYear === params.financialYear &&
        inv.batchId !== batchId
    );

    const runBatchProcessor = params.pdfProcessor || processPdfBatchWithGemini;
    const { pageCount, invoices, warnings } = await runBatchProcessor({
      pdfBuffer: params.pdfBuffer,
      batchId,
      clientId: params.client.id,
      clientName: params.client.name,
      clientGstin: params.client.gstin,
      category: params.category,
      financialYear: params.financialYear,
      returnPeriod: params.returnPeriod,
      existingClientInvoices,
    });

    const completedBatch = await updateDb((state) => {
      const b = state.batches.find((item) => item.id === batchId);
      if (b) {
        b.pageCount = pageCount;
        b.invoiceCount = invoices.length;
        b.status = 'completed';
        delete b.errorMessage;
        b.updatedAt = new Date().toISOString();
      }
      // Prevent duplicate invoice records on retry by replacing prior unverified invoices for this batchId,
      // while never deleting or overwriting human-verified invoices.
      state.invoices = state.invoices.filter(
        (i) => i.batchId !== batchId || i.humanVerified === true
      );
      state.invoices.push(...invoices);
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

    return { batch: completedBatch, invoices, warnings };
  } catch (err) {
    if (
      err instanceof Error &&
      (err.message === 'BATCH_NOT_FOUND' ||
        err.message === 'BATCH_ALREADY_PROCESSING' ||
        err.message === 'BATCH_HAS_VERIFIED_INVOICES')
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
        b.errorMessage = friendlyMsg;
        b.updatedAt = new Date().toISOString();
      }
      state.invoices = state.invoices.filter(
        (i) => i.batchId !== batchId || i.humanVerified === true
      );
    });
    throw err;
  }
}

app.post(
  '/api/clients/:clientId/batches/upload',
  requireAuth,
  uploadMemory.single('file'),
  async (req: AuthRequest, res) => {
    const clientId = assertClientAccess(req, res);
    if (!clientId) return;

    try {
      const file = req.file;
      if (!file) {
        res.status(400).json({ error: 'PDF file is required.' });
        return;
      }
      if (!file.originalname.toLowerCase().endsWith('.pdf') && file.mimetype !== 'application/pdf') {
        res.status(400).json({ error: 'Only PDF files are accepted.' });
        return;
      }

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

      const financialYear = String(req.body?.financialYear || client.defaultFinancialYear).trim();
      const returnPeriod = String(req.body?.returnPeriod || client.defaultReturnPeriod).trim();

      const result = await handlePdfBatchProcessing({
        client,
        userId: req.user!.id,
        category,
        financialYear,
        returnPeriod,
        originalFilename: file.originalname,
        pdfBuffer: file.buffer,
      });

      res.status(201).json(result);
    } catch (err) {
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

    const result = await handlePdfBatchProcessing({
      client,
      userId: req.user!.id,
      category,
      financialYear,
      returnPeriod,
      originalFilename: sampleFilename,
      pdfBuffer,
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
      if (hasVerifiedInvoices) {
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
      const result = await handlePdfBatchProcessing({
        existingBatchId: batch.id,
        client,
        userId: req.user!.id,
        category: batch.category,
        financialYear: batch.financialYear,
        returnPeriod: batch.returnPeriod,
        originalFilename: batch.originalFilename,
        pdfBuffer,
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
      const body = req.body as Partial<ExtractedInvoice>;

      const updated = await updateDb((state) => {
        const idx = state.invoices.findIndex((i) => i.id === invoiceId && i.clientId === clientId);
        if (idx === -1) return null;

        const existing = state.invoices[idx];
        const merged: ExtractedInvoice = {
          ...existing,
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
          aiInvoiceTotal: body.aiInvoiceTotal !== undefined ? String(body.aiInvoiceTotal) : existing.aiInvoiceTotal,
          items: Array.isArray(body.items) ? body.items : existing.items,
          humanVerified: body.humanVerified !== undefined ? Boolean(body.humanVerified) : existing.humanVerified,
          notes: body.notes !== undefined ? String(body.notes) : existing.notes,
          updatedAt: new Date().toISOString(),
        };

        if (merged.humanVerified) {
          merged.verifiedBy = req.user!.id;
          merged.verifiedAt = new Date().toISOString();
        }

        const tolerance = Number(state.settings.defaultRoundOffTolerance || 1.0);
        const recalculated = recalculateAndValidateInvoice(merged, { roundOffTolerance: tolerance });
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
      console.error('Update invoice error:', err);
      res.status(500).json({ error: 'Failed to update invoice.' });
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
          if (inv.reviewStatus === 'Error') return inv;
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
