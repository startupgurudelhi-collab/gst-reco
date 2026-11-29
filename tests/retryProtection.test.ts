import assert from 'node:assert/strict';
import fs from 'node:fs/promises';
import os from 'node:os';
import path from 'node:path';
import type { AddressInfo } from 'node:net';
import type {
  ClientRecord,
  DocumentBatch,
  ExtractedInvoice,
  UserRecord,
} from '../src/shared/types.ts';

function buildInvoice(overrides: Partial<ExtractedInvoice>): ExtractedInvoice {
  const now = '2026-11-29T10:00:00.000Z';
  return {
    id: 'inv-default',
    batchId: 'batch-default',
    clientId: 'client-retry-test',
    category: 'sales',
    financialYear: '2026-27',
    returnPeriod: '05/2026',
    pageStart: 1,
    pageEnd: 1,
    docType: 'Invoice',
    invoiceNumber: 'ASR-6678',
    normalizedInvoiceNo: 'ASR6678',
    invoiceDate: '2026-05-19',
    supplierName: 'ASR SHIPPING SERVICES',
    supplierGstin: '07DRCPS8617F2ZH',
    receiverName: 'GLASS DESIGNER',
    receiverGstin: '09AAIFG7368K2ZP',
    shipToName: 'GLASS DESIGNER',
    shipToGstin: '09AAIFG7368K2ZP',
    placeOfSupply: '09',
    taxTreatment: 'inter',
    reverseCharge: false,
    additionalCharges: '0.00',
    discountTotal: '0.00',
    roundOff: '0.24',
    aiTaxableTotal: '9882.00',
    aiCgstTotal: '0.00',
    aiSgstTotal: '0.00',
    aiIgstTotal: '1778.76',
    aiCessTotal: '0.00',
    aiInvoiceTotal: '11661.00',
    computedTaxableTotal: '9882.00',
    computedCgstTotal: '0.00',
    computedSgstTotal: '0.00',
    computedIgstTotal: '1778.76',
    computedCessTotal: '0.00',
    computedInvoiceTotal: '11661.00',
    items: [
      {
        id: 'item-1',
        slNo: 1,
        description: 'Agency Charges',
        hsnCode: '996712',
        quantity: '1',
        units: 'NOS',
        rate: '9882.00',
        discount: '0.00',
        taxableValue: '9882.00',
        gstRate: '18',
        cgstRate: '0',
        cgstAmount: '0.00',
        sgstRate: '0',
        sgstAmount: '0.00',
        igstRate: '18',
        igstAmount: '1778.76',
        cessAmount: '0.00',
        lineTotal: '11660.76',
      },
    ],
    validationIssues: [],
    reviewStatus: 'Needs Review',
    humanVerified: false,
    createdAt: now,
    updatedAt: now,
    ...overrides,
  };
}

async function runRetryProtectionTests() {
  const tmpRoot = await fs.mkdtemp(path.join(os.tmpdir(), 'legomark-retry-guard-'));
  const tmpDataDir = path.join(tmpRoot, 'data');
  const tmpStorageDir = path.join(tmpRoot, 'storage');

  process.env.DATA_DIR = tmpDataDir;
  process.env.STORAGE_DIR = tmpStorageDir;
  process.env.DISABLE_AUTO_START = '1';

  let httpServer: import('http').Server | null = null;

  try {
    const [{ app, handlePdfBatchProcessing }, storage, auth] = await Promise.all([
      import('../server.ts'),
      import('../src/server/storage.ts'),
      import('../src/server/auth.ts'),
    ]);

    const adminUser: UserRecord = {
      id: 'admin-retry-test',
      name: 'Test Admin',
      email: 'admin@test.local',
      role: 'admin',
      passwordHash: auth.hashPassword('TestPass#2026'),
      assignedClientIds: [],
      active: true,
      createdAt: '2026-11-29T10:00:00.000Z',
      updatedAt: '2026-11-29T10:00:00.000Z',
    };

    const client: ClientRecord = {
      id: 'client-retry-test',
      name: 'ASR SHIPPING',
      gstin: '07DRCPS8617F2ZH',
      stateCode: '07',
      defaultFinancialYear: '2026-27',
      defaultReturnPeriod: '05/2026',
      notes: '',
      createdBy: adminUser.id,
      createdAt: '2026-11-29T10:00:00.000Z',
      updatedAt: '2026-11-29T10:00:00.000Z',
    };

    // Preserve dummy PDF files in isolated tmp storage
    const clientUploadDir = path.join(storage.UPLOADS_DIR, client.id);
    await fs.mkdir(clientUploadDir, { recursive: true });
    const unverifiedRelPath = path.join(client.id, 'batch-unverified.pdf');
    const verifiedFailedRelPath = path.join(client.id, 'batch-verified-failed.pdf');
    const verifiedCompletedRelPath = path.join(client.id, 'batch-verified-completed.pdf');
    const dummyPdf = Buffer.from('%PDF-1.4\n%test\n');
    await fs.writeFile(path.join(storage.UPLOADS_DIR, unverifiedRelPath), dummyPdf);
    await fs.writeFile(path.join(storage.UPLOADS_DIR, verifiedFailedRelPath), dummyPdf);
    await fs.writeFile(path.join(storage.UPLOADS_DIR, verifiedCompletedRelPath), dummyPdf);

    const unverifiedBatch: DocumentBatch = {
      id: 'batch-unverified-failed',
      clientId: client.id,
      category: 'sales',
      financialYear: '2026-27',
      returnPeriod: '05/2026',
      originalFilename: 'sales_unverified.pdf',
      storedFilePath: unverifiedRelPath,
      fileSizeBytes: dummyPdf.length,
      pageCount: 1,
      status: 'failed',
      invoiceCount: 0,
      errorMessage: 'Transient HTTP 503',
      uploadedBy: adminUser.id,
      createdAt: '2026-11-29T10:00:00.000Z',
      updatedAt: '2026-11-29T10:00:00.000Z',
    };

    const verifiedFailedBatch: DocumentBatch = {
      id: 'batch-verified-failed',
      clientId: client.id,
      category: 'sales',
      financialYear: '2026-27',
      returnPeriod: '05/2026',
      originalFilename: 'sales_verified_failed.pdf',
      storedFilePath: verifiedFailedRelPath,
      fileSizeBytes: dummyPdf.length,
      pageCount: 2,
      status: 'failed',
      invoiceCount: 2,
      errorMessage: 'Manual status test',
      uploadedBy: adminUser.id,
      createdAt: '2026-11-29T10:00:00.000Z',
      updatedAt: '2026-11-29T10:00:00.000Z',
    };

    const verifiedCompletedBatch: DocumentBatch = {
      id: 'batch-verified-completed',
      clientId: client.id,
      category: 'sales',
      financialYear: '2026-27',
      returnPeriod: '05/2026',
      originalFilename: 'sales_verified_completed.pdf',
      storedFilePath: verifiedCompletedRelPath,
      fileSizeBytes: dummyPdf.length,
      pageCount: 1,
      status: 'completed',
      invoiceCount: 1,
      uploadedBy: adminUser.id,
      createdAt: '2026-11-29T10:00:00.000Z',
      updatedAt: '2026-11-29T10:00:00.000Z',
    };

    const staleUnverifiedInv = buildInvoice({
      id: 'inv-stale-unverified',
      batchId: unverifiedBatch.id,
      invoiceNumber: 'ASR-9999',
      normalizedInvoiceNo: 'ASR9999',
      humanVerified: false,
      reviewStatus: 'Needs Review',
    });

    const verifiedCorrectedInv = buildInvoice({
      id: 'inv-verified-corrected',
      batchId: verifiedFailedBatch.id,
      pageStart: 1,
      pageEnd: 1,
      invoiceNumber: 'ASR-6676',
      normalizedInvoiceNo: 'ASR6676',
      humanVerified: true,
      reviewStatus: 'Verified',
      verifiedBy: adminUser.id,
      verifiedAt: '2026-11-29T10:15:00.000Z',
      notes: 'Manually corrected ASR-6678 -> ASR-6676',
    });

    const unverifiedSiblingInv = buildInvoice({
      id: 'inv-unverified-sibling',
      batchId: verifiedFailedBatch.id,
      pageStart: 2,
      pageEnd: 2,
      invoiceNumber: 'ASR-6736',
      normalizedInvoiceNo: 'ASR6736',
      humanVerified: false,
      reviewStatus: 'Needs Review',
      notes: 'Draft sibling correction preserved',
    });

    const completedVerifiedInv = buildInvoice({
      id: 'inv-completed-verified',
      batchId: verifiedCompletedBatch.id,
      invoiceNumber: 'ASR-6664',
      normalizedInvoiceNo: 'ASR6664',
      humanVerified: true,
      reviewStatus: 'Verified',
      verifiedBy: adminUser.id,
      verifiedAt: '2026-11-29T10:20:00.000Z',
    });

    await storage.updateDb((state) => {
      state.users.push(adminUser);
      state.clients.push(client);
      state.batches.push(unverifiedBatch, verifiedFailedBatch, verifiedCompletedBatch);
      state.invoices.push(
        staleUnverifiedInv,
        verifiedCorrectedInv,
        unverifiedSiblingInv,
        completedVerifiedInv
      );
    });

    let processorCalls = 0;
    app.locals.pdfProcessor = async ({ batchId }: { batchId: string }) => {
      processorCalls++;
      return {
        pageCount: 1,
        warnings: [],
        invoices: [
          buildInvoice({
            id: 'inv-reextracted-fresh',
            batchId,
            invoiceNumber: 'ASR-6618',
            normalizedInvoiceNo: 'ASR6618',
            humanVerified: false,
            reviewStatus: 'Needs Review',
          }),
        ],
      };
    };

    httpServer = app.listen(0, '127.0.0.1');
    await new Promise<void>((resolve) => httpServer!.once('listening', resolve));
    const port = (httpServer.address() as AddressInfo).port;
    const baseUrl = `http://127.0.0.1:${port}`;
    const { token } = auth.createSessionToken(adminUser.id);

    // 1. Retry an unverified failed batch: allowed
    const unverifiedRes = await fetch(
      `${baseUrl}/api/clients/${client.id}/batches/${unverifiedBatch.id}/retry`,
      {
        method: 'POST',
        headers: { Authorization: `Bearer ${token}` },
      }
    );
    assert.equal(unverifiedRes.status, 200, 'Retrying an unverified failed batch must succeed');
    const unverifiedJson = (await unverifiedRes.json()) as {
      batch: DocumentBatch;
      invoices: ExtractedInvoice[];
    };
    assert.equal(processorCalls, 1);
    assert.equal(unverifiedJson.batch.status, 'completed');
    assert.equal(unverifiedJson.invoices.length, 1);
    assert.equal(unverifiedJson.invoices[0].id, 'inv-reextracted-fresh');

    const afterUnverifiedDb = JSON.parse(
      await fs.readFile(storage.DB_FILE_PATH, 'utf8')
    ) as { invoices: ExtractedInvoice[]; batches: DocumentBatch[] };
    assert.ok(
      !afterUnverifiedDb.invoices.some((i) => i.id === staleUnverifiedInv.id),
      'Stale unverified invoice should be replaced on retry'
    );
    assert.equal(
      afterUnverifiedDb.invoices.filter((i) => i.batchId === unverifiedBatch.id).length,
      1,
      'Retry must not leave duplicate invoices for unverified batch'
    );

    // 2. Retry a failed batch containing verified invoices: blocked with HTTP 409
    const processorCallsBeforeBlocked = processorCalls;
    const blockedFailedRes = await fetch(
      `${baseUrl}/api/clients/${client.id}/batches/${verifiedFailedBatch.id}/retry`,
      {
        method: 'POST',
        headers: { Authorization: `Bearer ${token}` },
      }
    );
    assert.equal(
      blockedFailedRes.status,
      409,
      'Retrying a failed batch containing a verified invoice must return HTTP 409'
    );
    const blockedFailedJson = (await blockedFailedRes.json()) as { error: string };
    assert.match(blockedFailedJson.error, /verified/i);
    assert.equal(
      processorCalls,
      processorCallsBeforeBlocked,
      'PDF processor must not be invoked when retry is blocked'
    );

    // Also confirm retrying a completed batch containing a verified invoice is blocked with HTTP 409
    const blockedCompletedRes = await fetch(
      `${baseUrl}/api/clients/${client.id}/batches/${verifiedCompletedBatch.id}/retry`,
      {
        method: 'POST',
        headers: { Authorization: `Bearer ${token}` },
      }
    );
    assert.equal(blockedCompletedRes.status, 409);
    const blockedCompletedJson = (await blockedCompletedRes.json()) as { error: string };
    assert.match(blockedCompletedJson.error, /verified/i);
    assert.equal(processorCalls, processorCallsBeforeBlocked);

    // Also test direct shared helper guard (concurrency / backend workflow layer)
    await assert.rejects(
      () =>
        handlePdfBatchProcessing({
          existingBatchId: verifiedFailedBatch.id,
          client,
          userId: adminUser.id,
          category: verifiedFailedBatch.category,
          financialYear: verifiedFailedBatch.financialYear,
          returnPeriod: verifiedFailedBatch.returnPeriod,
          originalFilename: verifiedFailedBatch.originalFilename,
          pdfBuffer: dummyPdf,
          pdfProcessor: app.locals.pdfProcessor,
        }),
      /BATCH_HAS_VERIFIED_INVOICES/
    );
    assert.equal(processorCalls, processorCallsBeforeBlocked);

    // 3. Existing invoice records & batch remain completely unchanged after blocked retries
    const persistedAfterBlocked = JSON.parse(
      await fs.readFile(storage.DB_FILE_PATH, 'utf8')
    ) as { invoices: ExtractedInvoice[]; batches: DocumentBatch[] };

    const persistedVerified = persistedAfterBlocked.invoices.find(
      (i) => i.id === verifiedCorrectedInv.id
    );
    assert.deepEqual(
      persistedVerified,
      verifiedCorrectedInv,
      'Verified & manually corrected invoice must remain completely unchanged'
    );

    const persistedSibling = persistedAfterBlocked.invoices.find(
      (i) => i.id === unverifiedSiblingInv.id
    );
    assert.deepEqual(
      persistedSibling,
      unverifiedSiblingInv,
      'Sibling invoice in blocked batch must remain completely unchanged'
    );

    const persistedCompleted = persistedAfterBlocked.invoices.find(
      (i) => i.id === completedVerifiedInv.id
    );
    assert.deepEqual(
      persistedCompleted,
      completedVerifiedInv,
      'Completed verified invoice must remain completely unchanged'
    );

    const persistedBatch = persistedAfterBlocked.batches.find(
      (b) => b.id === verifiedFailedBatch.id
    );
    assert.deepEqual(
      persistedBatch,
      verifiedFailedBatch,
      'Blocked batch metadata/status must remain unchanged'
    );

    console.log('8. Retry protection HTTP & workflow tests PASSED!');
  } finally {
    if (httpServer) {
      await new Promise<void>((resolve) => httpServer!.close(() => resolve()));
    }
    await fs.rm(tmpRoot, { recursive: true, force: true });
  }
}

runRetryProtectionTests().catch((err) => {
  console.error('Retry protection test failed:', err);
  process.exit(1);
});
