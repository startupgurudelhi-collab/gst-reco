import assert from 'node:assert/strict';
import fs from 'node:fs/promises';
import os from 'node:os';
import path from 'node:path';
import type { AddressInfo } from 'node:net';
import type {
  BulkInvoiceDeletePreviewResponse,
  BulkInvoiceDeleteResult,
  BusyExportRecord,
  ClientRecord,
  DocumentBatch,
  ExtractedInvoice,
  Gstr1ExportRecord,
  ReconciliationRun,
  UserRecord,
} from '../src/shared/types.ts';

function buildInvoice(overrides: Partial<ExtractedInvoice>): ExtractedInvoice {
  const now = '2026-12-01T08:00:00.000Z';
  const invoiceNumber = overrides.invoiceNumber || 'ASR-1001';
  return {
    id: overrides.id || 'inv-default',
    batchId: overrides.batchId || 'batch-s1',
    clientId: overrides.clientId || 'client-a',
    category: overrides.category || 'sales',
    financialYear: overrides.financialYear || '2026-27',
    returnPeriod: overrides.returnPeriod || '05/2026',
    pageStart: 1,
    pageEnd: 1,
    docType: 'Invoice',
    invoiceNumber,
    normalizedInvoiceNo: invoiceNumber.replace(/[^A-Z0-9]/gi, '').toUpperCase(),
    invoiceDate: '2026-05-15',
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
    roundOff: '0.00',
    aiTaxableTotal: '1000.00',
    aiCgstTotal: '0.00',
    aiSgstTotal: '0.00',
    aiIgstTotal: '180.00',
    aiCessTotal: '0.00',
    aiInvoiceTotal: '1180.00',
    computedTaxableTotal: '1000.00',
    computedCgstTotal: '0.00',
    computedSgstTotal: '0.00',
    computedIgstTotal: '180.00',
    computedCessTotal: '0.00',
    computedInvoiceTotal: '1180.00',
    items: [
      {
        id: `item-${overrides.id || 'default'}`,
        slNo: 1,
        description: 'Agency Charges',
        hsnCode: '996712',
        quantity: '1',
        units: 'NOS',
        rate: '1000.00',
        discount: '0.00',
        taxableValue: '1000.00',
        gstRate: '18',
        cgstRate: '0',
        cgstAmount: '0.00',
        sgstRate: '0',
        sgstAmount: '0.00',
        igstRate: '18',
        igstAmount: '180.00',
        cessAmount: '0.00',
        lineTotal: '1180.00',
      },
    ],
    validationIssues: [],
    reviewStatus: 'Verified',
    humanVerified: true,
    createdAt: now,
    updatedAt: now,
    ...overrides,
  };
}

function filterInvoicesLikeUi(
  invoices: ExtractedInvoice[],
  opts: { selectedBatchId: string; statusFilter: string; searchTerm: string }
): ExtractedInvoice[] {
  return invoices.filter((inv) => {
    if (opts.selectedBatchId !== 'all' && inv.batchId !== opts.selectedBatchId) return false;
    if (opts.statusFilter !== 'all' && inv.reviewStatus !== opts.statusFilter) return false;
    if (opts.searchTerm.trim()) {
      const q = opts.searchTerm.toLowerCase();
      const hit =
        inv.invoiceNumber.toLowerCase().includes(q) ||
        inv.supplierName.toLowerCase().includes(q) ||
        inv.receiverName.toLowerCase().includes(q) ||
        inv.supplierGstin.toLowerCase().includes(q) ||
        inv.receiverGstin.toLowerCase().includes(q);
      if (!hit) return false;
    }
    return true;
  });
}

async function runBulkInvoiceDeleteTests() {
  const tmpRoot = await fs.mkdtemp(path.join(os.tmpdir(), 'legomark-bulk-delete-'));
  const tmpDataDir = path.join(tmpRoot, 'data');
  const tmpStorageDir = path.join(tmpRoot, 'storage');

  process.env.DATA_DIR = tmpDataDir;
  process.env.STORAGE_DIR = tmpStorageDir;
  process.env.DISABLE_AUTO_START = '1';

  let httpServer: import('http').Server | null = null;

  try {
    const [{ app }, storage, auth, bulkMod] = await Promise.all([
      import('../server.ts'),
      import('../src/server/storage.ts'),
      import('../src/server/auth.ts'),
      import('../src/server/invoiceBulkDelete.ts'),
    ]);

    bulkMod.clearBulkDeleteRuntimeStateForTests();

    const now = '2026-12-01T08:00:00.000Z';
    const adminUser: UserRecord = {
      id: 'admin-bd-1',
      name: 'Super Admin',
      email: 'admin@bulkdelete.test',
      role: 'admin',
      passwordHash: auth.hashPassword('AdminPass#2026'),
      assignedClientIds: [],
      active: true,
      createdAt: now,
      updatedAt: now,
    };
    const staffUser: UserRecord = {
      id: 'staff-bd-1',
      name: 'Staff User',
      email: 'staff@bulkdelete.test',
      role: 'staff',
      passwordHash: auth.hashPassword('StaffPass#2026'),
      assignedClientIds: ['client-a'],
      active: true,
      createdAt: now,
      updatedAt: now,
    };

    const clientA: ClientRecord = {
      id: 'client-a',
      name: 'ASR SHIPPING SERVICES',
      gstin: '07DRCPS8617F2ZH',
      stateCode: '07',
      defaultFinancialYear: '2026-27',
      defaultReturnPeriod: '05/2026',
      notes: '',
      createdBy: adminUser.id,
      createdAt: now,
      updatedAt: now,
    };
    const clientB: ClientRecord = {
      id: 'client-b',
      name: 'OTHER PROTECTED CLIENT',
      gstin: '27AABCU9603R1ZM',
      stateCode: '27',
      defaultFinancialYear: '2026-27',
      defaultReturnPeriod: '05/2026',
      notes: '',
      createdBy: adminUser.id,
      createdAt: now,
      updatedAt: now,
    };

    // Create actual PDF, BUSY export, GSTR-1 export, and IMS reconciliation files on disk
    storage.ensureDirectoriesSync();
    const uploadDirA = path.join(storage.UPLOADS_DIR, clientA.id);
    const uploadDirB = path.join(storage.UPLOADS_DIR, clientB.id);
    await fs.mkdir(uploadDirA, { recursive: true });
    await fs.mkdir(uploadDirB, { recursive: true });

    const pdfContentS1 = Buffer.from('%PDF-1.4\n%SALES-BATCH-1-ORIGINAL-BYTES\n%%EOF\n');
    const pdfContentS2 = Buffer.from('%PDF-1.4\n%SALES-BATCH-2-ORIGINAL-BYTES\n%%EOF\n');
    const pdfContentP1 = Buffer.from('%PDF-1.4\n%PURCHASE-BATCH-1-ORIGINAL-BYTES\n%%EOF\n');
    const pdfContentB1 = Buffer.from('%PDF-1.4\n%CLIENT-B-PROTECTED-PDF\n%%EOF\n');

    const relPdfS1 = path.join(clientA.id, 'sales-batch-1.pdf');
    const relPdfS2 = path.join(clientA.id, 'sales-batch-2.pdf');
    const relPdfP1 = path.join(clientA.id, 'purchase-batch-1.pdf');
    const relPdfB1 = path.join(clientB.id, 'client-b-sales.pdf');

    await fs.writeFile(path.join(storage.UPLOADS_DIR, relPdfS1), pdfContentS1);
    await fs.writeFile(path.join(storage.UPLOADS_DIR, relPdfS2), pdfContentS2);
    await fs.writeFile(path.join(storage.UPLOADS_DIR, relPdfP1), pdfContentP1);
    await fs.writeFile(path.join(storage.UPLOADS_DIR, relPdfB1), pdfContentB1);

    const busyBytes = Buffer.from('BUSY-EXPORT-ARCHIVE-BYTES-001');
    const busyRelPath = path.join(clientA.id, 'BUSY_SALES_05_2026.xlsx');
    await fs.mkdir(path.join(storage.EXPORTS_DIR, clientA.id), { recursive: true });
    await fs.writeFile(path.join(storage.EXPORTS_DIR, busyRelPath), busyBytes);

    const gstr1Bytes = Buffer.from('GSTR1-EXPORT-ARCHIVE-BYTES-001');
    const gstr1RelPath = path.join(clientA.id, 'GSTR1_05_2026_V2.0.xlsx');
    await fs.writeFile(path.join(storage.EXPORTS_DIR, gstr1RelPath), gstr1Bytes);

    const imsReportBytes = Buffer.from('IMS-RECON-ARCHIVE-BYTES-001');
    const imsRelPath = path.join(clientA.id, 'IMS_RECON_05_2026.xlsx');
    await fs.writeFile(path.join(storage.EXPORTS_DIR, imsRelPath), imsReportBytes);

    const batches: DocumentBatch[] = [
      {
        id: 'batch-s1',
        clientId: clientA.id,
        category: 'sales',
        financialYear: '2026-27',
        returnPeriod: '05/2026',
        originalFilename: 'May_Sales_Batch_1.pdf',
        storedFilePath: relPdfS1,
        fileSizeBytes: pdfContentS1.length,
        pageCount: 6,
        status: 'completed',
        invoiceCount: 6,
        uploadedBy: adminUser.id,
        createdAt: now,
        updatedAt: now,
      },
      {
        id: 'batch-s2',
        clientId: clientA.id,
        category: 'sales',
        financialYear: '2026-27',
        returnPeriod: '05/2026',
        originalFilename: 'May_Sales_Batch_2.pdf',
        storedFilePath: relPdfS2,
        fileSizeBytes: pdfContentS2.length,
        pageCount: 4,
        status: 'completed',
        invoiceCount: 4,
        uploadedBy: adminUser.id,
        createdAt: now,
        updatedAt: now,
      },
      {
        id: 'batch-p1',
        clientId: clientA.id,
        category: 'purchase',
        financialYear: '2026-27',
        returnPeriod: '05/2026',
        originalFilename: 'May_Purchase_Batch_1.pdf',
        storedFilePath: relPdfP1,
        fileSizeBytes: pdfContentP1.length,
        pageCount: 3,
        status: 'completed',
        invoiceCount: 3,
        uploadedBy: adminUser.id,
        createdAt: now,
        updatedAt: now,
      },
      {
        id: 'batch-b1',
        clientId: clientB.id,
        category: 'sales',
        financialYear: '2026-27',
        returnPeriod: '05/2026',
        originalFilename: 'ClientB_Sales.pdf',
        storedFilePath: relPdfB1,
        fileSizeBytes: pdfContentB1.length,
        pageCount: 2,
        status: 'completed',
        invoiceCount: 2,
        uploadedBy: adminUser.id,
        createdAt: now,
        updatedAt: now,
      },
    ];

    const invoices: ExtractedInvoice[] = [
      // Client A Sales Batch 1 (6 invoices across all 4 statuses + a duplicate pair)
      buildInvoice({
        id: 'inv-s1-v1',
        batchId: 'batch-s1',
        invoiceNumber: 'ASR-1001',
        receiverName: 'ALPHA TRADERS',
        reviewStatus: 'Verified',
        humanVerified: true,
      }),
      buildInvoice({
        id: 'inv-s1-v2',
        batchId: 'batch-s1',
        invoiceNumber: 'ASR-1002',
        receiverName: 'BETA LOGISTICS',
        reviewStatus: 'Verified',
        humanVerified: true,
      }),
      buildInvoice({
        id: 'inv-s1-nr1',
        batchId: 'batch-s1',
        invoiceNumber: 'ASR-1003',
        receiverName: 'GAMMA EXPORTS',
        reviewStatus: 'Needs Review',
        humanVerified: false,
      }),
      buildInvoice({
        id: 'inv-s1-oh1',
        batchId: 'batch-s1',
        invoiceNumber: 'ASR-1004',
        receiverName: 'ALPHA TRADERS',
        reviewStatus: 'On Hold',
        humanVerified: false,
      }),
      buildInvoice({
        id: 'inv-s1-err1',
        batchId: 'batch-s1',
        invoiceNumber: 'ASR-1005',
        receiverName: 'DELTA MARINE',
        reviewStatus: 'Error',
        humanVerified: false,
      }),
      buildInvoice({
        id: 'inv-s1-dup2',
        batchId: 'batch-s1',
        invoiceNumber: 'ASR-1001', // duplicate of inv-s1-v1
        receiverName: 'ALPHA TRADERS',
        reviewStatus: 'Needs Review',
        humanVerified: false,
        validationIssues: [
          {
            code: 'DUPLICATE_INVOICE',
            severity: 'warning',
            message: 'Duplicate invoice number detected',
          },
        ],
      }),

      // Client A Sales Batch 2 (4 invoices: 2 Verified, 1 Needs Review, 1 Error)
      buildInvoice({
        id: 'inv-s2-v1',
        batchId: 'batch-s2',
        invoiceNumber: 'ASR-2001',
        receiverName: 'OMEGA CARGO',
        reviewStatus: 'Verified',
        humanVerified: true,
      }),
      buildInvoice({
        id: 'inv-s2-v2',
        batchId: 'batch-s2',
        invoiceNumber: 'ASR-2002',
        receiverName: 'SIGMA SHIPPING',
        reviewStatus: 'Verified',
        humanVerified: true,
      }),
      buildInvoice({
        id: 'inv-s2-nr1',
        batchId: 'batch-s2',
        invoiceNumber: 'ASR-2003',
        receiverName: 'OMEGA CARGO',
        reviewStatus: 'Needs Review',
        humanVerified: false,
      }),
      buildInvoice({
        id: 'inv-s2-err1',
        batchId: 'batch-s2',
        invoiceNumber: 'ASR-2004',
        receiverName: 'KAPPA FREIGHT',
        reviewStatus: 'Error',
        humanVerified: false,
      }),

      // Client A Purchase Batch 1 (3 invoices: 2 Verified, 1 Needs Review)
      buildInvoice({
        id: 'inv-p1-v1',
        batchId: 'batch-p1',
        category: 'purchase',
        invoiceNumber: 'SUP-9001',
        supplierName: 'PORT TERMINAL LTD',
        supplierGstin: '24AAACP1234A1Z5',
        receiverName: 'ASR SHIPPING SERVICES',
        receiverGstin: '07DRCPS8617F2ZH',
        reviewStatus: 'Verified',
        humanVerified: true,
      }),
      buildInvoice({
        id: 'inv-p1-v2',
        batchId: 'batch-p1',
        category: 'purchase',
        invoiceNumber: 'SUP-9002',
        supplierName: 'CONTAINER YARD PVT LTD',
        supplierGstin: '27AAACC9876B1Z2',
        receiverName: 'ASR SHIPPING SERVICES',
        receiverGstin: '07DRCPS8617F2ZH',
        reviewStatus: 'Verified',
        humanVerified: true,
      }),
      buildInvoice({
        id: 'inv-p1-nr1',
        batchId: 'batch-p1',
        category: 'purchase',
        invoiceNumber: 'SUP-9003',
        supplierName: 'PORT TERMINAL LTD',
        supplierGstin: '24AAACP1234A1Z5',
        receiverName: 'ASR SHIPPING SERVICES',
        receiverGstin: '07DRCPS8617F2ZH',
        reviewStatus: 'Needs Review',
        humanVerified: false,
      }),

      // Client B Protected Sales Batch (2 invoices — MUST NEVER BE TOUCHED!)
      buildInvoice({
        id: 'inv-clientb-1',
        batchId: 'batch-b1',
        clientId: clientB.id,
        invoiceNumber: 'CLB-001',
        receiverName: 'PROTECTED BUYER',
        reviewStatus: 'Verified',
        humanVerified: true,
      }),
      buildInvoice({
        id: 'inv-clientb-2',
        batchId: 'batch-b1',
        clientId: clientB.id,
        invoiceNumber: 'CLB-002',
        receiverName: 'PROTECTED BUYER 2',
        reviewStatus: 'Needs Review',
        humanVerified: false,
      }),
    ];

    const busyExport: BusyExportRecord = {
      id: 'busy-exp-1',
      clientId: clientA.id,
      category: 'sales',
      financialYear: '2026-27',
      returnPeriod: '05/2026',
      filename: 'BUSY_SALES_05_2026.xlsx',
      storedFilePath: busyRelPath,
      invoiceCount: 4,
      rowCount: 4,
      generatedBy: adminUser.id,
      createdAt: now,
    };

    const gstr1Export: Gstr1ExportRecord = {
      id: 'gstr1-exp-1',
      clientId: clientA.id,
      financialYear: '2026-27',
      returnPeriod: '05/2026',
      templateId: 'tpl-v20',
      templateVersion: 'V2.0',
      filename: 'GSTR1_05_2026_V2.0.xlsx',
      storedFilePath: gstr1RelPath,
      summary: {
        totalSourceInvoices: 4,
        totalSourceNotes: 0,
        includedInvoices: 4,
        excludedInvoices: 0,
        includedNotes: 0,
        excludedNotes: 0,
        sheetRowCounts: { b2b: 4, b2cl: 0, b2cs: 0, cdnr: 0, cdnur: 0, hsn: 1, docs: 1 },
        totalTaxableValue: '4000.00',
        totalInvoiceValue: '4720.00',
        totalIgst: '720.00',
        totalCgst: '0.00',
        totalSgst: '0.00',
        totalCess: '0.00',
        blockingErrors: [],
        warnings: [],
        canExport: true,
      },
      generatedBy: adminUser.id,
      createdAt: now,
    };

    const reconRun: ReconciliationRun = {
      id: 'recon-run-1',
      clientId: clientA.id,
      financialYear: '2026-27',
      returnPeriod: '05/2026',
      booksFilename: 'books.xlsx',
      booksStoredPath: imsRelPath,
      imsFilename: 'ims.xlsx',
      imsStoredPath: imsRelPath,
      reportFilename: 'IMS_RECON_05_2026.xlsx',
      reportStoredPath: imsRelPath,
      summary: {
        totalBooks: 2,
        totalIms: 2,
        exactMatch: 2,
        missingInIms: 0,
        missingInBooks: 0,
        valueMismatch: 0,
        gstMismatch: 0,
        dateMismatch: 0,
        duplicate: 0,
        possibleMatch: 0,
      },
      rows: [
        {
          id: 'row-1',
          status: 'Exact Match',
          matchScore: 100,
          reason: 'Matched',
          supplierGstin: '24AAACP1234A1Z5',
          supplierName: 'PORT TERMINAL LTD',
          invoiceNumber: 'SUP-9001',
          diffTaxable: '0.00',
          diffCgst: '0.00',
          diffSgst: '0.00',
          diffIgst: '0.00',
          diffCess: '0.00',
          diffInvoiceValue: '0.00',
        },
      ],
      createdBy: adminUser.id,
      createdAt: now,
    };

    await storage.updateDb((state) => {
      state.users = [adminUser, staffUser];
      state.clients = [clientA, clientB];
      state.batches = batches;
      state.invoices = invoices;
      state.exports = [busyExport];
      state.gstr1Exports = [gstr1Export];
      state.reconciliations = [reconRun];
    });

    const adminToken = auth.createSessionToken(adminUser.id).token;
    const staffToken = auth.createSessionToken(staffUser.id).token;

    httpServer = await new Promise<import('http').Server>((resolve) => {
      const s = app.listen(0, '127.0.0.1', () => resolve(s));
    });
    const port = (httpServer.address() as AddressInfo).port;
    const baseUrl = `http://127.0.0.1:${port}`;

    async function apiJson<T>(
      method: string,
      urlPath: string,
      token: string,
      body?: unknown
    ): Promise<{ status: number; data: T }> {
      const res = await fetch(`${baseUrl}${urlPath}`, {
        method,
        headers: {
          Authorization: `Bearer ${token}`,
          'Content-Type': 'application/json',
        },
        body: body !== undefined ? JSON.stringify(body) : undefined,
      });
      const data = (await res.json()) as T;
      return { status: res.status, data };
    }

    // -----------------------------------------------------------------------
    // TEST 1: Bulk selected deletion across mixed statuses + partial failure + cross-client isolation + idempotency
    // -----------------------------------------------------------------------
    {
      // Preview with mixed statuses + 1 non-existent + 1 cross-client invoice ID
      const previewRes = await apiJson<BulkInvoiceDeletePreviewResponse>(
        'POST',
        `/api/clients/${clientA.id}/invoices/bulk-delete/preview`,
        staffToken,
        {
          mode: 'selected_ids',
          category: 'sales',
          invoiceIds: [
            'inv-s1-v1', // Verified
            'inv-s1-oh1', // On Hold
            'inv-s1-err1', // Error
            'inv-non-existent', // Invalid
            'inv-clientb-1', // Cross-client (MUST NOT DELETE!)
          ],
        }
      );
      assert.equal(previewRes.status, 200);
      assert.equal(previewRes.data.affectedInvoiceCount, 3);
      assert.equal(previewRes.data.affectedBatchCount, 1);
      assert.equal(previewRes.data.statusBreakdown.Verified, 1);
      assert.equal(previewRes.data.statusBreakdown['On Hold'], 1);
      assert.equal(previewRes.data.statusBreakdown.Error, 1);
      assert.equal(previewRes.data.failures.length, 2);
      // Dependency warnings for BUSY + GSTR-1 sales exports in 05/2026
      assert.ok(previewRes.data.dependencyWarnings.some((w) => w.type === 'busy_export'));
      assert.ok(previewRes.data.dependencyWarnings.some((w) => w.type === 'gstr1_export'));

      const reqId = 'req-selected-mixed-1';
      const delRes = await apiJson<BulkInvoiceDeleteResult>(
        'POST',
        `/api/clients/${clientA.id}/invoices/bulk-delete`,
        staffToken,
        {
          mode: 'selected_ids',
          category: 'sales',
          invoiceIds: [
            'inv-s1-v1',
            'inv-s1-oh1',
            'inv-s1-err1',
            'inv-non-existent',
            'inv-clientb-1',
          ],
          requestId: reqId,
        }
      );
      assert.equal(delRes.status, 200);
      assert.equal(delRes.data.deletedCount, 3);
      assert.equal(delRes.data.failedCount, 2);
      assert.deepEqual(delRes.data.deletedInvoiceIds.sort(), [
        'inv-s1-err1',
        'inv-s1-oh1',
        'inv-s1-v1',
      ]);
      assert.equal(delRes.data.updatedBatches[0].id, 'batch-s1');
      assert.equal(delRes.data.updatedBatches[0].invoiceCount, 3);

      // Verify idempotent replay returns cached summary without failing
      const replayRes = await apiJson<BulkInvoiceDeleteResult>(
        'POST',
        `/api/clients/${clientA.id}/invoices/bulk-delete`,
        staffToken,
        {
          mode: 'selected_ids',
          category: 'sales',
          invoiceIds: ['inv-s1-v1', 'inv-s1-oh1', 'inv-s1-err1'],
          requestId: reqId,
        }
      );
      assert.equal(replayRes.status, 200);
      assert.equal(replayRes.data.idempotentReplay, true);
      assert.equal(replayRes.data.deletedCount, 3);

      // Verify duplicate warning cleared on surviving ASR-1001 (`inv-s1-dup2`) and Client B untouched
      const dbAfter = await storage.readDb();
      const survivingDup = dbAfter.invoices.find((i) => i.id === 'inv-s1-dup2');
      assert.ok(survivingDup, 'Surviving invoice inv-s1-dup2 should remain');
      assert.equal(
        survivingDup!.validationIssues.some((v) => v.code === 'DUPLICATE_INVOICE'),
        false,
        'Duplicate flag should be recalculated and cleared when twin invoice is deleted'
      );
      assert.ok(
        dbAfter.invoices.some((i) => i.id === 'inv-clientb-1' && i.clientId === clientB.id),
        'Cross-client invoice must remain 100% untouched'
      );
    }

    // -----------------------------------------------------------------------
    // TEST 2: Select All respecting active search, batch, and status filters
    // -----------------------------------------------------------------------
    {
      const dbBefore = await storage.readDb();
      const salesInvoices = dbBefore.invoices.filter(
        (i) => i.clientId === clientA.id && i.category === 'sales'
      );
      // Filter: batch-s1 + status 'Needs Review' + search 'GAMMA' -> should match ONLY inv-s1-nr1
      const visibleFiltered = filterInvoicesLikeUi(salesInvoices, {
        selectedBatchId: 'batch-s1',
        statusFilter: 'Needs Review',
        searchTerm: 'gamma',
      });
      assert.deepEqual(
        visibleFiltered.map((i) => i.id),
        ['inv-s1-nr1']
      );

      const delFilteredRes = await apiJson<BulkInvoiceDeleteResult>(
        'POST',
        `/api/clients/${clientA.id}/invoices/bulk-delete`,
        staffToken,
        {
          mode: 'selected_ids',
          category: 'sales',
          invoiceIds: visibleFiltered.map((i) => i.id),
        }
      );
      assert.equal(delFilteredRes.status, 200);
      assert.equal(delFilteredRes.data.deletedCount, 1);

      const dbAfter = await storage.readDb();
      assert.equal(
        dbAfter.invoices.some((i) => i.id === 'inv-s1-nr1'),
        false
      );
      // Other Needs Review row in same batch (`inv-s1-dup2`, ALPHA TRADERS) must survive!
      assert.equal(
        dbAfter.invoices.some((i) => i.id === 'inv-s1-dup2'),
        true
      );
      assert.equal(dbAfter.batches.find((b) => b.id === 'batch-s1')?.invoiceCount, 2);
    }

    // -----------------------------------------------------------------------
    // TEST 3: Delete all Verified invoices in ONE batch (batch_verified)
    // -----------------------------------------------------------------------
    {
      // Batch s1 currently has: inv-s1-v2 (Verified) and inv-s1-dup2 (Needs Review)
      const res = await apiJson<BulkInvoiceDeleteResult>(
        'POST',
        `/api/clients/${clientA.id}/invoices/bulk-delete`,
        staffToken,
        {
          mode: 'batch_verified',
          category: 'sales',
          batchId: 'batch-s1',
        }
      );
      assert.equal(res.status, 200);
      assert.equal(res.data.deletedCount, 1);
      assert.deepEqual(res.data.deletedInvoiceIds, ['inv-s1-v2']);
      assert.equal(res.data.updatedBatches[0].invoiceCount, 1);

      const dbAfter = await storage.readDb();
      assert.equal(
        dbAfter.invoices.some((i) => i.id === 'inv-s1-dup2'),
        true,
        'Non-verified invoice in batch-s1 must remain intact'
      );
      // Batch s2 Verified invoices must remain untouched
      assert.equal(
        dbAfter.invoices.filter((i) => i.batchId === 'batch-s2' && i.reviewStatus === 'Verified')
          .length,
        2
      );
    }

    // -----------------------------------------------------------------------
    // TEST 4: Delete processed (Verified) invoices across MULTIPLE selected batches (batches_verified)
    //         including partial failure for cross-client batchId
    // -----------------------------------------------------------------------
    {
      // Re-mark inv-s1-dup2 as Verified so both batch-s1 and batch-s2 have Verified invoices
      await storage.updateDb((state) => {
        const inv = state.invoices.find((i) => i.id === 'inv-s1-dup2');
        if (inv) {
          inv.reviewStatus = 'Verified';
          inv.humanVerified = true;
        }
      });

      const res = await apiJson<BulkInvoiceDeleteResult>(
        'POST',
        `/api/clients/${clientA.id}/invoices/bulk-delete`,
        staffToken,
        {
          mode: 'batches_verified',
          category: 'sales',
          batchIds: ['batch-s1', 'batch-s2', 'batch-b1'], // batch-b1 belongs to client B!
        }
      );
      assert.equal(res.status, 200);
      assert.equal(res.data.deletedCount, 3); // inv-s1-dup2 + inv-s2-v1 + inv-s2-v2
      assert.equal(res.data.failedCount, 1); // batch-b1 rejected cleanly
      assert.equal(res.data.failures[0].batchId, 'batch-b1');

      const dbAfter = await storage.readDb();
      assert.equal(dbAfter.batches.find((b) => b.id === 'batch-s1')?.invoiceCount, 0);
      assert.equal(dbAfter.batches.find((b) => b.id === 'batch-s2')?.invoiceCount, 2); // nr1 + err1 left
      assert.equal(
        dbAfter.invoices.filter((i) => i.clientId === clientB.id).length,
        2,
        'Client B invoices must remain completely untouched'
      );
    }

    // -----------------------------------------------------------------------
    // TEST 5: Delete ALL invoices in a selected batch (batch_all) + PDF & batch metadata preservation
    // -----------------------------------------------------------------------
    {
      const res = await apiJson<BulkInvoiceDeleteResult>(
        'POST',
        `/api/clients/${clientA.id}/invoices/bulk-delete`,
        staffToken,
        {
          mode: 'batch_all',
          category: 'sales',
          batchId: 'batch-s2',
        }
      );
      assert.equal(res.status, 200);
      assert.equal(res.data.deletedCount, 2); // inv-s2-nr1 + inv-s2-err1
      assert.equal(res.data.preservedResources.originalPdfsPreserved, true);
      assert.equal(res.data.preservedResources.batchMetadataPreserved, true);

      const dbAfter = await storage.readDb();
      const batchS2 = dbAfter.batches.find((b) => b.id === 'batch-s2');
      assert.ok(batchS2, 'Batch metadata must be preserved after clearing batch invoices');
      assert.equal(batchS2!.invoiceCount, 0);
      assert.equal(batchS2!.originalFilename, 'May_Sales_Batch_2.pdf');
      assert.equal(batchS2!.storedFilePath, relPdfS2);

      // Verify original PDF file on disk AND downloadable via API
      const pdfOnDisk = await fs.readFile(path.join(storage.UPLOADS_DIR, relPdfS2));
      assert.deepEqual(pdfOnDisk, pdfContentS2);

      const pdfHttpRes = await fetch(
        `${baseUrl}/api/clients/${clientA.id}/batches/batch-s2/pdf`,
        { headers: { Authorization: `Bearer ${staffToken}` } }
      );
      assert.equal(pdfHttpRes.status, 200);
      const pdfHttpBuf = Buffer.from(await pdfHttpRes.arrayBuffer());
      assert.deepEqual(pdfHttpBuf, pdfContentS2);
    }

    // -----------------------------------------------------------------------
    // TEST 6: IMS reconciliation dependency warning & history preservation on purchase deletion
    // -----------------------------------------------------------------------
    {
      const previewPurchase = await apiJson<BulkInvoiceDeletePreviewResponse>(
        'POST',
        `/api/clients/${clientA.id}/invoices/bulk-delete/preview`,
        adminToken,
        {
          mode: 'batch_verified',
          category: 'purchase',
          batchId: 'batch-p1',
        }
      );
      assert.equal(previewPurchase.status, 200);
      assert.equal(previewPurchase.data.affectedInvoiceCount, 2);
      assert.ok(
        previewPurchase.data.dependencyWarnings.some((w) => w.type === 'ims_reconciliation'),
        'IMS reconciliation dependency warning should be surfaced for matching purchase invoices'
      );

      // Delete 1 single purchase invoice via existing individual delete route to confirm retention + batch count sync
      const singleDelRes = await apiJson<{ ok: boolean }>(
        'DELETE',
        `/api/clients/${clientA.id}/invoices/inv-p1-v2`,
        staffToken
      );
      assert.equal(singleDelRes.status, 200);
      assert.equal(singleDelRes.data.ok, true);
      const dbAfterSingle = await storage.readDb();
      assert.equal(dbAfterSingle.batches.find((b) => b.id === 'batch-p1')?.invoiceCount, 2);
    }

    // -----------------------------------------------------------------------
    // TEST 7: Client-level deletion authorization (staff 403, missing confirm 400, admin success + Client B isolation)
    // -----------------------------------------------------------------------
    {
      // Staff user MUST receive 403 on preview AND execute
      const staffPreview = await apiJson<{ error: string }>(
        'POST',
        `/api/clients/${clientA.id}/invoices/bulk-delete/preview`,
        staffToken,
        { mode: 'client_all', category: 'all' }
      );
      assert.equal(staffPreview.status, 403);

      const staffExec = await apiJson<{ error: string }>(
        'POST',
        `/api/clients/${clientA.id}/invoices/bulk-delete`,
        staffToken,
        {
          mode: 'client_all',
          category: 'all',
          confirmationText: 'DELETE ALL',
          confirmClientId: clientA.id,
        }
      );
      assert.equal(staffExec.status, 403);

      // Admin without confirmation phrase MUST receive 400
      const adminNoConfirm = await apiJson<{ error: string }>(
        'POST',
        `/api/clients/${clientA.id}/invoices/bulk-delete`,
        adminToken,
        {
          mode: 'client_all',
          category: 'all',
          confirmationText: 'WRONG',
          confirmClientId: clientA.id,
        }
      );
      assert.equal(adminNoConfirm.status, 400);

      // Admin with mismatched confirmClientId MUST receive 400
      const adminWrongClientConfirm = await apiJson<{ error: string }>(
        'POST',
        `/api/clients/${clientA.id}/invoices/bulk-delete`,
        adminToken,
        {
          mode: 'client_all',
          category: 'all',
          confirmationText: 'DELETE ALL',
          confirmClientId: clientB.id,
        }
      );
      assert.equal(adminWrongClientConfirm.status, 400);

      // Admin with explicit high-level confirmation deletes all remaining invoices for Client A (inv-p1-v1 + inv-p1-nr1)
      const adminExec = await apiJson<BulkInvoiceDeleteResult>(
        'POST',
        `/api/clients/${clientA.id}/invoices/bulk-delete`,
        adminToken,
        {
          mode: 'client_all',
          category: 'all',
          confirmationText: 'DELETE ALL',
          confirmClientId: clientA.id,
        }
      );
      assert.equal(adminExec.status, 200);
      assert.equal(adminExec.data.deletedCount, 2);
      assert.ok(adminExec.data.dependencyWarnings.some((w) => w.type === 'ims_reconciliation'));

      // Verify Client A has 0 invoices, Client B STILL has all 2 invoices, ALL PDFs, batches, BUSY exports, GSTR-1 exports, IMS runs intact!
      const dbFinal = await storage.readDb();
      assert.equal(dbFinal.invoices.filter((i) => i.clientId === clientA.id).length, 0);
      assert.equal(dbFinal.invoices.filter((i) => i.clientId === clientB.id).length, 2);

      // All 4 batches preserved
      assert.equal(dbFinal.batches.length, 4);
      assert.equal(dbFinal.batches.find((b) => b.id === 'batch-p1')?.invoiceCount, 0);
      assert.equal(dbFinal.batches.find((b) => b.id === 'batch-b1')?.invoiceCount, 2);

      // All PDF files preserved on disk
      assert.deepEqual(await fs.readFile(path.join(storage.UPLOADS_DIR, relPdfS1)), pdfContentS1);
      assert.deepEqual(await fs.readFile(path.join(storage.UPLOADS_DIR, relPdfS2)), pdfContentS2);
      assert.deepEqual(await fs.readFile(path.join(storage.UPLOADS_DIR, relPdfP1)), pdfContentP1);
      assert.deepEqual(await fs.readFile(path.join(storage.UPLOADS_DIR, relPdfB1)), pdfContentB1);

      // Historical BUSY export preserved in DB and downloadable byte-for-byte
      assert.equal(dbFinal.exports.length, 1);
      const busyDl = await fetch(
        `${baseUrl}/api/clients/${clientA.id}/exports/${busyExport.id}/download`,
        { headers: { Authorization: `Bearer ${adminToken}` } }
      );
      assert.equal(busyDl.status, 200);
      assert.deepEqual(Buffer.from(await busyDl.arrayBuffer()), busyBytes);

      // Historical GSTR-1 export preserved in DB and downloadable byte-for-byte
      assert.equal(dbFinal.gstr1Exports.length, 1);
      const gstr1Dl = await fetch(
        `${baseUrl}/api/clients/${clientA.id}/gstr1/exports/${gstr1Export.id}/download`,
        { headers: { Authorization: `Bearer ${adminToken}` } }
      );
      assert.equal(gstr1Dl.status, 200);
      assert.deepEqual(Buffer.from(await gstr1Dl.arrayBuffer()), gstr1Bytes);

      // Historical IMS reconciliation preserved in DB and on disk
      assert.equal(dbFinal.reconciliations.length, 1);
      assert.equal(dbFinal.reconciliations[0].rows.length, 1);
      assert.deepEqual(
        await fs.readFile(path.join(storage.EXPORTS_DIR, imsRelPath)),
        imsReportBytes
      );
    }

    console.log('Bulk Invoice & Processed Data Deletion tests PASSED (all 7 suites verified)!');
  } finally {
    if (httpServer) {
      await new Promise<void>((resolve) => httpServer!.close(() => resolve()));
    }
    await fs.rm(tmpRoot, { recursive: true, force: true });
  }
}

runBulkInvoiceDeleteTests().catch((err) => {
  console.error('Bulk invoice deletion test failed:', err);
  process.exit(1);
});
