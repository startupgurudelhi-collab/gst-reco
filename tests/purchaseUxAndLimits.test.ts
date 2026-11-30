import assert from 'node:assert/strict';
import fs from 'node:fs/promises';
import os from 'node:os';
import path from 'node:path';
import type { AddressInfo } from 'node:net';
import ExcelJS from 'exceljs';
import { PDFDocument } from 'pdf-lib';
import {
  isValidPdfBuffer,
  LARGE_PDF_CHUNK_SIZE,
  processPdfBatchWithGemini,
} from '../src/server/pdfExtractor.ts';
import {
  captureOriginalExtractedSnapshot,
  recalculateAndValidateInvoice,
} from '../src/shared/gstValidator.ts';
import {
  MAX_PDF_UPLOAD_BYTES,
  type ClientRecord,
  type DocumentBatch,
  type ExtractedInvoice,
  type ExtractionJobStatus,
  type UserRecord,
} from '../src/shared/types.ts';

function buildTriveniInvoice626(
  overrides: Partial<ExtractedInvoice> = {}
): ExtractedInvoice {
  const now = '2026-11-30T08:00:00.000Z';
  const base: ExtractedInvoice = {
    id: 'inv-triveni-626',
    batchId: 'batch-purchase-triveni',
    clientId: 'client-purchase-ux',
    category: 'purchase',
    financialYear: '2026-27',
    returnPeriod: '10/2026',
    pageStart: 1,
    pageEnd: 1,
    docType: 'Invoice',
    invoiceNumber: '626',
    normalizedInvoiceNo: '626',
    invoiceDate: '2026-10-15',
    supplierName: 'TRIVENI ENTERPRISES',
    supplierGstin: '09AAQFK8058G1ZQ',
    receiverName: 'ASR SHIPPING SERVICES',
    receiverGstin: '07DRCPS8617F2ZH',
    shipToName: 'ASR SHIPPING SERVICES',
    shipToGstin: '07DRCPS8617F2ZH',
    placeOfSupply: '07',
    taxTreatment: 'inter',
    reverseCharge: false,
    additionalCharges: '0.00',
    discountTotal: '0.00',
    roundOff: '0.00',
    // Exact real-world discrepancy example from prompt:
    // Taxable 4,200 @ 18% -> Computed IGST 756, Printed IGST 456, Printed Payable 4,956
    aiTaxableTotal: '4200.00',
    aiCgstTotal: '0.00',
    aiSgstTotal: '0.00',
    aiIgstTotal: '456.00',
    aiCessTotal: '0.00',
    aiInvoiceTotal: '4956.00',
    computedTaxableTotal: '4200.00',
    computedCgstTotal: '0.00',
    computedSgstTotal: '0.00',
    computedIgstTotal: '756.00',
    computedCessTotal: '0.00',
    computedInvoiceTotal: '4956.00',
    items: [
      {
        id: 'item-triveni-1',
        slNo: 1,
        description: 'Packaging & Handling Charges',
        hsnCode: '996719',
        quantity: '1',
        units: 'NOS',
        rate: '4200.00',
        discount: '0.00',
        taxableValue: '4200.00',
        gstRate: '18',
        cgstRate: '0',
        cgstAmount: '0.00',
        sgstRate: '0',
        sgstAmount: '0.00',
        igstRate: '18',
        igstAmount: '756.00',
        cessAmount: '0.00',
        lineTotal: '4956.00',
      },
    ],
    validationIssues: [],
    reviewStatus: 'Error',
    humanVerified: false,
    createdAt: now,
    updatedAt: now,
    ...overrides,
  };
  base.originalExtractedSnapshot = captureOriginalExtractedSnapshot(base);
  return recalculateAndValidateInvoice(base);
}

async function createMultiPagePdfBuffer(pageCount: number): Promise<Buffer> {
  const doc = await PDFDocument.create();
  for (let i = 0; i < pageCount; i++) {
    doc.addPage([200, 200]);
  }
  const bytes = await doc.save();
  return Buffer.from(bytes);
}

function createSizedValidPdfBuffer(targetBytes: number): Buffer {
  const header = Buffer.from('%PDF-1.4\n1 0 obj<<>>endobj\n');
  const trailer = Buffer.from('\n%%EOF\n');
  const padLen = targetBytes - header.length - trailer.length;
  assert.ok(padLen >= 0, 'Target PDF size must exceed header+trailer length');
  const buf = Buffer.alloc(targetBytes, 0x20); // ASCII spaces inside PDF comment body
  header.copy(buf, 0);
  buf[header.length] = 0x25; // '%' comment start
  trailer.copy(buf, targetBytes - trailer.length);
  return buf;
}

async function runPurchaseUxAndLimitsTests() {
  const tmpRoot = await fs.mkdtemp(path.join(os.tmpdir(), 'legomark-purchase-ux-'));
  const tmpDataDir = path.join(tmpRoot, 'data');
  const tmpStorageDir = path.join(tmpRoot, 'storage');

  process.env.DATA_DIR = tmpDataDir;
  process.env.STORAGE_DIR = tmpStorageDir;
  process.env.DISABLE_AUTO_START = '1';

  let httpServer: import('http').Server | null = null;
  const pollGate: { release: (() => void) | null } = { release: null };

  try {
    const [{ app }, storage, auth, busyExcel] = await Promise.all([
      import('../server.ts'),
      import('../src/server/storage.ts'),
      import('../src/server/auth.ts'),
      import('../src/server/busyExcel.ts'),
    ]);
    const { generateBusyExcelBuffer, PURCHASE_REGISTER_COLUMNS } = busyExcel;

    const adminUser: UserRecord = {
      id: 'admin-ux-test',
      name: 'CA Reviewer',
      email: 'reviewer@legomark.test',
      role: 'admin',
      passwordHash: auth.hashPassword('Reviewer#2026'),
      assignedClientIds: [],
      active: true,
      createdAt: '2026-11-30T08:00:00.000Z',
      updatedAt: '2026-11-30T08:00:00.000Z',
    };

    const client: ClientRecord = {
      id: 'client-purchase-ux',
      name: 'ASR SHIPPING SERVICES',
      gstin: '07DRCPS8617F2ZH',
      stateCode: '07',
      defaultFinancialYear: '2026-27',
      defaultReturnPeriod: '10/2026',
      notes: '',
      createdBy: adminUser.id,
      createdAt: '2026-11-30T08:00:00.000Z',
      updatedAt: '2026-11-30T08:00:00.000Z',
    };

    const invAccept = buildTriveniInvoice626({ id: 'inv-triveni-accept' });
    const invCorrect = buildTriveniInvoice626({
      id: 'inv-triveni-correct',
      invoiceNumber: '627',
      normalizedInvoiceNo: '627',
    });
    const invHold = buildTriveniInvoice626({
      id: 'inv-triveni-hold',
      invoiceNumber: '628',
      normalizedInvoiceNo: '628',
    });
    const invBadGstin = buildTriveniInvoice626({
      id: 'inv-triveni-bad-gstin',
      invoiceNumber: '629',
      normalizedInvoiceNo: '629',
      supplierGstin: 'INVALID-GSTIN',
    });

    const seedBatch: DocumentBatch = {
      id: 'batch-purchase-triveni',
      clientId: client.id,
      category: 'purchase',
      financialYear: '2026-27',
      returnPeriod: '10/2026',
      originalFilename: 'triveni_purchase.pdf',
      storedFilePath: `${client.id}/triveni_purchase.pdf`,
      fileSizeBytes: 1024,
      pageCount: 4,
      status: 'completed',
      invoiceCount: 4,
      uploadedBy: adminUser.id,
      createdAt: '2026-11-30T08:00:00.000Z',
      updatedAt: '2026-11-30T08:00:00.000Z',
    };

    await storage.updateDb((state) => {
      state.users.push(adminUser);
      state.clients.push(client);
      state.batches.push(seedBatch);
      state.invoices.push(invAccept, invCorrect, invHold, invBadGstin);
    });

    httpServer = app.listen(0, '127.0.0.1');
    await new Promise<void>((resolve) => httpServer!.once('listening', resolve));
    const port = (httpServer.address() as AddressInfo).port;
    const baseUrl = `http://127.0.0.1:${port}`;
    const { token } = auth.createSessionToken(adminUser.id);

    // =========================================================================
    // TEST 1: Accept Computed Tax with mandatory reason (never auto-accepted)
    // =========================================================================
    assert.equal(invAccept.reviewStatus, 'Error', 'Tax discrepancy must start as Error, never auto-accepted');
    assert.equal(invAccept.humanVerified, false);
    assert.ok(invAccept.validationIssues.some((v) => v.code === 'IGST_TOTAL_MISMATCH' && v.severity === 'error'));
    assert.equal(invAccept.computedIgstTotal, '756.00');
    assert.equal(invAccept.aiIgstTotal, '456.00');

    // Empty reason must be rejected
    const missingReasonRes = await fetch(
      `${baseUrl}/api/clients/${client.id}/invoices/${invAccept.id}/resolve-tax`,
      {
        method: 'POST',
        headers: {
          Authorization: `Bearer ${token}`,
          'Content-Type': 'application/json',
        },
        body: JSON.stringify({
          action: 'accept_computed_tax',
          reason: '   ',
          markVerified: true,
        }),
      }
    );
    assert.equal(missingReasonRes.status, 400, 'Accept Computed Tax must reject empty reason');

    // Too-short reason must be rejected
    const shortReasonRes = await fetch(
      `${baseUrl}/api/clients/${client.id}/invoices/${invAccept.id}/resolve-tax`,
      {
        method: 'POST',
        headers: {
          Authorization: `Bearer ${token}`,
          'Content-Type': 'application/json',
        },
        body: JSON.stringify({
          action: 'accept_computed_tax',
          reason: 'ok',
          markVerified: true,
        }),
      }
    );
    assert.equal(shortReasonRes.status, 400, 'Accept Computed Tax must reject trivial <5-char reason');

    // Valid mandatory reason succeeds, records audit history, and verifies
    const acceptReason =
      'Supplier printed IGST ₹456 typo on Invoice 626; 18% of ₹4,200 = ₹756 reconciles with payable ₹4,956.';
    const acceptRes = await fetch(
      `${baseUrl}/api/clients/${client.id}/invoices/${invAccept.id}/resolve-tax`,
      {
        method: 'POST',
        headers: {
          Authorization: `Bearer ${token}`,
          'Content-Type': 'application/json',
        },
        body: JSON.stringify({
          action: 'accept_computed_tax',
          reason: acceptReason,
          markVerified: true,
        }),
      }
    );
    assert.equal(acceptRes.status, 200, 'Accept Computed Tax with mandatory reason must succeed');
    const acceptJson = (await acceptRes.json()) as { invoice: ExtractedInvoice };
    assert.equal(
      acceptJson.invoice.reviewStatus,
      'Verified',
      `Expected Verified, got ${acceptJson.invoice.reviewStatus}; issues=${JSON.stringify(acceptJson.invoice.validationIssues)}`
    );
    assert.equal(acceptJson.invoice.humanVerified, true);
    assert.equal(acceptJson.invoice.computedIgstTotal, '756.00');
    assert.equal(acceptJson.invoice.computedInvoiceTotal, '4956.00');
    assert.equal(acceptJson.invoice.taxDiscrepancyResolution?.action, 'accept_computed_tax');
    assert.equal(acceptJson.invoice.taxDiscrepancyResolution?.reason, acceptReason);
    assert.equal(acceptJson.invoice.taxDiscrepancyResolution?.resolvedByName, 'CA Reviewer');
    assert.equal(acceptJson.invoice.resolutionHistory?.length, 1);

    // Ensure global GST validation is NOT weakened: invalid GSTIN still blocks verification
    const badGstinVerifyRes = await fetch(
      `${baseUrl}/api/clients/${client.id}/invoices/${invBadGstin.id}/resolve-tax`,
      {
        method: 'POST',
        headers: {
          Authorization: `Bearer ${token}`,
          'Content-Type': 'application/json',
        },
        body: JSON.stringify({
          action: 'accept_computed_tax',
          reason: 'Accepting computed IGST but GSTIN is still invalid',
          markVerified: true,
        }),
      }
    );
    assert.equal(
      badGstinVerifyRes.status,
      400,
      'Accept Computed Tax must NOT weaken non-tax GST validation (verifying with invalid GSTIN must return HTTP 400)'
    );

    const badGstinDraftRes = await fetch(
      `${baseUrl}/api/clients/${client.id}/invoices/${invBadGstin.id}/resolve-tax`,
      {
        method: 'POST',
        headers: {
          Authorization: `Bearer ${token}`,
          'Content-Type': 'application/json',
        },
        body: JSON.stringify({
          action: 'accept_computed_tax',
          reason: 'Accepting computed IGST while keeping GSTIN error visible',
          markVerified: false,
        }),
      }
    );
    assert.equal(badGstinDraftRes.status, 200);
    const badGstinJson = (await badGstinDraftRes.json()) as { invoice: ExtractedInvoice };
    assert.equal(
      badGstinJson.invoice.reviewStatus,
      'Error',
      'Invalid GSTIN must remain Error even after Accept Computed Tax'
    );
    assert.equal(badGstinJson.invoice.humanVerified, false);

    // =========================================================================
    // TEST 2: Correct Invoice Values and deterministic recalculation
    // =========================================================================
    // Invalid edit (bad GSTIN) cannot be verified (HTTP 400) and saves as Error when unverified
    const badEditVerifyRes = await fetch(
      `${baseUrl}/api/clients/${client.id}/invoices/${invCorrect.id}/resolve-tax`,
      {
        method: 'POST',
        headers: {
          Authorization: `Bearer ${token}`,
          'Content-Type': 'application/json',
        },
        body: JSON.stringify({
          action: 'correct_invoice_values',
          reason: 'Testing strict validation on edited values',
          markVerified: true,
          invoice: {
            supplierGstin: 'BAD123',
            items: [
              {
                ...invCorrect.items[0],
                taxableValue: '3000.00',
                rate: '3000.00',
                gstRate: '18',
              },
            ],
          },
        }),
      }
    );
    assert.equal(badEditVerifyRes.status, 400, 'Verifying edited values with invalid GSTIN must return HTTP 400');

    const badEditRes = await fetch(
      `${baseUrl}/api/clients/${client.id}/invoices/${invCorrect.id}/resolve-tax`,
      {
        method: 'POST',
        headers: {
          Authorization: `Bearer ${token}`,
          'Content-Type': 'application/json',
        },
        body: JSON.stringify({
          action: 'correct_invoice_values',
          reason: 'Testing draft validation on edited values',
          markVerified: false,
          invoice: {
            supplierGstin: 'BAD123',
            items: [
              {
                ...invCorrect.items[0],
                taxableValue: '3000.00',
                rate: '3000.00',
                gstRate: '18',
              },
            ],
          },
        }),
      }
    );
    assert.equal(badEditRes.status, 200);
    const badEditJson = (await badEditRes.json()) as { invoice: ExtractedInvoice };
    assert.equal(badEditJson.invoice.reviewStatus, 'Error');
    assert.equal(badEditJson.invoice.humanVerified, false);
    assert.equal(badEditJson.invoice.computedIgstTotal, '540.00');

    // Valid edit recalculates GST deterministically and passes all validations
    const goodEditRes = await fetch(
      `${baseUrl}/api/clients/${client.id}/invoices/${invCorrect.id}/resolve-tax`,
      {
        method: 'POST',
        headers: {
          Authorization: `Bearer ${token}`,
          'Content-Type': 'application/json',
        },
        body: JSON.stringify({
          action: 'correct_invoice_values',
          reason: 'Corrected taxable value to ₹3,000.00 per revised vendor debit adjustment.',
          markVerified: true,
          invoice: {
            supplierGstin: '09AAQFK8058G1ZQ',
            items: [
              {
                ...invCorrect.items[0],
                taxableValue: '3000.00',
                rate: '3000.00',
                gstRate: '18',
              },
            ],
          },
        }),
      }
    );
    assert.equal(goodEditRes.status, 200);
    const goodEditJson = (await goodEditRes.json()) as { invoice: ExtractedInvoice };
    assert.equal(goodEditJson.invoice.computedTaxableTotal, '3000.00');
    assert.equal(goodEditJson.invoice.computedIgstTotal, '540.00');
    assert.equal(goodEditJson.invoice.computedInvoiceTotal, '3540.00');
    assert.equal(goodEditJson.invoice.reviewStatus, 'Verified');
    assert.equal(goodEditJson.invoice.humanVerified, true);
    assert.equal(goodEditJson.invoice.resolutionHistory?.length, 2);

    // =========================================================================
    // TEST 3: Keep on Hold & export blocking
    // =========================================================================
    const holdRes = await fetch(
      `${baseUrl}/api/clients/${client.id}/invoices/${invHold.id}/resolve-tax`,
      {
        method: 'POST',
        headers: {
          Authorization: `Bearer ${token}`,
          'Content-Type': 'application/json',
        },
        body: JSON.stringify({
          action: 'keep_on_hold',
          reason: 'Awaiting corrected tax invoice from TRIVENI ENTERPRISES.',
        }),
      }
    );
    assert.equal(holdRes.status, 200);
    const holdJson = (await holdRes.json()) as { invoice: ExtractedInvoice };
    assert.equal(holdJson.invoice.reviewStatus, 'On Hold');
    assert.equal(holdJson.invoice.humanVerified, false);
    assert.ok(holdJson.invoice.validationIssues.some((v) => v.code === 'INVOICE_ON_HOLD'));
    assert.ok(holdJson.invoice.validationIssues.some((v) => v.code === 'IGST_TOTAL_MISMATCH'));

    // Verification of On Hold invoice must be rejected
    const verifyHeldPatch = await fetch(
      `${baseUrl}/api/clients/${client.id}/invoices/${invHold.id}`,
      {
        method: 'PATCH',
        headers: {
          Authorization: `Bearer ${token}`,
          'Content-Type': 'application/json',
        },
        body: JSON.stringify({ humanVerified: true }),
      }
    );
    assert.equal(verifyHeldPatch.status, 400, 'PATCH must reject verifying an On Hold invoice');

    // Bulk verify-clean must skip On Hold invoice
    const bulkVerifyRes = await fetch(
      `${baseUrl}/api/clients/${client.id}/invoices/verify-clean`,
      {
        method: 'POST',
        headers: {
          Authorization: `Bearer ${token}`,
          'Content-Type': 'application/json',
        },
        body: JSON.stringify({ category: 'purchase' }),
      }
    );
    assert.equal(bulkVerifyRes.status, 200);
    const bulkVerifyJson = (await bulkVerifyRes.json()) as { verifiedCount: number };
    assert.equal(bulkVerifyJson.verifiedCount, 0, 'verify-clean must never verify On Hold or Error invoices');

    // Direct BUSY Excel generator must reject On Hold invoice
    await assert.rejects(
      () =>
        generateBusyExcelBuffer({
          category: 'purchase',
          companyName: client.name,
          financialYear: '2026-27',
          returnPeriod: '10/2026',
          invoices: [holdJson.invoice],
        }),
      /On Hold/
    );

    // HTTP BUSY Excel export endpoint must reject when On Hold invoice is in period
    const blockedExportRes = await fetch(`${baseUrl}/api/clients/${client.id}/exports/busy`, {
      method: 'POST',
      headers: {
        Authorization: `Bearer ${token}`,
        'Content-Type': 'application/json',
      },
      body: JSON.stringify({
        category: 'purchase',
        financialYear: '2026-27',
        returnPeriod: '10/2026',
        invoiceIds: [invAccept.id, invHold.id],
      }),
    });
    assert.equal(blockedExportRes.status, 400, 'BUSY Purchase Excel export must block On Hold invoices');
    const blockedExportJson = (await blockedExportRes.json()) as { error: string };
    assert.match(blockedExportJson.error, /On Hold/i);

    // =========================================================================
    // TEST 4: Original extracted values remain unchanged after resolution & PATCH
    // =========================================================================
    // Attempt to tamper with original aiIgstTotal via PATCH — backend must preserve original values
    const tamperPatchRes = await fetch(
      `${baseUrl}/api/clients/${client.id}/invoices/${invAccept.id}`,
      {
        method: 'PATCH',
        headers: {
          Authorization: `Bearer ${token}`,
          'Content-Type': 'application/json',
        },
        body: JSON.stringify({
          aiIgstTotal: '9999.00',
          aiInvoiceTotal: '9999.00',
          notes: 'Audit note checked',
        }),
      }
    );
    assert.equal(tamperPatchRes.status, 200);
    const afterTamperJson = (await tamperPatchRes.json()) as { invoice: ExtractedInvoice };

    for (const inv of [afterTamperJson.invoice, goodEditJson.invoice, holdJson.invoice]) {
      assert.equal(inv.aiTaxableTotal, '4200.00', 'Original aiTaxableTotal must remain unchanged');
      assert.equal(inv.aiIgstTotal, '456.00', 'Original aiIgstTotal must remain unchanged');
      assert.equal(inv.aiInvoiceTotal, '4956.00', 'Original aiInvoiceTotal must remain unchanged');
      assert.equal(
        inv.originalExtractedSnapshot?.aiIgstTotal,
        '456.00',
        'Original snapshot printed IGST must remain 456.00'
      );
      assert.equal(
        inv.originalExtractedSnapshot?.aiTaxableTotal,
        '4200.00',
        'Original snapshot printed taxable must remain 4200.00'
      );
      assert.equal(
        inv.originalExtractedSnapshot?.items[0]?.taxableValue,
        '4200.00',
        'Original snapshot line item taxable value must remain 4200.00'
      );
    }

    // =========================================================================
    // TEST 5: Approved values appear correctly in BUSY Purchase Excel
    // =========================================================================
    const okExportRes = await fetch(`${baseUrl}/api/clients/${client.id}/exports/busy`, {
      method: 'POST',
      headers: {
        Authorization: `Bearer ${token}`,
        'Content-Type': 'application/json',
      },
      body: JSON.stringify({
        category: 'purchase',
        financialYear: '2026-27',
        returnPeriod: '10/2026',
        invoiceIds: [invAccept.id, invCorrect.id],
      }),
    });
    assert.equal(okExportRes.status, 201, 'BUSY Purchase Excel export of verified resolved invoices must succeed');
    const okExportJson = (await okExportRes.json()) as { exportRecord: { id: string } };
    const downloadRes = await fetch(
      `${baseUrl}/api/clients/${client.id}/exports/${okExportJson.exportRecord.id}/download`,
      {
        headers: { Authorization: `Bearer ${token}` },
      }
    );
    assert.equal(downloadRes.status, 200);
    const excelBuf = Buffer.from(await downloadRes.arrayBuffer());
    const wb = new ExcelJS.Workbook();
    await wb.xlsx.load(excelBuf as unknown as ArrayBuffer);
    const sheet = wb.getWorksheet('Sheet1');
    assert.ok(sheet, 'BUSY Purchase Excel Sheet1 must exist');
    const headers = Array.from({ length: 18 }, (_, i) => sheet.getRow(4).getCell(i + 1).value);
    assert.deepEqual(headers, [...PURCHASE_REGISTER_COLUMNS], 'Existing 18-column Purchase layout must be untouched');

    // Row 5 = TRIVENI Invoice 626 (Accept Computed Tax -> IGST = 756, NOT 456)
    assert.equal(sheet.getRow(5).getCell(3).value, 'TRIVENI ENTERPRISES');
    assert.equal(sheet.getRow(5).getCell(4).value, '626');
    assert.equal(sheet.getRow(5).getCell(10).value, 4200); // Taxable Value
    assert.equal(sheet.getRow(5).getCell(15).value, 18); // IGST %
    assert.equal(sheet.getRow(5).getCell(16).value, 756); // Approved Computed IGST (NOT printed 456)
    assert.equal(sheet.getRow(5).getCell(18).value, 4956); // Inv. Value

    // Row 6 = Invoice 627 (Correct Invoice Values -> Taxable = 3000, IGST = 540, Total = 3540)
    assert.equal(sheet.getRow(6).getCell(4).value, '627');
    assert.equal(sheet.getRow(6).getCell(10).value, 3000);
    assert.equal(sheet.getRow(6).getCell(15).value, 18);
    assert.equal(sheet.getRow(6).getCell(16).value, 540);
    assert.equal(sheet.getRow(6).getCell(18).value, 3540);

    // =========================================================================
    // TEST 6: Exactly 50 MB PDF accepted
    // =========================================================================
    assert.equal(MAX_PDF_UPLOAD_BYTES, 50 * 1024 * 1024);
    const exact50MbBuf = createSizedValidPdfBuffer(MAX_PDF_UPLOAD_BYTES);
    assert.equal(exact50MbBuf.length, 52_428_800);
    assert.equal(isValidPdfBuffer(exact50MbBuf), true);

    let receivedUploadBytes = 0;
    app.locals.pdfProcessor = async ({ pdfBuffer, batchId }: { pdfBuffer: Buffer; batchId: string }) => {
      receivedUploadBytes = pdfBuffer.length;
      return {
        pageCount: 1,
        warnings: [],
        chunks: [
          {
            chunkIndex: 0,
            pageStart: 1,
            pageEnd: 1,
            status: 'completed' as const,
            extractedInvoiceCount: 0,
            attempts: 1,
          },
        ],
        invoices: [],
      };
    };

    const form50 = new FormData();
    form50.append('file', new Blob([new Uint8Array(exact50MbBuf)], { type: 'application/pdf' }), 'exact-50mb.pdf');
    form50.append('category', 'purchase');
    form50.append('financialYear', '2026-27');
    form50.append('returnPeriod', '10/2026');

    const upload50Res = await fetch(`${baseUrl}/api/clients/${client.id}/batches/upload`, {
      method: 'POST',
      headers: { Authorization: `Bearer ${token}` },
      body: form50,
    });
    assert.equal(upload50Res.status, 201, 'Exactly 50 MB valid PDF must be accepted with HTTP 201');
    const upload50Json = (await upload50Res.json()) as { batch: DocumentBatch };
    assert.equal(upload50Json.batch.fileSizeBytes, MAX_PDF_UPLOAD_BYTES);
    assert.equal(receivedUploadBytes, MAX_PDF_UPLOAD_BYTES);

    // =========================================================================
    // TEST 7: Files exceeding 50 MB rejected + non-PDF magic bytes rejected
    // =========================================================================
    const over50MbBuf = createSizedValidPdfBuffer(MAX_PDF_UPLOAD_BYTES + 1);
    const formOver50 = new FormData();
    formOver50.append('file', new Blob([new Uint8Array(over50MbBuf)], { type: 'application/pdf' }), 'over-50mb.pdf');
    formOver50.append('category', 'purchase');
    formOver50.append('financialYear', '2026-27');
    formOver50.append('returnPeriod', '10/2026');

    const uploadOver50Res = await fetch(`${baseUrl}/api/clients/${client.id}/batches/upload`, {
      method: 'POST',
      headers: { Authorization: `Bearer ${token}` },
      body: formOver50,
    });
    assert.equal(uploadOver50Res.status, 413, 'Files exceeding 50 MB must be rejected with HTTP 413');
    const uploadOver50Json = (await uploadOver50Res.json()) as { error: string };
    assert.match(uploadOver50Json.error, /50 MB/i);

    // Renamed fake PDF lacking %PDF- magic bytes must be rejected
    const fakePdfBuf = Buffer.from('THIS IS PLAIN TEXT MASQUERADING AS A PDF FILE');
    assert.equal(isValidPdfBuffer(fakePdfBuf), false);
    const formFake = new FormData();
    formFake.append('file', new Blob([new Uint8Array(fakePdfBuf)], { type: 'application/pdf' }), 'renamed-fake.pdf');
    formFake.append('category', 'purchase');
    formFake.append('financialYear', '2026-27');
    formFake.append('returnPeriod', '10/2026');

    const uploadFakeRes = await fetch(`${baseUrl}/api/clients/${client.id}/batches/upload`, {
      method: 'POST',
      headers: { Authorization: `Bearer ${token}` },
      body: formFake,
    });
    assert.equal(uploadFakeRes.status, 400, 'Renamed non-PDF must be rejected with HTTP 400');
    const uploadFakeJson = (await uploadFakeRes.json()) as { error: string };
    assert.match(uploadFakeJson.error, /valid PDF/i);

    // =========================================================================
    // TEST 8 & 9: Large multi-page PDF (105 pages) processed in chunks +
    //             multi-page invoice spanning chunk boundary NOT duplicated
    // =========================================================================
    const largePdfBuf = await createMultiPagePdfBuffer(105);
    const observedRanges: string[] = [];
    const progressMessages: string[] = [];

    const largeRes = await processPdfBatchWithGemini({
      pdfBuffer: largePdfBuf,
      batchId: 'batch-large-105',
      clientId: client.id,
      clientName: client.name,
      clientGstin: client.gstin,
      category: 'purchase',
      financialYear: '2026-27',
      returnPeriod: '10/2026',
      existingClientInvoices: [],
      sleepFn: async () => {},
      baseDelayMs: 1,
      maxJitterMs: 1,
      onProgress: (info) => {
        progressMessages.push(info.stage);
      },
      customChunkExtractor: async ({ startPageZeroBased, chunkPageCount }) => {
        const pStart = startPageZeroBased + 1;
        const pEnd = startPageZeroBased + chunkPageCount;
        observedRanges.push(`${pStart}-${pEnd}`);

        // Chunk 1 (pages 1-10): emit invoice on page 1 and first half of multi-page invoice on page 10
        if (pStart === 1) {
          return [
            {
              pageStart: 1,
              pageEnd: 1,
              docType: 'Invoice',
              invoiceNumber: 'BIG-001',
              invoiceDate: '2026-10-01',
              supplierName: 'ALPHA LOGISTICS',
              supplierGstin: '09AAQFK8058G1ZQ',
              receiverName: client.name,
              receiverGstin: client.gstin,
              taxTreatment: 'inter',
              printedTaxableTotal: 1000,
              printedIgstTotal: 180,
              printedInvoiceTotal: 1180,
              items: [
                {
                  description: 'Freight 1',
                  hsnCode: '996521',
                  quantity: 1,
                  units: 'NOS',
                  rate: 1000,
                  taxableValue: 1000,
                  gstRate: 18,
                  igstRate: 18,
                  igstAmount: 180,
                },
              ],
            },
            {
              pageStart: 10,
              pageEnd: 10,
              docType: 'Invoice',
              invoiceNumber: 'SPAN-10-11',
              invoiceDate: '2026-10-02',
              supplierName: 'SPAN FREIGHT LINES',
              supplierGstin: '09AAHCS5182K1ZT',
              receiverName: client.name,
              receiverGstin: client.gstin,
              taxTreatment: 'inter',
              printedInvoiceTotal: 0,
              items: [
                {
                  description: 'Ocean Freight Part A',
                  hsnCode: '996521',
                  quantity: 1,
                  units: 'NOS',
                  rate: 5000,
                  taxableValue: 5000,
                  gstRate: 18,
                  igstRate: 18,
                  igstAmount: 900,
                },
              ],
            },
          ];
        }

        // Chunk 2 (pages 11-20): continuation of SPAN-10-11 on page 11 (local page 1)
        if (pStart === 11) {
          return [
            {
              pageStart: 1,
              pageEnd: 1,
              isContinuationFromPreviousPage: true,
              docType: 'Invoice',
              invoiceNumber: 'SPAN-10-11',
              invoiceDate: '2026-10-02',
              supplierName: 'SPAN FREIGHT LINES',
              supplierGstin: '09AAHCS5182K1ZT',
              receiverName: client.name,
              receiverGstin: client.gstin,
              taxTreatment: 'inter',
              printedTaxableTotal: 8000,
              printedIgstTotal: 1440,
              printedInvoiceTotal: 9440,
              items: [
                {
                  description: 'Ocean Freight Part B',
                  hsnCode: '996521',
                  quantity: 1,
                  units: 'NOS',
                  rate: 3000,
                  taxableValue: 3000,
                  gstRate: 18,
                  igstRate: 18,
                  igstAmount: 540,
                },
              ],
            },
          ];
        }

        // Last chunk (pages 101-105): emit invoice on page 105 (local page 5)
        if (pStart === 101) {
          return [
            {
              pageStart: 5,
              pageEnd: 5,
              docType: 'Invoice',
              invoiceNumber: 'BIG-105',
              invoiceDate: '2026-10-25',
              supplierName: 'OMEGA TRANSPORT',
              supplierGstin: '07AAFCT5406M1Z3',
              receiverName: client.name,
              receiverGstin: client.gstin,
              taxTreatment: 'intra',
              printedTaxableTotal: 2000,
              printedCgstTotal: 180,
              printedSgstTotal: 180,
              printedInvoiceTotal: 2360,
              items: [
                {
                  description: 'Local Cartage',
                  hsnCode: '996511',
                  quantity: 1,
                  units: 'NOS',
                  rate: 2000,
                  taxableValue: 2000,
                  gstRate: 18,
                  cgstRate: 9,
                  cgstAmount: 180,
                  sgstRate: 9,
                  sgstAmount: 180,
                },
              ],
            },
          ];
        }
        return [];
      },
    });

    assert.equal(largeRes.pageCount, 105);
    assert.equal(LARGE_PDF_CHUNK_SIZE, 10);
    assert.equal(largeRes.chunks.length, 11, '105 pages must be split into 11 chunks of up to 10 pages');
    assert.deepEqual(observedRanges, [
      '1-10',
      '11-20',
      '21-30',
      '31-40',
      '41-50',
      '51-60',
      '61-70',
      '71-80',
      '81-90',
      '91-100',
      '101-105',
    ]);
    assert.ok(
      progressMessages.some((m) => m.includes('Processing pages 21–30 of 105')),
      'Progress messages must report exact page ranges like Processing pages 21–30 of 105'
    );

    // Confirm multi-page invoice across chunk boundary 10 -> 11 merged without duplication
    assert.equal(largeRes.invoices.length, 3, 'Must produce 3 unique invoices (no duplicate for SPAN-10-11)');
    assert.equal(largeRes.invoices[0].invoiceNumber, 'BIG-001');
    assert.equal(largeRes.invoices[0].pageStart, 1);

    const spanned = largeRes.invoices[1];
    assert.equal(spanned.invoiceNumber, 'SPAN-10-11');
    assert.equal(spanned.pageStart, 10);
    assert.equal(spanned.pageEnd, 11);
    assert.equal(spanned.items.length, 2);
    assert.equal(spanned.items[1].slNo, 2);
    assert.equal(spanned.computedTaxableTotal, '8000.00');
    assert.equal(spanned.computedIgstTotal, '1440.00');
    assert.equal(spanned.computedInvoiceTotal, '9440.00');

    assert.equal(largeRes.invoices[2].invoiceNumber, 'BIG-105');
    assert.equal(largeRes.invoices[2].pageStart, 105);
    assert.equal(largeRes.invoices[2].pageEnd, 105);

    // =========================================================================
    // TEST 10 & 11: Failed chunk retry does not duplicate verified invoices +
    //               processing progress reflects actual backend chunk states
    // =========================================================================
    const pdf30Buf = await createMultiPagePdfBuffer(30); // 3 chunks: 1-10, 11-20, 21-30
    const err503 = new Error(
      '{"error":{"code":503,"message":"Model overloaded","status":"UNAVAILABLE"}}'
    );

    let failChunk2 = true;
    let releaseChunk2Gate: (() => void) | null = null;
    const chunk2EnteredPromise = new Promise<void>((resolve) => {
      releaseChunk2Gate = resolve;
    });
    const testPollDonePromise = new Promise<void>((resolve) => {
      pollGate.release = resolve;
    });

    const retryCalledStartPages: number[] = [];

    app.locals.pdfProcessor = (params: Parameters<typeof processPdfBatchWithGemini>[0]) =>
      processPdfBatchWithGemini({
        ...params,
        sleepFn: async () => {},
        baseDelayMs: 1,
        maxJitterMs: 1,
        customChunkExtractor: async ({ startPageZeroBased }) => {
          if (!failChunk2) {
            retryCalledStartPages.push(startPageZeroBased);
          }

          if (startPageZeroBased === 0) {
            return [
              {
                pageStart: 2,
                pageEnd: 2,
                docType: 'Invoice',
                invoiceNumber: 'CHUNK1-VERIFIED-01',
                invoiceDate: '2026-10-05',
                supplierName: 'FIRST CHUNK CARRIERS',
                supplierGstin: '09AAQFK8058G1ZQ',
                receiverName: client.name,
                receiverGstin: client.gstin,
                taxTreatment: 'inter',
                printedTaxableTotal: 1500,
                printedIgstTotal: 270,
                printedInvoiceTotal: 1770,
                items: [
                  {
                    description: 'Chunk 1 Freight',
                    hsnCode: '996521',
                    quantity: 1,
                    units: 'NOS',
                    rate: 1500,
                    taxableValue: 1500,
                    gstRate: 18,
                    igstRate: 18,
                    igstAmount: 270,
                  },
                ],
              },
            ];
          }

          if (startPageZeroBased >= 10 && startPageZeroBased < 20) {
            if (failChunk2) {
              // Signal the live job-polling check once we are actively inside chunk 2
              if (releaseChunk2Gate) {
                releaseChunk2Gate();
                releaseChunk2Gate = null;
              }
              await testPollDonePromise;
              throw err503;
            }
            return [
              {
                pageStart: 1,
                pageEnd: 1,
                docType: 'Invoice',
                invoiceNumber: 'CHUNK2-RECOVERED-02',
                invoiceDate: '2026-10-12',
                supplierName: 'SECOND CHUNK LOGISTICS',
                supplierGstin: '09AAHCS5182K1ZT',
                receiverName: client.name,
                receiverGstin: client.gstin,
                taxTreatment: 'inter',
                printedTaxableTotal: 2500,
                printedIgstTotal: 450,
                printedInvoiceTotal: 2950,
                items: [
                  {
                    description: 'Chunk 2 Freight',
                    hsnCode: '996521',
                    quantity: 1,
                    units: 'NOS',
                    rate: 2500,
                    taxableValue: 2500,
                    gstRate: 18,
                    igstRate: 18,
                    igstAmount: 450,
                  },
                ],
              },
            ];
          }

          if (startPageZeroBased >= 20) {
            return [
              {
                pageStart: 3,
                pageEnd: 3,
                docType: 'Invoice',
                invoiceNumber: 'CHUNK3-RECOVERED-03',
                invoiceDate: '2026-10-18',
                supplierName: 'THIRD CHUNK FREIGHT',
                supplierGstin: '07AAFCT5406M1Z3',
                receiverName: client.name,
                receiverGstin: client.gstin,
                taxTreatment: 'intra',
                printedTaxableTotal: 1000,
                printedCgstTotal: 90,
                printedSgstTotal: 90,
                printedInvoiceTotal: 1180,
                items: [
                  {
                    description: 'Chunk 3 Handling',
                    hsnCode: '996719',
                    quantity: 1,
                    units: 'NOS',
                    rate: 1000,
                    taxableValue: 1000,
                    gstRate: 18,
                    cgstRate: 9,
                    cgstAmount: 90,
                    sgstRate: 9,
                    sgstAmount: 90,
                  },
                ],
              },
            ];
          }
          return [];
        },
      });

    const jobId30 = 'job-live-progress-30';
    const form30 = new FormData();
    form30.append('file', new Blob([new Uint8Array(pdf30Buf)], { type: 'application/pdf' }), 'large-30p.pdf');
    form30.append('category', 'purchase');
    form30.append('financialYear', '2026-27');
    form30.append('returnPeriod', '10/2026');
    form30.append('jobId', jobId30);

    const upload30Promise = fetch(`${baseUrl}/api/clients/${client.id}/batches/upload`, {
      method: 'POST',
      headers: { Authorization: `Bearer ${token}` },
      body: form30,
    });

    // Wait until backend has finished chunk 1 and started chunk 2, then poll live job endpoint
    await chunk2EnteredPromise;
    try {
      const livePollRes = await fetch(
        `${baseUrl}/api/clients/${client.id}/extraction-jobs/${jobId30}`,
        { headers: { Authorization: `Bearer ${token}` } }
      );
      assert.equal(livePollRes.status, 200);
      const livePollJson = (await livePollRes.json()) as { job: ExtractionJobStatus };
      assert.equal(livePollJson.job.status, 'extracting');
      assert.equal(livePollJson.job.totalPages, 30);
      assert.equal(livePollJson.job.completedPages, 10);
      assert.equal(livePollJson.job.totalChunks, 3);
      assert.equal(livePollJson.job.completedChunks, 1);
      assert.equal(livePollJson.job.currentPageRange, '11–20');
      assert.ok(
        livePollJson.job.stage.includes('Processing pages 11–20 of 30'),
        `Expected live job stage to reflect real chunk range, got: ${livePollJson.job.stage}`
      );
    } finally {
      if (pollGate.release) {
        pollGate.release();
        pollGate.release = null;
      }
    }

    const upload30Res = await upload30Promise;
    assert.equal(upload30Res.status, 503, 'Mid-batch upstream 503 chunk failure must return HTTP 503 while preserving completed chunks');

    // Verify failed job status reflects real backend chunk state
    const failedJobRes = await fetch(
      `${baseUrl}/api/clients/${client.id}/extraction-jobs/${jobId30}`,
      { headers: { Authorization: `Bearer ${token}` } }
    );
    const failedJobJson = (await failedJobRes.json()) as { job: ExtractionJobStatus };
    assert.equal(failedJobJson.job.status, 'failed');
    assert.equal(failedJobJson.job.completedChunks, 1);
    assert.equal(failedJobJson.job.failedChunks, 1);
    assert.equal(failedJobJson.job.pendingChunks, 1);

    // Inspect persisted DB: uploaded PDF preserved, chunk 1 invoice persisted, batch has chunk states
    const batchesRes = await fetch(`${baseUrl}/api/clients/${client.id}/batches`, {
      headers: { Authorization: `Bearer ${token}` },
    });
    const batchesJson = (await batchesRes.json()) as { batches: DocumentBatch[] };
    const failedBatch = batchesJson.batches.find((b) => b.originalFilename === 'large-30p.pdf');
    assert.ok(failedBatch, 'Failed chunked batch must be persisted');
    assert.equal(failedBatch.status, 'failed');
    assert.equal(failedBatch.chunks?.length, 3);
    assert.equal(failedBatch.chunks?.[0].status, 'completed');
    assert.equal(failedBatch.chunks?.[1].status, 'failed');
    assert.equal(failedBatch.chunks?.[2].status, 'pending');

    // Uploaded PDF file must still exist on disk
    const storedPdfStat = await fs.stat(path.join(storage.UPLOADS_DIR, failedBatch.storedFilePath));
    assert.equal(storedPdfStat.size, pdf30Buf.length, 'Uploaded PDF must be preserved on disk after extraction failure');

    // Chunk 1 invoice must already be saved; verify it BEFORE retrying failed chunks!
    const invListRes = await fetch(
      `${baseUrl}/api/clients/${client.id}/invoices?category=purchase`,
      { headers: { Authorization: `Bearer ${token}` } }
    );
    const invListJson = (await invListRes.json()) as { invoices: ExtractedInvoice[] };
    const chunk1Inv = invListJson.invoices.find((i) => i.invoiceNumber === 'CHUNK1-VERIFIED-01');
    assert.ok(chunk1Inv, 'Completed chunk 1 invoice must be preserved after chunk 2 failure');

    const verifyChunk1Res = await fetch(
      `${baseUrl}/api/clients/${client.id}/invoices/${chunk1Inv.id}`,
      {
        method: 'PATCH',
        headers: {
          Authorization: `Bearer ${token}`,
          'Content-Type': 'application/json',
        },
        body: JSON.stringify({
          humanVerified: true,
          notes: 'Verified before retrying failed chunks',
        }),
      }
    );
    assert.equal(verifyChunk1Res.status, 200);
    const verifiedChunk1 = ((await verifyChunk1Res.json()) as { invoice: ExtractedInvoice }).invoice;
    assert.equal(verifiedChunk1.reviewStatus, 'Verified');
    assert.equal(verifiedChunk1.humanVerified, true);

    // Retry ONLY failed/pending chunks — must NOT reprocess chunk 1 or duplicate verified invoice
    failChunk2 = false;
    const retryRes = await fetch(
      `${baseUrl}/api/clients/${client.id}/batches/${failedBatch.id}/retry`,
      {
        method: 'POST',
        headers: {
          Authorization: `Bearer ${token}`,
          'Content-Type': 'application/json',
        },
        body: JSON.stringify({ jobId: 'job-retry-30' }),
      }
    );
    assert.equal(retryRes.status, 200, 'Retrying failed chunks on a batch with completed-chunk verified invoice must succeed');
    const retryJson = (await retryRes.json()) as {
      batch: DocumentBatch;
      invoices: ExtractedInvoice[];
    };
    assert.equal(retryJson.batch.status, 'completed');
    assert.ok(
      !retryCalledStartPages.includes(0),
      'Completed chunk 1 (pages 1-10) must NOT be reprocessed during failed-chunk retry'
    );
    assert.ok(retryCalledStartPages.includes(10), 'Failed chunk 2 (pages 11-20) must be retried');
    assert.ok(retryCalledStartPages.includes(20), 'Pending chunk 3 (pages 21-30) must be processed');

    const batchInvoicesAfterRetry = retryJson.invoices.filter((i) => i.batchId === failedBatch.id);
    assert.equal(batchInvoicesAfterRetry.length, 3, 'Must have exactly 3 invoices (1 verified + 2 recovered)');

    const verifiedCopies = batchInvoicesAfterRetry.filter(
      (i) => i.invoiceNumber === 'CHUNK1-VERIFIED-01'
    );
    assert.equal(verifiedCopies.length, 1, 'Verified chunk 1 invoice must NOT be duplicated');
    assert.equal(verifiedCopies[0].id, verifiedChunk1.id, 'Verified invoice ID must remain identical');
    assert.equal(verifiedCopies[0].humanVerified, true, 'Verified flag must remain true');
    assert.equal(verifiedCopies[0].reviewStatus, 'Verified', 'Verified status must remain intact');
    assert.equal(verifiedCopies[0].notes, 'Verified before retrying failed chunks');

    assert.ok(batchInvoicesAfterRetry.some((i) => i.invoiceNumber === 'CHUNK2-RECOVERED-02'));
    assert.ok(batchInvoicesAfterRetry.some((i) => i.invoiceNumber === 'CHUNK3-RECOVERED-03'));

    // Migration 004 file sanity check
    const mig004 = await fs.readFile(
      path.resolve(process.cwd(), 'migrations/004_tax_resolution_and_chunk_progress.sql'),
      'utf8'
    );
    assert.ok(mig004.includes('chunk_states'));
    assert.ok(mig004.includes('original_extracted_snapshot'));
    assert.ok(mig004.includes('tax_discrepancy_resolution'));
    assert.ok(mig004.includes('resolution_history'));
    assert.ok(mig004.includes("'On Hold'"));

    console.log('12. Purchase tax resolution, 50 MB PDF limit, large-PDF chunking & live progress tests PASSED!');
  } finally {
    if (pollGate.release) {
      pollGate.release();
      pollGate.release = null;
    }
    if (httpServer) {
      httpServer.closeAllConnections?.();
      await new Promise<void>((resolve) => httpServer!.close(() => resolve()));
    }
    await fs.rm(tmpRoot, { recursive: true, force: true });
  }
}

runPurchaseUxAndLimitsTests().catch((err) => {
  console.error('Purchase UX & limits test failed:', err);
  process.exit(1);
});
