import assert from 'node:assert/strict';
import { execFileSync } from 'node:child_process';
import fs from 'node:fs/promises';
import path from 'node:path';
import ExcelJS from 'exceljs';
import {
  canUserAccessClient,
  createSessionToken,
  hashPassword,
  revokeSessionToken,
  verifyPassword,
} from '../src/server/auth.ts';
import {
  generateBusyExcelBuffer,
  PURCHASE_REGISTER_COLUMNS,
  SALES_REGISTER_COLUMNS,
} from '../src/server/busyExcel.ts';
import {
  callWithRetry,
  classifyGeminiError,
  computeBackoffDelayMs,
  formatFriendlyGeminiError,
  MAX_EXTRACTION_ATTEMPTS,
  PRIMARY_EXTRACTION_MODEL,
  processPdfBatchWithGemini,
} from '../src/server/pdfExtractor.ts';
import {
  parseImsFile,
  parsePurchaseRegisterExcel,
  reconcileBooksVsIms,
} from '../src/server/reconciler.ts';
import {
  detectDuplicatesInList,
  recalculateAndValidateInvoice,
  validateGstin,
} from '../src/shared/gstValidator.ts';
import type {
  BookInvoiceSummary,
  ExtractedInvoice,
  ImsInvoiceRecord,
  UserRecord,
} from '../src/shared/types.ts';

function makeInvoice(overrides: Partial<ExtractedInvoice>): ExtractedInvoice {
  const now = new Date().toISOString();
  return {
    id: 'inv-1',
    batchId: 'batch-1',
    clientId: 'client-1',
    category: 'sales',
    financialYear: '2026-27',
    returnPeriod: '05/2026',
    pageStart: 1,
    pageEnd: 1,
    docType: 'Invoice',
    invoiceNumber: 'ASR-6664',
    normalizedInvoiceNo: 'ASR6664',
    invoiceDate: '2026-05-11',
    supplierName: 'ASR SHIPPING SERVICES',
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
    aiTaxableTotal: '0.00',
    aiCgstTotal: '0.00',
    aiSgstTotal: '0.00',
    aiIgstTotal: '0.00',
    aiCessTotal: '0.00',
    aiInvoiceTotal: '0.00',
    computedTaxableTotal: '0.00',
    computedCgstTotal: '0.00',
    computedSgstTotal: '0.00',
    computedIgstTotal: '0.00',
    computedCessTotal: '0.00',
    computedInvoiceTotal: '0.00',
    items: [],
    validationIssues: [],
    reviewStatus: 'Needs Review',
    humanVerified: false,
    createdAt: now,
    updatedAt: now,
    ...overrides,
  };
}

async function run() {
  console.log('1. Testing GSTIN format & checksum validation...');
  for (const g of [
    '07DRCPS8617F2ZH',
    '09AAQFK8058G1ZQ',
    '07ALJPS5826J1ZK',
    '09AACCC6708N1ZA',
    '09AAHCS5182K1ZT',
    '07AAFCT5406M1Z3',
  ]) {
    const res = validateGstin(g);
    assert.equal(res.validFormat, true, `Expected valid GSTIN format for ${g}`);
  }
  assert.equal(validateGstin('INVALID123').validFormat, false);

  console.log('2. Testing deterministic GST math on reference Sales & Purchase invoices...');
  // Sales Page 1: ASR-6664 (3 items, IGST 18%, Payable 8241, roundOff -0.12)
  const salesInv1 = recalculateAndValidateInvoice(
    makeInvoice({
      id: 's1',
      category: 'sales',
      invoiceNumber: 'ASR-6664',
      invoiceDate: '11.05.2026',
      taxTreatment: 'inter',
      roundOff: '-0.12',
      aiTaxableTotal: '6984.00',
      aiIgstTotal: '1257.12',
      aiInvoiceTotal: '8241.00',
      humanVerified: true,
      items: [
        {
          id: 'i1', slNo: 1, description: 'Agency Charges', hsnCode: '996712',
          quantity: '1', units: 'NOS', rate: '2500.00', discount: '0', taxableValue: '2500.00',
          gstRate: '18', cgstRate: '0', cgstAmount: '0', sgstRate: '0', sgstAmount: '0',
          igstRate: '18', igstAmount: '450.00', cessAmount: '0', lineTotal: '2950.00',
        },
        {
          id: 'i2', slNo: 2, description: 'Sorting Charges', hsnCode: '996712',
          quantity: '1', units: 'NOS', rate: '2242.00', discount: '0', taxableValue: '2242.00',
          gstRate: '18', cgstRate: '0', cgstAmount: '0', sgstRate: '0', sgstAmount: '0',
          igstRate: '18', igstAmount: '403.56', cessAmount: '0', lineTotal: '2645.56',
        },
        {
          id: 'i3', slNo: 3, description: 'Measurement Charges', hsnCode: '996712',
          quantity: '1', units: 'NOS', rate: '2242.00', discount: '0', taxableValue: '2242.00',
          gstRate: '18', cgstRate: '0', cgstAmount: '0', sgstRate: '0', sgstAmount: '0',
          igstRate: '18', igstAmount: '403.56', cessAmount: '0', lineTotal: '2645.56',
        },
      ],
    })
  );
  assert.equal(salesInv1.invoiceDate, '2026-05-11');
  assert.equal(salesInv1.computedTaxableTotal, '6984.00');
  assert.equal(salesInv1.computedIgstTotal, '1257.12');
  assert.equal(salesInv1.computedInvoiceTotal, '8241.00');
  assert.equal(salesInv1.reviewStatus, 'Verified');

  // Purchase Page 7: TRANSWORLD (CGST 2.5% + SGST 2.5%, round off 0.38, total 150804.00)
  const purTransworld = recalculateAndValidateInvoice(
    makeInvoice({
      id: 'p7',
      category: 'purchase',
      returnPeriod: '10/2026',
      invoiceNumber: 'TIDELSE10260160',
      invoiceDate: '30-OCT-2026',
      supplierName: 'TRANSWORLD GLOBAL LOGISTICS SOLUTIONS (INDIA) PRIVATE LIMITED',
      supplierGstin: '07AAFCT5406M1Z3',
      receiverName: 'ASR SHIPPING SERVICES',
      receiverGstin: '07DRCPS8617F2ZH',
      taxTreatment: 'intra',
      roundOff: '0.38',
      aiTaxableTotal: '143622.50',
      aiCgstTotal: '3590.56',
      aiSgstTotal: '3590.56',
      aiInvoiceTotal: '150804.00',
      humanVerified: true,
      items: [
        {
          id: 'pi1', slNo: 1, description: 'EXPORT OCEAN FREIGHT *', hsnCode: '996521',
          quantity: '1', units: '40RF', rate: '143622.50', discount: '0', taxableValue: '143622.50',
          gstRate: '5', cgstRate: '2.5', cgstAmount: '3590.56', sgstRate: '2.5', sgstAmount: '3590.56',
          igstRate: '0', igstAmount: '0', cessAmount: '0', lineTotal: '150803.62',
        },
      ],
    })
  );
  assert.equal(purTransworld.invoiceDate, '2026-10-30');
  assert.equal(purTransworld.computedCgstTotal, '3590.56');
  assert.equal(purTransworld.computedSgstTotal, '3590.56');
  assert.equal(purTransworld.computedInvoiceTotal, '150804.00');
  assert.equal(purTransworld.reviewStatus, 'Verified');

  // Purchase Page 6: Shiri Radhe Logistics (missing HSN -> Needs Review warning, never fabricated)
  const purRadhe = recalculateAndValidateInvoice(
    makeInvoice({
      id: 'p6',
      category: 'purchase',
      returnPeriod: '10/2026',
      invoiceNumber: '476',
      invoiceDate: '03/10/2026',
      supplierName: 'SHIRI RADHE LOGISTICS',
      supplierGstin: '09JFIPK9485R1ZY',
      receiverName: 'ASR SHIPPING SERVICES',
      receiverGstin: '07DRCPS8617F2ZH',
      taxTreatment: 'inter',
      aiTaxableTotal: '62000.00',
      aiIgstTotal: '11160.00',
      aiInvoiceTotal: '73160.00',
      items: [
        {
          id: 'pi2', slNo: 1, description: 'SEKU4074962 - 40 - DADRI TO DELHI TO MUNDRA', hsnCode: '',
          quantity: '1', units: 'NOS', rate: '62000.00', discount: '0', taxableValue: '62000.00',
          gstRate: '18', cgstRate: '0', cgstAmount: '0', sgstRate: '0', sgstAmount: '0',
          igstRate: '18', igstAmount: '11160.00', cessAmount: '0', lineTotal: '73160.00',
        },
      ],
    })
  );
  assert.equal(purRadhe.reviewStatus, 'Needs Review');
  assert.ok(purRadhe.validationIssues.some((v) => v.code === 'MISSING_HSN'));

  console.log('3. Testing duplicate detection & error export blocking...');
  const dupList = detectDuplicatesInList([salesInv1, { ...salesInv1, id: 's1-dup' }]);
  assert.equal(dupList[0].reviewStatus, 'Error');
  await assert.rejects(
    () =>
      generateBusyExcelBuffer({
        category: 'sales',
        companyName: 'ASR SHIPPING SERVICES',
        financialYear: '2026-27',
        returnPeriod: '05/2026',
        invoices: dupList,
      }),
    /Export blocked/
  );

  console.log('4. Testing BUSY Sales (20-col) and Purchase (18-col) 4-row Excel templates...');
  const salesExcel = await generateBusyExcelBuffer({
    category: 'sales',
    companyName: 'ASR SHIPPING SERVICES',
    financialYear: '2026-27',
    returnPeriod: '05/2026',
    invoices: [salesInv1],
  });
  assert.equal(salesExcel.rowCount, 3);
  const wbSales = new ExcelJS.Workbook();
  await wbSales.xlsx.load(salesExcel.buffer as unknown as ArrayBuffer);
  const sSheet = wbSales.getWorksheet('Sheet1');
  assert.ok(sSheet, 'Sheet1 must exist');
  assert.equal(sSheet.getRow(1).getCell(1).value, 'ASR SHIPPING SERVICES');
  assert.equal(sSheet.getRow(2).getCell(1).value, 'SALES REGISTER');
  assert.equal(sSheet.getRow(3).getCell(2).value, 'May');
  assert.equal(sSheet.getRow(3).getCell(4).value, 2026);
  const salesHeaderRow = Array.from({ length: 20 }, (_, i) => sSheet.getRow(4).getCell(i + 1).value);
  assert.deepEqual(salesHeaderRow, [...SALES_REGISTER_COLUMNS]);
  assert.equal(sSheet.getRow(5).getCell(1).value, '11-05-2026');
  assert.equal(sSheet.getRow(5).getCell(6).value, 'ASR-6664');
  assert.equal(sSheet.getRow(5).getCell(20).value, 8241);

  const purExcel = await generateBusyExcelBuffer({
    category: 'purchase',
    companyName: 'ASR SHIPPING SERVICES',
    financialYear: '2026-27',
    returnPeriod: '10/2026',
    invoices: [purTransworld, purRadhe],
    allowNeedsReview: true,
  });
  assert.equal(purExcel.rowCount, 2);
  const wbPur = new ExcelJS.Workbook();
  await wbPur.xlsx.load(purExcel.buffer as unknown as ArrayBuffer);
  const pSheet = wbPur.getWorksheet('Sheet1');
  assert.ok(pSheet);
  const purHeaderRow = Array.from({ length: 18 }, (_, i) => pSheet.getRow(4).getCell(i + 1).value);
  assert.deepEqual(purHeaderRow, [...PURCHASE_REGISTER_COLUMNS]);
  assert.equal(pSheet.getRow(5).getCell(4).value, 'TIDELSE10260160');

  // Round-trip parse Purchase Register back into reconciliation books
  const parsedBooks = await parsePurchaseRegisterExcel(purExcel.buffer);
  assert.equal(parsedBooks.length, 2);
  assert.equal(parsedBooks[0].invoiceNumber, 'TIDELSE10260160');
  assert.equal(parsedBooks[0].invoiceValue, '150804.00');

  console.log('5. Testing attached IMS CSV parsing & all reconciliation match classifications...');
  const imsCsvPath = path.resolve(
    process.cwd(),
    'public/assets/aistudio/IMS_B2B_A_07DRCPS8617F2ZH_29112026_54d162a1.csv'
  );
  const imsBuffer = await fs.readFile(imsCsvPath);
  const imsRows = await parseImsFile(imsBuffer, 'IMS_B2B_A_07DRCPS8617F2ZH_29112026_54d162a1.csv');
  assert.equal(imsRows.length, 22, 'Attached IMS CSV has 22 data rows');
  assert.equal(imsRows[0].sourceReturnPeriod, '11/2026');
  assert.equal(imsRows[0].status, 'Accepted');

  // Confirm October 2026 books vs November 2026 IMS do not falsely match
  const crossPeriodRecon = reconcileBooksVsIms(parsedBooks, imsRows);
  assert.equal(crossPeriodRecon.summary.exactMatch, 0);
  assert.equal(crossPeriodRecon.summary.missingInIms, 2);
  assert.equal(crossPeriodRecon.summary.missingInBooks, 22);

  // Synthetic reconciliation test verifying all 8 classifications
  const synthBooks: BookInvoiceSummary[] = [
    {
      key: '09AAHCS5182K1ZT::C1212627CAR14573',
      supplierGstin: '09AAHCS5182K1ZT', supplierName: 'STAR TRACK',
      invoiceNumber: 'C1212627CAR14573', normalizedInvoiceNo: 'C1212627CAR14573',
      invoiceDate: '2026-11-02', taxableValue: '1072.50', cgst: '0.00', sgst: '0.00',
      igst: '193.05', cess: '0.00', invoiceValue: '1266.00', rowNumbers: [5],
    },
    {
      key: '09AAHCS5182K1ZT::C1212627CAR14664',
      supplierGstin: '09AAHCS5182K1ZT', supplierName: 'STAR TRACK',
      invoiceNumber: 'C1212627CAR14664', normalizedInvoiceNo: 'C1212627CAR14664',
      invoiceDate: '2026-11-03', taxableValue: '400.00', cgst: '0.00', sgst: '0.00',
      igst: '64.35', cess: '0.00', invoiceValue: '464.35', rowNumbers: [6],
    },
    {
      key: '09AAHCS5182K1ZT::C1212627CAR14671',
      supplierGstin: '09AAHCS5182K1ZT', supplierName: 'STAR TRACK',
      invoiceNumber: 'C1212627CAR14671', normalizedInvoiceNo: 'C1212627CAR14671',
      invoiceDate: '2026-11-03', taxableValue: '357.50', cgst: '0.00', sgst: '0.00',
      igst: '99.00', cess: '0.00', invoiceValue: '456.50', rowNumbers: [7],
    },
    {
      key: '09AAHCS5182K1ZT::C1212627CAR14706',
      supplierGstin: '09AAHCS5182K1ZT', supplierName: 'STAR TRACK',
      invoiceNumber: 'C1212627CAR14706', normalizedInvoiceNo: 'C1212627CAR14706',
      invoiceDate: '2026-11-09', taxableValue: '715.00', cgst: '0.00', sgst: '0.00',
      igst: '128.70', cess: '0.00', invoiceValue: '844.00', rowNumbers: [8],
    },
    {
      key: '07AABCR1718E1ZR::A7R27I0030061050',
      supplierGstin: '07AABCR1718E1ZR', supplierName: 'Reliance',
      invoiceNumber: 'A7R27I-0030061050', normalizedInvoiceNo: 'A7R27I0030061050',
      invoiceDate: '2026-11-06', taxableValue: '185.60', cgst: '16.70', sgst: '16.70',
      igst: '0.00', cess: '0.00', invoiceValue: '219.00', rowNumbers: [9],
    },
    {
      key: '09AABCZ3040R1ZT::ONLYBOOKS1',
      supplierGstin: '09AABCZ3040R1ZT', supplierName: 'Zircon',
      invoiceNumber: 'ONLYBOOKS1', normalizedInvoiceNo: 'ONLYBOOKS1',
      invoiceDate: '2026-11-05', taxableValue: '100.00', cgst: '0.00', sgst: '0.00',
      igst: '18.00', cess: '0.00', invoiceValue: '118.00', rowNumbers: [10],
    },
    {
      key: '09DUP0000000000::DUP1',
      supplierGstin: '09DUP0000000000', supplierName: 'DupParty',
      invoiceNumber: 'DUP-1', normalizedInvoiceNo: 'DUP1',
      invoiceDate: '2026-11-05', taxableValue: '100.00', cgst: '0', sgst: '0',
      igst: '18.00', cess: '0', invoiceValue: '118.00', rowNumbers: [11],
    },
    {
      key: '09DUP0000000000::DUP1',
      supplierGstin: '09DUP0000000000', supplierName: 'DupParty',
      invoiceNumber: 'DUP-1', normalizedInvoiceNo: 'DUP1',
      invoiceDate: '2026-11-05', taxableValue: '100.00', cgst: '0', sgst: '0',
      igst: '18.00', cess: '0', invoiceValue: '118.00', rowNumbers: [13],
    },
  ];
  const synthRecon = reconcileBooksVsIms(synthBooks, imsRows);
  assert.equal(synthRecon.summary.exactMatch, 1);
  assert.equal(synthRecon.summary.valueMismatch, 1);
  assert.equal(synthRecon.summary.gstMismatch, 1);
  assert.equal(synthRecon.summary.dateMismatch, 1);
  assert.equal(synthRecon.summary.possibleMatch, 1);
  assert.equal(synthRecon.summary.missingInIms, 1);
  assert.equal(synthRecon.summary.duplicate, 2);
  assert.ok(synthRecon.summary.missingInBooks > 0);

  // Confirm fuzzy suffix-only candidate (30061050 vs A7R27I0030061050) is NEVER matched
  const fuzzyRejected = reconcileBooksVsIms(
    [
      {
        key: '07AABCR1718E1ZR::30061050',
        supplierGstin: '07AABCR1718E1ZR', supplierName: 'Reliance',
        invoiceNumber: '30061050', normalizedInvoiceNo: '30061050',
        invoiceDate: '2026-11-06', taxableValue: '185.60', cgst: '16.70', sgst: '16.70',
        igst: '0.00', cess: '0.00', invoiceValue: '219.00', rowNumbers: [9],
      },
    ],
    imsRows
  );
  assert.equal(fuzzyRejected.summary.possibleMatch, 0);
  assert.equal(fuzzyRejected.summary.missingInIms, 1);

  console.log('6. Testing scrypt password hashing, token revocation, and staff client isolation...');
  const pwHash = hashPassword('Legomark#2026');
  assert.equal(verifyPassword('Legomark#2026', pwHash), true);
  assert.equal(verifyPassword('wrong-password', pwHash), false);

  const session = createSessionToken('user-1');
  assert.ok(session.token.includes('.'));
  revokeSessionToken(session.token);

  const staffUser: UserRecord = {
    id: 'u-staff',
    name: 'Staff A',
    email: 'staff@legomark.in',
    role: 'staff',
    passwordHash: pwHash,
    assignedClientIds: ['client-A'],
    active: true,
    createdAt: '',
    updatedAt: '',
  };
  assert.equal(canUserAccessClient(staffUser, 'client-A'), true);
  assert.equal(canUserAccessClient(staffUser, 'client-B'), false);

  const imsSampleSampleCheck: ImsInvoiceRecord = imsRows[0];
  assert.ok(imsSampleSampleCheck.supplierGstin.length === 15);

  console.log('7. Testing Gemini PDF extractor retry, backoff/jitter, chunk reduction, multi-page merge & fallback rules...');
  assert.equal(PRIMARY_EXTRACTION_MODEL, 'gemini-4-hydrogen');
  assert.equal(MAX_EXTRACTION_ATTEMPTS, 3);

  const err503 = new Error(
    '{"error":{"code":503,"message":"This model is currently experiencing high demand.","status":"UNAVAILABLE"}}'
  );
  const err429 = new Error('{"error":{"code":429,"message":"Rate limited","status":"RESOURCE_EXHAUSTED"}}');
  const err400 = Object.assign(new Error('Invalid PDF payload'), { status: 400 });
  assert.equal(classifyGeminiError(err503).retryable, true);
  assert.equal(classifyGeminiError(err503).statusCode, 503);
  assert.equal(classifyGeminiError(err429).retryable, true);
  assert.equal(classifyGeminiError(err429).statusCode, 429);
  assert.equal(classifyGeminiError(err400).retryable, false);
  assert.ok(formatFriendlyGeminiError(err503).includes('HTTP 503'));
  assert.ok(formatFriendlyGeminiError(err429).includes('HTTP 429'));

  // Exponential backoff + jitter checks
  assert.equal(computeBackoffDelayMs(1, 1000, 500, () => 0.5), 1250);
  assert.equal(computeBackoffDelayMs(2, 1000, 500, () => 0.5), 2250);
  assert.equal(computeBackoffDelayMs(3, 1000, 500, () => 0.5), 4250);

  // Max 3 attempts on transient 503, then succeed on 3rd attempt
  let transientCalls = 0;
  const delays: number[] = [];
  const retrySuccess = await callWithRetry(
    async () => {
      transientCalls++;
      if (transientCalls < 3) throw err503;
      return 'ok';
    },
    {
      maxAttempts: 3,
      baseDelayMs: 100,
      maxJitterMs: 50,
      sleepFn: async (ms) => {
        delays.push(ms);
      },
      randomFn: () => 0.5,
    }
  );
  assert.equal(retrySuccess, 'ok');
  assert.equal(transientCalls, 3);
  assert.deepEqual(delays, [125, 225]);

  // Non-retryable 400 stops after 1 attempt
  let nonRetryableCalls = 0;
  await assert.rejects(
    () =>
      callWithRetry(
        async () => {
          nonRetryableCalls++;
          throw err400;
        },
        { sleepFn: async () => {} }
      ),
    /Invalid PDF/
  );
  assert.equal(nonRetryableCalls, 1);

  // Adaptive chunk reduction (5 -> 2 -> 1) + multi-page continuity merge on real 9-page Sales PDF
  const salesPdfPath = path.resolve(process.cwd(), 'public/assets/aistudio/Sales_Invoices_9826e059.pdf');
  const salesPdfBuf = await fs.readFile(salesPdfPath);
  const seenModels: string[] = [];
  const chunkSizesCalled: number[] = [];

  const adaptiveRes = await processPdfBatchWithGemini({
    pdfBuffer: salesPdfBuf,
    batchId: 'batch-retry-test',
    clientId: 'client-test',
    clientName: 'ASR SHIPPING SERVICES',
    clientGstin: '07DRCPS8617F2ZH',
    category: 'sales',
    financialYear: '2026-27',
    returnPeriod: '05/2026',
    existingClientInvoices: [
      makeInvoice({
        id: 'stale-from-same-batch',
        batchId: 'batch-retry-test',
        invoiceNumber: 'ASR-6664',
        normalizedInvoiceNo: 'ASR6664',
        supplierGstin: '07DRCPS8617F2ZH',
      }),
    ],
    sleepFn: async () => {},
    baseDelayMs: 1,
    maxJitterMs: 1,
    customChunkExtractor: async ({ model, chunkPageCount, startPageZeroBased }) => {
      seenModels.push(model);
      chunkSizesCalled.push(chunkPageCount);
      // Force pages 1..5 (5-page chunk) to fail with 503 so it reduces to 2-page chunks (1..2, 3..4, 5..5)
      if (startPageZeroBased === 0 && chunkPageCount === 5) {
        throw err503;
      }
      // Also fail pages 3..4 as 2-page chunk so it splits to 1-page chunks (page 3 and page 4)
      if (startPageZeroBased === 2 && chunkPageCount === 2) {
        throw err503;
      }
      // Return a multi-page invoice split across page 2 (end of chunk 1..2) and page 3 (1-page chunk)
      if (startPageZeroBased === 0 && chunkPageCount === 2) {
        return [
          {
            pageStart: 1,
            pageEnd: 1,
            docType: 'Invoice',
            invoiceNumber: 'ASR-6664',
            invoiceDate: '11.05.2026',
            supplierName: 'ASR SHIPPING SERVICES',
            supplierGstin: '07DRCPS8617F2ZH',
            receiverName: 'KS EXPORT',
            receiverGstin: '09AAQFK8058G1ZQ',
            taxTreatment: 'inter',
            roundOff: -0.12,
            printedTaxableTotal: 6984,
            printedIgstTotal: 1257.12,
            printedInvoiceTotal: 8241,
            items: [
              {
                description: 'Agency Charges',
                hsnCode: '996712',
                quantity: 1,
                units: 'NOS',
                rate: 2500,
                taxableValue: 2500,
                gstRate: 18,
                igstRate: 18,
                igstAmount: 450,
              },
              {
                description: 'Sorting Charges',
                hsnCode: '996712',
                quantity: 1,
                units: 'NOS',
                rate: 2242,
                taxableValue: 2242,
                gstRate: 18,
                igstRate: 18,
                igstAmount: 403.56,
              },
              {
                description: 'Measurement Charges',
                hsnCode: '996712',
                quantity: 1,
                units: 'NOS',
                rate: 2242,
                taxableValue: 2242,
                gstRate: 18,
                igstRate: 18,
                igstAmount: 403.56,
              },
            ],
          },
          {
            pageStart: 2,
            pageEnd: 2,
            docType: 'Invoice',
            invoiceNumber: 'SE/S332/2627',
            invoiceDate: '12.05.2026',
            supplierName: 'ASR SHIPPING SERVICES',
            supplierGstin: '07DRCPS8617F2ZH',
            receiverName: 'H EXPORTS',
            receiverGstin: '09AAQFK8058G1ZQ',
            taxTreatment: 'inter',
            printedInvoiceTotal: 0,
            items: [
              {
                description: 'Freight Part 1',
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
        ];
      }
      if (startPageZeroBased === 2 && chunkPageCount === 1) {
        return [
          {
            pageStart: 1,
            pageEnd: 1,
            isContinuationFromPreviousPage: true,
            docType: 'Invoice',
            invoiceNumber: 'SE/S332/2627',
            invoiceDate: '12.05.2026',
            supplierName: 'ASR SHIPPING SERVICES',
            supplierGstin: '07DRCPS8617F2ZH',
            receiverName: 'H EXPORTS',
            receiverGstin: '09AAQFK8058G1ZQ',
            taxTreatment: 'inter',
            printedTaxableTotal: 3000,
            printedIgstTotal: 540,
            printedInvoiceTotal: 3540,
            items: [
              {
                description: 'Freight Part 2',
                hsnCode: '996521',
                quantity: 1,
                units: 'NOS',
                rate: 2000,
                taxableValue: 2000,
                gstRate: 18,
                igstRate: 18,
                igstAmount: 360,
              },
            ],
          },
        ];
      }
      return [];
    },
  });

  assert.equal(adaptiveRes.pageCount, 9);
  assert.ok(seenModels.every((m) => m === 'gemini-4-hydrogen'), 'Must never silently switch models');
  assert.ok(chunkSizesCalled.includes(2) && chunkSizesCalled.includes(1), 'Must step down 5 -> 2 -> 1');
  assert.equal(adaptiveRes.invoices.length, 2);
  assert.equal(adaptiveRes.invoices[0].computedInvoiceTotal, '8241.00');
  assert.equal(adaptiveRes.invoices[0].humanVerified, false);
  assert.ok(
    !adaptiveRes.invoices[0].validationIssues.some((v) => v.code === 'DUPLICATE_INVOICE'),
    'Retrying same batchId must not flag itself as duplicate'
  );
  // Multi-page invoice SE/S332/2627 across chunk boundary merged properly (pages 2-3, 2 items, total 3540.00)
  assert.equal(adaptiveRes.invoices[1].invoiceNumber, 'SE/S332/2627');
  assert.equal(adaptiveRes.invoices[1].pageStart, 2);
  assert.equal(adaptiveRes.invoices[1].pageEnd, 3);
  assert.equal(adaptiveRes.invoices[1].items.length, 2);
  assert.equal(adaptiveRes.invoices[1].items[1].slNo, 2);
  assert.equal(adaptiveRes.invoices[1].computedInvoiceTotal, '3540.00');

  // Verify no silent model switch when fallback env/override is unset and 1-page chunk fails
  const modelsWithoutFallback: string[] = [];
  await assert.rejects(
    () =>
      processPdfBatchWithGemini({
        pdfBuffer: salesPdfBuf,
        batchId: 'batch-fail-no-fallback',
        clientId: 'client-test',
        clientName: 'ASR SHIPPING SERVICES',
        clientGstin: '07DRCPS8617F2ZH',
        category: 'sales',
        financialYear: '2026-27',
        returnPeriod: '05/2026',
        existingClientInvoices: [],
        fallbackModelOverride: '',
        sleepFn: async () => {},
        baseDelayMs: 1,
        maxJitterMs: 1,
        customChunkExtractor: async ({ model }) => {
          modelsWithoutFallback.push(model);
          throw err503;
        },
      }),
    /HTTP 503/
  );
  assert.ok(modelsWithoutFallback.every((m) => m === 'gemini-4-hydrogen'));

  // Verify configurable alternative model IS used only when explicitly set, and produces warning
  const modelsWithFallback: string[] = [];
  const fallbackRes = await processPdfBatchWithGemini({
    pdfBuffer: salesPdfBuf,
    batchId: 'batch-with-fallback',
    clientId: 'client-test',
    clientName: 'ASR SHIPPING SERVICES',
    clientGstin: '07DRCPS8617F2ZH',
    category: 'sales',
    financialYear: '2026-27',
    returnPeriod: '05/2026',
    existingClientInvoices: [],
    fallbackModelOverride: 'gemini-3-flash-preview',
    sleepFn: async () => {},
    baseDelayMs: 1,
    maxJitterMs: 1,
    customChunkExtractor: async ({ model, startPageZeroBased }) => {
      modelsWithFallback.push(model);
      if (model === 'gemini-4-hydrogen' && startPageZeroBased === 0) {
        throw err503;
      }
      return [];
    },
  });
  assert.ok(modelsWithFallback.includes('gemini-3-flash-preview'));
  assert.ok(fallbackRes.warnings.some((w) => w.includes('gemini-3-flash-preview')));

  console.log('8. Running HTTP retry protection tests (verified invoice guard)...');
  const tsxBin = path.resolve(process.cwd(), 'node_modules/.bin/tsx');
  execFileSync(tsxBin, [path.resolve(process.cwd(), 'tests/retryProtection.test.ts')], {
    stdio: 'inherit',
  });

  console.log('9. Running IMS & GSTR-2B portal reconciliation tests...');
  execFileSync(tsxBin, [path.resolve(process.cwd(), 'tests/portalReconciliation.test.ts')], {
    stdio: 'inherit',
  });

  console.log('10. Running PostgreSQL & file-storage persistence tests...');
  execFileSync(tsxBin, [path.resolve(process.cwd(), 'tests/persistence.test.ts')], {
    stdio: 'inherit',
  });

  console.log('11. Running GSTR-1 Preparation module tests...');
  execFileSync(tsxBin, [path.resolve(process.cwd(), 'tests/gstr1Module.test.ts')], {
    stdio: 'inherit',
  });

  console.log('12. Running Purchase tax resolution, 50 MB limit, chunking & progress tests...');
  execFileSync(tsxBin, [path.resolve(process.cwd(), 'tests/purchaseUxAndLimits.test.ts')], {
    stdio: 'inherit',
  });

  console.log('13. Running Bulk Invoice & Processed Data Deletion tests...');
  execFileSync(tsxBin, [path.resolve(process.cwd(), 'tests/bulkInvoiceDelete.test.ts')], {
    stdio: 'inherit',
  });

  console.log('ALL TESTS PASSED SUCCESSFULLY!');
}

run().catch((err) => {
  console.error('Test failed:', err);
  process.exit(1);
});
