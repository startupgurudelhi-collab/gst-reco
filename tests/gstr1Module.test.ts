import assert from 'node:assert/strict';
import crypto from 'node:crypto';
import fs from 'node:fs/promises';
import os from 'node:os';
import path from 'node:path';
import type { AddressInfo } from 'node:net';
import ExcelJS from 'exceljs';
import JSZip from 'jszip';
import type {
  ClientRecord,
  CreditDebitNoteRecord,
  DocumentBatch,
  ExtractedInvoice,
  Gstr1ExportRecord,
  Gstr1TemplateRecord,
  UserRecord,
} from '../src/shared/types.ts';
import {
  classifyCreditDebitNoteForGstr1,
  classifySalesInvoiceForGstr1,
  DEFAULT_GSTR1_RULES,
  formatDateGstr1,
  normalizeUqcForGstr1,
  recalculateAndValidateNote,
  resolveGstr1HsnQuantity,
  resolveGstr1PlaceOfSupply,
} from '../src/shared/gstr1Rules.ts';
import { recalculateAndValidateInvoice } from '../src/shared/gstValidator.ts';

/**
 * Builds a realistic mock Official GSTN GSTR-1 Excel Workbook Template (V2.0 structure)
 * complete with Row 1-3 summary titles & formulas, styled Row 4 official headers,
 * and untouched extra worksheets (b2ba, exp, at, exemp) to verify strict template preservation.
 */
async function buildMockOfficialGstr1TemplateBuffer(versionMarker = 'V2.0'): Promise<Buffer> {
  const wb = new ExcelJS.Workbook();
  wb.creator = `GSTN Official Template ${versionMarker}`;

  const styleHeaderRow = (ws: ExcelJS.Worksheet, headers: string[]) => {
    const r4 = ws.getRow(4);
    headers.forEach((h, idx) => {
      const cell = r4.getCell(idx + 1);
      cell.value = h;
      cell.font = { bold: true, color: { argb: 'FFFFFFFF' } };
      cell.fill = {
        type: 'pattern',
        pattern: 'solid',
        fgColor: { argb: 'FF1F4E78' },
      };
    });
  };

  // 1. b2b,sez,de
  const b2b = wb.addWorksheet('b2b,sez,de');
  b2b.getCell('A1').value = `Summary For B2B, SEZ, DE (4A, 4B, 6B, 6C) - ${versionMarker}`;
  b2b.getCell('A2').value = 'No. of Recipients';
  b2b.getCell('E2').value = 'Total Invoice Value';
  b2b.getCell('L2').value = 'Total Taxable Value';
  b2b.getCell('E3').value = { formula: 'SUM(E5:E1000)', result: 0 };
  b2b.getCell('L3').value = { formula: 'SUM(L5:L1000)', result: 0 };
  styleHeaderRow(b2b, [
    'GSTIN/UIN of Recipient',
    'Receiver Name',
    'Invoice Number',
    'Invoice date',
    'Invoice Value',
    'Place Of Supply',
    'Reverse Charge',
    'Applicable % of Tax Rate',
    'Invoice Type',
    'E-Commerce GSTIN',
    'Rate',
    'Taxable Value',
    'Cess Amount',
  ]);

  // 2. b2cl
  const b2cl = wb.addWorksheet('b2cl');
  b2cl.getCell('A1').value = `Summary For B2CL(5) - ${versionMarker}`;
  b2cl.getCell('C3').value = { formula: 'SUM(C5:C1000)', result: 0 };
  b2cl.getCell('G3').value = { formula: 'SUM(G5:G1000)', result: 0 };
  styleHeaderRow(b2cl, [
    'Invoice Number',
    'Invoice date',
    'Invoice Value',
    'Place Of Supply',
    'Applicable % of Tax Rate',
    'Rate',
    'Taxable Value',
    'Cess Amount',
    'E-Commerce GSTIN',
  ]);

  // 3. b2cs
  const b2cs = wb.addWorksheet('b2cs');
  b2cs.getCell('A1').value = `Summary For B2CS(7) - ${versionMarker}`;
  b2cs.getCell('E3').value = { formula: 'SUM(E5:E1000)', result: 0 };
  styleHeaderRow(b2cs, [
    'Type',
    'Place Of Supply',
    'Applicable % of Tax Rate',
    'Rate',
    'Taxable Value',
    'Cess Amount',
    'E-Commerce GSTIN',
  ]);

  // 4. cdnr
  const cdnr = wb.addWorksheet('cdnr');
  cdnr.getCell('A1').value = `Summary For CDNR(9B) - ${versionMarker}`;
  cdnr.getCell('I3').value = { formula: 'SUM(I5:I1000)', result: 0 };
  cdnr.getCell('L3').value = { formula: 'SUM(L5:L1000)', result: 0 };
  styleHeaderRow(cdnr, [
    'GSTIN/UIN of Recipient',
    'Receiver Name',
    'Note Number',
    'Note Date',
    'Note Type',
    'Place Of Supply',
    'Reverse Charge',
    'Note Supply Type',
    'Note Value',
    'Applicable % of Tax Rate',
    'Rate',
    'Taxable Value',
    'Cess Amount',
  ]);

  // 5. cdnur
  const cdnur = wb.addWorksheet('cdnur');
  cdnur.getCell('A1').value = `Summary For CDNUR(9B) - ${versionMarker}`;
  cdnur.getCell('F3').value = { formula: 'SUM(F5:F1000)', result: 0 };
  cdnur.getCell('I3').value = { formula: 'SUM(I5:I1000)', result: 0 };
  styleHeaderRow(cdnur, [
    'UR Type',
    'Note Number',
    'Note Date',
    'Note Type',
    'Place Of Supply',
    'Note Value',
    'Applicable % of Tax Rate',
    'Rate',
    'Taxable Value',
    'Cess Amount',
  ]);

  // 6. hsn
  const hsn = wb.addWorksheet('hsn');
  hsn.getCell('A1').value = `Summary For HSN(12) - ${versionMarker}`;
  hsn.getCell('E3').value = { formula: 'SUM(E5:E1000)', result: 0 };
  hsn.getCell('G3').value = { formula: 'SUM(G5:G1000)', result: 0 };
  styleHeaderRow(hsn, [
    'HSN',
    'Description',
    'UQC',
    'Total Quantity',
    'Total Value',
    'Rate',
    'Taxable Value',
    'Integrated Tax Amount',
    'Central Tax Amount',
    'State/UT Tax Amount',
    'Cess Amount',
  ]);

  // 7. docs
  const docs = wb.addWorksheet('docs');
  docs.getCell('A1').value = `Summary of documents issued during the tax period (13) - ${versionMarker}`;
  docs.getCell('D3').value = { formula: 'SUM(D5:D1000)', result: 0 };
  styleHeaderRow(docs, [
    'Nature of Document',
    'Sr. No. From',
    'Sr. No. To',
    'Total Number',
    'Cancelled',
  ]);

  // Untouched official extra worksheets (must remain completely preserved & untouched)
  for (const extraName of ['b2ba', 'exp', 'at', 'exemp']) {
    const ws = wb.addWorksheet(extraName);
    ws.getCell('A1').value = `Official Untouched Sheet ${extraName.toUpperCase()} (${versionMarker})`;
    ws.getCell('B3').value = { formula: 'SUM(B5:B100)', result: 0 };
    ws.getRow(4).values = ['Sentinel Header 1', 'Sentinel Header 2'];
  }

  return Buffer.from(await wb.xlsx.writeBuffer());
}

async function buildInvalidGstr1TemplateBuffer(): Promise<Buffer> {
  const wb = new ExcelJS.Workbook();
  const s1 = wb.addWorksheet('Sheet1');
  s1.addRow(['Random Header 1', 'Random Header 2']);
  const b2b = wb.addWorksheet('b2b,sez,de');
  b2b.getRow(4).values = ['GSTIN/UIN of Recipient', 'Invoice Number']; // Missing mandatory columns
  return Buffer.from(await wb.xlsx.writeBuffer());
}

const OFFICIAL_21_SHEET_NAMES = [
  'Help Instructions',
  'b2b,sez,de',
  'b2cl',
  'b2cs',
  'cdnr',
  'cdnur',
  'exp',
  'at',
  'atadj',
  'exemp',
  'hsn',
  'docs',
  'eco',
  'b2ba',
  'b2cla',
  'b2csa',
  'cdnra',
  'cdnura',
  'expa',
  'ata',
  'Master',
] as const;

const X14_VALIDATION_SNIPPET =
  '<extLst><ext uri="{CCE6A557-97BC-4b89-ADB6-D9C93CAAB3DF}" xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main">' +
  '<x14:dataValidations count="1"><x14:dataValidation type="list" allowBlank="1" showInputMessage="1" showErrorMessage="1">' +
  '<x14:formula1><xm:f xmlns:xm="http://schemas.microsoft.com/office/excel/2006/main">Master!$A$2:$A$38</xm:f></x14:formula1>' +
  '<xm:sqref xmlns:xm="http://schemas.microsoft.com/office/excel/2006/main">F5:F1000</xm:sqref>' +
  '</x14:dataValidation></x14:dataValidations></ext></extLst>';

/**
 * Builds a high-fidelity 21-worksheet Official GSTN GSTR-1 V2.0 workbook binary containing:
 * - All 21 official worksheets (single "hsn" sheet + hidden "Master" sheet)
 * - Merged cells on Row 1, Row 3 summary formulas with stale cached sample values
 * - Pre-populated GSTN sample rows on Rows 5-8 across ALL 7 supported sheets (including optional fields)
 * - Cross-sheet <extLst>/<x14:dataValidations> blocks and xl/calcChain.xml
 */
async function buildOfficial21SheetGstr1TemplateBuffer(options?: {
  receiverNameHeader?: string;
}): Promise<Buffer> {
  const wb = new ExcelJS.Workbook();
  wb.creator = 'GSTN Official Template V2.0 (21-sheet)';
  const receiverHeader = options?.receiverNameHeader || 'Receiver Name';

  const styleHeaderRow = (ws: ExcelJS.Worksheet, headers: string[]) => {
    ws.mergeCells('A1:D1');
    const r4 = ws.getRow(4);
    headers.forEach((h, idx) => {
      const cell = r4.getCell(idx + 1);
      cell.value = h;
      cell.font = { bold: true, color: { argb: 'FFFFFFFF' } };
      cell.fill = {
        type: 'pattern',
        pattern: 'solid',
        fgColor: { argb: 'FF1F4E78' },
      };
    });
  };

  for (const name of OFFICIAL_21_SHEET_NAMES) {
    const ws = wb.addWorksheet(name, name === 'Master' ? { state: 'hidden' } : undefined);
    ws.getCell('A1').value = `Official GSTN V2.0 — ${name}`;

    if (name === 'b2b,sez,de') {
      ws.getCell('E3').value = { formula: 'SUM(E5:E1000)', result: 999999 };
      ws.getCell('L3').value = { formula: 'SUM(L5:L1000)', result: 888888 };
      styleHeaderRow(ws, [
        'GSTIN/UIN of Recipient',
        receiverHeader,
        'Invoice Number',
        'Invoice date',
        'Invoice Value',
        'Place Of Supply',
        'Reverse Charge',
        'Applicable % of Tax Rate',
        'Invoice Type',
        'E-Commerce GSTIN',
        'Rate',
        'Taxable Value',
        'Cess Amount',
      ]);
      for (let r = 5; r <= 8; r++) {
        const row = ws.getRow(r);
        row.values = [
          `27SAMPLE000${r}Z5`,
          `SAMPLE BUYER ${r}`,
          `SAMPLE-B2B-${r}`,
          '01-Apr-2025',
          11800,
          '27-Maharashtra',
          'N',
          65, // sample optional Applicable % that MUST be cleared when blank!
          'Regular B2B',
          '27ECOMM0000A1Z5', // sample optional E-Com GSTIN that MUST be cleared when blank!
          18,
          10000,
          50,
        ];
        row.getCell(5).numFmt = '#,##0.00';
        row.getCell(12).numFmt = '#,##0.00';
      }
    } else if (name === 'b2cl') {
      ws.getCell('C3').value = { formula: 'SUM(C5:C1000)', result: 777777 };
      styleHeaderRow(ws, [
        'Invoice Number',
        'Invoice date',
        'Invoice Value',
        'Place Of Supply',
        'Applicable % of Tax Rate',
        'Rate',
        'Taxable Value',
        'Cess Amount',
        'E-Commerce GSTIN',
      ]);
      for (let r = 5; r <= 8; r++) {
        ws.getRow(r).values = [
          `SAMPLE-B2CL-${r}`,
          '02-Apr-2025',
          300000,
          '27-Maharashtra',
          65,
          18,
          254237.29,
          0,
          '27ECOMM0000A1Z5',
        ];
      }
    } else if (name === 'b2cs') {
      ws.getCell('E3').value = { formula: 'SUM(E5:E1000)', result: 666666 };
      styleHeaderRow(ws, [
        'Type',
        'Place Of Supply',
        'Applicable % of Tax Rate',
        'Rate',
        'Taxable Value',
        'Cess Amount',
        'E-Commerce GSTIN',
      ]);
      for (let r = 5; r <= 8; r++) {
        ws.getRow(r).values = ['E', '27-Maharashtra', 65, 18, 50000, 0, '27ECOMM0000A1Z5'];
      }
    } else if (name === 'cdnr') {
      ws.getCell('I3').value = { formula: 'SUM(I5:I1000)', result: 555555 };
      styleHeaderRow(ws, [
        'GSTIN/UIN of Recipient',
        receiverHeader,
        'Note Number',
        'Note Date',
        'Note Type',
        'Place Of Supply',
        'Reverse Charge',
        'Note Supply Type',
        'Note Value',
        'Applicable % of Tax Rate',
        'Rate',
        'Taxable Value',
        'Cess Amount',
      ]);
      for (let r = 5; r <= 8; r++) {
        ws.getRow(r).values = [
          `27SAMPLE000${r}Z5`,
          `SAMPLE CDN BUYER ${r}`,
          `SAMPLE-CN-${r}`,
          '03-Apr-2025',
          'C',
          '27-Maharashtra',
          'N',
          'Regular B2B',
          5900,
          65,
          18,
          5000,
          0,
        ];
      }
    } else if (name === 'cdnur') {
      ws.getCell('F3').value = { formula: 'SUM(F5:F1000)', result: 444444 };
      styleHeaderRow(ws, [
        'UR Type',
        'Note Number',
        'Note Date',
        'Note Type',
        'Place Of Supply',
        'Note Value',
        'Applicable % of Tax Rate',
        'Rate',
        'Taxable Value',
        'Cess Amount',
      ]);
      for (let r = 5; r <= 8; r++) {
        ws.getRow(r).values = [
          'B2CL',
          `SAMPLE-CDNUR-${r}`,
          '04-Apr-2025',
          'D',
          '27-Maharashtra',
          150000,
          65,
          18,
          127118.64,
          0,
        ];
      }
    } else if (name === 'hsn') {
      ws.getCell('E3').value = { formula: 'SUM(E5:E1000)', result: 333333 };
      styleHeaderRow(ws, [
        'HSN',
        'Description',
        'UQC',
        'Total Quantity',
        'Total Value',
        'Rate',
        'Taxable Value',
        'Integrated Tax Amount',
        'Central Tax Amount',
        'State/UT Tax Amount',
        'Cess Amount',
      ]);
      for (let r = 5; r <= 8; r++) {
        ws.getRow(r).values = [
          '999999',
          `SAMPLE HSN ${r}`,
          'NOS-NUMBERS',
          10,
          11800,
          18,
          10000,
          1800,
          0,
          0,
          0,
        ];
      }
    } else if (name === 'docs') {
      ws.getCell('D3').value = { formula: 'SUM(D5:D1000)', result: 222222 };
      styleHeaderRow(ws, [
        'Nature of Document',
        'Sr. No. From',
        'Sr. No. To',
        'Total Number',
        'Cancelled',
      ]);
      for (let r = 5; r <= 7; r++) {
        ws.getRow(r).values = ['Invoices for outward supply', `SAMP-00${r}`, `SAMP-01${r}`, 10, 1];
      }
    } else if (name === 'Master') {
      ws.getRow(1).values = ['States', 'Invoice Types'];
      ws.getRow(2).values = ['07-Delhi', 'Regular B2B'];
      ws.getRow(3).values = ['09-Uttar Pradesh', 'SEZ supplies with payment'];
    } else {
      ws.getCell('B3').value = { formula: 'SUM(B5:B100)', result: 0 };
      ws.getRow(4).values = [`Untouched ${name} Col1`, `Untouched ${name} Col2`];
      ws.getRow(5).values = [`KEEP-UNTOUCHED-${name}`, 42];
    }
  }

  const baseBuf = Buffer.from(await wb.xlsx.writeBuffer());
  // Inject realistic OOXML <extLst>/<x14:dataValidations> + xl/calcChain.xml directly into ZIP
  const zip = await JSZip.loadAsync(baseBuf);
  const { inspectXlsxOoxmlStructure } = await import('../src/server/gstr1OoxmlPatcher.ts');
  const info = await inspectXlsxOoxmlStructure(baseBuf);

  for (const sheetName of ['b2b,sez,de', 'cdnr', 'hsn', 'docs']) {
    const targetPath = info.sheetPathsByName.get(sheetName)!;
    const xml = await zip.file(targetPath)!.async('string');
    const injected = xml.replace('</worksheet>', `${X14_VALIDATION_SNIPPET}</worksheet>`);
    zip.file(targetPath, injected);
  }

  // Add a realistic xl/calcChain.xml and register it in [Content_Types].xml & workbook.xml.rels
  zip.file('xl/calcChain.xml', '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><calcChain xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><c r="E3" i="2"/></calcChain>');
  const ctXml = await zip.file('[Content_Types].xml')!.async('string');
  zip.file(
    '[Content_Types].xml',
    ctXml.replace(
      '</Types>',
      '<Override PartName="/xl/calcChain.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.calcChain+xml"/></Types>'
    )
  );
  const relsXml = await zip.file('xl/_rels/workbook.xml.rels')!.async('string');
  zip.file(
    'xl/_rels/workbook.xml.rels',
    relsXml.replace(
      '</Relationships>',
      '<Relationship Id="rIdCalcChainTest" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/calcChain" Target="calcChain.xml"/></Relationships>'
    )
  );

  return zip.generateAsync({ type: 'nodebuffer', compression: 'DEFLATE' });
}

function makeSalesInvoice(
  client: ClientRecord,
  overrides: Partial<ExtractedInvoice>
): ExtractedInvoice {
  const now = '2026-10-15T10:00:00.000Z';
  const base: ExtractedInvoice = {
    id: crypto.randomUUID(),
    batchId: 'batch-sales-1',
    clientId: client.id,
    category: 'sales',
    financialYear: '2026-27',
    returnPeriod: '10/2026',
    pageStart: 1,
    pageEnd: 1,
    docType: 'Invoice',
    invoiceNumber: 'INV-001',
    normalizedInvoiceNo: 'INV001',
    invoiceDate: '2026-10-05',
    supplierName: client.name,
    supplierGstin: client.gstin,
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
    reviewStatus: 'Verified',
    humanVerified: true,
    createdAt: now,
    updatedAt: now,
    ...overrides,
  };
  return recalculateAndValidateInvoice(base);
}

function makeCreditDebitNote(
  client: ClientRecord,
  overrides: Partial<CreditDebitNoteRecord>
): CreditDebitNoteRecord {
  const now = '2026-10-15T10:00:00.000Z';
  const base: CreditDebitNoteRecord = {
    id: crypto.randomUUID(),
    batchId: 'batch-note-1',
    clientId: client.id,
    noteType: 'Credit Note',
    financialYear: '2026-27',
    returnPeriod: '10/2026',
    pageStart: 1,
    pageEnd: 1,
    noteNumber: 'CN-001',
    normalizedNoteNo: 'CN001',
    noteDate: '2026-10-12',
    originalInvoiceNumber: 'ASR-101',
    originalInvoiceDate: '2026-10-05',
    noteReason: 'Rate difference',
    supplierName: client.name,
    supplierGstin: client.gstin,
    receiverName: 'KS EXPORT',
    receiverGstin: '09AAQFK8058G1ZQ',
    placeOfSupply: '09',
    supplyClassification: 'auto',
    taxTreatment: 'inter',
    reverseCharge: false,
    preGst: false,
    additionalCharges: '0.00',
    discountTotal: '0.00',
    roundOff: '0.00',
    aiTaxableTotal: '0.00',
    aiCgstTotal: '0.00',
    aiSgstTotal: '0.00',
    aiIgstTotal: '0.00',
    aiCessTotal: '0.00',
    aiNoteTotal: '0.00',
    computedTaxableTotal: '0.00',
    computedCgstTotal: '0.00',
    computedSgstTotal: '0.00',
    computedIgstTotal: '0.00',
    computedCessTotal: '0.00',
    computedNoteTotal: '0.00',
    items: [],
    validationIssues: [],
    reviewStatus: 'Verified',
    humanVerified: true,
    createdAt: now,
    updatedAt: now,
    ...overrides,
  };
  return recalculateAndValidateNote(base);
}

async function runGstr1ModuleTests() {
  const tmpRoot = await fs.mkdtemp(path.join(os.tmpdir(), 'legomark-gstr1-'));
  const tmpDataDir = path.join(tmpRoot, 'data');
  const tmpStorageDir = path.join(tmpRoot, 'storage');

  process.env.DATA_DIR = tmpDataDir;
  process.env.STORAGE_DIR = tmpStorageDir;
  process.env.DISABLE_AUTO_START = '1';
  process.env.SUPER_ADMIN_EMAIL = 'admin@gstr1.test';
  process.env.SUPER_ADMIN_PASSWORD = 'AdminPassword#2026';

  let httpServer: import('http').Server | null = null;

  try {
    const [{ validateGstr1TemplateBuffer }, { previewAndValidateGstr1 }] = await Promise.all([
      import('../src/server/gstr1Template.ts'),
      import('../src/server/gstr1Converter.ts'),
    ]);

    // -------------------------------------------------------------------------
    // PART A: Pure unit tests for effective-date rules, POS, UQC, & validation
    // -------------------------------------------------------------------------
    assert.equal(formatDateGstr1('2026-10-05'), '05-Oct-2026');
    assert.equal(resolveGstr1PlaceOfSupply('09')?.formatted, '09-Uttar Pradesh');
    assert.equal(resolveGstr1PlaceOfSupply('Delhi')?.formatted, '07-Delhi');
    assert.equal(normalizeUqcForGstr1('NOS', '996712'), 'NOS-NUMBERS', 'Valid NOS on SAC 99* must be preserved as NOS-NUMBERS');
    assert.equal(normalizeUqcForGstr1('', '996712'), 'NOS-NUMBERS', 'Blank UQC must default to NOS-NUMBERS');
    assert.equal(normalizeUqcForGstr1(null, '996712'), 'NOS-NUMBERS', 'Null UQC must default to NOS-NUMBERS');
    assert.equal(normalizeUqcForGstr1(undefined, '848180'), 'NOS-NUMBERS', 'Undefined UQC must default to NOS-NUMBERS');
    assert.equal(normalizeUqcForGstr1('N/A', '996712'), 'NOS-NUMBERS', 'Unavailable UQC must default to NOS-NUMBERS');
    assert.equal(normalizeUqcForGstr1('PCS', '850440'), 'PCS-PIECES');
    assert.equal(normalizeUqcForGstr1('KGS', '720810'), 'KGS-KILOGRAMS');
    assert.equal(normalizeUqcForGstr1('NA', '996712'), 'NA', 'Explicit valid NA must remain preserved');
    assert.equal(resolveGstr1HsnQuantity(undefined).toNumber(), 1);
    assert.equal(resolveGstr1HsnQuantity(null).toNumber(), 1);
    assert.equal(resolveGstr1HsnQuantity('').toNumber(), 1);
    assert.equal(resolveGstr1HsnQuantity('   ').toNumber(), 1);
    assert.equal(resolveGstr1HsnQuantity('-').toNumber(), 1);
    assert.equal(resolveGstr1HsnQuantity('0').toNumber(), 0, 'Recorded 0 quantity must remain 0');
    assert.equal(resolveGstr1HsnQuantity(0).toNumber(), 0, 'Numeric 0 quantity must remain 0');
    assert.equal(resolveGstr1HsnQuantity('0.00').toNumber(), 0, 'Zero decimal quantity must remain 0');
    assert.equal(resolveGstr1HsnQuantity('2.5').toNumber(), 2.5);

    const unitClient: ClientRecord = {
      id: 'unit-client-1',
      name: 'ASR SHIPPING SERVICES',
      gstin: '07DRCPS8617F2ZH',
      stateCode: '07',
      defaultFinancialYear: '2026-27',
      defaultReturnPeriod: '10/2026',
      createdBy: 'u1',
      createdAt: '',
      updatedAt: '',
    };

    // Test 2: Effective-date B2CL vs B2CS threshold (₹2.5L before 2024-08-01 vs ₹1L from 2024-08-01)
    const preAugUnregInter = makeSalesInvoice(unitClient, {
      invoiceNumber: 'B2C-PRE-AUG',
      invoiceDate: '2024-07-15',
      receiverName: 'WALKIN CUSTOMER UP',
      receiverGstin: '',
      placeOfSupply: '09',
      taxTreatment: 'inter',
      aiTaxableTotal: '127118.64',
      aiIgstTotal: '22881.36',
      aiInvoiceTotal: '150000.00',
      items: [
        {
          id: 'b2c-pre-1', slNo: 1, description: 'Machinery Part', hsnCode: '847989',
          quantity: '1', units: 'NOS', rate: '127118.64', discount: '0',
          taxableValue: '127118.64', gstRate: '18', cgstRate: '0', cgstAmount: '0',
          sgstRate: '0', sgstAmount: '0', igstRate: '18', igstAmount: '22881.36',
          cessAmount: '0', lineTotal: '150000.00',
        },
      ],
    });
    const preAugClass = classifySalesInvoiceForGstr1(
      preAugUnregInter,
      unitClient.stateCode,
      DEFAULT_GSTR1_RULES
    );
    assert.equal(
      preAugClass.bucket,
      'b2cs',
      '₹1.5L inter-state B2C dated 2024-07-15 must be B2CS (under ₹2.5L rule)'
    );

    const postAugUnregInter = makeSalesInvoice(unitClient, {
      ...preAugUnregInter,
      id: crypto.randomUUID(),
      invoiceNumber: 'B2C-POST-AUG',
      invoiceDate: '2024-08-15',
    });
    const postAugClass = classifySalesInvoiceForGstr1(
      postAugUnregInter,
      unitClient.stateCode,
      DEFAULT_GSTR1_RULES
    );
    assert.equal(
      postAugClass.bucket,
      'b2cl',
      '₹1.5L inter-state B2C dated 2024-08-15 must be B2CL (over ₹1L Notification 12/2024 rule)'
    );

    // Test 7 & 8: Missing mandatory fields, unverified exclusion, and duplicate blocking
    const missingHsnInv = makeSalesInvoice(unitClient, {
      invoiceNumber: 'ERR-NO-HSN',
      receiverGstin: '09AAQFK8058G1ZQ',
      placeOfSupply: '09',
      taxTreatment: 'inter',
      items: [
        {
          id: 'err-hsn-1', slNo: 1, description: 'Unmapped Item', hsnCode: '',
          quantity: '1', units: 'NOS', rate: '1000', discount: '0',
          taxableValue: '1000', gstRate: '18', cgstRate: '0', cgstAmount: '0',
          sgstRate: '0', sgstAmount: '0', igstRate: '18', igstAmount: '180',
          cessAmount: '0', lineTotal: '1180',
        },
      ],
    });
    const unverifiedInv = makeSalesInvoice(unitClient, {
      invoiceNumber: 'UNVER-001',
      humanVerified: false,
      reviewStatus: 'Needs Review',
      items: [
        {
          id: 'unv-1', slNo: 1, description: 'Agency', hsnCode: '996712',
          quantity: '1', units: 'NOS', rate: '1000', discount: '0',
          taxableValue: '1000', gstRate: '18', cgstRate: '0', cgstAmount: '0',
          sgstRate: '0', sgstAmount: '0', igstRate: '18', igstAmount: '180',
          cessAmount: '0', lineTotal: '1180',
        },
      ],
    });
    const posMismatchInv = makeSalesInvoice(unitClient, {
      invoiceNumber: 'POS-MISMATCH-1',
      receiverGstin: '07AAFCT5406M1Z3',
      placeOfSupply: '07', // Same state as 07DRCPS... but marked IGST inter-state!
      taxTreatment: 'inter',
      items: [
        {
          id: 'pm-1', slNo: 1, description: 'Freight', hsnCode: '996712',
          quantity: '1', units: 'NOS', rate: '1000', discount: '0',
          taxableValue: '1000', gstRate: '18', cgstRate: '0', cgstAmount: '0',
          sgstRate: '0', sgstAmount: '0', igstRate: '18', igstAmount: '180',
          cessAmount: '0', lineTotal: '1180',
        },
      ],
    });
    const dupInvA = makeSalesInvoice(unitClient, {
      invoiceNumber: 'DUP-100',
      items: [
        {
          id: 'da-1', slNo: 1, description: 'Goods', hsnCode: '847989',
          quantity: '1', units: 'NOS', rate: '1000', discount: '0',
          taxableValue: '1000', gstRate: '18', cgstRate: '0', cgstAmount: '0',
          sgstRate: '0', sgstAmount: '0', igstRate: '18', igstAmount: '180',
          cessAmount: '0', lineTotal: '1180',
        },
      ],
    });
    const dupInvB = makeSalesInvoice(unitClient, {
      ...dupInvA,
      id: crypto.randomUUID(),
      items: [{ ...dupInvA.items[0], id: 'db-1' }],
    });
    const dupNoteA = makeCreditDebitNote(unitClient, {
      noteNumber: 'CN-DUP-1',
      items: [
        {
          id: 'dna-1', slNo: 1, description: 'Refund', hsnCode: '996712',
          quantity: '1', units: 'NOS', rate: '500', discount: '0',
          taxableValue: '500', gstRate: '18', cgstRate: '0', cgstAmount: '0',
          sgstRate: '0', sgstAmount: '0', igstRate: '18', igstAmount: '90',
          cessAmount: '0', lineTotal: '590',
        },
      ],
    });
    const dupNoteB = makeCreditDebitNote(unitClient, {
      ...dupNoteA,
      id: crypto.randomUUID(),
      items: [{ ...dupNoteA.items[0], id: 'dnb-1' }],
    });

    const badPreview = previewAndValidateGstr1({
      client: unitClient,
      salesInvoices: [missingHsnInv, unverifiedInv, posMismatchInv, dupInvA, dupInvB],
      creditDebitNotes: [dupNoteA, dupNoteB],
      activeTemplate: null,
    });
    assert.equal(badPreview.summary.canExport, false);
    assert.ok(badPreview.summary.blockingErrors.some((e) => e.code === 'NO_ACTIVE_TEMPLATE'));
    assert.ok(badPreview.summary.blockingErrors.some((e) => e.code === 'MISSING_HSN'));
    assert.ok(badPreview.summary.blockingErrors.some((e) => e.code === 'POS_TAX_MISMATCH'));
    assert.ok(badPreview.summary.blockingErrors.some((e) => e.code === 'DUPLICATE_INVOICE_NUMBER'));
    assert.ok(badPreview.summary.blockingErrors.some((e) => e.code === 'DUPLICATE_NOTE_NUMBER'));
    assert.equal(badPreview.summary.excludedInvoices, 1);

    // Also validate Credit/Debit Note classification unit checks
    const cdnrCheck = classifyCreditDebitNoteForGstr1(
      dupNoteA,
      unitClient.stateCode,
      DEFAULT_GSTR1_RULES
    );
    assert.equal(cdnrCheck.bucket, 'cdnr');
    const cdnurNote = makeCreditDebitNote(unitClient, {
      noteType: 'Debit Note',
      noteNumber: 'DN-UR-1',
      noteDate: '2026-10-14',
      receiverName: 'BIG UNREG BUYER',
      receiverGstin: '',
      placeOfSupply: '09',
      taxTreatment: 'inter',
      supplyClassification: 'B2CL',
      items: [
        {
          id: 'dnur-1', slNo: 1, description: 'Machinery', hsnCode: '847989',
          quantity: '1', units: 'NOS', rate: '120000', discount: '0',
          taxableValue: '120000', gstRate: '18', cgstRate: '0', cgstAmount: '0',
          sgstRate: '0', sgstAmount: '0', igstRate: '18', igstAmount: '21600',
          cessAmount: '0', lineTotal: '141600',
        },
      ],
    });
    const cdnurCheck = classifyCreditDebitNoteForGstr1(
      cdnurNote,
      unitClient.stateCode,
      DEFAULT_GSTR1_RULES
    );
    assert.equal(cdnurCheck.bucket, 'cdnur');
    assert.equal(cdnurCheck.urType, 'B2CL');

    // Template validator unit check
    const validTplV20Buf = await buildMockOfficialGstr1TemplateBuffer('V2.0');
    const validTplV21Buf = await buildMockOfficialGstr1TemplateBuffer('V2.1');
    const invalidTplBuf = await buildInvalidGstr1TemplateBuffer();

    const invalidValidation = await validateGstr1TemplateBuffer(invalidTplBuf, 'Broken.xlsx');
    assert.equal(invalidValidation.valid, false);
    assert.ok(invalidValidation.errors.length >= 5, 'Invalid template must report missing sheets & columns');

    const validValidation = await validateGstr1TemplateBuffer(
      validTplV20Buf,
      'GSTR1_Excel_Workbook_Template_V2.0.xlsx'
    );
    assert.equal(validValidation.valid, true);
    assert.equal(validValidation.validatedSheets.length, 7);
    assert.equal(validValidation.detectedVersion, 'V2.0');

    // Verify official GSTN V2.0 alternate header wording (Rate (%), Cess, Note/Refund Voucher, Name of Recipient, asterisks)
    const altWb = new ExcelJS.Workbook();
    altWb.addWorksheet('b2b,sez,de').getRow(4).values = [
      'GSTIN/UIN of Recipient*', 'Name of Recipient', 'Invoice Number*', 'Invoice Date*',
      'Invoice Value*', 'Place of Supply (POS)*', 'Reverse Charge*', 'Invoice Type',
      'E-Commerce GSTIN', 'Rate (%)*', 'Taxable Value*', 'Cess (₹)',
    ];
    altWb.addWorksheet('b2cl').getRow(4).values = [
      'Invoice Number*', 'Invoice Date*', 'Invoice Value*', 'Place of Supply*',
      'Rate (%)', 'Taxable Value*', 'Cess', 'E-Commerce GSTIN',
    ];
    altWb.addWorksheet('b2cs').getRow(4).values = [
      'Type*', 'Place of Supply*', 'Rate (%)', 'Taxable Value*', 'Cess', 'E-Commerce GSTIN',
    ];
    altWb.addWorksheet('cdnr').getRow(4).values = [
      'GSTIN/UIN of Recipient*', 'Name of Recipient', 'Note/Refund Voucher Number*',
      'Note/Refund Voucher Date*', 'Document Type*', 'Place of Supply*',
      'Note/Refund Voucher Value*', 'Rate (%)', 'Taxable Value*', 'Cess',
    ];
    altWb.addWorksheet('cdnur').getRow(4).values = [
      'UR Type*', 'Note/Refund Voucher Number*', 'Note/Refund Voucher Date*',
      'Document Type*', 'Place of Supply*', 'Note/Refund Voucher Value*',
      'Rate (%)', 'Taxable Value*', 'Cess',
    ];
    altWb.addWorksheet('hsn').getRow(4).values = [
      'HSN', 'Description', 'UQC', 'Total Quantity', 'Total Value',
      'Rate (%)', 'Total Taxable Value', 'Integrated Tax (IGST)', 'Central Tax (CGST)',
      'State/UT Tax (SGST/UTGST)', 'Cess',
    ];
    altWb.addWorksheet('docs').getRow(4).values = [
      'Nature of Document', 'Sr. No. From', 'Sr. No. To', 'Total Number', 'Cancelled',
    ];
    const altValidation = await validateGstr1TemplateBuffer(
      Buffer.from(await altWb.xlsx.writeBuffer()),
      'GSTR1_Excel_Workbook_Template_V2.0.xlsx'
    );
    assert.equal(altValidation.valid, true, `Alternate V2.0 headers should pass: ${altValidation.errors.join('; ')}`);
    assert.equal(altValidation.validatedSheets.length, 7);

    // -------------------------------------------------------------------------
    // PART B: Full HTTP API end-to-end tests + ExcelJS workbook verification
    // -------------------------------------------------------------------------
    const [{ app }, storage, auth] = await Promise.all([
      import('../server.ts'),
      import('../src/server/storage.ts'),
      import('../src/server/auth.ts'),
    ]);

    await storage.initializeStorage();
    await auth.syncEnvSuperAdminIfConfigured();

    httpServer = app.listen(0, '127.0.0.1');
    await new Promise<void>((resolve) => httpServer!.once('listening', resolve));
    const port = (httpServer.address() as AddressInfo).port;
    const baseUrl = `http://127.0.0.1:${port}`;

    const login = async (email: string, password: string) => {
      const res = await fetch(`${baseUrl}/api/auth/login`, {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({ email, password }),
      });
      assert.equal(res.status, 200);
      return (await res.json()) as { token: string; user: UserRecord };
    };

    const admin = await login('admin@gstr1.test', 'AdminPassword#2026');

    // Create 2 clients to test multi-client isolation
    const c1Res = await fetch(`${baseUrl}/api/clients`, {
      method: 'POST',
      headers: { 'Content-Type': 'application/json', Authorization: `Bearer ${admin.token}` },
      body: JSON.stringify({
        name: 'ASR SHIPPING SERVICES',
        gstin: '07DRCPS8617F2ZH',
        defaultFinancialYear: '2026-27',
        defaultReturnPeriod: '10/2026',
      }),
    });
    assert.equal(c1Res.status, 201);
    const { client: client1 } = (await c1Res.json()) as { client: ClientRecord };

    const c2Res = await fetch(`${baseUrl}/api/clients`, {
      method: 'POST',
      headers: { 'Content-Type': 'application/json', Authorization: `Bearer ${admin.token}` },
      body: JSON.stringify({
        name: 'OTHER ISOLATED CLIENT',
        gstin: '27AAACO1234A1Z5',
        defaultFinancialYear: '2026-27',
        defaultReturnPeriod: '10/2026',
      }),
    });
    assert.equal(c2Res.status, 201);
    const { client: client2 } = (await c2Res.json()) as { client: ClientRecord };

    // Create staff assigned ONLY to client1
    const staffCreateRes = await fetch(`${baseUrl}/api/staff`, {
      method: 'POST',
      headers: { 'Content-Type': 'application/json', Authorization: `Bearer ${admin.token}` },
      body: JSON.stringify({
        name: 'GSTR1 Staff',
        email: 'staff@gstr1.test',
        password: 'StaffPassword#2026',
        assignedClientIds: [client1.id],
      }),
    });
    assert.equal(staffCreateRes.status, 201);
    const staff = await login('staff@gstr1.test', 'StaffPassword#2026');

    // Test 11a: Staff MUST get 403 on Master Admin template management routes
    const staffTplList = await fetch(`${baseUrl}/api/admin/gstr1/templates`, {
      headers: { Authorization: `Bearer ${staff.token}` },
    });
    assert.equal(staffTplList.status, 403, 'Staff must not access admin GSTR-1 templates list');

    const staffTplForm = new FormData();
    staffTplForm.append(
      'file',
      new Blob([new Uint8Array(validTplV20Buf)], {
        type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
      }),
      'GSTR1_Excel_Workbook_Template_V2.0.xlsx'
    );
    const staffTplUpload = await fetch(`${baseUrl}/api/admin/gstr1/templates/upload`, {
      method: 'POST',
      headers: { Authorization: `Bearer ${staff.token}` },
      body: staffTplForm,
    });
    assert.equal(staffTplUpload.status, 403, 'Staff must not upload GSTR-1 templates');

    // Test 9: Incomplete workbook uploads as a blocked Draft and MUST be rejected on activation with detailed validationErrors
    const badTplForm = new FormData();
    badTplForm.append(
      'file',
      new Blob([new Uint8Array(invalidTplBuf)], {
        type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
      }),
      'Invalid_Template.xlsx'
    );
    const badTplRes = await fetch(`${baseUrl}/api/admin/gstr1/templates/upload`, {
      method: 'POST',
      headers: { Authorization: `Bearer ${admin.token}` },
      body: badTplForm,
    });
    assert.equal(badTplRes.status, 201, 'Valid .xlsx uploads as inspectable draft even when incomplete');
    const badTplUploadJson = (await badTplRes.json()) as {
      template: Gstr1TemplateRecord;
      validation: { valid: boolean; errors: string[] };
    };
    assert.equal(badTplUploadJson.template.status, 'draft');
    assert.equal(badTplUploadJson.validation.valid, false);
    assert.ok(badTplUploadJson.validation.errors.length >= 5);

    const badActivateRes = await fetch(
      `${baseUrl}/api/admin/gstr1/templates/${badTplUploadJson.template.id}/activate`,
      {
        method: 'POST',
        headers: { Authorization: `Bearer ${admin.token}` },
      }
    );
    assert.equal(badActivateRes.status, 400, 'Blocked draft template must never activate');
    const badActivateJson = (await badActivateRes.json()) as { validationErrors?: string[] };
    assert.ok(
      Array.isArray(badActivateJson.validationErrors) && badActivateJson.validationErrors.length >= 5
    );

    // Upload valid official GSTR-1 V2.0 template as Master Admin (always stages as Draft first, then explicitly activate)
    const v20Form = new FormData();
    v20Form.append(
      'file',
      new Blob([new Uint8Array(validTplV20Buf)], {
        type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
      }),
      'GSTR1_Excel_Workbook_Template_V2.0.xlsx'
    );
    v20Form.append('version', 'V2.0');
    v20Form.append('activate', 'true'); // Server MUST ignore activate=true and stage as Draft!
    const v20Res = await fetch(`${baseUrl}/api/admin/gstr1/templates/upload`, {
      method: 'POST',
      headers: { Authorization: `Bearer ${admin.token}` },
      body: v20Form,
    });
    assert.equal(v20Res.status, 201);
    const { template: tplV20Draft } = (await v20Res.json()) as { template: Gstr1TemplateRecord };
    assert.equal(tplV20Draft.status, 'draft', 'Uploaded template must always start as draft');
    assert.equal(tplV20Draft.version, 'V2.0');

    const v20ActRes = await fetch(
      `${baseUrl}/api/admin/gstr1/templates/${tplV20Draft.id}/activate`,
      {
        method: 'POST',
        headers: { Authorization: `Bearer ${admin.token}` },
      }
    );
    assert.equal(v20ActRes.status, 200);
    const { template: tplV20 } = (await v20ActRes.json()) as { template: Gstr1TemplateRecord };
    assert.equal(tplV20.status, 'active');
    assert.equal(tplV20.version, 'V2.0');

    // Test 12: Live PDF Extraction Progress Loader & failure PDF preservation
    const samplePdfBytes = await fs.readFile(
      path.resolve(process.cwd(), 'public/assets/aistudio/Sales_Invoices_9826e059.pdf')
    );

    // 12a. Simulated failed extraction preserves uploaded PDF & marks batch + job failed
    app.locals.pdfProcessor = async ({ onProgress }: { onProgress?: (p: { status: 'reading' | 'extracting' | 'validating'; stage: string; completedPages: number; totalPages: number }) => void }) => {
      onProgress?.({
        status: 'extracting',
        stage: 'Extracting pages 1-2 of 9...',
        completedPages: 2,
        totalPages: 9,
      });
      throw new Error('{"error":{"code":503,"message":"Temporarily overloaded"}}');
    };
    const failedJobId = crypto.randomUUID();
    const failUploadForm = new FormData();
    failUploadForm.append(
      'file',
      new Blob([new Uint8Array(samplePdfBytes)], { type: 'application/pdf' }),
      'failed_sales_batch.pdf'
    );
    failUploadForm.append('category', 'sales');
    failUploadForm.append('financialYear', '2026-27');
    failUploadForm.append('returnPeriod', '10/2026');
    failUploadForm.append('jobId', failedJobId);

    const failUploadRes = await fetch(`${baseUrl}/api/clients/${client1.id}/batches/upload`, {
      method: 'POST',
      headers: { Authorization: `Bearer ${admin.token}` },
      body: failUploadForm,
    });
    assert.equal(failUploadRes.status, 503);

    const failJobStatusRes = await fetch(
      `${baseUrl}/api/clients/${client1.id}/extraction-jobs/${failedJobId}`,
      { headers: { Authorization: `Bearer ${admin.token}` } }
    );
    assert.equal(failJobStatusRes.status, 200);
    const { job: failJob } = (await failJobStatusRes.json()) as {
      job: { status: string; batchId?: string; error?: string };
    };
    assert.equal(failJob.status, 'failed');
    assert.ok(failJob.batchId, 'Failed job must record preserved batchId');

    // Confirm failed batch & PDF file are preserved on disk
    const failPdfDl = await fetch(
      `${baseUrl}/api/clients/${client1.id}/batches/${failJob.batchId}/pdf`,
      { headers: { Authorization: `Bearer ${admin.token}` } }
    );
    assert.equal(failPdfDl.status, 200);

    // 12b. Live progress tracking during in-flight Credit Note PDF upload + separation from normal invoices
    let releaseNoteExtractor!: () => void;
    let extractorStartedResolve!: () => void;
    const extractorStarted = new Promise<void>((r) => {
      extractorStartedResolve = r;
    });

    app.locals.noteProcessor = async ({
      batchId,
      onProgress,
    }: {
      batchId: string;
      onProgress?: (p: { status: 'reading' | 'extracting' | 'validating'; stage: string; completedPages: number; totalPages: number }) => void;
    }) => {
      onProgress?.({
        status: 'extracting',
        stage: 'Extracting Credit Note page 1 of 2...',
        completedPages: 1,
        totalPages: 2,
      });
      extractorStartedResolve();
      await new Promise<void>((resolve) => {
        releaseNoteExtractor = resolve;
      });
      onProgress?.({
        status: 'validating',
        stage: 'Validating extracted Credit Notes...',
        completedPages: 2,
        totalPages: 2,
      });
      return {
        pageCount: 2,
        warnings: [],
        notes: [
          makeCreditDebitNote(client1, {
            id: 'note-cdnr-1',
            batchId,
            noteType: 'Credit Note',
            noteNumber: 'CN-2026-01',
            noteDate: '2026-10-12',
            originalInvoiceNumber: 'ASR-101',
            originalInvoiceDate: '2026-10-05',
            receiverName: 'KS EXPORT',
            receiverGstin: '09AAQFK8058G1ZQ',
            placeOfSupply: '09',
            taxTreatment: 'inter',
            humanVerified: false,
            reviewStatus: 'Needs Review',
            items: [
              {
                id: 'cni-1', slNo: 1, description: 'Agency Charges', hsnCode: '996712',
                quantity: '1', units: 'NOS', rate: '1000.00', discount: '0',
                taxableValue: '1000.00', gstRate: '18', cgstRate: '0', cgstAmount: '0',
                sgstRate: '0', sgstAmount: '0', igstRate: '18', igstAmount: '180.00',
                cessAmount: '0', lineTotal: '1180.00',
              },
            ],
          }),
          makeCreditDebitNote(client1, {
            id: 'note-cdnur-1',
            batchId,
            noteType: 'Debit Note',
            noteNumber: 'DN-2026-01',
            noteDate: '2026-10-14',
            originalInvoiceNumber: 'B2CL-01',
            originalInvoiceDate: '2026-10-08',
            receiverName: 'LARGE UNREGISTERED BUYER',
            receiverGstin: '',
            placeOfSupply: '09',
            supplyClassification: 'B2CL',
            taxTreatment: 'inter',
            humanVerified: false,
            reviewStatus: 'Needs Review',
            items: [
              {
                id: 'dni-1', slNo: 1, description: 'Industrial Valves', hsnCode: '848180',
                quantity: '2', units: 'PCS', rate: '10000.00', discount: '0',
                taxableValue: '20000.00', gstRate: '18', cgstRate: '0', cgstAmount: '0',
                sgstRate: '0', sgstAmount: '0', igstRate: '18', igstAmount: '3600.00',
                cessAmount: '0', lineTotal: '23600.00',
              },
            ],
          }),
        ],
      };
    };

    const noteJobId = crypto.randomUUID();
    const noteForm = new FormData();
    noteForm.append(
      'file',
      new Blob([new Uint8Array(samplePdfBytes)], { type: 'application/pdf' }),
      'credit_notes_oct2026.pdf'
    );
    noteForm.append('category', 'credit_note');
    noteForm.append('financialYear', '2026-27');
    noteForm.append('returnPeriod', '10/2026');
    noteForm.append('jobId', noteJobId);

    const noteUploadPromise = fetch(`${baseUrl}/api/clients/${client1.id}/notes/upload`, {
      method: 'POST',
      headers: { Authorization: `Bearer ${admin.token}` },
      body: noteForm,
    });

    await extractorStarted;
    // Poll live extraction job while running — MUST NOT report completed prematurely!
    const liveJobRes = await fetch(
      `${baseUrl}/api/clients/${client1.id}/extraction-jobs/${noteJobId}`,
      { headers: { Authorization: `Bearer ${admin.token}` } }
    );
    assert.equal(liveJobRes.status, 200);
    const { job: liveJob } = (await liveJobRes.json()) as {
      job: { status: string; completedPages: number; totalPages: number; stage: string };
    };
    assert.equal(liveJob.status, 'extracting');
    assert.equal(liveJob.completedPages, 1);
    assert.equal(liveJob.totalPages, 2);

    // Staff must NOT access client2's extraction jobs or notes
    const staffBlockedJob = await fetch(
      `${baseUrl}/api/clients/${client2.id}/extraction-jobs/${noteJobId}`,
      { headers: { Authorization: `Bearer ${staff.token}` } }
    );
    assert.equal(staffBlockedJob.status, 403);

    // Release note extractor and wait for completion
    releaseNoteExtractor();
    const noteUploadRes = await noteUploadPromise;
    assert.equal(noteUploadRes.status, 201);

    const doneJobRes = await fetch(
      `${baseUrl}/api/clients/${client1.id}/extraction-jobs/${noteJobId}`,
      { headers: { Authorization: `Bearer ${admin.token}` } }
    );
    const { job: doneJob } = (await doneJobRes.json()) as {
      job: { status: string; completedPages: number; totalPages: number; extractedCount: number };
    };
    assert.equal(doneJob.status, 'completed');
    assert.equal(doneJob.completedPages, 2);
    assert.equal(doneJob.extractedCount, 2);

    // Verify Credit/Debit Notes are stored separately and NEVER appear in /invoices!
    const invsBeforeSeed = await (
      await fetch(`${baseUrl}/api/clients/${client1.id}/invoices?category=sales`, {
        headers: { Authorization: `Bearer ${admin.token}` },
      })
    ).json();
    assert.equal(invsBeforeSeed.invoices.length, 0, 'Credit/Debit Notes must NEVER appear as sales invoices');

    // Verify both Credit/Debit Notes via HTTP bulk verify
    const verifyNotesRes = await fetch(`${baseUrl}/api/clients/${client1.id}/notes/verify-clean`, {
      method: 'POST',
      headers: { 'Content-Type': 'application/json', Authorization: `Bearer ${admin.token}` },
      body: JSON.stringify({}),
    });
    assert.equal(verifyNotesRes.status, 200);
    const verifyNotesJson = (await verifyNotesRes.json()) as { verifiedCount: number };
    assert.equal(verifyNotesJson.verifiedCount, 2);

    // -------------------------------------------------------------------------
    // Seed comprehensive verified Sales Invoices covering Tests 1, 2, 4, 5, 6
    // -------------------------------------------------------------------------
    const salesBatch: DocumentBatch = {
      id: 'batch-gstr1-sales',
      clientId: client1.id,
      category: 'sales',
      financialYear: '2026-27',
      returnPeriod: '10/2026',
      originalFilename: 'sales_oct2026.pdf',
      storedFilePath: `${client1.id}/sales_oct2026.pdf`,
      fileSizeBytes: 1234,
      pageCount: 5,
      status: 'completed',
      invoiceCount: 5,
      uploadedBy: admin.user.id,
      createdAt: '2026-10-15T09:00:00.000Z',
      updatedAt: '2026-10-15T09:00:00.000Z',
    };

    // Invoice 1 (Test 1 + Test 4): B2B Registered multi-item SAME rate (3 items @ 18% -> MUST collapse to 1 row in b2b,sez,de)
    const invB2bSameRate = makeSalesInvoice(client1, {
      id: 'inv-b2b-same-rate',
      batchId: salesBatch.id,
      invoiceNumber: 'ASR-101',
      invoiceDate: '2026-10-05',
      receiverName: 'KS EXPORT',
      receiverGstin: '09AAQFK8058G1ZQ',
      placeOfSupply: '09',
      taxTreatment: 'inter',
      roundOff: '-0.12',
      aiTaxableTotal: '6984.00',
      aiIgstTotal: '1257.12',
      aiInvoiceTotal: '8241.00',
      items: [
        {
          id: 'i-sr-1', slNo: 1, description: 'Agency Charges', hsnCode: '996712',
          quantity: '1', units: 'NOS', rate: '2500.00', discount: '0',
          taxableValue: '2500.00', gstRate: '18', cgstRate: '0', cgstAmount: '0',
          sgstRate: '0', sgstAmount: '0', igstRate: '18', igstAmount: '450.00',
          cessAmount: '0', lineTotal: '2950.00',
        },
        {
          id: 'i-sr-2', slNo: 2, description: 'Sorting Charges', hsnCode: '996712',
          quantity: '1', units: 'NOS', rate: '2242.00', discount: '0',
          taxableValue: '2242.00', gstRate: '18', cgstRate: '0', cgstAmount: '0',
          sgstRate: '0', sgstAmount: '0', igstRate: '18', igstAmount: '403.56',
          cessAmount: '0', lineTotal: '2645.56',
        },
        {
          id: 'i-sr-3', slNo: 3, description: 'Measurement Charges', hsnCode: '996712',
          quantity: '1', units: 'NOS', rate: '2242.00', discount: '0',
          taxableValue: '2242.00', gstRate: '18', cgstRate: '0', cgstAmount: '0',
          sgstRate: '0', sgstAmount: '0', igstRate: '18', igstAmount: '403.56',
          cessAmount: '0', lineTotal: '2645.56',
        },
      ],
    });

    // Invoice 2 (Test 5): B2B Registered MULTI-RATE invoice (5% + 18% -> MUST emit 2 distinct rate rows with NO duplicate taxable values)
    const invB2bMultiRate = makeSalesInvoice(client1, {
      id: 'inv-b2b-multi-rate',
      batchId: salesBatch.id,
      invoiceNumber: 'ASR-102',
      invoiceDate: '2026-10-06',
      receiverName: 'DELHI TRADERS PVT LTD',
      receiverGstin: '07AAFCT5406M1Z3',
      placeOfSupply: '07',
      taxTreatment: 'intra',
      aiTaxableTotal: '30000.00',
      aiCgstTotal: '2050.00',
      aiSgstTotal: '2050.00',
      aiInvoiceTotal: '34100.00',
      items: [
        {
          id: 'i-mr-1', slNo: 1, description: 'Ocean Freight', hsnCode: '996521',
          quantity: '1', units: 'NOS', rate: '10000.00', discount: '0',
          taxableValue: '10000.00', gstRate: '5', cgstRate: '2.5', cgstAmount: '250.00',
          sgstRate: '2.5', sgstAmount: '250.00', igstRate: '0', igstAmount: '0',
          cessAmount: '0', lineTotal: '10500.00',
        },
        {
          id: 'i-mr-2', slNo: 2, description: 'Handling Services', hsnCode: '996712',
          quantity: '1', units: 'NOS', rate: '20000.00', discount: '0',
          taxableValue: '20000.00', gstRate: '18', cgstRate: '9', cgstAmount: '1800.00',
          sgstRate: '9', sgstAmount: '1800.00', igstRate: '0', igstAmount: '0',
          cessAmount: '0', lineTotal: '23600.00',
        },
      ],
    });

    // Invoice 3 (Test 2a): B2CL Large Unregistered Inter-state (> ₹1,00,000 in Oct 2026)
    const invB2cl = makeSalesInvoice(client1, {
      id: 'inv-b2cl-1',
      batchId: salesBatch.id,
      invoiceNumber: 'ASR-103',
      invoiceDate: '2026-10-08',
      receiverName: 'LARGE UNREGISTERED BUYER',
      receiverGstin: '',
      placeOfSupply: '09',
      taxTreatment: 'inter',
      aiTaxableTotal: '120000.00',
      aiIgstTotal: '21600.00',
      aiInvoiceTotal: '141600.00',
      items: [
        {
          id: 'i-b2cl-1', slNo: 1, description: 'Industrial Valves', hsnCode: '848180',
          quantity: '12', units: 'PCS', rate: '10000.00', discount: '0',
          taxableValue: '120000.00', gstRate: '18', cgstRate: '0', cgstAmount: '0',
          sgstRate: '0', sgstAmount: '0', igstRate: '18', igstAmount: '21600.00',
          cessAmount: '0', lineTotal: '141600.00',
        },
      ],
    });

    // Invoices 4 & 5 (Test 2b): Two B2CS Intra-state unregistered invoices @ 18% -> MUST consolidate into 1 B2CS row!
    const invB2cs1 = makeSalesInvoice(client1, {
      id: 'inv-b2cs-1',
      batchId: salesBatch.id,
      invoiceNumber: 'ASR-104',
      invoiceDate: '2026-10-09',
      receiverName: 'RETAIL CUSTOMER 1',
      receiverGstin: '',
      placeOfSupply: '07',
      taxTreatment: 'intra',
      items: [
        {
          id: 'i-b2cs-1', slNo: 1, description: 'Spare Gasket', hsnCode: '401693',
          quantity: '5', units: 'PCS', rate: '1000.00', discount: '0',
          taxableValue: '5000.00', gstRate: '18', cgstRate: '9', cgstAmount: '450.00',
          sgstRate: '9', sgstAmount: '450.00', igstRate: '0', igstAmount: '0',
          cessAmount: '0', lineTotal: '5900.00',
        },
      ],
    });
    const invB2cs2 = makeSalesInvoice(client1, {
      id: 'inv-b2cs-2',
      batchId: salesBatch.id,
      invoiceNumber: 'ASR-105',
      invoiceDate: '2026-10-10',
      receiverName: 'RETAIL CUSTOMER 2',
      receiverGstin: '',
      placeOfSupply: '07',
      taxTreatment: 'intra',
      items: [
        {
          id: 'i-b2cs-2', slNo: 1, description: 'Spare Gasket', hsnCode: '401693',
          quantity: '3', units: 'PCS', rate: '1000.00', discount: '0',
          taxableValue: '3000.00', gstRate: '18', cgstRate: '9', cgstAmount: '270.00',
          sgstRate: '9', sgstAmount: '270.00', igstRate: '0', igstAmount: '0',
          cessAmount: '0', lineTotal: '3540.00',
        },
      ],
    });

    await storage.updateDb((state) => {
      state.batches.push(salesBatch);
      state.invoices.push(invB2bSameRate, invB2bMultiRate, invB2cl, invB2cs1, invB2cs2);
    });

    // Test 11b: Staff can preview/export client1, blocked 403 on client2
    const staffClient2Preview = await fetch(`${baseUrl}/api/clients/${client2.id}/gstr1/preview`, {
      method: 'POST',
      headers: { 'Content-Type': 'application/json', Authorization: `Bearer ${staff.token}` },
      body: JSON.stringify({ financialYear: '2026-27', returnPeriod: '10/2026' }),
    });
    assert.equal(staffClient2Preview.status, 403, 'Staff must not access unassigned client GSTR-1 preview');

    // Run Pre-Export Preview for client1 as assigned Staff
    const previewRes = await fetch(`${baseUrl}/api/clients/${client1.id}/gstr1/preview`, {
      method: 'POST',
      headers: { 'Content-Type': 'application/json', Authorization: `Bearer ${staff.token}` },
      body: JSON.stringify({ financialYear: '2026-27', returnPeriod: '10/2026' }),
    });
    assert.equal(previewRes.status, 200);
    const previewJson = (await previewRes.json()) as {
      summary: {
        canExport: boolean;
        includedInvoices: number;
        includedNotes: number;
        sheetRowCounts: Record<string, number>;
      };
    };
    assert.equal(previewJson.summary.canExport, true);
    assert.equal(previewJson.summary.includedInvoices, 5);
    assert.equal(previewJson.summary.includedNotes, 2);
    assert.equal(previewJson.summary.sheetRowCounts.b2b, 3, '1 collapsed + 2 multi-rate = 3 B2B rows');
    assert.equal(previewJson.summary.sheetRowCounts.b2cl, 1);
    assert.equal(previewJson.summary.sheetRowCounts.b2cs, 1, '2 intra-state 18% B2CS invoices collapse into 1 row');
    assert.equal(previewJson.summary.sheetRowCounts.cdnr, 1);
    assert.equal(previewJson.summary.sheetRowCounts.cdnur, 1);
    assert.equal(previewJson.summary.sheetRowCounts.docs, 3, 'Invoices + Credit Notes + Debit Notes = 3 docs rows');

    // Generate GSTR-1 Export #1 using Template V2.0
    const export1Res = await fetch(`${baseUrl}/api/clients/${client1.id}/gstr1/export`, {
      method: 'POST',
      headers: { 'Content-Type': 'application/json', Authorization: `Bearer ${staff.token}` },
      body: JSON.stringify({ financialYear: '2026-27', returnPeriod: '10/2026' }),
    });
    assert.equal(export1Res.status, 201);
    const { exportRecord: export1 } = (await export1Res.json()) as {
      exportRecord: Gstr1ExportRecord;
    };
    assert.equal(export1.templateId, tplV20.id);
    assert.equal(export1.templateVersion, 'V2.0');

    // Download Export #1 and REOPEN with ExcelJS to strictly verify template preservation & values!
    const dl1Res = await fetch(
      `${baseUrl}/api/clients/${client1.id}/gstr1/exports/${export1.id}/download`,
      { headers: { Authorization: `Bearer ${staff.token}` } }
    );
    assert.equal(dl1Res.status, 200);
    const export1Buf = Buffer.from(await dl1Res.arrayBuffer());

    const wbOut = new ExcelJS.Workbook();
    await wbOut.xlsx.load(export1Buf as unknown as ArrayBuffer);

    // 1. All 11 original template sheets must still exist in original order
    assert.deepEqual(
      wbOut.worksheets.map((ws) => ws.name),
      ['b2b,sez,de', 'b2cl', 'b2cs', 'cdnr', 'cdnur', 'hsn', 'docs', 'b2ba', 'exp', 'at', 'exemp']
    );

    // 2. Verify Row 1-4 headers, Row 3 summary formulas, and styling preserved on b2b,sez,de
    const outB2b = wbOut.getWorksheet('b2b,sez,de')!;
    assert.equal(outB2b.getCell('A1').value, 'Summary For B2B, SEZ, DE (4A, 4B, 6B, 6C) - V2.0');
    assert.equal(
      (outB2b.getCell('E3').value as ExcelJS.CellFormulaValue)?.formula,
      'SUM(E5:E1000)',
      'Template summary formula on E3 must NOT be overwritten'
    );
    assert.equal(
      (outB2b.getCell('L3').value as ExcelJS.CellFormulaValue)?.formula,
      'SUM(L5:L1000)',
      'Template summary formula on L3 must NOT be overwritten'
    );
    assert.equal(outB2b.getRow(4).getCell(1).value, 'GSTIN/UIN of Recipient');
    assert.equal(outB2b.getRow(4).getCell(1).font?.bold, true, 'Row 4 header styling must be preserved');

    // Row 5: ASR-101 collapsed from 3 items @ 18% -> 1 row!
    assert.equal(outB2b.getRow(5).getCell(1).value, '09AAQFK8058G1ZQ');
    assert.equal(outB2b.getRow(5).getCell(3).value, 'ASR-101');
    assert.equal(outB2b.getRow(5).getCell(4).value, '05-Oct-2026');
    assert.equal(outB2b.getRow(5).getCell(5).value, 8241);
    assert.equal(outB2b.getRow(5).getCell(6).value, '09-Uttar Pradesh');
    assert.equal(outB2b.getRow(5).getCell(7).value, 'N');
    assert.equal(outB2b.getRow(5).getCell(9).value, 'Regular B2B');
    assert.equal(outB2b.getRow(5).getCell(11).value, 18);
    assert.equal(outB2b.getRow(5).getCell(12).value, 6984);

    // Rows 6-7: ASR-102 multi-rate (5% and 18%)
    assert.equal(outB2b.getRow(6).getCell(3).value, 'ASR-102');
    assert.equal(outB2b.getRow(6).getCell(11).value, 5);
    assert.equal(outB2b.getRow(6).getCell(12).value, 10000);
    assert.equal(outB2b.getRow(7).getCell(3).value, 'ASR-102');
    assert.equal(outB2b.getRow(7).getCell(11).value, 18);
    assert.equal(outB2b.getRow(7).getCell(12).value, 20000);
    assert.equal(outB2b.getRow(8).getCell(3).value, null, 'No extra duplicate rows in b2b,sez,de');

    // 3. Verify b2cl sheet
    const outB2cl = wbOut.getWorksheet('b2cl')!;
    assert.equal((outB2cl.getCell('C3').value as ExcelJS.CellFormulaValue)?.formula, 'SUM(C5:C1000)');
    assert.equal(outB2cl.getRow(5).getCell(1).value, 'ASR-103');
    assert.equal(outB2cl.getRow(5).getCell(3).value, 141600);
    assert.equal(outB2cl.getRow(5).getCell(4).value, '09-Uttar Pradesh');
    assert.equal(outB2cl.getRow(5).getCell(6).value, 18);
    assert.equal(outB2cl.getRow(5).getCell(7).value, 120000);

    // 4. Verify consolidated b2cs sheet (5000 + 3000 = 8000)
    const outB2cs = wbOut.getWorksheet('b2cs')!;
    assert.equal((outB2cs.getCell('E3').value as ExcelJS.CellFormulaValue)?.formula, 'SUM(E5:E1000)');
    assert.equal(outB2cs.getRow(5).getCell(1).value, 'OE');
    assert.equal(outB2cs.getRow(5).getCell(2).value, '07-Delhi');
    assert.equal(outB2cs.getRow(5).getCell(4).value, 18);
    assert.equal(outB2cs.getRow(5).getCell(5).value, 8000);

    // 5. Verify cdnr & cdnur sheets
    const outCdnr = wbOut.getWorksheet('cdnr')!;
    assert.equal(outCdnr.getRow(5).getCell(1).value, '09AAQFK8058G1ZQ');
    assert.equal(outCdnr.getRow(5).getCell(3).value, 'CN-2026-01');
    assert.equal(outCdnr.getRow(5).getCell(5).value, 'C');
    assert.equal(outCdnr.getRow(5).getCell(9).value, 1180);
    assert.equal(outCdnr.getRow(5).getCell(11).value, 18);
    assert.equal(outCdnr.getRow(5).getCell(12).value, 1000);

    const outCdnur = wbOut.getWorksheet('cdnur')!;
    assert.equal(outCdnur.getRow(5).getCell(1).value, 'B2CL');
    assert.equal(outCdnur.getRow(5).getCell(2).value, 'DN-2026-01');
    assert.equal(outCdnur.getRow(5).getCell(4).value, 'D');
    assert.equal(outCdnur.getRow(5).getCell(6).value, 23600);
    assert.equal(outCdnur.getRow(5).getCell(9).value, 20000);

    // 6. Verify HSN aggregation (including Credit Note subtraction & Debit Note addition + SAC UQC = NA)
    const outHsn = wbOut.getWorksheet('hsn')!;
    assert.equal((outHsn.getCell('E3').value as ExcelJS.CellFormulaValue)?.formula, 'SUM(E5:E1000)');
    const hsnRows: Array<{
      hsn: string;
      desc: string;
      uqc: string;
      qty: number;
      totalValue: number;
      rate: number;
      taxable: number;
    }> = [];
    for (let r = 5; r <= outHsn.rowCount; r++) {
      const code = outHsn.getRow(r).getCell(1).value;
      if (!code) continue;
      hsnRows.push({
        hsn: String(code),
        desc: String(outHsn.getRow(r).getCell(2).value || ''),
        uqc: String(outHsn.getRow(r).getCell(3).value || ''),
        qty: Number(outHsn.getRow(r).getCell(4).value || 0),
        totalValue: Number(outHsn.getRow(r).getCell(5).value || 0),
        rate: Number(outHsn.getRow(r).getCell(6).value || 0),
        taxable: Number(outHsn.getRow(r).getCell(7).value || 0),
      });
    }
    // 848180 (Industrial Valves): 12 pcs (120,000) + Debit Note 2 pcs (20,000) = 14 pcs, 140,000 taxable!
    const valveHsn = hsnRows.find((r) => r.hsn === '848180');
    assert.ok(valveHsn, 'HSN 848180 must be present');
    assert.equal(valveHsn.uqc, 'PCS-PIECES');
    assert.equal(valveHsn.qty, 14);
    assert.equal(valveHsn.taxable, 140000);

    // 996712 (all NOS @ 18% aggregated by HSN + UQC + Rate):
    // ASR-101 (2500+2242+2242, qty 3) + ASR-102 (20000, qty 1) - CN-2026-01 (1000, qty 1) = 25,984 taxable, qty 3, UQC = NOS-NUMBERS
    const sac996712Rows = hsnRows.filter((r) => r.hsn === '996712');
    assert.equal(sac996712Rows.length, 1, 'All 996712 NOS @ 18% items must collapse into ONE HSN row');
    assert.equal(sac996712Rows[0].uqc, 'NOS-NUMBERS');
    assert.equal(sac996712Rows[0].qty, 3);
    assert.equal(sac996712Rows[0].taxable, 25984);

    // 401693 (Spare Gasket): 5 + 3 = 8 pcs, 8,000 taxable
    const gasketHsn = hsnRows.find((r) => r.hsn === '401693');
    assert.ok(gasketHsn, 'HSN 401693 must be aggregated across both B2CS invoices');
    assert.equal(gasketHsn.qty, 8);
    assert.equal(gasketHsn.taxable, 8000);

    // 7. Verify docs sheet
    const outDocs = wbOut.getWorksheet('docs')!;
    assert.equal(outDocs.getRow(5).getCell(1).value, 'Invoices for outward supply');
    assert.equal(outDocs.getRow(5).getCell(2).value, 'ASR-101');
    assert.equal(outDocs.getRow(5).getCell(3).value, 'ASR-105');
    assert.equal(outDocs.getRow(5).getCell(4).value, 5);
    assert.equal(outDocs.getRow(5).getCell(5).value, 0);

    // 8. Verify untouched extra sheets remain completely unmodified
    for (const extraName of ['b2ba', 'exp', 'at', 'exemp']) {
      const ws = wbOut.getWorksheet(extraName)!;
      assert.equal(ws.getCell('A1').value, `Official Untouched Sheet ${extraName.toUpperCase()} (V2.0)`);
      assert.equal((ws.getCell('B3').value as ExcelJS.CellFormulaValue)?.formula, 'SUM(B5:B100)');
      assert.equal(ws.getRow(5).getCell(1).value, null, `Untouched sheet ${extraName} must have no data rows`);
    }

    // -------------------------------------------------------------------------
    // Test 10: Template version draft upload, explicit activation/deactivation & historical export preservation
    // -------------------------------------------------------------------------
    const v21Form = new FormData();
    v21Form.append(
      'file',
      new Blob([new Uint8Array(validTplV21Buf)], {
        type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
      }),
      'GSTR1_Excel_Workbook_Template_V2.1.xlsx'
    );
    v21Form.append('version', 'V2.1');
    const v21Res = await fetch(`${baseUrl}/api/admin/gstr1/templates/upload`, {
      method: 'POST',
      headers: { Authorization: `Bearer ${admin.token}` },
      body: v21Form,
    });
    assert.equal(v21Res.status, 201);
    const { template: tplV21Draft } = (await v21Res.json()) as { template: Gstr1TemplateRecord };
    assert.equal(tplV21Draft.status, 'draft', 'New template V2.1 must stage as draft without replacing active V2.0');

    // Confirm V2.0 is STILL Active while V2.1 is in Draft!
    const activeBeforePromote = await (
      await fetch(`${baseUrl}/api/gstr1/active-template`, {
        headers: { Authorization: `Bearer ${admin.token}` },
      })
    ).json();
    assert.equal(activeBeforePromote.activeTemplate.id, tplV20.id);

    // Explicitly activate V2.1
    const v21ActRes = await fetch(
      `${baseUrl}/api/admin/gstr1/templates/${tplV21Draft.id}/activate`,
      {
        method: 'POST',
        headers: { Authorization: `Bearer ${admin.token}` },
      }
    );
    assert.equal(v21ActRes.status, 200);
    const { template: tplV21 } = (await v21ActRes.json()) as { template: Gstr1TemplateRecord };
    assert.equal(tplV21.status, 'active');

    // Confirm V2.0 was automatically retained as inactive history alongside the blocked draft
    const listTplRes = await fetch(`${baseUrl}/api/admin/gstr1/templates`, {
      headers: { Authorization: `Bearer ${admin.token}` },
    });
    const { templates: allTpls } = (await listTplRes.json()) as { templates: Gstr1TemplateRecord[] };
    assert.equal(allTpls.length, 3);
    assert.equal(allTpls.find((t) => t.id === tplV20.id)?.status, 'inactive');
    assert.equal(allTpls.find((t) => t.id === tplV21.id)?.status, 'active');
    assert.equal(allTpls.find((t) => t.id === badTplUploadJson.template.id)?.status, 'draft');

    // Generate Export #2 with V2.1
    const export2Res = await fetch(`${baseUrl}/api/clients/${client1.id}/gstr1/export`, {
      method: 'POST',
      headers: { 'Content-Type': 'application/json', Authorization: `Bearer ${staff.token}` },
      body: JSON.stringify({ financialYear: '2026-27', returnPeriod: '10/2026' }),
    });
    assert.equal(export2Res.status, 201);
    const { exportRecord: export2 } = (await export2Res.json()) as {
      exportRecord: Gstr1ExportRecord;
    };
    assert.equal(export2.templateVersion, 'V2.1');

    // Verify historical Export #1 is STILL completely untouched (still V2.0 workbook!)
    const dl1AgainRes = await fetch(
      `${baseUrl}/api/clients/${client1.id}/gstr1/exports/${export1.id}/download`,
      { headers: { Authorization: `Bearer ${staff.token}` } }
    );
    assert.equal(dl1AgainRes.status, 200);
    const wbHistorical = new ExcelJS.Workbook();
    await wbHistorical.xlsx.load(
      Buffer.from(await dl1AgainRes.arrayBuffer()) as unknown as ArrayBuffer
    );
    assert.equal(
      wbHistorical.getWorksheet('b2b,sez,de')!.getCell('A1').value,
      'Summary For B2B, SEZ, DE (4A, 4B, 6B, 6C) - V2.0',
      'Activating V2.1 must NEVER overwrite historical Export #1'
    );

    const dl2Res = await fetch(
      `${baseUrl}/api/clients/${client1.id}/gstr1/exports/${export2.id}/download`,
      { headers: { Authorization: `Bearer ${staff.token}` } }
    );
    const wbNew = new ExcelJS.Workbook();
    await wbNew.xlsx.load(Buffer.from(await dl2Res.arrayBuffer()) as unknown as ArrayBuffer);
    assert.equal(
      wbNew.getWorksheet('b2b,sez,de')!.getCell('A1').value,
      'Summary For B2B, SEZ, DE (4A, 4B, 6B, 6C) - V2.1'
    );

    // Deactivate V2.1 -> verify export is blocked when no template is active, then re-activate V2.0
    const deactRes = await fetch(`${baseUrl}/api/admin/gstr1/templates/${tplV21.id}/deactivate`, {
      method: 'POST',
      headers: { Authorization: `Bearer ${admin.token}` },
    });
    assert.equal(deactRes.status, 200);

    const noTplExportRes = await fetch(`${baseUrl}/api/clients/${client1.id}/gstr1/export`, {
      method: 'POST',
      headers: { 'Content-Type': 'application/json', Authorization: `Bearer ${staff.token}` },
      body: JSON.stringify({ financialYear: '2026-27', returnPeriod: '10/2026' }),
    });
    assert.equal(noTplExportRes.status, 400);

    const reactRes = await fetch(`${baseUrl}/api/admin/gstr1/templates/${tplV20.id}/activate`, {
      method: 'POST',
      headers: { Authorization: `Bearer ${admin.token}` },
    });
    assert.equal(reactRes.status, 200);

    // -------------------------------------------------------------------------
    // PART C: Surgical OOXML Patcher, 21-Sheet Official Workbook, Sample-Row
    // Clearing, Zero-Row Clearing, Blank Optional Fields, x14:dataValidations,
    // Merged Cells, Formulas, Receiver's Name Variants & Note Reconciliation
    // -------------------------------------------------------------------------
    const {
      inspectXlsxOoxmlStructure,
    } = await import('../src/server/gstr1OoxmlPatcher.ts');
    const {
      populateGstr1TemplateWorkbook,
      generateAndSaveGstr1Excel,
    } = await import('../src/server/gstr1Converter.ts');

    // C1. Reject forged non-ZIP .xlsx upload & ZIP missing xl/workbook.xml
    const fakeXlsxForm = new FormData();
    fakeXlsxForm.append(
      'file',
      new Blob([new TextEncoder().encode('THIS IS NOT A ZIP OR XLSX FILE')], {
        type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
      }),
      'forged_template.xlsx'
    );
    const fakeXlsxRes = await fetch(`${baseUrl}/api/admin/gstr1/templates/upload`, {
      method: 'POST',
      headers: { Authorization: `Bearer ${admin.token}` },
      body: fakeXlsxForm,
    });
    assert.equal(fakeXlsxRes.status, 400);
    const fakeXlsxJson = (await fakeXlsxRes.json()) as { error: string };
    assert.match(fakeXlsxJson.error, /ZIP\/OOXML signature/i);

    const zipWithoutWorkbook = new JSZip();
    zipWithoutWorkbook.file('hello.txt', 'not an excel workbook');
    const badZipBuf = await zipWithoutWorkbook.generateAsync({ type: 'nodebuffer' });
    const badZipValidation = await validateGstr1TemplateBuffer(badZipBuf, 'no_workbook.xlsx');
    assert.equal(badZipValidation.valid, false);
    assert.ok(
      badZipValidation.errors.some((e) => /xl\/workbook\.xml/i.test(e)),
      'ZIP without xl/workbook.xml must fail template validation clearly'
    );

    // C2. Credit/Debit Note fallback supply type MUST be 'Regular B2B' (never 'Regular')
    const fallbackNoteAsInvoice = makeSalesInvoice(unitClient, {
      docType: 'Credit Note',
      invoiceNumber: 'FALLBACK-CN-1',
      receiverGstin: '09AAQFK8058G1ZQ',
      placeOfSupply: '09',
      taxTreatment: 'inter',
      gstr1SupplyType: undefined,
      items: [
        {
          id: 'fb-cn-1', slNo: 1, description: 'Refund', hsnCode: '996712',
          quantity: '1', units: 'NOS', rate: '1000', discount: '0',
          taxableValue: '1000', gstRate: '18', cgstRate: '0', cgstAmount: '0',
          sgstRate: '0', sgstAmount: '0', igstRate: '18', igstAmount: '180',
          cessAmount: '0', lineTotal: '1180',
        },
      ],
    });
    const fbClass = classifySalesInvoiceForGstr1(
      fallbackNoteAsInvoice,
      unitClient.stateCode,
      DEFAULT_GSTR1_RULES
    );
    assert.equal(fbClass.bucket, 'cdnr');
    assert.equal(fbClass.invoiceType, 'Regular B2B');

    // C3. Credit/Debit Note rate-wise taxable & total reconciliation blocks export on mismatch
    const tamperedNote = makeCreditDebitNote(unitClient, {
      noteNumber: 'CN-MISMATCH-1',
      items: [
        {
          id: 'tm-1', slNo: 1, description: 'Freight Credit', hsnCode: '996712',
          quantity: '1', units: 'NOS', rate: '1000', discount: '0',
          taxableValue: '1000', gstRate: '18', cgstRate: '0', cgstAmount: '0',
          sgstRate: '0', sgstAmount: '0', igstRate: '18', igstAmount: '180',
          cessAmount: '0', lineTotal: '1180',
        },
      ],
    });
    // Force a mismatch between computedNoteTotal/computedTaxableTotal and item rate buckets
    const mismatchedNote: CreditDebitNoteRecord = {
      ...tamperedNote,
      computedTaxableTotal: '1500.00',
      computedNoteTotal: '1770.00',
    };
    const noteMismatchPreview = previewAndValidateGstr1({
      client: unitClient,
      salesInvoices: [],
      creditDebitNotes: [mismatchedNote],
      activeTemplate: tplV20,
    });
    assert.equal(noteMismatchPreview.summary.canExport, false);
    assert.ok(
      noteMismatchPreview.summary.blockingErrors.some((e) => e.code === 'NOTE_TAXABLE_TOTAL_MISMATCH'),
      'Credit/Debit Note taxable total mismatch must block GSTR-1 export'
    );
    assert.ok(
      noteMismatchPreview.summary.blockingErrors.some((e) => e.code === 'NOTE_TOTAL_MISMATCH'),
      'Credit/Debit Note gross total mismatch must block GSTR-1 export'
    );

    // C4. Build 21-sheet official template with sample rows, merged cells, formulas,
    //     x14:dataValidations, hidden Master sheet, and "Receiver's Name" header variant
    const official21Buf = await buildOfficial21SheetGstr1TemplateBuffer({
      receiverNameHeader: "Receiver's Name",
    });
    const official21Val = await validateGstr1TemplateBuffer(
      official21Buf,
      'GSTR1_Excel_Workbook_Template_V2.0.xlsx'
    );
    assert.equal(
      official21Val.valid,
      true,
      `21-sheet official template must validate cleanly: ${official21Val.errors.join('; ')}`
    );
    assert.equal(official21Val.allSheetNames.length, 21);
    assert.equal(official21Val.validatedSheets.length, 7);
    assert.equal(
      official21Val.validatedSheets.find((s) => s.logicalKey === 'hsn')?.sheetName,
      'hsn',
      'Single "hsn" worksheet must be mapped'
    );

    // Upload the 21-sheet template via admin route & verify original binary is never mutated
    const official21Form = new FormData();
    official21Form.append(
      'file',
      new Blob([new Uint8Array(official21Buf)], {
        type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
      }),
      'GSTR1_Excel_Workbook_Template_V2.0.xlsx'
    );
    official21Form.append('version', 'V2.0-Official21');
    official21Form.append('activate', 'true');
    const offUploadRes = await fetch(`${baseUrl}/api/admin/gstr1/templates/upload`, {
      method: 'POST',
      headers: { Authorization: `Bearer ${admin.token}` },
      body: official21Form,
    });
    assert.equal(offUploadRes.status, 201);
    const { template: tplOfficial21 } = (await offUploadRes.json()) as {
      template: Gstr1TemplateRecord;
    };

    // Export with ONLY ONE B2B invoice (so b2cl, b2cs, cdnr, cdnur have ZERO rows!)
    const singleB2bPrepared = previewAndValidateGstr1({
      client: client1,
      salesInvoices: [invB2bSameRate],
      creditDebitNotes: [],
      activeTemplate: tplOfficial21,
    });
    assert.equal(singleB2bPrepared.summary.canExport, true);
    assert.equal(singleB2bPrepared.summary.sheetRowCounts.b2b, 1);
    assert.equal(singleB2bPrepared.summary.sheetRowCounts.b2cl, 0);
    assert.equal(singleB2bPrepared.summary.sheetRowCounts.b2cs, 0);
    assert.equal(singleB2bPrepared.summary.sheetRowCounts.cdnr, 0);
    assert.equal(singleB2bPrepared.summary.sheetRowCounts.cdnur, 0);

    const patched21Buf = await populateGstr1TemplateWorkbook({
      templateBuffer: official21Buf,
      template: tplOfficial21,
      prepared: singleB2bPrepared,
    });

    // Reopen generated workbook in ExcelJS to prove zero corruption
    const wb21Out = new ExcelJS.Workbook();
    await wb21Out.xlsx.load(patched21Buf as unknown as ArrayBuffer);
    assert.deepEqual(
      wb21Out.worksheets.map((w) => w.name),
      [...OFFICIAL_21_SHEET_NAMES],
      'All 21 worksheets must remain in exact official order'
    );

    // Check b2b,sez,de: Row 5 has real data (including "Receiver's Name" mapped!), optional cols blank, Rows 6-8 cleared!
    const b2b21 = wb21Out.getWorksheet('b2b,sez,de')!;
    assert.equal(b2b21.getRow(5).getCell(1).value, '09AAQFK8058G1ZQ');
    assert.equal(
      b2b21.getRow(5).getCell(2).value,
      'KS EXPORT',
      '"Receiver\'s Name" header variant must populate receiver name accurately'
    );
    assert.equal(b2b21.getRow(5).getCell(3).value, 'ASR-101');
    assert.equal(
      b2b21.getRow(5).getCell(8).value,
      null,
      'Blank optional Applicable % must NOT retain sample value 65'
    );
    assert.equal(
      b2b21.getRow(5).getCell(10).value,
      null,
      'Blank optional E-Commerce GSTIN must NOT retain sample GSTIN'
    );
    for (let r = 6; r <= 9; r++) {
      assert.equal(
        b2b21.getRow(r).getCell(1).value,
        null,
        `Sample row ${r} on b2b,sez,de must be completely cleared`
      );
      assert.equal(
        b2b21.getRow(r).getCell(3).value,
        null,
        `Sample invoice number on row ${r} must be cleared`
      );
    }

    // Check ZERO-ROW sheets (b2cl, b2cs, cdnr, cdnur): ALL sample rows 5-8 MUST be cleared!
    for (const emptySheetName of ['b2cl', 'b2cs', 'cdnr', 'cdnur']) {
      const wsEmpty = wb21Out.getWorksheet(emptySheetName)!;
      assert.equal(wsEmpty.getCell('A1').value, `Official GSTN V2.0 — ${emptySheetName}`);
      for (let r = 5; r <= 8; r++) {
        for (let c = 1; c <= 10; c++) {
          assert.equal(
            wsEmpty.getRow(r).getCell(c).value,
            null,
            `Zero-row sheet "${emptySheetName}" row ${r} col ${c} must have ZERO leftover sample data`
          );
        }
      }
    }

    // Check OOXML-level preservation directly inside the ZIP archive
    const origZip = await JSZip.loadAsync(official21Buf);
    const outZip = await JSZip.loadAsync(patched21Buf);
    const origInfo = await inspectXlsxOoxmlStructure(official21Buf);

    // 1. x14:dataValidations & extLst MUST survive byte-for-byte on patched sheets
    for (const sheetWithX14 of ['b2b,sez,de', 'cdnr', 'hsn', 'docs']) {
      const p = origInfo.sheetPathsByName.get(sheetWithX14)!;
      const outXml = await outZip.file(p)!.async('string');
      assert.ok(
        outXml.includes(X14_VALIDATION_SNIPPET),
        `<extLst>/<x14:dataValidations> must survive byte-for-byte on "${sheetWithX14}"`
      );
      assert.ok(
        outXml.includes('<mergeCells') && outXml.includes('ref="A1:D1"'),
        `<mergeCells> must survive intact on "${sheetWithX14}"`
      );
    }

    // 2. Row 3 formulas survive intact, stale cached <v>999999</v> cleared, fullCalcOnLoad="1" set, calcChain removed
    const b2bOutXml = await outZip.file(origInfo.sheetPathsByName.get('b2b,sez,de')!)!.async('string');
    assert.ok(b2bOutXml.includes('SUM(E5:E1000)'), 'Row 3 SUM formula must survive');
    assert.ok(!b2bOutXml.includes('999999'), 'Stale cached formula sample value must be cleared');
    const outWorkbookXml = await outZip.file('xl/workbook.xml')!.async('string');
    assert.ok(
      outWorkbookXml.includes('fullCalcOnLoad="1"'),
      'xl/workbook.xml must set fullCalcOnLoad="1"'
    );
    assert.equal(outZip.file('xl/calcChain.xml'), null, 'Stale xl/calcChain.xml must be removed');
    assert.ok(
      outWorkbookXml.includes('name="Master"') && outWorkbookXml.includes('state="hidden"'),
      'Hidden Master sheet definition must remain intact in xl/workbook.xml'
    );

    // 3. xl/styles.xml and ALL 14 untouched sheets must be byte-for-byte identical to uploaded template!
    const origStyles = await origZip.file('xl/styles.xml')!.async('nodebuffer');
    const outStyles = await outZip.file('xl/styles.xml')!.async('nodebuffer');
    assert.ok(origStyles.equals(outStyles), 'xl/styles.xml must remain byte-for-byte untouched');

    const supportedSet = new Set(['b2b,sez,de', 'b2cl', 'b2cs', 'cdnr', 'cdnur', 'hsn', 'docs']);
    let untouchedVerified = 0;
    for (const sheetName of OFFICIAL_21_SHEET_NAMES) {
      if (supportedSet.has(sheetName)) continue;
      const p = origInfo.sheetPathsByName.get(sheetName)!;
      const origBytes = await origZip.file(p)!.async('nodebuffer');
      const outBytes = await outZip.file(p)!.async('nodebuffer');
      assert.ok(
        origBytes.equals(outBytes),
        `Untouched official sheet "${sheetName}" must remain byte-for-byte identical`
      );
      untouchedVerified++;
    }
    assert.equal(untouchedVerified, 14, 'All 14 unsupported/master/help sheets must be verified byte-for-byte');

    // 4. Verify stored original template on disk was never modified
    const dlTplRes = await fetch(
      `${baseUrl}/api/admin/gstr1/templates/${tplOfficial21.id}/download`,
      { headers: { Authorization: `Bearer ${admin.token}` } }
    );
    assert.equal(dlTplRes.status, 200);
    const storedTplBytes = Buffer.from(await dlTplRes.arrayBuffer());
    assert.ok(
      storedTplBytes.equals(official21Buf),
      'Original uploaded template file on disk must never be modified'
    );

    // C5. Missing active template binary on disk surfaces clear actionable error
    const missingFileTpl: Gstr1TemplateRecord = {
      ...tplOfficial21,
      storedFilePath: 'nonexistent-missing-template.xlsx',
    };
    await assert.rejects(
      () =>
        generateAndSaveGstr1Excel({
          client: client1,
          financialYear: '2026-27',
          returnPeriod: '10/2026',
          salesInvoices: [invB2bSameRate],
          creditDebitNotes: [],
          activeTemplate: missingFileTpl,
        }),
      /is missing from server storage/i,
      'Missing active template binary on disk must produce a clear actionable error'
    );

    // C6. Optional real official GSTN V2.0 workbook check if fixture exists on disk
    const realFixturePath = path.resolve(
      process.cwd(),
      'tests/fixtures/GSTR1_Excel_Workbook_Template_V2.0.xlsx'
    );
    let hasRealFixture = false;
    try {
      await fs.access(realFixturePath);
      hasRealFixture = true;
    } catch {
      hasRealFixture = false;
    }
    if (hasRealFixture) {
      const realBuf = await fs.readFile(realFixturePath);
      const realVal = await validateGstr1TemplateBuffer(
        realBuf,
        'GSTR1_Excel_Workbook_Template_V2.0.xlsx'
      );
      assert.equal(
        realVal.valid,
        true,
        `Real official GSTN fixture failed validation: ${realVal.errors.join('; ')}`
      );
      assert.equal(realVal.allSheetNames.length, 21);
      const realTplRecord: Gstr1TemplateRecord = {
        ...tplOfficial21,
        filename: 'GSTR1_Excel_Workbook_Template_V2.0.xlsx',
        validatedSheets: realVal.validatedSheets,
      };
      const realOut = await populateGstr1TemplateWorkbook({
        templateBuffer: realBuf,
        template: realTplRecord,
        prepared: singleB2bPrepared,
      });
      const realOutWb = new ExcelJS.Workbook();
      await realOutWb.xlsx.load(realOut as unknown as ArrayBuffer);
      assert.equal(realOutWb.worksheets.length, 21);
    }

    // -------------------------------------------------------------------------
    // PART D (Phase 1): Dynamic OOXML Workbook Introspection & Discovery
    // Zero hardcoded worksheet counts (12, 21 V2.0-style, 32 V2.2-style, 37 V2.3-style)
    // -------------------------------------------------------------------------
    const {
      discoverGstr1WorkbookSchema,
      inspectWorksheetHeadersAtRow,
      parseSharedStringsXml,
    } = await import('../src/server/gstr1OoxmlPatcher.ts');
    const {
      findKnownUnsupportedDescriptor,
      GSTR1_DATASET_REGISTRY,
      GSTR1_HSN_MODE_GROUPS,
    } = await import('../src/shared/gstr1DatasetRegistry.ts');

    // D1. SharedStrings XML parser (plain <t>, rich-text <r><t>, XML entities)
    const parsedShared = parseSharedStringsXml(
      '<?xml version="1.0"?><sst><si><t>GSTIN/UIN &amp; Name</t></si><si><r><t>Place </t></r><r><t>Of Supply</t></r></si></sst>'
    );
    assert.deepEqual(parsedShared, ['GSTIN/UIN & Name', 'Place Of Supply']);

    // D2. Discover 21-sheet V2.0-style workbook dynamically (without mutating buffer)
    const official21SnapshotBefore = Buffer.from(official21Buf);
    const discovered21 = await discoverGstr1WorkbookSchema(
      official21Buf,
      'GSTR1_Excel_Workbook_Template_V2.0.xlsx'
    );
    assert.ok(
      official21Buf.equals(official21SnapshotBefore),
      'Dynamic discovery must NEVER mutate the input template buffer'
    );
    assert.equal(discovered21.schemaVersion, 2);
    assert.equal(discovered21.detectedVersion, 'V2.0');
    assert.equal(discovered21.sheetCount, 21);
    assert.equal(discovered21.sheets.length, 21);
    assert.match(discovered21.structureFingerprint, /^[a-f0-9]{64}$/);
    assert.equal(discovered21.hasCalcChain, true);
    assert.equal(discovered21.hasStylesXml, true);

    const discB2b21 = discovered21.sheets.find((s) => s.sheetName === 'b2b,sez,de')!;
    assert.equal(discB2b21.visibility, 'visible');
    assert.equal(discB2b21.detectedHeaderRow, 4);
    assert.equal(discB2b21.headerDetectionConfidence, 'high');
    assert.equal(discB2b21.columns.length, 13);
    assert.equal(discB2b21.columns[1].rawHeader, "Receiver's Name");
    assert.equal(discB2b21.sampleRowStart, 5);
    assert.equal(discB2b21.sampleRowEnd, 8);
    assert.equal(discB2b21.sampleRowCount, 4);
    assert.equal(discB2b21.formulaCellCountHeader, 2);
    assert.equal(discB2b21.formulaCellCountData, 0);
    assert.ok(discB2b21.mergedCellRanges.includes('A1:D1'));
    assert.equal(discB2b21.hasX14DataValidations, true);
    assert.equal(discB2b21.x14DataValidationCount, 1);
    assert.ok(discB2b21.x14FormulaRefs.includes('Master!$A$2:$A$38'));

    const discMaster21 = discovered21.sheets.find((s) => s.sheetName === 'Master')!;
    assert.equal(discMaster21.visibility, 'hidden');
    assert.ok(discovered21.masterLookupPreview && Object.keys(discovered21.masterLookupPreview).length > 0);

    // D3. Discover 32-sheet V2.2-style workbook (split hsn(b2b) + hsn(b2c) + eco/amendments)
    const v22SheetNames = [
      'Help Instructions', 'b2b,sez,de', 'b2ba', 'b2cl', 'b2cla', 'b2cs', 'b2csa',
      'cdnr', 'cdnra', 'cdnur', 'cdnura', 'exp', 'expa', 'at', 'ata', 'atadj', 'atadja',
      'exemp', 'hsn(b2b)', 'hsn(b2c)', 'docs', 'eco', 'ecoa', 'supeco', 'supecoa',
      'b2b(eco)', 'b2c(eco)', 'urp2b', 'urp2c', 'b2ba(eco)', 'urp2ba', 'Master',
    ];
    assert.equal(v22SheetNames.length, 32);
    const wb32 = new ExcelJS.Workbook();
    for (const sName of v22SheetNames) {
      const ws = wb32.addWorksheet(sName, sName === 'Master' ? { state: 'hidden' } : undefined);
      ws.getCell('A1').value = `GSTR-1 V2.2 — ${sName}`;
      if (sName === 'hsn(b2b)' || sName === 'hsn(b2c)') {
        ws.mergeCells('A1:D1');
        ws.getCell('E3').value = { formula: 'SUM(E5:E1000)', result: 100 };
        ws.getRow(4).values = [
          'HSN', 'Description', 'UQC', 'Total Quantity', 'Total Value',
          'Rate', 'Taxable Value', 'Integrated Tax Amount', 'Central Tax Amount',
          'State/UT Tax Amount', 'Cess Amount',
        ];
        ws.getRow(5).values = ['848180', 'Valves', 'PCS-PIECES', 5, 5900, 18, 5000, 900, 0, 0, 0];
      } else if (sName === 'b2b,sez,de') {
        ws.getRow(4).values = [
          'GSTIN/UIN of Recipient', 'Receiver Name', 'Invoice Number', 'Invoice date',
          'Invoice Value', 'Place Of Supply', 'Reverse Charge', 'Invoice Type',
          'Rate', 'Taxable Value', 'Cess Amount',
        ];
        ws.getRow(5).values = ['27AAAAA0000A1Z5', 'TEST', 'INV-1', '01-Apr-2026', 1180, '27-Maharashtra', 'N', 'Regular B2B', 18, 1000, 0];
      } else {
        ws.getRow(4).values = ['Col A', 'Col B'];
      }
    }
    const buf32 = Buffer.from(await wb32.xlsx.writeBuffer());
    const discovered32 = await discoverGstr1WorkbookSchema(
      buf32,
      'GSTR1_Excel_Workbook_Template_V2.2.xlsx'
    );
    assert.equal(discovered32.sheetCount, 32, 'Must dynamically discover all 32 V2.2 sheets');
    assert.equal(discovered32.detectedVersion, 'V2.2');
    const discHsnB2b = discovered32.sheets.find((s) => s.sheetName === 'hsn(b2b)')!;
    const discHsnB2c = discovered32.sheets.find((s) => s.sheetName === 'hsn(b2c)')!;
    assert.ok(discHsnB2b && discHsnB2c, 'Both split HSN sheets must be discovered');
    assert.equal(discHsnB2b.detectedHeaderRow, 4);
    assert.equal(discHsnB2b.columns.length, 11);
    assert.equal(discHsnB2b.sampleRowCount, 1);
    assert.equal(discHsnB2c.detectedHeaderRow, 4);
    assert.equal(discHsnB2c.columns.length, 11);
    assert.equal(discovered32.sheets.find((s) => s.sheetName === 'Master')?.visibility, 'hidden');
    assert.notEqual(
      discovered32.structureFingerprint,
      discovered21.structureFingerprint,
      'Distinct workbook versions must produce distinct structure fingerprints'
    );

    // D4. Discover 12-sheet minimal workbook & 37-sheet hypothetical V2.3 with shifted Row 5 headers
    const wb12 = new ExcelJS.Workbook();
    for (let i = 1; i <= 12; i++) {
      wb12.addWorksheet(`Sheet_${i}`).getRow(4).values = ['HSN', 'Description', 'Taxable Value'];
    }
    const discovered12 = await discoverGstr1WorkbookSchema(
      Buffer.from(await wb12.xlsx.writeBuffer()),
      'Minimal_12_Sheet.xlsx'
    );
    assert.equal(discovered12.sheetCount, 12);

    const wb37 = new ExcelJS.Workbook();
    const shiftedSheet = wb37.addWorksheet('b2b_outward_v23');
    shiftedSheet.mergeCells('A1:E1');
    shiftedSheet.getCell('A1').value = 'Future V2.3 Shifted Header Banner';
    shiftedSheet.getCell('A2').value = 'Sub-banner';
    shiftedSheet.getCell('E4').value = { formula: 'SUM(E6:E1000)', result: 0 };
    shiftedSheet.getRow(5).values = [
      'GSTIN/UIN of Recipient', 'Receivers Name', 'Invoice Number', 'Invoice date',
      'Total Inv Amt', 'Place Of Supply', 'Reverse Charge', 'Invoice Type', 'Rate', 'Taxable Value',
    ];
    shiftedSheet.getRow(6).values = ['09AAQFK8058G1ZQ', 'BUYER A', 'V23-001', '10-May-2026', 1180, '09-Uttar Pradesh', 'N', 'Regular B2B', 18, 1000];
    shiftedSheet.getRow(7).values = ['09AAQFK8058G1ZQ', 'BUYER B', 'V23-002', '11-May-2026', 2360, '09-Uttar Pradesh', 'N', 'Regular B2B', 18, 2000];
    for (let i = 2; i <= 37; i++) {
      wb37.addWorksheet(`FutureTab_${i}`).getRow(4).values = ['Col1', 'Col2'];
    }
    const buf37 = Buffer.from(await wb37.xlsx.writeBuffer());
    const discovered37 = await discoverGstr1WorkbookSchema(buf37, 'GSTR1_V2.3_Future.xlsx');
    assert.equal(discovered37.sheetCount, 37, 'Must dynamically discover arbitrary 37-sheet workbooks');
    const discShifted = discovered37.sheets.find((s) => s.sheetName === 'b2b_outward_v23')!;
    assert.equal(
      discShifted.detectedHeaderRow,
      5,
      'Dynamic header scorer must detect shifted Row 5 headers (not hardcoded Row 4)'
    );
    assert.equal(discShifted.headerDetectionConfidence, 'high');
    assert.equal(discShifted.sampleRowStart, 6);
    assert.equal(discShifted.sampleRowEnd, 7);
    assert.equal(discShifted.sampleRowCount, 2);
    assert.equal(discShifted.columns[4].rawHeader, 'Total Inv Amt');

    // Verify manual header-row re-inspection helper works on arbitrary chosen row
    const zip37 = await JSZip.loadAsync(buf37);
    const shiftedXml = await zip37.file(discShifted.zipPath)!.async('string');
    const ss37 = zip37.file('xl/sharedStrings.xml')
      ? parseSharedStringsXml(await zip37.file('xl/sharedStrings.xml')!.async('string'))
      : [];
    const reinspectedRow6 = inspectWorksheetHeadersAtRow(shiftedXml, ss37, 6);
    assert.equal(reinspectedRow6.columns[0].rawHeader, '09AAQFK8058G1ZQ');
    assert.equal(reinspectedRow6.sampleRowCount, 1);

    // D5. Dataset Registry & Unsupported Sheet Descriptor checks
    assert.deepEqual(GSTR1_HSN_MODE_GROUPS.single, ['hsn_combined']);
    assert.deepEqual(GSTR1_HSN_MODE_GROUPS.split, ['hsn_b2b', 'hsn_b2c']);
    assert.ok(GSTR1_DATASET_REGISTRY.hsn_b2b.sheetNameAliases.some((rx) => rx.test('hsn(b2b)')));
    assert.ok(GSTR1_DATASET_REGISTRY.hsn_b2c.sheetNameAliases.some((rx) => rx.test('hsn(b2c)')));
    assert.equal(findKnownUnsupportedDescriptor('Master')?.category, 'reference_sheet');
    assert.equal(findKnownUnsupportedDescriptor('Help Instructions')?.category, 'reference_sheet');
    assert.equal(findKnownUnsupportedDescriptor('eco')?.category, 'requires_code_enhancement');
    assert.equal(findKnownUnsupportedDescriptor('supeco')?.category, 'requires_code_enhancement');
    assert.equal(findKnownUnsupportedDescriptor('b2ba')?.category, 'requires_code_enhancement');
    assert.equal(findKnownUnsupportedDescriptor('exp')?.category, 'requires_code_enhancement');
    assert.equal(findKnownUnsupportedDescriptor('table16_unknown_new'), null);

    // -------------------------------------------------------------------------
    // PART E: Phase 2 — Compatibility Reports, Draft/Active/Inactive Lifecycle,
    // Admin Mapping Edits, Live Header-Row Override Inspection, Unmapped Sheet
    // Acknowledgement, Validation Blockers & Safe Rollback
    // -------------------------------------------------------------------------

    // Confirm V2.0 is currently active before uploading V2.2 draft
    const activeBeforePhase2 = await (
      await fetch(`${baseUrl}/api/gstr1/active-template`, {
        headers: { Authorization: `Bearer ${admin.token}` },
      })
    ).json();
    assert.equal(activeBeforePhase2.activeTemplate.id, tplV20.id);

    // E1. Build a 32-sheet V2.2-style workbook (split hsn(b2b) + hsn(b2c), ECO schedules,
    //     an added column on b2b,sez,de, and a brand-new unknown sheet "table16_future" with sample rows)
    const wbV22Phase2 = new ExcelJS.Workbook();
    wbV22Phase2.addWorksheet('Help Instructions').getRow(2).values = [
      'GSTR-1 Offline Utility Workbook Version 2.2',
    ];
    wbV22Phase2.addWorksheet('b2b,sez,de').getRow(4).values = [
      'GSTIN/UIN of Recipient', 'Receiver Name', 'Invoice Number', 'Invoice date',
      'Invoice Value', 'Place Of Supply', 'Reverse Charge', 'Applicable % of Tax Rate',
      'Invoice Type', 'E-Commerce GSTIN', 'Rate', 'Taxable Value', 'Cess Amount', 'IRN Status',
    ];
    wbV22Phase2.addWorksheet('b2cl').getRow(4).values = [
      'Invoice Number', 'Invoice date', 'Invoice Value', 'Place Of Supply',
      'Applicable % of Tax Rate', 'Rate', 'Taxable Value', 'Cess Amount', 'E-Commerce GSTIN',
    ];
    wbV22Phase2.addWorksheet('b2cs').getRow(4).values = [
      'Type', 'Place Of Supply', 'Applicable % of Tax Rate', 'Rate',
      'Taxable Value', 'Cess Amount', 'E-Commerce GSTIN',
    ];
    wbV22Phase2.addWorksheet('cdnr').getRow(4).values = [
      'GSTIN/UIN of Recipient', 'Receiver Name', 'Note Number', 'Note Date',
      'Note Type', 'Place Of Supply', 'Reverse Charge', 'Note Supply Type',
      'Note Value', 'Applicable % of Tax Rate', 'Rate', 'Taxable Value', 'Cess Amount',
    ];
    wbV22Phase2.addWorksheet('cdnur').getRow(4).values = [
      'UR Type', 'Note Number', 'Note Date', 'Note Type', 'Place Of Supply',
      'Note Value', 'Applicable % of Tax Rate', 'Rate', 'Taxable Value', 'Cess Amount',
    ];
    const hsnCols = [
      'HSN', 'Description', 'UQC', 'Total Quantity', 'Total Value',
      'Rate', 'Taxable Value', 'Integrated Tax Amount', 'Central Tax Amount',
      'State/UT Tax Amount', 'Cess Amount',
    ];
    wbV22Phase2.addWorksheet('hsn(b2b)').getRow(4).values = hsnCols;
    wbV22Phase2.addWorksheet('hsn(b2c)').getRow(4).values = hsnCols;
    wbV22Phase2.addWorksheet('docs').getRow(4).values = [
      'Nature of Document', 'Sr. No. From', 'Sr. No. To', 'Total Number', 'Cancelled',
    ];
    for (const unsup of ['b2ba', 'exp', 'at', 'exemp', 'eco', 'supeco', 'b2b(eco)']) {
      const ws = wbV22Phase2.addWorksheet(unsup);
      ws.getRow(4).values = ['GSTIN', 'Taxable Value'];
      ws.getRow(5).values = ['09SAMPLE0000A1Z5', 100];
    }
    const unknownSheet = wbV22Phase2.addWorksheet('table16_future');
    unknownSheet.getRow(4).values = ['Future Field A', 'Future Field B'];
    unknownSheet.getRow(5).values = ['SAMPLE-1', 500];
    unknownSheet.getRow(6).values = ['SAMPLE-2', 750];
    const v22MasterWs = wbV22Phase2.addWorksheet('Master');
    v22MasterWs.state = 'veryHidden';
    v22MasterWs.getRow(1).values = ['POS', 'UQC'];
    v22MasterWs.getRow(2).values = ['07-Delhi', 'NOS-NUMBERS'];
    const v22Phase2Buf = Buffer.from(await wbV22Phase2.xlsx.writeBuffer());

    // Upload V2.2 as Draft
    const v22Form = new FormData();
    v22Form.append(
      'file',
      new Blob([new Uint8Array(v22Phase2Buf)], {
        type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
      }),
      'GSTR1_Excel_Workbook_Template_V2.2.xlsx'
    );
    v22Form.append('version', 'V2.2');
    const v22UploadRes = await fetch(`${baseUrl}/api/admin/gstr1/templates/upload`, {
      method: 'POST',
      headers: { Authorization: `Bearer ${admin.token}` },
      body: v22Form,
    });
    assert.equal(v22UploadRes.status, 201);
    const v22UploadJson = (await v22UploadRes.json()) as {
      template: Gstr1TemplateRecord;
      compatibilityReport: NonNullable<Gstr1TemplateRecord['compatibilityReport']>;
      validation: {
        valid: boolean;
        errors: string[];
        hsnMode: string;
        unacknowledgedSheets: string[];
      };
    };

    const tplV22 = v22UploadJson.template;
    assert.equal(tplV22.status, 'draft', 'V2.2 must upload as Draft');
    assert.equal(tplV22.comparedAgainstTemplateId, tplV20.id);
    assert.equal(v22UploadJson.validation.hsnMode, 'split');
    assert.equal(v22UploadJson.validation.valid, false, 'Unacknowledged unknown sheet must block activation');
    assert.deepEqual(v22UploadJson.validation.unacknowledgedSheets, ['table16_future']);

    // Compatibility Report assertions
    const compatV22 = v22UploadJson.compatibilityReport;
    assert.equal(compatV22.comparedAgainstVersion, 'V2.0');
    assert.equal(compatV22.hsnModeBefore, 'single');
    assert.equal(compatV22.hsnModeAfter, 'split');
    assert.equal(compatV22.readiness, 'blocked');
    assert.ok(
      compatV22.renamedOrSplitSheets.some(
        (s) =>
          s.previousSheetName === 'hsn' &&
          s.relatedSheetNames?.includes('hsn(b2b)') &&
          s.relatedSheetNames?.includes('hsn(b2c)')
      ),
      'Compatibility report must detect V2.0 single hsn -> V2.2 split hsn(b2b) + hsn(b2c)'
    );
    assert.ok(
      compatV22.addedSheets.some(
        (s) =>
          s.sheetName === 'table16_future' &&
          s.classification === 'unmapped_new' &&
          s.sampleRowCount === 2
      ),
      'Compatibility report must surface newly discovered unknown sheet with sample row count'
    );
    assert.ok(
      compatV22.changedSheets.some(
        (s) => s.sheetName === 'b2b,sez,de' && s.addedColumns?.includes('IRN Status')
      ),
      'Compatibility report must detect added column "IRN Status" on b2b,sez,de'
    );
    assert.ok(
      compatV22.codeEnhancementNotices.some((n) => n.sheetName === 'eco'),
      'Compatibility report must surface code enhancement notice for ECO schedules'
    );

    // Active template MUST still be V2.0 after V2.2 Draft upload!
    const stillActiveV20 = await (
      await fetch(`${baseUrl}/api/gstr1/active-template`, {
        headers: { Authorization: `Bearer ${admin.token}` },
      })
    ).json();
    assert.equal(stillActiveV20.activeTemplate.id, tplV20.id);

    // Staff MUST be forbidden from all Phase 2 Master Admin mapping routes
    assert.equal(
      (
        await fetch(`${baseUrl}/api/admin/gstr1/templates/${tplV22.id}/validate-mapping`, {
          method: 'POST',
          headers: { 'Content-Type': 'application/json', Authorization: `Bearer ${staff.token}` },
          body: JSON.stringify({}),
        })
      ).status,
      403
    );
    assert.equal(
      (
        await fetch(`${baseUrl}/api/admin/gstr1/templates/${tplV22.id}/re-inspect-sheet`, {
          method: 'POST',
          headers: { 'Content-Type': 'application/json', Authorization: `Bearer ${staff.token}` },
          body: JSON.stringify({ sheetName: 'b2b,sez,de', headerRow: 4 }),
        })
      ).status,
      403
    );
    assert.equal(
      (
        await fetch(`${baseUrl}/api/admin/gstr1/templates/${tplV22.id}/mapping`, {
          method: 'PUT',
          headers: { 'Content-Type': 'application/json', Authorization: `Bearer ${staff.token}` },
          body: JSON.stringify({ mappingConfig: tplV22.mappingConfig }),
        })
      ).status,
      403
    );

    // E2. Activation Safeguards: unacknowledged unknown sheet blocks activation; clearing unknown sheet is blocked
    const blockedV22Act = await fetch(
      `${baseUrl}/api/admin/gstr1/templates/${tplV22.id}/activate`,
      {
        method: 'POST',
        headers: { Authorization: `Bearer ${admin.token}` },
      }
    );
    assert.equal(blockedV22Act.status, 400);
    const blockedV22Json = (await blockedV22Act.json()) as { validationErrors: string[] };
    assert.ok(blockedV22Json.validationErrors.some((e) => /table16_future/i.test(e)));

    // Attempting to auto-clear sample rows on an unknown sheet MUST fail validation
    const unsafeUnknownConfig = JSON.parse(JSON.stringify(tplV22.mappingConfig));
    const unkEntryUnsafe = unsafeUnknownConfig.sheets.find(
      (s: { sheetName: string }) => s.sheetName === 'table16_future'
    );
    unkEntryUnsafe.sampleRowPolicy = 'clear_sample_only';
    unkEntryUnsafe.acknowledgedByAdmin = true;
    const unsafeValRes = await fetch(
      `${baseUrl}/api/admin/gstr1/templates/${tplV22.id}/validate-mapping`,
      {
        method: 'POST',
        headers: { 'Content-Type': 'application/json', Authorization: `Bearer ${admin.token}` },
        body: JSON.stringify({ mappingConfig: unsafeUnknownConfig }),
      }
    );
    assert.equal(unsafeValRes.status, 200);
    const unsafeValJson = (await unsafeValRes.json()) as {
      validation: { valid: boolean; errors: string[] };
    };
    assert.equal(unsafeValJson.validation.valid, false);
    assert.ok(unsafeValJson.validation.errors.some((e) => /preserve_untouched/i.test(e)));

    // Explicitly acknowledge table16_future as preserve_untouched -> saves & passes validation -> activates!
    const ackedV22Config = JSON.parse(JSON.stringify(tplV22.mappingConfig));
    const unkEntrySafe = ackedV22Config.sheets.find(
      (s: { sheetName: string }) => s.sheetName === 'table16_future'
    );
    unkEntrySafe.acknowledgedByAdmin = true;
    unkEntrySafe.sampleRowPolicy = 'preserve_untouched';

    const saveV22Res = await fetch(
      `${baseUrl}/api/admin/gstr1/templates/${tplV22.id}/mapping`,
      {
        method: 'PUT',
        headers: { 'Content-Type': 'application/json', Authorization: `Bearer ${admin.token}` },
        body: JSON.stringify({ mappingConfig: ackedV22Config }),
      }
    );
    assert.equal(saveV22Res.status, 200);
    const saveV22Json = (await saveV22Res.json()) as {
      template: Gstr1TemplateRecord;
      validation: { valid: boolean; hsnMode: string };
    };
    assert.equal(saveV22Json.validation.valid, true);
    assert.equal(saveV22Json.validation.hsnMode, 'split');
    assert.equal(saveV22Json.template.mappingUpdatedBy, admin.user.id);
    assert.ok(saveV22Json.template.mappingUpdatedAt);

    // E3. Live Header-Row Override Inspection + Admin Remapping on Renamed/Shifted Future V2.3 Workbook
    const wbV23Shifted = new ExcelJS.Workbook();
    const sB2b = wbV23Shifted.addWorksheet('b2b_outward_v23');
    sB2b.getCell('A1').value = 'Future GSTN V2.3 Shifted Table';
    sB2b.getRow(5).values = [
      'GSTIN/UIN of Recipient', 'Receiver Name', 'Invoice Number', 'Invoice date',
      'Total Inv Amt', 'Place Of Supply', 'Reverse Charge', 'Invoice Type',
      'Rate', 'Taxable Value', 'Cess Amount',
    ];
    sB2b.getRow(6).values = [
      '09AAQFK8058G1ZQ', 'BUYER A', 'V23-001', '10-May-2026', 1180,
      '09-Uttar Pradesh', 'N', 'Regular B2B', 18, 1000, 0,
    ];
    wbV23Shifted.addWorksheet('b2cl').getRow(4).values = [
      'Invoice Number', 'Invoice date', 'Invoice Value', 'Place Of Supply',
      'Rate', 'Taxable Value', 'Cess Amount',
    ];
    wbV23Shifted.addWorksheet('b2cs').getRow(4).values = [
      'Type', 'Place Of Supply', 'Rate', 'Taxable Value', 'Cess Amount',
    ];
    wbV23Shifted.addWorksheet('cdnr').getRow(4).values = [
      'GSTIN/UIN of Recipient', 'Note Number', 'Note Date', 'Note Type',
      'Place Of Supply', 'Note Value', 'Rate', 'Taxable Value', 'Cess Amount',
    ];
    wbV23Shifted.addWorksheet('cdnur').getRow(4).values = [
      'UR Type', 'Note Number', 'Note Date', 'Note Type',
      'Place Of Supply', 'Note Value', 'Rate', 'Taxable Value', 'Cess Amount',
    ];
    wbV23Shifted.addWorksheet('hsn').getRow(4).values = hsnCols;
    wbV23Shifted.addWorksheet('docs').getRow(4).values = [
      'Nature of Document', 'Sr. No. From', 'Sr. No. To', 'Total Number', 'Cancelled',
    ];
    const v23Buf = Buffer.from(await wbV23Shifted.xlsx.writeBuffer());

    const v23Form = new FormData();
    v23Form.append(
      'file',
      new Blob([new Uint8Array(v23Buf)], {
        type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
      }),
      'GSTR1_V2.3_Renamed.xlsx'
    );
    const v23UploadRes = await fetch(`${baseUrl}/api/admin/gstr1/templates/upload`, {
      method: 'POST',
      headers: { Authorization: `Bearer ${admin.token}` },
      body: v23Form,
    });
    assert.equal(v23UploadRes.status, 201);
    const v23UploadJson = (await v23UploadRes.json()) as {
      template: Gstr1TemplateRecord;
      validation: { valid: boolean; errors: string[] };
    };
    const tplV23 = v23UploadJson.template;
    assert.equal(v23UploadJson.validation.valid, false, 'Renamed b2b_outward_v23 must NOT be silently auto-mapped');
    const renamedEntry = tplV23.mappingConfig!.sheets.find(
      (s) => s.sheetName === 'b2b_outward_v23'
    )!;
    assert.equal(renamedEntry.classification, 'unmapped_new');
    assert.equal(renamedEntry.datasetKey, undefined);
    assert.equal(renamedEntry.suggestedDatasetKey, 'b2b_sez_de', 'Should provide non-binding suggestion only');

    // Live Re-Inspect Row 5 via HTTP API
    const reInspectRes = await fetch(
      `${baseUrl}/api/admin/gstr1/templates/${tplV23.id}/re-inspect-sheet`,
      {
        method: 'POST',
        headers: { 'Content-Type': 'application/json', Authorization: `Bearer ${admin.token}` },
        body: JSON.stringify({
          sheetName: 'b2b_outward_v23',
          headerRow: 5,
          datasetKey: 'b2b_sez_de',
        }),
      }
    );
    assert.equal(reInspectRes.status, 200);
    const reInspectJson = (await reInspectRes.json()) as {
      headerRow: number;
      columns: Array<{ colIndex: number; colLetter: string; rawHeader: string }>;
      sampleRowCount: number;
      suggestedColumnMappings: Record<string, { colIndex: number; colLetter: string; headerText: string }>;
    };
    assert.equal(reInspectJson.headerRow, 5);
    assert.equal(reInspectJson.sampleRowCount, 1);
    const invValCol = reInspectJson.columns.find((c) => c.rawHeader === 'Total Inv Amt');
    assert.ok(invValCol, 'Re-inspection of Row 5 must expose renamed column "Total Inv Amt"');
    assert.equal(
      reInspectJson.suggestedColumnMappings.invoiceValue,
      undefined,
      'Must never silently guess unrecognized column "Total Inv Amt"'
    );

    // Master Admin explicitly maps b2b_outward_v23 -> b2b_sez_de on Row 5 and binds "Total Inv Amt" -> invoiceValue
    const v23MappedConfig = JSON.parse(JSON.stringify(tplV23.mappingConfig));
    const v23B2bEntry = v23MappedConfig.sheets.find(
      (s: { sheetName: string }) => s.sheetName === 'b2b_outward_v23'
    );
    v23B2bEntry.classification = 'required';
    v23B2bEntry.sampleRowPolicy = 'clear_and_populate';
    v23B2bEntry.datasetKey = 'b2b_sez_de';
    v23B2bEntry.headerRow = 5;
    v23B2bEntry.columnMappings = {
      ...reInspectJson.suggestedColumnMappings,
      invoiceValue: {
        colIndex: invValCol!.colIndex,
        colLetter: invValCol!.colLetter,
        headerText: invValCol!.rawHeader,
      },
    };

    const saveV23Res = await fetch(
      `${baseUrl}/api/admin/gstr1/templates/${tplV23.id}/mapping`,
      {
        method: 'PUT',
        headers: { 'Content-Type': 'application/json', Authorization: `Bearer ${admin.token}` },
        body: JSON.stringify({ mappingConfig: v23MappedConfig }),
      }
    );
    assert.equal(saveV23Res.status, 200);
    const saveV23Json = (await saveV23Res.json()) as { validation: { valid: boolean } };
    assert.equal(saveV23Json.validation.valid, true, 'Explicit Admin remapping must clear all blockers');

    // Activate V2.2, then Rollback to V2.0 and confirm V2.0 export still works identically
    const actV22Res = await fetch(
      `${baseUrl}/api/admin/gstr1/templates/${tplV22.id}/activate`,
      {
        method: 'POST',
        headers: { Authorization: `Bearer ${admin.token}` },
      }
    );
    assert.equal(actV22Res.status, 200);

    // Rollback to V2.0
    const rollbackV20Res = await fetch(
      `${baseUrl}/api/admin/gstr1/templates/${tplV20.id}/activate`,
      {
        method: 'POST',
        headers: { Authorization: `Bearer ${admin.token}` },
      }
    );
    assert.equal(rollbackV20Res.status, 200);
    const rollbackCheck = await (
      await fetch(`${baseUrl}/api/gstr1/active-template`, {
        headers: { Authorization: `Bearer ${admin.token}` },
      })
    ).json();
    assert.equal(rollbackCheck.activeTemplate.id, tplV20.id);

    // Verify existing V2.0 export behavior remains completely unchanged after rollback
    const postRollbackExport = await fetch(`${baseUrl}/api/clients/${client1.id}/gstr1/export`, {
      method: 'POST',
      headers: { 'Content-Type': 'application/json', Authorization: `Bearer ${staff.token}` },
      body: JSON.stringify({ financialYear: '2026-27', returnPeriod: '10/2026' }),
    });
    assert.equal(postRollbackExport.status, 201);

    // =========================================================================
    // PART F: Phase 3 — Dynamic Mapping-Driven Converter & Split-HSN Acceptance
    // =========================================================================

    // Record SHA-256 hashes of original template binaries on disk before Phase 3 exports
    const readTemplateDiskHash = async (storedFilePath: string): Promise<string> => {
      const full = path.join(tmpStorageDir, 'templates', storedFilePath);
      const buf = await fs.readFile(full);
      return crypto.createHash('sha256').update(buf).digest('hex');
    };
    const v20HashBefore = await readTemplateDiskHash(tplV20.storedFilePath);
    const v22HashBefore = await readTemplateDiskHash(tplV22.storedFilePath);
    const v23HashBefore = await readTemplateDiskHash(tplV23.storedFilePath);

    // F1. V2.2 Split-HSN (hsn(b2b) + hsn(b2c)) Conversion, Reconciliation & Untouched Sheet Preservation
    const actV22Phase3Res = await fetch(
      `${baseUrl}/api/admin/gstr1/templates/${tplV22.id}/activate`,
      {
        method: 'POST',
        headers: { Authorization: `Bearer ${admin.token}` },
      }
    );
    assert.equal(actV22Phase3Res.status, 200);

    const previewV22Res = await fetch(`${baseUrl}/api/clients/${client1.id}/gstr1/preview`, {
      method: 'POST',
      headers: { 'Content-Type': 'application/json', Authorization: `Bearer ${staff.token}` },
      body: JSON.stringify({ financialYear: '2026-27', returnPeriod: '10/2026' }),
    });
    assert.equal(previewV22Res.status, 200);
    const previewV22Json = (await previewV22Res.json()) as {
      activeTemplate: Gstr1TemplateRecord;
      summary: Gstr1ExportRecord['summary'];
    };
    assert.equal(previewV22Json.summary.canExport, true);
    assert.equal(previewV22Json.summary.templateVersion, 'V2.2');
    assert.equal(previewV22Json.summary.hsnMode, 'split');
    assert.ok(Array.isArray(previewV22Json.summary.mappedSheetRowCounts));
    const v22MappedNames = previewV22Json.summary.mappedSheetRowCounts!.map((m) => m.sheetName);
    assert.ok(v22MappedNames.includes('hsn(b2b)'), 'V2.2 preview must report hsn(b2b) separately');
    assert.ok(v22MappedNames.includes('hsn(b2c)'), 'V2.2 preview must report hsn(b2c) separately');
    assert.ok(!v22MappedNames.includes('hsn'), 'V2.2 preview must not report combined hsn');
    assert.ok((previewV22Json.summary.preservedSheetCount ?? 0) >= 10);

    const exportV22Res = await fetch(`${baseUrl}/api/clients/${client1.id}/gstr1/export`, {
      method: 'POST',
      headers: { 'Content-Type': 'application/json', Authorization: `Bearer ${staff.token}` },
      body: JSON.stringify({ financialYear: '2026-27', returnPeriod: '10/2026' }),
    });
    assert.equal(exportV22Res.status, 201);
    const { exportRecord: exportV22 } = (await exportV22Res.json()) as {
      exportRecord: Gstr1ExportRecord;
    };
    assert.equal(exportV22.templateId, tplV22.id);
    assert.equal(exportV22.templateVersion, 'V2.2');
    assert.ok(exportV22.mappingSnapshot, 'Export record must persist frozen mappingSnapshot');
    assert.equal(exportV22.mappingSnapshot!.hsnMode, 'split');
    assert.ok(
      exportV22.mappingSnapshot!.sheets.some(
        (s) => s.sheetName === 'hsn(b2b)' && s.datasetKey === 'hsn_b2b'
      )
    );
    assert.ok(
      exportV22.mappingSnapshot!.sheets.some(
        (s) => s.sheetName === 'hsn(b2c)' && s.datasetKey === 'hsn_b2c'
      )
    );

    const dlV22Res = await fetch(
      `${baseUrl}/api/clients/${client1.id}/gstr1/exports/${exportV22.id}/download`,
      { headers: { Authorization: `Bearer ${staff.token}` } }
    );
    assert.equal(dlV22Res.status, 200);
    const exportV22Buf = Buffer.from(await dlV22Res.arrayBuffer());

    // Reopen V2.2 workbook with ExcelJS and verify split HSN rows & reconciliation
    const wbOutV22 = new ExcelJS.Workbook();
    await wbOutV22.xlsx.load(exportV22Buf as unknown as ArrayBuffer);

    const readHsnRowsFromWs = (ws: ExcelJS.Worksheet, startRow = 5) => {
      const out: Array<{
        hsn: string;
        desc: string;
        uqc: string;
        qty: number;
        totalValue: number;
        rate: number;
        taxable: number;
      }> = [];
      for (let r = startRow; r <= ws.rowCount; r++) {
        const code = ws.getRow(r).getCell(1).value;
        if (!code) continue;
        out.push({
          hsn: String(code),
          desc: String(ws.getRow(r).getCell(2).value || ''),
          uqc: String(ws.getRow(r).getCell(3).value || ''),
          qty: Number(ws.getRow(r).getCell(4).value || 0),
          totalValue: Number(ws.getRow(r).getCell(5).value || 0),
          rate: Number(ws.getRow(r).getCell(6).value || 0),
          taxable: Number(ws.getRow(r).getCell(7).value || 0),
        });
      }
      return out;
    };

    const wsHsnB2b = wbOutV22.getWorksheet('hsn(b2b)')!;
    const wsHsnB2c = wbOutV22.getWorksheet('hsn(b2c)')!;
    assert.ok(wsHsnB2b && wsHsnB2c, 'Both split HSN worksheets must exist in V2.2 export');

    const b2bHsnRows = readHsnRowsFromWs(wsHsnB2b, 5);
    const b2cHsnRows = readHsnRowsFromWs(wsHsnB2c, 5);

    // B2B HSN must aggregate all 996712 NOS @ 18% items into ONE row netted with CDNR Credit Note (26984 - 1000 = 25984, qty 3)
    const b2b996712Rows = b2bHsnRows.filter((r) => r.hsn === '996712');
    assert.equal(b2b996712Rows.length, 1, 'All B2B/CDNR 996712 NOS @ 18% items must collapse into ONE hsn(b2b) row');
    assert.equal(b2b996712Rows[0].uqc, 'NOS-NUMBERS');
    assert.equal(b2b996712Rows[0].qty, 3);
    assert.equal(b2b996712Rows[0].taxable, 25984, 'CDNR Credit Note must subtract strictly from hsn(b2b)');
    assert.ok(
      !b2bHsnRows.some((r) => r.hsn === '848180' || r.hsn === '401693'),
      'Unregistered B2CL/B2CS/CDNUR HSN items must NOT leak into hsn(b2b)'
    );

    // B2C HSN must contain B2CL + CDNUR Debit Note (848180: 120k + 20k = 140k) and B2CS (401693: 8k)
    const b2cValve = b2cHsnRows.find((r) => r.hsn === '848180');
    assert.ok(b2cValve, 'B2CL/CDNUR HSN 848180 must appear in hsn(b2c)');
    assert.equal(b2cValve.qty, 14);
    assert.equal(b2cValve.taxable, 140000, 'CDNUR Debit Note must add strictly to hsn(b2c)');
    const b2cGasket = b2cHsnRows.find((r) => r.hsn === '401693');
    assert.ok(b2cGasket, 'B2CS HSN 401693 must appear in hsn(b2c)');
    assert.equal(b2cGasket.qty, 8);
    assert.equal(b2cGasket.taxable, 8000);
    assert.ok(
      !b2cHsnRows.some((r) => r.hsn === '996712'),
      'Registered B2B/CDNR SAC 996712 must NOT leak into hsn(b2c)'
    );

    // Exact split-HSN taxable reconciliation: sum(hsn(b2b)) + sum(hsn(b2c)) === net totalTaxableValue
    const sumB2bTaxable = b2bHsnRows.reduce((s, r) => s + r.taxable, 0);
    const sumB2cTaxable = b2cHsnRows.reduce((s, r) => s + r.taxable, 0);
    assert.equal(sumB2bTaxable, 35984);
    assert.equal(sumB2cTaxable, 148000);
    assert.equal(
      Number((sumB2bTaxable + sumB2cTaxable).toFixed(2)),
      Number(exportV22.summary.totalTaxableValue),
      'Split HSN(B2B) + HSN(B2C) taxable totals must exactly equal net outward taxable value'
    );

    // Raw OOXML ZIP byte-for-byte preservation for untouched unsupported & unknown worksheets
    const origV22Zip = await JSZip.loadAsync(v22Phase2Buf);
    const outV22Zip = await JSZip.loadAsync(exportV22Buf);
    assert.equal(outV22Zip.file('xl/calcChain.xml'), null, 'calcChain.xml must be dropped on export');
    const outV22WorkbookXml = await outV22Zip.file('xl/workbook.xml')!.async('string');
    assert.ok(
      outV22WorkbookXml.includes('fullCalcOnLoad="1"'),
      'Exported V2.2 workbook must force Excel recalculation on open'
    );
    const origDiscV22 = tplV22.discoveredSchema!;
    for (const preservedName of ['eco', 'b2ba', 'table16_future', 'Master', 'Help Instructions']) {
      const sheetMeta = origDiscV22.sheets.find((s) => s.sheetName === preservedName)!;
      assert.ok(sheetMeta, `Expected discovered sheet ${preservedName}`);
      const origXml = await origV22Zip.file(sheetMeta.zipPath)!.async('string');
      const outXml = await outV22Zip.file(sheetMeta.zipPath)!.async('string');
      assert.equal(
        outXml,
        origXml,
        `Preserved worksheet "${preservedName}" XML must remain 100% byte-for-byte identical`
      );
    }
    assert.equal(wbOutV22.getWorksheet('table16_future')!.getRow(5).getCell(1).value, 'SAMPLE-1');
    assert.equal(wbOutV22.getWorksheet('eco')!.getRow(5).getCell(1).value, '09SAMPLE0000A1Z5');
    assert.equal(wbOutV22.getWorksheet('Master')!.state, 'veryHidden');

    // F2. Renamed Sheet + Shifted Row 5 Header + Renamed Column ("Total Inv Amt") — Zero Code Changes!
    const actV23Res = await fetch(
      `${baseUrl}/api/admin/gstr1/templates/${tplV23.id}/activate`,
      {
        method: 'POST',
        headers: { Authorization: `Bearer ${admin.token}` },
      }
    );
    assert.equal(actV23Res.status, 200);

    const previewV23Res = await fetch(`${baseUrl}/api/clients/${client1.id}/gstr1/preview`, {
      method: 'POST',
      headers: { 'Content-Type': 'application/json', Authorization: `Bearer ${staff.token}` },
      body: JSON.stringify({ financialYear: '2026-27', returnPeriod: '10/2026' }),
    });
    assert.equal(previewV23Res.status, 200);
    const previewV23Json = (await previewV23Res.json()) as {
      summary: Gstr1ExportRecord['summary'];
    };
    assert.equal(previewV23Json.summary.canExport, true);
    const renamedSummaryItem = previewV23Json.summary.mappedSheetRowCounts?.find(
      (m) => m.sheetName === 'b2b_outward_v23'
    );
    assert.ok(renamedSummaryItem, 'Preview must show renamed target worksheet b2b_outward_v23');
    assert.equal(renamedSummaryItem.headerRow, 5);
    assert.equal(renamedSummaryItem.rowCount, 3);

    const exportV23Res = await fetch(`${baseUrl}/api/clients/${client1.id}/gstr1/export`, {
      method: 'POST',
      headers: { 'Content-Type': 'application/json', Authorization: `Bearer ${staff.token}` },
      body: JSON.stringify({ financialYear: '2026-27', returnPeriod: '10/2026' }),
    });
    assert.equal(exportV23Res.status, 201);
    const { exportRecord: exportV23 } = (await exportV23Res.json()) as {
      exportRecord: Gstr1ExportRecord;
    };
    assert.equal(exportV23.templateId, tplV23.id);
    assert.equal(exportV23.mappingSnapshot?.hsnMode, 'single');

    const dlV23Res = await fetch(
      `${baseUrl}/api/clients/${client1.id}/gstr1/exports/${exportV23.id}/download`,
      { headers: { Authorization: `Bearer ${staff.token}` } }
    );
    assert.equal(dlV23Res.status, 200);
    const exportV23Buf = Buffer.from(await dlV23Res.arrayBuffer());
    const wbOutV23 = new ExcelJS.Workbook();
    await wbOutV23.xlsx.load(exportV23Buf as unknown as ArrayBuffer);
    const wsRenamedB2b = wbOutV23.getWorksheet('b2b_outward_v23')!;
    assert.equal(wsRenamedB2b.getCell('A1').value, 'Future GSTN V2.3 Shifted Table');
    assert.equal(
      wsRenamedB2b.getRow(5).getCell(5).value,
      'Total Inv Amt',
      'Row 5 renamed header must remain intact'
    );
    // Data starts on Row 6 (shifted header Row 5), replacing sample V23-001!
    assert.equal(wsRenamedB2b.getRow(6).getCell(3).value, 'ASR-101');
    assert.equal(
      wsRenamedB2b.getRow(6).getCell(5).value,
      8241,
      'Invoice Value must populate dynamically into renamed column "Total Inv Amt" on Row 6'
    );
    assert.equal(wsRenamedB2b.getRow(7).getCell(3).value, 'ASR-102');
    assert.equal(wsRenamedB2b.getRow(8).getCell(3).value, 'ASR-102');
    assert.equal(wsRenamedB2b.getRow(9).getCell(3).value, null, 'No leftover sample rows after Row 8');

    // F3. Zero-Row Clearing, clear_sample_only Policy, & preserve_untouched Policy Verification
    const wbPolicyTest = new ExcelJS.Workbook();
    const pB2b = wbPolicyTest.addWorksheet('b2b,sez,de');
    pB2b.getRow(4).values = [
      'GSTIN/UIN of Recipient', 'Receiver Name', 'Invoice Number', 'Invoice date',
      'Invoice Value', 'Place Of Supply', 'Reverse Charge', 'Invoice Type',
      'Rate', 'Taxable Value', 'Cess Amount',
    ];
    pB2b.getRow(5).values = ['09OLD0000000001', 'OLD', 'OLD-1', '01-Jan-2026', 118, '09-Uttar Pradesh', 'N', 'Regular B2B', 18, 100, 0];
    const pB2cl = wbPolicyTest.addWorksheet('b2cl');
    pB2cl.getRow(4).values = [
      'Invoice Number', 'Invoice date', 'Invoice Value', 'Place Of Supply', 'Rate', 'Taxable Value', 'Cess Amount',
    ];
    pB2cl.getRow(5).values = ['B2CL-SAMPLE', '01-Jan-2026', 300000, '27-Maharashtra', 18, 254237, 0];
    const pHsn = wbPolicyTest.addWorksheet('hsn');
    pHsn.getRow(4).values = hsnCols;
    pHsn.getRow(5).values = ['9999', 'SAMPLE HSN', 'NOS-NUMBERS', 1, 118, 18, 100, 18, 0, 0, 0];
    const pDocs = wbPolicyTest.addWorksheet('docs');
    pDocs.getRow(4).values = ['Nature of Document', 'Sr. No. From', 'Sr. No. To', 'Total Number', 'Cancelled'];
    pDocs.getRow(5).values = ['Invoices for outward supply', 'SAMPLE-1', 'SAMPLE-9', 9, 0];
    const pClearOnly = wbPolicyTest.addWorksheet('optional_scratch');
    pClearOnly.getRow(4).values = ['Scratch Col A', 'Scratch Col B'];
    pClearOnly.getRow(5).values = ['MUST-BE-CLEARED', 999];
    const pUnknownKeep = wbPolicyTest.addWorksheet('table99_unknown');
    pUnknownKeep.getRow(4).values = ['Future Col'];
    pUnknownKeep.getRow(5).values = ['MUST-STAY-UNTOUCHED'];
    const policyTplBuf = Buffer.from(await wbPolicyTest.xlsx.writeBuffer());

    const { inspectAndBuildDraftGstr1Template } = await import('../src/server/gstr1Template.ts');
    const policyDraft = await inspectAndBuildDraftGstr1Template(policyTplBuf, 'PolicyTest_V2.4.xlsx');
    const policyMapping = JSON.parse(JSON.stringify(policyDraft.mappingConfig));
    const scratchEntry = policyMapping.sheets.find(
      (s: { sheetName: string }) => s.sheetName === 'optional_scratch'
    );
    scratchEntry.classification = 'optional';
    scratchEntry.sampleRowPolicy = 'clear_sample_only';
    const unkKeepEntry = policyMapping.sheets.find(
      (s: { sheetName: string }) => s.sheetName === 'table99_unknown'
    );
    unkKeepEntry.acknowledgedByAdmin = true;
    unkKeepEntry.sampleRowPolicy = 'preserve_untouched';
    policyMapping.acknowledgedUnmappedSheets = ['table99_unknown'];

    const policyTemplateRecord: Gstr1TemplateRecord = {
      id: 'tpl-policy-test',
      filename: 'PolicyTest_V2.4.xlsx',
      version: 'V2.4',
      storedFilePath: 'dummy.xlsx',
      fileSizeBytes: policyTplBuf.length,
      status: 'active',
      validatedSheets: [],
      validationSummary: { allSheetNames: policyDraft.allSheetNames },
      schemaVersion: 2,
      discoveredSchema: policyDraft.discoveredSchema,
      mappingConfig: policyMapping,
      uploadedBy: admin.user.id,
      uploadedAt: new Date().toISOString(),
    };

    const policyClient: ClientRecord = {
      id: 'p3-client',
      name: 'Phase3 Test Co',
      gstin: '07AABCU9603R1ZM',
      stateCode: '07',
      defaultFinancialYear: '2026-27',
      defaultReturnPeriod: '10/2026',
      createdBy: admin.user.id,
      createdAt: new Date().toISOString(),
      updatedAt: new Date().toISOString(),
    };

    const mkLine = (
      description: string,
      hsnCode: string,
      quantity: number,
      units: string,
      rate: number,
      gstRate: number
    ) => ({
      id: crypto.randomUUID(),
      slNo: 1,
      description,
      hsnCode,
      quantity: String(quantity),
      units,
      rate: rate.toFixed(2),
      discount: '0.00',
      taxableValue: (quantity * rate).toFixed(2),
      gstRate: String(gstRate),
      cgstRate: '0',
      cgstAmount: '0.00',
      sgstRate: '0',
      sgstAmount: '0.00',
      igstRate: '0',
      igstAmount: '0.00',
      cessAmount: '0.00',
      lineTotal: '0.00',
    });

    const singleB2bInvOnly = makeSalesInvoice(policyClient, {
      id: 'p3-single-b2b',
      invoiceNumber: 'P3-001',
      invoiceDate: '2026-10-12',
      receiverName: 'ALPHA CORP',
      receiverGstin: '09AAQFK8058G1ZQ',
      placeOfSupply: '09-Uttar Pradesh',
      taxTreatment: 'inter',
      items: [mkLine('Steel Rod', '7214', 10, 'KGS', 1000, 18)],
    });

    const policyPrepared = previewAndValidateGstr1({
      client: policyClient,
      salesInvoices: [singleB2bInvOnly],
      creditDebitNotes: [],
      activeTemplate: policyTemplateRecord,
    });
    assert.equal(policyPrepared.summary.canExport, true);
    assert.deepEqual(policyPrepared.summary.clearedOnlySheetNames, ['optional_scratch']);

    const policyOutBuf = await populateGstr1TemplateWorkbook({
      templateBuffer: policyTplBuf,
      template: policyTemplateRecord,
      prepared: policyPrepared,
    });
    const wbPolicyOut = new ExcelJS.Workbook();
    await wbPolicyOut.xlsx.load(policyOutBuf as unknown as ArrayBuffer);
    assert.equal(wbPolicyOut.getWorksheet('b2b,sez,de')!.getRow(5).getCell(3).value, 'P3-001');
    assert.equal(
      wbPolicyOut.getWorksheet('b2cl')!.getRow(5).getCell(1).value,
      null,
      'Zero-row clear_and_populate worksheet (b2cl) must clear sample rows'
    );
    assert.equal(
      wbPolicyOut.getWorksheet('optional_scratch')!.getRow(5).getCell(1).value,
      null,
      'clear_sample_only worksheet must clear sample rows without populating'
    );
    assert.equal(
      wbPolicyOut.getWorksheet('optional_scratch')!.getRow(4).getCell(1).value,
      'Scratch Col A',
      'clear_sample_only worksheet must preserve header row'
    );
    assert.equal(
      wbPolicyOut.getWorksheet('table99_unknown')!.getRow(5).getCell(1).value,
      'MUST-STAY-UNTOUCHED',
      'preserve_untouched unknown worksheet must remain intact'
    );

    // F4. Blocking Export on Unmapped Required Dataset, Incomplete Split HSN, & Unmapped Compliance Field
    // Case A: Unmapped required dataset (client has B2CS invoice, template omits b2cs)
    const b2csInv = makeSalesInvoice(policyClient, {
      id: 'p3-b2cs-1',
      invoiceNumber: 'P3-B2CS-1',
      invoiceDate: '2026-10-12',
      receiverName: 'Walk-in Customer',
      receiverGstin: '',
      placeOfSupply: '07-Delhi',
      taxTreatment: 'intra',
      items: [mkLine('Gasket', '401693', 2, 'PCS', 500, 18)],
    });
    const unmappedDatasetPreview = previewAndValidateGstr1({
      client: policyClient,
      salesInvoices: [singleB2bInvOnly, b2csInv],
      creditDebitNotes: [],
      activeTemplate: policyTemplateRecord, // does NOT map b2cs!
    });
    assert.equal(unmappedDatasetPreview.summary.canExport, false);
    assert.ok(
      unmappedDatasetPreview.summary.blockingErrors.some(
        (e) => e.code === 'UNMAPPED_REQUIRED_DATASET' && e.documentNumber === 'b2cs'
      ),
      'Must block export with UNMAPPED_REQUIRED_DATASET when client has B2CS data but active template lacks b2cs mapping'
    );
    await assert.rejects(
      populateGstr1TemplateWorkbook({
        templateBuffer: policyTplBuf,
        template: policyTemplateRecord,
        prepared: unmappedDatasetPreview,
      }),
      /silent data loss|no worksheet mapped/i,
      'Direct populateGstr1TemplateWorkbook call must also refuse to silently drop unmapped dataset'
    );

    // Case B: Incomplete split HSN (hsn_b2b mapped, hsn_b2c missing)
    const incompleteSplitTpl: Gstr1TemplateRecord = JSON.parse(JSON.stringify(tplV22));
    const hsnB2cEntryDrop = incompleteSplitTpl.mappingConfig!.sheets.find(
      (s) => s.sheetName === 'hsn(b2c)'
    )!;
    hsnB2cEntryDrop.classification = 'unsupported_preserve';
    hsnB2cEntryDrop.sampleRowPolicy = 'preserve_untouched';
    delete hsnB2cEntryDrop.datasetKey;
    const incompleteSplitPreview = previewAndValidateGstr1({
      client: policyClient,
      salesInvoices: [singleB2bInvOnly, b2csInv],
      creditDebitNotes: [],
      activeTemplate: incompleteSplitTpl,
    });
    assert.equal(incompleteSplitPreview.summary.canExport, false);
    assert.ok(
      incompleteSplitPreview.summary.blockingErrors.some((e) => e.code === 'UNMAPPED_HSN_DATASET'),
      'Incomplete split HSN mapping must block export with UNMAPPED_HSN_DATASET'
    );

    // Case C: Unmapped compliance-critical optional column (E-Commerce GSTIN present on invoice, absent in template mapping)
    const ecomInv = makeSalesInvoice(policyClient, {
      id: 'p3-ecom-1',
      invoiceNumber: 'P3-ECO-1',
      invoiceDate: '2026-10-12',
      receiverName: 'ALPHA CORP',
      receiverGstin: '09AAQFK8058G1ZQ',
      placeOfSupply: '09-Uttar Pradesh',
      taxTreatment: 'inter',
      ecommerceGstin: '29AABCT1332L000',
      items: [mkLine('Steel Rod', '7214', 10, 'KGS', 1000, 18)],
    });
    const ecomBlockedPreview = previewAndValidateGstr1({
      client: policyClient,
      salesInvoices: [ecomInv],
      creditDebitNotes: [],
      activeTemplate: policyTemplateRecord, // policyTemplateRecord's b2b,sez,de has no E-Commerce GSTIN column
    });
    assert.equal(ecomBlockedPreview.summary.canExport, false);
    assert.ok(
      ecomBlockedPreview.summary.blockingErrors.some((e) => e.code === 'UNMAPPED_COMPLIANCE_FIELD'),
      'Must block export when client has E-Commerce GSTIN data that active template cannot map'
    );

    // Case D: Missing mandatory HSN on invoice line item blocks export
    const noHsnInv = makeSalesInvoice(policyClient, {
      id: 'p3-nohsn-1',
      invoiceNumber: 'P3-NOHSN',
      invoiceDate: '2026-10-12',
      receiverName: 'ALPHA CORP',
      receiverGstin: '09AAQFK8058G1ZQ',
      placeOfSupply: '09-Uttar Pradesh',
      taxTreatment: 'inter',
      items: [mkLine('Mystery Item', '', 1, 'NOS', 1000, 18)],
    });
    const noHsnPreview = previewAndValidateGstr1({
      client: policyClient,
      salesInvoices: [noHsnInv],
      creditDebitNotes: [],
      activeTemplate: policyTemplateRecord,
    });
    assert.equal(noHsnPreview.summary.canExport, false);
    assert.ok(noHsnPreview.summary.blockingErrors.some((e) => e.code === 'MISSING_HSN'));

    // F5. Rollback (V2.3 -> V2.0), Historical Export Immutability & Original Template Binary Immutability
    const rollbackFinalRes = await fetch(
      `${baseUrl}/api/admin/gstr1/templates/${tplV20.id}/activate`,
      {
        method: 'POST',
        headers: { Authorization: `Bearer ${admin.token}` },
      }
    );
    assert.equal(rollbackFinalRes.status, 200);

    // Historical V2.2 & V2.3 exports remain downloadable & unchanged after rolling back to V2.0!
    const histDlV22 = await fetch(
      `${baseUrl}/api/clients/${client1.id}/gstr1/exports/${exportV22.id}/download`,
      { headers: { Authorization: `Bearer ${staff.token}` } }
    );
    assert.equal(histDlV22.status, 200);
    const histV22Buf = Buffer.from(await histDlV22.arrayBuffer());
    assert.equal(
      crypto.createHash('sha256').update(histV22Buf).digest('hex'),
      crypto.createHash('sha256').update(exportV22Buf).digest('hex'),
      'Historical V2.2 export file must remain byte-for-byte immutable after rollback to V2.0'
    );

    const histDlV23 = await fetch(
      `${baseUrl}/api/clients/${client1.id}/gstr1/exports/${exportV23.id}/download`,
      { headers: { Authorization: `Bearer ${staff.token}` } }
    );
    assert.equal(histDlV23.status, 200);
    const histV23Buf = Buffer.from(await histDlV23.arrayBuffer());
    assert.equal(
      crypto.createHash('sha256').update(histV23Buf).digest('hex'),
      crypto.createHash('sha256').update(exportV23Buf).digest('hex'),
      'Historical V2.3 export file must remain byte-for-byte immutable after rollback to V2.0'
    );

    // Export history retains distinct templateVersion & frozen mappingSnapshot for every export
    const historyListJson = (await (
      await fetch(`${baseUrl}/api/clients/${client1.id}/gstr1/exports`, {
        headers: { Authorization: `Bearer ${staff.token}` },
      })
    ).json()) as { exports: Gstr1ExportRecord[] };
    const histRecV22 = historyListJson.exports.find((e) => e.id === exportV22.id);
    const histRecV23 = historyListJson.exports.find((e) => e.id === exportV23.id);
    assert.equal(histRecV22?.templateVersion, 'V2.2');
    assert.equal(histRecV22?.mappingSnapshot?.hsnMode, 'split');
    assert.equal(histRecV23?.templateVersion, tplV23.version);
    assert.ok(
      histRecV23?.mappingSnapshot?.sheets.some(
        (s) => s.sheetName === 'b2b_outward_v23' && s.headerRow === 5
      )
    );

    // Fresh export after rollback produces V2.0 single-HSN workbook
    const freshV20Res = await fetch(`${baseUrl}/api/clients/${client1.id}/gstr1/export`, {
      method: 'POST',
      headers: { 'Content-Type': 'application/json', Authorization: `Bearer ${staff.token}` },
      body: JSON.stringify({ financialYear: '2026-27', returnPeriod: '10/2026' }),
    });
    assert.equal(freshV20Res.status, 201);
    const { exportRecord: freshV20 } = (await freshV20Res.json()) as {
      exportRecord: Gstr1ExportRecord;
    };
    assert.equal(freshV20.templateVersion, 'V2.0');
    assert.equal(freshV20.mappingSnapshot?.hsnMode, 'single');

    // Original template binaries on disk MUST remain 100% untouched (identical SHA-256)
    assert.equal(await readTemplateDiskHash(tplV20.storedFilePath), v20HashBefore);
    assert.equal(await readTemplateDiskHash(tplV22.storedFilePath), v22HashBefore);
    assert.equal(await readTemplateDiskHash(tplV23.storedFilePath), v23HashBefore);

    // -------------------------------------------------------------------------
    // PART G: Mandatory HSN Default Rules & Aggregation Key (V2.0 + V2.2)
    // -------------------------------------------------------------------------
    const hsnRulesClient: ClientRecord = {
      id: 'client-hsn-defaults',
      name: 'LEGOMARK HSN DEFAULTS CORP',
      gstin: '07DRCPS8617F2ZH',
      stateCode: '07',
      defaultFinancialYear: '2026-27',
      defaultReturnPeriod: '10/2026',
      createdBy: admin.user.id,
      createdAt: '2026-10-01T00:00:00.000Z',
      updatedAt: '2026-10-01T00:00:00.000Z',
    };

    // Exact example from specification (B2B):
    // 1) 996712 | Agency Charges | Missing UQC ('') | Missing Quantity ('') | 18%
    // 2) 996712 | CFS Charges    | Missing UQC (null) | Missing Quantity (null) | 18%
    // 3) 996712 | Yard Charges   | NOS              | 2                      | 18%
    // -> Must collapse into EXACTLY ONE row: HSN 996712, UQC NOS-NUMBERS, Qty 4!
    const hsnDefaultB2bInv: ExtractedInvoice = {
      id: 'inv-hsn-def-b2b',
      batchId: 'batch-hsn-def',
      clientId: hsnRulesClient.id,
      category: 'sales',
      financialYear: '2026-27',
      returnPeriod: '10/2026',
      pageStart: 1,
      pageEnd: 1,
      docType: 'Invoice',
      invoiceNumber: 'HSN-DEF-001',
      normalizedInvoiceNo: 'HSNDEF001',
      invoiceDate: '2026-10-10',
      supplierName: hsnRulesClient.name,
      supplierGstin: hsnRulesClient.gstin,
      receiverName: 'KS EXPORT',
      receiverGstin: '09AAQFK8058G1ZQ',
      shipToName: 'KS EXPORT',
      shipToGstin: '09AAQFK8058G1ZQ',
      placeOfSupply: '09-Uttar Pradesh',
      taxTreatment: 'inter',
      reverseCharge: false,
      additionalCharges: '0.00',
      discountTotal: '0.00',
      roundOff: '0.00',
      aiTaxableTotal: '9000.00',
      aiCgstTotal: '0.00',
      aiSgstTotal: '0.00',
      aiIgstTotal: '1620.00',
      aiCessTotal: '0.00',
      aiInvoiceTotal: '10620.00',
      computedTaxableTotal: '9000.00',
      computedCgstTotal: '0.00',
      computedSgstTotal: '0.00',
      computedIgstTotal: '1620.00',
      computedCessTotal: '0.00',
      computedInvoiceTotal: '10620.00',
      items: [
        {
          id: 'hd-1',
          slNo: 1,
          description: 'Agency Charges',
          hsnCode: '996712',
          quantity: '',
          units: '',
          rate: '2000.00',
          discount: '0.00',
          taxableValue: '2000.00',
          gstRate: '18',
          cgstRate: '0',
          cgstAmount: '0.00',
          sgstRate: '0',
          sgstAmount: '0.00',
          igstRate: '18',
          igstAmount: '360.00',
          cessAmount: '0.00',
          lineTotal: '2360.00',
        },
        {
          id: 'hd-2',
          slNo: 2,
          description: 'CFS Charges',
          hsnCode: '996712',
          quantity: null as unknown as string,
          units: null as unknown as string,
          rate: '3000.00',
          discount: '0.00',
          taxableValue: '3000.00',
          gstRate: '18',
          cgstRate: '0',
          cgstAmount: '0.00',
          sgstRate: '0',
          sgstAmount: '0.00',
          igstRate: '18',
          igstAmount: '540.00',
          cessAmount: '0.00',
          lineTotal: '3540.00',
        },
        {
          id: 'hd-3',
          slNo: 3,
          description: 'Yard Charges',
          hsnCode: '996712',
          quantity: '2',
          units: 'NOS',
          rate: '2000.00',
          discount: '0.00',
          taxableValue: '4000.00',
          gstRate: '18',
          cgstRate: '0',
          cgstAmount: '0.00',
          sgstRate: '0',
          sgstAmount: '0.00',
          igstRate: '18',
          igstAmount: '720.00',
          cessAmount: '0.00',
          lineTotal: '4720.00',
        },
      ],
      validationIssues: [],
      reviewStatus: 'Verified',
      humanVerified: true,
      createdAt: '2026-10-10T00:00:00.000Z',
      updatedAt: '2026-10-10T00:00:00.000Z',
    };

    // Additional edge-case invoice (B2C) verifying:
    // - Missing UQC only (quantity 3 preserved) -> NOS-NUMBERS, qty 3
    // - Missing quantity only (UQC PCS preserved) -> PCS-PIECES, qty 1
    // - Recorded zero quantity ('0') with UQC KGS -> KGS-KILOGRAMS, qty 0 (NOT defaulted to 1!)
    // - Same HSN 848180 with different GST rate (5% vs 18%) and different UQC (PCS vs NOS) stay separate!
    const hsnDefaultB2cInv: ExtractedInvoice = {
      id: 'inv-hsn-def-b2c',
      batchId: 'batch-hsn-def',
      clientId: hsnRulesClient.id,
      category: 'sales',
      financialYear: '2026-27',
      returnPeriod: '10/2026',
      pageStart: 2,
      pageEnd: 2,
      docType: 'Invoice',
      invoiceNumber: 'HSN-DEF-002',
      normalizedInvoiceNo: 'HSNDEF002',
      invoiceDate: '2026-10-11',
      supplierName: hsnRulesClient.name,
      supplierGstin: hsnRulesClient.gstin,
      receiverName: 'RETAIL BUYER',
      receiverGstin: '',
      shipToName: 'RETAIL BUYER',
      shipToGstin: '',
      placeOfSupply: '07-Delhi',
      taxTreatment: 'intra',
      reverseCharge: false,
      additionalCharges: '0.00',
      discountTotal: '0.00',
      roundOff: '0.00',
      aiTaxableTotal: '10000.00',
      aiCgstTotal: '640.00',
      aiSgstTotal: '640.00',
      aiIgstTotal: '0.00',
      aiCessTotal: '0.00',
      aiInvoiceTotal: '11280.00',
      computedTaxableTotal: '10000.00',
      computedCgstTotal: '640.00',
      computedSgstTotal: '640.00',
      computedIgstTotal: '0.00',
      computedCessTotal: '0.00',
      computedInvoiceTotal: '11280.00',
      items: [
        {
          id: 'hdc-1',
          slNo: 1,
          description: 'Valve Set A',
          hsnCode: '848180',
          quantity: '3',
          units: '', // Missing UQC only -> NOS-NUMBERS, qty 3
          rate: '1000.00',
          discount: '0.00',
          taxableValue: '3000.00',
          gstRate: '18',
          cgstRate: '9',
          cgstAmount: '270.00',
          sgstRate: '9',
          sgstAmount: '270.00',
          igstRate: '0',
          igstAmount: '0.00',
          cessAmount: '0.00',
          lineTotal: '3540.00',
        },
        {
          id: 'hdc-2',
          slNo: 2,
          description: 'Valve Set B',
          hsnCode: '848180',
          quantity: '', // Missing qty only -> 1, UQC PCS-PIECES preserved (separate from NOS-NUMBERS!)
          units: 'PCS',
          rate: '2000.00',
          discount: '0.00',
          taxableValue: '2000.00',
          gstRate: '18',
          cgstRate: '9',
          cgstAmount: '180.00',
          sgstRate: '9',
          sgstAmount: '180.00',
          igstRate: '0',
          igstAmount: '0.00',
          cessAmount: '0.00',
          lineTotal: '2360.00',
        },
        {
          id: 'hdc-3',
          slNo: 3,
          description: 'Valve Low Rate',
          hsnCode: '848180',
          quantity: '2',
          units: 'NOS', // Same HSN & UQC as hdc-1, but 5% rate -> MUST stay separate!
          rate: '2000.00',
          discount: '0.00',
          taxableValue: '4000.00',
          gstRate: '5',
          cgstRate: '2.5',
          cgstAmount: '100.00',
          sgstRate: '2.5',
          sgstAmount: '100.00',
          igstRate: '0',
          igstAmount: '0.00',
          cessAmount: '0.00',
          lineTotal: '4200.00',
        },
        {
          id: 'hdc-4',
          slNo: 4,
          description: 'Zero Qty Adjustment',
          hsnCode: '720810',
          quantity: '0', // Recorded 0 quantity -> MUST remain 0 (never default to 1!)
          units: 'KGS',
          rate: '1000.00',
          discount: '0.00',
          taxableValue: '1000.00',
          gstRate: '18',
          cgstRate: '9',
          cgstAmount: '90.00',
          sgstRate: '9',
          sgstAmount: '90.00',
          igstRate: '0',
          igstAmount: '0.00',
          cessAmount: '0.00',
          lineTotal: '1180.00',
        },
      ],
      validationIssues: [],
      reviewStatus: 'Verified',
      humanVerified: true,
      createdAt: '2026-10-11T00:00:00.000Z',
      updatedAt: '2026-10-11T00:00:00.000Z',
    };

    const hsnDefPrepared = previewAndValidateGstr1({
      client: hsnRulesClient,
      salesInvoices: [hsnDefaultB2bInv, hsnDefaultB2cInv],
      creditDebitNotes: [],
      activeTemplate: null,
    });

    // Verify source records were NEVER mutated
    assert.equal(hsnDefaultB2bInv.items[0].units, '');
    assert.equal(hsnDefaultB2bInv.items[0].quantity, '');
    assert.equal(hsnDefaultB2bInv.items[1].units, null);
    assert.equal(hsnDefaultB2bInv.items[1].quantity, null);
    assert.equal(hsnDefaultB2cInv.items[3].quantity, '0');

    // Verify V2.0 Single-HSN (hsnCombinedRows)
    const comb996712 = hsnDefPrepared.hsnCombinedRows.filter((r) => r.hsn === '996712');
    assert.equal(comb996712.length, 1, 'V2.0: 3 records (2 defaulted + 1 NOS qty 2) must yield 1 row');
    assert.equal(comb996712[0].uqc, 'NOS-NUMBERS');
    assert.equal(comb996712[0].totalQuantity, 4);
    assert.equal(comb996712[0].taxableValue, 9000);
    assert.equal(comb996712[0].igst, 1620);
    assert.equal(comb996712[0].totalValue, 10620);

    // Verify different UQC (NOS vs PCS) and different GST rate (5% vs 18%) remain separate
    const comb848180 = hsnDefPrepared.hsnCombinedRows.filter((r) => r.hsn === '848180');
    assert.equal(comb848180.length, 3, '848180 with NOS@5%, NOS@18%, PCS@18% must stay 3 separate rows');
    assert.equal(comb848180.find((r) => r.uqc === 'NOS-NUMBERS' && r.rate === 18)?.totalQuantity, 3);
    assert.equal(comb848180.find((r) => r.uqc === 'PCS-PIECES' && r.rate === 18)?.totalQuantity, 1);
    assert.equal(comb848180.find((r) => r.uqc === 'NOS-NUMBERS' && r.rate === 5)?.totalQuantity, 2);

    // Verify recorded zero quantity remains 0
    const combZero = hsnDefPrepared.hsnCombinedRows.find((r) => r.hsn === '720810')!;
    assert.equal(combZero.uqc, 'KGS-KILOGRAMS');
    assert.equal(combZero.totalQuantity, 0, 'Zero quantity must remain 0 in V2.0 HSN');

    // Verify V2.2 Split-HSN (hsnB2bRows & hsnB2cRows) applies identical defaults & aggregation
    assert.equal(hsnDefPrepared.hsnB2bRows.length, 1);
    assert.equal(hsnDefPrepared.hsnB2bRows[0].hsn, '996712');
    assert.equal(hsnDefPrepared.hsnB2bRows[0].uqc, 'NOS-NUMBERS');
    assert.equal(hsnDefPrepared.hsnB2bRows[0].totalQuantity, 4);
    assert.equal(hsnDefPrepared.hsnB2bRows[0].taxableValue, 9000);
    assert.equal(hsnDefPrepared.hsnB2bRows[0].igst, 1620);

    assert.equal(hsnDefPrepared.hsnB2cRows.length, 4);
    assert.equal(
      hsnDefPrepared.hsnB2cRows.find((r) => r.hsn === '848180' && r.uqc === 'NOS-NUMBERS' && r.rate === 18)?.totalQuantity,
      3
    );
    assert.equal(
      hsnDefPrepared.hsnB2cRows.find((r) => r.hsn === '848180' && r.uqc === 'PCS-PIECES' && r.rate === 18)?.totalQuantity,
      1
    );
    assert.equal(
      hsnDefPrepared.hsnB2cRows.find((r) => r.hsn === '848180' && r.uqc === 'NOS-NUMBERS' && r.rate === 5)?.totalQuantity,
      2
    );
    assert.equal(
      hsnDefPrepared.hsnB2cRows.find((r) => r.hsn === '720810')?.totalQuantity,
      0,
      'Zero quantity must remain 0 in V2.2 split HSN(B2C)'
    );

    // -------------------------------------------------------------------------
    // PART H: Table 13 (DOCS) Safety Audit — Pending Review Blocker, Confirmed-Only
    // Cancellations, Unused/Unissued Exclusion, Prefix/FY Isolation, Duplicate Safety
    // & Preview/Export Validation Parity
    // -------------------------------------------------------------------------
    const { buildDocsSeriesAnalysis } = await import('../src/server/gstr1Converter.ts');

    const makeSimpleB2bInv = (
      invoiceNumber: string,
      financialYear = '2026-27',
      returnPeriod = '10/2026',
      invoiceDate = '2026-10-12'
    ): ExtractedInvoice => {
      const base = makeSalesInvoice(client1, {
        invoiceNumber,
        financialYear,
        returnPeriod,
        invoiceDate,
        receiverGstin: '09AAQFK8058G1ZQ',
        receiverName: 'KS EXPORT',
        placeOfSupply: '09',
        taxTreatment: 'inter',
        items: [
          {
            id: `doc-gap-${invoiceNumber}-${financialYear}`,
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
      });
      return base;
    };

    // H1. Exact 9 issued invoices across ASR-6615 to ASR-6740 WITHOUT review:
    //     - Inclusive serial span: Total Number = 6740 - 6615 + 1 = 126 (NEVER shrunk to 9!)
    //     - Net Issued = 9, Missing serials = 117 across 5 contiguous ranges
    //     - Unverified gaps MUST be marked `pending_review`
    //     - Missing serials MUST NOT automatically become confirmed cancellations (cancelled === 0)
    //     - Export MUST be blocked (`DOCS_GAP_REVIEW_REQUIRED`) until every missing range is reviewed
    const asr9Numbers = [
      'ASR-6615',
      'ASR-6616',
      'ASR-6617',
      'ASR-6664',
      'ASR-6675',
      'ASR-6686',
      'ASR-6736',
      'ASR-6739',
      'ASR-6740',
    ];
    const asr9Invoices = asr9Numbers.map((n) => makeSimpleB2bInv(n));
    const asr9OriginalNumbers = asr9Invoices.map((i) => i.invoiceNumber);

    const asr9Unreviewed = previewAndValidateGstr1({
      client: client1,
      salesInvoices: asr9Invoices,
      creditDebitNotes: [],
      activeTemplate: tplOfficial21,
    });
    assert.equal(
      asr9Unreviewed.summary.canExport,
      false,
      'Unreviewed missing serial gaps MUST block GSTR-1 export'
    );
    const asr9Blocker = asr9Unreviewed.summary.blockingErrors.find(
      (e) => e.code === 'DOCS_GAP_REVIEW_REQUIRED'
    );
    assert.ok(asr9Blocker, 'DOCS_GAP_REVIEW_REQUIRED blocking error must be emitted');
    assert.match(asr9Blocker.message, /117 missing serial/i);
    assert.match(asr9Blocker.message, /pending review/i);

    assert.equal(asr9Unreviewed.docsRows.length, 1);
    assert.deepEqual(asr9Unreviewed.docsRows[0], {
      natureOfDocument: 'Invoices for outward supply',
      srNoFrom: 'ASR-6615',
      srNoTo: 'ASR-6740',
      totalNumber: 126,
      cancelled: 0,
    });
    assert.deepEqual(
      asr9Invoices.map((i) => i.invoiceNumber),
      asr9OriginalNumbers,
      'Actual invoice numbers must NEVER be renumbered or mutated'
    );
    assert.deepEqual(
      asr9Unreviewed.b2bRows.map((r) => r.invoiceNumber),
      asr9OriginalNumbers,
      'B2B rows must preserve actual invoice numbers verbatim'
    );

    const asr9Review = asr9Unreviewed.summary.docsSeriesReview?.[0];
    assert.ok(asr9Review, 'docsSeriesReview must be present on conversion summary');
    assert.equal(asr9Review.srNoFrom, 'ASR-6615');
    assert.equal(asr9Review.srNoTo, 'ASR-6740');
    assert.equal(asr9Review.detectedSpanTotal, 126);
    assert.equal(asr9Review.netIssued, 9);
    assert.equal(asr9Review.cancelled, 0, 'Unverified gaps must NOT auto-count as Cancelled');
    assert.equal(
      asr9Review.totalNumber,
      126,
      'Total Number must ALWAYS equal inclusive serial range (6740 - 6615 + 1 = 126)'
    );
    assert.equal(asr9Review.confirmedCancelledCount, 0);
    assert.equal(asr9Review.explicitCancelledRecordCount, 0);
    assert.equal(asr9Review.reviewerConfirmedCancelledGapCount, 0);
    assert.equal(asr9Review.unverifiedGapCount, 117);
    assert.equal(asr9Review.pendingReviewGapCount, 117);
    assert.equal(asr9Review.unrecordedMissingGapCount, 0);
    assert.equal(asr9Review.unusedExcludedGapCount, 0);
    assert.equal(asr9Review.needsReview, true);
    assert.equal(asr9Review.missingRanges.length, 5);
    assert.ok(
      asr9Review.missingRanges.every(
        (r) => r.status === 'pending_review' && r.confirmedCancelledCount === 0
      ),
      'Every unreviewed missing range must be marked pending_review with 0 confirmedCancelledCount'
    );
    assert.equal(asr9Review.missingRanges.reduce((acc, r) => acc + r.count, 0), 117);
    assert.equal(asr9Review.missingRanges[0].from, 'ASR-6618');
    assert.equal(asr9Review.missingRanges[0].to, 'ASR-6663');
    assert.equal(asr9Review.missingRanges[asr9Review.missingRanges.length - 1].from, 'ASR-6737');
    assert.equal(asr9Review.missingRanges[asr9Review.missingRanges.length - 1].to, 'ASR-6738');
    assert.equal(asr9Review.missingSerialsSample.length, 117);
    assert.equal(asr9Review.hasMoreMissingSerials, false);

    // Direct workbook population AND generateAndSaveGstr1Excel MUST BOTH refuse unreviewed gaps!
    await assert.rejects(
      () =>
        populateGstr1TemplateWorkbook({
          templateBuffer: official21Buf,
          template: tplOfficial21,
          prepared: asr9Unreviewed,
        }),
      /pending review/i,
      'populateGstr1TemplateWorkbook must reject unreviewed DOCS gaps'
    );
    await assert.rejects(
      () =>
        generateAndSaveGstr1Excel({
          client: client1,
          financialYear: '2026-27',
          returnPeriod: '10/2026',
          salesInvoices: asr9Invoices,
          creditDebitNotes: [],
          activeTemplate: tplOfficial21,
        }),
      /pending review/i,
      'generateAndSaveGstr1Excel must reject unreviewed DOCS gaps'
    );

    // H1b. Partial review (reviewing 4 of 5 ranges, leaving ASR-6737..6738 pending) MUST STILL block export!
    const partialReviewPrepared = previewAndValidateGstr1({
      client: client1,
      salesInvoices: asr9Invoices,
      creditDebitNotes: [],
      activeTemplate: tplOfficial21,
      docsOverrides: [
        {
          seriesKey: asr9Review.seriesKey,
          rangeDecisions: asr9Review.missingRanges.slice(0, 4).map((r) => ({
            rangeKey: r.rangeKey,
            status: 'confirmed_cancelled',
          })),
        },
      ],
    });
    assert.equal(
      partialReviewPrepared.summary.canExport,
      false,
      'Export must remain blocked until EVERY missing range is reviewed'
    );
    assert.equal(partialReviewPrepared.summary.docsSeriesReview![0].pendingReviewGapCount, 2);
    assert.equal(partialReviewPrepared.summary.docsSeriesReview![0].cancelled, 115);
    assert.equal(partialReviewPrepared.summary.docsSeriesReview![0].totalNumber, 126);

    // H1c. Marking any range as `unrecorded_missing` MUST block export, keep Total=126, and contribute 0 to Cancelled!
    const unrecordedPrepared = previewAndValidateGstr1({
      client: client1,
      salesInvoices: asr9Invoices,
      creditDebitNotes: [],
      activeTemplate: tplOfficial21,
      docsOverrides: [
        {
          seriesKey: asr9Review.seriesKey,
          rangeDecisions: asr9Review.missingRanges.map((r, idx) => ({
            rangeKey: r.rangeKey,
            status: idx === 0 ? 'unrecorded_missing' : 'unused_unissued',
          })),
        },
      ],
    });
    assert.equal(unrecordedPrepared.summary.canExport, false);
    assert.ok(
      unrecordedPrepared.summary.blockingErrors.some(
        (e) => e.code === 'DOCS_MISSING_INVOICES_UNRECORDED'
      )
    );
    assert.equal(unrecordedPrepared.docsRows[0].cancelled, 0);
    assert.equal(unrecordedPrepared.docsRows[0].totalNumber, 126);

    // H1d. Once reviewer explicitly confirms ALL 5 missing ranges (117 serials) as `confirmed_cancelled`:
    //      Total = 126, Cancelled = 117, Net Issued = 9, canExport = true — verified in BOTH V2.0 and V2.2 XLSX!
    const asr9AllConfirmed = previewAndValidateGstr1({
      client: client1,
      salesInvoices: asr9Invoices,
      creditDebitNotes: [],
      activeTemplate: tplOfficial21,
      docsOverrides: [
        {
          seriesKey: asr9Review.seriesKey,
          rangeDecisions: asr9Review.missingRanges.map((r) => ({
            rangeKey: r.rangeKey,
            status: 'confirmed_cancelled',
          })),
        },
      ],
    });
    assert.equal(asr9AllConfirmed.summary.canExport, true);
    assert.deepEqual(asr9AllConfirmed.docsRows[0], {
      natureOfDocument: 'Invoices for outward supply',
      srNoFrom: 'ASR-6615',
      srNoTo: 'ASR-6740',
      totalNumber: 126,
      cancelled: 117,
    });
    assert.equal(asr9AllConfirmed.summary.docsSeriesReview![0].pendingReviewGapCount, 0);
    assert.equal(asr9AllConfirmed.summary.docsSeriesReview![0].confirmedCancelledCount, 117);
    assert.equal(asr9AllConfirmed.summary.docsSeriesReview![0].netIssued, 9);

    const asr9XlsxBuf = await populateGstr1TemplateWorkbook({
      templateBuffer: official21Buf,
      template: tplOfficial21,
      prepared: asr9AllConfirmed,
    });
    const wbAsr9 = new ExcelJS.Workbook();
    await wbAsr9.xlsx.load(asr9XlsxBuf as unknown as ArrayBuffer);
    const wsAsr9Docs = wbAsr9.getWorksheet('docs')!;
    assert.equal(wsAsr9Docs.getRow(5).getCell(1).value, 'Invoices for outward supply');
    assert.equal(wsAsr9Docs.getRow(5).getCell(2).value, 'ASR-6615');
    assert.equal(wsAsr9Docs.getRow(5).getCell(3).value, 'ASR-6740');
    assert.equal(wsAsr9Docs.getRow(5).getCell(4).value, 126);
    assert.equal(wsAsr9Docs.getRow(5).getCell(5).value, 117);

    // H1e. When reviewer marks ALL 117 missing serials as `unused_unissued`:
    //      Unused/unissued numbers MUST NOT be reported as cancelled (Cancelled = 0),
    //      AND Total Number MUST REMAIN 126 (inclusive span 6740 - 6615 + 1) in BOTH summary AND actual generated XLSX!
    const asr9AllUnused = previewAndValidateGstr1({
      client: client1,
      salesInvoices: asr9Invoices,
      creditDebitNotes: [],
      activeTemplate: tplOfficial21,
      docsOverrides: [
        {
          seriesKey: asr9Review.seriesKey,
          rangeDecisions: asr9Review.missingRanges.map((r) => ({
            rangeKey: r.rangeKey,
            status: 'unused_unissued',
          })),
        },
      ],
    });
    assert.equal(asr9AllUnused.summary.canExport, true);
    assert.deepEqual(asr9AllUnused.docsRows[0], {
      natureOfDocument: 'Invoices for outward supply',
      srNoFrom: 'ASR-6615',
      srNoTo: 'ASR-6740',
      totalNumber: 126,
      cancelled: 0,
    });
    assert.equal(asr9AllUnused.summary.docsSeriesReview![0].unusedExcludedGapCount, 117);
    assert.equal(asr9AllUnused.summary.docsSeriesReview![0].confirmedCancelledCount, 0);
    assert.equal(asr9AllUnused.summary.docsSeriesReview![0].netIssued, 9);
    assert.ok(
      asr9AllUnused.summary.warnings.some((w) => w.code === 'DOCS_GAP_REVIEW_EXCLUDED')
    );

    // Inspect actual generated V2.0 XLSX with unused_unissued -> Total=126, Cancelled=0!
    const asr9UnusedXlsxBuf = await populateGstr1TemplateWorkbook({
      templateBuffer: official21Buf,
      template: tplOfficial21,
      prepared: asr9AllUnused,
    });
    const wbAsr9Unused = new ExcelJS.Workbook();
    await wbAsr9Unused.xlsx.load(asr9UnusedXlsxBuf as unknown as ArrayBuffer);
    const wsAsr9UnusedDocs = wbAsr9Unused.getWorksheet('docs')!;
    assert.equal(wsAsr9UnusedDocs.getRow(5).getCell(1).value, 'Invoices for outward supply');
    assert.equal(wsAsr9UnusedDocs.getRow(5).getCell(2).value, 'ASR-6615');
    assert.equal(wsAsr9UnusedDocs.getRow(5).getCell(3).value, 'ASR-6740');
    assert.equal(wsAsr9UnusedDocs.getRow(5).getCell(4).value, 126);
    assert.equal(wsAsr9UnusedDocs.getRow(5).getCell(5).value, 0);

    // H1f. Verify the EXACT SAME 9 invoices on V2.2 split-HSN template workbook (both Confirmed=117 AND Unused/Cancelled=0)!
    const asr9V22AllConfirmed = previewAndValidateGstr1({
      client: client1,
      salesInvoices: asr9Invoices,
      creditDebitNotes: [],
      activeTemplate: previewV22Json.activeTemplate,
      docsOverrides: [
        {
          seriesKey: asr9Review.seriesKey,
          rangeDecisions: asr9Review.missingRanges.map((r) => ({
            rangeKey: r.rangeKey,
            status: 'confirmed_cancelled',
          })),
        },
      ],
    });
    const asr9V22ConfirmedBuf = await populateGstr1TemplateWorkbook({
      templateBuffer: v22Phase2Buf,
      template: previewV22Json.activeTemplate,
      prepared: asr9V22AllConfirmed,
    });
    const wbAsr9V22Confirmed = new ExcelJS.Workbook();
    await wbAsr9V22Confirmed.xlsx.load(asr9V22ConfirmedBuf as unknown as ArrayBuffer);
    const wsV22ConfDocs = wbAsr9V22Confirmed.getWorksheet('docs')!;
    assert.equal(wsV22ConfDocs.getRow(5).getCell(2).value, 'ASR-6615');
    assert.equal(wsV22ConfDocs.getRow(5).getCell(3).value, 'ASR-6740');
    assert.equal(wsV22ConfDocs.getRow(5).getCell(4).value, 126);
    assert.equal(wsV22ConfDocs.getRow(5).getCell(5).value, 117);

    const asr9V22AllUnused = previewAndValidateGstr1({
      client: client1,
      salesInvoices: asr9Invoices,
      creditDebitNotes: [],
      activeTemplate: previewV22Json.activeTemplate,
      docsOverrides: [
        {
          seriesKey: asr9Review.seriesKey,
          rangeDecisions: asr9Review.missingRanges.map((r) => ({
            rangeKey: r.rangeKey,
            status: 'unused_unissued',
          })),
        },
      ],
    });
    const asr9V22UnusedBuf = await populateGstr1TemplateWorkbook({
      templateBuffer: v22Phase2Buf,
      template: previewV22Json.activeTemplate,
      prepared: asr9V22AllUnused,
    });
    const wbAsr9V22Unused = new ExcelJS.Workbook();
    await wbAsr9V22Unused.xlsx.load(asr9V22UnusedBuf as unknown as ArrayBuffer);
    const wsV22UnusedDocs = wbAsr9V22Unused.getWorksheet('docs')!;
    assert.equal(wsV22UnusedDocs.getRow(5).getCell(2).value, 'ASR-6615');
    assert.equal(wsV22UnusedDocs.getRow(5).getCell(3).value, 'ASR-6740');
    assert.equal(wsV22UnusedDocs.getRow(5).getCell(4).value, 126);
    assert.equal(wsV22UnusedDocs.getRow(5).getCell(5).value, 0);

    // H2. Multiple invoice prefixes MUST remain strictly separate series (never combined)
    const multiPrefixUnreviewed = previewAndValidateGstr1({
      client: client1,
      salesInvoices: [
        makeSimpleB2bInv('ASR-6615'),
        makeSimpleB2bInv('ASR-6620'), // 4 missing pending
        makeSimpleB2bInv('INV/26-27/001'),
        makeSimpleB2bInv('INV/26-27/003'), // 1 missing pending (INV/26-27/002)
        makeSimpleB2bInv('EXP-10'),
        makeSimpleB2bInv('EXP-11'), // consecutive: 0 missing
      ],
      creditDebitNotes: [],
      activeTemplate: tplOfficial21,
    });
    assert.equal(multiPrefixUnreviewed.summary.canExport, false);
    assert.equal(
      multiPrefixUnreviewed.docsRows.length,
      3,
      'Three distinct prefixes must yield 3 separate DOCS rows'
    );
    const revAsr = multiPrefixUnreviewed.summary.docsSeriesReview!.find(
      (r) => r.srNoFrom === 'ASR-6615'
    )!;
    const revInv = multiPrefixUnreviewed.summary.docsSeriesReview!.find(
      (r) => r.srNoFrom === 'INV/26-27/001'
    )!;
    const revExp = multiPrefixUnreviewed.summary.docsSeriesReview!.find(
      (r) => r.srNoFrom === 'EXP-10'
    )!;
    assert.equal(revAsr.pendingReviewGapCount, 4);
    assert.equal(revAsr.cancelled, 0);
    assert.deepEqual(revInv.missingSerialsSample, ['INV/26-27/002']);
    assert.equal(revInv.pendingReviewGapCount, 1);
    assert.equal(revExp.pendingReviewGapCount, 0);
    assert.equal(revExp.needsReview, false);

    // Confirm ASR-6616..6619 as cancelled and mark INV/26-27/002 as unused_unissued -> unblocks export
    const multiPrefixReviewed = previewAndValidateGstr1({
      client: client1,
      salesInvoices: [
        makeSimpleB2bInv('ASR-6615'),
        makeSimpleB2bInv('ASR-6620'),
        makeSimpleB2bInv('INV/26-27/001'),
        makeSimpleB2bInv('INV/26-27/003'),
        makeSimpleB2bInv('EXP-10'),
        makeSimpleB2bInv('EXP-11'),
      ],
      creditDebitNotes: [],
      activeTemplate: tplOfficial21,
      docsOverrides: [
        {
          seriesKey: revAsr.seriesKey,
          rangeDecisions: [{ rangeKey: 'ASR-6616..ASR-6619', status: 'confirmed_cancelled' }],
        },
        {
          seriesKey: revInv.seriesKey,
          rangeDecisions: [{ rangeKey: 'INV/26-27/002..INV/26-27/002', status: 'unused_unissued' }],
        },
      ],
    });
    assert.equal(multiPrefixReviewed.summary.canExport, true);
    assert.deepEqual(
      multiPrefixReviewed.docsRows.find((r) => r.srNoFrom === 'ASR-6615'),
      {
        natureOfDocument: 'Invoices for outward supply',
        srNoFrom: 'ASR-6615',
        srNoTo: 'ASR-6620',
        totalNumber: 6,
        cancelled: 4,
      }
    );
    assert.deepEqual(
      multiPrefixReviewed.docsRows.find((r) => r.srNoFrom === 'INV/26-27/001'),
      {
        natureOfDocument: 'Invoices for outward supply',
        srNoFrom: 'INV/26-27/001',
        srNoTo: 'INV/26-27/003',
        totalNumber: 3,
        cancelled: 0,
      }
    );

    // H3. Consecutive invoice numbers with no gaps -> Cancelled = 0, canExport = true, no blockers
    const consecutivePrepared = previewAndValidateGstr1({
      client: client1,
      salesInvoices: ['ASR-101', 'ASR-102', 'ASR-103', 'ASR-104', 'ASR-105'].map((n) =>
        makeSimpleB2bInv(n)
      ),
      creditDebitNotes: [],
      activeTemplate: tplOfficial21,
    });
    assert.equal(consecutivePrepared.summary.canExport, true);
    assert.deepEqual(consecutivePrepared.docsRows[0], {
      natureOfDocument: 'Invoices for outward supply',
      srNoFrom: 'ASR-101',
      srNoTo: 'ASR-105',
      totalNumber: 5,
      cancelled: 0,
    });
    assert.equal(consecutivePrepared.summary.docsSeriesReview![0].needsReview, false);
    assert.equal(consecutivePrepared.summary.docsSeriesReview![0].pendingReviewGapCount, 0);

    // H4. Actual explicit cancellation records (internal gap, boundary cancellation, issued precedence)
    const confirmedGapPrepared = previewAndValidateGstr1({
      client: client1,
      salesInvoices: ['ASR-6615', 'ASR-6617', 'ASR-6618'].map((n) => makeSimpleB2bInv(n)),
      creditDebitNotes: [],
      activeTemplate: tplOfficial21,
      cancelledDocuments: [
        {
          natureOfDocument: 'Invoices for outward supply',
          documentNumber: 'ASR-6616',
          financialYear: '2026-27',
        },
        {
          natureOfDocument: 'Invoices for outward supply',
          documentNumber: 'ASR-6614',
          financialYear: '2026-27',
        },
        {
          natureOfDocument: 'Invoices for outward supply',
          documentNumber: 'ASR-6615',
          financialYear: '2026-27',
        },
      ],
    });
    assert.equal(confirmedGapPrepared.summary.canExport, true);
    assert.deepEqual(confirmedGapPrepared.docsRows[0], {
      natureOfDocument: 'Invoices for outward supply',
      srNoFrom: 'ASR-6614',
      srNoTo: 'ASR-6618',
      totalNumber: 5,
      cancelled: 2,
    });
    const confReview = confirmedGapPrepared.summary.docsSeriesReview![0];
    assert.equal(confReview.netIssued, 3);
    assert.equal(confReview.explicitCancelledRecordCount, 2);
    assert.equal(confReview.confirmedCancelledCount, 2);
    assert.deepEqual(confReview.confirmedCancelledNumbers, ['ASR-6614', 'ASR-6616']);
    assert.equal(confReview.pendingReviewGapCount, 0);
    assert.equal(confReview.needsReview, false);

    // H5. Multiple gaps within a single series: mixed confirmed_cancelled + unused_unissued
    const multiGapAnalysis = buildDocsSeriesAnalysis({
      natureOfDocument: 'Invoices for outward supply',
      issuedDocuments: [
        { documentNumber: 'ASR-101', financialYear: '2026-27' },
        { documentNumber: 'ASR-104', financialYear: '2026-27' },
        { documentNumber: 'ASR-105', financialYear: '2026-27' },
        { documentNumber: 'ASR-110', financialYear: '2026-27' },
      ],
      overrides: [
        {
          seriesKey: 'Invoices for outward supply::2026-27::ASR-',
          rangeDecisions: [
            { rangeKey: 'ASR-102..ASR-103', status: 'confirmed_cancelled' },
            { rangeKey: 'ASR-106..ASR-109', status: 'unused_unissued' },
          ],
        },
      ],
    });
    assert.equal(multiGapAnalysis.rows.length, 1);
    assert.deepEqual(multiGapAnalysis.rows[0], {
      natureOfDocument: 'Invoices for outward supply',
      srNoFrom: 'ASR-101',
      srNoTo: 'ASR-110',
      totalNumber: 10,
      cancelled: 2,
    });
    assert.equal(multiGapAnalysis.reviews[0].netIssued, 4);
    assert.equal(multiGapAnalysis.reviews[0].unusedExcludedGapCount, 4);
    assert.equal(multiGapAnalysis.reviews[0].pendingReviewGapCount, 0);
    assert.equal(multiGapAnalysis.reviews[0].needsReview, false);

    // H6. Duplicate invoice numbers MUST NOT inflate Net Issued or break inclusive Total Number
    const dupDocsAnalysis = buildDocsSeriesAnalysis({
      natureOfDocument: 'Invoices for outward supply',
      issuedDocuments: [
        { documentNumber: 'ASR-6615', financialYear: '2026-27' },
        { documentNumber: 'ASR-6615', financialYear: '2026-27' },
        { documentNumber: 'asr-6615', financialYear: '2026-27' },
        { documentNumber: 'ASR-6618', financialYear: '2026-27' },
      ],
    });
    assert.equal(dupDocsAnalysis.rows.length, 1);
    assert.deepEqual(dupDocsAnalysis.rows[0], {
      natureOfDocument: 'Invoices for outward supply',
      srNoFrom: 'ASR-6615',
      srNoTo: 'ASR-6618',
      totalNumber: 4,
      cancelled: 0,
    });
    assert.equal(dupDocsAnalysis.reviews[0].netIssued, 2);
    assert.equal(dupDocsAnalysis.reviews[0].pendingReviewGapCount, 2);
    assert.equal(dupDocsAnalysis.rows[0].totalNumber, 4);

    // H7. Different Financial Years MUST NEVER be combined into a cross-FY gap
    const crossFyPrepared = previewAndValidateGstr1({
      client: client1,
      salesInvoices: [
        makeSimpleB2bInv('ASR-0001', '2025-26', '03/2026', '2026-03-30'),
        makeSimpleB2bInv('ASR-0002', '2025-26', '03/2026', '2026-03-31'),
        makeSimpleB2bInv('ASR-0500', '2026-27', '04/2026', '2026-04-01'),
        makeSimpleB2bInv('ASR-0501', '2026-27', '04/2026', '2026-04-02'),
      ],
      creditDebitNotes: [],
      activeTemplate: tplOfficial21,
    });
    assert.equal(crossFyPrepared.summary.canExport, true);
    assert.equal(crossFyPrepared.docsRows.length, 2);
    assert.deepEqual(crossFyPrepared.docsRows[0], {
      natureOfDocument: 'Invoices for outward supply',
      srNoFrom: 'ASR-0001',
      srNoTo: 'ASR-0002',
      totalNumber: 2,
      cancelled: 0,
    });
    assert.deepEqual(crossFyPrepared.docsRows[1], {
      natureOfDocument: 'Invoices for outward supply',
      srNoFrom: 'ASR-0500',
      srNoTo: 'ASR-0501',
      totalNumber: 2,
      cancelled: 0,
    });

    // H8. Explicit cancellation records + partial confirmed cancellation range override preservation
    //     Note: ASR-6615, 6616, 6617 are issued; explicit cancellations are ASR-6618 & ASR-6619 (inside first gap)!
    const explicitPlusPartialInit = previewAndValidateGstr1({
      client: client1,
      salesInvoices: asr9Invoices,
      creditDebitNotes: [],
      activeTemplate: tplOfficial21,
      cancelledDocuments: [
        {
          natureOfDocument: 'Invoices for outward supply',
          documentNumber: 'ASR-6618',
          financialYear: '2026-27',
        },
        {
          natureOfDocument: 'Invoices for outward supply',
          documentNumber: 'ASR-6619',
          financialYear: '2026-27',
        },
      ],
    });
    // Before review: explicit 2 cancellations are ALREADY preserved in Cancelled, Total remains 126, remaining 115 pending block export!
    assert.equal(explicitPlusPartialInit.summary.canExport, false);
    assert.equal(explicitPlusPartialInit.docsRows[0].cancelled, 2);
    assert.equal(explicitPlusPartialInit.docsRows[0].totalNumber, 126);
    assert.equal(explicitPlusPartialInit.summary.docsSeriesReview![0].pendingReviewGapCount, 115);

    // Reviewer marks range 1 (ASR-6620..6663, count 44) partial 6 cancelled + 38 unused, range 2 (ASR-6665..6674, count 10) confirmed_cancelled, and remaining ranges unused_unissued
    // Expected: explicit 2 + reviewer 16 = 18 cancelled, 9 net issued, Total = 126 (inclusive), 99 unused excluded!
    const expInitRanges = explicitPlusPartialInit.summary.docsSeriesReview![0].missingRanges;
    const explicitPlusPartialReviewed = previewAndValidateGstr1({
      client: client1,
      salesInvoices: asr9Invoices,
      creditDebitNotes: [],
      activeTemplate: tplOfficial21,
      cancelledDocuments: [
        {
          natureOfDocument: 'Invoices for outward supply',
          documentNumber: 'ASR-6618',
          financialYear: '2026-27',
        },
        {
          natureOfDocument: 'Invoices for outward supply',
          documentNumber: 'ASR-6619',
          financialYear: '2026-27',
        },
      ],
      docsOverrides: [
        {
          seriesKey: asr9Review.seriesKey,
          rangeDecisions: expInitRanges.map((r, idx) =>
            idx === 0
              ? { rangeKey: r.rangeKey, status: 'confirmed_cancelled', confirmedCancelledCount: 6 }
              : idx === 1
                ? { rangeKey: r.rangeKey, status: 'confirmed_cancelled' }
                : { rangeKey: r.rangeKey, status: 'unused_unissued' }
          ),
        },
      ],
    });
    assert.equal(explicitPlusPartialReviewed.summary.canExport, true);
    assert.deepEqual(explicitPlusPartialReviewed.docsRows[0], {
      natureOfDocument: 'Invoices for outward supply',
      srNoFrom: 'ASR-6615',
      srNoTo: 'ASR-6740',
      totalNumber: 126,
      cancelled: 18,
    });
    const expRev = explicitPlusPartialReviewed.summary.docsSeriesReview![0];
    assert.equal(expRev.explicitCancelledRecordCount, 2);
    assert.equal(expRev.reviewerConfirmedCancelledGapCount, 16);
    assert.equal(expRev.confirmedCancelledCount, 18);
    assert.equal(expRev.unusedExcludedGapCount, 99);
    assert.equal(expRev.pendingReviewGapCount, 0);

    // Even when ALL remaining gaps are marked unused_unissued, explicit cancellation records (2) remain preserved & Total = 126 in actual XLSX!
    const explicitOnlyUnused = previewAndValidateGstr1({
      client: client1,
      salesInvoices: asr9Invoices,
      creditDebitNotes: [],
      activeTemplate: tplOfficial21,
      cancelledDocuments: [
        {
          natureOfDocument: 'Invoices for outward supply',
          documentNumber: 'ASR-6618',
          financialYear: '2026-27',
        },
        {
          natureOfDocument: 'Invoices for outward supply',
          documentNumber: 'ASR-6619',
          financialYear: '2026-27',
        },
      ],
      docsOverrides: [
        {
          seriesKey: asr9Review.seriesKey,
          rangeDecisions: expInitRanges.map((r) => ({
            rangeKey: r.rangeKey,
            status: 'unused_unissued',
          })),
        },
      ],
    });
    assert.equal(explicitOnlyUnused.summary.canExport, true);
    assert.deepEqual(explicitOnlyUnused.docsRows[0], {
      natureOfDocument: 'Invoices for outward supply',
      srNoFrom: 'ASR-6615',
      srNoTo: 'ASR-6740',
      totalNumber: 126,
      cancelled: 2,
    });
    const explicitOnlyUnusedXlsxBuf = await populateGstr1TemplateWorkbook({
      templateBuffer: official21Buf,
      template: tplOfficial21,
      prepared: explicitOnlyUnused,
    });
    const wbExplicitOnlyUnused = new ExcelJS.Workbook();
    await wbExplicitOnlyUnused.xlsx.load(explicitOnlyUnusedXlsxBuf as unknown as ArrayBuffer);
    const wsExplicitDocs = wbExplicitOnlyUnused.getWorksheet('docs')!;
    assert.equal(wsExplicitDocs.getRow(5).getCell(4).value, 126);
    assert.equal(wsExplicitDocs.getRow(5).getCell(5).value, 2);

    // H9. End-to-End HTTP Preview vs Export Validation Parity on a gapped period (11/2026)
    await storage.updateDb((state) => {
      state.invoices.push(
        makeSimpleB2bInv('GAP-101', '2026-27', '11/2026', '2026-11-05'),
        makeSimpleB2bInv('GAP-105', '2026-27', '11/2026', '2026-11-12')
      );
    });

    // 1. Unreviewed HTTP Preview -> canExport: false, cancelled: 0, totalNumber: 5 (inclusive span!), DOCS_GAP_REVIEW_REQUIRED
    const httpUnrevPrevRes = await fetch(`${baseUrl}/api/clients/${client1.id}/gstr1/preview`, {
      method: 'POST',
      headers: { 'Content-Type': 'application/json', Authorization: `Bearer ${staff.token}` },
      body: JSON.stringify({ financialYear: '2026-27', returnPeriod: '11/2026' }),
    });
    assert.equal(httpUnrevPrevRes.status, 200);
    const httpUnrevPrevJson = (await httpUnrevPrevRes.json()) as {
      summary: {
        canExport: boolean;
        blockingErrors: Array<{ code: string; message: string }>;
        docsSeriesReview: Array<{
          seriesKey: string;
          totalNumber: number;
          cancelled: number;
          netIssued: number;
          pendingReviewGapCount: number;
          missingRanges: Array<{ rangeKey: string; status: string }>;
        }>;
      };
    };
    assert.equal(httpUnrevPrevJson.summary.canExport, false);
    assert.ok(
      httpUnrevPrevJson.summary.blockingErrors.some((e) => e.code === 'DOCS_GAP_REVIEW_REQUIRED')
    );
    const gapSeries = httpUnrevPrevJson.summary.docsSeriesReview[0];
    assert.equal(gapSeries.cancelled, 0);
    assert.equal(gapSeries.netIssued, 2);
    assert.equal(gapSeries.totalNumber, 5);
    assert.equal(gapSeries.pendingReviewGapCount, 3);
    assert.equal(gapSeries.missingRanges[0].rangeKey, 'GAP-102..GAP-104');
    assert.equal(gapSeries.missingRanges[0].status, 'pending_review');

    // 2. Unreviewed HTTP Export -> MUST be rejected with HTTP 400 identically to preview!
    const httpUnrevExpRes = await fetch(`${baseUrl}/api/clients/${client1.id}/gstr1/export`, {
      method: 'POST',
      headers: { 'Content-Type': 'application/json', Authorization: `Bearer ${staff.token}` },
      body: JSON.stringify({ financialYear: '2026-27', returnPeriod: '11/2026' }),
    });
    assert.equal(httpUnrevExpRes.status, 400, 'HTTP export must reject unreviewed missing gaps');
    const httpUnrevExpJson = (await httpUnrevExpRes.json()) as { error: string };
    assert.match(httpUnrevExpJson.error, /pending review/i);

    // 3. HTTP Preview + Export with `unrecorded_missing` -> BOTH block!
    const unrecOverrides = [
      {
        seriesKey: gapSeries.seriesKey,
        rangeDecisions: [{ rangeKey: 'GAP-102..GAP-104', status: 'unrecorded_missing' }],
      },
    ];
    const httpUnrecPrev = await (
      await fetch(`${baseUrl}/api/clients/${client1.id}/gstr1/preview`, {
        method: 'POST',
        headers: { 'Content-Type': 'application/json', Authorization: `Bearer ${staff.token}` },
        body: JSON.stringify({
          financialYear: '2026-27',
          returnPeriod: '11/2026',
          docsOverrides: unrecOverrides,
        }),
      })
    ).json();
    assert.equal(httpUnrecPrev.summary.canExport, false);
    const httpUnrecExpRes = await fetch(`${baseUrl}/api/clients/${client1.id}/gstr1/export`, {
      method: 'POST',
      headers: { 'Content-Type': 'application/json', Authorization: `Bearer ${staff.token}` },
      body: JSON.stringify({
        financialYear: '2026-27',
        returnPeriod: '11/2026',
        docsOverrides: unrecOverrides,
      }),
    });
    assert.equal(httpUnrecExpRes.status, 400);

    // 4. HTTP Preview + Export with `confirmed_cancelled` -> BOTH pass & write Total=5, Cancelled=3!
    const confOverrides = [
      {
        seriesKey: gapSeries.seriesKey,
        rangeDecisions: [{ rangeKey: 'GAP-102..GAP-104', status: 'confirmed_cancelled' }],
      },
    ];
    const httpConfPrev = await (
      await fetch(`${baseUrl}/api/clients/${client1.id}/gstr1/preview`, {
        method: 'POST',
        headers: { 'Content-Type': 'application/json', Authorization: `Bearer ${staff.token}` },
        body: JSON.stringify({
          financialYear: '2026-27',
          returnPeriod: '11/2026',
          docsOverrides: confOverrides,
        }),
      })
    ).json();
    assert.equal(httpConfPrev.summary.canExport, true);
    assert.equal(httpConfPrev.summary.docsSeriesReview[0].totalNumber, 5);
    assert.equal(httpConfPrev.summary.docsSeriesReview[0].cancelled, 3);

    const httpConfExpRes = await fetch(`${baseUrl}/api/clients/${client1.id}/gstr1/export`, {
      method: 'POST',
      headers: { 'Content-Type': 'application/json', Authorization: `Bearer ${staff.token}` },
      body: JSON.stringify({
        financialYear: '2026-27',
        returnPeriod: '11/2026',
        docsOverrides: confOverrides,
      }),
    });
    assert.equal(httpConfExpRes.status, 201);
    const { exportRecord: confExportRec } = (await httpConfExpRes.json()) as {
      exportRecord: Gstr1ExportRecord;
    };
    assert.equal(confExportRec.summary.docsSeriesReview![0].cancelled, 3);
    assert.equal(confExportRec.summary.docsSeriesReview![0].totalNumber, 5);
    assert.equal(
      confExportRec.summary.docsSeriesReview![0].missingRanges[0].status,
      'confirmed_cancelled',
      'Saved export record must preserve reviewer range decisions'
    );

    const confDlRes = await fetch(
      `${baseUrl}/api/clients/${client1.id}/gstr1/exports/${confExportRec.id}/download`,
      { headers: { Authorization: `Bearer ${staff.token}` } }
    );
    const wbConfGap = new ExcelJS.Workbook();
    await wbConfGap.xlsx.load(Buffer.from(await confDlRes.arrayBuffer()) as unknown as ArrayBuffer);
    const wsConfGapDocs = wbConfGap.getWorksheet('docs')!;
    assert.equal(wsConfGapDocs.getRow(5).getCell(4).value, 5);
    assert.equal(wsConfGapDocs.getRow(5).getCell(5).value, 3);

    // 5. HTTP Export with `unused_unissued` -> writes Total=5 (inclusive span!), Cancelled=0 (unused NOT reported as cancelled!)
    const unusedOverrides = [
      {
        seriesKey: gapSeries.seriesKey,
        rangeDecisions: [{ rangeKey: 'GAP-102..GAP-104', status: 'unused_unissued' }],
      },
    ];
    const httpUnusedExpRes = await fetch(`${baseUrl}/api/clients/${client1.id}/gstr1/export`, {
      method: 'POST',
      headers: { 'Content-Type': 'application/json', Authorization: `Bearer ${staff.token}` },
      body: JSON.stringify({
        financialYear: '2026-27',
        returnPeriod: '11/2026',
        docsOverrides: unusedOverrides,
      }),
    });
    assert.equal(httpUnusedExpRes.status, 201);
    const { exportRecord: unusedExportRec } = (await httpUnusedExpRes.json()) as {
      exportRecord: Gstr1ExportRecord;
    };
    const unusedDlRes = await fetch(
      `${baseUrl}/api/clients/${client1.id}/gstr1/exports/${unusedExportRec.id}/download`,
      { headers: { Authorization: `Bearer ${staff.token}` } }
    );
    const wbUnusedGap = new ExcelJS.Workbook();
    await wbUnusedGap.xlsx.load(
      Buffer.from(await unusedDlRes.arrayBuffer()) as unknown as ArrayBuffer
    );
    const wsUnusedGapDocs = wbUnusedGap.getWorksheet('docs')!;
    assert.equal(wsUnusedGapDocs.getRow(5).getCell(4).value, 5);
    assert.equal(wsUnusedGapDocs.getRow(5).getCell(5).value, 0);

    console.log(
      '11. GSTR-1 Preparation module tests (classification, rate/HSN aggregation & default UQC/qty rules, Table 13 DOCS strict gap-review safety & preview/export parity, Credit/Debit Notes, surgical OOXML 21-sheet preservation, Phase 1 dynamic discovery, Phase 2 compatibility/mapping/draft-lifecycle, Phase 3 dynamic converter/split-HSN/renamed-sheets/policy-guards/rollback/immutability, x14:dataValidations, isolation & live progress) PASSED!'
    );
  } finally {
    if (httpServer) {
      await new Promise<void>((resolve) => httpServer!.close(() => resolve()));
    }
    await fs.rm(tmpRoot, { recursive: true, force: true });
  }
}

runGstr1ModuleTests().catch((err) => {
  console.error('GSTR-1 module test failed:', err);
  process.exit(1);
});
