import assert from 'node:assert/strict';
import crypto from 'node:crypto';
import fs from 'node:fs/promises';
import path from 'node:path';
import Decimal from 'decimal.js';
import ExcelJS from 'exceljs';
import JSZip from 'jszip';
import {
  findKnownUnsupportedDescriptor,
  GSTR1_DATASET_REGISTRY,
} from '../src/shared/gstr1DatasetRegistry.ts';
import {
  discoverGstr1WorkbookSchema,
  inspectXlsxOoxmlStructure,
} from '../src/server/gstr1OoxmlPatcher.ts';
import {
  proposeGstr1TemplateMapping,
  validateGstr1TemplateMapping,
} from '../src/server/gstr1Template.ts';
import {
  populateGstr1TemplateWorkbook,
  previewAndValidateGstr1,
} from '../src/server/gstr1Converter.ts';
import type {
  ClientRecord,
  CreditDebitNoteRecord,
  ExtractedInvoice,
  Gstr1TemplateRecord,
} from '../src/shared/types.ts';

function sha256(buf: Buffer): string {
  return crypto.createHash('sha256').update(buf).digest('hex');
}

function buildReferenceReconciliationDataset() {
  const nowIso = '2026-10-31T10:00:00.000Z';
  const client: ClientRecord = {
    id: 'phase5-reconcile-client',
    name: 'LEGOMARK PHASE 5 AUDIT CORP',
    gstin: '07DRCPS8617F2ZH',
    stateCode: '07',
    defaultFinancialYear: '2026-27',
    defaultReturnPeriod: '10/2026',
    createdBy: 'audit-admin',
    createdAt: nowIso,
    updatedAt: nowIso,
  };

  const invoices: ExtractedInvoice[] = [
    // 1. B2B Regular Inter-State (two items @ 18% -> collapses to 1 B2B rate row, 2 HSN rows)
    {
      id: 'inv-b2b-1',
      batchId: 'batch-p5',
      clientId: client.id,
      category: 'sales',
      financialYear: '2026-27',
      returnPeriod: '10/2026',
      pageStart: 1,
      pageEnd: 1,
      docType: 'Invoice',
      invoiceNumber: 'LM-26-001',
      normalizedInvoiceNo: 'LM26001',
      invoiceDate: '2026-10-03',
      supplierName: client.name,
      supplierGstin: client.gstin,
      receiverName: 'NORTHERN TRADERS PVT LTD',
      receiverGstin: '09AAQFK8058G1ZQ',
      shipToName: 'NORTHERN TRADERS PVT LTD',
      shipToGstin: '09AAQFK8058G1ZQ',
      placeOfSupply: '09-Uttar Pradesh',
      taxTreatment: 'inter',
      reverseCharge: false,
      additionalCharges: '0.00',
      discountTotal: '0.00',
      roundOff: '0.00',
      aiTaxableTotal: '25000.00',
      aiCgstTotal: '0.00',
      aiSgstTotal: '0.00',
      aiIgstTotal: '4500.00',
      aiCessTotal: '0.00',
      aiInvoiceTotal: '29500.00',
      computedTaxableTotal: '25000.00',
      computedCgstTotal: '0.00',
      computedSgstTotal: '0.00',
      computedIgstTotal: '4500.00',
      computedCessTotal: '0.00',
      computedInvoiceTotal: '29500.00',
      items: [
        {
          id: 'i1',
          slNo: 1,
          description: 'Freight Forwarding',
          hsnCode: '996712',
          quantity: '1',
          units: 'NOS',
          rate: '15000.00',
          discount: '0.00',
          taxableValue: '15000.00',
          gstRate: '18',
          cgstRate: '0',
          cgstAmount: '0.00',
          sgstRate: '0',
          sgstAmount: '0.00',
          igstRate: '18',
          igstAmount: '2700.00',
          cessAmount: '0.00',
          lineTotal: '17700.00',
        },
        {
          id: 'i2',
          slNo: 2,
          description: 'Customs Handling',
          hsnCode: '996719',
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
      reviewStatus: 'Verified',
      humanVerified: true,
      createdAt: nowIso,
      updatedAt: nowIso,
    },
    // 2. B2B Intra-State Multi-Rate (5% + 18% -> 2 B2B rate rows)
    {
      id: 'inv-b2b-2',
      batchId: 'batch-p5',
      clientId: client.id,
      category: 'sales',
      financialYear: '2026-27',
      returnPeriod: '10/2026',
      pageStart: 2,
      pageEnd: 2,
      docType: 'Invoice',
      invoiceNumber: 'LM-26-002',
      normalizedInvoiceNo: 'LM26002',
      invoiceDate: '2026-10-08',
      supplierName: client.name,
      supplierGstin: client.gstin,
      receiverName: 'DELHI ENGINEERING WORKS',
      receiverGstin: '07AAACD1234F1Z5',
      shipToName: 'DELHI ENGINEERING WORKS',
      shipToGstin: '07AAACD1234F1Z5',
      placeOfSupply: '07-Delhi',
      taxTreatment: 'intra',
      reverseCharge: false,
      additionalCharges: '0.00',
      discountTotal: '0.00',
      roundOff: '0.00',
      aiTaxableTotal: '30000.00',
      aiCgstTotal: '2050.00',
      aiSgstTotal: '2050.00',
      aiIgstTotal: '0.00',
      aiCessTotal: '0.00',
      aiInvoiceTotal: '34100.00',
      computedTaxableTotal: '30000.00',
      computedCgstTotal: '2050.00',
      computedSgstTotal: '2050.00',
      computedIgstTotal: '0.00',
      computedCessTotal: '0.00',
      computedInvoiceTotal: '34100.00',
      items: [
        {
          id: 'i3',
          slNo: 1,
          description: 'Packing Material',
          hsnCode: '481910',
          quantity: '100',
          units: 'PCS',
          rate: '100.00',
          discount: '0.00',
          taxableValue: '10000.00',
          gstRate: '5',
          cgstRate: '2.5',
          cgstAmount: '250.00',
          sgstRate: '2.5',
          sgstAmount: '250.00',
          igstRate: '0',
          igstAmount: '0.00',
          cessAmount: '0.00',
          lineTotal: '10500.00',
        },
        {
          id: 'i4',
          slNo: 2,
          description: 'Control Valve',
          hsnCode: '848180',
          quantity: '4',
          units: 'PCS',
          rate: '5000.00',
          discount: '0.00',
          taxableValue: '20000.00',
          gstRate: '18',
          cgstRate: '9',
          cgstAmount: '1800.00',
          sgstRate: '9',
          sgstAmount: '1800.00',
          igstRate: '0',
          igstAmount: '0.00',
          cessAmount: '0.00',
          lineTotal: '23600.00',
        },
      ],
      validationIssues: [],
      reviewStatus: 'Verified',
      humanVerified: true,
      createdAt: nowIso,
      updatedAt: nowIso,
    },
    // 3. B2CL Inter-State Unregistered > ₹1,00,000 (effective post 01-Aug-2024)
    {
      id: 'inv-b2cl-1',
      batchId: 'batch-p5',
      clientId: client.id,
      category: 'sales',
      financialYear: '2026-27',
      returnPeriod: '10/2026',
      pageStart: 3,
      pageEnd: 3,
      docType: 'Invoice',
      invoiceNumber: 'LM-26-003',
      normalizedInvoiceNo: 'LM26003',
      invoiceDate: '2026-10-11',
      supplierName: client.name,
      supplierGstin: client.gstin,
      receiverName: 'LARGE RETAIL BUYER UP',
      receiverGstin: '',
      shipToName: 'LARGE RETAIL BUYER UP',
      shipToGstin: '',
      placeOfSupply: '09-Uttar Pradesh',
      taxTreatment: 'inter',
      reverseCharge: false,
      additionalCharges: '0.00',
      discountTotal: '0.00',
      roundOff: '0.00',
      aiTaxableTotal: '120000.00',
      aiCgstTotal: '0.00',
      aiSgstTotal: '0.00',
      aiIgstTotal: '21600.00',
      aiCessTotal: '0.00',
      aiInvoiceTotal: '141600.00',
      computedTaxableTotal: '120000.00',
      computedCgstTotal: '0.00',
      computedSgstTotal: '0.00',
      computedIgstTotal: '21600.00',
      computedCessTotal: '0.00',
      computedInvoiceTotal: '141600.00',
      items: [
        {
          id: 'i5',
          slNo: 1,
          description: 'Industrial Pump',
          hsnCode: '841370',
          quantity: '6',
          units: 'NOS',
          rate: '20000.00',
          discount: '0.00',
          taxableValue: '120000.00',
          gstRate: '18',
          cgstRate: '0',
          cgstAmount: '0.00',
          sgstRate: '0',
          sgstAmount: '0.00',
          igstRate: '18',
          igstAmount: '21600.00',
          cessAmount: '0.00',
          lineTotal: '141600.00',
        },
      ],
      validationIssues: [],
      reviewStatus: 'Verified',
      humanVerified: true,
      createdAt: nowIso,
      updatedAt: nowIso,
    },
    // 4 & 5. B2CS Intra-State Unregistered (2 invoices -> consolidated into 1 B2CS row)
    {
      id: 'inv-b2cs-1',
      batchId: 'batch-p5',
      clientId: client.id,
      category: 'sales',
      financialYear: '2026-27',
      returnPeriod: '10/2026',
      pageStart: 4,
      pageEnd: 4,
      docType: 'Invoice',
      invoiceNumber: 'LM-26-004',
      normalizedInvoiceNo: 'LM26004',
      invoiceDate: '2026-10-14',
      supplierName: client.name,
      supplierGstin: client.gstin,
      receiverName: 'WALK-IN CLIENT A',
      receiverGstin: '',
      shipToName: 'WALK-IN CLIENT A',
      shipToGstin: '',
      placeOfSupply: '07-Delhi',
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
          id: 'i6',
          slNo: 1,
          description: 'Rubber Gasket',
          hsnCode: '401693',
          quantity: '10',
          units: 'PCS',
          rate: '500.00',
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
      createdAt: nowIso,
      updatedAt: nowIso,
    },
    {
      id: 'inv-b2cs-2',
      batchId: 'batch-p5',
      clientId: client.id,
      category: 'sales',
      financialYear: '2026-27',
      returnPeriod: '10/2026',
      pageStart: 5,
      pageEnd: 5,
      docType: 'Invoice',
      invoiceNumber: 'LM-26-005',
      normalizedInvoiceNo: 'LM26005',
      invoiceDate: '2026-10-18',
      supplierName: client.name,
      supplierGstin: client.gstin,
      receiverName: 'WALK-IN CLIENT B',
      receiverGstin: '',
      shipToName: 'WALK-IN CLIENT B',
      shipToGstin: '',
      placeOfSupply: '07-Delhi',
      taxTreatment: 'intra',
      reverseCharge: false,
      additionalCharges: '0.00',
      discountTotal: '0.00',
      roundOff: '0.00',
      aiTaxableTotal: '3000.00',
      aiCgstTotal: '270.00',
      aiSgstTotal: '270.00',
      aiIgstTotal: '0.00',
      aiCessTotal: '0.00',
      aiInvoiceTotal: '3540.00',
      computedTaxableTotal: '3000.00',
      computedCgstTotal: '270.00',
      computedSgstTotal: '270.00',
      computedIgstTotal: '0.00',
      computedCessTotal: '0.00',
      computedInvoiceTotal: '3540.00',
      items: [
        {
          id: 'i7',
          slNo: 1,
          description: 'Rubber Gasket',
          hsnCode: '401693',
          quantity: '6',
          units: 'PCS',
          rate: '500.00',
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
      ],
      validationIssues: [],
      reviewStatus: 'Verified',
      humanVerified: true,
      createdAt: nowIso,
      updatedAt: nowIso,
    },
  ];

  const notes: CreditDebitNoteRecord[] = [
    // Registered Credit Note (CDNR -> subtracts from B2B HSN 996712)
    {
      id: 'note-cdnr-cn-1',
      batchId: 'batch-p5-notes',
      clientId: client.id,
      noteType: 'Credit Note',
      financialYear: '2026-27',
      returnPeriod: '10/2026',
      pageStart: 1,
      pageEnd: 1,
      noteNumber: 'CN-26-001',
      normalizedNoteNo: 'CN26001',
      noteDate: '2026-10-20',
      originalInvoiceNumber: 'LM-26-001',
      originalInvoiceDate: '2026-10-03',
      noteReason: 'Rate difference',
      preGst: false,
      supplierName: client.name,
      supplierGstin: client.gstin,
      receiverName: 'NORTHERN TRADERS PVT LTD',
      receiverGstin: '09AAQFK8058G1ZQ',
      placeOfSupply: '09-Uttar Pradesh',
      taxTreatment: 'inter',
      reverseCharge: false,
      supplyClassification: 'Regular',
      additionalCharges: '0.00',
      discountTotal: '0.00',
      roundOff: '0.00',
      aiTaxableTotal: '5000.00',
      aiCgstTotal: '0.00',
      aiSgstTotal: '0.00',
      aiIgstTotal: '900.00',
      aiCessTotal: '0.00',
      aiNoteTotal: '5900.00',
      computedTaxableTotal: '5000.00',
      computedCgstTotal: '0.00',
      computedSgstTotal: '0.00',
      computedIgstTotal: '900.00',
      computedCessTotal: '0.00',
      computedNoteTotal: '5900.00',
      items: [
        {
          id: 'n1',
          slNo: 1,
          description: 'Freight Forwarding',
          hsnCode: '996712',
          quantity: '1',
          units: 'NOS',
          rate: '5000.00',
          discount: '0.00',
          taxableValue: '5000.00',
          gstRate: '18',
          cgstRate: '0',
          cgstAmount: '0.00',
          sgstRate: '0',
          sgstAmount: '0.00',
          igstRate: '18',
          igstAmount: '900.00',
          cessAmount: '0.00',
          lineTotal: '5900.00',
        },
      ],
      validationIssues: [],
      reviewStatus: 'Verified',
      humanVerified: true,
      createdAt: nowIso,
      updatedAt: nowIso,
    },
    // Registered Debit Note (CDNR -> adds to B2B HSN 848180)
    {
      id: 'note-cdnr-dn-1',
      batchId: 'batch-p5-notes',
      clientId: client.id,
      noteType: 'Debit Note',
      financialYear: '2026-27',
      returnPeriod: '10/2026',
      pageStart: 2,
      pageEnd: 2,
      noteNumber: 'DN-26-001',
      normalizedNoteNo: 'DN26001',
      noteDate: '2026-10-22',
      originalInvoiceNumber: 'LM-26-002',
      originalInvoiceDate: '2026-10-08',
      noteReason: 'Supplementary billing',
      preGst: false,
      supplierName: client.name,
      supplierGstin: client.gstin,
      receiverName: 'DELHI ENGINEERING WORKS',
      receiverGstin: '07AAACD1234F1Z5',
      placeOfSupply: '07-Delhi',
      taxTreatment: 'intra',
      reverseCharge: false,
      supplyClassification: 'Regular',
      additionalCharges: '0.00',
      discountTotal: '0.00',
      roundOff: '0.00',
      aiTaxableTotal: '2000.00',
      aiCgstTotal: '180.00',
      aiSgstTotal: '180.00',
      aiIgstTotal: '0.00',
      aiCessTotal: '0.00',
      aiNoteTotal: '2360.00',
      computedTaxableTotal: '2000.00',
      computedCgstTotal: '180.00',
      computedSgstTotal: '180.00',
      computedIgstTotal: '0.00',
      computedCessTotal: '0.00',
      computedNoteTotal: '2360.00',
      items: [
        {
          id: 'n2',
          slNo: 1,
          description: 'Control Valve',
          hsnCode: '848180',
          quantity: '1',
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
      ],
      validationIssues: [],
      reviewStatus: 'Verified',
      humanVerified: true,
      createdAt: nowIso,
      updatedAt: nowIso,
    },
    // Unregistered B2CL Debit Note (CDNUR -> adds to B2C HSN 841370)
    {
      id: 'note-cdnur-dn-1',
      batchId: 'batch-p5-notes',
      clientId: client.id,
      noteType: 'Debit Note',
      financialYear: '2026-27',
      returnPeriod: '10/2026',
      pageStart: 3,
      pageEnd: 3,
      noteNumber: 'DN-26-002',
      normalizedNoteNo: 'DN26002',
      noteDate: '2026-10-25',
      originalInvoiceNumber: 'LM-26-003',
      originalInvoiceDate: '2026-10-11',
      noteReason: 'Accessory addition',
      preGst: false,
      supplierName: client.name,
      supplierGstin: client.gstin,
      receiverName: 'LARGE RETAIL BUYER UP',
      receiverGstin: '',
      placeOfSupply: '09-Uttar Pradesh',
      taxTreatment: 'inter',
      reverseCharge: false,
      supplyClassification: 'B2CL',
      additionalCharges: '0.00',
      discountTotal: '0.00',
      roundOff: '0.00',
      aiTaxableTotal: '10000.00',
      aiCgstTotal: '0.00',
      aiSgstTotal: '0.00',
      aiIgstTotal: '1800.00',
      aiCessTotal: '0.00',
      aiNoteTotal: '11800.00',
      computedTaxableTotal: '10000.00',
      computedCgstTotal: '0.00',
      computedSgstTotal: '0.00',
      computedIgstTotal: '1800.00',
      computedCessTotal: '0.00',
      computedNoteTotal: '11800.00',
      items: [
        {
          id: 'n3',
          slNo: 1,
          description: 'Industrial Pump',
          hsnCode: '841370',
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
      reviewStatus: 'Verified',
      humanVerified: true,
      createdAt: nowIso,
      updatedAt: nowIso,
    },
  ];

  return { client, invoices, notes };
}

async function inspectAndTestOfficialWorkbook(label: string, filePath: string) {
  const buf = await fs.readFile(filePath);
  const filename = path.basename(filePath);
  const ooxml = await inspectXlsxOoxmlStructure(buf);
  const schema = await discoverGstr1WorkbookSchema(buf, filename);
  const proposed = proposeGstr1TemplateMapping(schema);
  const validation = validateGstr1TemplateMapping(schema, proposed);

  console.log(`\n=== OFFICIAL WORKBOOK INSPECTION: ${label} (${filename}) ===`);
  console.log(`SHA-256: ${sha256(buf)}`);
  console.log(
    `Worksheets: ${schema.sheetCount} | Detected Version: ${schema.detectedVersion} | HSN Mode: ${proposed.hsnMode}`
  );
  console.log(
    `OOXML Parts: styles=${ooxml.hasStylesXml}, sharedStrings=${ooxml.hasSharedStringsXml}, calcChain=${ooxml.hasCalcChain}`
  );

  for (const s of schema.sheets) {
    const mapEntry = proposed.sheets.find((m) => m.sheetName === s.sheetName);
    console.log(
      `  - [${s.orderIndex + 1}] "${s.sheetName}" (${s.visibility}) | headerRow=${s.detectedHeaderRow} (${s.headerDetectionConfidence}) | cols=${s.columns.length} | sampleRows=${s.sampleRowCount} | formulas(hdr/data)=${s.formulaCellCountHeader}/${s.formulaCellCountData} | merges=${s.mergedCellRanges.length} | dv=${s.dataValidationCount} | x14dv=${s.x14DataValidationCount} | class=${mapEntry?.classification} -> ${mapEntry?.datasetKey || '(preserve)'}`
    );
  }

  // Acknowledge any unmapped_new sheets explicitly for conversion testing (still preserved untouched)
  const approvedMapping = JSON.parse(JSON.stringify(proposed));
  approvedMapping.acknowledgedUnmappedSheets = approvedMapping.sheets
    .filter((s: { classification: string }) => s.classification === 'unmapped_new')
    .map((s: { sheetName: string }) => s.sheetName);
  for (const s of approvedMapping.sheets) {
    if (s.classification === 'unmapped_new') {
      s.acknowledgedByAdmin = true;
      s.sampleRowPolicy = 'preserve_untouched';
    }
  }

  const { client, invoices, notes } = buildReferenceReconciliationDataset();
  const tplRecord: Gstr1TemplateRecord = {
    id: crypto.randomUUID(),
    filename,
    version: schema.detectedVersion || label,
    storedFilePath: filename,
    fileSizeBytes: buf.length,
    status: 'draft',
    validatedSheets: approvedMapping.sheets
      .filter((s: { datasetKey?: string }) => Boolean(s.datasetKey))
      .map((s: { sheetName: string }) => s.sheetName),
    validationSummary: { allSheetNames: schema.sheets.map((s) => s.sheetName) },
    schemaVersion: 2,
    structureFingerprint: schema.structureFingerprint,
    discoveredSchema: schema,
    mappingConfig: approvedMapping,
    uploadedBy: 'audit-admin',
    uploadedAt: new Date().toISOString(),
  };

  const prepared = previewAndValidateGstr1({
    client,
    salesInvoices: invoices,
    creditDebitNotes: notes,
    activeTemplate: tplRecord,
  });
  assert.equal(
    prepared.summary.canExport,
    true,
    `${label} preview failed: ${prepared.summary.blockingErrors.map((e) => e.message).join('; ')}`
  );

  const outBuf = await populateGstr1TemplateWorkbook({
    templateBuffer: buf,
    template: tplRecord,
    prepared,
  });

  // Verify OOXML preservation against original workbook
  const origZip = await JSZip.loadAsync(buf);
  const outZip = await JSZip.loadAsync(outBuf);
  const outOoxml = await inspectXlsxOoxmlStructure(outBuf);
  assert.equal(outOoxml.sheetNames.length, ooxml.sheetNames.length, 'Worksheet count must be preserved');
  assert.deepEqual(outOoxml.sheetNames, ooxml.sheetNames, 'Worksheet names/order must be preserved');
  assert.equal(outZip.file('xl/calcChain.xml'), null, 'Stale calcChain.xml must be stripped');
  const outWbXml = await outZip.file('xl/workbook.xml')!.async('string');
  assert.ok(outWbXml.includes('fullCalcOnLoad="1"'), 'fullCalcOnLoad="1" must be set');

  for (const sheetMeta of schema.sheets) {
    const entry = approvedMapping.sheets.find(
      (s: { sheetName: string }) => s.sheetName === sheetMeta.sheetName
    );
    const origXml = await origZip.file(sheetMeta.zipPath)!.async('string');
    const outXml = await outZip.file(sheetMeta.zipPath)!.async('string');
    if (entry.sampleRowPolicy === 'preserve_untouched') {
      assert.equal(
        outXml,
        origXml,
        `Preserved sheet "${sheetMeta.sheetName}" must remain byte-for-byte identical`
      );
    } else {
      // Ensure x14:dataValidations and mergeCells counts remain intact on patched sheets
      const origX14 = (origXml.match(/<x14:dataValidation\b/g) || []).length;
      const outX14 = (outXml.match(/<x14:dataValidation\b/g) || []).length;
      assert.equal(outX14, origX14, `x14:dataValidations count must be preserved on ${sheetMeta.sheetName}`);
      const origMerges = (origXml.match(/<mergeCell\b/g) || []).length;
      const outMerges = (outXml.match(/<mergeCell\b/g) || []).length;
      assert.equal(outMerges, origMerges, `mergeCells count must be preserved on ${sheetMeta.sheetName}`);
    }
  }

  // Reopen with ExcelJS to ensure clean parse
  const wb = new ExcelJS.Workbook();
  await wb.xlsx.load(outBuf as unknown as Parameters<typeof wb.xlsx.load>[0]);
  assert.equal(wb.worksheets.length, schema.sheetCount);
  console.log(
    `[PASS] ${label} conversion & OOXML integrity verified (validation.valid=${validation.valid}, outputBytes=${outBuf.length})`
  );
}

async function runPhase5Acceptance() {
  console.log('=== PHASE 5: GST CALCULATION RECONCILIATION & UNSUPPORTED SCHEDULE AUDIT ===');

  // 1. Exact deterministic GST calculation reconciliation across ALL 7 implemented schedules
  const { client, invoices, notes } = buildReferenceReconciliationDataset();
  const prepared = previewAndValidateGstr1({
    client,
    salesInvoices: invoices,
    creditDebitNotes: notes,
    activeTemplate: null,
  });

  // Only NO_ACTIVE_TEMPLATE should appear when activeTemplate is null
  assert.deepEqual(
    prepared.summary.blockingErrors.map((e) => e.code),
    ['NO_ACTIVE_TEMPLATE']
  );

  // Independently compute expected net totals from source records
  const expectedTaxable = new Decimal(25000 + 30000 + 120000 + 5000 + 3000 - 5000 + 2000 + 10000); // 190,000.00
  const expectedIgst = new Decimal(4500 + 21600 - 900 + 1800); // 27,000.00
  const expectedCgst = new Decimal(2050 + 450 + 270 + 180); // 2,950.00
  const expectedSgst = new Decimal(2050 + 450 + 270 + 180); // 2,950.00
  const expectedCess = new Decimal(0);
  const expectedGross = expectedTaxable
    .plus(expectedIgst)
    .plus(expectedCgst)
    .plus(expectedSgst)
    .plus(expectedCess); // 222,900.00

  assert.equal(prepared.summary.totalTaxableValue, expectedTaxable.toFixed(2));
  assert.equal(prepared.summary.totalIgst, expectedIgst.toFixed(2));
  assert.equal(prepared.summary.totalCgst, expectedCgst.toFixed(2));
  assert.equal(prepared.summary.totalSgst, expectedSgst.toFixed(2));
  assert.equal(prepared.summary.totalCess, expectedCess.toFixed(2));
  assert.equal(prepared.summary.totalInvoiceValue, expectedGross.toFixed(2));

  // Verify schedule row counts
  assert.equal(prepared.b2bRows.length, 3, 'B2B: 1 collapsed 18% row + 2 multi-rate rows');
  assert.equal(prepared.b2clRows.length, 1, 'B2CL: 1 inter-state > ₹1L row');
  assert.equal(prepared.b2csRows.length, 1, 'B2CS: 2 intra-state invoices consolidated into 1 row');
  assert.equal(prepared.cdnrRows.length, 2, 'CDNR: 1 CN + 1 DN');
  assert.equal(prepared.cdnurRows.length, 1, 'CDNUR: 1 unregistered B2CL DN');
  assert.equal(prepared.docsRows.length, 3, 'DOCS: outward invoices, credit notes, debit notes');

  // Reconcile schedule-by-schedule taxable totals:
  // B2B (55,000) + B2CL (120,000) + B2CS (8,000) + CDNR net (-5,000 + 2,000 = -3,000) + CDNUR (+10,000) = 190,000
  const b2bTaxable = prepared.b2bRows.reduce((s, r) => s.plus(r.taxableValue), new Decimal(0));
  const b2clTaxable = prepared.b2clRows.reduce((s, r) => s.plus(r.taxableValue), new Decimal(0));
  const b2csTaxable = prepared.b2csRows.reduce((s, r) => s.plus(r.taxableValue), new Decimal(0));
  const cdnrNetTaxable = prepared.cdnrRows.reduce(
    (s, r) => s.plus(new Decimal(r.taxableValue).times(r.noteType === 'C' ? -1 : 1)),
    new Decimal(0)
  );
  const cdnurNetTaxable = prepared.cdnurRows.reduce(
    (s, r) => s.plus(new Decimal(r.taxableValue).times(r.noteType === 'C' ? -1 : 1)),
    new Decimal(0)
  );
  const schedulesNetTaxable = b2bTaxable
    .plus(b2clTaxable)
    .plus(b2csTaxable)
    .plus(cdnrNetTaxable)
    .plus(cdnurNetTaxable);
  assert.equal(schedulesNetTaxable.toFixed(2), expectedTaxable.toFixed(2));

  // Reconcile V2.0 single HSN (hsn_combined) AND V2.2 split HSN (hsn_b2b + hsn_b2c) on ALL monetary columns
  const sumHsn = (rows: typeof prepared.hsnCombinedRows) => ({
    taxable: rows.reduce((s, r) => s.plus(r.taxableValue), new Decimal(0)),
    igst: rows.reduce((s, r) => s.plus(r.igst), new Decimal(0)),
    cgst: rows.reduce((s, r) => s.plus(r.cgst), new Decimal(0)),
    sgst: rows.reduce((s, r) => s.plus(r.sgst), new Decimal(0)),
    cess: rows.reduce((s, r) => s.plus(r.cess), new Decimal(0)),
    totalVal: rows.reduce((s, r) => s.plus(r.totalValue), new Decimal(0)),
  });

  const comb = sumHsn(prepared.hsnCombinedRows);
  const b2bHsn = sumHsn(prepared.hsnB2bRows);
  const b2cHsn = sumHsn(prepared.hsnB2cRows);

  assert.equal(comb.taxable.toFixed(2), expectedTaxable.toFixed(2));
  assert.equal(comb.igst.toFixed(2), expectedIgst.toFixed(2));
  assert.equal(comb.cgst.toFixed(2), expectedCgst.toFixed(2));
  assert.equal(comb.sgst.toFixed(2), expectedSgst.toFixed(2));
  assert.equal(comb.cess.toFixed(2), expectedCess.toFixed(2));
  assert.equal(comb.totalVal.toFixed(2), expectedGross.toFixed(2));

  // Split HSN(B2B) must strictly equal B2B + CDNR (55,000 - 5,000 + 2,000 = 52,000)
  assert.equal(b2bHsn.taxable.toFixed(2), b2bTaxable.plus(cdnrNetTaxable).toFixed(2));
  assert.equal(b2bHsn.taxable.toFixed(2), '52000.00');
  // Split HSN(B2C) must strictly equal B2CL + B2CS + CDNUR (120,000 + 8,000 + 10,000 = 138,000)
  assert.equal(b2cHsn.taxable.toFixed(2), b2clTaxable.plus(b2csTaxable).plus(cdnurNetTaxable).toFixed(2));
  assert.equal(b2cHsn.taxable.toFixed(2), '138000.00');
  // Split HSN(B2B) + HSN(B2C) === Combined HSN on every single column
  assert.equal(b2bHsn.taxable.plus(b2cHsn.taxable).toFixed(2), comb.taxable.toFixed(2));
  assert.equal(b2bHsn.igst.plus(b2cHsn.igst).toFixed(2), comb.igst.toFixed(2));
  assert.equal(b2bHsn.cgst.plus(b2cHsn.cgst).toFixed(2), comb.cgst.toFixed(2));
  assert.equal(b2bHsn.sgst.plus(b2cHsn.sgst).toFixed(2), comb.sgst.toFixed(2));
  assert.equal(b2bHsn.cess.plus(b2cHsn.cess).toFixed(2), comb.cess.toFixed(2));
  assert.equal(b2bHsn.totalVal.plus(b2cHsn.totalVal).toFixed(2), comb.totalVal.toFixed(2));

  // Reconcile DOCS counts against exact source document counts
  const invDoc = prepared.docsRows.find((r) => r.natureOfDocument === 'Invoices for outward supply')!;
  const cnDoc = prepared.docsRows.find((r) => r.natureOfDocument === 'Credit Note')!;
  const dnDoc = prepared.docsRows.find((r) => r.natureOfDocument === 'Debit Note')!;
  assert.equal(invDoc.totalNumber, 5);
  assert.equal(invDoc.srNoFrom, 'LM-26-001');
  assert.equal(invDoc.srNoTo, 'LM-26-005');
  assert.equal(cnDoc.totalNumber, 1);
  assert.equal(dnDoc.totalNumber, 2);

  console.log(
    `[PASS] GST Calculation Reconciliation: Net Taxable=₹${comb.taxable.toFixed(2)} (B2B+CDNR=₹${b2bHsn.taxable.toFixed(2)}, B2C+CDNUR=₹${b2cHsn.taxable.toFixed(2)}), IGST=₹${comb.igst.toFixed(2)}, CGST=₹${comb.cgst.toFixed(2)}, SGST=₹${comb.sgst.toFixed(2)}, Total=₹${comb.totalVal.toFixed(2)}, Docs=5 inv / 1 CN / 2 DN`
  );

  // 2. Verify all unsupported GSTN schedules are explicitly classified and never mapped to datasets
  const unsupportedTabs = [
    'exp',
    'expa',
    'at',
    'ata',
    'atadj',
    'atadja',
    'exemp',
    'b2ba',
    'b2cla',
    'b2csa',
    'cdnra',
    'cdnura',
    'eco',
    'ecob2b',
    'ecob2c',
    'ecourp2b',
    'ecourp2c',
    'ecoab2b',
    'supeco',
    'supecoa',
    'Master',
    'Help Instructions',
  ];
  for (const tab of unsupportedTabs) {
    const desc = findKnownUnsupportedDescriptor(tab);
    assert.ok(desc, `Unsupported/reference GSTN tab "${tab}" must have an explicit descriptor`);
    const accidentallyMatchedDataset = Object.values(GSTR1_DATASET_REGISTRY).find((ds) =>
      ds.sheetNameAliases.some((rx) => rx.test(tab.toLowerCase()))
    );
    assert.equal(
      accidentallyMatchedDataset,
      undefined,
      `Unsupported GSTN tab "${tab}" must NEVER auto-match an implemented dataset`
    );
  }
  console.log(
    `[PASS] Unsupported/reference schedule guards verified across ${unsupportedTabs.length} GSTN worksheet names`
  );

  // 3. Official GSTN V2.0 & V2.2 Workbook Verification (NO synthetic fallback!)
  const v20Path = process.env.OFFICIAL_GSTR1_V20_PATH?.trim() || '';
  const v22Path = process.env.OFFICIAL_GSTR1_V22_PATH?.trim() || '';

  let verifiedOfficialCount = 0;
  if (v20Path) {
    await inspectAndTestOfficialWorkbook('GSTN Official V2.0', v20Path);
    verifiedOfficialCount++;
  } else {
    console.log(
      '[NOT VERIFIED] Official GSTN V2.0 workbook not provided (set OFFICIAL_GSTR1_V20_PATH to run real official V2.0 workbook acceptance).'
    );
  }

  if (v22Path) {
    await inspectAndTestOfficialWorkbook('GSTN Official V2.2', v22Path);
    verifiedOfficialCount++;
  } else {
    console.log(
      '[NOT VERIFIED] Official GSTN V2.2 workbook not provided (set OFFICIAL_GSTR1_V22_PATH to run real official V2.2 workbook acceptance).'
    );
  }

  console.log(
    `[SUMMARY] Official workbooks verified: ${verifiedOfficialCount}/2 | GSTN Offline Utility import: NOT VERIFIED (utility unavailable in environment)`
  );
}

runPhase5Acceptance().catch((err) => {
  console.error('Phase 5 acceptance check failed:', err);
  process.exit(1);
});
