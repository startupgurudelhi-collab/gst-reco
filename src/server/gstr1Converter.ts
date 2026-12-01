import crypto from 'crypto';
import Decimal from 'decimal.js';
import fs from 'fs/promises';
import path from 'path';
import {
  d,
  fmt2,
  isValidIsoDate,
  normalizeInvoiceNumber,
  validateGstin,
} from '../shared/gstValidator.ts';
import {
  classifyCreditDebitNoteForGstr1,
  classifySalesInvoiceForGstr1,
  formatDateGstr1,
  normalizeUqcForGstr1,
} from '../shared/gstr1Rules.ts';
import type {
  ClientRecord,
  CreditDebitNoteRecord,
  ExtractedInvoice,
  Gstr1ClassificationRules,
  Gstr1ConversionSummary,
  Gstr1TemplateRecord,
  Gstr1ValidationFinding,
  InvoiceLineItem,
} from '../shared/types.ts';
import {
  patchGstr1TemplateWorkbookOoxml,
  type OoxmlSheetPatch,
} from './gstr1OoxmlPatcher.ts';
import { readGstr1TemplateFile } from './gstr1Template.ts';
import { EXPORTS_DIR, resolveSafeStoragePath } from './storage.ts';

function normHeader(raw: string): string {
  return raw
    .toLowerCase()
    .replace(/[\r\n]+/g, ' ')
    .replace(/[^a-z0-9/%]+/g, ' ')
    .replace(/\s+/g, ' ')
    .trim();
}

function toNum(val: Decimal | string | number): number {
  const n = Number(val instanceof Decimal ? val.toFixed(2) : val);
  return Number.isFinite(n) ? n : 0;
}

function toQtyNum(val: Decimal | string | number): number {
  const n = Number(val instanceof Decimal ? val.toDecimalPlaces(4).toString() : val);
  return Number.isFinite(n) ? n : 0;
}

function toRateNum(val: string | number): number {
  const n = Number(val);
  return Number.isFinite(n) ? n : 0;
}

interface RateBucket {
  rateKey: string;
  rateNum: number;
  taxableValue: Decimal;
  cessAmount: Decimal;
  igstAmount: Decimal;
  cgstAmount: Decimal;
  sgstAmount: Decimal;
}

/**
 * Aggregates line items of an invoice or note strictly by GST rate.
 * Multiple items sharing the same GST rate collapse into ONE row so taxable value
 * and invoice value are never duplicated. Multi-rate documents emit one row per distinct rate.
 */
function aggregateItemsByGstRate(items: InvoiceLineItem[]): RateBucket[] {
  const map = new Map<string, RateBucket>();
  for (const item of items) {
    const rateDec = d(item.gstRate);
    const rateKey = rateDec.toFixed(2);
    let bucket = map.get(rateKey);
    if (!bucket) {
      bucket = {
        rateKey,
        rateNum: toRateNum(rateDec.toString()),
        taxableValue: new Decimal(0),
        cessAmount: new Decimal(0),
        igstAmount: new Decimal(0),
        cgstAmount: new Decimal(0),
        sgstAmount: new Decimal(0),
      };
      map.set(rateKey, bucket);
    }
    bucket.taxableValue = bucket.taxableValue.plus(d(item.taxableValue));
    bucket.cessAmount = bucket.cessAmount.plus(d(item.cessAmount));
    bucket.igstAmount = bucket.igstAmount.plus(d(item.igstAmount));
    bucket.cgstAmount = bucket.cgstAmount.plus(d(item.cgstAmount));
    bucket.sgstAmount = bucket.sgstAmount.plus(d(item.sgstAmount));
  }
  return Array.from(map.values()).sort((a, b) => a.rateNum - b.rateNum);
}

interface B2bRow {
  gstin: string;
  receiverName: string;
  invoiceNumber: string;
  invoiceDate: string;
  invoiceValue: number;
  placeOfSupply: string;
  reverseCharge: 'Y' | 'N';
  applicablePct: number | '';
  invoiceType: string;
  ecommerceGstin: string;
  rate: number;
  taxableValue: number;
  cessAmount: number;
}

interface B2clRow {
  invoiceNumber: string;
  invoiceDate: string;
  invoiceValue: number;
  placeOfSupply: string;
  applicablePct: number | '';
  rate: number;
  taxableValue: number;
  cessAmount: number;
  ecommerceGstin: string;
}

interface B2csRow {
  type: 'E' | 'OE';
  placeOfSupply: string;
  applicablePct: number | '';
  rate: number;
  taxableValue: number;
  cessAmount: number;
  ecommerceGstin: string;
}

interface CdnrRow {
  gstin: string;
  receiverName: string;
  noteNumber: string;
  noteDate: string;
  noteType: 'C' | 'D';
  placeOfSupply: string;
  reverseCharge: 'Y' | 'N';
  noteSupplyType: string;
  noteValue: number;
  applicablePct: number | '';
  rate: number;
  taxableValue: number;
  cessAmount: number;
}

interface CdnurRow {
  urType: 'B2CL' | 'EXPWP' | 'EXPWOP';
  noteNumber: string;
  noteDate: string;
  noteType: 'C' | 'D';
  placeOfSupply: string;
  noteValue: number;
  applicablePct: number | '';
  rate: number;
  taxableValue: number;
  cessAmount: number;
}

interface HsnRow {
  hsn: string;
  description: string;
  uqc: string;
  totalQuantity: number;
  totalValue: number;
  rate: number;
  taxableValue: number;
  igst: number;
  cgst: number;
  sgst: number;
  cess: number;
}

interface DocsRow {
  natureOfDocument: string;
  srNoFrom: string;
  srNoTo: string;
  totalNumber: number;
  cancelled: number;
}

export interface Gstr1PreparedData {
  summary: Gstr1ConversionSummary;
  b2bRows: B2bRow[];
  b2clRows: B2clRow[];
  b2csRows: B2csRow[];
  cdnrRows: CdnrRow[];
  cdnurRows: CdnurRow[];
  hsnRows: HsnRow[];
  docsRows: DocsRow[];
}

function buildDocsSeriesRows(
  natureOfDocument: string,
  docNumbers: string[]
): DocsRow[] {
  const cleaned = Array.from(new Set(docNumbers.map((s) => s.trim()).filter(Boolean)));
  if (cleaned.length === 0) return [];

  // Group by alphanumeric prefix before trailing digits so separate invoice series stay accurate
  const seriesMap = new Map<string, Array<{ raw: string; num: number }>>();
  const unparsed: string[] = [];

  for (const numStr of cleaned) {
    const m = numStr.match(/^(.*?)(\d+)$/);
    if (m) {
      const prefix = m[1];
      const seq = Number(m[2]);
      const list = seriesMap.get(prefix) || [];
      list.push({ raw: numStr, num: seq });
      seriesMap.set(prefix, list);
    } else {
      unparsed.push(numStr);
    }
  }

  const rows: DocsRow[] = [];
  for (const [, list] of Array.from(seriesMap.entries()).sort((a, b) => a[0].localeCompare(b[0]))) {
    list.sort((a, b) => a.num - b.num || a.raw.localeCompare(b.raw));
    rows.push({
      natureOfDocument,
      srNoFrom: list[0].raw,
      srNoTo: list[list.length - 1].raw,
      totalNumber: list.length,
      cancelled: 0,
    });
  }

  if (unparsed.length > 0) {
    unparsed.sort();
    rows.push({
      natureOfDocument,
      srNoFrom: unparsed[0],
      srNoTo: unparsed[unparsed.length - 1],
      totalNumber: unparsed.length,
      cancelled: 0,
    });
  }

  return rows;
}

/**
 * Validates and prepares all GSTR-1 worksheet datasets from verified sales invoices
 * and verified credit/debit notes for a specific client & period.
 */
export function previewAndValidateGstr1(params: {
  client: ClientRecord;
  salesInvoices: ExtractedInvoice[];
  creditDebitNotes: CreditDebitNoteRecord[];
  activeTemplate: Gstr1TemplateRecord | null;
  rules?: Gstr1ClassificationRules;
  roundOffTolerance?: number;
}): Gstr1PreparedData {
  const { client, salesInvoices, creditDebitNotes, activeTemplate, rules } = params;
  const tolerance = new Decimal(params.roundOffTolerance ?? 1.0);
  const supplierStateCode =
    client.stateCode || validateGstin(client.gstin).stateCode || '';

  const blockingErrors: Gstr1ValidationFinding[] = [];
  const warnings: Gstr1ValidationFinding[] = [];

  if (!activeTemplate) {
    blockingErrors.push({
      recordType: 'template',
      documentNumber: '-',
      severity: 'error',
      code: 'NO_ACTIVE_TEMPLATE',
      message:
        'No active official GSTR-1 Excel template is configured. Ask Master Admin to upload and activate the official GSTR-1 template first.',
    });
  }

  // Strictly enforce verified status for GSTR-1 inclusion
  const verifiedInvoices: ExtractedInvoice[] = [];
  let excludedInvoices = 0;

  for (const inv of salesInvoices) {
    if (inv.reviewStatus !== 'Verified' || !inv.humanVerified) {
      excludedInvoices++;
      warnings.push({
        recordType: 'invoice',
        recordId: inv.id,
        documentNumber: inv.invoiceNumber || '(blank)',
        severity: 'warning',
        code: 'UNVERIFIED_EXCLUDED',
        message: `Sales invoice "${inv.invoiceNumber || '(blank)'}" is ${inv.reviewStatus} and excluded from GSTR-1 until verified.`,
      });
      continue;
    }
    verifiedInvoices.push(inv);
  }

  const verifiedNotes: CreditDebitNoteRecord[] = [];
  let excludedNotes = 0;

  for (const note of creditDebitNotes) {
    if (note.reviewStatus !== 'Verified' || !note.humanVerified) {
      excludedNotes++;
      warnings.push({
        recordType: note.noteType === 'Credit Note' ? 'credit_note' : 'debit_note',
        recordId: note.id,
        documentNumber: note.noteNumber || '(blank)',
        severity: 'warning',
        code: 'UNVERIFIED_EXCLUDED',
        message: `${note.noteType} "${note.noteNumber || '(blank)'}" is ${note.reviewStatus} and excluded from GSTR-1 until verified.`,
      });
      continue;
    }
    verifiedNotes.push(note);
  }

  if (verifiedInvoices.length === 0 && verifiedNotes.length === 0) {
    blockingErrors.push({
      recordType: 'invoice',
      documentNumber: '-',
      severity: 'error',
      code: 'NO_VERIFIED_RECORDS',
      message:
        'No verified sales invoices or credit/debit notes found for this client and return period. Verify records before generating GSTR-1.',
    });
  }

  // Duplicate detection within verified set
  const invNoCounts = new Map<string, number>();
  for (const inv of verifiedInvoices) {
    const norm = normalizeInvoiceNumber(inv.invoiceNumber);
    if (!norm) continue;
    invNoCounts.set(norm, (invNoCounts.get(norm) ?? 0) + 1);
  }
  const noteNoCounts = new Map<string, number>();
  for (const note of verifiedNotes) {
    const norm = normalizeInvoiceNumber(note.noteNumber);
    if (!norm) continue;
    const key = `${note.noteType}::${norm}`;
    noteNoCounts.set(key, (noteNoCounts.get(key) ?? 0) + 1);
  }

  const b2bRows: B2bRow[] = [];
  const b2clRows: B2clRow[] = [];
  const b2csMap = new Map<
    string,
    {
      type: 'E' | 'OE';
      placeOfSupply: string;
      applicablePct: number | '';
      rate: number;
      taxableValue: Decimal;
      cessAmount: Decimal;
      ecommerceGstin: string;
    }
  >();
  const cdnrRows: CdnrRow[] = [];
  const cdnurRows: CdnurRow[] = [];
  const hsnMap = new Map<
    string,
    {
      hsn: string;
      description: string;
      uqc: string;
      rate: number;
      totalQuantity: Decimal;
      totalValue: Decimal;
      taxableValue: Decimal;
      igst: Decimal;
      cgst: Decimal;
      sgst: Decimal;
      cess: Decimal;
    }
  >();

  let totalTaxable = new Decimal(0);
  let totalInvoiceVal = new Decimal(0);
  let totalIgst = new Decimal(0);
  let totalCgst = new Decimal(0);
  let totalSgst = new Decimal(0);
  let totalCess = new Decimal(0);

  const issuedSalesInvoiceNumbers: string[] = [];
  const issuedCreditNoteNumbers: string[] = [];
  const issuedDebitNoteNumbers: string[] = [];

  const accumulateHsn = (
    items: InvoiceLineItem[],
    sign: 1 | -1,
    docNumber: string,
    recordType: 'invoice' | 'credit_note' | 'debit_note',
    recordId: string
  ) => {
    for (let idx = 0; idx < items.length; idx++) {
      const it = items[idx];
      const hsnClean = (it.hsnCode || '').trim();
      if (!hsnClean) {
        blockingErrors.push({
          recordType,
          recordId,
          documentNumber: docNumber,
          severity: 'error',
          code: 'MISSING_HSN',
          message: `${docNumber} (Item #${idx + 1}: "${it.description || 'Unnamed'}") is missing an HSN/SAC code. Enter HSN/SAC before GSTR-1 export.`,
        });
        continue;
      }
      const desc = (it.description || '').trim().slice(0, 30);
      const uqc = normalizeUqcForGstr1(it.units, hsnClean);
      const rateDec = d(it.gstRate);
      const rateNum = toRateNum(rateDec.toString());
      const key = `${hsnClean}::${desc.toUpperCase()}::${uqc}::${rateDec.toFixed(2)}`;

      let bucket = hsnMap.get(key);
      if (!bucket) {
        bucket = {
          hsn: hsnClean,
          description: desc,
          uqc,
          rate: rateNum,
          totalQuantity: new Decimal(0),
          totalValue: new Decimal(0),
          taxableValue: new Decimal(0),
          igst: new Decimal(0),
          cgst: new Decimal(0),
          sgst: new Decimal(0),
          cess: new Decimal(0),
        };
        hsnMap.set(key, bucket);
      }

      const qty = uqc === 'NA' ? new Decimal(0) : d(it.quantity).times(sign);
      const taxable = d(it.taxableValue).times(sign);
      const igst = d(it.igstAmount).times(sign);
      const cgst = d(it.cgstAmount).times(sign);
      const sgst = d(it.sgstAmount).times(sign);
      const cess = d(it.cessAmount).times(sign);
      const lineGross = taxable.plus(igst).plus(cgst).plus(sgst).plus(cess);

      bucket.totalQuantity = bucket.totalQuantity.plus(qty);
      bucket.taxableValue = bucket.taxableValue.plus(taxable);
      bucket.igst = bucket.igst.plus(igst);
      bucket.cgst = bucket.cgst.plus(cgst);
      bucket.sgst = bucket.sgst.plus(sgst);
      bucket.cess = bucket.cess.plus(cess);
      bucket.totalValue = bucket.totalValue.plus(lineGross);
    }
  };

  // Process verified sales invoices
  for (const inv of verifiedInvoices) {
    const docNo = inv.invoiceNumber?.trim() || '';
    const normNo = normalizeInvoiceNumber(docNo);

    if (!docNo) {
      blockingErrors.push({
        recordType: 'invoice',
        recordId: inv.id,
        documentNumber: '(blank)',
        severity: 'error',
        code: 'MISSING_INVOICE_NUMBER',
        message: 'Verified invoice is missing Invoice Number.',
      });
      continue;
    }

    if (normNo && (invNoCounts.get(normNo) ?? 0) > 1) {
      blockingErrors.push({
        recordType: 'invoice',
        recordId: inv.id,
        documentNumber: docNo,
        severity: 'error',
        code: 'DUPLICATE_INVOICE_NUMBER',
        message: `Duplicate Invoice Number "${docNo}" detected in this GSTR-1 export period.`,
      });
    }

    if (!isValidIsoDate(inv.invoiceDate)) {
      blockingErrors.push({
        recordType: 'invoice',
        recordId: inv.id,
        documentNumber: docNo,
        severity: 'error',
        code: 'INVALID_INVOICE_DATE',
        message: `Invoice "${docNo}" has invalid date "${inv.invoiceDate}".`,
      });
      continue;
    }

    if (!inv.items || inv.items.length === 0) {
      blockingErrors.push({
        recordType: 'invoice',
        recordId: inv.id,
        documentNumber: docNo,
        severity: 'error',
        code: 'NO_LINE_ITEMS',
        message: `Invoice "${docNo}" has no line items.`,
      });
      continue;
    }

    if (inv.ecommerceGstin?.trim() && !validateGstin(inv.ecommerceGstin).validFormat) {
      blockingErrors.push({
        recordType: 'invoice',
        recordId: inv.id,
        documentNumber: docNo,
        severity: 'error',
        code: 'INVALID_ECOMMERCE_GSTIN',
        message: `Invoice "${docNo}" has invalid E-Commerce GSTIN "${inv.ecommerceGstin}".`,
      });
    }

    const cls = classifySalesInvoiceForGstr1(inv, supplierStateCode, rules);
    if (cls.bucket === 'unclassified' || !cls.pos) {
      blockingErrors.push({
        recordType: 'invoice',
        recordId: inv.id,
        documentNumber: docNo,
        severity: 'error',
        code: 'CLASSIFICATION_ERROR',
        message: cls.error || `Could not classify invoice "${docNo}" for GSTR-1.`,
      });
      continue;
    }

    // Check POS vs tax treatment consistency
    if (cls.isInterstate && inv.taxTreatment === 'intra') {
      blockingErrors.push({
        recordType: 'invoice',
        recordId: inv.id,
        documentNumber: docNo,
        severity: 'error',
        code: 'POS_TAX_MISMATCH',
        message: `Invoice "${docNo}": Place of Supply (${cls.pos.formatted}) is Inter-State relative to supplier state (${supplierStateCode}), yet CGST+SGST (Intra-State) is applied.`,
      });
    } else if (!cls.isInterstate && inv.taxTreatment === 'inter') {
      blockingErrors.push({
        recordType: 'invoice',
        recordId: inv.id,
        documentNumber: docNo,
        severity: 'error',
        code: 'POS_TAX_MISMATCH',
        message: `Invoice "${docNo}": Place of Supply (${cls.pos.formatted}) is Intra-State relative to supplier state (${supplierStateCode}), yet IGST (Inter-State) is applied.`,
      });
    }

    // Check taxable / invoice total consistency
    const rateBuckets = aggregateItemsByGstRate(inv.items);
    const sumRateTaxable = rateBuckets.reduce((acc, b) => acc.plus(b.taxableValue), new Decimal(0));
    const computedTaxable = d(inv.computedTaxableTotal);
    if (sumRateTaxable.minus(computedTaxable).abs().gt(tolerance)) {
      blockingErrors.push({
        recordType: 'invoice',
        recordId: inv.id,
        documentNumber: docNo,
        severity: 'error',
        code: 'TAXABLE_TOTAL_MISMATCH',
        message: `Invoice "${docNo}": Rate-wise taxable sum (₹${fmt2(sumRateTaxable)}) does not match computed invoice taxable total (₹${fmt2(computedTaxable)}).`,
      });
    }

    const invValDec = d(inv.computedInvoiceTotal);
    const expectedFromRates = rateBuckets
      .reduce(
        (acc, b) =>
          acc
            .plus(b.taxableValue)
            .plus(b.igstAmount)
            .plus(b.cgstAmount)
            .plus(b.sgstAmount)
            .plus(b.cessAmount),
        new Decimal(0)
      )
      .plus(d(inv.additionalCharges))
      .minus(d(inv.discountTotal))
      .plus(d(inv.roundOff));
    if (expectedFromRates.minus(invValDec).abs().gt(tolerance)) {
      blockingErrors.push({
        recordType: 'invoice',
        recordId: inv.id,
        documentNumber: docNo,
        severity: 'error',
        code: 'INVOICE_TOTAL_MISMATCH',
        message: `Invoice "${docNo}": Invoice value (₹${fmt2(invValDec)}) disagrees with rate-wise totals + adjustments (₹${fmt2(expectedFromRates)}).`,
      });
    }

    const formattedDate = formatDateGstr1(inv.invoiceDate);
    const applicablePct: number | '' = inv.applicableTaxRatePct
      ? toRateNum(inv.applicableTaxRatePct)
      : '';
    const ecomGstin = (inv.ecommerceGstin || '').trim().toUpperCase();
    const rcFlag: 'Y' | 'N' = inv.reverseCharge ? 'Y' : 'N';

    if (cls.bucket === 'b2b') {
      for (const rb of rateBuckets) {
        b2bRows.push({
          gstin: inv.receiverGstin.trim().toUpperCase(),
          receiverName: inv.receiverName.trim(),
          invoiceNumber: docNo,
          invoiceDate: formattedDate,
          invoiceValue: toNum(invValDec),
          placeOfSupply: cls.pos.formatted,
          reverseCharge: rcFlag,
          applicablePct,
          invoiceType: cls.invoiceType,
          ecommerceGstin: ecomGstin,
          rate: rb.rateNum,
          taxableValue: toNum(rb.taxableValue),
          cessAmount: toNum(rb.cessAmount),
        });
      }
      issuedSalesInvoiceNumbers.push(docNo);
      accumulateHsn(inv.items, 1, docNo, 'invoice', inv.id);
    } else if (cls.bucket === 'b2cl') {
      for (const rb of rateBuckets) {
        b2clRows.push({
          invoiceNumber: docNo,
          invoiceDate: formattedDate,
          invoiceValue: toNum(invValDec),
          placeOfSupply: cls.pos.formatted,
          applicablePct,
          rate: rb.rateNum,
          taxableValue: toNum(rb.taxableValue),
          cessAmount: toNum(rb.cessAmount),
          ecommerceGstin: ecomGstin,
        });
      }
      issuedSalesInvoiceNumbers.push(docNo);
      accumulateHsn(inv.items, 1, docNo, 'invoice', inv.id);
    } else if (cls.bucket === 'b2cs') {
      const b2csType: 'E' | 'OE' = ecomGstin ? 'E' : 'OE';
      for (const rb of rateBuckets) {
        const key = `${b2csType}::${cls.pos.formatted}::${applicablePct}::${rb.rateKey}::${ecomGstin}`;
        let group = b2csMap.get(key);
        if (!group) {
          group = {
            type: b2csType,
            placeOfSupply: cls.pos.formatted,
            applicablePct,
            rate: rb.rateNum,
            taxableValue: new Decimal(0),
            cessAmount: new Decimal(0),
            ecommerceGstin: ecomGstin,
          };
          b2csMap.set(key, group);
        }
        group.taxableValue = group.taxableValue.plus(rb.taxableValue);
        group.cessAmount = group.cessAmount.plus(rb.cessAmount);
      }
      issuedSalesInvoiceNumbers.push(docNo);
      accumulateHsn(inv.items, 1, docNo, 'invoice', inv.id);
    } else if (cls.bucket === 'cdnr') {
      const nType: 'C' | 'D' = inv.docType === 'Credit Note' ? 'C' : 'D';
      for (const rb of rateBuckets) {
        cdnrRows.push({
          gstin: inv.receiverGstin.trim().toUpperCase(),
          receiverName: inv.receiverName.trim(),
          noteNumber: docNo,
          noteDate: formattedDate,
          noteType: nType,
          placeOfSupply: cls.pos.formatted,
          reverseCharge: rcFlag,
          noteSupplyType: cls.invoiceType || 'Regular B2B',
          noteValue: toNum(invValDec),
          applicablePct,
          rate: rb.rateNum,
          taxableValue: toNum(rb.taxableValue),
          cessAmount: toNum(rb.cessAmount),
        });
      }
      if (nType === 'C') issuedCreditNoteNumbers.push(docNo);
      else issuedDebitNoteNumbers.push(docNo);
      accumulateHsn(inv.items, nType === 'C' ? -1 : 1, docNo, 'invoice', inv.id);
    } else if (cls.bucket === 'cdnur') {
      const nType: 'C' | 'D' = inv.docType === 'Credit Note' ? 'C' : 'D';
      for (const rb of rateBuckets) {
        cdnurRows.push({
          urType: 'B2CL',
          noteNumber: docNo,
          noteDate: formattedDate,
          noteType: nType,
          placeOfSupply: cls.pos.formatted,
          noteValue: toNum(invValDec),
          applicablePct,
          rate: rb.rateNum,
          taxableValue: toNum(rb.taxableValue),
          cessAmount: toNum(rb.cessAmount),
        });
      }
      if (nType === 'C') issuedCreditNoteNumbers.push(docNo);
      else issuedDebitNoteNumbers.push(docNo);
      accumulateHsn(inv.items, nType === 'C' ? -1 : 1, docNo, 'invoice', inv.id);
    }

    const sign = inv.docType === 'Credit Note' ? -1 : 1;
    totalTaxable = totalTaxable.plus(sumRateTaxable.times(sign));
    totalInvoiceVal = totalInvoiceVal.plus(invValDec.times(sign));
    totalIgst = totalIgst.plus(d(inv.computedIgstTotal).times(sign));
    totalCgst = totalCgst.plus(d(inv.computedCgstTotal).times(sign));
    totalSgst = totalSgst.plus(d(inv.computedSgstTotal).times(sign));
    totalCess = totalCess.plus(d(inv.computedCessTotal).times(sign));
  }

  // Process dedicated verified Credit/Debit Notes
  for (const note of verifiedNotes) {
    const docNo = note.noteNumber?.trim() || '';
    const normNo = normalizeInvoiceNumber(docNo);
    const recType = note.noteType === 'Credit Note' ? 'credit_note' : 'debit_note';

    if (!docNo) {
      blockingErrors.push({
        recordType: recType,
        recordId: note.id,
        documentNumber: '(blank)',
        severity: 'error',
        code: 'MISSING_NOTE_NUMBER',
        message: `Verified ${note.noteType} is missing Note Number.`,
      });
      continue;
    }

    if (normNo && (noteNoCounts.get(`${note.noteType}::${normNo}`) ?? 0) > 1) {
      blockingErrors.push({
        recordType: recType,
        recordId: note.id,
        documentNumber: docNo,
        severity: 'error',
        code: 'DUPLICATE_NOTE_NUMBER',
        message: `Duplicate ${note.noteType} "${docNo}" detected in this GSTR-1 export period.`,
      });
    }

    if (!isValidIsoDate(note.noteDate)) {
      blockingErrors.push({
        recordType: recType,
        recordId: note.id,
        documentNumber: docNo,
        severity: 'error',
        code: 'INVALID_NOTE_DATE',
        message: `${note.noteType} "${docNo}" has invalid date "${note.noteDate}".`,
      });
      continue;
    }

    if (!note.items || note.items.length === 0) {
      blockingErrors.push({
        recordType: recType,
        recordId: note.id,
        documentNumber: docNo,
        severity: 'error',
        code: 'NO_LINE_ITEMS',
        message: `${note.noteType} "${docNo}" has no line items.`,
      });
      continue;
    }

    const cls = classifyCreditDebitNoteForGstr1(note, supplierStateCode, rules);
    if (cls.bucket === 'unclassified' || !cls.pos) {
      blockingErrors.push({
        recordType: recType,
        recordId: note.id,
        documentNumber: docNo,
        severity: 'error',
        code: 'NOTE_CLASSIFICATION_ERROR',
        message: cls.error || `Could not classify ${note.noteType} "${docNo}" for CDNR/CDNUR.`,
      });
      continue;
    }

    if (cls.isInterstate && note.taxTreatment === 'intra') {
      blockingErrors.push({
        recordType: recType,
        recordId: note.id,
        documentNumber: docNo,
        severity: 'error',
        code: 'POS_TAX_MISMATCH',
        message: `${note.noteType} "${docNo}": Place of Supply (${cls.pos.formatted}) is Inter-State, yet CGST+SGST is applied.`,
      });
    } else if (!cls.isInterstate && note.taxTreatment === 'inter') {
      blockingErrors.push({
        recordType: recType,
        recordId: note.id,
        documentNumber: docNo,
        severity: 'error',
        code: 'POS_TAX_MISMATCH',
        message: `${note.noteType} "${docNo}": Place of Supply (${cls.pos.formatted}) is Intra-State, yet IGST is applied.`,
      });
    }

    const rateBuckets = aggregateItemsByGstRate(note.items);
    const sumRateTaxable = rateBuckets.reduce((acc, b) => acc.plus(b.taxableValue), new Decimal(0));
    const computedNoteTaxable = d(note.computedTaxableTotal);
    if (sumRateTaxable.minus(computedNoteTaxable).abs().gt(tolerance)) {
      blockingErrors.push({
        recordType: recType,
        recordId: note.id,
        documentNumber: docNo,
        severity: 'error',
        code: 'NOTE_TAXABLE_TOTAL_MISMATCH',
        message: `${note.noteType} "${docNo}": Rate-wise taxable sum (₹${fmt2(sumRateTaxable)}) does not match computed note taxable total (₹${fmt2(computedNoteTaxable)}).`,
      });
    }

    const noteValDec = d(note.computedNoteTotal);
    const expectedNoteFromRates = rateBuckets
      .reduce(
        (acc, b) =>
          acc
            .plus(b.taxableValue)
            .plus(b.igstAmount)
            .plus(b.cgstAmount)
            .plus(b.sgstAmount)
            .plus(b.cessAmount),
        new Decimal(0)
      )
      .plus(d(note.additionalCharges))
      .minus(d(note.discountTotal))
      .plus(d(note.roundOff));
    if (expectedNoteFromRates.minus(noteValDec).abs().gt(tolerance)) {
      blockingErrors.push({
        recordType: recType,
        recordId: note.id,
        documentNumber: docNo,
        severity: 'error',
        code: 'NOTE_TOTAL_MISMATCH',
        message: `${note.noteType} "${docNo}": Note value (₹${fmt2(noteValDec)}) disagrees with rate-wise totals + adjustments (₹${fmt2(expectedNoteFromRates)}).`,
      });
    }

    const formattedDate = formatDateGstr1(note.noteDate);
    const nTypeCode: 'C' | 'D' = note.noteType === 'Credit Note' ? 'C' : 'D';
    const sign: 1 | -1 = nTypeCode === 'C' ? -1 : 1;

    if (cls.bucket === 'cdnr') {
      for (const rb of rateBuckets) {
        cdnrRows.push({
          gstin: note.receiverGstin.trim().toUpperCase(),
          receiverName: note.receiverName.trim(),
          noteNumber: docNo,
          noteDate: formattedDate,
          noteType: nTypeCode,
          placeOfSupply: cls.pos.formatted,
          reverseCharge: note.reverseCharge ? 'Y' : 'N',
          noteSupplyType: cls.noteSupplyType,
          noteValue: toNum(noteValDec),
          applicablePct: '',
          rate: rb.rateNum,
          taxableValue: toNum(rb.taxableValue),
          cessAmount: toNum(rb.cessAmount),
        });
      }
    } else {
      for (const rb of rateBuckets) {
        cdnurRows.push({
          urType: cls.urType || 'B2CL',
          noteNumber: docNo,
          noteDate: formattedDate,
          noteType: nTypeCode,
          placeOfSupply: cls.pos.formatted,
          noteValue: toNum(noteValDec),
          applicablePct: '',
          rate: rb.rateNum,
          taxableValue: toNum(rb.taxableValue),
          cessAmount: toNum(rb.cessAmount),
        });
      }
    }

    if (nTypeCode === 'C') issuedCreditNoteNumbers.push(docNo);
    else issuedDebitNoteNumbers.push(docNo);

    accumulateHsn(note.items, sign, docNo, recType, note.id);

    totalTaxable = totalTaxable.plus(sumRateTaxable.times(sign));
    totalInvoiceVal = totalInvoiceVal.plus(noteValDec.times(sign));
    totalIgst = totalIgst.plus(d(note.computedIgstTotal).times(sign));
    totalCgst = totalCgst.plus(d(note.computedCgstTotal).times(sign));
    totalSgst = totalSgst.plus(d(note.computedSgstTotal).times(sign));
    totalCess = totalCess.plus(d(note.computedCessTotal).times(sign));
  }

  const b2csRows: B2csRow[] = Array.from(b2csMap.values())
    .sort((a, b) => a.placeOfSupply.localeCompare(b.placeOfSupply) || a.rate - b.rate)
    .map((g) => ({
      type: g.type,
      placeOfSupply: g.placeOfSupply,
      applicablePct: g.applicablePct,
      rate: g.rate,
      taxableValue: toNum(g.taxableValue),
      cessAmount: toNum(g.cessAmount),
      ecommerceGstin: g.ecommerceGstin,
    }));

  const hsnRows: HsnRow[] = Array.from(hsnMap.values())
    .sort((a, b) => a.hsn.localeCompare(b.hsn) || a.rate - b.rate)
    .map((h) => ({
      hsn: h.hsn,
      description: h.description,
      uqc: h.uqc,
      totalQuantity: toQtyNum(h.totalQuantity),
      totalValue: toNum(h.totalValue),
      rate: h.rate,
      taxableValue: toNum(h.taxableValue),
      igst: toNum(h.igst),
      cgst: toNum(h.cgst),
      sgst: toNum(h.sgst),
      cess: toNum(h.cess),
    }));

  const docsRows: DocsRow[] = [
    ...buildDocsSeriesRows('Invoices for outward supply', issuedSalesInvoiceNumbers),
    ...buildDocsSeriesRows('Credit Note', issuedCreditNoteNumbers),
    ...buildDocsSeriesRows('Debit Note', issuedDebitNoteNumbers),
  ];

  const summary: Gstr1ConversionSummary = {
    totalSourceInvoices: salesInvoices.length,
    totalSourceNotes: creditDebitNotes.length,
    includedInvoices: verifiedInvoices.length,
    excludedInvoices,
    includedNotes: verifiedNotes.length,
    excludedNotes,
    sheetRowCounts: {
      b2b: b2bRows.length,
      b2cl: b2clRows.length,
      b2cs: b2csRows.length,
      cdnr: cdnrRows.length,
      cdnur: cdnurRows.length,
      hsn: hsnRows.length,
      docs: docsRows.length,
    },
    totalTaxableValue: fmt2(totalTaxable),
    totalInvoiceValue: fmt2(totalInvoiceVal),
    totalIgst: fmt2(totalIgst),
    totalCgst: fmt2(totalCgst),
    totalSgst: fmt2(totalSgst),
    totalCess: fmt2(totalCess),
    blockingErrors,
    warnings,
    canExport: blockingErrors.length === 0,
  };

  return {
    summary,
    b2bRows,
    b2clRows,
    b2csRows,
    cdnrRows,
    cdnurRows,
    hsnRows,
    docsRows,
  };
}

function findColumnIndex(headers: string[], matchers: RegExp[]): number {
  const normed = headers.map(normHeader);
  for (const rx of matchers) {
    const idx = normed.findIndex((h) => rx.test(h));
    if (idx !== -1) return idx + 1; // 1-based OOXML column index
  }
  return -1;
}

const RECEIVER_NAME_MATCHERS: RegExp[] = [
  /receiver(?:s|\s+s)?\s+name/i,
  /recipient(?:s|\s+s)?\s+name/i,
  /name\s+of\s+recipient/i,
];

/**
 * Populates the actual active official GSTR-1 Excel template workbook (.xlsx)
 * via surgical OOXML ZIP/XML patching:
 * - Preserves all 21 worksheets, original styles, merged cells, formulas, dropdowns,
 *   hidden Master/Help sheets, and <extLst>/<x14:dataValidations>.
 * - Clears all Row 5+ sample rows on EVERY supported sheet (including sheets with 0 rows).
 */
export async function populateGstr1TemplateWorkbook(params: {
  templateBuffer: Buffer;
  template: Gstr1TemplateRecord;
  prepared: Gstr1PreparedData;
}): Promise<Buffer> {
  const { templateBuffer, template, prepared } = params;

  const getSheetMeta = (key: 'b2b' | 'b2cl' | 'b2cs' | 'cdnr' | 'cdnur' | 'hsn' | 'docs') =>
    template.validatedSheets.find((s) => s.logicalKey === key);

  const patches: OoxmlSheetPatch[] = [];

  // 1. b2b,sez,de (always patched so sample rows are cleared even if 0 rows)
  const b2bMeta = getSheetMeta('b2b');
  if (b2bMeta) {
    const h = b2bMeta.headers;
    const cGstin = findColumnIndex(h, [/gstin.*recipient/i, /^gstin/i]);
    const cName = findColumnIndex(h, RECEIVER_NAME_MATCHERS);
    const cInvNo = findColumnIndex(h, [/invoice\s*number/i, /invoice\s*no/i]);
    const cInvDate = findColumnIndex(h, [/invoice\s*date/i]);
    const cInvVal = findColumnIndex(h, [/invoice\s*value/i]);
    const cPos = findColumnIndex(h, [/place\s*of\s*supply/i]);
    const cRc = findColumnIndex(h, [/reverse\s*charge/i]);
    const cAppPct = findColumnIndex(h, [/applicable.*tax\s*rate/i]);
    const cInvType = findColumnIndex(h, [/invoice\s*type/i]);
    const cEcom = findColumnIndex(h, [/e\s*commerce\s*gstin/i]);
    const cRate = findColumnIndex(h, [/^rate(?:\s*%)?$/i, /^tax\s*rate(?:\s*%)?$/i]);
    const cTaxable = findColumnIndex(h, [/taxable\s*value/i]);
    const cCess = findColumnIndex(h, [/\bcess\b/i]);

    patches.push({
      sheetName: b2bMeta.sheetName,
      headerRow: b2bMeta.headerRow,
      rows: prepared.b2bRows.map((r) => [
        [cGstin, r.gstin],
        [cName, r.receiverName],
        [cInvNo, r.invoiceNumber],
        [cInvDate, r.invoiceDate],
        [cInvVal, r.invoiceValue],
        [cPos, r.placeOfSupply],
        [cRc, r.reverseCharge],
        [cAppPct, r.applicablePct],
        [cInvType, r.invoiceType],
        [cEcom, r.ecommerceGstin],
        [cRate, r.rate],
        [cTaxable, r.taxableValue],
        [cCess, r.cessAmount],
      ]),
    });
  }

  // 2. b2cl
  const b2clMeta = getSheetMeta('b2cl');
  if (b2clMeta) {
    const h = b2clMeta.headers;
    const cInvNo = findColumnIndex(h, [/invoice\s*number/i, /invoice\s*no/i]);
    const cInvDate = findColumnIndex(h, [/invoice\s*date/i]);
    const cInvVal = findColumnIndex(h, [/invoice\s*value/i]);
    const cPos = findColumnIndex(h, [/place\s*of\s*supply/i]);
    const cAppPct = findColumnIndex(h, [/applicable.*tax\s*rate/i]);
    const cRate = findColumnIndex(h, [/^rate(?:\s*%)?$/i, /^tax\s*rate(?:\s*%)?$/i]);
    const cTaxable = findColumnIndex(h, [/taxable\s*value/i]);
    const cCess = findColumnIndex(h, [/\bcess\b/i]);
    const cEcom = findColumnIndex(h, [/e\s*commerce\s*gstin/i]);

    patches.push({
      sheetName: b2clMeta.sheetName,
      headerRow: b2clMeta.headerRow,
      rows: prepared.b2clRows.map((r) => [
        [cInvNo, r.invoiceNumber],
        [cInvDate, r.invoiceDate],
        [cInvVal, r.invoiceValue],
        [cPos, r.placeOfSupply],
        [cAppPct, r.applicablePct],
        [cRate, r.rate],
        [cTaxable, r.taxableValue],
        [cCess, r.cessAmount],
        [cEcom, r.ecommerceGstin],
      ]),
    });
  }

  // 3. b2cs
  const b2csMeta = getSheetMeta('b2cs');
  if (b2csMeta) {
    const h = b2csMeta.headers;
    const cType = findColumnIndex(h, [/^type$/i]);
    const cPos = findColumnIndex(h, [/place\s*of\s*supply/i]);
    const cAppPct = findColumnIndex(h, [/applicable.*tax\s*rate/i]);
    const cRate = findColumnIndex(h, [/^rate(?:\s*%)?$/i, /^tax\s*rate(?:\s*%)?$/i]);
    const cTaxable = findColumnIndex(h, [/taxable\s*value/i]);
    const cCess = findColumnIndex(h, [/\bcess\b/i]);
    const cEcom = findColumnIndex(h, [/e\s*commerce\s*gstin/i]);

    patches.push({
      sheetName: b2csMeta.sheetName,
      headerRow: b2csMeta.headerRow,
      rows: prepared.b2csRows.map((r) => [
        [cType, r.type],
        [cPos, r.placeOfSupply],
        [cAppPct, r.applicablePct],
        [cRate, r.rate],
        [cTaxable, r.taxableValue],
        [cCess, r.cessAmount],
        [cEcom, r.ecommerceGstin],
      ]),
    });
  }

  // 4. cdnr
  const cdnrMeta = getSheetMeta('cdnr');
  if (cdnrMeta) {
    const h = cdnrMeta.headers;
    const cGstin = findColumnIndex(h, [/gstin.*recipient/i, /^gstin/i]);
    const cName = findColumnIndex(h, RECEIVER_NAME_MATCHERS);
    const cNoteNo = findColumnIndex(h, [
      /note.*number/i,
      /document\/?note\s*number/i,
      /note\/?voucher\s*number/i,
    ]);
    const cNoteDate = findColumnIndex(h, [/note.*date/i, /document\/?note\s*date/i]);
    const cNoteType = findColumnIndex(h, [/note\s*type/i, /document\s*type/i]);
    const cPos = findColumnIndex(h, [/place\s*of\s*supply/i]);
    const cRc = findColumnIndex(h, [/reverse\s*charge/i]);
    const cSupplyType = findColumnIndex(h, [/note\s*supply\s*type/i]);
    const cNoteVal = findColumnIndex(h, [/note.*value/i]);
    const cAppPct = findColumnIndex(h, [/applicable.*tax\s*rate/i]);
    const cRate = findColumnIndex(h, [/^rate(?:\s*%)?$/i, /^tax\s*rate(?:\s*%)?$/i]);
    const cTaxable = findColumnIndex(h, [/taxable\s*value/i]);
    const cCess = findColumnIndex(h, [/\bcess\b/i]);

    patches.push({
      sheetName: cdnrMeta.sheetName,
      headerRow: cdnrMeta.headerRow,
      rows: prepared.cdnrRows.map((r) => [
        [cGstin, r.gstin],
        [cName, r.receiverName],
        [cNoteNo, r.noteNumber],
        [cNoteDate, r.noteDate],
        [cNoteType, r.noteType],
        [cPos, r.placeOfSupply],
        [cRc, r.reverseCharge],
        [cSupplyType, r.noteSupplyType],
        [cNoteVal, r.noteValue],
        [cAppPct, r.applicablePct],
        [cRate, r.rate],
        [cTaxable, r.taxableValue],
        [cCess, r.cessAmount],
      ]),
    });
  }

  // 5. cdnur
  const cdnurMeta = getSheetMeta('cdnur');
  if (cdnurMeta) {
    const h = cdnurMeta.headers;
    const cUrType = findColumnIndex(h, [/ur\s*type/i]);
    const cNoteNo = findColumnIndex(h, [
      /note.*number/i,
      /document\/?note\s*number/i,
      /note\/?voucher\s*number/i,
    ]);
    const cNoteDate = findColumnIndex(h, [/note.*date/i, /document\/?note\s*date/i]);
    const cNoteType = findColumnIndex(h, [/note\s*type/i, /document\s*type/i]);
    const cPos = findColumnIndex(h, [/place\s*of\s*supply/i]);
    const cNoteVal = findColumnIndex(h, [/note.*value/i]);
    const cAppPct = findColumnIndex(h, [/applicable.*tax\s*rate/i]);
    const cRate = findColumnIndex(h, [/^rate(?:\s*%)?$/i, /^tax\s*rate(?:\s*%)?$/i]);
    const cTaxable = findColumnIndex(h, [/taxable\s*value/i]);
    const cCess = findColumnIndex(h, [/\bcess\b/i]);

    patches.push({
      sheetName: cdnurMeta.sheetName,
      headerRow: cdnurMeta.headerRow,
      rows: prepared.cdnurRows.map((r) => [
        [cUrType, r.urType],
        [cNoteNo, r.noteNumber],
        [cNoteDate, r.noteDate],
        [cNoteType, r.noteType],
        [cPos, r.placeOfSupply],
        [cNoteVal, r.noteValue],
        [cAppPct, r.applicablePct],
        [cRate, r.rate],
        [cTaxable, r.taxableValue],
        [cCess, r.cessAmount],
      ]),
    });
  }

  // 6. hsn (single official "hsn" worksheet)
  const hsnMeta = getSheetMeta('hsn');
  if (hsnMeta) {
    const h = hsnMeta.headers;
    const cHsn = findColumnIndex(h, [/^hsn$/i, /^hsn\s*code$/i, /hsn.*sac/i]);
    const cDesc = findColumnIndex(h, [/description/i]);
    const cUqc = findColumnIndex(h, [/^uqc$/i, /\buqc\b/i]);
    const cQty = findColumnIndex(h, [/total\s*quantity/i]);
    const cTotalVal = findColumnIndex(h, [/total\s*value/i]);
    const cRate = findColumnIndex(h, [/^rate(?:\s*%)?$/i, /^tax\s*rate(?:\s*%)?$/i]);
    const cTaxable = findColumnIndex(h, [/taxable\s*value/i]);
    const cIgst = findColumnIndex(h, [/integrated\s*tax/i]);
    const cCgst = findColumnIndex(h, [/central\s*tax/i]);
    const cSgst = findColumnIndex(h, [/state.*ut\s*tax/i, /state\s*tax/i]);
    const cCess = findColumnIndex(h, [/\bcess\b/i]);

    patches.push({
      sheetName: hsnMeta.sheetName,
      headerRow: hsnMeta.headerRow,
      rows: prepared.hsnRows.map((r) => [
        [cHsn, r.hsn],
        [cDesc, r.description],
        [cUqc, r.uqc],
        [cQty, r.totalQuantity],
        [cTotalVal, r.totalValue],
        [cRate, r.rate],
        [cTaxable, r.taxableValue],
        [cIgst, r.igst],
        [cCgst, r.cgst],
        [cSgst, r.sgst],
        [cCess, r.cess],
      ]),
    });
  }

  // 7. docs
  const docsMeta = getSheetMeta('docs');
  if (docsMeta) {
    const h = docsMeta.headers;
    const cNature = findColumnIndex(h, [/nature\s*of\s*document/i]);
    const cFrom = findColumnIndex(h, [/sr\.?\s*no\.?\s*from/i]);
    const cTo = findColumnIndex(h, [/sr\.?\s*no\.?\s*to/i]);
    const cTotal = findColumnIndex(h, [/total\s*number/i]);
    const cCancelled = findColumnIndex(h, [/cancelled/i]);

    patches.push({
      sheetName: docsMeta.sheetName,
      headerRow: docsMeta.headerRow,
      rows: prepared.docsRows.map((r) => [
        [cNature, r.natureOfDocument],
        [cFrom, r.srNoFrom],
        [cTo, r.srNoTo],
        [cTotal, r.totalNumber],
        [cCancelled, r.cancelled],
      ]),
    });
  }

  if (patches.length !== 7) {
    throw new Error(
      `Active GSTR-1 template metadata is incomplete (expected 7 supported worksheets, found ${patches.length}). Ask Master Admin to re-upload and activate the official template.`
    );
  }

  return patchGstr1TemplateWorkbookOoxml({
    templateBuffer,
    patches,
  });
}

export async function generateAndSaveGstr1Excel(params: {
  client: ClientRecord;
  financialYear: string;
  returnPeriod: string;
  salesInvoices: ExtractedInvoice[];
  creditDebitNotes: CreditDebitNoteRecord[];
  activeTemplate: Gstr1TemplateRecord;
  rules?: Gstr1ClassificationRules;
  roundOffTolerance?: number;
}): Promise<{
  exportId: string;
  filename: string;
  storedFilePath: string;
  prepared: Gstr1PreparedData;
}> {
  const prepared = previewAndValidateGstr1({
    client: params.client,
    salesInvoices: params.salesInvoices,
    creditDebitNotes: params.creditDebitNotes,
    activeTemplate: params.activeTemplate,
    rules: params.rules,
    roundOffTolerance: params.roundOffTolerance,
  });

  if (!prepared.summary.canExport) {
    const firstMsg = prepared.summary.blockingErrors[0]?.message || 'Pre-export validation failed.';
    throw new Error(firstMsg);
  }

  const templateBuffer = await readGstr1TemplateFile(
    params.activeTemplate.storedFilePath,
    `"${params.activeTemplate.filename}" ${params.activeTemplate.version}`
  );
  const outputBuffer = await populateGstr1TemplateWorkbook({
    templateBuffer,
    template: params.activeTemplate,
    prepared,
  });

  const exportId = crypto.randomUUID();
  const safeClient = params.client.name.replace(/[^a-zA-Z0-9]+/g, '_').replace(/^_|_$/g, '').slice(0, 32) || 'Client';
  const safePeriod = params.returnPeriod.replace(/[^a-zA-Z0-9-]+/g, '_');
  const safeFy = params.financialYear.replace(/[^a-zA-Z0-9-]+/g, '_');
  const stamp = new Date().toISOString().replace(/[:.]/g, '-').slice(0, 19);
  const filename = `GSTR1_${safeClient}_${safeFy}_${safePeriod}_${stamp}.xlsx`;
  const storedFilename = `${exportId}_${filename}`;

  const clientExportDir = resolveSafeStoragePath(EXPORTS_DIR, params.client.id);
  await fs.mkdir(clientExportDir, { recursive: true });
  const fullPath = resolveSafeStoragePath(clientExportDir, storedFilename);
  await fs.writeFile(fullPath, outputBuffer);

  return {
    exportId,
    filename,
    storedFilePath: path.relative(EXPORTS_DIR, fullPath),
    prepared,
  };
}
