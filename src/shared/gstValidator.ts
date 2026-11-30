import Decimal from 'decimal.js';
import type {
  ExtractedInvoice,
  InvoiceLineItem,
  OriginalExtractedSnapshot,
  ReviewStatus,
  TaxTotalsSnapshot,
  TaxTreatment,
  ValidationIssue,
} from './types.ts';

export const TAX_DISCREPANCY_ISSUE_CODES = new Set([
  'TAXABLE_TOTAL_MISMATCH',
  'CGST_TOTAL_MISMATCH',
  'SGST_TOTAL_MISMATCH',
  'IGST_TOTAL_MISMATCH',
  'INVOICE_TOTAL_MISMATCH',
]);

export function hasTaxDiscrepancyIssue(issues: ValidationIssue[]): boolean {
  return issues.some((i) => TAX_DISCREPANCY_ISSUE_CODES.has(i.code));
}

export function captureOriginalExtractedSnapshot(
  invoice: ExtractedInvoice
): OriginalExtractedSnapshot {
  if (invoice.originalExtractedSnapshot) {
    return invoice.originalExtractedSnapshot;
  }
  return {
    capturedAt: invoice.createdAt || new Date().toISOString(),
    invoiceNumber: invoice.invoiceNumber,
    invoiceDate: invoice.invoiceDate,
    supplierName: invoice.supplierName,
    supplierGstin: invoice.supplierGstin,
    receiverName: invoice.receiverName,
    receiverGstin: invoice.receiverGstin,
    taxTreatment: invoice.taxTreatment,
    additionalCharges: invoice.additionalCharges,
    discountTotal: invoice.discountTotal,
    roundOff: invoice.roundOff,
    aiTaxableTotal: invoice.aiTaxableTotal,
    aiCgstTotal: invoice.aiCgstTotal,
    aiSgstTotal: invoice.aiSgstTotal,
    aiIgstTotal: invoice.aiIgstTotal,
    aiCessTotal: invoice.aiCessTotal,
    aiInvoiceTotal: invoice.aiInvoiceTotal,
    items: invoice.items.map((it) => ({ ...it })),
  };
}

export function buildPrintedTotalsSnapshot(invoice: ExtractedInvoice): TaxTotalsSnapshot {
  const src = invoice.originalExtractedSnapshot;
  return {
    taxable: fmt2(d(src ? src.aiTaxableTotal : invoice.aiTaxableTotal)),
    cgst: fmt2(d(src ? src.aiCgstTotal : invoice.aiCgstTotal)),
    sgst: fmt2(d(src ? src.aiSgstTotal : invoice.aiSgstTotal)),
    igst: fmt2(d(src ? src.aiIgstTotal : invoice.aiIgstTotal)),
    cess: fmt2(d(src ? src.aiCessTotal : invoice.aiCessTotal)),
    invoiceTotal: fmt2(d(src ? src.aiInvoiceTotal : invoice.aiInvoiceTotal)),
  };
}

export function buildComputedTotalsSnapshot(invoice: ExtractedInvoice): TaxTotalsSnapshot {
  return {
    taxable: fmt2(d(invoice.computedTaxableTotal)),
    cgst: fmt2(d(invoice.computedCgstTotal)),
    sgst: fmt2(d(invoice.computedSgstTotal)),
    igst: fmt2(d(invoice.computedIgstTotal)),
    cess: fmt2(d(invoice.computedCessTotal)),
    invoiceTotal: fmt2(d(invoice.computedInvoiceTotal)),
  };
}

Decimal.set({ precision: 20, rounding: Decimal.ROUND_HALF_UP });

const GSTIN_REGEX = /^[0-9]{2}[A-Z]{5}[0-9]{4}[A-Z]{1}[1-9A-Z]{1}[A-Z0-9]{1}[0-9A-Z]{1}$/;
const GSTIN_CHARSET = '0123456789ABCDEFGHIJKLMNOPQRSTUVWXYZ';

const VALID_STATE_CODES = new Set([
  '01', '02', '03', '04', '05', '06', '07', '08', '09', '10',
  '11', '12', '13', '14', '15', '16', '17', '18', '19', '20',
  '21', '22', '23', '24', '25', '26', '27', '28', '29', '30',
  '31', '32', '33', '34', '35', '36', '37', '38', '97', '99',
]);

export function d(value: Decimal | string | number | null | undefined): Decimal {
  if (value === null || value === undefined || value === '') return new Decimal(0);
  if (Decimal.isDecimal(value)) return value;
  const cleaned = String(value).replace(/[,\s₹$]/g, '').trim();
  if (!cleaned || isNaN(Number(cleaned))) return new Decimal(0);
  return new Decimal(cleaned);
}

export function fmt2(val: Decimal | string | number): string {
  return d(val).toDecimalPlaces(2, Decimal.ROUND_HALF_UP).toFixed(2);
}

export function verifyGstinChecksum(gstin: string): boolean {
  const clean = gstin.trim().toUpperCase();
  if (clean.length !== 15) return false;
  let sum = 0;
  for (let i = 0; i < 14; i++) {
    const codePoint = GSTIN_CHARSET.indexOf(clean[i]);
    if (codePoint === -1) return false;
    const factor = i % 2 === 0 ? 1 : 2;
    const product = codePoint * factor;
    const quotient = Math.floor(product / 36);
    const remainder = product % 36;
    sum += quotient + remainder;
  }
  const checkCodePoint = (36 - (sum % 36)) % 36;
  return GSTIN_CHARSET[checkCodePoint] === clean[14];
}

export function validateGstin(gstin: string | undefined | null): {
  validFormat: boolean;
  validChecksum: boolean;
  stateCode: string;
  normalized: string;
} {
  const normalized = (gstin || '').trim().toUpperCase().replace(/\s+/g, '');
  if (!normalized) {
    return { validFormat: false, validChecksum: false, stateCode: '', normalized: '' };
  }
  const stateCode = normalized.slice(0, 2);
  const validFormat = GSTIN_REGEX.test(normalized) && VALID_STATE_CODES.has(stateCode);
  const validChecksum = validFormat ? verifyGstinChecksum(normalized) : false;
  return { validFormat, validChecksum, stateCode, normalized };
}

export function normalizeInvoiceNumber(invNo: string | undefined | null): string {
  return (invNo || '')
    .trim()
    .toUpperCase()
    .replace(/^(INV\.?\s*NO\.?:?|BILL\s*NO\.?:?|INV\s+)/i, '')
    .replace(/[^A-Z0-9]/g, '');
}

const MONTHS: Record<string, string> = {
  JAN: '01', FEB: '02', MAR: '03', APR: '04', MAY: '05', JUN: '06',
  JUL: '07', AUG: '08', SEP: '09', SEPT: '09', OCT: '10', NOV: '11', DEC: '12',
};

export function normalizeDate(raw: string | undefined | null): string {
  const val = (raw || '').trim();
  if (!val) return '';

  // YYYY-MM-DD
  const isoMatch = val.match(/^(\d{4})[-/.](\d{1,2})[-/.](\d{1,2})$/);
  if (isoMatch) {
    const [, y, m, day] = isoMatch;
    return `${y}-${m.padStart(2, '0')}-${day.padStart(2, '0')}`;
  }

  // DD-MM-YYYY or DD/MM/YYYY or DD.MM.YYYY
  const dmyMatch = val.match(/^(\d{1,2})[-/.](\d{1,2})[-/.](\d{2,4})$/);
  if (dmyMatch) {
    let [, day, m, y] = dmyMatch;
    if (y.length === 2) y = `20${y}`;
    return `${y}-${m.padStart(2, '0')}-${day.padStart(2, '0')}`;
  }

  // DD-MMM-YYYY e.g. 29-OCT-2026 or 30 OCT 2026
  const dMonYMatch = val.match(/^(\d{1,2})[-/\s]([A-Za-z]{3,4})[-/\s](\d{2,4})$/);
  if (dMonYMatch) {
    let [, day, mon, y] = dMonYMatch;
    const m = MONTHS[mon.toUpperCase()];
    if (m) {
      if (y.length === 2) y = `20${y}`;
      return `${y}-${m}-${day.padStart(2, '0')}`;
    }
  }

  return val;
}

export function formatDateBusy(isoDate: string): string {
  const normalized = normalizeDate(isoDate);
  const m = normalized.match(/^(\d{4})-(\d{2})-(\d{2})$/);
  if (!m) return isoDate || '';
  return `${m[3]}-${m[2]}-${m[1]}`;
}

export function isValidIsoDate(val: string): boolean {
  const m = val.match(/^(\d{4})-(\d{2})-(\d{2})$/);
  if (!m) return false;
  const year = Number(m[1]);
  const month = Number(m[2]);
  const day = Number(m[3]);
  if (month < 1 || month > 12 || day < 1 || day > 31) return false;
  const dt = new Date(Date.UTC(year, month - 1, day));
  return (
    dt.getUTCFullYear() === year &&
    dt.getUTCMonth() === month - 1 &&
    dt.getUTCDate() === day
  );
}

export function recalculateLineItem(
  item: InvoiceLineItem,
  taxTreatment: TaxTreatment
): InvoiceLineItem {
  const qty = d(item.quantity || '1');
  const rate = d(item.rate);
  const discount = d(item.discount);
  const providedTaxable = d(item.taxableValue);
  // Use provided taxableValue if present (> 0), otherwise qty * rate - discount
  const taxable = providedTaxable.gt(0)
    ? providedTaxable
    : Decimal.max(0, qty.mul(rate).minus(discount));

  const gstRate = d(item.gstRate);
  let cgstRate = d(item.cgstRate);
  let sgstRate = d(item.sgstRate);
  let igstRate = d(item.igstRate);

  if (taxTreatment === 'intra') {
    if (cgstRate.eq(0) && sgstRate.eq(0) && gstRate.gt(0)) {
      cgstRate = gstRate.div(2);
      sgstRate = gstRate.div(2);
    }
    igstRate = new Decimal(0);
  } else if (taxTreatment === 'inter') {
    if (igstRate.eq(0) && gstRate.gt(0)) {
      igstRate = gstRate;
    }
    cgstRate = new Decimal(0);
    sgstRate = new Decimal(0);
  }

  const cgstAmount = taxable.mul(cgstRate).div(100).toDecimalPlaces(2, Decimal.ROUND_HALF_UP);
  const sgstAmount = taxable.mul(sgstRate).div(100).toDecimalPlaces(2, Decimal.ROUND_HALF_UP);
  const igstAmount = taxable.mul(igstRate).div(100).toDecimalPlaces(2, Decimal.ROUND_HALF_UP);
  const cessAmount = d(item.cessAmount).toDecimalPlaces(2, Decimal.ROUND_HALF_UP);
  const lineTotal = taxable.plus(cgstAmount).plus(sgstAmount).plus(igstAmount).plus(cessAmount);

  return {
    ...item,
    quantity: (qty.eq(0) ? new Decimal(1) : qty).toString(),
    rate: fmt2(rate),
    discount: fmt2(discount),
    taxableValue: fmt2(taxable),
    gstRate: gstRate.toString(),
    cgstRate: cgstRate.toString(),
    cgstAmount: fmt2(cgstAmount),
    sgstRate: sgstRate.toString(),
    sgstAmount: fmt2(sgstAmount),
    igstRate: igstRate.toString(),
    igstAmount: fmt2(igstAmount),
    cessAmount: fmt2(cessAmount),
    lineTotal: fmt2(lineTotal),
  };
}

export function inferTaxTreatment(invoice: Partial<ExtractedInvoice>): TaxTreatment {
  const sumCgst = (invoice.items || []).reduce((acc, it) => acc.plus(d(it.cgstAmount)), new Decimal(0));
  const sumSgst = (invoice.items || []).reduce((acc, it) => acc.plus(d(it.sgstAmount)), new Decimal(0));
  const sumIgst = (invoice.items || []).reduce((acc, it) => acc.plus(d(it.igstAmount)), new Decimal(0));

  const aiCgst = d(invoice.aiCgstTotal);
  const aiSgst = d(invoice.aiSgstTotal);
  const aiIgst = d(invoice.aiIgstTotal);

  if (aiIgst.gt(0) || sumIgst.gt(0)) {
    if (aiCgst.gt(0) || aiSgst.gt(0) || sumCgst.gt(0) || sumSgst.gt(0)) {
      return 'unknown'; // Mixed CGST/SGST and IGST — ambiguous!
    }
    return 'inter';
  }
  if (aiCgst.gt(0) || aiSgst.gt(0) || sumCgst.gt(0) || sumSgst.gt(0)) {
    return 'intra';
  }

  // Fallback to GSTIN state comparison ONLY if both GSTINs are valid & unambiguous
  const sup = validateGstin(invoice.supplierGstin);
  const rec = validateGstin(invoice.receiverGstin);
  if (sup.validFormat && rec.validFormat) {
    return sup.stateCode === rec.stateCode ? 'intra' : 'inter';
  }

  return 'unknown';
}

export function recalculateAndValidateInvoice(
  rawInvoice: ExtractedInvoice,
  options?: { roundOffTolerance?: number; existingKeysInBatch?: Set<string> }
): ExtractedInvoice {
  const tolerance = new Decimal(options?.roundOffTolerance ?? 1.0);
  const issues: ValidationIssue[] = [];

  const supplierCheck = validateGstin(rawInvoice.supplierGstin);
  const receiverCheck = validateGstin(rawInvoice.receiverGstin);
  const shipToCheck = rawInvoice.shipToGstin ? validateGstin(rawInvoice.shipToGstin) : null;

  const normalizedDate = normalizeDate(rawInvoice.invoiceDate);
  const normalizedInvNo = normalizeInvoiceNumber(rawInvoice.invoiceNumber);

  // Determine tax treatment conservatively — do not silently force if ambiguous
  let taxTreatment: TaxTreatment = rawInvoice.taxTreatment || inferTaxTreatment(rawInvoice);
  if (taxTreatment === 'unknown') {
    taxTreatment = inferTaxTreatment(rawInvoice);
  }

  // Mandatory fields validation
  if (!rawInvoice.invoiceNumber?.trim()) {
    issues.push({
      code: 'MISSING_INVOICE_NO',
      severity: 'error',
      field: 'invoiceNumber',
      message: 'Invoice number is missing.',
    });
  }

  if (!normalizedDate || !isValidIsoDate(normalizedDate)) {
    issues.push({
      code: 'INVALID_INVOICE_DATE',
      severity: 'error',
      field: 'invoiceDate',
      message: `Invoice date "${rawInvoice.invoiceDate || ''}" is missing or invalid.`,
    });
  }

  if (rawInvoice.category === 'sales') {
    if (!rawInvoice.receiverName?.trim()) {
      issues.push({
        code: 'MISSING_RECEIVER_NAME',
        severity: 'error',
        field: 'receiverName',
        message: 'Receiver / Customer name is required for Sales Register.',
      });
    }
    if (!rawInvoice.receiverGstin?.trim()) {
      issues.push({
        code: 'MISSING_RECEIVER_GSTIN',
        severity: 'warning',
        field: 'receiverGstin',
        message: 'Receiver GSTIN is blank (allowed only for B2C; verify if B2B customer).',
      });
    } else if (!receiverCheck.validFormat) {
      issues.push({
        code: 'INVALID_RECEIVER_GSTIN',
        severity: 'error',
        field: 'receiverGstin',
        message: `Receiver GSTIN "${rawInvoice.receiverGstin}" fails 15-character GSTIN format validation.`,
      });
    } else if (!receiverCheck.validChecksum) {
      issues.push({
        code: 'RECEIVER_GSTIN_CHECKSUM',
        severity: 'warning',
        field: 'receiverGstin',
        message: `Receiver GSTIN "${receiverCheck.normalized}" check-digit mismatch; please verify.`,
      });
    }

    if (shipToCheck && rawInvoice.shipToGstin.trim() && !shipToCheck.validFormat) {
      issues.push({
        code: 'INVALID_SHIPTO_GSTIN',
        severity: 'error',
        field: 'shipToGstin',
        message: `Ship-to GSTIN "${rawInvoice.shipToGstin}" fails GSTIN format validation.`,
      });
    }
  } else {
    // Purchase invoice
    if (!rawInvoice.supplierName?.trim()) {
      issues.push({
        code: 'MISSING_SUPPLIER_NAME',
        severity: 'error',
        field: 'supplierName',
        message: 'Supplier name is required for Purchase Register.',
      });
    }
    if (!rawInvoice.supplierGstin?.trim()) {
      issues.push({
        code: 'MISSING_SUPPLIER_GSTIN',
        severity: 'error',
        field: 'supplierGstin',
        message: 'Supplier GSTIN is mandatory for B2B Purchase Register & IMS matching.',
      });
    } else if (!supplierCheck.validFormat) {
      issues.push({
        code: 'INVALID_SUPPLIER_GSTIN',
        severity: 'error',
        field: 'supplierGstin',
        message: `Supplier GSTIN "${rawInvoice.supplierGstin}" fails 15-character GSTIN format validation.`,
      });
    } else if (!supplierCheck.validChecksum) {
      issues.push({
        code: 'SUPPLIER_GSTIN_CHECKSUM',
        severity: 'warning',
        field: 'supplierGstin',
        message: `Supplier GSTIN "${supplierCheck.normalized}" check-digit mismatch; please verify.`,
      });
    }
  }

  // Check state-code vs tax-treatment consistency (warning, not silent override!)
  if (supplierCheck.validFormat && receiverCheck.validFormat) {
    const sameState = supplierCheck.stateCode === receiverCheck.stateCode;
    if (sameState && taxTreatment === 'inter') {
      issues.push({
        code: 'TAX_TREATMENT_MISMATCH',
        severity: 'warning',
        field: 'taxTreatment',
        message: `Supplier state (${supplierCheck.stateCode}) equals Buyer state (${receiverCheck.stateCode}), but IGST was extracted. Verify Place of Supply.`,
      });
    } else if (!sameState && taxTreatment === 'intra') {
      issues.push({
        code: 'TAX_TREATMENT_MISMATCH',
        severity: 'warning',
        field: 'taxTreatment',
        message: `Supplier state (${supplierCheck.stateCode}) differs from Buyer state (${receiverCheck.stateCode}), yet CGST+SGST was charged (e.g. immovable property / local POS). Verify GST treatment.`,
      });
    }
  }

  if (taxTreatment === 'unknown') {
    issues.push({
      code: 'AMBIGUOUS_TAX_TREATMENT',
      severity: 'error',
      field: 'taxTreatment',
      message: 'Tax treatment (Intra-state CGST+SGST vs Inter-state IGST) is ambiguous or mixed. Select explicitly.',
    });
  }

  if (!rawInvoice.items || rawInvoice.items.length === 0) {
    issues.push({
      code: 'NO_LINE_ITEMS',
      severity: 'error',
      field: 'items',
      message: 'No line items were extracted from this invoice.',
    });
  }

  // Deterministically recalculate each line item
  const recalculatedItems: InvoiceLineItem[] = (rawInvoice.items || []).map((item, idx) => {
    const updated = recalculateLineItem({ ...item, slNo: idx + 1 }, taxTreatment);

    if (!updated.description.trim()) {
      issues.push({
        code: 'MISSING_ITEM_DESC',
        severity: 'error',
        field: `items[${idx}].description`,
        message: `Item #${idx + 1}: Description is missing.`,
      });
    }
    if (!updated.hsnCode.trim()) {
      issues.push({
        code: 'MISSING_HSN',
        severity: 'warning',
        field: `items[${idx}].hsnCode`,
        message: `Item #${idx + 1} ("${updated.description}"): HSN/SAC code is missing on source document.`,
      });
    }
    if (d(updated.taxableValue).lte(0)) {
      issues.push({
        code: 'INVALID_TAXABLE_VALUE',
        severity: 'error',
        field: `items[${idx}].taxableValue`,
        message: `Item #${idx + 1}: Taxable value must be greater than 0.`,
      });
    }

    // Check if qty * rate - discount differs significantly from taxableValue when both qty & rate are supplied
    const qty = d(item.quantity);
    const rate = d(item.rate);
    const discount = d(item.discount);
    if (qty.gt(0) && rate.gt(0) && d(item.taxableValue).gt(0)) {
      const expected = qty.mul(rate).minus(discount);
      // Skip warning if foreign currency conversion is reflected cleanly in taxableValue
      const diff = expected.minus(d(item.taxableValue)).abs();
      if (diff.gt(new Decimal('1.00')) && rate.eq(d(item.taxableValue)) === false) {
        // Only warn if qty === 1 and rate != taxableValue or qty * rate != taxableValue
        if (qty.eq(1) && diff.gt(new Decimal('1.00'))) {
          issues.push({
            code: 'LINE_RATE_TAXABLE_DIFF',
            severity: 'warning',
            field: `items[${idx}].taxableValue`,
            message: `Item #${idx + 1}: Qty (${qty}) × Rate (${fmt2(rate)}) - Discount (${fmt2(discount)}) = ${fmt2(expected)}, differs from Taxable Value ${fmt2(item.taxableValue)} (check currency rate or discount).`,
          });
        }
      }
    }

    // Check extracted vs computed item GST if item-level tax was extracted
    const extCgst = d(item.cgstAmount);
    const extSgst = d(item.sgstAmount);
    const extIgst = d(item.igstAmount);
    if (extCgst.gt(0) && extCgst.minus(d(updated.cgstAmount)).abs().gt(new Decimal('0.10'))) {
      issues.push({
        code: 'ITEM_CGST_VARIANCE',
        severity: 'warning',
        field: `items[${idx}].cgstAmount`,
        message: `Item #${idx + 1}: Source CGST (${fmt2(extCgst)}) differs from computed CGST (${updated.cgstAmount}).`,
      });
    }
    if (extSgst.gt(0) && extSgst.minus(d(updated.sgstAmount)).abs().gt(new Decimal('0.10'))) {
      issues.push({
        code: 'ITEM_SGST_VARIANCE',
        severity: 'warning',
        field: `items[${idx}].sgstAmount`,
        message: `Item #${idx + 1}: Source SGST (${fmt2(extSgst)}) differs from computed SGST (${updated.sgstAmount}).`,
      });
    }
    if (extIgst.gt(0) && extIgst.minus(d(updated.igstAmount)).abs().gt(new Decimal('0.10'))) {
      issues.push({
        code: 'ITEM_IGST_VARIANCE',
        severity: 'warning',
        field: `items[${idx}].igstAmount`,
        message: `Item #${idx + 1}: Source IGST (${fmt2(extIgst)}) differs from computed IGST (${updated.igstAmount}).`,
      });
    }

    return updated;
  });

  // Sum deterministic totals
  const computedTaxable = recalculatedItems.reduce((acc, it) => acc.plus(d(it.taxableValue)), new Decimal(0));
  const computedCgst = recalculatedItems.reduce((acc, it) => acc.plus(d(it.cgstAmount)), new Decimal(0));
  const computedSgst = recalculatedItems.reduce((acc, it) => acc.plus(d(it.sgstAmount)), new Decimal(0));
  const computedIgst = recalculatedItems.reduce((acc, it) => acc.plus(d(it.igstAmount)), new Decimal(0));
  const computedCess = recalculatedItems.reduce((acc, it) => acc.plus(d(it.cessAmount)), new Decimal(0));
  const additionalCharges = d(rawInvoice.additionalCharges);
  const discountTotal = d(rawInvoice.discountTotal);
  const roundOff = d(rawInvoice.roundOff);

  const computedGross = computedTaxable
    .plus(computedCgst)
    .plus(computedSgst)
    .plus(computedIgst)
    .plus(computedCess)
    .plus(additionalCharges)
    .minus(discountTotal)
    .plus(roundOff);

  // Compare deterministic totals against original AI/document-printed totals.
  // Original extracted totals are never overwritten; explicit reviewer resolutions are audited separately.
  const aiTaxable = d(rawInvoice.aiTaxableTotal);
  const aiCgst = d(rawInvoice.aiCgstTotal);
  const aiSgst = d(rawInvoice.aiSgstTotal);
  const aiIgst = d(rawInvoice.aiIgstTotal);
  const aiInvoiceTotal = d(rawInvoice.aiInvoiceTotal);

  const resolution = rawInvoice.taxDiscrepancyResolution;
  const isOnHold = resolution?.action === 'keep_on_hold';
  const resolutionTotalsMatchCurrent = Boolean(
    resolution?.approvedTotals &&
      resolution.approvedTotals.taxable === fmt2(computedTaxable) &&
      resolution.approvedTotals.cgst === fmt2(computedCgst) &&
      resolution.approvedTotals.sgst === fmt2(computedSgst) &&
      resolution.approvedTotals.igst === fmt2(computedIgst) &&
      resolution.approvedTotals.cess === fmt2(computedCess) &&
      resolution.approvedTotals.invoiceTotal === fmt2(computedGross)
  );
  const acceptComputedTaxValid = Boolean(
    resolution?.action === 'accept_computed_tax' &&
      resolution.reason &&
      resolution.reason.trim().length > 0 &&
      resolutionTotalsMatchCurrent
  );
  const correctedValuesValid = Boolean(
    resolution?.action === 'correct_invoice_values' && resolutionTotalsMatchCurrent
  );
  const acceptReasonLabel = resolution?.reason?.trim() || '';

  if (aiTaxable.gt(0) && aiTaxable.minus(computedTaxable).abs().gt(new Decimal('0.50'))) {
    if (correctedValuesValid) {
      issues.push({
        code: 'TAXABLE_TOTAL_MISMATCH',
        severity: 'warning',
        field: 'computedTaxableTotal',
        message: `Reviewer corrected invoice values: approved taxable (${fmt2(computedTaxable)}) differs from original printed taxable (${fmt2(aiTaxable)}).`,
      });
    } else {
      issues.push({
        code: 'TAXABLE_TOTAL_MISMATCH',
        severity: 'error',
        field: 'computedTaxableTotal',
        message: `Sum of item taxable values (${fmt2(computedTaxable)}) does not match printed invoice taxable total (${fmt2(aiTaxable)}).`,
      });
    }
  }

  if (aiCgst.gt(0) && aiCgst.minus(computedCgst).abs().gt(new Decimal('0.50'))) {
    if (acceptComputedTaxValid) {
      issues.push({
        code: 'CGST_TOTAL_MISMATCH',
        severity: 'warning',
        field: 'computedCgstTotal',
        message: `Accepted computed CGST (${fmt2(computedCgst)}) over printed CGST (${fmt2(aiCgst)}) — Reason: ${acceptReasonLabel}`,
      });
    } else if (correctedValuesValid) {
      issues.push({
        code: 'CGST_TOTAL_MISMATCH',
        severity: 'warning',
        field: 'computedCgstTotal',
        message: `Reviewer corrected invoice values: approved CGST (${fmt2(computedCgst)}) differs from original printed CGST (${fmt2(aiCgst)}).`,
      });
    } else {
      issues.push({
        code: 'CGST_TOTAL_MISMATCH',
        severity: 'error',
        field: 'computedCgstTotal',
        message: `Computed CGST (${fmt2(computedCgst)}) does not match printed CGST (${fmt2(aiCgst)}).`,
      });
    }
  }

  if (aiSgst.gt(0) && aiSgst.minus(computedSgst).abs().gt(new Decimal('0.50'))) {
    if (acceptComputedTaxValid) {
      issues.push({
        code: 'SGST_TOTAL_MISMATCH',
        severity: 'warning',
        field: 'computedSgstTotal',
        message: `Accepted computed SGST (${fmt2(computedSgst)}) over printed SGST (${fmt2(aiSgst)}) — Reason: ${acceptReasonLabel}`,
      });
    } else if (correctedValuesValid) {
      issues.push({
        code: 'SGST_TOTAL_MISMATCH',
        severity: 'warning',
        field: 'computedSgstTotal',
        message: `Reviewer corrected invoice values: approved SGST (${fmt2(computedSgst)}) differs from original printed SGST (${fmt2(aiSgst)}).`,
      });
    } else {
      issues.push({
        code: 'SGST_TOTAL_MISMATCH',
        severity: 'error',
        field: 'computedSgstTotal',
        message: `Computed SGST (${fmt2(computedSgst)}) does not match printed SGST (${fmt2(aiSgst)}).`,
      });
    }
  }

  if (aiIgst.gt(0) && aiIgst.minus(computedIgst).abs().gt(new Decimal('0.50'))) {
    if (acceptComputedTaxValid) {
      issues.push({
        code: 'IGST_TOTAL_MISMATCH',
        severity: 'warning',
        field: 'computedIgstTotal',
        message: `Accepted computed IGST (${fmt2(computedIgst)}) over printed IGST (${fmt2(aiIgst)}) — Reason: ${acceptReasonLabel}`,
      });
    } else if (correctedValuesValid) {
      issues.push({
        code: 'IGST_TOTAL_MISMATCH',
        severity: 'warning',
        field: 'computedIgstTotal',
        message: `Reviewer corrected invoice values: approved IGST (${fmt2(computedIgst)}) differs from original printed IGST (${fmt2(aiIgst)}).`,
      });
    } else {
      issues.push({
        code: 'IGST_TOTAL_MISMATCH',
        severity: 'error',
        field: 'computedIgstTotal',
        message: `Computed IGST (${fmt2(computedIgst)}) does not match printed IGST (${fmt2(aiIgst)}).`,
      });
    }
  }

  // Invoice total discrepancy check (allowing round-off within tolerance if roundOff wasn't explicitly separated)
  const totalWithoutRoundOff = computedGross.minus(roundOff);
  if (aiInvoiceTotal.gt(0)) {
    const diffWithRoundOff = aiInvoiceTotal.minus(computedGross).abs();
    const diffWithoutRoundOff = aiInvoiceTotal.minus(totalWithoutRoundOff).abs();
    if (diffWithRoundOff.gt(tolerance)) {
      if (acceptComputedTaxValid) {
        issues.push({
          code: 'INVOICE_TOTAL_MISMATCH',
          severity: 'warning',
          field: 'computedInvoiceTotal',
          message: `Accepted computed invoice total (${fmt2(computedGross)}) vs printed payable (${fmt2(aiInvoiceTotal)}) — Reason: ${acceptReasonLabel}`,
        });
      } else if (correctedValuesValid) {
        issues.push({
          code: 'INVOICE_TOTAL_MISMATCH',
          severity: 'warning',
          field: 'computedInvoiceTotal',
          message: `Reviewer corrected invoice values: approved invoice total (${fmt2(computedGross)}) differs from original printed payable (${fmt2(aiInvoiceTotal)}).`,
        });
      } else {
        issues.push({
          code: 'INVOICE_TOTAL_MISMATCH',
          severity: 'error',
          field: 'computedInvoiceTotal',
          message: `Computed invoice total (${fmt2(computedGross)}) differs from printed invoice payable total (${fmt2(aiInvoiceTotal)}) by ₹${fmt2(diffWithRoundOff)}.`,
        });
      }
    } else if (diffWithoutRoundOff.gt(new Decimal('0.01')) && roundOff.eq(0)) {
      // Small rounding difference within ₹1.00 tolerance (e.g. 8241.12 vs 8241)
      issues.push({
        code: 'ROUNDING_DIFFERENCE',
        severity: 'warning',
        field: 'roundOff',
        message: `Rounding difference of ₹${fmt2(aiInvoiceTotal.minus(totalWithoutRoundOff))} between exact total (${fmt2(totalWithoutRoundOff)}) and payable (${fmt2(aiInvoiceTotal)}).`,
      });
    }
  }

  if (isOnHold) {
    issues.push({
      code: 'INVOICE_ON_HOLD',
      severity: 'error',
      field: 'taxDiscrepancyResolution',
      message: `Invoice kept On Hold${acceptReasonLabel ? `: ${acceptReasonLabel}` : '.'} Verification and BUSY export are blocked until resolved.`,
    });
  }

  // Duplicate key check if passed
  const partyGstinKey = rawInvoice.category === 'sales'
    ? receiverCheck.normalized || rawInvoice.receiverName.trim().toUpperCase()
    : supplierCheck.normalized;
  const dupKey = `${partyGstinKey}::${normalizedInvNo}`;
  if (normalizedInvNo && options?.existingKeysInBatch?.has(dupKey)) {
    issues.push({
      code: 'DUPLICATE_INVOICE',
      severity: 'error',
      field: 'invoiceNumber',
      message: `Duplicate invoice detected for ${partyGstinKey} and Invoice No "${rawInvoice.invoiceNumber}".`,
    });
  }

  const hasErrors = issues.some((i) => i.severity === 'error');
  let reviewStatus: ReviewStatus;
  if (isOnHold) {
    reviewStatus = 'On Hold';
  } else if (hasErrors) {
    reviewStatus = 'Error';
  } else if (rawInvoice.humanVerified && issues.length === 0) {
    reviewStatus = 'Verified';
  } else if (rawInvoice.humanVerified) {
    // Human explicitly verified despite non-critical warnings (e.g., missing HSN on scanned bill or accepted computed tax)
    reviewStatus = 'Verified';
  } else {
    reviewStatus = 'Needs Review';
  }

  return {
    ...rawInvoice,
    supplierGstin: supplierCheck.normalized || rawInvoice.supplierGstin.trim().toUpperCase(),
    receiverGstin: receiverCheck.normalized || rawInvoice.receiverGstin.trim().toUpperCase(),
    shipToGstin: shipToCheck ? shipToCheck.normalized : rawInvoice.shipToGstin.trim().toUpperCase(),
    invoiceDate: normalizedDate,
    normalizedInvoiceNo: normalizedInvNo,
    taxTreatment,
    additionalCharges: fmt2(additionalCharges),
    discountTotal: fmt2(discountTotal),
    roundOff: fmt2(roundOff),
    computedTaxableTotal: fmt2(computedTaxable),
    computedCgstTotal: fmt2(computedCgst),
    computedSgstTotal: fmt2(computedSgst),
    computedIgstTotal: fmt2(computedIgst),
    computedCessTotal: fmt2(computedCess),
    computedInvoiceTotal: fmt2(computedGross),
    items: recalculatedItems,
    validationIssues: issues,
    reviewStatus,
    humanVerified: isOnHold || hasErrors ? false : rawInvoice.humanVerified,
  };
}

export function detectDuplicatesInList(invoices: ExtractedInvoice[]): ExtractedInvoice[] {
  const counts = new Map<string, number>();
  for (const inv of invoices) {
    if (!inv.normalizedInvoiceNo) continue;
    const partyKey = inv.category === 'sales'
      ? (inv.receiverGstin || inv.receiverName.trim().toUpperCase())
      : (inv.supplierGstin || inv.supplierName.trim().toUpperCase());
    const key = `${inv.clientId}::${inv.category}::${inv.financialYear}::${partyKey}::${inv.normalizedInvoiceNo}`;
    counts.set(key, (counts.get(key) ?? 0) + 1);
  }

  return invoices.map((inv) => {
    const partyKey = inv.category === 'sales'
      ? (inv.receiverGstin || inv.receiverName.trim().toUpperCase())
      : (inv.supplierGstin || inv.supplierName.trim().toUpperCase());
    const key = `${inv.clientId}::${inv.category}::${inv.financialYear}::${partyKey}::${inv.normalizedInvoiceNo}`;
    const isDup = Boolean(inv.normalizedInvoiceNo && (counts.get(key) ?? 0) > 1);
    const filteredIssues = inv.validationIssues.filter((i) => i.code !== 'DUPLICATE_INVOICE');
    if (isDup) {
      filteredIssues.push({
        code: 'DUPLICATE_INVOICE',
        severity: 'error',
        field: 'invoiceNumber',
        message: `Duplicate invoice "${inv.invoiceNumber}" found for party ${partyKey} in FY ${inv.financialYear}.`,
      });
    }
    const isOnHold = inv.taxDiscrepancyResolution?.action === 'keep_on_hold' || inv.reviewStatus === 'On Hold';
    const hasErrors = filteredIssues.some((i) => i.severity === 'error');
    return {
      ...inv,
      validationIssues: filteredIssues,
      humanVerified: isOnHold || hasErrors ? false : inv.humanVerified,
      reviewStatus: isOnHold ? 'On Hold' : hasErrors ? 'Error' : inv.humanVerified ? 'Verified' : 'Needs Review',
    };
  });
}
