import Decimal from 'decimal.js';
import {
  d,
  fmt2,
  inferTaxTreatment,
  isValidIsoDate,
  normalizeDate,
  normalizeInvoiceNumber,
  recalculateLineItem,
  validateGstin,
} from './gstValidator.ts';
import type {
  CreditDebitNoteRecord,
  ExtractedInvoice,
  Gstr1ClassificationRules,
  InvoiceLineItem,
  ReviewStatus,
  TaxTreatment,
  ValidationIssue,
} from './types.ts';

/**
 * Default effective-date-aware GSTR-1 classification thresholds.
 * Notification No. 12/2024 – Central Tax lowered the B2CL inter-state unregistered
 * threshold from ₹2,50,000 to ₹1,00,000 effective 2024-08-01.
 * Can be overridden in app_settings.gstr1Rules without code changes.
 */
export const DEFAULT_GSTR1_RULES: Gstr1ClassificationRules = {
  b2clThresholds: [
    {
      effectiveFrom: '2017-07-01',
      b2clInterstateThreshold: 250000,
      notificationRef: 'Original Rule 59(4) CGST Rules 2017',
    },
    {
      effectiveFrom: '2024-08-01',
      b2clInterstateThreshold: 100000,
      notificationRef: 'Notification No. 12/2024 – Central Tax (w.e.f. 01-Aug-2024)',
    },
  ],
};

export const GST_STATE_CODE_MAP: Record<string, string> = {
  '01': '01-Jammu & Kashmir',
  '02': '02-Himachal Pradesh',
  '03': '03-Punjab',
  '04': '04-Chandigarh',
  '05': '05-Uttarakhand',
  '06': '06-Haryana',
  '07': '07-Delhi',
  '08': '08-Rajasthan',
  '09': '09-Uttar Pradesh',
  '10': '10-Bihar',
  '11': '11-Sikkim',
  '12': '12-Arunachal Pradesh',
  '13': '13-Nagaland',
  '14': '14-Manipur',
  '15': '15-Mizoram',
  '16': '16-Tripura',
  '17': '17-Meghalaya',
  '18': '18-Assam',
  '19': '19-West Bengal',
  '20': '20-Jharkhand',
  '21': '21-Odisha',
  '22': '22-Chhattisgarh',
  '23': '23-Madhya Pradesh',
  '24': '24-Gujarat',
  '26': '26-Dadra & Nagar Haveli and Daman & Diu',
  '27': '27-Maharashtra',
  '28': '28-Andhra Pradesh',
  '29': '29-Karnataka',
  '30': '30-Goa',
  '31': '31-Lakshadweep',
  '32': '32-Kerala',
  '33': '33-Tamil Nadu',
  '34': '34-Puducherry',
  '35': '35-Andaman & Nicobar Islands',
  '36': '36-Telangana',
  '37': '37-Andhra Pradesh',
  '38': '38-Ladakh',
  '97': '97-Other Territory',
};

const STATE_NAME_ALIASES: Record<string, string> = {
  'JAMMU AND KASHMIR': '01',
  'JAMMU & KASHMIR': '01',
  'J&K': '01',
  'HIMACHAL PRADESH': '02',
  PUNJAB: '03',
  CHANDIGARH: '04',
  UTTARAKHAND: '05',
  UTTARANCHAL: '05',
  HARYANA: '06',
  DELHI: '07',
  'NEW DELHI': '07',
  'NCT OF DELHI': '07',
  RAJASTHAN: '08',
  'UTTAR PRADESH': '09',
  UP: '09',
  BIHAR: '10',
  SIKKIM: '11',
  'ARUNACHAL PRADESH': '12',
  NAGALAND: '13',
  MANIPUR: '14',
  MIZORAM: '15',
  TRIPURA: '16',
  MEGHALAYA: '17',
  ASSAM: '18',
  'WEST BENGAL': '19',
  JHARKHAND: '20',
  ODISHA: '21',
  ORISSA: '21',
  CHHATTISGARH: '22',
  'MADHYA PRADESH': '23',
  MP: '23',
  GUJARAT: '24',
  'DADRA AND NAGAR HAVELI': '26',
  'DAMAN AND DIU': '26',
  'DADRA & NAGAR HAVELI AND DAMAN & DIU': '26',
  MAHARASHTRA: '27',
  KARNATAKA: '29',
  GOA: '30',
  LAKSHADWEEP: '31',
  KERALA: '32',
  'TAMIL NADU': '33',
  TAMILNADU: '33',
  PUDUCHERRY: '34',
  PONDICHERRY: '34',
  'ANDAMAN AND NICOBAR ISLANDS': '35',
  'ANDAMAN & NICOBAR ISLANDS': '35',
  TELANGANA: '36',
  'ANDHRA PRADESH': '37',
  LADAKH: '38',
  'OTHER TERRITORY': '97',
};

const UQC_MAP: Record<string, string> = {
  BAG: 'BAG-BAGS',
  BAGS: 'BAG-BAGS',
  BAL: 'BAL-BALE',
  BDL: 'BDL-BUNDLES',
  BKL: 'BKL-BUCKLES',
  BOU: 'BOU-BILLIONS OF UNITS',
  BOX: 'BOX-BOX',
  BOXES: 'BOX-BOX',
  BTL: 'BTL-BOTTLES',
  BOTTLES: 'BTL-BOTTLES',
  BUN: 'BUN-BUNCHES',
  CAN: 'CAN-CANS',
  CBM: 'CBM-CUBIC METER',
  CCM: 'CCM-CUBIC CENTIMETER',
  CMS: 'CMS-CENTIMETER',
  CTN: 'CTN-CARTONS',
  CARTONS: 'CTN-CARTONS',
  DOZ: 'DOZ-DOZEN',
  DOZEN: 'DOZ-DOZEN',
  DRM: 'DRM-DRUM',
  GGR: 'GGR-GREAT GROSS',
  GMS: 'GMS-GRAMS',
  GM: 'GMS-GRAMS',
  GRAMS: 'GMS-GRAMS',
  GRS: 'GRS-GROSS',
  GYD: 'GYD-GROSS YARDS',
  KGS: 'KGS-KILOGRAMS',
  KG: 'KGS-KILOGRAMS',
  KILOGRAMS: 'KGS-KILOGRAMS',
  KLR: 'KLR-KILOLITER',
  KME: 'KME-KILOMETRE',
  LTR: 'LTR-LITRE',
  LITRE: 'LTR-LITRE',
  LITRES: 'LTR-LITRE',
  MLT: 'MLT-MILLILITRE',
  MTR: 'MTR-METERS',
  METER: 'MTR-METERS',
  METERS: 'MTR-METERS',
  MTS: 'MTS-METRIC TON',
  MT: 'MTS-METRIC TON',
  NOS: 'NOS-NUMBERS',
  NO: 'NOS-NUMBERS',
  NUMBERS: 'NOS-NUMBERS',
  PAC: 'PAC-PACKS',
  PACK: 'PAC-PACKS',
  PACKS: 'PAC-PACKS',
  PCS: 'PCS-PIECES',
  PC: 'PCS-PIECES',
  PIECES: 'PCS-PIECES',
  PRS: 'PRS-PAIRS',
  QTL: 'QTL-QUINTAL',
  ROL: 'ROL-ROLLS',
  SET: 'SET-SETS',
  SETS: 'SET-SETS',
  SQF: 'SQF-SQUARE FEET',
  SQM: 'SQM-SQUARE METERS',
  SQY: 'SQY-SQUARE YARDS',
  TBS: 'TBS-TABLETS',
  TGM: 'TGM-TEN GROSS',
  THD: 'THD-THOUSANDS',
  TON: 'TON-TONNES',
  TUB: 'TUB-TUBES',
  UGS: 'UGS-US GALLONS',
  UNT: 'UNT-UNITS',
  UNIT: 'UNT-UNITS',
  UNITS: 'UNT-UNITS',
  YDS: 'YDS-YARDS',
  OTH: 'OTH-OTHERS',
  OTHERS: 'OTH-OTHERS',
  NA: 'NA',
};

const MONTH_ABBR = [
  'Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun',
  'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec',
];

/**
 * Resolve effective-date-aware B2CL inter-state threshold for a given invoice date (YYYY-MM-DD).
 */
export function resolveB2clThresholdForDate(
  invoiceDate: string,
  rules?: Gstr1ClassificationRules
): { threshold: number; effectiveFrom: string; notificationRef?: string } {
  const schedule =
    rules?.b2clThresholds && rules.b2clThresholds.length > 0
      ? [...rules.b2clThresholds]
      : [...DEFAULT_GSTR1_RULES.b2clThresholds];

  schedule.sort((a, b) => a.effectiveFrom.localeCompare(b.effectiveFrom));

  const normDate = normalizeDate(invoiceDate);
  if (!isValidIsoDate(normDate)) {
    const latest = schedule[schedule.length - 1];
    return {
      threshold: latest.b2clInterstateThreshold,
      effectiveFrom: latest.effectiveFrom,
      notificationRef: latest.notificationRef,
    };
  }

  let active = schedule[0];
  for (const rule of schedule) {
    if (normDate >= rule.effectiveFrom) {
      active = rule;
    }
  }
  return {
    threshold: active.b2clInterstateThreshold,
    effectiveFrom: active.effectiveFrom,
    notificationRef: active.notificationRef,
  };
}

/**
 * Format YYYY-MM-DD as DD-MMM-YYYY (e.g. 11-May-2026) required by GSTN GSTR-1 Offline Tool.
 */
export function formatDateGstr1(isoDate: string): string {
  const norm = normalizeDate(isoDate);
  const m = norm.match(/^(\d{4})-(\d{2})-(\d{2})$/);
  if (!m) return isoDate || '';
  const monthIdx = Number(m[2]) - 1;
  const mon = MONTH_ABBR[monthIdx];
  if (!mon) return isoDate || '';
  return `${m[3]}-${mon}-${m[1]}`;
}

/**
 * Resolve GST Place of Supply into official "<2-digit>-<State Name>" format.
 * Never guesses when both placeOfSupply and recipient GSTIN are missing/invalid.
 */
export function resolveGstr1PlaceOfSupply(
  rawPlaceOfSupply: string | undefined | null,
  recipientGstin?: string | null
): { stateCode: string; formatted: string } | null {
  const raw = (rawPlaceOfSupply || '').trim();
  if (raw) {
    // Pattern: "09-Uttar Pradesh" or "09" or "09 - UP"
    const codePrefix = raw.match(/^(\d{2})(?:\s*[-–:]\s*.*)?$/);
    if (codePrefix && GST_STATE_CODE_MAP[codePrefix[1]]) {
      const code = codePrefix[1];
      return { stateCode: code, formatted: GST_STATE_CODE_MAP[code] };
    }
    // Pattern: "Delhi (07)" or "Uttar Pradesh - 09"
    const embeddedCode = raw.match(/\b(\d{2})\b/);
    if (embeddedCode && GST_STATE_CODE_MAP[embeddedCode[1]]) {
      const code = embeddedCode[1];
      return { stateCode: code, formatted: GST_STATE_CODE_MAP[code] };
    }
    // Exact state name alias
    const upper = raw.toUpperCase().replace(/\s+/g, ' ');
    if (STATE_NAME_ALIASES[upper]) {
      const code = STATE_NAME_ALIASES[upper];
      return { stateCode: code, formatted: GST_STATE_CODE_MAP[code] };
    }
  }

  // Fallback ONLY to valid registered recipient GSTIN state code (legally deterministic for B2B/CDNR)
  if (recipientGstin) {
    const gstCheck = validateGstin(recipientGstin);
    if (gstCheck.validFormat && GST_STATE_CODE_MAP[gstCheck.stateCode]) {
      return {
        stateCode: gstCheck.stateCode,
        formatted: GST_STATE_CODE_MAP[gstCheck.stateCode],
      };
    }
  }

  return null;
}

const MISSING_HSN_VALUE_SENTINELS = /^(?:-|–|—|--|n\/a|null|undefined|none|unavailable)$/i;

/**
 * Normalize unit string to official GSTN UQC code for GSTR-1 HSN output preparation.
 * - If UQC is null, blank, empty, or unavailable in the source record, automatically falls back to NOS ("NOS-NUMBERS").
 * - Preserves valid UQC values (including for SAC 99* codes) without overwriting them.
 */
export function normalizeUqcForGstr1(
  rawUnit: string | undefined | null,
  _hsnCode?: string
): string {
  const trimmed = (rawUnit ?? '').trim();
  if (!trimmed || MISSING_HSN_VALUE_SENTINELS.test(trimmed)) {
    return UQC_MAP.NOS;
  }
  const upper = trimmed.toUpperCase();
  // Already in CODE-NAME format (e.g. NOS-NUMBERS, PCS-PIECES)
  if (/^[A-Z]{3}-[A-Z\s]+$/.test(upper)) {
    const prefix = upper.slice(0, 3);
    if (UQC_MAP[prefix]) return UQC_MAP[prefix];
    return upper;
  }
  if (UQC_MAP[upper]) return UQC_MAP[upper];
  // Preserve valid non-empty explicit UQC values rather than silently overwriting them
  return upper;
}

/**
 * Resolve line-item quantity for GSTR-1 HSN output preparation without mutating source records.
 * - If quantity is null, blank, empty, or unavailable, automatically defaults to 1.
 * - Preserves recorded numeric values verbatim, including explicit zero (0 stays 0).
 */
export function resolveGstr1HsnQuantity(
  rawQuantity: string | number | undefined | null
): Decimal {
  if (rawQuantity === undefined || rawQuantity === null) {
    return new Decimal(1);
  }
  if (typeof rawQuantity === 'number') {
    return Number.isFinite(rawQuantity) ? new Decimal(rawQuantity) : new Decimal(1);
  }
  const cleaned = String(rawQuantity).replace(/,/g, '').trim();
  if (!cleaned || MISSING_HSN_VALUE_SENTINELS.test(cleaned) || /^na$/i.test(cleaned)) {
    return new Decimal(1);
  }
  try {
    const parsed = new Decimal(cleaned);
    if (!parsed.isFinite()) return new Decimal(1);
    return parsed;
  } catch {
    return new Decimal(1);
  }
}

export type Gstr1InvoiceBucket = 'b2b' | 'b2cl' | 'b2cs' | 'cdnr' | 'cdnur' | 'unclassified';

export interface InvoiceClassificationResult {
  bucket: Gstr1InvoiceBucket;
  pos: { stateCode: string; formatted: string } | null;
  invoiceType: string;
  isInterstate: boolean;
  b2clThresholdUsed?: number;
  error?: string;
}

/**
 * Effective-date-aware classification of a verified Sales Invoice into GSTR-1 tables.
 * Never assumes all invoices are B2B and never invents missing mandatory fields.
 */
export function classifySalesInvoiceForGstr1(
  inv: ExtractedInvoice,
  supplierStateCode: string,
  rules?: Gstr1ClassificationRules
): InvoiceClassificationResult {
  const recCheck = validateGstin(inv.receiverGstin);
  const hasGstinText = Boolean(inv.receiverGstin && inv.receiverGstin.trim());
  const pos = resolveGstr1PlaceOfSupply(inv.placeOfSupply, hasGstinText ? inv.receiverGstin : undefined);

  if (hasGstinText && !recCheck.validFormat) {
    return {
      bucket: 'unclassified',
      pos,
      invoiceType: '',
      isInterstate: false,
      error: `Invalid recipient GSTIN "${inv.receiverGstin}" — cannot classify safely.`,
    };
  }

  if (!pos) {
    return {
      bucket: 'unclassified',
      pos: null,
      invoiceType: '',
      isInterstate: false,
      error: 'Place of Supply is missing or unrecognized. Set Place of Supply before GSTR-1 export.',
    };
  }

  const isInterstate = Boolean(supplierStateCode && pos.stateCode !== supplierStateCode);

  // If a Credit/Debit Note accidentally sits in extracted_invoices, route to CDNR/CDNUR — never B2B/B2C
  if (inv.docType === 'Credit Note' || inv.docType === 'Debit Note') {
    if (recCheck.validFormat) {
      const supplyType = inv.gstr1SupplyType || 'Regular';
      const mappedNoteSupplyType =
        supplyType === 'SEZ with payment'
          ? 'SEZ supplies with payment'
          : supplyType === 'SEZ without payment'
            ? 'SEZ supplies without payment'
            : supplyType === 'Deemed Export'
              ? 'Deemed Exp'
              : 'Regular B2B';
      return {
        bucket: 'cdnr',
        pos,
        invoiceType: mappedNoteSupplyType,
        isInterstate,
      };
    }
    const { threshold } = resolveB2clThresholdForDate(inv.invoiceDate, rules);
    const invVal = d(inv.computedInvoiceTotal || inv.aiInvoiceTotal);
    if (isInterstate && invVal.gt(threshold)) {
      return {
        bucket: 'cdnur',
        pos,
        invoiceType: 'B2CL',
        isInterstate,
        b2clThresholdUsed: threshold,
      };
    }
    return {
      bucket: 'unclassified',
      pos,
      invoiceType: '',
      isInterstate,
      b2clThresholdUsed: threshold,
      error: `Unregistered ${inv.docType} is intra-state or <= ₹${threshold.toLocaleString('en-IN')} B2CL threshold (not eligible for CDNUR; adjust in B2CS manually or verify GSTIN).`,
    };
  }

  // Registered customer -> b2b,sez,de
  if (recCheck.validFormat) {
    const supplyType = inv.gstr1SupplyType || 'Regular';
    const mappedType =
      supplyType === 'SEZ with payment'
        ? 'SEZ supplies with payment'
        : supplyType === 'SEZ without payment'
          ? 'SEZ supplies without payment'
          : supplyType === 'Deemed Export'
            ? 'Deemed Exp'
            : 'Regular B2B';
    return {
      bucket: 'b2b',
      pos,
      invoiceType: mappedType,
      isInterstate,
    };
  }

  // Unregistered customer -> B2CL (inter-state & invoice value > effective threshold) vs B2CS
  const { threshold } = resolveB2clThresholdForDate(inv.invoiceDate, rules);
  const invVal = d(inv.computedInvoiceTotal || inv.aiInvoiceTotal);
  if (isInterstate && invVal.gt(threshold)) {
    return {
      bucket: 'b2cl',
      pos,
      invoiceType: 'B2CL',
      isInterstate,
      b2clThresholdUsed: threshold,
    };
  }

  return {
    bucket: 'b2cs',
    pos,
    invoiceType: inv.ecommerceGstin?.trim() ? 'E' : 'OE',
    isInterstate,
    b2clThresholdUsed: threshold,
  };
}

export interface NoteClassificationResult {
  bucket: 'cdnr' | 'cdnur' | 'unclassified';
  pos: { stateCode: string; formatted: string } | null;
  urType?: 'B2CL' | 'EXPWP' | 'EXPWOP';
  noteSupplyType: string;
  isInterstate: boolean;
  b2clThresholdUsed?: number;
  error?: string;
}

/**
 * Classify a dedicated Credit/Debit Note into CDNR (registered) or CDNUR (unregistered B2CL/Export).
 */
export function classifyCreditDebitNoteForGstr1(
  note: CreditDebitNoteRecord,
  supplierStateCode: string,
  rules?: Gstr1ClassificationRules
): NoteClassificationResult {
  const recCheck = validateGstin(note.receiverGstin);
  const hasGstinText = Boolean(note.receiverGstin && note.receiverGstin.trim());
  const pos = resolveGstr1PlaceOfSupply(
    note.placeOfSupply,
    hasGstinText ? note.receiverGstin : undefined
  );

  if (hasGstinText && !recCheck.validFormat) {
    return {
      bucket: 'unclassified',
      pos,
      noteSupplyType: '',
      isInterstate: false,
      error: `Invalid recipient GSTIN "${note.receiverGstin}" on ${note.noteType} "${note.noteNumber}".`,
    };
  }

  if (!pos) {
    return {
      bucket: 'unclassified',
      pos: null,
      noteSupplyType: '',
      isInterstate: false,
      error: `Place of Supply is missing on ${note.noteType} "${note.noteNumber}".`,
    };
  }

  const isInterstate = Boolean(supplierStateCode && pos.stateCode !== supplierStateCode);

  if (recCheck.validFormat) {
    const cls = note.supplyClassification;
    const mappedType =
      cls === 'SEZ with payment'
        ? 'SEZ supplies with payment'
        : cls === 'SEZ without payment'
          ? 'SEZ supplies without payment'
          : cls === 'Deemed Export'
            ? 'Deemed Exp'
            : 'Regular B2B';
    return {
      bucket: 'cdnr',
      pos,
      noteSupplyType: mappedType,
      isInterstate,
    };
  }

  // Unregistered Credit/Debit Note -> CDNUR only for B2CL (> threshold inter-state) or Export (EXPWP/EXPWOP)
  if (note.supplyClassification === 'EXPWP' || note.supplyClassification === 'EXPWOP') {
    return {
      bucket: 'cdnur',
      pos,
      urType: note.supplyClassification,
      noteSupplyType: note.supplyClassification,
      isInterstate: true,
    };
  }

  const { threshold } = resolveB2clThresholdForDate(
    note.originalInvoiceDate || note.noteDate,
    rules
  );
  const noteVal = d(note.computedNoteTotal || note.aiNoteTotal);

  if (note.supplyClassification === 'B2CL' || (isInterstate && noteVal.gt(threshold))) {
    return {
      bucket: 'cdnur',
      pos,
      urType: 'B2CL',
      noteSupplyType: 'B2CL',
      isInterstate,
      b2clThresholdUsed: threshold,
    };
  }

  return {
    bucket: 'unclassified',
    pos,
    noteSupplyType: '',
    isInterstate,
    b2clThresholdUsed: threshold,
    error: `Unregistered ${note.noteType} "${note.noteNumber}" does not qualify for CDNUR (must be Inter-State B2CL > ₹${threshold.toLocaleString('en-IN')} or Export EXPWP/EXPWOP; otherwise verify recipient GSTIN for CDNR).`,
  };
}

/**
 * Deterministic GST recalculation & validation for dedicated Credit/Debit Notes.
 * Reuses gstValidator primitives without altering existing invoice validation.
 */
export function recalculateAndValidateNote(
  rawNote: CreditDebitNoteRecord,
  options?: { roundOffTolerance?: number }
): CreditDebitNoteRecord {
  const tolerance = new Decimal(options?.roundOffTolerance ?? 1.0);
  const issues: ValidationIssue[] = [];

  const supplierCheck = validateGstin(rawNote.supplierGstin);
  const receiverCheck = validateGstin(rawNote.receiverGstin);

  const normalizedDate = normalizeDate(rawNote.noteDate);
  const normalizedOrigDate = rawNote.originalInvoiceDate
    ? normalizeDate(rawNote.originalInvoiceDate)
    : '';
  const normalizedNoteNo = normalizeInvoiceNumber(rawNote.noteNumber);

  let taxTreatment: TaxTreatment =
    rawNote.taxTreatment ||
    inferTaxTreatment({
      items: rawNote.items,
      aiCgstTotal: rawNote.aiCgstTotal,
      aiSgstTotal: rawNote.aiSgstTotal,
      aiIgstTotal: rawNote.aiIgstTotal,
      supplierGstin: rawNote.supplierGstin,
      receiverGstin: rawNote.receiverGstin,
    });
  if (taxTreatment === 'unknown') {
    taxTreatment = inferTaxTreatment({
      items: rawNote.items,
      aiCgstTotal: rawNote.aiCgstTotal,
      aiSgstTotal: rawNote.aiSgstTotal,
      aiIgstTotal: rawNote.aiIgstTotal,
      supplierGstin: rawNote.supplierGstin,
      receiverGstin: rawNote.receiverGstin,
    });
  }

  if (!rawNote.noteNumber?.trim()) {
    issues.push({
      code: 'MISSING_NOTE_NO',
      severity: 'error',
      field: 'noteNumber',
      message: `${rawNote.noteType} number is missing.`,
    });
  }

  if (!normalizedDate || !isValidIsoDate(normalizedDate)) {
    issues.push({
      code: 'INVALID_NOTE_DATE',
      severity: 'error',
      field: 'noteDate',
      message: `${rawNote.noteType} date "${rawNote.noteDate || ''}" is missing or invalid.`,
    });
  }

  if (rawNote.originalInvoiceDate?.trim() && !isValidIsoDate(normalizedOrigDate)) {
    issues.push({
      code: 'INVALID_ORIGINAL_INVOICE_DATE',
      severity: 'warning',
      field: 'originalInvoiceDate',
      message: `Original invoice date "${rawNote.originalInvoiceDate}" is invalid.`,
    });
  }

  if (!rawNote.originalInvoiceNumber?.trim()) {
    issues.push({
      code: 'MISSING_ORIGINAL_INVOICE_REF',
      severity: 'warning',
      field: 'originalInvoiceNumber',
      message: 'Original invoice reference number is blank; verify against source document.',
    });
  }

  if (!rawNote.receiverName?.trim()) {
    issues.push({
      code: 'MISSING_RECEIVER_NAME',
      severity: 'error',
      field: 'receiverName',
      message: 'Recipient name is required.',
    });
  }

  if (!rawNote.receiverGstin?.trim()) {
    issues.push({
      code: 'UNREGISTERED_NOTE_RECIPIENT',
      severity: 'warning',
      field: 'receiverGstin',
      message: 'Recipient GSTIN is blank (classified as unregistered CDNUR if eligible; verify if registered CDNR).',
    });
  } else if (!receiverCheck.validFormat) {
    issues.push({
      code: 'INVALID_RECEIVER_GSTIN',
      severity: 'error',
      field: 'receiverGstin',
      message: `Recipient GSTIN "${rawNote.receiverGstin}" fails 15-character GSTIN format validation.`,
    });
  } else if (!receiverCheck.validChecksum) {
    issues.push({
      code: 'RECEIVER_GSTIN_CHECKSUM',
      severity: 'warning',
      field: 'receiverGstin',
      message: `Recipient GSTIN "${receiverCheck.normalized}" check-digit mismatch; please verify.`,
    });
  }

  const pos = resolveGstr1PlaceOfSupply(
    rawNote.placeOfSupply,
    receiverCheck.validFormat ? receiverCheck.normalized : undefined
  );
  if (!pos) {
    issues.push({
      code: 'MISSING_PLACE_OF_SUPPLY',
      severity: 'error',
      field: 'placeOfSupply',
      message: 'Place of Supply is missing or unrecognized.',
    });
  }

  if (taxTreatment === 'unknown') {
    issues.push({
      code: 'AMBIGUOUS_TAX_TREATMENT',
      severity: 'error',
      field: 'taxTreatment',
      message: 'Tax treatment (Intra-state CGST+SGST vs Inter-state IGST) is ambiguous. Select explicitly.',
    });
  }

  if (supplierCheck.validFormat && pos) {
    const sameState = supplierCheck.stateCode === pos.stateCode;
    if (sameState && taxTreatment === 'inter') {
      issues.push({
        code: 'TAX_TREATMENT_MISMATCH',
        severity: 'warning',
        field: 'taxTreatment',
        message: `Supplier state (${supplierCheck.stateCode}) matches Place of Supply (${pos.stateCode}), yet IGST is selected.`,
      });
    } else if (!sameState && taxTreatment === 'intra') {
      issues.push({
        code: 'TAX_TREATMENT_MISMATCH',
        severity: 'warning',
        field: 'taxTreatment',
        message: `Supplier state (${supplierCheck.stateCode}) differs from Place of Supply (${pos.stateCode}), yet CGST+SGST is selected.`,
      });
    }
  }

  if (!rawNote.items || rawNote.items.length === 0) {
    issues.push({
      code: 'NO_LINE_ITEMS',
      severity: 'error',
      field: 'items',
      message: 'At least one line item is required.',
    });
  }

  const recalculatedItems: InvoiceLineItem[] = (rawNote.items || []).map((item, idx) => {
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
        message: `Item #${idx + 1}: HSN/SAC code is missing on source document.`,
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
    return updated;
  });

  const computedTaxable = recalculatedItems.reduce((acc, it) => acc.plus(d(it.taxableValue)), new Decimal(0));
  const computedCgst = recalculatedItems.reduce((acc, it) => acc.plus(d(it.cgstAmount)), new Decimal(0));
  const computedSgst = recalculatedItems.reduce((acc, it) => acc.plus(d(it.sgstAmount)), new Decimal(0));
  const computedIgst = recalculatedItems.reduce((acc, it) => acc.plus(d(it.igstAmount)), new Decimal(0));
  const computedCess = recalculatedItems.reduce((acc, it) => acc.plus(d(it.cessAmount)), new Decimal(0));
  const additionalCharges = d(rawNote.additionalCharges);
  const discountTotal = d(rawNote.discountTotal);
  const roundOff = d(rawNote.roundOff);

  const computedGross = computedTaxable
    .plus(computedCgst)
    .plus(computedSgst)
    .plus(computedIgst)
    .plus(computedCess)
    .plus(additionalCharges)
    .minus(discountTotal)
    .plus(roundOff);

  const aiNoteTotal = d(rawNote.aiNoteTotal);
  if (aiNoteTotal.gt(0)) {
    const diff = aiNoteTotal.minus(computedGross).abs();
    if (diff.gt(tolerance)) {
      issues.push({
        code: 'NOTE_TOTAL_MISMATCH',
        severity: 'error',
        field: 'computedNoteTotal',
        message: `Computed note total (₹${fmt2(computedGross)}) differs from printed note value (₹${fmt2(aiNoteTotal)}) by ₹${fmt2(diff)}.`,
      });
    }
  }

  const hasErrors = issues.some((i) => i.severity === 'error');
  const reviewStatus: ReviewStatus = hasErrors
    ? 'Error'
    : rawNote.humanVerified
      ? 'Verified'
      : 'Needs Review';

  return {
    ...rawNote,
    supplierGstin: supplierCheck.normalized || rawNote.supplierGstin.trim().toUpperCase(),
    receiverGstin: receiverCheck.normalized || rawNote.receiverGstin.trim().toUpperCase(),
    placeOfSupply: pos ? pos.formatted : rawNote.placeOfSupply.trim(),
    noteDate: normalizedDate,
    originalInvoiceDate: normalizedOrigDate || rawNote.originalInvoiceDate.trim(),
    normalizedNoteNo,
    taxTreatment,
    additionalCharges: fmt2(additionalCharges),
    discountTotal: fmt2(discountTotal),
    roundOff: fmt2(roundOff),
    computedTaxableTotal: fmt2(computedTaxable),
    computedCgstTotal: fmt2(computedCgst),
    computedSgstTotal: fmt2(computedSgst),
    computedIgstTotal: fmt2(computedIgst),
    computedCessTotal: fmt2(computedCess),
    computedNoteTotal: fmt2(computedGross),
    items: recalculatedItems,
    validationIssues: issues,
    reviewStatus,
    humanVerified: hasErrors ? false : rawNote.humanVerified,
  };
}

export function detectDuplicateNotesInList(
  notes: CreditDebitNoteRecord[]
): CreditDebitNoteRecord[] {
  const counts = new Map<string, number>();
  for (const n of notes) {
    if (!n.normalizedNoteNo) continue;
    const key = `${n.clientId}::${n.noteType}::${n.financialYear}::${n.normalizedNoteNo}`;
    counts.set(key, (counts.get(key) ?? 0) + 1);
  }

  return notes.map((n) => {
    const key = `${n.clientId}::${n.noteType}::${n.financialYear}::${n.normalizedNoteNo}`;
    const isDup = Boolean(n.normalizedNoteNo && (counts.get(key) ?? 0) > 1);
    const filteredIssues = n.validationIssues.filter((i) => i.code !== 'DUPLICATE_NOTE');
    if (isDup) {
      filteredIssues.push({
        code: 'DUPLICATE_NOTE',
        severity: 'error',
        field: 'noteNumber',
        message: `Duplicate ${n.noteType} "${n.noteNumber}" detected in FY ${n.financialYear}.`,
      });
    }
    const hasErrors = filteredIssues.some((i) => i.severity === 'error');
    return {
      ...n,
      validationIssues: filteredIssues,
      humanVerified: hasErrors ? false : n.humanVerified,
      reviewStatus: hasErrors ? 'Error' : n.humanVerified ? 'Verified' : 'Needs Review',
    };
  });
}
