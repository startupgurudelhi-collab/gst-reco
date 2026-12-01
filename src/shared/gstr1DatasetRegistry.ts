import type {
  Gstr1DatasetKey,
  Gstr1SheetClassification,
} from './types.ts';

export type Gstr1FieldValueType = 'string' | 'number' | 'date_dd_mmm_yyyy' | 'flag_yn';

export interface Gstr1CanonicalFieldSpec {
  fieldKey: string;
  label: string;
  valueType: Gstr1FieldValueType;
  required: boolean;
  /** Header aliases used strictly for auto-discovery/auto-proposal (never hardcoded at export). */
  headerAliases: RegExp[];
}

export interface Gstr1DatasetDefinition {
  datasetKey: Gstr1DatasetKey;
  displayName: string;
  description: string;
  implementationStatus: 'implemented';
  defaultClassification: Exclude<Gstr1SheetClassification, 'unsupported_preserve' | 'unmapped_new'>;
  /** Worksheet name patterns used strictly for auto-discovery/auto-proposal. */
  sheetNameAliases: RegExp[];
  fields: Gstr1CanonicalFieldSpec[];
}

export interface Gstr1KnownUnsupportedSheetDescriptor {
  id: string;
  label: string;
  sheetNamePatterns: RegExp[];
  category: 'reference_sheet' | 'requires_code_enhancement';
  /** Clear explanation of why this sheet is preserved untouched or what code enhancement is needed. */
  reason: string;
}

/**
 * Normalizes a GSTN worksheet header cell string for resilient matching.
 */
export function normalizeGstr1Header(raw: string): string {
  return String(raw || '')
    .toLowerCase()
    .replace(/[\r\n]+/g, ' ')
    .replace(/[^a-z0-9/%]+/g, ' ')
    .replace(/\s+/g, ' ')
    .trim();
}

export function normalizeGstr1SheetName(raw: string): string {
  return String(raw || '')
    .toLowerCase()
    .replace(/\s+/g, ' ')
    .trim();
}

const RECEIVER_NAME_ALIASES: RegExp[] = [
  /receiver(?:s|\s+s)?\s+name/i,
  /recipient(?:s|\s+s)?\s+name/i,
  /name\s+of\s+recipient/i,
];

const RATE_ALIASES: RegExp[] = [/^rate(?:\s*%)?$/i, /^tax\s*rate(?:\s*%)?$/i];

const HSN_CANONICAL_FIELDS: Gstr1CanonicalFieldSpec[] = [
  {
    fieldKey: 'hsn',
    label: 'HSN',
    valueType: 'string',
    required: true,
    headerAliases: [/^hsn$/i, /^hsn\s*code$/i, /hsn.*sac/i],
  },
  {
    fieldKey: 'description',
    label: 'Description',
    valueType: 'string',
    required: true,
    headerAliases: [/description/i],
  },
  {
    fieldKey: 'uqc',
    label: 'UQC',
    valueType: 'string',
    required: true,
    headerAliases: [/^uqc$/i, /\buqc\b/i],
  },
  {
    fieldKey: 'totalQuantity',
    label: 'Total Quantity',
    valueType: 'number',
    required: true,
    headerAliases: [/total\s*quantity/i, /^quantity$/i],
  },
  {
    fieldKey: 'totalValue',
    label: 'Total Value',
    valueType: 'number',
    required: true,
    headerAliases: [/total\s*value/i],
  },
  {
    fieldKey: 'rate',
    label: 'Rate',
    valueType: 'number',
    required: false,
    headerAliases: RATE_ALIASES,
  },
  {
    fieldKey: 'taxableValue',
    label: 'Taxable Value',
    valueType: 'number',
    required: true,
    headerAliases: [/taxable\s*value/i],
  },
  {
    fieldKey: 'igst',
    label: 'Integrated Tax Amount',
    valueType: 'number',
    required: true,
    headerAliases: [/integrated\s*tax/i, /\bigst\b/i],
  },
  {
    fieldKey: 'cgst',
    label: 'Central Tax Amount',
    valueType: 'number',
    required: true,
    headerAliases: [/central\s*tax/i, /\bcgst\b/i],
  },
  {
    fieldKey: 'sgst',
    label: 'State/UT Tax Amount',
    valueType: 'number',
    required: true,
    headerAliases: [/state.*ut\s*tax/i, /state\s*tax/i, /\bsgst\b/i],
  },
  {
    fieldKey: 'cess',
    label: 'Cess Amount',
    valueType: 'number',
    required: true,
    headerAliases: [/\bcess\b/i],
  },
];

/**
 * Mutually exclusive HSN mode groups supporting both V2.0 (single "hsn")
 * and V2.2+ (split "hsn(b2b)" + "hsn(b2c)") without hardcoding workbook versions.
 */
export const GSTR1_HSN_MODE_GROUPS: {
  single: Gstr1DatasetKey[];
  split: Gstr1DatasetKey[];
} = {
  single: ['hsn_combined'],
  split: ['hsn_b2b', 'hsn_b2c'],
};

/**
 * Core non-HSN datasets that LEGOMARK computes deterministically.
 */
export const GSTR1_CORE_NON_HSN_DATASETS: Gstr1DatasetKey[] = [
  'b2b_sez_de',
  'b2cl',
  'b2cs',
  'cdnr',
  'cdnur',
  'docs',
];

/**
 * Canonical registry of all implemented LEGOMARK GSTR-1 datasets.
 */
export const GSTR1_DATASET_REGISTRY: Record<Gstr1DatasetKey, Gstr1DatasetDefinition> = {
  b2b_sez_de: {
    datasetKey: 'b2b_sez_de',
    displayName: 'B2B, SEZ, DE (4A, 4B, 6B, 6C)',
    description: 'Registered outward taxable invoices (Regular B2B, SEZ, Deemed Exports).',
    implementationStatus: 'implemented',
    defaultClassification: 'required',
    sheetNameAliases: [/^b2b\s*,\s*sez\s*,\s*de$/i, /^b2b$/i],
    fields: [
      { fieldKey: 'gstin', label: 'GSTIN/UIN of Recipient', valueType: 'string', required: true, headerAliases: [/gstin.*recipient/i, /^gstin/i] },
      { fieldKey: 'receiverName', label: 'Receiver Name', valueType: 'string', required: false, headerAliases: RECEIVER_NAME_ALIASES },
      { fieldKey: 'invoiceNumber', label: 'Invoice Number', valueType: 'string', required: true, headerAliases: [/invoice\s*number/i, /invoice\s*no/i] },
      { fieldKey: 'invoiceDate', label: 'Invoice Date', valueType: 'date_dd_mmm_yyyy', required: true, headerAliases: [/invoice\s*date/i] },
      { fieldKey: 'invoiceValue', label: 'Invoice Value', valueType: 'number', required: true, headerAliases: [/invoice\s*value/i] },
      { fieldKey: 'placeOfSupply', label: 'Place Of Supply', valueType: 'string', required: true, headerAliases: [/place\s*of\s*supply/i] },
      { fieldKey: 'reverseCharge', label: 'Reverse Charge', valueType: 'flag_yn', required: true, headerAliases: [/reverse\s*charge/i] },
      { fieldKey: 'applicablePct', label: 'Applicable % of Tax Rate', valueType: 'number', required: false, headerAliases: [/applicable.*tax\s*rate/i] },
      { fieldKey: 'invoiceType', label: 'Invoice Type', valueType: 'string', required: true, headerAliases: [/invoice\s*type/i] },
      { fieldKey: 'ecommerceGstin', label: 'E-Commerce GSTIN', valueType: 'string', required: false, headerAliases: [/e\s*commerce\s*gstin/i] },
      { fieldKey: 'rate', label: 'Rate', valueType: 'number', required: true, headerAliases: RATE_ALIASES },
      { fieldKey: 'taxableValue', label: 'Taxable Value', valueType: 'number', required: true, headerAliases: [/taxable\s*value/i] },
      { fieldKey: 'cessAmount', label: 'Cess Amount', valueType: 'number', required: true, headerAliases: [/\bcess\b/i] },
    ],
  },
  b2cl: {
    datasetKey: 'b2cl',
    displayName: 'B2CL (5)',
    description: 'Inter-state unregistered invoices exceeding effective GSTN threshold.',
    implementationStatus: 'implemented',
    defaultClassification: 'required',
    sheetNameAliases: [/^b2cl$/i],
    fields: [
      { fieldKey: 'invoiceNumber', label: 'Invoice Number', valueType: 'string', required: true, headerAliases: [/invoice\s*number/i, /invoice\s*no/i] },
      { fieldKey: 'invoiceDate', label: 'Invoice Date', valueType: 'date_dd_mmm_yyyy', required: true, headerAliases: [/invoice\s*date/i] },
      { fieldKey: 'invoiceValue', label: 'Invoice Value', valueType: 'number', required: true, headerAliases: [/invoice\s*value/i] },
      { fieldKey: 'placeOfSupply', label: 'Place Of Supply', valueType: 'string', required: true, headerAliases: [/place\s*of\s*supply/i] },
      { fieldKey: 'applicablePct', label: 'Applicable % of Tax Rate', valueType: 'number', required: false, headerAliases: [/applicable.*tax\s*rate/i] },
      { fieldKey: 'rate', label: 'Rate', valueType: 'number', required: true, headerAliases: RATE_ALIASES },
      { fieldKey: 'taxableValue', label: 'Taxable Value', valueType: 'number', required: true, headerAliases: [/taxable\s*value/i] },
      { fieldKey: 'cessAmount', label: 'Cess Amount', valueType: 'number', required: true, headerAliases: [/\bcess\b/i] },
      { fieldKey: 'ecommerceGstin', label: 'E-Commerce GSTIN', valueType: 'string', required: false, headerAliases: [/e\s*commerce\s*gstin/i] },
    ],
  },
  b2cs: {
    datasetKey: 'b2cs',
    displayName: 'B2CS (7)',
    description: 'Consolidated intra-state and small inter-state unregistered supplies.',
    implementationStatus: 'implemented',
    defaultClassification: 'required',
    sheetNameAliases: [/^b2cs$/i],
    fields: [
      { fieldKey: 'type', label: 'Type', valueType: 'string', required: true, headerAliases: [/^type$/i] },
      { fieldKey: 'placeOfSupply', label: 'Place Of Supply', valueType: 'string', required: true, headerAliases: [/place\s*of\s*supply/i] },
      { fieldKey: 'applicablePct', label: 'Applicable % of Tax Rate', valueType: 'number', required: false, headerAliases: [/applicable.*tax\s*rate/i] },
      { fieldKey: 'rate', label: 'Rate', valueType: 'number', required: true, headerAliases: RATE_ALIASES },
      { fieldKey: 'taxableValue', label: 'Taxable Value', valueType: 'number', required: true, headerAliases: [/taxable\s*value/i] },
      { fieldKey: 'cessAmount', label: 'Cess Amount', valueType: 'number', required: true, headerAliases: [/\bcess\b/i] },
      { fieldKey: 'ecommerceGstin', label: 'E-Commerce GSTIN', valueType: 'string', required: false, headerAliases: [/e\s*commerce\s*gstin/i] },
    ],
  },
  cdnr: {
    datasetKey: 'cdnr',
    displayName: 'CDNR (9B)',
    description: 'Credit and Debit Notes issued to registered recipients.',
    implementationStatus: 'implemented',
    defaultClassification: 'required',
    sheetNameAliases: [/^cdnr$/i],
    fields: [
      { fieldKey: 'gstin', label: 'GSTIN/UIN of Recipient', valueType: 'string', required: true, headerAliases: [/gstin.*recipient/i, /^gstin/i] },
      { fieldKey: 'receiverName', label: 'Receiver Name', valueType: 'string', required: false, headerAliases: RECEIVER_NAME_ALIASES },
      { fieldKey: 'noteNumber', label: 'Note Number', valueType: 'string', required: true, headerAliases: [/note.*number/i, /document\/?note\s*number/i, /note\/?voucher\s*number/i] },
      { fieldKey: 'noteDate', label: 'Note Date', valueType: 'date_dd_mmm_yyyy', required: true, headerAliases: [/note.*date/i, /document\/?note\s*date/i] },
      { fieldKey: 'noteType', label: 'Note Type', valueType: 'string', required: true, headerAliases: [/note\s*type/i, /document\s*type/i] },
      { fieldKey: 'placeOfSupply', label: 'Place Of Supply', valueType: 'string', required: true, headerAliases: [/place\s*of\s*supply/i] },
      { fieldKey: 'reverseCharge', label: 'Reverse Charge', valueType: 'flag_yn', required: false, headerAliases: [/reverse\s*charge/i] },
      { fieldKey: 'noteSupplyType', label: 'Note Supply Type', valueType: 'string', required: false, headerAliases: [/note\s*supply\s*type/i] },
      { fieldKey: 'noteValue', label: 'Note Value', valueType: 'number', required: true, headerAliases: [/note.*value/i] },
      { fieldKey: 'applicablePct', label: 'Applicable % of Tax Rate', valueType: 'number', required: false, headerAliases: [/applicable.*tax\s*rate/i] },
      { fieldKey: 'rate', label: 'Rate', valueType: 'number', required: true, headerAliases: RATE_ALIASES },
      { fieldKey: 'taxableValue', label: 'Taxable Value', valueType: 'number', required: true, headerAliases: [/taxable\s*value/i] },
      { fieldKey: 'cessAmount', label: 'Cess Amount', valueType: 'number', required: true, headerAliases: [/\bcess\b/i] },
    ],
  },
  cdnur: {
    datasetKey: 'cdnur',
    displayName: 'CDNUR (9B)',
    description: 'Credit and Debit Notes issued to unregistered recipients (B2CL / Export).',
    implementationStatus: 'implemented',
    defaultClassification: 'required',
    sheetNameAliases: [/^cdnur$/i],
    fields: [
      { fieldKey: 'urType', label: 'UR Type', valueType: 'string', required: true, headerAliases: [/ur\s*type/i] },
      { fieldKey: 'noteNumber', label: 'Note Number', valueType: 'string', required: true, headerAliases: [/note.*number/i, /document\/?note\s*number/i, /note\/?voucher\s*number/i] },
      { fieldKey: 'noteDate', label: 'Note Date', valueType: 'date_dd_mmm_yyyy', required: true, headerAliases: [/note.*date/i, /document\/?note\s*date/i] },
      { fieldKey: 'noteType', label: 'Note Type', valueType: 'string', required: true, headerAliases: [/note\s*type/i, /document\s*type/i] },
      { fieldKey: 'placeOfSupply', label: 'Place Of Supply', valueType: 'string', required: true, headerAliases: [/place\s*of\s*supply/i] },
      { fieldKey: 'noteValue', label: 'Note Value', valueType: 'number', required: true, headerAliases: [/note.*value/i] },
      { fieldKey: 'applicablePct', label: 'Applicable % of Tax Rate', valueType: 'number', required: false, headerAliases: [/applicable.*tax\s*rate/i] },
      { fieldKey: 'rate', label: 'Rate', valueType: 'number', required: true, headerAliases: RATE_ALIASES },
      { fieldKey: 'taxableValue', label: 'Taxable Value', valueType: 'number', required: true, headerAliases: [/taxable\s*value/i] },
      { fieldKey: 'cessAmount', label: 'Cess Amount', valueType: 'number', required: true, headerAliases: [/\bcess\b/i] },
    ],
  },
  hsn_combined: {
    datasetKey: 'hsn_combined',
    displayName: 'HSN Summary (Combined — V2.0)',
    description: 'Combined net HSN/SAC summary across all outward supplies and notes.',
    implementationStatus: 'implemented',
    defaultClassification: 'required',
    sheetNameAliases: [/^hsn$/i],
    fields: HSN_CANONICAL_FIELDS,
  },
  hsn_b2b: {
    datasetKey: 'hsn_b2b',
    displayName: 'HSN Summary — B2B (Table 12A — V2.2+)',
    description: 'Net HSN/SAC summary strictly for registered B2B/SEZ/DE invoices and CDNR notes.',
    implementationStatus: 'implemented',
    defaultClassification: 'required',
    sheetNameAliases: [/^hsn\s*\(\s*b2b\s*\)$/i, /^hsn[\s_-]*b2b$/i],
    fields: HSN_CANONICAL_FIELDS,
  },
  hsn_b2c: {
    datasetKey: 'hsn_b2c',
    displayName: 'HSN Summary — B2C (Table 12B — V2.2+)',
    description: 'Net HSN/SAC summary strictly for unregistered B2CL/B2CS invoices and CDNUR notes.',
    implementationStatus: 'implemented',
    defaultClassification: 'required',
    sheetNameAliases: [/^hsn\s*\(\s*b2c\s*\)$/i, /^hsn[\s_-]*b2c$/i],
    fields: HSN_CANONICAL_FIELDS,
  },
  docs: {
    datasetKey: 'docs',
    displayName: 'Documents Issued (13)',
    description: 'Document serial number ranges for outward invoices, credit notes, and debit notes.',
    implementationStatus: 'implemented',
    defaultClassification: 'required',
    sheetNameAliases: [/^docs$/i, /^doc$/i],
    fields: [
      { fieldKey: 'natureOfDocument', label: 'Nature of Document', valueType: 'string', required: true, headerAliases: [/nature\s*of\s*document/i] },
      { fieldKey: 'srNoFrom', label: 'Sr. No. From', valueType: 'string', required: true, headerAliases: [/sr\.?\s*no\.?\s*from/i] },
      { fieldKey: 'srNoTo', label: 'Sr. No. To', valueType: 'string', required: true, headerAliases: [/sr\.?\s*no\.?\s*to/i] },
      { fieldKey: 'totalNumber', label: 'Total Number', valueType: 'number', required: true, headerAliases: [/total\s*number/i] },
      { fieldKey: 'cancelled', label: 'Cancelled', valueType: 'number', required: true, headerAliases: [/cancelled/i] },
    ],
  },
};

/**
 * Known GSTN reference/master worksheets and GSTN return schedules that currently
 * require dedicated business logic before LEGOMARK can populate them safely.
 * Never silently ignored or guessed.
 */
export const GSTR1_KNOWN_UNSUPPORTED_SHEETS: Gstr1KnownUnsupportedSheetDescriptor[] = [
  {
    id: 'help_instructions',
    label: 'Help Instructions',
    sheetNamePatterns: [/^help/i, /instruction/i, /readme/i],
    category: 'reference_sheet',
    reason: 'GSTN instructional reference sheet; must always remain untouched.',
  },
  {
    id: 'master_lookup',
    label: 'Master Lookup Sheet',
    sheetNamePatterns: [/^master$/i, /^masters$/i, /^dropdown/i, /^ref/i],
    category: 'reference_sheet',
    reason: 'GSTN dropdown/validation master list referenced by x14:dataValidations; must remain untouched.',
  },
  {
    id: 'exports',
    label: 'Exports (6A)',
    sheetNamePatterns: [/^exp$/i, /^expa$/i],
    category: 'requires_code_enhancement',
    reason: 'Requires Shipping Bill / Port Code export tracking & amendment model not yet captured in LEGOMARK.',
  },
  {
    id: 'advances',
    label: 'Advances Received / Adjusted (11A, 11B)',
    sheetNamePatterns: [/^at$/i, /^ata$/i, /^atadj$/i, /^atadja$/i],
    category: 'requires_code_enhancement',
    reason: 'Requires advance receipt voucher & adjustment ledger calculation not yet implemented in LEGOMARK.',
  },
  {
    id: 'nil_exempt',
    label: 'Nil Rated, Exempted & Non-GST (8)',
    sheetNamePatterns: [/^exemp$/i, /^exempt/i, /^nil/i],
    category: 'requires_code_enhancement',
    reason: 'Requires explicit nil-rated vs exempted vs non-GST supply classification not yet modeled in LEGOMARK.',
  },
  {
    id: 'amendments',
    label: 'Amended Return Tables (B2BA / B2CLA / B2CSA / CDNRA / CDNURA)',
    sheetNamePatterns: [/^b2ba$/i, /^b2cla$/i, /^b2csa$/i, /^cdnra$/i, /^cdnura$/i],
    category: 'requires_code_enhancement',
    reason: 'Requires prior-period original-vs-revised amendment tracking not yet implemented in LEGOMARK.',
  },
  {
    id: 'ecommerce_sec14_15',
    label: 'E-Commerce Operator Supplies (Table 14 / 15 / ECO)',
    sheetNamePatterns: [/^eco/i, /^supeco/i, /^b2b\s*\(\s*eco/i, /^b2c\s*\(\s*eco/i, /^urp2/i],
    category: 'requires_code_enhancement',
    reason: 'Requires Section 52 / Section 9(5) ECO supplier/recipient breakdown logic not yet implemented in LEGOMARK.',
  },
];

/**
 * Vocabulary tokens extracted from all canonical GSTN header aliases.
 * Used by the dynamic OOXML introspector to score candidate header rows (1..10)
 * without hardcoding row 4.
 */
const ALL_KNOWN_HEADER_MATCHERS: RegExp[] = Array.from(
  new Map(
    Object.values(GSTR1_DATASET_REGISTRY)
      .flatMap((ds) => ds.fields.flatMap((f) => f.headerAliases))
      .map((rx) => [rx.source, rx])
  ).values()
);

/**
 * Scores how strongly a row of cell strings resembles a GSTN table header row.
 */
export function scoreGstr1HeaderRowTokens(rawCells: string[]): {
  matchedKnownHeaderCount: number;
  nonEmptyTextCount: number;
} {
  let matchedKnownHeaderCount = 0;
  let nonEmptyTextCount = 0;
  const seenNormalized = new Set<string>();

  for (const cell of rawCells) {
    const trimmed = cell.trim();
    if (!trimmed) continue;
    // Ignore purely numeric cells when counting header labels
    if (/^-?\d+(?:\.\d+)?$/.test(trimmed)) continue;
    nonEmptyTextCount++;
    const norm = normalizeGstr1Header(trimmed);
    if (!norm || seenNormalized.has(norm)) continue;
    seenNormalized.add(norm);
    if (ALL_KNOWN_HEADER_MATCHERS.some((rx) => rx.test(norm))) {
      matchedKnownHeaderCount++;
    }
  }

  return { matchedKnownHeaderCount, nonEmptyTextCount };
}

export function findKnownUnsupportedDescriptor(
  sheetName: string
): Gstr1KnownUnsupportedSheetDescriptor | null {
  const norm = normalizeGstr1SheetName(sheetName);
  for (const desc of GSTR1_KNOWN_UNSUPPORTED_SHEETS) {
    if (desc.sheetNamePatterns.some((rx) => rx.test(norm))) {
      return desc;
    }
  }
  return null;
}
