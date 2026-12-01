import ExcelJS from 'exceljs';
import fs from 'fs/promises';
import path from 'path';
import {
  findKnownUnsupportedDescriptor,
  GSTR1_CORE_NON_HSN_DATASETS,
  GSTR1_DATASET_REGISTRY,
  normalizeGstr1Header,
  normalizeGstr1SheetName,
} from '../shared/gstr1DatasetRegistry.ts';
import type {
  Gstr1CodeEnhancementNotice,
  Gstr1ColumnMappingEntry,
  Gstr1CompatibilityReport,
  Gstr1CompatibilitySheetDiff,
  Gstr1DatasetKey,
  Gstr1DiscoveredColumn,
  Gstr1DiscoveredSheet,
  Gstr1DiscoveredWorkbookSchema,
  Gstr1HsnMode,
  Gstr1MappingValidationResult,
  Gstr1SampleRowPolicy,
  Gstr1SheetClassification,
  Gstr1SheetMappingEntry,
  Gstr1TemplateMappingConfig,
  Gstr1TemplateRecord,
  Gstr1TemplateSheetMeta,
} from '../shared/types.ts';
import {
  discoverGstr1WorkbookSchema,
  hasXlsxZipSignature,
  inspectXlsxOoxmlStructure,
  reInspectGstr1WorksheetAtRow,
} from './gstr1OoxmlPatcher.ts';
import { EXPORTS_DIR, resolveSafeStoragePath, TEMPLATES_DIR } from './storage.ts';

export { hasXlsxZipSignature, reInspectGstr1WorksheetAtRow };

export type Gstr1LogicalSheetKey = 'b2b' | 'b2cl' | 'b2cs' | 'cdnr' | 'cdnur' | 'hsn' | 'docs';

interface SheetRequirement {
  logicalKey: Gstr1LogicalSheetKey;
  displayLabel: string;
  sheetNameMatchers: RegExp[];
  requiredColumns: Array<{
    field: string;
    label: string;
    headerMatchers: RegExp[];
  }>;
}

const VALID_CLASSIFICATIONS = new Set<Gstr1SheetClassification>([
  'required',
  'optional',
  'conditional',
  'unsupported_preserve',
  'unmapped_new',
]);

const VALID_SAMPLE_POLICIES = new Set<Gstr1SampleRowPolicy>([
  'clear_and_populate',
  'clear_sample_only',
  'preserve_untouched',
]);

const VALID_DATASET_KEYS = new Set<Gstr1DatasetKey>(
  Object.keys(GSTR1_DATASET_REGISTRY) as Gstr1DatasetKey[]
);

const FORBIDDEN_KEYS = new Set(['__proto__', 'constructor', 'prototype']);

const DATASET_TO_LEGACY_LOGICAL_KEY: Partial<Record<Gstr1DatasetKey, Gstr1LogicalSheetKey>> = {
  b2b_sez_de: 'b2b',
  b2cl: 'b2cl',
  b2cs: 'b2cs',
  cdnr: 'cdnr',
  cdnur: 'cdnur',
  hsn_combined: 'hsn',
  docs: 'docs',
};

const LEGACY_LOGICAL_KEY_TO_DATASET: Record<Gstr1LogicalSheetKey, Gstr1DatasetKey> = {
  b2b: 'b2b_sez_de',
  b2cl: 'b2cl',
  b2cs: 'b2cs',
  cdnr: 'cdnr',
  cdnur: 'cdnur',
  hsn: 'hsn_combined',
  docs: 'docs',
};

function normHeader(raw: string): string {
  return normalizeGstr1Header(raw);
}

function colIndexToLetter(colIndex: number): string {
  let n = colIndex;
  let letters = '';
  while (n > 0) {
    const rem = (n - 1) % 26;
    letters = String.fromCharCode(65 + rem) + letters;
    n = Math.floor((n - 1) / 26);
  }
  return letters || 'A';
}

export const GSTR1_REQUIRED_SHEETS: SheetRequirement[] = [
  {
    logicalKey: 'b2b',
    displayLabel: 'b2b,sez,de',
    sheetNameMatchers: [/^b2b\s*,\s*sez\s*,\s*de$/i, /^b2b$/i],
    requiredColumns: [
      { field: 'gstin', label: 'GSTIN/UIN of Recipient', headerMatchers: [/gstin.*recipient/i, /^gstin/i] },
      { field: 'invoiceNumber', label: 'Invoice Number', headerMatchers: [/invoice\s*number/i, /invoice\s*no/i] },
      { field: 'invoiceDate', label: 'Invoice date', headerMatchers: [/invoice\s*date/i] },
      { field: 'invoiceValue', label: 'Invoice Value', headerMatchers: [/invoice\s*value/i] },
      { field: 'placeOfSupply', label: 'Place Of Supply', headerMatchers: [/place\s*of\s*supply/i] },
      { field: 'reverseCharge', label: 'Reverse Charge', headerMatchers: [/reverse\s*charge/i] },
      { field: 'invoiceType', label: 'Invoice Type', headerMatchers: [/invoice\s*type/i] },
      { field: 'rate', label: 'Rate', headerMatchers: [/^rate(?:\s*%)?$/i, /^tax\s*rate(?:\s*%)?$/i] },
      { field: 'taxableValue', label: 'Taxable Value', headerMatchers: [/taxable\s*value/i] },
      { field: 'cessAmount', label: 'Cess Amount', headerMatchers: [/\bcess\b/i] },
    ],
  },
  {
    logicalKey: 'b2cl',
    displayLabel: 'b2cl',
    sheetNameMatchers: [/^b2cl$/i],
    requiredColumns: [
      { field: 'invoiceNumber', label: 'Invoice Number', headerMatchers: [/invoice\s*number/i, /invoice\s*no/i] },
      { field: 'invoiceDate', label: 'Invoice date', headerMatchers: [/invoice\s*date/i] },
      { field: 'invoiceValue', label: 'Invoice Value', headerMatchers: [/invoice\s*value/i] },
      { field: 'placeOfSupply', label: 'Place Of Supply', headerMatchers: [/place\s*of\s*supply/i] },
      { field: 'rate', label: 'Rate', headerMatchers: [/^rate(?:\s*%)?$/i, /^tax\s*rate(?:\s*%)?$/i] },
      { field: 'taxableValue', label: 'Taxable Value', headerMatchers: [/taxable\s*value/i] },
      { field: 'cessAmount', label: 'Cess Amount', headerMatchers: [/\bcess\b/i] },
    ],
  },
  {
    logicalKey: 'b2cs',
    displayLabel: 'b2cs',
    sheetNameMatchers: [/^b2cs$/i],
    requiredColumns: [
      { field: 'type', label: 'Type', headerMatchers: [/^type$/i] },
      { field: 'placeOfSupply', label: 'Place Of Supply', headerMatchers: [/place\s*of\s*supply/i] },
      { field: 'rate', label: 'Rate', headerMatchers: [/^rate(?:\s*%)?$/i, /^tax\s*rate(?:\s*%)?$/i] },
      { field: 'taxableValue', label: 'Taxable Value', headerMatchers: [/taxable\s*value/i] },
      { field: 'cessAmount', label: 'Cess Amount', headerMatchers: [/\bcess\b/i] },
    ],
  },
  {
    logicalKey: 'cdnr',
    displayLabel: 'cdnr',
    sheetNameMatchers: [/^cdnr$/i],
    requiredColumns: [
      { field: 'gstin', label: 'GSTIN/UIN of Recipient', headerMatchers: [/gstin.*recipient/i, /^gstin/i] },
      { field: 'noteNumber', label: 'Note Number', headerMatchers: [/note.*number/i, /document\/?note\s*number/i, /note\/?voucher\s*number/i] },
      { field: 'noteDate', label: 'Note Date', headerMatchers: [/note.*date/i, /document\/?note\s*date/i] },
      { field: 'noteType', label: 'Note Type', headerMatchers: [/note\s*type/i, /document\s*type/i] },
      { field: 'placeOfSupply', label: 'Place Of Supply', headerMatchers: [/place\s*of\s*supply/i] },
      { field: 'noteValue', label: 'Note Value', headerMatchers: [/note.*value/i] },
      { field: 'rate', label: 'Rate', headerMatchers: [/^rate(?:\s*%)?$/i, /^tax\s*rate(?:\s*%)?$/i] },
      { field: 'taxableValue', label: 'Taxable Value', headerMatchers: [/taxable\s*value/i] },
      { field: 'cessAmount', label: 'Cess Amount', headerMatchers: [/\bcess\b/i] },
    ],
  },
  {
    logicalKey: 'cdnur',
    displayLabel: 'cdnur',
    sheetNameMatchers: [/^cdnur$/i],
    requiredColumns: [
      { field: 'urType', label: 'UR Type', headerMatchers: [/ur\s*type/i] },
      { field: 'noteNumber', label: 'Note Number', headerMatchers: [/note.*number/i, /document\/?note\s*number/i, /note\/?voucher\s*number/i] },
      { field: 'noteDate', label: 'Note Date', headerMatchers: [/note.*date/i, /document\/?note\s*date/i] },
      { field: 'noteType', label: 'Note Type', headerMatchers: [/note\s*type/i, /document\s*type/i] },
      { field: 'placeOfSupply', label: 'Place Of Supply', headerMatchers: [/place\s*of\s*supply/i] },
      { field: 'noteValue', label: 'Note Value', headerMatchers: [/note.*value/i] },
      { field: 'rate', label: 'Rate', headerMatchers: [/^rate(?:\s*%)?$/i, /^tax\s*rate(?:\s*%)?$/i] },
      { field: 'taxableValue', label: 'Taxable Value', headerMatchers: [/taxable\s*value/i] },
      { field: 'cessAmount', label: 'Cess Amount', headerMatchers: [/\bcess\b/i] },
    ],
  },
  {
    logicalKey: 'hsn',
    displayLabel: 'hsn',
    sheetNameMatchers: [/^hsn$/i],
    requiredColumns: [
      { field: 'hsn', label: 'HSN', headerMatchers: [/^hsn$/i, /^hsn\s*code$/i, /hsn.*sac/i] },
      { field: 'description', label: 'Description', headerMatchers: [/description/i] },
      { field: 'uqc', label: 'UQC', headerMatchers: [/^uqc$/i, /\buqc\b/i] },
      { field: 'totalQuantity', label: 'Total Quantity', headerMatchers: [/total\s*quantity/i] },
      { field: 'totalValue', label: 'Total Value', headerMatchers: [/total\s*value/i] },
      { field: 'taxableValue', label: 'Taxable Value', headerMatchers: [/taxable\s*value/i] },
      { field: 'igst', label: 'Integrated Tax Amount', headerMatchers: [/integrated\s*tax/i] },
      { field: 'cgst', label: 'Central Tax Amount', headerMatchers: [/central\s*tax/i] },
      { field: 'sgst', label: 'State/UT Tax Amount', headerMatchers: [/state.*ut\s*tax/i, /state\s*tax/i] },
      { field: 'cess', label: 'Cess Amount', headerMatchers: [/\bcess\b/i] },
    ],
  },
  {
    logicalKey: 'docs',
    displayLabel: 'docs',
    sheetNameMatchers: [/^docs$/i, /^doc$/i],
    requiredColumns: [
      { field: 'natureOfDocument', label: 'Nature of Document', headerMatchers: [/nature\s*of\s*document/i] },
      { field: 'srNoFrom', label: 'Sr. No. From', headerMatchers: [/sr\.?\s*no\.?\s*from/i] },
      { field: 'srNoTo', label: 'Sr. No. To', headerMatchers: [/sr\.?\s*no\.?\s*to/i] },
      { field: 'totalNumber', label: 'Total Number', headerMatchers: [/total\s*number/i] },
      { field: 'cancelled', label: 'Cancelled', headerMatchers: [/cancelled/i] },
    ],
  },
];

function extractCellText(cell: ExcelJS.Cell): string {
  const val = cell.value;
  if (val === null || val === undefined) return '';
  if (typeof val === 'string' || typeof val === 'number' || typeof val === 'boolean') {
    return String(val).trim();
  }
  if (typeof val === 'object') {
    if ('richText' in val && Array.isArray(val.richText)) {
      return val.richText.map((rt) => rt.text || '').join('').trim();
    }
    if ('text' in val && typeof val.text === 'string') {
      return val.text.trim();
    }
    if ('result' in val && val.result !== undefined && val.result !== null) {
      return String(val.result).trim();
    }
  }
  return '';
}

function getRowHeaders(sheet: ExcelJS.Worksheet, rowNumber: number): string[] {
  const row = sheet.getRow(rowNumber);
  const headers: string[] = [];
  const colLimit = Math.max(sheet.columnCount, row.cellCount, 20);
  for (let c = 1; c <= colLimit; c++) {
    headers.push(extractCellText(row.getCell(c)));
  }
  while (headers.length > 0 && !headers[headers.length - 1]) {
    headers.pop();
  }
  return headers;
}

export interface Gstr1TemplateValidationResult {
  valid: boolean;
  errors: string[];
  warnings: string[];
  validatedSheets: Gstr1TemplateSheetMeta[];
  allSheetNames: string[];
  detectedVersion: string;
}

/**
 * Legacy V2.0 static template validator preserved for backward-compatible unit callers.
 * Dynamic template uploads use `inspectAndBuildDraftGstr1Template()` instead.
 */
export async function validateGstr1TemplateBuffer(
  buffer: Buffer,
  filename: string
): Promise<Gstr1TemplateValidationResult> {
  const errors: string[] = [];
  const warnings: string[] = [];
  const validatedSheets: Gstr1TemplateSheetMeta[] = [];

  if (!buffer || buffer.length < 100) {
    return {
      valid: false,
      errors: ['Uploaded file is empty or too small to be a valid Excel workbook (.xlsx).'],
      warnings,
      validatedSheets,
      allSheetNames: [],
      detectedVersion: '',
    };
  }

  if (!hasXlsxZipSignature(buffer)) {
    return {
      valid: false,
      errors: [
        `Uploaded file "${filename}" is not a valid .xlsx Excel workbook (missing ZIP/OOXML signature).`,
      ],
      warnings,
      validatedSheets,
      allSheetNames: [],
      detectedVersion: '',
    };
  }

  let ooxmlInfo;
  try {
    ooxmlInfo = await inspectXlsxOoxmlStructure(buffer);
  } catch (err) {
    return {
      valid: false,
      errors: [
        `Could not read OOXML archive structure of "${filename}": ${err instanceof Error ? err.message : String(err)}`,
      ],
      warnings,
      validatedSheets,
      allSheetNames: [],
      detectedVersion: '',
    };
  }

  if (!ooxmlInfo.hasWorkbookXml || !ooxmlInfo.hasWorkbookRels) {
    return {
      valid: false,
      errors: [
        `Uploaded file "${filename}" is missing required Excel OOXML parts (xl/workbook.xml or xl/_rels/workbook.xml.rels).`,
      ],
      warnings,
      validatedSheets,
      allSheetNames: [],
      detectedVersion: '',
    };
  }

  const workbook = new ExcelJS.Workbook();
  try {
    await workbook.xlsx.load(buffer as unknown as ArrayBuffer);
  } catch (err) {
    return {
      valid: false,
      errors: [
        `Could not open Excel workbook "${filename}". Ensure it is a valid .xlsx file (not .xls or corrupted): ${err instanceof Error ? err.message : String(err)}`,
      ],
      warnings,
      validatedSheets,
      allSheetNames: [],
      detectedVersion: '',
    };
  }

  const allSheetNames =
    ooxmlInfo.sheetNames.length > 0
      ? ooxmlInfo.sheetNames
      : workbook.worksheets.map((ws) => ws.name);
  if (allSheetNames.length === 0) {
    return {
      valid: false,
      errors: ['Uploaded workbook contains no worksheets.'],
      warnings,
      validatedSheets,
      allSheetNames,
      detectedVersion: '',
    };
  }

  const verMatch = filename.match(/v(\d+(?:\.\d+)*)/i);
  const detectedVersion = verMatch ? `V${verMatch[1]}` : 'Custom Official';

  for (const req of GSTR1_REQUIRED_SHEETS) {
    const ws = workbook.worksheets.find((sheet) =>
      req.sheetNameMatchers.some((rx) => rx.test(sheet.name.trim()))
    );
    if (!ws) {
      errors.push(`Missing required GSTR-1 worksheet "${req.displayLabel}".`);
      continue;
    }

    const candidateRows = [4, 3, 5, 1, 2, 6];
    let bestRow = 4;
    let bestHeaders: string[] = [];
    let bestMatched = -1;
    let bestMissing: string[] = [];

    for (const r of candidateRows) {
      const headers = getRowHeaders(ws, r);
      const normHeaders = headers.map(normHeader);
      const missing: string[] = [];
      let matched = 0;
      for (const col of req.requiredColumns) {
        const found = normHeaders.some((h) => col.headerMatchers.some((rx) => rx.test(h)));
        if (found) matched++;
        else missing.push(col.label);
      }
      if (matched > bestMatched) {
        bestMatched = matched;
        bestRow = r;
        bestHeaders = headers;
        bestMissing = missing;
      }
      if (missing.length === 0) break;
    }

    if (bestMissing.length > 0) {
      errors.push(
        `Worksheet "${ws.name}" is missing required column header(s) on row ${bestRow}: ${bestMissing.join(', ')}.`
      );
      continue;
    }

    if (bestRow !== 4) {
      warnings.push(
        `Worksheet "${ws.name}" headers detected on row ${bestRow} (standard GSTN template uses row 4).`
      );
    }

    if (!ooxmlInfo.sheetPathsByName.has(ws.name)) {
      errors.push(
        `Worksheet "${ws.name}" could not be mapped to an internal xl/worksheets XML part in xl/workbook.xml.`
      );
      continue;
    }

    validatedSheets.push({
      logicalKey: req.logicalKey,
      sheetName: ws.name,
      headerRow: bestRow,
      headers: bestHeaders,
    });
  }

  const hsnMeta = validatedSheets.find((s) => s.logicalKey === 'hsn');
  if (hsnMeta) {
    const hasRateCol = hsnMeta.headers.some((h) => /^rate(?:\s*%)?$/i.test(normHeader(h)));
    if (!hasRateCol) {
      warnings.push(
        `Worksheet "${hsnMeta.sheetName}" does not contain a "Rate" column; HSN rows will still be grouped by HSN, Description, UQC, and Rate, with values written to matching columns.`
      );
    }
  }

  const cdnrMeta = validatedSheets.find((s) => s.logicalKey === 'cdnr');
  if (cdnrMeta) {
    const normCdnrHeaders = cdnrMeta.headers.map(normHeader);
    if (!normCdnrHeaders.some((h) => /reverse\s*charge/i.test(h))) {
      warnings.push(
        `Worksheet "${cdnrMeta.sheetName}" does not contain a "Reverse Charge" column.`
      );
    }
    if (!normCdnrHeaders.some((h) => /note\s*supply\s*type/i.test(h))) {
      warnings.push(
        `Worksheet "${cdnrMeta.sheetName}" does not contain a "Note Supply Type" column.`
      );
    }
  }

  return {
    valid: errors.length === 0,
    errors,
    warnings,
    validatedSheets,
    allSheetNames,
    detectedVersion,
  };
}

// ============================================================================
// Phase 2: Dynamic Template Mapping Proposal, Compatibility Diff & Validation
// ============================================================================

/**
 * Matches discovered columns strictly against canonical dataset field aliases.
 * Never guesses: if no alias matches, the field is left unmapped for Admin review.
 */
export function proposeColumnsForDataset(
  columns: Gstr1DiscoveredColumn[],
  datasetKey: Gstr1DatasetKey
): Record<string, Gstr1ColumnMappingEntry> {
  const dataset = GSTR1_DATASET_REGISTRY[datasetKey];
  if (!dataset) return {};

  const mappings: Record<string, Gstr1ColumnMappingEntry> = {};
  const usedColIndices = new Set<number>();

  for (const field of dataset.fields) {
    const matched = columns.find(
      (col) =>
        !usedColIndices.has(col.colIndex) &&
        field.headerAliases.some((rx) => rx.test(col.normalizedHeader))
    );
    if (matched) {
      usedColIndices.add(matched.colIndex);
      mappings[field.fieldKey] = {
        colIndex: matched.colIndex,
        colLetter: matched.colLetter,
        headerText: matched.rawHeader,
      };
    }
  }

  return mappings;
}

/**
 * Computes normalized header similarity [0..1] between a discovered sheet and a dataset.
 * Used strictly for non-binding rename hints — never for silent auto-mapping.
 */
function scoreSheetAgainstDataset(
  columns: Gstr1DiscoveredColumn[],
  datasetKey: Gstr1DatasetKey
): number {
  const dataset = GSTR1_DATASET_REGISTRY[datasetKey];
  if (!dataset || columns.length === 0) return 0;

  const matched = proposeColumnsForDataset(columns, datasetKey);
  const matchedCount = Object.keys(matched).length;
  if (matchedCount === 0) return 0;

  const requiredFields = dataset.fields.filter((f) => f.required);
  const matchedRequired = requiredFields.filter((f) => Boolean(matched[f.fieldKey])).length;

  const union = new Set<string>([
    ...dataset.fields.map((f) => f.fieldKey),
    ...columns.map((c) => c.normalizedHeader),
  ]).size;
  const jaccard = union > 0 ? matchedCount / union : 0;
  const requiredRatio = requiredFields.length > 0 ? matchedRequired / requiredFields.length : 0;

  return Number(((jaccard * 0.45) + (requiredRatio * 0.55)).toFixed(3));
}

function jaccardHeaderSets(headersA: string[], headersB: string[]): number {
  const setA = new Set(headersA.map(normalizeGstr1Header).filter(Boolean));
  const setB = new Set(headersB.map(normalizeGstr1Header).filter(Boolean));
  if (setA.size === 0 || setB.size === 0) return 0;
  let intersection = 0;
  for (const h of setA) {
    if (setB.has(h)) intersection++;
  }
  const union = setA.size + setB.size - intersection;
  return union > 0 ? intersection / union : 0;
}

export function deriveHsnModeFromSheets(sheets: Gstr1SheetMappingEntry[]): Gstr1HsnMode {
  const mappedDatasets = new Set(
    sheets
      .filter(
        (s) =>
          s.datasetKey &&
          s.sampleRowPolicy === 'clear_and_populate' &&
          (s.classification === 'required' ||
            s.classification === 'optional' ||
            s.classification === 'conditional')
      )
      .map((s) => s.datasetKey!)
  );

  const hasCombined = mappedDatasets.has('hsn_combined');
  const hasSplit = mappedDatasets.has('hsn_b2b') || mappedDatasets.has('hsn_b2c');
  if (hasSplit && !hasCombined) return 'split';
  if (hasCombined && !hasSplit) return 'single';
  if (hasSplit && hasCombined) return 'split';
  return 'none';
}

/**
 * Generates an initial, non-destructive mapping proposal from a dynamically discovered workbook.
 * - Auto-matches canonical datasets only on explicit sheet name alias matches.
 * - Marks known unsupported / reference GSTN sheets as `unsupported_preserve` + `preserve_untouched`.
 * - Marks genuinely unknown sheets as `unmapped_new` + `preserve_untouched` (NEVER auto-clears!).
 */
export function proposeGstr1TemplateMapping(
  discovered: Gstr1DiscoveredWorkbookSchema
): Gstr1TemplateMappingConfig {
  const assignedDatasets = new Set<Gstr1DatasetKey>();
  const sheets: Gstr1SheetMappingEntry[] = [];

  for (const sheet of discovered.sheets) {
    const trimmedName = sheet.sheetName.trim();

    // 1. Check explicit canonical dataset sheet name aliases (never guesses)
    let matchedDatasetKey: Gstr1DatasetKey | undefined;
    for (const def of Object.values(GSTR1_DATASET_REGISTRY)) {
      if (assignedDatasets.has(def.datasetKey)) continue;
      if (def.sheetNameAliases.some((rx) => rx.test(trimmedName))) {
        matchedDatasetKey = def.datasetKey;
        break;
      }
    }

    if (matchedDatasetKey) {
      assignedDatasets.add(matchedDatasetKey);
      const def = GSTR1_DATASET_REGISTRY[matchedDatasetKey];
      const columnMappings = proposeColumnsForDataset(sheet.columns, matchedDatasetKey);
      sheets.push({
        sheetName: sheet.sheetName,
        classification: def.defaultClassification,
        sampleRowPolicy: 'clear_and_populate',
        datasetKey: matchedDatasetKey,
        headerRow: sheet.detectedHeaderRow,
        columnMappings,
        autoMatched: true,
      });
      continue;
    }

    // 2. Check known reference or unsupported GSTN schedules
    const unsupportedDesc = findKnownUnsupportedDescriptor(sheet.sheetName);
    if (unsupportedDesc) {
      sheets.push({
        sheetName: sheet.sheetName,
        classification: 'unsupported_preserve',
        sampleRowPolicy: 'preserve_untouched',
        headerRow: sheet.detectedHeaderRow,
        columnMappings: {},
        autoMatched: true,
        requiresCodeEnhancement: unsupportedDesc.category === 'requires_code_enhancement',
        enhancementReason: unsupportedDesc.reason,
      });
      continue;
    }

    // 3. Unknown / newly discovered sheet — NEVER silently ignore, NEVER auto-clear, NEVER auto-map!
    let bestHintKey: Gstr1DatasetKey | undefined;
    let bestHintScore = 0;
    for (const def of Object.values(GSTR1_DATASET_REGISTRY)) {
      if (assignedDatasets.has(def.datasetKey)) continue;
      const score = scoreSheetAgainstDataset(sheet.columns, def.datasetKey);
      if (score > bestHintScore) {
        bestHintScore = score;
        bestHintKey = def.datasetKey;
      }
    }

    sheets.push({
      sheetName: sheet.sheetName,
      classification: 'unmapped_new',
      sampleRowPolicy: 'preserve_untouched',
      headerRow: sheet.detectedHeaderRow,
      columnMappings: {},
      autoMatched: false,
      acknowledgedByAdmin: false,
      ...(bestHintKey && bestHintScore >= 0.45
        ? { suggestedDatasetKey: bestHintKey, suggestedSimilarity: bestHintScore }
        : {}),
    });
  }

  return {
    schemaVersion: 2,
    hsnMode: deriveHsnModeFromSheets(sheets),
    sheets,
    acknowledgedUnmappedSheets: [],
  };
}

/**
 * Derives the backward-compatible legacy `validatedSheets` array from dynamic mapping config
 * so existing V2.0 export behavior remains completely unchanged in Phase 2.
 */
export function deriveLegacyValidatedSheets(
  discovered: Gstr1DiscoveredWorkbookSchema,
  mappingConfig: Gstr1TemplateMappingConfig,
  liveColumnsBySheet?: Map<string, Gstr1DiscoveredColumn[]>
): Gstr1TemplateSheetMeta[] {
  const result: Gstr1TemplateSheetMeta[] = [];
  const discoveredByName = new Map(discovered.sheets.map((s) => [s.sheetName, s]));

  for (const entry of mappingConfig.sheets) {
    if (!entry.datasetKey || entry.sampleRowPolicy !== 'clear_and_populate') continue;
    const legacyKey = DATASET_TO_LEGACY_LOGICAL_KEY[entry.datasetKey];
    if (!legacyKey) continue;

    const liveCols = liveColumnsBySheet?.get(entry.sheetName);
    const discSheet = discoveredByName.get(entry.sheetName);
    const cols = liveCols ?? discSheet?.columns ?? [];
    const maxCol = cols.reduce((m, c) => Math.max(m, c.colIndex), 0);
    const headers: string[] = [];
    for (let i = 1; i <= maxCol; i++) {
      const found = cols.find((c) => c.colIndex === i);
      headers.push(found ? found.rawHeader : '');
    }

    result.push({
      logicalKey: legacyKey,
      sheetName: entry.sheetName,
      headerRow: entry.headerRow,
      headers,
    });
  }

  return result;
}

/**
 * Normalizes any legacy V1 template record (without `mappingConfig`) into a V2 mapping config
 * for seamless backward compatibility, version comparison, and rollback.
 */
export function normalizeLegacyTemplateToMappingConfig(
  template: Gstr1TemplateRecord
): Gstr1TemplateMappingConfig {
  if (template.mappingConfig && template.mappingConfig.schemaVersion === 2) {
    return template.mappingConfig;
  }

  const sheets: Gstr1SheetMappingEntry[] = [];
  const mappedByNormName = new Map<string, Gstr1TemplateSheetMeta>();
  for (const vs of template.validatedSheets || []) {
    mappedByNormName.set(normalizeGstr1SheetName(vs.sheetName), vs);
  }

  const allSheetNames =
    template.validationSummary?.allSheetNames && template.validationSummary.allSheetNames.length > 0
      ? template.validationSummary.allSheetNames
      : (template.validatedSheets || []).map((s) => s.sheetName);

  for (const sheetName of allSheetNames) {
    const legacyMeta = mappedByNormName.get(normalizeGstr1SheetName(sheetName));
    if (legacyMeta) {
      const datasetKey = LEGACY_LOGICAL_KEY_TO_DATASET[legacyMeta.logicalKey];
      const syntheticCols: Gstr1DiscoveredColumn[] = legacyMeta.headers
        .map((rawHeader, idx) => ({
          colIndex: idx + 1,
          colLetter: colIndexToLetter(idx + 1),
          rawHeader,
          normalizedHeader: normalizeGstr1Header(rawHeader),
          hasFormulaInDataRows: false,
          detectedSampleType: 'empty' as const,
          samplePreview: [],
        }))
        .filter((c) => c.rawHeader.trim().length > 0);
      sheets.push({
        sheetName,
        classification: 'required',
        sampleRowPolicy: 'clear_and_populate',
        datasetKey,
        headerRow: legacyMeta.headerRow || 4,
        columnMappings: proposeColumnsForDataset(syntheticCols, datasetKey),
        autoMatched: true,
      });
      continue;
    }

    const unsupportedDesc = findKnownUnsupportedDescriptor(sheetName);
    if (unsupportedDesc) {
      sheets.push({
        sheetName,
        classification: 'unsupported_preserve',
        sampleRowPolicy: 'preserve_untouched',
        headerRow: 4,
        columnMappings: {},
        autoMatched: true,
        requiresCodeEnhancement: unsupportedDesc.category === 'requires_code_enhancement',
        enhancementReason: unsupportedDesc.reason,
      });
    } else {
      sheets.push({
        sheetName,
        classification: 'unsupported_preserve',
        sampleRowPolicy: 'preserve_untouched',
        headerRow: 4,
        columnMappings: {},
        autoMatched: true,
      });
    }
  }

  return {
    schemaVersion: 2,
    hsnMode: deriveHsnModeFromSheets(sheets),
    sheets,
    acknowledgedUnmappedSheets: [],
  };
}

/**
 * Strictly sanitizes and normalizes Master Admin mapping edits received via HTTP API.
 * Blocks prototype pollution, invalid enums, out-of-range row/col indices, and unknown sheets.
 */
export function sanitizeGstr1MappingConfigInput(
  rawInput: unknown,
  discovered: Gstr1DiscoveredWorkbookSchema
): Gstr1TemplateMappingConfig {
  if (!rawInput || typeof rawInput !== 'object') {
    throw new Error('mappingConfig object is required.');
  }

  const rawObj = rawInput as Record<string, unknown>;
  const rawSheets = Array.isArray(rawObj.sheets) ? rawObj.sheets : [];
  const rawAckList = Array.isArray(rawObj.acknowledgedUnmappedSheets)
    ? rawObj.acknowledgedUnmappedSheets.map((s) => String(s))
    : [];
  const ackSet = new Set(rawAckList);

  const rawBySheetName = new Map<string, Record<string, unknown>>();
  for (const item of rawSheets) {
    if (!item || typeof item !== 'object') continue;
    const obj = item as Record<string, unknown>;
    const name = typeof obj.sheetName === 'string' ? obj.sheetName : '';
    if (name) {
      rawBySheetName.set(name, obj);
    }
  }

  const sanitizedSheets: Gstr1SheetMappingEntry[] = [];

  for (const discSheet of discovered.sheets) {
    const raw = rawBySheetName.get(discSheet.sheetName);
    if (!raw) {
      // Preserve safety: any sheet omitted by caller falls back to unmapped_new / preserve_untouched
      const unsupportedDesc = findKnownUnsupportedDescriptor(discSheet.sheetName);
      sanitizedSheets.push({
        sheetName: discSheet.sheetName,
        classification: unsupportedDesc ? 'unsupported_preserve' : 'unmapped_new',
        sampleRowPolicy: 'preserve_untouched',
        headerRow: discSheet.detectedHeaderRow,
        columnMappings: {},
        autoMatched: false,
        ...(unsupportedDesc
          ? {
              requiresCodeEnhancement: unsupportedDesc.category === 'requires_code_enhancement',
              enhancementReason: unsupportedDesc.reason,
            }
          : { acknowledgedByAdmin: false }),
      });
      continue;
    }

    const classificationRaw = String(raw.classification || '') as Gstr1SheetClassification;
    if (!VALID_CLASSIFICATIONS.has(classificationRaw)) {
      throw new Error(
        `Invalid classification "${classificationRaw}" for worksheet "${discSheet.sheetName}".`
      );
    }

    const policyRaw = String(raw.sampleRowPolicy || '') as Gstr1SampleRowPolicy;
    if (!VALID_SAMPLE_POLICIES.has(policyRaw)) {
      throw new Error(
        `Invalid sampleRowPolicy "${policyRaw}" for worksheet "${discSheet.sheetName}".`
      );
    }

    const headerRowNum = Number(raw.headerRow ?? discSheet.detectedHeaderRow);
    if (!Number.isInteger(headerRowNum) || headerRowNum < 1 || headerRowNum > 50) {
      throw new Error(
        `Invalid headerRow "${String(raw.headerRow)}" for worksheet "${discSheet.sheetName}". Must be an integer between 1 and 50.`
      );
    }

    let datasetKey: Gstr1DatasetKey | undefined;
    if (raw.datasetKey !== undefined && raw.datasetKey !== null && raw.datasetKey !== '') {
      const dsKey = String(raw.datasetKey) as Gstr1DatasetKey;
      if (!VALID_DATASET_KEYS.has(dsKey)) {
        throw new Error(
          `Unsupported datasetKey "${dsKey}" for worksheet "${discSheet.sheetName}".`
        );
      }
      datasetKey = dsKey;
    }

    const columnMappings: Record<string, Gstr1ColumnMappingEntry> = {};
    if (raw.columnMappings && typeof raw.columnMappings === 'object') {
      const allowedFields = datasetKey
        ? new Set(GSTR1_DATASET_REGISTRY[datasetKey].fields.map((f) => f.fieldKey))
        : null;
      for (const [fieldKey, val] of Object.entries(raw.columnMappings as Record<string, unknown>)) {
        if (FORBIDDEN_KEYS.has(fieldKey)) continue;
        if (allowedFields && !allowedFields.has(fieldKey)) continue;
        if (!val || typeof val !== 'object') continue;
        const entryObj = val as Record<string, unknown>;
        const colIndex = Number(entryObj.colIndex);
        if (!Number.isInteger(colIndex) || colIndex < 1 || colIndex > 200) {
          throw new Error(
            `Invalid column index "${String(entryObj.colIndex)}" for field "${fieldKey}" on worksheet "${discSheet.sheetName}".`
          );
        }
        const colLetter =
          typeof entryObj.colLetter === 'string' && /^[A-Z]{1,3}$/i.test(entryObj.colLetter.trim())
            ? entryObj.colLetter.trim().toUpperCase()
            : colIndexToLetter(colIndex);
        const headerText = typeof entryObj.headerText === 'string' ? entryObj.headerText.trim() : '';
        columnMappings[fieldKey] = {
          colIndex,
          colLetter,
          headerText,
        };
      }
    }

    const unsupportedDesc = findKnownUnsupportedDescriptor(discSheet.sheetName);
    const acknowledged =
      Boolean(raw.acknowledgedByAdmin) || ackSet.has(discSheet.sheetName);

    sanitizedSheets.push({
      sheetName: discSheet.sheetName,
      classification: classificationRaw,
      sampleRowPolicy: policyRaw,
      ...(datasetKey ? { datasetKey } : {}),
      headerRow: headerRowNum,
      columnMappings,
      autoMatched: Boolean(raw.autoMatched),
      ...(classificationRaw === 'unsupported_preserve' && unsupportedDesc
        ? {
            requiresCodeEnhancement: unsupportedDesc.category === 'requires_code_enhancement',
            enhancementReason: unsupportedDesc.reason,
          }
        : raw.requiresCodeEnhancement
          ? {
              requiresCodeEnhancement: true,
              enhancementReason:
                typeof raw.enhancementReason === 'string' ? raw.enhancementReason : undefined,
            }
          : {}),
      ...(classificationRaw === 'unmapped_new'
        ? { acknowledgedByAdmin: acknowledged }
        : acknowledged
          ? { acknowledgedByAdmin: true }
          : {}),
      ...(typeof raw.suggestedDatasetKey === 'string' &&
      VALID_DATASET_KEYS.has(raw.suggestedDatasetKey as Gstr1DatasetKey)
        ? {
            suggestedDatasetKey: raw.suggestedDatasetKey as Gstr1DatasetKey,
            suggestedSimilarity:
              typeof raw.suggestedSimilarity === 'number' ? raw.suggestedSimilarity : undefined,
          }
        : {}),
    });
  }

  const acknowledgedUnmappedSheets = sanitizedSheets
    .filter((s) => s.classification === 'unmapped_new' && s.acknowledgedByAdmin)
    .map((s) => s.sheetName);

  return {
    schemaVersion: 2,
    hsnMode: deriveHsnModeFromSheets(sanitizedSheets),
    sheets: sanitizedSheets,
    acknowledgedUnmappedSheets,
  };
}

/**
 * Server-side validation engine that guards template activation.
 * Blocks missing core datasets, conflicting/incomplete HSN modes, unmapped required columns,
 * duplicate dataset/column bindings, unsafe sample-row policies on unknown/unsupported sheets,
 * and unacknowledged newly discovered worksheets.
 */
export function validateGstr1TemplateMapping(
  discovered: Gstr1DiscoveredWorkbookSchema,
  mappingConfig: Gstr1TemplateMappingConfig,
  liveColumnsBySheet?: Map<string, Gstr1DiscoveredColumn[]>
): Gstr1MappingValidationResult {
  const errors: string[] = [];
  const warnings: string[] = [];
  const unacknowledgedSheets: string[] = [];

  if (!discovered || discovered.sheets.length === 0) {
    return {
      valid: false,
      readiness: 'blocked',
      errors: ['Workbook contains no discovered worksheets.'],
      warnings: [],
      hsnMode: 'none',
      mappedDatasetKeys: [],
      unacknowledgedSheets: [],
    };
  }

  const discoveredByName = new Map<string, Gstr1DiscoveredSheet>(
    discovered.sheets.map((s) => [s.sheetName, s])
  );
  const entryByName = new Map<string, Gstr1SheetMappingEntry>(
    (mappingConfig.sheets || []).map((s) => [s.sheetName, s])
  );
  const ackSet = new Set(mappingConfig.acknowledgedUnmappedSheets || []);

  // 1. Verify every discovered worksheet is accounted for
  for (const discSheet of discovered.sheets) {
    if (!entryByName.has(discSheet.sheetName)) {
      errors.push(
        `Discovered worksheet "${discSheet.sheetName}" is missing from the template mapping configuration.`
      );
    }
  }

  const datasetAssignments = new Map<Gstr1DatasetKey, string>();

  // 2. Validate every mapping entry
  for (const entry of mappingConfig.sheets || []) {
    const discSheet = discoveredByName.get(entry.sheetName);
    if (!discSheet) {
      errors.push(`Mapped worksheet "${entry.sheetName}" does not exist in this workbook.`);
      continue;
    }

    if (!Number.isInteger(entry.headerRow) || entry.headerRow < 1 || entry.headerRow > 50) {
      errors.push(
        `Worksheet "${entry.sheetName}" has invalid header row (${entry.headerRow}). Must be 1–50.`
      );
    }

    // Safeguard: Unknown sheets must remain untouched and explicitly acknowledged before activation
    if (entry.classification === 'unmapped_new') {
      if (entry.sampleRowPolicy !== 'preserve_untouched') {
        errors.push(
          `Unknown worksheet "${entry.sheetName}" must use "preserve_untouched" policy (sample rows on unknown worksheets must never be cleared automatically).`
        );
      }
      if (entry.datasetKey) {
        errors.push(
          `Worksheet "${entry.sheetName}" is classified as "unmapped_new" and cannot simultaneously bind dataset "${entry.datasetKey}". Change classification to required/optional/conditional first.`
        );
      }
      const isAcknowledged = Boolean(entry.acknowledgedByAdmin) || ackSet.has(entry.sheetName);
      if (!isAcknowledged) {
        unacknowledgedSheets.push(entry.sheetName);
        errors.push(
          `New/unmapped worksheet "${entry.sheetName}" requires explicit Master Admin acknowledgement (or mapping/classification) before activation.`
        );
      }
      if (discSheet.sampleRowCount > 0) {
        warnings.push(
          `Unmapped worksheet "${entry.sheetName}" contains ${discSheet.sampleRowCount} sample/data row(s) and will remain byte-for-byte untouched.`
        );
      }
      continue;
    }

    // Safeguard: Unsupported sheets must never be populated
    if (entry.classification === 'unsupported_preserve') {
      if (entry.datasetKey) {
        errors.push(
          `Unsupported worksheet "${entry.sheetName}" cannot be bound to dataset "${entry.datasetKey}".`
        );
      }
      if (entry.sampleRowPolicy === 'clear_and_populate') {
        errors.push(
          `Unsupported worksheet "${entry.sheetName}" cannot use "clear_and_populate". Use "preserve_untouched" instead.`
        );
      }
      if (entry.requiresCodeEnhancement && discSheet.sampleRowCount > 0) {
        warnings.push(
          `Unsupported GSTN schedule "${entry.sheetName}" has ${discSheet.sampleRowCount} sample row(s); it will remain untouched until dedicated LEGOMARK support is added.`
        );
      }
      continue;
    }

    // Active classifications: required / optional / conditional
    if (entry.sampleRowPolicy === 'clear_and_populate' && !entry.datasetKey) {
      errors.push(
        `Worksheet "${entry.sheetName}" has policy "clear_and_populate" but no LEGOMARK dataset assigned.`
      );
      continue;
    }

    if (!entry.datasetKey) {
      if (entry.classification === 'required') {
        errors.push(
          `Required worksheet "${entry.sheetName}" has no LEGOMARK dataset assigned.`
        );
      }
      continue;
    }

    const def = GSTR1_DATASET_REGISTRY[entry.datasetKey];
    if (!def) {
      errors.push(
        `Worksheet "${entry.sheetName}" references unknown dataset "${entry.datasetKey}".`
      );
      continue;
    }

    if (datasetAssignments.has(entry.datasetKey)) {
      errors.push(
        `Dataset "${def.displayName}" is mapped to multiple worksheets ("${datasetAssignments.get(entry.datasetKey)}" and "${entry.sheetName}"). Each dataset can bind to at most one worksheet.`
      );
    } else {
      datasetAssignments.set(entry.datasetKey, entry.sheetName);
    }

    // Inspect available columns on the chosen headerRow
    const activeColumns =
      liveColumnsBySheet?.get(entry.sheetName) ??
      (entry.headerRow === discSheet.detectedHeaderRow ? discSheet.columns : undefined);
    const activeColIndexSet = activeColumns
      ? new Set(activeColumns.map((c) => c.colIndex))
      : null;

    if (activeColumns && activeColumns.length === 0) {
      errors.push(
        `Worksheet "${entry.sheetName}" has no readable column headers on row ${entry.headerRow}.`
      );
    }

    const usedColIndices = new Map<number, string>();
    for (const [fieldKey, mapping] of Object.entries(entry.columnMappings || {})) {
      if (!mapping || !Number.isInteger(mapping.colIndex) || mapping.colIndex < 1) {
        errors.push(
          `Worksheet "${entry.sheetName}" has an invalid column index for field "${fieldKey}".`
        );
        continue;
      }
      if (usedColIndices.has(mapping.colIndex)) {
        errors.push(
          `Worksheet "${entry.sheetName}" maps Column ${mapping.colLetter} to multiple fields ("${usedColIndices.get(mapping.colIndex)}" and "${fieldKey}").`
        );
      } else {
        usedColIndices.set(mapping.colIndex, fieldKey);
      }
      if (activeColIndexSet && !activeColIndexSet.has(mapping.colIndex)) {
        errors.push(
          `Worksheet "${entry.sheetName}" maps field "${fieldKey}" to Column ${mapping.colLetter}, which has no header on row ${entry.headerRow}.`
        );
      }
    }

    // Check required fields for this dataset
    const missingRequired: string[] = [];
    for (const field of def.fields) {
      const mapped = entry.columnMappings?.[field.fieldKey];
      if (field.required && (!mapped || !Number.isInteger(mapped.colIndex) || mapped.colIndex < 1)) {
        missingRequired.push(field.label);
      }
    }
    if (missingRequired.length > 0) {
      errors.push(
        `Worksheet "${entry.sheetName}" (${def.displayName}) is missing required column mapping(s) on row ${entry.headerRow}: ${missingRequired.join(', ')}.`
      );
    }

    // Helpful non-blocking warnings for optional fields & shifted header rows
    if (entry.headerRow !== 4) {
      warnings.push(
        `Worksheet "${entry.sheetName}" uses header row ${entry.headerRow} (standard GSTN templates typically use row 4).`
      );
    }
    if (
      (entry.datasetKey === 'hsn_combined' ||
        entry.datasetKey === 'hsn_b2b' ||
        entry.datasetKey === 'hsn_b2c') &&
      !entry.columnMappings?.rate
    ) {
      warnings.push(
        `Worksheet "${entry.sheetName}" does not map the optional "Rate" column.`
      );
    }
    if (entry.datasetKey === 'cdnr') {
      if (!entry.columnMappings?.reverseCharge) {
        warnings.push(`Worksheet "${entry.sheetName}" does not map "Reverse Charge".`);
      }
      if (!entry.columnMappings?.noteSupplyType) {
        warnings.push(`Worksheet "${entry.sheetName}" does not map "Note Supply Type".`);
      }
    }
  }

  // 3. Verify all core non-HSN datasets are mapped with populate policy
  const populateDatasets = new Set(
    (mappingConfig.sheets || [])
      .filter((s) => s.datasetKey && s.sampleRowPolicy === 'clear_and_populate')
      .map((s) => s.datasetKey!)
  );

  for (const coreKey of GSTR1_CORE_NON_HSN_DATASETS) {
    if (!populateDatasets.has(coreKey)) {
      const def = GSTR1_DATASET_REGISTRY[coreKey];
      errors.push(
        `Missing required GSTR-1 dataset mapping for "${def.displayName}" (${coreKey}).`
      );
    }
  }

  // 4. Validate mutually exclusive HSN mode (V2.0 single HSN OR V2.2+ split HSN B2B + B2C)
  const hasCombined = populateDatasets.has('hsn_combined');
  const hasB2b = populateDatasets.has('hsn_b2b');
  const hasB2c = populateDatasets.has('hsn_b2c');

  if (hasCombined && (hasB2b || hasB2c)) {
    errors.push(
      'Conflicting HSN mappings: cannot map both Combined HSN (hsn_combined) and Split HSN (hsn_b2b / hsn_b2c) simultaneously.'
    );
  } else if ((hasB2b && !hasB2c) || (!hasB2b && hasB2c)) {
    errors.push(
      `Incomplete Split HSN mapping: both "HSN Summary — B2B" (hsn_b2b) and "HSN Summary — B2C" (hsn_b2c) must be mapped together.`
    );
  } else if (!hasCombined && !hasB2b && !hasB2c) {
    errors.push(
      'Missing required HSN mapping: map either Combined HSN (hsn_combined for V2.0) or both Split HSN worksheets (hsn_b2b and hsn_b2c for V2.2+).'
    );
  }

  const hsnMode: Gstr1HsnMode =
    hasB2b && hasB2c && !hasCombined
      ? 'split'
      : hasCombined && !hasB2b && !hasB2c
        ? 'single'
        : 'none';

  const readiness: Gstr1MappingValidationResult['readiness'] =
    errors.length > 0 ? 'blocked' : warnings.length > 0 ? 'needs_review' : 'ready';

  return {
    valid: errors.length === 0,
    readiness,
    errors,
    warnings,
    hsnMode,
    mappedDatasetKeys: Array.from(populateDatasets),
    unacknowledgedSheets,
  };
}

interface BaselineSheetSnapshot {
  sheetName: string;
  headerRow: number;
  headers: string[];
  visibility?: Gstr1DiscoveredSheet['visibility'];
  datasetKey?: Gstr1DatasetKey;
  classification?: Gstr1SheetClassification;
}

function buildBaselineSheetsFromTemplate(
  previousTemplate: Gstr1TemplateRecord
): {
  sheets: BaselineSheetSnapshot[];
  hsnMode: Gstr1HsnMode;
} {
  const prevMapping = normalizeLegacyTemplateToMappingConfig(previousTemplate);
  const mapByName = new Map(
    prevMapping.sheets.map((s) => [normalizeGstr1SheetName(s.sheetName), s])
  );

  if (previousTemplate.discoveredSchema && previousTemplate.discoveredSchema.sheets.length > 0) {
    return {
      hsnMode: prevMapping.hsnMode,
      sheets: previousTemplate.discoveredSchema.sheets.map((s) => {
        const mapped = mapByName.get(normalizeGstr1SheetName(s.sheetName));
        return {
          sheetName: s.sheetName,
          headerRow: mapped?.headerRow ?? s.detectedHeaderRow,
          headers: s.columns.map((c) => c.rawHeader),
          visibility: s.visibility,
          datasetKey: mapped?.datasetKey,
          classification: mapped?.classification,
        };
      }),
    };
  }

  const legacyValidatedByNorm = new Map(
    (previousTemplate.validatedSheets || []).map((v) => [normalizeGstr1SheetName(v.sheetName), v])
  );
  const allNames =
    previousTemplate.validationSummary?.allSheetNames &&
    previousTemplate.validationSummary.allSheetNames.length > 0
      ? previousTemplate.validationSummary.allSheetNames
      : (previousTemplate.validatedSheets || []).map((v) => v.sheetName);

  return {
    hsnMode: prevMapping.hsnMode,
    sheets: allNames.map((sheetName) => {
      const norm = normalizeGstr1SheetName(sheetName);
      const legacyMeta = legacyValidatedByNorm.get(norm);
      const mapped = mapByName.get(norm);
      return {
        sheetName,
        headerRow: mapped?.headerRow ?? legacyMeta?.headerRow ?? 4,
        headers: legacyMeta?.headers.filter((h) => h.trim().length > 0) || [],
        datasetKey: mapped?.datasetKey,
        classification: mapped?.classification,
      };
    }),
  };
}

/**
 * Generates an automatic Compatibility Report comparing a newly discovered workbook
 * against the currently active (or baseline) template version.
 */
export function generateGstr1CompatibilityReport(
  discovered: Gstr1DiscoveredWorkbookSchema,
  mappingConfig: Gstr1TemplateMappingConfig,
  previousTemplate?: Gstr1TemplateRecord | null,
  validation?: Gstr1MappingValidationResult
): Gstr1CompatibilityReport {
  const val = validation ?? validateGstr1TemplateMapping(discovered, mappingConfig);
  const mappingByName = new Map(mappingConfig.sheets.map((s) => [s.sheetName, s]));

  const addedSheets: Gstr1CompatibilitySheetDiff[] = [];
  const removedSheets: Gstr1CompatibilitySheetDiff[] = [];
  const renamedOrSplitSheets: Gstr1CompatibilitySheetDiff[] = [];
  const changedSheets: Gstr1CompatibilitySheetDiff[] = [];
  const codeEnhancementNotices: Gstr1CodeEnhancementNotice[] = [];

  for (const sheet of discovered.sheets) {
    const entry = mappingByName.get(sheet.sheetName);
    const desc = findKnownUnsupportedDescriptor(sheet.sheetName);
    if (desc && desc.category === 'requires_code_enhancement') {
      codeEnhancementNotices.push({
        sheetName: sheet.sheetName,
        label: desc.label,
        reason: desc.reason,
        sampleRowCount: sheet.sampleRowCount,
      });
    } else if (entry?.requiresCodeEnhancement && entry.enhancementReason) {
      codeEnhancementNotices.push({
        sheetName: sheet.sheetName,
        label: sheet.sheetName,
        reason: entry.enhancementReason,
        sampleRowCount: sheet.sampleRowCount,
      });
    }
  }

  let previousSheetCount: number | undefined;
  let hsnModeBefore: Gstr1HsnMode | undefined;
  const reportWarnings = [...val.warnings];

  if (previousTemplate) {
    const baseline = buildBaselineSheetsFromTemplate(previousTemplate);
    previousSheetCount = baseline.sheets.length;
    hsnModeBefore = baseline.hsnMode;

    const prevByNorm = new Map(
      baseline.sheets.map((s) => [normalizeGstr1SheetName(s.sheetName), s])
    );
    const newByNorm = new Map(
      discovered.sheets.map((s) => [normalizeGstr1SheetName(s.sheetName), s])
    );

    const rawAdded: Gstr1DiscoveredSheet[] = [];
    const rawRemoved: BaselineSheetSnapshot[] = [];

    // Identify changed vs added sheets
    for (const newSheet of discovered.sheets) {
      const norm = normalizeGstr1SheetName(newSheet.sheetName);
      const prevSheet = prevByNorm.get(norm);
      const entry = mappingByName.get(newSheet.sheetName);

      if (!prevSheet) {
        rawAdded.push(newSheet);
        continue;
      }

      // Compare same-named sheet structure
      const effectiveHeaderRow = entry?.headerRow ?? newSheet.detectedHeaderRow;
      const prevNormHeaders = prevSheet.headers.map(normalizeGstr1Header).filter(Boolean);
      const newNormHeaders = newSheet.columns.map((c) => c.normalizedHeader).filter(Boolean);

      const prevHeaderSet = new Set(prevNormHeaders);
      const newHeaderSet = new Set(newNormHeaders);

      const addedCols =
        prevNormHeaders.length > 0
          ? newSheet.columns
              .filter((c) => !prevHeaderSet.has(c.normalizedHeader))
              .map((c) => c.rawHeader)
          : [];
      const removedCols =
        prevNormHeaders.length > 0
          ? prevSheet.headers.filter((h) => !newHeaderSet.has(normalizeGstr1Header(h)))
          : [];

      const commonPrev = prevNormHeaders.filter((h) => newHeaderSet.has(h));
      const commonNew = newNormHeaders.filter((h) => prevHeaderSet.has(h));
      const reordered =
        commonPrev.length >= 2 &&
        commonPrev.length === commonNew.length &&
        commonPrev.some((h, idx) => commonNew[idx] !== h);

      const headerRowChanged =
        prevNormHeaders.length > 0 && effectiveHeaderRow !== prevSheet.headerRow;
      const visibilityChanged =
        Boolean(prevSheet.visibility) && prevSheet.visibility !== newSheet.visibility;

      if (
        headerRowChanged ||
        addedCols.length > 0 ||
        removedCols.length > 0 ||
        reordered ||
        visibilityChanged
      ) {
        const parts: string[] = [];
        if (headerRowChanged) {
          parts.push(`header row shifted from ${prevSheet.headerRow} to ${effectiveHeaderRow}`);
        }
        if (addedCols.length > 0) parts.push(`+${addedCols.length} added column(s)`);
        if (removedCols.length > 0) parts.push(`-${removedCols.length} removed column(s)`);
        if (reordered) parts.push('column order changed');
        if (visibilityChanged) {
          parts.push(`visibility changed (${prevSheet.visibility} → ${newSheet.visibility})`);
        }
        changedSheets.push({
          sheetName: newSheet.sheetName,
          status: 'changed',
          datasetKey: entry?.datasetKey,
          classification: entry?.classification,
          sampleRowCount: newSheet.sampleRowCount,
          headerRowBefore: prevSheet.headerRow,
          headerRowAfter: effectiveHeaderRow,
          addedColumns: addedCols,
          removedColumns: removedCols,
          reorderedColumns: reordered,
          visibilityBefore: prevSheet.visibility,
          visibilityAfter: newSheet.visibility,
          details: parts.join('; '),
        });
      }
    }

    for (const prevSheet of baseline.sheets) {
      if (!newByNorm.has(normalizeGstr1SheetName(prevSheet.sheetName))) {
        rawRemoved.push(prevSheet);
      }
    }

    const matchedAddedNames = new Set<string>();
    const matchedRemovedNames = new Set<string>();

    // Detect V2.0 single HSN -> V2.2+ split HSN(B2B) + HSN(B2C) (or reverse)
    const removedCombinedHsn = rawRemoved.find((r) => r.datasetKey === 'hsn_combined');
    const addedSplitHsn = rawAdded.filter((a) => {
      const ds = mappingByName.get(a.sheetName)?.datasetKey;
      return ds === 'hsn_b2b' || ds === 'hsn_b2c';
    });
    if (removedCombinedHsn && addedSplitHsn.length > 0) {
      matchedRemovedNames.add(removedCombinedHsn.sheetName);
      for (const s of addedSplitHsn) matchedAddedNames.add(s.sheetName);
      renamedOrSplitSheets.push({
        sheetName: addedSplitHsn.map((s) => s.sheetName).join(' + '),
        status: 'renamed_or_split',
        previousSheetName: removedCombinedHsn.sheetName,
        relatedSheetNames: addedSplitHsn.map((s) => s.sheetName),
        details: `Single HSN worksheet "${removedCombinedHsn.sheetName}" split into ${addedSplitHsn.map((s) => `"${s.sheetName}"`).join(' and ')}.`,
      });
    }

    const removedSplitHsn = rawRemoved.filter(
      (r) => r.datasetKey === 'hsn_b2b' || r.datasetKey === 'hsn_b2c'
    );
    const addedCombinedHsn = rawAdded.find(
      (a) => mappingByName.get(a.sheetName)?.datasetKey === 'hsn_combined'
    );
    if (removedSplitHsn.length > 0 && addedCombinedHsn) {
      matchedAddedNames.add(addedCombinedHsn.sheetName);
      for (const r of removedSplitHsn) matchedRemovedNames.add(r.sheetName);
      renamedOrSplitSheets.push({
        sheetName: addedCombinedHsn.sheetName,
        status: 'renamed_or_split',
        previousSheetName: removedSplitHsn.map((r) => r.sheetName).join(' + '),
        relatedSheetNames: removedSplitHsn.map((r) => r.sheetName),
        datasetKey: 'hsn_combined',
        details: `Split HSN worksheets (${removedSplitHsn.map((r) => `"${r.sheetName}"`).join(', ')}) consolidated into "${addedCombinedHsn.sheetName}".`,
      });
    }

    // Detect 1-to-1 renames via same mapped dataset OR high Jaccard header similarity (>= 0.55)
    for (const prevSheet of rawRemoved) {
      if (matchedRemovedNames.has(prevSheet.sheetName)) continue;
      let bestMatch: { sheet: Gstr1DiscoveredSheet; reason: string } | null = null;

      if (prevSheet.datasetKey) {
        const sameDataset = rawAdded.find(
          (a) =>
            !matchedAddedNames.has(a.sheetName) &&
            mappingByName.get(a.sheetName)?.datasetKey === prevSheet.datasetKey
        );
        if (sameDataset) {
          bestMatch = {
            sheet: sameDataset,
            reason: `Worksheet renamed from "${prevSheet.sheetName}" to "${sameDataset.sheetName}" (same dataset: ${prevSheet.datasetKey}).`,
          };
        }
      }

      if (!bestMatch && prevSheet.headers.length >= 3) {
        let topSim = 0;
        let topSheet: Gstr1DiscoveredSheet | null = null;
        for (const cand of rawAdded) {
          if (matchedAddedNames.has(cand.sheetName)) continue;
          const sim = jaccardHeaderSets(
            prevSheet.headers,
            cand.columns.map((c) => c.rawHeader)
          );
          if (sim > topSim) {
            topSim = sim;
            topSheet = cand;
          }
        }
        if (topSheet && topSim >= 0.55) {
          bestMatch = {
            sheet: topSheet,
            reason: `Possible rename from "${prevSheet.sheetName}" to "${topSheet.sheetName}" (${Math.round(topSim * 100)}% column header similarity; requires Admin confirmation).`,
          };
        }
      }

      if (bestMatch) {
        matchedRemovedNames.add(prevSheet.sheetName);
        matchedAddedNames.add(bestMatch.sheet.sheetName);
        const entry = mappingByName.get(bestMatch.sheet.sheetName);
        renamedOrSplitSheets.push({
          sheetName: bestMatch.sheet.sheetName,
          status: 'renamed_or_split',
          previousSheetName: prevSheet.sheetName,
          datasetKey: entry?.datasetKey,
          classification: entry?.classification,
          sampleRowCount: bestMatch.sheet.sampleRowCount,
          details: bestMatch.reason,
        });
      }
    }

    // Remaining genuinely added sheets
    for (const addSheet of rawAdded) {
      if (matchedAddedNames.has(addSheet.sheetName)) continue;
      const entry = mappingByName.get(addSheet.sheetName);
      const cls = entry?.classification ?? 'unmapped_new';
      const detailParts = [
        `New worksheet discovered (${addSheet.columns.length} columns, ${addSheet.sampleRowCount} sample row(s)).`,
      ];
      if (cls === 'unmapped_new') {
        detailParts.push('Requires explicit Master Admin review/acknowledgement.');
      } else if (cls === 'unsupported_preserve') {
        detailParts.push(entry?.enhancementReason || 'Preserved untouched.');
      } else if (entry?.datasetKey) {
        detailParts.push(`Auto-mapped to dataset "${entry.datasetKey}".`);
      }
      addedSheets.push({
        sheetName: addSheet.sheetName,
        status: 'added',
        datasetKey: entry?.datasetKey,
        classification: cls,
        sampleRowCount: addSheet.sampleRowCount,
        details: detailParts.join(' '),
      });
    }

    // Remaining genuinely removed sheets
    for (const remSheet of rawRemoved) {
      if (matchedRemovedNames.has(remSheet.sheetName)) continue;
      removedSheets.push({
        sheetName: remSheet.sheetName,
        status: 'removed',
        datasetKey: remSheet.datasetKey,
        classification: remSheet.classification,
        details: remSheet.datasetKey
          ? `Previously mapped worksheet "${remSheet.sheetName}" (${remSheet.datasetKey}) is absent in the uploaded workbook.`
          : `Worksheet "${remSheet.sheetName}" present in ${previousTemplate.version} is absent in the uploaded workbook.`,
      });
    }

    if (hsnModeBefore && hsnModeBefore !== val.hsnMode) {
      reportWarnings.push(
        `HSN mode changed from "${hsnModeBefore}" (${previousTemplate.version}) to "${val.hsnMode}".`
      );
    }
  } else {
    // First template upload (no active baseline) — still highlight any unmapped_new sheets in addedSheets
    for (const sheet of discovered.sheets) {
      const entry = mappingByName.get(sheet.sheetName);
      if (entry?.classification === 'unmapped_new') {
        addedSheets.push({
          sheetName: sheet.sheetName,
          status: 'added',
          classification: 'unmapped_new',
          sampleRowCount: sheet.sampleRowCount,
          details: `Unrecognized worksheet (${sheet.columns.length} columns, ${sheet.sampleRowCount} sample row(s)). Requires explicit Master Admin review/acknowledgement.`,
        });
      }
    }
  }

  const hasStructuralChanges =
    addedSheets.length > 0 ||
    removedSheets.length > 0 ||
    renamedOrSplitSheets.length > 0 ||
    changedSheets.length > 0;

  const readiness: Gstr1CompatibilityReport['readiness'] =
    val.errors.length > 0
      ? 'blocked'
      : hasStructuralChanges || reportWarnings.length > 0
        ? 'needs_review'
        : 'ready';

  return {
    ...(previousTemplate
      ? {
          comparedAgainstTemplateId: previousTemplate.id,
          comparedAgainstVersion: previousTemplate.version,
          comparedAgainstFilename: previousTemplate.filename,
        }
      : {}),
    generatedAt: new Date().toISOString(),
    ...(previousSheetCount !== undefined ? { previousSheetCount } : {}),
    newSheetCount: discovered.sheetCount,
    ...(hsnModeBefore ? { hsnModeBefore } : {}),
    hsnModeAfter: val.hsnMode,
    addedSheets,
    removedSheets,
    renamedOrSplitSheets,
    changedSheets,
    codeEnhancementNotices,
    readiness,
    blockers: val.errors,
    warnings: Array.from(new Set(reportWarnings)),
  };
}

export interface Gstr1DynamicDraftInspectionResult {
  discoveredSchema: Gstr1DiscoveredWorkbookSchema;
  mappingConfig: Gstr1TemplateMappingConfig;
  validation: Gstr1MappingValidationResult;
  compatibilityReport: Gstr1CompatibilityReport;
  validatedSheets: Gstr1TemplateSheetMeta[];
  allSheetNames: string[];
  detectedVersion: string;
}

/**
 * Inspects any uploaded official GSTR-1 .xlsx workbook dynamically without hardcoding sheet counts
 * or fixed sheet names, builds a non-destructive Draft mapping proposal, and generates a
 * Compatibility Report against the currently active template (if any).
 */
export async function inspectAndBuildDraftGstr1Template(
  buffer: Buffer,
  filename: string,
  activeTemplate?: Gstr1TemplateRecord | null
): Promise<Gstr1DynamicDraftInspectionResult> {
  if (!buffer || buffer.length < 100) {
    throw new Error('Uploaded file is empty or too small to be a valid Excel workbook (.xlsx).');
  }
  if (!hasXlsxZipSignature(buffer)) {
    throw new Error(
      `Uploaded file "${filename}" is not a valid .xlsx Excel workbook (missing ZIP/OOXML signature).`
    );
  }

  const discoveredSchema = await discoverGstr1WorkbookSchema(buffer, filename);
  if (discoveredSchema.sheetCount === 0) {
    throw new Error('Uploaded workbook contains no worksheets.');
  }

  const mappingConfig = proposeGstr1TemplateMapping(discoveredSchema);
  const validation = validateGstr1TemplateMapping(discoveredSchema, mappingConfig);
  const compatibilityReport = generateGstr1CompatibilityReport(
    discoveredSchema,
    mappingConfig,
    activeTemplate,
    validation
  );
  const validatedSheets = deriveLegacyValidatedSheets(discoveredSchema, mappingConfig);

  return {
    discoveredSchema,
    mappingConfig,
    validation,
    compatibilityReport,
    validatedSheets,
    allSheetNames: discoveredSchema.sheets.map((s) => s.sheetName),
    detectedVersion: discoveredSchema.detectedVersion,
  };
}

/**
 * Collects live column metadata for any sheet whose Admin-configured headerRow differs
 * from `discoveredSchema.detectedHeaderRow`, by reading the preserved original .xlsx binary.
 */
export async function collectOverriddenHeaderColumns(
  storedFilePath: string,
  templateLabel: string,
  discovered: Gstr1DiscoveredWorkbookSchema,
  mappingConfig: Gstr1TemplateMappingConfig
): Promise<Map<string, Gstr1DiscoveredColumn[]>> {
  const result = new Map<string, Gstr1DiscoveredColumn[]>();
  const discoveredByName = new Map(discovered.sheets.map((s) => [s.sheetName, s]));

  const overriddenEntries = (mappingConfig.sheets || []).filter((entry) => {
    const disc = discoveredByName.get(entry.sheetName);
    return disc && entry.headerRow !== disc.detectedHeaderRow;
  });

  if (overriddenEntries.length === 0) return result;

  const buffer = await readGstr1TemplateFile(storedFilePath, templateLabel);
  for (const entry of overriddenEntries) {
    const inspected = await reInspectGstr1WorksheetAtRow(buffer, entry.sheetName, entry.headerRow);
    result.set(entry.sheetName, inspected.columns);
  }
  return result;
}

/**
 * Resolves the effective mapping config for a template record, recovering cleanly if an
 * incomplete draft record is missing both `mappingConfig` and legacy `validatedSheets`.
 */
export function resolveTemplateMappingWithDraftRecovery(
  template: Gstr1TemplateRecord,
  discovered: Gstr1DiscoveredWorkbookSchema
): Gstr1TemplateMappingConfig {
  if (template.mappingConfig && template.mappingConfig.schemaVersion === 2) {
    return template.mappingConfig;
  }
  if (Array.isArray(template.validatedSheets) && template.validatedSheets.length > 0) {
    return normalizeLegacyTemplateToMappingConfig(template);
  }
  return proposeGstr1TemplateMapping(discovered);
}

export async function saveGstr1TemplateFile(params: {
  templateId: string;
  originalFilename: string;
  buffer: Buffer;
}): Promise<{ storedFilePath: string }> {
  await fs.mkdir(TEMPLATES_DIR, { recursive: true });
  const safeBase = path.basename(params.originalFilename).replace(/[^a-zA-Z0-9._-]/g, '_');
  const storedFilename = `${params.templateId}_${safeBase}`;
  const fullPath = resolveSafeStoragePath(TEMPLATES_DIR, storedFilename);
  const tmpPath = `${fullPath}.${process.pid}.${Date.now()}.tmp`;
  try {
    await fs.writeFile(tmpPath, params.buffer);
    await fs.rename(tmpPath, fullPath);
  } catch (err) {
    await fs.unlink(tmpPath).catch(() => {});
    throw err;
  }
  return {
    storedFilePath: path.relative(TEMPLATES_DIR, fullPath),
  };
}

export async function removeGstr1TemplateFileQuietly(storedFilePath: string): Promise<void> {
  if (!storedFilePath) return;
  try {
    const fullPath = resolveSafeStoragePath(TEMPLATES_DIR, storedFilePath);
    await fs.unlink(fullPath);
  } catch {
    // Ignore ENOENT or already-cleaned file during failure rollback
  }
}

/**
 * Removes orphaned `.tmp` files left behind by interrupted/SIGKILL template uploads or
 * GSTR-1 export writes. Never touches committed `.xlsx` binaries or database records.
 */
export async function cleanupStaleGstr1TempFiles(
  dirs: string[] = [TEMPLATES_DIR, EXPORTS_DIR]
): Promise<string[]> {
  const removed: string[] = [];

  const walk = async (dir: string): Promise<void> => {
    let entries;
    try {
      entries = await fs.readdir(dir, { withFileTypes: true });
    } catch {
      return;
    }
    for (const entry of entries) {
      const fullPath = path.join(dir, entry.name);
      if (entry.isDirectory()) {
        await walk(fullPath);
      } else if (entry.isFile() && entry.name.endsWith('.tmp')) {
        try {
          await fs.unlink(fullPath);
          removed.push(fullPath);
        } catch {
          // Best-effort cleanup
        }
      }
    }
  };

  for (const dir of dirs) {
    await walk(dir);
  }

  return removed;
}

export async function readGstr1TemplateFile(
  storedFilePath: string,
  templateLabel?: string
): Promise<Buffer> {
  const fullPath = resolveSafeStoragePath(TEMPLATES_DIR, storedFilePath);
  try {
    return await fs.readFile(fullPath);
  } catch (err) {
    const code = (err as NodeJS.ErrnoException)?.code;
    if (code === 'ENOENT') {
      const label = templateLabel ? ` (${templateLabel})` : '';
      throw new Error(
        `Active official GSTR-1 template file${label} is missing from server storage. Ask Master Admin to re-upload and activate the official template.`
      );
    }
    throw err;
  }
}
