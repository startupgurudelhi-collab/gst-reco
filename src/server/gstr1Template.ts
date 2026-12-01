import ExcelJS from 'exceljs';
import fs from 'fs/promises';
import path from 'path';
import type { Gstr1TemplateSheetMeta } from '../shared/types.ts';
import {
  hasXlsxZipSignature,
  inspectXlsxOoxmlStructure,
} from './gstr1OoxmlPatcher.ts';
import { resolveSafeStoragePath, TEMPLATES_DIR } from './storage.ts';

export { hasXlsxZipSignature };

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

function normHeader(raw: string): string {
  return raw
    .toLowerCase()
    .replace(/[\r\n]+/g, ' ')
    .replace(/[^a-z0-9/%]+/g, ' ')
    .replace(/\s+/g, ' ')
    .trim();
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
  // Trim trailing empty cells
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
 * Validates an uploaded official GSTR-1 Excel workbook (.xlsx) without modifying it.
 * Rejects corrupted files, missing required worksheets, or missing mandatory column headers.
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

  // Extract version label from filename if present (e.g. V2.0, V2.2)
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

    // Scan Rows 4 first (official GSTN header row), then fallback to Rows 1..6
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

  // Check if HSN sheet includes Rate column (V2.0+ feature)
  const hsnMeta = validatedSheets.find((s) => s.logicalKey === 'hsn');
  if (hsnMeta) {
    const hasRateCol = hsnMeta.headers.some((h) => /^rate(?:\s*%)?$/i.test(normHeader(h)));
    if (!hasRateCol) {
      warnings.push(
        `Worksheet "${hsnMeta.sheetName}" does not contain a "Rate" column; HSN rows will still be grouped by HSN, Description, UQC, and Rate, with values written to matching columns.`
      );
    }
  }

  // Check if CDNR includes official Reverse Charge and Note Supply Type columns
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

export async function saveGstr1TemplateFile(params: {
  templateId: string;
  originalFilename: string;
  buffer: Buffer;
}): Promise<{ storedFilePath: string }> {
  await fs.mkdir(TEMPLATES_DIR, { recursive: true });
  const safeBase = path.basename(params.originalFilename).replace(/[^a-zA-Z0-9._-]/g, '_');
  const storedFilename = `${params.templateId}_${safeBase}`;
  const fullPath = resolveSafeStoragePath(TEMPLATES_DIR, storedFilename);
  await fs.writeFile(fullPath, params.buffer);
  return {
    storedFilePath: path.relative(TEMPLATES_DIR, fullPath),
  };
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
