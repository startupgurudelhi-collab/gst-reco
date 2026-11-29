import crypto from 'crypto';
import { parse as parseCsv } from 'csv-parse/sync';
import Decimal from 'decimal.js';
import ExcelJS from 'exceljs';
import fs from 'fs/promises';
import path from 'path';
import type {
  BookInvoiceSummary,
  ImsInvoiceRecord,
  PortalSourceFormat,
  ReconciliationResultRow,
  ReconciliationStatus,
  ReconciliationSummaryCounts,
} from '../shared/types.ts';
import {
  d,
  fmt2,
  normalizeDate,
  normalizeInvoiceNumber,
} from '../shared/gstValidator.ts';
import { EXPORTS_DIR, resolveSafeStoragePath } from './storage.ts';

function normalizeHeaderKey(raw: string): string {
  return (raw || '')
    .replace(/^\uFEFF/, '')
    .replace(/\r?\n/g, ' ')
    .replace(/\(\s*(?:₹|rs\.?|inr)\s*\)/gi, '')
    .replace(/₹/g, '')
    .trim()
    .toLowerCase()
    .replace(/\s+/g, ' ');
}

function normalizeGstinKey(raw: string): string {
  return (raw || '').trim().toUpperCase().replace(/\s+/g, '');
}

function getCellText(cellValue: ExcelJS.CellValue): string {
  if (cellValue === null || cellValue === undefined) return '';
  if (cellValue instanceof Date) {
    const y = cellValue.getUTCFullYear();
    const m = String(cellValue.getUTCMonth() + 1).padStart(2, '0');
    const day = String(cellValue.getUTCDate()).padStart(2, '0');
    return `${y}-${m}-${day}`;
  }
  if (typeof cellValue === 'object') {
    if ('result' in cellValue && cellValue.result !== undefined && cellValue.result !== null) {
      return getCellText(cellValue.result as ExcelJS.CellValue);
    }
    if ('text' in cellValue && typeof cellValue.text === 'string') {
      return cellValue.text;
    }
    if ('richText' in cellValue && Array.isArray(cellValue.richText)) {
      return cellValue.richText.map((r) => r.text).join('');
    }
  }
  return String(cellValue);
}

export async function parsePurchaseRegisterExcel(buffer: Buffer): Promise<BookInvoiceSummary[]> {
  const workbook = new ExcelJS.Workbook();
  await workbook.xlsx.load(buffer as unknown as ArrayBuffer);
  const sheet = workbook.worksheets[0];
  if (!sheet) {
    throw new Error('Purchase Register Excel workbook has no worksheets.');
  }

  let headerRowIdx = -1;
  let colMap: Record<string, number> = {};

  sheet.eachRow((row, rowNumber) => {
    if (headerRowIdx !== -1) return;
    const values: string[] = [];
    row.eachCell({ includeEmpty: true }, (cell, colNumber) => {
      values[colNumber] = normalizeHeaderKey(getCellText(cell.value));
    });
    const hasInvoiceNo = values.some((v) => v === 'invoice no' || v === 'invoice number');
    const hasGstNo = values.some((v) => v === 'gst no' || v === 'gstin' || v === 'gstin of supplier');
    if (hasInvoiceNo && hasGstNo) {
      headerRowIdx = rowNumber;
      values.forEach((h, idx) => {
        if (!h) return;
        // Handle duplicate 'gst %' headers sequentially; keep first occurrence or specific named columns
        if (!(h in colMap)) {
          colMap[h] = idx;
        }
      });
    }
  });

  if (headerRowIdx === -1) {
    throw new Error(
      'Could not locate Purchase Register header row (expected columns such as Date, GST No, Name of Supplier, Invoice No, Taxable Value, CGST, SGST, IGST, Inv. Value).'
    );
  }

  const getCol = (...aliases: string[]): number | undefined => {
    for (const a of aliases) {
      if (a in colMap) return colMap[a];
    }
    return undefined;
  };

  const cDate = getCol('date', 'invoice date');
  const cGstin = getCol('gst no', 'gstin', 'gstin of supplier');
  const cSupplier = getCol('name of supplier', 'supplier name', 'party name', 'trade/legal name');
  const cInvNo = getCol('invoice no', 'invoice number');
  const cTaxable = getCol('taxable value');
  const cCgst = getCol('cgst', 'central tax');
  const cSgst = getCol('sgst', 'state/ut tax', 'state tax');
  const cIgst = getCol('igst', 'integrated tax');
  const cCess = getCol('cess');
  const cInvVal = getCol('inv. value', 'inv value', 'invoice value');

  if (!cGstin || !cInvNo || !cTaxable) {
    throw new Error('Purchase Register Excel is missing required columns (GST No, Invoice No, Taxable Value).');
  }

  // Group item-level rows by (supplierGstin, normalizedInvoiceNo)
  // Note: If the same supplier + invoice appears in non-contiguous blocks, track separate occurrences to detect duplicates!
  const grouped: BookInvoiceSummary[] = [];
  const activeMap = new Map<string, number>();

  for (let r = headerRowIdx + 1; r <= sheet.rowCount; r++) {
    const row = sheet.getRow(r);
    const rawInvNo = getCellText(row.getCell(cInvNo).value).trim();
    const rawGstin = normalizeGstinKey(getCellText(row.getCell(cGstin).value));
    if (!rawInvNo && !rawGstin) continue;

    const normInv = normalizeInvoiceNumber(rawInvNo);
    const invDate = cDate ? normalizeDate(getCellText(row.getCell(cDate).value)) : '';
    const supplierName = cSupplier ? getCellText(row.getCell(cSupplier).value).trim() : '';
    const taxable = cTaxable ? d(getCellText(row.getCell(cTaxable).value)) : new Decimal(0);
    const cgst = cCgst ? d(getCellText(row.getCell(cCgst).value)) : new Decimal(0);
    const sgst = cSgst ? d(getCellText(row.getCell(cSgst).value)) : new Decimal(0);
    const igst = cIgst ? d(getCellText(row.getCell(cIgst).value)) : new Decimal(0);
    const cess = cCess ? d(getCellText(row.getCell(cCess).value)) : new Decimal(0);
    const invVal = cInvVal ? d(getCellText(row.getCell(cInvVal).value)) : taxable.plus(cgst).plus(sgst).plus(igst).plus(cess);

    const key = `${rawGstin}::${normInv}`;
    const existingIdx = activeMap.get(key);

    if (existingIdx !== undefined) {
      const target = grouped[existingIdx];
      // Check if contiguous item rows (e.g. multi-item invoice) vs separate duplicate invoice block
      const lastRow = target.rowNumbers[target.rowNumbers.length - 1];
      if (r === lastRow + 1) {
        target.taxableValue = fmt2(d(target.taxableValue).plus(taxable));
        target.cgst = fmt2(d(target.cgst).plus(cgst));
        target.sgst = fmt2(d(target.sgst).plus(sgst));
        target.igst = fmt2(d(target.igst).plus(igst));
        target.cess = fmt2(d(target.cess).plus(cess));
        // Inv. Value is invoice-level repeated across rows; take max / latest
        if (invVal.gt(d(target.invoiceValue))) {
          target.invoiceValue = fmt2(invVal);
        }
        target.rowNumbers.push(r);
        continue;
      }
    }

    const entry: BookInvoiceSummary = {
      key,
      supplierGstin: rawGstin,
      supplierName,
      invoiceNumber: rawInvNo,
      normalizedInvoiceNo: normInv,
      invoiceDate: invDate,
      taxableValue: fmt2(taxable),
      cgst: fmt2(cgst),
      sgst: fmt2(sgst),
      igst: fmt2(igst),
      cess: fmt2(cess),
      invoiceValue: fmt2(invVal),
      rowNumbers: [r],
    };
    activeMap.set(key, grouped.length);
    grouped.push(entry);
  }

  return grouped;
}

const PORTAL_SUPPLIER_GSTIN_HEADERS = ['gstin of supplier', 'supplier gstin', 'gstin'];
const PORTAL_INVOICE_NO_HEADERS = ['invoice number', 'invoice no', 'doc no'];
const PORTAL_FINANCIAL_HEADERS = [
  'invoice value',
  'inv. value',
  'inv value',
  'invoice amount',
  'total invoice value',
  'taxable value',
  'taxable amount',
  'integrated tax',
  'igst',
  'central tax',
  'cgst',
  'state/ut tax',
  'state tax',
  'sgst',
];

function hasAnyHeader(headers: string[], candidates: string[]): boolean {
  return candidates.some((c) => headers.includes(c));
}

function isBannerRow(cells: string[]): boolean {
  const nonEmpty = cells.filter(Boolean);
  if (nonEmpty.length === 0) return true;
  const unique = new Set(nonEmpty);
  // Merged full-width title banners repeat a single string across many columns
  return unique.size === 1 && nonEmpty.length >= 3;
}

function detectPortalFormat(
  headers: string[],
  bannerText: string,
  filename: string
): PortalSourceFormat {
  const gstr2bHeaderHints = [
    'itc availability',
    'gstr-1/1a/iff/gstr-5 period',
    'gstr-1/1a/iff/gstr-5 filing date',
    'supply attract reverse charge',
    'applicable % of tax rate',
  ];
  if (gstr2bHeaderHints.some((h) => headers.includes(h))) {
    return 'GSTR-2B';
  }
  const imsHeaderHints = [
    'source return period',
    'source filing status',
    'filing frequency of supplier',
    'ims status',
    'ims action',
  ];
  if (imsHeaderHints.some((h) => headers.includes(h))) {
    return 'IMS';
  }
  const combined = `${bannerText} ${filename}`.toLowerCase();
  if (combined.includes('gstr-2b') || combined.includes('gstr2b')) {
    return 'GSTR-2B';
  }
  return 'IMS';
}

function mapRawPortalRow(
  record: Record<string, string>,
  rowNumber: number,
  portalFormat: PortalSourceFormat
): ImsInvoiceRecord | null {
  const get = (...keys: string[]): string => {
    for (const k of keys) {
      const val = record[k];
      if (val !== undefined && String(val).trim() !== '') return String(val).trim();
    }
    return '';
  };

  const supplierGstin = normalizeGstinKey(
    get('gstin of supplier', 'supplier gstin', 'gstin')
  );
  const invoiceNumber = get('invoice number', 'invoice no', 'doc no');
  if (!supplierGstin && !invoiceNumber) return null;

  // Skip accidental repeated header rows or footer total summary rows
  const gstinUpper = supplierGstin.toUpperCase();
  const invUpper = invoiceNumber.toUpperCase();
  if (
    gstinUpper === 'TOTAL' ||
    gstinUpper === 'GRANDTOTAL' ||
    gstinUpper === 'GSTINOFSUPPLIER' ||
    invUpper === 'TOTAL' ||
    invUpper === 'INVOICE NUMBER' ||
    (!invoiceNumber && gstinUpper.length !== 15)
  ) {
    return null;
  }

  const normalizedInvoiceNo = normalizeInvoiceNumber(invoiceNumber);
  const taxableDec = d(get('taxable value', 'taxable amount'));
  const igstDec = d(get('integrated tax', 'igst', 'integrated tax amount'));
  const cgstDec = d(get('central tax', 'cgst', 'central tax amount'));
  const sgstDec = d(get('state/ut tax', 'state tax', 'sgst', 'sgst/utgst', 'ut tax', 'state/ut tax amount'));
  const cessDec = d(get('cess', 'cess amount'));
  const rawInvVal = get(
    'invoice value',
    'inv. value',
    'inv value',
    'invoice amount',
    'total invoice value'
  );
  const invoiceValueDec = d(rawInvVal);

  const imsActionStatus =
    portalFormat === 'IMS' ? get('status', 'ims status', 'ims action') : '';
  const itcAvailability = get('itc availability');
  const reverseCharge = get('supply attract reverse charge', 'reverse charge');

  return {
    key: `${supplierGstin}::${normalizedInvoiceNo}`,
    portalFormat,
    supplierGstin,
    tradeName: get(
      'trade/legal name',
      'trade name',
      'legal name',
      'name of supplier',
      'supplier name'
    ),
    invoiceNumber,
    normalizedInvoiceNo,
    invoiceType: get('invoice type', 'doc type') || 'Regular',
    invoiceDate: normalizeDate(get('invoice date', 'date')),
    invoiceValue: fmt2(invoiceValueDec),
    status: imsActionStatus,
    itcAvailability: itcAvailability || undefined,
    reverseCharge: reverseCharge || undefined,
    placeOfSupply: get('place of supply', 'pos'),
    taxableValue: fmt2(taxableDec),
    integratedTax: fmt2(igstDec),
    centralTax: fmt2(cgstDec),
    stateTax: fmt2(sgstDec),
    cess: fmt2(cessDec),
    remarks: get('remarks', 'reason'),
    source: get('source'),
    sourceReturnPeriod: get(
      'source return period',
      'gstr-1/1a/iff/gstr-5 period',
      'return period'
    ),
    sourceFilingStatus: get('source filing status', 'filing status'),
    sourceReturnFilingDate: get(
      'source return filing date',
      'gstr-1/1a/iff/gstr-5 filing date',
      'filing date'
    ),
    filingFrequency: get('filing frequency of supplier', 'filing frequency'),
    rowNumber,
  };
}

function assertFinancialHeadersMapped(headers: string[], contextLabel: string): void {
  const hasValueCol = hasAnyHeader(headers, [
    'invoice value',
    'inv. value',
    'inv value',
    'invoice amount',
    'total invoice value',
    'taxable value',
    'taxable amount',
  ]);
  const hasTaxCol = hasAnyHeader(headers, [
    'integrated tax',
    'igst',
    'central tax',
    'cgst',
    'state/ut tax',
    'state tax',
    'sgst',
  ]);
  if (!hasValueCol || !hasTaxCol) {
    throw new Error(
      `Could not map financial/tax columns in ${contextLabel} (expected Invoice Value / Taxable Value and Integrated/Central/State Tax headers).`
    );
  }
}

function getOrderedCandidateWorksheets(workbook: ExcelJS.Workbook): ExcelJS.Worksheet[] {
  const sheets = [...workbook.worksheets];
  const scoreSheet = (ws: ExcelJS.Worksheet): number => {
    const name = ws.name.trim().toLowerCase();
    if (name === 'b2b') return 0;
    if (name.includes('ims')) return 1;
    if (name.startsWith('b2b') && !name.includes('cdnr') && !name.includes('a')) return 2;
    if (name.includes('read me') || name.includes('readme') || name.includes('itc')) return 50;
    return 10;
  };
  return sheets.sort((a, b) => scoreSheet(a) - scoreSheet(b));
}

export async function parsePortalFile(
  buffer: Buffer,
  filename: string
): Promise<{ portalFormat: PortalSourceFormat; records: ImsInvoiceRecord[] }> {
  const ext = path.extname(filename).toLowerCase();

  if (ext === '.csv') {
    const text = buffer.toString('utf8');
    const rawRows = parseCsv(text, {
      relax_column_count: true,
      skip_empty_lines: true,
      trim: true,
    }) as string[][];

    // Find the header row (handles GST portal banner lines like "Goods and Services Tax - IMS" / "GSTR-2B")
    let headerIdx = -1;
    let effectiveHeaders: string[] = [];
    for (let i = 0; i < Math.min(rawRows.length, 20); i++) {
      const currentCells = rawRows[i].map(normalizeHeaderKey);
      const prevCells = i > 0 ? rawRows[i - 1].map(normalizeHeaderKey) : [];
      const prevFallback = isBannerRow(prevCells) ? [] : prevCells;
      const merged = currentCells.map((h, idx) => h || prevFallback[idx] || '');
      if (
        hasAnyHeader(merged, PORTAL_SUPPLIER_GSTIN_HEADERS) &&
        hasAnyHeader(merged, PORTAL_INVOICE_NO_HEADERS) &&
        hasAnyHeader(merged, PORTAL_FINANCIAL_HEADERS)
      ) {
        headerIdx = i;
        effectiveHeaders = merged;
        break;
      }
    }

    if (headerIdx === -1) {
      throw new Error(
        'Could not locate GST Portal IMS / GSTR-2B header row in CSV (expected "GSTIN of Supplier", "Invoice Number", and taxable/tax value columns).'
      );
    }

    assertFinancialHeadersMapped(effectiveHeaders, 'CSV portal file');
    const bannerText = rawRows
      .slice(0, headerIdx)
      .flat()
      .join(' ');
    const portalFormat = detectPortalFormat(effectiveHeaders, bannerText, filename);

    const colIndexByHeader: Record<string, number> = {};
    effectiveHeaders.forEach((h, idx) => {
      if (h && !(h in colIndexByHeader)) {
        colIndexByHeader[h] = idx;
      }
    });

    const records: ImsInvoiceRecord[] = [];
    for (let r = headerIdx + 1; r < rawRows.length; r++) {
      const cells = rawRows[r];
      const obj: Record<string, string> = {};
      for (const [h, idx] of Object.entries(colIndexByHeader)) {
        obj[h] = cells[idx] ?? '';
      }
      const mapped = mapRawPortalRow(obj, r + 1, portalFormat);
      if (mapped) records.push(mapped);
    }

    return { portalFormat, records };
  }

  // XLSX / XLS via ExcelJS (supports single-sheet IMS/GSTR-2B exports and multi-sheet GSTR-2B workbooks)
  const workbook = new ExcelJS.Workbook();
  await workbook.xlsx.load(buffer as unknown as ArrayBuffer);
  if (workbook.worksheets.length === 0) {
    throw new Error('GST Portal Excel workbook has no worksheets.');
  }

  let matchedSheet: ExcelJS.Worksheet | null = null;
  let headerRowIdx = -1;
  let effectiveHeaders: string[] = [];
  let bannerText = '';

  const candidateSheets = getOrderedCandidateWorksheets(workbook);
  for (const sheet of candidateSheets) {
    const maxScanRow = Math.min(sheet.rowCount, 25);
    const scannedRows = new Map<number, string[]>();
    const maxCols = Math.max(sheet.columnCount, 1);

    for (let r = 1; r <= maxScanRow; r++) {
      const row = sheet.getRow(r);
      const cells: string[] = [];
      for (let c = 1; c <= maxCols; c++) {
        cells[c] = normalizeHeaderKey(getCellText(row.getCell(c).value));
      }
      scannedRows.set(r, cells);
    }

    for (let r = 1; r <= maxScanRow; r++) {
      const currentCells = scannedRows.get(r) || [];
      const prevCells = r > 1 ? scannedRows.get(r - 1) || [] : [];
      const prevFallback = isBannerRow(prevCells) ? [] : prevCells;
      const merged: string[] = [];
      const width = Math.max(currentCells.length, prevFallback.length);
      for (let c = 1; c < width; c++) {
        merged[c] = currentCells[c] || prevFallback[c] || '';
      }

      if (
        hasAnyHeader(merged, PORTAL_SUPPLIER_GSTIN_HEADERS) &&
        hasAnyHeader(merged, PORTAL_INVOICE_NO_HEADERS) &&
        hasAnyHeader(merged, PORTAL_FINANCIAL_HEADERS)
      ) {
        matchedSheet = sheet;
        headerRowIdx = r;
        effectiveHeaders = merged;
        const bannerParts: string[] = [];
        for (let br = 1; br < r; br++) {
          bannerParts.push(...(scannedRows.get(br) || []).filter(Boolean));
        }
        bannerText = bannerParts.join(' ');
        break;
      }
    }

    if (matchedSheet) break;
  }

  if (!matchedSheet || headerRowIdx === -1) {
    throw new Error(
      'Could not locate GST Portal IMS / GSTR-2B B2B header row in Excel (expected "GSTIN of Supplier", "Invoice Number", and taxable/tax value columns).'
    );
  }

  assertFinancialHeadersMapped(effectiveHeaders, `Excel sheet "${matchedSheet.name}"`);
  const portalFormat = detectPortalFormat(effectiveHeaders, bannerText, filename);

  const colIndexByHeader: Record<string, number> = {};
  effectiveHeaders.forEach((h, colIdx) => {
    if (h && !(h in colIndexByHeader)) {
      colIndexByHeader[h] = colIdx;
    }
  });

  const records: ImsInvoiceRecord[] = [];
  for (let r = headerRowIdx + 1; r <= matchedSheet.rowCount; r++) {
    const row = matchedSheet.getRow(r);
    const obj: Record<string, string> = {};
    for (const [h, colIdx] of Object.entries(colIndexByHeader)) {
      obj[h] = getCellText(row.getCell(colIdx).value);
    }
    const mapped = mapRawPortalRow(obj, r, portalFormat);
    if (mapped) records.push(mapped);
  }

  return { portalFormat, records };
}

export async function parseImsFile(buffer: Buffer, filename: string): Promise<ImsInvoiceRecord[]> {
  const { records } = await parsePortalFile(buffer, filename);
  return records;
}

/**
 * Safe invoice number normalization for matching:
 * - Trims leading/trailing whitespace and normalizes letter case (uppercase)
 * - Strips harmless "INV NO:" / "BILL NO:" / "INV " label prefixes
 * - Normalizes runs of separators/spaces into a single canonical "/" separator
 *   while preserving segment boundaries (so "29/326-27" !== "293/26-27" and "293/26-27" !== "294/26-27").
 */
export function safeNormalizeInvoiceNoForMatch(
  rawInvoiceNumber: string | undefined | null,
  fallbackNormalized?: string
): string {
  const source = (rawInvoiceNumber || fallbackNormalized || '')
    .trim()
    .toUpperCase()
    .replace(/^(?:INVOICE|INV\.?|BILL)\s*NO\.?\s*[:#-]?\s*/i, '');
  if (!source) return '';
  return source
    .replace(/[\s/\-_.,\\]+/g, '/')
    .replace(/^\/+|\/+$/g, '');
}

/**
 * Secondary safe normalization that strips leading zeros inside numeric tokens
 * while preserving all alphanumeric segment boundaries (e.g. "00476" -> "476",
 * "0293/26-27" -> "293/26/27", while keeping "293/26-27" !== "294/26-27").
 */
function stripLeadingZerosPerSegment(safeNormInv: string): string {
  if (!safeNormInv) return '';
  return safeNormInv
    .split('/')
    .map((segment) => segment.replace(/(?:^|(?<=\D))0+(?=\d)/g, ''))
    .join('/');
}

function buildSafeMatchKey(gstin: string, invoiceNumber: string, fallbackNormalized: string): string {
  const normGstin = normalizeGstinKey(gstin);
  const safeInv = safeNormalizeInvoiceNoForMatch(invoiceNumber, fallbackNormalized);
  return `${normGstin}::${safeInv}`;
}

export function reconcileBooksVsIms(
  books: BookInvoiceSummary[],
  ims: ImsInvoiceRecord[]
): { summary: ReconciliationSummaryCounts; rows: ReconciliationResultRow[] } {
  const VALUE_TOLERANCE = new Decimal('1.00');
  const results: ReconciliationResultRow[] = [];
  const portalLabel = ims.some((r) => r.portalFormat === 'GSTR-2B') ? 'GSTR-2B' : 'IMS';

  const bookSafeKeys = books.map((b) =>
    buildSafeMatchKey(b.supplierGstin, b.invoiceNumber, b.normalizedInvoiceNo)
  );
  const imsSafeKeys = ims.map((im) =>
    buildSafeMatchKey(im.supplierGstin, im.invoiceNumber, im.normalizedInvoiceNo)
  );

  // Count safe match key occurrences to detect duplicates
  const bookKeyCount = new Map<string, number>();
  for (const key of bookSafeKeys) {
    bookKeyCount.set(key, (bookKeyCount.get(key) ?? 0) + 1);
  }
  const imsKeyCount = new Map<string, number>();
  for (const key of imsSafeKeys) {
    imsKeyCount.set(key, (imsKeyCount.get(key) ?? 0) + 1);
  }

  const matchedBookIdx = new Set<number>();
  const matchedImsIdx = new Set<number>();

  // 1. Flag duplicates first so uncertain duplicate records are never auto-classified as Exact Match
  books.forEach((b, bIdx) => {
    const bKey = bookSafeKeys[bIdx];
    if ((bookKeyCount.get(bKey) ?? 0) > 1) {
      matchedBookIdx.add(bIdx);
      results.push({
        id: crypto.randomUUID(),
        status: 'Duplicate',
        matchScore: 0,
        reason: `Duplicate invoice "${b.invoiceNumber}" for GSTIN ${b.supplierGstin} appears ${bookKeyCount.get(bKey)} times in Books.`,
        supplierGstin: b.supplierGstin,
        supplierName: b.supplierName,
        invoiceNumber: b.invoiceNumber,
        bookRecord: b,
        diffTaxable: '0.00',
        diffCgst: '0.00',
        diffSgst: '0.00',
        diffIgst: '0.00',
        diffCess: '0.00',
        diffInvoiceValue: '0.00',
      });
    }
  });

  ims.forEach((im, iIdx) => {
    const iKey = imsSafeKeys[iIdx];
    if ((imsKeyCount.get(iKey) ?? 0) > 1) {
      matchedImsIdx.add(iIdx);
      results.push({
        id: crypto.randomUUID(),
        status: 'Duplicate',
        matchScore: 0,
        reason: `Duplicate invoice "${im.invoiceNumber}" for GSTIN ${im.supplierGstin} appears ${imsKeyCount.get(iKey)} times in ${portalLabel}.`,
        supplierGstin: im.supplierGstin,
        supplierName: im.tradeName,
        invoiceNumber: im.invoiceNumber,
        imsRecord: im,
        diffTaxable: '0.00',
        diffCgst: '0.00',
        diffSgst: '0.00',
        diffIgst: '0.00',
        diffCess: '0.00',
        diffInvoiceValue: '0.00',
      });
    }
  });

  // 2. Exact Key Match: (Supplier GSTIN + Safe Normalized Invoice No)
  books.forEach((b, bIdx) => {
    if (matchedBookIdx.has(bIdx)) return;
    const bKey = bookSafeKeys[bIdx];

    const iIdx = ims.findIndex((_, idx) => !matchedImsIdx.has(idx) && imsSafeKeys[idx] === bKey);
    if (iIdx === -1) return;

    const im = ims[iIdx];
    matchedBookIdx.add(bIdx);
    matchedImsIdx.add(iIdx);

    const diffTaxable = d(b.taxableValue).minus(d(im.taxableValue));
    const diffCgst = d(b.cgst).minus(d(im.centralTax));
    const diffSgst = d(b.sgst).minus(d(im.stateTax));
    const diffIgst = d(b.igst).minus(d(im.integratedTax));
    const diffCess = d(b.cess).minus(d(im.cess));
    const diffInvVal = d(b.invoiceValue).minus(d(im.invoiceValue));

    const totalGstBooks = d(b.cgst).plus(d(b.sgst)).plus(d(b.igst)).plus(d(b.cess));
    const totalGstIms = d(im.centralTax).plus(d(im.stateTax)).plus(d(im.integratedTax)).plus(d(im.cess));
    const diffTotalGst = totalGstBooks.minus(totalGstIms);

    const dateMatches = Boolean(b.invoiceDate && im.invoiceDate && b.invoiceDate === im.invoiceDate);
    const taxableMatches = diffTaxable.abs().lte(VALUE_TOLERANCE);
    const invValMatches = diffInvVal.abs().lte(VALUE_TOLERANCE);
    const gstMatches =
      diffCgst.abs().lte(VALUE_TOLERANCE) &&
      diffSgst.abs().lte(VALUE_TOLERANCE) &&
      diffIgst.abs().lte(VALUE_TOLERANCE) &&
      diffCess.abs().lte(VALUE_TOLERANCE);

    let status: ReconciliationStatus;
    let reason: string;
    let score = 100;

    if (dateMatches && taxableMatches && invValMatches && gstMatches) {
      status = 'Exact Match';
      reason = `GSTIN, Invoice No, Date, Taxable Value, GST breakdown, and Invoice Value all match against ${portalLabel}.`;
    } else if (!gstMatches) {
      status = 'GST Mismatch';
      score = 75;
      const headMismatchNote = diffTotalGst.abs().lte(VALUE_TOLERANCE)
        ? ' (tax head mismatch between CGST/SGST and IGST)'
        : '';
      const valNote =
        !taxableMatches || !invValMatches
          ? `; Invoice Value Books ₹${b.invoiceValue} vs ${portalLabel} ₹${im.invoiceValue}`
          : '';
      reason = `GST amounts differ${headMismatchNote} (Books GST ₹${fmt2(totalGstBooks)} vs ${portalLabel} GST ₹${fmt2(totalGstIms)}; Δ ₹${fmt2(diffTotalGst)}${valNote}).`;
    } else if (!taxableMatches || !invValMatches) {
      status = 'Value Mismatch';
      score = 75;
      reason = `Taxable/Invoice value differs (Books ₹${b.invoiceValue} vs ${portalLabel} ₹${im.invoiceValue}; Δ ₹${fmt2(diffInvVal)}).`;
    } else {
      status = 'Date Mismatch';
      score = 85;
      reason = `Invoice Date differs (Books ${b.invoiceDate || 'blank'} vs ${portalLabel} ${im.invoiceDate || 'blank'}).`;
    }

    results.push({
      id: crypto.randomUUID(),
      status,
      matchScore: score,
      reason,
      supplierGstin: b.supplierGstin,
      supplierName: b.supplierName || im.tradeName,
      invoiceNumber: b.invoiceNumber,
      bookRecord: b,
      imsRecord: im,
      diffTaxable: fmt2(diffTaxable),
      diffCgst: fmt2(diffCgst),
      diffSgst: fmt2(diffSgst),
      diffIgst: fmt2(diffIgst),
      diffCess: fmt2(diffCess),
      diffInvoiceValue: fmt2(diffInvVal),
    });
  });

  // 3. Possible Match (Strict: same Supplier GSTIN + identical invoice identifier after safe secondary normalization ONLY:
  //    leading-zero normalization on numeric segments OR single-sided separator omission.
  //    Never matches different invoice numbers based on identical date/amounts or fuzzy suffix similarity.)
  books.forEach((b, bIdx) => {
    if (matchedBookIdx.has(bIdx)) return;

    const bGstin = normalizeGstinKey(b.supplierGstin);
    const bSafeInv = safeNormalizeInvoiceNoForMatch(b.invoiceNumber, b.normalizedInvoiceNo);
    const bZeroInv = stripLeadingZerosPerSegment(bSafeInv);
    const bHasSep = bSafeInv.includes('/');
    const bCompactInv = bSafeInv.replace(/\//g, '');

    if (!bGstin || !bSafeInv) return;

    let bestIIdx = -1;
    let bestScore = 0;
    let bestReason = '';

    ims.forEach((im, iIdx) => {
      if (matchedImsIdx.has(iIdx)) return;
      if (normalizeGstinKey(im.supplierGstin) !== bGstin) return;

      const iSafeInv = safeNormalizeInvoiceNoForMatch(im.invoiceNumber, im.normalizedInvoiceNo);
      if (!iSafeInv) return;

      const iZeroInv = stripLeadingZerosPerSegment(iSafeInv);
      const iHasSep = iSafeInv.includes('/');
      const iCompactInv = iSafeInv.replace(/\//g, '');

      const matchedByLeadingZeros = Boolean(bZeroInv && bZeroInv === iZeroInv);
      const matchedBySeparatorOmission = Boolean(
        bHasSep !== iHasSep && bCompactInv && bCompactInv === iCompactInv
      );

      if (!matchedByLeadingZeros && !matchedBySeparatorOmission) return;

      const normNote = matchedByLeadingZeros
        ? 'safe leading-zero normalization'
        : 'safe separator normalization';

      const diffTaxable = d(b.taxableValue).minus(d(im.taxableValue));
      const diffInvVal = d(b.invoiceValue).minus(d(im.invoiceValue));
      const diffCgst = d(b.cgst).minus(d(im.centralTax));
      const diffSgst = d(b.sgst).minus(d(im.stateTax));
      const diffIgst = d(b.igst).minus(d(im.integratedTax));
      const diffCess = d(b.cess).minus(d(im.cess));

      const dateMatches = Boolean(b.invoiceDate && im.invoiceDate && b.invoiceDate === im.invoiceDate);
      const amountsMatch =
        diffTaxable.abs().lte(VALUE_TOLERANCE) &&
        diffInvVal.abs().lte(VALUE_TOLERANCE) &&
        diffCgst.abs().lte(VALUE_TOLERANCE) &&
        diffSgst.abs().lte(VALUE_TOLERANCE) &&
        diffIgst.abs().lte(VALUE_TOLERANCE) &&
        diffCess.abs().lte(VALUE_TOLERANCE);

      const score = 70 + (amountsMatch ? 15 : 0) + (dateMatches ? 5 : 0);
      const fieldNotes: string[] = [];
      if (!amountsMatch) fieldNotes.push('taxable/tax/total amounts differ');
      if (!dateMatches) fieldNotes.push('invoice dates differ');
      const fieldSuffix =
        fieldNotes.length > 0
          ? `; ${fieldNotes.join(' and ')}`
          : '; date and financial amounts match';

      if (score > bestScore) {
        bestScore = score;
        bestIIdx = iIdx;
        bestReason = `Possible match for same GSTIN via ${normNote} (Books "${b.invoiceNumber}" vs ${portalLabel} "${im.invoiceNumber}"${fieldSuffix}). Manual review required.`;
      }
    });

    if (bestIIdx !== -1) {
      const im = ims[bestIIdx];
      matchedBookIdx.add(bIdx);
      matchedImsIdx.add(bestIIdx);
      results.push({
        id: crypto.randomUUID(),
        status: 'Possible Match',
        matchScore: bestScore,
        reason: bestReason,
        supplierGstin: b.supplierGstin,
        supplierName: b.supplierName || im.tradeName,
        invoiceNumber: `${b.invoiceNumber} ↔ ${im.invoiceNumber}`,
        bookRecord: b,
        imsRecord: im,
        diffTaxable: fmt2(d(b.taxableValue).minus(d(im.taxableValue))),
        diffCgst: fmt2(d(b.cgst).minus(d(im.centralTax))),
        diffSgst: fmt2(d(b.sgst).minus(d(im.stateTax))),
        diffIgst: fmt2(d(b.igst).minus(d(im.integratedTax))),
        diffCess: fmt2(d(b.cess).minus(d(im.cess))),
        diffInvoiceValue: fmt2(d(b.invoiceValue).minus(d(im.invoiceValue))),
      });
    }
  });

  // 4. Missing in Portal / IMS (Books only)
  books.forEach((b, bIdx) => {
    if (matchedBookIdx.has(bIdx)) return;
    results.push({
      id: crypto.randomUUID(),
      status: 'Missing in IMS',
      matchScore: 0,
      reason: `Present in Purchase Register (Books) but not found in uploaded GST Portal ${portalLabel} file.`,
      supplierGstin: b.supplierGstin,
      supplierName: b.supplierName,
      invoiceNumber: b.invoiceNumber,
      bookRecord: b,
      diffTaxable: b.taxableValue,
      diffCgst: b.cgst,
      diffSgst: b.sgst,
      diffIgst: b.igst,
      diffCess: b.cess,
      diffInvoiceValue: b.invoiceValue,
    });
  });

  // 5. Missing in Books (Portal only)
  ims.forEach((im, iIdx) => {
    if (matchedImsIdx.has(iIdx)) return;
    const portalMeta =
      im.portalFormat === 'GSTR-2B'
        ? `ITC Availability: ${im.itcAvailability || 'NA'}, Return Period: ${im.sourceReturnPeriod || 'NA'}`
        : `Status: ${im.status || 'NA'}, Return Period: ${im.sourceReturnPeriod || 'NA'}`;
    results.push({
      id: crypto.randomUUID(),
      status: 'Missing in Books',
      matchScore: 0,
      reason: `Present in GST Portal ${portalLabel} (${portalMeta}) but missing in Books.`,
      supplierGstin: im.supplierGstin,
      supplierName: im.tradeName,
      invoiceNumber: im.invoiceNumber,
      imsRecord: im,
      diffTaxable: fmt2(d(im.taxableValue).negated()),
      diffCgst: fmt2(d(im.centralTax).negated()),
      diffSgst: fmt2(d(im.stateTax).negated()),
      diffIgst: fmt2(d(im.integratedTax).negated()),
      diffCess: fmt2(d(im.cess).negated()),
      diffInvoiceValue: fmt2(d(im.invoiceValue).negated()),
    });
  });

  const summary: ReconciliationSummaryCounts = {
    totalBooks: books.length,
    totalIms: ims.length,
    exactMatch: results.filter((r) => r.status === 'Exact Match').length,
    missingInIms: results.filter((r) => r.status === 'Missing in IMS').length,
    missingInBooks: results.filter((r) => r.status === 'Missing in Books').length,
    valueMismatch: results.filter((r) => r.status === 'Value Mismatch').length,
    gstMismatch: results.filter((r) => r.status === 'GST Mismatch').length,
    dateMismatch: results.filter((r) => r.status === 'Date Mismatch').length,
    duplicate: results.filter((r) => r.status === 'Duplicate').length,
    possibleMatch: results.filter((r) => r.status === 'Possible Match').length,
  };

  return { summary, rows: results };
}

export async function generateReconciliationReportExcel(params: {
  clientId: string;
  clientName: string;
  clientGstin: string;
  financialYear: string;
  returnPeriod: string;
  portalFormat?: PortalSourceFormat;
  summary: ReconciliationSummaryCounts;
  rows: ReconciliationResultRow[];
}): Promise<{ filename: string; storedFilePath: string }> {
  const workbook = new ExcelJS.Workbook();
  workbook.creator = 'LEGOMARK GST SMART';
  workbook.created = new Date();

  const portalLabel =
    params.portalFormat ||
    (params.rows.some((r) => r.imsRecord?.portalFormat === 'GSTR-2B') ? 'GSTR-2B' : 'IMS');

  // Sheet 1: Executive Summary
  const sumSheet = workbook.addWorksheet('Summary');
  sumSheet.addRow([`LEGOMARK GST SMART — ${portalLabel} Reconciliation Report`]).font = {
    bold: true,
    size: 14,
  };
  sumSheet.addRow(['Client Name', params.clientName]);
  sumSheet.addRow(['Client GSTIN', params.clientGstin]);
  sumSheet.addRow(['Portal Format', portalLabel]);
  sumSheet.addRow(['Financial Year', params.financialYear]);
  sumSheet.addRow(['Return Period', params.returnPeriod]);
  sumSheet.addRow(['Generated At', new Date().toISOString()]);
  sumSheet.addRow([]);
  const sumHeader = sumSheet.addRow(['Category', 'Count']);
  sumHeader.font = { bold: true, color: { argb: 'FFFFFFFF' } };
  sumHeader.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF0F2544' } };

  const stats: [string, number][] = [
    ['Total Invoices in Books', params.summary.totalBooks],
    [`Total Invoices in ${portalLabel}`, params.summary.totalIms],
    ['Exact Match', params.summary.exactMatch],
    [`Missing in ${portalLabel}`, params.summary.missingInIms],
    ['Missing in Books', params.summary.missingInBooks],
    ['Value Mismatch', params.summary.valueMismatch],
    ['GST Mismatch', params.summary.gstMismatch],
    ['Date Mismatch', params.summary.dateMismatch],
    ['Duplicate', params.summary.duplicate],
    ['Possible Match', params.summary.possibleMatch],
  ];
  for (const [label, val] of stats) {
    sumSheet.addRow([label, val]);
  }
  sumSheet.getColumn(1).width = 32;
  sumSheet.getColumn(2).width = 24;

  // Sheet 2: Detailed Reconciliation
  const detSheet = workbook.addWorksheet('Reconciliation Details');
  const detHeaders = [
    'Reconciliation Status',
    'Supplier GSTIN',
    'Supplier Name',
    'Invoice No',
    'Books Date',
    `${portalLabel} Date`,
    'Books Taxable',
    `${portalLabel} Taxable`,
    'Diff Taxable',
    'Books CGST',
    `${portalLabel} CGST`,
    'Books SGST',
    `${portalLabel} SGST`,
    'Books IGST',
    `${portalLabel} IGST`,
    'Books Inv Value',
    `${portalLabel} Inv Value`,
    'Diff Inv Value',
    'IMS Action / Status',
    'ITC Availability',
    'Portal Source',
    'Portal Return Period',
    'Filing Status',
    'Reason / Remarks',
  ];
  const hRow = detSheet.addRow(detHeaders);
  hRow.font = { bold: true, color: { argb: 'FFFFFFFF' } };
  hRow.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF0F2544' } };

  for (const r of params.rows) {
    const row = detSheet.addRow([
      r.status,
      r.supplierGstin,
      r.supplierName,
      r.invoiceNumber,
      r.bookRecord?.invoiceDate || '',
      r.imsRecord?.invoiceDate || '',
      Number(r.bookRecord?.taxableValue || 0),
      Number(r.imsRecord?.taxableValue || 0),
      Number(r.diffTaxable || 0),
      Number(r.bookRecord?.cgst || 0),
      Number(r.imsRecord?.centralTax || 0),
      Number(r.bookRecord?.sgst || 0),
      Number(r.imsRecord?.stateTax || 0),
      Number(r.bookRecord?.igst || 0),
      Number(r.imsRecord?.integratedTax || 0),
      Number(r.bookRecord?.invoiceValue || 0),
      Number(r.imsRecord?.invoiceValue || 0),
      Number(r.diffInvoiceValue || 0),
      r.imsRecord?.status || '',
      r.imsRecord?.itcAvailability || '',
      r.imsRecord?.source || '',
      r.imsRecord?.sourceReturnPeriod || '',
      r.imsRecord?.sourceFilingStatus || '',
      r.reason,
    ]);
    for (const c of [7, 8, 9, 10, 11, 12, 13, 14, 15, 16, 17, 18]) {
      row.getCell(c).numFmt = '0.00';
    }
  }

  detHeaders.forEach((_, idx) => {
    detSheet.getColumn(idx + 1).width = idx === 23 ? 48 : idx === 2 ? 28 : 16;
  });
  detSheet.views = [{ state: 'frozen', ySplit: 1 }];

  const safeDir = resolveSafeStoragePath(EXPORTS_DIR, params.clientId);
  await fs.mkdir(safeDir, { recursive: true });
  const stamp = new Date().toISOString().replace(/[:.]/g, '-');
  const cleanPeriod = `${params.financialYear}_${params.returnPeriod}`.replace(/[^a-zA-Z0-9_-]/g, '_');
  const filename = `IMS_Reconciliation_${cleanPeriod}_${stamp}.xlsx`;
  const fullPath = resolveSafeStoragePath(safeDir, filename);
  const buf = Buffer.from(await workbook.xlsx.writeBuffer());
  await fs.writeFile(fullPath, buf);

  return {
    filename,
    storedFilePath: path.relative(EXPORTS_DIR, fullPath),
  };
}
