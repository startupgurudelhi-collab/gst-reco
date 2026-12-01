import crypto from 'crypto';
import JSZip from 'jszip';
import {
  normalizeGstr1Header,
  scoreGstr1HeaderRowTokens,
} from '../shared/gstr1DatasetRegistry.ts';
import type {
  Gstr1DiscoveredColumn,
  Gstr1DiscoveredSheet,
  Gstr1DiscoveredWorkbookSchema,
  Gstr1SheetVisibility,
} from '../shared/types.ts';

export interface OoxmlSheetPatch {
  /** Exact worksheet tab name inside xl/workbook.xml (e.g., "b2b,sez,de", "hsn", "hsn(b2b)"). */
  sheetName: string;
  /** 1-based header row index (e.g. 4 in standard GSTN templates). Rows 1..headerRow stay intact. */
  headerRow: number;
  /**
   * Data rows to write starting at headerRow + 1.
   * Each row is an array of [1-based column index, value].
   * Empty array clears all sample rows from headerRow + 1 onwards while preserving rows 1..headerRow.
   */
  rows: Array<Array<[number, string | number]>>;
}

export interface OoxmlSheetManifestEntry {
  sheetName: string;
  sheetId: string;
  rId: string;
  zipPath: string;
  orderIndex: number;
  visibility: Gstr1SheetVisibility;
}

export interface OoxmlWorkbookInspection {
  hasWorkbookXml: boolean;
  hasWorkbookRels: boolean;
  sheetPathsByName: Map<string, string>;
  sheetNames: string[];
  sheetsMeta: OoxmlSheetManifestEntry[];
  hasCalcChain: boolean;
  hasStylesXml: boolean;
  hasSharedStringsXml: boolean;
}

/**
 * Checks the PK\x03\x04 ZIP local file header signature required for valid .xlsx OOXML packages.
 */
export function hasXlsxZipSignature(buffer: Buffer): boolean {
  return (
    Boolean(buffer) &&
    buffer.length >= 4 &&
    buffer[0] === 0x50 &&
    buffer[1] === 0x4b &&
    buffer[2] === 0x03 &&
    buffer[3] === 0x04
  );
}

function decodeXmlEntities(text: string): string {
  return text
    .replace(/&#x([0-9a-fA-F]+);/g, (_m, hex) => String.fromCodePoint(parseInt(hex, 16)))
    .replace(/&#(\d+);/g, (_m, dec) => String.fromCodePoint(parseInt(dec, 10)))
    .replace(/&quot;/g, '"')
    .replace(/&apos;/g, "'")
    .replace(/&lt;/g, '<')
    .replace(/&gt;/g, '>')
    .replace(/&amp;/g, '&');
}

function escapeXmlText(value: string): string {
  // Strip illegal XML 1.0 control characters while preserving \t, \n, \r
  const cleaned = value.replace(/[\x00-\x08\x0B\x0C\x0E-\x1F\x7F]/g, '');
  return cleaned
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;')
    .replace(/'/g, '&apos;');
}

export function columnIndexToLetters(colIdx: number): string {
  let n = colIdx;
  let letters = '';
  while (n > 0) {
    const rem = (n - 1) % 26;
    letters = String.fromCharCode(65 + rem) + letters;
    n = Math.floor((n - 1) / 26);
  }
  return letters || 'A';
}

export function cellRefToColIndex(cellRef: string): number {
  const m = cellRef.match(/^([A-Z]+)\d+$/i);
  if (!m) return -1;
  const letters = m[1].toUpperCase();
  let col = 0;
  for (let i = 0; i < letters.length; i++) {
    col = col * 26 + (letters.charCodeAt(i) - 64);
  }
  return col;
}

function parseXmlAttributes(tagContent: string): Record<string, string> {
  const attrs: Record<string, string> = {};
  const attrRx = /([a-zA-Z_][a-zA-Z0-9_.:-]*)\s*=\s*"([^"]*)"/g;
  let match: RegExpExecArray | null;
  while ((match = attrRx.exec(tagContent)) !== null) {
    attrs[match[1]] = decodeXmlEntities(match[2]);
  }
  return attrs;
}

function resolveWorkbookTargetPath(target: string): string {
  const clean = target.replace(/\\/g, '/').trim();
  if (clean.startsWith('/')) {
    return clean.slice(1);
  }
  const parts = ['xl', ...clean.split('/')];
  const resolved: string[] = [];
  for (const part of parts) {
    if (!part || part === '.') continue;
    if (part === '..') {
      resolved.pop();
    } else {
      resolved.push(part);
    }
  }
  return resolved.join('/');
}

/**
 * Inspects an .xlsx ZIP buffer directly at the OOXML level without mutating it.
 * Verifies xl/workbook.xml and xl/_rels/workbook.xml.rels and maps worksheet names to ZIP paths.
 */
export async function inspectXlsxOoxmlStructure(
  buffer: Buffer
): Promise<OoxmlWorkbookInspection> {
  const zip = await JSZip.loadAsync(buffer);
  const workbookEntry = zip.file('xl/workbook.xml');
  const relsEntry = zip.file('xl/_rels/workbook.xml.rels');
  const hasCalcChain = Boolean(zip.file('xl/calcChain.xml'));
  const hasStylesXml = Boolean(zip.file('xl/styles.xml'));
  const hasSharedStringsXml = Boolean(zip.file('xl/sharedStrings.xml'));

  if (!workbookEntry || !relsEntry) {
    return {
      hasWorkbookXml: Boolean(workbookEntry),
      hasWorkbookRels: Boolean(relsEntry),
      sheetPathsByName: new Map(),
      sheetNames: [],
      sheetsMeta: [],
      hasCalcChain,
      hasStylesXml,
      hasSharedStringsXml,
    };
  }

  const [workbookXml, relsXml] = await Promise.all([
    workbookEntry.async('string'),
    relsEntry.async('string'),
  ]);

  const relTargetById = new Map<string, string>();
  const relRx = /<(?:[a-zA-Z0-9_]+:)?Relationship\b([^>]*)\/?\s*>/g;
  let relMatch: RegExpExecArray | null;
  while ((relMatch = relRx.exec(relsXml)) !== null) {
    const attrs = parseXmlAttributes(relMatch[1]);
    if (attrs.Id && attrs.Target) {
      relTargetById.set(attrs.Id, resolveWorkbookTargetPath(attrs.Target));
    }
  }

  const sheetPathsByName = new Map<string, string>();
  const sheetNames: string[] = [];
  const sheetsMeta: OoxmlSheetManifestEntry[] = [];
  const sheetRx = /<(?:[a-zA-Z0-9_]+:)?sheet\b([^>]*)\/?\s*>/g;
  let sheetMatch: RegExpExecArray | null;
  let orderIndex = 0;
  while ((sheetMatch = sheetRx.exec(workbookXml)) !== null) {
    const attrs = parseXmlAttributes(sheetMatch[1]);
    const name = attrs.name;
    const rId = attrs['r:id'] || attrs.id || '';
    const sheetId = attrs.sheetId || String(orderIndex + 1);
    const rawState = (attrs.state || '').toLowerCase();
    const visibility: Gstr1SheetVisibility =
      rawState === 'veryhidden'
        ? 'veryHidden'
        : rawState === 'hidden'
          ? 'hidden'
          : 'visible';

    if (name) {
      sheetNames.push(name);
      const targetPath = rId ? relTargetById.get(rId) : undefined;
      const validZipPath = targetPath && zip.file(targetPath) ? targetPath : '';
      if (validZipPath) {
        sheetPathsByName.set(name, validZipPath);
      }
      sheetsMeta.push({
        sheetName: name,
        sheetId,
        rId,
        zipPath: validZipPath,
        orderIndex,
        visibility,
      });
      orderIndex++;
    }
  }

  return {
    hasWorkbookXml: true,
    hasWorkbookRels: true,
    sheetPathsByName,
    sheetNames,
    sheetsMeta,
    hasCalcChain,
    hasStylesXml,
    hasSharedStringsXml,
  };
}

interface ParsedRowBlock {
  rowNum: number;
  openTagAttrs: string;
  innerXml: string;
  fullXml: string;
}

interface ParsedCellBlock {
  colIdx: number;
  ref: string;
  styleId?: string;
  hasFormula: boolean;
  fullXml: string;
}

function parseRowBlocks(sheetDataInner: string): ParsedRowBlock[] {
  const rows: ParsedRowBlock[] = [];
  const rowRx = /<row\b([^>]*?)(?:\/>|>([\s\S]*?)<\/row>)/g;
  let match: RegExpExecArray | null;
  while ((match = rowRx.exec(sheetDataInner)) !== null) {
    const openTagAttrs = match[1] || '';
    const innerXml = match[2] ?? '';
    const rMatch = openTagAttrs.match(/\br="(\d+)"/);
    const rowNum = rMatch ? Number(rMatch[1]) : -1;
    rows.push({
      rowNum,
      openTagAttrs,
      innerXml,
      fullXml: match[0],
    });
  }
  return rows;
}

function parseCellBlocks(rowInnerXml: string): ParsedCellBlock[] {
  const cells: ParsedCellBlock[] = [];
  const cellRx = /<c\b([^>]*?)(?:\/>|>([\s\S]*?)<\/c>)/g;
  let match: RegExpExecArray | null;
  while ((match = cellRx.exec(rowInnerXml)) !== null) {
    const attrsStr = match[1] || '';
    const body = match[2] ?? '';
    const refMatch = attrsStr.match(/\br="([A-Z]+\d+)"/i);
    const styleMatch = attrsStr.match(/\bs="(\d+)"/);
    const ref = refMatch ? refMatch[1].toUpperCase() : '';
    const colIdx = ref ? cellRefToColIndex(ref) : -1;
    const hasFormula = /<f(?:\s|>|\/)/.test(body);
    cells.push({
      colIdx,
      ref,
      styleId: styleMatch ? styleMatch[1] : undefined,
      hasFormula,
      fullXml: match[0],
    });
  }
  return cells;
}

/**
 * Strips cached <v>...</v> values inside formula cells so Excel recalculates
 * summary totals cleanly on open instead of displaying stale sample-row values.
 */
function stripFormulaCachedValuesInRow(rowXml: string): string {
  return rowXml.replace(/<c\b([^>]*?)>([\s\S]*?)<\/c>/g, (full, attrs: string, inner: string) => {
    if (!/<f(?:\s|>|\/)/.test(inner)) {
      return full;
    }
    const cleanedInner = inner.replace(/<v(?:\s[^>]*)?>[\s\S]*?<\/v>|<v\s*\/>/g, '');
    return `<c${attrs}>${cleanedInner}</c>`;
  });
}

function buildCellXml(
  colIdx: number,
  rowNum: number,
  value: string | number,
  styleId?: string
): string {
  const ref = `${columnIndexToLetters(colIdx)}${rowNum}`;
  const styleAttr = styleId !== undefined ? ` s="${styleId}"` : '';

  if (typeof value === 'number' && Number.isFinite(value)) {
    return `<c r="${ref}"${styleAttr}><v>${value}</v></c>`;
  }

  const strVal = String(value);
  if (strVal === '') {
    // Emit an empty styled cell (no value) if the template column has styling; otherwise omit
    return styleAttr ? `<c r="${ref}"${styleAttr}/>` : '';
  }

  const escaped = escapeXmlText(strVal);
  const preserveSpace = /^\s|\s$|\s{2,}|[\r\n\t]/.test(strVal) ? ' xml:space="preserve"' : '';
  return `<c r="${ref}"${styleAttr} t="inlineStr"><is><t${preserveSpace}>${escaped}</t></is></c>`;
}

function extractReusableRowAttrs(sampleRowAttrs: string): string {
  const attrs = parseXmlAttributes(sampleRowAttrs);
  const kept: string[] = [];
  for (const key of ['ht', 'customHeight', 's', 'customFormat', 'thickBot', 'thickTop']) {
    if (attrs[key] !== undefined) {
      kept.push(`${key}="${escapeXmlText(attrs[key])}"`);
    }
  }
  return kept.length > 0 ? ` ${kept.join(' ')}` : '';
}

function updateDimensionTag(sheetXml: string, maxCol: number, maxRow: number): string {
  const dimRx = /<dimension\b[^>]*\bref="([^"]+)"[^>]*\/>/;
  const match = sheetXml.match(dimRx);
  if (!match) return sheetXml;

  const existingRef = match[1];
  const startCell = existingRef.includes(':') ? existingRef.split(':')[0] : existingRef || 'A1';
  const safeMaxCol = Math.max(1, maxCol);
  const safeMaxRow = Math.max(1, maxRow);
  const endCell = `${columnIndexToLetters(safeMaxCol)}${safeMaxRow}`;
  const newRef = `${startCell}:${endCell}`;
  return sheetXml.replace(dimRx, (full) => full.replace(`ref="${existingRef}"`, `ref="${newRef}"`));
}

/**
 * Surgically patches ONLY <sheetData> (and <dimension>) of a single worksheet XML:
 * - Preserves Rows 1..headerRow verbatim (clearing only stale cached <v> inside formula cells).
 * - Captures per-column styles from Row headerRow+1 (sample row) before clearing.
 * - Removes ALL non-formula sample data from Row headerRow+1 onwards, including when rows is empty.
 * - Preserves any template formula cells (<f>) and NEVER touches <extLst>, <x14:dataValidations>,
 *   <dataValidations>, <mergeCells>, <cols>, <sheetViews>, or any other worksheet metadata.
 */
export function patchWorksheetXml(
  sheetXml: string,
  headerRow: number,
  rows: Array<Array<[number, string | number]>>
): string {
  const sheetDataPairRx = /<sheetData\b([^>]*)>([\s\S]*?)<\/sheetData>/;
  const sheetDataSelfClosingRx = /<sheetData\b([^>]*)\/>/;

  let sheetDataAttrs = '';
  let sheetDataInner = '';
  let isSelfClosing = false;

  const pairMatch = sheetXml.match(sheetDataPairRx);
  if (pairMatch) {
    sheetDataAttrs = pairMatch[1] || '';
    sheetDataInner = pairMatch[2] || '';
  } else {
    const selfMatch = sheetXml.match(sheetDataSelfClosingRx);
    if (!selfMatch) {
      throw new Error('Worksheet XML is missing <sheetData> element.');
    }
    sheetDataAttrs = selfMatch[1] || '';
    isSelfClosing = true;
  }

  const parsedRows = parseRowBlocks(sheetDataInner);
  const keptHeaderRows: string[] = [];
  const columnStyleMap = new Map<number, string>();
  const existingFormulaCellsByRow = new Map<number, Map<number, string>>();
  let reusableDataRowAttrs = '';
  let maxColSeen = 1;
  let maxRowSeen = headerRow;

  for (const rowBlock of parsedRows) {
    const cells = parseCellBlocks(rowBlock.innerXml);
    for (const c of cells) {
      if (c.colIdx > maxColSeen) maxColSeen = c.colIdx;
    }

    if (rowBlock.rowNum > 0 && rowBlock.rowNum <= headerRow) {
      keptHeaderRows.push(stripFormulaCachedValuesInRow(rowBlock.fullXml));
      continue;
    }

    if (rowBlock.rowNum > headerRow) {
      // Capture Row headerRow+1 (and fallback subsequent sample rows) column styles before clearing
      if (!reusableDataRowAttrs && rowBlock.rowNum === headerRow + 1) {
        reusableDataRowAttrs = extractReusableRowAttrs(rowBlock.openTagAttrs);
      }
      for (const c of cells) {
        if (c.colIdx > 0 && c.styleId !== undefined && !columnStyleMap.has(c.colIdx)) {
          columnStyleMap.set(c.colIdx, c.styleId);
        }
        if (c.hasFormula && c.colIdx > 0) {
          let rowFormulaMap = existingFormulaCellsByRow.get(rowBlock.rowNum);
          if (!rowFormulaMap) {
            rowFormulaMap = new Map<number, string>();
            existingFormulaCellsByRow.set(rowBlock.rowNum, rowFormulaMap);
          }
          const strippedFormulaCell = c.fullXml.replace(
            /<v(?:\s[^>]*)?>[\s\S]*?<\/v>|<v\s*\/>/g,
            ''
          );
          rowFormulaMap.set(c.colIdx, strippedFormulaCell);
        }
      }
    }
  }

  const generatedRowXmls: string[] = [];

  for (let idx = 0; idx < rows.length; idx++) {
    const rowNum = headerRow + 1 + idx;
    if (rowNum > maxRowSeen) maxRowSeen = rowNum;

    const formulaCols = existingFormulaCellsByRow.get(rowNum);
    const cellXmlByCol = new Map<number, string>();

    // Preserve any formula cell already present on this row
    if (formulaCols) {
      for (const [colIdx, xml] of formulaCols.entries()) {
        cellXmlByCol.set(colIdx, xml);
        if (colIdx > maxColSeen) maxColSeen = colIdx;
      }
    }

    // Write generated values (never overwriting formula cells, and clearing blank optional fields)
    for (const [colIdx, val] of rows[idx]) {
      if (colIdx <= 0) continue;
      if (colIdx > maxColSeen) maxColSeen = colIdx;
      if (formulaCols?.has(colIdx)) continue;

      const styleId = columnStyleMap.get(colIdx);
      const cellXml = buildCellXml(colIdx, rowNum, val, styleId);
      if (cellXml) {
        cellXmlByCol.set(colIdx, cellXml);
      }
    }

    // Emit cells strictly in ascending column order (required by SpreadsheetML)
    const sortedCols = Array.from(cellXmlByCol.keys()).sort((a, b) => a - b);
    const rowCellsXml = sortedCols.map((col) => cellXmlByCol.get(col)!).join('');
    generatedRowXmls.push(`<row r="${rowNum}"${reusableDataRowAttrs}>${rowCellsXml}</row>`);
  }

  // If any row beyond the generated data range had formula cells in the template, keep ONLY those formula cells
  // (all non-formula sample cells on those rows are completely removed).
  const trailingFormulaRows = Array.from(existingFormulaCellsByRow.keys())
    .filter((r) => r > headerRow + rows.length)
    .sort((a, b) => a - b);

  for (const rowNum of trailingFormulaRows) {
    const formulaCols = existingFormulaCellsByRow.get(rowNum)!;
    if (formulaCols.size === 0) continue;
    if (rowNum > maxRowSeen) maxRowSeen = rowNum;
    const sortedCols = Array.from(formulaCols.keys()).sort((a, b) => a - b);
    const rowCellsXml = sortedCols.map((col) => formulaCols.get(col)!).join('');
    generatedRowXmls.push(`<row r="${rowNum}"${reusableDataRowAttrs}>${rowCellsXml}</row>`);
  }

  const rebuiltSheetData = `<sheetData${sheetDataAttrs}>${keptHeaderRows.join('')}${generatedRowXmls.join('')}</sheetData>`;

  let patchedXml = isSelfClosing
    ? sheetXml.replace(sheetDataSelfClosingRx, () => rebuiltSheetData)
    : sheetXml.replace(sheetDataPairRx, () => rebuiltSheetData);

  patchedXml = updateDimensionTag(patchedXml, maxColSeen, maxRowSeen);
  return patchedXml;
}

function ensureFullCalcOnLoad(workbookXml: string): string {
  const calcPrRx = /<calcPr\b([^>]*?)\/?>/;
  const match = workbookXml.match(calcPrRx);
  if (match) {
    const fullTag = match[0];
    if (/\bfullCalcOnLoad="/.test(fullTag)) {
      return workbookXml.replace(calcPrRx, () =>
        fullTag.replace(/\bfullCalcOnLoad="[^"]*"/, 'fullCalcOnLoad="1"')
      );
    }
    const updatedTag = fullTag.endsWith('/>')
      ? `${fullTag.slice(0, -2)} fullCalcOnLoad="1"/>`
      : `${fullTag.slice(0, -1)} fullCalcOnLoad="1">`;
    return workbookXml.replace(calcPrRx, () => updatedTag);
  }
  return workbookXml.replace(/<\/workbook>/, '<calcPr fullCalcOnLoad="1"/></workbook>');
}

/**
 * Surgically patches an official GSTN GSTR-1 .xlsx workbook buffer in-place inside its ZIP container:
 * - Never re-serializes the workbook through ExcelJS.
 * - Copies all untouched sheets, styles, themes, sharedStrings, drawings, merged cells,
 *   dropdowns, and <extLst>/<x14:dataValidations> byte-for-byte.
 * - Clears all Row 5+ sample rows on every patched sheet (including sheets with 0 rows).
 * - Removes stale xl/calcChain.xml and sets fullCalcOnLoad="1" so Excel recalculates summary formulas cleanly.
 */
export async function patchGstr1TemplateWorkbookOoxml(params: {
  templateBuffer: Buffer;
  patches: OoxmlSheetPatch[];
}): Promise<Buffer> {
  const { templateBuffer, patches } = params;

  if (!hasXlsxZipSignature(templateBuffer)) {
    throw new Error('Active GSTR-1 template is not a valid .xlsx ZIP/OOXML package.');
  }

  const inspection = await inspectXlsxOoxmlStructure(templateBuffer);
  if (!inspection.hasWorkbookXml || !inspection.hasWorkbookRels) {
    throw new Error(
      'Active GSTR-1 template is missing required OOXML workbook metadata (xl/workbook.xml or xl/_rels/workbook.xml.rels).'
    );
  }

  const zip = await JSZip.loadAsync(templateBuffer);

  for (const patch of patches) {
    const targetPath = inspection.sheetPathsByName.get(patch.sheetName);
    if (!targetPath) {
      throw new Error(
        `Worksheet "${patch.sheetName}" could not be resolved inside the active GSTR-1 template workbook.`
      );
    }
    const sheetEntry = zip.file(targetPath);
    if (!sheetEntry) {
      throw new Error(`Worksheet XML "${targetPath}" is missing from the active GSTR-1 template.`);
    }

    const originalSheetXml = await sheetEntry.async('string');
    const patchedSheetXml = patchWorksheetXml(originalSheetXml, patch.headerRow, patch.rows);
    zip.file(targetPath, patchedSheetXml);
  }

  // Ensure Excel recalculates Rows 1-3 summary formulas on open
  const workbookEntry = zip.file('xl/workbook.xml');
  if (workbookEntry) {
    const wbXml = await workbookEntry.async('string');
    zip.file('xl/workbook.xml', ensureFullCalcOnLoad(wbXml));
  }

  // Remove stale xl/calcChain.xml (and its content-type override & workbook relationship)
  // so Excel cleanly rebuilds calculation chains without repair prompts
  if (zip.file('xl/calcChain.xml')) {
    zip.remove('xl/calcChain.xml');

    const ctEntry = zip.file('[Content_Types].xml');
    if (ctEntry) {
      const ctXml = await ctEntry.async('string');
      const cleanedCt = ctXml.replace(
        /<Override\b[^>]*\bPartName="\/xl\/calcChain\.xml"[^>]*\/>/gi,
        ''
      );
      zip.file('[Content_Types].xml', cleanedCt);
    }

    const relsEntry = zip.file('xl/_rels/workbook.xml.rels');
    if (relsEntry) {
      const relsXml = await relsEntry.async('string');
      const cleanedRels = relsXml.replace(
        /<(?:[a-zA-Z0-9_]+:)?Relationship\b[^>]*\bTarget="\/?(?:xl\/)?calcChain\.xml"[^>]*\/>/gi,
        ''
      );
      zip.file('xl/_rels/workbook.xml.rels', cleanedRels);
    }
  }

  return zip.generateAsync({
    type: 'nodebuffer',
    compression: 'DEFLATE',
    compressionOptions: { level: 6 },
  });
}

// ---------------------------------------------------------------------------
// Phase 1: Read-Only Dynamic OOXML Workbook & Worksheet Discovery
// ---------------------------------------------------------------------------

/**
 * Decodes xl/sharedStrings.xml into an indexed array of plain strings (supporting <t> and rich-text <r><t>).
 */
export function parseSharedStringsXml(sharedStringsXml: string): string[] {
  const strings: string[] = [];
  const siRx = /<si\b[^>]*>([\s\S]*?)<\/si>/g;
  let siMatch: RegExpExecArray | null;
  while ((siMatch = siRx.exec(sharedStringsXml)) !== null) {
    const inner = siMatch[1] || '';
    const tRx = /<t(?:\s[^>]*)?>([\s\S]*?)<\/t>/g;
    let text = '';
    let tMatch: RegExpExecArray | null;
    while ((tMatch = tRx.exec(inner)) !== null) {
      text += decodeXmlEntities(tMatch[1] || '');
    }
    strings.push(text);
  }
  return strings;
}

interface DecodedCellValue {
  colIdx: number;
  ref: string;
  styleId?: string;
  hasFormula: boolean;
  valueType: 'text' | 'number' | 'date' | 'formula' | 'empty';
  text: string;
}

function decodeCellXmlValue(cell: ParsedCellBlock, sharedStrings: string[]): DecodedCellValue {
  const full = cell.fullXml;
  const openTagEnd = full.indexOf('>');
  const openTag = openTagEnd >= 0 ? full.slice(0, openTagEnd) : full;
  const typeMatch = openTag.match(/\bt="([^"]+)"/);
  const cellType = typeMatch ? typeMatch[1] : '';

  if (cell.hasFormula) {
    const vMatch = full.match(/<v(?:\s[^>]*)?>([\s\S]*?)<\/v>/);
    const cached = vMatch ? decodeXmlEntities(vMatch[1]).trim() : '';
    return {
      colIdx: cell.colIdx,
      ref: cell.ref,
      styleId: cell.styleId,
      hasFormula: true,
      valueType: 'formula',
      text: cached,
    };
  }

  if (cellType === 's') {
    const vMatch = full.match(/<v(?:\s[^>]*)?>([\s\S]*?)<\/v>/);
    const idx = vMatch ? Number(vMatch[1].trim()) : -1;
    const text = idx >= 0 && idx < sharedStrings.length ? sharedStrings[idx].trim() : '';
    return {
      colIdx: cell.colIdx,
      ref: cell.ref,
      styleId: cell.styleId,
      hasFormula: false,
      valueType: text ? (/^\d{2}-[A-Za-z]{3}-\d{4}$/.test(text) ? 'date' : 'text') : 'empty',
      text,
    };
  }

  if (cellType === 'inlineStr') {
    const tRx = /<t(?:\s[^>]*)?>([\s\S]*?)<\/t>/g;
    let text = '';
    let tMatch: RegExpExecArray | null;
    while ((tMatch = tRx.exec(full)) !== null) {
      text += decodeXmlEntities(tMatch[1] || '');
    }
    const trimmed = text.trim();
    return {
      colIdx: cell.colIdx,
      ref: cell.ref,
      styleId: cell.styleId,
      hasFormula: false,
      valueType: trimmed ? (/^\d{2}-[A-Za-z]{3}-\d{4}$/.test(trimmed) ? 'date' : 'text') : 'empty',
      text: trimmed,
    };
  }

  if (cellType === 'str' || cellType === 'b' || cellType === 'e') {
    const vMatch = full.match(/<v(?:\s[^>]*)?>([\s\S]*?)<\/v>/);
    const trimmed = vMatch ? decodeXmlEntities(vMatch[1]).trim() : '';
    return {
      colIdx: cell.colIdx,
      ref: cell.ref,
      styleId: cell.styleId,
      hasFormula: false,
      valueType: trimmed ? 'text' : 'empty',
      text: trimmed,
    };
  }

  // Default OOXML type is numeric
  const vMatch = full.match(/<v(?:\s[^>]*)?>([\s\S]*?)<\/v>/);
  const rawNum = vMatch ? decodeXmlEntities(vMatch[1]).trim() : '';
  return {
    colIdx: cell.colIdx,
    ref: cell.ref,
    styleId: cell.styleId,
    hasFormula: false,
    valueType: rawNum ? 'number' : 'empty',
    text: rawNum,
  };
}

function extractSheetDataInner(sheetXml: string): string {
  const pairMatch = sheetXml.match(/<sheetData\b[^>]*>([\s\S]*?)<\/sheetData>/);
  return pairMatch ? pairMatch[1] || '' : '';
}

function extractMergedCellRanges(sheetXml: string): string[] {
  const ranges: string[] = [];
  const rx = /<mergeCell\b[^>]*\bref="([^"]+)"[^>]*\/?>/g;
  let m: RegExpExecArray | null;
  while ((m = rx.exec(sheetXml)) !== null) {
    ranges.push(m[1]);
  }
  return ranges;
}

function extractValidationMetadata(sheetXml: string): {
  hasDataValidations: boolean;
  dataValidationCount: number;
  hasX14DataValidations: boolean;
  x14DataValidationCount: number;
  x14FormulaRefs: string[];
} {
  const dvMatches = sheetXml.match(/<dataValidation\b/g) || [];
  const x14DvMatches = sheetXml.match(/<x14:dataValidation\b/g) || [];
  const x14FormulaRefs: string[] = [];

  const x14BlockRx = /<x14:dataValidations\b[\s\S]*?<\/x14:dataValidations>/g;
  let blockMatch: RegExpExecArray | null;
  while ((blockMatch = x14BlockRx.exec(sheetXml)) !== null) {
    const fRx = /<(?:xm:)?f(?:\s[^>]*)?>([\s\S]*?)<\/(?:xm:)?f>/g;
    let fMatch: RegExpExecArray | null;
    while ((fMatch = fRx.exec(blockMatch[0])) !== null) {
      const ref = decodeXmlEntities(fMatch[1] || '').trim();
      if (ref && !x14FormulaRefs.includes(ref)) {
        x14FormulaRefs.push(ref);
      }
    }
  }

  return {
    hasDataValidations: dvMatches.length > 0,
    dataValidationCount: dvMatches.length,
    hasX14DataValidations: x14DvMatches.length > 0,
    x14DataValidationCount: x14DvMatches.length,
    x14FormulaRefs,
  };
}

function getMergedRowSet(mergedRanges: string[]): Set<number> {
  const rows = new Set<number>();
  for (const range of mergedRanges) {
    const m = range.match(/^[A-Z]+(\d+):[A-Z]+(\d+)$/i);
    if (!m) continue;
    const rStart = Number(m[1]);
    const rEnd = Number(m[2]);
    // Track multi-column banner merges on rows 1..10
    if (rStart === rEnd && rStart <= 10) {
      rows.add(rStart);
    }
  }
  return rows;
}

/**
 * Inspects columns, sample rows, and formula counts for a specific 1-based headerRow
 * on a worksheet XML string without mutating anything.
 */
export function inspectWorksheetHeadersAtRow(
  sheetXml: string,
  sharedStrings: string[],
  headerRow: number
): {
  columns: Gstr1DiscoveredColumn[];
  sampleRowStart: number;
  sampleRowEnd: number;
  sampleRowCount: number;
  formulaCellCountHeader: number;
  formulaCellCountData: number;
  rowCountTotal: number;
} {
  const sheetDataInner = extractSheetDataInner(sheetXml);
  const rowBlocks = parseRowBlocks(sheetDataInner);

  const decodedRowsByNum = new Map<number, DecodedCellValue[]>();
  let formulaCellCountHeader = 0;
  let formulaCellCountData = 0;
  let maxRowNum = 0;

  for (const rb of rowBlocks) {
    if (rb.rowNum <= 0) continue;
    if (rb.rowNum > maxRowNum) maxRowNum = rb.rowNum;
    const cells = parseCellBlocks(rb.innerXml).map((c) => decodeCellXmlValue(c, sharedStrings));
    decodedRowsByNum.set(rb.rowNum, cells);
    for (const c of cells) {
      if (c.hasFormula) {
        if (rb.rowNum <= headerRow) formulaCellCountHeader++;
        else formulaCellCountData++;
      }
    }
  }

  const headerCells = decodedRowsByNum.get(headerRow) || [];
  const maxHeaderCol = headerCells.reduce((acc, c) => (c.text && c.colIdx > acc ? c.colIdx : acc), 0);

  // Inspect data/sample rows strictly below headerRow
  let sampleRowStart = 0;
  let sampleRowEnd = 0;
  let sampleRowCount = 0;
  const colStyleId = new Map<number, string>();
  const colHasFormula = new Map<number, boolean>();
  const colType = new Map<number, Gstr1DiscoveredColumn['detectedSampleType']>();
  const colPreviews = new Map<number, string[]>();

  const sortedDataRowNums = Array.from(decodedRowsByNum.keys())
    .filter((r) => r > headerRow)
    .sort((a, b) => a - b);

  for (const rNum of sortedDataRowNums) {
    const cells = decodedRowsByNum.get(rNum) || [];
    const hasNonEmptyData = cells.some((c) => c.text.length > 0 && !c.hasFormula);
    if (hasNonEmptyData) {
      if (sampleRowStart === 0) sampleRowStart = rNum;
      sampleRowEnd = rNum;
      sampleRowCount++;
    }
    for (const c of cells) {
      if (c.colIdx <= 0) continue;
      if (c.styleId !== undefined && !colStyleId.has(c.colIdx)) {
        colStyleId.set(c.colIdx, c.styleId);
      }
      if (c.hasFormula) {
        colHasFormula.set(c.colIdx, true);
      }
      if (c.text && !colType.has(c.colIdx)) {
        colType.set(c.colIdx, c.valueType);
      }
      if (c.text && !c.hasFormula) {
        const list = colPreviews.get(c.colIdx) || [];
        if (list.length < 2) {
          list.push(c.text.slice(0, 80));
          colPreviews.set(c.colIdx, list);
        }
      }
    }
  }

  const headerTextByCol = new Map<number, string>();
  for (const c of headerCells) {
    if (c.colIdx > 0 && c.text) {
      headerTextByCol.set(c.colIdx, c.text);
    }
  }

  const columns: Gstr1DiscoveredColumn[] = [];
  for (let colIdx = 1; colIdx <= maxHeaderCol; colIdx++) {
    const rawHeader = headerTextByCol.get(colIdx) || '';
    if (!rawHeader) continue;
    columns.push({
      colIndex: colIdx,
      colLetter: columnIndexToLetters(colIdx),
      rawHeader,
      normalizedHeader: normalizeGstr1Header(rawHeader),
      ...(colStyleId.get(colIdx) !== undefined ? { sampleStyleId: colStyleId.get(colIdx) } : {}),
      hasFormulaInDataRows: Boolean(colHasFormula.get(colIdx)),
      detectedSampleType: colType.get(colIdx) || 'empty',
      samplePreview: colPreviews.get(colIdx) || [],
    });
  }

  return {
    columns,
    sampleRowStart,
    sampleRowEnd,
    sampleRowCount,
    formulaCellCountHeader,
    formulaCellCountData,
    rowCountTotal: maxRowNum,
  };
}

function detectBestHeaderRow(
  sheetXml: string,
  sharedStrings: string[],
  mergedRanges: string[]
): { headerRow: number; confidence: 'high' | 'medium' | 'low' } {
  const sheetDataInner = extractSheetDataInner(sheetXml);
  const rowBlocks = parseRowBlocks(sheetDataInner);
  const mergedBannerRows = getMergedRowSet(mergedRanges);

  const decodedByRow = new Map<number, DecodedCellValue[]>();
  for (const rb of rowBlocks) {
    if (rb.rowNum >= 1 && rb.rowNum <= 12) {
      decodedByRow.set(
        rb.rowNum,
        parseCellBlocks(rb.innerXml).map((c) => decodeCellXmlValue(c, sharedStrings))
      );
    }
  }

  let bestRow = 1;
  let bestScore = -1;
  let bestMatchedKnown = 0;
  let bestTextCount = 0;

  for (let r = 1; r <= 10; r++) {
    const cells = decodedByRow.get(r);
    if (!cells || cells.length === 0) continue;

    const formulaCount = cells.filter((c) => c.hasFormula).length;
    const rawTexts = cells.filter((c) => !c.hasFormula).map((c) => c.text);
    const { matchedKnownHeaderCount, nonEmptyTextCount } = scoreGstr1HeaderRowTokens(rawTexts);

    if (nonEmptyTextCount === 0) continue;

    let score = matchedKnownHeaderCount * 20 + Math.min(nonEmptyTextCount, 15) * 3;

    // Penalize single-cell merged title banners (e.g. Row 1 "Summary For B2B...")
    if (mergedBannerRows.has(r) && nonEmptyTextCount <= 2) {
      score -= 40;
    }
    // Penalize summary formula rows (e.g. Row 3 SUM(...) cells)
    if (formulaCount > 0) {
      score -= formulaCount * 15;
    }
    // Bonus if the row directly above contains summary formulas (classic GSTN Rows 2-3 -> Row 4 pattern)
    const prevCells = decodedByRow.get(r - 1);
    if (prevCells && prevCells.some((c) => c.hasFormula)) {
      score += 8;
    }
    // Bonus if the row directly below has non-empty data/sample cells
    const nextCells = decodedByRow.get(r + 1);
    if (nextCells && nextCells.some((c) => c.text.length > 0 && !c.hasFormula)) {
      score += 5;
    }
    // Gentle tie-breaker preference for Row 4 only when otherwise tied
    if (r === 4 && nonEmptyTextCount >= 2) {
      score += 1;
    }

    if (score > bestScore) {
      bestScore = score;
      bestRow = r;
      bestMatchedKnown = matchedKnownHeaderCount;
      bestTextCount = nonEmptyTextCount;
    }
  }

  const confidence: 'high' | 'medium' | 'low' =
    bestMatchedKnown >= 3 ? 'high' : bestMatchedKnown >= 1 || bestTextCount >= 3 ? 'medium' : 'low';

  return { headerRow: bestRow, confidence };
}

function detectWorkbookVersionLabel(
  filename: string,
  helpSheetPreviewTexts: string[]
): string {
  const fromFilename = filename.match(/v(\d+(?:\.\d+)*)/i);
  if (fromFilename) {
    return `V${fromFilename[1]}`;
  }
  const combinedHelp = helpSheetPreviewTexts.join(' ');
  const fromHelp = combinedHelp.match(/\b(?:version|ver\.?)\s*v?(\d+(?:\.\d+)+)\b/i);
  if (fromHelp) {
    return `V${fromHelp[1]}`;
  }
  return 'Custom Official';
}

/**
 * Dynamically discovers ALL worksheets, headers, columns, sample rows, formulas,
 * merged cells, hidden states, and OOXML/x14 validations in any official GSTN .xlsx workbook.
 * Makes ZERO assumptions about worksheet count or fixed worksheet names.
 */
export async function discoverGstr1WorkbookSchema(
  buffer: Buffer,
  filename: string
): Promise<Gstr1DiscoveredWorkbookSchema> {
  if (!hasXlsxZipSignature(buffer)) {
    throw new Error(
      `Uploaded file "${filename}" is not a valid .xlsx Excel workbook (missing ZIP/OOXML signature).`
    );
  }

  const inspection = await inspectXlsxOoxmlStructure(buffer);
  if (!inspection.hasWorkbookXml || !inspection.hasWorkbookRels) {
    throw new Error(
      `Uploaded file "${filename}" is missing required Excel OOXML parts (xl/workbook.xml or xl/_rels/workbook.xml.rels).`
    );
  }

  const zip = await JSZip.loadAsync(buffer);
  const sharedStringsEntry = zip.file('xl/sharedStrings.xml');
  const sharedStrings = sharedStringsEntry
    ? parseSharedStringsXml(await sharedStringsEntry.async('string'))
    : [];

  const discoveredSheets: Gstr1DiscoveredSheet[] = [];
  const helpTexts: string[] = [];
  const masterLookupPreview: Record<string, string[]> = {};

  for (const meta of inspection.sheetsMeta) {
    if (!meta.zipPath) continue;
    const sheetEntry = zip.file(meta.zipPath);
    if (!sheetEntry) continue;
    const sheetXml = await sheetEntry.async('string');

    const mergedCellRanges = extractMergedCellRanges(sheetXml);
    const valMeta = extractValidationMetadata(sheetXml);
    const { headerRow, confidence } = detectBestHeaderRow(sheetXml, sharedStrings, mergedCellRanges);
    const inspected = inspectWorksheetHeadersAtRow(sheetXml, sharedStrings, headerRow);

    if (/help|instruction/i.test(meta.sheetName)) {
      for (const col of inspected.columns) {
        helpTexts.push(col.rawHeader, ...col.samplePreview);
      }
    }

    if (/^master$/i.test(meta.sheetName.trim())) {
      for (const col of inspected.columns) {
        if (col.samplePreview.length > 0) {
          masterLookupPreview[col.rawHeader] = col.samplePreview;
        }
      }
    }

    discoveredSheets.push({
      sheetName: meta.sheetName,
      sheetId: meta.sheetId,
      zipPath: meta.zipPath,
      orderIndex: meta.orderIndex,
      visibility: meta.visibility,
      detectedHeaderRow: headerRow,
      headerDetectionConfidence: confidence,
      columns: inspected.columns,
      sampleRowStart: inspected.sampleRowStart,
      sampleRowEnd: inspected.sampleRowEnd,
      sampleRowCount: inspected.sampleRowCount,
      formulaCellCountHeader: inspected.formulaCellCountHeader,
      formulaCellCountData: inspected.formulaCellCountData,
      mergedCellRanges,
      hasDataValidations: valMeta.hasDataValidations,
      dataValidationCount: valMeta.dataValidationCount,
      hasX14DataValidations: valMeta.hasX14DataValidations,
      x14DataValidationCount: valMeta.x14DataValidationCount,
      x14FormulaRefs: valMeta.x14FormulaRefs,
      rowCountTotal: inspected.rowCountTotal,
    });
  }

  const fingerprintPayload = discoveredSheets.map((s) => ({
    sheetName: s.sheetName.trim().toLowerCase(),
    headerRow: s.detectedHeaderRow,
    visibility: s.visibility,
    columns: s.columns.map((c) => `${c.colLetter}:${c.normalizedHeader}`),
  }));
  const structureFingerprint = crypto
    .createHash('sha256')
    .update(JSON.stringify(fingerprintPayload))
    .digest('hex');

  return {
    schemaVersion: 2,
    detectedVersion: detectWorkbookVersionLabel(filename, helpTexts),
    structureFingerprint,
    sheetCount: discoveredSheets.length,
    sheets: discoveredSheets,
    hasCalcChain: inspection.hasCalcChain,
    hasStylesXml: inspection.hasStylesXml,
    hasSharedStringsXml: inspection.hasSharedStringsXml,
    ...(Object.keys(masterLookupPreview).length > 0 ? { masterLookupPreview } : {}),
  };
}

/**
 * Re-inspects a single worksheet inside an uploaded .xlsx buffer at a specific
 * 1-based headerRow for live Master Admin header-row override previews.
 * Never mutates the workbook binary.
 */
export async function reInspectGstr1WorksheetAtRow(
  buffer: Buffer,
  sheetName: string,
  headerRow: number
): Promise<{
  sheetName: string;
  headerRow: number;
  columns: Gstr1DiscoveredColumn[];
  sampleRowStart: number;
  sampleRowEnd: number;
  sampleRowCount: number;
  formulaCellCountHeader: number;
  formulaCellCountData: number;
  rowCountTotal: number;
}> {
  if (!Number.isInteger(headerRow) || headerRow < 1 || headerRow > 50) {
    throw new Error('Header row must be an integer between 1 and 50.');
  }

  const inspection = await inspectXlsxOoxmlStructure(buffer);
  const targetMeta =
    inspection.sheetsMeta.find((s) => s.sheetName === sheetName) ||
    inspection.sheetsMeta.find(
      (s) => s.sheetName.trim().toLowerCase() === sheetName.trim().toLowerCase()
    );

  if (!targetMeta || !targetMeta.zipPath) {
    throw new Error(`Worksheet "${sheetName}" was not found in the stored workbook.`);
  }

  const zip = await JSZip.loadAsync(buffer);
  const sheetEntry = zip.file(targetMeta.zipPath);
  if (!sheetEntry) {
    throw new Error(`Worksheet XML part "${targetMeta.zipPath}" is missing in the stored workbook.`);
  }

  const sharedStringsEntry = zip.file('xl/sharedStrings.xml');
  const sharedStrings = sharedStringsEntry
    ? parseSharedStringsXml(await sharedStringsEntry.async('string'))
    : [];
  const sheetXml = await sheetEntry.async('string');
  const inspected = inspectWorksheetHeadersAtRow(sheetXml, sharedStrings, headerRow);

  return {
    sheetName: targetMeta.sheetName,
    headerRow,
    ...inspected,
  };
}

