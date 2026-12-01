import JSZip from 'jszip';

export interface OoxmlSheetPatch {
  /** Exact worksheet tab name inside xl/workbook.xml (e.g., "b2b,sez,de", "hsn"). */
  sheetName: string;
  /** 1-based header row index (4 in the official GSTN GSTR-1 template). Rows 1..headerRow stay intact. */
  headerRow: number;
  /**
   * Data rows to write starting at headerRow + 1 (Row 5).
   * Each row is an array of [1-based column index, value].
   * Empty array clears all sample rows from headerRow + 1 onwards while preserving rows 1..headerRow.
   */
  rows: Array<Array<[number, string | number]>>;
}

export interface OoxmlWorkbookInspection {
  hasWorkbookXml: boolean;
  hasWorkbookRels: boolean;
  sheetPathsByName: Map<string, string>;
  sheetNames: string[];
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

  if (!workbookEntry || !relsEntry) {
    return {
      hasWorkbookXml: Boolean(workbookEntry),
      hasWorkbookRels: Boolean(relsEntry),
      sheetPathsByName: new Map(),
      sheetNames: [],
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
  const sheetRx = /<(?:[a-zA-Z0-9_]+:)?sheet\b([^>]*)\/?\s*>/g;
  let sheetMatch: RegExpExecArray | null;
  while ((sheetMatch = sheetRx.exec(workbookXml)) !== null) {
    const attrs = parseXmlAttributes(sheetMatch[1]);
    const name = attrs.name;
    const rId = attrs['r:id'] || attrs.id;
    if (name) {
      sheetNames.push(name);
      const targetPath = rId ? relTargetById.get(rId) : undefined;
      if (targetPath && zip.file(targetPath)) {
        sheetPathsByName.set(name, targetPath);
      }
    }
  }

  return {
    hasWorkbookXml: true,
    hasWorkbookRels: true,
    sheetPathsByName,
    sheetNames,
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
