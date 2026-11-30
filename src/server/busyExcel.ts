import ExcelJS from 'exceljs';
import fs from 'fs/promises';
import path from 'path';
import type { DocumentCategory, ExtractedInvoice } from '../shared/types.ts';
import { formatDateBusy } from '../shared/gstValidator.ts';
import { EXPORTS_DIR, resolveSafeStoragePath } from './storage.ts';

export const SALES_REGISTER_COLUMNS = [
  'Date',
  'GST No',
  'Receiver Name',
  'Ship to (Party Name)',
  'Ship to (Party GSTIN)',
  'Invoice No',
  'Item Name',
  'HSN Code',
  'Qty',
  'Units',
  'Rate',
  'Taxable Value',
  '%',
  'CGST',
  '%',
  'SGST',
  '%',
  'IGST',
  'Cess',
  'Inv. Value',
] as const;

export const PURCHASE_REGISTER_COLUMNS = [
  'Date',
  'GST No',
  'Name of Supplier',
  'Invoice No',
  'Item Name',
  'HSN Code',
  'Qty',
  'Units',
  'Price',
  'Taxable Value',
  '%',
  'CGST',
  '%',
  'SGST',
  '%',
  'IGST',
  'Cess',
  'Inv. Value',
] as const;

const MONTH_NAMES = [
  'January',
  'February',
  'March',
  'April',
  'May',
  'June',
  'July',
  'August',
  'September',
  'October',
  'November',
  'December',
];

export function deriveMonthAndYear(
  returnPeriod: string,
  financialYear: string,
  invoices: ExtractedInvoice[]
): { monthName: string; yearStr: string } {
  const rpMatch = (returnPeriod || '').trim().match(/^(\d{1,2})[-/](\d{4})$/);
  if (rpMatch) {
    const mIdx = Number(rpMatch[1]) - 1;
    return {
      monthName: MONTH_NAMES[mIdx] || rpMatch[1],
      yearStr: rpMatch[2],
    };
  }
  const firstDate = invoices.find((i) => /^\d{4}-\d{2}-\d{2}$/.test(i.invoiceDate))?.invoiceDate;
  if (firstDate) {
    const [y, m] = firstDate.split('-');
    return {
      monthName: MONTH_NAMES[Number(m) - 1] || m,
      yearStr: y,
    };
  }
  const fyStart = (financialYear || '').slice(0, 4) || String(new Date().getFullYear());
  return { monthName: returnPeriod || 'April', yearStr: fyStart };
}

export async function generateBusyExcelBuffer(params: {
  category: DocumentCategory;
  companyName: string;
  financialYear: string;
  returnPeriod: string;
  invoices: ExtractedInvoice[];
  allowNeedsReview?: boolean;
}): Promise<{ buffer: Buffer; rowCount: number; sheetName: string }> {
  const { category, companyName, financialYear, returnPeriod, invoices, allowNeedsReview = false } = params;

  if (invoices.length === 0) {
    throw new Error('No invoices available to export.');
  }

  const onHoldInvoices = invoices.filter(
    (inv) => inv.reviewStatus === 'On Hold' || inv.taxDiscrepancyResolution?.action === 'keep_on_hold'
  );
  if (onHoldInvoices.length > 0) {
    const invNos = onHoldInvoices.map((i) => i.invoiceNumber || `Page ${i.pageStart}`).join(', ');
    throw new Error(
      `Export blocked: ${onHoldInvoices.length} invoice(s) are currently On Hold (${invNos}). Resolve or exclude held invoices before exporting.`
    );
  }

  const errorInvoices = invoices.filter((inv) => inv.reviewStatus === 'Error');
  if (errorInvoices.length > 0) {
    const invNos = errorInvoices.map((i) => i.invoiceNumber || `Page ${i.pageStart}`).join(', ');
    throw new Error(
      `Export blocked: ${errorInvoices.length} invoice(s) have unresolved critical errors (${invNos}). Fix or exclude them before exporting.`
    );
  }

  if (!allowNeedsReview) {
    const pendingInvoices = invoices.filter((inv) => inv.reviewStatus !== 'Verified');
    if (pendingInvoices.length > 0) {
      throw new Error(
        `Export blocked: ${pendingInvoices.length} invoice(s) are still marked "Needs Review". Verify them first or explicitly choose to include reviewed items.`
      );
    }
  }

  const workbook = new ExcelJS.Workbook();
  workbook.creator = 'LEGOMARK GST SMART';
  workbook.created = new Date();

  const sheetName = 'Sheet1';
  const sheet = workbook.addWorksheet(sheetName);
  const headers = category === 'sales' ? [...SALES_REGISTER_COLUMNS] : [...PURCHASE_REGISTER_COLUMNS];
  const lastColLetter = category === 'sales' ? 'T' : 'R';
  const registerTitle = category === 'sales' ? 'SALES REGISTER' : 'PURCHASE REGISTER';
  const { monthName, yearStr } = deriveMonthAndYear(returnPeriod, financialYear, invoices);

  // Row 1: COMPANY NAME
  const row1 = sheet.getRow(1);
  row1.getCell(1).value = (companyName || 'COMPANY NAME').toUpperCase();
  sheet.mergeCells(`A1:${lastColLetter}1`);
  row1.getCell(1).font = { name: 'Calibri', size: 16, bold: true, color: { argb: 'FF000000' } };
  row1.getCell(1).alignment = { horizontal: 'center', vertical: 'middle' };
  row1.height = 26;

  // Row 2: SALES REGISTER / PURCHASE REGISTER
  const row2 = sheet.getRow(2);
  row2.getCell(1).value = registerTitle;
  sheet.mergeCells(`A2:${lastColLetter}2`);
  row2.getCell(1).font = { name: 'Calibri', size: 11, bold: true, color: { argb: 'FFFFFFFF' } };
  row2.getCell(1).fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF767171' } };
  row2.getCell(1).alignment = { horizontal: 'center', vertical: 'middle' };
  row2.height = 20;

  // Row 3: Month | <MonthName> | Year | <Year>
  const row3 = sheet.getRow(3);
  row3.height = 19;
  row3.getCell(1).value = 'Month';
  row3.getCell(1).font = { name: 'Calibri', size: 11, bold: true, color: { argb: 'FF000000' } };
  row3.getCell(1).fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFA9D08E' } };
  row3.getCell(1).alignment = { horizontal: 'right', vertical: 'middle' };

  row3.getCell(2).value = monthName;
  row3.getCell(2).font = { name: 'Calibri', size: 11, bold: true, color: { argb: 'FF000000' } };
  row3.getCell(2).fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFB4C6E7' } };
  row3.getCell(2).alignment = { horizontal: 'left', vertical: 'middle' };

  row3.getCell(3).value = 'Year';
  row3.getCell(3).font = { name: 'Calibri', size: 11, bold: true, color: { argb: 'FF000000' } };
  row3.getCell(3).fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFA9D08E' } };
  row3.getCell(3).alignment = { horizontal: 'right', vertical: 'middle' };

  row3.getCell(4).value = Number(yearStr) || yearStr;
  row3.getCell(4).font = { name: 'Calibri', size: 11, bold: true, color: { argb: 'FF000000' } };
  row3.getCell(4).fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFB4C6E7' } };
  row3.getCell(4).alignment = { horizontal: 'right', vertical: 'middle' };

  for (let col = 5; col <= headers.length; col++) {
    row3.getCell(col).fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFF2F2F2' } };
  }

  // Row 4: Exact BUSY Column Headers
  const row4 = sheet.getRow(4);
  row4.height = 20;
  headers.forEach((h, idx) => {
    const cell = row4.getCell(idx + 1);
    cell.value = h;
    cell.font = { name: 'Calibri', size: 10, bold: true, color: { argb: 'FF000000' } };
    cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFF4B084' } };
    cell.alignment = { horizontal: 'left', vertical: 'middle' };
    cell.border = {
      top: { style: 'thin', color: { argb: 'FFD9D9D9' } },
      bottom: { style: 'thin', color: { argb: 'FFBFBFBF' } },
    };
  });

  // Row 5 onward: Item-wise Invoice Data
  let currentRow = 5;
  let rowCount = 0;

  for (const inv of invoices) {
    const busyDate = formatDateBusy(inv.invoiceDate);
    const invTotalNum = Number(inv.computedInvoiceTotal || inv.aiInvoiceTotal || 0);

    for (const item of inv.items) {
      const qtyNum = Number(item.quantity || 1);
      const rateNum = Number(item.rate || 0);
      const taxableNum = Number(item.taxableValue || 0);
      const cgstPct = Number(item.cgstRate || 0);
      const cgstAmt = Number(item.cgstAmount || 0);
      const sgstPct = Number(item.sgstRate || 0);
      const sgstAmt = Number(item.sgstAmount || 0);
      const igstPct = Number(item.igstRate || 0);
      const igstAmt = Number(item.igstAmount || 0);
      const cessAmt = Number(item.cessAmount || 0);

      const rowValues =
        category === 'sales'
          ? [
              busyDate,
              inv.receiverGstin || '',
              inv.receiverName || '',
              inv.shipToName || inv.receiverName || '',
              inv.shipToGstin || inv.receiverGstin || '',
              inv.invoiceNumber || '',
              item.description || '',
              item.hsnCode || '',
              qtyNum,
              item.units || 'NOS',
              rateNum,
              taxableNum,
              cgstPct,
              cgstAmt,
              sgstPct,
              sgstAmt,
              igstPct,
              igstAmt,
              cessAmt,
              invTotalNum,
            ]
          : [
              busyDate,
              inv.supplierGstin || '',
              inv.supplierName || '',
              inv.invoiceNumber || '',
              item.description || '',
              item.hsnCode || '',
              qtyNum,
              item.units || 'NOS',
              rateNum,
              taxableNum,
              cgstPct,
              cgstAmt,
              sgstPct,
              sgstAmt,
              igstPct,
              igstAmt,
              cessAmt,
              invTotalNum,
            ];

      const row = sheet.getRow(currentRow);
      rowValues.forEach((val, idx) => {
        row.getCell(idx + 1).value = val;
      });
      currentRow++;
      rowCount++;

      const numericCols =
        category === 'sales'
          ? [9, 11, 12, 13, 14, 15, 16, 17, 18, 19, 20]
          : [7, 9, 10, 11, 12, 13, 14, 15, 16, 17, 18];

      for (const colIdx of numericCols) {
        row.getCell(colIdx).numFmt = '0.00';
        row.getCell(colIdx).alignment = { horizontal: 'right' };
      }
    }
  }

  headers.forEach((header, idx) => {
    const col = sheet.getColumn(idx + 1);
    if (header.includes('Name') || header === 'Item Name') {
      col.width = 28;
    } else if (header.includes('GST')) {
      col.width = 19;
    } else if (header === '%') {
      col.width = 8;
    } else if (header === 'Invoice No') {
      col.width = 18;
    } else if (header === 'Date') {
      col.width = 13;
    } else {
      col.width = Math.max(12, header.length + 4);
    }
  });

  sheet.views = [{ state: 'frozen', ySplit: 4 }];

  const arrayBuffer = await workbook.xlsx.writeBuffer();
  return {
    buffer: Buffer.from(arrayBuffer),
    rowCount,
    sheetName,
  };
}

export async function saveBusyExportFile(params: {
  clientId: string;
  category: DocumentCategory;
  financialYear: string;
  returnPeriod: string;
  buffer: Buffer;
}): Promise<{ filename: string; storedFilePath: string }> {
  const safeClientDir = resolveSafeStoragePath(EXPORTS_DIR, params.clientId);
  await fs.mkdir(safeClientDir, { recursive: true });
  const stamp = new Date().toISOString().replace(/[:.]/g, '-');
  const prefix = params.category === 'sales' ? 'BUSY_Sales_Register' : 'BUSY_Purchase_Register';
  const cleanPeriod = `${params.financialYear}_${params.returnPeriod}`.replace(/[^a-zA-Z0-9_-]/g, '_');
  const filename = `${prefix}_${cleanPeriod}_${stamp}.xlsx`;
  const fullPath = resolveSafeStoragePath(safeClientDir, filename);
  await fs.writeFile(fullPath, params.buffer);
  const relativeStored = path.relative(EXPORTS_DIR, fullPath);
  return { filename, storedFilePath: relativeStored };
}
