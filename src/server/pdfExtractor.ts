import crypto from 'crypto';
import { GoogleGenAI, ThinkingLevel, Type } from '@google/genai';
import { PDFDocument } from 'pdf-lib';
import type {
  BatchChunkState,
  DocumentCategory,
  ExtractedInvoice,
  InvoiceDocType,
  InvoiceLineItem,
  TaxTreatment,
} from '../shared/types.ts';
import {
  captureOriginalExtractedSnapshot,
  d,
  detectDuplicatesInList,
  normalizeDate,
  normalizeInvoiceNumber,
  recalculateAndValidateInvoice,
} from '../shared/gstValidator.ts';

export const PRIMARY_EXTRACTION_MODEL = 'gemini-4-hydrogen';
export const MAX_EXTRACTION_ATTEMPTS = 3;
export const INITIAL_PDF_CHUNK_SIZE = 5;
export const LARGE_PDF_CHUNK_SIZE = 10;
export const LARGE_PDF_PAGE_THRESHOLD = 25;

/**
 * Validates actual PDF file bytes by checking for the `%PDF-` signature within the first 1024 bytes
 * (per ISO 32000 PDF specification), rather than relying on filename extension or MIME type alone.
 */
export function isValidPdfBuffer(buf: Buffer | Uint8Array): boolean {
  if (!buf || buf.length < 5) return false;
  const headerWindow = Buffer.from(buf.subarray(0, Math.min(buf.length, 1024))).toString('latin1');
  return headerWindow.includes('%PDF-');
}

export class ChunkExtractionPartialError extends Error {
  pageCount: number;
  chunks: BatchChunkState[];
  completedInvoices: ExtractedInvoice[];
  warnings: string[];

  constructor(
    message: string,
    details: {
      pageCount: number;
      chunks: BatchChunkState[];
      completedInvoices: ExtractedInvoice[];
      warnings: string[];
      cause?: unknown;
    }
  ) {
    super(message, details.cause !== undefined ? { cause: details.cause } : undefined);
    this.name = 'ChunkExtractionPartialError';
    this.pageCount = details.pageCount;
    this.chunks = details.chunks;
    this.completedInvoices = details.completedInvoices;
    this.warnings = details.warnings;
  }
}

export function getGeminiClient(): GoogleGenAI {
  const apiKey = process.env.GEMINI_API_KEY;
  if (!apiKey) {
    throw new Error('GEMINI_API_KEY is not configured on the server.');
  }
  return new GoogleGenAI({
    apiKey,
    httpOptions: {
      headers: {
        'User-Agent': 'aistudio-build',
      },
    },
  });
}

const INVOICE_EXTRACTION_SCHEMA = {
  type: Type.OBJECT,
  properties: {
    invoices: {
      type: Type.ARRAY,
      description: 'List of individual tax invoices, credit notes, or debit notes found in these pages.',
      items: {
        type: Type.OBJECT,
        properties: {
          pageStart: {
            type: Type.INTEGER,
            description: '1-based page number (relative to this chunk, starting at 1) where this invoice starts.',
          },
          pageEnd: {
            type: Type.INTEGER,
            description: '1-based page number (relative to this chunk) where this invoice ends.',
          },
          isContinuationFromPreviousPage: {
            type: Type.BOOLEAN,
            description: 'True only if this page continues an invoice started on an earlier page before this chunk without repeating the invoice header.',
          },
          docType: {
            type: Type.STRING,
            description: 'One of: Invoice, Credit Note, Debit Note',
          },
          invoiceNumber: {
            type: Type.STRING,
            description: 'Primary Tax Invoice / Bill Number (e.g. ASR-6664, SE/S332/2627, C1212627CAR13910). Do NOT use shipper/exporter reference numbers if a Tax Bill No is present.',
          },
          invoiceDate: {
            type: Type.STRING,
            description: 'Invoice date exactly as printed (or DD-MM-YYYY).',
          },
          supplierName: {
            type: Type.STRING,
            description: 'Legal/trade name of the supplier issuing the tax invoice.',
          },
          supplierGstin: {
            type: Type.STRING,
            description: '15-character GSTIN of the supplier, uppercase, no spaces. Empty string if not printed.',
          },
          receiverName: {
            type: Type.STRING,
            description: 'Legal/trade name of the Buyer / Bill-to party.',
          },
          receiverGstin: {
            type: Type.STRING,
            description: '15-character GSTIN of the Buyer / Bill-to party. Empty string if not printed.',
          },
          shipToName: {
            type: Type.STRING,
            description: 'Consignee / Ship-to party name if printed; otherwise empty string.',
          },
          shipToGstin: {
            type: Type.STRING,
            description: '15-character GSTIN of Consignee / Ship-to party if printed; otherwise empty string.',
          },
          placeOfSupply: {
            type: Type.STRING,
            description: 'Place of supply / state name or code if printed.',
          },
          taxTreatment: {
            type: Type.STRING,
            description: 'Explicitly observed tax structure: "intra" if CGST+SGST is charged, "inter" if IGST is charged, or "unknown" if unclear.',
          },
          reverseCharge: {
            type: Type.BOOLEAN,
            description: 'True only if reverse charge (RCM) is explicitly marked Yes.',
          },
          additionalCharges: {
            type: Type.NUMBER,
            description: 'Any invoice-level non-item additional charges in INR (0 if none).',
          },
          discountTotal: {
            type: Type.NUMBER,
            description: 'Any invoice-level discount in INR (0 if none).',
          },
          roundOff: {
            type: Type.NUMBER,
            description: 'Printed round-off adjustment in INR (positive or negative, 0 if not printed).',
          },
          printedTaxableTotal: {
            type: Type.NUMBER,
            description: 'Printed total taxable value before GST in INR.',
          },
          printedCgstTotal: {
            type: Type.NUMBER,
            description: 'Printed total CGST amount in INR (0 if IGST invoice).',
          },
          printedSgstTotal: {
            type: Type.NUMBER,
            description: 'Printed total SGST/UTGST amount in INR (0 if IGST invoice).',
          },
          printedIgstTotal: {
            type: Type.NUMBER,
            description: 'Printed total IGST amount in INR (0 if CGST+SGST invoice).',
          },
          printedCessTotal: {
            type: Type.NUMBER,
            description: 'Printed total Cess amount in INR (0 if none).',
          },
          printedInvoiceTotal: {
            type: Type.NUMBER,
            description: 'Final printed Payable / Total Invoice Amount in INR.',
          },
          items: {
            type: Type.ARRAY,
            description: 'All individual line items / service charges on this invoice (do NOT include tax summary rows like CGST/SGST/IGST/Round Off as line items).',
            items: {
              type: Type.OBJECT,
              properties: {
                description: {
                  type: Type.STRING,
                  description: 'Product or service description.',
                },
                hsnCode: {
                  type: Type.STRING,
                  description: 'HSN or SAC code exactly as printed. Return empty string "" if missing on the invoice—NEVER guess or fabricate.',
                },
                quantity: {
                  type: Type.NUMBER,
                  description: 'Quantity (default 1 if not printed for a service line).',
                },
                units: {
                  type: Type.STRING,
                  description: 'Unit of measurement (e.g., NOS, KGS, CTN, SER). Empty string if not printed.',
                },
                rate: {
                  type: Type.NUMBER,
                  description: 'Unit price/rate in INR (if billed in foreign currency like USD with exchange rate, use the converted INR rate/taxable amount).',
                },
                discount: {
                  type: Type.NUMBER,
                  description: 'Line item discount in INR (0 if none).',
                },
                taxableValue: {
                  type: Type.NUMBER,
                  description: 'Taxable value in INR for this line item before GST.',
                },
                gstRate: {
                  type: Type.NUMBER,
                  description: 'Total GST percentage for this line (e.g., 18, 12, 5, 28, 0).',
                },
                cgstRate: {
                  type: Type.NUMBER,
                  description: 'CGST % (e.g., 9 or 2.5, or 0 if IGST).',
                },
                cgstAmount: {
                  type: Type.NUMBER,
                  description: 'CGST amount in INR for this line if printed, else 0.',
                },
                sgstRate: {
                  type: Type.NUMBER,
                  description: 'SGST % (e.g., 9 or 2.5, or 0 if IGST).',
                },
                sgstAmount: {
                  type: Type.NUMBER,
                  description: 'SGST amount in INR for this line if printed, else 0.',
                },
                igstRate: {
                  type: Type.NUMBER,
                  description: 'IGST % (e.g., 18 or 5, or 0 if CGST+SGST).',
                },
                igstAmount: {
                  type: Type.NUMBER,
                  description: 'IGST amount in INR for this line if printed, else 0.',
                },
                cessAmount: {
                  type: Type.NUMBER,
                  description: 'Cess amount in INR for this line (0 if none).',
                },
              },
              required: ['description', 'hsnCode', 'quantity', 'rate', 'taxableValue', 'gstRate'],
            },
          },
        },
        required: [
          'pageStart',
          'pageEnd',
          'docType',
          'invoiceNumber',
          'invoiceDate',
          'supplierName',
          'receiverName',
          'taxTreatment',
          'printedInvoiceTotal',
          'items',
        ],
      },
    },
  },
  required: ['invoices'],
};

export interface RawAiItem {
  description?: string;
  hsnCode?: string;
  quantity?: number;
  units?: string;
  rate?: number;
  discount?: number;
  taxableValue?: number;
  gstRate?: number;
  cgstRate?: number;
  cgstAmount?: number;
  sgstRate?: number;
  sgstAmount?: number;
  igstRate?: number;
  igstAmount?: number;
  cessAmount?: number;
}

export interface RawAiInvoice {
  pageStart?: number;
  pageEnd?: number;
  isContinuationFromPreviousPage?: boolean;
  docType?: string;
  invoiceNumber?: string;
  invoiceDate?: string;
  supplierName?: string;
  supplierGstin?: string;
  receiverName?: string;
  receiverGstin?: string;
  shipToName?: string;
  shipToGstin?: string;
  placeOfSupply?: string;
  taxTreatment?: string;
  reverseCharge?: boolean;
  additionalCharges?: number;
  discountTotal?: number;
  roundOff?: number;
  printedTaxableTotal?: number;
  printedCgstTotal?: number;
  printedSgstTotal?: number;
  printedIgstTotal?: number;
  printedCessTotal?: number;
  printedInvoiceTotal?: number;
  items?: RawAiItem[];
}

export interface GeminiErrorClassification {
  retryable: boolean;
  statusCode?: number;
  errorStatus?: string;
  rawMessage: string;
}

export function classifyGeminiError(err: unknown): GeminiErrorClassification {
  const anyErr = err as {
    status?: number;
    statusCode?: number;
    code?: number;
    message?: string;
    cause?: unknown;
    error?: { code?: number; status?: string; message?: string };
  };
  const rawMessage = err instanceof Error ? err.message : String(err || 'Unknown Gemini error');
  let statusCode: number | undefined =
    typeof anyErr?.status === 'number'
      ? anyErr.status
      : typeof anyErr?.statusCode === 'number'
        ? anyErr.statusCode
        : typeof anyErr?.code === 'number'
          ? anyErr.code
          : typeof anyErr?.error?.code === 'number'
            ? anyErr.error.code
            : undefined;
  let errorStatus: string | undefined =
    typeof anyErr?.error?.status === 'string' ? anyErr.error.status : undefined;

  // Attempt to parse JSON payload embedded inside SDK error messages
  try {
    const jsonMatch = rawMessage.match(/\{[\s\S]*\}/);
    if (jsonMatch) {
      const parsed = JSON.parse(jsonMatch[0]) as {
        error?: { code?: number; status?: string; message?: string };
      };
      if (typeof parsed?.error?.code === 'number') {
        statusCode = parsed.error.code;
      }
      if (typeof parsed?.error?.status === 'string') {
        errorStatus = parsed.error.status;
      }
    }
  } catch {
    // ignore non-JSON message
  }

  const upper = rawMessage.toUpperCase();
  const causeObj = anyErr?.cause as { code?: string; message?: string } | undefined;
  const netCode = String(causeObj?.code || '').toUpperCase();
  const isRetryable5xx = statusCode !== undefined && statusCode >= 500 && statusCode < 600;

  if (
    isRetryable5xx ||
    statusCode === 429 ||
    errorStatus === 'UNAVAILABLE' ||
    errorStatus === 'RESOURCE_EXHAUSTED' ||
    errorStatus === 'INTERNAL' ||
    upper.includes('503') ||
    upper.includes('UNAVAILABLE') ||
    upper.includes('HIGH DEMAND') ||
    upper.includes('429') ||
    upper.includes('RESOURCE_EXHAUSTED') ||
    netCode === 'ECONNRESET' ||
    netCode === 'ETIMEDOUT' ||
    netCode === 'EAI_AGAIN' ||
    upper.includes('FETCH FAILED')
  ) {
    return {
      retryable: true,
      statusCode: statusCode ?? (upper.includes('429') ? 429 : 503),
      errorStatus,
      rawMessage,
    };
  }

  return {
    retryable: false,
    statusCode,
    errorStatus,
    rawMessage,
  };
}

export function formatFriendlyGeminiError(err: unknown): string {
  const info = classifyGeminiError(err);
  const upper = info.rawMessage.toUpperCase();

  if (info.statusCode === 503 || info.errorStatus === 'UNAVAILABLE' || upper.includes('HIGH DEMAND')) {
    return 'The Gemini AI extraction service is temporarily experiencing high demand (HTTP 503). Your uploaded PDF and batch have been preserved—please retry in a moment.';
  }
  if (info.statusCode === 429 || info.errorStatus === 'RESOURCE_EXHAUSTED') {
    return 'Gemini API rate or quota limit was reached (HTTP 429). Your uploaded PDF and batch have been preserved—please wait briefly and retry.';
  }
  if (info.statusCode && info.statusCode >= 500) {
    return `Temporary Gemini AI server error (HTTP ${info.statusCode}). Your uploaded PDF and batch have been preserved—please retry.`;
  }
  if (
    info.statusCode === 400 ||
    info.statusCode === 401 ||
    info.statusCode === 403 ||
    upper.includes('API_KEY_INVALID') ||
    upper.includes('PERMISSION_DENIED') ||
    upper.includes('GEMINI_API_KEY')
  ) {
    return 'Gemini API key is missing, invalid, or lacks permission. Please verify GEMINI_API_KEY in server configuration.';
  }
  if (info.statusCode === 404 || upper.includes('NOT_FOUND')) {
    return 'Configured Gemini model was not found (HTTP 404). Please verify model settings.';
  }
  return info.rawMessage || 'Invoice extraction failed due to an unexpected error. Please retry the saved batch.';
}

export function computeBackoffDelayMs(
  attempt: number,
  baseDelayMs = 1200,
  maxJitterMs = 600,
  randomFn: () => number = Math.random
): number {
  const exponential = baseDelayMs * Math.pow(2, Math.max(0, attempt - 1));
  const jitter = Math.floor(randomFn() * maxJitterMs);
  return exponential + jitter;
}

function defaultSleep(ms: number): Promise<void> {
  return new Promise((resolve) => setTimeout(resolve, ms));
}

export async function inspectPdfPageCount(pdfBuffer: Buffer): Promise<number> {
  const doc = await PDFDocument.load(pdfBuffer, { ignoreEncryption: true });
  return doc.getPageCount();
}

export async function createPdfPageSlice(
  sourceDoc: PDFDocument,
  startIdxZeroBased: number,
  endIdxZeroBasedInclusive: number
): Promise<Buffer> {
  const chunkDoc = await PDFDocument.create();
  const indices: number[] = [];
  for (let i = startIdxZeroBased; i <= endIdxZeroBasedInclusive; i++) {
    indices.push(i);
  }
  const copiedPages = await chunkDoc.copyPages(sourceDoc, indices);
  for (const page of copiedPages) {
    chunkDoc.addPage(page);
  }
  const bytes = await chunkDoc.save();
  return Buffer.from(bytes);
}

function buildExtractionPrompt(
  chunkPageCount: number,
  category: DocumentCategory,
  clientName: string,
  clientGstin: string
): string {
  return [
    `You are an expert Indian GST accounting document OCR & extraction engineer.`,
    `Analyze all ${chunkPageCount} pages in this PDF chunk of scanned ${category.toUpperCase()} GST documents for client "${clientName}" (GSTIN: ${clientGstin}).`,
    `Instructions:`,
    `1. Identify every individual tax invoice, credit note, or debit note and its exact 1-based pageStart and pageEnd within this ${chunkPageCount}-page chunk.`,
    `2. If a single invoice spans multiple pages within this chunk, combine all its line items into ONE invoice entry with the full pageStart..pageEnd range.`,
    `3. If page 1 of this chunk is a continuation page of an invoice that started before this chunk (for example "Page 2 of 2" without repeating the invoice header), set isContinuationFromPreviousPage to true and extract all line items and final totals visible on the page.`,
    `4. Extract supplier & receiver names and 15-character GSTINs accurately (never confuse O vs 0, I vs 1, Z vs 2, S vs 5).`,
    `5. For logistics/freight invoices that show both a Tax "Bill NO." (e.g. ASR-6664, SE/S332/2627) and an exporter reference "Inv No." (e.g. KSE/03/26-27, H-072/26-27), ALWAYS extract the Tax "Bill NO." as invoiceNumber.`,
    `6. For line items: extract ONLY actual goods/services line items. Do NOT include tax lines (CGST, SGST, IGST) or Round Off rows as line items; instead put taxes into printedCgstTotal/printedSgstTotal/printedIgstTotal and round off into roundOff.`,
    `7. If a table lists line items whose "Amount (INR)" column is tax-inclusive (e.g. Rate 2500 + 18% GST = Amount 2950), put 2500 in rate and taxableValue, and 18 in gstRate. Never put the tax-inclusive amount into taxableValue.`,
    `8. If a line item does NOT print an HSN/SAC code on the invoice, leave hsnCode as "". NEVER guess or invent an HSN/SAC code.`,
    `9. If billed in foreign currency (e.g. USD with Ex Rate) showing a converted INR Total Amount, use the INR converted amount as rate and taxableValue.`,
    `10. Report printedTaxableTotal, printedCgstTotal, printedSgstTotal, printedIgstTotal, and printedInvoiceTotal (the final Payable total in INR) verbatim as printed on the document.`,
  ].join('\n');
}

async function callGeminiModelOnce(
  ai: GoogleGenAI,
  model: string,
  chunkPdfBuffer: Buffer,
  chunkPageCount: number,
  category: DocumentCategory,
  clientName: string,
  clientGstin: string
): Promise<RawAiInvoice[]> {
  const prompt = buildExtractionPrompt(chunkPageCount, category, clientName, clientGstin);
  const useThinkingLow = model.startsWith('gemini-4') || model.startsWith('gemini-3');

  const response = await ai.models.generateContent({
    model,
    contents: {
      parts: [
        {
          inlineData: {
            mimeType: 'application/pdf',
            data: chunkPdfBuffer.toString('base64'),
          },
        },
        { text: prompt },
      ],
    },
    config: {
      ...(useThinkingLow ? { thinkingConfig: { thinkingLevel: ThinkingLevel.LOW } } : {}),
      responseMimeType: 'application/json',
      responseSchema: INVOICE_EXTRACTION_SCHEMA,
    },
  });

  const rawText = (response.text || '{}').trim();
  let parsed: { invoices?: RawAiInvoice[] };
  try {
    parsed = JSON.parse(rawText) as { invoices?: RawAiInvoice[] };
  } catch {
    throw new Error('Gemini returned malformed JSON during PDF extraction.');
  }

  return Array.isArray(parsed.invoices) ? parsed.invoices : [];
}

export type ChunkExtractorFn = (params: {
  model: string;
  chunkPdfBuffer: Buffer;
  chunkPageCount: number;
  startPageZeroBased: number;
  endPageZeroBased: number;
}) => Promise<RawAiInvoice[]>;

export async function callWithRetry<T>(
  operation: (attempt: number) => Promise<T>,
  options?: {
    maxAttempts?: number;
    baseDelayMs?: number;
    maxJitterMs?: number;
    sleepFn?: (ms: number) => Promise<void>;
    randomFn?: () => number;
  }
): Promise<T> {
  const maxAttempts = options?.maxAttempts ?? MAX_EXTRACTION_ATTEMPTS;
  const baseDelayMs = options?.baseDelayMs ?? 1200;
  const maxJitterMs = options?.maxJitterMs ?? 600;
  const sleepFn = options?.sleepFn ?? defaultSleep;
  const randomFn = options?.randomFn ?? Math.random;

  let lastError: unknown;
  for (let attempt = 1; attempt <= maxAttempts; attempt++) {
    try {
      return await operation(attempt);
    } catch (err) {
      lastError = err;
      const classification = classifyGeminiError(err);
      if (!classification.retryable || attempt >= maxAttempts) {
        throw err;
      }
      const delayMs = computeBackoffDelayMs(attempt, baseDelayMs, maxJitterMs, randomFn);
      await sleepFn(delayMs);
    }
  }
  throw lastError;
}

function normalizeDocType(raw: string | undefined): InvoiceDocType {
  const lower = (raw || '').toLowerCase();
  if (lower.includes('credit')) return 'Credit Note';
  if (lower.includes('debit')) return 'Debit Note';
  return 'Invoice';
}

function normalizeTaxTreatment(raw: string | undefined): TaxTreatment {
  const lower = (raw || '').toLowerCase();
  if (lower === 'intra' || lower.includes('cgst')) return 'intra';
  if (lower === 'inter' || lower.includes('igst')) return 'inter';
  return 'unknown';
}

interface RawPositionedInvoice {
  absStart: number;
  absEnd: number;
  raw: RawAiInvoice;
}

export function convertRawToCandidateInvoice(params: {
  absStart: number;
  absEnd: number;
  raw: RawAiInvoice;
  batchId: string;
  clientId: string;
  category: DocumentCategory;
  financialYear: string;
  returnPeriod: string;
  now: string;
}): ExtractedInvoice {
  const { raw, absStart, absEnd, now } = params;
  const items: InvoiceLineItem[] = (raw.items || []).map((it, idx) => {
    const qty = d(it.quantity ?? 1);
    const taxableVal = d(it.taxableValue ?? 0);
    const rate = d(it.rate ?? (qty.gt(0) ? taxableVal.div(qty) : taxableVal));
    const gstRate = d(it.gstRate ?? 0);

    return {
      id: crypto.randomUUID(),
      slNo: idx + 1,
      description: (it.description || '').trim(),
      hsnCode: (it.hsnCode || '').trim(),
      quantity: qty.eq(0) ? '1' : qty.toString(),
      units: (it.units || '').trim() || 'NOS',
      rate: rate.toFixed(2),
      discount: d(it.discount ?? 0).toFixed(2),
      taxableValue: taxableVal.toFixed(2),
      gstRate: gstRate.toString(),
      cgstRate: d(it.cgstRate ?? 0).toString(),
      cgstAmount: d(it.cgstAmount ?? 0).toFixed(2),
      sgstRate: d(it.sgstRate ?? 0).toString(),
      sgstAmount: d(it.sgstAmount ?? 0).toFixed(2),
      igstRate: d(it.igstRate ?? 0).toString(),
      igstAmount: d(it.igstAmount ?? 0).toFixed(2),
      cessAmount: d(it.cessAmount ?? 0).toFixed(2),
      lineTotal: '0.00',
    };
  });

  const invNo = (raw.invoiceNumber || '').trim();
  return {
    id: crypto.randomUUID(),
    batchId: params.batchId,
    clientId: params.clientId,
    category: params.category,
    financialYear: params.financialYear,
    returnPeriod: params.returnPeriod,
    pageStart: absStart,
    pageEnd: absEnd,
    docType: normalizeDocType(raw.docType),
    invoiceNumber: invNo,
    normalizedInvoiceNo: normalizeInvoiceNumber(invNo),
    invoiceDate: normalizeDate(raw.invoiceDate),
    supplierName: (raw.supplierName || '').trim(),
    supplierGstin: (raw.supplierGstin || '').trim().toUpperCase(),
    receiverName: (raw.receiverName || '').trim(),
    receiverGstin: (raw.receiverGstin || '').trim().toUpperCase(),
    shipToName: (raw.shipToName || '').trim(),
    shipToGstin: (raw.shipToGstin || '').trim().toUpperCase(),
    placeOfSupply: (raw.placeOfSupply || '').trim(),
    taxTreatment: normalizeTaxTreatment(raw.taxTreatment),
    reverseCharge: Boolean(raw.reverseCharge),
    additionalCharges: d(raw.additionalCharges ?? 0).toFixed(2),
    discountTotal: d(raw.discountTotal ?? 0).toFixed(2),
    roundOff: d(raw.roundOff ?? 0).toFixed(2),
    aiTaxableTotal: d(raw.printedTaxableTotal ?? 0).toFixed(2),
    aiCgstTotal: d(raw.printedCgstTotal ?? 0).toFixed(2),
    aiSgstTotal: d(raw.printedSgstTotal ?? 0).toFixed(2),
    aiIgstTotal: d(raw.printedIgstTotal ?? 0).toFixed(2),
    aiCessTotal: d(raw.printedCessTotal ?? 0).toFixed(2),
    aiInvoiceTotal: d(raw.printedInvoiceTotal ?? 0).toFixed(2),
    computedTaxableTotal: '0.00',
    computedCgstTotal: '0.00',
    computedSgstTotal: '0.00',
    computedIgstTotal: '0.00',
    computedCessTotal: '0.00',
    computedInvoiceTotal: '0.00',
    items,
    validationIssues: [],
    reviewStatus: 'Needs Review',
    humanVerified: false,
    createdAt: now,
    updatedAt: now,
  };
}

export function mergeExtractedInvoicesAcrossPages(
  positioned: RawPositionedInvoice[],
  meta: {
    batchId: string;
    clientId: string;
    category: DocumentCategory;
    financialYear: string;
    returnPeriod: string;
    now: string;
  }
): ExtractedInvoice[] {
  const sorted = [...positioned].sort((a, b) => a.absStart - b.absStart || a.absEnd - b.absEnd);
  const collected: ExtractedInvoice[] = [];
  const seenKeys = new Set<string>();

  for (const item of sorted) {
    const candidate = convertRawToCandidateInvoice({
      absStart: item.absStart,
      absEnd: item.absEnd,
      raw: item.raw,
      ...meta,
    });

    const dedupeKey = `${candidate.pageStart}-${candidate.pageEnd}::${candidate.normalizedInvoiceNo}::${candidate.supplierGstin}`;
    if (candidate.normalizedInvoiceNo && seenKeys.has(dedupeKey)) {
      continue;
    }

    const prev = collected[collected.length - 1];
    const sameInvoiceAcrossBoundary = Boolean(
      prev &&
        prev.normalizedInvoiceNo &&
        prev.normalizedInvoiceNo === candidate.normalizedInvoiceNo &&
        (!prev.supplierGstin || !candidate.supplierGstin || prev.supplierGstin === candidate.supplierGstin) &&
        candidate.pageStart <= prev.pageEnd + 1
    );

    const explicitContinuation = Boolean(
      prev &&
        candidate.pageStart <= prev.pageEnd + 1 &&
        (item.raw.isContinuationFromPreviousPage || !candidate.invoiceNumber)
    );

    if (prev && (sameInvoiceAcrossBoundary || explicitContinuation)) {
      prev.pageEnd = Math.max(prev.pageEnd, candidate.pageEnd);
      prev.items = [...prev.items, ...candidate.items].map((line, idx) => ({
        ...line,
        slNo: idx + 1,
      }));
      if (!prev.invoiceDate && candidate.invoiceDate) prev.invoiceDate = candidate.invoiceDate;
      if (!prev.supplierName && candidate.supplierName) prev.supplierName = candidate.supplierName;
      if (!prev.receiverName && candidate.receiverName) prev.receiverName = candidate.receiverName;
      if (!prev.supplierGstin && candidate.supplierGstin) prev.supplierGstin = candidate.supplierGstin;
      if (!prev.receiverGstin && candidate.receiverGstin) prev.receiverGstin = candidate.receiverGstin;
      if (!prev.placeOfSupply && candidate.placeOfSupply) prev.placeOfSupply = candidate.placeOfSupply;
      if (prev.taxTreatment === 'unknown' && candidate.taxTreatment !== 'unknown') {
        prev.taxTreatment = candidate.taxTreatment;
      }
      if (d(candidate.aiInvoiceTotal).gt(d(prev.aiInvoiceTotal))) {
        prev.aiInvoiceTotal = candidate.aiInvoiceTotal;
        prev.aiTaxableTotal = candidate.aiTaxableTotal;
        prev.aiCgstTotal = candidate.aiCgstTotal;
        prev.aiSgstTotal = candidate.aiSgstTotal;
        prev.aiIgstTotal = candidate.aiIgstTotal;
        prev.aiCessTotal = candidate.aiCessTotal;
        prev.roundOff = candidate.roundOff;
      }
    } else {
      if (candidate.normalizedInvoiceNo) {
        seenKeys.add(dedupeKey);
      }
      collected.push(candidate);
    }
  }

  return collected;
}

export function mergeBatchInvoicesPreservingExisting(
  existingBatchInvoices: ExtractedInvoice[],
  newlyExtractedInvoices: ExtractedInvoice[]
): ExtractedInvoice[] {
  const result: ExtractedInvoice[] = existingBatchInvoices.map((inv) => ({ ...inv }));

  for (const candidate of newlyExtractedInvoices) {
    const matchingExisting = result.find((existing) => {
      const sameNo = Boolean(
        existing.normalizedInvoiceNo &&
          candidate.normalizedInvoiceNo &&
          existing.normalizedInvoiceNo === candidate.normalizedInvoiceNo &&
          (!existing.supplierGstin ||
            !candidate.supplierGstin ||
            existing.supplierGstin === candidate.supplierGstin)
      );
      const overlappingSamePages =
        existing.pageStart === candidate.pageStart && existing.pageEnd === candidate.pageEnd;
      return sameNo || (existing.humanVerified && overlappingSamePages);
    });

    if (matchingExisting) {
      // Never overwrite or duplicate an already-verified invoice
      if (matchingExisting.humanVerified) {
        continue;
      }
      // If the candidate extends an adjacent page of the same unverified invoice across a chunk boundary, merge cleanly
      if (candidate.pageStart > matchingExisting.pageEnd && candidate.pageStart <= matchingExisting.pageEnd + 1) {
        matchingExisting.pageEnd = Math.max(matchingExisting.pageEnd, candidate.pageEnd);
        matchingExisting.items = [...matchingExisting.items, ...candidate.items].map((line, idx) => ({
          ...line,
          slNo: idx + 1,
        }));
        if (d(candidate.aiInvoiceTotal).gt(d(matchingExisting.aiInvoiceTotal))) {
          matchingExisting.aiInvoiceTotal = candidate.aiInvoiceTotal;
          matchingExisting.aiTaxableTotal = candidate.aiTaxableTotal;
          matchingExisting.aiCgstTotal = candidate.aiCgstTotal;
          matchingExisting.aiSgstTotal = candidate.aiSgstTotal;
          matchingExisting.aiIgstTotal = candidate.aiIgstTotal;
          matchingExisting.aiCessTotal = candidate.aiCessTotal;
          matchingExisting.roundOff = candidate.roundOff;
        }
        continue;
      }
      // Otherwise skip duplicating an already extracted invoice from a prior completed chunk
      continue;
    }

    // Check if candidate is an explicit continuation of an immediately preceding unverified invoice from an earlier chunk
    const adjacentPrev = result.find(
      (existing) =>
        !existing.humanVerified &&
        !candidate.invoiceNumber &&
        candidate.pageStart === existing.pageEnd + 1
    );
    if (adjacentPrev) {
      adjacentPrev.pageEnd = Math.max(adjacentPrev.pageEnd, candidate.pageEnd);
      adjacentPrev.items = [...adjacentPrev.items, ...candidate.items].map((line, idx) => ({
        ...line,
        slNo: idx + 1,
      }));
      if (d(candidate.aiInvoiceTotal).gt(d(adjacentPrev.aiInvoiceTotal))) {
        adjacentPrev.aiInvoiceTotal = candidate.aiInvoiceTotal;
        adjacentPrev.aiTaxableTotal = candidate.aiTaxableTotal;
        adjacentPrev.aiCgstTotal = candidate.aiCgstTotal;
        adjacentPrev.aiSgstTotal = candidate.aiSgstTotal;
        adjacentPrev.aiIgstTotal = candidate.aiIgstTotal;
        adjacentPrev.aiCessTotal = candidate.aiCessTotal;
        adjacentPrev.roundOff = candidate.roundOff;
      }
      continue;
    }

    result.push(candidate);
  }

  return result.sort((a, b) => a.pageStart - b.pageStart || a.pageEnd - b.pageEnd);
}

function summarizeChunkProgress(chunks: BatchChunkState[]) {
  let completedChunks = 0;
  let pendingChunks = 0;
  let failedChunks = 0;
  let completedPages = 0;
  for (const c of chunks) {
    if (c.status === 'completed') {
      completedChunks++;
      completedPages += c.pageEnd - c.pageStart + 1;
    } else if (c.status === 'failed') {
      failedChunks++;
    } else {
      pendingChunks++;
    }
  }
  return {
    totalChunks: chunks.length,
    completedChunks,
    pendingChunks,
    failedChunks,
    completedPages,
  };
}

export async function processPdfBatchWithGemini(params: {
  pdfBuffer: Buffer;
  batchId: string;
  clientId: string;
  clientName: string;
  clientGstin: string;
  category: DocumentCategory;
  financialYear: string;
  returnPeriod: string;
  existingClientInvoices: ExtractedInvoice[];
  // Optional existing invoices & chunk state for partial-failure retry without duplicating verified records
  existingBatchInvoices?: ExtractedInvoice[];
  initialChunks?: BatchChunkState[];
  chunkSize?: number;
  // Optional progress callback for live extraction loader
  onProgress?: (progress: {
    status: 'reading_pdf' | 'extracting' | 'validating';
    stage: string;
    completedPages: number;
    totalPages: number;
    currentPageRange?: string;
    totalChunks?: number;
    completedChunks?: number;
    pendingChunks?: number;
    failedChunks?: number;
    chunks?: BatchChunkState[];
  }) => void;
  // Optional incremental persistence hook fired after each chunk completes or fails
  onChunkStateChange?: (state: {
    pageCount: number;
    chunks: BatchChunkState[];
    completedInvoicesSoFar: ExtractedInvoice[];
    warnings: string[];
  }) => Promise<void> | void;
  // Optional dependency overrides for unit testing
  customChunkExtractor?: ChunkExtractorFn;
  fallbackModelOverride?: string;
  sleepFn?: (ms: number) => Promise<void>;
  baseDelayMs?: number;
  maxJitterMs?: number;
}): Promise<{
  pageCount: number;
  invoices: ExtractedInvoice[];
  warnings: string[];
  chunks: BatchChunkState[];
}> {
  params.onProgress?.({
    status: 'reading_pdf',
    stage: 'Reading PDF pages...',
    completedPages: 0,
    totalPages: 0,
  });
  const sourceDoc = await PDFDocument.load(params.pdfBuffer, { ignoreEncryption: true });
  const pageCount = sourceDoc.getPageCount();
  if (pageCount === 0) {
    throw new Error('Uploaded PDF has 0 pages.');
  }

  const effectiveChunkSize =
    params.chunkSize ??
    (pageCount > LARGE_PDF_PAGE_THRESHOLD ? LARGE_PDF_CHUNK_SIZE : INITIAL_PDF_CHUNK_SIZE);

  const nowInit = new Date().toISOString();
  const chunks: BatchChunkState[] =
    params.initialChunks && params.initialChunks.length > 0
      ? params.initialChunks.map((c) => ({
          ...c,
          status: c.status === 'completed' ? 'completed' : 'pending',
          ...(c.status === 'completed' ? {} : { errorMessage: undefined }),
          updatedAt: nowInit,
        }))
      : (() => {
          const list: BatchChunkState[] = [];
          let chunkIndex = 0;
          for (let startZero = 0; startZero < pageCount; startZero += effectiveChunkSize) {
            const endZero = Math.min(pageCount - 1, startZero + effectiveChunkSize - 1);
            list.push({
              chunkIndex: chunkIndex++,
              pageStart: startZero + 1,
              pageEnd: endZero + 1,
              status: 'pending',
              extractedInvoiceCount: 0,
              updatedAt: nowInit,
            });
          }
          return list;
        })();

  const initCounts = summarizeChunkProgress(chunks);
  params.onProgress?.({
    status: 'extracting',
    stage: `Prepared ${chunks.length} page chunk(s) across ${pageCount} page(s)...`,
    completedPages: initCounts.completedPages,
    totalPages: pageCount,
    totalChunks: initCounts.totalChunks,
    completedChunks: initCounts.completedChunks,
    pendingChunks: initCounts.pendingChunks,
    failedChunks: initCounts.failedChunks,
    chunks: chunks.map((c) => ({ ...c })),
  });

  const ai = params.customChunkExtractor ? null : getGeminiClient();
  const configuredFallbackModel = (
    params.fallbackModelOverride ?? process.env.GEMINI_FALLBACK_MODEL ?? ''
  ).trim();
  const fallbackModel =
    configuredFallbackModel && configuredFallbackModel !== PRIMARY_EXTRACTION_MODEL
      ? configuredFallbackModel
      : '';

  const warnings: string[] = [];
  const positionedResults: RawPositionedInvoice[] = [];
  const existingBatchInvoices = params.existingBatchInvoices || [];

  const buildCurrentInvoices = (): ExtractedInvoice[] => {
    const now = new Date().toISOString();
    const mergedNew = mergeExtractedInvoicesAcrossPages(positionedResults, {
      batchId: params.batchId,
      clientId: params.clientId,
      category: params.category,
      financialYear: params.financialYear,
      returnPeriod: params.returnPeriod,
      now,
    });

    const validatedNew = mergedNew.map((inv) => {
      const validated = recalculateAndValidateInvoice({ ...inv, humanVerified: false });
      return {
        ...validated,
        originalExtractedSnapshot: captureOriginalExtractedSnapshot(validated),
      };
    });

    const combinedBatch =
      existingBatchInvoices.length > 0
        ? mergeBatchInvoicesPreservingExisting(existingBatchInvoices, validatedNew).map((inv) =>
            inv.humanVerified
              ? inv
              : {
                  ...recalculateAndValidateInvoice({ ...inv, humanVerified: false }),
                  originalExtractedSnapshot: captureOriginalExtractedSnapshot(inv),
                }
          )
        : validatedNew;

    const priorOtherBatchInvoices = params.existingClientInvoices.filter(
      (i) => i.batchId !== params.batchId
    );
    const combinedForDupCheck = [...priorOtherBatchInvoices, ...combinedBatch];
    const dupCheckedAll = detectDuplicatesInList(combinedForDupCheck);
    const batchIds = new Set(combinedBatch.map((v) => v.id));
    return dupCheckedAll
      .filter((inv) => batchIds.has(inv.id))
      .sort((a, b) => a.pageStart - b.pageStart || a.pageEnd - b.pageEnd);
  };

  const invokeModelForRange = async (
    model: string,
    startZero: number,
    endZero: number
  ): Promise<RawPositionedInvoice[]> => {
    const sliceCount = endZero - startZero + 1;
    const chunkBuf =
      sliceCount === pageCount
        ? params.pdfBuffer
        : await createPdfPageSlice(sourceDoc, startZero, endZero);

    const rawInvoices = await callWithRetry(
      () => {
        if (params.customChunkExtractor) {
          return params.customChunkExtractor({
            model,
            chunkPdfBuffer: chunkBuf,
            chunkPageCount: sliceCount,
            startPageZeroBased: startZero,
            endPageZeroBased: endZero,
          });
        }
        return callGeminiModelOnce(
          ai!,
          model,
          chunkBuf,
          sliceCount,
          params.category,
          params.clientName,
          params.clientGstin
        );
      },
      {
        maxAttempts: MAX_EXTRACTION_ATTEMPTS,
        baseDelayMs: params.baseDelayMs,
        maxJitterMs: params.maxJitterMs,
        sleepFn: params.sleepFn,
      }
    );

    return rawInvoices.map((raw) => {
      const localStart = Math.max(1, Math.min(sliceCount, Number(raw.pageStart || 1)));
      const localEnd = Math.max(localStart, Math.min(sliceCount, Number(raw.pageEnd || localStart)));
      return {
        absStart: startZero + localStart,
        absEnd: startZero + localEnd,
        raw,
      };
    });
  };

  const extractRangeAdaptively = async (
    startZero: number,
    endZero: number,
    collector: RawPositionedInvoice[]
  ): Promise<void> => {
    const sliceCount = endZero - startZero + 1;
    try {
      const items = await invokeModelForRange(PRIMARY_EXTRACTION_MODEL, startZero, endZero);
      collector.push(...items);
      return;
    } catch (err) {
      const classification = classifyGeminiError(err);
      if (!classification.retryable) {
        throw new Error(formatFriendlyGeminiError(err), { cause: err });
      }

      // Reduce chunk size carefully while preserving page ordering and multi-page continuity
      if (sliceCount > 1) {
        const nextChunkSize = sliceCount > 5 ? 5 : sliceCount >= 4 ? 2 : 1;
        warnings.push(
          `Pages ${startZero + 1}–${endZero + 1} experienced temporary upstream load; reduced chunk size to ${nextChunkSize} page(s) to complete extraction.`
        );
        for (let subStart = startZero; subStart <= endZero; subStart += nextChunkSize) {
          const subEnd = Math.min(endZero, subStart + nextChunkSize - 1);
          await extractRangeAdaptively(subStart, subEnd, collector);
        }
        return;
      }

      // Already at 1-page chunk and primary model exhausted retries; use alternative model ONLY if explicitly configured
      if (fallbackModel) {
        try {
          const items = await invokeModelForRange(fallbackModel, startZero, endZero);
          collector.push(...items);
          warnings.push(
            `Page ${startZero + 1} used configured alternative model "${fallbackModel}" after "${PRIMARY_EXTRACTION_MODEL}" returned temporary errors.`
          );
          return;
        } catch (fallbackErr) {
          throw new Error(formatFriendlyGeminiError(fallbackErr), { cause: fallbackErr });
        }
      }

      throw new Error(formatFriendlyGeminiError(err), { cause: err });
    }
  };

  // Process chunks sequentially so page ordering, multi-page invoices, and rate limits stay predictable
  for (const chunk of chunks) {
    if (chunk.status === 'completed') {
      continue;
    }

    const pageRangeLabel = `${chunk.pageStart}–${chunk.pageEnd}`;
    chunk.status = 'processing';
    chunk.updatedAt = new Date().toISOString();
    const beforeCounts = summarizeChunkProgress(chunks);
    params.onProgress?.({
      status: 'extracting',
      stage: `Processing pages ${pageRangeLabel} of ${pageCount} (chunk ${chunk.chunkIndex + 1} of ${chunks.length})...`,
      completedPages: beforeCounts.completedPages,
      totalPages: pageCount,
      currentPageRange: pageRangeLabel,
      totalChunks: beforeCounts.totalChunks,
      completedChunks: beforeCounts.completedChunks,
      pendingChunks: beforeCounts.pendingChunks,
      failedChunks: beforeCounts.failedChunks,
      chunks: chunks.map((c) => ({ ...c })),
    });

    const chunkCollected: RawPositionedInvoice[] = [];
    try {
      await extractRangeAdaptively(chunk.pageStart - 1, chunk.pageEnd - 1, chunkCollected);
      positionedResults.push(...chunkCollected);
      chunk.status = 'completed';
      chunk.extractedInvoiceCount = chunkCollected.length;
      delete chunk.errorMessage;
      chunk.updatedAt = new Date().toISOString();

      const afterCounts = summarizeChunkProgress(chunks);
      const invoicesSoFar = buildCurrentInvoices();
      if (params.onChunkStateChange) {
        await params.onChunkStateChange({
          pageCount,
          chunks: chunks.map((c) => ({ ...c })),
          completedInvoicesSoFar: invoicesSoFar,
          warnings: [...warnings],
        });
      }

      params.onProgress?.({
        status: 'extracting',
        stage:
          afterCounts.completedPages >= pageCount
            ? `Processed all ${pageCount} pages. Validating GST calculations...`
            : `Completed pages ${pageRangeLabel} (${afterCounts.completedPages} of ${pageCount} pages)...`,
        completedPages: afterCounts.completedPages,
        totalPages: pageCount,
        currentPageRange: pageRangeLabel,
        totalChunks: afterCounts.totalChunks,
        completedChunks: afterCounts.completedChunks,
        pendingChunks: afterCounts.pendingChunks,
        failedChunks: afterCounts.failedChunks,
        chunks: chunks.map((c) => ({ ...c })),
      });
    } catch (err) {
      const friendlyMsg = formatFriendlyGeminiError(
        err instanceof Error && err.cause ? err.cause : err
      );
      chunk.status = 'failed';
      chunk.errorMessage = friendlyMsg;
      chunk.updatedAt = new Date().toISOString();

      const failCounts = summarizeChunkProgress(chunks);
      const invoicesSoFar = buildCurrentInvoices();
      if (params.onChunkStateChange) {
        await params.onChunkStateChange({
          pageCount,
          chunks: chunks.map((c) => ({ ...c })),
          completedInvoicesSoFar: invoicesSoFar,
          warnings: [...warnings],
        });
      }

      params.onProgress?.({
        status: 'extracting',
        stage: `Failed on pages ${pageRangeLabel} of ${pageCount}. ${failCounts.completedChunks} completed chunk(s) preserved for retry.`,
        completedPages: failCounts.completedPages,
        totalPages: pageCount,
        currentPageRange: pageRangeLabel,
        totalChunks: failCounts.totalChunks,
        completedChunks: failCounts.completedChunks,
        pendingChunks: failCounts.pendingChunks,
        failedChunks: failCounts.failedChunks,
        chunks: chunks.map((c) => ({ ...c })),
      });

      throw new ChunkExtractionPartialError(friendlyMsg, {
        pageCount,
        chunks: chunks.map((c) => ({ ...c })),
        completedInvoices: invoicesSoFar,
        warnings: [...warnings],
        cause: err instanceof Error && err.cause ? err.cause : err,
      });
    }
  }

  const doneCounts = summarizeChunkProgress(chunks);
  params.onProgress?.({
    status: 'validating',
    stage: 'Validating invoice math, GSTINs, and duplicates...',
    completedPages: pageCount,
    totalPages: pageCount,
    totalChunks: doneCounts.totalChunks,
    completedChunks: doneCounts.completedChunks,
    pendingChunks: doneCounts.pendingChunks,
    failedChunks: doneCounts.failedChunks,
    chunks: chunks.map((c) => ({ ...c })),
  });

  const finalInvoices = buildCurrentInvoices();

  return {
    pageCount,
    invoices: finalInvoices,
    warnings,
    chunks: chunks.map((c) => ({ ...c })),
  };
}
