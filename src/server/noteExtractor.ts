import crypto from 'crypto';
import { GoogleGenAI, ThinkingLevel, Type } from '@google/genai';
import { PDFDocument } from 'pdf-lib';
import {
  d,
  normalizeDate,
  normalizeInvoiceNumber,
} from '../shared/gstValidator.ts';
import {
  detectDuplicateNotesInList,
  recalculateAndValidateNote,
} from '../shared/gstr1Rules.ts';
import type {
  CreditDebitNoteRecord,
  CreditDebitNoteType,
  InvoiceLineItem,
  TaxTreatment,
} from '../shared/types.ts';
import {
  callWithRetry,
  classifyGeminiError,
  createPdfPageSlice,
  formatFriendlyGeminiError,
  getGeminiClient,
  INITIAL_PDF_CHUNK_SIZE,
  MAX_EXTRACTION_ATTEMPTS,
  PRIMARY_EXTRACTION_MODEL,
} from './pdfExtractor.ts';

const NOTE_EXTRACTION_SCHEMA = {
  type: Type.OBJECT,
  properties: {
    notes: {
      type: Type.ARRAY,
      description: 'List of individual GST Credit Notes or Debit Notes found in these pages.',
      items: {
        type: Type.OBJECT,
        properties: {
          pageStart: { type: Type.INTEGER },
          pageEnd: { type: Type.INTEGER },
          isContinuationFromPreviousPage: { type: Type.BOOLEAN },
          noteType: {
            type: Type.STRING,
            description: 'Must be "Credit Note" or "Debit Note".',
          },
          noteNumber: {
            type: Type.STRING,
            description: 'Exact Credit Note / Debit Note number as printed.',
          },
          noteDate: {
            type: Type.STRING,
            description: 'Date of Credit/Debit Note as printed (or DD-MM-YYYY).',
          },
          originalInvoiceNumber: {
            type: Type.STRING,
            description: 'Original Tax Invoice Number referenced by this note. Empty string if not printed.',
          },
          originalInvoiceDate: {
            type: Type.STRING,
            description: 'Original Tax Invoice Date referenced by this note. Empty string if not printed.',
          },
          noteReason: {
            type: Type.STRING,
            description: 'Reason for Credit/Debit Note if printed (e.g., Sales Return, Post Sale Discount, Deficiency in Service, Rate Difference).',
          },
          supplierName: { type: Type.STRING },
          supplierGstin: { type: Type.STRING },
          receiverName: { type: Type.STRING },
          receiverGstin: { type: Type.STRING },
          placeOfSupply: { type: Type.STRING },
          taxTreatment: {
            type: Type.STRING,
            description: '"intra" if CGST+SGST charged, "inter" if IGST charged, or "unknown".',
          },
          reverseCharge: { type: Type.BOOLEAN },
          preGst: { type: Type.BOOLEAN },
          additionalCharges: { type: Type.NUMBER },
          discountTotal: { type: Type.NUMBER },
          roundOff: { type: Type.NUMBER },
          printedTaxableTotal: { type: Type.NUMBER },
          printedCgstTotal: { type: Type.NUMBER },
          printedSgstTotal: { type: Type.NUMBER },
          printedIgstTotal: { type: Type.NUMBER },
          printedCessTotal: { type: Type.NUMBER },
          printedNoteTotal: { type: Type.NUMBER },
          items: {
            type: Type.ARRAY,
            items: {
              type: Type.OBJECT,
              properties: {
                description: { type: Type.STRING },
                hsnCode: { type: Type.STRING },
                quantity: { type: Type.NUMBER },
                units: { type: Type.STRING },
                rate: { type: Type.NUMBER },
                discount: { type: Type.NUMBER },
                taxableValue: { type: Type.NUMBER },
                gstRate: { type: Type.NUMBER },
                cgstRate: { type: Type.NUMBER },
                cgstAmount: { type: Type.NUMBER },
                sgstRate: { type: Type.NUMBER },
                sgstAmount: { type: Type.NUMBER },
                igstRate: { type: Type.NUMBER },
                igstAmount: { type: Type.NUMBER },
                cessAmount: { type: Type.NUMBER },
              },
              required: ['description', 'hsnCode', 'quantity', 'rate', 'taxableValue', 'gstRate'],
            },
          },
        },
        required: [
          'pageStart',
          'pageEnd',
          'noteNumber',
          'noteDate',
          'supplierName',
          'receiverName',
          'taxTreatment',
          'printedNoteTotal',
          'items',
        ],
      },
    },
  },
  required: ['notes'],
};

export interface RawAiNote {
  pageStart?: number;
  pageEnd?: number;
  isContinuationFromPreviousPage?: boolean;
  noteType?: string;
  noteNumber?: string;
  noteDate?: string;
  originalInvoiceNumber?: string;
  originalInvoiceDate?: string;
  noteReason?: string;
  supplierName?: string;
  supplierGstin?: string;
  receiverName?: string;
  receiverGstin?: string;
  placeOfSupply?: string;
  taxTreatment?: string;
  reverseCharge?: boolean;
  preGst?: boolean;
  additionalCharges?: number;
  discountTotal?: number;
  roundOff?: number;
  printedTaxableTotal?: number;
  printedCgstTotal?: number;
  printedSgstTotal?: number;
  printedIgstTotal?: number;
  printedCessTotal?: number;
  printedNoteTotal?: number;
  items?: Array<{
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
  }>;
}

export type NoteChunkExtractorFn = (params: {
  model: string;
  chunkPdfBuffer: Buffer;
  chunkPageCount: number;
  startPageZeroBased: number;
  endPageZeroBased: number;
}) => Promise<RawAiNote[]>;

function normalizeTaxTreatment(raw: string | undefined): TaxTreatment {
  const lower = (raw || '').toLowerCase();
  if (lower === 'intra' || lower.includes('cgst')) return 'intra';
  if (lower === 'inter' || lower.includes('igst')) return 'inter';
  return 'unknown';
}

function buildNotePrompt(
  chunkPageCount: number,
  expectedNoteType: CreditDebitNoteType,
  clientName: string,
  clientGstin: string
): string {
  return [
    `You are an expert Indian GST accounting document OCR & extraction engineer.`,
    `Analyze all ${chunkPageCount} pages in this PDF chunk of scanned GST ${expectedNoteType.toUpperCase()} documents for client "${clientName}" (GSTIN: ${clientGstin}).`,
    `Instructions:`,
    `1. Extract every individual ${expectedNoteType} with its exact 1-based pageStart and pageEnd within this chunk.`,
    `2. Always capture noteNumber, noteDate, originalInvoiceNumber, originalInvoiceDate, and noteReason accurately as printed. Leave empty string "" if not printed—NEVER fabricate.`,
    `3. Extract supplier & recipient names, 15-character GSTINs, and Place of Supply accurately. Leave recipientGstin as "" for unregistered customers—NEVER guess.`,
    `4. Extract ONLY goods/services line items (not tax summary rows or round-off lines). Leave hsnCode as "" if missing on the source document—NEVER guess.`,
    `5. Report printedTaxableTotal, printedCgstTotal, printedSgstTotal, printedIgstTotal, printedCessTotal, and printedNoteTotal verbatim as positive INR amounts.`,
  ].join('\n');
}

async function callGeminiNoteModelOnce(
  ai: GoogleGenAI,
  model: string,
  chunkPdfBuffer: Buffer,
  chunkPageCount: number,
  expectedNoteType: CreditDebitNoteType,
  clientName: string,
  clientGstin: string
): Promise<RawAiNote[]> {
  const prompt = buildNotePrompt(chunkPageCount, expectedNoteType, clientName, clientGstin);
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
      responseSchema: NOTE_EXTRACTION_SCHEMA,
    },
  });

  const rawText = (response.text || '{}').trim();
  let parsed: { notes?: RawAiNote[] };
  try {
    parsed = JSON.parse(rawText) as { notes?: RawAiNote[] };
  } catch {
    throw new Error('Gemini returned malformed JSON during Credit/Debit Note PDF extraction.');
  }
  return Array.isArray(parsed.notes) ? parsed.notes : [];
}

function convertRawToCandidateNote(params: {
  absStart: number;
  absEnd: number;
  raw: RawAiNote;
  expectedNoteType: CreditDebitNoteType;
  batchId: string;
  clientId: string;
  financialYear: string;
  returnPeriod: string;
  now: string;
}): CreditDebitNoteRecord {
  const { raw, absStart, absEnd, now } = params;
  const items: InvoiceLineItem[] = (raw.items || []).map((it, idx) => {
    const qty = d(it.quantity ?? 1);
    const taxableVal = d(it.taxableValue ?? 0).abs();
    const rate = d(it.rate ?? (qty.gt(0) ? taxableVal.div(qty) : taxableVal)).abs();
    const gstRate = d(it.gstRate ?? 0).abs();

    return {
      id: crypto.randomUUID(),
      slNo: idx + 1,
      description: (it.description || '').trim(),
      hsnCode: (it.hsnCode || '').trim(),
      quantity: qty.eq(0) ? '1' : qty.abs().toString(),
      units: (it.units || '').trim() || 'NOS',
      rate: rate.toFixed(2),
      discount: d(it.discount ?? 0).abs().toFixed(2),
      taxableValue: taxableVal.toFixed(2),
      gstRate: gstRate.toString(),
      cgstRate: d(it.cgstRate ?? 0).abs().toString(),
      cgstAmount: d(it.cgstAmount ?? 0).abs().toFixed(2),
      sgstRate: d(it.sgstRate ?? 0).abs().toString(),
      sgstAmount: d(it.sgstAmount ?? 0).abs().toFixed(2),
      igstRate: d(it.igstRate ?? 0).abs().toString(),
      igstAmount: d(it.igstAmount ?? 0).abs().toFixed(2),
      cessAmount: d(it.cessAmount ?? 0).abs().toFixed(2),
      lineTotal: '0.00',
    };
  });

  const noteNo = (raw.noteNumber || '').trim();
  const noteType: CreditDebitNoteType =
    params.expectedNoteType ||
    (raw.noteType?.toLowerCase().includes('debit') ? 'Debit Note' : 'Credit Note');

  return {
    id: crypto.randomUUID(),
    batchId: params.batchId,
    clientId: params.clientId,
    noteType,
    financialYear: params.financialYear,
    returnPeriod: params.returnPeriod,
    pageStart: absStart,
    pageEnd: absEnd,
    noteNumber: noteNo,
    normalizedNoteNo: normalizeInvoiceNumber(noteNo),
    noteDate: normalizeDate(raw.noteDate),
    originalInvoiceNumber: (raw.originalInvoiceNumber || '').trim(),
    originalInvoiceDate: raw.originalInvoiceDate ? normalizeDate(raw.originalInvoiceDate) : '',
    noteReason: (raw.noteReason || '').trim(),
    supplierName: (raw.supplierName || '').trim(),
    supplierGstin: (raw.supplierGstin || '').trim().toUpperCase(),
    receiverName: (raw.receiverName || '').trim(),
    receiverGstin: (raw.receiverGstin || '').trim().toUpperCase(),
    placeOfSupply: (raw.placeOfSupply || '').trim(),
    supplyClassification: 'auto',
    taxTreatment: normalizeTaxTreatment(raw.taxTreatment),
    reverseCharge: Boolean(raw.reverseCharge),
    preGst: Boolean(raw.preGst),
    additionalCharges: d(raw.additionalCharges ?? 0).toFixed(2),
    discountTotal: d(raw.discountTotal ?? 0).toFixed(2),
    roundOff: d(raw.roundOff ?? 0).toFixed(2),
    aiTaxableTotal: d(raw.printedTaxableTotal ?? 0).abs().toFixed(2),
    aiCgstTotal: d(raw.printedCgstTotal ?? 0).abs().toFixed(2),
    aiSgstTotal: d(raw.printedSgstTotal ?? 0).abs().toFixed(2),
    aiIgstTotal: d(raw.printedIgstTotal ?? 0).abs().toFixed(2),
    aiCessTotal: d(raw.printedCessTotal ?? 0).abs().toFixed(2),
    aiNoteTotal: d(raw.printedNoteTotal ?? 0).abs().toFixed(2),
    computedTaxableTotal: '0.00',
    computedCgstTotal: '0.00',
    computedSgstTotal: '0.00',
    computedIgstTotal: '0.00',
    computedCessTotal: '0.00',
    computedNoteTotal: '0.00',
    items,
    validationIssues: [],
    reviewStatus: 'Needs Review',
    humanVerified: false,
    createdAt: now,
    updatedAt: now,
  };
}

export async function processNotePdfBatchWithGemini(params: {
  pdfBuffer: Buffer;
  batchId: string;
  clientId: string;
  clientName: string;
  clientGstin: string;
  expectedNoteType: CreditDebitNoteType;
  financialYear: string;
  returnPeriod: string;
  existingClientNotes: CreditDebitNoteRecord[];
  onProgress?: (progress: {
    status: 'reading_pdf' | 'extracting' | 'validating';
    stage: string;
    completedPages: number;
    totalPages: number;
  }) => void;
  customChunkExtractor?: NoteChunkExtractorFn;
  fallbackModelOverride?: string;
  sleepFn?: (ms: number) => Promise<void>;
  baseDelayMs?: number;
  maxJitterMs?: number;
}): Promise<{ pageCount: number; notes: CreditDebitNoteRecord[]; warnings: string[] }> {
  params.onProgress?.({
    status: 'reading_pdf',
    stage: `Reading ${params.expectedNoteType} PDF pages...`,
    completedPages: 0,
    totalPages: 0,
  });

  const sourceDoc = await PDFDocument.load(params.pdfBuffer, { ignoreEncryption: true });
  const pageCount = sourceDoc.getPageCount();
  if (pageCount === 0) {
    throw new Error('Uploaded PDF has 0 pages.');
  }

  params.onProgress?.({
    status: 'extracting',
    stage: `Extracting ${params.expectedNoteType} page 1 of ${pageCount}...`,
    completedPages: 0,
    totalPages: pageCount,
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
  const positioned: Array<{ absStart: number; absEnd: number; raw: RawAiNote }> = [];

  const invokeModelForRange = async (
    model: string,
    startZero: number,
    endZero: number
  ): Promise<Array<{ absStart: number; absEnd: number; raw: RawAiNote }>> => {
    const sliceCount = endZero - startZero + 1;
    const chunkBuf =
      sliceCount === pageCount
        ? params.pdfBuffer
        : await createPdfPageSlice(sourceDoc, startZero, endZero);

    const rawNotes = await callWithRetry(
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
        return callGeminiNoteModelOnce(
          ai!,
          model,
          chunkBuf,
          sliceCount,
          params.expectedNoteType,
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

    return rawNotes.map((raw) => {
      const localStart = Math.max(1, Math.min(sliceCount, Number(raw.pageStart || 1)));
      const localEnd = Math.max(localStart, Math.min(sliceCount, Number(raw.pageEnd || localStart)));
      return {
        absStart: startZero + localStart,
        absEnd: startZero + localEnd,
        raw,
      };
    });
  };

  const extractRangeAdaptively = async (startZero: number, endZero: number): Promise<void> => {
    const sliceCount = endZero - startZero + 1;
    try {
      const items = await invokeModelForRange(PRIMARY_EXTRACTION_MODEL, startZero, endZero);
      positioned.push(...items);
      return;
    } catch (err) {
      const classification = classifyGeminiError(err);
      if (!classification.retryable) {
        throw new Error(formatFriendlyGeminiError(err), { cause: err });
      }
      if (sliceCount > 1) {
        const nextChunkSize = sliceCount >= 4 ? 2 : 1;
        warnings.push(
          `Pages ${startZero + 1}–${endZero + 1} experienced temporary upstream load; reduced chunk size to ${nextChunkSize} page(s).`
        );
        for (let subStart = startZero; subStart <= endZero; subStart += nextChunkSize) {
          const subEnd = Math.min(endZero, subStart + nextChunkSize - 1);
          await extractRangeAdaptively(subStart, subEnd);
        }
        return;
      }
      if (fallbackModel) {
        try {
          const items = await invokeModelForRange(fallbackModel, startZero, endZero);
          positioned.push(...items);
          return;
        } catch (fallbackErr) {
          throw new Error(formatFriendlyGeminiError(fallbackErr), { cause: fallbackErr });
        }
      }
      throw new Error(formatFriendlyGeminiError(err), { cause: err });
    }
  };

  let completedPages = 0;
  for (let startZero = 0; startZero < pageCount; startZero += INITIAL_PDF_CHUNK_SIZE) {
    const endZero = Math.min(pageCount - 1, startZero + INITIAL_PDF_CHUNK_SIZE - 1);
    params.onProgress?.({
      status: 'extracting',
      stage: `Extracting ${params.expectedNoteType} pages ${startZero + 1}–${endZero + 1} of ${pageCount}...`,
      completedPages,
      totalPages: pageCount,
    });
    await extractRangeAdaptively(startZero, endZero);
    completedPages = endZero + 1;
    params.onProgress?.({
      status: 'extracting',
      stage:
        completedPages >= pageCount
          ? `Extracted all ${pageCount} pages. Validating ${params.expectedNoteType}s...`
          : `Completed ${completedPages} of ${pageCount} pages...`,
      completedPages,
      totalPages: pageCount,
    });
  }

  params.onProgress?.({
    status: 'validating',
    stage: `Validating ${params.expectedNoteType} math, GSTINs, and duplicates...`,
    completedPages: pageCount,
    totalPages: pageCount,
  });

  const now = new Date().toISOString();
  const sorted = [...positioned].sort((a, b) => a.absStart - b.absStart || a.absEnd - b.absEnd);
  const collected: CreditDebitNoteRecord[] = [];

  for (const item of sorted) {
    const candidate = convertRawToCandidateNote({
      absStart: item.absStart,
      absEnd: item.absEnd,
      raw: item.raw,
      expectedNoteType: params.expectedNoteType,
      batchId: params.batchId,
      clientId: params.clientId,
      financialYear: params.financialYear,
      returnPeriod: params.returnPeriod,
      now,
    });
    const prev = collected[collected.length - 1];
    const isContinuation = Boolean(
      prev &&
        candidate.pageStart <= prev.pageEnd + 1 &&
        (item.raw.isContinuationFromPreviousPage ||
          !candidate.noteNumber ||
          (prev.normalizedNoteNo && prev.normalizedNoteNo === candidate.normalizedNoteNo))
    );
    if (prev && isContinuation) {
      prev.pageEnd = Math.max(prev.pageEnd, candidate.pageEnd);
      prev.items = [...prev.items, ...candidate.items].map((l, idx) => ({ ...l, slNo: idx + 1 }));
      if (!prev.originalInvoiceNumber && candidate.originalInvoiceNumber) {
        prev.originalInvoiceNumber = candidate.originalInvoiceNumber;
      }
      if (!prev.originalInvoiceDate && candidate.originalInvoiceDate) {
        prev.originalInvoiceDate = candidate.originalInvoiceDate;
      }
      if (d(candidate.aiNoteTotal).gt(d(prev.aiNoteTotal))) {
        prev.aiNoteTotal = candidate.aiNoteTotal;
        prev.aiTaxableTotal = candidate.aiTaxableTotal;
        prev.aiCgstTotal = candidate.aiCgstTotal;
        prev.aiSgstTotal = candidate.aiSgstTotal;
        prev.aiIgstTotal = candidate.aiIgstTotal;
        prev.aiCessTotal = candidate.aiCessTotal;
        prev.roundOff = candidate.roundOff;
      }
    } else {
      collected.push(candidate);
    }
  }

  const validated = collected.map((n) => recalculateAndValidateNote({ ...n, humanVerified: false }));
  const priorOtherBatchNotes = params.existingClientNotes.filter((n) => n.batchId !== params.batchId);
  const dupChecked = detectDuplicateNotesInList([...priorOtherBatchNotes, ...validated]);
  const validatedIds = new Set(validated.map((v) => v.id));
  const finalNotes = dupChecked
    .filter((n) => validatedIds.has(n.id))
    .map((n) => ({ ...n, humanVerified: false }));

  return { pageCount, notes: finalNotes, warnings };
}
