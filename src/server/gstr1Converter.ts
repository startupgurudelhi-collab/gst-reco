import crypto from 'crypto';
import Decimal from 'decimal.js';
import fs from 'fs/promises';
import path from 'path';
import {
  d,
  fmt2,
  isValidIsoDate,
  normalizeInvoiceNumber,
  validateGstin,
} from '../shared/gstValidator.ts';
import {
  GSTR1_CORE_NON_HSN_DATASETS,
  GSTR1_DATASET_REGISTRY,
} from '../shared/gstr1DatasetRegistry.ts';
import {
  classifyCreditDebitNoteForGstr1,
  classifySalesInvoiceForGstr1,
  formatDateGstr1,
  normalizeUqcForGstr1,
  resolveGstr1HsnQuantity,
} from '../shared/gstr1Rules.ts';
import type {
  ClientRecord,
  CreditDebitNoteRecord,
  ExtractedInvoice,
  Gstr1CancelledDocumentInput,
  Gstr1ClassificationRules,
  Gstr1ConversionSummary,
  Gstr1DatasetKey,
  Gstr1DocsGapStatus,
  Gstr1DocsMissingRange,
  Gstr1DocsNatureOfDocument,
  Gstr1DocsRangeDecision,
  Gstr1DocsSeriesOverride,
  Gstr1DocsSeriesReview,
  Gstr1HsnMode,
  Gstr1MappedSheetSummaryItem,
  Gstr1SheetMappingEntry,
  Gstr1TemplateMappingConfig,
  Gstr1TemplateRecord,
  Gstr1ValidationFinding,
  InvoiceLineItem,
} from '../shared/types.ts';
import {
  patchGstr1TemplateWorkbookOoxml,
  type OoxmlSheetPatch,
} from './gstr1OoxmlPatcher.ts';
import {
  deriveHsnModeFromSheets,
  normalizeLegacyTemplateToMappingConfig,
  readGstr1TemplateFile,
} from './gstr1Template.ts';
import { EXPORTS_DIR, resolveSafeStoragePath } from './storage.ts';

function toNum(val: Decimal | string | number): number {
  const n = Number(val instanceof Decimal ? val.toFixed(2) : val);
  return Number.isFinite(n) ? n : 0;
}

function toQtyNum(val: Decimal | string | number): number {
  const n = Number(val instanceof Decimal ? val.toDecimalPlaces(4).toString() : val);
  return Number.isFinite(n) ? n : 0;
}

function toRateNum(val: string | number): number {
  const n = Number(val);
  return Number.isFinite(n) ? n : 0;
}

interface RateBucket {
  rateKey: string;
  rateNum: number;
  taxableValue: Decimal;
  cessAmount: Decimal;
  igstAmount: Decimal;
  cgstAmount: Decimal;
  sgstAmount: Decimal;
}

interface HsnAccumulatorBucket {
  hsn: string;
  description: string;
  uqc: string;
  rate: number;
  totalQuantity: Decimal;
  totalValue: Decimal;
  taxableValue: Decimal;
  igst: Decimal;
  cgst: Decimal;
  sgst: Decimal;
  cess: Decimal;
}

/**
 * Aggregates line items of an invoice or note strictly by GST rate.
 * Multiple items sharing the same GST rate collapse into ONE row so taxable value
 * and invoice value are never duplicated. Multi-rate documents emit one row per distinct rate.
 */
function aggregateItemsByGstRate(items: InvoiceLineItem[]): RateBucket[] {
  const map = new Map<string, RateBucket>();
  for (const item of items) {
    const rateDec = d(item.gstRate);
    const rateKey = rateDec.toFixed(2);
    let bucket = map.get(rateKey);
    if (!bucket) {
      bucket = {
        rateKey,
        rateNum: toRateNum(rateDec.toString()),
        taxableValue: new Decimal(0),
        cessAmount: new Decimal(0),
        igstAmount: new Decimal(0),
        cgstAmount: new Decimal(0),
        sgstAmount: new Decimal(0),
      };
      map.set(rateKey, bucket);
    }
    bucket.taxableValue = bucket.taxableValue.plus(d(item.taxableValue));
    bucket.cessAmount = bucket.cessAmount.plus(d(item.cessAmount));
    bucket.igstAmount = bucket.igstAmount.plus(d(item.igstAmount));
    bucket.cgstAmount = bucket.cgstAmount.plus(d(item.cgstAmount));
    bucket.sgstAmount = bucket.sgstAmount.plus(d(item.sgstAmount));
  }
  return Array.from(map.values()).sort((a, b) => a.rateNum - b.rateNum);
}

interface B2bRow {
  gstin: string;
  receiverName: string;
  invoiceNumber: string;
  invoiceDate: string;
  invoiceValue: number;
  placeOfSupply: string;
  reverseCharge: 'Y' | 'N';
  applicablePct: number | '';
  invoiceType: string;
  ecommerceGstin: string;
  rate: number;
  taxableValue: number;
  cessAmount: number;
}

interface B2clRow {
  invoiceNumber: string;
  invoiceDate: string;
  invoiceValue: number;
  placeOfSupply: string;
  applicablePct: number | '';
  rate: number;
  taxableValue: number;
  cessAmount: number;
  ecommerceGstin: string;
}

interface B2csRow {
  type: 'E' | 'OE';
  placeOfSupply: string;
  applicablePct: number | '';
  rate: number;
  taxableValue: number;
  cessAmount: number;
  ecommerceGstin: string;
}

interface CdnrRow {
  gstin: string;
  receiverName: string;
  noteNumber: string;
  noteDate: string;
  noteType: 'C' | 'D';
  placeOfSupply: string;
  reverseCharge: 'Y' | 'N';
  noteSupplyType: string;
  noteValue: number;
  applicablePct: number | '';
  rate: number;
  taxableValue: number;
  cessAmount: number;
}

interface CdnurRow {
  urType: 'B2CL' | 'EXPWP' | 'EXPWOP';
  noteNumber: string;
  noteDate: string;
  noteType: 'C' | 'D';
  placeOfSupply: string;
  noteValue: number;
  applicablePct: number | '';
  rate: number;
  taxableValue: number;
  cessAmount: number;
}

interface HsnRow {
  hsn: string;
  description: string;
  uqc: string;
  totalQuantity: number;
  totalValue: number;
  rate: number;
  taxableValue: number;
  igst: number;
  cgst: number;
  sgst: number;
  cess: number;
}

interface DocsRow {
  natureOfDocument: string;
  srNoFrom: string;
  srNoTo: string;
  totalNumber: number;
  cancelled: number;
}

export type CanonicalGstr1Row = Record<string, string | number>;

export interface Gstr1PreparedData {
  summary: Gstr1ConversionSummary;
  b2bRows: B2bRow[];
  b2clRows: B2clRow[];
  b2csRows: B2csRow[];
  cdnrRows: CdnrRow[];
  cdnurRows: CdnurRow[];
  /** Backward-compatible combined HSN rows alias. */
  hsnRows: HsnRow[];
  hsnCombinedRows: HsnRow[];
  hsnB2bRows: HsnRow[];
  hsnB2cRows: HsnRow[];
  docsRows: DocsRow[];
  datasets: Record<Gstr1DatasetKey, CanonicalGstr1Row[]>;
  resolvedMappingConfig?: Gstr1TemplateMappingConfig;
}

export interface DocsDocumentEntry {
  documentNumber: string;
  financialYear?: string;
}

export interface DocsSeriesAnalysisResult {
  rows: DocsRow[];
  reviews: Gstr1DocsSeriesReview[];
}

const MAX_MISSING_SERIALS_SAMPLE = 200;

interface ParsedSeriesDoc {
  raw: string;
  prefix: string;
  prefixKey: string;
  digitsStr: string;
  seq: number;
}

function parseTrailingNumericDoc(raw: string): ParsedSeriesDoc | null {
  const m = raw.match(/^(.*?)(\d+)$/);
  if (!m) return null;
  const prefix = m[1];
  const digitsStr = m[2];
  // Guard against precision loss on abnormally long numeric strings (> 15 digits)
  if (digitsStr.length > 15) return null;
  const seq = Number(digitsStr);
  if (!Number.isSafeInteger(seq)) return null;
  return {
    raw,
    prefix,
    prefixKey: prefix.toUpperCase(),
    digitsStr,
    seq,
  };
}

function formatSeriesSerial(prefix: string, seq: number, padWidth: number): string {
  const numStr = padWidth > 0 ? String(seq).padStart(padWidth, '0') : String(seq);
  return `${prefix}${numStr}`;
}

function formatMissingRangesSummary(ranges: Gstr1DocsMissingRange[]): string {
  if (ranges.length === 0) return '';
  const preview = ranges.slice(0, 4).map((r) => (r.from === r.to ? r.from : `${r.from}–${r.to} (${r.count})`));
  const suffix = ranges.length > 4 ? ` + ${ranges.length - 4} more range(s)` : '';
  return `${preview.join(', ')}${suffix}`;
}

const VALID_DOCS_GAP_STATUSES = new Set<Gstr1DocsGapStatus>([
  'pending_review',
  'confirmed_cancelled',
  'unused_unissued',
  'unrecorded_missing',
]);

/**
 * Analyzes Table 13 (DOCS) document series with automatic numeric gap detection and strict
 * cancellation safety.
 *
 * Critical Compliance Safeguards:
 * - Missing invoice serial numbers NEVER automatically become confirmed cancellations.
 * - Every unverified missing range starts as `pending_review` and blocks export until reviewed.
 * - Only explicit cancellation records and missing ranges explicitly assigned `confirmed_cancelled`
 *   by a reviewer contribute to `cancelled`.
 * - Missing ranges marked `unused_unissued` (and unreviewed/unrecorded gaps) contribute 0 to `cancelled`.
 * - `totalNumber` ALWAYS equals the inclusive document serial span (`lastSeq - firstSeq + 1`) for
 *   numeric series; never shrink `totalNumber` to `netIssued + cancelled`.
 * - `netIssued` equals the count of unique actual issued documents.
 * - Strictly isolates series by (natureOfDocument, financialYear, normalizedPrefix); never merges
 *   different prefixes, document natures, or different financial years.
 * - Preserves actual document numbers verbatim and deduplicates by numeric serial.
 */
export function buildDocsSeriesAnalysis(params: {
  natureOfDocument: string;
  issuedDocuments: Array<string | DocsDocumentEntry>;
  confirmedCancelledDocuments?: Array<string | DocsDocumentEntry>;
  overrides?: Gstr1DocsSeriesOverride[];
}): DocsSeriesAnalysisResult {
  const { natureOfDocument, issuedDocuments, confirmedCancelledDocuments = [], overrides = [] } = params;

  const normalizeEntry = (entry: string | DocsDocumentEntry): { raw: string; fy: string; explicitFy: boolean } | null => {
    const raw = (typeof entry === 'string' ? entry : entry.documentNumber || '').trim();
    if (!raw) return null;
    const rawFy = typeof entry === 'string' ? '' : (entry.financialYear || '').trim();
    return {
      raw,
      fy: rawFy || 'UNSPECIFIED',
      explicitFy: rawFy.length > 0,
    };
  };

  // Map seriesKey -> (rangeKey -> sanitized reviewer decision)
  const decisionsBySeries = new Map<string, Map<string, Gstr1DocsRangeDecision>>();
  for (const ov of overrides) {
    if (!ov || typeof ov.seriesKey !== 'string' || !Array.isArray(ov.rangeDecisions)) continue;
    let rangeMap = decisionsBySeries.get(ov.seriesKey);
    if (!rangeMap) {
      rangeMap = new Map<string, Gstr1DocsRangeDecision>();
      decisionsBySeries.set(ov.seriesKey, rangeMap);
    }
    for (const dec of ov.rangeDecisions) {
      if (!dec || typeof dec.rangeKey !== 'string') continue;
      const rangeKey = dec.rangeKey.trim();
      if (!rangeKey || !VALID_DOCS_GAP_STATUSES.has(dec.status)) continue;
      const sanitizedCount =
        typeof dec.confirmedCancelledCount === 'number' &&
        Number.isFinite(dec.confirmedCancelledCount) &&
        dec.confirmedCancelledCount >= 0
          ? Math.trunc(dec.confirmedCancelledCount)
          : undefined;
      rangeMap.set(rangeKey, {
        rangeKey,
        status: dec.status,
        ...(sanitizedCount !== undefined ? { confirmedCancelledCount: sanitizedCount } : {}),
      });
    }
  }

  interface NumericSeriesBucket {
    fy: string;
    prefixKey: string;
    displayPrefix: string;
    issuedBySeq: Map<number, ParsedSeriesDoc>;
    cancelledBySeq: Map<number, ParsedSeriesDoc>;
  }

  interface UnparsedBucket {
    fy: string;
    issuedByKey: Map<string, string>;
    cancelledByKey: Map<string, string>;
  }

  const numericBuckets = new Map<string, NumericSeriesBucket>();
  const unparsedBuckets = new Map<string, UnparsedBucket>();
  // Track which FYs exist per prefixKey so an explicit cancellation with omitted FY attaches cleanly
  // ONLY when there is a single unambiguous FY for that prefix.
  const fysByPrefixKey = new Map<string, Set<string>>();

  const ensureNumericBucket = (fy: string, parsed: ParsedSeriesDoc): NumericSeriesBucket => {
    const bucketKey = `${fy}::${parsed.prefixKey}`;
    let bucket = numericBuckets.get(bucketKey);
    if (!bucket) {
      bucket = {
        fy,
        prefixKey: parsed.prefixKey,
        displayPrefix: parsed.prefix,
        issuedBySeq: new Map(),
        cancelledBySeq: new Map(),
      };
      numericBuckets.set(bucketKey, bucket);
    }
    return bucket;
  };

  const ensureUnparsedBucket = (fy: string): UnparsedBucket => {
    let bucket = unparsedBuckets.get(fy);
    if (!bucket) {
      bucket = {
        fy,
        issuedByKey: new Map(),
        cancelledByKey: new Map(),
      };
      unparsedBuckets.set(fy, bucket);
    }
    return bucket;
  };

  // 1. Ingest issued documents (deduplicated per (fy, prefixKey, seq))
  for (const rawEntry of issuedDocuments) {
    const entry = normalizeEntry(rawEntry);
    if (!entry) continue;
    const parsed = parseTrailingNumericDoc(entry.raw);
    if (parsed) {
      const bucket = ensureNumericBucket(entry.fy, parsed);
      if (!bucket.issuedBySeq.has(parsed.seq)) {
        bucket.issuedBySeq.set(parsed.seq, parsed);
      }
      let fySet = fysByPrefixKey.get(parsed.prefixKey);
      if (!fySet) {
        fySet = new Set<string>();
        fysByPrefixKey.set(parsed.prefixKey, fySet);
      }
      fySet.add(entry.fy);
    } else {
      const bucket = ensureUnparsedBucket(entry.fy);
      const normKey = entry.raw.toUpperCase();
      if (!bucket.issuedByKey.has(normKey)) {
        bucket.issuedByKey.set(normKey, entry.raw);
      }
    }
  }

  // 2. Ingest explicit confirmed cancellation records (never double-counting issued serials)
  for (const rawEntry of confirmedCancelledDocuments) {
    const entry = normalizeEntry(rawEntry);
    if (!entry) continue;
    const parsed = parseTrailingNumericDoc(entry.raw);
    if (parsed) {
      let targetFy = entry.fy;
      if (!entry.explicitFy) {
        const knownFys = fysByPrefixKey.get(parsed.prefixKey);
        if (knownFys && knownFys.size === 1) {
          targetFy = Array.from(knownFys)[0];
        }
      }
      const bucket = ensureNumericBucket(targetFy, parsed);
      if (!bucket.issuedBySeq.has(parsed.seq) && !bucket.cancelledBySeq.has(parsed.seq)) {
        bucket.cancelledBySeq.set(parsed.seq, parsed);
      }
    } else {
      const bucket = ensureUnparsedBucket(entry.fy);
      const normKey = entry.raw.toUpperCase();
      if (!bucket.issuedByKey.has(normKey) && !bucket.cancelledByKey.has(normKey)) {
        bucket.cancelledByKey.set(normKey, entry.raw);
      }
    }
  }

  const rows: DocsRow[] = [];
  const reviews: Gstr1DocsSeriesReview[] = [];

  // 3. Evaluate numeric series deterministically sorted by (fy, prefixKey)
  const sortedNumericBuckets = Array.from(numericBuckets.values()).sort(
    (a, b) => a.fy.localeCompare(b.fy) || a.prefixKey.localeCompare(b.prefixKey)
  );

  for (const bucket of sortedNumericBuckets) {
    const presentSeqs = Array.from(
      new Set<number>([
        ...bucket.issuedBySeq.keys(),
        ...bucket.cancelledBySeq.keys(),
      ])
    ).sort((a, b) => a - b);

    if (presentSeqs.length === 0) continue;

    const firstSeq = presentSeqs[0];
    const lastSeq = presentSeqs[presentSeqs.length - 1];
    const firstDoc = (bucket.issuedBySeq.get(firstSeq) ?? bucket.cancelledBySeq.get(firstSeq))!;
    const lastDoc = (bucket.issuedBySeq.get(lastSeq) ?? bucket.cancelledBySeq.get(lastSeq))!;

    const allObservedDocs = [
      ...bucket.issuedBySeq.values(),
      ...bucket.cancelledBySeq.values(),
    ];
    const hasLeadingZero = allObservedDocs.some(
      (doc) => doc.digitsStr.length > 1 && doc.digitsStr.startsWith('0')
    );
    const padWidth = hasLeadingZero
      ? Math.min(...allObservedDocs.map((doc) => doc.digitsStr.length))
      : 0;
    const displayPrefix = firstDoc.prefix;

    const detectedSpanTotal = lastSeq - firstSeq + 1;
    const netIssued = bucket.issuedBySeq.size;
    const confirmedCancelledDocs = Array.from(bucket.cancelledBySeq.entries())
      .sort((a, b) => a[0] - b[0])
      .map(([, doc]) => doc.raw);
    const explicitCancelledRecordCount = confirmedCancelledDocs.length;
    const unverifiedGapCount = Math.max(
      0,
      detectedSpanTotal - netIssued - explicitCancelledRecordCount
    );

    const seriesKey = `${natureOfDocument}::${bucket.fy}::${bucket.prefixKey}`;
    const seriesDecisions = decisionsBySeries.get(seriesKey);

    // Build contiguous missing serial ranges in O(K) and evaluate each range's explicit review status
    const missingRanges: Gstr1DocsMissingRange[] = [];
    const missingSerialsSample: string[] = [];
    let reviewerConfirmedCancelledGapCount = 0;
    let pendingReviewGapCount = 0;
    let unrecordedMissingGapCount = 0;
    let unusedExcludedGapCount = 0;

    for (let i = 0; i < presentSeqs.length - 1; i++) {
      const gapStart = presentSeqs[i] + 1;
      const gapEnd = presentSeqs[i + 1] - 1;
      if (gapEnd < gapStart) continue;
      const count = gapEnd - gapStart + 1;
      const fromLabel = formatSeriesSerial(displayPrefix, gapStart, padWidth);
      const toLabel = formatSeriesSerial(displayPrefix, gapEnd, padWidth);
      const rangeKey = `${fromLabel}..${toLabel}`;
      const decision = seriesDecisions?.get(rangeKey);
      const status: Gstr1DocsGapStatus = decision?.status ?? 'pending_review';

      let rangeConfirmedCancelled = 0;
      let rangeUnusedExcluded = 0;

      if (status === 'confirmed_cancelled') {
        const requested = decision?.confirmedCancelledCount;
        rangeConfirmedCancelled =
          requested !== undefined ? Math.min(count, Math.max(0, requested)) : count;
        rangeUnusedExcluded = count - rangeConfirmedCancelled;
        reviewerConfirmedCancelledGapCount += rangeConfirmedCancelled;
        unusedExcludedGapCount += rangeUnusedExcluded;
      } else if (status === 'unused_unissued') {
        rangeUnusedExcluded = count;
        unusedExcludedGapCount += count;
      } else if (status === 'unrecorded_missing') {
        unrecordedMissingGapCount += count;
      } else {
        // 'pending_review': MUST NOT contribute to Cancelled; blocks export until reviewed
        pendingReviewGapCount += count;
      }

      missingRanges.push({
        rangeKey,
        from: fromLabel,
        to: toLabel,
        count,
        status,
        confirmedCancelledCount: rangeConfirmedCancelled,
        unusedExcludedCount: rangeUnusedExcluded,
      });

      if (missingSerialsSample.length < MAX_MISSING_SERIALS_SAMPLE) {
        const remainingCapacity = MAX_MISSING_SERIALS_SAMPLE - missingSerialsSample.length;
        const emitCount = Math.min(count, remainingCapacity);
        for (let offset = 0; offset < emitCount; offset++) {
          missingSerialsSample.push(formatSeriesSerial(displayPrefix, gapStart + offset, padWidth));
        }
      }
    }

    // Strict safety rule: ONLY explicit cancellation records + reviewer-confirmed cancelled gaps
    // contribute to Cancelled. Pending, unused/unissued, and unrecorded gaps contribute 0.
    const confirmedCancelledCount =
      explicitCancelledRecordCount + reviewerConfirmedCancelledGapCount;
    const cancelled = confirmedCancelledCount;

    // Inclusive serial span: Total Number ALWAYS equals lastSeq - firstSeq + 1
    // (never shrunk to netIssued + cancelled).
    const totalNumber = detectedSpanTotal;

    const needsReview = pendingReviewGapCount > 0 || unrecordedMissingGapCount > 0;
    const isOverridden = missingRanges.some((r) => r.status !== 'pending_review');

    rows.push({
      natureOfDocument,
      srNoFrom: firstDoc.raw,
      srNoTo: lastDoc.raw,
      totalNumber,
      cancelled,
    });

    reviews.push({
      seriesKey,
      natureOfDocument,
      financialYear: bucket.fy === 'UNSPECIFIED' ? '' : bucket.fy,
      prefix: displayPrefix,
      srNoFrom: firstDoc.raw,
      srNoTo: lastDoc.raw,
      totalNumber,
      netIssued,
      cancelled,
      detectedSpanTotal,
      confirmedCancelledCount,
      explicitCancelledRecordCount,
      reviewerConfirmedCancelledGapCount,
      confirmedCancelledNumbers: confirmedCancelledDocs,
      unverifiedGapCount,
      pendingReviewGapCount,
      unrecordedMissingGapCount,
      unusedExcludedGapCount,
      missingRanges,
      missingSerialsSample,
      hasMoreMissingSerials: unverifiedGapCount > missingSerialsSample.length,
      needsReview,
      isOverridden,
    });
  }

  // 4. Evaluate non-numeric / unparsed documents per FY (never infer numeric gaps)
  const sortedUnparsedBuckets = Array.from(unparsedBuckets.values()).sort((a, b) =>
    a.fy.localeCompare(b.fy)
  );
  for (const bucket of sortedUnparsedBuckets) {
    const issuedList = Array.from(bucket.issuedByKey.values()).sort((a, b) => a.localeCompare(b));
    const cancelledList = Array.from(bucket.cancelledByKey.values()).sort((a, b) => a.localeCompare(b));
    const allSorted = [...issuedList, ...cancelledList].sort((a, b) => a.localeCompare(b));
    if (allSorted.length === 0) continue;

    const netIssued = issuedList.length;
    const cancelled = cancelledList.length;
    const totalNumber = netIssued + cancelled;
    const seriesKey = `${natureOfDocument}::${bucket.fy}::__UNPARSED__`;

    rows.push({
      natureOfDocument,
      srNoFrom: allSorted[0],
      srNoTo: allSorted[allSorted.length - 1],
      totalNumber,
      cancelled,
    });

    reviews.push({
      seriesKey,
      natureOfDocument,
      financialYear: bucket.fy === 'UNSPECIFIED' ? '' : bucket.fy,
      prefix: '',
      srNoFrom: allSorted[0],
      srNoTo: allSorted[allSorted.length - 1],
      totalNumber,
      netIssued,
      cancelled,
      detectedSpanTotal: totalNumber,
      confirmedCancelledCount: cancelled,
      explicitCancelledRecordCount: cancelled,
      reviewerConfirmedCancelledGapCount: 0,
      confirmedCancelledNumbers: cancelledList,
      unverifiedGapCount: 0,
      pendingReviewGapCount: 0,
      unrecordedMissingGapCount: 0,
      unusedExcludedGapCount: 0,
      missingRanges: [],
      missingSerialsSample: [],
      hasMoreMissingSerials: false,
      needsReview: false,
      isOverridden: false,
    });
  }

  return { rows, reviews };
}

export function buildDocsSeriesRows(
  natureOfDocument: string,
  docNumbers: Array<string | DocsDocumentEntry>,
  options?: {
    confirmedCancelledDocuments?: Array<string | DocsDocumentEntry>;
    overrides?: Gstr1DocsSeriesOverride[];
  }
): DocsRow[] {
  return buildDocsSeriesAnalysis({
    natureOfDocument,
    issuedDocuments: docNumbers,
    confirmedCancelledDocuments: options?.confirmedCancelledDocuments,
    overrides: options?.overrides,
  }).rows;
}

function accumulateSingleItemIntoHsnMap(
  targetMap: Map<string, HsnAccumulatorBucket>,
  hsnClean: string,
  desc: string,
  uqc: string,
  resolvedQty: Decimal,
  rateDec: Decimal,
  rateNum: number,
  item: InvoiceLineItem,
  sign: 1 | -1
): void {
  // Mandatory HSN aggregation key: HSN/SAC + normalized UQC + GST Rate (defaults applied beforehand)
  const key = `${hsnClean}::${uqc}::${rateDec.toFixed(2)}`;
  let bucket = targetMap.get(key);
  if (!bucket) {
    bucket = {
      hsn: hsnClean,
      description: desc,
      uqc,
      rate: rateNum,
      totalQuantity: new Decimal(0),
      totalValue: new Decimal(0),
      taxableValue: new Decimal(0),
      igst: new Decimal(0),
      cgst: new Decimal(0),
      sgst: new Decimal(0),
      cess: new Decimal(0),
    };
    targetMap.set(key, bucket);
  } else if (!bucket.description && desc) {
    bucket.description = desc;
  }

  const qty = resolvedQty.times(sign);
  const taxable = d(item.taxableValue).times(sign);
  const igst = d(item.igstAmount).times(sign);
  const cgst = d(item.cgstAmount).times(sign);
  const sgst = d(item.sgstAmount).times(sign);
  const cess = d(item.cessAmount).times(sign);
  const lineGross = taxable.plus(igst).plus(cgst).plus(sgst).plus(cess);

  bucket.totalQuantity = bucket.totalQuantity.plus(qty);
  bucket.taxableValue = bucket.taxableValue.plus(taxable);
  bucket.igst = bucket.igst.plus(igst);
  bucket.cgst = bucket.cgst.plus(cgst);
  bucket.sgst = bucket.sgst.plus(sgst);
  bucket.cess = bucket.cess.plus(cess);
  bucket.totalValue = bucket.totalValue.plus(lineGross);
}

function finalizeHsnRows(targetMap: Map<string, HsnAccumulatorBucket>): HsnRow[] {
  return Array.from(targetMap.values())
    .sort((a, b) => a.hsn.localeCompare(b.hsn) || a.uqc.localeCompare(b.uqc) || a.rate - b.rate)
    .map((h) => ({
      hsn: h.hsn,
      description: h.description,
      uqc: h.uqc,
      totalQuantity: toQtyNum(h.totalQuantity),
      totalValue: toNum(h.totalValue),
      rate: h.rate,
      taxableValue: toNum(h.taxableValue),
      igst: toNum(h.igst),
      cgst: toNum(h.cgst),
      sgst: toNum(h.sgst),
      cess: toNum(h.cess),
    }));
}

function sumHsnMapTaxable(targetMap: Map<string, HsnAccumulatorBucket>): Decimal {
  let sum = new Decimal(0);
  for (const bucket of targetMap.values()) {
    sum = sum.plus(bucket.taxableValue);
  }
  return sum;
}

/**
 * Validates that the active template's mapping configuration is structurally sound
 * and covers every applicable non-empty LEGOMARK dataset without silently dropping data.
 */
function validateActiveTemplateMappingForExport(params: {
  activeTemplate: Gstr1TemplateRecord;
  mappingConfig: Gstr1TemplateMappingConfig;
  datasets: Record<Gstr1DatasetKey, CanonicalGstr1Row[]>;
  blockingErrors: Gstr1ValidationFinding[];
}): {
  hsnMode: Gstr1HsnMode;
  mappedSheetRowCounts: Gstr1MappedSheetSummaryItem[];
  preservedSheetCount: number;
  clearedOnlySheetNames: string[];
} {
  const { activeTemplate, mappingConfig, datasets, blockingErrors } = params;
  const tplLabel = `${activeTemplate.filename} (${activeTemplate.version})`;
  const discoveredNames = activeTemplate.discoveredSchema
    ? new Set(activeTemplate.discoveredSchema.sheets.map((s) => s.sheetName))
    : null;
  const ackSet = new Set(mappingConfig.acknowledgedUnmappedSheets || []);

  const populatedByDataset = new Map<Gstr1DatasetKey, Gstr1SheetMappingEntry>();
  const mappedSheetRowCounts: Gstr1MappedSheetSummaryItem[] = [];
  const clearedOnlySheetNames: string[] = [];
  let preservedSheetCount = 0;

  for (const entry of mappingConfig.sheets || []) {
    if (discoveredNames && !discoveredNames.has(entry.sheetName)) {
      blockingErrors.push({
        recordType: 'template',
        documentNumber: entry.sheetName,
        severity: 'error',
        code: 'MISSING_WORKBOOK_SHEET',
        message: `Template "${tplLabel}" maps worksheet "${entry.sheetName}", which does not exist in the discovered workbook schema.`,
      });
      continue;
    }

    if (entry.classification === 'unmapped_new') {
      if (entry.sampleRowPolicy !== 'preserve_untouched') {
        blockingErrors.push({
          recordType: 'template',
          documentNumber: entry.sheetName,
          severity: 'error',
          code: 'UNSAFE_UNKNOWN_SHEET_POLICY',
          message: `Unknown worksheet "${entry.sheetName}" in template "${tplLabel}" must use "preserve_untouched" policy.`,
        });
      }
      if (!entry.acknowledgedByAdmin && !ackSet.has(entry.sheetName)) {
        blockingErrors.push({
          recordType: 'template',
          documentNumber: entry.sheetName,
          severity: 'error',
          code: 'UNACKNOWLEDGED_TEMPLATE_SHEET',
          message: `Newly discovered worksheet "${entry.sheetName}" in template "${tplLabel}" has not been acknowledged or mapped by Master Admin.`,
        });
      }
      preservedSheetCount++;
      continue;
    }

    if (entry.classification === 'unsupported_preserve') {
      if (entry.sampleRowPolicy === 'clear_and_populate' || entry.datasetKey) {
        blockingErrors.push({
          recordType: 'template',
          documentNumber: entry.sheetName,
          severity: 'error',
          code: 'UNSUPPORTED_SHEET_POPULATE_BLOCKED',
          message: `Unsupported GSTN worksheet "${entry.sheetName}" in template "${tplLabel}" cannot be populated.`,
        });
      }
      if (entry.sampleRowPolicy === 'clear_sample_only') {
        clearedOnlySheetNames.push(entry.sheetName);
      } else {
        preservedSheetCount++;
      }
      continue;
    }

    if (entry.sampleRowPolicy === 'preserve_untouched') {
      preservedSheetCount++;
      continue;
    }

    if (entry.sampleRowPolicy === 'clear_sample_only') {
      if (!Number.isInteger(entry.headerRow) || entry.headerRow < 1 || entry.headerRow > 50) {
        blockingErrors.push({
          recordType: 'template',
          documentNumber: entry.sheetName,
          severity: 'error',
          code: 'INVALID_TEMPLATE_MAPPING',
          message: `Worksheet "${entry.sheetName}" in template "${tplLabel}" has an invalid header row (${entry.headerRow}).`,
        });
      } else {
        clearedOnlySheetNames.push(entry.sheetName);
      }
      continue;
    }

    // sampleRowPolicy === 'clear_and_populate'
    if (!entry.datasetKey || !GSTR1_DATASET_REGISTRY[entry.datasetKey]) {
      blockingErrors.push({
        recordType: 'template',
        documentNumber: entry.sheetName,
        severity: 'error',
        code: 'INVALID_TEMPLATE_MAPPING',
        message: `Worksheet "${entry.sheetName}" in template "${tplLabel}" is set to clear & populate without a valid LEGOMARK dataset.`,
      });
      continue;
    }

    if (!Number.isInteger(entry.headerRow) || entry.headerRow < 1 || entry.headerRow > 50) {
      blockingErrors.push({
        recordType: 'template',
        documentNumber: entry.sheetName,
        severity: 'error',
        code: 'INVALID_TEMPLATE_MAPPING',
        message: `Worksheet "${entry.sheetName}" in template "${tplLabel}" has an invalid header row (${entry.headerRow}).`,
      });
      continue;
    }

    if (populatedByDataset.has(entry.datasetKey)) {
      blockingErrors.push({
        recordType: 'template',
        documentNumber: entry.sheetName,
        severity: 'error',
        code: 'DUPLICATE_DATASET_MAPPING',
        message: `Dataset "${entry.datasetKey}" is mapped to multiple worksheets ("${populatedByDataset.get(entry.datasetKey)!.sheetName}" and "${entry.sheetName}") in template "${tplLabel}".`,
      });
      continue;
    }

    const def = GSTR1_DATASET_REGISTRY[entry.datasetKey];
    const colMap = entry.columnMappings || {};
    const missingRequired: string[] = [];
    const seenCols = new Map<number, string>();

    for (const field of def.fields) {
      const binding = colMap[field.fieldKey];
      if (!binding) {
        if (field.required) missingRequired.push(field.label);
        continue;
      }
      if (!Number.isInteger(binding.colIndex) || binding.colIndex < 1) {
        blockingErrors.push({
          recordType: 'template',
          documentNumber: entry.sheetName,
          severity: 'error',
          code: 'INVALID_COLUMN_MAPPING',
          message: `Worksheet "${entry.sheetName}" has an invalid column index for field "${field.label}".`,
        });
        continue;
      }
      if (seenCols.has(binding.colIndex)) {
        blockingErrors.push({
          recordType: 'template',
          documentNumber: entry.sheetName,
          severity: 'error',
          code: 'DUPLICATE_COLUMN_MAPPING',
          message: `Worksheet "${entry.sheetName}" maps multiple fields ("${seenCols.get(binding.colIndex)}" and "${field.label}") to column #${binding.colIndex}.`,
        });
      } else {
        seenCols.set(binding.colIndex, field.label);
      }
    }

    if (missingRequired.length > 0) {
      blockingErrors.push({
        recordType: 'template',
        documentNumber: entry.sheetName,
        severity: 'error',
        code: 'MISSING_REQUIRED_COLUMN_MAPPING',
        message: `Worksheet "${entry.sheetName}" (${def.displayName}) in template "${tplLabel}" is missing required column mapping(s): ${missingRequired.join(', ')}.`,
      });
    }

    populatedByDataset.set(entry.datasetKey, entry);
    mappedSheetRowCounts.push({
      sheetName: entry.sheetName,
      datasetKey: entry.datasetKey,
      displayName: def.displayName,
      classification: entry.classification,
      headerRow: entry.headerRow,
      rowCount: datasets[entry.datasetKey].length,
    });
  }

  // Re-derive HSN mode strictly from actual populated sheets
  const hasCombined = populatedByDataset.has('hsn_combined');
  const hasB2bHsn = populatedByDataset.has('hsn_b2b');
  const hasB2cHsn = populatedByDataset.has('hsn_b2c');
  const hsnMode = deriveHsnModeFromSheets(mappingConfig.sheets || []);

  if (hasCombined && (hasB2bHsn || hasB2cHsn)) {
    blockingErrors.push({
      recordType: 'template',
      documentNumber: activeTemplate.version,
      severity: 'error',
      code: 'CONFLICTING_HSN_MODE',
      message: `Template "${tplLabel}" maps both combined HSN ("hsn_combined") and split HSN ("hsn_b2b"/"hsn_b2c") simultaneously. Ask Master Admin to fix the template mapping.`,
    });
  }

  // Block export if any non-empty core dataset has no mapped target worksheet
  for (const dsKey of GSTR1_CORE_NON_HSN_DATASETS) {
    const rowCount = datasets[dsKey].length;
    if (rowCount > 0 && !populatedByDataset.has(dsKey)) {
      const def = GSTR1_DATASET_REGISTRY[dsKey];
      blockingErrors.push({
        recordType: 'template',
        documentNumber: dsKey,
        severity: 'error',
        code: 'UNMAPPED_REQUIRED_DATASET',
        message: `Client has ${rowCount} verified row(s) for "${def.displayName}", but active template "${tplLabel}" has no worksheet mapped to "${dsKey}". Export blocked to prevent silent data loss.`,
      });
    }
  }

  // Block export if applicable HSN data cannot be mapped to the active template's HSN schedule(s)
  const totalCombinedHsn = datasets.hsn_combined.length;
  const totalB2bHsn = datasets.hsn_b2b.length;
  const totalB2cHsn = datasets.hsn_b2c.length;

  if (hsnMode === 'split') {
    if (!hasB2bHsn || !hasB2cHsn) {
      const missingParts: string[] = [];
      if (!hasB2bHsn) missingParts.push(`hsn_b2b (${totalB2bHsn} client row(s))`);
      if (!hasB2cHsn) missingParts.push(`hsn_b2c (${totalB2cHsn} client row(s))`);
      blockingErrors.push({
        recordType: 'template',
        documentNumber: activeTemplate.version,
        severity: 'error',
        code: 'UNMAPPED_HSN_DATASET',
        message: `Active template "${tplLabel}" uses split HSN mode but is missing mapping for: ${missingParts.join(', ')}. Both hsn_b2b and hsn_b2c must be mapped.`,
      });
    }
  } else if (hsnMode === 'single') {
    if (totalCombinedHsn > 0 && !hasCombined) {
      blockingErrors.push({
        recordType: 'template',
        documentNumber: activeTemplate.version,
        severity: 'error',
        code: 'UNMAPPED_HSN_DATASET',
        message: `Client has ${totalCombinedHsn} HSN summary row(s), but active template "${tplLabel}" does not map dataset "hsn_combined".`,
      });
    }
  } else if (totalCombinedHsn > 0) {
    blockingErrors.push({
      recordType: 'template',
      documentNumber: activeTemplate.version,
      severity: 'error',
      code: 'UNMAPPED_HSN_DATASET',
      message: `Client has ${totalCombinedHsn} HSN summary row(s), but active template "${tplLabel}" has no HSN worksheet mapped (neither single "hsn" nor split "hsn(b2b)" + "hsn(b2c)"). Export blocked to prevent silent data loss.`,
    });
  }

  // Guard compliance-critical optional fields: never silently drop non-empty client data
  const checkOptionalComplianceField = (
    dsKey: Gstr1DatasetKey,
    fieldKey: string,
    fieldLabel: string,
    predicate: (row: CanonicalGstr1Row) => boolean
  ) => {
    const entry = populatedByDataset.get(dsKey);
    if (!entry) return;
    if (entry.columnMappings?.[fieldKey]) return;
    const affectedCount = datasets[dsKey].filter(predicate).length;
    if (affectedCount > 0) {
      blockingErrors.push({
        recordType: 'template',
        documentNumber: entry.sheetName,
        severity: 'error',
        code: 'UNMAPPED_COMPLIANCE_FIELD',
        message: `${affectedCount} row(s) in "${GSTR1_DATASET_REGISTRY[dsKey].displayName}" contain "${fieldLabel}" data, but worksheet "${entry.sheetName}" in template "${tplLabel}" does not map that column. Export blocked to avoid silently discarding compliance data.`,
      });
    }
  };

  for (const dsKey of ['b2b_sez_de', 'b2cl', 'b2cs'] as Gstr1DatasetKey[]) {
    checkOptionalComplianceField(
      dsKey,
      'ecommerceGstin',
      'E-Commerce GSTIN',
      (r) => String(r.ecommerceGstin || '').trim().length > 0
    );
  }
  for (const dsKey of ['b2b_sez_de', 'b2cl', 'b2cs', 'cdnr', 'cdnur'] as Gstr1DatasetKey[]) {
    checkOptionalComplianceField(
      dsKey,
      'applicablePct',
      'Applicable % of Tax Rate',
      (r) => r.applicablePct !== '' && r.applicablePct !== undefined
    );
  }
  checkOptionalComplianceField(
    'cdnr',
    'reverseCharge',
    'Reverse Charge',
    (r) => r.reverseCharge === 'Y'
  );
  checkOptionalComplianceField(
    'cdnr',
    'noteSupplyType',
    'Note Supply Type',
    (r) => Boolean(r.noteSupplyType && r.noteSupplyType !== 'Regular B2B')
  );

  return {
    hsnMode,
    mappedSheetRowCounts,
    preservedSheetCount,
    clearedOnlySheetNames,
  };
}

/**
 * Validates and prepares all canonical GSTR-1 worksheet datasets from verified sales invoices
 * and verified credit/debit notes for a specific client & period, dynamically validated against
 * the active template's approved mapping configuration.
 */
export function previewAndValidateGstr1(params: {
  client: ClientRecord;
  salesInvoices: ExtractedInvoice[];
  creditDebitNotes: CreditDebitNoteRecord[];
  activeTemplate: Gstr1TemplateRecord | null;
  rules?: Gstr1ClassificationRules;
  roundOffTolerance?: number;
  cancelledDocuments?: Gstr1CancelledDocumentInput[];
  docsOverrides?: Gstr1DocsSeriesOverride[];
}): Gstr1PreparedData {
  const {
    client,
    salesInvoices,
    creditDebitNotes,
    activeTemplate,
    rules,
    cancelledDocuments = [],
    docsOverrides = [],
  } = params;
  const tolerance = new Decimal(params.roundOffTolerance ?? 1.0);
  const supplierStateCode =
    client.stateCode || validateGstin(client.gstin).stateCode || '';

  const blockingErrors: Gstr1ValidationFinding[] = [];
  const warnings: Gstr1ValidationFinding[] = [];

  if (!activeTemplate) {
    blockingErrors.push({
      recordType: 'template',
      documentNumber: '-',
      severity: 'error',
      code: 'NO_ACTIVE_TEMPLATE',
      message:
        'No active official GSTR-1 Excel template is configured. Ask Master Admin to upload and activate the official GSTR-1 template first.',
    });
  }

  // Strictly enforce verified status for GSTR-1 inclusion
  const verifiedInvoices: ExtractedInvoice[] = [];
  let excludedInvoices = 0;

  for (const inv of salesInvoices) {
    if (inv.reviewStatus !== 'Verified' || !inv.humanVerified) {
      excludedInvoices++;
      warnings.push({
        recordType: 'invoice',
        recordId: inv.id,
        documentNumber: inv.invoiceNumber || '(blank)',
        severity: 'warning',
        code: 'UNVERIFIED_EXCLUDED',
        message: `Sales invoice "${inv.invoiceNumber || '(blank)'}" is ${inv.reviewStatus} and excluded from GSTR-1 until verified.`,
      });
      continue;
    }
    verifiedInvoices.push(inv);
  }

  const verifiedNotes: CreditDebitNoteRecord[] = [];
  let excludedNotes = 0;

  for (const note of creditDebitNotes) {
    if (note.reviewStatus !== 'Verified' || !note.humanVerified) {
      excludedNotes++;
      warnings.push({
        recordType: note.noteType === 'Credit Note' ? 'credit_note' : 'debit_note',
        recordId: note.id,
        documentNumber: note.noteNumber || '(blank)',
        severity: 'warning',
        code: 'UNVERIFIED_EXCLUDED',
        message: `${note.noteType} "${note.noteNumber || '(blank)'}" is ${note.reviewStatus} and excluded from GSTR-1 until verified.`,
      });
      continue;
    }
    verifiedNotes.push(note);
  }

  if (verifiedInvoices.length === 0 && verifiedNotes.length === 0) {
    blockingErrors.push({
      recordType: 'invoice',
      documentNumber: '-',
      severity: 'error',
      code: 'NO_VERIFIED_RECORDS',
      message:
        'No verified sales invoices or credit/debit notes found for this client and return period. Verify records before generating GSTR-1.',
    });
  }

  // Duplicate detection within verified set
  const invNoCounts = new Map<string, number>();
  for (const inv of verifiedInvoices) {
    const norm = normalizeInvoiceNumber(inv.invoiceNumber);
    if (!norm) continue;
    invNoCounts.set(norm, (invNoCounts.get(norm) ?? 0) + 1);
  }
  const noteNoCounts = new Map<string, number>();
  for (const note of verifiedNotes) {
    const norm = normalizeInvoiceNumber(note.noteNumber);
    if (!norm) continue;
    const key = `${note.noteType}::${norm}`;
    noteNoCounts.set(key, (noteNoCounts.get(key) ?? 0) + 1);
  }

  const b2bRows: B2bRow[] = [];
  const b2clRows: B2clRow[] = [];
  const b2csMap = new Map<
    string,
    {
      type: 'E' | 'OE';
      placeOfSupply: string;
      applicablePct: number | '';
      rate: number;
      taxableValue: Decimal;
      cessAmount: Decimal;
      ecommerceGstin: string;
    }
  >();
  const cdnrRows: CdnrRow[] = [];
  const cdnurRows: CdnurRow[] = [];

  // Deterministic HSN accumulators:
  // - hsnCombinedMap: V2.0 single "hsn" worksheet
  // - hsnB2bMap: V2.2+ "hsn(b2b)" (B2B/SEZ/DE invoices + registered CDNR credit/debit notes)
  // - hsnB2cMap: V2.2+ "hsn(b2c)" (B2CL/B2CS invoices + unregistered CDNUR credit/debit notes)
  const hsnCombinedMap = new Map<string, HsnAccumulatorBucket>();
  const hsnB2bMap = new Map<string, HsnAccumulatorBucket>();
  const hsnB2cMap = new Map<string, HsnAccumulatorBucket>();

  let totalTaxable = new Decimal(0);
  let totalInvoiceVal = new Decimal(0);
  let totalIgst = new Decimal(0);
  let totalCgst = new Decimal(0);
  let totalSgst = new Decimal(0);
  let totalCess = new Decimal(0);
  let hasMissingHsn = false;

  const issuedSalesInvoiceDocs: DocsDocumentEntry[] = [];
  const issuedCreditNoteDocs: DocsDocumentEntry[] = [];
  const issuedDebitNoteDocs: DocsDocumentEntry[] = [];

  const accumulateHsn = (
    items: InvoiceLineItem[],
    sign: 1 | -1,
    scope: 'b2b' | 'b2c',
    docNumber: string,
    recordType: 'invoice' | 'credit_note' | 'debit_note',
    recordId: string
  ) => {
    const scopedMap = scope === 'b2b' ? hsnB2bMap : hsnB2cMap;
    for (let idx = 0; idx < items.length; idx++) {
      const it = items[idx];
      const hsnClean = (it.hsnCode || '').trim();
      if (!hsnClean) {
        hasMissingHsn = true;
        blockingErrors.push({
          recordType,
          recordId,
          documentNumber: docNumber,
          severity: 'error',
          code: 'MISSING_HSN',
          message: `${docNumber} (Item #${idx + 1}: "${it.description || 'Unnamed'}") is missing an HSN/SAC code. Enter HSN/SAC before GSTR-1 export.`,
        });
        continue;
      }
      const desc = (it.description || '').trim().slice(0, 30);
      // Apply output-layer defaults BEFORE HSN aggregation key computation (never mutating source item)
      const uqc = normalizeUqcForGstr1(it.units, hsnClean);
      const resolvedQty = resolveGstr1HsnQuantity(it.quantity);
      const rateDec = d(it.gstRate);
      const rateNum = toRateNum(rateDec.toString());

      accumulateSingleItemIntoHsnMap(
        hsnCombinedMap,
        hsnClean,
        desc,
        uqc,
        resolvedQty,
        rateDec,
        rateNum,
        it,
        sign
      );
      accumulateSingleItemIntoHsnMap(
        scopedMap,
        hsnClean,
        desc,
        uqc,
        resolvedQty,
        rateDec,
        rateNum,
        it,
        sign
      );
    }
  };

  // Process verified sales invoices
  for (const inv of verifiedInvoices) {
    const docNo = inv.invoiceNumber?.trim() || '';
    const normNo = normalizeInvoiceNumber(docNo);

    if (!docNo) {
      blockingErrors.push({
        recordType: 'invoice',
        recordId: inv.id,
        documentNumber: '(blank)',
        severity: 'error',
        code: 'MISSING_INVOICE_NUMBER',
        message: 'Verified invoice is missing Invoice Number.',
      });
      continue;
    }

    if (normNo && (invNoCounts.get(normNo) ?? 0) > 1) {
      blockingErrors.push({
        recordType: 'invoice',
        recordId: inv.id,
        documentNumber: docNo,
        severity: 'error',
        code: 'DUPLICATE_INVOICE_NUMBER',
        message: `Duplicate Invoice Number "${docNo}" detected in this GSTR-1 export period.`,
      });
    }

    if (!isValidIsoDate(inv.invoiceDate)) {
      blockingErrors.push({
        recordType: 'invoice',
        recordId: inv.id,
        documentNumber: docNo,
        severity: 'error',
        code: 'INVALID_INVOICE_DATE',
        message: `Invoice "${docNo}" has invalid date "${inv.invoiceDate}".`,
      });
      continue;
    }

    if (!inv.items || inv.items.length === 0) {
      blockingErrors.push({
        recordType: 'invoice',
        recordId: inv.id,
        documentNumber: docNo,
        severity: 'error',
        code: 'NO_LINE_ITEMS',
        message: `Invoice "${docNo}" has no line items.`,
      });
      continue;
    }

    if (inv.ecommerceGstin?.trim() && !validateGstin(inv.ecommerceGstin).validFormat) {
      blockingErrors.push({
        recordType: 'invoice',
        recordId: inv.id,
        documentNumber: docNo,
        severity: 'error',
        code: 'INVALID_ECOMMERCE_GSTIN',
        message: `Invoice "${docNo}" has invalid E-Commerce GSTIN "${inv.ecommerceGstin}".`,
      });
    }

    const cls = classifySalesInvoiceForGstr1(inv, supplierStateCode, rules);
    if (cls.bucket === 'unclassified' || !cls.pos) {
      blockingErrors.push({
        recordType: 'invoice',
        recordId: inv.id,
        documentNumber: docNo,
        severity: 'error',
        code: 'CLASSIFICATION_ERROR',
        message: cls.error || `Could not classify invoice "${docNo}" for GSTR-1.`,
      });
      continue;
    }

    // Check POS vs tax treatment consistency
    if (cls.isInterstate && inv.taxTreatment === 'intra') {
      blockingErrors.push({
        recordType: 'invoice',
        recordId: inv.id,
        documentNumber: docNo,
        severity: 'error',
        code: 'POS_TAX_MISMATCH',
        message: `Invoice "${docNo}": Place of Supply (${cls.pos.formatted}) is Inter-State relative to supplier state (${supplierStateCode}), yet CGST+SGST (Intra-State) is applied.`,
      });
    } else if (!cls.isInterstate && inv.taxTreatment === 'inter') {
      blockingErrors.push({
        recordType: 'invoice',
        recordId: inv.id,
        documentNumber: docNo,
        severity: 'error',
        code: 'POS_TAX_MISMATCH',
        message: `Invoice "${docNo}": Place of Supply (${cls.pos.formatted}) is Intra-State relative to supplier state (${supplierStateCode}), yet IGST (Inter-State) is applied.`,
      });
    }

    // Check taxable / invoice total consistency
    const rateBuckets = aggregateItemsByGstRate(inv.items);
    const sumRateTaxable = rateBuckets.reduce((acc, b) => acc.plus(b.taxableValue), new Decimal(0));
    const computedTaxable = d(inv.computedTaxableTotal);
    if (sumRateTaxable.minus(computedTaxable).abs().gt(tolerance)) {
      blockingErrors.push({
        recordType: 'invoice',
        recordId: inv.id,
        documentNumber: docNo,
        severity: 'error',
        code: 'TAXABLE_TOTAL_MISMATCH',
        message: `Invoice "${docNo}": Rate-wise taxable sum (₹${fmt2(sumRateTaxable)}) does not match computed invoice taxable total (₹${fmt2(computedTaxable)}).`,
      });
    }

    const invValDec = d(inv.computedInvoiceTotal);
    const expectedFromRates = rateBuckets
      .reduce(
        (acc, b) =>
          acc
            .plus(b.taxableValue)
            .plus(b.igstAmount)
            .plus(b.cgstAmount)
            .plus(b.sgstAmount)
            .plus(b.cessAmount),
        new Decimal(0)
      )
      .plus(d(inv.additionalCharges))
      .minus(d(inv.discountTotal))
      .plus(d(inv.roundOff));
    if (expectedFromRates.minus(invValDec).abs().gt(tolerance)) {
      blockingErrors.push({
        recordType: 'invoice',
        recordId: inv.id,
        documentNumber: docNo,
        severity: 'error',
        code: 'INVOICE_TOTAL_MISMATCH',
        message: `Invoice "${docNo}": Invoice value (₹${fmt2(invValDec)}) disagrees with rate-wise totals + adjustments (₹${fmt2(expectedFromRates)}).`,
      });
    }

    const formattedDate = formatDateGstr1(inv.invoiceDate);
    const applicablePct: number | '' = inv.applicableTaxRatePct
      ? toRateNum(inv.applicableTaxRatePct)
      : '';
    const ecomGstin = (inv.ecommerceGstin || '').trim().toUpperCase();
    const rcFlag: 'Y' | 'N' = inv.reverseCharge ? 'Y' : 'N';

    if (cls.bucket === 'b2b') {
      for (const rb of rateBuckets) {
        b2bRows.push({
          gstin: inv.receiverGstin.trim().toUpperCase(),
          receiverName: inv.receiverName.trim(),
          invoiceNumber: docNo,
          invoiceDate: formattedDate,
          invoiceValue: toNum(invValDec),
          placeOfSupply: cls.pos.formatted,
          reverseCharge: rcFlag,
          applicablePct,
          invoiceType: cls.invoiceType,
          ecommerceGstin: ecomGstin,
          rate: rb.rateNum,
          taxableValue: toNum(rb.taxableValue),
          cessAmount: toNum(rb.cessAmount),
        });
      }
      issuedSalesInvoiceDocs.push({ documentNumber: docNo, financialYear: inv.financialYear });
      accumulateHsn(inv.items, 1, 'b2b', docNo, 'invoice', inv.id);
    } else if (cls.bucket === 'b2cl') {
      for (const rb of rateBuckets) {
        b2clRows.push({
          invoiceNumber: docNo,
          invoiceDate: formattedDate,
          invoiceValue: toNum(invValDec),
          placeOfSupply: cls.pos.formatted,
          applicablePct,
          rate: rb.rateNum,
          taxableValue: toNum(rb.taxableValue),
          cessAmount: toNum(rb.cessAmount),
          ecommerceGstin: ecomGstin,
        });
      }
      issuedSalesInvoiceDocs.push({ documentNumber: docNo, financialYear: inv.financialYear });
      accumulateHsn(inv.items, 1, 'b2c', docNo, 'invoice', inv.id);
    } else if (cls.bucket === 'b2cs') {
      const b2csType: 'E' | 'OE' = ecomGstin ? 'E' : 'OE';
      for (const rb of rateBuckets) {
        const key = `${b2csType}::${cls.pos.formatted}::${applicablePct}::${rb.rateKey}::${ecomGstin}`;
        let group = b2csMap.get(key);
        if (!group) {
          group = {
            type: b2csType,
            placeOfSupply: cls.pos.formatted,
            applicablePct,
            rate: rb.rateNum,
            taxableValue: new Decimal(0),
            cessAmount: new Decimal(0),
            ecommerceGstin: ecomGstin,
          };
          b2csMap.set(key, group);
        }
        group.taxableValue = group.taxableValue.plus(rb.taxableValue);
        group.cessAmount = group.cessAmount.plus(rb.cessAmount);
      }
      issuedSalesInvoiceDocs.push({ documentNumber: docNo, financialYear: inv.financialYear });
      accumulateHsn(inv.items, 1, 'b2c', docNo, 'invoice', inv.id);
    } else if (cls.bucket === 'cdnr') {
      const nType: 'C' | 'D' = inv.docType === 'Credit Note' ? 'C' : 'D';
      for (const rb of rateBuckets) {
        cdnrRows.push({
          gstin: inv.receiverGstin.trim().toUpperCase(),
          receiverName: inv.receiverName.trim(),
          noteNumber: docNo,
          noteDate: formattedDate,
          noteType: nType,
          placeOfSupply: cls.pos.formatted,
          reverseCharge: rcFlag,
          noteSupplyType: cls.invoiceType || 'Regular B2B',
          noteValue: toNum(invValDec),
          applicablePct,
          rate: rb.rateNum,
          taxableValue: toNum(rb.taxableValue),
          cessAmount: toNum(rb.cessAmount),
        });
      }
      if (nType === 'C') {
        issuedCreditNoteDocs.push({ documentNumber: docNo, financialYear: inv.financialYear });
      } else {
        issuedDebitNoteDocs.push({ documentNumber: docNo, financialYear: inv.financialYear });
      }
      accumulateHsn(inv.items, nType === 'C' ? -1 : 1, 'b2b', docNo, 'invoice', inv.id);
    } else if (cls.bucket === 'cdnur') {
      const nType: 'C' | 'D' = inv.docType === 'Credit Note' ? 'C' : 'D';
      for (const rb of rateBuckets) {
        cdnurRows.push({
          urType: 'B2CL',
          noteNumber: docNo,
          noteDate: formattedDate,
          noteType: nType,
          placeOfSupply: cls.pos.formatted,
          noteValue: toNum(invValDec),
          applicablePct,
          rate: rb.rateNum,
          taxableValue: toNum(rb.taxableValue),
          cessAmount: toNum(rb.cessAmount),
        });
      }
      if (nType === 'C') {
        issuedCreditNoteDocs.push({ documentNumber: docNo, financialYear: inv.financialYear });
      } else {
        issuedDebitNoteDocs.push({ documentNumber: docNo, financialYear: inv.financialYear });
      }
      accumulateHsn(inv.items, nType === 'C' ? -1 : 1, 'b2c', docNo, 'invoice', inv.id);
    }

    const sign = inv.docType === 'Credit Note' ? -1 : 1;
    totalTaxable = totalTaxable.plus(sumRateTaxable.times(sign));
    totalInvoiceVal = totalInvoiceVal.plus(invValDec.times(sign));
    totalIgst = totalIgst.plus(d(inv.computedIgstTotal).times(sign));
    totalCgst = totalCgst.plus(d(inv.computedCgstTotal).times(sign));
    totalSgst = totalSgst.plus(d(inv.computedSgstTotal).times(sign));
    totalCess = totalCess.plus(d(inv.computedCessTotal).times(sign));
  }

  // Process dedicated verified Credit/Debit Notes
  for (const note of verifiedNotes) {
    const docNo = note.noteNumber?.trim() || '';
    const normNo = normalizeInvoiceNumber(docNo);
    const recType = note.noteType === 'Credit Note' ? 'credit_note' : 'debit_note';

    if (!docNo) {
      blockingErrors.push({
        recordType: recType,
        recordId: note.id,
        documentNumber: '(blank)',
        severity: 'error',
        code: 'MISSING_NOTE_NUMBER',
        message: `Verified ${note.noteType} is missing Note Number.`,
      });
      continue;
    }

    if (normNo && (noteNoCounts.get(`${note.noteType}::${normNo}`) ?? 0) > 1) {
      blockingErrors.push({
        recordType: recType,
        recordId: note.id,
        documentNumber: docNo,
        severity: 'error',
        code: 'DUPLICATE_NOTE_NUMBER',
        message: `Duplicate ${note.noteType} "${docNo}" detected in this GSTR-1 export period.`,
      });
    }

    if (!isValidIsoDate(note.noteDate)) {
      blockingErrors.push({
        recordType: recType,
        recordId: note.id,
        documentNumber: docNo,
        severity: 'error',
        code: 'INVALID_NOTE_DATE',
        message: `${note.noteType} "${docNo}" has invalid date "${note.noteDate}".`,
      });
      continue;
    }

    if (!note.items || note.items.length === 0) {
      blockingErrors.push({
        recordType: recType,
        recordId: note.id,
        documentNumber: docNo,
        severity: 'error',
        code: 'NO_LINE_ITEMS',
        message: `${note.noteType} "${docNo}" has no line items.`,
      });
      continue;
    }

    const cls = classifyCreditDebitNoteForGstr1(note, supplierStateCode, rules);
    if (cls.bucket === 'unclassified' || !cls.pos) {
      blockingErrors.push({
        recordType: recType,
        recordId: note.id,
        documentNumber: docNo,
        severity: 'error',
        code: 'NOTE_CLASSIFICATION_ERROR',
        message: cls.error || `Could not classify ${note.noteType} "${docNo}" for CDNR/CDNUR.`,
      });
      continue;
    }

    if (cls.isInterstate && note.taxTreatment === 'intra') {
      blockingErrors.push({
        recordType: recType,
        recordId: note.id,
        documentNumber: docNo,
        severity: 'error',
        code: 'POS_TAX_MISMATCH',
        message: `${note.noteType} "${docNo}": Place of Supply (${cls.pos.formatted}) is Inter-State, yet CGST+SGST is applied.`,
      });
    } else if (!cls.isInterstate && note.taxTreatment === 'inter') {
      blockingErrors.push({
        recordType: recType,
        recordId: note.id,
        documentNumber: docNo,
        severity: 'error',
        code: 'POS_TAX_MISMATCH',
        message: `${note.noteType} "${docNo}": Place of Supply (${cls.pos.formatted}) is Intra-State, yet IGST is applied.`,
      });
    }

    const rateBuckets = aggregateItemsByGstRate(note.items);
    const sumRateTaxable = rateBuckets.reduce((acc, b) => acc.plus(b.taxableValue), new Decimal(0));
    const computedNoteTaxable = d(note.computedTaxableTotal);
    if (sumRateTaxable.minus(computedNoteTaxable).abs().gt(tolerance)) {
      blockingErrors.push({
        recordType: recType,
        recordId: note.id,
        documentNumber: docNo,
        severity: 'error',
        code: 'NOTE_TAXABLE_TOTAL_MISMATCH',
        message: `${note.noteType} "${docNo}": Rate-wise taxable sum (₹${fmt2(sumRateTaxable)}) does not match computed note taxable total (₹${fmt2(computedNoteTaxable)}).`,
      });
    }

    const noteValDec = d(note.computedNoteTotal);
    const expectedNoteFromRates = rateBuckets
      .reduce(
        (acc, b) =>
          acc
            .plus(b.taxableValue)
            .plus(b.igstAmount)
            .plus(b.cgstAmount)
            .plus(b.sgstAmount)
            .plus(b.cessAmount),
        new Decimal(0)
      )
      .plus(d(note.additionalCharges))
      .minus(d(note.discountTotal))
      .plus(d(note.roundOff));
    if (expectedNoteFromRates.minus(noteValDec).abs().gt(tolerance)) {
      blockingErrors.push({
        recordType: recType,
        recordId: note.id,
        documentNumber: docNo,
        severity: 'error',
        code: 'NOTE_TOTAL_MISMATCH',
        message: `${note.noteType} "${docNo}": Note value (₹${fmt2(noteValDec)}) disagrees with rate-wise totals + adjustments (₹${fmt2(expectedNoteFromRates)}).`,
      });
    }

    const formattedDate = formatDateGstr1(note.noteDate);
    const nTypeCode: 'C' | 'D' = note.noteType === 'Credit Note' ? 'C' : 'D';
    const sign: 1 | -1 = nTypeCode === 'C' ? -1 : 1;

    if (cls.bucket === 'cdnr') {
      for (const rb of rateBuckets) {
        cdnrRows.push({
          gstin: note.receiverGstin.trim().toUpperCase(),
          receiverName: note.receiverName.trim(),
          noteNumber: docNo,
          noteDate: formattedDate,
          noteType: nTypeCode,
          placeOfSupply: cls.pos.formatted,
          reverseCharge: note.reverseCharge ? 'Y' : 'N',
          noteSupplyType: cls.noteSupplyType,
          noteValue: toNum(noteValDec),
          applicablePct: '',
          rate: rb.rateNum,
          taxableValue: toNum(rb.taxableValue),
          cessAmount: toNum(rb.cessAmount),
        });
      }
      accumulateHsn(note.items, sign, 'b2b', docNo, recType, note.id);
    } else {
      for (const rb of rateBuckets) {
        cdnurRows.push({
          urType: cls.urType || 'B2CL',
          noteNumber: docNo,
          noteDate: formattedDate,
          noteType: nTypeCode,
          placeOfSupply: cls.pos.formatted,
          noteValue: toNum(noteValDec),
          applicablePct: '',
          rate: rb.rateNum,
          taxableValue: toNum(rb.taxableValue),
          cessAmount: toNum(rb.cessAmount),
        });
      }
      accumulateHsn(note.items, sign, 'b2c', docNo, recType, note.id);
    }

    if (nTypeCode === 'C') {
      issuedCreditNoteDocs.push({ documentNumber: docNo, financialYear: note.financialYear });
    } else {
      issuedDebitNoteDocs.push({ documentNumber: docNo, financialYear: note.financialYear });
    }

    totalTaxable = totalTaxable.plus(sumRateTaxable.times(sign));
    totalInvoiceVal = totalInvoiceVal.plus(noteValDec.times(sign));
    totalIgst = totalIgst.plus(d(note.computedIgstTotal).times(sign));
    totalCgst = totalCgst.plus(d(note.computedCgstTotal).times(sign));
    totalSgst = totalSgst.plus(d(note.computedSgstTotal).times(sign));
    totalCess = totalCess.plus(d(note.computedCessTotal).times(sign));
  }

  // Reconcile combined and split HSN net taxable values against net totalTaxable
  if (!hasMissingHsn && (verifiedInvoices.length > 0 || verifiedNotes.length > 0)) {
    const combinedHsnTaxable = sumHsnMapTaxable(hsnCombinedMap);
    const splitHsnTaxable = sumHsnMapTaxable(hsnB2bMap).plus(sumHsnMapTaxable(hsnB2cMap));
    if (
      combinedHsnTaxable.minus(totalTaxable).abs().gt(tolerance) ||
      splitHsnTaxable.minus(totalTaxable).abs().gt(tolerance)
    ) {
      blockingErrors.push({
        recordType: 'template',
        documentNumber: 'HSN',
        severity: 'error',
        code: 'HSN_RECONCILIATION_MISMATCH',
        message: `HSN net taxable total (combined ₹${fmt2(combinedHsnTaxable)}, split B2B+B2C ₹${fmt2(splitHsnTaxable)}) does not reconcile with net outward taxable value (₹${fmt2(totalTaxable)}).`,
      });
    }
  }

  const b2csRows: B2csRow[] = Array.from(b2csMap.values())
    .sort((a, b) => a.placeOfSupply.localeCompare(b.placeOfSupply) || a.rate - b.rate)
    .map((g) => ({
      type: g.type,
      placeOfSupply: g.placeOfSupply,
      applicablePct: g.applicablePct,
      rate: g.rate,
      taxableValue: toNum(g.taxableValue),
      cessAmount: toNum(g.cessAmount),
      ecommerceGstin: g.ecommerceGstin,
    }));

  const hsnCombinedRows = finalizeHsnRows(hsnCombinedMap);
  const hsnB2bRows = finalizeHsnRows(hsnB2bMap);
  const hsnB2cRows = finalizeHsnRows(hsnB2cMap);

  const cancelledByNature = (nature: Gstr1DocsNatureOfDocument): DocsDocumentEntry[] =>
    cancelledDocuments
      .filter((c) => c.natureOfDocument === nature && Boolean(c.documentNumber?.trim()))
      .map((c) => ({
        documentNumber: c.documentNumber.trim(),
        financialYear: c.financialYear?.trim() || undefined,
      }));

  const salesDocsAnalysis = buildDocsSeriesAnalysis({
    natureOfDocument: 'Invoices for outward supply',
    issuedDocuments: issuedSalesInvoiceDocs,
    confirmedCancelledDocuments: cancelledByNature('Invoices for outward supply'),
    overrides: docsOverrides,
  });
  const creditDocsAnalysis = buildDocsSeriesAnalysis({
    natureOfDocument: 'Credit Note',
    issuedDocuments: issuedCreditNoteDocs,
    confirmedCancelledDocuments: cancelledByNature('Credit Note'),
    overrides: docsOverrides,
  });
  const debitDocsAnalysis = buildDocsSeriesAnalysis({
    natureOfDocument: 'Debit Note',
    issuedDocuments: issuedDebitNoteDocs,
    confirmedCancelledDocuments: cancelledByNature('Debit Note'),
    overrides: docsOverrides,
  });

  const docsRows: DocsRow[] = [
    ...salesDocsAnalysis.rows,
    ...creditDocsAnalysis.rows,
    ...debitDocsAnalysis.rows,
  ];
  const docsSeriesReview: Gstr1DocsSeriesReview[] = [
    ...salesDocsAnalysis.reviews,
    ...creditDocsAnalysis.reviews,
    ...debitDocsAnalysis.reviews,
  ];

  // Enforce strict Table 13 (DOCS) gap review safeguards:
  // 1. Unverified missing ranges ('pending_review') BLOCK export and NEVER auto-count as Cancelled.
  // 2. Ranges flagged 'unrecorded_missing' BLOCK export until missing invoices are uploaded & verified.
  // 3. Ranges marked 'unused_unissued' do NOT contribute to Cancelled and are noted in warnings.
  for (const series of docsSeriesReview) {
    if (series.unverifiedGapCount <= 0) continue;
    const recordType: Gstr1ValidationFinding['recordType'] =
      series.natureOfDocument === 'Credit Note'
        ? 'credit_note'
        : series.natureOfDocument === 'Debit Note'
          ? 'debit_note'
          : 'invoice';
    const fySuffix = series.financialYear ? ` (FY ${series.financialYear})` : '';

    if (series.pendingReviewGapCount > 0) {
      const pendingRanges = series.missingRanges.filter((r) => r.status === 'pending_review');
      const rangeSummary = formatMissingRangesSummary(pendingRanges);
      const rangePart = rangeSummary ? ` [${rangeSummary}]` : '';
      blockingErrors.push({
        recordType,
        documentNumber: `${series.srNoFrom}..${series.srNoTo}`,
        severity: 'error',
        code: 'DOCS_GAP_REVIEW_REQUIRED',
        message: `Table 13 (DOCS) — ${series.natureOfDocument}${fySuffix}: ${series.pendingReviewGapCount} missing serial number(s) across ${pendingRanges.length} range(s) between ${series.srNoFrom} and ${series.srNoTo}${rangePart} are pending review. Missing numbers are NOT automatically counted as Cancelled. Review every missing range and assign a status (Confirmed Cancelled or Unused/Unissued) before exporting GSTR-1.`,
      });
    }

    if (series.unrecordedMissingGapCount > 0) {
      const unrecordedRanges = series.missingRanges.filter((r) => r.status === 'unrecorded_missing');
      const rangeSummary = formatMissingRangesSummary(unrecordedRanges);
      const rangePart = rangeSummary ? ` [${rangeSummary}]` : '';
      blockingErrors.push({
        recordType,
        documentNumber: `${series.srNoFrom}..${series.srNoTo}`,
        severity: 'error',
        code: 'DOCS_MISSING_INVOICES_UNRECORDED',
        message: `Table 13 (DOCS) — ${series.natureOfDocument}${fySuffix}: ${series.unrecordedMissingGapCount} missing serial number(s)${rangePart} are marked as unrecorded/missing invoices. Upload and verify those invoices (or reclassify the range if not issued) before exporting GSTR-1.`,
      });
    }

    if (series.unusedExcludedGapCount > 0) {
      warnings.push({
        recordType,
        documentNumber: `${series.srNoFrom}..${series.srNoTo}`,
        severity: 'warning',
        code: 'DOCS_GAP_REVIEW_EXCLUDED',
        message: `Table 13 (DOCS) — ${series.natureOfDocument}${fySuffix}: ${series.unusedExcludedGapCount} unused/unissued serial number(s) between ${series.srNoFrom} and ${series.srNoTo} excluded from Cancelled per reviewer classification (Total=${series.totalNumber}, Cancelled=${series.cancelled}, Net Issued=${series.netIssued}).`,
      });
    }
  }

  const datasets: Record<Gstr1DatasetKey, CanonicalGstr1Row[]> = {
    b2b_sez_de: b2bRows as unknown as CanonicalGstr1Row[],
    b2cl: b2clRows as unknown as CanonicalGstr1Row[],
    b2cs: b2csRows as unknown as CanonicalGstr1Row[],
    cdnr: cdnrRows as unknown as CanonicalGstr1Row[],
    cdnur: cdnurRows as unknown as CanonicalGstr1Row[],
    hsn_combined: hsnCombinedRows as unknown as CanonicalGstr1Row[],
    hsn_b2b: hsnB2bRows as unknown as CanonicalGstr1Row[],
    hsn_b2c: hsnB2cRows as unknown as CanonicalGstr1Row[],
    docs: docsRows as unknown as CanonicalGstr1Row[],
  };

  let resolvedMappingConfig: Gstr1TemplateMappingConfig | undefined;
  let templateValidationMeta:
    | {
        hsnMode: Gstr1HsnMode;
        mappedSheetRowCounts: Gstr1MappedSheetSummaryItem[];
        preservedSheetCount: number;
        clearedOnlySheetNames: string[];
      }
    | undefined;

  if (activeTemplate) {
    resolvedMappingConfig = normalizeLegacyTemplateToMappingConfig(activeTemplate);
    templateValidationMeta = validateActiveTemplateMappingForExport({
      activeTemplate,
      mappingConfig: resolvedMappingConfig,
      datasets,
      blockingErrors,
    });
  }

  const effectiveHsnRowCount =
    templateValidationMeta?.hsnMode === 'split'
      ? hsnB2bRows.length + hsnB2cRows.length
      : hsnCombinedRows.length;

  const summary: Gstr1ConversionSummary = {
    totalSourceInvoices: salesInvoices.length,
    totalSourceNotes: creditDebitNotes.length,
    includedInvoices: verifiedInvoices.length,
    excludedInvoices,
    includedNotes: verifiedNotes.length,
    excludedNotes,
    sheetRowCounts: {
      b2b: b2bRows.length,
      b2cl: b2clRows.length,
      b2cs: b2csRows.length,
      cdnr: cdnrRows.length,
      cdnur: cdnurRows.length,
      hsn: effectiveHsnRowCount,
      docs: docsRows.length,
    },
    ...(activeTemplate && templateValidationMeta
      ? {
          templateVersion: activeTemplate.version,
          hsnMode: templateValidationMeta.hsnMode,
          mappedSheetRowCounts: templateValidationMeta.mappedSheetRowCounts,
          preservedSheetCount: templateValidationMeta.preservedSheetCount,
          clearedOnlySheetNames: templateValidationMeta.clearedOnlySheetNames,
        }
      : {}),
    docsSeriesReview,
    totalTaxableValue: fmt2(totalTaxable),
    totalInvoiceValue: fmt2(totalInvoiceVal),
    totalIgst: fmt2(totalIgst),
    totalCgst: fmt2(totalCgst),
    totalSgst: fmt2(totalSgst),
    totalCess: fmt2(totalCess),
    blockingErrors,
    warnings,
    canExport: blockingErrors.length === 0,
  };

  return {
    summary,
    b2bRows,
    b2clRows,
    b2csRows,
    cdnrRows,
    cdnurRows,
    hsnRows: hsnCombinedRows,
    hsnCombinedRows,
    hsnB2bRows,
    hsnB2cRows,
    docsRows,
    datasets,
    resolvedMappingConfig,
  };
}

/**
 * Populates the active official GSTR-1 Excel template workbook (.xlsx) dynamically
 * from its approved `mappingConfig` via surgical OOXML ZIP/XML patching:
 * - Zero hardcoded worksheet counts, sheet names, header rows, or column letters.
 * - Supports V2.0 single-HSN (`hsn_combined`), V2.2+ split-HSN (`hsn_b2b` + `hsn_b2c`),
 *   and future renamed/reordered worksheets via approved mappingConfig.
 * - Preserves all original worksheets, formulas, styles, merged cells, hidden sheets,
 *   dropdowns, relationships, and <extLst>/<x14:dataValidations>.
 * - Enforces per-sheet sampleRowPolicy:
 *   - `clear_and_populate`: clears sample rows below `headerRow` and populates mapped dataset rows (including 0-row clears).
 *   - `clear_sample_only`: clears sample rows below `headerRow` without writing rows (blocked on `unmapped_new`).
 *   - `preserve_untouched`: omits sheet from patches so its XML remains byte-for-byte identical.
 */
export async function populateGstr1TemplateWorkbook(params: {
  templateBuffer: Buffer;
  template: Gstr1TemplateRecord;
  prepared: Gstr1PreparedData;
}): Promise<Buffer> {
  const { templateBuffer, template, prepared } = params;
  const mappingConfig =
    prepared.resolvedMappingConfig ?? normalizeLegacyTemplateToMappingConfig(template);

  // Re-verify template mapping & non-empty dataset coverage even if caller bypassed preview
  const guardErrors: Gstr1ValidationFinding[] = [];
  validateActiveTemplateMappingForExport({
    activeTemplate: template,
    mappingConfig,
    datasets: prepared.datasets,
    blockingErrors: guardErrors,
  });
  if (guardErrors.length > 0) {
    throw new Error(guardErrors[0].message);
  }

  // Enforce identical Table 13 (DOCS) gap-review blocker even if caller invokes workbook population directly
  const docsBlocker = prepared.summary.blockingErrors.find(
    (e) => e.code === 'DOCS_GAP_REVIEW_REQUIRED' || e.code === 'DOCS_MISSING_INVOICES_UNRECORDED'
  );
  if (docsBlocker) {
    throw new Error(docsBlocker.message);
  }

  const patches: OoxmlSheetPatch[] = [];

  for (const entry of mappingConfig.sheets) {
    if (entry.sampleRowPolicy === 'preserve_untouched') {
      continue;
    }

    if (entry.sampleRowPolicy === 'clear_sample_only') {
      if (entry.classification === 'unmapped_new') {
        throw new Error(
          `Unknown worksheet "${entry.sheetName}" cannot clear sample rows; it must remain untouched.`
        );
      }
      patches.push({
        sheetName: entry.sheetName,
        headerRow: entry.headerRow,
        rows: [],
      });
      continue;
    }

    // sampleRowPolicy === 'clear_and_populate'
    if (
      entry.classification === 'unmapped_new' ||
      entry.classification === 'unsupported_preserve'
    ) {
      throw new Error(
        `Worksheet "${entry.sheetName}" (${entry.classification}) cannot be populated.`
      );
    }

    if (!entry.datasetKey || !GSTR1_DATASET_REGISTRY[entry.datasetKey]) {
      throw new Error(
        `Worksheet "${entry.sheetName}" has no valid canonical LEGOMARK dataset mapping.`
      );
    }

    const def = GSTR1_DATASET_REGISTRY[entry.datasetKey];
    const datasetRows = prepared.datasets[entry.datasetKey] || [];

    // Resolve strictly approved column bindings sorted left-to-right by 1-based colIndex
    const boundFields = def.fields
      .filter((f) => Boolean(entry.columnMappings?.[f.fieldKey]))
      .map((f) => ({
        fieldKey: f.fieldKey,
        colIndex: entry.columnMappings[f.fieldKey].colIndex,
      }))
      .sort((a, b) => a.colIndex - b.colIndex);

    const mappedRows: Array<Array<[number, string | number]>> = datasetRows.map((row) =>
      boundFields.map(({ fieldKey, colIndex }) => {
        const val = row[fieldKey];
        return [colIndex, val === undefined || val === null ? '' : val];
      })
    );

    patches.push({
      sheetName: entry.sheetName,
      headerRow: entry.headerRow,
      rows: mappedRows,
    });
  }

  if (patches.length === 0) {
    throw new Error(
      `Active GSTR-1 template "${template.filename}" (${template.version}) has no worksheets configured to populate or clear.`
    );
  }

  return patchGstr1TemplateWorkbookOoxml({
    templateBuffer,
    patches,
  });
}

export async function generateAndSaveGstr1Excel(params: {
  client: ClientRecord;
  financialYear: string;
  returnPeriod: string;
  salesInvoices: ExtractedInvoice[];
  creditDebitNotes: CreditDebitNoteRecord[];
  activeTemplate: Gstr1TemplateRecord;
  rules?: Gstr1ClassificationRules;
  roundOffTolerance?: number;
  cancelledDocuments?: Gstr1CancelledDocumentInput[];
  docsOverrides?: Gstr1DocsSeriesOverride[];
}): Promise<{
  exportId: string;
  filename: string;
  storedFilePath: string;
  prepared: Gstr1PreparedData;
  mappingSnapshot: Gstr1TemplateMappingConfig;
}> {
  const prepared = previewAndValidateGstr1({
    client: params.client,
    salesInvoices: params.salesInvoices,
    creditDebitNotes: params.creditDebitNotes,
    activeTemplate: params.activeTemplate,
    rules: params.rules,
    roundOffTolerance: params.roundOffTolerance,
    cancelledDocuments: params.cancelledDocuments,
    docsOverrides: params.docsOverrides,
  });

  if (!prepared.summary.canExport) {
    const firstMsg = prepared.summary.blockingErrors[0]?.message || 'Pre-export validation failed.';
    throw new Error(firstMsg);
  }

  const resolvedMapping =
    prepared.resolvedMappingConfig ?? normalizeLegacyTemplateToMappingConfig(params.activeTemplate);
  const mappingSnapshot: Gstr1TemplateMappingConfig = JSON.parse(JSON.stringify(resolvedMapping));

  const templateBuffer = await readGstr1TemplateFile(
    params.activeTemplate.storedFilePath,
    `"${params.activeTemplate.filename}" ${params.activeTemplate.version}`
  );
  const outputBuffer = await populateGstr1TemplateWorkbook({
    templateBuffer,
    template: params.activeTemplate,
    prepared,
  });

  const exportId = crypto.randomUUID();
  const safeClient =
    params.client.name.replace(/[^a-zA-Z0-9]+/g, '_').replace(/^_|_$/g, '').slice(0, 32) || 'Client';
  const safePeriod = params.returnPeriod.replace(/[^a-zA-Z0-9-]+/g, '_');
  const safeFy = params.financialYear.replace(/[^a-zA-Z0-9-]+/g, '_');
  const stamp = new Date().toISOString().replace(/[:.]/g, '-').slice(0, 19);
  const filename = `GSTR1_${safeClient}_${safeFy}_${safePeriod}_${stamp}.xlsx`;
  const storedFilename = `${exportId}_${filename}`;

  const clientExportDir = resolveSafeStoragePath(EXPORTS_DIR, params.client.id);
  await fs.mkdir(clientExportDir, { recursive: true });
  const fullPath = resolveSafeStoragePath(clientExportDir, storedFilename);
  const tmpPath = `${fullPath}.${process.pid}.${Date.now()}.tmp`;
  try {
    await fs.writeFile(tmpPath, outputBuffer);
    await fs.rename(tmpPath, fullPath);
  } catch (err) {
    await fs.unlink(tmpPath).catch(() => {});
    throw err;
  }

  return {
    exportId,
    filename,
    storedFilePath: path.relative(EXPORTS_DIR, fullPath),
    prepared,
    mappingSnapshot,
  };
}
