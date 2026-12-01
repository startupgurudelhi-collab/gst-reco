import { useCallback, useEffect, useState } from 'react';
import {
  AlertCircle,
  AlertTriangle,
  CheckCircle2,
  ChevronDown,
  ChevronRight,
  Download,
  FileSpreadsheet,
  RefreshCw,
  X,
} from 'lucide-react';
import { apiFetch, apiFetchBlob, triggerBlobDownload } from '../lib/api.ts';
import type {
  ClientRecord,
  Gstr1ConversionSummary,
  Gstr1DocsGapStatus,
  Gstr1DocsMissingRange,
  Gstr1DocsRangeDecision,
  Gstr1DocsSeriesOverride,
  Gstr1DocsSeriesReview,
  Gstr1ExportRecord,
  Gstr1TemplateRecord,
} from '../shared/types.ts';

interface Gstr1ExportModalProps {
  token: string;
  client: ClientRecord;
  defaultFy: string;
  defaultPeriod: string;
  onClose: () => void;
  onExported: (record: Gstr1ExportRecord) => void;
}

const FY_OPTIONS = ['', '2024-25', '2025-26', '2026-27', '2027-28'];
const PERIOD_OPTIONS = [
  '',
  '04/2026', '05/2026', '06/2026', '07/2026', '08/2026', '09/2026',
  '10/2026', '11/2026', '12/2026', '01/2027', '02/2027', '03/2027',
];

export function Gstr1ExportModal({
  token,
  client,
  defaultFy,
  defaultPeriod,
  onClose,
  onExported,
}: Gstr1ExportModalProps) {
  const [fy, setFy] = useState(defaultFy);
  const [period, setPeriod] = useState(defaultPeriod);
  const [loading, setLoading] = useState(true);
  const [generating, setGenerating] = useState(false);
  const [error, setError] = useState('');
  const [activeTemplate, setActiveTemplate] = useState<Gstr1TemplateRecord | null>(null);
  const [summary, setSummary] = useState<Gstr1ConversionSummary | null>(null);
  const [docsRangeDecisions, setDocsRangeDecisions] = useState<
    Record<string, Record<string, Gstr1DocsRangeDecision>>
  >({});
  const [expandedGapSeries, setExpandedGapSeries] = useState<Record<string, boolean>>({});

  const buildOverridesPayload = useCallback(
    (
      decisionMap: Record<string, Record<string, Gstr1DocsRangeDecision>>
    ): Gstr1DocsSeriesOverride[] =>
      Object.entries(decisionMap)
        .map(([seriesKey, rangeMap]) => ({
          seriesKey,
          rangeDecisions: Object.values(rangeMap),
        }))
        .filter((entry) => entry.rangeDecisions.length > 0),
    []
  );

  const runPreview = useCallback(
    async (overridesToApply?: Gstr1DocsSeriesOverride[]) => {
      setLoading(true);
      setError('');
      try {
        const res = await apiFetch<{
          activeTemplate: Gstr1TemplateRecord | null;
          summary: Gstr1ConversionSummary;
        }>(`/api/clients/${client.id}/gstr1/preview`, token, {
          method: 'POST',
          body: JSON.stringify({
            financialYear: fy || undefined,
            returnPeriod: period || undefined,
            ...(overridesToApply && overridesToApply.length > 0
              ? { docsOverrides: overridesToApply }
              : {}),
          }),
        });
        setActiveTemplate(res.activeTemplate);
        setSummary(res.summary);
      } catch (err) {
        setError(err instanceof Error ? err.message : 'Failed to validate records for GSTR-1.');
      } finally {
        setLoading(false);
      }
    },
    [client.id, fy, period, token]
  );

  useEffect(() => {
    setDocsRangeDecisions({});
    setExpandedGapSeries({});
    runPreview();
  }, [runPreview]);

  function handleRangeDecisionChange(
    series: Gstr1DocsSeriesReview,
    range: Gstr1DocsMissingRange,
    status: Gstr1DocsGapStatus,
    confirmedCancelledCount?: number
  ) {
    const nextDecision: Gstr1DocsRangeDecision = {
      rangeKey: range.rangeKey,
      status,
      ...(status === 'confirmed_cancelled' &&
      confirmedCancelledCount !== undefined &&
      Number.isFinite(confirmedCancelledCount)
        ? {
            confirmedCancelledCount: Math.min(
              range.count,
              Math.max(0, Math.trunc(confirmedCancelledCount))
            ),
          }
        : {}),
    };
    const nextState: Record<string, Record<string, Gstr1DocsRangeDecision>> = {
      ...docsRangeDecisions,
      [series.seriesKey]: {
        ...(docsRangeDecisions[series.seriesKey] || {}),
        [range.rangeKey]: nextDecision,
      },
    };
    setDocsRangeDecisions(nextState);
    void runPreview(buildOverridesPayload(nextState));
  }

  function handleSeriesBulkStatus(series: Gstr1DocsSeriesReview, status: Gstr1DocsGapStatus) {
    const updatedSeriesMap: Record<string, Gstr1DocsRangeDecision> = {};
    for (const r of series.missingRanges) {
      updatedSeriesMap[r.rangeKey] = { rangeKey: r.rangeKey, status };
    }
    const nextState: Record<string, Record<string, Gstr1DocsRangeDecision>> = {
      ...docsRangeDecisions,
      [series.seriesKey]: updatedSeriesMap,
    };
    setDocsRangeDecisions(nextState);
    void runPreview(buildOverridesPayload(nextState));
  }

  async function handleGenerate() {
    if (!summary?.canExport || generating) return;
    setGenerating(true);
    setError('');
    try {
      const docsOverrides = buildOverridesPayload(docsRangeDecisions);
      const res = await apiFetch<{ exportRecord: Gstr1ExportRecord }>(
        `/api/clients/${client.id}/gstr1/export`,
        token,
        {
          method: 'POST',
          body: JSON.stringify({
            financialYear: fy || undefined,
            returnPeriod: period || undefined,
            ...(docsOverrides.length > 0 ? { docsOverrides } : {}),
          }),
        }
      );

      const blob = await apiFetchBlob(
        `/api/clients/${client.id}/gstr1/exports/${res.exportRecord.id}/download`,
        token
      );
      triggerBlobDownload(blob, res.exportRecord.filename);
      onExported(res.exportRecord);
    } catch (err) {
      setError(err instanceof Error ? err.message : 'GSTR-1 Excel generation failed.');
    } finally {
      setGenerating(false);
    }
  }

  return (
    <div className="fixed inset-0 z-50 bg-slate-900/60 flex items-center justify-center p-3">
      <div className="w-full max-w-4xl max-h-[92vh] flex flex-col rounded border border-slate-300 bg-white shadow-xl">
        {/* Header */}
        <div className="flex items-center justify-between bg-[#0F2544] text-white px-5 py-3.5 shrink-0">
          <div className="flex items-center gap-2.5 min-w-0">
            <FileSpreadsheet className="h-5 w-5 text-[#F97316] shrink-0" />
            <div className="truncate">
              <h3 className="font-display text-base font-semibold truncate">
                Convert to GSTR-1 Excel — {client.name}
              </h3>
              <div className="text-[11px] text-slate-300 font-mono">{client.gstin}</div>
            </div>
          </div>
          <button
            type="button"
            onClick={onClose}
            className="text-slate-300 hover:text-white cursor-pointer"
          >
            <X className="h-5 w-5" />
          </button>
        </div>

        {/* Body */}
        <div className="flex-1 overflow-y-auto p-5 space-y-4">
          {/* Scope Filters */}
          <div className="grid grid-cols-1 sm:grid-cols-12 gap-3 items-end rounded border border-slate-200 bg-slate-50 p-3.5">
            <div className="sm:col-span-4">
              <label className="block text-xs font-medium text-slate-600 mb-1">
                Financial Year
              </label>
              <select
                value={fy}
                onChange={(e) => setFy(e.target.value)}
                className="w-full rounded border border-slate-300 bg-white px-2.5 py-1.5 text-xs font-mono"
              >
                {FY_OPTIONS.map((opt) => (
                  <option key={opt || 'all'} value={opt}>
                    {opt || 'All Financial Years'}
                  </option>
                ))}
              </select>
            </div>
            <div className="sm:col-span-4">
              <label className="block text-xs font-medium text-slate-600 mb-1">
                Return Period
              </label>
              <select
                value={period}
                onChange={(e) => setPeriod(e.target.value)}
                className="w-full rounded border border-slate-300 bg-white px-2.5 py-1.5 text-xs font-mono"
              >
                {PERIOD_OPTIONS.map((opt) => (
                  <option key={opt || 'all'} value={opt}>
                    {opt || 'All Return Periods'}
                  </option>
                ))}
              </select>
            </div>
            <div className="sm:col-span-4">
              <button
                type="button"
                onClick={() => runPreview(buildOverridesPayload(docsRangeDecisions))}
                disabled={loading}
                className="w-full inline-flex items-center justify-center gap-1.5 rounded border border-slate-300 bg-white hover:bg-slate-100 px-3 py-1.5 text-xs font-medium text-[#0F2544] cursor-pointer"
              >
                <RefreshCw className={`h-3.5 w-3.5 ${loading ? 'animate-spin' : ''}`} />
                Re-Validate Records
              </button>
            </div>
          </div>

          {/* Active Template Banner */}
          <div className="rounded border border-slate-200 px-4 py-2.5 text-xs flex flex-wrap items-center justify-between gap-2 bg-white">
            <span className="text-slate-600">Official GSTR-1 Base Template:</span>
            {activeTemplate ? (
              <div className="flex flex-wrap items-center gap-2">
                <span className="font-mono font-semibold text-emerald-700">
                  {activeTemplate.filename} ({activeTemplate.version})
                </span>
                {summary?.hsnMode && (
                  <span className="rounded border border-slate-200 bg-slate-100 px-2 py-0.5 text-[11px] font-medium text-[#0F2544]">
                    {summary.hsnMode === 'split'
                      ? 'Split HSN (B2B + B2C)'
                      : summary.hsnMode === 'single'
                        ? 'Single HSN'
                        : 'No HSN Mapped'}
                  </span>
                )}
              </div>
            ) : (
              <span className="font-semibold text-red-700">
                None Active — Master Admin must upload &amp; activate an official .xlsx template
              </span>
            )}
          </div>

          {error && (
            <div className="rounded border border-red-200 bg-red-50 px-4 py-3 text-xs text-red-800 flex items-start gap-2">
              <AlertCircle className="h-4 w-4 mt-0.5 shrink-0" />
              <span>{error}</span>
            </div>
          )}

          {loading ? (
            <div className="py-10 text-center text-sm text-slate-500">
              Validating verified sales invoices and credit/debit notes...
            </div>
          ) : summary ? (
            <>
              {/* Included vs Excluded Summary */}
              <div className="grid grid-cols-2 sm:grid-cols-4 gap-3 text-xs">
                <div className="rounded border border-slate-200 bg-white p-3">
                  <div className="text-slate-500">Verified Sales Included</div>
                  <div className="font-mono font-bold text-lg text-emerald-700 tabular-nums">
                    {summary.includedInvoices} / {summary.totalSourceInvoices}
                  </div>
                  {summary.excludedInvoices > 0 && (
                    <div className="text-[11px] text-amber-700">
                      {summary.excludedInvoices} unverified excluded
                    </div>
                  )}
                </div>
                <div className="rounded border border-slate-200 bg-white p-3">
                  <div className="text-slate-500">Verified Notes Included</div>
                  <div className="font-mono font-bold text-lg text-emerald-700 tabular-nums">
                    {summary.includedNotes} / {summary.totalSourceNotes}
                  </div>
                  {summary.excludedNotes > 0 && (
                    <div className="text-[11px] text-amber-700">
                      {summary.excludedNotes} unverified excluded
                    </div>
                  )}
                </div>
                <div className="rounded border border-slate-200 bg-white p-3">
                  <div className="text-slate-500">Net Taxable Value</div>
                  <div className="font-mono font-bold text-lg text-[#0F2544] tabular-nums">
                    ₹{summary.totalTaxableValue}
                  </div>
                </div>
                <div className="rounded border border-slate-200 bg-white p-3">
                  <div className="text-slate-500">Net Tax (IGST / C+S)</div>
                  <div className="font-mono font-semibold text-sm text-[#0F2544] tabular-nums mt-0.5">
                    IGST ₹{summary.totalIgst}
                  </div>
                  <div className="font-mono text-[11px] text-slate-600 tabular-nums">
                    C ₹{summary.totalCgst} · S ₹{summary.totalSgst}
                  </div>
                </div>
              </div>

              {/* Dynamic Worksheet Row Mapping Preview */}
              <div className="rounded border border-slate-200 bg-white overflow-hidden">
                <div className="px-4 py-2 bg-slate-50 border-b border-slate-200 flex flex-wrap items-center justify-between gap-2 text-xs">
                  <span className="font-semibold text-[#0F2544]">
                    Mapped Target Worksheets (Rate-Wise Aggregated)
                  </span>
                  {typeof summary.preservedSheetCount === 'number' && (
                    <span className="text-[11px] text-slate-500 font-mono">
                      {summary.mappedSheetRowCounts?.length ?? 0} populated ·{' '}
                      {summary.preservedSheetCount} preserved untouched
                      {(summary.clearedOnlySheetNames?.length ?? 0) > 0
                        ? ` · ${summary.clearedOnlySheetNames!.length} cleared only`
                        : ''}
                    </span>
                  )}
                </div>
                {summary.mappedSheetRowCounts && summary.mappedSheetRowCounts.length > 0 ? (
                  <div className="grid grid-cols-2 sm:grid-cols-4 gap-px bg-slate-200 text-center text-xs">
                    {summary.mappedSheetRowCounts.map((item) => (
                      <div key={`${item.sheetName}:${item.datasetKey}`} className="bg-white p-2.5">
                        <div
                          className="font-mono text-[11px] font-medium text-[#0F2544] truncate"
                          title={`${item.sheetName} (Header Row ${item.headerRow}) → ${item.displayName}`}
                        >
                          {item.sheetName}
                        </div>
                        <div className="font-mono font-bold text-base text-[#0F2544] tabular-nums mt-0.5">
                          {item.rowCount}
                        </div>
                        <div className="text-[10px] text-slate-500 truncate">
                          {item.datasetKey} · Row {item.headerRow}
                        </div>
                      </div>
                    ))}
                  </div>
                ) : (
                  <div className="grid grid-cols-2 sm:grid-cols-7 divide-y sm:divide-y-0 sm:divide-x divide-slate-200 text-center text-xs">
                    {[
                      { key: 'b2b', label: 'b2b,sez,de', count: summary.sheetRowCounts.b2b },
                      { key: 'b2cl', label: 'b2cl', count: summary.sheetRowCounts.b2cl },
                      { key: 'b2cs', label: 'b2cs', count: summary.sheetRowCounts.b2cs },
                      { key: 'cdnr', label: 'cdnr', count: summary.sheetRowCounts.cdnr },
                      { key: 'cdnur', label: 'cdnur', count: summary.sheetRowCounts.cdnur },
                      { key: 'hsn', label: 'hsn', count: summary.sheetRowCounts.hsn },
                      { key: 'docs', label: 'docs', count: summary.sheetRowCounts.docs },
                    ].map((item) => (
                      <div key={item.key} className="p-2.5">
                        <div className="font-mono text-[11px] text-slate-500">{item.label}</div>
                        <div className="font-mono font-bold text-base text-[#0F2544] tabular-nums mt-0.5">
                          {item.count}
                        </div>
                      </div>
                    ))}
                  </div>
                )}
              </div>

              {/* Table 13 (DOCS) — Document Series & Mandatory Cancellation-Gap Review */}
              {summary.docsSeriesReview && summary.docsSeriesReview.length > 0 && (
                <div className="rounded border border-slate-200 bg-white overflow-hidden">
                  <div className="px-4 py-2 bg-slate-50 border-b border-slate-200 flex flex-wrap items-center justify-between gap-2 text-xs">
                    <span className="font-semibold text-[#0F2544]">
                      Table 13 (DOCS) — Document Series &amp; Mandatory Gap Review
                    </span>
                    <span className="text-[11px] text-slate-500">
                      Total = inclusive serial range (To − From + 1) · Only confirmed cancellations count toward Cancelled
                    </span>
                  </div>
                  <div className="overflow-x-auto">
                    <table className="w-full text-xs border-collapse">
                      <thead>
                        <tr className="bg-slate-50/70 border-b border-slate-200 text-left text-[11px] text-slate-600">
                          <th className="px-3 py-2 font-medium">Nature of Document</th>
                          <th className="px-3 py-2 font-medium">Sr. No. From</th>
                          <th className="px-3 py-2 font-medium">Sr. No. To</th>
                          <th className="px-3 py-2 font-medium text-right">Total</th>
                          <th className="px-3 py-2 font-medium text-right">Cancelled</th>
                          <th className="px-3 py-2 font-medium text-right">Net Issued</th>
                        </tr>
                      </thead>
                      <tbody className="divide-y divide-slate-200">
                        {summary.docsSeriesReview.map((series) => {
                          const isExpanded = Boolean(expandedGapSeries[series.seriesKey]);
                          const hasPendingOrUnrecorded =
                            series.pendingReviewGapCount > 0 ||
                            series.unrecordedMissingGapCount > 0;

                          return (
                            <tr key={series.seriesKey} className="align-top">
                              <td className="px-3 py-2.5 text-slate-800">
                                <div className="flex flex-wrap items-center gap-2">
                                  <span className="font-medium">{series.natureOfDocument}</span>
                                  {series.pendingReviewGapCount > 0 && (
                                    <span className="rounded border border-red-300 bg-red-50 px-1.5 py-0.5 text-[10px] font-semibold text-red-700">
                                      Pending Review ({series.pendingReviewGapCount})
                                    </span>
                                  )}
                                  {series.unrecordedMissingGapCount > 0 && (
                                    <span className="rounded border border-red-300 bg-red-50 px-1.5 py-0.5 text-[10px] font-semibold text-red-700">
                                      Unrecorded Missing ({series.unrecordedMissingGapCount})
                                    </span>
                                  )}
                                  {series.unverifiedGapCount > 0 && !hasPendingOrUnrecorded && (
                                    <span className="rounded border border-emerald-300 bg-emerald-50 px-1.5 py-0.5 text-[10px] font-semibold text-emerald-700">
                                      All Gaps Reviewed
                                    </span>
                                  )}
                                </div>
                                <div className="text-[11px] text-slate-500 font-mono">
                                  {series.financialYear ? `FY ${series.financialYear}` : 'All FY'}
                                  {series.prefix ? ` · Series "${series.prefix}"` : ''}
                                  {series.explicitCancelledRecordCount > 0
                                    ? ` · ${series.explicitCancelledRecordCount} explicit cancellation record(s)`
                                    : ''}
                                  {series.unusedExcludedGapCount > 0
                                    ? ` · ${series.unusedExcludedGapCount} unused/unissued excluded`
                                    : ''}
                                </div>

                                {series.missingRanges.length > 0 && (
                                  <div
                                    className={`mt-2 rounded border px-2.5 py-2 text-[11px] space-y-2 ${
                                      hasPendingOrUnrecorded
                                        ? 'border-red-200 bg-red-50/70 text-red-900'
                                        : 'border-slate-200 bg-slate-50/80 text-slate-800'
                                    }`}
                                  >
                                    <div className="flex flex-wrap items-center justify-between gap-2">
                                      <button
                                        type="button"
                                        onClick={() =>
                                          setExpandedGapSeries((prev) => ({
                                            ...prev,
                                            [series.seriesKey]: !prev[series.seriesKey],
                                          }))
                                        }
                                        className="inline-flex items-center gap-1 font-medium hover:underline cursor-pointer"
                                      >
                                        {isExpanded ? (
                                          <ChevronDown className="h-3.5 w-3.5 shrink-0" />
                                        ) : (
                                          <ChevronRight className="h-3.5 w-3.5 shrink-0" />
                                        )}
                                        {series.unverifiedGapCount} missing serial(s) across{' '}
                                        {series.missingRanges.length} range(s)
                                      </button>
                                      <div className="flex flex-wrap items-center gap-1.5">
                                        <button
                                          type="button"
                                          disabled={loading}
                                          onClick={() =>
                                            handleSeriesBulkStatus(series, 'confirmed_cancelled')
                                          }
                                          className="rounded border border-amber-400 bg-white hover:bg-amber-50 px-1.5 py-0.5 text-[10px] font-medium text-amber-900 cursor-pointer disabled:opacity-50"
                                        >
                                          Confirm All Cancelled
                                        </button>
                                        <button
                                          type="button"
                                          disabled={loading}
                                          onClick={() =>
                                            handleSeriesBulkStatus(series, 'unused_unissued')
                                          }
                                          className="rounded border border-slate-300 bg-white hover:bg-slate-100 px-1.5 py-0.5 text-[10px] font-medium text-slate-700 cursor-pointer disabled:opacity-50"
                                        >
                                          Mark All Unused / Unissued
                                        </button>
                                      </div>
                                    </div>

                                    <div className="space-y-1.5">
                                      {series.missingRanges.map((range) => {
                                        const label =
                                          range.from === range.to
                                            ? range.from
                                            : `${range.from}–${range.to}`;
                                        return (
                                          <div
                                            key={range.rangeKey}
                                            className="flex flex-wrap items-center justify-between gap-2 rounded border border-slate-200 bg-white px-2 py-1.5"
                                          >
                                            <div className="font-mono text-[11px] text-slate-800">
                                              <span className="font-semibold">{label}</span>{' '}
                                              <span className="text-slate-500">
                                                ({range.count} serial{range.count > 1 ? 's' : ''})
                                              </span>
                                            </div>
                                            <div className="flex flex-wrap items-center gap-1.5">
                                              <select
                                                value={range.status}
                                                disabled={loading}
                                                aria-label={`Review status for missing range ${label}`}
                                                onChange={(e) =>
                                                  handleRangeDecisionChange(
                                                    series,
                                                    range,
                                                    e.target.value as Gstr1DocsGapStatus
                                                  )
                                                }
                                                className={`rounded border px-2 py-0.5 text-[11px] font-medium ${
                                                  range.status === 'pending_review' ||
                                                  range.status === 'unrecorded_missing'
                                                    ? 'border-red-300 bg-red-50 text-red-800'
                                                    : range.status === 'confirmed_cancelled'
                                                      ? 'border-amber-400 bg-amber-50 text-amber-900'
                                                      : 'border-slate-300 bg-slate-50 text-slate-700'
                                                }`}
                                              >
                                                <option value="pending_review">
                                                  Pending Review (Blocks Export)
                                                </option>
                                                <option value="confirmed_cancelled">
                                                  Confirmed Cancelled
                                                </option>
                                                <option value="unused_unissued">
                                                  Unused / Unissued (Not Cancelled)
                                                </option>
                                                <option value="unrecorded_missing">
                                                  Unrecorded Missing Invoices (Blocks Export)
                                                </option>
                                              </select>

                                              {range.status === 'confirmed_cancelled' &&
                                                range.count > 1 && (
                                                  <label className="inline-flex items-center gap-1 text-[10px] text-slate-600">
                                                    <span>Cancelled:</span>
                                                    <input
                                                      type="number"
                                                      min={0}
                                                      max={range.count}
                                                      disabled={loading}
                                                      value={range.confirmedCancelledCount}
                                                      aria-label={`Confirmed cancelled count for ${label}`}
                                                      onChange={(e) =>
                                                        handleRangeDecisionChange(
                                                          series,
                                                          range,
                                                          'confirmed_cancelled',
                                                          Number(e.target.value)
                                                        )
                                                      }
                                                      className="w-16 rounded border border-amber-400 bg-white px-1.5 py-0.5 text-right font-mono text-[11px] text-[#0F2544]"
                                                    />
                                                  </label>
                                                )}
                                            </div>
                                          </div>
                                        );
                                      })}
                                    </div>

                                    {isExpanded && series.missingSerialsSample.length > 0 && (
                                      <div className="max-h-24 overflow-y-auto rounded border border-slate-200 bg-white p-1.5 font-mono text-[10px] text-slate-700 leading-relaxed">
                                        {series.missingSerialsSample.join(', ')}
                                        {series.hasMoreMissingSerials
                                          ? ` ... (+${series.unverifiedGapCount - series.missingSerialsSample.length} more)`
                                          : ''}
                                      </div>
                                    )}
                                  </div>
                                )}
                              </td>
                              <td className="px-3 py-2.5 font-mono text-slate-800 whitespace-nowrap">
                                {series.srNoFrom}
                              </td>
                              <td className="px-3 py-2.5 font-mono text-slate-800 whitespace-nowrap">
                                {series.srNoTo}
                              </td>
                              <td className="px-3 py-2.5 font-mono font-semibold text-right text-[#0F2544] tabular-nums whitespace-nowrap">
                                {series.totalNumber}
                              </td>
                              <td className="px-3 py-2.5 font-mono text-right text-slate-800 tabular-nums whitespace-nowrap">
                                {series.cancelled}
                              </td>
                              <td className="px-3 py-2.5 font-mono font-semibold text-right text-emerald-700 tabular-nums whitespace-nowrap">
                                {series.netIssued}
                              </td>
                            </tr>
                          );
                        })}
                      </tbody>
                    </table>
                  </div>
                </div>
              )}

              {/* Blocking Validation Errors */}
              {summary.blockingErrors.length > 0 && (
                <div className="rounded border border-red-200 bg-red-50 p-3.5 space-y-2">
                  <div className="flex items-center gap-2 text-xs font-semibold text-red-800">
                    <AlertCircle className="h-4 w-4 shrink-0" />
                    Blocking Pre-Export Errors ({summary.blockingErrors.length}) — Resolve before
                    generating GSTR-1
                  </div>
                  <ul className="space-y-1 text-xs text-red-700 max-h-44 overflow-y-auto pl-6 list-disc">
                    {summary.blockingErrors.map((errItem, idx) => (
                      <li key={idx}>
                        <span className="font-mono font-semibold">[{errItem.documentNumber}]</span>{' '}
                        {errItem.message}
                      </li>
                    ))}
                  </ul>
                </div>
              )}

              {/* Warnings */}
              {summary.warnings.length > 0 && (
                <div className="rounded border border-amber-200 bg-amber-50 p-3.5 space-y-1.5">
                  <div className="flex items-center gap-2 text-xs font-semibold text-amber-900">
                    <AlertTriangle className="h-4 w-4 shrink-0" />
                    Notices &amp; Excluded Records ({summary.warnings.length})
                  </div>
                  <ul className="space-y-1 text-xs text-amber-800 max-h-36 overflow-y-auto pl-6 list-disc">
                    {summary.warnings.map((w, idx) => (
                      <li key={idx}>{w.message}</li>
                    ))}
                  </ul>
                </div>
              )}

              {summary.canExport && (
                <div className="rounded border border-emerald-200 bg-emerald-50 px-4 py-3 text-xs text-emerald-800 flex items-start gap-2">
                  <CheckCircle2 className="h-4 w-4 mt-0.5 shrink-0" />
                  <span>
                    Pre-export checks passed. The generated workbook copies the active official
                    template verbatim without modifying formulas, headers, or unused sheets. Always
                    validate final import inside the official GST Offline Utility before portal
                    filing.
                  </span>
                </div>
              )}
            </>
          ) : null}
        </div>

        {/* Footer */}
        <div className="flex flex-wrap items-center justify-between gap-3 border-t border-slate-200 px-5 py-3.5 bg-slate-50 shrink-0">
          <div className="text-[11px] text-slate-500">
            Only human-verified records are included. Historical exports remain archived.
          </div>
          <div className="flex items-center gap-2.5">
            <button
              type="button"
              onClick={onClose}
              className="rounded border border-slate-300 bg-white px-3.5 py-2 text-xs font-medium text-slate-700 hover:bg-slate-50 cursor-pointer"
            >
              Close
            </button>
            <button
              type="button"
              disabled={!summary?.canExport || generating || loading}
              onClick={handleGenerate}
              className="inline-flex items-center gap-1.5 rounded bg-[#EA580C] hover:bg-[#C2410C] disabled:opacity-50 px-4 py-2 text-xs font-medium text-white cursor-pointer"
            >
              <Download className="h-3.5 w-3.5" />
              {generating ? 'Generating GSTR-1 .xlsx...' : 'Generate & Download GSTR-1 Excel'}
            </button>
          </div>
        </div>
      </div>
    </div>
  );
}
