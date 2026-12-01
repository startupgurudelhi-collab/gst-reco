import { useCallback, useEffect, useState } from 'react';
import {
  AlertCircle,
  AlertTriangle,
  CheckCircle2,
  Download,
  FileSpreadsheet,
  RefreshCw,
  X,
} from 'lucide-react';
import { apiFetch, apiFetchBlob, triggerBlobDownload } from '../lib/api.ts';
import type {
  ClientRecord,
  Gstr1ConversionSummary,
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

  const runPreview = useCallback(async () => {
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
        }),
      });
      setActiveTemplate(res.activeTemplate);
      setSummary(res.summary);
    } catch (err) {
      setError(err instanceof Error ? err.message : 'Failed to validate records for GSTR-1.');
    } finally {
      setLoading(false);
    }
  }, [client.id, fy, period, token]);

  useEffect(() => {
    runPreview();
  }, [runPreview]);

  async function handleGenerate() {
    if (!summary?.canExport || generating) return;
    setGenerating(true);
    setError('');
    try {
      const res = await apiFetch<{ exportRecord: Gstr1ExportRecord }>(
        `/api/clients/${client.id}/gstr1/export`,
        token,
        {
          method: 'POST',
          body: JSON.stringify({
            financialYear: fy || undefined,
            returnPeriod: period || undefined,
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
                onClick={runPreview}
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
