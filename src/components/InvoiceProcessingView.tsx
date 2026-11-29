import { useCallback, useEffect, useState, type FormEvent } from 'react';
import {
  AlertCircle,
  CheckCircle2,
  Download,
  Edit3,
  Eye,
  FileSpreadsheet,
  FileText,
  RotateCw,
  Sparkles,
  Trash2,
  Upload,
} from 'lucide-react';
import { apiFetch, apiFetchBlob, triggerBlobDownload } from '../lib/api.ts';
import type {
  BusyExportRecord,
  ClientRecord,
  DocumentBatch,
  DocumentCategory,
  ExtractedInvoice,
  ReviewStatus,
} from '../shared/types.ts';
import { InvoiceEditorModal } from './InvoiceEditorModal.tsx';
import { ReviewStatusBadge } from './StatusBadge.tsx';

interface InvoiceProcessingViewProps {
  token: string;
  clients: ClientRecord[];
  activeClientId: string | null;
  onSelectClient: (clientId: string) => void;
  onNavigateClients: () => void;
}

const FY_OPTIONS = ['2024-25', '2025-26', '2026-27', '2027-28'];
const PERIOD_OPTIONS = [
  '04/2026', '05/2026', '06/2026', '07/2026', '08/2026', '09/2026',
  '10/2026', '11/2026', '12/2026', '01/2027', '02/2027', '03/2027',
];

export function InvoiceProcessingView({
  token,
  clients,
  activeClientId,
  onSelectClient,
  onNavigateClients,
}: InvoiceProcessingViewProps) {
  const activeClient = clients.find((c) => c.id === activeClientId) || null;

  const [category, setCategory] = useState<DocumentCategory>('sales');
  const [fy, setFy] = useState(activeClient?.defaultFinancialYear || '2026-27');
  const [period, setPeriod] = useState(activeClient?.defaultReturnPeriod || '05/2026');
  const [selectedFile, setSelectedFile] = useState<File | null>(null);

  const [batches, setBatches] = useState<DocumentBatch[]>([]);
  const [invoices, setInvoices] = useState<ExtractedInvoice[]>([]);
  const [exportsList, setExportsList] = useState<BusyExportRecord[]>([]);
  const [loading, setLoading] = useState(false);
  const [uploading, setUploading] = useState(false);
  const [retryingBatchId, setRetryingBatchId] = useState<string | null>(null);
  const [exporting, setExporting] = useState(false);
  const [error, setError] = useState('');
  const [notice, setNotice] = useState('');

  const [selectedBatchId, setSelectedBatchId] = useState<string>('all');
  const [statusFilter, setStatusFilter] = useState<'all' | ReviewStatus>('all');
  const [searchTerm, setSearchTerm] = useState('');
  const [editingInvoice, setEditingInvoice] = useState<ExtractedInvoice | null>(null);
  const [includeNeedsReviewOnExport, setIncludeNeedsReviewOnExport] = useState(false);

  useEffect(() => {
    if (activeClient) {
      setFy(activeClient.defaultFinancialYear);
      setPeriod(category === 'sales' ? '05/2026' : activeClient.defaultReturnPeriod);
    }
  }, [activeClient?.id]);

  const loadWorkspaceData = useCallback(async () => {
    if (!activeClientId) return;
    setLoading(true);
    setError('');
    try {
      const [bRes, iRes, eRes] = await Promise.all([
        apiFetch<{ batches: DocumentBatch[] }>(`/api/clients/${activeClientId}/batches`, token),
        apiFetch<{ invoices: ExtractedInvoice[] }>(
          `/api/clients/${activeClientId}/invoices?category=${category}`,
          token
        ),
        apiFetch<{ exports: BusyExportRecord[] }>(`/api/clients/${activeClientId}/exports`, token),
      ]);
      setBatches(bRes.batches.filter((b) => b.category === category));
      setInvoices(iRes.invoices);
      setExportsList(eRes.exports.filter((e) => e.category === category));
    } catch (err) {
      setError(err instanceof Error ? err.message : 'Failed to load client invoices.');
    } finally {
      setLoading(false);
    }
  }, [activeClientId, category, token]);

  useEffect(() => {
    setSelectedBatchId('all');
    loadWorkspaceData();
  }, [loadWorkspaceData]);

  async function handleUploadPdf(e: FormEvent) {
    e.preventDefault();
    if (!activeClientId || !selectedFile) return;
    setError('');
    setNotice('');
    setUploading(true);
    try {
      const form = new FormData();
      form.append('file', selectedFile);
      form.append('category', category);
      form.append('financialYear', fy);
      form.append('returnPeriod', period);

      const res = await apiFetch<{
        batch: DocumentBatch;
        invoices: ExtractedInvoice[];
        warnings?: string[];
      }>(`/api/clients/${activeClientId}/batches/upload`, token, { method: 'POST', body: form });
      setSelectedFile(null);
      const warnSuffix =
        res.warnings && res.warnings.length > 0 ? ` (${res.warnings.join(' ')})` : '';
      setNotice(
        `Extracted ${res.invoices.length} invoice(s) across ${res.batch.pageCount} page(s) from ${res.batch.originalFilename}. Review and verify before BUSY Excel export.${warnSuffix}`
      );
      await loadWorkspaceData();
    } catch (err) {
      setError(err instanceof Error ? err.message : 'PDF upload & extraction failed.');
      await loadWorkspaceData();
    } finally {
      setUploading(false);
    }
  }

  async function handleProcessSamplePdf() {
    if (!activeClientId) return;
    setError('');
    setNotice('');
    setUploading(true);
    try {
      const samplePeriod = category === 'sales' ? '05/2026' : '10/2026';
      const res = await apiFetch<{
        batch: DocumentBatch;
        invoices: ExtractedInvoice[];
        warnings?: string[];
      }>(`/api/clients/${activeClientId}/batches/sample`, token, {
        method: 'POST',
        body: JSON.stringify({
          category,
          financialYear: fy,
          returnPeriod: samplePeriod,
        }),
      });
      setPeriod(samplePeriod);
      const warnSuffix =
        res.warnings && res.warnings.length > 0 ? ` (${res.warnings.join(' ')})` : '';
      setNotice(
        `Processed reference ${category.toUpperCase()} PDF (${res.batch.originalFilename}): ${res.invoices.length} invoices across ${res.batch.pageCount} pages.${warnSuffix}`
      );
      await loadWorkspaceData();
    } catch (err) {
      setError(err instanceof Error ? err.message : 'Failed to process sample PDF.');
      await loadWorkspaceData();
    } finally {
      setUploading(false);
    }
  }

  async function handleRetryBatch(batch: DocumentBatch) {
    if (!activeClientId || retryingBatchId) return;
    setError('');
    setNotice('');
    setRetryingBatchId(batch.id);
    try {
      const res = await apiFetch<{
        batch: DocumentBatch;
        invoices: ExtractedInvoice[];
        warnings?: string[];
      }>(`/api/clients/${activeClientId}/batches/${batch.id}/retry`, token, {
        method: 'POST',
      });
      const warnSuffix =
        res.warnings && res.warnings.length > 0 ? ` (${res.warnings.join(' ')})` : '';
      setNotice(
        `Retry succeeded for ${res.batch.originalFilename}: extracted ${res.invoices.length} invoice(s) across ${res.batch.pageCount} page(s). Review and verify before BUSY Excel export.${warnSuffix}`
      );
      await loadWorkspaceData();
    } catch (err) {
      setError(err instanceof Error ? err.message : 'Retry extraction failed.');
      await loadWorkspaceData();
    } finally {
      setRetryingBatchId(null);
    }
  }

  async function handleBulkVerifyClean() {
    if (!activeClientId) return;
    setError('');
    setNotice('');
    try {
      const res = await apiFetch<{ verifiedCount: number }>(
        `/api/clients/${activeClientId}/invoices/verify-clean`,
        token,
        {
          method: 'POST',
          body: JSON.stringify({
            category,
            batchId: selectedBatchId === 'all' ? undefined : selectedBatchId,
          }),
        }
      );
      setNotice(`Marked ${res.verifiedCount} math-valid invoice(s) as Verified.`);
      await loadWorkspaceData();
    } catch (err) {
      setError(err instanceof Error ? err.message : 'Bulk verification failed.');
    }
  }

  async function handleDeleteInvoice(inv: ExtractedInvoice) {
    if (!activeClientId) return;
    if (!window.confirm(`Remove invoice ${inv.invoiceNumber || inv.id}?`)) return;
    try {
      await apiFetch(`/api/clients/${activeClientId}/invoices/${inv.id}`, token, {
        method: 'DELETE',
      });
      await loadWorkspaceData();
    } catch (err) {
      setError(err instanceof Error ? err.message : 'Failed to delete invoice.');
    }
  }

  async function handleGenerateBusyExcel() {
    if (!activeClientId) return;
    setError('');
    setNotice('');
    setExporting(true);
    try {
      const res = await apiFetch<{ exportRecord: BusyExportRecord }>(
        `/api/clients/${activeClientId}/exports/busy`,
        token,
        {
          method: 'POST',
          body: JSON.stringify({
            category,
            batchId: selectedBatchId === 'all' ? undefined : selectedBatchId,
            allowNeedsReview: includeNeedsReviewOnExport,
          }),
        }
      );
      setNotice(
        `Generated BUSY ${category === 'sales' ? 'Sales' : 'Purchase'} Register (${res.exportRecord.rowCount} item rows across ${res.exportRecord.invoiceCount} invoices).`
      );
      const blob = await apiFetchBlob(
        `/api/clients/${activeClientId}/exports/${res.exportRecord.id}/download`,
        token
      );
      triggerBlobDownload(blob, res.exportRecord.filename);
      await loadWorkspaceData();
    } catch (err) {
      setError(err instanceof Error ? err.message : 'BUSY Excel generation failed.');
    } finally {
      setExporting(false);
    }
  }

  async function handleDownloadExport(exp: BusyExportRecord) {
    if (!activeClientId) return;
    try {
      const blob = await apiFetchBlob(
        `/api/clients/${activeClientId}/exports/${exp.id}/download`,
        token
      );
      triggerBlobDownload(blob, exp.filename);
    } catch (err) {
      setError(err instanceof Error ? err.message : 'Download failed.');
    }
  }

  async function handleViewBatchPdf(batch: DocumentBatch) {
    if (!activeClientId) return;
    try {
      const blob = await apiFetchBlob(
        `/api/clients/${activeClientId}/batches/${batch.id}/pdf`,
        token
      );
      const url = URL.createObjectURL(blob);
      window.open(url, '_blank', 'noopener,noreferrer');
    } catch (err) {
      setError(err instanceof Error ? err.message : 'Failed to open source PDF.');
    }
  }

  if (clients.length === 0) {
    return (
      <div className="rounded border border-slate-200 bg-white p-10 text-center">
        <FileText className="h-8 w-8 text-slate-300 mx-auto mb-3" />
        <h2 className="font-display text-lg font-semibold text-[#0F2544]">
          No Clients Available
        </h2>
        <p className="text-sm text-slate-600 mt-1">
          Create or assign a client first before uploading Sales or Purchase PDFs.
        </p>
        <button
          onClick={onNavigateClients}
          className="mt-4 rounded bg-[#EA580C] hover:bg-[#C2410C] text-white text-sm font-medium px-4 py-2 cursor-pointer"
        >
          Go to Clients
        </button>
      </div>
    );
  }

  const filteredInvoices = invoices.filter((inv) => {
    if (selectedBatchId !== 'all' && inv.batchId !== selectedBatchId) return false;
    if (statusFilter !== 'all' && inv.reviewStatus !== statusFilter) return false;
    if (searchTerm.trim()) {
      const q = searchTerm.toLowerCase();
      const hit =
        inv.invoiceNumber.toLowerCase().includes(q) ||
        inv.supplierName.toLowerCase().includes(q) ||
        inv.receiverName.toLowerCase().includes(q) ||
        inv.supplierGstin.toLowerCase().includes(q) ||
        inv.receiverGstin.toLowerCase().includes(q);
      if (!hit) return false;
    }
    return true;
  });

  const batchScopedInvoices = invoices.filter(
    (i) => selectedBatchId === 'all' || i.batchId === selectedBatchId
  );
  const errorCount = batchScopedInvoices.filter((i) => i.reviewStatus === 'Error').length;
  const needsReviewCount = batchScopedInvoices.filter((i) => i.reviewStatus === 'Needs Review').length;
  const verifiedCount = batchScopedInvoices.filter((i) => i.reviewStatus === 'Verified').length;

  return (
    <div className="space-y-6">
      {/* Header + Client Selector */}
      <div className="flex flex-col lg:flex-row lg:items-center lg:justify-between gap-4">
        <div>
          <h1 className="font-display text-2xl font-bold text-[#0F2544]">
            Invoice Processing &amp; BUSY Export
          </h1>
          <p className="text-sm text-slate-600 mt-0.5">
            Upload scanned Sales or Purchase PDFs, validate GST math deterministically, and export
            BUSY-compatible Excel files.
          </p>
        </div>

        <div className="flex flex-wrap items-center gap-3">
          <select
            value={activeClientId || ''}
            onChange={(e) => onSelectClient(e.target.value)}
            className="rounded border border-slate-300 bg-white px-3 py-2 text-sm font-medium text-[#0F2544] focus:border-[#0F2544] focus:outline-none"
          >
            {clients.map((c) => (
              <option key={c.id} value={c.id}>
                {c.name} ({c.gstin})
              </option>
            ))}
          </select>

          <div className="inline-flex rounded border border-slate-300 bg-slate-100 p-0.5">
            <button
              type="button"
              onClick={() => setCategory('sales')}
              className={`px-3.5 py-1.5 text-xs font-semibold rounded transition-colors cursor-pointer whitespace-nowrap ${
                category === 'sales'
                  ? 'bg-[#0F2544] text-white'
                  : 'text-slate-700 hover:text-[#0F2544]'
              }`}
            >
              Sales Invoices
            </button>
            <button
              type="button"
              onClick={() => setCategory('purchase')}
              className={`px-3.5 py-1.5 text-xs font-semibold rounded transition-colors cursor-pointer whitespace-nowrap ${
                category === 'purchase'
                  ? 'bg-[#0F2544] text-white'
                  : 'text-slate-700 hover:text-[#0F2544]'
              }`}
            >
              Purchase Invoices
            </button>
          </div>
        </div>
      </div>

      {error && (
        <div className="rounded border border-red-200 bg-red-50 px-4 py-3 text-sm text-red-800 flex items-start gap-2">
          <AlertCircle className="h-4 w-4 mt-0.5 shrink-0" />
          <span>{error}</span>
        </div>
      )}
      {notice && (
        <div className="rounded border border-emerald-200 bg-emerald-50 px-4 py-3 text-sm text-emerald-800 flex items-start gap-2">
          <CheckCircle2 className="h-4 w-4 mt-0.5 shrink-0" />
          <span>{notice}</span>
        </div>
      )}

      {/* Upload PDF Form */}
      <div className="rounded border border-slate-200 bg-white p-5">
        <div className="flex flex-col sm:flex-row sm:items-center sm:justify-between gap-2 mb-4">
          <h2 className="font-display text-base font-semibold text-[#0F2544]">
            Upload Combined {category === 'sales' ? 'Sales' : 'Purchase'} PDF
          </h2>
          <button
            type="button"
            disabled={uploading}
            onClick={handleProcessSamplePdf}
            className="inline-flex items-center gap-1.5 rounded border border-slate-300 bg-slate-50 hover:bg-slate-100 px-3 py-1.5 text-xs font-medium text-[#0F2544] disabled:opacity-50 cursor-pointer whitespace-nowrap"
          >
            <Sparkles className="h-3.5 w-3.5 text-[#EA580C]" />
            Process Attached {category === 'sales' ? 'Sales' : 'Purchase'} Sample PDF
          </button>
        </div>

        <form onSubmit={handleUploadPdf} className="grid grid-cols-1 md:grid-cols-12 gap-3 items-end">
          <div className="md:col-span-5">
            <label className="block text-xs font-medium text-slate-600 mb-1">
              Scanned PDF Document (.pdf)
            </label>
            <input
              type="file"
              accept="application/pdf,.pdf"
              onChange={(e) => setSelectedFile(e.target.files?.[0] || null)}
              className="w-full rounded border border-slate-300 px-3 py-1.5 text-sm file:mr-3 file:rounded file:border-0 file:bg-slate-100 file:px-3 file:py-1 file:text-xs file:font-medium file:text-slate-700"
            />
          </div>
          <div className="md:col-span-2">
            <label className="block text-xs font-medium text-slate-600 mb-1">Financial Year</label>
            <select
              value={fy}
              onChange={(e) => setFy(e.target.value)}
              className="w-full rounded border border-slate-300 bg-white px-3 py-2 text-sm"
            >
              {FY_OPTIONS.map((opt) => (
                <option key={opt} value={opt}>
                  {opt}
                </option>
              ))}
            </select>
          </div>
          <div className="md:col-span-2">
            <label className="block text-xs font-medium text-slate-600 mb-1">Return Period</label>
            <select
              value={period}
              onChange={(e) => setPeriod(e.target.value)}
              className="w-full rounded border border-slate-300 bg-white px-3 py-2 text-sm font-mono"
            >
              {PERIOD_OPTIONS.map((opt) => (
                <option key={opt} value={opt}>
                  {opt}
                </option>
              ))}
            </select>
          </div>
          <div className="md:col-span-3">
            <button
              type="submit"
              disabled={!selectedFile || uploading}
              className="w-full inline-flex items-center justify-center gap-2 rounded bg-[#EA580C] hover:bg-[#C2410C] disabled:opacity-50 text-white text-sm font-medium px-4 py-2 transition-colors cursor-pointer"
            >
              <Upload className="h-4 w-4" />
              {uploading ? 'Extracting Invoices...' : 'Extract & Validate PDF'}
            </button>
          </div>
        </form>
      </div>

      {/* Document Batches Table */}
      {batches.length > 0 && (
        <div className="rounded border border-slate-200 bg-white overflow-x-auto">
          <div className="px-5 py-3 border-b border-slate-200 flex items-center justify-between">
            <h2 className="font-display text-sm font-semibold text-[#0F2544]">
              Uploaded {category === 'sales' ? 'Sales' : 'Purchase'} PDF Batches ({batches.length})
            </h2>
          </div>
          <table className="w-full text-left border-collapse text-xs">
            <thead>
              <tr className="bg-slate-50 border-b border-slate-200 text-slate-600">
                <th className="py-2.5 px-4">File Name</th>
                <th className="py-2.5 px-4">Period</th>
                <th className="py-2.5 px-4 text-right">Pages</th>
                <th className="py-2.5 px-4 text-right">Invoices</th>
                <th className="py-2.5 px-4">Status</th>
                <th className="py-2.5 px-4 text-right">Actions</th>
              </tr>
            </thead>
            <tbody className="divide-y divide-slate-100">
              {batches.map((b) => (
                <tr key={b.id} className="hover:bg-slate-50">
                  <td className="py-2.5 px-4 font-medium text-slate-900">{b.originalFilename}</td>
                  <td className="py-2.5 px-4 font-mono text-slate-700">
                    {b.returnPeriod} ({b.financialYear})
                  </td>
                  <td className="py-2.5 px-4 font-mono text-right tabular-nums">{b.pageCount}</td>
                  <td className="py-2.5 px-4 font-mono text-right tabular-nums">{b.invoiceCount}</td>
                  <td className="py-2.5 px-4">
                    <span
                      className={`font-medium ${
                        b.status === 'completed'
                          ? 'text-emerald-700'
                          : b.status === 'failed'
                            ? 'text-red-700'
                            : 'text-amber-700'
                      }`}
                    >
                      {b.status === 'completed'
                        ? 'Extracted'
                        : b.status === 'failed'
                          ? `Failed: ${b.errorMessage || 'Error'}`
                          : 'Processing'}
                    </span>
                  </td>
                  <td className="py-2.5 px-4 text-right space-x-2 whitespace-nowrap">
                    {b.status === 'failed' && (
                      <button
                        type="button"
                        disabled={retryingBatchId === b.id || uploading}
                        onClick={() => handleRetryBatch(b)}
                        className="inline-flex items-center gap-1 rounded bg-[#EA580C] hover:bg-[#C2410C] disabled:opacity-50 text-white px-2.5 py-1 text-xs font-medium cursor-pointer"
                      >
                        <RotateCw
                          className={`h-3 w-3 ${retryingBatchId === b.id ? 'animate-spin' : ''}`}
                        />
                        {retryingBatchId === b.id ? 'Retrying...' : 'Retry'}
                      </button>
                    )}
                    <button
                      type="button"
                      onClick={() => setSelectedBatchId(selectedBatchId === b.id ? 'all' : b.id)}
                      className="text-[#0F2544] font-medium hover:underline cursor-pointer"
                    >
                      {selectedBatchId === b.id ? 'Show All' : 'Filter Batch'}
                    </button>
                    <button
                      type="button"
                      onClick={() => handleViewBatchPdf(b)}
                      className="inline-flex items-center gap-1 text-[#EA580C] font-medium hover:underline cursor-pointer"
                    >
                      <Eye className="h-3.5 w-3.5" /> PDF
                    </button>
                  </td>
                </tr>
              ))}
            </tbody>
          </table>
        </div>
      )}

      {/* Extracted Invoices Review & BUSY Export Bar */}
      <div className="rounded border border-slate-200 bg-white">
        <div className="p-4 border-b border-slate-200 flex flex-col lg:flex-row lg:items-center lg:justify-between gap-3">
          <div className="flex flex-wrap items-center gap-2">
            <input
              type="text"
              value={searchTerm}
              onChange={(e) => setSearchTerm(e.target.value)}
              placeholder="Search invoice no, party, GSTIN..."
              className="rounded border border-slate-300 px-3 py-1.5 text-xs w-56 focus:border-[#0F2544] focus:outline-none"
            />
            <select
              value={selectedBatchId}
              onChange={(e) => setSelectedBatchId(e.target.value)}
              className="rounded border border-slate-300 bg-white px-2.5 py-1.5 text-xs"
            >
              <option value="all">All Batches ({invoices.length})</option>
              {batches.map((b) => (
                <option key={b.id} value={b.id}>
                  {b.originalFilename} ({b.returnPeriod})
                </option>
              ))}
            </select>
            <div className="inline-flex rounded border border-slate-200 bg-slate-50 p-0.5 text-xs">
              {(['all', 'Verified', 'Needs Review', 'Error'] as const).map((st) => (
                <button
                  key={st}
                  type="button"
                  onClick={() => setStatusFilter(st)}
                  className={`px-2.5 py-1 rounded font-medium cursor-pointer whitespace-nowrap ${
                    statusFilter === st ? 'bg-white text-[#0F2544] shadow-xs' : 'text-slate-600'
                  }`}
                >
                  {st === 'all' ? `All (${batchScopedInvoices.length})` : st}
                </button>
              ))}
            </div>
          </div>

          <div className="flex flex-wrap items-center gap-2.5">
            {needsReviewCount > 0 && (
              <button
                type="button"
                onClick={handleBulkVerifyClean}
                className="rounded border border-[#0F2544] px-3 py-1.5 text-xs font-medium text-[#0F2544] hover:bg-slate-50 cursor-pointer whitespace-nowrap"
              >
                Verify {needsReviewCount} Math-Valid
              </button>
            )}
            <label className="inline-flex items-center gap-1.5 text-xs text-slate-600 cursor-pointer">
              <input
                type="checkbox"
                checked={includeNeedsReviewOnExport}
                onChange={(e) => setIncludeNeedsReviewOnExport(e.target.checked)}
                className="rounded border-slate-300"
              />
              Include "Needs Review"
            </label>
            <button
              type="button"
              disabled={exporting || batchScopedInvoices.length === 0 || errorCount > 0}
              onClick={handleGenerateBusyExcel}
              title={
                errorCount > 0
                  ? 'Resolve critical errors before generating BUSY Excel'
                  : 'Generate BUSY-compatible Excel'
              }
              className="inline-flex items-center gap-1.5 rounded bg-[#EA580C] hover:bg-[#C2410C] disabled:opacity-50 text-white text-xs font-medium px-3.5 py-2 cursor-pointer whitespace-nowrap"
            >
              <FileSpreadsheet className="h-4 w-4" />
              {exporting
                ? 'Generating...'
                : `Export BUSY ${category === 'sales' ? 'Sales' : 'Purchase'} Excel`}
            </button>
          </div>
        </div>

        {/* Summary Ribbon */}
        <div className="px-4 py-2 bg-slate-50 border-b border-slate-200 flex flex-wrap items-center gap-4 text-xs text-slate-600 tabular-nums">
          <span>
            Verified: <strong className="text-emerald-700">{verifiedCount}</strong>
          </span>
          <span>
            Needs Review: <strong className="text-amber-700">{needsReviewCount}</strong>
          </span>
          <span>
            Errors: <strong className={errorCount > 0 ? 'text-red-700' : 'text-slate-700'}>{errorCount}</strong>
          </span>
          {errorCount > 0 && (
            <span className="text-red-700 font-medium">
              Export locked until {errorCount} critical error(s) are corrected.
            </span>
          )}
        </div>

        {loading ? (
          <div className="p-8 text-center text-sm text-slate-500">Loading invoices...</div>
        ) : filteredInvoices.length === 0 ? (
          <div className="p-10 text-center text-sm text-slate-500">
            No {category} invoices found for the current filter. Upload a PDF above to extract
            invoices.
          </div>
        ) : (
          <div className="overflow-x-auto">
            <table className="w-full text-left border-collapse text-xs">
              <thead>
                <tr className="border-b border-slate-200 bg-slate-50 text-slate-600 font-semibold">
                  <th className="py-2.5 px-3">Pg</th>
                  <th className="py-2.5 px-3">Invoice No</th>
                  <th className="py-2.5 px-3">Date</th>
                  <th className="py-2.5 px-3">
                    {category === 'sales' ? 'Receiver Name' : 'Supplier Name'}
                  </th>
                  <th className="py-2.5 px-3">Party GSTIN</th>
                  <th className="py-2.5 px-3 text-right">Items</th>
                  <th className="py-2.5 px-3 text-right">Taxable</th>
                  <th className="py-2.5 px-3 text-right">CGST+SGST</th>
                  <th className="py-2.5 px-3 text-right">IGST</th>
                  <th className="py-2.5 px-3 text-right">Inv. Value</th>
                  <th className="py-2.5 px-3">Status</th>
                  <th className="py-2.5 px-3 text-right">Actions</th>
                </tr>
              </thead>
              <tbody className="divide-y divide-slate-100">
                {filteredInvoices.map((inv) => {
                  const partyName = category === 'sales' ? inv.receiverName : inv.supplierName;
                  const partyGstin = category === 'sales' ? inv.receiverGstin : inv.supplierGstin;
                  const cgstSgst = (
                    Number(inv.computedCgstTotal || 0) + Number(inv.computedSgstTotal || 0)
                  ).toFixed(2);
                  return (
                    <tr key={inv.id} className="hover:bg-slate-50">
                      <td className="py-2.5 px-3 font-mono text-slate-500 tabular-nums">
                        {inv.pageStart}
                        {inv.pageEnd !== inv.pageStart ? `-${inv.pageEnd}` : ''}
                      </td>
                      <td className="py-2.5 px-3 font-mono font-medium text-[#0F2544]">
                        {inv.invoiceNumber || '—'}
                      </td>
                      <td className="py-2.5 px-3 font-mono text-slate-700 tabular-nums">
                        {inv.invoiceDate || '—'}
                      </td>
                      <td className="py-2.5 px-3 text-slate-900 max-w-[190px] truncate">
                        {partyName || '—'}
                      </td>
                      <td className="py-2.5 px-3 font-mono text-slate-700 tabular-nums">
                        {partyGstin || '—'}
                      </td>
                      <td className="py-2.5 px-3 font-mono text-right tabular-nums">
                        {inv.items.length}
                      </td>
                      <td className="py-2.5 px-3 font-mono text-right tabular-nums">
                        {inv.computedTaxableTotal}
                      </td>
                      <td className="py-2.5 px-3 font-mono text-right tabular-nums">{cgstSgst}</td>
                      <td className="py-2.5 px-3 font-mono text-right tabular-nums">
                        {inv.computedIgstTotal}
                      </td>
                      <td className="py-2.5 px-3 font-mono font-semibold text-right text-[#0F2544] tabular-nums">
                        {inv.computedInvoiceTotal}
                      </td>
                      <td className="py-2.5 px-3">
                        <ReviewStatusBadge status={inv.reviewStatus} />
                      </td>
                      <td className="py-2.5 px-3 text-right whitespace-nowrap">
                        <button
                          type="button"
                          onClick={() => setEditingInvoice(inv)}
                          className="inline-flex items-center gap-1 text-[#0F2544] hover:text-[#EA580C] font-medium mr-2 cursor-pointer"
                        >
                          <Edit3 className="h-3.5 w-3.5" /> Review
                        </button>
                        <button
                          type="button"
                          onClick={() => handleDeleteInvoice(inv)}
                          className="text-slate-400 hover:text-red-600 cursor-pointer"
                          title="Delete invoice"
                        >
                          <Trash2 className="h-3.5 w-3.5" />
                        </button>
                      </td>
                    </tr>
                  );
                })}
              </tbody>
            </table>
          </div>
        )}
      </div>

      {/* Export History */}
      {exportsList.length > 0 && (
        <div className="rounded border border-slate-200 bg-white overflow-x-auto">
          <div className="px-5 py-3 border-b border-slate-200">
            <h2 className="font-display text-sm font-semibold text-[#0F2544]">
              Generated BUSY Excel Files ({exportsList.length})
            </h2>
          </div>
          <table className="w-full text-left border-collapse text-xs">
            <thead>
              <tr className="bg-slate-50 border-b border-slate-200 text-slate-600">
                <th className="py-2.5 px-4">Filename</th>
                <th className="py-2.5 px-4">Period</th>
                <th className="py-2.5 px-4 text-right">Invoices</th>
                <th className="py-2.5 px-4 text-right">Item Rows</th>
                <th className="py-2.5 px-4">Created</th>
                <th className="py-2.5 px-4 text-right">Download</th>
              </tr>
            </thead>
            <tbody className="divide-y divide-slate-100">
              {exportsList.map((exp) => (
                <tr key={exp.id} className="hover:bg-slate-50">
                  <td className="py-2.5 px-4 font-mono text-slate-900">{exp.filename}</td>
                  <td className="py-2.5 px-4 font-mono text-slate-600">
                    {exp.returnPeriod} ({exp.financialYear})
                  </td>
                  <td className="py-2.5 px-4 font-mono text-right tabular-nums">{exp.invoiceCount}</td>
                  <td className="py-2.5 px-4 font-mono text-right tabular-nums">{exp.rowCount}</td>
                  <td className="py-2.5 px-4 font-mono text-slate-500">
                    {new Date(exp.createdAt).toLocaleString()}
                  </td>
                  <td className="py-2.5 px-4 text-right">
                    <button
                      type="button"
                      onClick={() => handleDownloadExport(exp)}
                      className="inline-flex items-center gap-1 text-[#EA580C] font-medium hover:underline cursor-pointer"
                    >
                      <Download className="h-3.5 w-3.5" /> Download .xlsx
                    </button>
                  </td>
                </tr>
              ))}
            </tbody>
          </table>
        </div>
      )}

      {editingInvoice && (
        <InvoiceEditorModal
          token={token}
          invoice={editingInvoice}
          onClose={() => setEditingInvoice(null)}
          onSaved={async () => {
            setEditingInvoice(null);
            await loadWorkspaceData();
          }}
        />
      )}
    </div>
  );
}
