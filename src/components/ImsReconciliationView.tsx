import { useCallback, useEffect, useState, type FormEvent } from 'react';
import {
  AlertCircle,
  CheckCircle2,
  Download,
  Eye,
  GitCompare,
  Sparkles,
  X,
} from 'lucide-react';
import { apiFetch, apiFetchBlob, triggerBlobDownload } from '../lib/api.ts';
import type {
  BusyExportRecord,
  ClientRecord,
  ReconciliationResultRow,
  ReconciliationRun,
  ReconciliationStatus,
} from '../shared/types.ts';
import { ReconStatusBadge } from './StatusBadge.tsx';

interface ImsReconciliationViewProps {
  token: string;
  clients: ClientRecord[];
  activeClientId: string | null;
  onSelectClient: (clientId: string) => void;
  onNavigateClients: () => void;
}

const RECON_STATUS_FILTERS: Array<'all' | ReconciliationStatus> = [
  'all',
  'Exact Match',
  'Missing in IMS',
  'Missing in Books',
  'Value Mismatch',
  'GST Mismatch',
  'Date Mismatch',
  'Duplicate',
  'Possible Match',
];

export function ImsReconciliationView({
  token,
  clients,
  activeClientId,
  onSelectClient,
  onNavigateClients,
}: ImsReconciliationViewProps) {
  const activeClient = clients.find((c) => c.id === activeClientId) || null;

  const [purchaseExports, setPurchaseExports] = useState<BusyExportRecord[]>([]);
  const [runs, setRuns] = useState<ReconciliationRun[]>([]);
  const [selectedRunId, setSelectedRunId] = useState<string>('');

  const [booksSourceMode, setBooksSourceMode] = useState<'upload' | 'export'>('upload');
  const [selectedExportId, setSelectedExportId] = useState('');
  const [booksFile, setBooksFile] = useState<File | null>(null);
  const [imsFile, setImsFile] = useState<File | null>(null);
  const [useSampleIms, setUseSampleIms] = useState(false);

  const [fy, setFy] = useState(activeClient?.defaultFinancialYear || '2026-27');
  const [period, setPeriod] = useState(activeClient?.defaultReturnPeriod || '11/2026');
  const [running, setRunning] = useState(false);
  const [error, setError] = useState('');
  const [notice, setNotice] = useState('');

  const [statusFilter, setStatusFilter] = useState<'all' | ReconciliationStatus>('all');
  const [searchTerm, setSearchTerm] = useState('');
  const [inspectRow, setInspectRow] = useState<ReconciliationResultRow | null>(null);

  const loadData = useCallback(async () => {
    if (!activeClientId) return;
    setError('');
    try {
      const [expRes, recRes] = await Promise.all([
        apiFetch<{ exports: BusyExportRecord[] }>(`/api/clients/${activeClientId}/exports`, token),
        apiFetch<{ reconciliations: ReconciliationRun[] }>(
          `/api/clients/${activeClientId}/reconciliations`,
          token
        ),
      ]);
      const purExps = expRes.exports.filter((e) => e.category === 'purchase');
      setPurchaseExports(purExps);
      if (purExps.length > 0 && !selectedExportId) {
        setSelectedExportId(purExps[0].id);
        setBooksSourceMode('export');
      }
      setRuns(recRes.reconciliations);
      if (recRes.reconciliations.length > 0) {
        setSelectedRunId((prev) =>
          recRes.reconciliations.some((r) => r.id === prev) ? prev : recRes.reconciliations[0].id
        );
      } else {
        setSelectedRunId('');
      }
    } catch (err) {
      setError(err instanceof Error ? err.message : 'Failed to load reconciliation data.');
    }
  }, [activeClientId, token]);

  useEffect(() => {
    loadData();
  }, [loadData]);

  useEffect(() => {
    if (activeClient) {
      setFy(activeClient.defaultFinancialYear);
      setPeriod(activeClient.defaultReturnPeriod);
    }
  }, [activeClient?.id]);

  async function handleRunReconciliation(e: FormEvent) {
    e.preventDefault();
    if (!activeClientId) return;
    setError('');
    setNotice('');

    if (booksSourceMode === 'upload' && !booksFile) {
      setError('Please upload a Purchase Register Excel (.xlsx) file.');
      return;
    }
    if (booksSourceMode === 'export' && !selectedExportId) {
      setError('Please select a generated Purchase Register export.');
      return;
    }
    if (!imsFile && !useSampleIms) {
      setError('Please upload a GST Portal IMS (.csv/.xlsx) or GSTR-2B (.xlsx) file.');
      return;
    }

    setRunning(true);
    try {
      const form = new FormData();
      if (booksSourceMode === 'upload' && booksFile) {
        form.append('booksFile', booksFile);
      } else {
        form.append('exportId', selectedExportId);
      }

      if (imsFile && !useSampleIms) {
        form.append('imsFile', imsFile);
      } else {
        form.append('useSampleIms', 'true');
      }

      form.append('financialYear', fy);
      form.append('returnPeriod', period);

      const res = await apiFetch<{ reconciliation: ReconciliationRun }>(
        `/api/clients/${activeClientId}/reconciliations`,
        token,
        { method: 'POST', body: form }
      );
      setRuns((prev) => [res.reconciliation, ...prev]);
      setSelectedRunId(res.reconciliation.id);
      setNotice(
        `Reconciliation complete: ${res.reconciliation.summary.exactMatch} Exact Match, ${res.reconciliation.summary.missingInIms} Missing in IMS, ${res.reconciliation.summary.missingInBooks} Missing in Books.`
      );
      setBooksFile(null);
      setImsFile(null);
      setUseSampleIms(false);
    } catch (err) {
      setError(err instanceof Error ? err.message : 'IMS reconciliation failed.');
    } finally {
      setRunning(false);
    }
  }

  async function handleDownloadReport(run: ReconciliationRun) {
    if (!activeClientId) return;
    try {
      const blob = await apiFetchBlob(
        `/api/clients/${activeClientId}/reconciliations/${run.id}/report`,
        token
      );
      triggerBlobDownload(blob, run.reportFilename);
    } catch (err) {
      setError(err instanceof Error ? err.message : 'Failed to download reconciliation report.');
    }
  }

  if (clients.length === 0) {
    return (
      <div className="rounded border border-slate-200 bg-white p-10 text-center">
        <GitCompare className="h-8 w-8 text-slate-300 mx-auto mb-3" />
        <h2 className="font-display text-lg font-semibold text-[#0F2544]">No Clients Available</h2>
        <p className="text-sm text-slate-600 mt-1">
          Create or assign a client first before running Purchase Register vs IMS reconciliation.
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

  const activeRun = runs.find((r) => r.id === selectedRunId) || null;
  const filteredRows = (activeRun?.rows || []).filter((row) => {
    if (statusFilter !== 'all' && row.status !== statusFilter) return false;
    if (searchTerm.trim()) {
      const q = searchTerm.toLowerCase();
      const hit =
        row.supplierGstin.toLowerCase().includes(q) ||
        row.supplierName.toLowerCase().includes(q) ||
        row.invoiceNumber.toLowerCase().includes(q) ||
        row.reason.toLowerCase().includes(q);
      if (!hit) return false;
    }
    return true;
  });

  return (
    <div className="space-y-6">
      <div className="flex flex-col sm:flex-row sm:items-center sm:justify-between gap-4">
        <div>
          <h1 className="font-display text-2xl font-bold text-[#0F2544]">
            IMS / GSTR-2B Reconciliation
          </h1>
          <p className="text-sm text-slate-600 mt-0.5">
            Compare Purchase Register Excel against either a GST Portal IMS (.csv/.xlsx) or GSTR-2B
            (.xlsx) statement.
          </p>
        </div>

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

      {/* Upload & Run Reconciliation Card */}
      <form
        onSubmit={handleRunReconciliation}
        className="rounded border border-slate-200 bg-white p-5 space-y-4"
      >
        <div className="flex flex-col sm:flex-row sm:items-center sm:justify-between gap-2">
          <h2 className="font-display text-base font-semibold text-[#0F2544]">
            New Reconciliation Run
          </h2>
          <div className="flex items-center gap-2 text-xs">
            <span className="text-slate-500">FY:</span>
            <input
              type="text"
              value={fy}
              onChange={(e) => setFy(e.target.value)}
              className="w-20 rounded border border-slate-300 px-2 py-1 font-mono"
            />
            <span className="text-slate-500">Period:</span>
            <input
              type="text"
              value={period}
              onChange={(e) => setPeriod(e.target.value)}
              className="w-20 rounded border border-slate-300 px-2 py-1 font-mono"
            />
          </div>
        </div>

        <div className="grid grid-cols-1 lg:grid-cols-2 gap-5">
          {/* Books Purchase Register Input */}
          <div className="rounded border border-slate-200 bg-slate-50 p-4 space-y-3">
            <div className="flex items-center justify-between">
              <span className="text-xs font-semibold text-[#0F2544]">
                1. Purchase Register (Books .xlsx)
              </span>
              {purchaseExports.length > 0 && (
                <div className="inline-flex rounded border border-slate-300 bg-white p-0.5 text-xs">
                  <button
                    type="button"
                    onClick={() => setBooksSourceMode('export')}
                    className={`px-2 py-0.5 rounded cursor-pointer ${
                      booksSourceMode === 'export' ? 'bg-[#0F2544] text-white' : 'text-slate-600'
                    }`}
                  >
                    Saved Export
                  </button>
                  <button
                    type="button"
                    onClick={() => setBooksSourceMode('upload')}
                    className={`px-2 py-0.5 rounded cursor-pointer ${
                      booksSourceMode === 'upload' ? 'bg-[#0F2544] text-white' : 'text-slate-600'
                    }`}
                  >
                    Upload File
                  </button>
                </div>
              )}
            </div>

            {booksSourceMode === 'export' && purchaseExports.length > 0 ? (
              <select
                value={selectedExportId}
                onChange={(e) => setSelectedExportId(e.target.value)}
                className="w-full rounded border border-slate-300 bg-white px-3 py-2 text-xs font-mono"
              >
                {purchaseExports.map((exp) => (
                  <option key={exp.id} value={exp.id}>
                    {exp.filename} ({exp.invoiceCount} inv · {exp.returnPeriod})
                  </option>
                ))}
              </select>
            ) : (
              <input
                type="file"
                accept=".xlsx,.xls"
                onChange={(e) => setBooksFile(e.target.files?.[0] || null)}
                className="w-full rounded border border-slate-300 bg-white px-3 py-1.5 text-xs file:mr-3 file:rounded file:border-0 file:bg-slate-100 file:px-2.5 file:py-1 file:text-xs file:font-medium"
              />
            )}
          </div>

          {/* GST Portal IMS or GSTR-2B Input */}
          <div className="rounded border border-slate-200 bg-slate-50 p-4 space-y-3">
            <div className="flex items-center justify-between gap-2">
              <span className="text-xs font-semibold text-[#0F2544]">
                2. GST Portal File — IMS (.csv/.xlsx) or GSTR-2B (.xlsx)
              </span>
              <button
                type="button"
                onClick={() => {
                  setUseSampleIms(!useSampleIms);
                  if (!useSampleIms) setImsFile(null);
                }}
                className={`inline-flex items-center gap-1 rounded border px-2 py-0.5 text-xs font-medium cursor-pointer ${
                  useSampleIms
                    ? 'border-[#EA580C] bg-orange-50 text-[#EA580C]'
                    : 'border-slate-300 bg-white text-slate-700'
                }`}
              >
                <Sparkles className="h-3 w-3" />
                {useSampleIms ? 'Using Attached IMS Sample' : 'Use Attached Sample IMS CSV'}
              </button>
            </div>

            {useSampleIms ? (
              <div className="rounded border border-orange-200 bg-white px-3 py-2 text-xs font-mono text-slate-700">
                IMS_B2B_A_07DRCPS8617F2ZH_29112026_54d162a1.csv (Period: 11/2026)
              </div>
            ) : (
              <input
                type="file"
                accept=".csv,.xlsx,.xls"
                onChange={(e) => setImsFile(e.target.files?.[0] || null)}
                className="w-full rounded border border-slate-300 bg-white px-3 py-1.5 text-xs file:mr-3 file:rounded file:border-0 file:bg-slate-100 file:px-2.5 file:py-1 file:text-xs file:font-medium"
              />
            )}
          </div>
        </div>

        <div className="flex items-center justify-between pt-1">
          <p className="text-xs text-slate-500">
            Note: Ensure return periods match when expecting confirmed matches; mismatched periods are
            flagged transparently.
          </p>
          <button
            type="submit"
            disabled={running}
            className="inline-flex items-center gap-2 rounded bg-[#EA580C] hover:bg-[#C2410C] disabled:opacity-50 text-white text-sm font-medium px-4 py-2 cursor-pointer whitespace-nowrap"
          >
            <GitCompare className="h-4 w-4" />
            {running ? 'Reconciling...' : 'Run Reconciliation'}
          </button>
        </div>
      </form>

      {/* Previous Runs Selector & Results */}
      {activeRun && (
        <div className="space-y-4">
          <div className="flex flex-col sm:flex-row sm:items-center sm:justify-between gap-3">
            <div className="flex items-center gap-3">
              <label className="text-xs font-semibold text-slate-700">Reconciliation Run:</label>
              <select
                value={activeRun.id}
                onChange={(e) => setSelectedRunId(e.target.value)}
                className="rounded border border-slate-300 bg-white px-3 py-1.5 text-xs font-mono"
              >
                {runs.map((r) => (
                  <option key={r.id} value={r.id}>
                    {r.returnPeriod} ({r.financialYear}) — {r.booksFilename} vs {r.imsFilename}
                  </option>
                ))}
              </select>
            </div>
            <button
              type="button"
              onClick={() => handleDownloadReport(activeRun)}
              className="inline-flex items-center gap-1.5 rounded bg-[#0F2544] hover:bg-[#16325C] text-white text-xs font-medium px-3.5 py-2 cursor-pointer whitespace-nowrap"
            >
              <Download className="h-3.5 w-3.5" />
              Download Reconciliation Report (.xlsx)
            </button>
          </div>

          {/* Summary Grid */}
          <div className="grid grid-cols-2 sm:grid-cols-5 lg:grid-cols-10 gap-2.5">
            {[
              ['Books', activeRun.summary.totalBooks, 'text-[#0F2544]'],
              ['IMS', activeRun.summary.totalIms, 'text-[#0F2544]'],
              ['Exact Match', activeRun.summary.exactMatch, 'text-emerald-700'],
              ['Missing IMS', activeRun.summary.missingInIms, 'text-red-700'],
              ['Missing Books', activeRun.summary.missingInBooks, 'text-red-700'],
              ['Value Diff', activeRun.summary.valueMismatch, 'text-orange-700'],
              ['GST Diff', activeRun.summary.gstMismatch, 'text-orange-700'],
              ['Date Diff', activeRun.summary.dateMismatch, 'text-orange-700'],
              ['Duplicate', activeRun.summary.duplicate, 'text-rose-700'],
              ['Possible', activeRun.summary.possibleMatch, 'text-sky-700'],
            ].map(([label, val, color]) => (
              <div key={String(label)} className="rounded border border-slate-200 bg-white p-3">
                <div className="text-[11px] font-medium text-slate-500 truncate">{label}</div>
                <div className={`mt-1 font-mono text-lg font-bold tabular-nums ${color}`}>
                  {val}
                </div>
              </div>
            ))}
          </div>

          {/* Results Table */}
          <div className="rounded border border-slate-200 bg-white">
            <div className="p-3.5 border-b border-slate-200 flex flex-wrap items-center justify-between gap-3">
              <input
                type="text"
                value={searchTerm}
                onChange={(e) => setSearchTerm(e.target.value)}
                placeholder="Search GSTIN, supplier, invoice no..."
                className="rounded border border-slate-300 px-3 py-1.5 text-xs w-64 focus:border-[#0F2544] focus:outline-none"
              />
              <div className="flex flex-wrap items-center gap-1">
                {RECON_STATUS_FILTERS.map((st) => (
                  <button
                    key={st}
                    type="button"
                    onClick={() => setStatusFilter(st)}
                    className={`px-2.5 py-1 rounded text-xs font-medium cursor-pointer whitespace-nowrap ${
                      statusFilter === st
                        ? 'bg-[#0F2544] text-white'
                        : 'bg-slate-100 text-slate-700 hover:bg-slate-200'
                    }`}
                  >
                    {st === 'all' ? `All (${activeRun.rows.length})` : st}
                  </button>
                ))}
              </div>
            </div>

            <div className="overflow-x-auto">
              <table className="w-full text-left border-collapse text-xs">
                <thead>
                  <tr className="bg-slate-50 border-b border-slate-200 text-slate-600 font-semibold">
                    <th className="py-2.5 px-3">Status</th>
                    <th className="py-2.5 px-3">Supplier GSTIN</th>
                    <th className="py-2.5 px-3">Supplier Name</th>
                    <th className="py-2.5 px-3">Invoice No</th>
                    <th className="py-2.5 px-3">Books Date</th>
                    <th className="py-2.5 px-3">
                      {activeRun.portalFormat === 'GSTR-2B' ? 'GSTR-2B Date' : 'Portal Date'}
                    </th>
                    <th className="py-2.5 px-3 text-right">Books Total</th>
                    <th className="py-2.5 px-3 text-right">
                      {activeRun.portalFormat === 'GSTR-2B' ? 'GSTR-2B Total' : 'Portal Total'}
                    </th>
                    <th className="py-2.5 px-3">
                      {activeRun.portalFormat === 'GSTR-2B'
                        ? 'ITC / Source'
                        : 'IMS Status / Source'}
                    </th>
                    <th className="py-2.5 px-3 text-right">Inspect</th>
                  </tr>
                </thead>
                <tbody className="divide-y divide-slate-100">
                  {filteredRows.map((row) => (
                    <tr key={row.id} className="hover:bg-slate-50">
                      <td className="py-2.5 px-3">
                        <ReconStatusBadge status={row.status} />
                      </td>
                      <td className="py-2.5 px-3 font-mono text-slate-700 tabular-nums">
                        {row.supplierGstin}
                      </td>
                      <td className="py-2.5 px-3 text-slate-900 max-w-[180px] truncate">
                        {row.supplierName || '—'}
                      </td>
                      <td className="py-2.5 px-3 font-mono font-medium text-[#0F2544]">
                        {row.invoiceNumber}
                      </td>
                      <td className="py-2.5 px-3 font-mono text-slate-600 tabular-nums">
                        {row.bookRecord?.invoiceDate || '—'}
                      </td>
                      <td className="py-2.5 px-3 font-mono text-slate-600 tabular-nums">
                        {row.imsRecord?.invoiceDate || '—'}
                      </td>
                      <td className="py-2.5 px-3 font-mono text-right tabular-nums">
                        {row.bookRecord?.invoiceValue || '—'}
                      </td>
                      <td className="py-2.5 px-3 font-mono text-right tabular-nums">
                        {row.imsRecord?.invoiceValue || '—'}
                      </td>
                      <td className="py-2.5 px-3 text-slate-600">
                        {row.imsRecord
                          ? row.imsRecord.portalFormat === 'GSTR-2B'
                            ? `ITC: ${row.imsRecord.itcAvailability || 'NA'} · ${row.imsRecord.source || 'GSTR-2B'} (${row.imsRecord.sourceReturnPeriod || 'NA'})`
                            : `${row.imsRecord.status || 'NA'} · ${row.imsRecord.source || 'NA'} (${row.imsRecord.sourceReturnPeriod || 'NA'})`
                          : activeRun.portalFormat === 'GSTR-2B'
                            ? 'Not in GSTR-2B'
                            : 'Not in Portal'}
                      </td>
                      <td className="py-2.5 px-3 text-right">
                        <button
                          type="button"
                          onClick={() => setInspectRow(row)}
                          className="inline-flex items-center gap-1 text-[#EA580C] font-medium hover:underline cursor-pointer"
                        >
                          <Eye className="h-3.5 w-3.5" /> Details
                        </button>
                      </td>
                    </tr>
                  ))}
                </tbody>
              </table>
            </div>
          </div>
        </div>
      )}

      {/* Side-by-side Detail Inspector Modal */}
      {inspectRow && (
        <div className="fixed inset-0 z-50 bg-slate-900/50 flex items-center justify-center p-4">
          <div className="w-full max-w-3xl rounded border border-slate-200 bg-white shadow-xl">
            <div className="flex items-center justify-between border-b border-slate-200 bg-[#0F2544] text-white px-5 py-3.5">
              <div className="flex items-center gap-3">
                <h3 className="font-display text-base font-semibold">
                  Invoice Comparison — {inspectRow.invoiceNumber}
                </h3>
              </div>
              <button
                type="button"
                onClick={() => setInspectRow(null)}
                className="text-slate-300 hover:text-white cursor-pointer"
              >
                <X className="h-5 w-5" />
              </button>
            </div>
            <div className="p-5 space-y-4 text-xs">
              <div className="flex items-center justify-between">
                <ReconStatusBadge status={inspectRow.status} />
                <span className="font-mono text-slate-600">{inspectRow.supplierGstin}</span>
              </div>
              <div className="rounded border border-slate-200 bg-slate-50 p-3 text-slate-800">
                {inspectRow.reason}
              </div>

              <div className="grid grid-cols-1 sm:grid-cols-2 gap-4">
                <div className="rounded border border-slate-200 p-4 space-y-1.5">
                  <div className="font-semibold text-[#0F2544] mb-2">
                    Purchase Register (Books)
                  </div>
                  {inspectRow.bookRecord ? (
                    <>
                      <div>Supplier: {inspectRow.bookRecord.supplierName}</div>
                      <div className="font-mono">Invoice No: {inspectRow.bookRecord.invoiceNumber}</div>
                      <div className="font-mono">Date: {inspectRow.bookRecord.invoiceDate}</div>
                      <div className="font-mono">Taxable: ₹{inspectRow.bookRecord.taxableValue}</div>
                      <div className="font-mono">CGST: ₹{inspectRow.bookRecord.cgst}</div>
                      <div className="font-mono">SGST: ₹{inspectRow.bookRecord.sgst}</div>
                      <div className="font-mono">IGST: ₹{inspectRow.bookRecord.igst}</div>
                      <div className="font-mono font-bold text-[#0F2544]">
                        Total: ₹{inspectRow.bookRecord.invoiceValue}
                      </div>
                    </>
                  ) : (
                    <div className="text-slate-500">Not recorded in Purchase Register.</div>
                  )}
                </div>

                <div className="rounded border border-slate-200 p-4 space-y-1.5">
                  <div className="font-semibold text-[#0F2544] mb-2">
                    {inspectRow.imsRecord?.portalFormat === 'GSTR-2B' ||
                    activeRun?.portalFormat === 'GSTR-2B'
                      ? 'GST Portal GSTR-2B'
                      : 'GST Portal IMS'}
                  </div>
                  {inspectRow.imsRecord ? (
                    <>
                      <div>Trade Name: {inspectRow.imsRecord.tradeName}</div>
                      <div className="font-mono">Invoice No: {inspectRow.imsRecord.invoiceNumber}</div>
                      <div className="font-mono">Date: {inspectRow.imsRecord.invoiceDate}</div>
                      <div className="font-mono">Taxable: ₹{inspectRow.imsRecord.taxableValue}</div>
                      <div className="font-mono">Central Tax: ₹{inspectRow.imsRecord.centralTax}</div>
                      <div className="font-mono">State Tax: ₹{inspectRow.imsRecord.stateTax}</div>
                      <div className="font-mono">Integrated Tax: ₹{inspectRow.imsRecord.integratedTax}</div>
                      <div className="font-mono font-bold text-[#0F2544]">
                        Total: ₹{inspectRow.imsRecord.invoiceValue}
                      </div>
                      <div className="pt-2 border-t border-slate-100 text-slate-600">
                        {inspectRow.imsRecord.portalFormat === 'GSTR-2B' ? (
                          <>
                            ITC Availability:{' '}
                            <strong>{inspectRow.imsRecord.itcAvailability || 'NA'}</strong> · Source:{' '}
                            {inspectRow.imsRecord.source || 'GSTR-2B'} (
                            {inspectRow.imsRecord.sourceReturnPeriod || 'NA'})
                            {inspectRow.imsRecord.sourceReturnFilingDate
                              ? ` · Filed: ${inspectRow.imsRecord.sourceReturnFilingDate}`
                              : ''}
                          </>
                        ) : (
                          <>
                            IMS Action: <strong>{inspectRow.imsRecord.status || 'NA'}</strong> ·
                            Source: {inspectRow.imsRecord.source || 'NA'} (
                            {inspectRow.imsRecord.sourceReturnPeriod || 'NA'}) · Filing:{' '}
                            {inspectRow.imsRecord.sourceFilingStatus || 'NA'}
                          </>
                        )}
                      </div>
                      {inspectRow.imsRecord.remarks && (
                        <div className="text-slate-500">Remarks: {inspectRow.imsRecord.remarks}</div>
                      )}
                    </>
                  ) : (
                    <div className="text-slate-500">
                      Not present in uploaded{' '}
                      {activeRun?.portalFormat === 'GSTR-2B' ? 'GSTR-2B' : 'IMS'} file.
                    </div>
                  )}
                </div>
              </div>
            </div>
          </div>
        </div>
      )}
    </div>
  );
}
