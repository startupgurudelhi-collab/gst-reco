import { useEffect, useState } from 'react';
import { ArrowRight, Building2, FileSpreadsheet, FileText, GitCompare } from 'lucide-react';
import { apiFetch } from '../lib/api.ts';
import type { ClientRecord, DocumentBatch, ReconciliationSummaryCounts } from '../shared/types.ts';

interface DashboardData {
  clientCount: number;
  batchCount: number;
  invoiceStats: {
    total: number;
    sales: number;
    purchase: number;
    verified: number;
    needsReview: number;
    error: number;
  };
  exportCount: number;
  reconciliationCount: number;
  recentBatches: DocumentBatch[];
  recentReconciliations: Array<{
    id: string;
    clientId: string;
    financialYear: string;
    returnPeriod: string;
    booksFilename: string;
    imsFilename: string;
    summary: ReconciliationSummaryCounts;
    createdAt: string;
  }>;
}

interface DashboardViewProps {
  token: string;
  clients: ClientRecord[];
  activeClient: ClientRecord | null;
  onSelectClientAndNavigate: (clientId: string, nav: 'processing' | 'reconciliation') => void;
  onNavigate: (nav: 'clients' | 'processing' | 'reconciliation') => void;
}

export function DashboardView({
  token,
  clients,
  activeClient,
  onSelectClientAndNavigate,
  onNavigate,
}: DashboardViewProps) {
  const [data, setData] = useState<DashboardData | null>(null);
  const [loading, setLoading] = useState(true);
  const [error, setError] = useState('');

  useEffect(() => {
    let cancelled = false;
    setLoading(true);
    apiFetch<DashboardData>('/api/dashboard', token)
      .then((res) => {
        if (!cancelled) {
          setData(res);
          setError('');
        }
      })
      .catch((err) => {
        if (!cancelled) setError(err instanceof Error ? err.message : 'Failed to load dashboard.');
      })
      .finally(() => {
        if (!cancelled) setLoading(false);
      });
    return () => {
      cancelled = true;
    };
  }, [token]);

  const clientNameById = new Map(clients.map((c) => [c.id, c.name]));

  if (loading) {
    return (
      <div className="space-y-6">
        <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-4 gap-4">
          {[1, 2, 3, 4].map((i) => (
            <div key={i} className="h-24 rounded border border-slate-200 bg-white animate-pulse" />
          ))}
        </div>
        <div className="h-64 rounded border border-slate-200 bg-white animate-pulse" />
      </div>
    );
  }

  if (error) {
    return (
      <div className="rounded border border-red-200 bg-red-50 p-4 text-sm text-red-800">{error}</div>
    );
  }

  return (
    <div className="space-y-6">
      <div className="flex flex-col sm:flex-row sm:items-center sm:justify-between gap-4">
        <div>
          <h1 className="font-display text-2xl font-bold text-[#0F2544]">Accounting Overview</h1>
          <p className="text-sm text-slate-600 mt-0.5">
            {activeClient
              ? `Active Workspace: ${activeClient.name} (${activeClient.gstin})`
              : 'Select or create a client to begin PDF extraction and IMS reconciliation.'}
          </p>
        </div>
        <div className="flex items-center gap-3">
          <button
            onClick={() => onNavigate('processing')}
            className="inline-flex items-center gap-2 rounded bg-[#EA580C] hover:bg-[#C2410C] text-white text-sm font-medium px-4 py-2 transition-colors whitespace-nowrap shrink-0 cursor-pointer"
          >
            <FileText className="h-4 w-4" />
            Process Invoices
          </button>
          <button
            onClick={() => onNavigate('reconciliation')}
            className="inline-flex items-center gap-2 rounded border border-[#0F2544] text-[#0F2544] hover:bg-[#0F2544] hover:text-white text-sm font-medium px-4 py-2 transition-colors whitespace-nowrap shrink-0 cursor-pointer"
          >
            <GitCompare className="h-4 w-4" />
            IMS Reconciliation
          </button>
        </div>
      </div>

      {/* KPI Row */}
      <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-4 gap-4">
        <div className="rounded border border-slate-200 bg-white p-5">
          <div className="flex items-center justify-between text-xs font-medium text-slate-500">
            <span>Assigned Clients</span>
            <Building2 className="h-4 w-4 text-[#0F2544]" />
          </div>
          <div className="mt-2 font-mono text-2xl font-bold text-[#0F2544] tabular-nums">
            {data?.clientCount ?? 0}
          </div>
          <div className="mt-1 text-xs text-slate-500">
            {data?.batchCount ?? 0} PDF batch(es) processed
          </div>
        </div>

        <div className="rounded border border-slate-200 bg-white p-5">
          <div className="flex items-center justify-between text-xs font-medium text-slate-500">
            <span>Extracted Invoices</span>
            <FileText className="h-4 w-4 text-[#EA580C]" />
          </div>
          <div className="mt-2 font-mono text-2xl font-bold text-[#0F2544] tabular-nums">
            {data?.invoiceStats.total ?? 0}
          </div>
          <div className="mt-1 text-xs text-slate-500 tabular-nums">
            {data?.invoiceStats.sales ?? 0} Sales · {data?.invoiceStats.purchase ?? 0} Purchase
          </div>
        </div>

        <div className="rounded border border-slate-200 bg-white p-5">
          <div className="flex items-center justify-between text-xs font-medium text-slate-500">
            <span>Review Status</span>
            <FileSpreadsheet className="h-4 w-4 text-emerald-600" />
          </div>
          <div className="mt-2 font-mono text-2xl font-bold text-emerald-700 tabular-nums">
            {data?.invoiceStats.verified ?? 0} Verified
          </div>
          <div className="mt-1 text-xs text-slate-600 tabular-nums">
            {data?.invoiceStats.needsReview ?? 0} Needs Review ·{' '}
            <span className={(data?.invoiceStats.error ?? 0) > 0 ? 'text-red-700 font-medium' : ''}>
              {data?.invoiceStats.error ?? 0} Error
            </span>
          </div>
        </div>

        <div className="rounded border border-slate-200 bg-white p-5">
          <div className="flex items-center justify-between text-xs font-medium text-slate-500">
            <span>Exports &amp; Reconciliations</span>
            <GitCompare className="h-4 w-4 text-[#0F2544]" />
          </div>
          <div className="mt-2 font-mono text-2xl font-bold text-[#0F2544] tabular-nums">
            {data?.exportCount ?? 0} / {data?.reconciliationCount ?? 0}
          </div>
          <div className="mt-1 text-xs text-slate-500">BUSY Excel files · IMS runs</div>
        </div>
      </div>

      {/* Two-Column Activity Tables */}
      <div className="grid grid-cols-1 lg:grid-cols-2 gap-6">
        <div className="rounded border border-slate-200 bg-white">
          <div className="flex items-center justify-between border-b border-slate-200 px-5 py-3.5">
            <h2 className="font-display text-base font-semibold text-[#0F2544]">
              Recent PDF Processing Batches
            </h2>
            <button
              onClick={() => onNavigate('processing')}
              className="text-xs font-medium text-[#EA580C] hover:underline inline-flex items-center gap-1 cursor-pointer"
            >
              Open Module <ArrowRight className="h-3.5 w-3.5" />
            </button>
          </div>
          {!data || data.recentBatches.length === 0 ? (
            <div className="p-8 text-center text-sm text-slate-500">
              No PDF batches uploaded yet.{' '}
              <button
                onClick={() => onNavigate('clients')}
                className="text-[#EA580C] font-medium hover:underline cursor-pointer"
              >
                Select or add a client
              </button>{' '}
              to process invoices.
            </div>
          ) : (
            <div className="divide-y divide-slate-100">
              {data.recentBatches.map((batch) => (
                <div
                  key={batch.id}
                  className="px-5 py-3 flex items-center justify-between gap-4 hover:bg-slate-50"
                >
                  <div className="min-w-0">
                    <div className="text-sm font-medium text-slate-900 truncate">
                      {batch.originalFilename}
                    </div>
                    <div className="text-xs text-slate-500 mt-0.5">
                      {clientNameById.get(batch.clientId) || 'Client'} ·{' '}
                      {batch.category === 'sales' ? 'Sales' : 'Purchase'} · {batch.returnPeriod} (
                      {batch.financialYear})
                    </div>
                  </div>
                  <div className="text-right shrink-0">
                    <div className="font-mono text-xs font-semibold text-[#0F2544] tabular-nums">
                      {batch.invoiceCount} inv · {batch.pageCount} pg
                    </div>
                    <button
                      onClick={() => onSelectClientAndNavigate(batch.clientId, 'processing')}
                      className="text-xs text-[#EA580C] hover:underline cursor-pointer"
                    >
                      Inspect
                    </button>
                  </div>
                </div>
              ))}
            </div>
          )}
        </div>

        <div className="rounded border border-slate-200 bg-white">
          <div className="flex items-center justify-between border-b border-slate-200 px-5 py-3.5">
            <h2 className="font-display text-base font-semibold text-[#0F2544]">
              Recent IMS Reconciliation Runs
            </h2>
            <button
              onClick={() => onNavigate('reconciliation')}
              className="text-xs font-medium text-[#EA580C] hover:underline inline-flex items-center gap-1 cursor-pointer"
            >
              Open Module <ArrowRight className="h-3.5 w-3.5" />
            </button>
          </div>
          {!data || data.recentReconciliations.length === 0 ? (
            <div className="p-8 text-center text-sm text-slate-500">
              No IMS reconciliation runs recorded yet. Upload a Purchase Register Excel and GST
              Portal IMS file to begin.
            </div>
          ) : (
            <div className="divide-y divide-slate-100">
              {data.recentReconciliations.map((run) => (
                <div
                  key={run.id}
                  className="px-5 py-3 flex items-center justify-between gap-4 hover:bg-slate-50"
                >
                  <div className="min-w-0">
                    <div className="text-sm font-medium text-slate-900 truncate">
                      {clientNameById.get(run.clientId) || 'Client'} — {run.returnPeriod} (
                      {run.financialYear})
                    </div>
                    <div className="text-xs text-slate-500 mt-0.5 truncate">
                      {run.booksFilename} vs {run.imsFilename}
                    </div>
                  </div>
                  <div className="text-right shrink-0">
                    <div className="font-mono text-xs text-slate-700 tabular-nums">
                      {run.summary.exactMatch} Matched ·{' '}
                      {run.summary.missingInIms + run.summary.missingInBooks} Missing
                    </div>
                    <button
                      onClick={() => onSelectClientAndNavigate(run.clientId, 'reconciliation')}
                      className="text-xs text-[#EA580C] hover:underline cursor-pointer"
                    >
                      View Results
                    </button>
                  </div>
                </div>
              ))}
            </div>
          )}
        </div>
      </div>
    </div>
  );
}
