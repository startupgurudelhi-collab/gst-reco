import { useEffect, useMemo, useRef, useState } from 'react';
import {
  AlertTriangle,
  CheckCircle2,
  Database,
  FileWarning,
  Layers,
  Loader2,
  ShieldAlert,
  ShieldCheck,
  Trash2,
  X,
} from 'lucide-react';
import { apiFetch } from '../lib/api.ts';
import type {
  BulkDeleteCategoryScope,
  BulkInvoiceDeleteMode,
  BulkInvoiceDeletePreviewResponse,
  BulkInvoiceDeleteResult,
  ClientRecord,
  DocumentBatch,
  UserRole,
} from '../shared/types.ts';

export interface BulkInvoiceDeleteModalProps {
  token: string;
  client: ClientRecord;
  userRole: UserRole;
  activeCategory: 'sales' | 'purchase';
  batches: DocumentBatch[];
  initialMode: BulkInvoiceDeleteMode;
  selectedInvoiceIds?: string[];
  initialBatchId?: string;
  onClose: () => void;
  onDeleted: (result: BulkInvoiceDeleteResult) => Promise<void> | void;
}

function createRequestId(): string {
  if (typeof crypto !== 'undefined' && typeof crypto.randomUUID === 'function') {
    return crypto.randomUUID();
  }
  return `bd_${Date.now()}_${Math.random().toString(36).slice(2, 10)}`;
}

const PROCESSED_DATA_MODES: Array<{
  mode: Exclude<BulkInvoiceDeleteMode, 'selected_ids'>;
  title: string;
  description: string;
  adminOnly?: boolean;
}> = [
  {
    mode: 'batch_verified',
    title: 'Verified Invoices in One Batch',
    description: 'Delete only Verified/processed invoices in the chosen PDF batch. Keeps unverified rows and PDF intact.',
  },
  {
    mode: 'batches_verified',
    title: 'Processed Invoices Across Batches',
    description: 'Select multiple PDF batches and remove all Verified/processed invoices across them in one step.',
  },
  {
    mode: 'batch_all',
    title: 'All Invoices in One Batch',
    description: 'Remove every invoice (all statuses) extracted from the chosen batch while keeping the PDF and batch record.',
  },
  {
    mode: 'client_all',
    title: 'All Invoices for Current Client',
    description: 'Remove all extracted invoice records for this client. Requires Super Admin privileges and typed confirmation.',
    adminOnly: true,
  },
];

export function BulkInvoiceDeleteModal({
  token,
  client,
  userRole,
  activeCategory,
  batches,
  initialMode,
  selectedInvoiceIds = [],
  initialBatchId,
  onClose,
  onDeleted,
}: BulkInvoiceDeleteModalProps) {
  const isSelectedMode = initialMode === 'selected_ids';
  const [mode, setMode] = useState<BulkInvoiceDeleteMode>(initialMode);

  const invoiceBatches = useMemo(
    () => batches.filter((b) => b.category === activeCategory),
    [batches, activeCategory]
  );

  const defaultBatchId = useMemo(() => {
    if (initialBatchId && invoiceBatches.some((b) => b.id === initialBatchId)) {
      return initialBatchId;
    }
    return invoiceBatches[0]?.id || '';
  }, [initialBatchId, invoiceBatches]);

  const [singleBatchId, setSingleBatchId] = useState<string>(defaultBatchId);
  const [multiBatchIds, setMultiBatchIds] = useState<string[]>(() =>
    defaultBatchId ? [defaultBatchId] : []
  );
  const [clientScope, setClientScope] = useState<BulkDeleteCategoryScope>('all');

  // High-level confirmation for client_all
  const [confirmationInput, setConfirmationInput] = useState('');
  const [acknowledgedHighLevel, setAcknowledgedHighLevel] = useState(false);

  // Preview state
  const [preview, setPreview] = useState<BulkInvoiceDeletePreviewResponse | null>(null);
  const [loadingPreview, setLoadingPreview] = useState(false);
  const [previewError, setPreviewError] = useState('');

  // Execute state
  const [executing, setExecuting] = useState(false);
  const [executeError, setExecuteError] = useState('');
  const activeRequestIdRef = useRef<string>(createRequestId());

  // Reset confirmation fields & idempotency key when target changes
  useEffect(() => {
    setConfirmationInput('');
    setAcknowledgedHighLevel(false);
    setExecuteError('');
    activeRequestIdRef.current = createRequestId();
  }, [mode, singleBatchId, multiBatchIds, clientScope, selectedInvoiceIds]);

  const isAdmin = userRole === 'admin';
  const isUnauthorizedForMode = mode === 'client_all' && !isAdmin;

  const canBuildPreviewPayload = useMemo(() => {
    if (isUnauthorizedForMode) return false;
    if (mode === 'selected_ids') return selectedInvoiceIds.length > 0;
    if (mode === 'batch_verified' || mode === 'batch_all') return Boolean(singleBatchId);
    if (mode === 'batches_verified') return multiBatchIds.length > 0;
    if (mode === 'client_all') return true;
    return false;
  }, [isUnauthorizedForMode, mode, selectedInvoiceIds, singleBatchId, multiBatchIds]);

  const requestPayload = useMemo(() => {
    if (mode === 'selected_ids') {
      return {
        mode,
        category: activeCategory,
        invoiceIds: selectedInvoiceIds,
      };
    }
    if (mode === 'batch_verified' || mode === 'batch_all') {
      return {
        mode,
        category: activeCategory,
        batchId: singleBatchId,
      };
    }
    if (mode === 'batches_verified') {
      return {
        mode,
        category: activeCategory,
        batchIds: multiBatchIds,
      };
    }
    return {
      mode: 'client_all' as const,
      category: clientScope,
    };
  }, [mode, activeCategory, selectedInvoiceIds, singleBatchId, multiBatchIds, clientScope]);

  // Fetch accurate server-side preview whenever selection / mode changes
  useEffect(() => {
    let cancelled = false;

    if (!canBuildPreviewPayload) {
      setPreview(null);
      setPreviewError('');
      setLoadingPreview(false);
      return;
    }

    setLoadingPreview(true);
    setPreviewError('');

    apiFetch<BulkInvoiceDeletePreviewResponse>(
      `/api/clients/${client.id}/invoices/bulk-delete/preview`,
      token,
      {
        method: 'POST',
        body: JSON.stringify(requestPayload),
      }
    )
      .then((res) => {
        if (!cancelled) {
          setPreview(res);
        }
      })
      .catch((err) => {
        if (!cancelled) {
          setPreview(null);
          setPreviewError(err instanceof Error ? err.message : 'Unable to compute deletion preview.');
        }
      })
      .finally(() => {
        if (!cancelled) {
          setLoadingPreview(false);
        }
      });

    return () => {
      cancelled = true;
    };
  }, [canBuildPreviewPayload, client.id, requestPayload, token]);

  function toggleMultiBatch(batchId: string) {
    setMultiBatchIds((prev) =>
      prev.includes(batchId) ? prev.filter((id) => id !== batchId) : [...prev, batchId]
    );
  }

  const requiredPhrase = preview?.requiredConfirmationText || 'DELETE ALL';
  const highLevelReady =
    mode !== 'client_all' ||
    (isAdmin &&
      acknowledgedHighLevel &&
      confirmationInput.trim().toUpperCase() === requiredPhrase);

  const canConfirmDelete =
    !executing &&
    !loadingPreview &&
    !isUnauthorizedForMode &&
    Boolean(preview) &&
    (preview?.affectedInvoiceCount || 0) > 0 &&
    highLevelReady;

  async function handleConfirmDelete() {
    if (!canConfirmDelete) return;
    setExecuting(true);
    setExecuteError('');

    try {
      const result = await apiFetch<BulkInvoiceDeleteResult>(
        `/api/clients/${client.id}/invoices/bulk-delete`,
        token,
        {
          method: 'POST',
          body: JSON.stringify({
            ...requestPayload,
            requestId: activeRequestIdRef.current,
            ...(mode === 'client_all'
              ? {
                  confirmationText: confirmationInput.trim(),
                  confirmClientId: client.id,
                }
              : {}),
          }),
        }
      );
      await onDeleted(result);
    } catch (err) {
      setExecuteError(err instanceof Error ? err.message : 'Bulk deletion failed.');
      // Generate fresh idempotency key if user retries after an error
      activeRequestIdRef.current = createRequestId();
    } finally {
      setExecuting(false);
    }
  }

  const categoryLabel = activeCategory === 'sales' ? 'Sales' : 'Purchase';

  return (
    <div
      className="fixed inset-0 z-50 bg-slate-900/60 flex items-center justify-center p-4 overflow-y-auto"
      role="dialog"
      aria-modal="true"
      aria-labelledby="bulk-delete-modal-title"
    >
      <div className="bg-white rounded-md border border-slate-200 shadow-xl w-full max-w-2xl my-auto overflow-hidden">
        {/* Header */}
        <div className="bg-[#0F2544] text-white px-5 py-4 flex items-center justify-between">
          <div className="flex items-center gap-2.5 min-w-0">
            <div className="h-8 w-8 rounded bg-red-600/90 flex items-center justify-center shrink-0">
              <Trash2 className="h-4 w-4 text-white" />
            </div>
            <div className="min-w-0">
              <h2 id="bulk-delete-modal-title" className="font-display text-base font-semibold truncate">
                {isSelectedMode ? 'Confirm Bulk Invoice Deletion' : 'Delete Processed Data'}
              </h2>
              <p className="text-xs text-slate-300 truncate">
                {client.name} ({client.gstin}) · {categoryLabel} Invoices
              </p>
            </div>
          </div>
          <button
            type="button"
            disabled={executing}
            onClick={onClose}
            className="text-slate-300 hover:text-white disabled:opacity-50 cursor-pointer p-1"
            aria-label="Close modal"
          >
            <X className="h-5 w-5" />
          </button>
        </div>

        {/* Body */}
        <div className="p-5 space-y-5 max-h-[75vh] overflow-y-auto">
          {/* Operation Picker (shown when opened via Delete Processed Data or Batch Controls) */}
          {!isSelectedMode && (
            <div className="space-y-2.5">
              <div className="text-xs font-semibold text-[#0F2544] uppercase tracking-wider">
                1. Choose Deletion Operation
              </div>
              <div className="grid grid-cols-1 sm:grid-cols-2 gap-2.5">
                {PROCESSED_DATA_MODES.map((opt) => {
                  const selected = mode === opt.mode;
                  const locked = Boolean(opt.adminOnly && !isAdmin);
                  return (
                    <button
                      key={opt.mode}
                      type="button"
                      disabled={executing}
                      onClick={() => setMode(opt.mode)}
                      className={`text-left rounded border p-3 transition-colors cursor-pointer ${
                        selected
                          ? opt.mode === 'client_all'
                            ? 'border-red-500 bg-red-50/70'
                            : 'border-[#EA580C] bg-orange-50/60'
                          : 'border-slate-200 bg-white hover:border-slate-300'
                      }`}
                    >
                      <div className="flex items-center justify-between gap-2">
                        <span className="text-xs font-semibold text-[#0F2544]">{opt.title}</span>
                        {opt.adminOnly && (
                          <span
                            className={`text-[10px] font-semibold px-1.5 py-0.5 rounded ${
                              locked
                                ? 'bg-slate-200 text-slate-600'
                                : 'bg-red-100 text-red-700'
                            }`}
                          >
                            Admin Only
                          </span>
                        )}
                      </div>
                      <p className="text-[11px] text-slate-600 mt-1 leading-relaxed">
                        {opt.description}
                      </p>
                    </button>
                  );
                })}
              </div>
            </div>
          )}

          {/* Target Selection Controls */}
          {!isSelectedMode && (mode === 'batch_verified' || mode === 'batch_all') && (
            <div className="space-y-1.5">
              <label className="block text-xs font-semibold text-[#0F2544]">
                2. Select {categoryLabel} PDF Batch
              </label>
              {invoiceBatches.length === 0 ? (
                <div className="rounded border border-slate-200 bg-slate-50 p-3 text-xs text-slate-600">
                  No uploaded {categoryLabel.toLowerCase()} batches available for this client.
                </div>
              ) : (
                <select
                  value={singleBatchId}
                  onChange={(e) => setSingleBatchId(e.target.value)}
                  disabled={executing}
                  className="w-full rounded border border-slate-300 bg-white px-3 py-2 text-xs text-slate-900 focus:border-[#0F2544] focus:outline-none"
                >
                  {invoiceBatches.map((b) => (
                    <option key={b.id} value={b.id}>
                      {b.originalFilename} — {b.returnPeriod} ({b.financialYear}) · {b.invoiceCount}{' '}
                      invoice(s)
                    </option>
                  ))}
                </select>
              )}
            </div>
          )}

          {!isSelectedMode && mode === 'batches_verified' && (
            <div className="space-y-2">
              <div className="flex items-center justify-between">
                <span className="text-xs font-semibold text-[#0F2544]">
                  2. Select {categoryLabel} Batches ({multiBatchIds.length} of{' '}
                  {invoiceBatches.length} selected)
                </span>
                {invoiceBatches.length > 0 && (
                  <div className="flex items-center gap-3 text-xs">
                    <button
                      type="button"
                      disabled={executing}
                      onClick={() => setMultiBatchIds(invoiceBatches.map((b) => b.id))}
                      className="text-[#0F2544] font-medium hover:underline cursor-pointer"
                    >
                      Select All
                    </button>
                    <button
                      type="button"
                      disabled={executing}
                      onClick={() => setMultiBatchIds([])}
                      className="text-slate-500 hover:text-slate-800 cursor-pointer"
                    >
                      Clear
                    </button>
                  </div>
                )}
              </div>

              {invoiceBatches.length === 0 ? (
                <div className="rounded border border-slate-200 bg-slate-50 p-3 text-xs text-slate-600">
                  No uploaded {categoryLabel.toLowerCase()} batches available for this client.
                </div>
              ) : (
                <div className="max-h-44 overflow-y-auto rounded border border-slate-200 divide-y divide-slate-100">
                  {invoiceBatches.map((b) => {
                    const checked = multiBatchIds.includes(b.id);
                    return (
                      <label
                        key={b.id}
                        className={`flex items-center justify-between gap-3 px-3 py-2 text-xs cursor-pointer hover:bg-slate-50 ${
                          checked ? 'bg-orange-50/40' : ''
                        }`}
                      >
                        <div className="flex items-center gap-2.5 min-w-0">
                          <input
                            type="checkbox"
                            checked={checked}
                            disabled={executing}
                            onChange={() => toggleMultiBatch(b.id)}
                            className="rounded border-slate-300 text-[#EA580C] focus:ring-[#EA580C]"
                          />
                          <div className="min-w-0">
                            <div className="font-medium text-slate-900 truncate">
                              {b.originalFilename}
                            </div>
                            <div className="text-[11px] font-mono text-slate-500">
                              {b.returnPeriod} ({b.financialYear})
                            </div>
                          </div>
                        </div>
                        <span className="font-mono text-slate-600 tabular-nums shrink-0">
                          {b.invoiceCount} inv
                        </span>
                      </label>
                    );
                  })}
                </div>
              )}
            </div>
          )}

          {!isSelectedMode && mode === 'client_all' && (
            <div className="space-y-3">
              {!isAdmin ? (
                <div className="rounded border border-red-200 bg-red-50 px-4 py-3 flex items-start gap-2.5 text-xs text-red-800">
                  <ShieldAlert className="h-4 w-4 shrink-0 mt-0.5 text-red-600" />
                  <div>
                    <div className="font-semibold">Administrator Access Required</div>
                    <p className="mt-0.5">
                      Deleting all invoice records for a client is restricted to Super Admin
                      accounts. You can still delete individual invoices, selected rows, or
                      batch-level records.
                    </p>
                  </div>
                </div>
              ) : (
                <div className="space-y-1.5">
                  <label className="block text-xs font-semibold text-[#0F2544]">
                    2. Client Invoice Scope
                  </label>
                  <div className="grid grid-cols-1 sm:grid-cols-2 gap-2">
                    <button
                      type="button"
                      disabled={executing}
                      onClick={() => setClientScope('all')}
                      className={`rounded border px-3 py-2 text-left text-xs cursor-pointer ${
                        clientScope === 'all'
                          ? 'border-red-500 bg-red-50 text-red-900 font-semibold'
                          : 'border-slate-200 text-slate-700 hover:bg-slate-50'
                      }`}
                    >
                      All Client Invoices (Sales + Purchase)
                    </button>
                    <button
                      type="button"
                      disabled={executing}
                      onClick={() => setClientScope(activeCategory)}
                      className={`rounded border px-3 py-2 text-left text-xs cursor-pointer ${
                        clientScope === activeCategory
                          ? 'border-red-500 bg-red-50 text-red-900 font-semibold'
                          : 'border-slate-200 text-slate-700 hover:bg-slate-50'
                      }`}
                    >
                      All {categoryLabel} Invoices Only
                    </button>
                  </div>
                </div>
              )}
            </div>
          )}

          {/* Impact Preview Card */}
          {!isUnauthorizedForMode && (
            <div className="rounded border border-slate-200 bg-slate-50 p-4 space-y-3">
              <div className="flex items-center justify-between">
                <span className="text-xs font-semibold text-[#0F2544] flex items-center gap-1.5">
                  <Layers className="h-3.5 w-3.5 text-[#EA580C]" />
                  Deletion Impact Preview
                </span>
                {loadingPreview && (
                  <span className="inline-flex items-center gap-1.5 text-xs text-slate-500">
                    <Loader2 className="h-3.5 w-3.5 animate-spin" /> Calculating...
                  </span>
                )}
              </div>

              {previewError && (
                <div className="rounded border border-red-200 bg-red-50 px-3 py-2 text-xs text-red-800">
                  {previewError}
                </div>
              )}

              {!loadingPreview && !previewError && !canBuildPreviewPayload && (
                <div className="text-xs text-slate-500">
                  Select a batch above to preview affected invoices and batches.
                </div>
              )}

              {!loadingPreview && preview && (
                <>
                  <div className="grid grid-cols-2 sm:grid-cols-4 gap-2.5 tabular-nums">
                    <div className="rounded border border-slate-200 bg-white p-2.5">
                      <div className="text-[11px] text-slate-500">Affected Invoices</div>
                      <div className="text-lg font-display font-bold text-red-700">
                        {preview.affectedInvoiceCount}
                      </div>
                    </div>
                    <div className="rounded border border-slate-200 bg-white p-2.5">
                      <div className="text-[11px] text-slate-500">Affected Batches</div>
                      <div className="text-lg font-display font-bold text-[#0F2544]">
                        {preview.affectedBatchCount}
                      </div>
                    </div>
                    <div className="rounded border border-slate-200 bg-white p-2.5">
                      <div className="text-[11px] text-slate-500">Verified</div>
                      <div className="text-lg font-display font-bold text-emerald-700">
                        {preview.statusBreakdown.Verified}
                      </div>
                    </div>
                    <div className="rounded border border-slate-200 bg-white p-2.5">
                      <div className="text-[11px] text-slate-500">Review / Hold / Err</div>
                      <div className="text-lg font-display font-bold text-amber-700">
                        {preview.statusBreakdown['Needs Review'] +
                          preview.statusBreakdown['On Hold'] +
                          preview.statusBreakdown.Error}
                      </div>
                    </div>
                  </div>

                  {preview.affectedInvoiceCount === 0 ? (
                    <div className="rounded border border-slate-200 bg-white px-3 py-2.5 text-xs text-slate-600">
                      No matching invoices found for this operation. Nothing will be deleted.
                    </div>
                  ) : (
                    <>
                      {/* Detailed status breakdown */}
                      <div className="flex flex-wrap items-center gap-3 text-[11px] text-slate-600 tabular-nums">
                        <span>
                          Verified: <strong className="text-emerald-700">{preview.statusBreakdown.Verified}</strong>
                        </span>
                        <span>
                          Needs Review:{' '}
                          <strong className="text-amber-700">
                            {preview.statusBreakdown['Needs Review']}
                          </strong>
                        </span>
                        <span>
                          On Hold:{' '}
                          <strong className="text-slate-900">
                            {preview.statusBreakdown['On Hold']}
                          </strong>
                        </span>
                        <span>
                          Error:{' '}
                          <strong className="text-red-700">{preview.statusBreakdown.Error}</strong>
                        </span>
                      </div>

                      {/* Affected batches list */}
                      {preview.affectedBatches.length > 0 && (
                        <div className="rounded border border-slate-200 bg-white overflow-hidden">
                          <div className="px-3 py-1.5 bg-slate-100 border-b border-slate-200 text-[11px] font-semibold text-slate-700">
                            Affected PDF Batches (PDFs &amp; Metadata Preserved)
                          </div>
                          <div className="max-h-32 overflow-y-auto divide-y divide-slate-100">
                            {preview.affectedBatches.map((b) => (
                              <div
                                key={b.id}
                                className="px-3 py-1.5 flex items-center justify-between gap-2 text-xs"
                              >
                                <span className="truncate text-slate-800 font-medium">
                                  {b.originalFilename}{' '}
                                  <span className="font-mono text-[11px] text-slate-500">
                                    ({b.returnPeriod})
                                  </span>
                                </span>
                                <span className="font-mono text-[11px] tabular-nums shrink-0 text-slate-600">
                                  <span className="text-red-700 font-semibold">
                                    -{b.affectedCount}
                                  </span>{' '}
                                  · {b.remainingCount} left
                                </span>
                              </div>
                            ))}
                          </div>
                        </div>
                      )}
                    </>
                  )}
                </>
              )}
            </div>
          )}

          {/* Dependency Warnings (Historical Exports & IMS Reconciliations) */}
          {preview && preview.dependencyWarnings.length > 0 && (
            <div className="rounded border border-amber-300 bg-amber-50 p-3.5 space-y-2">
              <div className="flex items-center gap-2 text-xs font-semibold text-amber-900">
                <FileWarning className="h-4 w-4 text-amber-700 shrink-0" />
                Historical Export / Reconciliation Dependency Notice
              </div>
              <ul className="space-y-1.5 text-xs text-amber-900">
                {preview.dependencyWarnings.map((w) => (
                  <li key={w.type} className="leading-relaxed">
                    <div>{w.message}</div>
                    {w.references.length > 0 && (
                      <div className="font-mono text-[11px] text-amber-800 mt-0.5 truncate">
                        References: {w.references.join(', ')}
                      </div>
                    )}
                  </li>
                ))}
              </ul>
            </div>
          )}

          {/* Safeguards Guarantee Box */}
          {!isUnauthorizedForMode && (
            <div className="rounded border border-emerald-200 bg-emerald-50/70 px-3.5 py-2.5 flex items-start gap-2.5 text-xs text-emerald-900">
              <ShieldCheck className="h-4 w-4 text-emerald-700 shrink-0 mt-0.5" />
              <div className="leading-relaxed">
                <strong className="font-semibold">Protected Data:</strong> Original uploaded PDFs,
                batch metadata, historical BUSY Excel exports
                {preview ? ` (${preview.preservedResources.busyExportsPreserved})` : ''}, GSTR-1
                exports
                {preview ? ` (${preview.preservedResources.gstr1ExportsPreserved})` : ''}, IMS
                reconciliation runs
                {preview ? ` (${preview.preservedResources.imsReconciliationsPreserved})` : ''}, and
                other clients&apos; records will never be deleted.
              </div>
            </div>
          )}

          {/* Explicit High-Level Confirmation for Client-Wide Deletion */}
          {mode === 'client_all' && isAdmin && preview && preview.affectedInvoiceCount > 0 && (
            <div className="rounded border-2 border-red-300 bg-red-50/70 p-4 space-y-3">
              <div className="flex items-start gap-2 text-xs text-red-900">
                <AlertTriangle className="h-4 w-4 text-red-600 shrink-0 mt-0.5" />
                <div>
                  <div className="font-semibold">High-Level Confirmation Required</div>
                  <p className="mt-0.5 leading-relaxed">
                    You are about to permanently remove{' '}
                    <strong>{preview.affectedInvoiceCount} invoice record(s)</strong> for client{' '}
                    <strong>{client.name}</strong>. This action cannot be undone.
                  </p>
                </div>
              </div>

              <label className="flex items-start gap-2 text-xs text-red-900 cursor-pointer">
                <input
                  type="checkbox"
                  checked={acknowledgedHighLevel}
                  disabled={executing}
                  onChange={(e) => setAcknowledgedHighLevel(e.target.checked)}
                  className="mt-0.5 rounded border-red-300 text-red-600 focus:ring-red-600"
                />
                <span>
                  I understand this deletes all targeted invoice records for{' '}
                  <strong>{client.name}</strong> while preserving PDFs, batch metadata, and
                  historical exports.
                </span>
              </label>

              <div>
                <label className="block text-xs font-medium text-red-900 mb-1">
                  Type <span className="font-mono font-bold">{requiredPhrase}</span> to enable
                  deletion:
                </label>
                <input
                  type="text"
                  value={confirmationInput}
                  disabled={executing}
                  onChange={(e) => setConfirmationInput(e.target.value)}
                  placeholder={requiredPhrase}
                  autoComplete="off"
                  className="w-full rounded border border-red-300 bg-white px-3 py-1.5 text-xs font-mono text-slate-900 focus:border-red-600 focus:outline-none"
                />
              </div>
            </div>
          )}

          {/* Execution Error */}
          {executeError && (
            <div className="rounded border border-red-200 bg-red-50 px-3.5 py-2.5 text-xs text-red-800 flex items-center gap-2">
              <Database className="h-4 w-4 shrink-0 text-red-600" />
              <span>{executeError}</span>
            </div>
          )}
        </div>

        {/* Footer */}
        <div className="px-5 py-3.5 bg-slate-50 border-t border-slate-200 flex items-center justify-between gap-3">
          <button
            type="button"
            disabled={executing}
            onClick={onClose}
            className="rounded border border-slate-300 bg-white hover:bg-slate-50 disabled:opacity-50 px-4 py-2 text-xs font-medium text-slate-700 cursor-pointer"
          >
            Cancel
          </button>

          <button
            type="button"
            disabled={!canConfirmDelete}
            onClick={handleConfirmDelete}
            className="inline-flex items-center gap-2 rounded bg-red-600 hover:bg-red-700 disabled:opacity-45 disabled:cursor-not-allowed text-white px-4 py-2 text-xs font-semibold cursor-pointer"
          >
            {executing ? (
              <>
                <Loader2 className="h-3.5 w-3.5 animate-spin" />
                Deleting Invoices...
              </>
            ) : (
              <>
                <CheckCircle2 className="h-3.5 w-3.5" />
                {preview && preview.affectedInvoiceCount > 0
                  ? `Permanently Delete ${preview.affectedInvoiceCount} Invoice${
                      preview.affectedInvoiceCount === 1 ? '' : 's'
                    }`
                  : 'No Matching Invoices'}
              </>
            )}
          </button>
        </div>
      </div>
    </div>
  );
}
