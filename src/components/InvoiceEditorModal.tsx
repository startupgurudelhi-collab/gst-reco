import { useEffect, useMemo, useRef, useState } from 'react';
import {
  AlertCircle,
  AlertTriangle,
  CheckCircle2,
  Eye,
  History,
  Loader2,
  PauseCircle,
  PencilLine,
  Plus,
  ShieldCheck,
  Trash2,
  X,
} from 'lucide-react';
import { apiFetch, apiFetchBlob } from '../lib/api.ts';
import {
  hasTaxDiscrepancyIssue,
  recalculateAndValidateInvoice,
} from '../shared/gstValidator.ts';
import { GST_STATE_CODE_MAP } from '../shared/gstr1Rules.ts';
import type {
  ExtractedInvoice,
  Gstr1SupplyType,
  InvoiceDocType,
  InvoiceLineItem,
  TaxDiscrepancyResolutionAction,
  TaxTreatment,
} from '../shared/types.ts';
import { ReviewStatusBadge } from './StatusBadge.tsx';

const STATE_POS_OPTIONS = Object.values(GST_STATE_CODE_MAP);

type SavingActionState =
  | null
  | 'draft'
  | 'verify'
  | 'accept_computed_tax'
  | 'correct_invoice_values'
  | 'keep_on_hold';

interface InvoiceEditorModalProps {
  token: string;
  invoice: ExtractedInvoice;
  onClose: () => void;
  onSaved: (updated: ExtractedInvoice) => void;
}

export function InvoiceEditorModal({
  token,
  invoice,
  onClose,
  onSaved,
}: InvoiceEditorModalProps) {
  const [draft, setDraft] = useState<ExtractedInvoice>(() => structuredClone(invoice));
  const [savingAction, setSavingAction] = useState<SavingActionState>(null);
  const [error, setError] = useState('');
  const [showPdf, setShowPdf] = useState(false);
  const [pdfBlobUrl, setPdfBlobUrl] = useState<string | null>(null);
  const [pdfLoading, setPdfLoading] = useState(false);

  // Tax discrepancy resolution reviewer inputs
  const [activeResolutionMode, setActiveResolutionMode] =
    useState<TaxDiscrepancyResolutionAction | null>(null);
  const [acceptReason, setAcceptReason] = useState(
    invoice.taxDiscrepancyResolution?.action === 'accept_computed_tax'
      ? invoice.taxDiscrepancyResolution.reason
      : ''
  );
  const [holdReason, setHoldReason] = useState(
    invoice.taxDiscrepancyResolution?.action === 'keep_on_hold'
      ? invoice.taxDiscrepancyResolution.reason
      : ''
  );
  const [correctionReason, setCorrectionReason] = useState('');
  const itemsSectionRef = useRef<HTMLDivElement | null>(null);

  const isBusy = savingAction !== null;

  // Live deterministic calculation & validation preview
  const livePreview = useMemo(() => {
    return recalculateAndValidateInvoice(draft);
  }, [draft]);

  const showDiscrepancyPanel = useMemo(() => {
    return (
      hasTaxDiscrepancyIssue(livePreview.validationIssues) ||
      Boolean(invoice.taxDiscrepancyResolution) ||
      Boolean(draft.taxDiscrepancyResolution) ||
      (invoice.resolutionHistory && invoice.resolutionHistory.length > 0)
    );
  }, [livePreview.validationIssues, invoice.taxDiscrepancyResolution, draft.taxDiscrepancyResolution, invoice.resolutionHistory]);

  const originalPrinted = draft.originalExtractedSnapshot || {
    aiTaxableTotal: draft.aiTaxableTotal,
    aiCgstTotal: draft.aiCgstTotal,
    aiSgstTotal: draft.aiSgstTotal,
    aiIgstTotal: draft.aiIgstTotal,
    aiCessTotal: draft.aiCessTotal,
    aiInvoiceTotal: draft.aiInvoiceTotal,
  };

  useEffect(() => {
    return () => {
      if (pdfBlobUrl) URL.revokeObjectURL(pdfBlobUrl);
    };
  }, [pdfBlobUrl]);

  async function togglePdfPreview() {
    if (showPdf) {
      setShowPdf(false);
      return;
    }
    setShowPdf(true);
    if (pdfBlobUrl) return;
    setPdfLoading(true);
    try {
      const blob = await apiFetchBlob(
        `/api/clients/${invoice.clientId}/batches/${invoice.batchId}/pdf`,
        token
      );
      setPdfBlobUrl(URL.createObjectURL(blob));
    } catch (err) {
      setError(err instanceof Error ? err.message : 'Unable to load source PDF.');
    } finally {
      setPdfLoading(false);
    }
  }

  function updateItem(idx: number, patch: Partial<InvoiceLineItem>) {
    setDraft((prev) => {
      const nextItems = prev.items.map((it, i) => (i === idx ? { ...it, ...patch } : it));
      return { ...prev, items: nextItems };
    });
  }

  function addItem() {
    setDraft((prev) => ({
      ...prev,
      items: [
        ...prev.items,
        {
          id: `new-${Date.now()}`,
          slNo: prev.items.length + 1,
          description: '',
          hsnCode: '',
          quantity: '1',
          units: 'NOS',
          rate: '0.00',
          discount: '0.00',
          taxableValue: '0.00',
          gstRate: '18',
          cgstRate: prev.taxTreatment === 'intra' ? '9' : '0',
          cgstAmount: '0.00',
          sgstRate: prev.taxTreatment === 'intra' ? '9' : '0',
          sgstAmount: '0.00',
          igstRate: prev.taxTreatment === 'inter' ? '18' : '0',
          igstAmount: '0.00',
          cessAmount: '0.00',
          lineTotal: '0.00',
        },
      ],
    }));
  }

  function removeItem(idx: number) {
    setDraft((prev) => ({
      ...prev,
      items: prev.items.filter((_, i) => i !== idx),
    }));
  }

  async function handleSave(markVerified: boolean) {
    if (isBusy) return;
    setError('');
    if (markVerified && livePreview.reviewStatus === 'On Hold') {
      setError('This invoice is currently On Hold. Resolve the discrepancy before marking it Verified.');
      return;
    }
    if (markVerified && livePreview.validationIssues.some((i) => i.severity === 'error')) {
      setError('Resolve all critical errors before marking this invoice as Verified.');
      return;
    }

    setSavingAction(markVerified ? 'verify' : 'draft');
    try {
      const payload = {
        ...draft,
        humanVerified: markVerified,
      };
      const res = await apiFetch<{ invoice: ExtractedInvoice }>(
        `/api/clients/${invoice.clientId}/invoices/${invoice.id}`,
        token,
        {
          method: 'PATCH',
          body: JSON.stringify(payload),
        }
      );
      onSaved(res.invoice);
    } catch (err) {
      setError(err instanceof Error ? err.message : 'Failed to save invoice changes.');
    } finally {
      setSavingAction(null);
    }
  }

  async function handleResolveTax(
    action: TaxDiscrepancyResolutionAction,
    markVerified: boolean
  ) {
    if (isBusy) return;
    setError('');

    if (action === 'accept_computed_tax' && acceptReason.trim().length < 5) {
      setError(
        'Please enter a mandatory reviewer reason (at least 5 characters) before accepting computed tax.'
      );
      return;
    }

    setSavingAction(action);
    try {
      const reason =
        action === 'accept_computed_tax'
          ? acceptReason.trim()
          : action === 'keep_on_hold'
            ? holdReason.trim()
            : correctionReason.trim();

      const res = await apiFetch<{ invoice: ExtractedInvoice }>(
        `/api/clients/${invoice.clientId}/invoices/${invoice.id}/resolve-tax`,
        token,
        {
          method: 'POST',
          body: JSON.stringify({
            action,
            reason,
            markVerified,
            invoice: action === 'correct_invoice_values' ? draft : undefined,
          }),
        }
      );
      onSaved(res.invoice);
    } catch (err) {
      setError(err instanceof Error ? err.message : 'Failed to apply tax discrepancy resolution.');
    } finally {
      setSavingAction(null);
    }
  }

  return (
    <div className="fixed inset-0 z-50 bg-slate-900/60 flex items-center justify-center p-2 sm:p-4">
      <div className="w-full max-w-6xl max-h-[94vh] flex flex-col rounded border border-slate-300 bg-white shadow-xl">
        {/* Header */}
        <div className="flex items-center justify-between border-b border-slate-200 px-5 py-3.5 bg-[#0F2544] text-white shrink-0">
          <div className="flex items-center gap-3 min-w-0">
            <h3 className="font-display text-base font-semibold truncate">
              Review Invoice {draft.invoiceNumber || '(No Number)'}
            </h3>
            <span className="text-xs text-slate-300 font-mono whitespace-nowrap">
              PDF Page {draft.pageStart}
              {draft.pageEnd !== draft.pageStart ? `–${draft.pageEnd}` : ''}
            </span>
          </div>
          <div className="flex items-center gap-3 shrink-0">
            <button
              type="button"
              onClick={togglePdfPreview}
              className="inline-flex items-center gap-1.5 rounded border border-white/30 px-3 py-1.5 text-xs font-medium text-white hover:bg-white/10 cursor-pointer whitespace-nowrap"
            >
              <Eye className="h-3.5 w-3.5" />
              {showPdf ? 'Hide Source PDF' : `View PDF (Pg ${draft.pageStart})`}
            </button>
            <button
              type="button"
              onClick={onClose}
              className="text-slate-300 hover:text-white cursor-pointer"
            >
              <X className="h-5 w-5" />
            </button>
          </div>
        </div>

        {/* Body */}
        <div className={`flex-1 overflow-y-auto grid ${showPdf ? 'grid-cols-1 lg:grid-cols-12' : 'grid-cols-1'}`}>
          {showPdf && (
            <div className="lg:col-span-5 border-b lg:border-b-0 lg:border-r border-slate-200 bg-slate-100 min-h-[380px] flex flex-col">
              <div className="px-3 py-2 text-xs font-medium text-slate-600 border-b border-slate-200 bg-white">
                Source PDF Reference — Pages {draft.pageStart} to {draft.pageEnd}
              </div>
              {pdfLoading ? (
                <div className="flex-1 flex items-center justify-center text-sm text-slate-500 p-8">
                  Loading source PDF...
                </div>
              ) : pdfBlobUrl ? (
                <iframe
                  src={`${pdfBlobUrl}#page=${draft.pageStart}`}
                  title="Source Invoice PDF"
                  className="w-full flex-1 min-h-[460px]"
                />
              ) : null}
            </div>
          )}

          <div className={`${showPdf ? 'lg:col-span-7' : ''} p-5 space-y-5 overflow-y-auto`}>
            {error && (
              <div className="rounded border border-red-200 bg-red-50 px-3.5 py-2.5 text-xs text-red-800">
                {error}
              </div>
            )}

            {/* Status & Validation Banner */}
            <div className="rounded border border-slate-200 bg-slate-50 p-3.5 space-y-2">
              <div className="flex flex-wrap items-center justify-between gap-2">
                <div className="flex items-center gap-2">
                  <span className="text-xs font-semibold text-slate-700">Validation Status:</span>
                  <ReviewStatusBadge status={livePreview.reviewStatus} />
                </div>
                <div className="text-xs font-mono text-slate-600 tabular-nums">
                  Computed Total: ₹{livePreview.computedInvoiceTotal} · Printed Payable: ₹
                  {livePreview.aiInvoiceTotal}
                </div>
              </div>

              {livePreview.validationIssues.length === 0 ? (
                <div className="flex items-center gap-2 text-xs text-emerald-700">
                  <CheckCircle2 className="h-4 w-4 shrink-0" />
                  All GST math, GSTIN formats, and mandatory fields passed deterministic checks.
                </div>
              ) : (
                <ul className="space-y-1 pt-1">
                  {livePreview.validationIssues.map((issue, idx) => (
                    <li
                      key={idx}
                      className={`flex items-start gap-2 text-xs ${
                        issue.severity === 'error' ? 'text-red-700' : 'text-amber-800'
                      }`}
                    >
                      {issue.severity === 'error' ? (
                        <AlertCircle className="h-3.5 w-3.5 mt-0.5 shrink-0" />
                      ) : (
                        <AlertTriangle className="h-3.5 w-3.5 mt-0.5 shrink-0" />
                      )}
                      <span>{issue.message}</span>
                    </li>
                  ))}
                </ul>
              )}
            </div>

            {/* Reviewer-Controlled Tax Discrepancy Resolution Panel (All 3 Options) */}
            {showDiscrepancyPanel && (
              <div className="rounded border border-amber-300 bg-amber-50/60 p-4 space-y-3.5">
                <div className="flex flex-wrap items-center justify-between gap-2">
                  <div>
                    <h4 className="text-xs font-semibold uppercase tracking-wide text-[#0F2544]">
                      Tax Discrepancy Resolution (Reviewer Controlled)
                    </h4>
                    <p className="text-xs text-slate-600 mt-0.5">
                      Original PDF-extracted values are preserved immutably. Choose an explicit resolution below; computed tax is never auto-accepted.
                    </p>
                  </div>
                  {draft.taxDiscrepancyResolution && (
                    <span className="rounded border border-slate-300 bg-white px-2 py-0.5 text-[11px] font-medium text-[#0F2544]">
                      Current Resolution:{' '}
                      {draft.taxDiscrepancyResolution.action === 'accept_computed_tax'
                        ? 'Accepted Computed Tax'
                        : draft.taxDiscrepancyResolution.action === 'correct_invoice_values'
                          ? 'Corrected Invoice Values'
                          : 'Kept On Hold'}
                    </span>
                  )}
                </div>

                {/* Printed vs Computed Side-by-Side Comparison */}
                <div className="grid grid-cols-1 sm:grid-cols-2 gap-3 text-xs">
                  <div className="rounded border border-slate-200 bg-white p-3 space-y-1">
                    <div className="font-semibold text-slate-700">
                      Original PDF-Extracted (Printed) Values
                    </div>
                    <div className="grid grid-cols-2 gap-x-3 gap-y-0.5 font-mono tabular-nums text-slate-600">
                      <span>Taxable:</span>
                      <span className="text-right">₹{originalPrinted.aiTaxableTotal}</span>
                      <span>CGST:</span>
                      <span className="text-right">₹{originalPrinted.aiCgstTotal}</span>
                      <span>SGST:</span>
                      <span className="text-right">₹{originalPrinted.aiSgstTotal}</span>
                      <span>IGST:</span>
                      <span className="text-right">₹{originalPrinted.aiIgstTotal}</span>
                      <span className="font-semibold text-slate-800">Printed Payable:</span>
                      <span className="text-right font-semibold text-slate-800">
                        ₹{originalPrinted.aiInvoiceTotal}
                      </span>
                    </div>
                  </div>
                  <div className="rounded border border-[#0F2544]/20 bg-white p-3 space-y-1">
                    <div className="font-semibold text-[#0F2544]">
                      Deterministic Computed GST Values
                    </div>
                    <div className="grid grid-cols-2 gap-x-3 gap-y-0.5 font-mono tabular-nums text-slate-700">
                      <span>Taxable:</span>
                      <span className="text-right">₹{livePreview.computedTaxableTotal}</span>
                      <span>CGST:</span>
                      <span className="text-right">₹{livePreview.computedCgstTotal}</span>
                      <span>SGST:</span>
                      <span className="text-right">₹{livePreview.computedSgstTotal}</span>
                      <span>IGST:</span>
                      <span className="text-right font-semibold text-[#0F2544]">
                        ₹{livePreview.computedIgstTotal}
                      </span>
                      <span className="font-semibold text-[#0F2544]">Computed Payable:</span>
                      <span className="text-right font-semibold text-[#EA580C]">
                        ₹{livePreview.computedInvoiceTotal}
                      </span>
                    </div>
                  </div>
                </div>

                {/* Option Selector Buttons */}
                <div className="grid grid-cols-1 sm:grid-cols-3 gap-2">
                  <button
                    type="button"
                    disabled={isBusy}
                    onClick={() => setActiveResolutionMode('accept_computed_tax')}
                    className={`flex items-center justify-center gap-1.5 rounded border px-3 py-2 text-xs font-semibold transition-colors cursor-pointer disabled:opacity-50 ${
                      activeResolutionMode === 'accept_computed_tax'
                        ? 'border-[#0F2544] bg-[#0F2544] text-white'
                        : 'border-slate-300 bg-white text-[#0F2544] hover:bg-slate-50'
                    }`}
                  >
                    <ShieldCheck className="h-3.5 w-3.5" />
                    A. Accept Computed Tax
                  </button>
                  <button
                    type="button"
                    disabled={isBusy}
                    onClick={() => {
                      setActiveResolutionMode('correct_invoice_values');
                      itemsSectionRef.current?.scrollIntoView({ behavior: 'smooth', block: 'center' });
                    }}
                    className={`flex items-center justify-center gap-1.5 rounded border px-3 py-2 text-xs font-semibold transition-colors cursor-pointer disabled:opacity-50 ${
                      activeResolutionMode === 'correct_invoice_values'
                        ? 'border-[#0F2544] bg-[#0F2544] text-white'
                        : 'border-slate-300 bg-white text-[#0F2544] hover:bg-slate-50'
                    }`}
                  >
                    <PencilLine className="h-3.5 w-3.5" />
                    B. Correct Invoice Values
                  </button>
                  <button
                    type="button"
                    disabled={isBusy}
                    onClick={() => setActiveResolutionMode('keep_on_hold')}
                    className={`flex items-center justify-center gap-1.5 rounded border px-3 py-2 text-xs font-semibold transition-colors cursor-pointer disabled:opacity-50 ${
                      activeResolutionMode === 'keep_on_hold'
                        ? 'border-slate-800 bg-slate-800 text-white'
                        : 'border-slate-300 bg-white text-slate-700 hover:bg-slate-50'
                    }`}
                  >
                    <PauseCircle className="h-3.5 w-3.5" />
                    C. Keep on Hold
                  </button>
                </div>

                {/* Option A Form: Accept Computed Tax */}
                {activeResolutionMode === 'accept_computed_tax' && (
                  <div className="rounded border border-slate-200 bg-white p-3 space-y-2.5">
                    <div className="text-xs font-semibold text-[#0F2544]">
                      Option A — Accept Computed Tax (Mandatory Reviewer Reason)
                    </div>
                    <p className="text-xs text-slate-600">
                      Original printed tax values remain preserved for audit. Approved computed GST values will be used for BUSY Purchase Excel export after verification.
                    </p>
                    <textarea
                      rows={2}
                      value={acceptReason}
                      disabled={isBusy}
                      onChange={(e) => setAcceptReason(e.target.value)}
                      placeholder="Required: Explain why computed GST is accepted (e.g., Supplier printed wrong IGST ₹456 instead of 18% ₹756; payable ₹4,956 matches computed total)."
                      className="w-full rounded border border-slate-300 px-2.5 py-1.5 text-xs focus:border-[#0F2544] focus:outline-none"
                    />
                    <div className="flex flex-wrap items-center justify-end gap-2">
                      <button
                        type="button"
                        disabled={isBusy || acceptReason.trim().length < 5}
                        onClick={() => handleResolveTax('accept_computed_tax', false)}
                        className="inline-flex items-center gap-1.5 rounded border border-[#0F2544] bg-white px-3 py-1.5 text-xs font-medium text-[#0F2544] hover:bg-slate-50 disabled:opacity-50 cursor-pointer"
                      >
                        {savingAction === 'accept_computed_tax' && (
                          <Loader2 className="h-3.5 w-3.5 animate-spin" />
                        )}
                        Save Acceptance (Needs Review)
                      </button>
                      <button
                        type="button"
                        disabled={isBusy || acceptReason.trim().length < 5}
                        onClick={() => handleResolveTax('accept_computed_tax', true)}
                        className="inline-flex items-center gap-1.5 rounded bg-[#EA580C] hover:bg-[#C2410C] px-3.5 py-1.5 text-xs font-medium text-white disabled:opacity-50 cursor-pointer"
                      >
                        {savingAction === 'accept_computed_tax' && (
                          <Loader2 className="h-3.5 w-3.5 animate-spin" />
                        )}
                        Accept Computed Tax &amp; Mark Verified
                      </button>
                    </div>
                  </div>
                )}

                {/* Option B Form: Correct Invoice Values */}
                {activeResolutionMode === 'correct_invoice_values' && (
                  <div className="rounded border border-slate-200 bg-white p-3 space-y-2.5">
                    <div className="text-xs font-semibold text-[#0F2544]">
                      Option B — Correct Invoice / Line-Item Values &amp; Recalculate GST
                    </div>
                    <p className="text-xs text-slate-600">
                      Edit invoice header or item taxable value / GST rate / tax treatment below. Deterministic GST recalculation and all validations re-run automatically while preserving original extracted values separately.
                    </p>
                    <input
                      type="text"
                      value={correctionReason}
                      disabled={isBusy}
                      onChange={(e) => setCorrectionReason(e.target.value)}
                      placeholder="Optional audit note describing the correction (e.g., Corrected taxable value / GST rate per physical bill)"
                      className="w-full rounded border border-slate-300 px-2.5 py-1.5 text-xs focus:border-[#0F2544] focus:outline-none"
                    />
                    <div className="flex flex-wrap items-center justify-end gap-2">
                      <button
                        type="button"
                        disabled={isBusy}
                        onClick={() => handleResolveTax('correct_invoice_values', false)}
                        className="inline-flex items-center gap-1.5 rounded border border-[#0F2544] bg-white px-3 py-1.5 text-xs font-medium text-[#0F2544] hover:bg-slate-50 disabled:opacity-50 cursor-pointer"
                      >
                        {savingAction === 'correct_invoice_values' && (
                          <Loader2 className="h-3.5 w-3.5 animate-spin" />
                        )}
                        Save Corrected Values
                      </button>
                      <button
                        type="button"
                        disabled={isBusy}
                        onClick={() => handleResolveTax('correct_invoice_values', true)}
                        className="inline-flex items-center gap-1.5 rounded bg-[#EA580C] hover:bg-[#C2410C] px-3.5 py-1.5 text-xs font-medium text-white disabled:opacity-50 cursor-pointer"
                      >
                        {savingAction === 'correct_invoice_values' && (
                          <Loader2 className="h-3.5 w-3.5 animate-spin" />
                        )}
                        Save Corrected &amp; Verify
                      </button>
                    </div>
                  </div>
                )}

                {/* Option C Form: Keep on Hold */}
                {activeResolutionMode === 'keep_on_hold' && (
                  <div className="rounded border border-slate-300 bg-white p-3 space-y-2.5">
                    <div className="text-xs font-semibold text-slate-800">
                      Option C — Keep on Hold (Block Verification &amp; Export)
                    </div>
                    <p className="text-xs text-slate-600">
                      Preserves the tax discrepancy unresolved, marks the invoice as On Hold, and prevents verification and BUSY Excel export until a reviewer resolves it.
                    </p>
                    <input
                      type="text"
                      value={holdReason}
                      disabled={isBusy}
                      onChange={(e) => setHoldReason(e.target.value)}
                      placeholder="Optional hold note (e.g., Awaiting revised credit/tax invoice from TRIVENI ENTERPRISES)"
                      className="w-full rounded border border-slate-300 px-2.5 py-1.5 text-xs focus:border-slate-700 focus:outline-none"
                    />
                    <div className="flex items-center justify-end">
                      <button
                        type="button"
                        disabled={isBusy}
                        onClick={() => handleResolveTax('keep_on_hold', false)}
                        className="inline-flex items-center gap-1.5 rounded bg-slate-800 hover:bg-slate-900 px-3.5 py-1.5 text-xs font-medium text-white disabled:opacity-50 cursor-pointer"
                      >
                        {savingAction === 'keep_on_hold' && (
                          <Loader2 className="h-3.5 w-3.5 animate-spin" />
                        )}
                        Confirm Keep on Hold
                      </button>
                    </div>
                  </div>
                )}

                {/* Auditable Resolution History */}
                {draft.resolutionHistory && draft.resolutionHistory.length > 0 && (
                  <div className="border-t border-amber-200 pt-2.5 space-y-1.5">
                    <div className="flex items-center gap-1.5 text-[11px] font-semibold uppercase tracking-wide text-slate-700">
                      <History className="h-3.5 w-3.5" />
                      Resolution Audit History ({draft.resolutionHistory.length})
                    </div>
                    <ul className="space-y-1">
                      {draft.resolutionHistory.map((entry, i) => (
                        <li
                          key={`${entry.resolvedAt}-${i}`}
                          className="rounded border border-slate-200 bg-white px-2.5 py-1.5 text-[11px] text-slate-700"
                        >
                          <div className="flex flex-wrap items-center justify-between gap-2">
                            <span className="font-semibold text-[#0F2544]">
                              {entry.action === 'accept_computed_tax'
                                ? 'Accept Computed Tax'
                                : entry.action === 'correct_invoice_values'
                                  ? 'Correct Invoice Values'
                                  : 'Keep on Hold'}
                            </span>
                            <span className="font-mono text-slate-500">
                              {entry.resolvedByName || entry.resolvedBy} ·{' '}
                              {new Date(entry.resolvedAt).toLocaleString()}
                            </span>
                          </div>
                          <div className="text-slate-600 mt-0.5">Reason: {entry.reason}</div>
                          <div className="font-mono text-[10px] text-slate-500 mt-0.5 tabular-nums">
                            Printed IGST ₹{entry.printedTotals.igst} / Total ₹{entry.printedTotals.invoiceTotal} → Approved IGST ₹{entry.approvedTotals.igst} / Total ₹{entry.approvedTotals.invoiceTotal}
                          </div>
                        </li>
                      ))}
                    </ul>
                  </div>
                )}
              </div>
            )}

            {/* Invoice Header Fields */}
            <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-4 gap-3">
              <div>
                <label className="block text-xs font-medium text-slate-600 mb-1">Doc Type</label>
                <select
                  value={draft.docType}
                  onChange={(e) => setDraft({ ...draft, docType: e.target.value as InvoiceDocType })}
                  className="w-full rounded border border-slate-300 bg-white px-2.5 py-1.5 text-sm"
                >
                  <option value="Invoice">Invoice</option>
                  <option value="Credit Note">Credit Note</option>
                  <option value="Debit Note">Debit Note</option>
                </select>
              </div>
              <div>
                <label className="block text-xs font-medium text-slate-600 mb-1">Invoice No</label>
                <input
                  type="text"
                  value={draft.invoiceNumber}
                  onChange={(e) => setDraft({ ...draft, invoiceNumber: e.target.value })}
                  className="w-full rounded border border-slate-300 px-2.5 py-1.5 text-sm font-mono"
                />
              </div>
              <div>
                <label className="block text-xs font-medium text-slate-600 mb-1">
                  Date (YYYY-MM-DD)
                </label>
                <input
                  type="text"
                  value={draft.invoiceDate}
                  onChange={(e) => setDraft({ ...draft, invoiceDate: e.target.value })}
                  placeholder="2026-05-11"
                  className="w-full rounded border border-slate-300 px-2.5 py-1.5 text-sm font-mono"
                />
              </div>
              <div>
                <label className="block text-xs font-medium text-slate-600 mb-1">
                  Tax Treatment
                </label>
                <select
                  value={draft.taxTreatment}
                  onChange={(e) =>
                    setDraft({ ...draft, taxTreatment: e.target.value as TaxTreatment })
                  }
                  className="w-full rounded border border-slate-300 bg-white px-2.5 py-1.5 text-sm"
                >
                  <option value="intra">Intra-State (CGST + SGST)</option>
                  <option value="inter">Inter-State (IGST)</option>
                  <option value="unknown">Unknown / Ambiguous</option>
                </select>
              </div>
            </div>

            {/* Party Details */}
            <div className="grid grid-cols-1 sm:grid-cols-2 gap-3">
              <div>
                <label className="block text-xs font-medium text-slate-600 mb-1">
                  Supplier Name
                </label>
                <input
                  type="text"
                  value={draft.supplierName}
                  onChange={(e) => setDraft({ ...draft, supplierName: e.target.value })}
                  className="w-full rounded border border-slate-300 px-2.5 py-1.5 text-sm"
                />
              </div>
              <div>
                <label className="block text-xs font-medium text-slate-600 mb-1">
                  Supplier GSTIN
                </label>
                <input
                  type="text"
                  maxLength={15}
                  value={draft.supplierGstin}
                  onChange={(e) =>
                    setDraft({ ...draft, supplierGstin: e.target.value.toUpperCase() })
                  }
                  className="w-full rounded border border-slate-300 px-2.5 py-1.5 text-sm font-mono uppercase"
                />
              </div>
              <div>
                <label className="block text-xs font-medium text-slate-600 mb-1">
                  Receiver (Bill-To) Name
                </label>
                <input
                  type="text"
                  value={draft.receiverName}
                  onChange={(e) => setDraft({ ...draft, receiverName: e.target.value })}
                  className="w-full rounded border border-slate-300 px-2.5 py-1.5 text-sm"
                />
              </div>
              <div>
                <label className="block text-xs font-medium text-slate-600 mb-1">
                  Receiver (Bill-To) GSTIN
                </label>
                <input
                  type="text"
                  maxLength={15}
                  value={draft.receiverGstin}
                  onChange={(e) =>
                    setDraft({ ...draft, receiverGstin: e.target.value.toUpperCase() })
                  }
                  className="w-full rounded border border-slate-300 px-2.5 py-1.5 text-sm font-mono uppercase"
                />
              </div>
              {draft.category === 'sales' && (
                <>
                  <div>
                    <label className="block text-xs font-medium text-slate-600 mb-1">
                      Place of Supply (for GSTR-1)
                    </label>
                    <input
                      type="text"
                      list="gst-pos-states-invoice"
                      value={draft.placeOfSupply}
                      onChange={(e) => setDraft({ ...draft, placeOfSupply: e.target.value })}
                      placeholder="07-Delhi"
                      className="w-full rounded border border-slate-300 px-2.5 py-1.5 text-sm"
                    />
                    <datalist id="gst-pos-states-invoice">
                      {STATE_POS_OPTIONS.map((st) => (
                        <option key={st} value={st} />
                      ))}
                    </datalist>
                  </div>
                  <div>
                    <label className="block text-xs font-medium text-slate-600 mb-1">
                      GSTR-1 Supply Type (Registered B2B)
                    </label>
                    <select
                      value={draft.gstr1SupplyType || 'Regular'}
                      onChange={(e) =>
                        setDraft({
                          ...draft,
                          gstr1SupplyType: e.target.value as Gstr1SupplyType,
                        })
                      }
                      className="w-full rounded border border-slate-300 bg-white px-2.5 py-1.5 text-sm"
                    >
                      <option value="Regular">Regular B2B</option>
                      <option value="SEZ with payment">SEZ supplies with payment</option>
                      <option value="SEZ without payment">SEZ supplies without payment</option>
                      <option value="Deemed Export">Deemed Export</option>
                    </select>
                  </div>
                  <div>
                    <label className="block text-xs font-medium text-slate-600 mb-1">
                      Ship-To Party Name
                    </label>
                    <input
                      type="text"
                      value={draft.shipToName}
                      onChange={(e) => setDraft({ ...draft, shipToName: e.target.value })}
                      className="w-full rounded border border-slate-300 px-2.5 py-1.5 text-sm"
                    />
                  </div>
                  <div>
                    <label className="block text-xs font-medium text-slate-600 mb-1">
                      Ship-To Party GSTIN
                    </label>
                    <input
                      type="text"
                      maxLength={15}
                      value={draft.shipToGstin}
                      onChange={(e) =>
                        setDraft({ ...draft, shipToGstin: e.target.value.toUpperCase() })
                      }
                      className="w-full rounded border border-slate-300 px-2.5 py-1.5 text-sm font-mono uppercase"
                    />
                  </div>
                </>
              )}
            </div>

            {/* Line Items Table */}
            <div ref={itemsSectionRef}>
              <div className="flex items-center justify-between mb-2">
                <h4 className="text-xs font-semibold uppercase tracking-wide text-slate-700">
                  Item / Service Lines ({draft.items.length})
                </h4>
                <button
                  type="button"
                  onClick={addItem}
                  className="inline-flex items-center gap-1 rounded border border-slate-300 px-2.5 py-1 text-xs font-medium text-slate-700 hover:bg-slate-50 cursor-pointer"
                >
                  <Plus className="h-3.5 w-3.5" /> Add Line
                </button>
              </div>

              <div className="rounded border border-slate-200 overflow-x-auto">
                <table className="w-full text-left border-collapse text-xs">
                  <thead>
                    <tr className="bg-slate-50 border-b border-slate-200 text-slate-600">
                      <th className="py-2 px-2">Description</th>
                      <th className="py-2 px-2 w-24">HSN/SAC</th>
                      <th className="py-2 px-2 w-16 text-right">Qty</th>
                      <th className="py-2 px-2 w-16">Units</th>
                      <th className="py-2 px-2 w-24 text-right">Rate</th>
                      <th className="py-2 px-2 w-24 text-right">Taxable</th>
                      <th className="py-2 px-2 w-16 text-right">GST%</th>
                      <th className="py-2 px-2 w-20 text-right">CGST</th>
                      <th className="py-2 px-2 w-20 text-right">SGST</th>
                      <th className="py-2 px-2 w-20 text-right">IGST</th>
                      <th className="py-2 px-2 w-8"></th>
                    </tr>
                  </thead>
                  <tbody className="divide-y divide-slate-100">
                    {draft.items.map((item, idx) => {
                      const calc = livePreview.items[idx] || item;
                      return (
                        <tr key={item.id}>
                          <td className="p-1.5">
                            <input
                              type="text"
                              value={item.description}
                              onChange={(e) => updateItem(idx, { description: e.target.value })}
                              className="w-full min-w-[150px] rounded border border-slate-200 px-2 py-1 text-xs"
                            />
                          </td>
                          <td className="p-1.5">
                            <input
                              type="text"
                              value={item.hsnCode}
                              onChange={(e) => updateItem(idx, { hsnCode: e.target.value })}
                              className="w-full rounded border border-slate-200 px-2 py-1 text-xs font-mono"
                            />
                          </td>
                          <td className="p-1.5">
                            <input
                              type="text"
                              value={item.quantity}
                              onChange={(e) => updateItem(idx, { quantity: e.target.value })}
                              className="w-full rounded border border-slate-200 px-2 py-1 text-xs font-mono text-right"
                            />
                          </td>
                          <td className="p-1.5">
                            <input
                              type="text"
                              value={item.units}
                              onChange={(e) => updateItem(idx, { units: e.target.value })}
                              className="w-full rounded border border-slate-200 px-2 py-1 text-xs"
                            />
                          </td>
                          <td className="p-1.5">
                            <input
                              type="text"
                              value={item.rate}
                              onChange={(e) => updateItem(idx, { rate: e.target.value })}
                              className="w-full rounded border border-slate-200 px-2 py-1 text-xs font-mono text-right"
                            />
                          </td>
                          <td className="p-1.5">
                            <input
                              type="text"
                              value={item.taxableValue}
                              onChange={(e) => updateItem(idx, { taxableValue: e.target.value })}
                              className="w-full rounded border border-slate-200 px-2 py-1 text-xs font-mono text-right"
                            />
                          </td>
                          <td className="p-1.5">
                            <input
                              type="text"
                              value={item.gstRate}
                              onChange={(e) =>
                                updateItem(idx, {
                                  gstRate: e.target.value,
                                  cgstRate: '0',
                                  sgstRate: '0',
                                  igstRate: '0',
                                })
                              }
                              className="w-full rounded border border-slate-200 px-2 py-1 text-xs font-mono text-right"
                            />
                          </td>
                          <td className="p-1.5 text-right font-mono text-slate-700 tabular-nums">
                            {calc.cgstAmount}
                          </td>
                          <td className="p-1.5 text-right font-mono text-slate-700 tabular-nums">
                            {calc.sgstAmount}
                          </td>
                          <td className="p-1.5 text-right font-mono text-slate-700 tabular-nums">
                            {calc.igstAmount}
                          </td>
                          <td className="p-1.5 text-center">
                            <button
                              type="button"
                              onClick={() => removeItem(idx)}
                              disabled={draft.items.length <= 1}
                              className="text-slate-400 hover:text-red-600 disabled:opacity-30 cursor-pointer"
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
            </div>

            {/* Adjustments & Totals */}
            <div className="grid grid-cols-2 sm:grid-cols-4 gap-3 pt-2 border-t border-slate-200">
              <div>
                <label className="block text-xs font-medium text-slate-600 mb-1">
                  Additional Charges
                </label>
                <input
                  type="text"
                  value={draft.additionalCharges}
                  onChange={(e) => setDraft({ ...draft, additionalCharges: e.target.value })}
                  className="w-full rounded border border-slate-300 px-2.5 py-1.5 text-xs font-mono text-right"
                />
              </div>
              <div>
                <label className="block text-xs font-medium text-slate-600 mb-1">
                  Invoice Discount
                </label>
                <input
                  type="text"
                  value={draft.discountTotal}
                  onChange={(e) => setDraft({ ...draft, discountTotal: e.target.value })}
                  className="w-full rounded border border-slate-300 px-2.5 py-1.5 text-xs font-mono text-right"
                />
              </div>
              <div>
                <label className="block text-xs font-medium text-slate-600 mb-1">
                  Round Off (+/-)
                </label>
                <input
                  type="text"
                  value={draft.roundOff}
                  onChange={(e) => setDraft({ ...draft, roundOff: e.target.value })}
                  className="w-full rounded border border-slate-300 px-2.5 py-1.5 text-xs font-mono text-right"
                />
              </div>
              <div>
                <label className="block text-xs font-medium text-slate-600 mb-1">
                  Original Printed Payable (Read-Only)
                </label>
                <input
                  type="text"
                  readOnly
                  value={originalPrinted.aiInvoiceTotal}
                  className="w-full rounded border border-slate-200 bg-slate-100 px-2.5 py-1.5 text-xs font-mono text-right text-slate-600 cursor-not-allowed"
                />
              </div>
            </div>

            <div className="rounded bg-[#0F2544] text-white px-4 py-3 grid grid-cols-2 sm:grid-cols-5 gap-3 text-xs">
              <div>
                <div className="text-slate-300">Taxable</div>
                <div className="font-mono font-semibold text-sm tabular-nums">
                  ₹{livePreview.computedTaxableTotal}
                </div>
              </div>
              <div>
                <div className="text-slate-300">CGST</div>
                <div className="font-mono font-semibold text-sm tabular-nums">
                  ₹{livePreview.computedCgstTotal}
                </div>
              </div>
              <div>
                <div className="text-slate-300">SGST</div>
                <div className="font-mono font-semibold text-sm tabular-nums">
                  ₹{livePreview.computedSgstTotal}
                </div>
              </div>
              <div>
                <div className="text-slate-300">IGST</div>
                <div className="font-mono font-semibold text-sm tabular-nums">
                  ₹{livePreview.computedIgstTotal}
                </div>
              </div>
              <div>
                <div className="text-slate-300">Computed Total</div>
                <div className="font-mono font-bold text-sm text-[#F97316] tabular-nums">
                  ₹{livePreview.computedInvoiceTotal}
                </div>
              </div>
            </div>
          </div>
        </div>

        {/* Footer */}
        <div className="flex flex-wrap items-center justify-between gap-3 border-t border-slate-200 px-5 py-3.5 bg-slate-50 shrink-0">
          <div className="text-xs text-slate-500">
            Changes run through the deterministic decimal GST validator on save.
          </div>
          <div className="flex items-center gap-2.5">
            <button
              type="button"
              disabled={isBusy}
              onClick={onClose}
              className="rounded border border-slate-300 bg-white px-3.5 py-2 text-xs font-medium text-slate-700 hover:bg-slate-50 disabled:opacity-50 cursor-pointer"
            >
              Cancel
            </button>
            <button
              type="button"
              disabled={isBusy}
              onClick={() => handleSave(false)}
              className="inline-flex items-center gap-1.5 rounded border border-[#0F2544] bg-white px-3.5 py-2 text-xs font-medium text-[#0F2544] hover:bg-slate-100 disabled:opacity-60 cursor-pointer"
            >
              {savingAction === 'draft' && <Loader2 className="h-3.5 w-3.5 animate-spin" />}
              {savingAction === 'draft' ? 'Saving Draft...' : 'Save Draft'}
            </button>
            <button
              type="button"
              disabled={isBusy || livePreview.reviewStatus === 'On Hold'}
              onClick={() => handleSave(true)}
              className="inline-flex items-center gap-1.5 rounded bg-[#EA580C] hover:bg-[#C2410C] px-4 py-2 text-xs font-medium text-white disabled:opacity-60 cursor-pointer"
            >
              {savingAction === 'verify' && <Loader2 className="h-3.5 w-3.5 animate-spin" />}
              {savingAction === 'verify' ? 'Verifying...' : 'Save & Mark Verified'}
            </button>
          </div>
        </div>
      </div>
    </div>
  );
}
