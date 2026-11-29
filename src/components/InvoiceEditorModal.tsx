import { useEffect, useMemo, useState } from 'react';
import { AlertCircle, AlertTriangle, CheckCircle2, Eye, Plus, Trash2, X } from 'lucide-react';
import { apiFetch, apiFetchBlob } from '../lib/api.ts';
import { recalculateAndValidateInvoice } from '../shared/gstValidator.ts';
import type { ExtractedInvoice, InvoiceDocType, InvoiceLineItem, TaxTreatment } from '../shared/types.ts';
import { ReviewStatusBadge } from './StatusBadge.tsx';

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
  const [saving, setSaving] = useState(false);
  const [error, setError] = useState('');
  const [showPdf, setShowPdf] = useState(false);
  const [pdfBlobUrl, setPdfBlobUrl] = useState<string | null>(null);
  const [pdfLoading, setPdfLoading] = useState(false);

  // Live deterministic calculation & validation preview
  const livePreview = useMemo(() => {
    return recalculateAndValidateInvoice(draft);
  }, [draft]);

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
    setError('');
    if (markVerified && livePreview.validationIssues.some((i) => i.severity === 'error')) {
      setError('Resolve all critical errors before marking this invoice as Verified.');
      return;
    }

    setSaving(true);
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
      setSaving(false);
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
            <div>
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
                  Printed Payable Total
                </label>
                <input
                  type="text"
                  value={draft.aiInvoiceTotal}
                  onChange={(e) => setDraft({ ...draft, aiInvoiceTotal: e.target.value })}
                  className="w-full rounded border border-slate-300 px-2.5 py-1.5 text-xs font-mono text-right"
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
              onClick={onClose}
              className="rounded border border-slate-300 bg-white px-3.5 py-2 text-xs font-medium text-slate-700 hover:bg-slate-50 cursor-pointer"
            >
              Cancel
            </button>
            <button
              type="button"
              disabled={saving}
              onClick={() => handleSave(false)}
              className="rounded border border-[#0F2544] bg-white px-3.5 py-2 text-xs font-medium text-[#0F2544] hover:bg-slate-100 disabled:opacity-60 cursor-pointer"
            >
              {saving ? 'Saving...' : 'Save Draft'}
            </button>
            <button
              type="button"
              disabled={saving}
              onClick={() => handleSave(true)}
              className="rounded bg-[#EA580C] hover:bg-[#C2410C] px-4 py-2 text-xs font-medium text-white disabled:opacity-60 cursor-pointer"
            >
              {saving ? 'Verifying...' : 'Save & Mark Verified'}
            </button>
          </div>
        </div>
      </div>
    </div>
  );
}
