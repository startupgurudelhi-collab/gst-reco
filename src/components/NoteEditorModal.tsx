import { useEffect, useMemo, useState } from 'react';
import { AlertCircle, AlertTriangle, CheckCircle2, Eye, Plus, Trash2, X } from 'lucide-react';
import { apiFetch, apiFetchBlob } from '../lib/api.ts';
import { GST_STATE_CODE_MAP, recalculateAndValidateNote } from '../shared/gstr1Rules.ts';
import type {
  CdnSupplyClassification,
  CreditDebitNoteRecord,
  CreditDebitNoteType,
  InvoiceLineItem,
  TaxTreatment,
} from '../shared/types.ts';
import { ReviewStatusBadge } from './StatusBadge.tsx';

interface NoteEditorModalProps {
  token: string;
  note: CreditDebitNoteRecord;
  onClose: () => void;
  onSaved: (updated: CreditDebitNoteRecord) => void;
}

const STATE_POS_OPTIONS = Object.values(GST_STATE_CODE_MAP);

export function NoteEditorModal({ token, note, onClose, onSaved }: NoteEditorModalProps) {
  const [draft, setDraft] = useState<CreditDebitNoteRecord>(() => structuredClone(note));
  const [saving, setSaving] = useState(false);
  const [error, setError] = useState('');
  const [showPdf, setShowPdf] = useState(false);
  const [pdfBlobUrl, setPdfBlobUrl] = useState<string | null>(null);
  const [pdfLoading, setPdfLoading] = useState(false);

  const livePreview = useMemo(() => recalculateAndValidateNote(draft), [draft]);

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
        `/api/clients/${note.clientId}/batches/${note.batchId}/pdf`,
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
    setDraft((prev) => ({
      ...prev,
      items: prev.items.map((it, i) => (i === idx ? { ...it, ...patch } : it)),
    }));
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
      setError('Resolve all critical errors before marking this note as Verified.');
      return;
    }

    setSaving(true);
    try {
      const res = await apiFetch<{ note: CreditDebitNoteRecord }>(
        `/api/clients/${note.clientId}/notes/${note.id}`,
        token,
        {
          method: 'PATCH',
          body: JSON.stringify({
            ...draft,
            humanVerified: markVerified,
          }),
        }
      );
      onSaved(res.note);
    } catch (err) {
      setError(err instanceof Error ? err.message : 'Failed to save Credit/Debit Note.');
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
              Review {draft.noteType} {draft.noteNumber || '(No Number)'}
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
                  title="Source Note PDF"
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

            {/* Validation Summary */}
            <div className="rounded border border-slate-200 bg-slate-50 p-3.5 space-y-2">
              <div className="flex flex-wrap items-center justify-between gap-2">
                <div className="flex items-center gap-2">
                  <span className="text-xs font-semibold text-slate-700">Validation Status:</span>
                  <ReviewStatusBadge status={livePreview.reviewStatus} />
                </div>
                <div className="text-xs font-mono text-slate-600 tabular-nums">
                  Computed Total: ₹{livePreview.computedNoteTotal} · Printed Value: ₹
                  {livePreview.aiNoteTotal}
                </div>
              </div>
              {livePreview.validationIssues.length === 0 ? (
                <div className="flex items-center gap-2 text-xs text-emerald-700">
                  <CheckCircle2 className="h-4 w-4 shrink-0" />
                  All GST math, GSTIN formats, and mandatory note fields passed checks.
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

            {/* Note Header Fields */}
            <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-4 gap-3">
              <div>
                <label className="block text-xs font-medium text-slate-600 mb-1">Note Type</label>
                <select
                  value={draft.noteType}
                  onChange={(e) =>
                    setDraft({ ...draft, noteType: e.target.value as CreditDebitNoteType })
                  }
                  className="w-full rounded border border-slate-300 bg-white px-2.5 py-1.5 text-sm"
                >
                  <option value="Credit Note">Credit Note (C)</option>
                  <option value="Debit Note">Debit Note (D)</option>
                </select>
              </div>
              <div>
                <label className="block text-xs font-medium text-slate-600 mb-1">Note Number</label>
                <input
                  type="text"
                  value={draft.noteNumber}
                  onChange={(e) => setDraft({ ...draft, noteNumber: e.target.value })}
                  className="w-full rounded border border-slate-300 px-2.5 py-1.5 text-sm font-mono"
                />
              </div>
              <div>
                <label className="block text-xs font-medium text-slate-600 mb-1">
                  Note Date (YYYY-MM-DD)
                </label>
                <input
                  type="text"
                  value={draft.noteDate}
                  onChange={(e) => setDraft({ ...draft, noteDate: e.target.value })}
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

            {/* Original Invoice Reference & GSTR-1 Classification */}
            <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-4 gap-3">
              <div>
                <label className="block text-xs font-medium text-slate-600 mb-1">
                  Original Invoice No.
                </label>
                <input
                  type="text"
                  value={draft.originalInvoiceNumber}
                  onChange={(e) => setDraft({ ...draft, originalInvoiceNumber: e.target.value })}
                  className="w-full rounded border border-slate-300 px-2.5 py-1.5 text-sm font-mono"
                />
              </div>
              <div>
                <label className="block text-xs font-medium text-slate-600 mb-1">
                  Original Invoice Date
                </label>
                <input
                  type="text"
                  value={draft.originalInvoiceDate}
                  onChange={(e) => setDraft({ ...draft, originalInvoiceDate: e.target.value })}
                  placeholder="YYYY-MM-DD"
                  className="w-full rounded border border-slate-300 px-2.5 py-1.5 text-sm font-mono"
                />
              </div>
              <div>
                <label className="block text-xs font-medium text-slate-600 mb-1">
                  Place of Supply
                </label>
                <input
                  type="text"
                  list="gst-pos-states-note"
                  value={draft.placeOfSupply}
                  onChange={(e) => setDraft({ ...draft, placeOfSupply: e.target.value })}
                  placeholder="07-Delhi"
                  className="w-full rounded border border-slate-300 px-2.5 py-1.5 text-sm"
                />
                <datalist id="gst-pos-states-note">
                  {STATE_POS_OPTIONS.map((st) => (
                    <option key={st} value={st} />
                  ))}
                </datalist>
              </div>
              <div>
                <label className="block text-xs font-medium text-slate-600 mb-1">
                  GSTR-1 CDNR / CDNUR Type
                </label>
                <select
                  value={draft.supplyClassification}
                  onChange={(e) =>
                    setDraft({
                      ...draft,
                      supplyClassification: e.target.value as CdnSupplyClassification,
                    })
                  }
                  className="w-full rounded border border-slate-300 bg-white px-2.5 py-1.5 text-sm"
                >
                  <option value="auto">Auto (CDNR if GSTIN, else CDNUR B2CL)</option>
                  <option value="Regular">CDNR — Regular B2B</option>
                  <option value="SEZ with payment">CDNR — SEZ with payment</option>
                  <option value="SEZ without payment">CDNR — SEZ without payment</option>
                  <option value="Deemed Export">CDNR — Deemed Export</option>
                  <option value="B2CL">CDNUR — B2CL</option>
                  <option value="EXPWP">CDNUR — Export with payment (EXPWP)</option>
                  <option value="EXPWOP">CDNUR — Export without payment (EXPWOP)</option>
                </select>
              </div>
            </div>

            {/* Party Details */}
            <div className="grid grid-cols-1 sm:grid-cols-2 gap-3">
              <div>
                <label className="block text-xs font-medium text-slate-600 mb-1">
                  Recipient Name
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
                  Recipient GSTIN (blank for unregistered)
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
              <div>
                <label className="block text-xs font-medium text-slate-600 mb-1">
                  Reason for Note
                </label>
                <input
                  type="text"
                  value={draft.noteReason}
                  onChange={(e) => setDraft({ ...draft, noteReason: e.target.value })}
                  placeholder="Sales Return / Rate Difference / Deficiency in Service"
                  className="w-full rounded border border-slate-300 px-2.5 py-1.5 text-sm"
                />
              </div>
              <div className="flex items-end gap-5 pb-1.5 text-xs">
                <label className="inline-flex items-center gap-1.5 cursor-pointer">
                  <input
                    type="checkbox"
                    checked={draft.reverseCharge}
                    onChange={(e) => setDraft({ ...draft, reverseCharge: e.target.checked })}
                  />
                  Reverse Charge (RCM)
                </label>
                <label className="inline-flex items-center gap-1.5 cursor-pointer">
                  <input
                    type="checkbox"
                    checked={draft.preGst}
                    onChange={(e) => setDraft({ ...draft, preGst: e.target.checked })}
                  />
                  Pre-GST Regime
                </label>
              </div>
            </div>

            {/* Line Items */}
            <div>
              <div className="flex items-center justify-between mb-2">
                <h4 className="text-xs font-semibold uppercase tracking-wide text-slate-700">
                  Note Line Items ({draft.items.length})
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

            {/* Totals Ribbon */}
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
                <div className="text-slate-300">Computed Note Value</div>
                <div className="font-mono font-bold text-sm text-[#F97316] tabular-nums">
                  ₹{livePreview.computedNoteTotal}
                </div>
              </div>
            </div>
          </div>
        </div>

        {/* Footer */}
        <div className="flex flex-wrap items-center justify-between gap-3 border-t border-slate-200 px-5 py-3.5 bg-slate-50 shrink-0">
          <div className="text-xs text-slate-500">
            Stored separately from sales invoices; feeds GSTR-1 CDNR/CDNUR, HSN, and Docs.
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
