import { useCallback, useEffect, useRef, useState, type FormEvent } from 'react';
import {
  AlertCircle,
  AlertTriangle,
  CheckCircle2,
  Download,
  FileSpreadsheet,
  GitCompare,
  Power,
  RotateCcw,
  ShieldCheck,
  SlidersHorizontal,
  Upload,
} from 'lucide-react';
import { ApiError, apiFetch, apiFetchBlob, triggerBlobDownload } from '../lib/api.ts';
import type {
  Gstr1ClassificationRules,
  Gstr1CompatibilityReport,
  Gstr1HsnMode,
  Gstr1MappingValidationResult,
  Gstr1TemplateRecord,
} from '../shared/types.ts';
import { Gstr1TemplateMappingModal } from './Gstr1TemplateMappingModal.tsx';

interface Gstr1TemplateManagerViewProps {
  token: string;
}

function formatHsnBadge(mode?: Gstr1HsnMode): string {
  if (mode === 'split') return 'Split HSN (B2B + B2C)';
  if (mode === 'single') return 'Single HSN';
  return 'Legacy / Unmapped HSN';
}

export function Gstr1TemplateManagerView({ token }: Gstr1TemplateManagerViewProps) {
  const [templates, setTemplates] = useState<Gstr1TemplateRecord[]>([]);
  const [rules, setRules] = useState<Gstr1ClassificationRules | null>(null);
  const [loading, setLoading] = useState(true);
  const [uploading, setUploading] = useState(false);
  const [busyId, setBusyId] = useState<string | null>(null);
  const [confirmRollbackId, setConfirmRollbackId] = useState<string | null>(null);
  const [inspectingTemplate, setInspectingTemplate] = useState<Gstr1TemplateRecord | null>(null);

  const fileInputRef = useRef<HTMLInputElement | null>(null);
  const [selectedFile, setSelectedFile] = useState<File | null>(null);
  const [versionInput, setVersionInput] = useState('');

  const [error, setError] = useState('');
  const [validationErrors, setValidationErrors] = useState<string[]>([]);
  const [notice, setNotice] = useState('');

  const loadTemplates = useCallback(async () => {
    setLoading(true);
    setError('');
    try {
      const res = await apiFetch<{
        templates: Gstr1TemplateRecord[];
        rules: Gstr1ClassificationRules;
      }>('/api/admin/gstr1/templates', token);
      setTemplates(res.templates);
      setRules(res.rules);
    } catch (err) {
      setError(err instanceof Error ? err.message : 'Failed to load GSTR-1 templates.');
    } finally {
      setLoading(false);
    }
  }, [token]);

  useEffect(() => {
    loadTemplates();
  }, [loadTemplates]);

  async function handleUpload(e: FormEvent) {
    e.preventDefault();
    if (!selectedFile || uploading) return;
    setError('');
    setValidationErrors([]);
    setNotice('');
    setUploading(true);
    try {
      const form = new FormData();
      form.append('file', selectedFile);
      if (versionInput.trim()) {
        form.append('version', versionInput.trim());
      }

      const res = await apiFetch<{
        template: Gstr1TemplateRecord;
        compatibilityReport?: Gstr1CompatibilityReport;
        validation?: Gstr1MappingValidationResult;
        warnings?: string[];
      }>('/api/admin/gstr1/templates/upload', token, {
        method: 'POST',
        body: form,
      });

      setSelectedFile(null);
      setVersionInput('');
      if (fileInputRef.current) {
        fileInputRef.current.value = '';
      }

      const sheetCount =
        res.template.discoveredSchema?.sheetCount ??
        res.template.validationSummary.allSheetNames.length;
      const blockersCount = res.validation?.errors.length ?? 0;

      setNotice(
        `Uploaded "${res.template.filename}" (${res.template.version}) as DRAFT (${sheetCount} worksheets discovered). Existing active template remains unchanged.${
          blockersCount > 0
            ? ` ${blockersCount} blocker(s) require mapping review before activation.`
            : ' Inspect the compatibility report and mapping, then explicitly activate when ready.'
        }`
      );
      await loadTemplates();
      setInspectingTemplate(res.template);
    } catch (err) {
      if (err instanceof ApiError && err.validationErrors && err.validationErrors.length > 0) {
        setError(err.message);
        setValidationErrors(err.validationErrors);
      } else {
        setError(err instanceof Error ? err.message : 'Template upload failed.');
      }
    } finally {
      setUploading(false);
    }
  }

  async function handleActivate(tpl: Gstr1TemplateRecord, isRollback = false) {
    setBusyId(tpl.id);
    setConfirmRollbackId(null);
    setError('');
    setValidationErrors([]);
    setNotice('');
    try {
      await apiFetch(`/api/admin/gstr1/templates/${tpl.id}/activate`, token, {
        method: 'POST',
      });
      setNotice(
        isRollback
          ? `Rolled back Active GSTR-1 template to "${tpl.filename}" (${tpl.version}). Previously generated client exports remain preserved.`
          : `Template "${tpl.filename}" (${tpl.version}) passed mapping validation and is now Active. Previously generated client GSTR-1 files remain preserved.`
      );
      await loadTemplates();
    } catch (err) {
      if (err instanceof ApiError && err.validationErrors && err.validationErrors.length > 0) {
        setError(err.message);
        setValidationErrors(err.validationErrors);
        setInspectingTemplate(tpl);
      } else {
        setError(err instanceof Error ? err.message : 'Failed to activate template.');
      }
    } finally {
      setBusyId(null);
    }
  }

  async function handleDeactivate(tpl: Gstr1TemplateRecord) {
    setBusyId(tpl.id);
    setError('');
    setValidationErrors([]);
    setNotice('');
    try {
      await apiFetch(`/api/admin/gstr1/templates/${tpl.id}/deactivate`, token, {
        method: 'POST',
      });
      setNotice(`Template "${tpl.filename}" (${tpl.version}) deactivated.`);
      await loadTemplates();
    } catch (err) {
      setError(err instanceof Error ? err.message : 'Failed to deactivate template.');
    } finally {
      setBusyId(null);
    }
  }

  async function handleDownload(tpl: Gstr1TemplateRecord) {
    try {
      const blob = await apiFetchBlob(
        `/api/admin/gstr1/templates/${tpl.id}/download`,
        token
      );
      triggerBlobDownload(blob, tpl.filename);
    } catch (err) {
      setError(err instanceof Error ? err.message : 'Failed to download template.');
    }
  }

  const activeTemplate = templates.find((t) => t.status === 'active') || null;
  const draftCount = templates.filter((t) => t.status === 'draft').length;

  return (
    <div className="space-y-6">
      <div>
        <h1 className="font-display text-2xl font-bold text-[#0F2544]">
          Official GSTR-1 Template Management
        </h1>
        <p className="text-sm text-slate-600 mt-0.5">
          Master Admin control panel for uploading, dynamically inspecting, mapping, and versioning
          official GSTN GSTR-1 Excel workbooks (.xlsx). New uploads are always staged as{' '}
          <strong>Draft</strong> so the active production version stays protected until explicit
          validation and activation.
        </p>
      </div>

      {/* Active Template Status Banner */}
      <div
        className={`rounded border p-4 flex flex-col sm:flex-row sm:items-center sm:justify-between gap-3 ${
          activeTemplate
            ? 'border-emerald-200 bg-emerald-50/70'
            : 'border-amber-200 bg-amber-50'
        }`}
      >
        <div className="flex items-start gap-3">
          {activeTemplate ? (
            <ShieldCheck className="h-5 w-5 text-emerald-700 mt-0.5 shrink-0" />
          ) : (
            <AlertCircle className="h-5 w-5 text-amber-700 mt-0.5 shrink-0" />
          )}
          <div className="text-xs space-y-1">
            <div className="font-semibold text-sm text-[#0F2544] flex flex-wrap items-center gap-2">
              <span>
                {activeTemplate
                  ? `Active Template: ${activeTemplate.filename} (${activeTemplate.version})`
                  : 'No Active GSTR-1 Template Configured'}
              </span>
              {activeTemplate?.mappingConfig && (
                <span className="px-2 py-0.5 rounded bg-emerald-100 text-emerald-900 text-[11px] font-medium">
                  {formatHsnBadge(activeTemplate.mappingConfig.hsnMode)}
                </span>
              )}
              {draftCount > 0 && (
                <span className="px-2 py-0.5 rounded bg-amber-100 text-amber-800 text-[11px] font-medium">
                  {draftCount} Draft{draftCount === 1 ? '' : 's'} Pending Review
                </span>
              )}
            </div>
            <div className="text-slate-600">
              {activeTemplate
                ? `${
                    activeTemplate.discoveredSchema?.sheetCount ??
                    activeTemplate.validationSummary.allSheetNames.length
                  } total worksheets · ${
                    activeTemplate.mappingConfig
                      ? activeTemplate.mappingConfig.sheets.filter(
                          (s) => s.datasetKey && s.sampleRowPolicy === 'clear_and_populate'
                        ).length
                      : activeTemplate.validatedSheets.length
                  } mapped dataset(s) · Activated ${new Date(
                    activeTemplate.activatedAt || activeTemplate.uploadedAt
                  ).toLocaleString()}`
                : 'Upload an official GSTN .xlsx template as Draft, review its worksheet/column mapping, and explicitly activate it before staff generate GSTR-1 workbooks.'}
            </div>
          </div>
        </div>
        {activeTemplate && (
          <div className="flex flex-wrap items-center gap-2">
            <button
              type="button"
              onClick={() => setInspectingTemplate(activeTemplate)}
              className="inline-flex items-center gap-1.5 rounded border border-slate-300 bg-white px-3 py-1.5 text-xs font-medium text-[#0F2544] hover:bg-slate-50 cursor-pointer whitespace-nowrap"
            >
              <SlidersHorizontal className="h-3.5 w-3.5" /> Inspect Mapping
            </button>
            <button
              type="button"
              onClick={() => handleDownload(activeTemplate)}
              className="inline-flex items-center gap-1.5 rounded border border-emerald-300 bg-white px-3 py-1.5 text-xs font-medium text-emerald-800 hover:bg-emerald-50 cursor-pointer whitespace-nowrap"
            >
              <Download className="h-3.5 w-3.5" /> Download Active .xlsx
            </button>
          </div>
        )}
      </div>

      {error && (
        <div className="rounded border border-red-200 bg-red-50 px-4 py-3 text-sm text-red-800 space-y-2">
          <div className="flex items-start gap-2 font-medium">
            <AlertCircle className="h-4 w-4 mt-0.5 shrink-0" />
            <span>{error}</span>
          </div>
          {validationErrors.length > 0 && (
            <ul className="list-disc pl-6 text-xs space-y-1">
              {validationErrors.map((ve, i) => (
                <li key={i}>{ve}</li>
              ))}
            </ul>
          )}
        </div>
      )}

      {notice && (
        <div className="rounded border border-emerald-200 bg-emerald-50 px-4 py-3 text-sm text-emerald-800 flex items-start gap-2">
          <CheckCircle2 className="h-4 w-4 mt-0.5 shrink-0" />
          <span>{notice}</span>
        </div>
      )}

      {/* Upload Official Template Form (Always Stages as Draft) */}
      <div className="rounded border border-slate-200 bg-white p-5">
        <h2 className="font-display text-base font-semibold text-[#0F2544] mb-1">
          Upload Official GSTR-1 Workbook Template as Draft (.xlsx)
        </h2>
        <p className="text-xs text-slate-500 mb-4">
          Dynamically discovers all worksheets, header rows, columns, formulas, merged cells, and
          OOXML dropdown validations without assuming a fixed sheet count. Generates a compatibility
          report against the active version and stages the workbook as <strong>Draft</strong> for
          Master Admin mapping review.
        </p>

        <form onSubmit={handleUpload} className="grid grid-cols-1 md:grid-cols-12 gap-3 items-end">
          <div className="md:col-span-6">
            <label className="block text-xs font-medium text-slate-600 mb-1">
              Official GSTN Excel Template (.xlsx)
            </label>
            <input
              ref={fileInputRef}
              type="file"
              accept=".xlsx,application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
              onChange={(e) => {
                const f = e.target.files?.[0] || null;
                setSelectedFile(f);
                if (f) {
                  const m = f.name.match(/v(\d+(?:\.\d+)*)/i);
                  setVersionInput(m ? `V${m[1]}` : '');
                }
              }}
              className="w-full rounded border border-slate-300 px-3 py-1.5 text-sm file:mr-3 file:rounded file:border-0 file:bg-slate-100 file:px-3 file:py-1 file:text-xs file:font-medium file:text-slate-700"
            />
          </div>
          <div className="md:col-span-3">
            <label className="block text-xs font-medium text-slate-600 mb-1">
              Version Label (auto-detected if blank)
            </label>
            <input
              type="text"
              value={versionInput}
              onChange={(e) => setVersionInput(e.target.value)}
              placeholder="e.g. V2.0 or V2.2"
              className="w-full rounded border border-slate-300 px-3 py-2 text-sm font-mono"
            />
          </div>
          <div className="md:col-span-3">
            <button
              type="submit"
              disabled={!selectedFile || uploading}
              className="w-full inline-flex items-center justify-center gap-2 rounded bg-[#EA580C] hover:bg-[#C2410C] disabled:opacity-50 text-white text-sm font-medium px-4 py-2 cursor-pointer"
            >
              <Upload className="h-4 w-4" />
              {uploading ? 'Inspecting Workbook...' : 'Upload & Inspect Draft'}
            </button>
          </div>
        </form>
      </div>

      {/* Template Version History & Rollback */}
      <div className="rounded border border-slate-200 bg-white overflow-x-auto">
        <div className="px-5 py-3 border-b border-slate-200 flex flex-wrap items-center justify-between gap-2">
          <h2 className="font-display text-sm font-semibold text-[#0F2544]">
            Template Version History &amp; Rollback ({templates.length})
          </h2>
          <span className="text-xs text-slate-500">
            Original template binaries and historical client GSTR-1 exports are preserved permanently
          </span>
        </div>

        {loading ? (
          <div className="p-8 text-center text-sm text-slate-500">Loading templates...</div>
        ) : templates.length === 0 ? (
          <div className="p-10 text-center text-sm text-slate-500">
            <FileSpreadsheet className="h-8 w-8 text-slate-300 mx-auto mb-2" />
            No official GSTR-1 templates uploaded yet.
          </div>
        ) : (
          <table className="w-full text-left border-collapse text-xs">
            <thead>
              <tr className="bg-slate-50 border-b border-slate-200 text-slate-600 font-semibold">
                <th className="py-2.5 px-4">Filename &amp; Structure</th>
                <th className="py-2.5 px-4">Version</th>
                <th className="py-2.5 px-4">Mapping &amp; HSN Mode</th>
                <th className="py-2.5 px-4">Compatibility</th>
                <th className="py-2.5 px-4">Status</th>
                <th className="py-2.5 px-4 text-right">Actions</th>
              </tr>
            </thead>
            <tbody className="divide-y divide-slate-100">
              {templates.map((tpl) => {
                const totalSheets =
                  tpl.discoveredSchema?.sheetCount ?? tpl.validationSummary.allSheetNames.length;
                const mappedDatasetsCount = tpl.mappingConfig
                  ? tpl.mappingConfig.sheets.filter(
                      (s) => s.datasetKey && s.sampleRowPolicy === 'clear_and_populate'
                    ).length
                  : tpl.validatedSheets.length;
                const unackCount = tpl.mappingConfig
                  ? tpl.mappingConfig.sheets.filter(
                      (s) => s.classification === 'unmapped_new' && !s.acknowledgedByAdmin
                    ).length
                  : 0;
                const compat = tpl.compatibilityReport;

                return (
                  <tr key={tpl.id} className="hover:bg-slate-50 align-top">
                    <td className="py-3 px-4 font-mono font-medium text-slate-900">
                      <div>{tpl.filename}</div>
                      <div className="text-[11px] font-sans text-slate-500 mt-0.5">
                        {(tpl.fileSizeBytes / 1024).toFixed(1)} KB · {totalSheets} worksheets ·
                        Uploaded {new Date(tpl.uploadedAt).toLocaleString()}
                      </div>
                    </td>
                    <td className="py-3 px-4 font-mono font-semibold text-[#0F2544]">
                      {tpl.version}
                      {tpl.activatedAt && (
                        <div className="text-[10px] font-sans font-normal text-slate-500 mt-0.5">
                          Activated {new Date(tpl.activatedAt).toLocaleDateString()}
                        </div>
                      )}
                    </td>
                    <td className="py-3 px-4 text-slate-700 space-y-1">
                      <div className="font-medium">
                        {formatHsnBadge(tpl.mappingConfig?.hsnMode)}
                      </div>
                      <div className="text-[11px] text-slate-500">
                        {mappedDatasetsCount} mapped dataset(s)
                        {unackCount > 0 && (
                          <span className="ml-1.5 text-amber-700 font-medium">
                            · {unackCount} unacknowledged
                          </span>
                        )}
                      </div>
                    </td>
                    <td className="py-3 px-4">
                      {compat ? (
                        <div className="space-y-1">
                          <span
                            className={`inline-flex items-center gap-1 px-2 py-0.5 rounded text-[11px] font-semibold ${
                              compat.readiness === 'blocked'
                                ? 'bg-red-100 text-red-800'
                                : compat.readiness === 'needs_review'
                                  ? 'bg-amber-100 text-amber-800'
                                  : 'bg-emerald-100 text-emerald-800'
                            }`}
                          >
                            {compat.readiness === 'blocked' ? (
                              <AlertCircle className="h-3 w-3" />
                            ) : compat.readiness === 'needs_review' ? (
                              <AlertTriangle className="h-3 w-3" />
                            ) : (
                              <CheckCircle2 className="h-3 w-3" />
                            )}
                            {compat.readiness === 'blocked'
                              ? `${compat.blockers.length} Blocker(s)`
                              : compat.readiness === 'needs_review'
                                ? 'Review Changes'
                                : 'Ready'}
                          </span>
                          <div className="text-[11px] text-slate-500">
                            {compat.comparedAgainstVersion
                              ? `vs ${compat.comparedAgainstVersion}: +${compat.addedSheets.length} / -${compat.removedSheets.length} / ⇄${compat.renamedOrSplitSheets.length}`
                              : 'Baseline inspection'}
                          </div>
                        </div>
                      ) : (
                        <span className="text-[11px] text-slate-400">Legacy V1 record</span>
                      )}
                    </td>
                    <td className="py-3 px-4">
                      <span
                        className={`inline-flex items-center px-2 py-0.5 rounded text-[11px] font-semibold ${
                          tpl.status === 'active'
                            ? 'bg-emerald-100 text-emerald-800'
                            : tpl.status === 'draft'
                              ? 'bg-amber-100 text-amber-800'
                              : 'bg-slate-100 text-slate-600'
                        }`}
                      >
                        {tpl.status === 'active'
                          ? 'Active'
                          : tpl.status === 'draft'
                            ? 'Draft'
                            : 'Inactive'}
                      </span>
                    </td>
                    <td className="py-3 px-4 text-right whitespace-nowrap">
                      <div className="inline-flex flex-wrap items-center justify-end gap-1.5">
                        <button
                          type="button"
                          onClick={() => setInspectingTemplate(tpl)}
                          className="inline-flex items-center gap-1 rounded border border-slate-300 bg-white px-2.5 py-1 text-xs font-medium text-[#0F2544] hover:bg-slate-100 cursor-pointer"
                        >
                          {tpl.status === 'draft' ? (
                            <>
                              <GitCompare className="h-3 w-3 text-[#EA580C]" /> Review &amp; Map
                            </>
                          ) : (
                            <>
                              <SlidersHorizontal className="h-3 w-3" /> Inspect
                            </>
                          )}
                        </button>

                        {tpl.status === 'active' ? (
                          <button
                            type="button"
                            disabled={busyId === tpl.id}
                            onClick={() => handleDeactivate(tpl)}
                            className="inline-flex items-center gap-1 rounded border border-slate-300 px-2.5 py-1 text-xs font-medium text-slate-700 hover:bg-slate-100 disabled:opacity-50 cursor-pointer"
                          >
                            <Power className="h-3 w-3" /> Deactivate
                          </button>
                        ) : tpl.status === 'inactive' ? (
                          confirmRollbackId === tpl.id ? (
                            <span className="inline-flex items-center gap-1">
                              <button
                                type="button"
                                disabled={busyId === tpl.id}
                                onClick={() => handleActivate(tpl, true)}
                                className="inline-flex items-center gap-1 rounded bg-[#EA580C] hover:bg-[#C2410C] px-2.5 py-1 text-xs font-semibold text-white disabled:opacity-50 cursor-pointer"
                              >
                                Confirm Rollback
                              </button>
                              <button
                                type="button"
                                onClick={() => setConfirmRollbackId(null)}
                                className="rounded border border-slate-300 px-2 py-1 text-xs text-slate-600 hover:bg-slate-100 cursor-pointer"
                              >
                                Cancel
                              </button>
                            </span>
                          ) : (
                            <button
                              type="button"
                              disabled={busyId === tpl.id}
                              onClick={() => setConfirmRollbackId(tpl.id)}
                              className="inline-flex items-center gap-1 rounded bg-[#0F2544] hover:bg-[#1a3a68] px-2.5 py-1 text-xs font-medium text-white disabled:opacity-50 cursor-pointer"
                            >
                              <RotateCcw className="h-3 w-3" /> Rollback
                            </button>
                          )
                        ) : (
                          <button
                            type="button"
                            disabled={busyId === tpl.id}
                            onClick={() => handleActivate(tpl, false)}
                            className="inline-flex items-center gap-1 rounded bg-[#0F2544] hover:bg-[#1a3a68] px-2.5 py-1 text-xs font-medium text-white disabled:opacity-50 cursor-pointer"
                          >
                            <CheckCircle2 className="h-3 w-3" /> Activate
                          </button>
                        )}

                        <button
                          type="button"
                          onClick={() => handleDownload(tpl)}
                          className="inline-flex items-center gap-1 text-[#EA580C] font-medium hover:underline cursor-pointer pl-1"
                        >
                          <Download className="h-3.5 w-3.5" /> .xlsx
                        </button>
                      </div>
                    </td>
                  </tr>
                );
              })}
            </tbody>
          </table>
        )}
      </div>

      {/* Effective-Date GST Classification Rules Reference */}
      {rules && (
        <div className="rounded border border-slate-200 bg-white p-5">
          <h2 className="font-display text-sm font-semibold text-[#0F2544] mb-2">
            Configured GSTR-1 Effective-Date Classification Rules
          </h2>
          <p className="text-xs text-slate-600 mb-3">
            Unregistered Inter-State B2CL vs B2CS classification automatically selects the legal
            threshold applicable to each invoice&apos;s date:
          </p>
          <div className="grid grid-cols-1 md:grid-cols-2 gap-3 text-xs">
            {rules.b2clThresholds.map((rule, idx) => (
              <div key={idx} className="rounded border border-slate-200 bg-slate-50 p-3">
                <div className="font-semibold text-[#0F2544]">
                  Effective from {rule.effectiveFrom}: Invoice Value &gt; ₹
                  {rule.b2clInterstateThreshold.toLocaleString('en-IN')}
                </div>
                <div className="text-slate-600 mt-0.5">
                  {rule.notificationRef || 'Configured GST threshold rule'}
                </div>
              </div>
            ))}
          </div>
        </div>
      )}

      {/* Dynamic Inspection, Compatibility Report & Mapping Editor Modal */}
      {inspectingTemplate && (
        <Gstr1TemplateMappingModal
          token={token}
          template={inspectingTemplate}
          onClose={() => setInspectingTemplate(null)}
          onTemplateUpdated={(updated, msg) => {
            if (msg) setNotice(msg);
            setInspectingTemplate((prev) => (prev && prev.id === updated.id ? updated : prev));
            void loadTemplates();
          }}
        />
      )}
    </div>
  );
}
