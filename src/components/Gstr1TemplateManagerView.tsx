import { useCallback, useEffect, useRef, useState, type FormEvent } from 'react';
import {
  AlertCircle,
  CheckCircle2,
  Download,
  FileSpreadsheet,
  Power,
  ShieldCheck,
  Upload,
} from 'lucide-react';
import { ApiError, apiFetch, apiFetchBlob, triggerBlobDownload } from '../lib/api.ts';
import type { Gstr1ClassificationRules, Gstr1TemplateRecord } from '../shared/types.ts';

interface Gstr1TemplateManagerViewProps {
  token: string;
}

export function Gstr1TemplateManagerView({ token }: Gstr1TemplateManagerViewProps) {
  const [templates, setTemplates] = useState<Gstr1TemplateRecord[]>([]);
  const [rules, setRules] = useState<Gstr1ClassificationRules | null>(null);
  const [loading, setLoading] = useState(true);
  const [uploading, setUploading] = useState(false);
  const [busyId, setBusyId] = useState<string | null>(null);

  const fileInputRef = useRef<HTMLInputElement | null>(null);
  const [selectedFile, setSelectedFile] = useState<File | null>(null);
  const [versionInput, setVersionInput] = useState('V2.0');
  const [activateOnUpload, setActivateOnUpload] = useState(true);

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
      form.append('version', versionInput.trim() || 'V2.0');
      form.append('activate', activateOnUpload ? 'true' : 'false');

      const res = await apiFetch<{
        template: Gstr1TemplateRecord;
        warnings?: string[];
      }>('/api/admin/gstr1/templates/upload', token, {
        method: 'POST',
        body: form,
      });

      setSelectedFile(null);
      if (fileInputRef.current) {
        fileInputRef.current.value = '';
      }
      const warnText =
        res.warnings && res.warnings.length > 0 ? ` Warnings: ${res.warnings.join(' ')}` : '';
      setNotice(
        `Uploaded and validated official template "${res.template.filename}" (${res.template.version})${res.template.status === 'active' ? ' and set as Active' : ''}.${warnText}`
      );
      await loadTemplates();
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

  async function handleActivate(tpl: Gstr1TemplateRecord) {
    setBusyId(tpl.id);
    setError('');
    setNotice('');
    try {
      await apiFetch(`/api/admin/gstr1/templates/${tpl.id}/activate`, token, {
        method: 'POST',
      });
      setNotice(
        `Template "${tpl.filename}" (${tpl.version}) is now Active. Previously generated client GSTR-1 files remain preserved.`
      );
      await loadTemplates();
    } catch (err) {
      setError(err instanceof Error ? err.message : 'Failed to activate template.');
    } finally {
      setBusyId(null);
    }
  }

  async function handleDeactivate(tpl: Gstr1TemplateRecord) {
    setBusyId(tpl.id);
    setError('');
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

  return (
    <div className="space-y-6">
      <div>
        <h1 className="font-display text-2xl font-bold text-[#0F2544]">
          Official GSTR-1 Template Management
        </h1>
        <p className="text-sm text-slate-600 mt-0.5">
          Master Admin control panel for uploading, validating, and versioning the official GSTN
          GSTR-1 Excel Workbook Template (.xlsx). All client GSTR-1 exports copy the active
          template verbatim while preserving its headers, formulas, and formatting.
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
          <div className="text-xs space-y-0.5">
            <div className="font-semibold text-sm text-[#0F2544]">
              {activeTemplate
                ? `Active Template: ${activeTemplate.filename} (${activeTemplate.version})`
                : 'No Active GSTR-1 Template Configured'}
            </div>
            <div className="text-slate-600">
              {activeTemplate
                ? `Validated ${activeTemplate.validatedSheets.length} required worksheets (${activeTemplate.validatedSheets.map((s) => s.sheetName).join(', ')}) · Uploaded ${new Date(activeTemplate.uploadedAt).toLocaleString()}`
                : 'Upload and activate the official GSTR1_Excel_Workbook_Template_V2.0.xlsx before staff can generate GSTR-1 workbooks.'}
            </div>
          </div>
        </div>
        {activeTemplate && (
          <button
            type="button"
            onClick={() => handleDownload(activeTemplate)}
            className="inline-flex items-center gap-1.5 rounded border border-emerald-300 bg-white px-3 py-1.5 text-xs font-medium text-emerald-800 hover:bg-emerald-50 cursor-pointer whitespace-nowrap"
          >
            <Download className="h-3.5 w-3.5" /> Download Active .xlsx
          </button>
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

      {/* Upload Official Template Form */}
      <div className="rounded border border-slate-200 bg-white p-5">
        <h2 className="font-display text-base font-semibold text-[#0F2544] mb-1">
          Upload Official GSTR-1 Workbook Template (.xlsx)
        </h2>
        <p className="text-xs text-slate-500 mb-4">
          The server strictly validates presence of required GSTN worksheets (
          <code className="font-mono">b2b,sez,de</code>, <code className="font-mono">b2cl</code>,{' '}
          <code className="font-mono">b2cs</code>, <code className="font-mono">cdnr</code>,{' '}
          <code className="font-mono">cdnur</code>, <code className="font-mono">hsn</code>,{' '}
          <code className="font-mono">docs</code>) and their mandatory headers before saving to
          persistent storage.
        </p>

        <form onSubmit={handleUpload} className="grid grid-cols-1 md:grid-cols-12 gap-3 items-end">
          <div className="md:col-span-5">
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
                  if (m) setVersionInput(`V${m[1]}`);
                }
              }}
              className="w-full rounded border border-slate-300 px-3 py-1.5 text-sm file:mr-3 file:rounded file:border-0 file:bg-slate-100 file:px-3 file:py-1 file:text-xs file:font-medium file:text-slate-700"
            />
          </div>
          <div className="md:col-span-2">
            <label className="block text-xs font-medium text-slate-600 mb-1">Version Label</label>
            <input
              type="text"
              value={versionInput}
              onChange={(e) => setVersionInput(e.target.value)}
              placeholder="V2.0"
              className="w-full rounded border border-slate-300 px-3 py-2 text-sm font-mono"
            />
          </div>
          <div className="md:col-span-2 flex items-center pb-2">
            <label className="inline-flex items-center gap-2 text-xs text-slate-700 cursor-pointer">
              <input
                type="checkbox"
                checked={activateOnUpload}
                onChange={(e) => setActivateOnUpload(e.target.checked)}
                className="rounded border-slate-300"
              />
              Activate immediately
            </label>
          </div>
          <div className="md:col-span-3">
            <button
              type="submit"
              disabled={!selectedFile || uploading}
              className="w-full inline-flex items-center justify-center gap-2 rounded bg-[#EA580C] hover:bg-[#C2410C] disabled:opacity-50 text-white text-sm font-medium px-4 py-2 cursor-pointer"
            >
              <Upload className="h-4 w-4" />
              {uploading ? 'Validating & Saving...' : 'Upload Official Template'}
            </button>
          </div>
        </form>
      </div>

      {/* Template Version History */}
      <div className="rounded border border-slate-200 bg-white overflow-x-auto">
        <div className="px-5 py-3 border-b border-slate-200 flex items-center justify-between">
          <h2 className="font-display text-sm font-semibold text-[#0F2544]">
            Stored Template Versions ({templates.length})
          </h2>
          <span className="text-xs text-slate-500">
            Switching templates never overwrites historical client GSTR-1 exports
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
                <th className="py-2.5 px-4">Filename</th>
                <th className="py-2.5 px-4">Version</th>
                <th className="py-2.5 px-4">Uploaded</th>
                <th className="py-2.5 px-4">Validated Sheets</th>
                <th className="py-2.5 px-4">Status</th>
                <th className="py-2.5 px-4 text-right">Actions</th>
              </tr>
            </thead>
            <tbody className="divide-y divide-slate-100">
              {templates.map((tpl) => (
                <tr key={tpl.id} className="hover:bg-slate-50">
                  <td className="py-3 px-4 font-mono font-medium text-slate-900">
                    {tpl.filename}
                    <div className="text-[11px] font-sans text-slate-500">
                      {(tpl.fileSizeBytes / 1024).toFixed(1)} KB ·{' '}
                      {tpl.validationSummary.allSheetNames.length} total worksheets
                    </div>
                  </td>
                  <td className="py-3 px-4 font-mono font-semibold text-[#0F2544]">
                    {tpl.version}
                  </td>
                  <td className="py-3 px-4 font-mono text-slate-600">
                    {new Date(tpl.uploadedAt).toLocaleString()}
                  </td>
                  <td className="py-3 px-4 text-slate-600 font-mono">
                    {tpl.validatedSheets.map((s) => s.sheetName).join(', ')}
                  </td>
                  <td className="py-3 px-4">
                    <span
                      className={`inline-flex items-center px-2 py-0.5 rounded text-[11px] font-semibold ${
                        tpl.status === 'active'
                          ? 'bg-emerald-100 text-emerald-800'
                          : 'bg-slate-100 text-slate-600'
                      }`}
                    >
                      {tpl.status === 'active' ? 'Active' : 'Inactive'}
                    </span>
                  </td>
                  <td className="py-3 px-4 text-right space-x-2 whitespace-nowrap">
                    {tpl.status === 'active' ? (
                      <button
                        type="button"
                        disabled={busyId === tpl.id}
                        onClick={() => handleDeactivate(tpl)}
                        className="inline-flex items-center gap-1 rounded border border-slate-300 px-2.5 py-1 text-xs font-medium text-slate-700 hover:bg-slate-100 disabled:opacity-50 cursor-pointer"
                      >
                        <Power className="h-3 w-3" /> Deactivate
                      </button>
                    ) : (
                      <button
                        type="button"
                        disabled={busyId === tpl.id}
                        onClick={() => handleActivate(tpl)}
                        className="inline-flex items-center gap-1 rounded bg-[#0F2544] hover:bg-[#1a3a68] px-2.5 py-1 text-xs font-medium text-white disabled:opacity-50 cursor-pointer"
                      >
                        <CheckCircle2 className="h-3 w-3" /> Activate
                      </button>
                    )}
                    <button
                      type="button"
                      onClick={() => handleDownload(tpl)}
                      className="inline-flex items-center gap-1 text-[#EA580C] font-medium hover:underline cursor-pointer"
                    >
                      <Download className="h-3.5 w-3.5" /> .xlsx
                    </button>
                  </td>
                </tr>
              ))}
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
    </div>
  );
}
