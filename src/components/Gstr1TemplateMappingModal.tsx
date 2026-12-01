import { useEffect, useMemo, useState } from 'react';
import {
  AlertCircle,
  AlertTriangle,
  ArrowRightLeft,
  CheckCircle2,
  EyeOff,
  FileSpreadsheet,
  GitCompare,
  Layers,
  RefreshCw,
  Save,
  ShieldCheck,
  Sparkles,
  X,
} from 'lucide-react';
import { ApiError, apiFetch } from '../lib/api.ts';
import { GSTR1_DATASET_REGISTRY } from '../shared/gstr1DatasetRegistry.ts';
import type {
  Gstr1ColumnMappingEntry,
  Gstr1CompatibilityReport,
  Gstr1DatasetKey,
  Gstr1DiscoveredColumn,
  Gstr1DiscoveredSheet,
  Gstr1HsnMode,
  Gstr1MappingValidationResult,
  Gstr1SampleRowPolicy,
  Gstr1SheetClassification,
  Gstr1SheetMappingEntry,
  Gstr1TemplateMappingConfig,
  Gstr1TemplateRecord,
} from '../shared/types.ts';

interface Gstr1TemplateMappingModalProps {
  token: string;
  template: Gstr1TemplateRecord;
  onClose: () => void;
  onTemplateUpdated: (updated: Gstr1TemplateRecord, notice?: string) => void;
}

interface ReInspectResponse {
  sheetName: string;
  headerRow: number;
  columns: Gstr1DiscoveredColumn[];
  sampleRowStart: number;
  sampleRowEnd: number;
  sampleRowCount: number;
  formulaCellCountHeader: number;
  formulaCellCountData: number;
  rowCountTotal: number;
  suggestedColumnMappings?: Record<string, Gstr1ColumnMappingEntry>;
}

const CLASSIFICATION_OPTIONS: Array<{ value: Gstr1SheetClassification; label: string }> = [
  { value: 'required', label: 'Required (Populate)' },
  { value: 'optional', label: 'Optional' },
  { value: 'conditional', label: 'Conditional' },
  { value: 'unsupported_preserve', label: 'Unsupported (Preserve Untouched)' },
  { value: 'unmapped_new', label: 'Unmapped / New Worksheet' },
];

const POLICY_OPTIONS: Array<{ value: Gstr1SampleRowPolicy; label: string }> = [
  { value: 'clear_and_populate', label: 'Clear Sample Rows & Populate' },
  { value: 'clear_sample_only', label: 'Clear Sample Rows Only' },
  { value: 'preserve_untouched', label: 'Preserve Byte-for-Byte Untouched' },
];

const DATASET_LIST = Object.values(GSTR1_DATASET_REGISTRY);

function formatHsnModeLabel(mode: Gstr1HsnMode): string {
  if (mode === 'split') return 'Split HSN (B2B + B2C)';
  if (mode === 'single') return 'Single HSN (Combined)';
  return 'HSN Unmapped';
}

function buildFallbackMappingFromTemplate(tpl: Gstr1TemplateRecord): Gstr1TemplateMappingConfig {
  if (tpl.mappingConfig && tpl.mappingConfig.schemaVersion === 2) {
    return JSON.parse(JSON.stringify(tpl.mappingConfig)) as Gstr1TemplateMappingConfig;
  }
  const sheets: Gstr1SheetMappingEntry[] = (tpl.validationSummary?.allSheetNames || []).map(
    (sheetName) => ({
      sheetName,
      classification: 'unsupported_preserve',
      sampleRowPolicy: 'preserve_untouched',
      headerRow: 4,
      columnMappings: {},
      autoMatched: false,
    })
  );
  return {
    schemaVersion: 2,
    hsnMode: 'none',
    sheets,
    acknowledgedUnmappedSheets: [],
  };
}

export function Gstr1TemplateMappingModal({
  token,
  template,
  onClose,
  onTemplateUpdated,
}: Gstr1TemplateMappingModalProps) {
  const [activeTab, setActiveTab] = useState<'compatibility' | 'mapping'>('compatibility');
  const [mappingConfig, setMappingConfig] = useState<Gstr1TemplateMappingConfig>(() =>
    buildFallbackMappingFromTemplate(template)
  );
  const [compatibilityReport, setCompatibilityReport] = useState<Gstr1CompatibilityReport | null>(
    template.compatibilityReport || null
  );
  const [validation, setValidation] = useState<Gstr1MappingValidationResult | null>(null);
  const [sheetFilter, setSheetFilter] = useState<'all' | 'mapped' | 'unmapped' | 'unsupported'>(
    'all'
  );
  const [selectedSheetName, setSelectedSheetName] = useState<string>(
    template.discoveredSchema?.sheets?.[0]?.sheetName ||
      template.mappingConfig?.sheets?.[0]?.sheetName ||
      ''
  );

  // Live re-inspected columns keyed by `${sheetName}::${headerRow}`
  const [liveSheetPreviews, setLiveSheetPreviews] = useState<Record<string, ReInspectResponse>>({});
  const [headerRowDraft, setHeaderRowDraft] = useState<number>(4);

  const [dirty, setDirty] = useState(false);
  const [reInspecting, setReInspecting] = useState(false);
  const [validating, setValidating] = useState(false);
  const [saving, setSaving] = useState(false);
  const [activating, setActivating] = useState(false);
  const [error, setError] = useState('');
  const [validationErrors, setValidationErrors] = useState<string[]>([]);
  const [inlineNotice, setInlineNotice] = useState('');

  const discoveredSheets = template.discoveredSchema?.sheets || [];
  const discoveredByName = useMemo(() => {
    const map = new Map<string, Gstr1DiscoveredSheet>();
    for (const s of discoveredSheets) map.set(s.sheetName, s);
    return map;
  }, [discoveredSheets]);

  const selectedEntry = useMemo(
    () => mappingConfig.sheets.find((s) => s.sheetName === selectedSheetName) || null,
    [mappingConfig.sheets, selectedSheetName]
  );

  const selectedDiscovered = selectedSheetName ? discoveredByName.get(selectedSheetName) || null : null;

  useEffect(() => {
    if (selectedEntry) {
      setHeaderRowDraft(selectedEntry.headerRow);
    }
  }, [selectedEntry?.sheetName, selectedEntry?.headerRow]);

  // Run initial live server validation when modal opens so Admin sees exact activation blockers
  useEffect(() => {
    let cancelled = false;
    (async () => {
      try {
        const res = await apiFetch<{
          validation: Gstr1MappingValidationResult;
          compatibilityReport: Gstr1CompatibilityReport;
        }>(`/api/admin/gstr1/templates/${template.id}/validate-mapping`, token, {
          method: 'POST',
          body: JSON.stringify({}),
        });
        if (!cancelled) {
          setValidation(res.validation);
          setCompatibilityReport(res.compatibilityReport);
        }
      } catch {
        // Non-fatal on initial load; compatibilityReport from template still renders
      }
    })();
    return () => {
      cancelled = true;
    };
  }, [template.id, token]);

  const activeLivePreview = selectedEntry
    ? liveSheetPreviews[`${selectedEntry.sheetName}::${selectedEntry.headerRow}`] || null
    : null;

  const activeColumns: Gstr1DiscoveredColumn[] = useMemo(() => {
    if (activeLivePreview) return activeLivePreview.columns;
    if (
      selectedDiscovered &&
      selectedEntry &&
      selectedEntry.headerRow === selectedDiscovered.detectedHeaderRow
    ) {
      return selectedDiscovered.columns;
    }
    return selectedDiscovered?.columns || [];
  }, [activeLivePreview, selectedDiscovered, selectedEntry]);

  const filteredSheets = useMemo(() => {
    return mappingConfig.sheets.filter((s) => {
      if (sheetFilter === 'mapped') return Boolean(s.datasetKey);
      if (sheetFilter === 'unmapped') return s.classification === 'unmapped_new';
      if (sheetFilter === 'unsupported') return s.classification === 'unsupported_preserve';
      return true;
    });
  }, [mappingConfig.sheets, sheetFilter]);

  function updateSheetEntry(
    sheetName: string,
    updater: (prev: Gstr1SheetMappingEntry) => Gstr1SheetMappingEntry
  ) {
    setMappingConfig((prev) => {
      const nextSheets = prev.sheets.map((s) => (s.sheetName === sheetName ? updater(s) : s));
      const nextAck = nextSheets
        .filter((s) => s.classification === 'unmapped_new' && s.acknowledgedByAdmin)
        .map((s) => s.sheetName);
      const mappedDatasets = new Set(
        nextSheets
          .filter((s) => s.datasetKey && s.sampleRowPolicy === 'clear_and_populate')
          .map((s) => s.datasetKey!)
      );
      const nextHsnMode: Gstr1HsnMode =
        mappedDatasets.has('hsn_b2b') || mappedDatasets.has('hsn_b2c')
          ? 'split'
          : mappedDatasets.has('hsn_combined')
            ? 'single'
            : 'none';
      return {
        ...prev,
        hsnMode: nextHsnMode,
        sheets: nextSheets,
        acknowledgedUnmappedSheets: nextAck,
      };
    });
    setDirty(true);
    setInlineNotice('');
  }

  function handleClassificationChange(sheetName: string, nextClass: Gstr1SheetClassification) {
    updateSheetEntry(sheetName, (prev) => {
      if (nextClass === 'unmapped_new') {
        return {
          ...prev,
          classification: nextClass,
          sampleRowPolicy: 'preserve_untouched',
          datasetKey: undefined,
          columnMappings: {},
          autoMatched: false,
          acknowledgedByAdmin: false,
        };
      }
      if (nextClass === 'unsupported_preserve') {
        return {
          ...prev,
          classification: nextClass,
          sampleRowPolicy: 'preserve_untouched',
          datasetKey: undefined,
          columnMappings: {},
          autoMatched: false,
        };
      }
      return {
        ...prev,
        classification: nextClass,
        sampleRowPolicy: prev.datasetKey ? 'clear_and_populate' : prev.sampleRowPolicy,
      };
    });
  }

  function handleDatasetChange(sheetName: string, rawDataset: string) {
    const nextDataset = rawDataset ? (rawDataset as Gstr1DatasetKey) : undefined;
    updateSheetEntry(sheetName, (prev) => {
      if (!nextDataset) {
        return {
          ...prev,
          datasetKey: undefined,
          columnMappings: {},
          sampleRowPolicy:
            prev.sampleRowPolicy === 'clear_and_populate'
              ? 'preserve_untouched'
              : prev.sampleRowPolicy,
        };
      }
      return {
        ...prev,
        datasetKey: nextDataset,
        sampleRowPolicy: 'clear_and_populate',
        columnMappings: prev.datasetKey === nextDataset ? prev.columnMappings : {},
        autoMatched: false,
      };
    });
  }

  function handleColumnSelect(sheetName: string, fieldKey: string, colIndexStr: string) {
    updateSheetEntry(sheetName, (prev) => {
      const nextCols = { ...prev.columnMappings };
      if (!colIndexStr) {
        delete nextCols[fieldKey];
      } else {
        const colIdx = Number(colIndexStr);
        const col = activeColumns.find((c) => c.colIndex === colIdx);
        if (col) {
          nextCols[fieldKey] = {
            colIndex: col.colIndex,
            colLetter: col.colLetter,
            headerText: col.rawHeader,
          };
        }
      }
      return {
        ...prev,
        columnMappings: nextCols,
        autoMatched: false,
      };
    });
  }

  async function handleReInspectHeaderRow(applyExactMatches = false) {
    if (!selectedEntry) return;
    if (!Number.isInteger(headerRowDraft) || headerRowDraft < 1 || headerRowDraft > 50) {
      setError('Header row must be a whole number between 1 and 50.');
      return;
    }

    setReInspecting(true);
    setError('');
    setInlineNotice('');
    try {
      const res = await apiFetch<ReInspectResponse>(
        `/api/admin/gstr1/templates/${template.id}/re-inspect-sheet`,
        token,
        {
          method: 'POST',
          body: JSON.stringify({
            sheetName: selectedEntry.sheetName,
            headerRow: headerRowDraft,
            datasetKey: selectedEntry.datasetKey || undefined,
          }),
        }
      );

      setLiveSheetPreviews((prev) => ({
        ...prev,
        [`${selectedEntry.sheetName}::${headerRowDraft}`]: res,
      }));

      updateSheetEntry(selectedEntry.sheetName, (prev) => ({
        ...prev,
        headerRow: headerRowDraft,
        columnMappings:
          applyExactMatches && res.suggestedColumnMappings
            ? res.suggestedColumnMappings
            : prev.headerRow === headerRowDraft
              ? prev.columnMappings
              : {},
        autoMatched: false,
      }));

      setInlineNotice(
        `Inspected Row ${headerRowDraft} on "${selectedEntry.sheetName}": found ${res.columns.length} header column(s) and ${res.sampleRowCount} sample/data row(s).${
          applyExactMatches && res.suggestedColumnMappings
            ? ` Applied ${Object.keys(res.suggestedColumnMappings).length} exact alias match(es).`
            : ''
        }`
      );
    } catch (err) {
      setError(err instanceof Error ? err.message : 'Failed to inspect header row.');
    } finally {
      setReInspecting(false);
    }
  }

  async function handleValidateMapping() {
    setValidating(true);
    setError('');
    setValidationErrors([]);
    setInlineNotice('');
    try {
      const res = await apiFetch<{
        validation: Gstr1MappingValidationResult;
        compatibilityReport: Gstr1CompatibilityReport;
      }>(`/api/admin/gstr1/templates/${template.id}/validate-mapping`, token, {
        method: 'POST',
        body: JSON.stringify({ mappingConfig }),
      });
      setValidation(res.validation);
      setCompatibilityReport(res.compatibilityReport);
      if (res.validation.valid) {
        setInlineNotice(
          `Mapping validation passed (${formatHsnModeLabel(res.validation.hsnMode)}, ${res.validation.mappedDatasetKeys.length} mapped dataset(s)). Ready for activation.`
        );
      } else {
        setError('Mapping validation found blocking issues that must be resolved before activation.');
        setValidationErrors(res.validation.errors);
      }
    } catch (err) {
      setError(err instanceof Error ? err.message : 'Failed to validate mapping.');
    } finally {
      setValidating(false);
    }
  }

  async function handleSaveMapping(): Promise<Gstr1TemplateRecord | null> {
    setSaving(true);
    setError('');
    setValidationErrors([]);
    setInlineNotice('');
    try {
      const res = await apiFetch<{
        template: Gstr1TemplateRecord;
        validation: Gstr1MappingValidationResult;
        compatibilityReport: Gstr1CompatibilityReport;
      }>(`/api/admin/gstr1/templates/${template.id}/mapping`, token, {
        method: 'PUT',
        body: JSON.stringify({ mappingConfig }),
      });
      setDirty(false);
      setValidation(res.validation);
      setCompatibilityReport(res.compatibilityReport);
      if (res.template.mappingConfig) {
        setMappingConfig(res.template.mappingConfig);
      }
      setInlineNotice(
        `Saved mapping configuration for "${res.template.version}".${
          res.validation.valid
            ? ' All activation checks pass.'
            : ` ${res.validation.errors.length} blocker(s) remain before activation.`
        }`
      );
      onTemplateUpdated(res.template);
      return res.template;
    } catch (err) {
      if (err instanceof ApiError && err.validationErrors?.length) {
        setError(err.message);
        setValidationErrors(err.validationErrors);
      } else {
        setError(err instanceof Error ? err.message : 'Failed to save mapping configuration.');
      }
      return null;
    } finally {
      setSaving(false);
    }
  }

  async function handleValidateAndActivate() {
    setActivating(true);
    setError('');
    setValidationErrors([]);
    setInlineNotice('');
    try {
      if (dirty) {
        const saved = await handleSaveMapping();
        if (!saved) {
          setActivating(false);
          return;
        }
      }

      const res = await apiFetch<{
        template: Gstr1TemplateRecord;
        validation: Gstr1MappingValidationResult;
      }>(`/api/admin/gstr1/templates/${template.id}/activate`, token, {
        method: 'POST',
      });
      setValidation(res.validation);
      onTemplateUpdated(
        res.template,
        `Template "${res.template.filename}" (${res.template.version}) passed server-side mapping validation and is now Active. Previously generated client exports remain preserved.`
      );
      onClose();
    } catch (err) {
      if (err instanceof ApiError && err.validationErrors?.length) {
        setError(err.message);
        setValidationErrors(err.validationErrors);
        setActiveTab('compatibility');
      } else {
        setError(err instanceof Error ? err.message : 'Failed to activate template.');
      }
    } finally {
      setActivating(false);
    }
  }

  const effectiveBlockers = validation?.errors ?? compatibilityReport?.blockers ?? [];
  const effectiveWarnings = validation?.warnings ?? compatibilityReport?.warnings ?? [];
  const effectiveReadiness = validation?.readiness ?? compatibilityReport?.readiness ?? 'needs_review';
  const unmappedCount = mappingConfig.sheets.filter(
    (s) => s.classification === 'unmapped_new' && !s.acknowledgedByAdmin
  ).length;
  const mappedCount = mappingConfig.sheets.filter(
    (s) => s.datasetKey && s.sampleRowPolicy === 'clear_and_populate'
  ).length;

  return (
    <div className="fixed inset-0 z-50 bg-slate-900/60 backdrop-blur-[1px] flex items-center justify-center p-3 sm:p-5">
      <div className="bg-white rounded-lg border border-slate-200 shadow-2xl w-full max-w-6xl max-h-[92vh] flex flex-col overflow-hidden">
        {/* Modal Header */}
        <div className="px-5 py-4 border-b border-slate-200 bg-slate-50 flex items-start justify-between gap-4">
          <div>
            <div className="flex flex-wrap items-center gap-2">
              <FileSpreadsheet className="h-5 w-5 text-[#0F2544]" />
              <h2 className="font-display text-lg font-bold text-[#0F2544]">
                Template Inspection &amp; Mapping — {template.version}
              </h2>
              <span
                className={`px-2 py-0.5 rounded text-[11px] font-semibold uppercase ${
                  template.status === 'active'
                    ? 'bg-emerald-100 text-emerald-800'
                    : template.status === 'draft'
                      ? 'bg-amber-100 text-amber-800'
                      : 'bg-slate-200 text-slate-700'
                }`}
              >
                {template.status}
              </span>
              <span className="px-2 py-0.5 rounded text-[11px] font-mono bg-slate-200/80 text-slate-700">
                {discoveredSheets.length || template.validationSummary.allSheetNames.length}{' '}
                worksheets
              </span>
              <span className="px-2 py-0.5 rounded text-[11px] font-medium bg-blue-50 text-blue-800 border border-blue-200">
                {formatHsnModeLabel(mappingConfig.hsnMode)}
              </span>
            </div>
            <p className="text-xs text-slate-600 mt-1 font-mono">
              {template.filename}
              {template.structureFingerprint
                ? ` · fingerprint ${template.structureFingerprint.slice(0, 12)}`
                : ''}
            </p>
          </div>
          <button
            type="button"
            onClick={onClose}
            className="rounded p-1.5 text-slate-500 hover:bg-slate-200 hover:text-slate-800 cursor-pointer"
            aria-label="Close mapping modal"
          >
            <X className="h-5 w-5" />
          </button>
        </div>

        {/* Navigation Tabs */}
        <div className="px-5 pt-2 border-b border-slate-200 bg-white flex items-center justify-between gap-4">
          <div className="flex items-center gap-1">
            <button
              type="button"
              onClick={() => setActiveTab('compatibility')}
              className={`inline-flex items-center gap-1.5 px-3.5 py-2 text-xs font-semibold border-b-2 cursor-pointer ${
                activeTab === 'compatibility'
                  ? 'border-[#EA580C] text-[#0F2544]'
                  : 'border-transparent text-slate-500 hover:text-slate-800'
              }`}
            >
              <GitCompare className="h-3.5 w-3.5" />
              Compatibility Report
              {effectiveBlockers.length > 0 && (
                <span className="ml-1 px-1.5 py-0.2 rounded bg-red-100 text-red-700 text-[10px]">
                  {effectiveBlockers.length} blocker{effectiveBlockers.length === 1 ? '' : 's'}
                </span>
              )}
            </button>
            <button
              type="button"
              onClick={() => setActiveTab('mapping')}
              className={`inline-flex items-center gap-1.5 px-3.5 py-2 text-xs font-semibold border-b-2 cursor-pointer ${
                activeTab === 'mapping'
                  ? 'border-[#EA580C] text-[#0F2544]'
                  : 'border-transparent text-slate-500 hover:text-slate-800'
              }`}
            >
              <Layers className="h-3.5 w-3.5" />
              Worksheet &amp; Column Mapping ({mappedCount} mapped)
              {unmappedCount > 0 && (
                <span className="ml-1 px-1.5 py-0.2 rounded bg-amber-100 text-amber-800 text-[10px]">
                  {unmappedCount} unacknowledged
                </span>
              )}
            </button>
          </div>
          {dirty && (
            <span className="text-[11px] font-medium text-amber-700">Unsaved mapping changes</span>
          )}
        </div>

        {/* Feedback Banners */}
        {(error || inlineNotice) && (
          <div className="px-5 pt-3 space-y-2">
            {error && (
              <div className="rounded border border-red-200 bg-red-50 px-3.5 py-2.5 text-xs text-red-800 space-y-1.5">
                <div className="flex items-start gap-2 font-semibold">
                  <AlertCircle className="h-4 w-4 mt-0.5 shrink-0" />
                  <span>{error}</span>
                </div>
                {validationErrors.length > 0 && (
                  <ul className="list-disc pl-6 space-y-0.5">
                    {validationErrors.map((ve, i) => (
                      <li key={i}>{ve}</li>
                    ))}
                  </ul>
                )}
              </div>
            )}
            {inlineNotice && (
              <div className="rounded border border-emerald-200 bg-emerald-50 px-3.5 py-2 text-xs text-emerald-800 flex items-start gap-2">
                <CheckCircle2 className="h-4 w-4 mt-0.5 shrink-0" />
                <span>{inlineNotice}</span>
              </div>
            )}
          </div>
        )}

        {/* Modal Body */}
        <div className="flex-1 overflow-y-auto p-5">
          {activeTab === 'compatibility' ? (
            <div className="space-y-5">
              {/* Readiness Summary */}
              <div
                className={`rounded border p-4 flex flex-col sm:flex-row sm:items-center sm:justify-between gap-3 ${
                  effectiveReadiness === 'blocked'
                    ? 'border-red-200 bg-red-50/70'
                    : effectiveReadiness === 'needs_review'
                      ? 'border-amber-200 bg-amber-50/70'
                      : 'border-emerald-200 bg-emerald-50/70'
                }`}
              >
                <div className="flex items-start gap-3">
                  {effectiveReadiness === 'blocked' ? (
                    <AlertCircle className="h-5 w-5 text-red-700 mt-0.5 shrink-0" />
                  ) : effectiveReadiness === 'needs_review' ? (
                    <AlertTriangle className="h-5 w-5 text-amber-700 mt-0.5 shrink-0" />
                  ) : (
                    <ShieldCheck className="h-5 w-5 text-emerald-700 mt-0.5 shrink-0" />
                  )}
                  <div className="text-xs space-y-1">
                    <div className="font-semibold text-sm text-[#0F2544]">
                      {effectiveReadiness === 'blocked'
                        ? 'Activation Blocked — Resolve Mapping & Review Blockers'
                        : effectiveReadiness === 'needs_review'
                          ? 'Needs Master Admin Review — Structural Changes or Warnings Detected'
                          : 'Ready for Activation — All Mapping Safeguards Satisfied'}
                    </div>
                    <div className="text-slate-600">
                      {compatibilityReport?.comparedAgainstVersion
                        ? `Compared against active baseline ${compatibilityReport.comparedAgainstVersion} (${compatibilityReport.comparedAgainstFilename || ''}): ${compatibilityReport.previousSheetCount ?? '?'} → ${compatibilityReport.newSheetCount} worksheets.`
                        : `Initial dynamic inspection discovered ${discoveredSheets.length} worksheet(s). Existing active templates are never altered until explicit activation.`}
                    </div>
                  </div>
                </div>
                <button
                  type="button"
                  onClick={() => setActiveTab('mapping')}
                  className="rounded border border-slate-300 bg-white px-3 py-1.5 text-xs font-medium text-[#0F2544] hover:bg-slate-50 cursor-pointer whitespace-nowrap"
                >
                  Open Mapping Editor →
                </button>
              </div>

              {/* Metrics Strip */}
              <div className="grid grid-cols-2 sm:grid-cols-5 gap-3 text-xs">
                <div className="rounded border border-slate-200 bg-slate-50 p-3">
                  <div className="text-slate-500">Worksheets</div>
                  <div className="font-mono text-base font-bold text-[#0F2544] mt-0.5">
                    {compatibilityReport?.newSheetCount ?? discoveredSheets.length}
                  </div>
                </div>
                <div className="rounded border border-slate-200 bg-slate-50 p-3">
                  <div className="text-slate-500">Added</div>
                  <div className="font-mono text-base font-bold text-blue-700 mt-0.5">
                    {compatibilityReport?.addedSheets.length ?? 0}
                  </div>
                </div>
                <div className="rounded border border-slate-200 bg-slate-50 p-3">
                  <div className="text-slate-500">Removed</div>
                  <div className="font-mono text-base font-bold text-red-700 mt-0.5">
                    {compatibilityReport?.removedSheets.length ?? 0}
                  </div>
                </div>
                <div className="rounded border border-slate-200 bg-slate-50 p-3">
                  <div className="text-slate-500">Renamed / Split</div>
                  <div className="font-mono text-base font-bold text-amber-700 mt-0.5">
                    {compatibilityReport?.renamedOrSplitSheets.length ?? 0}
                  </div>
                </div>
                <div className="rounded border border-slate-200 bg-slate-50 p-3">
                  <div className="text-slate-500">Changed Columns/Rows</div>
                  <div className="font-mono text-base font-bold text-slate-800 mt-0.5">
                    {compatibilityReport?.changedSheets.length ?? 0}
                  </div>
                </div>
              </div>

              {/* Activation Blockers */}
              {effectiveBlockers.length > 0 && (
                <div className="rounded border border-red-200 bg-white overflow-hidden">
                  <div className="px-4 py-2.5 bg-red-50 border-b border-red-200 text-xs font-semibold text-red-800">
                    Activation Blockers ({effectiveBlockers.length})
                  </div>
                  <ul className="divide-y divide-red-100 text-xs text-red-900">
                    {effectiveBlockers.map((b, i) => (
                      <li key={i} className="px-4 py-2.5 flex items-start gap-2">
                        <AlertCircle className="h-3.5 w-3.5 text-red-600 mt-0.5 shrink-0" />
                        <span>{b}</span>
                      </li>
                    ))}
                  </ul>
                </div>
              )}

              {/* Warnings */}
              {effectiveWarnings.length > 0 && (
                <div className="rounded border border-amber-200 bg-white overflow-hidden">
                  <div className="px-4 py-2.5 bg-amber-50 border-b border-amber-200 text-xs font-semibold text-amber-900">
                    Review Warnings ({effectiveWarnings.length})
                  </div>
                  <ul className="divide-y divide-amber-100 text-xs text-amber-900">
                    {effectiveWarnings.map((w, i) => (
                      <li key={i} className="px-4 py-2 flex items-start gap-2">
                        <AlertTriangle className="h-3.5 w-3.5 text-amber-600 mt-0.5 shrink-0" />
                        <span>{w}</span>
                      </li>
                    ))}
                  </ul>
                </div>
              )}

              {/* Renamed / Split Sheets */}
              {compatibilityReport && compatibilityReport.renamedOrSplitSheets.length > 0 && (
                <div className="rounded border border-slate-200 bg-white overflow-hidden">
                  <div className="px-4 py-2.5 bg-slate-50 border-b border-slate-200 text-xs font-semibold text-[#0F2544] flex items-center gap-1.5">
                    <ArrowRightLeft className="h-3.5 w-3.5 text-[#EA580C]" />
                    Renamed or Split Worksheets ({compatibilityReport.renamedOrSplitSheets.length})
                  </div>
                  <div className="divide-y divide-slate-100 text-xs">
                    {compatibilityReport.renamedOrSplitSheets.map((item, idx) => (
                      <div key={idx} className="px-4 py-2.5 flex flex-col sm:flex-row sm:items-center justify-between gap-2">
                        <div>
                          <span className="font-mono text-slate-500">{item.previousSheetName}</span>
                          <span className="mx-2 text-slate-400">→</span>
                          <span className="font-mono font-semibold text-[#0F2544]">
                            {item.sheetName}
                          </span>
                          <div className="text-slate-600 mt-0.5">{item.details}</div>
                        </div>
                      </div>
                    ))}
                  </div>
                </div>
              )}

              {/* Added & Removed Sheets */}
              {compatibilityReport &&
                (compatibilityReport.addedSheets.length > 0 ||
                  compatibilityReport.removedSheets.length > 0) && (
                  <div className="grid grid-cols-1 md:grid-cols-2 gap-4">
                    <div className="rounded border border-slate-200 bg-white overflow-hidden">
                      <div className="px-4 py-2.5 bg-slate-50 border-b border-slate-200 text-xs font-semibold text-[#0F2544]">
                        Added Worksheets ({compatibilityReport.addedSheets.length})
                      </div>
                      {compatibilityReport.addedSheets.length === 0 ? (
                        <div className="p-4 text-xs text-slate-500">No added worksheets.</div>
                      ) : (
                        <div className="divide-y divide-slate-100 text-xs">
                          {compatibilityReport.addedSheets.map((item, idx) => (
                            <div key={idx} className="px-4 py-2.5 flex items-start justify-between gap-2">
                              <div>
                                <div className="font-mono font-semibold text-slate-900">
                                  {item.sheetName}
                                </div>
                                <div className="text-slate-600 mt-0.5">{item.details}</div>
                              </div>
                              <button
                                type="button"
                                onClick={() => {
                                  setSelectedSheetName(item.sheetName);
                                  setActiveTab('mapping');
                                }}
                                className="text-[11px] font-medium text-[#EA580C] hover:underline shrink-0 cursor-pointer"
                              >
                                Inspect
                              </button>
                            </div>
                          ))}
                        </div>
                      )}
                    </div>

                    <div className="rounded border border-slate-200 bg-white overflow-hidden">
                      <div className="px-4 py-2.5 bg-slate-50 border-b border-slate-200 text-xs font-semibold text-[#0F2544]">
                        Removed Worksheets ({compatibilityReport.removedSheets.length})
                      </div>
                      {compatibilityReport.removedSheets.length === 0 ? (
                        <div className="p-4 text-xs text-slate-500">No removed worksheets.</div>
                      ) : (
                        <div className="divide-y divide-slate-100 text-xs">
                          {compatibilityReport.removedSheets.map((item, idx) => (
                            <div key={idx} className="px-4 py-2.5">
                              <div className="font-mono font-semibold text-red-800">
                                {item.sheetName}
                              </div>
                              <div className="text-slate-600 mt-0.5">{item.details}</div>
                            </div>
                          ))}
                        </div>
                      )}
                    </div>
                  </div>
                )}

              {/* Changed Worksheets */}
              {compatibilityReport && compatibilityReport.changedSheets.length > 0 && (
                <div className="rounded border border-slate-200 bg-white overflow-hidden">
                  <div className="px-4 py-2.5 bg-slate-50 border-b border-slate-200 text-xs font-semibold text-[#0F2544]">
                    Changed Worksheets ({compatibilityReport.changedSheets.length})
                  </div>
                  <div className="divide-y divide-slate-100 text-xs">
                    {compatibilityReport.changedSheets.map((item, idx) => (
                      <div key={idx} className="px-4 py-2.5 flex items-start justify-between gap-2">
                        <div className="space-y-1">
                          <div className="font-mono font-semibold text-[#0F2544]">
                            {item.sheetName}
                          </div>
                          <div className="text-slate-600">{item.details}</div>
                          {item.addedColumns && item.addedColumns.length > 0 && (
                            <div className="text-[11px] text-emerald-700">
                              Added columns: {item.addedColumns.join(', ')}
                            </div>
                          )}
                          {item.removedColumns && item.removedColumns.length > 0 && (
                            <div className="text-[11px] text-red-700">
                              Removed columns: {item.removedColumns.join(', ')}
                            </div>
                          )}
                        </div>
                        <button
                          type="button"
                          onClick={() => {
                            setSelectedSheetName(item.sheetName);
                            setActiveTab('mapping');
                          }}
                          className="text-[11px] font-medium text-[#EA580C] hover:underline shrink-0 cursor-pointer"
                        >
                          Configure
                        </button>
                      </div>
                    ))}
                  </div>
                </div>
              )}

              {/* Code Enhancement Notices */}
              {compatibilityReport && compatibilityReport.codeEnhancementNotices.length > 0 && (
                <div className="rounded border border-slate-200 bg-white overflow-hidden">
                  <div className="px-4 py-2.5 bg-slate-50 border-b border-slate-200 text-xs font-semibold text-[#0F2544]">
                    Preserved GSTN Schedules Requiring Future Code Enhancement (
                    {compatibilityReport.codeEnhancementNotices.length})
                  </div>
                  <div className="divide-y divide-slate-100 text-xs">
                    {compatibilityReport.codeEnhancementNotices.map((notice, idx) => (
                      <div key={idx} className="px-4 py-2 flex items-start justify-between gap-3">
                        <div>
                          <span className="font-mono font-semibold text-slate-800">
                            {notice.sheetName}
                          </span>{' '}
                          <span className="text-slate-500">({notice.label})</span>
                          <div className="text-slate-600 mt-0.5">{notice.reason}</div>
                        </div>
                        <span className="text-[11px] font-mono text-slate-500 whitespace-nowrap">
                          {notice.sampleRowCount} sample row(s) · untouched
                        </span>
                      </div>
                    ))}
                  </div>
                </div>
              )}
            </div>
          ) : (
            /* TAB 2: Worksheet & Column Mapping */
            <div className="grid grid-cols-1 lg:grid-cols-12 gap-4 min-h-[480px]">
              {/* Left Sheet Selector */}
              <div className="lg:col-span-4 rounded border border-slate-200 bg-slate-50/50 flex flex-col overflow-hidden">
                <div className="p-2.5 border-b border-slate-200 bg-white flex flex-wrap gap-1">
                  {(
                    [
                      ['all', `All (${mappingConfig.sheets.length})`],
                      ['mapped', `Mapped (${mappedCount})`],
                      [
                        'unmapped',
                        `New (${mappingConfig.sheets.filter((s) => s.classification === 'unmapped_new').length})`,
                      ],
                      [
                        'unsupported',
                        `Preserved (${mappingConfig.sheets.filter((s) => s.classification === 'unsupported_preserve').length})`,
                      ],
                    ] as const
                  ).map(([key, label]) => (
                    <button
                      key={key}
                      type="button"
                      onClick={() => setSheetFilter(key)}
                      className={`px-2 py-1 rounded text-[11px] font-medium cursor-pointer ${
                        sheetFilter === key
                          ? 'bg-[#0F2544] text-white'
                          : 'bg-slate-100 text-slate-700 hover:bg-slate-200'
                      }`}
                    >
                      {label}
                    </button>
                  ))}
                </div>
                <div className="flex-1 overflow-y-auto divide-y divide-slate-200 max-h-[540px]">
                  {filteredSheets.map((entry) => {
                    const disc = discoveredByName.get(entry.sheetName);
                    const isSelected = entry.sheetName === selectedSheetName;
                    const needsAck =
                      entry.classification === 'unmapped_new' && !entry.acknowledgedByAdmin;
                    const dsDef = entry.datasetKey
                      ? GSTR1_DATASET_REGISTRY[entry.datasetKey]
                      : null;
                    const missingReqCount = dsDef
                      ? dsDef.fields.filter(
                          (f) => f.required && !entry.columnMappings?.[f.fieldKey]
                        ).length
                      : 0;

                    return (
                      <button
                        key={entry.sheetName}
                        type="button"
                        onClick={() => setSelectedSheetName(entry.sheetName)}
                        className={`w-full text-left px-3 py-2.5 transition-colors cursor-pointer ${
                          isSelected
                            ? 'bg-[#0F2544]/5 border-l-4 border-l-[#EA580C]'
                            : 'hover:bg-white border-l-4 border-l-transparent'
                        }`}
                      >
                        <div className="flex items-center justify-between gap-2">
                          <span className="font-mono text-xs font-semibold text-slate-900 truncate">
                            {entry.sheetName}
                          </span>
                          <div className="flex items-center gap-1 shrink-0">
                            {disc && disc.visibility !== 'visible' && (
                              <span
                                title={`Visibility: ${disc.visibility}`}
                                className="inline-flex items-center text-slate-400"
                              >
                                <EyeOff className="h-3 w-3" />
                              </span>
                            )}
                            {needsAck || missingReqCount > 0 ? (
                              <AlertCircle className="h-3.5 w-3.5 text-red-600" />
                            ) : entry.datasetKey ? (
                              <CheckCircle2 className="h-3.5 w-3.5 text-emerald-600" />
                            ) : null}
                          </div>
                        </div>
                        <div className="mt-1 flex flex-wrap items-center gap-1.5 text-[10px]">
                          <span
                            className={`px-1.5 py-0.5 rounded font-medium ${
                              entry.classification === 'unmapped_new'
                                ? needsAck
                                  ? 'bg-red-100 text-red-800'
                                  : 'bg-amber-100 text-amber-800'
                                : entry.classification === 'unsupported_preserve'
                                  ? 'bg-slate-200 text-slate-700'
                                  : 'bg-emerald-100 text-emerald-800'
                            }`}
                          >
                            {entry.classification}
                          </span>
                          {entry.datasetKey && (
                            <span className="font-mono text-blue-800 bg-blue-50 px-1.5 py-0.5 rounded">
                              {entry.datasetKey}
                            </span>
                          )}
                          <span className="text-slate-500">
                            Row {entry.headerRow} · {disc?.sampleRowCount ?? 0} sample
                          </span>
                        </div>
                      </button>
                    );
                  })}
                </div>
              </div>

              {/* Right Sheet Configuration & Column Mapping Pane */}
              <div className="lg:col-span-8 rounded border border-slate-200 bg-white p-4 space-y-4 overflow-y-auto max-h-[590px]">
                {!selectedEntry ? (
                  <div className="p-8 text-center text-xs text-slate-500">
                    Select a worksheet from the list to inspect its structure and configure mappings.
                  </div>
                ) : (
                  <>
                    {/* Sheet Header Metadata */}
                    <div className="border-b border-slate-200 pb-3 flex flex-wrap items-start justify-between gap-3">
                      <div>
                        <h3 className="font-mono text-base font-bold text-[#0F2544]">
                          {selectedEntry.sheetName}
                        </h3>
                        <div className="text-[11px] text-slate-500 mt-0.5 flex flex-wrap gap-x-3 gap-y-1">
                          <span>Visibility: {selectedDiscovered?.visibility || 'visible'}</span>
                          <span>
                            Sample rows:{' '}
                            {activeLivePreview
                              ? activeLivePreview.sampleRowCount
                              : selectedDiscovered?.sampleRowCount ?? 0}
                          </span>
                          <span>
                            Formulas: {selectedDiscovered?.formulaCellCountHeader ?? 0} header /{' '}
                            {selectedDiscovered?.formulaCellCountData ?? 0} data
                          </span>
                          <span>
                            Merged ranges: {selectedDiscovered?.mergedCellRanges.length ?? 0}
                          </span>
                          <span>
                            Validations: {selectedDiscovered?.dataValidationCount ?? 0} std /{' '}
                            {selectedDiscovered?.x14DataValidationCount ?? 0} x14
                          </span>
                        </div>
                      </div>
                    </div>

                    {/* Non-binding suggestion banner for unknown/renamed sheets */}
                    {selectedEntry.classification === 'unmapped_new' &&
                      selectedEntry.suggestedDatasetKey && (
                        <div className="rounded border border-blue-200 bg-blue-50 px-3.5 py-2.5 text-xs text-blue-900 flex items-start justify-between gap-3">
                          <div className="flex items-start gap-2">
                            <Sparkles className="h-4 w-4 text-blue-700 mt-0.5 shrink-0" />
                            <div>
                              <div className="font-semibold">
                                Non-Binding Structure Hint (Never Auto-Applied)
                              </div>
                              <div>
                                Columns resemble{' '}
                                <span className="font-mono font-semibold">
                                  {GSTR1_DATASET_REGISTRY[selectedEntry.suggestedDatasetKey].displayName}
                                </span>{' '}
                                ({Math.round((selectedEntry.suggestedSimilarity || 0) * 100)}%
                                similarity). Change classification to <strong>Required</strong> and
                                explicitly bind it if GSTN renamed this sheet.
                              </div>
                            </div>
                          </div>
                        </div>
                      )}

                    {/* Controls Grid */}
                    <div className="grid grid-cols-1 sm:grid-cols-3 gap-3 text-xs">
                      <div>
                        <label className="block font-medium text-slate-600 mb-1">
                          Worksheet Classification
                        </label>
                        <select
                          value={selectedEntry.classification}
                          onChange={(e) =>
                            handleClassificationChange(
                              selectedEntry.sheetName,
                              e.target.value as Gstr1SheetClassification
                            )
                          }
                          className="w-full rounded border border-slate-300 px-2.5 py-1.5 text-xs bg-white"
                        >
                          {CLASSIFICATION_OPTIONS.map((opt) => (
                            <option key={opt.value} value={opt.value}>
                              {opt.label}
                            </option>
                          ))}
                        </select>
                      </div>

                      <div>
                        <label className="block font-medium text-slate-600 mb-1">
                          Sample-Row Policy
                        </label>
                        <select
                          value={selectedEntry.sampleRowPolicy}
                          disabled={
                            selectedEntry.classification === 'unmapped_new' ||
                            selectedEntry.classification === 'unsupported_preserve'
                          }
                          onChange={(e) =>
                            updateSheetEntry(selectedEntry.sheetName, (prev) => ({
                              ...prev,
                              sampleRowPolicy: e.target.value as Gstr1SampleRowPolicy,
                            }))
                          }
                          className="w-full rounded border border-slate-300 px-2.5 py-1.5 text-xs bg-white disabled:bg-slate-100 disabled:text-slate-500"
                        >
                          {POLICY_OPTIONS.map((opt) => (
                            <option key={opt.value} value={opt.value}>
                              {opt.label}
                            </option>
                          ))}
                        </select>
                      </div>

                      <div>
                        <label className="block font-medium text-slate-600 mb-1">
                          LEGOMARK Dataset Binding
                        </label>
                        <select
                          value={selectedEntry.datasetKey || ''}
                          disabled={
                            selectedEntry.classification === 'unmapped_new' ||
                            selectedEntry.classification === 'unsupported_preserve'
                          }
                          onChange={(e) =>
                            handleDatasetChange(selectedEntry.sheetName, e.target.value)
                          }
                          className="w-full rounded border border-slate-300 px-2.5 py-1.5 text-xs bg-white disabled:bg-slate-100 disabled:text-slate-500"
                        >
                          <option value="">-- Unassigned --</option>
                          {DATASET_LIST.map((ds) => (
                            <option key={ds.datasetKey} value={ds.datasetKey}>
                              {ds.displayName} ({ds.datasetKey})
                            </option>
                          ))}
                        </select>
                      </div>
                    </div>

                    {/* Explicit Admin Acknowledgement for Unmapped / New Worksheet */}
                    {selectedEntry.classification === 'unmapped_new' && (
                      <div className="rounded border border-amber-300 bg-amber-50 p-3.5 text-xs space-y-2">
                        <div className="font-semibold text-amber-900">
                          Mandatory Master Admin Acknowledgement for New Worksheet
                        </div>
                        <p className="text-amber-800">
                          Newly discovered worksheets are never silently ignored or cleared. Either
                          classify and bind this sheet above, or confirm below that it should remain
                          byte-for-byte untouched during GSTR-1 export.
                        </p>
                        <label className="inline-flex items-start gap-2 font-medium text-slate-900 cursor-pointer">
                          <input
                            type="checkbox"
                            checked={Boolean(selectedEntry.acknowledgedByAdmin)}
                            onChange={(e) =>
                              updateSheetEntry(selectedEntry.sheetName, (prev) => ({
                                ...prev,
                                acknowledgedByAdmin: e.target.checked,
                              }))
                            }
                            className="mt-0.5 rounded border-amber-400"
                          />
                          <span>
                            I have reviewed worksheet &quot;{selectedEntry.sheetName}&quot; and
                            confirm it must remain preserved untouched.
                          </span>
                        </label>
                      </div>
                    )}

                    {/* Unsupported explanation */}
                    {selectedEntry.classification === 'unsupported_preserve' &&
                      selectedEntry.enhancementReason && (
                        <div className="rounded border border-slate-200 bg-slate-50 p-3 text-xs text-slate-700">
                          <span className="font-semibold text-slate-900">Preservation Reason: </span>
                          {selectedEntry.enhancementReason}
                        </div>
                      )}

                    {/* Header Row Override & Live Inspection */}
                    <div className="rounded border border-slate-200 bg-slate-50/70 p-3 space-y-2.5 text-xs">
                      <div className="flex flex-wrap items-end justify-between gap-3">
                        <div className="flex items-end gap-2">
                          <div>
                            <label className="block font-medium text-slate-600 mb-1">
                              Header Row Override (1–50)
                            </label>
                            <input
                              type="number"
                              min={1}
                              max={50}
                              value={headerRowDraft}
                              onChange={(e) => setHeaderRowDraft(Number(e.target.value))}
                              className="w-24 rounded border border-slate-300 bg-white px-2.5 py-1.5 text-xs font-mono"
                            />
                          </div>
                          <button
                            type="button"
                            disabled={reInspecting}
                            onClick={() => handleReInspectHeaderRow(false)}
                            className="inline-flex items-center gap-1.5 rounded border border-slate-300 bg-white hover:bg-slate-100 px-3 py-1.5 text-xs font-medium text-[#0F2544] disabled:opacity-50 cursor-pointer"
                          >
                            <RefreshCw
                              className={`h-3.5 w-3.5 ${reInspecting ? 'animate-spin' : ''}`}
                            />
                            Re-Inspect Row
                          </button>
                          {selectedEntry.datasetKey && (
                            <button
                              type="button"
                              disabled={reInspecting}
                              onClick={() => handleReInspectHeaderRow(true)}
                              className="inline-flex items-center gap-1.5 rounded border border-blue-300 bg-blue-50 hover:bg-blue-100 px-3 py-1.5 text-xs font-medium text-blue-900 disabled:opacity-50 cursor-pointer"
                            >
                              Match Exact Aliases on Row {headerRowDraft}
                            </button>
                          )}
                        </div>
                        <span className="text-[11px] text-slate-500">
                          Auto-detected: Row {selectedDiscovered?.detectedHeaderRow ?? 4} (
                          {selectedDiscovered?.headerDetectionConfidence || 'medium'} confidence)
                        </span>
                      </div>

                      {/* Live Column Chips Preview */}
                      <div>
                        <div className="text-[11px] font-medium text-slate-600 mb-1">
                          Discovered Columns on Row {selectedEntry.headerRow} ({activeColumns.length}
                          )
                        </div>
                        {activeColumns.length === 0 ? (
                          <div className="text-[11px] text-amber-700">
                            No non-empty headers found on row {selectedEntry.headerRow}. Try
                            re-inspecting another row.
                          </div>
                        ) : (
                          <div className="flex flex-wrap gap-1.5 max-h-24 overflow-y-auto">
                            {activeColumns.map((c) => (
                              <span
                                key={c.colIndex}
                                title={
                                  c.samplePreview.length > 0
                                    ? `Sample: ${c.samplePreview.join(' | ')}`
                                    : 'No sample text'
                                }
                                className="inline-flex items-center gap-1 px-2 py-0.5 rounded bg-white border border-slate-200 text-[11px]"
                              >
                                <span className="font-mono font-semibold text-[#0F2544]">
                                  {c.colLetter}
                                </span>
                                <span className="text-slate-700 truncate max-w-[180px]">
                                  {c.rawHeader}
                                </span>
                              </span>
                            ))}
                          </div>
                        )}
                      </div>
                    </div>

                    {/* Column-to-Field Mapping Table */}
                    {selectedEntry.datasetKey && (
                      <div className="rounded border border-slate-200 overflow-hidden">
                        <div className="px-3.5 py-2 bg-slate-50 border-b border-slate-200 flex items-center justify-between text-xs">
                          <span className="font-semibold text-[#0F2544]">
                            Column Mapping —{' '}
                            {GSTR1_DATASET_REGISTRY[selectedEntry.datasetKey].displayName}
                          </span>
                          <span className="text-[11px] text-slate-500">
                            Required fields must be mapped explicitly
                          </span>
                        </div>
                        <table className="w-full text-left border-collapse text-xs">
                          <thead>
                            <tr className="bg-slate-50/60 border-b border-slate-200 text-slate-600">
                              <th className="py-2 px-3">LEGOMARK Field</th>
                              <th className="py-2 px-3">Type</th>
                              <th className="py-2 px-3">Workbook Column (Row {selectedEntry.headerRow})</th>
                            </tr>
                          </thead>
                          <tbody className="divide-y divide-slate-100">
                            {GSTR1_DATASET_REGISTRY[selectedEntry.datasetKey].fields.map((field) => {
                              const current = selectedEntry.columnMappings?.[field.fieldKey];
                              const isMissingReq = field.required && !current;
                              return (
                                <tr
                                  key={field.fieldKey}
                                  className={isMissingReq ? 'bg-red-50/50' : ''}
                                >
                                  <td className="py-2 px-3 font-medium text-slate-800">
                                    {field.label}
                                    {field.required ? (
                                      <span className="ml-1.5 text-[10px] font-semibold text-red-700 bg-red-100 px-1.5 py-0.5 rounded">
                                        Required
                                      </span>
                                    ) : (
                                      <span className="ml-1.5 text-[10px] text-slate-500">
                                        Optional
                                      </span>
                                    )}
                                  </td>
                                  <td className="py-2 px-3 font-mono text-[11px] text-slate-500">
                                    {field.valueType}
                                  </td>
                                  <td className="py-2 px-3">
                                    <select
                                      value={current ? String(current.colIndex) : ''}
                                      onChange={(e) =>
                                        handleColumnSelect(
                                          selectedEntry.sheetName,
                                          field.fieldKey,
                                          e.target.value
                                        )
                                      }
                                      className={`w-full rounded border px-2 py-1 text-xs bg-white ${
                                        isMissingReq ? 'border-red-400' : 'border-slate-300'
                                      }`}
                                    >
                                      <option value="">-- Not Mapped --</option>
                                      {activeColumns.map((col) => (
                                        <option key={col.colIndex} value={String(col.colIndex)}>
                                          Col {col.colLetter} — {col.rawHeader}
                                          {col.samplePreview[0]
                                            ? ` (e.g. ${col.samplePreview[0].slice(0, 28)})`
                                            : ''}
                                        </option>
                                      ))}
                                    </select>
                                  </td>
                                </tr>
                              );
                            })}
                          </tbody>
                        </table>
                      </div>
                    )}
                  </>
                )}
              </div>
            </div>
          )}
        </div>

        {/* Footer Action Bar */}
        <div className="px-5 py-3.5 border-t border-slate-200 bg-slate-50 flex flex-wrap items-center justify-between gap-3">
          <div className="text-[11px] text-slate-600">
            Original uploaded <code className="font-mono">.xlsx</code> binary is preserved verbatim;
            unknown sheets stay byte-for-byte untouched.
          </div>
          <div className="flex flex-wrap items-center gap-2">
            <button
              type="button"
              onClick={handleValidateMapping}
              disabled={validating || saving || activating}
              className="inline-flex items-center gap-1.5 rounded border border-slate-300 bg-white hover:bg-slate-100 px-3 py-1.5 text-xs font-medium text-[#0F2544] disabled:opacity-50 cursor-pointer"
            >
              <ShieldCheck className="h-3.5 w-3.5" />
              {validating ? 'Validating...' : 'Validate Mapping'}
            </button>
            <button
              type="button"
              onClick={() => {
                void handleSaveMapping();
              }}
              disabled={saving || activating}
              className="inline-flex items-center gap-1.5 rounded border border-[#0F2544] bg-[#0F2544] hover:bg-[#1a3a68] px-3.5 py-1.5 text-xs font-medium text-white disabled:opacity-50 cursor-pointer"
            >
              <Save className="h-3.5 w-3.5" />
              {saving ? 'Saving...' : 'Save Mapping'}
            </button>
            {template.status !== 'active' && (
              <button
                type="button"
                onClick={handleValidateAndActivate}
                disabled={activating || saving}
                className="inline-flex items-center gap-1.5 rounded bg-[#EA580C] hover:bg-[#C2410C] px-4 py-1.5 text-xs font-semibold text-white disabled:opacity-50 cursor-pointer"
              >
                <CheckCircle2 className="h-3.5 w-3.5" />
                {activating
                  ? 'Activating...'
                  : template.status === 'inactive'
                    ? 'Validate & Rollback to This Version'
                    : 'Validate & Activate Draft'}
              </button>
            )}
          </div>
        </div>
      </div>
    </div>
  );
}
