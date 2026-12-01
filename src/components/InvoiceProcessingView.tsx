import { useCallback, useEffect, useRef, useState, type FormEvent } from 'react';
import {
  AlertCircle,
  CheckCircle2,
  Download,
  Edit3,
  Eye,
  FileSpreadsheet,
  FileText,
  Loader2,
  RotateCw,
  Sparkles,
  Trash2,
  Upload,
} from 'lucide-react';
import {
  apiFetch,
  apiFetchBlob,
  apiUploadWithProgress,
  triggerBlobDownload,
  type UploadProgressInfo,
} from '../lib/api.ts';
import {
  MAX_PDF_UPLOAD_BYTES,
  MAX_PDF_UPLOAD_MB,
  type BulkInvoiceDeleteMode,
  type BulkInvoiceDeleteResult,
  type BusyExportRecord,
  type ClientRecord,
  type CreditDebitNoteRecord,
  type DocumentBatch,
  type DocumentCategory,
  type ExtractedInvoice,
  type ExtractionJobStatus,
  type Gstr1ExportRecord,
  type ReviewStatus,
  type UserRole,
} from '../shared/types.ts';
import { BulkInvoiceDeleteModal } from './BulkInvoiceDeleteModal.tsx';
import { Gstr1ExportModal } from './Gstr1ExportModal.tsx';
import { InvoiceEditorModal } from './InvoiceEditorModal.tsx';
import { NoteEditorModal } from './NoteEditorModal.tsx';
import { ReviewStatusBadge } from './StatusBadge.tsx';

function formatMb(bytes: number): string {
  return `${(bytes / (1024 * 1024)).toFixed(1)} MB`;
}

/**
 * Reads only the first 1024 bytes of a File via Blob.slice() to verify the `%PDF-` signature
 * without loading a 50 MB document into browser memory.
 */
async function validateClientPdfFile(file: File): Promise<string | null> {
  if (file.size === 0) {
    return 'Selected file is empty.';
  }
  if (file.size > MAX_PDF_UPLOAD_BYTES) {
    return `Selected file is ${formatMb(file.size)}. Maximum permitted PDF upload size is ${MAX_PDF_UPLOAD_MB} MB.`;
  }
  try {
    const headerSlice = await file.slice(0, 1024).arrayBuffer();
    const headerText = new TextDecoder('latin1').decode(headerSlice);
    if (!headerText.includes('%PDF-')) {
      return 'Selected file is not a valid PDF document (missing %PDF- file header).';
    }
  } catch {
    return 'Unable to inspect the selected PDF header.';
  }
  return null;
}

interface InvoiceProcessingViewProps {
  token: string;
  userRole?: UserRole;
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

function categoryDisplayLabel(cat: DocumentCategory): string {
  switch (cat) {
    case 'sales':
      return 'Sales Invoice';
    case 'purchase':
      return 'Purchase Invoice';
    case 'credit_note':
      return 'Credit Note';
    case 'debit_note':
      return 'Debit Note';
  }
}

export function InvoiceProcessingView({
  token,
  userRole = 'staff',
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
  const fileInputRef = useRef<HTMLInputElement | null>(null);

  const [batches, setBatches] = useState<DocumentBatch[]>([]);
  const [invoices, setInvoices] = useState<ExtractedInvoice[]>([]);
  const [notes, setNotes] = useState<CreditDebitNoteRecord[]>([]);
  const [exportsList, setExportsList] = useState<BusyExportRecord[]>([]);
  const [gstr1Exports, setGstr1Exports] = useState<Gstr1ExportRecord[]>([]);

  const [loading, setLoading] = useState(false);
  const [uploading, setUploading] = useState(false);
  const [uploadProgress, setUploadProgress] = useState<UploadProgressInfo | null>(null);
  const [retryingBatchId, setRetryingBatchId] = useState<string | null>(null);
  const [exporting, setExporting] = useState(false);
  const [bulkVerifying, setBulkVerifying] = useState(false);
  const [error, setError] = useState('');
  const [notice, setNotice] = useState('');

  // Live PDF extraction progress state
  const [activeJob, setActiveJob] = useState<ExtractionJobStatus | null>(null);
  const pollTimerRef = useRef<number | null>(null);

  const [selectedBatchId, setSelectedBatchId] = useState<string>('all');
  const [statusFilter, setStatusFilter] = useState<'all' | ReviewStatus>('all');
  const [searchTerm, setSearchTerm] = useState('');
  const [editingInvoice, setEditingInvoice] = useState<ExtractedInvoice | null>(null);
  const [editingNote, setEditingNote] = useState<CreditDebitNoteRecord | null>(null);
  const [showGstr1Modal, setShowGstr1Modal] = useState(false);
  const [includeNeedsReviewOnExport, setIncludeNeedsReviewOnExport] = useState(false);

  // Bulk & single invoice deletion state
  const [selectedInvoiceIds, setSelectedInvoiceIds] = useState<string[]>([]);
  const [bulkDeleteModal, setBulkDeleteModal] = useState<{
    initialMode: BulkInvoiceDeleteMode;
    initialBatchId?: string;
    selectedInvoiceIds?: string[];
  } | null>(null);
  const [pendingSingleDeleteInvoice, setPendingSingleDeleteInvoice] =
    useState<ExtractedInvoice | null>(null);
  const [deletingSingleInvoice, setDeletingSingleInvoice] = useState(false);

  const isNoteTab = category === 'credit_note' || category === 'debit_note';
  const expectedNoteType = category === 'debit_note' ? 'Debit Note' : 'Credit Note';

  // Clear invoice selection whenever client, category, or active filters change
  useEffect(() => {
    setSelectedInvoiceIds([]);
  }, [activeClientId, category, selectedBatchId, statusFilter, searchTerm]);

  useEffect(() => {
    if (activeClient) {
      setFy(activeClient.defaultFinancialYear);
      setPeriod(category === 'sales' ? '05/2026' : activeClient.defaultReturnPeriod);
    }
  }, [activeClient?.id]);

  const stopJobPolling = useCallback(() => {
    if (pollTimerRef.current !== null) {
      window.clearInterval(pollTimerRef.current);
      pollTimerRef.current = null;
    }
  }, []);

  useEffect(() => {
    return () => stopJobPolling();
  }, [stopJobPolling]);

  const startJobPolling = useCallback(
    (clientId: string, jobId: string, filename: string, cat: DocumentCategory) => {
      stopJobPolling();
      setActiveJob({
        jobId,
        clientId,
        category: cat,
        filename,
        status: 'uploading',
        stage: 'Uploading PDF & initializing extraction...',
        completedPages: 0,
        totalPages: 0,
        updatedAt: new Date().toISOString(),
      });

      pollTimerRef.current = window.setInterval(async () => {
        try {
          const res = await apiFetch<{ job: ExtractionJobStatus }>(
            `/api/clients/${clientId}/extraction-jobs/${jobId}`,
            token
          );
          setActiveJob(res.job);
          if (res.job.status === 'completed' || res.job.status === 'failed') {
            stopJobPolling();
          }
        } catch {
          // Job may not yet be registered on server in first few ms; keep polling
        }
      }, 900);
    },
    [stopJobPolling, token]
  );

  const loadWorkspaceData = useCallback(async () => {
    if (!activeClientId) return;
    setLoading(true);
    setError('');
    try {
      const [bRes, gRes] = await Promise.all([
        apiFetch<{ batches: DocumentBatch[] }>(`/api/clients/${activeClientId}/batches`, token),
        apiFetch<{ exports: Gstr1ExportRecord[] }>(
          `/api/clients/${activeClientId}/gstr1/exports`,
          token
        ),
      ]);
      setBatches(bRes.batches.filter((b) => b.category === category));
      setGstr1Exports(gRes.exports);

      if (category === 'sales' || category === 'purchase') {
        const [iRes, eRes] = await Promise.all([
          apiFetch<{ invoices: ExtractedInvoice[] }>(
            `/api/clients/${activeClientId}/invoices?category=${category}`,
            token
          ),
          apiFetch<{ exports: BusyExportRecord[] }>(
            `/api/clients/${activeClientId}/exports`,
            token
          ),
        ]);
        setInvoices(iRes.invoices);
        setExportsList(eRes.exports.filter((e) => e.category === category));
      } else {
        const nType = category === 'debit_note' ? 'Debit Note' : 'Credit Note';
        const nRes = await apiFetch<{ notes: CreditDebitNoteRecord[] }>(
          `/api/clients/${activeClientId}/notes?noteType=${encodeURIComponent(nType)}`,
          token
        );
        setNotes(nRes.notes);
      }
    } catch (err) {
      setError(err instanceof Error ? err.message : 'Failed to load client records.');
    } finally {
      setLoading(false);
    }
  }, [activeClientId, category, token]);

  useEffect(() => {
    setSelectedBatchId('all');
    setSelectedFile(null);
    if (fileInputRef.current) fileInputRef.current.value = '';
    loadWorkspaceData();
  }, [loadWorkspaceData]);

  async function handleSelectPdfFile(file: File | null) {
    setError('');
    if (!file) {
      setSelectedFile(null);
      return;
    }
    const validationError = await validateClientPdfFile(file);
    if (validationError) {
      setSelectedFile(null);
      if (fileInputRef.current) fileInputRef.current.value = '';
      setError(validationError);
      return;
    }
    setSelectedFile(file);
  }

  async function handleUploadPdf(e: FormEvent) {
    e.preventDefault();
    if (!activeClientId || !selectedFile || uploading || retryingBatchId) return;
    setError('');
    setNotice('');

    const validationError = await validateClientPdfFile(selectedFile);
    if (validationError) {
      setError(validationError);
      return;
    }

    setUploading(true);
    setUploadProgress({ loaded: 0, total: selectedFile.size, lengthComputable: true });

    const jobId =
      typeof crypto !== 'undefined' && typeof crypto.randomUUID === 'function'
        ? crypto.randomUUID()
        : `job-${Date.now()}-${Math.random().toString(36).slice(2, 8)}`;

    startJobPolling(activeClientId, jobId, selectedFile.name, category);

    try {
      const form = new FormData();
      form.append('file', selectedFile);
      form.append('category', category);
      form.append('financialYear', fy);
      form.append('returnPeriod', period);
      form.append('jobId', jobId);

      const handleProgress = (info: UploadProgressInfo) => {
        setUploadProgress(info);
      };

      if (isNoteTab) {
        const res = await apiUploadWithProgress<{
          batch: DocumentBatch;
          notes: CreditDebitNoteRecord[];
          warnings?: string[];
        }>(`/api/clients/${activeClientId}/notes/upload`, token, form, handleProgress);

        stopJobPolling();
        setUploadProgress(null);
        setActiveJob({
          jobId,
          clientId: activeClientId,
          category,
          filename: res.batch.originalFilename,
          status: 'completed',
          stage: `Completed — ${res.notes.length} ${expectedNoteType}(s) extracted across ${res.batch.pageCount} page(s).`,
          completedPages: res.batch.pageCount,
          totalPages: res.batch.pageCount,
          batchId: res.batch.id,
          extractedCount: res.notes.length,
          updatedAt: new Date().toISOString(),
        });
        setSelectedFile(null);
        if (fileInputRef.current) fileInputRef.current.value = '';
        const warnSuffix =
          res.warnings && res.warnings.length > 0 ? ` (${res.warnings.join(' ')})` : '';
        setNotice(
          `Extracted ${res.notes.length} ${expectedNoteType}(s) across ${res.batch.pageCount} page(s) from ${res.batch.originalFilename}. Review and verify before GSTR-1 export.${warnSuffix}`
        );
      } else {
        const res = await apiUploadWithProgress<{
          batch: DocumentBatch;
          invoices: ExtractedInvoice[];
          warnings?: string[];
        }>(`/api/clients/${activeClientId}/batches/upload`, token, form, handleProgress);

        stopJobPolling();
        setUploadProgress(null);
        const batchChunks = res.batch.chunks;
        setActiveJob({
          jobId,
          clientId: activeClientId,
          category,
          filename: res.batch.originalFilename,
          status: 'completed',
          stage: `Completed — ${res.invoices.length} invoice(s) extracted across ${res.batch.pageCount} page(s).`,
          completedPages: res.batch.pageCount,
          totalPages: res.batch.pageCount,
          totalChunks: batchChunks?.length,
          completedChunks: batchChunks?.filter((c) => c.status === 'completed').length,
          pendingChunks: 0,
          failedChunks: 0,
          chunks: batchChunks,
          batchId: res.batch.id,
          extractedCount: res.invoices.length,
          updatedAt: new Date().toISOString(),
        });
        setSelectedFile(null);
        if (fileInputRef.current) fileInputRef.current.value = '';
        const warnSuffix =
          res.warnings && res.warnings.length > 0 ? ` (${res.warnings.join(' ')})` : '';
        setNotice(
          `Extracted ${res.invoices.length} invoice(s) across ${res.batch.pageCount} page(s) from ${res.batch.originalFilename}. Review and verify before BUSY or GSTR-1 export.${warnSuffix}`
        );
      }
      await loadWorkspaceData();
    } catch (err) {
      stopJobPolling();
      setUploadProgress(null);
      const msg = err instanceof Error ? err.message : 'PDF upload & extraction failed.';
      // Pull final backend job state (including real completed/failed chunk counts) if available
      try {
        const finalJob = await apiFetch<{ job: ExtractionJobStatus }>(
          `/api/clients/${activeClientId}/extraction-jobs/${jobId}`,
          token
        );
        setActiveJob({ ...finalJob.job, status: 'failed', error: msg });
      } catch {
        setActiveJob((prev) =>
          prev
            ? {
                ...prev,
                status: 'failed',
                stage: 'Extraction failed — uploaded PDF and completed chunks preserved for retry.',
                error: msg,
                updatedAt: new Date().toISOString(),
              }
            : null
        );
      }
      setError(msg);
      await loadWorkspaceData();
    } finally {
      setUploading(false);
    }
  }

  async function handleProcessSamplePdf() {
    if (!activeClientId || isNoteTab || uploading || retryingBatchId) return;
    setError('');
    setNotice('');
    setUploading(true);

    const jobId = `sample-${Date.now()}`;
    const sampleFilename =
      category === 'sales' ? 'Sales_Invoices_9826e059.pdf' : 'purchase_invoices_18fe5850.pdf';
    startJobPolling(activeClientId, jobId, sampleFilename, category);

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
          jobId,
        }),
      });
      stopJobPolling();
      setActiveJob({
        jobId,
        clientId: activeClientId,
        category,
        filename: res.batch.originalFilename,
        status: 'completed',
        stage: `Completed — ${res.invoices.length} invoice(s) extracted across ${res.batch.pageCount} page(s).`,
        completedPages: res.batch.pageCount,
        totalPages: res.batch.pageCount,
        batchId: res.batch.id,
        extractedCount: res.invoices.length,
        updatedAt: new Date().toISOString(),
      });
      setPeriod(samplePeriod);
      const warnSuffix =
        res.warnings && res.warnings.length > 0 ? ` (${res.warnings.join(' ')})` : '';
      setNotice(
        `Processed reference ${category.toUpperCase()} PDF (${res.batch.originalFilename}): ${res.invoices.length} invoices across ${res.batch.pageCount} pages.${warnSuffix}`
      );
      await loadWorkspaceData();
    } catch (err) {
      stopJobPolling();
      const msg = err instanceof Error ? err.message : 'Failed to process sample PDF.';
      setActiveJob((prev) =>
        prev ? { ...prev, status: 'failed', stage: 'Extraction failed.', error: msg } : null
      );
      setError(msg);
      await loadWorkspaceData();
    } finally {
      setUploading(false);
    }
  }

  async function handleRetryBatch(batch: DocumentBatch) {
    if (!activeClientId || retryingBatchId || uploading) return;
    setError('');
    setNotice('');
    setRetryingBatchId(batch.id);

    const jobId = `retry-${batch.id}-${Date.now()}`;
    startJobPolling(activeClientId, jobId, batch.originalFilename, batch.category);

    try {
      if (batch.category === 'credit_note' || batch.category === 'debit_note') {
        const res = await apiFetch<{
          batch: DocumentBatch;
          notes: CreditDebitNoteRecord[];
          warnings?: string[];
        }>(`/api/clients/${activeClientId}/notes/batches/${batch.id}/retry`, token, {
          method: 'POST',
          body: JSON.stringify({ jobId }),
        });
        stopJobPolling();
        setActiveJob({
          jobId,
          clientId: activeClientId,
          category: batch.category,
          filename: res.batch.originalFilename,
          status: 'completed',
          stage: `Retry completed — ${res.notes.length} note(s) extracted across ${res.batch.pageCount} page(s).`,
          completedPages: res.batch.pageCount,
          totalPages: res.batch.pageCount,
          batchId: res.batch.id,
          extractedCount: res.notes.length,
          updatedAt: new Date().toISOString(),
        });
        setNotice(
          `Retry succeeded for ${res.batch.originalFilename}: extracted ${res.notes.length} note(s) across ${res.batch.pageCount} page(s).`
        );
      } else {
        const res = await apiFetch<{
          batch: DocumentBatch;
          invoices: ExtractedInvoice[];
          warnings?: string[];
        }>(`/api/clients/${activeClientId}/batches/${batch.id}/retry`, token, {
          method: 'POST',
          body: JSON.stringify({ jobId }),
        });
        stopJobPolling();
        const retriedChunks = res.batch.chunks || [];
        setActiveJob({
          jobId,
          clientId: activeClientId,
          category: batch.category,
          filename: res.batch.originalFilename,
          status: 'completed',
          stage: `Retry completed — ${res.invoices.length} invoice(s) extracted across ${res.batch.pageCount} page(s).`,
          completedPages: res.batch.pageCount,
          totalPages: res.batch.pageCount,
          totalChunks: retriedChunks.length || undefined,
          completedChunks: retriedChunks.filter((c) => c.status === 'completed').length || undefined,
          pendingChunks: 0,
          failedChunks: 0,
          chunks: retriedChunks.length > 0 ? retriedChunks : undefined,
          batchId: res.batch.id,
          extractedCount: res.invoices.length,
          updatedAt: new Date().toISOString(),
        });
        const warnSuffix =
          res.warnings && res.warnings.length > 0 ? ` (${res.warnings.join(' ')})` : '';
        setNotice(
          `Retry succeeded for ${res.batch.originalFilename}: extracted ${res.invoices.length} invoice(s) across ${res.batch.pageCount} page(s).${warnSuffix}`
        );
      }
      await loadWorkspaceData();
    } catch (err) {
      stopJobPolling();
      const msg = err instanceof Error ? err.message : 'Retry extraction failed.';
      try {
        const finalJob = await apiFetch<{ job: ExtractionJobStatus }>(
          `/api/clients/${activeClientId}/extraction-jobs/${jobId}`,
          token
        );
        setActiveJob({ ...finalJob.job, status: 'failed', error: msg });
      } catch {
        setActiveJob((prev) =>
          prev
            ? {
                ...prev,
                status: 'failed',
                stage: 'Retry failed — PDF and completed chunks preserved.',
                error: msg,
                updatedAt: new Date().toISOString(),
              }
            : null
        );
      }
      setError(msg);
      await loadWorkspaceData();
    } finally {
      setRetryingBatchId(null);
    }
  }

  async function handleBulkVerifyClean() {
    if (!activeClientId || bulkVerifying) return;
    setError('');
    setNotice('');
    setBulkVerifying(true);
    try {
      if (isNoteTab) {
        const res = await apiFetch<{ verifiedCount: number }>(
          `/api/clients/${activeClientId}/notes/verify-clean`,
          token,
          {
            method: 'POST',
            body: JSON.stringify({ noteType: expectedNoteType }),
          }
        );
        setNotice(`Marked ${res.verifiedCount} math-valid ${expectedNoteType}(s) as Verified.`);
      } else {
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
      }
      await loadWorkspaceData();
    } catch (err) {
      setError(err instanceof Error ? err.message : 'Bulk verification failed.');
    } finally {
      setBulkVerifying(false);
    }
  }

  function handleDeleteInvoice(inv: ExtractedInvoice) {
    if (!activeClientId) return;
    setPendingSingleDeleteInvoice(inv);
  }

  async function handleConfirmSingleDeleteInvoice() {
    if (!activeClientId || !pendingSingleDeleteInvoice || deletingSingleInvoice) return;
    const inv = pendingSingleDeleteInvoice;
    setDeletingSingleInvoice(true);
    setError('');
    setNotice('');
    try {
      await apiFetch(`/api/clients/${activeClientId}/invoices/${inv.id}`, token, {
        method: 'DELETE',
      });
      setSelectedInvoiceIds((prev) => prev.filter((id) => id !== inv.id));
      setPendingSingleDeleteInvoice(null);
      setNotice(
        `Deleted invoice ${inv.invoiceNumber || inv.id}. Source PDF and batch metadata preserved.`
      );
      await loadWorkspaceData();
    } catch (err) {
      setError(err instanceof Error ? err.message : 'Failed to delete invoice.');
    } finally {
      setDeletingSingleInvoice(false);
    }
  }

  async function handleBulkDeleteCompleted(result: BulkInvoiceDeleteResult) {
    setBulkDeleteModal(null);
    setSelectedInvoiceIds([]);
    setError('');

    const parts: string[] = [
      `Deleted ${result.deletedCount} invoice${result.deletedCount === 1 ? '' : 's'} across ${result.affectedBatchIds.length} batch${result.affectedBatchIds.length === 1 ? '' : 'es'}.`,
      'Original PDFs, batch metadata, and historical exports/reconciliations were preserved.',
    ];
    if (result.failedCount > 0) {
      parts.push(
        `${result.failedCount} item${result.failedCount === 1 ? '' : 's'} could not be deleted (skipped safely).`
      );
    }
    setNotice(parts.join(' '));
    await loadWorkspaceData();
  }

  async function handleDeleteNote(note: CreditDebitNoteRecord) {
    if (!activeClientId) return;
    if (!window.confirm(`Remove ${note.noteType} ${note.noteNumber || note.id}?`)) return;
    try {
      await apiFetch(`/api/clients/${activeClientId}/notes/${note.id}`, token, {
        method: 'DELETE',
      });
      await loadWorkspaceData();
    } catch (err) {
      setError(err instanceof Error ? err.message : 'Failed to delete note.');
    }
  }

  async function handleGenerateBusyExcel() {
    if (!activeClientId || isNoteTab || exporting) return;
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

  async function handleDownloadGstr1Export(exp: Gstr1ExportRecord) {
    if (!activeClientId) return;
    try {
      const blob = await apiFetchBlob(
        `/api/clients/${activeClientId}/gstr1/exports/${exp.id}/download`,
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
          Create or assign a client first before uploading Sales, Purchase, or Credit/Debit Note PDFs.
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

  const filteredNotes = notes.filter((n) => {
    if (selectedBatchId !== 'all' && n.batchId !== selectedBatchId) return false;
    if (statusFilter !== 'all' && n.reviewStatus !== statusFilter) return false;
    if (searchTerm.trim()) {
      const q = searchTerm.toLowerCase();
      const hit =
        n.noteNumber.toLowerCase().includes(q) ||
        n.originalInvoiceNumber.toLowerCase().includes(q) ||
        n.receiverName.toLowerCase().includes(q) ||
        n.receiverGstin.toLowerCase().includes(q);
      if (!hit) return false;
    }
    return true;
  });

  const batchScopedItems = isNoteTab
    ? notes.filter((n) => selectedBatchId === 'all' || n.batchId === selectedBatchId)
    : invoices.filter((i) => selectedBatchId === 'all' || i.batchId === selectedBatchId);

  const errorCount = batchScopedItems.filter((i) => i.reviewStatus === 'Error').length;
  const onHoldCount = batchScopedItems.filter((i) => i.reviewStatus === 'On Hold').length;
  const needsReviewCount = batchScopedItems.filter((i) => i.reviewStatus === 'Needs Review').length;
  const verifiedCount = batchScopedItems.filter((i) => i.reviewStatus === 'Verified').length;

  // Bulk selection strictly scoped to currently visible filteredInvoices
  const filteredInvoiceIdSet = new Set(filteredInvoices.map((i) => i.id));
  const selectedFilteredIds = selectedInvoiceIds.filter((id) => filteredInvoiceIdSet.has(id));
  const selectedFilteredSet = new Set(selectedFilteredIds);
  const allFilteredSelected =
    filteredInvoices.length > 0 && selectedFilteredIds.length === filteredInvoices.length;
  const someFilteredSelected =
    selectedFilteredIds.length > 0 && selectedFilteredIds.length < filteredInvoices.length;

  function toggleSelectAllFiltered() {
    if (allFilteredSelected) {
      setSelectedInvoiceIds([]);
    } else {
      setSelectedInvoiceIds(filteredInvoices.map((inv) => inv.id));
    }
  }

  function toggleSelectInvoice(invoiceId: string) {
    setSelectedInvoiceIds((prev) =>
      prev.includes(invoiceId) ? prev.filter((id) => id !== invoiceId) : [...prev, invoiceId]
    );
  }

  const isExtractingNow = uploading || Boolean(retryingBatchId);
  const uploadPct =
    uploadProgress && uploadProgress.lengthComputable && uploadProgress.total > 0
      ? Math.min(100, Math.round((uploadProgress.loaded / uploadProgress.total) * 100))
      : null;
  const isStillUploadingBytes = Boolean(
    uploading && uploadProgress && uploadPct !== null && uploadPct < 100
  );
  const pageProgressPct =
    activeJob && activeJob.totalPages > 0
      ? Math.min(100, Math.round((activeJob.completedPages / activeJob.totalPages) * 100))
      : activeJob?.status === 'completed'
        ? 100
        : null;

  return (
    <div className="space-y-6">
      {/* Header + Client Selector + GSTR-1 Action */}
      <div className="flex flex-col xl:flex-row xl:items-center xl:justify-between gap-4">
        <div>
          <h1 className="font-display text-2xl font-bold text-[#0F2544]">
            Invoice Processing, BUSY &amp; GSTR-1 Preparation
          </h1>
          <p className="text-sm text-slate-600 mt-0.5">
            Upload scanned Sales, Purchase, Credit Note, or Debit Note PDFs, validate GST math,
            export BUSY registers, or convert verified outward supplies into the official GSTR-1
            Excel template.
          </p>
        </div>

        <div className="flex flex-wrap items-center gap-2.5">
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

          {activeClient && (
            <button
              type="button"
              onClick={() => setShowGstr1Modal(true)}
              className="inline-flex items-center gap-1.5 rounded bg-[#0F2544] hover:bg-[#1a3a68] text-white text-xs font-semibold px-3.5 py-2.5 cursor-pointer whitespace-nowrap"
            >
              <FileSpreadsheet className="h-4 w-4 text-[#F97316]" />
              Convert to GSTR-1 Excel
            </button>
          )}
        </div>
      </div>

      {/* Category Switcher (Sales / Purchase / Credit Notes / Debit Notes) */}
      <div className="inline-flex flex-wrap rounded border border-slate-300 bg-slate-100 p-0.5 gap-0.5">
        {(
          [
            { key: 'sales', label: 'Sales Invoices' },
            { key: 'purchase', label: 'Purchase Invoices' },
            { key: 'credit_note', label: 'Credit Notes (CN)' },
            { key: 'debit_note', label: 'Debit Notes (DN)' },
          ] as Array<{ key: DocumentCategory; label: string }>
        ).map((tab) => (
          <button
            key={tab.key}
            type="button"
            disabled={isExtractingNow}
            onClick={() => setCategory(tab.key)}
            className={`px-3.5 py-1.5 text-xs font-semibold rounded transition-colors cursor-pointer whitespace-nowrap disabled:opacity-60 ${
              category === tab.key
                ? 'bg-[#0F2544] text-white'
                : 'text-slate-700 hover:text-[#0F2544]'
            }`}
          >
            {tab.label}
          </button>
        ))}
      </div>

      {/* Live PDF Upload & Chunk Extraction Progress Loader (Real Backend States Only) */}
      {activeJob && (
        <div
          role="status"
          aria-live="polite"
          className={`rounded border p-4 space-y-2.5 ${
            activeJob.status === 'failed'
              ? 'border-red-200 bg-red-50'
              : activeJob.status === 'completed'
                ? 'border-emerald-200 bg-emerald-50'
                : 'border-blue-200 bg-blue-50/80'
          }`}
        >
          <div className="flex items-center justify-between gap-3">
            <div className="flex items-center gap-2.5 min-w-0">
              {activeJob.status === 'failed' ? (
                <AlertCircle className="h-5 w-5 text-red-700 shrink-0" />
              ) : activeJob.status === 'completed' ? (
                <CheckCircle2 className="h-5 w-5 text-emerald-700 shrink-0" />
              ) : (
                <Loader2 className="h-5 w-5 text-[#0F2544] animate-spin shrink-0" />
              )}
              <div className="min-w-0">
                <div className="text-xs font-semibold text-[#0F2544] truncate">
                  {activeJob.status === 'completed'
                    ? `PDF Extraction Completed — ${activeJob.filename}`
                    : activeJob.status === 'failed'
                      ? `PDF Extraction Failed — ${activeJob.filename}`
                      : isStillUploadingBytes
                        ? `Uploading ${categoryDisplayLabel(activeJob.category)} PDF — ${activeJob.filename}`
                        : `Processing ${categoryDisplayLabel(activeJob.category)} PDF — ${activeJob.filename}`}
                </div>
                <div className="text-xs text-slate-700">
                  {isStillUploadingBytes && uploadProgress
                    ? `Uploading file: ${formatMb(uploadProgress.loaded)} / ${formatMb(uploadProgress.total)} (${uploadPct}%)`
                    : activeJob.stage}
                </div>
              </div>
            </div>
            <div className="flex items-center gap-3 shrink-0">
              {isStillUploadingBytes && uploadPct !== null ? (
                <span className="font-mono text-xs font-semibold text-[#0F2544] tabular-nums">
                  {uploadPct}% uploaded
                </span>
              ) : activeJob.totalPages > 0 ? (
                <span className="font-mono text-xs font-semibold text-[#0F2544] tabular-nums">
                  {activeJob.completedPages} / {activeJob.totalPages} pages
                </span>
              ) : null}
              {(activeJob.status === 'completed' || activeJob.status === 'failed') && (
                <button
                  type="button"
                  onClick={() => setActiveJob(null)}
                  className="text-xs text-slate-500 hover:text-slate-800 underline cursor-pointer"
                >
                  Dismiss
                </button>
              )}
            </div>
          </div>

          {/* Real Progress Bar (no fake percentages) */}
          {activeJob.status !== 'failed' && (
            <div className="w-full h-2 rounded-full bg-white/80 overflow-hidden border border-slate-200">
              {isStillUploadingBytes && uploadPct !== null ? (
                <div
                  className="h-full bg-[#0F2544] transition-all duration-200"
                  style={{ width: `${uploadPct}%` }}
                />
              ) : pageProgressPct !== null ? (
                <div
                  className={`h-full transition-all duration-300 ${
                    activeJob.status === 'completed' ? 'bg-emerald-600' : 'bg-[#EA580C]'
                  }`}
                  style={{ width: `${pageProgressPct}%` }}
                />
              ) : (
                <div className="h-full w-1/3 bg-[#EA580C]/80 animate-pulse" />
              )}
            </div>
          )}

          {/* Real Chunk Status Summary (Completed / Pending / Failed) */}
          {activeJob.totalChunks !== undefined && activeJob.totalChunks > 0 && (
            <div className="space-y-1.5 pt-1">
              <div className="flex flex-wrap items-center gap-3 text-[11px] font-mono tabular-nums">
                <span className="text-emerald-700 font-semibold">
                  Completed Chunks: {activeJob.completedChunks ?? 0}/{activeJob.totalChunks}
                </span>
                <span className="text-slate-600">
                  Pending: {activeJob.pendingChunks ?? 0}
                </span>
                <span
                  className={
                    (activeJob.failedChunks ?? 0) > 0
                      ? 'text-red-700 font-semibold'
                      : 'text-slate-500'
                  }
                >
                  Failed: {activeJob.failedChunks ?? 0}
                </span>
                {activeJob.currentPageRange && activeJob.status === 'extracting' && (
                  <span className="text-[#0F2544] font-semibold">
                    Active Range: Pages {activeJob.currentPageRange}
                  </span>
                )}
              </div>
              {activeJob.chunks && activeJob.chunks.length > 0 && (
                <div className="flex flex-wrap gap-1">
                  {activeJob.chunks.map((c) => (
                    <span
                      key={c.chunkIndex}
                      title={
                        c.errorMessage
                          ? `Pages ${c.pageStart}–${c.pageEnd}: ${c.errorMessage}`
                          : `Pages ${c.pageStart}–${c.pageEnd}: ${c.status}`
                      }
                      className={`rounded border px-1.5 py-0.5 font-mono text-[10px] tabular-nums ${
                        c.status === 'completed'
                          ? 'border-emerald-200 bg-emerald-100 text-emerald-800'
                          : c.status === 'failed'
                            ? 'border-red-300 bg-red-100 text-red-800 font-semibold'
                            : c.status === 'processing'
                              ? 'border-orange-300 bg-orange-100 text-[#0F2544] font-semibold'
                              : 'border-slate-200 bg-white text-slate-500'
                      }`}
                    >
                      Pg {c.pageStart}–{c.pageEnd}
                    </span>
                  ))}
                </div>
              )}
            </div>
          )}

          {activeJob.status === 'failed' && activeJob.error && (
            <div className="text-xs text-red-700">{activeJob.error}</div>
          )}
        </div>
      )}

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
          <div>
            <h2 className="font-display text-base font-semibold text-[#0F2544]">
              {category === 'sales'
                ? 'Upload Combined Sales PDF'
                : category === 'purchase'
                  ? 'Upload Combined Purchase PDF'
                  : category === 'credit_note'
                    ? 'Upload Credit Note PDF'
                    : 'Upload Debit Note PDF'}
            </h2>
            {isNoteTab && (
              <p className="text-xs text-slate-500 mt-0.5">
                Stored as separate {expectedNoteType} transaction records (never mixed into normal
                sales invoices) and mapped to GSTR-1 CDNR / CDNUR worksheets.
              </p>
            )}
          </div>
          {!isNoteTab && (
            <button
              type="button"
              disabled={isExtractingNow}
              onClick={handleProcessSamplePdf}
              className="inline-flex items-center gap-1.5 rounded border border-slate-300 bg-slate-50 hover:bg-slate-100 px-3 py-1.5 text-xs font-medium text-[#0F2544] disabled:opacity-50 cursor-pointer whitespace-nowrap"
            >
              <Sparkles className="h-3.5 w-3.5 text-[#EA580C]" />
              Process Attached {category === 'sales' ? 'Sales' : 'Purchase'} Sample PDF
            </button>
          )}
        </div>

        <form onSubmit={handleUploadPdf} className="grid grid-cols-1 md:grid-cols-12 gap-3 items-end">
          <div className="md:col-span-5">
            <label className="block text-xs font-medium text-slate-600 mb-1">
              Scanned {categoryDisplayLabel(category)} PDF (.pdf · max {MAX_PDF_UPLOAD_MB} MB)
            </label>
            <input
              ref={fileInputRef}
              type="file"
              disabled={isExtractingNow}
              accept="application/pdf,.pdf"
              onChange={(e) => {
                void handleSelectPdfFile(e.target.files?.[0] || null);
              }}
              className="w-full rounded border border-slate-300 px-3 py-1.5 text-sm file:mr-3 file:rounded file:border-0 file:bg-slate-100 file:px-3 file:py-1 file:text-xs file:font-medium file:text-slate-700 disabled:opacity-50"
            />
            {selectedFile && (
              <div className="text-[11px] text-slate-500 mt-1 font-mono tabular-nums">
                Selected: {selectedFile.name} ({formatMb(selectedFile.size)})
              </div>
            )}
          </div>
          <div className="md:col-span-2">
            <label className="block text-xs font-medium text-slate-600 mb-1">Financial Year</label>
            <select
              value={fy}
              disabled={isExtractingNow}
              onChange={(e) => setFy(e.target.value)}
              className="w-full rounded border border-slate-300 bg-white px-3 py-2 text-sm disabled:opacity-50"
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
              disabled={isExtractingNow}
              onChange={(e) => setPeriod(e.target.value)}
              className="w-full rounded border border-slate-300 bg-white px-3 py-2 text-sm font-mono disabled:opacity-50"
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
              disabled={!selectedFile || isExtractingNow}
              className="w-full inline-flex items-center justify-center gap-2 rounded bg-[#EA580C] hover:bg-[#C2410C] disabled:opacity-50 text-white text-sm font-medium px-4 py-2 transition-colors cursor-pointer"
            >
              {uploading ? (
                <Loader2 className="h-4 w-4 animate-spin" />
              ) : (
                <Upload className="h-4 w-4" />
              )}
              {uploading
                ? `Extracting ${categoryDisplayLabel(category)}s...`
                : isNoteTab
                  ? `Extract ${expectedNoteType} PDF`
                  : 'Extract & Validate PDF'}
            </button>
          </div>
        </form>
      </div>

      {/* Document Batches Table */}
      {batches.length > 0 && (
        <div className="rounded border border-slate-200 bg-white overflow-x-auto">
          <div className="px-5 py-3 border-b border-slate-200 flex items-center justify-between">
            <h2 className="font-display text-sm font-semibold text-[#0F2544]">
              Uploaded {categoryDisplayLabel(category)} PDF Batches ({batches.length})
            </h2>
          </div>
          <table className="w-full text-left border-collapse text-xs">
            <thead>
              <tr className="bg-slate-50 border-b border-slate-200 text-slate-600">
                <th className="py-2.5 px-4">File Name</th>
                <th className="py-2.5 px-4">Period</th>
                <th className="py-2.5 px-4 text-right">Pages</th>
                <th className="py-2.5 px-4 text-right">{isNoteTab ? 'Notes' : 'Invoices'}</th>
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
                          : b.processingStage || 'Processing'}
                    </span>
                    {b.chunks && b.chunks.length > 1 && (
                      <div className="text-[11px] font-mono text-slate-500 mt-0.5 tabular-nums">
                        Chunks: {b.chunks.filter((c) => c.status === 'completed').length}/
                        {b.chunks.length} completed
                        {b.chunks.some((c) => c.status === 'failed') &&
                          ` · ${b.chunks.filter((c) => c.status === 'failed').length} failed`}
                        {b.chunks.some((c) => c.status === 'pending' || c.status === 'processing') &&
                          ` · ${b.chunks.filter((c) => c.status === 'pending' || c.status === 'processing').length} pending`}
                      </div>
                    )}
                  </td>
                  <td className="py-2.5 px-4 text-right space-x-2 whitespace-nowrap">
                    {b.status === 'failed' && (
                      <button
                        type="button"
                        disabled={isExtractingNow}
                        onClick={() => handleRetryBatch(b)}
                        className="inline-flex items-center gap-1 rounded bg-[#EA580C] hover:bg-[#C2410C] disabled:opacity-50 text-white px-2.5 py-1 text-xs font-medium cursor-pointer"
                      >
                        <RotateCw
                          className={`h-3 w-3 ${retryingBatchId === b.id ? 'animate-spin' : ''}`}
                        />
                        {retryingBatchId === b.id
                          ? 'Retrying...'
                          : b.chunks?.some((c) => c.status === 'completed')
                            ? 'Retry Failed Chunks'
                            : 'Retry'}
                      </button>
                    )}
                    <button
                      type="button"
                      onClick={() => setSelectedBatchId(selectedBatchId === b.id ? 'all' : b.id)}
                      className="text-[#0F2544] font-medium hover:underline cursor-pointer"
                    >
                      {selectedBatchId === b.id ? 'Show All' : 'Filter Batch'}
                    </button>
                    {!isNoteTab && b.invoiceCount > 0 && (
                      <>
                        <button
                          type="button"
                          onClick={() =>
                            setBulkDeleteModal({
                              initialMode: 'batch_verified',
                              initialBatchId: b.id,
                            })
                          }
                          className="text-slate-600 hover:text-red-700 font-medium hover:underline cursor-pointer"
                          title="Delete Verified/processed invoices in this batch (preserves PDF and batch metadata)"
                        >
                          Clear Verified
                        </button>
                        <button
                          type="button"
                          onClick={() =>
                            setBulkDeleteModal({
                              initialMode: 'batch_all',
                              initialBatchId: b.id,
                            })
                          }
                          className="text-red-600 hover:text-red-800 font-medium hover:underline cursor-pointer"
                          title="Delete all invoices in this batch (preserves PDF and batch metadata)"
                        >
                          Clear Batch
                        </button>
                      </>
                    )}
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

      {/* Records Review & Export Bar */}
      <div className="rounded border border-slate-200 bg-white">
        <div className="p-4 border-b border-slate-200 flex flex-col lg:flex-row lg:items-center lg:justify-between gap-3">
          <div className="flex flex-wrap items-center gap-2">
            <input
              type="text"
              value={searchTerm}
              onChange={(e) => setSearchTerm(e.target.value)}
              placeholder={
                isNoteTab
                  ? 'Search note no, orig invoice, party, GSTIN...'
                  : 'Search invoice no, party, GSTIN...'
              }
              className="rounded border border-slate-300 px-3 py-1.5 text-xs w-60 focus:border-[#0F2544] focus:outline-none"
            />
            <select
              value={selectedBatchId}
              onChange={(e) => setSelectedBatchId(e.target.value)}
              className="rounded border border-slate-300 bg-white px-2.5 py-1.5 text-xs"
            >
              <option value="all">
                All Batches ({isNoteTab ? notes.length : invoices.length})
              </option>
              {batches.map((b) => (
                <option key={b.id} value={b.id}>
                  {b.originalFilename} ({b.returnPeriod})
                </option>
              ))}
            </select>
            <div className="inline-flex rounded border border-slate-200 bg-slate-50 p-0.5 text-xs">
              {(['all', 'Verified', 'Needs Review', 'On Hold', 'Error'] as const).map((st) => (
                <button
                  key={st}
                  type="button"
                  onClick={() => setStatusFilter(st)}
                  className={`px-2.5 py-1 rounded font-medium cursor-pointer whitespace-nowrap ${
                    statusFilter === st ? 'bg-white text-[#0F2544] shadow-xs' : 'text-slate-600'
                  }`}
                >
                  {st === 'all' ? `All (${batchScopedItems.length})` : st}
                </button>
              ))}
            </div>
          </div>

          <div className="flex flex-wrap items-center gap-2.5">
            {needsReviewCount > 0 && (
              <button
                type="button"
                disabled={bulkVerifying}
                onClick={handleBulkVerifyClean}
                className="inline-flex items-center gap-1.5 rounded border border-[#0F2544] px-3 py-1.5 text-xs font-medium text-[#0F2544] hover:bg-slate-50 disabled:opacity-50 cursor-pointer whitespace-nowrap"
              >
                {bulkVerifying && <Loader2 className="h-3.5 w-3.5 animate-spin" />}
                {bulkVerifying ? 'Verifying...' : `Verify ${needsReviewCount} Math-Valid`}
              </button>
            )}
            {!isNoteTab && (
              <>
                {(invoices.length > 0 || batches.length > 0) && (
                  <button
                    type="button"
                    onClick={() =>
                      setBulkDeleteModal({
                        initialMode:
                          selectedBatchId !== 'all' ? 'batch_verified' : 'batches_verified',
                        initialBatchId: selectedBatchId !== 'all' ? selectedBatchId : undefined,
                      })
                    }
                    className="inline-flex items-center gap-1.5 rounded border border-red-200 bg-white hover:bg-red-50 px-3 py-1.5 text-xs font-medium text-red-700 cursor-pointer whitespace-nowrap"
                  >
                    <Trash2 className="h-3.5 w-3.5" />
                    Delete Processed Data
                  </button>
                )}
                <label className="inline-flex items-center gap-1.5 text-xs text-slate-600 cursor-pointer">
                  <input
                    type="checkbox"
                    checked={includeNeedsReviewOnExport}
                    onChange={(e) => setIncludeNeedsReviewOnExport(e.target.checked)}
                    className="rounded border-slate-300"
                  />
                  Include &quot;Needs Review&quot;
                </label>
                <button
                  type="button"
                  disabled={
                    exporting ||
                    batchScopedItems.length === 0 ||
                    errorCount > 0 ||
                    onHoldCount > 0
                  }
                  onClick={handleGenerateBusyExcel}
                  title={
                    onHoldCount > 0
                      ? 'Resolve On Hold invoices before generating BUSY Excel'
                      : errorCount > 0
                        ? 'Resolve critical errors before generating BUSY Excel'
                        : 'Generate BUSY-compatible Excel'
                  }
                  className="inline-flex items-center gap-1.5 rounded bg-[#EA580C] hover:bg-[#C2410C] disabled:opacity-50 text-white text-xs font-medium px-3.5 py-2 cursor-pointer whitespace-nowrap"
                >
                  {exporting ? (
                    <Loader2 className="h-4 w-4 animate-spin" />
                  ) : (
                    <FileSpreadsheet className="h-4 w-4" />
                  )}
                  {exporting
                    ? `Generating BUSY ${category === 'sales' ? 'Sales' : 'Purchase'} Excel...`
                    : `Export BUSY ${category === 'sales' ? 'Sales' : 'Purchase'} Excel`}
                </button>
              </>
            )}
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
            On Hold:{' '}
            <strong className={onHoldCount > 0 ? 'text-slate-900' : 'text-slate-600'}>
              {onHoldCount}
            </strong>
          </span>
          <span>
            Errors:{' '}
            <strong className={errorCount > 0 ? 'text-red-700' : 'text-slate-700'}>
              {errorCount}
            </strong>
          </span>
          {(errorCount > 0 || onHoldCount > 0) && (
            <span className="text-red-700 font-medium">
              Resolve {errorCount > 0 ? `${errorCount} critical error(s)` : ''}
              {errorCount > 0 && onHoldCount > 0 ? ' and ' : ''}
              {onHoldCount > 0 ? `${onHoldCount} held invoice(s)` : ''} before final export.
            </span>
          )}
        </div>

        {/* Contextual Bulk Selection Bar — shown only when 1+ invoice rows are selected */}
        {!isNoteTab && selectedFilteredIds.length > 0 && (
          <div className="px-4 py-2.5 bg-[#0F2544] text-white border-b border-slate-200 flex flex-wrap items-center justify-between gap-3 text-xs">
            <div className="flex flex-wrap items-center gap-3 tabular-nums">
              <span className="font-semibold">
                {selectedFilteredIds.length} of {filteredInvoices.length} invoice
                {filteredInvoices.length === 1 ? '' : 's'} selected
              </span>
              {!allFilteredSelected && (
                <button
                  type="button"
                  onClick={() => setSelectedInvoiceIds(filteredInvoices.map((i) => i.id))}
                  className="text-orange-300 hover:text-orange-200 font-medium underline cursor-pointer"
                >
                  Select All Filtered ({filteredInvoices.length})
                </button>
              )}
              <button
                type="button"
                onClick={() => setSelectedInvoiceIds([])}
                className="text-slate-300 hover:text-white underline cursor-pointer"
              >
                Deselect All
              </button>
            </div>

            <button
              type="button"
              onClick={() =>
                setBulkDeleteModal({
                  initialMode: 'selected_ids',
                  selectedInvoiceIds: selectedFilteredIds,
                })
              }
              className="inline-flex items-center gap-1.5 rounded bg-red-600 hover:bg-red-700 text-white px-3 py-1.5 text-xs font-semibold cursor-pointer whitespace-nowrap"
            >
              <Trash2 className="h-3.5 w-3.5" />
              Delete Selected ({selectedFilteredIds.length})
            </button>
          </div>
        )}

        {loading ? (
          <div className="p-8 text-center text-sm text-slate-500">Loading records...</div>
        ) : isNoteTab ? (
          filteredNotes.length === 0 ? (
            <div className="p-10 text-center text-sm text-slate-500">
              No {expectedNoteType}s found for the current filter. Upload a {expectedNoteType} PDF
              above to extract records.
            </div>
          ) : (
            <div className="overflow-x-auto">
              <table className="w-full text-left border-collapse text-xs">
                <thead>
                  <tr className="border-b border-slate-200 bg-slate-50 text-slate-600 font-semibold">
                    <th className="py-2.5 px-3">Pg</th>
                    <th className="py-2.5 px-3">Note No</th>
                    <th className="py-2.5 px-3">Note Date</th>
                    <th className="py-2.5 px-3">Orig. Inv Ref</th>
                    <th className="py-2.5 px-3">Recipient</th>
                    <th className="py-2.5 px-3">GSTIN</th>
                    <th className="py-2.5 px-3">POS</th>
                    <th className="py-2.5 px-3 text-right">Taxable</th>
                    <th className="py-2.5 px-3 text-right">Note Value</th>
                    <th className="py-2.5 px-3">Status</th>
                    <th className="py-2.5 px-3 text-right">Actions</th>
                  </tr>
                </thead>
                <tbody className="divide-y divide-slate-100">
                  {filteredNotes.map((n) => (
                    <tr key={n.id} className="hover:bg-slate-50">
                      <td className="py-2.5 px-3 font-mono text-slate-500 tabular-nums">
                        {n.pageStart}
                        {n.pageEnd !== n.pageStart ? `-${n.pageEnd}` : ''}
                      </td>
                      <td className="py-2.5 px-3 font-mono font-medium text-[#0F2544]">
                        {n.noteNumber || '—'}
                      </td>
                      <td className="py-2.5 px-3 font-mono text-slate-700 tabular-nums">
                        {n.noteDate || '—'}
                      </td>
                      <td className="py-2.5 px-3 font-mono text-slate-600">
                        {n.originalInvoiceNumber || '—'}
                      </td>
                      <td className="py-2.5 px-3 text-slate-900 max-w-[160px] truncate">
                        {n.receiverName || '—'}
                      </td>
                      <td className="py-2.5 px-3 font-mono text-slate-700 tabular-nums">
                        {n.receiverGstin || 'Unregistered'}
                      </td>
                      <td className="py-2.5 px-3 text-slate-700 max-w-[120px] truncate">
                        {n.placeOfSupply || '—'}
                      </td>
                      <td className="py-2.5 px-3 font-mono text-right tabular-nums">
                        {n.computedTaxableTotal}
                      </td>
                      <td className="py-2.5 px-3 font-mono font-semibold text-right text-[#0F2544] tabular-nums">
                        {n.computedNoteTotal}
                      </td>
                      <td className="py-2.5 px-3">
                        <ReviewStatusBadge status={n.reviewStatus} />
                      </td>
                      <td className="py-2.5 px-3 text-right whitespace-nowrap">
                        <button
                          type="button"
                          onClick={() => setEditingNote(n)}
                          className="inline-flex items-center gap-1 text-[#0F2544] hover:text-[#EA580C] font-medium mr-2 cursor-pointer"
                        >
                          <Edit3 className="h-3.5 w-3.5" /> Review
                        </button>
                        <button
                          type="button"
                          onClick={() => handleDeleteNote(n)}
                          className="text-slate-400 hover:text-red-600 cursor-pointer"
                          title="Delete note"
                        >
                          <Trash2 className="h-3.5 w-3.5" />
                        </button>
                      </td>
                    </tr>
                  ))}
                </tbody>
              </table>
            </div>
          )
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
                  <th className="py-2.5 pl-3 pr-2 w-8">
                    <input
                      ref={(el) => {
                        if (el) el.indeterminate = someFilteredSelected;
                      }}
                      type="checkbox"
                      checked={allFilteredSelected}
                      onChange={toggleSelectAllFiltered}
                      aria-label={
                        allFilteredSelected
                          ? 'Deselect all filtered invoices'
                          : 'Select all filtered invoices'
                      }
                      title={
                        allFilteredSelected
                          ? 'Deselect all filtered invoices'
                          : `Select all ${filteredInvoices.length} filtered invoice(s)`
                      }
                      className="rounded border-slate-300 text-[#EA580C] focus:ring-[#EA580C] cursor-pointer"
                    />
                  </th>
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
                  const isSelected = selectedFilteredSet.has(inv.id);
                  return (
                    <tr
                      key={inv.id}
                      className={isSelected ? 'bg-orange-50/50 hover:bg-orange-50/80' : 'hover:bg-slate-50'}
                    >
                      <td className="py-2.5 pl-3 pr-2 w-8">
                        <input
                          type="checkbox"
                          checked={isSelected}
                          onChange={() => toggleSelectInvoice(inv.id)}
                          aria-label={`Select invoice ${inv.invoiceNumber || inv.id}`}
                          className="rounded border-slate-300 text-[#EA580C] focus:ring-[#EA580C] cursor-pointer"
                        />
                      </td>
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

      {/* Generated GSTR-1 Export History */}
      {gstr1Exports.length > 0 && (
        <div className="rounded border border-slate-200 bg-white overflow-x-auto">
          <div className="px-5 py-3 border-b border-slate-200 flex items-center justify-between">
            <h2 className="font-display text-sm font-semibold text-[#0F2544]">
              Generated GSTR-1 Workbooks ({gstr1Exports.length})
            </h2>
            <span className="text-[11px] text-slate-500">
              Archived snapshots based on the official template version active at generation time
            </span>
          </div>
          <table className="w-full text-left border-collapse text-xs">
            <thead>
              <tr className="bg-slate-50 border-b border-slate-200 text-slate-600">
                <th className="py-2.5 px-4">Filename</th>
                <th className="py-2.5 px-4">Period</th>
                <th className="py-2.5 px-4">Template</th>
                <th className="py-2.5 px-4 text-right">Invoices / Notes</th>
                <th className="py-2.5 px-4 text-right">Net Taxable</th>
                <th className="py-2.5 px-4">Created</th>
                <th className="py-2.5 px-4 text-right">Download</th>
              </tr>
            </thead>
            <tbody className="divide-y divide-slate-100">
              {gstr1Exports.map((exp) => (
                <tr key={exp.id} className="hover:bg-slate-50">
                  <td className="py-2.5 px-4 font-mono text-slate-900">{exp.filename}</td>
                  <td className="py-2.5 px-4 font-mono text-slate-600">
                    {exp.returnPeriod} ({exp.financialYear})
                  </td>
                  <td className="py-2.5 px-4 font-mono text-[#0F2544] font-medium">
                    {exp.templateVersion}
                  </td>
                  <td className="py-2.5 px-4 font-mono text-right tabular-nums">
                    {exp.summary.includedInvoices} inv / {exp.summary.includedNotes} notes
                  </td>
                  <td className="py-2.5 px-4 font-mono text-right tabular-nums">
                    ₹{exp.summary.totalTaxableValue}
                  </td>
                  <td className="py-2.5 px-4 font-mono text-slate-500">
                    {new Date(exp.createdAt).toLocaleString()}
                  </td>
                  <td className="py-2.5 px-4 text-right">
                    <button
                      type="button"
                      onClick={() => handleDownloadGstr1Export(exp)}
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

      {/* BUSY Export History */}
      {!isNoteTab && exportsList.length > 0 && (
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

      {editingNote && (
        <NoteEditorModal
          token={token}
          note={editingNote}
          onClose={() => setEditingNote(null)}
          onSaved={async () => {
            setEditingNote(null);
            await loadWorkspaceData();
          }}
        />
      )}

      {showGstr1Modal && activeClient && (
        <Gstr1ExportModal
          token={token}
          client={activeClient}
          defaultFy={fy}
          defaultPeriod={period}
          onClose={() => setShowGstr1Modal(false)}
          onExported={async (record) => {
            setShowGstr1Modal(false);
            setNotice(
              `Generated GSTR-1 Excel (${record.filename}) using official template ${record.templateVersion} with ${record.summary.includedInvoices} verified sales invoice(s) and ${record.summary.includedNotes} verified credit/debit note(s).`
            );
            await loadWorkspaceData();
          }}
        />
      )}

      {bulkDeleteModal && activeClient && !isNoteTab && (
        <BulkInvoiceDeleteModal
          token={token}
          client={activeClient}
          userRole={userRole}
          activeCategory={category === 'purchase' ? 'purchase' : 'sales'}
          batches={batches}
          initialMode={bulkDeleteModal.initialMode}
          selectedInvoiceIds={bulkDeleteModal.selectedInvoiceIds}
          initialBatchId={bulkDeleteModal.initialBatchId}
          onClose={() => setBulkDeleteModal(null)}
          onDeleted={handleBulkDeleteCompleted}
        />
      )}

      {pendingSingleDeleteInvoice && (
        <div
          className="fixed inset-0 z-50 bg-slate-900/60 flex items-center justify-center p-4"
          role="dialog"
          aria-modal="true"
          aria-labelledby="single-delete-invoice-title"
        >
          <div className="bg-white rounded-md border border-slate-200 shadow-xl w-full max-w-md overflow-hidden">
            <div className="bg-[#0F2544] text-white px-5 py-3.5 flex items-center gap-2.5">
              <Trash2 className="h-4 w-4 text-orange-400 shrink-0" />
              <h3 id="single-delete-invoice-title" className="font-display text-sm font-semibold">
                Delete Invoice Record
              </h3>
            </div>
            <div className="p-5 space-y-3 text-xs text-slate-700">
              <p>
                Remove invoice{' '}
                <strong className="font-mono text-[#0F2544]">
                  {pendingSingleDeleteInvoice.invoiceNumber || pendingSingleDeleteInvoice.id}
                </strong>{' '}
                (status: <strong>{pendingSingleDeleteInvoice.reviewStatus}</strong>)?
              </p>
              <p className="text-slate-500 leading-relaxed">
                The original uploaded PDF, batch metadata, and historical BUSY / GSTR-1 / IMS
                records will remain intact.
              </p>
            </div>
            <div className="px-5 py-3 bg-slate-50 border-t border-slate-200 flex items-center justify-end gap-2.5">
              <button
                type="button"
                disabled={deletingSingleInvoice}
                onClick={() => setPendingSingleDeleteInvoice(null)}
                className="rounded border border-slate-300 bg-white hover:bg-slate-50 disabled:opacity-50 px-3.5 py-1.5 text-xs font-medium text-slate-700 cursor-pointer"
              >
                Cancel
              </button>
              <button
                type="button"
                disabled={deletingSingleInvoice}
                onClick={handleConfirmSingleDeleteInvoice}
                className="inline-flex items-center gap-1.5 rounded bg-red-600 hover:bg-red-700 disabled:opacity-50 text-white px-3.5 py-1.5 text-xs font-semibold cursor-pointer"
              >
                {deletingSingleInvoice && <Loader2 className="h-3.5 w-3.5 animate-spin" />}
                {deletingSingleInvoice ? 'Deleting...' : 'Delete Invoice'}
              </button>
            </div>
          </div>
        </div>
      )}
    </div>
  );
}
