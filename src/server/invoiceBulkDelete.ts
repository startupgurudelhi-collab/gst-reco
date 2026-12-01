import type {
  BulkDeleteAffectedBatchSummary,
  BulkDeleteCategoryScope,
  BulkDeleteDependencyWarning,
  BulkDeleteFailureItem,
  BulkInvoiceDeleteMode,
  BulkInvoiceDeletePreviewResponse,
  BulkInvoiceDeleteRequest,
  BulkInvoiceDeleteResult,
  DocumentCategory,
  ExtractedInvoice,
  ReviewStatus,
  UserRole,
} from '../shared/types.ts';
import { detectDuplicatesInList, normalizeInvoiceNumber } from '../shared/gstValidator.ts';
import type { DatabaseState } from './storage.ts';

export const HIGH_LEVEL_DELETE_CONFIRMATION_TEXT = 'DELETE ALL';
const MAX_SELECTED_INVOICE_IDS = 5000;
const MAX_SELECTED_BATCH_IDS = 500;
const IDEMPOTENCY_TTL_MS = 5 * 60 * 1000;

const VALID_MODES = new Set<BulkInvoiceDeleteMode>([
  'selected_ids',
  'batch_verified',
  'batches_verified',
  'batch_all',
  'client_all',
]);

const VALID_CATEGORY_SCOPES = new Set<BulkDeleteCategoryScope>(['sales', 'purchase', 'all']);

export class BulkDeleteHttpError extends Error {
  status: number;
  constructor(status: number, message: string) {
    super(message);
    this.status = status;
  }
}

interface IdempotencyEntry {
  createdAt: number;
  result: BulkInvoiceDeleteResult;
}

const inFlightClientLocks = new Set<string>();
const idempotencyCache = new Map<string, IdempotencyEntry>();

function pruneIdempotencyCache(): void {
  const now = Date.now();
  for (const [key, entry] of idempotencyCache.entries()) {
    if (now - entry.createdAt > IDEMPOTENCY_TTL_MS) {
      idempotencyCache.delete(key);
    }
  }
}

export function getCachedIdempotentBulkDelete(
  userId: string,
  clientId: string,
  requestId?: string
): BulkInvoiceDeleteResult | null {
  if (!requestId) return null;
  pruneIdempotencyCache();
  const key = `${userId}:${clientId}:${requestId}`;
  const entry = idempotencyCache.get(key);
  if (!entry) return null;
  return {
    ...entry.result,
    idempotentReplay: true,
  };
}

export function storeIdempotentBulkDelete(
  userId: string,
  clientId: string,
  requestId: string | undefined,
  result: BulkInvoiceDeleteResult
): void {
  if (!requestId) return;
  pruneIdempotencyCache();
  const key = `${userId}:${clientId}:${requestId}`;
  idempotencyCache.set(key, {
    createdAt: Date.now(),
    result,
  });
}

export function acquireBulkDeleteClientLock(clientId: string): boolean {
  if (inFlightClientLocks.has(clientId)) {
    return false;
  }
  inFlightClientLocks.add(clientId);
  return true;
}

export function releaseBulkDeleteClientLock(clientId: string): void {
  inFlightClientLocks.delete(clientId);
}

export function clearBulkDeleteRuntimeStateForTests(): void {
  inFlightClientLocks.clear();
  idempotencyCache.clear();
}

export function parseBulkDeleteRequest(raw: unknown): BulkInvoiceDeleteRequest {
  if (!raw || typeof raw !== 'object') {
    throw new BulkDeleteHttpError(400, 'Invalid bulk delete request body.');
  }
  const body = raw as Record<string, unknown>;
  const mode = String(body.mode || '') as BulkInvoiceDeleteMode;
  if (!VALID_MODES.has(mode)) {
    throw new BulkDeleteHttpError(
      400,
      'Invalid deletion mode. Expected selected_ids, batch_verified, batches_verified, batch_all, or client_all.'
    );
  }

  let category: BulkDeleteCategoryScope | undefined;
  if (body.category !== undefined && body.category !== null && body.category !== '') {
    const cat = String(body.category) as BulkDeleteCategoryScope;
    if (!VALID_CATEGORY_SCOPES.has(cat)) {
      throw new BulkDeleteHttpError(400, 'Invalid category scope. Expected sales, purchase, or all.');
    }
    category = cat;
  }

  let invoiceIds: string[] | undefined;
  if (body.invoiceIds !== undefined) {
    if (!Array.isArray(body.invoiceIds)) {
      throw new BulkDeleteHttpError(400, 'invoiceIds must be an array of strings.');
    }
    const deduped = Array.from(
      new Set(
        body.invoiceIds
          .map((v) => (typeof v === 'string' ? v.trim() : ''))
          .filter((v) => v.length > 0 && v.length <= 128)
      )
    );
    if (deduped.length > MAX_SELECTED_INVOICE_IDS) {
      throw new BulkDeleteHttpError(
        400,
        `Too many invoice IDs selected (maximum ${MAX_SELECTED_INVOICE_IDS} per request).`
      );
    }
    invoiceIds = deduped;
  }

  const batchId =
    typeof body.batchId === 'string' && body.batchId.trim().length > 0
      ? body.batchId.trim().slice(0, 128)
      : undefined;

  let batchIds: string[] | undefined;
  if (body.batchIds !== undefined) {
    if (!Array.isArray(body.batchIds)) {
      throw new BulkDeleteHttpError(400, 'batchIds must be an array of strings.');
    }
    const deduped = Array.from(
      new Set(
        body.batchIds
          .map((v) => (typeof v === 'string' ? v.trim() : ''))
          .filter((v) => v.length > 0 && v.length <= 128)
      )
    );
    if (deduped.length > MAX_SELECTED_BATCH_IDS) {
      throw new BulkDeleteHttpError(
        400,
        `Too many batch IDs selected (maximum ${MAX_SELECTED_BATCH_IDS} per request).`
      );
    }
    batchIds = deduped;
  }

  const confirmationText =
    typeof body.confirmationText === 'string' ? body.confirmationText.trim() : undefined;
  const confirmClientId =
    typeof body.confirmClientId === 'string' ? body.confirmClientId.trim() : undefined;
  const requestId =
    typeof body.requestId === 'string' && body.requestId.trim().length > 0
      ? body.requestId.trim().slice(0, 128)
      : undefined;

  if (mode === 'selected_ids' && (!invoiceIds || invoiceIds.length === 0)) {
    throw new BulkDeleteHttpError(400, 'Select at least one invoice to delete.');
  }
  if ((mode === 'batch_verified' || mode === 'batch_all') && !batchId) {
    throw new BulkDeleteHttpError(400, 'Select a valid PDF batch for this deletion operation.');
  }
  if (mode === 'batches_verified' && (!batchIds || batchIds.length === 0)) {
    throw new BulkDeleteHttpError(400, 'Select at least one PDF batch for this deletion operation.');
  }

  return {
    mode,
    category,
    invoiceIds,
    batchId,
    batchIds,
    confirmationText,
    confirmClientId,
    requestId,
  };
}

export function assertBulkDeleteAuthorization(
  mode: BulkInvoiceDeleteMode,
  userRole: UserRole
): void {
  if (mode === 'client_all' && userRole !== 'admin') {
    throw new BulkDeleteHttpError(
      403,
      'Administrator privileges are required to delete all invoice records for a client.'
    );
  }
}

export function assertHighLevelConfirmation(
  req: BulkInvoiceDeleteRequest,
  clientId: string
): void {
  if (req.mode !== 'client_all') return;
  const providedText = (req.confirmationText || '').trim().toUpperCase();
  if (providedText !== HIGH_LEVEL_DELETE_CONFIRMATION_TEXT) {
    throw new BulkDeleteHttpError(
      400,
      `Client-wide deletion requires typing "${HIGH_LEVEL_DELETE_CONFIRMATION_TEXT}" to confirm.`
    );
  }
  if (req.confirmClientId !== clientId) {
    throw new BulkDeleteHttpError(
      400,
      'Client-wide deletion requires confirming the active client identifier.'
    );
  }
}

function emptyStatusBreakdown(): Record<ReviewStatus, number> {
  return {
    Verified: 0,
    'Needs Review': 0,
    'On Hold': 0,
    Error: 0,
  };
}

function buildStatusBreakdown(invoices: ExtractedInvoice[]): Record<ReviewStatus, number> {
  const counts = emptyStatusBreakdown();
  for (const inv of invoices) {
    if (inv.reviewStatus in counts) {
      counts[inv.reviewStatus] += 1;
    }
  }
  return counts;
}

export function detectDependencyWarnings(
  state: DatabaseState,
  clientId: string,
  targetInvoices: ExtractedInvoice[]
): BulkDeleteDependencyWarning[] {
  if (targetInvoices.length === 0) return [];

  const warnings: BulkDeleteDependencyWarning[] = [];

  // 1. Historical BUSY exports (matched by clientId + category + FY + returnPeriod)
  const categoryPeriodKeys = new Set<string>();
  const salesPeriodKeys = new Set<string>();
  const purchasePeriodKeys = new Set<string>();
  const purchaseInvNos = new Set<string>();
  const purchaseSupplierInvKeys = new Set<string>();

  for (const inv of targetInvoices) {
    categoryPeriodKeys.add(`${inv.category}|${inv.financialYear}|${inv.returnPeriod}`);
    if (inv.category === 'sales') {
      salesPeriodKeys.add(`${inv.financialYear}|${inv.returnPeriod}`);
    } else if (inv.category === 'purchase') {
      purchasePeriodKeys.add(`${inv.financialYear}|${inv.returnPeriod}`);
      const normNo = inv.normalizedInvoiceNo || normalizeInvoiceNumber(inv.invoiceNumber || '');
      if (normNo) {
        purchaseInvNos.add(normNo);
        const gstin = (inv.supplierGstin || '').trim().toUpperCase();
        if (gstin) {
          purchaseSupplierInvKeys.add(`${gstin}|${normNo}`);
        }
      }
    }
  }

  const matchingBusyExports = state.exports.filter(
    (exp) =>
      exp.clientId === clientId &&
      categoryPeriodKeys.has(`${exp.category}|${exp.financialYear}|${exp.returnPeriod}`)
  );
  if (matchingBusyExports.length > 0) {
    warnings.push({
      type: 'busy_export',
      count: matchingBusyExports.length,
      references: matchingBusyExports.slice(0, 5).map((e) => e.filename),
      message: `${matchingBusyExports.length} historical BUSY Excel export(s) cover matching period(s). Archived BUSY export files and history will be preserved untouched.`,
    });
  }

  // 2. Historical GSTR-1 exports (matched by clientId + FY + returnPeriod for sales invoices)
  if (salesPeriodKeys.size > 0) {
    const matchingGstr1 = (state.gstr1Exports || []).filter(
      (exp) =>
        exp.clientId === clientId &&
        salesPeriodKeys.has(`${exp.financialYear}|${exp.returnPeriod}`)
    );
    if (matchingGstr1.length > 0) {
      warnings.push({
        type: 'gstr1_export',
        count: matchingGstr1.length,
        references: matchingGstr1.slice(0, 5).map((e) => e.filename),
        message: `${matchingGstr1.length} historical GSTR-1 export workbook(s) cover matching return period(s). Archived GSTR-1 snapshots and files will be preserved untouched.`,
      });
    }
  }

  // 3. Historical IMS reconciliations (matched by purchase invoice number/GSTIN or period)
  if (purchasePeriodKeys.size > 0) {
    const matchingRuns = state.reconciliations.filter((run) => {
      if (run.clientId !== clientId) return false;
      if (purchasePeriodKeys.has(`${run.financialYear}|${run.returnPeriod}`)) {
        return true;
      }
      return (run.rows || []).some((row) => {
        const rowNorm = normalizeInvoiceNumber(
          row.bookRecord?.invoiceNumber || row.invoiceNumber || ''
        );
        if (!rowNorm) return false;
        const rowGstin = (row.bookRecord?.supplierGstin || row.supplierGstin || '')
          .trim()
          .toUpperCase();
        if (rowGstin && purchaseSupplierInvKeys.has(`${rowGstin}|${rowNorm}`)) {
          return true;
        }
        return purchaseInvNos.has(rowNorm);
      });
    });

    if (matchingRuns.length > 0) {
      warnings.push({
        type: 'ims_reconciliation',
        count: matchingRuns.length,
        references: matchingRuns
          .slice(0, 5)
          .map((r) => r.reportFilename || `${r.returnPeriod} (${r.financialYear})`),
        message: `${matchingRuns.length} historical IMS reconciliation run(s) reference matching purchase period(s) or invoice(s). IMS reconciliation history and reports will be preserved untouched.`,
      });
    }
  }

  return warnings;
}

interface BulkDeletePlan {
  clientName: string;
  targetInvoices: ExtractedInvoice[];
  failures: BulkDeleteFailureItem[];
  affectedBatches: BulkDeleteAffectedBatchSummary[];
  affectedBatchIds: string[];
  statusBreakdown: Record<ReviewStatus, number>;
  dependencyWarnings: BulkDeleteDependencyWarning[];
  preservedResources: {
    originalPdfsPreserved: true;
    batchMetadataPreserved: true;
    busyExportsPreserved: number;
    gstr1ExportsPreserved: number;
    imsReconciliationsPreserved: number;
  };
}

export function buildBulkDeletePlan(
  state: DatabaseState,
  clientId: string,
  req: BulkInvoiceDeleteRequest
): BulkDeletePlan {
  const client = state.clients.find((c) => c.id === clientId);
  if (!client) {
    throw new BulkDeleteHttpError(404, 'Client not found.');
  }

  const clientInvoices = state.invoices.filter((inv) => inv.clientId === clientId);
  const clientBatches = state.batches.filter((b) => b.clientId === clientId);
  const clientBatchMap = new Map(clientBatches.map((b) => [b.id, b]));
  const clientInvoiceMap = new Map(clientInvoices.map((inv) => [inv.id, inv]));

  const failures: BulkDeleteFailureItem[] = [];
  let targetInvoices: ExtractedInvoice[] = [];

  if (req.mode === 'selected_ids') {
    const requestedIds = req.invoiceIds || [];
    for (const id of requestedIds) {
      const inv = clientInvoiceMap.get(id);
      if (!inv) {
        failures.push({
          invoiceId: id,
          reason: 'Invoice not found for this client.',
        });
        continue;
      }
      if (req.category && req.category !== 'all' && inv.category !== req.category) {
        failures.push({
          invoiceId: id,
          reason: `Invoice does not belong to the ${req.category} category.`,
        });
        continue;
      }
      targetInvoices.push(inv);
    }
  } else if (req.mode === 'batch_verified' || req.mode === 'batch_all') {
    const batch = req.batchId ? clientBatchMap.get(req.batchId) : undefined;
    if (!batch) {
      throw new BulkDeleteHttpError(404, 'Batch not found for this client.');
    }
    if (batch.category !== 'sales' && batch.category !== 'purchase') {
      throw new BulkDeleteHttpError(
        400,
        'Bulk invoice deletion is only supported for Sales and Purchase invoice batches.'
      );
    }
    if (req.category && req.category !== 'all' && batch.category !== req.category) {
      throw new BulkDeleteHttpError(
        400,
        `Selected batch belongs to ${batch.category}, not ${req.category}.`
      );
    }
    targetInvoices = clientInvoices.filter((inv) => {
      if (inv.batchId !== batch.id) return false;
      if (req.mode === 'batch_verified') {
        return inv.reviewStatus === 'Verified';
      }
      return true;
    });
  } else if (req.mode === 'batches_verified') {
    const validBatchIds = new Set<string>();
    for (const bId of req.batchIds || []) {
      const batch = clientBatchMap.get(bId);
      if (!batch) {
        failures.push({
          batchId: bId,
          reason: 'Batch not found for this client.',
        });
        continue;
      }
      if (batch.category !== 'sales' && batch.category !== 'purchase') {
        failures.push({
          batchId: bId,
          reason: 'Batch is not a Sales or Purchase invoice batch.',
        });
        continue;
      }
      if (req.category && req.category !== 'all' && batch.category !== req.category) {
        failures.push({
          batchId: bId,
          reason: `Batch does not belong to the ${req.category} category.`,
        });
        continue;
      }
      validBatchIds.add(batch.id);
    }
    targetInvoices = clientInvoices.filter(
      (inv) => validBatchIds.has(inv.batchId) && inv.reviewStatus === 'Verified'
    );
  } else if (req.mode === 'client_all') {
    targetInvoices = clientInvoices.filter((inv) => {
      if (req.category && req.category !== 'all') {
        return inv.category === req.category;
      }
      return true;
    });
  }

  // Compute per-batch affected and remaining counts strictly within this client
  const targetIdSet = new Set(targetInvoices.map((i) => i.id));
  const affectedCountByBatch = new Map<string, number>();
  for (const inv of targetInvoices) {
    affectedCountByBatch.set(inv.batchId, (affectedCountByBatch.get(inv.batchId) || 0) + 1);
  }

  const totalCountByBatch = new Map<string, number>();
  for (const inv of clientInvoices) {
    totalCountByBatch.set(inv.batchId, (totalCountByBatch.get(inv.batchId) || 0) + 1);
  }

  const affectedBatchIds = Array.from(affectedCountByBatch.keys());
  const affectedBatches: BulkDeleteAffectedBatchSummary[] = affectedBatchIds.map((bId) => {
    const batch = clientBatchMap.get(bId);
    const affectedCount = affectedCountByBatch.get(bId) || 0;
    const totalCount = totalCountByBatch.get(bId) || 0;
    return {
      id: bId,
      originalFilename: batch?.originalFilename || 'Unknown Batch',
      category: batch?.category || 'sales',
      financialYear: batch?.financialYear || '',
      returnPeriod: batch?.returnPeriod || '',
      affectedCount,
      remainingCount: Math.max(0, totalCount - affectedCount),
    };
  });

  // Sort affected batches deterministically by filename
  affectedBatches.sort((a, b) => a.originalFilename.localeCompare(b.originalFilename));

  const dependencyWarnings = detectDependencyWarnings(state, clientId, targetInvoices);
  const statusBreakdown = buildStatusBreakdown(targetInvoices);

  const busyExportsPreserved = state.exports.filter((e) => e.clientId === clientId).length;
  const gstr1ExportsPreserved = (state.gstr1Exports || []).filter(
    (e) => e.clientId === clientId
  ).length;
  const imsReconciliationsPreserved = state.reconciliations.filter(
    (r) => r.clientId === clientId
  ).length;

  // Sanity guard: ensure targetInvoices only ever contains IDs belonging to clientId
  const safeTargetInvoices = targetInvoices.filter(
    (inv) => inv.clientId === clientId && targetIdSet.has(inv.id)
  );

  return {
    clientName: client.name,
    targetInvoices: safeTargetInvoices,
    failures,
    affectedBatches,
    affectedBatchIds,
    statusBreakdown,
    dependencyWarnings,
    preservedResources: {
      originalPdfsPreserved: true,
      batchMetadataPreserved: true,
      busyExportsPreserved,
      gstr1ExportsPreserved,
      imsReconciliationsPreserved,
    },
  };
}

export function previewBulkInvoiceDeletion(
  state: DatabaseState,
  clientId: string,
  userRole: UserRole,
  rawBody: unknown
): BulkInvoiceDeletePreviewResponse {
  const req = parseBulkDeleteRequest(rawBody);
  assertBulkDeleteAuthorization(req.mode, userRole);

  const plan = buildBulkDeletePlan(state, clientId, req);

  return {
    mode: req.mode,
    clientId,
    clientName: plan.clientName,
    affectedInvoiceCount: plan.targetInvoices.length,
    affectedBatchCount: plan.affectedBatchIds.length,
    affectedBatchIds: plan.affectedBatchIds,
    affectedBatches: plan.affectedBatches,
    statusBreakdown: plan.statusBreakdown,
    dependencyWarnings: plan.dependencyWarnings,
    failures: plan.failures,
    requiresHighLevelConfirmation: req.mode === 'client_all',
    requiredConfirmationText:
      req.mode === 'client_all' ? HIGH_LEVEL_DELETE_CONFIRMATION_TEXT : undefined,
    preservedResources: plan.preservedResources,
  };
}

export function applyBulkInvoiceDeletionToState(
  state: DatabaseState,
  clientId: string,
  userRole: UserRole,
  req: BulkInvoiceDeleteRequest
): BulkInvoiceDeleteResult {
  assertBulkDeleteAuthorization(req.mode, userRole);
  assertHighLevelConfirmation(req, clientId);

  const plan = buildBulkDeletePlan(state, clientId, req);
  const deleteIdSet = new Set(plan.targetInvoices.map((inv) => inv.id));
  const affectedCategories = new Set<DocumentCategory>();
  for (const inv of plan.targetInvoices) {
    affectedCategories.add(inv.category);
  }

  // 1. Delete strictly matched client-owned ExtractedInvoice rows only.
  //    Original PDFs, state.batches, state.exports, state.gstr1Exports, state.reconciliations remain untouched.
  if (deleteIdSet.size > 0) {
    state.invoices = state.invoices.filter(
      (inv) => !(inv.clientId === clientId && deleteIdSet.has(inv.id))
    );

    // 2. Recompute duplicate flags on surviving invoices in each affected category for this client
    for (const cat of affectedCategories) {
      const sameScope = detectDuplicatesInList(
        state.invoices.filter((i) => i.clientId === clientId && i.category === cat)
      );
      const dupMap = new Map(sameScope.map((i) => [i.id, i]));
      state.invoices = state.invoices.map((i) => dupMap.get(i.id) || i);
    }
  }

  // 3. Recompute batch.invoiceCount on affected DocumentBatch metadata records (preserving all PDF/chunk/status metadata)
  const now = new Date().toISOString();
  const updatedBatches: Array<{ id: string; invoiceCount: number }> = [];
  const affectedBatchIdSet = new Set(plan.affectedBatchIds);

  if (affectedBatchIdSet.size > 0) {
    const remainingByBatch = new Map<string, number>();
    for (const inv of state.invoices) {
      if (inv.clientId === clientId && affectedBatchIdSet.has(inv.batchId)) {
        remainingByBatch.set(inv.batchId, (remainingByBatch.get(inv.batchId) || 0) + 1);
      }
    }

    for (const batch of state.batches) {
      if (batch.clientId === clientId && affectedBatchIdSet.has(batch.id)) {
        const nextCount = remainingByBatch.get(batch.id) || 0;
        batch.invoiceCount = nextCount;
        batch.updatedAt = now;
        updatedBatches.push({ id: batch.id, invoiceCount: nextCount });
      }
    }
  }

  return {
    mode: req.mode,
    clientId,
    deletedCount: plan.targetInvoices.length,
    failedCount: plan.failures.length,
    deletedInvoiceIds: plan.targetInvoices.map((i) => i.id),
    affectedBatchIds: plan.affectedBatchIds,
    updatedBatches,
    failures: plan.failures,
    dependencyWarnings: plan.dependencyWarnings,
    statusBreakdown: plan.statusBreakdown,
    preservedResources: plan.preservedResources,
  };
}
