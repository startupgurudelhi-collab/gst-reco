export type UserRole = 'admin' | 'staff';

export type DocumentCategory = 'sales' | 'purchase' | 'credit_note' | 'debit_note';

export type InvoiceDocType = 'Invoice' | 'Credit Note' | 'Debit Note';
export type CreditDebitNoteType = 'Credit Note' | 'Debit Note';
export type Gstr1SupplyType =
  | 'Regular'
  | 'SEZ with payment'
  | 'SEZ without payment'
  | 'Deemed Export';
export type CdnSupplyClassification =
  | 'auto'
  | 'Regular'
  | 'SEZ with payment'
  | 'SEZ without payment'
  | 'Deemed Export'
  | 'B2CL'
  | 'EXPWP'
  | 'EXPWOP';

export const MAX_PDF_UPLOAD_MB = 50;
export const MAX_PDF_UPLOAD_BYTES = MAX_PDF_UPLOAD_MB * 1024 * 1024; // 52,428,800 bytes

export type ReviewStatus = 'Verified' | 'Needs Review' | 'Error' | 'On Hold';

export type TaxDiscrepancyResolutionAction =
  | 'accept_computed_tax'
  | 'correct_invoice_values'
  | 'keep_on_hold';

export interface TaxTotalsSnapshot {
  taxable: string;
  cgst: string;
  sgst: string;
  igst: string;
  cess: string;
  invoiceTotal: string;
}

export interface TaxDiscrepancyResolution {
  action: TaxDiscrepancyResolutionAction;
  reason: string;
  resolvedBy: string;
  resolvedByName?: string;
  resolvedAt: string;
  printedTotals: TaxTotalsSnapshot;
  approvedTotals: TaxTotalsSnapshot;
}

export interface OriginalExtractedSnapshot {
  capturedAt: string;
  invoiceNumber: string;
  invoiceDate: string;
  supplierName: string;
  supplierGstin: string;
  receiverName: string;
  receiverGstin: string;
  taxTreatment: TaxTreatment;
  additionalCharges: string;
  discountTotal: string;
  roundOff: string;
  aiTaxableTotal: string;
  aiCgstTotal: string;
  aiSgstTotal: string;
  aiIgstTotal: string;
  aiCessTotal: string;
  aiInvoiceTotal: string;
  items: InvoiceLineItem[];
}

export interface BatchChunkState {
  chunkIndex: number;
  pageStart: number;
  pageEnd: number;
  status: 'pending' | 'processing' | 'completed' | 'failed';
  extractedInvoiceCount: number;
  errorMessage?: string;
  updatedAt: string;
}

export type TaxTreatment = 'intra' | 'inter' | 'unknown';

export type ValidationSeverity = 'error' | 'warning';

export interface ValidationIssue {
  code: string;
  severity: ValidationSeverity;
  field?: string;
  message: string;
}

export interface UserRecord {
  id: string;
  name: string;
  email: string;
  role: UserRole;
  passwordHash: string;
  assignedClientIds: string[];
  active: boolean;
  createdAt: string;
  updatedAt: string;
}

export type SafeUser = Omit<UserRecord, 'passwordHash'>;

export interface ClientRecord {
  id: string;
  name: string;
  gstin: string;
  stateCode: string;
  defaultFinancialYear: string;
  defaultReturnPeriod: string;
  notes?: string;
  createdBy: string;
  createdAt: string;
  updatedAt: string;
}

export interface InvoiceLineItem {
  id: string;
  slNo: number;
  description: string;
  hsnCode: string;
  quantity: string;
  units: string;
  rate: string;
  discount: string;
  taxableValue: string;
  gstRate: string;
  cgstRate: string;
  cgstAmount: string;
  sgstRate: string;
  sgstAmount: string;
  igstRate: string;
  igstAmount: string;
  cessAmount: string;
  lineTotal: string;
}

export interface ExtractedInvoice {
  id: string;
  batchId: string;
  clientId: string;
  category: DocumentCategory;
  financialYear: string;
  returnPeriod: string;
  pageStart: number;
  pageEnd: number;
  docType: InvoiceDocType;
  invoiceNumber: string;
  normalizedInvoiceNo: string;
  invoiceDate: string; // YYYY-MM-DD or raw if invalid
  supplierName: string;
  supplierGstin: string;
  receiverName: string;
  receiverGstin: string;
  shipToName: string;
  shipToGstin: string;
  placeOfSupply: string;
  taxTreatment: TaxTreatment;
  reverseCharge: boolean;
  additionalCharges: string;
  discountTotal: string;
  roundOff: string;
  aiTaxableTotal: string;
  aiCgstTotal: string;
  aiSgstTotal: string;
  aiIgstTotal: string;
  aiCessTotal: string;
  aiInvoiceTotal: string;
  computedTaxableTotal: string;
  computedCgstTotal: string;
  computedSgstTotal: string;
  computedIgstTotal: string;
  computedCessTotal: string;
  computedInvoiceTotal: string;
  items: InvoiceLineItem[];
  validationIssues: ValidationIssue[];
  reviewStatus: ReviewStatus;
  humanVerified: boolean;
  verifiedBy?: string;
  verifiedAt?: string;
  notes?: string;
  gstr1SupplyType?: Gstr1SupplyType;
  ecommerceGstin?: string;
  applicableTaxRatePct?: string;
  originalExtractedSnapshot?: OriginalExtractedSnapshot;
  taxDiscrepancyResolution?: TaxDiscrepancyResolution;
  resolutionHistory?: TaxDiscrepancyResolution[];
  createdAt: string;
  updatedAt: string;
}

export interface DocumentBatch {
  id: string;
  clientId: string;
  category: DocumentCategory;
  financialYear: string;
  returnPeriod: string;
  originalFilename: string;
  storedFilePath: string;
  fileSizeBytes: number;
  pageCount: number;
  processedPages?: number;
  processingStage?: string;
  status: 'processing' | 'completed' | 'failed';
  errorMessage?: string;
  modelUsed?: string;
  attemptedModel?: string;
  alternativeModel?: string;
  chunks?: BatchChunkState[];
  invoiceCount: number;
  uploadedBy: string;
  createdAt: string;
  updatedAt: string;
}

export interface BusyExportRecord {
  id: string;
  clientId: string;
  category: DocumentCategory;
  financialYear: string;
  returnPeriod: string;
  filename: string;
  storedFilePath: string;
  invoiceCount: number;
  rowCount: number;
  generatedBy: string;
  createdAt: string;
}

export type ReconciliationStatus =
  | 'Exact Match'
  | 'Missing in IMS'
  | 'Missing in Books'
  | 'Value Mismatch'
  | 'GST Mismatch'
  | 'Date Mismatch'
  | 'Duplicate'
  | 'Possible Match';

export interface BookInvoiceSummary {
  key: string;
  supplierGstin: string;
  supplierName: string;
  invoiceNumber: string;
  normalizedInvoiceNo: string;
  invoiceDate: string; // YYYY-MM-DD
  taxableValue: string;
  cgst: string;
  sgst: string;
  igst: string;
  cess: string;
  invoiceValue: string;
  rowNumbers: number[];
}

export type PortalSourceFormat = 'IMS' | 'GSTR-2B';

export interface ImsInvoiceRecord {
  key: string;
  portalFormat?: PortalSourceFormat;
  supplierGstin: string;
  tradeName: string;
  invoiceNumber: string;
  normalizedInvoiceNo: string;
  invoiceType: string;
  invoiceDate: string; // YYYY-MM-DD
  invoiceValue: string;
  status: string; // IMS Action/Status only (Accepted / Rejected / Pending / No Action)
  itcAvailability?: string; // GSTR-2B ITC Availability (Yes / No), kept separate from IMS action
  reverseCharge?: string;
  placeOfSupply: string;
  taxableValue: string;
  integratedTax: string;
  centralTax: string;
  stateTax: string;
  cess: string;
  remarks: string;
  source: string;
  sourceReturnPeriod: string;
  sourceFilingStatus: string;
  sourceReturnFilingDate: string;
  filingFrequency: string;
  rowNumber: number;
}

export type PortalInvoiceRecord = ImsInvoiceRecord;

export interface ReconciliationResultRow {
  id: string;
  status: ReconciliationStatus;
  matchScore: number;
  reason: string;
  supplierGstin: string;
  supplierName: string;
  invoiceNumber: string;
  bookRecord?: BookInvoiceSummary;
  imsRecord?: ImsInvoiceRecord;
  diffTaxable: string;
  diffCgst: string;
  diffSgst: string;
  diffIgst: string;
  diffCess: string;
  diffInvoiceValue: string;
}

export interface ReconciliationSummaryCounts {
  totalBooks: number;
  totalIms: number;
  exactMatch: number;
  missingInIms: number;
  missingInBooks: number;
  valueMismatch: number;
  gstMismatch: number;
  dateMismatch: number;
  duplicate: number;
  possibleMatch: number;
}

export interface ReconciliationRun {
  id: string;
  clientId: string;
  financialYear: string;
  returnPeriod: string;
  portalFormat?: PortalSourceFormat;
  booksFilename: string;
  booksStoredPath: string;
  imsFilename: string;
  imsStoredPath: string;
  reportFilename: string;
  reportStoredPath: string;
  summary: ReconciliationSummaryCounts;
  rows: ReconciliationResultRow[];
  createdBy: string;
  createdAt: string;
}

export interface Gstr1ThresholdRule {
  effectiveFrom: string; // YYYY-MM-DD
  b2clInterstateThreshold: number; // e.g. 250000 before 2024-08-01, 100000 from 2024-08-01
  notificationRef?: string;
}

export interface Gstr1ClassificationRules {
  b2clThresholds: Gstr1ThresholdRule[];
}

export interface AppSettings {
  companyName: string;
  defaultRoundOffTolerance: string;
  backupRetentionDays: number;
  gstr1Rules?: Gstr1ClassificationRules;
}

export interface CreditDebitNoteRecord {
  id: string;
  batchId: string;
  clientId: string;
  noteType: CreditDebitNoteType;
  financialYear: string;
  returnPeriod: string;
  pageStart: number;
  pageEnd: number;
  noteNumber: string;
  normalizedNoteNo: string;
  noteDate: string; // YYYY-MM-DD
  originalInvoiceNumber: string;
  originalInvoiceDate: string;
  noteReason: string;
  supplierName: string;
  supplierGstin: string;
  receiverName: string;
  receiverGstin: string;
  placeOfSupply: string;
  supplyClassification: CdnSupplyClassification;
  taxTreatment: TaxTreatment;
  reverseCharge: boolean;
  preGst: boolean;
  additionalCharges: string;
  discountTotal: string;
  roundOff: string;
  aiTaxableTotal: string;
  aiCgstTotal: string;
  aiSgstTotal: string;
  aiIgstTotal: string;
  aiCessTotal: string;
  aiNoteTotal: string;
  computedTaxableTotal: string;
  computedCgstTotal: string;
  computedSgstTotal: string;
  computedIgstTotal: string;
  computedCessTotal: string;
  computedNoteTotal: string;
  items: InvoiceLineItem[];
  validationIssues: ValidationIssue[];
  reviewStatus: ReviewStatus;
  humanVerified: boolean;
  verifiedBy?: string;
  verifiedAt?: string;
  notes?: string;
  createdAt: string;
  updatedAt: string;
}

export type Gstr1DatasetKey =
  | 'b2b_sez_de'
  | 'b2cl'
  | 'b2cs'
  | 'cdnr'
  | 'cdnur'
  | 'hsn_combined'
  | 'hsn_b2b'
  | 'hsn_b2c'
  | 'docs';

export type Gstr1HsnMode = 'single' | 'split' | 'none';

export type Gstr1SheetVisibility = 'visible' | 'hidden' | 'veryHidden';

export type Gstr1SheetClassification =
  | 'required'
  | 'optional'
  | 'conditional'
  | 'unsupported_preserve'
  | 'unmapped_new';

export type Gstr1SampleRowPolicy =
  | 'clear_and_populate'
  | 'clear_sample_only'
  | 'preserve_untouched';

export interface Gstr1DiscoveredColumn {
  colIndex: number; // 1-based OOXML column index
  colLetter: string;
  rawHeader: string;
  normalizedHeader: string;
  sampleStyleId?: string;
  hasFormulaInDataRows: boolean;
  detectedSampleType: 'text' | 'number' | 'date' | 'formula' | 'empty';
  samplePreview: string[];
}

export interface Gstr1DiscoveredSheet {
  sheetName: string;
  sheetId: string;
  zipPath: string;
  orderIndex: number;
  visibility: Gstr1SheetVisibility;
  detectedHeaderRow: number; // 1-based
  headerDetectionConfidence: 'high' | 'medium' | 'low';
  columns: Gstr1DiscoveredColumn[];
  sampleRowStart: number;
  sampleRowEnd: number;
  sampleRowCount: number;
  formulaCellCountHeader: number;
  formulaCellCountData: number;
  mergedCellRanges: string[];
  hasDataValidations: boolean;
  dataValidationCount: number;
  hasX14DataValidations: boolean;
  x14DataValidationCount: number;
  x14FormulaRefs: string[];
  rowCountTotal: number;
}

export interface Gstr1DiscoveredWorkbookSchema {
  schemaVersion: 2;
  detectedVersion: string;
  structureFingerprint: string;
  sheetCount: number;
  sheets: Gstr1DiscoveredSheet[];
  hasCalcChain: boolean;
  hasStylesXml: boolean;
  hasSharedStringsXml: boolean;
  masterLookupPreview?: Record<string, string[]>;
}

export interface Gstr1ColumnMappingEntry {
  colIndex: number; // 1-based OOXML column index
  colLetter: string;
  headerText: string;
}

export interface Gstr1SheetMappingEntry {
  sheetName: string;
  classification: Gstr1SheetClassification;
  sampleRowPolicy: Gstr1SampleRowPolicy;
  datasetKey?: Gstr1DatasetKey;
  headerRow: number; // 1-based; Admin-overridable
  columnMappings: Record<string, Gstr1ColumnMappingEntry>;
  autoMatched: boolean;
  requiresCodeEnhancement?: boolean;
  enhancementReason?: string;
  acknowledgedByAdmin?: boolean;
  suggestedDatasetKey?: Gstr1DatasetKey;
  suggestedSimilarity?: number;
}

export interface Gstr1TemplateMappingConfig {
  schemaVersion: 2;
  hsnMode: Gstr1HsnMode;
  sheets: Gstr1SheetMappingEntry[];
  acknowledgedUnmappedSheets: string[];
}

export interface Gstr1CompatibilitySheetDiff {
  sheetName: string;
  status: 'added' | 'removed' | 'renamed_or_split' | 'changed';
  previousSheetName?: string;
  relatedSheetNames?: string[];
  datasetKey?: Gstr1DatasetKey;
  classification?: Gstr1SheetClassification;
  sampleRowCount?: number;
  headerRowBefore?: number;
  headerRowAfter?: number;
  addedColumns?: string[];
  removedColumns?: string[];
  reorderedColumns?: boolean;
  visibilityBefore?: Gstr1SheetVisibility;
  visibilityAfter?: Gstr1SheetVisibility;
  details: string;
}

export interface Gstr1CodeEnhancementNotice {
  sheetName: string;
  label: string;
  reason: string;
  sampleRowCount: number;
}

export interface Gstr1CompatibilityReport {
  comparedAgainstTemplateId?: string;
  comparedAgainstVersion?: string;
  comparedAgainstFilename?: string;
  generatedAt: string;
  previousSheetCount?: number;
  newSheetCount: number;
  hsnModeBefore?: Gstr1HsnMode;
  hsnModeAfter: Gstr1HsnMode;
  addedSheets: Gstr1CompatibilitySheetDiff[];
  removedSheets: Gstr1CompatibilitySheetDiff[];
  renamedOrSplitSheets: Gstr1CompatibilitySheetDiff[];
  changedSheets: Gstr1CompatibilitySheetDiff[];
  codeEnhancementNotices: Gstr1CodeEnhancementNotice[];
  readiness: 'ready' | 'needs_review' | 'blocked';
  blockers: string[];
  warnings: string[];
}

export interface Gstr1MappingValidationResult {
  valid: boolean;
  readiness: 'ready' | 'needs_review' | 'blocked';
  errors: string[];
  warnings: string[];
  hsnMode: Gstr1HsnMode;
  mappedDatasetKeys: Gstr1DatasetKey[];
  unacknowledgedSheets: string[];
}

export interface Gstr1TemplateSheetMeta {
  logicalKey: 'b2b' | 'b2cl' | 'b2cs' | 'cdnr' | 'cdnur' | 'hsn' | 'docs';
  sheetName: string;
  headerRow: number;
  headers: string[];
}

export interface Gstr1TemplateRecord {
  id: string;
  filename: string;
  version: string;
  storedFilePath: string;
  fileSizeBytes: number;
  status: 'draft' | 'active' | 'inactive';
  validatedSheets: Gstr1TemplateSheetMeta[];
  validationSummary: {
    allSheetNames: string[];
    warnings?: string[];
  };
  schemaVersion?: number;
  structureFingerprint?: string;
  discoveredSchema?: Gstr1DiscoveredWorkbookSchema;
  mappingConfig?: Gstr1TemplateMappingConfig;
  compatibilityReport?: Gstr1CompatibilityReport;
  comparedAgainstTemplateId?: string;
  mappingUpdatedBy?: string;
  mappingUpdatedAt?: string;
  uploadedBy: string;
  uploadedAt: string;
  activatedAt?: string;
  deactivatedAt?: string;
}

export interface Gstr1ValidationFinding {
  recordType: 'invoice' | 'credit_note' | 'debit_note' | 'template';
  recordId?: string;
  documentNumber: string;
  severity: 'error' | 'warning';
  code: string;
  message: string;
}

export interface Gstr1MappedSheetSummaryItem {
  sheetName: string;
  datasetKey: Gstr1DatasetKey;
  displayName: string;
  classification: Gstr1SheetClassification;
  headerRow: number;
  rowCount: number;
}

export type Gstr1DocsNatureOfDocument =
  | 'Invoices for outward supply'
  | 'Credit Note'
  | 'Debit Note';

export type Gstr1DocsGapStatus =
  | 'pending_review'
  | 'confirmed_cancelled'
  | 'unused_unissued'
  | 'unrecorded_missing';

export interface Gstr1DocsMissingRange {
  rangeKey: string;
  from: string;
  to: string;
  count: number;
  status: Gstr1DocsGapStatus;
  confirmedCancelledCount: number;
  unusedExcludedCount: number;
}

export interface Gstr1CancelledDocumentInput {
  natureOfDocument: Gstr1DocsNatureOfDocument;
  documentNumber: string;
  financialYear?: string;
}

export interface Gstr1DocsRangeDecision {
  rangeKey: string;
  status: Gstr1DocsGapStatus;
  /** Optional partial confirmed cancellation count (0..range.count) when status is 'confirmed_cancelled'; remainder is treated as unused/unissued. */
  confirmedCancelledCount?: number;
}

export interface Gstr1DocsSeriesOverride {
  seriesKey: string;
  rangeDecisions: Gstr1DocsRangeDecision[];
}

export interface Gstr1DocsSeriesReview {
  seriesKey: string;
  natureOfDocument: string;
  financialYear: string;
  prefix: string;
  srNoFrom: string;
  srNoTo: string;
  totalNumber: number;
  netIssued: number;
  cancelled: number;
  detectedSpanTotal: number;
  confirmedCancelledCount: number;
  explicitCancelledRecordCount: number;
  reviewerConfirmedCancelledGapCount: number;
  confirmedCancelledNumbers: string[];
  unverifiedGapCount: number;
  pendingReviewGapCount: number;
  unrecordedMissingGapCount: number;
  unusedExcludedGapCount: number;
  missingRanges: Gstr1DocsMissingRange[];
  missingSerialsSample: string[];
  hasMoreMissingSerials: boolean;
  needsReview: boolean;
  isOverridden: boolean;
}

export interface Gstr1ConversionSummary {
  totalSourceInvoices: number;
  totalSourceNotes: number;
  includedInvoices: number;
  excludedInvoices: number;
  includedNotes: number;
  excludedNotes: number;
  sheetRowCounts: {
    b2b: number;
    b2cl: number;
    b2cs: number;
    cdnr: number;
    cdnur: number;
    hsn: number;
    docs: number;
  };
  templateVersion?: string;
  hsnMode?: Gstr1HsnMode;
  mappedSheetRowCounts?: Gstr1MappedSheetSummaryItem[];
  preservedSheetCount?: number;
  clearedOnlySheetNames?: string[];
  docsSeriesReview?: Gstr1DocsSeriesReview[];
  totalTaxableValue: string;
  totalInvoiceValue: string;
  totalIgst: string;
  totalCgst: string;
  totalSgst: string;
  totalCess: string;
  blockingErrors: Gstr1ValidationFinding[];
  warnings: Gstr1ValidationFinding[];
  canExport: boolean;
}

export interface Gstr1ExportRecord {
  id: string;
  clientId: string;
  financialYear: string;
  returnPeriod: string;
  templateId: string;
  templateVersion: string;
  filename: string;
  storedFilePath: string;
  summary: Gstr1ConversionSummary;
  mappingSnapshot?: Gstr1TemplateMappingConfig;
  generatedBy: string;
  createdAt: string;
}

export interface ExtractionJobStatus {
  jobId: string;
  clientId: string;
  category: DocumentCategory;
  filename: string;
  status: 'uploading' | 'reading_pdf' | 'extracting' | 'validating' | 'saving' | 'completed' | 'failed';
  stage: string;
  completedPages: number;
  totalPages: number;
  currentPageRange?: string;
  totalChunks?: number;
  completedChunks?: number;
  pendingChunks?: number;
  failedChunks?: number;
  chunks?: BatchChunkState[];
  batchId?: string;
  extractedCount?: number;
  error?: string;
  updatedAt: string;
}

export type BulkInvoiceDeleteMode =
  | 'selected_ids'
  | 'batch_verified'
  | 'batches_verified'
  | 'batch_all'
  | 'client_all';

export type BulkDeleteCategoryScope = 'sales' | 'purchase' | 'all';

export interface BulkDeleteDependencyWarning {
  type: 'busy_export' | 'gstr1_export' | 'ims_reconciliation';
  count: number;
  references: string[];
  message: string;
}

export interface BulkDeleteAffectedBatchSummary {
  id: string;
  originalFilename: string;
  category: DocumentCategory;
  financialYear: string;
  returnPeriod: string;
  affectedCount: number;
  remainingCount: number;
}

export interface BulkDeleteFailureItem {
  invoiceId?: string;
  batchId?: string;
  reason: string;
}

export interface BulkInvoiceDeleteRequest {
  mode: BulkInvoiceDeleteMode;
  category?: BulkDeleteCategoryScope;
  invoiceIds?: string[];
  batchId?: string;
  batchIds?: string[];
  confirmationText?: string;
  confirmClientId?: string;
  requestId?: string;
}

export interface BulkInvoiceDeletePreviewResponse {
  mode: BulkInvoiceDeleteMode;
  clientId: string;
  clientName: string;
  affectedInvoiceCount: number;
  affectedBatchCount: number;
  affectedBatchIds: string[];
  affectedBatches: BulkDeleteAffectedBatchSummary[];
  statusBreakdown: Record<ReviewStatus, number>;
  dependencyWarnings: BulkDeleteDependencyWarning[];
  failures: BulkDeleteFailureItem[];
  requiresHighLevelConfirmation: boolean;
  requiredConfirmationText?: string;
  preservedResources: {
    originalPdfsPreserved: true;
    batchMetadataPreserved: true;
    busyExportsPreserved: number;
    gstr1ExportsPreserved: number;
    imsReconciliationsPreserved: number;
  };
}

export interface BulkInvoiceDeleteResult {
  mode: BulkInvoiceDeleteMode;
  clientId: string;
  deletedCount: number;
  failedCount: number;
  deletedInvoiceIds: string[];
  affectedBatchIds: string[];
  updatedBatches: Array<{ id: string; invoiceCount: number }>;
  failures: BulkDeleteFailureItem[];
  dependencyWarnings: BulkDeleteDependencyWarning[];
  statusBreakdown: Record<ReviewStatus, number>;
  preservedResources: {
    originalPdfsPreserved: true;
    batchMetadataPreserved: true;
    busyExportsPreserved: number;
    gstr1ExportsPreserved: number;
    imsReconciliationsPreserved: number;
  };
  idempotentReplay?: boolean;
}

