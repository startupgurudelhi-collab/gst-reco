export type UserRole = 'admin' | 'staff';

export type DocumentCategory = 'sales' | 'purchase';

export type InvoiceDocType = 'Invoice' | 'Credit Note' | 'Debit Note';

export type ReviewStatus = 'Verified' | 'Needs Review' | 'Error';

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
  status: 'processing' | 'completed' | 'failed';
  errorMessage?: string;
  modelUsed?: string;
  attemptedModel?: string;
  alternativeModel?: string;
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

export interface AppSettings {
  companyName: string;
  defaultRoundOffTolerance: string;
  backupRetentionDays: number;
}
