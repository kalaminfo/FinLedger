export type ScreenKey =
  | 'dashboard'
  | 'executive_analytics'
  | 'draft'
  | 'unposted'
  | 'identification_ie'
  | 'identification_uk'
  | 'identification_efs'
  | 'new_query'
  | 'query_followup'
  | 'query_search'
  | 'master_log'
  | 'new_request'
  | 'request_followup'
  | 'suppliers'
  | 'companies'
  | 'responsible'
  | 'teams'
  | 'charge_types'
  | 'query_types'
  | 'statuses'
  | 'sql_config'
  | 'finance_hub'
  | 'edi_monitoring'
  | 'erp_integration'
  | 'workflow_diagrams'
  | 'approvals_center'
  | 'priorities_alerts'
  | 'decision_center'
  | 'reports_500'
  | 'documents_vault'
  | 'audit_trail'
  | 'admin';

export type ViewPermissionKey =
  | 'ticket_cards'
  | 'table_grid'
  | 'seven_views'
  | 'pdf_split'
  | 'export_excel'
  | 'export_pdf'
  | 'help_showcase';

export const ALL_VIEW_PERMISSIONS: { key: ViewPermissionKey; label: string }[] = [
  { key: 'ticket_cards', label: 'Ticket Cards View' },
  { key: 'table_grid', label: 'Register Table Grid' },
  { key: 'seven_views', label: 'Analytical Breakdown Views' },
  { key: 'pdf_split', label: 'Identification Dossier & PDF' },
  { key: 'export_excel', label: 'Export Excel' },
  { key: 'export_pdf', label: 'Export PDF' },
  { key: 'help_showcase', label: 'Help / Transport Showcase' },
];

export interface ScreenDefinition {
  key: ScreenKey;
  label: string;
  sheetName: string;
  tableName?: string;
  group:
    | 'Overview'
    | 'Operations'
    | 'Finance & Control'
    | 'EDI & Workflows'
    | 'SQL & Dispatch'
    | 'Queries'
    | 'Requests'
    | 'Reports & Vault'
    | 'Master Data'
    | 'System';
}

export const ALL_SCREENS: ScreenDefinition[] = [
  { key: 'dashboard', label: 'Executive Control Tower', sheetName: 'Dashboard', group: 'Overview' },
  { key: 'executive_analytics', label: 'Executive Analytics & Stats', sheetName: 'Analytics', group: 'Overview' },
  { key: 'priorities_alerts', label: 'Priority Engine & SLA Alerts', sheetName: 'Priorities', tableName: 'PriorityRules', group: 'Overview' },
  { key: 'decision_center', label: 'Executive Decisions', sheetName: 'Decisions', tableName: 'tblDecisions', group: 'Overview' },
  { key: 'draft', label: 'Draft Invoices', sheetName: 'Draft', tableName: 'tblDraft', group: 'Operations' },
  { key: 'approvals_center', label: 'Approvals Queue', sheetName: 'Approvals', tableName: 'tblApprovals', group: 'Operations' },
  { key: 'finance_hub', label: 'Finance & Cash Control', sheetName: 'FinanceHub', tableName: 'tblFinance', group: 'Finance & Control' },
  { key: 'edi_monitoring', label: 'EDI Monitoring & Acks', sheetName: 'EDI', tableName: 'tblEDI', group: 'EDI & Workflows' },
  { key: 'erp_integration', label: 'ERP & SQL Connectors', sheetName: 'ERPBridge', tableName: 'ERPHealth', group: 'EDI & Workflows' },
  { key: 'workflow_diagrams', label: 'Process & Workflow Flows', sheetName: 'Workflows', group: 'EDI & Workflows' },
  { key: 'unposted', label: 'Unposted Transactions', sheetName: 'Unposted', tableName: 'Unposted', group: 'SQL & Dispatch' },
  { key: 'identification_ie', label: 'Identification IE', sheetName: 'IdentificationIE', tableName: 'IFQueryIE', group: 'SQL & Dispatch' },
  { key: 'identification_uk', label: 'Identification UK', sheetName: 'IdentificationUK', tableName: 'IFQueryUK', group: 'SQL & Dispatch' },
  { key: 'identification_efs', label: 'Identification EFS', sheetName: 'IdentificationEFS', tableName: 'IFQueryEFS', group: 'SQL & Dispatch' },
  { key: 'new_query', label: 'New Query', sheetName: 'NEW QUERY', group: 'Queries' },
  { key: 'query_followup', label: 'Query Follow-up', sheetName: 'QUERY FOLLOW-UP', tableName: 'tblQueryFollowUp', group: 'Queries' },
  { key: 'query_search', label: 'Query Search', sheetName: 'QUERY SEARCH', tableName: 'tblQuerySearch', group: 'Queries' },
  { key: 'master_log', label: 'Master Case Log (All Cases)', sheetName: 'MasterLog', tableName: 'tblMasterCaseLog', group: 'Queries' },
  { key: 'new_request', label: 'New Request', sheetName: 'NEW REQUEST', group: 'Requests' },
  { key: 'request_followup', label: 'Request View & Follow-up', sheetName: 'REQUEST VIEW', tableName: 'tblRequests', group: 'Requests' },
  { key: 'reports_500', label: '500 Financial Audit Reports', sheetName: 'Reports500', tableName: 'Audit500', group: 'Reports & Vault' },
  { key: 'documents_vault', label: 'Documents & Snapshot Vault', sheetName: 'Vault', tableName: 'tblSnapshots', group: 'Reports & Vault' },
  { key: 'audit_trail', label: 'Global Audit Trail', sheetName: 'AuditTrail', tableName: 'tblAuditLog', group: 'Reports & Vault' },
  { key: 'suppliers', label: 'Suppliers', sheetName: 'SUPPLIERS', tableName: 'tblSuppliers', group: 'Master Data' },
  { key: 'companies', label: 'Companies', sheetName: 'COMPANIES', tableName: 'tblCompanies', group: 'Master Data' },
  { key: 'responsible', label: 'Responsible', sheetName: 'Responsible', tableName: 'tblResponsible', group: 'Master Data' },
  { key: 'teams', label: 'Teams', sheetName: 'TEAMS', tableName: 'tblTeams', group: 'Master Data' },
  { key: 'charge_types', label: 'Charge Types', sheetName: 'CHARGETYPES', tableName: 'tblChargeTypes', group: 'Master Data' },
  { key: 'query_types', label: 'Query Types', sheetName: 'QUERYTYPES', tableName: 'tblQueryTypes', group: 'Master Data' },
  { key: 'statuses', label: 'Statuses', sheetName: 'STATUTS', tableName: 'tblStatuts', group: 'Master Data' },
  { key: 'sql_config', label: 'SQL Config (DetailSQL)', sheetName: 'Table', tableName: 'DetailSQL', group: 'System' },
  { key: 'admin', label: 'Admin & Matrix', sheetName: 'Admin', group: 'System' },
];

export type UserRole = 'admin' | 'manager' | 'operator' | 'viewer';

export interface UserAccount {
  id: string;
  username: string;
  displayName: string;
  email: string;
  role: UserRole;
  permissions: ScreenKey[];
  viewPermissions?: ViewPermissionKey[];
  active: boolean;
  createdAt: string;
}

export interface StandaloneUserExport {
  id: string;
  username: string;
  displayName: string;
  email: string;
  role: UserRole;
  permissions: ScreenKey[];
  viewPermissions: ViewPermissionKey[];
  salt: string;
  hash: string;
  active: boolean;
}

export interface StatusHistoryEntry {
  id: string;
  fromStatus: string;
  toStatus: string;
  changedAt: string;
  changedBy: string;
  note?: string;
}

export interface DraftRecord {
  id: string;
  company: string;
  supplier: string;
  invoiceCreditNo: string;
  refAZ: string;
  directLink: string;
  pdfId?: string;
  pdfFileName?: string;
  amount?: number;
  jobNumber?: string;
  statut?: string;
  comment?: string;
  statusHistory?: StatusHistoryEntry[];
  createdAt: string;
  createdBy: string;
}

export interface UnpostedRecord {
  id: string;
  Ledger: string;
  TransactionDescription: string;
  TheirReference: string;
  Queried: string;
  Name: string;
  AccountNumberSource: string;
  CreatedDate: string;
  Date: string;
  CompanyCode: string;
  OurReference: string;
}

export interface IdentificationRecord {
  id: string;
  OurReference: string;
  TheirReference: string;
  Date: string;
  CreatedDate: string;
  CompanyCode: string;
  Name: string;
  QueryN: string;
  Responsable: string;
  JobNumber: string;
  TypeQuery: string;
  Statut: string;
  push1: string;
  push2: string;
  push3: string;
}

export interface QueryLineRecord {
  id: string;
  idQuery: string;
  dateHourQuery: string;
  company: string;
  supplier: string;
  team: string;
  responsable: string;
  numberInvoicesQuery: number;
  browseLinkPdf: string;
  pdfId?: string;
  pdfFileName?: string;
  nInvoice: string;
  dateInvoice: string;
  amount: number;
  typeQuery: string;
  concern?: string;
  refAZ?: string;
  jobNumber: string;
  typeCharge: string;
  differenceAmount: number;
  comment: string;
  statut: string;
  createdBy?: string;
  caseIndex?: number;
  lineIndex?: number;
  followUpTarget?: string;
  statusHistory?: StatusHistoryEntry[];
}

export interface RequestLineRecord {
  id: string;
  idRequest: string;
  dateHourRequest: string;
  company: string;
  supplier: string;
  team: string;
  responsable: string;
  numberDocuments: number;
  browseLinkPdf: string;
  pdfId?: string;
  pdfFileName?: string;
  nInvoice: string;
  dateInvoice: string;
  amount: number;
  typeRequest: string;
  concern?: string;
  refAZ?: string;
  jobNumber: string;
  typeCharge: string;
  differenceAmount: number;
  comment: string;
  statut: string;
  createdBy?: string;
  caseIndex?: number;
  lineIndex?: number;
  followUpTarget?: string;
  statusHistory?: StatusHistoryEntry[];
}

export interface SlaSettings {
  queryWarningDays: number;
  queryCriticalDays: number;
  draftWarningDays: number;
  draftCriticalDays: number;
}

export type FieldDataType =
  | 'Text'
  | 'Long Text'
  | 'Chart / Lookup'
  | 'Dropdown List'
  | 'Email List'
  | 'Date'
  | 'Number / Amount'
  | 'PDF / File'
  | 'Boolean / Flag';

export interface FieldSchemaRule {
  id: string;
  sheet: string;
  fieldName: string;
  dataType: FieldDataType;
  maxDigitsOrLimit: string;
  exigible: boolean;
  visibleTo: string;
}

export interface BrandConfig {
  groupName: string;
  groupLogoUrl: string;
  companyName: string;
  tagline: string;
  logoUrl: string;
  airImageUrl: string;
  maritimeImageUrl: string;
  terreImageUrl: string;
}

export type DashboardSizeScale = 'xs' | 'sm' | 'md' | 'lg' | 'xl';
export type DashboardLayoutStyle = 'grid' | 'onglet' | 'newspaper' | 'ledger';

export interface StandaloneViewState {
  activeScreen?: ScreenKey;
  viewMode?: 'cards' | 'table';
  activeDimension?: string;
  selectedViewItem?: string;
  themeId?: string;
  sizeScale?: DashboardSizeScale;
  layoutStyle?: DashboardLayoutStyle;
}

export interface ResponsibleRow {
  id: string;
  team: string;
  responsible: string;
  email: string;
}

export interface SupplierRow {
  id: string;
  company: string;
  supplierName: string;
  email: string;
  codeAzyra: string;
}

export interface CompanyRow {
  id: string;
  company: string;
  codeAzyra: string;
}

export interface TeamRow {
  id: string;
  company: string;
  codeAzyra: string;
}

export interface ChargeTypeRow {
  id: string;
  typeCharge: string;
  typeDisperancy: string;
}

export interface QueryTypeRow {
  id: string;
  concern: string;
  typeQuery: string;
}

export interface StatusRow {
  id: string;
  typeStatut: string;
  requireComment?: boolean;
  minCommentChars?: number;
  requireRefAz?: boolean;
  exigibleFields?: string[];
}

export interface DetailSQLConfig {
  username: string;
  passwordSet: boolean;
  dbName: string;
  serverName: string;
  driver: string;
  lastExtractAt?: string;
  lastExtractSummary?: ExtractionSummary;
}

export interface ExtractionSummary {
  totalExtracted: number;
  addedIE: number;
  addedUK: number;
  addedEFS: number;
  skippedExisting: number;
  skippedCompany: number;
  skippedLedger: number;
  skippedDescription: number;
  skippedName: number;
  skippedEmptyReference: number;
  extractedAt: string;
  sourceMode: string;
}

export interface AppBehaviorSettings {
  newItemPosition: 'start' | 'end';
  postAddTargetScreen: 'stay' | 'dashboard' | 'query_followup' | 'draft' | 'request_followup';
}

export type ScenarioCellMode = 'required' | 'optional' | 'hidden';

export type ScenarioCellKey =
  | 'browseLinkPdf'
  | 'company'
  | 'supplier'
  | 'responsable'
  | 'followUpTarget'
  | 'nInvoice'
  | 'dateInvoice'
  | 'amount'
  | 'jobNumber'
  | 'typeCharge'
  | 'lineAmount'
  | 'differenceAmount'
  | 'comment'
  | 'refAZ';

export interface ScenarioFieldMetaOverride {
  dataType?: FieldDataType;
  maxDigitsOrLimit?: string;
}

export interface ScenarioMatrixRule {
  id: string;
  concern?: string;
  typeQuery: string;
  appliesTo: 'Query' | 'Request' | 'Draft' | 'Both';
  visibleTo?: string;
  cells: Record<ScenarioCellKey, ScenarioCellMode>;
  fieldMetadata?: Partial<Record<ScenarioCellKey, ScenarioFieldMetaOverride>>;
}

export interface DatasetSnapshot {
  id: string;
  name: string;
  savedAt: string;
  dateTag: string;
  summary: string;
  data: {
    drafts: DraftRecord[];
    queries: QueryLineRecord[];
    requests: RequestLineRecord[];
    unposted: UnpostedRecord[];
    identificationIE: IdentificationRecord[];
    identificationUK: IdentificationRecord[];
    identificationEFS: IdentificationRecord[];
    querySeqCounter: number;
    requestSeqCounter: number;
  };
}

export interface EdiTransactionRecord {
  id: string;
  messageType: '850' | '855' | '856' | '810' | '820' | '846' | '997' | '999';
  sender: string;
  receiver: string;
  reference: string;
  status: 'Processed' | 'Acknowledged' | 'Failed' | 'Pending Ack';
  ackStatus: string;
  errorCode?: string;
  retryCount: number;
  durationMs: number;
  transmittedAt: string;
  amount?: number;
}

export interface DecisionRecord {
  id: string;
  ref: string;
  title: string;
  problem: string;
  evidence: string;
  financialImpact: string;
  operationalImpact: string;
  riskLevel: 'CRITICAL' | 'HIGH' | 'MEDIUM' | 'LOW';
  options: string[];
  recommendedAction: string;
  owner: string;
  status: 'Pending' | 'Approved' | 'Rejected' | 'Escalated' | 'Deferred' | 'Info Requested';
  deadline: string;
  updatedAt: string;
  updatedBy: string;
  decisionNote?: string;
}

export interface BasketFileItem {
  id: string;
  fileName: string;
  mimeType: string;
  byteSize: number;
  uploadedAt: string;
  uploadedBy: string;
  fileKind: 'pdf' | 'excel' | 'other';
  storagePath?: string;
  pdfId?: string;
  company?: string;
  supplier?: string;
  identifiedAt?: string;
  identifiedBy?: string;
  status: 'pending' | 'assigned';
  assignedKind?: 'Query' | 'Draft' | 'Request';
  assignedRef?: string;
}

export interface SqlExtractPreset {
  id: string;
  name: string;
  tableName: string;
  schemaName: string;
  columns: string[];
  whereClause?: string;
  rowLimit?: number;
  createdAt: string;
  createdBy: string;
}

export interface WorkbookData {
  drafts: DraftRecord[];
  unposted: UnpostedRecord[];
  identificationIE: IdentificationRecord[];
  identificationUK: IdentificationRecord[];
  identificationEFS: IdentificationRecord[];
  queries: QueryLineRecord[];
  requests: RequestLineRecord[];
  responsible: ResponsibleRow[];
  suppliers: SupplierRow[];
  companies: CompanyRow[];
  teams: TeamRow[];
  chargeTypes: ChargeTypeRow[];
  queryTypes: QueryTypeRow[];
  statuses: StatusRow[];
  detailSQL: DetailSQLConfig;
  slaSettings: SlaSettings;
  brandConfig: BrandConfig;
  fieldSchemas: FieldSchemaRule[];
  scenarioMatrix?: ScenarioMatrixRule[];
  savedSnapshots?: DatasetSnapshot[];
  activeSnapshotId?: string;
  ediTransactions?: EdiTransactionRecord[];
  decisions?: DecisionRecord[];
  basketFiles?: BasketFileItem[];
  sqlPresets?: SqlExtractPreset[];
  behaviorSettings?: AppBehaviorSettings;
  querySeqCounter: number;
  requestSeqCounter?: number;
  sqlStagingSource: UnpostedRecord[];
}
