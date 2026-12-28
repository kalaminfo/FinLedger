import type { FieldDataType, ScenarioCellKey, ScenarioCellMode, ScenarioMatrixRule } from '../types';

export interface ScenarioCellMeta {
  key: ScenarioCellKey;
  label: string;
  shortHeader: string;
  defaultDataType: FieldDataType;
  defaultLimit: string;
}

export const SCENARIO_CELL_META: ScenarioCellMeta[] = [
  { key: 'browseLinkPdf', label: 'PDF Attachment', shortHeader: 'PDF', defaultDataType: 'PDF / File', defaultLimit: 'Max 20 MB PDF' },
  { key: 'company', label: 'Company', shortHeader: 'Company', defaultDataType: 'Dropdown List', defaultLimit: 'Lookup tblCompanies' },
  { key: 'supplier', label: 'Supplier', shortHeader: 'Supplier', defaultDataType: 'Dropdown List', defaultLimit: 'Lookup tblSuppliers' },
  { key: 'responsable', label: 'Responsable(s)', shortHeader: 'Resp.', defaultDataType: 'Email List', defaultLimit: 'Lookup tblResponsible' },
  { key: 'followUpTarget', label: 'Follow-Up Target', shortHeader: 'Follow-Up', defaultDataType: 'Dropdown List', defaultLimit: 'Supplier / Colleague / Both' },
  { key: 'nInvoice', label: 'Invoice Number', shortHeader: 'N° Inv', defaultDataType: 'Text', defaultLimit: 'Max 30 chars' },
  { key: 'dateInvoice', label: 'Invoice Date', shortHeader: 'Date Inv', defaultDataType: 'Date', defaultLimit: 'YYYY-MM-DD' },
  { key: 'amount', label: 'Invoice Amount (Total)', shortHeader: 'Amount Inv', defaultDataType: 'Number / Amount', defaultLimit: '2 decimals' },
  { key: 'jobNumber', label: 'Job / Shipment Ref', shortHeader: 'Job N°', defaultDataType: 'Text', defaultLimit: 'Max 24 chars' },
  { key: 'typeCharge', label: 'Charge Type', shortHeader: 'Charge Type', defaultDataType: 'Dropdown List', defaultLimit: 'Lookup tblChargeTypes' },
  { key: 'lineAmount', label: 'Line Amount', shortHeader: 'Line Amt', defaultDataType: 'Number / Amount', defaultLimit: '2 decimals' },
  { key: 'differenceAmount', label: 'Variance / Diff', shortHeader: 'Variance', defaultDataType: 'Number / Amount', defaultLimit: '2 decimals' },
  { key: 'comment', label: 'Audit Comment (25+ chars)', shortHeader: 'Comment', defaultDataType: 'Long Text', defaultLimit: 'Min 25 chars' },
  { key: 'refAZ', label: 'RefAZ Reference', shortHeader: 'RefAZ', defaultDataType: 'Text', defaultLimit: '10-char YYMMDD0001' },
];

export const ALL_REQUIRED_CELLS: Record<ScenarioCellKey, ScenarioCellMode> = {
  browseLinkPdf: 'required',
  company: 'required',
  supplier: 'required',
  responsable: 'required',
  followUpTarget: 'optional',
  nInvoice: 'required',
  dateInvoice: 'required',
  amount: 'required',
  jobNumber: 'required',
  typeCharge: 'required',
  lineAmount: 'optional',
  differenceAmount: 'required',
  comment: 'required',
  refAZ: 'optional',
};

/**
 * Complete list of sheet / table modules for Field Schemas & Exigible Rules dropdowns.
 */
export const ALL_SHEET_MODULES: string[] = [
  'Dashboard',
  'ExecutiveAnalytics',
  'Basket',
  'Draft',
  'Unposted',
  'IdentificationIE',
  'IdentificationUK',
  'IdentificationEFS',
  'NEW QUERY',
  'QueryFollowUp',
  'QuerySearch',
  'NEW REQUEST',
  'RequestFollowUp',
  'Master:Companies',
  'Master:Suppliers',
  'Master:Teams',
  'Master:Responsible',
  'Master:ChargeTypes',
  'Master:QueryTypes',
  'Master:Statuses',
  'DetailSQL',
  'Admin',
  'Reports500',
];

export const MODULE_FIELDS_MAP: Record<string, string[]> = {
  Dashboard: ['KPI Cards', 'Aging Buckets', 'Company Filter', 'Supplier Filter', 'Period Range'],
  ExecutiveAnalytics: ['Basket Unidentified Count', 'Who Identified', 'Duration by Status', 'Supplier Aging', 'Company Aging', 'Excel Export'],
  Basket: ['Company Basket', 'Supplier Basket', 'File Name', 'File Kind', 'Uploaded At', 'Uploaded By', 'Identified At', 'Identified By', 'AI Auto-Extract'],
  Draft: ['Company', 'Supplier', 'RefAZ', 'Invoice / Credit No', 'Amount', 'Job Number', 'PDF Attachment', 'Statut', 'Comment'],
  Unposted: ['Ledger', 'TransactionDescription', 'TheirReference', 'OurReference', 'Name', 'AccountNumberSource', 'CompanyCode', 'Date', 'CreatedDate', 'Queried'],
  IdentificationIE: ['OurReference', 'TheirReference', 'Date', 'CreatedDate', 'CompanyCode', 'Name', 'QueryN', 'Responsable', 'JobNumber', 'TypeQuery', 'Statut', 'push1', 'push2', 'push3'],
  IdentificationUK: ['OurReference', 'TheirReference', 'Date', 'CreatedDate', 'CompanyCode', 'Name', 'QueryN', 'Responsable', 'JobNumber', 'TypeQuery', 'Statut', 'push1', 'push2', 'push3'],
  IdentificationEFS: ['OurReference', 'TheirReference', 'Date', 'CreatedDate', 'CompanyCode', 'Name', 'QueryN', 'Responsable', 'JobNumber', 'TypeQuery', 'Statut', 'push1', 'push2', 'push3'],
  'NEW QUERY': ['ID Query (YYMMDD0001)', 'Concern', 'Company', 'Supplier', 'Responsable', 'Case Index', 'Line Index', 'Type Query', 'N° Invoice', 'Date Invoice', 'Amount', 'Job Number', 'Type Charge', 'Difference Amount', 'PDF Attachment', 'Comment', 'Follow-Up Target'],
  QueryFollowUp: ['ID Query', 'Statut', 'Responsable', 'RefAZ', 'Case Index', 'Line Index', 'N° Invoice', 'Job Number', 'Type Charge', 'Difference Amount', 'Comment', 'Status History'],
  QuerySearch: ['ID Query', 'N° Invoice', 'Job Number', 'Supplier', 'Company', 'Statut', 'Type Query', 'Concern', 'Date Range'],
  'NEW REQUEST': ['ID Request (YYMMDD0001)', 'Concern', 'Company', 'Supplier', 'Responsable', 'Case Index', 'Line Index', 'Type Request', 'N° Invoice', 'Date Invoice', 'Amount', 'Job Number', 'Type Charge', 'Difference Amount', 'PDF Attachment', 'Comment', 'Follow-Up Target'],
  RequestFollowUp: ['ID Request', 'Statut', 'Responsable', 'RefAZ', 'N° Invoice', 'Job Number', 'Type Charge', 'Difference Amount', 'Comment', 'Status History'],
  'Master:Companies': ['Company', 'Code Azyra'],
  'Master:Suppliers': ['Company', 'Supplier Name', 'Email', 'Code Azyra'],
  'Master:Teams': ['Company', 'Code Azyra'],
  'Master:Responsible': ['Team', 'Responsible', 'Email'],
  'Master:ChargeTypes': ['Type Charge', 'Type Discrepancy'],
  'Master:QueryTypes': ['Concern', 'Type Query'],
  'Master:Statuses': ['Type Statut', 'Require Comment', 'Min Comment Chars', 'Require RefAZ', 'Exigible Fields'],
  DetailSQL: ['Server Name', 'DB Name', 'Username', 'Password', 'Driver', 'Table Name', 'Selected Columns', 'Preset Name', 'Where Clause', 'Row Limit'],
  Admin: ['Username', 'Display Name', 'Email', 'Role', 'Permissions', 'Scenario Matrix', 'Field Schemas', 'SLA Settings', 'Brand Config'],
  Reports500: ['Report ID', 'Category', 'Format', 'Date Filter', 'Export File'],
};

export const FIELD_LIMIT_PRESETS: string[] = [
  'Required non-empty',
  'Min 25 chars',
  'Max 30 chars',
  'Max 50 chars',
  'Max 24 chars',
  'Max 120 chars',
  'YYYY-MM-DD',
  '2 decimals',
  '10-char YYMMDD0001',
  'Max 20 MB PDF',
  'Lookup tblSuppliers',
  'Lookup tblChargeTypes',
  'Lookup tblCompanies',
  'Lookup tblStatuts',
  'Lookup tblQueryTypes',
  'Lookup tblResponsible',
];

export const VISIBLE_TO_GROUPS: string[] = [
  'All Users',
  'All Query Users',
  'All Draft Users',
  'All Request Users',
  'Admin Only',
  'Admin + Coordinators',
  'Admin + Finance Team',
  'Admin + Operations',
  'Restricted (Hidden)',
];

// 20 freight / AP / finance domains × 50 distinct operational situations = 1,000 unique Scenarios & 1,000 unique Concerns
const SCENARIO_DOMAINS: Array<{
  prefix: string;
  domain: string;
  baseScope: ('Query' | 'Request' | 'Draft' | 'Both')[];
  baseCells: Partial<Record<ScenarioCellKey, ScenarioCellMode>>;
}> = [
  { prefix: 'INV', domain: 'Invoice Header', baseScope: ['Query', 'Draft', 'Both'], baseCells: { browseLinkPdf: 'required', nInvoice: 'required', dateInvoice: 'required', amount: 'required', jobNumber: 'optional', typeCharge: 'optional', differenceAmount: 'hidden', comment: 'required' } },
  { prefix: 'PRC', domain: 'Freight Rate & Pricing', baseScope: ['Query', 'Both'], baseCells: { browseLinkPdf: 'required', nInvoice: 'required', dateInvoice: 'required', amount: 'required', jobNumber: 'required', typeCharge: 'required', differenceAmount: 'required', comment: 'required' } },
  { prefix: 'OPS', domain: 'Operations & POD', baseScope: ['Query', 'Request', 'Both'], baseCells: { browseLinkPdf: 'required', nInvoice: 'required', dateInvoice: 'required', amount: 'required', jobNumber: 'required', typeCharge: 'optional', differenceAmount: 'optional', comment: 'required' } },
  { prefix: 'OCN', domain: 'Ocean Freight', baseScope: ['Query', 'Both'], baseCells: { browseLinkPdf: 'required', nInvoice: 'required', dateInvoice: 'required', amount: 'required', jobNumber: 'required', typeCharge: 'required', differenceAmount: 'required', comment: 'required' } },
  { prefix: 'AIR', domain: 'Air Freight', baseScope: ['Query', 'Both'], baseCells: { browseLinkPdf: 'required', nInvoice: 'required', dateInvoice: 'required', amount: 'required', jobNumber: 'required', typeCharge: 'required', differenceAmount: 'required', comment: 'required' } },
  { prefix: 'RDH', domain: 'Road Haulage', baseScope: ['Query', 'Both'], baseCells: { browseLinkPdf: 'required', nInvoice: 'required', dateInvoice: 'required', amount: 'required', jobNumber: 'required', typeCharge: 'required', differenceAmount: 'required', comment: 'required' } },
  { prefix: 'CUS', domain: 'Customs & Duties', baseScope: ['Query', 'Request', 'Both'], baseCells: { browseLinkPdf: 'required', nInvoice: 'required', dateInvoice: 'required', amount: 'required', jobNumber: 'required', typeCharge: 'required', differenceAmount: 'optional', comment: 'required' } },
  { prefix: 'WHS', domain: 'Warehousing & Storage', baseScope: ['Query', 'Both'], baseCells: { browseLinkPdf: 'required', nInvoice: 'required', dateInvoice: 'required', amount: 'required', jobNumber: 'required', typeCharge: 'required', differenceAmount: 'required', comment: 'required' } },
  { prefix: 'ACC', domain: 'Accounting & GL', baseScope: ['Query', 'Request', 'Draft'], baseCells: { browseLinkPdf: 'required', nInvoice: 'required', dateInvoice: 'required', amount: 'required', jobNumber: 'optional', typeCharge: 'optional', differenceAmount: 'required', comment: 'required' } },
  { prefix: 'TAX', domain: 'VAT & Compliance', baseScope: ['Both', 'Query', 'Request'], baseCells: { browseLinkPdf: 'required', nInvoice: 'required', dateInvoice: 'required', amount: 'required', jobNumber: 'hidden', typeCharge: 'optional', differenceAmount: 'required', comment: 'required' } },
  { prefix: 'CRN', domain: 'Credit Notes & Rebates', baseScope: ['Request', 'Both', 'Draft'], baseCells: { browseLinkPdf: 'optional', nInvoice: 'required', dateInvoice: 'required', amount: 'required', jobNumber: 'required', typeCharge: 'required', differenceAmount: 'required', comment: 'required' } },
  { prefix: 'DEM', domain: 'Demurrage & Detention', baseScope: ['Query', 'Both'], baseCells: { browseLinkPdf: 'required', nInvoice: 'required', dateInvoice: 'required', amount: 'required', jobNumber: 'required', typeCharge: 'required', differenceAmount: 'required', comment: 'required' } },
  { prefix: 'SUR', domain: 'Surcharges & Fuel', baseScope: ['Query', 'Both'], baseCells: { browseLinkPdf: 'required', nInvoice: 'required', dateInvoice: 'required', amount: 'required', jobNumber: 'required', typeCharge: 'required', differenceAmount: 'required', comment: 'required' } },
  { prefix: 'FXC', domain: 'Currency & FX', baseScope: ['Query', 'Request', 'Both'], baseCells: { browseLinkPdf: 'required', nInvoice: 'required', dateInvoice: 'required', amount: 'required', jobNumber: 'optional', typeCharge: 'optional', differenceAmount: 'required', comment: 'required' } },
  { prefix: 'EDI', domain: 'EDI & OCR Automation', baseScope: ['Query', 'Draft', 'Request'], baseCells: { browseLinkPdf: 'required', nInvoice: 'required', dateInvoice: 'optional', amount: 'required', jobNumber: 'optional', typeCharge: 'optional', differenceAmount: 'optional', comment: 'required' } },
  { prefix: 'ICO', domain: 'Intercompany & Entity', baseScope: ['Both', 'Draft', 'Request'], baseCells: { browseLinkPdf: 'required', nInvoice: 'required', dateInvoice: 'required', amount: 'required', jobNumber: 'optional', typeCharge: 'optional', differenceAmount: 'required', comment: 'required' } },
  { prefix: 'CLM', domain: 'Claims & Penalties', baseScope: ['Request', 'Query', 'Both'], baseCells: { browseLinkPdf: 'required', nInvoice: 'required', dateInvoice: 'required', amount: 'required', jobNumber: 'required', typeCharge: 'required', differenceAmount: 'required', comment: 'required' } },
  { prefix: 'PAY', domain: 'Payments & Treasury', baseScope: ['Request', 'Query', 'Draft'], baseCells: { browseLinkPdf: 'required', nInvoice: 'required', dateInvoice: 'required', amount: 'required', jobNumber: 'hidden', typeCharge: 'hidden', differenceAmount: 'required', comment: 'required' } },
  { prefix: 'SUP', domain: 'Supplier Master & KYC', baseScope: ['Request', 'Query'], baseCells: { browseLinkPdf: 'optional', nInvoice: 'required', dateInvoice: 'optional', amount: 'optional', jobNumber: 'hidden', typeCharge: 'hidden', differenceAmount: 'hidden', comment: 'required' } },
  { prefix: 'AUD', domain: 'Draft & Audit Control', baseScope: ['Draft', 'Query', 'Request'], baseCells: { browseLinkPdf: 'required', nInvoice: 'required', dateInvoice: 'optional', amount: 'required', jobNumber: 'optional', typeCharge: 'optional', differenceAmount: 'optional', comment: 'optional' } },
];

const SCENARIO_ISSUES: string[] = [
  'Missing Purchase Order',
  'Duplicate Invoice Reference',
  'Rate Tariff Mismatch',
  'Currency Exchange Variance',
  'Wrong Legal Entity Billed',
  'Incorrect Invoice Date',
  'Illegible Scanned Document',
  'Missing Supporting POD',
  'Job Number Not Found',
  'Cancelled Shipment Billed',
  'Unapproved Accessorial Fee',
  'Weight Break Tier Error',
  'Volume Rebate Not Applied',
  'Contract Rate Expired',
  'Spot Quote Not Honoured',
  'Fuel Surcharge Overcharge',
  'Terminal Handling Variance',
  'Port Congestion Fee Check',
  'Free Time Days Discrepancy',
  'Waiting Time Rate Error',
  'Multi-Drop Fee Unapproved',
  'Reefer Plug-In Days Error',
  'Wrong Container Reference',
  'Missing Bill of Lading',
  'Missing Air Waybill (AWB)',
  'Missing Goods Receipt Note',
  'Short Delivery Deduction',
  'Damaged Cargo Offset',
  'Late Delivery SLA Penalty',
  'No-Show Truck Charge',
  'Failed Collection Fee',
  'Pallet Exchange Balance',
  'Wrong Origin / Destination',
  'Missing Export / Import MRN',
  'Incorrect HS Tariff Code',
  'Missing VAT / EORI Number',
  'Reverse Charge VAT Missing',
  'Withholding Tax Deduction',
  'Customs Deferment Mismatch',
  'Brokerage Fee Discrepancy',
  'Physical Exam Storage Fee',
  'Port Health Inspection Fee',
  'T1 Transit Guarantee Fee',
  'ENS / ICS2 Filing Charge',
  'Wrong Cost Center / GL',
  'Accrual vs Actual Variance',
  'Intercompany Recharge Diff',
  'Partial Payment Allocation',
  'Credit Note Pending Issue',
  'Statement Reconciliation Diff',
];

export function createDefaultScenarioMatrix(): ScenarioMatrixRule[] {
  const core: ScenarioMatrixRule[] = [
    {
      id: 'sm-invoice',
      concern: 'SCN-0001 · Invoice Header — Identification & Verification',
      typeQuery: 'Invoice Identification & Verification',
      appliesTo: 'Query',
      visibleTo: 'All Query Users',
      cells: {
        browseLinkPdf: 'required',
        company: 'required',
        supplier: 'required',
        responsable: 'required',
        followUpTarget: 'optional',
        nInvoice: 'required',
        dateInvoice: 'required',
        amount: 'required',
        jobNumber: 'optional',
        typeCharge: 'optional',
        lineAmount: 'optional',
        differenceAmount: 'optional',
        comment: 'required',
        refAZ: 'optional',
      },
    },
    {
      id: 'sm-rate',
      concern: 'SCN-0002 · Pricing — Rate Discrepancy',
      typeQuery: 'Rate Discrepancy',
      appliesTo: 'Both',
      visibleTo: 'All Users',
      cells: {
        browseLinkPdf: 'required',
        company: 'required',
        supplier: 'required',
        responsable: 'required',
        followUpTarget: 'optional',
        nInvoice: 'required',
        dateInvoice: 'required',
        amount: 'required',
        jobNumber: 'required',
        typeCharge: 'required',
        lineAmount: 'required',
        differenceAmount: 'required',
        comment: 'required',
        refAZ: 'optional',
      },
    },
    {
      id: 'sm-pod',
      concern: 'SCN-0003 · Operations — Missing POD / Job Ref',
      typeQuery: 'Missing POD / Job Ref',
      appliesTo: 'Both',
      visibleTo: 'All Users',
      cells: {
        browseLinkPdf: 'required',
        company: 'required',
        supplier: 'required',
        responsable: 'required',
        followUpTarget: 'optional',
        nInvoice: 'required',
        dateInvoice: 'required',
        amount: 'required',
        jobNumber: 'optional',
        typeCharge: 'optional',
        lineAmount: 'optional',
        differenceAmount: 'hidden',
        comment: 'required',
        refAZ: 'optional',
      },
    },
    {
      id: 'sm-dup',
      concern: 'SCN-0004 · Accounting — Duplicate Invoice',
      typeQuery: 'Duplicate Invoice',
      appliesTo: 'Both',
      visibleTo: 'All Users',
      cells: {
        browseLinkPdf: 'required',
        company: 'required',
        supplier: 'required',
        responsable: 'required',
        followUpTarget: 'optional',
        nInvoice: 'required',
        dateInvoice: 'required',
        amount: 'required',
        jobNumber: 'optional',
        typeCharge: 'hidden',
        lineAmount: 'optional',
        differenceAmount: 'required',
        comment: 'required',
        refAZ: 'optional',
      },
    },
    {
      id: 'sm-vat',
      concern: 'SCN-0005 · Compliance — Incorrect VAT / Entity',
      typeQuery: 'Incorrect VAT / Entity',
      appliesTo: 'Both',
      visibleTo: 'All Users',
      cells: {
        browseLinkPdf: 'required',
        company: 'required',
        supplier: 'required',
        responsable: 'required',
        followUpTarget: 'optional',
        nInvoice: 'required',
        dateInvoice: 'required',
        amount: 'required',
        jobNumber: 'hidden',
        typeCharge: 'optional',
        lineAmount: 'optional',
        differenceAmount: 'required',
        comment: 'required',
        refAZ: 'optional',
      },
    },
    {
      id: 'sm-cn',
      concern: 'SCN-0006 · Commercial — Credit Note Requested',
      typeQuery: 'Credit Note Requested',
      appliesTo: 'Both',
      visibleTo: 'All Users',
      cells: {
        browseLinkPdf: 'optional',
        company: 'required',
        supplier: 'required',
        responsable: 'required',
        followUpTarget: 'optional',
        nInvoice: 'required',
        dateInvoice: 'required',
        amount: 'required',
        jobNumber: 'required',
        typeCharge: 'required',
        lineAmount: 'required',
        differenceAmount: 'required',
        comment: 'required',
        refAZ: 'optional',
      },
    },
    {
      id: 'sm-draft-default',
      concern: 'SCN-0007 · Draft — Pre-Posting Verification',
      typeQuery: 'Draft Pre-Posting',
      appliesTo: 'Draft',
      visibleTo: 'All Draft Users',
      cells: {
        browseLinkPdf: 'required',
        company: 'required',
        supplier: 'required',
        responsable: 'optional',
        followUpTarget: 'hidden',
        nInvoice: 'required',
        dateInvoice: 'hidden',
        amount: 'optional',
        jobNumber: 'optional',
        typeCharge: 'hidden',
        lineAmount: 'hidden',
        differenceAmount: 'hidden',
        comment: 'optional',
        refAZ: 'required',
      },
    },
  ];

  const rules: ScenarioMatrixRule[] = [...core];
  let seq = core.length + 1;

  for (let d = 0; d < SCENARIO_DOMAINS.length && rules.length < 1000; d++) {
    const dom = SCENARIO_DOMAINS[d];
    for (let k = 0; k < SCENARIO_ISSUES.length && rules.length < 1000; k++) {
      const issue = SCENARIO_ISSUES[k];
      const appliesTo = dom.baseScope[(d + k) % dom.baseScope.length];
      const code = `SCN-${String(seq).padStart(4, '0')}`;
      const visibleTo =
        appliesTo === 'Draft'
          ? 'All Draft Users'
          : appliesTo === 'Request'
            ? 'All Request Users'
            : appliesTo === 'Query'
              ? 'All Query Users'
              : d === 18 && k % 7 === 0
                ? 'Admin + Finance Team'
                : 'All Users';

      const dateMode: ScenarioCellMode =
        appliesTo === 'Draft' && dom.baseCells.dateInvoice === 'required'
          ? 'optional'
          : dom.baseCells.dateInvoice || 'required';

      rules.push({
        id: `sm-${dom.prefix.toLowerCase()}-${String(seq).padStart(4, '0')}`,
        concern: `${code} · ${dom.domain} — ${issue}`,
        typeQuery: `${dom.prefix}: ${issue}`,
        appliesTo,
        visibleTo,
        cells: {
          browseLinkPdf: dom.baseCells.browseLinkPdf || 'required',
          company: 'required',
          supplier: 'required',
          responsable: appliesTo === 'Draft' ? 'optional' : 'required',
          followUpTarget: appliesTo === 'Draft' ? 'hidden' : 'optional',
          nInvoice: dom.baseCells.nInvoice || 'required',
          dateInvoice: dateMode,
          amount: dom.baseCells.amount || 'required',
          jobNumber: dom.baseCells.jobNumber || 'optional',
          typeCharge: dom.baseCells.typeCharge || 'optional',
          lineAmount: dom.baseCells.amount === 'required' ? 'optional' : 'hidden',
          differenceAmount: dom.baseCells.differenceAmount || 'optional',
          comment: dom.baseCells.comment || 'required',
          refAZ: appliesTo === 'Draft' ? 'required' : 'optional',
        },
      });
      seq += 1;
    }
  }

  return rules.slice(0, 1000);
}

export function resolveScenarioRule(
  matrix: ScenarioMatrixRule[] | undefined,
  typeName: string,
  kind: 'Query' | 'Request' | 'Draft',
  concern?: string
): Record<ScenarioCellKey, ScenarioCellMode> {
  if (!Array.isArray(matrix) || matrix.length === 0) {
    return { ...ALL_REQUIRED_CELLS };
  }
  const normalizedType = typeName.trim().toLowerCase();
  const normalizedConcern = (concern || '').trim().toLowerCase();
  const scopeMatch = (r: ScenarioMatrixRule) => r.appliesTo === kind || r.appliesTo === 'Both';

  if (normalizedConcern && normalizedType) {
    const exactBoth = matrix.find(
      (r) =>
        (r.concern || '').trim().toLowerCase() === normalizedConcern &&
        r.typeQuery.trim().toLowerCase() === normalizedType &&
        scopeMatch(r)
    );
    if (exactBoth?.cells) return { ...ALL_REQUIRED_CELLS, ...exactBoth.cells };
  }

  if (normalizedConcern) {
    const exactConcern = matrix.find(
      (r) => (r.concern || '').trim().toLowerCase() === normalizedConcern && scopeMatch(r)
    );
    if (exactConcern?.cells) return { ...ALL_REQUIRED_CELLS, ...exactConcern.cells };
  }

  if (normalizedType) {
    const exactType = matrix.find(
      (r) => r.typeQuery.trim().toLowerCase() === normalizedType && scopeMatch(r)
    );
    if (exactType?.cells) return { ...ALL_REQUIRED_CELLS, ...exactType.cells };
  }

  if (kind === 'Draft') {
    const draftRule = matrix.find((r) => r.appliesTo === 'Draft');
    if (draftRule?.cells) return { ...ALL_REQUIRED_CELLS, ...draftRule.cells };
  }

  const fallback = normalizedType
    ? matrix.find((r) => r.typeQuery.trim().toLowerCase() === normalizedType)
    : undefined;
  if (fallback?.cells) {
    return { ...ALL_REQUIRED_CELLS, ...fallback.cells };
  }
  return { ...ALL_REQUIRED_CELLS };
}

export const INVOICE_PRIORITY_ORDER: ScenarioCellKey[] = [
  'company',
  'supplier',
  'responsable',
  'followUpTarget',
  'nInvoice',
  'dateInvoice',
  'amount',
  'browseLinkPdf',
  'jobNumber',
  'typeCharge',
  'lineAmount',
  'differenceAmount',
  'comment',
  'refAZ',
];

export function resolveScenarioMatrixEntry(
  matrix: ScenarioMatrixRule[] | undefined,
  typeName: string,
  kind: 'Query' | 'Request' | 'Draft',
  concern?: string
): { cells: Record<ScenarioCellKey, ScenarioCellMode>; rule?: ScenarioMatrixRule } {
  if (!Array.isArray(matrix) || matrix.length === 0) {
    return { cells: { ...ALL_REQUIRED_CELLS } };
  }
  const normalizedType = typeName.trim().toLowerCase();
  const normalizedConcern = (concern || '').trim().toLowerCase();
  const scopeMatch = (r: ScenarioMatrixRule) => r.appliesTo === kind || r.appliesTo === 'Both';

  const rule =
    (normalizedConcern && normalizedType
      ? matrix.find(
          (r) =>
            (r.concern || '').trim().toLowerCase() === normalizedConcern &&
            r.typeQuery.trim().toLowerCase() === normalizedType &&
            scopeMatch(r)
        )
      : undefined) ||
    (normalizedConcern
      ? matrix.find((r) => (r.concern || '').trim().toLowerCase() === normalizedConcern && scopeMatch(r))
      : undefined) ||
    (normalizedType
      ? matrix.find((r) => r.typeQuery.trim().toLowerCase() === normalizedType && scopeMatch(r))
      : undefined) ||
    (kind === 'Draft' ? matrix.find((r) => r.appliesTo === 'Draft') : undefined) ||
    (normalizedType ? matrix.find((r) => r.typeQuery.trim().toLowerCase() === normalizedType) : undefined);

  return {
    cells: rule?.cells ? { ...ALL_REQUIRED_CELLS, ...rule.cells } : { ...ALL_REQUIRED_CELLS },
    rule,
  };
}

/**
 * Returns visible scenario columns sorted with 'required' fields first,
 * then 'optional', following Invoice identification priority order.
 * Completely omits any cell whose mode is 'hidden' across all active line rules.
 */
export function getOrderedVisibleScenarioMeta(
  lineRules: Record<ScenarioCellKey, ScenarioCellMode>[]
): (ScenarioCellMeta & { mode: 'required' | 'optional' })[] {
  const effectiveRules = lineRules.length > 0 ? lineRules : [ALL_REQUIRED_CELLS];
  const visible: (ScenarioCellMeta & { mode: 'required' | 'optional' })[] = [];

  for (const meta of SCENARIO_CELL_META) {
    const modes = effectiveRules.map((r) => r[meta.key] || 'required');
    if (modes.every((m) => m === 'hidden')) continue;
    const aggMode: 'required' | 'optional' = modes.some((m) => m === 'required') ? 'required' : 'optional';
    visible.push({ ...meta, mode: aggMode });
  }

  visible.sort((a, b) => {
    const rankDiff = (a.mode === 'required' ? 0 : 1) - (b.mode === 'required' ? 0 : 1);
    if (rankDiff !== 0) return rankDiff;
    const ia = INVOICE_PRIORITY_ORDER.indexOf(a.key);
    const ib = INVOICE_PRIORITY_ORDER.indexOf(b.key);
    return (ia === -1 ? 99 : ia) - (ib === -1 ? 99 : ib);
  });

  return visible;
}
