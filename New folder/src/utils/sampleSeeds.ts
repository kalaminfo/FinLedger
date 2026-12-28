import type {
  DraftRecord,
  QueryLineRecord,
  RequestLineRecord,
  StatusHistoryEntry,
  UnpostedRecord,
} from '../types';
import {
  formatDraftPdfFileName,
  formatQueryPdfFileName,
  formatRequestPdfFileName,
} from './pdfNaming';

function daysAgoIso(days: number, hour = 10): string {
  const d = new Date(Date.now() - days * 86400000);
  d.setHours(hour, 15, 0, 0);
  return d.toISOString();
}

function daysAgoQueryDt(days: number, hour = 10): string {
  const d = new Date(Date.now() - days * 86400000);
  const yyyy = d.getFullYear();
  const mm = String(d.getMonth() + 1).padStart(2, '0');
  const dd = String(d.getDate()).padStart(2, '0');
  const hh = String(hour).padStart(2, '0');
  return `${yyyy}-${mm}-${dd} ${hh}:20:00`;
}

function daysAgoDate(days: number): string {
  return daysAgoIso(days).slice(0, 10);
}

function makeDocId(_prefix: string, days: number, _hour: number, seq: number): string {
  const d = new Date(Date.now() - days * 86400000);
  const yy = String(d.getFullYear()).slice(-2);
  const mm = String(d.getMonth() + 1).padStart(2, '0');
  const dd = String(d.getDate()).padStart(2, '0');
  return `${yy}${mm}${dd}${String(seq).padStart(4, '0')}`;
}

export function generate60SampleRecords(): {
  drafts: DraftRecord[];
  queries: QueryLineRecord[];
  requests: RequestLineRecord[];
  sqlStagingSource: UnpostedRecord[];
  querySeqCounter: number;
  requestSeqCounter: number;
} {
  const companies = [
    { company: 'BBL', team: 'AP-IE', resp: 'Claire Brennan', suppliers: ['Atlantic Freight Logistics Ltd', 'Dublin Port Terminal Services'] },
    { company: 'BBL/1', team: 'AP-UK', resp: 'Hannah Bennett', suppliers: ['Thames Maritime Haulage PLC', 'Midlands Customs Brokerage'] },
    { company: 'EFS', team: 'AP-EFS', resp: 'Karim Mansour', suppliers: ['EuroTrans Express GmbH', 'Rotterdam Container Depot BV'] },
  ];

  const queryTypes = [
    'Rate Discrepancy',
    'Missing POD / Job Ref',
    'Duplicate Invoice',
    'Incorrect VAT / Entity',
    'Credit Note Requested',
  ];

  const chargeTypes = [
    'Ocean Freight',
    'Customs Clearance',
    'Demurrage & Detention',
    'Fuel Surcharge (BAF)',
    'Port Handling (THC)',
  ];

  const statuses = [
    'New',
    'Under Follow-up',
    'Supplier Contacted',
    'Escalated',
    'Credit Note Received',
    'Closed',
  ];

  // Rich 20+ word corporate finance audit comments across all rows
  const comments = [
    'Agreed master tariff rate EUR 1,850 was exceeded by billed EUR 2,170 on this ocean shipment; formal rate verification and credit note request transmitted to carrier billing team for settlement prior to month-end close.',
    'Missing signed CMR and delivery proof of delivery documentation for the referenced freight job; operations and supplier account manager contacted to provide stamped receiver backup before accounts payable release.',
    'Suspected duplicate supplier invoice matching an already settled charge from the prior month batch; ledger cross-check initiated and payment hold placed pending supplier credit confirmation and reconciliation.',
    'VAT entity registration mismatch identified between BBL Ireland and BBL UK legal entities on cross-border customs clearance billing; supplier requested to cancel and re-issue compliant tax invoice immediately.',
    'Billed port demurrage days exceed the agreed five-day contracted free-time window at terminal gate-out; terminal interchange log attached and variance disputed with port agency finance desk.',
    'Fuel adjustment surcharge factor applied at eighteen percent instead of contracted fourth-quarter twelve percent corridor schedule; procurement rate table attached and supplier credit adjustment requested.',
    'Supplier accounts receivable confirmed credit note issuance for overbilled terminal handling and documentation fees; awaiting official PDF credit memo before releasing remaining net payable balance.',
    'High-value freight rate variance escalated to regional Procurement Director and supplier commercial lead following unresolved invoice follow-up beyond standard target resolution window across two billing cycles.',
  ];

  const draftComments = [
    'Pre-posting draft invoice received from carrier portal and staged under RefAZ audit verification; verifying agreed tariff lines, customs duties, and supporting waybill attachment prior to ledger posting.',
    'Supplier credit and invoice batch registered for month-end accrual review; pending commercial sign-off on ancillary terminal charges before releasing entry into the purchase ledger.',
    'Draft supplier billing queued for VAT code and cost-center validation against operational job file; supporting PDF document attached and archived in standardized repository format.',
  ];

  // 25 realistic Draft invoices with full header, statusHistory & audit comments
  const draftAges = [0, 1, 1, 2, 2, 3, 3, 4, 4, 5, 5, 6, 6, 7, 8, 8, 9, 10, 11, 12, 12, 13, 14, 15, 16];
  const draftStatuses = ['New', 'Under Follow-up', 'Supplier Contacted', 'New', 'Closed'];
  const drafts: DraftRecord[] = draftAges.map((age, idx) => {
    const c = companies[idx % companies.length];
    const supp = c.suppliers[idx % c.suppliers.length];
    const isCredit = idx % 5 === 4;
    const invNo = `${isCredit ? 'CN' : 'INV'}-2026-${8400 + idx}`;
    const refAZ = `AZ-${c.company.replace('/', '')}-${90100 + idx}`;
    const jobNumber = `JOB-${c.company.replace('/', '')}-${20500 + idx}`;
    const amount = Number((780 + ((idx * 243) % 3400) + 0.25).toFixed(2));
    const createdAt = daysAgoIso(age, 9 + (idx % 7));
    const createdDt = createdAt.replace('T', ' ').slice(0, 19);
    const statut = draftStatuses[idx % draftStatuses.length];
    const stdName = formatDraftPdfFileName({
      company: c.company,
      supplier: supp,
      createdAt,
      refAZ,
      invoiceCreditNo: invNo,
    });
    const history: StatusHistoryEntry[] = [
      {
        id: `dsh-${idx + 1}-1`,
        fromStatus: 'Created',
        toStatus: 'New',
        changedAt: createdDt,
        changedBy: c.resp,
        note: `Draft registered under key ${refAZ}`,
      },
    ];
    if (statut !== 'New') {
      history.push({
        id: `dsh-${idx + 1}-2`,
        fromStatus: 'New',
        toStatus: statut,
        changedAt: daysAgoQueryDt(Math.max(0, Math.floor(age / 2)), 14),
        changedBy: c.resp,
        note: 'Pre-posting verification update logged by AP coordinator',
      });
    }

    return {
      id: `drf-seed-${idx + 1}`,
      company: c.company,
      supplier: supp,
      invoiceCreditNo: invNo,
      refAZ,
      directLink: `C:\\Finance\\Drafts\\${c.company.replace('/', '')}\\${stdName}`,
      pdfFileName: stdName,
      amount,
      jobNumber,
      statut,
      comment: draftComments[idx % draftComments.length],
      statusHistory: history,
      createdAt,
      createdBy: c.resp,
    };
  });

  // 35 realistic Query invoice lines across unique Query IDs
  const queryAges = [
    0, 0, 1, 1, 2, 2, 3, 3, 4, 4,
    5, 5, 6, 6, 7, 7, 8, 8, 9, 9,
    10, 10, 11, 12, 13, 13, 14, 14, 15, 16,
    16, 17, 17, 18, 19,
  ];

  const queries: QueryLineRecord[] = [];
  let seq = 0;
  let i = 0;
  while (i < queryAges.length) {
    seq += 1;
    const groupSize = i + 1 < queryAges.length && seq % 3 === 1 ? 2 : 1;
    const age = queryAges[i];
    const c = companies[seq % companies.length];
    const supp = c.suppliers[seq % c.suppliers.length];
    const hour = 8 + (seq % 9);
    const idQuery = makeDocId('QR', age, hour, seq);
    const dateHourQuery = daysAgoQueryDt(age, hour);
    const stat =
      age >= 15
        ? (seq % 2 === 0 ? 'Escalated' : 'Under Follow-up')
        : age >= 7
          ? statuses[(seq + 1) % 4]
          : statuses[seq % statuses.length];

    for (let g = 0; g < groupSize; g++) {
      const idx = i + g;
      const invCode = `${supp.slice(0, 3).toUpperCase()}-${44800 + idx}`;
      const dateInvoice = daysAgoDate(age + 4);
      const jobNumber = `JOB-${c.company.replace('/', '')}-${30100 + idx}`;
      const amt = Number((950 + ((idx * 317) % 4800) + 0.5).toFixed(2));
      const diff = Number((85 + ((idx * 137) % 920)).toFixed(2));
      const stdPdfName = formatQueryPdfFileName({
        company: c.company,
        supplier: supp,
        dateInvoice,
        jobNumber,
        idQuery,
        amount: amt,
      });

      const history: StatusHistoryEntry[] = [
        {
          id: `sh-${idx + 1}-1`,
          fromStatus: 'Created',
          toStatus: 'New',
          changedAt: dateHourQuery,
          changedBy: c.resp,
          note: 'Initial query registration',
        },
      ];
      if (stat !== 'New') {
        const midAge = Math.max(0, Math.floor(age / 2));
        if (stat === 'Supplier Contacted' || stat === 'Escalated' || stat === 'Credit Note Received' || stat === 'Closed') {
          history.push({
            id: `sh-${idx + 1}-2`,
            fromStatus: 'New',
            toStatus: 'Under Follow-up',
            changedAt: daysAgoQueryDt(Math.max(0, age - 1), 11),
            changedBy: c.resp,
          });
        }
        if (stat === 'Escalated' || stat === 'Credit Note Received' || stat === 'Closed') {
          history.push({
            id: `sh-${idx + 1}-3`,
            fromStatus: 'Under Follow-up',
            toStatus: 'Supplier Contacted',
            changedAt: daysAgoQueryDt(midAge, 14),
            changedBy: c.resp,
          });
        }
        const lastPrev = history[history.length - 1].toStatus;
        if (lastPrev !== stat) {
          history.push({
            id: `sh-${idx + 1}-4`,
            fromStatus: lastPrev,
            toStatus: stat,
            changedAt: daysAgoQueryDt(Math.max(0, Math.floor(midAge / 2)), 16),
            changedBy: stat === 'Escalated' ? 'Finance Manager' : c.resp,
          });
        }
      }

      queries.push({
        id: `ql-seed-${idx + 1}`,
        idQuery,
        dateHourQuery,
        company: c.company,
        supplier: supp,
        team: c.team,
        responsable: c.resp,
        numberInvoicesQuery: groupSize,
        browseLinkPdf: `C:\\Finance\\Queries\\${idQuery}\\${stdPdfName}`,
        pdfFileName: stdPdfName,
        nInvoice: invCode,
        dateInvoice,
        amount: amt,
        typeQuery: queryTypes[idx % queryTypes.length],
        jobNumber,
        typeCharge: chargeTypes[idx % chargeTypes.length],
        differenceAmount: diff,
        comment: comments[idx % comments.length],
        statut: stat,
        createdBy: c.resp,
        statusHistory: history,
      });
    }
    i += groupSize;
  }

  // 10 realistic Request records (mirroring Query structure with REQ IDs)
  const requestAges = [0, 1, 2, 3, 4, 6, 8, 10, 12, 15];
  const requests: RequestLineRecord[] = requestAges.map((age, rIdx) => {
    const reqSeq = rIdx + 1;
    const c = companies[rIdx % companies.length];
    const supp = c.suppliers[rIdx % c.suppliers.length];
    const hour = 9 + (rIdx % 7);
    const idRequest = makeDocId('REQ', age, hour, reqSeq);
    const dateHourRequest = daysAgoQueryDt(age, hour);
    const dateInvoice = daysAgoDate(age + 2);
    const invCode = `REQ-${supp.slice(0, 3).toUpperCase()}-${66100 + rIdx}`;
    const jobNumber = `JOB-${c.company.replace('/', '')}-${40500 + rIdx}`;
    const amt = Number((1120 + ((rIdx * 289) % 3900) + 0.75).toFixed(2));
    const diff = Number((60 + ((rIdx * 95) % 480)).toFixed(2));
    const stat = statuses[rIdx % statuses.length];
    const stdPdf = formatRequestPdfFileName({
      company: c.company,
      supplier: supp,
      dateInvoice,
      jobNumber,
      idRequest,
      amount: amt,
    });
    const history: StatusHistoryEntry[] = [
      {
        id: `rsh-${reqSeq}-1`,
        fromStatus: 'Created',
        toStatus: 'New',
        changedAt: dateHourRequest,
        changedBy: c.resp,
        note: 'Initial finance request submission',
      },
    ];
    if (stat !== 'New') {
      history.push({
        id: `rsh-${reqSeq}-2`,
        fromStatus: 'New',
        toStatus: stat,
        changedAt: daysAgoQueryDt(Math.max(0, Math.floor(age / 2)), 15),
        changedBy: c.resp,
        note: 'Request status progressed during AP team review',
      });
    }
    return {
      id: `req-seed-${reqSeq}`,
      idRequest,
      dateHourRequest,
      company: c.company,
      supplier: supp,
      team: c.team,
      responsable: c.resp,
      numberDocuments: 1,
      browseLinkPdf: `C:\\Finance\\Requests\\${idRequest}\\${stdPdf}`,
      pdfFileName: stdPdf,
      nInvoice: invCode,
      dateInvoice,
      amount: amt,
      typeRequest: queryTypes[rIdx % queryTypes.length],
      jobNumber,
      typeCharge: chargeTypes[rIdx % chargeTypes.length],
      differenceAmount: diff,
      comment: comments[(rIdx + 2) % comments.length],
      statut: stat,
      createdBy: c.resp,
      statusHistory: history,
    };
  });

  const sqlStagingSource: UnpostedRecord[] = [
    { id: 'sql-1', Ledger: 'Purchase Ledger', TransactionDescription: 'Purchase Invoice - Sea Freight', TheirReference: 'AFL-44988', Queried: 'No', Name: 'Atlantic Freight Logistics Ltd', AccountNumberSource: 'SUP-AFL01', CreatedDate: daysAgoDate(2), Date: daysAgoDate(5), CompanyCode: 'BBL', OurReference: 'PI-IE-26001' },
    { id: 'sql-2', Ledger: 'Purchase Ledger', TransactionDescription: 'Purchase Credit Note - Adjustment', TheirReference: 'DPT-CR-102', Queried: 'No', Name: 'Dublin Port Terminal Services', AccountNumberSource: 'SUP-DPT02', CreatedDate: daysAgoDate(3), Date: daysAgoDate(6), CompanyCode: 'BBL', OurReference: 'PC-IE-26002' },
    { id: 'sql-3', Ledger: 'Purchase Ledger', TransactionDescription: 'Supplier Invoice - UK Haulage', TheirReference: 'TMH-77821', Queried: 'Yes', Name: 'Thames Maritime Haulage PLC', AccountNumberSource: 'SUP-TMH03', CreatedDate: daysAgoDate(1), Date: daysAgoDate(4), CompanyCode: 'BBL/1', OurReference: 'PI-UK-26003' },
    { id: 'sql-4', Ledger: 'Purchase Ledger', TransactionDescription: 'Customs Brokerage Invoice', TheirReference: 'MCB-5540', Queried: 'No', Name: 'Midlands Customs Brokerage', AccountNumberSource: 'SUP-MCB04', CreatedDate: daysAgoDate(4), Date: daysAgoDate(7), CompanyCode: 'BBL/1', OurReference: 'PI-UK-26004' },
    { id: 'sql-5', Ledger: 'Purchase Ledger', TransactionDescription: 'Purchase Invoice - EU Express', TheirReference: 'ETX-99102', Queried: 'No', Name: 'EuroTrans Express GmbH', AccountNumberSource: 'SUP-ETE05', CreatedDate: daysAgoDate(2), Date: daysAgoDate(5), CompanyCode: 'EFS', OurReference: 'PI-EFS-26005' },
    { id: 'sql-6', Ledger: 'Purchase Ledger', TransactionDescription: 'Purchase Credit Note - Depot Rebate', TheirReference: 'RCD-CN-31', Queried: 'No', Name: 'Rotterdam Container Depot BV', AccountNumberSource: 'SUP-RCD06', CreatedDate: daysAgoDate(5), Date: daysAgoDate(8), CompanyCode: 'EFS', OurReference: 'PC-EFS-26006' },
    { id: 'sql-7', Ledger: 'Purchase Ledger', TransactionDescription: 'Purchase Invoice - Port Storage', TheirReference: 'AFL-45011', Queried: 'No', Name: 'Atlantic Freight Logistics Ltd', AccountNumberSource: 'SUP-AFL01', CreatedDate: daysAgoDate(1), Date: daysAgoDate(3), CompanyCode: 'BBL', OurReference: 'PI-IE-26007' },
    { id: 'sql-8', Ledger: 'Purchase Ledger', TransactionDescription: 'Purchase Invoice - UK Port THC', TheirReference: 'TMH-77905', Queried: 'No', Name: 'Thames Maritime Haulage PLC', AccountNumberSource: 'SUP-TMH03', CreatedDate: daysAgoDate(2), Date: daysAgoDate(4), CompanyCode: 'BBL/1', OurReference: 'PI-UK-26008' },
    { id: 'sql-9', Ledger: 'Purchase Ledger', TransactionDescription: 'Purchase Invoice - Linehaul DE', TheirReference: 'ETX-99210', Queried: 'Yes', Name: 'EuroTrans Express GmbH', AccountNumberSource: 'SUP-ETE05', CreatedDate: daysAgoDate(6), Date: daysAgoDate(9), CompanyCode: 'EFS', OurReference: 'PI-EFS-26009' },
    { id: 'sql-10', Ledger: 'Sales Ledger', TransactionDescription: 'Sales Invoice - Customer Billing', TheirReference: 'CUST-991', Queried: 'No', Name: 'Global Retail Ireland', AccountNumberSource: 'CUS-GRI01', CreatedDate: daysAgoDate(1), Date: daysAgoDate(2), CompanyCode: 'BBL', OurReference: 'SI-IE-99100' },
    { id: 'sql-11', Ledger: 'Purchase Ledger', TransactionDescription: 'Purchase Invoice - Intercompany', TheirReference: 'HOLD-201', Queried: 'No', Name: 'Nordic Holding AS', AccountNumberSource: 'SUP-NOR01', CreatedDate: daysAgoDate(2), Date: daysAgoDate(5), CompanyCode: 'NOR', OurReference: 'PI-NOR-1001' },
  ];

  return {
    drafts,
    queries,
    requests,
    sqlStagingSource,
    querySeqCounter: seq,
    requestSeqCounter: requests.length,
  };
}
