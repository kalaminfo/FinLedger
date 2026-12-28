import type {
  DatasetSnapshot,
  DecisionRecord,
  EdiTransactionRecord,
  WorkbookData,
} from '../types';

export function createInitialEdiTransactions(): EdiTransactionRecord[] {
  return [
    {
      id: 'edi-1',
      messageType: '810',
      sender: 'SUP-AFL01 (Atlantic Freight)',
      receiver: 'BBL-IE (FinLedger IE)',
      reference: 'INV-AFL-2026-8841',
      status: 'Processed',
      ackStatus: '997 Accepted',
      retryCount: 0,
      durationMs: 410,
      transmittedAt: '2026-12-06 08:14:22',
      amount: 4820.5,
    },
    {
      id: 'edi-2',
      messageType: '850',
      sender: 'BBL-UK (FinLedger UK)',
      receiver: 'SUP-TMH03 (Thames Maritime)',
      reference: 'PO-UK-2026-1190',
      status: 'Acknowledged',
      ackStatus: '855 + 997 Confirmed',
      retryCount: 0,
      durationMs: 285,
      transmittedAt: '2026-12-06 09:02:11',
      amount: 3150.0,
    },
    {
      id: 'edi-3',
      messageType: '810',
      sender: 'SUP-ETE05 (EuroTrans GmbH)',
      receiver: 'EFS-EU (FinLedger EFS)',
      reference: 'INV-ETE-90412',
      status: 'Failed',
      ackStatus: '999 Rejected',
      errorCode: 'ERR-EDI-412 · Tariff Tax Code Mismatch',
      retryCount: 2,
      durationMs: 1840,
      transmittedAt: '2026-12-06 10:45:09',
      amount: 6490.0,
    },
    {
      id: 'edi-4',
      messageType: '856',
      sender: 'SUP-DPT02 (Dublin Port)',
      receiver: 'BBL-IE (FinLedger IE)',
      reference: 'ASN-DPT-44109',
      status: 'Processed',
      ackStatus: '997 Accepted',
      retryCount: 0,
      durationMs: 320,
      transmittedAt: '2026-12-06 11:20:44',
      amount: 1920.75,
    },
    {
      id: 'edi-5',
      messageType: '820',
      sender: 'EFS-EU Treasury',
      receiver: 'SUP-RCD06 (Rotterdam Depot)',
      reference: 'PAY-EFS-2026-071',
      status: 'Processed',
      ackStatus: '997 Accepted',
      retryCount: 0,
      durationMs: 520,
      transmittedAt: '2026-12-06 13:05:18',
      amount: 2840.0,
    },
    {
      id: 'edi-6',
      messageType: '810',
      sender: 'SUP-MCB04 (Midlands Customs)',
      receiver: 'BBL-UK (FinLedger UK)',
      reference: 'INV-MCB-55301',
      status: 'Pending Ack',
      ackStatus: 'Awaiting 997',
      errorCode: 'WARN-TIM-104 · Delayed AS2 MDN',
      retryCount: 1,
      durationMs: 2410,
      transmittedAt: '2026-12-07 07:40:00',
      amount: 2145.25,
    },
    {
      id: 'edi-7',
      messageType: '846',
      sender: 'SUP-RCD06 (Rotterdam Depot)',
      receiver: 'EFS-EU (FinLedger EFS)',
      reference: 'INVENTORY-RCD-W49',
      status: 'Processed',
      ackStatus: '997 Accepted',
      retryCount: 0,
      durationMs: 390,
      transmittedAt: '2026-12-07 08:15:30',
      amount: 0,
    },
    {
      id: 'edi-8',
      messageType: '997',
      sender: 'BBL-IE EDI Gateway',
      receiver: 'SUP-AFL01 (Atlantic Freight)',
      reference: 'ACK-997-8841',
      status: 'Acknowledged',
      ackStatus: 'Functional Ack Sent',
      retryCount: 0,
      durationMs: 95,
      transmittedAt: '2026-12-07 09:10:02',
      amount: 0,
    },
  ];
}

export function createInitialDecisions(): DecisionRecord[] {
  return [
    {
      id: 'dec-1',
      ref: 'DEC-2026-01',
      title: 'Escalate Overdue BBL / EFS Rate Discrepancy Queries (>10 Days)',
      problem: 'Multiple carrier rate overcharge queries exceed the 10-day critical SLA threshold without confirmed credit note commitments.',
      evidence: 'Query Aging Register + EDI 810 variance logs totaling material disputed accruals across BBL & EFS.',
      financialImpact: 'High accrual exposure blocking month-end freight margin close.',
      operationalImpact: 'AP vendor payment hold impacts upcoming container releases.',
      riskLevel: 'CRITICAL',
      options: ['Issue 48h Escalation Notice & Freeze Auto-Pay', 'Approve Partial Short-Pay Settlement', 'Defer Until Next Weekly Carrier Review'],
      recommendedAction: 'Issue 48h Escalation Notice & Freeze Auto-Pay for all lines exceeding 10 days open.',
      owner: 'Claire Brennan',
      status: 'Pending',
      deadline: '2026-12-10',
      updatedAt: '2026-12-07 08:30:00',
      updatedBy: 'Control Tower Engine',
    },
    {
      id: 'dec-2',
      ref: 'DEC-2026-02',
      title: 'Clear Month-End Pre-Posting Draft Invoice Backlog (>7 Days)',
      problem: 'Draft invoices past 7 days remain unposted in pre-posting queue and are missing final GL ERP extraction.',
      evidence: 'Draft Register aging count and RefAZ staging timestamps.',
      financialImpact: 'Unrecognized AP liability requiring manual accrual journal entry.',
      operationalImpact: 'High workload spike for AP-IE and AP-UK prior to cutoff.',
      riskLevel: 'HIGH',
      options: ['Fast-Track Post Matched RefAZ Batch', 'Convert Unmatched Drafts to Queries', 'Hold for Supplier Re-issue'],
      recommendedAction: 'Fast-Track Post Matched RefAZ Batch and auto-route unmatched items to New Query.',
      owner: 'Hannah Bennett',
      status: 'Pending',
      deadline: '2026-12-09',
      updatedAt: '2026-12-07 08:35:00',
      updatedBy: 'Control Tower Engine',
    },
    {
      id: 'dec-3',
      ref: 'DEC-2026-03',
      title: 'Resolve EDI 810 Rejection (ERR-EDI-412) on EuroTrans Express GmbH',
      problem: 'Incoming EDI 810 failed automated tax-code mapping and triggered 999 Functional Rejection.',
      evidence: 'EDI Gateway Log EDI-3 · Reference INV-ETE-90412 · Amount 6,490.00.',
      financialImpact: 'Delayed invoice recognition and potential late payment surcharge.',
      operationalImpact: 'Manual AP verification required in EFS Identification ledger.',
      riskLevel: 'MEDIUM',
      options: ['Remap Tax Table & Retry EDI 810', 'Request Resend via AS2 Partner Portal'],
      recommendedAction: 'Remap Tax Table & Retry EDI 810 inside EDI Monitoring module.',
      owner: 'Karim Mansour',
      status: 'Pending',
      deadline: '2026-12-11',
      updatedAt: '2026-12-07 09:00:00',
      updatedBy: 'Control Tower Engine',
    },
  ];
}

export function createInitialSnapshot(wb: Pick<
  WorkbookData,
  | 'drafts'
  | 'queries'
  | 'requests'
  | 'unposted'
  | 'identificationIE'
  | 'identificationUK'
  | 'identificationEFS'
  | 'querySeqCounter'
  | 'requestSeqCounter'
>): DatasetSnapshot {
  const nowIso = new Date().toISOString();
  const dateTag = nowIso.slice(0, 10);
  return {
    id: 'snap-baseline-init',
    name: `Active Baseline Dataset (${dateTag})`,
    savedAt: nowIso.replace('T', ' ').slice(0, 19),
    dateTag,
    summary: `${(wb.drafts || []).length} Drafts · ${(wb.queries || []).length} Queries · ${(wb.requests || []).length} Requests`,
    data: {
      drafts: JSON.parse(JSON.stringify(wb.drafts || [])),
      queries: JSON.parse(JSON.stringify(wb.queries || [])),
      requests: JSON.parse(JSON.stringify(wb.requests || [])),
      unposted: JSON.parse(JSON.stringify(wb.unposted || [])),
      identificationIE: JSON.parse(JSON.stringify(wb.identificationIE || [])),
      identificationUK: JSON.parse(JSON.stringify(wb.identificationUK || [])),
      identificationEFS: JSON.parse(JSON.stringify(wb.identificationEFS || [])),
      querySeqCounter: wb.querySeqCounter || 0,
      requestSeqCounter: wb.requestSeqCounter || 0,
    },
  };
}
