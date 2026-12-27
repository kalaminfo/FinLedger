import React, { useMemo, useState } from 'react';
import {
  Activity,
  AlertTriangle,
  ClipboardCheck,
  Cpu,
  Download,
  FileSpreadsheet,
  GitBranch,
  History,
  Landmark,
  RefreshCw,
  ShieldAlert,
} from 'lucide-react';
import type {
  DecisionRecord,
  EdiTransactionRecord,
  ScreenKey,
  UserAccount,
  WorkbookData,
} from '../types';
import { api } from '../utils/api';
import { parseTimestampMs } from '../utils/lifecycleAnalysis';
import { exportTableToCsv } from '../utils/localFolderSync';
import { getDraftSlaLevel, getQuerySlaLevel } from '../utils/slaHelpers';
import { exportTableToExcel, exportTableToPdf } from '../utils/tableExports';

interface EnterpriseViewProps {
  screen: Extract<
    ScreenKey,
    | 'finance_hub'
    | 'edi_monitoring'
    | 'erp_integration'
    | 'workflow_diagrams'
    | 'approvals_center'
    | 'priorities_alerts'
    | 'decision_center'
    | 'audit_trail'
  >;
  workbook: WorkbookData;
  user: UserAccount;
  externalSearch?: string;
  onNavigate: (s: ScreenKey) => void;
  onEdiUpdated: (rows: EdiTransactionRecord[]) => void;
  onDecisionsUpdated: (rows: DecisionRecord[]) => void;
  onApproveDraft?: (draftId: string, nextStatus: string) => Promise<void>;
  onApproveQuery?: (queryId: string, nextStatus: string) => Promise<void>;
  onApproveRequest?: (requestId: string, nextStatus: string) => Promise<void>;
}

export const EnterpriseControlViews: React.FC<EnterpriseViewProps> = ({
  screen,
  workbook,
  externalSearch,
  onNavigate,
  onEdiUpdated,
  onDecisionsUpdated,
  onApproveDraft,
  onApproveQuery,
  onApproveRequest,
}) => {
  const [finTab, setFinTab] = useState<
    | 'rev'
    | 'budget'
    | 'cash'
    | 'invoices'
    | 'payments'
    | 'po'
    | 'balances'
    | 'recon'
    | 'forecast'
    | 'risk'
  >('rev');
  const [retryingEdiId, setRetryingEdiId] = useState<string | null>(null);
  const [selectedEdi, setSelectedEdi] = useState<EdiTransactionRecord | null>(null);
  const [wfTab, setWfTab] = useState<
    'erp' | 'edi' | 'query' | 'request' | 'fin_app' | 'escalation' | 'deps'
  >('query');
  const [activeNodeInfo, setActiveNodeInfo] = useState<{
    step: string;
    owner: string;
    sla: string;
    condition: string;
    exception: string;
    targetScreen: ScreenKey;
  } | null>(null);
  const [decisionNote, setDecisionNote] = useState('');
  const [updatingDecId, setUpdatingDecId] = useState<string | null>(null);
  const [busyApproveId, setBusyApproveId] = useState<string | null>(null);

  const searchLow = (externalSearch || '').trim().toLowerCase();

  // ---------------- 1. FINANCE HUB (10 Sub-modules) ----------------
  const financeMetrics = useMemo(() => {
    const queries = workbook.queries || [];
    const drafts = workbook.drafts || [];
    const requests = workbook.requests || [];
    const totalBilled = queries.reduce((s, q) => s + (Number(q.amount) || 0), 0);
    const totalVariance = queries.reduce((s, q) => s + (Number(q.differenceAmount) || 0), 0);
    const totalDrafts = drafts.reduce((s, d) => s + (Number(d.amount) || 0), 0);
    const totalReq = requests.reduce((s, r) => s + (Number(r.amount) || 0), 0);
    const closedRecovered = queries
      .filter((q) => q.statut === 'Closed' || q.statut === 'Credit Note Received')
      .reduce((s, q) => s + (Number(q.differenceAmount) || 0), 0);

    const bySupplier = new Map<string, { billed: number; disputed: number; drafts: number; count: number }>();
    for (const q of queries) {
      const c = bySupplier.get(q.supplier) || { billed: 0, disputed: 0, drafts: 0, count: 0 };
      c.billed += Number(q.amount) || 0;
      c.disputed += Number(q.differenceAmount) || 0;
      c.count += 1;
      bySupplier.set(q.supplier, c);
    }
    for (const d of drafts) {
      const c = bySupplier.get(d.supplier) || { billed: 0, disputed: 0, drafts: 0, count: 0 };
      c.drafts += Number(d.amount) || 0;
      c.count += 1;
      bySupplier.set(d.supplier, c);
    }

    return {
      totalBilled,
      totalVariance,
      totalDrafts,
      totalReq,
      closedRecovered,
      netPayable: Math.max(0, totalBilled + totalDrafts - closedRecovered),
      supplierRows: Array.from(bySupplier.entries()).sort((a, b) => b[1].disputed - a[1].disputed),
    };
  }, [workbook]);

  // ---------------- 2. PRIORITY ENGINE ----------------
  const priorityItems = useMemo(() => {
    const now = Date.now();
    const items: {
      id: string;
      level: 'CRITICAL' | 'HIGH' | 'MEDIUM' | 'LOW';
      type: string;
      ref: string;
      company: string;
      supplier: string;
      owner: string;
      reason: string;
      impact: string;
      action: string;
      target: ScreenKey;
    }[] = [];

    for (const q of workbook.queries) {
      const sla = getQuerySlaLevel(q.dateHourQuery, q.statut, workbook.slaSettings).level;
      const diff = Number(q.differenceAmount) || 0;
      if (q.statut === 'Closed' || q.statut === 'Credit Note Received') continue;
      const level: 'CRITICAL' | 'HIGH' | 'MEDIUM' | 'LOW' =
        sla === 'critical' || q.statut === 'Escalated'
          ? 'CRITICAL'
          : sla === 'warning' || diff >= 400
            ? 'HIGH'
            : diff >= 150
              ? 'MEDIUM'
              : 'LOW';
      const ageDays = Math.max(
        0,
        Math.floor((now - (parseTimestampMs(q.dateHourQuery) || now)) / 86_400_000)
      );
      items.push({
        id: `pq-${q.id}`,
        level,
        type: 'Query',
        ref: q.idQuery,
        company: q.company,
        supplier: q.supplier,
        owner: q.responsable,
        reason: `Open ${ageDays}d (SLA critical ${workbook.slaSettings.queryCriticalDays}d) · Variance ${diff.toFixed(2)}`,
        impact: `Billed invoice ${q.nInvoice} accrual exposure ${q.amount.toFixed(2)}`,
        action: level === 'CRITICAL' ? 'Escalate supplier credit demand' : 'Follow up AP status',
        target: 'query_followup',
      });
    }

    for (const d of workbook.drafts) {
      const sla = getDraftSlaLevel(d.createdAt, workbook.slaSettings).level;
      if (d.statut === 'Closed') continue;
      const ageDays = Math.max(0, Math.floor((now - (parseTimestampMs(d.createdAt) || now)) / 86_400_000));
      if (sla === 'normal' && ageDays < 2) continue;
      const level: 'CRITICAL' | 'HIGH' | 'MEDIUM' | 'LOW' =
        sla === 'critical' ? 'CRITICAL' : sla === 'warning' ? 'HIGH' : 'MEDIUM';
      items.push({
        id: `pd-${d.id}`,
        level,
        type: 'Draft',
        ref: d.refAZ,
        company: d.company,
        supplier: d.supplier,
        owner: d.createdBy,
        reason: `Unposted draft ${ageDays}d (Threshold ${workbook.slaSettings.draftCriticalDays}d)`,
        impact: `Month-end AP staging accrual ${(Number(d.amount) || 0).toFixed(2)}`,
        action: 'Review RefAZ and advance to posting',
        target: 'draft',
      });
    }

    const order = { CRITICAL: 0, HIGH: 1, MEDIUM: 2, LOW: 3 };
    return items.sort((a, b) => order[a.level] - order[b.level]);
  }, [workbook]);

  // ---------------- 3. GLOBAL AUDIT TRAIL ----------------
  const auditRows = useMemo(() => {
    const out: {
      at: string;
      module: string;
      ref: string;
      party: string;
      transition: string;
      user: string;
      note: string;
    }[] = [];

    for (const q of workbook.queries) {
      for (const h of q.statusHistory || []) {
        out.push({
          at: h.changedAt,
          module: 'Query',
          ref: q.idQuery,
          party: `${q.company} · ${q.supplier}`,
          transition: `${h.fromStatus} -> ${h.toStatus}`,
          user: h.changedBy,
          note: h.note || q.nInvoice,
        });
      }
    }
    for (const d of workbook.drafts) {
      for (const h of d.statusHistory || []) {
        out.push({
          at: h.changedAt,
          module: 'Draft',
          ref: d.refAZ,
          party: `${d.company} · ${d.supplier}`,
          transition: `${h.fromStatus} -> ${h.toStatus}`,
          user: h.changedBy,
          note: h.note || d.invoiceCreditNo,
        });
      }
    }
    for (const r of workbook.requests || []) {
      for (const h of r.statusHistory || []) {
        out.push({
          at: h.changedAt,
          module: 'Request',
          ref: r.idRequest,
          party: `${r.company} · ${r.supplier}`,
          transition: `${h.fromStatus} -> ${h.toStatus}`,
          user: h.changedBy,
          note: h.note || r.nInvoice,
        });
      }
    }
    for (const dec of workbook.decisions || []) {
      out.push({
        at: dec.updatedAt,
        module: 'Decision',
        ref: dec.ref,
        party: dec.title,
        transition: `${dec.riskLevel} -> ${dec.status}`,
        user: dec.updatedBy,
        note: dec.decisionNote || dec.recommendedAction,
      });
    }

    out.sort((a, b) => (parseTimestampMs(b.at) || 0) - (parseTimestampMs(a.at) || 0));
    if (!searchLow) return out;
    return out.filter((r) =>
      `${r.module} ${r.ref} ${r.party} ${r.transition} ${r.user} ${r.note}`.toLowerCase().includes(searchLow)
    );
  }, [workbook, searchLow]);

  // =========================================================================
  // RENDERERS BY SCREEN
  // =========================================================================

  if (screen === 'finance_hub') {
    const finTabs: { key: typeof finTab; label: string }[] = [
      { key: 'rev', label: 'Revenue & Expenses' },
      { key: 'budget', label: 'Budget vs Actual' },
      { key: 'cash', label: 'Cash Flow' },
      { key: 'invoices', label: 'Invoice Management' },
      { key: 'payments', label: 'Payment Tracking' },
      { key: 'po', label: 'Purchase Orders' },
      { key: 'balances', label: 'Supplier Balances' },
      { key: 'recon', label: 'Financial Reconciliation' },
      { key: 'forecast', label: 'Forecasting' },
      { key: 'risk', label: 'Risk Analysis' },
    ];

    return (
      <div className="space-y-4">
        <div className="bg-slate-900 text-white px-5 py-3.5 rounded-lg flex flex-wrap items-center justify-between gap-3">
          <div className="flex items-center gap-2.5">
            <Landmark className="w-4 h-4 text-blue-400" />
            <div>
              <h2 className="text-sm font-semibold">Finance &amp; Cash Control Suite (10 Financial Sub-Modules)</h2>
              <p className="text-[11px] text-slate-400">
                Real-time AP/AR Exposure, Supplier Balances, Reconciliation &amp; Freight Cash Flow Forecast
              </p>
            </div>
          </div>
          <div className="flex items-center gap-1.5">
            <button
              type="button"
              onClick={() =>
                exportTableToExcel(
                  'Finance_Supplier_Balances.xls',
                  'Supplier Balances',
                  ['Supplier', 'Lines', 'Billed Volume', 'Draft Staged', 'Disputed Variance'],
                  financeMetrics.supplierRows.map(([sup, v]) => [
                    sup,
                    v.count,
                    Number(v.billed.toFixed(2)),
                    Number(v.drafts.toFixed(2)),
                    Number(v.disputed.toFixed(2)),
                  ])
                )
              }
              className="px-2.5 py-1.5 bg-emerald-800 hover:bg-emerald-700 text-white text-xs font-semibold rounded inline-flex items-center gap-1"
            >
              <FileSpreadsheet className="w-3.5 h-3.5" />
              Excel
            </button>
            <button
              type="button"
              onClick={() =>
                exportTableToPdf(
                  'Finance_Supplier_Balances.pdf',
                  'FinLedger Finance Hub — Supplier Exposure',
                  ['Supplier', 'Lines', 'Billed Volume', 'Draft Staged', 'Disputed Variance'],
                  financeMetrics.supplierRows.map(([sup, v]) => [
                    sup,
                    v.count,
                    v.billed.toFixed(2),
                    v.drafts.toFixed(2),
                    v.disputed.toFixed(2),
                  ])
                )
              }
              className="px-2.5 py-1.5 bg-blue-700 hover:bg-blue-600 text-white text-xs font-semibold rounded inline-flex items-center gap-1"
            >
              <Download className="w-3.5 h-3.5" />
              PDF
            </button>
          </div>
        </div>

        {/* 10 Finance Tabs */}
        <div className="bg-white border border-slate-200 rounded-lg p-2 flex flex-wrap gap-1">
          {finTabs.map((t) => (
            <button
              key={t.key}
              type="button"
              onClick={() => setFinTab(t.key)}
              className={`px-2.5 py-1.5 text-xs font-semibold rounded whitespace-nowrap ${
                finTab === t.key ? 'bg-blue-800 text-white' : 'bg-slate-50 hover:bg-slate-100 text-slate-700'
              }`}
            >
              {t.label}
            </button>
          ))}
        </div>

        {/* Top Financial Summary Strip */}
        <div className="grid grid-cols-2 lg:grid-cols-5 gap-3">
          <div className="bg-white border border-slate-200 rounded-lg p-3">
            <div className="text-[11px] text-slate-500">Billed Queries Volume</div>
            <div className="text-lg font-mono font-bold text-slate-900 tabular-nums mt-0.5">
              {financeMetrics.totalBilled.toLocaleString('en-US', { minimumFractionDigits: 2 })}
            </div>
          </div>
          <div className="bg-white border border-slate-200 rounded-lg p-3">
            <div className="text-[11px] text-slate-500">Staged Draft Accruals</div>
            <div className="text-lg font-mono font-bold text-slate-900 tabular-nums mt-0.5">
              {financeMetrics.totalDrafts.toLocaleString('en-US', { minimumFractionDigits: 2 })}
            </div>
          </div>
          <div className="bg-white border border-slate-200 rounded-lg p-3">
            <div className="text-[11px] text-slate-500">Disputed Variance Held</div>
            <div className="text-lg font-mono font-bold text-amber-800 tabular-nums mt-0.5">
              {financeMetrics.totalVariance.toLocaleString('en-US', { minimumFractionDigits: 2 })}
            </div>
          </div>
          <div className="bg-white border border-slate-200 rounded-lg p-3">
            <div className="text-[11px] text-slate-500">Credits Recovered</div>
            <div className="text-lg font-mono font-bold text-emerald-800 tabular-nums mt-0.5">
              {financeMetrics.closedRecovered.toLocaleString('en-US', { minimumFractionDigits: 2 })}
            </div>
          </div>
          <div className="bg-white border border-slate-200 rounded-lg p-3">
            <div className="text-[11px] text-slate-500">Projected Net AP Payable</div>
            <div className="text-lg font-mono font-bold text-blue-900 tabular-nums mt-0.5">
              {financeMetrics.netPayable.toLocaleString('en-US', { minimumFractionDigits: 2 })}
            </div>
          </div>
        </div>

        {/* Sub-module Data Table */}
        <div className="bg-white border border-slate-200 rounded-lg overflow-hidden">
          <div className="px-4 py-2.5 bg-slate-100 border-b border-slate-200 text-xs font-bold text-slate-900 flex items-center justify-between">
            <span>{finTabs.find((x) => x.key === finTab)?.label} — Supplier &amp; Entity Breakdown</span>
            <span className="text-[11px] font-mono text-slate-600">{financeMetrics.supplierRows.length} Suppliers</span>
          </div>
          <div className="overflow-x-auto">
            <table className="w-full text-left border-collapse text-xs">
              <thead className="bg-slate-800 text-slate-100">
                <tr>
                  <th className="py-2 px-3 font-semibold">Supplier Partner</th>
                  <th className="py-2 px-3 font-semibold text-right">Records</th>
                  <th className="py-2 px-3 font-semibold text-right">Billed Freight</th>
                  <th className="py-2 px-3 font-semibold text-right">Pre-Posted Drafts</th>
                  <th className="py-2 px-3 font-semibold text-right">Disputed Variance</th>
                  <th className="py-2 px-3 font-semibold text-right">Net Payable Est.</th>
                  <th className="py-2 px-3 font-semibold text-right">Exposure Share</th>
                </tr>
              </thead>
              <tbody className="divide-y divide-slate-100">
                {financeMetrics.supplierRows.map(([sup, m]) => {
                  const net = m.billed + m.drafts - m.disputed;
                  const share = financeMetrics.totalVariance > 0 ? (m.disputed / financeMetrics.totalVariance) * 100 : 0;
                  return (
                    <tr key={sup} className="hover:bg-slate-50">
                      <td className="py-2 px-3 font-semibold text-slate-900">{sup}</td>
                      <td className="py-2 px-3 font-mono text-right tabular-nums">{m.count}</td>
                      <td className="py-2 px-3 font-mono text-right tabular-nums">
                        {m.billed.toLocaleString('en-US', { minimumFractionDigits: 2 })}
                      </td>
                      <td className="py-2 px-3 font-mono text-right tabular-nums">
                        {m.drafts.toLocaleString('en-US', { minimumFractionDigits: 2 })}
                      </td>
                      <td className="py-2 px-3 font-mono text-right tabular-nums font-bold text-amber-800">
                        {m.disputed.toLocaleString('en-US', { minimumFractionDigits: 2 })}
                      </td>
                      <td className="py-2 px-3 font-mono text-right tabular-nums font-bold text-slate-900">
                        {net.toLocaleString('en-US', { minimumFractionDigits: 2 })}
                      </td>
                      <td className="py-2 px-3 font-mono text-right tabular-nums text-blue-900">
                        {share.toFixed(1)}%
                      </td>
                    </tr>
                  );
                })}
              </tbody>
            </table>
          </div>
        </div>
      </div>
    );
  }

  if (screen === 'edi_monitoring') {
    const txs = workbook.ediTransactions || [];
    const filtered = searchLow
      ? txs.filter((t) =>
          `${t.messageType} ${t.sender} ${t.receiver} ${t.reference} ${t.status} ${t.errorCode || ''}`
            .toLowerCase()
            .includes(searchLow)
        )
      : txs;

    const handleRetry = async (tx: EdiTransactionRecord) => {
      setRetryingEdiId(tx.id);
      try {
        const res = await api.request<{ ediTransactions: EdiTransactionRecord[] }>(
          `/api/edi/${tx.id}/retry`,
          { method: 'POST' }
        );
        onEdiUpdated(res.ediTransactions);
      } finally {
        setRetryingEdiId(null);
      }
    };

    return (
      <div className="space-y-4">
        <div className="bg-slate-900 text-white px-5 py-3.5 rounded-lg flex flex-wrap items-center justify-between gap-3">
          <div className="flex items-center gap-2.5">
            <Activity className="w-4 h-4 text-blue-400" />
            <div>
              <h2 className="text-sm font-semibold">EDI Gateway Monitoring (850 / 855 / 856 / 810 / 820 / 846 / 997 / 999)</h2>
              <p className="text-[11px] text-slate-400">
                Real-time AS2 partner acknowledgements, latency duration telemetry &amp; failed transmission retry console
              </p>
            </div>
          </div>
          <div className="flex items-center gap-1.5">
            <button
              type="button"
              onClick={() =>
                exportTableToExcel(
                  'EDI_Monitoring.xls',
                  'EDI Transactions',
                  ['Msg', 'Reference', 'Sender', 'Receiver', 'Status', 'Ack', 'Duration (ms)', 'Retries', 'Transmitted'],
                  filtered.map((t) => [t.messageType, t.reference, t.sender, t.receiver, t.status, t.ackStatus, t.durationMs, t.retryCount, t.transmittedAt])
                )
              }
              className="px-2.5 py-1.5 bg-emerald-800 hover:bg-emerald-700 text-white text-xs font-semibold rounded inline-flex items-center gap-1"
            >
              <FileSpreadsheet className="w-3.5 h-3.5" />
              Excel
            </button>
          </div>
        </div>

        <div className="bg-white border border-slate-200 rounded-lg overflow-hidden">
          <table className="w-full text-left border-collapse text-xs">
            <thead className="bg-slate-800 text-slate-100">
              <tr>
                <th className="py-2 px-3 font-semibold">Type</th>
                <th className="py-2 px-3 font-semibold">Reference</th>
                <th className="py-2 px-3 font-semibold">Sender &rarr; Receiver</th>
                <th className="py-2 px-3 font-semibold">Ack Status</th>
                <th className="py-2 px-3 font-semibold text-right">Duration</th>
                <th className="py-2 px-3 font-semibold text-right">Retries</th>
                <th className="py-2 px-3 font-semibold">Status</th>
                <th className="py-2 px-3 font-semibold text-right">Action</th>
              </tr>
            </thead>
            <tbody className="divide-y divide-slate-100">
              {filtered.map((tx) => (
                <tr
                  key={tx.id}
                  onClick={() => setSelectedEdi(tx)}
                  className="hover:bg-slate-50 cursor-pointer"
                >
                  <td className="py-2 px-3 font-mono font-bold text-blue-900">EDI {tx.messageType}</td>
                  <td className="py-2 px-3 font-mono font-semibold text-slate-900">{tx.reference}</td>
                  <td className="py-2 px-3 text-slate-700">
                    {tx.sender} &rarr; {tx.receiver}
                  </td>
                  <td className="py-2 px-3 text-slate-700">
                    <div>{tx.ackStatus}</div>
                    {tx.errorCode && <div className="text-[11px] font-mono text-red-700">{tx.errorCode}</div>}
                  </td>
                  <td className="py-2 px-3 font-mono text-right tabular-nums">{tx.durationMs} ms</td>
                  <td className="py-2 px-3 font-mono text-right tabular-nums">{tx.retryCount}</td>
                  <td className="py-2 px-3">
                    <span
                      className={`font-bold text-[11px] ${
                        tx.status === 'Failed'
                          ? 'text-red-700'
                          : tx.status === 'Pending Ack'
                            ? 'text-amber-700'
                            : 'text-emerald-800'
                      }`}
                    >
                      {tx.status.toUpperCase()}
                    </span>
                  </td>
                  <td className="py-2 px-3 text-right">
                    {(tx.status === 'Failed' || tx.status === 'Pending Ack') && (
                      <button
                        type="button"
                        disabled={retryingEdiId === tx.id}
                        onClick={(e) => {
                          e.stopPropagation();
                          void handleRetry(tx);
                        }}
                        className="px-2.5 py-1 bg-blue-800 hover:bg-blue-900 text-white text-[11px] font-semibold rounded inline-flex items-center gap-1"
                      >
                        <RefreshCw className="w-3 h-3" />
                        {retryingEdiId === tx.id ? 'Retrying...' : 'Retry EDI'}
                      </button>
                    )}
                  </td>
                </tr>
              ))}
            </tbody>
          </table>
        </div>

        {selectedEdi && (
          <div className="bg-slate-50 border border-slate-200 rounded-lg p-4 text-xs space-y-1.5">
            <div className="font-bold text-slate-900">
              EDI Envelope Payload Inspector · EDI {selectedEdi.messageType} · {selectedEdi.reference}
            </div>
            <div className="font-mono text-[11px] text-slate-700 bg-white border border-slate-200 rounded p-2.5">
              ISA*00*          *00*          *ZZ*{selectedEdi.sender.slice(0, 12).padEnd(12)}*ZZ*{selectedEdi.receiver.slice(0, 12).padEnd(12)}*261207*0915*U*00401*000000101*0*P*&gt;~
              GS*IN*{selectedEdi.sender.slice(0, 8)}*{selectedEdi.receiver.slice(0, 8)}*20261207*0915*101*X*004010~
              ST*{selectedEdi.messageType}*{selectedEdi.reference}~ AMT*TT*{(selectedEdi.amount || 0).toFixed(2)}~ SE*4*{selectedEdi.reference}~
            </div>
          </div>
        )}
      </div>
    );
  }

  if (screen === 'erp_integration') {
    return (
      <div className="space-y-4">
        <div className="bg-slate-900 text-white px-5 py-3.5 rounded-lg flex items-center gap-2.5">
          <Cpu className="w-4 h-4 text-blue-400" />
          <div>
            <h2 className="text-sm font-semibold">ERP Integration &amp; SQL Staging Health Monitor</h2>
            <p className="text-[11px] text-slate-400">
              Live Bridge across DetailSQL ({workbook.detailSQL.serverName} / {workbook.detailSQL.dbName}) and IE / UK / EFS Identification Tables
            </p>
          </div>
        </div>

        <div className="grid grid-cols-1 md:grid-cols-3 gap-4">
          {[
            {
              title: 'Azyra SQL Staging Feed',
              detail: `${workbook.detailSQL.driver} · ${workbook.detailSQL.dbName}`,
              count: `${workbook.unposted.length} Unposted · ${workbook.sqlStagingSource.length} Staged`,
              action: () => onNavigate('sql_config'),
              btn: 'Configure DetailSQL',
            },
            {
              title: 'Identification Ledger Dispatch',
              detail: `IE (${workbook.identificationIE.length}) · UK (${workbook.identificationUK.length}) · EFS (${workbook.identificationEFS.length})`,
              count: 'Automatic Purchase Invoice & Credit Routing',
              action: () => onNavigate('unposted'),
              btn: 'Open Unposted Extractor',
            },
            {
              title: 'MS Access (.MDB) & HTML Export Bridge',
              detail: 'Bidirectional JSON + Access CSV + Jet Script + Single-File HTML',
              count: `${(workbook.savedSnapshots || []).length} Saved Internal Snapshots`,
              action: () => onNavigate('documents_vault'),
              btn: 'Open Snapshot Vault',
            },
          ].map((c) => (
            <div key={c.title} className="bg-white border border-slate-200 rounded-lg p-4 space-y-2.5 flex flex-col justify-between">
              <div>
                <div className="text-xs font-bold text-slate-900">{c.title}</div>
                <div className="text-[11px] text-slate-600 mt-1">{c.detail}</div>
                <div className="text-xs font-mono font-semibold text-blue-900 mt-2">{c.count}</div>
              </div>
              <button
                type="button"
                onClick={c.action}
                className="px-3 py-1.5 bg-slate-900 hover:bg-blue-900 text-white text-xs font-semibold rounded w-fit"
              >
                {c.btn}
              </button>
            </div>
          ))}
        </div>
      </div>
    );
  }

  if (screen === 'workflow_diagrams') {
    const workflows: Record<
      typeof wfTab,
      {
        label: string;
        nodes: {
          step: string;
          owner: string;
          sla: string;
          condition: string;
          exception: string;
          targetScreen: ScreenKey;
        }[];
      }
    > = {
      query: {
        label: 'Query Dispute Resolution Lifecycle',
        nodes: [
          { step: '1. Query Intake (NEW QUERY)', owner: 'AP Operator', sla: 'Day 0', condition: 'Scenario Matrix + 25-char comment + PDF', exception: 'Incomplete matrix field blocked', targetScreen: 'new_query' },
          { step: '2. Identification & SQL Match', owner: 'IE/UK/EFS Desk', sla: '< 2 Days', condition: 'Link RefAZ / Job N° to Identification row', exception: 'Push 1/2/3 triggered if unmatched', targetScreen: 'identification_ie' },
          { step: '3. Supplier Contacted', owner: 'Responsable', sla: `< ${workbook.slaSettings.queryWarningDays} Days`, condition: 'PDF Dossier dispatched to vendor AR', exception: 'Warning SLA color trigger', targetScreen: 'query_followup' },
          { step: '4. Escalated / Review', owner: 'Finance Manager', sla: `< ${workbook.slaSettings.queryCriticalDays} Days`, condition: 'Executive Decision triggered on aging', exception: 'Payment hold activated', targetScreen: 'decision_center' },
          { step: '5. Credit Note / Closed', owner: 'AP Ledger', sla: 'Final', condition: 'Credit matched & variance settled', exception: 'Audit trail locked', targetScreen: 'audit_trail' },
        ],
      },
      request: {
        label: 'Finance Request Approval Lifecycle',
        nodes: [
          { step: '1. Request Submission', owner: 'Coordinator', sla: 'Day 0', condition: 'Scenario Matrix validated + PDF', exception: 'Returned to coordinator', targetScreen: 'new_request' },
          { step: '2. Approvals Queue Review', owner: 'Finance Controller', sla: '< 48 Hours', condition: 'Amount & Charge Type verified', exception: 'Defer / Request Info', targetScreen: 'approvals_center' },
          { step: '3. ERP Settlement & Close', owner: 'Treasury Desk', sla: '< 5 Days', condition: 'Approved settlement posted', exception: 'Escalate to Decision Center', targetScreen: 'request_followup' },
        ],
      },
      edi: {
        label: 'EDI AS2 Exchange & Reconciliation Flow',
        nodes: [
          { step: '1. EDI 810 / 850 / 856 Ingress', owner: 'AS2 Gateway', sla: '< 1 sec', condition: 'X12 Schema + Partner ID match', exception: 'EDI 999 Rejection alert', targetScreen: 'edi_monitoring' },
          { step: '2. EDI 997 Ack Dispatch', owner: 'Gateway Auto', sla: '< 5 min', condition: 'Syntax verified', exception: 'Pending Ack watchdog', targetScreen: 'edi_monitoring' },
          { step: '3. Draft / Unposted Matching', owner: 'SQL Extractor', sla: 'Hourly', condition: 'Invoice N° reconciled to Draft', exception: 'Route variance to New Query', targetScreen: 'unposted' },
        ],
      },
      erp: {
        label: 'ERP Architecture & SQL Bridge',
        nodes: [
          { step: '1. DetailSQL Connection', owner: 'IT / Admin', sla: 'Live', condition: 'ODBC credentials valid', exception: 'Staging fallback active', targetScreen: 'sql_config' },
          { step: '2. ExtractUnpostedALL3', owner: 'Finance Ops', sla: 'Daily', condition: 'Purchase Ledger + Inv/CN filter', exception: 'Entity routing skip logs', targetScreen: 'unposted' },
          { step: '3. Dataset Snapshot Vault', owner: 'Admin / Lead', sla: 'On Save', condition: 'Dated backup inside JSON & HTML', exception: 'Restore active dataset', targetScreen: 'documents_vault' },
        ],
      },
      fin_app: {
        label: 'Financial Approval Matrix',
        nodes: [
          { step: '1. Variance < 500', owner: 'AP Responsable', sla: '2 Days', condition: 'Auto-approve with backup PDF', exception: 'Flag duplicate check', targetScreen: 'approvals_center' },
          { step: '2. Variance 500 - 2,500', owner: 'Operations Manager', sla: '3 Days', condition: 'Tariff lookup verified', exception: 'Escalate to Finance Lead', targetScreen: 'approvals_center' },
          { step: '3. Variance > 2,500', owner: 'Executive Control', sla: '5 Days', condition: 'Decision record sign-off', exception: 'Hold carrier payment batch', targetScreen: 'decision_center' },
        ],
      },
      escalation: {
        label: 'SLA Breach & Escalation Workflow',
        nodes: [
          { step: '1. Normal (< Warning Days)', owner: 'Assigned Team', sla: 'On Track', condition: 'Standard follow-up cadence', exception: 'None', targetScreen: 'dashboard' },
          { step: '2. Warning Watchlist', owner: 'Responsable', sla: `${workbook.slaSettings.queryWarningDays}d+`, condition: 'Highlighted in Priorities Center', exception: 'Trigger Push 1 / Push 2', targetScreen: 'priorities_alerts' },
          { step: '3. Critical Escalation', owner: 'Finance Director', sla: `${workbook.slaSettings.queryCriticalDays}d+`, condition: 'Executive Decision created', exception: 'Audit exception logged', targetScreen: 'decision_center' },
        ],
      },
      deps: {
        label: 'Cross-Department Dependency Graph',
        nodes: [
          { step: 'Customs & Ops Teams', owner: 'Operations', sla: 'Job Ref', condition: 'Provides Job N° & POD PDF', exception: 'Missing POD query opened', targetScreen: 'new_query' },
          { step: 'AP Invoice Control', owner: 'AP Desk', sla: 'Drafts', condition: 'Registers RefAZ pre-postings', exception: 'Draft SLA warning', targetScreen: 'draft' },
          { step: 'Treasury & Audit', owner: 'Controller', sla: '500 Reports', condition: 'Reconciles cash flow & accruals', exception: 'Month-end close freeze', targetScreen: 'reports_500' },
        ],
      },
    };

    const currentWf = workflows[wfTab];

    return (
      <div className="space-y-4">
        <div className="bg-slate-900 text-white px-5 py-3.5 rounded-lg flex flex-wrap items-center justify-between gap-3">
          <div className="flex items-center gap-2.5">
            <GitBranch className="w-4 h-4 text-blue-400" />
            <div>
              <h2 className="text-sm font-semibold">Interactive Process &amp; Workflow Diagrams (Click Any Node to Inspect)</h2>
              <p className="text-[11px] text-slate-400">
                ERP Architecture, EDI Exchange, Query Lifecycle, Request Approval, Financial Rules &amp; Escalation Paths
              </p>
            </div>
          </div>
        </div>

        <div className="bg-white border border-slate-200 rounded-lg p-2 flex flex-wrap gap-1.5">
          {(Object.keys(workflows) as (keyof typeof workflows)[]).map((k) => (
            <button
              key={k}
              type="button"
              onClick={() => {
                setWfTab(k);
                setActiveNodeInfo(workflows[k].nodes[0]);
              }}
              className={`px-3 py-1.5 text-xs font-semibold rounded whitespace-nowrap ${
                wfTab === k ? 'bg-blue-800 text-white' : 'bg-slate-50 hover:bg-slate-100 text-slate-700'
              }`}
            >
              {workflows[k].label}
            </button>
          ))}
        </div>

        {/* Interactive Node Flow Diagram */}
        <div className="bg-white border border-slate-200 rounded-lg p-5">
          <div className="flex flex-wrap items-stretch justify-center gap-3">
            {currentWf.nodes.map((node, i) => (
              <React.Fragment key={node.step}>
                <button
                  type="button"
                  onClick={() => setActiveNodeInfo(node)}
                  className={`flex-1 min-w-[180px] text-left p-3.5 rounded-lg border transition-colors ${
                    activeNodeInfo?.step === node.step
                      ? 'bg-blue-50 border-blue-800 ring-1 ring-blue-800'
                      : 'bg-slate-50 border-slate-200 hover:bg-slate-100'
                  }`}
                >
                  <div className="text-[11px] font-mono font-bold text-blue-900">{node.sla}</div>
                  <div className="text-xs font-bold text-slate-950 mt-0.5">{node.step}</div>
                  <div className="text-[11px] text-slate-600 mt-1">Owner: {node.owner}</div>
                </button>
                {i < currentWf.nodes.length - 1 && (
                  <div className="flex items-center text-slate-400 font-mono text-sm font-bold px-1">&rarr;</div>
                )}
              </React.Fragment>
            ))}
          </div>

          {activeNodeInfo && (
            <div className="mt-5 p-4 bg-slate-900 text-white rounded-lg grid grid-cols-1 md:grid-cols-4 gap-3 text-xs">
              <div>
                <div className="text-[10px] text-slate-400">Selected Step</div>
                <div className="font-bold mt-0.5">{activeNodeInfo.step}</div>
              </div>
              <div>
                <div className="text-[10px] text-slate-400">Gate Condition</div>
                <div className="mt-0.5 text-slate-200">{activeNodeInfo.condition}</div>
              </div>
              <div>
                <div className="text-[10px] text-slate-400">Exception Handling</div>
                <div className="mt-0.5 text-amber-300">{activeNodeInfo.exception}</div>
              </div>
              <div className="flex items-center justify-end">
                <button
                  type="button"
                  onClick={() => onNavigate(activeNodeInfo.targetScreen)}
                  className="px-3 py-1.5 bg-blue-700 hover:bg-blue-600 text-white font-semibold rounded"
                >
                  Open Module &rarr;
                </button>
              </div>
            </div>
          )}
        </div>
      </div>
    );
  }

  if (screen === 'approvals_center') {
    const pendingDrafts = workbook.drafts.filter((d) => (d.statut || 'New') !== 'Closed');
    const pendingQueries = workbook.queries.filter((q) => q.statut === 'New' || q.statut === 'Escalated');
    const pendingRequests = (workbook.requests || []).filter((r) => r.statut !== 'Closed');

    const approveItem = async (kind: 'draft' | 'query' | 'request', id: string) => {
      setBusyApproveId(id);
      try {
        if (kind === 'draft' && onApproveDraft) await onApproveDraft(id, 'Closed');
        if (kind === 'query' && onApproveQuery) await onApproveQuery(id, 'Credit Note Received');
        if (kind === 'request' && onApproveRequest) await onApproveRequest(id, 'Closed');
      } finally {
        setBusyApproveId(null);
      }
    };

    return (
      <div className="space-y-4">
        <div className="bg-slate-900 text-white px-5 py-3.5 rounded-lg flex items-center gap-2.5">
          <ClipboardCheck className="w-4 h-4 text-blue-400" />
          <div>
            <h2 className="text-sm font-semibold">Unified Approvals Queue ({pendingDrafts.length + pendingQueries.length + pendingRequests.length} Pending Items)</h2>
            <p className="text-[11px] text-slate-400">
              One-click approval &amp; credit-clearance dispatch across Draft Invoices, Queries &amp; Finance Requests
            </p>
          </div>
        </div>

        <div className="bg-white border border-slate-200 rounded-lg overflow-hidden">
          <table className="w-full text-left border-collapse text-xs">
            <thead className="bg-slate-800 text-slate-100">
              <tr>
                <th className="py-2 px-3 font-semibold">Queue</th>
                <th className="py-2 px-3 font-semibold">Reference</th>
                <th className="py-2 px-3 font-semibold">Company · Supplier</th>
                <th className="py-2 px-3 font-semibold text-right">Amount</th>
                <th className="py-2 px-3 font-semibold">Current Status</th>
                <th className="py-2 px-3 font-semibold text-right">Approve Action</th>
              </tr>
            </thead>
            <tbody className="divide-y divide-slate-100">
              {pendingRequests.slice(0, 15).map((r) => (
                <tr key={`rq-${r.id}`} className="hover:bg-slate-50">
                  <td className="py-2 px-3 font-bold text-violet-900">Request</td>
                  <td className="py-2 px-3 font-mono font-semibold">{r.idRequest}</td>
                  <td className="py-2 px-3">{r.company} · {r.supplier}</td>
                  <td className="py-2 px-3 font-mono text-right tabular-nums">{r.amount.toFixed(2)}</td>
                  <td className="py-2 px-3 font-semibold">{r.statut}</td>
                  <td className="py-2 px-3 text-right">
                    <button
                      type="button"
                      disabled={busyApproveId === r.id}
                      onClick={() => void approveItem('request', r.id)}
                      className="px-2.5 py-1 bg-emerald-800 hover:bg-emerald-700 text-white text-[11px] font-semibold rounded"
                    >
                      Approve &amp; Close
                    </button>
                  </td>
                </tr>
              ))}
              {pendingQueries.slice(0, 15).map((q) => (
                <tr key={`ql-${q.id}`} className="hover:bg-slate-50">
                  <td className="py-2 px-3 font-bold text-blue-900">Query</td>
                  <td className="py-2 px-3 font-mono font-semibold">{q.idQuery}</td>
                  <td className="py-2 px-3">{q.company} · {q.supplier}</td>
                  <td className="py-2 px-3 font-mono text-right tabular-nums">{q.amount.toFixed(2)}</td>
                  <td className="py-2 px-3 font-semibold">{q.statut}</td>
                  <td className="py-2 px-3 text-right">
                    <button
                      type="button"
                      disabled={busyApproveId === q.id}
                      onClick={() => void approveItem('query', q.id)}
                      className="px-2.5 py-1 bg-blue-800 hover:bg-blue-700 text-white text-[11px] font-semibold rounded"
                    >
                      Mark Credit Received
                    </button>
                  </td>
                </tr>
              ))}
              {pendingDrafts.slice(0, 15).map((d) => (
                <tr key={`dr-${d.id}`} className="hover:bg-slate-50">
                  <td className="py-2 px-3 font-bold text-emerald-900">Draft</td>
                  <td className="py-2 px-3 font-mono font-semibold">{d.refAZ}</td>
                  <td className="py-2 px-3">{d.company} · {d.supplier}</td>
                  <td className="py-2 px-3 font-mono text-right tabular-nums">{(Number(d.amount) || 0).toFixed(2)}</td>
                  <td className="py-2 px-3 font-semibold">{d.statut || 'New'}</td>
                  <td className="py-2 px-3 text-right">
                    <button
                      type="button"
                      disabled={busyApproveId === d.id}
                      onClick={() => void approveItem('draft', d.id)}
                      className="px-2.5 py-1 bg-slate-900 hover:bg-blue-900 text-white text-[11px] font-semibold rounded"
                    >
                      Approve &amp; Post
                    </button>
                  </td>
                </tr>
              ))}
            </tbody>
          </table>
        </div>
      </div>
    );
  }

  if (screen === 'priorities_alerts') {
    const filtered = searchLow
      ? priorityItems.filter((p) =>
          `${p.level} ${p.type} ${p.ref} ${p.company} ${p.supplier} ${p.owner} ${p.reason}`
            .toLowerCase()
            .includes(searchLow)
        )
      : priorityItems;

    return (
      <div className="space-y-4">
        <div className="bg-slate-900 text-white px-5 py-3.5 rounded-lg flex flex-wrap items-center justify-between gap-3">
          <div className="flex items-center gap-2.5">
            <ShieldAlert className="w-4 h-4 text-amber-400" />
            <div>
              <h2 className="text-sm font-semibold">Intelligent Priority Engine &amp; SLA Breach Alerts ({filtered.length})</h2>
              <p className="text-[11px] text-slate-400">
                Live risk scoring across CRITICAL, HIGH, MEDIUM, and LOW items with Business Impact, Owner &amp; Recommended Action
              </p>
            </div>
          </div>
          <button
            type="button"
            onClick={() =>
              exportTableToExcel(
                'Priorities_Alerts.xls',
                'Priority Engine',
                ['Level', 'Module', 'Ref', 'Company', 'Supplier', 'Owner', 'Reason', 'Impact', 'Action'],
                filtered.map((p) => [p.level, p.type, p.ref, p.company, p.supplier, p.owner, p.reason, p.impact, p.action])
              )
            }
            className="px-2.5 py-1.5 bg-emerald-800 hover:bg-emerald-700 text-white text-xs font-semibold rounded inline-flex items-center gap-1"
          >
            <FileSpreadsheet className="w-3.5 h-3.5" />
            Excel
          </button>
        </div>

        <div className="bg-white border border-slate-200 rounded-lg overflow-hidden">
          <table className="w-full text-left border-collapse text-xs">
            <thead className="bg-slate-800 text-slate-100">
              <tr>
                <th className="py-2 px-3 font-semibold">Priority</th>
                <th className="py-2 px-3 font-semibold">Ref</th>
                <th className="py-2 px-3 font-semibold">Entity · Supplier</th>
                <th className="py-2 px-3 font-semibold">Trigger Reason</th>
                <th className="py-2 px-3 font-semibold">Financial Impact</th>
                <th className="py-2 px-3 font-semibold">Owner</th>
                <th className="py-2 px-3 font-semibold">Recommended Action</th>
              </tr>
            </thead>
            <tbody className="divide-y divide-slate-100">
              {filtered.map((p) => (
                <tr key={p.id} className="hover:bg-slate-50">
                  <td className="py-2 px-3 font-mono font-bold">
                    <span
                      className={
                        p.level === 'CRITICAL'
                          ? 'text-red-700'
                          : p.level === 'HIGH'
                            ? 'text-amber-800'
                            : p.level === 'MEDIUM'
                              ? 'text-blue-800'
                              : 'text-slate-600'
                      }
                    >
                      {p.level}
                    </span>
                  </td>
                  <td className="py-2 px-3 font-mono font-bold text-slate-900">
                    {p.type} · {p.ref}
                  </td>
                  <td className="py-2 px-3">{p.company} · {p.supplier}</td>
                  <td className="py-2 px-3 text-slate-700">{p.reason}</td>
                  <td className="py-2 px-3 text-slate-700">{p.impact}</td>
                  <td className="py-2 px-3 font-semibold">{p.owner}</td>
                  <td className="py-2 px-3">
                    <button
                      type="button"
                      onClick={() => onNavigate(p.target)}
                      className="text-blue-800 hover:underline font-semibold text-left"
                    >
                      {p.action} &rarr;
                    </button>
                  </td>
                </tr>
              ))}
            </tbody>
          </table>
        </div>
      </div>
    );
  }

  if (screen === 'decision_center') {
    const decisions = workbook.decisions || [];

    const handleDecisionAction = async (dec: DecisionRecord, status: DecisionRecord['status']) => {
      setUpdatingDecId(dec.id);
      try {
        const res = await api.request<{ decisions: DecisionRecord[] }>(`/api/decisions/${dec.id}`, {
          method: 'PATCH',
          body: JSON.stringify({ status, decisionNote }),
        });
        onDecisionsUpdated(res.decisions);
        setDecisionNote('');
      } finally {
        setUpdatingDecId(null);
      }
    };

    return (
      <div className="space-y-4">
        <div className="bg-slate-900 text-white px-5 py-3.5 rounded-lg flex flex-wrap items-center justify-between gap-3">
          <div className="flex items-center gap-2.5">
            <AlertTriangle className="w-4 h-4 text-blue-400" />
            <div>
              <h2 className="text-sm font-semibold">Executive Decision Center ({decisions.length} Governance Cases)</h2>
              <p className="text-[11px] text-slate-400">
                Structured escalation sign-off with evidence summary, financial impact &amp; Approve / Escalate / Defer workflow
              </p>
            </div>
          </div>
          <input
            type="text"
            value={decisionNote}
            onChange={(e) => setDecisionNote(e.target.value)}
            placeholder="Optional decision note before clicking an action..."
            className="px-3 py-1.5 text-xs bg-slate-800 border border-slate-700 rounded text-white w-72"
          />
        </div>

        <div className="space-y-3">
          {decisions.map((d) => (
            <div key={d.id} className="bg-white border border-slate-200 rounded-lg p-4 space-y-3">
              <div className="flex flex-wrap items-start justify-between gap-3">
                <div>
                  <div className="flex items-center gap-2 text-xs">
                    <span className="font-mono font-bold text-blue-900">{d.ref}</span>
                    <span className="text-slate-400">·</span>
                    <span
                      className={`font-bold ${
                        d.riskLevel === 'CRITICAL' ? 'text-red-700' : d.riskLevel === 'HIGH' ? 'text-amber-800' : 'text-blue-800'
                      }`}
                    >
                      {d.riskLevel} RISK
                    </span>
                    <span className="text-slate-400">·</span>
                    <span className="text-slate-600">Owner: {d.owner}</span>
                    <span className="text-slate-400">·</span>
                    <span className="font-mono text-slate-600">Deadline: {d.deadline}</span>
                  </div>
                  <h3 className="text-sm font-bold text-slate-950 mt-1">{d.title}</h3>
                </div>
                <span className="px-2.5 py-1 bg-slate-100 border border-slate-300 rounded text-xs font-bold text-slate-900">
                  Status: {d.status}
                </span>
              </div>

              <div className="grid grid-cols-1 md:grid-cols-3 gap-3 text-xs bg-slate-50 border border-slate-200 rounded p-3">
                <div>
                  <div className="font-bold text-slate-700">Problem &amp; Evidence</div>
                  <div className="text-slate-600 mt-0.5">{d.problem}</div>
                </div>
                <div>
                  <div className="font-bold text-slate-700">Financial &amp; Ops Impact</div>
                  <div className="text-slate-600 mt-0.5">{d.financialImpact} · {d.operationalImpact}</div>
                </div>
                <div>
                  <div className="font-bold text-slate-700">Recommended Action</div>
                  <div className="text-blue-900 font-semibold mt-0.5">{d.recommendedAction}</div>
                </div>
              </div>

              <div className="flex flex-wrap items-center justify-between gap-2 pt-1">
                <div className="text-[11px] font-mono text-slate-500">
                  Last Updated: {d.updatedAt} by {d.updatedBy}
                  {d.decisionNote ? ` · Note: ${d.decisionNote}` : ''}
                </div>
                <div className="flex flex-wrap gap-1.5">
                  {(['Approved', 'Escalated', 'Deferred', 'Info Requested', 'Rejected'] as const).map((st) => (
                    <button
                      key={st}
                      type="button"
                      disabled={updatingDecId === d.id}
                      onClick={() => void handleDecisionAction(d, st)}
                      className={`px-2.5 py-1 text-xs font-semibold rounded border ${
                        d.status === st
                          ? 'bg-blue-800 text-white border-blue-800'
                          : 'bg-white hover:bg-slate-100 text-slate-800 border-slate-300'
                      }`}
                    >
                      {st}
                    </button>
                  ))}
                </div>
              </div>
            </div>
          ))}
        </div>
      </div>
    );
  }

  // ---------------- 8. GLOBAL AUDIT TRAIL ----------------
  return (
    <div className="space-y-4">
      <div className="bg-slate-900 text-white px-5 py-3.5 rounded-lg flex flex-wrap items-center justify-between gap-3">
        <div className="flex items-center gap-2.5">
          <History className="w-4 h-4 text-blue-400" />
          <div>
            <h2 className="text-sm font-semibold">Global Financial Audit Trail ({auditRows.length} Logged Events)</h2>
            <p className="text-[11px] text-slate-400">
              Unified chronological ledger of every Status Transition, Draft Entry, Request Sign-off, Comment &amp; Decision
            </p>
          </div>
        </div>
        <div className="flex items-center gap-1.5">
          <button
            type="button"
            onClick={() =>
              exportTableToCsv(
                'Global_Audit_Trail.csv',
                ['Timestamp', 'Module', 'Reference', 'Party', 'Transition', 'User', 'Note'],
                auditRows.map((r) => [r.at, r.module, r.ref, r.party, r.transition, r.user, r.note])
              )
            }
            className="px-2.5 py-1.5 bg-slate-800 hover:bg-slate-700 text-white text-xs font-semibold rounded border border-slate-700"
          >
            CSV
          </button>
          <button
            type="button"
            onClick={() =>
              exportTableToExcel(
                'Global_Audit_Trail.xls',
                'Audit Trail',
                ['Timestamp', 'Module', 'Reference', 'Party', 'Transition', 'User', 'Note'],
                auditRows.map((r) => [r.at, r.module, r.ref, r.party, r.transition, r.user, r.note])
              )
            }
            className="px-2.5 py-1.5 bg-emerald-800 hover:bg-emerald-700 text-white text-xs font-semibold rounded inline-flex items-center gap-1"
          >
            <FileSpreadsheet className="w-3.5 h-3.5" />
            Excel
          </button>
          <button
            type="button"
            onClick={() =>
              exportTableToPdf(
                'Global_Audit_Trail.pdf',
                'FinLedger Chronological Global Audit Trail',
                ['Timestamp', 'Module', 'Ref', 'Party', 'Transition', 'User'],
                auditRows.slice(0, 150).map((r) => [r.at, r.module, r.ref, r.party, r.transition, r.user])
              )
            }
            className="px-2.5 py-1.5 bg-blue-700 hover:bg-blue-600 text-white text-xs font-semibold rounded inline-flex items-center gap-1"
          >
            <Download className="w-3.5 h-3.5" />
            PDF
          </button>
        </div>
      </div>

      <div className="bg-white border border-slate-200 rounded-lg overflow-hidden">
        <div className="max-h-[600px] overflow-auto">
          <table className="w-full text-left border-collapse text-xs">
            <thead className="sticky top-0 bg-slate-800 text-slate-100">
              <tr>
                <th className="py-2 px-3 font-semibold">Timestamp</th>
                <th className="py-2 px-3 font-semibold">Module</th>
                <th className="py-2 px-3 font-semibold">Reference</th>
                <th className="py-2 px-3 font-semibold">Entity · Partner</th>
                <th className="py-2 px-3 font-semibold">Transition / State</th>
                <th className="py-2 px-3 font-semibold">User</th>
                <th className="py-2 px-3 font-semibold">Audit Note</th>
              </tr>
            </thead>
            <tbody className="divide-y divide-slate-100">
              {auditRows.slice(0, 200).map((r, i) => (
                <tr key={i} className="hover:bg-slate-50">
                  <td className="py-2 px-3 font-mono text-slate-600 whitespace-nowrap">{r.at}</td>
                  <td className="py-2 px-3 font-bold text-blue-900">{r.module}</td>
                  <td className="py-2 px-3 font-mono font-semibold text-slate-900">{r.ref}</td>
                  <td className="py-2 px-3 text-slate-800">{r.party}</td>
                  <td className="py-2 px-3 font-semibold text-slate-900">{r.transition}</td>
                  <td className="py-2 px-3 text-slate-700">{r.user}</td>
                  <td className="py-2 px-3 text-slate-600">{r.note}</td>
                </tr>
              ))}
            </tbody>
          </table>
        </div>
      </div>
    </div>
  );
};
