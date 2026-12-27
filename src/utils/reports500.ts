import type { DraftRecord, QueryLineRecord, RequestLineRecord, WorkbookData } from '../types';
import { analyzeTicketLifecycle, parseTimestampMs } from './lifecycleAnalysis';

export interface ReportFamilyMeta {
  id: string;
  index: number;
  name: string;
  subtitle: string;
}

export interface ReportDefinition {
  code: string; // RPT-001..RPT-500
  num: number;
  familyId: string;
  familyName: string;
  title: string;
  criteriaLabel: string;
  description: string;
}

export interface ReportExecutionResult {
  headers: string[];
  rows: (string | number)[][];
  summaryStats: {
    records: number;
    totalBilled: number;
    totalVariance: number;
    avgDurationDays: number;
  };
}

export const REPORT_FAMILIES_10: ReportFamilyMeta[] = [
  { id: 'company', index: 1, name: 'Company Exposure & Billed Variance', subtitle: 'Entity ledger exposure by BBL, BBL/1, EFS' },
  { id: 'supplier', index: 2, name: 'Supplier Dispute & Credit Recovery', subtitle: 'Vendor claim concentration & credit turnaround' },
  { id: 'draft_duration', index: 3, name: 'Received-to-Drafted & Draft-to-Posted Duration', subtitle: 'Draft aging & pre-posting accrual lag' },
  { id: 'query_lifecycle', index: 4, name: 'Query Resolution Lifecycle & SLA Turnaround', subtitle: 'Open/closed duration & 1st action latency' },
  { id: 'reconciliation', index: 5, name: 'Reconciliation & Unposted Staging Variances', subtitle: 'Matched RefAZ/Invoice vs unposted SQL queue' },
  { id: 'query_type', index: 6, name: 'Query Type & Discrepancy Category Audits', subtitle: 'Rate vs POD vs Duplicate vs VAT root causes' },
  { id: 'charge_type', index: 7, name: 'Charge Type Tariff & Surcharge Audits', subtitle: 'Ocean, Customs, Demurrage, BAF, THC variances' },
  { id: 'team_resp', index: 8, name: 'Team & Responsable Performance & SLA Compliance', subtitle: 'Handler backlog, escalation & resolution velocity' },
  { id: 'request_audit', index: 9, name: 'Request Workflow & Approval Compliance', subtitle: 'Finance request batch values, aging & approvals' },
  { id: 'period_exception', index: 10, name: 'Cross-Entity Period, Cash Flow & High-Value Matrix', subtitle: 'Monthly accruals, high-value claims & net impact' },
];

const SCOPE_TIERS = [
  { key: 'all', label: 'All Open & Closed Items', minAmt: 0, openOnly: false, minDays: 0 },
  { key: 'open', label: 'Open / Unresolved Backlog Only', minAmt: 0, openOnly: true, minDays: 0 },
  { key: 'gt3d', label: 'Duration >= 3 Days Watchlist', minAmt: 0, openOnly: false, minDays: 3 },
  { key: 'gt7d', label: 'Duration >= 7 Days Overdue', minAmt: 0, openOnly: true, minDays: 7 },
  { key: 'gt10d', label: 'Duration >= 10 Days Critical SLA', minAmt: 0, openOnly: true, minDays: 10 },
  { key: 'amt1k', label: 'Amount >= 1,000 Material Claims', minAmt: 1000, openOnly: false, minDays: 0 },
  { key: 'amt2500', label: 'Amount >= 2,500 Executive Threshold', minAmt: 2500, openOnly: false, minDays: 0 },
  { key: 'amt5k', label: 'Amount >= 5,000 High-Value Exceptions', minAmt: 5000, openOnly: false, minDays: 0 },
  { key: 'closed', label: 'Settled / Closed & Credit Note Received', minAmt: 0, openOnly: false, minDays: 0 },
  { key: 'esc', label: 'Escalated & High-Risk Exposure', minAmt: 0, openOnly: true, minDays: 0 },
] as const;

const METRIC_LENSES = [
  'Financial Exposure Summary',
  'Duration & Latency Breakdown',
  'Reconciliation Match Verification',
  'Month-End Accrual Risk Audit',
  'Line-by-Line Audit Extract',
] as const;

export const REPORTS_500_CATALOG: ReportDefinition[] = (() => {
  const out: ReportDefinition[] = [];
  let num = 1;
  for (const fam of REPORT_FAMILIES_10) {
    for (let tIdx = 0; tIdx < SCOPE_TIERS.length; tIdx++) {
      const tier = SCOPE_TIERS[tIdx];
      for (let mIdx = 0; mIdx < METRIC_LENSES.length; mIdx++) {
        const lens = METRIC_LENSES[mIdx];
        const code = `RPT-${String(num).padStart(3, '0')}`;
        out.push({
          code,
          num,
          familyId: fam.id,
          familyName: fam.name,
          title: `${fam.name} — ${lens} (${tier.label})`,
          criteriaLabel: `${fam.id} · ${tier.key} · L${mIdx + 1}`,
          description: `Live financial and duration audit evaluating ${fam.subtitle.toLowerCase()} under filter "${tier.label}" with ${lens.toLowerCase()} grouping.`,
        });
        num++;
      }
    }
  }
  return out;
})();

function isClosedStatus(st: string): boolean {
  const s = (st || '').toLowerCase();
  return s === 'closed' || s === 'credit note received' || s === 'posted' || s === 'approved';
}

function daysBetween(startStr?: string, endMs = Date.now()): number {
  const startMs = parseTimestampMs(startStr);
  if (!startMs) return 0;
  return Math.max(0, Math.round(((endMs - startMs) / 86_400_000) * 10) / 10);
}

function extractTierAndLens(def: ReportDefinition) {
  const blockIdx = (def.num - 1) % 50;
  const tierIdx = Math.floor(blockIdx / 5);
  const lensIdx = blockIdx % 5;
  return {
    tier: SCOPE_TIERS[tierIdx] || SCOPE_TIERS[0],
    lensIdx,
  };
}

export function computeReportExecution(
  def: ReportDefinition,
  wb: WorkbookData,
  filters?: { dateFrom?: string; dateTo?: string }
): ReportExecutionResult {
  const { tier, lensIdx } = extractTierAndLens(def);
  const now = Date.now();
  const requests = wb.requests || [];
  const dFrom = (filters?.dateFrom || '').trim();
  const dTo = (filters?.dateTo || '').trim();
  const inDateRange = (rawDate?: string) => {
    const ds = (rawDate || '').slice(0, 10);
    if (dFrom && (!ds || ds < dFrom)) return false;
    if (dTo && (!ds || ds > dTo)) return false;
    return true;
  };

  const filterQueries = (items: QueryLineRecord[]) =>
    items.filter((q) => {
      if (!inDateRange(q.dateHourQuery || q.dateInvoice)) return false;
      const closed = isClosedStatus(q.statut);
      if (tier.openOnly && closed) return false;
      if (tier.key === 'closed' && !closed) return false;
      if (tier.key === 'esc' && q.statut !== 'Escalated') return false;
      if ((Number(q.amount) || 0) < tier.minAmt) return false;
      const ageDays = daysBetween(q.dateHourQuery || q.dateInvoice, now);
      if (ageDays < tier.minDays) return false;
      return true;
    });

  const filterDrafts = (items: DraftRecord[]) =>
    items.filter((d) => {
      if (!inDateRange(d.createdAt)) return false;
      const closed = isClosedStatus(d.statut || 'New');
      if (tier.openOnly && closed) return false;
      if (tier.key === 'closed' && !closed) return false;
      if ((Number(d.amount) || 0) < tier.minAmt) return false;
      const ageDays = daysBetween(d.createdAt, now);
      if (ageDays < tier.minDays) return false;
      return true;
    });

  const filterRequests = (items: RequestLineRecord[]) =>
    items.filter((r) => {
      if (!inDateRange(r.dateHourRequest || r.dateInvoice)) return false;
      const closed = isClosedStatus(r.statut);
      if (tier.openOnly && closed) return false;
      if (tier.key === 'closed' && !closed) return false;
      if ((Number(r.amount) || 0) < tier.minAmt) return false;
      const ageDays = daysBetween(r.dateHourRequest || r.dateInvoice, now);
      if (ageDays < tier.minDays) return false;
      return true;
    });

  const qList = filterQueries(wb.queries || []);
  const dList = filterDrafts(wb.drafts || []);
  const rList = filterRequests(requests);

  const summarizeGroup = (
    keyLabel: string,
    getGroup: (q: QueryLineRecord) => string
  ): ReportExecutionResult => {
    const map = new Map<
      string,
      { count: number; openCount: number; billed: number; diff: number; totalDays: number; maxDays: number; invToEntryDays: number }
    >();
    let grandBilled = 0;
    let grandDiff = 0;
    let grandDays = 0;

    for (const q of qList) {
      const key = getGroup(q) || 'Unassigned';
      const entry = map.get(key) || {
        count: 0,
        openCount: 0,
        billed: 0,
        diff: 0,
        totalDays: 0,
        maxDays: 0,
        invToEntryDays: 0,
      };
      const amt = Number(q.amount) || 0;
      const diff = Number(q.differenceAmount) || 0;
      const lc = analyzeTicketLifecycle({
        refId: q.idQuery,
        dateEntered: q.dateHourQuery,
        responsable: q.responsable,
        team: q.team,
        currentStatus: q.statut,
        history: q.statusHistory || [],
        workbook: wb,
      });
      const openDays = Math.round(((lc.totalElapsedMs || 0) / 86_400_000) * 10) / 10;
      const invStart = parseTimestampMs(q.dateInvoice);
      const qStart = parseTimestampMs(q.dateHourQuery);
      const intakeLag = invStart && qStart && qStart >= invStart ? Math.round(((qStart - invStart) / 86_400_000) * 10) / 10 : 0;

      entry.count += 1;
      if (!isClosedStatus(q.statut)) entry.openCount += 1;
      entry.billed += amt;
      entry.diff += diff;
      entry.totalDays += openDays;
      entry.maxDays = Math.max(entry.maxDays, openDays);
      entry.invToEntryDays += intakeLag;
      map.set(key, entry);

      grandBilled += amt;
      grandDiff += diff;
      grandDays += openDays;
    }

    const sorted = Array.from(map.entries()).sort((a, b) => b[1].diff - a[1].diff);
    const rows = sorted.map(([name, m]) => {
      const avgDays = m.count > 0 ? Math.round((m.totalDays / m.count) * 10) / 10 : 0;
      const avgIntake = m.count > 0 ? Math.round((m.invToEntryDays / m.count) * 10) / 10 : 0;
      const variancePct = m.billed > 0 ? Math.round((m.diff / m.billed) * 1000) / 10 : 0;
      return [
        name,
        m.count,
        m.openCount,
        Number(m.billed.toFixed(2)),
        Number(m.diff.toFixed(2)),
        `${variancePct}%`,
        `${avgDays}d`,
        `${m.maxDays}d`,
        `${avgIntake}d`,
      ];
    });

    return {
      headers: [
        keyLabel,
        'Lines',
        'Open',
        'Total Billed',
        'Disputed Variance',
        'Variance %',
        'Avg Query Dur.',
        'Max Dur.',
        'Avg Rcvd->Query',
      ],
      rows,
      summaryStats: {
        records: qList.length,
        totalBilled: Number(grandBilled.toFixed(2)),
        totalVariance: Number(grandDiff.toFixed(2)),
        avgDurationDays: qList.length > 0 ? Math.round((grandDays / qList.length) * 10) / 10 : 0,
      },
    };
  };

  if (lensIdx === 4) {
    // Line-by-line audit extract across the relevant family
    if (def.familyId === 'draft_duration') {
      const totalBilled = dList.reduce((s, d) => s + (Number(d.amount) || 0), 0);
      const totalDays = dList.reduce((s, d) => s + daysBetween(d.createdAt, now), 0);
      return {
        headers: ['RefAZ', 'Company', 'Supplier', 'Invoice N°', 'Amount', 'Status', 'Created At', 'Draft Age (d)', 'SLA Band'],
        rows: dList.slice(0, 120).map((d) => {
          const age = daysBetween(d.createdAt, now);
          const band = isClosedStatus(d.statut || '')
            ? 'Settled'
            : age >= wb.slaSettings.draftCriticalDays
              ? 'CRITICAL'
              : age >= wb.slaSettings.draftWarningDays
                ? 'WARNING'
                : 'ON TRACK';
          return [
            d.refAZ,
            d.company,
            d.supplier,
            d.invoiceCreditNo,
            Number((Number(d.amount) || 0).toFixed(2)),
            d.statut || 'New',
            d.createdAt.slice(0, 10),
            age,
            band,
          ];
        }),
        summaryStats: {
          records: dList.length,
          totalBilled: Number(totalBilled.toFixed(2)),
          totalVariance: 0,
          avgDurationDays: dList.length > 0 ? Math.round((totalDays / dList.length) * 10) / 10 : 0,
        },
      };
    }

    if (def.familyId === 'request_audit') {
      const totalBilled = rList.reduce((s, r) => s + (Number(r.amount) || 0), 0);
      const totalVar = rList.reduce((s, r) => s + (Number(r.differenceAmount) || 0), 0);
      const totalDays = rList.reduce((s, r) => s + daysBetween(r.dateHourRequest, now), 0);
      return {
        headers: ['Request ID', 'Company', 'Supplier', 'Invoice N°', 'Type', 'Amount', 'Variance', 'Status', 'Elapsed (d)'],
        rows: rList.slice(0, 120).map((r) => [
          r.idRequest,
          r.company,
          r.supplier,
          r.nInvoice,
          r.typeRequest,
          Number((Number(r.amount) || 0).toFixed(2)),
          Number((Number(r.differenceAmount) || 0).toFixed(2)),
          r.statut,
          daysBetween(r.dateHourRequest, now),
        ]),
        summaryStats: {
          records: rList.length,
          totalBilled: Number(totalBilled.toFixed(2)),
          totalVariance: Number(totalVar.toFixed(2)),
          avgDurationDays: rList.length > 0 ? Math.round((totalDays / rList.length) * 10) / 10 : 0,
        },
      };
    }

    const totalBilled = qList.reduce((s, q) => s + (Number(q.amount) || 0), 0);
    const totalVar = qList.reduce((s, q) => s + (Number(q.differenceAmount) || 0), 0);
    const totalDays = qList.reduce((s, q) => s + daysBetween(q.dateHourQuery, now), 0);
    return {
      headers: ['Query ID', 'Company', 'Supplier', 'Invoice N°', 'Type Query', 'Charge', 'Amount', 'Variance', 'Status', 'Age (d)'],
      rows: qList.slice(0, 120).map((q) => [
        q.idQuery,
        q.company,
        q.supplier,
        q.nInvoice,
        q.typeQuery,
        q.typeCharge,
        Number((Number(q.amount) || 0).toFixed(2)),
        Number((Number(q.differenceAmount) || 0).toFixed(2)),
        q.statut,
        daysBetween(q.dateHourQuery, now),
      ]),
      summaryStats: {
        records: qList.length,
        totalBilled: Number(totalBilled.toFixed(2)),
        totalVariance: Number(totalVar.toFixed(2)),
        avgDurationDays: qList.length > 0 ? Math.round((totalDays / qList.length) * 10) / 10 : 0,
      },
    };
  }

  switch (def.familyId) {
    case 'company':
      return summarizeGroup('Company Entity', (q) => q.company);
    case 'supplier':
      return summarizeGroup('Supplier Name', (q) => q.supplier);
    case 'query_type':
      return summarizeGroup('Query Type', (q) => q.typeQuery);
    case 'charge_type':
      return summarizeGroup('Charge Type', (q) => q.typeCharge);
    case 'team_resp':
      return summarizeGroup(lensIdx % 2 === 0 ? 'Responsable Owner' : 'Operations Team', (q) =>
        lensIdx % 2 === 0 ? q.responsable : q.team
      );
    case 'draft_duration': {
      const compMap = new Map<string, { count: number; amt: number; days: number; maxD: number; critical: number; warning: number }>();
      let grandAmt = 0;
      let grandDays = 0;
      for (const d of dList) {
        const key = `${d.company} · ${d.supplier}`;
        const cur = compMap.get(key) || { count: 0, amt: 0, days: 0, maxD: 0, critical: 0, warning: 0 };
        const age = daysBetween(d.createdAt, now);
        const amt = Number(d.amount) || 0;
        cur.count += 1;
        cur.amt += amt;
        cur.days += age;
        cur.maxD = Math.max(cur.maxD, age);
        if (age >= wb.slaSettings.draftCriticalDays && !isClosedStatus(d.statut || '')) cur.critical += 1;
        else if (age >= wb.slaSettings.draftWarningDays && !isClosedStatus(d.statut || '')) cur.warning += 1;
        compMap.set(key, cur);
        grandAmt += amt;
        grandDays += age;
      }
      return {
        headers: ['Company · Supplier', 'Draft Count', 'Staged Amount', 'Avg Rcvd->Draft Dur.', 'Max Draft Lag', 'Warning', 'Critical SLA'],
        rows: Array.from(compMap.entries()).map(([k, v]) => [
          k,
          v.count,
          Number(v.amt.toFixed(2)),
          `${v.count > 0 ? (v.days / v.count).toFixed(1) : '0.0'}d`,
          `${v.maxD}d`,
          v.warning,
          v.critical,
        ]),
        summaryStats: {
          records: dList.length,
          totalBilled: Number(grandAmt.toFixed(2)),
          totalVariance: 0,
          avgDurationDays: dList.length > 0 ? Math.round((grandDays / dList.length) * 10) / 10 : 0,
        },
      };
    }
    case 'reconciliation': {
      const draftByInv = new Map((wb.drafts || []).map((d) => [d.invoiceCreditNo.toLowerCase(), d]));
      const unpostedByRef = new Map((wb.unposted || []).map((u) => [u.TheirReference.toLowerCase(), u]));
      const rows: (string | number)[][] = [];
      let totalBilled = 0;
      let totalVar = 0;
      let totalDays = 0;
      for (const q of qList) {
        const invLow = q.nInvoice.toLowerCase();
        const dr = draftByInv.get(invLow);
        const unp = unpostedByRef.get(invLow);
        const amt = Number(q.amount) || 0;
        const diff = Number(q.differenceAmount) || 0;
        const lag = daysBetween(dr?.createdAt || q.dateInvoice, parseTimestampMs(q.dateHourQuery) || now);
        totalBilled += amt;
        totalVar += diff;
        totalDays += lag;
        rows.push([
          q.idQuery,
          q.company,
          q.nInvoice,
          dr ? dr.refAZ : 'No Draft Match',
          unp ? unp.OurReference : 'Not in Unposted',
          Number(amt.toFixed(2)),
          Number(diff.toFixed(2)),
          `${lag}d`,
          q.statut,
        ]);
      }
      return {
        headers: ['Query ID', 'Company', 'Invoice N°', 'Matched Draft RefAZ', 'SQL Unposted Ref', 'Billed Amt', 'Variance', 'Draft->Query Lag', 'Status'],
        rows,
        summaryStats: {
          records: rows.length,
          totalBilled: Number(totalBilled.toFixed(2)),
          totalVariance: Number(totalVar.toFixed(2)),
          avgDurationDays: rows.length > 0 ? Math.round((totalDays / rows.length) * 10) / 10 : 0,
        },
      };
    }
    case 'request_audit': {
      const map = new Map<string, { count: number; amt: number; diff: number; days: number }>();
      let totalAmt = 0;
      let totalDiff = 0;
      let totalDays = 0;
      for (const r of rList) {
        const key = `${r.company} · ${r.typeRequest}`;
        const cur = map.get(key) || { count: 0, amt: 0, diff: 0, days: 0 };
        const amt = Number(r.amount) || 0;
        const diff = Number(r.differenceAmount) || 0;
        const d = daysBetween(r.dateHourRequest, now);
        cur.count += 1;
        cur.amt += amt;
        cur.diff += diff;
        cur.days += d;
        map.set(key, cur);
        totalAmt += amt;
        totalDiff += diff;
        totalDays += d;
      }
      return {
        headers: ['Company · Request Type', 'Lines', 'Request Amount', 'Variance Claimed', 'Avg Approval Dur.'],
        rows: Array.from(map.entries()).map(([k, v]) => [
          k,
          v.count,
          Number(v.amt.toFixed(2)),
          Number(v.diff.toFixed(2)),
          `${v.count > 0 ? (v.days / v.count).toFixed(1) : '0.0'}d`,
        ]),
        summaryStats: {
          records: rList.length,
          totalBilled: Number(totalAmt.toFixed(2)),
          totalVariance: Number(totalDiff.toFixed(2)),
          avgDurationDays: rList.length > 0 ? Math.round((totalDays / rList.length) * 10) / 10 : 0,
        },
      };
    }
    case 'period_exception':
      return summarizeGroup('Invoice Period (YYYY-MM)', (q) => (q.dateInvoice || q.dateHourQuery || '').slice(0, 7));
    case 'query_lifecycle':
    default:
      return summarizeGroup('Status Stage', (q) => q.statut);
  }
}
