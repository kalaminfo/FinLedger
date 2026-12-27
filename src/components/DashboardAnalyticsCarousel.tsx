import React, { useMemo, useState } from 'react';
import * as XLSX from 'xlsx';
import {
  Clock,
  Download,
  FileSpreadsheet,
  Inbox,
  Layers,
  TrendingUp,
  UserCheck,
} from 'lucide-react';
import type { WorkbookData } from '../types';
import { splitResponsibles } from './ResponsibleMultiAutocomplete';

interface DashboardAnalyticsCarouselProps {
  workbook: WorkbookData;
  onSelectCategory?: (
    dimension: 'status' | 'company' | 'supplier' | 'responsable' | 'typeQuery' | 'kind',
    value: string
  ) => void;
}

type AnalyticsTab = 'basket' | 'aging' | 'status' | 'categories';

function parseDateMs(raw?: string): number {
  if (!raw) return NaN;
  const normalized = raw.includes('T') ? raw : raw.replace(' ', 'T');
  return Date.parse(normalized);
}

function daysBetweenNow(raw?: string): number {
  const ms = parseDateMs(raw);
  if (!Number.isFinite(ms)) return 0;
  return Math.max(0, (Date.now() - ms) / 86400000);
}

function hoursBetween(startRaw?: string, endRaw?: string): number {
  const s = parseDateMs(startRaw);
  const e = endRaw ? parseDateMs(endRaw) : Date.now();
  if (!Number.isFinite(s) || !Number.isFinite(e)) return 0;
  return Math.max(0, (e - s) / 3600000);
}

function fmtMoney(n: number): string {
  return n.toLocaleString('en-US', { minimumFractionDigits: 2, maximumFractionDigits: 2 });
}

function exportSheet(fileName: string, sheetName: string, rows: Record<string, unknown>[]) {
  const ws = XLSX.utils.json_to_sheet(rows);
  const wb = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(wb, ws, sheetName.slice(0, 31));
  XLSX.writeFile(wb, `${fileName}_${new Date().toISOString().slice(0, 10)}.xlsx`);
}

export const DashboardAnalyticsCarousel: React.FC<DashboardAnalyticsCarouselProps> = ({
  workbook,
  onSelectCategory,
}) => {
  const [tab, setTab] = useState<AnalyticsTab>('basket');

  // Unified open & all records (Queries + Requests + Drafts)
  const allTickets = useMemo(() => {
    const q = workbook.queries.map((r) => ({
      kind: 'Query' as const,
      ref: r.idQuery,
      company: r.company || 'Unassigned',
      supplier: r.supplier || 'Unassigned',
      responsable: r.responsable || 'Unassigned',
      typeQuery: r.typeQuery || 'Uncategorized',
      status: r.statut || 'Open',
      dateStr: r.dateHourQuery,
      amount: Number(r.amount || 0),
      diff: Number(r.differenceAmount || 0),
      ageDays: daysBetweenNow(r.dateHourQuery),
      isClosed: ['closed', 'credit note received', 'resolved'].includes((r.statut || '').toLowerCase()),
    }));
    const req = (workbook.requests || []).map((r) => ({
      kind: 'Request' as const,
      ref: r.idRequest,
      company: r.company || 'Unassigned',
      supplier: r.supplier || 'Unassigned',
      responsable: r.responsable || 'Unassigned',
      typeQuery: r.typeRequest || 'Uncategorized',
      status: r.statut || 'Open',
      dateStr: r.dateHourRequest,
      amount: Number(r.amount || 0),
      diff: Number(r.differenceAmount || 0),
      ageDays: daysBetweenNow(r.dateHourRequest),
      isClosed: ['closed', 'credit note received', 'resolved'].includes((r.statut || '').toLowerCase()),
    }));
    const d = workbook.drafts.map((r) => ({
      kind: 'Draft' as const,
      ref: r.refAZ,
      company: r.company || 'Unassigned',
      supplier: r.supplier || 'Unassigned',
      responsable: r.createdBy || 'Unassigned',
      typeQuery: 'Draft Pre-Posting',
      status: r.statut || 'New',
      dateStr: r.createdAt,
      amount: Number(r.amount || 0),
      diff: 0,
      ageDays: daysBetweenNow(r.createdAt),
      isClosed: ['closed', 'posted', 'drafted'].includes((r.statut || '').toLowerCase()),
    }));
    return [...q, ...req, ...d];
  }, [workbook.queries, workbook.requests, workbook.drafts]);

  // 1. Basket analytics (Pending vs Identified + Who Identified)
  const basketStats = useMemo(() => {
    const files = workbook.basketFiles || [];
    const pending = files.filter((f) => f.status === 'pending');
    const identified = files.filter((f) => f.status === 'assigned');

    const avgPendingHrs = pending.length
      ? pending.reduce((s, f) => s + hoursBetween(f.uploadedAt), 0) / pending.length
      : 0;

    const avgIdentifyHrs = identified.length
      ? identified.reduce((s, f) => s + hoursBetween(f.uploadedAt, f.identifiedAt), 0) / identified.length
      : 0;

    // Pending by Company + Supplier
    const byCoSupMap = new Map<
      string,
      { company: string; supplier: string; count: number; oldestHrs: number; totalHrs: number }
    >();
    pending.forEach((f) => {
      const co = (f.company || '').trim() || 'Unassigned';
      const sup = (f.supplier || '').trim() || 'Unassigned Supplier';
      const key = `${co}|||${sup}`;
      const cur = byCoSupMap.get(key) || { company: co, supplier: sup, count: 0, oldestHrs: 0, totalHrs: 0 };
      const hrs = hoursBetween(f.uploadedAt);
      cur.count += 1;
      cur.totalHrs += hrs;
      if (hrs > cur.oldestHrs) cur.oldestHrs = hrs;
      byCoSupMap.set(key, cur);
    });
    const pendingByCoSup = Array.from(byCoSupMap.values()).sort((a, b) => b.count - a.count || b.oldestHrs - a.oldestHrs);

    // Who Identified leaderboard (combine Basket identifiedBy + Ticket createdBy fallback)
    const userMap = new Map<string, { user: string; basketCount: number; queries: number; drafts: number; requests: number; totalHrs: number; timedCount: number }>();
    const ensure = (u: string) => {
      const name = u.trim() || 'System';
      if (!userMap.has(name)) {
        userMap.set(name, { user: name, basketCount: 0, queries: 0, drafts: 0, requests: 0, totalHrs: 0, timedCount: 0 });
      }
      return userMap.get(name)!;
    };
    identified.forEach((f) => {
      const entry = ensure(f.identifiedBy || f.uploadedBy);
      entry.basketCount += 1;
      if (f.uploadedAt && f.identifiedAt) {
        entry.totalHrs += hoursBetween(f.uploadedAt, f.identifiedAt);
        entry.timedCount += 1;
      }
    });
    workbook.queries.forEach((q) => { ensure(q.createdBy || 'System').queries += 1; });
    (workbook.requests || []).forEach((r) => { ensure(r.createdBy || 'System').requests += 1; });
    workbook.drafts.forEach((d) => { ensure(d.createdBy || 'System').drafts += 1; });
    const whoIdentified = Array.from(userMap.values())
      .map((u) => ({
        ...u,
        totalActions: u.basketCount + u.queries + u.drafts + u.requests,
        avgIdentifyHrs: u.timedCount > 0 ? u.totalHrs / u.timedCount : 0,
      }))
      .sort((a, b) => b.totalActions - a.totalActions);

    return {
      pendingCount: pending.length,
      identifiedCount: identified.length,
      avgPendingHrs,
      avgIdentifyHrs,
      pendingByCoSup,
      whoIdentified,
    };
  }, [workbook.basketFiles, workbook.queries, workbook.requests, workbook.drafts]);

  // 2. Aging Buckets (0-3d, 4-7d, 8-14d, 15-30d, 30+d) for Still Queried by Company & Supplier
  const agingStats = useMemo(() => {
    const open = allTickets.filter((t) => !t.isClosed);
    type AgingRow = { label: string; company?: string; b0_3: number; b4_7: number; b8_14: number; b15_30: number; b30p: number; total: number; amount: number; diff: number; avgDays: number; _days: number };
    const bucketInto = (map: Map<string, AgingRow>, key: string, t: (typeof open)[number], extraCo?: string) => {
      const cur = map.get(key) || { label: key, company: extraCo, b0_3: 0, b4_7: 0, b8_14: 0, b15_30: 0, b30p: 0, total: 0, amount: 0, diff: 0, avgDays: 0, _days: 0 };
      if (t.ageDays <= 3) cur.b0_3 += 1;
      else if (t.ageDays <= 7) cur.b4_7 += 1;
      else if (t.ageDays <= 14) cur.b8_14 += 1;
      else if (t.ageDays <= 30) cur.b15_30 += 1;
      else cur.b30p += 1;
      cur.total += 1;
      cur.amount += t.amount;
      cur.diff += t.diff;
      cur._days += t.ageDays;
      map.set(key, cur);
    };

    const coMap = new Map<string, AgingRow>();
    const supMap = new Map<string, AgingRow>();
    const globalBuckets = { b0_3: 0, b4_7: 0, b8_14: 0, b15_30: 0, b30p: 0 };

    open.forEach((t) => {
      bucketInto(coMap, t.company, t);
      bucketInto(supMap, t.supplier, t, t.company);
      if (t.ageDays <= 3) globalBuckets.b0_3 += 1;
      else if (t.ageDays <= 7) globalBuckets.b4_7 += 1;
      else if (t.ageDays <= 14) globalBuckets.b8_14 += 1;
      else if (t.ageDays <= 30) globalBuckets.b15_30 += 1;
      else globalBuckets.b30p += 1;
    });

    const finalize = (m: Map<string, AgingRow>) =>
      Array.from(m.values())
        .map((r) => ({ ...r, avgDays: r.total ? r._days / r.total : 0 }))
        .sort((a, b) => b.total - a.total || b.amount - a.amount);

    return {
      openCount: open.length,
      openAmount: open.reduce((s, t) => s + t.amount, 0),
      openDiff: open.reduce((s, t) => s + t.diff, 0),
      overdue14: open.filter((t) => t.ageDays > 14).length,
      avgDurationDays: open.length ? open.reduce((s, t) => s + t.ageDays, 0) / open.length : 0,
      globalBuckets,
      byCompany: finalize(coMap),
      bySupplier: finalize(supMap),
    };
  }, [allTickets]);

  // 3. Duration Queries & Report per Status
  const statusReport = useMemo(() => {
    const map = new Map<string, { status: string; count: number; amount: number; diff: number; totalDays: number; minDays: number; maxDays: number }>();
    allTickets.forEach((t) => {
      const cur = map.get(t.status) || { status: t.status, count: 0, amount: 0, diff: 0, totalDays: 0, minDays: Infinity, maxDays: 0 };
      cur.count += 1;
      cur.amount += t.amount;
      cur.diff += t.diff;
      cur.totalDays += t.ageDays;
      if (t.ageDays < cur.minDays) cur.minDays = t.ageDays;
      if (t.ageDays > cur.maxDays) cur.maxDays = t.ageDays;
      map.set(t.status, cur);
    });
    const total = allTickets.length || 1;
    return Array.from(map.values())
      .map((r) => ({
        ...r,
        avgDays: r.count ? r.totalDays / r.count : 0,
        minDays: r.minDays === Infinity ? 0 : r.minDays,
        sharePct: (r.count / total) * 100,
      }))
      .sort((a, b) => b.count - a.count);
  }, [allTickets]);

  // 4. Category & Responsible Breakdown
  const categoryStats = useMemo(() => {
    const respMap = new Map<string, { label: string; count: number; amount: number }>();
    const typeMap = new Map<string, { label: string; count: number; amount: number }>();
    allTickets.forEach((t) => {
      const owners = splitResponsibles(t.responsable);
      (owners.length ? owners : ['Unassigned']).forEach((o) => {
        const c = respMap.get(o) || { label: o, count: 0, amount: 0 };
        c.count += 1;
        c.amount += t.amount;
        respMap.set(o, c);
      });
      const ty = typeMap.get(t.typeQuery) || { label: t.typeQuery, count: 0, amount: 0 };
      ty.count += 1;
      ty.amount += t.amount;
      typeMap.set(t.typeQuery, ty);
    });
    return {
      byResponsible: Array.from(respMap.values()).sort((a, b) => b.count - a.count).slice(0, 20),
      byType: Array.from(typeMap.values()).sort((a, b) => b.count - a.count).slice(0, 20),
    };
  }, [allTickets]);

  const maxStatusCount = Math.max(1, ...statusReport.map((s) => s.count));
  const maxActionCount = Math.max(1, ...basketStats.whoIdentified.map((u) => u.totalActions));
  const maxBucket = Math.max(
    1,
    agingStats.globalBuckets.b0_3,
    agingStats.globalBuckets.b4_7,
    agingStats.globalBuckets.b8_14,
    agingStats.globalBuckets.b15_30,
    agingStats.globalBuckets.b30p
  );

  return (
    <div className="space-y-4">
      {/* Executive KPI Strip */}
      <div className="grid grid-cols-2 lg:grid-cols-5 gap-3">
        <div className="bg-white border-l-4 border-amber-500 border border-slate-200 rounded-lg p-3.5 shadow-xs">
          <div className="flex items-center justify-between text-[11px] font-bold text-slate-500 uppercase tracking-wide">
            <span>Unidentified Basket</span>
            <Inbox className="w-4 h-4 text-amber-600" />
          </div>
          <div className="mt-1 text-2xl font-extrabold font-mono text-slate-950">{basketStats.pendingCount}</div>
          <div className="text-[11px] font-mono text-amber-700 mt-0.5">
            Avg wait: {basketStats.avgPendingHrs.toFixed(1)}h ({(basketStats.avgPendingHrs / 24).toFixed(1)}d)
          </div>
        </div>

        <div className="bg-white border-l-4 border-emerald-600 border border-slate-200 rounded-lg p-3.5 shadow-xs">
          <div className="flex items-center justify-between text-[11px] font-bold text-slate-500 uppercase tracking-wide">
            <span>Identified Files</span>
            <UserCheck className="w-4 h-4 text-emerald-700" />
          </div>
          <div className="mt-1 text-2xl font-extrabold font-mono text-slate-950">{basketStats.identifiedCount}</div>
          <div className="text-[11px] font-mono text-emerald-700 mt-0.5">
            Avg SLA: {basketStats.avgIdentifyHrs.toFixed(1)}h drop→id
          </div>
        </div>

        <div className="bg-white border-l-4 border-blue-700 border border-slate-200 rounded-lg p-3.5 shadow-xs">
          <div className="flex items-center justify-between text-[11px] font-bold text-slate-500 uppercase tracking-wide">
            <span>Open Tickets</span>
            <Layers className="w-4 h-4 text-blue-700" />
          </div>
          <div className="mt-1 text-2xl font-extrabold font-mono text-slate-950">{agingStats.openCount}</div>
          <div className="text-[11px] font-mono text-slate-600 mt-0.5">
            Amt: {fmtMoney(agingStats.openAmount)}
          </div>
        </div>

        <div className="bg-white border-l-4 border-slate-800 border border-slate-200 rounded-lg p-3.5 shadow-xs">
          <div className="flex items-center justify-between text-[11px] font-bold text-slate-500 uppercase tracking-wide">
            <span>Avg Query Duration</span>
            <Clock className="w-4 h-4 text-slate-700" />
          </div>
          <div className="mt-1 text-2xl font-extrabold font-mono text-slate-950">
            {agingStats.avgDurationDays.toFixed(1)}<span className="text-sm font-semibold text-slate-500 ml-1">days</span>
          </div>
          <div className="text-[11px] font-mono text-slate-600 mt-0.5">
            Across {agingStats.openCount} open items
          </div>
        </div>

        <div className="bg-white border-l-4 border-red-600 border border-slate-200 rounded-lg p-3.5 shadow-xs col-span-2 lg:col-span-1">
          <div className="flex items-center justify-between text-[11px] font-bold text-slate-500 uppercase tracking-wide">
            <span>Overdue &gt; 14 Days</span>
            <TrendingUp className="w-4 h-4 text-red-600" />
          </div>
          <div className="mt-1 text-2xl font-extrabold font-mono text-red-700">{agingStats.overdue14}</div>
          <div className="text-[11px] font-mono text-red-600 mt-0.5">
            Variance: {fmtMoney(agingStats.openDiff)}
          </div>
        </div>
      </div>

      {/* Navigation Tabs */}
      <div className="bg-slate-900 text-white p-1.5 rounded-lg flex flex-wrap items-center justify-between gap-2">
        <div className="flex flex-wrap items-center gap-1">
          {([
            { id: 'basket', label: 'Basket Flow & Who Identified' },
            { id: 'aging', label: 'Aging by Company & Supplier' },
            { id: 'status', label: 'Duration & Report per Status' },
            { id: 'categories', label: 'Responsibles & Dispute Types' },
          ] as const).map((t) => (
            <button
              key={t.id}
              type="button"
              onClick={() => setTab(t.id)}
              className={`px-3 py-1.5 text-xs font-bold rounded-md transition-colors ${
                tab === t.id ? 'bg-blue-600 text-white' : 'text-slate-300 hover:bg-slate-800 hover:text-white'
              }`}
            >
              {t.label}
            </button>
          ))}
        </div>
        <button
          type="button"
          onClick={() => {
            const wb = XLSX.utils.book_new();
            XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(basketStats.pendingByCoSup), 'Unidentified Basket');
            XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(basketStats.whoIdentified), 'Who Identified');
            XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(agingStats.byCompany), 'Aging by Company');
            XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(agingStats.bySupplier), 'Aging by Supplier');
            XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(statusReport), 'Status Duration');
            XLSX.writeFile(wb, `FinLedger_Executive_Report_${new Date().toISOString().slice(0, 10)}.xlsx`);
          }}
          className="px-3 py-1.5 text-xs font-bold bg-emerald-700 hover:bg-emerald-600 text-white rounded-md inline-flex items-center gap-1.5"
        >
          <FileSpreadsheet className="w-3.5 h-3.5" />
          Export Full Excel Pack (5 Sheets)
        </button>
      </div>

      {/* TAB 1: BASKET FLOW & WHO IDENTIFIED */}
      {tab === 'basket' && (
        <div className="grid grid-cols-1 xl:grid-cols-2 gap-4">
          <div className="bg-white border border-slate-200 rounded-xl overflow-hidden shadow-xs">
            <div className="px-4 py-3 border-b border-slate-200 bg-slate-50 flex items-center justify-between">
              <div>
                <h3 className="text-xs font-extrabold text-slate-900">Unidentified Basket Files by Company &amp; Supplier</h3>
                <p className="text-[10px] text-slate-500">Time elapsed waiting to be identified</p>
              </div>
              <button
                type="button"
                onClick={() => exportSheet('Basket_Unidentified', 'Unidentified', basketStats.pendingByCoSup.map((r) => ({
                  Company: r.company,
                  Supplier: r.supplier,
                  UnidentifiedFiles: r.count,
                  OldestHours: Number(r.oldestHrs.toFixed(1)),
                  AvgHours: Number((r.totalHrs / r.count).toFixed(1)),
                })))}
                className="px-2.5 py-1 text-[11px] font-bold bg-emerald-700 hover:bg-emerald-600 text-white rounded inline-flex items-center gap-1"
              >
                <Download className="w-3 h-3" /> Excel
              </button>
            </div>
            <div className="max-h-[420px] overflow-auto">
              <table className="w-full text-xs text-left border-collapse">
                <thead className="sticky top-0 bg-slate-800 text-white text-[11px]">
                  <tr>
                    <th className="py-2 px-3">Company</th>
                    <th className="py-2 px-3">Supplier</th>
                    <th className="py-2 px-3 text-right">Files</th>
                    <th className="py-2 px-3 text-right">Oldest Wait</th>
                    <th className="py-2 px-3 text-right">Avg Wait</th>
                  </tr>
                </thead>
                <tbody className="divide-y divide-slate-200">
                  {basketStats.pendingByCoSup.length === 0 ? (
                    <tr><td colSpan={5} className="py-8 text-center text-slate-500">All basket files have been identified!</td></tr>
                  ) : (
                    basketStats.pendingByCoSup.map((r) => (
                      <tr key={`${r.company}-${r.supplier}`} className="hover:bg-blue-50/40">
                        <td className="py-2 px-3 font-bold text-slate-900">{r.company}</td>
                        <td className="py-2 px-3 text-slate-700">{r.supplier}</td>
                        <td className="py-2 px-3 text-right font-mono font-extrabold text-amber-700">{r.count}</td>
                        <td className="py-2 px-3 text-right font-mono">{(r.oldestHrs / 24).toFixed(1)}d ({r.oldestHrs.toFixed(0)}h)</td>
                        <td className="py-2 px-3 text-right font-mono text-slate-600">{((r.totalHrs / r.count) / 24).toFixed(1)}d</td>
                      </tr>
                    ))
                  )}
                </tbody>
              </table>
            </div>
          </div>

          <div className="bg-white border border-slate-200 rounded-xl overflow-hidden shadow-xs">
            <div className="px-4 py-3 border-b border-slate-200 bg-slate-50 flex items-center justify-between">
              <div>
                <h3 className="text-xs font-extrabold text-slate-900">Who Identified — Operator Throughput &amp; SLA</h3>
                <p className="text-[10px] text-slate-500">Basket files identified + Queries / Requests / Drafts registered</p>
              </div>
              <button
                type="button"
                onClick={() => exportSheet('Who_Identified_Report', 'Operators', basketStats.whoIdentified)}
                className="px-2.5 py-1 text-[11px] font-bold bg-emerald-700 hover:bg-emerald-600 text-white rounded inline-flex items-center gap-1"
              >
                <Download className="w-3 h-3" /> Excel
              </button>
            </div>
            <div className="p-3 space-y-2.5 max-h-[420px] overflow-auto">
              {basketStats.whoIdentified.map((u) => {
                const pct = (u.totalActions / maxActionCount) * 100;
                return (
                  <div key={u.user} className="space-y-1">
                    <div className="flex items-center justify-between text-xs">
                      <span className="font-bold text-slate-900 truncate">{u.user}</span>
                      <span className="font-mono text-[11px] text-slate-600 shrink-0">
                        {u.basketCount} id · {u.queries} Q · {u.requests} R · {u.drafts} D
                        {u.avgIdentifyHrs > 0 ? ` · ${u.avgIdentifyHrs.toFixed(1)}h avg` : ''}
                      </span>
                    </div>
                    <div className="w-full h-3 bg-slate-100 rounded-sm overflow-hidden flex">
                      <div style={{ width: `${pct}%` }} className="bg-blue-700 h-full transition-all" />
                    </div>
                  </div>
                );
              })}
              {basketStats.whoIdentified.length === 0 && (
                <div className="py-8 text-center text-xs text-slate-500">No operator activity recorded yet.</div>
              )}
            </div>
          </div>
        </div>
      )}

      {/* TAB 2: STILL QUERIED BY TIME (AGING BUCKETS) */}
      {tab === 'aging' && (
        <div className="space-y-4">
          <div className="bg-white border border-slate-200 rounded-xl p-4 shadow-xs">
            <h3 className="text-xs font-extrabold text-slate-900 mb-3">Open Tickets Aging Distribution (Days)</h3>
            <div className="grid grid-cols-5 gap-3 items-end h-36">
              {([
                { label: '0–3 Days', val: agingStats.globalBuckets.b0_3, color: 'bg-emerald-600' },
                { label: '4–7 Days', val: agingStats.globalBuckets.b4_7, color: 'bg-sky-600' },
                { label: '8–14 Days', val: agingStats.globalBuckets.b8_14, color: 'bg-amber-500' },
                { label: '15–30 Days', val: agingStats.globalBuckets.b15_30, color: 'bg-orange-600' },
                { label: '30+ Days', val: agingStats.globalBuckets.b30p, color: 'bg-red-700' },
              ]).map((b) => (
                <div key={b.label} className="flex flex-col items-center justify-end h-full gap-1">
                  <span className="font-mono font-extrabold text-sm text-slate-900">{b.val}</span>
                  <div
                    style={{ height: `${Math.max(8, (b.val / maxBucket) * 100)}%` }}
                    className={`w-full max-w-[90px] rounded-t-md ${b.color}`}
                  />
                  <span className="text-[11px] font-bold text-slate-600 text-center">{b.label}</span>
                </div>
              ))}
            </div>
          </div>

          <div className="grid grid-cols-1 xl:grid-cols-2 gap-4">
            {([
              { title: 'Still Queried by Company (Aging)', rows: agingStats.byCompany, dim: 'company' as const },
              { title: 'Still Queried by Supplier (Aging)', rows: agingStats.bySupplier, dim: 'supplier' as const },
            ]).map((blk) => (
              <div key={blk.title} className="bg-white border border-slate-200 rounded-xl overflow-hidden shadow-xs">
                <div className="px-4 py-3 bg-slate-50 border-b border-slate-200 flex items-center justify-between">
                  <h3 className="text-xs font-extrabold text-slate-900">{blk.title}</h3>
                  <button
                    type="button"
                    onClick={() => exportSheet(`Aging_${blk.dim}`, blk.dim, blk.rows.map((r) => ({
                      Name: r.label,
                      '0-3d': r.b0_3,
                      '4-7d': r.b4_7,
                      '8-14d': r.b8_14,
                      '15-30d': r.b15_30,
                      '30+d': r.b30p,
                      Total: r.total,
                      AvgDays: Number(r.avgDays.toFixed(1)),
                      Amount: Number(r.amount.toFixed(2)),
                      Variance: Number(r.diff.toFixed(2)),
                    })))}
                    className="px-2.5 py-1 text-[11px] font-bold bg-emerald-700 hover:bg-emerald-600 text-white rounded inline-flex items-center gap-1"
                  >
                    <Download className="w-3 h-3" /> Excel
                  </button>
                </div>
                <div className="max-h-[420px] overflow-auto">
                  <table className="w-full text-[11px] text-left border-collapse">
                    <thead className="sticky top-0 bg-slate-800 text-white">
                      <tr>
                        <th className="py-2 px-2.5">{blk.dim === 'company' ? 'Company' : 'Supplier'}</th>
                        <th className="py-2 px-1.5 text-center">0–3d</th>
                        <th className="py-2 px-1.5 text-center">4–7d</th>
                        <th className="py-2 px-1.5 text-center">8–14d</th>
                        <th className="py-2 px-1.5 text-center">15–30</th>
                        <th className="py-2 px-1.5 text-center">30+</th>
                        <th className="py-2 px-2 text-right">Total</th>
                        <th className="py-2 px-2 text-right">Avg d</th>
                        <th className="py-2 px-2.5 text-right">Amount</th>
                      </tr>
                    </thead>
                    <tbody className="divide-y divide-slate-200 font-mono">
                      {blk.rows.map((r) => (
                        <tr
                          key={r.label}
                          onClick={() => onSelectCategory?.(blk.dim, r.label)}
                          className="hover:bg-blue-50 cursor-pointer"
                        >
                          <td className="py-2 px-2.5 font-sans font-bold text-slate-900 max-w-[160px] truncate" title={r.label}>{r.label}</td>
                          <td className="py-2 px-1.5 text-center text-emerald-700">{r.b0_3 || '—'}</td>
                          <td className="py-2 px-1.5 text-center text-sky-700">{r.b4_7 || '—'}</td>
                          <td className="py-2 px-1.5 text-center text-amber-700 font-bold">{r.b8_14 || '—'}</td>
                          <td className="py-2 px-1.5 text-center text-orange-700 font-bold">{r.b15_30 || '—'}</td>
                          <td className="py-2 px-1.5 text-center text-red-700 font-extrabold">{r.b30p || '—'}</td>
                          <td className="py-2 px-2 text-right font-extrabold text-slate-950">{r.total}</td>
                          <td className="py-2 px-2 text-right text-slate-600">{r.avgDays.toFixed(1)}</td>
                          <td className="py-2 px-2.5 text-right text-slate-800">{fmtMoney(r.amount)}</td>
                        </tr>
                      ))}
                    </tbody>
                  </table>
                </div>
              </div>
            ))}
          </div>
        </div>
      )}

      {/* TAB 3: DURATION QUERIES & REPORT PER STATUS */}
      {tab === 'status' && (
        <div className="bg-white border border-slate-200 rounded-xl overflow-hidden shadow-xs">
          <div className="px-4 py-3 bg-slate-50 border-b border-slate-200 flex items-center justify-between">
            <div>
              <h3 className="text-xs font-extrabold text-slate-900">Query &amp; Ticket Duration Report per Status</h3>
              <p className="text-[10px] text-slate-500">Click any status row to filter the Dashboard Ticket Queue directly</p>
            </div>
            <button
              type="button"
              onClick={() => exportSheet('Status_Duration_Report', 'Status Report', statusReport.map((s) => ({
                Status: s.status,
                Count: s.count,
                SharePct: Number(s.sharePct.toFixed(1)),
                AvgDays: Number(s.avgDays.toFixed(1)),
                MinDays: Number(s.minDays.toFixed(1)),
                MaxDays: Number(s.maxDays.toFixed(1)),
                TotalAmount: Number(s.amount.toFixed(2)),
                TotalVariance: Number(s.diff.toFixed(2)),
              })))}
              className="px-2.5 py-1 text-[11px] font-bold bg-emerald-700 hover:bg-emerald-600 text-white rounded inline-flex items-center gap-1"
            >
              <Download className="w-3 h-3" /> Excel
            </button>
          </div>
          <div className="overflow-auto">
            <table className="w-full text-xs text-left border-collapse">
              <thead className="bg-slate-800 text-white text-[11px]">
                <tr>
                  <th className="py-2.5 px-3">Status</th>
                  <th className="py-2.5 px-3 w-48">Volume Share</th>
                  <th className="py-2.5 px-3 text-right">Count</th>
                  <th className="py-2.5 px-3 text-right">Avg Days</th>
                  <th className="py-2.5 px-3 text-right">Min Days</th>
                  <th className="py-2.5 px-3 text-right">Max Days</th>
                  <th className="py-2.5 px-3 text-right">Total Amount</th>
                  <th className="py-2.5 px-3 text-right">Total Variance</th>
                </tr>
              </thead>
              <tbody className="divide-y divide-slate-200">
                {statusReport.map((s) => (
                  <tr
                    key={s.status}
                    onClick={() => onSelectCategory?.('status', s.status)}
                    className="hover:bg-blue-50 cursor-pointer"
                  >
                    <td className="py-2.5 px-3 font-bold text-slate-900">{s.status}</td>
                    <td className="py-2.5 px-3">
                      <div className="flex items-center gap-2">
                        <div className="flex-1 h-2.5 bg-slate-100 rounded-sm overflow-hidden">
                          <div style={{ width: `${(s.count / maxStatusCount) * 100}%` }} className="h-full bg-blue-700" />
                        </div>
                        <span className="font-mono text-[10px] text-slate-600 w-10 text-right">{s.sharePct.toFixed(0)}%</span>
                      </div>
                    </td>
                    <td className="py-2.5 px-3 text-right font-mono font-extrabold text-slate-950">{s.count}</td>
                    <td className="py-2.5 px-3 text-right font-mono font-bold text-blue-800">{s.avgDays.toFixed(1)}d</td>
                    <td className="py-2.5 px-3 text-right font-mono text-slate-600">{s.minDays.toFixed(1)}d</td>
                    <td className="py-2.5 px-3 text-right font-mono text-red-700 font-semibold">{s.maxDays.toFixed(1)}d</td>
                    <td className="py-2.5 px-3 text-right font-mono">{fmtMoney(s.amount)}</td>
                    <td className="py-2.5 px-3 text-right font-mono text-amber-800">{fmtMoney(s.diff)}</td>
                  </tr>
                ))}
              </tbody>
            </table>
          </div>
        </div>
      )}

      {/* TAB 4: RESPONSIBLES & DISPUTE TYPES */}
      {tab === 'categories' && (
        <div className="grid grid-cols-1 xl:grid-cols-2 gap-4">
          {([
            { title: 'Workload by Responsible', rows: categoryStats.byResponsible, dim: 'responsable' as const, color: 'bg-indigo-700' },
            { title: 'Tickets by Dispute / Request Type', rows: categoryStats.byType, dim: 'typeQuery' as const, color: 'bg-blue-700' },
          ]).map((grp) => {
            const maxVal = Math.max(1, ...grp.rows.map((r) => r.count));
            return (
              <div key={grp.title} className="bg-white border border-slate-200 rounded-xl overflow-hidden shadow-xs">
                <div className="px-4 py-3 bg-slate-50 border-b border-slate-200 font-extrabold text-xs text-slate-900">
                  {grp.title}
                </div>
                <div className="p-3.5 space-y-2.5 max-h-[420px] overflow-auto">
                  {grp.rows.map((r) => (
                    <button
                      key={r.label}
                      type="button"
                      onClick={() => onSelectCategory?.(grp.dim, r.label)}
                      className="w-full text-left space-y-1 hover:bg-slate-50 p-1 rounded"
                    >
                      <div className="flex items-center justify-between text-xs gap-2">
                        <span className="font-bold text-slate-800 truncate">{r.label}</span>
                        <span className="font-mono text-[11px] text-slate-600 shrink-0">
                          {r.count} · {fmtMoney(r.amount)}
                        </span>
                      </div>
                      <div className="w-full h-2.5 bg-slate-100 rounded-sm overflow-hidden">
                        <div style={{ width: `${(r.count / maxVal) * 100}%` }} className={`h-full ${grp.color}`} />
                      </div>
                    </button>
                  ))}
                </div>
              </div>
            );
          })}
        </div>
      )}
    </div>
  );
};
