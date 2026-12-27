import React, { useMemo, useState } from 'react';
import {
  BarChart3,
  Clock,
  Download,
  FileSpreadsheet,
  Play,
  Search,
  X,
} from 'lucide-react';
import type { UserAccount, WorkbookData } from '../types';
import { exportTableToCsv } from '../utils/localFolderSync';
import {
  computeReportExecution,
  REPORT_FAMILIES_10,
  REPORTS_500_CATALOG,
  type ReportDefinition,
} from '../utils/reports500';
import { exportTableToExcel, exportTableToPdf } from '../utils/tableExports';

interface Reports500ViewProps {
  workbook: WorkbookData;
  user?: UserAccount;
  externalSearch?: string;
}

const PAGE_SIZE = 25;

export const Reports500View: React.FC<Reports500ViewProps> = ({ workbook, user, externalSearch }) => {
  const isAdmin = !user || user.role === 'admin';
  const [familyFilter, setFamilyFilter] = useState<string>('ALL');
  const [search, setSearch] = useState('');
  const [dateFrom, setDateFrom] = useState('');
  const [dateTo, setDateTo] = useState('');
  const [page, setPage] = useState(1);
  const [selectedReport, setSelectedReport] = useState<ReportDefinition>(REPORTS_500_CATALOG[0]);

  const effectiveSearch = (search || externalSearch || '').trim().toLowerCase();

  const filteredReports = useMemo(() => {
    return REPORTS_500_CATALOG.filter((r) => {
      if (familyFilter !== 'ALL' && r.familyId !== familyFilter) return false;
      if (effectiveSearch) {
        const hay = `${r.code} ${r.title} ${r.familyName} ${r.criteriaLabel} ${r.description}`.toLowerCase();
        if (!hay.includes(effectiveSearch)) return false;
      }
      return true;
    });
  }, [familyFilter, effectiveSearch]);

  const totalPages = Math.max(1, Math.ceil(filteredReports.length / PAGE_SIZE));
  const safePage = Math.min(page, totalPages);
  const visibleReports = useMemo(() => {
    const start = (safePage - 1) * PAGE_SIZE;
    return filteredReports.slice(start, start + PAGE_SIZE);
  }, [filteredReports, safePage]);

  const execution = useMemo(
    () => computeReportExecution(selectedReport, workbook, { dateFrom, dateTo }),
    [selectedReport, workbook, dateFrom, dateTo]
  );

  if (!isAdmin) {
    return (
      <div className="bg-white border border-red-200 rounded-lg p-8 text-center text-xs text-red-800 font-semibold">
        Administrator authorization required: 500 Duration &amp; Project Date Audit Reports are restricted to Administrators only.
      </div>
    );
  }

  return (
    <div className="space-y-4">
      {/* Header Banner */}
      <div className="bg-slate-900 text-white px-5 py-3.5 rounded-lg flex flex-wrap items-center justify-between gap-3">
        <div className="flex items-center gap-2.5">
          <BarChart3 className="w-4 h-4 text-blue-400 shrink-0" />
          <div>
            <h2 className="text-sm font-semibold">
              500 Financial Audit &amp; Turnaround Duration Reports ({REPORTS_500_CATALOG.length})
            </h2>
            <p className="text-[11px] text-slate-400">
              10 Audit Families (50 reports each) · Live metrics for Received-to-Drafted, Draft-to-Posted, Query Lifecycle &amp; Reconciliation
            </p>
          </div>
        </div>

        <div className="flex flex-wrap items-center gap-2">
          <button
            type="button"
            onClick={() =>
              exportTableToCsv(
                `${selectedReport.code}.csv`,
                execution.headers,
                execution.rows
              )
            }
            className="px-2.5 py-1.5 bg-slate-800 hover:bg-slate-700 text-slate-100 text-xs font-semibold rounded border border-slate-700"
          >
            CSV
          </button>
          <button
            type="button"
            onClick={() =>
              exportTableToExcel(
                `${selectedReport.code}_Audit.xls`,
                selectedReport.title.slice(0, 31),
                execution.headers,
                execution.rows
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
                `${selectedReport.code}_Audit.pdf`,
                `${selectedReport.code} · ${selectedReport.title}`,
                execution.headers,
                execution.rows
              )
            }
            className="px-2.5 py-1.5 bg-blue-700 hover:bg-blue-600 text-white text-xs font-semibold rounded inline-flex items-center gap-1"
          >
            <Download className="w-3.5 h-3.5" />
            PDF
          </button>
        </div>
      </div>

      {/* 10 Family Filter Bar + Search */}
      <div className="bg-white border border-slate-200 rounded-lg p-3.5 space-y-3">
        <div className="flex flex-wrap items-center justify-between gap-2">
          <div className="relative flex-1 min-w-[240px]">
            <Search className="w-3.5 h-3.5 text-slate-400 absolute left-2.5 top-1/2 -translate-y-1/2 pointer-events-none" />
            <input
              type="text"
              value={search}
              onChange={(e) => {
                setSearch(e.target.value);
                setPage(1);
              }}
              placeholder="Search across all 500 reports (e.g., RPT-042, duration, supplier, accrual, SLA, customs)..."
              className="w-full pl-8 pr-8 py-1.5 text-xs bg-slate-50 border border-slate-300 rounded-md focus:bg-white focus:outline-none focus:ring-2 focus:ring-blue-700"
            />
            {search && (
              <button
                type="button"
                onClick={() => {
                  setSearch('');
                  setPage(1);
                }}
                className="absolute right-2 top-1/2 -translate-y-1/2 text-slate-400 hover:text-slate-700"
              >
                <X className="w-3.5 h-3.5" />
              </button>
            )}
          </div>
          <div className="flex flex-wrap items-center gap-2 text-xs">
            <label className="text-[11px] font-semibold text-slate-600">Project From</label>
            <input
              type="date"
              value={dateFrom}
              onChange={(e) => setDateFrom(e.target.value)}
              className="px-2 py-1 text-xs font-mono border border-slate-300 rounded bg-white"
            />
            <label className="text-[11px] font-semibold text-slate-600">To</label>
            <input
              type="date"
              value={dateTo}
              onChange={(e) => setDateTo(e.target.value)}
              className="px-2 py-1 text-xs font-mono border border-slate-300 rounded bg-white"
            />
            <button
              type="button"
              onClick={() => {
                const now = new Date();
                setDateFrom(`${now.getFullYear()}-${String(now.getMonth() + 1).padStart(2, '0')}-01`);
                setDateTo(now.toISOString().slice(0, 10));
              }}
              className="px-2 py-1 text-[11px] font-semibold bg-slate-100 hover:bg-slate-200 border border-slate-300 rounded"
            >
              This Month
            </button>
            <button
              type="button"
              onClick={() => {
                const d = new Date();
                const past = new Date(d.getTime() - 30 * 86_400_000);
                setDateFrom(past.toISOString().slice(0, 10));
                setDateTo(d.toISOString().slice(0, 10));
              }}
              className="px-2 py-1 text-[11px] font-semibold bg-slate-100 hover:bg-slate-200 border border-slate-300 rounded"
            >
              Last 30d
            </button>
            <button
              type="button"
              onClick={() => {
                setDateFrom('');
                setDateTo('');
              }}
              className="px-2 py-1 text-[11px] font-semibold bg-white hover:bg-slate-100 border border-slate-300 rounded"
            >
              All Dates
            </button>
          </div>
          <span className="text-xs font-mono text-slate-600 tabular-nums">
            Showing {filteredReports.length} of 500 Reports
          </span>
        </div>

        <div className="flex flex-wrap gap-1.5">
          <button
            type="button"
            onClick={() => {
              setFamilyFilter('ALL');
              setPage(1);
            }}
            className={`px-2.5 py-1 text-xs font-semibold rounded border whitespace-nowrap ${
              familyFilter === 'ALL'
                ? 'bg-slate-900 text-white border-slate-900'
                : 'bg-slate-50 hover:bg-slate-100 text-slate-700 border-slate-200'
            }`}
          >
            All 10 Families (500)
          </button>
          {REPORT_FAMILIES_10.map((fam) => (
            <button
              key={fam.id}
              type="button"
              onClick={() => {
                setFamilyFilter(fam.id);
                setPage(1);
              }}
              className={`px-2.5 py-1 text-xs font-semibold rounded border whitespace-nowrap ${
                familyFilter === fam.id
                  ? 'bg-blue-800 text-white border-blue-800'
                  : 'bg-slate-50 hover:bg-slate-100 text-slate-700 border-slate-200'
              }`}
            >
              {fam.index}. {fam.name.split(' ')[0]} (50)
            </button>
          ))}
        </div>
      </div>

      {/* Main Split: 500 Report Catalog (Left) + Live Computed Audit Output (Right) */}
      <div className="grid grid-cols-1 lg:grid-cols-12 gap-4">
        {/* Catalog List */}
        <div className="lg:col-span-5 bg-white border border-slate-200 rounded-lg overflow-hidden flex flex-col">
          <div className="px-3.5 py-2.5 bg-slate-100 border-b border-slate-200 flex items-center justify-between gap-2 text-xs font-bold text-slate-800">
            <span>Audit Catalog ({filteredReports.length})</span>
            <div className="flex items-center gap-1.5 font-mono text-[11px]">
              <button
                type="button"
                disabled={safePage <= 1}
                onClick={() => setPage((p) => Math.max(1, p - 1))}
                className="px-2 py-0.5 bg-white border border-slate-300 rounded disabled:opacity-40"
              >
                Prev
              </button>
              <span>
                {safePage}/{totalPages}
              </span>
              <button
                type="button"
                disabled={safePage >= totalPages}
                onClick={() => setPage((p) => Math.min(totalPages, p + 1))}
                className="px-2 py-0.5 bg-white border border-slate-300 rounded disabled:opacity-40"
              >
                Next
              </button>
            </div>
          </div>

          <div className="max-h-[580px] overflow-y-auto divide-y divide-slate-100">
            {visibleReports.map((rep) => {
              const isSelected = rep.code === selectedReport.code;
              return (
                <button
                  key={rep.code}
                  type="button"
                  onClick={() => setSelectedReport(rep)}
                  className={`w-full text-left px-3.5 py-2.5 transition-colors flex items-start justify-between gap-2 ${
                    isSelected ? 'bg-blue-50 border-l-2 border-l-blue-800' : 'hover:bg-slate-50'
                  }`}
                >
                  <div className="min-w-0">
                    <div className="flex items-center gap-2 text-[11px]">
                      <span className="font-mono font-bold text-blue-900">{rep.code}</span>
                      <span className="text-slate-400">·</span>
                      <span className="text-slate-600 truncate">{rep.familyName}</span>
                    </div>
                    <div className={`text-xs mt-0.5 ${isSelected ? 'font-bold text-slate-950' : 'font-semibold text-slate-800'}`}>
                      {rep.title}
                    </div>
                    <div className="text-[11px] text-slate-500 font-mono mt-0.5">{rep.criteriaLabel}</div>
                  </div>
                  <Play className={`w-3.5 h-3.5 shrink-0 mt-1 ${isSelected ? 'text-blue-800' : 'text-slate-300'}`} />
                </button>
              );
            })}
          </div>
        </div>

        {/* Live Report Execution Panel */}
        <div className="lg:col-span-7 bg-white border border-slate-200 rounded-lg overflow-hidden flex flex-col">
          <div className="px-4 py-3 bg-slate-50 border-b border-slate-200 space-y-2">
            <div className="flex flex-wrap items-center justify-between gap-2">
              <div>
                <div className="flex items-center gap-2 text-xs">
                  <span className="font-mono font-bold text-blue-900">{selectedReport.code}</span>
                  <span className="text-slate-400">·</span>
                  <span className="font-semibold text-slate-700">{selectedReport.familyName}</span>
                </div>
                <h3 className="text-sm font-bold text-slate-950 mt-0.5">{selectedReport.title}</h3>
              </div>
            </div>
            <p className="text-[11px] text-slate-600">{selectedReport.description}</p>

            {/* KPI Strip */}
            <div className="grid grid-cols-2 sm:grid-cols-4 gap-2 pt-1">
              <div className="bg-white border border-slate-200 rounded px-2.5 py-1.5">
                <div className="text-[10px] text-slate-500">Matched Records</div>
                <div className="text-sm font-mono font-bold text-slate-900 tabular-nums">
                  {execution.summaryStats.records}
                </div>
              </div>
              <div className="bg-white border border-slate-200 rounded px-2.5 py-1.5">
                <div className="text-[10px] text-slate-500">Total Billed</div>
                <div className="text-sm font-mono font-bold text-slate-900 tabular-nums">
                  {execution.summaryStats.totalBilled.toLocaleString('en-US', { minimumFractionDigits: 2 })}
                </div>
              </div>
              <div className="bg-white border border-slate-200 rounded px-2.5 py-1.5">
                <div className="text-[10px] text-slate-500">Disputed Variance</div>
                <div className="text-sm font-mono font-bold text-amber-800 tabular-nums">
                  {execution.summaryStats.totalVariance.toLocaleString('en-US', { minimumFractionDigits: 2 })}
                </div>
              </div>
              <div className="bg-white border border-slate-200 rounded px-2.5 py-1.5">
                <div className="text-[10px] text-slate-500 flex items-center gap-1">
                  <Clock className="w-3 h-3" />
                  Avg Duration
                </div>
                <div className="text-sm font-mono font-bold text-blue-900 tabular-nums">
                  {execution.summaryStats.avgDurationDays}d
                </div>
              </div>
            </div>
          </div>

          <div className="max-h-[480px] overflow-auto flex-1">
            {execution.rows.length === 0 ? (
              <div className="p-8 text-center text-xs text-slate-500">
                No records match this specific audit filter threshold in the active dataset.
              </div>
            ) : (
              <table className="w-full text-left border-collapse text-xs">
                <thead className="sticky top-0 bg-slate-800 text-slate-100">
                  <tr>
                    {execution.headers.map((h) => (
                      <th key={h} className="py-2 px-2.5 font-semibold whitespace-nowrap">
                        {h}
                      </th>
                    ))}
                  </tr>
                </thead>
                <tbody className="divide-y divide-slate-100">
                  {execution.rows.map((row, idx) => (
                    <tr key={idx} className="hover:bg-slate-50">
                      {row.map((cell, cIdx) => (
                        <td
                          key={cIdx}
                          className={`py-2 px-2.5 ${
                            typeof cell === 'number'
                              ? 'font-mono text-right tabular-nums font-semibold text-slate-900'
                              : 'text-slate-800'
                          }`}
                        >
                          {typeof cell === 'number' && !Number.isInteger(cell)
                            ? cell.toLocaleString('en-US', { minimumFractionDigits: 2, maximumFractionDigits: 2 })
                            : String(cell)}
                        </td>
                      ))}
                    </tr>
                  ))}
                </tbody>
              </table>
            )}
          </div>
        </div>
      </div>
    </div>
  );
};
