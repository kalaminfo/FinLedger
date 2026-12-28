import React, { useRef, useState } from 'react';
import {
  AlertCircle,
  CheckCircle2,
  Download,
  SkipForward,
  Upload,
  X,
} from 'lucide-react';
import type { WorkbookData } from '../types';
import { api } from '../utils/api';

export interface ImportJournalTableStat {
  table: string;
  total: number;
  added: number;
  ignored: number;
  rejected: number;
}

export interface ImportJournalEntry {
  table: string;
  key: string;
  status: 'added' | 'ignored' | 'rejected';
  reason: string;
}

export interface ImportJournalReport {
  fileName: string;
  importedAt: string;
  totals: {
    added: number;
    ignored: number;
    rejected: number;
  };
  tables: ImportJournalTableStat[];
  entries: ImportJournalEntry[];
}

interface ImportDataJournalControlProps {
  onWorkbookReplaced: (nextWb: WorkbookData) => void;
  onNotice?: (msg: string) => void;
  onError?: (msg: string) => void;
  compact?: boolean;
}

export const ImportDataJournalControl: React.FC<ImportDataJournalControlProps> = ({
  onWorkbookReplaced,
  onNotice,
  onError,
  compact = false,
}) => {
  const fileRef = useRef<HTMLInputElement>(null);
  const [importing, setImporting] = useState(false);
  const [journal, setJournal] = useState<ImportJournalReport | null>(null);
  const [filter, setFilter] = useState<'all' | 'added' | 'ignored' | 'rejected'>('all');

  const handleFile = async (file: File) => {
    setImporting(true);
    try {
      const base64Data = await new Promise<string>((resolve, reject) => {
        const reader = new FileReader();
        reader.onload = () => resolve(String(reader.result || ''));
        reader.onerror = () => reject(new Error(`Failed to read ${file.name}`));
        reader.readAsDataURL(file);
      });

      const res = await api.request<{
        workbook: WorkbookData;
        journal: ImportJournalReport;
      }>('/api/import/data-zip', {
        method: 'POST',
        body: JSON.stringify({ fileName: file.name, base64Data }),
      });

      onWorkbookReplaced(res.workbook);
      setJournal(res.journal);
      setFilter('all');
      onNotice?.(
        `Import complete: ${res.journal.totals.added} added, ${res.journal.totals.ignored} ignored (already existed), ${res.journal.totals.rejected} rejected.`
      );
    } catch (err) {
      onError?.(err instanceof Error ? err.message : 'Data import failed.');
    } finally {
      setImporting(false);
    }
  };

  const downloadJournalCsv = () => {
    if (!journal) return;
    const esc = (v: unknown) => {
      const s = String(v ?? '');
      return s.includes(',') || s.includes('"') || s.includes('\n')
        ? `"${s.replace(/"/g, '""')}"`
        : s;
    };
    const lines = [
      ['Table', 'Record Key', 'Status', 'Reason'].map(esc).join(','),
      ...journal.entries.map((e) => [e.table, e.key, e.status, e.reason].map(esc).join(',')),
    ];
    const blob = new Blob(['\ufeff' + lines.join('\r\n')], {
      type: 'text/csv;charset=utf-8;',
    });
    const url = URL.createObjectURL(blob);
    const a = document.createElement('a');
    a.href = url;
    a.download = `FinLedger_Import_Journal_${new Date().toISOString().slice(0, 10)}.csv`;
    document.body.appendChild(a);
    a.click();
    document.body.removeChild(a);
    URL.revokeObjectURL(url);
  };

  const visibleEntries = (journal?.entries || []).filter(
    (e) => filter === 'all' || e.status === filter
  );

  return (
    <>
      <input
        ref={fileRef}
        type="file"
        accept=".zip,.json,application/zip,application/json"
        className="hidden"
        onChange={(e) => {
          const f = e.target.files?.[0];
          if (f) void handleFile(f);
          e.target.value = '';
        }}
      />
      <button
        type="button"
        disabled={importing}
        onClick={() => fileRef.current?.click()}
        className={
          compact
            ? 'px-3.5 py-2 bg-indigo-700 hover:bg-indigo-600 disabled:opacity-60 text-white text-xs font-semibold rounded-md inline-flex items-center gap-1.5 shrink-0'
            : 'px-4 py-2 bg-indigo-700 hover:bg-indigo-800 disabled:opacity-60 text-white text-xs font-semibold rounded-md inline-flex items-center gap-2'
        }
        title="Import a previously exported ZIP or JSON archive (ignores records that already exist, imports only new ones, and prints a full journal)"
      >
        <Upload className={compact ? 'w-3.5 h-3.5' : 'w-4 h-4'} />
        {importing ? 'Importing...' : 'Import Data (ZIP / JSON)'}
      </button>

      {journal && (
        <div
          className="fixed inset-0 z-50 bg-slate-950/75 backdrop-blur-xs flex items-center justify-center p-4"
          onClick={() => setJournal(null)}
        >
          <div
            className="bg-white rounded-xl shadow-2xl border border-slate-300 w-full max-w-5xl max-h-[90vh] flex flex-col overflow-hidden text-slate-900"
            onClick={(e) => e.stopPropagation()}
          >
            <div className="bg-slate-900 text-white px-5 py-3 flex flex-wrap items-center justify-between gap-2 shrink-0">
              <div>
                <h3 className="text-sm font-bold">Import Data Journal</h3>
                <p className="text-[11px] text-slate-300 font-mono">
                  {journal.fileName} · {journal.importedAt} · Existing records ignored automatically
                </p>
              </div>
              <div className="flex items-center gap-2">
                <button
                  type="button"
                  onClick={downloadJournalCsv}
                  className="px-3 py-1.5 bg-emerald-700 hover:bg-emerald-600 text-white text-xs font-semibold rounded inline-flex items-center gap-1.5"
                >
                  <Download className="w-3.5 h-3.5" />
                  Download Journal (CSV)
                </button>
                <button
                  type="button"
                  onClick={() => setJournal(null)}
                  className="p-1.5 text-slate-300 hover:text-white rounded"
                >
                  <X className="w-4 h-4" />
                </button>
              </div>
            </div>

            <div className="p-4 overflow-y-auto space-y-4">
              {/* Totals Strip */}
              <div className="grid grid-cols-1 sm:grid-cols-3 gap-3">
                <div className="p-3 rounded-lg border border-emerald-200 bg-emerald-50 flex items-center gap-3">
                  <CheckCircle2 className="w-5 h-5 text-emerald-700 shrink-0" />
                  <div>
                    <div className="text-[11px] font-semibold text-emerald-900">Added (Imported)</div>
                    <div className="text-xl font-bold font-mono text-emerald-800">{journal.totals.added}</div>
                  </div>
                </div>
                <div className="p-3 rounded-lg border border-amber-200 bg-amber-50 flex items-center gap-3">
                  <SkipForward className="w-5 h-5 text-amber-700 shrink-0" />
                  <div>
                    <div className="text-[11px] font-semibold text-amber-900">Ignored (Already Existed)</div>
                    <div className="text-xl font-bold font-mono text-amber-800">{journal.totals.ignored}</div>
                  </div>
                </div>
                <div className="p-3 rounded-lg border border-red-200 bg-red-50 flex items-center gap-3">
                  <AlertCircle className="w-5 h-5 text-red-700 shrink-0" />
                  <div>
                    <div className="text-[11px] font-semibold text-red-900">Rejected (Invalid / Error)</div>
                    <div className="text-xl font-bold font-mono text-red-800">{journal.totals.rejected}</div>
                  </div>
                </div>
              </div>

              {/* Per-table Summary */}
              <div className="border border-slate-200 rounded-lg overflow-hidden">
                <div className="px-3 py-2 bg-slate-100 border-b border-slate-200 text-xs font-bold">
                  Per-Table Import Summary
                </div>
                <div className="overflow-x-auto max-h-52">
                  <table className="w-full text-xs">
                    <thead className="bg-slate-50 border-b border-slate-200 text-left text-[11px] text-slate-600 sticky top-0">
                      <tr>
                        <th className="px-3 py-1.5">Table / Folder</th>
                        <th className="px-3 py-1.5 text-right">Total</th>
                        <th className="px-3 py-1.5 text-right text-emerald-800">Added</th>
                        <th className="px-3 py-1.5 text-right text-amber-800">Ignored</th>
                        <th className="px-3 py-1.5 text-right text-red-800">Rejected</th>
                      </tr>
                    </thead>
                    <tbody className="divide-y divide-slate-100 font-mono">
                      {journal.tables.map((t) => (
                        <tr key={t.table}>
                          <td className="px-3 py-1.5 font-semibold text-slate-900">{t.table}</td>
                          <td className="px-3 py-1.5 text-right">{t.total}</td>
                          <td className="px-3 py-1.5 text-right text-emerald-700 font-bold">{t.added}</td>
                          <td className="px-3 py-1.5 text-right text-amber-700">{t.ignored}</td>
                          <td className="px-3 py-1.5 text-right text-red-700">{t.rejected}</td>
                        </tr>
                      ))}
                    </tbody>
                  </table>
                </div>
              </div>

              {/* Detailed Journal Entries */}
              <div className="border border-slate-200 rounded-lg overflow-hidden">
                <div className="px-3 py-2 bg-slate-100 border-b border-slate-200 flex flex-wrap items-center justify-between gap-2">
                  <span className="text-xs font-bold">
                    Detailed Event Journal ({visibleEntries.length} rows)
                  </span>
                  <div className="flex items-center gap-1">
                    {(['all', 'added', 'ignored', 'rejected'] as const).map((k) => (
                      <button
                        key={k}
                        type="button"
                        onClick={() => setFilter(k)}
                        className={`px-2 py-0.5 text-[10px] font-bold rounded uppercase ${
                          filter === k
                            ? 'bg-slate-900 text-white'
                            : 'bg-white text-slate-700 border border-slate-300 hover:bg-slate-50'
                        }`}
                      >
                        {k}
                      </button>
                    ))}
                  </div>
                </div>
                <div className="overflow-x-auto max-h-64">
                  <table className="w-full text-[11px]">
                    <thead className="bg-slate-50 border-b border-slate-200 text-left text-slate-600 sticky top-0">
                      <tr>
                        <th className="px-3 py-1.5">Status</th>
                        <th className="px-3 py-1.5">Table</th>
                        <th className="px-3 py-1.5">Record / File Key</th>
                        <th className="px-3 py-1.5">Reason</th>
                      </tr>
                    </thead>
                    <tbody className="divide-y divide-slate-100">
                      {visibleEntries.slice(0, 400).map((e, i) => (
                        <tr key={`${e.table}-${e.key}-${i}`}>
                          <td className="px-3 py-1 font-bold uppercase whitespace-nowrap">
                            <span
                              className={`px-1.5 py-0.5 rounded text-[10px] ${
                                e.status === 'added'
                                  ? 'bg-emerald-100 text-emerald-800'
                                  : e.status === 'ignored'
                                    ? 'bg-amber-100 text-amber-800'
                                    : 'bg-red-100 text-red-800'
                              }`}
                            >
                              {e.status}
                            </span>
                          </td>
                          <td className="px-3 py-1 font-mono text-slate-700 whitespace-nowrap">{e.table}</td>
                          <td className="px-3 py-1 font-mono text-slate-900 max-w-[240px] truncate" title={e.key}>
                            {e.key}
                          </td>
                          <td className="px-3 py-1 text-slate-600">{e.reason}</td>
                        </tr>
                      ))}
                      {visibleEntries.length === 0 && (
                        <tr>
                          <td colSpan={4} className="px-3 py-6 text-center text-slate-500">
                            No entries matching "{filter}".
                          </td>
                        </tr>
                      )}
                    </tbody>
                  </table>
                </div>
              </div>
            </div>
          </div>
        </div>
      )}
    </>
  );
};
