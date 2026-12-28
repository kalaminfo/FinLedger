import React, { useEffect, useState } from 'react';
import * as XLSX from 'xlsx';
import { AlertCircle, Download, FileSpreadsheet, Loader2 } from 'lucide-react';
import { api } from '../utils/api';

interface ExcelPreviewPaneProps {
  fileName: string;
  basketId: string;
  heightClass?: string;
}

export const ExcelPreviewPane: React.FC<ExcelPreviewPaneProps> = ({
  fileName,
  basketId,
  heightClass = 'h-[52vh]',
}) => {
  const [loading, setLoading] = useState(true);
  const [error, setError] = useState('');
  const [sheets, setSheets] = useState<string[]>([]);
  const [activeSheet, setActiveSheet] = useState('');
  const [rows, setRows] = useState<string[][]>([]);
  const [wbObj, setWbObj] = useState<XLSX.WorkBook | null>(null);
  const [truncated, setTruncated] = useState(false);

  useEffect(() => {
    let cancelled = false;
    setLoading(true);
    setError('');
    setSheets([]);
    setRows([]);
    setWbObj(null);

    const load = async () => {
      try {
        const url = api.resolveUrl(`/api/basket/${encodeURIComponent(basketId)}/raw`);
        const token = api.getToken();
        const res = await fetch(url, {
          headers: token ? { Authorization: `Bearer ${token}` } : {},
        });
        if (!res.ok) throw new Error(`Failed to fetch spreadsheet (${res.status}).`);
        const buf = await res.arrayBuffer();
        if (cancelled) return;
        const workbook = XLSX.read(buf, { type: 'array' });
        const names = workbook.SheetNames || [];
        if (names.length === 0) throw new Error('Workbook contains no readable sheets.');
        setWbObj(workbook);
        setSheets(names);
        setActiveSheet(names[0]);
      } catch (e) {
        if (!cancelled) {
          setError(e instanceof Error ? e.message : 'Unable to preview Excel file.');
        }
      } finally {
        if (!cancelled) setLoading(false);
      }
    };

    void load();
    return () => {
      cancelled = true;
    };
  }, [basketId]);

  useEffect(() => {
    if (!wbObj || !activeSheet) return;
    const ws = wbObj.Sheets[activeSheet];
    if (!ws) return;
    const rawRows = XLSX.utils.sheet_to_json<unknown[]>(ws, {
      header: 1,
      defval: '',
      raw: false,
    });
    const MAX_ROWS = 200;
    setTruncated(rawRows.length > MAX_ROWS);
    setRows(
      rawRows.slice(0, MAX_ROWS).map((r) =>
        (Array.isArray(r) ? r : []).map((c) => String(c ?? ''))
      )
    );
  }, [wbObj, activeSheet]);

  const maxCols = rows.reduce((m, r) => Math.max(m, r.length), 0);

  return (
    <div className={`bg-white border border-slate-300 rounded-lg flex flex-col overflow-hidden ${heightClass}`}>
      <div className="bg-emerald-900 text-white px-3 py-1.5 flex flex-wrap items-center justify-between gap-2 shrink-0">
        <div className="flex items-center gap-2 min-w-0">
          <FileSpreadsheet className="w-3.5 h-3.5 text-emerald-300 shrink-0" />
          <span className="text-[11px] font-bold font-mono truncate" title={fileName}>
            Excel Preview · {fileName}
          </span>
        </div>
        <div className="flex items-center gap-1.5 shrink-0">
          {sheets.length > 1 && (
            <select
              value={activeSheet}
              onChange={(e) => setActiveSheet(e.target.value)}
              className="px-2 py-0.5 text-[10px] font-semibold bg-emerald-800 text-white border border-emerald-600 rounded"
            >
              {sheets.map((s) => (
                <option key={s} value={s}>{s}</option>
              ))}
            </select>
          )}
          <a
            href={api.resolveUrl(`/api/basket/${encodeURIComponent(basketId)}/raw`)}
            className="px-2 py-0.5 text-[10px] font-semibold bg-white text-emerald-950 hover:bg-emerald-50 rounded inline-flex items-center gap-1"
          >
            <Download className="w-3 h-3" />
            Download
          </a>
        </div>
      </div>

      <div className="flex-1 overflow-auto bg-slate-50">
        {loading ? (
          <div className="h-full flex items-center justify-center gap-2 text-xs text-slate-600">
            <Loader2 className="w-4 h-4 animate-spin text-emerald-700" />
            Parsing spreadsheet preview...
          </div>
        ) : error ? (
          <div className="h-full flex flex-col items-center justify-center gap-2 p-6 text-center text-xs text-red-700">
            <AlertCircle className="w-6 h-6" />
            <span>{error}</span>
          </div>
        ) : rows.length === 0 ? (
          <div className="h-full flex items-center justify-center text-xs text-slate-500">
            Empty sheet.
          </div>
        ) : (
          <table className="w-full border-collapse text-[11px] font-mono bg-white">
            <thead className="sticky top-0 z-10 bg-slate-200 text-slate-800">
              <tr>
                <th className="border border-slate-300 px-1.5 py-1 text-center text-[10px] w-9 bg-slate-300">#</th>
                {(rows[0] || []).slice(0, maxCols).map((cell, ci) => (
                  <th
                    key={ci}
                    className="border border-slate-300 px-2 py-1 text-left font-bold whitespace-nowrap max-w-[220px] truncate"
                    title={cell}
                  >
                    {cell || `Col ${ci + 1}`}
                  </th>
                ))}
              </tr>
            </thead>
            <tbody>
              {rows.slice(1).map((row, ri) => (
                <tr key={ri} className={ri % 2 === 0 ? 'bg-white' : 'bg-slate-50/70'}>
                  <td className="border border-slate-200 px-1.5 py-1 text-center text-[10px] text-slate-400 bg-slate-100">
                    {ri + 2}
                  </td>
                  {Array.from({ length: maxCols }).map((_, ci) => (
                    <td
                      key={ci}
                      className="border border-slate-200 px-2 py-1 whitespace-nowrap max-w-[220px] truncate text-slate-800"
                      title={row[ci] || ''}
                    >
                      {row[ci] || ''}
                    </td>
                  ))}
                </tr>
              ))}
            </tbody>
          </table>
        )}
      </div>

      {truncated && (
        <div className="px-3 py-1 bg-amber-50 border-t border-amber-200 text-[10px] text-amber-900 font-semibold shrink-0">
          Showing first 200 rows. Download file to inspect full workbook.
        </div>
      )}
    </div>
  );
};
