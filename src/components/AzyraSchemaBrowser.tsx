import React, { useEffect, useMemo, useState } from 'react';
import * as XLSX from 'xlsx';
import {
  BookmarkPlus,
  Check,
  Code2,
  Copy,
  Database,
  Download,
  FileSpreadsheet,
  KeyRound,
  Link2,
  Loader2,
  Search,
  Table2,
  Trash2,
} from 'lucide-react';
import type { DetailSQLConfig, SqlExtractPreset } from '../types';
import { api } from '../utils/api';

type CompactColumn = [string, string, string, string?]; // [name, typeLabel, flags (P=PK,I=Ident,N=Null), fkRef?]
interface SchemaIndexPayload {
  db: string;
  tableCount: number;
  colCount: number;
  tables: Record<string, [string, CompactColumn[]]>;
}

interface AzyraSchemaBrowserProps {
  detailSQL: DetailSQLConfig;
  presets: SqlExtractPreset[];
  onPresetsUpdated: (presets: SqlExtractPreset[]) => void;
}

export const AzyraSchemaBrowser: React.FC<AzyraSchemaBrowserProps> = ({
  detailSQL,
  presets,
  onPresetsUpdated,
}) => {
  const [index, setIndex] = useState<SchemaIndexPayload | null>(null);
  const [loading, setLoading] = useState(true);
  const [loadErr, setLoadErr] = useState('');

  const [search, setSearch] = useState('');
  const [colFilter, setColFilter] = useState<'all' | 'pk' | 'fk'>('all');
  const [selectedTable, setSelectedTable] = useState<string>('');
  const [selectedCols, setSelectedCols] = useState<string[]>([]);
  const [whereClause, setWhereClause] = useState('');
  const [rowLimit, setRowLimit] = useState(500);
  const [presetName, setPresetName] = useState('');
  const [savingPreset, setSavingPreset] = useState(false);
  const [codeTab, setCodeTab] = useState<'cols' | 'sql' | 'vba'>('cols');
  const [copied, setCopied] = useState(false);
  const [notice, setNotice] = useState('');

  useEffect(() => {
    let active = true;
    fetch('/assets/azyra_schema_index.json')
      .then((r) => {
        if (!r.ok) throw new Error(`HTTP ${r.status}`);
        return r.json() as Promise<SchemaIndexPayload>;
      })
      .then((data) => {
        if (!active) return;
        setIndex(data);
        const firstKey = Object.keys(data.tables).find((k) => /transaction|invoice|ledger|supplier/i.test(k)) || Object.keys(data.tables)[0] || '';
        setSelectedTable(firstKey);
        if (firstKey && data.tables[firstKey]) {
          setSelectedCols(data.tables[firstKey][1].slice(0, 12).map((c) => c[0]));
        }
      })
      .catch((e) => {
        if (active) setLoadErr(e instanceof Error ? e.message : 'Unable to load local Azyra schema index.');
      })
      .finally(() => {
        if (active) setLoading(false);
      });
    return () => {
      active = false;
    };
  }, []);

  const tableMatches = useMemo(() => {
    if (!index) return [];
    const q = search.trim().toLowerCase();
    const keys = Object.keys(index.tables);
    const out: { key: string; schema: string; colCount: number; matchedCols: number }[] = [];
    for (const k of keys) {
      const [schema, cols] = index.tables[k];
      if (!q) {
        out.push({ key: k, schema, colCount: cols.length, matchedCols: 0 });
      } else {
        const tblHit = k.toLowerCase().includes(q);
        const colHits = cols.filter((c) => c[0].toLowerCase().includes(q) || (c[3] || '').toLowerCase().includes(q)).length;
        if (tblHit || colHits > 0) {
          out.push({ key: k, schema, colCount: cols.length, matchedCols: colHits });
        }
      }
    }
    return out.sort((a, b) => b.matchedCols - a.matchedCols || a.key.localeCompare(b.key)).slice(0, 120);
  }, [index, search]);

  const activeEntry = index && selectedTable ? index.tables[selectedTable] : undefined;
  const activeSchema = activeEntry?.[0] || 'dbo';
  const activeCols = useMemo(() => {
    const raw = activeEntry?.[1] || [];
    const q = search.trim().toLowerCase();
    return raw.filter((c) => {
      if (colFilter === 'pk' && !c[2].includes('P')) return false;
      if (colFilter === 'fk' && !c[3]) return false;
      if (q && !selectedTable.toLowerCase().includes(q) && !c[0].toLowerCase().includes(q) && !(c[3] || '').toLowerCase().includes(q)) {
        return false;
      }
      return true;
    });
  }, [activeEntry, colFilter, search, selectedTable]);

  const selectTable = (tblKey: string) => {
    setSelectedTable(tblKey);
    const cols = index?.tables[tblKey]?.[1] || [];
    setSelectedCols(cols.slice(0, 15).map((c) => c[0]));
  };

  const toggleCol = (name: string) => {
    setSelectedCols((prev) => (prev.includes(name) ? prev.filter((x) => x !== name) : [...prev, name]));
  };

  const generatedSql = useMemo(() => {
    if (!selectedTable) return '';
    const cols = selectedCols.length > 0 ? selectedCols : (activeEntry?.[1] || []).map((c) => c[0]);
    const cleanTbl = selectedTable.includes('.') ? selectedTable : `[${activeSchema}].[${selectedTable}]`;
    const colLines = cols.map((c) => `  [${c}]`).join(',\n');
    const whereLine = whereClause.trim() ? `\nWHERE ${whereClause.trim()}` : '';
    return `SELECT TOP ${Math.max(1, rowLimit)}\n${colLines}\nFROM ${cleanTbl}${whereLine};`;
  }, [selectedTable, selectedCols, activeEntry, activeSchema, whereClause, rowLimit]);

  const generatedVba = useMemo(() => {
    const cols = selectedCols.length > 0 ? selectedCols : (activeEntry?.[1] || []).slice(0, 20).map((c) => c[0]);
    const safeFn = selectedTable.replace(/[^a-zA-Z0-9_]/g, '_') || 'ExtractTable';
    const sqlEscaped = `SELECT TOP ${Math.max(1, rowLimit)} ${cols.map((c) => `[${c}]`).join(', ')} FROM [${activeSchema}].[${selectedTable}]${whereClause.trim() ? ` WHERE ${whereClause.trim().replace(/"/g, '""')}` : ''}`;
    return `Option Explicit
' Generated from FinLedger DetailSQL Schema Browser
' Modeled on Reststatement45x_FromForm (reads DetailSQL credentials from Excel Table)
Sub Extract_${safeFn}()
    Dim conn As Object, rs As Object
    Dim lo As ListObject
    Dim usr As String, pwd As String, db As String, srv As String
    Dim wsOut As Worksheet, i As Long

    Set lo = ThisWorkbook.Worksheets("Table").ListObjects("DetailSQL")
    usr = lo.DataBodyRange(1, 2).Value ' username
    pwd = lo.DataBodyRange(2, 2).Value ' password
    db  = lo.DataBodyRange(3, 2).Value ' db name
    srv = lo.DataBodyRange(4, 2).Value ' server name

    Set conn = CreateObject("ADODB.Connection")
    conn.ConnectionTimeout = 30
    conn.Open "Driver={${detailSQL.driver || 'ODBC Driver 13 for SQL Server'}};" & _
              "Server=" & srv & ";Database=" & db & ";Uid=" & usr & ";Pwd=" & pwd & ";"

    Set rs = CreateObject("ADODB.Recordset")
    rs.Open "${sqlEscaped}", conn, 3, 1

    Set wsOut = ThisWorkbook.Worksheets.Add
    wsOut.Name = Left("${safeFn}", 28)
    For i = 0 To rs.Fields.Count - 1
        wsOut.Cells(1, i + 1).Value = rs.Fields(i).Name
    Next i
    If Not rs.EOF Then wsOut.Cells(2, 1).CopyFromRecordset rs

    rs.Close: conn.Close
    MsgBox "Extracted " & (wsOut.UsedRange.Rows.Count - 1) & " row(s) from ${selectedTable}.", vbInformation
End Sub`;
  }, [selectedTable, selectedCols, activeEntry, activeSchema, whereClause, rowLimit, detailSQL.driver]);

  const handleSavePreset = async () => {
    if (!presetName.trim() || !selectedTable || selectedCols.length === 0) return;
    setSavingPreset(true);
    setNotice('');
    try {
      const res = await api.request<{ sqlPresets: SqlExtractPreset[] }>('/api/sql-presets', {
        method: 'POST',
        body: JSON.stringify({
          name: presetName.trim(),
          tableName: selectedTable,
          schemaName: activeSchema,
          columns: selectedCols,
          whereClause,
          rowLimit,
        }),
      });
      onPresetsUpdated(res.sqlPresets);
      setPresetName('');
      setNotice(`Saved preset "${presetName.trim()}" (${selectedCols.length} columns from ${selectedTable}).`);
    } catch (e) {
      setNotice(e instanceof Error ? e.message : 'Failed to save preset.');
    } finally {
      setSavingPreset(false);
    }
  };

  const handleDeletePreset = async (id: string) => {
    try {
      const res = await api.request<{ sqlPresets: SqlExtractPreset[] }>(`/api/sql-presets/${encodeURIComponent(id)}`, {
        method: 'DELETE',
      });
      onPresetsUpdated(res.sqlPresets);
    } catch {
      // ignore
    }
  };

  const handleExportExcel = () => {
    if (!selectedTable || !activeEntry) return;
    const cols = activeEntry[1].map((c) => ({
      Selected: selectedCols.includes(c[0]) ? 'YES' : 'NO',
      Database: index?.db || detailSQL.dbName || 'Azyra5992Data002',
      Schema: activeSchema,
      Table: selectedTable,
      ColumnName: c[0],
      DataType: c[1],
      IsPrimaryKey: c[2].includes('P') ? 'YES' : 'NO',
      IsIdentity: c[2].includes('I') ? 'YES' : 'NO',
      IsNullable: c[2].includes('N') ? 'YES' : 'NO',
      ForeignKeyRef: c[3] || '',
    }));
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(cols), 'Table Schema');
    XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet([selectedCols.length ? selectedCols : activeEntry[1].map((c) => c[0])]), 'Extract Template');
    XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet([['SQL Query'], [generatedSql], [''], ['Excel VBA Macro'], [generatedVba]]), 'SQL & VBA');
    XLSX.writeFile(wb, `Azyra_Schema_${selectedTable.replace(/[^a-zA-Z0-9_-]/g, '_')}.xlsx`);
  };

  const copyText = async (txt: string) => {
    try {
      await navigator.clipboard.writeText(txt);
      setCopied(true);
      window.setTimeout(() => setCopied(false), 1500);
    } catch {
      // ignore
    }
  };

  return (
    <div className="bg-white border border-slate-300 rounded-xl overflow-hidden shadow-xs">
      <div className="bg-slate-900 text-white px-5 py-3 flex flex-wrap items-center justify-between gap-2">
        <div className="flex items-center gap-2">
          <Database className="w-4 h-4 text-sky-400" />
          <div>
            <h3 className="text-sm font-bold">
              Local SQL Server Schema Browser &amp; Excel Extractor ({index?.db || 'Azyra5992Data002'})
            </h3>
            <p className="text-[10px] text-slate-300">
              {index
                ? `${index.tableCount.toLocaleString()} tables · ${index.colCount.toLocaleString()} headers indexed locally from your attached CSV · Save presets & export Excel/VBA`
                : 'Loading local schema catalog...'}
            </p>
          </div>
        </div>
        <div className="flex items-center gap-2">
          <button
            type="button"
            disabled={!selectedTable}
            onClick={handleExportExcel}
            className="px-3 py-1.5 text-xs font-bold bg-emerald-700 hover:bg-emerald-600 disabled:opacity-50 text-white rounded inline-flex items-center gap-1.5"
          >
            <FileSpreadsheet className="w-3.5 h-3.5" />
            Export Excel (.xlsx)
          </button>
        </div>
      </div>

      {loadErr ? (
        <div className="p-6 text-xs text-red-700">{loadErr}</div>
      ) : loading ? (
        <div className="p-8 flex items-center justify-center gap-2 text-xs text-slate-600">
          <Loader2 className="w-4 h-4 animate-spin" /> Loading 438 Azyra tables &amp; 12,466 headers...
        </div>
      ) : (
        <div className="p-4 space-y-3">
          {/* Saved Presets Strip */}
          {presets.length > 0 && (
            <div className="bg-blue-50 border border-blue-200 rounded-lg p-2.5 flex flex-wrap items-center gap-2 text-xs">
              <span className="font-bold text-blue-950 shrink-0">Saved Presets ({presets.length}):</span>
              {presets.map((p) => (
                <div key={p.id} className="inline-flex items-center gap-1 bg-white border border-blue-300 rounded px-2 py-1">
                  <button
                    type="button"
                    onClick={() => {
                      setSelectedTable(p.tableName);
                      setSelectedCols(p.columns);
                      setWhereClause(p.whereClause || '');
                      setRowLimit(p.rowLimit || 500);
                      setNotice(`Loaded preset "${p.name}" (${p.tableName}, ${p.columns.length} columns).`);
                    }}
                    className="font-bold text-blue-900 hover:underline"
                  >
                    {p.name} <span className="font-mono font-normal text-slate-500">({p.tableName} · {p.columns.length})</span>
                  </button>
                  <button
                    type="button"
                    onClick={() => void handleDeletePreset(p.id)}
                    className="text-red-500 hover:text-red-700 ml-1"
                    title="Delete preset"
                  >
                    <Trash2 className="w-3 h-3" />
                  </button>
                </div>
              ))}
            </div>
          )}

          {notice && (
            <div className="px-3 py-1.5 rounded bg-emerald-50 border border-emerald-200 text-xs text-emerald-800 font-semibold">
              {notice}
            </div>
          )}

          {/* Local Instant Search Bar */}
          <div className="flex flex-wrap items-center gap-2">
            <div className="relative flex-1 min-w-[240px]">
              <Search className="w-3.5 h-3.5 text-slate-400 absolute left-2.5 top-1/2 -translate-y-1/2" />
              <input
                type="text"
                value={search}
                onChange={(e) => setSearch(e.target.value)}
                placeholder="Search any table name, column header, or FK reference (e.g. Transaction, Invoice, Supplier, JobNo)..."
                className="w-full pl-8 pr-3 py-2 text-xs bg-white border border-slate-300 rounded-md focus:outline-none focus:ring-2 focus:ring-blue-700"
              />
            </div>
            <div className="flex items-center gap-1 bg-slate-100 p-1 rounded border border-slate-200 text-[11px]">
              {([
                { k: 'all', label: 'All Headers' },
                { k: 'pk', label: 'PK Only' },
                { k: 'fk', label: 'FK Links' },
              ] as const).map((f) => (
                <button
                  key={f.k}
                  type="button"
                  onClick={() => setColFilter(f.k)}
                  className={`px-2 py-1 rounded font-bold ${colFilter === f.k ? 'bg-slate-900 text-white' : 'text-slate-700 hover:bg-white'}`}
                >
                  {f.label}
                </button>
              ))}
            </div>
          </div>

          {/* 2-Pane Table List + Column Selector / SQL / VBA Builder */}
          <div className="grid grid-cols-1 lg:grid-cols-12 gap-3">
            {/* LEFT: Matching Tables */}
            <div className="lg:col-span-4 border border-slate-200 rounded-lg overflow-hidden flex flex-col max-h-[500px]">
              <div className="bg-slate-800 text-white px-3 py-2 text-[11px] font-bold flex items-center justify-between">
                <span className="inline-flex items-center gap-1"><Table2 className="w-3.5 h-3.5" /> Tables ({tableMatches.length})</span>
                <span className="font-mono text-slate-300">{detailSQL.dbName}</span>
              </div>
              <div className="flex-1 overflow-y-auto divide-y divide-slate-100">
                {tableMatches.map((t) => (
                  <button
                    key={t.key}
                    type="button"
                    onClick={() => selectTable(t.key)}
                    className={`w-full px-3 py-2 text-left text-xs flex items-center justify-between gap-2 transition-colors ${
                      selectedTable === t.key ? 'bg-blue-700 text-white font-bold' : 'hover:bg-slate-50 text-slate-800'
                    }`}
                  >
                    <span className="font-mono truncate" title={t.key}>{t.key}</span>
                    <span className={`text-[10px] font-mono shrink-0 ${selectedTable === t.key ? 'text-blue-100' : 'text-slate-400'}`}>
                      {t.matchedCols > 0 ? `${t.matchedCols} hit · ` : ''}{t.colCount} cols
                    </span>
                  </button>
                ))}
              </div>
            </div>

            {/* RIGHT: Headers / SQL / VBA */}
            <div className="lg:col-span-8 border border-slate-200 rounded-lg overflow-hidden flex flex-col max-h-[500px]">
              <div className="bg-slate-800 text-white px-3 py-2 flex flex-wrap items-center justify-between gap-2">
                <div className="flex items-center gap-1">
                  <button
                    type="button"
                    onClick={() => setCodeTab('cols')}
                    className={`px-2.5 py-1 text-[11px] font-bold rounded ${codeTab === 'cols' ? 'bg-blue-600 text-white' : 'text-slate-300 hover:bg-slate-700'}`}
                  >
                    Headers ({selectedCols.length}/{activeEntry?.[1].length || 0})
                  </button>
                  <button
                    type="button"
                    onClick={() => setCodeTab('sql')}
                    className={`px-2.5 py-1 text-[11px] font-bold rounded inline-flex items-center gap-1 ${codeTab === 'sql' ? 'bg-blue-600 text-white' : 'text-slate-300 hover:bg-slate-700'}`}
                  >
                    <Code2 className="w-3 h-3" /> T-SQL Query
                  </button>
                  <button
                    type="button"
                    onClick={() => setCodeTab('vba')}
                    className={`px-2.5 py-1 text-[11px] font-bold rounded inline-flex items-center gap-1 ${codeTab === 'vba' ? 'bg-blue-600 text-white' : 'text-slate-300 hover:bg-slate-700'}`}
                  >
                    <Download className="w-3 h-3" /> Excel VBA Macro
                  </button>
                </div>
                {codeTab === 'cols' && activeEntry && (
                  <div className="flex items-center gap-2 text-[11px]">
                    <button type="button" onClick={() => setSelectedCols(activeEntry[1].map((c) => c[0]))} className="text-sky-300 hover:underline font-semibold">Select All</button>
                    <button type="button" onClick={() => setSelectedCols([])} className="text-slate-300 hover:underline">Clear</button>
                  </div>
                )}
              </div>

              {codeTab === 'cols' ? (
                <div className="flex-1 overflow-auto">
                  <table className="w-full text-[11px] text-left border-collapse">
                    <thead className="sticky top-0 bg-slate-100 text-slate-700 border-b border-slate-200">
                      <tr>
                        <th className="py-1.5 px-2 w-8"></th>
                        <th className="py-1.5 px-2 font-bold">Column Header</th>
                        <th className="py-1.5 px-2 font-bold">Data Type</th>
                        <th className="py-1.5 px-2 font-bold">Keys / Null</th>
                        <th className="py-1.5 px-2 font-bold">Foreign Key Ref</th>
                      </tr>
                    </thead>
                    <tbody className="divide-y divide-slate-100 font-mono">
                      {activeCols.map((c) => {
                        const checked = selectedCols.includes(c[0]);
                        return (
                          <tr key={c[0]} onClick={() => toggleCol(c[0])} className={`cursor-pointer ${checked ? 'bg-blue-50/70' : 'hover:bg-slate-50'}`}>
                            <td className="py-1.5 px-2">
                              <input type="checkbox" checked={checked} onChange={() => {}} className="accent-blue-700" />
                            </td>
                            <td className="py-1.5 px-2 font-bold text-slate-900">{c[0]}</td>
                            <td className="py-1.5 px-2 text-slate-600">{c[1]}</td>
                            <td className="py-1.5 px-2 space-x-1">
                              {c[2].includes('P') && <span className="inline-flex items-center gap-0.5 px-1 bg-amber-100 text-amber-900 rounded text-[9px] font-bold"><KeyRound className="w-2.5 h-2.5" />PK</span>}
                              {c[2].includes('I') && <span className="px-1 bg-sky-100 text-sky-900 rounded text-[9px] font-bold">ID</span>}
                              {c[2].includes('N') ? <span className="text-[9px] text-slate-400">NULL</span> : <span className="text-[9px] text-red-700 font-bold">NOT NULL</span>}
                            </td>
                            <td className="py-1.5 px-2 text-blue-700">
                              {c[3] && <span className="inline-flex items-center gap-0.5"><Link2 className="w-3 h-3" />{c[3]}</span>}
                            </td>
                          </tr>
                        );
                      })}
                    </tbody>
                  </table>
                </div>
              ) : (
                <div className="flex-1 flex flex-col bg-slate-950 text-slate-100">
                  <div className="px-3 py-2 border-b border-slate-800 flex items-center justify-between text-[11px]">
                    <span className="text-slate-400">
                      {codeTab === 'sql'
                        ? `Target: ${detailSQL.serverName || 'SQL_SERVER'} / ${detailSQL.dbName || 'Azyra5992Data002'}`
                        : 'Ready to paste into Excel VBA (uses DetailSQL table credentials)'}
                    </span>
                    <button
                      type="button"
                      onClick={() => void copyText(codeTab === 'sql' ? generatedSql : generatedVba)}
                      className="px-2.5 py-1 bg-blue-700 hover:bg-blue-600 text-white rounded font-bold inline-flex items-center gap-1"
                    >
                      {copied ? <Check className="w-3 h-3" /> : <Copy className="w-3 h-3" />}
                      {copied ? 'Copied!' : 'Copy Code'}
                    </button>
                  </div>
                  <pre className="p-3 text-[11px] font-mono overflow-auto flex-1 whitespace-pre-wrap leading-relaxed">
                    {codeTab === 'sql' ? generatedSql : generatedVba}
                  </pre>
                </div>
              )}

              {/* Save Preset & Filter Footer */}
              <div className="bg-slate-100 border-t border-slate-200 px-3 py-2 flex flex-wrap items-center gap-2 text-xs">
                <input
                  type="text"
                  value={whereClause}
                  onChange={(e) => setWhereClause(e.target.value)}
                  placeholder="Optional WHERE (e.g. Status = 'Unposted')"
                  className="flex-1 min-w-[160px] px-2 py-1 font-mono bg-white border border-slate-300 rounded"
                />
                <input
                  type="number"
                  min={1}
                  max={100000}
                  value={rowLimit}
                  onChange={(e) => setRowLimit(Number(e.target.value) || 500)}
                  className="w-20 px-2 py-1 font-mono bg-white border border-slate-300 rounded text-right"
                  title="TOP N rows"
                />
                <input
                  type="text"
                  value={presetName}
                  onChange={(e) => setPresetName(e.target.value)}
                  placeholder="Preset name..."
                  className="w-36 px-2 py-1 bg-white border border-slate-300 rounded"
                />
                <button
                  type="button"
                  disabled={savingPreset || !presetName.trim() || selectedCols.length === 0}
                  onClick={() => void handleSavePreset()}
                  className="px-3 py-1 bg-blue-700 hover:bg-blue-600 disabled:opacity-50 text-white font-bold rounded inline-flex items-center gap-1"
                >
                  <BookmarkPlus className="w-3.5 h-3.5" />
                  Save Preset
                </button>
              </div>
            </div>
          </div>

          <div className="text-[10px] text-slate-500">
            Security note: This cloud workspace cannot directly reach your private LAN SQL Server ({detailSQL.serverName || 'internal host'}). Use the local schema search above to pick tables/headers, save presets, export Excel templates, and copy the generated ODBC VBA macro (`Reststatement45x_FromForm` pattern) into Excel on your LAN workstation.
          </div>
        </div>
      )}
    </div>
  );
};
