import React, { useMemo, useState } from 'react';
import {
  AlertCircle,
  CheckCircle2,
  Database,
  Download,
  FileSpreadsheet,
  Lock,
  Play,
  RefreshCw,
  Save,
  Search,
  Upload,
} from 'lucide-react';
import type {
  DetailSQLConfig,
  ExtractionSummary,
  IdentificationRecord,
  SqlExtractPreset,
  UnpostedRecord,
  UserAccount,
  WorkbookData,
} from '../types';
import { api } from '../utils/api';
import { exportTableToCsv } from '../utils/localFolderSync';
import { exportTableToExcel, exportTableToPdf } from '../utils/tableExports';
import { AzyraSchemaBrowser } from './AzyraSchemaBrowser';

interface SqlConfigViewProps {
  workbook: WorkbookData;
  onConfigUpdated: (cfg: DetailSQLConfig) => void;
  onPresetsUpdated?: (presets: SqlExtractPreset[]) => void;
  onExtracted: (payload: {
    summary: ExtractionSummary;
    unposted: UnpostedRecord[];
    identificationIE: IdentificationRecord[];
    identificationUK: IdentificationRecord[];
    identificationEFS: IdentificationRecord[];
  }) => void;
}

export const SqlConfigView: React.FC<SqlConfigViewProps> = ({
  workbook,
  onConfigUpdated,
  onPresetsUpdated,
  onExtracted,
}) => {
  const [username, setUsername] = useState(workbook.detailSQL.username);
  const [password, setPassword] = useState('');
  const [dbName, setDbName] = useState(workbook.detailSQL.dbName);
  const [serverName, setServerName] = useState(workbook.detailSQL.serverName);
  const [driver, setDriver] = useState(workbook.detailSQL.driver || 'ODBC Driver 13 for SQL Server');
  const [csvImport, setCsvImport] = useState('');
  const [saving, setSaving] = useState(false);
  const [extracting, setExtracting] = useState(false);
  const [message, setMessage] = useState('');
  const [error, setError] = useState('');

  const handleSaveConfig = async (e: React.FormEvent) => {
    e.preventDefault();
    setError('');
    setMessage('');
    setSaving(true);
    try {
      const res = await api.request<{ detailSQL: DetailSQLConfig }>('/api/sql/config', {
        method: 'PUT',
        body: JSON.stringify({ username, password, dbName, serverName, driver }),
      });
      onConfigUpdated(res.detailSQL);
      setPassword('');
      setMessage('DetailSQL connection parameters saved securely.');
    } catch (err) {
      setError(err instanceof Error ? err.message : 'Failed to save DetailSQL configuration.');
    } finally {
      setSaving(false);
    }
  };

  const parseCsvRows = (raw: string): UnpostedRecord[] => {
    const lines = raw
      .split(/\r?\n/)
      .map((l) => l.trim())
      .filter(Boolean);
    if (lines.length < 2) return [];
    const delimiter = lines[0].includes('\t') ? '\t' : ',';
    const dataLines = lines.slice(1);
    return dataLines.map((line, i) => {
      const cols = line.split(delimiter).map((c) => c.replace(/^"|"$/g, '').trim());
      return {
        id: `imp-${Date.now()}-${i}`,
        Ledger: cols[0] || '',
        TransactionDescription: cols[1] || '',
        TheirReference: cols[2] || '',
        Queried: cols[3] || '',
        Name: cols[4] || '',
        AccountNumberSource: cols[5] || '',
        CreatedDate: cols[6] || '',
        Date: cols[7] || '',
        CompanyCode: cols[8] || '',
        OurReference: cols[9] || '',
      };
    });
  };

  const handleRunExtract = async (useImported: boolean) => {
    setError('');
    setMessage('');
    setExtracting(true);
    try {
      let rows: UnpostedRecord[] | undefined;
      if (useImported) {
        const trimmed = csvImport.trim();
        if (!trimmed) {
          throw new Error('Paste CSV, TSV, or JSON SQL rows before running imported extraction.');
        }
        rows = trimmed.startsWith('[') ? (JSON.parse(trimmed) as UnpostedRecord[]) : parseCsvRows(trimmed);
        if (!rows || rows.length === 0) {
          throw new Error('No valid SQL transaction rows parsed.');
        }
      }

      const res = await api.request<{
        summary: ExtractionSummary;
        unposted: UnpostedRecord[];
        identificationIE: IdentificationRecord[];
        identificationUK: IdentificationRecord[];
        identificationEFS: IdentificationRecord[];
      }>('/api/sql/extract', {
        method: 'POST',
        body: JSON.stringify({ rows }),
      });

      onExtracted(res);
      setMessage(
        `ExtractUnpostedALL3 complete: ${res.summary.totalExtracted} unposted rows extracted. Added IE: ${res.summary.addedIE}, UK: ${res.summary.addedUK}, EFS: ${res.summary.addedEFS}.`
      );
    } catch (err) {
      setError(err instanceof Error ? err.message : 'Extraction failed.');
    } finally {
      setExtracting(false);
    }
  };

  const summary = workbook.detailSQL.lastExtractSummary;

  return (
    <div className="space-y-6">
      <div className="grid grid-cols-1 lg:grid-cols-2 gap-6">
        {/* DetailSQL Table Configuration */}
        <form onSubmit={handleSaveConfig} className="bg-white border border-slate-200 rounded-lg overflow-hidden">
          <div className="bg-slate-900 text-white px-5 py-3 border-b border-slate-800 flex items-center justify-between">
            <div className="flex items-center gap-2">
              <Database className="w-4 h-4 text-blue-400" />
              <h2 className="text-sm font-semibold">Worksheet: Table · Table: DetailSQL</h2>
            </div>
            <button
              type="submit"
              disabled={saving}
              className="px-3.5 py-1.5 text-xs font-semibold bg-blue-700 hover:bg-blue-600 rounded-md flex items-center gap-1.5"
            >
              <Save className="w-3.5 h-3.5" />
              {saving ? 'Saving...' : 'Save DetailSQL'}
            </button>
          </div>

          <div className="p-5 space-y-4">
            {error && (
              <div className="flex items-center gap-2 p-3 rounded bg-red-50 border border-red-200 text-xs text-red-700">
                <AlertCircle className="w-4 h-4 shrink-0" />
                <span>{error}</span>
              </div>
            )}
            {message && (
              <div className="flex items-center gap-2 p-3 rounded bg-emerald-50 border border-emerald-200 text-xs text-emerald-800">
                <CheckCircle2 className="w-4 h-4 shrink-0" />
                <span>{message}</span>
              </div>
            )}

            <div className="border border-slate-200 rounded-md overflow-hidden">
              <table className="w-full text-xs">
                <thead className="bg-slate-800 text-white">
                  <tr>
                    <th className="py-2 px-3 text-left font-semibold w-40">Parameter (Col 1)</th>
                    <th className="py-2 px-3 text-left font-semibold">Value (Col 2)</th>
                  </tr>
                </thead>
                <tbody className="divide-y divide-slate-200">
                  <tr>
                    <td className="py-2 px-3 font-semibold bg-slate-50 text-slate-700">Username</td>
                    <td className="py-1.5 px-2">
                      <input
                        type="text"
                        required
                        value={username}
                        onChange={(e) => setUsername(e.target.value)}
                        className="w-full px-2.5 py-1.5 font-mono border border-slate-300 rounded focus:outline-none focus:ring-2 focus:ring-blue-700"
                      />
                    </td>
                  </tr>
                  <tr>
                    <td className="py-2 px-3 font-semibold bg-slate-50 text-slate-700">Password</td>
                    <td className="py-1.5 px-2">
                      <input
                        type="password"
                        value={password}
                        onChange={(e) => setPassword(e.target.value)}
                        placeholder={
                          workbook.detailSQL.passwordSet
                            ? '•••••••• (Stored on server — enter to update)'
                            : 'Enter SQL Server password'
                        }
                        className="w-full px-2.5 py-1.5 font-mono border border-slate-300 rounded focus:outline-none focus:ring-2 focus:ring-blue-700"
                      />
                    </td>
                  </tr>
                  <tr>
                    <td className="py-2 px-3 font-semibold bg-slate-50 text-slate-700">DB name</td>
                    <td className="py-1.5 px-2">
                      <input
                        type="text"
                        required
                        value={dbName}
                        onChange={(e) => setDbName(e.target.value)}
                        className="w-full px-2.5 py-1.5 font-mono border border-slate-300 rounded focus:outline-none focus:ring-2 focus:ring-blue-700"
                      />
                    </td>
                  </tr>
                  <tr>
                    <td className="py-2 px-3 font-semibold bg-slate-50 text-slate-700">Server Name</td>
                    <td className="py-1.5 px-2">
                      <input
                        type="text"
                        required
                        value={serverName}
                        onChange={(e) => setServerName(e.target.value)}
                        className="w-full px-2.5 py-1.5 font-mono border border-slate-300 rounded focus:outline-none focus:ring-2 focus:ring-blue-700"
                      />
                    </td>
                  </tr>
                  <tr>
                    <td className="py-2 px-3 font-semibold bg-slate-50 text-slate-700">ODBC Driver</td>
                    <td className="py-1.5 px-2">
                      <input
                        type="text"
                        value={driver}
                        onChange={(e) => setDriver(e.target.value)}
                        className="w-full px-2.5 py-1.5 font-mono border border-slate-300 rounded focus:outline-none focus:ring-2 focus:ring-blue-700"
                      />
                    </td>
                  </tr>
                </tbody>
              </table>
            </div>

            <div className="bg-slate-950 text-slate-200 rounded-md p-3.5 font-mono text-[11px] space-y-2">
              <div className="text-slate-400">ADODB Connection Format &amp; SQL Query:</div>
              <div className="break-all text-blue-300">
                Driver=&#123;{driver}&#125;;Server={serverName};Database={dbName};Uid={username};Pwd=***;
              </div>
              <pre className="text-slate-300 whitespace-pre-wrap leading-relaxed pt-1 border-t border-slate-800">
{`SELECT [Ledger], [TransactionDescription], [TheirReference],
       [Queried], [Name], [AccountNumberSource],
       [CreatedDate], [Date], [CompanyCode], [OurReference]
FROM TransactionHeaders
WHERE [Status] = 'Unposted'`}
              </pre>
            </div>
          </div>
        </form>

        {/* ExtractUnpostedALL3 Execution & Dispatch Audit */}
        <div className="bg-white border border-slate-200 rounded-lg overflow-hidden flex flex-col">
          <div className="bg-slate-900 text-white px-5 py-3 border-b border-slate-800 flex items-center justify-between">
            <div>
              <h2 className="text-sm font-semibold">ExtractUnpostedALL3 · 3-View SQL Dispatch</h2>
              <p className="text-[11px] text-slate-400">
                Populates Unposted &amp; dispatches eligible rows to IE (BBL), UK (BBL/1), and EFS
              </p>
            </div>
            <button
              type="button"
              disabled={extracting}
              onClick={() => void handleRunExtract(false)}
              className="px-3.5 py-1.5 text-xs font-semibold bg-blue-700 hover:bg-blue-600 rounded-md flex items-center gap-1.5 whitespace-nowrap"
            >
              <Play className="w-3.5 h-3.5" />
              {extracting ? 'Running...' : 'Run ExtractUnpostedALL3'}
            </button>
          </div>

          <div className="p-5 space-y-4 flex-1">
            {summary && (
              <div className="bg-slate-50 border border-slate-200 rounded-md p-3.5 space-y-2">
                <div className="flex items-center justify-between text-xs font-semibold text-slate-900">
                  <span>Last Extraction Summary ({summary.sourceMode})</span>
                  <span className="font-mono text-[11px] text-slate-500">
                    {summary.extractedAt.replace('T', ' ').slice(0, 19)}
                  </span>
                </div>
                <div className="grid grid-cols-2 sm:grid-cols-4 gap-2 text-xs">
                  <div className="bg-white border border-slate-200 rounded p-2">
                    <div className="text-[11px] text-slate-500">Unposted Extracted</div>
                    <div className="font-mono font-bold text-slate-900">{summary.totalExtracted}</div>
                  </div>
                  <div className="bg-white border border-slate-200 rounded p-2">
                    <div className="text-[11px] text-slate-500">Added IE (BBL)</div>
                    <div className="font-mono font-bold text-blue-800">{summary.addedIE}</div>
                  </div>
                  <div className="bg-white border border-slate-200 rounded p-2">
                    <div className="text-[11px] text-slate-500">Added UK (BBL/1)</div>
                    <div className="font-mono font-bold text-blue-800">{summary.addedUK}</div>
                  </div>
                  <div className="bg-white border border-slate-200 rounded p-2">
                    <div className="text-[11px] text-slate-500">Added EFS</div>
                    <div className="font-mono font-bold text-blue-800">{summary.addedEFS}</div>
                  </div>
                </div>
                <div className="text-[11px] font-mono text-slate-600 pt-1 flex flex-wrap gap-x-4 gap-y-1">
                  <span>Already Existing: {summary.skippedExisting}</span>
                  <span>Unmatched Company: {summary.skippedCompany}</span>
                  <span>Ledger Not Purchase: {summary.skippedLedger}</span>
                  <span>Desc Not Eligible: {summary.skippedDescription}</span>
                  <span>Empty Name: {summary.skippedName}</span>
                  <span>Empty Ref: {summary.skippedEmptyReference}</span>
                </div>
              </div>
            )}

            <div className="space-y-2">
              <label className="block text-xs font-semibold text-slate-700">
                Optional: Paste SQL Query Export (CSV / Tab-Delimited from SSMS / JSON)
              </label>
              <textarea
                rows={5}
                value={csvImport}
                onChange={(e) => setCsvImport(e.target.value)}
                placeholder="Ledger,TransactionDescription,TheirReference,Queried,Name,AccountNumberSource,CreatedDate,Date,CompanyCode,OurReference"
                className="w-full p-2.5 text-xs font-mono border border-slate-300 rounded-md focus:outline-none focus:ring-2 focus:ring-blue-700"
              />
              <button
                type="button"
                disabled={extracting}
                onClick={() => void handleRunExtract(true)}
                className="px-3.5 py-2 text-xs font-semibold text-slate-800 bg-slate-100 hover:bg-slate-200 border border-slate-300 rounded-md inline-flex items-center gap-1.5"
              >
                <Upload className="w-3.5 h-3.5" />
                Import Pasted SQL Rows &amp; Dispatch 3 Views
              </button>
            </div>
          </div>
        </div>
      </div>

      {/* Local Azyra SQL Server Schema Browser & Excel Extractor */}
      <AzyraSchemaBrowser
        detailSQL={workbook.detailSQL}
        presets={workbook.sqlPresets || []}
        onPresetsUpdated={(next) => onPresetsUpdated?.(next)}
      />
    </div>
  );
};

interface UnpostedViewProps {
  workbook: WorkbookData;
  user?: UserAccount;
  externalSearch?: string;
  onExtracted: (payload: {
    summary: ExtractionSummary;
    unposted: UnpostedRecord[];
    identificationIE: IdentificationRecord[];
    identificationUK: IdentificationRecord[];
    identificationEFS: IdentificationRecord[];
  }) => void;
}

export const UnpostedView: React.FC<UnpostedViewProps> = ({ workbook, user, externalSearch = '', onExtracted }) => {
  const isAdmin = !user || user.role === 'admin';
  const canExcel = isAdmin || !user?.viewPermissions || user.viewPermissions.includes('export_excel');
  const canPdf = isAdmin || !user?.viewPermissions || user.viewPermissions.includes('export_pdf');
  const [search, setSearch] = useState('');
  const [companyFilter, setCompanyFilter] = useState('');
  const [running, setRunning] = useState(false);
  const [feedback, setFeedback] = useState('');

  const effectiveSearch = (externalSearch.trim() || search.trim()).toLowerCase();

  const filtered = useMemo(() => {
    return workbook.unposted.filter((r) => {
      if (companyFilter && r.CompanyCode !== companyFilter) return false;
      if (effectiveSearch) {
        return `${r.Ledger} ${r.TransactionDescription} ${r.TheirReference} ${r.Name} ${r.OurReference} ${r.CompanyCode}`
          .toLowerCase()
          .includes(effectiveSearch);
      }
      return true;
    });
  }, [workbook.unposted, effectiveSearch, companyFilter]);

  const handleRefreshSql = async () => {
    setRunning(true);
    setFeedback('');
    try {
      const res = await api.request<{
        summary: ExtractionSummary;
        unposted: UnpostedRecord[];
        identificationIE: IdentificationRecord[];
        identificationUK: IdentificationRecord[];
        identificationEFS: IdentificationRecord[];
      }>('/api/sql/extract', { method: 'POST', body: JSON.stringify({}) });
      onExtracted(res);
      setFeedback(
        `${res.summary.totalExtracted} unposted extracted · Added IE: ${res.summary.addedIE}, UK: ${res.summary.addedUK}, EFS: ${res.summary.addedEFS} · Skipped existing: ${res.summary.skippedExisting}`
      );
    } catch (err) {
      setFeedback(err instanceof Error ? err.message : 'SQL refresh failed.');
    } finally {
      setRunning(false);
    }
  };

  return (
    <div className="bg-white border border-slate-200 rounded-lg overflow-hidden">
      <div className="sticky top-0 z-20 bg-slate-900 text-white px-5 py-3.5 border-b border-slate-800 flex flex-wrap items-center justify-between gap-3">
        <div>
          <h2 className="text-sm font-semibold">Unposted Transactions (Sheet: Unposted · Table: Unposted)</h2>
          <p className="text-[11px] text-slate-400">
            All 10 SQL TransactionHeaders columns extracted without excluding non-matching records
          </p>
        </div>
        <div className="flex flex-wrap items-center gap-2">
          <button
            type="button"
            onClick={() => void handleRefreshSql()}
            disabled={running}
            className="px-3.5 py-1.5 text-xs font-semibold bg-blue-700 hover:bg-blue-600 rounded-md flex items-center gap-1.5 whitespace-nowrap"
          >
            <RefreshCw className={`w-3.5 h-3.5 ${running ? 'animate-spin' : ''}`} />
            {running ? 'Extracting...' : 'Refresh SQL'}
          </button>
          <button
            type="button"
            onClick={() =>
              exportTableToCsv(
                'Unposted.csv',
                ['Ledger', 'TransactionDescription', 'TheirReference', 'Queried', 'Name', 'AccountNumberSource', 'CreatedDate', 'Date', 'CompanyCode', 'OurReference'],
                filtered.map((r) => [
                  r.Ledger,
                  r.TransactionDescription,
                  r.TheirReference,
                  r.Queried,
                  r.Name,
                  r.AccountNumberSource,
                  r.CreatedDate,
                  r.Date,
                  r.CompanyCode,
                  r.OurReference,
                ])
              )
            }
            className="px-2.5 py-1.5 text-xs font-medium bg-slate-800 hover:bg-slate-700 border border-slate-700 rounded-md flex items-center gap-1 whitespace-nowrap"
          >
            <Download className="w-3.5 h-3.5" />
            CSV
          </button>
          {canExcel && (
            <button
              type="button"
              onClick={() =>
                exportTableToExcel(
                  'Unposted.xls',
                  'Unposted',
                  ['Ledger', 'TransactionDescription', 'TheirReference', 'Queried', 'Name', 'AccountNumberSource', 'CreatedDate', 'Date', 'CompanyCode', 'OurReference'],
                  filtered.map((r) => [
                    r.Ledger, r.TransactionDescription, r.TheirReference, r.Queried, r.Name,
                    r.AccountNumberSource, r.CreatedDate, r.Date, r.CompanyCode, r.OurReference,
                  ])
                )
              }
              className="px-2.5 py-1.5 text-xs font-semibold bg-emerald-800 hover:bg-emerald-700 text-white rounded-md flex items-center gap-1 whitespace-nowrap"
            >
              <FileSpreadsheet className="w-3.5 h-3.5" />
              Excel
            </button>
          )}
          {canPdf && (
            <button
              type="button"
              onClick={() =>
                exportTableToPdf(
                  'Unposted.pdf',
                  'SQL Server Unposted Transactions',
                  ['Ledger', 'Description', 'TheirRef', 'Queried', 'Name', 'Created', 'Date', 'Co.', 'OurRef'],
                  filtered.map((r) => [
                    r.Ledger, r.TransactionDescription, r.TheirReference, r.Queried, r.Name,
                    r.CreatedDate, r.Date, r.CompanyCode, r.OurReference,
                  ])
                )
              }
              className="px-2.5 py-1.5 text-xs font-semibold bg-blue-700 hover:bg-blue-600 text-white rounded-md flex items-center gap-1 whitespace-nowrap"
            >
              <Download className="w-3.5 h-3.5" />
              PDF
            </button>
          )}
        </div>
      </div>

      {feedback && (
        <div className="bg-blue-50 border-b border-blue-200 px-5 py-2 text-xs text-blue-900 font-medium">
          {feedback}
        </div>
      )}

      <div className="bg-slate-100 px-5 py-2.5 border-b border-slate-200 flex flex-wrap items-center gap-3">
        <div className="relative flex-1 min-w-[220px]">
          <Search className="w-3.5 h-3.5 text-slate-400 absolute left-2.5 top-1/2 -translate-y-1/2" />
          <input
            type="text"
            value={search}
            onChange={(e) => setSearch(e.target.value)}
            placeholder="Filter by OurReference, TheirReference, Supplier Name, Ledger..."
            className="w-full pl-8 pr-3 py-1.5 text-xs bg-white border border-slate-300 rounded-md focus:outline-none focus:ring-2 focus:ring-blue-700"
          />
        </div>
        <select
          value={companyFilter}
          onChange={(e) => setCompanyFilter(e.target.value)}
          className="px-3 py-1.5 text-xs bg-white border border-slate-300 rounded-md"
        >
          <option value="">All Company Codes</option>
          <option value="BBL">BBL</option>
          <option value="BBL/1">BBL/1</option>
          <option value="EFS">EFS</option>
        </select>
        <span className="text-xs font-mono text-slate-600">{filtered.length} rows</span>
      </div>

      <div className="max-h-[580px] overflow-y-auto report-scroll">
        <table className="w-full table-fixed text-left border-collapse text-[11px]">
          <thead className="sticky top-0 z-10 bg-slate-800 text-slate-100">
            <tr>
              <th className="py-2 px-2 font-semibold w-[9%]">Ledger</th>
              <th className="py-2 px-2 font-semibold w-[14%]">Description</th>
              <th className="py-2 px-2 font-semibold w-[11%]">TheirRef</th>
              <th className="py-2 px-2 font-semibold w-[6%]">Queried</th>
              <th className="py-2 px-2 font-semibold w-[16%]">Name</th>
              <th className="py-2 px-2 font-semibold w-[9%]">AccountSrc</th>
              <th className="py-2 px-2 font-semibold w-[9%]">CreatedDate</th>
              <th className="py-2 px-2 font-semibold w-[9%]">Date</th>
              <th className="py-2 px-2 font-semibold w-[7%]">Co.</th>
              <th className="py-2 px-2 font-semibold w-[10%]">OurRef</th>
            </tr>
          </thead>
          <tbody className="divide-y divide-slate-200">
            {filtered.length === 0 ? (
              <tr>
                <td colSpan={10} className="py-10 text-center text-slate-500">
                  No unposted rows extracted yet. Click &ldquo;Refresh SQL&rdquo; above to run ExtractUnpostedALL3.
                </td>
              </tr>
            ) : (
              filtered.map((r) => (
                <tr key={r.id} className="hover:bg-slate-50">
                  <td className="py-2 px-2 truncate text-slate-700" title={r.Ledger}>{r.Ledger}</td>
                  <td className="py-2 px-2 truncate text-slate-900" title={r.TransactionDescription}>{r.TransactionDescription}</td>
                  <td className="py-2 px-2 truncate font-mono text-slate-800" title={r.TheirReference}>{r.TheirReference}</td>
                  <td className="py-2 px-2 truncate text-slate-600">{r.Queried}</td>
                  <td className="py-2 px-2 truncate text-slate-900" title={r.Name}>{r.Name}</td>
                  <td className="py-2 px-2 truncate font-mono text-slate-600" title={r.AccountNumberSource}>{r.AccountNumberSource}</td>
                  <td className="py-2 px-2 truncate font-mono text-slate-600">{r.CreatedDate}</td>
                  <td className="py-2 px-2 truncate font-mono text-slate-600">{r.Date}</td>
                  <td className="py-2 px-2 truncate font-mono font-semibold text-blue-900">{r.CompanyCode}</td>
                  <td className="py-2 px-2 truncate font-mono font-semibold text-slate-900" title={r.OurReference}>{r.OurReference}</td>
                </tr>
              ))
            )}
          </tbody>
        </table>
      </div>
    </div>
  );
};

interface IdentificationViewProps {
  entity: 'ie' | 'uk' | 'efs';
  workbook: WorkbookData;
  user?: UserAccount;
  externalSearch?: string;
  onRowUpdated: (entity: 'ie' | 'uk' | 'efs', row: IdentificationRecord) => void;
}

export const IdentificationView: React.FC<IdentificationViewProps> = ({
  entity,
  workbook,
  user,
  externalSearch = '',
  onRowUpdated,
}) => {
  const isAdmin = !user || user.role === 'admin';
  const canExcel = isAdmin || !user?.viewPermissions || user.viewPermissions.includes('export_excel');
  const canPdf = isAdmin || !user?.viewPermissions || user.viewPermissions.includes('export_pdf');
  const [search, setSearch] = useState('');
  const [savingId, setSavingId] = useState<string | null>(null);

  const meta =
    entity === 'ie'
      ? { sheet: 'IdentificationIE', table: 'IFQueryIE', code: 'BBL', rows: workbook.identificationIE }
      : entity === 'uk'
        ? { sheet: 'IdentificationUK', table: 'IFQueryUK', code: 'BBL/1', rows: workbook.identificationUK }
        : { sheet: 'IdentificationEFS', table: 'IFQueryEFS', code: 'EFS', rows: workbook.identificationEFS };

  const effectiveSearch = (externalSearch.trim() || search.trim()).toLowerCase();

  const filtered = useMemo(() => {
    if (!effectiveSearch) return meta.rows;
    return meta.rows.filter((r) =>
      `${r.OurReference} ${r.TheirReference} ${r.Name} ${r.QueryN} ${r.JobNumber} ${r.Responsable} ${r.Statut}`
        .toLowerCase()
        .includes(effectiveSearch)
    );
  }, [meta.rows, effectiveSearch]);

  const updateField = async (rowId: string, field: keyof IdentificationRecord, value: string) => {
    setSavingId(rowId);
    try {
      const res = await api.request<{ row: IdentificationRecord }>(`/api/identification/${entity}/${rowId}`, {
        method: 'PATCH',
        body: JSON.stringify({ [field]: value }),
      });
      onRowUpdated(entity, res.row);
    } finally {
      setSavingId(null);
    }
  };

  return (
    <div className="bg-white border border-slate-200 rounded-lg overflow-hidden">
      <div className="sticky top-0 z-20 bg-slate-900 text-white px-5 py-3.5 border-b border-slate-800 flex flex-wrap items-center justify-between gap-3">
        <div>
          <h2 className="text-sm font-semibold">
            {meta.sheet} · Table: {meta.table} (CompanyCode = {meta.code})
          </h2>
          <p className="text-[11px] text-slate-400">
            First 6 SQL columns are locked; columns 7–14 are open for processing and query linking
          </p>
        </div>
        <div className="flex flex-wrap items-center gap-2">
          <button
            type="button"
            onClick={() =>
              exportTableToCsv(
                `${meta.table}.csv`,
                ['OurReference', 'TheirReference', 'Date', 'CreatedDate', 'CompanyCode', 'Name', 'Query N', 'Responsable', 'Job Number', 'Type Query', 'Statut', 'push1', 'push2', 'push3'],
                filtered.map((r) => [
                  r.OurReference, r.TheirReference, r.Date, r.CreatedDate, r.CompanyCode, r.Name,
                  r.QueryN, r.Responsable, r.JobNumber, r.TypeQuery, r.Statut, r.push1, r.push2, r.push3,
                ])
              )
            }
            className="px-2.5 py-1.5 text-xs font-medium bg-slate-800 hover:bg-slate-700 border border-slate-700 rounded-md flex items-center gap-1"
          >
            <Download className="w-3.5 h-3.5" />
            CSV
          </button>
          {canExcel && (
            <button
              type="button"
              onClick={() =>
                exportTableToExcel(
                  `${meta.table}.xls`,
                  meta.table,
                  ['OurReference', 'TheirReference', 'Date', 'CreatedDate', 'CompanyCode', 'Name', 'Query N', 'Responsable', 'Job Number', 'Type Query', 'Statut', 'push1', 'push2', 'push3'],
                  filtered.map((r) => [
                    r.OurReference, r.TheirReference, r.Date, r.CreatedDate, r.CompanyCode, r.Name,
                    r.QueryN, r.Responsable, r.JobNumber, r.TypeQuery, r.Statut, r.push1, r.push2, r.push3,
                  ])
                )
              }
              className="px-2.5 py-1.5 text-xs font-semibold bg-emerald-800 hover:bg-emerald-700 text-white rounded-md flex items-center gap-1"
            >
              <FileSpreadsheet className="w-3.5 h-3.5" />
              Excel
            </button>
          )}
          {canPdf && (
            <button
              type="button"
              onClick={() =>
                exportTableToPdf(
                  `${meta.table}.pdf`,
                  `${meta.sheet} (${meta.table})`,
                  ['OurRef', 'TheirRef', 'Date', 'Co.', 'Supplier', 'Query N', 'Resp.', 'Job N', 'Type Query', 'Statut', 'push1'],
                  filtered.map((r) => [
                    r.OurReference, r.TheirReference, r.Date, r.CompanyCode, r.Name,
                    r.QueryN, r.Responsable, r.JobNumber, r.TypeQuery, r.Statut, r.push1,
                  ])
                )
              }
              className="px-2.5 py-1.5 text-xs font-semibold bg-blue-700 hover:bg-blue-600 text-white rounded-md flex items-center gap-1"
            >
              <Download className="w-3.5 h-3.5" />
              PDF
            </button>
          )}
        </div>
      </div>

      <div className="bg-slate-100 px-5 py-2.5 border-b border-slate-200 flex items-center justify-between gap-3">
        <div className="relative flex-1 max-w-md">
          <Search className="w-3.5 h-3.5 text-slate-400 absolute left-2.5 top-1/2 -translate-y-1/2" />
          <input
            type="text"
            value={search}
            onChange={(e) => setSearch(e.target.value)}
            placeholder="Filter by OurReference, Supplier Name, Query N°, Job Number..."
            className="w-full pl-8 pr-3 py-1.5 text-xs bg-white border border-slate-300 rounded-md"
          />
        </div>
        <span className="text-xs font-mono text-slate-600">{filtered.length} records</span>
      </div>

      <div className="max-h-[580px] overflow-y-auto report-scroll">
        <table className="w-full table-fixed text-left border-collapse text-[11px]">
          <thead className="sticky top-0 z-10 bg-slate-800 text-slate-100">
            <tr>
              <th className="py-2 px-1.5 font-semibold w-[7%]"><span className="inline-flex items-center gap-0.5 truncate"><Lock className="w-2.5 h-2.5 text-slate-400 shrink-0" />OurRef</span></th>
              <th className="py-2 px-1.5 font-semibold w-[7%]">TheirRef</th>
              <th className="py-2 px-1.5 font-semibold w-[6%]">Date</th>
              <th className="py-2 px-1.5 font-semibold w-[6%]">Created</th>
              <th className="py-2 px-1.5 font-semibold w-[4%]">Co.</th>
              <th className="py-2 px-1.5 font-semibold w-[11%]">Supplier</th>
              <th className="py-2 px-1.5 font-semibold w-[8%] bg-blue-950">Query N</th>
              <th className="py-2 px-1.5 font-semibold w-[9%] bg-blue-950">Responsable</th>
              <th className="py-2 px-1.5 font-semibold w-[7%] bg-blue-950">Job N°</th>
              <th className="py-2 px-1.5 font-semibold w-[10%] bg-blue-950">Type Query</th>
              <th className="py-2 px-1.5 font-semibold w-[10%] bg-blue-950">Statut</th>
              <th className="py-2 px-1.5 font-semibold w-[5%] bg-blue-950">push1</th>
              <th className="py-2 px-1.5 font-semibold w-[5%] bg-blue-950">push2</th>
              <th className="py-2 px-1.5 font-semibold w-[5%] bg-blue-950">push3</th>
            </tr>
          </thead>
          <tbody className="divide-y divide-slate-200">
            {filtered.length === 0 ? (
              <tr>
                <td colSpan={14} className="py-10 text-center text-slate-500">
                  No records in {meta.table}. Run ExtractUnpostedALL3 from Unposted or DetailSQL.
                </td>
              </tr>
            ) : (
              filtered.map((r) => (
                <tr key={r.id} className={`hover:bg-slate-50 ${savingId === r.id ? 'opacity-70' : ''}`}>
                  <td className="py-1.5 px-1.5 font-mono font-semibold text-slate-900 bg-slate-50 truncate" title={r.OurReference}>{r.OurReference}</td>
                  <td className="py-1.5 px-1.5 font-mono text-slate-700 bg-slate-50 truncate" title={r.TheirReference}>{r.TheirReference}</td>
                  <td className="py-1.5 px-1.5 font-mono text-slate-600 bg-slate-50 truncate">{r.Date}</td>
                  <td className="py-1.5 px-1.5 font-mono text-slate-600 bg-slate-50 truncate">{r.CreatedDate}</td>
                  <td className="py-1.5 px-1.5 font-mono font-semibold text-blue-900 bg-slate-50 truncate">{r.CompanyCode}</td>
                  <td className="py-1.5 px-1.5 text-slate-900 bg-slate-50 truncate" title={r.Name}>{r.Name}</td>

                  <td className="py-1 px-1">
                    <input
                      type="text"
                      defaultValue={r.QueryN}
                      onBlur={(e) => {
                        if (e.target.value !== r.QueryN) void updateField(r.id, 'QueryN', e.target.value);
                      }}
                      className="w-full px-1.5 py-1 font-mono border border-slate-300 rounded bg-white text-[11px]"
                    />
                  </td>
                  <td className="py-1 px-1">
                    <select
                      value={r.Responsable}
                      onChange={(e) => void updateField(r.id, 'Responsable', e.target.value)}
                      className="w-full px-1 py-1 border border-slate-300 rounded bg-white text-[11px]"
                    >
                      <option value="">—</option>
                      {workbook.responsible.map((resp) => (
                        <option key={resp.id} value={resp.responsible}>{resp.responsible}</option>
                      ))}
                    </select>
                  </td>
                  <td className="py-1 px-1">
                    <input
                      type="text"
                      defaultValue={r.JobNumber}
                      onBlur={(e) => {
                        if (e.target.value !== r.JobNumber) void updateField(r.id, 'JobNumber', e.target.value);
                      }}
                      className="w-full px-1.5 py-1 font-mono border border-slate-300 rounded bg-white text-[11px]"
                    />
                  </td>
                  <td className="py-1 px-1">
                    <select
                      value={r.TypeQuery}
                      onChange={(e) => void updateField(r.id, 'TypeQuery', e.target.value)}
                      className="w-full px-1 py-1 border border-slate-300 rounded bg-white text-[11px]"
                    >
                      <option value="">—</option>
                      {workbook.queryTypes.map((qt) => (
                        <option key={qt.id} value={qt.typeQuery}>{qt.typeQuery}</option>
                      ))}
                    </select>
                  </td>
                  <td className="py-1 px-1">
                    <select
                      value={r.Statut}
                      onChange={(e) => void updateField(r.id, 'Statut', e.target.value)}
                      className="w-full px-1 py-1 border border-slate-300 rounded bg-white font-semibold text-[11px]"
                    >
                      <option value="">—</option>
                      {workbook.statuses.map((st) => (
                        <option key={st.id} value={st.typeStatut}>{st.typeStatut}</option>
                      ))}
                    </select>
                  </td>
                  {(['push1', 'push2', 'push3'] as const).map((pf) => (
                    <td key={pf} className="py-1 px-1">
                      <input
                        type="text"
                        defaultValue={r[pf]}
                        onBlur={(e) => {
                          if (e.target.value !== r[pf]) void updateField(r.id, pf, e.target.value);
                        }}
                        className="w-full px-1 py-1 border border-slate-300 rounded bg-white text-[11px]"
                      />
                    </td>
                  ))}
                </tr>
              ))
            )}
          </tbody>
        </table>
      </div>
    </div>
  );
};
