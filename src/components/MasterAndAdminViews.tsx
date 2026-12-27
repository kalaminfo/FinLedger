import React, { useState } from 'react';
import {
  AlertCircle,
  CheckCircle2,
  Clock,
  Code2,
  Copy,
  Database,
  Download,
  Edit3,
  FileCheck2,
  FileSpreadsheet,
  FolderSync,
  Image as ImageIcon,
  ListChecks,
  Plus,
  Save,
  Shield,
  Trash2,
  Upload,
  UserPlus,
  X,
} from 'lucide-react';
import {
  ALL_SCREENS,
  ALL_VIEW_PERMISSIONS,
  type AppBehaviorSettings,
  type BrandConfig,
  type FieldDataType,
  type FieldSchemaRule,
  type ScenarioCellKey,
  type ScenarioCellMode,
  type ScenarioMatrixRule,
  type ScreenKey,
  type SlaSettings,
  type UserAccount,
  type UserRole,
  type ViewPermissionKey,
  type WorkbookData,
} from '../types';
import { api } from '../utils/api';
import { ImportDataJournalControl } from './ImportDataJournalControl';
import {
  exportTableToCsv,
  saveWorkbookToLocalFolder,
  supportsFileSystemAccess,
  type LocalFolderHandle,
} from '../utils/localFolderSync';
import {
  ALL_REQUIRED_CELLS,
  ALL_SHEET_MODULES,
  createDefaultScenarioMatrix,
  FIELD_LIMIT_PRESETS,
  MODULE_FIELDS_MAP,
  SCENARIO_CELL_META,
  VISIBLE_TO_GROUPS,
} from '../utils/scenarioMatrix';
import { exportTableToExcel, exportTableToPdf, parseUploadedTableFile } from '../utils/tableExports';
import { VBA_MODULES } from '../utils/vbaModules';

type MasterTableKey =
  | 'suppliers'
  | 'companies'
  | 'responsible'
  | 'teams'
  | 'chargeTypes'
  | 'queryTypes'
  | 'statuses';

interface MasterTableMeta {
  key: MasterTableKey;
  sheet: string;
  table: string;
  description: string;
  columns: { field: string; label: string; width: string }[];
}

const MASTER_META: Record<MasterTableKey, MasterTableMeta> = {
  suppliers: {
    key: 'suppliers',
    sheet: 'SUPPLIERS',
    table: 'tblSuppliers',
    description: 'Cascading supplier directory linked to Company and Code Azyra.',
    columns: [
      { field: 'company', label: 'Company', width: '16%' },
      { field: 'supplierName', label: 'Supplier name', width: '34%' },
      { field: 'email', label: 'Email', width: '30%' },
      { field: 'codeAzyra', label: 'Code Azyra', width: '14%' },
    ],
  },
  companies: {
    key: 'companies',
    sheet: 'COMPANIES',
    table: 'tblCompanies',
    description: 'Legal operating entities mapped to SQL CompanyCode and Azyra codes.',
    columns: [
      { field: 'company', label: 'Company', width: '50%' },
      { field: 'codeAzyra', label: 'Code Azyra', width: '44%' },
    ],
  },
  responsible: {
    key: 'responsible',
    sheet: 'Responsible',
    table: 'tblResponsible',
    description: 'Accounts Payable handlers filtered dynamically by Team in New Query and Identification.',
    columns: [
      { field: 'team', label: 'Team', width: '24%' },
      { field: 'responsible', label: 'Responsible', width: '32%' },
      { field: 'email', label: 'Email', width: '38%' },
    ],
  },
  teams: {
    key: 'teams',
    sheet: 'TEAMS',
    table: 'tblTeams',
    description: 'Departmental AP and Operations teams mapped to Companies.',
    columns: [
      { field: 'company', label: 'Company', width: '48%' },
      { field: 'codeAzyra', label: 'Code Azyra', width: '46%' },
    ],
  },
  chargeTypes: {
    key: 'chargeTypes',
    sheet: 'CHARGETYPES',
    table: 'tblChargeTypes',
    description: 'Standard freight/duty/customs charge categories and discrepancy classifications.',
    columns: [
      { field: 'typeCharge', label: 'TypeCharge', width: '44%' },
      { field: 'typeDisperancy', label: 'TypeDisperancy', width: '50%' },
    ],
  },
  queryTypes: {
    key: 'queryTypes',
    sheet: 'QUERYTYPES',
    table: 'tblQueryTypes',
    description: 'Dispute concern types (Amount discrepancy, Missing PO, Duplicate invoice, etc.).',
    columns: [
      { field: 'concern', label: 'Concern', width: '40%' },
      { field: 'typeQuery', label: 'TypeQuery', width: '54%' },
    ],
  },
  statuses: {
    key: 'statuses',
    sheet: 'STATUTS',
    table: 'tblStatuts',
    description: 'Workflow status values and mandatory Exigible controls (Comment 25+ chars, Ref AZ on Drafted).',
    columns: [{ field: 'typeStatut', label: 'TypeStatut', width: '34%' }],
  },
};

type MasterRowRecord = Record<string, unknown>;

interface MasterDataViewProps {
  tableKey: MasterTableKey;
  workbook: WorkbookData;
  user?: UserAccount;
  onRowsUpdated: (tableKey: MasterTableKey, rows: Record<string, string>[]) => void;
  onWorkbookReplaced?: (wb: WorkbookData) => void;
}

export const MasterDataView: React.FC<MasterDataViewProps> = ({
  tableKey,
  workbook,
  user,
  onRowsUpdated,
  onWorkbookReplaced,
}) => {
  const meta = MASTER_META[tableKey];
  const initialRows = (workbook[tableKey] as unknown as MasterRowRecord[]) || [];
  const [rows, setRows] = useState<MasterRowRecord[]>(initialRows);
  const [saving, setSaving] = useState(false);
  const [importing, setImporting] = useState(false);
  const [msg, setMsg] = useState('');
  const [err, setErr] = useState('');

  const isAdmin = !user || user.role === 'admin';
  const canExcel = isAdmin || !user?.viewPermissions || user.viewPermissions.includes('export_excel');
  const canPdf = isAdmin || !user?.viewPermissions || user.viewPermissions.includes('export_pdf');

  React.useEffect(() => {
    setRows((workbook[tableKey] as unknown as MasterRowRecord[]) || []);
    setMsg('');
    setErr('');
  }, [tableKey, workbook]);

  const concernSuggestions = React.useMemo(() => {
    const seen = new Set<string>(['Invoice', 'Pricing', 'Operations', 'Accounting', 'Compliance', 'Commercial']);
    workbook.queryTypes.forEach((qt) => {
      if (qt.concern?.trim()) seen.add(qt.concern.trim());
    });
    return Array.from(seen);
  }, [workbook.queryTypes]);

  const handleAddRow = () => {
    const empty: MasterRowRecord = { id: `${tableKey}-${Date.now()}` };
    meta.columns.forEach((c) => {
      if (tableKey === 'suppliers' && c.field === 'company') {
        empty[c.field] = workbook.companies[0]?.company || '';
      } else if (tableKey === 'teams' && c.field === 'company') {
        empty[c.field] = workbook.companies[0]?.company || '';
      } else if (tableKey === 'responsible' && c.field === 'team') {
        empty[c.field] = workbook.teams[0]?.codeAzyra || '';
      } else {
        empty[c.field] = '';
      }
    });
    if (tableKey === 'statuses') {
      empty.requireComment = true;
      empty.minCommentChars = 25;
      empty.requireRefAz = false;
      empty.exigibleFields = ['Comment >= 25 chars'];
    }
    setRows((prev) => [...prev, empty]);
  };

  const handleCellChange = (idx: number, field: string, value: unknown) => {
    setRows((prev) =>
      prev.map((r, i) => {
        if (i !== idx) return r;
        const next: MasterRowRecord = { ...r, [field]: value };
        if (tableKey === 'statuses') {
          const reqComment = next.requireComment !== false;
          const minChars = Number(next.minCommentChars) || 25;
          const isDrafted = String(next.typeStatut || '').trim().toLowerCase() === 'drafted';
          const reqRef = Boolean(next.requireRefAz) || isDrafted;
          if (field === 'typeStatut' && isDrafted) {
            next.requireRefAz = true;
          }
          next.exigibleFields = [
            ...(reqComment ? [`Comment >= ${minChars} chars`] : []),
            ...(reqRef ? ['Ref AZ'] : []),
          ];
        }
        return next;
      })
    );
  };

  const handleDelete = (idx: number) => {
    setRows((prev) => prev.filter((_, i) => i !== idx));
  };

  const handleSave = async () => {
    setSaving(true);
    setMsg('');
    setErr('');
    try {
      const res = await api.request<{ rows: Record<string, string>[] }>(`/api/master/${tableKey}`, {
        method: 'PUT',
        body: JSON.stringify({ rows }),
      });
      onRowsUpdated(tableKey, res.rows);
      setMsg(`${meta.table} updated successfully (${res.rows.length} rows).`);
    } catch (e) {
      setErr(e instanceof Error ? e.message : 'Failed to save master table.');
    } finally {
      setSaving(false);
    }
  };

  const handleImportTable = async (file: File | undefined) => {
    if (!file || !isAdmin) return;
    setImporting(true);
    setMsg('');
    setErr('');
    try {
      const parsed = await parseUploadedTableFile(file);
      if (parsed.rows.length === 0) {
        setErr('Uploaded file contains no data rows to import.');
        return;
      }
      const res = await api.request<{
        ok: boolean;
        importedCount: number;
        ignoredCount?: number;
        rejectedCount?: number;
        skippedReasons?: string[];
        workbook: WorkbookData;
      }>(
        `/api/admin/import/${tableKey}`,
        {
          method: 'POST',
          body: JSON.stringify({ rows: parsed.rows }),
        }
      );
      onWorkbookReplaced?.(res.workbook);
      const ign = res.ignoredCount || 0;
      const rej = res.rejectedCount || 0;
      const sample = (res.skippedReasons || []).slice(0, 2).join(' · ');
      setMsg(
        `Import ${meta.table}: ${res.importedCount} added, ${ign} duplicate(s) ignored, ${rej} rejected.${sample ? ` (${sample})` : ''}`
      );
    } catch (e) {
      setErr(e instanceof Error ? e.message : `Failed to import ${meta.table}.`);
    } finally {
      setImporting(false);
    }
  };

  const exportHeaders =
    tableKey === 'statuses'
      ? ['TypeStatut', 'Require Comment', 'Min Chars', 'Require Ref AZ', 'Exigible Rules']
      : meta.columns.map((c) => c.label);

  const exportRows =
    tableKey === 'statuses'
      ? rows.map((r) => {
          const reqC = r.requireComment !== false;
          const minC = Number(r.minCommentChars) || 25;
          const reqAz = Boolean(r.requireRefAz) || String(r.typeStatut || '').trim().toLowerCase() === 'drafted';
          const summary = [
            ...(reqC ? [`Comment >= ${minC} chars`] : []),
            ...(reqAz ? ['Ref AZ'] : []),
          ].join(' + ') || 'None';
          return [String(r.typeStatut || ''), reqC ? 'YES' : 'NO', minC, reqAz ? 'YES' : 'NO', summary];
        })
      : rows.map((r) => meta.columns.map((c) => String(r[c.field] ?? '')));

  return (
    <div className="bg-white border border-slate-200 rounded-lg overflow-hidden">
      <div className="sticky top-0 z-20 bg-slate-900 text-white px-5 py-3.5 border-b border-slate-800 flex flex-wrap items-center justify-between gap-3">
        <div>
          <h2 className="text-sm font-semibold">
            Master Data · Sheet: {meta.sheet} · Table: {meta.table} ({rows.length} rows)
          </h2>
          <p className="text-[11px] text-slate-400">{meta.description}</p>
        </div>
        <div className="flex flex-wrap items-center gap-2">
          <button
            type="button"
            onClick={handleAddRow}
            className="px-3 py-1.5 text-xs font-medium bg-slate-800 hover:bg-slate-700 border border-slate-700 rounded-md flex items-center gap-1.5"
          >
            <Plus className="w-3.5 h-3.5" />
            Add Row
          </button>
          <button
            type="button"
            onClick={() => exportTableToCsv(`${meta.table}.csv`, exportHeaders, exportRows)}
            className="px-2.5 py-1.5 text-xs font-medium bg-slate-800 hover:bg-slate-700 border border-slate-700 rounded-md flex items-center gap-1"
          >
            <Download className="w-3.5 h-3.5" />
            CSV
          </button>
          {canExcel && (
            <button
              type="button"
              onClick={() => exportTableToExcel(`${meta.table}.xls`, meta.table, exportHeaders, exportRows)}
              className="px-2.5 py-1.5 text-xs font-semibold bg-emerald-800 hover:bg-emerald-700 text-white rounded-md flex items-center gap-1"
            >
              <FileSpreadsheet className="w-3.5 h-3.5" />
              Excel
            </button>
          )}
          {canPdf && (
            <button
              type="button"
              onClick={() => exportTableToPdf(`${meta.table}.pdf`, `${meta.sheet} · ${meta.table}`, exportHeaders, exportRows)}
              className="px-2.5 py-1.5 text-xs font-semibold bg-blue-700 hover:bg-blue-600 text-white rounded-md flex items-center gap-1"
            >
              <Download className="w-3.5 h-3.5" />
              PDF
            </button>
          )}
          {isAdmin && (
            <label className="px-2.5 py-1.5 text-xs font-semibold bg-amber-700 hover:bg-amber-600 text-white rounded-md flex items-center gap-1 cursor-pointer">
              <Upload className="w-3.5 h-3.5" />
              {importing ? 'Importing...' : 'Import'}
              <input
                type="file"
                accept=".csv,.xls,.json"
                className="hidden"
                onChange={(e) => {
                  const f = e.target.files?.[0];
                  void handleImportTable(f);
                  e.target.value = '';
                }}
              />
            </label>
          )}
          <button
            type="button"
            disabled={saving}
            onClick={() => void handleSave()}
            className="px-4 py-1.5 text-xs font-semibold bg-blue-700 hover:bg-blue-600 rounded-md flex items-center gap-1.5"
          >
            <Save className="w-3.5 h-3.5" />
            {saving ? 'Saving...' : 'Save Table'}
          </button>
        </div>
      </div>

      {msg && (
        <div className="bg-emerald-50 border-b border-emerald-200 px-5 py-2 text-xs text-emerald-800 flex items-center gap-2">
          <CheckCircle2 className="w-4 h-4" />
          <span>{msg}</span>
        </div>
      )}
      {err && (
        <div className="bg-red-50 border-b border-red-200 px-5 py-2 text-xs text-red-700 flex items-center gap-2">
          <AlertCircle className="w-4 h-4" />
          <span>{err}</span>
        </div>
      )}

      {tableKey === 'queryTypes' && (
        <datalist id="qt-concerns-list">
          {concernSuggestions.map((c) => (
            <option key={c} value={c} />
          ))}
        </datalist>
      )}

      <div className="max-h-[580px] overflow-y-auto report-scroll">
        <table className="w-full table-fixed text-left border-collapse text-xs">
          <thead className="sticky top-0 z-10 bg-slate-800 text-slate-100">
            <tr>
              <th className="py-2.5 px-3 font-semibold w-[6%]">#</th>
              {meta.columns.map((c) => (
                <th key={c.field} className="py-2.5 px-3 font-semibold" style={{ width: c.width }}>
                  {c.label}
                </th>
              ))}
              {tableKey === 'statuses' && (
                <>
                  <th className="py-2.5 px-3 font-semibold w-[14%] text-center">Req. Comment</th>
                  <th className="py-2.5 px-3 font-semibold w-[10%] text-center">Min Chars</th>
                  <th className="py-2.5 px-3 font-semibold w-[13%] text-center">Req. Ref AZ</th>
                  <th className="py-2.5 px-3 font-semibold w-[23%]">Exigible Summary</th>
                </>
              )}
              <th className="py-2.5 px-3 font-semibold w-[6%] text-center">Del</th>
            </tr>
          </thead>
          <tbody className="divide-y divide-slate-200">
            {rows.map((r, idx) => {
              const reqComment = r.requireComment !== false;
              const minChars = Number(r.minCommentChars) || 25;
              const isDraftedStatus = String(r.typeStatut || '').trim().toLowerCase() === 'drafted';
              const reqRefAz = Boolean(r.requireRefAz) || isDraftedStatus;
              const exigibleBadges = [
                ...(reqComment ? [`Comment >= ${minChars} chars`] : []),
                ...(reqRefAz ? ['Ref AZ'] : []),
              ];
              return (
                <tr key={String(r.id || idx)} className="hover:bg-slate-50">
                  <td className="py-2 px-3 font-mono text-slate-500">{idx + 1}</td>
                  {meta.columns.map((c) => {
                    const val = String(r[c.field] ?? '');
                    if ((tableKey === 'suppliers' || tableKey === 'teams') && c.field === 'company') {
                      const hasOption = workbook.companies.some((cmp) => cmp.company === val);
                      return (
                        <td key={c.field} className="py-1.5 px-2">
                          <select
                            value={val}
                            onChange={(e) => handleCellChange(idx, c.field, e.target.value)}
                            className="w-full px-2.5 py-1.5 border border-slate-300 rounded bg-white font-semibold focus:outline-none focus:ring-2 focus:ring-blue-700"
                          >
                            <option value="">Select Company...</option>
                            {workbook.companies.map((cmp) => (
                              <option key={cmp.id} value={cmp.company}>
                                {cmp.company} ({cmp.codeAzyra})
                              </option>
                            ))}
                            {val && !hasOption && <option value={val}>{val}</option>}
                          </select>
                        </td>
                      );
                    }
                    if (tableKey === 'responsible' && c.field === 'team') {
                      const hasTeam = workbook.teams.some((t) => t.codeAzyra === val);
                      return (
                        <td key={c.field} className="py-1.5 px-2">
                          <select
                            value={val}
                            onChange={(e) => handleCellChange(idx, c.field, e.target.value)}
                            className="w-full px-2.5 py-1.5 border border-slate-300 rounded bg-white font-semibold focus:outline-none focus:ring-2 focus:ring-blue-700"
                          >
                            <option value="">Select Team...</option>
                            {workbook.teams.map((t) => (
                              <option key={t.id} value={t.codeAzyra}>
                                {t.codeAzyra} ({t.company})
                              </option>
                            ))}
                            {val && !hasTeam && <option value={val}>{val}</option>}
                          </select>
                        </td>
                      );
                    }
                    if (tableKey === 'queryTypes' && c.field === 'concern') {
                      return (
                        <td key={c.field} className="py-1.5 px-2">
                          <input
                            type="text"
                            list="qt-concerns-list"
                            value={val}
                            placeholder="Invoice, Pricing..."
                            onChange={(e) => handleCellChange(idx, c.field, e.target.value)}
                            className="w-full px-2.5 py-1.5 border border-slate-300 rounded bg-white focus:outline-none focus:ring-2 focus:ring-blue-700"
                          />
                        </td>
                      );
                    }
                    return (
                      <td key={c.field} className="py-1.5 px-2">
                        <input
                          type="text"
                          value={val}
                          onChange={(e) => handleCellChange(idx, c.field, e.target.value)}
                          className="w-full px-2.5 py-1.5 border border-slate-300 rounded bg-white focus:outline-none focus:ring-2 focus:ring-blue-700"
                        />
                      </td>
                    );
                  })}
                  {tableKey === 'statuses' && (
                    <>
                      <td className="py-1.5 px-2 text-center">
                        <input
                          type="checkbox"
                          checked={reqComment}
                          onChange={(e) => handleCellChange(idx, 'requireComment', e.target.checked)}
                          className="w-4 h-4 accent-blue-800 cursor-pointer"
                        />
                      </td>
                      <td className="py-1.5 px-2 text-center">
                        <input
                          type="number"
                          min={0}
                          max={500}
                          value={minChars}
                          disabled={!reqComment}
                          onChange={(e) => handleCellChange(idx, 'minCommentChars', Number(e.target.value))}
                          className="w-16 px-2 py-1 text-center font-mono border border-slate-300 rounded bg-white disabled:bg-slate-100"
                        />
                      </td>
                      <td className="py-1.5 px-2 text-center">
                        <input
                          type="checkbox"
                          checked={reqRefAz}
                          onChange={(e) => handleCellChange(idx, 'requireRefAz', e.target.checked)}
                          className="w-4 h-4 accent-blue-800 cursor-pointer"
                        />
                      </td>
                      <td className="py-1.5 px-2">
                        <div className="flex flex-wrap gap-1">
                          {exigibleBadges.length === 0 ? (
                            <span className="px-1.5 py-0.5 text-[10px] rounded bg-slate-100 text-slate-600">Optional</span>
                          ) : (
                            exigibleBadges.map((b) => (
                              <span
                                key={b}
                                className="px-1.5 py-0.5 text-[10px] font-semibold rounded bg-amber-100 text-amber-900 border border-amber-300"
                              >
                                {b}
                              </span>
                            ))
                          )}
                        </div>
                      </td>
                    </>
                  )}
                  <td className="py-1.5 px-2 text-center">
                    <button
                      type="button"
                      onClick={() => handleDelete(idx)}
                      className="p-1.5 text-slate-400 hover:text-red-700 rounded"
                      aria-label="Delete row"
                    >
                      <Trash2 className="w-3.5 h-3.5" />
                    </button>
                  </td>
                </tr>
              );
            })}
          </tbody>
        </table>
      </div>
    </div>
  );
};

const MAX_AUTHORIZED_USERS = 5;

interface AdminCenterViewProps {
  workbook: WorkbookData;
  currentUser: UserAccount;
  localFolder: LocalFolderHandle | null;
  activeHtmlHandle: FileSystemFileHandle | null;
  onBindLocalFolder: () => Promise<void>;
  onBindActiveHtml: () => Promise<void>;
  onSaveDirectHtml: () => Promise<void>;
  onSlaUpdated: (sla: SlaSettings) => void;
  onBrandUpdated: (brand: BrandConfig) => void;
  onFieldSchemasUpdated: (schemas: FieldSchemaRule[]) => void;
  onScenarioMatrixUpdated?: (rules: ScenarioMatrixRule[]) => void;
  onOpenSnapshotVault?: () => void;
  onBehaviorUpdated?: (behavior: AppBehaviorSettings) => void;
  onUsersChanged?: () => void;
  onWorkbookReplaced: (wb: WorkbookData) => void;
}

export const AdminCenterView: React.FC<AdminCenterViewProps> = ({
  workbook,
  currentUser,
  localFolder,
  activeHtmlHandle,
  onBindLocalFolder,
  onBindActiveHtml,
  onSaveDirectHtml,
  onSlaUpdated,
  onBrandUpdated,
  onFieldSchemasUpdated,
  onScenarioMatrixUpdated,
  onOpenSnapshotVault,
  onBehaviorUpdated,
  onUsersChanged,
  onWorkbookReplaced,
}) => {
  const [tab, setTab] = useState<'users' | 'matrix' | 'brand' | 'sla' | 'database' | 'bundle' | 'vba'>('users');
  const [users, setUsers] = useState<UserAccount[]>([]);
  const [loadingUsers, setLoadingUsers] = useState(false);
  const [userErr, setUserErr] = useState('');
  const [userMsg, setUserMsg] = useState('');

  // New user form
  const [newUsername, setNewUsername] = useState('');
  const [newDisplayName, setNewDisplayName] = useState('');
  const [newEmail, setNewEmail] = useState('');
  const [newPassword, setNewPassword] = useState('');
  const [newRole, setNewRole] = useState<UserRole>('operator');
  const [newPermissions, setNewPermissions] = useState<ScreenKey[]>([
    'dashboard',
    'draft',
    'new_query',
    'query_followup',
    'query_search',
  ]);
  const [newViewPermissions, setNewViewPermissions] = useState<ViewPermissionKey[]>(
    ALL_VIEW_PERMISSIONS.map((v) => v.key)
  );

  // Edit user modal/panel state
  const [editingUser, setEditingUser] = useState<{
    id: string;
    username: string;
    displayName: string;
    email: string;
    role: UserRole;
    active: boolean;
    password: string;
    permissions: ScreenKey[];
    viewPermissions: ViewPermissionKey[];
  } | null>(null);
  const [savingUserEdit, setSavingUserEdit] = useState(false);

  // Field Schema Data Dictionary & Scenario Matrix state
  const [schemas, setSchemas] = useState<FieldSchemaRule[]>(workbook.fieldSchemas || []);
  const [savingSchemas, setSavingSchemas] = useState(false);
  const [matrixRules, setMatrixRules] = useState<ScenarioMatrixRule[]>(
    workbook.scenarioMatrix && workbook.scenarioMatrix.length > 0
      ? workbook.scenarioMatrix
      : createDefaultScenarioMatrix()
  );
  const [savingMatrix, setSavingMatrix] = useState(false);
  const [matrixSearch, setMatrixSearch] = useState('');
  const [matrixScopeFilter, setMatrixScopeFilter] = useState<'ALL' | 'Query' | 'Request' | 'Draft' | 'Both'>('ALL');
  const [matrixPage, setMatrixPage] = useState(1);
  const MATRIX_PAGE_SIZE = 50;

  // Complete Admin "Visible To" menu (groups + every real Admin user account)
  const visibleToOptions = React.useMemo(() => {
    const userEntries = users.map((u) => `@${u.username} (${u.displayName})`);
    return [...VISIBLE_TO_GROUPS, ...userEntries];
  }, [users]);

  // Brand & Transport Images state
  const [groupName, setGroupName] = useState(workbook.brandConfig?.groupName || 'FinLedger Corporate Group');
  const [companyName, setCompanyName] = useState(workbook.brandConfig?.companyName || '');
  const [tagline, setTagline] = useState(workbook.brandConfig?.tagline || '');
  const [savingBrand, setSavingBrand] = useState(false);
  const [uploadingSlot, setUploadingSlot] = useState<string | null>(null);

  // SLA settings state
  const [qWarn, setQWarn] = useState(workbook.slaSettings.queryWarningDays);
  const [qCrit, setQCrit] = useState(workbook.slaSettings.queryCriticalDays);
  const [dWarn, setDWarn] = useState(workbook.slaSettings.draftWarningDays);
  const [dCrit, setDCrit] = useState(workbook.slaSettings.draftCriticalDays);
  const [savingSla, setSavingSla] = useState(false);
  const [seeding, setSeeding] = useState(false);

  // App Behavior & MDB Database Import/Export state
  const [newItemPosition, setNewItemPosition] = useState<'start' | 'end'>(
    workbook.behaviorSettings?.newItemPosition || 'start'
  );
  const [postAddTargetScreen, setPostAddTargetScreen] = useState<
    'stay' | 'dashboard' | 'query_followup' | 'draft' | 'request_followup'
  >(workbook.behaviorSettings?.postAddTargetScreen || 'stay');
  const [savingBehavior, setSavingBehavior] = useState(false);
  const [exportingMdb, setExportingMdb] = useState(false);
  const [exportingDirectMdb, setExportingDirectMdb] = useState(false);
  const [importingMdb, setImportingMdb] = useState(false);
  const [confirmClearActive, setConfirmClearActive] = useState(false);
  const [clearIncludeMaster, setClearIncludeMaster] = useState(false);
  const [clearingActive, setClearingActive] = useState(false);
  const [selectedBackupId, setSelectedBackupId] = useState<string>(
    workbook.activeSnapshotId || workbook.savedSnapshots?.[0]?.id || ''
  );
  const [restoringBackup, setRestoringBackup] = useState(false);
  const [creatingBackup, setCreatingBackup] = useState(false);

  const [activeVbaId, setActiveVbaId] = useState(VBA_MODULES[0].id);
  const [copiedId, setCopiedId] = useState<string | null>(null);

  React.useEffect(() => {
    const snaps = workbook.savedSnapshots || [];
    if (snaps.length === 0) {
      setSelectedBackupId('');
    } else if (!snaps.some((s) => s.id === selectedBackupId)) {
      setSelectedBackupId(workbook.activeSnapshotId || snaps[0].id);
    }
  }, [workbook.savedSnapshots, workbook.activeSnapshotId, selectedBackupId]);

  React.useEffect(() => {
    setSchemas(workbook.fieldSchemas || []);
  }, [workbook.fieldSchemas]);

  React.useEffect(() => {
    if (workbook.scenarioMatrix && workbook.scenarioMatrix.length > 0) {
      setMatrixRules(workbook.scenarioMatrix);
    }
  }, [workbook.scenarioMatrix]);

  React.useEffect(() => {
    if (workbook.brandConfig) {
      setGroupName(workbook.brandConfig.groupName || 'FinLedger Corporate Group');
      setCompanyName(workbook.brandConfig.companyName);
      setTagline(workbook.brandConfig.tagline);
    }
  }, [workbook.brandConfig]);

  React.useEffect(() => {
    if (workbook.behaviorSettings) {
      setNewItemPosition(workbook.behaviorSettings.newItemPosition);
      setPostAddTargetScreen(workbook.behaviorSettings.postAddTargetScreen);
    }
  }, [workbook.behaviorSettings]);

  const loadUsers = async () => {
    setLoadingUsers(true);
    try {
      const res = await api.request<{ users: UserAccount[] }>('/api/users');
      setUsers(res.users);
    } catch (e) {
      setUserErr(e instanceof Error ? e.message : 'Unable to load users.');
    } finally {
      setLoadingUsers(false);
    }
  };

  React.useEffect(() => {
    if (currentUser.role === 'admin') {
      void loadUsers();
    }
  }, [currentUser.role]);

  const toggleNewPerm = (key: ScreenKey) => {
    setNewPermissions((prev) =>
      prev.includes(key) ? prev.filter((k) => k !== key) : [...prev, key]
    );
  };

  const toggleNewViewPerm = (key: ViewPermissionKey) => {
    setNewViewPermissions((prev) =>
      prev.includes(key) ? prev.filter((k) => k !== key) : [...prev, key]
    );
  };

  const handleCreateUser = async (e: React.FormEvent) => {
    e.preventDefault();
    setUserErr('');
    setUserMsg('');
    if (users.length >= MAX_AUTHORIZED_USERS) {
      setUserErr(
        `Maximum of ${MAX_AUTHORIZED_USERS} authorized users reached. Edit or remove an existing user first.`
      );
      return;
    }
    try {
      const res = await api.request<{ user: UserAccount }>('/api/users', {
        method: 'POST',
        body: JSON.stringify({
          username: newUsername,
          displayName: newDisplayName,
          email: newEmail,
          password: newPassword,
          role: newRole,
          permissions: newPermissions,
          viewPermissions: newViewPermissions,
        }),
      });
      setUsers((prev) => [...prev, res.user]);
      onUsersChanged?.();
      setNewUsername('');
      setNewDisplayName('');
      setNewEmail('');
      setNewPassword('');
      setUserMsg(
        `Created account "@${res.user.username}" (${res.user.permissions.length} screens, ${res.user.viewPermissions?.length || 0} views).`
      );
    } catch (e) {
      setUserErr(e instanceof Error ? e.message : 'Failed to create user.');
    }
  };

  const openEditUser = (u: UserAccount) => {
    setUserErr('');
    setUserMsg('');
    setEditingUser({
      id: u.id,
      username: u.username,
      displayName: u.displayName,
      email: u.email,
      role: u.role,
      active: u.active,
      password: '',
      permissions: [...u.permissions],
      viewPermissions: [...(u.viewPermissions || ALL_VIEW_PERMISSIONS.map((v) => v.key))],
    });
  };

  const handleSaveUserEdit = async (e: React.FormEvent) => {
    e.preventDefault();
    if (!editingUser) return;
    setSavingUserEdit(true);
    setUserErr('');
    setUserMsg('');
    try {
      const payload: Record<string, unknown> = {
        username: editingUser.username.trim(),
        displayName: editingUser.displayName.trim(),
        email: editingUser.email.trim(),
        role: editingUser.role,
        active: editingUser.active,
        permissions: editingUser.permissions,
        viewPermissions: editingUser.viewPermissions,
      };
      if (editingUser.password.trim().length >= 6) {
        payload.password = editingUser.password.trim();
      }
      const res = await api.request<{ user: UserAccount }>(`/api/users/${editingUser.id}`, {
        method: 'PUT',
        body: JSON.stringify(payload),
      });
      setUsers((prev) => prev.map((item) => (item.id === editingUser.id ? res.user : item)));
      onUsersChanged?.();
      setEditingUser(null);
      setUserMsg(`Updated user "@${res.user.username}" (screens, view modes, and credentials saved).`);
    } catch (e) {
      setUserErr(e instanceof Error ? e.message : 'Failed to update user.');
    } finally {
      setSavingUserEdit(false);
    }
  };

  const handleDeleteUser = async (u: UserAccount) => {
    setUserErr('');
    setUserMsg('');
    try {
      await api.request(`/api/users/${u.id}`, { method: 'DELETE' });
      setUsers((prev) => prev.filter((item) => item.id !== u.id));
      onUsersChanged?.();
      if (editingUser?.id === u.id) setEditingUser(null);
      setUserMsg(`Deleted user "@${u.username}".`);
    } catch (e) {
      setUserErr(e instanceof Error ? e.message : 'Failed to delete user.');
    }
  };

  const handleSaveSchemas = async () => {
    setSavingSchemas(true);
    setUserErr('');
    setUserMsg('');
    try {
      const res = await api.request<{ fieldSchemas: FieldSchemaRule[] }>('/api/admin/field-schemas', {
        method: 'PUT',
        body: JSON.stringify({ fieldSchemas: schemas }),
      });
      onFieldSchemasUpdated(res.fieldSchemas);
      setSchemas(res.fieldSchemas);
      setUserMsg(`Saved ${res.fieldSchemas.length} Field Schema / Exigible dictionary rules.`);
    } catch (e) {
      setUserErr(e instanceof Error ? e.message : 'Failed to save field schema sheet.');
    } finally {
      setSavingSchemas(false);
    }
  };

  const handleSaveMatrix = async () => {
    setSavingMatrix(true);
    setUserErr('');
    setUserMsg('');
    try {
      const res = await api.request<{ scenarioMatrix: ScenarioMatrixRule[] }>('/api/admin/scenario-matrix', {
        method: 'PUT',
        body: JSON.stringify({ scenarioMatrix: matrixRules }),
      });
      setMatrixRules(res.scenarioMatrix);
      onScenarioMatrixUpdated?.(res.scenarioMatrix);
      setUserMsg(`Saved ${res.scenarioMatrix.length} Scenario Matrix cell rules (Required / Optional / Hidden).`);
    } catch (e) {
      setUserErr(e instanceof Error ? e.message : 'Failed to save scenario matrix.');
    } finally {
      setSavingMatrix(false);
    }
  };

  const handleSaveBrandText = async (e: React.FormEvent) => {
    e.preventDefault();
    setSavingBrand(true);
    setUserErr('');
    setUserMsg('');
    try {
      const res = await api.request<{ brandConfig: BrandConfig }>('/api/admin/brand-config', {
        method: 'PUT',
        body: JSON.stringify({ groupName, companyName, tagline }),
      });
      onBrandUpdated(res.brandConfig);
      setUserMsg('Group identity, Company header name & Help Showcase tagline saved.');
    } catch (e) {
      setUserErr(e instanceof Error ? e.message : 'Failed to update brand identity.');
    } finally {
      setSavingBrand(false);
    }
  };

  const handleUploadBrandAsset = async (
    slot: 'group_logo' | 'logo' | 'air' | 'maritime' | 'terre',
    file: File | undefined
  ) => {
    if (!file) return;
    setUploadingSlot(slot);
    setUserErr('');
    setUserMsg('');
    try {
      const dataUrl = await new Promise<string>((resolve, reject) => {
        const reader = new FileReader();
        reader.onload = () => resolve(String(reader.result || ''));
        reader.onerror = () => reject(new Error('Failed to read image file.'));
        reader.readAsDataURL(file);
      });
      const res = await api.request<{ assetUrl: string; brandConfig: BrandConfig }>(
        '/api/admin/brand-assets',
        {
          method: 'POST',
          body: JSON.stringify({ slot, base64Data: dataUrl }),
        }
      );
      onBrandUpdated(res.brandConfig);
      setUserMsg(`Uploaded and saved ${slot.toUpperCase()} image into project assets (${res.assetUrl}).`);
    } catch (e) {
      setUserErr(e instanceof Error ? e.message : 'Image upload failed.');
    } finally {
      setUploadingSlot(null);
    }
  };

  const handleSaveJsonToFolder = async () => {
    if (!localFolder) {
      await onBindLocalFolder();
      return;
    }
    const saved = await saveWorkbookToLocalFolder(localFolder, workbook);
    setUserMsg(`Workbook data saved to ${saved}`);
  };

  const handleSaveSla = async (e: React.FormEvent) => {
    e.preventDefault();
    setSavingSla(true);
    setUserErr('');
    setUserMsg('');
    try {
      const res = await api.request<{ slaSettings: SlaSettings }>('/api/sla', {
        method: 'PUT',
        body: JSON.stringify({
          queryWarningDays: qWarn,
          queryCriticalDays: qCrit,
          draftWarningDays: dWarn,
          draftCriticalDays: dCrit,
        }),
      });
      onSlaUpdated(res.slaSettings);
      setUserMsg('Separate Query & Draft SLA warning durations saved.');
    } catch (e) {
      setUserErr(e instanceof Error ? e.message : 'Failed to update SLA thresholds.');
    } finally {
      setSavingSla(false);
    }
  };

  const handleSeed60Samples = async () => {
    setSeeding(true);
    setUserErr('');
    setUserMsg('');
    try {
      const res = await api.request<{ workbook: WorkbookData }>('/api/admin/seed-samples', {
        method: 'POST',
      });
      onWorkbookReplaced(res.workbook);
      setUserMsg(
        `Loaded ${res.workbook.drafts.length} Drafts and ${res.workbook.queries.length} Query lines (60 corporate records).`
      );
    } catch (e) {
      setUserErr(e instanceof Error ? e.message : 'Failed to reload sample dataset.');
    } finally {
      setSeeding(false);
    }
  };

  const handleSaveBehavior = async (e: React.FormEvent) => {
    e.preventDefault();
    setSavingBehavior(true);
    setUserErr('');
    setUserMsg('');
    try {
      const res = await api.request<{ behaviorSettings: AppBehaviorSettings }>('/api/admin/behavior', {
        method: 'PUT',
        body: JSON.stringify({ newItemPosition, postAddTargetScreen }),
      });
      onBehaviorUpdated?.(res.behaviorSettings);
      setUserMsg(
        `Saved Admin Workflow Rule: Insert at ${res.behaviorSettings.newItemPosition === 'start' ? 'Start (Top)' : 'End (Bottom)'} · Post-Add Screen: ${res.behaviorSettings.postAddTargetScreen}.`
      );
    } catch (e) {
      setUserErr(e instanceof Error ? e.message : 'Failed to save behavior settings.');
    } finally {
      setSavingBehavior(false);
    }
  };

  const handleExportDirectMdb = async () => {
    setExportingDirectMdb(true);
    setUserErr('');
    setUserMsg('');
    try {
      const token = api.getToken();
      const res = await fetch(api.resolveUrl('/api/admin/mdb/export-file'), {
        headers: token ? { Authorization: `Bearer ${token}` } : {},
      });
      if (!res.ok) throw new Error('Failed to generate binary .mdb database file.');
      const blob = await res.blob();
      const dateStr = new Date().toISOString().slice(0, 10);
      const url = URL.createObjectURL(blob);
      const a = document.createElement('a');
      a.href = url;
      a.download = `FinLedger_Database_${dateStr}.mdb`;
      document.body.appendChild(a);
      a.click();
      document.body.removeChild(a);
      URL.revokeObjectURL(url);
      setUserMsg(
        `Exported binary Microsoft Access database FinLedger_Database_${dateStr}.mdb with all 21 FinLedger tables.`
      );
    } catch (e) {
      setUserErr(e instanceof Error ? e.message : 'Binary .mdb export failed.');
    } finally {
      setExportingDirectMdb(false);
    }
  };

  const handleExportMdbArchive = async () => {
    setExportingMdb(true);
    setUserErr('');
    setUserMsg('');
    try {
      const token = api.getToken();
      const res = await fetch(api.resolveUrl('/api/admin/mdb/export'), {
        headers: token ? { Authorization: `Bearer ${token}` } : {},
      });
      if (!res.ok) throw new Error('Failed to export Database & PDFs archive.');
      const blob = await res.blob();
      const url = URL.createObjectURL(blob);
      const a = document.createElement('a');
      a.href = url;
      a.download = 'FinLedger_Database_Access_PDFs.zip';
      document.body.appendChild(a);
      a.click();
      document.body.removeChild(a);
      URL.revokeObjectURL(url);
      setUserMsg(
        'Saved Database & PDFs package (FinLedger_Database_Access_PDFs.zip with FinLedger_Database.mdb, JSON, Access CSV tables, VBS, and all PDFs).'
      );
    } catch (e) {
      setUserErr(e instanceof Error ? e.message : 'Database export failed.');
    } finally {
      setExportingMdb(false);
    }
  };

  const handleClearActiveData = async () => {
    setClearingActive(true);
    setUserErr('');
    setUserMsg('');
    try {
      const res = await api.request<{ ok: boolean; workbook: WorkbookData }>(
        '/api/admin/data/clear-active',
        {
          method: 'POST',
          body: JSON.stringify({ includeMasterData: clearIncludeMaster }),
        }
      );
      onWorkbookReplaced(res.workbook);
      setConfirmClearActive(false);
      setUserMsg(
        `Cleared all active operational data${clearIncludeMaster ? ' (including Suppliers & Responsible)' : ''}. Saved backup snapshots and user accounts remain intact.`
      );
    } catch (e) {
      setUserErr(e instanceof Error ? e.message : 'Failed to clear active data.');
    } finally {
      setClearingActive(false);
    }
  };

  const handleCreateBackupNow = async () => {
    setCreatingBackup(true);
    setUserErr('');
    setUserMsg('');
    try {
      const now = new Date();
      const dateTag = now.toISOString().slice(0, 10);
      const res = await api.request<{
        snapshot: { id: string; name: string };
        savedSnapshots: WorkbookData['savedSnapshots'];
        activeSnapshotId: string;
      }>('/api/snapshots', {
        method: 'POST',
        body: JSON.stringify({
          name: `Admin Backup ${dateTag} ${now.toTimeString().slice(0, 5)}`,
          dateTag,
        }),
      });
      onWorkbookReplaced({
        ...workbook,
        savedSnapshots: res.savedSnapshots,
        activeSnapshotId: res.activeSnapshotId,
      });
      setSelectedBackupId(res.snapshot.id);
      setUserMsg(`Saved new backup snapshot "${res.snapshot.name}" to vault.`);
    } catch (e) {
      setUserErr(e instanceof Error ? e.message : 'Failed to save backup snapshot.');
    } finally {
      setCreatingBackup(false);
    }
  };

  const handleRestoreSelectedBackup = async () => {
    if (!selectedBackupId) return;
    setRestoringBackup(true);
    setUserErr('');
    setUserMsg('');
    try {
      const res = await api.request<{ workbook: WorkbookData }>(
        `/api/snapshots/${encodeURIComponent(selectedBackupId)}/activate`,
        { method: 'POST' }
      );
      onWorkbookReplaced(res.workbook);
      const snapName =
        (res.workbook.savedSnapshots || []).find((s) => s.id === selectedBackupId)?.name ||
        selectedBackupId;
      setUserMsg(`Restored backup "${snapName}" as active working dataset.`);
    } catch (e) {
      setUserErr(e instanceof Error ? e.message : 'Failed to restore selected backup.');
    } finally {
      setRestoringBackup(false);
    }
  };

  const handleImportMdbOrJson = async (file: File | undefined) => {
    if (!file) return;
    setImportingMdb(true);
    setUserErr('');
    setUserMsg('');
    try {
      const base64Data = await new Promise<string>((resolve, reject) => {
        const reader = new FileReader();
        reader.onload = () => resolve(String(reader.result || ''));
        reader.onerror = () => reject(new Error('Failed to read uploaded database file.'));
        reader.readAsDataURL(file);
      });
      const res = await api.request<{
        importedTables: string[];
        importedRows: number;
        workbook: WorkbookData;
      }>('/api/admin/mdb/import', {
        method: 'POST',
        body: JSON.stringify({ fileName: file.name, base64Data }),
      });
      onWorkbookReplaced(res.workbook);
      setUserMsg(
        `Imported "${file.name}" (${res.importedRows} rows across ${res.importedTables.length} table(s): ${res.importedTables.join(', ') || 'workbook'}).`
      );
    } catch (e) {
      setUserErr(e instanceof Error ? e.message : 'Failed to import .mdb / .json database.');
    } finally {
      setImportingMdb(false);
    }
  };

  const activeModule = VBA_MODULES.find((m) => m.id === activeVbaId) || VBA_MODULES[0];

  return (
    <div className="space-y-5">
      {/* Sub-navigation */}
      <div className="bg-slate-900 text-white px-5 py-3.5 rounded-lg flex flex-wrap items-center justify-between gap-4">
        <div className="flex items-center gap-2.5">
          <Shield className="w-4 h-4 text-blue-400" />
          <div>
            <h2 className="text-sm font-semibold">Administrator Console &amp; Governance</h2>
            <p className="text-[11px] text-slate-400">
              Users, Passwords &amp; Views Matrix · Field Schemas (Exigible) · Company Logo &amp; Transport Images · SLA Rules
            </p>
          </div>
        </div>
        <div className="flex flex-wrap items-center gap-1 p-1 bg-slate-800 rounded-md">
          <button
            type="button"
            onClick={() => setTab('users')}
            className={`px-3 py-1.5 text-xs font-semibold rounded ${tab === 'users' ? 'bg-blue-700 text-white' : 'text-slate-300 hover:text-white'}`}
          >
            Users, Pass &amp; Views
          </button>
          <button
            type="button"
            onClick={() => setTab('matrix')}
            className={`px-3 py-1.5 text-xs font-semibold rounded ${tab === 'matrix' ? 'bg-blue-700 text-white' : 'text-slate-300 hover:text-white'}`}
          >
            Scenario Matrix &amp; Field Rules
          </button>
          <button
            type="button"
            onClick={() => setTab('brand')}
            className={`px-3 py-1.5 text-xs font-semibold rounded ${tab === 'brand' ? 'bg-blue-700 text-white' : 'text-slate-300 hover:text-white'}`}
          >
            Logo &amp; Transport Pub
          </button>
          <button
            type="button"
            onClick={() => setTab('sla')}
            className={`px-3 py-1.5 text-xs font-semibold rounded ${tab === 'sla' ? 'bg-blue-700 text-white' : 'text-slate-300 hover:text-white'}`}
          >
            SLA &amp; 60 Examples
          </button>
          <button
            type="button"
            onClick={() => setTab('database')}
            className={`px-3 py-1.5 text-xs font-semibold rounded ${tab === 'database' ? 'bg-blue-700 text-white' : 'text-slate-300 hover:text-white'}`}
          >
            Workflow &amp; .MDB DB
          </button>
          <button
            type="button"
            onClick={() => setTab('bundle')}
            className={`px-3 py-1.5 text-xs font-semibold rounded ${tab === 'bundle' ? 'bg-blue-700 text-white' : 'text-slate-300 hover:text-white'}`}
          >
            Folder &amp; HTML
          </button>
          <button
            type="button"
            onClick={() => setTab('vba')}
            className={`px-3 py-1.5 text-xs font-semibold rounded ${tab === 'vba' ? 'bg-blue-700 text-white' : 'text-slate-300 hover:text-white'}`}
          >
            VBA (10)
          </button>
        </div>
      </div>

      {userMsg && (
        <div className="p-3 rounded-lg bg-emerald-50 border border-emerald-200 text-xs text-emerald-800 flex items-center gap-2">
          <CheckCircle2 className="w-4 h-4 shrink-0" />
          <span>{userMsg}</span>
        </div>
      )}
      {userErr && (
        <div className="p-3 rounded-lg bg-red-50 border border-red-200 text-xs text-red-700 flex items-center gap-2">
          <AlertCircle className="w-4 h-4 shrink-0" />
          <span>{userErr}</span>
        </div>
      )}

      {/* TAB 1: USERS, PASSWORDS, SCREENS & VIEW TYPES MATRIX + EDIT / DELETE */}
      {tab === 'users' && (
        <div className="space-y-5">
          {editingUser && (
            <form onSubmit={handleSaveUserEdit} className="bg-blue-50 border-2 border-blue-800 rounded-lg p-5 space-y-4">
              <div className="flex items-center justify-between border-b border-blue-200 pb-2">
                <div className="flex items-center gap-2 text-blue-950 font-bold text-sm">
                  <Edit3 className="w-4 h-4" />
                  Edit Account: @{editingUser.username}
                </div>
                <button
                  type="button"
                  onClick={() => setEditingUser(null)}
                  className="p-1 text-slate-500 hover:text-slate-900"
                >
                  <X className="w-4 h-4" />
                </button>
              </div>

              <div className="grid grid-cols-1 md:grid-cols-5 gap-3 text-xs">
                <div>
                  <label className="block font-semibold text-slate-700 mb-1">Username *</label>
                  <input
                    type="text"
                    required
                    value={editingUser.username}
                    onChange={(e) => setEditingUser({ ...editingUser, username: e.target.value })}
                    className="w-full px-2.5 py-1.5 bg-white border border-slate-300 rounded"
                  />
                </div>
                <div>
                  <label className="block font-semibold text-slate-700 mb-1">Display Name *</label>
                  <input
                    type="text"
                    required
                    value={editingUser.displayName}
                    onChange={(e) => setEditingUser({ ...editingUser, displayName: e.target.value })}
                    className="w-full px-2.5 py-1.5 bg-white border border-slate-300 rounded"
                  />
                </div>
                <div>
                  <label className="block font-semibold text-slate-700 mb-1">Reset Password (Optional)</label>
                  <input
                    type="password"
                    minLength={6}
                    value={editingUser.password}
                    onChange={(e) => setEditingUser({ ...editingUser, password: e.target.value })}
                    placeholder="Leave blank to keep"
                    className="w-full px-2.5 py-1.5 bg-white border border-slate-300 rounded"
                  />
                </div>
                <div>
                  <label className="block font-semibold text-slate-700 mb-1">Role</label>
                  <select
                    value={editingUser.role}
                    onChange={(e) => setEditingUser({ ...editingUser, role: e.target.value as UserRole })}
                    className="w-full px-2.5 py-1.5 bg-white border border-slate-300 rounded"
                  >
                    <option value="operator">Operator</option>
                    <option value="manager">Manager</option>
                    <option value="viewer">Viewer</option>
                    <option value="admin">Admin (Full)</option>
                  </select>
                </div>
                <div className="flex items-end">
                  <label className="flex items-center gap-2 text-xs font-semibold text-slate-800 bg-white border border-slate-300 rounded px-3 py-1.5 w-full cursor-pointer">
                    <input
                      type="checkbox"
                      checked={editingUser.active}
                      onChange={(e) => setEditingUser({ ...editingUser, active: e.target.checked })}
                    />
                    Account Active
                  </label>
                </div>
              </div>

              {editingUser.role !== 'admin' && (
                <div className="grid grid-cols-1 lg:grid-cols-2 gap-4">
                  <div className="bg-white border border-slate-200 rounded p-3">
                    <div className="text-xs font-bold text-slate-800 mb-2">
                      Permitted Screens / Sheets (What appears for this user)
                    </div>
                    <div className="grid grid-cols-2 sm:grid-cols-3 gap-1.5">
                      {ALL_SCREENS.filter((s) => s.key !== 'admin').map((s) => {
                        const checked = editingUser.permissions.includes(s.key);
                        return (
                          <label key={s.key} className="flex items-center gap-1.5 text-[11px] text-slate-700 cursor-pointer">
                            <input
                              type="checkbox"
                              checked={checked}
                              onChange={() =>
                                setEditingUser({
                                  ...editingUser,
                                  permissions: checked
                                    ? editingUser.permissions.filter((k) => k !== s.key)
                                    : [...editingUser.permissions, s.key],
                                })
                              }
                            />
                            <span className="truncate">{s.label}</span>
                          </label>
                        );
                      })}
                    </div>
                  </div>

                  <div className="bg-white border border-slate-200 rounded p-3">
                    <div className="text-xs font-bold text-slate-800 mb-2">
                      Authorized View Types &amp; Exports
                    </div>
                    <div className="grid grid-cols-2 gap-1.5">
                      {ALL_VIEW_PERMISSIONS.map((vp) => {
                        const checked = editingUser.viewPermissions.includes(vp.key);
                        return (
                          <label key={vp.key} className="flex items-center gap-1.5 text-[11px] text-slate-700 cursor-pointer">
                            <input
                              type="checkbox"
                              checked={checked}
                              onChange={() =>
                                setEditingUser({
                                  ...editingUser,
                                  viewPermissions: checked
                                    ? editingUser.viewPermissions.filter((k) => k !== vp.key)
                                    : [...editingUser.viewPermissions, vp.key],
                                })
                              }
                            />
                            <span className="truncate">{vp.label}</span>
                          </label>
                        );
                      })}
                    </div>
                  </div>
                </div>
              )}

              <div className="flex justify-end gap-2">
                <button
                  type="button"
                  onClick={() => setEditingUser(null)}
                  className="px-4 py-1.5 bg-white border border-slate-300 text-xs font-semibold rounded-md"
                >
                  Cancel
                </button>
                <button
                  type="submit"
                  disabled={savingUserEdit}
                  className="px-4 py-1.5 bg-blue-800 hover:bg-blue-900 text-white text-xs font-semibold rounded-md flex items-center gap-1.5"
                >
                  <Save className="w-3.5 h-3.5" />
                  {savingUserEdit ? 'Saving...' : 'Save Account Changes'}
                </button>
              </div>
            </form>
          )}

          <div className="grid grid-cols-1 lg:grid-cols-3 gap-6">
            {/* Create User Form */}
            <form onSubmit={handleCreateUser} className="bg-white border border-slate-200 rounded-lg p-5 space-y-3.5">
              <div className="flex items-center justify-between gap-2 pb-2 border-b border-slate-200">
                <div className="flex items-center gap-2">
                  <UserPlus className="w-4 h-4 text-blue-800" />
                  <h3 className="text-sm font-bold text-slate-900">Create User Account</h3>
                </div>
                <span
                  className={`px-2 py-0.5 text-[10px] font-bold rounded ${
                    users.length >= MAX_AUTHORIZED_USERS
                      ? 'bg-amber-100 text-amber-800'
                      : 'bg-blue-50 text-blue-800'
                  }`}
                >
                  {users.length} / {MAX_AUTHORIZED_USERS} Max
                </span>
              </div>
              {users.length >= MAX_AUTHORIZED_USERS && (
                <div className="p-2.5 bg-amber-50 border border-amber-200 rounded text-[11px] text-amber-900">
                  Authorized account cap reached ({MAX_AUTHORIZED_USERS} users max). Edit or remove an existing user to add another.
                </div>
              )}

              <div className="grid grid-cols-2 gap-2">
                <div>
                  <label className="block text-xs font-semibold text-slate-700 mb-1">Username *</label>
                  <input
                    type="text"
                    required
                    value={newUsername}
                    onChange={(e) => setNewUsername(e.target.value)}
                    className="w-full px-2.5 py-1.5 text-xs border border-slate-300 rounded-md"
                    placeholder="claire.b"
                  />
                </div>
                <div>
                  <label className="block text-xs font-semibold text-slate-700 mb-1">Role</label>
                  <select
                    value={newRole}
                    onChange={(e) => setNewRole(e.target.value as UserRole)}
                    className="w-full px-2.5 py-1.5 text-xs border border-slate-300 rounded-md bg-white"
                  >
                    <option value="operator">Operator</option>
                    <option value="manager">Manager</option>
                    <option value="viewer">Viewer</option>
                    <option value="admin">Admin (Full)</option>
                  </select>
                </div>
              </div>

              <div className="grid grid-cols-2 gap-2">
                <div>
                  <label className="block text-xs font-semibold text-slate-700 mb-1">Display Name *</label>
                  <input
                    type="text"
                    required
                    value={newDisplayName}
                    onChange={(e) => setNewDisplayName(e.target.value)}
                    className="w-full px-2.5 py-1.5 text-xs border border-slate-300 rounded-md"
                  />
                </div>
                <div>
                  <label className="block text-xs font-semibold text-slate-700 mb-1">Password (min 6) *</label>
                  <input
                    type="password"
                    required
                    minLength={6}
                    value={newPassword}
                    onChange={(e) => setNewPassword(e.target.value)}
                    className="w-full px-2.5 py-1.5 text-xs border border-slate-300 rounded-md"
                  />
                </div>
              </div>

              <div>
                <label className="block text-xs font-semibold text-slate-700 mb-1">Email</label>
                <input
                  type="email"
                  value={newEmail}
                  onChange={(e) => setNewEmail(e.target.value)}
                  className="w-full px-2.5 py-1.5 text-xs border border-slate-300 rounded-md"
                />
              </div>

              {newRole !== 'admin' && (
                <>
                  <div>
                    <label className="block text-xs font-semibold text-slate-700 mb-1">
                      Permitted Screens
                    </label>
                    <div className="grid grid-cols-2 gap-1 max-h-36 overflow-y-auto p-2 bg-slate-50 border border-slate-200 rounded-md">
                      {ALL_SCREENS.filter((s) => s.key !== 'admin').map((s) => (
                        <label key={s.key} className="flex items-center gap-1.5 text-[11px] text-slate-700 cursor-pointer">
                          <input
                            type="checkbox"
                            checked={newPermissions.includes(s.key)}
                            onChange={() => toggleNewPerm(s.key)}
                          />
                          <span className="truncate">{s.label}</span>
                        </label>
                      ))}
                    </div>
                  </div>

                  <div>
                    <label className="block text-xs font-semibold text-slate-700 mb-1">
                      Allowed View Types &amp; Exports
                    </label>
                    <div className="grid grid-cols-2 gap-1 p-2 bg-slate-50 border border-slate-200 rounded-md">
                      {ALL_VIEW_PERMISSIONS.map((vp) => (
                        <label key={vp.key} className="flex items-center gap-1.5 text-[11px] text-slate-700 cursor-pointer">
                          <input
                            type="checkbox"
                            checked={newViewPermissions.includes(vp.key)}
                            onChange={() => toggleNewViewPerm(vp.key)}
                          />
                          <span className="truncate">{vp.label}</span>
                        </label>
                      ))}
                    </div>
                  </div>
                </>
              )}

              <button
                type="submit"
                disabled={users.length >= MAX_AUTHORIZED_USERS}
                className="w-full py-2 px-4 bg-blue-800 hover:bg-blue-900 disabled:bg-slate-400 disabled:cursor-not-allowed text-white text-xs font-semibold rounded-md"
              >
                {users.length >= MAX_AUTHORIZED_USERS
                  ? `Limit Reached (${MAX_AUTHORIZED_USERS} Users Max)`
                  : 'Create User & Assign Matrix'}
              </button>
            </form>

            {/* Users Governance Matrix Table */}
            <div className="lg:col-span-2 bg-white border border-slate-200 rounded-lg overflow-hidden">
              <div className="px-4 py-3 bg-slate-100 border-b border-slate-200 flex flex-wrap items-center justify-between gap-2">
                <div>
                  <h3 className="text-xs font-bold text-slate-900">
                    Authorized Users Table · Login-Only Governance ({users.length} / {MAX_AUTHORIZED_USERS})
                  </h3>
                  <p className="text-[11px] text-slate-500">
                    Click Edit to change password, toggle visible screens/views, or Delete account
                  </p>
                </div>
                <div className="flex items-center gap-1.5">
                  <button
                    type="button"
                    onClick={() =>
                      exportTableToExcel(
                        'Admin_Users_Matrix.xls',
                        'Users Access Matrix',
                        ['Username', 'Display Name', 'Role', 'Status', 'Password', 'Permitted Screens', 'Allowed Views'],
                        users.map((u) => [
                          u.username,
                          u.displayName,
                          u.role,
                          u.active ? 'Active' : 'Disabled',
                          'Protected (Scrypt)',
                          u.role === 'admin' ? `ALL (${ALL_SCREENS.length} Screens)` : u.permissions.join(', '),
                          u.role === 'admin' ? 'ALL (7 Views)' : (u.viewPermissions || []).join(', '),
                        ])
                      )
                    }
                    className="px-2.5 py-1 text-xs font-semibold bg-emerald-800 hover:bg-emerald-700 text-white rounded flex items-center gap-1"
                  >
                    <FileSpreadsheet className="w-3.5 h-3.5" />
                    Excel
                  </button>
                  <button
                    type="button"
                    onClick={() =>
                      exportTableToPdf(
                        'Admin_Users_Matrix.pdf',
                        'Administrator Users, Views & Screen Access Matrix',
                        ['Username', 'Name', 'Role', 'Status', 'Screens Count', 'Views Allowed'],
                        users.map((u) => [
                          u.username,
                          u.displayName,
                          u.role,
                          u.active ? 'Active' : 'Disabled',
                          u.role === 'admin' ? `ALL (${ALL_SCREENS.length})` : String(u.permissions.length),
                          u.role === 'admin' ? 'ALL (7)' : (u.viewPermissions || []).join(', '),
                        ])
                      )
                    }
                    className="px-2.5 py-1 text-xs font-semibold bg-blue-700 hover:bg-blue-600 text-white rounded flex items-center gap-1"
                  >
                    <Download className="w-3.5 h-3.5" />
                    PDF
                  </button>
                </div>
              </div>

              <div className="max-h-[580px] overflow-y-auto report-scroll">
                {loadingUsers ? (
                  <div className="p-6 text-xs text-slate-500">Loading user matrix...</div>
                ) : (
                  <table className="w-full table-fixed text-left border-collapse text-xs">
                    <thead className="sticky top-0 z-10 bg-slate-800 text-slate-100">
                      <tr>
                        <th className="py-2 px-2.5 font-semibold w-[14%]">User / Pass</th>
                        <th className="py-2 px-2.5 font-semibold w-[16%]">Display Name</th>
                        <th className="py-2 px-2.5 font-semibold w-[9%]">Role</th>
                        <th className="py-2 px-2.5 font-semibold w-[24%]">Permitted Screens</th>
                        <th className="py-2 px-2.5 font-semibold w-[23%]">Allowed Views</th>
                        <th className="py-2 px-2.5 font-semibold w-[14%] text-center">Edit / Del</th>
                      </tr>
                    </thead>
                    <tbody className="divide-y divide-slate-200">
                      {users.map((u) => (
                        <tr key={u.id} className="hover:bg-slate-50 align-top">
                          <td className="py-2 px-2.5">
                            <div className="font-mono font-bold text-slate-900 truncate">@{u.username}</div>
                            <div className="text-[10px] font-mono text-slate-500">•••••• (Edit)</div>
                          </td>
                          <td className="py-2 px-2.5">
                            <div className="font-semibold text-slate-900 truncate">{u.displayName}</div>
                            <div className={`text-[10px] font-semibold ${u.active ? 'text-emerald-700' : 'text-red-700'}`}>
                              {u.active ? 'Active' : 'Disabled'}
                            </div>
                          </td>
                          <td className="py-2 px-2.5 font-semibold uppercase text-blue-900">{u.role}</td>
                          <td className="py-2 px-2.5 text-[11px] text-slate-700">
                            {u.role === 'admin'
                              ? `All ${ALL_SCREENS.length} Modules`
                              : u.permissions.map((k) => ALL_SCREENS.find((s) => s.key === k)?.label || k).join(', ')}
                          </td>
                          <td className="py-2 px-2.5 text-[11px] text-slate-700">
                            {u.role === 'admin'
                              ? 'All 7 View Modes'
                              : (u.viewPermissions || [])
                                  .map((vk) => ALL_VIEW_PERMISSIONS.find((v) => v.key === vk)?.label || vk)
                                  .join(', ')}
                          </td>
                          <td className="py-2 px-2.5 text-center">
                            <div className="inline-flex items-center gap-1">
                              <button
                                type="button"
                                onClick={() => openEditUser(u)}
                                className="px-2 py-1 bg-slate-100 hover:bg-blue-800 hover:text-white text-slate-800 border border-slate-300 rounded text-[11px] font-semibold inline-flex items-center gap-1"
                                title="Edit account, password, screens & views"
                              >
                                <Edit3 className="w-3 h-3" />
                                Edit
                              </button>
                              {u.id !== currentUser.id && (
                                <button
                                  type="button"
                                  onClick={() => void handleDeleteUser(u)}
                                  className="px-2 py-1 bg-red-50 hover:bg-red-700 hover:text-white text-red-700 border border-red-200 rounded text-[11px] font-semibold inline-flex items-center gap-1"
                                  title="Delete user"
                                >
                                  <Trash2 className="w-3 h-3" />
                                </button>
                              )}
                            </div>
                          </td>
                        </tr>
                      ))}
                    </tbody>
                  </table>
                )}
              </div>
            </div>
          </div>
        </div>
      )}

      {/* TAB 1B (UNIFIED): SCENARIO MATRIX & FIELD SCHEMAS / EXIGIBLE RULES IN ONE VIEW */}
      {tab === 'matrix' && (
        <div className="space-y-6">
          <div className="bg-white border border-slate-200 rounded-lg overflow-hidden">
            <div className="px-5 py-3.5 bg-slate-900 text-white flex flex-wrap items-center justify-between gap-3">
              <div className="flex items-center gap-2">
                <ListChecks className="w-4 h-4 text-blue-400" />
                <div>
                  <h3 className="text-sm font-semibold">
                    Dynamic Scenario Matrix &amp; Field Control per Type Query / Draft / Request ({matrixRules.length})
                  </h3>
                  <p className="text-[11px] text-slate-400">
                    Configure Concern, Scope (Query / Request / Draft / Both), Visibility, Required / Optional / Hidden state, and inline Data Types &amp; Digits/Limits all in one unified table
                  </p>
                </div>
              </div>
              <div className="flex flex-wrap items-center gap-2">
                <button
                  type="button"
                  onClick={() => {
                    const defaults = createDefaultScenarioMatrix();
                    setMatrixRules((prev) => {
                      const existingKeys = new Set(
                        prev.map((r) => `${(r.concern || '').toLowerCase()}|${r.typeQuery.toLowerCase()}|${r.appliesTo.toLowerCase()}`)
                      );
                      const toAdd = defaults.filter(
                        (d) => !existingKeys.has(`${(d.concern || '').toLowerCase()}|${d.typeQuery.toLowerCase()}|${d.appliesTo.toLowerCase()}`)
                      );
                      return [...prev, ...toAdd];
                    });
                    setUserMsg('Loaded all 1,000 default scenarios (1,000 unique concerns) into the matrix. Click "Save Scenario Matrix" to persist.');
                  }}
                  className="px-3 py-1.5 text-xs font-semibold bg-emerald-700 hover:bg-emerald-600 text-white rounded-md flex items-center gap-1"
                >
                  <ListChecks className="w-3.5 h-3.5" />
                  Load 1,000 Scenarios
                </button>
                <button
                  type="button"
                  onClick={() =>
                    setMatrixRules((prev) => [
                      {
                        id: `sm-${Date.now()}`,
                        concern: workbook.queryTypes[0]?.concern || 'Invoice',
                        typeQuery: workbook.queryTypes[0]?.typeQuery || 'Rate Discrepancy',
                        appliesTo: 'Both',
                        visibleTo: 'All Users',
                        cells: { ...ALL_REQUIRED_CELLS },
                      },
                      ...prev,
                    ])
                  }
                  className="px-3 py-1.5 text-xs font-medium bg-slate-800 hover:bg-slate-700 border border-slate-700 rounded-md flex items-center gap-1"
                >
                  <Plus className="w-3.5 h-3.5" />
                  Add Scenario Rule
                </button>
                <button
                  type="button"
                  onClick={() =>
                    exportTableToExcel(
                      'Admin_Scenario_Matrix.xls',
                      'Scenario Matrix',
                      ['Concern', 'Type Query', 'Applies To', 'Visible To', ...SCENARIO_CELL_META.map((c) => c.shortHeader)],
                      matrixRules.map((r) => [
                        r.concern || '',
                        r.typeQuery,
                        r.appliesTo,
                        r.visibleTo || 'All Users',
                        ...SCENARIO_CELL_META.map((c) => {
                          const mode = (r.cells[c.key] || 'required').toUpperCase();
                          const metaInfo = r.fieldMetadata?.[c.key];
                          return metaInfo ? `${mode} (${metaInfo.dataType}: ${metaInfo.maxDigitsOrLimit})` : mode;
                        }),
                      ])
                    )
                  }
                  className="px-2.5 py-1.5 text-xs font-semibold bg-emerald-800 hover:bg-emerald-700 text-white rounded-md flex items-center gap-1"
                >
                  <FileSpreadsheet className="w-3.5 h-3.5" />
                  Excel
                </button>
                <button
                  type="button"
                  onClick={() =>
                    exportTableToPdf(
                      'Admin_Scenario_Matrix.pdf',
                      'Scenario Matrix & Field Control Rules',
                      ['Concern', 'Type Query', 'Module', 'Visible To', ...SCENARIO_CELL_META.map((c) => c.shortHeader)],
                      matrixRules.map((r) => [
                        r.concern || '-',
                        r.typeQuery,
                        r.appliesTo,
                        r.visibleTo || 'All',
                        ...SCENARIO_CELL_META.map((c) => (r.cells[c.key] || 'required').toUpperCase()),
                      ])
                    )
                  }
                  className="px-2.5 py-1.5 text-xs font-semibold bg-blue-700 hover:bg-blue-600 text-white rounded-md flex items-center gap-1"
                >
                  <Download className="w-3.5 h-3.5" />
                  PDF
                </button>
                <button
                  type="button"
                  disabled={savingMatrix}
                  onClick={() => void handleSaveMatrix()}
                  className="px-4 py-1.5 text-xs font-semibold bg-blue-700 hover:bg-blue-600 rounded-md flex items-center gap-1.5"
                >
                  <Save className="w-3.5 h-3.5" />
                  {savingMatrix ? 'Saving...' : 'Save Scenario Matrix'}
                </button>
              </div>
            </div>

            {(() => {
              const q = matrixSearch.trim().toLowerCase();
              const filteredWithIdx = matrixRules
                .map((rule, idx) => ({ rule, idx }))
                .filter(({ rule }) => {
                  if (matrixScopeFilter !== 'ALL' && rule.appliesTo !== matrixScopeFilter) return false;
                  if (!q) return true;
                  return `${rule.concern || ''} ${rule.typeQuery} ${rule.appliesTo} ${rule.visibleTo || ''}`
                    .toLowerCase()
                    .includes(q);
                });
              const totalPages = Math.max(1, Math.ceil(filteredWithIdx.length / MATRIX_PAGE_SIZE));
              const safePage = Math.min(matrixPage, totalPages);
              const pageSlice = filteredWithIdx.slice(
                (safePage - 1) * MATRIX_PAGE_SIZE,
                safePage * MATRIX_PAGE_SIZE
              );

              return (
                <>
                  <div className="px-4 py-2 bg-slate-100 border-b border-slate-200 flex flex-wrap items-center justify-between gap-2 text-xs">
                    <input
                      type="text"
                      value={matrixSearch}
                      onChange={(e) => {
                        setMatrixSearch(e.target.value);
                        setMatrixPage(1);
                      }}
                      placeholder="Search 1,000 scenarios by Concern, Type Query, or Visible To..."
                      className="flex-1 min-w-[220px] px-3 py-1.5 bg-white border border-slate-300 rounded-md"
                    />
                    <select
                      value={matrixScopeFilter}
                      onChange={(e) => {
                        setMatrixScopeFilter(e.target.value as 'ALL' | 'Query' | 'Request' | 'Draft' | 'Both');
                        setMatrixPage(1);
                      }}
                      className="px-2.5 py-1.5 bg-white border border-slate-300 rounded-md font-semibold"
                    >
                      <option value="ALL">All Scopes</option>
                      <option value="Query">Query</option>
                      <option value="Request">Request</option>
                      <option value="Draft">Draft</option>
                      <option value="Both">Both</option>
                    </select>
                    <div className="flex items-center gap-1.5 font-mono text-[11px] text-slate-700">
                      <span>
                        {filteredWithIdx.length} / {matrixRules.length} rules
                      </span>
                      <button
                        type="button"
                        disabled={safePage <= 1}
                        onClick={() => setMatrixPage(Math.max(1, safePage - 1))}
                        className="px-2 py-1 rounded bg-white border border-slate-300 hover:bg-slate-200 disabled:opacity-40 font-sans font-semibold"
                      >
                        Prev
                      </button>
                      <span className="px-1.5 font-bold">
                        {safePage} / {totalPages}
                      </span>
                      <button
                        type="button"
                        disabled={safePage >= totalPages}
                        onClick={() => setMatrixPage(Math.min(totalPages, safePage + 1))}
                        className="px-2 py-1 rounded bg-white border border-slate-300 hover:bg-slate-200 disabled:opacity-40 font-sans font-semibold"
                      >
                        Next
                      </button>
                    </div>
                  </div>

                  <div className="overflow-auto max-h-[62vh]">
                    <table className="w-full text-left border-collapse text-xs">
                      <thead className="sticky top-0 z-10 bg-slate-800 text-slate-100">
                        <tr>
                          <th className="py-2 px-2 font-semibold min-w-[190px]">Concern (1,000 Unique)</th>
                          <th className="py-2 px-2 font-semibold min-w-[165px]">Type Query / Request</th>
                          <th className="py-2 px-2 font-semibold min-w-[90px]">Scope</th>
                          <th className="py-2 px-2 font-semibold min-w-[140px]">Visible To</th>
                          {SCENARIO_CELL_META.map((c) => (
                            <th key={c.key} className="py-2 px-1.5 font-semibold text-center whitespace-nowrap min-w-[105px]">
                              <div>{c.shortHeader}</div>
                              <div className="text-[9px] font-normal text-slate-300">{c.defaultDataType}</div>
                            </th>
                          ))}
                          <th className="py-2 px-2 font-semibold text-center">Del</th>
                        </tr>
                      </thead>
                      <tbody className="divide-y divide-slate-200">
                        {pageSlice.map(({ rule, idx }) => (
                          <tr key={rule.id} className="hover:bg-slate-50 align-top">
                            <td className="py-2 px-1.5">
                              <input
                                type="text"
                                value={rule.concern || ''}
                                placeholder="SCN-0001 · ..."
                                onChange={(e) =>
                                  setMatrixRules((prev) =>
                                    prev.map((r, i) => (i === idx ? { ...r, concern: e.target.value } : r))
                                  )
                                }
                                className="w-full px-2 py-1 text-xs border border-slate-300 rounded bg-white font-semibold"
                              />
                            </td>
                            <td className="py-2 px-1.5">
                              <select
                                value={rule.typeQuery}
                                onChange={(e) =>
                                  setMatrixRules((prev) =>
                                    prev.map((r, i) => (i === idx ? { ...r, typeQuery: e.target.value } : r))
                                  )
                                }
                                className="w-full px-2 py-1 border border-slate-300 rounded bg-white font-semibold"
                              >
                                {workbook.queryTypes.map((qt) => (
                                  <option key={qt.id} value={qt.typeQuery}>
                                    {qt.typeQuery}
                                  </option>
                                ))}
                                {!workbook.queryTypes.some((qt) => qt.typeQuery === rule.typeQuery) && (
                                  <option value={rule.typeQuery}>{rule.typeQuery}</option>
                                )}
                              </select>
                            </td>
                            <td className="py-2 px-1.5">
                              <select
                                value={rule.appliesTo}
                                onChange={(e) =>
                                  setMatrixRules((prev) =>
                                    prev.map((r, i) =>
                                      i === idx
                                        ? { ...r, appliesTo: e.target.value as 'Both' | 'Query' | 'Request' | 'Draft' }
                                        : r
                                    )
                                  )
                                }
                                className="w-full px-1.5 py-1 border border-slate-300 rounded bg-white font-semibold"
                              >
                                <option value="Both">Both</option>
                                <option value="Query">Query</option>
                                <option value="Request">Request</option>
                                <option value="Draft">Draft</option>
                              </select>
                            </td>
                            <td className="py-2 px-1.5">
                              <select
                                value={rule.visibleTo || 'All Users'}
                                onChange={(e) =>
                                  setMatrixRules((prev) =>
                                    prev.map((r, i) => (i === idx ? { ...r, visibleTo: e.target.value } : r))
                                  )
                                }
                                className="w-full px-1.5 py-1 text-xs border border-slate-300 rounded bg-white"
                              >
                                {visibleToOptions.map((opt) => (
                                  <option key={opt} value={opt}>{opt}</option>
                                ))}
                                {rule.visibleTo && !visibleToOptions.includes(rule.visibleTo) && (
                                  <option value={rule.visibleTo}>{rule.visibleTo}</option>
                                )}
                              </select>
                            </td>
                      {SCENARIO_CELL_META.map((c) => {
                        const val = rule.cells[c.key] || 'required';
                        const cellMeta = rule.fieldMetadata?.[c.key] || {
                          dataType: c.defaultDataType,
                          maxDigitsOrLimit: c.defaultLimit,
                        };
                        return (
                          <td key={c.key} className="py-1.5 px-1 space-y-1">
                            <select
                              value={val}
                              onChange={(e) =>
                                setMatrixRules((prev) =>
                                  prev.map((r, i) =>
                                    i === idx
                                      ? {
                                          ...r,
                                          cells: {
                                            ...r.cells,
                                            [c.key as ScenarioCellKey]: e.target.value as ScenarioCellMode,
                                          },
                                        }
                                      : r
                                  )
                                )
                              }
                              className={`w-full px-1 py-0.5 text-[11px] font-bold border rounded ${
                                val === 'hidden'
                                  ? 'bg-slate-100 text-slate-500 border-slate-300'
                                  : val === 'optional'
                                    ? 'bg-blue-50 text-blue-800 border-blue-300'
                                    : 'bg-emerald-50 text-emerald-900 border-emerald-300'
                              }`}
                            >
                              <option value="required">Req</option>
                              <option value="optional">Opt</option>
                              <option value="hidden">Hide</option>
                            </select>
                            <select
                              value={cellMeta.dataType}
                              onChange={(e) =>
                                setMatrixRules((prev) =>
                                  prev.map((r, i) =>
                                    i === idx
                                      ? {
                                          ...r,
                                          fieldMetadata: {
                                            ...(r.fieldMetadata || {}),
                                            [c.key]: {
                                              ...cellMeta,
                                              dataType: e.target.value as FieldDataType,
                                            },
                                          },
                                        }
                                      : r
                                  )
                                )
                              }
                              className="w-full px-1 py-0.5 text-[10px] border border-slate-200 rounded bg-white text-slate-700"
                            >
                              <option value="Text">Text</option>
                              <option value="Date">Date</option>
                              <option value="Number / Amount">Number</option>
                              <option value="Chart / Lookup">Chart</option>
                              <option value="PDF / File">PDF/File</option>
                            </select>
                            <input
                              type="text"
                              value={cellMeta.maxDigitsOrLimit}
                              onChange={(e) =>
                                setMatrixRules((prev) =>
                                  prev.map((r, i) =>
                                    i === idx
                                      ? {
                                          ...r,
                                          fieldMetadata: {
                                            ...(r.fieldMetadata || {}),
                                            [c.key]: {
                                              ...cellMeta,
                                              maxDigitsOrLimit: e.target.value,
                                            },
                                          },
                                        }
                                      : r
                                  )
                                )
                              }
                              placeholder={c.defaultLimit}
                              className="w-full px-1 py-0.5 text-[10px] font-mono border border-slate-200 rounded bg-white text-slate-600"
                            />
                          </td>
                        );
                      })}
                      <td className="py-2 px-2 text-center">
                        <button
                          type="button"
                          onClick={() => setMatrixRules((prev) => prev.filter((_, i) => i !== idx))}
                          className="p-1 text-slate-400 hover:text-red-700"
                        >
                          <Trash2 className="w-3.5 h-3.5" />
                        </button>
                      </td>
                    </tr>
                        ))}
                      </tbody>
                    </table>
                  </div>
                </>
              );
            })()}
          </div>

          <div className="bg-white border border-slate-200 rounded-lg overflow-hidden">
            <div className="px-5 py-3.5 bg-slate-900 text-white flex flex-wrap items-center justify-between gap-3">
              <div className="flex items-center gap-2">
                <ListChecks className="w-4 h-4 text-blue-400" />
                <div>
                  <h3 className="text-sm font-semibold">
                    Field Schemas &amp; Exigible Rules Dictionary ({schemas.length})
                  </h3>
                  <p className="text-[11px] text-slate-400">
                    Sheet-level field dictionary: Data Type (Chart / Text / Date / Number / PDF), Max Digits/Limit, Mandatory Exigible flag, and Visibility
                  </p>
                </div>
              </div>
              <div className="flex flex-wrap items-center gap-2">
                <button
                  type="button"
                  onClick={() =>
                    setSchemas((prev) => [
                      ...prev,
                      {
                        id: `fs-${Date.now()}`,
                        sheet: 'NEW QUERY',
                        fieldName: '',
                        dataType: 'Text',
                        maxDigitsOrLimit: 'Max 50 chars',
                        exigible: true,
                        visibleTo: 'All Permitted Users',
                      },
                    ])
                  }
                  className="px-3 py-1.5 text-xs font-medium bg-slate-800 hover:bg-slate-700 border border-slate-700 rounded-md flex items-center gap-1"
                >
                  <Plus className="w-3.5 h-3.5" />
                  Add Field Rule
                </button>
                <button
                  type="button"
                  onClick={() =>
                    exportTableToExcel(
                      'Admin_Field_Schemas.xls',
                      'Field Schemas Dictionary',
                      ['Sheet / Module', 'Item / Field Name', 'Type', 'Number Digits / Max Limit', 'Exigible (Mandatory)', 'Visible To'],
                      schemas.map((s) => [s.sheet, s.fieldName, s.dataType, s.maxDigitsOrLimit, s.exigible ? 'YES (Exigible)' : 'NO (Optional)', s.visibleTo])
                    )
                  }
                  className="px-2.5 py-1.5 text-xs font-semibold bg-emerald-800 hover:bg-emerald-700 text-white rounded-md flex items-center gap-1"
                >
                  <FileSpreadsheet className="w-3.5 h-3.5" />
                  Excel
                </button>
                <button
                  type="button"
                  onClick={() =>
                    exportTableToPdf(
                      'Admin_Field_Schemas.pdf',
                      'Admin Data Dictionary & Exigible Rules',
                      ['Sheet', 'Field Name', 'Type', 'Digits / Max', 'Exigible', 'Visible To'],
                      schemas.map((s) => [s.sheet, s.fieldName, s.dataType, s.maxDigitsOrLimit, s.exigible ? 'YES' : 'NO', s.visibleTo])
                    )
                  }
                  className="px-2.5 py-1.5 text-xs font-semibold bg-blue-700 hover:bg-blue-600 text-white rounded-md flex items-center gap-1"
                >
                  <Download className="w-3.5 h-3.5" />
                  PDF
                </button>
                <button
                  type="button"
                  disabled={savingSchemas}
                  onClick={() => void handleSaveSchemas()}
                  className="px-4 py-1.5 text-xs font-semibold bg-blue-700 hover:bg-blue-600 rounded-md flex items-center gap-1.5"
                >
                  <Save className="w-3.5 h-3.5" />
                  {savingSchemas ? 'Saving...' : 'Save Rules'}
                </button>
              </div>
            </div>

            <div className="max-h-[480px] overflow-y-auto report-scroll">
              <table className="w-full table-fixed text-left border-collapse text-xs">
                <thead className="sticky top-0 z-10 bg-slate-800 text-slate-100">
                  <tr>
                    <th className="py-2 px-2.5 font-semibold w-[5%]">#</th>
                    <th className="py-2 px-2.5 font-semibold w-[18%]">Sheet / Module</th>
                    <th className="py-2 px-2.5 font-semibold w-[19%]">Item / Field Name</th>
                    <th className="py-2 px-2.5 font-semibold w-[16%]">Type (Chart/Text/Date/Num)</th>
                    <th className="py-2 px-2.5 font-semibold w-[18%]">Digits / Max Limit</th>
                    <th className="py-2 px-2.5 font-semibold w-[8%] text-center">Exigible</th>
                    <th className="py-2 px-2.5 font-semibold w-[12%]">Visible To</th>
                    <th className="py-2 px-2.5 font-semibold w-[4%] text-center">Del</th>
                  </tr>
                </thead>
                <tbody className="divide-y divide-slate-200">
                  {schemas.map((s, idx) => {
                    const fieldOptions = MODULE_FIELDS_MAP[s.sheet] || [];
                    return (
                    <tr key={s.id} className="hover:bg-slate-50">
                      <td className="py-1.5 px-2.5 font-mono text-slate-500">{idx + 1}</td>
                      <td className="py-1.5 px-2">
                        <select
                          value={s.sheet}
                          onChange={(e) => {
                            const nextSheet = e.target.value;
                            const nextFields = MODULE_FIELDS_MAP[nextSheet] || [];
                            setSchemas((prev) =>
                              prev.map((r, i) =>
                                i === idx
                                  ? {
                                      ...r,
                                      sheet: nextSheet,
                                      fieldName: nextFields.includes(r.fieldName) ? r.fieldName : (nextFields[0] || r.fieldName),
                                    }
                                  : r
                              )
                            );
                          }}
                          className="w-full px-2 py-1 border border-slate-300 rounded bg-white font-semibold"
                        >
                          {ALL_SHEET_MODULES.map((m) => (
                            <option key={m} value={m}>{m}</option>
                          ))}
                          {s.sheet && !ALL_SHEET_MODULES.includes(s.sheet) && (
                            <option value={s.sheet}>{s.sheet}</option>
                          )}
                        </select>
                      </td>
                      <td className="py-1.5 px-2">
                        <select
                          value={s.fieldName}
                          onChange={(e) =>
                            setSchemas((prev) => prev.map((r, i) => (i === idx ? { ...r, fieldName: e.target.value } : r)))
                          }
                          className="w-full px-2 py-1 border border-slate-300 rounded bg-white font-semibold"
                        >
                          <option value="">Select Item / Field...</option>
                          {fieldOptions.map((f) => (
                            <option key={f} value={f}>{f}</option>
                          ))}
                          {s.fieldName && !fieldOptions.includes(s.fieldName) && (
                            <option value={s.fieldName}>{s.fieldName}</option>
                          )}
                        </select>
                      </td>
                      <td className="py-1.5 px-2">
                        <select
                          value={s.dataType}
                          onChange={(e) =>
                            setSchemas((prev) =>
                              prev.map((r, i) => (i === idx ? { ...r, dataType: e.target.value as FieldDataType } : r))
                            )
                          }
                          className="w-full px-2 py-1 border border-slate-300 rounded bg-white"
                        >
                          <option value="Text">Text</option>
                          <option value="Chart / Lookup">Chart / Lookup</option>
                          <option value="Date">Date</option>
                          <option value="Number / Amount">Number / Amount</option>
                          <option value="PDF / File">PDF / File</option>
                        </select>
                      </td>
                      <td className="py-1.5 px-2">
                        <select
                          value={s.maxDigitsOrLimit}
                          onChange={(e) =>
                            setSchemas((prev) =>
                              prev.map((r, i) => (i === idx ? { ...r, maxDigitsOrLimit: e.target.value } : r))
                            )
                          }
                          className="w-full px-2 py-1 font-mono border border-slate-300 rounded bg-white"
                        >
                          {FIELD_LIMIT_PRESETS.map((p) => (
                            <option key={p} value={p}>{p}</option>
                          ))}
                          {s.maxDigitsOrLimit && !FIELD_LIMIT_PRESETS.includes(s.maxDigitsOrLimit) && (
                            <option value={s.maxDigitsOrLimit}>{s.maxDigitsOrLimit}</option>
                          )}
                        </select>
                      </td>
                      <td className="py-1.5 px-2">
                        <select
                          value={s.exigible ? 'YES' : 'NO'}
                          onChange={(e) =>
                            setSchemas((prev) =>
                              prev.map((r, i) => (i === idx ? { ...r, exigible: e.target.value === 'YES' } : r))
                            )
                          }
                          className={`w-full px-1.5 py-1 font-bold border rounded ${
                            s.exigible ? 'bg-emerald-50 text-emerald-900 border-emerald-400' : 'bg-slate-50 text-slate-600 border-slate-300'
                          }`}
                        >
                          <option value="YES">YES</option>
                          <option value="NO">NO</option>
                        </select>
                      </td>
                      <td className="py-1.5 px-2">
                        <select
                          value={s.visibleTo}
                          onChange={(e) =>
                            setSchemas((prev) =>
                              prev.map((r, i) => (i === idx ? { ...r, visibleTo: e.target.value } : r))
                            )
                          }
                          className="w-full px-2 py-1 border border-slate-300 rounded bg-white"
                        >
                          {visibleToOptions.map((opt) => (
                            <option key={opt} value={opt}>{opt}</option>
                          ))}
                          {s.visibleTo && !visibleToOptions.includes(s.visibleTo) && (
                            <option value={s.visibleTo}>{s.visibleTo}</option>
                          )}
                        </select>
                      </td>
                      <td className="py-1.5 px-2 text-center">
                        <button
                          type="button"
                          onClick={() => setSchemas((prev) => prev.filter((_, i) => i !== idx))}
                          className="p-1 text-slate-400 hover:text-red-700"
                        >
                          <Trash2 className="w-3.5 h-3.5" />
                        </button>
                      </td>
                    </tr>
                    );
                  })}
                </tbody>
              </table>
            </div>
          </div>
        </div>
      )}

      {/* TAB 3: GROUP LOGO, COMPANY LOGO & TRANSPORT IMAGES (AIR / MARITIME / TERRE) */}
      {tab === 'brand' && (
        <div className="space-y-5">
          <form onSubmit={handleSaveBrandText} className="bg-white border border-slate-200 rounded-lg p-5 space-y-4">
            <div className="flex items-center justify-between border-b border-slate-200 pb-2">
              <div className="flex items-center gap-2 text-sm font-bold text-slate-900">
                <ImageIcon className="w-4 h-4 text-blue-800" />
                Group Logo, Company Identity &amp; Help Transport Showcase Settings
              </div>
              <button
                type="submit"
                disabled={savingBrand}
                className="px-4 py-1.5 bg-blue-800 hover:bg-blue-900 text-white text-xs font-semibold rounded-md flex items-center gap-1.5"
              >
                <Save className="w-3.5 h-3.5" />
                {savingBrand ? 'Saving...' : 'Save Identity'}
              </button>
            </div>
            <div className="grid grid-cols-1 md:grid-cols-3 gap-4 text-xs">
              <div>
                <label className="block font-semibold text-slate-700 mb-1">Group Name (All Pages Header)</label>
                <input
                  type="text"
                  value={groupName}
                  onChange={(e) => setGroupName(e.target.value)}
                  className="w-full px-3 py-1.5 border border-slate-300 rounded-md"
                />
              </div>
              <div>
                <label className="block font-semibold text-slate-700 mb-1">Company Name (Animated Topbar)</label>
                <input
                  type="text"
                  value={companyName}
                  onChange={(e) => setCompanyName(e.target.value)}
                  className="w-full px-3 py-1.5 border border-slate-300 rounded-md"
                />
              </div>
              <div>
                <label className="block font-semibold text-slate-700 mb-1">Showcase Tagline (Help Modal)</label>
                <input
                  type="text"
                  value={tagline}
                  onChange={(e) => setTagline(e.target.value)}
                  className="w-full px-3 py-1.5 border border-slate-300 rounded-md"
                />
              </div>
            </div>
          </form>

          <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-3 xl:grid-cols-5 gap-4">
            {[
              {
                slot: 'group_logo' as const,
                title: 'Group Logo (All Pages)',
                desc: 'Displayed across Login, Topbar, Sidebar & All Pages',
                url: workbook.brandConfig?.groupLogoUrl,
              },
              {
                slot: 'logo' as const,
                title: 'Animated Company Logo',
                desc: 'Floats in the top bar & Help banner',
                url: workbook.brandConfig?.logoUrl,
              },
              {
                slot: 'air' as const,
                title: '1. Air Freight Photo',
                desc: 'Shown in Help (?) Transport Showcase',
                url: workbook.brandConfig?.airImageUrl,
              },
              {
                slot: 'maritime' as const,
                title: '2. Maritime Freight Photo',
                desc: 'Shown in Help (?) Transport Showcase',
                url: workbook.brandConfig?.maritimeImageUrl,
              },
              {
                slot: 'terre' as const,
                title: '3. Land / Terre Freight Photo',
                desc: 'Shown in Help (?) Transport Showcase',
                url: workbook.brandConfig?.terreImageUrl,
              },
            ].map((card) => (
              <div key={card.slot} className="bg-white border border-slate-200 rounded-lg overflow-hidden flex flex-col">
                <div className="h-40 bg-slate-900 flex items-center justify-center overflow-hidden p-2">
                  {card.url ? (
                    <img
                      src={card.url}
                      alt={card.title}
                      referrerPolicy="no-referrer"
                      className={`w-full h-full ${
                        card.slot === 'logo'
                          ? 'object-contain bg-white rounded p-2 animate-logo-float'
                          : card.slot === 'group_logo'
                            ? 'object-contain bg-white rounded p-2'
                            : 'object-cover rounded'
                      }`}
                    />
                  ) : (
                    <span className="text-xs text-slate-400">Default Vector Emblem</span>
                  )}
                </div>
                <div className="p-3.5 space-y-2 flex-1 flex flex-col justify-between">
                  <div>
                    <div className="text-xs font-bold text-slate-900">{card.title}</div>
                    <div className="text-[11px] text-slate-500">{card.desc}</div>
                  </div>
                  <label className="w-full px-3 py-2 bg-slate-900 hover:bg-blue-900 text-white text-xs font-semibold rounded-md cursor-pointer inline-flex items-center justify-center gap-1.5">
                    <Upload className="w-3.5 h-3.5" />
                    {uploadingSlot === card.slot ? 'Uploading...' : 'Browse & Save'}
                    <input
                      type="file"
                      accept="image/png,image/jpeg,image/webp,image/gif"
                      className="hidden"
                      onChange={(e) => {
                        const f = e.target.files?.[0];
                        void handleUploadBrandAsset(card.slot, f);
                        e.target.value = '';
                      }}
                    />
                  </label>
                </div>
              </div>
            ))}
          </div>
        </div>
      )}

      {/* TAB 4: SLA RULES & 60 CORPORATE EXAMPLES */}
      {tab === 'sla' && (
        <div className="grid grid-cols-1 lg:grid-cols-2 gap-6">
          <form onSubmit={handleSaveSla} className="bg-white border border-slate-200 rounded-lg p-5 space-y-4">
            <div className="flex items-center gap-2 pb-2 border-b border-slate-200">
              <Clock className="w-4 h-4 text-blue-800" />
              <h3 className="text-sm font-bold text-slate-900">SLA Warning &amp; Critical Thresholds (Admin Only)</h3>
            </div>
            <div className="grid grid-cols-2 gap-3 text-xs">
              <div>
                <label className="block font-semibold text-amber-800 mb-1">Query Warning (Days)</label>
                <input
                  type="number"
                  min={1}
                  value={qWarn}
                  onChange={(e) => setQWarn(Number(e.target.value))}
                  className="w-full px-3 py-1.5 font-mono border border-slate-300 rounded-md"
                />
              </div>
              <div>
                <label className="block font-semibold text-red-800 mb-1">Query Critical (Days)</label>
                <input
                  type="number"
                  min={2}
                  value={qCrit}
                  onChange={(e) => setQCrit(Number(e.target.value))}
                  className="w-full px-3 py-1.5 font-mono border border-slate-300 rounded-md"
                />
              </div>
              <div>
                <label className="block font-semibold text-amber-800 mb-1">Draft Warning (Days)</label>
                <input
                  type="number"
                  min={1}
                  value={dWarn}
                  onChange={(e) => setDWarn(Number(e.target.value))}
                  className="w-full px-3 py-1.5 font-mono border border-slate-300 rounded-md"
                />
              </div>
              <div>
                <label className="block font-semibold text-red-800 mb-1">Draft Critical (Days)</label>
                <input
                  type="number"
                  min={2}
                  value={dCrit}
                  onChange={(e) => setDCrit(Number(e.target.value))}
                  className="w-full px-3 py-1.5 font-mono border border-slate-300 rounded-md"
                />
              </div>
            </div>
            <button
              type="submit"
              disabled={savingSla}
              className="px-4 py-2 bg-blue-800 hover:bg-blue-900 text-white text-xs font-semibold rounded-md inline-flex items-center gap-1.5"
            >
              <Save className="w-3.5 h-3.5" />
              {savingSla ? 'Saving...' : 'Save SLA Parameters'}
            </button>
          </form>

          <div className="bg-white border border-slate-200 rounded-lg p-5 space-y-4">
            <div className="flex items-center gap-2 pb-2 border-b border-slate-200">
              <Database className="w-4 h-4 text-blue-800" />
              <h3 className="text-sm font-bold text-slate-900">60 Corporate Examples Dataset</h3>
            </div>
            <p className="text-xs text-slate-600 leading-relaxed">
              Populates 25 Draft Invoices and 35 Query Lines (60 examples total across IE, UK, and EFS) with varied aging durations (0–19 days) and realistic comments so SLA warnings and reports can be tested end-to-end.
            </p>
            <div className="p-3 bg-slate-50 border border-slate-200 rounded text-xs font-mono text-slate-700">
              Current Dataset: {workbook.drafts.length} Drafts · {workbook.queries.length} Query Lines · {workbook.sqlStagingSource.length} SQL Staging Rows
            </div>
            <button
              type="button"
              disabled={seeding}
              onClick={() => void handleSeed60Samples()}
              className="px-4 py-2 bg-slate-900 hover:bg-blue-900 text-white text-xs font-semibold rounded-md"
            >
              {seeding ? 'Loading 60 Examples...' : 'Load / Reset 60 Corporate Examples'}
            </button>
          </div>
        </div>
      )}

      {/* TAB 4B: ADMIN WORKFLOW RULES (START/END & POST-ADD VIEW) + .MDB DATABASE EXPORT & IMPORT */}
      {tab === 'database' && (
        <div className="grid grid-cols-1 lg:grid-cols-2 gap-6">
          <form onSubmit={handleSaveBehavior} className="bg-white border border-slate-200 rounded-lg p-5 space-y-4">
            <div className="flex items-center gap-2 pb-2 border-b border-slate-200">
              <ListChecks className="w-4 h-4 text-blue-800" />
              <h3 className="text-sm font-bold text-slate-900">
                New Item Insertion Order &amp; Screen Routing (Admin Rules)
              </h3>
            </div>
            <p className="text-xs text-slate-600 leading-relaxed">
              Decide whether newly registered Drafts and Queries are added at the start (top) or end (bottom) of lists, and which screen opens immediately after saving.
            </p>
            <div className="grid grid-cols-1 sm:grid-cols-2 gap-4 text-xs">
              <div>
                <label className="block font-semibold text-slate-800 mb-1">
                  New Item Insertion Position
                </label>
                <select
                  value={newItemPosition}
                  onChange={(e) => setNewItemPosition(e.target.value as 'start' | 'end')}
                  className="w-full px-3 py-2 border border-slate-300 rounded-md bg-white font-semibold"
                >
                  <option value="start">Start of List (Top / First)</option>
                  <option value="end">End of List (Bottom / Append)</option>
                </select>
              </div>
              <div>
                <label className="block font-semibold text-slate-800 mb-1">
                  View Opened After Add
                </label>
                <select
                  value={postAddTargetScreen}
                  onChange={(e) =>
                    setPostAddTargetScreen(
                      e.target.value as 'stay' | 'dashboard' | 'query_followup' | 'draft' | 'request_followup'
                    )
                  }
                  className="w-full px-3 py-2 border border-slate-300 rounded-md bg-white font-semibold"
                >
                  <option value="stay">Stay on Current Screen</option>
                  <option value="dashboard">Return to Dashboard</option>
                  <option value="query_followup">Open Query Follow-up</option>
                  <option value="request_followup">Open Request View &amp; Follow-up</option>
                  <option value="draft">Open Draft Invoices</option>
                </select>
              </div>
            </div>
            <button
              type="submit"
              disabled={savingBehavior}
              className="px-4 py-2 bg-blue-800 hover:bg-blue-900 text-white text-xs font-semibold rounded-md inline-flex items-center gap-1.5"
            >
              <Save className="w-3.5 h-3.5" />
              {savingBehavior ? 'Saving Rule...' : 'Save Workflow Rule'}
            </button>
          </form>

          <div className="bg-white border border-slate-200 rounded-lg p-5 space-y-4">
            <div className="flex items-center gap-2 pb-2 border-b border-slate-200">
              <Database className="w-4 h-4 text-blue-800" />
              <h3 className="text-sm font-bold text-slate-900">
                Microsoft Access (.mdb) Direct Database Export, Archive &amp; Import
              </h3>
            </div>
            <p className="text-xs text-slate-600 leading-relaxed">
              Export an authentic Jet 4.0 <code className="font-mono">.mdb</code> database containing all 21 FinLedger tables directly, download the full archive with PDFs, or upload a <code className="font-mono">.mdb</code> / <code className="font-mono">.json</code> file.
            </p>
            <div className="p-3 bg-slate-50 border border-slate-200 rounded text-xs font-mono text-slate-700">
              Live Store: {workbook.drafts.length} Drafts · {workbook.queries.length} Queries · {(workbook.requests || []).length} Requests · {workbook.suppliers.length} Suppliers · {workbook.companies.length} Companies
            </div>
            <div className="flex flex-wrap gap-2">
              <button
                type="button"
                disabled={exportingDirectMdb}
                onClick={() => void handleExportDirectMdb()}
                className="px-4 py-2 bg-emerald-700 hover:bg-emerald-800 text-white text-xs font-semibold rounded-md inline-flex items-center gap-1.5"
              >
                <Download className="w-3.5 h-3.5" />
                {exportingDirectMdb ? 'Building .MDB...' : 'Save .MDB File (All 21 Tables)'}
              </button>
              <button
                type="button"
                disabled={exportingMdb}
                onClick={() => void handleExportMdbArchive()}
                className="px-4 py-2 bg-slate-900 hover:bg-blue-900 text-white text-xs font-semibold rounded-md inline-flex items-center gap-1.5"
              >
                <Download className="w-3.5 h-3.5" />
                {exportingMdb ? 'Packaging...' : 'Save .MDB + PDFs Archive (.zip)'}
              </button>
              <label className="px-4 py-2 bg-blue-800 hover:bg-blue-900 text-white text-xs font-semibold rounded-md cursor-pointer inline-flex items-center gap-1.5">
                <Upload className="w-3.5 h-3.5" />
                {importingMdb ? 'Importing...' : 'Upload .MDB / .JSON Database'}
                <input
                  type="file"
                  accept=".mdb,.json"
                  className="hidden"
                  onChange={(e) => {
                    const f = e.target.files?.[0];
                    void handleImportMdbOrJson(f);
                    e.target.value = '';
                  }}
                />
              </label>
            </div>
          </div>

          {/* Backup List Selector & Quick Restore */}
          <div className="bg-white border border-slate-200 rounded-lg p-5 space-y-4">
            <div className="flex items-center justify-between gap-2 pb-2 border-b border-slate-200">
              <div className="flex items-center gap-2">
                <Database className="w-4 h-4 text-blue-800" />
                <h3 className="text-sm font-bold text-slate-900">
                  Select Backup from List &amp; Restore Active Dataset
                </h3>
              </div>
              <span className="text-[11px] font-mono text-slate-500">
                {(workbook.savedSnapshots || []).length} backup(s)
              </span>
            </div>
            <p className="text-xs text-slate-600 leading-relaxed">
              Save a dated backup snapshot before clearing active records, or select any stored backup from the list below to restore it immediately as the active dataset.
            </p>
            <div className="space-y-2">
              <label className="block text-xs font-semibold text-slate-800">
                Stored Backup Snapshots List
              </label>
              <select
                value={selectedBackupId}
                onChange={(e) => setSelectedBackupId(e.target.value)}
                className="w-full px-3 py-2 border border-slate-300 rounded-md bg-white text-xs font-semibold text-slate-800"
              >
                {(workbook.savedSnapshots || []).length === 0 ? (
                  <option value="">No backups stored yet</option>
                ) : (
                  (workbook.savedSnapshots || []).map((s) => (
                    <option key={s.id} value={s.id}>
                      {s.name} · {s.dateTag} ({s.summary}){s.id === workbook.activeSnapshotId ? ' [Active]' : ''}
                    </option>
                  ))
                )}
              </select>
            </div>
            <div className="flex flex-wrap gap-2">
              <button
                type="button"
                disabled={creatingBackup}
                onClick={() => void handleCreateBackupNow()}
                className="px-4 py-2 bg-slate-900 hover:bg-blue-900 text-white text-xs font-semibold rounded-md inline-flex items-center gap-1.5"
              >
                <Save className="w-3.5 h-3.5" />
                {creatingBackup ? 'Saving Backup...' : 'Create Backup Now'}
              </button>
              <button
                type="button"
                disabled={!selectedBackupId || restoringBackup}
                onClick={() => void handleRestoreSelectedBackup()}
                className="px-4 py-2 bg-blue-800 hover:bg-blue-900 disabled:bg-slate-400 text-white text-xs font-semibold rounded-md inline-flex items-center gap-1.5"
              >
                <CheckCircle2 className="w-3.5 h-3.5" />
                {restoringBackup ? 'Restoring...' : 'Restore Selected Backup'}
              </button>
              {onOpenSnapshotVault && (
                <button
                  type="button"
                  onClick={onOpenSnapshotVault}
                  className="px-3 py-2 bg-white hover:bg-slate-50 text-slate-800 border border-slate-300 text-xs font-semibold rounded-md inline-flex items-center gap-1.5"
                >
                  Open Vault ({(workbook.savedSnapshots || []).length})
                </button>
              )}
            </div>
          </div>

          {/* Delete All Active Data Card */}
          <div className="bg-red-50/40 border border-red-200 rounded-lg p-5 space-y-4">
            <div className="flex items-center gap-2 pb-2 border-b border-red-200">
              <Trash2 className="w-4 h-4 text-red-700" />
              <h3 className="text-sm font-bold text-red-950">
                Delete All Active Operational Data
              </h3>
            </div>
            <p className="text-xs text-slate-700 leading-relaxed">
              Clears all active Drafts, Queries, Requests, Unposted/Identification rows, EDI logs, and Executive Decisions to start fresh. Stored Backup Snapshots and the 5 authorized user accounts are never deleted.
            </p>
            <label className="flex items-center gap-2 text-xs font-semibold text-slate-800 cursor-pointer">
              <input
                type="checkbox"
                checked={clearIncludeMaster}
                onChange={(e) => setClearIncludeMaster(e.target.checked)}
              />
              Also clear Suppliers &amp; Responsible directories
            </label>
            {!confirmClearActive ? (
              <button
                type="button"
                onClick={() => setConfirmClearActive(true)}
                className="px-4 py-2 bg-red-700 hover:bg-red-800 text-white text-xs font-semibold rounded-md inline-flex items-center gap-1.5"
              >
                <Trash2 className="w-3.5 h-3.5" />
                Delete All Active Data...
              </button>
            ) : (
              <div className="p-3 bg-white border border-red-300 rounded-md space-y-2.5">
                <p className="text-xs font-bold text-red-800">
                  Confirm wipe of {workbook.drafts.length} Drafts, {workbook.queries.length} Queries, {(workbook.requests || []).length} Requests, and SQL/EDI staging data?
                </p>
                <div className="flex flex-wrap gap-2">
                  <button
                    type="button"
                    disabled={clearingActive}
                    onClick={() => void handleClearActiveData()}
                    className="px-4 py-1.5 bg-red-700 hover:bg-red-800 text-white text-xs font-semibold rounded"
                  >
                    {clearingActive ? 'Deleting Active Data...' : 'Yes, Delete Active Data'}
                  </button>
                  <button
                    type="button"
                    disabled={clearingActive}
                    onClick={() => setConfirmClearActive(false)}
                    className="px-3 py-1.5 bg-slate-100 hover:bg-slate-200 text-slate-800 text-xs font-semibold rounded"
                  >
                    Cancel
                  </button>
                </div>
              </div>
            )}
          </div>
        </div>
      )}

      {/* TAB 5: FOLDER & DIRECT HTML */}
      {tab === 'bundle' && (
        <div className="grid grid-cols-1 md:grid-cols-2 gap-6">
          <div className="bg-white border border-slate-200 rounded-lg p-5 space-y-3">
            <div className="flex items-center gap-2 text-slate-900 font-bold text-sm">
              <FolderSync className="w-4 h-4 text-blue-800" />
              Admin Local Folder Binding &amp; Original Path Persistence
            </div>
            <p className="text-xs text-slate-600 leading-relaxed">
              Visible only to Administrators. Link a workstation directory so every PDF invoice (Draft &amp; Query), workbook JSON, and updated HTML file save directly in place without creating duplicate copies.
            </p>
            <div className="p-3 bg-slate-50 border border-slate-200 rounded text-xs font-mono text-slate-700 space-y-1">
              <div>{localFolder ? `Connected Folder: ${localFolder.name}/` : 'No local folder linked yet.'}</div>
              <div>{activeHtmlHandle ? `Active HTML Target: ${activeHtmlHandle.name}` : 'No direct active .html file handle bound yet.'}</div>
            </div>
            {supportsFileSystemAccess() ? (
              <div className="flex flex-wrap gap-2">
                <button
                  type="button"
                  onClick={() => void onBindLocalFolder()}
                  className="px-4 py-2 bg-slate-900 hover:bg-blue-900 text-white text-xs font-semibold rounded-md"
                >
                  {localFolder ? 'Change Local Folder' : 'Link Local Folder'}
                </button>
                <button
                  type="button"
                  onClick={() => void onBindActiveHtml()}
                  className="px-4 py-2 bg-blue-800 hover:bg-blue-900 text-white text-xs font-semibold rounded-md inline-flex items-center gap-1.5"
                >
                  <FileCheck2 className="w-3.5 h-3.5" />
                  {activeHtmlHandle ? `Re-bind ${activeHtmlHandle.name}` : 'Bind Active HTML File'}
                </button>
                <button
                  type="button"
                  onClick={() => void handleSaveJsonToFolder()}
                  className="px-4 py-2 bg-white hover:bg-slate-50 text-slate-800 border border-slate-300 text-xs font-semibold rounded-md"
                >
                  Save Workbook JSON
                </button>
              </div>
            ) : (
              <p className="text-xs text-amber-700">Direct folder &amp; file handles require Chrome or Edge.</p>
            )}
          </div>

          <div className="bg-white border border-slate-200 rounded-lg p-5 space-y-3">
            <div className="flex items-center gap-2 text-slate-900 font-bold text-sm">
              <Download className="w-4 h-4 text-blue-800" />
              Direct Active HTML Save &amp; Full Project ZIP
            </div>
            <p className="text-xs text-slate-600 leading-relaxed">
              Save the entire {ALL_SCREENS.length}-module standalone HTML directly into your bound active HTML file or linked folder (overwriting cleanly in place), or download the full React + Express source code ZIP.
            </p>
            <div className="flex flex-wrap gap-2">
              <button
                type="button"
                onClick={() => void onSaveDirectHtml()}
                className="px-4 py-2 bg-blue-800 hover:bg-blue-900 text-white text-xs font-semibold rounded-md inline-flex items-center gap-2"
                title={
                  activeHtmlHandle
                    ? `Overwrite ${activeHtmlHandle.name} Directly (auto-dated)`
                    : localFolder
                      ? `Save dated HTML in ${localFolder.name}/`
                      : 'Save dated standalone HTML file'
                }
              >
                <Save className="w-4 h-4" />
                Save
              </button>
              <button
                type="button"
                onClick={async () => {
                  const token = api.getToken();
                  const res = await fetch(api.resolveUrl('/api/export/zip'), {
                    headers: token ? { Authorization: `Bearer ${token}` } : {},
                  });
                  if (!res.ok) return;
                  const blob = await res.blob();
                  const url = URL.createObjectURL(blob);
                  const a = document.createElement('a');
                  a.href = url;
                  a.download = 'FinLedger_Full_Project.zip';
                  document.body.appendChild(a);
                  a.click();
                  document.body.removeChild(a);
                  URL.revokeObjectURL(url);
                }}
                className="px-4 py-2 bg-slate-900 hover:bg-blue-900 text-white text-xs font-semibold rounded-md inline-flex items-center gap-2"
              >
                <Download className="w-4 h-4" />
                Download Full Project ZIP
              </button>
              <button
                type="button"
                onClick={async () => {
                  const token = api.getToken();
                  const res = await fetch(api.resolveUrl('/api/export/data-zip'), {
                    headers: token ? { Authorization: `Bearer ${token}` } : {},
                  });
                  if (!res.ok) return;
                  const blob = await res.blob();
                  const url = URL.createObjectURL(blob);
                  const a = document.createElement('a');
                  a.href = url;
                  a.download = `FinLedger_All_Files_And_Tables_${new Date().toISOString().slice(0, 10)}.zip`;
                  document.body.appendChild(a);
                  a.click();
                  document.body.removeChild(a);
                  URL.revokeObjectURL(url);
                }}
                className="px-4 py-2 bg-emerald-800 hover:bg-emerald-900 text-white text-xs font-semibold rounded-md inline-flex items-center gap-2"
              >
                <Download className="w-4 h-4" />
                Export All Files &amp; Tables (ZIP)
              </button>
              <ImportDataJournalControl
                onWorkbookReplaced={onWorkbookReplaced}
                onNotice={(m) => setUserMsg(m)}
                onError={(m) => setUserErr(m)}
              />
            </div>
          </div>
        </div>
      )}

      {/* TAB 6: VBA MODULES */}
      {tab === 'vba' && (
        <div className="grid grid-cols-1 lg:grid-cols-4 gap-5">
          <div className="bg-white border border-slate-200 rounded-lg overflow-hidden">
            <div className="bg-slate-100 px-4 py-2.5 border-b border-slate-200 text-xs font-bold text-slate-900">
              Excel VBA Modules
            </div>
            <div className="divide-y divide-slate-200">
              {VBA_MODULES.map((m) => (
                <button
                  key={m.id}
                  type="button"
                  onClick={() => setActiveVbaId(m.id)}
                  className={`w-full text-left px-4 py-2.5 text-xs transition-colors ${
                    activeVbaId === m.id
                      ? 'bg-blue-50 text-blue-900 font-semibold'
                      : 'text-slate-700 hover:bg-slate-50'
                  }`}
                >
                  <div>{m.moduleName}</div>
                  <div className="text-[11px] text-slate-500 truncate">{m.title}</div>
                </button>
              ))}
            </div>
          </div>

          <div className="lg:col-span-3 bg-white border border-slate-200 rounded-lg overflow-hidden flex flex-col">
            <div className="bg-slate-900 text-white px-5 py-3 flex items-center justify-between gap-3">
              <div className="flex items-center gap-2 min-w-0">
                <Code2 className="w-4 h-4 text-blue-400 shrink-0" />
                <div className="min-w-0">
                  <div className="text-xs font-semibold truncate">{activeModule.title}</div>
                  <div className="text-[11px] text-slate-400 truncate">{activeModule.description}</div>
                </div>
              </div>
              <button
                type="button"
                onClick={async () => {
                  await navigator.clipboard.writeText(activeModule.code);
                  setCopiedId(activeModule.id);
                  setTimeout(() => setCopiedId(null), 2000);
                }}
                className="px-3 py-1.5 text-xs font-semibold bg-blue-700 hover:bg-blue-600 rounded-md flex items-center gap-1.5 shrink-0"
              >
                <Copy className="w-3.5 h-3.5" />
                {copiedId === activeModule.id ? 'Copied!' : 'Copy VBA'}
              </button>
            </div>
            <pre className="p-4 bg-slate-950 text-slate-100 font-mono text-xs overflow-auto max-h-[540px] leading-relaxed">
              {activeModule.code}
            </pre>
          </div>
        </div>
      )}
    </div>
  );
};
