import React, { useEffect, useMemo, useRef, useState } from 'react';
import {
  AlertCircle,
  ArrowLeft,
  CheckCircle2,
  Download,
  FileSpreadsheet,
  FileText,
  RotateCcw,
  Save,
  Search,
  Trash2,
  Upload,
} from 'lucide-react';
import type { DraftRecord, UserAccount, WorkbookData } from '../types';
import { api } from '../utils/api';
import { exportTableToCsv, type LocalFolderHandle } from '../utils/localFolderSync';
import { formatDraftPdfFileName } from '../utils/pdfNaming';
import { getDraftSlaLevel, getSlaRowClass, getSlaTextClass } from '../utils/slaHelpers';
import { exportTableToExcel, exportTableToPdf, parseUploadedTableFile } from '../utils/tableExports';
import {
  findDuplicateInvoiceForSupplier,
  hasActiveTextSelection,
  validateStatusTransition,
} from '../utils/validation';
import { BasketFilePicker } from './BasketFilePicker';
import { PaperIdentificationDossier } from './PaperIdentificationDossier';
import { SupplierAZSelect } from './SupplierAZSelect';

interface DraftViewProps {
  workbook: WorkbookData;
  user?: UserAccount;
  localFolder: LocalFolderHandle | null;
  externalSearch?: string;
  focusedDraftId?: string;
  externalPdfDrop?: { seq: number; pdfId: string; fileName: string; path: string } | null;
  onDraftAdded: (draft: DraftRecord) => void;
  onDraftUpdated?: (draft: DraftRecord) => void;
  onDraftDeleted?: (id: string) => void;
  onWorkbookReplaced?: (wb: WorkbookData) => void;
  onReturnToDashboard?: () => void;
  onPreviewPdf: (title: string, directPath: string, pdfId?: string) => void;
}

export const DraftView: React.FC<DraftViewProps> = ({
  workbook,
  user,
  localFolder,
  externalSearch = '',
  focusedDraftId,
  externalPdfDrop,
  onDraftAdded,
  onDraftUpdated,
  onDraftDeleted,
  onWorkbookReplaced,
  onReturnToDashboard,
  onPreviewPdf,
}) => {
  const isAdmin = !user || user.role === 'admin';
  const canExcel = isAdmin || !user?.viewPermissions || user.viewPermissions.includes('export_excel');
  const canPdf = isAdmin || !user?.viewPermissions || user.viewPermissions.includes('export_pdf');
  const canSplitPdf = isAdmin || !user?.viewPermissions || user.viewPermissions.includes('pdf_split');

  const [company, setCompany] = useState('');
  const [supplier, setSupplier] = useState('');
  const [invoiceCreditNo, setInvoiceCreditNo] = useState('');
  const [refAZ, setRefAZ] = useState('');
  const [amount, setAmount] = useState('');
  const [jobNumber, setJobNumber] = useState('');
  const [comment, setComment] = useState('');
  const [directLink, setDirectLink] = useState('');
  const [pdfId, setPdfId] = useState<string | undefined>(undefined);
  const [pdfFileName, setPdfFileName] = useState<string | undefined>(undefined);
  const [selectedBasketId, setSelectedBasketId] = useState<string | undefined>(undefined);

  const [saving, setSaving] = useState(false);
  const [error, setError] = useState('');
  const [successMsg, setSuccessMsg] = useState('');
  const [tableFilter, setTableFilter] = useState('');
  const [selectedDraft, setSelectedDraft] = useState<DraftRecord | null>(
    workbook.drafts[0] || null
  );
  const dossierRef = useRef<HTMLDivElement | null>(null);

  useEffect(() => {
    if (!externalPdfDrop) return;
    setPdfId(externalPdfDrop.pdfId);
    setPdfFileName(externalPdfDrop.fileName);
    setDirectLink(externalPdfDrop.path);
  }, [externalPdfDrop]);

  useEffect(() => {
    if (!focusedDraftId) return;
    const found = workbook.drafts.find(
      (d) => d.id === focusedDraftId || d.refAZ === focusedDraftId
    );
    if (found) {
      setSelectedDraft(found);
      window.setTimeout(() => {
        dossierRef.current?.scrollIntoView({ behavior: 'smooth', block: 'start' });
      }, 80);
    }
  }, [focusedDraftId, workbook.drafts]);

  useEffect(() => {
    if (!selectedDraft) return;
    const fresh = workbook.drafts.find((d) => d.id === selectedDraft.id);
    if (fresh) setSelectedDraft(fresh);
  }, [workbook.drafts, selectedDraft]);

  const availableSuppliers = useMemo(() => {
    if (!company) return workbook.suppliers;
    return workbook.suppliers.filter((s) => s.company === company);
  }, [workbook.suppliers, company]);

  const effectiveFilter = (externalSearch.trim() || tableFilter.trim()).toLowerCase();

  const filteredDrafts = useMemo(() => {
    if (!effectiveFilter) return workbook.drafts;
    return workbook.drafts.filter((d) =>
      `${d.company} ${d.supplier} ${d.invoiceCreditNo} ${d.refAZ} ${d.jobNumber || ''} ${d.statut || ''} ${d.comment || ''} ${d.directLink} ${d.pdfFileName || ''} ${d.createdBy}`
        .toLowerCase()
        .includes(effectiveFilter)
    );
  }, [workbook.drafts, effectiveFilter]);

  const selectedIndex = useMemo(() => {
    if (!selectedDraft) return -1;
    return filteredDrafts.findIndex((d) => d.id === selectedDraft.id);
  }, [filteredDrafts, selectedDraft]);

  const handlePrevDraft = () => {
    if (filteredDrafts.length === 0) return;
    const idx = selectedIndex <= 0 ? filteredDrafts.length - 1 : selectedIndex - 1;
    setSelectedDraft(filteredDrafts[idx]);
  };

  const handleNextDraft = () => {
    if (filteredDrafts.length === 0) return;
    const idx = selectedIndex < 0 || selectedIndex >= filteredDrafts.length - 1 ? 0 : selectedIndex + 1;
    setSelectedDraft(filteredDrafts[idx]);
  };

  const handleClear = () => {
    setCompany('');
    setSupplier('');
    setInvoiceCreditNo('');
    setRefAZ('');
    setAmount('');
    setJobNumber('');
    setComment('');
    setDirectLink('');
    setPdfId(undefined);
    setPdfFileName(undefined);
    setError('');
  };

  const handleSave = async (e: React.FormEvent) => {
    e.preventDefault();
    setError('');
    setSuccessMsg('');

    if (!company || !supplier || !invoiceCreditNo.trim() || !refAZ.trim() || !directLink.trim()) {
      setError('All mandatory fields (Company, Supplier, N° Invoice/Credit, RefAZ, PDF Path) must be completed.');
      return;
    }

    const invDup = findDuplicateInvoiceForSupplier(workbook, supplier, invoiceCreditNo.trim());
    if (invDup.exists) {
      setError(
        `Duplicate prevented: N° Invoice "${invoiceCreditNo.trim()}" already exists for supplier "${supplier}" (${invDup.module} ${invDup.ref}).`
      );
      return;
    }

    setSaving(true);
    try {
      const res = await api.request<{ draft: DraftRecord }>('/api/drafts', {
        method: 'POST',
        body: JSON.stringify({
          company,
          supplier,
          invoiceCreditNo: invoiceCreditNo.trim(),
          refAZ: refAZ.trim(),
          amount: amount ? Number(amount) : undefined,
          jobNumber: jobNumber.trim() || undefined,
          comment: comment.trim() || undefined,
          directLink: directLink.trim(),
          pdfId,
          pdfFileName,
        }),
      });
      if (selectedBasketId) {
        await api.request('/api/basket/assign', {
          method: 'POST',
          body: JSON.stringify({ ids: [selectedBasketId], kind: 'Draft', ref: res.draft.refAZ }),
        });
        setSelectedBasketId(undefined);
      }
      onDraftAdded(res.draft);
      setSelectedDraft(res.draft);
      setSuccessMsg(`Draft invoice registered & file linked from Basket (${res.draft.pdfFileName || res.draft.refAZ}).`);
      handleClear();
    } catch (err) {
      setError(err instanceof Error ? err.message : 'Failed to register draft invoice.');
    } finally {
      setSaving(false);
    }
  };

  const handleDraftStatusChange = async (
    id: string,
    statut: string,
    nextComment?: string,
    nextRefAZ?: string
  ) => {
    setError('');
    const current = workbook.drafts.find((d) => d.id === id);
    const effComment = nextComment !== undefined ? nextComment : (current?.comment || '');
    const effRefAz = nextRefAZ !== undefined ? nextRefAZ : (current?.refAZ || '');
    const errMsg = validateStatusTransition(workbook.statuses, statut, effComment, effRefAz);
    if (errMsg) {
      setError(errMsg);
      if (current) setSelectedDraft(current);
      throw new Error(errMsg);
    }
    const res = await api.request<{ draft: DraftRecord }>(`/api/drafts/${id}/status`, {
      method: 'PATCH',
      body: JSON.stringify({
        statut,
        ...(nextComment !== undefined ? { comment: nextComment } : {}),
        ...(nextRefAZ !== undefined ? { refAZ: nextRefAZ } : {}),
      }),
    });
    setSelectedDraft(res.draft);
    onDraftUpdated?.(res.draft);
  };

  const handleDraftCommentChange = async (id: string, nextComment: string) => {
    const res = await api.request<{ draft: DraftRecord }>(`/api/drafts/${id}/comment`, {
      method: 'PATCH',
      body: JSON.stringify({ comment: nextComment }),
    });
    setSelectedDraft(res.draft);
    onDraftUpdated?.(res.draft);
  };

  const handleAdminDeleteDraft = async (d: DraftRecord) => {
    setError('');
    try {
      await api.request(`/api/drafts/${d.id}`, { method: 'DELETE' });
      onDraftDeleted?.(d.id);
      if (selectedDraft?.id === d.id) setSelectedDraft(null);
      setSuccessMsg(`Deleted draft "${d.refAZ}" from tblDraft.`);
    } catch (e) {
      setError(e instanceof Error ? e.message : 'Failed to delete draft.');
    }
  };

  const handleAdminImportDrafts = async (file: File | undefined) => {
    if (!file) return;
    setError('');
    try {
      const parsed = await parseUploadedTableFile(file);
      if (parsed.rows.length === 0) {
        setError('Imported file contains no valid draft rows.');
        return;
      }
      const res = await api.request<{
        importedCount: number;
        ignoredCount?: number;
        rejectedCount?: number;
        skippedReasons?: string[];
        workbook: WorkbookData;
      }>(
        '/api/admin/import/drafts',
        {
          method: 'POST',
          body: JSON.stringify({ rows: parsed.rows }),
        }
      );
      onWorkbookReplaced?.(res.workbook);
      const ign = res.ignoredCount || 0;
      const rej = res.rejectedCount || 0;
      setSuccessMsg(
        `Drafts import: ${res.importedCount} added, ${ign} duplicate(s) ignored, ${rej} rejected.`
      );
    } catch (e) {
      setError(e instanceof Error ? e.message : 'Import failed.');
    }
  };

  const sla = workbook.slaSettings;

  return (
    <div className="space-y-4">
      {/* Entry Form (Supports Page-Wide PDF Drop) */}
      <form onSubmit={handleSave} className="bg-white border border-slate-200 rounded-lg overflow-hidden">
        <div className="bg-slate-900 text-white px-4 py-2.5 border-b border-slate-800 flex flex-wrap items-center justify-between gap-2">
          <div>
            <h2 className="text-sm font-semibold">Draft Invoice Registration (Sheet: Draft · Table: tblDraft)</h2>
            <p className="text-[11px] text-slate-400">
              Drag &amp; drop a PDF anywhere on this screen · Standardized archival naming &amp; RefAZ duplicate lock
            </p>
          </div>
          <div className="flex items-center gap-2">
            {onReturnToDashboard && (
              <button
                type="button"
                onClick={() => {
                  handleClear();
                  onReturnToDashboard();
                }}
                className="px-3 py-1.5 text-xs font-medium text-slate-200 hover:text-white bg-slate-800 border border-slate-700 rounded-md flex items-center gap-1.5 whitespace-nowrap"
              >
                <ArrowLeft className="w-3.5 h-3.5" />
                Return to Dashboard
              </button>
            )}
            <button
              type="button"
              onClick={handleClear}
              className="px-3 py-1.5 text-xs font-medium text-slate-200 hover:text-white bg-slate-800 border border-slate-700 rounded-md flex items-center gap-1.5 whitespace-nowrap"
            >
              <RotateCcw className="w-3.5 h-3.5" />
              Clear
            </button>
            <button
              type="submit"
              disabled={saving}
              className="px-4 py-1.5 text-xs font-semibold text-white bg-blue-700 hover:bg-blue-600 disabled:opacity-50 rounded-md flex items-center gap-1.5 whitespace-nowrap"
            >
              <Save className="w-3.5 h-3.5" />
              {saving ? 'Saving...' : 'Save Draft'}
            </button>
          </div>
        </div>

        <div className="p-4 space-y-3">
          {error && (
            <div className="flex items-center gap-2 p-2.5 rounded-md bg-red-50 border border-red-200 text-xs text-red-700">
              <AlertCircle className="w-4 h-4 shrink-0" />
              <span>{error}</span>
            </div>
          )}
          {successMsg && (
            <div className="flex items-center gap-2 p-2.5 rounded-md bg-emerald-50 border border-emerald-200 text-xs text-emerald-800">
              <CheckCircle2 className="w-4 h-4 shrink-0" />
              <span>{successMsg}</span>
            </div>
          )}

          <div className="grid grid-cols-1 md:grid-cols-6 gap-3">
            <div>
              <label className="block text-xs font-semibold text-slate-700 mb-1">Company *</label>
              <select
                value={company}
                onChange={(e) => {
                  setCompany(e.target.value);
                  setSupplier('');
                }}
                className="w-full px-2.5 py-1.5 text-xs bg-white border border-slate-300 rounded-md focus:outline-none focus:ring-2 focus:ring-blue-700"
              >
                <option value="">Select Company...</option>
                {workbook.companies.map((c) => (
                  <option key={c.id} value={c.company}>
                    {c.company} ({c.codeAzyra})
                  </option>
                ))}
              </select>
            </div>

            <div className="md:col-span-2">
              <label className="block text-xs font-semibold text-slate-700 mb-1">Supplier (A–Z) *</label>
              <SupplierAZSelect
                suppliers={availableSuppliers}
                value={supplier}
                onChange={setSupplier}
                emptyLabel="Select Supplier..."
              />
            </div>

            <div>
              <label className="block text-xs font-semibold text-slate-700 mb-1">N° Invoice / Credit *</label>
              <input
                type="text"
                value={invoiceCreditNo}
                onChange={(e) => setInvoiceCreditNo(e.target.value)}
                placeholder="e.g. INV-2026-9012"
                className="w-full px-2.5 py-1.5 text-xs font-mono border border-slate-300 rounded-md focus:outline-none focus:ring-2 focus:ring-blue-700"
              />
            </div>

            <div>
              <label className="block text-xs font-semibold text-slate-700 mb-1">RefAZ (Unique Key) *</label>
              <input
                type="text"
                value={refAZ}
                onChange={(e) => setRefAZ(e.target.value)}
                placeholder="e.g. AZ-IE-90450"
                className="w-full px-2.5 py-1.5 text-xs font-mono border border-slate-300 rounded-md focus:outline-none focus:ring-2 focus:ring-blue-700"
              />
            </div>

            <div>
              <label className="block text-xs font-semibold text-slate-700 mb-1">Amount</label>
              <input
                type="number"
                step="0.01"
                value={amount}
                onChange={(e) => setAmount(e.target.value)}
                placeholder="0.00"
                className="w-full px-2.5 py-1.5 text-xs font-mono border border-slate-300 rounded-md focus:outline-none focus:ring-2 focus:ring-blue-700"
              />
            </div>
          </div>

          <div className="grid grid-cols-1 md:grid-cols-6 gap-3">
            <div>
              <label className="block text-xs font-semibold text-slate-700 mb-1">Job Reference</label>
              <input
                type="text"
                value={jobNumber}
                onChange={(e) => setJobNumber(e.target.value)}
                placeholder="JOB-IE-2026-101"
                className="w-full px-2.5 py-1.5 text-xs font-mono border border-slate-300 rounded-md focus:outline-none focus:ring-2 focus:ring-blue-700"
              />
            </div>
            <div className="md:col-span-5">
              <label className="block text-xs font-semibold text-slate-700 mb-1">Audit Note / Verification Comment</label>
              <input
                type="text"
                value={comment}
                onChange={(e) => setComment(e.target.value)}
                placeholder="Operational pre-posting verification note for Draft Identification Dossier..."
                className="w-full px-2.5 py-1.5 text-xs border border-slate-300 rounded-md focus:outline-none focus:ring-2 focus:ring-blue-700"
              />
            </div>
          </div>

          <div className="space-y-1">
            <label className="block text-[11px] font-bold text-slate-700">
              Attachment (Loaded Strictly from Basket)
            </label>
            <BasketFilePicker
              basketFiles={workbook.basketFiles || []}
              company={company}
              supplier={supplier}
              selectedPath={directLink}
              selectedFileName={pdfFileName}
              onSelect={(item) => {
                if (item) {
                  setSelectedBasketId(item.id);
                  setPdfId(item.pdfId);
                  setPdfFileName(item.fileName);
                  setDirectLink(item.storagePath ? `basket/${item.storagePath}` : item.fileName);
                } else {
                  setSelectedBasketId(undefined);
                  setPdfId(undefined);
                  setPdfFileName(undefined);
                  setDirectLink('');
                }
              }}
            />
          </div>
        </div>
      </form>

      {/* Frozen Header Draft Table (tblDraft) */}
      <section className="bg-white border border-slate-200 rounded-lg overflow-hidden">
        <div className="sticky top-0 z-20 bg-slate-100 px-4 py-2 border-b border-slate-200 flex flex-wrap items-center justify-between gap-3">
          <div className="flex items-center gap-3">
            <h3 className="text-xs font-bold text-slate-900">tblDraft Register ({filteredDrafts.length})</h3>
            <div className="relative">
              <Search className="w-3.5 h-3.5 text-slate-400 absolute left-2.5 top-1/2 -translate-y-1/2" />
              <input
                type="text"
                value={tableFilter}
                onChange={(e) => setTableFilter(e.target.value)}
                placeholder="Filter drafts..."
                className="pl-8 pr-3 py-1 text-xs bg-white border border-slate-300 rounded-md w-52 focus:outline-none focus:ring-2 focus:ring-blue-700"
              />
            </div>
          </div>
          <div className="flex flex-wrap items-center gap-2 text-[11px] text-slate-600">
            <span>Select any row to open the full Draft Identification Dossier (← / → swipe)</span>
            <button
              type="button"
              onClick={() =>
                exportTableToCsv(
                  'tblDraft.csv',
                  ['Company', 'Supplier', 'N invoice/credit', 'RefAZ', 'Amount', 'Status', 'Standardized PDF', 'AgeDays'],
                  filteredDrafts.map((d) => [
                    d.company,
                    d.supplier,
                    d.invoiceCreditNo,
                    d.refAZ,
                    d.amount ?? '',
                    d.statut || 'New',
                    d.pdfFileName || d.directLink,
                    getDraftSlaLevel(d.createdAt, sla).days,
                  ])
                )
              }
              className="px-2.5 py-1 text-xs font-semibold text-slate-700 hover:text-slate-900 bg-white border border-slate-300 rounded-md flex items-center gap-1"
            >
              <Download className="w-3.5 h-3.5" />
              CSV
            </button>
            {canExcel && (
              <button
                type="button"
                onClick={() =>
                  exportTableToExcel(
                    'tblDraft.xls',
                    'tblDraft',
                    ['Company', 'Supplier', 'N invoice/credit', 'RefAZ', 'Amount', 'Status', 'AgeDays', 'Standardized PDF', 'Owner'],
                    filteredDrafts.map((d) => [
                      d.company,
                      d.supplier,
                      d.invoiceCreditNo,
                      d.refAZ,
                      d.amount ?? '',
                      d.statut || 'New',
                      getDraftSlaLevel(d.createdAt, sla).days,
                      d.pdfFileName || d.directLink,
                      d.createdBy,
                    ])
                  )
                }
                className="px-2.5 py-1 text-xs font-semibold bg-emerald-800 hover:bg-emerald-700 text-white rounded-md flex items-center gap-1"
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
                    'tblDraft.pdf',
                    'Draft Invoices Register (tblDraft)',
                    ['Company', 'Supplier', 'N Invoice', 'RefAZ', 'Amount', 'Status', 'Age (d)', 'Owner'],
                    filteredDrafts.map((d) => [
                      d.company,
                      d.supplier,
                      d.invoiceCreditNo,
                      d.refAZ,
                      d.amount ? d.amount.toFixed(2) : '-',
                      d.statut || 'New',
                      `${getDraftSlaLevel(d.createdAt, sla).days}d`,
                      d.createdBy,
                    ])
                  )
                }
                className="px-2.5 py-1 text-xs font-semibold bg-blue-700 hover:bg-blue-600 text-white rounded-md flex items-center gap-1"
              >
                <Download className="w-3.5 h-3.5" />
                PDF
              </button>
            )}
            {isAdmin && (
              <label className="px-2.5 py-1 text-xs font-semibold bg-amber-700 hover:bg-amber-600 text-white rounded-md flex items-center gap-1 cursor-pointer">
                <Upload className="w-3.5 h-3.5" />
                Import
                <input
                  type="file"
                  accept=".csv,.xls,.xml,.json"
                  className="hidden"
                  onChange={(e) => {
                    const f = e.target.files?.[0];
                    void handleAdminImportDrafts(f);
                    e.target.value = '';
                  }}
                />
              </label>
            )}
          </div>
        </div>

        <div className="max-h-[420px] overflow-y-auto report-scroll">
          <table className="w-full table-fixed text-left border-collapse text-xs">
            <thead className="sticky top-0 z-10 bg-slate-900 text-slate-100">
              <tr>
                <th className="py-2 px-2 font-semibold w-[7%]">Company</th>
                <th className="py-2 px-2 font-semibold w-[19%]">Supplier</th>
                <th className="py-2 px-2 font-semibold w-[12%]">N° Invoice</th>
                <th className="py-2 px-2 font-semibold w-[11%]">RefAZ</th>
                <th className="py-2 px-2 font-semibold w-[8%] text-right">Amount</th>
                <th className="py-2 px-2 font-semibold w-[8%]">Age / SLA</th>
                <th className="py-2 px-2 font-semibold w-[12%]">Status</th>
                <th className="py-2 px-2 font-semibold w-[13%]">Stored PDF</th>
                <th className="py-2 px-2 font-semibold w-[7%]">Owner</th>
                {isAdmin && <th className="py-2 px-2 font-semibold w-[3%] text-center">Del</th>}
              </tr>
            </thead>
            <tbody className="divide-y divide-slate-200">
              {filteredDrafts.length === 0 ? (
                <tr>
                  <td colSpan={isAdmin ? 10 : 9} className="py-8 text-center text-slate-500">
                    No matching draft invoices found.
                  </td>
                </tr>
              ) : (
                filteredDrafts.map((d) => {
                  const ageInfo = getDraftSlaLevel(d.createdAt, sla);
                  const isSel = selectedDraft?.id === d.id;
                  const stdFile =
                    d.pdfFileName ||
                    formatDraftPdfFileName({
                      company: d.company,
                      supplier: d.supplier,
                      createdAt: d.createdAt,
                      refAZ: d.refAZ,
                      invoiceCreditNo: d.invoiceCreditNo,
                    });
                  return (
                    <tr
                      key={d.id}
                      onClick={() => {
                        if (hasActiveTextSelection()) return;
                        setSelectedDraft(d);
                      }}
                      className={`cursor-pointer transition-colors ${
                        isSel ? 'bg-blue-50 ring-1 ring-inset ring-blue-300' : getSlaRowClass(ageInfo.level)
                      }`}
                    >
                      <td className="py-2 px-2 font-mono font-semibold text-slate-800 truncate">{d.company}</td>
                      <td className="py-2 px-2 text-slate-900 truncate" title={d.supplier}>{d.supplier}</td>
                      <td className="py-2 px-2 font-mono text-slate-800 truncate">{d.invoiceCreditNo}</td>
                      <td className="py-2 px-2 font-mono font-semibold text-blue-900 truncate">{d.refAZ}</td>
                      <td className="py-2 px-2 font-mono tabular-nums text-right text-slate-900 truncate">
                        {d.amount ? d.amount.toFixed(2) : '—'}
                      </td>
                      <td className={`py-2 px-2 font-mono truncate ${getSlaTextClass(ageInfo.level)}`}>
                        {ageInfo.days}d {ageInfo.level === 'critical' ? '· Crit' : ageInfo.level === 'warning' ? '· Warn' : ''}
                      </td>
                      <td className="py-1 px-1.5" onClick={(e) => e.stopPropagation()}>
                        <select
                          value={d.statut || 'New'}
                          onChange={(e) => {
                            void handleDraftStatusChange(d.id, e.target.value).catch(() => {});
                          }}
                          className="w-full px-1 py-0.5 text-[11px] font-semibold bg-white border border-slate-300 rounded"
                        >
                          {workbook.statuses.map((st) => (
                            <option key={st.id} value={st.typeStatut}>
                              {st.typeStatut}
                            </option>
                          ))}
                        </select>
                      </td>
                      <td
                        className="py-2 px-2 truncate"
                        onClick={(e) => {
                          e.stopPropagation();
                          setSelectedDraft(d);
                          onPreviewPdf(stdFile, d.directLink, d.pdfId);
                        }}
                      >
                        <button
                          type="button"
                          className="text-blue-700 hover:text-blue-900 font-mono underline inline-flex items-center gap-1 max-w-full truncate"
                          title={stdFile}
                        >
                          <FileText className="w-3 h-3 shrink-0" />
                          <span className="truncate">{stdFile}</span>
                        </button>
                      </td>
                      <td className="py-2 px-2 text-slate-600 truncate">{d.createdBy}</td>
                      {isAdmin && (
                        <td className="py-2 px-1 text-center" onClick={(e) => e.stopPropagation()}>
                          <button
                            type="button"
                            onClick={() => void handleAdminDeleteDraft(d)}
                            className="p-1 text-slate-400 hover:text-red-700 rounded"
                            title="Delete Draft (Admin)"
                          >
                            <Trash2 className="w-3.5 h-3.5" />
                          </button>
                        </td>
                      )}
                    </tr>
                  );
                })
              )}
            </tbody>
          </table>
        </div>
      </section>

      {/* Complete Draft Identification Dossier (Header, Status Trail, Attached PDF) */}
      {selectedDraft && canSplitPdf && (
        <div ref={dossierRef}>
          <PaperIdentificationDossier
            workbook={workbook}
            selectedDraft={selectedDraft}
            currentIndex={selectedIndex}
            totalCount={filteredDrafts.length}
            canEditStatus
            onPrev={handlePrevDraft}
            onNext={handleNextDraft}
            onClose={() => setSelectedDraft(null)}
            onStatusChange={handleDraftStatusChange}
            onCommentChange={handleDraftCommentChange}
          />
        </div>
      )}
    </div>
  );
};
