import React, { useEffect, useMemo, useRef, useState } from 'react';
import {
  AlertCircle,
  ArrowLeft,
  CheckCircle2,
  Clock,
  Download,
  FileSpreadsheet,
  FileText,
  Filter,
  Lock,
  RefreshCw,
  RotateCcw,
  Save,
  Search,
  Trash2,
  TrendingUp,
  Upload,
} from 'lucide-react';
import type { QueryLineRecord, UserAccount, WorkbookData } from '../types';
import { api } from '../utils/api';
import { exportTableToCsv, type LocalFolderHandle } from '../utils/localFolderSync';
import {
  getOrderedVisibleScenarioMeta,
  resolveScenarioRule,
  SCENARIO_CELL_META,
} from '../utils/scenarioMatrix';
import { getQuerySlaLevel, getSlaRowClass, getSlaTextClass } from '../utils/slaHelpers';
import { exportTableToExcel, exportTableToPdf, parseUploadedTableFile } from '../utils/tableExports';
import {
  countCommentChars,
  findDuplicateInvoiceForSupplier,
  hasActiveTextSelection,
  MIN_COMMENT_CHARS,
  validateStatusTransition,
} from '../utils/validation';
import { BasketFilePicker } from './BasketFilePicker';
import { PaperIdentificationDossier } from './PaperIdentificationDossier';
import { ResponsibleMultiAutocomplete } from './ResponsibleMultiAutocomplete';
import { SupplierAZSelect } from './SupplierAZSelect';

interface InvoiceLineDraft {
  basketId?: string;
  browseLinkPdf: string;
  pdfId?: string;
  pdfFileName?: string;
  nInvoice: string;
  dateInvoice: string;
  amount: string;
  typeQuery: string;
  jobNumber: string;
  typeCharge: string;
  differenceAmount: string;
  comment: string;
}

const emptyInvoiceLine = (): InvoiceLineDraft => ({
  browseLinkPdf: '',
  nInvoice: '',
  dateInvoice: '',
  amount: '',
  typeQuery: '',
  jobNumber: '',
  typeCharge: '',
  differenceAmount: '',
  comment: '',
});

interface NewQueryViewProps {
  workbook: WorkbookData;
  localFolder: LocalFolderHandle | null;
  externalPdfDrop?: { seq: number; pdfId: string; fileName: string; path: string } | null;
  onQuerySaved: (rows: QueryLineRecord[], newCounter: number) => void;
  onReturnToDashboard?: () => void;
}

export const NewQueryView: React.FC<NewQueryViewProps> = ({
  workbook,
  localFolder,
  externalPdfDrop,
  onQuerySaved,
  onReturnToDashboard,
}) => {
  const [concern, setConcern] = useState('');
  const [company, setCompany] = useState('');
  const [supplier, setSupplier] = useState('');
  const [team, setTeam] = useState('');
  const [responsable, setResponsable] = useState('');
  const [invoiceCount, setInvoiceCount] = useState<number>(1);
  const [lines, setLines] = useState<InvoiceLineDraft[]>([emptyInvoiceLine()]);
  const [activeRowIdx, setActiveRowIdx] = useState<number>(0);

  const [saving, setSaving] = useState(false);
  const [error, setError] = useState('');
  const [dropBanner, setDropBanner] = useState('');
  const [confirmation, setConfirmation] = useState<{ idQuery: string; count: number } | null>(null);

  useEffect(() => {
    if (!externalPdfDrop) return;
    setLines((prev) => {
      const emptyIdx = prev.findIndex((l) => !l.browseLinkPdf.trim());
      const targetIdx = emptyIdx >= 0 ? emptyIdx : Math.min(activeRowIdx, prev.length - 1);
      setDropBanner(`Dropped PDF "${externalPdfDrop.fileName}" attached to Invoice Row #${targetIdx + 1}.`);
      return prev.map((item, idx) =>
        idx === targetIdx
          ? {
              ...item,
              pdfId: externalPdfDrop.pdfId,
              pdfFileName: externalPdfDrop.fileName,
              browseLinkPdf: externalPdfDrop.path,
            }
          : item
      );
    });
  }, [externalPdfDrop, activeRowIdx]);

  const availableConcerns = useMemo(() => {
    const seen = new Map<string, string>();
    const addConcern = (c?: string) => {
      const trimmed = String(c || '').trim();
      if (!trimmed) return;
      const key = trimmed.toLowerCase();
      if (!seen.has(key)) seen.set(key, trimmed);
    };
    ['Invoice', 'Pricing', 'Operations', 'Accounting', 'Compliance', 'Commercial'].forEach(addConcern);
    workbook.queryTypes.forEach((qt) => addConcern(qt.concern));
    (workbook.scenarioMatrix || []).forEach((r) => addConcern(r.concern));
    return Array.from(seen.values());
  }, [workbook.queryTypes, workbook.scenarioMatrix]);

  const filteredQueryTypes = useMemo(() => {
    if (!concern) return workbook.queryTypes;
    const cLower = concern.trim().toLowerCase();
    const matched = workbook.queryTypes.filter(
      (qt) => (qt.concern || '').trim().toLowerCase() === cLower
    );
    if (matched.length > 0) return matched;
    const matrixMatched = (workbook.scenarioMatrix || [])
      .filter((r) => (r.concern || '').trim().toLowerCase() === cLower && (r.appliesTo === 'Query' || r.appliesTo === 'Both'))
      .map((r, i) => ({ id: `mx-qt-${i}`, concern: r.concern || concern, typeQuery: r.typeQuery }));
    return matrixMatched.length > 0 ? matrixMatched : workbook.queryTypes;
  }, [workbook.queryTypes, workbook.scenarioMatrix, concern]);

  const filteredSuppliers = useMemo(() => {
    if (!company) return [];
    return workbook.suppliers.filter((s) => s.company === company);
  }, [workbook.suppliers, company]);

  const filteredTeams = useMemo(() => {
    if (!company) return workbook.teams;
    const byComp = workbook.teams.filter((t) => t.company === company);
    return byComp.length > 0 ? byComp : workbook.teams;
  }, [workbook.teams, company]);

  const filteredResponsibles = useMemo(() => {
    if (!team) return workbook.responsible;
    const byTeam = workbook.responsible.filter((r) => r.team === team);
    return byTeam.length > 0 ? byTeam : workbook.responsible;
  }, [workbook.responsible, team]);

  const draftTotals = useMemo(() => {
    const totalAmt = lines.reduce((sum, l) => sum + (Number(l.amount) || 0), 0);
    const totalDiff = lines.reduce((sum, l) => sum + (Number(l.differenceAmount) || 0), 0);
    return { totalAmt, totalDiff };
  }, [lines]);

  const handleConcernChange = (nextConcern: string) => {
    setConcern(nextConcern);
    setError('');
    if (!nextConcern) return;
    const cLower = nextConcern.trim().toLowerCase();
    const matchedQt = workbook.queryTypes.filter(
      (qt) => (qt.concern || '').trim().toLowerCase() === cLower
    );
    const matchedMatrix = (workbook.scenarioMatrix || []).filter(
      (r) => (r.concern || '').trim().toLowerCase() === cLower && (r.appliesTo === 'Query' || r.appliesTo === 'Both')
    );
    const defaultType = matchedQt[0]?.typeQuery || matchedMatrix[0]?.typeQuery || '';
    if (defaultType) {
      setLines((prev) =>
        prev.map((l) => {
          const valid = matchedQt.some((qt) => qt.typeQuery === l.typeQuery);
          return valid ? l : { ...l, typeQuery: defaultType };
        })
      );
    }
  };

  const handleCountChange = (nextCount: number) => {
    setInvoiceCount(nextCount);
    setLines((prev) => {
      if (nextCount > prev.length) {
        const defaultType = prev[0]?.typeQuery || filteredQueryTypes[0]?.typeQuery || '';
        return [
          ...prev,
          ...Array.from({ length: nextCount - prev.length }, () => ({
            ...emptyInvoiceLine(),
            typeQuery: defaultType,
          })),
        ];
      }
      return prev.slice(0, nextCount);
    });
  };

  const updateLine = (idx: number, patch: Partial<InvoiceLineDraft>) => {
    setLines((prev) => prev.map((item, i) => (i === idx ? { ...item, ...patch } : item)));
  };

  const handleSaveQuery = async (e: React.FormEvent) => {
    e.preventDefault();
    setError('');
    setConfirmation(null);

    if (!concern) {
      setError('Please select Concern first to determine exigible fields.');
      return;
    }

    if (!company || !supplier || !responsable.trim()) {
      setError('Company, Supplier, and at least one Responsable are mandatory.');
      return;
    }

    const batchInvoices = new Set<string>();

    for (let i = 0; i < lines.length; i++) {
      const l = lines[i];
      if (!l.typeQuery) {
        setError(`Please select Type Query on invoice row #${i + 1}.`);
        return;
      }
      const rule = resolveScenarioRule(workbook.scenarioMatrix, l.typeQuery, 'Query', concern);
      if (rule.browseLinkPdf === 'required' && !l.browseLinkPdf.trim()) {
        setError(`Scenario Matrix (${l.typeQuery}) requires a PDF attachment on row #${i + 1}.`);
        return;
      }
      if (rule.nInvoice === 'required' && !l.nInvoice.trim()) {
        setError(`Scenario Matrix (${l.typeQuery}) requires N° Invoice on row #${i + 1}.`);
        return;
      }
      if (rule.nInvoice !== 'hidden' && l.nInvoice.trim()) {
        const invKey = l.nInvoice.trim().toLowerCase();
        if (batchInvoices.has(invKey)) {
          setError(`Duplicate N° Invoice "${l.nInvoice.trim()}" detected inside this batch for supplier "${supplier}" (row #${i + 1}).`);
          return;
        }
        batchInvoices.add(invKey);
        const dup = findDuplicateInvoiceForSupplier(workbook, supplier, l.nInvoice.trim());
        if (dup.exists) {
          setError(`Duplicate N° Invoice "${l.nInvoice.trim()}" already exists for supplier "${supplier}" in ${dup.module} (${dup.ref}).`);
          return;
        }
      }
      if (rule.dateInvoice === 'required' && !l.dateInvoice) {
        setError(`Scenario Matrix (${l.typeQuery}) requires Date Invoice on row #${i + 1}.`);
        return;
      }
      if (rule.amount === 'required' && (l.amount === '' || Number.isNaN(Number(l.amount)))) {
        setError(`Scenario Matrix (${l.typeQuery}) requires Amount on row #${i + 1}.`);
        return;
      }
      if (rule.jobNumber === 'required' && !l.jobNumber.trim()) {
        setError(`Scenario Matrix (${l.typeQuery}) requires Job N° on row #${i + 1}.`);
        return;
      }
      if (rule.typeCharge === 'required' && !l.typeCharge) {
        setError(`Scenario Matrix (${l.typeQuery}) requires Type Charge on row #${i + 1}.`);
        return;
      }
      if (rule.differenceAmount === 'required' && (l.differenceAmount === '' || Number.isNaN(Number(l.differenceAmount)))) {
        setError(`Scenario Matrix (${l.typeQuery}) requires Difference Amount on row #${i + 1}.`);
        return;
      }
      const charCount = countCommentChars(l.comment);
      if (rule.comment === 'required' && charCount < MIN_COMMENT_CHARS) {
        setError(
          `Invoice row #${i + 1} requires a detailed discrepancy comment of at least ${MIN_COMMENT_CHARS} characters (currently ${charCount} chars).`
        );
        return;
      }
    }

    setSaving(true);
    try {
      const res = await api.request<{
        idQuery: string;
        dateHourQuery: string;
        invoiceCount: number;
        rows: QueryLineRecord[];
      }>('/api/queries', {
        method: 'POST',
        body: JSON.stringify({
          concern,
          company,
          supplier,
          team,
          responsable,
          lines: lines.map((l) => {
            const rule = resolveScenarioRule(workbook.scenarioMatrix, l.typeQuery, 'Query', concern);
            return {
              concern,
              browseLinkPdf: rule.browseLinkPdf === 'hidden' ? '' : l.browseLinkPdf.trim(),
              pdfId: rule.browseLinkPdf === 'hidden' ? undefined : l.pdfId,
              pdfFileName: rule.browseLinkPdf === 'hidden' ? undefined : l.pdfFileName,
              nInvoice: rule.nInvoice === 'hidden' ? '' : l.nInvoice.trim(),
              dateInvoice: rule.dateInvoice === 'hidden' ? '' : l.dateInvoice,
              amount: rule.amount === 'hidden' || l.amount === '' ? 0 : Number(l.amount),
              typeQuery: l.typeQuery,
              jobNumber: rule.jobNumber === 'hidden' ? '' : l.jobNumber.trim(),
              typeCharge: rule.typeCharge === 'hidden' ? '' : l.typeCharge,
              differenceAmount: rule.differenceAmount === 'hidden' || l.differenceAmount === '' ? 0 : Number(l.differenceAmount),
              comment: rule.comment === 'hidden' ? '' : l.comment.trim(),
            };
          }),
        }),
      });

      const usedBasketIds = lines.map((l) => l.basketId).filter(Boolean) as string[];
      if (usedBasketIds.length > 0) {
        await api.request('/api/basket/assign', {
          method: 'POST',
          body: JSON.stringify({ ids: usedBasketIds, kind: 'Query', ref: res.idQuery }),
        });
      }

      onQuerySaved(res.rows, workbook.querySeqCounter + 1);
      setConfirmation({ idQuery: res.idQuery, count: res.invoiceCount });
      setConcern('');
      setCompany('');
      setSupplier('');
      setTeam('');
      setResponsable('');
      setInvoiceCount(1);
      setLines([emptyInvoiceLine()]);
    } catch (err) {
      setError(err instanceof Error ? err.message : 'Failed to save query.');
    } finally {
      setSaving(false);
    }
  };

  const lineRules = useMemo(
    () => lines.map((l) => resolveScenarioRule(workbook.scenarioMatrix, l.typeQuery, 'Query', concern)),
    [workbook.scenarioMatrix, lines, concern]
  );

  const visibleCols = useMemo(
    () => getOrderedVisibleScenarioMeta(lineRules),
    [lineRules]
  );

  const focusedRule = lineRules[activeRowIdx] || resolveScenarioRule(
    workbook.scenarioMatrix,
    lines[activeRowIdx]?.typeQuery || '',
    'Query',
    concern
  );

  return (
    <form onSubmit={handleSaveQuery} className="space-y-4">
      <div className="sticky top-0 z-20 bg-white border border-slate-200 rounded-lg shadow-sm overflow-hidden">
        <div className="bg-slate-900 text-white px-5 py-3 border-b border-slate-800 flex flex-wrap items-center justify-between gap-3">
          <div>
            <h2 className="text-sm font-semibold">New Dispute / Query Registration (NEW QUERY)</h2>
            <p className="text-[11px] text-slate-400">
              Auto-generates short concise AAMMJJ0001 ID · Multi-line PDF &amp; 25+ char audit comment controlled by Scenario Matrix
            </p>
          </div>
          <div className="flex flex-wrap items-center gap-4">
            <div className="hidden md:flex items-center gap-4 text-xs border-r border-slate-700 pr-4">
              <div>
                <span className="text-slate-400 mr-1.5">Seq:</span>
                <span className="font-mono font-bold text-blue-300">
                  #{String(workbook.querySeqCounter + 1).padStart(5, '0')}
                </span>
              </div>
              <div>
                <span className="text-slate-400 mr-1.5">Batch Total:</span>
                <span className="font-mono font-bold text-white tabular-nums">
                  {draftTotals.totalAmt.toLocaleString('en-US', { minimumFractionDigits: 2, maximumFractionDigits: 2 })}
                </span>
              </div>
              <div>
                <span className="text-slate-400 mr-1.5">Variance:</span>
                <span className="font-mono font-bold text-amber-300 tabular-nums">
                  {draftTotals.totalDiff.toLocaleString('en-US', { minimumFractionDigits: 2, maximumFractionDigits: 2 })}
                </span>
              </div>
            </div>
            {onReturnToDashboard && (
              <button
                type="button"
                onClick={onReturnToDashboard}
                className="px-3 py-1.5 text-xs font-medium text-slate-200 hover:text-white bg-slate-800 border border-slate-700 rounded-md flex items-center gap-1.5 whitespace-nowrap"
              >
                <ArrowLeft className="w-3.5 h-3.5" />
                Return to Dashboard
              </button>
            )}
            <button
              type="submit"
              disabled={saving}
              className="px-4 py-1.5 text-xs font-semibold bg-blue-700 hover:bg-blue-600 disabled:opacity-50 rounded-md flex items-center gap-1.5 whitespace-nowrap"
            >
              <Save className="w-3.5 h-3.5" />
              {saving ? 'Saving Query...' : 'Save Query Batch'}
            </button>
          </div>
        </div>

        <div className="p-3.5 space-y-2.5 bg-slate-50">
          {error && (
            <div className="flex items-center gap-2 p-2.5 rounded bg-red-50 border border-red-200 text-xs text-red-700">
              <AlertCircle className="w-4 h-4 shrink-0" />
              <span>{error}</span>
            </div>
          )}
          {dropBanner && (
            <div className="flex items-center gap-2 p-2 rounded bg-blue-50 border border-blue-200 text-xs text-blue-900 font-medium">
              <CheckCircle2 className="w-4 h-4 shrink-0" />
              <span>{dropBanner}</span>
            </div>
          )}
          {confirmation && (
            <div className="flex items-center gap-2 p-2.5 rounded bg-emerald-50 border border-emerald-200 text-xs text-emerald-800 font-medium">
              <CheckCircle2 className="w-4 h-4 shrink-0" />
              <span>
                Query saved to tblQueryFollowUp! ID: <strong className="font-mono">{confirmation.idQuery}</strong> ({confirmation.count} invoice line{confirmation.count > 1 ? 's' : ''}, Status: New).
              </span>
            </div>
          )}

          <div className="grid grid-cols-2 md:grid-cols-6 gap-3">
            <div>
              <label className="block text-[11px] font-bold text-blue-900 mb-1">1. Concern *</label>
              <select
                value={concern}
                onChange={(e) => handleConcernChange(e.target.value)}
                className="w-full px-2.5 py-1.5 text-xs font-semibold bg-white border-2 border-blue-700 rounded-md focus:outline-none focus:ring-2 focus:ring-blue-700"
              >
                <option value="">Select Concern...</option>
                {availableConcerns.map((c) => (
                  <option key={c} value={c}>
                    {c}
                  </option>
                ))}
              </select>
            </div>

            <div>
              <label className="block text-[11px] font-semibold text-slate-700 mb-1">2. Number invoices *</label>
              <select
                value={invoiceCount}
                onChange={(e) => handleCountChange(Number(e.target.value))}
                className="w-full px-2.5 py-1.5 text-xs font-mono font-semibold bg-white border border-slate-300 rounded-md focus:outline-none focus:ring-2 focus:ring-blue-700"
              >
                {Array.from({ length: 20 }, (_, i) => i + 1).map((n) => (
                  <option key={n} value={n}>
                    {n} {n === 1 ? 'Invoice' : 'Invoices'}
                  </option>
                ))}
              </select>
            </div>

            <div>
              <label className="block text-[11px] font-semibold text-slate-700 mb-1">3. Company *</label>
              <select
                value={company}
                onChange={(e) => {
                  setCompany(e.target.value);
                  setSupplier('');
                  setTeam('');
                  setResponsable('');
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

            <div>
              <label className="block text-[11px] font-semibold text-slate-700 mb-1">4. Supplier (A–Z) *</label>
              <SupplierAZSelect
                suppliers={filteredSuppliers}
                value={supplier}
                disabled={!company}
                onChange={setSupplier}
                emptyLabel={
                  company ? `Select ${company} Supplier (${filteredSuppliers.length})...` : 'Select Company first...'
                }
              />
            </div>

            <div className="sm:col-span-2">
              <label className="block text-[11px] font-semibold text-slate-700 mb-1">
                5. Responsable(s) — type 1–2 chars, add multiple *
              </label>
              <ResponsibleMultiAutocomplete
                options={workbook.responsible}
                value={responsable}
                onChange={setResponsable}
                placeholder="Type 1–2 characters to search & add multiple responsibles..."
              />
            </div>
          </div>
        </div>
      </div>

      {/* Concern-Gated Scenario Matrix Table */}
      {!concern ? (
        <div className="bg-blue-50 border-2 border-dashed border-blue-300 rounded-lg p-8 text-center space-y-2">
          <div className="text-sm font-bold text-blue-950">
            Step 1: Select &ldquo;1. Concern *&rdquo; (e.g., Invoice, Pricing, Operations)
          </div>
          <p className="text-xs text-slate-600 max-w-xl mx-auto">
            Your Concern selection controls which cells appear, which fields are required vs. optional, and orders priority columns automatically according to Scenario Matrix rules.
          </p>
        </div>
      ) : (
        <div className="bg-white border border-slate-200 rounded-lg overflow-hidden">
          <div className="px-3.5 py-2 bg-slate-50 border-b border-slate-200 flex flex-wrap items-center justify-between gap-2 text-[11px]">
            <span className="font-bold text-slate-800">
              Active Concern: <span className="text-blue-800">{concern}</span> · Row #{activeRowIdx + 1} ({lines[activeRowIdx]?.typeQuery || 'Select Type'})
            </span>
            <div className="flex flex-wrap items-center gap-2 font-mono">
              {visibleCols.map((c) => (
                <span
                  key={c.key}
                  className={
                    c.mode === 'required'
                      ? 'px-1.5 py-0.5 rounded bg-emerald-100 text-emerald-900 font-bold'
                      : 'px-1.5 py-0.5 rounded bg-blue-100 text-blue-900 font-semibold'
                  }
                >
                  {c.shortHeader} ({c.mode === 'required' ? 'REQ' : 'OPT'})
                </span>
              ))}
              {SCENARIO_CELL_META.filter((m) => focusedRule[m.key] === 'hidden').length > 0 && (
                <span className="text-slate-400">
                  Hidden: {SCENARIO_CELL_META.filter((m) => focusedRule[m.key] === 'hidden').map((m) => m.shortHeader).join(', ')}
                </span>
              )}
            </div>
          </div>
          <div className="max-h-[540px] overflow-y-auto report-scroll">
            <table className="w-full text-left border-collapse text-xs">
              <thead className="sticky top-0 z-10 bg-slate-800 text-slate-100">
                <tr>
                  <th className="py-2 px-2 font-semibold w-10">#</th>
                  <th className="py-2 px-2 font-semibold min-w-[155px]">Type Query *</th>
                  {visibleCols.map((col) => (
                    <th key={col.key} className="py-2 px-2 font-semibold whitespace-nowrap">
                      {col.shortHeader}{' '}
                      <span
                        className={`text-[10px] font-mono px-1 py-0.5 rounded ${
                          col.mode === 'required' ? 'bg-emerald-700 text-white' : 'bg-blue-700 text-blue-100'
                        }`}
                      >
                        {col.mode === 'required' ? '*' : 'Opt'}
                      </span>
                    </th>
                  ))}
                </tr>
              </thead>
              <tbody className="divide-y divide-slate-200">
                {lines.map((line, idx) => {
                  const cc = countCommentChars(line.comment);
                  const rule = lineRules[idx] || focusedRule;
                  return (
                    <tr
                      key={idx}
                      onFocus={() => setActiveRowIdx(idx)}
                      onClick={() => setActiveRowIdx(idx)}
                      className={`hover:bg-slate-50 align-top ${activeRowIdx === idx ? 'bg-blue-50/40' : ''}`}
                    >
                      <td className="py-2 px-2 font-mono font-semibold text-slate-500">{idx + 1}</td>
                      <td className="py-1.5 px-1.5">
                        <select
                          value={line.typeQuery}
                          onChange={(e) => updateLine(idx, { typeQuery: e.target.value })}
                          className="w-full px-1.5 py-1 text-xs border border-slate-300 rounded bg-white font-semibold"
                        >
                          <option value="">Select Type...</option>
                          {filteredQueryTypes.map((qt) => (
                            <option key={qt.id} value={qt.typeQuery}>
                              {qt.typeQuery}
                            </option>
                          ))}
                        </select>
                      </td>
                      {visibleCols.map((col) => {
                        const cellMode = rule[col.key];
                        if (cellMode === 'hidden') {
                          return (
                            <td key={col.key} className="py-2 px-2 text-center text-[10px] text-slate-400 italic">
                              —
                            </td>
                          );
                        }
                        if (col.key === 'nInvoice') {
                          return (
                            <td key={col.key} className="py-1.5 px-1.5 min-w-[120px]">
                              <input
                                type="text"
                                value={line.nInvoice}
                                onChange={(e) => updateLine(idx, { nInvoice: e.target.value })}
                                placeholder={cellMode === 'optional' ? 'Opt.' : 'INV-001 *'}
                                className="w-full px-1.5 py-1 text-xs font-mono border border-slate-300 rounded"
                              />
                            </td>
                          );
                        }
                        if (col.key === 'dateInvoice') {
                          return (
                            <td key={col.key} className="py-1.5 px-1.5 min-w-[125px]">
                              <input
                                type="date"
                                value={line.dateInvoice}
                                onChange={(e) => updateLine(idx, { dateInvoice: e.target.value })}
                                className="w-full px-1.5 py-1 text-[11px] font-mono border border-slate-300 rounded"
                              />
                            </td>
                          );
                        }
                        if (col.key === 'amount') {
                          return (
                            <td key={col.key} className="py-1.5 px-1.5 min-w-[100px]">
                              <input
                                type="number"
                                step="0.01"
                                value={line.amount}
                                onChange={(e) => updateLine(idx, { amount: e.target.value })}
                                placeholder={cellMode === 'optional' ? 'Opt.' : '0.00 *'}
                                className="w-full px-1.5 py-1 text-xs font-mono text-right border border-slate-300 rounded"
                              />
                            </td>
                          );
                        }
                        if (col.key === 'browseLinkPdf') {
                          return (
                            <td key={col.key} className="py-1.5 px-1.5 min-w-[205px]">
                              <BasketFilePicker
                                basketFiles={workbook.basketFiles || []}
                                company={company}
                                supplier={supplier}
                                selectedPath={line.browseLinkPdf}
                                selectedFileName={line.pdfFileName}
                                onSelect={(item) =>
                                  updateLine(idx, item
                                    ? {
                                        basketId: item.id,
                                        pdfId: item.pdfId,
                                        pdfFileName: item.fileName,
                                        browseLinkPdf: item.storagePath ? `basket/${item.storagePath}` : item.fileName,
                                      }
                                    : {
                                        basketId: undefined,
                                        pdfId: undefined,
                                        pdfFileName: undefined,
                                        browseLinkPdf: '',
                                      }
                                  )
                                }
                              />
                            </td>
                          );
                        }
                        if (col.key === 'jobNumber') {
                          return (
                            <td key={col.key} className="py-1.5 px-1.5 min-w-[105px]">
                              <input
                                type="text"
                                value={line.jobNumber}
                                onChange={(e) => updateLine(idx, { jobNumber: e.target.value })}
                                placeholder={cellMode === 'optional' ? 'Opt.' : 'JOB-101 *'}
                                className="w-full px-1.5 py-1 text-xs font-mono border border-slate-300 rounded"
                              />
                            </td>
                          );
                        }
                        if (col.key === 'typeCharge') {
                          return (
                            <td key={col.key} className="py-1.5 px-1.5 min-w-[125px]">
                              <select
                                value={line.typeCharge}
                                onChange={(e) => updateLine(idx, { typeCharge: e.target.value })}
                                className="w-full px-1.5 py-1 text-xs border border-slate-300 rounded bg-white"
                              >
                                <option value="">{cellMode === 'optional' ? 'Optional...' : 'Select *'}</option>
                                {workbook.chargeTypes.map((ct) => (
                                  <option key={ct.id} value={ct.typeCharge}>
                                    {ct.typeCharge}
                                  </option>
                                ))}
                              </select>
                            </td>
                          );
                        }
                        if (col.key === 'differenceAmount') {
                          return (
                            <td key={col.key} className="py-1.5 px-1.5 min-w-[95px]">
                              <input
                                type="number"
                                step="0.01"
                                value={line.differenceAmount}
                                onChange={(e) => updateLine(idx, { differenceAmount: e.target.value })}
                                placeholder={cellMode === 'optional' ? 'Opt.' : '0.00 *'}
                                className="w-full px-1.5 py-1 text-xs font-mono text-right border border-slate-300 rounded"
                              />
                            </td>
                          );
                        }
                        return (
                          <td key={col.key} className="py-1.5 px-1.5 min-w-[210px] space-y-1">
                            <textarea
                              rows={2}
                              value={line.comment}
                              onChange={(e) => updateLine(idx, { comment: e.target.value })}
                              placeholder={
                                cellMode === 'optional'
                                  ? 'Optional audit notes...'
                                  : 'Enter at least 25 characters detailing discrepancy, rate tariff, or recovery action...'
                              }
                              className="w-full px-1.5 py-1 text-xs border border-slate-300 rounded resize-y"
                            />
                            <div
                              className={`text-[10px] font-semibold ${
                                cellMode === 'optional'
                                  ? 'text-blue-700'
                                  : cc >= MIN_COMMENT_CHARS
                                    ? 'text-emerald-700'
                                    : 'text-amber-700'
                              }`}
                            >
                              {cellMode === 'optional' ? `${cc} chars (Optional)` : `${cc} / ${MIN_COMMENT_CHARS} chars min`}
                            </div>
                          </td>
                        );
                      })}
                    </tr>
                  );
                })}
              </tbody>
            </table>
          </div>
        </div>
      )}
    </form>
  );
};

interface QueryFollowUpViewProps {
  workbook: WorkbookData;
  user?: UserAccount;
  externalSearch?: string;
  focusedQueryId?: string;
  onStatusUpdated: (row: QueryLineRecord) => void;
  onQueryDeleted?: (id: string) => void;
  onWorkbookReplaced?: (wb: WorkbookData) => void;
  onPreviewPdf: (title: string, directPath: string, pdfId?: string) => void;
}

export const QueryFollowUpView: React.FC<QueryFollowUpViewProps> = ({
  workbook,
  user,
  externalSearch = '',
  focusedQueryId,
  onStatusUpdated,
  onQueryDeleted,
  onWorkbookReplaced,
}) => {
  const isAdmin = !user || user.role === 'admin';
  const canExcel = isAdmin || !user?.viewPermissions || user.viewPermissions.includes('export_excel');
  const canPdf = isAdmin || !user?.viewPermissions || user.viewPermissions.includes('export_pdf');
  const canSplitPdf = isAdmin || !user?.viewPermissions || user.viewPermissions.includes('pdf_split');

  const [search, setSearch] = useState('');
  const [companyFilter, setCompanyFilter] = useState('');
  const [supplierFilter, setSupplierFilter] = useState('');
  const [ownerFilter, setOwnerFilter] = useState('');
  const [typeQueryFilter, setTypeQueryFilter] = useState('');
  const [statusFilter, setStatusFilter] = useState('');
  const [updatingId, setUpdatingId] = useState<string | null>(null);
  const [actionError, setActionError] = useState('');
  const [importing, setImporting] = useState(false);
  const [selectedRow, setSelectedRow] = useState<QueryLineRecord | null>(
    workbook.queries[0] || null
  );
  const dossierRef = useRef<HTMLDivElement | null>(null);

  const sla = workbook.slaSettings;

  useEffect(() => {
    if (!focusedQueryId) return;
    const found = workbook.queries.find(
      (q) => q.id === focusedQueryId || q.idQuery === focusedQueryId
    );
    if (found) {
      setSelectedRow(found);
      window.setTimeout(() => {
        dossierRef.current?.scrollIntoView({ behavior: 'smooth', block: 'start' });
      }, 80);
    }
  }, [focusedQueryId, workbook.queries]);

  // Keep selectedRow synchronized with live workbook updates
  useEffect(() => {
    if (!selectedRow) return;
    const fresh = workbook.queries.find((q) => q.id === selectedRow.id);
    if (fresh) setSelectedRow(fresh);
  }, [workbook.queries, selectedRow]);

  const effectiveSearch = (externalSearch.trim() || search.trim()).toLowerCase();

  const filtered = useMemo(() => {
    return workbook.queries.filter((row) => {
      if (companyFilter && row.company !== companyFilter) return false;
      if (supplierFilter && row.supplier !== supplierFilter) return false;
      if (ownerFilter && row.responsable !== ownerFilter) return false;
      if (typeQueryFilter && row.typeQuery !== typeQueryFilter) return false;
      if (statusFilter && row.statut !== statusFilter) return false;
      if (effectiveSearch) {
        return `${row.idQuery} ${row.company} ${row.supplier} ${row.nInvoice} ${row.jobNumber} ${row.responsable} ${row.typeQuery} ${row.typeCharge} ${row.statut} ${row.comment || ''}`
          .toLowerCase()
          .includes(effectiveSearch);
      }
      return true;
    });
  }, [workbook.queries, effectiveSearch, companyFilter, supplierFilter, ownerFilter, typeQueryFilter, statusFilter]);

  const selectedIndex = useMemo(() => {
    if (!selectedRow) return -1;
    return filtered.findIndex((r) => r.id === selectedRow.id);
  }, [filtered, selectedRow]);

  const handlePrevRow = () => {
    if (filtered.length === 0) return;
    const idx = selectedIndex <= 0 ? filtered.length - 1 : selectedIndex - 1;
    setSelectedRow(filtered[idx]);
  };

  const handleNextRow = () => {
    if (filtered.length === 0) return;
    const idx = selectedIndex < 0 || selectedIndex >= filtered.length - 1 ? 0 : selectedIndex + 1;
    setSelectedRow(filtered[idx]);
  };

  // Enterprise AP Query Cockpit Metrics
  const cockpitStats = useMemo(() => {
    const open = workbook.queries.filter((r) => r.statut.toLowerCase() !== 'closed');
    const uniqueOpenIds = new Set(open.map((r) => r.idQuery)).size;
    const totalAmt = open.reduce((a, b) => a + (Number(b.amount) || 0), 0);
    const totalDiff = open.reduce((a, b) => a + (Number(b.differenceAmount) || 0), 0);
    const escalated = open.filter((r) => r.statut.toLowerCase() === 'escalated').length;
    const avgAge =
      open.length > 0
        ? open.reduce((sum, r) => sum + getQuerySlaLevel(r.dateHourQuery, r.statut, sla).days, 0) / open.length
        : 0;

    const causeMap = new Map<string, number>();
    open.forEach((r) => {
      causeMap.set(r.typeQuery, (causeMap.get(r.typeQuery) || 0) + 1);
    });
    const topCauses = Array.from(causeMap.entries())
      .sort((a, b) => b[1] - a[1])
      .slice(0, 3);

    return { openLines: open.length, uniqueOpenIds, totalAmt, totalDiff, escalated, avgAge, topCauses };
  }, [workbook.queries, sla]);

  const handleSelectRow = (r: QueryLineRecord, scrollToDossier = false) => {
    setSelectedRow(r);
    if (scrollToDossier) {
      window.setTimeout(() => {
        dossierRef.current?.scrollIntoView({ behavior: 'smooth', block: 'start' });
      }, 60);
    }
  };

  const handleStatusChange = async (id: string, statut: string, comment?: string, refAZ?: string) => {
    setActionError('');
    const currentRow = workbook.queries.find((q) => q.id === id);
    const effectiveComment = comment !== undefined ? comment : currentRow?.comment || '';
    const effectiveRefAz = refAZ !== undefined ? refAZ : currentRow?.refAZ || '';
    const validationErr = validateStatusTransition(workbook.statuses, statut, effectiveComment, effectiveRefAz);
    if (validationErr) {
      setActionError(validationErr);
      throw new Error(validationErr);
    }

    setUpdatingId(id);
    try {
      const res = await api.request<{ row: QueryLineRecord }>(`/api/queries/${id}/status`, {
        method: 'PATCH',
        body: JSON.stringify({
          statut,
          ...(comment !== undefined ? { comment } : {}),
          ...(refAZ !== undefined ? { refAZ } : {}),
        }),
      });
      onStatusUpdated(res.row);
      if (selectedRow?.id === id) setSelectedRow(res.row);
    } catch (err) {
      const msg = err instanceof Error ? err.message : 'Unable to update query status.';
      setActionError(msg);
      throw err instanceof Error ? err : new Error(msg);
    } finally {
      setUpdatingId(null);
    }
  };

  const handleCommentChange = async (id: string, comment: string) => {
    setActionError('');
    const res = await api.request<{ row: QueryLineRecord }>(`/api/queries/${id}/comment`, {
      method: 'PATCH',
      body: JSON.stringify({ comment }),
    });
    onStatusUpdated(res.row);
    if (selectedRow?.id === id) setSelectedRow(res.row);
  };

  const handleDeleteRow = async (row: QueryLineRecord) => {
    if (!isAdmin) return;
    setActionError('');
    setUpdatingId(row.id);
    try {
      await api.request<{ ok: boolean }>(`/api/queries/${row.id}`, { method: 'DELETE' });
      if (selectedRow?.id === row.id) setSelectedRow(null);
      onQueryDeleted?.(row.id);
    } catch (err) {
      setActionError(err instanceof Error ? err.message : 'Failed to delete query row.');
    } finally {
      setUpdatingId(null);
    }
  };

  const handleImportQueries = async (file: File | undefined) => {
    if (!file || !isAdmin) return;
    setActionError('');
    setImporting(true);
    try {
      const parsed = await parseUploadedTableFile(file);
      if (parsed.rows.length === 0) {
        setActionError('Uploaded file contains no data rows to import.');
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
        '/api/admin/import/queries',
        {
          method: 'POST',
          body: JSON.stringify({ rows: parsed.rows }),
        }
      );
      onWorkbookReplaced?.(res.workbook);
      if ((res.ignoredCount || 0) > 0 || (res.rejectedCount || 0) > 0) {
        const sample = (res.skippedReasons || []).slice(0, 2).join(' · ');
        setActionError(
          `Queries import: ${res.importedCount} added, ${res.ignoredCount || 0} duplicate(s) ignored, ${res.rejectedCount || 0} rejected.${sample ? ` (${sample})` : ''}`
        );
      }
    } catch (err) {
      setActionError(err instanceof Error ? err.message : 'Failed to import queries table.');
    } finally {
      setImporting(false);
    }
  };

  return (
    <div className="space-y-3">
      {/* Compact AP Dispute Cockpit Header */}
      <section className="grid grid-cols-2 md:grid-cols-5 gap-2">
        <div className="bg-white border border-slate-200 rounded-lg p-2.5">
          <div className="text-[10px] font-medium text-slate-500">Active Disputes</div>
          <div className="text-lg font-bold font-mono tabular-nums text-slate-900">
            {cockpitStats.uniqueOpenIds} <span className="text-xs font-normal text-slate-500">({cockpitStats.openLines})</span>
          </div>
        </div>
        <div className="bg-white border border-slate-200 rounded-lg p-2.5">
          <div className="text-[10px] font-medium text-slate-500">Billed Under Query</div>
          <div className="text-lg font-bold font-mono tabular-nums text-slate-900">
            {cockpitStats.totalAmt.toLocaleString('en-US', { minimumFractionDigits: 2, maximumFractionDigits: 2 })}
          </div>
        </div>
        <div className="bg-white border border-slate-200 rounded-lg p-2.5">
          <div className="text-[10px] font-medium text-slate-500">Disputed Variance</div>
          <div className="text-lg font-bold font-mono tabular-nums text-red-700">
            {cockpitStats.totalDiff.toLocaleString('en-US', { minimumFractionDigits: 2, maximumFractionDigits: 2 })}
          </div>
        </div>
        <div className="bg-white border border-slate-200 rounded-lg p-2.5">
          <div className="text-[10px] font-medium text-slate-500 flex items-center gap-1">
            <Clock className="w-3 h-3 text-slate-400" /> Avg Resolution Age
          </div>
          <div className="text-lg font-bold font-mono tabular-nums text-slate-900">
            {cockpitStats.avgAge.toFixed(1)}d <span className="text-xs font-semibold text-red-700">· {cockpitStats.escalated} Esc</span>
          </div>
        </div>
        <div className="bg-white border border-slate-200 rounded-lg p-2.5 col-span-2 md:col-span-1">
          <div className="text-[10px] font-medium text-slate-500 flex items-center gap-1 mb-1">
            <TrendingUp className="w-3 h-3 text-blue-700" /> Root Causes
          </div>
          <div className="space-y-0.5 text-[10px]">
            {cockpitStats.topCauses.map(([cause, count]) => (
              <div key={cause} className="flex items-center justify-between gap-2">
                <span className="text-slate-700 truncate">{cause}</span>
                <span className="font-mono font-bold text-slate-900 tabular-nums">{count}</span>
              </div>
            ))}
          </div>
        </div>
      </section>

      {/* Main Query Register Grid */}
      <div className="bg-white border border-slate-200 rounded-lg overflow-hidden">
        <div className="sticky top-0 z-20 bg-slate-900 text-white px-4 py-3 border-b border-slate-800 flex flex-wrap items-center justify-between gap-3">
          <div>
            <h2 className="text-sm font-semibold">QUERY FOLLOW-UP · Dispute Register (tblQueryFollowUp)</h2>
            <p className="text-[11px] text-slate-400">
              Columns 1–15 locked · Update status or follow-up comment · Select any row to inspect Identification Dossier &amp; PDF below
            </p>
          </div>
          <div className="flex flex-wrap items-center gap-2">
            <button
              type="button"
              onClick={() =>
                exportTableToCsv(
                  'tblQueryFollowUp.csv',
                  [
                    'ID query', 'Date and hour query', 'Company', 'Supplier', 'Team', 'Responsable',
                    'Number invoices/query', 'Browse link to select PDF', 'N invoice', 'Date invoice',
                    'Amount', 'Type query', 'Job number', 'Type charge', 'Difference amount', 'Comment', 'Statut',
                  ],
                  filtered.map((r) => [
                    r.idQuery, r.dateHourQuery, r.company, r.supplier, r.team, r.responsable,
                    r.numberInvoicesQuery, r.browseLinkPdf, r.nInvoice, r.dateInvoice,
                    r.amount, r.typeQuery, r.jobNumber, r.typeCharge, r.differenceAmount, r.comment || '', r.statut,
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
                    'tblQueryFollowUp.xls',
                    'tblQueryFollowUp',
                    [
                      'ID query', 'Date and hour query', 'Company', 'Supplier', 'Team', 'Responsable',
                      'Number invoices/query', 'Browse link to select PDF', 'N invoice', 'Date invoice',
                      'Amount', 'Type query', 'Job number', 'Type charge', 'Difference amount', 'Comment', 'Statut',
                    ],
                    filtered.map((r) => [
                      r.idQuery, r.dateHourQuery, r.company, r.supplier, r.team, r.responsable,
                      r.numberInvoicesQuery, r.browseLinkPdf, r.nInvoice, r.dateInvoice,
                      r.amount, r.typeQuery, r.jobNumber, r.typeCharge, r.differenceAmount, r.comment || '', r.statut,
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
                    'tblQueryFollowUp.pdf',
                    'QUERY FOLLOW-UP Register (tblQueryFollowUp)',
                    ['ID Query', 'Date', 'Co.', 'Supplier', 'Resp.', 'N Inv', 'Amount', 'Diff', 'Job N', 'Comment', 'Statut'],
                    filtered.map((r) => [
                      r.idQuery, r.dateHourQuery.slice(0, 10), r.company, r.supplier, r.responsable,
                      r.nInvoice, r.amount.toFixed(2), r.differenceAmount.toFixed(2), r.jobNumber, r.comment || '-', r.statut,
                    ])
                  )
                }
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
                    void handleImportQueries(f);
                    e.target.value = '';
                  }}
                />
              </label>
            )}
          </div>
        </div>

        {actionError && (
          <div className="bg-red-50 border-b border-red-200 px-4 py-2 text-xs text-red-700 flex items-center gap-2">
            <AlertCircle className="w-4 h-4 shrink-0" />
            <span>{actionError}</span>
          </div>
        )}

        {/* Multi-Criteria Enterprise Query Filter Strip */}
        <div className="bg-slate-100 px-4 py-2.5 border-b border-slate-200 grid grid-cols-2 sm:grid-cols-3 lg:grid-cols-7 gap-2 text-xs items-center">
          <div className="relative col-span-2 lg:col-span-2">
            <Search className="w-3.5 h-3.5 text-slate-400 absolute left-2.5 top-1/2 -translate-y-1/2" />
            <input
              type="text"
              value={search}
              onChange={(e) => setSearch(e.target.value)}
              placeholder="Search Query ID, Supplier, Invoice, Job, Comment..."
              className="w-full pl-8 pr-3 py-1.5 text-xs bg-white border border-slate-300 rounded-md"
            />
          </div>
          <select
            value={companyFilter}
            onChange={(e) => setCompanyFilter(e.target.value)}
            className="px-2 py-1.5 text-xs bg-white border border-slate-300 rounded-md"
          >
            <option value="">All Entities</option>
            {workbook.companies.map((c) => (
              <option key={c.id} value={c.company}>{c.company}</option>
            ))}
          </select>
          <select
            value={supplierFilter}
            onChange={(e) => setSupplierFilter(e.target.value)}
            className="px-2 py-1.5 text-xs bg-white border border-slate-300 rounded-md"
          >
            <option value="">All Suppliers</option>
            {workbook.suppliers.map((s) => (
              <option key={s.id} value={s.supplierName}>{s.supplierName}</option>
            ))}
          </select>
          <select
            value={ownerFilter}
            onChange={(e) => setOwnerFilter(e.target.value)}
            className="px-2 py-1.5 text-xs bg-white border border-slate-300 rounded-md"
          >
            <option value="">All Owners</option>
            {workbook.responsible.map((r) => (
              <option key={r.id} value={r.responsible}>{r.responsible}</option>
            ))}
          </select>
          <select
            value={typeQueryFilter}
            onChange={(e) => setTypeQueryFilter(e.target.value)}
            className="px-2 py-1.5 text-xs bg-white border border-slate-300 rounded-md"
          >
            <option value="">All Dispute Types</option>
            {workbook.queryTypes.map((qt) => (
              <option key={qt.id} value={qt.typeQuery}>{qt.typeQuery}</option>
            ))}
          </select>
          <div className="flex items-center gap-1.5">
            <select
              value={statusFilter}
              onChange={(e) => setStatusFilter(e.target.value)}
              className="flex-1 px-2 py-1.5 text-xs bg-white border border-slate-300 rounded-md"
            >
              <option value="">All Statuses</option>
              {workbook.statuses.map((s) => (
                <option key={s.id} value={s.typeStatut}>{s.typeStatut}</option>
              ))}
            </select>
            <button
              type="button"
              onClick={() => {
                setSearch('');
                setCompanyFilter('');
                setSupplierFilter('');
                setOwnerFilter('');
                setTypeQueryFilter('');
                setStatusFilter('');
              }}
              className="px-2 py-1.5 bg-white border border-slate-300 hover:bg-slate-200 rounded-md text-slate-700 font-semibold"
              title="Clear filters"
            >
              <RotateCcw className="w-3.5 h-3.5" />
            </button>
          </div>
        </div>

        {/* Zero Horizontal Scroll Compact Grid */}
        <div className="max-h-[540px] overflow-y-auto report-scroll">
          <table className="w-full table-fixed text-left border-collapse text-[11px]">
            <thead className="sticky top-0 z-10 bg-slate-800 text-slate-100">
              <tr>
                <th className="py-2 px-1.5 font-semibold w-[11%]"><span className="inline-flex items-center gap-1"><Lock className="w-2.5 h-2.5 text-slate-400" />ID Query</span></th>
                <th className="py-2 px-1.5 font-semibold w-[7%]">Date / Age</th>
                <th className="py-2 px-1.5 font-semibold w-[5%]">Co.</th>
                <th className="py-2 px-1.5 font-semibold w-[13%]">Supplier</th>
                <th className="py-2 px-1.5 font-semibold w-[8%]">Resp.</th>
                <th className="py-2 px-1.5 font-semibold w-[6%]">PDF</th>
                <th className="py-2 px-1.5 font-semibold w-[8%]">N° Inv</th>
                <th className="py-2 px-1.5 font-semibold w-[7%] text-right">Amount</th>
                <th className="py-2 px-1.5 font-semibold w-[8%]">Job N°</th>
                <th className="py-2 px-1.5 font-semibold w-[6%] text-right">Diff</th>
                <th className="py-2 px-1.5 font-semibold w-[11%]">Comment</th>
                <th className={`py-2 px-1.5 font-semibold ${isAdmin ? 'w-[8%]' : 'w-[10%]'} bg-blue-950`}>Statut</th>
                {isAdmin && <th className="py-2 px-1 font-semibold w-[3%] text-center">Del</th>}
              </tr>
            </thead>
            <tbody className="divide-y divide-slate-200">
              {filtered.map((r) => {
                const ageInfo = getQuerySlaLevel(r.dateHourQuery, r.statut, sla);
                const isSel = selectedRow?.id === r.id;
                return (
                  <tr
                    key={r.id}
                    onClick={() => {
                      if (hasActiveTextSelection()) return;
                      handleSelectRow(r);
                    }}
                    className={`cursor-pointer ${
                      isSel ? 'bg-blue-50 ring-1 ring-inset ring-blue-300' : getSlaRowClass(ageInfo.level)
                    } ${updatingId === r.id ? 'opacity-60' : ''}`}
                  >
                    <td className="py-1.5 px-1.5 font-mono font-semibold text-blue-900 truncate" title={r.idQuery}>{r.idQuery}</td>
                    <td className={`py-1.5 px-1.5 font-mono truncate ${getSlaTextClass(ageInfo.level)}`} title={r.dateHourQuery}>
                      {r.dateHourQuery.slice(5, 10)} · {ageInfo.days}d
                    </td>
                    <td className="py-1.5 px-1.5 font-mono text-slate-800 truncate">{r.company}</td>
                    <td className="py-1.5 px-1.5 text-slate-900 truncate" title={r.supplier}>{r.supplier}</td>
                    <td className="py-1.5 px-1.5 text-slate-800 truncate" title={`${r.team} · ${r.responsable}`}>{r.responsable}</td>
                    <td
                      className="py-1.5 px-1.5 truncate"
                      onClick={(e) => {
                        e.stopPropagation();
                        handleSelectRow(r, true);
                      }}
                    >
                      <button
                        type="button"
                        className="text-blue-700 hover:text-blue-900 font-mono underline inline-flex items-center gap-0.5 max-w-full truncate"
                        title={r.browseLinkPdf}
                      >
                        <FileText className="w-3 h-3 shrink-0" />
                        <span>PDF</span>
                      </button>
                    </td>
                    <td className="py-1.5 px-1.5 font-mono text-slate-900 truncate">{r.nInvoice}</td>
                    <td className="py-1.5 px-1.5 font-mono tabular-nums text-right text-slate-900 truncate">{r.amount.toFixed(2)}</td>
                    <td className="py-1.5 px-1.5 font-mono text-slate-700 truncate" title={`${r.typeQuery} · ${r.jobNumber} · ${r.typeCharge}`}>
                      {r.jobNumber}
                    </td>
                    <td className="py-1.5 px-1.5 font-mono tabular-nums text-right font-semibold text-red-700 truncate">{r.differenceAmount.toFixed(2)}</td>
                    <td className="py-1.5 px-1.5 text-slate-600 truncate" title={r.comment}>{r.comment || '—'}</td>
                    <td className="py-1 px-1" onClick={(e) => e.stopPropagation()}>
                      <select
                        value={r.statut}
                        onChange={(e) => {
                          void handleStatusChange(r.id, e.target.value).catch(() => {});
                        }}
                        className="w-full px-1 py-1 border border-blue-700 rounded bg-white text-[11px] font-semibold text-slate-900 focus:outline-none"
                      >
                        {workbook.statuses.map((s) => (
                          <option key={s.id} value={s.typeStatut}>{s.typeStatut}</option>
                        ))}
                      </select>
                    </td>
                    {isAdmin && (
                      <td className="py-1 px-1 text-center" onClick={(e) => e.stopPropagation()}>
                        <button
                          type="button"
                          onClick={() => void handleDeleteRow(r)}
                          title={`Delete query line ${r.idQuery}`}
                          className="p-1 text-slate-400 hover:text-red-700 rounded"
                        >
                          <Trash2 className="w-3.5 h-3.5" />
                        </button>
                      </td>
                    )}
                  </tr>
                );
              })}
            </tbody>
          </table>
        </div>
      </div>

      {/* Query Identification Dossier + Status Audit Trail + Attached Source PDFs + ←/→ Swipe */}
      {selectedRow && canSplitPdf && (
        <div ref={dossierRef}>
          <PaperIdentificationDossier
            workbook={workbook}
            selectedQuery={selectedRow}
            currentIndex={selectedIndex}
            totalCount={filtered.length}
            canEditStatus
            onPrev={handlePrevRow}
            onNext={handleNextRow}
            onClose={() => setSelectedRow(null)}
            onStatusChange={handleStatusChange}
            onCommentChange={handleCommentChange}
          />
        </div>
      )}
    </div>
  );
};

interface QuerySearchViewProps {
  workbook: WorkbookData;
  user?: UserAccount;
  externalSearch?: string;
  onRefresh: () => Promise<void>;
  onPreviewPdf: (title: string, directPath: string, pdfId?: string) => void;
}

export const QuerySearchView: React.FC<QuerySearchViewProps> = ({
  workbook,
  user,
  externalSearch = '',
  onRefresh,
}) => {
  const isAdmin = !user || user.role === 'admin';
  const canExcel = isAdmin || !user?.viewPermissions || user.viewPermissions.includes('export_excel');
  const canPdf = isAdmin || !user?.viewPermissions || user.viewPermissions.includes('export_pdf');
  const canSplitPdf = isAdmin || !user?.viewPermissions || user.viewPermissions.includes('pdf_split');
  const [draftDate, setDraftDate] = useState('');
  const [draftSupplier, setDraftSupplier] = useState('');
  const [draftStatus, setDraftStatus] = useState('');
  const [draftQueryId, setDraftQueryId] = useState('');

  const [applied, setApplied] = useState({
    date: '',
    supplier: '',
    status: '',
    queryId: '',
  });
  const [refreshing, setRefreshing] = useState(false);
  const [selectedRow, setSelectedRow] = useState<QueryLineRecord | null>(
    workbook.queries[0] || null
  );
  const dossierRef = useRef<HTMLDivElement | null>(null);

  const hdrQuery = externalSearch.trim().toLowerCase();

  const results = useMemo(() => {
    return workbook.queries.filter((r) => {
      if (applied.date && !r.dateHourQuery.startsWith(applied.date)) return false;
      if (applied.supplier && r.supplier !== applied.supplier) return false;
      if (applied.status && r.statut !== applied.status) return false;
      if (applied.queryId && !r.idQuery.toLowerCase().includes(applied.queryId.toLowerCase())) return false;
      if (hdrQuery) {
        return `${r.idQuery} ${r.company} ${r.supplier} ${r.nInvoice} ${r.jobNumber} ${r.responsable} ${r.typeQuery} ${r.statut} ${r.comment || ''}`
          .toLowerCase()
          .includes(hdrQuery);
      }
      return true;
    });
  }, [workbook.queries, applied, hdrQuery]);

  const selectedIndex = useMemo(() => {
    if (!selectedRow) return -1;
    return results.findIndex((r) => r.id === selectedRow.id);
  }, [results, selectedRow]);

  const handlePrevRow = () => {
    if (results.length === 0) return;
    const idx = selectedIndex <= 0 ? results.length - 1 : selectedIndex - 1;
    setSelectedRow(results[idx]);
  };

  const handleNextRow = () => {
    if (results.length === 0) return;
    const idx = selectedIndex < 0 || selectedIndex >= results.length - 1 ? 0 : selectedIndex + 1;
    setSelectedRow(results[idx]);
  };

  const summary = useMemo(() => {
    const amt = results.reduce((a, b) => a + (Number(b.amount) || 0), 0);
    const diff = results.reduce((a, b) => a + (Number(b.differenceAmount) || 0), 0);
    return { amt, diff };
  }, [results]);

  const sla = workbook.slaSettings;

  return (
    <div className="space-y-4">
      <div className="bg-white border border-slate-200 rounded-lg overflow-hidden">
        <div className="sticky top-0 z-20 bg-slate-900 text-white px-4 py-3 border-b border-slate-800 flex flex-wrap items-center justify-between gap-3">
          <div>
            <h2 className="text-sm font-semibold">QUERY SEARCH · Reporting &amp; Audit View (tblQuerySearch)</h2>
            <p className="text-[11px] text-slate-400">
              Matching Lines: <strong className="font-mono text-white">{results.length}</strong> · Total Billed: <strong className="font-mono text-white">{summary.amt.toFixed(2)}</strong> · Variance: <strong className="font-mono text-amber-300">{summary.diff.toFixed(2)}</strong>
            </p>
          </div>
          <div className="flex flex-wrap items-center gap-2">
            <button
              type="button"
              disabled={refreshing}
              onClick={async () => {
                setRefreshing(true);
                await onRefresh();
                setRefreshing(false);
              }}
              className="px-3 py-1.5 text-xs font-medium bg-slate-800 hover:bg-slate-700 border border-slate-700 rounded-md flex items-center gap-1.5"
            >
              <RefreshCw className={`w-3.5 h-3.5 ${refreshing ? 'animate-spin' : ''}`} />
              Refresh Data
            </button>
            <button
              type="button"
              onClick={() =>
                exportTableToCsv(
                  'tblQuerySearch.csv',
                  [
                    'ID query', 'Date and hour query', 'Company', 'Supplier', 'Team', 'Responsable',
                    'Number invoices/query', 'Browse link to select PDF', 'N invoice', 'Date invoice',
                    'Amount', 'Type query', 'Job number', 'Type charge', 'Difference amount', 'Comment', 'Statut',
                  ],
                  results.map((r) => [
                    r.idQuery, r.dateHourQuery, r.company, r.supplier, r.team, r.responsable,
                    r.numberInvoicesQuery, r.browseLinkPdf, r.nInvoice, r.dateInvoice,
                    r.amount, r.typeQuery, r.jobNumber, r.typeCharge, r.differenceAmount, r.comment || '', r.statut,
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
                    'tblQuerySearch.xls',
                    'tblQuerySearch',
                    [
                      'ID query', 'Date and hour query', 'Company', 'Supplier', 'Team', 'Responsable',
                      'Number invoices/query', 'Browse link to select PDF', 'N invoice', 'Date invoice',
                      'Amount', 'Type query', 'Job number', 'Type charge', 'Difference amount', 'Comment', 'Statut',
                    ],
                    results.map((r) => [
                      r.idQuery, r.dateHourQuery, r.company, r.supplier, r.team, r.responsable,
                      r.numberInvoicesQuery, r.browseLinkPdf, r.nInvoice, r.dateInvoice,
                      r.amount, r.typeQuery, r.jobNumber, r.typeCharge, r.differenceAmount, r.comment || '', r.statut,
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
                    'tblQuerySearch.pdf',
                    'QUERY SEARCH Results (tblQuerySearch)',
                    ['ID Query', 'Date', 'Co.', 'Supplier', 'Resp.', 'N Inv', 'Amount', 'Diff', 'Job N', 'Comment', 'Statut'],
                    results.map((r) => [
                      r.idQuery, r.dateHourQuery.slice(0, 10), r.company, r.supplier, r.responsable,
                      r.nInvoice, r.amount.toFixed(2), r.differenceAmount.toFixed(2), r.jobNumber, r.comment || '-', r.statut,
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

        {/* Frozen Filter Criteria Bar */}
        <div className="sticky top-[56px] z-20 bg-slate-100 px-4 py-2.5 border-b border-slate-200 flex flex-wrap items-end gap-3">
          <div>
            <label className="block text-[11px] font-semibold text-slate-600 mb-1">Date query</label>
            <input
              type="date"
              value={draftDate}
              onChange={(e) => setDraftDate(e.target.value)}
              className="px-2.5 py-1 text-xs font-mono bg-white border border-slate-300 rounded-md"
            />
          </div>
          <div className="min-w-[180px]">
            <label className="block text-[11px] font-semibold text-slate-600 mb-1">Supplier</label>
            <select
              value={draftSupplier}
              onChange={(e) => setDraftSupplier(e.target.value)}
              className="w-full px-2.5 py-1 text-xs bg-white border border-slate-300 rounded-md"
            >
              <option value="">All Suppliers</option>
              {workbook.suppliers.map((s) => (
                <option key={s.id} value={s.supplierName}>{s.supplierName}</option>
              ))}
            </select>
          </div>
          <div className="min-w-[140px]">
            <label className="block text-[11px] font-semibold text-slate-600 mb-1">Statut</label>
            <select
              value={draftStatus}
              onChange={(e) => setDraftStatus(e.target.value)}
              className="w-full px-2.5 py-1 text-xs bg-white border border-slate-300 rounded-md"
            >
              <option value="">All Statuses</option>
              {workbook.statuses.map((s) => (
                <option key={s.id} value={s.typeStatut}>{s.typeStatut}</option>
              ))}
            </select>
          </div>
          <div>
            <label className="block text-[11px] font-semibold text-slate-600 mb-1">ID query</label>
            <input
              type="text"
              value={draftQueryId}
              onChange={(e) => setDraftQueryId(e.target.value)}
              placeholder="2612270001"
              className="px-2.5 py-1 text-xs font-mono bg-white border border-slate-300 rounded-md w-40"
            />
          </div>

          <button
            type="button"
            onClick={() =>
              setApplied({
                date: draftDate,
                supplier: draftSupplier,
                status: draftStatus,
                queryId: draftQueryId.trim(),
              })
            }
            className="px-3.5 py-1.5 text-xs font-semibold text-white bg-blue-800 hover:bg-blue-900 rounded-md flex items-center gap-1.5"
          >
            <Filter className="w-3.5 h-3.5" />
            Apply Filters
          </button>

          <button
            type="button"
            onClick={() => {
              setDraftDate('');
              setDraftSupplier('');
              setDraftStatus('');
              setDraftQueryId('');
              setApplied({ date: '', supplier: '', status: '', queryId: '' });
            }}
            className="px-3 py-1.5 text-xs font-medium text-slate-700 bg-white border border-slate-300 hover:bg-slate-50 rounded-md flex items-center gap-1.5"
          >
            <RotateCcw className="w-3.5 h-3.5" />
            Clear
          </button>

          <span className="ml-auto text-xs font-mono text-slate-600">{results.length} matching lines</span>
        </div>

        <div className="max-h-[520px] overflow-y-auto report-scroll">
          <table className="w-full table-fixed text-left border-collapse text-[11px]">
            <thead className="sticky top-0 z-10 bg-slate-800 text-slate-100">
              <tr>
                <th className="py-2 px-1.5 font-semibold w-[11%]">ID Query</th>
                <th className="py-2 px-1.5 font-semibold w-[8%]">Date / Age</th>
                <th className="py-2 px-1.5 font-semibold w-[5%]">Co.</th>
                <th className="py-2 px-1.5 font-semibold w-[14%]">Supplier</th>
                <th className="py-2 px-1.5 font-semibold w-[9%]">Resp.</th>
                <th className="py-2 px-1.5 font-semibold w-[6%]">PDF</th>
                <th className="py-2 px-1.5 font-semibold w-[8%]">N° Inv</th>
                <th className="py-2 px-1.5 font-semibold w-[7%] text-right">Amount</th>
                <th className="py-2 px-1.5 font-semibold w-[7%] text-right">Diff</th>
                <th className="py-2 px-1.5 font-semibold w-[8%]">Job N°</th>
                <th className="py-2 px-1.5 font-semibold w-[9%]">Comment</th>
                <th className="py-2 px-1.5 font-semibold w-[8%]">Statut</th>
              </tr>
            </thead>
            <tbody className="divide-y divide-slate-200">
              {results.length === 0 ? (
                <tr>
                  <td colSpan={12} className="py-10 text-center text-slate-500">
                    No invoice lines match the selected search criteria.
                  </td>
                </tr>
              ) : (
                results.map((r) => {
                  const ageInfo = getQuerySlaLevel(r.dateHourQuery, r.statut, sla);
                  return (
                    <tr
                      key={r.id}
                      onClick={() => {
                        if (hasActiveTextSelection()) return;
                        setSelectedRow(r);
                      }}
                      className={`cursor-pointer ${getSlaRowClass(ageInfo.level)}`}
                    >
                      <td className="py-1.5 px-1.5 font-mono font-semibold text-blue-900 truncate">{r.idQuery}</td>
                      <td className={`py-1.5 px-1.5 font-mono truncate ${getSlaTextClass(ageInfo.level)}`}>
                        {r.dateHourQuery.slice(5, 10)} · {ageInfo.days}d
                      </td>
                      <td className="py-1.5 px-1.5 font-mono text-slate-800 truncate">{r.company}</td>
                      <td className="py-1.5 px-1.5 text-slate-900 truncate" title={r.supplier}>{r.supplier}</td>
                      <td className="py-1.5 px-1.5 text-slate-700 truncate">{r.responsable}</td>
                      <td
                        className="py-1.5 px-1.5 truncate"
                        onClick={(e) => {
                          e.stopPropagation();
                          setSelectedRow(r);
                          window.setTimeout(() => {
                            dossierRef.current?.scrollIntoView({ behavior: 'smooth', block: 'start' });
                          }, 60);
                        }}
                      >
                        <button
                          type="button"
                          className="text-blue-700 hover:text-blue-900 font-mono underline inline-flex items-center gap-0.5"
                          title={r.browseLinkPdf}
                        >
                          <FileText className="w-3 h-3" />
                          <span>PDF</span>
                        </button>
                      </td>
                      <td className="py-1.5 px-1.5 font-mono text-slate-800 truncate">{r.nInvoice}</td>
                      <td className="py-1.5 px-1.5 font-mono tabular-nums text-right text-slate-800 truncate">
                        {r.amount.toFixed(2)}
                      </td>
                      <td className="py-1.5 px-1.5 font-mono tabular-nums text-right font-semibold text-red-700 truncate">
                        {r.differenceAmount.toFixed(2)}
                      </td>
                      <td className="py-1.5 px-1.5 font-mono text-slate-700 truncate">{r.jobNumber}</td>
                      <td className="py-1.5 px-1.5 text-slate-600 truncate" title={r.comment}>{r.comment || '—'}</td>
                      <td className="py-1.5 px-1.5 font-semibold text-slate-900 truncate">{r.statut}</td>
                    </tr>
                  );
                })
              )}
            </tbody>
          </table>
        </div>
      </div>

      {/* Query Identification Dossier + Status Audit Trail + Source PDFs + ←/→ Swipe */}
      {selectedRow && canSplitPdf && (
        <div ref={dossierRef}>
          <PaperIdentificationDossier
            workbook={workbook}
            selectedQuery={selectedRow}
            currentIndex={selectedIndex}
            totalCount={results.length}
            onPrev={handlePrevRow}
            onNext={handleNextRow}
            onClose={() => setSelectedRow(null)}
          />
        </div>
      )}
    </div>
  );
};
