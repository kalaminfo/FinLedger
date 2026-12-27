import React, { useMemo, useRef, useState } from 'react';
import * as XLSX from 'xlsx';
import {
  AlertCircle,
  ArrowLeft,
  Building2,
  CheckCircle2,
  ChevronLeft,
  ChevronRight,
  Download,
  Eye,
  FileSpreadsheet,
  FileText,
  FolderOpen,
  FolderUp,
  Grid2x2,
  Inbox,
  LayoutGrid,
  List,
  Maximize2,
  Paperclip,
  Plus,
  RotateCcw,
  Save,
  Sparkles,
  Trash2,
  Truck,
  X,
} from 'lucide-react';
import type {
  BasketFileItem,
  DraftRecord,
  QueryLineRecord,
  RequestLineRecord,
  UserAccount,
  WorkbookData,
} from '../types';
import { api } from '../utils/api';
import {
  resolveScenarioRule,
} from '../utils/scenarioMatrix';
import {
  countCommentChars,
  findDuplicateInvoiceForSupplier,
  MIN_COMMENT_CHARS,
} from '../utils/validation';
import { ExcelPreviewPane } from './ExcelPreviewPane';
import { InlinePdfPane } from './PdfControls';
import { ResponsibleMultiAutocomplete } from './ResponsibleMultiAutocomplete';
import { SupplierAZSelect } from './SupplierAZSelect';

interface DocumentBasketPanelProps {
  workbook: WorkbookData;
  user: UserAccount;
  onBasketUpdated: (items: BasketFileItem[]) => void;
  onQuerySaved: (rows: QueryLineRecord[], newCounter: number) => void;
  onRequestSaved: (rows: RequestLineRecord[], newCounter: number) => void;
  onDraftAdded: (draft: DraftRecord) => void;
}

interface CaseChargeLine {
  id: string;
  jobNumber: string;
  typeCharge: string;
  lineAmount: string;
  differenceAmount: string;
  comment: string;
}

interface WizardCaseState {
  caseIndex: number;
  basketId: string;
  fileName: string;
  pdfId?: string;
  browseLinkPdf: string;
  concern: string;
  typeName: string;
  followUpTarget: 'Supplier' | 'Colleague' | 'Both';
  refAZ: string;
  nInvoice: string;
  dateInvoice: string;
  totalAmount: string;
  chargeLines: CaseChargeLine[];
  aiNote?: string;
}

interface AiExtractResponse {
  fileName: string;
  extracted: {
    invoiceNumber: string;
    invoiceDate: string;
    totalAmount: number;
    currency: string;
    supplierName: string;
    jobNumbers: string[];
    chargeLines: Array<{
      jobNumber: string;
      description: string;
      typeCharge: string;
      amount: number;
    }>;
    confidenceNote: string;
  };
}

function makeChargeLine(seed?: Partial<CaseChargeLine>): CaseChargeLine {
  return {
    id: `cl-${Date.now()}-${Math.random().toString(36).slice(2, 7)}`,
    jobNumber: seed?.jobNumber || '',
    typeCharge: seed?.typeCharge || '',
    lineAmount: seed?.lineAmount || '',
    differenceAmount: seed?.differenceAmount || '',
    comment: seed?.comment || '',
  };
}

type BasketViewSize = 'list' | 'small' | 'medium' | 'large' | 'xl';

function formatBytes(bytes: number): string {
  if (!bytes || bytes < 1024) return `${bytes || 0} B`;
  if (bytes < 1024 * 1024) return `${(bytes / 1024).toFixed(1)} KB`;
  return `${(bytes / (1024 * 1024)).toFixed(2)} MB`;
}

function calcElapsedHours(dateStr?: string): number {
  if (!dateStr) return 0;
  const iso = dateStr.includes('T') ? dateStr : dateStr.replace(' ', 'T');
  const ms = Date.parse(iso);
  if (!Number.isFinite(ms)) return 0;
  return Math.max(0, (Date.now() - ms) / (1000 * 60 * 60));
}

function formatDurationBadge(hours: number): string {
  if (hours < 1) return `${Math.max(1, Math.round(hours * 60))}m`;
  if (hours < 48) return `${hours.toFixed(1)}h`;
  return `${(hours / 24).toFixed(1)}d`;
}

export const DocumentBasketPanel: React.FC<DocumentBasketPanelProps> = ({
  workbook,
  user,
  onBasketUpdated,
  onQuerySaved,
  onRequestSaved,
  onDraftAdded,
}) => {
  const isAdmin = user.role === 'admin';
  const canQuery = isAdmin || user.permissions.includes('new_query');
  const canDraft = isAdmin || user.permissions.includes('draft');
  const canRequest = isAdmin || user.permissions.includes('new_request');

  const inputRef = useRef<HTMLInputElement>(null);
  const [dragging, setDragging] = useState(false);
  const [uploading, setUploading] = useState(false);
  const [notice, setNotice] = useState('');
  const [err, setErr] = useState('');

  // Hierarchical Navigation: null = Company grid, activeCompany != null & activeSupplier == null = Supplier grid, both set = Files view
  const [activeCompany, setActiveCompany] = useState<string | null>(null);
  const [activeSupplier, setActiveSupplier] = useState<string | null>(null);
  const [viewSize, setViewSize] = useState<BasketViewSize>('medium');

  const [selectedIds, setSelectedIds] = useState<string[]>([]);
  const [activePreviewId, setActivePreviewId] = useState<string | null>(null);
  const [previewItem, setPreviewItem] = useState<BasketFileItem | null>(null);

  // Drop-to-root Company -> Supplier assignment modal
  const [pendingDropFiles, setPendingDropFiles] = useState<File[] | null>(null);
  const [dropCompany, setDropCompany] = useState('');
  const [dropSupplier, setDropSupplier] = useState('');

  // Delete confirmation modal (single OR multiple)
  const [confirmDeleteItems, setConfirmDeleteItems] = useState<BasketFileItem[] | null>(null);
  const [deleting, setDeleting] = useState(false);

  // Compact Tabbed Multi-Case / Multi-Line Wizard state
  const [wizardKind, setWizardKind] = useState<'Query' | 'Draft' | 'Request' | null>(null);
  const [activeWizardIdx, setActiveWizardIdx] = useState(0);
  const [concern, setConcern] = useState('');
  const [concernFilter, setConcernFilter] = useState('');
  const [company, setCompany] = useState('');
  const [supplier, setSupplier] = useState('');
  const [companyLocked, setCompanyLocked] = useState(false);
  const [supplierLocked, setSupplierLocked] = useState(false);
  const [responsable, setResponsable] = useState('');
  const [cases, setCases] = useState<WizardCaseState[]>([]);
  const [savingWizard, setSavingWizard] = useState(false);
  const [wizardError, setWizardError] = useState('');

  // AI Auto-Extract toggle + per-case undo backup snapshot
  const [aiEnabled, setAiEnabled] = useState(false);
  const [aiLoading, setAiLoading] = useState(false);
  const [aiMessage, setAiMessage] = useState('');
  const [aiBackups, setAiBackups] = useState<Record<string, WizardCaseState>>({});

  const allPendingFiles = useMemo(
    () => (workbook.basketFiles || []).filter((b) => b.status === 'pending'),
    [workbook.basketFiles]
  );

  // Group pending files by Company (include every configured company + Unassigned if any)
  const companyBaskets = useMemo(() => {
    const map = new Map<string, { company: string; code: string; pendingCount: number; suppliers: Set<string> }>();
    for (const c of workbook.companies) {
      map.set(c.company, { company: c.company, code: c.codeAzyra, pendingCount: 0, suppliers: new Set() });
    }
    for (const f of allPendingFiles) {
      const co = (f.company || '').trim() || 'Unassigned';
      if (!map.has(co)) {
        map.set(co, { company: co, code: co === 'Unassigned' ? '—' : '', pendingCount: 0, suppliers: new Set() });
      }
      const entry = map.get(co)!;
      entry.pendingCount += 1;
      if (f.supplier) entry.suppliers.add(f.supplier);
    }
    return Array.from(map.values()).sort((a, b) => {
      if (b.pendingCount !== a.pendingCount) return b.pendingCount - a.pendingCount;
      return a.company.localeCompare(b.company);
    });
  }, [workbook.companies, allPendingFiles]);

  // Supplier baskets inside the currently opened Company
  const supplierBaskets = useMemo(() => {
    if (!activeCompany) return [];
    const map = new Map<string, { supplier: string; pendingCount: number; oldestHours: number }>();
    // Include suppliers configured under this company
    for (const s of workbook.suppliers) {
      if (s.company === activeCompany) {
        map.set(s.supplierName, { supplier: s.supplierName, pendingCount: 0, oldestHours: 0 });
      }
    }
    for (const f of allPendingFiles) {
      const fCo = (f.company || '').trim() || 'Unassigned';
      if (fCo !== activeCompany) continue;
      const sup = (f.supplier || '').trim() || 'Unassigned Supplier';
      if (!map.has(sup)) {
        map.set(sup, { supplier: sup, pendingCount: 0, oldestHours: 0 });
      }
      const entry = map.get(sup)!;
      entry.pendingCount += 1;
      const hrs = calcElapsedHours(f.uploadedAt);
      if (hrs > entry.oldestHours) entry.oldestHours = hrs;
    }
    return Array.from(map.values()).sort((a, b) => {
      if (b.pendingCount !== a.pendingCount) return b.pendingCount - a.pendingCount;
      return a.supplier.localeCompare(b.supplier);
    });
  }, [activeCompany, workbook.suppliers, allPendingFiles]);

  // Files inside the active Company + Supplier basket
  const visibleItems = useMemo(() => {
    if (!activeCompany || !activeSupplier) return [];
    return allPendingFiles.filter((f) => {
      const fCo = (f.company || '').trim() || 'Unassigned';
      const fSup = (f.supplier || '').trim() || 'Unassigned Supplier';
      return fCo === activeCompany && fSup === activeSupplier;
    });
  }, [activeCompany, activeSupplier, allPendingFiles]);

  const selectedItems = useMemo(
    () => visibleItems.filter((b) => selectedIds.includes(b.id)),
    [visibleItems, selectedIds]
  );

  // Suppliers filtered by dropCompany (for root drop modal)
  const dropSuppliers = useMemo(() => {
    if (!dropCompany) return [];
    return workbook.suppliers.filter((s) => s.company === dropCompany);
  }, [workbook.suppliers, dropCompany]);

  // Suppliers filtered by wizard company
  const filteredSuppliers = useMemo(() => {
    if (!company) return [];
    return workbook.suppliers.filter((s) => s.company === company);
  }, [workbook.suppliers, company]);

  // Authorized Concerns from Admin Scenario Matrix (1,000 scenarios)
  const authorizedConcerns = useMemo(() => {
    if (!wizardKind) return [];
    const seen = new Map<string, string>();
    const matrix = workbook.scenarioMatrix || [];
    for (const rule of matrix) {
      const scopeOk =
        rule.appliesTo === wizardKind ||
        (wizardKind !== 'Draft' && rule.appliesTo === 'Both');
      if (!scopeOk) continue;
      const vis = String(rule.visibleTo || '').trim().toLowerCase();
      if (!isAdmin && (vis.includes('admin only') || vis.includes('restricted'))) continue;
      const cName = String(rule.concern || '').trim();
      if (cName && !seen.has(cName.toLowerCase())) {
        seen.set(cName.toLowerCase(), cName);
      }
    }
    return Array.from(seen.values());
  }, [workbook.scenarioMatrix, wizardKind, isAdmin]);

  const filteredConcerns = useMemo(() => {
    const q = concernFilter.trim().toLowerCase();
    if (!q) return authorizedConcerns.slice(0, 200);
    return authorizedConcerns.filter((c) => c.toLowerCase().includes(q)).slice(0, 200);
  }, [authorizedConcerns, concernFilter]);

  const getAuthorizedTypesForConcern = (cName: string) => {
    if (!wizardKind || !cName) return [];
    const cLow = cName.trim().toLowerCase();
    const out: string[] = [];
    const seen = new Set<string>();
    for (const r of workbook.scenarioMatrix || []) {
      const scopeOk =
        r.appliesTo === wizardKind ||
        (wizardKind !== 'Draft' && r.appliesTo === 'Both');
      if (!scopeOk) continue;
      if (String(r.concern || '').trim().toLowerCase() !== cLow) continue;
      if (!seen.has(r.typeQuery.toLowerCase())) {
        seen.add(r.typeQuery.toLowerCase());
        out.push(r.typeQuery);
      }
    }
    return out;
  };

  const uploadFilesWithTarget = async (files: File[], targetCompany: string, targetSupplier: string) => {
    if (!files.length) return;
    setErr('');
    setNotice('');
    setUploading(true);
    try {
      const encoded = await Promise.all(
        files.map(async (file) => {
          const base64Data = await new Promise<string>((resolve, reject) => {
            const reader = new FileReader();
            reader.onload = () => resolve(String(reader.result || ''));
            reader.onerror = () => reject(new Error(`Failed to read ${file.name}`));
            reader.readAsDataURL(file);
          });
          return {
            fileName: file.name,
            mimeType: file.type || 'application/octet-stream',
            base64Data,
            company: targetCompany,
            supplier: targetSupplier,
          };
        })
      );
      const res = await api.request<{ items: BasketFileItem[]; basketFiles: BasketFileItem[] }>(
        '/api/basket',
        {
          method: 'POST',
          body: JSON.stringify({
            company: targetCompany,
            supplier: targetSupplier,
            files: encoded,
          }),
        }
      );
      onBasketUpdated(res.basketFiles);
      setActiveCompany(targetCompany);
      setActiveSupplier(targetSupplier);
      setSelectedIds([]);
      setNotice(`Added ${res.items.length} file(s) into ${targetCompany} → ${targetSupplier} basket.`);
    } catch (e) {
      setErr(e instanceof Error ? e.message : 'Failed to upload files into Basket.');
    } finally {
      setUploading(false);
    }
  };

  // Triggered when user drops or picks files anywhere in the Basket
  const handleFilesSelected = (fileList: FileList | File[]) => {
    const arr = Array.from(fileList || []);
    if (!arr.length) return;
    if (activeCompany && activeSupplier && activeCompany !== 'Unassigned' && activeSupplier !== 'Unassigned Supplier') {
      void uploadFilesWithTarget(arr, activeCompany, activeSupplier);
    } else {
      // Prompt user to choose Company then Supplier so files go into the exact basket
      setPendingDropFiles(arr);
      setDropCompany(activeCompany && activeCompany !== 'Unassigned' ? activeCompany : '');
      setDropSupplier('');
    }
  };

  const handleConfirmDropTarget = async (e: React.FormEvent) => {
    e.preventDefault();
    if (!pendingDropFiles || !dropCompany || !dropSupplier) return;
    const files = pendingDropFiles;
    setPendingDropFiles(null);
    await uploadFilesWithTarget(files, dropCompany, dropSupplier);
  };

  const handleConfirmDelete = async () => {
    if (!confirmDeleteItems || confirmDeleteItems.length === 0) return;
    setDeleting(true);
    setErr('');
    try {
      const ids = confirmDeleteItems.map((it) => it.id);
      if (ids.length === 1) {
        const res = await api.request<{ basketFiles: BasketFileItem[] }>(
          `/api/basket/${encodeURIComponent(ids[0])}`,
          { method: 'DELETE' }
        );
        onBasketUpdated(res.basketFiles);
      } else {
        const res = await api.request<{ deletedCount: number; basketFiles: BasketFileItem[] }>(
          '/api/basket/bulk-delete',
          { method: 'POST', body: JSON.stringify({ ids }) }
        );
        onBasketUpdated(res.basketFiles);
      }
      setSelectedIds((prev) => prev.filter((id) => !ids.includes(id)));
      if (previewItem && ids.includes(previewItem.id)) setPreviewItem(null);
      setNotice(`Removed ${ids.length} file(s) from Basket.`);
    } catch (e) {
      setErr(e instanceof Error ? e.message : 'Unable to delete selected basket file(s).');
    } finally {
      setDeleting(false);
      setConfirmDeleteItems(null);
    }
  };

  const handleExportBasketExcelReport = () => {
    const scopeFiles = (workbook.basketFiles || []).filter((f) => {
      if (activeCompany) {
        const fCo = (f.company || '').trim() || 'Unassigned';
        if (fCo !== activeCompany) return false;
      }
      if (activeSupplier) {
        const fSup = (f.supplier || '').trim() || 'Unassigned Supplier';
        if (fSup !== activeSupplier) return false;
      }
      return true;
    });

    const dataRows = scopeFiles.map((f) => {
      const hrs = f.status === 'pending' ? calcElapsedHours(f.uploadedAt) : 0;
      let identifiedHrs = '';
      if (f.status === 'assigned' && f.uploadedAt && f.identifiedAt) {
        const uMs = Date.parse(f.uploadedAt.replace(' ', 'T'));
        const iMs = Date.parse(f.identifiedAt.replace(' ', 'T'));
        if (Number.isFinite(uMs) && Number.isFinite(iMs)) {
          identifiedHrs = ((Math.max(0, iMs - uMs)) / 3600000).toFixed(2);
        }
      }
      return {
        FileName: f.fileName,
        Company: f.company || 'Unassigned',
        Supplier: f.supplier || 'Unassigned Supplier',
        Status: f.status === 'pending' ? 'Unidentified (In Basket)' : `Identified (${f.assignedKind || ''} ${f.assignedRef || ''})`,
        DroppedAt: f.uploadedAt,
        UploadedBy: f.uploadedBy,
        HoursStillUnidentified: f.status === 'pending' ? Number(hrs.toFixed(2)) : 0,
        DaysStillUnidentified: f.status === 'pending' ? Number((hrs / 24).toFixed(2)) : 0,
        IdentifiedAt: f.identifiedAt || '',
        IdentifiedBy: f.identifiedBy || '',
        TurnaroundHours: identifiedHrs,
        SizeKB: Number((f.byteSize / 1024).toFixed(1)),
      };
    });

    const ws = XLSX.utils.json_to_sheet(dataRows);
    const wbOut = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wbOut, ws, 'Basket Report');
    const stamp = new Date().toISOString().slice(0, 10);
    XLSX.writeFile(wbOut, `FinLedger_Basket_Aging_Report_${stamp}.xlsx`);
  };

  const toggleSelect = (id: string) => {
    setSelectedIds((prev) => (prev.includes(id) ? prev.filter((x) => x !== id) : [...prev, id]));
  };

  const openWizard = (kind: 'Query' | 'Draft' | 'Request') => {
    if (selectedItems.length === 0) return;
    setWizardError('');
    setAiMessage('');
    setAiEnabled(false);
    setAiBackups({});
    setConcernFilter('');
    setWizardKind(kind);
    setActiveWizardIdx(0);
    setConcern('');
    const preCo = activeCompany && activeCompany !== 'Unassigned' ? activeCompany : '';
    const preSup = activeSupplier && activeSupplier !== 'Unassigned Supplier' ? activeSupplier : '';
    setCompany(preCo);
    setSupplier(preSup);
    setCompanyLocked(Boolean(preCo));
    setSupplierLocked(Boolean(preSup));
    setResponsable('');
    setCases(
      selectedItems.map((item, idx) => ({
        caseIndex: idx + 1,
        basketId: item.id,
        fileName: item.fileName,
        pdfId: item.pdfId,
        browseLinkPdf: item.storagePath ? `basket/${item.storagePath}` : item.fileName,
        concern: '',
        typeName: '',
        followUpTarget: 'Supplier',
        refAZ: '',
        nInvoice: '',
        dateInvoice: '', // ALWAYS empty by default
        totalAmount: '',
        chargeLines: [makeChargeLine()],
      }))
    );
  };

  const handleWizardGlobalConcernChange = (nextConcern: string) => {
    setConcern(nextConcern);
    setWizardError('');
    if (!wizardKind || !nextConcern) return;
    const defaultType = getAuthorizedTypesForConcern(nextConcern)[0] || '';
    setCases((prev) =>
      prev.map((cs) => ({
        ...cs,
        concern: nextConcern,
        typeName: defaultType,
      }))
    );
  };

  const updateCase = (idx: number, patch: Partial<WizardCaseState>) => {
    setCases((prev) => prev.map((c, i) => (i === idx ? { ...c, ...patch } : c)));
  };

  const updateCaseChargeLine = (caseIdx: number, lineId: string, patch: Partial<CaseChargeLine>) => {
    setCases((prev) =>
      prev.map((c, i) =>
        i === caseIdx
          ? {
              ...c,
              chargeLines: c.chargeLines.map((cl) => (cl.id === lineId ? { ...cl, ...patch } : cl)),
            }
          : c
      )
    );
  };

  const addChargeLine = (caseIdx: number) => {
    setCases((prev) =>
      prev.map((c, i) =>
        i === caseIdx ? { ...c, chargeLines: [...c.chargeLines, makeChargeLine()] } : c
      )
    );
  };

  const removeChargeLine = (caseIdx: number, lineId: string) => {
    setCases((prev) =>
      prev.map((c, i) =>
        i === caseIdx
          ? {
              ...c,
              chargeLines: c.chargeLines.length > 1 ? c.chargeLines.filter((cl) => cl.id !== lineId) : c.chargeLines,
            }
          : c
      )
    );
  };

  const matchChargeType = (rawType: string): string => {
    if (!rawType) return '';
    const low = rawType.trim().toLowerCase();
    const exact = workbook.chargeTypes.find((ct) => ct.typeCharge.toLowerCase() === low);
    if (exact) return exact.typeCharge;
    const partial = workbook.chargeTypes.find(
      (ct) => ct.typeCharge.toLowerCase().includes(low) || low.includes(ct.typeCharge.toLowerCase())
    );
    return partial?.typeCharge || '';
  };

  // Single Toggle: ON = extract active case with Gemini AI & auto-fill, OFF = revert/ignore
  const handleToggleAiExtract = async (caseIdx: number) => {
    const targetCase = cases[caseIdx];
    if (!targetCase) return;
    setWizardError('');

    if (aiBackups[targetCase.basketId]) {
      // Revert/Ignore auto-filled values back to previous snapshot
      const backup = aiBackups[targetCase.basketId];
      setCases((prev) => prev.map((c, i) => (i === caseIdx ? backup : c)));
      setAiBackups((prev) => {
        const next = { ...prev };
        delete next[targetCase.basketId];
        return next;
      });
      setAiEnabled(false);
      setAiMessage(`Ignored AI values for Case #${targetCase.caseIndex} — restored manual fields.`);
      return;
    }

    setAiEnabled(true);
    setAiLoading(true);
    setAiMessage(`Analyzing ${targetCase.fileName} with Gemini AI...`);
    try {
      const res = await api.request<AiExtractResponse>('/api/ai/extract-invoice', {
        method: 'POST',
        body: JSON.stringify({ basketId: targetCase.basketId }),
      });
      const ex = res.extracted;
      // Save manual backup before applying extracted values
      setAiBackups((prev) => ({
        ...prev,
        [targetCase.basketId]: JSON.parse(JSON.stringify(targetCase)) as WizardCaseState,
      }));

      const builtLines: CaseChargeLine[] =
        ex.chargeLines && ex.chargeLines.length > 0
          ? ex.chargeLines.map((cl) =>
              makeChargeLine({
                jobNumber: cl.jobNumber || ex.jobNumbers[0] || '',
                typeCharge: matchChargeType(cl.typeCharge),
                lineAmount: cl.amount ? String(cl.amount) : '',
                comment: cl.description || '',
              })
            )
          : ex.jobNumbers && ex.jobNumbers.length > 0
            ? ex.jobNumbers.map((jn) => makeChargeLine({ jobNumber: jn }))
            : targetCase.chargeLines;

      updateCase(caseIdx, {
        nInvoice: ex.invoiceNumber || targetCase.nInvoice,
        dateInvoice: ex.invoiceDate || targetCase.dateInvoice,
        totalAmount: ex.totalAmount > 0 ? String(ex.totalAmount) : targetCase.totalAmount,
        chargeLines: builtLines,
        aiNote: ex.confidenceNote || `Extracted ${builtLines.length} line(s) (${ex.currency})`,
      });
      setAiMessage(
        `AI extracted Case #${targetCase.caseIndex}: Inv "${ex.invoiceNumber || '—'}", Date "${ex.invoiceDate || '—'}", Total ${ex.totalAmount || 0} ${ex.currency}, ${builtLines.length} line(s). Click toggle again to Ignore & Revert.`
      );
    } catch (e) {
      setAiEnabled(false);
      setAiMessage('');
      setWizardError(e instanceof Error ? e.message : 'AI invoice extraction failed.');
    } finally {
      setAiLoading(false);
    }
  };

  const caseRules = useMemo(() => {
    if (!wizardKind) return [];
    return cases.map((cs) =>
      resolveScenarioRule(workbook.scenarioMatrix, cs.typeName, wizardKind, cs.concern || concern)
    );
  }, [workbook.scenarioMatrix, cases, wizardKind, concern]);

  const missingSummary = useMemo(() => {
    if (!wizardKind) return { headerMissing: [] as string[], caseMissing: [] as { idx: number; label: string; fields: string[] }[], totalMissing: 0 };
    const headerMissing: string[] = [];
    if (!concern && cases.some((c) => !c.concern)) headerMissing.push('Concern');
    if (!company) headerMissing.push('Company');
    if (!supplier) headerMissing.push('Supplier');
    if ((wizardKind === 'Query' || wizardKind === 'Request') && !responsable.trim()) {
      headerMissing.push('Responsable');
    }

    const caseMissing: { idx: number; label: string; fields: string[] }[] = [];
    cases.forEach((cs, idx) => {
      const rule = caseRules[idx];
      const fields: string[] = [];
      if (!cs.concern && !concern) fields.push('Concern');
      if (!cs.typeName) fields.push('Type');
      if (wizardKind === 'Draft' && !cs.refAZ.trim()) fields.push('RefAZ');
      if (rule) {
        if (rule.nInvoice === 'required' && !cs.nInvoice.trim()) fields.push('N° Inv');
        if (rule.dateInvoice === 'required' && !cs.dateInvoice) fields.push('Date Inv');
        if (rule.amount === 'required' && (cs.totalAmount === '' || Number.isNaN(Number(cs.totalAmount)))) fields.push('Amount');
        const hasMissingJob = rule.jobNumber === 'required' && cs.chargeLines.some((cl) => !cl.jobNumber.trim());
        if (hasMissingJob) fields.push('Job N°');
        const hasMissingCharge = rule.typeCharge === 'required' && cs.chargeLines.some((cl) => !cl.typeCharge);
        if (hasMissingCharge) fields.push('Type Charge');
        const hasMissingDiff =
          rule.differenceAmount === 'required' &&
          cs.chargeLines.some((cl) => cl.differenceAmount === '' || Number.isNaN(Number(cl.differenceAmount)));
        if (hasMissingDiff) fields.push('Diff');
        if (rule.comment === 'required') {
          const shortIdx = cs.chargeLines.findIndex((cl) => countCommentChars(cl.comment) < MIN_COMMENT_CHARS);
          if (shortIdx >= 0) {
            fields.push(`Comment L${shortIdx + 1}`);
          }
        }
      }
      if (fields.length > 0) {
        caseMissing.push({ idx, label: `Case #${cs.caseIndex}`, fields });
      }
    });

    const totalMissing =
      headerMissing.length + caseMissing.reduce((acc, f) => acc + f.fields.length, 0);
    return { headerMissing, caseMissing, totalMissing };
  }, [wizardKind, concern, company, supplier, responsable, cases, caseRules]);

  const handleSaveWizard = async (e: React.FormEvent) => {
    e.preventDefault();
    if (!wizardKind) return;
    setWizardError('');

    if (!company || !supplier) {
      setWizardError('Company and Supplier are mandatory.');
      return;
    }
    if ((wizardKind === 'Query' || wizardKind === 'Request') && !responsable.trim()) {
      setWizardError('Please add at least one Follow-Up Responsable.');
      return;
    }

    const seenBatchCases = new Map<string, number>();
    for (let i = 0; i < cases.length; i++) {
      const cs = cases[i];
      const rule = caseRules[i];
      const effConcern = cs.concern || concern;
      if (!effConcern) {
        setActiveWizardIdx(i);
        setWizardError(`Case #${cs.caseIndex}: select a Concern from the Scenario Matrix.`);
        return;
      }
      if (!cs.typeName) {
        setActiveWizardIdx(i);
        setWizardError(`Case #${cs.caseIndex}: select Type ${wizardKind} (Step 1: Problem Identification).`);
        return;
      }
      if (wizardKind === 'Draft' && !cs.refAZ.trim()) {
        setActiveWizardIdx(i);
        setWizardError(`Case #${cs.caseIndex}: RefAZ key is required for Draft.`);
        return;
      }
      if (rule.nInvoice === 'required' && !cs.nInvoice.trim()) {
        setActiveWizardIdx(i);
        setWizardError(`Case #${cs.caseIndex}: N° Invoice is required.`);
        return;
      }
      if (rule.nInvoice !== 'hidden' && cs.nInvoice.trim()) {
        const key = cs.nInvoice.trim().toLowerCase();
        const prevCase = seenBatchCases.get(key);
        if (prevCase !== undefined && prevCase !== cs.caseIndex) {
          setActiveWizardIdx(i);
          setWizardError(`Duplicate N° Invoice "${cs.nInvoice.trim()}" across Case #${prevCase} and Case #${cs.caseIndex}.`);
          return;
        }
        seenBatchCases.set(key, cs.caseIndex);
        const dup = findDuplicateInvoiceForSupplier(workbook, supplier, cs.nInvoice.trim());
        if (dup.exists) {
          setActiveWizardIdx(i);
          setWizardError(`Duplicate N° Invoice "${cs.nInvoice.trim()}" already exists for ${supplier} (${dup.module} ${dup.ref}).`);
          return;
        }
      }
      if (rule.dateInvoice === 'required' && !cs.dateInvoice) {
        setActiveWizardIdx(i);
        setWizardError(`Case #${cs.caseIndex}: Date Invoice is required.`);
        return;
      }
      if (rule.amount === 'required' && (cs.totalAmount === '' || Number.isNaN(Number(cs.totalAmount)))) {
        setActiveWizardIdx(i);
        setWizardError(`Case #${cs.caseIndex}: Total Amount is required.`);
        return;
      }
      for (let li = 0; li < cs.chargeLines.length; li++) {
        const cl = cs.chargeLines[li];
        if (rule.jobNumber === 'required' && !cl.jobNumber.trim()) {
          setActiveWizardIdx(i);
          setWizardError(`Case #${cs.caseIndex} Line #${li + 1}: Job N° is required.`);
          return;
        }
        if (rule.typeCharge === 'required' && !cl.typeCharge) {
          setActiveWizardIdx(i);
          setWizardError(`Case #${cs.caseIndex} Line #${li + 1}: Type Charge is required.`);
          return;
        }
        if (rule.differenceAmount === 'required' && (cl.differenceAmount === '' || Number.isNaN(Number(cl.differenceAmount)))) {
          setActiveWizardIdx(i);
          setWizardError(`Case #${cs.caseIndex} Line #${li + 1}: Variance / Diff is required.`);
          return;
        }
        if (rule.comment === 'required' && countCommentChars(cl.comment) < MIN_COMMENT_CHARS) {
          setActiveWizardIdx(i);
          setWizardError(`Case #${cs.caseIndex} Line #${li + 1}: comment needs at least ${MIN_COMMENT_CHARS} characters.`);
          return;
        }
      }
    }

    setSavingWizard(true);
    try {
      let assignedRef = '';
      if (wizardKind === 'Query') {
        const flatLines = cases.flatMap((cs, i) => {
          const r = caseRules[i];
          const effConcern = cs.concern || concern;
          return cs.chargeLines.map((cl, li) => ({
            caseIndex: cs.caseIndex,
            lineIndex: li + 1,
            followUpTarget: cs.followUpTarget,
            concern: effConcern,
            typeQuery: cs.typeName,
            browseLinkPdf: r.browseLinkPdf === 'hidden' ? '' : cs.browseLinkPdf,
            pdfId: r.browseLinkPdf === 'hidden' ? undefined : cs.pdfId,
            pdfFileName: r.browseLinkPdf === 'hidden' ? undefined : cs.fileName,
            nInvoice: r.nInvoice === 'hidden' ? '' : cs.nInvoice.trim(),
            dateInvoice: r.dateInvoice === 'hidden' ? '' : cs.dateInvoice,
            amount: r.amount === 'hidden' ? 0 : Number(cl.lineAmount || cs.totalAmount || 0),
            jobNumber: r.jobNumber === 'hidden' ? '' : cl.jobNumber.trim(),
            typeCharge: r.typeCharge === 'hidden' ? '' : cl.typeCharge,
            differenceAmount: r.differenceAmount === 'hidden' || cl.differenceAmount === '' ? 0 : Number(cl.differenceAmount),
            comment: r.comment === 'hidden' ? '' : cl.comment.trim(),
          }));
        });
        const res = await api.request<{ idQuery: string; rows: QueryLineRecord[] }>('/api/queries', {
          method: 'POST',
          body: JSON.stringify({
            concern: concern || cases[0]?.concern || '',
            company,
            supplier,
            team: '',
            responsable: responsable.trim(),
            lines: flatLines,
          }),
        });
        assignedRef = res.idQuery;
        onQuerySaved(res.rows, (workbook.querySeqCounter || 0) + 1);
      } else if (wizardKind === 'Request') {
        const flatLines = cases.flatMap((cs, i) => {
          const r = caseRules[i];
          const effConcern = cs.concern || concern;
          return cs.chargeLines.map((cl, li) => ({
            caseIndex: cs.caseIndex,
            lineIndex: li + 1,
            followUpTarget: cs.followUpTarget,
            concern: effConcern,
            typeRequest: cs.typeName,
            browseLinkPdf: r.browseLinkPdf === 'hidden' ? '' : cs.browseLinkPdf,
            pdfId: r.browseLinkPdf === 'hidden' ? undefined : cs.pdfId,
            pdfFileName: r.browseLinkPdf === 'hidden' ? undefined : cs.fileName,
            nInvoice: r.nInvoice === 'hidden' ? '' : cs.nInvoice.trim(),
            dateInvoice: r.dateInvoice === 'hidden' ? '' : cs.dateInvoice,
            amount: r.amount === 'hidden' ? 0 : Number(cl.lineAmount || cs.totalAmount || 0),
            jobNumber: r.jobNumber === 'hidden' ? '' : cl.jobNumber.trim(),
            typeCharge: r.typeCharge === 'hidden' ? '' : cl.typeCharge,
            differenceAmount: r.differenceAmount === 'hidden' || cl.differenceAmount === '' ? 0 : Number(cl.differenceAmount),
            comment: r.comment === 'hidden' ? '' : cl.comment.trim(),
          }));
        });
        const res = await api.request<{ idRequest: string; rows: RequestLineRecord[] }>('/api/requests', {
          method: 'POST',
          body: JSON.stringify({
            concern: concern || cases[0]?.concern || '',
            company,
            supplier,
            team: '',
            responsable: responsable.trim(),
            lines: flatLines,
          }),
        });
        assignedRef = res.idRequest;
        onRequestSaved(res.rows, (workbook.requestSeqCounter || 0) + 1);
      } else {
        const refs: string[] = [];
        for (const cs of cases) {
          const firstLine = cs.chargeLines[0];
          const res = await api.request<{ draft: DraftRecord }>('/api/drafts', {
            method: 'POST',
            body: JSON.stringify({
              company,
              supplier,
              invoiceCreditNo: cs.nInvoice.trim(),
              refAZ: cs.refAZ.trim(),
              amount: cs.totalAmount ? Number(cs.totalAmount) : undefined,
              jobNumber: firstLine?.jobNumber.trim() || undefined,
              comment: firstLine?.comment.trim() || undefined,
              directLink: cs.browseLinkPdf,
              pdfId: cs.pdfId,
              pdfFileName: cs.fileName,
            }),
          });
          onDraftAdded(res.draft);
          refs.push(res.draft.refAZ);
        }
        assignedRef = refs.join(', ');
      }

      const assignRes = await api.request<{ basketFiles: BasketFileItem[] }>('/api/basket/assign', {
        method: 'POST',
        body: JSON.stringify({
          ids: cases.map((c) => c.basketId),
          kind: wizardKind,
          ref: assignedRef,
        }),
      });
      onBasketUpdated(assignRes.basketFiles);
      setSelectedIds([]);
      setActivePreviewId(null);
      setWizardKind(null);
      setNotice(`Created ${wizardKind} ${assignedRef} — ${cases.length} case(s) identified and removed from Basket.`);
    } catch (error) {
      setWizardError(error instanceof Error ? error.message : 'Failed to save from Basket.');
    } finally {
      setSavingWizard(false);
    }
  };

  const inlinePreviewFile = useMemo(() => {
    if (activePreviewId) {
      const exact = visibleItems.find((x) => x.id === activePreviewId);
      if (exact) return exact;
    }
    return selectedItems[0] || visibleItems[0] || null;
  }, [activePreviewId, visibleItems, selectedItems]);

  const renderPreviewContent = (item: BasketFileItem, heightClass: string) => {
    if (item.fileKind === 'pdf' && item.pdfId) {
      return (
        <InlinePdfPane
          key={item.id}
          title={item.fileName}
          directPath={item.storagePath || item.fileName}
          pdfId={item.pdfId}
          heightClass={heightClass}
        />
      );
    }
    if (item.fileKind === 'excel') {
      return (
        <ExcelPreviewPane
          key={item.id}
          fileName={item.fileName}
          basketId={item.id}
          heightClass={heightClass}
        />
      );
    }
    return (
      <div className="bg-white border border-slate-200 rounded-lg p-6 text-center space-y-2">
        <Paperclip className="w-9 h-9 text-slate-600 mx-auto" />
        <div className="text-xs font-bold text-slate-900">{item.fileName}</div>
        <div className="text-[11px] text-slate-500">
          {formatBytes(item.byteSize)} · Uploaded by {item.uploadedBy} at {item.uploadedAt}
        </div>
        <a
          href={api.resolveUrl(`/api/basket/${encodeURIComponent(item.id)}/raw`)}
          className="inline-flex items-center gap-1.5 px-3 py-1.5 bg-blue-700 hover:bg-blue-600 text-white text-xs font-semibold rounded"
        >
          <Download className="w-3.5 h-3.5" />
          Download File
        </a>
      </div>
    );
  };

  const activeWizardFile = selectedItems[activeWizardIdx] || selectedItems[0] || null;

  const gridClass =
    viewSize === 'list'
      ? 'flex flex-col gap-1.5'
      : viewSize === 'small'
        ? 'grid grid-cols-2 sm:grid-cols-3 lg:grid-cols-5 gap-2'
        : viewSize === 'medium'
          ? 'grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-3 xl:grid-cols-4 gap-2.5'
          : viewSize === 'large'
            ? 'grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-3 gap-3.5'
            : 'grid grid-cols-1 md:grid-cols-2 gap-4';

  const currentLevelTitle = activeSupplier
    ? `${activeCompany} → ${activeSupplier}`
    : activeCompany
      ? `${activeCompany}`
      : 'All Company Baskets';

  const currentLevelCount = activeSupplier
    ? visibleItems.length
    : activeCompany
      ? allPendingFiles.filter((f) => ((f.company || '').trim() || 'Unassigned') === activeCompany).length
      : allPendingFiles.length;

  return (
    <section
      onDragEnter={(e) => {
        e.preventDefault();
        e.stopPropagation();
        setDragging(true);
      }}
      onDragOver={(e) => {
        e.preventDefault();
        e.stopPropagation();
        setDragging(true);
      }}
      onDragLeave={(e) => {
        // Only clear when leaving the outer section bounds
        if (e.currentTarget === e.target) setDragging(false);
      }}
      onDrop={(e) => {
        e.preventDefault();
        e.stopPropagation();
        setDragging(false);
        if (e.dataTransfer?.files?.length) {
          handleFilesSelected(e.dataTransfer.files);
        }
      }}
      className={`relative bg-white border-2 rounded-xl shadow-sm overflow-hidden transition-colors min-h-[62vh] flex flex-col ${
        dragging ? 'border-blue-600 ring-4 ring-blue-200/70' : 'border-slate-300'
      }`}
    >
      {/* Full-space Drag Overlay (drop ANYWHERE inside basket!) */}
      {dragging && (
        <div className="pointer-events-none fixed md:absolute inset-0 z-40 bg-blue-900/70 backdrop-blur-xs flex flex-col items-center justify-center text-white p-6">
          <FolderUp className="w-14 h-14 mb-3 text-amber-300" />
          <div className="text-lg font-extrabold">
            {activeCompany && activeSupplier
              ? `Drop to add files into ${activeCompany} → ${activeSupplier}`
              : 'Drop files anywhere here — you will select Company & Supplier next'}
          </div>
          <p className="text-xs text-blue-100 mt-1">
            Supports PDF, Excel (.xlsx / .xls / .csv), Word, TXT, and Images (multi-file upload)
          </p>
        </div>
      )}

      {/* Header with Breadcrumb Return Button, Title, File Count & Excel Report */}
      <div className="bg-slate-900 text-white px-4 py-3 flex flex-wrap items-center justify-between gap-2 shrink-0">
        <div className="flex items-center gap-2.5 min-w-0">
          {(activeCompany || activeSupplier) && (
            <button
              type="button"
              onClick={() => {
                setSelectedIds([]);
                setActivePreviewId(null);
                if (activeSupplier) {
                  setActiveSupplier(null);
                } else {
                  setActiveCompany(null);
                }
              }}
              className="px-2.5 py-1.5 text-xs font-bold bg-slate-700 hover:bg-slate-600 text-white rounded inline-flex items-center gap-1 shrink-0"
            >
              <ArrowLeft className="w-3.5 h-3.5" />
              Return
            </button>
          )}
          <Inbox className="w-4 h-4 text-amber-300 shrink-0" />
          <div className="min-w-0">
            <h3 className="text-sm font-extrabold tracking-wide truncate">
              {currentLevelTitle}{' '}
              <span className="ml-1 px-2 py-0.5 text-[11px] font-mono bg-amber-400 text-slate-950 rounded-full">
                {currentLevelCount} unidentified
              </span>
            </h3>
            <p className="text-[10px] text-slate-300 truncate">
              {activeSupplier
                ? 'Select 1+ files to reveal Create Query / Draft / Request or Delete Multiple · Drop files anywhere inside this view'
                : activeCompany
                  ? `${supplierBaskets.length} supplier basket(s) inside ${activeCompany} — click a supplier to inspect its files`
                  : `${companyBaskets.length} company baskets · Drop files anywhere to assign Company → Supplier`}
            </p>
          </div>
        </div>

        <div className="flex items-center gap-2 flex-wrap">
          <input
            ref={inputRef}
            type="file"
            multiple
            accept=".pdf,.xlsx,.xls,.csv,.txt,.doc,.docx,.png,.jpg,.jpeg"
            className="hidden"
            onChange={(e) => {
              if (e.target.files) handleFilesSelected(e.target.files);
              e.target.value = '';
            }}
          />
          <button
            type="button"
            onClick={handleExportBasketExcelReport}
            className="px-3 py-1.5 text-xs font-bold bg-emerald-700 hover:bg-emerald-600 text-white rounded inline-flex items-center gap-1.5"
            title="Export Excel report: drop time, Company, Supplier, elapsed unidentified time"
          >
            <FileSpreadsheet className="w-3.5 h-3.5" />
            Export Excel Report
          </button>
          <button
            type="button"
            disabled={uploading}
            onClick={() => inputRef.current?.click()}
            className="px-3 py-1.5 text-xs font-bold bg-blue-600 hover:bg-blue-500 text-white rounded inline-flex items-center gap-1.5"
          >
            <FolderUp className="w-3.5 h-3.5" />
            {uploading ? 'Uploading...' : 'Add Files'}
          </button>
        </div>
      </div>

      {/* Body */}
      <div className="p-4 space-y-3 flex-1 bg-slate-50/60">
        {err && (
          <div className="flex items-center gap-2 px-3 py-2 rounded bg-red-50 border border-red-200 text-xs text-red-700">
            <AlertCircle className="w-4 h-4 shrink-0" />
            <span>{err}</span>
          </div>
        )}
        {notice && (
          <div className="flex items-center gap-2 px-3 py-2 rounded bg-emerald-50 border border-emerald-200 text-xs text-emerald-800">
            <CheckCircle2 className="w-4 h-4 shrink-0" />
            <span>{notice}</span>
          </div>
        )}

        {/* Spacious Drop Banner */}
        <div
          onClick={() => inputRef.current?.click()}
          className="border-2 border-dashed border-slate-300 hover:border-blue-500 bg-white rounded-xl px-4 py-5 text-center cursor-pointer transition-colors"
        >
          <div className="flex items-center justify-center gap-2 text-xs font-bold text-slate-700">
            <FolderUp className="w-4 h-4 text-blue-700" />
            {activeCompany && activeSupplier
              ? `Drag & drop files anywhere in this ${activeSupplier} basket — or click here to browse`
              : 'Drag & drop multiple PDF, Excel (.xlsx/.xls/.csv), Word, or Image files anywhere — you will select Company & Supplier'}
          </div>
        </div>

        {/* LEVEL 1: COMPANY BASKETS */}
        {!activeCompany && (
          <div className="space-y-2.5">
            <div className="flex items-center justify-between text-xs text-slate-600 px-1">
              <span className="font-bold text-slate-900">
                {companyBaskets.length} Company Baskets
              </span>
              <span className="font-mono text-[11px]">
                Total unidentified files: {allPendingFiles.length}
              </span>
            </div>
            <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-3 xl:grid-cols-4 gap-3.5">
              {companyBaskets.map((cb) => (
                <button
                  key={cb.company}
                  type="button"
                  onClick={() => {
                    setActiveCompany(cb.company);
                    setActiveSupplier(null);
                    setSelectedIds([]);
                  }}
                  className={`text-left bg-white border-2 rounded-xl p-4 shadow-xs hover:shadow-md transition-all flex flex-col gap-3 ${
                    cb.pendingCount > 0
                      ? 'border-blue-600/80 hover:border-blue-700'
                      : 'border-slate-200 hover:border-slate-400'
                  }`}
                >
                  <div className="flex items-start justify-between gap-2">
                    <div className={`p-2.5 rounded-lg ${cb.pendingCount > 0 ? 'bg-blue-100 text-blue-800' : 'bg-slate-100 text-slate-500'}`}>
                      <Building2 className="w-6 h-6" />
                    </div>
                    <span className={`px-2.5 py-1 rounded-full text-xs font-mono font-extrabold ${
                      cb.pendingCount > 0 ? 'bg-amber-400 text-slate-950' : 'bg-slate-200 text-slate-600'
                    }`}>
                      {cb.pendingCount} file{cb.pendingCount === 1 ? '' : 's'}
                    </span>
                  </div>
                  <div>
                    <div className="text-base font-extrabold text-slate-950 leading-tight truncate">
                      {cb.company}
                    </div>
                    <div className="text-[11px] font-mono text-slate-500 mt-0.5">
                      Code: {cb.code || '—'} · {cb.suppliers.size} active supplier basket(s)
                    </div>
                  </div>
                </button>
              ))}
            </div>
          </div>
        )}

        {/* LEVEL 2: SUPPLIER BASKETS INSIDE SELECTED COMPANY */}
        {activeCompany && !activeSupplier && (
          <div className="space-y-2.5">
            <div className="flex items-center justify-between text-xs text-slate-600 px-1">
              <span className="font-bold text-slate-900">
                {supplierBaskets.length} Supplier Baskets inside <span className="text-blue-800">{activeCompany}</span>
              </span>
              <span className="font-mono text-[11px]">
                Click a supplier basket to inspect &amp; identify files
              </span>
            </div>
            {supplierBaskets.length === 0 ? (
              <div className="bg-white border border-slate-200 rounded-xl p-10 text-center text-xs text-slate-500">
                No suppliers configured for {activeCompany}. Drop files above to create a basket entry.
              </div>
            ) : (
              <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-3 xl:grid-cols-4 gap-3">
                {supplierBaskets.map((sb) => (
                  <button
                    key={sb.supplier}
                    type="button"
                    onClick={() => {
                      setActiveSupplier(sb.supplier);
                      setSelectedIds([]);
                      setActivePreviewId(null);
                    }}
                    className={`text-left bg-white border-2 rounded-xl p-3.5 shadow-xs hover:shadow-md transition-all flex flex-col gap-2.5 ${
                      sb.pendingCount > 0
                        ? 'border-emerald-600/80 hover:border-emerald-700'
                        : 'border-slate-200 hover:border-slate-400'
                    }`}
                  >
                    <div className="flex items-start justify-between gap-2">
                      <div className={`p-2 rounded-lg ${sb.pendingCount > 0 ? 'bg-emerald-100 text-emerald-800' : 'bg-slate-100 text-slate-500'}`}>
                        <Truck className="w-5 h-5" />
                      </div>
                      <span className={`px-2 py-0.5 rounded-full text-xs font-mono font-extrabold ${
                        sb.pendingCount > 0 ? 'bg-amber-400 text-slate-950' : 'bg-slate-200 text-slate-600'
                      }`}>
                        {sb.pendingCount} file{sb.pendingCount === 1 ? '' : 's'}
                      </span>
                    </div>
                    <div>
                      <div className="text-sm font-extrabold text-slate-950 leading-snug truncate" title={sb.supplier}>
                        {sb.supplier}
                      </div>
                      <div className="text-[10px] font-mono text-slate-500 mt-0.5">
                        {sb.pendingCount > 0
                          ? `Oldest unidentified: ${formatDurationBadge(sb.oldestHours)}`
                          : 'Basket empty'}
                      </div>
                    </div>
                  </button>
                ))}
              </div>
            )}
          </div>
        )}

        {/* LEVEL 3: 70% FILES LIST + 30% STICKY INLINE SIDE PREVIEW (ZERO SCROLL DOWN!) */}
        {activeCompany && activeSupplier && (
          <div className="flex flex-col lg:flex-row gap-3 h-[68vh] min-h-[480px]">
            {/* LEFT 70%: Scrollable files grid + toolbar */}
            <div className="lg:w-[70%] flex flex-col gap-2.5 min-h-0 overflow-hidden">
              <div className="bg-white border border-slate-200 rounded-lg px-3 py-2 flex flex-wrap items-center justify-between gap-2 shrink-0">
                <div className="flex items-center gap-3 text-xs">
                  {visibleItems.length > 0 && (
                    <button
                      type="button"
                      onClick={() => {
                        const allIds = visibleItems.map((b) => b.id);
                        setSelectedIds(allIds.every((id) => selectedIds.includes(id)) ? [] : allIds);
                      }}
                      className="font-bold text-blue-800 hover:underline"
                    >
                      {visibleItems.every((b) => selectedIds.includes(b.id))
                        ? 'Unselect All'
                        : `Select All (${visibleItems.length})`}
                    </button>
                  )}
                  <span className="font-mono text-[11px] text-slate-500">
                    {visibleItems.length} file{visibleItems.length === 1 ? '' : 's'} · click to preview right &rarr;
                  </span>
                </div>

                <div className="flex items-center gap-1 bg-slate-100 p-1 rounded-md border border-slate-200 text-[11px]">
                  {([
                    { key: 'list', label: 'List', Icon: List },
                    { key: 'small', label: 'S', Icon: Grid2x2 },
                    { key: 'medium', label: 'M', Icon: LayoutGrid },
                    { key: 'large', label: 'L', Icon: FolderOpen },
                    { key: 'xl', label: 'XL', Icon: Eye },
                  ] as const).map(({ key, label, Icon }) => (
                    <button
                      key={key}
                      type="button"
                      onClick={() => setViewSize(key)}
                      className={`px-2 py-1 rounded font-bold inline-flex items-center gap-1 ${
                        viewSize === key ? 'bg-slate-900 text-white' : 'text-slate-700 hover:bg-white'
                      }`}
                    >
                      <Icon className="w-3 h-3" />
                      {label}
                    </button>
                  ))}
                </div>
              </div>

              {selectedIds.length > 0 && (
                <div className="bg-blue-950 text-white px-3 py-2 rounded-lg flex flex-wrap items-center justify-between gap-2 shadow-sm shrink-0">
                  <div className="text-xs font-extrabold">
                    {selectedIds.length} file{selectedIds.length > 1 ? 's' : ''} selected
                  </div>
                  <div className="flex flex-wrap items-center gap-1.5">
                    {canQuery && (
                      <button
                        type="button"
                        onClick={() => openWizard('Query')}
                        className="px-2.5 py-1 text-xs font-bold bg-blue-600 hover:bg-blue-500 text-white rounded"
                      >
                        Create Query ({selectedIds.length})
                      </button>
                    )}
                    {canDraft && (
                      <button
                        type="button"
                        onClick={() => openWizard('Draft')}
                        className="px-2.5 py-1 text-xs font-bold bg-emerald-600 hover:bg-emerald-500 text-white rounded"
                      >
                        Create Draft ({selectedIds.length})
                      </button>
                    )}
                    {canRequest && (
                      <button
                        type="button"
                        onClick={() => openWizard('Request')}
                        className="px-2.5 py-1 text-xs font-bold bg-violet-600 hover:bg-violet-500 text-white rounded"
                      >
                        Create Request ({selectedIds.length})
                      </button>
                    )}
                    <button
                      type="button"
                      onClick={() => setConfirmDeleteItems(selectedItems)}
                      className="px-2.5 py-1 text-xs font-bold bg-red-600 hover:bg-red-500 text-white rounded inline-flex items-center gap-1"
                    >
                      <Trash2 className="w-3.5 h-3.5" />
                      Delete ({selectedIds.length})
                    </button>
                    <button
                      type="button"
                      onClick={() => setSelectedIds([])}
                      className="px-2 py-1 text-xs text-slate-300 hover:text-white"
                    >
                      Clear
                    </button>
                  </div>
                </div>
              )}

              <div className="flex-1 min-h-0 overflow-y-auto pr-1">
                {visibleItems.length === 0 ? (
                  <div className="bg-white border border-slate-200 rounded-xl p-12 text-center text-xs text-slate-500">
                    This basket is empty. Drop PDF, Excel, Word, or Image files anywhere inside this panel.
                  </div>
                ) : (
                  <div className={gridClass}>
                    {visibleItems.map((item) => {
                      const isChecked = selectedIds.includes(item.id);
                      const isPreviewed = inlinePreviewFile?.id === item.id;
                      const elapsedHrs = calcElapsedHours(item.uploadedAt);
                      const Icon =
                        item.fileKind === 'pdf'
                          ? FileText
                          : item.fileKind === 'excel'
                            ? FileSpreadsheet
                            : Paperclip;
                      const canDelete = isAdmin || item.uploadedBy === user.displayName;
                      const isLargeCard = viewSize === 'large' || viewSize === 'xl';

                      return (
                        <div
                          key={item.id}
                          onClick={() => {
                            setActivePreviewId(item.id);
                            toggleSelect(item.id);
                          }}
                          className={`border-2 rounded-xl cursor-pointer transition-all bg-white overflow-hidden flex flex-col ${
                            isChecked
                              ? 'border-blue-700 ring-2 ring-blue-200 bg-blue-50/40'
                              : isPreviewed
                                ? 'border-amber-500 bg-amber-50/20'
                                : 'border-slate-200 hover:border-blue-400'
                          }`}
                        >
                          {isLargeCard && (
                            <div className={`w-full flex flex-col items-center justify-center relative border-b border-slate-200 ${
                              viewSize === 'xl' ? 'h-40' : 'h-24'
                            } ${
                              item.fileKind === 'pdf'
                                ? 'bg-red-50'
                                : item.fileKind === 'excel'
                                  ? 'bg-emerald-50'
                                  : 'bg-slate-100'
                            }`}>
                              <Icon className={`${viewSize === 'xl' ? 'w-14 h-14' : 'w-10 h-10'} ${
                                item.fileKind === 'pdf'
                                  ? 'text-red-700'
                                  : item.fileKind === 'excel'
                                    ? 'text-emerald-700'
                                    : 'text-slate-600'
                              }`} />
                              <span className="mt-1.5 px-2 py-0.5 text-[10px] font-mono font-bold uppercase rounded bg-white/90 border border-slate-200 text-slate-700">
                                {item.fileKind} · {formatBytes(item.byteSize)}
                              </span>
                              <span className="absolute top-2 right-2 px-1.5 py-0.5 text-[10px] font-mono font-bold bg-amber-100 text-amber-900 border border-amber-300 rounded">
                                {formatDurationBadge(elapsedHrs)}
                              </span>
                              <input
                                type="checkbox"
                                checked={isChecked}
                                onChange={() => {}}
                                className="absolute top-2 left-2 w-4 h-4 accent-blue-700"
                              />
                            </div>
                          )}

                          <div className={`p-2 flex items-center gap-2 text-xs ${viewSize === 'list' ? 'py-1.5' : ''}`}>
                            {!isLargeCard && (
                              <>
                                <input
                                  type="checkbox"
                                  checked={isChecked}
                                  onChange={() => {}}
                                  className="accent-blue-700 shrink-0"
                                />
                                <Icon className={`w-4 h-4 shrink-0 ${
                                  item.fileKind === 'pdf'
                                    ? 'text-red-700'
                                    : item.fileKind === 'excel'
                                      ? 'text-emerald-700'
                                      : 'text-slate-600'
                                }`} />
                              </>
                            )}
                            <div className="min-w-0 flex-1">
                              <div className="font-bold truncate text-slate-900" title={item.fileName}>
                                {item.fileName}
                              </div>
                              <div className="text-[10px] font-mono text-slate-500 truncate">
                                {formatBytes(item.byteSize)} · {formatDurationBadge(elapsedHrs)} · {item.uploadedAt.slice(0, 16)}
                              </div>
                            </div>
                            <button
                              type="button"
                              onClick={(e) => {
                                e.stopPropagation();
                                setActivePreviewId(item.id);
                              }}
                              title="Show in 30% side preview"
                              className={`p-1 rounded shrink-0 ${isPreviewed ? 'bg-amber-200 text-amber-950' : 'text-blue-700 hover:bg-blue-100'}`}
                            >
                              <Eye className="w-3.5 h-3.5" />
                            </button>
                            {canDelete && (
                              <button
                                type="button"
                                onClick={(e) => {
                                  e.stopPropagation();
                                  setConfirmDeleteItems([item]);
                                }}
                                title="Delete from Basket"
                                className="p-1 text-red-600 hover:bg-red-50 rounded shrink-0"
                              >
                                <Trash2 className="w-3.5 h-3.5" />
                              </button>
                            )}
                          </div>
                        </div>
                      );
                    })}
                  </div>
                )}
              </div>
            </div>

            {/* RIGHT 30%: Sticky Inline Side Preview Pane (Immediate, No Scroll!) */}
            <aside className="lg:w-[30%] bg-white border-2 border-slate-300 rounded-xl overflow-hidden flex flex-col min-h-0">
              <div className="bg-slate-900 text-white px-3 py-2 flex items-center justify-between gap-2 shrink-0">
                <div className="min-w-0">
                  <div className="text-[10px] uppercase tracking-wider text-amber-300 font-bold">
                    Live Side Preview (30%)
                  </div>
                  <div className="text-[11px] font-mono truncate text-slate-200" title={inlinePreviewFile?.fileName || ''}>
                    {inlinePreviewFile ? inlinePreviewFile.fileName : 'Click a file'}
                  </div>
                </div>
                {inlinePreviewFile && (
                  <button
                    type="button"
                    onClick={() => setPreviewItem(inlinePreviewFile)}
                    title="Expand fullscreen preview"
                    className="p-1.5 bg-slate-700 hover:bg-slate-600 rounded text-white shrink-0"
                  >
                    <Maximize2 className="w-3.5 h-3.5" />
                  </button>
                )}
              </div>
              <div className="flex-1 min-h-0 overflow-hidden bg-slate-100 p-1.5">
                {inlinePreviewFile ? (
                  renderPreviewContent(inlinePreviewFile, 'h-full')
                ) : (
                  <div className="h-full flex flex-col items-center justify-center text-center p-4 text-xs text-slate-500 gap-2">
                    <Eye className="w-8 h-8 text-slate-400" />
                    <div>Click any PDF or Excel file on the left to inspect it instantly right here.</div>
                  </div>
                )}
              </div>
            </aside>
          </div>
        )}
      </div>

      {/* Modal: Assign Company -> Supplier for files dropped on Root Basket View */}
      {pendingDropFiles && (
        <div className="fixed inset-0 z-50 bg-slate-950/75 backdrop-blur-xs flex items-center justify-center p-4">
          <form
            onSubmit={handleConfirmDropTarget}
            className="bg-white rounded-xl shadow-2xl border border-slate-300 w-full max-w-md overflow-hidden"
          >
            <div className="bg-slate-900 text-white px-4 py-3 flex items-center justify-between">
              <div className="font-bold text-sm">
                Assign Target Basket ({pendingDropFiles.length} file{pendingDropFiles.length > 1 ? 's' : ''})
              </div>
              <button type="button" onClick={() => setPendingDropFiles(null)} className="text-slate-300 hover:text-white">
                <X className="w-4 h-4" />
              </button>
            </div>
            <div className="p-4 space-y-3 text-xs">
              <p className="text-slate-600">
                Select the <strong>Company</strong> first, then the <strong>Supplier</strong> so these files land in the exact basket.
              </p>
              <div className="bg-slate-50 border border-slate-200 rounded p-2 max-h-24 overflow-y-auto font-mono text-[10px] text-slate-700">
                {pendingDropFiles.map((f, i) => (
                  <div key={i} className="truncate">{f.name} ({formatBytes(f.size)})</div>
                ))}
              </div>
              <div>
                <label className="block font-bold text-slate-800 mb-1">1. Company *</label>
                <select
                  required
                  value={dropCompany}
                  onChange={(e) => {
                    setDropCompany(e.target.value);
                    setDropSupplier('');
                  }}
                  className="w-full px-2.5 py-2 border border-slate-300 rounded-md bg-white"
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
                <label className="block font-bold text-slate-800 mb-1">2. Supplier (A–Z) *</label>
                <SupplierAZSelect
                  suppliers={dropSuppliers}
                  value={dropSupplier}
                  disabled={!dropCompany}
                  onChange={setDropSupplier}
                  emptyLabel={dropCompany ? `Select ${dropCompany} Supplier...` : 'Select Company first...'}
                />
              </div>
              <div className="flex justify-end gap-2 pt-2 border-t border-slate-200">
                <button
                  type="button"
                  onClick={() => setPendingDropFiles(null)}
                  className="px-3 py-1.5 font-semibold text-slate-700 bg-slate-100 hover:bg-slate-200 rounded"
                >
                  Cancel
                </button>
                <button
                  type="submit"
                  disabled={!dropCompany || !dropSupplier}
                  className="px-4 py-1.5 font-bold bg-blue-700 hover:bg-blue-600 disabled:opacity-50 text-white rounded"
                >
                  Drop into Basket
                </button>
              </div>
            </div>
          </form>
        </div>
      )}

      {/* Modal: Delete Confirmation (Single or Multiple Files) */}
      {confirmDeleteItems && (
        <div className="fixed inset-0 z-50 bg-slate-950/75 backdrop-blur-xs flex items-center justify-center p-4">
          <div className="bg-white rounded-xl shadow-2xl border border-red-200 w-full max-w-md overflow-hidden">
            <div className="bg-red-800 text-white px-4 py-3 flex items-center justify-between">
              <div className="font-bold text-sm inline-flex items-center gap-2">
                <Trash2 className="w-4 h-4" />
                Confirm Basket Delete ({confirmDeleteItems.length})
              </div>
              <button type="button" onClick={() => setConfirmDeleteItems(null)} className="text-red-100 hover:text-white">
                <X className="w-4 h-4" />
              </button>
            </div>
            <div className="p-4 space-y-3 text-xs">
              <p className="text-slate-700">
                Are you sure you want to permanently remove <strong>{confirmDeleteItems.length}</strong> file
                {confirmDeleteItems.length > 1 ? 's' : ''} from the Basket?
              </p>
              <div className="bg-red-50 border border-red-200 rounded p-2 max-h-32 overflow-y-auto font-mono text-[10px] text-red-900">
                {confirmDeleteItems.map((it) => (
                  <div key={it.id} className="truncate">• {it.fileName}</div>
                ))}
              </div>
              <div className="flex justify-end gap-2 pt-2 border-t border-slate-200">
                <button
                  type="button"
                  onClick={() => setConfirmDeleteItems(null)}
                  className="px-3 py-1.5 font-semibold text-slate-700 bg-slate-100 hover:bg-slate-200 rounded"
                >
                  Cancel
                </button>
                <button
                  type="button"
                  disabled={deleting}
                  onClick={() => void handleConfirmDelete()}
                  className="px-4 py-1.5 font-bold bg-red-700 hover:bg-red-600 disabled:opacity-50 text-white rounded"
                >
                  {deleting ? 'Deleting...' : `Delete ${confirmDeleteItems.length} File(s)`}
                </button>
              </div>
            </div>
          </div>
        </div>
      )}

      {/* Floating Single-File PDF / Excel Preview Modal */}
      {previewItem && !wizardKind && (
        <div
          className="fixed inset-0 z-50 bg-slate-950/70 backdrop-blur-xs flex items-center justify-center p-4"
          onClick={() => setPreviewItem(null)}
        >
          <div
            className="bg-white rounded-xl shadow-2xl border border-slate-300 w-full max-w-5xl max-h-[92vh] flex flex-col overflow-hidden"
            onClick={(e) => e.stopPropagation()}
          >
            <div className="bg-slate-900 text-white px-4 py-2.5 flex items-center justify-between gap-2">
              <div className="min-w-0">
                <div className="text-[10px] uppercase tracking-wider text-slate-400">
                  {previewItem.company || 'Basket'} → {previewItem.supplier || 'File Viewer'}
                </div>
                <div className="text-xs font-bold font-mono truncate">{previewItem.fileName}</div>
              </div>
              <button
                type="button"
                onClick={() => setPreviewItem(null)}
                className="p-1 text-slate-300 hover:text-white rounded"
              >
                <X className="w-4 h-4" />
              </button>
            </div>
            <div className="flex-1 overflow-y-auto p-3 bg-slate-100">
              {renderPreviewContent(previewItem, 'h-[72vh]')}
            </div>
          </div>
        </div>
      )}

      {/* COMPACT TABBED MULTI-CASE / MULTI-LINE WIZARD (ZERO SCROLL, ONE TAB PER CASE, GEMINI AI TOGGLE) */}
      {wizardKind && (() => {
        const activeCase = cases[activeWizardIdx] || cases[0];
        const activeRule = caseRules[activeWizardIdx] || caseRules[0];
        const hasAiBackup = activeCase ? Boolean(aiBackups[activeCase.basketId]) : false;
        const caseTypes = getAuthorizedTypesForConcern(activeCase?.concern || concern);
        return (
        <div className="fixed inset-0 z-50 bg-slate-950/75 backdrop-blur-xs flex items-center justify-center p-2">
          <form
            onSubmit={handleSaveWizard}
            className="bg-white rounded-xl shadow-2xl border border-slate-300 w-full max-w-[98vw] h-[93vh] flex flex-col overflow-hidden"
          >
            {/* Compact Header Bar */}
            <div className="bg-slate-900 text-white px-4 py-2 shrink-0 border-b border-slate-700 space-y-1.5">
              <div className="flex flex-wrap items-center justify-between gap-2">
                <div className="flex items-center gap-3 min-w-0">
                  <h2 className="text-sm font-extrabold whitespace-nowrap">
                    Create {wizardKind} ({cases.length} Case{cases.length > 1 ? 's' : ''})
                  </h2>
                  <span className="hidden md:inline text-[11px] font-mono px-2 py-0.5 rounded bg-slate-800 text-amber-300 truncate">
                    {company || '—'} → {supplier || '—'}
                  </span>
                </div>

                <div className="flex items-center gap-2 flex-wrap">
                  {/* SINGLE AI AUTO-EXTRACT TOGGLE (ON = Extract & Fill / OFF = Ignore & Revert) */}
                  <button
                    type="button"
                    disabled={aiLoading || !activeCase}
                    onClick={() => void handleToggleAiExtract(activeWizardIdx)}
                    className={`px-3 py-1 text-xs font-bold rounded inline-flex items-center gap-1.5 transition-colors ${
                      hasAiBackup
                        ? 'bg-amber-500 hover:bg-amber-400 text-slate-950'
                        : aiEnabled && aiLoading
                          ? 'bg-indigo-500 text-white'
                          : 'bg-indigo-600 hover:bg-indigo-500 text-white'
                    }`}
                    title="Extract Invoice N°, Date, Amount, Job N°s & Charge Lines via Gemini AI, or click again to Ignore & Revert"
                  >
                    {hasAiBackup ? <RotateCcw className="w-3.5 h-3.5" /> : <Sparkles className="w-3.5 h-3.5" />}
                    {aiLoading
                      ? 'Extracting...'
                      : hasAiBackup
                        ? 'AI: ON — Click to Ignore'
                        : 'AI Auto-Extract: OFF'}
                  </button>

                  <button
                    type="submit"
                    disabled={savingWizard}
                    className="px-3.5 py-1 text-xs font-bold bg-blue-600 hover:bg-blue-500 disabled:opacity-50 text-white rounded inline-flex items-center gap-1.5"
                  >
                    <Save className="w-3.5 h-3.5" />
                    {savingWizard ? 'Saving...' : `Save ${wizardKind} (${cases.length} Case${cases.length > 1 ? 's' : ''})`}
                  </button>
                  <button
                    type="button"
                    onClick={() => setWizardKind(null)}
                    className="px-2 py-1 text-xs bg-slate-800 hover:bg-slate-700 text-white rounded inline-flex items-center gap-1"
                  >
                    <X className="w-3.5 h-3.5" />
                    Close
                  </button>
                </div>
              </div>

              {/* Missing Required Strip + AI feedback */}
              <div className={`px-2 py-1 rounded border flex flex-wrap items-center gap-1.5 text-[10px] ${
                missingSummary.totalMissing === 0
                  ? 'bg-emerald-950/70 border-emerald-500/60 text-emerald-100'
                  : 'bg-amber-950/70 border-amber-500/60 text-amber-100'
              }`}>
                {missingSummary.totalMissing === 0 ? (
                  <span className="inline-flex items-center gap-1 font-bold text-emerald-200">
                    <CheckCircle2 className="w-3 h-3" /> All required fields complete — Ready to save!
                  </span>
                ) : (
                  <>
                    <span className="font-bold text-amber-300">Required ({missingSummary.totalMissing}):</span>
                    {missingSummary.headerMissing.map((lbl) => (
                      <span key={lbl} className="px-1.5 py-0.5 rounded bg-amber-500/25 border border-amber-400/40 font-semibold">{lbl}</span>
                    ))}
                    {missingSummary.caseMissing.map((cm) => (
                      <button
                        key={cm.idx}
                        type="button"
                        onClick={() => setActiveWizardIdx(cm.idx)}
                        className="px-1.5 py-0.5 rounded bg-red-500/25 hover:bg-red-500/40 border border-red-400/40 font-mono font-semibold"
                      >
                        {cm.label}: {cm.fields.join(', ')}
                      </button>
                    ))}
                  </>
                )}
              </div>
            </div>

            {/* Split Body: Left 35% Preview | Right 65% Compact Tabbed Case Editor */}
            <div className="flex-1 min-h-0 flex flex-col lg:flex-row overflow-hidden">
              {/* LEFT 35%: Active Case File Preview */}
              <div className="lg:w-[35%] border-r border-slate-200 bg-slate-100 flex flex-col min-h-0">
                <div className="px-2.5 py-1.5 bg-slate-800 text-white flex items-center justify-between gap-2 text-[11px] shrink-0">
                  <span className="font-mono truncate">
                    Case #{activeCase?.caseIndex}: {activeCase?.fileName}
                  </span>
                  <div className="flex items-center gap-1 shrink-0">
                    <button
                      type="button"
                      disabled={activeWizardIdx <= 0}
                      onClick={() => setActiveWizardIdx(Math.max(0, activeWizardIdx - 1))}
                      className="p-0.5 bg-slate-700 hover:bg-slate-600 disabled:opacity-40 rounded"
                    >
                      <ChevronLeft className="w-3.5 h-3.5" />
                    </button>
                    <span className="font-mono text-[10px] px-1">
                      {activeWizardIdx + 1}/{cases.length}
                    </span>
                    <button
                      type="button"
                      disabled={activeWizardIdx >= cases.length - 1}
                      onClick={() => setActiveWizardIdx(Math.min(cases.length - 1, activeWizardIdx + 1))}
                      className="p-0.5 bg-slate-700 hover:bg-slate-600 disabled:opacity-40 rounded"
                    >
                      <ChevronRight className="w-3.5 h-3.5" />
                    </button>
                  </div>
                </div>
                <div className="flex-1 min-h-0 p-1.5 overflow-hidden">
                  {activeWizardFile && renderPreviewContent(activeWizardFile, 'h-full')}
                </div>
              </div>

              {/* RIGHT 65%: Global Header + Horizontal Case Tabs + Active Case Form */}
              <div className="lg:w-[65%] flex flex-col min-h-0 overflow-hidden bg-slate-50">
                {(wizardError || aiMessage) && (
                  <div className="px-3 pt-2 shrink-0 space-y-1">
                    {wizardError && (
                      <div className="flex items-center gap-2 px-2.5 py-1.5 rounded bg-red-50 border border-red-200 text-[11px] text-red-700">
                        <AlertCircle className="w-3.5 h-3.5 shrink-0" />
                        <span>{wizardError}</span>
                      </div>
                    )}
                    {aiMessage && (
                      <div className="flex items-center gap-2 px-2.5 py-1.5 rounded bg-indigo-50 border border-indigo-200 text-[11px] text-indigo-900">
                        <Sparkles className="w-3.5 h-3.5 shrink-0 text-indigo-700" />
                        <span className="flex-1">{aiMessage}</span>
                        {hasAiBackup && (
                          <button
                            type="button"
                            onClick={() => void handleToggleAiExtract(activeWizardIdx)}
                            className="px-2 py-0.5 text-[10px] font-bold bg-amber-200 hover:bg-amber-300 text-amber-950 rounded"
                          >
                            Ignore
                          </button>
                        )}
                      </div>
                    )}
                  </div>
                )}

                {/* Compact Shared Bar: Concern Filter + Company/Supplier + Step 2 Follow-Up Responsible */}
                <div className="px-3 py-2 bg-white border-b border-slate-200 grid grid-cols-1 md:grid-cols-12 gap-2 text-[11px] shrink-0">
                  <div className="md:col-span-5">
                    <label className="block font-bold text-blue-900 mb-0.5">
                      Default Concern (1,000 Scenarios)
                    </label>
                    <div className="flex gap-1">
                      <input
                        type="text"
                        value={concernFilter}
                        onChange={(e) => setConcernFilter(e.target.value)}
                        placeholder="Search..."
                        className="w-24 px-1.5 py-1 border border-slate-300 rounded text-[11px]"
                      />
                      <select
                        value={concern}
                        onChange={(e) => handleWizardGlobalConcernChange(e.target.value)}
                        className="flex-1 min-w-0 px-2 py-1 border-2 border-blue-700 rounded bg-white font-semibold"
                      >
                        <option value="">Select Concern...</option>
                        {filteredConcerns.map((c) => (
                          <option key={c} value={c}>{c}</option>
                        ))}
                      </select>
                    </div>
                  </div>

                  {(!companyLocked || !supplierLocked) ? (
                    <div className="md:col-span-3 grid grid-cols-2 gap-1">
                      <select
                        value={company}
                        disabled={companyLocked}
                        onChange={(e) => { setCompany(e.target.value); setSupplier(''); }}
                        className="px-1.5 py-1 border border-slate-300 rounded bg-white"
                      >
                        <option value="">Company</option>
                        {workbook.companies.map((c) => (
                          <option key={c.id} value={c.company}>{c.company}</option>
                        ))}
                      </select>
                      <SupplierAZSelect
                        suppliers={filteredSuppliers}
                        value={supplier}
                        disabled={!company || supplierLocked}
                        onChange={setSupplier}
                        emptyLabel="Supplier"
                      />
                    </div>
                  ) : (
                    <div className="md:col-span-3 flex flex-col justify-end">
                      <div className="px-2 py-1 rounded bg-slate-100 border border-slate-200 font-bold text-slate-800 truncate">
                        {company} · {supplier}
                      </div>
                    </div>
                  )}

                  {(wizardKind === 'Query' || wizardKind === 'Request') && (
                    <div className="md:col-span-4">
                      <label className="block font-bold text-emerald-900 mb-0.5">
                        Step 2 · Follow-Up Responsible(s) *
                      </label>
                      <ResponsibleMultiAutocomplete
                        options={workbook.responsible}
                        value={responsable}
                        onChange={setResponsable}
                        placeholder="Type 1–2 chars (Outlook multi)..."
                      />
                    </div>
                  )}
                </div>

                {/* HORIZONTAL CASE TABS (One tab per invoice/file — NO vertical stacking!) */}
                <div className="px-3 pt-2 bg-slate-100 border-b border-slate-300 flex items-center gap-1 overflow-x-auto shrink-0">
                  {cases.map((cs, idx) => {
                    const isActive = idx === activeWizardIdx;
                    const isMissing = missingSummary.caseMissing.some((m) => m.idx === idx);
                    return (
                      <button
                        key={cs.basketId}
                        type="button"
                        onClick={() => setActiveWizardIdx(idx)}
                        className={`px-3 py-1.5 text-xs font-bold rounded-t-lg border-t border-l border-r inline-flex items-center gap-1.5 whitespace-nowrap shrink-0 transition-colors ${
                          isActive
                            ? 'bg-white border-slate-300 text-blue-900 -mb-px pb-2'
                            : 'bg-slate-200 border-transparent text-slate-600 hover:bg-slate-50'
                        }`}
                      >
                        <span className={`w-2 h-2 rounded-full ${isMissing ? 'bg-amber-500' : 'bg-emerald-500'}`} />
                        Case #{cs.caseIndex}
                        <span className="font-mono text-[10px] font-normal max-w-[110px] truncate">
                          {cs.nInvoice || cs.fileName}
                        </span>
                      </button>
                    );
                  })}
                </div>

                {/* ACTIVE CASE COMPACT EDITOR */}
                {activeCase && activeRule && (
                  <div className="flex-1 min-h-0 overflow-y-auto p-3 space-y-2.5 bg-white">
                    {/* Step 1 Problem Identification + Follow-Up Target */}
                    <div className="grid grid-cols-1 md:grid-cols-12 gap-2 p-2.5 rounded-lg bg-blue-50/60 border border-blue-200 text-xs">
                      <div className="md:col-span-5">
                        <label className="block text-[10px] font-extrabold text-blue-900 uppercase mb-0.5">
                          Step 1 · Case Concern (Problem) *
                        </label>
                        <select
                          value={activeCase.concern || concern}
                          onChange={(e) => {
                            const nc = e.target.value;
                            const firstType = getAuthorizedTypesForConcern(nc)[0] || '';
                            updateCase(activeWizardIdx, { concern: nc, typeName: firstType });
                          }}
                          className="w-full px-2 py-1 text-xs font-semibold bg-white border border-blue-400 rounded"
                        >
                          <option value="">Select Concern...</option>
                          {filteredConcerns.map((c) => (
                            <option key={c} value={c}>{c}</option>
                          ))}
                          {(activeCase.concern || concern) && !filteredConcerns.includes(activeCase.concern || concern) && (
                            <option value={activeCase.concern || concern}>{activeCase.concern || concern}</option>
                          )}
                        </select>
                      </div>
                      <div className="md:col-span-4">
                        <label className="block text-[10px] font-extrabold text-blue-900 uppercase mb-0.5">
                          Step 1 · Type {wizardKind} (Why Blocked) *
                        </label>
                        <select
                          value={activeCase.typeName}
                          onChange={(e) => updateCase(activeWizardIdx, { typeName: e.target.value })}
                          className="w-full px-2 py-1 text-xs font-semibold bg-white border border-blue-400 rounded"
                        >
                          <option value="">Select Type...</option>
                          {caseTypes.map((t) => (
                            <option key={t} value={t}>{t}</option>
                          ))}
                          {activeCase.typeName && !caseTypes.includes(activeCase.typeName) && (
                            <option value={activeCase.typeName}>{activeCase.typeName}</option>
                          )}
                        </select>
                      </div>
                      <div className="md:col-span-3">
                        <label className="block text-[10px] font-extrabold text-emerald-900 uppercase mb-0.5">
                          Step 2 · Follow-Up Target
                        </label>
                        <select
                          value={activeCase.followUpTarget}
                          onChange={(e) =>
                            updateCase(activeWizardIdx, {
                              followUpTarget: e.target.value as 'Supplier' | 'Colleague' | 'Both',
                            })
                          }
                          className="w-full px-2 py-1 text-xs font-semibold bg-white border border-emerald-500 rounded"
                        >
                          <option value="Supplier">Supplier</option>
                          <option value="Colleague">Internal Colleague</option>
                          <option value="Both">Supplier &amp; Colleague</option>
                        </select>
                      </div>
                    </div>

                    {/* Core Invoice Header Row */}
                    <div className="grid grid-cols-2 sm:grid-cols-4 gap-2 text-xs">
                      {wizardKind === 'Draft' && (
                        <div>
                          <label className="block text-[10px] font-bold text-emerald-900 mb-0.5">RefAZ Key *</label>
                          <input
                            type="text"
                            value={activeCase.refAZ}
                            onChange={(e) => updateCase(activeWizardIdx, { refAZ: e.target.value })}
                            placeholder="AZ-2026-..."
                            className="w-full px-2 py-1 font-mono border border-emerald-600 rounded bg-white"
                          />
                        </div>
                      )}
                      {activeRule.nInvoice !== 'hidden' && (
                        <div>
                          <label className="block text-[10px] font-bold text-slate-700 mb-0.5">
                            N° Invoice {activeRule.nInvoice === 'required' ? <span className="text-red-600">*</span> : '(Opt)'}
                          </label>
                          <input
                            type="text"
                            value={activeCase.nInvoice}
                            onChange={(e) => updateCase(activeWizardIdx, { nInvoice: e.target.value })}
                            placeholder="INV-..."
                            className="w-full px-2 py-1 font-mono border border-slate-300 rounded bg-white"
                          />
                        </div>
                      )}
                      {activeRule.dateInvoice !== 'hidden' && (
                        <div>
                          <label className="block text-[10px] font-bold text-slate-700 mb-0.5">
                            Date Invoice {activeRule.dateInvoice === 'required' ? <span className="text-red-600">*</span> : '(Opt)'}
                          </label>
                          <input
                            type="date"
                            value={activeCase.dateInvoice}
                            onChange={(e) => updateCase(activeWizardIdx, { dateInvoice: e.target.value })}
                            className="w-full px-2 py-1 font-mono border border-slate-300 rounded bg-white"
                          />
                        </div>
                      )}
                      {activeRule.amount !== 'hidden' && (
                        <div>
                          <label className="block text-[10px] font-bold text-slate-700 mb-0.5">
                            Total Amount {activeRule.amount === 'required' ? <span className="text-red-600">*</span> : '(Opt)'}
                          </label>
                          <input
                            type="number"
                            step="0.01"
                            value={activeCase.totalAmount}
                            onChange={(e) => updateCase(activeWizardIdx, { totalAmount: e.target.value })}
                            placeholder="0.00"
                            className="w-full px-2 py-1 font-mono text-right border border-slate-300 rounded bg-white"
                          />
                        </div>
                      )}
                    </div>

                    {/* Multi-Line Charge Table (Job Number + Type Charge per Line inside SAME Case!) */}
                    <div className="border border-slate-300 rounded-lg overflow-hidden">
                      <div className="bg-slate-800 text-white px-3 py-1.5 flex items-center justify-between text-xs">
                        <span className="font-bold">
                          Case #{activeCase.caseIndex} Charge Lines ({activeCase.chargeLines.length}) — Job N° &amp; Type Charge
                        </span>
                        <button
                          type="button"
                          onClick={() => addChargeLine(activeWizardIdx)}
                          className="px-2 py-0.5 text-[11px] font-bold bg-emerald-600 hover:bg-emerald-500 text-white rounded inline-flex items-center gap-1"
                        >
                          <Plus className="w-3 h-3" />
                          Add Charge Line
                        </button>
                      </div>
                      <div className="overflow-x-auto">
                        <table className="w-full text-left border-collapse text-xs">
                          <thead className="bg-slate-100 text-slate-700 text-[10px] uppercase">
                            <tr>
                              <th className="py-1.5 px-2 w-8">#</th>
                              {activeRule.jobNumber !== 'hidden' && <th className="py-1.5 px-2 min-w-[115px]">Job Number {activeRule.jobNumber === 'required' ? '*' : ''}</th>}
                              {activeRule.typeCharge !== 'hidden' && <th className="py-1.5 px-2 min-w-[130px]">Type Charge {activeRule.typeCharge === 'required' ? '*' : ''}</th>}
                              <th className="py-1.5 px-2 w-24 text-right">Line Amt</th>
                              {activeRule.differenceAmount !== 'hidden' && <th className="py-1.5 px-2 w-24 text-right">Diff {activeRule.differenceAmount === 'required' ? '*' : ''}</th>}
                              {activeRule.comment !== 'hidden' && <th className="py-1.5 px-2 min-w-[190px]">Audit Comment {activeRule.comment === 'required' ? `(${MIN_COMMENT_CHARS}+)` : ''}</th>}
                              <th className="py-1.5 px-1 w-8"></th>
                            </tr>
                          </thead>
                          <tbody className="divide-y divide-slate-200">
                            {activeCase.chargeLines.map((cl, li) => {
                              const cc = countCommentChars(cl.comment);
                              return (
                                <tr key={cl.id} className="align-top">
                                  <td className="py-1.5 px-2 font-mono text-slate-500">{li + 1}</td>
                                  {activeRule.jobNumber !== 'hidden' && (
                                    <td className="py-1 px-1.5">
                                      <input
                                        type="text"
                                        value={cl.jobNumber}
                                        onChange={(e) => updateCaseChargeLine(activeWizardIdx, cl.id, { jobNumber: e.target.value })}
                                        placeholder="JOB-..."
                                        className="w-full px-1.5 py-1 font-mono border border-slate-300 rounded bg-white"
                                      />
                                    </td>
                                  )}
                                  {activeRule.typeCharge !== 'hidden' && (
                                    <td className="py-1 px-1.5">
                                      <select
                                        value={cl.typeCharge}
                                        onChange={(e) => updateCaseChargeLine(activeWizardIdx, cl.id, { typeCharge: e.target.value })}
                                        className="w-full px-1.5 py-1 border border-slate-300 rounded bg-white"
                                      >
                                        <option value="">Select...</option>
                                        {workbook.chargeTypes.map((ct) => (
                                          <option key={ct.id} value={ct.typeCharge}>{ct.typeCharge}</option>
                                        ))}
                                      </select>
                                    </td>
                                  )}
                                  <td className="py-1 px-1.5">
                                    <input
                                      type="number"
                                      step="0.01"
                                      value={cl.lineAmount}
                                      onChange={(e) => updateCaseChargeLine(activeWizardIdx, cl.id, { lineAmount: e.target.value })}
                                      placeholder={activeCase.totalAmount || '0.00'}
                                      className="w-full px-1.5 py-1 font-mono text-right border border-slate-300 rounded bg-white"
                                    />
                                  </td>
                                  {activeRule.differenceAmount !== 'hidden' && (
                                    <td className="py-1 px-1.5">
                                      <input
                                        type="number"
                                        step="0.01"
                                        value={cl.differenceAmount}
                                        onChange={(e) => updateCaseChargeLine(activeWizardIdx, cl.id, { differenceAmount: e.target.value })}
                                        placeholder="0.00"
                                        className="w-full px-1.5 py-1 font-mono text-right border border-slate-300 rounded bg-white"
                                      />
                                    </td>
                                  )}
                                  {activeRule.comment !== 'hidden' && (
                                    <td className="py-1 px-1.5">
                                      <input
                                        type="text"
                                        value={cl.comment}
                                        onChange={(e) => updateCaseChargeLine(activeWizardIdx, cl.id, { comment: e.target.value })}
                                        placeholder={activeRule.comment === 'required' ? `Min ${MIN_COMMENT_CHARS} chars...` : 'Optional note...'}
                                        className="w-full px-1.5 py-1 border border-slate-300 rounded bg-white"
                                      />
                                      <div className={`text-[9px] font-mono text-right ${activeRule.comment !== 'required' || cc >= MIN_COMMENT_CHARS ? 'text-emerald-700' : 'text-amber-700'}`}>
                                        {cc}/{MIN_COMMENT_CHARS}
                                      </div>
                                    </td>
                                  )}
                                  <td className="py-1 px-1 text-center">
                                    <button
                                      type="button"
                                      disabled={activeCase.chargeLines.length <= 1}
                                      onClick={() => removeChargeLine(activeWizardIdx, cl.id)}
                                      className="p-1 text-slate-400 hover:text-red-600 disabled:opacity-30"
                                      title="Remove line"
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
              </div>
            </div>
          </form>
        </div>
        );
      })()}
    </section>
  );
};
