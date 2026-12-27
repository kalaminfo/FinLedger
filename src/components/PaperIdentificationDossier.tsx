import React, { useEffect, useMemo, useState } from 'react';
import {
  ChevronLeft,
  ChevronRight,
  Download,
  FileText,
  History,
  MessageSquarePlus,
  Pencil,
  Trash2,
  X,
} from 'lucide-react';
import type {
  DraftRecord,
  QueryLineRecord,
  RequestLineRecord,
  StatusHistoryEntry,
  WorkbookData,
} from '../types';
import {
  downloadDraftDossierPdf,
  downloadQueryDossierPdf,
  downloadRequestDossierPdf,
} from '../utils/dossierPdf';
import {
  formatDraftPdfFileName,
  formatQueryPdfFileName,
  formatRequestPdfFileName,
} from '../utils/pdfNaming';
import {
  analyzeTicketLifecycle,
  collectSortedHistory,
} from '../utils/lifecycleAnalysis';
import { getDraftSlaLevel, getQuerySlaLevel } from '../utils/slaHelpers';
import {
  countCommentChars,
  getStatusRule,
  MIN_COMMENT_CHARS,
  validateStatusTransition,
} from '../utils/validation';
import { InlinePdfPane } from './PdfControls';

const RESOLVED_STATUSES = new Set([
  'closed',
  'resolved',
  'completed',
  'paid',
  'posted',
  'approved',
  'done',
]);

function isResolvedStatus(statut: string): boolean {
  return RESOLVED_STATUSES.has(String(statut || '').trim().toLowerCase());
}

interface PaperIdentificationDossierProps {
  workbook: WorkbookData;
  selectedQuery?: QueryLineRecord | null;
  selectedDraft?: DraftRecord | null;
  selectedRequest?: RequestLineRecord | null;
  currentIndex?: number;
  totalCount?: number;
  canEditStatus?: boolean;
  isAdmin?: boolean;
  initialLineId?: string;
  initialShowAllLines?: boolean;
  onPrev?: () => void;
  onNext?: () => void;
  onClose: () => void;
  onStatusChange?: (rowId: string, nextStatus: string, comment?: string, refAZ?: string) => Promise<void>;
  onCommentChange?: (rowId: string, nextComment: string) => Promise<void>;
  onEditTicket?: (
    docType: 'Query' | 'Draft' | 'Request',
    rowId: string,
    patch: Record<string, unknown>
  ) => Promise<void>;
  onDeleteTicket?: (docType: 'Query' | 'Draft' | 'Request', rowId: string) => Promise<void>;
}

interface NormalizedLine {
  id: string;
  docType: 'Query' | 'Request' | 'Draft';
  groupRefId: string;
  dateHour: string;
  company: string;
  team: string;
  supplier: string;
  responsable: string;
  nInvoice: string;
  dateInvoice: string;
  jobNumber: string;
  refAZ: string;
  amount: number;
  differenceAmount: number;
  categoryType: string;
  typeCharge: string;
  statut: string;
  comment: string;
  createdBy: string;
  pdfId?: string;
  stdPdfName: string;
  directPath: string;
  ageDays: number;
  statusHistory?: StatusHistoryEntry[];
}

export const PaperIdentificationDossier: React.FC<PaperIdentificationDossierProps> = ({
  workbook,
  selectedQuery,
  selectedDraft,
  selectedRequest,
  currentIndex,
  totalCount,
  canEditStatus = false,
  isAdmin = false,
  initialLineId,
  initialShowAllLines = false,
  onPrev,
  onNext,
  onClose,
  onStatusChange,
  onCommentChange,
  onEditTicket,
  onDeleteTicket,
}) => {
  const [activePdfLineId, setActivePdfLineId] = useState<string>('');
  const [commentInput, setCommentInput] = useState<string>('');
  const [refAzInput, setRefAzInput] = useState<string>('');
  const [commentError, setCommentError] = useState<string>('');
  const [statusError, setStatusError] = useState<string>('');
  const [savingComment, setSavingComment] = useState(false);
  const [savingStatus, setSavingStatus] = useState(false);
  const [downloadingDossier, setDownloadingDossier] = useState(false);
  const [downloadMsg, setDownloadMsg] = useState('');
  const [stackAllPdfs, setStackAllPdfs] = useState(true);
  const [pdfFilter, setPdfFilter] = useState<'outstanding' | 'all' | 'resolved'>('all');
  const [editing, setEditing] = useState(false);
  const [editDraft, setEditDraft] = useState<Record<string, string>>({});
  const [savingEdit, setSavingEdit] = useState(false);
  const [editError, setEditError] = useState('');
  const [confirmDelete, setConfirmDelete] = useState(false);
  const [deleting, setDeleting] = useState(false);
  const [selectedLineIds, setSelectedLineIds] = useState<string[]>([]);
  const [bulkStatus, setBulkStatus] = useState<string>('');
  const [bulkComment, setBulkComment] = useState<string>('');
  const [bulkRefAz, setBulkRefAz] = useState<string>('');
  const [bulkSaving, setBulkSaving] = useState(false);
  const [bulkError, setBulkError] = useState('');

  const sla = workbook.slaSettings;

  const relatedLines = useMemo<NormalizedLine[]>(() => {
    if (selectedQuery) {
      const same = workbook.queries.filter((q) => q.idQuery === selectedQuery.idQuery);
      const list = same.length > 0 ? same : [selectedQuery];
      return list.map((q) => ({
        id: q.id,
        docType: 'Query',
        groupRefId: q.idQuery,
        dateHour: q.dateHourQuery,
        company: q.company,
        team: q.team,
        supplier: q.supplier,
        responsable: q.responsable,
        nInvoice: q.nInvoice,
        dateInvoice: q.dateInvoice,
        jobNumber: q.jobNumber,
        refAZ: q.refAZ || '',
        amount: Number(q.amount) || 0,
        differenceAmount: Number(q.differenceAmount) || 0,
        categoryType: q.typeQuery,
        typeCharge: q.typeCharge,
        statut: q.statut,
        comment: q.comment || '',
        createdBy: q.createdBy || q.responsable,
        pdfId: q.pdfId,
        stdPdfName:
          q.pdfFileName ||
          formatQueryPdfFileName({
            company: q.company,
            supplier: q.supplier,
            dateInvoice: q.dateInvoice,
            jobNumber: q.jobNumber,
            idQuery: q.idQuery,
            amount: q.amount,
          }),
        directPath: q.browseLinkPdf,
        ageDays: getQuerySlaLevel(q.dateHourQuery, q.statut, sla).days,
        statusHistory: q.statusHistory,
      }));
    }

    if (selectedRequest) {
      const reqListAll = workbook.requests || [];
      const same = reqListAll.filter((r) => r.idRequest === selectedRequest.idRequest);
      const list = same.length > 0 ? same : [selectedRequest];
      return list.map((r) => ({
        id: r.id,
        docType: 'Request',
        groupRefId: r.idRequest,
        dateHour: r.dateHourRequest,
        company: r.company,
        team: r.team,
        supplier: r.supplier,
        responsable: r.responsable,
        nInvoice: r.nInvoice,
        dateInvoice: r.dateInvoice,
        jobNumber: r.jobNumber,
        refAZ: r.refAZ || '',
        amount: Number(r.amount) || 0,
        differenceAmount: Number(r.differenceAmount) || 0,
        categoryType: r.typeRequest,
        typeCharge: r.typeCharge,
        statut: r.statut,
        comment: r.comment || '',
        createdBy: r.createdBy || r.responsable,
        pdfId: r.pdfId,
        stdPdfName:
          r.pdfFileName ||
          formatRequestPdfFileName({
            company: r.company,
            supplier: r.supplier,
            dateInvoice: r.dateInvoice,
            jobNumber: r.jobNumber,
            idRequest: r.idRequest,
            amount: r.amount,
          }),
        directPath: r.browseLinkPdf,
        ageDays: getQuerySlaLevel(r.dateHourRequest, r.statut, sla).days,
        statusHistory: r.statusHistory,
      }));
    }

    if (selectedDraft) {
      const std =
        selectedDraft.pdfFileName ||
        formatDraftPdfFileName({
          company: selectedDraft.company,
          supplier: selectedDraft.supplier,
          createdAt: selectedDraft.createdAt,
          refAZ: selectedDraft.refAZ,
          invoiceCreditNo: selectedDraft.invoiceCreditNo,
        });
      return [
        {
          id: selectedDraft.id,
          docType: 'Draft',
          groupRefId: selectedDraft.refAZ,
          dateHour: selectedDraft.createdAt.replace('T', ' ').slice(0, 19),
          company: selectedDraft.company,
          team: selectedDraft.company,
          supplier: selectedDraft.supplier,
          responsable: selectedDraft.createdBy,
          nInvoice: selectedDraft.invoiceCreditNo,
          dateInvoice: selectedDraft.createdAt.slice(0, 10),
          jobNumber: selectedDraft.jobNumber || selectedDraft.refAZ,
          refAZ: selectedDraft.refAZ || '',
          amount: Number(selectedDraft.amount) || 0,
          differenceAmount: 0,
          categoryType: 'Draft Pre-Posting',
          typeCharge: 'Pre-Posting Verification',
          statut: selectedDraft.statut || 'New',
          comment:
            selectedDraft.comment ||
            `Pre-posting draft invoice registered under RefAZ ${selectedDraft.refAZ} for accounts payable verification prior to ledger entry.`,
          createdBy: selectedDraft.createdBy,
          pdfId: selectedDraft.pdfId,
          stdPdfName: std,
          directPath: selectedDraft.directLink,
          ageDays: getDraftSlaLevel(selectedDraft.createdAt, sla).days,
          statusHistory: selectedDraft.statusHistory,
        },
      ];
    }

    return [];
  }, [workbook.queries, workbook.requests, selectedQuery, selectedRequest, selectedDraft, sla]);

  const outstandingLines = useMemo(
    () => relatedLines.filter((l) => !isResolvedStatus(l.statut)),
    [relatedLines]
  );
  const resolvedLines = useMemo(
    () => relatedLines.filter((l) => isResolvedStatus(l.statut)),
    [relatedLines]
  );
  const visibleLines = useMemo(() => {
    if (pdfFilter === 'outstanding') return outstandingLines.length > 0 ? outstandingLines : relatedLines;
    if (pdfFilter === 'resolved') return resolvedLines;
    return relatedLines;
  }, [pdfFilter, outstandingLines, resolvedLines, relatedLines]);

  const activeLine = useMemo(
    () =>
      relatedLines.find((l) => l.id === activePdfLineId) ||
      visibleLines[0] ||
      relatedLines[0] ||
      null,
    [relatedLines, visibleLines, activePdfLineId]
  );

  useEffect(() => {
    const primaryId = initialLineId || selectedQuery?.id || selectedRequest?.id || selectedDraft?.id || '';
    const primaryRow =
      relatedLines.find((l) => l.id === primaryId) || relatedLines[0] || null;
    const primaryComment =
      primaryRow?.comment || selectedQuery?.comment || selectedRequest?.comment || selectedDraft?.comment || '';
    const primaryRefAz =
      primaryRow?.refAZ || selectedQuery?.refAZ || selectedRequest?.refAZ || selectedDraft?.refAZ || '';
    setActivePdfLineId(primaryId);
    setCommentInput(primaryComment);
    setRefAzInput(primaryRefAz);
    setCommentError('');
    setStatusError('');
    setDownloadMsg('');
    setEditing(false);
    setEditError('');
    setConfirmDelete(false);
    setSelectedLineIds([]);
    setBulkStatus(primaryRow?.statut || workbook.statuses[0]?.typeStatut || 'Open');
    setBulkComment(primaryComment);
    setBulkRefAz(primaryRefAz);
    setBulkError('');
    // Default to Outstanding Only when a ticket has both outstanding & resolved PDFs,
    // unless caller specifically requested viewing a resolved line or all lines.
    const hasOut = relatedLines.some((l) => !isResolvedStatus(l.statut));
    const hasRes = relatedLines.some((l) => isResolvedStatus(l.statut));
    if (initialShowAllLines || (primaryRow && isResolvedStatus(primaryRow.statut) && hasRes)) {
      setPdfFilter('all');
    } else if (hasOut && hasRes) {
      setPdfFilter('outstanding');
    } else {
      setPdfFilter('all');
    }
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [selectedQuery?.id, selectedRequest?.id, selectedDraft?.id, initialLineId, initialShowAllLines]);

  useEffect(() => {
    if (activeLine) {
      setCommentInput(activeLine.comment || '');
      setRefAzInput(activeLine.refAZ || '');
    }
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [activeLine?.id]);

  // Global Keyboard ArrowLeft / ArrowRight Swipe Navigation (disabled inside form inputs)
  useEffect(() => {
    const onKeyDown = (e: KeyboardEvent) => {
      const target = e.target as HTMLElement | null;
      const tag = target?.tagName?.toLowerCase();
      if (tag === 'input' || tag === 'textarea' || tag === 'select' || target?.isContentEditable) {
        return;
      }
      if (e.key === 'ArrowLeft' && onPrev) {
        e.preventDefault();
        onPrev();
      } else if (e.key === 'ArrowRight' && onNext) {
        e.preventDefault();
        onNext();
      }
    };
    window.addEventListener('keydown', onKeyDown);
    return () => window.removeEventListener('keydown', onKeyDown);
  }, [onPrev, onNext]);

  const chronologicalHistory: StatusHistoryEntry[] = useMemo(() => {
    if (relatedLines.length === 0) return [];
    return collectSortedHistory(
      relatedLines.map((row) => ({
        id: row.id,
        statut: row.statut,
        dateHour: row.dateHour,
        responsable: row.responsable,
        createdBy: row.createdBy,
        refLabel: row.nInvoice,
        statusHistory: row.statusHistory,
      }))
    );
  }, [relatedLines]);

  const primaryLine = relatedLines[0] || null;
  const lifecycle = useMemo(() => {
    if (!primaryLine) return null;
    return analyzeTicketLifecycle({
      refId: primaryLine.groupRefId,
      dateEntered: primaryLine.dateHour,
      responsable: primaryLine.responsable,
      team: primaryLine.team,
      currentStatus: primaryLine.statut,
      invoiceNos: relatedLines.map((l) => l.nInvoice),
      jobNumbers: relatedLines.map((l) => l.jobNumber),
      history: chronologicalHistory,
      workbook,
    });
  }, [primaryLine, relatedLines, chronologicalHistory, workbook]);

  if (!activeLine || !lifecycle) return null;

  const commentCharCount = countCommentChars(commentInput);
  const needsMinComment = activeLine.docType === 'Query' || activeLine.docType === 'Request';

  const handleDownloadDossier = async () => {
    setDownloadingDossier(true);
    setDownloadMsg('');
    try {
      if (selectedQuery) {
        const lines = workbook.queries.filter((q) => q.idQuery === selectedQuery.idQuery);
        const res = await downloadQueryDossierPdf(
          selectedQuery.idQuery,
          lines.length ? lines : [selectedQuery],
          workbook
        );
        setDownloadMsg(
          `Downloaded ${res.fileName}${res.mergedAttachments > 0 ? ` (${res.mergedAttachments} attached PDF merged)` : ''}`
        );
      } else if (selectedRequest) {
        const lines = (workbook.requests || []).filter(
          (r) => r.idRequest === selectedRequest.idRequest
        );
        const res = await downloadRequestDossierPdf(
          selectedRequest.idRequest,
          lines.length ? lines : [selectedRequest],
          workbook
        );
        setDownloadMsg(
          `Downloaded ${res.fileName}${res.mergedAttachments > 0 ? ` (${res.mergedAttachments} attached PDF merged)` : ''}`
        );
      } else if (selectedDraft) {
        const res = await downloadDraftDossierPdf(selectedDraft, workbook);
        setDownloadMsg(
          `Downloaded ${res.fileName}${res.mergedAttachments > 0 ? ` (${res.mergedAttachments} attached PDF merged)` : ''}`
        );
      }
    } catch (err) {
      setDownloadMsg(err instanceof Error ? err.message : 'PDF Dossier generation failed.');
    } finally {
      setDownloadingDossier(false);
    }
  };

  const dossierHeading =
    activeLine.docType === 'Query'
      ? `QUERY IDENTIFICATION DOSSIER · ${activeLine.groupRefId}`
      : activeLine.docType === 'Request'
        ? `REQUEST IDENTIFICATION DOSSIER · ${activeLine.groupRefId}`
        : `DRAFT IDENTIFICATION DOSSIER · ${activeLine.groupRefId}`;

  return (
    <section className="bg-white border-2 border-slate-800 rounded-xl overflow-hidden shadow-lg text-slate-900">
      {/* Enterprise Dossier Control Header */}
      <div className="bg-slate-950 text-white px-4 py-2.5 flex flex-wrap items-center justify-between gap-2 border-b border-slate-800">
        <div className="flex items-center gap-2 min-w-0">
          <FileText
            className={`w-4 h-4 shrink-0 ${
              activeLine.docType === 'Draft'
                ? 'text-emerald-300'
                : activeLine.docType === 'Request'
                  ? 'text-violet-300'
                  : 'text-blue-300'
            }`}
          />
          <span className="text-xs font-bold tracking-tight truncate">{dossierHeading}</span>
          {typeof currentIndex === 'number' && typeof totalCount === 'number' && totalCount > 0 && (
            <span className="px-2 py-0.5 text-[10px] font-mono bg-slate-800 border border-slate-700 rounded">
              {currentIndex + 1} / {totalCount}
            </span>
          )}
        </div>

        <div className="flex flex-wrap items-center gap-1.5">
          {onPrev && onNext && (
            <div className="flex items-center gap-1 mr-1" title="Keyboard Left / Right Arrow Swipe">
              <button
                type="button"
                onClick={onPrev}
                className="px-2 py-1 bg-slate-800 hover:bg-blue-800 text-white text-[11px] font-semibold rounded border border-slate-700 inline-flex items-center gap-0.5"
              >
                <ChevronLeft className="w-3.5 h-3.5" />
                Prev
              </button>
              <button
                type="button"
                onClick={onNext}
                className="px-2 py-1 bg-slate-800 hover:bg-blue-800 text-white text-[11px] font-semibold rounded border border-slate-700 inline-flex items-center gap-0.5"
              >
                Next
                <ChevronRight className="w-3.5 h-3.5" />
              </button>
            </div>
          )}

          {onEditTicket && (
            <button
              type="button"
              onClick={() => {
                setEditError('');
                setConfirmDelete(false);
                if (!editing && activeLine) {
                  setEditDraft({
                    company: activeLine.company || '',
                    supplier: activeLine.supplier || '',
                    team: activeLine.team || '',
                    responsable: activeLine.responsable || '',
                    nInvoice: activeLine.nInvoice || '',
                    dateInvoice: activeLine.dateInvoice || '',
                    amount: String(activeLine.amount ?? 0),
                    differenceAmount: String(activeLine.differenceAmount ?? 0),
                    jobNumber: activeLine.jobNumber || '',
                    typeCharge: activeLine.typeCharge || '',
                    categoryType: activeLine.categoryType || '',
                    refAZ: activeLine.refAZ || '',
                    statut: activeLine.statut || 'Open',
                    comment: activeLine.comment || '',
                  });
                }
                setEditing((v) => !v);
              }}
              className={`px-2.5 py-1 text-[11px] font-semibold rounded inline-flex items-center gap-1 border ${
                editing
                  ? 'bg-amber-600 border-amber-400 text-white'
                  : 'bg-slate-800 hover:bg-amber-700 border-slate-600 text-amber-200'
              }`}
            >
              <Pencil className="w-3.5 h-3.5" />
              {editing ? 'Cancel Edit' : 'Edit'}
            </button>
          )}

          {isAdmin && onDeleteTicket && (
            <button
              type="button"
              onClick={() => {
                setEditing(false);
                setConfirmDelete((v) => !v);
              }}
              className="px-2.5 py-1 bg-red-800 hover:bg-red-700 border border-red-600 text-white text-[11px] font-semibold rounded inline-flex items-center gap-1"
              title="Admin Only: Delete ticket and restore its PDF back to the Basket"
            >
              <Trash2 className="w-3.5 h-3.5" />
              Delete
            </button>
          )}

          <button
            type="button"
            disabled={downloadingDossier}
            onClick={() => void handleDownloadDossier()}
            className="px-3 py-1 bg-blue-700 hover:bg-blue-600 text-white text-[11px] font-semibold rounded inline-flex items-center gap-1.5"
          >
            <Download className="w-3.5 h-3.5" />
            {downloadingDossier
              ? 'Building PDF...'
              : `Download ${activeLine.docType} PDF (${activeLine.groupRefId})`}
          </button>

          <button
            type="button"
            onClick={onClose}
            className="p-1 text-slate-300 hover:text-white hover:bg-slate-800 rounded"
            aria-label="Close dossier"
          >
            <X className="w-4 h-4" />
          </button>
        </div>
      </div>

      {confirmDelete && isAdmin && onDeleteTicket && (
        <div className="bg-red-50 border-b-2 border-red-300 px-4 py-2.5 flex flex-wrap items-center justify-between gap-2 text-xs">
          <span className="font-bold text-red-900">
            Delete {activeLine.docType} line <strong>{activeLine.groupRefId}</strong> (Inv: {activeLine.nInvoice || '—'})?
            Its attached PDF/file will automatically reappear in the <strong>Document Basket</strong>.
          </span>
          <div className="flex items-center gap-2 shrink-0">
            <button
              type="button"
              disabled={deleting}
              onClick={async () => {
                setDeleting(true);
                try {
                  await onDeleteTicket(activeLine.docType, activeLine.id);
                  setConfirmDelete(false);
                  if (relatedLines.length <= 1) {
                    onClose();
                  }
                } catch (err) {
                  setDownloadMsg(err instanceof Error ? err.message : 'Delete failed.');
                } finally {
                  setDeleting(false);
                }
              }}
              className="px-3 py-1 bg-red-700 hover:bg-red-800 text-white font-bold rounded text-[11px]"
            >
              {deleting ? 'Deleting...' : 'Confirm Delete → Restore PDF to Basket'}
            </button>
            <button
              type="button"
              onClick={() => setConfirmDelete(false)}
              className="px-2.5 py-1 bg-white border border-slate-300 text-slate-800 font-semibold rounded text-[11px]"
            >
              Cancel
            </button>
          </div>
        </div>
      )}

      {editing && onEditTicket && (
        <form
          onSubmit={async (e) => {
            e.preventDefault();
            setEditError('');
            setSavingEdit(true);
            try {
              const patch: Record<string, unknown> =
                activeLine.docType === 'Draft'
                  ? {
                      company: editDraft.company,
                      supplier: editDraft.supplier,
                      invoiceCreditNo: editDraft.nInvoice,
                      jobNumber: editDraft.jobNumber,
                      amount: Number(editDraft.amount) || 0,
                      refAZ: editDraft.refAZ,
                      statut: editDraft.statut,
                      comment: editDraft.comment,
                    }
                  : {
                      company: editDraft.company,
                      supplier: editDraft.supplier,
                      team: editDraft.team,
                      responsable: editDraft.responsable,
                      nInvoice: editDraft.nInvoice,
                      dateInvoice: editDraft.dateInvoice,
                      amount: Number(editDraft.amount) || 0,
                      differenceAmount: Number(editDraft.differenceAmount) || 0,
                      jobNumber: editDraft.jobNumber,
                      typeCharge: editDraft.typeCharge,
                      ...(activeLine.docType === 'Query'
                        ? { typeQuery: editDraft.categoryType }
                        : { typeRequest: editDraft.categoryType }),
                      refAZ: editDraft.refAZ,
                      statut: editDraft.statut,
                      comment: editDraft.comment,
                    };
              await onEditTicket(activeLine.docType, activeLine.id, patch);
              setEditing(false);
              setDownloadMsg(`Updated ${activeLine.docType} ${activeLine.groupRefId} (${editDraft.nInvoice || 'line'}).`);
            } catch (err) {
              setEditError(err instanceof Error ? err.message : 'Failed to save changes.');
            } finally {
              setSavingEdit(false);
            }
          }}
          className="bg-amber-50 border-b-2 border-amber-300 px-4 py-3 space-y-2.5 text-xs"
        >
          <div className="flex items-center justify-between">
            <span className="font-bold text-amber-950 uppercase tracking-wide text-[11px]">
              Edit {activeLine.docType} Line · {activeLine.groupRefId} ({activeLine.nInvoice || '—'})
            </span>
            {editError && <span className="text-red-700 font-semibold">{editError}</span>}
          </div>
          <div className="grid grid-cols-2 sm:grid-cols-4 lg:grid-cols-6 gap-2">
            <label className="space-y-0.5">
              <span className="text-[10px] font-semibold text-slate-600">Company</span>
              <input
                className="w-full px-2 py-1 border border-slate-300 rounded bg-white"
                value={editDraft.company || ''}
                onChange={(e) => setEditDraft((p) => ({ ...p, company: e.target.value }))}
              />
            </label>
            <label className="space-y-0.5 sm:col-span-2">
              <span className="text-[10px] font-semibold text-slate-600">Supplier</span>
              <input
                className="w-full px-2 py-1 border border-slate-300 rounded bg-white"
                value={editDraft.supplier || ''}
                onChange={(e) => setEditDraft((p) => ({ ...p, supplier: e.target.value }))}
              />
            </label>
            <label className="space-y-0.5">
              <span className="text-[10px] font-semibold text-slate-600">Invoice N°</span>
              <input
                className="w-full px-2 py-1 border border-slate-300 rounded bg-white font-mono"
                value={editDraft.nInvoice || ''}
                onChange={(e) => setEditDraft((p) => ({ ...p, nInvoice: e.target.value }))}
              />
            </label>
            <label className="space-y-0.5">
              <span className="text-[10px] font-semibold text-slate-600">Amount</span>
              <input
                type="number"
                step="0.01"
                className="w-full px-2 py-1 border border-slate-300 rounded bg-white font-mono"
                value={editDraft.amount || '0'}
                onChange={(e) => setEditDraft((p) => ({ ...p, amount: e.target.value }))}
              />
            </label>
            <label className="space-y-0.5">
              <span className="text-[10px] font-semibold text-slate-600">Status</span>
              <select
                className="w-full px-2 py-1 border border-slate-300 rounded bg-white font-semibold"
                value={editDraft.statut || ''}
                onChange={(e) => setEditDraft((p) => ({ ...p, statut: e.target.value }))}
              >
                {workbook.statuses.map((s) => (
                  <option key={s.id} value={s.typeStatut}>{s.typeStatut}</option>
                ))}
              </select>
            </label>
            {activeLine.docType !== 'Draft' && (
              <>
                <label className="space-y-0.5">
                  <span className="text-[10px] font-semibold text-slate-600">Date Invoice</span>
                  <input
                    type="date"
                    className="w-full px-2 py-1 border border-slate-300 rounded bg-white font-mono"
                    value={(editDraft.dateInvoice || '').slice(0, 10)}
                    onChange={(e) => setEditDraft((p) => ({ ...p, dateInvoice: e.target.value }))}
                  />
                </label>
                <label className="space-y-0.5">
                  <span className="text-[10px] font-semibold text-slate-600">Variance</span>
                  <input
                    type="number"
                    step="0.01"
                    className="w-full px-2 py-1 border border-slate-300 rounded bg-white font-mono"
                    value={editDraft.differenceAmount || '0'}
                    onChange={(e) => setEditDraft((p) => ({ ...p, differenceAmount: e.target.value }))}
                  />
                </label>
                <label className="space-y-0.5">
                  <span className="text-[10px] font-semibold text-slate-600">Responsable</span>
                  <input
                    className="w-full px-2 py-1 border border-slate-300 rounded bg-white"
                    value={editDraft.responsable || ''}
                    onChange={(e) => setEditDraft((p) => ({ ...p, responsable: e.target.value }))}
                  />
                </label>
                <label className="space-y-0.5">
                  <span className="text-[10px] font-semibold text-slate-600">Team</span>
                  <input
                    className="w-full px-2 py-1 border border-slate-300 rounded bg-white"
                    value={editDraft.team || ''}
                    onChange={(e) => setEditDraft((p) => ({ ...p, team: e.target.value }))}
                  />
                </label>
                <label className="space-y-0.5">
                  <span className="text-[10px] font-semibold text-slate-600">Category / Type</span>
                  <input
                    className="w-full px-2 py-1 border border-slate-300 rounded bg-white"
                    value={editDraft.categoryType || ''}
                    onChange={(e) => setEditDraft((p) => ({ ...p, categoryType: e.target.value }))}
                  />
                </label>
                <label className="space-y-0.5">
                  <span className="text-[10px] font-semibold text-slate-600">Charge Type</span>
                  <input
                    className="w-full px-2 py-1 border border-slate-300 rounded bg-white"
                    value={editDraft.typeCharge || ''}
                    onChange={(e) => setEditDraft((p) => ({ ...p, typeCharge: e.target.value }))}
                  />
                </label>
              </>
            )}
            <label className="space-y-0.5">
              <span className="text-[10px] font-semibold text-slate-600">Job Number</span>
              <input
                className="w-full px-2 py-1 border border-slate-300 rounded bg-white font-mono"
                value={editDraft.jobNumber || ''}
                onChange={(e) => setEditDraft((p) => ({ ...p, jobNumber: e.target.value }))}
              />
            </label>
            <label className="space-y-0.5">
              <span className="text-[10px] font-semibold text-slate-600">Ref AZ</span>
              <input
                className="w-full px-2 py-1 border border-slate-300 rounded bg-white font-mono"
                value={editDraft.refAZ || ''}
                onChange={(e) => setEditDraft((p) => ({ ...p, refAZ: e.target.value }))}
              />
            </label>
            <label className="space-y-0.5 col-span-2 sm:col-span-4">
              <span className="text-[10px] font-semibold text-slate-600">Comment</span>
              <input
                className="w-full px-2 py-1 border border-slate-300 rounded bg-white"
                value={editDraft.comment || ''}
                onChange={(e) => setEditDraft((p) => ({ ...p, comment: e.target.value }))}
              />
            </label>
          </div>
          <div className="flex items-center justify-end gap-2">
            <button
              type="button"
              onClick={() => setEditing(false)}
              className="px-3 py-1 bg-white border border-slate-300 text-slate-800 rounded font-semibold"
            >
              Cancel
            </button>
            <button
              type="submit"
              disabled={savingEdit}
              className="px-4 py-1 bg-amber-700 hover:bg-amber-800 text-white rounded font-bold"
            >
              {savingEdit ? 'Saving...' : 'Save Changes'}
            </button>
          </div>
        </form>
      )}

      {downloadMsg && (
        <div className="bg-emerald-50 border-b border-emerald-200 px-4 py-1.5 text-[11px] font-medium text-emerald-900">
          {downloadMsg}
        </div>
      )}

      {/* Newspaper Editorial Masthead Identification */}
      <div className="bg-[#f8f6f0] border-b-2 border-slate-900 px-4 py-3 flex flex-wrap items-center justify-between gap-3">
        <div className="flex items-center gap-3 min-w-0">
          {workbook.brandConfig?.logoUrl || workbook.brandConfig?.groupLogoUrl ? (
            <img
              src={workbook.brandConfig.logoUrl || workbook.brandConfig.groupLogoUrl}
              alt="Company Logo"
              className="w-11 h-11 object-contain bg-white border border-slate-400 rounded p-0.5 shrink-0"
            />
          ) : (
            <div className="w-11 h-11 bg-slate-950 text-white font-black text-sm flex items-center justify-center rounded border border-slate-700 shrink-0">
              {(workbook.brandConfig?.companyName || activeLine.company || 'FL')
                .split(/\s+/)
                .map((w) => w[0])
                .filter(Boolean)
                .slice(0, 2)
                .join('')
                .toUpperCase()}
            </div>
          )}
          <div className="min-w-0">
            <div className="text-[10px] font-bold uppercase tracking-widest text-slate-600 truncate">
              {workbook.brandConfig?.companyName || activeLine.company} · {activeLine.docType} Identification Edition
            </div>
            <div className="font-mono text-xl sm:text-2xl font-black text-slate-950 tracking-tight truncate">
              {activeLine.groupRefId}
            </div>
            <div className="text-xs font-bold text-blue-900 truncate">
              {activeLine.supplier} · Entered {lifecycle.dateEntered} · Owner: {lifecycle.responsable}
            </div>
          </div>
        </div>
        <div className="text-right shrink-0">
          <div className="text-[10px] uppercase tracking-wider font-bold text-slate-500">Current Stage</div>
          <div className="text-sm font-extrabold text-slate-900">{activeLine.statut}</div>
          <div className="text-[11px] font-mono font-bold text-blue-900">
            Total Elapsed: {lifecycle.totalElapsedLabel}
          </div>
        </div>
      </div>

      {/* Lifecycle, Push Date Status & Duration Analysis Strip */}
      <div className="bg-amber-50/60 border-b border-slate-300 px-4 py-2.5 space-y-2">
        <div className="grid grid-cols-2 sm:grid-cols-3 lg:grid-cols-6 gap-2 text-xs">
          <div className="bg-white border border-slate-200 rounded px-2.5 py-1.5">
            <div className="text-[10px] font-semibold text-slate-500">Date Entered</div>
            <div className="font-mono font-bold text-slate-900 truncate">{lifecycle.dateEntered}</div>
          </div>
          <div className="bg-white border border-slate-200 rounded px-2.5 py-1.5">
            <div className="text-[10px] font-semibold text-slate-500">Responsable</div>
            <div className="font-bold text-slate-900 truncate">{lifecycle.responsable}</div>
          </div>
          <div className="bg-white border border-slate-200 rounded px-2.5 py-1.5">
            <div className="text-[10px] font-semibold text-slate-500">Total Elapsed</div>
            <div className="font-mono font-extrabold text-blue-900">{lifecycle.totalElapsedLabel}</div>
          </div>
          <div className="bg-white border border-slate-200 rounded px-2.5 py-1.5">
            <div className="text-[10px] font-semibold text-slate-500">1st Action Latency</div>
            <div className="font-mono font-bold text-slate-900">{lifecycle.firstActionLatencyLabel}</div>
          </div>
          <div className="bg-white border border-slate-200 rounded px-2.5 py-1.5">
            <div className="text-[10px] font-semibold text-slate-500">Current Stage Age</div>
            <div className="font-mono font-bold text-amber-800">{lifecycle.currentStageAgeLabel}</div>
          </div>
          <div className="bg-white border border-slate-200 rounded px-2.5 py-1.5">
            <div className="text-[10px] font-semibold text-slate-500">Status Changes</div>
            <div className="font-mono font-bold text-slate-900">{lifecycle.transitionCount} step(s)</div>
          </div>
        </div>

        {(lifecycle.linkedIdentifications.length > 0 || lifecycle.pushNotes.length > 0) && (
          <div className="flex flex-wrap items-center gap-2 text-[11px] bg-white border border-slate-200 rounded px-2.5 py-1.5">
            <span className="font-bold text-slate-700">Push Dates &amp; Follow-up:</span>
            {lifecycle.linkedIdentifications.map((p, i) => (
              <span key={i} className="font-mono bg-blue-50 border border-blue-200 text-blue-950 px-2 py-0.5 rounded">
                {p.entity} ({p.ourReference}) · P1: {p.push1} · P2: {p.push2} · P3: {p.push3} · {p.statut}
              </span>
            ))}
            {lifecycle.pushNotes.map((pn) => (
              <span key={pn.id} className="font-mono bg-amber-50 border border-amber-200 text-amber-900 px-2 py-0.5 rounded">
                {pn.changedAt.slice(0, 10)}: {pn.toStatus}
              </span>
            ))}
          </div>
        )}
      </div>

      {/* SECTION 1: PARTY & INVOICE IDENTIFICATION */}
      <div className="p-4 bg-slate-50 border-b border-slate-200 space-y-3">
        <div className="flex flex-wrap items-center justify-between gap-2">
          <div className="text-[11px] font-bold uppercase tracking-wider text-blue-900">
            1. Party &amp; Invoice Identification
          </div>
          <div className="text-[11px] font-mono text-slate-500 truncate" title={activeLine.stdPdfName}>
            Archive File: {activeLine.stdPdfName}
          </div>
        </div>

        <div className="grid grid-cols-2 sm:grid-cols-4 lg:grid-cols-6 gap-2.5 text-xs bg-white border border-slate-200 rounded-lg p-3">
          <div>
            <div className="text-[10px] font-semibold text-slate-500">Company / Team</div>
            <div className="font-mono font-bold text-slate-900">
              {activeLine.company} · {activeLine.team}
            </div>
          </div>
          <div className="sm:col-span-2">
            <div className="text-[10px] font-semibold text-slate-500">Supplier</div>
            <div className="font-bold text-slate-900 truncate" title={activeLine.supplier}>
              {activeLine.supplier}
            </div>
          </div>
          <div>
            <div className="text-[10px] font-semibold text-slate-500">Coordinator / Owner</div>
            <div className="font-semibold text-slate-800 truncate">{activeLine.responsable}</div>
          </div>
          <div>
            <div className="text-[10px] font-semibold text-slate-500">Invoice N° · Date</div>
            <div className="font-mono font-semibold text-slate-900 truncate">
              {activeLine.nInvoice} · {activeLine.dateInvoice}
            </div>
          </div>
          <div>
            <div className="text-[10px] font-semibold text-slate-500">Job / Ref Key</div>
            <div className="font-mono font-semibold text-slate-800 truncate">{activeLine.jobNumber}</div>
          </div>
          <div>
            <div className="text-[10px] font-semibold text-slate-500">Billed Amount</div>
            <div className="font-mono font-bold text-slate-900 tabular-nums">
              {activeLine.amount > 0 ? activeLine.amount.toFixed(2) : '—'}
            </div>
          </div>
          <div>
            <div className="text-[10px] font-semibold text-slate-500">Variance Amount</div>
            <div className="font-mono font-bold text-red-700 tabular-nums">
              {activeLine.differenceAmount > 0 ? activeLine.differenceAmount.toFixed(2) : '0.00'}
            </div>
          </div>
          <div>
            <div className="text-[10px] font-semibold text-slate-500">Category / Type</div>
            <div className="font-semibold text-blue-900 truncate">{activeLine.categoryType}</div>
          </div>
          <div>
            <div className="text-[10px] font-semibold text-slate-500">Charge Classification</div>
            <div className="font-semibold text-slate-800 truncate">{activeLine.typeCharge}</div>
          </div>
          <div>
            <div className="text-[10px] font-semibold text-slate-500">Registered / Age</div>
            <div className="font-mono text-slate-800">
              {activeLine.dateHour.slice(0, 10)} ({activeLine.ageDays}d)
            </div>
          </div>
          <div>
            <div className="text-[10px] font-semibold text-slate-500">Current Status</div>
            {canEditStatus && onStatusChange ? (
              <select
                value={activeLine.statut}
                disabled={savingStatus}
                onChange={async (e) => {
                  const nextStatus = e.target.value;
                  setStatusError('');
                  const validationMsg = validateStatusTransition(
                    workbook.statuses,
                    nextStatus,
                    commentInput,
                    refAzInput
                  );
                  if (validationMsg) {
                    setStatusError(validationMsg);
                    return;
                  }
                  setSavingStatus(true);
                  try {
                    await onStatusChange(activeLine.id, nextStatus, commentInput, refAzInput);
                  } catch (err) {
                    setStatusError(err instanceof Error ? err.message : 'Status update rejected.');
                  } finally {
                    setSavingStatus(false);
                  }
                }}
                className="w-full px-1.5 py-0.5 text-xs font-bold border border-blue-700 rounded bg-blue-50 text-blue-950"
              >
                {workbook.statuses.map((s) => {
                  const sRule = getStatusRule(workbook.statuses, s.typeStatut);
                  return (
                    <option key={s.id} value={s.typeStatut}>
                      {s.typeStatut}{sRule.requireRefAz ? ' (Ref AZ Req.)' : ''}
                    </option>
                  );
                })}
              </select>
            ) : (
              <div className="font-bold text-blue-900">{activeLine.statut}</div>
            )}
          </div>
          {canEditStatus && onStatusChange && (
            <div className="sm:col-span-2 lg:col-span-2">
              <div className="text-[10px] font-semibold text-slate-500">
                Ref AZ Key {activeLine.statut.toLowerCase() === 'drafted' ? '(Required *)' : '(Required for Drafted)'}
              </div>
              <input
                type="text"
                value={refAzInput}
                onChange={(e) => {
                  setRefAzInput(e.target.value);
                  setStatusError('');
                }}
                placeholder="e.g. AZ-2026-90450"
                className="w-full px-2 py-0.5 text-xs font-mono border border-slate-300 rounded bg-white"
              />
            </div>
          )}
        </div>

        {statusError && (
          <div className="bg-red-50 border border-red-200 rounded-lg px-3 py-2 text-xs font-semibold text-red-700">
            {statusError}
          </div>
        )}

        {/* Full Audit Comment Box */}
        {canEditStatus && onCommentChange ? (
          <form
            onSubmit={async (e) => {
              e.preventDefault();
              setCommentError('');
              setStatusError('');
              if (needsMinComment && commentCharCount < MIN_COMMENT_CHARS) {
                setCommentError(
                  `Audit comment requires at least ${MIN_COMMENT_CHARS} characters (currently ${commentCharCount} chars).`
                );
                return;
              }
              setSavingComment(true);
              try {
                await onCommentChange(activeLine.id, commentInput);
              } finally {
                setSavingComment(false);
              }
            }}
            className="bg-white border border-slate-200 rounded-lg p-2.5 space-y-1.5"
          >
            <div className="flex items-start gap-2">
              <MessageSquarePlus className="w-4 h-4 text-slate-500 shrink-0 mt-1.5" />
              <textarea
                rows={2}
                value={commentInput}
                onChange={(e) => {
                  setCommentInput(e.target.value);
                  setCommentError('');
                  setStatusError('');
                }}
                placeholder={`Detailed operational comment (minimum ${MIN_COMMENT_CHARS} characters required for status updates)...`}
                className="flex-1 px-2.5 py-1.5 text-xs border border-slate-300 rounded resize-y"
              />
              <button
                type="submit"
                disabled={savingComment}
                className="px-3 py-1.5 bg-slate-900 hover:bg-blue-800 text-white text-xs font-semibold rounded shrink-0"
              >
                {savingComment ? 'Saving...' : 'Save Comment'}
              </button>
            </div>
            <div className="flex items-center justify-between text-[11px] pl-6">
              <span className={needsMinComment && commentCharCount < MIN_COMMENT_CHARS ? 'text-amber-700 font-semibold' : 'text-emerald-700 font-semibold'}>
                Character Count: {commentCharCount}{needsMinComment ? ` / ${MIN_COMMENT_CHARS} minimum chars` : ' chars (min 25c for status change)'}
              </span>
              {commentError && <span className="text-red-700 font-semibold">{commentError}</span>}
            </div>
          </form>
        ) : (
          <div className="bg-white border border-slate-200 rounded-lg px-3 py-2 text-xs leading-relaxed">
            <span className="font-bold text-slate-700">Operational Comment: </span>
            <span className="text-slate-800 whitespace-pre-wrap">{activeLine.comment}</span>
          </div>
        )}
      </div>

      {/* SECTION 2: CHRONOLOGICAL STATUS AUDIT TRAIL */}
      <div className="p-4 bg-white border-b border-slate-200 space-y-2">
        <div className="flex items-center justify-between gap-2">
          <div className="flex items-center gap-1.5 text-[11px] font-bold uppercase tracking-wider text-slate-800">
            <History className="w-3.5 h-3.5 text-blue-800" />
            2. Chronological Status Audit Trail ({lifecycle.timelineRows.length})
          </div>
          <span className="text-[11px] text-slate-500">Transitions, elapsed durations &amp; authorized user</span>
        </div>

        <div className="max-h-44 overflow-y-auto border border-slate-200 rounded-lg">
          <table className="w-full table-fixed text-left border-collapse text-[11px]">
            <thead className="sticky top-0 bg-slate-800 text-white">
              <tr>
                <th className="py-1.5 px-2.5 w-[20%]">Date &amp; Time</th>
                <th className="py-1.5 px-2.5 w-[30%]">Status Transition</th>
                <th className="py-1.5 px-2.5 w-[18%]">Authorized User</th>
                <th className="py-1.5 px-2.5 w-[14%]">Stage / Cumul.</th>
                <th className="py-1.5 px-2.5 w-[18%]">Audit Note</th>
              </tr>
            </thead>
            <tbody className="divide-y divide-slate-200">
              {lifecycle.timelineRows.map((h) => (
                <tr key={h.id} className="hover:bg-slate-50">
                  <td className="py-1.5 px-2.5 font-mono text-slate-700 truncate">
                    {h.changedAt.replace('T', ' ').slice(0, 19)}
                  </td>
                  <td className="py-1.5 px-2.5 font-semibold text-slate-900 truncate">
                    <span className="text-slate-500">{h.fromStatus}</span> →{' '}
                    <span className="text-blue-900 font-bold">{h.toStatus}</span>
                  </td>
                  <td className="py-1.5 px-2.5 text-slate-800 truncate">{h.changedBy}</td>
                  <td className="py-1.5 px-2.5 font-mono text-blue-900 font-semibold truncate">
                    {h.stageElapsedLabel} · {h.cumulativeElapsedLabel}
                  </td>
                  <td className="py-1.5 px-2.5 text-slate-500 truncate" title={h.note}>
                    {h.note || '—'}
                  </td>
                </tr>
              ))}
            </tbody>
          </table>
        </div>
      </div>

      {/* SECTION 3: ATTACHED SOURCE DOCUMENTS & LIVE PDF PREVIEW */}
      <div className="bg-slate-100">
        <div className="px-4 py-2 bg-slate-800 text-white flex flex-wrap items-center justify-between gap-2 text-xs">
          <div className="flex flex-wrap items-center gap-2">
            <span className="font-bold">
              3. Attached Source Documents ({visibleLines.length} shown · {outstandingLines.length} Outstanding · {resolvedLines.length} Resolved · {relatedLines.length} Total)
            </span>
            {relatedLines.length > 1 && (
              <div className="flex items-center gap-1 bg-slate-900 p-0.5 rounded border border-slate-700">
                <button
                  type="button"
                  onClick={() => setPdfFilter('outstanding')}
                  className={`px-2 py-0.5 rounded text-[10px] font-bold ${
                    pdfFilter === 'outstanding'
                      ? 'bg-amber-600 text-white'
                      : 'text-slate-300 hover:text-white'
                  }`}
                >
                  Outstanding Only ({outstandingLines.length})
                </button>
                <button
                  type="button"
                  onClick={() => setPdfFilter('all')}
                  className={`px-2 py-0.5 rounded text-[10px] font-bold ${
                    pdfFilter === 'all'
                      ? 'bg-blue-700 text-white'
                      : 'text-slate-300 hover:text-white'
                  }`}
                >
                  All PDFs ({relatedLines.length})
                </button>
                <button
                  type="button"
                  onClick={() => setPdfFilter('resolved')}
                  className={`px-2 py-0.5 rounded text-[10px] font-bold ${
                    pdfFilter === 'resolved'
                      ? 'bg-emerald-700 text-white'
                      : 'text-slate-300 hover:text-white'
                  }`}
                >
                  Resolved / Closed ({resolvedLines.length})
                </button>
              </div>
            )}
          </div>
          <div className="flex flex-wrap items-center gap-1.5">
            {visibleLines.length > 1 && (
              <button
                type="button"
                onClick={() => setStackAllPdfs((v) => !v)}
                className={`px-2.5 py-1 rounded text-[11px] font-bold border transition-colors ${
                  stackAllPdfs
                    ? 'bg-emerald-700 border-emerald-400 text-white'
                    : 'bg-slate-900 border-slate-600 text-slate-200 hover:text-white'
                }`}
              >
                {stackAllPdfs ? 'Viewing: All One Below One' : 'Show All One Below One'}
              </button>
            )}
            {visibleLines.map((line, i) => {
              const isActive = line.id === activeLine.id;
              const lineDone = isResolvedStatus(line.statut);
              return (
                <button
                  key={line.id}
                  type="button"
                  onClick={() => {
                    setActivePdfLineId(line.id);
                    setStackAllPdfs(false);
                  }}
                  className={`px-2.5 py-1 rounded text-[11px] font-mono font-semibold border transition-colors inline-flex items-center gap-1.5 ${
                    !stackAllPdfs && isActive
                      ? 'bg-blue-700 border-blue-400 text-white'
                      : 'bg-slate-900 border-slate-700 text-slate-300 hover:text-white'
                  }`}
                  title={`${line.stdPdfName} — Status: ${line.statut}`}
                >
                  <span>
                    #{i + 1} · {line.nInvoice}
                    {line.amount > 0 ? ` (${line.amount.toFixed(2)})` : ''}
                  </span>
                  <span
                    className={`px-1 py-0 text-[9px] rounded font-sans font-bold ${
                      lineDone ? 'bg-emerald-700 text-white' : 'bg-amber-600 text-white'
                    }`}
                  >
                    {line.statut}
                  </span>
                </button>
              );
            })}
          </div>
        </div>

        {/* Per-File Status Control Matrix & Bulk Multi-Select Update (one ticket ID, many files) */}
        {relatedLines.length > 0 && (
          <div className="bg-white border-b border-slate-300 px-3 py-2.5 space-y-2 text-xs">
            <div className="flex flex-wrap items-center justify-between gap-2">
              <div className="font-bold text-slate-800 text-[11px] uppercase tracking-wide">
                Per-File Status Matrix · {activeLine.groupRefId} ({relatedLines.length} file{relatedLines.length === 1 ? '' : 's'})
              </div>
              {selectedLineIds.length > 0 && (
                <span className="px-2 py-0.5 rounded bg-blue-100 text-blue-900 font-bold text-[10px]">
                  {selectedLineIds.length} selected for status update
                </span>
              )}
            </div>

            {canEditStatus && onStatusChange && selectedLineIds.length > 0 && (
              <div className="bg-blue-50 border border-blue-200 rounded-lg p-2 flex flex-wrap items-end gap-2">
                <label className="space-y-0.5 min-w-[140px]">
                  <span className="text-[10px] font-bold text-blue-950 block">New Status (Selected)</span>
                  <select
                    value={bulkStatus}
                    onChange={(e) => {
                      setBulkStatus(e.target.value);
                      setBulkError('');
                    }}
                    className="w-full px-2 py-1 text-xs font-bold border border-blue-400 rounded bg-white text-slate-900"
                  >
                    {workbook.statuses.map((s) => {
                      const sRule = getStatusRule(workbook.statuses, s.typeStatut);
                      return (
                        <option key={s.id} value={s.typeStatut}>
                          {s.typeStatut}{sRule.requireRefAz ? ' (Ref AZ Req.)' : ''}
                        </option>
                      );
                    })}
                  </select>
                </label>
                <label className="space-y-0.5 min-w-[130px]">
                  <span className="text-[10px] font-bold text-blue-950 block">Ref AZ (if Drafted)</span>
                  <input
                    type="text"
                    value={bulkRefAz}
                    onChange={(e) => {
                      setBulkRefAz(e.target.value);
                      setBulkError('');
                    }}
                    placeholder="e.g. AZ-2026-..."
                    className="w-full px-2 py-1 text-xs font-mono border border-blue-300 rounded bg-white"
                  />
                </label>
                <label className="space-y-0.5 flex-1 min-w-[200px]">
                  <span className="text-[10px] font-bold text-blue-950 block">
                    Comment ({countCommentChars(bulkComment)} / {MIN_COMMENT_CHARS} min chars)
                  </span>
                  <input
                    type="text"
                    value={bulkComment}
                    onChange={(e) => {
                      setBulkComment(e.target.value);
                      setBulkError('');
                    }}
                    placeholder={`Reason for status update (min ${MIN_COMMENT_CHARS} chars)...`}
                    className="w-full px-2 py-1 text-xs border border-blue-300 rounded bg-white"
                  />
                </label>
                <button
                  type="button"
                  disabled={bulkSaving}
                  onClick={async () => {
                    setBulkError('');
                    const vErr = validateStatusTransition(
                      workbook.statuses,
                      bulkStatus,
                      bulkComment,
                      bulkRefAz
                    );
                    if (vErr) {
                      setBulkError(vErr);
                      return;
                    }
                    setBulkSaving(true);
                    try {
                      for (const lineId of selectedLineIds) {
                        await onStatusChange(lineId, bulkStatus, bulkComment, bulkRefAz);
                      }
                      setDownloadMsg(
                        `Updated status to "${bulkStatus}" for ${selectedLineIds.length} selected file(s). Unselected files kept their own status.`
                      );
                      setSelectedLineIds([]);
                    } catch (err) {
                      setBulkError(err instanceof Error ? err.message : 'Bulk status update failed.');
                    } finally {
                      setBulkSaving(false);
                    }
                  }}
                  className="px-3 py-1 bg-blue-700 hover:bg-blue-800 text-white text-xs font-bold rounded shrink-0"
                >
                  {bulkSaving
                    ? 'Applying...'
                    : `Apply Status to Selected (${selectedLineIds.length})`}
                </button>
              </div>
            )}

            {bulkError && (
              <div className="bg-red-50 border border-red-200 rounded px-2.5 py-1.5 text-[11px] font-semibold text-red-700">
                {bulkError}
              </div>
            )}

            <div className="overflow-x-auto border border-slate-200 rounded-lg max-h-52 overflow-y-auto">
              <table className="w-full text-left border-collapse text-[11px]">
                <thead className="bg-slate-100 text-slate-700 sticky top-0 z-10 border-b border-slate-200">
                  <tr>
                    {canEditStatus && onStatusChange && (
                      <th className="py-1.5 px-2 w-8 text-center">
                        <input
                          type="checkbox"
                          aria-label="Select all files"
                          checked={
                            visibleLines.length > 0 &&
                            visibleLines.every((l) => selectedLineIds.includes(l.id))
                          }
                          onChange={(e) => {
                            if (e.target.checked) {
                              setSelectedLineIds(visibleLines.map((l) => l.id));
                            } else {
                              setSelectedLineIds([]);
                            }
                          }}
                        />
                      </th>
                    )}
                    <th className="py-1.5 px-2 w-8">#</th>
                    <th className="py-1.5 px-2">Invoice N°</th>
                    <th className="py-1.5 px-2">Date</th>
                    <th className="py-1.5 px-2 text-right">Amount</th>
                    <th className="py-1.5 px-2">PDF File</th>
                    <th className="py-1.5 px-2 min-w-[155px]">File Status</th>
                  </tr>
                </thead>
                <tbody className="divide-y divide-slate-100">
                  {visibleLines.map((line, i) => {
                    const checked = selectedLineIds.includes(line.id);
                    const done = isResolvedStatus(line.statut);
                    return (
                      <tr
                        key={line.id}
                        className={`hover:bg-slate-50 ${checked ? 'bg-blue-50/70' : ''}`}
                      >
                        {canEditStatus && onStatusChange && (
                          <td className="py-1 px-2 text-center">
                            <input
                              type="checkbox"
                              checked={checked}
                              onChange={(e) => {
                                if (e.target.checked) {
                                  setSelectedLineIds((prev) =>
                                    prev.includes(line.id) ? prev : [...prev, line.id]
                                  );
                                } else {
                                  setSelectedLineIds((prev) => prev.filter((x) => x !== line.id));
                                }
                              }}
                            />
                          </td>
                        )}
                        <td className="py-1 px-2 font-mono text-slate-500">{i + 1}</td>
                        <td className="py-1 px-2 font-mono font-bold text-slate-900">
                          <button
                            type="button"
                            onClick={() => {
                              setActivePdfLineId(line.id);
                              setStackAllPdfs(false);
                            }}
                            className="hover:text-blue-700 hover:underline text-left"
                          >
                            {line.nInvoice || '—'}
                          </button>
                        </td>
                        <td className="py-1 px-2 font-mono text-slate-600">
                          {line.dateInvoice || '—'}
                        </td>
                        <td className="py-1 px-2 font-mono text-right tabular-nums text-slate-900">
                          {line.amount > 0 ? line.amount.toFixed(2) : '—'}
                        </td>
                        <td
                          className="py-1 px-2 font-mono text-slate-600 max-w-[240px] truncate"
                          title={line.stdPdfName}
                        >
                          {line.stdPdfName}
                        </td>
                        <td className="py-1 px-2">
                          {canEditStatus && onStatusChange ? (
                            <select
                              value={line.statut}
                              disabled={savingStatus || bulkSaving}
                              onChange={async (e) => {
                                const nextSt = e.target.value;
                                setBulkError('');
                                const effComment =
                                  countCommentChars(line.comment) >= MIN_COMMENT_CHARS
                                    ? line.comment
                                    : commentInput;
                                const effRef = refAzInput || line.refAZ || '';
                                const vErr = validateStatusTransition(
                                  workbook.statuses,
                                  nextSt,
                                  effComment,
                                  effRef
                                );
                                if (vErr) {
                                  setActivePdfLineId(line.id);
                                  setCommentInput(effComment);
                                  setRefAzInput(effRef);
                                  setBulkError(
                                    `[${line.nInvoice || `File #${i + 1}`}] ${vErr} — check it and use the Bulk Bar above or the Comment field.`
                                  );
                                  return;
                                }
                                setSavingStatus(true);
                                try {
                                  await onStatusChange(line.id, nextSt, effComment, effRef);
                                  setDownloadMsg(
                                    `Updated ${line.nInvoice || `File #${i + 1}`} → "${nextSt}".`
                                  );
                                } catch (err) {
                                  setBulkError(
                                    err instanceof Error ? err.message : 'Status update failed.'
                                  );
                                } finally {
                                  setSavingStatus(false);
                                }
                              }}
                              className={`w-full px-1.5 py-0.5 text-[11px] font-bold border rounded ${
                                done
                                  ? 'bg-emerald-50 border-emerald-400 text-emerald-900'
                                  : 'bg-amber-50 border-amber-400 text-amber-900'
                              }`}
                            >
                              {workbook.statuses.map((s) => (
                                <option key={s.id} value={s.typeStatut}>
                                  {s.typeStatut}
                                </option>
                              ))}
                            </select>
                          ) : (
                            <span
                              className={`px-2 py-0.5 rounded text-[10px] font-bold ${
                                done
                                  ? 'bg-emerald-100 text-emerald-800'
                                  : 'bg-amber-100 text-amber-800'
                              }`}
                            >
                              {line.statut}
                            </span>
                          )}
                        </td>
                      </tr>
                    );
                  })}
                </tbody>
              </table>
            </div>
          </div>
        )}

        {visibleLines.length === 0 ? (
          <div className="p-8 text-center text-xs font-semibold text-slate-600 bg-white">
            No PDFs match the selected status filter ({pdfFilter}).
          </div>
        ) : stackAllPdfs && visibleLines.length > 1 ? (
          <div className="space-y-4 p-3 bg-slate-200">
            {visibleLines.map((line, idx) => {
              const lineDone = isResolvedStatus(line.statut);
              return (
                <div key={line.id} className="bg-white border border-slate-300 rounded-lg overflow-hidden shadow-sm">
                  <div className="px-3 py-1.5 bg-slate-900 text-white flex items-center justify-between gap-2 text-[11px] font-mono">
                    <span className="flex items-center gap-2 min-w-0">
                      <span>
                        PDF #{idx + 1} of {visibleLines.length} · Invoice: <strong>{line.nInvoice || '—'}</strong> · Amt: {line.amount.toFixed(2)}
                      </span>
                      <span
                        className={`px-1.5 py-0.5 rounded font-sans text-[10px] font-bold ${
                          lineDone ? 'bg-emerald-700 text-white' : 'bg-amber-600 text-white'
                        }`}
                      >
                        {line.statut}
                      </span>
                    </span>
                    <span className="truncate max-w-[40%] text-blue-200">{line.stdPdfName}</span>
                  </div>
                  <InlinePdfPane
                    title={line.stdPdfName}
                    directPath={line.directPath}
                    pdfId={line.pdfId}
                    heightClass="h-[460px]"
                  />
                </div>
              );
            })}
          </div>
        ) : (
          <InlinePdfPane
            title={activeLine.stdPdfName}
            directPath={activeLine.directPath}
            pdfId={activeLine.pdfId}
            heightClass="h-[420px]"
          />
        )}
      </div>
    </section>
  );
};
