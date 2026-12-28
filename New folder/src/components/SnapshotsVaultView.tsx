import React, { useMemo, useState } from 'react';
import {
  Archive,
  CheckCircle2,
  Database,
  Download,
  Edit3,
  FileText,
  FolderArchive,
  Play,
  Plus,
  Trash2,
} from 'lucide-react';
import type { DatasetSnapshot, WorkbookData } from '../types';
import { api } from '../utils/api';
import { formatDraftPdfFileName, formatQueryPdfFileName, formatRequestPdfFileName } from '../utils/pdfNaming';
import { ImportDataJournalControl } from './ImportDataJournalControl';

interface SnapshotsVaultViewProps {
  workbook: WorkbookData;
  onWorkbookReplaced: (nextWb: WorkbookData) => void;
  onSnapshotsUpdated: (savedSnapshots: DatasetSnapshot[], activeSnapshotId: string) => void;
  onPreviewPdf: (title: string, directPath: string, pdfId?: string) => void;
  externalSearch?: string;
}

export const SnapshotsVaultView: React.FC<SnapshotsVaultViewProps> = ({
  workbook,
  onWorkbookReplaced,
  onSnapshotsUpdated,
  onPreviewPdf,
  externalSearch,
}) => {
  const snapshots = workbook.savedSnapshots || [];
  const activeId = workbook.activeSnapshotId || snapshots[0]?.id || '';

  const [newName, setNewName] = useState('');
  const [dateTag, setDateTag] = useState(new Date().toISOString().slice(0, 10));
  const [saving, setSaving] = useState(false);
  const [activatingId, setActivatingId] = useState<string | null>(null);
  const [renamingId, setRenamingId] = useState<string | null>(null);
  const [renameValue, setRenameValue] = useState('');
  const [notice, setNotice] = useState('');
  const [err, setErr] = useState('');
  const [docFilter, setDocFilter] = useState('');

  const handleSaveSnapshot = async (e: React.FormEvent) => {
    e.preventDefault();
    setSaving(true);
    setNotice('');
    setErr('');
    try {
      const label = newName.trim() || `Backup ${dateTag} (${workbook.drafts.length}D/${workbook.queries.length}Q)`;
      const res = await api.request<{
        snapshot: DatasetSnapshot;
        savedSnapshots: DatasetSnapshot[];
        activeSnapshotId: string;
      }>('/api/snapshots', {
        method: 'POST',
        body: JSON.stringify({ name: label, dateTag }),
      });
      onSnapshotsUpdated(res.savedSnapshots, res.activeSnapshotId);
      setNewName('');
      setNotice(`Saved internal snapshot "${res.snapshot.name}" and set it as active working dataset.`);
    } catch (error) {
      setErr(error instanceof Error ? error.message : 'Failed to save dataset snapshot.');
    } finally {
      setSaving(false);
    }
  };

  const handleActivateSnapshot = async (snap: DatasetSnapshot) => {
    setActivatingId(snap.id);
    setNotice('');
    setErr('');
    try {
      const res = await api.request<{ workbook: WorkbookData }>(`/api/snapshots/${snap.id}/activate`, {
        method: 'POST',
      });
      onWorkbookReplaced(res.workbook);
      setNotice(
        `Activated dataset "${snap.name}" (${snap.dateTag}). All subsequent entries will build on this dataset.`
      );
    } catch (error) {
      setErr(error instanceof Error ? error.message : 'Failed to activate snapshot.');
    } finally {
      setActivatingId(null);
    }
  };

  const handleSaveRename = async (id: string) => {
    const trimmed = renameValue.trim();
    if (!trimmed) return;
    setNotice('');
    setErr('');
    try {
      const res = await api.request<{ savedSnapshots: DatasetSnapshot[] }>(`/api/snapshots/${id}`, {
        method: 'PATCH',
        body: JSON.stringify({ name: trimmed }),
      });
      onSnapshotsUpdated(res.savedSnapshots, activeId);
      setRenamingId(null);
      setNotice(`Renamed internal snapshot to "${trimmed}".`);
    } catch (error) {
      setErr(error instanceof Error ? error.message : 'Failed to rename snapshot.');
    }
  };

  const handleDeleteSnapshot = async (snap: DatasetSnapshot) => {
    setNotice('');
    setErr('');
    try {
      const res = await api.request<{ savedSnapshots: DatasetSnapshot[]; activeSnapshotId: string }>(
        `/api/snapshots/${snap.id}`,
        { method: 'DELETE' }
      );
      onSnapshotsUpdated(res.savedSnapshots, res.activeSnapshotId);
      setNotice(`Deleted snapshot "${snap.name}".`);
    } catch (error) {
      setErr(error instanceof Error ? error.message : 'Failed to delete snapshot.');
    }
  };

  const handleExportSnapshotJson = (snap: DatasetSnapshot) => {
    const blob = new Blob([JSON.stringify(snap, null, 2)], { type: 'application/json' });
    const url = URL.createObjectURL(blob);
    const a = document.createElement('a');
    a.href = url;
    a.download = `${snap.name.replace(/[^a-zA-Z0-9._-]+/g, '_')}_${snap.dateTag}.json`;
    document.body.appendChild(a);
    a.click();
    document.body.removeChild(a);
    URL.revokeObjectURL(url);
  };

  const standardizedDocuments = useMemo(() => {
    const q = (docFilter || externalSearch || '').trim().toLowerCase();
    const list: {
      id: string;
      kind: 'Draft' | 'Query' | 'Request';
      ref: string;
      company: string;
      supplier: string;
      stdName: string;
      directPath: string;
      pdfId?: string;
    }[] = [];

    for (const d of workbook.drafts) {
      const stdName =
        d.pdfFileName ||
        formatDraftPdfFileName({
          company: d.company,
          supplier: d.supplier,
          createdAt: d.createdAt,
          refAZ: d.refAZ,
          invoiceCreditNo: d.invoiceCreditNo,
        });
      list.push({
        id: d.id,
        kind: 'Draft',
        ref: d.refAZ,
        company: d.company,
        supplier: d.supplier,
        stdName,
        directPath: d.directLink,
        pdfId: d.pdfId,
      });
    }
    for (const r of workbook.queries) {
      const stdName =
        r.pdfFileName ||
        formatQueryPdfFileName({
          company: r.company,
          supplier: r.supplier,
          dateInvoice: r.dateInvoice,
          jobNumber: r.jobNumber,
          idQuery: r.idQuery,
          amount: r.amount,
        });
      list.push({
        id: r.id,
        kind: 'Query',
        ref: r.idQuery,
        company: r.company,
        supplier: r.supplier,
        stdName,
        directPath: r.browseLinkPdf,
        pdfId: r.pdfId,
      });
    }
    for (const req of workbook.requests || []) {
      const stdName =
        req.pdfFileName ||
        formatRequestPdfFileName({
          company: req.company,
          supplier: req.supplier,
          dateInvoice: req.dateInvoice,
          jobNumber: req.jobNumber,
          idRequest: req.idRequest,
          amount: req.amount,
        });
      list.push({
        id: req.id,
        kind: 'Request',
        ref: req.idRequest,
        company: req.company,
        supplier: req.supplier,
        stdName,
        directPath: req.browseLinkPdf,
        pdfId: req.pdfId,
      });
    }

    if (!q) return list;
    return list.filter((item) =>
      `${item.kind} ${item.ref} ${item.company} ${item.supplier} ${item.stdName}`.toLowerCase().includes(q)
    );
  }, [workbook.drafts, workbook.queries, workbook.requests, docFilter, externalSearch]);

  return (
    <div className="space-y-5">
      {/* Internal Dated Dataset Snapshot Creator */}
      <div className="bg-slate-900 text-white px-5 py-3.5 rounded-lg flex flex-wrap items-center justify-between gap-3">
        <div className="flex items-center gap-2.5">
          <FolderArchive className="w-4 h-4 text-blue-400 shrink-0" />
          <div>
            <h2 className="text-sm font-semibold">
              Documents &amp; Internal Dated Dataset Vault ({snapshots.length} Saved Datasets)
            </h2>
            <p className="text-[11px] text-slate-400">
              Save all live tables by date inside the workbook &amp; HTML file, rename backups, or activate any saved dataset to continue entering records from it
            </p>
          </div>
        </div>
        <div className="flex flex-wrap items-center gap-2 shrink-0">
          <button
            type="button"
            onClick={async () => {
              setErr('');
              try {
                const token = api.getToken();
                const res = await fetch(api.resolveUrl('/api/export/data-zip'), {
                  headers: token ? { Authorization: `Bearer ${token}` } : {},
                });
                if (!res.ok) {
                  const msg = await res.text();
                  setErr(msg || 'Admin access required to export all files and tables.');
                  return;
                }
                const blob = await res.blob();
                const url = URL.createObjectURL(blob);
                const a = document.createElement('a');
                a.href = url;
                a.download = `FinLedger_All_Files_And_Tables_${new Date().toISOString().slice(0, 10)}.zip`;
                document.body.appendChild(a);
                a.click();
                document.body.removeChild(a);
                URL.revokeObjectURL(url);
                setNotice('Exported all tables, PDFs, basket files, and merged dossiers into one ZIP.');
              } catch (e) {
                setErr(e instanceof Error ? e.message : 'ZIP export failed.');
              }
            }}
            className="px-3.5 py-2 bg-emerald-700 hover:bg-emerald-600 text-white text-xs font-semibold rounded-md inline-flex items-center gap-1.5 shrink-0"
          >
            <Download className="w-3.5 h-3.5" />
            Export All Files &amp; Tables (ZIP)
          </button>
          <ImportDataJournalControl
            compact
            onWorkbookReplaced={onWorkbookReplaced}
            onNotice={setNotice}
            onError={setErr}
          />
        </div>
      </div>

      {notice && (
        <div className="p-3 bg-emerald-50 border border-emerald-200 rounded-lg text-xs text-emerald-900 flex items-center gap-2">
          <CheckCircle2 className="w-4 h-4 shrink-0" />
          <span>{notice}</span>
        </div>
      )}
      {err && (
        <div className="p-3 bg-red-50 border border-red-200 rounded-lg text-xs text-red-700">{err}</div>
      )}

      <div className="grid grid-cols-1 lg:grid-cols-12 gap-5">
        {/* Left: Save & Switch Internal Dataset Snapshots */}
        <div className="lg:col-span-6 space-y-4">
          <form onSubmit={handleSaveSnapshot} className="bg-white border border-slate-200 rounded-lg p-4 space-y-3">
            <div className="flex items-center gap-2 pb-2 border-b border-slate-200 text-xs font-bold text-slate-900">
              <Archive className="w-4 h-4 text-blue-800" />
              Save Current Tables to Internal Vault (Persisted in Server &amp; HTML)
            </div>
            <div className="grid grid-cols-1 sm:grid-cols-3 gap-2.5 text-xs">
              <div className="sm:col-span-2">
                <label className="block font-semibold text-slate-700 mb-1">Snapshot Label</label>
                <input
                  type="text"
                  value={newName}
                  onChange={(e) => setNewName(e.target.value)}
                  placeholder="e.g., Month-End Cutoff Close Batch"
                  className="w-full px-2.5 py-1.5 border border-slate-300 rounded-md"
                />
              </div>
              <div>
                <label className="block font-semibold text-slate-700 mb-1">Backup Date</label>
                <input
                  type="date"
                  value={dateTag}
                  onChange={(e) => setDateTag(e.target.value)}
                  className="w-full px-2.5 py-1.5 font-mono border border-slate-300 rounded-md"
                />
              </div>
            </div>
            <div className="flex items-center justify-between gap-2 pt-1">
              <span className="text-[11px] font-mono text-slate-600">
                Active Live Tables: {workbook.drafts.length} Drafts · {workbook.queries.length} Queries ·{' '}
                {(workbook.requests || []).length} Requests
              </span>
              <button
                type="submit"
                disabled={saving}
                className="px-3.5 py-1.5 bg-blue-800 hover:bg-blue-900 text-white text-xs font-semibold rounded-md inline-flex items-center gap-1.5 whitespace-nowrap"
              >
                <Plus className="w-3.5 h-3.5" />
                {saving ? 'Saving...' : 'Save Internal Snapshot'}
              </button>
            </div>
          </form>

          {/* Snapshot List */}
          <div className="bg-white border border-slate-200 rounded-lg overflow-hidden">
            <div className="px-4 py-2.5 bg-slate-100 border-b border-slate-200 text-xs font-bold text-slate-900 flex items-center justify-between">
              <span>Saved Datasets · Select Dataset Actuel</span>
              <span className="font-mono text-[11px] text-slate-600">{snapshots.length} entries</span>
            </div>
            <div className="divide-y divide-slate-200 max-h-[420px] overflow-y-auto">
              {snapshots.map((snap) => {
                const isActive = snap.id === activeId;
                const isRenaming = renamingId === snap.id;
                return (
                  <div
                    key={snap.id}
                    className={`p-3.5 space-y-2 ${isActive ? 'bg-blue-50/70' : 'hover:bg-slate-50'}`}
                  >
                    <div className="flex items-start justify-between gap-2">
                      <div className="min-w-0 flex-1">
                        {isRenaming ? (
                          <div className="flex items-center gap-1.5">
                            <input
                              type="text"
                              value={renameValue}
                              onChange={(e) => setRenameValue(e.target.value)}
                              className="flex-1 px-2 py-1 text-xs border border-blue-700 rounded bg-white"
                            />
                            <button
                              type="button"
                              onClick={() => void handleSaveRename(snap.id)}
                              className="px-2.5 py-1 bg-blue-800 text-white text-[11px] font-semibold rounded"
                            >
                              Save
                            </button>
                            <button
                              type="button"
                              onClick={() => setRenamingId(null)}
                              className="px-2 py-1 bg-slate-200 text-slate-700 text-[11px] font-semibold rounded"
                            >
                              Cancel
                            </button>
                          </div>
                        ) : (
                          <div className="flex items-center gap-2 flex-wrap">
                            <span className="font-bold text-xs text-slate-950">{snap.name}</span>
                            {isActive && (
                              <span className="px-2 py-0.5 bg-blue-800 text-white text-[10px] font-bold rounded">
                                DATA ACTUEL
                              </span>
                            )}
                          </div>
                        )}
                        <div className="text-[11px] font-mono text-slate-500 mt-0.5">
                          Date: {snap.dateTag} · Saved: {snap.savedAt} · {snap.summary}
                        </div>
                      </div>
                    </div>

                    <div className="flex flex-wrap items-center gap-1.5">
                      <button
                        type="button"
                        disabled={activatingId === snap.id}
                        onClick={() => void handleActivateSnapshot(snap)}
                        className={`px-2.5 py-1 text-[11px] font-semibold rounded inline-flex items-center gap-1 ${
                          isActive
                            ? 'bg-emerald-800 text-white'
                            : 'bg-slate-900 hover:bg-blue-900 text-white'
                        }`}
                      >
                        <Play className="w-3 h-3" />
                        {activatingId === snap.id
                          ? 'Loading...'
                          : isActive
                            ? 'Reload Active Dataset'
                            : 'Use Dataset (Set Active)'}
                      </button>
                      <button
                        type="button"
                        onClick={() => {
                          setRenamingId(snap.id);
                          setRenameValue(snap.name);
                        }}
                        className="px-2 py-1 bg-white hover:bg-slate-100 text-slate-700 border border-slate-300 text-[11px] font-semibold rounded inline-flex items-center gap-1"
                      >
                        <Edit3 className="w-3 h-3" />
                        Rename
                      </button>
                      <button
                        type="button"
                        onClick={() => handleExportSnapshotJson(snap)}
                        className="px-2 py-1 bg-white hover:bg-slate-100 text-slate-700 border border-slate-300 text-[11px] font-semibold rounded inline-flex items-center gap-1"
                      >
                        <Download className="w-3 h-3" />
                        JSON
                      </button>
                      {snapshots.length > 1 && (
                        <button
                          type="button"
                          onClick={() => void handleDeleteSnapshot(snap)}
                          className="px-2 py-1 bg-red-50 hover:bg-red-700 hover:text-white text-red-700 border border-red-200 text-[11px] font-semibold rounded inline-flex items-center gap-1"
                        >
                          <Trash2 className="w-3 h-3" />
                        </button>
                      )}
                    </div>
                  </div>
                );
              })}
            </div>
          </div>
        </div>

        {/* Right: Standardized PDF Repository */}
        <div className="lg:col-span-6 bg-white border border-slate-200 rounded-lg overflow-hidden flex flex-col">
          <div className="px-4 py-2.5 bg-slate-100 border-b border-slate-200 flex flex-wrap items-center justify-between gap-2">
            <div className="flex items-center gap-2 text-xs font-bold text-slate-900">
              <Database className="w-4 h-4 text-blue-800" />
              Standardized PDF Documents Archive ({standardizedDocuments.length})
            </div>
            <input
              type="text"
              value={docFilter}
              onChange={(e) => setDocFilter(e.target.value)}
              placeholder="Filter PDF filename, ref, supplier..."
              className="px-2.5 py-1 text-xs border border-slate-300 rounded bg-white w-56"
            />
          </div>
          <div className="max-h-[540px] overflow-y-auto divide-y divide-slate-100">
            {standardizedDocuments.map((doc) => (
              <div
                key={`${doc.kind}-${doc.id}`}
                className="px-3.5 py-2.5 hover:bg-slate-50 flex items-center justify-between gap-3 text-xs"
              >
                <div className="min-w-0">
                  <div className="flex items-center gap-2">
                    <span className="font-mono font-bold text-blue-900">{doc.kind}</span>
                    <span className="text-slate-400">·</span>
                    <span className="font-mono font-semibold text-slate-800">{doc.ref}</span>
                    <span className="text-slate-400">·</span>
                    <span className="text-slate-600">{doc.company}</span>
                  </div>
                  <div className="font-semibold text-slate-900 truncate">{doc.supplier}</div>
                  <div className="text-[11px] font-mono text-slate-500 truncate">{doc.stdName}</div>
                </div>
                <button
                  type="button"
                  onClick={() => onPreviewPdf(doc.stdName, doc.directPath, doc.pdfId)}
                  className="px-2.5 py-1 bg-blue-800 hover:bg-blue-900 text-white text-[11px] font-semibold rounded inline-flex items-center gap-1 shrink-0"
                >
                  <FileText className="w-3 h-3" />
                  View PDF
                </button>
              </div>
            ))}
          </div>
        </div>
      </div>
    </div>
  );
};
