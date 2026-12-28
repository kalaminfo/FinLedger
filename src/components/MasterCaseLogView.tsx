import React, { useMemo, useState } from 'react';
import {
  ArrowLeft,
  Download,
  ExternalLink,
  Mail,
  RotateCcw,
  Search,
  X,
} from 'lucide-react';
import type { StatusHistoryEntry, WorkbookData } from '../types';

interface MasterCaseLogViewProps {
  workbook: WorkbookData;
  onReturnToDashboard: () => void;
  onPreviewPdf?: (title: string, directPath: string, pdfId?: string) => void;
}

interface UnifiedCaseRow {
  rowKey: string;
  id: string;
  kind: 'Query' | 'Request' | 'Draft';
  caseNo: number;
  lineCount: number;
  refAZ: string;
  company: string;
  supplier: string;
  nInvoice: string;
  dateInvoice: string;
  amount: number;
  differenceAmount: number;
  concern: string;
  typeLabel: string;
  responsable: string;
  followUpTarget: string;
  status: string;
  createdAt: string;
  ageDays: number;
  fileName: string;
  fileLink: string;
  pdfId?: string;
  comment: string;
  historyLog: string;
}

function escapeXml(value: unknown): string {
  return String(value ?? '')
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;')
    .replace(/'/g, '&apos;');
}

function splitEmails(raw: string | undefined | null): string[] {
  if (!raw) return [];
  return String(raw)
    .split(/[;,\s]+/)
    .map((s) => s.trim())
    .filter((s) => s.includes('@') && s.includes('.'));
}

function formatHistoryLine(entries: StatusHistoryEntry[] | undefined, createdAt: string, createdBy?: string): string {
  const parts: string[] = [];
  if (createdAt) {
    parts.push(`${createdAt.slice(0, 16).replace('T', ' ')} Created${createdBy ? ` (${createdBy})` : ''}`);
  }
  if (Array.isArray(entries)) {
    for (const h of entries) {
      const when = (h.changedAt || '').slice(0, 16).replace('T', ' ');
      const trans = h.fromStatus ? `${h.fromStatus} -> ${h.toStatus}` : h.toStatus;
      const who = h.changedBy ? ` by ${h.changedBy}` : '';
      const note = h.note ? ` [${h.note}]` : '';
      parts.push(`${when} ${trans}${who}${note}`);
    }
  }
  return parts.join(' | ');
}

function daysSince(dateStr: string): number {
  const ts = Date.parse(dateStr);
  if (Number.isNaN(ts)) return 0;
  return Math.max(0, Math.floor((Date.now() - ts) / 86400000));
}

function buildFollowUpEmails(
  workbook: WorkbookData,
  company: string,
  supplierName: string,
  target: string
): Array<{ email: string; role: 'Supplier' | 'Colleague'; label: string }> {
  const seen = new Set<string>();
  const supplierEmails: Array<{ email: string; role: 'Supplier'; label: string }> = [];
  const colleagueEmails: Array<{ email: string; role: 'Colleague'; label: string }> = [];

  const targetLower = String(target || 'Both').toLowerCase();
  const includeSupplier = targetLower.includes('supplier') || targetLower.includes('both') || !targetLower;
  const includeColleague = targetLower.includes('colleague') || targetLower.includes('internal') || targetLower.includes('both') || !targetLower;

  if (includeSupplier) {
    const matchedSup = (workbook.suppliers || []).filter(
      (s) =>
        (s.supplierName || '').trim().toLowerCase() === supplierName.trim().toLowerCase() &&
        (!company || !s.company || s.company.trim().toLowerCase() === company.trim().toLowerCase())
    );
    const pool =
      matchedSup.length > 0
        ? matchedSup
        : (workbook.suppliers || []).filter(
            (s) => (s.supplierName || '').trim().toLowerCase() === supplierName.trim().toLowerCase()
          );
    for (const s of pool) {
      for (const em of splitEmails(s.email)) {
        const key = em.toLowerCase();
        if (!seen.has(key)) {
          seen.add(key);
          supplierEmails.push({ email: em, role: 'Supplier', label: s.supplierName });
        }
      }
    }
  }

  if (includeColleague) {
    for (const r of workbook.responsible || []) {
      for (const em of splitEmails(r.email)) {
        const key = em.toLowerCase();
        if (!seen.has(key)) {
          seen.add(key);
          colleagueEmails.push({ email: em, role: 'Colleague', label: r.responsible });
        }
      }
    }
  }

  return [...supplierEmails, ...colleagueEmails];
}

export const MasterCaseLogView: React.FC<MasterCaseLogViewProps> = ({
  workbook,
  onReturnToDashboard,
  onPreviewPdf,
}) => {
  const [search, setSearch] = useState('');
  const [kindFilter, setKindFilter] = useState<'All' | 'Query' | 'Request' | 'Draft'>('All');
  const [companyFilter, setCompanyFilter] = useState('All');
  const [supplierFilter, setSupplierFilter] = useState('All');
  const [statusFilter, setStatusFilter] = useState('All');
  const [contactRow, setContactRow] = useState<UnifiedCaseRow | null>(null);
  const [contactTarget, setContactTarget] = useState<'Supplier' | 'Internal Colleague' | 'Both'>('Both');
  const [selectedEmails, setSelectedEmails] = useState<string[]>([]);
  const [selectedFiles, setSelectedFiles] = useState<string[]>([]);

  const allRows = useMemo<UnifiedCaseRow[]>(() => {
    const out: UnifiedCaseRow[] = [];

    // Group Queries by idQuery + caseIndex/nInvoice/pdfFileName
    const qGroups = new Map<string, typeof workbook.queries>();
    for (const q of workbook.queries || []) {
      const caseKey = `${q.idQuery}::${q.caseIndex ?? q.nInvoice ?? q.pdfFileName ?? q.id}`;
      const list = qGroups.get(caseKey) || [];
      list.push(q);
      qGroups.set(caseKey, list);
    }
    qGroups.forEach((lines, key) => {
      const first = lines[0];
      const historyAll: StatusHistoryEntry[] = [];
      for (const l of lines) {
        if (Array.isArray(l.statusHistory)) historyAll.push(...l.statusHistory);
      }
      historyAll.sort((a, b) => (a.changedAt || '').localeCompare(b.changedAt || ''));
      const totalDiff = lines.reduce((sum, l) => sum + (Number(l.differenceAmount) || 0), 0);
      out.push({
        rowKey: `q-${key}`,
        id: first.idQuery,
        kind: 'Query',
        caseNo: first.caseIndex || 1,
        lineCount: lines.length,
        refAZ: first.refAZ || '',
        company: first.company || '',
        supplier: first.supplier || '',
        nInvoice: first.nInvoice || '',
        dateInvoice: first.dateInvoice || '',
        amount: Number(first.amount) || 0,
        differenceAmount: totalDiff,
        concern: first.concern || '',
        typeLabel: first.typeQuery || '',
        responsable: first.responsable || '',
        followUpTarget: first.followUpTarget || 'Both',
        status: first.statut || '',
        createdAt: first.dateHourQuery || '',
        ageDays: daysSince(first.dateHourQuery || ''),
        fileName: first.pdfFileName || (first.browseLinkPdf ? first.browseLinkPdf.split(/[\\/]/).pop() || first.browseLinkPdf : ''),
        fileLink: first.browseLinkPdf || '',
        pdfId: first.pdfId,
        comment: lines.map((l) => l.comment).filter(Boolean).join(' / '),
        historyLog: formatHistoryLine(historyAll, first.dateHourQuery || '', first.createdBy),
      });
    });

    // Group Requests by idRequest + caseIndex/nInvoice/pdfFileName
    const rGroups = new Map<string, typeof workbook.requests>();
    for (const r of workbook.requests || []) {
      const caseKey = `${r.idRequest}::${r.caseIndex ?? r.nInvoice ?? r.pdfFileName ?? r.id}`;
      const list = rGroups.get(caseKey) || [];
      list.push(r);
      rGroups.set(caseKey, list);
    }
    rGroups.forEach((lines, key) => {
      const first = lines[0];
      const historyAll: StatusHistoryEntry[] = [];
      for (const l of lines) {
        if (Array.isArray(l.statusHistory)) historyAll.push(...l.statusHistory);
      }
      historyAll.sort((a, b) => (a.changedAt || '').localeCompare(b.changedAt || ''));
      const totalDiff = lines.reduce((sum, l) => sum + (Number(l.differenceAmount) || 0), 0);
      out.push({
        rowKey: `r-${key}`,
        id: first.idRequest,
        kind: 'Request',
        caseNo: first.caseIndex || 1,
        lineCount: lines.length,
        refAZ: first.refAZ || '',
        company: first.company || '',
        supplier: first.supplier || '',
        nInvoice: first.nInvoice || '',
        dateInvoice: first.dateInvoice || '',
        amount: Number(first.amount) || 0,
        differenceAmount: totalDiff,
        concern: first.concern || '',
        typeLabel: first.typeRequest || '',
        responsable: first.responsable || '',
        followUpTarget: first.followUpTarget || 'Both',
        status: first.statut || '',
        createdAt: first.dateHourRequest || '',
        ageDays: daysSince(first.dateHourRequest || ''),
        fileName: first.pdfFileName || (first.browseLinkPdf ? first.browseLinkPdf.split(/[\\/]/).pop() || first.browseLinkPdf : ''),
        fileLink: first.browseLinkPdf || '',
        pdfId: first.pdfId,
        comment: lines.map((l) => l.comment).filter(Boolean).join(' / '),
        historyLog: formatHistoryLine(historyAll, first.dateHourRequest || '', first.createdBy),
      });
    });

    // Drafts (1 row per draft)
    for (const d of workbook.drafts || []) {
      out.push({
        rowKey: `d-${d.id}`,
        id: d.id,
        kind: 'Draft',
        caseNo: 1,
        lineCount: 1,
        refAZ: d.refAZ || '',
        company: d.company || '',
        supplier: d.supplier || '',
        nInvoice: d.invoiceCreditNo || '',
        dateInvoice: '',
        amount: Number(d.amount) || 0,
        differenceAmount: 0,
        concern: '',
        typeLabel: 'Draft',
        responsable: d.createdBy || '',
        followUpTarget: 'Internal Colleague',
        status: d.statut || 'Draft',
        createdAt: d.createdAt || '',
        ageDays: daysSince(d.createdAt || ''),
        fileName: d.pdfFileName || (d.directLink ? d.directLink.split(/[\\/]/).pop() || d.directLink : ''),
        fileLink: d.directLink || '',
        pdfId: d.pdfId,
        comment: d.comment || '',
        historyLog: formatHistoryLine(d.statusHistory, d.createdAt || '', d.createdBy),
      });
    }

    return out.sort((a, b) => (b.createdAt || '').localeCompare(a.createdAt || ''));
  }, [workbook.queries, workbook.requests, workbook.drafts]);

  const companies = useMemo(
    () => Array.from(new Set(allRows.map((r) => r.company).filter(Boolean))).sort(),
    [allRows]
  );

  const suppliers = useMemo(
    () =>
      Array.from(
        new Set(
          allRows
            .filter((r) => companyFilter === 'All' || r.company === companyFilter)
            .map((r) => r.supplier)
            .filter(Boolean)
        )
      ).sort(),
    [allRows, companyFilter]
  );

  const statuses = useMemo(
    () => Array.from(new Set(allRows.map((r) => r.status).filter(Boolean))).sort(),
    [allRows]
  );

  const filtered = useMemo(() => {
    const q = search.trim().toLowerCase();
    return allRows.filter((r) => {
      if (kindFilter !== 'All' && r.kind !== kindFilter) return false;
      if (companyFilter !== 'All' && r.company !== companyFilter) return false;
      if (supplierFilter !== 'All' && r.supplier !== supplierFilter) return false;
      if (statusFilter !== 'All' && r.status !== statusFilter) return false;
      if (!q) return true;
      return `${r.id} ${r.refAZ} ${r.company} ${r.supplier} ${r.nInvoice} ${r.concern} ${r.typeLabel} ${r.responsable} ${r.status} ${r.fileName} ${r.comment} ${r.historyLog}`
        .toLowerCase()
        .includes(q);
    });
  }, [allRows, kindFilter, companyFilter, supplierFilter, statusFilter, search]);

  const exportExcelWithLinks = () => {
    const headers = [
      'ID',
      'Kind',
      'Case #',
      'Lines',
      'RefAZ',
      'Company',
      'Supplier',
      'N° Invoice',
      'Date Invoice',
      'Amount',
      'Difference',
      'Concern',
      'Type',
      'Responsable',
      'Follow-Up Target',
      'Status',
      'Age (Days)',
      'File / Link',
      'Comment',
      'Full Case History Log',
    ];
    const headerRow = `<Row>${headers
      .map((h) => `<Cell ss:StyleID="hdr"><Data ss:Type="String">${escapeXml(h)}</Data></Cell>`)
      .join('')}</Row>`;
    const bodyRows = filtered
      .map((r) => {
        const href = r.fileLink && /^https?:\/\//i.test(r.fileLink) ? r.fileLink : '';
        const fileCell = href
          ? `<Cell ss:StyleID="lnk" ss:HRef="${escapeXml(href)}"><Data ss:Type="String">${escapeXml(r.fileName || href)}</Data></Cell>`
          : `<Cell><Data ss:Type="String">${escapeXml(r.fileName || r.fileLink)}</Data></Cell>`;
        return `<Row>
          <Cell><Data ss:Type="String">${escapeXml(r.id)}</Data></Cell>
          <Cell><Data ss:Type="String">${escapeXml(r.kind)}</Data></Cell>
          <Cell><Data ss:Type="Number">${r.caseNo}</Data></Cell>
          <Cell><Data ss:Type="Number">${r.lineCount}</Data></Cell>
          <Cell><Data ss:Type="String">${escapeXml(r.refAZ)}</Data></Cell>
          <Cell><Data ss:Type="String">${escapeXml(r.company)}</Data></Cell>
          <Cell><Data ss:Type="String">${escapeXml(r.supplier)}</Data></Cell>
          <Cell><Data ss:Type="String">${escapeXml(r.nInvoice)}</Data></Cell>
          <Cell><Data ss:Type="String">${escapeXml(r.dateInvoice)}</Data></Cell>
          <Cell><Data ss:Type="Number">${r.amount.toFixed(2)}</Data></Cell>
          <Cell><Data ss:Type="Number">${r.differenceAmount.toFixed(2)}</Data></Cell>
          <Cell><Data ss:Type="String">${escapeXml(r.concern)}</Data></Cell>
          <Cell><Data ss:Type="String">${escapeXml(r.typeLabel)}</Data></Cell>
          <Cell><Data ss:Type="String">${escapeXml(r.responsable)}</Data></Cell>
          <Cell><Data ss:Type="String">${escapeXml(r.followUpTarget)}</Data></Cell>
          <Cell><Data ss:Type="String">${escapeXml(r.status)}</Data></Cell>
          <Cell><Data ss:Type="Number">${r.ageDays}</Data></Cell>
          ${fileCell}
          <Cell><Data ss:Type="String">${escapeXml(r.comment)}</Data></Cell>
          <Cell><Data ss:Type="String">${escapeXml(r.historyLog)}</Data></Cell>
        </Row>`;
      })
      .join('\n');

    const xml = `<?xml version="1.0"?>
<?mso-application progid="Excel.Sheet"?>
<Workbook xmlns="urn:schemas-microsoft-com:office:spreadsheet"
  xmlns:ss="urn:schemas-microsoft-com:office:spreadsheet">
  <Styles>
    <Style ss:ID="hdr"><Font ss:Bold="1" ss:Color="#FFFFFF"/><Interior ss:Color="#0F172A" ss:Pattern="Solid"/></Style>
    <Style ss:ID="lnk"><Font ss:Color="#1D4ED8" ss:Underline="Single"/></Style>
  </Styles>
  <Worksheet ss:Name="MasterCaseLog">
    <Table>
      ${headerRow}
      ${bodyRows}
    </Table>
  </Worksheet>
</Workbook>`;

    const blob = new Blob([xml], { type: 'application/vnd.ms-excel;charset=utf-8' });
    const url = URL.createObjectURL(blob);
    const a = document.createElement('a');
    a.href = url;
    a.download = `Master_Case_Log_${new Date().toISOString().slice(0, 10)}.xls`;
    a.click();
    URL.revokeObjectURL(url);
  };

  const openContact = (row: UnifiedCaseRow) => {
    const tgt: 'Supplier' | 'Internal Colleague' | 'Both' = row.followUpTarget
      .toLowerCase()
      .includes('supplier')
      ? 'Supplier'
      : row.followUpTarget.toLowerCase().includes('colleague') ||
          row.followUpTarget.toLowerCase().includes('internal')
        ? 'Internal Colleague'
        : 'Both';
    setContactRow(row);
    setContactTarget(tgt);
    const opts = buildFollowUpEmails(workbook, row.company, row.supplier, tgt);
    setSelectedEmails(opts.map((o) => o.email));
    const ticketFiles = allRows
      .filter((r) => r.id === row.id && r.fileName)
      .map((r) => r.fileName);
    setSelectedFiles(Array.from(new Set(ticketFiles)));
  };

  const contactEmailOptions = useMemo(() => {
    if (!contactRow) return [];
    return buildFollowUpEmails(workbook, contactRow.company, contactRow.supplier, contactTarget);
  }, [workbook, contactRow, contactTarget]);

  const contactTicketFiles = useMemo(() => {
    if (!contactRow) return [];
    return Array.from(
      new Set(allRows.filter((r) => r.id === contactRow.id && r.fileName).map((r) => r.fileName))
    );
  }, [allRows, contactRow]);

  const handleReset = () => {
    setSearch('');
    setKindFilter('All');
    setCompanyFilter('All');
    setSupplierFilter('All');
    setStatusFilter('All');
  };

  const launchOutlookMailto = () => {
    if (!contactRow) return;
    const subject = `[${contactRow.id}] ${contactRow.typeLabel || contactRow.kind} — ${contactRow.supplier}`;
    const body = [
      `Hello,`,
      ``,
      `Please review the following case:`,
      `- Ticket ID: ${contactRow.id}`,
      `- Type / Concern: ${contactRow.typeLabel}${contactRow.concern ? ` / ${contactRow.concern}` : ''}`,
      `- Company: ${contactRow.company}`,
      `- Supplier: ${contactRow.supplier}`,
      `- Invoice N°: ${contactRow.nInvoice}`,
      `- RefAZ: ${contactRow.refAZ || '-'}`,
      `- Status: ${contactRow.status}`,
      selectedFiles.length > 0 ? `- Files: ${selectedFiles.join(', ')}` : '',
      ``,
      `Comment: ${contactRow.comment || '-'}`,
      ``,
      `Best regards`,
    ]
      .filter(Boolean)
      .join('\r\n');
    window.location.href = `mailto:${encodeURIComponent(selectedEmails.join(';'))}?subject=${encodeURIComponent(subject)}&body=${encodeURIComponent(body)}`;
  };

  return (
    <div className="space-y-4">
      <div className="flex flex-wrap items-center justify-between gap-3 rounded-xl border border-slate-200 bg-white p-4 shadow-sm">
        <div>
          <div className="flex items-center gap-2">
            <button
              type="button"
              onClick={onReturnToDashboard}
              className="inline-flex items-center gap-1.5 rounded-lg border border-slate-300 bg-white px-2.5 py-1.5 text-xs font-semibold text-slate-700 hover:bg-slate-50"
            >
              <ArrowLeft className="h-3.5 w-3.5" />
              Return to Menu
            </button>
            <h2 className="text-base font-bold text-slate-900">
              Master Case Log (All Cases · 1 Line per File)
            </h2>
          </div>
          <p className="mt-1 text-xs text-slate-500">
            Unified log across Queries, Requests, and Drafts showing ID, RefAZ, status, aging, file hyperlink, and full history timeline.
          </p>
        </div>
        <button
          type="button"
          onClick={exportExcelWithLinks}
          className="inline-flex items-center gap-1.5 rounded-lg bg-emerald-600 px-3 py-2 text-xs font-semibold text-white hover:bg-emerald-700"
        >
          <Download className="h-3.5 w-3.5" />
          Export Excel (with File Links)
        </button>
      </div>

      <div className="grid grid-cols-1 gap-2 rounded-xl border border-slate-200 bg-white p-3 shadow-sm sm:grid-cols-6">
        <div className="relative sm:col-span-2">
          <Search className="pointer-events-none absolute left-2.5 top-2.5 h-3.5 w-3.5 text-slate-400" />
          <input
            type="text"
            value={search}
            onChange={(e) => setSearch(e.target.value)}
            placeholder="Search ID, RefAZ, invoice, concern, history..."
            className="w-full rounded-lg border border-slate-300 py-1.5 pl-8 pr-2 text-xs text-slate-800 focus:border-blue-500 focus:outline-none"
          />
        </div>
        <select
          value={kindFilter}
          onChange={(e) => setKindFilter(e.target.value as 'All' | 'Query' | 'Request' | 'Draft')}
          className="rounded-lg border border-slate-300 px-2 py-1.5 text-xs text-slate-800"
        >
          <option value="All">All Kinds</option>
          <option value="Query">Query</option>
          <option value="Request">Request</option>
          <option value="Draft">Draft</option>
        </select>
        <select
          value={companyFilter}
          onChange={(e) => {
            setCompanyFilter(e.target.value);
            setSupplierFilter('All');
          }}
          className="rounded-lg border border-slate-300 px-2 py-1.5 text-xs text-slate-800"
        >
          <option value="All">All Companies</option>
          {companies.map((c) => (
            <option key={c} value={c}>
              {c}
            </option>
          ))}
        </select>
        <select
          value={supplierFilter}
          onChange={(e) => setSupplierFilter(e.target.value)}
          className="rounded-lg border border-slate-300 px-2 py-1.5 text-xs text-slate-800"
        >
          <option value="All">All Suppliers</option>
          {suppliers.map((s) => (
            <option key={s} value={s}>
              {s}
            </option>
          ))}
        </select>
        <div className="flex gap-1.5">
          <select
            value={statusFilter}
            onChange={(e) => setStatusFilter(e.target.value)}
            className="min-w-0 flex-1 rounded-lg border border-slate-300 px-2 py-1.5 text-xs text-slate-800"
          >
            <option value="All">All Statuses</option>
            {statuses.map((st) => (
              <option key={st} value={st}>
                {st}
              </option>
            ))}
          </select>
          <button
            type="button"
            onClick={handleReset}
            title="Reset Filters"
            className="inline-flex items-center justify-center rounded-lg border border-slate-300 px-2 text-slate-600 hover:bg-slate-50"
          >
            <RotateCcw className="h-3.5 w-3.5" />
          </button>
        </div>
      </div>

      <div className="overflow-hidden rounded-xl border border-slate-200 bg-white shadow-sm">
        <div className="flex items-center justify-between border-b border-slate-200 bg-slate-50 px-4 py-2 text-xs font-medium text-slate-600">
          <span>Showing {filtered.length} of {allRows.length} case rows</span>
        </div>
        <div className="overflow-x-auto">
          <table className="min-w-full divide-y divide-slate-200 text-left text-xs">
            <thead className="bg-slate-900 text-[11px] font-semibold uppercase tracking-wide text-white">
              <tr>
                <th className="px-3 py-2">ID</th>
                <th className="px-2 py-2">Kind</th>
                <th className="px-2 py-2">Case</th>
                <th className="px-2 py-2">RefAZ</th>
                <th className="px-2 py-2">Company</th>
                <th className="px-2 py-2">Supplier</th>
                <th className="px-2 py-2">N° Inv</th>
                <th className="px-2 py-2 text-right">Amount</th>
                <th className="px-2 py-2 text-right">Diff</th>
                <th className="px-2 py-2">Concern / Type</th>
                <th className="px-2 py-2">Responsable</th>
                <th className="px-2 py-2">Status</th>
                <th className="px-2 py-2 text-right">Age</th>
                <th className="px-2 py-2">File</th>
                <th className="px-2 py-2">Case History Log</th>
                <th className="px-2 py-2">Contact</th>
              </tr>
            </thead>
            <tbody className="divide-y divide-slate-100 bg-white">
              {filtered.length === 0 ? (
                <tr>
                  <td colSpan={16} className="px-4 py-8 text-center text-slate-400">
                    No matching case records found.
                  </td>
                </tr>
              ) : (
                filtered.map((row) => (
                  <tr key={row.rowKey} className="hover:bg-slate-50">
                    <td className="whitespace-nowrap px-3 py-2 font-mono font-semibold text-slate-900">
                      {row.id}
                    </td>
                    <td className="whitespace-nowrap px-2 py-2">
                      <span
                        className={`rounded px-1.5 py-0.5 text-[10px] font-semibold ${
                          row.kind === 'Query'
                            ? 'bg-blue-100 text-blue-700'
                            : row.kind === 'Request'
                              ? 'bg-amber-100 text-amber-800'
                              : 'bg-slate-100 text-slate-700'
                        }`}
                      >
                        {row.kind}
                      </span>
                    </td>
                    <td className="whitespace-nowrap px-2 py-2 font-mono text-slate-600">
                      #{row.caseNo} ({row.lineCount}L)
                    </td>
                    <td className="whitespace-nowrap px-2 py-2 font-mono text-slate-700">
                      {row.refAZ || '—'}
                    </td>
                    <td className="whitespace-nowrap px-2 py-2 text-slate-700">{row.company || '—'}</td>
                    <td className="max-w-[160px] truncate px-2 py-2 text-slate-800" title={row.supplier}>
                      {row.supplier || '—'}
                    </td>
                    <td className="whitespace-nowrap px-2 py-2 font-mono text-slate-800">
                      {row.nInvoice || '—'}
                    </td>
                    <td className="whitespace-nowrap px-2 py-2 text-right font-mono text-slate-800">
                      {row.amount.toFixed(2)}
                    </td>
                    <td className="whitespace-nowrap px-2 py-2 text-right font-mono text-rose-600">
                      {row.differenceAmount ? row.differenceAmount.toFixed(2) : '0.00'}
                    </td>
                    <td className="max-w-[200px] truncate px-2 py-2 text-slate-700" title={`${row.typeLabel}${row.concern ? ` — ${row.concern}` : ''}`}>
                      {row.concern || row.typeLabel || '—'}
                    </td>
                    <td className="max-w-[140px] truncate px-2 py-2 text-slate-700" title={row.responsable}>
                      {row.responsable || '—'}
                    </td>
                    <td className="whitespace-nowrap px-2 py-2">
                      <span className="rounded bg-slate-100 px-1.5 py-0.5 text-[10px] font-semibold text-slate-700">
                        {row.status || '—'}
                      </span>
                    </td>
                    <td className="whitespace-nowrap px-2 py-2 text-right font-mono text-slate-600">
                      {row.ageDays}d
                    </td>
                    <td className="max-w-[140px] truncate px-2 py-2">
                      {row.fileLink ? (
                        <button
                          type="button"
                          onClick={() => onPreviewPdf?.(row.fileName || row.id, row.fileLink, row.pdfId)}
                          className="inline-flex items-center gap-1 text-blue-600 hover:underline"
                          title={row.fileLink}
                        >
                          <ExternalLink className="h-3 w-3 shrink-0" />
                          <span className="truncate">{row.fileName || 'View File'}</span>
                        </button>
                      ) : (
                        <span className="text-slate-400">—</span>
                      )}
                    </td>
                    <td className="max-w-[280px] truncate px-2 py-2 text-[11px] text-slate-600" title={row.historyLog}>
                      {row.historyLog || '—'}
                    </td>
                    <td className="whitespace-nowrap px-2 py-2">
                      <button
                        type="button"
                        onClick={() => openContact(row)}
                        className="inline-flex items-center gap-1 rounded border border-blue-200 bg-blue-50 px-2 py-1 text-[11px] font-semibold text-blue-700 hover:bg-blue-100"
                      >
                        <Mail className="h-3 w-3" />
                        Contact
                      </button>
                    </td>
                  </tr>
                ))
              )}
            </tbody>
          </table>
        </div>
      </div>

      {contactRow && (
        <div className="fixed inset-0 z-50 flex items-center justify-center bg-slate-900/50 p-4">
          <div className="w-full max-w-lg rounded-xl bg-white shadow-xl">
            <div className="flex items-center justify-between border-b border-slate-200 px-4 py-3">
              <div>
                <h3 className="text-sm font-bold text-slate-900">
                  Contact via Outlook · {contactRow.id}
                </h3>
                <p className="text-xs text-slate-500">
                  {contactRow.typeLabel || contactRow.kind} — {contactRow.supplier}
                </p>
              </div>
              <button
                type="button"
                onClick={() => setContactRow(null)}
                className="rounded p-1 text-slate-400 hover:bg-slate-100 hover:text-slate-700"
              >
                <X className="h-4 w-4" />
              </button>
            </div>
            <div className="space-y-3 p-4 text-xs">
              <div>
                <label className="mb-1 block font-semibold text-slate-700">Follow-Up Target</label>
                <div className="flex gap-2">
                  {(['Supplier', 'Internal Colleague', 'Both'] as const).map((tgt) => (
                    <button
                      key={tgt}
                      type="button"
                      onClick={() => {
                        setContactTarget(tgt);
                        const next = buildFollowUpEmails(
                          workbook,
                          contactRow.company,
                          contactRow.supplier,
                          tgt
                        );
                        setSelectedEmails(next.map((o) => o.email));
                      }}
                      className={`rounded-lg border px-2.5 py-1 font-semibold ${
                        contactTarget === tgt
                          ? 'border-blue-600 bg-blue-600 text-white'
                          : 'border-slate-300 bg-white text-slate-700 hover:bg-slate-50'
                      }`}
                    >
                      {tgt}
                    </button>
                  ))}
                </div>
              </div>
              <div>
                <label className="mb-1 block font-semibold text-slate-700">
                  Recipients ({contactEmailOptions.length})
                </label>
                <div className="max-h-32 space-y-1 overflow-y-auto rounded-lg border border-slate-200 p-2">
                  {contactEmailOptions.length === 0 ? (
                    <p className="text-slate-400">No email addresses configured for this target.</p>
                  ) : (
                    contactEmailOptions.map((opt) => (
                      <label key={opt.email} className="flex items-center gap-2">
                        <input
                          type="checkbox"
                          checked={selectedEmails.includes(opt.email)}
                          onChange={(e) => {
                            setSelectedEmails((prev) =>
                              e.target.checked
                                ? [...prev, opt.email]
                                : prev.filter((x) => x !== opt.email)
                            );
                          }}
                        />
                        <span className="font-mono text-slate-800">{opt.email}</span>
                        <span
                          className={`rounded px-1.5 py-0.5 text-[10px] font-semibold ${
                            opt.role === 'Supplier'
                              ? 'bg-amber-100 text-amber-800'
                              : 'bg-blue-100 text-blue-700'
                          }`}
                        >
                          {opt.role}
                        </span>
                      </label>
                    ))
                  )}
                </div>
              </div>
              {contactTicketFiles.length > 0 && (
                <div>
                  <label className="mb-1 block font-semibold text-slate-700">
                    Referenced Files ({selectedFiles.length}/{contactTicketFiles.length})
                  </label>
                  <div className="max-h-24 space-y-1 overflow-y-auto rounded-lg border border-slate-200 p-2">
                    {contactTicketFiles.map((fn) => (
                      <label key={fn} className="flex items-center gap-2">
                        <input
                          type="checkbox"
                          checked={selectedFiles.includes(fn)}
                          onChange={(e) => {
                            setSelectedFiles((prev) =>
                              e.target.checked ? [...prev, fn] : prev.filter((x) => x !== fn)
                            );
                          }}
                        />
                        <span className="truncate text-slate-700">{fn}</span>
                      </label>
                    ))}
                  </div>
                </div>
              )}
            </div>
            <div className="flex justify-end gap-2 border-t border-slate-200 px-4 py-3">
              <button
                type="button"
                onClick={() => setContactRow(null)}
                className="rounded-lg border border-slate-300 px-3 py-1.5 text-xs font-semibold text-slate-700 hover:bg-slate-50"
              >
                Cancel
              </button>
              <button
                type="button"
                onClick={launchOutlookMailto}
                className="inline-flex items-center gap-1.5 rounded-lg bg-blue-600 px-3 py-1.5 text-xs font-semibold text-white hover:bg-blue-700"
              >
                <Mail className="h-3.5 w-3.5" />
                Open Outlook
              </button>
            </div>
          </div>
        </div>
      )}
    </div>
  );
};
