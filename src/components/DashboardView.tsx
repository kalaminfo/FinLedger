import React, { useEffect, useMemo, useRef, useState } from 'react';
import {
  ArrowRight,
  BarChart3,
  Download,
  FileSpreadsheet,
  FileText,
  Filter,
  FolderOpen,
  LayoutGrid,
  Search,
  Table2,
  Ticket,
  X,
} from 'lucide-react';
import {
  ALL_SCREENS,
  type DashboardLayoutStyle,
  type DashboardSizeScale,
  type DraftRecord,
  type QueryLineRecord,
  type RequestLineRecord,
  type ScreenKey,
  type UserAccount,
  type ViewPermissionKey,
  type WorkbookData,
} from '../types';
import {
  getDraftSlaLevel,
  getQuerySlaLevel,
  type SlaLevel,
} from '../utils/slaHelpers';
import { exportTableToExcel, exportTableToPdf } from '../utils/tableExports';
import {
  DASHBOARD_THEMES_30,
  resolveSizeConfig,
  resolveThemePreset,
} from '../utils/themes30';
import { hasActiveTextSelection } from '../utils/validation';
import { PaperIdentificationDossier } from './PaperIdentificationDossier';
import { DocumentBasketPanel } from './DocumentBasketPanel';
import { SupplierAZSelect } from './SupplierAZSelect';

interface DashboardViewProps {
  workbook: WorkbookData;
  user: UserAccount;
  themeId?: string;
  sizeScale?: DashboardSizeScale;
  layoutStyle?: DashboardLayoutStyle;
  externalSearch?: string;
  resetToken?: number;
  initialFilter?: {
    dimension: 'status' | 'company' | 'supplier' | 'responsable' | 'typeQuery' | 'kind';
    value: string;
    nonce: number;
  } | null;
  onNavigate: (screen: ScreenKey) => void;
  onOpenTicket?: (kind: 'Query' | 'Draft' | 'Request', rawRecordId: string) => void;
  onReturnToMenu?: () => void;
  onPreviewPdf: (title: string, directPath: string, pdfId?: string) => void;
  onQueryUpdated?: (row: QueryLineRecord) => void;
  onDraftUpdated?: (draft: DraftRecord) => void;
  onRequestUpdated?: (row: RequestLineRecord) => void;
  onBasketUpdated?: (items: NonNullable<WorkbookData['basketFiles']>) => void;
  onQuerySaved?: (rows: QueryLineRecord[], newCounter: number) => void;
  onRequestSaved?: (rows: RequestLineRecord[], newCounter: number) => void;
  onDraftAdded?: (draft: DraftRecord) => void;
  onStatusChange?: (
    docType: 'Query' | 'Draft' | 'Request',
    rowId: string,
    nextStatus: string,
    comment?: string,
    refAZ?: string
  ) => Promise<void>;
  onCommentChange?: (
    docType: 'Query' | 'Draft' | 'Request',
    rowId: string,
    nextComment: string
  ) => Promise<void>;
  onEditTicket?: (
    docType: 'Query' | 'Draft' | 'Request',
    rowId: string,
    patch: Record<string, unknown>
  ) => Promise<void>;
  onDeleteTicket?: (docType: 'Query' | 'Draft' | 'Request', rowId: string) => Promise<void>;
  onViewStateChange?: (state: {
    viewMode: 'cards' | 'table';
    activeDimension: string;
    selectedViewItem: string;
    themeId: string;
    sizeScale: DashboardSizeScale;
    layoutStyle: DashboardLayoutStyle;
  }) => void;
}

interface UnifiedTicket {
  id: string;
  kind: 'Query' | 'Draft' | 'Request';
  ticketRef: string;
  dateStr: string;
  company: string;
  supplier: string;
  invoiceNo: string;
  amount: number | null;
  difference: number | null;
  typeQuery: string;
  typeCharge: string;
  jobNumber: string;
  team: string;
  comment: string;
  status: string;
  responsable: string;
  pdfPath: string;
  pdfId?: string;
  ageDays: number;
  slaLevel: SlaLevel;
  isImportant: boolean;
  rawQuery?: QueryLineRecord;
  rawDraft?: DraftRecord;
  rawRequest?: RequestLineRecord;
}

type AnalyticalDimension =
  | 'company'
  | 'date'
  | 'status'
  | 'typeQuery'
  | 'warning'
  | 'draftImportant';

const ANALYTICAL_VIEWS: { key: AnalyticalDimension; label: string }[] = [
  { key: 'company', label: '1. Company' },
  { key: 'date', label: '2. Date' },
  { key: 'status', label: '3. Status' },
  { key: 'typeQuery', label: '4. Type Query / Request' },
  { key: 'warning', label: '5. Priority / Aging' },
  { key: 'draftImportant', label: '6. Record Type / Important' },
];

const THEME_STORAGE_KEY = 'finledger_dashboard_appearance_v1';

function loadSavedAppearance(): {
  themeId: string;
  sizeScale: DashboardSizeScale;
  layoutStyle: DashboardLayoutStyle;
} {
  try {
    const raw = localStorage.getItem(THEME_STORAGE_KEY);
    if (raw) {
      const p = JSON.parse(raw) as Partial<{
        themeId: string;
        sizeScale: DashboardSizeScale;
        layoutStyle: DashboardLayoutStyle;
      }>;
      const preset = resolveThemePreset(p.themeId);
      return {
        themeId: preset.id,
        sizeScale: p.sizeScale || preset.defaultSize,
        layoutStyle: p.layoutStyle || preset.defaultLayout,
      };
    }
  } catch {
    // Ignore storage error
  }
  return {
    themeId: DASHBOARD_THEMES_30[0].id,
    sizeScale: DASHBOARD_THEMES_30[0].defaultSize,
    layoutStyle: DASHBOARD_THEMES_30[0].defaultLayout,
  };
}

function getStatusTextColor(status: string, isDark: boolean): string {
  const s = status.toLowerCase();
  if (s === 'closed' || s === 'credit note received') return isDark ? '#34d399' : '#047857';
  if (s === 'escalated') return isDark ? '#f87171' : '#b91c1c';
  if (s === 'under follow-up' || s === 'supplier contacted') return isDark ? '#fbbf24' : '#b45309';
  return isDark ? '#93c5fd' : '#1e40af';
}

export const DashboardView: React.FC<DashboardViewProps> = ({
  workbook,
  user,
  themeId: propThemeId,
  sizeScale: propSizeScale,
  layoutStyle: propLayoutStyle,
  externalSearch = '',
  resetToken = 0,
  initialFilter = null,
  onNavigate,
  onBasketUpdated,
  onQuerySaved,
  onRequestSaved,
  onDraftAdded,
  onStatusChange,
  onCommentChange,
  onEditTicket,
  onDeleteTicket,
  onViewStateChange,
}) => {
  const isAdmin = user.role === 'admin';
  const canAccess = (k: ScreenKey) => isAdmin || user.permissions.includes(k);
  const canView = (v: ViewPermissionKey) =>
    isAdmin || !user.viewPermissions || user.viewPermissions.includes(v);

  const initialAppearance = useMemo(() => loadSavedAppearance(), []);
  const themeId = propThemeId || initialAppearance.themeId;
  const sizeScale = propSizeScale || initialAppearance.sizeScale;
  const layoutStyle = propLayoutStyle || initialAppearance.layoutStyle;
  const [dashTab, setDashTab] = useState<'queue' | 'basket' | 'views' | 'modules'>('queue');
  const dossierRef = useRef<HTMLDivElement | null>(null);

  const activeTheme = useMemo(() => resolveThemePreset(themeId), [themeId]);
  const activeSize = useMemo(() => resolveSizeConfig(sizeScale), [sizeScale]);

  const [viewMode, setViewMode] = useState<'cards' | 'table'>(
    canView('ticket_cards') ? 'cards' : 'table'
  );
  const [activeDimension, setActiveDimension] = useState<AnalyticalDimension>('company');
  const [selectedViewItem, setSelectedViewItem] = useState<string>('');

  useEffect(() => {
    onViewStateChange?.({
      viewMode,
      activeDimension,
      selectedViewItem,
      themeId,
      sizeScale,
      layoutStyle,
    });
  }, [
    viewMode,
    activeDimension,
    selectedViewItem,
    themeId,
    sizeScale,
    layoutStyle,
    onViewStateChange,
  ]);

  const [datePreset, setDatePreset] = useState<'ALL' | 'today' | '3d' | '7d' | '14d' | 'old'>('ALL');
  const [exactDate, setExactDate] = useState('');
  const [companyFilter, setCompanyFilter] = useState('');
  const [minAmountFilter, setMinAmountFilter] = useState<'ALL' | '500' | '2000' | '5000'>('ALL');
  const [statusFilter, setStatusFilter] = useState('');
  const [searchTerm, setSearchTerm] = useState('');
  const [typeQueryFilter, setTypeQueryFilter] = useState('');
  const [slaFilter, setSlaFilter] = useState<'ALL' | 'normal' | 'warning' | 'critical' | 'closed'>('ALL');
  const [draftImportantFilter, setDraftImportantFilter] = useState<'ALL' | 'Query' | 'Draft' | 'Request' | 'Important'>('ALL');
  const [supplierFilter, setSupplierFilter] = useState('');

  const [selectedTicket, setSelectedTicket] = useState<UnifiedTicket | null>(null);

  const sla = workbook.slaSettings;

  const kpis = useMemo(() => {
    const openQueryIds = new Set(
      workbook.queries
        .filter((q) => q.statut.toLowerCase() !== 'closed')
        .map((q) => q.idQuery)
    );
    const openRequestIds = new Set(
      (workbook.requests || [])
        .filter((r) => r.statut.toLowerCase() !== 'closed')
        .map((r) => r.idRequest)
    );
    const followUpInvoices = workbook.queries.filter(
      (q) => q.statut.toLowerCase() !== 'closed'
    ).length;

    return [
      { label: 'Unposted SQL', value: workbook.unposted.length, target: 'unposted' as ScreenKey },
      { label: 'ID IE (BBL)', value: workbook.identificationIE.length, target: 'identification_ie' as ScreenKey },
      { label: 'ID UK (BBL/1)', value: workbook.identificationUK.length, target: 'identification_uk' as ScreenKey },
      { label: 'ID EFS', value: workbook.identificationEFS.length, target: 'identification_efs' as ScreenKey },
      { label: 'Registered Drafts', value: workbook.drafts.length, target: 'draft' as ScreenKey },
      { label: 'Open Queries', value: openQueryIds.size, target: 'query_followup' as ScreenKey },
      { label: 'Open Requests', value: openRequestIds.size, target: 'request_followup' as ScreenKey },
      { label: 'Open Query Lines', value: followUpInvoices, target: 'query_followup' as ScreenKey },
    ];
  }, [workbook]);

  const tickets = useMemo<UnifiedTicket[]>(() => {
    const qTickets: UnifiedTicket[] = workbook.queries.map((q) => {
      const age = getQuerySlaLevel(q.dateHourQuery, q.statut, sla);
      const isImp =
        age.level === 'critical' ||
        q.statut.toLowerCase() === 'escalated' ||
        q.differenceAmount >= 1000;
      return {
        id: `q-${q.id}`,
        kind: 'Query',
        ticketRef: q.idQuery,
        dateStr: q.dateHourQuery,
        company: q.company,
        supplier: q.supplier,
        invoiceNo: q.nInvoice,
        amount: q.amount,
        difference: q.differenceAmount,
        typeQuery: q.typeQuery,
        typeCharge: q.typeCharge,
        jobNumber: q.jobNumber,
        team: q.team,
        comment: q.comment || '',
        status: q.statut,
        responsable: q.responsable,
        pdfPath: q.browseLinkPdf,
        pdfId: q.pdfId,
        ageDays: age.days,
        slaLevel: age.level,
        isImportant: isImp,
        rawQuery: q,
      };
    });

    const rTickets: UnifiedTicket[] = (workbook.requests || []).map((r) => {
      const age = getQuerySlaLevel(r.dateHourRequest, r.statut, sla);
      const isImp =
        age.level === 'critical' ||
        r.statut.toLowerCase() === 'escalated' ||
        r.differenceAmount >= 1000;
      return {
        id: `r-${r.id}`,
        kind: 'Request',
        ticketRef: r.idRequest,
        dateStr: r.dateHourRequest,
        company: r.company,
        supplier: r.supplier,
        invoiceNo: r.nInvoice,
        amount: r.amount,
        difference: r.differenceAmount,
        typeQuery: r.typeRequest,
        typeCharge: r.typeCharge,
        jobNumber: r.jobNumber,
        team: r.team,
        comment: r.comment || '',
        status: r.statut,
        responsable: r.responsable,
        pdfPath: r.browseLinkPdf,
        pdfId: r.pdfId,
        ageDays: age.days,
        slaLevel: age.level,
        isImportant: isImp,
        rawRequest: r,
      };
    });

    const dTickets: UnifiedTicket[] = workbook.drafts.map((d) => {
      const age = getDraftSlaLevel(d.createdAt, sla);
      return {
        id: `d-${d.id}`,
        kind: 'Draft',
        ticketRef: d.refAZ,
        dateStr: d.createdAt.replace('T', ' ').slice(0, 19),
        company: d.company,
        supplier: d.supplier,
        invoiceNo: d.invoiceCreditNo,
        amount: typeof d.amount === 'number' ? d.amount : null,
        difference: null,
        typeQuery: 'Draft Pre-Posting',
        typeCharge: 'Pre-Posting Verification',
        jobNumber: d.jobNumber || d.refAZ,
        team: d.company,
        comment:
          d.comment ||
          `Pre-posting draft invoice registered under RefAZ ${d.refAZ} for accounts payable verification.`,
        status: d.statut || 'New',
        responsable: d.createdBy,
        pdfPath: d.directLink,
        pdfId: d.pdfId,
        ageDays: age.days,
        slaLevel: age.level,
        isImportant: age.level === 'critical' || age.level === 'warning',
        rawDraft: d,
      };
    });

    const list = [...qTickets, ...rTickets, ...dTickets];
    if (workbook.behaviorSettings?.newItemPosition === 'end') {
      return list.sort((a, b) => a.dateStr.localeCompare(b.dateStr));
    }
    return list.sort((a, b) => b.dateStr.localeCompare(a.dateStr));
  }, [workbook.queries, workbook.requests, workbook.drafts, workbook.behaviorSettings?.newItemPosition, sla]);

  // Keep selectedTicket synchronized with live updates
  useEffect(() => {
    if (!selectedTicket) return;
    const fresh = tickets.find((t) => t.id === selectedTicket.id);
    if (fresh) setSelectedTicket(fresh);
  }, [tickets, selectedTicket]);

  const getDimensionBucket = (t: UnifiedTicket, dim: AnalyticalDimension): string => {
    if (dim === 'company') return t.company;
    if (dim === 'date') return t.dateStr.slice(0, 10);
    if (dim === 'status') return t.status;
    if (dim === 'typeQuery') return t.typeQuery;
    if (dim === 'warning') {
      if (t.slaLevel === 'critical') return 'Urgent Priority';
      if (t.slaLevel === 'warning') return 'Watchlist';
      if (t.slaLevel === 'closed') return 'Closed';
      return 'On Track';
    }
    if (t.kind === 'Draft') return t.isImportant ? 'Important Draft (Aging)' : 'Standard Draft';
    if (t.kind === 'Request') return t.isImportant ? 'Priority Request' : 'Standard Request';
    return t.isImportant ? 'Important Query (Escalated/Crit/High Var)' : 'Standard Query';
  };

  const viewBuckets = useMemo(() => {
    const map = new Map<
      string,
      { label: string; count: number; totalAmt: number; totalDiff: number; criticalCount: number; owners: Set<string> }
    >();
    tickets.forEach((t) => {
      const key = getDimensionBucket(t, activeDimension);
      const cur = map.get(key) || {
        label: key,
        count: 0,
        totalAmt: 0,
        totalDiff: 0,
        criticalCount: 0,
        owners: new Set<string>(),
      };
      cur.count += 1;
      cur.totalAmt += t.amount || 0;
      cur.totalDiff += t.difference || 0;
      if (t.slaLevel === 'critical') cur.criticalCount += 1;
      if (t.responsable) cur.owners.add(t.responsable);
      map.set(key, cur);
    });
    return Array.from(map.values()).sort((a, b) => b.count - a.count);
  }, [tickets, activeDimension]);

  const selectedBucketStats = useMemo(
    () => viewBuckets.find((b) => b.label === selectedViewItem) || null,
    [viewBuckets, selectedViewItem]
  );

  const effectiveSearch = (externalSearch.trim() || searchTerm.trim()).toLowerCase();

  const filteredTickets = useMemo(() => {
    return tickets.filter((t) => {
      if (selectedViewItem && getDimensionBucket(t, activeDimension) !== selectedViewItem) return false;
      if (exactDate && !t.dateStr.startsWith(exactDate)) return false;
      if (datePreset === 'today' && t.ageDays > 0) return false;
      if (datePreset === '3d' && t.ageDays > 3) return false;
      if (datePreset === '7d' && t.ageDays > 7) return false;
      if (datePreset === '14d' && t.ageDays > 14) return false;
      if (datePreset === 'old' && t.ageDays <= 14) return false;
      if (companyFilter && t.company !== companyFilter) return false;
      if (supplierFilter && t.supplier !== supplierFilter) return false;
      if (minAmountFilter !== 'ALL') {
        const minVal = Number(minAmountFilter);
        if ((t.amount || 0) < minVal && (t.difference || 0) < minVal) return false;
      }
      if (statusFilter && t.status !== statusFilter) return false;
      if (typeQueryFilter && t.typeQuery !== typeQueryFilter) return false;
      if (slaFilter !== 'ALL' && t.slaLevel !== slaFilter) return false;
      if (draftImportantFilter === 'Query' && t.kind !== 'Query') return false;
      if (draftImportantFilter === 'Draft' && t.kind !== 'Draft') return false;
      if (draftImportantFilter === 'Request' && t.kind !== 'Request') return false;
      if (draftImportantFilter === 'Important' && !t.isImportant) return false;
      if (effectiveSearch) {
        const hay = `${t.kind} ${t.ticketRef} ${t.dateStr} ${t.company} ${t.supplier} ${t.invoiceNo} ${t.amount ?? ''} ${t.difference ?? ''} ${t.typeQuery} ${t.typeCharge} ${t.jobNumber} ${t.team} ${t.responsable} ${t.status} ${t.comment}`.toLowerCase();
        if (!hay.includes(effectiveSearch)) return false;
      }
      return true;
    });
  }, [
    tickets,
    selectedViewItem,
    activeDimension,
    exactDate,
    datePreset,
    companyFilter,
    supplierFilter,
    minAmountFilter,
    statusFilter,
    typeQueryFilter,
    slaFilter,
    draftImportantFilter,
    effectiveSearch,
  ]);

  const resetAllFilters = () => {
    setSelectedViewItem('');
    setDatePreset('ALL');
    setExactDate('');
    setCompanyFilter('');
    setMinAmountFilter('ALL');
    setStatusFilter('');
    setSearchTerm('');
    setTypeQueryFilter('');
    setSlaFilter('ALL');
    setDraftImportantFilter('ALL');
    setSupplierFilter('');
  };

  useEffect(() => {
    if (resetToken > 0) {
      resetAllFilters();
      setSelectedTicket(null);
      setDashTab('queue');
    }
  }, [resetToken]);

  useEffect(() => {
    if (!initialFilter) return;
    resetAllFilters();
    if (initialFilter.dimension === 'status') setStatusFilter(initialFilter.value);
    else if (initialFilter.dimension === 'company') setCompanyFilter(initialFilter.value);
    else if (initialFilter.dimension === 'supplier') setSupplierFilter(initialFilter.value);
    else if (initialFilter.dimension === 'responsable') setSearchTerm(initialFilter.value);
    else if (initialFilter.dimension === 'typeQuery') setTypeQueryFilter(initialFilter.value);
    else if (initialFilter.dimension === 'kind') {
      if (
        initialFilter.value === 'Query' ||
        initialFilter.value === 'Draft' ||
        initialFilter.value === 'Request'
      ) {
        setDraftImportantFilter(initialFilter.value);
      }
    }
    setDashTab('queue');
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [initialFilter?.nonce]);

  const selectedTicketIndex = useMemo(() => {
    if (!selectedTicket) return -1;
    return filteredTickets.findIndex((t) => t.id === selectedTicket.id);
  }, [filteredTickets, selectedTicket]);

  const handlePrevTicket = () => {
    if (filteredTickets.length === 0) return;
    const idx = selectedTicketIndex <= 0 ? filteredTickets.length - 1 : selectedTicketIndex - 1;
    setSelectedTicket(filteredTickets[idx]);
  };

  const handleNextTicket = () => {
    if (filteredTickets.length === 0) return;
    const idx =
      selectedTicketIndex < 0 || selectedTicketIndex >= filteredTickets.length - 1
        ? 0
        : selectedTicketIndex + 1;
    setSelectedTicket(filteredTickets[idx]);
  };

  const handleSelectTicket = (t: UnifiedTicket) => {
    if (hasActiveTextSelection()) return;
    setSelectedTicket(t);
  };

  useEffect(() => {
    if (!selectedTicket) return;
    const onKey = (e: KeyboardEvent) => {
      if (e.key === 'Escape') setSelectedTicket(null);
    };
    window.addEventListener('keydown', onKey);
    return () => window.removeEventListener('keydown', onKey);
  }, [selectedTicket]);

  const navScreens = ALL_SCREENS.filter((s) => s.key !== 'dashboard' && canAccess(s.key));

  const shellStyle: React.CSSProperties = {
    backgroundColor: activeTheme.canvasBg,
    color: activeTheme.textPrimary,
    fontFamily: activeTheme.fontFamily,
    fontSize: `${activeSize.basePx}px`,
    padding: `${Math.max(8, activeSize.padPx - 2)}px`,
    borderRadius: `${activeTheme.radiusPx}px`,
  };

  const cardStyle: React.CSSProperties = {
    backgroundColor: activeTheme.surfaceBg,
    color: activeTheme.textPrimary,
    borderColor: activeTheme.borderColor,
    borderRadius: `${activeTheme.radiusPx}px`,
    borderStyle: layoutStyle === 'ledger' ? 'double' : 'solid',
    borderWidth: layoutStyle === 'ledger' ? '3px' : '1px',
  };

  const headerBandStyle: React.CSSProperties = {
    backgroundColor: activeTheme.headerBg,
    color: activeTheme.headerText,
    borderColor: activeTheme.borderColor,
  };

  const inputSurfaceStyle: React.CSSProperties = {
    backgroundColor: activeTheme.surfaceBg,
    color: activeTheme.textPrimary,
    borderColor: activeTheme.borderColor,
    borderRadius: `${Math.max(0, activeTheme.radiusPx - 2)}px`,
  };

  const showBasket = dashTab === 'basket';
  const showAnalyticalViews = canView('seven_views') && dashTab === 'views';
  const showQueue = dashTab === 'queue';
  const showModules = dashTab === 'modules';
  const basketCount = (workbook.basketFiles || []).filter((b) => b.status === 'pending').length;

  return (
    <div style={shellStyle} className="space-y-2.5 transition-colors duration-150">
      {layoutStyle === 'newspaper' && (
        <div
          style={{
            borderTop: `2px solid ${activeTheme.textPrimary}`,
            borderBottom: `1px solid ${activeTheme.textPrimary}`,
          }}
          className="px-2 py-1 flex flex-wrap items-baseline justify-between gap-2"
        >
          <span style={{ fontSize: `${activeSize.basePx + 4}px` }} className="font-bold tracking-tight">
            The Corporate Treasury &amp; AP Dispatch
          </span>
          <span style={{ color: activeTheme.textMuted }} className="font-mono text-[11px] tabular-nums">
            Edition · {new Date().toISOString().slice(0, 10)} · {tickets.length} Tickets
          </span>
        </div>
      )}

      {layoutStyle === 'ledger' && (
        <div
          style={{
            ...cardStyle,
            backgroundColor: activeTheme.surfaceAltBg,
          }}
          className="px-3 py-1.5 flex flex-wrap items-center justify-between gap-2"
        >
          <span style={{ fontSize: `${activeSize.basePx + 2}px` }} className="font-bold tracking-wide">
            General Accounting &amp; Supplier Query Folio
          </span>
          <span className="font-mono text-[11px] tabular-nums font-bold">
            Folio Entries: {tickets.length}
          </span>
        </div>
      )}

      {/* Compact Single-Line KPI Strip */}
      <section>
        <div className="grid grid-cols-2 sm:grid-cols-4 lg:grid-cols-8 gap-1.5">
          {kpis.map((kpi) => {
            const allowed = canAccess(kpi.target);
            return (
              <button
                key={kpi.label}
                type="button"
                disabled={!allowed}
                onClick={() => {
                  if (hasActiveTextSelection()) return;
                  if (allowed) onNavigate(kpi.target);
                }}
                style={cardStyle}
                className={`px-2.5 py-1.5 text-left transition-colors flex items-center justify-between gap-1.5 ${
                  allowed ? 'cursor-pointer hover:opacity-90' : 'opacity-70 cursor-default'
                }`}
              >
                <span style={{ color: activeTheme.textMuted }} className="text-[10px] font-semibold truncate">
                  {kpi.label}
                </span>
                <span
                  style={{ color: activeTheme.textPrimary }}
                  className="text-sm font-extrabold font-mono tabular-nums shrink-0"
                >
                  {kpi.value}
                </span>
              </button>
            );
          })}
        </div>
      </section>

      {/* Complete-Page View Switcher Tabs (Minimal Scrolling) */}
      <section
        style={{
          borderColor: activeTheme.borderColor,
          backgroundColor: activeTheme.surfaceBg,
          borderRadius: `${activeTheme.radiusPx}px`,
        }}
        className="flex flex-wrap items-center justify-between gap-2 p-1.5 border shadow-xs"
      >
        <div className="flex flex-wrap items-center gap-1">
          <button
            type="button"
            onClick={() => setDashTab('queue')}
            style={{
              backgroundColor: dashTab === 'queue' ? activeTheme.accentBg : 'transparent',
              color: dashTab === 'queue' ? activeTheme.accentText : activeTheme.textPrimary,
            }}
            className="px-3 py-1.5 text-xs font-bold rounded-md inline-flex items-center gap-1.5 whitespace-nowrap"
          >
            <Ticket className="w-3.5 h-3.5" />
            Ticket Queue ({filteredTickets.length})
          </button>
          <button
            type="button"
            onClick={() => setDashTab('basket')}
            style={{
              backgroundColor: dashTab === 'basket' ? activeTheme.accentBg : 'transparent',
              color: dashTab === 'basket' ? activeTheme.accentText : activeTheme.textPrimary,
            }}
            className="px-3 py-1.5 text-xs font-bold rounded-md inline-flex items-center gap-1.5 whitespace-nowrap"
          >
            <FolderOpen className="w-3.5 h-3.5" />
            Document Basket ({basketCount})
          </button>
          {canView('seven_views') && (
            <button
              type="button"
              onClick={() => setDashTab('views')}
              style={{
                backgroundColor: dashTab === 'views' ? activeTheme.accentBg : 'transparent',
                color: dashTab === 'views' ? activeTheme.accentText : activeTheme.textPrimary,
              }}
              className="px-3 py-1.5 text-xs font-bold rounded-md inline-flex items-center gap-1.5 whitespace-nowrap"
            >
              <Filter className="w-3.5 h-3.5" />
              Analytical Filter
            </button>
          )}
          <button
            type="button"
            onClick={() => setDashTab('modules')}
            style={{
              backgroundColor: dashTab === 'modules' ? activeTheme.accentBg : 'transparent',
              color: dashTab === 'modules' ? activeTheme.accentText : activeTheme.textPrimary,
            }}
            className="px-3 py-1.5 text-xs font-bold rounded-md inline-flex items-center gap-1.5 whitespace-nowrap"
          >
            <LayoutGrid className="w-3.5 h-3.5" />
            Modules ({navScreens.length})
          </button>
        </div>

        <button
          type="button"
          onClick={() => onNavigate('executive_analytics')}
          className="px-3 py-1.5 text-xs font-bold bg-slate-900 hover:bg-blue-800 text-white rounded-md inline-flex items-center gap-1.5 whitespace-nowrap"
        >
          <BarChart3 className="w-3.5 h-3.5 text-sky-300" />
          Executive Analytics &amp; Charts
          <ArrowRight className="w-3.5 h-3.5" />
        </button>
      </section>

      {/* Multi-file Document Basket (Complete-Page Tab) */}
      {showBasket && onBasketUpdated && onQuerySaved && onRequestSaved && onDraftAdded && (
        <DocumentBasketPanel
          workbook={workbook}
          user={user}
          onBasketUpdated={onBasketUpdated}
          onQuerySaved={onQuerySaved}
          onRequestSaved={onRequestSaved}
          onDraftAdded={onDraftAdded}
        />
      )}

      {/* Analytical Breakdown · Quick Filter as Dropdown Menus */}
      {showAnalyticalViews && (
        <section style={cardStyle} className="overflow-hidden">
          <div style={headerBandStyle} className="px-3 py-2 flex flex-wrap items-center justify-between gap-2">
            <h3 className="text-[11px] font-bold">
              Analytical Breakdown · Quick Filter
            </h3>
            <div className="flex flex-wrap items-center gap-2 flex-1 justify-end min-w-[260px]">
              <select
                aria-label="Analytical Breakdown Dimension"
                value={activeDimension}
                onChange={(e) => {
                  setActiveDimension(e.target.value as AnalyticalDimension);
                  setSelectedViewItem('');
                }}
                style={{
                  backgroundColor: activeTheme.surfaceBg,
                  color: activeTheme.textPrimary,
                  borderColor: activeTheme.borderColor,
                }}
                className="px-2.5 py-1 text-xs font-semibold rounded border min-w-[180px]"
              >
                {ANALYTICAL_VIEWS.map((v) => (
                  <option key={v.key} value={v.key}>
                    {v.label}
                  </option>
                ))}
              </select>

              <select
                aria-label="Analytical Breakdown Value"
                value={selectedViewItem}
                onChange={(e) => setSelectedViewItem(e.target.value)}
                style={{
                  backgroundColor: activeTheme.surfaceBg,
                  color: activeTheme.textPrimary,
                  borderColor: activeTheme.borderColor,
                }}
                className="px-2.5 py-1 text-xs font-semibold rounded border min-w-[220px] max-w-full"
              >
                <option value="">All Items ({tickets.length} tickets)</option>
                {viewBuckets.map((b) => (
                  <option key={b.label} value={b.label}>
                    {b.label} ({b.count}) — Amt: {b.totalAmt.toLocaleString('en-US', { minimumFractionDigits: 2, maximumFractionDigits: 2 })}
                  </option>
                ))}
              </select>

              {selectedViewItem && (
                <button
                  type="button"
                  onClick={() => setSelectedViewItem('')}
                  className="px-2 py-1 text-[11px] font-semibold bg-white/15 hover:bg-white/25 rounded inline-flex items-center gap-1"
                  title="Clear filter"
                >
                  <X className="w-3 h-3" />
                  Clear
                </button>
              )}
            </div>
          </div>

          {selectedBucketStats && (
            <div
              style={{ ...headerBandStyle, borderTop: `1px solid ${activeTheme.borderColor}` }}
              className="px-3 py-1.5 grid grid-cols-2 sm:grid-cols-5 gap-2 text-[11px]"
            >
              <div className="truncate font-bold">{selectedBucketStats.label}</div>
              <div className="font-mono font-bold">{selectedBucketStats.count} Tickets</div>
              <div className="font-mono tabular-nums font-bold">
                Amt: {selectedBucketStats.totalAmt.toLocaleString('en-US', { minimumFractionDigits: 2, maximumFractionDigits: 2 })}
              </div>
              <div className="font-mono tabular-nums font-bold text-amber-300">
                Diff: {selectedBucketStats.totalDiff.toLocaleString('en-US', { minimumFractionDigits: 2, maximumFractionDigits: 2 })}
              </div>
              <div className="flex items-center justify-between gap-2">
                <span className="font-bold truncate">
                  {selectedBucketStats.criticalCount} Urgent
                </span>
                <button
                  type="button"
                  onClick={() => setSelectedViewItem('')}
                  className="p-0.5 opacity-80 hover:opacity-100"
                  title="Clear selection"
                >
                  <X className="w-3.5 h-3.5" />
                </button>
              </div>
            </div>
          )}
        </section>
      )}

      {/* Unified Draft, Query & Request Ticket Queue */}
      {showQueue && (
        <section style={cardStyle} className="overflow-hidden">
          <div
            style={headerBandStyle}
            className="sticky top-0 z-20 px-4 py-3 border-b flex flex-wrap items-center justify-between gap-3"
          >
            <div className="flex items-center gap-2.5">
              <Ticket className="w-4 h-4 opacity-80" />
              <div>
                <h3 className="text-sm font-semibold">
                  Draft, Query &amp; Request Ticket Queue ({filteredTickets.length})
                </h3>
                <p className="text-[11px] opacity-75">
                  Ticket Cards &amp; Ledger Grid · Multi-Criteria Filters · Excel &amp; PDF Exports
                </p>
              </div>
            </div>

            <div className="flex flex-wrap items-center gap-2">
              <div className="flex items-center gap-1 p-1 bg-black/25 rounded-md">
                {canView('ticket_cards') && (
                  <button
                    type="button"
                    onClick={() => setViewMode('cards')}
                    style={{
                      backgroundColor: viewMode === 'cards' ? activeTheme.accentBg : 'transparent',
                      color: activeTheme.headerText,
                    }}
                    className="px-2.5 py-1 text-xs font-semibold rounded inline-flex items-center gap-1.5"
                  >
                    <LayoutGrid className="w-3.5 h-3.5" />
                    Ticket Cards
                  </button>
                )}
                {canView('table_grid') && (
                  <button
                    type="button"
                    onClick={() => setViewMode('table')}
                    style={{
                      backgroundColor: viewMode === 'table' ? activeTheme.accentBg : 'transparent',
                      color: activeTheme.headerText,
                    }}
                    className="px-2.5 py-1 text-xs font-semibold rounded inline-flex items-center gap-1.5"
                  >
                    <Table2 className="w-3.5 h-3.5" />
                    Table View
                  </button>
                )}
              </div>

              {canView('export_excel') && (
                <button
                  type="button"
                  onClick={() =>
                    exportTableToExcel(
                      'FinLedger_Ticket_Queue.xls',
                      'Ticket Queue',
                      ['Type', 'Ticket / RefAZ', 'Date', 'Company', 'Supplier', 'Invoice N', 'Amount', 'Diff', 'Responsable', 'Category', 'Comment', 'Age (d)', 'Status'],
                      filteredTickets.map((t) => [
                        t.kind, t.ticketRef, t.dateStr, t.company, t.supplier, t.invoiceNo,
                        t.amount ?? '', t.difference ?? '', t.responsable, t.typeQuery, t.comment, t.ageDays, t.status,
                      ])
                    )
                  }
                  className="px-2.5 py-1.5 text-xs font-semibold bg-emerald-800 hover:bg-emerald-700 text-white rounded-md inline-flex items-center gap-1"
                >
                  <FileSpreadsheet className="w-3.5 h-3.5" />
                  Excel
                </button>
              )}
              {canView('export_pdf') && (
                <button
                  type="button"
                  onClick={() =>
                    exportTableToPdf(
                      'FinLedger_Ticket_Queue.pdf',
                      'FinLedger Draft, Query & Request Ticket Queue',
                      ['Type', 'Ticket/RefAZ', 'Date', 'Co.', 'Supplier', 'Invoice', 'Amount', 'Diff', 'Resp.', 'Comment', 'Age', 'Status'],
                      filteredTickets.map((t) => [
                        t.kind, t.ticketRef, t.dateStr.slice(0, 10), t.company, t.supplier, t.invoiceNo,
                        t.amount !== null ? t.amount.toFixed(2) : '-', t.difference !== null ? t.difference.toFixed(2) : '-',
                        t.responsable, t.comment || '-', `${t.ageDays}d`, t.status,
                      ])
                    )
                  }
                  className="px-2.5 py-1.5 text-xs font-semibold bg-blue-700 hover:bg-blue-600 text-white rounded-md inline-flex items-center gap-1"
                >
                  <Download className="w-3.5 h-3.5" />
                  PDF
                </button>
              )}
            </div>
          </div>

          {/* Multi-Criteria Filter Matrix */}
          <div
            style={{ backgroundColor: activeTheme.surfaceAltBg, borderColor: activeTheme.borderColor }}
            className="p-3 border-b grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-4 gap-2 text-xs"
          >
            <div className="relative">
              <Search style={{ color: activeTheme.textMuted }} className="w-3.5 h-3.5 absolute left-2.5 top-1/2 -translate-y-1/2" />
              <input
                type="text"
                value={searchTerm}
                onChange={(e) => setSearchTerm(e.target.value)}
                placeholder="Search any word, RefAZ, QR, REQ, invoice, comment..."
                style={inputSurfaceStyle}
                className="w-full pl-8 pr-2.5 py-1.5 border"
              />
            </div>

            <div className="flex gap-1.5">
              <select
                value={datePreset}
                onChange={(e) => setDatePreset(e.target.value as typeof datePreset)}
                style={inputSurfaceStyle}
                className="w-1/2 px-2 py-1.5 border"
              >
                <option value="ALL">Date: All</option>
                <option value="today">Today (0d)</option>
                <option value="3d">Last 3 Days</option>
                <option value="7d">Last 7 Days</option>
                <option value="14d">Last 14 Days</option>
                <option value="old">Over 14 Days</option>
              </select>
              <input
                type="date"
                value={exactDate}
                onChange={(e) => setExactDate(e.target.value)}
                style={inputSurfaceStyle}
                className="w-1/2 px-2 py-1.5 font-mono border"
              />
            </div>

            <div className="flex gap-1.5">
              <select
                value={companyFilter}
                onChange={(e) => setCompanyFilter(e.target.value)}
                style={inputSurfaceStyle}
                className="w-1/2 px-2 py-1.5 border"
              >
                <option value="">All Companies</option>
                {workbook.companies.map((c) => (
                  <option key={c.id} value={c.company}>{c.company}</option>
                ))}
              </select>
              <select
                value={minAmountFilter}
                onChange={(e) => setMinAmountFilter(e.target.value as typeof minAmountFilter)}
                style={inputSurfaceStyle}
                className="w-1/2 px-2 py-1.5 border"
              >
                <option value="ALL">Amount: All</option>
                <option value="500">Amount ≥ 500</option>
                <option value="2000">Amount ≥ 2,000</option>
                <option value="5000">Amount ≥ 5,000</option>
              </select>
            </div>

            <SupplierAZSelect
              suppliers={workbook.suppliers}
              value={supplierFilter}
              onChange={setSupplierFilter}
              selectStyle={inputSurfaceStyle}
              selectClassName="px-2.5 py-1.5 border rounded"
            />

            <select
              value={statusFilter}
              onChange={(e) => setStatusFilter(e.target.value)}
              style={inputSurfaceStyle}
              className="w-full px-2.5 py-1.5 border"
            >
              <option value="">All Statuses</option>
              {workbook.statuses.map((s) => (
                <option key={s.id} value={s.typeStatut}>{s.typeStatut}</option>
              ))}
            </select>

            <select
              value={typeQueryFilter}
              onChange={(e) => setTypeQueryFilter(e.target.value)}
              style={inputSurfaceStyle}
              className="w-full px-2.5 py-1.5 border"
            >
              <option value="">All Dispute / Request Categories</option>
              <option value="Draft Pre-Posting">Draft Pre-Posting</option>
              {workbook.queryTypes.map((qt) => (
                <option key={qt.id} value={qt.typeQuery}>{qt.typeQuery}</option>
              ))}
            </select>

            <select
              value={slaFilter}
              onChange={(e) => setSlaFilter(e.target.value as typeof slaFilter)}
              style={inputSurfaceStyle}
              className="w-full px-2.5 py-1.5 border"
            >
              <option value="ALL">Priority / Aging: All</option>
              <option value="critical">Urgent / Overdue</option>
              <option value="warning">Watchlist</option>
              <option value="normal">On Track</option>
              <option value="closed">Closed</option>
            </select>

            <div className="flex gap-1.5">
              <select
                value={draftImportantFilter}
                onChange={(e) => setDraftImportantFilter(e.target.value as typeof draftImportantFilter)}
                style={inputSurfaceStyle}
                className="flex-1 px-2 py-1.5 border font-semibold"
              >
                <option value="ALL">Record Type: All</option>
                <option value="Important">High Priority Only</option>
                <option value="Draft">Drafts Only</option>
                <option value="Query">Queries Only</option>
                <option value="Request">Requests Only</option>
              </select>
              <button
                type="button"
                onClick={resetAllFilters}
                style={inputSurfaceStyle}
                className="px-2.5 py-1.5 border font-semibold inline-flex items-center gap-1"
              >
                <Filter className="w-3 h-3" />
                Reset
              </button>
            </div>
          </div>

          {viewMode === 'cards' ? (
            <div
              style={{
                backgroundColor: activeTheme.surfaceAltBg,
                gap: `${Math.max(12, activeSize.gapPx)}px`,
                padding: `${Math.max(12, activeSize.padPx)}px`,
              }}
              className="grid grid-cols-1 md:grid-cols-2 xl:grid-cols-3 max-h-[680px] overflow-y-auto report-scroll"
            >
              {filteredTickets.length === 0 ? (
                <div style={{ color: activeTheme.textMuted }} className="col-span-full py-12 text-center text-xs">
                  No tickets match your current filters.
                </div>
              ) : (
                filteredTickets.map((t) => {
                  const isSel = selectedTicket?.id === t.id;
                  const headBg =
                    t.slaLevel === 'critical'
                      ? '#7f1d1d'
                      : t.slaLevel === 'warning'
                        ? '#92400e'
                        : t.kind === 'Request'
                          ? '#4c1d95'
                          : activeTheme.headerBg;

                  return (
                    <div
                      key={t.id}
                      onClick={() => handleSelectTicket(t)}
                      style={{
                        backgroundColor: activeTheme.surfaceBg,
                        color: activeTheme.textPrimary,
                        borderColor: isSel ? activeTheme.accentBg : activeTheme.borderColor,
                        borderRadius: `${activeTheme.radiusPx}px`,
                        boxShadow: isSel ? `0 0 0 2px ${activeTheme.accentBg}` : undefined,
                      }}
                      className="border overflow-hidden cursor-pointer transition-all flex flex-col justify-between"
                    >
                      <div>
                        <div
                          style={{ backgroundColor: headBg, color: activeTheme.headerText }}
                          className="px-3.5 py-2.5 flex items-center justify-between gap-2"
                        >
                          <div className="min-w-0">
                            <div className="text-[10px] uppercase tracking-wider opacity-80 font-semibold">
                              {t.kind} Ticket · {t.company} {t.isImportant ? '· PRIORITY' : ''}
                            </div>
                            <div className="font-mono font-bold text-sm truncate">{t.ticketRef}</div>
                          </div>
                          <div className="text-right shrink-0">
                            <div className="text-xs font-mono font-bold text-amber-300">{t.ageDays}d</div>
                            <div className="text-[10px] font-semibold">{t.status}</div>
                          </div>
                        </div>

                        <div style={{ padding: `${Math.max(8, activeSize.padPx - 2)}px` }} className="space-y-2 text-xs">
                          <div>
                            <div style={{ color: activeTheme.textMuted }} className="text-[10px]">Supplier</div>
                            <div className="font-bold truncate" title={t.supplier}>{t.supplier}</div>
                          </div>

                          <div
                            style={{ borderColor: activeTheme.borderColor }}
                            className="grid grid-cols-3 gap-2 py-2 border-y"
                          >
                            <div>
                              <div style={{ color: activeTheme.textMuted }} className="text-[10px]">Invoice N°</div>
                              <div className="font-mono font-semibold truncate">{t.invoiceNo}</div>
                            </div>
                            <div>
                              <div style={{ color: activeTheme.textMuted }} className="text-[10px]">Amount</div>
                              <div className="font-mono font-bold tabular-nums">
                                {t.amount !== null ? t.amount.toFixed(2) : '—'}
                              </div>
                            </div>
                            <div>
                              <div style={{ color: activeTheme.textMuted }} className="text-[10px]">Variance</div>
                              <div className="font-mono font-bold tabular-nums" style={{ color: activeTheme.isDark ? '#f87171' : '#b91c1c' }}>
                                {t.difference !== null ? t.difference.toFixed(2) : '—'}
                              </div>
                            </div>
                          </div>

                          <div className="grid grid-cols-2 gap-2 text-[11px]">
                            <div>
                              <span style={{ color: activeTheme.textMuted }}>Owner: </span>
                              <span className="font-semibold">{t.responsable}</span>
                            </div>
                            <div>
                              <span style={{ color: activeTheme.textMuted }}>Job / Ref: </span>
                              <span className="font-mono">{t.jobNumber}</span>
                            </div>
                            <div className="col-span-2 truncate" title={t.typeQuery}>
                              <span style={{ color: activeTheme.textMuted }}>Category: </span>
                              <span className="font-semibold">{t.typeQuery}</span>
                            </div>
                            <div
                              style={{
                                backgroundColor: activeTheme.surfaceAltBg,
                                borderColor: activeTheme.borderColor,
                              }}
                              className="col-span-2 border rounded px-2 py-1 truncate"
                              title={t.comment}
                            >
                              <span className="font-semibold">Audit Note: </span>
                              {t.comment || 'No comment recorded'}
                            </div>
                          </div>
                        </div>
                      </div>

                      <div
                        style={{
                          backgroundColor: activeTheme.surfaceAltBg,
                          borderColor: activeTheme.borderColor,
                        }}
                        className="px-3.5 py-2 border-t border-dashed flex items-center justify-between text-[11px]"
                      >
                        <span style={{ color: activeTheme.textMuted }} className="font-mono">{t.dateStr.slice(0, 16)}</span>
                        <button
                          type="button"
                          onClick={(e) => {
                            e.stopPropagation();
                            handleSelectTicket(t);
                          }}
                          style={{ color: activeTheme.isDark ? '#60a5fa' : '#1e40af' }}
                          className="font-bold inline-flex items-center gap-1"
                        >
                          <FileText className="w-3.5 h-3.5" />
                          Open Full Ticket
                        </button>
                      </div>
                    </div>
                  );
                })
              )}
            </div>
          ) : (
            <div className="max-h-[500px] overflow-y-auto report-scroll">
              <table className="w-full table-fixed text-left border-collapse text-xs">
                <thead style={headerBandStyle} className="sticky top-0 z-10">
                  <tr>
                    <th style={{ padding: `${activeSize.rowPyPx}px 8px` }} className="font-semibold w-[7%]">Type</th>
                    <th style={{ padding: `${activeSize.rowPyPx}px 8px` }} className="font-semibold w-[13%]">Ticket / RefAZ</th>
                    <th style={{ padding: `${activeSize.rowPyPx}px 8px` }} className="font-semibold w-[5%]">Co.</th>
                    <th style={{ padding: `${activeSize.rowPyPx}px 8px` }} className="font-semibold w-[16%]">Supplier</th>
                    <th style={{ padding: `${activeSize.rowPyPx}px 8px` }} className="font-semibold w-[10%]">Invoice N°</th>
                    <th style={{ padding: `${activeSize.rowPyPx}px 8px` }} className="font-semibold text-right w-[8%]">Amount</th>
                    <th style={{ padding: `${activeSize.rowPyPx}px 8px` }} className="font-semibold text-right w-[7%]">Diff</th>
                    <th style={{ padding: `${activeSize.rowPyPx}px 8px` }} className="font-semibold w-[10%]">Owner</th>
                    <th style={{ padding: `${activeSize.rowPyPx}px 8px` }} className="font-semibold w-[11%]">Comment</th>
                    <th style={{ padding: `${activeSize.rowPyPx}px 8px` }} className="font-semibold w-[5%]">Age</th>
                    <th style={{ padding: `${activeSize.rowPyPx}px 8px` }} className="font-semibold w-[5%]">Status</th>
                    <th style={{ padding: `${activeSize.rowPyPx}px 8px` }} className="font-semibold w-[3%] text-center">PDF</th>
                  </tr>
                </thead>
                <tbody>
                  {filteredTickets.length === 0 ? (
                    <tr>
                      <td colSpan={12} style={{ color: activeTheme.textMuted }} className="py-10 text-center">
                        No tickets match your current filters.
                      </td>
                    </tr>
                  ) : (
                    filteredTickets.map((t) => {
                      const isSel = selectedTicket?.id === t.id;
                      const rowBg = isSel
                        ? activeTheme.surfaceAltBg
                        : t.slaLevel === 'critical'
                          ? activeTheme.isDark ? 'rgba(185,28,28,0.18)' : '#fef2f2'
                          : t.slaLevel === 'warning'
                            ? activeTheme.isDark ? 'rgba(217,119,6,0.16)' : '#fffbeb'
                            : activeTheme.surfaceBg;

                      return (
                        <tr
                          key={t.id}
                          onClick={() => handleSelectTicket(t)}
                          style={{
                            backgroundColor: rowBg,
                            borderBottom: `1px solid ${activeTheme.borderColor}`,
                          }}
                          className="cursor-pointer transition-colors"
                        >
                          <td style={{ padding: `${activeSize.rowPyPx}px 8px` }} className="font-semibold truncate">{t.kind}</td>
                          <td style={{ padding: `${activeSize.rowPyPx}px 8px`, color: activeTheme.isDark ? '#60a5fa' : '#1e40af' }} className="font-mono font-semibold truncate" title={t.ticketRef}>
                            {t.ticketRef}
                          </td>
                          <td style={{ padding: `${activeSize.rowPyPx}px 8px` }} className="font-mono truncate">{t.company}</td>
                          <td style={{ padding: `${activeSize.rowPyPx}px 8px` }} className="truncate" title={t.supplier}>{t.supplier}</td>
                          <td style={{ padding: `${activeSize.rowPyPx}px 8px` }} className="font-mono truncate" title={t.invoiceNo}>{t.invoiceNo}</td>
                          <td style={{ padding: `${activeSize.rowPyPx}px 8px` }} className="font-mono tabular-nums text-right truncate">
                            {t.amount !== null ? t.amount.toFixed(2) : '—'}
                          </td>
                          <td style={{ padding: `${activeSize.rowPyPx}px 8px`, color: activeTheme.isDark ? '#f87171' : '#b91c1c' }} className="font-mono tabular-nums text-right font-semibold truncate">
                            {t.difference !== null ? t.difference.toFixed(2) : '—'}
                          </td>
                          <td style={{ padding: `${activeSize.rowPyPx}px 8px` }} className="truncate" title={t.responsable}>{t.responsable}</td>
                          <td style={{ padding: `${activeSize.rowPyPx}px 8px`, color: activeTheme.textMuted }} className="truncate" title={t.comment}>{t.comment || '—'}</td>
                          <td style={{ padding: `${activeSize.rowPyPx}px 8px` }} className="font-mono truncate">
                            {t.ageDays}d
                          </td>
                          <td style={{ padding: `${activeSize.rowPyPx}px 8px`, color: getStatusTextColor(t.status, activeTheme.isDark) }} className="font-semibold truncate" title={t.status}>
                            {t.status}
                          </td>
                          <td
                            style={{ padding: `${activeSize.rowPyPx}px 8px` }}
                            className="text-center"
                            onClick={(e) => {
                              e.stopPropagation();
                              handleSelectTicket(t);
                            }}
                          >
                            <button
                              type="button"
                              style={{ color: activeTheme.isDark ? '#60a5fa' : '#1d4ed8' }}
                              className="inline-flex items-center justify-center"
                              title={t.pdfPath}
                            >
                              <FileText className="w-3.5 h-3.5" />
                            </button>
                          </td>
                        </tr>
                      );
                    })
                  )}
                </tbody>
              </table>
            </div>
          )}
        </section>
      )}

      {showModules && (
        <section>
          <h2 style={{ color: activeTheme.textPrimary }} className="text-sm font-bold mb-3">
            Authorized Application Modules
          </h2>
          <div
            style={{ gap: `${activeSize.gapPx}px` }}
            className="grid grid-cols-2 sm:grid-cols-3 lg:grid-cols-5"
          >
            {navScreens.map((scr) => (
              <button
                key={scr.key}
                type="button"
                onClick={() => {
                  if (hasActiveTextSelection()) return;
                  onNavigate(scr.key);
                }}
                style={{
                  ...cardStyle,
                  padding: `${activeSize.padPx}px`,
                }}
                className="flex items-center justify-between text-left transition-colors hover:opacity-90"
              >
                <div className="min-w-0">
                  <div className="text-xs font-semibold truncate">{scr.label}</div>
                  <div style={{ color: activeTheme.textMuted }} className="text-[11px] font-mono truncate">
                    {scr.tableName || scr.sheetName}
                  </div>
                </div>
                <ArrowRight style={{ color: activeTheme.textMuted }} className="w-3.5 h-3.5 shrink-0 ml-2" />
              </button>
            ))}
          </div>
        </section>
      )}

      {/* Floating Modal Ticket View (Identification Dossier + Status History + Stacked PDFs) */}
      {selectedTicket && canView('pdf_split') && (
        <div
          ref={dossierRef}
          className="fixed inset-0 z-50 bg-slate-950/70 backdrop-blur-xs flex items-center justify-center p-3 sm:p-5"
          onClick={() => setSelectedTicket(null)}
        >
          <div
            className="w-full max-w-6xl max-h-[92vh] overflow-y-auto rounded-xl shadow-2xl border border-slate-300 bg-white"
            onClick={(e) => e.stopPropagation()}
          >
            <PaperIdentificationDossier
              workbook={workbook}
              selectedQuery={selectedTicket.rawQuery}
              selectedDraft={selectedTicket.rawDraft}
              selectedRequest={selectedTicket.rawRequest}
              currentIndex={selectedTicketIndex}
              totalCount={filteredTickets.length}
              canEditStatus={Boolean(onStatusChange)}
              isAdmin={isAdmin}
              onPrev={handlePrevTicket}
              onNext={handleNextTicket}
              onClose={() => setSelectedTicket(null)}
              onStatusChange={
                onStatusChange
                  ? (rowId, nextStatus, comment, refAZ) =>
                      onStatusChange(selectedTicket.kind, rowId, nextStatus, comment, refAZ)
                  : undefined
              }
              onCommentChange={
                onCommentChange
                  ? (rowId, nextComment) =>
                      onCommentChange(selectedTicket.kind, rowId, nextComment)
                  : undefined
              }
              onEditTicket={onEditTicket}
              onDeleteTicket={onDeleteTicket}
            />
          </div>
        </div>
      )}
    </div>
  );
};
