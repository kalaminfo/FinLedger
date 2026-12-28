import React, { useCallback, useEffect, useMemo, useRef, useState } from 'react';
import {
  Activity,
  AlertTriangle,
  ArrowLeft,
  BarChart3,
  Building2,
  ChevronDown,
  ClipboardCheck,
  ClipboardList,
  Cpu,
  Database,
  Download,
  ExternalLink,
  FileCheck2,
  FilePlus2,
  FileSpreadsheet,
  FolderArchive,
  FolderCheck,
  FolderOpen,
  GitBranch,
  HelpCircle,
  History,
  Landmark,
  LayoutDashboard,
  ListChecks,
  LogOut,
  Menu,
  Palette,
  Pin,
  PinOff,
  Save,
  Search,
  Send,
  Settings2,
  Shield,
  ShieldAlert,
  Tag,
  Tags,
  UserCheck,
  Users,
  X,
} from 'lucide-react';
import { AuthGate } from './components/AuthGate';
import { ClipboardSelectionBar } from './components/ClipboardSelectionBar';
import { DashboardAnalyticsCarousel } from './components/DashboardAnalyticsCarousel';
import { DashboardView } from './components/DashboardView';
import { DraftView } from './components/DraftView';
import { EnterpriseControlViews } from './components/EnterpriseControlViews';
import {
  AnimatedCompanyLogo,
  GroupLogoBadge,
  HelpShowcaseModal,
} from './components/HelpShowcaseModal';
import { AdminCenterView, MasterDataView } from './components/MasterAndAdminViews';
import { MasterCaseLogView } from './components/MasterCaseLogView';
import { PaperIdentificationDossier } from './components/PaperIdentificationDossier';
import { PdfPreviewModal } from './components/PdfControls';
import { NewQueryView, QueryFollowUpView, QuerySearchView } from './components/QueryViews';
import { Reports500View } from './components/Reports500View';
import { NewRequestView, RequestFollowUpView } from './components/RequestViews';
import { SnapshotsVaultView } from './components/SnapshotsVaultView';
import { IdentificationView, SqlConfigView, UnpostedView } from './components/SqlViews';
import {
  ALL_SCREENS,
  type AppBehaviorSettings,
  type BrandConfig,
  type DashboardLayoutStyle,
  type DashboardSizeScale,
  type DatasetSnapshot,
  type DecisionRecord,
  type DetailSQLConfig,
  type DraftRecord,
  type EdiTransactionRecord,
  type ExtractionSummary,
  type FieldSchemaRule,
  type IdentificationRecord,
  type QueryLineRecord,
  type RequestLineRecord,
  type ScenarioMatrixRule,
  type ScreenKey,
  type SlaSettings,
  type StandaloneUserExport,
  type StandaloneViewState,
  type UnpostedRecord,
  type UserAccount,
  type WorkbookData,
} from './types';
import { api } from './utils/api';
import {
  createOrSaveActiveHtmlHandle,
  ensureReadWritePermission,
  getDatedHtmlFileName,
  pickActiveHtmlFile,
  pickLocalFolder,
  restorePersistedHandles,
  saveHtmlFileToLocalFolder,
  saveWorkbookToLocalFolder,
  supportsFileSystemAccess,
  writeDatedHtmlToActiveHandle,
  writeHtmlDirectToHandle,
  type LocalFolderHandle,
} from './utils/localFolderSync';
import { buildStandaloneHtmlSnapshot } from './utils/standaloneHtmlExport';
import {
  DASHBOARD_THEMES_30,
  LAYOUT_STYLES,
  resolveSizeConfig,
  resolveThemePreset,
  SIZE_SCALES,
} from './utils/themes30';

const SCREEN_ICONS: Record<ScreenKey, React.ComponentType<{ className?: string }>> = {
  dashboard: LayoutDashboard,
  executive_analytics: BarChart3,
  priorities_alerts: ShieldAlert,
  decision_center: AlertTriangle,
  draft: FilePlus2,
  approvals_center: ClipboardCheck,
  finance_hub: Landmark,
  edi_monitoring: Activity,
  erp_integration: Cpu,
  workflow_diagrams: GitBranch,
  unposted: Database,
  identification_ie: FileSpreadsheet,
  identification_uk: FileSpreadsheet,
  identification_efs: FileSpreadsheet,
  new_query: ClipboardList,
  query_followup: ListChecks,
  query_search: Search,
  master_log: History,
  new_request: Send,
  request_followup: ListChecks,
  reports_500: BarChart3,
  documents_vault: FolderArchive,
  audit_trail: History,
  suppliers: Building2,
  companies: Building2,
  responsible: UserCheck,
  teams: Users,
  charge_types: Tag,
  query_types: Tags,
  statuses: Settings2,
  sql_config: Database,
  admin: Shield,
};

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

export default function App() {
  const [user, setUser] = useState<UserAccount | null>(null);
  const [workbook, setWorkbook] = useState<WorkbookData | null>(null);
  const [standaloneUsers, setStandaloneUsers] = useState<StandaloneUserExport[]>([]);
  const [activeScreen, setActiveScreen] = useState<ScreenKey>('dashboard');
  const [loadingWb, setLoadingWb] = useState(false);
  const [loadError, setLoadError] = useState('');

  const [menuOpen, setMenuOpen] = useState(false);
  const [menuPinned, setMenuPinned] = useState(false);

  const [localFolder, setLocalFolder] = useState<LocalFolderHandle | null>(null);
  const [activeHtmlHandle, setActiveHtmlHandle] = useState<FileSystemFileHandle | null>(null);
  const [folderNotice, setFolderNotice] = useState('');

  const [pdfPreview, setPdfPreview] = useState<{
    title: string;
    directPath: string;
    pdfId?: string;
  } | null>(null);
  const [showHelp, setShowHelp] = useState(false);

  const [headerSearch, setHeaderSearch] = useState('');
  const [headerSearchOpen, setHeaderSearchOpen] = useState(false);
  const headerSearchInputRef = useRef<HTMLInputElement>(null);
  const headerSearchWrapRef = useRef<HTMLDivElement>(null);

  // Ticket Total View Modal triggered from Header Search click (shows complete PaperIdentificationDossier)
  const [totalViewTarget, setTotalViewTarget] = useState<{
    kind: 'query' | 'draft' | 'request';
    id: string;
    initialLineId?: string;
    initialShowAllLines?: boolean;
  } | null>(null);
  const [focusedRecordId, setFocusedRecordId] = useState<{
    screen: ScreenKey;
    id: string;
  } | null>(null);
  const [resetToken, setResetToken] = useState(0);
  const [pendingDashFilter, setPendingDashFilter] = useState<{
    dimension: 'status' | 'company' | 'supplier' | 'responsable' | 'typeQuery' | 'kind';
    value: string;
    nonce: number;
  } | null>(null);

  // Top Header 30-Design Selector state + Viewport-Clamped Fixed Positioning
  const initialAppearance = useMemo(() => loadSavedAppearance(), []);
  const [themeId, setThemeId] = useState<string>(initialAppearance.themeId);
  const [sizeScale, setSizeScale] = useState<DashboardSizeScale>(initialAppearance.sizeScale);
  const [layoutStyle, setLayoutStyle] = useState<DashboardLayoutStyle>(initialAppearance.layoutStyle);
  const [themeMenuOpen, setThemeMenuOpen] = useState(false);
  const [themeSearch, setThemeSearch] = useState('');
  const [themePopoverPos, setThemePopoverPos] = useState<{ top: number; left: number; width: number }>({
    top: 56,
    left: 12,
    width: 384,
  });
  const themeMenuRef = useRef<HTMLDivElement>(null);
  const themeBtnRef = useRef<HTMLButtonElement>(null);

  // Legacy single-file external drop disabled in favor of Dashboard Document Basket

  const [dashboardViewState, setDashboardViewState] = useState<
    Pick<
      StandaloneViewState,
      'viewMode' | 'activeDimension' | 'selectedViewItem' | 'themeId' | 'sizeScale' | 'layoutStyle'
    >
  >({
    viewMode: 'cards',
    activeDimension: 'company',
    selectedViewItem: '',
    themeId: initialAppearance.themeId,
    sizeScale: initialAppearance.sizeScale,
    layoutStyle: initialAppearance.layoutStyle,
  });

  const activeTheme = useMemo(() => resolveThemePreset(themeId), [themeId]);
  const activeSize = useMemo(() => resolveSizeConfig(sizeScale), [sizeScale]);

  const filteredThemePresets = useMemo(() => {
    const q = themeSearch.trim().toLowerCase();
    if (!q) return DASHBOARD_THEMES_30;
    return DASHBOARD_THEMES_30.filter(
      (t) =>
        t.name.toLowerCase().includes(q) ||
        t.category.toLowerCase().includes(q) ||
        t.defaultLayout.toLowerCase().includes(q)
    );
  }, [themeSearch]);

  useEffect(() => {
    try {
      localStorage.setItem(
        THEME_STORAGE_KEY,
        JSON.stringify({ themeId, sizeScale, layoutStyle })
      );
    } catch {
      // Ignore storage error
    }
    setDashboardViewState((prev) => ({ ...prev, themeId, sizeScale, layoutStyle }));
  }, [themeId, sizeScale, layoutStyle]);

  const updateThemePopoverCoords = useCallback(() => {
    const btn = themeBtnRef.current;
    if (!btn) return;
    const rect = btn.getBoundingClientRect();
    const vw = window.innerWidth || 1024;
    const vh = window.innerHeight || 768;
    const width = Math.min(384, vw - 16);
    const desiredLeft = rect.right - width;
    const left = Math.max(8, Math.min(desiredLeft, vw - width - 8));
    const top = Math.max(8, Math.min(rect.bottom + 6, Math.max(8, vh - 420)));
    setThemePopoverPos({ top, left, width });
  }, []);

  useEffect(() => {
    if (!themeMenuOpen) return;
    updateThemePopoverCoords();
    window.addEventListener('resize', updateThemePopoverCoords);
    window.addEventListener('scroll', updateThemePopoverCoords, true);
    return () => {
      window.removeEventListener('resize', updateThemePopoverCoords);
      window.removeEventListener('scroll', updateThemePopoverCoords, true);
    };
  }, [themeMenuOpen, updateThemePopoverCoords]);

  const selectThemePreset = (presetId: string) => {
    const found = resolveThemePreset(presetId);
    setThemeId(found.id);
    setSizeScale(found.defaultSize);
    setLayoutStyle(found.defaultLayout);
  };

  const handleChangeScreen = useCallback((next: ScreenKey) => {
    setHeaderSearch('');
    setHeaderSearchOpen(false);
    setTotalViewTarget(null);
    setPdfPreview(null);
    setFocusedRecordId(null);
    setThemeMenuOpen(false);
    setResetToken((n) => n + 1);
    setActiveScreen(next);
    setMenuOpen(false);
  }, []);

  const handleReturnToDashboard = useCallback(() => {
    handleChangeScreen('dashboard');
  }, [handleChangeScreen]);

  const isAdmin = user?.role === 'admin';
  const canHelpShowcase =
    Boolean(isAdmin) || !user?.viewPermissions || user.viewPermissions.includes('help_showcase');

  // Automatically clear the top "Filter active view" box whenever switching screens
  useEffect(() => {
    setHeaderSearch('');
    setHeaderSearchOpen(false);
  }, [activeScreen]);

  useEffect(() => {
    const onKeyDown = (e: KeyboardEvent) => {
      if ((e.ctrlKey || e.metaKey) && e.key.toLowerCase() === 'k') {
        e.preventDefault();
        headerSearchInputRef.current?.focus();
        setHeaderSearchOpen(true);
      } else if (e.key === 'Escape') {
        setHeaderSearchOpen(false);
        setThemeMenuOpen(false);
        setTotalViewTarget(null);
      }
    };
    const onDocDown = (e: MouseEvent) => {
      if (headerSearchWrapRef.current && !headerSearchWrapRef.current.contains(e.target as Node)) {
        setHeaderSearchOpen(false);
      }
      if (themeMenuRef.current && !themeMenuRef.current.contains(e.target as Node)) {
        setThemeMenuOpen(false);
      }
    };
    window.addEventListener('keydown', onKeyDown);
    document.addEventListener('mousedown', onDocDown);
    return () => {
      window.removeEventListener('keydown', onKeyDown);
      document.removeEventListener('mousedown', onDocDown);
    };
  }, []);

  const permittedScreens = useMemo(() => {
    if (!user) return [];
    if (user.role === 'admin') return ALL_SCREENS;
    return ALL_SCREENS.filter(
      (s) =>
        s.key !== 'reports_500' &&
        (user.permissions.includes(s.key) ||
          (s.key === 'executive_analytics' && user.permissions.includes('dashboard')))
    );
  }, [user]);

  const headerSearchResults = useMemo(() => {
    const q = headerSearch.trim().toLowerCase();
    if (!q || !workbook) return [];
    const results: {
      id: string;
      badge: string;
      ref: string;
      title: string;
      subtitle: string;
      statusLabel?: string;
      target: ScreenKey;
      totalViewItem?: { kind: 'query' | 'draft' | 'request'; id: string; initialLineId?: string; initialShowAllLines?: boolean };
      pdfTitle?: string;
      pdfPath?: string;
      pdfId?: string;
    }[] = [];

    for (const r of workbook.queries) {
      if (
        `${r.idQuery} ${r.supplier} ${r.company} ${r.nInvoice} ${r.jobNumber} ${r.responsable} ${r.typeQuery} ${r.comment || ''} ${r.statut} ${r.pdfFileName || ''} ${r.browseLinkPdf || ''} ${r.refAZ || ''}`
          .toLowerCase()
          .includes(q)
      ) {
        results.push({
          id: `q-${r.id}`,
          badge: 'Query',
          ref: r.idQuery,
          title: `${r.supplier} · Inv ${r.nInvoice || '—'}`,
          subtitle: `${r.company} · ${r.dateInvoice || r.dateHourQuery.slice(0, 10)} · Amt ${Number(r.amount || 0).toFixed(2)} · Diff ${Number(r.differenceAmount || 0).toFixed(2)}${r.pdfFileName ? ` · ${r.pdfFileName}` : ''}`,
          statusLabel: r.statut,
          target: 'query_followup',
          totalViewItem: { kind: 'query', id: r.id, initialLineId: r.id, initialShowAllLines: true },
          pdfTitle: `${r.idQuery} · ${r.nInvoice}`,
          pdfPath: r.browseLinkPdf,
          pdfId: r.pdfId,
        });
      }
      if (results.length >= 18) break;
    }

    for (const r of workbook.requests || []) {
      if (results.length >= 18) break;
      if (
        `${r.idRequest} ${r.supplier} ${r.company} ${r.nInvoice} ${r.jobNumber} ${r.responsable} ${r.typeRequest} ${r.comment || ''} ${r.statut} ${r.pdfFileName || ''} ${r.browseLinkPdf || ''} ${r.refAZ || ''}`
          .toLowerCase()
          .includes(q)
      ) {
        results.push({
          id: `req-${r.id}`,
          badge: 'Request',
          ref: r.idRequest,
          title: `${r.supplier} · Inv ${r.nInvoice || '—'}`,
          subtitle: `${r.company} · ${r.dateInvoice || r.dateHourRequest.slice(0, 10)} · Amt ${Number(r.amount || 0).toFixed(2)}${r.pdfFileName ? ` · ${r.pdfFileName}` : ''}`,
          statusLabel: r.statut,
          target: 'request_followup',
          totalViewItem: { kind: 'request', id: r.id, initialLineId: r.id, initialShowAllLines: true },
          pdfTitle: `${r.idRequest} · ${r.nInvoice}`,
          pdfPath: r.browseLinkPdf,
          pdfId: r.pdfId,
        });
      }
    }

    for (const d of workbook.drafts) {
      if (results.length >= 18) break;
      if (
        `${d.refAZ} ${d.supplier} ${d.company} ${d.invoiceCreditNo} ${d.jobNumber || ''} ${d.statut || ''} ${d.comment || ''} ${d.pdfFileName || ''} ${d.directLink} ${d.createdBy}`
          .toLowerCase()
          .includes(q)
      ) {
        results.push({
          id: `d-${d.id}`,
          badge: 'Draft',
          ref: d.refAZ,
          title: `${d.supplier} · Inv ${d.invoiceCreditNo || '—'}`,
          subtitle: `${d.company} · ${d.createdAt.slice(0, 10)} · Amt ${Number(d.amount || 0).toFixed(2)}${d.pdfFileName ? ` · ${d.pdfFileName}` : ''}`,
          statusLabel: d.statut || 'New',
          target: 'draft',
          totalViewItem: { kind: 'draft', id: d.id, initialLineId: d.id, initialShowAllLines: true },
          pdfTitle: `Draft ${d.refAZ} · ${d.invoiceCreditNo}`,
          pdfPath: d.directLink,
          pdfId: d.pdfId,
        });
      }
    }

    const idGroups: [string, ScreenKey, IdentificationRecord[]][] = [
      ['IE', 'identification_ie', workbook.identificationIE],
      ['UK', 'identification_uk', workbook.identificationUK],
      ['EFS', 'identification_efs', workbook.identificationEFS],
    ];
    for (const [label, target, rows] of idGroups) {
      for (const r of rows) {
        if (results.length >= 18) break;
        if (
          `${r.OurReference} ${r.TheirReference} ${r.Name} ${r.QueryN} ${r.JobNumber} ${r.Statut}`
            .toLowerCase()
            .includes(q)
        ) {
          results.push({
            id: `${label}-${r.id}`,
            badge: `ID ${label}`,
            ref: r.OurReference,
            title: r.Name,
            subtitle: `${r.CompanyCode} · ${r.TheirReference} · ${r.Statut || 'Pending'}`,
            target,
          });
        }
      }
    }
    return results.slice(0, 14);
  }, [headerSearch, workbook]);

  const activeTotalViewData = useMemo(() => {
    if (!totalViewTarget || !workbook) return null;
    if (totalViewTarget.kind === 'query') {
      const row = workbook.queries.find((q) => q.id === totalViewTarget.id) || null;
      return row ? { query: row } : null;
    }
    if (totalViewTarget.kind === 'request') {
      const row = (workbook.requests || []).find((r) => r.id === totalViewTarget.id) || null;
      return row ? { request: row } : null;
    }
    const row = workbook.drafts.find((d) => d.id === totalViewTarget.id) || null;
    return row ? { draft: row } : null;
  }, [totalViewTarget, workbook]);

  const fetchWorkbook = useCallback(async () => {
    setLoadingWb(true);
    setLoadError('');
    try {
      const res = await api.request<{ workbook: WorkbookData }>('/api/workbook');
      setWorkbook(res.workbook);
    } catch (err) {
      setLoadError(err instanceof Error ? err.message : 'Unable to load workbook data.');
    } finally {
      setLoadingWb(false);
    }
  }, []);

  useEffect(() => {
    let active = true;
    void restorePersistedHandles().then(({ folder, activeHtmlHandle: restoredHtml }) => {
      if (!active) return;
      if (folder) setLocalFolder(folder);
      if (restoredHtml) setActiveHtmlHandle(restoredHtml);
    });
    return () => {
      active = false;
    };
  }, []);

  const fetchStandaloneUsers = useCallback(async () => {
    try {
      const res = await api.request<{ users: StandaloneUserExport[] }>('/api/admin/standalone-users');
      if (Array.isArray(res.users)) {
        setStandaloneUsers(res.users.slice(0, 5));
      }
    } catch {
      // Non-admin or unavailable
    }
  }, []);

  const handleAuthenticated = useCallback(
    (token: string, authedUser: UserAccount) => {
      api.setToken(token);
      setUser(authedUser);
      const allowedKeys =
        authedUser.role === 'admin'
          ? ALL_SCREENS.map((s) => s.key)
          : authedUser.permissions;
      setActiveScreen(allowedKeys.includes('dashboard') ? 'dashboard' : allowedKeys[0] || 'dashboard');
      void fetchWorkbook();
      if (authedUser.role === 'admin') {
        void fetchStandaloneUsers();
      } else {
        setStandaloneUsers([]);
      }
    },
    [fetchWorkbook, fetchStandaloneUsers]
  );

  useEffect(() => {
    if (isAdmin && localFolder && workbook) {
      void saveWorkbookToLocalFolder(localFolder, workbook, false).catch(() => {});
    }
  }, [isAdmin, localFolder, workbook]);

  useEffect(() => {
    if (!isAdmin || !workbook) return;
    const timer = window.setTimeout(() => {
      const datedName = getDatedHtmlFileName();
      const html = buildStandaloneHtmlSnapshot(
        workbook,
        {
          activeScreen,
          ...dashboardViewState,
        },
        standaloneUsers
      );

      void api
        .request<{ ok: boolean; fileName: string }>('/api/admin/save-html-direct', {
          method: 'POST',
          body: JSON.stringify({ html, fileName: datedName }),
        })
        .catch(() => {});

      void (async () => {
        try {
          if (activeHtmlHandle && (await ensureReadWritePermission(activeHtmlHandle, false))) {
            const name = await writeHtmlDirectToHandle(activeHtmlHandle, html, false);
            setFolderNotice(`Auto-saved in place: ${name}`);
            return;
          }
          if (localFolder && (await ensureReadWritePermission(localFolder.dirHandle, false))) {
            const saved = await saveHtmlFileToLocalFolder(
              localFolder,
              datedName,
              html,
              false
            );
            setFolderNotice(`Auto-saved in place: ${saved}`);
          }
        } catch {
          // Silent background sync skip
        }
      })();
    }, 350);

    return () => window.clearTimeout(timer);
  }, [isAdmin, workbook, standaloneUsers, activeScreen, dashboardViewState, activeHtmlHandle, localFolder]);

  const handleBindLocalFolder = async () => {
    if (!isAdmin) return;
    setFolderNotice('');
    try {
      const folder = await pickLocalFolder();
      setLocalFolder(folder);
      if (folder.activeHtmlHandle) {
        setActiveHtmlHandle(folder.activeHtmlHandle);
      }
      if (workbook) {
        const datedName = getDatedHtmlFileName();
        const pathSaved = await saveWorkbookToLocalFolder(folder, workbook, true);
        const html = buildStandaloneHtmlSnapshot(
          workbook,
          {
            activeScreen,
            ...dashboardViewState,
          },
          standaloneUsers
        );
        await saveHtmlFileToLocalFolder(folder, datedName, html, true);
        setFolderNotice(`Linked & synced: ${pathSaved} (${datedName})`);
      }
    } catch (err) {
      setFolderNotice(err instanceof Error ? err.message : 'Folder binding cancelled.');
    }
  };

  const handleBindActiveHtml = async () => {
    if (!isAdmin) return;
    setFolderNotice('');
    try {
      const handle = await pickActiveHtmlFile();
      setActiveHtmlHandle(handle);
      if (workbook) {
        const html = buildStandaloneHtmlSnapshot(
          workbook,
          {
            activeScreen,
            ...dashboardViewState,
          },
          standaloneUsers
        );
        await writeHtmlDirectToHandle(handle, html, true);
      }
      setFolderNotice(`Active HTML Linked & Synced: ${handle.name}`);
    } catch (err) {
      setFolderNotice(err instanceof Error ? err.message : 'HTML file selection cancelled.');
    }
  };

  const handleSaveDirectHtml = async () => {
    if (!workbook || !isAdmin) return;
    setFolderNotice('');
    const datedName = getDatedHtmlFileName();
    const html = buildStandaloneHtmlSnapshot(
      workbook,
      {
        activeScreen,
        ...dashboardViewState,
      },
      standaloneUsers
    );

    let serverSaved = false;
    try {
      await api.request<{ ok: boolean; savedPath: string }>('/api/admin/save-html-direct', {
        method: 'POST',
        body: JSON.stringify({ html, fileName: datedName }),
      });
      serverSaved = true;
    } catch {
      serverSaved = false;
    }

    try {
      if (localFolder) {
        const savedPath = await saveHtmlFileToLocalFolder(
          localFolder,
          datedName,
          html,
          true
        );
        try {
          const resolved = await localFolder.dirHandle.getFileHandle(datedName, {
            create: false,
          });
          setActiveHtmlHandle(resolved);
        } catch {
          // Ignore
        }
        setFolderNotice(`Saved in active folder: ${savedPath}`);
        return;
      }
      if (activeHtmlHandle) {
        const savedName = await writeDatedHtmlToActiveHandle(activeHtmlHandle, datedName, html);
        setFolderNotice(`Saved directly in place: ${savedName}`);
        return;
      }
      const inIframe = typeof window !== 'undefined' && window.self !== window.top;
      if (!inIframe && 'showSaveFilePicker' in window) {
        const chosenHandle = await createOrSaveActiveHtmlHandle(datedName);
        setActiveHtmlHandle(chosenHandle);
        const savedName = await writeHtmlDirectToHandle(chosenHandle, html, true);
        setFolderNotice(`Saved directly in place: ${savedName}`);
        return;
      }
    } catch (err) {
      if (err instanceof Error && err.name === 'AbortError') {
        if (serverSaved) {
          setFolderNotice(`Updated workspace ${datedName}.`);
        }
        return;
      }
    }

    const blob = new Blob([html], { type: 'text/html;charset=utf-8' });
    const url = URL.createObjectURL(blob);
    const a = document.createElement('a');
    a.href = url;
    a.download = datedName;
    document.body.appendChild(a);
    a.click();
    document.body.removeChild(a);
    window.setTimeout(() => URL.revokeObjectURL(url), 1000);
    setFolderNotice(
      serverSaved
        ? `Saved ${datedName} in workspace & downloaded portable copy.`
        : `Saved ${datedName}.`
    );
  };

  const handleDownloadProjectZip = async () => {
    if (!isAdmin) return;
    setFolderNotice('');
    try {
      const token = api.getToken();
      const res = await fetch(api.resolveUrl('/api/export/zip'), {
        headers: token ? { Authorization: `Bearer ${token}` } : {},
      });
      if (!res.ok) {
        throw new Error('Failed to export project ZIP.');
      }
      const blob = await res.blob();
      const url = URL.createObjectURL(blob);
      const a = document.createElement('a');
      a.href = url;
      a.download = 'FinLedger_Full_Project.zip';
      document.body.appendChild(a);
      a.click();
      document.body.removeChild(a);
      URL.revokeObjectURL(url);
    } catch (err) {
      setFolderNotice(err instanceof Error ? err.message : 'ZIP export failed.');
    }
  };

  const handleEditTicket = useCallback(
    async (docType: 'Query' | 'Draft' | 'Request', rowId: string, patch: Record<string, unknown>) => {
      if (docType === 'Query') {
        const res = await api.request<{ row: QueryLineRecord }>(`/api/queries/${rowId}`, {
          method: 'PATCH',
          body: JSON.stringify(patch),
        });
        setWorkbook((prev) =>
          prev
            ? { ...prev, queries: prev.queries.map((q) => (q.id === res.row.id ? res.row : q)) }
            : prev
        );
      } else if (docType === 'Request') {
        const res = await api.request<{ row: RequestLineRecord }>(`/api/requests/${rowId}`, {
          method: 'PATCH',
          body: JSON.stringify(patch),
        });
        setWorkbook((prev) =>
          prev
            ? {
                ...prev,
                requests: (prev.requests || []).map((r) => (r.id === res.row.id ? res.row : r)),
              }
            : prev
        );
      } else {
        const res = await api.request<{ draft: DraftRecord }>(`/api/drafts/${rowId}`, {
          method: 'PATCH',
          body: JSON.stringify(patch),
        });
        setWorkbook((prev) =>
          prev
            ? { ...prev, drafts: prev.drafts.map((d) => (d.id === res.draft.id ? res.draft : d)) }
            : prev
        );
      }
    },
    []
  );

  const handleDeleteTicket = useCallback(
    async (docType: 'Query' | 'Draft' | 'Request', rowId: string) => {
      const endpoint =
        docType === 'Query'
          ? `/api/queries/${rowId}`
          : docType === 'Request'
            ? `/api/requests/${rowId}`
            : `/api/drafts/${rowId}`;
      const res = await api.request<{ ok: boolean; id: string; basketFiles?: WorkbookData['basketFiles'] }>(
        endpoint,
        { method: 'DELETE' }
      );
      setWorkbook((prev) => {
        if (!prev) return prev;
        const nextBasket = Array.isArray(res.basketFiles) ? res.basketFiles : prev.basketFiles;
        if (docType === 'Query') {
          return {
            ...prev,
            queries: prev.queries.filter((q) => q.id !== rowId),
            basketFiles: nextBasket,
          };
        }
        if (docType === 'Request') {
          return {
            ...prev,
            requests: (prev.requests || []).filter((r) => r.id !== rowId),
            basketFiles: nextBasket,
          };
        }
        return {
          ...prev,
          drafts: prev.drafts.filter((d) => d.id !== rowId),
          basketFiles: nextBasket,
        };
      });
      setFolderNotice(`${docType} deleted. Attached PDF/file has been restored to the Document Basket.`);
    },
    []
  );

  const handleTicketStatusChange = useCallback(
    async (
      docType: 'Query' | 'Draft' | 'Request',
      rowId: string,
      nextStatus: string,
      comment?: string,
      refAZ?: string
    ) => {
      if (docType === 'Query') {
        const res = await api.request<{ row: QueryLineRecord }>(`/api/queries/${rowId}/status`, {
          method: 'PATCH',
          body: JSON.stringify({
            statut: nextStatus,
            ...(comment !== undefined ? { comment } : {}),
            ...(refAZ !== undefined ? { refAZ } : {}),
          }),
        });
        setWorkbook((prev) =>
          prev ? { ...prev, queries: prev.queries.map((q) => (q.id === res.row.id ? res.row : q)) } : prev
        );
      } else if (docType === 'Request') {
        const res = await api.request<{ row: RequestLineRecord }>(`/api/requests/${rowId}/status`, {
          method: 'PATCH',
          body: JSON.stringify({
            statut: nextStatus,
            ...(comment !== undefined ? { comment } : {}),
            ...(refAZ !== undefined ? { refAZ } : {}),
          }),
        });
        setWorkbook((prev) =>
          prev
            ? { ...prev, requests: (prev.requests || []).map((r) => (r.id === res.row.id ? res.row : r)) }
            : prev
        );
      } else {
        const res = await api.request<{ draft: DraftRecord }>(`/api/drafts/${rowId}/status`, {
          method: 'PATCH',
          body: JSON.stringify({
            statut: nextStatus,
            ...(comment !== undefined ? { comment } : {}),
            ...(refAZ !== undefined ? { refAZ } : {}),
          }),
        });
        setWorkbook((prev) =>
          prev ? { ...prev, drafts: prev.drafts.map((d) => (d.id === res.draft.id ? res.draft : d)) } : prev
        );
      }
    },
    []
  );

  const handleTicketCommentChange = useCallback(
    async (docType: 'Query' | 'Draft' | 'Request', rowId: string, nextComment: string) => {
      if (docType === 'Query') {
        const res = await api.request<{ row: QueryLineRecord }>(`/api/queries/${rowId}/comment`, {
          method: 'PATCH',
          body: JSON.stringify({ comment: nextComment }),
        });
        setWorkbook((prev) =>
          prev ? { ...prev, queries: prev.queries.map((q) => (q.id === res.row.id ? res.row : q)) } : prev
        );
      } else if (docType === 'Request') {
        const res = await api.request<{ row: RequestLineRecord }>(`/api/requests/${rowId}/comment`, {
          method: 'PATCH',
          body: JSON.stringify({ comment: nextComment }),
        });
        setWorkbook((prev) =>
          prev
            ? { ...prev, requests: (prev.requests || []).map((r) => (r.id === res.row.id ? res.row : r)) }
            : prev
        );
      } else {
        const res = await api.request<{ draft: DraftRecord }>(`/api/drafts/${rowId}/comment`, {
          method: 'PATCH',
          body: JSON.stringify({ comment: nextComment }),
        });
        setWorkbook((prev) =>
          prev ? { ...prev, drafts: prev.drafts.map((d) => (d.id === res.draft.id ? res.draft : d)) } : prev
        );
      }
    },
    []
  );

  const handleLogout = () => {
    api.setToken(null);
    setUser(null);
    setWorkbook(null);
    setStandaloneUsers([]);
  };

  if (!user) {
    return (
      <>
        <AuthGate onAuthenticated={handleAuthenticated} />
        <ClipboardSelectionBar />
      </>
    );
  }

  const activeDef = ALL_SCREENS.find((s) => s.key === activeScreen) || ALL_SCREENS[0];
  const groups = [
    'Overview',
    'Operations',
    'Finance & Control',
    'EDI & Workflows',
    'SQL & Dispatch',
    'Queries',
    'Requests',
    'Reports & Vault',
    'Master Data',
    'System',
  ] as const;
  const sidebarVisible = menuPinned || menuOpen;

  return (
    <div className="min-h-screen bg-slate-100 flex text-slate-900 overflow-x-clip">
      {/* Page-wide single-file drop overlay replaced by Dashboard Document Basket */}

      {/* Slim Proximity Hover Sensor Rail on Left Edge */}
      <div
        onMouseEnter={() => setMenuOpen(true)}
        className="fixed inset-y-0 left-0 w-3.5 z-40 bg-slate-950 hover:bg-blue-900 transition-colors cursor-pointer flex items-center justify-center"
        title="Move cursor near left edge to open navigation menu"
      >
        <div className="w-0.5 h-12 bg-slate-500 rounded-full" />
      </div>

      {/* Auto-Hide Proximity Navigation Drawer */}
      <aside
        onMouseEnter={() => setMenuOpen(true)}
        onMouseLeave={() => {
          if (!menuPinned) setMenuOpen(false);
        }}
        className={`fixed inset-y-0 left-0 z-50 w-64 bg-slate-950 text-slate-200 flex flex-col border-r border-slate-800 shadow-2xl transition-transform duration-200 ease-out ${
          sidebarVisible ? 'translate-x-0' : '-translate-x-full'
        }`}
      >
        <div className="px-4 py-3.5 border-b border-slate-800 space-y-2.5">
          {workbook?.brandConfig && (
            <div className="pb-2 border-b border-slate-800/80">
              <GroupLogoBadge brand={workbook.brandConfig} darkBg compact />
            </div>
          )}
          <div className="flex items-center justify-between gap-2">
            <div className="min-w-0">
              <div className="text-sm font-bold text-white tracking-tight truncate">FinLedger Suite</div>
              <div className="text-[11px] text-slate-400 mt-0.5 truncate">
                {user.displayName} · <span className="uppercase font-semibold text-blue-400">{user.role}</span>
              </div>
            </div>
            <button
              type="button"
              onClick={() => setMenuPinned((p) => !p)}
              className={`p-1.5 rounded transition-colors ${
                menuPinned ? 'bg-blue-800 text-white' : 'text-slate-400 hover:text-white hover:bg-slate-800'
              }`}
              title={menuPinned ? 'Unpin (Auto-hide menu)' : 'Pin menu open'}
            >
              {menuPinned ? <PinOff className="w-3.5 h-3.5" /> : <Pin className="w-3.5 h-3.5" />}
            </button>
          </div>
        </div>

        <nav className="flex-1 overflow-y-auto px-3 py-3 space-y-4">
          {groups.map((grp) => {
            const items = permittedScreens.filter((s) => s.group === grp);
            if (items.length === 0) return null;
            return (
              <div key={grp}>
                <div className="px-2.5 mb-1 text-[11px] font-semibold text-slate-500">
                  {grp}
                </div>
                <div className="space-y-0.5">
                  {items.map((item) => {
                    const Icon = SCREEN_ICONS[item.key];
                    const isActive = activeScreen === item.key;
                    return (
                      <button
                        key={item.key}
                        type="button"
                        onClick={() => {
                          handleChangeScreen(item.key);
                          if (!menuPinned) setMenuOpen(false);
                        }}
                        className={`w-full flex items-center justify-between gap-2 px-2.5 py-1.5 rounded-md text-xs font-medium transition-colors text-left ${
                          isActive
                            ? 'bg-blue-800 text-white font-semibold'
                            : 'text-slate-300 hover:bg-slate-900 hover:text-white'
                        }`}
                      >
                        <span className="flex items-center gap-2 min-w-0">
                          <Icon className="w-3.5 h-3.5 shrink-0" />
                          <span className="truncate">{item.label}</span>
                        </span>
                        {item.tableName && (
                          <span className="text-[10px] font-mono text-slate-400 shrink-0">
                            {item.tableName}
                          </span>
                        )}
                      </button>
                    );
                  })}
                </div>
              </div>
            );
          })}
        </nav>

        <div className="p-3 border-t border-slate-800 space-y-1.5">
          {isAdmin && supportsFileSystemAccess() && (
            <>
              <button
                type="button"
                onClick={() => void handleBindLocalFolder()}
                className={`w-full px-3 py-1.5 rounded-md text-xs font-medium flex items-center gap-2 transition-colors ${
                  localFolder
                    ? 'bg-emerald-950/60 text-emerald-300 border border-emerald-800'
                    : 'bg-slate-900 hover:bg-slate-800 text-slate-300 border border-slate-800'
                }`}
              >
                {localFolder ? <FolderCheck className="w-3.5 h-3.5 shrink-0" /> : <FolderOpen className="w-3.5 h-3.5 shrink-0" />}
                <span className="truncate">
                  {localFolder ? `Folder: ${localFolder.name}` : 'Link Local Folder (Admin)'}
                </span>
              </button>
              <button
                type="button"
                onClick={() => void handleBindActiveHtml()}
                className={`w-full px-3 py-1.5 rounded-md text-xs font-medium flex items-center gap-2 transition-colors ${
                  activeHtmlHandle
                    ? 'bg-blue-950 text-blue-200 border border-blue-800'
                    : 'bg-slate-900 hover:bg-slate-800 text-slate-300 border border-slate-800'
                }`}
              >
                <FileCheck2 className="w-3.5 h-3.5 shrink-0" />
                <span className="truncate">
                  {activeHtmlHandle ? `HTML: ${activeHtmlHandle.name}` : 'Bind Active HTML File'}
                </span>
              </button>
            </>
          )}
          <button
            type="button"
            onClick={handleLogout}
            className="w-full px-3 py-1.5 rounded-md text-xs font-medium text-slate-300 hover:text-white hover:bg-slate-900 flex items-center gap-2"
          >
            <LogOut className="w-3.5 h-3.5 shrink-0" />
            <span>Sign Out</span>
          </button>
        </div>
      </aside>

      {/* Main Content Area */}
      <div className={`flex-1 min-w-0 flex flex-col transition-all duration-200 pt-[54px] ${menuPinned ? 'pl-64' : 'pl-3.5'}`}>
        <header className={`fixed top-0 right-0 z-40 bg-white border-b border-slate-200 px-3.5 py-2 flex items-center justify-between gap-2.5 flex-wrap shadow-xs transition-all duration-200 ${menuPinned ? 'left-64' : 'left-3.5'}`}>
          {/* Far Left: Menu Trigger + Original Logo Small Left across ALL Pages + Screen Title */}
          <div className="flex items-center gap-2.5 min-w-0">
            <button
              type="button"
              onMouseEnter={() => setMenuOpen(true)}
              onClick={() => setMenuOpen((v) => !v)}
              className="p-1.5 rounded-md border border-slate-300 bg-slate-50 hover:bg-slate-100 text-slate-700 shrink-0"
              title="Move near left edge or click to open menu"
            >
              <Menu className="w-4 h-4" />
            </button>

            {workbook?.brandConfig && (
              <div className="flex items-center gap-2 pr-2 border-r border-slate-200 shrink-0">
                <GroupLogoBadge brand={workbook.brandConfig} compact />
                <div className="hidden sm:block">
                  <AnimatedCompanyLogo brand={workbook.brandConfig} size="sm" />
                </div>
              </div>
            )}

            <div className="min-w-0">
              <div className="flex items-center gap-1.5 text-[10px] text-slate-500">
                <span className="truncate">{activeDef.sheetName}</span>
                {activeDef.tableName && (
                  <>
                    <span aria-hidden="true">·</span>
                    <span className="font-mono text-blue-900 font-semibold">{activeDef.tableName}</span>
                  </>
                )}
              </div>
              <h1 className="text-xs font-bold text-slate-900 truncate">{activeDef.label}</h1>
            </div>
          </div>

          {/* Middle: Direct-Filtering Search Bar + Quick Action Buttons (New Draft, New Query, New Request) */}
          <div className="flex items-center gap-1.5 flex-1 max-w-2xl min-w-[220px]">
            <div ref={headerSearchWrapRef} className="relative flex-1 min-w-0">
              <Search className="w-3.5 h-3.5 text-slate-400 absolute left-2.5 top-1/2 -translate-y-1/2 pointer-events-none" />
              <input
                ref={headerSearchInputRef}
                type="text"
                value={headerSearch}
                onFocus={() => setHeaderSearchOpen(true)}
                onChange={(e) => {
                  setHeaderSearch(e.target.value);
                  setHeaderSearchOpen(true);
                }}
                onKeyDown={(e) => {
                  if (e.key === 'Enter' && headerSearch.trim()) {
                    const first = headerSearchResults[0];
                    if (first) {
                      e.preventDefault();
                      if (first.totalViewItem) {
                        setTotalViewTarget(first.totalViewItem);
                      } else {
                        setActiveScreen(first.target);
                      }
                      setHeaderSearch('');
                      setHeaderSearchOpen(false);
                    }
                  }
                }}
                placeholder="Filter active view & search Q, R, D, RefAZ, invoice, job... (Ctrl+K)"
                className="w-full pl-8 pr-7 py-1 text-xs bg-slate-50 border border-slate-300 rounded-md text-slate-900 focus:bg-white focus:outline-none focus:ring-2 focus:ring-blue-700"
              />
              {headerSearch && (
                <button
                  type="button"
                  onClick={() => {
                    setHeaderSearch('');
                    headerSearchInputRef.current?.focus();
                  }}
                  className="absolute right-2 top-1/2 -translate-y-1/2 text-slate-400 hover:text-slate-700"
                  aria-label="Clear search"
                >
                  <X className="w-3.5 h-3.5" />
                </button>
              )}

              {headerSearchOpen && headerSearch.trim() && (
                <div className="absolute left-0 right-0 top-full mt-1.5 z-50 bg-white border border-slate-300 rounded-lg shadow-2xl overflow-hidden max-h-80 overflow-y-auto">
                  {headerSearchResults.length === 0 ? (
                    <div className="px-3 py-4 text-xs text-slate-500 text-center">
                      No matching invoices, drafts, queries, or requests for &ldquo;{headerSearch}&rdquo;.
                    </div>
                  ) : (
                    <div className="divide-y divide-slate-100">
                      {headerSearchResults.map((res) => (
                        <div
                          key={res.id}
                          onClick={() => {
                            if (res.totalViewItem) {
                              setTotalViewTarget(res.totalViewItem);
                            } else {
                              setActiveScreen(res.target);
                            }
                            setHeaderSearch('');
                            setHeaderSearchOpen(false);
                          }}
                          className="px-3 py-2 hover:bg-blue-50 cursor-pointer flex items-center justify-between gap-2 text-xs"
                        >
                          <div className="min-w-0">
                            <div className="flex items-center gap-2">
                              <span
                                className={`px-1.5 py-0.5 text-[10px] font-bold text-white rounded ${
                                  res.badge === 'Request'
                                    ? 'bg-violet-800'
                                    : res.badge === 'Draft'
                                      ? 'bg-emerald-800'
                                      : 'bg-slate-900'
                                }`}
                              >
                                {res.badge}
                              </span>
                              <span className="font-mono font-bold text-blue-900 truncate">{res.ref}</span>
                              {res.statusLabel && (
                                <span
                                  className={`px-1.5 py-0.5 text-[10px] font-bold rounded ${
                                    ['closed', 'resolved', 'completed', 'paid', 'posted', 'approved', 'done'].includes(
                                      res.statusLabel.trim().toLowerCase()
                                    )
                                      ? 'bg-emerald-100 text-emerald-900 border border-emerald-300'
                                      : 'bg-amber-100 text-amber-900 border border-amber-300'
                                  }`}
                                >
                                  {res.statusLabel}
                                </span>
                              )}
                            </div>
                            <div className="font-semibold text-slate-900 truncate mt-0.5">{res.title}</div>
                            <div className="text-[11px] text-slate-500 truncate">{res.subtitle}</div>
                          </div>
                          <div className="flex items-center gap-1.5 shrink-0">
                            {res.totalViewItem && (
                              <span className="px-2 py-0.5 text-[10px] font-semibold bg-slate-100 text-slate-800 border border-slate-300 rounded">
                                Total View
                              </span>
                            )}
                            {res.pdfPath && (
                              <button
                                type="button"
                                onClick={(e) => {
                                  e.stopPropagation();
                                  setPdfPreview({
                                    title: res.pdfTitle || res.ref,
                                    directPath: res.pdfPath!,
                                    pdfId: res.pdfId,
                                  });
                                }}
                                className="px-2 py-1 text-[10px] font-semibold bg-blue-700 text-white rounded shrink-0"
                              >
                                PDF
                              </button>
                            )}
                          </div>
                        </div>
                      ))}
                    </div>
                  )}
                </div>
              )}
            </div>

            {/* New Query / Draft / Request buttons appear exclusively in the Dashboard Document Basket when 1 or more files are selected */}
          </div>

          {/* Right Controls: 30-Design Selector (Viewport-Clamped Fixed Popover) + Return to Dashboard + Help + ZIP + HTML */}
          <div className="flex items-center gap-1.5 shrink-0 flex-wrap">
            <select
              aria-label="Switch View"
              value={activeScreen}
              onChange={(e) => handleChangeScreen(e.target.value as ScreenKey)}
              className="px-2 py-1 bg-slate-50 hover:bg-slate-100 text-slate-900 border border-slate-300 text-xs font-semibold rounded-md max-w-[180px]"
              title="Switch view (resets all filters)"
            >
              {permittedScreens.map((scr) => (
                <option key={scr.key} value={scr.key}>
                  {scr.label}
                </option>
              ))}
            </select>

            {activeScreen !== 'dashboard' && (
              <button
                type="button"
                onClick={handleReturnToDashboard}
                className="px-2.5 py-1 bg-slate-100 hover:bg-slate-200 text-slate-900 border border-slate-300 text-xs font-semibold rounded-md flex items-center gap-1 whitespace-nowrap shrink-0"
                title="Return directly to Dashboard"
              >
                <ArrowLeft className="w-3.5 h-3.5" />
                Return to Dashboard
              </button>
            )}

            <div className="relative" ref={themeMenuRef}>
              <button
                ref={themeBtnRef}
                type="button"
                onClick={() => {
                  updateThemePopoverCoords();
                  setThemeMenuOpen((v) => !v);
                }}
                style={{
                  backgroundColor: activeTheme.accentBg,
                  color: activeTheme.accentText,
                }}
                className="px-2.5 py-1 text-xs font-semibold rounded-md inline-flex items-center gap-1.5 whitespace-nowrap shadow-sm"
                aria-expanded={themeMenuOpen}
                title="Switch among 30 Dashboard Designs, 5 Sizes, and 4 Layouts"
              >
                <Palette className="w-3.5 h-3.5 shrink-0" />
                <span>
                  Design ({activeTheme.num}/30) · {activeSize.short} · {layoutStyle === 'onglet' ? 'Onglet' : layoutStyle === 'newspaper' ? 'Press' : layoutStyle === 'ledger' ? 'Old' : 'Grid'}
                </span>
                <ChevronDown className="w-3.5 h-3.5 shrink-0" />
              </button>

              {themeMenuOpen && (
                <div
                  style={{
                    position: 'fixed',
                    top: `${themePopoverPos.top}px`,
                    left: `${themePopoverPos.left}px`,
                    width: `${themePopoverPos.width}px`,
                    zIndex: 80,
                    backgroundColor: activeTheme.surfaceBg,
                    color: activeTheme.textPrimary,
                    borderColor: activeTheme.borderColor,
                  }}
                  className="border rounded-lg shadow-2xl overflow-hidden"
                >
                  <div
                    style={{
                      backgroundColor: activeTheme.headerBg,
                      color: activeTheme.headerText,
                    }}
                    className="px-3.5 py-2 flex items-center justify-between gap-2"
                  >
                    <span className="text-xs font-bold">30 Designs, Sizes &amp; Layouts</span>
                    <button
                      type="button"
                      onClick={() => setThemeMenuOpen(false)}
                      className="opacity-80 hover:opacity-100 p-0.5"
                    >
                      <X className="w-4 h-4" />
                    </button>
                  </div>

                  <div
                    style={{
                      backgroundColor: activeTheme.surfaceAltBg,
                      borderColor: activeTheme.borderColor,
                    }}
                    className="p-2.5 border-b space-y-2"
                  >
                    <div className="flex items-center justify-between gap-2">
                      <span style={{ color: activeTheme.textMuted }} className="text-[11px] font-bold">
                        Size:
                      </span>
                      <div className="flex gap-1">
                        {SIZE_SCALES.map((sz) => {
                          const on = sizeScale === sz.key;
                          return (
                            <button
                              key={sz.key}
                              type="button"
                              onClick={() => setSizeScale(sz.key)}
                              style={{
                                backgroundColor: on ? activeTheme.accentBg : activeTheme.surfaceBg,
                                color: on ? activeTheme.accentText : activeTheme.textPrimary,
                                borderColor: activeTheme.borderColor,
                              }}
                              className="px-2 py-0.5 text-[11px] font-bold border rounded"
                            >
                              {sz.short}
                            </button>
                          );
                        })}
                      </div>
                    </div>

                    <div className="flex items-center justify-between gap-1.5 flex-wrap">
                      <span style={{ color: activeTheme.textMuted }} className="text-[11px] font-bold">
                        Layout:
                      </span>
                      <div className="flex flex-wrap gap-1">
                        {LAYOUT_STYLES.map((ly) => {
                          const on = layoutStyle === ly.key;
                          return (
                            <button
                              key={ly.key}
                              type="button"
                              onClick={() => setLayoutStyle(ly.key)}
                              style={{
                                backgroundColor: on ? activeTheme.accentBg : activeTheme.surfaceBg,
                                color: on ? activeTheme.accentText : activeTheme.textPrimary,
                                borderColor: activeTheme.borderColor,
                              }}
                              className="px-2 py-0.5 text-[11px] font-semibold border rounded"
                            >
                              {ly.label}
                            </button>
                          );
                        })}
                      </div>
                    </div>

                    <input
                      type="text"
                      value={themeSearch}
                      onChange={(e) => setThemeSearch(e.target.value)}
                      placeholder="Filter 30 designs (onglet, sombre, newspaper, old)..."
                      style={{
                        backgroundColor: activeTheme.surfaceBg,
                        color: activeTheme.textPrimary,
                        borderColor: activeTheme.borderColor,
                      }}
                      className="w-full px-2.5 py-1 text-xs border rounded"
                    />
                  </div>

                  <div className="max-h-72 overflow-y-auto divide-y" style={{ borderColor: activeTheme.borderColor }}>
                    {filteredThemePresets.map((preset) => {
                      const isCurrent = preset.id === themeId;
                      return (
                        <button
                          key={preset.id}
                          type="button"
                          onClick={() => {
                            selectThemePreset(preset.id);
                            if (activeScreen !== 'dashboard') setActiveScreen('dashboard');
                          }}
                          style={{
                            backgroundColor: isCurrent ? activeTheme.surfaceAltBg : activeTheme.surfaceBg,
                            color: activeTheme.textPrimary,
                            borderColor: activeTheme.borderColor,
                          }}
                          className="w-full px-3 py-1.5 text-left flex items-center justify-between gap-2 hover:opacity-90"
                        >
                          <div className="flex items-center gap-2 min-w-0">
                            <span
                              className="w-5 h-5 rounded border shrink-0 flex items-center justify-center text-[10px] font-bold"
                              style={{
                                backgroundColor: preset.canvasBg,
                                borderColor: preset.accentBg,
                                color: preset.textPrimary,
                              }}
                            >
                              {preset.num}
                            </span>
                            <div className="min-w-0">
                              <div className={`text-xs truncate ${isCurrent ? 'font-extrabold' : 'font-semibold'}`}>
                                {preset.name}
                              </div>
                              <div style={{ color: activeTheme.textMuted }} className="text-[10px] truncate">
                                {preset.category} · {preset.defaultLayout} · {preset.defaultSize.toUpperCase()}
                              </div>
                            </div>
                          </div>
                          <span className="w-3 h-3 rounded-full shrink-0" style={{ backgroundColor: preset.accentBg }} />
                        </button>
                      );
                    })}
                  </div>
                </div>
              )}
            </div>

            {canHelpShowcase && workbook?.brandConfig && (
              <button
                type="button"
                onClick={() => setShowHelp(true)}
                className="px-2.5 py-1 bg-blue-800 hover:bg-blue-900 text-white text-xs font-semibold rounded-md flex items-center gap-1 whitespace-nowrap shrink-0"
                title="Company Transport Showcase & Guide"
              >
                <HelpCircle className="w-3.5 h-3.5" />
                Help
              </button>
            )}

            {isAdmin && (
              <>
                <button
                  type="button"
                  onClick={() => void handleDownloadProjectZip()}
                  className="px-2.5 py-1 bg-white hover:bg-slate-50 text-slate-900 border border-slate-300 text-xs font-semibold rounded-md flex items-center gap-1 whitespace-nowrap shrink-0"
                >
                  <Download className="w-3.5 h-3.5" />
                  Project ZIP
                </button>
                <button
                  type="button"
                  onClick={() => void handleSaveDirectHtml()}
                  className="px-2.5 py-1 bg-slate-900 hover:bg-blue-900 text-white text-xs font-semibold rounded-md flex items-center gap-1 whitespace-nowrap shrink-0"
                  title="Save active dated HTML application file"
                >
                  <Save className="w-3.5 h-3.5" />
                  Save
                </button>
              </>
            )}
          </div>
        </header>

        {folderNotice && (
          <div className="bg-emerald-50 border-b border-emerald-200 px-4 py-1 flex items-center justify-between gap-3 text-xs text-emerald-900">
            <span className="font-medium truncate">{folderNotice}</span>
            <button
              type="button"
              onClick={() => setFolderNotice('')}
              className="text-emerald-700 hover:text-emerald-950 font-semibold text-[11px] shrink-0"
            >
              Dismiss
            </button>
          </div>
        )}

        <main className="flex-1 p-3 md:p-4 w-full max-w-full overflow-x-hidden">
          {loadError ? (
            <div className="p-4 bg-red-50 border border-red-200 rounded-lg text-xs text-red-700">
              {loadError}
            </div>
          ) : loadingWb || !workbook ? (
            <div className="space-y-4">
              <div className="h-24 bg-white border border-slate-200 rounded-lg animate-pulse" />
              <div className="h-96 bg-white border border-slate-200 rounded-lg animate-pulse" />
            </div>
          ) : (
            <>
              {activeScreen === 'executive_analytics' && (
                <div className="space-y-3">
                  <div className="bg-white border border-slate-200 rounded-lg px-4 py-2.5 flex flex-wrap items-center justify-between gap-2 shadow-xs">
                    <div>
                      <h2 className="text-sm font-bold text-slate-900">
                        Executive Analytics &amp; Category Statistics
                      </h2>
                      <p className="text-[11px] text-slate-500">
                        Click any chart segment, bar, or category item to filter the Ticket Queue directly.
                      </p>
                    </div>
                    <button
                      type="button"
                      onClick={() => handleChangeScreen('dashboard')}
                      className="px-3 py-1.5 bg-slate-900 hover:bg-blue-800 text-white text-xs font-semibold rounded-md inline-flex items-center gap-1.5"
                    >
                      <ArrowLeft className="w-3.5 h-3.5" />
                      Back to Ticket Queue
                    </button>
                  </div>
                  <DashboardAnalyticsCarousel
                    workbook={workbook}
                    onSelectCategory={(dimension, value) => {
                      setPendingDashFilter({ dimension, value, nonce: Date.now() });
                      handleChangeScreen('dashboard');
                    }}
                  />
                </div>
              )}

              {activeScreen === 'dashboard' && (
                <DashboardView
                  workbook={workbook}
                  user={user}
                  themeId={themeId}
                  sizeScale={sizeScale}
                  layoutStyle={layoutStyle}
                  externalSearch={headerSearch}
                  resetToken={resetToken}
                  initialFilter={pendingDashFilter}
                  onNavigate={handleChangeScreen}
                  onStatusChange={handleTicketStatusChange}
                  onCommentChange={handleTicketCommentChange}
                  onEditTicket={handleEditTicket}
                  onDeleteTicket={handleDeleteTicket}
                  onOpenTicket={(kind, rawRecordId) => {
                    const screen: ScreenKey =
                      kind === 'Query'
                        ? 'query_followup'
                        : kind === 'Request'
                          ? 'request_followup'
                          : 'draft';
                    setFocusedRecordId({ screen, id: rawRecordId });
                    setHeaderSearch('');
                    setHeaderSearchOpen(false);
                    setActiveScreen(screen);
                  }}
                  onPreviewPdf={(title, directPath, pdfId) =>
                    setPdfPreview({ title, directPath, pdfId })
                  }
                  onBasketUpdated={(items) =>
                    setWorkbook((prev) => (prev ? { ...prev, basketFiles: items } : prev))
                  }
                  onQuerySaved={(rows: QueryLineRecord[], newCounter: number) => {
                    const pos = workbook.behaviorSettings?.newItemPosition || 'start';
                    setWorkbook((prev) =>
                      prev
                        ? {
                            ...prev,
                            queries: pos === 'end' ? [...prev.queries, ...rows] : [...rows, ...prev.queries],
                            querySeqCounter: newCounter,
                          }
                        : prev
                    );
                  }}
                  onRequestSaved={(rows: RequestLineRecord[], newCounter: number) => {
                    const pos = workbook.behaviorSettings?.newItemPosition || 'start';
                    setWorkbook((prev) =>
                      prev
                        ? {
                            ...prev,
                            requests: pos === 'end' ? [...(prev.requests || []), ...rows] : [...rows, ...(prev.requests || [])],
                            requestSeqCounter: newCounter,
                          }
                        : prev
                    );
                  }}
                  onDraftAdded={(draft: DraftRecord) => {
                    const pos = workbook.behaviorSettings?.newItemPosition || 'start';
                    setWorkbook((prev) =>
                      prev
                        ? {
                            ...prev,
                            drafts: pos === 'end' ? [...prev.drafts, draft] : [draft, ...prev.drafts],
                          }
                        : prev
                    );
                  }}
                  onViewStateChange={(next) =>
                    setDashboardViewState((prev) => ({ ...prev, ...next }))
                  }
                />
              )}

              {activeScreen === 'draft' && (
                <DraftView
                  workbook={workbook}
                  user={user}
                  localFolder={isAdmin ? localFolder : null}
                  externalSearch={headerSearch}
                  focusedDraftId={focusedRecordId?.screen === 'draft' ? focusedRecordId.id : undefined}
                  externalPdfDrop={null}
                  onReturnToDashboard={handleReturnToDashboard}
                  onDraftAdded={(draft: DraftRecord) => {
                    const pos = workbook.behaviorSettings?.newItemPosition || 'start';
                    const target = workbook.behaviorSettings?.postAddTargetScreen || 'stay';
                    setWorkbook((prev) =>
                      prev
                        ? {
                            ...prev,
                            drafts: pos === 'end' ? [...prev.drafts, draft] : [draft, ...prev.drafts],
                          }
                        : prev
                    );
                    if (target !== 'stay') setActiveScreen(target);
                  }}
                  onDraftUpdated={(updatedDraft: DraftRecord) =>
                    setWorkbook((prev) =>
                      prev
                        ? {
                            ...prev,
                            drafts: prev.drafts.map((d) =>
                              d.id === updatedDraft.id ? updatedDraft : d
                            ),
                          }
                        : prev
                    )
                  }
                  onDraftDeleted={(id: string) =>
                    setWorkbook((prev) =>
                      prev
                        ? {
                            ...prev,
                            drafts: prev.drafts.filter((d) => d.id !== id),
                          }
                        : prev
                    )
                  }
                  onWorkbookReplaced={(nextWb: WorkbookData) => setWorkbook(nextWb)}
                  onPreviewPdf={(title, directPath, pdfId) =>
                    setPdfPreview({ title, directPath, pdfId })
                  }
                />
              )}

              {activeScreen === 'unposted' && (
                <UnpostedView
                  workbook={workbook}
                  user={user}
                  externalSearch={headerSearch}
                  onExtracted={(payload: {
                    summary: ExtractionSummary;
                    unposted: UnpostedRecord[];
                    identificationIE: IdentificationRecord[];
                    identificationUK: IdentificationRecord[];
                    identificationEFS: IdentificationRecord[];
                  }) =>
                    setWorkbook((prev) =>
                      prev
                        ? {
                            ...prev,
                            unposted: payload.unposted,
                            identificationIE: payload.identificationIE,
                            identificationUK: payload.identificationUK,
                            identificationEFS: payload.identificationEFS,
                            detailSQL: {
                              ...prev.detailSQL,
                              lastExtractAt: payload.summary.extractedAt,
                              lastExtractSummary: payload.summary,
                            },
                          }
                        : prev
                    )
                  }
                />
              )}

              {(activeScreen === 'identification_ie' ||
                activeScreen === 'identification_uk' ||
                activeScreen === 'identification_efs') && (
                <IdentificationView
                  entity={
                    activeScreen === 'identification_ie'
                      ? 'ie'
                      : activeScreen === 'identification_uk'
                        ? 'uk'
                        : 'efs'
                  }
                  workbook={workbook}
                  user={user}
                  externalSearch={headerSearch}
                  onRowUpdated={(entity, updatedRow) =>
                    setWorkbook((prev) => {
                      if (!prev) return prev;
                      const key =
                        entity === 'ie'
                          ? 'identificationIE'
                          : entity === 'uk'
                            ? 'identificationUK'
                            : 'identificationEFS';
                      return {
                        ...prev,
                        [key]: prev[key].map((r) => (r.id === updatedRow.id ? updatedRow : r)),
                      };
                    })
                  }
                />
              )}

              {activeScreen === 'new_query' && (
                <NewQueryView
                  workbook={workbook}
                  localFolder={isAdmin ? localFolder : null}
                  externalPdfDrop={null}
                  onReturnToDashboard={handleReturnToDashboard}
                  onQuerySaved={(rows: QueryLineRecord[], newCounter: number) => {
                    const pos = workbook.behaviorSettings?.newItemPosition || 'start';
                    const target = workbook.behaviorSettings?.postAddTargetScreen || 'stay';
                    setWorkbook((prev) =>
                      prev
                        ? {
                            ...prev,
                            queries: pos === 'end' ? [...prev.queries, ...rows] : [...rows, ...prev.queries],
                            querySeqCounter: newCounter,
                          }
                        : prev
                    );
                    if (target !== 'stay') setActiveScreen(target);
                  }}
                />
              )}

              {activeScreen === 'query_followup' && (
                <QueryFollowUpView
                  workbook={workbook}
                  user={user}
                  externalSearch={headerSearch}
                  focusedQueryId={focusedRecordId?.screen === 'query_followup' ? focusedRecordId.id : undefined}
                  onStatusUpdated={(updatedRow) =>
                    setWorkbook((prev) =>
                      prev
                        ? {
                            ...prev,
                            queries: prev.queries.map((q) =>
                              q.id === updatedRow.id ? updatedRow : q
                            ),
                          }
                        : prev
                    )
                  }
                  onQueryDeleted={(id: string) =>
                    setWorkbook((prev) =>
                      prev
                        ? {
                            ...prev,
                            queries: prev.queries.filter((q) => q.id !== id),
                          }
                        : prev
                    )
                  }
                  onWorkbookReplaced={(nextWb: WorkbookData) => setWorkbook(nextWb)}
                  onPreviewPdf={(title, directPath, pdfId) =>
                    setPdfPreview({ title, directPath, pdfId })
                  }
                />
              )}

              {activeScreen === 'query_search' && (
                <QuerySearchView
                  workbook={workbook}
                  user={user}
                  externalSearch={headerSearch}
                  onRefresh={fetchWorkbook}
                  onPreviewPdf={(title, directPath, pdfId) =>
                    setPdfPreview({ title, directPath, pdfId })
                  }
                />
              )}

              {activeScreen === 'master_log' && (
                <MasterCaseLogView
                  workbook={workbook}
                  onReturnToDashboard={handleReturnToDashboard}
                  onPreviewPdf={(title, directPath, pdfId) =>
                    setPdfPreview({ title, directPath, pdfId })
                  }
                />
              )}

              {activeScreen === 'new_request' && (
                <NewRequestView
                  workbook={workbook}
                  localFolder={isAdmin ? localFolder : null}
                  externalPdfDrop={null}
                  onReturnToDashboard={handleReturnToDashboard}
                  onRequestSaved={(rows: RequestLineRecord[], newCounter: number) => {
                    const pos = workbook.behaviorSettings?.newItemPosition || 'start';
                    const target = workbook.behaviorSettings?.postAddTargetScreen || 'stay';
                    setWorkbook((prev) =>
                      prev
                        ? {
                            ...prev,
                            requests: pos === 'end' ? [...(prev.requests || []), ...rows] : [...rows, ...(prev.requests || [])],
                            requestSeqCounter: newCounter,
                          }
                        : prev
                    );
                    if (target !== 'stay') setActiveScreen(target);
                  }}
                />
              )}

              {activeScreen === 'request_followup' && (
                <RequestFollowUpView
                  workbook={workbook}
                  user={user}
                  externalSearch={headerSearch}
                  focusedRequestId={focusedRecordId?.screen === 'request_followup' ? focusedRecordId.id : undefined}
                  onStatusUpdated={(updatedRow) =>
                    setWorkbook((prev) =>
                      prev
                        ? {
                            ...prev,
                            requests: (prev.requests || []).map((r) =>
                              r.id === updatedRow.id ? updatedRow : r
                            ),
                          }
                        : prev
                    )
                  }
                  onRequestDeleted={(id: string) =>
                    setWorkbook((prev) =>
                      prev
                        ? {
                            ...prev,
                            requests: (prev.requests || []).filter((r) => r.id !== id),
                          }
                        : prev
                    )
                  }
                  onWorkbookReplaced={(nextWb: WorkbookData) => setWorkbook(nextWb)}
                  onPreviewPdf={(title, directPath, pdfId) =>
                    setPdfPreview({ title, directPath, pdfId })
                  }
                />
              )}

              {activeScreen === 'sql_config' && (
                <SqlConfigView
                  workbook={workbook}
                  onConfigUpdated={(cfg: DetailSQLConfig) =>
                    setWorkbook((prev) => (prev ? { ...prev, detailSQL: cfg } : prev))
                  }
                  onPresetsUpdated={(sqlPresets) =>
                    setWorkbook((prev) => (prev ? { ...prev, sqlPresets } : prev))
                  }
                  onExtracted={(payload) =>
                    setWorkbook((prev) =>
                      prev
                        ? {
                            ...prev,
                            unposted: payload.unposted,
                            identificationIE: payload.identificationIE,
                            identificationUK: payload.identificationUK,
                            identificationEFS: payload.identificationEFS,
                            detailSQL: {
                              ...prev.detailSQL,
                              lastExtractAt: payload.summary.extractedAt,
                              lastExtractSummary: payload.summary,
                            },
                          }
                        : prev
                    )
                  }
                />
              )}

              {(activeScreen === 'suppliers' ||
                activeScreen === 'companies' ||
                activeScreen === 'responsible' ||
                activeScreen === 'teams' ||
                activeScreen === 'charge_types' ||
                activeScreen === 'query_types' ||
                activeScreen === 'statuses') && (
                <MasterDataView
                  tableKey={
                    activeScreen === 'charge_types'
                      ? 'chargeTypes'
                      : activeScreen === 'query_types'
                        ? 'queryTypes'
                        : activeScreen
                  }
                  workbook={workbook}
                  user={user}
                  onRowsUpdated={(tKey, rows) =>
                    setWorkbook((prev) => (prev ? { ...prev, [tKey]: rows } : prev))
                  }
                  onWorkbookReplaced={(nextWb: WorkbookData) => setWorkbook(nextWb)}
                />
              )}

              {activeScreen === 'reports_500' && (
                isAdmin ? (
                  <Reports500View workbook={workbook} user={user} externalSearch={headerSearch} />
                ) : (
                  <div className="bg-red-50 border border-red-200 rounded-lg p-6 text-xs text-red-800 font-semibold">
                    Administrator Authorization Required: 500 Financial &amp; Duration Reports are restricted to Admin accounts.
                  </div>
                )
              )}

              {activeScreen === 'documents_vault' && (
                <SnapshotsVaultView
                  workbook={workbook}
                  externalSearch={headerSearch}
                  onWorkbookReplaced={(nextWb: WorkbookData) => setWorkbook(nextWb)}
                  onSnapshotsUpdated={(savedSnapshots: DatasetSnapshot[], activeSnapshotId: string) =>
                    setWorkbook((prev) => (prev ? { ...prev, savedSnapshots, activeSnapshotId } : prev))
                  }
                  onPreviewPdf={(title, directPath, pdfId) =>
                    setPdfPreview({ title, directPath, pdfId })
                  }
                />
              )}

              {(activeScreen === 'finance_hub' ||
                activeScreen === 'edi_monitoring' ||
                activeScreen === 'erp_integration' ||
                activeScreen === 'workflow_diagrams' ||
                activeScreen === 'approvals_center' ||
                activeScreen === 'priorities_alerts' ||
                activeScreen === 'decision_center' ||
                activeScreen === 'audit_trail') && (
                <EnterpriseControlViews
                  screen={activeScreen}
                  workbook={workbook}
                  user={user}
                  externalSearch={headerSearch}
                  onNavigate={setActiveScreen}
                  onEdiUpdated={(ediTransactions: EdiTransactionRecord[]) =>
                    setWorkbook((prev) => (prev ? { ...prev, ediTransactions } : prev))
                  }
                  onDecisionsUpdated={(decisions: DecisionRecord[]) =>
                    setWorkbook((prev) => (prev ? { ...prev, decisions } : prev))
                  }
                  onApproveDraft={async (draftId, nextStatus) => {
                    const res = await api.request<{ draft: DraftRecord }>(`/api/drafts/${draftId}/status`, {
                      method: 'PATCH',
                      body: JSON.stringify({ statut: nextStatus }),
                    });
                    setWorkbook((prev) =>
                      prev
                        ? { ...prev, drafts: prev.drafts.map((d) => (d.id === res.draft.id ? res.draft : d)) }
                        : prev
                    );
                  }}
                  onApproveQuery={async (queryId, nextStatus) => {
                    const res = await api.request<{ row: QueryLineRecord }>(`/api/queries/${queryId}/status`, {
                      method: 'PATCH',
                      body: JSON.stringify({ statut: nextStatus }),
                    });
                    setWorkbook((prev) =>
                      prev
                        ? { ...prev, queries: prev.queries.map((q) => (q.id === res.row.id ? res.row : q)) }
                        : prev
                    );
                  }}
                  onApproveRequest={async (requestId, nextStatus) => {
                    const res = await api.request<{ row: RequestLineRecord }>(`/api/requests/${requestId}/status`, {
                      method: 'PATCH',
                      body: JSON.stringify({ statut: nextStatus }),
                    });
                    setWorkbook((prev) =>
                      prev
                        ? {
                            ...prev,
                            requests: (prev.requests || []).map((r) => (r.id === res.row.id ? res.row : r)),
                          }
                        : prev
                    );
                  }}
                />
              )}

              {activeScreen === 'admin' && (
                <AdminCenterView
                  workbook={workbook}
                  currentUser={user}
                  localFolder={localFolder}
                  activeHtmlHandle={activeHtmlHandle}
                  onBindLocalFolder={handleBindLocalFolder}
                  onBindActiveHtml={handleBindActiveHtml}
                  onSaveDirectHtml={handleSaveDirectHtml}
                  onSlaUpdated={(slaSettings: SlaSettings) =>
                    setWorkbook((prev) => (prev ? { ...prev, slaSettings } : prev))
                  }
                  onBrandUpdated={(brandConfig: BrandConfig) =>
                    setWorkbook((prev) => (prev ? { ...prev, brandConfig } : prev))
                  }
                  onFieldSchemasUpdated={(fieldSchemas: FieldSchemaRule[]) =>
                    setWorkbook((prev) => (prev ? { ...prev, fieldSchemas } : prev))
                  }
                  onScenarioMatrixUpdated={(scenarioMatrix: ScenarioMatrixRule[]) =>
                    setWorkbook((prev) => (prev ? { ...prev, scenarioMatrix } : prev))
                  }
                  onOpenSnapshotVault={() => setActiveScreen('documents_vault')}
                  onBehaviorUpdated={(behaviorSettings: AppBehaviorSettings) =>
                    setWorkbook((prev) => (prev ? { ...prev, behaviorSettings } : prev))
                  }
                  onUsersChanged={() => void fetchStandaloneUsers()}
                  onWorkbookReplaced={(nextWb: WorkbookData) => setWorkbook(nextWb)}
                />
              )}
            </>
          )}
        </main>
      </div>

      {/* Complete Ticket Total View Modal triggered from Header Search Click */}
      {totalViewTarget && activeTotalViewData && workbook && (
        <div
          className="fixed inset-0 z-[75] bg-slate-950/75 backdrop-blur-[1px] flex items-start justify-center p-4 overflow-y-auto"
          onClick={() => setTotalViewTarget(null)}
        >
          <div
            className="w-full max-w-6xl my-4 space-y-2"
            onClick={(e) => e.stopPropagation()}
          >
            <div className="bg-slate-900 text-white px-4 py-2 rounded-lg flex items-center justify-between gap-3">
              <span className="text-xs font-bold tracking-wide">
                COMPLETE TICKET TOTAL VIEW · Full Identification Dossier, Audit Trail &amp; Source PDF
              </span>
              <div className="flex items-center gap-2">
                <button
                  type="button"
                  onClick={() => {
                    const targetScreen: ScreenKey =
                      totalViewTarget.kind === 'query'
                        ? 'query_followup'
                        : totalViewTarget.kind === 'request'
                          ? 'request_followup'
                          : 'draft';
                    setFocusedRecordId({ screen: targetScreen, id: totalViewTarget.id });
                    setActiveScreen(targetScreen);
                    setTotalViewTarget(null);
                  }}
                  className="px-2.5 py-1 bg-blue-700 hover:bg-blue-600 text-white text-xs font-semibold rounded inline-flex items-center gap-1"
                >
                  <ExternalLink className="w-3.5 h-3.5" />
                  Open in Module Register
                </button>
                <button
                  type="button"
                  onClick={() => setTotalViewTarget(null)}
                  className="px-2.5 py-1 bg-slate-800 hover:bg-slate-700 text-slate-200 text-xs font-semibold rounded inline-flex items-center gap-1"
                >
                  <X className="w-3.5 h-3.5" />
                  Close
                </button>
              </div>
            </div>

            <PaperIdentificationDossier
              workbook={workbook}
              selectedQuery={activeTotalViewData.query}
              selectedDraft={activeTotalViewData.draft}
              selectedRequest={activeTotalViewData.request}
              canEditStatus
              isAdmin={Boolean(isAdmin)}
              initialLineId={totalViewTarget.initialLineId}
              initialShowAllLines={totalViewTarget.initialShowAllLines}
              onClose={() => setTotalViewTarget(null)}
              onEditTicket={handleEditTicket}
              onDeleteTicket={handleDeleteTicket}
              onStatusChange={async (rowId, nextStatus, comment, refAZ) => {
                if (activeTotalViewData.query) {
                  const res = await api.request<{ row: QueryLineRecord }>(`/api/queries/${rowId}/status`, {
                    method: 'PATCH',
                    body: JSON.stringify({
                      statut: nextStatus,
                      ...(comment !== undefined ? { comment } : {}),
                      ...(refAZ !== undefined ? { refAZ } : {}),
                    }),
                  });
                  setWorkbook((prev) =>
                    prev
                      ? { ...prev, queries: prev.queries.map((q) => (q.id === res.row.id ? res.row : q)) }
                      : prev
                  );
                } else if (activeTotalViewData.request) {
                  const res = await api.request<{ row: RequestLineRecord }>(`/api/requests/${rowId}/status`, {
                    method: 'PATCH',
                    body: JSON.stringify({
                      statut: nextStatus,
                      ...(comment !== undefined ? { comment } : {}),
                      ...(refAZ !== undefined ? { refAZ } : {}),
                    }),
                  });
                  setWorkbook((prev) =>
                    prev
                      ? { ...prev, requests: (prev.requests || []).map((r) => (r.id === res.row.id ? res.row : r)) }
                      : prev
                  );
                } else if (activeTotalViewData.draft) {
                  const res = await api.request<{ draft: DraftRecord }>(`/api/drafts/${rowId}/status`, {
                    method: 'PATCH',
                    body: JSON.stringify({
                      statut: nextStatus,
                      ...(comment !== undefined ? { comment } : {}),
                      ...(refAZ !== undefined ? { refAZ } : {}),
                    }),
                  });
                  setWorkbook((prev) =>
                    prev
                      ? { ...prev, drafts: prev.drafts.map((d) => (d.id === res.draft.id ? res.draft : d)) }
                      : prev
                  );
                }
              }}
              onCommentChange={async (rowId, nextComment) => {
                if (activeTotalViewData.query) {
                  const res = await api.request<{ row: QueryLineRecord }>(`/api/queries/${rowId}/comment`, {
                    method: 'PATCH',
                    body: JSON.stringify({ comment: nextComment }),
                  });
                  setWorkbook((prev) =>
                    prev
                      ? { ...prev, queries: prev.queries.map((q) => (q.id === res.row.id ? res.row : q)) }
                      : prev
                  );
                } else if (activeTotalViewData.request) {
                  const res = await api.request<{ row: RequestLineRecord }>(`/api/requests/${rowId}/comment`, {
                    method: 'PATCH',
                    body: JSON.stringify({ comment: nextComment }),
                  });
                  setWorkbook((prev) =>
                    prev
                      ? { ...prev, requests: (prev.requests || []).map((r) => (r.id === res.row.id ? res.row : r)) }
                      : prev
                  );
                } else if (activeTotalViewData.draft) {
                  const res = await api.request<{ draft: DraftRecord }>(`/api/drafts/${rowId}/comment`, {
                    method: 'PATCH',
                    body: JSON.stringify({ comment: nextComment }),
                  });
                  setWorkbook((prev) =>
                    prev
                      ? { ...prev, drafts: prev.drafts.map((d) => (d.id === res.draft.id ? res.draft : d)) }
                      : prev
                  );
                }
              }}
            />
          </div>
        </div>
      )}

      {pdfPreview && (
        <PdfPreviewModal
          title={pdfPreview.title}
          directPath={pdfPreview.directPath}
          pdfId={pdfPreview.pdfId}
          onClose={() => setPdfPreview(null)}
        />
      )}

      {showHelp && workbook?.brandConfig && (
        <HelpShowcaseModal
          brand={workbook.brandConfig}
          onClose={() => setShowHelp(false)}
        />
      )}

      <ClipboardSelectionBar />
    </div>
  );
}
