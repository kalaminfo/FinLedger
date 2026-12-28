import type { StandaloneUserExport, StandaloneViewState, WorkbookData } from '../types';
import { ALL_SCREENS as SHARED_ALL_SCREENS, ALL_VIEW_PERMISSIONS as SHARED_ALL_VIEWS } from '../types';
import { DASHBOARD_THEMES_30, LAYOUT_STYLES, SIZE_SCALES } from './themes30';
import { VBA_MODULES } from './vbaModules';
import {
  ALL_SHEET_MODULES,
  createDefaultScenarioMatrix,
  FIELD_LIMIT_PRESETS,
  MODULE_FIELDS_MAP,
  SCENARIO_CELL_META,
  VISIBLE_TO_GROUPS,
} from './scenarioMatrix';
import { REPORT_FAMILIES_10 } from './reports500';
import {
  createInitialDecisions,
  createInitialEdiTransactions,
  createInitialSnapshot,
} from './enterpriseDefaults';
import { buildEmbeddedPdfArchive, resolveOfflineBrandConfig } from './standalone/embeddedAssets';
import { buildEnterpriseAndReportJs } from './standalone/coreHeaderJs';
import { buildStandaloneMdbCodecJs } from './standalone/mdbJs';
import { buildStandaloneSupabaseBridgeJs } from './standalone/supabaseBridgeJs';

export const FINLEDGER_SUPABASE_PROJECT_URL = 'https://hulhbbvtnvolihqadljh.supabase.co';
export const FINLEDGER_SUPABASE_PUBLISHABLE_KEY = 'sb_publishable_9sz3yftd8xbkrr4NhJj3yQ_B0CTgSvr';

export function buildStandaloneHtmlSnapshot(
  wb: WorkbookData,
  uiState?: StandaloneViewState,
  _initialUsers: StandaloneUserExport[] = [],
  supabaseAnonKey = ''
): string {
  const resolvedAnonKey = String(supabaseAnonKey || '').trim() || FINLEDGER_SUPABASE_PUBLISHABLE_KEY;
  const safeSnaps =
    Array.isArray(wb.savedSnapshots) && wb.savedSnapshots.length
      ? wb.savedSnapshots
      : [createInitialSnapshot(wb)];

  const safeWorkbook = {
    drafts: wb.drafts,
    unposted: wb.unposted,
    identificationIE: wb.identificationIE,
    identificationUK: wb.identificationUK,
    identificationEFS: wb.identificationEFS,
    queries: wb.queries,
    requests: wb.requests || [],
    responsible: wb.responsible,
    suppliers: wb.suppliers,
    companies: wb.companies,
    teams: wb.teams,
    chargeTypes: wb.chargeTypes,
    queryTypes: wb.queryTypes,
    statuses: wb.statuses,
    detailSQL: {
      username: wb.detailSQL.username,
      dbName: wb.detailSQL.dbName,
      serverName: wb.detailSQL.serverName,
      driver: wb.detailSQL.driver || 'ODBC Driver 13 for SQL Server',
      passwordSet: wb.detailSQL.passwordSet,
      lastExtractAt: wb.detailSQL.lastExtractAt || '',
      lastExtractSummary: wb.detailSQL.lastExtractSummary || null,
    },
    slaSettings: wb.slaSettings || {
      queryWarningDays: 5,
      queryCriticalDays: 10,
      draftWarningDays: 3,
      draftCriticalDays: 7,
    },
    brandConfig: resolveOfflineBrandConfig(wb.brandConfig),
    fieldSchemas: wb.fieldSchemas || [],
    behaviorSettings: wb.behaviorSettings || {
      newItemPosition: 'start',
      postAddTargetScreen: 'stay',
    },
    scenarioMatrix:
      Array.isArray(wb.scenarioMatrix) && wb.scenarioMatrix.length
        ? wb.scenarioMatrix
        : createDefaultScenarioMatrix(),
    savedSnapshots: safeSnaps,
    activeSnapshotId: wb.activeSnapshotId || safeSnaps[0]?.id || '',
    ediTransactions:
      Array.isArray(wb.ediTransactions) && wb.ediTransactions.length
        ? wb.ediTransactions
        : createInitialEdiTransactions(),
    decisions:
      Array.isArray(wb.decisions) && wb.decisions.length
        ? wb.decisions
        : createInitialDecisions(),
    querySeqCounter: wb.querySeqCounter || 0,
    requestSeqCounter: wb.requestSeqCounter || 0,
    sqlStagingSource: wb.sqlStagingSource || [],
  };

  const safeUiState: Required<StandaloneViewState> = {
    activeScreen: uiState?.activeScreen || 'dashboard',
    viewMode: uiState?.viewMode || 'cards',
    activeDimension:
      uiState?.activeDimension && uiState.activeDimension !== 'supplier'
        ? uiState.activeDimension
        : 'company',
    selectedViewItem: uiState?.selectedViewItem || '',
    themeId: uiState?.themeId || 't01-executive-slate',
    sizeScale: uiState?.sizeScale || 'md',
    layoutStyle: uiState?.layoutStyle || 'grid',
  };

  const payloadJson = JSON.stringify(safeWorkbook).replace(/</g, '\\u003c');
  const uiStateJson = JSON.stringify(safeUiState).replace(/</g, '\\u003c');
  const anonKeyJson = JSON.stringify(resolvedAnonKey).replace(/</g, '\\u003c');
  const vbaJson = JSON.stringify(VBA_MODULES).replace(/</g, '\\u003c');
  const themesJson = JSON.stringify(DASHBOARD_THEMES_30).replace(/</g, '\\u003c');
  const sizesJson = JSON.stringify(SIZE_SCALES).replace(/</g, '\\u003c');
  const layoutsJson = JSON.stringify(LAYOUT_STYLES).replace(/</g, '\\u003c');
  const screensJson = JSON.stringify(SHARED_ALL_SCREENS).replace(/</g, '\\u003c');
  const viewsJson = JSON.stringify(SHARED_ALL_VIEWS).replace(/</g, '\\u003c');
  const embeddedPdfsJson = JSON.stringify(buildEmbeddedPdfArchive(wb)).replace(/</g, '\\u003c');
  const allSheetModulesJson = JSON.stringify(ALL_SHEET_MODULES).replace(/</g, '\\u003c');
  const moduleFieldsMapJson = JSON.stringify(MODULE_FIELDS_MAP).replace(/</g, '\\u003c');
  const fieldLimitPresetsJson = JSON.stringify(FIELD_LIMIT_PRESETS).replace(/</g, '\\u003c');
  const visibleToGroupsJson = JSON.stringify(VISIBLE_TO_GROUPS).replace(/</g, '\\u003c');
  const enterpriseAndReportJs = buildEnterpriseAndReportJs(REPORT_FAMILIES_10, SCENARIO_CELL_META);
  const mdbCodecJs = buildStandaloneMdbCodecJs();
  const supabaseBridgeJs = buildStandaloneSupabaseBridgeJs(
    FINLEDGER_SUPABASE_PROJECT_URL,
    resolvedAnonKey
  );

  return `<!doctype html>
<html lang="en">
<head>
  <meta charset="UTF-8" />
  <meta name="viewport" content="width=device-width, initial-scale=1.0" />
  <title>FinLedger Query &amp; Invoice Suite · Enterprise Portal</title>
  <script>
    /* ==========================================================================
       FINLEDGER SUPABASE PUBLIC CONFIGURATION (GitHub Pages: index.html)
       Replace the key value below only if you rotate your Supabase Publishable Key.
       Marker: PASTE_YOUR_SUPABASE_PUBLISHABLE_KEY_HERE
       (Safe public client key for browsers with RLS — NEVER put service_role here.)
       ========================================================================== */
    window.FINLEDGER_SUPABASE_URL = '${FINLEDGER_SUPABASE_PROJECT_URL}';
    window.FINLEDGER_SUPABASE_ANON_KEY = ${anonKeyJson}; // PASTE_YOUR_SUPABASE_PUBLISHABLE_KEY_HERE
  </script>
  <script src="https://cdn.jsdelivr.net/npm/@supabase/supabase-js@2"></script>
  <script src="https://cdn.jsdelivr.net/npm/pdf-lib@1.17.1/dist/pdf-lib.min.js"></script>
  <script src="https://cdn.jsdelivr.net/npm/xlsx@0.18.5/dist/xlsx.full.min.js"></script>
  <style id="finledgerStyles">
    :root {
      --navy-950: #020617;
      --navy-900: #0f172a;
      --navy-800: #1e293b;
      --slate-700: #334155;
      --slate-600: #475569;
      --slate-500: #64748b;
      --slate-300: #cbd5e1;
      --slate-200: #e2e8f0;
      --slate-100: #f1f5f9;
      --slate-50: #f8fafc;
      --blue-800: #1e40af;
      --blue-700: #1d4ed8;
      --green-700: #15803d;
      --amber-700: #b45309;
      --red-700: #b91c1c;
    }
    * { box-sizing: border-box; }
    html, body {
      margin: 0;
      overflow-x: hidden;
      font-family: 'Segoe UI', system-ui, -apple-system, sans-serif;
      background: var(--slate-100);
      color: var(--navy-900);
      font-size: 13px;
      user-select: text !important;
      -webkit-user-select: text !important;
    }
    main, .panel, .split-wrap, table, thead, tbody, tr, th, td, input, select, textarea, .t-card, .kpi, .alert-card, .auth-card, pre, code, button, label, span, div, p, h1, h2, h3, h4, .v-chip, .onglet-tab, .mod-card, .sb-item {
      user-select: text !important;
      -webkit-user-select: text !important;
    }
    .mono { font-family: ui-monospace, SFMono-Regular, Menlo, Consolas, monospace; font-variant-numeric: tabular-nums; }
    .hidden { display: none !important; }
    button { cursor: pointer; font-family: inherit; }
    input, select, textarea { font-family: inherit; font-size: 11px; border: 1px solid var(--slate-300); border-radius: 5px; padding: 5px 7px; background: #fff; color: var(--navy-900); }
    input:focus, select:focus, textarea:focus { outline: 2px solid var(--blue-700); outline-offset: -1px; }

    @keyframes floatLogo {
      0% { transform: translateX(0px) translateY(0px) scale(1); }
      25% { transform: translateX(4px) translateY(-2px) scale(1.03); }
      50% { transform: translateX(0px) translateY(0px) scale(1); }
      75% { transform: translateX(-4px) translateY(2px) scale(1.03); }
      100% { transform: translateX(0px) translateY(0px) scale(1); }
    }
    .logo-float { animation: floatLogo 5.5s ease-in-out infinite; display: flex; align-items: center; gap: 8px; }
    @media (prefers-reduced-motion: reduce) { .logo-float { animation: none !important; } }

    .group-badge { display: inline-flex; align-items: center; gap: 8px; flex-shrink: 0; }
    .group-badge img { border-radius: 6px; object-fit: contain; background: #fff; border: 1px solid var(--slate-300); padding: 2px; flex-shrink: 0; }
    .group-badge .gb-fallback { border-radius: 6px; background: #172554; border: 1px solid #3b82f6; color: #fff; display: flex; align-items: center; justify-content: center; font-weight: 800; flex-shrink: 0; }

    /* Auth Gate */
    .auth-wrap { min-height: 100vh; background: var(--navy-900); display: flex; align-items: center; justify-content: center; padding: 24px; }
    .auth-card { width: 100%; max-width: 460px; background: #fff; border-radius: 12px; overflow: hidden; border: 1px solid var(--slate-300); box-shadow: 0 20px 40px rgba(0,0,0,0.35); }
    .auth-head { background: var(--navy-950); color: #fff; padding: 20px 24px; border-bottom: 1px solid var(--navy-800); }
    .auth-head h1 { margin: 8px 0 0; font-size: 17px; }
    .auth-head p { margin: 4px 0 0; font-size: 12px; color: #94a3b8; }
    .auth-body { padding: 24px; display: flex; flex-direction: column; gap: 12px; }
    .field label { display: block; font-size: 11px; font-weight: 700; color: var(--slate-700); margin-bottom: 4px; }
    .field input, .field select { width: 100%; }

    .btn-primary { background: var(--blue-800); color: #fff; border: none; border-radius: 6px; padding: 6px 11px; font-size: 12px; font-weight: 600; white-space: nowrap; }
    .btn-primary:hover { background: var(--blue-700); }
    .btn-excel { background: #166534; color: #fff; border: none; border-radius: 6px; padding: 6px 10px; font-size: 11px; font-weight: 600; white-space: nowrap; }
    .btn-excel:hover { background: #15803d; }
    .btn-pdf { background: #1d4ed8; color: #fff; border: none; border-radius: 6px; padding: 6px 10px; font-size: 11px; font-weight: 600; white-space: nowrap; }
    .btn-pdf:hover { background: #1e40af; }
    .btn-dark { background: var(--navy-900); color: #fff; border: 1px solid var(--navy-800); border-radius: 6px; padding: 6px 10px; font-size: 11px; font-weight: 600; white-space: nowrap; }
    .btn-dark:hover { background: var(--blue-800); }
    .btn-light { background: #fff; color: var(--navy-900); border: 1px solid var(--slate-300); border-radius: 6px; padding: 6px 10px; font-size: 11px; font-weight: 600; white-space: nowrap; }
    .btn-light:hover { background: var(--slate-50); }
    .btn-danger { background: #fff; color: var(--red-700); border: 1px solid #fecaca; border-radius: 6px; padding: 4px 8px; font-size: 11px; font-weight: 600; }

    /* Proximity Auto-Hide Sidebar Shell */
    .shell { display: flex; min-height: 100vh; width: 100%; }
    .edge-rail { position: fixed; inset: 0 auto 0 0; width: 14px; z-index: 45; background: var(--navy-950); cursor: pointer; display: flex; align-items: center; justify-content: center; }
    .edge-rail:hover { background: var(--blue-800); }
    .edge-pill { width: 2px; height: 48px; background: #64748b; border-radius: 99px; }

    .sidebar { position: fixed; inset: 0 auto 0 0; width: 256px; z-index: 50; background: var(--navy-950); color: #cbd5e1; display: flex; flex-direction: column; border-right: 1px solid var(--navy-800); box-shadow: 0 20px 50px rgba(0,0,0,0.45); transform: translateX(-100%); transition: transform 0.18s ease-out; }
    .sidebar.open { transform: translateX(0); }
    .sb-brand { padding: 12px 14px; border-bottom: 1px solid var(--navy-800); display: flex; flex-direction: column; gap: 8px; }
    .sb-brand strong { display: block; color: #fff; font-size: 14px; }
    .sb-brand span { font-size: 11px; color: #94a3b8; }
    .sb-nav { flex: 1; overflow-y: auto; padding: 10px 8px; }
    .sb-group { font-size: 10px; font-weight: 700; color: #64748b; text-transform: uppercase; letter-spacing: 0.05em; padding: 8px 10px 3px; }
    .sb-item { width: 100%; text-align: left; background: transparent; border: none; color: #cbd5e1; padding: 6px 10px; border-radius: 6px; font-size: 12px; font-weight: 500; display: flex; align-items: center; justify-content: space-between; margin-bottom: 1px; }
    .sb-item:hover { background: var(--navy-900); color: #fff; }
    .sb-item.active { background: var(--blue-800); color: #fff; font-weight: 600; }
    .sb-foot { padding: 10px; border-top: 1px solid var(--navy-800); display: flex; flex-direction: column; gap: 5px; }

    .main-col { flex: 1; min-width: 0; display: flex; flex-direction: column; padding-left: 14px; padding-top: 56px; transition: padding-left 0.18s ease-out; }
    .main-col.pinned { padding-left: 256px; }
    .topbar { position: fixed; top: 0; right: 0; left: 14px; z-index: 40; background: #fff; border-bottom: 1px solid var(--slate-200); padding: 6px 14px; display: flex; align-items: center; justify-content: space-between; gap: 8px; flex-wrap: wrap; box-shadow: 0 1px 4px rgba(15,23,42,0.08); transition: left 0.18s ease-out; }
    .main-col.pinned .topbar { left: 256px; }
    .topbar h2 { margin: 0; font-size: 14px; color: var(--navy-900); line-height: 1.2; }
    .topbar .crumb { font-size: 10px; color: var(--slate-500); }
    .hdr-search-wrap { position: relative; flex: 1 1 200px; max-width: 320px; min-width: 170px; }
    .hdr-search-in { width: 100%; padding: 5px 9px; font-size: 11px; border: 1px solid var(--slate-300); border-radius: 6px; background: var(--slate-50); color: var(--navy-900); }
    .hdr-search-in:focus { background: #fff; }
    .hdr-search-drop { position: absolute; left: 0; right: 0; top: calc(100% + 4px); background: #fff; border: 1px solid var(--slate-300); border-radius: 8px; box-shadow: 0 18px 40px rgba(2,6,23,0.22); z-index: 80; max-height: 360px; overflow-y: auto; }
    .hdr-search-item { width: 100%; border: none; border-bottom: 1px solid var(--slate-100); background: #fff; padding: 7px 10px; text-align: left; display: flex; align-items: center; justify-content: space-between; gap: 8px; font-size: 11px; }
    .hdr-search-item:hover { background: #eff6ff; }
    .nq-pdf-cell { border: 1px dashed var(--slate-300); border-radius: 5px; padding: 3px; background: var(--slate-50); display: flex; flex-direction: column; gap: 3px; transition: all 0.12s ease; }
    .nq-pdf-cell.over { border-color: var(--blue-700); background: #dbeafe; }
    .nq-pdf-cell.ok { border-color: #16a34a; background: #f0fdf4; }
    .content { padding: 12px 16px; width: 100%; max-width: 100%; overflow-x: clip; }

    .sync-banner { background: #ecfdf5; border-bottom: 1px solid #a7f3d0; color: #064e3b; padding: 6px 18px; display: flex; align-items: center; justify-content: space-between; gap: 12px; font-size: 12px; font-weight: 500; }

    /* Dynamic 30-Theme / 5-Size / 4-Layout Dashboard */
    .dash-themed {
      background: var(--d-canvas, #f1f5f9);
      color: var(--d-text, #0f172a);
      font-family: var(--d-font, 'Segoe UI', system-ui, sans-serif);
      font-size: var(--d-base-px, 13px);
      padding: var(--d-pad-px, 14px);
      border-radius: var(--d-radius, 8px);
      display: flex;
      flex-direction: column;
      gap: var(--d-gap-px, 14px);
      transition: all 0.15s ease;
    }
    .dash-themed .d-surface {
      background: var(--d-surface, #ffffff);
      color: var(--d-text, #0f172a);
      border: 1px solid var(--d-border, #cbd5e1);
      border-radius: var(--d-radius, 8px);
    }
    .dash-themed .d-head {
      background: var(--d-head-bg, #0f172a);
      color: var(--d-head-txt, #ffffff);
      border-color: var(--d-border, #cbd5e1);
    }
    .dash-themed .d-alt {
      background: var(--d-alt, #f8fafc);
      border-color: var(--d-border, #cbd5e1);
    }
    .dash-themed.is-dark input,
    .dash-themed.is-dark select {
      background: var(--d-surface, #111827);
      color: var(--d-text, #f1f5f9);
      border-color: var(--d-border, #334155);
    }
    .dash-themed.is-dark tbody td {
      border-bottom-color: var(--d-border, #334155);
      color: var(--d-text, #f1f5f9);
    }
    .dash-themed.is-dark tbody tr:hover { background: var(--d-alt, #1e293b); }
    .dash-themed.is-dark tbody tr.sla-warn { background: rgba(217,119,6,0.18); }
    .dash-themed.is-dark tbody tr.sla-crit { background: rgba(185,28,28,0.22); }
    .dash-themed.is-dark tbody tr.sel-row { background: rgba(37,99,235,0.25); outline: 1px solid var(--d-accent-bg); }
    .dash-themed.is-dark .v-chip { background: var(--d-surface); color: var(--d-text); border-color: var(--d-border); }
    .dash-themed.is-dark .v-chip.on { background: var(--d-accent-bg); color: var(--d-accent-txt); border-color: var(--d-accent-bg); }

    .theme-bar { display: flex; flex-wrap: wrap; align-items: center; justify-content: space-between; gap: 10px; padding: 10px 14px; }
    .theme-pop-wrap { position: relative; }
    .theme-pop { position: fixed; top: 52px; right: 12px; width: 325px; max-width: calc(100vw - 16px); z-index: 80; box-shadow: 0 20px 45px rgba(0,0,0,0.35); overflow: hidden; }
    .theme-list { max-height: 270px; overflow-y: auto; }
    .theme-opt { width: 100%; border: none; border-bottom: 1px solid var(--d-border, #e2e8f0); padding: 7px 10px; text-align: left; display: flex; align-items: center; justify-content: space-between; gap: 8px; font-size: 11px; }
    .onglet-bar { display: flex; flex-wrap: wrap; gap: 6px; padding: 6px; border: 1px solid var(--d-border, #cbd5e1); background: var(--d-alt, #f8fafc); border-radius: var(--d-radius, 8px); }
    .onglet-tab { border: none; padding: 7px 14px; font-size: 12px; font-weight: 700; border-radius: 6px; }
    .masthead-editorial { padding: 12px 16px; border-top: 2px solid var(--d-border); border-bottom: 2px solid var(--d-border); background: var(--d-surface); display: flex; flex-wrap: wrap; justify-content: space-between; align-items: center; gap: 10px; }
    .mod-grid { display: grid; grid-template-columns: repeat(auto-fill, minmax(175px, 1fr)); gap: var(--d-gap-px, 12px); }
    .mod-card { padding: var(--d-pad-px, 12px); text-align: left; display: flex; align-items: center; justify-content: space-between; gap: 8px; }

    .panel { background: #fff; border: 1px solid var(--slate-300); border-radius: 8px; overflow: hidden; margin-bottom: 16px; }
    .panel-head { position: sticky; top: 0; z-index: 20; background: var(--navy-900); color: #fff; padding: 10px 14px; display: flex; align-items: center; justify-content: space-between; flex-wrap: wrap; gap: 8px; }
    .panel-head h3 { margin: 0; font-size: 13px; font-weight: 600; }
    .panel-head p { margin: 2px 0 0; font-size: 11px; color: #94a3b8; }
    .toolbar { background: var(--slate-100); border-bottom: 1px solid var(--slate-200); padding: 9px 14px; display: grid; grid-template-columns: repeat(auto-fit, minmax(165px, 1fr)); gap: 8px; align-items: end; }
    .table-scroll { max-height: 52vh; overflow-y: auto; overflow-x: hidden; }
    table { width: 100%; table-layout: fixed; border-collapse: collapse; font-size: 11px; }
    thead th { position: sticky; top: 0; z-index: 10; background: var(--navy-800); color: #f8fafc; text-align: left; padding: 7px 6px; font-weight: 600; white-space: nowrap; overflow: hidden; text-overflow: ellipsis; }
    tbody td { padding: 6px; border-bottom: 1px solid var(--slate-200); white-space: nowrap; overflow: hidden; text-overflow: ellipsis; }
    tbody tr:hover { background: var(--slate-50); cursor: pointer; }
    tbody tr.sla-warn { background: #fffbeb; }
    tbody tr.sla-crit { background: #fef2f2; }
    tbody tr.sel-row { background: #eff6ff; outline: 1px solid #93c5fd; }
    .sla-txt-crit { color: #b91c1c; font-weight: 700; }
    .sla-txt-warn { color: #b45309; font-weight: 600; }
    .sla-txt-ok { color: #475569; }
    .sla-txt-closed { color: #15803d; font-weight: 600; }
    .locked-cell { background: #f8fafc; color: var(--slate-700); }
    .num { text-align: right; font-family: ui-monospace, monospace; font-variant-numeric: tabular-nums; }

    /* Ticket Cards Matrix */
    .tickets-grid { display: grid; grid-template-columns: repeat(auto-fill, minmax(305px, 1fr)); gap: 12px; padding: 14px; background: var(--slate-50); max-height: 680px; overflow-y: auto; }
    .t-card { background: #fff; border: 1px solid var(--slate-300); border-radius: 10px; overflow: hidden; display: flex; flex-direction: column; justify-content: space-between; cursor: pointer; }
    .t-card:hover, .t-card.sel { border-color: var(--blue-700); box-shadow: 0 0 0 2px rgba(29,78,216,0.22); }
    .t-head { padding: 9px 12px; color: #fff; display: flex; justify-content: space-between; align-items: center; background: var(--navy-900); }
    .t-head.crit { background: #7f1d1d; }
    .t-head.warn { background: #92400e; }
    .t-head.draft { background: #1e293b; }
    .t-head.req { background: #0f766e; }
    .t-body { padding: 10px 12px; font-size: 11px; display: flex; flex-direction: column; gap: 7px; }
    .t-metrics { display: grid; grid-template-columns: repeat(3, 1fr); gap: 6px; padding: 6px 0; border-top: 1px solid var(--slate-100); border-bottom: 1px solid var(--slate-100); }
    .t-foot { padding: 7px 12px; background: var(--slate-100); border-top: 1px dashed var(--slate-300); display: flex; justify-content: space-between; align-items: center; font-size: 11px; }

    /* Analytical Breakdown Views */
    .view-chips { padding: 6px 12px; background: var(--slate-50); border-bottom: 1px solid var(--slate-200); display: flex; flex-wrap: wrap; gap: 5px; max-height: 76px; overflow-y: auto; }
    .v-chip { padding: 4px 9px; border-radius: 6px; border: 1px solid var(--slate-300); background: #fff; font-size: 11px; font-weight: 600; color: var(--navy-900); }
    .v-chip.on { background: var(--navy-900); color: #fff; border-color: var(--navy-900); font-weight: 700; }
    .bold-summary { background: #172554; color: #fff; padding: 7px 12px; display: grid; grid-template-columns: repeat(auto-fit, minmax(140px, 1fr)); gap: 8px; font-size: 11px; font-weight: 700; }

    /* Identification Dossier */
    .split-wrap, .paper-dossier { background: #fff; border: 2px solid var(--navy-800); border-radius: 10px; overflow: hidden; margin-top: 14px; margin-bottom: 14px; box-shadow: 0 10px 26px rgba(2,6,23,0.10); }
    .split-top { background: var(--navy-950); color: #fff; padding: 10px 14px; border-bottom: 1px solid var(--navy-800); display: flex; flex-wrap: wrap; justify-content: space-between; align-items: center; gap: 8px; }
    .paper-hdr { background: var(--slate-50); border-bottom: 1px solid var(--slate-200); padding: 12px 14px; display: flex; flex-direction: column; gap: 10px; }
    .paper-head-grid { display: grid; grid-template-columns: repeat(auto-fit, minmax(140px, 1fr)); gap: 8px; background: #fff; border: 1px solid var(--slate-200); border-radius: 8px; padding: 10px; font-size: 11px; }
    .paper-head-grid .lbl { font-size: 10px; color: var(--slate-500); font-weight: 600; }
    .paper-head-grid .val { font-weight: 700; color: var(--navy-900); white-space: nowrap; overflow: hidden; text-overflow: ellipsis; }
    .paper-head-grid .val.wrap { white-space: normal; overflow: visible; word-break: break-word; line-height: 1.4; font-weight: 500; }
    .dossier-mid { background: #fff; border-bottom: 1px solid var(--slate-200); padding: 10px 14px; }
    .dossier-hist-scroll { max-height: 155px; overflow-y: auto; border: 1px solid var(--slate-200); border-radius: 6px; margin-top: 6px; }
    .dossier-pdf-bar { background: var(--navy-800); color: #fff; padding: 7px 14px; display: flex; flex-wrap: wrap; justify-content: space-between; align-items: center; gap: 6px; font-size: 11px; }
    .dossier-tab { padding: 4px 9px; border-radius: 5px; font-size: 11px; font-family: ui-monospace, monospace; font-weight: 600; border: 1px solid #475569; background: var(--navy-900); color: #cbd5e1; }
    .dossier-tab.on { background: var(--blue-700); border-color: #60a5fa; color: #fff; }
    .split-pdf { height: 380px; background: #e2e8f0; display: flex; flex-direction: column; }

    /* Enterprise AP Stepper & Compact Cockpits */
    .ap-kpis { display: grid; grid-template-columns: repeat(auto-fit, minmax(145px, 1fr)); gap: 7px; margin-bottom: 10px; }
    .ap-kpi { background: #fff; border: 1px solid var(--slate-300); border-radius: 7px; padding: 7px 10px; }
    .ap-kpi .lbl { font-size: 10px; color: var(--slate-500); font-weight: 600; }
    .ap-kpi .val { font-size: 15px; font-weight: 800; font-family: ui-monospace, monospace; margin-top: 2px; }
    .step-row { display: flex; flex-wrap: wrap; gap: 5px; align-items: center; margin-top: 8px; padding-top: 8px; border-top: 1px solid #334155; }
    .step-btn { padding: 4px 8px; border-radius: 5px; font-size: 11px; font-weight: 600; border: 1px solid #475569; background: #1e293b; color: #cbd5e1; }
    .step-btn:hover { background: #334155; color: #fff; }
    .step-btn.on { background: #2563eb; border-color: #60a5fa; color: #fff; }

    .kpis { display: grid; grid-template-columns: repeat(auto-fit, minmax(125px, 1fr)); gap: 6px; }
    .kpi { background: var(--d-surface, #fff); color: var(--d-text, #0f172a); border: 1px solid var(--d-border, #cbd5e1); border-radius: var(--d-radius, 8px); padding: 7px 10px; text-align: left; }
    .kpi:hover { border-color: var(--d-accent-bg, var(--blue-700)); }
    .kpi .kl { font-size: 10px; color: var(--d-muted, var(--slate-600)); font-weight: 600; white-space: nowrap; overflow: hidden; text-overflow: ellipsis; }
    .kpi .kv { font-size: 16px; font-weight: 700; margin-top: 2px; font-family: ui-monospace, monospace; }

    .grid-5 { display: grid; grid-template-columns: repeat(auto-fit, minmax(160px, 1fr)); gap: 10px; }
    .grid-4 { display: grid; grid-template-columns: repeat(auto-fit, minmax(190px, 1fr)); gap: 10px; }
    .grid-3 { display: grid; grid-template-columns: repeat(auto-fit, minmax(240px, 1fr)); gap: 14px; }
    .grid-2 { display: grid; grid-template-columns: repeat(auto-fit, minmax(300px, 1fr)); gap: 14px; }
    .dropzone { border: 2px dashed var(--slate-300); border-radius: 8px; padding: 10px; text-align: center; background: var(--slate-50); cursor: pointer; }
    .dropzone.over { border-color: var(--blue-700); background: #eff6ff; }
    .dropzone.ok { border-color: #16a34a; background: #f0fdf4; }
    .alert { padding: 9px 12px; border-radius: 6px; font-size: 12px; margin-bottom: 10px; }
    .alert-err { background: #fef2f2; border: 1px solid #fecaca; color: #991b1b; }
    .alert-ok { background: #f0fdf4; border: 1px solid #bbf7d0; color: #166534; }
    .link-btn { background: none; border: none; color: var(--blue-700); text-decoration: underline; padding: 0; font-size: 11px; font-family: ui-monospace, monospace; max-width: 100%; overflow: hidden; text-overflow: ellipsis; white-space: nowrap; }

    .modal-bg { position: fixed; inset: 0; z-index: 60; background: rgba(2,6,23,0.75); display: flex; align-items: center; justify-content: center; padding: 20px; }
    .modal-box { background: #fff; border-radius: 12px; width: 100%; max-width: 960px; max-height: 90vh; display: flex; flex-direction: column; overflow: hidden; }
    .modal-head { background: var(--navy-950); color: #fff; padding: 14px 18px; display: flex; align-items: center; justify-content: space-between; gap: 12px; }

    /* Floating Clipboard Copy Bar */
    .copy-bar { position: fixed; z-index: 90; background: #020617; color: #fff; border: 1px solid #3b82f6; border-radius: 8px; padding: 5px 8px; display: flex; align-items: center; gap: 8px; box-shadow: 0 10px 25px rgba(0,0,0,0.35); max-width: 300px; }
    .copy-bar .cb-txt { font-size: 11px; color: #cbd5e1; max-width: 165px; overflow: hidden; text-overflow: ellipsis; white-space: nowrap; }
    .copy-toast { position: fixed; bottom: 16px; right: 16px; z-index: 95; background: #064e3b; color: #fff; border: 1px solid #10b981; border-radius: 8px; padding: 8px 14px; font-size: 12px; font-weight: 600; box-shadow: 0 10px 25px rgba(0,0,0,0.25); }
  </style>
</head>
<body>
  <div id="appRoot"></div>
  <!-- Legacy single-file globalDropOverlay replaced by Dashboard Document Basket -->

  <div id="totalViewModal" class="modal-bg hidden">
    <div class="modal-box" style="max-width:1100px;height:88vh;">
      <div class="modal-head">
        <div>
          <strong id="tvModalTitle">Ticket Identification Dossier</strong>
          <div id="tvModalSub" class="mono" style="font-size:11px;color:#cbd5e1;"></div>
        </div>
        <div style="display:flex;gap:8px;align-items:center;">
          <button id="tvOpenRegBtn" type="button" class="btn-primary hidden">Open in Module Register</button>
          <button type="button" class="btn-dark" onclick="closeTotalViewModal()">Close</button>
        </div>
      </div>
      <div id="tvModalBody" style="flex:1;overflow-y:auto;padding:14px;background:#f8fafc;"></div>
    </div>
  </div>

  <div id="pdfModal" class="modal-bg hidden">
    <div class="modal-box" style="height:82vh;">
      <div class="modal-head">
        <div>
          <strong id="pdfModalTitle">PDF Preview</strong>
          <div id="pdfModalPath" class="mono" style="font-size:11px;color:#cbd5e1;"></div>
        </div>
        <div style="display:flex;gap:8px;">
          <a id="pdfDownloadLink" class="btn-primary hidden" style="text-decoration:none;">Download PDF</a>
          <button type="button" class="btn-dark" onclick="closePdfModal()">Close</button>
        </div>
      </div>
      <div id="pdfModalBody" style="flex:1;background:#e2e8f0;display:flex;align-items:center;justify-content:center;"></div>
    </div>
  </div>

  <div id="helpModal" class="modal-bg hidden">
    <div class="modal-box">
      <div class="modal-head">
        <div id="helpBannerBrand"></div>
        <button type="button" class="btn-dark" onclick="closeHelpModal()">Close</button>
      </div>
      <div id="helpModalBody" style="padding:20px;overflow-y:auto;background:#f8fafc;"></div>
    </div>
  </div>

  <div id="copyFloatBar" class="copy-bar hidden" onmousedown="COPY_BAR_DOWN=true" onmouseup="setTimeout(()=>{COPY_BAR_DOWN=false;},120)">
    <span id="copyFloatPreview" class="cb-txt mono"></span>
    <button type="button" class="btn-primary" style="padding:3px 8px;font-size:11px;" onmousedown="COPY_BAR_DOWN=true" onclick="copyActiveSelection()">Copy</button>
    <button type="button" class="btn-dark" style="padding:2px 6px;font-size:11px;" onmousedown="COPY_BAR_DOWN=true" onclick="hideCopyBar()">X</button>
  </div>
  <div id="copyToast" class="copy-toast hidden"></div>

  <script id="finledgerCore">
    /*__STATE_JSON_START__*/
    const INITIAL_WB = ${payloadJson};
    const INITIAL_UI_STATE = ${uiStateJson};
    const INITIAL_SUPABASE_ANON_KEY = ${anonKeyJson};
    /*__STATE_JSON_END__*/
    const INITIAL_EMBEDDED_PDFS = ${embeddedPdfsJson};
    const VBA_DOCS = ${vbaJson};
    const THEMES_30 = ${themesJson};
    const SIZE_SCALES = ${sizesJson};
    const LAYOUT_STYLES = ${layoutsJson};
    const ALL_SCREENS = ${screensJson};
    const ALL_VIEWS = ${viewsJson};

    const MAX_AUTHORIZED_USERS = 9;
    const HANDLE_DB_NAME = 'FinLedgerStandaloneHandles';

    function emptyWorkbookShell() {
      return {
        drafts: [],
        unposted: [],
        identificationIE: [],
        identificationUK: [],
        identificationEFS: [],
        queries: [],
        requests: [],
        responsible: [],
        suppliers: [],
        companies: [],
        teams: [],
        chargeTypes: [],
        queryTypes: [],
        statuses: [],
        detailSQL: (INITIAL_WB && INITIAL_WB.detailSQL) || { username: '', dbName: '', serverName: '', driver: 'ODBC Driver 17 for SQL Server', passwordSet: false, lastExtractAt: '', lastExtractSummary: null },
        slaSettings: (INITIAL_WB && INITIAL_WB.slaSettings) || { queryWarningDays: 5, queryCriticalDays: 10, draftWarningDays: 3, draftCriticalDays: 7 },
        brandConfig: (INITIAL_WB && INITIAL_WB.brandConfig) || { groupName: 'FinLedger Corporate Group', groupLogoUrl: '', companyName: 'FinLedger Query & Invoice Suite', tagline: 'Freight Audit & Treasury Control', logoUrl: '', airImageUrl: '', maritimeImageUrl: '', terreImageUrl: '' },
        fieldSchemas: [],
        behaviorSettings: (INITIAL_WB && INITIAL_WB.behaviorSettings) || { newItemPosition: 'start', postAddTargetScreen: 'stay' },
        scenarioMatrix: (INITIAL_WB && INITIAL_WB.scenarioMatrix) || [],
        savedSnapshots: [],
        activeSnapshotId: '',
        ediTransactions: [],
        decisions: [],
        querySeqCounter: 0,
        requestSeqCounter: 0,
        sqlStagingSource: []
      };
    }

    let WB = emptyWorkbookShell();
    let USERS = [];
    let SAVED_UI = Object.assign({}, INITIAL_UI_STATE);
    let CURRENT_USER = null;
    let ACTIVE_SCREEN = SAVED_UI.activeScreen || 'dashboard';
    let MENU_OPEN = false;
    let MENU_PINNED = false;
    let LOCAL_DIR_HANDLE = null;
    let ACTIVE_HTML_HANDLE = null;
    let SYNC_NOTICE = '';
    let ADMIN_USER_MSG = '';
    let PDF_MEM_CACHE = Object.assign({}, INITIAL_EMBEDDED_PDFS);
    let NQ_LINES = [emptyNqLine()];
    let NR_LINES = [emptyNrLine()];
    let VIEW_MODE = SAVED_UI.viewMode || 'cards';
    let ACTIVE_DIM = (SAVED_UI.activeDimension && SAVED_UI.activeDimension !== 'supplier') ? SAVED_UI.activeDimension : 'company';
    let SELECTED_VIEW_ITEM = SAVED_UI.selectedViewItem || '';
    let THEME_ID = SAVED_UI.themeId || 't01-executive-slate';
    let SIZE_SCALE = SAVED_UI.sizeScale || 'md';
    let LAYOUT_STYLE = SAVED_UI.layoutStyle || 'grid';
    let THEME_MENU_OPEN = false;
    let THEME_SEARCH = '';
    let HDR_SEARCH = '';
    let HDR_SEARCH_OPEN = false;
    let ONGLET_TAB = 'queue';
    let TICKET_FILTERS = { datePreset: 'ALL', exactDate: '', company: '', minAmount: 'ALL', supplier: '', status: '', q: '', typeQuery: '', sla: 'ALL', draftImportant: 'ALL' };
    let FU_FILTERS = { q: '', company: '', supplier: '', status: '', priority: 'ALL' };
    let RFU_FILTERS = { q: '', company: '', supplier: '', status: '', priority: 'ALL' };
    let SEARCH_FILTERS = { date: '', supplier: '', status: '', idQuery: '' };
    let SELECTED_TICKET = null;
    let SELECTED_DRAFT = null;
    let SELECTED_QUERY = null;
    let SELECTED_REQUEST = null;
    let SELECTED_SEARCH_QUERY = null;
    let TOTAL_VIEW_TARGET = null;
    let ACTIVE_DOSSIER_PDF_LINE_ID = '';
    let ACTIVE_VBA_ID = VBA_DOCS[0].id;
    let ADMIN_TAB = 'users';
    let EDITING_USER_ID = null;
    let CONFIRM_CLEAR_ACTIVE = false;
    let DOSSIER_ERR_MSG = '';
    let SELECTED_BACKUP_ID = '';
    let LAST_SELECTED_TEXT = '';
    let COPY_BAR_DOWN = false;
    let SEL_DEBOUNCE_TMR = null;
    let AUTO_SAVE_TIMER = null;
    let GLOBAL_DRAG_DEPTH = 0;
    let STACK_ALL_PDFS = true;
    let DOSSIER_PDF_FILTER = 'all';
    let DOSSIER_EDIT_OPEN = false;
    let DOSSIER_CONFIRM_DEL = false;
    let DOSSIER_SEL_IDS = [];
    let DASH_TAB = 'queue';
    let BASKET_SEL = [];
    let BASKET_PREVIEW_ID = '';
    let BASKET_PREVIEW_IDX = 0;
    let BASKET_ACTIVE_COMPANY = '';
    let BASKET_ACTIVE_SUPPLIER = '';
    let BASKET_VIEW_SIZE = 'medium';
    let BASKET_DROP_MODAL = null;
    let BASKET_WIZARD = null;
    let BASKET_WIZ_ACTIVE_IDX = 0;
    let BASKET_CONCERN_SEARCH = '';
    let BASKET_RESP_QUERY = '';
    let BASKET_AI_LOADING = false;
    let BASKET_AI_MSG = '';
    let SQL_SCHEMA_INDEX = null;
    let SQL_SCHEMA_SEARCH = '';
    let SQL_SEL_TABLE = '';
    let SQL_SEL_COLS = [];
    let SQL_SCHEMA_MSG = '';
    let MATRIX_SEARCH = '';
    let MATRIX_SCOPE = 'ALL';
    let MATRIX_PAGE = 0;
    const MATRIX_PAGE_SIZE = 50;
    let BASKET_CONCERN_LETTER = '';
    let DRAFT_FILTERS = { q: '', company: '', supplier: '', status: '' };
    let MASTER_LOG_FILTERS = { kind: 'ALL', company: '', supplier: '', status: '', q: '' };
    let OUTLOOK_MODAL = null;
    let ITEMS_SEARCH = '';
    let ITEMS_SHEET_FILTER = '';
    const ALL_SHEET_MODULES_JS = ${allSheetModulesJson};
    const MODULE_FIELDS_MAP_JS = ${moduleFieldsMapJson};
    const FIELD_LIMIT_PRESETS_JS = ${fieldLimitPresetsJson};
    const VISIBLE_TO_GROUPS_JS = ${visibleToGroupsJson};
    const INITIAL_MATRIX_1000_BACKUP = Array.isArray(WB.scenarioMatrix) ? WB.scenarioMatrix.map(r => JSON.parse(JSON.stringify(r))) : [];
    let SUPP_AZ = { dash:'', draft:'', nq:'', nr:'', bsk:'' };
    function getVisibleToOptsJs() {
      const userOpts = (USERS || []).filter(u => u && u.username).map(u => '@' + u.username + (u.displayName ? ' (' + u.displayName + ')' : ''));
      return VISIBLE_TO_GROUPS_JS.concat(userOpts);
    }

    function isResolvedStatJs(st) {
      const s = String(st || '').trim().toLowerCase();
      return s === 'closed' || s === 'resolved' || s === 'completed' || s === 'paid' || s === 'posted' || s === 'approved' || s === 'done';
    }

    const MIN_COMMENT_CHARS = 25;
    const DEFAULT_BEHAVIOR = { newItemPosition: 'start', postAddTargetScreen: 'stay' };
    function countChars(text) {
      return String(text || '').trim().length;
    }
    function hasSelText() {
      try {
        const s = window.getSelection();
        return Boolean(s && !s.isCollapsed && s.toString().trim().length > 0);
      } catch (e) { return false; }
    }
    function getDatedHtmlName() {
      return 'FinLedger_' + new Date().toISOString().slice(0, 10) + '.html';
    }
    function cleanSeg(val, fb) {
      const s = String(val ?? '').trim().replace(/\\//g, '-').replace(/[^a-zA-Z0-9._-]+/g, '_').replace(/_+/g, '_').replace(/^_+|_+$/g, '');
      return s || fb || 'NA';
    }
    function fmtQueryPdfName(q) {
      const amt = Number(q && q.amount);
      const amtStr = Number.isFinite(amt) ? amt.toFixed(2) : cleanSeg(q && q.amount, '0.00');
      return cleanSeg(q.company, 'CO') + '-' + cleanSeg(q.supplier, 'SUPPLIER').slice(0, 32) + '-' + cleanSeg(q.dateInvoice || new Date().toISOString().slice(0, 10), 'DATE') + '-' + cleanSeg(q.jobNumber, 'JOB') + '-' + cleanSeg(q.idQuery, 'QR') + '-' + amtStr + '.pdf';
    }
    function fmtRequestPdfName(r) {
      const amt = Number(r && r.amount);
      const amtStr = Number.isFinite(amt) ? amt.toFixed(2) : cleanSeg(r && r.amount, '0.00');
      return cleanSeg(r.company, 'CO') + '-' + cleanSeg(r.supplier, 'SUPPLIER').slice(0, 32) + '-' + cleanSeg(r.dateInvoice || new Date().toISOString().slice(0, 10), 'DATE') + '-' + cleanSeg(r.jobNumber, 'JOB') + '-' + cleanSeg(r.idRequest, 'REQ') + '-' + amtStr + '.pdf';
    }
    function fmtDraftPdfName(d) {
      const dt = String((d && d.createdAt) || new Date().toISOString()).slice(0, 10);
      return cleanSeg(d.company, 'CO') + '-' + cleanSeg(d.supplier, 'SUPPLIER').slice(0, 32) + '-' + cleanSeg(dt, 'DATE') + '-' + cleanSeg(d.refAZ, 'REFAZ') + '-' + cleanSeg(d.invoiceCreditNo, 'INV') + '.pdf';
    }
    function fmtAdminPdfArchiveName(opts) {
      const o = opts || {};
      const amt = Number(o.amount);
      const amtStr = Number.isFinite(amt) ? amt.toFixed(2) : cleanSeg(o.amount, '0.00');
      return cleanSeg(o.supplier, 'SUPPLIER').slice(0, 32) + '-' + cleanSeg(o.company, 'CO') + '-' + cleanSeg(o.ticketId, 'ID') + '-' + amtStr + '-' + cleanSeg(o.typeQuery, 'QUERY').slice(0, 28) + '.pdf';
    }
    function backfillWorkbook(wb) {
      if (!wb.slaSettings) wb.slaSettings = INITIAL_WB.slaSettings;
      if (!wb.brandConfig) wb.brandConfig = INITIAL_WB.brandConfig;
      if (wb.brandConfig.groupName === undefined) wb.brandConfig.groupName = INITIAL_WB.brandConfig.groupName;
      if (wb.brandConfig.groupLogoUrl === undefined) wb.brandConfig.groupLogoUrl = INITIAL_WB.brandConfig.groupLogoUrl;
      if (!wb.fieldSchemas) wb.fieldSchemas = INITIAL_WB.fieldSchemas;
      if (!wb.behaviorSettings) wb.behaviorSettings = Object.assign({}, DEFAULT_BEHAVIOR, INITIAL_WB.behaviorSettings || {});
      if (!Array.isArray(wb.scenarioMatrix) || !wb.scenarioMatrix.length) wb.scenarioMatrix = JSON.parse(JSON.stringify(INITIAL_WB.scenarioMatrix || []));
      if (!wb.scenarioMatrix.some(sm => String(sm.concern || '').trim().toLowerCase() === 'invoice' && (sm.appliesTo === 'Query' || sm.appliesTo === 'Both'))) {
        wb.scenarioMatrix.unshift({ id: 'sm-invoice', concern: 'Invoice', typeQuery: 'Invoice Identification & Verification', appliesTo: 'Query', visibleTo: 'All Query Users', cells: { browseLinkPdf: 'required', nInvoice: 'required', dateInvoice: 'required', amount: 'required', jobNumber: 'optional', typeCharge: 'optional', differenceAmount: 'optional', comment: 'required' } });
      }
      if (!wb.scenarioMatrix.some(sm => sm.appliesTo === 'Draft')) {
        wb.scenarioMatrix.push({ id: 'sm-draft-default', concern: 'Invoice', typeQuery: 'Draft Pre-Posting', appliesTo: 'Draft', visibleTo: 'All Draft Users', cells: { browseLinkPdf: 'required', nInvoice: 'required', dateInvoice: 'hidden', amount: 'optional', jobNumber: 'optional', typeCharge: 'hidden', differenceAmount: 'hidden', comment: 'optional' } });
      }
      if (!Array.isArray(wb.savedSnapshots) || !wb.savedSnapshots.length) wb.savedSnapshots = JSON.parse(JSON.stringify(INITIAL_WB.savedSnapshots || []));
      if (!wb.activeSnapshotId && wb.savedSnapshots.length) wb.activeSnapshotId = wb.savedSnapshots[0].id;
      if (!Array.isArray(wb.ediTransactions)) wb.ediTransactions = JSON.parse(JSON.stringify(INITIAL_WB.ediTransactions || []));
      if (!Array.isArray(wb.decisions)) wb.decisions = JSON.parse(JSON.stringify(INITIAL_WB.decisions || []));
      if (!Array.isArray(wb.queryTypes)) wb.queryTypes = [];
      if (!wb.queryTypes.some(qt => String(qt.typeQuery || '').trim().toLowerCase() === 'invoice')) {
        wb.queryTypes.unshift({ id: 'qt-6', concern: 'Invoice', typeQuery: 'Invoice' });
      }
      if (!Array.isArray(wb.statuses)) wb.statuses = [];
      if (!wb.statuses.some(s => String(s.typeStatut || '').trim().toLowerCase() === 'drafted')) {
        wb.statuses.push({ id: 'st-7', typeStatut: 'Drafted', requireComment: true, minCommentChars: 25, requireRefAz: true, exigibleFields: ['comment', 'refAZ'] });
      }
      wb.statuses = wb.statuses.map(s => {
        const isDrafted = String(s.typeStatut || '').trim().toLowerCase() === 'drafted';
        return Object.assign({}, s, {
          requireComment: s.requireComment !== undefined ? Boolean(s.requireComment) : true,
          minCommentChars: Number(s.minCommentChars) > 0 ? Number(s.minCommentChars) : MIN_COMMENT_CHARS,
          requireRefAz: Boolean(s.requireRefAz) || isDrafted
        });
      });
      wb.queries = (wb.queries || []).map((q, i) => {
        const std = q.pdfFileName && q.pdfFileName.includes(q.idQuery) ? q.pdfFileName : fmtQueryPdfName(q);
        const hist = Array.isArray(q.statusHistory) && q.statusHistory.length ? q.statusHistory : [
          { id: 'sh-' + (q.id || i) + '-0', fromStatus: 'Created', toStatus: q.statut || 'New', changedAt: q.dateHourQuery || new Date().toISOString().replace('T',' ').slice(0,19), changedBy: q.createdBy || q.responsable || 'System', note: 'Initial registration (' + (q.nInvoice || '') + ')' }
        ];
        return Object.assign({}, q, { pdfFileName: std, statusHistory: hist });
      });
      wb.requests = (wb.requests || INITIAL_WB.requests || []).map((r, i) => {
        const std = r.pdfFileName && r.pdfFileName.includes(r.idRequest) ? r.pdfFileName : fmtRequestPdfName(r);
        const hist = Array.isArray(r.statusHistory) && r.statusHistory.length ? r.statusHistory : [
          { id: 'sh-req-' + (r.id || i) + '-0', fromStatus: 'Created', toStatus: r.statut || 'New', changedAt: r.dateHourRequest || new Date().toISOString().replace('T',' ').slice(0,19), changedBy: r.createdBy || r.responsable || 'System', note: 'Initial request registration (' + (r.nInvoice || '') + ')' }
        ];
        return Object.assign({}, r, { pdfFileName: std, statusHistory: hist });
      });
      wb.drafts = (wb.drafts || []).map((d, i) => {
        const hist = Array.isArray(d.statusHistory) && d.statusHistory.length ? d.statusHistory : [
          { id: 'sh-drf-' + (d.id || i) + '-0', fromStatus: 'Created', toStatus: d.statut || 'New', changedAt: (d.createdAt || new Date().toISOString()).replace('T',' ').slice(0,19), changedBy: d.createdBy || 'System', note: 'Draft pre-posting registered (' + (d.refAZ || '') + ')' }
        ];
        return Object.assign({}, d, { statut: d.statut || 'New', statusHistory: hist, pdfFileName: d.pdfFileName && d.pdfFileName.includes(d.refAZ) ? d.pdfFileName : fmtDraftPdfName(d) });
      });
      return wb;
    }

    function extractDtFile(dt) {
      if (!dt) return null;
      if (dt.files && dt.files.length) return dt.files[0];
      if (dt.items && dt.items.length) {
        for (let i = 0; i < dt.items.length; i++) {
          if (dt.items[i].kind === 'file') {
            const f = dt.items[i].getAsFile();
            if (f) return f;
          }
        }
      }
      return null;
    }

    if (typeof window !== 'undefined' && !window._finledgerGlobalBound) {
      window._finledgerGlobalBound = true;
      // Legacy page-wide single-file PDF drag-to-form removed in favor of Dashboard Document Basket.
      window.addEventListener('dragover', (e) => {
        if (e.dataTransfer && e.dataTransfer.types && Array.from(e.dataTransfer.types).includes('Files')) {
          const inBasket = e.target && e.target.closest && e.target.closest('#basketDropZone');
          if (!inBasket) e.preventDefault();
        }
      });
      window.addEventListener('drop', (e) => {
        if (e.dataTransfer && e.dataTransfer.types && Array.from(e.dataTransfer.types).includes('Files')) {
          const inBasket = e.target && e.target.closest && e.target.closest('#basketDropZone');
          if (!inBasket) e.preventDefault();
        }
      });
      window.addEventListener('resize', () => {
        if (THEME_MENU_OPEN && typeof window.positionThemePop === 'function') window.positionThemePop();
      });
      document.addEventListener('keydown', (e) => {
        if ((e.ctrlKey || e.metaKey) && String(e.key || '').toLowerCase() === 'k') {
          e.preventDefault();
          const hi = document.getElementById('hdrSearchIn');
          if (hi) { hi.focus(); hi.select(); }
          return;
        }
        if (e.key === 'Escape') {
          if (HDR_SEARCH_OPEN) { HDR_SEARCH_OPEN = false; renderHdrSearchDrop(); }
          if (THEME_MENU_OPEN) { THEME_MENU_OPEN = false; render(); }
          if (TOTAL_VIEW_TARGET) { window.closeTotalViewModal(); }
          return;
        }
        const t = e.target;
        const tag = t && t.tagName ? t.tagName.toLowerCase() : '';
        if (tag === 'input' || tag === 'textarea' || tag === 'select' || (t && t.isContentEditable)) return;
        if (e.key === 'ArrowLeft' && typeof window.swipeActiveDossier === 'function') {
          if (window.swipeActiveDossier(-1)) e.preventDefault();
        } else if (e.key === 'ArrowRight' && typeof window.swipeActiveDossier === 'function') {
          if (window.swipeActiveDossier(1)) e.preventDefault();
        }
      });
      document.addEventListener('mousedown', (e) => {
        const wrap = document.getElementById('hdrSearchWrap');
        if (wrap && !wrap.contains(e.target) && HDR_SEARCH_OPEN) {
          HDR_SEARCH_OPEN = false;
          renderHdrSearchDrop();
        }
        const tw = document.getElementById('hdrThemeWrap');
        if (tw && !tw.contains(e.target) && THEME_MENU_OPEN) {
          THEME_MENU_OPEN = false;
          render();
        }
      });
    }

    function getActiveTheme() { return THEMES_30.find(t => t.id === THEME_ID) || THEMES_30[0]; }
    function getActiveSize() { return SIZE_SCALES.find(s => s.key === SIZE_SCALE) || SIZE_SCALES[2]; }

    function emptyNqLine() {
      return { browseLinkPdf: '', pdfId: '', pdfFileName: '', nInvoice: '', dateInvoice: '', amount: '', typeQuery: '', jobNumber: '', typeCharge: '', differenceAmount: '', comment: '' };
    }
    function emptyNrLine() {
      return { browseLinkPdf: '', pdfId: '', pdfFileName: '', nInvoice: '', dateInvoice: '', amount: '', typeRequest: '', jobNumber: '', typeCharge: '', differenceAmount: '', comment: '' };
    }

    function esc(v) {
      return String(v ?? '').replace(/&/g,'&amp;').replace(/</g,'&lt;').replace(/>/g,'&gt;').replace(/"/g,'&quot;');
    }
    function escXml(v) {
      return String(v ?? '').replace(/&/g,'&amp;').replace(/</g,'&lt;').replace(/>/g,'&gt;').replace(/"/g,'&quot;').replace(/'/g,'&apos;');
    }

    function getSla() {
      return WB.slaSettings || { queryWarningDays: 5, queryCriticalDays: 10, draftWarningDays: 3, draftCriticalDays: 7 };
    }

    function getAgeDays(dateStr) {
      if (!dateStr) return 0;
      const parsed = Date.parse(String(dateStr).includes('T') ? dateStr : String(dateStr).replace(' ', 'T'));
      if (Number.isNaN(parsed)) return 0;
      return Math.max(0, Math.floor((Date.now() - parsed) / 86400000));
    }

    function getQuerySla(dateStr, statut) {
      const days = getAgeDays(dateStr);
      const sla = getSla();
      if (String(statut || '').toLowerCase() === 'closed') return { days, level: 'closed' };
      if (days >= sla.queryCriticalDays) return { days, level: 'critical' };
      if (days >= sla.queryWarningDays) return { days, level: 'warning' };
      return { days, level: 'normal' };
    }

    function getDraftSla(createdAt) {
      const days = getAgeDays(createdAt);
      const sla = getSla();
      if (days >= sla.draftCriticalDays) return { days, level: 'critical' };
      if (days >= sla.draftWarningDays) return { days, level: 'warning' };
      return { days, level: 'normal' };
    }

    function slaRowCls(level, selected) {
      if (selected) return 'sel-row';
      if (level === 'critical') return 'sla-crit';
      if (level === 'warning') return 'sla-warn';
      return '';
    }
    function slaTxtCls(level) {
      if (level === 'critical') return 'sla-txt-crit';
      if (level === 'warning') return 'sla-txt-warn';
      if (level === 'closed') return 'sla-txt-closed';
      return 'sla-txt-ok';
    }

    function getStatusRule(statName) {
      const norm = String(statName || '').trim().toLowerCase();
      const row = (WB.statuses || []).find(s => String(s.typeStatut || '').trim().toLowerCase() === norm);
      const isDrafted = norm === 'drafted';
      return {
        requireComment: row && row.requireComment !== undefined ? Boolean(row.requireComment) : true,
        minCommentChars: row && Number(row.minCommentChars) > 0 ? Number(row.minCommentChars) : MIN_COMMENT_CHARS,
        requireRefAz: (row && Boolean(row.requireRefAz)) || isDrafted
      };
    }

    function validateStatusTransition(statName, comment, refAZ) {
      const r = getStatusRule(statName);
      const cc = countChars(comment);
      if (r.requireComment && cc < r.minCommentChars) {
        return 'Statut "' + statName + '" requires a comment of at least ' + r.minCommentChars + ' characters (currently ' + cc + ').';
      }
      if (r.requireRefAz && !String(refAZ || '').trim()) {
        return 'Statut "' + statName + '" requires a Ref AZ before saving.';
      }
      return '';
    }

    function getUniqueConcerns() {
      const set = new Set(['Invoice', 'Account', 'Ops', 'Sales']);
      (WB.queryTypes || []).forEach(qt => { const c = String(qt.concern || '').trim(); if (c) set.add(c); });
      (WB.scenarioMatrix || []).forEach(sm => { const c = String(sm.concern || '').trim(); if (c) set.add(c); });
      return Array.from(set);
    }

    function getCompanySuppliers(company) {
      const list = WB.suppliers || [];
      if (!company) return list;
      const norm = String(company).trim().toLowerCase();
      return list.filter(s => String(s.company || '').trim().toLowerCase() === norm);
    }

    function getCompanyTeams(company) {
      const list = WB.teams || [];
      if (!company) return list;
      const norm = String(company).trim().toLowerCase();
      const sub = list.filter(t => String(t.company || '').trim().toLowerCase() === norm);
      return sub.length ? sub : list;
    }

    function getCompanyResponsible(company, team) {
      const list = WB.responsible || [];
      if (team) {
        const normT = String(team).trim().toLowerCase();
        const byTeam = list.filter(r => String(r.team || '').trim().toLowerCase() === normT);
        if (byTeam.length) return byTeam;
      }
      if (company) {
        const compTeams = new Set(getCompanyTeams(company).map(t => String(t.codeAzyra || '').trim().toLowerCase()));
        const byComp = list.filter(r => compTeams.has(String(r.team || '').trim().toLowerCase()));
        if (byComp.length) return byComp;
      }
      return list;
    }

    function getConcernQueryTypes(concern) {
      const list = WB.queryTypes || [];
      if (!concern) return list;
      const norm = String(concern).trim().toLowerCase();
      const out = list.filter(qt => String(qt.concern || '').trim().toLowerCase() === norm);
      (WB.scenarioMatrix || []).forEach(sm => {
        if (String(sm.concern || '').trim().toLowerCase() === norm && sm.typeQuery && !out.some(x => String(x.typeQuery || '').trim().toLowerCase() === String(sm.typeQuery).trim().toLowerCase())) {
          out.push({ id: 'smqt-' + sm.id, concern: sm.concern, typeQuery: sm.typeQuery });
        }
      });
      return out.length ? out : list;
    }

    function saveUiState() {
      sbScheduleUiPrefsSync();
    }

    /* Handle persistence in IndexedDB */
    function openHandleDb() {
      return new Promise((resolve, reject) => {
        const req = indexedDB.open(HANDLE_DB_NAME, 1);
        req.onupgradeneeded = () => { if (!req.result.objectStoreNames.contains('handles')) req.result.createObjectStore('handles'); };
        req.onsuccess = () => resolve(req.result);
        req.onerror = () => reject(req.error);
      });
    }
    async function persistHandle(key, handle) {
      try {
        const db = await openHandleDb();
        await new Promise((resolve) => {
          const tx = db.transaction('handles', 'readwrite');
          tx.objectStore('handles').put(handle, key);
          tx.oncomplete = () => resolve();
          tx.onerror = () => resolve();
        });
      } catch (e) {}
    }
    async function readPersistedHandle(key) {
      try {
        const db = await openHandleDb();
        return await new Promise((resolve) => {
          const tx = db.transaction('handles', 'readonly');
          const req = tx.objectStore('handles').get(key);
          req.onsuccess = () => resolve(req.result || null);
          req.onerror = () => resolve(null);
        });
      } catch (e) { return null; }
    }
    async function ensureWritePerm(handle, ask) {
      try {
        if (!handle || !handle.queryPermission) return Boolean(handle);
        const st = await handle.queryPermission({ mode: 'readwrite' });
        if (st === 'granted') return true;
        if (ask && handle.requestPermission) {
          return (await handle.requestPermission({ mode: 'readwrite' })) === 'granted';
        }
        return false;
      } catch (e) { return false; }
    }
    async function restoreHandles() {
      LOCAL_DIR_HANDLE = await readPersistedHandle('localFolder');
      ACTIVE_HTML_HANDLE = await readPersistedHandle('activeHtml');
      if (!ACTIVE_HTML_HANDLE && LOCAL_DIR_HANDLE && (await ensureWritePerm(LOCAL_DIR_HANDLE, false))) {
        try { ACTIVE_HTML_HANDLE = await LOCAL_DIR_HANDLE.getFileHandle(getDatedHtmlName(), { create: false }); } catch (e) {}
      }
      render();
    }

    function rebuildSelfHtml() {
      const coreEl = document.getElementById('finledgerCore');
      let scriptText = coreEl ? coreEl.textContent : '';
      const uiPayload = {
        activeScreen: ACTIVE_SCREEN,
        viewMode: VIEW_MODE,
        activeDimension: ACTIVE_DIM,
        selectedViewItem: SELECTED_VIEW_ITEM,
        themeId: THEME_ID,
        sizeScale: SIZE_SCALE,
        layoutStyle: LAYOUT_STYLE
      };
      const safeHtmlWb = emptyWorkbookShell();
      const block =
        '/*__STATE_JSON_START__*/\\n' +
        '    const INITIAL_WB = ' + JSON.stringify(safeHtmlWb).replace(/</g, '\\\\u003c') + ';\\n' +
        '    const INITIAL_UI_STATE = ' + JSON.stringify(uiPayload).replace(/</g, '\\\\u003c') + ';\\n' +
        '    const INITIAL_SUPABASE_ANON_KEY = ' + JSON.stringify(isSupabaseConfigured() ? SUPABASE_ANON_KEY : '').replace(/</g, '\\\\u003c') + ';\\n' +
        '    /*__STATE_JSON_END__*/';
      scriptText = scriptText.replace(/\\/\\*__STATE_JSON_START__\\*\\/[\\s\\S]*?\\/\\*__STATE_JSON_END__\\*\\//, () => block);
      const headHtml = document.head.innerHTML;
      const bodyShell =
        '  <div id="appRoot"></div>\\n' +
        '  <div id="totalViewModal" class="modal-bg hidden"><div class="modal-box" style="max-width:1100px;height:88vh;"><div class="modal-head"><div><strong id="tvModalTitle">Ticket Identification Dossier</strong><div id="tvModalSub" class="mono" style="font-size:11px;color:#cbd5e1;"></div></div><div style="display:flex;gap:8px;align-items:center;"><button id="tvOpenRegBtn" type="button" class="btn-primary hidden">Open in Module Register</button><button type="button" class="btn-dark" onclick="closeTotalViewModal()">Close</button></div></div><div id="tvModalBody" style="flex:1;overflow-y:auto;padding:14px;background:#f8fafc;"></div></div></div>\\n' +
        '  <div id="pdfModal" class="modal-bg hidden"><div class="modal-box" style="height:82vh;"><div class="modal-head"><div><strong id="pdfModalTitle">PDF Preview</strong><div id="pdfModalPath" class="mono" style="font-size:11px;color:#cbd5e1;"></div></div><div style="display:flex;gap:8px;"><a id="pdfDownloadLink" class="btn-primary hidden" style="text-decoration:none;">Download PDF</a><button type="button" class="btn-dark" onclick="closePdfModal()">Close</button></div></div><div id="pdfModalBody" style="flex:1;background:#e2e8f0;display:flex;align-items:center;justify-content:center;"></div></div></div>\\n' +
        '  <div id="helpModal" class="modal-bg hidden"><div class="modal-box"><div class="modal-head"><div id="helpBannerBrand"></div><button type="button" class="btn-dark" onclick="closeHelpModal()">Close</button></div><div id="helpModalBody" style="padding:20px;overflow-y:auto;background:#f8fafc;"></div></div></div>\\n' +
        '  <div id="copyFloatBar" class="copy-bar hidden"><span id="copyFloatPreview" class="cb-txt mono"></span><button type="button" class="btn-primary" style="padding:3px 8px;font-size:11px;" onclick="copyActiveSelection()">Copy</button><button type="button" class="btn-dark" style="padding:2px 6px;font-size:11px;" onclick="hideCopyBar()">X</button></div>\\n' +
        '  <div id="copyToast" class="copy-toast hidden"></div>\\n' +
        '  <script id="finledgerCore">' + scriptText + '<' + '/script>';
      return '<!doctype html>\\n<html lang="en">\\n<head>\\n' + headHtml + '\\n</head>\\n<body>\\n' + bodyShell + '\\n</body>\\n</html>';
    }

    async function autoSyncHtmlInPlace() {
      if (!CURRENT_USER || CURRENT_USER.role !== 'admin') return;
      saveUiState();
      const datedName = getDatedHtmlName();
      try {
        if (ACTIVE_HTML_HANDLE && (await ensureWritePerm(ACTIVE_HTML_HANDLE, false))) {
          if (typeof ACTIVE_HTML_HANDLE.move === 'function' && ACTIVE_HTML_HANDLE.name !== datedName) {
            try { await ACTIVE_HTML_HANDLE.move(datedName); } catch (e) {}
          }
          const wr = await ACTIVE_HTML_HANDLE.createWritable();
          await wr.write(rebuildSelfHtml());
          await wr.close();
          SYNC_NOTICE = 'Auto-saved in place: ' + ACTIVE_HTML_HANDLE.name;
          const b = document.getElementById('syncBadge'); if (b) b.textContent = SYNC_NOTICE;
          return;
        }
        if (LOCAL_DIR_HANDLE && (await ensureWritePerm(LOCAL_DIR_HANDLE, false))) {
          const fh = await LOCAL_DIR_HANDLE.getFileHandle(datedName, { create: true });
          ACTIVE_HTML_HANDLE = fh;
          await persistHandle('activeHtml', fh);
          const wr = await fh.createWritable();
          await wr.write(rebuildSelfHtml());
          await wr.close();
          SYNC_NOTICE = 'Auto-saved in place: ' + LOCAL_DIR_HANDLE.name + '/' + fh.name;
          const b = document.getElementById('syncBadge'); if (b) b.textContent = SYNC_NOTICE;
        }
      } catch (e) {}
    }

    function scheduleAutoSaveHtml() {
      saveUiState();
      if (AUTO_SAVE_TIMER) clearTimeout(AUTO_SAVE_TIMER);
      AUTO_SAVE_TIMER = setTimeout(() => { void autoSyncHtmlInPlace(); }, 300);
    }

    async function saveWorkbook() {
      scheduleAutoSaveHtml();
    }

    /* Clipboard selection + copy everywhere */
    async function writeClipboard(txt) {
      const clean = String(txt || '').trim();
      if (!clean) return false;
      try {
        if (navigator.clipboard && window.isSecureContext) { await navigator.clipboard.writeText(clean); return true; }
      } catch (e) {}
      try {
        const ta = document.createElement('textarea');
        ta.value = clean; ta.setAttribute('readonly', '');
        ta.style.position = 'fixed'; ta.style.left = '-9999px';
        document.body.appendChild(ta); ta.select();
        const ok = document.execCommand('copy');
        document.body.removeChild(ta);
        return ok;
      } catch (e) { return false; }
    }
    window.hideCopyBar = () => {
      LAST_SELECTED_TEXT = '';
      const bar = document.getElementById('copyFloatBar');
      if (bar) bar.classList.add('hidden');
    };
    window.copyActiveSelection = async () => {
      if (!LAST_SELECTED_TEXT) return;
      const ok = await writeClipboard(LAST_SELECTED_TEXT);
      if (ok) {
        const t = document.getElementById('copyToast');
        if (t) {
          const prev = LAST_SELECTED_TEXT.length > 40 ? LAST_SELECTED_TEXT.slice(0, 40) + '...' : LAST_SELECTED_TEXT;
          t.textContent = 'Copied to clipboard: "' + prev + '"';
          t.classList.remove('hidden');
          setTimeout(() => t.classList.add('hidden'), 2200);
        }
      }
    };
    function inspectSelectionForBar() {
      const bar = document.getElementById('copyFloatBar');
      const prevEl = document.getElementById('copyFloatPreview');
      if (!bar || !prevEl) return;
      const ae = document.activeElement;
      let txt = '', rect = null;
      if (ae && (ae.tagName === 'INPUT' || ae.tagName === 'TEXTAREA') && typeof ae.selectionStart === 'number' && ae.selectionEnd > ae.selectionStart) {
        txt = ae.value.slice(ae.selectionStart, ae.selectionEnd).trim();
        rect = ae.getBoundingClientRect();
      } else {
        const sel = window.getSelection();
        if (sel && !sel.isCollapsed) {
          txt = sel.toString().trim();
          if (txt && sel.rangeCount > 0) rect = sel.getRangeAt(0).getBoundingClientRect();
        }
      }
      if (!txt) { LAST_SELECTED_TEXT = ''; bar.classList.add('hidden'); return; }
      LAST_SELECTED_TEXT = txt;
      prevEl.textContent = txt;
      if (rect && (rect.width > 0 || rect.height > 0)) {
        bar.style.top = Math.max(12, Math.min(window.innerHeight - 54, rect.top - 44)) + 'px';
        bar.style.left = Math.max(12, Math.min(window.innerWidth - 310, rect.left)) + 'px';
      } else {
        bar.style.top = '64px'; bar.style.left = Math.max(16, window.innerWidth - 320) + 'px';
      }
      bar.classList.remove('hidden');
    }
    document.addEventListener('mouseup', () => {
      if (COPY_BAR_DOWN) { COPY_BAR_DOWN = false; return; }
      setTimeout(inspectSelectionForBar, 16);
    });
    document.addEventListener('keyup', () => setTimeout(inspectSelectionForBar, 16));
    document.addEventListener('selectionchange', () => {
      if (COPY_BAR_DOWN) return;
      if (SEL_DEBOUNCE_TMR) clearTimeout(SEL_DEBOUNCE_TMR);
      SEL_DEBOUNCE_TMR = setTimeout(() => {
        if (COPY_BAR_DOWN) return;
        const sel = window.getSelection();
        const ae = document.activeElement;
        const inInput = ae && (ae.tagName === 'INPUT' || ae.tagName === 'TEXTAREA') && ae.selectionEnd > ae.selectionStart;
        if ((!sel || sel.isCollapsed || !sel.toString().trim()) && !inInput) window.hideCopyBar();
        else inspectSelectionForBar();
      }, 80);
    });

    async function readPdfBinary(pdfId, fallbackId) {
      return await sbResolvePdfSignedUrl(pdfId, fallbackId);
    }

    async function renderInlinePdfInto(containerId, title, path, pdfId, fallbackId) {
      const box = document.getElementById(containerId);
      if (!box) return;
      if (pdfId || fallbackId) {
        const dataUrl = await readPdfBinary(pdfId, fallbackId);
        if (dataUrl) {
          box.innerHTML = '<iframe src="' + esc(dataUrl) + '" style="width:100%;height:100%;border:0;"></iframe>';
          return;
        }
      }
      box.innerHTML = '<div style="margin:auto;max-width:440px;background:#fff;padding:18px;border-radius:8px;border:1px solid #cbd5e1;text-align:center;"><strong>PDF Path Linked</strong><p class="mono" style="font-size:11px;word-break:break-all;color:#475569;">' + esc(path) + '</p><p style="font-size:11px;color:#64748b;margin:0;">Upload files into the Dashboard Document Basket to store and preview them directly.</p></div>';
    }

    async function renderStackedPdfsInto(containerId, items) {
      const box = document.getElementById(containerId);
      if (!box) return;
      const list = Array.isArray(items) ? items : [];
      if (!list.length) {
        box.innerHTML = '<div style="margin:auto;padding:24px;color:#64748b;">No attached PDFs.</div>';
        return;
      }
      box.style.display = 'flex';
      box.style.flexDirection = 'column';
      box.style.gap = '12px';
      box.style.overflowY = 'auto';
      box.style.padding = '12px';
      box.innerHTML = list.map((ln, idx) =>
        '<div style="border:1px solid #cbd5e1;border-radius:8px;background:#fff;overflow:hidden;flex-shrink:0;">' +
          '<div style="background:#0f172a;color:#fff;padding:6px 12px;display:flex;justify-content:space-between;align-items:center;font-size:11px;">' +
            '<strong>#' + (idx + 1) + ' · ' + esc(ln.label || ln.title || 'Document') + '</strong>' +
            '<span class="mono" style="color:#93c5fd;font-size:10px;">' + esc(ln.fileName || ln.path || '') + '</span>' +
          '</div>' +
          '<div id="' + esc(containerId) + '_sub_' + idx + '" style="height:520px;background:#e2e8f0;display:flex;align-items:center;justify-content:center;">Loading PDF...</div>' +
        '</div>'
      ).join('');
      for (let i = 0; i < list.length; i++) {
        await renderInlinePdfInto(containerId + '_sub_' + i, list[i].title || '', list[i].path || '', list[i].pdfId || '', list[i].fallbackId || '');
      }
    }

    window.toggleStackAllPdfs = (on) => {
      STACK_ALL_PDFS = Boolean(on);
      if (TOTAL_VIEW_TARGET) window.refreshTotalViewModalBody();
      else renderActiveView(document.getElementById('viewContent'));
    };

    function getAlphaSortedSuppliers(list, letter) {
      const sorted = (list || []).slice().sort((a, b) => String(a.supplierName || '').localeCompare(String(b.supplierName || ''), undefined, { sensitivity: 'base' }));
      if (!letter) return sorted;
      const u = String(letter).toUpperCase();
      return sorted.filter(s => String(s.supplierName || '').trim().toUpperCase().startsWith(u));
    }

    function getSupplierLetters(list) {
      const set = new Set();
      (list || []).forEach(s => {
        const ch = String(s.supplierName || '').trim().charAt(0).toUpperCase();
        if (ch >= 'A' && ch <= 'Z') set.add(ch);
      });
      return Array.from(set).sort();
    }

    function renderSuppAzSelectHtml(scopeKey, selectId, list, selectedVal, opts) {
      opts = opts || {};
      const letter = SUPP_AZ[scopeKey] || '';
      const letters = getSupplierLetters(list);
      const filtered = getAlphaSortedSuppliers(list, letter);
      const dis = opts.disabled ? 'disabled' : '';
      const req = opts.required ? 'required' : '';
      const onChangeJs = opts.onChange || '';
      const emptyLbl = opts.emptyLabel || (opts.allLabel ? opts.allLabel : 'Select...');
      return '<div style="display:flex;gap:4px;align-items:center;min-width:0;">' +
        '<select aria-label="Supplier A-Z filter" title="Filter suppliers A-Z" style="width:62px;flex-shrink:0;font-weight:700;padding:4px 4px;font-size:11px;" ' + (opts.disabled ? 'disabled' : '') + ' onchange="window.setSuppAz(\\'' + scopeKey + '\\',this.value)">' +
          '<option value="">A–Z</option>' +
          letters.map(l => '<option value="' + l + '" ' + (letter === l ? 'selected' : '') + '>' + l + '</option>').join('') +
        '</select>' +
        '<select id="' + esc(selectId) + '" style="flex:1;min-width:0;" ' + req + ' ' + dis + (onChangeJs ? ' onchange="' + onChangeJs + '"' : '') + '>' +
          '<option value="">' + esc(emptyLbl) + '</option>' +
          filtered.map(s => '<option value="' + esc(s.supplierName) + '" ' + (selectedVal === s.supplierName ? 'selected' : '') + '>' + esc(s.supplierName) + '</option>').join('') +
        '</select>' +
      '</div>';
    }

    window.setSuppAz = (scopeKey, letter) => {
      SUPP_AZ[scopeKey] = letter || '';
      if (scopeKey === 'bsk' && BASKET_WIZARD) { renderBasketWizardModal(); return; }
      if (scopeKey === 'nq' && typeof window.syncNqHead === 'function') window.syncNqHead();
      if (scopeKey === 'nr' && typeof window.syncNrHead === 'function') window.syncNrHead();
      renderActiveView(document.getElementById('viewContent'));
    };

    function getMatrixAuthorizedConcerns(scope) {
      const target = String(scope || 'Query').toLowerCase();
      const set = new Set();
      (WB.scenarioMatrix || []).forEach(sm => {
        const ap = String(sm.appliesTo || 'Both').toLowerCase();
        const ok = target === 'draft'
          ? (ap === 'draft' || ap === 'both')
          : target === 'request'
            ? (ap === 'request' || ap === 'both')
            : (ap === 'query' || ap === 'both');
        const c = String(sm.concern || '').trim();
        if (ok && c) set.add(c);
      });
      return Array.from(set).sort();
    }

    function fmtFileSizeShort(bytes) {
      const b = Number(bytes || 0);
      if (b < 1024) return b + ' B';
      if (b < 1048576) return (b / 1024).toFixed(1) + ' KB';
      return (b / 1048576).toFixed(1) + ' MB';
    }

    function calcBasketAgeHrs(isoStr) {
      if (!isoStr) return 0;
      const ms = Date.now() - new Date(String(isoStr).replace(' ', 'T')).getTime();
      return Number.isFinite(ms) && ms > 0 ? Math.round((ms / 3600000) * 10) / 10 : 0;
    }

    function renderBasketPanelHtml() {
      const pending = (WB.basketFiles || []).filter(f => f.status !== 'assigned');
      const canQ = canAccess('new_query');
      const canD = canAccess('draft');
      const canR = canAccess('new_request');

      // Group pending files by Company
      const compMap = new Map();
      (WB.companies || []).forEach(c => compMap.set(c.company, { company: c.company, code: c.codeAzyra || '', count: 0, sups: new Set() }));
      pending.forEach(f => {
        const co = String(f.company || '').trim() || 'Unassigned';
        if (!compMap.has(co)) compMap.set(co, { company: co, code: co === 'Unassigned' ? '—' : '', count: 0, sups: new Set() });
        const e = compMap.get(co);
        e.count++;
        e.sups.add(String(f.supplier || '').trim() || 'Unassigned Supplier');
      });
      const companyBaskets = Array.from(compMap.values()).sort((a, b) => (b.count - a.count) || a.company.localeCompare(b.company));

      // Supplier baskets for activeCompany
      const supMap = new Map();
      if (BASKET_ACTIVE_COMPANY) {
        (WB.suppliers || []).filter(s => s.company === BASKET_ACTIVE_COMPANY).forEach(s => {
          supMap.set(s.supplierName, { supplier: s.supplierName, count: 0, oldestHrs: 0 });
        });
        pending.forEach(f => {
          const co = String(f.company || '').trim() || 'Unassigned';
          if (co !== BASKET_ACTIVE_COMPANY) return;
          const sup = String(f.supplier || '').trim() || 'Unassigned Supplier';
          if (!supMap.has(sup)) supMap.set(sup, { supplier: sup, count: 0, oldestHrs: 0 });
          const e = supMap.get(sup);
          e.count++;
          const hrs = calcBasketAgeHrs(f.uploadedAt);
          if (hrs > e.oldestHrs) e.oldestHrs = hrs;
        });
      }
      const supplierBaskets = Array.from(supMap.values()).sort((a, b) => (b.count - a.count) || a.supplier.localeCompare(b.supplier));

      // Visible items at Level 3
      const visibleItems = (BASKET_ACTIVE_COMPANY && BASKET_ACTIVE_SUPPLIER)
        ? pending.filter(f => (String(f.company || '').trim() || 'Unassigned') === BASKET_ACTIVE_COMPANY && (String(f.supplier || '').trim() || 'Unassigned Supplier') === BASKET_ACTIVE_SUPPLIER)
        : [];
      const validSel = BASKET_SEL.filter(id => visibleItems.some(p => p.id === id));
      BASKET_SEL = validSel;
      const selCount = validSel.length;
      const activePreviewFile = visibleItems.find(p => p.id === BASKET_PREVIEW_ID)
        || (validSel.length ? visibleItems.find(p => p.id === validSel[BASKET_PREVIEW_IDX] || p.id === validSel[0]) : null)
        || visibleItems[0] || null;
      if (activePreviewFile) BASKET_PREVIEW_ID = activePreviewFile.id;
      if (BASKET_ACTIVE_COMPANY && BASKET_ACTIVE_SUPPLIER) {
        setTimeout(() => { if (typeof window.loadBasketInlinePreview === 'function') window.loadBasketInlinePreview(); }, 0);
      }

      const levelTitle = BASKET_ACTIVE_SUPPLIER
        ? BASKET_ACTIVE_COMPANY + ' &rarr; ' + BASKET_ACTIVE_SUPPLIER
        : BASKET_ACTIVE_COMPANY
          ? BASKET_ACTIVE_COMPANY
          : 'All Company Baskets';
      const levelCount = BASKET_ACTIVE_SUPPLIER
        ? visibleItems.length
        : BASKET_ACTIVE_COMPANY
          ? pending.filter(f => (String(f.company || '').trim() || 'Unassigned') === BASKET_ACTIVE_COMPANY).length
          : pending.length;

      const sizeGridStyle = BASKET_VIEW_SIZE === 'list'
        ? 'display:flex;flex-direction:column;gap:6px;'
        : BASKET_VIEW_SIZE === 'small'
          ? 'display:grid;grid-template-columns:repeat(auto-fill,minmax(145px,1fr));gap:6px;'
          : BASKET_VIEW_SIZE === 'large'
            ? 'display:grid;grid-template-columns:repeat(auto-fill,minmax(270px,1fr));gap:10px;'
            : BASKET_VIEW_SIZE === 'xl'
              ? 'display:grid;grid-template-columns:repeat(auto-fill,minmax(340px,1fr));gap:12px;'
              : 'display:grid;grid-template-columns:repeat(auto-fill,minmax(210px,1fr));gap:8px;';

      const dropModalHtml = BASKET_DROP_MODAL ? (() => {
        const dSups = getCompanySuppliers(BASKET_DROP_MODAL.company);
        return '<div style="position:fixed;inset:0;z-index:90;background:rgba(15,23,42,0.7);display:flex;align-items:center;justify-content:center;padding:16px;">' +
          '<div style="background:#fff;border-radius:10px;max-width:460px;width:100%;overflow:hidden;box-shadow:0 20px 50px rgba(0,0,0,0.4);">' +
            '<div style="background:#0f172a;color:#fff;padding:10px 14px;display:flex;justify-content:space-between;align-items:center;"><strong>Select Company &amp; Supplier Basket</strong><button type="button" class="btn-dark" style="padding:2px 8px;font-size:11px;" onclick="BASKET_DROP_MODAL=null;renderActiveView(document.getElementById(\\'viewContent\\'))">&times;</button></div>' +
            '<div style="padding:14px;display:flex;flex-direction:column;gap:10px;">' +
              '<div style="font-size:11px;color:#334155;">Drop <strong>' + BASKET_DROP_MODAL.files.length + ' file(s)</strong> into the correct basket so Company &amp; Supplier are already identified:</div>' +
              '<div class="field"><label>1. Company *</label><select onchange="BASKET_DROP_MODAL.company=this.value;BASKET_DROP_MODAL.supplier=\\'\\';renderActiveView(document.getElementById(\\'viewContent\\'))"><option value="">Select Company...</option>' + (WB.companies || []).map(c => '<option value="' + esc(c.company) + '" ' + (BASKET_DROP_MODAL.company === c.company ? 'selected' : '') + '>' + esc(c.company) + '</option>').join('') + '</select></div>' +
              '<div class="field"><label>2. Supplier *</label><select ' + (!BASKET_DROP_MODAL.company ? 'disabled' : '') + ' onchange="BASKET_DROP_MODAL.supplier=this.value;renderActiveView(document.getElementById(\\'viewContent\\'))"><option value="">' + (BASKET_DROP_MODAL.company ? 'Select Supplier...' : 'Select Company first...') + '</option>' + dSups.map(s => '<option value="' + esc(s.supplierName) + '" ' + (BASKET_DROP_MODAL.supplier === s.supplierName ? 'selected' : '') + '>' + esc(s.supplierName) + '</option>').join('') + '</select></div>' +
              '<div style="display:flex;justify-content:flex-end;gap:8px;padding-top:6px;">' +
                '<button type="button" class="btn-light" onclick="BASKET_DROP_MODAL=null;renderActiveView(document.getElementById(\\'viewContent\\'))">Cancel</button>' +
                '<button type="button" class="btn-primary" ' + ((!BASKET_DROP_MODAL.company || !BASKET_DROP_MODAL.supplier) ? 'disabled' : '') + ' onclick="window.confirmBasketDropUpload()">Upload Into Basket</button>' +
              '</div>' +
            '</div>' +
          '</div>' +
        '</div>';
      })() : '';

      return '<section ondragenter="event.preventDefault();event.stopPropagation();" ondragover="event.preventDefault();event.stopPropagation();this.style.borderColor=\\'#2563eb\\'" ondragleave="if(event.currentTarget===event.target)this.style.borderColor=\\'#cbd5e1\\'" ondrop="window.handleBasketDrop(event)" class="panel d-surface" style="margin-bottom:0;border:2px solid #cbd5e1;overflow:hidden;min-height:66vh;display:flex;flex-direction:column;">' +
        '<div class="panel-head d-head" style="padding:9px 14px;flex-wrap:wrap;gap:8px;background:#0f172a;color:#fff;">' +
          '<div style="display:flex;align-items:center;gap:8px;flex-wrap:wrap;">' +
            ((BASKET_ACTIVE_COMPANY || BASKET_ACTIVE_SUPPLIER) ? '<button type="button" class="btn-dark" style="padding:3px 8px;font-size:11px;" onclick="window.basketGoBack()">&larr; Return</button>' : '') +
            '<div><h3 style="font-size:13px;font-weight:800;margin:0;">' + levelTitle + ' <span class="mono" style="font-size:11px;color:#93c5fd;">(' + levelCount + ' pending)</span></h3>' +
            '<p style="font-size:10px;opacity:0.8;margin:2px 0 0;">Drop files ANYWHERE inside &middot; 3-level Company &rarr; Supplier &rarr; Files Basket &middot; Click any file for 30% Live Side Preview</p></div>' +
          '</div>' +
          '<div style="display:flex;gap:6px;flex-wrap:wrap;align-items:center;">' +
            (BASKET_ACTIVE_SUPPLIER ? '<select title="Thumbnail Size" style="font-size:11px;padding:3px 6px;border-radius:4px;color:#0f172a;background:#fff;" onchange="BASKET_VIEW_SIZE=this.value;renderActiveView(document.getElementById(\\'viewContent\\'))">' + [['list','List'],['small','Small'],['medium','Medium'],['large','Large'],['xl','XL Preview']].map(sz => '<option value="'+sz[0]+'" '+(BASKET_VIEW_SIZE===sz[0]?'selected':'')+'>Size: '+sz[1]+'</option>').join('') + '</select>' : '') +
            '<button type="button" class="btn-excel" style="padding:3px 9px;font-size:11px;" onclick="window.exportBasketReportExcel()">Export Basket Report</button>' +
            '<button type="button" class="btn-primary" style="background:#047857;padding:3px 9px;font-size:11px;" onclick="document.getElementById(\\'basketFileIn\\').click()">+ Upload Files</button>' +
            '<input id="basketFileIn" type="file" multiple accept=".pdf,.xlsx,.xls,.csv,.doc,.docx,.png,.jpg,.jpeg,.webp,.txt" class="hidden" onchange="window.handleBasketFilesInput(this)" />' +
          '</div>' +
        '</div>' +
        (!BASKET_ACTIVE_COMPANY
          ? '<div style="flex:1;padding:14px;background:#f8fafc;overflow-y:auto;">' +
              '<div style="display:grid;grid-template-columns:repeat(auto-fill,minmax(220px,1fr));gap:12px;">' +
                companyBaskets.map(cb =>
                  '<button type="button" onclick="BASKET_ACTIVE_COMPANY=\\'' + esc(cb.company).replace(/\\x27/g, "\\\\'") + '\\';BASKET_ACTIVE_SUPPLIER=\\'\\';BASKET_SEL=[];renderActiveView(document.getElementById(\\'viewContent\\'))" style="text-align:left;background:#fff;border:2px solid ' + (cb.count > 0 ? '#1d4ed8' : '#cbd5e1') + ';border-radius:10px;padding:16px;cursor:pointer;display:flex;flex-direction:column;gap:6px;">' +
                    '<div style="display:flex;justify-content:space-between;align-items:center;"><strong style="font-size:15px;font-weight:900;color:#0f172a;">' + esc(cb.company) + '</strong><span class="mono" style="background:' + (cb.count > 0 ? '#1d4ed8' : '#e2e8f0') + ';color:' + (cb.count > 0 ? '#fff' : '#475569') + ';padding:2px 8px;border-radius:12px;font-size:12px;font-weight:800;">' + cb.count + '</span></div>' +
                    '<div style="font-size:11px;color:#64748b;">' + cb.sups.size + ' supplier basket(s) with files &middot; Click to open</div>' +
                  '</button>'
                ).join('') +
              '</div>' +
              '<div style="margin-top:16px;border:2px dashed #94a3b8;border-radius:10px;padding:24px;text-align:center;color:#475569;font-size:12px;background:#fff;"><strong>Drop files anywhere in this large Basket space</strong> — a dialog will let you choose Company then Supplier automatically.</div>' +
            '</div>'
          : !BASKET_ACTIVE_SUPPLIER
            ? '<div style="flex:1;padding:14px;background:#f8fafc;overflow-y:auto;">' +
                '<div style="display:grid;grid-template-columns:repeat(auto-fill,minmax(240px,1fr));gap:10px;">' +
                  supplierBaskets.map(sb =>
                    '<button type="button" onclick="BASKET_ACTIVE_SUPPLIER=\\'' + esc(sb.supplier).replace(/\\x27/g, "\\\\'") + '\\';BASKET_SEL=[];BASKET_PREVIEW_ID=\\'\\';renderActiveView(document.getElementById(\\'viewContent\\'))" style="text-align:left;background:#fff;border:2px solid ' + (sb.count > 0 ? '#047857' : '#cbd5e1') + ';border-radius:10px;padding:14px;cursor:pointer;display:flex;flex-direction:column;gap:5px;">' +
                      '<div style="display:flex;justify-content:space-between;align-items:center;gap:8px;"><strong style="font-size:13px;font-weight:900;color:#0f172a;overflow:hidden;text-overflow:ellipsis;white-space:nowrap;">' + esc(sb.supplier) + '</strong><span class="mono" style="background:' + (sb.count > 0 ? '#047857' : '#e2e8f0') + ';color:' + (sb.count > 0 ? '#fff' : '#475569') + ';padding:2px 8px;border-radius:12px;font-size:11px;font-weight:800;">' + sb.count + '</span></div>' +
                      '<div style="font-size:10px;color:#64748b;">' + (sb.count > 0 ? 'Oldest waiting: ' + sb.oldestHrs + 'h' : 'Empty supplier basket') + ' &middot; Click to view files</div>' +
                    '</button>'
                  ).join('') +
                '</div>' +
              '</div>'
            : (selCount > 0
                ? '<div style="padding:7px 12px;background:#172554;color:#fff;display:flex;justify-content:space-between;align-items:center;gap:8px;flex-wrap:wrap;">' +
                    '<strong style="font-size:11px;">' + selCount + ' file' + (selCount > 1 ? 's' : '') + ' selected in ' + esc(BASKET_ACTIVE_COMPANY) + ' &rarr; ' + esc(BASKET_ACTIVE_SUPPLIER) + '</strong>' +
                    '<div style="display:flex;gap:5px;flex-wrap:wrap;align-items:center;">' +
                      (canQ ? '<button type="button" class="btn-primary" style="padding:4px 10px;font-size:11px;" onclick="window.openBasketWizard(\\'query\\')">Create Query (' + selCount + ')</button>' : '') +
                      (canD ? '<button type="button" class="btn-primary" style="background:#047857;padding:4px 10px;font-size:11px;" onclick="window.openBasketWizard(\\'draft\\')">Create Draft (' + selCount + ')</button>' : '') +
                      (canR ? '<button type="button" class="btn-primary" style="background:#6d28d9;padding:4px 10px;font-size:11px;" onclick="window.openBasketWizard(\\'request\\')">Create Request (' + selCount + ')</button>' : '') +
                      '<button type="button" class="btn-danger" style="padding:4px 9px;font-size:11px;" onclick="window.removeSelectedBasketFiles()">Delete Selected (' + selCount + ')</button>' +
                    '</div>' +
                  '</div>'
                : '') +
              '<div style="display:grid;grid-template-columns:minmax(0,7fr) minmax(260px,3fr);height:64vh;min-height:420px;border-top:1px solid #cbd5e1;flex:1;">' +
                '<div style="display:flex;flex-direction:column;min-width:0;min-height:0;border-right:1px solid #cbd5e1;background:#fff;">' +
                  '<div id="basketDropZone" style="padding:7px 12px;border-bottom:1px dashed #94a3b8;background:#f8fafc;display:flex;justify-content:space-between;align-items:center;gap:10px;flex-wrap:wrap;flex-shrink:0;">' +
                    '<div style="font-size:11px;color:#334155;"><strong>Drop files anywhere</strong> to add directly to <strong>' + esc(BASKET_ACTIVE_COMPANY) + ' &rarr; ' + esc(BASKET_ACTIVE_SUPPLIER) + '</strong></div>' +
                    '<div style="display:flex;gap:5px;flex-wrap:wrap;align-items:center;">' +
                      (visibleItems.length ? '<button type="button" class="btn-light" style="padding:3px 7px;font-size:10px;" onclick="window.basketSelectAllPending()">Select All (' + visibleItems.length + ')</button>' : '') +
                      (selCount ? '<button type="button" class="btn-light" style="padding:3px 7px;font-size:10px;" onclick="BASKET_SEL=[];renderActiveView(document.getElementById(\\'viewContent\\'))">Clear (' + selCount + ')</button>' : '') +
                    '</div>' +
                  '</div>' +
                  '<div style="flex:1;overflow-y:auto;padding:10px;">' +
                    (visibleItems.length
                      ? '<div style="' + sizeGridStyle + '">' +
                          visibleItems.map(bf => {
                            const isSel = BASKET_SEL.includes(bf.id);
                            const isActive = activePreviewFile && activePreviewFile.id === bf.id;
                            const isImg = /^image\\//i.test(bf.mimeType || '') || /\\.(png|jpe?g|webp)$/i.test(bf.fileName || '');
                            const badgeLbl = bf.fileType === 'pdf' ? 'PDF' : bf.fileType === 'excel' ? 'EXCEL' : isImg ? 'IMG' : 'FILE';
                            const badgeBg = bf.fileType === 'pdf' ? '#b91c1c' : bf.fileType === 'excel' ? '#047857' : isImg ? '#7c3aed' : '#475569';
                            const pad = BASKET_VIEW_SIZE === 'list' ? '5px 9px' : BASKET_VIEW_SIZE === 'small' ? '6px' : '9px';
                            return '<div onclick="window.focusBasketPreview(\\'' + esc(bf.id) + '\\')" style="cursor:pointer;border:' + (isActive ? '2px solid #2563eb' : isSel ? '1px solid #1d4ed8' : '1px solid #cbd5e1') + ';background:' + (isActive ? '#eff6ff' : isSel ? '#f0f9ff' : '#fff') + ';border-radius:7px;padding:' + pad + ';display:flex;align-items:center;gap:7px;font-size:11px;">' +
                              '<input type="checkbox" ' + (isSel ? 'checked' : '') + ' onclick="event.stopPropagation()" onchange="window.toggleBasketSel(\\'' + esc(bf.id) + '\\')" />' +
                              '<span class="mono" style="font-size:9px;font-weight:800;color:#fff;background:' + badgeBg + ';padding:2px 5px;border-radius:3px;text-transform:uppercase;flex-shrink:0;">' + badgeLbl + '</span>' +
                              '<div style="min-width:0;flex:1;">' +
                                '<div style="font-weight:700;overflow:hidden;text-overflow:ellipsis;white-space:nowrap;" title="' + esc(bf.fileName) + '">' + esc(bf.fileName) + '</div>' +
                                '<div class="mono" style="font-size:9px;color:#64748b;">' + fmtFileSizeShort(bf.sizeBytes) + ' &middot; ' + calcBasketAgeHrs(bf.uploadedAt) + 'h waiting</div>' +
                              '</div>' +
                              '<button type="button" style="border:0;background:transparent;color:#dc2626;font-weight:700;cursor:pointer;font-size:13px;padding:0 3px;" title="Remove from basket" onclick="event.stopPropagation();window.removeBasketFile(\\'' + esc(bf.id) + '\\')">&times;</button>' +
                            '</div>';
                          }).join('') +
                        '</div>'
                      : '<div style="height:100%;display:flex;flex-direction:column;align-items:center;justify-content:center;border:2px dashed #cbd5e1;border-radius:8px;color:#64748b;font-size:12px;text-align:center;padding:24px;"><strong>Supplier basket is empty</strong><span style="font-size:11px;margin-top:4px;">Drop PDF, Excel, Word, CSV, or image files anywhere here.</span></div>') +
                  '</div>' +
                '</div>' +
                '<div style="display:flex;flex-direction:column;min-width:0;min-height:0;background:#e2e8f0;">' +
                  '<div style="background:#0f172a;color:#fff;padding:7px 10px;display:flex;justify-content:space-between;align-items:center;gap:6px;flex-shrink:0;">' +
                    '<div style="min-width:0;flex:1;">' +
                      '<div style="font-size:10px;font-weight:800;letter-spacing:0.04em;color:#93c5fd;">Live Side Preview (30%)</div>' +
                      '<div class="mono" style="font-size:10px;overflow:hidden;text-overflow:ellipsis;white-space:nowrap;" title="' + esc(activePreviewFile ? activePreviewFile.fileName : '') + '">' + esc(activePreviewFile ? activePreviewFile.fileName : 'No file selected') + '</div>' +
                    '</div>' +
                    '<div style="display:flex;gap:4px;flex-shrink:0;">' +
                      (selCount > 1 ? '<button type="button" class="btn-dark" style="padding:2px 6px;font-size:10px;" onclick="window.stepBasketInlinePreview(-1)">&larr;</button><button type="button" class="btn-dark" style="padding:2px 6px;font-size:10px;" onclick="window.stepBasketInlinePreview(1)">&rarr;</button>' : '') +
                      (activePreviewFile ? '<button type="button" class="btn-primary" style="padding:2px 7px;font-size:10px;" onclick="window.previewBasketFile(\\'' + esc(activePreviewFile.id) + '\\')">Expand</button>' : '') +
                    '</div>' +
                  '</div>' +
                  '<div id="bskInlinePreviewBody" style="flex:1;min-height:0;display:flex;align-items:center;justify-content:center;padding:8px;overflow:auto;font-size:11px;color:#475569;">' + (activePreviewFile ? 'Loading preview...' : 'Click any file on the left to preview it right here.') + '</div>' +
                '</div>' +
              '</div>') +
        dropModalHtml +
      '</section>';
    }

    window.basketGoBack = () => {
      BASKET_SEL = [];
      BASKET_PREVIEW_ID = '';
      if (BASKET_ACTIVE_SUPPLIER) BASKET_ACTIVE_SUPPLIER = '';
      else BASKET_ACTIVE_COMPANY = '';
      renderActiveView(document.getElementById('viewContent'));
    };

    window.exportBasketReportExcel = () => {
      const rows = (WB.basketFiles || []).filter(f => f.status !== 'assigned');
      const header = ['File Name','Type','Company','Supplier','Uploaded At','Pending Hours','Uploaded By','Size Bytes'];
      const escCsv = (v) => '"' + String(v ?? '').replace(/"/g, '""') + '"';
      const csv = [header.map(escCsv).join(',')].concat(rows.map(f => [f.fileName, f.fileType, f.company || 'Unassigned', f.supplier || 'Unassigned Supplier', f.uploadedAt || '', calcBasketAgeHrs(f.uploadedAt), f.uploadedBy || '', f.sizeBytes || 0].map(escCsv).join(','))).join('\\r\\n');
      const blob = new Blob([csv], { type: 'text/csv;charset=utf-8;' });
      const a = document.createElement('a');
      a.href = URL.createObjectURL(blob);
      a.download = 'FinLedger_Basket_Report_' + new Date().toISOString().slice(0, 10) + '.csv';
      a.click();
    };

    window.focusBasketPreview = (id) => {
      BASKET_PREVIEW_ID = id;
      const idxInSel = BASKET_SEL.indexOf(id);
      if (idxInSel >= 0) BASKET_PREVIEW_IDX = idxInSel;
      renderActiveView(document.getElementById('viewContent'));
    };

    window.stepBasketInlinePreview = (delta) => {
      const pending = (WB.basketFiles || []).filter(f => f.status !== 'assigned');
      const selFiles = BASKET_SEL.map(id => pending.find(p => p.id === id)).filter(Boolean);
      const list = selFiles.length ? selFiles : pending;
      if (!list.length) return;
      const curIdx = list.findIndex(f => f.id === BASKET_PREVIEW_ID);
      const nextIdx = Math.max(0, Math.min(list.length - 1, (curIdx >= 0 ? curIdx : 0) + delta));
      BASKET_PREVIEW_IDX = nextIdx;
      BASKET_PREVIEW_ID = list[nextIdx].id;
      renderActiveView(document.getElementById('viewContent'));
    };

    window.loadBasketInlinePreview = async () => {
      const host = document.getElementById('bskInlinePreviewBody');
      if (!host) return;
      const pending = (WB.basketFiles || []).filter(f => f.status !== 'assigned');
      const cur = pending.find(p => p.id === BASKET_PREVIEW_ID) || pending[0];
      if (!cur) { host.innerHTML = 'Click any file on the left to preview it right here.'; return; }
      const url = await sbResolveBasketFileUrl(cur);
      if (!document.getElementById('bskInlinePreviewBody')) return;
      if (!url) {
        host.innerHTML = '<div style="background:#fff;padding:14px;border-radius:8px;font-size:11px;color:#475569;text-align:center;"><strong>' + esc(cur.fileName) + '</strong><p style="margin:6px 0 0;">Preview unavailable offline.</p></div>';
        return;
      }
      const isImg = /^image\\//i.test(cur.mimeType || '') || /\\.(png|jpe?g|webp)$/i.test(cur.fileName || '');
      const isCsv = /\\.csv$/i.test(cur.fileName || '');
      if (cur.fileType === 'pdf') {
        host.innerHTML = '<iframe src="' + esc(url) + '" style="width:100%;height:100%;border:1px solid #cbd5e1;border-radius:6px;background:#fff;"></iframe>';
      } else if (isImg) {
        host.innerHTML = '<img src="' + esc(url) + '" style="max-width:100%;max-height:100%;object-fit:contain;border-radius:6px;background:#fff;" />';
      } else if (isCsv) {
        try {
          const text = await (await fetch(url)).text();
          const lines = text.split(/\\r?\\n/).filter(Boolean).slice(0, 60);
          const rows = lines.map(ln => ln.split(',').map(c => c.replace(/^"|"$/g, '').trim()));
          host.innerHTML = '<div style="width:100%;height:100%;overflow:auto;background:#fff;border:1px solid #cbd5e1;border-radius:6px;"><table style="font-size:10px;border-collapse:collapse;width:100%;"><thead>' + (rows[0] ? '<tr>' + rows[0].map(h => '<th style="background:#065f46;color:#fff;padding:3px 6px;border:1px solid #cbd5e1;">' + esc(h) + '</th>').join('') + '</tr>' : '') + '</thead><tbody>' + rows.slice(1).map(r => '<tr>' + r.map(c => '<td style="padding:2px 6px;border:1px solid #e2e8f0;white-space:nowrap;">' + esc(c) + '</td>').join('') + '</tr>').join('') + '</tbody></table></div>';
        } catch (_e) {
          host.innerHTML = '<div style="background:#fff;padding:18px;border-radius:8px;text-align:center;"><strong>' + esc(cur.fileName) + '</strong><p style="font-size:10px;color:#64748b;">CSV preview unavailable.</p></div>';
        }
      } else {
        host.innerHTML = '<div style="background:#fff;padding:18px;border-radius:8px;text-align:center;border:1px solid #cbd5e1;width:100%;"><strong>' + esc(cur.fileName) + '</strong><p style="font-size:10px;color:#64748b;">' + fmtFileSizeShort(cur.sizeBytes) + ' &middot; ' + esc(cur.fileType || 'file').toUpperCase() + ' staged in Basket.</p><a class="btn-primary" style="font-size:11px;padding:4px 10px;" href="' + esc(url) + '" download="' + esc(cur.fileName) + '">Download File</a></div>';
      }
    };

    window.handleBasketFilesInput = async (input) => {
      const files = Array.from((input && input.files) || []);
      if (input) input.value = '';
      if (!files.length) return;
      if (BASKET_ACTIVE_COMPANY && BASKET_ACTIVE_SUPPLIER) {
        await window.uploadFilesToBasket(files, { company: BASKET_ACTIVE_COMPANY, supplier: BASKET_ACTIVE_SUPPLIER });
      } else {
        BASKET_DROP_MODAL = { files, company: BASKET_ACTIVE_COMPANY || '', supplier: '' };
        renderActiveView(document.getElementById('viewContent'));
      }
    };
    window.handleBasketDrop = async (e) => {
      e.preventDefault();
      e.stopPropagation();
      const files = Array.from((e.dataTransfer && e.dataTransfer.files) || []);
      if (!files.length) return;
      if (BASKET_ACTIVE_COMPANY && BASKET_ACTIVE_SUPPLIER) {
        await window.uploadFilesToBasket(files, { company: BASKET_ACTIVE_COMPANY, supplier: BASKET_ACTIVE_SUPPLIER });
      } else {
        BASKET_DROP_MODAL = { files, company: BASKET_ACTIVE_COMPANY || '', supplier: '' };
        renderActiveView(document.getElementById('viewContent'));
      }
    };
    window.confirmBasketDropUpload = async () => {
      if (!BASKET_DROP_MODAL || !BASKET_DROP_MODAL.company || !BASKET_DROP_MODAL.supplier) return;
      const { files, company, supplier } = BASKET_DROP_MODAL;
      BASKET_DROP_MODAL = null;
      BASKET_ACTIVE_COMPANY = company;
      BASKET_ACTIVE_SUPPLIER = supplier;
      await window.uploadFilesToBasket(files, { company, supplier });
    };
    window.uploadFilesToBasket = async (files, meta) => {
      if (!files || !files.length) return;
      let added = 0;
      const errs = [];
      for (const f of files.slice(0, 50)) {
        try { await sbUploadBasketFile(f, meta); added++; }
        catch (err) { errs.push(err && err.message ? err.message : f.name); }
      }
      SYNC_NOTICE = 'Added ' + added + ' file(s) to Basket' + (meta && meta.company ? ' (' + meta.company + (meta.supplier ? ' / ' + meta.supplier : '') + ')' : '') + '.' + (errs.length ? ' Skipped: ' + errs.join('; ') : '');
      renderActiveView(document.getElementById('viewContent'));
    };
    window.toggleBasketSel = (id) => {
      if (BASKET_SEL.includes(id)) BASKET_SEL = BASKET_SEL.filter(x => x !== id);
      else { BASKET_SEL = BASKET_SEL.concat([id]); BASKET_PREVIEW_ID = id; }
      renderActiveView(document.getElementById('viewContent'));
    };
    window.basketSelectAllPending = () => {
      const pending = (WB.basketFiles || []).filter(f => f.status !== 'assigned');
      BASKET_SEL = (BASKET_ACTIVE_COMPANY && BASKET_ACTIVE_SUPPLIER)
        ? pending.filter(f => (String(f.company || '').trim() || 'Unassigned') === BASKET_ACTIVE_COMPANY && (String(f.supplier || '').trim() || 'Unassigned Supplier') === BASKET_ACTIVE_SUPPLIER).map(f => f.id)
        : pending.map(f => f.id);
      renderActiveView(document.getElementById('viewContent'));
    };
    window.removeBasketFile = async (id) => {
      const bf = (WB.basketFiles || []).find(x => x.id === id);
      if (!window.confirm('Delete "' + (bf ? bf.fileName : 'this file') + '" from Basket?')) return;
      await sbDeleteBasketFile(id);
      BASKET_SEL = BASKET_SEL.filter(x => x !== id);
      if (BASKET_PREVIEW_ID === id) BASKET_PREVIEW_ID = '';
      renderActiveView(document.getElementById('viewContent'));
    };
    window.removeSelectedBasketFiles = async () => {
      if (!BASKET_SEL.length) return;
      if (!window.confirm('Delete ' + BASKET_SEL.length + ' selected file(s) from Basket?')) return;
      const ids = BASKET_SEL.slice();
      for (const id of ids) {
        await sbDeleteBasketFile(id);
      }
      BASKET_SEL = [];
      BASKET_PREVIEW_ID = '';
      SYNC_NOTICE = 'Deleted ' + ids.length + ' file(s) from Basket.';
      renderActiveView(document.getElementById('viewContent'));
    };
    window.previewBasketFile = async (id) => {
      const bf = (WB.basketFiles || []).find(x => x.id === id);
      if (!bf) return;
      const modal = document.getElementById('pdfModal');
      document.getElementById('pdfModalTitle').textContent = bf.fileName;
      document.getElementById('pdfModalPath').textContent = bf.storagePath || bf.fileType;
      const body = document.getElementById('pdfModalBody'), dl = document.getElementById('pdfDownloadLink');
      dl.classList.add('hidden');
      body.innerHTML = '<div style="padding:20px;color:#475569;">Loading preview...</div>';
      modal.classList.remove('hidden');
      const url = await sbResolveBasketFileUrl(bf);
      if (!url) { body.innerHTML = '<div style="padding:20px;color:#475569;">Preview unavailable.</div>'; return; }
      dl.href = url; dl.download = bf.fileName; dl.classList.remove('hidden');
      const isImg = /^image\\//i.test(bf.mimeType || '') || /\\.(png|jpe?g|webp)$/i.test(bf.fileName || '');
      if (bf.fileType === 'pdf') body.innerHTML = '<iframe src="' + esc(url) + '" style="width:100%;height:100%;border:0;"></iframe>';
      else if (isImg) body.innerHTML = '<img src="' + esc(url) + '" style="max-width:100%;max-height:100%;object-fit:contain;" />';
      else body.innerHTML = '<div style="background:#fff;padding:24px;border-radius:8px;text-align:center;"><strong>' + esc(bf.fileName) + '</strong><p style="font-size:12px;color:#64748b;">Use Download PDF/File button above to open this ' + esc(bf.fileType) + ' document.</p></div>';
    };

    function getAllRespSuggestionsJs(company) {
      const out = new Set();
      (WB.responsible || []).forEach(r => {
        if ((!company || !r.company || r.company === company) && r.responsible) out.add(String(r.responsible).trim());
      });
      (USERS || []).forEach(u => {
        if (u && u.displayName) out.add(String(u.displayName).trim());
      });
      return Array.from(out).sort();
    }

    function splitEmailListJs(raw) {
      return String(raw || '')
        .split(/[;,\\s]+/)
        .map(s => s.trim())
        .filter(s => s && s.includes('@'));
    }

    function getFollowUpEmailOptionsJs(company, supplierName, target) {
      const tgt = String(target || 'Supplier').toLowerCase();
      const wantSup = tgt.includes('supplier') || tgt.includes('both');
      const wantCol = tgt.includes('colleague') || tgt.includes('internal') || tgt.includes('both');
      const seen = new Set();
      const out = [];
      const push = (email, label, group) => {
        const em = String(email || '').trim();
        if (!em || !em.includes('@')) return;
        const key = em.toLowerCase();
        if (seen.has(key)) return;
        seen.add(key);
        out.push({ email: em, label: label || em, group });
      };
      if (wantSup && supplierName) {
        const sn = String(supplierName).trim().toLowerCase();
        (WB.suppliers || []).forEach(s => {
          if (String(s.supplierName || '').trim().toLowerCase() === sn) {
            splitEmailListJs(s.email).forEach(em => push(em, s.supplierName + ' <' + em + '>', 'Supplier'));
          }
        });
      }
      if (wantCol) {
        (WB.responsible || []).forEach(r => {
          if (!company || !r.company || r.company === company) {
            splitEmailListJs(r.email).forEach(em => push(em, (r.responsible || 'Colleague') + ' <' + em + '>', 'Colleague'));
          }
        });
        (USERS || []).forEach(u => {
          if (u && u.email) {
            push(u.email, (u.displayName || u.username || 'User') + ' <' + u.email + '>', 'Colleague');
          }
        });
      }
      return out;
    }

    window.setWizardLineCount = (caseIdx, rawCount) => {
      const c = BASKET_WIZARD && BASKET_WIZARD.cases[caseIdx];
      if (!c) return;
      const n = Math.max(1, Math.min(20, parseInt(rawCount, 10) || 1));
      if (n > c.chargeLines.length) {
        while (c.chargeLines.length < n) c.chargeLines.push(createEmptyChargeLineJs());
      } else if (n < c.chargeLines.length) {
        c.chargeLines = c.chargeLines.slice(0, n);
      }
      renderBasketWizardModal();
    };

    function createEmptyChargeLineJs(seed) {
      return {
        jobNumber: (seed && seed.jobNumber) || '',
        typeCharge: (seed && seed.typeCharge) || '',
        amount: (seed && seed.amount !== undefined) ? String(seed.amount) : '',
        differenceAmount: (seed && seed.differenceAmount !== undefined) ? String(seed.differenceAmount) : '0',
        comment: (seed && seed.comment) || ''
      };
    }

    window.openBasketWizard = (kind) => {
      const files = (WB.basketFiles || []).filter(f => BASKET_SEL.includes(f.id) && f.status !== 'assigned');
      if (!files.length) return;
      BASKET_WIZ_ACTIVE_IDX = 0;
      BASKET_CONCERN_SEARCH = '';
      BASKET_RESP_QUERY = '';
      BASKET_AI_LOADING = false;
      BASKET_AI_MSG = '';
      SUPP_AZ.bsk = '';
      const firstComp = files[0].company || '';
      const firstSup = files[0].supplier || '';
      BASKET_WIZARD = {
        kind,
        files,
        company: firstComp,
        supplier: firstSup,
        err: '',
        saving: false,
        cases: files.map((f, idx) => ({
          caseIndex: idx + 1,
          fileId: f.id,
          fileName: f.fileName,
          pdfId: f.pdfId || '',
          path: f.storagePath || ('basket/' + f.fileName),
          concern: '',
          typeQuery: '',
          followUpTarget: 'Supplier',
          responsables: [],
          refAZ: '',
          nInvoice: '',
          dateInvoice: '',
          totalAmount: '',
          aiActive: false,
          aiBackup: null,
          chargeLines: [createEmptyChargeLineJs()]
        }))
      };
      renderBasketWizardModal();
    };

    window.closeBasketWizard = () => {
      BASKET_WIZARD = null;
      BASKET_AI_MSG = '';
      const old = document.getElementById('basketWizardModal');
      if (old) old.remove();
    };

    window.addWizardChargeLine = (caseIdx) => {
      if (!BASKET_WIZARD || !BASKET_WIZARD.cases[caseIdx]) return;
      BASKET_WIZARD.cases[caseIdx].chargeLines.push(createEmptyChargeLineJs());
      renderBasketWizardModal();
    };

    window.removeWizardChargeLine = (caseIdx, lineIdx) => {
      const c = BASKET_WIZARD && BASKET_WIZARD.cases[caseIdx];
      if (!c || c.chargeLines.length <= 1) return;
      c.chargeLines.splice(lineIdx, 1);
      renderBasketWizardModal();
    };

    window.addWizardRespTag = (caseIdx, rawVal) => {
      const c = BASKET_WIZARD && BASKET_WIZARD.cases[caseIdx];
      const val = String(rawVal || '').trim();
      if (!c || !val) return;
      if (!c.responsables.includes(val)) c.responsables.push(val);
      BASKET_RESP_QUERY = '';
      renderBasketWizardModal();
    };

    window.removeWizardRespTag = (caseIdx, idx) => {
      const c = BASKET_WIZARD && BASKET_WIZARD.cases[caseIdx];
      if (!c) return;
      c.responsables.splice(idx, 1);
      renderBasketWizardModal();
    };

    window.toggleWizardAiExtract = async (caseIdx) => {
      const w = BASKET_WIZARD;
      const c = w && w.cases[caseIdx];
      const f = w && w.files[caseIdx];
      if (!c || !f || BASKET_AI_LOADING) return;
      // Clicking again while active reverts to the saved backup snapshot (Ignore AI)
      if (c.aiActive && c.aiBackup) {
        c.dateInvoice = c.aiBackup.dateInvoice;
        c.totalAmount = c.aiBackup.totalAmount;
        c.nInvoice = c.aiBackup.nInvoice;
        c.chargeLines = c.aiBackup.chargeLines.map(x => Object.assign({}, x));
        c.aiActive = false;
        c.aiBackup = null;
        BASKET_AI_MSG = 'AI extraction ignored — reverted Case #' + c.caseIndex + ' back to your previous values.';
        renderBasketWizardModal();
        return;
      }
      BASKET_AI_LOADING = true;
      BASKET_AI_MSG = 'Running AI Auto-Extract on Case #' + c.caseIndex + '...';
      renderBasketWizardModal();
      try {
        const res = await fetch('/api/ai/extract-invoice', {
          method: 'POST',
          headers: { 'Content-Type': 'application/json' },
          body: JSON.stringify({ fileName: f.fileName, pdfId: f.pdfId || undefined, storagePath: f.storagePath || undefined })
        });
        if (!res.ok) {
          let errTxt = 'HTTP ' + res.status;
          try { const j = await res.json(); if (j && j.error) errTxt = j.error; } catch (_e) {}
          throw new Error(errTxt);
        }
        const data = await res.json();
        c.aiBackup = {
          dateInvoice: c.dateInvoice,
          totalAmount: c.totalAmount,
          nInvoice: c.nInvoice,
          chargeLines: c.chargeLines.map(x => Object.assign({}, x))
        };
        if (data.invoiceNumber) c.nInvoice = String(data.invoiceNumber);
        if (data.invoiceDate) c.dateInvoice = String(data.invoiceDate);
        if (data.totalAmount !== undefined && data.totalAmount !== null && data.totalAmount !== '') c.totalAmount = String(data.totalAmount);
        if (Array.isArray(data.jobNumbers) && data.jobNumbers.length) {
          c.chargeLines = data.jobNumbers.map(jn => createEmptyChargeLineJs({ jobNumber: String(jn), amount: '' }));
        }
        c.aiActive = true;
        BASKET_AI_MSG = 'AI Auto-Extract filled Case #' + c.caseIndex + ' (click the same button again to ignore & revert).';
      } catch (err) {
        BASKET_AI_MSG = 'AI Auto-Extract unavailable here (' + ((err && err.message) || 'no backend server') + '). This button calls POST /api/ai/extract-invoice when hosted on the Node/Express app with GEMINI_API_KEY configured.';
      } finally {
        BASKET_AI_LOADING = false;
        renderBasketWizardModal();
      }
    };

    window.renderBasketWizardModal = async () => {
      let host = document.getElementById('basketWizardModal');
      if (!BASKET_WIZARD) { if (host) host.remove(); return; }
      if (!host) {
        host = document.createElement('div');
        host.id = 'basketWizardModal';
        host.style.cssText = 'position:fixed;inset:0;z-index:80;background:rgba(15,23,42,0.74);display:flex;align-items:center;justify-content:center;padding:10px;';
        document.body.appendChild(host);
      }
      const w = BASKET_WIZARD;
      const scope = w.kind === 'draft' ? 'Draft' : w.kind === 'request' ? 'Request' : 'Query';
      if (BASKET_WIZ_ACTIVE_IDX >= w.cases.length) BASKET_WIZ_ACTIVE_IDX = 0;
      const activeFile = w.files[BASKET_WIZ_ACTIVE_IDX] || w.files[0];
      const activeCase = w.cases[BASKET_WIZ_ACTIVE_IDX] || w.cases[0];
      const allConcerns = Array.from(new Set(getMatrixAuthorizedConcerns(scope))).sort((a, b) => a.localeCompare(b));
      const azLetters = Array.from(new Set(allConcerns.map(c => String(c || '').charAt(0).toUpperCase()).filter(ch => /[A-Z0-9]/.test(ch)))).sort();
      const qCn = String(BASKET_CONCERN_SEARCH || '').trim().toLowerCase();
      const filteredConcerns = allConcerns.filter(c => {
        if (BASKET_CONCERN_LETTER && String(c || '').charAt(0).toUpperCase() !== BASKET_CONCERN_LETTER) return false;
        if (qCn && !c.toLowerCase().includes(qCn)) return false;
        return true;
      }).slice(0, 150);
      if (activeCase.concern && !filteredConcerns.includes(activeCase.concern)) filteredConcerns.unshift(activeCase.concern);
      const sups = getCompanySuppliers(w.company);
      const targetEmailOpts = getFollowUpEmailOptionsJs(w.company, w.supplier, activeCase.followUpTarget || 'Supplier');
      const rq = String(BASKET_RESP_QUERY || '').trim().toLowerCase();
      const respMatches = targetEmailOpts
        .filter(o => (!rq || (o.label + ' ' + o.email).toLowerCase().includes(rq)) && !activeCase.responsables.includes(o.email) && !activeCase.responsables.includes(o.label))
        .slice(0, 12);
      const qtList = activeCase.concern ? getConcernQueryTypes(activeCase.concern) : [];
      const curRule = resolveScenarioRuleJs(activeCase.typeQuery, scope, activeCase.concern);
      const headBg = w.kind === 'draft' ? '#065f46' : w.kind === 'request' ? '#5b21b6' : '#1e3a8a';
      const totalLinesCount = w.cases.reduce((acc, c) => acc + c.chargeLines.length, 0);

      host.innerHTML = '<div style="width:100%;max-width:1380px;height:93vh;background:#fff;border-radius:12px;overflow:hidden;display:flex;flex-direction:column;box-shadow:0 25px 60px rgba(0,0,0,0.45);">' +
        '<div style="background:' + headBg + ';color:#fff;padding:8px 14px;display:flex;flex-direction:column;gap:6px;flex-shrink:0;">' +
          '<div style="display:flex;justify-content:space-between;align-items:center;gap:10px;flex-wrap:wrap;">' +
            '<div><strong style="font-size:13px;">Create ' + scope + ' from Basket (' + w.cases.length + ' Case' + (w.cases.length > 1 ? 's' : '') + ' &middot; ' + totalLinesCount + ' Line' + (totalLinesCount > 1 ? 's' : '') + ')</strong><div style="font-size:10px;opacity:0.85;">Each file is its own Case # with auto-generated lines &middot; Short ID format YYMMDD0001</div></div>' +
            '<div style="display:flex;gap:6px;align-items:center;flex-wrap:wrap;">' +
              '<button type="button" class="btn-primary" style="background:' + (activeCase.aiActive ? '#dc2626' : '#0284c7') + ';padding:4px 10px;font-size:11px;border:1px solid rgba(255,255,255,0.35);" ' + (BASKET_AI_LOADING ? 'disabled' : '') + ' onclick="window.toggleWizardAiExtract(' + BASKET_WIZ_ACTIVE_IDX + ')">' + (BASKET_AI_LOADING ? 'AI Extracting...' : activeCase.aiActive ? 'AI Auto-Extract: ON — Click to Ignore' : 'AI Auto-Extract: OFF') + '</button>' +
              '<button id="bskWizSaveTop" type="button" class="btn-primary" style="background:#0f172a;border:1px solid rgba(255,255,255,0.35);padding:4px 12px;font-size:11px;" ' + (w.saving ? 'disabled' : '') + ' onclick="window.submitBasketWizard()">' + (w.saving ? 'Saving...' : 'Save ' + scope + ' (' + totalLinesCount + ')') + '</button>' +
              '<button type="button" class="btn-dark" style="padding:4px 10px;font-size:11px;" onclick="closeBasketWizard()">Close</button>' +
            '</div>' +
          '</div>' +
          '<div id="bskWizMissingBar"></div>' +
        '</div>' +
        '<div style="flex:1;display:grid;grid-template-columns:35% 65%;min-height:0;">' +
          '<div style="display:flex;flex-direction:column;border-right:1px solid #cbd5e1;min-height:0;background:#e2e8f0;">' +
            '<div style="padding:5px 9px;background:#0f172a;color:#fff;font-size:10px;display:flex;justify-content:space-between;align-items:center;flex-shrink:0;">' +
              '<span class="mono" style="overflow:hidden;text-overflow:ellipsis;white-space:nowrap;">Case #' + activeCase.caseIndex + ': ' + esc(activeFile.fileName) + '</span>' +
            '</div>' +
            '<div id="bskWizPdfPane" style="flex:1;min-height:0;display:flex;align-items:center;justify-content:center;">Loading preview...</div>' +
          '</div>' +
          '<div style="display:flex;flex-direction:column;min-height:0;background:#fff;">' +
            '<div style="display:flex;gap:4px;overflow-x:auto;padding:6px 10px;background:#f1f5f9;border-bottom:1px solid #cbd5e1;flex-shrink:0;">' +
              w.cases.map((cs, idx) => '<button type="button" onclick="BASKET_WIZ_ACTIVE_IDX=' + idx + ';BASKET_AI_MSG=\\'\\';renderBasketWizardModal()" style="padding:4px 10px;font-size:11px;font-weight:700;border-radius:6px;border:1px solid ' + (idx === BASKET_WIZ_ACTIVE_IDX ? '#1d4ed8' : '#cbd5e1') + ';background:' + (idx === BASKET_WIZ_ACTIVE_IDX ? '#1d4ed8' : '#fff') + ';color:' + (idx === BASKET_WIZ_ACTIVE_IDX ? '#fff' : '#0f172a') + ';cursor:pointer;white-space:nowrap;">Case #' + cs.caseIndex + ' &middot; ' + esc(String(cs.fileName).slice(0, 18)) + ' (' + cs.chargeLines.length + ')</button>').join('') +
            '</div>' +
            '<div style="flex:1;overflow-y:auto;padding:10px 12px;display:flex;flex-direction:column;gap:8px;">' +
              (w.err ? '<div class="alert alert-err" style="margin:0;padding:6px 10px;font-size:11px;">' + esc(w.err) + '</div>' : '') +
              (BASKET_AI_MSG ? '<div class="alert ' + (activeCase.aiActive ? 'alert-ok' : '') + '" style="margin:0;padding:6px 10px;font-size:11px;background:' + (activeCase.aiActive ? '#ecfdf5' : '#fffbeb') + ';border:1px solid ' + (activeCase.aiActive ? '#6ee7b7' : '#fcd34d') + ';color:' + (activeCase.aiActive ? '#065f46' : '#92400e') + ';">' + esc(BASKET_AI_MSG) + '</div>' : '') +
              '<div style="display:grid;grid-template-columns:1fr 1fr;gap:8px;padding:8px;background:#f8fafc;border:1px solid #cbd5e1;border-radius:8px;">' +
                '<div class="field"><label style="font-size:10px;">Company ' + (curRule.company !== 'optional' ? '*' : '(Opt)') + '</label><select onchange="BASKET_WIZARD.company=this.value;BASKET_WIZARD.supplier=\\'\\';renderBasketWizardModal()"><option value="">Select...</option>' + WB.companies.map(c => '<option value="' + esc(c.company) + '" ' + (w.company === c.company ? 'selected' : '') + '>' + esc(c.company) + '</option>').join('') + '</select></div>' +
                '<div class="field"><label style="font-size:10px;">Supplier (A–Z) ' + (curRule.supplier !== 'optional' ? '*' : '(Opt)') + '</label>' + renderSuppAzSelectHtml('bsk', 'bskWizSupp', sups, w.supplier, { disabled: !w.company, emptyLabel: w.company ? 'Select...' : 'Company first...', onChange: 'BASKET_WIZARD.supplier=this.value;renderBasketWizardModal()' }) + '</div>' +
              '</div>' +
              '<div style="display:grid;grid-template-columns:1fr 1fr;gap:8px;padding:8px;background:#eff6ff;border:1px solid #bfdbfe;border-radius:8px;">' +
                '<div class="field" style="grid-column:span 2;">' +
                  '<label style="font-size:10px;color:#1e3a8a;font-weight:800;">Concern (A–Z Auto-Filter) *</label>' +
                  '<div style="display:flex;gap:3px;flex-wrap:wrap;margin-bottom:4px;">' +
                    '<button type="button" onclick="BASKET_CONCERN_LETTER=\\'\\';renderBasketWizardModal()" style="font-size:9px;padding:1px 5px;border-radius:3px;border:1px solid #93c5fd;background:' + (!BASKET_CONCERN_LETTER ? '#1e3a8a' : '#fff') + ';color:' + (!BASKET_CONCERN_LETTER ? '#fff' : '#1e3a8a') + ';cursor:pointer;font-weight:700;">All</button>' +
                    azLetters.map(ltr => '<button type="button" onclick="BASKET_CONCERN_LETTER=\\'' + ltr + '\\';renderBasketWizardModal()" style="font-size:9px;padding:1px 4px;border-radius:3px;border:1px solid #cbd5e1;background:' + (BASKET_CONCERN_LETTER === ltr ? '#1e3a8a' : '#fff') + ';color:' + (BASKET_CONCERN_LETTER === ltr ? '#fff' : '#334155') + ';cursor:pointer;font-weight:700;">' + ltr + '</button>').join('') +
                  '</div>' +
                  '<div style="display:flex;gap:5px;"><input style="width:175px;flex-shrink:0;font-size:11px;" placeholder="Type to auto-filter A–Z..." value="' + esc(BASKET_CONCERN_SEARCH) + '" oninput="BASKET_CONCERN_SEARCH=this.value;renderBasketWizardModal()" /><select style="flex:1;min-width:0;font-size:11px;" onchange="BASKET_WIZARD.cases[' + BASKET_WIZ_ACTIVE_IDX + '].concern=this.value;BASKET_WIZARD.cases[' + BASKET_WIZ_ACTIVE_IDX + '].typeQuery=\\'\\';renderBasketWizardModal()"><option value="">Select Concern (' + filteredConcerns.length + ')...</option>' + filteredConcerns.map(c => '<option value="' + esc(c) + '" ' + (activeCase.concern === c ? 'selected' : '') + '>' + esc(c) + '</option>').join('') + '</select></div>' +
                '</div>' +
                (w.kind !== 'draft'
                  ? '<div class="field" style="grid-column:span 2;"><label style="font-size:10px;color:#1e3a8a;font-weight:700;">Type ' + scope + ' (Matched to Concern) *</label><select style="font-size:11px;" onchange="BASKET_WIZARD.cases[' + BASKET_WIZ_ACTIVE_IDX + '].typeQuery=this.value;renderBasketWizardModal()"><option value="">Select...</option>' + qtList.map(qt => '<option ' + (activeCase.typeQuery === qt.typeQuery ? 'selected' : '') + '>' + esc(qt.typeQuery) + '</option>').join('') + '<option value="Other / Custom" ' + (activeCase.typeQuery === 'Other / Custom' ? 'selected' : '') + '>Other / Custom</option></select></div>'
                  : '') +
                (curRule.refAZ !== 'hidden'
                  ? '<div class="field" style="grid-column:span 2;"><label style="font-size:10px;color:#065f46;font-weight:700;">RefAZ ' + (curRule.refAZ === 'required' ? '*' : '(Blank = Auto YYMMDD0001)') + '</label><input value="' + esc(activeCase.refAZ) + '" oninput="BASKET_WIZARD.cases[' + BASKET_WIZ_ACTIVE_IDX + '].refAZ=this.value" placeholder="Auto-generated YYMMDD0001 if empty" /></div>'
                  : '') +
              '</div>' +
              ((w.kind !== 'draft' || curRule.responsable !== 'hidden')
                ? '<div style="display:grid;grid-template-columns:190px 1fr;gap:8px;padding:8px;background:#fefce8;border:1px solid #fde68a;border-radius:8px;">' +
                    (curRule.followUpTarget !== 'hidden'
                      ? '<div class="field"><label style="font-size:10px;color:#854d0e;font-weight:800;">Follow-Up Target ' + (curRule.followUpTarget === 'required' ? '*' : '') + '</label><select style="font-size:11px;" onchange="BASKET_WIZARD.cases[' + BASKET_WIZ_ACTIVE_IDX + '].followUpTarget=this.value;renderBasketWizardModal()"><option value="Supplier" ' + (activeCase.followUpTarget === 'Supplier' ? 'selected' : '') + '>Supplier</option><option value="Internal Colleague" ' + (activeCase.followUpTarget === 'Internal Colleague' ? 'selected' : '') + '>Internal Colleague</option><option value="Both" ' + (activeCase.followUpTarget === 'Both' ? 'selected' : '') + '>Both (Supplier &amp; Colleague)</option></select></div>'
                      : '<div></div>') +
                    '<div class="field"><label style="font-size:10px;color:#854d0e;font-weight:800;">Responsable / Email(s) — ' + esc(activeCase.followUpTarget || 'Supplier') + ' ' + (curRule.responsable === 'required' ? '*' : '(Opt)') + '</label>' +
                      '<div style="display:flex;flex-wrap:wrap;gap:4px;align-items:center;border:1px solid #cbd5e1;border-radius:5px;padding:3px 6px;background:#fff;min-height:30px;">' +
                        activeCase.responsables.map((r, ri) => '<span style="background:#1e3a8a;color:#fff;font-size:10px;padding:2px 6px;border-radius:4px;display:inline-flex;align-items:center;gap:4px;">' + esc(r) + '<button type="button" onclick="window.removeWizardRespTag(' + BASKET_WIZ_ACTIVE_IDX + ',' + ri + ')" style="border:0;background:transparent;color:#fca5a5;cursor:pointer;font-weight:800;padding:0;">&times;</button></span>').join('') +
                        '<input style="border:0;outline:none;flex:1;min-width:120px;font-size:11px;padding:2px;" value="' + esc(BASKET_RESP_QUERY) + '" placeholder="Filter email or add &amp; Enter..." oninput="BASKET_RESP_QUERY=this.value;renderBasketWizardModal()" onkeydown="if(event.key===\\'Enter\\'){event.preventDefault();window.addWizardRespTag(' + BASKET_WIZ_ACTIVE_IDX + ',this.value);}" />' +
                      '</div>' +
                      '<div style="display:flex;flex-wrap:wrap;gap:4px;margin-top:4px;">' +
                        (respMatches.length
                          ? respMatches.map(m => '<button type="button" onclick="window.addWizardRespTag(' + BASKET_WIZ_ACTIVE_IDX + ',\\'' + esc(m.email).replace(/\\x27/g, "\\\\'") + '\\')" style="font-size:10px;padding:2px 6px;border:1px solid ' + (m.group === 'Supplier' ? '#86efac' : '#93c5fd') + ';background:' + (m.group === 'Supplier' ? '#dcfce7' : '#dbeafe') + ';color:' + (m.group === 'Supplier' ? '#166534' : '#1e3a8a') + ';border-radius:4px;cursor:pointer;">+ [' + esc(m.group) + '] ' + esc(m.label) + '</button>').join('')
                          : '<span style="font-size:10px;color:#92400e;">No ' + esc(activeCase.followUpTarget || 'Supplier') + ' email found for ' + esc(w.supplier || 'this selection') + '. Update email in Master Data or type manually.</span>') +
                      '</div>' +
                    '</div>' +
                  '</div>'
                : '') +
              '<div style="display:grid;grid-template-columns:1fr 1fr 1fr;gap:8px;">' +
                (curRule.nInvoice !== 'hidden' ? '<div class="field"><label style="font-size:10px;">N&deg; Invoice ' + (curRule.nInvoice === 'required' ? '<span style="color:#b91c1c;">*</span>' : '(Opt)') + '</label><input value="' + esc(activeCase.nInvoice) + '" oninput="BASKET_WIZARD.cases[' + BASKET_WIZ_ACTIVE_IDX + '].nInvoice=this.value;window.refreshBasketWizardMissing()" placeholder="INV-..." /></div>' : '') +
                (curRule.dateInvoice !== 'hidden' ? '<div class="field"><label style="font-size:10px;">Date Invoice (Empty by default) ' + (curRule.dateInvoice === 'required' ? '<span style="color:#b91c1c;">*</span>' : '(Opt)') + '</label><input type="date" value="' + esc(activeCase.dateInvoice) + '" oninput="BASKET_WIZARD.cases[' + BASKET_WIZ_ACTIVE_IDX + '].dateInvoice=this.value;window.refreshBasketWizardMissing()" /></div>' : '') +
                (curRule.amount !== 'hidden' ? '<div class="field"><label style="font-size:10px;">Amount Invoice (Total) ' + (curRule.amount === 'required' ? '<span style="color:#b91c1c;">*</span>' : '(Opt)') + '</label><input type="number" step="0.01" value="' + esc(activeCase.totalAmount) + '" oninput="BASKET_WIZARD.cases[' + BASKET_WIZ_ACTIVE_IDX + '].totalAmount=this.value;window.refreshBasketWizardMissing()" placeholder="0.00" /></div>' : '') +
              '</div>' +
              '<div style="border:1px solid #cbd5e1;border-radius:8px;overflow:hidden;">' +
                '<div style="background:#0f172a;color:#fff;padding:5px 10px;display:flex;justify-content:space-between;align-items:center;flex-wrap:wrap;gap:6px;">' +
                  '<strong style="font-size:11px;">Case #' + activeCase.caseIndex + ' &middot; Job N&deg; / Type Charge Lines (' + activeCase.chargeLines.length + ')</strong>' +
                  '<div style="display:flex;align-items:center;gap:6px;">' +
                    '<label style="font-size:10px;color:#cbd5e1;">Lines:</label>' +
                    '<select style="padding:2px 6px;font-size:10px;border-radius:4px;border:1px solid #475569;background:#1e293b;color:#fff;" onchange="window.setWizardLineCount(' + BASKET_WIZ_ACTIVE_IDX + ',this.value)">' +
                      Array.from({ length: 20 }, (_, n) => '<option value="' + (n + 1) + '" ' + (activeCase.chargeLines.length === (n + 1) ? 'selected' : '') + '>' + (n + 1) + ' line' + (n > 0 ? 's' : '') + '</option>').join('') +
                    '</select>' +
                    '<button type="button" class="btn-primary" style="padding:2px 8px;font-size:10px;background:#047857;" onclick="window.addWizardChargeLine(' + BASKET_WIZ_ACTIVE_IDX + ')">+ Add Line</button>' +
                  '</div>' +
                '</div>' +
                '<div style="overflow-x:auto;"><table style="font-size:11px;">' +
                  '<thead><tr><th style="width:32px;">#</th>' +
                    (curRule.jobNumber !== 'hidden' ? '<th style="width:17%;">Job N&deg;' + (curRule.jobNumber === 'required' ? ' *' : '') + '</th>' : '') +
                    (curRule.typeCharge !== 'hidden' ? '<th style="width:19%;">Type Charge' + (curRule.typeCharge === 'required' ? ' *' : '') + '</th>' : '') +
                    (curRule.lineAmount !== 'hidden' ? '<th style="width:12%;">Line Amt' + (curRule.lineAmount === 'required' ? ' *' : '') + '</th>' : '') +
                    (curRule.differenceAmount !== 'hidden' ? '<th style="width:12%;">Diff' + (curRule.differenceAmount === 'required' ? ' *' : '') + '</th>' : '') +
                    (curRule.comment !== 'hidden' ? '<th>Comment' + (curRule.comment === 'required' ? ' * (min ' + MIN_COMMENT_CHARS + 'c)' : ' (Opt)') + '</th>' : '') +
                    '<th style="width:34px;">Del</th></tr></thead>' +
                  '<tbody>' + activeCase.chargeLines.map((ln, li) =>
                    '<tr>' +
                      '<td class="mono" style="text-align:center;">' + (li + 1) + '</td>' +
                      (curRule.jobNumber !== 'hidden' ? '<td><input style="width:100%;font-size:11px;" value="' + esc(ln.jobNumber) + '" placeholder="JOB-..." oninput="BASKET_WIZARD.cases[' + BASKET_WIZ_ACTIVE_IDX + '].chargeLines[' + li + '].jobNumber=this.value;window.refreshBasketWizardMissing()" /></td>' : '') +
                      (curRule.typeCharge !== 'hidden' ? '<td><select style="width:100%;font-size:11px;" onchange="BASKET_WIZARD.cases[' + BASKET_WIZ_ACTIVE_IDX + '].chargeLines[' + li + '].typeCharge=this.value;window.refreshBasketWizardMissing()"><option value="">Select...</option>' + WB.chargeTypes.map(ct => '<option ' + (ln.typeCharge === ct.typeCharge ? 'selected' : '') + '>' + esc(ct.typeCharge) + '</option>').join('') + '</select></td>' : '') +
                      (curRule.lineAmount !== 'hidden' ? '<td><input type="number" step="0.01" style="width:100%;font-size:11px;" value="' + esc(ln.amount) + '" oninput="BASKET_WIZARD.cases[' + BASKET_WIZ_ACTIVE_IDX + '].chargeLines[' + li + '].amount=this.value;window.refreshBasketWizardMissing()" /></td>' : '') +
                      (curRule.differenceAmount !== 'hidden' ? '<td><input type="number" step="0.01" style="width:100%;font-size:11px;" value="' + esc(ln.differenceAmount) + '" oninput="BASKET_WIZARD.cases[' + BASKET_WIZ_ACTIVE_IDX + '].chargeLines[' + li + '].differenceAmount=this.value;window.refreshBasketWizardMissing()" /></td>' : '') +
                      (curRule.comment !== 'hidden' ? '<td><input style="width:100%;font-size:11px;" value="' + esc(ln.comment) + '" placeholder="Explain discrepancy..." oninput="BASKET_WIZARD.cases[' + BASKET_WIZ_ACTIVE_IDX + '].chargeLines[' + li + '].comment=this.value;window.refreshBasketWizardMissing()" /></td>' : '') +
                      '<td style="text-align:center;">' + (activeCase.chargeLines.length > 1 ? '<button type="button" onclick="window.removeWizardChargeLine(' + BASKET_WIZ_ACTIVE_IDX + ',' + li + ')" style="border:0;background:transparent;color:#dc2626;font-weight:800;cursor:pointer;">&times;</button>' : '—') + '</td>' +
                    '</tr>'
                  ).join('') + '</tbody>' +
                '</table></div>' +
              '</div>' +
            '</div>' +
          '</div>' +
        '</div>' +
      '</div>';

      if (typeof window.refreshBasketWizardMissing === 'function') window.refreshBasketWizardMissing();

      const pane = document.getElementById('bskWizPdfPane');
      if (pane && activeFile) {
        const url = await sbResolveBasketFileUrl(activeFile);
        const isImg = /^image\\//i.test(activeFile.mimeType || '') || /\\.(png|jpe?g|webp)$/i.test(activeFile.fileName || '');
        if (!url) pane.innerHTML = '<div style="padding:18px;background:#fff;border-radius:8px;">Preview unavailable.</div>';
        else if (activeFile.fileType === 'pdf') pane.innerHTML = '<iframe src="' + esc(url) + '" style="width:100%;height:100%;border:0;"></iframe>';
        else if (isImg) pane.innerHTML = '<img src="' + esc(url) + '" style="max-width:100%;max-height:100%;object-fit:contain;" />';
        else pane.innerHTML = '<div style="background:#fff;padding:22px;border-radius:8px;text-align:center;"><strong>' + esc(activeFile.fileName) + '</strong><p style="font-size:11px;color:#64748b;">Non-PDF attachment ready to link.</p><a class="btn-primary" href="' + esc(url) + '" download="' + esc(activeFile.fileName) + '">Download File</a></div>';
      }
    };

    window.refreshBasketWizardMissing = () => {
      const bar = document.getElementById('bskWizMissingBar');
      const w = BASKET_WIZARD;
      if (!bar || !w) return;
      const scope = w.kind === 'draft' ? 'Draft' : w.kind === 'request' ? 'Request' : 'Query';
      const headMissing = [];
      if (!w.company) headMissing.push('Company');
      if (!w.supplier) headMissing.push('Supplier');
      const caseMissing = [];
      let total = headMissing.length;
      w.cases.forEach((cs, idx) => {
        const rule = resolveScenarioRuleJs(cs.typeQuery, scope, cs.concern);
        const fields = [];
        if (!cs.concern) fields.push('Concern');
        if (w.kind !== 'draft' && !cs.typeQuery) fields.push('Type ' + scope);
        if (w.kind !== 'draft' && !cs.responsables.length) fields.push('Responsable');
        if (cs.concern) {
          if (rule.nInvoice === 'required' && !String(cs.nInvoice || '').trim()) fields.push('N° Invoice');
          if (rule.dateInvoice === 'required' && !String(cs.dateInvoice || '').trim()) fields.push('Date Invoice');
          if (rule.amount === 'required' && (cs.totalAmount === '' || cs.totalAmount === undefined || Number.isNaN(Number(cs.totalAmount)))) fields.push('Total Amount');
          cs.chargeLines.forEach((ln, li) => {
            if (rule.jobNumber === 'required' && !String(ln.jobNumber || '').trim()) fields.push('L' + (li + 1) + ' Job N°');
            if (rule.comment === 'required' && countChars(ln.comment) < MIN_COMMENT_CHARS) fields.push('L' + (li + 1) + ' Comment');
          });
        }
        if (fields.length) { caseMissing.push({ idx, caseIndex: cs.caseIndex, fields }); total += fields.length; }
      });
      if (total === 0) {
        bar.innerHTML = '<div style="padding:4px 9px;border-radius:6px;background:rgba(6,78,59,0.85);border:1px solid #34d399;font-size:11px;font-weight:700;color:#d1fae5;">&#10003; All required fields are filled — Ready to Save!</div>';
      } else {
        bar.innerHTML = '<div style="padding:4px 9px;border-radius:6px;background:rgba(120,53,15,0.75);border:1px solid #fbbf24;font-size:10px;display:flex;flex-wrap:wrap;gap:5px;align-items:center;">' +
          '<strong style="color:#fde68a;">Still required (' + total + '):</strong>' +
          headMissing.map(h => '<span style="padding:1px 6px;border-radius:4px;background:rgba(245,158,11,0.28);border:1px solid rgba(251,191,36,0.6);color:#fef3c7;font-weight:700;">' + esc(h) + '</span>').join('') +
          caseMissing.map(cm => '<button type="button" onclick="BASKET_WIZ_ACTIVE_IDX=' + cm.idx + ';renderBasketWizardModal()" style="padding:1px 6px;border-radius:4px;background:rgba(220,38,38,0.35);border:1px solid rgba(248,113,113,0.7);color:#fee2e2;font-family:monospace;font-size:10px;font-weight:700;cursor:pointer;">Case #' + cm.caseIndex + ': ' + esc(cm.fields.slice(0, 4).join(', ')) + (cm.fields.length > 4 ? ' +' + (cm.fields.length - 4) : '') + '</button>').join('') +
        '</div>';
      }
    };

    window.submitBasketWizard = async () => {
      const w = BASKET_WIZARD;
      if (!w || w.saving) return;
      const scope = w.kind === 'draft' ? 'Draft' : w.kind === 'request' ? 'Request' : 'Query';
      if (!w.company || !w.supplier) { w.err = 'Company and Supplier are required.'; renderBasketWizardModal(); return; }
      const supNorm = w.supplier.trim().toLowerCase();
      // Duplicate N° Invoice is allowed across multiple charge lines of the SAME caseIndex,
      // but blocked across DIFFERENT cases or existing records for the same supplier.
      const seenInvByCase = new Map();
      for (let i = 0; i < w.cases.length; i++) {
        const cs = w.cases[i];
        const rule = resolveScenarioRuleJs(cs.typeQuery, scope, cs.concern);
        if (!cs.concern) { w.err = 'Case #' + cs.caseIndex + ': Select an authorized Concern.'; BASKET_WIZ_ACTIVE_IDX = i; renderBasketWizardModal(); return; }
        if (w.kind !== 'draft' && !cs.typeQuery) { w.err = 'Case #' + cs.caseIndex + ': Select Type ' + scope + '.'; BASKET_WIZ_ACTIVE_IDX = i; renderBasketWizardModal(); return; }
        if (w.kind !== 'draft' && !cs.responsables.length) { w.err = 'Case #' + cs.caseIndex + ': Add at least one Responsable.'; BASKET_WIZ_ACTIVE_IDX = i; renderBasketWizardModal(); return; }
        const invNorm = String(cs.nInvoice || '').trim().toLowerCase();
        if (rule.nInvoice === 'required' && !invNorm) { w.err = 'Case #' + cs.caseIndex + ': N° Invoice is required.'; BASKET_WIZ_ACTIVE_IDX = i; renderBasketWizardModal(); return; }
        if (rule.nInvoice !== 'hidden' && invNorm) {
          if (seenInvByCase.has(invNorm) && seenInvByCase.get(invNorm) !== cs.caseIndex) {
            w.err = 'Case #' + cs.caseIndex + ': Duplicate N° Invoice "' + cs.nInvoice + '" already used by Case #' + seenInvByCase.get(invNorm) + '.';
            BASKET_WIZ_ACTIVE_IDX = i; renderBasketWizardModal(); return;
          }
          seenInvByCase.set(invNorm, cs.caseIndex);
          const dup = (WB.drafts || []).some(d => String(d.supplier || '').trim().toLowerCase() === supNorm && String(d.invoiceCreditNo || '').trim().toLowerCase() === invNorm)
            || (WB.queries || []).some(q => String(q.supplier || '').trim().toLowerCase() === supNorm && String(q.nInvoice || '').trim().toLowerCase() === invNorm)
            || (WB.requests || []).some(r => String(r.supplier || '').trim().toLowerCase() === supNorm && String(r.nInvoice || '').trim().toLowerCase() === invNorm);
          if (dup) { w.err = 'Case #' + cs.caseIndex + ': N° Invoice "' + cs.nInvoice + '" already exists for supplier "' + w.supplier + '".'; BASKET_WIZ_ACTIVE_IDX = i; renderBasketWizardModal(); return; }
        }
        if (rule.comment === 'required') {
          for (let li = 0; li < cs.chargeLines.length; li++) {
            if (countChars(cs.chargeLines[li].comment) < MIN_COMMENT_CHARS) {
              w.err = 'Case #' + cs.caseIndex + ' Line #' + (li + 1) + ': Comment requires min ' + MIN_COMMENT_CHARS + ' chars.';
              BASKET_WIZ_ACTIVE_IDX = i; renderBasketWizardModal(); return;
            }
          }
        }
      }
      w.saving = true; w.err = ''; renderBasketWizardModal();
      const stamp = new Date().toISOString().replace('T', ' ').slice(0, 19);
      const userLbl = (CURRENT_USER && (CURRENT_USER.displayName || CURRENT_USER.username)) || 'User';
      try {
        if (w.kind === 'query') {
          const idQuery = await sbAllocateTicketId('query');
          const created = [];
          w.cases.forEach((cs) => {
            const respJoined = cs.responsables.join(', ');
            cs.chargeLines.forEach((ln, li) => {
              created.push({
                id: 'ql-' + Date.now() + '-' + cs.caseIndex + '-' + li,
                idQuery, dateHourQuery: stamp,
                company: w.company, supplier: w.supplier, team: '', responsable: respJoined,
                caseIndex: cs.caseIndex, lineIndex: li + 1, followUpTarget: cs.followUpTarget || 'Supplier',
                numberInvoicesQuery: w.cases.length, browseLinkPdf: cs.path, pdfId: cs.pdfId || undefined, pdfFileName: cs.fileName,
                nInvoice: cs.nInvoice, dateInvoice: cs.dateInvoice,
                amount: ln.amount !== '' ? Number(ln.amount) : (Number(cs.totalAmount) || 0),
                typeQuery: cs.typeQuery, concern: cs.concern,
                jobNumber: ln.jobNumber, typeCharge: ln.typeCharge,
                differenceAmount: Number(ln.differenceAmount) || 0,
                comment: String(ln.comment || '').trim(), statut: 'New', createdBy: userLbl,
                statusHistory: [{ id: 'sh-' + Date.now() + '-' + cs.caseIndex + '-' + li, fromStatus: 'Created', toStatus: 'New', changedAt: stamp, changedBy: userLbl, note: 'Created Case #' + cs.caseIndex + ' Line #' + (li + 1) + ' from Document Basket' }]
              });
            });
          });
          await sbInsertQueries(created);
          WB.queries.unshift(...created);
          await sbAssignBasketFiles(w.files.map(f => f.id), 'Query', idQuery);
          SYNC_NOTICE = 'Created Query ' + idQuery + ' (' + w.cases.length + ' case(s), ' + created.length + ' line(s)) — removed from Basket.';
        } else if (w.kind === 'request') {
          const idRequest = await sbAllocateTicketId('request');
          const created = [];
          w.cases.forEach((cs) => {
            const respJoined = cs.responsables.join(', ');
            cs.chargeLines.forEach((ln, li) => {
              created.push({
                id: 'rl-' + Date.now() + '-' + cs.caseIndex + '-' + li,
                idRequest, dateHourRequest: stamp,
                company: w.company, supplier: w.supplier, team: '', responsable: respJoined,
                caseIndex: cs.caseIndex, lineIndex: li + 1, followUpTarget: cs.followUpTarget || 'Supplier',
                numberInvoicesRequest: w.cases.length, browseLinkPdf: cs.path, pdfId: cs.pdfId || undefined, pdfFileName: cs.fileName,
                nInvoice: cs.nInvoice, dateInvoice: cs.dateInvoice,
                amount: ln.amount !== '' ? Number(ln.amount) : (Number(cs.totalAmount) || 0),
                typeRequest: cs.typeQuery, concern: cs.concern,
                jobNumber: ln.jobNumber, typeCharge: ln.typeCharge,
                differenceAmount: Number(ln.differenceAmount) || 0,
                comment: String(ln.comment || '').trim(), statut: 'New', createdBy: userLbl,
                statusHistory: [{ id: 'sh-r-' + Date.now() + '-' + cs.caseIndex + '-' + li, fromStatus: 'Created', toStatus: 'New', changedAt: stamp, changedBy: userLbl, note: 'Created Case #' + cs.caseIndex + ' Line #' + (li + 1) + ' from Document Basket' }]
              });
            });
          });
          await sbInsertRequests(created);
          WB.requests.unshift(...created);
          await sbAssignBasketFiles(w.files.map(f => f.id), 'Request', idRequest);
          SYNC_NOTICE = 'Created Request ' + idRequest + ' (' + w.cases.length + ' case(s), ' + created.length + ' line(s)) — removed from Basket.';
        } else {
          let lastRef = '';
          for (let i = 0; i < w.cases.length; i++) {
            const cs = w.cases[i];
            const firstLn = cs.chargeLines[0] || {};
            const refAZ = String(cs.refAZ || '').trim() || await sbAllocateTicketId('draft');
            lastRef = refAZ;
            const dr = {
              id: 'drf-' + Date.now() + '-' + i, company: w.company, supplier: w.supplier,
              invoiceCreditNo: cs.nInvoice || refAZ, refAZ, directLink: cs.path, pdfId: cs.pdfId || undefined, pdfFileName: cs.fileName,
              amount: cs.totalAmount !== '' ? Number(cs.totalAmount) : (firstLn.amount !== '' ? Number(firstLn.amount) : undefined),
              jobNumber: firstLn.jobNumber || '', comment: firstLn.comment || '',
              statut: 'New', createdBy: userLbl, createdAt: stamp,
              statusHistory: [{ id: 'sh-d-' + Date.now() + '-' + i, fromStatus: 'Created', toStatus: 'New', changedAt: stamp, changedBy: userLbl, note: 'Created from Document Basket' }]
            };
            await sbInsertDraft(dr);
            WB.drafts.unshift(dr);
            await sbAssignBasketFiles([cs.fileId], 'Draft', refAZ);
          }
          SYNC_NOTICE = 'Created ' + w.cases.length + ' Draft(s) (latest: ' + lastRef + ') — removed from Basket.';
        }
        BASKET_SEL = [];
        BASKET_PREVIEW_ID = '';
        window.closeBasketWizard();
        render();
      } catch (e) {
        w.saving = false; w.err = (e && e.message) ? e.message : 'Save failed.';
        renderBasketWizardModal();
      }
    };

    async function handlePdfFileUpload(file, subFolder) {
      const res = await sbUploadPdfFile(file, subFolder);
      if (CURRENT_USER && CURRENT_USER.role === 'admin' && LOCAL_DIR_HANDLE && (await ensureWritePerm(LOCAL_DIR_HANDLE, false))) {
        try {
          const pdfRoot = await LOCAL_DIR_HANDLE.getDirectoryHandle('PDFs', { create: true });
          const subDir = await pdfRoot.getDirectoryHandle(subFolder, { create: true });
          const fh = await subDir.getFileHandle(file.name.replace(/[^a-zA-Z0-9._-]/g, '_'), { create: true });
          const wr = await fh.createWritable(); await wr.write(await file.arrayBuffer()); await wr.close();
        } catch (e) {}
      }
      return res;
    }

    window.openPdfModal = async function(title, path, pdfId, fallbackId) {
      const modal = document.getElementById('pdfModal');
      document.getElementById('pdfModalTitle').textContent = title;
      document.getElementById('pdfModalPath').textContent = path;
      const body = document.getElementById('pdfModalBody'), dl = document.getElementById('pdfDownloadLink');
      dl.classList.add('hidden'); body.innerHTML = '<div style="padding:20px;color:#475569;">Generating signed PDF link...</div>'; modal.classList.remove('hidden');
      if (pdfId || fallbackId) {
        const dataUrl = await readPdfBinary(pdfId, fallbackId);
        if (dataUrl) {
          dl.href = dataUrl; dl.target = '_blank'; dl.rel = 'noopener';
          dl.download = (title.replace(/[^a-zA-Z0-9_-]/g, '_') || 'document') + '.pdf';
          dl.classList.remove('hidden');
          body.innerHTML = '<iframe src="' + esc(dataUrl) + '" style="width:100%;height:100%;border:0;"></iframe>';
          return;
        }
      }
      body.innerHTML = '<div style="max-width:440px;background:#fff;padding:24px;border-radius:8px;border:1px solid #cbd5e1;text-align:center;"><strong>Original Path Referenced</strong><p class="mono" style="font-size:11px;word-break:break-all;color:#475569;">' + esc(path) + '</p></div>';
    };
    window.closePdfModal = function() { document.getElementById('pdfModal').classList.add('hidden'); };

    function renderGroupLogoBadge(compact, darkBg) {
      const b = WB.brandConfig || INITIAL_WB.brandConfig;
      const gName = b.groupName || 'FinLedger Corporate Group';
      const sz = compact ? 26 : 36;
      const img = b.groupLogoUrl
        ? '<img src="' + esc(b.groupLogoUrl) + '" style="width:' + sz + 'px;height:' + sz + 'px;" />'
        : '<div class="gb-fallback" style="width:' + sz + 'px;height:' + sz + 'px;font-size:' + (compact?10:12) + 'px;">GRP</div>';
      return '<div class="group-badge">' + img + '<span style="font-weight:700;font-size:' + (compact?10:11) + 'px;color:' + (darkBg?'#bfdbfe':'#334155') + ';max-width:160px;overflow:hidden;text-overflow:ellipsis;white-space:nowrap;">' + esc(gName) + '</span></div>';
    }

    function renderLogoBadge(size) {
      const b = WB.brandConfig || INITIAL_WB.brandConfig;
      const lg = size === 'lg';
      const img = b.logoUrl
        ? '<img src="' + esc(b.logoUrl) + '" style="width:' + (lg?56:28) + 'px;height:' + (lg?56:28) + 'px;object-fit:contain;border-radius:7px;background:#fff;padding:2px;" />'
        : '<div style="width:' + (lg?56:28) + 'px;height:' + (lg?56:28) + 'px;border-radius:7px;background:#0f172a;border:1px solid #1d4ed8;color:#fff;display:flex;align-items:center;justify-content:center;font-weight:800;">FL</div>';
      return '<div class="logo-float">' + img + '<div><div style="font-weight:800;font-size:' + (lg?16:12) + 'px;color:' + (lg?'#fff':'#0f172a') + ';">' + esc(b.companyName) + '</div>' + (lg ? '<div style="font-size:11px;color:#bfdbfe;">' + esc(b.tagline) + '</div>' : '') + '</div></div>';
    }

    window.openHelpModal = function() {
      const b = WB.brandConfig || INITIAL_WB.brandConfig;
      document.getElementById('helpBannerBrand').innerHTML = '<div style="display:flex;align-items:center;gap:14px;flex-wrap:wrap;">' + renderGroupLogoBadge(false, true) + '<div style="width:1px;height:28px;background:#334155;"></div>' + renderLogoBadge('lg') + '</div>';
      const modes = [
        ['Air Freight Transport (Aerien)', 'Express Cargo · AWB & Surcharge Control', b.airImageUrl, 'Validates air waybill tariffs, fuel security surcharges, and airport variances before posting.'],
        ['Maritime Freight Transport (Maritime)', 'Ocean FCL/LCL · Demurrage, THC & BAF', b.maritimeImageUrl, 'Tracks ocean freight drafts, container detention disputes, and supplier credit notes.'],
        ['Land Freight Transport (Terrestre)', 'Road Haulage · CMR & Cross-Border Invoices', b.terreImageUrl, 'Manages European haulage invoicing, customs backup checks, and workflow follow-up escalation.']
      ];
      document.getElementById('helpModalBody').innerHTML = '<div style="background:#fff;border:1px solid #e2e8f0;border-radius:8px;padding:14px;margin-bottom:14px;"><strong>Multi-Modal Freight Invoice &amp; Query Control Platform</strong><p style="margin:4px 0 0;font-size:11px;color:#475569;">Unified accounting supervision across Air, Maritime, and Land freight operations. Upload Group Logo, Company Logo, and Transport photos in Admin &rarr; Logo &amp; Transport.</p></div><div class="grid-3">' +
        modes.map(m => '<div style="background:#fff;border:1px solid #cbd5e1;border-radius:10px;overflow:hidden;"><div style="height:175px;background:#0f172a;"><img src="' + esc(m[2]) + '" style="width:100%;height:100%;object-fit:cover;" onerror="this.style.display=\\'none\\'" /></div><div style="padding:12px;"><strong style="color:#1e3a8a;">' + esc(m[0]) + '</strong><div style="font-size:10px;color:#64748b;margin:2px 0 6px;">' + esc(m[1]) + '</div><p style="margin:0;font-size:11px;color:#334155;line-height:1.45;">' + esc(m[3]) + '</p></div></div>').join('') +
      '</div>';
      document.getElementById('helpModal').classList.remove('hidden');
    };
    window.closeHelpModal = function() { document.getElementById('helpModal').classList.add('hidden'); };

    function canAccess(screenKey) {
      if (!CURRENT_USER) return false;
      if (screenKey === 'reports_500') return CURRENT_USER.role === 'admin';
      if (CURRENT_USER.role === 'admin') return true;
      if (screenKey === 'executive_analytics' && (CURRENT_USER.permissions || []).includes('dashboard')) return true;
      return (CURRENT_USER.permissions || []).includes(screenKey);
    }
    function canView(viewKey) {
      if (!CURRENT_USER) return false;
      if (CURRENT_USER.role === 'admin') return true;
      if (!CURRENT_USER.viewPermissions) return true;
      return CURRENT_USER.viewPermissions.includes(viewKey);
    }

    function exportCsv(filename, headers, rows) {
      const escCsv = (v) => { const s = String(v ?? ''); return (s.includes(',') || s.includes('"') || s.includes('\\n')) ? '"' + s.replace(/"/g, '""') + '"' : s; };
      const csv = [headers.map(escCsv).join(','), ...rows.map(r => r.map(escCsv).join(','))].join('\\r\\n');
      const a = document.createElement('a');
      a.href = URL.createObjectURL(new Blob(['\\uFEFF' + csv], { type: 'text/csv;charset=utf-8;' }));
      a.download = filename;
      document.body.appendChild(a); a.click(); document.body.removeChild(a);
    }

    function exportExcel(filename, sheetTitle, headers, rows) {
      return exportExcelWithLinks(filename, sheetTitle, headers, rows, -1);
    }

    function exportExcelWithLinks(filename, sheetTitle, headers, rows, linkColIdx) {
      const safeName = filename.toLowerCase().endsWith('.xls') ? filename : filename + '.xls';
      const cleanSheet = String(sheetTitle || 'Report').replace(/[\\\\/?*[\\]:]/g, ' ').slice(0, 31) || 'Report';
      const hdrCells = headers.map(h => '<Cell ss:StyleID="hdr"><Data ss:Type="String">' + escXml(h) + '</Data></Cell>').join('');
      const bodyRows = rows.map(row => '<Row>' + row.map((v, ci) => {
        if (ci === linkColIdx && v && typeof v === 'object' && v.url) {
          return '<Cell ss:StyleID="link" ss:HRef="' + escXml(v.url) + '"><Data ss:Type="String">' + escXml(v.label || v.url) + '</Data></Cell>';
        }
        if (ci === linkColIdx && typeof v === 'string' && /^(https?:\\/\\/|file:\\/\\/|data:|\\.\\/)/i.test(v)) {
          return '<Cell ss:StyleID="link" ss:HRef="' + escXml(v) + '"><Data ss:Type="String">' + escXml(v) + '</Data></Cell>';
        }
        if (typeof v === 'number' && !Number.isNaN(v)) {
          return '<Cell ss:StyleID="num"><Data ss:Type="Number">' + v + '</Data></Cell>';
        }
        return '<Cell ss:StyleID="txt"><Data ss:Type="String">' + escXml(v && typeof v === 'object' ? (v.label || '') : v) + '</Data></Cell>';
      }).join('') + '</Row>').join('');
      const xml = '<?xml version="1.0" encoding="UTF-8"?><?mso-application progid="Excel.Sheet"?><Workbook xmlns="urn:schemas-microsoft-com:office:spreadsheet" xmlns:ss="urn:schemas-microsoft-com:office:spreadsheet"><Styles><Style ss:ID="title"><Font ss:Bold="1" ss:Size="12" ss:Color="#0F172A"/></Style><Style ss:ID="hdr"><Font ss:Bold="1" ss:Size="10" ss:Color="#FFFFFF"/><Interior ss:Color="#0F172A" ss:Pattern="Solid"/></Style><Style ss:ID="txt"><Font ss:Size="10" ss:Color="#0F172A"/></Style><Style ss:ID="link"><Font ss:Size="10" ss:Color="#1D4ED8" ss:Underline="Single"/></Style><Style ss:ID="num"><Font ss:Size="10" ss:Color="#0F172A"/><NumberFormat ss:Format="#,##0.00"/></Style></Styles><Worksheet ss:Name="' + escXml(cleanSheet) + '"><Table><Row><Cell ss:StyleID="title"><Data ss:Type="String">' + escXml(sheetTitle) + ' (' + rows.length + ')</Data></Cell></Row><Row>' + hdrCells + '</Row>' + bodyRows + '</Table></Worksheet></Workbook>';
      const a = document.createElement('a');
      a.href = URL.createObjectURL(new Blob([xml], { type: 'application/vnd.ms-excel;charset=utf-8' }));
      a.download = safeName;
      document.body.appendChild(a); a.click(); document.body.removeChild(a);
    }

    function resolveFileHyperlinkObj(rawPath, pdfId, fileName) {
      const label = fileName || rawPath || 'Open File';
      const p = String(rawPath || '').trim();
      if (/^https?:\\/\\//i.test(p)) return { url: p, label };
      if (p) {
        const clean = p.replace(/^\\/+/, '');
        const base = (typeof window !== 'undefined' && window.location && window.location.origin && window.location.origin !== 'null') ? window.location.origin : '';
        if (clean.startsWith('basket/') || clean.startsWith('api/')) return { url: base ? (base + '/' + clean) : clean, label };
        if (pdfId && base) return { url: base + '/api/pdfs/' + encodeURIComponent(pdfId), label };
        return { url: base ? (base + '/api/pdfs/' + encodeURIComponent(clean)) : clean, label };
      }
      if (pdfId) {
        const base = (typeof window !== 'undefined' && window.location && window.location.origin && window.location.origin !== 'null') ? window.location.origin : '';
        return { url: base ? (base + '/api/pdfs/' + encodeURIComponent(pdfId)) : pdfId, label };
      }
      return { url: '', label: '—' };
    }

    window.exportDraftExcelWithLinks = () => {
      const list = window._draftFilteredRows || (WB.drafts || []);
      const coTag = DRAFT_FILTERS.company || 'ALL';
      const spTag = DRAFT_FILTERS.supplier || 'ALL';
      const headers = ['Company','Supplier','N° Invoice/Credit','RefAZ','Job','Amount','Statut','Age(d)','File (Hyperlink)','Owner','Audit Note'];
      const rows = list.map(d => [d.company, d.supplier, d.invoiceCreditNo, d.refAZ, d.jobNumber||'', d.amount!==undefined&&d.amount!==''?Number(d.amount):'', d.statut||'New', getDraftSla(d.createdAt).days, resolveFileHyperlinkObj(d.directLink, d.pdfId, d.pdfFileName||d.directLink), d.createdBy||'', d.comment||'']);
      exportExcelWithLinks('Draft_Report_' + cleanSeg(coTag,'ALL') + '_' + cleanSeg(spTag,'ALL'), 'Draft Invoices (' + coTag + ')', headers, rows, 8);
    };

    window.exportQueryLogExcelWithLinks = (sourceKey) => {
      const list = sourceKey === 'search' ? (window._qsFilteredRows || WB.queries || []) : (window._fuFilteredRows || WB.queries || []);
      const coTag = sourceKey === 'search' ? 'ALL' : (FU_FILTERS.company || 'ALL');
      const spTag = sourceKey === 'search' ? (SEARCH_FILTERS.supplier || 'ALL') : (FU_FILTERS.supplier || 'ALL');
      const headers = ['ID Query','Case #','Date','Company','Supplier','Responsable','Follow-Up','Concern','Type Query','N° Invoice','Date Invoice','Amount','Diff','Job N°','Type Charge','RefAZ','Statut','File (Hyperlink)','Comment'];
      const rows = list.map(q => [q.idQuery, q.caseIndex||1, q.dateHourQuery||'', q.company||'', q.supplier||'', q.responsable||'', q.followUpTarget||'', q.concern||'', q.typeQuery||'', q.nInvoice||'', q.dateInvoice||'', Number(q.amount)||0, Number(q.differenceAmount)||0, q.jobNumber||'', q.typeCharge||'', q.refAZ||'', q.statut||'', resolveFileHyperlinkObj(q.browseLinkPdf, q.pdfId, q.pdfFileName||q.browseLinkPdf), q.comment||'']);
      exportExcelWithLinks('Query_Log_' + cleanSeg(coTag,'ALL') + '_' + cleanSeg(spTag,'ALL'), 'Query Log (' + coTag + ')', headers, rows, 17);
    };

    function buildMasterCaseLogRows() {
      const out = [];
      const fmtTimeline = (hist, fallbackDate, fallbackBy, fallbackNote) => {
        const list = (Array.isArray(hist) && hist.length) ? hist : [{ changedAt: fallbackDate || '', fromStatus: 'Created', toStatus: 'New', changedBy: fallbackBy || '', note: fallbackNote || '' }];
        return list.map(h => (String(h.changedAt||'').slice(0,16)) + ' [' + (h.fromStatus||'') + '→' + (h.toStatus||'') + '] ' + (h.changedBy||'') + (h.note ? ': ' + h.note : '')).join('  |  ');
      };
      (WB.queries || []).forEach(q => {
        out.push({
          uid: 'Q-' + q.id, kind: 'Query', refId: q.idQuery, caseIndex: q.caseIndex || 1, refAZ: q.refAZ || '',
          company: q.company || '', supplier: q.supplier || '', nInvoice: q.nInvoice || '', dateInvoice: q.dateInvoice || '',
          amount: Number(q.amount) || 0, diff: Number(q.differenceAmount) || 0, concern: q.concern || '',
          typeLabel: q.typeQuery || '', responsable: q.responsable || '', followUpTarget: q.followUpTarget || 'Supplier',
          statut: q.statut || 'New', age: getAgeDays(q.dateHourQuery), filePath: q.browseLinkPdf || '', pdfId: q.pdfId || '',
          fileName: q.pdfFileName || q.browseLinkPdf || '', rawId: q.id, dateCreated: q.dateHourQuery || '',
          timeline: fmtTimeline(q.statusHistory, q.dateHourQuery, q.createdBy || q.responsable, q.comment)
        });
      });
      (WB.requests || []).forEach(r => {
        out.push({
          uid: 'R-' + r.id, kind: 'Request', refId: r.idRequest, caseIndex: r.caseIndex || 1, refAZ: r.refAZ || '',
          company: r.company || '', supplier: r.supplier || '', nInvoice: r.nInvoice || '', dateInvoice: r.dateInvoice || '',
          amount: Number(r.amount) || 0, diff: Number(r.differenceAmount) || 0, concern: r.concern || '',
          typeLabel: r.typeRequest || '', responsable: r.responsable || '', followUpTarget: r.followUpTarget || 'Supplier',
          statut: r.statut || 'New', age: getAgeDays(r.dateHourRequest), filePath: r.browseLinkPdf || '', pdfId: r.pdfId || '',
          fileName: r.pdfFileName || r.browseLinkPdf || '', rawId: r.id, dateCreated: r.dateHourRequest || '',
          timeline: fmtTimeline(r.statusHistory, r.dateHourRequest, r.createdBy || r.responsable, r.comment)
        });
      });
      (WB.drafts || []).forEach(d => {
        out.push({
          uid: 'D-' + d.id, kind: 'Draft', refId: d.refAZ, caseIndex: 1, refAZ: d.refAZ || '',
          company: d.company || '', supplier: d.supplier || '', nInvoice: d.invoiceCreditNo || '', dateInvoice: String(d.createdAt||'').slice(0,10),
          amount: Number(d.amount) || 0, diff: 0, concern: 'Draft Pre-Posting',
          typeLabel: 'Draft Pre-Posting', responsable: d.createdBy || '', followUpTarget: 'Internal Colleague',
          statut: d.statut || 'New', age: getAgeDays(d.createdAt), filePath: d.directLink || '', pdfId: d.pdfId || '',
          fileName: d.pdfFileName || d.directLink || '', rawId: d.id, dateCreated: d.createdAt || '',
          timeline: fmtTimeline(d.statusHistory, d.createdAt, d.createdBy, d.comment)
        });
      });
      return out.sort((a, b) => String(b.dateCreated).localeCompare(String(a.dateCreated)));
    }

    window.exportMasterCaseLogExcel = () => {
      const list = window._masterLogFiltered || buildMasterCaseLogRows();
      const headers = ['Ticket ID','Kind','Case #','RefAZ','Company','Supplier','N° Invoice','Date Inv','Amount','Diff','Concern','Type','Responsable','Follow-Up','Statut','Age(d)','File (Hyperlink)','Full Case History (One Line Log)'];
      const rows = list.map(r => [r.refId, r.kind, r.caseIndex, r.refAZ, r.company, r.supplier, r.nInvoice, r.dateInvoice, r.amount, r.diff, r.concern, r.typeLabel, r.responsable, r.followUpTarget, r.statut, r.age, resolveFileHyperlinkObj(r.filePath, r.pdfId, r.fileName), r.timeline]);
      exportExcelWithLinks('Master_Case_Log', 'Master Case Log (All Cases)', headers, rows, 16);
    };

    function renderMasterCaseLog(el) {
      const all = buildMasterCaseLogRows();
      const q = String(MASTER_LOG_FILTERS.q || HDR_SEARCH || '').trim().toLowerCase();
      const rows = all.filter(r => {
        if (MASTER_LOG_FILTERS.kind !== 'ALL' && r.kind !== MASTER_LOG_FILTERS.kind) return false;
        if (MASTER_LOG_FILTERS.company && r.company !== MASTER_LOG_FILTERS.company) return false;
        if (MASTER_LOG_FILTERS.supplier && r.supplier !== MASTER_LOG_FILTERS.supplier) return false;
        if (MASTER_LOG_FILTERS.status && r.statut !== MASTER_LOG_FILTERS.status) return false;
        if (q && !(r.refId + ' ' + r.refAZ + ' ' + r.company + ' ' + r.supplier + ' ' + r.nInvoice + ' ' + r.concern + ' ' + r.typeLabel + ' ' + r.responsable + ' ' + r.statut + ' ' + r.timeline).toLowerCase().includes(q)) return false;
        return true;
      });
      window._masterLogFiltered = rows;
      el.innerHTML = \`
        <div class="panel">
          <div class="panel-head" style="flex-wrap:wrap;gap:8px;">
            <div>
              <h3>MASTER CASE LOG · All Queries, Requests &amp; Drafts (\${rows.length} cases — 1 line per case file)</h3>
              <p>Unified lifecycle log with Ticket ID, RefAZ, Status, Follow-Up Target, File Link, and complete chronological audit history on one line.</p>
            </div>
            <div style="display:flex;gap:6px;flex-wrap:wrap;">
              <button type="button" class="btn-dark" onclick="returnToDashboard()">&larr; Return to Menu</button>
              <button type="button" class="btn-excel" onclick="exportMasterCaseLogExcel()">Export Excel (with File Links)</button>
            </div>
          </div>
          <div class="toolbar">
            <input id="mlQ" placeholder="Search ID, RefAZ, Invoice, Supplier, Timeline..." value="\${esc(MASTER_LOG_FILTERS.q)}" />
            <select id="mlKind">
              <option value="ALL" \${MASTER_LOG_FILTERS.kind==='ALL'?'selected':''}>All Kinds</option>
              <option value="Query" \${MASTER_LOG_FILTERS.kind==='Query'?'selected':''}>Queries</option>
              <option value="Request" \${MASTER_LOG_FILTERS.kind==='Request'?'selected':''}>Requests</option>
              <option value="Draft" \${MASTER_LOG_FILTERS.kind==='Draft'?'selected':''}>Drafts</option>
            </select>
            <select id="mlComp"><option value="">All Companies</option>\${WB.companies.map(c=>'<option '+(MASTER_LOG_FILTERS.company===c.company?'selected':'')+'>'+esc(c.company)+'</option>').join('')}</select>
            <select id="mlSupp"><option value="">All Suppliers</option>\${WB.suppliers.map(s=>'<option '+(MASTER_LOG_FILTERS.supplier===s.supplierName?'selected':'')+'>'+esc(s.supplierName)+'</option>').join('')}</select>
            <select id="mlStat"><option value="">All Statuses</option>\${WB.statuses.map(s=>'<option '+(MASTER_LOG_FILTERS.status===s.typeStatut?'selected':'')+'>'+esc(s.typeStatut)+'</option>').join('')}</select>
            <button type="button" class="btn-light" onclick="MASTER_LOG_FILTERS={kind:'ALL',company:'',supplier:'',status:'',q:''};render()">Reset</button>
          </div>
          <div class="table-scroll" style="max-height:72vh;">
            <table style="font-size:11px;">
              <thead><tr>
                <th>ID</th><th>Kind</th><th>Case</th><th>RefAZ</th><th>Co.</th><th>Supplier</th><th>N&deg; Inv</th><th class="num">Amount</th><th class="num">Diff</th><th>Concern / Type</th><th>Resp.</th><th>Follow-Up</th><th>Statut</th><th>Age</th><th>File</th><th style="min-width:340px;">Complete Case History Log (All Events)</th><th>Contact</th>
              </tr></thead>
              <tbody>\${rows.length ? rows.map(r => '<tr>' +
                '<td class="mono" style="font-weight:700;color:#1e3a8a;">' + esc(r.refId) + '</td>' +
                '<td><strong>' + esc(r.kind) + '</strong></td>' +
                '<td class="mono">#' + r.caseIndex + '</td>' +
                '<td class="mono">' + esc(r.refAZ || '—') + '</td>' +
                '<td class="mono">' + esc(r.company) + '</td>' +
                '<td>' + esc(r.supplier) + '</td>' +
                '<td class="mono">' + esc(r.nInvoice || '—') + '</td>' +
                '<td class="num">' + r.amount.toFixed(2) + '</td>' +
                '<td class="num" style="color:#b91c1c;font-weight:700;">' + r.diff.toFixed(2) + '</td>' +
                '<td><div><strong>' + esc(r.concern || '—') + '</strong></div><div style="font-size:10px;color:#475569;">' + esc(r.typeLabel || '') + '</div></td>' +
                '<td>' + esc(r.responsable || '—') + '</td>' +
                '<td>' + esc(r.followUpTarget || '—') + '</td>' +
                '<td><strong>' + esc(r.statut) + '</strong></td>' +
                '<td class="mono">' + r.age + 'd</td>' +
                '<td><button type="button" class="link-btn" onclick="openPdfModal(\\'' + esc(r.refId) + '\\',\\'' + esc(r.filePath) + '\\',\\'' + esc(r.pdfId) + '\\',\\'' + esc(r.rawId) + '\\')">File</button></td>' +
                '<td style="font-size:10px;color:#334155;white-space:normal;line-height:1.35;">' + esc(r.timeline) + '</td>' +
                '<td><button type="button" class="btn-primary" style="padding:2px 7px;font-size:10px;" onclick="openOutlookContactModal(\\'' + esc(r.kind) + '\\',\\'' + esc(r.refId) + '\\')">Contact</button></td>' +
              '</tr>').join('') : '<tr><td colspan="17" style="text-align:center;padding:24px;color:#64748b;">No case records match filters.</td></tr>'}</tbody>
            </table>
          </div>
        </div>
      \`;
      document.getElementById('mlQ').oninput = (e) => { MASTER_LOG_FILTERS.q = e.target.value; renderActiveView(document.getElementById('viewContent')); };
      document.getElementById('mlKind').onchange = (e) => { MASTER_LOG_FILTERS.kind = e.target.value; renderActiveView(document.getElementById('viewContent')); };
      document.getElementById('mlComp').onchange = (e) => { MASTER_LOG_FILTERS.company = e.target.value; renderActiveView(document.getElementById('viewContent')); };
      document.getElementById('mlSupp').onchange = (e) => { MASTER_LOG_FILTERS.supplier = e.target.value; renderActiveView(document.getElementById('viewContent')); };
      document.getElementById('mlStat').onchange = (e) => { MASTER_LOG_FILTERS.status = e.target.value; renderActiveView(document.getElementById('viewContent')); };
    }

    window.openOutlookContactModal = (kind, refId) => {
      const k = String(kind || 'Query');
      let lines = [];
      if (k === 'Query') lines = (WB.queries || []).filter(x => x.idQuery === refId);
      else if (k === 'Request') lines = (WB.requests || []).filter(x => x.idRequest === refId);
      else lines = (WB.drafts || []).filter(x => x.refAZ === refId);
      if (!lines.length) { SYNC_NOTICE = 'No files found for ' + refId; render(); return; }
      const head = lines[0];
      const company = head.company || '';
      const supplier = head.supplier || '';
      const typeQ = head.typeQuery || head.typeRequest || 'Draft Pre-Posting';
      const target = head.followUpTarget || 'Supplier';
      const emailOpts = getFollowUpEmailOptionsJs(company, supplier, target);
      const files = [];
      const seenF = new Set();
      lines.forEach((ln, idx) => {
        const fPath = ln.browseLinkPdf || ln.directLink || '';
        const fName = ln.pdfFileName || (fPath ? fPath.split('/').pop() : (refId + '_' + (idx + 1) + '.pdf'));
        const fKey = fName + '|' + (ln.pdfId || fPath);
        if (!seenF.has(fKey)) {
          seenF.add(fKey);
          files.push({ key: fKey, fileName: fName, path: fPath, pdfId: ln.pdfId || '', rawId: ln.id || '', selected: true });
        }
      });
      const totalAmt = lines.reduce((s, l) => s + (Number(l.amount) || 0), 0);
      const totalDiff = lines.reduce((s, l) => s + (Number(l.differenceAmount) || 0), 0);
      const bodyLines = [
        'Hello,',
        '',
        'Regarding ' + k + ' ID: ' + refId + ' (' + typeQ + ')',
        'Company: ' + company,
        'Supplier: ' + supplier,
        'Total Amount: ' + totalAmt.toFixed(2) + (totalDiff ? (' | Variance: ' + totalDiff.toFixed(2)) : ''),
        'Cases / Invoices: ' + lines.map(l => (l.nInvoice || l.invoiceCreditNo || ('Case ' + (l.caseIndex || 1)))).join(', '),
        'Attached Files: ' + files.map(f => f.fileName).join(', '),
        '',
        'Details:',
        ...lines.map((l, i) => '- #' + (i + 1) + ' Inv: ' + (l.nInvoice || l.invoiceCreditNo || '—') + ' | Job: ' + (l.jobNumber || '—') + ' | Amt: ' + (Number(l.amount) || 0).toFixed(2) + ' | ' + (l.comment || '')),
        '',
        'Kind regards,',
        (CURRENT_USER && (CURRENT_USER.displayName || CURRENT_USER.username)) || 'FinLedger AP Team'
      ];
      OUTLOOK_MODAL = {
        kind: k, refId, company, supplier, typeQ, target,
        toEmails: emailOpts.slice(0, 5).map(o => o.email),
        customTo: '',
        subject: '[' + refId + '] ' + typeQ + ' — ' + supplier,
        body: bodyLines.join('\\n'),
        files,
        busy: false,
        msg: ''
      };
      renderOutlookContactModal();
    };

    window.closeOutlookContactModal = () => {
      OUTLOOK_MODAL = null;
      const old = document.getElementById('outlookContactModal');
      if (old) old.remove();
    };

    window.renderOutlookContactModal = () => {
      let host = document.getElementById('outlookContactModal');
      if (!OUTLOOK_MODAL) { if (host) host.remove(); return; }
      if (!host) {
        host = document.createElement('div');
        host.id = 'outlookContactModal';
        host.style.cssText = 'position:fixed;inset:0;z-index:95;background:rgba(15,23,42,0.72);display:flex;align-items:center;justify-content:center;padding:12px;';
        document.body.appendChild(host);
      }
      const m = OUTLOOK_MODAL;
      const opts = getFollowUpEmailOptionsJs(m.company, m.supplier, m.target);
      host.innerHTML = '<div style="width:100%;max-width:740px;max-height:92vh;background:#fff;border-radius:12px;overflow:hidden;display:flex;flex-direction:column;box-shadow:0 25px 60px rgba(0,0,0,0.45);">' +
        '<div style="background:#0078d4;color:#fff;padding:10px 14px;display:flex;justify-content:space-between;align-items:center;">' +
          '<div><strong style="font-size:13px;">Contact via Outlook &middot; ' + esc(m.kind) + ' ' + esc(m.refId) + '</strong><div style="font-size:10px;opacity:0.9;">Subject &amp; selected files ready for Outlook (.eml attaches actual files directly)</div></div>' +
          '<button type="button" class="btn-dark" style="padding:3px 10px;font-size:11px;" onclick="closeOutlookContactModal()">Close</button>' +
        '</div>' +
        '<div style="padding:14px;overflow-y:auto;display:flex;flex-direction:column;gap:10px;">' +
          (m.msg ? '<div class="alert alert-ok" style="margin:0;font-size:11px;">' + esc(m.msg) + '</div>' : '') +
          '<div style="display:grid;grid-template-columns:190px 1fr;gap:8px;">' +
            '<div class="field"><label style="font-size:10px;">Recipient Filter</label><select onchange="OUTLOOK_MODAL.target=this.value;OUTLOOK_MODAL.toEmails=getFollowUpEmailOptionsJs(OUTLOOK_MODAL.company,OUTLOOK_MODAL.supplier,this.value).map(x=>x.email);renderOutlookContactModal()">' +
              '<option value="Supplier" ' + (m.target==='Supplier'?'selected':'') + '>Supplier Only</option>' +
              '<option value="Internal Colleague" ' + (m.target==='Internal Colleague'?'selected':'') + '>Colleague Only</option>' +
              '<option value="Both" ' + (m.target==='Both'?'selected':'') + '>Both (Supplier + Colleague)</option>' +
            '</select></div>' +
            '<div class="field"><label style="font-size:10px;">To (Selected Emails)</label><input value="' + esc(m.toEmails.join('; ')) + '" oninput="OUTLOOK_MODAL.toEmails=this.value.split(/[;,]+/).map(x=>x.trim()).filter(Boolean)" placeholder="email@company.com; ..." /></div>' +
          '</div>' +
          '<div style="display:flex;flex-wrap:wrap;gap:4px;">' +
            (opts.length ? opts.map(o => {
              const on = m.toEmails.includes(o.email);
              return '<button type="button" onclick="window.toggleOutlookToEmail(\\'' + esc(o.email).replace(/\\x27/g, "\\\\'") + '\\')" style="font-size:10px;padding:2px 7px;border-radius:4px;cursor:pointer;border:1px solid ' + (on?'#0078d4':'#cbd5e1') + ';background:' + (on?'#e0f2fe':'#f8fafc') + ';color:#0f172a;">' + (on?'&#10003; ':'+ ') + '[' + esc(o.group) + '] ' + esc(o.label) + '</button>';
            }).join('') : '<span style="font-size:11px;color:#b45309;">No stored email for this target — enter address manually in To field.</span>') +
          '</div>' +
          '<div class="field"><label style="font-size:10px;">Subject (Auto-filled: ID + Type Query)</label><input value="' + esc(m.subject) + '" oninput="OUTLOOK_MODAL.subject=this.value" /></div>' +
          '<div class="field"><label style="font-size:10px;">Select Query Files to Attach (' + m.files.filter(f=>f.selected).length + ' / ' + m.files.length + ')</label>' +
            '<div style="border:1px solid #cbd5e1;border-radius:6px;padding:6px 8px;background:#f8fafc;max-height:130px;overflow-y:auto;display:flex;flex-direction:column;gap:4px;">' +
              m.files.map((f, fi) => '<label style="font-size:11px;display:flex;align-items:center;gap:6px;cursor:pointer;"><input type="checkbox" ' + (f.selected?'checked':'') + ' onchange="OUTLOOK_MODAL.files[' + fi + '].selected=this.checked;renderOutlookContactModal()" /><span class="mono">' + esc(f.fileName) + '</span></label>').join('') +
            '</div>' +
          '</div>' +
          '<div class="field"><label style="font-size:10px;">Message Body</label><textarea rows="6" oninput="OUTLOOK_MODAL.body=this.value" style="font-size:11px;font-family:inherit;">' + esc(m.body) + '</textarea></div>' +
          '<div style="display:flex;gap:8px;justify-content:flex-end;flex-wrap:wrap;">' +
            '<button type="button" class="btn-light" onclick="window.openOutlookMailto()">Open Outlook (mailto:)</button>' +
            '<button type="button" class="btn-primary" style="background:#0078d4;" ' + (m.busy?'disabled':'') + ' onclick="window.downloadOutlookEmlWithAttachments()">' + (m.busy?'Building .eml...':'Download Outlook Draft (.eml with Attachments)') + '</button>' +
          '</div>' +
        '</div>' +
      '</div>';
    };

    window.toggleOutlookToEmail = (email) => {
      if (!OUTLOOK_MODAL) return;
      const idx = OUTLOOK_MODAL.toEmails.indexOf(email);
      if (idx >= 0) OUTLOOK_MODAL.toEmails.splice(idx, 1);
      else OUTLOOK_MODAL.toEmails.push(email);
      renderOutlookContactModal();
    };

    window.openOutlookMailto = () => {
      if (!OUTLOOK_MODAL) return;
      const m = OUTLOOK_MODAL;
      const to = m.toEmails.join(';');
      const url = 'mailto:' + encodeURIComponent(to) + '?subject=' + encodeURIComponent(m.subject) + '&body=' + encodeURIComponent(m.body);
      window.location.href = url;
    };

    function bytesToBase64Chunks(bytes) {
      let bin = '';
      for (let i = 0; i < bytes.length; i++) bin += String.fromCharCode(bytes[i]);
      const b64 = btoa(bin);
      return b64.replace(/(.{76})/g, '$1\\r\\n');
    }

    window.downloadOutlookEmlWithAttachments = async () => {
      if (!OUTLOOK_MODAL) return;
      const m = OUTLOOK_MODAL;
      m.busy = true; m.msg = ''; renderOutlookContactModal();
      const boundary = '----=_FinLedger_' + Date.now();
      const parts = [
        'X-Unsent: 1',
        'To: ' + m.toEmails.join(', '),
        'Subject: =?UTF-8?B?' + btoa(unescape(encodeURIComponent(m.subject))) + '?=',
        'MIME-Version: 1.0',
        'Content-Type: multipart/mixed; boundary="' + boundary + '"',
        '',
        '--' + boundary,
        'Content-Type: text/plain; charset="UTF-8"',
        'Content-Transfer-Encoding: 8bit',
        '',
        m.body.replace(/\\r?\\n/g, '\\r\\n'),
        ''
      ];
      let attached = 0;
      const selFiles = m.files.filter(f => f.selected);
      for (const f of selFiles) {
        try {
          let bytes = null;
          if (typeof resolvePdfBytes === 'function') {
            bytes = await resolvePdfBytes(m.refId, f.path, f.pdfId, f.rawId);
          }
          if (!bytes && f.path) {
            const resp = await fetch(f.path.startsWith('http') ? f.path : ('/api/pdfs/' + encodeURIComponent(f.pdfId || f.fileName)));
            if (resp.ok) bytes = new Uint8Array(await resp.arrayBuffer());
          }
          if (bytes && bytes.length) {
            const b64 = bytesToBase64Chunks(bytes);
            const safeName = String(f.fileName || 'attachment.pdf').replace(/"/g, '');
            const mime = safeName.toLowerCase().endsWith('.xlsx') ? 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' : safeName.toLowerCase().endsWith('.csv') ? 'text/csv' : 'application/pdf';
            parts.push('--' + boundary);
            parts.push('Content-Type: ' + mime + '; name="' + safeName + '"');
            parts.push('Content-Disposition: attachment; filename="' + safeName + '"');
            parts.push('Content-Transfer-Encoding: base64');
            parts.push('');
            parts.push(b64);
            attached++;
          }
        } catch (_e) {}
      }
      parts.push('--' + boundary + '--');
      parts.push('');
      const emlBlob = new Blob([parts.join('\\r\\n')], { type: 'message/rfc822;charset=utf-8' });
      const a = document.createElement('a');
      a.href = URL.createObjectURL(emlBlob);
      a.download = cleanSeg(m.refId, 'QUERY') + '_Outlook_Draft.eml';
      document.body.appendChild(a); a.click(); document.body.removeChild(a);
      m.busy = false;
      m.msg = 'Downloaded Outlook draft (.eml) with ' + attached + ' / ' + selFiles.length + ' selected file(s) attached. Double-click the .eml file to open in Microsoft Outlook.';
      renderOutlookContactModal();
    };

    function exportPdf(filename, title, headers, rows) {
      const safeName = filename.toLowerCase().endsWith('.pdf') ? filename : filename + '.pdf';
      const toAscii = (s) => String(s ?? '').replace(/\\u2014|\\u2013/g, '-').replace(/\\u2192/g, '->').replace(/\\u2265/g, '>=').replace(/[^\\x20-\\x7e]/g, ' ');
      const pEsc = (s) => toAscii(s).replace(/\\\\/g, '\\\\\\\\').replace(/\\(/g, '\\\\(').replace(/\\)/g, '\\\\)');
      const pageW = 842, marginX = 24, usableW = pageW - 48, colCount = Math.max(1, headers.length);
      const weights = headers.map((h, ci) => { let m = h.length; for (let r=0;r<Math.min(rows.length,35);r++) m = Math.max(m, String(rows[r]?.[ci]??'').length); return Math.min(28, Math.max(6, m)); });
      const tw = weights.reduce((a,b)=>a+b, 0) || 1;
      const widths = weights.map(w => (w / tw) * usableW);
      const rowH = 16, topY = 528, perPage = 29, pages = Math.max(1, Math.ceil(rows.length / perPage));
      const streams = [];
      for (let p=0; p<pages; p++) {
        const sl = rows.slice(p*perPage, (p+1)*perPage);
        const cmds = ['0.059 0.090 0.165 rg', marginX + ' 546 ' + usableW + ' 30 re f', '1 1 1 rg', 'BT /F2 11 Tf ' + (marginX+10) + ' 558 Td (' + pEsc(title) + ') Tj ET', '0.118 0.161 0.231 rg', marginX + ' ' + (topY-rowH) + ' ' + usableW + ' ' + rowH + ' re f', '1 1 1 rg'];
        let cx = marginX;
        for (let c=0; c<colCount; c++) { const cw = widths[c]; const mc = Math.max(3, Math.floor((cw-6)/4.3)); cmds.push('BT /F2 7 Tf ' + (cx+3) + ' ' + (topY-11) + ' Td (' + pEsc(String(headers[c]||'').slice(0,mc)) + ') Tj ET'); cx += cw; }
        sl.forEach((row, ri) => {
          const yb = topY - rowH*(ri+1) - rowH;
          if (ri%2===1) { cmds.push('0.973 0.980 0.988 rg'); cmds.push(marginX + ' ' + yb + ' ' + usableW + ' ' + rowH + ' re f'); }
          cmds.push('0.059 0.090 0.165 rg');
          let rx = marginX;
          for (let c=0; c<colCount; c++) { const cw = widths[c]; const mc = Math.max(3, Math.floor((cw-6)/4.1)); let txt = String(row[c]??''); if (txt.length>mc) txt = txt.slice(0,mc-2)+'..'; cmds.push('BT /F1 6.8 Tf ' + (rx+3) + ' ' + (yb+5) + ' Td (' + pEsc(txt) + ') Tj ET'); rx += cw; }
        });
        streams.push(cmds.join('\\n'));
      }
      const objs = []; const pIds = []; let nextId = 5;
      for (let i=0; i<streams.length; i++) { const cid=nextId++, pid=nextId++; pIds.push(pid); objs[cid]='<< /Length ' + streams[i].length + ' >>\\nstream\\n' + streams[i] + '\\nendstream'; objs[pid]='<< /Type /Page /Parent 2 0 R /MediaBox [0 0 842 595] /Resources << /Font << /F1 3 0 R /F2 4 0 R >> >> /Contents ' + cid + ' 0 R >>'; }
      objs[1]='<< /Type /Catalog /Pages 2 0 R >>'; objs[2]='<< /Type /Pages /Kids [' + pIds.map(i=>i+' 0 R').join(' ') + '] /Count ' + pIds.length + ' >>'; objs[3]='<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica >>'; objs[4]='<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica-Bold >>';
      let out = '%PDF-1.4\\n'; const offs = [0];
      for (let id=1; id<objs.length; id++) { offs[id] = out.length; out += id + ' 0 obj\\n' + objs[id] + '\\nendobj\\n'; }
      const xOff = out.length;
      out += 'xref\\n0 ' + objs.length + '\\n0000000000 65535 f \\n';
      for (let id=1; id<objs.length; id++) out += String(offs[id]).padStart(10,'0') + ' 00000 n \\n';
      out += 'trailer\\n<< /Size ' + objs.length + ' /Root 1 0 R >>\\nstartxref\\n' + xOff + '\\n%%EOF';
      const bytes = new Uint8Array(out.length); for (let i=0;i<out.length;i++) bytes[i]=out.charCodeAt(i)&0xff;
      const a = document.createElement('a'); a.href = URL.createObjectURL(new Blob([bytes], { type: 'application/pdf' })); a.download = safeName; document.body.appendChild(a); a.click(); document.body.removeChild(a);
    }

    function exportBtns(baseName, title, headers, rowsVar) {
      let h = '<button class="btn-dark" onclick="doCsv(\\'' + baseName + '\\')">CSV</button>';
      if (canView('export_excel')) h += ' <button class="btn-excel" onclick="doXls(\\'' + baseName + '\\',\\'' + esc(title) + '\\')">Excel</button>';
      if (canView('export_pdf')) h += ' <button class="btn-pdf" onclick="doPdf(\\'' + baseName + '\\',\\'' + esc(title) + '\\')">PDF</button>';
      window._exportRegistry = window._exportRegistry || {};
      window._exportRegistry[baseName] = { headers, rows: rowsVar };
      return h;
    }
    window.doCsv = (k) => { const d = window._exportRegistry[k]; if (d) exportCsv(k + '.csv', d.headers, d.rows); };
    window.doXls = (k, t) => { const d = window._exportRegistry[k]; if (d) exportExcel(k + '.xls', t, d.headers, d.rows); };
    window.doPdf = (k, t) => { const d = window._exportRegistry[k]; if (d) exportPdf(k + '.pdf', t, d.headers, d.rows); };

    function adminImportBtn(tableKey) {
      if (!CURRENT_USER || CURRENT_USER.role !== 'admin') return '';
      const uid = 'imp_' + cleanSeg(tableKey, 'tbl') + '_' + Math.random().toString(36).slice(2, 6);
      return ' <button type="button" class="btn-light" onclick="document.getElementById(\\'' + uid + '\\').click()">Import Excel/CSV/JSON</button><input id="' + uid + '" type="file" accept=".csv,.xls,.xlsx,.json" class="hidden" onchange="handleAdminTableImport(event,\\'' + esc(tableKey) + '\\')" />';
    }

    function parseCsvMatrixJs(text) {
      const clean = String(text || '').replace(/^\\uFEFF/, '');
      const rows = []; let row = []; let cell = ''; let inQ = false;
      for (let i = 0; i < clean.length; i++) {
        const ch = clean[i], nx = clean[i + 1];
        if (inQ) {
          if (ch === '"' && nx === '"') { cell += '"'; i++; }
          else if (ch === '"') { inQ = false; }
          else { cell += ch; }
        } else {
          if (ch === '"') inQ = true;
          else if (ch === ',') { row.push(cell); cell = ''; }
          else if (ch === '\\r' && nx === '\\n') { row.push(cell); rows.push(row); row = []; cell = ''; i++; }
          else if (ch === '\\n' || ch === '\\r') { row.push(cell); rows.push(row); row = []; cell = ''; }
          else { cell += ch; }
        }
      }
      if (cell.length > 0 || row.length > 0) { row.push(cell); rows.push(row); }
      return rows.filter(r => r.some(c => String(c || '').trim() !== ''));
    }

    function parseMatrixToObjectsJs(matrix) {
      if (!Array.isArray(matrix) || !matrix.length) return [];
      let hIdx = 0;
      if (matrix.length >= 2 && matrix[0].filter(c => String(c || '').trim() !== '').length === 1 && matrix[1].length > 1) {
        hIdx = 1;
      }
      const hdrs = matrix[hIdx].map((h, i) => String(h || ('col_' + i)).trim());
      const out = [];
      for (let r = hIdx + 1; r < matrix.length; r++) {
        const line = matrix[r];
        if (!line || !line.some(c => String(c ?? '').trim() !== '')) continue;
        const obj = {};
        for (let c = 0; c < hdrs.length; c++) obj[hdrs[c]] = line[c] !== undefined ? line[c] : '';
        out.push(obj);
      }
      return out;
    }

    function pickImpVal(rawObj, aliases) {
      const keys = Object.keys(rawObj || {});
      const norm = (s) => String(s || '').toLowerCase().replace(/[^a-z0-9]/g, '');
      const map = {};
      keys.forEach(k => { map[norm(k)] = rawObj[k]; });
      for (let i = 0; i < aliases.length; i++) {
        const hit = map[norm(aliases[i])];
        if (hit !== undefined && hit !== null && String(hit).trim() !== '') return String(hit).trim();
      }
      return '';
    }

    window.handleAdminTableImport = async (e, tableKey) => {
      if (!CURRENT_USER || CURRENT_USER.role !== 'admin') return;
      const f = e.target.files && e.target.files[0];
      if (!f) return;
      e.target.value = '';
      try {
        const lower = f.name.toLowerCase();
        let rawObjs = [];
        if (lower.endsWith('.json')) {
          const parsed = JSON.parse(await f.text());
          rawObjs = Array.isArray(parsed) ? parsed : (Array.isArray(parsed.rows) ? parsed.rows : []);
        } else if (lower.endsWith('.csv')) {
          rawObjs = parseMatrixToObjectsJs(parseCsvMatrixJs(await f.text()));
        } else {
          const txtHead = await f.slice(0, 400).text();
          if (txtHead.includes('<Workbook') && txtHead.includes('schemas-microsoft-com:office:spreadsheet')) {
            const doc = new DOMParser().parseFromString(await f.text(), 'application/xml');
            const xmlRows = Array.from(doc.getElementsByTagName('Row')).map(tr =>
              Array.from(tr.getElementsByTagName('Cell')).map(tc => (tc.textContent || '').trim())
            );
            rawObjs = parseMatrixToObjectsJs(xmlRows);
          } else if (window.XLSX) {
            const ab = await f.arrayBuffer();
            const wb = window.XLSX.read(ab, { type: 'array' });
            const ws = wb.Sheets[wb.SheetNames[0]];
            const mat = window.XLSX.utils.sheet_to_json(ws, { header: 1, defval: '' });
            rawObjs = parseMatrixToObjectsJs(mat);
          } else {
            rawObjs = parseMatrixToObjectsJs(parseCsvMatrixJs(await f.text()));
          }
        }
        if (!rawObjs.length) {
          SYNC_NOTICE = 'No valid data rows found inside ' + f.name + '.';
          render(); return;
        }
        const stamp = new Date().toISOString().replace('T', ' ').slice(0, 19);
        const nowTs = Date.now();
        let mapped = [];

        if (tableKey === 'companies') {
          mapped = rawObjs.map((r, i) => ({ id: pickImpVal(r, ['id']) || ('co-imp-' + nowTs + '-' + i), company: pickImpVal(r, ['company', 'co', 'code']), codeAzyra: pickImpVal(r, ['codeAzyra', 'code azyra', 'azyra']) })).filter(x => x.company);
          WB.companies.push(...mapped);
        } else if (tableKey === 'teams') {
          mapped = rawObjs.map((r, i) => ({ id: pickImpVal(r, ['id']) || ('tm-imp-' + nowTs + '-' + i), company: pickImpVal(r, ['company', 'co']), codeAzyra: pickImpVal(r, ['codeAzyra', 'code azyra', 'team']) })).filter(x => x.codeAzyra || x.company);
          WB.teams.push(...mapped);
        } else if (tableKey === 'suppliers') {
          mapped = rawObjs.map((r, i) => ({ id: pickImpVal(r, ['id']) || ('sup-imp-' + nowTs + '-' + i), company: pickImpVal(r, ['company', 'co']), supplierName: pickImpVal(r, ['supplierName', 'supplier name', 'supplier', 'name']), email: pickImpVal(r, ['email', 'mail']), codeAzyra: pickImpVal(r, ['codeAzyra', 'code azyra', 'code']) })).filter(x => x.supplierName);
          WB.suppliers.push(...mapped);
        } else if (tableKey === 'responsible') {
          mapped = rawObjs.map((r, i) => ({ id: pickImpVal(r, ['id']) || ('rsp-imp-' + nowTs + '-' + i), team: pickImpVal(r, ['team']), responsible: pickImpVal(r, ['responsible', 'responsable', 'name']), email: pickImpVal(r, ['email']) })).filter(x => x.responsible);
          WB.responsible.push(...mapped);
        } else if (tableKey === 'charge_types') {
          mapped = rawObjs.map((r, i) => ({ id: pickImpVal(r, ['id']) || ('ct-imp-' + nowTs + '-' + i), typeCharge: pickImpVal(r, ['typeCharge', 'type charge', 'charge']), typeDisperancy: pickImpVal(r, ['typeDisperancy', 'type disperancy', 'discrepancy']) })).filter(x => x.typeCharge);
          WB.chargeTypes.push(...mapped);
        } else if (tableKey === 'query_types') {
          mapped = rawObjs.map((r, i) => ({ id: pickImpVal(r, ['id']) || ('qt-imp-' + nowTs + '-' + i), concern: pickImpVal(r, ['concern']) || 'Ops', typeQuery: pickImpVal(r, ['typeQuery', 'type query', 'type']) })).filter(x => x.typeQuery);
          WB.queryTypes.push(...mapped);
        } else if (tableKey === 'statuses') {
          mapped = rawObjs.map((r, i) => {
            const ts = pickImpVal(r, ['typeStatut', 'statut', 'status']);
            const rc = pickImpVal(r, ['requireComment', 'require comment']);
            const mc = Number(pickImpVal(r, ['minCommentChars', 'min chars', 'min']));
            const raz = pickImpVal(r, ['requireRefAz', 'require ref az', 'refaz']);
            return { id: pickImpVal(r, ['id']) || ('st-imp-' + nowTs + '-' + i), typeStatut: ts, requireComment: rc ? rc.toLowerCase() !== 'false' && rc !== '0' && rc.toLowerCase() !== 'no' : true, minCommentChars: mc > 0 ? mc : 25, requireRefAz: raz ? (raz.toLowerCase() === 'true' || raz === '1' || raz.toLowerCase() === 'yes') : ts.toLowerCase() === 'drafted' };
          }).filter(x => x.typeStatut);
          WB.statuses.push(...mapped);
        } else if (tableKey === 'drafts') {
          mapped = rawObjs.map((r, i) => ({
            id: pickImpVal(r, ['id']) || ('drf-imp-' + nowTs + '-' + i),
            company: pickImpVal(r, ['company', 'co']) || 'BBL',
            supplier: pickImpVal(r, ['supplier']),
            invoiceCreditNo: pickImpVal(r, ['invoiceCreditNo', 'n invoice/credit', 'n invoice', 'invoice']),
            refAZ: pickImpVal(r, ['refAZ', 'ref az']) || ('AZ-IMP-' + nowTs + '-' + i),
            jobNumber: pickImpVal(r, ['jobNumber', 'job']),
            amount: Number(pickImpVal(r, ['amount', 'amt'])) || 0,
            statut: pickImpVal(r, ['statut', 'status']) || 'New',
            directLink: pickImpVal(r, ['directLink', 'pdf link', 'lien direct']),
            createdBy: pickImpVal(r, ['createdBy', 'owner']) || CURRENT_USER.displayName,
            createdAt: new Date().toISOString(),
            comment: pickImpVal(r, ['comment', 'audit note', 'note']),
            statusHistory: [{ id: 'sh-drf-imp-' + nowTs + '-' + i, fromStatus: 'Imported', toStatus: pickImpVal(r, ['statut', 'status']) || 'New', changedAt: stamp, changedBy: CURRENT_USER.displayName, note: 'Imported from ' + f.name }]
          })).filter(x => x.supplier || x.refAZ);
          WB.drafts.unshift(...mapped);
        } else if (tableKey === 'queries') {
          mapped = rawObjs.map((r, i) => {
            const idQ = pickImpVal(r, ['idQuery', 'id query', 'ticket']) || ('QR-IMP-' + nowTs + '-' + i);
            const stat = pickImpVal(r, ['statut', 'status']) || 'New';
            return {
              id: pickImpVal(r, ['id']) || ('ql-imp-' + nowTs + '-' + i),
              idQuery: idQ,
              dateHourQuery: pickImpVal(r, ['dateHourQuery', 'date']) || stamp,
              company: pickImpVal(r, ['company', 'co']) || 'BBL',
              supplier: pickImpVal(r, ['supplier']),
              team: pickImpVal(r, ['team']) || 'OPS',
              responsable: pickImpVal(r, ['responsable', 'resp']) || CURRENT_USER.displayName,
              concern: pickImpVal(r, ['concern']),
              numberInvoicesQuery: 1,
              browseLinkPdf: pickImpVal(r, ['browseLinkPdf', 'pdf']),
              nInvoice: pickImpVal(r, ['nInvoice', 'invoice', 'n inv']),
              dateInvoice: pickImpVal(r, ['dateInvoice', 'date inv']) || stamp.slice(0, 10),
              amount: Number(pickImpVal(r, ['amount'])) || 0,
              typeQuery: pickImpVal(r, ['typeQuery', 'type query']) || 'Invoice',
              jobNumber: pickImpVal(r, ['jobNumber', 'job']),
              typeCharge: pickImpVal(r, ['typeCharge', 'type charge']),
              differenceAmount: Number(pickImpVal(r, ['differenceAmount', 'diff'])) || 0,
              comment: pickImpVal(r, ['comment']),
              statut: stat,
              refAZ: pickImpVal(r, ['refAZ', 'ref az']),
              createdBy: CURRENT_USER.displayName,
              statusHistory: [{ id: 'sh-imp-' + nowTs + '-' + i, fromStatus: 'Imported', toStatus: stat, changedAt: stamp, changedBy: CURRENT_USER.displayName, note: 'Imported from ' + f.name }]
            };
          }).filter(x => x.supplier || x.nInvoice);
          WB.queries.unshift(...mapped);
        } else if (tableKey === 'requests') {
          mapped = rawObjs.map((r, i) => {
            const idR = pickImpVal(r, ['idRequest', 'id request', 'ticket']) || ('REQ-IMP-' + nowTs + '-' + i);
            const stat = pickImpVal(r, ['statut', 'status']) || 'New';
            return {
              id: pickImpVal(r, ['id']) || ('rql-imp-' + nowTs + '-' + i),
              idRequest: idR,
              dateHourRequest: pickImpVal(r, ['dateHourRequest', 'date']) || stamp,
              company: pickImpVal(r, ['company', 'co']) || 'BBL',
              supplier: pickImpVal(r, ['supplier']),
              team: pickImpVal(r, ['team']) || 'OPS',
              responsable: pickImpVal(r, ['responsable', 'resp']) || CURRENT_USER.displayName,
              concern: pickImpVal(r, ['concern']),
              numberDocuments: 1,
              numberInvoicesRequest: 1,
              browseLinkPdf: pickImpVal(r, ['browseLinkPdf', 'pdf']),
              nInvoice: pickImpVal(r, ['nInvoice', 'invoice', 'n inv']),
              dateInvoice: pickImpVal(r, ['dateInvoice', 'date inv']) || stamp.slice(0, 10),
              amount: Number(pickImpVal(r, ['amount'])) || 0,
              typeRequest: pickImpVal(r, ['typeRequest', 'type request', 'typeQuery', 'type']) || 'Invoice',
              jobNumber: pickImpVal(r, ['jobNumber', 'job']),
              typeCharge: pickImpVal(r, ['typeCharge', 'type charge']),
              differenceAmount: Number(pickImpVal(r, ['differenceAmount', 'diff'])) || 0,
              comment: pickImpVal(r, ['comment']),
              statut: stat,
              refAZ: pickImpVal(r, ['refAZ', 'ref az']),
              createdBy: CURRENT_USER.displayName,
              statusHistory: [{ id: 'sh-rq-imp-' + nowTs + '-' + i, fromStatus: 'Imported', toStatus: stat, changedAt: stamp, changedBy: CURRENT_USER.displayName, note: 'Imported from ' + f.name }]
            };
          }).filter(x => x.supplier || x.nInvoice);
          WB.requests.unshift(...mapped);
        } else if (tableKey === 'unposted') {
          mapped = rawObjs.map((r, i) => ({
            id: pickImpVal(r, ['id']) || ('unp-imp-' + nowTs + '-' + i),
            Ledger: pickImpVal(r, ['Ledger']),
            TransactionDescription: pickImpVal(r, ['TransactionDescription', 'Description']),
            TheirReference: pickImpVal(r, ['TheirReference', 'TheirRef']),
            Queried: pickImpVal(r, ['Queried']),
            Name: pickImpVal(r, ['Name']),
            AccountNumberSource: pickImpVal(r, ['AccountNumberSource', 'AccountSrc']),
            CreatedDate: pickImpVal(r, ['CreatedDate', 'Created']),
            Date: pickImpVal(r, ['Date']),
            CompanyCode: pickImpVal(r, ['CompanyCode', 'Co']),
            OurReference: pickImpVal(r, ['OurReference', 'OurRef'])
          }));
          WB.unposted.unshift(...mapped);
        } else if (tableKey === 'identification_ie' || tableKey === 'identification_uk' || tableKey === 'identification_efs') {
          mapped = rawObjs.map((r, i) => ({
            id: pickImpVal(r, ['id']) || ('id-imp-' + nowTs + '-' + i),
            OurReference: pickImpVal(r, ['OurReference', 'OurRef']),
            TheirReference: pickImpVal(r, ['TheirReference', 'TheirRef']),
            Date: pickImpVal(r, ['Date']),
            CreatedDate: pickImpVal(r, ['CreatedDate', 'Created']),
            CompanyCode: pickImpVal(r, ['CompanyCode', 'Co']),
            Name: pickImpVal(r, ['Name', 'Supplier']),
            QueryN: pickImpVal(r, ['QueryN', 'Query N']),
            Responsable: pickImpVal(r, ['Responsable', 'Resp']),
            JobNumber: pickImpVal(r, ['JobNumber', 'Job']),
            TypeQuery: pickImpVal(r, ['TypeQuery', 'Type Query']),
            Statut: pickImpVal(r, ['Statut', 'Status']),
            push1: pickImpVal(r, ['push1']),
            push2: pickImpVal(r, ['push2']),
            push3: pickImpVal(r, ['push3'])
          }));
          if (tableKey === 'identification_ie') WB.identificationIE.unshift(...mapped);
          else if (tableKey === 'identification_uk') WB.identificationUK.unshift(...mapped);
          else WB.identificationEFS.unshift(...mapped);
        } else if (tableKey === 'scenario_matrix') {
          mapped = rawObjs.map((r, i) => {
            const cells = {};
            SCENARIO_CELL_META_JS.forEach(c => {
              const v = pickImpVal(r, [c.key, c.shortHeader, c.label]).toLowerCase();
              cells[c.key] = (v.includes('hidden') ? 'hidden' : v.includes('opt') ? 'optional' : 'required');
            });
            return {
              id: pickImpVal(r, ['id']) || ('sm-imp-' + nowTs + '-' + i),
              concern: pickImpVal(r, ['concern']),
              typeQuery: pickImpVal(r, ['typeQuery', 'type query/request', 'type']) || 'Custom Scenario',
              appliesTo: pickImpVal(r, ['appliesTo', 'scope']) || 'Both',
              visibleTo: pickImpVal(r, ['visibleTo', 'visible to']) || 'All Users',
              cells
            };
          });
          WB.scenarioMatrix = (WB.scenarioMatrix || []).concat(mapped);
        } else if (tableKey === 'field_schemas') {
          mapped = rawObjs.map((r, i) => ({
            id: pickImpVal(r, ['id']) || ('fs-imp-' + nowTs + '-' + i),
            sheet: pickImpVal(r, ['sheet']) || 'NEW QUERY',
            fieldName: pickImpVal(r, ['fieldName', 'field name', 'item name']) || 'New Field',
            dataType: pickImpVal(r, ['dataType', 'type']) || 'Text',
            maxDigitsOrLimit: pickImpVal(r, ['maxDigitsOrLimit', 'digits/max', 'digits']),
            exigible: pickImpVal(r, ['exigible']).toLowerCase() !== 'no' && pickImpVal(r, ['exigible']).toLowerCase() !== 'false',
            visibleTo: pickImpVal(r, ['visibleTo', 'visible to']) || 'All Users'
          }));
          WB.fieldSchemas = (WB.fieldSchemas || []).concat(mapped);
        }

        WB = backfillWorkbook(WB);
        const cnt = await sbImportTableRows(tableKey, mapped);
        SYNC_NOTICE = 'Imported ' + cnt + ' row(s) from ' + f.name + ' into ' + tableKey + ' and synced to Supabase.';
        render();
      } catch (err) {
        SYNC_NOTICE = 'Import error: ' + ((err && err.message) || 'Invalid file format.');
        render();
      }
    };

    async function buildEditorialDossierPdfBytes(opts) {
      const toAscii = (s) => String(s ?? '').replace(/\\u2014|\\u2013/g, '-').replace(/\\u2192/g, '->').replace(/\\u2265/g, '>=').replace(/[^\\x20-\\x7e]/g, ' ');
      const pEsc = (s) => toAscii(s).replace(/\\\\/g, '\\\\\\\\').replace(/\\(/g, '\\\\(').replace(/\\)/g, '\\\\)');
      const pageW = 595, pageH = 842, marginX = 28, usableW = pageW - 56;
      const b = WB.brandConfig || INITIAL_WB.brandConfig;
      const coName = toAscii(b.companyName || opts.company || 'FinLedger Treasury Desk').toUpperCase().slice(0, 44);
      const grpName = toAscii(b.groupName || 'FinLedger Corporate Group').slice(0, 42);
      const pagesCmds = [];
      let cmds = [
        '0.973 0.965 0.941 rg', marginX + ' 760 ' + usableW + ' 54 re f',
        '0.059 0.090 0.165 rg', marginX + ' 812 ' + usableW + ' 1.5 re f', marginX + ' 760 ' + usableW + ' 1.5 re f',
        '0.059 0.090 0.165 rg', 'BT /F2 11 Tf ' + (marginX + 8) + ' 794 Td (' + pEsc(coName) + ') Tj ET',
        '0.35 0.39 0.44 rg', 'BT /F1 8 Tf ' + (marginX + 8) + ' 778 Td (' + pEsc(grpName + '  |  ' + opts.bannerTitle) + ') Tj ET',
        '0.118 0.251 0.686 rg', 'BT /F2 8 Tf ' + (pageW - 180) + ' 794 Td (' + pEsc('EDITION: ' + new Date().toISOString().slice(0,16).replace('T',' ') + ' UTC') + ') Tj ET',
        'BT /F2 8 Tf ' + (pageW - 180) + ' 778 Td (' + pEsc('COMPANY CODE: ' + opts.company) + ') Tj ET',
        '0.059 0.090 0.165 rg', 'BT /F2 20 Tf ' + marginX + ' 732 Td (' + pEsc(opts.headlineId) + ') Tj ET',
        '0.118 0.251 0.686 rg', 'BT /F2 10.5 Tf ' + marginX + ' 714 Td (' + pEsc('SUPPLIER: ' + opts.supplier + '   |   STATUS: ' + String(opts.status||'').toUpperCase()) + ') Tj ET',
        '0.059 0.090 0.165 rg', marginX + ' 706 ' + usableW + ' 2 re f'
      ];
      let y = 688;
      const nextPage = () => {
        pagesCmds.push(cmds.join('\\n'));
        cmds = ['0.059 0.090 0.165 rg', marginX + ' 796 ' + usableW + ' 22 re f', '1 1 1 rg', 'BT /F2 10 Tf ' + (marginX + 8) + ' 803 Td (' + pEsc(opts.headlineId + ' (cont.)') + ') Tj ET'];
        y = 776;
      };
      const wrapLine = (str, maxLen) => {
        const words = String(str || '').split(/\\s+/);
        const out = []; let cur = '';
        words.forEach(w => { if ((cur + ' ' + w).trim().length > maxLen) { if (cur) out.push(cur); cur = w.length > maxLen ? w.slice(0, maxLen) : w; } else { cur = (cur ? cur + ' ' : '') + w; } });
        if (cur) out.push(cur);
        return out.length ? out : [''];
      };
      (opts.sections || []).forEach(sec => {
        if (y < 76) nextPage();
        cmds.push('0.059 0.090 0.165 rg', marginX + ' ' + (y - 14) + ' ' + usableW + ' 16 re f', '1 1 1 rg', 'BT /F2 8.5 Tf ' + (marginX + 6) + ' ' + (y - 9) + ' Td (' + pEsc(sec.heading) + ') Tj ET');
        y -= 24;
        (sec.lines || []).forEach((ln, idx) => {
          const wrapped = wrapLine(String(ln), 96);
          wrapped.forEach((wln, wi) => {
            if (y < 40) nextPage();
            if (idx % 2 === 0 && wi === 0) { cmds.push('0.965 0.955 0.930 rg', marginX + ' ' + (y - 3) + ' ' + usableW + ' 13 re f'); }
            cmds.push('0.059 0.090 0.165 rg', 'BT /F1 8 Tf ' + (marginX + 6) + ' ' + y + ' Td (' + pEsc(wln) + ') Tj ET');
            y -= 13;
          });
        });
        y -= 10;
      });
      pagesCmds.push(cmds.join('\\n'));
      const objs = []; const pIds = []; let nextId = 5;
      pagesCmds.forEach(st => { const cid = nextId++, pid = nextId++; pIds.push(pid); objs[cid] = '<< /Length ' + st.length + ' >>\\nstream\\n' + st + '\\nendstream'; objs[pid] = '<< /Type /Page /Parent 2 0 R /MediaBox [0 0 ' + pageW + ' ' + pageH + '] /Resources << /Font << /F1 3 0 R /F2 4 0 R >> >> /Contents ' + cid + ' 0 R >>'; });
      objs[1] = '<< /Type /Catalog /Pages 2 0 R >>';
      objs[2] = '<< /Type /Pages /Kids [' + pIds.map(i => i + ' 0 R').join(' ') + '] /Count ' + pIds.length + ' >>';
      objs[3] = '<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica >>';
      objs[4] = '<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica-Bold >>';
      let out = '%PDF-1.4\\n'; const offs = [0];
      for (let id = 1; id < objs.length; id++) { offs[id] = out.length; out += id + ' 0 obj\\n' + objs[id] + '\\nendobj\\n'; }
      const xOff = out.length;
      out += 'xref\\n0 ' + objs.length + '\\n0000000000 65535 f \\n';
      for (let id = 1; id < objs.length; id++) out += String(offs[id]).padStart(10, '0') + ' 00000 n \\n';
      out += 'trailer\\n<< /Size ' + objs.length + ' /Root 1 0 R >>\\nstartxref\\n' + xOff + '\\n%%EOF';
      let bytes = new Uint8Array(out.length);
      for (let i = 0; i < out.length; i++) bytes[i] = out.charCodeAt(i) & 0xff;
      if (window.PDFLib && window.PDFLib.PDFDocument && Array.isArray(opts.attachments) && opts.attachments.length) {
        try {
          const mergedDoc = await window.PDFLib.PDFDocument.load(bytes);
          for (let aIdx = 0; aIdx < opts.attachments.length; aIdx++) {
            const att = opts.attachments[aIdx];
            if (!att.pdfId && !att.fallbackId) continue;
            // Insert a sequential divider/header sheet before each attached PDF so files appear clearly one below one
            try {
              const divPage = mergedDoc.addPage([pageW, 72]);
              divPage.drawText('ATTACHED DOCUMENT #' + (aIdx + 1) + ' OF ' + opts.attachments.length + '  |  REF: ' + toAscii(att.label || 'Document'), { x: 28, y: 44, size: 11 });
              if (att.fileName) divPage.drawText('FILE: ' + toAscii(att.fileName).slice(0, 90), { x: 28, y: 24, size: 8 });
            } catch (divErr) {}
            try {
              const rawBuf = await sbFetchPdfArrayBuffer(att.pdfId, att.fallbackId);
              if (rawBuf && rawBuf.byteLength > 0) {
                const srcDoc = await window.PDFLib.PDFDocument.load(rawBuf, { ignoreEncryption: true });
                const copiedPages = await mergedDoc.copyPages(srcDoc, srcDoc.getPageIndices());
                copiedPages.forEach(p => mergedDoc.addPage(p));
              }
            } catch (attErr) {}
          }
          bytes = await mergedDoc.save();
        } catch (mergeErr) {}
      }
      return bytes;
    }

    async function buildEditorialDossierPdf(opts) {
      const bytes = await buildEditorialDossierPdfBytes(opts);
      const a = document.createElement('a');
      a.href = URL.createObjectURL(new Blob([bytes], { type: 'application/pdf' }));
      a.download = opts.fileName;
      document.body.appendChild(a); a.click(); document.body.removeChild(a);
    }

    function buildQueryDossierPdfOpts(idQuery) {
      const lines = (WB.queries || []).filter(q => q.idQuery === idQuery);
      if (!lines.length) return null;
      const head = lines[0];
      const totAmt = lines.reduce((s, r) => s + (Number(r.amount) || 0), 0);
      const totDiff = lines.reduce((s, r) => s + (Number(r.differenceAmount) || 0), 0);
      const hist = getQueryHistoryMerged(lines);
      const lc = analyzeLifecycleJs(head.dateHourQuery, hist, head.statut);
      return {
        fileName: 'Dossier_' + cleanSeg(idQuery, 'QUERY') + '.pdf',
        bannerTitle: 'QUERY IDENTIFICATION DOSSIER (UNIFIED REGISTER + PDFS)',
        headlineId: 'QUERY ID: ' + idQuery,
        company: head.company,
        supplier: head.supplier,
        status: head.statut,
        attachments: lines.map(r => ({ pdfId: r.pdfId || '', fallbackId: r.id, label: r.nInvoice, fileName: r.pdfFileName || fmtQueryPdfName(r) })),
        sections: [
          {
            heading: '1. IDENTIFICATION DOSSIER, FINANCIALS & LIFECYCLE ANALYSIS',
            lines: [
              'Company: ' + head.company + '  |  Team: ' + head.team + '  |  Responsable: ' + head.responsable + (head.concern ? '  |  Concern: ' + head.concern : '') + (head.refAZ ? '  |  RefAZ: ' + head.refAZ : ''),
              'Date Entered: ' + head.dateHourQuery + '  |  Total Duration: ' + lc.totalDays + 'd  |  1st Action Latency: ' + lc.firstActDays,
              'Invoice Lines: ' + lines.length + '  |  Total Billed: ' + totAmt.toFixed(2) + '  |  Open Variance: ' + totDiff.toFixed(2),
              'Audit Comment: ' + (lines.map(r => r.comment).filter(Boolean).join(' ; ') || 'No comment recorded')
            ].concat(lines.map((r, i) => 'Line #' + (i + 1) + ': Inv ' + r.nInvoice + ' (' + r.dateInvoice + ') · Job ' + r.jobNumber + ' · ' + r.typeQuery + ' · Amt ' + Number(r.amount).toFixed(2) + ' · Diff ' + Number(r.differenceAmount).toFixed(2)))
          },
          {
            heading: '2. CHRONOLOGICAL STATUS AUDIT TRAIL & STAGE DURATION (' + lc.rows.length + ')',
            lines: lc.rows.length ? lc.rows.map(h => String(h.changedAt).replace('T', ' ').slice(0, 19) + '  |  ' + h.fromStatus + ' -> ' + h.toStatus + '  |  By: ' + h.changedBy + '  |  Stage: ' + h.stageLabel + ' / Cumul: ' + h.cumLabel + (h.note ? '  |  ' + h.note : '')) : ['No status transitions logged.']
          },
          {
            heading: '3. MERGED COMMERCIAL INVOICE PDFS (' + lines.length + ')',
            lines: lines.map((r, i) => '#' + (i + 1) + ' Archived File: ' + (r.pdfFileName || fmtQueryPdfName(r)) + '  |  Path: ' + r.browseLinkPdf)
          }
        ]
      };
    }

    function buildRequestDossierPdfOpts(idRequest) {
      const lines = (WB.requests || []).filter(r => r.idRequest === idRequest);
      if (!lines.length) return null;
      const head = lines[0];
      const totAmt = lines.reduce((s, r) => s + (Number(r.amount) || 0), 0);
      const totDiff = lines.reduce((s, r) => s + (Number(r.differenceAmount) || 0), 0);
      const hist = getRequestHistoryMerged(lines);
      const lc = analyzeLifecycleJs(head.dateHourRequest, hist, head.statut);
      return {
        fileName: 'Request_Dossier_' + cleanSeg(idRequest, 'REQUEST') + '.pdf',
        bannerTitle: 'REQUEST IDENTIFICATION DOSSIER (UNIFIED REGISTER + PDFS)',
        headlineId: 'REQUEST ID: ' + idRequest,
        company: head.company,
        supplier: head.supplier,
        status: head.statut,
        attachments: lines.map(r => ({ pdfId: r.pdfId || '', fallbackId: r.id, label: r.nInvoice, fileName: r.pdfFileName || fmtRequestPdfName(r) })),
        sections: [
          {
            heading: '1. REQUEST IDENTIFICATION, FINANCIALS & LIFECYCLE ANALYSIS',
            lines: [
              'Company: ' + head.company + '  |  Team: ' + head.team + '  |  Responsable: ' + head.responsable + (head.concern ? '  |  Concern: ' + head.concern : '') + (head.refAZ ? '  |  RefAZ: ' + head.refAZ : ''),
              'Date Entered: ' + head.dateHourRequest + '  |  Total Duration: ' + lc.totalDays + 'd  |  1st Action Latency: ' + lc.firstActDays,
              'Request Lines: ' + lines.length + '  |  Total Billed: ' + totAmt.toFixed(2) + '  |  Open Variance: ' + totDiff.toFixed(2),
              'Audit Comment: ' + (lines.map(r => r.comment).filter(Boolean).join(' ; ') || 'No comment recorded')
            ].concat(lines.map((r, i) => 'Line #' + (i + 1) + ': Inv ' + r.nInvoice + ' (' + r.dateInvoice + ') · Job ' + r.jobNumber + ' · ' + r.typeRequest + ' · Amt ' + Number(r.amount).toFixed(2) + ' · Diff ' + Number(r.differenceAmount).toFixed(2)))
          },
          {
            heading: '2. CHRONOLOGICAL STATUS AUDIT TRAIL & STAGE DURATION (' + lc.rows.length + ')',
            lines: lc.rows.length ? lc.rows.map(h => String(h.changedAt).replace('T', ' ').slice(0, 19) + '  |  ' + h.fromStatus + ' -> ' + h.toStatus + '  |  By: ' + h.changedBy + '  |  Stage: ' + h.stageLabel + ' / Cumul: ' + h.cumLabel + (h.note ? '  |  ' + h.note : '')) : ['No status transitions logged.']
          },
          {
            heading: '3. MERGED ATTACHED SOURCE DOCUMENTS (' + lines.length + ')',
            lines: lines.map((r, i) => '#' + (i + 1) + ' Archived File: ' + (r.pdfFileName || fmtRequestPdfName(r)) + '  |  Path: ' + r.browseLinkPdf)
          }
        ]
      };
    }

    function buildDraftDossierPdfOpts(d) {
      if (!d) return null;
      const hist = Array.isArray(d.statusHistory) && d.statusHistory.length ? d.statusHistory : [
        { changedAt: d.createdAt, fromStatus: 'Created', toStatus: d.statut || 'New', changedBy: d.createdBy || 'System', note: 'Draft registered' }
      ];
      const lc = analyzeLifecycleJs(d.createdAt, hist, d.statut || 'New');
      return {
        fileName: 'Draft_Dossier_' + cleanSeg(d.refAZ, 'DRAFT') + '.pdf',
        bannerTitle: 'DRAFT IDENTIFICATION DOSSIER',
        headlineId: 'REFAZ KEY: ' + d.refAZ,
        company: d.company,
        supplier: d.supplier,
        status: d.statut || 'New',
        attachments: [{ pdfId: d.pdfId || '', fallbackId: d.id, label: d.refAZ }],
        sections: [
          {
            heading: '1. DRAFT REGISTRATION & PRE-POSTING LIFECYCLE',
            lines: [
              'Company: ' + d.company + '  |  Supplier: ' + d.supplier + '  |  Statut: ' + (d.statut || 'New'),
              'Invoice/Credit No: ' + d.invoiceCreditNo + '  |  Job N: ' + (d.jobNumber || '-') + '  |  Amount: ' + (d.amount !== undefined && d.amount !== '' ? Number(d.amount).toFixed(2) : '-'),
              'Date Entered: ' + String(d.createdAt||'').slice(0,19) + '  |  Owner: ' + d.createdBy + '  |  Total Duration: ' + lc.totalDays + 'd',
              'Audit Note: ' + (d.comment || 'No audit note recorded')
            ]
          },
          {
            heading: '2. CHRONOLOGICAL STATUS AUDIT TRAIL & STAGE DURATION (' + lc.rows.length + ')',
            lines: lc.rows.map(h => String(h.changedAt).replace('T', ' ').slice(0, 19) + '  |  ' + h.fromStatus + ' -> ' + h.toStatus + '  |  By: ' + h.changedBy + '  |  Stage: ' + h.stageLabel + ' / Cumul: ' + h.cumLabel + (h.note ? '  |  ' + h.note : ''))
          },
          {
            heading: '3. ATTACHED DRAFT PDF DOCUMENT',
            lines: ['Archived File: ' + (d.pdfFileName || fmtDraftPdfName(d)) + '  |  Link: ' + d.directLink]
          }
        ]
      };
    }

    window.exportQueryDossierPdf = async (idQuery) => {
      const opts = buildQueryDossierPdfOpts(idQuery);
      if (opts) await buildEditorialDossierPdf(opts);
    };

    window.exportRequestDossierPdf = async (idRequest) => {
      const opts = buildRequestDossierPdfOpts(idRequest);
      if (opts) await buildEditorialDossierPdf(opts);
    };

    window.exportDraftDossierPdf = async (draftId) => {
      const d = (WB.drafts || []).find(x => x.id === draftId);
      const opts = buildDraftDossierPdfOpts(d);
      if (opts) await buildEditorialDossierPdf(opts);
    };

    window.linkLocalFolder = async function() {
      if (!CURRENT_USER || CURRENT_USER.role !== 'admin') return;
      if (!('showDirectoryPicker' in window)) return;
      const dated = getDatedHtmlName();
      try {
        LOCAL_DIR_HANDLE = await window.showDirectoryPicker({ mode: 'readwrite' });
        await persistHandle('localFolder', LOCAL_DIR_HANDLE);
        try {
          ACTIVE_HTML_HANDLE = await LOCAL_DIR_HANDLE.getFileHandle(dated, { create: true });
          await persistHandle('activeHtml', ACTIVE_HTML_HANDLE);
          const wr = await ACTIVE_HTML_HANDLE.createWritable(); await wr.write(rebuildSelfHtml()); await wr.close();
        } catch (e) {}
        await saveWorkbook();
        SYNC_NOTICE = 'Linked: ' + LOCAL_DIR_HANDLE.name + ' (' + dated + ')';
        render();
      } catch (e) {}
    };
    window.bindActiveHtml = async function() {
      if (!CURRENT_USER || CURRENT_USER.role !== 'admin' || !('showOpenFilePicker' in window)) return;
      try {
        const [fh] = await window.showOpenFilePicker({ multiple: false, types: [{ description: 'HTML File', accept: { 'text/html': ['.html', '.htm'] } }] });
        ACTIVE_HTML_HANDLE = fh;
        await persistHandle('activeHtml', fh);
        if (await ensureWritePerm(fh, true)) {
          const wr = await fh.createWritable(); await wr.write(rebuildSelfHtml()); await wr.close();
          SYNC_NOTICE = 'Active HTML bound & saved: ' + fh.name;
        }
        render();
      } catch (e) {}
    };
    window.saveDirectHtml = async function() {
      if (!CURRENT_USER || CURRENT_USER.role !== 'admin') return;
      saveUiState();
      const html = rebuildSelfHtml();
      const datedName = getDatedHtmlName();
      const inIframe = window.self !== window.top;
      try {
        if (!ACTIVE_HTML_HANDLE && LOCAL_DIR_HANDLE && (await ensureWritePerm(LOCAL_DIR_HANDLE, true))) {
          ACTIVE_HTML_HANDLE = await LOCAL_DIR_HANDLE.getFileHandle(datedName, { create: true });
          await persistHandle('activeHtml', ACTIVE_HTML_HANDLE);
        }
        if (ACTIVE_HTML_HANDLE && (await ensureWritePerm(ACTIVE_HTML_HANDLE, true))) {
          if (typeof ACTIVE_HTML_HANDLE.move === 'function' && ACTIVE_HTML_HANDLE.name !== datedName) {
            try { await ACTIVE_HTML_HANDLE.move(datedName); } catch (e) {}
          }
          const wr = await ACTIVE_HTML_HANDLE.createWritable();
          await wr.write(html); await wr.close();
          SYNC_NOTICE = 'Saved directly in place: ' + ACTIVE_HTML_HANDLE.name;
          render(); return;
        }
        if (!inIframe && ('showSaveFilePicker' in window)) {
          const fh = await window.showSaveFilePicker({ suggestedName: datedName, types: [{ description: 'FinLedger Application HTML', accept: { 'text/html': ['.html'] } }] });
          ACTIVE_HTML_HANDLE = fh;
          await persistHandle('activeHtml', fh);
          if (await ensureWritePerm(fh, true)) {
            const wr = await fh.createWritable(); await wr.write(html); await wr.close();
            SYNC_NOTICE = 'Saved directly in place: ' + fh.name;
            render(); return;
          }
        }
      } catch (e) {
        if (e && e.name === 'AbortError') return;
      }
      const a = document.createElement('a');
      a.href = URL.createObjectURL(new Blob([html], { type: 'text/html;charset=utf-8' }));
      a.download = datedName;
      document.body.appendChild(a); a.click(); document.body.removeChild(a);
      SYNC_NOTICE = 'Saved ' + datedName;
      render();
    };

    function runExtractUnpostedALL3(customRows) {
      const src = customRows && customRows.length ? customRows : (WB.sqlStagingSource || []);
      const dictIE = new Set(WB.identificationIE.map(r => String(r.OurReference||'').trim().toLowerCase()).filter(Boolean));
      const dictUK = new Set(WB.identificationUK.map(r => String(r.OurReference||'').trim().toLowerCase()).filter(Boolean));
      const dictEFS = new Set(WB.identificationEFS.map(r => String(r.OurReference||'').trim().toLowerCase()).filter(Boolean));
      WB.unposted = [];
      const newIE = [], newUK = [], newEFS = [];
      let addedIE=0, addedUK=0, addedEFS=0, skippedExisting=0, skippedCompany=0, skippedLedger=0, skippedDescription=0, skippedName=0, skippedEmptyReference=0;
      src.forEach((row, idx) => {
        const r = { id: row.id || ('unp-'+Date.now()+'-'+idx), Ledger: String(row.Ledger||''), TransactionDescription: String(row.TransactionDescription||''), TheirReference: String(row.TheirReference||''), Queried: String(row.Queried||''), Name: String(row.Name||''), AccountNumberSource: String(row.AccountNumberSource||''), CreatedDate: String(row.CreatedDate||''), Date: String(row.Date||''), CompanyCode: String(row.CompanyCode||''), OurReference: String(row.OurReference||'') };
        WB.unposted.push(r);
        if (!r.Ledger.toLowerCase().includes('purchase')) { skippedLedger++; return; }
        const desc = r.TransactionDescription.toLowerCase();
        if (!desc.includes('invoice') && !desc.includes('credit note')) { skippedDescription++; return; }
        if (!r.Name.trim()) { skippedName++; return; }
        const ref = r.OurReference.trim();
        if (!ref) { skippedEmptyReference++; return; }
        const refKey = ref.toLowerCase(), cc = r.CompanyCode.trim().toUpperCase();
        const mk = () => ({ id:'id-'+Date.now()+'-'+Math.random().toString(36).slice(2,7), OurReference:r.OurReference, TheirReference:r.TheirReference, Date:r.Date, CreatedDate:r.CreatedDate, CompanyCode:r.CompanyCode, Name:r.Name, QueryN:'', Responsable:'', JobNumber:'', TypeQuery:'', Statut:'', push1:'', push2:'', push3:'' });
        if (cc==='BBL') { if (dictIE.has(refKey)) skippedExisting++; else { dictIE.add(refKey); const rowObj=mk(); WB.identificationIE.push(rowObj); newIE.push(rowObj); addedIE++; } }
        else if (cc==='BBL/1') { if (dictUK.has(refKey)) skippedExisting++; else { dictUK.add(refKey); const rowObj=mk(); WB.identificationUK.push(rowObj); newUK.push(rowObj); addedUK++; } }
        else if (cc==='EFS') { if (dictEFS.has(refKey)) skippedExisting++; else { dictEFS.add(refKey); const rowObj=mk(); WB.identificationEFS.push(rowObj); newEFS.push(rowObj); addedEFS++; } }
        else skippedCompany++;
      });
      WB.detailSQL.lastExtractAt = new Date().toISOString();
      WB.detailSQL.lastExtractSummary = { totalExtracted: WB.unposted.length, addedIE, addedUK, addedEFS, skippedExisting, skippedCompany, skippedLedger, skippedDescription, skippedName, skippedEmptyReference, extractedAt: WB.detailSQL.lastExtractAt };
      void sbSyncSqlExtraction(newIE, newUK, newEFS);
      return WB.detailSQL.lastExtractSummary;
    }

    function openProximityMenu() { MENU_OPEN = true; const sb = document.getElementById('sbNav'); if (sb) sb.classList.add('open'); }
    function closeProximityMenu() { if (MENU_PINNED) return; MENU_OPEN = false; const sb = document.getElementById('sbNav'); if (sb) sb.classList.remove('open'); }
    window.toggleMenuPin = () => { MENU_PINNED = !MENU_PINNED; MENU_OPEN = MENU_PINNED; render(); };

    function render() {
      const root = document.getElementById('appRoot');
      if (!CURRENT_USER) { renderAuth(root); return; }
      const isAdmin = CURRENT_USER.role === 'admin';
      const permitted = ALL_SCREENS.filter(s => canAccess(s.key));
      if (!canAccess(ACTIVE_SCREEN) && permitted.length) ACTIVE_SCREEN = permitted[0].key;
      const activeDef = ALL_SCREENS.find(s => s.key === ACTIVE_SCREEN) || ALL_SCREENS[0];
      const groups = ['Overview', 'Enterprise Finance', 'EDI & ERP', 'Operations', 'SQL & Dispatch', 'Queries', 'Requests', 'Governance & Vault', 'Master Data', 'System'];
      let navHtml = '';
      groups.forEach(g => {
        const items = permitted.filter(s => s.group === g);
        if (!items.length) return;
        navHtml += '<div class="sb-group">' + esc(g) + '</div>';
        items.forEach(it => { navHtml += '<button class="sb-item ' + (ACTIVE_SCREEN === it.key ? 'active' : '') + '" onclick="navTo(\\'' + it.key + '\\')">' + esc(it.label) + '</button>'; });
      });

      const th = getActiveTheme();
      const sz = getActiveSize();
      const saveFileSvg = '<svg width="13" height="13" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2.2" stroke-linecap="round" stroke-linejoin="round" style="vertical-align:-2px;margin-right:4px;"><path d="M19 21H5a2 2 0 0 1-2-2V5a2 2 0 0 1 2-2h11l5 5v11a2 2 0 0 1-2 2z"/><polyline points="17 21 17 13 7 13 7 21"/><polyline points="7 3 7 8 15 8"/></svg>';
      const themeDropList = THEMES_30.filter(p => !THEME_SEARCH.trim() || (p.name + ' ' + p.category + ' ' + p.defaultLayout + ' ' + p.defaultSize).toLowerCase().includes(THEME_SEARCH.toLowerCase()));

      root.innerHTML = \`
        <div class="shell">
          <div class="edge-rail" onmouseenter="openProximityMenu()" title="Move cursor here to reveal menu"><div class="edge-pill"></div></div>
          <aside id="sbNav" class="sidebar \${(MENU_PINNED || MENU_OPEN) ? 'open' : ''}" onmouseenter="openProximityMenu()" onmouseleave="closeProximityMenu()">
            <div class="sb-brand">
              <div style="padding-bottom:6px;border-bottom:1px solid #1e293b;">\${renderGroupLogoBadge(true, true)}</div>
              <div style="display:flex;align-items:center;justify-content:space-between;gap:8px;">
                <div><strong>FinLedger Suite</strong><span>\${esc(CURRENT_USER.displayName)} · \${esc(CURRENT_USER.role.toUpperCase())}</span></div>
                <button class="btn-dark" style="padding:3px 7px;" onclick="toggleMenuPin()">\${MENU_PINNED ? 'Unpin' : 'Pin'}</button>
              </div>
            </div>
            <nav class="sb-nav">\${navHtml}</nav>
            <div class="sb-foot">
              \${isAdmin ? '<button class="btn-dark" onclick="linkLocalFolder()">' + (LOCAL_DIR_HANDLE ? 'Folder: ' + esc(LOCAL_DIR_HANDLE.name) : 'Link Folder (Admin)') + '</button>' : ''}
              \${isAdmin ? '<button class="btn-dark" onclick="bindActiveHtml()">' + (ACTIVE_HTML_HANDLE ? 'File: ' + esc(ACTIVE_HTML_HANDLE.name) : 'Bind Active HTML') + '</button>' : ''}
              \${isAdmin ? '<button class="btn-primary" onclick="saveDirectHtml()">' + saveFileSvg + 'Save</button>' : ''}
              <button class="btn-dark" onclick="logout()">Sign Out</button>
            </div>
          </aside>
          <div class="main-col \${MENU_PINNED ? 'pinned' : ''}">
            <header class="topbar">
              <div style="display:flex;align-items:center;gap:8px;min-width:0;">
                <div style="display:flex;align-items:center;gap:6px;padding:2px 7px;background:#f8fafc;border:1px solid #e2e8f0;border-radius:7px;flex-shrink:0;">
                  \${renderGroupLogoBadge(true, false)}
                  <div style="width:1px;height:18px;background:#cbd5e1;"></div>
                  \${renderLogoBadge('sm')}
                </div>
                <button class="btn-light" onmouseenter="openProximityMenu()" onclick="toggleMenuPin()">Menu</button>
                <div style="min-width:0;">
                  <div class="crumb">\${esc(activeDef.group)} / <span class="mono">\${esc(activeDef.sheet)}</span> \${activeDef.table ? '· <strong class="mono">' + esc(activeDef.table) + '</strong>' : ''}</div>
                  <h2>\${esc(activeDef.label)}</h2>
                </div>
              </div>
              <div id="hdrSearchWrap" class="hdr-search-wrap">
                <input id="hdrSearchIn" class="hdr-search-in" value="\${esc(HDR_SEARCH)}" placeholder="Search RefAZ, Query ID, Supplier, Invoice... (Ctrl+K)" autocomplete="off" />
                <div id="hdrSearchDrop" class="hdr-search-drop hidden"></div>
              </div>
              <div style="display:flex;align-items:center;gap:5px;flex-wrap:wrap;">
                <div id="hdrThemeWrap" class="theme-pop-wrap">
                  <button id="hdrThemeBtn" type="button" class="btn-light" onclick="toggleThemeMenu()">Design (\${th.num}/30) · \${esc(sz.short)} &#9662;</button>
                  \${THEME_MENU_OPEN ? \`
                    <div id="hdrThemePop" class="d-surface theme-pop" style="background:#fff;border:1px solid #cbd5e1;border-radius:8px;color:#0f172a;">
                      <div style="padding:8px 10px;border-bottom:1px solid #e2e8f0;background:#f8fafc;display:flex;flex-direction:column;gap:7px;">
                        <div style="display:flex;align-items:center;justify-content:space-between;">
                          <strong style="font-size:11px;">Size (XS–XL):</strong>
                          <div style="display:flex;gap:4px;">
                            \${SIZE_SCALES.map(s => '<button type="button" style="padding:3px 7px;font-size:10px;font-weight:700;border-radius:4px;border:1px solid #cbd5e1;background:' + (SIZE_SCALE===s.key?'#1e40af':'#fff') + ';color:' + (SIZE_SCALE===s.key?'#fff':'#0f172a') + ';" onclick="setDashSize(\\'' + s.key + '\\')">' + s.short + '</button>').join('')}
                          </div>
                        </div>
                        <div style="display:flex;align-items:center;justify-content:space-between;flex-wrap:wrap;gap:4px;">
                          <strong style="font-size:11px;">Layout:</strong>
                          <div style="display:flex;gap:4px;flex-wrap:wrap;">
                            \${LAYOUT_STYLES.map(l => '<button type="button" style="padding:2px 6px;font-size:10px;font-weight:600;border-radius:4px;border:1px solid #cbd5e1;background:' + (LAYOUT_STYLE===l.key?'#1e40af':'#fff') + ';color:' + (LAYOUT_STYLE===l.key?'#fff':'#0f172a') + ';" onclick="setDashLayout(\\'' + l.key + '\\')">' + esc(l.label) + '</button>').join('')}
                          </div>
                        </div>
                        <input id="hdrThemeSearchIn" placeholder="Filter 30 designs (onglet, sombre, newspaper)..." value="\${esc(THEME_SEARCH)}" />
                      </div>
                      <div id="hdrThemeListBox" class="theme-list">
                        \${themeDropList.map(p => '<button type="button" class="theme-opt" style="background:' + (p.id===THEME_ID?'#eff6ff':'#fff') + ';color:#0f172a;border-bottom:1px solid #f1f5f9;" onclick="setDashTheme(\\'' + p.id + '\\')"><div><strong style="display:block;">' + esc(p.name) + '</strong><span style="font-size:10px;color:#64748b;">' + esc(p.category) + ' · ' + esc(p.defaultLayout) + ' · ' + esc(p.defaultSize.toUpperCase()) + '</span></div><span style="width:10px;height:10px;border-radius:99px;background:' + p.accentBg + ';display:inline-block;"></span></button>').join('')}
                      </div>
                    </div>
                  \` : ''}
                </div>
                <select id="hdrViewSel" aria-label="Switch View" onchange="navTo(this.value)" style="max-width:175px;padding:4px 6px;font-size:11px;font-weight:700;border-radius:6px;border:1px solid #cbd5e1;background:#f8fafc;color:#0f172a;" title="Switch view (resets all filters)">
                  \${ALL_SCREENS.filter(s => canAccess(s.key)).map(s => '<option value="' + esc(s.key) + '" ' + (ACTIVE_SCREEN === s.key ? 'selected' : '') + '>' + esc(s.label) + '</option>').join('')}
                </select>
                \${ACTIVE_SCREEN !== 'dashboard' ? '<button class="btn-light" onclick="returnToDashboard()">&larr; Return to Dashboard</button>' : ''}
                \${canView('help_showcase') ? '<button class="btn-light" onclick="openHelpModal()">? Help</button>' : ''}
                \${isAdmin ? '<button class="btn-dark" onclick="saveDirectHtml()">' + saveFileSvg + 'Save</button>' : ''}
              </div>
            </header>
            \${SYNC_NOTICE ? '<div id="syncBanner" class="sync-banner"><span>' + esc(SYNC_NOTICE) + '</span><button type="button" class="btn-light" style="padding:2px 8px;font-size:11px;" onclick="SYNC_NOTICE=\\'\\';render()">Dismiss</button></div>' : ''}
            <main class="content" id="viewContent"></main>
          </div>
        </div>
      \`;
      window.openProximityMenu = openProximityMenu;
      window.closeProximityMenu = closeProximityMenu;
      if (THEME_MENU_OPEN) window.positionThemePop();
      const hi = document.getElementById('hdrSearchIn');
      if (hi) {
        hi.oninput = (e) => {
          HDR_SEARCH = e.target.value;
          HDR_SEARCH_OPEN = true;
          renderHdrSearchDrop();
          renderActiveView(document.getElementById('viewContent'));
        };
        hi.onfocus = () => { if (HDR_SEARCH.trim()) { HDR_SEARCH_OPEN = true; renderHdrSearchDrop(); } };
        hi.onkeydown = (e) => {
          if (e.key === 'Enter' && HDR_SEARCH.trim()) {
            const hits = getHeaderSearchMatches(HDR_SEARCH);
            if (hits.length) {
              e.preventDefault();
              window._hdrHits = hits;
              window.openHdrSearchHit(0);
            }
          }
        };
      }
      const hts = document.getElementById('hdrThemeSearchIn');
      if (hts) {
        hts.oninput = (e) => {
          THEME_SEARCH = e.target.value;
          const box = document.getElementById('hdrThemeListBox');
          if (box) {
            const list = THEMES_30.filter(p => !THEME_SEARCH.trim() || (p.name + ' ' + p.category + ' ' + p.defaultLayout + ' ' + p.defaultSize).toLowerCase().includes(THEME_SEARCH.toLowerCase()));
            box.innerHTML = list.map(p => '<button type="button" class="theme-opt" style="background:' + (p.id===THEME_ID?'#eff6ff':'#fff') + ';color:#0f172a;border-bottom:1px solid #f1f5f9;" onclick="setDashTheme(\\'' + p.id + '\\')"><div><strong style="display:block;">' + esc(p.name) + '</strong><span style="font-size:10px;color:#64748b;">' + esc(p.category) + ' · ' + esc(p.defaultLayout) + ' · ' + esc(p.defaultSize.toUpperCase()) + '</span></div><span style="width:10px;height:10px;border-radius:99px;background:' + p.accentBg + ';display:inline-block;"></span></button>').join('');
          }
        };
      }
      renderHdrSearchDrop();
      renderActiveView(document.getElementById('viewContent'));
    }

    window.positionThemePop = function() {
      const btn = document.getElementById('hdrThemeBtn');
      const pop = document.getElementById('hdrThemePop');
      if (!btn || !pop) return;
      const r = btn.getBoundingClientRect();
      const popW = Math.min(325, window.innerWidth - 16);
      const left = Math.max(8, Math.min(window.innerWidth - popW - 8, r.left));
      const top = Math.min(window.innerHeight - 160, r.bottom + 6);
      pop.style.left = left + 'px';
      pop.style.right = 'auto';
      pop.style.top = Math.max(8, top) + 'px';
      pop.style.width = popW + 'px';
    };

    function getHeaderSearchMatches(term) {
      const q = String(term || '').trim().toLowerCase();
      if (!q) return [];
      const out = [];
      (WB.queries || []).forEach(r => {
        const hay = (r.idQuery + ' ' + r.nInvoice + ' ' + r.supplier + ' ' + r.company + ' ' + r.jobNumber + ' ' + (r.comment || '') + ' ' + r.statut + ' ' + (r.pdfFileName || '') + ' ' + (r.browseLinkPdf || '') + ' ' + (r.refAZ || '')).toLowerCase();
        if (hay.includes(q)) out.push({ kind:'Query', screen:'query_followup', recId:r.id, showAllLines:true, statut:r.statut, title:r.idQuery + ' · Inv ' + (r.nInvoice || '—'), sub:r.company + ' · ' + r.supplier + ' · ' + (r.dateInvoice || String(r.dateHourQuery||'').slice(0,10)) + ' · Amt ' + Number(r.amount||0).toFixed(2) + (r.pdfFileName ? ' · ' + r.pdfFileName : ''), pdf:r.browseLinkPdf, pdfId:r.pdfId||'' });
      });
      (WB.requests || []).forEach(r => {
        const hay = (r.idRequest + ' ' + r.nInvoice + ' ' + r.supplier + ' ' + r.company + ' ' + r.jobNumber + ' ' + (r.comment || '') + ' ' + r.statut + ' ' + (r.pdfFileName || '') + ' ' + (r.browseLinkPdf || '') + ' ' + (r.refAZ || '')).toLowerCase();
        if (hay.includes(q)) out.push({ kind:'Request', screen:'request_followup', recId:r.id, showAllLines:true, statut:r.statut, title:r.idRequest + ' · Inv ' + (r.nInvoice || '—'), sub:r.company + ' · ' + r.supplier + ' · ' + (r.dateInvoice || String(r.dateHourRequest||'').slice(0,10)) + ' · Amt ' + Number(r.amount||0).toFixed(2) + (r.pdfFileName ? ' · ' + r.pdfFileName : ''), pdf:r.browseLinkPdf, pdfId:r.pdfId||'' });
      });
      (WB.drafts || []).forEach(d => {
        const hay = (d.refAZ + ' ' + d.invoiceCreditNo + ' ' + d.supplier + ' ' + d.company + ' ' + (d.jobNumber || '') + ' ' + (d.comment || '') + ' ' + (d.statut || '') + ' ' + (d.pdfFileName || '') + ' ' + (d.directLink || '') + ' ' + (d.createdBy || '')).toLowerCase();
        if (hay.includes(q)) out.push({ kind:'Draft', screen:'draft', recId:d.id, showAllLines:true, statut:(d.statut || 'New'), title:d.refAZ + ' · Inv ' + (d.invoiceCreditNo || '—'), sub:d.company + ' · ' + d.supplier + ' · ' + String(d.createdAt||'').slice(0,10) + ' · Amt ' + Number(d.amount||0).toFixed(2) + (d.pdfFileName ? ' · ' + d.pdfFileName : ''), pdf:d.directLink, pdfId:d.pdfId||'' });
      });
      [['IE','identification_ie',WB.identificationIE],['UK','identification_uk',WB.identificationUK],['EFS','identification_efs',WB.identificationEFS]].forEach(([lbl, scr, list]) => {
        (list || []).forEach(x => {
          const hay = (x.OurReference + ' ' + x.TheirReference + ' ' + x.Name + ' ' + x.CompanyCode + ' ' + x.QueryN).toLowerCase();
          if (hay.includes(q)) out.push({ kind:'ID ' + lbl, screen:scr, recId:x.id, statut:(x.Statut || 'Pending'), title:x.OurReference + ' · ' + x.TheirReference, sub:x.CompanyCode + ' · ' + x.Name, pdf:'', pdfId:'' });
        });
      });
      return out.slice(0, 16);
    }

    function renderHdrSearchDrop() {
      const drop = document.getElementById('hdrSearchDrop');
      if (!drop) return;
      if (!HDR_SEARCH_OPEN || !HDR_SEARCH.trim()) { drop.classList.add('hidden'); drop.innerHTML = ''; return; }
      const hits = getHeaderSearchMatches(HDR_SEARCH);
      if (!hits.length) {
        drop.innerHTML = '<div style="padding:10px 12px;font-size:11px;color:#64748b;">No matching records found for "' + esc(HDR_SEARCH) + '".</div>';
        drop.classList.remove('hidden');
        return;
      }
      window._hdrHits = hits;
      drop.innerHTML = hits.map((h, i) => {
        const done = isResolvedStatJs(h.statut || '');
        const statChip = h.statut ? '<span style="font-size:9px;font-weight:700;padding:1px 5px;border-radius:4px;background:' + (done ? '#d1fae5' : '#fef3c7') + ';color:' + (done ? '#065f46' : '#92400e') + ';border:1px solid ' + (done ? '#6ee7b7' : '#fcd34d') + ';">' + esc(h.statut) + '</span>' : '';
        return '<div class="hdr-search-item" onclick="openHdrSearchHit(' + i + ')">' +
          '<div style="min-width:0;flex:1;cursor:pointer;">' +
            '<div style="display:flex;align-items:center;gap:5px;flex-wrap:wrap;"><span class="mono" style="font-size:10px;font-weight:700;padding:1px 5px;border-radius:4px;background:' + (h.kind==='Draft'?'#1e293b':h.kind==='Request'?'#0f766e':'#1e40af') + ';color:#fff;">' + esc(h.kind) + '</span><strong class="mono">' + esc(h.title) + '</strong>' + statChip + '</div>' +
            '<div style="font-size:10px;color:#64748b;overflow:hidden;text-overflow:ellipsis;white-space:nowrap;">' + esc(h.sub) + '</div>' +
          '</div>' +
          (h.pdf ? '<button type="button" class="link-btn" onclick="event.stopPropagation();HDR_SEARCH_OPEN=false;renderHdrSearchDrop();openPdfModal(\\'' + esc(h.title) + '\\',\\'' + esc(h.pdf) + '\\',\\'' + esc(h.pdfId) + '\\',\\'' + esc(h.recId) + '\\')">PDF</button>' : '') +
        '</div>';
      }).join('');
      drop.classList.remove('hidden');
    }

    function filterDossierLines(relList) {
      const out = relList.filter(x => !isResolvedStatJs(x.statut));
      const res = relList.filter(x => isResolvedStatJs(x.statut));
      if (DOSSIER_PDF_FILTER === 'outstanding') return out.length ? out : relList;
      if (DOSSIER_PDF_FILTER === 'resolved') return res;
      return relList;
    }

    window.refreshTotalViewModalBody = function() {
      if (!TOTAL_VIEW_TARGET) return;
      const body = document.getElementById('tvModalBody');
      if (!body) return;
      const t = TOTAL_VIEW_TARGET;
      if (t.kind === 'Query') {
        const q = (WB.queries || []).find(x => x.id === t.recId);
        if (!q) { window.closeTotalViewModal(); return; }
        body.innerHTML = renderPaperDossierHtml({ kind:'query', queryObj:q, containerId:'tvSplitPdf', canEdit:canAccess('query_followup'), inModal:true });
        const rel = filterDossierLines((WB.queries || []).filter(x => x.idQuery === q.idQuery));
        if (!rel.length) {
          const sp = document.getElementById('tvSplitPdf');
          if (sp) sp.innerHTML = '<div style="padding:28px;text-align:center;color:#64748b;font-size:12px;">No PDFs match the selected status filter.</div>';
        } else if (STACK_ALL_PDFS && rel.length > 1) {
          renderStackedPdfsInto('tvSplitPdf', rel.map((ln, idx) => ({ label: 'Invoice ' + (ln.nInvoice || '#' + (idx + 1)) + ' [' + (ln.statut || 'Open') + ']', title: ln.idQuery, path: ln.browseLinkPdf, pdfId: ln.pdfId, fallbackId: ln.id, fileName: ln.pdfFileName })));
        } else {
          const ln = rel.find(x => x.id === ACTIVE_DOSSIER_PDF_LINE_ID) || rel[0];
          renderInlinePdfInto('tvSplitPdf', ln.idQuery, ln.browseLinkPdf, ln.pdfId, ln.id);
        }
      } else if (t.kind === 'Request') {
        const rq = (WB.requests || []).find(x => x.id === t.recId);
        if (!rq) { window.closeTotalViewModal(); return; }
        body.innerHTML = renderPaperDossierHtml({ kind:'request', requestObj:rq, containerId:'tvSplitPdf', canEdit:canAccess('request_followup'), inModal:true });
        const rel = filterDossierLines((WB.requests || []).filter(x => x.idRequest === rq.idRequest));
        if (!rel.length) {
          const sp = document.getElementById('tvSplitPdf');
          if (sp) sp.innerHTML = '<div style="padding:28px;text-align:center;color:#64748b;font-size:12px;">No PDFs match the selected status filter.</div>';
        } else if (STACK_ALL_PDFS && rel.length > 1) {
          renderStackedPdfsInto('tvSplitPdf', rel.map((ln, idx) => ({ label: 'Invoice ' + (ln.nInvoice || '#' + (idx + 1)) + ' [' + (ln.statut || 'Open') + ']', title: ln.idRequest, path: ln.browseLinkPdf, pdfId: ln.pdfId, fallbackId: ln.id, fileName: ln.pdfFileName })));
        } else {
          const ln = rel.find(x => x.id === ACTIVE_DOSSIER_PDF_LINE_ID) || rel[0];
          renderInlinePdfInto('tvSplitPdf', ln.idRequest, ln.browseLinkPdf, ln.pdfId, ln.id);
        }
      } else if (t.kind === 'Draft') {
        const d = (WB.drafts || []).find(x => x.id === t.recId);
        if (!d) { window.closeTotalViewModal(); return; }
        body.innerHTML = renderPaperDossierHtml({ kind:'draft', draftObj:d, containerId:'tvSplitPdf', canEdit:canAccess('draft'), inModal:true });
        renderInlinePdfInto('tvSplitPdf', d.refAZ, d.directLink, d.pdfId, d.id);
      }
    };

    window.openTotalViewModal = function(hit) {
      TOTAL_VIEW_TARGET = hit;
      ACTIVE_DOSSIER_PDF_LINE_ID = hit.recId || '';
      DOSSIER_EDIT_OPEN = false;
      DOSSIER_CONFIRM_DEL = false;
      // Default to Outstanding Only when ticket has both outstanding and resolved PDFs,
      // unless caller specifically searched/clicked a resolved line.
      if (hit.showAllLines) {
        DOSSIER_PDF_FILTER = 'all';
      } else if (hit.kind === 'Query') {
        const q = (WB.queries || []).find(x => x.id === hit.recId);
        const rel = q ? (WB.queries || []).filter(x => x.idQuery === q.idQuery) : [];
        const hasOut = rel.some(x => !isResolvedStatJs(x.statut));
        const hasRes = rel.some(x => isResolvedStatJs(x.statut));
        DOSSIER_PDF_FILTER = (hasOut && hasRes) ? 'outstanding' : 'all';
      } else if (hit.kind === 'Request') {
        const rq = (WB.requests || []).find(x => x.id === hit.recId);
        const rel = rq ? (WB.requests || []).filter(x => x.idRequest === rq.idRequest) : [];
        const hasOut = rel.some(x => !isResolvedStatJs(x.statut));
        const hasRes = rel.some(x => isResolvedStatJs(x.statut));
        DOSSIER_PDF_FILTER = (hasOut && hasRes) ? 'outstanding' : 'all';
      } else {
        DOSSIER_PDF_FILTER = 'all';
      }
      const modal = document.getElementById('totalViewModal');
      const titleEl = document.getElementById('tvModalTitle');
      const subEl = document.getElementById('tvModalSub');
      const openBtn = document.getElementById('tvOpenRegBtn');
      if (titleEl) titleEl.textContent = hit.kind.toUpperCase() + ' TOTAL IDENTIFICATION DOSSIER · ' + hit.title;
      if (subEl) subEl.textContent = hit.sub;
      if (openBtn) {
        if (canAccess(hit.screen)) {
          openBtn.classList.remove('hidden');
          openBtn.onclick = () => {
            const target = TOTAL_VIEW_TARGET;
            window.closeTotalViewModal();
            if (!target) return;
            if (target.screen === 'query_followup') SELECTED_QUERY = WB.queries.find(x => x.id === target.recId) || null;
            if (target.screen === 'request_followup') SELECTED_REQUEST = WB.requests.find(x => x.id === target.recId) || null;
            if (target.screen === 'draft') SELECTED_DRAFT = WB.drafts.find(x => x.id === target.recId) || null;
            ACTIVE_SCREEN = target.screen;
            render();
          };
        } else {
          openBtn.classList.add('hidden');
        }
      }
      window.refreshTotalViewModalBody();
      if (modal) modal.classList.remove('hidden');
    };

    window.closeTotalViewModal = function() {
      TOTAL_VIEW_TARGET = null;
      DOSSIER_EDIT_OPEN = false;
      DOSSIER_CONFIRM_DEL = false;
      const modal = document.getElementById('totalViewModal');
      if (modal) modal.classList.add('hidden');
    };

    window.openHdrSearchHit = function(idx) {
      const h = (window._hdrHits || [])[idx];
      if (!h) return;
      HDR_SEARCH = '';
      HDR_SEARCH_OPEN = false;
      const hi = document.getElementById('hdrSearchIn'); if (hi) hi.value = '';
      renderHdrSearchDrop();
      if (h.kind === 'Query' || h.kind === 'Draft' || h.kind === 'Request') {
        window.openTotalViewModal(h);
        return;
      }
      ACTIVE_SCREEN = canAccess(h.screen) ? h.screen : ACTIVE_SCREEN;
      render();
    };

    function resetAllGlobalFiltersAndModals() {
      HDR_SEARCH = '';
      HDR_SEARCH_OPEN = false;
      THEME_MENU_OPEN = false;
      DOSSIER_EDIT_OPEN = false;
      DOSSIER_CONFIRM_DEL = false;
      DOSSIER_SEL_IDS = [];
      DOSSIER_ERR_MSG = '';
      DASH_TAB = 'queue';
      SELECTED_VIEW_ITEM = '';
      SELECTED_TICKET = null;
      TICKET_FILTERS = { datePreset: 'ALL', exactDate: '', company: '', minAmount: 'ALL', supplier: '', status: '', q: '', typeQuery: '', sla: 'ALL', draftImportant: 'ALL' };
      BASKET_SEL = [];
      BASKET_WIZARD = null;
      BASKET_PREVIEW_ID = '';
      if (TOTAL_VIEW_TARGET) window.closeTotalViewModal();
      const pm = document.getElementById('pdfModal'); if (pm) pm.classList.add('hidden');
      SUPP_AZ = { dash:'', draft:'', nq:'', nr:'', bsk:'' };
    }

    window.navTo = function(key) { resetAllGlobalFiltersAndModals(); ACTIVE_SCREEN = key; if (!MENU_PINNED) MENU_OPEN = false; scheduleAutoSaveHtml(); render(); };
    window.returnToDashboard = function() { resetAllGlobalFiltersAndModals(); ACTIVE_SCREEN = 'dashboard'; MENU_OPEN = false; scheduleAutoSaveHtml(); render(); };
    window.cancelToMenu = window.returnToDashboard;
    window.logout = function() { resetAllGlobalFiltersAndModals(); void sbLogout(); };

    function renderAuth(root) {
      const b = WB.brandConfig || INITIAL_WB.brandConfig;
      const cfgOk = isSupabaseConfigured();
      root.innerHTML = \`
        <div class="auth-wrap">
          <div class="auth-card">
            <div class="auth-head">
              \${renderGroupLogoBadge(true, true)}
              <h1>\${esc(b.companyName || 'FinLedger Query & Invoice Suite')}</h1>
              <p>Authorized Access &middot; Supabase Authentication (Max 9 Users)</p>
            </div>
            <form id="authForm" class="auth-body">
              <div id="authErr" class="alert alert-err \${cfgOk ? 'hidden' : ''}">\${cfgOk ? '' : 'Supabase client public anon key (SUPABASE_ANON_KEY) is not set yet in this index.html file.'}</div>
              <div class="field"><label>Username</label><input id="lu" autocomplete="username" required autofocus /></div>
              <div class="field"><label>Password</label><input id="lp" type="password" autocomplete="current-password" required /></div>
              <button type="submit" id="lBtn" class="btn-primary">Sign In</button>
              <div style="font-size:10px;color:#64748b;text-align:center;">Public sign-up is disabled. Up to 9 authorized accounts permitted via Supabase Auth.</div>
            </form>
          </div>
        </div>
      \`;
      document.getElementById('authForm').onsubmit = async (e) => {
        e.preventDefault();
        const errEl = document.getElementById('authErr'); errEl.classList.add('hidden');
        const btn = document.getElementById('lBtn');
        const uRaw = document.getElementById('lu').value.trim();
        const p = document.getElementById('lp').value;
        if (btn) { btn.disabled = true; btn.textContent = 'Signing In...'; }
        try {
          await sbAuthenticateByUsername(uRaw, p);
          render();
        } catch (err) {
          if (btn) { btn.disabled = false; btn.textContent = 'Sign In'; }
          errEl.textContent = (err && err.message) ? err.message : 'Invalid username or password.';
          errEl.classList.remove('hidden');
        }
      };
    }

${supabaseBridgeJs}
${enterpriseAndReportJs}
${mdbCodecJs}

    function renderActiveView(el) {
      if (ACTIVE_SCREEN === 'dashboard') return renderDashboard(el);
      if (ACTIVE_SCREEN === 'executive_analytics') return renderExecutiveAnalytics(el);
      if (ACTIVE_SCREEN === 'finance_hub') return renderFinanceHub(el);
      if (ACTIVE_SCREEN === 'reports_500') return renderReports500(el);
      if (ACTIVE_SCREEN === 'edi_monitoring') return renderEdiMonitoring(el);
      if (ACTIVE_SCREEN === 'erp_integration') return renderErpIntegration(el);
      if (ACTIVE_SCREEN === 'workflow_diagrams') return renderWorkflowDiagrams(el);
      if (ACTIVE_SCREEN === 'approvals_center') return renderApprovalsCenter(el);
      if (ACTIVE_SCREEN === 'priorities_alerts') return renderPrioritiesAlerts(el);
      if (ACTIVE_SCREEN === 'decision_center') return renderDecisionCenter(el);
      if (ACTIVE_SCREEN === 'documents_vault') return renderDocumentsVault(el);
      if (ACTIVE_SCREEN === 'audit_trail') return renderAuditTrail(el);
      if (ACTIVE_SCREEN === 'draft') return renderDraft(el);
      if (ACTIVE_SCREEN === 'new_query') return renderNewQuery(el);
      if (ACTIVE_SCREEN === 'query_followup') return renderQueryFollowUp(el);
      if (ACTIVE_SCREEN === 'query_search') return renderQuerySearch(el);
      if (ACTIVE_SCREEN === 'master_log') return renderMasterCaseLog(el);
      if (ACTIVE_SCREEN === 'new_request') return renderNewRequest(el);
      if (ACTIVE_SCREEN === 'request_followup') return renderRequestFollowUp(el);
      if (ACTIVE_SCREEN === 'unposted') return renderUnposted(el);
      if (ACTIVE_SCREEN === 'identification_ie') return renderIdentification(el, 'ie');
      if (ACTIVE_SCREEN === 'identification_uk') return renderIdentification(el, 'uk');
      if (ACTIVE_SCREEN === 'identification_efs') return renderIdentification(el, 'efs');
      if (ACTIVE_SCREEN === 'sql_config') return renderSqlConfig(el);
      if (ACTIVE_SCREEN === 'admin') return renderAdmin(el);
      return renderMasterTable(el, ACTIVE_SCREEN);
    }

    function getBucket(t, dim) {
      if (dim === 'company') return t.comp;
      if (dim === 'date') return t.date.slice(0, 10);
      if (dim === 'status') return t.stat;
      if (dim === 'typeQuery') return t.typeQ;
      if (dim === 'warning') return t.slaLevel === 'critical' ? 'Urgent Priority' : t.slaLevel === 'warning' ? 'Watchlist' : t.slaLevel === 'closed' ? 'Closed' : 'On Track';
      if (t.kind === 'Draft') return t.imp ? 'Important Draft' : 'Standard Draft';
      if (t.kind === 'Request') return t.imp ? 'Important Request' : 'Standard Request';
      return t.imp ? 'Important Query' : 'Standard Query';
    }

    function getQueryHistoryMerged(lines) {
      const seen = new Set(); const out = [];
      (lines || []).forEach(r => {
        const list = (Array.isArray(r.statusHistory) && r.statusHistory.length) ? r.statusHistory : [
          { id: 'sh-' + r.id, fromStatus: 'Created', toStatus: r.statut || 'New', changedAt: r.dateHourQuery, changedBy: r.createdBy || r.responsable || 'System', note: 'Registered (' + r.nInvoice + ')' }
        ];
        list.forEach(h => {
          const k = h.changedAt + '|' + h.fromStatus + '|' + h.toStatus + '|' + h.changedBy;
          if (!seen.has(k)) { seen.add(k); out.push(h); }
        });
      });
      return out.sort((a, b) => String(a.changedAt).localeCompare(String(b.changedAt)));
    }

    function getRequestHistoryMerged(lines) {
      const seen = new Set(); const out = [];
      (lines || []).forEach(r => {
        const list = (Array.isArray(r.statusHistory) && r.statusHistory.length) ? r.statusHistory : [
          { id: 'sh-req-' + r.id, fromStatus: 'Created', toStatus: r.statut || 'New', changedAt: r.dateHourRequest, changedBy: r.createdBy || r.responsable || 'System', note: 'Registered (' + r.nInvoice + ')' }
        ];
        list.forEach(h => {
          const k = h.changedAt + '|' + h.fromStatus + '|' + h.toStatus + '|' + h.changedBy;
          if (!seen.has(k)) { seen.add(k); out.push(h); }
        });
      });
      return out.sort((a, b) => String(a.changedAt).localeCompare(String(b.changedAt)));
    }

    window.updateCharCounter = (val, badgeId) => {
      const b = document.getElementById(badgeId);
      if (!b) return;
      const cc = countChars(val);
      b.textContent = cc + ' / ' + MIN_COMMENT_CHARS + ' chars';
      b.style.color = cc >= MIN_COMMENT_CHARS ? '#15803d' : '#b91c1c';
    };

    function renderEditorialMasthead(headlineId, company, supplier, statusLabel, kindBadge) {
      const b = WB.brandConfig || INITIAL_WB.brandConfig;
      const coName = b.companyName || company || 'FinLedger Treasury Desk';
      const grpName = b.groupName || 'FinLedger Corporate Group';
      const stamp = new Date().toISOString().slice(0, 16).replace('T', ' ') + ' UTC';
      return '<div style="background:#f8f5ef;border-bottom:2px solid #0f172a;padding:12px 16px;">' +
        '<div style="display:flex;justify-content:space-between;align-items:center;gap:10px;flex-wrap:wrap;padding-bottom:8px;border-bottom:1px solid #cbd5e1;">' +
          '<div style="display:flex;align-items:center;gap:10px;">' +
            renderGroupLogoBadge(true, false) +
            '<div><div style="font-size:10px;font-weight:800;letter-spacing:0.08em;text-transform:uppercase;color:#334155;">' + esc(coName) + ' · ' + esc(kindBadge) + '</div><div style="font-size:10px;color:#64748b;">' + esc(grpName) + ' · Edition ' + esc(stamp) + '</div></div>' +
          '</div>' +
          '<div class="mono" style="font-size:10px;font-weight:700;padding:3px 8px;background:#0f172a;color:#fff;border-radius:4px;">COMPANY: ' + esc(company) + ' · ' + esc(statusLabel) + '</div>' +
        '</div>' +
        '<div style="padding-top:8px;display:flex;justify-content:space-between;align-items:baseline;flex-wrap:wrap;gap:8px;">' +
          '<div class="mono" style="font-size:20px;font-weight:900;letter-spacing:-0.02em;color:#0f172a;">' + esc(headlineId) + '</div>' +
          '<div style="font-size:13px;font-weight:700;color:#1e3a8a;">SUPPLIER: ' + esc(supplier) + '</div>' +
        '</div>' +
      '</div>';
    }

    function renderLifecycleBanner(lc, dateEntered, responsable) {
      return '<div style="display:grid;grid-template-columns:repeat(auto-fit,minmax(135px,1fr));gap:8px;background:#fff;border:1px solid #cbd5e1;border-radius:6px;padding:8px 10px;margin-bottom:8px;font-size:11px;">' +
        '<div><div style="font-size:9px;color:#64748b;font-weight:700;text-transform:uppercase;">Date Entered</div><strong class="mono">' + esc(String(dateEntered || '').replace('T',' ').slice(0,19)) + '</strong></div>' +
        '<div><div style="font-size:9px;color:#64748b;font-weight:700;text-transform:uppercase;">Responsable</div><strong>' + esc(responsable || 'Unassigned') + '</strong></div>' +
        '<div><div style="font-size:9px;color:#64748b;font-weight:700;text-transform:uppercase;">Total Lifecycle</div><strong class="mono" style="color:' + (lc.closed ? '#15803d' : '#1e40af') + ';">' + lc.totalDays + 'd</strong></div>' +
        '<div><div style="font-size:9px;color:#64748b;font-weight:700;text-transform:uppercase;">1st Push / Action</div><strong class="mono">' + esc(lc.firstActDays) + '</strong></div>' +
        '<div><div style="font-size:9px;color:#64748b;font-weight:700;text-transform:uppercase;">Audit Transitions</div><strong class="mono">' + lc.stageCount + ' stage(s)</strong></div>' +
      '</div>';
    }

    function renderPaperDossierHtml(opts) {
      if (!canView('pdf_split')) return '';
      const navBtns = (!opts.inModal && typeof opts.total === 'number' && opts.total > 1)
        ? '<button type="button" class="btn-dark" onclick="swipeActiveDossier(-1)" title="Keyboard Left Arrow">&larr; Prev</button>' +
          '<button type="button" class="btn-dark" onclick="swipeActiveDossier(1)" title="Keyboard Right Arrow">Next &rarr;</button>'
        : '';
      const countBadge = (!opts.inModal && typeof opts.index === 'number' && typeof opts.total === 'number' && opts.total > 0)
        ? '<span class="mono" style="font-size:10px;padding:2px 6px;background:#1e293b;border:1px solid #334155;border-radius:4px;">' + (opts.index + 1) + ' / ' + opts.total + '</span>'
        : '';

      const isAdmUser = Boolean(CURRENT_USER && CURRENT_USER.role === 'admin');
      const errBanner = DOSSIER_ERR_MSG ? '<div class="alert alert-err">' + esc(DOSSIER_ERR_MSG) + '</div>' : '';

      const renderDossierPdfFilterBar = (relList) => {
        if (relList.length <= 1) return '';
        const outN = relList.filter(x => !isResolvedStatJs(x.statut)).length;
        const resN = relList.filter(x => isResolvedStatJs(x.statut)).length;
        return '<div style="display:flex;gap:4px;align-items:center;background:#0f172a;padding:2px;border-radius:5px;border:1px solid #334155;">' +
          '<button type="button" onclick="window.setDossierPdfFilter(\\'outstanding\\')" style="border:none;cursor:pointer;padding:2px 7px;border-radius:4px;font-size:10px;font-weight:700;background:' + (DOSSIER_PDF_FILTER==='outstanding'?'#d97706':'transparent') + ';color:#fff;">Outstanding (' + outN + ')</button>' +
          '<button type="button" onclick="window.setDossierPdfFilter(\\'all\\')" style="border:none;cursor:pointer;padding:2px 7px;border-radius:4px;font-size:10px;font-weight:700;background:' + (DOSSIER_PDF_FILTER==='all'?'#1d4ed8':'transparent') + ';color:#fff;">All (' + relList.length + ')</button>' +
          '<button type="button" onclick="window.setDossierPdfFilter(\\'resolved\\')" style="border:none;cursor:pointer;padding:2px 7px;border-radius:4px;font-size:10px;font-weight:700;background:' + (DOSSIER_PDF_FILTER==='resolved'?'#059669':'transparent') + ';color:#fff;">Resolved (' + resN + ')</button>' +
        '</div>';
      };

      const renderDossierConfirmDelBanner = (kindLbl, recId, refLabel, invLabel) => {
        if (!DOSSIER_CONFIRM_DEL || !isAdmUser) return '';
        return '<div style="background:#fef2f2;border-bottom:2px solid #fca5a5;padding:10px 14px;display:flex;align-items:center;justify-content:space-between;gap:10px;flex-wrap:wrap;font-size:11px;">' +
          '<span style="color:#7f1d1d;font-weight:700;">Delete ' + esc(kindLbl) + ' <strong>' + esc(refLabel) + '</strong> (Inv: ' + esc(invLabel || '—') + ')? Attached PDF/file will reappear in the <strong>Document Basket</strong>.</span>' +
          '<div style="display:flex;gap:6px;">' +
            '<button type="button" class="btn-danger" onclick="window.confirmDossierDelete(\\'' + esc(kindLbl) + '\\',\\'' + esc(recId) + '\\')">Confirm Delete &rarr; Restore PDF</button>' +
            '<button type="button" class="btn-light" onclick="DOSSIER_CONFIRM_DEL=false;window.refreshDossierHost()">Cancel</button>' +
          '</div>' +
        '</div>';
      };

      const renderDossierEditForm = (kindLbl, obj) => {
        if (!DOSSIER_EDIT_OPEN || !obj) return '';
        const isD = kindLbl === 'Draft';
        const invVal = isD ? (obj.invoiceCreditNo || '') : (obj.nInvoice || '');
        const catVal = kindLbl === 'Query' ? (obj.typeQuery || '') : kindLbl === 'Request' ? (obj.typeRequest || '') : 'Draft Pre-Posting';
        return '<form onsubmit="window.saveDossierEdit(event,\\'' + esc(kindLbl) + '\\',\\'' + esc(obj.id) + '\\')" style="background:#fffbeb;border-bottom:2px solid #fcd34d;padding:10px 14px;font-size:11px;display:flex;flex-direction:column;gap:8px;">' +
          '<div style="font-weight:800;color:#78350f;text-transform:uppercase;font-size:10px;">Edit ' + esc(kindLbl) + ' Line</div>' +
          '<div style="display:grid;grid-template-columns:repeat(auto-fit,minmax(140px,1fr));gap:6px;">' +
            '<label style="display:flex;flex-direction:column;gap:2px;"><span style="font-size:10px;font-weight:700;">Company</span><input id="edComp" value="' + esc(obj.company || '') + '" /></label>' +
            '<label style="display:flex;flex-direction:column;gap:2px;"><span style="font-size:10px;font-weight:700;">Supplier</span><input id="edSupp" value="' + esc(obj.supplier || '') + '" /></label>' +
            '<label style="display:flex;flex-direction:column;gap:2px;"><span style="font-size:10px;font-weight:700;">Invoice N°</span><input id="edInv" class="mono" value="' + esc(invVal) + '" /></label>' +
            '<label style="display:flex;flex-direction:column;gap:2px;"><span style="font-size:10px;font-weight:700;">Amount</span><input id="edAmt" type="number" step="0.01" class="mono" value="' + esc(obj.amount !== undefined && obj.amount !== null ? obj.amount : 0) + '" /></label>' +
            '<label style="display:flex;flex-direction:column;gap:2px;"><span style="font-size:10px;font-weight:700;">Status</span><select id="edStat">' + (WB.statuses || []).map(s => '<option ' + ((obj.statut || 'New') === s.typeStatut ? 'selected' : '') + '>' + esc(s.typeStatut) + '</option>').join('') + '</select></label>' +
            (!isD ? '<label style="display:flex;flex-direction:column;gap:2px;"><span style="font-size:10px;font-weight:700;">Date Inv</span><input id="edDate" type="date" value="' + esc(String(obj.dateInvoice || '').slice(0,10)) + '" /></label>' : '') +
            (!isD ? '<label style="display:flex;flex-direction:column;gap:2px;"><span style="font-size:10px;font-weight:700;">Variance</span><input id="edDiff" type="number" step="0.01" value="' + esc(obj.differenceAmount || 0) + '" /></label>' : '') +
            (!isD ? '<label style="display:flex;flex-direction:column;gap:2px;"><span style="font-size:10px;font-weight:700;">Responsable</span><input id="edResp" value="' + esc(obj.responsable || '') + '" /></label>' : '') +
            (!isD ? '<label style="display:flex;flex-direction:column;gap:2px;"><span style="font-size:10px;font-weight:700;">Team</span><input id="edTeam" value="' + esc(obj.team || '') + '" /></label>' : '') +
            (!isD ? '<label style="display:flex;flex-direction:column;gap:2px;"><span style="font-size:10px;font-weight:700;">Category</span><input id="edCat" value="' + esc(catVal) + '" /></label>' : '') +
            '<label style="display:flex;flex-direction:column;gap:2px;"><span style="font-size:10px;font-weight:700;">Job N°</span><input id="edJob" class="mono" value="' + esc(obj.jobNumber || '') + '" /></label>' +
            '<label style="display:flex;flex-direction:column;gap:2px;"><span style="font-size:10px;font-weight:700;">Ref AZ</span><input id="edRefAz" class="mono" value="' + esc(obj.refAZ || '') + '" /></label>' +
            '<label style="display:flex;flex-direction:column;gap:2px;grid-column:span 2;"><span style="font-size:10px;font-weight:700;">Comment</span><input id="edCmt" value="' + esc(obj.comment || '') + '" /></label>' +
          '</div>' +
          '<div style="display:flex;justify-content:flex-end;gap:6px;">' +
            '<button type="button" class="btn-light" onclick="DOSSIER_EDIT_OPEN=false;window.refreshDossierHost()">Cancel</button>' +
            '<button type="submit" class="btn-primary">Save Changes</button>' +
          '</div>' +
        '</form>';
      };

      if (opts.kind === 'query' && opts.queryObj) {
        const q = opts.queryObj;
        const related = (WB.queries || []).filter(x => x.idQuery === q.idQuery);
        const relList = related.length ? related : [q];
        const visList = filterDossierLines(relList);
        const active = relList.find(x => x.id === ACTIVE_DOSSIER_PDF_LINE_ID) || visList[0] || q;
        const stdName = active.pdfFileName || fmtQueryPdfName(active);
        const hist = getQueryHistoryMerged(relList);
        const lc = analyzeLifecycleJs(active.dateHourQuery, hist, active.statut);
        const ag = getQuerySla(active.dateHourQuery, active.statut);
        const cc = countChars(active.comment || '');
        const ruleCur = getStatusRule(active.statut);

        return '<section id="bottomPaperDossier" class="paper-dossier d-surface">' +
          '<div class="split-top">' +
            '<div style="display:flex;align-items:center;gap:8px;min-width:0;">' +
              '<strong>QUERY IDENTIFICATION DOSSIER · ' + esc(q.idQuery) + '</strong>' + countBadge +
            '</div>' +
            '<div style="display:flex;align-items:center;gap:6px;flex-wrap:wrap;">' +
              navBtns +
              '<button type="button" class="btn-dark" onclick="DOSSIER_CONFIRM_DEL=false;DOSSIER_EDIT_OPEN=!DOSSIER_EDIT_OPEN;window.refreshDossierHost()">' + (DOSSIER_EDIT_OPEN ? 'Cancel Edit' : 'Edit') + '</button>' +
              '<button type="button" class="btn-primary" onclick="exportQueryDossierPdf(\\'' + esc(q.idQuery) + '\\')">Download Query PDF (' + esc(q.idQuery) + ')</button>' +
              (isAdmUser ? '<button type="button" class="btn-danger" onclick="DOSSIER_EDIT_OPEN=false;DOSSIER_CONFIRM_DEL=!DOSSIER_CONFIRM_DEL;window.refreshDossierHost()">Delete</button>' : '') +
              (!opts.inModal ? '<button type="button" class="btn-dark" onclick="closeActiveDossier()">Close</button>' : '') +
            '</div>' +
          '</div>' +
          renderDossierConfirmDelBanner('Query', active.id, q.idQuery, active.nInvoice) +
          renderDossierEditForm('Query', active) +
          renderEditorialMasthead('QUERY ID: ' + q.idQuery, active.company, active.supplier, active.statut, 'QUERY AUDIT PRESS EDITION') +
          '<div class="paper-hdr">' +
            '<div id="dossierMsgBox">' + errBanner + '</div>' +
            '<div style="display:flex;justify-content:space-between;align-items:center;gap:8px;flex-wrap:wrap;">' +
              '<strong style="font-size:11px;color:#1e3a8a;text-transform:uppercase;">1. Party &amp; Invoice Identification</strong>' +
              '<span class="mono" style="font-size:10px;color:#64748b;">File ID: ' + esc(stdName) + '</span>' +
            '</div>' +
            '<div class="paper-head-grid">' +
              '<div><div class="lbl">Company / Team</div><div class="val mono">' + esc(active.company) + ' · ' + esc(active.team) + '</div></div>' +
              '<div style="grid-column:span 2;"><div class="lbl">Supplier</div><div class="val">' + esc(active.supplier) + '</div></div>' +
              '<div><div class="lbl">Responsable</div><div class="val">' + esc(active.responsable) + '</div></div>' +
              '<div><div class="lbl">N° Invoice · Date</div><div class="val mono">' + esc(active.nInvoice) + ' · ' + esc(active.dateInvoice) + '</div></div>' +
              '<div><div class="lbl">Job N°</div><div class="val mono">' + esc(active.jobNumber) + '</div></div>' +
              '<div><div class="lbl">Billed Amount</div><div class="val mono">' + Number(active.amount).toFixed(2) + '</div></div>' +
              '<div><div class="lbl">Difference Amount</div><div class="val mono" style="color:#b91c1c;">' + Number(active.differenceAmount).toFixed(2) + '</div></div>' +
              '<div><div class="lbl">Concern · Type Query</div><div class="val" style="color:#1e3a8a;">' + (active.concern ? esc(active.concern) + ' · ' : '') + esc(active.typeQuery) + '</div></div>' +
              '<div><div class="lbl">Type Charge</div><div class="val">' + esc(active.typeCharge) + '</div></div>' +
              '<div><div class="lbl">Created / Age</div><div class="val mono">' + esc(String(active.dateHourQuery).slice(0,10)) + ' (' + ag.days + 'd)</div></div>' +
              '<div><div class="lbl">Ref AZ ' + (ruleCur.requireRefAz ? '<span style="color:#b91c1c;">*</span>' : '(Drafted)') + '</div>' +
                (opts.canEdit
                  ? '<input id="fuRefAzIn" value="' + esc(active.refAZ || '') + '" placeholder="Mandatory when Drafted..." style="width:100%;" />'
                  : '<div class="val mono">' + esc(active.refAZ || '—') + '</div>') +
              '</div>' +
              '<div><div class="lbl">Current Statut</div>' +
                (opts.canEdit
                  ? '<select style="width:100%;font-weight:700;background:#eff6ff;border-color:#1d4ed8;" onchange="updateQueryStatus(\\'' + esc(active.id) + '\\',this.value)">' + WB.statuses.map(s => '<option ' + (active.statut === s.typeStatut ? 'selected' : '') + '>' + esc(s.typeStatut) + '</option>').join('') + '</select>'
                  : '<div class="val" style="color:#1e40af;">' + esc(active.statut) + '</div>') +
              '</div>' +
            '</div>' +
            (opts.canEdit
              ? '<div style="display:flex;gap:8px;align-items:flex-start;"><div style="flex:1;"><textarea id="fuNoteIn" rows="2" placeholder="Enter comprehensive audit discrepancy explanation (minimum ' + MIN_COMMENT_CHARS + ' characters)..." oninput="window.updateCharCounter(this.value,\\'fuCharCnt\\')" style="width:100%;resize:vertical;">' + esc(active.comment || '') + '</textarea><div style="display:flex;justify-content:space-between;font-size:10px;margin-top:2px;"><span style="color:#64748b;">Min ' + MIN_COMMENT_CHARS + ' chars required for status changes · Ref AZ required for Drafted</span><span id="fuCharCnt" class="mono" style="font-weight:700;color:' + (cc >= MIN_COMMENT_CHARS ? '#15803d' : '#b91c1c') + ';">' + cc + ' / ' + MIN_COMMENT_CHARS + ' chars</span></div></div><button type="button" class="btn-primary" onclick="saveQueryComment(\\'' + esc(active.id) + '\\')">Save Comment &amp; Ref AZ</button></div>'
              : '<div style="background:#fff;border:1px solid #e2e8f0;border-radius:6px;padding:7px 10px;font-size:11px;line-height:1.45;"><strong>Audit Comment:</strong> ' + esc(active.comment || 'No discrepancy comment recorded.') + '</div>') +
          '</div>' +
          '<div class="dossier-mid">' +
            renderLifecycleBanner(lc, active.dateHourQuery, active.responsable) +
            '<div style="display:flex;justify-content:space-between;align-items:center;gap:8px;">' +
              '<strong style="font-size:11px;color:#0f172a;text-transform:uppercase;">2. Chronological Status Audit Trail &amp; Push Timing (' + lc.rows.length + ')</strong>' +
              '<span style="font-size:10px;color:#64748b;">Stage duration &amp; cumulative turnaround from entry</span>' +
            '</div>' +
            '<div class="dossier-hist-scroll"><table><thead><tr><th style="width:18%;">Date &amp; Hour</th><th style="width:27%;">Status Transition</th><th style="width:17%;">Changed By</th><th style="width:9%;">Stage</th><th style="width:9%;">Cumul.</th><th style="width:20%;">Note</th></tr></thead><tbody>' +
              lc.rows.map(h => '<tr><td class="mono">' + esc(String(h.changedAt).replace('T',' ').slice(0,19)) + '</td><td><span style="color:#64748b;">' + esc(h.fromStatus) + '</span> &rarr; <strong style="color:#1e3a8a;">' + esc(h.toStatus) + '</strong></td><td>' + esc(h.changedBy) + '</td><td class="mono">' + esc(h.stageLabel) + '</td><td class="mono" style="font-weight:700;">' + esc(h.cumLabel) + '</td><td>' + esc(h.note || '—') + '</td></tr>').join('') +
            '</tbody></table></div>' +
          '</div>' +
          '<div class="dossier-pdf-bar" style="flex-wrap:wrap;gap:6px;">' +
            '<div style="display:flex;align-items:center;gap:8px;flex-wrap:wrap;"><strong>3. Source PDFs (' + visList.length + ' / ' + relList.length + ')</strong>' + renderDossierPdfFilterBar(relList) + '</div>' +
            '<div style="display:flex;gap:5px;flex-wrap:wrap;align-items:center;">' +
              (visList.length > 1 ? '<button type="button" class="dossier-tab ' + (STACK_ALL_PDFS ? 'on' : '') + '" onclick="toggleStackAllPdfs(' + (STACK_ALL_PDFS ? 'false' : 'true') + ')">' + (STACK_ALL_PDFS ? 'Stacked View (One Below One)' : 'Single Tab View') + '</button>' : '') +
              visList.map((ln, idx) => '<button type="button" class="dossier-tab ' + (!STACK_ALL_PDFS && ln.id === active.id ? 'on' : '') + '" onclick="STACK_ALL_PDFS=false;selectDossierPdfLine(\\'' + esc(ln.id) + '\\')" title="' + esc(ln.pdfFileName || fmtQueryPdfName(ln)) + '">#' + (idx + 1) + ' · ' + esc(ln.nInvoice) + ' [' + esc(ln.statut) + ']</button>').join('') +
            '</div>' +
          '</div>' +
          window.renderDossierStatusMatrixHtml('Query', visList, q.idQuery, Boolean(opts.canEdit)) +
          '<div id="' + opts.containerId + '" class="split-pdf" style="' + (STACK_ALL_PDFS && visList.length > 1 ? 'height:auto;max-height:760px;' : '') + '"></div>' +
        '</section>';
      }

      if (opts.kind === 'request' && opts.requestObj) {
        const r = opts.requestObj;
        const related = (WB.requests || []).filter(x => x.idRequest === r.idRequest);
        const relList = related.length ? related : [r];
        const visList = filterDossierLines(relList);
        const active = relList.find(x => x.id === ACTIVE_DOSSIER_PDF_LINE_ID) || visList[0] || r;
        const stdName = active.pdfFileName || fmtRequestPdfName(active);
        const hist = getRequestHistoryMerged(relList);
        const lc = analyzeLifecycleJs(active.dateHourRequest, hist, active.statut);
        const ag = getQuerySla(active.dateHourRequest, active.statut);
        const cc = countChars(active.comment || '');
        const ruleCur = getStatusRule(active.statut);

        return '<section id="bottomPaperDossier" class="paper-dossier d-surface">' +
          '<div class="split-top">' +
            '<div style="display:flex;align-items:center;gap:8px;min-width:0;">' +
              '<strong>REQUEST IDENTIFICATION DOSSIER · ' + esc(r.idRequest) + '</strong>' + countBadge +
            '</div>' +
            '<div style="display:flex;align-items:center;gap:6px;flex-wrap:wrap;">' +
              navBtns +
              '<button type="button" class="btn-dark" onclick="DOSSIER_CONFIRM_DEL=false;DOSSIER_EDIT_OPEN=!DOSSIER_EDIT_OPEN;window.refreshDossierHost()">' + (DOSSIER_EDIT_OPEN ? 'Cancel Edit' : 'Edit') + '</button>' +
              '<button type="button" class="btn-primary" onclick="exportRequestDossierPdf(\\'' + esc(r.idRequest) + '\\')">Download Request PDF (' + esc(r.idRequest) + ')</button>' +
              (isAdmUser ? '<button type="button" class="btn-danger" onclick="DOSSIER_EDIT_OPEN=false;DOSSIER_CONFIRM_DEL=!DOSSIER_CONFIRM_DEL;window.refreshDossierHost()">Delete</button>' : '') +
              (!opts.inModal ? '<button type="button" class="btn-dark" onclick="closeActiveDossier()">Close</button>' : '') +
            '</div>' +
          '</div>' +
          renderDossierConfirmDelBanner('Request', active.id, r.idRequest, active.nInvoice) +
          renderDossierEditForm('Request', active) +
          renderEditorialMasthead('REQUEST ID: ' + r.idRequest, active.company, active.supplier, active.statut, 'REQUEST AUDIT PRESS EDITION') +
          '<div class="paper-hdr">' +
            '<div id="dossierMsgBox">' + errBanner + '</div>' +
            '<div style="display:flex;justify-content:space-between;align-items:center;gap:8px;flex-wrap:wrap;">' +
              '<strong style="font-size:11px;color:#0f766e;text-transform:uppercase;">1. Party &amp; Request Identification</strong>' +
              '<span class="mono" style="font-size:10px;color:#64748b;">File ID: ' + esc(stdName) + '</span>' +
            '</div>' +
            '<div class="paper-head-grid">' +
              '<div><div class="lbl">Company / Team</div><div class="val mono">' + esc(active.company) + ' · ' + esc(active.team) + '</div></div>' +
              '<div style="grid-column:span 2;"><div class="lbl">Supplier</div><div class="val">' + esc(active.supplier) + '</div></div>' +
              '<div><div class="lbl">Responsable</div><div class="val">' + esc(active.responsable) + '</div></div>' +
              '<div><div class="lbl">N° Invoice · Date</div><div class="val mono">' + esc(active.nInvoice) + ' · ' + esc(active.dateInvoice) + '</div></div>' +
              '<div><div class="lbl">Job N°</div><div class="val mono">' + esc(active.jobNumber) + '</div></div>' +
              '<div><div class="lbl">Billed Amount</div><div class="val mono">' + Number(active.amount).toFixed(2) + '</div></div>' +
              '<div><div class="lbl">Difference Amount</div><div class="val mono" style="color:#b91c1c;">' + Number(active.differenceAmount).toFixed(2) + '</div></div>' +
              '<div><div class="lbl">Concern · Type Request</div><div class="val" style="color:#0f766e;">' + (active.concern ? esc(active.concern) + ' · ' : '') + esc(active.typeRequest) + '</div></div>' +
              '<div><div class="lbl">Type Charge</div><div class="val">' + esc(active.typeCharge) + '</div></div>' +
              '<div><div class="lbl">Created / Age</div><div class="val mono">' + esc(String(active.dateHourRequest).slice(0,10)) + ' (' + ag.days + 'd)</div></div>' +
              '<div><div class="lbl">Ref AZ ' + (ruleCur.requireRefAz ? '<span style="color:#b91c1c;">*</span>' : '(Drafted)') + '</div>' +
                (opts.canEdit
                  ? '<input id="rqRefAzIn" value="' + esc(active.refAZ || '') + '" placeholder="Mandatory when Drafted..." style="width:100%;" />'
                  : '<div class="val mono">' + esc(active.refAZ || '—') + '</div>') +
              '</div>' +
              '<div><div class="lbl">Current Statut</div>' +
                (opts.canEdit
                  ? '<select style="width:100%;font-weight:700;background:#f0fdfa;border-color:#0f766e;" onchange="updateRequestStatus(\\'' + esc(active.id) + '\\',this.value)">' + WB.statuses.map(s => '<option ' + (active.statut === s.typeStatut ? 'selected' : '') + '>' + esc(s.typeStatut) + '</option>').join('') + '</select>'
                  : '<div class="val" style="color:#0f766e;">' + esc(active.statut) + '</div>') +
              '</div>' +
            '</div>' +
            (opts.canEdit
              ? '<div style="display:flex;gap:8px;align-items:flex-start;"><div style="flex:1;"><textarea id="rqNoteIn" rows="2" placeholder="Enter comprehensive audit request justification (minimum ' + MIN_COMMENT_CHARS + ' characters)..." oninput="window.updateCharCounter(this.value,\\'rqCharCnt\\')" style="width:100%;resize:vertical;">' + esc(active.comment || '') + '</textarea><div style="display:flex;justify-content:space-between;font-size:10px;margin-top:2px;"><span style="color:#64748b;">Min ' + MIN_COMMENT_CHARS + ' chars required for status changes · Ref AZ required for Drafted</span><span id="rqCharCnt" class="mono" style="font-weight:700;color:' + (cc >= MIN_COMMENT_CHARS ? '#15803d' : '#b91c1c') + ';">' + cc + ' / ' + MIN_COMMENT_CHARS + ' chars</span></div></div><button type="button" class="btn-primary" onclick="saveRequestComment(\\'' + esc(active.id) + '\\')">Save Comment &amp; Ref AZ</button></div>'
              : '<div style="background:#fff;border:1px solid #e2e8f0;border-radius:6px;padding:7px 10px;font-size:11px;line-height:1.45;"><strong>Audit Comment:</strong> ' + esc(active.comment || 'No request comment recorded.') + '</div>') +
          '</div>' +
          '<div class="dossier-mid">' +
            renderLifecycleBanner(lc, active.dateHourRequest, active.responsable) +
            '<div style="display:flex;justify-content:space-between;align-items:center;gap:8px;">' +
              '<strong style="font-size:11px;color:#0f172a;text-transform:uppercase;">2. Chronological Status Audit Trail &amp; Push Timing (' + lc.rows.length + ')</strong>' +
              '<span style="font-size:10px;color:#64748b;">Stage duration &amp; cumulative turnaround from entry</span>' +
            '</div>' +
            '<div class="dossier-hist-scroll"><table><thead><tr><th style="width:18%;">Date &amp; Hour</th><th style="width:27%;">Status Transition</th><th style="width:17%;">Changed By</th><th style="width:9%;">Stage</th><th style="width:9%;">Cumul.</th><th style="width:20%;">Note</th></tr></thead><tbody>' +
              lc.rows.map(h => '<tr><td class="mono">' + esc(String(h.changedAt).replace('T',' ').slice(0,19)) + '</td><td><span style="color:#64748b;">' + esc(h.fromStatus) + '</span> &rarr; <strong style="color:#0f766e;">' + esc(h.toStatus) + '</strong></td><td>' + esc(h.changedBy) + '</td><td class="mono">' + esc(h.stageLabel) + '</td><td class="mono" style="font-weight:700;">' + esc(h.cumLabel) + '</td><td>' + esc(h.note || '—') + '</td></tr>').join('') +
            '</tbody></table></div>' +
          '</div>' +
          '<div class="dossier-pdf-bar" style="flex-wrap:wrap;gap:6px;">' +
            '<div style="display:flex;align-items:center;gap:8px;flex-wrap:wrap;"><strong>3. Source PDFs (' + visList.length + ' / ' + relList.length + ')</strong>' + renderDossierPdfFilterBar(relList) + '</div>' +
            '<div style="display:flex;gap:5px;flex-wrap:wrap;align-items:center;">' +
              (visList.length > 1 ? '<button type="button" class="dossier-tab ' + (STACK_ALL_PDFS ? 'on' : '') + '" onclick="toggleStackAllPdfs(' + (STACK_ALL_PDFS ? 'false' : 'true') + ')">' + (STACK_ALL_PDFS ? 'Stacked View (One Below One)' : 'Single Tab View') + '</button>' : '') +
              visList.map((ln, idx) => '<button type="button" class="dossier-tab ' + (!STACK_ALL_PDFS && ln.id === active.id ? 'on' : '') + '" onclick="STACK_ALL_PDFS=false;selectDossierPdfLine(\\'' + esc(ln.id) + '\\')" title="' + esc(ln.pdfFileName || fmtRequestPdfName(ln)) + '">#' + (idx + 1) + ' · ' + esc(ln.nInvoice) + ' [' + esc(ln.statut) + ']</button>').join('') +
            '</div>' +
          '</div>' +
          window.renderDossierStatusMatrixHtml('Request', visList, r.idRequest, Boolean(opts.canEdit)) +
          '<div id="' + opts.containerId + '" class="split-pdf" style="' + (STACK_ALL_PDFS && visList.length > 1 ? 'height:auto;max-height:760px;' : '') + '"></div>' +
        '</section>';
      }

      if (opts.kind === 'draft' && opts.draftObj) {
        const d = opts.draftObj;
        const stdDraft = d.pdfFileName || fmtDraftPdfName(d);
        const ag = getDraftSla(d.createdAt);
        const hist = Array.isArray(d.statusHistory) && d.statusHistory.length ? d.statusHistory : [
          { id: 'sh-drf-' + d.id, fromStatus: 'Created', toStatus: d.statut || 'New', changedAt: d.createdAt, changedBy: d.createdBy || 'System', note: 'Draft registered' }
        ];
        const lc = analyzeLifecycleJs(d.createdAt, hist, d.statut || 'New');
        const amtText = (d.amount !== undefined && d.amount !== null && d.amount !== '') ? Number(d.amount).toFixed(2) : '—';
        return '<section id="bottomPaperDossier" class="paper-dossier d-surface">' +
          '<div class="split-top">' +
            '<div style="display:flex;align-items:center;gap:8px;min-width:0;">' +
              '<strong>DRAFT IDENTIFICATION DOSSIER · ' + esc(d.refAZ) + '</strong>' + countBadge +
            '</div>' +
            '<div style="display:flex;align-items:center;gap:6px;flex-wrap:wrap;">' +
              navBtns +
              '<button type="button" class="btn-dark" onclick="DOSSIER_CONFIRM_DEL=false;DOSSIER_EDIT_OPEN=!DOSSIER_EDIT_OPEN;window.refreshDossierHost()">' + (DOSSIER_EDIT_OPEN ? 'Cancel Edit' : 'Edit') + '</button>' +
              '<button type="button" class="btn-primary" onclick="exportDraftDossierPdf(\\'' + esc(d.id) + '\\')">Download Draft PDF (' + esc(d.refAZ) + ')</button>' +
              (isAdmUser ? '<button type="button" class="btn-danger" onclick="DOSSIER_EDIT_OPEN=false;DOSSIER_CONFIRM_DEL=!DOSSIER_CONFIRM_DEL;window.refreshDossierHost()">Delete</button>' : '') +
              (!opts.inModal ? '<button type="button" class="btn-dark" onclick="closeActiveDossier()">Close</button>' : '') +
            '</div>' +
          '</div>' +
          renderDossierConfirmDelBanner('Draft', d.id, d.refAZ, d.invoiceCreditNo) +
          renderDossierEditForm('Draft', d) +
          renderEditorialMasthead('REFAZ KEY: ' + d.refAZ, d.company, d.supplier, d.statut || 'New', 'DRAFT PRE-POSTING PRESS EDITION') +
          '<div class="paper-hdr">' +
            '<div id="dossierMsgBox">' + errBanner + '</div>' +
            '<div style="display:flex;justify-content:space-between;align-items:center;gap:8px;flex-wrap:wrap;">' +
              '<strong style="font-size:11px;color:#1e3a8a;text-transform:uppercase;">1. Draft Registration Details</strong>' +
              '<span class="mono" style="font-size:10px;color:#64748b;">File ID: ' + esc(stdDraft) + '</span>' +
            '</div>' +
            '<div class="paper-head-grid">' +
              '<div><div class="lbl">Company</div><div class="val mono">' + esc(d.company) + '</div></div>' +
              '<div style="grid-column:span 2;"><div class="lbl">Supplier</div><div class="val">' + esc(d.supplier) + '</div></div>' +
              '<div><div class="lbl">N° Invoice / Credit</div><div class="val mono">' + esc(d.invoiceCreditNo) + '</div></div>' +
              '<div><div class="lbl">RefAZ Key</div><div class="val mono" style="color:#1e3a8a;">' + esc(d.refAZ) + '</div></div>' +
              '<div><div class="lbl">Job N°</div><div class="val mono">' + esc(d.jobNumber || '—') + '</div></div>' +
              '<div><div class="lbl">Amount</div><div class="val mono">' + amtText + '</div></div>' +
              '<div><div class="lbl">Registered By · Age</div><div class="val">' + esc(d.createdBy) + ' · <span class="mono" style="color:#b45309;">' + ag.days + 'd</span></div></div>' +
              '<div><div class="lbl">Current Statut</div>' +
                (opts.canEdit
                  ? '<select style="width:100%;font-weight:700;background:#eff6ff;border-color:#1d4ed8;" onchange="updateDraftStatus(\\'' + esc(d.id) + '\\',this.value)">' + WB.statuses.map(s => '<option ' + ((d.statut || 'New') === s.typeStatut ? 'selected' : '') + '>' + esc(s.typeStatut) + '</option>').join('') + '</select>'
                  : '<div class="val" style="color:#1e40af;">' + esc(d.statut || 'New') + '</div>') +
              '</div>' +
            '</div>' +
            (opts.canEdit
              ? '<div style="display:flex;gap:8px;align-items:flex-start;"><textarea id="draftNoteIn" rows="2" placeholder="Draft audit note (min ' + MIN_COMMENT_CHARS + ' chars required to change status)..." style="flex:1;resize:vertical;">' + esc(d.comment || '') + '</textarea><button type="button" class="btn-primary" onclick="saveDraftComment(\\'' + esc(d.id) + '\\')">Save Note</button></div>'
              : '<div style="background:#fff;border:1px solid #e2e8f0;border-radius:6px;padding:7px 10px;font-size:11px;line-height:1.45;"><strong>Audit Note:</strong> ' + esc(d.comment || 'Draft pre-posting registered.') + '</div>') +
          '</div>' +
          '<div class="dossier-mid">' +
            renderLifecycleBanner(lc, d.createdAt, d.createdBy) +
            '<div style="display:flex;justify-content:space-between;align-items:center;gap:8px;">' +
              '<strong style="font-size:11px;color:#0f172a;text-transform:uppercase;">2. Chronological Status Audit Trail &amp; Push Timing (' + lc.rows.length + ')</strong>' +
              '<span style="font-size:10px;color:#64748b;">Stage duration &amp; cumulative turnaround from entry</span>' +
            '</div>' +
            '<div class="dossier-hist-scroll"><table><thead><tr><th style="width:18%;">Date &amp; Hour</th><th style="width:27%;">Status Transition</th><th style="width:17%;">Changed By</th><th style="width:9%;">Stage</th><th style="width:9%;">Cumul.</th><th style="width:20%;">Note</th></tr></thead><tbody>' +
              lc.rows.map(h => '<tr><td class="mono">' + esc(String(h.changedAt).replace('T',' ').slice(0,19)) + '</td><td><span style="color:#64748b;">' + esc(h.fromStatus) + '</span> &rarr; <strong style="color:#1e3a8a;">' + esc(h.toStatus) + '</strong></td><td>' + esc(h.changedBy) + '</td><td class="mono">' + esc(h.stageLabel) + '</td><td class="mono" style="font-weight:700;">' + esc(h.cumLabel) + '</td><td>' + esc(h.note || '—') + '</td></tr>').join('') +
            '</tbody></table></div>' +
          '</div>' +
          '<div class="dossier-pdf-bar">' +
            '<strong>3. Attached Draft PDF Document</strong>' +
            '<span class="mono" style="font-size:10px;color:#cbd5e1;">' + esc(d.directLink || stdDraft) + '</span>' +
          '</div>' +
          '<div id="' + opts.containerId + '" class="split-pdf"></div>' +
        '</section>';
      }
      return '';
    }

    window.refreshDossierHost = () => {
      if (TOTAL_VIEW_TARGET) { window.refreshTotalViewModalBody(); return; }
      renderActiveView(document.getElementById('viewContent'));
    };

    window.setDossierPdfFilter = (f) => {
      DOSSIER_PDF_FILTER = f;
      ACTIVE_DOSSIER_PDF_LINE_ID = '';
      DOSSIER_SEL_IDS = [];
      window.refreshDossierHost();
    };

    window.renderDossierStatusMatrixHtml = (kindLbl, visList, groupRef, canEdit) => {
      if (!visList || !visList.length) return '';
      const selCount = canEdit ? visList.filter(l => DOSSIER_SEL_IDS.includes(l.id)).length : 0;
      const allSel = canEdit && visList.length > 0 && selCount === visList.length;
      const bulkBar = (canEdit && selCount > 0) ? (
        '<div style="background:#eff6ff;border:1px solid #93c5fd;border-radius:6px;padding:7px 9px;display:flex;flex-wrap:wrap;gap:6px;align-items:flex-end;margin-bottom:6px;font-size:11px;">' +
          '<label style="display:flex;flex-direction:column;gap:2px;"><span style="font-size:10px;font-weight:700;color:#1e3a8a;">New Status (' + selCount + ' selected)</span><select id="bulkDossStat" style="font-weight:700;padding:3px 6px;">' + (WB.statuses || []).map(s => '<option>' + esc(s.typeStatut) + '</option>').join('') + '</select></label>' +
          '<label style="display:flex;flex-direction:column;gap:2px;"><span style="font-size:10px;font-weight:700;color:#1e3a8a;">Ref AZ (if Drafted)</span><input id="bulkDossRefAz" class="mono" placeholder="AZ-2026-..." style="width:120px;padding:3px 6px;" /></label>' +
          '<label style="display:flex;flex-direction:column;gap:2px;flex:1;min-width:180px;"><span style="font-size:10px;font-weight:700;color:#1e3a8a;">Comment (min ' + MIN_COMMENT_CHARS + ' chars)</span><input id="bulkDossCmt" placeholder="Reason for selected files status update..." style="padding:3px 6px;" /></label>' +
          '<button type="button" class="btn-primary" onclick="window.applyBulkDossierStatus(\\'' + esc(kindLbl) + '\\')">Apply Status to Selected (' + selCount + ')</button>' +
        '</div>'
      ) : '';
      const idsJson = esc(JSON.stringify(visList.map(l => l.id)));
      return '<div style="background:#fff;border-bottom:1px solid #cbd5e1;padding:8px 12px;font-size:11px;">' +
        '<div style="display:flex;justify-content:space-between;align-items:center;margin-bottom:5px;flex-wrap:wrap;gap:6px;">' +
          '<strong style="font-size:10px;text-transform:uppercase;color:#1e293b;">Per-File Status Matrix · ' + esc(groupRef) + ' (' + visList.length + ' file' + (visList.length===1?'':'s') + ')</strong>' +
          (selCount > 0 ? '<span style="background:#dbeafe;color:#1e3a8a;padding:1px 7px;border-radius:4px;font-size:10px;font-weight:700;">' + selCount + ' selected</span>' : '') +
        '</div>' +
        bulkBar +
        '<div style="overflow-x:auto;border:1px solid #e2e8f0;border-radius:6px;max-height:190px;overflow-y:auto;"><table style="width:100%;border-collapse:collapse;font-size:11px;">' +
          '<thead><tr style="background:#f1f5f9;">' + (canEdit ? '<th style="width:28px;text-align:center;padding:4px;"><input type="checkbox" ' + (allSel?'checked':'') + ' onclick="window.toggleDossierSelAll(' + idsJson + ',this.checked)" /></th>' : '') + '<th style="width:28px;padding:4px;">#</th><th style="padding:4px;">Invoice N°</th><th style="padding:4px;">Date</th><th class="num" style="padding:4px;">Amount</th><th style="padding:4px;">PDF File</th><th style="width:155px;padding:4px;">File Status</th></tr></thead>' +
          '<tbody>' + visList.map((ln, idx) => {
            const chk = canEdit && DOSSIER_SEL_IDS.includes(ln.id);
            const done = isResolvedStatJs(ln.statut);
            const pdfNm = ln.pdfFileName || (kindLbl==='Query' ? fmtQueryPdfName(ln) : fmtRequestPdfName(ln));
            const fnName = kindLbl === 'Query' ? 'updateQueryStatus' : 'updateRequestStatus';
            const statusCell = canEdit
              ? '<select style="width:100%;font-weight:700;padding:2px 4px;border-radius:4px;border:1px solid ' + (done?'#34d399':'#fbbf24') + ';background:' + (done?'#ecfdf5':'#fffbeb') + ';color:' + (done?'#065f46':'#92400e') + ';" onchange="window.' + fnName + '(\\'' + esc(ln.id) + '\\',this.value)">' + (WB.statuses || []).map(s => '<option ' + (ln.statut===s.typeStatut?'selected':'') + '>' + esc(s.typeStatut) + '</option>').join('') + '</select>'
              : '<span style="padding:2px 6px;border-radius:4px;font-weight:700;font-size:10px;background:' + (done?'#d1fae5':'#fef3c7') + ';color:' + (done?'#065f46':'#92400e') + ';">' + esc(ln.statut) + '</span>';
            return '<tr style="' + (chk?'background:#eff6ff;':'') + 'border-top:1px solid #f1f5f9;">' +
              (canEdit ? '<td style="text-align:center;padding:3px;"><input type="checkbox" ' + (chk?'checked':'') + ' onclick="window.toggleDossierSelLine(\\'' + esc(ln.id) + '\\',this.checked)" /></td>' : '') +
              '<td class="mono" style="padding:3px;color:#64748b;">' + (idx+1) + '</td>' +
              '<td class="mono" style="padding:3px;font-weight:700;"><button type="button" class="link-btn" onclick="STACK_ALL_PDFS=false;selectDossierPdfLine(\\'' + esc(ln.id) + '\\')">' + esc(ln.nInvoice || '—') + '</button></td>' +
              '<td class="mono" style="padding:3px;">' + esc(ln.dateInvoice || '—') + '</td>' +
              '<td class="num" style="padding:3px;">' + Number(ln.amount||0).toFixed(2) + '</td>' +
              '<td class="mono" style="padding:3px;max-width:220px;overflow:hidden;text-overflow:ellipsis;white-space:nowrap;" title="' + esc(pdfNm) + '">' + esc(pdfNm) + '</td>' +
              '<td style="padding:3px;">' + statusCell + '</td>' +
            '</tr>';
          }).join('') + '</tbody></table></div></div>';
    };

    window.toggleDossierSelLine = (id, checked) => {
      if (checked) { if (!DOSSIER_SEL_IDS.includes(id)) DOSSIER_SEL_IDS.push(id); }
      else { DOSSIER_SEL_IDS = DOSSIER_SEL_IDS.filter(x => x !== id); }
      window.refreshDossierHost();
    };
    window.toggleDossierSelAll = (ids, checked) => {
      DOSSIER_SEL_IDS = checked ? (ids || []).slice() : [];
      window.refreshDossierHost();
    };
    window.applyBulkDossierStatus = async (kindLbl) => {
      const nextSt = document.getElementById('bulkDossStat')?.value || '';
      const cmt = (document.getElementById('bulkDossCmt')?.value || '').trim();
      const refAz = (document.getElementById('bulkDossRefAz')?.value || '').trim();
      const err = validateStatusTransition(nextSt, cmt, refAz);
      if (err) {
        DOSSIER_ERR_MSG = err;
        window.refreshDossierHost();
        return;
      }
      const ids = DOSSIER_SEL_IDS.slice();
      for (const lid of ids) {
        if (kindLbl === 'Query') {
          const idx = (WB.queries || []).findIndex(q => q.id === lid);
          if (idx === -1) continue;
          const prev = WB.queries[idx].statut || 'New';
          WB.queries[idx].comment = cmt; WB.queries[idx].refAZ = refAz || WB.queries[idx].refAZ; WB.queries[idx].statut = nextSt;
          WB.queries[idx].statusHistory = WB.queries[idx].statusHistory || [];
          const he = { id:'sh-blk-'+Date.now()+'-'+Math.random().toString(36).slice(2,5), fromStatus:prev, toStatus:nextSt, changedAt:new Date().toISOString().replace('T',' ').slice(0,19), changedBy:CURRENT_USER?CURRENT_USER.displayName:'User', note:'Bulk file status update' + (refAz?' [RefAZ: '+refAz+']':'') + ': ' + cmt.slice(0,60) };
          WB.queries[idx].statusHistory.push(he);
          await sbUpdateQueryAndHistory(WB.queries[idx], he);
        } else {
          const idx = (WB.requests || []).findIndex(r => r.id === lid);
          if (idx === -1) continue;
          const prev = WB.requests[idx].statut || 'New';
          WB.requests[idx].comment = cmt; WB.requests[idx].refAZ = refAz || WB.requests[idx].refAZ; WB.requests[idx].statut = nextSt;
          WB.requests[idx].statusHistory = WB.requests[idx].statusHistory || [];
          const he = { id:'sh-blk-'+Date.now()+'-'+Math.random().toString(36).slice(2,5), fromStatus:prev, toStatus:nextSt, changedAt:new Date().toISOString().replace('T',' ').slice(0,19), changedBy:CURRENT_USER?CURRENT_USER.displayName:'User', note:'Bulk file status update' + (refAz?' [RefAZ: '+refAz+']':'') + ': ' + cmt.slice(0,60) };
          WB.requests[idx].statusHistory.push(he);
          await sbUpdateRequestAndHistory(WB.requests[idx], he);
        }
      }
      DOSSIER_SEL_IDS = [];
      DOSSIER_ERR_MSG = '';
      SYNC_NOTICE = 'Updated status to "' + nextSt + '" for ' + ids.length + ' selected file(s).';
      render();
      if (TOTAL_VIEW_TARGET) window.refreshTotalViewModalBody();
    };

    window.saveDossierEdit = async (ev, kindLbl, id) => {
      ev.preventDefault();
      const gv = (elId) => { const n = document.getElementById(elId); return n ? n.value : ''; };
      try {
        if (kindLbl === 'Query') {
          const obj = (WB.queries || []).find(x => x.id === id);
          if (!obj) return;
          obj.company = gv('edComp'); obj.supplier = gv('edSupp'); obj.nInvoice = gv('edInv');
          obj.amount = Number(gv('edAmt') || 0); obj.statut = gv('edStat') || obj.statut;
          obj.dateInvoice = gv('edDate'); obj.differenceAmount = Number(gv('edDiff') || 0);
          obj.responsable = gv('edResp'); obj.team = gv('edTeam'); obj.typeQuery = gv('edCat');
          obj.jobNumber = gv('edJob'); obj.refAZ = gv('edRefAz'); obj.comment = gv('edCmt');
          await sbUpdateQueryFull(obj, 'Ticket details edited');
        } else if (kindLbl === 'Request') {
          const obj = (WB.requests || []).find(x => x.id === id);
          if (!obj) return;
          obj.company = gv('edComp'); obj.supplier = gv('edSupp'); obj.nInvoice = gv('edInv');
          obj.amount = Number(gv('edAmt') || 0); obj.statut = gv('edStat') || obj.statut;
          obj.dateInvoice = gv('edDate'); obj.differenceAmount = Number(gv('edDiff') || 0);
          obj.responsable = gv('edResp'); obj.team = gv('edTeam'); obj.typeRequest = gv('edCat');
          obj.jobNumber = gv('edJob'); obj.refAZ = gv('edRefAz'); obj.comment = gv('edCmt');
          await sbUpdateRequestFull(obj, 'Ticket details edited');
        } else {
          const obj = (WB.drafts || []).find(x => x.id === id);
          if (!obj) return;
          obj.company = gv('edComp'); obj.supplier = gv('edSupp'); obj.invoiceCreditNo = gv('edInv');
          obj.amount = Number(gv('edAmt') || 0); obj.statut = gv('edStat') || obj.statut;
          obj.jobNumber = gv('edJob'); obj.refAZ = gv('edRefAz'); obj.comment = gv('edCmt');
          await sbUpdateDraftFull(obj, 'Ticket details edited');
        }
        DOSSIER_EDIT_OPEN = false;
        DOSSIER_ERR_MSG = '';
        SYNC_NOTICE = kindLbl + ' updated.';
        render();
        if (TOTAL_VIEW_TARGET) window.refreshTotalViewModalBody();
      } catch (err) {
        DOSSIER_ERR_MSG = (err && err.message) ? err.message : 'Failed to save edits.';
        window.refreshDossierHost();
      }
    };

    window.confirmDossierDelete = async (kindLbl, id) => {
      if (!CURRENT_USER || CURRENT_USER.role !== 'admin') return;
      DOSSIER_CONFIRM_DEL = false;
      try {
        if (kindLbl === 'Query') {
          await sbDeleteQueryRecord(id);
          WB.queries = (WB.queries || []).filter(q => q.id !== id);
          if (SELECTED_QUERY && SELECTED_QUERY.id === id) SELECTED_QUERY = null;
        } else if (kindLbl === 'Request') {
          await sbDeleteRequestRecord(id);
          WB.requests = (WB.requests || []).filter(r => r.id !== id);
          if (SELECTED_REQUEST && SELECTED_REQUEST.id === id) SELECTED_REQUEST = null;
        } else {
          await sbDeleteDraftRecord(id);
          WB.drafts = (WB.drafts || []).filter(d => d.id !== id);
          if (SELECTED_DRAFT && SELECTED_DRAFT.id === id) SELECTED_DRAFT = null;
        }
        SYNC_NOTICE = kindLbl + ' deleted. Attached PDF/file restored to the Document Basket.';
        if (TOTAL_VIEW_TARGET) window.closeTotalViewModal();
        render();
      } catch (err) {
        DOSSIER_ERR_MSG = (err && err.message) ? err.message : 'Delete failed.';
        window.refreshDossierHost();
      }
    };

    window.selectDossierPdfLine = (id) => {
      ACTIVE_DOSSIER_PDF_LINE_ID = id;
      if (TOTAL_VIEW_TARGET) { window.refreshTotalViewModalBody(); return; }
      renderActiveView(document.getElementById('viewContent'));
    };
    window.closeActiveDossier = () => {
      if (TOTAL_VIEW_TARGET) { window.closeTotalViewModal(); return; }
      if (ACTIVE_SCREEN === 'dashboard') SELECTED_TICKET = null;
      else if (ACTIVE_SCREEN === 'draft') SELECTED_DRAFT = null;
      else if (ACTIVE_SCREEN === 'query_followup') SELECTED_QUERY = null;
      else if (ACTIVE_SCREEN === 'request_followup') SELECTED_REQUEST = null;
      else if (ACTIVE_SCREEN === 'query_search') SELECTED_SEARCH_QUERY = null;
      renderActiveView(document.getElementById('viewContent'));
    };
    window.swipeActiveDossier = (dir) => {
      ACTIVE_DOSSIER_PDF_LINE_ID = '';
      if (ACTIVE_SCREEN === 'dashboard') {
        const list = window._dashFilteredTickets || [];
        if (!list.length) return false;
        const idx = SELECTED_TICKET ? list.findIndex(t => t.id === SELECTED_TICKET.id) : -1;
        const nextIdx = idx === -1 ? (dir > 0 ? 0 : list.length - 1) : (idx + dir + list.length) % list.length;
        SELECTED_TICKET = list[nextIdx];
        renderActiveView(document.getElementById('viewContent'));
        return true;
      }
      if (ACTIVE_SCREEN === 'draft') {
        const list = window._draftFilteredRows || WB.drafts || [];
        if (!list.length) return false;
        const idx = SELECTED_DRAFT ? list.findIndex(d => d.id === SELECTED_DRAFT.id) : -1;
        const nextIdx = idx === -1 ? (dir > 0 ? 0 : list.length - 1) : (idx + dir + list.length) % list.length;
        SELECTED_DRAFT = list[nextIdx];
        renderActiveView(document.getElementById('viewContent'));
        return true;
      }
      if (ACTIVE_SCREEN === 'query_followup') {
        const list = window._fuFilteredRows || [];
        if (!list.length) return false;
        const idx = SELECTED_QUERY ? list.findIndex(q => q.id === SELECTED_QUERY.id) : -1;
        const nextIdx = idx === -1 ? (dir > 0 ? 0 : list.length - 1) : (idx + dir + list.length) % list.length;
        SELECTED_QUERY = list[nextIdx];
        renderActiveView(document.getElementById('viewContent'));
        return true;
      }
      if (ACTIVE_SCREEN === 'request_followup') {
        const list = window._rfuFilteredRows || [];
        if (!list.length) return false;
        const idx = SELECTED_REQUEST ? list.findIndex(r => r.id === SELECTED_REQUEST.id) : -1;
        const nextIdx = idx === -1 ? (dir > 0 ? 0 : list.length - 1) : (idx + dir + list.length) % list.length;
        SELECTED_REQUEST = list[nextIdx];
        renderActiveView(document.getElementById('viewContent'));
        return true;
      }
      if (ACTIVE_SCREEN === 'query_search') {
        const list = window._qsFilteredRows || [];
        if (!list.length) return false;
        const idx = SELECTED_SEARCH_QUERY ? list.findIndex(q => q.id === SELECTED_SEARCH_QUERY.id) : -1;
        const nextIdx = idx === -1 ? (dir > 0 ? 0 : list.length - 1) : (idx + dir + list.length) % list.length;
        SELECTED_SEARCH_QUERY = list[nextIdx];
        renderActiveView(document.getElementById('viewContent'));
        return true;
      }
      return false;
    };

    window.updateDraftStatus = async (id, stat) => {
      const idx = (WB.drafts || []).findIndex(d => d.id === id);
      if (idx !== -1) {
        const prev = WB.drafts[idx].statut || 'New';
        const noteEl = document.getElementById('draftNoteIn');
        const liveComment = (noteEl && SELECTED_DRAFT && SELECTED_DRAFT.id === id) ? noteEl.value.trim() : String(WB.drafts[idx].comment || '').trim();
        let histEntry = null;
        if (prev !== stat) {
          const err = validateStatusTransition(stat, liveComment, WB.drafts[idx].refAZ);
          if (err) {
            DOSSIER_ERR_MSG = err;
            SYNC_NOTICE = err;
            SELECTED_DRAFT = WB.drafts[idx];
            if (TOTAL_VIEW_TARGET) window.refreshTotalViewModalBody();
            else renderActiveView(document.getElementById('viewContent'));
            return;
          }
          DOSSIER_ERR_MSG = '';
          WB.drafts[idx].comment = liveComment;
          WB.drafts[idx].statut = stat;
          WB.drafts[idx].statusHistory = WB.drafts[idx].statusHistory || [];
          histEntry = { id:'sh-drf-'+Date.now(), fromStatus:prev, toStatus:stat, changedAt:new Date().toISOString().replace('T',' ').slice(0,19), changedBy:CURRENT_USER?CURRENT_USER.displayName:'User', note:'Draft status updated: ' + liveComment.slice(0, 60) };
          WB.drafts[idx].statusHistory.push(histEntry);
        }
        if (SELECTED_DRAFT && SELECTED_DRAFT.id === id) SELECTED_DRAFT = WB.drafts[idx];
        await sbUpdateDraftAndHistory(WB.drafts[idx], histEntry);
        if (TOTAL_VIEW_TARGET) window.refreshTotalViewModalBody();
        else renderActiveView(document.getElementById('viewContent'));
      }
    };
    window.saveDraftComment = async (id) => {
      const val = (document.getElementById('draftNoteIn')?.value || '').trim();
      const idx = (WB.drafts || []).findIndex(d => d.id === id);
      if (idx !== -1) {
        DOSSIER_ERR_MSG = '';
        WB.drafts[idx].comment = val;
        WB.drafts[idx].statusHistory = WB.drafts[idx].statusHistory || [];
        const histEntry = { id:'sh-drf-'+Date.now(), fromStatus:WB.drafts[idx].statut||'New', toStatus:WB.drafts[idx].statut||'New', changedAt:new Date().toISOString().replace('T',' ').slice(0,19), changedBy:CURRENT_USER?CURRENT_USER.displayName:'User', note:'Audit note updated: ' + val.slice(0,60) };
        WB.drafts[idx].statusHistory.push(histEntry);
        SELECTED_DRAFT = WB.drafts[idx];
        await sbUpdateDraftAndHistory(WB.drafts[idx], histEntry);
        if (TOTAL_VIEW_TARGET) window.refreshTotalViewModalBody();
        else renderActiveView(document.getElementById('viewContent'));
      }
    };
    window.deleteDraftRecord = async (id) => {
      if (!CURRENT_USER || CURRENT_USER.role !== 'admin') return;
      try {
        await sbDeleteDraftRecord(id);
        WB.drafts = (WB.drafts || []).filter(d => d.id !== id);
        if (SELECTED_DRAFT && SELECTED_DRAFT.id === id) SELECTED_DRAFT = null;
        DOSSIER_ERR_MSG = '';
        SYNC_NOTICE = 'Draft record deleted.';
        render();
      } catch (err) {
        DOSSIER_ERR_MSG = (err && err.message) ? err.message : 'Failed to delete draft.';
        renderActiveView(document.getElementById('viewContent'));
      }
    };

    window.attachGlobalDroppedPdf = async (f) => {
      if (!f) return;
      if (ACTIVE_SCREEN === 'draft' && typeof window._attachDraftPdfFn === 'function') {
        await window._attachDraftPdfFn(f);
        return;
      }
      if (ACTIVE_SCREEN === 'new_query') {
        let idx = NQ_LINES.findIndex(l => !l.browseLinkPdf && !l.pdfId);
        if (idx === -1) idx = 0;
        await attachNqPdfFile(idx, f);
        return;
      }
      if (ACTIVE_SCREEN === 'new_request') {
        let idx = NR_LINES.findIndex(l => !l.browseLinkPdf && !l.pdfId);
        if (idx === -1) idx = 0;
        await attachNrPdfFile(idx, f);
      }
    };

    function renderDashboard(el) {
      const th = getActiveTheme();
      const sz = getActiveSize();
      const openQ = (WB.queries || []).filter(q => String(q.statut||'').toLowerCase() !== 'closed');
      const openReq = (WB.requests || []).filter(r => String(r.statut||'').toLowerCase() !== 'closed');

      const kpis = [
        ['Unposted Transactions', WB.unposted.length, 'unposted'],
        ['Identification IE (BBL)', WB.identificationIE.length, 'identification_ie'],
        ['Identification UK (BBL/1)', WB.identificationUK.length, 'identification_uk'],
        ['Identification EFS', WB.identificationEFS.length, 'identification_efs'],
        ['Registered Drafts', WB.drafts.length, 'draft'],
        ['Open Queries', new Set(openQ.map(q=>q.idQuery)).size, 'query_followup'],
        ['Open Requests', new Set(openReq.map(r=>r.idRequest)).size, 'request_followup'],
        ['Invoices Under Follow-up', openQ.length + openReq.length, 'query_followup'],
      ];

      const insertMode = (WB.behaviorSettings && WB.behaviorSettings.newItemPosition) || 'start';
      const allTickets = [
        ...(WB.queries || []).map(q => {
          const ag = getQuerySla(q.dateHourQuery, q.statut);
          const imp = ag.level === 'critical' || String(q.statut||'').toLowerCase() === 'escalated' || Number(q.differenceAmount) >= 1000;
          return { id:'q-'+q.id, rawId:q.id, kind:'Query', ref:q.idQuery, date:q.dateHourQuery, comp:q.company, supp:q.supplier, inv:q.nInvoice, amt:Number(q.amount), diff:Number(q.differenceAmount), resp:q.responsable, job:q.jobNumber, typeQ:q.typeQuery, comment:q.comment||'', stat:q.statut, pdf:q.browseLinkPdf, pdfId:q.pdfId, age:ag.days, slaLevel:ag.level, imp };
        }),
        ...(WB.requests || []).map(r => {
          const ag = getQuerySla(r.dateHourRequest, r.statut);
          const imp = ag.level === 'critical' || String(r.statut||'').toLowerCase() === 'escalated' || Number(r.differenceAmount) >= 1000;
          return { id:'rq-'+r.id, rawId:r.id, kind:'Request', ref:r.idRequest, date:r.dateHourRequest, comp:r.company, supp:r.supplier, inv:r.nInvoice, amt:Number(r.amount), diff:Number(r.differenceAmount), resp:r.responsable, job:r.jobNumber, typeQ:r.typeRequest, comment:r.comment||'', stat:r.statut, pdf:r.browseLinkPdf, pdfId:r.pdfId, age:ag.days, slaLevel:ag.level, imp };
        }),
        ...(WB.drafts || []).map(d => {
          const ag = getDraftSla(d.createdAt);
          const amtVal = (d.amount !== undefined && d.amount !== null && d.amount !== '') ? Number(d.amount) : null;
          return { id:'d-'+d.id, rawId:d.id, kind:'Draft', ref:d.refAZ, date:String(d.createdAt||'').replace('T',' ').slice(0,19), comp:d.company, supp:d.supplier, inv:d.invoiceCreditNo, amt:amtVal, diff:null, resp:d.createdBy, job:d.jobNumber||d.refAZ, typeQ:'Draft Pre-Posting', comment:d.comment||('Draft '+d.refAZ), stat:d.statut||'New', pdf:d.directLink, pdfId:d.pdfId, age:ag.days, slaLevel:ag.level, imp: ag.level !== 'normal' };
        })
      ].sort((a,b) => insertMode === 'end' ? a.date.localeCompare(b.date) : b.date.localeCompare(a.date));

      const bucketsMap = {};
      allTickets.forEach(t => {
        const k = getBucket(t, ACTIVE_DIM);
        if (!bucketsMap[k]) bucketsMap[k] = { label:k, count:0, amt:0, diff:0, crit:0 };
        bucketsMap[k].count++; bucketsMap[k].amt += (t.amt||0); bucketsMap[k].diff += (t.diff||0); if (t.slaLevel==='critical') bucketsMap[k].crit++;
      });
      const buckets = Object.values(bucketsMap).sort((a,b)=>b.count-a.count);
      const selBucket = buckets.find(b => b.label === SELECTED_VIEW_ITEM) || null;

      function getFilteredDashTickets(list) {
        const hdrQ = String(HDR_SEARCH || '').trim().toLowerCase();
        return list.filter(t => {
          if (hdrQ && !(t.kind + ' ' + t.ref + ' ' + t.comp + ' ' + t.supp + ' ' + t.inv + ' ' + t.resp + ' ' + t.job + ' ' + t.typeQ + ' ' + t.stat + ' ' + t.comment).toLowerCase().includes(hdrQ)) return false;
          if (SELECTED_VIEW_ITEM && getBucket(t, ACTIVE_DIM) !== SELECTED_VIEW_ITEM) return false;
          if (TICKET_FILTERS.exactDate && !t.date.startsWith(TICKET_FILTERS.exactDate)) return false;
          if (TICKET_FILTERS.datePreset === 'today' && t.age > 0) return false;
          if (TICKET_FILTERS.datePreset === '3d' && t.age > 3) return false;
          if (TICKET_FILTERS.datePreset === '7d' && t.age > 7) return false;
          if (TICKET_FILTERS.datePreset === '14d' && t.age > 14) return false;
          if (TICKET_FILTERS.datePreset === 'old' && t.age <= 14) return false;
          if (TICKET_FILTERS.company && t.comp !== TICKET_FILTERS.company) return false;
          if (TICKET_FILTERS.supplier && t.supp !== TICKET_FILTERS.supplier) return false;
          if (TICKET_FILTERS.minAmount !== 'ALL') { const mv = Number(TICKET_FILTERS.minAmount); if ((t.amt||0) < mv && (t.diff||0) < mv) return false; }
          if (TICKET_FILTERS.status && t.stat !== TICKET_FILTERS.status) return false;
          if (TICKET_FILTERS.typeQuery && t.typeQ !== TICKET_FILTERS.typeQuery) return false;
          if (TICKET_FILTERS.sla !== 'ALL' && t.slaLevel !== TICKET_FILTERS.sla) return false;
          if (TICKET_FILTERS.draftImportant === 'Draft' && t.kind !== 'Draft') return false;
          if (TICKET_FILTERS.draftImportant === 'Query' && t.kind !== 'Query') return false;
          if (TICKET_FILTERS.draftImportant === 'Request' && t.kind !== 'Request') return false;
          if (TICKET_FILTERS.draftImportant === 'Important' && !t.imp) return false;
          if (TICKET_FILTERS.q && !(t.kind + ' ' + t.ref + ' ' + t.supp + ' ' + t.inv + ' ' + t.resp + ' ' + t.job + ' ' + t.comment).toLowerCase().includes(TICKET_FILTERS.q.toLowerCase())) return false;
          return true;
        });
      }

      const filtered = getFilteredDashTickets(allTickets);
      window._dashFilteredTickets = filtered;
      const queueRows = filtered.map(t => [t.kind, t.ref, t.date, t.comp, t.supp, t.inv, t.amt!==null?t.amt:'', t.diff!==null?t.diff:'', t.resp, t.typeQ, t.comment, t.age, t.stat]);

      let dashDossierHtml = '';
      let dashDossierLine = null;
      if (SELECTED_TICKET && canView('pdf_split')) {
        const tkIdx = filtered.findIndex(t => t.id === SELECTED_TICKET.id);
        if (SELECTED_TICKET.kind === 'Query') {
          const qObj = WB.queries.find(q => q.id === SELECTED_TICKET.rawId || ('q-' + q.id) === SELECTED_TICKET.id) || null;
          if (qObj) {
            const rel = WB.queries.filter(x => x.idQuery === qObj.idQuery);
            dashDossierLine = rel.find(x => x.id === ACTIVE_DOSSIER_PDF_LINE_ID) || qObj;
            dashDossierHtml = renderPaperDossierHtml({ kind:'query', queryObj:qObj, index: tkIdx >= 0 ? tkIdx : 0, total: filtered.length, containerId:'dashSplitPdf', canEdit:false });
          }
        } else if (SELECTED_TICKET.kind === 'Request') {
          const rObj = (WB.requests || []).find(r => r.id === SELECTED_TICKET.rawId || ('rq-' + r.id) === SELECTED_TICKET.id) || null;
          if (rObj) {
            const rel = (WB.requests || []).filter(x => x.idRequest === rObj.idRequest);
            dashDossierLine = rel.find(x => x.id === ACTIVE_DOSSIER_PDF_LINE_ID) || rObj;
            dashDossierHtml = renderPaperDossierHtml({ kind:'request', requestObj:rObj, index: tkIdx >= 0 ? tkIdx : 0, total: filtered.length, containerId:'dashSplitPdf', canEdit:false });
          }
        } else {
          const dObj = WB.drafts.find(d => d.id === SELECTED_TICKET.rawId || ('d-' + d.id) === SELECTED_TICKET.id) || null;
          if (dObj) {
            dashDossierHtml = renderPaperDossierHtml({ kind:'draft', draftObj:dObj, index: tkIdx >= 0 ? tkIdx : 0, total: filtered.length, containerId:'dashSplitPdf', canEdit:false });
          }
        }
      }

      const analyticalDims = [['company','1. Company'],['date','2. Date'],['status','3. Status'],['typeQuery','4. Type Query / Request'],['warning','5. Priority / Aging'],['draftImportant','6. Record Type / Important']];
      const useCards = VIEW_MODE === 'cards' && canView('ticket_cards');
      const showBasket = DASH_TAB === 'basket';
      const showViews = DASH_TAB === 'views';
      const showQueue = DASH_TAB === 'queue';
      const showModules = DASH_TAB === 'modules';
      const basketCount = (WB.basketFiles || []).filter(f => f.status !== 'assigned').length;
      const navScreens = ALL_SCREENS.filter(s => s.key !== 'dashboard' && canAccess(s.key));
      const themeVars =
        '--d-canvas:' + th.canvasBg + ';' +
        '--d-surface:' + th.surfaceBg + ';' +
        '--d-alt:' + th.surfaceAltBg + ';' +
        '--d-head-bg:' + th.headerBg + ';' +
        '--d-head-txt:' + th.headerText + ';' +
        '--d-text:' + th.textPrimary + ';' +
        '--d-muted:' + th.textMuted + ';' +
        '--d-border:' + th.borderColor + ';' +
        '--d-accent-bg:' + th.accentBg + ';' +
        '--d-accent-txt:' + th.accentText + ';' +
        '--d-radius:' + th.radiusPx + 'px;' +
        '--d-font:' + th.fontFamily + ';' +
        '--d-base-px:' + sz.basePx + 'px;' +
        '--d-kpi-px:' + sz.kpiValuePx + 'px;' +
        '--d-pad-px:' + sz.padPx + 'px;' +
        '--d-gap-px:' + sz.gapPx + 'px;' +
        '--d-row-py:' + sz.rowPyPx + 'px;';

      const mastheadHtml = (LAYOUT_STYLE === 'newspaper' || LAYOUT_STYLE === 'ledger') ? \`
        <div class="masthead-editorial d-surface">
          <div>
            <div style="font-size:10px;text-transform:uppercase;letter-spacing:0.12em;font-weight:700;color:var(--d-muted);">
              \${LAYOUT_STYLE === 'newspaper' ? 'FINANCE PRESS EDITION' : 'TRADITIONAL ACCOUNTING LEDGER'} · \${esc(WB.brandConfig.groupName || 'FinLedger Group')}
            </div>
            <strong style="font-size:15px;">\${esc(WB.brandConfig.companyName || 'FinLedger Treasury Desk')}</strong>
          </div>
          <div style="text-align:right;font-size:11px;color:var(--d-muted);" class="mono">
            \${esc(th.name)} · Size \${esc(sz.short)}
          </div>
        </div>
      \` : '';

      const ongletHtml = \`
        <div class="onglet-bar" style="justify-content:space-between;background:var(--d-surface);border-color:var(--d-border);padding:5px 8px;">
          <div style="display:flex;gap:4px;flex-wrap:wrap;align-items:center;">
            <button type="button" class="onglet-tab" style="background:\${DASH_TAB==='queue'?'var(--d-accent-bg)':'transparent'};color:\${DASH_TAB==='queue'?'var(--d-accent-txt)':'var(--d-text)'};" onclick="DASH_TAB='queue';renderActiveView(document.getElementById('viewContent'))">Ticket Queue (\${filtered.length})</button>
            <button type="button" class="onglet-tab" style="background:\${DASH_TAB==='basket'?'var(--d-accent-bg)':'transparent'};color:\${DASH_TAB==='basket'?'var(--d-accent-txt)':'var(--d-text)'};" onclick="DASH_TAB='basket';renderActiveView(document.getElementById('viewContent'))">Document Basket (\${basketCount})</button>
            \${canView('seven_views') ? '<button type="button" class="onglet-tab" style="background:' + (DASH_TAB==='views'?'var(--d-accent-bg)':'transparent') + ';color:' + (DASH_TAB==='views'?'var(--d-accent-txt)':'var(--d-text)') + ';" onclick="DASH_TAB=\\'views\\';renderActiveView(document.getElementById(\\'viewContent\\'))">Analytical Filter</button>' : ''}
            <button type="button" class="onglet-tab" style="background:\${DASH_TAB==='modules'?'var(--d-accent-bg)':'transparent'};color:\${DASH_TAB==='modules'?'var(--d-accent-txt)':'var(--d-text)'};" onclick="DASH_TAB='modules';renderActiveView(document.getElementById('viewContent'))">Modules (\${navScreens.length})</button>
          </div>
          <button type="button" class="btn-primary" style="background:#0f172a;font-size:11px;padding:5px 10px;" onclick="navTo('executive_analytics')">Executive Analytics &amp; Charts &rarr;</button>
        </div>
      \`;

      function renderDashQueueBodyHtml(rows) {
        if (useCards) {
          return '<div class="tickets-grid d-alt" style="gap:' + sz.gapPx + 'px;padding:' + sz.padPx + 'px;">' +
            (rows.length ? rows.map(t =>
              '<div class="t-card d-surface ' + (SELECTED_TICKET&&SELECTED_TICKET.id===t.id?'sel':'') + '" onclick="selectDashTicket(\\'' + esc(t.id) + '\\')">' +
                '<div>' +
                  '<div class="t-head ' + (t.slaLevel==='critical'?'crit':t.slaLevel==='warning'?'warn':t.kind==='Draft'?'draft':t.kind==='Request'?'req':'') + '" style="' + ((t.slaLevel!=='critical'&&t.slaLevel!=='warning'&&t.kind==='Query')?'background:var(--d-head-bg);color:var(--d-head-txt);':'') + '">' +
                    '<div><div style="font-size:10px;opacity:0.85;">' + esc(t.kind) + ' · ' + esc(t.comp) + (t.imp?' · IMPORTANT':'') + '</div><strong class="mono">' + esc(t.ref) + '</strong></div>' +
                    '<div style="text-align:right;"><strong class="mono" style="color:#fde047;">' + t.age + 'd</strong><div style="font-size:10px;">' + esc(t.stat) + '</div></div>' +
                  '</div>' +
                  '<div class="t-body">' +
                    '<div><div style="font-size:10px;color:var(--d-muted);">Supplier</div><strong>' + esc(t.supp) + '</strong></div>' +
                    '<div class="t-metrics" style="border-color:var(--d-border);">' +
                      '<div><div style="font-size:10px;color:var(--d-muted);">Invoice</div><span class="mono">' + esc(t.inv) + '</span></div>' +
                      '<div><div style="font-size:10px;color:var(--d-muted);">Amount</div><strong class="mono">' + (t.amt!==null?t.amt.toFixed(2):'Draft') + '</strong></div>' +
                      '<div><div style="font-size:10px;color:var(--d-muted);">Diff</div><strong class="mono" style="color:' + (th.isDark?'#f87171':'#b91c1c') + ';">' + (t.diff!==null?t.diff.toFixed(2):'—') + '</strong></div>' +
                    '</div>' +
                    '<div><span style="color:var(--d-muted);">Resp:</span> <strong>' + esc(t.resp) + '</strong> · <span class="mono">' + esc(t.job) + '</span></div>' +
                    '<div class="d-alt" style="border:1px solid var(--d-border);padding:4px 6px;border-radius:4px;"><strong>Comment:</strong> ' + esc(t.comment || '—') + '</div>' +
                  '</div>' +
                '</div>' +
                '<div class="t-foot d-alt" style="border-color:var(--d-border);display:flex;justify-content:space-between;align-items:center;gap:6px;"><span class="mono" style="color:var(--d-muted);">' + esc(t.date.slice(0,16)) + '</span><div style="display:flex;gap:6px;align-items:center;"><button type="button" class="btn-primary" style="padding:2px 7px;font-size:10px;background:#0078d4;" onclick="event.stopPropagation();openOutlookContactModal(\\'' + esc(t.kind) + '\\',\\'' + esc(t.ref) + '\\')">Contact</button><button class="link-btn" style="color:' + (th.isDark?'#60a5fa':'var(--blue-700)') + ';" onclick="event.stopPropagation();openPdfModal(\\'' + esc(t.ref) + '\\',\\'' + esc(t.pdf) + '\\',\\'' + esc(t.pdfId||'') + '\\',\\'' + esc(t.rawId||'') + '\\')">Open PDF</button></div></div>' +
              '</div>'
            ).join('') : '<div style="padding:24px;color:var(--d-muted);">No matching tickets.</div>') +
          '</div>';
        }
        return '<div class="table-scroll"><table>' +
          '<thead><tr class="d-head"><th style="width:6%;padding:' + sz.rowPyPx + 'px 6px;">Type</th><th style="width:12%;padding:' + sz.rowPyPx + 'px 6px;">Ticket / RefAZ</th><th style="width:5%;padding:' + sz.rowPyPx + 'px 6px;">Co.</th><th style="width:15%;padding:' + sz.rowPyPx + 'px 6px;">Supplier</th><th style="width:9%;padding:' + sz.rowPyPx + 'px 6px;">Invoice</th><th class="num" style="width:7%;padding:' + sz.rowPyPx + 'px 6px;">Amount</th><th class="num" style="width:6%;padding:' + sz.rowPyPx + 'px 6px;">Diff</th><th style="width:10%;padding:' + sz.rowPyPx + 'px 6px;">Responsable</th><th style="width:10%;padding:' + sz.rowPyPx + 'px 6px;">Comment</th><th style="width:4%;padding:' + sz.rowPyPx + 'px 6px;">Age</th><th style="width:6%;padding:' + sz.rowPyPx + 'px 6px;">Status</th><th style="width:4%;padding:' + sz.rowPyPx + 'px 6px;">PDF</th><th style="width:6%;padding:' + sz.rowPyPx + 'px 6px;">Outlook</th></tr></thead>' +
          '<tbody>' +
            (rows.length ? rows.map(t =>
              '<tr class="' + slaRowCls(t.slaLevel, SELECTED_TICKET && SELECTED_TICKET.id === t.id) + '" onclick="selectDashTicket(\\'' + esc(t.id) + '\\')">' +
                '<td style="padding:' + sz.rowPyPx + 'px 6px;"><strong>' + esc(t.kind) + '</strong></td>' +
                '<td class="mono" style="padding:' + sz.rowPyPx + 'px 6px;color:' + (th.isDark?'#60a5fa':'var(--blue-800)') + ';font-weight:700;">' + esc(t.ref) + '</td>' +
                '<td class="mono" style="padding:' + sz.rowPyPx + 'px 6px;">' + esc(t.comp) + '</td>' +
                '<td style="padding:' + sz.rowPyPx + 'px 6px;">' + esc(t.supp) + '</td>' +
                '<td class="mono" style="padding:' + sz.rowPyPx + 'px 6px;">' + esc(t.inv) + '</td>' +
                '<td class="num" style="padding:' + sz.rowPyPx + 'px 6px;">' + (t.amt!==null?t.amt.toFixed(2):'—') + '</td>' +
                '<td class="num" style="padding:' + sz.rowPyPx + 'px 6px;color:' + (th.isDark?'#f87171':'#b91c1c') + ';font-weight:700;">' + (t.diff!==null?t.diff.toFixed(2):'—') + '</td>' +
                '<td style="padding:' + sz.rowPyPx + 'px 6px;">' + esc(t.resp) + '</td>' +
                '<td style="padding:' + sz.rowPyPx + 'px 6px;">' + esc(t.comment || '—') + '</td>' +
                '<td class="mono ' + slaTxtCls(t.slaLevel) + '" style="padding:' + sz.rowPyPx + 'px 6px;">' + t.age + 'd</td>' +
                '<td style="padding:' + sz.rowPyPx + 'px 6px;"><strong>' + esc(t.stat) + '</strong></td>' +
                '<td style="padding:' + sz.rowPyPx + 'px 6px;" onclick="event.stopPropagation();openPdfModal(\\'' + esc(t.ref) + '\\',\\'' + esc(t.pdf) + '\\',\\'' + esc(t.pdfId||'') + '\\',\\'' + esc(t.rawId||'') + '\\')"><button class="link-btn" style="color:' + (th.isDark?'#60a5fa':'var(--blue-700)') + ';">PDF</button></td>' +
                '<td style="padding:' + sz.rowPyPx + 'px 6px;" onclick="event.stopPropagation();openOutlookContactModal(\\'' + esc(t.kind) + '\\',\\'' + esc(t.ref) + '\\')"><button type="button" class="btn-primary" style="padding:2px 7px;font-size:10px;background:#0078d4;">Contact</button></td>' +
              '</tr>'
            ).join('') : '<tr><td colspan="13" style="text-align:center;padding:24px;color:var(--d-muted);">No matching tickets.</td></tr>') +
          '</tbody></table></div>';
      }

      el.innerHTML = \`
        <div id="dashThemed" class="dash-themed \${th.isDark ? 'is-dark' : ''}" style="\${themeVars}">
          \${mastheadHtml}

          <div class="kpis">\${kpis.map(k => '<button class="kpi" onclick="navTo(\\'' + k[2] + '\\')"><div class="kl">' + esc(k[0]) + '</div><div class="kv">' + k[1] + '</div></button>').join('')}</div>

          \${ongletHtml}

          \${showBasket ? renderBasketPanelHtml() : ''}

          \${(canView('seven_views') && showViews) ? \`
            <div class="panel d-surface" style="margin-bottom:0;">
              <div class="panel-head d-head" style="padding:8px 12px;flex-wrap:wrap;gap:8px;">
                <h3 style="font-size:12px;">Analytical Breakdown · Quick Filter</h3>
                <div style="display:flex;gap:8px;flex-wrap:wrap;align-items:center;">
                  <select aria-label="Breakdown dimension" style="min-width:170px;font-weight:700;padding:4px 8px;font-size:11px;border-radius:5px;" onchange="setDashDim(this.value)">
                    \${analyticalDims.map(d => '<option value="' + d[0] + '" ' + (ACTIVE_DIM===d[0]?'selected':'') + '>' + esc(d[1]) + '</option>').join('')}
                  </select>
                  <select aria-label="Breakdown value" style="min-width:210px;padding:4px 8px;font-size:11px;border-radius:5px;" onchange="SELECTED_VIEW_ITEM=this.value;scheduleAutoSaveHtml();renderActiveView(document.getElementById('viewContent'))">
                    <option value="">All Values (\${buckets.length})</option>
                    \${buckets.map(b => '<option value="' + esc(b.label) + '" ' + (SELECTED_VIEW_ITEM===b.label?'selected':'') + '>' + esc(b.label) + ' (' + b.count + ')</option>').join('')}
                  </select>
                  \${SELECTED_VIEW_ITEM ? '<button type="button" class="btn-light" style="padding:3px 8px;font-size:11px;" onclick="SELECTED_VIEW_ITEM=\\'\\';scheduleAutoSaveHtml();renderActiveView(document.getElementById(\\'viewContent\\'))">Clear</button>' : ''}
                </div>
              </div>
              \${selBucket ? '<div class="bold-summary d-head"><div>Item: ' + esc(selBucket.label) + '</div><div>Tickets: ' + selBucket.count + '</div><div>Amount: ' + selBucket.amt.toFixed(2) + '</div><div>Diff: ' + selBucket.diff.toFixed(2) + '</div><div>Urgent: ' + selBucket.crit + '</div></div>' : ''}
            </div>
          \` : ''}

          \${showQueue ? \`
            <div class="panel d-surface" style="margin-bottom:0;">
              <div class="panel-head d-head">
                <div><h3>Operations Ticket Queue (<span id="dashQueueCount">\${filtered.length}</span>)</h3><p>Ticket Cards View · Click any item to inspect its Identification Dossier &amp; PDF (&larr;/&rarr; Swipe)</p></div>
                <div style="display:flex;gap:5px;flex-wrap:wrap;">
                  \${(SELECTED_TICKET || SELECTED_VIEW_ITEM) ? '<button type="button" class="btn-light" onclick="SELECTED_TICKET=null;SELECTED_VIEW_ITEM=\\'\\';saveUiState();render();">Clear Selection</button>' : ''}
                  \${canView('ticket_cards') ? '<button class="' + (useCards?'btn-primary':'btn-dark') + '" style="' + (useCards?'background:var(--d-accent-bg);color:var(--d-accent-txt);':'') + '" onclick="setDashViewMode(\\'cards\\')">Ticket Cards</button>' : ''}
                  \${canView('table_grid') ? '<button class="' + (!useCards?'btn-primary':'btn-dark') + '" style="' + (!useCards?'background:var(--d-accent-bg);color:var(--d-accent-txt);':'') + '" onclick="setDashViewMode(\\'table\\')">Table View</button>' : ''}
                  \${exportBtns('TicketQueue', 'Operations Ticket Queue', ['Type','Ref','Date','Co.','Supplier','Invoice','Amount','Diff','Resp.','Type Query / Request','Comment','Age','Status'], queueRows)}
                </div>
              </div>
              <div class="toolbar d-alt">
                <input id="tkQ" placeholder="Search all words, Ref, Invoice, Comment..." value="\${esc(TICKET_FILTERS.q)}" />
                <select id="tkDP"><option value="ALL">Date: All</option><option value="today" \${TICKET_FILTERS.datePreset==='today'?'selected':''}>Today (0d)</option><option value="3d" \${TICKET_FILTERS.datePreset==='3d'?'selected':''}>Last 3d</option><option value="7d" \${TICKET_FILTERS.datePreset==='7d'?'selected':''}>Last 7d</option><option value="14d" \${TICKET_FILTERS.datePreset==='14d'?'selected':''}>Last 14d</option><option value="old" \${TICKET_FILTERS.datePreset==='old'?'selected':''}>Over 14d</option></select>
                <input id="tkDate" type="date" value="\${esc(TICKET_FILTERS.exactDate)}" />
                <select id="tkComp"><option value="">All Companies</option>\${WB.companies.map(c=>'<option '+(TICKET_FILTERS.company===c.company?'selected':'')+'>'+esc(c.company)+'</option>').join('')}</select>
                <select id="tkAmt"><option value="ALL">Amount: All</option><option value="500" \${TICKET_FILTERS.minAmount==='500'?'selected':''}>Amount ≥ 500</option><option value="2000" \${TICKET_FILTERS.minAmount==='2000'?'selected':''}>Amount ≥ 2000</option><option value="5000" \${TICKET_FILTERS.minAmount==='5000'?'selected':''}>Amount ≥ 5000</option></select>
                <div style="min-width:210px;">\${renderSuppAzSelectHtml('dash', 'tkSupp', WB.suppliers, TICKET_FILTERS.supplier, { allLabel: 'All Suppliers' })}</div>
                <select id="tkStat"><option value="">All Statuses</option>\${WB.statuses.map(s=>'<option '+(TICKET_FILTERS.status===s.typeStatut?'selected':'')+'>'+esc(s.typeStatut)+'</option>').join('')}</select>
                <select id="tkTQ"><option value="">All Query / Request Types</option><option value="Draft Pre-Posting" \${TICKET_FILTERS.typeQuery==='Draft Pre-Posting'?'selected':''}>Draft Pre-Posting</option>\${WB.queryTypes.map(qt=>'<option '+(TICKET_FILTERS.typeQuery===qt.typeQuery?'selected':'')+'>'+esc(qt.typeQuery)+'</option>').join('')}</select>
                <select id="tkSla"><option value="ALL">Priority / Aging: All</option><option value="critical" \${TICKET_FILTERS.sla==='critical'?'selected':''}>Urgent / Overdue</option><option value="warning" \${TICKET_FILTERS.sla==='warning'?'selected':''}>Watchlist</option><option value="normal" \${TICKET_FILTERS.sla==='normal'?'selected':''}>On Track</option><option value="closed" \${TICKET_FILTERS.sla==='closed'?'selected':''}>Closed</option></select>
                <select id="tkImp"><option value="ALL">Record Type: All</option><option value="Important" \${TICKET_FILTERS.draftImportant==='Important'?'selected':''}>Important Priority</option><option value="Draft" \${TICKET_FILTERS.draftImportant==='Draft'?'selected':''}>Draft Only</option><option value="Query" \${TICKET_FILTERS.draftImportant==='Query'?'selected':''}>Query Only</option><option value="Request" \${TICKET_FILTERS.draftImportant==='Request'?'selected':''}>Request Only</option></select>
                <button class="btn-light" onclick="resetTk()">Reset All</button>
              </div>
              <div id="dashQueueResults">\${renderDashQueueBodyHtml(filtered)}</div>
            </div>
          \` : ''}

          \${showModules ? \`
            <section>
              <h3 style="margin:0 0 8px;font-size:13px;">Authorized Application Modules</h3>
              <div class="mod-grid">
                \${navScreens.map(s => '<button type="button" class="d-surface mod-card" onclick="navTo(\\'' + s.key + '\\')"><div style="min-width:0;"><strong style="display:block;font-size:12px;">' + esc(s.label) + '</strong><span class="mono" style="font-size:10px;color:var(--d-muted);">' + esc(s.table || s.sheet) + '</span></div><span style="color:var(--d-muted);">&rarr;</span></button>').join('')}
              </div>
            </section>
          \` : ''}

          \${dashDossierHtml}
        </div>
      \`;
      window._dashTickets = allTickets;
      window.refreshDashQueueOnly = () => {
        const nextRows = getFilteredDashTickets(allTickets);
        window._dashFilteredTickets = nextRows;
        const qr = document.getElementById('dashQueueResults');
        const qc = document.getElementById('dashQueueCount');
        if (qr) qr.innerHTML = renderDashQueueBodyHtml(nextRows);
        if (qc) qc.textContent = String(nextRows.length);
        if (window._exportRegistry && window._exportRegistry['TicketQueue']) {
          window._exportRegistry['TicketQueue'].rows = nextRows.map(t => [t.kind, t.ref, t.date, t.comp, t.supp, t.inv, t.amt!==null?t.amt:'', t.diff!==null?t.diff:'', t.resp, t.typeQ, t.comment, t.age, t.stat]);
        }
      };
      if (SELECTED_TICKET && canView('pdf_split')) {
        if (dashDossierLine) {
          renderInlinePdfInto('dashSplitPdf', dashDossierLine.idQuery || dashDossierLine.idRequest, dashDossierLine.browseLinkPdf, dashDossierLine.pdfId, dashDossierLine.id);
        } else {
          renderInlinePdfInto('dashSplitPdf', SELECTED_TICKET.ref, SELECTED_TICKET.pdf, SELECTED_TICKET.pdfId, SELECTED_TICKET.rawId);
        }
      }
      const bindEl = (id, fn) => { const n = document.getElementById(id); if (n) return (n.onchange = fn); };
      const tkQ = document.getElementById('tkQ'); if (tkQ) tkQ.oninput = (e) => { TICKET_FILTERS.q = e.target.value; window.refreshDashQueueOnly(); };
      bindEl('tkDP', (e) => { TICKET_FILTERS.datePreset = e.target.value; window.refreshDashQueueOnly(); });
      bindEl('tkDate', (e) => { TICKET_FILTERS.exactDate = e.target.value; window.refreshDashQueueOnly(); });
      bindEl('tkComp', (e) => { TICKET_FILTERS.company = e.target.value; window.refreshDashQueueOnly(); });
      bindEl('tkAmt', (e) => { TICKET_FILTERS.minAmount = e.target.value; window.refreshDashQueueOnly(); });
      bindEl('tkSupp', (e) => { TICKET_FILTERS.supplier = e.target.value; window.refreshDashQueueOnly(); });
      bindEl('tkStat', (e) => { TICKET_FILTERS.status = e.target.value; window.refreshDashQueueOnly(); });
      bindEl('tkTQ', (e) => { TICKET_FILTERS.typeQuery = e.target.value; window.refreshDashQueueOnly(); });
      bindEl('tkSla', (e) => { TICKET_FILTERS.sla = e.target.value; window.refreshDashQueueOnly(); });
      bindEl('tkImp', (e) => { TICKET_FILTERS.draftImportant = e.target.value; window.refreshDashQueueOnly(); });
    }
    window.toggleThemeMenu = () => { THEME_MENU_OPEN = !THEME_MENU_OPEN; render(); };
    window.setDashTheme = (id) => { const p = THEMES_30.find(t=>t.id===id)||THEMES_30[0]; THEME_ID=p.id; SIZE_SCALE=p.defaultSize; LAYOUT_STYLE=p.defaultLayout; THEME_MENU_OPEN=false; THEME_SEARCH=''; scheduleAutoSaveHtml(); render(); };
    window.setDashSize = (s) => { SIZE_SCALE=s; scheduleAutoSaveHtml(); render(); };
    window.setDashLayout = (l) => { LAYOUT_STYLE=l; scheduleAutoSaveHtml(); render(); };
    window.setOngletTab = (t) => { ONGLET_TAB=t; renderActiveView(document.getElementById('viewContent')); };
    window.setDashDim = (d) => { ACTIVE_DIM = d; SELECTED_VIEW_ITEM = ''; scheduleAutoSaveHtml(); renderActiveView(document.getElementById('viewContent')); };
    window.setDashViewMode = (m) => { VIEW_MODE = m; scheduleAutoSaveHtml(); renderActiveView(document.getElementById('viewContent')); };
    window.toggleViewItem = (lbl) => { SELECTED_VIEW_ITEM = SELECTED_VIEW_ITEM === lbl ? '' : lbl; scheduleAutoSaveHtml(); renderActiveView(document.getElementById('viewContent')); };
    window.selectDashTicket = (id) => {
      if (hasSelText()) return;
      const t = (window._dashTickets || []).find(x => x.id === id) || null;
      if (!t) return;
      ACTIVE_DOSSIER_PDF_LINE_ID = '';
      STACK_ALL_PDFS = true;
      // Open ticket dossier in a floating modal view (view flottant) directly over the Dashboard
      window.openTotalViewModal({
        kind: t.kind,
        recId: t.rawId,
        title: t.ref,
        sub: t.comp + ' · ' + t.supp + ' · ' + t.inv + ' · ' + t.stat,
        screen: t.kind === 'Query' ? 'query_followup' : t.kind === 'Request' ? 'request_followup' : 'draft',
        pdf: t.pdf,
        pdfId: t.pdfId
      });
    };
    window.resetTk = () => { SELECTED_VIEW_ITEM = ''; TICKET_FILTERS = { datePreset: 'ALL', exactDate: '', company: '', minAmount: 'ALL', supplier: '', status: '', q: '', typeQuery: '', sla: 'ALL', draftImportant: 'ALL' }; scheduleAutoSaveHtml(); render(); };

    window.dashChartFilter = (dim, val) => {
      TICKET_FILTERS = { datePreset: 'ALL', exactDate: '', company: '', minAmount: 'ALL', supplier: '', status: '', q: '', typeQuery: '', sla: 'ALL', draftImportant: 'ALL' };
      SELECTED_VIEW_ITEM = '';
      if (dim === 'status') TICKET_FILTERS.status = val;
      else if (dim === 'company') TICKET_FILTERS.company = val;
      else if (dim === 'supplier') TICKET_FILTERS.supplier = val;
      else if (dim === 'resp') TICKET_FILTERS.q = val;
      else if (dim === 'typeQuery') TICKET_FILTERS.typeQuery = val;
      else if (dim === 'kind') TICKET_FILTERS.draftImportant = val;
      DASH_TAB = 'queue';
      ACTIVE_SCREEN = 'dashboard';
      render();
    };

    function renderExecutiveAnalytics(el) {
      const allTickets = [
        ...(WB.queries || []).map(q => {
          const ag = getQuerySla(q.dateHourQuery, q.statut);
          return { id:'q-'+q.id, kind:'Query', comp:q.company, supp:q.supplier, resp:q.responsable, typeQ:q.typeQuery, stat:q.statut, amt:Number(q.amount)||0, age:ag.days };
        }),
        ...(WB.requests || []).map(r => {
          const ag = getQuerySla(r.dateHourRequest, r.statut);
          return { id:'rq-'+r.id, kind:'Request', comp:r.company, supp:r.supplier, resp:r.responsable, typeQ:r.typeRequest, stat:r.statut, amt:Number(r.amount)||0, age:ag.days };
        }),
        ...(WB.drafts || []).map(d => {
          const ag = getDraftSla(d.createdAt);
          return { id:'d-'+d.id, kind:'Draft', comp:d.company, supp:d.supplier, resp:d.createdBy, typeQ:'Draft Pre-Posting', stat:d.statut||'New', amt:Number(d.amount)||0, age:ag.days };
        })
      ];
      el.innerHTML = '<div style="display:flex;flex-direction:column;gap:12px;">' +
        '<div style="background:#fff;border:1px solid #cbd5e1;border-radius:8px;padding:10px 14px;display:flex;justify-content:space-between;align-items:center;flex-wrap:wrap;gap:8px;">' +
          '<div><strong style="font-size:14px;color:#0f172a;">Executive Analytics &amp; Category Statistics</strong><div style="font-size:11px;color:#64748b;">Click any chart segment, bar, or category item to jump to the filtered Ticket Queue.</div></div>' +
          '<button type="button" class="btn-primary" style="background:#0f172a;" onclick="navTo(\\'dashboard\\')">&larr; Back to Ticket Queue</button>' +
        '</div>' +
        renderDashboardChartsHtml(allTickets) +
      '</div>';
    }

    window.swipeStatStrip = (dir) => {
      const box = document.getElementById('dashSwipeStrip');
      if (box) box.scrollBy({ left: dir * 320, behavior: 'smooth' });
    };

    function renderDashboardChartsHtml(allTickets) {
      const palette = ['#1d4ed8','#059669','#d97706','#7c3aed','#dc2626','#0284c7','#475569','#be185d'];
      const total = allTickets.length || 1;
      const tally = (fn, limit) => {
        const m = {};
        allTickets.forEach(t => {
          const k = fn(t) || 'Unspecified';
          if (!m[k]) m[k] = { label: k, count: 0, amt: 0, out: 0, res: 0 };
          m[k].count++;
          m[k].amt += (t.amt || 0);
          if (isResolvedStatJs(t.stat)) m[k].res++; else m[k].out++;
        });
        return Object.values(m).sort((a, b) => b.count - a.count).slice(0, limit || 8);
      };

      const byStatus = tally(t => t.stat, 8);
      const byCompany = tally(t => t.comp, 6);
      const bySupplier = tally(t => t.supp, 7);
      const byResp = tally(t => t.resp, 7);
      const byType = tally(t => t.typeQ, 7);
      const byKind = tally(t => t.kind, 4);
      const aging = [
        { label: '0–3 days', count: 0, amt: 0, color: '#059669' },
        { label: '4–7 days', count: 0, amt: 0, color: '#0284c7' },
        { label: '8–14 days', count: 0, amt: 0, color: '#d97706' },
        { label: '15–30 days', count: 0, amt: 0, color: '#ea580c' },
        { label: '30+ days', count: 0, amt: 0, color: '#dc2626' }
      ];
      allTickets.forEach(t => {
        const idx = t.age <= 3 ? 0 : t.age <= 7 ? 1 : t.age <= 14 ? 2 : t.age <= 30 ? 3 : 4;
        aging[idx].count++; aging[idx].amt += (t.amt || 0);
      });

      const resolvedCnt = allTickets.filter(t => isResolvedStatJs(t.stat)).length;
      const outCnt = allTickets.length - resolvedCnt;

      // SVG Donut
      const circ = 2 * Math.PI * 44;
      let acc = 0;
      const donutSegs = byStatus.map((s, i) => {
        const len = (s.count / total) * circ;
        const off = -acc; acc += len;
        return '<circle cx="60" cy="60" r="44" fill="none" stroke="' + palette[i % palette.length] + '" stroke-width="18" stroke-dasharray="' + len.toFixed(1) + ' ' + circ.toFixed(1) + '" stroke-dashoffset="' + off.toFixed(1) + '" style="cursor:pointer;" onclick="dashChartFilter(\\'status\\',\\'' + esc(s.label) + '\\')" />';
      }).join('');

      const maxCo = Math.max(1, ...byCompany.map(c => c.count));
      const maxAge = Math.max(1, ...aging.map(a => a.count));

      const slides = [
        { title: 'By Status', dim: 'status', rows: byStatus },
        { title: 'By Company', dim: 'company', rows: byCompany },
        { title: 'Top Suppliers', dim: 'supplier', rows: bySupplier },
        { title: 'By Responsable', dim: 'resp', rows: byResp },
        { title: 'By Concern / Type', dim: 'typeQuery', rows: byType },
        { title: 'By Aging / SLA', dim: '', rows: aging },
        { title: 'By Module', dim: 'kind', rows: byKind }
      ];

      return '<section class="panel d-surface" style="margin-bottom:0;overflow:hidden;">' +
        '<div class="panel-head d-head" style="padding:7px 12px;">' +
          '<h3 style="font-size:12px;">Executive Analytics · Charts, Diagrams &amp; Swipeable Categories (' + allTickets.length + ' tickets · ' + outCnt + ' Outstanding · ' + resolvedCnt + ' Resolved)</h3>' +
          '<div style="display:flex;gap:4px;">' +
            '<button type="button" class="btn-dark" style="padding:2px 8px;font-size:10px;" onclick="swipeStatStrip(-1)">&larr; Swipe</button>' +
            '<button type="button" class="btn-dark" style="padding:2px 8px;font-size:10px;" onclick="swipeStatStrip(1)">Next &rarr;</button>' +
          '</div>' +
        '</div>' +
        '<div style="padding:10px;display:grid;grid-template-columns:repeat(auto-fit,minmax(250px,1fr));gap:10px;border-bottom:1px solid #e2e8f0;background:#f8fafc;">' +
          '<div style="background:#fff;border:1px solid #e2e8f0;border-radius:8px;padding:10px;display:flex;align-items:center;gap:12px;">' +
            '<svg width="110" height="110" viewBox="0 0 120 120" style="transform:rotate(-90deg);flex-shrink:0;">' +
              '<circle cx="60" cy="60" r="44" fill="none" stroke="#e2e8f0" stroke-width="18" />' +
              donutSegs +
              '<text x="60" y="62" text-anchor="middle" transform="rotate(90 60 60)" font-size="18" font-weight="800" fill="#0f172a">' + allTickets.length + '</text>' +
              '<text x="60" y="75" text-anchor="middle" transform="rotate(90 60 60)" font-size="8" font-weight="700" fill="#64748b">TOTAL</text>' +
            '</svg>' +
            '<div style="min-width:0;flex:1;font-size:10px;display:flex;flex-direction:column;gap:3px;">' +
              '<strong style="font-size:11px;color:#0f172a;margin-bottom:2px;">Status Donut</strong>' +
              byStatus.slice(0, 5).map((s, i) =>
                '<div style="display:flex;justify-content:space-between;align-items:center;gap:4px;cursor:pointer;" onclick="dashChartFilter(\\'status\\',\\'' + esc(s.label) + '\\')">' +
                  '<span style="display:flex;align-items:center;gap:4px;overflow:hidden;text-overflow:ellipsis;white-space:nowrap;"><span style="width:7px;height:7px;border-radius:2px;background:' + palette[i % palette.length] + ';flex-shrink:0;"></span>' + esc(s.label) + '</span>' +
                  '<strong class="mono">' + s.count + '</strong>' +
                '</div>'
              ).join('') +
            '</div>' +
          '</div>' +
          '<div style="background:#fff;border:1px solid #e2e8f0;border-radius:8px;padding:10px;display:flex;flex-direction:column;gap:5px;">' +
            '<strong style="font-size:11px;color:#0f172a;">Outstanding vs Resolved by Company</strong>' +
            byCompany.map(c => {
              const outPct = Math.round((c.out / maxCo) * 100);
              const resPct = Math.round((c.res / maxCo) * 100);
              return '<div style="cursor:pointer;font-size:10px;" onclick="dashChartFilter(\\'company\\',\\'' + esc(c.label) + '\\')">' +
                '<div style="display:flex;justify-content:space-between;"><strong>' + esc(c.label) + '</strong><span class="mono">' + c.out + ' out · ' + c.res + ' res</span></div>' +
                '<div style="display:flex;height:7px;background:#e2e8f0;border-radius:4px;overflow:hidden;margin-top:2px;">' +
                  '<div style="width:' + outPct + '%;background:#d97706;"></div>' +
                  '<div style="width:' + resPct + '%;background:#059669;"></div>' +
                '</div>' +
              '</div>';
            }).join('') +
          '</div>' +
          '<div style="background:#fff;border:1px solid #e2e8f0;border-radius:8px;padding:10px;display:flex;flex-direction:column;gap:6px;">' +
            '<strong style="font-size:11px;color:#0f172a;">Aging / SLA Duration Histogram</strong>' +
            '<div style="display:flex;align-items:flex-end;justify-content:space-between;gap:6px;height:80px;padding-top:8px;">' +
              aging.map(a =>
                '<div style="flex:1;display:flex;flex-direction:column;align-items:center;gap:3px;height:100%;justify-content:flex-end;">' +
                  '<span class="mono" style="font-size:9px;font-weight:700;color:#0f172a;">' + a.count + '</span>' +
                  '<div style="width:100%;height:' + Math.max(4, Math.round((a.count / maxAge) * 52)) + 'px;background:' + a.color + ';border-radius:3px 3px 0 0;"></div>' +
                  '<span style="font-size:8px;color:#64748b;white-space:nowrap;">' + esc(a.label.replace(' days','d')) + '</span>' +
                '</div>'
              ).join('') +
            '</div>' +
          '</div>' +
        '</div>' +
        '<div id="dashSwipeStrip" style="display:flex;gap:10px;overflow-x:auto;scroll-snap-type:x mandatory;padding:10px;">' +
          slides.map(sl =>
            '<div style="min-width:255px;max-width:275px;scroll-snap-align:start;background:#fff;border:1px solid #cbd5e1;border-radius:8px;padding:9px;flex-shrink:0;font-size:10px;">' +
              '<div style="font-weight:800;font-size:11px;color:#0f172a;margin-bottom:6px;padding-bottom:4px;border-bottom:1px solid #e2e8f0;display:flex;justify-content:space-between;"><span>' + esc(sl.title) + '</span><span style="color:#64748b;font-weight:600;">' + sl.rows.length + '</span></div>' +
              sl.rows.map((r, idx) => {
                const pct = Math.round((r.count / total) * 100);
                const col = r.color || palette[idx % palette.length];
                const clickAttr = sl.dim ? ' style="margin-bottom:5px;cursor:pointer;" onclick="dashChartFilter(\\'' + esc(sl.dim) + '\\',\\'' + esc(r.label) + '\\')"' : ' style="margin-bottom:5px;"';
                return '<div' + clickAttr + '>' +
                  '<div style="display:flex;justify-content:space-between;gap:6px;"><span style="overflow:hidden;text-overflow:ellipsis;white-space:nowrap;font-weight:600;">' + esc(r.label) + '</span><span class="mono" style="flex-shrink:0;">' + r.count + ' (' + pct + '%)</span></div>' +
                  '<div style="height:4px;background:#f1f5f9;border-radius:3px;overflow:hidden;margin-top:2px;"><div style="width:' + Math.max(2, pct) + '%;height:100%;background:' + col + ';"></div></div>' +
                '</div>';
              }).join('') +
            '</div>'
          ).join('') +
        '</div>' +
      '</section>';
    }

    function renderDraft(el) {
      let pendingPdf = { pdfId: '', fileName: '', path: '' };
      const hq = String(HDR_SEARCH || '').trim().toLowerCase();
      const dq = String(DRAFT_FILTERS.q || '').trim().toLowerCase();
      const filteredDrafts = (WB.drafts || []).filter(d => {
        if (DRAFT_FILTERS.company && d.company !== DRAFT_FILTERS.company) return false;
        if (DRAFT_FILTERS.supplier && d.supplier !== DRAFT_FILTERS.supplier) return false;
        if (DRAFT_FILTERS.status && (d.statut || 'New') !== DRAFT_FILTERS.status) return false;
        const hay = (d.company + ' ' + d.supplier + ' ' + d.invoiceCreditNo + ' ' + d.refAZ + ' ' + (d.jobNumber||'') + ' ' + (d.comment||'') + ' ' + (d.statut||'New') + ' ' + d.createdBy).toLowerCase();
        if (hq && !hay.includes(hq)) return false;
        if (dq && !hay.includes(dq)) return false;
        return true;
      });
      window._draftFilteredRows = filteredDrafts;
      if (!SELECTED_DRAFT && filteredDrafts.length) SELECTED_DRAFT = filteredDrafts[0];
      if (SELECTED_DRAFT && !filteredDrafts.some(d => d.id === SELECTED_DRAFT.id)) SELECTED_DRAFT = filteredDrafts[0] || null;
      const drIdx = SELECTED_DRAFT ? filteredDrafts.findIndex(d => d.id === SELECTED_DRAFT.id) : -1;
      const isAdm = Boolean(CURRENT_USER && CURRENT_USER.role === 'admin');
      const dRule = resolveScenarioRuleJs('Draft Pre-Posting', 'Draft');
      const bottomDossierHtml = (SELECTED_DRAFT && canView('pdf_split'))
        ? renderPaperDossierHtml({ kind:'draft', draftObj:SELECTED_DRAFT, index: drIdx >= 0 ? drIdx : 0, total: filteredDrafts.length, containerId:'draftSplitPdf', canEdit:true })
        : '';
      const dRows = filteredDrafts.map(d => [d.company, d.supplier, d.invoiceCreditNo, d.refAZ, d.jobNumber||'', d.amount!==undefined&&d.amount!==''?d.amount:'', d.statut||'New', getDraftSla(d.createdAt).days, d.directLink, d.createdBy, d.comment||'']);
      el.innerHTML = \`
        <form id="draftForm" class="panel">
          <div class="panel-head"><div><h3>Register Draft Invoice (tblDraft)</h3><p>Company cascades Suppliers · Duplicate prevention by RefAZ &amp; Invoice/Supplier · Scenario Matrix controls Draft fields</p></div><div style="display:flex;gap:6px;"><button type="button" class="btn-dark" onclick="returnToDashboard()">&larr; Return to Dashboard</button><button type="submit" class="btn-primary">Save Draft</button></div></div>
          <div style="padding:14px;">
            <div id="draftMsg"></div>
            <div class="grid-4" style="margin-bottom:10px;">
              <div class="field"><label>Company *</label><select id="dComp" required><option value="">Select Company...</option>\${WB.companies.map(c=>'<option value="'+esc(c.company)+'">'+esc(c.company)+'</option>').join('')}</select></div>
              <div class="field"><label>Supplier (Related to Co. · A–Z) *</label>\${renderSuppAzSelectHtml('draft', 'dSupp', [], '', { disabled: true, required: true, emptyLabel: 'Select Company first...' })}</div>
              \${dRule.nInvoice === 'hidden' ? '' : '<div class="field"><label>N° Invoice/Credit ' + (dRule.nInvoice==='required'?'*':'(Optional)') + '</label><input id="dInv" ' + (dRule.nInvoice==='required'?'required':'') + ' /></div>'}
              <div class="field"><label>RefAZ (Unique) *</label><input id="dRef" required /></div>
              \${dRule.amount === 'hidden' ? '' : '<div class="field"><label>Amount ' + (dRule.amount==='required'?'*':'(Optional)') + '</label><input id="dAmt" type="number" step="0.01" placeholder="0.00" ' + (dRule.amount==='required'?'required':'') + ' /></div>'}
              \${dRule.jobNumber === 'hidden' ? '' : '<div class="field"><label>Job N° ' + (dRule.jobNumber==='required'?'*':'(Optional)') + '</label><input id="dJob" placeholder="JOB-..." ' + (dRule.jobNumber==='required'?'required':'') + ' /></div>'}
              \${dRule.comment === 'hidden' ? '' : '<div class="field" style="grid-column:span 2;"><label>Audit Note ' + (dRule.comment==='required'?'* (Min '+MIN_COMMENT_CHARS+'c)':'(Optional)') + '</label><input id="dNote" placeholder="Pre-posting / accrual reconciliation remarks..." ' + (dRule.comment==='required'?'required':'') + ' /></div>'}
            </div>
            \${dRule.browseLinkPdf === 'hidden' ? '' : (() => {
              const pendingBsk = (WB.basketFiles || []).filter(f => f.status !== 'assigned');
              return '<div style="border:1px solid #93c5fd;background:#eff6ff;border-radius:8px;padding:10px 12px;">' +
                '<div class="field"><label>Select Pending File from Document Basket Only ' + (dRule.browseLinkPdf==='required'?'*':'(Optional)') + '</label>' +
                '<select id="dBasketSel" ' + (dRule.browseLinkPdf==='required'?'required':'') + ' onchange="window.pickDraftFromBasket(this.value)">' +
                  '<option value="">' + (pendingBsk.length ? 'Select file from Document Basket (' + pendingBsk.length + ' pending)...' : 'Basket is empty — drop files in Dashboard Basket first') + '</option>' +
                  pendingBsk.map(bf => '<option value="' + esc(bf.id) + '">' + esc(bf.fileName) + ' (' + esc(bf.company || 'Unassigned') + ')</option>').join('') +
                '</select></div>' +
                '<div id="dDropLbl" style="font-size:10px;color:#1e3a8a;margin-top:4px;">Direct single-file upload is disabled — files are strictly picked from the Document Basket.</div>' +
                '<input id="dPath" type="hidden" value="" />' +
              '</div>';
            })()}
          </div>
        </form>
        <div class="panel">
          <div class="panel-head" style="flex-wrap:wrap;gap:6px;">
            <h3>tblDraft Register (\${filteredDrafts.length}) · Filter by Company / Supplier &amp; Export Excel with File Links</h3>
            <div style="display:flex;gap:6px;flex-wrap:wrap;">
              <button type="button" class="btn-dark" onclick="returnToDashboard()">&larr; Return to Menu</button>
              <button type="button" class="btn-excel" onclick="exportDraftExcelWithLinks()">Export Excel (with File Links)</button>
              \${adminImportBtn('drafts')}
              \${exportBtns('tblDraft', 'Draft Invoices Register', ['Company','Supplier','N invoice/credit','RefAZ','Job','Amount','Statut','Age(d)','PDF Link','Owner','Audit Note'], dRows)}
            </div>
          </div>
          <div class="toolbar">
            <input placeholder="Search RefAZ, Invoice, Note..." value="\${esc(DRAFT_FILTERS.q)}" oninput="DRAFT_FILTERS.q=this.value;renderActiveView(document.getElementById('viewContent'))" />
            <select onchange="DRAFT_FILTERS.company=this.value;DRAFT_FILTERS.supplier='';renderActiveView(document.getElementById('viewContent'))"><option value="">All Companies</option>\${WB.companies.map(c=>'<option '+(DRAFT_FILTERS.company===c.company?'selected':'')+'>'+esc(c.company)+'</option>').join('')}</select>
            <select onchange="DRAFT_FILTERS.supplier=this.value;renderActiveView(document.getElementById('viewContent'))"><option value="">All Suppliers</option>\${(DRAFT_FILTERS.company ? getCompanySuppliers(DRAFT_FILTERS.company) : WB.suppliers).map(s=>'<option '+(DRAFT_FILTERS.supplier===s.supplierName?'selected':'')+'>'+esc(s.supplierName)+'</option>').join('')}</select>
            <select onchange="DRAFT_FILTERS.status=this.value;renderActiveView(document.getElementById('viewContent'))"><option value="">All Statuses</option>\${WB.statuses.map(s=>'<option '+(DRAFT_FILTERS.status===s.typeStatut?'selected':'')+'>'+esc(s.typeStatut)+'</option>').join('')}</select>
            <button type="button" class="btn-light" onclick="DRAFT_FILTERS={q:'',company:'',supplier:'',status:''};renderActiveView(document.getElementById('viewContent'))">Reset</button>
          </div>
          <div class="table-scroll">
            <table>
              <thead><tr><th style="width:7%;">Co.</th><th style="width:18%;">Supplier</th><th style="width:11%;">N° Invoice</th><th style="width:11%;">RefAZ</th><th style="width:9%;">Job / Amt</th><th style="width:8%;">Statut</th><th style="width:6%;">Age</th><th style="width:16%;">Lien direct</th><th style="width:9%;">Owner</th>\${isAdm?'<th style="width:5%;">Del</th>':''}</tr></thead>
              <tbody>\${filteredDrafts.length ? filteredDrafts.map(d => { const ag = getDraftSla(d.createdAt); const jobAmt = (d.jobNumber||'') + (d.amount!==undefined&&d.amount!==''?' · '+Number(d.amount).toFixed(2):''); return '<tr class="' + slaRowCls(ag.level, SELECTED_DRAFT && SELECTED_DRAFT.id === d.id) + '" onclick="selectDraftRow(\\'' + esc(d.id) + '\\')"><td class="mono">' + esc(d.company) + '</td><td>' + esc(d.supplier) + '</td><td class="mono">' + esc(d.invoiceCreditNo) + '</td><td class="mono" style="font-weight:700;color:var(--blue-800);">' + esc(d.refAZ) + '</td><td class="mono">' + esc(jobAmt || '—') + '</td><td><strong>' + esc(d.statut||'New') + '</strong></td><td class="mono ' + slaTxtCls(ag.level) + '">' + ag.days + 'd</td><td onclick="event.stopPropagation();openPdfModal(\\'' + esc(d.refAZ) + '\\',\\'' + esc(d.directLink) + '\\',\\'' + esc(d.pdfId||'') + '\\',\\'' + esc(d.id) + '\\')"><button class="link-btn">' + esc(d.pdfFileName||d.directLink) + '</button></td><td>' + esc(d.createdBy) + '</td>' + (isAdm ? '<td onclick="event.stopPropagation();"><button type="button" class="btn-danger" style="padding:2px 6px;font-size:10px;" onclick="deleteDraftRecord(\\'' + esc(d.id) + '\\')">Del</button></td>' : '') + '</tr>'; }).join('') : '<tr><td colspan="' + (isAdm?10:9) + '" style="text-align:center;padding:20px;color:#64748b;">No matching draft records.</td></tr>'}</tbody>
            </table>
          </div>
        </div>
        \${bottomDossierHtml}
      \`;
      if (SELECTED_DRAFT && canView('pdf_split')) renderInlinePdfInto('draftSplitPdf', SELECTED_DRAFT.refAZ, SELECTED_DRAFT.directLink, SELECTED_DRAFT.pdfId, SELECTED_DRAFT.id);
      const dCompEl = document.getElementById('dComp'), dSuppEl = document.getElementById('dSupp');
      if (dCompEl && dSuppEl) {
        dCompEl.onchange = () => {
          const val = dCompEl.value;
          if (!val) {
            dSuppEl.disabled = true;
            dSuppEl.innerHTML = '<option value="">Select Company first...</option>';
            return;
          }
          const list = getAlphaSortedSuppliers(getCompanySuppliers(val), SUPP_AZ.draft || '');
          dSuppEl.disabled = list.length === 0;
          dSuppEl.innerHTML = '<option value="">' + (list.length ? 'Select...' : 'No suppliers linked to ' + esc(val)) + '</option>' + list.map(s => '<option value="' + esc(s.supplierName) + '">' + esc(s.supplierName) + '</option>').join('');
        };
      }
      const msgEl = document.getElementById('draftMsg');
      window.pickDraftFromBasket = (bfId) => {
        const bf = (WB.basketFiles || []).find(x => x.id === bfId);
        const lbl = document.getElementById('dDropLbl');
        const pIn = document.getElementById('dPath');
        if (!bf) {
          pendingPdf = { pdfId: '', fileName: '', path: '', basketFileId: '' };
          if (pIn) pIn.value = '';
          if (lbl) lbl.textContent = 'Direct single-file upload is disabled — files are strictly picked from the Document Basket.';
          return;
        }
        pendingPdf = { pdfId: bf.pdfId || '', fileName: bf.fileName, path: bf.storagePath || ('basket/' + bf.fileName), basketFileId: bf.id };
        if (pIn) pIn.value = pendingPdf.path;
        if (lbl) lbl.innerHTML = '<strong style="color:#15803d;">Selected from Basket:</strong> ' + esc(bf.fileName);
      };
      document.getElementById('draftForm').onsubmit = async (e) => {
        e.preventDefault();
        const refAZ = document.getElementById('dRef').value.trim();
        if (WB.drafts.some(d => d.refAZ.toLowerCase() === refAZ.toLowerCase())) { msgEl.innerHTML = '<div class="alert alert-err">Duplicate RefAZ.</div>'; return; }
        const company = document.getElementById('dComp').value, supplier = document.getElementById('dSupp').value;
        const invoiceCreditNo = document.getElementById('dInv') ? document.getElementById('dInv').value.trim() : '';
        const amtRaw = document.getElementById('dAmt') ? document.getElementById('dAmt').value.trim() : '';
        const jobNumber = document.getElementById('dJob') ? document.getElementById('dJob').value.trim() : '';
        const comment = document.getElementById('dNote') ? document.getElementById('dNote').value.trim() : '';
        const directLink = document.getElementById('dPath') ? document.getElementById('dPath').value.trim() : '';
        if (dRule.comment === 'required' && countChars(comment) < MIN_COMMENT_CHARS) { msgEl.innerHTML = '<div class="alert alert-err">Draft Audit Note requires min ' + MIN_COMMENT_CHARS + ' characters per Scenario Matrix.</div>'; return; }
        if (invoiceCreditNo && supplier) {
          const supNorm = supplier.trim().toLowerCase(), invNorm = invoiceCreditNo.trim().toLowerCase();
          const dupDraft = (WB.drafts || []).some(d => String(d.supplier||'').trim().toLowerCase() === supNorm && String(d.invoiceCreditNo||'').trim().toLowerCase() === invNorm);
          const dupQuery = (WB.queries || []).some(q => String(q.supplier||'').trim().toLowerCase() === supNorm && String(q.nInvoice||'').trim().toLowerCase() === invNorm);
          const dupReq = (WB.requests || []).some(r => String(r.supplier||'').trim().toLowerCase() === supNorm && String(r.nInvoice||'').trim().toLowerCase() === invNorm);
          if (dupDraft || dupQuery || dupReq) {
            msgEl.innerHTML = '<div class="alert alert-err">Duplicate N° Invoice "' + esc(invoiceCreditNo) + '" already exists for supplier "' + esc(supplier) + '" across Drafts/Queries/Requests.</div>'; return;
          }
        }
        const createdAt = new Date().toISOString();
        const stamp = createdAt.replace('T',' ').slice(0,19);
        const stdFileName = fmtDraftPdfName({ company, supplier, createdAt, refAZ, invoiceCreditNo });
        const created = { id: 'drf-'+Date.now(), company, supplier, invoiceCreditNo, refAZ, directLink, pdfId: pendingPdf.pdfId||undefined, pdfFileName: stdFileName, amount: amtRaw ? Number(amtRaw) : 0, jobNumber: jobNumber || undefined, comment: comment || undefined, statut: 'New', createdAt, createdBy: CURRENT_USER.displayName, statusHistory: [{ id:'sh-drf-'+Date.now(), fromStatus:'Created', toStatus:'New', changedAt:stamp, changedBy:CURRENT_USER.displayName, note:'Draft pre-posting registered ('+refAZ+')' }] };
        try {
          await sbInsertDraft(created);
          if (pendingPdf.basketFileId) await sbAssignBasketFiles([pendingPdf.basketFileId], 'Draft', refAZ);
          const beh = WB.behaviorSettings || DEFAULT_BEHAVIOR;
          if (beh.newItemPosition === 'end') WB.drafts.push(created); else WB.drafts.unshift(created);
          SELECTED_DRAFT = created;
          if (beh.postAddTargetScreen && beh.postAddTargetScreen !== 'stay' && beh.postAddTargetScreen !== 'draft') ACTIVE_SCREEN = beh.postAddTargetScreen;
          render();
        } catch (dbErr) {
          msgEl.innerHTML = '<div class="alert alert-err">' + esc(dbErr && dbErr.message ? dbErr.message : 'Failed to save draft to database.') + '</div>';
        }
      };
    }
    window.selectDraftRow = (id) => { if (hasSelText()) return; DOSSIER_ERR_MSG = ''; SELECTED_DRAFT = WB.drafts.find(d => d.id === id) || null; renderActiveView(document.getElementById('viewContent')); };

    window._nqHead = { concern:'', company:'', supplier:'', team:'', responsable:'' };
    window.syncNqHead = () => {
      const cn = document.getElementById('nqConcern'), c = document.getElementById('nqComp'), s = document.getElementById('nqSupp'), t = document.getElementById('nqTeam'), r = document.getElementById('nqResp');
      if (cn) window._nqHead.concern = cn.value;
      if (c) window._nqHead.company = c.value;
      if (s) window._nqHead.supplier = s.value;
      if (t) window._nqHead.team = t.value;
      if (r) window._nqHead.responsable = r.value;
    };
    window.setNqCompany = (val) => {
      window.syncNqHead();
      window._nqHead.company = val;
      const sups = getCompanySuppliers(val);
      if (!sups.some(x => x.supplierName === window._nqHead.supplier)) window._nqHead.supplier = '';
      const tms = getCompanyTeams(val);
      if (!tms.some(x => x.codeAzyra === window._nqHead.team)) window._nqHead.team = '';
      const rsps = getCompanyResponsible(val, window._nqHead.team);
      if (!rsps.some(x => x.responsible === window._nqHead.responsable)) window._nqHead.responsable = '';
      renderActiveView(document.getElementById('viewContent'));
    };
    window.setNqTeam = (val) => {
      window.syncNqHead();
      window._nqHead.team = val;
      const rsps = getCompanyResponsible(window._nqHead.company, val);
      if (!rsps.some(x => x.responsible === window._nqHead.responsable)) window._nqHead.responsable = '';
      renderActiveView(document.getElementById('viewContent'));
    };
    window.setNqConcern = (val) => {
      window.syncNqHead();
      window._nqHead.concern = val;
      const allowed = new Set(getConcernQueryTypes(val).map(qt => String(qt.typeQuery || '').trim().toLowerCase()));
      NQ_LINES.forEach(l => {
        if (val && l.typeQuery && !allowed.has(String(l.typeQuery).trim().toLowerCase())) l.typeQuery = '';
      });
      renderActiveView(document.getElementById('viewContent'));
    };
    window.setNqTypeQuery = (idx, val) => {
      window.syncNqHead();
      if (NQ_LINES[idx]) NQ_LINES[idx].typeQuery = val;
      renderActiveView(document.getElementById('viewContent'));
    };
    function renderNewQuery(el) {
      const bTot = NQ_LINES.reduce((s,l) => s + (Number(l.amount)||0), 0);
      const bDiff = NQ_LINES.reduce((s,l) => s + (Number(l.differenceAmount)||0), 0);
      const hd = window._nqHead || {};
      const concernsList = getUniqueConcerns();
      const supList = getCompanySuppliers(hd.company);
      const teamList = getCompanyTeams(hd.company);
      const respList = getCompanyResponsible(hd.company, hd.team);
      const qtList = getConcernQueryTypes(hd.concern);
      const visCols = hd.concern ? getOrderedVisibleScenarioMetaJs(NQ_LINES.map(l => resolveScenarioRuleJs(l.typeQuery, 'Query', hd.concern))) : [];
      const cellOptAttr = (mode, meta) => {
        const tip = (mode === 'required' ? 'Required' : 'Optional') + ' · ' + meta.dataType + (meta.maxDigitsOrLimit ? ' (' + meta.maxDigitsOrLimit + ')' : '');
        return (mode === 'required' ? 'required style="width:100%;" ' : 'style="width:100%;border-style:dashed;" ') + 'title="' + esc(tip) + '"';
      };
      const metaHint = (typeQ, key) => {
        const m = resolveFieldMetaJs(typeQ, 'Query', hd.concern, key);
        return '<div style="font-size:9px;color:#64748b;margin-top:2px;">' + esc(m.dataType) + (m.maxDigitsOrLimit ? ' · ' + esc(m.maxDigitsOrLimit) : '') + '</div>';
      };
      const renderDynamicCell = (l, i, colKey, rule) => {
        const mode = rule[colKey] || 'required';
        if (mode === 'hidden') return '<span style="color:#94a3b8;font-size:10px;font-style:italic;">—</span>';
        const m = resolveFieldMetaJs(l.typeQuery, 'Query', hd.concern, colKey);
        if (colKey === 'browseLinkPdf') {
          const pendingBsk = (WB.basketFiles || []).filter(f => f.status !== 'assigned');
          return '<div class="nq-pdf-cell '+(l.basketFileId?'ok':'')+'" title="BasketFilePicker — load files strictly from Document Basket">' +
            '<select style="width:100%;font-size:10px;" '+(mode==='required'?'required':'')+' onchange="window.pickNqFromBasket('+i+',this.value)">' +
              '<option value="">'+(pendingBsk.length ? 'Pick from Basket ('+pendingBsk.length+')...' : 'Basket empty')+'</option>' +
              pendingBsk.map(bf=>'<option value="'+esc(bf.id)+'" '+(l.basketFileId===bf.id?'selected':'')+'>'+esc(bf.fileName)+'</option>').join('') +
            '</select>' +
            (l.pdfFileName?'<div style="font-size:9px;color:#15803d;font-weight:700;overflow:hidden;text-overflow:ellipsis;white-space:nowrap;">Basket: '+esc(l.pdfFileName)+'</div>':'') +
          '</div>';
        }
        if (colKey === 'nInvoice') return '<input value="'+esc(l.nInvoice)+'" oninput="NQ_LINES['+i+'].nInvoice=this.value" '+cellOptAttr(mode, m)+' />' + metaHint(l.typeQuery, 'nInvoice');
        if (colKey === 'dateInvoice') return '<input type="date" value="'+esc(l.dateInvoice)+'" oninput="NQ_LINES['+i+'].dateInvoice=this.value" '+cellOptAttr(mode, m)+' />' + metaHint(l.typeQuery, 'dateInvoice');
        if (colKey === 'amount') return '<input type="number" step="0.01" value="'+esc(l.amount)+'" oninput="NQ_LINES['+i+'].amount=this.value" '+cellOptAttr(mode, m)+' />' + metaHint(l.typeQuery, 'amount');
        if (colKey === 'jobNumber') return '<input value="'+esc(l.jobNumber)+'" oninput="NQ_LINES['+i+'].jobNumber=this.value" '+cellOptAttr(mode, m)+' />' + metaHint(l.typeQuery, 'jobNumber');
        if (colKey === 'typeCharge') return '<select onchange="NQ_LINES['+i+'].typeCharge=this.value" '+cellOptAttr(mode, m)+'><option value="">Select...</option>'+WB.chargeTypes.map(ct=>'<option '+(l.typeCharge===ct.typeCharge?'selected':'')+'>'+esc(ct.typeCharge)+'</option>').join('')+'</select>';
        if (colKey === 'differenceAmount') return '<input type="number" step="0.01" value="'+esc(l.differenceAmount)+'" oninput="NQ_LINES['+i+'].differenceAmount=this.value" '+cellOptAttr(mode, m)+' />' + metaHint(l.typeQuery, 'differenceAmount');
        const cc = countChars(l.comment);
        return '<textarea rows="2" '+(mode==='required'?'required':'')+' placeholder="'+(mode==='required'?'Audit comment (min '+MIN_COMMENT_CHARS+' chars)...':'Optional audit comment...')+'" oninput="NQ_LINES['+i+'].comment=this.value;window.updateCharCounter(this.value,\\'nqCc_'+i+'\\')" style="width:100%;resize:vertical;">'+esc(l.comment||'')+'</textarea><div id="nqCc_'+i+'" class="mono" style="font-size:10px;font-weight:700;text-align:right;color:'+(cc>=MIN_COMMENT_CHARS||mode==='optional'?'#15803d':'#b91c1c')+';">'+cc+' / '+MIN_COMMENT_CHARS+' chars'+(mode==='optional'?' (Opt)':'')+'</div>';
      };
      el.innerHTML = \`
        <form id="nqForm">
          <div class="panel">
            <div class="panel-head">
              <div><h3>NEW QUERY · Frozen Header</h3><p>Generates short ID AAMMJJ0001 · Select Concern first to reveal only exigible/optional cells · Company cascades Suppliers</p></div>
              <div style="display:flex;align-items:center;gap:8px;flex-wrap:wrap;">
                <span class="mono" style="font-size:11px;color:#bfdbfe;">Seq #\${String((WB.querySeqCounter||0)+1).padStart(5,'0')} · Total \${bTot.toFixed(2)} · Var \${bDiff.toFixed(2)}</span>
                <button type="button" class="btn-dark" onclick="returnToDashboard()">&larr; Return to Dashboard</button>
                <button type="submit" class="btn-primary" \${!hd.concern?'disabled':''}>Save Query (\${NQ_LINES.length})</button>
              </div>
            </div>
            <div style="padding:12px 14px;">
              <div id="nqMsg"></div>
              <div class="grid-6" style="display:grid;grid-template-columns:repeat(6,minmax(0,1fr));gap:10px;">
                <div class="field"><label>1. Concern (Controls Rules) *</label><select id="nqConcern" required onchange="window.setNqConcern(this.value)"><option value="">Select Concern...</option>\${concernsList.map(cn=>'<option value="'+esc(cn)+'" '+(hd.concern===cn?'selected':'')+'>'+esc(cn)+'</option>').join('')}</select></div>
                <div class="field"><label>2. Lines *</label><select id="nqCount">\${Array.from({length:20},(_,i)=>i+1).map(n=>'<option value="'+n+'" '+(NQ_LINES.length===n?'selected':'')+'>'+n+'</option>').join('')}</select></div>
                <div class="field"><label>3. Company *</label><select id="nqComp" required onchange="window.setNqCompany(this.value)"><option value="">Select...</option>\${WB.companies.map(c=>'<option value="'+esc(c.company)+'" '+(hd.company===c.company?'selected':'')+'>'+esc(c.company)+'</option>').join('')}</select></div>
                <div class="field"><label>4. Supplier (By Co. · A–Z) *</label>\${renderSuppAzSelectHtml('nq', 'nqSupp', hd.company ? supList : [], hd.supplier, { disabled: !hd.company, required: true, emptyLabel: !hd.company ? 'Select Company first...' : (supList.length ? 'Select...' : 'No supplier for Co.'), onChange: 'window.syncNqHead()' })}</div>
                <div class="field"><label>5. Team (Optional)</label><select id="nqTeam" onchange="window.setNqTeam(this.value)"><option value="">Optional...</option>\${teamList.map(t=>'<option value="'+esc(t.codeAzyra)+'" '+(hd.team===t.codeAzyra?'selected':'')+'>'+esc(t.codeAzyra)+'</option>').join('')}</select></div>
                <div class="field"><label>6. Responsable *</label><select id="nqResp" required onchange="window.syncNqHead()"><option value="">Select...</option>\${respList.map(r=>'<option value="'+esc(r.responsible)+'" '+(hd.responsable===r.responsible?'selected':'')+'>'+esc(r.responsible)+'</option>').join('')}</select></div>
              </div>
            </div>
          </div>
          \${!hd.concern ? \`
            <div class="panel" style="padding:26px;text-align:center;">
              <strong style="font-size:13px;color:#0f172a;display:block;margin-bottom:4px;">Select "1. Concern" Above to Unlock Query Fields</strong>
              <span style="font-size:11px;color:#64748b;">Per Scenario Matrix rules, Concern (e.g. Invoice, Pricing, Operations) hides irrelevant columns and places required priority fields first.</span>
            </div>
          \` : \`
            <div class="panel"><div class="table-scroll"><table>
              <thead><tr><th style="width:36px;">#</th><th style="min-width:130px;">Type Query *</th>\${visCols.map(vc=>'<th style="min-width:'+(vc.key==='comment'?'200px':vc.key==='browseLinkPdf'?'180px':'110px')+';">'+esc(vc.shortHeader)+' '+(vc.mode==='required'?'<span style="color:#fca5a5;">*</span>':'<span style="color:#93c5fd;font-size:9px;">(Opt)</span>')+'<div style="font-size:9px;font-weight:500;color:#cbd5e1;">'+esc(vc.defaultDataType)+'</div></th>').join('')}</tr></thead>
              <tbody>\${NQ_LINES.map((l,i)=>{
                const rule = resolveScenarioRuleJs(l.typeQuery, 'Query', hd.concern);
                return '<tr><td>'+(i+1)+'</td><td><select onchange="window.setNqTypeQuery('+i+',this.value)" required style="width:100%;"><option value="">Select...</option>'+qtList.map(qt=>'<option '+(l.typeQuery===qt.typeQuery?'selected':'')+'>'+esc(qt.typeQuery)+'</option>').join('')+'</select></td>'+visCols.map(vc=>'<td>'+renderDynamicCell(l, i, vc.key, rule)+'</td>').join('')+'</tr>';
              }).join('')}</tbody>
            </table></div></div>
          \`}
        </form>
      \`;
      const nqCntEl = document.getElementById('nqCount');
      if (nqCntEl) nqCntEl.onchange = (e) => { window.syncNqHead(); const n = Number(e.target.value); while(NQ_LINES.length<n) NQ_LINES.push(emptyNqLine()); NQ_LINES=NQ_LINES.slice(0,n); renderActiveView(el); };
      document.getElementById('nqForm').onsubmit = async (e) => {
        e.preventDefault();
        window.syncNqHead();
        const msgEl = document.getElementById('nqMsg');
        const concern = document.getElementById('nqConcern')?.value || '';
        if (!concern) { if (msgEl) msgEl.innerHTML = '<div class="alert alert-err">Please select 1. Concern first to apply Scenario Matrix rules.</div>'; return; }
        const company = document.getElementById('nqComp').value, supplier = document.getElementById('nqSupp').value, team = document.getElementById('nqTeam').value, responsable = document.getElementById('nqResp').value;
        const supNorm = String(supplier || '').trim().toLowerCase();
        const seenInv = new Set();
        for (let i = 0; i < NQ_LINES.length; i++) {
          const ln = NQ_LINES[i], rule = resolveScenarioRuleJs(ln.typeQuery, 'Query', concern);
          if (rule.browseLinkPdf === 'required' && !String(ln.browseLinkPdf||'').trim()) { if (msgEl) msgEl.innerHTML = '<div class="alert alert-err">Line #' + (i + 1) + ': PDF attachment or link is required by Scenario Matrix.</div>'; return; }
          if (rule.nInvoice === 'required' && !String(ln.nInvoice||'').trim()) { if (msgEl) msgEl.innerHTML = '<div class="alert alert-err">Line #' + (i + 1) + ': Invoice number is required by Scenario Matrix.</div>'; return; }
          const invNorm = String(ln.nInvoice || '').trim().toLowerCase();
          if (rule.nInvoice !== 'hidden' && invNorm && supNorm) {
            if (seenInv.has(invNorm)) { if (msgEl) msgEl.innerHTML = '<div class="alert alert-err">Line #' + (i + 1) + ': Duplicate N° Invoice "' + esc(ln.nInvoice) + '" inside batch for supplier "' + esc(supplier) + '".</div>'; return; }
            seenInv.add(invNorm);
            const dupExist = (WB.drafts || []).some(d => String(d.supplier||'').trim().toLowerCase() === supNorm && String(d.invoiceCreditNo||'').trim().toLowerCase() === invNorm)
              || (WB.queries || []).some(q => String(q.supplier||'').trim().toLowerCase() === supNorm && String(q.nInvoice||'').trim().toLowerCase() === invNorm)
              || (WB.requests || []).some(r => String(r.supplier||'').trim().toLowerCase() === supNorm && String(r.nInvoice||'').trim().toLowerCase() === invNorm);
            if (dupExist) { if (msgEl) msgEl.innerHTML = '<div class="alert alert-err">Line #' + (i + 1) + ': N° Invoice "' + esc(ln.nInvoice) + '" already exists for supplier "' + esc(supplier) + '" across Drafts/Queries/Requests.</div>'; return; }
          }
          if (rule.dateInvoice === 'required' && !String(ln.dateInvoice||'').trim()) { if (msgEl) msgEl.innerHTML = '<div class="alert alert-err">Line #' + (i + 1) + ': Invoice date is required by Scenario Matrix.</div>'; return; }
          if (rule.amount === 'required' && (ln.amount === '' || ln.amount === undefined)) { if (msgEl) msgEl.innerHTML = '<div class="alert alert-err">Line #' + (i + 1) + ': Billed amount is required by Scenario Matrix.</div>'; return; }
          if (rule.jobNumber === 'required' && !String(ln.jobNumber||'').trim()) { if (msgEl) msgEl.innerHTML = '<div class="alert alert-err">Line #' + (i + 1) + ': Job number is required by Scenario Matrix.</div>'; return; }
          if (rule.typeCharge === 'required' && !String(ln.typeCharge||'').trim()) { if (msgEl) msgEl.innerHTML = '<div class="alert alert-err">Line #' + (i + 1) + ': Charge type is required by Scenario Matrix.</div>'; return; }
          if (rule.differenceAmount === 'required' && (ln.differenceAmount === '' || ln.differenceAmount === undefined)) { if (msgEl) msgEl.innerHTML = '<div class="alert alert-err">Line #' + (i + 1) + ': Difference amount is required by Scenario Matrix.</div>'; return; }
          if (rule.comment === 'required') {
            const cc = countChars(ln.comment);
            if (cc < MIN_COMMENT_CHARS) {
              if (msgEl) msgEl.innerHTML = '<div class="alert alert-err">Line #' + (i + 1) + ': Audit comment must contain at least ' + MIN_COMMENT_CHARS + ' characters (currently ' + cc + ').</div>';
              return;
            }
          }
        }
        try {
          const idQuery = await sbAllocateTicketId('query');
          WB.querySeqCounter = (WB.querySeqCounter || 0) + 1;
          const now = new Date(), stamp = now.toISOString().replace('T',' ').slice(0,19);
          const created = NQ_LINES.map((l,idx) => {
            const rule = resolveScenarioRuleJs(l.typeQuery, 'Query', concern);
            const amt = rule.amount === 'hidden' ? 0 : (Number(l.amount) || 0);
            const stdPdf = fmtQueryPdfName({ company, supplier, dateInvoice: l.dateInvoice, jobNumber: l.jobNumber, idQuery, amount: amt });
            return { id:'ql-'+Date.now()+'-'+idx, idQuery, dateHourQuery: stamp, company, supplier, team, responsable, numberInvoicesQuery:NQ_LINES.length, browseLinkPdf:rule.browseLinkPdf==='hidden'?'':l.browseLinkPdf, pdfId:rule.browseLinkPdf==='hidden'?undefined:(l.pdfId||undefined), pdfFileName:stdPdf, nInvoice:rule.nInvoice==='hidden'?'':l.nInvoice, dateInvoice:rule.dateInvoice==='hidden'?'':l.dateInvoice, amount:amt, typeQuery:l.typeQuery, concern:concern||'', jobNumber:rule.jobNumber==='hidden'?'':l.jobNumber, typeCharge:rule.typeCharge==='hidden'?'':l.typeCharge, differenceAmount:rule.differenceAmount==='hidden'?0:(Number(l.differenceAmount)||0), comment:rule.comment==='hidden'?'':String(l.comment||'').trim(), statut:'New', createdBy: CURRENT_USER.displayName, statusHistory: [{ id:'sh-'+Date.now()+'-'+idx, fromStatus:'Created', toStatus:'New', changedAt: stamp, changedBy: CURRENT_USER.displayName, note: 'New Query Registered (' + (l.nInvoice || idQuery) + ')' }] };
          });
          await sbInsertQueries(created);
          const bskIds = NQ_LINES.map(l => l.basketFileId).filter(Boolean);
          if (bskIds.length) await sbAssignBasketFiles(bskIds, 'Query', idQuery);
          const beh = WB.behaviorSettings || DEFAULT_BEHAVIOR;
          if (beh.newItemPosition === 'end') WB.queries.push(...created); else WB.queries.unshift(...created);
          SELECTED_QUERY = created[0] || null;
          window._nqHead = { concern:'', company:'', supplier:'', team:'', responsable:'' };
          NQ_LINES = [emptyNqLine()];
          ACTIVE_SCREEN = (beh.postAddTargetScreen && beh.postAddTargetScreen !== 'stay') ? beh.postAddTargetScreen : 'query_followup';
          render();
        } catch (dbErr) {
          if (msgEl) msgEl.innerHTML = '<div class="alert alert-err">' + esc(dbErr && dbErr.message ? dbErr.message : 'Failed to save query.') + '</div>';
        }
      };
    }
    window.pickNqFromBasket = (i, bfId) => {
      if (!NQ_LINES[i]) return;
      const bf = (WB.basketFiles || []).find(x => x.id === bfId);
      if (!bf) {
        NQ_LINES[i].basketFileId = '';
        NQ_LINES[i].browseLinkPdf = '';
        NQ_LINES[i].pdfId = '';
        NQ_LINES[i].pdfFileName = '';
      } else {
        NQ_LINES[i].basketFileId = bf.id;
        NQ_LINES[i].browseLinkPdf = bf.storagePath || ('basket/' + bf.fileName);
        NQ_LINES[i].pdfId = bf.pdfId || '';
        NQ_LINES[i].pdfFileName = bf.fileName;
      }
      renderActiveView(document.getElementById('viewContent'));
    };
    window.browseNqPdf = (i) => { const f = document.getElementById('nqFile_' + i); if (f) f.click(); };
    window.dragNqPdf = (e, i, enter) => {
      e.preventDefault(); e.stopPropagation();
      if (enter && e.dataTransfer) e.dataTransfer.dropEffect = 'copy';
      const box = document.getElementById('nqDrop_' + i);
      if (box) box.classList.toggle('over', enter);
    };
    async function attachNqPdfFile(i, f) {
      if (!f) return;
      const msgEl = document.getElementById('nqMsg');
      if (msgEl) msgEl.innerHTML = '';
      try {
        const res = await handlePdfFileUpload(f, 'Queries');
        if (NQ_LINES[i]) {
          NQ_LINES[i].browseLinkPdf = res.path;
          NQ_LINES[i].pdfId = res.pdfId;
          NQ_LINES[i].pdfFileName = res.fileName;
        }
        const pathIn = document.getElementById('nqPath_' + i); if (pathIn) pathIn.value = res.path;
        const box = document.getElementById('nqDrop_' + i); if (box) { box.classList.remove('over'); box.classList.add('ok'); }
        const badge = document.getElementById('nqBadge_' + i); if (badge) { badge.textContent = 'PDF: ' + res.fileName; badge.classList.remove('hidden'); }
      } catch (err) {
        if (msgEl) msgEl.innerHTML = '<div class="alert alert-err">' + esc(err && err.message ? err.message : 'Only PDF files are allowed.') + '</div>';
      }
    }
    window.dropNqPdf = async (e, i) => {
      e.preventDefault(); e.stopPropagation();
      const box = document.getElementById('nqDrop_' + i); if (box) box.classList.remove('over');
      GLOBAL_DRAG_DEPTH = 0; const ov = document.getElementById('globalDropOverlay'); if (ov) ov.classList.add('hidden');
      await attachNqPdfFile(i, extractDtFile(e.dataTransfer));
    };
    window.pickNqPdf = async (e, i) => {
      const f = e.target.files && e.target.files[0];
      e.target.value = '';
      await attachNqPdfFile(i, f);
    };

    function renderQueryFollowUp(el) {
      const openRows = WB.queries.filter(q => String(q.statut||'').toLowerCase() !== 'closed');
      const closedRows = WB.queries.filter(q => String(q.statut||'').toLowerCase() === 'closed');
      const openDiff = openRows.reduce((s,q) => s + (Number(q.differenceAmount)||0), 0);
      const urgentCount = openRows.filter(q => getQuerySla(q.dateHourQuery, q.statut).level === 'critical' || String(q.statut||'').toLowerCase() === 'escalated').length;
      const avgAge = openRows.length ? Math.round(openRows.reduce((s,q) => s + getAgeDays(q.dateHourQuery), 0) / openRows.length) : 0;

      function getFilteredFuRows() {
        const hdrQ = String(HDR_SEARCH || '').trim().toLowerCase();
        return WB.queries.filter(q => {
          const ag = getQuerySla(q.dateHourQuery, q.statut);
          if (hdrQ && !(q.idQuery + ' ' + q.company + ' ' + q.supplier + ' ' + q.nInvoice + ' ' + q.jobNumber + ' ' + q.responsable + ' ' + q.typeQuery + ' ' + q.statut + ' ' + (q.comment||'')).toLowerCase().includes(hdrQ)) return false;
          if (FU_FILTERS.company && q.company !== FU_FILTERS.company) return false;
          if (FU_FILTERS.supplier && q.supplier !== FU_FILTERS.supplier) return false;
          if (FU_FILTERS.status && q.statut !== FU_FILTERS.status) return false;
          if (FU_FILTERS.priority !== 'ALL' && ag.level !== FU_FILTERS.priority) return false;
          if (FU_FILTERS.q) {
            const hay = (q.idQuery + ' ' + q.supplier + ' ' + q.nInvoice + ' ' + q.jobNumber + ' ' + q.responsable + ' ' + q.typeQuery + ' ' + (q.comment||'')).toLowerCase();
            if (!hay.includes(FU_FILTERS.q.toLowerCase())) return false;
          }
          return true;
        });
      }
      function renderFuTbodyHtml(list) {
        const isAdm = Boolean(CURRENT_USER && CURRENT_USER.role === 'admin');
        return list.length ? list.map(q => { const ag = getQuerySla(q.dateHourQuery, q.statut); return '<tr class="' + slaRowCls(ag.level, SELECTED_QUERY && SELECTED_QUERY.id===q.id) + '" onclick="selectQueryRow(\\'' + esc(q.id) + '\\')"><td class="mono locked-cell" style="font-weight:700;color:var(--blue-800);">' + esc(q.idQuery) + '</td><td class="mono ' + slaTxtCls(ag.level) + '">' + esc(q.dateHourQuery.slice(5,10)) + ' · ' + ag.days + 'd</td><td class="mono locked-cell">' + esc(q.company) + '</td><td class="locked-cell">' + esc(q.supplier) + '</td><td class="locked-cell">' + esc(q.responsable) + '</td><td class="locked-cell" onclick="event.stopPropagation();openPdfModal(\\'' + esc(q.idQuery) + '\\',\\'' + esc(q.browseLinkPdf) + '\\',\\'' + esc(q.pdfId||'') + '\\',\\'' + esc(q.id) + '\\')"><button class="link-btn">PDF</button></td><td class="mono locked-cell">' + esc(q.nInvoice) + '</td><td class="num locked-cell">' + Number(q.amount).toFixed(2) + '</td><td class="mono locked-cell">' + esc(q.jobNumber) + '</td><td class="num locked-cell" style="color:#b91c1c;font-weight:700;">' + Number(q.differenceAmount).toFixed(2) + '</td><td class="locked-cell">' + esc(q.comment||'—') + '</td><td onclick="event.stopPropagation();"><select style="width:100%;" onchange="updateQueryStatus(\\'' + esc(q.id) + '\\',this.value)">' + WB.statuses.map(s=>'<option '+(q.statut===s.typeStatut?'selected':'')+'>'+esc(s.typeStatut)+'</option>').join('') + '</select></td>' + (isAdm ? '<td onclick="event.stopPropagation();"><button type="button" class="btn-danger" style="padding:2px 6px;font-size:10px;" onclick="deleteQueryRecord(\\'' + esc(q.id) + '\\')">Del</button></td>' : '') + '</tr>'; }).join('') : '<tr><td colspan="' + (isAdm ? 13 : 12) + '" style="text-align:center;padding:20px;color:#64748b;">No matching disputes found.</td></tr>';
      }

      const filteredFu = getFilteredFuRows();
      window._fuFilteredRows = filteredFu;

      if (!SELECTED_QUERY && filteredFu.length) SELECTED_QUERY = filteredFu[0];
      if (SELECTED_QUERY && !WB.queries.some(x => x.id === SELECTED_QUERY.id)) SELECTED_QUERY = filteredFu[0] || null;
      const fuIdx = SELECTED_QUERY ? filteredFu.findIndex(x => x.id === SELECTED_QUERY.id) : -1;
      const qRows = filteredFu.map(q=>[q.idQuery,q.dateHourQuery,q.company,q.supplier,q.responsable,q.nInvoice,q.amount,q.differenceAmount,q.jobNumber,q.comment||'',q.statut]);

      const bottomDossierHtml = (SELECTED_QUERY && canView('pdf_split'))
        ? renderPaperDossierHtml({ kind:'query', queryObj:SELECTED_QUERY, index: fuIdx >= 0 ? fuIdx : 0, total: filteredFu.length, containerId:'fuSplitPdf', canEdit:true })
        : '';

      el.innerHTML = \`
        <div class="ap-kpis">
          <div class="ap-kpi"><div class="lbl">Open Query Lines</div><div class="val">\${openRows.length}</div></div>
          <div class="ap-kpi"><div class="lbl">Open Disputed Variance</div><div class="val" style="color:#b91c1c;">\${openDiff.toLocaleString('en-US',{minimumFractionDigits:2,maximumFractionDigits:2})}</div></div>
          <div class="ap-kpi"><div class="lbl">Overdue / Escalated</div><div class="val" style="color:#b45309;">\${urgentCount}</div></div>
          <div class="ap-kpi"><div class="lbl">Avg. Dispute Age</div><div class="val">\${avgAge}d</div></div>
          <div class="ap-kpi"><div class="lbl">Resolved / Closed</div><div class="val" style="color:#15803d;">\${closedRows.length}</div></div>
        </div>
        <div class="panel">
          <div class="panel-head">
            <div><h3>AP DISPUTE WORKBENCH · tblQueryFollowUp (<span id="fuCount">\${filteredFu.length}</span>)</h3><p>Click any row to view Paper Identification Dossier below · Use &larr;/&rarr; arrows to swipe PDFs</p></div>
            <div style="display:flex;gap:6px;flex-wrap:wrap;">
              <button type="button" class="btn-dark" onclick="returnToDashboard()">&larr; Return to Menu</button>
              <button type="button" class="btn-excel" onclick="exportQueryLogExcelWithLinks('fu')">Export Excel (with File Links)</button>
              \${adminImportBtn('queries')}
              \${exportBtns('tblQueryFollowUp', 'Query Follow-up Register', ['ID Query','Date','Co.','Supplier','Resp.','Invoice','Amount','Diff','Job','Comment','Statut'], qRows)}
            </div>
          </div>
          <div class="toolbar">
            <input id="fuQ" placeholder="Search ID, Invoice, Supplier, Note..." value="\${esc(FU_FILTERS.q)}" />
            <select id="fuComp"><option value="">All Companies</option>\${WB.companies.map(c=>'<option '+(FU_FILTERS.company===c.company?'selected':'')+'>'+esc(c.company)+'</option>').join('')}</select>
            <select id="fuSupp"><option value="">All Suppliers</option>\${WB.suppliers.map(s=>'<option '+(FU_FILTERS.supplier===s.supplierName?'selected':'')+'>'+esc(s.supplierName)+'</option>').join('')}</select>
            <select id="fuStat"><option value="">All Statuses</option>\${WB.statuses.map(s=>'<option '+(FU_FILTERS.status===s.typeStatut?'selected':'')+'>'+esc(s.typeStatut)+'</option>').join('')}</select>
            <select id="fuPri"><option value="ALL">Priority / Aging: All</option><option value="critical" \${FU_FILTERS.priority==='critical'?'selected':''}>Urgent / Overdue</option><option value="warning" \${FU_FILTERS.priority==='warning'?'selected':''}>Watchlist</option><option value="normal" \${FU_FILTERS.priority==='normal'?'selected':''}>On Track</option><option value="closed" \${FU_FILTERS.priority==='closed'?'selected':''}>Closed</option></select>
            <button class="btn-light" onclick="resetFuFilters()">Reset Filters</button>
          </div>
          <div class="table-scroll">
            <table>
              <thead><tr><th style="width:11%;">ID query</th><th style="width:8%;">Date/Age</th><th style="width:5%;">Co.</th><th style="width:14%;">Supplier</th><th style="width:8%;">Resp.</th><th style="width:6%;">PDF</th><th style="width:8%;">N° inv</th><th class="num" style="width:7%;">Amount</th><th style="width:8%;">Job N°</th><th class="num" style="width:6%;">Diff</th><th style="width:9%;">Comment</th><th style="width:10%;">Statut</th>\${(CURRENT_USER && CURRENT_USER.role === 'admin') ? '<th style="width:5%;">Del</th>' : ''}</tr></thead>
              <tbody id="fuTbody">\${renderFuTbodyHtml(filteredFu)}</tbody>
            </table>
          </div>
        </div>
        \${bottomDossierHtml}
      \`;
      if (SELECTED_QUERY && canView('pdf_split')) {
        const rel = WB.queries.filter(x => x.idQuery === SELECTED_QUERY.idQuery);
        if (STACK_ALL_PDFS && rel.length > 1) {
          renderStackedPdfsInto('fuSplitPdf', rel.map((ln, idx) => ({ label: 'Invoice ' + (ln.nInvoice || '#' + (idx + 1)), title: ln.idQuery, path: ln.browseLinkPdf, pdfId: ln.pdfId, fallbackId: ln.id, fileName: ln.pdfFileName })));
        } else {
          const line = rel.find(x => x.id === ACTIVE_DOSSIER_PDF_LINE_ID) || SELECTED_QUERY;
          renderInlinePdfInto('fuSplitPdf', line.idQuery, line.browseLinkPdf, line.pdfId, line.id);
        }
      }
      function refreshFuTableOnly() {
        const nextRows = getFilteredFuRows();
        window._fuFilteredRows = nextRows;
        const tb = document.getElementById('fuTbody');
        const cnt = document.getElementById('fuCount');
        if (tb) tb.innerHTML = renderFuTbodyHtml(nextRows);
        if (cnt) cnt.textContent = String(nextRows.length);
        if (window._exportRegistry && window._exportRegistry['tblQueryFollowUp']) {
          window._exportRegistry['tblQueryFollowUp'].rows = nextRows.map(q=>[q.idQuery,q.dateHourQuery,q.company,q.supplier,q.responsable,q.nInvoice,q.amount,q.differenceAmount,q.jobNumber,q.comment||'',q.statut]);
        }
      }
      document.getElementById('fuQ').oninput = (e) => { FU_FILTERS.q = e.target.value; refreshFuTableOnly(); };
      document.getElementById('fuComp').onchange = (e) => { FU_FILTERS.company = e.target.value; refreshFuTableOnly(); };
      document.getElementById('fuSupp').onchange = (e) => { FU_FILTERS.supplier = e.target.value; refreshFuTableOnly(); };
      document.getElementById('fuStat').onchange = (e) => { FU_FILTERS.status = e.target.value; refreshFuTableOnly(); };
      document.getElementById('fuPri').onchange = (e) => { FU_FILTERS.priority = e.target.value; refreshFuTableOnly(); };
    }
    window.resetFuFilters = () => { FU_FILTERS = { q:'', company:'', supplier:'', status:'', priority:'ALL' }; renderActiveView(document.getElementById('viewContent')); };
    window.selectQueryRow = (id) => { if (hasSelText()) return; DOSSIER_ERR_MSG = ''; ACTIVE_DOSSIER_PDF_LINE_ID = ''; SELECTED_QUERY = WB.queries.find(q => q.id === id) || null; renderActiveView(document.getElementById('viewContent')); };
    window.updateQueryStatus = async (id, stat) => {
      const idx = WB.queries.findIndex(q => q.id === id);
      if (idx !== -1) {
        const prev = WB.queries[idx].statut || 'New';
        const noteEl = document.getElementById('fuNoteIn');
        const refEl = document.getElementById('fuRefAzIn');
        const isLiveDossier = Boolean(SELECTED_QUERY && SELECTED_QUERY.id === id);
        const liveComment = (noteEl && isLiveDossier) ? noteEl.value.trim() : String(WB.queries[idx].comment || '').trim();
        const liveRefAz = (refEl && isLiveDossier) ? refEl.value.trim() : String(WB.queries[idx].refAZ || '').trim();
        let histEntry = null;
        if (prev !== stat) {
          const err = validateStatusTransition(stat, liveComment, liveRefAz);
          if (err) {
            DOSSIER_ERR_MSG = err;
            SYNC_NOTICE = err;
            SELECTED_QUERY = WB.queries[idx];
            if (TOTAL_VIEW_TARGET) window.refreshTotalViewModalBody();
            else renderActiveView(document.getElementById('viewContent'));
            return;
          }
          DOSSIER_ERR_MSG = '';
          WB.queries[idx].comment = liveComment;
          WB.queries[idx].refAZ = liveRefAz;
          WB.queries[idx].statut = stat;
          WB.queries[idx].statusHistory = WB.queries[idx].statusHistory || [];
          histEntry = { id:'sh-'+Date.now(), fromStatus:prev, toStatus:stat, changedAt:new Date().toISOString().replace('T',' ').slice(0,19), changedBy:CURRENT_USER?CURRENT_USER.displayName:'User', note:'Status updated' + (liveRefAz ? ' [RefAZ: ' + liveRefAz + ']' : '') + ': ' + liveComment.slice(0, 60) };
          WB.queries[idx].statusHistory.push(histEntry);
        }
        if (SELECTED_QUERY && SELECTED_QUERY.id === id) SELECTED_QUERY = WB.queries[idx];
        await sbUpdateQueryAndHistory(WB.queries[idx], histEntry);
        if (TOTAL_VIEW_TARGET) window.refreshTotalViewModalBody();
        else renderActiveView(document.getElementById('viewContent'));
      }
    };
    window.saveQueryComment = async (id) => {
      const cleanId = id.replace(/^'+|'+$/g,'');
      const val = (document.getElementById('fuNoteIn')?.value || '').trim();
      const refAZ = (document.getElementById('fuRefAzIn')?.value || '').trim();
      const idx = WB.queries.findIndex(q => q.id === cleanId);
      if (idx === -1) return;
      const err = validateStatusTransition(WB.queries[idx].statut || 'New', val, refAZ);
      if (err) {
        DOSSIER_ERR_MSG = err;
        const box = document.getElementById('dossierMsgBox');
        if (box) box.innerHTML = '<div class="alert alert-err">' + esc(err) + '</div>';
        return;
      }
      DOSSIER_ERR_MSG = '';
      WB.queries[idx].comment = val;
      WB.queries[idx].refAZ = refAZ;
      WB.queries[idx].statusHistory = WB.queries[idx].statusHistory || [];
      const histEntry = { id:'sh-'+Date.now(), fromStatus:WB.queries[idx].statut, toStatus:WB.queries[idx].statut, changedAt:new Date().toISOString().replace('T',' ').slice(0,19), changedBy:CURRENT_USER?CURRENT_USER.displayName:'User', note:'Comment updated' + (refAZ ? ' [RefAZ: ' + refAZ + ']' : '') + ': ' + val.slice(0,60) };
      WB.queries[idx].statusHistory.push(histEntry);
      SELECTED_QUERY = WB.queries[idx];
      await sbUpdateQueryAndHistory(WB.queries[idx], histEntry);
      if (TOTAL_VIEW_TARGET) window.refreshTotalViewModalBody();
      else renderActiveView(document.getElementById('viewContent'));
    };
    window.deleteQueryRecord = async (id) => {
      if (!CURRENT_USER || CURRENT_USER.role !== 'admin') return;
      try {
        await sbDeleteQueryRecord(id);
        WB.queries = (WB.queries || []).filter(q => q.id !== id);
        if (SELECTED_QUERY && SELECTED_QUERY.id === id) SELECTED_QUERY = null;
        if (SELECTED_SEARCH_QUERY && SELECTED_SEARCH_QUERY.id === id) SELECTED_SEARCH_QUERY = null;
        DOSSIER_ERR_MSG = '';
        SYNC_NOTICE = 'Query line deleted.';
        render();
      } catch (err) {
        DOSSIER_ERR_MSG = (err && err.message) ? err.message : 'Failed to delete query.';
        renderActiveView(document.getElementById('viewContent'));
      }
    };

    window._nrHead = { concern:'', company:'', supplier:'', team:'', responsable:'' };
    window.syncNrHead = () => {
      const cn = document.getElementById('nrConcern'), c = document.getElementById('nrComp'), s = document.getElementById('nrSupp'), t = document.getElementById('nrTeam'), r = document.getElementById('nrResp');
      if (cn) window._nrHead.concern = cn.value;
      if (c) window._nrHead.company = c.value;
      if (s) window._nrHead.supplier = s.value;
      if (t) window._nrHead.team = t.value;
      if (r) window._nrHead.responsable = r.value;
    };
    window.setNrCompany = (val) => {
      window.syncNrHead();
      window._nrHead.company = val;
      const sups = getCompanySuppliers(val);
      if (!sups.some(x => x.supplierName === window._nrHead.supplier)) window._nrHead.supplier = '';
      const tms = getCompanyTeams(val);
      if (!tms.some(x => x.codeAzyra === window._nrHead.team)) window._nrHead.team = '';
      const rsps = getCompanyResponsible(val, window._nrHead.team);
      if (!rsps.some(x => x.responsible === window._nrHead.responsable)) window._nrHead.responsable = '';
      renderActiveView(document.getElementById('viewContent'));
    };
    window.setNrTeam = (val) => {
      window.syncNrHead();
      window._nrHead.team = val;
      const rsps = getCompanyResponsible(window._nrHead.company, val);
      if (!rsps.some(x => x.responsible === window._nrHead.responsable)) window._nrHead.responsable = '';
      renderActiveView(document.getElementById('viewContent'));
    };
    window.setNrConcern = (val) => {
      window.syncNrHead();
      window._nrHead.concern = val;
      const allowed = new Set(getConcernQueryTypes(val).map(qt => String(qt.typeQuery || '').trim().toLowerCase()));
      NR_LINES.forEach(l => {
        if (val && l.typeRequest && !allowed.has(String(l.typeRequest).trim().toLowerCase())) l.typeRequest = '';
      });
      renderActiveView(document.getElementById('viewContent'));
    };
    window.setNrTypeRequest = (idx, val) => {
      window.syncNrHead();
      if (NR_LINES[idx]) NR_LINES[idx].typeRequest = val;
      renderActiveView(document.getElementById('viewContent'));
    };
    function renderNewRequest(el) {
      const bTot = NR_LINES.reduce((s,l) => s + (Number(l.amount)||0), 0);
      const bDiff = NR_LINES.reduce((s,l) => s + (Number(l.differenceAmount)||0), 0);
      const hd = window._nrHead || {};
      const concernsList = getUniqueConcerns();
      const supList = getCompanySuppliers(hd.company);
      const teamList = getCompanyTeams(hd.company);
      const respList = getCompanyResponsible(hd.company, hd.team);
      const qtList = getConcernQueryTypes(hd.concern);
      const visCols = hd.concern ? getOrderedVisibleScenarioMetaJs(NR_LINES.map(l => resolveScenarioRuleJs(l.typeRequest, 'Request', hd.concern))) : [];
      const cellOptAttr = (mode, meta) => {
        const tip = (mode === 'required' ? 'Required' : 'Optional') + ' · ' + meta.dataType + (meta.maxDigitsOrLimit ? ' (' + meta.maxDigitsOrLimit + ')' : '');
        return (mode === 'required' ? 'required style="width:100%;" ' : 'style="width:100%;border-style:dashed;" ') + 'title="' + esc(tip) + '"';
      };
      const metaHint = (typeR, key) => {
        const m = resolveFieldMetaJs(typeR, 'Request', hd.concern, key);
        return '<div style="font-size:9px;color:#64748b;margin-top:2px;">' + esc(m.dataType) + (m.maxDigitsOrLimit ? ' · ' + esc(m.maxDigitsOrLimit) : '') + '</div>';
      };
      const renderDynamicReqCell = (l, i, colKey, rule) => {
        const mode = rule[colKey] || 'required';
        if (mode === 'hidden') return '<span style="color:#94a3b8;font-size:10px;font-style:italic;">—</span>';
        const m = resolveFieldMetaJs(l.typeRequest, 'Request', hd.concern, colKey);
        if (colKey === 'browseLinkPdf') {
          const pendingBsk = (WB.basketFiles || []).filter(f => f.status !== 'assigned');
          return '<div class="nq-pdf-cell '+(l.basketFileId?'ok':'')+'" title="BasketFilePicker — load files strictly from Document Basket">' +
            '<select style="width:100%;font-size:10px;" '+(mode==='required'?'required':'')+' onchange="window.pickNrFromBasket('+i+',this.value)">' +
              '<option value="">'+(pendingBsk.length ? 'Pick from Basket ('+pendingBsk.length+')...' : 'Basket empty')+'</option>' +
              pendingBsk.map(bf=>'<option value="'+esc(bf.id)+'" '+(l.basketFileId===bf.id?'selected':'')+'>'+esc(bf.fileName)+'</option>').join('') +
            '</select>' +
            (l.pdfFileName?'<div style="font-size:9px;color:#15803d;font-weight:700;overflow:hidden;text-overflow:ellipsis;white-space:nowrap;">Basket: '+esc(l.pdfFileName)+'</div>':'') +
          '</div>';
        }
        if (colKey === 'nInvoice') return '<input value="'+esc(l.nInvoice)+'" oninput="NR_LINES['+i+'].nInvoice=this.value" '+cellOptAttr(mode, m)+' />' + metaHint(l.typeRequest, 'nInvoice');
        if (colKey === 'dateInvoice') return '<input type="date" value="'+esc(l.dateInvoice)+'" oninput="NR_LINES['+i+'].dateInvoice=this.value" '+cellOptAttr(mode, m)+' />' + metaHint(l.typeRequest, 'dateInvoice');
        if (colKey === 'amount') return '<input type="number" step="0.01" value="'+esc(l.amount)+'" oninput="NR_LINES['+i+'].amount=this.value" '+cellOptAttr(mode, m)+' />' + metaHint(l.typeRequest, 'amount');
        if (colKey === 'jobNumber') return '<input value="'+esc(l.jobNumber)+'" oninput="NR_LINES['+i+'].jobNumber=this.value" '+cellOptAttr(mode, m)+' />' + metaHint(l.typeRequest, 'jobNumber');
        if (colKey === 'typeCharge') return '<select onchange="NR_LINES['+i+'].typeCharge=this.value" '+cellOptAttr(mode, m)+'><option value="">Select...</option>'+WB.chargeTypes.map(ct=>'<option '+(l.typeCharge===ct.typeCharge?'selected':'')+'>'+esc(ct.typeCharge)+'</option>').join('')+'</select>';
        if (colKey === 'differenceAmount') return '<input type="number" step="0.01" value="'+esc(l.differenceAmount)+'" oninput="NR_LINES['+i+'].differenceAmount=this.value" '+cellOptAttr(mode, m)+' />' + metaHint(l.typeRequest, 'differenceAmount');
        const cc = countChars(l.comment);
        return '<textarea rows="2" '+(mode==='required'?'required':'')+' placeholder="'+(mode==='required'?'Audit comment (min '+MIN_COMMENT_CHARS+' chars)...':'Optional audit comment...')+'" oninput="NR_LINES['+i+'].comment=this.value;window.updateCharCounter(this.value,\\'nrCc_'+i+'\\')" style="width:100%;resize:vertical;">'+esc(l.comment||'')+'</textarea><div id="nrCc_'+i+'" class="mono" style="font-size:10px;font-weight:700;text-align:right;color:'+(cc>=MIN_COMMENT_CHARS||mode==='optional'?'#15803d':'#b91c1c')+';">'+cc+' / '+MIN_COMMENT_CHARS+' chars'+(mode==='optional'?' (Opt)':'')+'</div>';
      };
      el.innerHTML = \`
        <form id="nrForm">
          <div class="panel">
            <div class="panel-head">
              <div><h3>NEW REQUEST · Frozen Header</h3><p>Generates 10-char YYMMDD0001 ID · Select Concern first to reveal only exigible/optional cells · Company cascades Suppliers</p></div>
              <div style="display:flex;align-items:center;gap:8px;flex-wrap:wrap;">
                <span class="mono" style="font-size:11px;color:#bfdbfe;">Seq #\${String((WB.requestSeqCounter||0)+1).padStart(5,'0')} · Total \${bTot.toFixed(2)} · Var \${bDiff.toFixed(2)}</span>
                <button type="button" class="btn-dark" onclick="returnToDashboard()">&larr; Return to Dashboard</button>
                <button type="submit" class="btn-primary" \${!hd.concern?'disabled':''}>Save Request (\${NR_LINES.length})</button>
              </div>
            </div>
            <div style="padding:12px 14px;">
              <div id="nrMsg"></div>
              <div class="grid-6" style="display:grid;grid-template-columns:repeat(6,minmax(0,1fr));gap:10px;">
                <div class="field"><label>1. Concern (Controls Rules) *</label><select id="nrConcern" required onchange="window.setNrConcern(this.value)"><option value="">Select Concern...</option>\${concernsList.map(cn=>'<option value="'+esc(cn)+'" '+(hd.concern===cn?'selected':'')+'>'+esc(cn)+'</option>').join('')}</select></div>
                <div class="field"><label>2. Lines *</label><select id="nrCount">\${Array.from({length:20},(_,i)=>i+1).map(n=>'<option value="'+n+'" '+(NR_LINES.length===n?'selected':'')+'>'+n+'</option>').join('')}</select></div>
                <div class="field"><label>3. Company *</label><select id="nrComp" required onchange="window.setNrCompany(this.value)"><option value="">Select...</option>\${WB.companies.map(c=>'<option value="'+esc(c.company)+'" '+(hd.company===c.company?'selected':'')+'>'+esc(c.company)+'</option>').join('')}</select></div>
                <div class="field"><label>4. Supplier (By Co. · A–Z) *</label>\${renderSuppAzSelectHtml('nr', 'nrSupp', hd.company ? supList : [], hd.supplier, { disabled: !hd.company, required: true, emptyLabel: !hd.company ? 'Select Company first...' : (supList.length ? 'Select...' : 'No supplier for Co.'), onChange: 'window.syncNrHead()' })}</div>
                <div class="field"><label>5. Team *</label><select id="nrTeam" required onchange="window.setNrTeam(this.value)"><option value="">Select...</option>\${teamList.map(t=>'<option value="'+esc(t.codeAzyra)+'" '+(hd.team===t.codeAzyra?'selected':'')+'>'+esc(t.codeAzyra)+'</option>').join('')}</select></div>
                <div class="field"><label>6. Responsable *</label><select id="nrResp" required onchange="window.syncNrHead()"><option value="">Select...</option>\${respList.map(r=>'<option value="'+esc(r.responsible)+'" '+(hd.responsable===r.responsible?'selected':'')+'>'+esc(r.responsible)+'</option>').join('')}</select></div>
              </div>
            </div>
          </div>
          \${!hd.concern ? \`
            <div class="panel" style="padding:26px;text-align:center;">
              <strong style="font-size:13px;color:#0f172a;display:block;margin-bottom:4px;">Select "1. Concern" Above to Unlock Request Fields</strong>
              <span style="font-size:11px;color:#64748b;">Per Scenario Matrix rules, Concern hides irrelevant columns and places required priority fields first.</span>
            </div>
          \` : \`
            <div class="panel"><div class="table-scroll"><table>
              <thead><tr><th style="width:36px;">#</th><th style="min-width:130px;">Type Request *</th>\${visCols.map(vc=>'<th style="min-width:'+(vc.key==='comment'?'200px':vc.key==='browseLinkPdf'?'180px':'110px')+';">'+esc(vc.shortHeader)+' '+(vc.mode==='required'?'<span style="color:#fca5a5;">*</span>':'<span style="color:#93c5fd;font-size:9px;">(Opt)</span>')+'<div style="font-size:9px;font-weight:500;color:#cbd5e1;">'+esc(vc.defaultDataType)+'</div></th>').join('')}</tr></thead>
              <tbody>\${NR_LINES.map((l,i)=>{
                const rule = resolveScenarioRuleJs(l.typeRequest, 'Request', hd.concern);
                return '<tr><td>'+(i+1)+'</td><td><select onchange="window.setNrTypeRequest('+i+',this.value)" required style="width:100%;"><option value="">Select...</option>'+qtList.map(qt=>'<option '+(l.typeRequest===qt.typeQuery?'selected':'')+'>'+esc(qt.typeQuery)+'</option>').join('')+'</select></td>'+visCols.map(vc=>'<td>'+renderDynamicReqCell(l, i, vc.key, rule)+'</td>').join('')+'</tr>';
              }).join('')}</tbody>
            </table></div></div>
          \`}
        </form>
      \`;
      const nrCntEl = document.getElementById('nrCount');
      if (nrCntEl) nrCntEl.onchange = (e) => { window.syncNrHead(); const n = Number(e.target.value); while(NR_LINES.length<n) NR_LINES.push(emptyNrLine()); NR_LINES=NR_LINES.slice(0,n); renderActiveView(el); };
      document.getElementById('nrForm').onsubmit = async (e) => {
        e.preventDefault();
        window.syncNrHead();
        const msgEl = document.getElementById('nrMsg');
        const concern = document.getElementById('nrConcern')?.value || '';
        if (!concern) { if (msgEl) msgEl.innerHTML = '<div class="alert alert-err">Please select 1. Concern first to apply Scenario Matrix rules.</div>'; return; }
        const company = document.getElementById('nrComp').value, supplier = document.getElementById('nrSupp').value, team = document.getElementById('nrTeam').value, responsable = document.getElementById('nrResp').value;
        const supNorm = String(supplier || '').trim().toLowerCase();
        const seenInv = new Set();
        for (let i = 0; i < NR_LINES.length; i++) {
          const ln = NR_LINES[i], rule = resolveScenarioRuleJs(ln.typeRequest, 'Request', concern);
          if (rule.browseLinkPdf === 'required' && !String(ln.browseLinkPdf||'').trim()) { if (msgEl) msgEl.innerHTML = '<div class="alert alert-err">Line #' + (i + 1) + ': PDF attachment or link is required by Scenario Matrix.</div>'; return; }
          if (rule.nInvoice === 'required' && !String(ln.nInvoice||'').trim()) { if (msgEl) msgEl.innerHTML = '<div class="alert alert-err">Line #' + (i + 1) + ': Invoice number is required by Scenario Matrix.</div>'; return; }
          const invNorm = String(ln.nInvoice || '').trim().toLowerCase();
          if (rule.nInvoice !== 'hidden' && invNorm && supNorm) {
            if (seenInv.has(invNorm)) { if (msgEl) msgEl.innerHTML = '<div class="alert alert-err">Line #' + (i + 1) + ': Duplicate N° Invoice "' + esc(ln.nInvoice) + '" inside batch for supplier "' + esc(supplier) + '".</div>'; return; }
            seenInv.add(invNorm);
            const dupExist = (WB.drafts || []).some(d => String(d.supplier||'').trim().toLowerCase() === supNorm && String(d.invoiceCreditNo||'').trim().toLowerCase() === invNorm)
              || (WB.queries || []).some(q => String(q.supplier||'').trim().toLowerCase() === supNorm && String(q.nInvoice||'').trim().toLowerCase() === invNorm)
              || (WB.requests || []).some(r => String(r.supplier||'').trim().toLowerCase() === supNorm && String(r.nInvoice||'').trim().toLowerCase() === invNorm);
            if (dupExist) { if (msgEl) msgEl.innerHTML = '<div class="alert alert-err">Line #' + (i + 1) + ': N° Invoice "' + esc(ln.nInvoice) + '" already exists for supplier "' + esc(supplier) + '" across Drafts/Queries/Requests.</div>'; return; }
          }
          if (rule.dateInvoice === 'required' && !String(ln.dateInvoice||'').trim()) { if (msgEl) msgEl.innerHTML = '<div class="alert alert-err">Line #' + (i + 1) + ': Invoice date is required by Scenario Matrix.</div>'; return; }
          if (rule.amount === 'required' && (ln.amount === '' || ln.amount === undefined)) { if (msgEl) msgEl.innerHTML = '<div class="alert alert-err">Line #' + (i + 1) + ': Billed amount is required by Scenario Matrix.</div>'; return; }
          if (rule.jobNumber === 'required' && !String(ln.jobNumber||'').trim()) { if (msgEl) msgEl.innerHTML = '<div class="alert alert-err">Line #' + (i + 1) + ': Job number is required by Scenario Matrix.</div>'; return; }
          if (rule.typeCharge === 'required' && !String(ln.typeCharge||'').trim()) { if (msgEl) msgEl.innerHTML = '<div class="alert alert-err">Line #' + (i + 1) + ': Charge type is required by Scenario Matrix.</div>'; return; }
          if (rule.differenceAmount === 'required' && (ln.differenceAmount === '' || ln.differenceAmount === undefined)) { if (msgEl) msgEl.innerHTML = '<div class="alert alert-err">Line #' + (i + 1) + ': Difference amount is required by Scenario Matrix.</div>'; return; }
          if (rule.comment === 'required') {
            const cc = countChars(ln.comment);
            if (cc < MIN_COMMENT_CHARS) {
              if (msgEl) msgEl.innerHTML = '<div class="alert alert-err">Line #' + (i + 1) + ': Audit comment must contain at least ' + MIN_COMMENT_CHARS + ' characters (currently ' + cc + ').</div>';
              return;
            }
          }
        }
        try {
          const idRequest = await sbAllocateTicketId('request');
          WB.requestSeqCounter = (WB.requestSeqCounter || 0) + 1;
          const now = new Date(), stamp = now.toISOString().replace('T',' ').slice(0,19);
          const created = NR_LINES.map((l,idx) => {
            const rule = resolveScenarioRuleJs(l.typeRequest, 'Request', concern);
            const amt = rule.amount === 'hidden' ? 0 : (Number(l.amount) || 0);
            const stdPdf = fmtRequestPdfName({ company, supplier, dateInvoice: l.dateInvoice, jobNumber: l.jobNumber, idRequest, amount: amt });
            return { id:'rql-'+Date.now()+'-'+idx, idRequest, dateHourRequest: stamp, company, supplier, team, responsable, numberDocuments:NR_LINES.length, numberInvoicesRequest:NR_LINES.length, browseLinkPdf:rule.browseLinkPdf==='hidden'?'':l.browseLinkPdf, pdfId:rule.browseLinkPdf==='hidden'?undefined:(l.pdfId||undefined), pdfFileName:stdPdf, nInvoice:rule.nInvoice==='hidden'?'':l.nInvoice, dateInvoice:rule.dateInvoice==='hidden'?'':l.dateInvoice, amount:amt, typeRequest:l.typeRequest, concern:concern||'', jobNumber:rule.jobNumber==='hidden'?'':l.jobNumber, typeCharge:rule.typeCharge==='hidden'?'':l.typeCharge, differenceAmount:rule.differenceAmount==='hidden'?0:(Number(l.differenceAmount)||0), comment:rule.comment==='hidden'?'':String(l.comment||'').trim(), statut:'New', createdBy: CURRENT_USER.displayName, statusHistory: [{ id:'sh-req-'+Date.now()+'-'+idx, fromStatus:'Created', toStatus:'New', changedAt: stamp, changedBy: CURRENT_USER.displayName, note: 'New Request Registered (' + (l.nInvoice || idRequest) + ')' }] };
          });
          await sbInsertRequests(created);
          const bskIds = NR_LINES.map(l => l.basketFileId).filter(Boolean);
          if (bskIds.length) await sbAssignBasketFiles(bskIds, 'Request', idRequest);
          WB.requests = WB.requests || [];
          const beh = WB.behaviorSettings || DEFAULT_BEHAVIOR;
          if (beh.newItemPosition === 'end') WB.requests.push(...created); else WB.requests.unshift(...created);
          SELECTED_REQUEST = created[0] || null;
          window._nrHead = { concern:'', company:'', supplier:'', team:'', responsable:'' };
          NR_LINES = [emptyNrLine()];
          ACTIVE_SCREEN = (beh.postAddTargetScreen && beh.postAddTargetScreen !== 'stay') ? beh.postAddTargetScreen : 'request_followup';
          render();
        } catch (dbErr) {
          if (msgEl) msgEl.innerHTML = '<div class="alert alert-err">' + esc(dbErr && dbErr.message ? dbErr.message : 'Failed to save request.') + '</div>';
        }
      };
    }
    window.pickNrFromBasket = (i, bfId) => {
      if (!NR_LINES[i]) return;
      const bf = (WB.basketFiles || []).find(x => x.id === bfId);
      if (!bf) {
        NR_LINES[i].basketFileId = '';
        NR_LINES[i].browseLinkPdf = '';
        NR_LINES[i].pdfId = '';
        NR_LINES[i].pdfFileName = '';
      } else {
        NR_LINES[i].basketFileId = bf.id;
        NR_LINES[i].browseLinkPdf = bf.storagePath || ('basket/' + bf.fileName);
        NR_LINES[i].pdfId = bf.pdfId || '';
        NR_LINES[i].pdfFileName = bf.fileName;
      }
      renderActiveView(document.getElementById('viewContent'));
    };
    window.browseNrPdf = (i) => { const f = document.getElementById('nrFile_' + i); if (f) f.click(); };
    window.dragNrPdf = (e, i, enter) => {
      e.preventDefault(); e.stopPropagation();
      if (enter && e.dataTransfer) e.dataTransfer.dropEffect = 'copy';
      const box = document.getElementById('nrDrop_' + i);
      if (box) box.classList.toggle('over', enter);
    };
    async function attachNrPdfFile(i, f) {
      if (!f) return;
      const msgEl = document.getElementById('nrMsg');
      if (msgEl) msgEl.innerHTML = '';
      try {
        const res = await handlePdfFileUpload(f, 'Requests');
        if (NR_LINES[i]) {
          NR_LINES[i].browseLinkPdf = res.path;
          NR_LINES[i].pdfId = res.pdfId;
          NR_LINES[i].pdfFileName = res.fileName;
        }
        const pathIn = document.getElementById('nrPath_' + i); if (pathIn) pathIn.value = res.path;
        const box = document.getElementById('nrDrop_' + i); if (box) { box.classList.remove('over'); box.classList.add('ok'); }
        const badge = document.getElementById('nrBadge_' + i); if (badge) { badge.textContent = 'PDF: ' + res.fileName; badge.classList.remove('hidden'); }
      } catch (err) {
        if (msgEl) msgEl.innerHTML = '<div class="alert alert-err">' + esc(err && err.message ? err.message : 'Only PDF files are allowed.') + '</div>';
      }
    }
    window.dropNrPdf = async (e, i) => {
      e.preventDefault(); e.stopPropagation();
      const box = document.getElementById('nrDrop_' + i); if (box) box.classList.remove('over');
      GLOBAL_DRAG_DEPTH = 0; const ov = document.getElementById('globalDropOverlay'); if (ov) ov.classList.add('hidden');
      await attachNrPdfFile(i, extractDtFile(e.dataTransfer));
    };
    window.pickNrPdf = async (e, i) => {
      const f = e.target.files && e.target.files[0];
      e.target.value = '';
      await attachNrPdfFile(i, f);
    };

    function renderRequestFollowUp(el) {
      const reqs = WB.requests || [];
      const openRows = reqs.filter(r => String(r.statut||'').toLowerCase() !== 'closed');
      const closedRows = reqs.filter(r => String(r.statut||'').toLowerCase() === 'closed');
      const openDiff = openRows.reduce((s,r) => s + (Number(r.differenceAmount)||0), 0);
      const urgentCount = openRows.filter(r => getQuerySla(r.dateHourRequest, r.statut).level === 'critical' || String(r.statut||'').toLowerCase() === 'escalated').length;
      const avgAge = openRows.length ? Math.round(openRows.reduce((s,r) => s + getAgeDays(r.dateHourRequest), 0) / openRows.length) : 0;

      function getFilteredRfuRows() {
        const hdrQ = String(HDR_SEARCH || '').trim().toLowerCase();
        return reqs.filter(r => {
          const ag = getQuerySla(r.dateHourRequest, r.statut);
          if (hdrQ && !(r.idRequest + ' ' + r.company + ' ' + r.supplier + ' ' + r.nInvoice + ' ' + r.jobNumber + ' ' + r.responsable + ' ' + r.typeRequest + ' ' + r.statut + ' ' + (r.comment||'')).toLowerCase().includes(hdrQ)) return false;
          if (RFU_FILTERS.company && r.company !== RFU_FILTERS.company) return false;
          if (RFU_FILTERS.supplier && r.supplier !== RFU_FILTERS.supplier) return false;
          if (RFU_FILTERS.status && r.statut !== RFU_FILTERS.status) return false;
          if (RFU_FILTERS.priority !== 'ALL' && ag.level !== RFU_FILTERS.priority) return false;
          if (RFU_FILTERS.q) {
            const hay = (r.idRequest + ' ' + r.supplier + ' ' + r.nInvoice + ' ' + r.jobNumber + ' ' + r.responsable + ' ' + r.typeRequest + ' ' + (r.comment||'')).toLowerCase();
            if (!hay.includes(RFU_FILTERS.q.toLowerCase())) return false;
          }
          return true;
        });
      }
      function renderRfuTbodyHtml(list) {
        const isAdm = Boolean(CURRENT_USER && CURRENT_USER.role === 'admin');
        return list.length ? list.map(r => { const ag = getQuerySla(r.dateHourRequest, r.statut); return '<tr class="' + slaRowCls(ag.level, SELECTED_REQUEST && SELECTED_REQUEST.id===r.id) + '" onclick="selectRequestRow(\\'' + esc(r.id) + '\\')"><td class="mono locked-cell" style="font-weight:700;color:#0f766e;">' + esc(r.idRequest) + '</td><td class="mono ' + slaTxtCls(ag.level) + '">' + esc(String(r.dateHourRequest||'').slice(5,10)) + ' · ' + ag.days + 'd</td><td class="mono locked-cell">' + esc(r.company) + '</td><td class="locked-cell">' + esc(r.supplier) + '</td><td class="locked-cell">' + esc(r.responsable) + '</td><td class="locked-cell" onclick="event.stopPropagation();openPdfModal(\\'' + esc(r.idRequest) + '\\',\\'' + esc(r.browseLinkPdf) + '\\',\\'' + esc(r.pdfId||'') + '\\',\\'' + esc(r.id) + '\\')"><button class="link-btn">PDF</button></td><td class="mono locked-cell">' + esc(r.nInvoice) + '</td><td class="num locked-cell">' + Number(r.amount).toFixed(2) + '</td><td class="mono locked-cell">' + esc(r.jobNumber) + '</td><td class="num locked-cell" style="color:#b91c1c;font-weight:700;">' + Number(r.differenceAmount).toFixed(2) + '</td><td class="locked-cell">' + esc(r.comment||'—') + '</td><td onclick="event.stopPropagation();"><select style="width:100%;" onchange="updateRequestStatus(\\'' + esc(r.id) + '\\',this.value)">' + WB.statuses.map(s=>'<option '+(r.statut===s.typeStatut?'selected':'')+'>'+esc(s.typeStatut)+'</option>').join('') + '</select></td>' + (isAdm ? '<td onclick="event.stopPropagation();"><button type="button" class="btn-danger" style="padding:2px 6px;font-size:10px;" onclick="deleteRequestRecord(\\'' + esc(r.id) + '\\')">Del</button></td>' : '') + '</tr>'; }).join('') : '<tr><td colspan="' + (isAdm ? 13 : 12) + '" style="text-align:center;padding:20px;color:#64748b;">No matching requests found.</td></tr>';
      }

      const filteredRfu = getFilteredRfuRows();
      window._rfuFilteredRows = filteredRfu;

      if (!SELECTED_REQUEST && filteredRfu.length) SELECTED_REQUEST = filteredRfu[0];
      if (SELECTED_REQUEST && !reqs.some(x => x.id === SELECTED_REQUEST.id)) SELECTED_REQUEST = filteredRfu[0] || null;
      const rfuIdx = SELECTED_REQUEST ? filteredRfu.findIndex(x => x.id === SELECTED_REQUEST.id) : -1;
      const rqRows = filteredRfu.map(r=>[r.idRequest,r.dateHourRequest,r.company,r.supplier,r.responsable,r.nInvoice,r.amount,r.differenceAmount,r.jobNumber,r.comment||'',r.statut]);

      const bottomDossierHtml = (SELECTED_REQUEST && canView('pdf_split'))
        ? renderPaperDossierHtml({ kind:'request', requestObj:SELECTED_REQUEST, index: rfuIdx >= 0 ? rfuIdx : 0, total: filteredRfu.length, containerId:'rfuSplitPdf', canEdit:true })
        : '';

      el.innerHTML = \`
        <div class="ap-kpis">
          <div class="ap-kpi"><div class="lbl">Open Request Lines</div><div class="val">\${openRows.length}</div></div>
          <div class="ap-kpi"><div class="lbl">Open Request Variance</div><div class="val" style="color:#b91c1c;">\${openDiff.toLocaleString('en-US',{minimumFractionDigits:2,maximumFractionDigits:2})}</div></div>
          <div class="ap-kpi"><div class="lbl">Overdue / Escalated</div><div class="val" style="color:#b45309;">\${urgentCount}</div></div>
          <div class="ap-kpi"><div class="lbl">Avg. Request Age</div><div class="val">\${avgAge}d</div></div>
          <div class="ap-kpi"><div class="lbl">Resolved / Closed</div><div class="val" style="color:#15803d;">\${closedRows.length}</div></div>
        </div>
        <div class="panel">
          <div class="panel-head">
            <div><h3>REQUEST MANAGEMENT WORKBENCH · tblRequests (<span id="rfuCount">\${filteredRfu.length}</span>)</h3><p>Click any row to inspect Request Identification Dossier below · Use &larr;/&rarr; arrows to swipe PDFs</p></div>
            <div style="display:flex;gap:6px;flex-wrap:wrap;">\${adminImportBtn('requests')}\${exportBtns('tblRequests', 'Request Management Register', ['ID Request','Date','Co.','Supplier','Resp.','Invoice','Amount','Diff','Job','Comment','Statut'], rqRows)}</div>
          </div>
          <div class="toolbar">
            <input id="rfuQ" placeholder="Search ID Request, Invoice, Supplier, Note..." value="\${esc(RFU_FILTERS.q)}" />
            <select id="rfuComp"><option value="">All Companies</option>\${WB.companies.map(c=>'<option '+(RFU_FILTERS.company===c.company?'selected':'')+'>'+esc(c.company)+'</option>').join('')}</select>
            <select id="rfuSupp"><option value="">All Suppliers</option>\${WB.suppliers.map(s=>'<option '+(RFU_FILTERS.supplier===s.supplierName?'selected':'')+'>'+esc(s.supplierName)+'</option>').join('')}</select>
            <select id="rfuStat"><option value="">All Statuses</option>\${WB.statuses.map(s=>'<option '+(RFU_FILTERS.status===s.typeStatut?'selected':'')+'>'+esc(s.typeStatut)+'</option>').join('')}</select>
            <select id="rfuPri"><option value="ALL">Priority / Aging: All</option><option value="critical" \${RFU_FILTERS.priority==='critical'?'selected':''}>Urgent / Overdue</option><option value="warning" \${RFU_FILTERS.priority==='warning'?'selected':''}>Watchlist</option><option value="normal" \${RFU_FILTERS.priority==='normal'?'selected':''}>On Track</option><option value="closed" \${RFU_FILTERS.priority==='closed'?'selected':''}>Closed</option></select>
            <button class="btn-light" onclick="resetRfuFilters()">Reset Filters</button>
          </div>
          <div class="table-scroll">
            <table>
              <thead><tr><th style="width:11%;">ID request</th><th style="width:8%;">Date/Age</th><th style="width:5%;">Co.</th><th style="width:14%;">Supplier</th><th style="width:8%;">Resp.</th><th style="width:6%;">PDF</th><th style="width:8%;">N° inv</th><th class="num" style="width:7%;">Amount</th><th style="width:8%;">Job N°</th><th class="num" style="width:6%;">Diff</th><th style="width:9%;">Comment</th><th style="width:10%;">Statut</th>\${(CURRENT_USER && CURRENT_USER.role === 'admin') ? '<th style="width:5%;">Del</th>' : ''}</tr></thead>
              <tbody id="rfuTbody">\${renderRfuTbodyHtml(filteredRfu)}</tbody>
            </table>
          </div>
        </div>
        \${bottomDossierHtml}
      \`;
      if (SELECTED_REQUEST && canView('pdf_split')) {
        const rel = reqs.filter(x => x.idRequest === SELECTED_REQUEST.idRequest);
        if (STACK_ALL_PDFS && rel.length > 1) {
          renderStackedPdfsInto('rfuSplitPdf', rel.map((ln, idx) => ({ label: 'Invoice ' + (ln.nInvoice || '#' + (idx + 1)), title: ln.idRequest, path: ln.browseLinkPdf, pdfId: ln.pdfId, fallbackId: ln.id, fileName: ln.pdfFileName })));
        } else {
          const line = rel.find(x => x.id === ACTIVE_DOSSIER_PDF_LINE_ID) || SELECTED_REQUEST;
          renderInlinePdfInto('rfuSplitPdf', line.idRequest, line.browseLinkPdf, line.pdfId, line.id);
        }
      }
      function refreshRfuTableOnly() {
        const nextRows = getFilteredRfuRows();
        window._rfuFilteredRows = nextRows;
        const tb = document.getElementById('rfuTbody');
        const cnt = document.getElementById('rfuCount');
        if (tb) tb.innerHTML = renderRfuTbodyHtml(nextRows);
        if (cnt) cnt.textContent = String(nextRows.length);
        if (window._exportRegistry && window._exportRegistry['tblRequests']) {
          window._exportRegistry['tblRequests'].rows = nextRows.map(r=>[r.idRequest,r.dateHourRequest,r.company,r.supplier,r.responsable,r.nInvoice,r.amount,r.differenceAmount,r.jobNumber,r.comment||'',r.statut]);
        }
      }
      document.getElementById('rfuQ').oninput = (e) => { RFU_FILTERS.q = e.target.value; refreshRfuTableOnly(); };
      document.getElementById('rfuComp').onchange = (e) => { RFU_FILTERS.company = e.target.value; refreshRfuTableOnly(); };
      document.getElementById('rfuSupp').onchange = (e) => { RFU_FILTERS.supplier = e.target.value; refreshRfuTableOnly(); };
      document.getElementById('rfuStat').onchange = (e) => { RFU_FILTERS.status = e.target.value; refreshRfuTableOnly(); };
      document.getElementById('rfuPri').onchange = (e) => { RFU_FILTERS.priority = e.target.value; refreshRfuTableOnly(); };
    }
    window.resetRfuFilters = () => { RFU_FILTERS = { q:'', company:'', supplier:'', status:'', priority:'ALL' }; renderActiveView(document.getElementById('viewContent')); };
    window.selectRequestRow = (id) => { if (hasSelText()) return; DOSSIER_ERR_MSG = ''; ACTIVE_DOSSIER_PDF_LINE_ID = ''; SELECTED_REQUEST = (WB.requests || []).find(r => r.id === id) || null; renderActiveView(document.getElementById('viewContent')); };
    window.updateRequestStatus = async (id, stat) => {
      const idx = (WB.requests || []).findIndex(r => r.id === id);
      if (idx !== -1) {
        const prev = WB.requests[idx].statut || 'New';
        const noteEl = document.getElementById('rqNoteIn');
        const refEl = document.getElementById('rqRefAzIn');
        const isLiveDossier = Boolean(SELECTED_REQUEST && SELECTED_REQUEST.id === id);
        const liveComment = (noteEl && isLiveDossier) ? noteEl.value.trim() : String(WB.requests[idx].comment || '').trim();
        const liveRefAz = (refEl && isLiveDossier) ? refEl.value.trim() : String(WB.requests[idx].refAZ || '').trim();
        let histEntry = null;
        if (prev !== stat) {
          const err = validateStatusTransition(stat, liveComment, liveRefAz);
          if (err) {
            DOSSIER_ERR_MSG = err;
            SYNC_NOTICE = err;
            SELECTED_REQUEST = WB.requests[idx];
            if (TOTAL_VIEW_TARGET) window.refreshTotalViewModalBody();
            else renderActiveView(document.getElementById('viewContent'));
            return;
          }
          DOSSIER_ERR_MSG = '';
          WB.requests[idx].comment = liveComment;
          WB.requests[idx].refAZ = liveRefAz;
          WB.requests[idx].statut = stat;
          WB.requests[idx].statusHistory = WB.requests[idx].statusHistory || [];
          histEntry = { id:'sh-req-'+Date.now(), fromStatus:prev, toStatus:stat, changedAt:new Date().toISOString().replace('T',' ').slice(0,19), changedBy:CURRENT_USER?CURRENT_USER.displayName:'User', note:'Status updated' + (liveRefAz ? ' [RefAZ: ' + liveRefAz + ']' : '') + ': ' + liveComment.slice(0, 60) };
          WB.requests[idx].statusHistory.push(histEntry);
        }
        if (SELECTED_REQUEST && SELECTED_REQUEST.id === id) SELECTED_REQUEST = WB.requests[idx];
        await sbUpdateRequestAndHistory(WB.requests[idx], histEntry);
        if (TOTAL_VIEW_TARGET) window.refreshTotalViewModalBody();
        else renderActiveView(document.getElementById('viewContent'));
      }
    };
    window.saveRequestComment = async (id) => {
      const cleanId = id.replace(/^'+|'+$/g,'');
      const val = (document.getElementById('rqNoteIn')?.value || '').trim();
      const refAZ = (document.getElementById('rqRefAzIn')?.value || '').trim();
      const idx = (WB.requests || []).findIndex(r => r.id === cleanId);
      if (idx === -1) return;
      const err = validateStatusTransition(WB.requests[idx].statut || 'New', val, refAZ);
      if (err) {
        DOSSIER_ERR_MSG = err;
        const box = document.getElementById('dossierMsgBox');
        if (box) box.innerHTML = '<div class="alert alert-err">' + esc(err) + '</div>';
        return;
      }
      DOSSIER_ERR_MSG = '';
      WB.requests[idx].comment = val;
      WB.requests[idx].refAZ = refAZ;
      WB.requests[idx].statusHistory = WB.requests[idx].statusHistory || [];
      const histEntry = { id:'sh-req-'+Date.now(), fromStatus:WB.requests[idx].statut, toStatus:WB.requests[idx].statut, changedAt:new Date().toISOString().replace('T',' ').slice(0,19), changedBy:CURRENT_USER?CURRENT_USER.displayName:'User', note:'Comment updated' + (refAZ ? ' [RefAZ: ' + refAZ + ']' : '') + ': ' + val.slice(0,60) };
      WB.requests[idx].statusHistory.push(histEntry);
      SELECTED_REQUEST = WB.requests[idx];
      await sbUpdateRequestAndHistory(WB.requests[idx], histEntry);
      if (TOTAL_VIEW_TARGET) window.refreshTotalViewModalBody();
      else renderActiveView(document.getElementById('viewContent'));
    };
    window.deleteRequestRecord = async (id) => {
      if (!CURRENT_USER || CURRENT_USER.role !== 'admin') return;
      try {
        await sbDeleteRequestRecord(id);
        WB.requests = (WB.requests || []).filter(r => r.id !== id);
        if (SELECTED_REQUEST && SELECTED_REQUEST.id === id) SELECTED_REQUEST = null;
        DOSSIER_ERR_MSG = '';
        SYNC_NOTICE = 'Request line deleted.';
        render();
      } catch (err) {
        DOSSIER_ERR_MSG = (err && err.message) ? err.message : 'Failed to delete request.';
        renderActiveView(document.getElementById('viewContent'));
      }
    };

    function renderQuerySearch(el) {
      const hq = String(HDR_SEARCH || '').trim().toLowerCase();
      const rows = WB.queries.filter(r => (!hq || (r.idQuery + ' ' + r.company + ' ' + r.supplier + ' ' + r.nInvoice + ' ' + r.jobNumber + ' ' + r.responsable + ' ' + (r.comment||'')).toLowerCase().includes(hq)) && (!SEARCH_FILTERS.date || r.dateHourQuery.startsWith(SEARCH_FILTERS.date)) && (!SEARCH_FILTERS.supplier || r.supplier === SEARCH_FILTERS.supplier) && (!SEARCH_FILTERS.status || r.statut === SEARCH_FILTERS.status) && (!SEARCH_FILTERS.idQuery || r.idQuery.toLowerCase().includes(SEARCH_FILTERS.idQuery.toLowerCase())));
      window._qsFilteredRows = rows;
      if (!SELECTED_SEARCH_QUERY && rows.length) SELECTED_SEARCH_QUERY = rows[0];
      if (SELECTED_SEARCH_QUERY && !rows.some(r => r.id === SELECTED_SEARCH_QUERY.id)) SELECTED_SEARCH_QUERY = rows[0] || null;
      const qsIdx = SELECTED_SEARCH_QUERY ? rows.findIndex(r => r.id === SELECTED_SEARCH_QUERY.id) : -1;
      const sAmt = rows.reduce((a,r) => a + (Number(r.amount)||0), 0);
      const sDiff = rows.reduce((a,r) => a + (Number(r.differenceAmount)||0), 0);
      const qsRows = rows.map(q=>[q.idQuery,q.dateHourQuery,q.company,q.supplier,q.responsable,q.nInvoice,q.amount,q.differenceAmount,q.jobNumber,q.comment||'',q.statut]);
      const bottomDossierHtml = (SELECTED_SEARCH_QUERY && canView('pdf_split'))
        ? renderPaperDossierHtml({ kind:'query', queryObj:SELECTED_SEARCH_QUERY, index: qsIdx >= 0 ? qsIdx : 0, total: rows.length, containerId:'qsSplitPdf', canEdit:false })
        : '';
      el.innerHTML = \`
        <div class="panel">
          <div class="panel-head">
            <div><h3>QUERY SEARCH · tblQuerySearch (\${rows.length})</h3><p>Total Amount: \${sAmt.toFixed(2)} · Total Disputed Variance: \${sDiff.toFixed(2)} · Click row for bottom Dossier &amp; &larr;/&rarr; swipe</p></div>
            <div style="display:flex;gap:6px;flex-wrap:wrap;">
              <button type="button" class="btn-dark" onclick="returnToDashboard()">&larr; Return to Menu</button>
              <button type="button" class="btn-excel" onclick="exportQueryLogExcelWithLinks('search')">Export Excel (with File Links)</button>
              \${exportBtns('tblQuerySearch', 'Query Search Report', ['ID Query','Date','Co.','Supplier','Resp.','Invoice','Amount','Diff','Job','Comment','Statut'], qsRows)}
            </div>
          </div>
          <div class="toolbar">
            <input id="qsDate" type="date" value="\${esc(SEARCH_FILTERS.date)}" />
            <select id="qsSupp"><option value="">All Suppliers</option>\${WB.suppliers.map(s=>'<option '+(SEARCH_FILTERS.supplier===s.supplierName?'selected':'')+'>'+esc(s.supplierName)+'</option>').join('')}</select>
            <select id="qsStat"><option value="">All Statuses</option>\${WB.statuses.map(s=>'<option '+(SEARCH_FILTERS.status===s.typeStatut?'selected':'')+'>'+esc(s.typeStatut)+'</option>').join('')}</select>
            <input id="qsId" value="\${esc(SEARCH_FILTERS.idQuery)}" placeholder="2612270001" />
            <button class="btn-primary" onclick="applySearch()">Apply</button>
            <button class="btn-light" onclick="clearSearch()">Clear</button>
          </div>
          <div class="table-scroll">
            <table>
              <thead><tr><th style="width:11%;">ID query</th><th style="width:8%;">Date/Age</th><th style="width:5%;">Co.</th><th style="width:14%;">Supplier</th><th style="width:9%;">Resp.</th><th style="width:8%;">N° inv</th><th class="num" style="width:7%;">Amount</th><th class="num" style="width:7%;">Diff</th><th style="width:9%;">Job N°</th><th style="width:12%;">Comment</th><th style="width:10%;">Statut</th></tr></thead>
              <tbody>\${rows.map(r => '<tr class="' + slaRowCls(getQuerySla(r.dateHourQuery,r.statut).level, SELECTED_SEARCH_QUERY && SELECTED_SEARCH_QUERY.id===r.id) + '" onclick="selectSearchQueryRow(\\'' + esc(r.id) + '\\')"><td class="mono" style="font-weight:700;">' + esc(r.idQuery) + '</td><td class="mono">' + esc(r.dateHourQuery.slice(0,10)) + '</td><td class="mono">' + esc(r.company) + '</td><td>' + esc(r.supplier) + '</td><td>' + esc(r.responsable) + '</td><td class="mono">' + esc(r.nInvoice) + '</td><td class="num">' + Number(r.amount).toFixed(2) + '</td><td class="num" style="color:#b91c1c;font-weight:700;">' + Number(r.differenceAmount).toFixed(2) + '</td><td class="mono">' + esc(r.jobNumber) + '</td><td>' + esc(r.comment||'—') + '</td><td><strong>' + esc(r.statut) + '</strong></td></tr>').join('')}</tbody>
            </table>
          </div>
        </div>
        \${bottomDossierHtml}
      \`;
      if (SELECTED_SEARCH_QUERY && canView('pdf_split')) {
        const rel = WB.queries.filter(x => x.idQuery === SELECTED_SEARCH_QUERY.idQuery);
        if (STACK_ALL_PDFS && rel.length > 1) {
          renderStackedPdfsInto('qsSplitPdf', rel.map((ln, idx) => ({ label: 'Invoice ' + (ln.nInvoice || '#' + (idx + 1)), title: ln.idQuery, path: ln.browseLinkPdf, pdfId: ln.pdfId, fallbackId: ln.id, fileName: ln.pdfFileName })));
        } else {
          const line = rel.find(x => x.id === ACTIVE_DOSSIER_PDF_LINE_ID) || SELECTED_SEARCH_QUERY;
          renderInlinePdfInto('qsSplitPdf', line.idQuery, line.browseLinkPdf, line.pdfId, line.id);
        }
      }
    }
    window.selectSearchQueryRow = (id) => { if (hasSelText()) return; ACTIVE_DOSSIER_PDF_LINE_ID = ''; SELECTED_SEARCH_QUERY = WB.queries.find(q => q.id === id) || null; renderActiveView(document.getElementById('viewContent')); };
    window.applySearch = () => { SEARCH_FILTERS = { date:document.getElementById('qsDate').value, supplier:document.getElementById('qsSupp').value, status:document.getElementById('qsStat').value, idQuery:document.getElementById('qsId').value.trim() }; render(); };
    window.clearSearch = () => { SEARCH_FILTERS = { date:'', supplier:'', status:'', idQuery:'' }; render(); };

    function renderUnposted(el) {
      const hq = String(HDR_SEARCH || '').trim().toLowerCase();
      const list = WB.unposted.filter(r => !hq || (r.Ledger + ' ' + r.TransactionDescription + ' ' + r.TheirReference + ' ' + r.Name + ' ' + r.CompanyCode + ' ' + r.OurReference).toLowerCase().includes(hq));
      const uRows = list.map(r=>[r.Ledger,r.TransactionDescription,r.TheirReference,r.Queried,r.Name,r.AccountNumberSource,r.CreatedDate,r.Date,r.CompanyCode,r.OurReference]);
      el.innerHTML = \`
        <div class="panel">
          <div class="panel-head"><h3>Unposted Transactions (\${list.length})</h3><div style="display:flex;gap:6px;flex-wrap:wrap;"><button class="btn-primary" onclick="runSqlRefresh()">Refresh SQL</button>\${adminImportBtn('unposted')}\${exportBtns('Unposted', 'Unposted Transactions', ['Ledger','Description','TheirRef','Queried','Name','AccountSrc','Created','Date','Co.','OurRef'], uRows)}</div></div>
          <div class="table-scroll">
            <table>
              <thead><tr><th style="width:9%;">Ledger</th><th style="width:14%;">Description</th><th style="width:11%;">TheirRef</th><th style="width:6%;">Queried</th><th style="width:16%;">Name</th><th style="width:9%;">AccountSrc</th><th style="width:9%;">Created</th><th style="width:9%;">Date</th><th style="width:7%;">Co.</th><th style="width:10%;">OurRef</th></tr></thead>
              <tbody>\${list.length ? list.map(r=>'<tr><td>'+esc(r.Ledger)+'</td><td>'+esc(r.TransactionDescription)+'</td><td class="mono">'+esc(r.TheirReference)+'</td><td>'+esc(r.Queried)+'</td><td>'+esc(r.Name)+'</td><td class="mono">'+esc(r.AccountNumberSource)+'</td><td class="mono">'+esc(r.CreatedDate)+'</td><td class="mono">'+esc(r.Date)+'</td><td class="mono">'+esc(r.CompanyCode)+'</td><td class="mono">'+esc(r.OurReference)+'</td></tr>').join('') : '<tr><td colspan="10" style="text-align:center;padding:24px;">Click Refresh SQL to extract or refine search.</td></tr>'}</tbody>
            </table>
          </div>
        </div>
      \`;
    }
    window.runSqlRefresh = () => { runExtractUnpostedALL3(); render(); };

    function renderIdentification(el, ent) {
      const rawList = ent === 'ie' ? WB.identificationIE : ent === 'uk' ? WB.identificationUK : WB.identificationEFS;
      const hq = String(HDR_SEARCH || '').trim().toLowerCase();
      const list = rawList.filter(r => !hq || (r.OurReference + ' ' + r.TheirReference + ' ' + r.Name + ' ' + r.CompanyCode + ' ' + r.QueryN + ' ' + r.JobNumber).toLowerCase().includes(hq));
      const tbl = ent === 'ie' ? 'IFQueryIE' : ent === 'uk' ? 'IFQueryUK' : 'IFQueryEFS';
      const idRows = list.map(r=>[r.OurReference,r.TheirReference,r.Date,r.CreatedDate,r.CompanyCode,r.Name,r.QueryN,r.Responsable,r.JobNumber,r.TypeQuery,r.Statut,r.push1]);
      el.innerHTML = \`
        <div class="panel">
          <div class="panel-head"><h3>\${tbl} (\${list.length} records)</h3><div style="display:flex;gap:6px;flex-wrap:wrap;">\${adminImportBtn('identification_' + ent)}\${exportBtns(tbl, tbl + ' Register', ['OurRef','TheirRef','Date','Created','Co.','Supplier','Query N','Resp.','Job','Type Query','Statut','push1'], idRows)}</div></div>
          <div class="table-scroll"><table>
            <thead><tr><th style="width:8%;">OurRef</th><th style="width:8%;">TheirRef</th><th style="width:6%;">Date</th><th style="width:5%;">Co.</th><th style="width:13%;">Supplier</th><th style="width:9%;">Query N</th><th style="width:10%;">Resp.</th><th style="width:8%;">Job N°</th><th style="width:11%;">Type Query</th><th style="width:10%;">Statut</th><th style="width:6%;">push1</th><th style="width:6%;">push2</th></tr></thead>
            <tbody>\${list.map(r=>'<tr><td class="mono locked-cell">'+esc(r.OurReference)+'</td><td class="mono locked-cell">'+esc(r.TheirReference)+'</td><td class="mono locked-cell">'+esc(r.Date)+'</td><td class="mono locked-cell">'+esc(r.CompanyCode)+'</td><td class="locked-cell">'+esc(r.Name)+'</td><td><input value="'+esc(r.QueryN)+'" onchange="updId(\\''+ent+'\\',\\''+r.id+'\\',\\'QueryN\\',this.value)" style="width:100%;" /></td><td><select onchange="updId(\\''+ent+'\\',\\''+r.id+'\\',\\'Responsable\\',this.value)" style="width:100%;"><option value="">—</option>'+WB.responsible.map(x=>'<option '+(r.Responsable===x.responsible?'selected':'')+'>'+esc(x.responsible)+'</option>').join('')+'</select></td><td><input value="'+esc(r.JobNumber)+'" onchange="updId(\\''+ent+'\\',\\''+r.id+'\\',\\'JobNumber\\',this.value)" style="width:100%;" /></td><td><select onchange="updId(\\''+ent+'\\',\\''+r.id+'\\',\\'TypeQuery\\',this.value)" style="width:100%;"><option value="">—</option>'+WB.queryTypes.map(x=>'<option '+(r.TypeQuery===x.typeQuery?'selected':'')+'>'+esc(x.typeQuery)+'</option>').join('')+'</select></td><td><select onchange="updId(\\''+ent+'\\',\\''+r.id+'\\',\\'Statut\\',this.value)" style="width:100%;"><option value="">—</option>'+WB.statuses.map(x=>'<option '+(r.Statut===x.typeStatut?'selected':'')+'>'+esc(x.typeStatut)+'</option>').join('')+'</select></td><td><input value="'+esc(r.push1)+'" onchange="updId(\\''+ent+'\\',\\''+r.id+'\\',\\'push1\\',this.value)" style="width:100%;" /></td><td><input value="'+esc(r.push2)+'" onchange="updId(\\''+ent+'\\',\\''+r.id+'\\',\\'push2\\',this.value)" style="width:100%;" /></td></tr>').join('')}</tbody>
          </table></div>
        </div>
      \`;
    }
    window.updId = async (ent, id, field, val) => { const list = ent === 'ie' ? WB.identificationIE : ent === 'uk' ? WB.identificationUK : WB.identificationEFS; const row = list.find(x => x.id === id); if (row) { row[field] = val; await sbUpdateIdentificationRow(ent, row); } };

    window.loadAzyraSchemaIndex = async () => {
      SQL_SCHEMA_MSG = 'Loading schema index...';
      renderActiveView(document.getElementById('viewContent'));
      const candidates = ['./public/assets/azyra_schema_index.json', './assets/azyra_schema_index.json', '/assets/azyra_schema_index.json'];
      for (const url of candidates) {
        try {
          const r = await fetch(url);
          if (r.ok) {
            SQL_SCHEMA_INDEX = await r.json();
            const tbls = Object.keys((SQL_SCHEMA_INDEX && SQL_SCHEMA_INDEX.tables) || SQL_SCHEMA_INDEX || {});
            SQL_SCHEMA_MSG = 'Loaded ' + tbls.length + ' SQL Server tables from ' + url;
            renderActiveView(document.getElementById('viewContent'));
            return;
          }
        } catch (_e) {}
      }
      SQL_SCHEMA_MSG = 'Could not auto-fetch azyra_schema_index.json (file:// mode). Upload your JSON/CSV table-headers file below.';
      renderActiveView(document.getElementById('viewContent'));
    };

    window.uploadSqlSchemaFile = async (e) => {
      const f = e.target.files && e.target.files[0];
      e.target.value = '';
      if (!f) return;
      try {
        const text = await f.text();
        if (f.name.toLowerCase().endsWith('.json')) {
          SQL_SCHEMA_INDEX = JSON.parse(text);
        } else {
          const tables = {};
          text.split(/\\r?\\n/).slice(1).forEach(line => {
            const parts = line.split(',');
            const tbl = String(parts[0] || '').replace(/^"|"$/g, '').trim();
            const col = String(parts[1] || '').replace(/^"|"$/g, '').trim();
            if (!tbl || !col) return;
            if (!tables[tbl]) tables[tbl] = [];
            if (!tables[tbl].includes(col)) tables[tbl].push(col);
          });
          SQL_SCHEMA_INDEX = { tables };
        }
        const tbls = Object.keys((SQL_SCHEMA_INDEX && SQL_SCHEMA_INDEX.tables) || SQL_SCHEMA_INDEX || {});
        SQL_SCHEMA_MSG = 'Imported ' + tbls.length + ' tables from ' + f.name;
      } catch (err) {
        SQL_SCHEMA_MSG = 'Failed to parse schema file: ' + ((err && err.message) || 'invalid format');
      }
      renderActiveView(document.getElementById('viewContent'));
    };

    window.exportSqlSelectedHeadersCsv = () => {
      if (!SQL_SEL_TABLE || !SQL_SEL_COLS.length) return;
      const csv = SQL_SEL_COLS.map(c => '"' + String(c).replace(/"/g, '""') + '"').join(',') + '\\r\\n';
      const blob = new Blob([csv], { type: 'text/csv;charset=utf-8;' });
      const a = document.createElement('a');
      a.href = URL.createObjectURL(blob);
      a.download = SQL_SEL_TABLE + '_selected_headers.csv';
      a.click();
    };

    function renderSqlConfig(el) {
      const rawTables = (SQL_SCHEMA_INDEX && (SQL_SCHEMA_INDEX.tables || SQL_SCHEMA_INDEX)) || {};
      const tableNames = Object.keys(rawTables).filter(k => k !== 'meta' && Array.isArray(rawTables[k]) || (rawTables[k] && Array.isArray(rawTables[k].columns))).sort();
      const sq = String(SQL_SCHEMA_SEARCH || '').trim().toLowerCase();
      const matchedTables = sq ? tableNames.filter(t => t.toLowerCase().includes(sq)).slice(0, 100) : tableNames.slice(0, 100);
      const activeCols = SQL_SEL_TABLE && rawTables[SQL_SEL_TABLE]
        ? (Array.isArray(rawTables[SQL_SEL_TABLE]) ? rawTables[SQL_SEL_TABLE] : (rawTables[SQL_SEL_TABLE].columns || []))
        : [];
      const colNames = activeCols.map(c => typeof c === 'string' ? c : (c.name || c.column || String(c)));

      el.innerHTML = '<div class="grid-2" style="margin-bottom:14px;">' +
        '<form id="sqlCfgForm" class="panel">' +
          '<div class="panel-head"><h3>DetailSQL · Server Connection</h3><button type="submit" class="btn-primary">Save</button></div>' +
          '<div style="padding:14px;display:flex;flex-direction:column;gap:8px;">' +
            '<div class="field"><label>Server Name</label><input id="sqS" value="' + esc(WB.detailSQL.serverName) + '" placeholder="SQL-PROD-01" /></div>' +
            '<div class="field"><label>DB Name</label><input id="sqD" value="' + esc(WB.detailSQL.dbName) + '" placeholder="AzyraDB" /></div>' +
            '<div class="field"><label>Username</label><input id="sqU" value="' + esc(WB.detailSQL.username) + '" /></div>' +
            '<div class="field"><label>Password (never stored in HTML)</label><input id="sqP" type="password" placeholder="••••••••" /></div>' +
          '</div>' +
        '</form>' +
        '<div class="panel">' +
          '<div class="panel-head"><h3>ExtractUnpostedALL3</h3><button class="btn-primary" onclick="runSqlRefresh()">Run</button></div>' +
          '<div style="padding:14px;"><p style="font-size:12px;color:#334155;">Dispatches SQL staging rows into IE (BBL), UK (BBL/1), and EFS.</p>' +
            '<div style="display:flex;gap:8px;flex-wrap:wrap;margin-top:10px;">' +
              '<button type="button" class="btn-excel" onclick="window.loadAzyraSchemaIndex()">Load Local SQL Schema Index</button>' +
              '<button type="button" class="btn-light" onclick="document.getElementById(\\'sqlSchFileIn\\').click()">Upload Table Headers CSV/JSON</button>' +
              '<input id="sqlSchFileIn" type="file" accept=".json,.csv" class="hidden" onchange="window.uploadSqlSchemaFile(event)" />' +
            '</div>' +
            (SQL_SCHEMA_MSG ? '<div class="alert alert-ok" style="margin-top:10px;font-size:11px;">' + esc(SQL_SCHEMA_MSG) + '</div>' : '') +
          '</div>' +
        '</div>' +
      '</div>' +
      '<div class="panel">' +
        '<div class="panel-head"><h3>SQL Server Table &amp; Header Extractor (' + tableNames.length + ' tables indexed)</h3>' +
          '<div style="display:flex;gap:6px;align-items:center;">' +
            '<input style="width:220px;font-size:11px;padding:3px 7px;color:#0f172a;background:#fff;border-radius:4px;" placeholder="Search table name..." value="' + esc(SQL_SCHEMA_SEARCH) + '" oninput="SQL_SCHEMA_SEARCH=this.value;renderActiveView(document.getElementById(\\'viewContent\\'))" />' +
            (SQL_SEL_TABLE && SQL_SEL_COLS.length ? '<button type="button" class="btn-excel" style="padding:3px 9px;font-size:11px;" onclick="window.exportSqlSelectedHeadersCsv()">Export Selected Headers (' + SQL_SEL_COLS.length + ')</button>' : '') +
          '</div>' +
        '</div>' +
        '<div style="display:grid;grid-template-columns:300px 1fr;min-height:320px;">' +
          '<div style="border-right:1px solid #cbd5e1;max-height:400px;overflow-y:auto;padding:6px;background:#f8fafc;">' +
            (matchedTables.length ? matchedTables.map(t => '<button type="button" onclick="SQL_SEL_TABLE=\\'' + esc(t).replace(/\\x27/g, "\\\\'") + '\\';SQL_SEL_COLS=[];renderActiveView(document.getElementById(\\'viewContent\\'))" style="display:block;width:100%;text-align:left;padding:5px 8px;margin-bottom:2px;border:0;border-radius:4px;font-size:11px;font-family:monospace;cursor:pointer;background:' + (SQL_SEL_TABLE === t ? '#1d4ed8' : 'transparent') + ';color:' + (SQL_SEL_TABLE === t ? '#fff' : '#0f172a') + ';">' + esc(t) + '</button>').join('') : '<div style="padding:14px;font-size:11px;color:#64748b;">Click "Load Local SQL Schema Index" or upload your SQL_Server_Table_Headers CSV/JSON above.</div>') +
          '</div>' +
          '<div style="padding:12px;max-height:400px;overflow-y:auto;">' +
            (!SQL_SEL_TABLE
              ? '<div style="font-size:12px;color:#64748b;">Select a table on the left to browse its columns and extract selected headers to Excel/CSV.</div>'
              : '<div style="display:flex;justify-content:space-between;align-items:center;margin-bottom:8px;"><strong class="mono">' + esc(SQL_SEL_TABLE) + ' (' + colNames.length + ' headers)</strong><div style="display:flex;gap:5px;"><button type="button" class="btn-light" style="font-size:10px;padding:2px 7px;" onclick="SQL_SEL_COLS=' + esc(JSON.stringify(colNames)) + ';renderActiveView(document.getElementById(\\'viewContent\\'))">Select All</button><button type="button" class="btn-light" style="font-size:10px;padding:2px 7px;" onclick="SQL_SEL_COLS=[];renderActiveView(document.getElementById(\\'viewContent\\'))">Clear</button></div></div>' +
                '<div style="display:grid;grid-template-columns:repeat(auto-fill,minmax(190px,1fr));gap:5px;">' +
                  colNames.map(c => '<label style="display:flex;align-items:center;gap:5px;font-size:11px;padding:4px 7px;border:1px solid #cbd5e1;border-radius:4px;background:#fff;cursor:pointer;"><input type="checkbox" ' + (SQL_SEL_COLS.includes(c) ? 'checked' : '') + ' onchange="if(this.checked){if(!SQL_SEL_COLS.includes(\\'' + esc(c).replace(/\\x27/g, "\\\\'") + '\\'))SQL_SEL_COLS.push(\\'' + esc(c).replace(/\\x27/g, "\\\\'") + '\\');}else{SQL_SEL_COLS=SQL_SEL_COLS.filter(x=>x!==\\'' + esc(c).replace(/\\x27/g, "\\\\'") + '\\');}renderActiveView(document.getElementById(\\'viewContent\\'))" /><span class="mono" style="overflow:hidden;text-overflow:ellipsis;white-space:nowrap;">' + esc(c) + '</span></label>').join('') +
                '</div>' +
                (SQL_SEL_COLS.length ? '<pre class="mono" style="margin-top:10px;background:#0f172a;color:#e2e8f0;padding:10px;border-radius:6px;font-size:11px;overflow-x:auto;">SELECT ' + esc(SQL_SEL_COLS.join(', ')) + ' FROM [' + esc(SQL_SEL_TABLE) + '];</pre>' : '')) +
          '</div>' +
        '</div>' +
      '</div>';
      document.getElementById('sqlCfgForm').onsubmit = async (e) => { e.preventDefault(); WB.detailSQL.username=document.getElementById('sqU').value; WB.detailSQL.dbName=document.getElementById('sqD').value; WB.detailSQL.serverName=document.getElementById('sqS').value; await sbSaveDetailSqlConfig(); render(); };
    }

    const MASTER_MAP = {
      suppliers: { prop: 'suppliers', title: 'tblSuppliers', cols: [['company','Company'],['supplierName','Supplier name'],['email','Email'],['codeAzyra','Code Azyra']] },
      companies: { prop: 'companies', title: 'tblCompanies', cols: [['company','Company'],['codeAzyra','Code Azyra']] },
      responsible: { prop: 'responsible', title: 'tblResponsible', cols: [['team','Team'],['responsible','Responsible'],['email','Email']] },
      teams: { prop: 'teams', title: 'tblTeams', cols: [['company','Company'],['codeAzyra','Code Azyra']] },
      charge_types: { prop: 'chargeTypes', title: 'tblChargeTypes', cols: [['typeCharge','TypeCharge'],['typeDisperancy','TypeDisperancy']] },
      query_types: { prop: 'queryTypes', title: 'tblQueryTypes', cols: [['concern','Concern'],['typeQuery','TypeQuery']] },
      statuses: { prop: 'statuses', title: 'tblStatuts', cols: [['typeStatut','TypeStatut'],['requireComment','Require Comment'],['minCommentChars','Min Chars'],['requireRefAz','Require Ref AZ']] },
    };
    function renderMasterTable(el, key) {
      const meta = MASTER_MAP[key], rows = WB[meta.prop] || [];
      const coOpts = (WB.companies || []).map(c => c.company).filter(Boolean);
      const tmOpts = (WB.teams || []).map(t => t.codeAzyra).filter(Boolean);
      const cnOpts = getUniqueConcerns();
      const fmtStatusSummary = (r) => {
        const parts = [];
        if (r.requireComment !== false) parts.push('Comment >= ' + (Number(r.minCommentChars) > 0 ? r.minCommentChars : MIN_COMMENT_CHARS) + 'c');
        else parts.push('Comment Optional');
        if (r.requireRefAz || String(r.typeStatut||'').trim().toLowerCase() === 'drafted') parts.push('Ref AZ Required');
        return parts.join(' · ');
      };
      const hdrs = key === 'statuses' ? ['TypeStatut','Require Comment','Min Chars','Require Ref AZ','Exigible Summary'] : meta.cols.map(c=>c[1]);
      const mRows = rows.map(r => key === 'statuses'
        ? [r.typeStatut || '', r.requireComment !== false ? 'YES' : 'NO', Number(r.minCommentChars) || MIN_COMMENT_CHARS, (r.requireRefAz || String(r.typeStatut||'').trim().toLowerCase()==='drafted') ? 'YES' : 'NO', fmtStatusSummary(r)]
        : meta.cols.map(c => r[c[0]] ?? '')
      );
      const renderCell = (r, i, colKey) => {
        if ((key === 'suppliers' || key === 'teams') && colKey === 'company') {
          const cur = r.company || '';
          const opts = cur && !coOpts.includes(cur) ? [cur, ...coOpts] : coOpts;
          return '<td><select onchange="updMaster(\\''+key+'\\','+i+',\\'company\\',this.value)" style="width:100%;"><option value="">Select Company...</option>' + opts.map(co => '<option value="'+esc(co)+'" '+(cur===co?'selected':'')+'>'+esc(co)+'</option>').join('') + '</select></td>';
        }
        if (key === 'responsible' && colKey === 'team') {
          const cur = r.team || '';
          const opts = cur && !tmOpts.includes(cur) ? [cur, ...tmOpts] : tmOpts;
          return '<td><select onchange="updMaster(\\''+key+'\\','+i+',\\'team\\',this.value)" style="width:100%;"><option value="">Select Team...</option>' + opts.map(tm => '<option value="'+esc(tm)+'" '+(cur===tm?'selected':'')+'>'+esc(tm)+'</option>').join('') + '</select></td>';
        }
        if (key === 'query_types' && colKey === 'concern') {
          return '<td><input value="'+esc(r.concern || '')+'" list="qtConcernDl" onchange="updMaster(\\''+key+'\\','+i+',\\'concern\\',this.value)" style="width:100%;" placeholder="Account / Ops / Sales" /></td>';
        }
        if (key === 'statuses' && (colKey === 'requireComment' || colKey === 'requireRefAz')) {
          const checked = colKey === 'requireComment' ? (r.requireComment !== false) : (Boolean(r.requireRefAz) || String(r.typeStatut||'').trim().toLowerCase()==='drafted');
          return '<td style="text-align:center;"><input type="checkbox" '+(checked?'checked':'')+' onchange="updMaster(\\''+key+'\\','+i+',\\''+colKey+'\\',this.checked,true)" /></td>';
        }
        if (key === 'statuses' && colKey === 'minCommentChars') {
          const v = Number(r.minCommentChars) > 0 ? Number(r.minCommentChars) : MIN_COMMENT_CHARS;
          return '<td><input type="number" min="0" value="'+v+'" onchange="updMaster(\\''+key+'\\','+i+',\\'minCommentChars\\',Number(this.value)||0,true)" style="width:80px;" /></td>';
        }
        return '<td><input value="'+esc(r[colKey])+'" onchange="updMaster(\\''+key+'\\','+i+',\\''+colKey+'\\',this.value,'+(key==='statuses'?'true':'false')+')" style="width:100%;" /></td>';
      };
      el.innerHTML = '<div class="panel"><div class="panel-head"><h3>Master Data · ' + meta.title + ' (' + rows.length + ')</h3><div style="display:flex;gap:6px;flex-wrap:wrap;"><button class="btn-primary" onclick="addMasterRow(\\'' + key + '\\')">+ Add Row</button>' + adminImportBtn(key) + exportBtns(meta.title, meta.title, hdrs, mRows) + '</div></div><div class="table-scroll"><table><thead><tr><th style="width:5%;">#</th>' + meta.cols.map(c=>'<th>'+esc(c[1])+'</th>').join('') + (key==='statuses'?'<th>Exigible to Save Statut</th>':'') + '<th style="width:7%;">Del</th></tr></thead><tbody>' + rows.map((r,i)=>'<tr><td>'+(i+1)+'</td>' + meta.cols.map(c=>renderCell(r, i, c[0])).join('') + (key==='statuses'?'<td class="mono" style="font-size:10px;color:#1e40af;font-weight:700;">'+esc(fmtStatusSummary(r))+'</td>':'') + '<td><button class="btn-danger" onclick="delMaster(\\''+key+'\\','+i+')">Del</button></td></tr>').join('') + '</tbody></table></div>' + (key==='query_types' ? '<datalist id="qtConcernDl">' + cnOpts.map(c=>'<option value="'+esc(c)+'"></option>').join('') + '</datalist>' : '') + '</div>';
    }
    window.addMasterRow = async (k) => {
      const m=MASTER_MAP[k], o={id:k+'-'+Date.now()};
      m.cols.forEach(c=>o[c[0]]='');
      if (k === 'statuses') { o.requireComment = true; o.minCommentChars = 25; o.requireRefAz = false; }
      if (k === 'suppliers' && WB.companies && WB.companies[0]) { o.company = WB.companies[0].company; }
      if (k === 'query_types') { o.concern = 'Ops'; }
      WB[m.prop].push(o); await sbUpsertMasterRow(k, o); render();
    };
    window.updMaster = async (k,i,f,v,reRender) => { const row = WB[MASTER_MAP[k].prop][i]; if (row) { row[f]=v; await sbUpsertMasterRow(k, row); if (reRender) renderActiveView(document.getElementById('viewContent')); } };
    window.delMaster = async (k,i) => { const removed = WB[MASTER_MAP[k].prop].splice(i,1)[0]; if (removed && removed.id) await sbDeleteMasterRow(k, removed.id); render(); };

    function renderAdmin(el) {
      const sla = getSla();
      const beh = WB.behaviorSettings || DEFAULT_BEHAVIOR;
      const schemas = WB.fieldSchemas || [];
      const brand = WB.brandConfig || INITIAL_WB.brandConfig;
      const uRows = USERS.map(u=>[u.username,u.displayName,u.role,u.active?'Active':'Disabled',u.permissions.length,(u.viewPermissions||[]).join(', ')]);
      const sRows = schemas.map(s=>[s.sheet,s.fieldName,s.dataType,s.maxDigitsOrLimit,s.exigible?'YES':'NO',s.visibleTo]);
      const editU = EDITING_USER_ID ? USERS.find(x => x.id === EDITING_USER_ID) : null;

      el.innerHTML = \`
        <div class="panel">
          <div class="panel-head">
            <h3>Admin Console · Governance, Workflow &amp; Brand Assets</h3>
            <div style="display:flex;gap:5px;flex-wrap:wrap;">
              <button class="\${ADMIN_TAB==='users'?'btn-primary':'btn-dark'}" onclick="ADMIN_TAB='users';render()">Users &amp; Views</button>
              <button class="\${(ADMIN_TAB==='matrix'||ADMIN_TAB==='schemas')?'btn-primary':'btn-dark'}" onclick="ADMIN_TAB='matrix';render()">Scenario Matrix (All \${SCENARIO_CELL_META_JS.length} Items)</button>
              <button class="\${ADMIN_TAB==='items'?'btn-primary':'btn-dark'}" onclick="ADMIN_TAB='items';render()">Items &amp; Cell Rules + Charts</button>
              <button class="\${ADMIN_TAB==='brand'?'btn-primary':'btn-dark'}" onclick="ADMIN_TAB='brand';render()">Logo &amp; Transport</button>
              <button class="\${ADMIN_TAB==='sla'?'btn-primary':'btn-dark'}" onclick="ADMIN_TAB='sla';render()">SLA Rules</button>
              <button class="\${ADMIN_TAB==='database'?'btn-primary':'btn-dark'}" onclick="ADMIN_TAB='database';render()">Workflow &amp; .MDB DB</button>
              <button class="\${ADMIN_TAB==='vba'?'btn-primary':'btn-dark'}" onclick="ADMIN_TAB='vba';render()">VBA Modules</button>
              <button class="btn-light" onclick="navTo('documents_vault')">Snapshots &amp; PDFs</button>
            </div>
          </div>
          <div style="padding:14px;">
            \${ADMIN_TAB === 'users' ? \`
              \${ADMIN_USER_MSG ? '<div class="alert alert-ok">' + esc(ADMIN_USER_MSG) + '</div>' : ''}
              \${editU ? \`
                <form id="euForm" style="background:#eff6ff;border:2px solid #1e40af;border-radius:8px;padding:12px;margin-bottom:14px;">
                  <div style="display:flex;justify-content:space-between;margin-bottom:8px;"><strong>Edit User: @\${esc(editU.username)}</strong><button type="button" class="btn-light" onclick="EDITING_USER_ID=null;render()">Cancel</button></div>
                  <div class="grid-5" style="margin-bottom:8px;">
                    <div class="field"><label>Username</label><input id="euU" value="\${esc(editU.username)}" required /></div>
                    <div class="field"><label>Display Name</label><input id="euDn" value="\${esc(editU.displayName)}" required /></div>
                    <div class="field"><label>Email</label><input id="euE" type="email" value="\${esc(editU.email || '')}" required /></div>
                    <div class="field"><label>New Password (optional)</label><input id="euP" type="password" minlength="6" placeholder="Keep existing" /></div>
                    <div class="field"><label>Role</label><select id="euR"><option value="operator" \${editU.role==='operator'?'selected':''}>Operator</option><option value="manager" \${editU.role==='manager'?'selected':''}>Manager</option><option value="viewer" \${editU.role==='viewer'?'selected':''}>Viewer</option><option value="admin" \${editU.role==='admin'?'selected':''}>Admin</option></select></div>
                  </div>
                  <div style="margin-bottom:8px;"><label style="font-size:11px;font-weight:700;"><input id="euAct" type="checkbox" \${editU.active !== false ? 'checked' : ''} /> Account Active</label></div>
                  <div style="margin-bottom:8px;"><strong>Screens:</strong> \${ALL_SCREENS.filter(s=>s.key!=='admin').map(s=>'<label style="margin-right:8px;font-size:11px;"><input type="checkbox" name="euSc" value="'+s.key+'" '+((editU.permissions||[]).includes(s.key)?'checked':'')+' /> '+esc(s.label)+'</label>').join('')}</div>
                  <div style="margin-bottom:8px;"><strong>View Types:</strong> \${ALL_VIEWS.map(v=>'<label style="margin-right:8px;font-size:11px;"><input type="checkbox" name="euVw" value="'+v.key+'" '+((editU.viewPermissions||ALL_VIEWS.map(x=>x.key)).includes(v.key)?'checked':'')+' /> '+esc(v.label)+'</label>').join('')}</div>
                  <button type="submit" class="btn-primary">Save Changes</button>
                </form>
              \` : ''}
              <div class="grid-2">
                <form id="nuForm" style="display:flex;flex-direction:column;gap:8px;border:1px solid #cbd5e1;padding:12px;border-radius:8px;">
                  <div style="display:flex;justify-content:space-between;align-items:center;">
                    <strong>Create Authorized Supabase User</strong>
                    <span class="mono" style="font-size:10px;padding:2px 6px;border-radius:4px;background:\${USERS.length>=MAX_AUTHORIZED_USERS?'#fef3c7':'#dbeafe'};color:\${USERS.length>=MAX_AUTHORIZED_USERS?'#92400e':'#1e40af'};">\${USERS.length} / \${MAX_AUTHORIZED_USERS} Max</span>
                  </div>
                  \${USERS.length>=MAX_AUTHORIZED_USERS?'<div class="alert" style="background:#fffbeb;border-color:#fde68a;color:#92400e;font-size:11px;">Authorized user cap reached (9 max). Edit or remove an existing user first.</div>':''}
                  <div class="field"><label>Username *</label><input id="nuU" required /></div>
                  <div class="field"><label>Display Name *</label><input id="nuDn" required /></div>
                  <div class="field"><label>Supabase Auth Email *</label><input id="nuE" type="email" required placeholder="user@company.com" /></div>
                  <div class="field"><label>Role</label><select id="nuR"><option value="operator">Operator</option><option value="manager">Manager</option><option value="viewer">Viewer</option><option value="admin">Admin</option></select></div>
                  <div class="field"><label>Password (min 6) *</label><input id="nuP" type="password" minlength="6" required /></div>
                  <div style="font-size:11px;"><strong>Screens:</strong><br/>\${ALL_SCREENS.filter(s=>s.key!=='admin').map(s=>'<label style="margin-right:6px;"><input type="checkbox" name="nuPerms" value="'+s.key+'" checked /> '+esc(s.label)+'</label>').join('')}</div>
                  <div style="font-size:11px;"><strong>View Types:</strong><br/>\${ALL_VIEWS.map(v=>'<label style="margin-right:6px;"><input type="checkbox" name="nuViews" value="'+v.key+'" checked /> '+esc(v.label)+'</label>').join('')}</div>
                  <button type="submit" class="btn-primary" \${USERS.length>=MAX_AUTHORIZED_USERS?'disabled':''}>\${USERS.length>=MAX_AUTHORIZED_USERS?'Limit Reached (9 Max)':'Create User'}</button>
                </form>
                <div>
                  <div style="display:flex;justify-content:space-between;align-items:center;margin-bottom:8px;"><strong>Authorized Users Matrix (\${USERS.length} / \${MAX_AUTHORIZED_USERS})</strong><div>\${exportBtns('AdminUsers', 'Users & Views Matrix', ['Username','Display Name','Role','Status','Screens','Views'], uRows)}</div></div>
                  <div class="table-scroll"><table>
                    <thead><tr><th style="width:16%;">User</th><th style="width:18%;">Name</th><th style="width:10%;">Role</th><th style="width:10%;">Active</th><th style="width:26%;">Views Allowed</th><th style="width:20%;">Edit / Del</th></tr></thead>
                    <tbody>\${USERS.map(u=>'<tr><td class="mono">@'+esc(u.username)+'</td><td>'+esc(u.displayName)+'</td><td>'+esc(u.role)+'</td><td>'+(u.active!==false?'Active':'Disabled')+'</td><td>'+(u.role==='admin'?'ALL':(u.viewPermissions||[]).join(', '))+'</td><td><button class="btn-light" onclick="EDITING_USER_ID=\\''+u.id+'\\';render()">Edit</button> '+(u.id!==CURRENT_USER.id?'<button class="btn-danger" onclick="delStandaloneUser(\\''+u.id+'\\')">Del</button>':'')+'</td></tr>').join('')}</tbody>
                  </table></div>
                </div>
              </div>
            \` : (ADMIN_TAB === 'matrix' || ADMIN_TAB === 'schemas') ? (() => {
              const allMatrix = WB.scenarioMatrix || [];
              const mq = String(MATRIX_SEARCH || '').trim().toLowerCase();
              const mScope = MATRIX_SCOPE || 'ALL';
              const filteredWithIdx = allMatrix.map((r, origIdx) => ({ r, origIdx })).filter(({ r }) => {
                if (mScope !== 'ALL' && String(r.appliesTo || 'Both') !== mScope) return false;
                if (mq && !(String(r.concern || '') + ' ' + String(r.typeQuery || '') + ' ' + String(r.visibleTo || '')).toLowerCase().includes(mq)) return false;
                return true;
              });
              const totalPages = Math.max(1, Math.ceil(filteredWithIdx.length / MATRIX_PAGE_SIZE));
              if (MATRIX_PAGE >= totalPages) MATRIX_PAGE = totalPages - 1;
              if (MATRIX_PAGE < 0) MATRIX_PAGE = 0;
              const pageSlice = filteredWithIdx.slice(MATRIX_PAGE * MATRIX_PAGE_SIZE, (MATRIX_PAGE + 1) * MATRIX_PAGE_SIZE);
              const visOpts = getVisibleToOptsJs();
              const renderVisSelect = (val, onChg) => {
                const list = visOpts.includes(val) || !val ? visOpts : [val].concat(visOpts);
                return '<select onchange="' + onChg + '" style="width:100%;font-size:11px;">' + list.map(o => '<option value="' + esc(o) + '" ' + (val === o ? 'selected' : '') + '>' + esc(o) + '</option>').join('') + '</select>';
              };
              const schemaSheetOpts = ALL_SHEET_MODULES_JS;
              const schemaTypeOpts = ['Text', 'Long Text', 'Dropdown List', 'Email List', 'Chart / Lookup', 'Date', 'Number / Amount', 'PDF / File', 'Boolean / Flag'];
              return \`
              <div style="display:flex;justify-content:space-between;align-items:center;margin-bottom:10px;flex-wrap:wrap;gap:8px;">
                <div>
                  <strong>Unified Scenario Matrix · 1,000 Scenarios &amp; Field Rules (\${allMatrix.length} total &middot; \${filteredWithIdx.length} shown)</strong>
                  <div style="font-size:11px;color:#64748b;">Paginated 50 rows/page for instant scrolling &middot; Complete Admin Visible To menu (groups + @users) &middot; Run <span class="mono">supabase/migrations/20261227_1000_scenarios_and_cases.sql</span> to sync Supabase.</div>
                </div>
                <div style="display:flex;gap:6px;flex-wrap:wrap;">
                  <button type="button" class="btn-primary" style="background:#047857;" onclick="loadDefault1000Scenarios()">Load 1,000 Scenarios</button>
                  <button type="button" class="btn-primary" onclick="addMatrixRule()">+ Add Rule</button>
                  \${adminImportBtn('scenario_matrix')}
                  \${exportBtns('ScenarioMatrix', 'Unified Scenario Matrix Rules', ['Concern','Type Query/Request','Scope','Visible To'].concat(SCENARIO_CELL_META_JS.map(c=>c.shortHeader)), allMatrix.map(r=>[r.concern||'',r.typeQuery,r.appliesTo,r.visibleTo||'All Users'].concat(SCENARIO_CELL_META_JS.map(c=>((r.cells&&r.cells[c.key])||'required') + ' (' + (((r.fieldMetadata&&r.fieldMetadata[c.key]&&r.fieldMetadata[c.key].dataType)||c.defaultDataType)) + ')'))))}
                </div>
              </div>
              <div style="display:flex;gap:8px;align-items:center;flex-wrap:wrap;margin-bottom:8px;padding:8px;background:#f8fafc;border:1px solid #cbd5e1;border-radius:6px;">
                <input style="width:260px;font-size:11px;" placeholder="Search Concern / Type / Visible To..." value="\${esc(MATRIX_SEARCH)}" oninput="MATRIX_SEARCH=this.value;MATRIX_PAGE=0;renderActiveView(document.getElementById('viewContent'))" />
                <select style="width:140px;font-size:11px;" onchange="MATRIX_SCOPE=this.value;MATRIX_PAGE=0;render()">
                  \${['ALL','Both','Query','Request','Draft'].map(sc => '<option value="'+sc+'" '+(MATRIX_SCOPE===sc?'selected':'')+'>'+(sc==='ALL'?'All Scopes':sc)+'</option>').join('')}
                </select>
                <div style="margin-left:auto;display:flex;align-items:center;gap:6px;font-size:11px;">
                  <button type="button" class="btn-light" \${MATRIX_PAGE<=0?'disabled':''} onclick="MATRIX_PAGE--;render()">&larr; Prev 50</button>
                  <span class="mono">Page \${MATRIX_PAGE+1} / \${totalPages}</span>
                  <button type="button" class="btn-light" \${MATRIX_PAGE>=totalPages-1?'disabled':''} onclick="MATRIX_PAGE++;render()">Next 50 &rarr;</button>
                </div>
              </div>
              <div class="table-scroll" style="margin-bottom:20px;"><table>
                <thead><tr><th style="width:14%;">Concern</th><th style="width:14%;">Type Query / Request</th><th style="width:7%;">Scope</th><th style="width:11%;">Visible To</th>\${SCENARIO_CELL_META_JS.map(c=>'<th style="min-width:110px;">'+esc(c.shortHeader)+'<div style="font-size:9px;font-weight:500;color:#cbd5e1;">Rule · Type · Limit</div></th>').join('')}<th style="width:4%;">Del</th></tr></thead>
                <tbody>\${pageSlice.map(({ r, origIdx: i }) => '<tr><td><input value="'+esc(r.concern||'')+'" list="matrixConcernDl" placeholder="Concern..." onchange="updMatrixRule('+i+',\\'concern\\',this.value)" style="width:100%;font-size:11px;" /></td><td><input value="'+esc(r.typeQuery||'')+'" list="matrixTypesDl" onchange="updMatrixRule('+i+',\\'typeQuery\\',this.value)" style="width:100%;font-weight:700;font-size:11px;" /></td><td><select onchange="updMatrixRule('+i+',\\'appliesTo\\',this.value)" style="width:100%;font-size:11px;">'+['Both','Query','Request','Draft'].map(a=>'<option '+(r.appliesTo===a?'selected':'')+'>'+a+'</option>').join('')+'</select></td><td>'+renderVisSelect(r.visibleTo||'All Users', 'updMatrixRule('+i+',\\'visibleTo\\',this.value)')+'</td>'+SCENARIO_CELL_META_JS.map(c=>{ const mode=(r.cells&&r.cells[c.key])||'required'; const ov=(r.fieldMetadata&&r.fieldMetadata[c.key])||{}; const dt=ov.dataType||c.defaultDataType||'Text'; const lim=ov.maxDigitsOrLimit!==undefined?ov.maxDigitsOrLimit:(c.defaultLimit||''); const limOpts = FIELD_LIMIT_PRESETS_JS.includes(lim)||!lim ? FIELD_LIMIT_PRESETS_JS : [lim].concat(FIELD_LIMIT_PRESETS_JS); return '<td style="vertical-align:top;"><select onchange="updMatrixCell('+i+',\\''+c.key+'\\',this.value)" style="width:100%;font-weight:700;margin-bottom:3px;color:'+(mode==='required'?'#b91c1c':mode==='hidden'?'#64748b':'#0369a1')+';">'+['required','optional','hidden'].map(m=>'<option value="'+m+'" '+(mode===m?'selected':'')+'>'+m+'</option>').join('')+'</select><select onchange="updMatrixMeta('+i+',\\''+c.key+'\\',\\'dataType\\',this.value)" style="width:100%;font-size:10px;margin-bottom:3px;">'+schemaTypeOpts.map(t=>'<option '+(dt===t?'selected':'')+'>'+t+'</option>').join('')+'</select><select onchange="updMatrixMeta('+i+',\\''+c.key+'\\',\\'maxDigitsOrLimit\\',this.value)" style="width:100%;font-size:10px;"><option value="">No Limit</option>'+limOpts.map(lo=>'<option '+(lim===lo?'selected':'')+'>'+esc(lo)+'</option>').join('')+'</select></td>'; }).join('')+'<td><button type="button" class="btn-danger" onclick="delMatrixRule('+i+')">Del</button></td></tr>').join('')}</tbody>
              </table></div>
              <datalist id="matrixConcernDl">\${getUniqueConcerns().slice(0,200).map(cn=>'<option value="'+esc(cn)+'"></option>').join('')}</datalist>
              <datalist id="matrixTypesDl">\${WB.queryTypes.map(qt=>'<option value="'+esc(qt.typeQuery)+'"></option>').join('')}</datalist>
              <div style="border-top:2px solid #cbd5e1;padding-top:14px;">
                <div style="display:flex;justify-content:space-between;align-items:center;margin-bottom:10px;flex-wrap:wrap;gap:8px;">
                  <div>
                    <strong>Field Schemas &amp; Exigible Rules Dictionary (\${schemas.length})</strong>
                    <div style="font-size:11px;color:#64748b;">All cells use dropdowns (liste d&eacute;roulante): Sheet/Module &rarr; cascading Item/Field Name &rarr; Type &rarr; Digits/Max Limit &rarr; Exigible (YES/NO) &rarr; Visible To (groups + Admin @users).</div>
                  </div>
                  <div style="display:flex;gap:6px;flex-wrap:wrap;"><button type="button" class="btn-primary" onclick="addSchemaRule()">+ Add Rule</button>\${adminImportBtn('field_schemas')}\${exportBtns('FieldSchemas', 'Admin Field Schemas', ['Sheet','Field Name','Type','Digits/Max','Exigible','Visible To'], sRows)}</div>
                </div>
                <div class="table-scroll"><table>
                  <thead><tr><th style="width:18%;">Sheet / Module</th><th style="width:19%;">Item / Field Name</th><th style="width:15%;">Type</th><th style="width:18%;">Digits / Max</th><th style="width:9%;">Exigible</th><th style="width:17%;">Visible To</th><th style="width:4%;">Del</th></tr></thead>
                  <tbody>\${schemas.map((s,i)=>{
                    const sOpts = schemaSheetOpts.includes(s.sheet)||!s.sheet ? schemaSheetOpts : [s.sheet].concat(schemaSheetOpts);
                    const fBase = MODULE_FIELDS_MAP_JS[s.sheet] || MODULE_FIELDS_MAP_JS['NEW QUERY'] || ['ID','Company','Supplier','Status','Comment'];
                    const fOpts = fBase.includes(s.fieldName)||!s.fieldName ? fBase : [s.fieldName].concat(fBase);
                    const lOpts = FIELD_LIMIT_PRESETS_JS.includes(s.maxDigitsOrLimit)||!s.maxDigitsOrLimit ? FIELD_LIMIT_PRESETS_JS : [s.maxDigitsOrLimit].concat(FIELD_LIMIT_PRESETS_JS);
                    return '<tr>' +
                      '<td><select onchange="updSchSheet('+i+',this.value)" style="width:100%;font-size:11px;">'+sOpts.map(o=>'<option value="'+esc(o)+'" '+(s.sheet===o?'selected':'')+'>'+esc(o)+'</option>').join('')+'</select></td>' +
                      '<td><select onchange="updSch('+i+',\\'fieldName\\',this.value)" style="width:100%;font-size:11px;">'+fOpts.map(o=>'<option value="'+esc(o)+'" '+(s.fieldName===o?'selected':'')+'>'+esc(o)+'</option>').join('')+'</select></td>' +
                      '<td><select onchange="updSch('+i+',\\'dataType\\',this.value)" style="width:100%;font-size:11px;">'+schemaTypeOpts.map(t=>'<option '+(s.dataType===t?'selected':'')+'>'+t+'</option>').join('')+'</select></td>' +
                      '<td><select onchange="updSch('+i+',\\'maxDigitsOrLimit\\',this.value)" style="width:100%;font-size:11px;"><option value="">No Limit</option>'+lOpts.map(o=>'<option value="'+esc(o)+'" '+(s.maxDigitsOrLimit===o?'selected':'')+'>'+esc(o)+'</option>').join('')+'</select></td>' +
                      '<td><select onchange="updSch('+i+',\\'exigible\\',this.value===\\'YES\\')" style="width:100%;font-size:11px;font-weight:700;color:'+(s.exigible?'#b91c1c':'#0369a1')+';"><option value="YES" '+(s.exigible?'selected':'')+'>YES</option><option value="NO" '+(!s.exigible?'selected':'')+'>NO</option></select></td>' +
                      '<td>'+renderVisSelect(s.visibleTo||'All Users', 'updSch('+i+',\\'visibleTo\\',this.value)')+'</td>' +
                      '<td><button type="button" class="btn-danger" onclick="delSch('+i+')">X</button></td>' +
                    '</tr>';
                  }).join('')}</tbody>
                </table></div>
              </div>
              \`;
            })() : ADMIN_TAB === 'items' ? (() => {
              const schemaSheetOpts = ALL_SHEET_MODULES_JS;
              const schemaTypeOpts = ['Text', 'Long Text', 'Dropdown List', 'Email List', 'Chart / Lookup', 'Date', 'Number / Amount', 'PDF / File', 'Boolean / Flag'];
              const iq = String(ITEMS_SEARCH || '').trim().toLowerCase();
              const filtSch = schemas.map((s, origIdx) => ({ s, origIdx })).filter(({ s }) => {
                if (ITEMS_SHEET_FILTER && s.sheet !== ITEMS_SHEET_FILTER) return false;
                if (iq && !(String(s.sheet||'') + ' ' + String(s.fieldName||'') + ' ' + String(s.dataType||'') + ' ' + String(s.maxDigitsOrLimit||'')).toLowerCase().includes(iq)) return false;
                return true;
              });
              const byType = {};
              const bySheet = {};
              let exCnt = 0;
              schemas.forEach(s => {
                byType[s.dataType || 'Text'] = (byType[s.dataType || 'Text'] || 0) + 1;
                bySheet[s.sheet || 'Other'] = (bySheet[s.sheet || 'Other'] || 0) + 1;
                if (s.exigible) exCnt++;
              });
              const typeMax = Math.max(1, ...Object.values(byType));
              const visOpts = getVisibleToOptsJs();
              const renderVisSel = (val, onChg) => {
                const list = visOpts.includes(val) || !val ? visOpts : [val].concat(visOpts);
                return '<select onchange="' + onChg + '" style="width:100%;font-size:11px;">' + list.map(o => '<option value="' + esc(o) + '" ' + (val === o ? 'selected' : '') + '>' + esc(o) + '</option>').join('') + '</select>';
              };
              const allKnownFields = Array.from(new Set(Object.values(MODULE_FIELDS_MAP_JS).flat())).sort();
              return \`
                <div style="display:flex;justify-content:space-between;align-items:center;flex-wrap:wrap;gap:8px;margin-bottom:12px;">
                  <div>
                    <strong>Items &amp; Cell Properties Dictionary + Live Charts (\${schemas.length} items)</strong>
                    <div style="font-size:11px;color:#64748b;">Add custom items, pick data type (Date, Amount, Dropdown List, Email List, Text, PDF), max digits/limit/options, exigible status &amp; visibility.</div>
                  </div>
                  <div style="display:flex;gap:6px;flex-wrap:wrap;">
                    <button type="button" class="btn-primary" onclick="addSchemaRule()">+ Add New Item</button>
                    \${adminImportBtn('field_schemas')}
                    \${exportBtns('FieldSchemas', 'Admin Field Items & Cell Rules', ['Sheet','Item Name','Type','Max / Limit / Options','Exigible','Visible To'], sRows)}
                  </div>
                </div>
                <div style="display:grid;grid-template-columns:1fr 1fr 1fr;gap:12px;margin-bottom:14px;">
                  <div style="border:1px solid #cbd5e1;border-radius:8px;padding:10px;background:#f8fafc;">
                    <strong style="font-size:11px;color:#0f172a;">Exigible vs Optional Items</strong>
                    <div style="display:flex;gap:14px;margin-top:8px;font-size:12px;font-weight:700;">
                      <span style="color:#b91c1c;">Exigible: \${exCnt}</span>
                      <span style="color:#0369a1;">Optional: \${schemas.length - exCnt}</span>
                    </div>
                    <div style="height:12px;background:#e2e8f0;border-radius:6px;overflow:hidden;margin-top:8px;display:flex;">
                      <div style="width:\${schemas.length ? Math.round((exCnt/schemas.length)*100) : 0}%;background:#dc2626;"></div>
                      <div style="width:\${schemas.length ? Math.round(((schemas.length-exCnt)/schemas.length)*100) : 0}%;background:#0284c7;"></div>
                    </div>
                  </div>
                  <div style="border:1px solid #cbd5e1;border-radius:8px;padding:10px;background:#f8fafc;">
                    <strong style="font-size:11px;color:#0f172a;">Items by Cell Data Type</strong>
                    <div style="display:flex;flex-direction:column;gap:4px;margin-top:6px;">
                      \${Object.entries(byType).sort((a,b)=>b[1]-a[1]).slice(0,5).map(([k,v]) => '<div style="display:flex;align-items:center;gap:6px;font-size:10px;"><span style="width:92px;overflow:hidden;text-overflow:ellipsis;white-space:nowrap;">'+esc(k)+'</span><div style="flex:1;height:8px;background:#e2e8f0;border-radius:4px;overflow:hidden;"><div style="width:'+Math.round((v/typeMax)*100)+'%;height:100%;background:#1e3a8a;"></div></div><strong class="mono">'+v+'</strong></div>').join('')}
                    </div>
                  </div>
                  <div style="border:1px solid #cbd5e1;border-radius:8px;padding:10px;background:#f8fafc;">
                    <strong style="font-size:11px;color:#0f172a;">Top Sheets / Modules</strong>
                    <div style="display:flex;flex-direction:column;gap:4px;margin-top:6px;">
                      \${Object.entries(bySheet).sort((a,b)=>b[1]-a[1]).slice(0,5).map(([k,v]) => '<div style="display:flex;justify-content:space-between;font-size:10px;"><span>'+esc(k)+'</span><strong class="mono">'+v+' items</strong></div>').join('')}
                    </div>
                  </div>
                </div>
                <div style="display:flex;gap:8px;align-items:center;flex-wrap:wrap;margin-bottom:8px;padding:8px;background:#f8fafc;border:1px solid #cbd5e1;border-radius:6px;">
                  <input style="width:240px;font-size:11px;" placeholder="Search item, sheet, type, limit..." value="\${esc(ITEMS_SEARCH)}" oninput="ITEMS_SEARCH=this.value;renderActiveView(document.getElementById('viewContent'))" />
                  <select style="width:190px;font-size:11px;" onchange="ITEMS_SHEET_FILTER=this.value;render()">
                    <option value="">All Sheets / Modules</option>
                    \${schemaSheetOpts.map(o => '<option value="'+esc(o)+'" '+(ITEMS_SHEET_FILTER===o?'selected':'')+'>'+esc(o)+'</option>').join('')}
                  </select>
                </div>
                <div class="table-scroll"><table>
                  <thead><tr><th style="width:17%;">Sheet / Module</th><th style="width:20%;">Item / Field Name (Custom or Pick)</th><th style="width:15%;">Cell Data Type</th><th style="width:19%;">Max Digits / Limit / List Options</th><th style="width:9%;">Exigible</th><th style="width:16%;">Visible To</th><th style="width:4%;">Del</th></tr></thead>
                  <tbody>\${filtSch.map(({ s, origIdx: i }) => {
                    const sOpts = schemaSheetOpts.includes(s.sheet)||!s.sheet ? schemaSheetOpts : [s.sheet].concat(schemaSheetOpts);
                    return '<tr>' +
                      '<td><select onchange="updSchSheet('+i+',this.value)" style="width:100%;font-size:11px;">'+sOpts.map(o=>'<option value="'+esc(o)+'" '+(s.sheet===o?'selected':'')+'>'+esc(o)+'</option>').join('')+'</select></td>' +
                      '<td><input value="'+esc(s.fieldName||'')+'" list="itemsKnownFieldsDl" onchange="updSch('+i+',\\'fieldName\\',this.value)" placeholder="Item name..." style="width:100%;font-size:11px;font-weight:600;" /></td>' +
                      '<td><select onchange="updSch('+i+',\\'dataType\\',this.value)" style="width:100%;font-size:11px;">'+schemaTypeOpts.map(t=>'<option '+(s.dataType===t?'selected':'')+'>'+t+'</option>').join('')+'</select></td>' +
                      '<td><input value="'+esc(s.maxDigitsOrLimit||'')+'" list="itemsLimitPresetsDl" onchange="updSch('+i+',\\'maxDigitsOrLimit\\',this.value)" placeholder="e.g. Max 30 chars or A,B,C" style="width:100%;font-size:11px;" /></td>' +
                      '<td><select onchange="updSch('+i+',\\'exigible\\',this.value===\\'YES\\')" style="width:100%;font-size:11px;font-weight:700;color:'+(s.exigible?'#b91c1c':'#0369a1')+';"><option value="YES" '+(s.exigible?'selected':'')+'>YES</option><option value="NO" '+(!s.exigible?'selected':'')+'>NO</option></select></td>' +
                      '<td>'+renderVisSel(s.visibleTo||'All Users', 'updSch('+i+',\\'visibleTo\\',this.value)')+'</td>' +
                      '<td><button type="button" class="btn-danger" onclick="delSch('+i+')">X</button></td>' +
                    '</tr>';
                  }).join('')}</tbody>
                </table></div>
                <datalist id="itemsKnownFieldsDl">\${allKnownFields.map(f=>'<option value="'+esc(f)+'"></option>').join('')}</datalist>
                <datalist id="itemsLimitPresetsDl">\${FIELD_LIMIT_PRESETS_JS.map(l=>'<option value="'+esc(l)+'"></option>').join('')}</datalist>
              \`;
            })() : ADMIN_TAB === 'brand' ? \`
              <form id="brForm" class="grid-3" style="margin-bottom:14px;">
                <div class="field"><label>Group Name (All Pages)</label><input id="brGN" value="\${esc(brand.groupName || 'FinLedger Corporate Group')}" /></div>
                <div class="field"><label>Company Name (Animated Topbar)</label><input id="brN" value="\${esc(brand.companyName)}" /></div>
                <div class="field"><label>Tagline (Help Banner)</label><input id="brT" value="\${esc(brand.tagline)}" /></div>
                <div><button type="submit" class="btn-primary">Save Brand Text</button></div>
              </form>
              <div class="grid-5">
                \${[['groupLogoUrl','Group Logo (All Pages)'],['logoUrl','Company Logo (Animated)'],['airImageUrl','Air Freight'],['maritimeImageUrl','Maritime Freight'],['terreImageUrl','Land / Terre Freight']].map(slot => '<div style="border:1px solid #cbd5e1;border-radius:8px;padding:10px;"><div style="height:105px;background:#0f172a;border-radius:6px;overflow:hidden;margin-bottom:8px;"><img src="'+esc(brand[slot[0]]||'')+'" style="width:100%;height:100%;object-fit:contain;" onerror="this.style.display=\\'none\\'" /></div><strong>'+slot[1]+'</strong><input type="file" accept="image/*" style="margin-top:6px;width:100%;" onchange="uploadBrandSlot(event,\\''+slot[0]+'\\')" /></div>').join('')}
              </div>
            \` : ADMIN_TAB === 'sla' ? \`
              <div class="grid-5" style="margin-bottom:16px;">
                <div class="field"><label>Query Warning (Days)</label><input id="slaQW" type="number" min="1" value="\${sla.queryWarningDays}" /></div>
                <div class="field"><label>Query Critical (Days)</label><input id="slaQC" type="number" min="2" value="\${sla.queryCriticalDays}" /></div>
                <div class="field"><label>Draft Warning (Days)</label><input id="slaDW" type="number" min="1" value="\${sla.draftWarningDays}" /></div>
                <div class="field"><label>Draft Critical (Days)</label><input id="slaDC" type="number" min="2" value="\${sla.draftCriticalDays}" /></div>
                <div style="display:flex;align-items:flex-end;"><button class="btn-primary" onclick="saveSlaParams()">Save SLA Rules</button></div>
              </div>
              <div style="border-top:1px solid #cbd5e1;padding-top:12px;display:flex;align-items:center;justify-content:space-between;flex-wrap:wrap;gap:10px;">
                <div><strong>Workbook JSON Backup &amp; Restore</strong><div style="font-size:11px;color:#64748b;">Portable JSON snapshot compatible with both the React server &amp; offline HTML</div></div>
                <div style="display:flex;gap:8px;align-items:center;">
                  <button type="button" class="btn-excel" onclick="exportJsonBackup()">Download JSON Backup</button>
                  <button type="button" class="btn-light" onclick="document.getElementById('jsonRestoreIn').click()">Restore JSON Backup</button>
                  <input id="jsonRestoreIn" type="file" accept="application/json,.json" class="hidden" onchange="importJsonBackup(event)" />
                </div>
              </div>
            \` : ADMIN_TAB === 'database' ? \`
              <div class="grid-2" style="margin-bottom:14px;">
                <div style="border:1px solid #cbd5e1;border-radius:8px;padding:12px;display:flex;flex-direction:column;gap:10px;">
                  <strong>New Item Insertion &amp; Post-Add View Rules</strong>
                  <div class="field"><label>Where Newly Added Items Appear</label>
                    <select id="behPos">
                      <option value="start" \${beh.newItemPosition==='start'?'selected':''}>Start of List / Top (Newest First)</option>
                      <option value="end" \${beh.newItemPosition==='end'?'selected':''}>End of List / Bottom (Append)</option>
                    </select>
                  </div>
                  <div class="field"><label>Screen Displayed After Adding Draft or Query</label>
                    <select id="behTarget">
                      <option value="stay" \${beh.postAddTargetScreen==='stay'?'selected':''}>Stay / Default Register View</option>
                      <option value="dashboard" \${beh.postAddTargetScreen==='dashboard'?'selected':''}>Open Dashboard Ticket Queue</option>
                      <option value="query_followup" \${beh.postAddTargetScreen==='query_followup'?'selected':''}>Open Query Follow-up Workbench</option>
                      <option value="request_followup" \${beh.postAddTargetScreen==='request_followup'?'selected':''}>Open Request View &amp; Follow-up</option>
                      <option value="draft" \${beh.postAddTargetScreen==='draft'?'selected':''}>Open Draft Register</option>
                    </select>
                  </div>
                  <div style="display:flex;gap:8px;flex-wrap:wrap;align-items:center;border-top:1px solid #e2e8f0;padding-top:8px;">
                    <span class="mono" style="font-size:11px;color:#475569;">Supabase Connected: <strong>\${esc(SUPABASE_URL)}</strong></span>
                  </div>
                  <div><button type="button" class="btn-primary" onclick="saveBehaviorParams()">Save Workflow Rules</button></div>
                </div>

                <div style="border:1px solid #cbd5e1;border-radius:8px;padding:12px;display:flex;flex-direction:column;gap:10px;">
                  <strong>Microsoft Access (.mdb) Database Export &amp; Import (All 21 Tables)</strong>
                  <p style="margin:0;font-size:11px;color:#475569;line-height:1.45;">
                    Download a real Microsoft Access <span class="mono">.mdb</span> binary database containing all 21 FinLedger tables directly in the browser, export JSON/Access CSV, or import an existing <span class="mono">.mdb</span> / <span class="mono">.json</span> file.<br/>
                    <strong>Live Store:</strong> \${(WB.drafts||[]).length} Drafts &middot; \${(WB.queries||[]).length} Queries &middot; \${(WB.requests||[]).length} Requests &middot; \${(WB.suppliers||[]).length} Suppliers
                  </p>
                  <div style="display:flex;gap:8px;flex-wrap:wrap;">
                    <button type="button" class="btn-excel" onclick="exportStandaloneMdb()">Save .MDB File (All 21 Tables)</button>
                    <button type="button" class="btn-primary" onclick="document.getElementById('dbMdbIn').click()">Upload .MDB / .JSON Database</button>
                    <input id="dbMdbIn" type="file" accept=".mdb,.json" class="hidden" onchange="importMdbOrJsonStandalone(event)" />
                    <button type="button" class="btn-dark" onclick="downloadAllPdfsZip()">Download All Existing PDFs (ZIP)</button>
                    <button type="button" class="btn-light" onclick="exportJsonBackup()">Export JSON Backup</button>
                    <button type="button" class="btn-pdf" onclick="exportQueriesAccessCsv()">Queries CSV</button>
                    <button type="button" class="btn-pdf" onclick="exportRequestsAccessCsv()">Requests CSV</button>
                  </div>
                </div>
              </div>

              <div class="grid-2">
                <div style="border:1px solid #cbd5e1;border-radius:8px;padding:12px;display:flex;flex-direction:column;gap:10px;">
                  <div style="display:flex;justify-content:space-between;align-items:center;">
                    <strong>Select Backup from List &amp; Restore Active Dataset</strong>
                    <span class="mono" style="font-size:10px;color:#64748b;">\${(WB.savedSnapshots||[]).length} backup(s)</span>
                  </div>
                  <div class="field">
                    <label>Stored Backup Snapshots List</label>
                    <select id="backupSel" onchange="SELECTED_BACKUP_ID=this.value">
                      \${(WB.savedSnapshots||[]).length === 0 ? '<option value="">No backups stored yet</option>' : (WB.savedSnapshots||[]).map(s => '<option value="'+esc(s.id)+'" '+((SELECTED_BACKUP_ID||WB.activeSnapshotId)===s.id?'selected':'')+'>'+esc(s.name)+' &middot; '+esc(s.dateTag)+' ('+esc(s.summary)+')'+(s.id===WB.activeSnapshotId?' [Active]':'')+'</option>').join('')}
                    </select>
                  </div>
                  <div style="display:flex;gap:8px;flex-wrap:wrap;">
                    <button type="button" class="btn-dark" onclick="createStandaloneBackupNow()">Create Backup Now</button>
                    <button type="button" class="btn-primary" onclick="restoreStandaloneBackup()" \${(WB.savedSnapshots||[]).length===0?'disabled':''}>Restore Selected Backup</button>
                  </div>
                </div>

                <div style="border:1px solid #fecaca;background:#fef2f2;border-radius:8px;padding:12px;display:flex;flex-direction:column;gap:10px;">
                  <strong style="color:#991b1b;">Delete All Active Operational Data</strong>
                  <p style="margin:0;font-size:11px;color:#334155;line-height:1.45;">
                    Wipes all active Drafts, Queries, Requests, Unposted/Identification rows, EDI logs, and Decisions. Stored Backup Snapshots and the 9 authorized Supabase users are preserved.
                  </p>
                  <label style="font-size:11px;font-weight:700;color:#1e293b;display:flex;align-items:center;gap:6px;">
                    <input id="clearIncMaster" type="checkbox" /> Also clear Suppliers &amp; Responsible directories
                  </label>
                  \${!CONFIRM_CLEAR_ACTIVE ? \`
                    <div><button type="button" class="btn-danger" onclick="CONFIRM_CLEAR_ACTIVE=true;render()">Delete All Active Data...</button></div>
                  \` : \`
                    <div style="background:#fff;border:1px solid #fca5a5;border-radius:6px;padding:10px;">
                      <div style="font-size:11px;font-weight:800;color:#991b1b;margin-bottom:8px;">Confirm wipe of active transactions (\${(WB.drafts||[]).length} Drafts, \${(WB.queries||[]).length} Queries, \${(WB.requests||[]).length} Requests)?</div>
                      <div style="display:flex;gap:8px;">
                        <button type="button" class="btn-danger" onclick="clearStandaloneActiveData()">Yes, Delete Active Data</button>
                        <button type="button" class="btn-light" onclick="CONFIRM_CLEAR_ACTIVE=false;render()">Cancel</button>
                      </div>
                    </div>
                  \`}
                </div>
              </div>
            \` : \`
              <div style="display:flex;gap:6px;flex-wrap:wrap;margin-bottom:10px;">\${VBA_DOCS.map(m=>'<button class="'+(ACTIVE_VBA_ID===m.id?'btn-primary':'btn-light')+'" onclick="ACTIVE_VBA_ID=\\''+m.id+'\\';render()">'+esc(m.moduleName)+'</button>').join('')}</div>
              <pre class="mono" style="background:#020617;color:#f8fafc;padding:14px;border-radius:8px;overflow:auto;max-height:500px;font-size:11px;">\${esc((VBA_DOCS.find(x=>x.id===ACTIVE_VBA_ID)||VBA_DOCS[0]).code)}</pre>
            \`}
          </div>
        </div>
      \`;

      const nu = document.getElementById('nuForm');
      if (nu) nu.onsubmit = async (e) => {
        e.preventDefault();
        if (USERS.length >= MAX_AUTHORIZED_USERS) {
          SYNC_NOTICE = 'Maximum of ' + MAX_AUTHORIZED_USERS + ' authorized users reached.';
          render(); return;
        }
        const role = document.getElementById('nuR').value;
        const perms = Array.from(document.querySelectorAll('input[name="nuPerms"]:checked')).map(c=>c.value);
        const views = Array.from(document.querySelectorAll('input[name="nuViews"]:checked')).map(c=>c.value);
        try {
          await sbAdminManageUser('create', {
            username: document.getElementById('nuU').value.trim(),
            displayName: document.getElementById('nuDn').value.trim(),
            email: document.getElementById('nuE').value.trim().toLowerCase(),
            role,
            password: document.getElementById('nuP').value,
            permissions: role === 'admin' ? ALL_SCREENS.map(s=>s.key) : perms,
            viewPermissions: role === 'admin' ? ALL_VIEWS.map(v=>v.key) : views
          });
          ADMIN_USER_MSG = 'Created authorized Supabase account.';
          await sbLoadAllFromDatabase();
          render();
        } catch (err) {
          SYNC_NOTICE = (err && err.message) ? err.message : 'Failed to create user.';
          render();
        }
      };
      const eu = document.getElementById('euForm');
      if (eu && editU) eu.onsubmit = async (e) => {
        e.preventDefault();
        const role = document.getElementById('euR').value;
        const nextEmail = document.getElementById('euE').value.trim().toLowerCase();
        const np = document.getElementById('euP').value.trim();
        const active = Boolean(document.getElementById('euAct')?.checked);
        const perms = role === 'admin' ? ALL_SCREENS.map(s=>s.key) : Array.from(document.querySelectorAll('input[name="euSc"]:checked')).map(c=>c.value);
        const views = role === 'admin' ? ALL_VIEWS.map(v=>v.key) : Array.from(document.querySelectorAll('input[name="euVw"]:checked')).map(c=>c.value);
        try {
          await sbAdminManageUser('update', {
            id: editU.id,
            username: document.getElementById('euU').value.trim(),
            displayName: document.getElementById('euDn').value.trim(),
            email: nextEmail,
            emailChanged: nextEmail !== String(editU.email || '').toLowerCase(),
            password: np.length >= 6 ? np : '',
            role,
            active,
            permissions: perms,
            viewPermissions: views
          });
          ADMIN_USER_MSG = 'Updated user permissions & profile.';
          EDITING_USER_ID = null;
          await sbLoadAllFromDatabase();
          render();
        } catch (err) {
          SYNC_NOTICE = (err && err.message) ? err.message : 'Failed to update user.';
          render();
        }
      };
      const br = document.getElementById('brForm');
      if (br) br.onsubmit = async (e) => {
        e.preventDefault();
        WB.brandConfig.groupName = document.getElementById('brGN').value.trim();
        WB.brandConfig.companyName = document.getElementById('brN').value.trim();
        WB.brandConfig.tagline = document.getElementById('brT').value.trim();
        await sbSaveAppSettings(); render();
      };
    }

    window.delStandaloneUser = async (id) => {
      try {
        await sbAdminManageUser('delete', { id });
        ADMIN_USER_MSG = 'Removed authorized user.';
        await sbLoadAllFromDatabase();
      } catch (err) {
        SYNC_NOTICE = (err && err.message) ? err.message : 'Failed to delete user.';
      }
      render();
    };
    window.loadDefault1000Scenarios = async () => {
      if (!INITIAL_MATRIX_1000_BACKUP.length) return;
      if (!window.confirm('Replace current Scenario Matrix with all ' + INITIAL_MATRIX_1000_BACKUP.length + ' built-in scenarios (1,000 unique Concerns)?')) return;
      WB.scenarioMatrix = INITIAL_MATRIX_1000_BACKUP.map(r => JSON.parse(JSON.stringify(r)));
      MATRIX_PAGE = 0; MATRIX_SEARCH = ''; MATRIX_SCOPE = 'ALL';
      await sbSyncScenarioMatrix();
      SYNC_NOTICE = 'Loaded ' + WB.scenarioMatrix.length + ' Scenario Matrix rules.';
      render();
    };
    window.addMatrixRule = async () => { WB.scenarioMatrix = WB.scenarioMatrix || []; const defType = (WB.queryTypes && WB.queryTypes[0] && WB.queryTypes[0].typeQuery) || 'Custom Scenario'; WB.scenarioMatrix.unshift({ id:'sm-'+Date.now(), concern:'Ops', typeQuery:defType, appliesTo:'Both', visibleTo:'All Users', cells:Object.assign({}, ALL_REQ_CELLS_JS), fieldMetadata:{} }); MATRIX_PAGE = 0; await sbSyncScenarioMatrix(); render(); };
    window.updMatrixRule = async (i, f, v) => { if (WB.scenarioMatrix && WB.scenarioMatrix[i]) { WB.scenarioMatrix[i][f] = v; await sbSyncScenarioMatrix(); } };
    window.updMatrixCell = async (i, key, mode) => { if (WB.scenarioMatrix && WB.scenarioMatrix[i]) { WB.scenarioMatrix[i].cells = WB.scenarioMatrix[i].cells || Object.assign({}, ALL_REQ_CELLS_JS); WB.scenarioMatrix[i].cells[key] = mode; await sbSyncScenarioMatrix(); render(); } };
    window.updMatrixMeta = async (i, key, prop, val) => {
      if (WB.scenarioMatrix && WB.scenarioMatrix[i]) {
        WB.scenarioMatrix[i].fieldMetadata = WB.scenarioMatrix[i].fieldMetadata || {};
        WB.scenarioMatrix[i].fieldMetadata[key] = WB.scenarioMatrix[i].fieldMetadata[key] || {};
        WB.scenarioMatrix[i].fieldMetadata[key][prop] = val;
        await sbSyncScenarioMatrix();
      }
    };
    window.delMatrixRule = async (i) => { if (WB.scenarioMatrix) { WB.scenarioMatrix.splice(i, 1); await sbSyncScenarioMatrix(); render(); } };
    window.addSchemaRule = async () => {
      WB.fieldSchemas = WB.fieldSchemas || [];
      const defSheet = ALL_SHEET_MODULES_JS[0] || 'NEW QUERY';
      const defField = (MODULE_FIELDS_MAP_JS[defSheet] && MODULE_FIELDS_MAP_JS[defSheet][0]) || 'N° Invoice';
      WB.fieldSchemas.push({ id:'fs-'+Date.now(), sheet:defSheet, fieldName:defField, dataType:'Text', maxDigitsOrLimit:'Max 50 chars', exigible:true, visibleTo:'All Users' });
      await sbSyncFieldSchemas(); render();
    };
    window.updSchSheet = async (i, sheet) => {
      if (!WB.fieldSchemas || !WB.fieldSchemas[i]) return;
      WB.fieldSchemas[i].sheet = sheet;
      const fields = MODULE_FIELDS_MAP_JS[sheet] || [];
      if (fields.length && !fields.includes(WB.fieldSchemas[i].fieldName)) WB.fieldSchemas[i].fieldName = fields[0];
      await sbSyncFieldSchemas(); render();
    };
    window.updSch = async (i, f, v) => { WB.fieldSchemas[i][f] = v; await sbSyncFieldSchemas(); };
    window.delSch = async (i) => { WB.fieldSchemas.splice(i, 1); await sbSyncFieldSchemas(); render(); };
    window.uploadBrandSlot = async (e, prop) => {
      const f = e.target.files[0]; if (!f) return;
      try {
        await sbUploadBrandSlot(f, prop);
        SYNC_NOTICE = 'Uploaded corporate asset to private Supabase Storage.';
      } catch (err) {
        SYNC_NOTICE = 'Brand upload error: ' + ((err && err.message) || 'Unknown');
      }
      render();
    };
    window.saveSlaParams = async () => {
      const qw = Math.max(1, Number(document.getElementById('slaQW').value)||5), qc = Math.max(qw+1, Number(document.getElementById('slaQC').value)||10);
      const dw = Math.max(1, Number(document.getElementById('slaDW').value)||3), dc = Math.max(dw+1, Number(document.getElementById('slaDC').value)||7);
      WB.slaSettings = { queryWarningDays: qw, queryCriticalDays: qc, draftWarningDays: dw, draftCriticalDays: dc };
      await sbSaveAppSettings(); render();
    };
    window.saveBehaviorParams = async () => {
      const pos = document.getElementById('behPos')?.value === 'end' ? 'end' : 'start';
      const tgt = document.getElementById('behTarget')?.value || 'stay';
      WB.behaviorSettings = { newItemPosition: pos, postAddTargetScreen: tgt };
      SYNC_NOTICE = 'Saved workflow rules: Insert at ' + pos.toUpperCase() + ', target ' + tgt + '.';
      await sbSaveAppSettings(); render();
    };
    window.exportStandaloneMdb = () => {
      try {
        const bytes = buildWorkbookMdbBytesJs(WB);
        const dateStr = new Date().toISOString().slice(0, 10);
        const a = document.createElement('a');
        a.href = URL.createObjectURL(new Blob([bytes], { type: 'application/x-msaccess' }));
        a.download = 'FinLedger_Database_' + dateStr + '.mdb';
        document.body.appendChild(a); a.click(); document.body.removeChild(a);
        SYNC_NOTICE = 'Exported FinLedger_Database_' + dateStr + '.mdb (all 21 tables).';
        render();
      } catch (err) {
        SYNC_NOTICE = 'Failed to build .mdb: ' + ((err && err.message) || 'Unknown error');
        render();
      }
    };
    window.importMdbOrJsonStandalone = (e) => {
      const f = e.target.files && e.target.files[0]; if (!f) return;
      const lower = f.name.toLowerCase();
      if (lower.endsWith('.json')) {
        window.importJsonBackup(e); return;
      }
      if (!lower.endsWith('.mdb')) {
        SYNC_NOTICE = 'Unsupported file: select a .mdb or .json database.'; render(); return;
      }
      const r = new FileReader();
      r.onload = async () => {
        try {
          const tablesMap = parseJetMdbBrowserJs(new Uint8Array(r.result));
          const res = applyParsedMdbToWorkbookJs(WB, tablesMap);
          WB = backfillWorkbook(res.workbook);
          await sbSyncOperationalDataset(true);
          SYNC_NOTICE = 'Imported ' + f.name + ' (' + res.importedRows + ' rows across ' + res.importedTables.length + ' tables) & synced to Supabase.';
          render();
        } catch (err) {
          SYNC_NOTICE = 'MDB import error: ' + ((err && err.message) || 'Invalid .mdb');
          render();
        }
      };
      r.readAsArrayBuffer(f);
    };
    window.clearStandaloneActiveData = async () => {
      const incMaster = Boolean(document.getElementById('clearIncMaster')?.checked);
      WB.drafts = []; WB.queries = []; WB.requests = [];
      WB.unposted = []; WB.identificationIE = []; WB.identificationUK = []; WB.identificationEFS = [];
      WB.ediTransactions = []; WB.decisions = [];
      WB.querySeqCounter = 0; WB.requestSeqCounter = 0; WB.activeSnapshotId = '';
      if (incMaster) { WB.suppliers = []; WB.responsible = []; }
      CONFIRM_CLEAR_ACTIVE = false;
      await sbSyncOperationalDataset(incMaster);
      SYNC_NOTICE = 'Cleared all active operational data in Supabase. Saved backups and authorized users remain intact.';
      render();
    };
    window.createStandaloneBackupNow = async () => {
      const now = new Date(), dt = now.toISOString().slice(0, 10);
      const snap = {
        id: 'snap-' + Date.now(),
        name: 'Admin Backup ' + dt + ' ' + now.toTimeString().slice(0, 5),
        savedAt: now.toISOString().replace('T', ' ').slice(0, 19),
        dateTag: dt,
        summary: (WB.drafts||[]).length + ' Drafts · ' + (WB.queries||[]).length + ' Queries · ' + (WB.requests||[]).length + ' Requests',
        data: {
          drafts: JSON.parse(JSON.stringify(WB.drafts || [])),
          queries: JSON.parse(JSON.stringify(WB.queries || [])),
          requests: JSON.parse(JSON.stringify(WB.requests || [])),
          unposted: JSON.parse(JSON.stringify(WB.unposted || [])),
          identificationIE: JSON.parse(JSON.stringify(WB.identificationIE || [])),
          identificationUK: JSON.parse(JSON.stringify(WB.identificationUK || [])),
          identificationEFS: JSON.parse(JSON.stringify(WB.identificationEFS || [])),
          querySeqCounter: WB.querySeqCounter || 0,
          requestSeqCounter: WB.requestSeqCounter || 0
        }
      };
      WB.savedSnapshots = [snap].concat(WB.savedSnapshots || []);
      WB.activeSnapshotId = snap.id;
      SELECTED_BACKUP_ID = snap.id;
      await sbInsertSnapshot(snap);
      SYNC_NOTICE = 'Created backup snapshot in Supabase: ' + snap.name;
      render();
    };
    window.restoreStandaloneBackup = async () => {
      const selEl = document.getElementById('backupSel');
      const targetId = (selEl && selEl.value) || SELECTED_BACKUP_ID || WB.activeSnapshotId;
      const snap = (WB.savedSnapshots || []).find(s => s.id === targetId);
      if (!snap || !snap.data) { SYNC_NOTICE = 'Please select a valid backup snapshot.'; render(); return; }
      WB.drafts = JSON.parse(JSON.stringify(snap.data.drafts || []));
      WB.queries = JSON.parse(JSON.stringify(snap.data.queries || []));
      WB.requests = JSON.parse(JSON.stringify(snap.data.requests || []));
      WB.unposted = JSON.parse(JSON.stringify(snap.data.unposted || []));
      WB.identificationIE = JSON.parse(JSON.stringify(snap.data.identificationIE || []));
      WB.identificationUK = JSON.parse(JSON.stringify(snap.data.identificationUK || []));
      WB.identificationEFS = JSON.parse(JSON.stringify(snap.data.identificationEFS || []));
      WB.querySeqCounter = snap.data.querySeqCounter || 0;
      WB.requestSeqCounter = snap.data.requestSeqCounter || 0;
      WB.activeSnapshotId = snap.id;
      WB = backfillWorkbook(WB);
      await sbSyncOperationalDataset(false);
      SYNC_NOTICE = 'Restored backup "' + snap.name + '" in Supabase as active working dataset.';
      render();
    };
    window.exportQueriesAccessCsv = () => {
      const hdrs = ['IDQuery','DateHourQuery','Company','Supplier','Team','Responsable','NInvoice','DateInvoice','Amount','DifferenceAmount','JobNumber','TypeQuery','TypeCharge','Statut','Comment','StandardPdfName'];
      const rows = (WB.queries || []).map(q => [q.idQuery, q.dateHourQuery, q.company, q.supplier, q.team, q.responsable, q.nInvoice, q.dateInvoice, q.amount, q.differenceAmount, q.jobNumber, q.typeQuery, q.typeCharge, q.statut, q.comment||'', q.pdfFileName||fmtQueryPdfName(q)]);
      exportCsv('tblQueryFollowUp_Access.csv', hdrs, rows);
    };
    window.exportRequestsAccessCsv = () => {
      const hdrs = ['IDRequest','DateHourRequest','Company','Supplier','Team','Responsable','NInvoice','DateInvoice','Amount','DifferenceAmount','JobNumber','TypeRequest','TypeCharge','Statut','Comment','StandardPdfName'];
      const rows = (WB.requests || []).map(r => [r.idRequest, r.dateHourRequest, r.company, r.supplier, r.team, r.responsable, r.nInvoice, r.dateInvoice, r.amount, r.differenceAmount, r.jobNumber, r.typeRequest, r.typeCharge, r.statut, r.comment||'', r.pdfFileName||fmtRequestPdfName(r)]);
      exportCsv('tblRequests_Access.csv', hdrs, rows);
    };
    window.exportJsonBackup = () => {
      const a = document.createElement('a');
      a.href = URL.createObjectURL(new Blob([JSON.stringify(WB, null, 2)], { type: 'application/json;charset=utf-8' }));
      a.download = 'FinLedger_Workbook_Backup.json';
      document.body.appendChild(a); a.click(); document.body.removeChild(a);
    };
    window.importJsonBackup = (e) => {
      const f = e.target.files && e.target.files[0]; if (!f) return;
      const r = new FileReader();
      r.onload = async () => {
        try {
          const parsed = JSON.parse(String(r.result || '{}'));
          if (Array.isArray(parsed.queries) && Array.isArray(parsed.drafts)) {
            WB = backfillWorkbook(Object.assign({}, WB, parsed));
            await sbSyncOperationalDataset(true); SYNC_NOTICE = 'Restored workbook JSON backup (' + f.name + ') to Supabase.'; render();
          }
        } catch (err) {}
      };
      r.readAsText(f);
    };

    void restoreHandles();
    void sbBootstrapSession();
  </script>
</body>
</html>`;
}
