import type { ReportFamilyMeta } from '../reports500';
import type { ScenarioCellMeta } from '../scenarioMatrix';

export function buildEnterpriseAndReportJs(
  families: ReportFamilyMeta[],
  scenarioMeta: ScenarioCellMeta[]
): string {
  const familiesJson = JSON.stringify(families).replace(/</g, '\\u003c');
  const scenarioMetaJson = JSON.stringify(scenarioMeta).replace(/</g, '\\u003c');

  return `
    const REPORT_FAMILIES = ${familiesJson};
    const SCENARIO_CELL_META_JS = ${scenarioMetaJson};
    const ALL_REQ_CELLS_JS = { browseLinkPdf:'required', company:'required', supplier:'required', responsable:'required', followUpTarget:'optional', nInvoice:'required', dateInvoice:'required', amount:'required', jobNumber:'required', typeCharge:'required', lineAmount:'optional', differenceAmount:'required', comment:'required', refAZ:'optional' };
    function resolveScenarioMatrixEntryJs(typeName, kind, concern) {
      const m = WB.scenarioMatrix || [];
      const norm = String(typeName || '').trim().toLowerCase();
      const normConcern = String(concern || '').trim().toLowerCase();
      const scopeMatch = (r) => r.appliesTo === kind || r.appliesTo === 'Both';
      if (!m.length) return null;
      if (normConcern && norm) {
        const eb = m.find(r => String(r.concern||'').trim().toLowerCase() === normConcern && String(r.typeQuery||'').trim().toLowerCase() === norm && scopeMatch(r));
        if (eb) return eb;
      }
      if (norm) {
        const et = m.find(r => String(r.typeQuery||'').trim().toLowerCase() === norm && scopeMatch(r));
        if (et) return et;
      }
      if (normConcern) {
        const ec = m.find(r => String(r.concern||'').trim().toLowerCase() === normConcern && scopeMatch(r));
        if (ec) return ec;
      }
      if (kind === 'Draft') {
        const dr = m.find(r => r.appliesTo === 'Draft');
        if (dr) return dr;
      }
      if (norm) {
        const fb = m.find(r => String(r.typeQuery||'').trim().toLowerCase() === norm);
        if (fb) return fb;
      }
      return null;
    }
    function resolveScenarioRuleJs(typeName, kind, concern) {
      const hit = resolveScenarioMatrixEntryJs(typeName, kind, concern);
      if (hit && hit.cells) return Object.assign({}, ALL_REQ_CELLS_JS, hit.cells);
      return Object.assign({}, ALL_REQ_CELLS_JS);
    }
    function resolveFieldMetaJs(typeName, kind, concern, cellKey) {
      const def = (SCENARIO_CELL_META_JS || []).find(c => c.key === cellKey) || { defaultDataType: 'Text', defaultLimit: '' };
      const entry = resolveScenarioMatrixEntryJs(typeName, kind, concern);
      const ov = entry && entry.fieldMetadata && entry.fieldMetadata[cellKey];
      return {
        dataType: (ov && ov.dataType) || def.defaultDataType || 'Text',
        maxDigitsOrLimit: (ov && ov.maxDigitsOrLimit) || def.defaultLimit || ''
      };
    }
    const INVOICE_PRIORITY_ORDER_JS = ['company','supplier','responsable','followUpTarget','nInvoice','dateInvoice','amount','browseLinkPdf','jobNumber','typeCharge','lineAmount','differenceAmount','comment','refAZ'];
    function getOrderedVisibleScenarioMetaJs(lineRules) {
      const effective = (Array.isArray(lineRules) && lineRules.length) ? lineRules : [ALL_REQ_CELLS_JS];
      const visible = [];
      (SCENARIO_CELL_META_JS || []).forEach(meta => {
        const modes = effective.map(r => (r && r[meta.key]) || 'required');
        if (modes.every(m => m === 'hidden')) return;
        const mode = modes.some(m => m === 'required') ? 'required' : 'optional';
        visible.push(Object.assign({}, meta, { mode }));
      });
      visible.sort((a, b) => {
        const rd = (a.mode === 'required' ? 0 : 1) - (b.mode === 'required' ? 0 : 1);
        if (rd !== 0) return rd;
        const ia = INVOICE_PRIORITY_ORDER_JS.indexOf(a.key);
        const ib = INVOICE_PRIORITY_ORDER_JS.indexOf(b.key);
        return (ia === -1 ? 99 : ia) - (ib === -1 ? 99 : ib);
      });
      return visible;
    }

    const SCOPE_TIERS_JS = [
      { key:'all', label:'All Open & Closed Items', minAmt:0, openOnly:false, minDays:0 },
      { key:'open', label:'Open / Unresolved Backlog Only', minAmt:0, openOnly:true, minDays:0 },
      { key:'gt3d', label:'Duration >= 3 Days Watchlist', minAmt:0, openOnly:false, minDays:3 },
      { key:'gt7d', label:'Duration >= 7 Days Overdue', minAmt:0, openOnly:true, minDays:7 },
      { key:'gt10d', label:'Duration >= 10 Days Critical SLA', minAmt:0, openOnly:true, minDays:10 },
      { key:'amt1k', label:'Amount >= 1,000 Material Claims', minAmt:1000, openOnly:false, minDays:0 },
      { key:'amt2500', label:'Amount >= 2,500 Executive Threshold', minAmt:2500, openOnly:false, minDays:0 },
      { key:'amt5k', label:'Amount >= 5,000 High-Value Exceptions', minAmt:5000, openOnly:false, minDays:0 },
      { key:'closed', label:'Settled / Closed & Credit Note Received', minAmt:0, openOnly:false, minDays:0 },
      { key:'esc', label:'Escalated & High-Risk Exposure', minAmt:0, openOnly:true, minDays:0 }
    ];
    const METRIC_LENSES_JS = [
      'Financial Exposure Summary',
      'Duration & Latency Breakdown',
      'Reconciliation Match Verification',
      'Month-End Accrual Risk Audit',
      'Line-by-Line Audit Extract'
    ];
    const REPORTS_500_JS = [];
    (function build500() {
      let n = 1;
      for (let fi = 0; fi < REPORT_FAMILIES.length; fi++) {
        const fam = REPORT_FAMILIES[fi];
        for (let ti = 0; ti < SCOPE_TIERS_JS.length; ti++) {
          const tier = SCOPE_TIERS_JS[ti];
          for (let li = 0; li < METRIC_LENSES_JS.length; li++) {
            const lens = METRIC_LENSES_JS[li];
            REPORTS_500_JS.push({
              code: 'RPT-' + String(n).padStart(3, '0'),
              num: n,
              familyId: fam.id,
              familyName: fam.name,
              title: fam.name + ' - ' + lens + ' (' + tier.label + ')',
              criteriaLabel: fam.id + ' · ' + tier.key + ' · L' + (li + 1),
              tier: tier,
              lensIdx: li
            });
            n++;
          }
        }
      }
    })();

    let RPT_FAMILY = 'ALL';
    let RPT_SEARCH = '';
    let RPT_DATE_FROM = '';
    let RPT_DATE_TO = '';
    let RPT_PAGE = 0;
    let RPT_ACTIVE = REPORTS_500_JS[0];
    let FIN_SUBTAB = 0;
    let EDI_SELECTED_ID = '';
    let WF_ACTIVE_IDX = 0;
    let SNAP_NAME_IN = '';
    let SNAP_DATE_IN = new Date().toISOString().slice(0, 10);
    let SNAP_RENAME_ID = '';
    let SNAP_RENAME_VAL = '';
    let VAULT_PDF_Q = '';

    function isClosedStatusJs(st) {
      const s = String(st || '').toLowerCase();
      return s === 'closed' || s === 'credit note received' || s === 'posted' || s === 'approved' || s === 'drafted';
    }
    function analyzeLifecycleJs(dateEntered, statusHistory, currentStatus) {
      const hist = (Array.isArray(statusHistory) ? statusHistory : []).slice().sort((a, b) => String(a.changedAt||'').localeCompare(String(b.changedAt||'')));
      const startMs = Date.parse(String(dateEntered||'').replace(' ', 'T')) || Date.now();
      const nowMs = Date.now();
      let prevMs = startMs;
      let firstActionMs = null;
      let firstActionDate = '';
      let closedOrDraftedDate = '';
      const rows = hist.map((h, idx) => {
        const curMs = Date.parse(String(h.changedAt||'').replace(' ', 'T')) || prevMs;
        const stageDays = Math.max(0, Math.round(((curMs - prevMs) / 86400000) * 10) / 10);
        const cumDays = Math.max(0, Math.round(((curMs - startMs) / 86400000) * 10) / 10);
        if (firstActionMs === null && idx > 0) {
          firstActionMs = Math.max(0, curMs - startMs);
          firstActionDate = String(h.changedAt || '').slice(0, 10);
        }
        if (isClosedStatusJs(h.toStatus)) {
          closedOrDraftedDate = String(h.changedAt || '').slice(0, 10);
        }
        prevMs = curMs;
        return Object.assign({}, h, { stageLabel: stageDays + 'd', cumLabel: cumDays + 'd' });
      });
      const totalDays = Math.max(0, Math.round(((nowMs - startMs) / 86400000) * 10) / 10);
      const firstActDays = firstActionMs !== null ? (Math.round((firstActionMs / 86400000) * 10) / 10) + 'd' : '0d';
      return { rows, totalDays, firstActDays, firstActionDate: firstActionDate || '—', closedOrDraftedDate: closedOrDraftedDate || '—', stageCount: rows.length, closed: isClosedStatusJs(currentStatus) };
    }

    function matchesProjectDateRangeJs(dateStr) {
      const d10 = String(dateStr || '').slice(0, 10);
      if (!d10) return !RPT_DATE_FROM && !RPT_DATE_TO;
      if (RPT_DATE_FROM && d10 < RPT_DATE_FROM) return false;
      if (RPT_DATE_TO && d10 > RPT_DATE_TO) return false;
      return true;
    }

    function computeReportJs(def) {
      const tier = def.tier, lensIdx = def.lensIdx;
      const qList = (WB.queries || []).filter(q => {
        if (!matchesProjectDateRangeJs(q.dateHourQuery || q.dateInvoice)) return false;
        const closed = isClosedStatusJs(q.statut);
        if (tier.openOnly && closed) return false;
        if (tier.key === 'closed' && !closed) return false;
        if (tier.key === 'esc' && String(q.statut||'').toLowerCase() !== 'escalated') return false;
        if ((Number(q.amount) || 0) < tier.minAmt) return false;
        if (getAgeDays(q.dateHourQuery || q.dateInvoice) < tier.minDays) return false;
        return true;
      });
      const dList = (WB.drafts || []).filter(d => {
        if (!matchesProjectDateRangeJs(d.createdAt)) return false;
        const closed = isClosedStatusJs(d.statut || 'New');
        if (tier.openOnly && closed) return false;
        if (tier.key === 'closed' && !closed) return false;
        if ((Number(d.amount) || 0) < tier.minAmt) return false;
        if (getAgeDays(d.createdAt) < tier.minDays) return false;
        return true;
      });
      const rList = (WB.requests || []).filter(r => {
        if (!matchesProjectDateRangeJs(r.dateHourRequest || r.dateInvoice)) return false;
        const closed = isClosedStatusJs(r.statut);
        if (tier.openOnly && closed) return false;
        if (tier.key === 'closed' && !closed) return false;
        if ((Number(r.amount) || 0) < tier.minAmt) return false;
        if (getAgeDays(r.dateHourRequest || r.dateInvoice) < tier.minDays) return false;
        return true;
      });

      if (lensIdx === 4 || def.familyId === 'lifecycle_sla') {
        if (def.familyId === 'draft_duration') {
          const rows = dList.map(d => {
            const lc = analyzeLifecycleJs(d.createdAt, d.statusHistory, d.statut || 'New');
            return [d.refAZ, d.company, d.supplier, d.invoiceCreditNo, d.statut||'New', String(d.createdAt||'').slice(0,10), lc.firstActionDate, lc.closedOrDraftedDate, lc.totalDays + 'd', Number(d.amount||0).toFixed(2), d.createdBy];
          });
          return { headers:['RefAZ','Co.','Supplier','Invoice','Statut','Date Entered','1st Action','Closed/Posted','Duration','Amount','Owner'], rows, count:rows.length, billed:dList.reduce((s,d)=>s+(Number(d.amount)||0),0), variance:0 };
        }
        if (def.familyId === 'request_audit') {
          const rows = rList.map(r => {
            const lc = analyzeLifecycleJs(r.dateHourRequest, r.statusHistory, r.statut);
            return [r.idRequest, r.company, r.supplier, r.nInvoice, r.typeRequest, r.statut, String(r.dateHourRequest||'').slice(0,10), lc.firstActionDate, lc.totalDays + 'd', Number(r.amount).toFixed(2), Number(r.differenceAmount).toFixed(2)];
          });
          return { headers:['ID Request','Co.','Supplier','Invoice','Type','Statut','Date Entered','1st Action','Duration','Billed','Variance'], rows, count:rows.length, billed:rList.reduce((s,r)=>s+Number(r.amount||0),0), variance:rList.reduce((s,r)=>s+Number(r.differenceAmount||0),0) };
        }
        const rows = qList.map(q => {
          const lc = analyzeLifecycleJs(q.dateHourQuery, q.statusHistory, q.statut);
          return [q.idQuery, q.company, q.supplier, q.nInvoice, q.dateInvoice || '—', q.typeQuery, q.statut + (q.refAZ ? ' (' + q.refAZ + ')' : ''), String(q.dateHourQuery||'').slice(0,10), lc.firstActionDate, lc.closedOrDraftedDate, lc.totalDays + 'd', Number(q.amount).toFixed(2), Number(q.differenceAmount).toFixed(2)];
        });
        return { headers:['ID Query','Co.','Supplier','Invoice','Date Inv','Query Type','Statut / RefAZ','Date Entered','1st Action','Drafted/Closed','Duration','Billed','Variance'], rows, count:rows.length, billed:qList.reduce((s,q)=>s+Number(q.amount||0),0), variance:qList.reduce((s,q)=>s+Number(q.differenceAmount||0),0) };
      }

      if (def.familyId === 'draft_duration') {
        const grp = {};
        dList.forEach(d => {
          const k = d.company + ' · ' + (d.statut || 'New');
          if (!grp[k]) grp[k] = { k, c:0, amt:0, days:0, max:0, earliest:'', latest:'' };
          const ag = getAgeDays(d.createdAt);
          const dt = String(d.createdAt || '').slice(0, 10);
          if (dt && (!grp[k].earliest || dt < grp[k].earliest)) grp[k].earliest = dt;
          if (dt && (!grp[k].latest || dt > grp[k].latest)) grp[k].latest = dt;
          grp[k].c++; grp[k].amt += (Number(d.amount)||0); grp[k].days += ag; grp[k].max = Math.max(grp[k].max, ag);
        });
        const rows = Object.values(grp).map(g => [g.k, g.c, g.earliest || '—', g.latest || '—', g.amt.toFixed(2), (g.c? (g.days/g.c).toFixed(1) : '0') + 'd', g.max + 'd']);
        return { headers:['Entity & Draft Status','Draft Count','First Project Date','Latest Date','Total Draft Value','Avg Received->Draft Age','Max Age'], rows, count:dList.length, billed:dList.reduce((s,d)=>s+(Number(d.amount)||0),0), variance:0 };
      }

      const keyFn =
        def.familyId === 'company' ? (q => q.company) :
        def.familyId === 'supplier' ? (q => q.supplier) :
        def.familyId === 'query_type' ? (q => q.typeQuery) :
        def.familyId === 'charge_type' ? (q => q.typeCharge) :
        def.familyId === 'team_resp' ? (q => q.responsable + ' (' + q.team + ')') :
        def.familyId === 'period_exception' ? (q => String(q.dateHourQuery||'').slice(0,7) || '2026-12') :
        (q => q.company + ' · ' + q.statut);

      const map = {};
      let gBil = 0, gVar = 0;
      qList.forEach(q => {
        const k = keyFn(q) || 'Unassigned';
        if (!map[k]) map[k] = { k, c:0, open:0, bil:0, diff:0, days:0, max:0, minDate:'', maxDate:'' };
        const bil = Number(q.amount)||0, diff = Number(q.differenceAmount)||0, ag = getAgeDays(q.dateHourQuery);
        const dt = String(q.dateHourQuery || q.dateInvoice || '').slice(0, 10);
        if (dt && (!map[k].minDate || dt < map[k].minDate)) map[k].minDate = dt;
        if (dt && (!map[k].maxDate || dt > map[k].maxDate)) map[k].maxDate = dt;
        map[k].c++; if (!isClosedStatusJs(q.statut)) map[k].open++;
        map[k].bil += bil; map[k].diff += diff; map[k].days += ag; map[k].max = Math.max(map[k].max, ag);
        gBil += bil; gVar += diff;
      });
      const rows = Object.values(map).sort((a,b)=>b.diff-a.diff).map(m => [
        m.k, m.c, m.open, m.minDate || '—', m.maxDate || '—', Number(m.bil.toFixed(2)), Number(m.diff.toFixed(2)),
        (m.bil>0 ? ((m.diff/m.bil)*100).toFixed(1) : '0.0') + '%',
        (m.c>0 ? (m.days/m.c).toFixed(1) : '0') + 'd', m.max + 'd'
      ]);
      return { headers:['Audit Dimension','Lines','Open','From Date','To Date','Total Billed','Disputed Variance','Var %','Avg Dur.','Max Dur.'], rows, count:qList.length, billed:Number(gBil.toFixed(2)), variance:Number(gVar.toFixed(2)) };
    }

    function renderReports500(el) {
      if (!CURRENT_USER || CURRENT_USER.role !== 'admin') {
        el.innerHTML = '<div class="panel"><div class="panel-head"><h3>ADMIN AUTHORIZATION REQUIRED · 500 DURATION &amp; PROJECT REPORTS</h3></div><div style="padding:24px;"><div class="alert alert-err">Access Denied: The 500 Financial, Duration Query &amp; Project Date Audit Reports module is restricted exclusively to Administrator accounts.</div><button type="button" class="btn-light" onclick="returnToDashboard()">&larr; Return to Dashboard</button></div></div>';
        return;
      }
      const fams = REPORT_FAMILIES;
      const q = RPT_SEARCH.trim().toLowerCase();
      const filtered = REPORTS_500_JS.filter(r => (RPT_FAMILY === 'ALL' || r.familyId === RPT_FAMILY) && (!q || (r.code + ' ' + r.title + ' ' + r.criteriaLabel).toLowerCase().includes(q)));
      const perPage = 18;
      const totalPages = Math.max(1, Math.ceil(filtered.length / perPage));
      if (RPT_PAGE >= totalPages) RPT_PAGE = 0;
      const pageItems = filtered.slice(RPT_PAGE * perPage, (RPT_PAGE + 1) * perPage);
      const exec = RPT_ACTIVE ? computeReportJs(RPT_ACTIVE) : { headers:[], rows:[], count:0, billed:0, variance:0 };

      el.innerHTML =
        '<div class="panel"><div class="panel-head"><div><h3>ADMIN 500 DURATION QUERY &amp; PROJECT DATE AUDIT REPORTS (RPT-001 to RPT-500)</h3><p>Admin-exclusive Duration, Project Dates (Start/End), Received-to-Drafted, Draft-to-Posted &amp; Reconciliation Analytics</p></div>' +
        '<div style="display:flex;gap:6px;">' + exportBtns(RPT_ACTIVE.code, RPT_ACTIVE.code + ' ' + RPT_ACTIVE.title, exec.headers, exec.rows) + '</div></div>' +
        '<div style="padding:10px 14px;background:#f8fafc;border-bottom:1px solid #cbd5e1;display:flex;flex-wrap:wrap;gap:8px;align-items:center;">' +
          '<input id="rptSearchIn" placeholder="Search 500 reports (RPT-001, duration, reconciliation, accrual...)" value="' + esc(RPT_SEARCH) + '" style="flex:1;min-width:210px;" />' +
          '<label style="font-size:11px;font-weight:700;">Project From: <input id="rptFrom" type="date" value="' + esc(RPT_DATE_FROM) + '" onchange="RPT_DATE_FROM=this.value;renderReports500(document.getElementById(\\'viewContent\\'))" /></label>' +
          '<label style="font-size:11px;font-weight:700;">To: <input id="rptTo" type="date" value="' + esc(RPT_DATE_TO) + '" onchange="RPT_DATE_TO=this.value;renderReports500(document.getElementById(\\'viewContent\\'))" /></label>' +
          '<button type="button" class="btn-light" onclick="setRptDatePreset(\\'MONTH\\')">This Month</button>' +
          '<button type="button" class="btn-light" onclick="setRptDatePreset(\\'30D\\')">Last 30d</button>' +
          '<button type="button" class="btn-light" onclick="setRptDatePreset(\\'ALL\\')">All Dates</button>' +
        '</div>' +
        '<div style="padding:8px 14px;background:#fff;border-bottom:1px solid #cbd5e1;display:flex;flex-wrap:wrap;gap:6px;align-items:center;">' +
          '<button class="' + (RPT_FAMILY==='ALL'?'btn-primary':'btn-light') + '" onclick="RPT_FAMILY=\\'ALL\\';RPT_PAGE=0;renderActiveView(document.getElementById(\\'viewContent\\'))">All 500</button>' +
          fams.map(f => '<button class="' + (RPT_FAMILY===f.id?'btn-primary':'btn-light') + '" onclick="RPT_FAMILY=\\'' + f.id + '\\';RPT_PAGE=0;renderActiveView(document.getElementById(\\'viewContent\\'))">' + f.index + '. ' + esc(f.name.split(' ')[0]) + '</button>').join('') +
        '</div>' +
        '<div class="grid-2" style="padding:12px;">' +
          '<div style="border:1px solid #cbd5e1;border-radius:8px;overflow:hidden;">' +
            '<div style="background:#0f172a;color:#fff;padding:8px 12px;display:flex;justify-content:space-between;align-items:center;font-size:11px;">' +
              '<strong>Matching Reports (' + filtered.length + ' / 500)</strong>' +
              '<span><button class="btn-dark" onclick="if(RPT_PAGE>0){RPT_PAGE--;renderActiveView(document.getElementById(\\'viewContent\\'))}">Prev</button> Page ' + (RPT_PAGE + 1) + '/' + totalPages + ' <button class="btn-dark" onclick="if(RPT_PAGE+1<' + totalPages + '){RPT_PAGE++;renderActiveView(document.getElementById(\\'viewContent\\'))}">Next</button></span>' +
            '</div>' +
            '<div style="max-height:430px;overflow-y:auto;">' +
              pageItems.map(r => '<div onclick="selectRpt500(' + r.num + ')" style="padding:7px 10px;border-bottom:1px solid #e2e8f0;cursor:pointer;background:' + (RPT_ACTIVE && RPT_ACTIVE.num===r.num?'#eff6ff':'#fff') + ';"><div style="display:flex;justify-content:space-between;"><strong class="mono" style="color:#1e40af;font-size:11px;">' + r.code + '</strong><span class="mono" style="font-size:10px;color:#64748b;">' + esc(r.criteriaLabel) + '</span></div><div style="font-size:11px;font-weight:600;color:#0f172a;">' + esc(r.title) + '</div></div>').join('') +
            '</div>' +
          '</div>' +
          '<div style="border:1px solid #cbd5e1;border-radius:8px;overflow:hidden;">' +
            '<div style="background:#172554;color:#fff;padding:10px 12px;"><div class="mono" style="font-size:10px;color:#93c5fd;">' + RPT_ACTIVE.code + ' · LIVE REPORT EXECUTION' + ((RPT_DATE_FROM || RPT_DATE_TO) ? (' · WINDOW ' + (RPT_DATE_FROM || 'START') + ' TO ' + (RPT_DATE_TO || 'TODAY')) : '') + '</div><strong style="font-size:13px;">' + esc(RPT_ACTIVE.title) + '</strong></div>' +
            '<div class="ap-kpis" style="padding:10px;margin-bottom:0;background:#f8fafc;">' +
              '<div class="ap-kpi"><div class="lbl">Records Matched</div><div class="val">' + exec.count + '</div></div>' +
              '<div class="ap-kpi"><div class="lbl">Total Billed</div><div class="val">' + exec.billed.toFixed(2) + '</div></div>' +
              '<div class="ap-kpi"><div class="lbl">Disputed Variance</div><div class="val" style="color:#b91c1c;">' + exec.variance.toFixed(2) + '</div></div>' +
            '</div>' +
            '<div class="table-scroll" style="max-height:330px;"><table><thead><tr>' + exec.headers.map(h => '<th>' + esc(h) + '</th>').join('') + '</tr></thead><tbody>' +
              (exec.rows.length ? exec.rows.slice(0, 80).map(row => '<tr>' + row.map(c => '<td>' + esc(c) + '</td>').join('') + '</tr>').join('') : '<tr><td colspan="' + Math.max(1, exec.headers.length) + '" style="text-align:center;padding:20px;color:#64748b;">No records match this report criteria.</td></tr>') +
            '</tbody></table></div>' +
          '</div>' +
        '</div></div>';

      const si = document.getElementById('rptSearchIn');
      if (si) si.oninput = (e) => { RPT_SEARCH = e.target.value; RPT_PAGE = 0; renderReports500(el); };
    }
    window.setRptDatePreset = (preset) => {
      const now = new Date();
      if (preset === 'ALL') { RPT_DATE_FROM = ''; RPT_DATE_TO = ''; }
      else if (preset === 'MONTH') { RPT_DATE_FROM = now.toISOString().slice(0, 8) + '01'; RPT_DATE_TO = now.toISOString().slice(0, 10); }
      else if (preset === '30D') { const d = new Date(Date.now() - 30 * 86400000); RPT_DATE_FROM = d.toISOString().slice(0, 10); RPT_DATE_TO = now.toISOString().slice(0, 10); }
      renderReports500(document.getElementById('viewContent'));
    };
    window.selectRpt500 = (num) => {
      RPT_ACTIVE = REPORTS_500_JS.find(r => r.num === num) || REPORTS_500_JS[0];
      renderActiveView(document.getElementById('viewContent'));
    };

    function crc32BytesJs(buf) {
      let c = 0xffffffff;
      for (let i = 0; i < buf.length; i++) {
        c ^= buf[i];
        for (let k = 0; k < 8; k++) c = (c >>> 1) ^ (0xedb88320 & -(c & 1));
      }
      return (c ^ 0xffffffff) >>> 0;
    }

    function buildSimpleZipUint8(entries) {
      const enc = new TextEncoder();
      const parts = [];
      const central = [];
      let offset = 0;
      for (let i = 0; i < entries.length; i++) {
        const nameBytes = enc.encode(entries[i].name);
        const data = entries[i].data;
        const crc = crc32BytesJs(data);
        const lfh = new Uint8Array(30 + nameBytes.length);
        const dv = new DataView(lfh.buffer);
        dv.setUint32(0, 0x04034b50, true);
        dv.setUint16(4, 20, true);
        dv.setUint16(6, 0x0800, true);
        dv.setUint16(8, 0, true);
        dv.setUint16(10, 0, true);
        dv.setUint16(12, 0, true);
        dv.setUint32(14, crc, true);
        dv.setUint32(18, data.length, true);
        dv.setUint32(22, data.length, true);
        dv.setUint16(26, nameBytes.length, true);
        dv.setUint16(28, 0, true);
        lfh.set(nameBytes, 30);
        parts.push(lfh, data);

        const cdh = new Uint8Array(46 + nameBytes.length);
        const cdv = new DataView(cdh.buffer);
        cdv.setUint32(0, 0x02014b50, true);
        cdv.setUint16(4, 20, true);
        cdv.setUint16(6, 20, true);
        cdv.setUint16(8, 0x0800, true);
        cdv.setUint16(10, 0, true);
        cdv.setUint16(12, 0, true);
        cdv.setUint16(14, 0, true);
        cdv.setUint32(16, crc, true);
        cdv.setUint32(20, data.length, true);
        cdv.setUint32(24, data.length, true);
        cdv.setUint16(28, nameBytes.length, true);
        cdv.setUint16(30, 0, true);
        cdv.setUint16(32, 0, true);
        cdv.setUint16(34, 0, true);
        cdv.setUint16(36, 0, true);
        cdv.setUint32(38, 0, true);
        cdv.setUint32(42, offset, true);
        cdh.set(nameBytes, 46);
        central.push(cdh);
        offset += lfh.length + data.length;
      }
      let centralSize = 0;
      central.forEach(c => { centralSize += c.length; });
      const eocd = new Uint8Array(22);
      const edv = new DataView(eocd.buffer);
      edv.setUint32(0, 0x06054b50, true);
      edv.setUint16(4, 0, true);
      edv.setUint16(6, 0, true);
      edv.setUint16(8, entries.length, true);
      edv.setUint16(10, entries.length, true);
      edv.setUint32(12, centralSize, true);
      edv.setUint32(16, offset, true);
      edv.setUint16(20, 0, true);

      const totalLen = offset + centralSize + eocd.length;
      const out = new Uint8Array(totalLen);
      let pos = 0;
      parts.forEach(p => { out.set(p, pos); pos += p.length; });
      central.forEach(c => { out.set(c, pos); pos += c.length; });
      out.set(eocd, pos);
      return out;
    }

    window.downloadAllPdfsZip = async () => {
      if (!CURRENT_USER || CURRENT_USER.role !== 'admin') return;
      const queryGroups = new Map();
      (WB.queries || []).forEach(q => {
        if (!queryGroups.has(q.idQuery)) queryGroups.set(q.idQuery, []);
        queryGroups.get(q.idQuery).push(q);
      });
      const requestGroups = new Map();
      (WB.requests || []).forEach(r => {
        if (!requestGroups.has(r.idRequest)) requestGroups.set(r.idRequest, []);
        requestGroups.get(r.idRequest).push(r);
      });
      const tasks = [];
      queryGroups.forEach((lines, idQ) => {
        const head = lines[0];
        const totAmt = lines.reduce((s, r) => s + (Number(r.amount) || 0), 0);
        tasks.push({
          name: fmtAdminPdfArchiveName({ supplier: head.supplier, company: head.company, ticketId: idQ, amount: totAmt, typeQuery: head.typeQuery || 'Query' }),
          opts: buildQueryDossierPdfOpts(idQ)
        });
      });
      requestGroups.forEach((lines, idR) => {
        const head = lines[0];
        const totAmt = lines.reduce((s, r) => s + (Number(r.amount) || 0), 0);
        tasks.push({
          name: fmtAdminPdfArchiveName({ supplier: head.supplier, company: head.company, ticketId: idR, amount: totAmt, typeQuery: head.typeRequest || 'Request' }),
          opts: buildRequestDossierPdfOpts(idR)
        });
      });
      (WB.drafts || []).forEach(d => {
        tasks.push({
          name: fmtAdminPdfArchiveName({ supplier: d.supplier, company: d.company, ticketId: d.refAZ, amount: d.amount || 0, typeQuery: 'Draft Pre-Posting' }),
          opts: buildDraftDossierPdfOpts(d)
        });
      });
      if (!tasks.length) {
        SYNC_NOTICE = 'No Queries, Requests, or Drafts found to bundle into PDF ZIP archive.';
        render();
        return;
      }
      SYNC_NOTICE = 'Building complete merged PDF dossiers (details + history + commercial PDFs) for ' + tasks.length + ' ticket(s)...';
      render();
      const entries = [];
      const usedNames = new Set();
      for (let i = 0; i < tasks.length; i++) {
        const t = tasks[i];
        if (!t.opts) continue;
        try {
          const buf = await buildEditorialDossierPdfBytes(t.opts);
          if (buf && buf.byteLength > 0) {
            let fname = t.name || ('Document_' + (i + 1) + '.pdf');
            if (usedNames.has(fname)) {
              const base = fname.replace(/\\.pdf$/i, '');
              let k = 2;
              while (usedNames.has(base + '_' + k + '.pdf')) k++;
              fname = base + '_' + k + '.pdf';
            }
            usedNames.add(fname);
            entries.push({ name: fname, data: buf });
          }
        } catch (err) {}
      }
      if (!entries.length) {
        SYNC_NOTICE = 'Failed to build merged PDF dossiers for archive.';
        render();
        return;
      }
      const zipBytes = buildSimpleZipUint8(entries);
      const dt = new Date().toISOString().slice(0, 10);
      const a = document.createElement('a');
      a.href = URL.createObjectURL(new Blob([zipBytes], { type: 'application/zip' }));
      a.download = 'FinLedger_All_Merged_PDFs_' + dt + '.zip';
      document.body.appendChild(a); a.click(); document.body.removeChild(a);
      SYNC_NOTICE = 'Downloaded ' + entries.length + ' merged PDF dossier(s) (details + history + attachments) named Supplier-Company-TicketID-Amount-TypeQuery.pdf.';
      render();
    };

    window.downloadAllDataAndFilesZip = async () => {
      if (!CURRENT_USER || CURRENT_USER.role !== 'admin') return;
      const enc = new TextEncoder();
      const csvEsc = (v) => {
        const s = v === null || v === undefined ? '' : String(v);
        if (s.includes('"') || s.includes(',') || s.includes('\\n')) return '"' + s.replace(/"/g, '""') + '"';
        return s;
      };
      const toCsvBytes = (rows) => {
        if (!Array.isArray(rows) || !rows.length) return enc.encode('');
        const keys = [];
        rows.forEach(r => Object.keys(r || {}).forEach(k => { if (!keys.includes(k)) keys.push(k); }));
        const lines = [keys.map(csvEsc).join(',')];
        rows.forEach(r => lines.push(keys.map(k => {
          const val = r ? r[k] : '';
          return csvEsc(typeof val === 'object' && val !== null ? JSON.stringify(val) : val);
        }).join(',')));
        return enc.encode(lines.join('\\r\\n'));
      };
      SYNC_NOTICE = 'Packaging all tables (CSV + JSON), Basket files, and merged PDF dossiers into one ZIP...';
      render();
      const entries = [];
      const used = new Set();
      const addUnique = (name, data) => {
        if (!data || !data.byteLength) return;
        let finalName = name;
        let k = 2;
        while (used.has(finalName)) {
          const dot = name.lastIndexOf('.');
          finalName = dot > 0 ? name.slice(0, dot) + '_' + k + name.slice(dot) : name + '_' + k;
          k++;
        }
        used.add(finalName);
        entries.push({ name: finalName, data });
      };

      // 1. Complete JSON workbook
      addUnique('tables/workbook_complete.json', enc.encode(JSON.stringify(WB, null, 2)));
      // 2. All CSV tables
      const tableMap = [
        ['companies', WB.companies],
        ['teams', WB.teams],
        ['responsible', WB.responsible],
        ['suppliers', WB.suppliers],
        ['charge_types', WB.chargeTypes],
        ['query_types', WB.queryTypes],
        ['statuses', WB.statuses],
        ['drafts', WB.drafts],
        ['queries', WB.queries],
        ['requests', WB.requests],
        ['unposted', WB.unposted],
        ['identification_ie', WB.identificationIE],
        ['identification_uk', WB.identificationUK],
        ['identification_efs', WB.identificationEFS],
        ['scenario_matrix', WB.scenarioMatrix],
        ['field_schemas', WB.fieldSchemas],
        ['decisions', WB.decisions],
        ['edi_transactions', WB.ediTransactions],
        ['basket_files', WB.basketFiles || []]
      ];
      tableMap.forEach(([tName, rows]) => {
        addUnique('tables/' + tName + '.csv', toCsvBytes(rows || []));
      });

      // 3. Basket uploaded files
      for (const bf of (WB.basketFiles || [])) {
        try {
          const buf = await sbFetchBasketFileBytes(bf);
          if (buf) addUnique('files/basket/' + String(bf.fileName || bf.id).replace(/[^a-zA-Z0-9._-]/g, '_'), buf);
        } catch (e) {}
      }

      // 4. Merged PDF dossiers (each PDF contains details + history + all attached PDFs one below one)
      const qGroups = new Map();
      (WB.queries || []).forEach(q => {
        if (!qGroups.has(q.idQuery)) qGroups.set(q.idQuery, []);
        qGroups.get(q.idQuery).push(q);
      });
      for (const [idQ, lines] of qGroups.entries()) {
        const head = lines[0];
        const totAmt = lines.reduce((s, r) => s + (Number(r.amount) || 0), 0);
        const opts = buildQueryDossierPdfOpts(idQ);
        if (opts) {
          try {
            const buf = await buildEditorialDossierPdfBytes(opts);
            addUnique('merged_dossiers/queries/' + fmtAdminPdfArchiveName({ supplier: head.supplier, company: head.company, ticketId: idQ, amount: totAmt, typeQuery: head.typeQuery || 'Query' }), buf);
          } catch (e) {}
        }
      }
      const rGroups = new Map();
      (WB.requests || []).forEach(r => {
        if (!rGroups.has(r.idRequest)) rGroups.set(r.idRequest, []);
        rGroups.get(r.idRequest).push(r);
      });
      for (const [idR, lines] of rGroups.entries()) {
        const head = lines[0];
        const totAmt = lines.reduce((s, r) => s + (Number(r.amount) || 0), 0);
        const opts = buildRequestDossierPdfOpts(idR);
        if (opts) {
          try {
            const buf = await buildEditorialDossierPdfBytes(opts);
            addUnique('merged_dossiers/requests/' + fmtAdminPdfArchiveName({ supplier: head.supplier, company: head.company, ticketId: idR, amount: totAmt, typeQuery: head.typeRequest || 'Request' }), buf);
          } catch (e) {}
        }
      }
      for (const d of (WB.drafts || [])) {
        const opts = buildDraftDossierPdfOpts(d);
        if (opts) {
          try {
            const buf = await buildEditorialDossierPdfBytes(opts);
            addUnique('merged_dossiers/drafts/' + fmtAdminPdfArchiveName({ supplier: d.supplier, company: d.company, ticketId: d.refAZ, amount: d.amount || 0, typeQuery: 'Draft Pre-Posting' }), buf);
          } catch (e) {}
        }
      }

      const zipBytes = buildSimpleZipUint8(entries);
      const dt = new Date().toISOString().slice(0, 10);
      const a = document.createElement('a');
      a.href = URL.createObjectURL(new Blob([zipBytes], { type: 'application/zip' }));
      a.download = 'FinLedger_All_Files_And_Tables_' + dt + '.zip';
      document.body.appendChild(a); a.click(); document.body.removeChild(a);
      SYNC_NOTICE = 'Exported complete ZIP archive (' + entries.length + ' files & tables).';
      render();
    };

    async function readSimpleZipEntries(arrayBuf) {
      const bytes = new Uint8Array(arrayBuf);
      const dv = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
      let eocd = -1;
      const minPos = Math.max(0, bytes.length - 65557);
      for (let i = bytes.length - 22; i >= minPos; i--) {
        if (dv.getUint32(i, true) === 0x06054b50) { eocd = i; break; }
      }
      const out = new Map();
      if (eocd < 0) return out;
      const count = dv.getUint16(eocd + 10, true);
      let cd = dv.getUint32(eocd + 16, true);
      const dec = new TextDecoder('utf-8');
      for (let k = 0; k < count; k++) {
        if (cd + 46 > bytes.length || dv.getUint32(cd, true) !== 0x02014b50) break;
        const method = dv.getUint16(cd + 10, true);
        const compSz = dv.getUint32(cd + 20, true);
        const nLen = dv.getUint16(cd + 28, true);
        const xLen = dv.getUint16(cd + 30, true);
        const cLen = dv.getUint16(cd + 32, true);
        const lOff = dv.getUint32(cd + 42, true);
        const name = dec.decode(bytes.subarray(cd + 46, cd + 46 + nLen)).replace(/\\\\/g, '/');
        cd += 46 + nLen + xLen + cLen;
        if (name.endsWith('/')) continue;
        if (lOff + 30 > bytes.length || dv.getUint32(lOff, true) !== 0x04034b50) continue;
        const lnLen = dv.getUint16(lOff + 26, true);
        const lxLen = dv.getUint16(lOff + 28, true);
        const dStart = lOff + 30 + lnLen + lxLen;
        const slice = bytes.subarray(dStart, dStart + compSz);
        if (method === 0) {
          out.set(name, slice);
        } else if (method === 8 && typeof DecompressionStream !== 'undefined') {
          try {
            const ds = new DecompressionStream('deflate-raw');
            const w = ds.writable.getWriter();
            w.write(slice); w.close();
            const resBuf = await new Response(ds.readable).arrayBuffer();
            out.set(name, new Uint8Array(resBuf));
          } catch (e) {}
        }
      }
      return out;
    }

    window.showImportJournalModal = (journal) => {
      window._lastImportJournal = journal;
      let host = document.getElementById('importJournalModal');
      if (!host) {
        host = document.createElement('div');
        host.id = 'importJournalModal';
        host.style.cssText = 'position:fixed;inset:0;z-index:95;background:rgba(15,23,42,0.75);display:flex;align-items:center;justify-content:center;padding:16px;';
        document.body.appendChild(host);
      }
      const flt = window._importJournalFilter || 'all';
      const rows = (journal.entries || []).filter(e => flt === 'all' || e.status === flt);
      host.innerHTML = '<div style="width:100%;max-width:980px;max-height:90vh;background:#fff;border-radius:12px;overflow:hidden;display:flex;flex-direction:column;box-shadow:0 25px 60px rgba(0,0,0,0.45);">' +
        '<div style="background:#0f172a;color:#fff;padding:12px 16px;display:flex;justify-content:space-between;align-items:center;gap:10px;flex-wrap:wrap;">' +
          '<div><strong style="font-size:14px;">Import Data Journal</strong><div class="mono" style="font-size:10px;color:#cbd5e1;">' + esc(journal.fileName) + ' · ' + esc(journal.importedAt) + '</div></div>' +
          '<div style="display:flex;gap:6px;align-items:center;">' +
            '<button type="button" class="btn-primary" style="background:#047857;font-size:11px;padding:5px 10px;" onclick="window.downloadImportJournalCsv()">Download Journal (CSV)</button>' +
            '<button type="button" class="btn-dark" style="font-size:11px;padding:5px 10px;" onclick="document.getElementById(\\'importJournalModal\\')?.remove()">Close</button>' +
          '</div>' +
        '</div>' +
        '<div style="padding:14px;overflow-y:auto;display:flex;flex-direction:column;gap:12px;">' +
          '<div style="display:grid;grid-template-columns:repeat(3,1fr);gap:10px;">' +
            '<div style="padding:10px;border-radius:8px;border:1px solid #a7f3d0;background:#ecfdf5;"><div style="font-size:11px;color:#065f46;font-weight:700;">Added (Imported)</div><div class="mono" style="font-size:20px;font-weight:800;color:#047857;">' + journal.totals.added + '</div></div>' +
            '<div style="padding:10px;border-radius:8px;border:1px solid #fde68a;background:#fffbeb;"><div style="font-size:11px;color:#92400e;font-weight:700;">Ignored (Already Existed)</div><div class="mono" style="font-size:20px;font-weight:800;color:#b45309;">' + journal.totals.ignored + '</div></div>' +
            '<div style="padding:10px;border-radius:8px;border:1px solid #fecaca;background:#fef2f2;"><div style="font-size:11px;color:#991b1b;font-weight:700;">Rejected (Error / Invalid)</div><div class="mono" style="font-size:20px;font-weight:800;color:#b91c1c;">' + journal.totals.rejected + '</div></div>' +
          '</div>' +
          '<div class="table-scroll" style="max-height:190px;border:1px solid #e2e8f0;border-radius:6px;"><table><thead><tr><th>Table</th><th class="num">Total</th><th class="num">Added</th><th class="num">Ignored</th><th class="num">Rejected</th></tr></thead><tbody>' +
            journal.tables.map(t => '<tr><td class="mono"><strong>' + esc(t.table) + '</strong></td><td class="num">' + t.total + '</td><td class="num" style="color:#047857;font-weight:700;">' + t.added + '</td><td class="num" style="color:#b45309;">' + t.ignored + '</td><td class="num" style="color:#b91c1c;">' + t.rejected + '</td></tr>').join('') +
          '</tbody></table></div>' +
          '<div style="display:flex;justify-content:space-between;align-items:center;gap:8px;flex-wrap:wrap;">' +
            '<strong style="font-size:12px;">Event Log (' + rows.length + ')</strong>' +
            '<div style="display:flex;gap:4px;">' + ['all','added','ignored','rejected'].map(k => '<button type="button" style="padding:3px 8px;font-size:10px;font-weight:700;border-radius:4px;border:1px solid #cbd5e1;cursor:pointer;text-transform:uppercase;background:' + (flt===k?'#0f172a':'#fff') + ';color:' + (flt===k?'#fff':'#334155') + ';" onclick="window._importJournalFilter=\\'' + k + '\\';window.showImportJournalModal(window._lastImportJournal)">' + k + '</button>').join('') + '</div>' +
          '</div>' +
          '<div class="table-scroll" style="max-height:240px;border:1px solid #e2e8f0;border-radius:6px;"><table><thead><tr><th>Status</th><th>Table</th><th>Key</th><th>Reason</th></tr></thead><tbody>' +
            rows.slice(0, 400).map(e => '<tr><td><strong style="color:' + (e.status==='added'?'#047857':e.status==='ignored'?'#b45309':'#b91c1c') + ';text-transform:uppercase;font-size:10px;">' + esc(e.status) + '</strong></td><td class="mono">' + esc(e.table) + '</td><td class="mono">' + esc(e.key) + '</td><td>' + esc(e.reason) + '</td></tr>').join('') +
          '</tbody></table></div>' +
        '</div>' +
      '</div>';
    };

    window.downloadImportJournalCsv = () => {
      const j = window._lastImportJournal;
      if (!j) return;
      const escC = (v) => { const s = String(v ?? ''); return (s.includes(',')||s.includes('"')||s.includes('\\n')) ? '"' + s.replace(/"/g,'""') + '"' : s; };
      const csv = ['Table,Key,Status,Reason'].concat((j.entries||[]).map(e => [e.table,e.key,e.status,e.reason].map(escC).join(','))).join('\\r\\n');
      const a = document.createElement('a');
      a.href = URL.createObjectURL(new Blob(['\\uFEFF' + csv], { type:'text/csv;charset=utf-8;' }));
      a.download = 'FinLedger_Import_Journal_' + new Date().toISOString().slice(0,10) + '.csv';
      document.body.appendChild(a); a.click(); document.body.removeChild(a);
    };

    window.importAllDataAndFilesZip = async (input) => {
      const file = input && input.files ? input.files[0] : null;
      if (input) input.value = '';
      if (!file) return;
      if (!CURRENT_USER || CURRENT_USER.role !== 'admin') {
        SYNC_NOTICE = 'Administrator authorization required to import data.';
        render(); return;
      }
      try {
        SYNC_NOTICE = 'Reading archive & checking duplicates...'; render();
        const buf = await file.arrayBuffer();
        const u8 = new Uint8Array(buf);
        const isZip = u8.length >= 4 && u8[0] === 0x50 && u8[1] === 0x4b;
        let incoming = null;
        if (isZip) {
          const entriesMap = await readSimpleZipEntries(buf);
          const wbBytes = entriesMap.get('tables/workbook_complete.json') || Array.from(entriesMap.entries()).find(([k]) => /(?:^|\\/)workbook_complete\\.json$/i.test(k))?.[1];
          if (!wbBytes) throw new Error('ZIP archive missing tables/workbook_complete.json (must match Export format).');
          incoming = JSON.parse(new TextDecoder('utf-8').decode(wbBytes));
        } else {
          const p = JSON.parse(new TextDecoder('utf-8').decode(u8));
          incoming = (p && typeof p.data === 'object' && p.data !== null) ? p.data : p;
        }
        const low = (v) => String(v ?? '').trim().toLowerCase();
        const entries = [];
        const tables = [];
        const mergeTbl = async (label, sbKey, targetArr, srcArr, bizKeyFn, reqFn) => {
          const list = Array.isArray(srcArr) ? srcArr : [];
          if (!list.length) return;
          const toArr = (v) => (Array.isArray(v) ? v : [v]).filter(Boolean);
          const seenIds = new Set(), seenBiz = new Set();
          (targetArr || []).forEach(ex => {
            if (ex && ex.id) seenIds.add(low(ex.id));
            toArr(bizKeyFn(ex || {})).forEach(bk => seenBiz.add(bk));
          });
          const toAdd = [];
          let ignored = 0, rejected = 0;
          list.forEach(row => {
            if (!row || typeof row !== 'object') { rejected++; entries.push({ table: label, key: '(invalid)', status: 'rejected', reason: 'Invalid object' }); return; }
            const disp = String(row.idQuery || row.idRequest || row.refAZ || row.company || row.supplierName || row.codeAzyra || row.responsible || row.typeCharge || row.typeQuery || row.typeStatut || row.id || 'row');
            const errMsg = reqFn ? reqFn(row) : null;
            if (errMsg) { rejected++; entries.push({ table: label, key: disp, status: 'rejected', reason: errMsg }); return; }
            const idK = row.id ? low(row.id) : '';
            const bizKs = toArr(bizKeyFn(row));
            const dupBiz = bizKs.find(bk => seenBiz.has(bk));
            if ((idK && seenIds.has(idK)) || dupBiz) {
              ignored++; entries.push({ table: label, key: disp, status: 'ignored', reason: dupBiz ? ('Duplicate already exists (' + dupBiz + ')') : 'Already exists (ID)' }); return;
            }
            if (idK) seenIds.add(idK);
            bizKs.forEach(bk => seenBiz.add(bk));
            toAdd.push(row);
            entries.push({ table: label, key: disp, status: 'added', reason: 'Imported new record' });
          });
          if (toAdd.length) {
            toAdd.forEach(r => targetArr.push(r));
            if (sbKey) {
              try { await sbImportTableRows(sbKey, toAdd); }
              catch (e) {
                entries.push({ table: label, key: '(supabase-sync)', status: 'rejected', reason: (e && e.message) ? e.message : 'Sync failed' });
              }
            }
          }
          tables.push({ table: label, total: list.length, added: toAdd.length, ignored, rejected });
        };

        await mergeTbl('companies', 'companies', WB.companies, incoming.companies, r => [low(r.company) ? 'co:'+low(r.company) : '', low(r.codeAzyra) ? 'code:'+low(r.codeAzyra) : ''], r => !low(r.company) ? 'Missing company' : null);
        await mergeTbl('teams', 'teams', WB.teams, incoming.teams, r => [low(r.codeAzyra) ? 'code:'+low(r.codeAzyra) : '', (low(r.company)&&low(r.codeAzyra)) ? low(r.company)+'|'+low(r.codeAzyra) : ''], r => !low(r.codeAzyra) ? 'Missing codeAzyra' : null);
        await mergeTbl('responsible', 'responsible', WB.responsible, incoming.responsible, r => low(r.responsible) ? 'resp:'+low(r.responsible) : '', r => !low(r.responsible) ? 'Missing responsible' : null);
        await mergeTbl('suppliers', 'suppliers', WB.suppliers, incoming.suppliers, r => [low(r.supplierName) ? 'supp:'+low(r.supplierName) : '', (low(r.company)&&low(r.supplierName)) ? low(r.company)+'|'+low(r.supplierName) : '', low(r.codeAzyra) ? 'code:'+low(r.codeAzyra) : ''], r => !low(r.supplierName) ? 'Missing supplierName' : null);
        await mergeTbl('charge_types', 'charge_types', WB.chargeTypes, incoming.chargeTypes, r => low(r.typeCharge), r => !low(r.typeCharge) ? 'Missing typeCharge' : null);
        await mergeTbl('query_types', 'query_types', WB.queryTypes, incoming.queryTypes, r => [low(r.typeQuery) ? 'qt:'+low(r.typeQuery) : '', low(r.concern)+'|'+low(r.typeQuery)], r => !low(r.typeQuery) ? 'Missing typeQuery' : null);
        await mergeTbl('statuses', 'statuses', WB.statuses, incoming.statuses, r => low(r.typeStatut), r => !low(r.typeStatut) ? 'Missing typeStatut' : null);
        await mergeTbl('drafts', 'drafts', WB.drafts, incoming.drafts, r => [low(r.refAZ) ? 'ref:'+low(r.refAZ) : '', (low(r.supplier)&&low(r.invoiceCreditNo)) ? 'inv:'+low(r.supplier)+'|'+low(r.invoiceCreditNo) : ''], r => (!low(r.company)||!low(r.supplier)) ? 'Missing company/supplier' : null);
        await mergeTbl('queries', 'queries', WB.queries, incoming.queries, r => [(low(r.supplier)&&low(r.nInvoice)) ? 'inv:'+low(r.supplier)+'|'+low(r.nInvoice) : '', (low(r.idQuery)&&low(r.nInvoice)) ? 'qid:'+low(r.idQuery)+'|'+low(r.nInvoice) : ''], r => !low(r.idQuery) ? 'Missing idQuery' : null);
        if (!WB.requests) WB.requests = [];
        await mergeTbl('requests', 'requests', WB.requests, incoming.requests, r => [(low(r.supplier)&&low(r.nInvoice)) ? 'inv:'+low(r.supplier)+'|'+low(r.nInvoice) : '', (low(r.idRequest)&&low(r.nInvoice)) ? 'rid:'+low(r.idRequest)+'|'+low(r.nInvoice) : ''], r => !low(r.idRequest) ? 'Missing idRequest' : null);
        await mergeTbl('unposted', 'unposted', WB.unposted, incoming.unposted, r => low(r.CompanyCode)+'|'+low(r.OurReference)+'|'+low(r.TheirReference));
        await mergeTbl('identification_ie', 'identification_ie', WB.identificationIE, incoming.identificationIE, r => low(r.CompanyCode)+'|'+low(r.OurReference)+'|'+low(r.TheirReference));
        await mergeTbl('identification_uk', 'identification_uk', WB.identificationUK, incoming.identificationUK, r => low(r.CompanyCode)+'|'+low(r.OurReference)+'|'+low(r.TheirReference));
        await mergeTbl('identification_efs', 'identification_efs', WB.identificationEFS, incoming.identificationEFS, r => low(r.CompanyCode)+'|'+low(r.OurReference)+'|'+low(r.TheirReference));

        const totals = tables.reduce((a, t) => ({ added: a.added + t.added, ignored: a.ignored + t.ignored, rejected: a.rejected + t.rejected }), { added: 0, ignored: 0, rejected: 0 });
        const journal = { fileName: file.name, importedAt: new Date().toISOString().replace('T',' ').slice(0,19), totals, tables, entries };
        SYNC_NOTICE = 'Import complete: ' + totals.added + ' added, ' + totals.ignored + ' ignored (already existed), ' + totals.rejected + ' rejected.';
        window._importJournalFilter = 'all';
        render();
        window.showImportJournalModal(journal);
      } catch (e) {
        SYNC_NOTICE = 'Import failed: ' + ((e && e.message) ? e.message : String(e));
        render();
      }
    };

    function renderDocumentsVault(el) {
      const snaps = WB.savedSnapshots || [];
      const isAdm = Boolean(CURRENT_USER && CURRENT_USER.role === 'admin');
      const allPdfs = [
        ...(WB.queries||[]).map(q => ({ kind:'Query', rawId:q.id, id:q.idQuery, pdfId:q.pdfId||q.id, name:fmtAdminPdfArchiveName({ supplier:q.supplier, company:q.company, ticketId:q.idQuery, amount:q.amount, typeQuery:q.typeQuery }), co:q.company, supp:q.supplier, amt:Number(q.amount||0).toFixed(2), link:q.browseLinkPdf })),
        ...(WB.requests||[]).map(r => ({ kind:'Request', rawId:r.id, id:r.idRequest, pdfId:r.pdfId||r.id, name:fmtAdminPdfArchiveName({ supplier:r.supplier, company:r.company, ticketId:r.idRequest, amount:r.amount, typeQuery:r.typeRequest }), co:r.company, supp:r.supplier, amt:Number(r.amount||0).toFixed(2), link:r.browseLinkPdf })),
        ...(WB.drafts||[]).map(d => ({ kind:'Draft', rawId:d.id, id:d.refAZ, pdfId:d.pdfId||d.id, name:fmtAdminPdfArchiveName({ supplier:d.supplier, company:d.company, ticketId:d.refAZ, amount:d.amount||0, typeQuery:'Draft Pre-Posting' }), co:d.company, supp:d.supplier, amt:d.amount?Number(d.amount).toFixed(2):'—', link:d.directLink }))
      ].filter(p => !VAULT_PDF_Q.trim() || (p.kind + ' ' + p.id + ' ' + p.name + ' ' + p.co + ' ' + p.supp).toLowerCase().includes(VAULT_PDF_Q.trim().toLowerCase()));

      el.innerHTML =
        '<div class="panel"><div class="panel-head"><div><h3>INTERNAL DATED DATASET SNAPSHOTS VAULT (' + snaps.length + ')</h3><p>Save all workbook tables internally by custom name &amp; date inside HTML, rename anytime, or activate as Data Actuel</p></div></div>' +
        '<div style="padding:12px 14px;">' +
          '<div style="display:flex;gap:8px;flex-wrap:wrap;margin-bottom:12px;align-items:end;background:#f8fafc;padding:10px;border:1px solid #cbd5e1;border-radius:8px;">' +
            '<div class="field" style="flex:1;min-width:200px;"><label>Snapshot Label *</label><input id="snapNameIn" value="' + esc(SNAP_NAME_IN) + '" placeholder="e.g. Month-End Cut-Off Verified Data" /></div>' +
            '<div class="field" style="width:150px;"><label>Dataset Date *</label><input id="snapDateIn" type="date" value="' + esc(SNAP_DATE_IN) + '" /></div>' +
            '<button type="button" class="btn-primary" onclick="createOfflineSnapshot()">Save Internal Dataset Snapshot</button>' +
          '</div>' +
          '<div class="table-scroll" style="max-height:260px;"><table><thead><tr><th style="width:12%;">Date</th><th style="width:28%;">Dataset Name</th><th style="width:24%;">Tables Summary</th><th style="width:12%;">Status</th><th style="width:24%;">Actions (Data Actuel / Rename / JSON)</th></tr></thead><tbody>' +
            snaps.map(s => {
              const isActive = WB.activeSnapshotId === s.id;
              return '<tr style="' + (isActive?'background:#eff6ff;':'') + '">' +
                '<td class="mono">' + esc(s.dateTag || String(s.savedAt||'').slice(0,10)) + '</td>' +
                '<td>' + (SNAP_RENAME_ID === s.id ? '<div style="display:flex;gap:4px;"><input id="snapRenVal" value="' + esc(SNAP_RENAME_VAL) + '" style="flex:1;" /><button class="btn-primary" onclick="commitRenameSnap(\\'' + esc(s.id) + '\\')">OK</button></div>' : '<strong>' + esc(s.name) + '</strong>') + '</td>' +
                '<td class="mono">' + esc(s.summary) + '</td>' +
                '<td>' + (isActive ? '<strong style="color:#15803d;">DATA ACTUEL</strong>' : '<span style="color:#64748b;">Archived</span>') + '</td>' +
                '<td><button class="btn-primary" style="padding:3px 7px;font-size:10px;" onclick="activateOfflineSnap(\\'' + esc(s.id) + '\\')">Set Data Actuel</button> <button class="btn-light" style="padding:3px 7px;font-size:10px;" onclick="SNAP_RENAME_ID=\\'' + esc(s.id) + '\\';SNAP_RENAME_VAL=\\'' + esc(s.name).replace(/'/g,"\\\\'") + '\\';renderActiveView(document.getElementById(\\'viewContent\\'))">Rename</button> <button class="btn-danger" style="padding:3px 7px;font-size:10px;" onclick="deleteOfflineSnap(\\'' + esc(s.id) + '\\')">Del</button></td>' +
              '</tr>';
            }).join('') +
          '</tbody></table></div>' +
        '</div></div>' +
        '<div class="panel"><div class="panel-head"><div><h3>STANDARDIZED PDF REPOSITORY (' + allPdfs.length + ')</h3><p>Filenames formatted as Supplier-Company-TicketID-Amount-TypeQuery.pdf</p></div>' +
        '<div style="display:flex;gap:8px;align-items:center;flex-wrap:wrap;">' +
          (isAdm ? '<button type="button" class="btn-primary" onclick="downloadAllPdfsZip()">Download All Existing PDFs (ZIP)</button>' : '') +
          (isAdm ? '<button type="button" class="btn-primary" style="background:#047857;" onclick="downloadAllDataAndFilesZip()">Export All Files &amp; Tables (ZIP)</button>' : '') +
          (isAdm ? '<button type="button" class="btn-primary" style="background:#4338ca;" onclick="document.getElementById(\\'importZipIn\\').click()">Import Data (ZIP / JSON)</button><input id="importZipIn" type="file" accept=".zip,.json" class="hidden" onchange="importAllDataAndFilesZip(this)" />' : '') +
          '<input id="vaultPdfQ" placeholder="Filter repository..." value="' + esc(VAULT_PDF_Q) + '" style="width:230px;" />' +
        '</div></div>' +
        '<div class="table-scroll" style="max-height:300px;"><table><thead><tr><th style="width:9%;">Kind</th><th style="width:14%;">Ref / ID</th><th style="width:7%;">Co.</th><th style="width:22%;">Supplier</th><th class="num" style="width:10%;">Amount</th><th style="width:28%;">Standardized Filename</th><th style="width:10%;">Preview</th></tr></thead><tbody>' +
          allPdfs.slice(0, 120).map(p => '<tr><td><strong>' + esc(p.kind) + '</strong></td><td class="mono">' + esc(p.id) + '</td><td class="mono">' + esc(p.co) + '</td><td>' + esc(p.supp) + '</td><td class="num">' + esc(p.amt) + '</td><td class="mono">' + esc(p.name) + '</td><td><button class="link-btn" onclick="openPdfModal(\\'' + esc(p.id) + '\\',\\'' + esc(p.link) + '\\',\\'' + esc(p.pdfId) + '\\',\\'' + esc(p.rawId) + '\\')">Open PDF</button></td></tr>').join('') +
        '</tbody></table></div></div>';

      const pq = document.getElementById('vaultPdfQ');
      if (pq) pq.oninput = (e) => { VAULT_PDF_Q = e.target.value; renderDocumentsVault(el); };
    }
    window.createOfflineSnapshot = async () => {
      const n = (document.getElementById('snapNameIn')?.value || '').trim() || ('Dataset Snapshot ' + new Date().toISOString().slice(0, 16));
      const dt = document.getElementById('snapDateIn')?.value || new Date().toISOString().slice(0, 10);
      const snap = {
        id: 'snap-' + Date.now(),
        name: n,
        dateTag: dt,
        savedAt: new Date().toISOString().replace('T',' ').slice(0,19),
        summary: (WB.drafts||[]).length + ' Drafts · ' + (WB.queries||[]).length + ' Queries · ' + (WB.requests||[]).length + ' Requests',
        data: JSON.parse(JSON.stringify({ drafts:WB.drafts, queries:WB.queries, requests:WB.requests, unposted:WB.unposted, identificationIE:WB.identificationIE, identificationUK:WB.identificationUK, identificationEFS:WB.identificationEFS, querySeqCounter:WB.querySeqCounter, requestSeqCounter:WB.requestSeqCounter }))
      };
      WB.savedSnapshots = [snap].concat(WB.savedSnapshots || []);
      WB.activeSnapshotId = snap.id;
      SNAP_NAME_IN = '';
      await sbInsertSnapshot(snap);
      SYNC_NOTICE = 'Dataset snapshot saved & set active: ' + n + ' (' + dt + ')';
      render();
    };
    window.activateOfflineSnap = async (id) => {
      const s = (WB.savedSnapshots || []).find(x => x.id === id);
      if (!s || !s.data) return;
      const d = JSON.parse(JSON.stringify(s.data));
      WB.drafts = d.drafts || []; WB.queries = d.queries || []; WB.requests = d.requests || [];
      WB.unposted = d.unposted || []; WB.identificationIE = d.identificationIE || []; WB.identificationUK = d.identificationUK || []; WB.identificationEFS = d.identificationEFS || [];
      WB.querySeqCounter = d.querySeqCounter || WB.querySeqCounter; WB.requestSeqCounter = d.requestSeqCounter || WB.requestSeqCounter;
      WB.activeSnapshotId = s.id;
      await sbSyncOperationalDataset(false);
      SYNC_NOTICE = 'Activated Data Actuel snapshot: ' + s.name;
      render();
    };
    window.commitRenameSnap = async (id) => {
      const nv = (document.getElementById('snapRenVal')?.value || '').trim();
      const s = (WB.savedSnapshots || []).find(x => x.id === id);
      if (s && nv) { s.name = nv; await sbRenameSnapshot(id, nv); }
      SNAP_RENAME_ID = '';
      renderActiveView(document.getElementById('viewContent'));
    };
    window.deleteOfflineSnap = async (id) => {
      WB.savedSnapshots = (WB.savedSnapshots || []).filter(x => x.id !== id);
      await sbDeleteSnapshot(id);
      renderActiveView(document.getElementById('viewContent'));
    };

    function renderFinanceHub(el) {
      const tabs = ['1. AP Payables','2. AR Receivables','3. GL Journal','4. Treasury & Cash','5. Fixed Assets','6. Budgeting','7. VAT & Tax','8. Cost Centers','9. Bank Reconciliation','10. Consolidation'];
      const qTot = (WB.queries||[]).reduce((s,q)=>s+Number(q.amount||0),0);
      const dTot = (WB.drafts||[]).reduce((s,d)=>s+Number(d.amount||0),0);
      const varTot = (WB.queries||[]).reduce((s,q)=>s+Number(q.differenceAmount||0),0);
      const coRows = (WB.companies||[]).map(c => {
        const cq = (WB.queries||[]).filter(q=>q.company===c.company);
        const cd = (WB.drafts||[]).filter(d=>d.company===c.company);
        return [c.company, c.codeAzyra, cd.length, cq.length, cq.reduce((s,q)=>s+Number(q.amount||0),0).toFixed(2), cq.reduce((s,q)=>s+Number(q.differenceAmount||0),0).toFixed(2)];
      });
      el.innerHTML =
        '<div class="ap-kpis"><div class="ap-kpi"><div class="lbl">Total Billed AP</div><div class="val">' + qTot.toFixed(2) + '</div></div><div class="ap-kpi"><div class="lbl">Draft Accrual Exposure</div><div class="val">' + dTot.toFixed(2) + '</div></div><div class="ap-kpi"><div class="lbl">Disputed Variance</div><div class="val" style="color:#b91c1c;">' + varTot.toFixed(2) + '</div></div><div class="ap-kpi"><div class="lbl">Active Legal Entities</div><div class="val">' + (WB.companies||[]).length + '</div></div></div>' +
        '<div class="panel"><div class="panel-head"><div><h3>ENTERPRISE FINANCE &amp; ACCOUNTING HUB (10 LEDGER MODULES)</h3><p>Consolidated sub-ledger visibility across BBL, BBL/1, and EFS</p></div><div>' + exportBtns('FinanceHub', 'Finance Sub-Ledger Consolidation', ['Company','Azyra Code','Drafts','Queries','Total Billed','Variance'], coRows) + '</div></div>' +
        '<div style="padding:8px 12px;background:#f8fafc;border-bottom:1px solid #cbd5e1;display:flex;gap:5px;flex-wrap:wrap;">' +
          tabs.map((t, i) => '<button class="' + (FIN_SUBTAB===i?'btn-primary':'btn-light') + '" onclick="FIN_SUBTAB=' + i + ';renderActiveView(document.getElementById(\\'viewContent\\'))">' + esc(t) + '</button>').join('') +
        '</div>' +
        '<div class="table-scroll"><table><thead><tr><th>Legal Entity</th><th>Azyra Code</th><th>Draft Count</th><th>Query Count</th><th class="num">Total Billed</th><th class="num">Open Variance</th></tr></thead><tbody>' +
          coRows.map(r => '<tr><td class="mono"><strong>' + esc(r[0]) + '</strong></td><td class="mono">' + esc(r[1]) + '</td><td class="num">' + r[2] + '</td><td class="num">' + r[3] + '</td><td class="num">' + r[4] + '</td><td class="num" style="color:#b91c1c;font-weight:700;">' + r[5] + '</td></tr>').join('') +
        '</tbody></table></div></div>';
    }

    function renderEdiMonitoring(el) {
      const list = WB.ediTransactions || [];
      if (!EDI_SELECTED_ID && list.length) EDI_SELECTED_ID = list[0].id;
      const sel = list.find(x => x.id === EDI_SELECTED_ID) || list[0];
      el.innerHTML =
        '<div class="panel"><div class="panel-head"><div><h3>EDI MONITORING GATEWAY (X12 810 / 850 / 856 / 820 / 997)</h3><p>Envelope transmission monitor &amp; retry manager</p></div></div>' +
        '<div class="table-scroll"><table><thead><tr><th>Type</th><th>Reference</th><th>Sender</th><th>Receiver</th><th>Status</th><th>997 Ack</th><th class="num">Amount</th><th>Retries</th><th>Action</th></tr></thead><tbody>' +
          list.map(e => '<tr style="' + (sel&&sel.id===e.id?'background:#eff6ff;':'') + '" onclick="EDI_SELECTED_ID=\\'' + esc(e.id) + '\\';renderActiveView(document.getElementById(\\'viewContent\\'))"><td class="mono"><strong>EDI ' + esc(e.messageType) + '</strong></td><td class="mono">' + esc(e.reference) + '</td><td>' + esc(e.sender) + '</td><td>' + esc(e.receiver) + '</td><td style="color:' + (e.status==='Failed'?'#b91c1c':'#15803d') + ';font-weight:700;">' + esc(e.status) + '</td><td>' + esc(e.ackStatus) + '</td><td class="num">' + Number(e.amount||0).toFixed(2) + '</td><td class="num">' + e.retryCount + '</td><td><button class="btn-light" onclick="event.stopPropagation();retryEdiTx(\\'' + esc(e.id) + '\\')">Retry</button></td></tr>').join('') +
        '</tbody></table></div>' +
        (sel ? '<div style="padding:12px 14px;background:#0f172a;color:#e2e8f0;font-size:11px;" class="mono">ISA*00*          *00*          *ZZ*' + esc(sel.sender.slice(0,12)) + '*ZZ*' + esc(sel.receiver.slice(0,12)) + '*' + esc(sel.transmittedAt) + '~ ST*' + esc(sel.messageType) + '*' + esc(sel.reference) + '~ ' + (sel.errorCode ? 'ERR=' + esc(sel.errorCode) : 'ACK=' + esc(sel.ackStatus)) + '</div>' : '') +
        '</div>';
    }
    window.retryEdiTx = async (id) => {
      const tx = (WB.ediTransactions || []).find(x => x.id === id);
      if (tx) { tx.retryCount++; tx.status = 'Processed'; tx.ackStatus = '997 Accepted'; tx.errorCode = ''; await sbUpdateEdiTx(tx); renderActiveView(document.getElementById('viewContent')); }
    };

    function renderErpIntegration(el) {
      const s = WB.detailSQL.lastExtractSummary;
      el.innerHTML =
        '<div class="panel"><div class="panel-head"><div><h3>ERP INTEGRATION HUB &amp; SQL SYNC ENGINE</h3><p>Server: ' + esc(WB.detailSQL.serverName) + ' · DB: ' + esc(WB.detailSQL.dbName) + '</p></div><button class="btn-primary" onclick="runSqlRefresh()">Execute ExtractUnpostedALL3 Sync</button></div>' +
        '<div style="padding:14px;" class="grid-3">' +
          '<div class="ap-kpi"><div class="lbl">Unposted Staging</div><div class="val">' + (WB.unposted||[]).length + '</div></div>' +
          '<div class="ap-kpi"><div class="lbl">Entity Dispatch Queues</div><div class="val">' + (WB.identificationIE.length + WB.identificationUK.length + WB.identificationEFS.length) + '</div></div>' +
          '<div class="ap-kpi"><div class="lbl">Last Sync Stamp</div><div class="val" style="font-size:12px;">' + esc(WB.detailSQL.lastExtractAt || 'Ready') + '</div></div>' +
        '</div>' +
        (s ? '<div style="padding:0 14px 14px;font-size:11px;" class="mono">Last Dispatch Summary: IE +' + s.addedIE + ' · UK +' + s.addedUK + ' · EFS +' + s.addedEFS + ' · Skipped Existing ' + s.skippedExisting + '</div>' : '') +
        '</div>';
    }

    function renderWorkflowDiagrams(el) {
      const flows = [
        ['1. Invoice Draft Pre-Posting Pipeline', ['Receive Freight PDF', 'Standardize Filename', 'Duplicate RefAZ Check', 'Register in tblDraft', 'Post / Convert to Query']],
        ['2. Dispute Query & Credit Recovery Loop', ['Intake Invoice Discrepancy', 'Dynamic Scenario Matrix Check', 'Assign Owner & Team', 'Supplier Push 1 / 2 / 3', 'Credit Note Settlement']],
        ['3. EDI 810 Automated Audit', ['AS2 Envelope Receipt', '997 Functional Ack', 'Rate & VAT Cross-Check', 'Exception Escalation', 'GL ERP Posting']],
        ['4. Multi-Entity Dispatch (ExtractUnpostedALL3)', ['SQL Staging Query', 'Company Code Routing', 'BBL -> IE / BBL/1 -> UK / EFS -> EFS', 'Deduplicate OurRef', 'Dispatch Workbook Update']],
        ['5. Request Approval Matrix', ['Create Multi-Line Request', 'Matrix Validation Check', 'Manager Review', 'Director Sign-Off', 'ERP Release']],
        ['6. Month-End Accrual Snapshot Flow', ['Freeze Active Dataset', 'Compute Open Exposure', 'Save Dated Snapshot', 'Export 500 Reports', 'Set Data Actuel Baseline']],
        ['7. Editorial Audit Dossier Generation', ['Consolidate Multi-Line PDF', 'Compute Lifecycle Stage Times', 'Render Newspaper Masthead', 'Merge Commercial Invoices', 'Archive Exported PDF']]
      ];
      const f = flows[WF_ACTIVE_IDX] || flows[0];
      el.innerHTML =
        '<div class="panel"><div class="panel-head"><div><h3>INTERACTIVE WORKFLOW ARCHITECTURE (7 END-TO-END FLOWS)</h3><p>Click any process stage diagram below</p></div></div>' +
        '<div style="padding:12px 14px;display:flex;gap:6px;flex-wrap:wrap;border-bottom:1px solid #cbd5e1;background:#f8fafc;">' +
          flows.map((fl, i) => '<button class="' + (WF_ACTIVE_IDX===i?'btn-primary':'btn-light') + '" onclick="WF_ACTIVE_IDX=' + i + ';renderActiveView(document.getElementById(\\'viewContent\\'))">' + esc(fl[0]) + '</button>').join('') +
        '</div>' +
        '<div style="padding:20px;display:flex;flex-wrap:wrap;align-items:center;gap:10px;background:#fff;">' +
          f[1].map((st, idx) => '<div style="border:2px solid #1e40af;border-radius:8px;padding:12px 14px;background:#eff6ff;min-width:150px;"><div class="mono" style="font-size:10px;color:#1e40af;font-weight:700;">STAGE ' + (idx+1) + '</div><strong style="font-size:12px;">' + esc(st) + '</strong></div>' + (idx < f[1].length - 1 ? '<span style="font-size:18px;font-weight:800;color:#64748b;">&rarr;</span>' : '')).join('') +
        '</div></div>';
    }

    function renderApprovalsCenter(el) {
      const openQ = (WB.queries||[]).filter(q => !isClosedStatusJs(q.statut));
      const openR = (WB.requests||[]).filter(r => !isClosedStatusJs(r.statut));
      const rows = [
        ...openQ.map(q => ({ kind:'Query', id:q.id, code:q.idQuery, co:q.company, supp:q.supplier, amt:Number(q.amount||0), diff:Number(q.differenceAmount||0), st:q.statut, age:getAgeDays(q.dateHourQuery) })),
        ...openR.map(r => ({ kind:'Request', id:r.id, code:r.idRequest, co:r.company, supp:r.supplier, amt:Number(r.amount||0), diff:Number(r.differenceAmount||0), st:r.statut, age:getAgeDays(r.dateHourRequest) }))
      ];
      el.innerHTML =
        '<div class="panel"><div class="panel-head"><div><h3>APPROVALS &amp; ESCALATION CENTER (' + rows.length + ')</h3><p>Direct status approval and escalation across Queries &amp; Requests</p></div></div>' +
        '<div class="table-scroll"><table><thead><tr><th>Kind</th><th>Ticket ID</th><th>Co.</th><th>Supplier</th><th class="num">Amount</th><th class="num">Variance</th><th>Age</th><th>Status</th><th>Decision Action</th></tr></thead><tbody>' +
          rows.map(x => '<tr><td><strong>' + x.kind + '</strong></td><td class="mono">' + esc(x.code) + '</td><td class="mono">' + esc(x.co) + '</td><td>' + esc(x.supp) + '</td><td class="num">' + x.amt.toFixed(2) + '</td><td class="num" style="color:#b91c1c;">' + x.diff.toFixed(2) + '</td><td class="mono">' + x.age + 'd</td><td><strong>' + esc(x.st) + '</strong></td><td><button class="btn-primary" style="padding:3px 7px;font-size:10px;" onclick="' + (x.kind==='Query'?'updateQueryStatus':'updateRequestStatus') + '(\\'' + esc(x.id) + '\\',\\'Closed\\')">Approve/Close</button></td></tr>').join('') +
        '</tbody></table></div></div>';
    }

    function renderPrioritiesAlerts(el) {
      const sla = getSla();
      const qCrit = (WB.queries||[]).filter(q => getQuerySla(q.dateHourQuery, q.statut).level === 'critical');
      const dCrit = (WB.drafts||[]).filter(d => getDraftSla(d.createdAt).level === 'critical');
      const qWarn = (WB.queries||[]).filter(q => getQuerySla(q.dateHourQuery, q.statut).level === 'warning');
      el.innerHTML =
        '<div class="panel"><div class="panel-head"><div><h3>PRIORITIES &amp; SLA ALERTS CENTER</h3><p>Configured SLA thresholds: Query Warn ' + sla.queryWarningDays + 'd / Crit ' + sla.queryCriticalDays + 'd · Draft Warn ' + sla.draftWarningDays + 'd / Crit ' + sla.draftCriticalDays + 'd</p></div></div>' +
        '<div style="padding:14px;" class="grid-3">' +
          '<div class="ap-kpi" style="border-left:4px solid #b91c1c;"><div class="lbl">Critical Overdue Queries (&ge;' + sla.queryCriticalDays + 'd)</div><div class="val" style="color:#b91c1c;">' + qCrit.length + '</div><button class="btn-light" style="margin-top:6px;" onclick="navTo(\\'query_followup\\')">Open Query Workbench &rarr;</button></div>' +
          '<div class="ap-kpi" style="border-left:4px solid #b45309;"><div class="lbl">Draft Pre-Posting Overdue (&ge;' + sla.draftCriticalDays + 'd)</div><div class="val" style="color:#b45309;">' + dCrit.length + '</div><button class="btn-light" style="margin-top:6px;" onclick="navTo(\\'draft\\')">Review Draft Register &rarr;</button></div>' +
          '<div class="ap-kpi" style="border-left:4px solid #2563eb;"><div class="lbl">Backlog Watchlist Queries (&ge;' + sla.queryWarningDays + 'd)</div><div class="val">' + qWarn.length + '</div><button class="btn-light" style="margin-top:6px;" onclick="navTo(\\'reports_500\\')">Inspect SLA Reports &rarr;</button></div>' +
        '</div></div>';
    }

    function renderDecisionCenter(el) {
      const list = WB.decisions || [];
      el.innerHTML =
        '<div class="panel"><div class="panel-head"><div><h3>EXECUTIVE DECISION ENGINE (' + list.length + ')</h3><p>Structured impact analysis &amp; binding authorization log</p></div></div>' +
        '<div style="padding:14px;display:flex;flex-direction:column;gap:12px;">' +
          list.map(d => '<div style="border:1px solid #cbd5e1;border-radius:8px;padding:12px;background:#fff;"><div style="display:flex;justify-content:space-between;align-items:center;gap:8px;"><div><span class="mono" style="font-size:10px;color:#b91c1c;font-weight:700;">' + esc(d.ref) + ' · ' + esc(d.riskLevel) + ' RISK</span><h4 style="margin:2px 0;">' + esc(d.title) + '</h4></div><strong style="color:' + (d.status==='Approved'?'#15803d':'#1e40af') + ';">' + esc(d.status) + '</strong></div><p style="margin:6px 0;font-size:11px;color:#334155;"><strong>Problem:</strong> ' + esc(d.problem) + '<br/><strong>Recommended Action:</strong> ' + esc(d.recommendedAction) + '</p><div style="display:flex;gap:6px;"><button class="btn-primary" onclick="actDecision(\\'' + esc(d.id) + '\\',\\'Approved\\')">Approve Recommended</button><button class="btn-light" onclick="actDecision(\\'' + esc(d.id) + '\\',\\'Deferred\\')">Defer</button></div></div>').join('') +
        '</div></div>';
    }
    window.actDecision = async (id, st) => {
      const dec = (WB.decisions || []).find(x => x.id === id);
      if (dec) { dec.status = st; dec.updatedAt = new Date().toISOString().replace('T',' ').slice(0,19); dec.updatedBy = CURRENT_USER ? CURRENT_USER.displayName : 'Admin'; await sbUpdateDecision(dec); renderActiveView(document.getElementById('viewContent')); }
    };

    function renderAuditTrail(el) {
      const events = [];
      (WB.queries||[]).forEach(q => (q.statusHistory||[]).forEach(h => events.push([h.changedAt, 'Query', q.idQuery, q.company, h.fromStatus + ' -> ' + h.toStatus, h.changedBy, h.note || ''])));
      (WB.requests||[]).forEach(r => (r.statusHistory||[]).forEach(h => events.push([h.changedAt, 'Request', r.idRequest, r.company, h.fromStatus + ' -> ' + h.toStatus, h.changedBy, h.note || ''])));
      (WB.drafts||[]).forEach(d => (d.statusHistory||[]).forEach(h => events.push([h.changedAt, 'Draft', d.refAZ, d.company, h.fromStatus + ' -> ' + h.toStatus, h.changedBy, h.note || ''])));
      events.sort((a,b) => String(b[0]).localeCompare(String(a[0])));
      el.innerHTML =
        '<div class="panel"><div class="panel-head"><div><h3>UNIFIED CHRONOLOGICAL AUDIT TRAIL (' + events.length + ')</h3><p>Immutable transition log across Queries, Requests &amp; Drafts</p></div><div>' + exportBtns('AuditTrail', 'Unified Audit Trail', ['Timestamp','Module','Reference','Co.','Transition','Operator','Note'], events) + '</div></div>' +
        '<div class="table-scroll"><table><thead><tr><th style="width:15%;">Timestamp</th><th style="width:8%;">Module</th><th style="width:14%;">Reference</th><th style="width:6%;">Co.</th><th style="width:21%;">Status Transition</th><th style="width:14%;">Operator</th><th style="width:22%;">Note</th></tr></thead><tbody>' +
          events.slice(0, 200).map(ev => '<tr><td class="mono">' + esc(String(ev[0]).replace('T',' ').slice(0,19)) + '</td><td><strong>' + esc(ev[1]) + '</strong></td><td class="mono">' + esc(ev[2]) + '</td><td class="mono">' + esc(ev[3]) + '</td><td>' + esc(ev[4]) + '</td><td>' + esc(ev[5]) + '</td><td>' + esc(ev[6]) + '</td></tr>').join('') +
        '</tbody></table></div></div>';
    }
  `;
}
