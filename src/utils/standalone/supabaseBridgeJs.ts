/**
 * Browser-side Supabase JS v2 Bridge embedded in FinLedger standalone HTML.
 * Connects authentication, RBAC profile loading, all 24 PostgreSQL tables,
 * and private Supabase Storage (`finledger-pdfs` & `finledger-brand-assets`)
 * directly to the user's Supabase project without exposing credentials or bypassing RLS.
 */
export function buildStandaloneSupabaseBridgeJs(
  supabaseUrl: string,
  defaultAnonKey: string
): string {
  const urlLit = JSON.stringify(supabaseUrl).replace(/</g, '\\u003c');
  const anonLit = JSON.stringify(defaultAnonKey).replace(/</g, '\\u003c');

  return `
    const SUPABASE_URL = (typeof window !== 'undefined' && String(window.FINLEDGER_SUPABASE_URL || '').trim()) || ${urlLit};
    const SUPABASE_ANON_KEY = (
      (typeof window !== 'undefined' && String(window.FINLEDGER_SUPABASE_ANON_KEY || window.SUPABASE_ANON_KEY || '').trim()) ||
      String(INITIAL_SUPABASE_ANON_KEY || '').trim() ||
      ${anonLit}
    );
    let PDF_META_MAP = {};
    let UI_PREF_TIMER = null;
    let SUPABASE_LOADING = false;

    function isSupabaseConfigured() {
      const k = String(SUPABASE_ANON_KEY || '').trim();
      return Boolean(
        window.supabase &&
        SUPABASE_URL &&
        k &&
        !k.includes('YOUR_SUPABASE_') &&
        !k.includes('PASTE_YOUR_SUPABASE_')
      );
    }

    function getSbClient() {
      if (!window._finledgerSb && isSupabaseConfigured()) {
        window._finledgerSb = window.supabase.createClient(SUPABASE_URL, SUPABASE_ANON_KEY, {
          auth: {
            persistSession: true,
            autoRefreshToken: true,
            detectSessionInUrl: false,
            storageKey: 'finledger_supabase_auth_v1'
          }
        });
      }
      return window._finledgerSb || null;
    }

    function sbHandleErr(err, ctx) {
      if (!err) return;
      const msg = (err && err.message) ? err.message : String(err);
      console.error('[FinLedger Supabase]', ctx, err);
      SYNC_NOTICE = 'Supabase (' + ctx + '): ' + msg;
    }

    function sbExtractMissingColumn(err) {
      const msg = String((err && err.message) || err || '');
      // PostgREST schema cache format: Could not find the 'concern' column of 'queries' in the schema cache
      let m = msg.match(/Could not find the ['"]([^'"]+)['"] column of ['"][^'"]+['"] in the schema cache/i);
      if (m && m[1]) return m[1];
      // PostgreSQL format: column "ref_az" of relation "queries" does not exist
      m = msg.match(/column ['"]?([a-zA-Z0-9_]+)['"]?(?: of relation ['"]?[a-zA-Z0-9_]+['"]?)? does not exist/i);
      if (m && m[1]) return m[1];
      return '';
    }

    async function sbInsertWithSchemaFallback(sb, tableName, rows) {
      let current = rows.map(r => Object.assign({}, r));
      const stripped = [];
      for (let attempt = 0; attempt < 8; attempt++) {
        const res = await sb.from(tableName).insert(current);
        if (!res.error) {
          if (stripped.length) {
            SYNC_NOTICE = 'Saved to ' + tableName + ' (run 20261226_fix_schema_cache_and_200_scenarios.sql in Supabase to enable: ' + stripped.join(', ') + ').';
          }
          return { error: null };
        }
        const missing = sbExtractMissingColumn(res.error);
        if (!missing || stripped.includes(missing)) return res;
        stripped.push(missing);
        current = current.map(r => { const cp = Object.assign({}, r); delete cp[missing]; return cp; });
      }
      return { error: new Error('Schema mismatch on ' + tableName + ' after stripping: ' + stripped.join(', ')) };
    }

    async function sbUpdateWithSchemaFallback(sb, tableName, patch, id) {
      const current = Object.assign({}, patch);
      const stripped = [];
      for (let attempt = 0; attempt < 8; attempt++) {
        const res = await sb.from(tableName).update(current).eq('id', id);
        if (!res.error) {
          if (stripped.length) {
            SYNC_NOTICE = 'Updated ' + tableName + ' (run 20261226_fix_schema_cache_and_200_scenarios.sql in Supabase to enable: ' + stripped.join(', ') + ').';
          }
          return { error: null };
        }
        const missing = sbExtractMissingColumn(res.error);
        if (!missing || stripped.includes(missing)) return res;
        stripped.push(missing);
        delete current[missing];
      }
      return { error: new Error('Schema mismatch on ' + tableName + ' after stripping: ' + stripped.join(', ')) };
    }

    async function sbResolveStorageSignedUrl(bucket, path, ttlSeconds) {
      const sb = getSbClient();
      if (!sb || !bucket || !path) return '';
      const { data, error } = await sb.storage.from(bucket).createSignedUrl(path, ttlSeconds || 300);
      if (error || !data || !data.signedUrl) return '';
      return data.signedUrl;
    }

    async function sbResolveBrandAssetUrl(rawVal) {
      const s = String(rawVal || '').trim();
      if (!s) return '';
      if (s.startsWith('storage://finledger-brand-assets/')) {
        const path = s.slice('storage://finledger-brand-assets/'.length);
        const signed = await sbResolveStorageSignedUrl('finledger-brand-assets', path, 3600);
        return signed || '';
      }
      return s;
    }

    async function sbLoadAllFromDatabase() {
      const sb = getSbClient();
      if (!sb || !CURRENT_USER) return;
      SUPABASE_LOADING = true;
      try {
        const [
          appSetRes, sqlCfgRes,
          compRes, teamRes, suppRes, respRes, chgRes, qTypeRes, statRes,
          pdfRes, draftRes, queryRes, reqRes, histRes,
          unpRes, ieRes, ukRes, efsRes,
          ediRes, decRes, matRes, schRes, snapRes, profRes, basketRes
        ] = await Promise.all([
          sb.from('app_settings').select('*').eq('id', 1).maybeSingle(),
          sb.from('detail_sql_config').select('*').eq('id', 1).maybeSingle(),
          sb.from('companies').select('*').order('company', { ascending: true }),
          sb.from('teams').select('*').order('code_azyra', { ascending: true }),
          sb.from('suppliers').select('*').order('supplier_name', { ascending: true }),
          sb.from('responsible').select('*').order('responsible', { ascending: true }),
          sb.from('charge_types').select('*').order('type_charge', { ascending: true }),
          sb.from('query_types').select('*').order('type_query', { ascending: true }),
          sb.from('statuses').select('*').order('type_statut', { ascending: true }),
          sb.from('pdf_documents').select('*'),
          sb.from('drafts').select('*').order('created_at', { ascending: false }),
          sb.from('queries').select('*').order('created_at', { ascending: false }),
          sb.from('requests').select('*').order('created_at', { ascending: false }),
          sb.from('ticket_status_history').select('*').order('changed_at_ts', { ascending: true }),
          sb.from('unposted_transactions').select('*').order('created_at', { ascending: false }),
          sb.from('identification_ie').select('*').order('created_at', { ascending: false }),
          sb.from('identification_uk').select('*').order('created_at', { ascending: false }),
          sb.from('identification_efs').select('*').order('created_at', { ascending: false }),
          sb.from('edi_transactions').select('*').order('created_at', { ascending: false }),
          sb.from('decisions').select('*').order('created_at', { ascending: false }),
          sb.from('scenario_matrix_rules').select('*').order('type_query', { ascending: true }),
          sb.from('field_schemas').select('*').order('sheet', { ascending: true }),
          sb.from('dataset_snapshots').select('*').order('created_at', { ascending: false }),
          sb.from('user_profiles').select('id, username, display_name, email, role, permissions, view_permissions, active, created_at').order('created_at', { ascending: true }),
          sb.from('basket_files').select('*').order('created_at', { ascending: false }).then(r => r, () => ({ data: [], error: null }))
        ]);

        // Index PDF document registry
        PDF_META_MAP = {};
        (pdfRes.data || []).forEach(p => { PDF_META_MAP[p.id] = p; });

        // Index status history by parent record id
        const draftHist = {}, queryHist = {}, reqHist = {};
        (histRes.data || []).forEach(h => {
          const item = {
            id: h.id,
            fromStatus: h.from_status || '',
            toStatus: h.to_status || '',
            changedAt: h.changed_at || String(h.changed_at_ts || '').replace('T', ' ').slice(0, 19),
            changedBy: h.changed_by || 'System',
            note: h.note || ''
          };
          if (h.record_kind === 'draft' && h.draft_id) {
            if (!draftHist[h.draft_id]) draftHist[h.draft_id] = [];
            draftHist[h.draft_id].push(item);
          } else if (h.record_kind === 'query' && h.query_id) {
            if (!queryHist[h.query_id]) queryHist[h.query_id] = [];
            queryHist[h.query_id].push(item);
          } else if (h.record_kind === 'request' && h.request_id) {
            if (!reqHist[h.request_id]) reqHist[h.request_id] = [];
            reqHist[h.request_id].push(item);
          }
        });

        const appSet = appSetRes.data || {};
        const sqlCfg = sqlCfgRes.data || {};
        const baseBrand = Object.assign({}, INITIAL_WB.brandConfig || {});
        const rawGroupLogo = appSet.brand_group_logo_url || '';
        const rawCoLogo = appSet.brand_logo_url || '';
        const rawAirImg = appSet.brand_air_image_url || '';
        const rawMarImg = appSet.brand_maritime_image_url || '';
        const rawTerImg = appSet.brand_terre_image_url || '';

        const [resGroupLogo, resCoLogo, resAirImg, resMarImg, resTerImg] = await Promise.all([
          sbResolveBrandAssetUrl(rawGroupLogo),
          sbResolveBrandAssetUrl(rawCoLogo),
          sbResolveBrandAssetUrl(rawAirImg),
          sbResolveBrandAssetUrl(rawMarImg),
          sbResolveBrandAssetUrl(rawTerImg)
        ]);

        const unpAll = unpRes.data || [];
        const unpostedRows = [];
        const stagingRows = [];
        unpAll.forEach(r => {
          const mapped = {
            id: r.id,
            Ledger: r.ledger || '',
            TransactionDescription: r.transaction_description || '',
            TheirReference: r.their_reference || '',
            Queried: r.queried || '',
            Name: r.name || '',
            AccountNumberSource: r.account_number_source || '',
            CreatedDate: r.created_date || '',
            Date: r.txn_date || '',
            CompanyCode: r.company_code || '',
            OurReference: r.our_reference || ''
          };
          if (r.source_type === 'sql_staging') stagingRows.push(mapped);
          else unpostedRows.push(mapped);
        });

        const mapIdent = (rows) => (rows || []).map(r => ({
          id: r.id,
          OurReference: r.our_reference || '',
          TheirReference: r.their_reference || '',
          Date: r.record_date || '',
          CreatedDate: r.created_date || '',
          CompanyCode: r.company_code || '',
          Name: r.name || '',
          QueryN: r.query_n || '',
          Responsable: r.responsable || '',
          JobNumber: r.job_number || '',
          TypeQuery: r.type_query || '',
          Statut: r.statut || '',
          push1: r.push1 || '',
          push2: r.push2 || '',
          push3: r.push3 || ''
        }));

        WB = {
          companies: (compRes.data || []).map(c => ({ id: c.id, company: c.company, codeAzyra: c.code_azyra || '' })),
          teams: (teamRes.data || []).map(t => ({ id: t.id, company: t.company || '', codeAzyra: t.code_azyra || '' })),
          suppliers: (suppRes.data || []).map(s => ({ id: s.id, company: s.company || '', supplierName: s.supplier_name || '', email: s.email || '', codeAzyra: s.code_azyra || '' })),
          responsible: (respRes.data || []).map(r => ({ id: r.id, team: r.team || '', responsible: r.responsible || '', email: r.email || '' })),
          chargeTypes: (chgRes.data || []).map(c => ({ id: c.id, typeCharge: c.type_charge || '', typeDisperancy: c.type_disperancy || '' })),
          queryTypes: (qTypeRes.data || []).map(q => ({ id: q.id, concern: q.concern || '', typeQuery: q.type_query || '' })),
          statuses: (statRes.data || []).map(s => ({
            id: s.id,
            typeStatut: s.type_statut || '',
            requireComment: s.require_comment !== undefined ? Boolean(s.require_comment) : true,
            minCommentChars: Number(s.min_comment_chars || 25),
            requireRefAz: Boolean(s.require_ref_az) || String(s.type_statut || '').trim().toLowerCase() === 'drafted',
            exigibleFields: Array.isArray(s.exigible_fields) ? s.exigible_fields : []
          })),
          drafts: (draftRes.data || []).map(d => ({
            id: d.id,
            company: d.company || '',
            supplier: d.supplier || '',
            invoiceCreditNo: d.invoice_credit_no || '',
            refAZ: d.ref_az || '',
            directLink: d.direct_link || '',
            pdfId: d.pdf_id || undefined,
            pdfFileName: d.pdf_file_name || '',
            amount: d.amount !== null && d.amount !== undefined ? Number(d.amount) : undefined,
            jobNumber: d.job_number || '',
            statut: d.statut || 'New',
            comment: d.comment || '',
            createdAt: d.created_at_label || d.created_at || '',
            createdBy: d.created_by || '',
            statusHistory: draftHist[d.id] || []
          })),
          queries: (queryRes.data || []).map(q => ({
            id: q.id,
            idQuery: q.id_query || '',
            dateHourQuery: q.date_hour_query || String(q.created_at || '').replace('T', ' ').slice(0, 19),
            company: q.company || '',
            supplier: q.supplier || '',
            team: q.team || '',
            responsable: q.responsable || '',
            concern: q.concern || '',
            numberInvoicesQuery: Number(q.number_invoices_query || 1),
            browseLinkPdf: q.browse_link_pdf || '',
            pdfId: q.pdf_id || undefined,
            pdfFileName: q.pdf_file_name || '',
            nInvoice: q.n_invoice || '',
            dateInvoice: q.date_invoice || '',
            amount: Number(q.amount || 0),
            typeQuery: q.type_query || '',
            jobNumber: q.job_number || '',
            typeCharge: q.type_charge || '',
            differenceAmount: Number(q.difference_amount || 0),
            comment: q.comment || '',
            statut: q.statut || 'Open',
            refAZ: q.ref_az || '',
            caseIndex: Number(q.case_index) || 1,
            lineIndex: Number(q.line_index) || 1,
            followUpTarget: q.follow_up_target || '',
            createdBy: q.created_by || '',
            statusHistory: queryHist[q.id] || []
          })),
          requests: (reqRes.data || []).map(r => ({
            id: r.id,
            idRequest: r.id_request || '',
            dateHourRequest: r.date_hour_request || String(r.created_at || '').replace('T', ' ').slice(0, 19),
            company: r.company || '',
            supplier: r.supplier || '',
            team: r.team || '',
            responsable: r.responsable || '',
            concern: r.concern || '',
            numberDocuments: Number(r.number_documents || 1),
            browseLinkPdf: r.browse_link_pdf || '',
            pdfId: r.pdf_id || undefined,
            pdfFileName: r.pdf_file_name || '',
            nInvoice: r.n_invoice || '',
            dateInvoice: r.date_invoice || '',
            amount: Number(r.amount || 0),
            typeRequest: r.type_request || '',
            jobNumber: r.job_number || '',
            typeCharge: r.type_charge || '',
            differenceAmount: Number(r.difference_amount || 0),
            comment: r.comment || '',
            statut: r.statut || 'Open',
            refAZ: r.ref_az || '',
            caseIndex: Number(r.case_index) || 1,
            lineIndex: Number(r.line_index) || 1,
            followUpTarget: r.follow_up_target || '',
            createdBy: r.created_by || '',
            statusHistory: reqHist[r.id] || []
          })),
          unposted: unpostedRows,
          sqlStagingSource: stagingRows,
          identificationIE: mapIdent(ieRes.data),
          identificationUK: mapIdent(ukRes.data),
          identificationEFS: mapIdent(efsRes.data),
          ediTransactions: (ediRes.data || []).map(e => ({
            id: e.id,
            messageType: e.message_type,
            sender: e.sender || '',
            receiver: e.receiver || '',
            reference: e.reference || '',
            status: e.status || 'Processed',
            ackStatus: e.ack_status || '',
            errorCode: e.error_code || '',
            retryCount: Number(e.retry_count || 0),
            durationMs: Number(e.duration_ms || 0),
            transmittedAt: e.transmitted_at || '',
            amount: e.amount !== null && e.amount !== undefined ? Number(e.amount) : undefined
          })),
          decisions: (decRes.data || []).map(d => ({
            id: d.id,
            ref: d.ref || '',
            title: d.title || '',
            problem: d.problem || '',
            evidence: d.evidence || '',
            financialImpact: d.financial_impact || '',
            operationalImpact: d.operational_impact || '',
            riskLevel: d.risk_level || 'MEDIUM',
            options: Array.isArray(d.options) ? d.options : [],
            recommendedAction: d.recommended_action || '',
            owner: d.owner || '',
            status: d.status || 'Pending',
            deadline: d.deadline || '',
            updatedAt: d.updated_at_label || '',
            updatedBy: d.updated_by || '',
            decisionNote: d.decision_note || ''
          })),
          scenarioMatrix: (matRes.data || []).map(m => ({
            id: m.id,
            concern: m.concern || '',
            typeQuery: m.type_query,
            appliesTo: m.applies_to || 'Both',
            visibleTo: m.visible_to || 'All Users',
            cells: {
              browseLinkPdf: m.browse_link_pdf || 'optional',
              nInvoice: m.n_invoice || 'required',
              dateInvoice: m.date_invoice || 'required',
              amount: m.amount || 'required',
              jobNumber: m.job_number || 'optional',
              typeCharge: m.type_charge || 'optional',
              differenceAmount: m.difference_amount || 'optional',
              comment: m.comment || 'required'
            },
            fieldMetadata: (m.field_metadata && typeof m.field_metadata === 'object') ? m.field_metadata : {}
          })),
          fieldSchemas: (schRes.data || []).map(f => ({
            id: f.id,
            sheet: f.sheet,
            fieldName: f.field_name,
            dataType: f.data_type || 'Text',
            maxDigitsOrLimit: f.max_digits_or_limit || '',
            exigible: Boolean(f.exigible),
            visibleTo: f.visible_to || 'All'
          })),
          savedSnapshots: (snapRes.data || []).map(s => ({
            id: s.id,
            name: s.name,
            savedAt: s.saved_at_label || String(s.created_at || '').replace('T', ' ').slice(0, 19),
            dateTag: s.date_tag || '',
            summary: s.summary || '',
            data: s.data || {}
          })),
          activeSnapshotId: appSet.active_snapshot_id || '',
          slaSettings: {
            queryWarningDays: Number(appSet.query_warning_days || 5),
            queryCriticalDays: Number(appSet.query_critical_days || 10),
            draftWarningDays: Number(appSet.draft_warning_days || 3),
            draftCriticalDays: Number(appSet.draft_critical_days || 7)
          },
          behaviorSettings: {
            newItemPosition: appSet.new_item_position === 'end' ? 'end' : 'start',
            postAddTargetScreen: appSet.post_add_target_screen || 'stay'
          },
          brandConfig: {
            groupName: appSet.brand_group_name || baseBrand.groupName,
            groupLogoUrl: resGroupLogo || baseBrand.groupLogoUrl || '',
            companyName: appSet.brand_company_name || baseBrand.companyName,
            tagline: appSet.brand_tagline || baseBrand.tagline,
            logoUrl: resCoLogo || baseBrand.logoUrl || '',
            airImageUrl: resAirImg || baseBrand.airImageUrl || '',
            maritimeImageUrl: resMarImg || baseBrand.maritimeImageUrl || '',
            terreImageUrl: resTerImg || baseBrand.terreImageUrl || '',
            _rawBrandRefs: {
              groupLogoUrl: rawGroupLogo,
              logoUrl: rawCoLogo,
              airImageUrl: rawAirImg,
              maritimeImageUrl: rawMarImg,
              terreImageUrl: rawTerImg
            }
          },
          detailSQL: {
            username: sqlCfg.username || '',
            passwordSet: Boolean(sqlCfg.password_set),
            dbName: sqlCfg.db_name || '',
            serverName: sqlCfg.server_name || '',
            driver: sqlCfg.driver || 'ODBC Driver 17 for SQL Server',
            lastExtractAt: sqlCfg.last_extract_at || '',
            lastExtractSummary: sqlCfg.last_extract_summary || null
          },
          querySeqCounter: Math.max(0, Number(appSet.query_seq_counter || 1) - 1),
          requestSeqCounter: Math.max(0, Number(appSet.request_seq_counter || 1) - 1),
          basketFiles: (basketRes && Array.isArray(basketRes.data) && !basketRes.error)
            ? basketRes.data
                .filter(bf => bf.status !== 'assigned')
                .map(bf => ({
                  id: bf.id,
                  fileName: bf.file_name || bf.original_filename || 'file',
                  fileType: bf.file_kind || bf.file_type || 'other',
                  mimeType: bf.mime_type || 'application/octet-stream',
                  sizeBytes: Number(bf.byte_size || 0),
                  storagePath: bf.storage_path || '',
                  pdfId: bf.pdf_id || '',
                  uploadedBy: bf.uploaded_by || '',
                  uploadedAt: bf.created_at || bf.uploaded_at || '',
                  status: 'pending',
                  assignedKind: '',
                  assignedRef: ''
                }))
            : (Array.isArray(WB && WB.basketFiles) ? WB.basketFiles.filter(bf => bf.status !== 'assigned') : [])
        };

        USERS = (profRes.data || []).map(u => ({
          id: u.id,
          username: u.username,
          displayName: u.display_name,
          email: u.email,
          role: u.role,
          permissions: Array.isArray(u.permissions) ? u.permissions : [],
          viewPermissions: Array.isArray(u.view_permissions) ? u.view_permissions : [],
          active: Boolean(u.active),
          createdAt: u.created_at || ''
        }));
      } catch (e) {
        sbHandleErr(e, 'Load Database');
      } finally {
        SUPABASE_LOADING = false;
      }
    }

    async function sbFetchMyProfileAndLoad() {
      const sb = getSbClient();
      if (!sb) throw new Error('Supabase client is not configured. Set SUPABASE_ANON_KEY in this HTML file.');
      const { data: userData, error: userErr } = await sb.auth.getUser();
      if (userErr || !userData || !userData.user) {
        throw new Error('Authentication session is invalid or expired.');
      }
      const uid = userData.user.id;
      const { data: profile, error: profErr } = await sb
        .from('user_profiles')
        .select('id, username, display_name, email, role, permissions, view_permissions, ui_preferences, active, created_at')
        .eq('id', uid)
        .single();

      if (profErr || !profile) {
        await sb.auth.signOut();
        throw new Error('Your account is not listed in authorized FinLedger user_profiles.');
      }
      if (profile.active !== true) {
        await sb.auth.signOut();
        throw new Error('Your account has been disabled. Please contact an administrator.');
      }

      const validRole = ['admin', 'manager', 'operator', 'viewer'].includes(profile.role) ? profile.role : 'viewer';
      const rawPerms = Array.isArray(profile.permissions) && profile.permissions.length ? profile.permissions : ['dashboard'];
      const perms = validRole === 'admin'
        ? ALL_SCREENS.map(s => s.key)
        : rawPerms.filter(p => p !== 'reports_500');
      const vPerms = validRole === 'admin'
        ? ALL_VIEWS.map(v => v.key)
        : (Array.isArray(profile.view_permissions) ? profile.view_permissions : []);

      CURRENT_USER = {
        id: profile.id,
        username: profile.username,
        displayName: profile.display_name || profile.username,
        email: profile.email || '',
        role: validRole,
        permissions: perms,
        viewPermissions: vPerms,
        active: true,
        createdAt: profile.created_at || ''
      };

      const prefs = (profile.ui_preferences && typeof profile.ui_preferences === 'object') ? profile.ui_preferences : {};
      if (prefs.themeId) THEME_ID = prefs.themeId;
      if (prefs.sizeScale) SIZE_SCALE = prefs.sizeScale;
      if (prefs.layoutStyle) LAYOUT_STYLE = prefs.layoutStyle;
      if (prefs.viewMode) VIEW_MODE = prefs.viewMode;
      if (prefs.activeDimension && prefs.activeDimension !== 'supplier') ACTIVE_DIM = prefs.activeDimension;
      if (prefs.selectedViewItem !== undefined) SELECTED_VIEW_ITEM = prefs.selectedViewItem;
      if (prefs.activeScreen && canAccess(prefs.activeScreen)) ACTIVE_SCREEN = prefs.activeScreen;
      else ACTIVE_SCREEN = canAccess('dashboard') ? 'dashboard' : (perms[0] || 'dashboard');

      await sbLoadAllFromDatabase();
    }

    async function sbAuthenticateByUsername(username, password) {
      const sb = getSbClient();
      if (!sb) {
        throw new Error('Supabase public anon key is not configured in this HTML file (SUPABASE_ANON_KEY).');
      }
      const cleanUser = String(username || '').trim();
      const rawPass = String(password || '');
      if (!cleanUser || !rawPass) {
        throw new Error('Username and password are required.');
      }

      const fnHeaders = {
        'Content-Type': 'application/json',
        'apikey': SUPABASE_ANON_KEY
      };
      // Only send legacy anon JWT in Authorization; sb_publishable_ keys use apikey only
      if (String(SUPABASE_ANON_KEY).startsWith('eyJ')) {
        fnHeaders['Authorization'] = 'Bearer ' + SUPABASE_ANON_KEY;
      }

      const resp = await fetch(SUPABASE_URL + '/functions/v1/username-login', {
        method: 'POST',
        headers: fnHeaders,
        body: JSON.stringify({ username: cleanUser, password: rawPass })
      });
      const payload = await resp.json().catch(() => ({}));
      if (!resp.ok || !payload.session || !payload.session.access_token || !payload.session.refresh_token) {
        throw new Error(payload.error || 'Invalid username or password.');
      }

      const { error: sessErr } = await sb.auth.setSession({
        access_token: payload.session.access_token,
        refresh_token: payload.session.refresh_token
      });
      if (sessErr) {
        throw new Error(sessErr.message || 'Failed to establish Supabase session.');
      }

      await sbFetchMyProfileAndLoad();
    }

    async function sbBootstrapSession() {
      const sb = getSbClient();
      if (!sb) { render(); return; }
      try {
        const { data: { session } } = await sb.auth.getSession();
        if (session && session.user) {
          await sbFetchMyProfileAndLoad();
        }
      } catch (e) {
        CURRENT_USER = null;
      }
      render();
    }

    function sbScheduleUiPrefsSync() {
      if (!CURRENT_USER) return;
      const sb = getSbClient();
      if (!sb) return;
      if (UI_PREF_TIMER) clearTimeout(UI_PREF_TIMER);
      UI_PREF_TIMER = setTimeout(async () => {
        try {
          await sb.from('user_profiles').update({
            ui_preferences: {
              activeScreen: ACTIVE_SCREEN,
              viewMode: VIEW_MODE,
              activeDimension: ACTIVE_DIM,
              selectedViewItem: SELECTED_VIEW_ITEM,
              themeId: THEME_ID,
              sizeScale: SIZE_SCALE,
              layoutStyle: LAYOUT_STYLE
            }
          }).eq('id', CURRENT_USER.id);
        } catch (e) {}
      }, 450);
    }

    function formatShortTicketIdLocal() {
      const now = new Date();
      const yy = String(now.getUTCFullYear()).slice(-2);
      const mm = String(now.getUTCMonth() + 1).padStart(2, '0');
      const dd = String(now.getUTCDate()).padStart(2, '0');
      const dayPrefix = yy + mm + dd;
      let maxSeq = 0;
      const scanList = (list, getter) => {
        (list || []).forEach(r => {
          const val = String(getter(r) || '').trim();
          if (val.startsWith(dayPrefix) && /^\\d{10,}$/.test(val)) {
            const n = parseInt(val.slice(6), 10);
            if (Number.isFinite(n) && n > maxSeq) maxSeq = n;
          }
        });
      };
      scanList(WB.queries, r => r.idQuery);
      scanList(WB.requests, r => r.idRequest);
      scanList(WB.drafts, r => r.refAZ);
      return dayPrefix + String(maxSeq + 1).padStart(4, '0');
    }

    async function sbAllocateTicketId(kind) {
      const sb = getSbClient();
      if (!sb) return formatShortTicketIdLocal();
      try {
        const { data, error } = await sb.rpc('allocate_ticket_number', { p_kind: kind || 'query' });
        if (!error && data) {
          const s = String(data).trim();
          // Exact 10-digit YYMMDD0001 / AAMMJJ0001 format (no prefix letter, no dash, 4-digit daily sequence)
          if (/^\\d{10}$/.test(s)) return s;
          // Compress any legacy Q/R/D/QR/REQ format to exact 10-digit YYMMDD0001
          const m = s.match(/(\\d{2})(\\d{2})(\\d{2})[^\\d]*(\\d{1,6})$/);
          if (m) return m[1] + m[2] + m[3] + String(parseInt(m[4], 10)).padStart(4, '0');
          return formatShortTicketIdLocal();
        }
      } catch (e) {}
      return formatShortTicketIdLocal();
    }

    function detectBasketFileType(name, mime) {
      const n = String(name || '').toLowerCase();
      const m = String(mime || '').toLowerCase();
      if (n.endsWith('.pdf') || m.includes('pdf')) return 'pdf';
      if (n.endsWith('.xlsx') || n.endsWith('.xls') || n.endsWith('.csv') || m.includes('spreadsheet') || m.includes('excel') || m.includes('csv')) return 'excel';
      return 'other';
    }

    async function sbUploadBasketFile(file, meta) {
      if (!file) throw new Error('No file selected.');
      if (file.size > 20971520) throw new Error(file.name + ' exceeds 20 MB limit.');
      const allowedExt = ['.pdf', '.xlsx', '.xls', '.csv', '.doc', '.docx', '.png', '.jpg', '.jpeg', '.webp', '.txt'];
      const low = file.name.toLowerCase();
      if (!allowedExt.some(ext => low.endsWith(ext))) {
        throw new Error('Unsupported file type: ' + file.name);
      }
      const company = (meta && meta.company ? String(meta.company).trim() : '');
      const supplier = (meta && meta.supplier ? String(meta.supplier).trim() : '');
      const id = 'bsk-' + Date.now() + '-' + Math.random().toString(36).slice(2, 8);
      const safeName = file.name.replace(/[^a-zA-Z0-9._-]/g, '_');
      const fType = detectBasketFileType(file.name, file.type);
      const mime = file.type || (fType === 'pdf' ? 'application/pdf' : 'application/octet-stream');
      const nowIso = new Date().toISOString().replace('T', ' ').slice(0, 19);
      const objUrl = URL.createObjectURL(file);
      let pdfId = '';
      let storagePath = 'basket/' + id + '_' + safeName;
      PDF_MEM_CACHE[id] = objUrl;

      const sb = getSbClient();
      if (sb && CURRENT_USER) {
        try {
          if (fType === 'pdf') {
            const pMeta = await sbUploadPdfFile(file, 'Basket');
            pdfId = pMeta.pdfId;
            storagePath = pMeta.storagePath;
            PDF_MEM_CACHE[pdfId] = objUrl;
          } else {
            const { error: upErr } = await sb.storage
              .from('finledger-pdfs')
              .upload(storagePath, file, { contentType: mime, upsert: false });
            if (upErr) throw upErr;
          }
          const payload = {
            id,
            file_name: file.name,
            mime_type: mime,
            byte_size: file.size,
            file_kind: fType,
            storage_bucket: 'finledger-pdfs',
            storage_path: storagePath,
            pdf_id: pdfId || null,
            status: 'pending',
            uploaded_by: CURRENT_USER.username || CURRENT_USER.displayName || 'user',
            uploaded_by_user_id: CURRENT_USER.id
          };
          if (company) payload.company = company;
          if (supplier) payload.supplier = supplier;
          const { error: insErr } = await sbInsertWithSchemaFallback(sb, 'basket_files', [payload]);
          if (insErr) throw insErr;
        } catch (e) {
          console.warn('[FinLedger Basket] Supabase sync skipped (run 20261220 migration if table missing):', e && e.message);
        }
      }

      const item = {
        id,
        fileName: file.name,
        fileType: fType,
        mimeType: mime,
        sizeBytes: file.size,
        storagePath,
        pdfId: pdfId || '',
        company,
        supplier,
        uploadedBy: (CURRENT_USER && (CURRENT_USER.username || CURRENT_USER.displayName)) || 'user',
        uploadedAt: nowIso,
        status: 'pending',
        assignedKind: '',
        assignedRef: ''
      };
      WB.basketFiles = [item].concat(WB.basketFiles || []);
      return item;
    }

    async function sbAssignBasketFiles(ids, assignedKind, assignedRef) {
      if (!Array.isArray(ids) || !ids.length) return;
      // Remove identified files completely from the active Basket view
      WB.basketFiles = (WB.basketFiles || []).filter(it => !ids.includes(it.id));
      const sb = getSbClient();
      if (!sb || !CURRENT_USER) return;
      try {
        // Leave archived PDFs in pdf_documents & finledger-pdfs intact; only remove from basket_files
        const { error: delErr } = await sb.from('basket_files').delete().in('id', ids);
        if (delErr) {
          await sb.from('basket_files')
            .update({ status: 'assigned', assigned_kind: assignedKind, assigned_ref: assignedRef })
            .in('id', ids);
        }
      } catch (e) {
        try {
          await sb.from('basket_files')
            .update({ status: 'assigned', assigned_kind: assignedKind, assigned_ref: assignedRef })
            .in('id', ids);
        } catch (_) {}
      }
    }

    async function sbDeleteBasketFile(id) {
      const target = (WB.basketFiles || []).find(it => it.id === id);
      WB.basketFiles = (WB.basketFiles || []).filter(it => it.id !== id);
      const sb = getSbClient();
      if (!sb || !CURRENT_USER || !target) return;
      try {
        await sb.from('basket_files').delete().eq('id', id);
        if (target.storagePath) {
          await sb.storage.from('finledger-pdfs').remove([target.storagePath]);
        }
      } catch (e) {}
    }

    async function sbResolveBasketFileUrl(item) {
      if (!item) return null;
      if (item.pdfId && PDF_MEM_CACHE[item.pdfId]) return PDF_MEM_CACHE[item.pdfId];
      if (PDF_MEM_CACHE[item.id]) return PDF_MEM_CACHE[item.id];
      if (item.pdfId) {
        const s = await sbResolvePdfSignedUrl(item.pdfId, item.id);
        if (s) return s;
      }
      if (item.storagePath) {
        const s = await sbResolveStorageSignedUrl('finledger-pdfs', item.storagePath, 300);
        if (s) return s;
      }
      return null;
    }

    async function sbFetchBasketFileBytes(item) {
      try {
        const url = await sbResolveBasketFileUrl(item);
        if (!url) return null;
        const resp = await fetch(url);
        if (!resp.ok) return null;
        return new Uint8Array(await resp.arrayBuffer());
      } catch (e) {
        return null;
      }
    }

    async function sbUploadPdfFile(file, subFolder) {
      const sb = getSbClient();
      if (!sb || !CURRENT_USER) throw new Error('Sign in required to upload PDFs.');
      if (!file || !file.name.toLowerCase().endsWith('.pdf')) {
        throw new Error('Only PDF files (.pdf) are allowed.');
      }
      if (file.size > 20971520) {
        throw new Error('PDF exceeds maximum 20 MB limit.');
      }
      const pdfId = 'pdf-' + Date.now() + '-' + Math.random().toString(36).slice(2, 8);
      const safeName = file.name.replace(/[^a-zA-Z0-9._-]/g, '_');
      const folder = String(subFolder || 'Other').toLowerCase();
      const storagePath = folder + '/' + pdfId + '_' + safeName;

      const { error: upErr } = await sb.storage
        .from('finledger-pdfs')
        .upload(storagePath, file, { contentType: 'application/pdf', upsert: false });
      if (upErr) throw new Error('PDF upload error: ' + upErr.message);

      const recKind = folder === 'drafts' ? 'draft' : folder === 'queries' ? 'query' : folder === 'requests' ? 'request' : 'other';
      const metaRow = {
        id: pdfId,
        storage_bucket: 'finledger-pdfs',
        storage_path: storagePath,
        original_filename: file.name,
        standardized_filename: file.name,
        mime_type: 'application/pdf',
        byte_size: file.size,
        record_kind: recKind,
        uploaded_by_user_id: CURRENT_USER.id
      };
      const { error: metaErr } = await sb.from('pdf_documents').insert(metaRow);
      if (metaErr) throw new Error('PDF metadata error: ' + metaErr.message);

      PDF_META_MAP[pdfId] = metaRow;
      const objUrl = URL.createObjectURL(file);
      PDF_MEM_CACHE[pdfId] = objUrl;
      return { pdfId, fileName: file.name, path: 'finledger-pdfs/' + storagePath, storagePath };
    }

    async function sbResolvePdfSignedUrl(pdfId, fallbackId) {
      const key = pdfId || fallbackId;
      if (!key) return null;
      if (PDF_MEM_CACHE[key]) return PDF_MEM_CACHE[key];
      const sb = getSbClient();
      if (!sb) return null;

      let meta = PDF_META_MAP[key];
      if (!meta && pdfId) {
        const { data } = await sb.from('pdf_documents').select('id, storage_bucket, storage_path').eq('id', pdfId).maybeSingle();
        if (data) { meta = data; PDF_META_MAP[pdfId] = data; }
      }
      if (!meta || !meta.storage_path) return null;
      const signed = await sbResolveStorageSignedUrl(meta.storage_bucket || 'finledger-pdfs', meta.storage_path, 300);
      return signed || null;
    }

    async function sbFetchPdfArrayBuffer(pdfId, fallbackId) {
      try {
        const url = await sbResolvePdfSignedUrl(pdfId, fallbackId);
        if (!url) return null;
        if (url.startsWith('data:')) {
          const b64 = url.split(',')[1] || '';
          const bin = atob(b64);
          const bytes = new Uint8Array(bin.length);
          for (let i = 0; i < bin.length; i++) bytes[i] = bin.charCodeAt(i);
          return bytes;
        }
        const resp = await fetch(url);
        if (!resp.ok) return null;
        return new Uint8Array(await resp.arrayBuffer());
      } catch (e) {
        return null;
      }
    }

    async function sbUpdatePdfStandardName(pdfId, stdName) {
      const sb = getSbClient();
      if (!sb || !pdfId || !stdName) return;
      await sb.from('pdf_documents').update({ standardized_filename: stdName }).eq('id', pdfId);
      if (PDF_META_MAP[pdfId]) PDF_META_MAP[pdfId].standardized_filename = stdName;
    }

    function sbFindId(list, matchFn) {
      const row = (list || []).find(matchFn);
      return row ? row.id : null;
    }

    async function sbInsertDraft(d) {
      const sb = getSbClient();
      if (!sb) return;
      const row = {
        id: d.id,
        company: d.company || '',
        company_id: sbFindId(WB.companies, c => c.company === d.company),
        supplier: d.supplier || '',
        supplier_id: sbFindId(WB.suppliers, s => s.supplierName === d.supplier),
        invoice_credit_no: d.invoiceCreditNo || '',
        ref_az: d.refAZ || '',
        direct_link: d.directLink || '',
        pdf_id: d.pdfId && PDF_META_MAP[d.pdfId] ? d.pdfId : null,
        pdf_file_name: d.pdfFileName || '',
        amount: d.amount !== undefined && d.amount !== '' ? Number(d.amount) : 0,
        job_number: d.jobNumber || '',
        statut: d.statut || 'New',
        comment: d.comment || '',
        created_at_label: d.createdAt || '',
        created_by: d.createdBy || '',
        created_by_user_id: CURRENT_USER ? CURRENT_USER.id : null
      };
      const { error } = await sb.from('drafts').insert(row);
      if (error) throw new Error(error.message);
      if (row.pdf_id && d.pdfFileName) await sbUpdatePdfStandardName(row.pdf_id, d.pdfFileName);
      if (Array.isArray(d.statusHistory) && d.statusHistory.length) {
        await sb.from('ticket_status_history').insert(d.statusHistory.map(h => ({
          id: h.id,
          record_kind: 'draft',
          draft_id: d.id,
          from_status: h.fromStatus || '',
          to_status: h.toStatus || 'New',
          changed_at: h.changedAt || '',
          changed_by: h.changedBy || '',
          changed_by_user_id: CURRENT_USER ? CURRENT_USER.id : null,
          note: h.note || ''
        })));
      }
    }

    async function sbUpdateDraftAndHistory(d, histEntry) {
      const sb = getSbClient();
      if (!sb) return;
      const { error } = await sb.from('drafts').update({
        statut: d.statut || 'New',
        comment: d.comment || '',
        ref_az: d.refAZ || ''
      }).eq('id', d.id);
      if (error) { sbHandleErr(error, 'Update Draft'); return; }
      if (histEntry) {
        const { error: hErr } = await sb.from('ticket_status_history').insert({
          id: histEntry.id,
          record_kind: 'draft',
          draft_id: d.id,
          from_status: histEntry.fromStatus || '',
          to_status: histEntry.toStatus || '',
          changed_at: histEntry.changedAt || '',
          changed_by: histEntry.changedBy || '',
          changed_by_user_id: CURRENT_USER ? CURRENT_USER.id : null,
          note: histEntry.note || ''
        });
        if (hErr) sbHandleErr(hErr, 'Draft History');
      }
    }

    async function sbInsertQueries(lines) {
      const sb = getSbClient();
      if (!sb || !lines || !lines.length) return;
      const rows = lines.map(q => ({
        id: q.id,
        id_query: q.idQuery,
        date_hour_query: q.dateHourQuery || '',
        company: q.company || '',
        company_id: sbFindId(WB.companies, c => c.company === q.company),
        supplier: q.supplier || '',
        supplier_id: sbFindId(WB.suppliers, s => s.supplierName === q.supplier),
        team: q.team || '',
        team_id: sbFindId(WB.teams, t => t.codeAzyra === q.team),
        responsable: q.responsable || '',
        responsible_id: sbFindId(WB.responsible, r => r.responsible === q.responsable),
        concern: q.concern || '',
        number_invoices_query: Number(q.numberInvoicesQuery || 1),
        browse_link_pdf: q.browseLinkPdf || '',
        pdf_id: q.pdfId && PDF_META_MAP[q.pdfId] ? q.pdfId : null,
        pdf_file_name: q.pdfFileName || '',
        n_invoice: q.nInvoice || '',
        date_invoice: q.dateInvoice || '',
        amount: Number(q.amount || 0),
        type_query: q.typeQuery || '',
        job_number: q.jobNumber || '',
        type_charge: q.typeCharge || '',
        difference_amount: Number(q.differenceAmount || 0),
        comment: q.comment || '',
        statut: q.statut || 'New',
        ref_az: q.refAZ || '',
        case_index: Number(q.caseIndex) || 1,
        line_index: Number(q.lineIndex) || 1,
        follow_up_target: q.followUpTarget || '',
        created_by: q.createdBy || '',
        created_by_user_id: CURRENT_USER ? CURRENT_USER.id : null
      }));
      const { error } = await sbInsertWithSchemaFallback(sb, 'queries', rows);
      if (error) throw new Error(error.message);

      const histRows = [];
      for (let i = 0; i < lines.length; i++) {
        const q = lines[i];
        if (rows[i].pdf_id && q.pdfFileName) await sbUpdatePdfStandardName(rows[i].pdf_id, q.pdfFileName);
        (q.statusHistory || []).forEach(h => {
          histRows.push({
            id: h.id,
            record_kind: 'query',
            query_id: q.id,
            from_status: h.fromStatus || '',
            to_status: h.toStatus || 'New',
            changed_at: h.changedAt || '',
            changed_by: h.changedBy || '',
            changed_by_user_id: CURRENT_USER ? CURRENT_USER.id : null,
            note: h.note || ''
          });
        });
      }
      if (histRows.length) await sb.from('ticket_status_history').insert(histRows);
    }

    async function sbUpdateQueryAndHistory(q, histEntry) {
      const sb = getSbClient();
      if (!sb) return;
      const patch = {
        statut: q.statut || 'Open',
        comment: q.comment || '',
        ref_az: q.refAZ || ''
      };
      const { error } = await sbUpdateWithSchemaFallback(sb, 'queries', patch, q.id);
      if (error) { sbHandleErr(error, 'Update Query'); return; }
      if (histEntry) {
        const { error: hErr } = await sb.from('ticket_status_history').insert({
          id: histEntry.id,
          record_kind: 'query',
          query_id: q.id,
          from_status: histEntry.fromStatus || '',
          to_status: histEntry.toStatus || '',
          changed_at: histEntry.changedAt || '',
          changed_by: histEntry.changedBy || '',
          changed_by_user_id: CURRENT_USER ? CURRENT_USER.id : null,
          note: histEntry.note || ''
        });
        if (hErr) sbHandleErr(hErr, 'Query History');
      }
    }

    async function sbInsertRequests(lines) {
      const sb = getSbClient();
      if (!sb || !lines || !lines.length) return;
      const rows = lines.map(r => ({
        id: r.id,
        id_request: r.idRequest,
        date_hour_request: r.dateHourRequest || '',
        company: r.company || '',
        company_id: sbFindId(WB.companies, c => c.company === r.company),
        supplier: r.supplier || '',
        supplier_id: sbFindId(WB.suppliers, s => s.supplierName === r.supplier),
        team: r.team || '',
        team_id: sbFindId(WB.teams, t => t.codeAzyra === r.team),
        responsable: r.responsable || '',
        responsible_id: sbFindId(WB.responsible, x => x.responsible === r.responsable),
        concern: r.concern || '',
        number_documents: Number(r.numberDocuments || r.numberInvoicesRequest || 1),
        browse_link_pdf: r.browseLinkPdf || '',
        pdf_id: r.pdfId && PDF_META_MAP[r.pdfId] ? r.pdfId : null,
        pdf_file_name: r.pdfFileName || '',
        n_invoice: r.nInvoice || '',
        date_invoice: r.dateInvoice || '',
        amount: Number(r.amount || 0),
        type_request: r.typeRequest || '',
        job_number: r.jobNumber || '',
        type_charge: r.typeCharge || '',
        difference_amount: Number(r.differenceAmount || 0),
        comment: r.comment || '',
        statut: r.statut || 'New',
        ref_az: r.refAZ || '',
        case_index: Number(r.caseIndex) || 1,
        line_index: Number(r.lineIndex) || 1,
        follow_up_target: r.followUpTarget || '',
        created_by: r.createdBy || '',
        created_by_user_id: CURRENT_USER ? CURRENT_USER.id : null
      }));
      const { error } = await sbInsertWithSchemaFallback(sb, 'requests', rows);
      if (error) throw new Error(error.message);

      const histRows = [];
      for (let i = 0; i < lines.length; i++) {
        const r = lines[i];
        if (rows[i].pdf_id && r.pdfFileName) await sbUpdatePdfStandardName(rows[i].pdf_id, r.pdfFileName);
        (r.statusHistory || []).forEach(h => {
          histRows.push({
            id: h.id,
            record_kind: 'request',
            request_id: r.id,
            from_status: h.fromStatus || '',
            to_status: h.toStatus || 'New',
            changed_at: h.changedAt || '',
            changed_by: h.changedBy || '',
            changed_by_user_id: CURRENT_USER ? CURRENT_USER.id : null,
            note: h.note || ''
          });
        });
      }
      if (histRows.length) await sb.from('ticket_status_history').insert(histRows);
    }

    async function sbUpdateRequestAndHistory(r, histEntry) {
      const sb = getSbClient();
      if (!sb) return;
      const patch = {
        statut: r.statut || 'Open',
        comment: r.comment || '',
        ref_az: r.refAZ || ''
      };
      const { error } = await sbUpdateWithSchemaFallback(sb, 'requests', patch, r.id);
      if (error) { sbHandleErr(error, 'Update Request'); return; }
      if (histEntry) {
        const { error: hErr } = await sb.from('ticket_status_history').insert({
          id: histEntry.id,
          record_kind: 'request',
          request_id: r.id,
          from_status: histEntry.fromStatus || '',
          to_status: histEntry.toStatus || '',
          changed_at: histEntry.changedAt || '',
          changed_by: histEntry.changedBy || '',
          changed_by_user_id: CURRENT_USER ? CURRENT_USER.id : null,
          note: histEntry.note || ''
        });
        if (hErr) sbHandleErr(hErr, 'Request History');
      }
    }

    const SB_MASTER_CFG = {
      companies: { table: 'companies', toDb: r => ({ id: r.id, company: r.company || '', code_azyra: r.codeAzyra || '' }) },
      teams: { table: 'teams', toDb: r => ({ id: r.id, company: r.company || '', company_id: sbFindId(WB.companies, c => c.company === r.company), code_azyra: r.codeAzyra || '' }) },
      suppliers: { table: 'suppliers', toDb: r => ({ id: r.id, company: r.company || '', company_id: sbFindId(WB.companies, c => c.company === r.company), supplier_name: r.supplierName || '', email: r.email || '', code_azyra: r.codeAzyra || '' }) },
      responsible: { table: 'responsible', toDb: r => ({ id: r.id, team: r.team || '', team_id: sbFindId(WB.teams, t => t.codeAzyra === r.team), responsible: r.responsible || '', email: r.email || '' }) },
      charge_types: { table: 'charge_types', toDb: r => ({ id: r.id, type_charge: r.typeCharge || '', type_disperancy: r.typeDisperancy || '' }) },
      query_types: { table: 'query_types', toDb: r => ({ id: r.id, concern: r.concern || '', type_query: r.typeQuery || '' }) },
      statuses: { table: 'statuses', toDb: r => ({
        id: r.id,
        type_statut: r.typeStatut || '',
        require_comment: r.requireComment !== undefined ? Boolean(r.requireComment) : true,
        min_comment_chars: Number(r.minCommentChars || 25),
        require_ref_az: Boolean(r.requireRefAz),
        exigible_fields: Array.isArray(r.exigibleFields) ? r.exigibleFields : []
      }) }
    };

    async function sbUpsertMasterRow(key, rowObj) {
      const sb = getSbClient();
      const cfg = SB_MASTER_CFG[key];
      if (!sb || !cfg || !rowObj) return;
      const payload = cfg.toDb(rowObj);
      let { error } = await sb.from(cfg.table).upsert(payload, { onConflict: 'id' });
      if (error && key === 'statuses' && /column .* does not exist/i.test(error.message || '')) {
        ({ error } = await sb.from(cfg.table).upsert({ id: payload.id, type_statut: payload.type_statut }, { onConflict: 'id' }));
      }
      if (error) sbHandleErr(error, cfg.table);
    }

    async function sbDeleteMasterRow(key, id) {
      const sb = getSbClient();
      const cfg = SB_MASTER_CFG[key];
      if (!sb || !cfg || !id) return;
      const { error } = await sb.from(cfg.table).delete().eq('id', id);
      if (error) sbHandleErr(error, cfg.table);
    }

    async function sbUpdateIdentificationRow(ent, rowObj) {
      const sb = getSbClient();
      if (!sb || !rowObj) return;
      const tbl = ent === 'ie' ? 'identification_ie' : ent === 'uk' ? 'identification_uk' : 'identification_efs';
      const { error } = await sb.from(tbl).update({
        query_n: rowObj.QueryN || '',
        responsable: rowObj.Responsable || '',
        job_number: rowObj.JobNumber || '',
        type_query: rowObj.TypeQuery || '',
        statut: rowObj.Statut || '',
        push1: rowObj.push1 || '',
        push2: rowObj.push2 || '',
        push3: rowObj.push3 || ''
      }).eq('id', rowObj.id);
      if (error) sbHandleErr(error, tbl);
    }

    async function sbSyncSqlExtraction(newIE, newUK, newEFS) {
      const sb = getSbClient();
      if (!sb) return;
      const mapIdRow = (r) => ({
        id: r.id,
        our_reference: r.OurReference || '',
        their_reference: r.TheirReference || '',
        record_date: r.Date || '',
        created_date: r.CreatedDate || '',
        company_code: r.CompanyCode || '',
        name: r.Name || '',
        query_n: r.QueryN || '',
        responsable: r.Responsable || '',
        job_number: r.JobNumber || '',
        type_query: r.TypeQuery || '',
        statut: r.Statut || '',
        push1: r.push1 || '',
        push2: r.push2 || '',
        push3: r.push3 || ''
      });
      await sb.from('unposted_transactions').delete().eq('source_type', 'unposted');
      if (WB.unposted && WB.unposted.length) {
        await sb.from('unposted_transactions').insert(WB.unposted.map(r => ({
          id: r.id,
          source_type: 'unposted',
          ledger: r.Ledger || '',
          transaction_description: r.TransactionDescription || '',
          their_reference: r.TheirReference || '',
          queried: r.Queried || '',
          name: r.Name || '',
          account_number_source: r.AccountNumberSource || '',
          created_date: r.CreatedDate || '',
          txn_date: r.Date || '',
          company_code: r.CompanyCode || '',
          our_reference: r.OurReference || ''
        })));
      }
      if (newIE && newIE.length) await sb.from('identification_ie').insert(newIE.map(mapIdRow));
      if (newUK && newUK.length) await sb.from('identification_uk').insert(newUK.map(mapIdRow));
      if (newEFS && newEFS.length) await sb.from('identification_efs').insert(newEFS.map(mapIdRow));
      if (CURRENT_USER && CURRENT_USER.role === 'admin') {
        await sb.from('detail_sql_config').update({
          last_extract_at: WB.detailSQL.lastExtractAt || new Date().toISOString(),
          last_extract_summary: WB.detailSQL.lastExtractSummary || null,
          updated_by_user_id: CURRENT_USER.id
        }).eq('id', 1);
      }
    }

    async function sbSaveDetailSqlConfig() {
      const sb = getSbClient();
      if (!sb || !CURRENT_USER || CURRENT_USER.role !== 'admin') return;
      const { error } = await sb.from('detail_sql_config').update({
        username: WB.detailSQL.username || '',
        db_name: WB.detailSQL.dbName || '',
        server_name: WB.detailSQL.serverName || '',
        driver: WB.detailSQL.driver || 'ODBC Driver 17 for SQL Server',
        updated_by_user_id: CURRENT_USER.id
      }).eq('id', 1);
      if (error) sbHandleErr(error, 'detail_sql_config');
    }

    async function sbSaveAppSettings() {
      const sb = getSbClient();
      if (!sb || !CURRENT_USER || CURRENT_USER.role !== 'admin') return;
      const b = WB.brandConfig || {};
      const rawRefs = b._rawBrandRefs || {};
      const sla = getSla();
      const beh = WB.behaviorSettings || DEFAULT_BEHAVIOR;
      const { error } = await sb.from('app_settings').update({
        query_warning_days: sla.queryWarningDays,
        query_critical_days: sla.queryCriticalDays,
        draft_warning_days: sla.draftWarningDays,
        draft_critical_days: sla.draftCriticalDays,
        new_item_position: beh.newItemPosition,
        post_add_target_screen: beh.postAddTargetScreen,
        brand_group_name: b.groupName || '',
        brand_group_logo_url: rawRefs.groupLogoUrl !== undefined ? rawRefs.groupLogoUrl : (b.groupLogoUrl || ''),
        brand_company_name: b.companyName || '',
        brand_tagline: b.tagline || '',
        brand_logo_url: rawRefs.logoUrl !== undefined ? rawRefs.logoUrl : (b.logoUrl || ''),
        brand_air_image_url: rawRefs.airImageUrl !== undefined ? rawRefs.airImageUrl : (b.airImageUrl || ''),
        brand_maritime_image_url: rawRefs.maritimeImageUrl !== undefined ? rawRefs.maritimeImageUrl : (b.maritimeImageUrl || ''),
        brand_terre_image_url: rawRefs.terreImageUrl !== undefined ? rawRefs.terreImageUrl : (b.terreImageUrl || ''),
        active_snapshot_id: WB.activeSnapshotId || '',
        updated_by_user_id: CURRENT_USER.id
      }).eq('id', 1);
      if (error) sbHandleErr(error, 'app_settings');
    }

    async function sbUploadBrandSlot(file, prop) {
      const sb = getSbClient();
      if (!sb || !CURRENT_USER || CURRENT_USER.role !== 'admin') throw new Error('Admin privileges required.');
      const safeName = file.name.replace(/[^a-zA-Z0-9._-]/g, '_');
      const path = 'brand/' + prop + '_' + Date.now() + '_' + safeName;
      const { error: upErr } = await sb.storage.from('finledger-brand-assets').upload(path, file, {
        contentType: file.type || 'image/png',
        upsert: true
      });
      if (upErr) throw new Error(upErr.message);
      const storageRef = 'storage://finledger-brand-assets/' + path;
      WB.brandConfig._rawBrandRefs = WB.brandConfig._rawBrandRefs || {};
      WB.brandConfig._rawBrandRefs[prop] = storageRef;
      const signed = await sbResolveStorageSignedUrl('finledger-brand-assets', path, 3600);
      WB.brandConfig[prop] = signed || URL.createObjectURL(file);
      await sbSaveAppSettings();
    }

    async function sbUpdateEdiTx(tx) {
      const sb = getSbClient();
      if (!sb || !tx) return;
      const { error } = await sb.from('edi_transactions').update({
        status: tx.status,
        ack_status: tx.ackStatus || '',
        error_code: tx.errorCode || '',
        retry_count: Number(tx.retryCount || 0)
      }).eq('id', tx.id);
      if (error) sbHandleErr(error, 'edi_transactions');
    }

    async function sbUpdateDecision(dec) {
      const sb = getSbClient();
      if (!sb || !dec) return;
      const { error } = await sb.from('decisions').update({
        status: dec.status,
        updated_at_label: dec.updatedAt || '',
        updated_by: dec.updatedBy || '',
        decision_note: dec.decisionNote || '',
        updated_by_user_id: CURRENT_USER ? CURRENT_USER.id : null
      }).eq('id', dec.id);
      if (error) sbHandleErr(error, 'decisions');
    }

    async function sbSyncScenarioMatrix() {
      const sb = getSbClient();
      if (!sb || !CURRENT_USER || CURRENT_USER.role !== 'admin') return;
      await sb.from('scenario_matrix_rules').delete().neq('id', '');
      if (WB.scenarioMatrix && WB.scenarioMatrix.length) {
        const rows = WB.scenarioMatrix.map(r => ({
          id: r.id,
          concern: r.concern || '',
          type_query: r.typeQuery || 'Custom Scenario',
          applies_to: r.appliesTo || 'Both',
          visible_to: r.visibleTo || 'All Users',
          browse_link_pdf: (r.cells && r.cells.browseLinkPdf) || 'optional',
          n_invoice: (r.cells && r.cells.nInvoice) || 'required',
          date_invoice: (r.cells && r.cells.dateInvoice) || 'required',
          amount: (r.cells && r.cells.amount) || 'required',
          job_number: (r.cells && r.cells.jobNumber) || 'optional',
          type_charge: (r.cells && r.cells.typeCharge) || 'optional',
          difference_amount: (r.cells && r.cells.differenceAmount) || 'optional',
          comment: (r.cells && r.cells.comment) || 'required',
          field_metadata: (r.fieldMetadata && typeof r.fieldMetadata === 'object') ? r.fieldMetadata : {}
        }));
        let { error } = await sb.from('scenario_matrix_rules').insert(rows);
        if (error && /column .* does not exist|check constraint/i.test(error.message || '')) {
          const legacyRows = rows.map(r => {
            const cp = Object.assign({}, r);
            delete cp.concern; delete cp.visible_to; delete cp.field_metadata;
            if (cp.applies_to === 'Draft') cp.applies_to = 'Both';
            return cp;
          });
          ({ error } = await sb.from('scenario_matrix_rules').insert(legacyRows));
        }
        if (error) sbHandleErr(error, 'scenario_matrix_rules');
      }
    }

    async function sbSyncFieldSchemas() {
      const sb = getSbClient();
      if (!sb || !CURRENT_USER || CURRENT_USER.role !== 'admin') return;
      await sb.from('field_schemas').delete().neq('id', '');
      if (WB.fieldSchemas && WB.fieldSchemas.length) {
        const rows = WB.fieldSchemas.map(f => ({
          id: f.id,
          sheet: f.sheet || 'NEW QUERY',
          field_name: f.fieldName || 'Field',
          data_type: f.dataType || 'Text',
          max_digits_or_limit: f.maxDigitsOrLimit || '',
          exigible: Boolean(f.exigible),
          visible_to: f.visibleTo || 'All Users'
        }));
        let { error } = await sb.from('field_schemas').insert(rows);
        if (error && /check constraint/i.test(error.message || '')) {
          const legacyRows = rows.map(r => Object.assign({}, r, { data_type: r.data_type === 'PDF / File' ? 'Text' : r.data_type }));
          ({ error } = await sb.from('field_schemas').insert(legacyRows));
        }
        if (error) sbHandleErr(error, 'field_schemas');
      }
    }

    async function sbInsertSnapshot(snap) {
      const sb = getSbClient();
      if (!sb || !snap) return;
      const { error } = await sb.from('dataset_snapshots').insert({
        id: snap.id,
        name: snap.name,
        saved_at_label: snap.savedAt || '',
        date_tag: snap.dateTag || '',
        summary: snap.summary || '',
        data: snap.data || {},
        created_by_user_id: CURRENT_USER ? CURRENT_USER.id : null
      });
      if (error) { sbHandleErr(error, 'dataset_snapshots'); return; }
      await sbSaveAppSettings();
    }

    async function sbRenameSnapshot(id, name) {
      const sb = getSbClient();
      if (!sb) return;
      const { error } = await sb.from('dataset_snapshots').update({ name }).eq('id', id);
      if (error) sbHandleErr(error, 'rename snapshot');
    }

    async function sbDeleteSnapshot(id) {
      const sb = getSbClient();
      if (!sb) return;
      const { error } = await sb.from('dataset_snapshots').delete().eq('id', id);
      if (error) sbHandleErr(error, 'delete snapshot');
    }

    async function sbSyncOperationalDataset(includeMaster) {
      const sb = getSbClient();
      if (!sb) return;
      // Clear operational tables in safe FK order
      await sb.from('ticket_status_history').delete().neq('id', '');
      await sb.from('identification_ie').delete().neq('id', '');
      await sb.from('identification_uk').delete().neq('id', '');
      await sb.from('identification_efs').delete().neq('id', '');
      await sb.from('unposted_transactions').delete().neq('id', '');
      await sb.from('drafts').delete().neq('id', '');
      await sb.from('queries').delete().neq('id', '');
      await sb.from('requests').delete().neq('id', '');
      await sb.from('edi_transactions').delete().neq('id', '');
      await sb.from('decisions').delete().neq('id', '');

      if (includeMaster) {
        await sb.from('suppliers').delete().neq('id', '');
        await sb.from('responsible').delete().neq('id', '');
        if (WB.suppliers && WB.suppliers.length) {
          await sb.from('suppliers').insert(WB.suppliers.map(SB_MASTER_CFG.suppliers.toDb));
        }
        if (WB.responsible && WB.responsible.length) {
          await sb.from('responsible').insert(WB.responsible.map(SB_MASTER_CFG.responsible.toDb));
        }
      }

      if (WB.drafts && WB.drafts.length) {
        for (const d of WB.drafts) await sbInsertDraft(d);
      }
      if (WB.queries && WB.queries.length) {
        await sbInsertQueries(WB.queries);
      }
      if (WB.requests && WB.requests.length) {
        await sbInsertRequests(WB.requests);
      }
      const unpAll = [
        ...(WB.unposted || []).map(r => ({ id: r.id, source_type: 'unposted', ledger: r.Ledger || '', transaction_description: r.TransactionDescription || '', their_reference: r.TheirReference || '', queried: r.Queried || '', name: r.Name || '', account_number_source: r.AccountNumberSource || '', created_date: r.CreatedDate || '', txn_date: r.Date || '', company_code: r.CompanyCode || '', our_reference: r.OurReference || '' })),
        ...(WB.sqlStagingSource || []).map(r => ({ id: r.id, source_type: 'sql_staging', ledger: r.Ledger || '', transaction_description: r.TransactionDescription || '', their_reference: r.TheirReference || '', queried: r.Queried || '', name: r.Name || '', account_number_source: r.AccountNumberSource || '', created_date: r.CreatedDate || '', txn_date: r.Date || '', company_code: r.CompanyCode || '', our_reference: r.OurReference || '' }))
      ];
      if (unpAll.length) await sb.from('unposted_transactions').insert(unpAll);

      const mapIdent = (arr) => (arr || []).map(r => ({
        id: r.id, our_reference: r.OurReference || '', their_reference: r.TheirReference || '',
        record_date: r.Date || '', created_date: r.CreatedDate || '', company_code: r.CompanyCode || '',
        name: r.Name || '', query_n: r.QueryN || '', responsable: r.Responsable || '',
        job_number: r.JobNumber || '', type_query: r.TypeQuery || '', statut: r.Statut || '',
        push1: r.push1 || '', push2: r.push2 || '', push3: r.push3 || ''
      }));
      if (WB.identificationIE && WB.identificationIE.length) await sb.from('identification_ie').insert(mapIdent(WB.identificationIE));
      if (WB.identificationUK && WB.identificationUK.length) await sb.from('identification_uk').insert(mapIdent(WB.identificationUK));
      if (WB.identificationEFS && WB.identificationEFS.length) await sb.from('identification_efs').insert(mapIdent(WB.identificationEFS));
      if (WB.ediTransactions && WB.ediTransactions.length) {
        await sb.from('edi_transactions').insert(WB.ediTransactions.map(e => ({
          id: e.id, message_type: e.messageType, sender: e.sender || '', receiver: e.receiver || '',
          reference: e.reference || '', status: e.status || 'Processed', ack_status: e.ackStatus || '',
          error_code: e.errorCode || '', retry_count: Number(e.retryCount || 0),
          duration_ms: Number(e.durationMs || 0), transmitted_at: e.transmittedAt || '',
          amount: e.amount !== undefined && e.amount !== '' ? Number(e.amount) : null
        })));
      }
      if (WB.decisions && WB.decisions.length) {
        await sb.from('decisions').insert(WB.decisions.map(d => ({
          id: d.id, ref: d.ref || '', title: d.title || '', problem: d.problem || '', evidence: d.evidence || '',
          financial_impact: d.financialImpact || '', operational_impact: d.operationalImpact || '',
          risk_level: d.riskLevel || 'MEDIUM', options: d.options || [], recommended_action: d.recommendedAction || '',
          owner: d.owner || '', status: d.status || 'Pending', deadline: d.deadline || '',
          updated_at_label: d.updatedAt || '', updated_by: d.updatedBy || '', decision_note: d.decisionNote || '',
          updated_by_user_id: CURRENT_USER ? CURRENT_USER.id : null
        })));
      }
      await sbSaveAppSettings();
    }

    async function sbAdminManageUser(action, payload) {
      const sb = getSbClient();
      if (!sb) throw new Error('Supabase client not initialized.');
      const { data: { session } } = await sb.auth.getSession();
      if (!session || !session.access_token) throw new Error('Active admin session required.');
      try {
        const resp = await fetch(SUPABASE_URL + '/functions/v1/admin-users', {
          method: 'POST',
          headers: {
            'Content-Type': 'application/json',
            'apikey': SUPABASE_ANON_KEY,
            'Authorization': 'Bearer ' + session.access_token
          },
          body: JSON.stringify(Object.assign({ action }, payload))
        });
        const resJson = await resp.json().catch(() => ({}));
        if (!resp.ok) {
          throw new Error(resJson.error || ('Admin user request failed (' + resp.status + ').'));
        }
        return resJson;
      } catch (edgeErr) {
        if (action === 'update' && payload && payload.id && !payload.password && !payload.emailChanged) {
          const patch = {
            username: payload.username,
            display_name: payload.displayName,
            role: payload.role,
            active: typeof payload.active === 'boolean' ? payload.active : true,
            permissions: Array.isArray(payload.permissions) ? payload.permissions : undefined,
            view_permissions: Array.isArray(payload.viewPermissions) ? payload.viewPermissions : undefined
          };
          const { data: prof, error: upErr } = await sb.from('user_profiles').update(patch).eq('id', payload.id).select('*').single();
          if (!upErr && prof) return { profile: prof };
        }
        throw edgeErr;
      }
    }

    async function sbRestoreBasketFromDeletedRecord(rec, kind) {
      if (!rec) return;
      const pdfId = rec.pdfId || rec.pdf_id || '';
      const directPath = rec.browseLinkPdf || rec.directLink || rec.browse_link_pdf || rec.direct_link || '';
      const fileName = rec.pdfFileName || rec.pdf_file_name ||
        (directPath ? String(directPath).split('/').pop() : '') ||
        ((rec.idQuery || rec.idRequest || rec.refAZ || kind) + '_' + (rec.nInvoice || rec.invoiceCreditNo || 'document') + '.pdf');
      if (!pdfId && !directPath) return;

      const sb = getSbClient();
      const existingPending = (WB.basketFiles || []).some(it =>
        (pdfId && it.pdfId === pdfId) || (it.fileName === fileName && it.status === 'pending')
      );
      if (existingPending) return;

      let storagePath = '';
      let mimeType = 'application/pdf';
      let sizeBytes = 0;
      if (pdfId && PDF_META_MAP[pdfId]) {
        storagePath = PDF_META_MAP[pdfId].storage_path || '';
        mimeType = PDF_META_MAP[pdfId].mime_type || 'application/pdf';
        sizeBytes = Number(PDF_META_MAP[pdfId].byte_size || 0);
      } else if (directPath && String(directPath).startsWith('finledger-pdfs/')) {
        storagePath = String(directPath).slice('finledger-pdfs/'.length);
      } else if (directPath && !String(directPath).startsWith('http')) {
        storagePath = String(directPath);
      }

      const id = 'bsk-rst-' + Date.now() + '-' + Math.random().toString(36).slice(2, 7);
      const nowIso = new Date().toISOString().replace('T', ' ').slice(0, 19);
      const fType = detectBasketFileType(fileName, mimeType);
      const restored = {
        id,
        fileName,
        fileType: fType,
        mimeType,
        sizeBytes,
        storagePath,
        pdfId: pdfId || '',
        uploadedBy: (CURRENT_USER && (CURRENT_USER.username || CURRENT_USER.displayName)) || 'admin',
        uploadedAt: nowIso,
        status: 'pending',
        assignedKind: '',
        assignedRef: ''
      };

      WB.basketFiles = [restored].concat(WB.basketFiles || []);

      if (sb && CURRENT_USER) {
        try {
          await sb.from('basket_files').insert({
            id,
            file_name: fileName,
            mime_type: mimeType,
            byte_size: sizeBytes,
            file_kind: fType,
            storage_bucket: 'finledger-pdfs',
            storage_path: storagePath,
            pdf_id: (pdfId && PDF_META_MAP[pdfId]) ? pdfId : null,
            status: 'pending',
            uploaded_by: restored.uploadedBy,
            uploaded_by_user_id: CURRENT_USER.id
          });
        } catch (e) {
          console.warn('[FinLedger Basket Restore] DB insert skipped:', e && e.message);
        }
      }
    }

    async function sbUpdateQueryFull(q, note) {
      const sb = getSbClient();
      if (!sb || !q) return;
      const patch = {
        company: q.company || '',
        supplier: q.supplier || '',
        team: q.team || '',
        responsable: q.responsable || '',
        n_invoice: q.nInvoice || '',
        date_invoice: q.dateInvoice || '',
        amount: Number(q.amount || 0),
        difference_amount: Number(q.differenceAmount || 0),
        job_number: q.jobNumber || '',
        type_charge: q.typeCharge || '',
        type_query: q.typeQuery || '',
        statut: q.statut || 'Open',
        ref_az: q.refAZ || '',
        comment: q.comment || ''
      };
      const { error } = await sbUpdateWithSchemaFallback(sb, 'queries', patch, q.id);
      if (error) throw new Error(error.message);
      const hist = {
        id: 'h-' + Date.now() + '-' + Math.random().toString(36).slice(2, 6),
        fromStatus: q.statut || '',
        toStatus: q.statut || '',
        changedAt: new Date().toISOString().replace('T', ' ').slice(0, 19),
        changedBy: (CURRENT_USER && (CURRENT_USER.displayName || CURRENT_USER.username)) || 'User',
        note: note || 'Ticket details edited'
      };
      q.statusHistory = (q.statusHistory || []).concat([hist]);
      try {
        await sb.from('ticket_status_history').insert({
          id: hist.id, record_kind: 'query', query_id: q.id,
          from_status: hist.fromStatus, to_status: hist.toStatus,
          changed_at: hist.changedAt, changed_by: hist.changedBy,
          changed_by_user_id: CURRENT_USER ? CURRENT_USER.id : null,
          note: hist.note
        });
      } catch (e) {}
    }

    async function sbUpdateRequestFull(r, note) {
      const sb = getSbClient();
      if (!sb || !r) return;
      const patch = {
        company: r.company || '',
        supplier: r.supplier || '',
        team: r.team || '',
        responsable: r.responsable || '',
        n_invoice: r.nInvoice || '',
        date_invoice: r.dateInvoice || '',
        amount: Number(r.amount || 0),
        difference_amount: Number(r.differenceAmount || 0),
        job_number: r.jobNumber || '',
        type_charge: r.typeCharge || '',
        type_request: r.typeRequest || '',
        statut: r.statut || 'Open',
        ref_az: r.refAZ || '',
        comment: r.comment || ''
      };
      const { error } = await sbUpdateWithSchemaFallback(sb, 'requests', patch, r.id);
      if (error) throw new Error(error.message);
      const hist = {
        id: 'h-' + Date.now() + '-' + Math.random().toString(36).slice(2, 6),
        fromStatus: r.statut || '',
        toStatus: r.statut || '',
        changedAt: new Date().toISOString().replace('T', ' ').slice(0, 19),
        changedBy: (CURRENT_USER && (CURRENT_USER.displayName || CURRENT_USER.username)) || 'User',
        note: note || 'Ticket details edited'
      };
      r.statusHistory = (r.statusHistory || []).concat([hist]);
      try {
        await sb.from('ticket_status_history').insert({
          id: hist.id, record_kind: 'request', request_id: r.id,
          from_status: hist.fromStatus, to_status: hist.toStatus,
          changed_at: hist.changedAt, changed_by: hist.changedBy,
          changed_by_user_id: CURRENT_USER ? CURRENT_USER.id : null,
          note: hist.note
        });
      } catch (e) {}
    }

    async function sbUpdateDraftFull(d, note) {
      const sb = getSbClient();
      if (!sb || !d) return;
      const patch = {
        company: d.company || '',
        supplier: d.supplier || '',
        invoice_credit_no: d.invoiceCreditNo || '',
        ref_az: d.refAZ || '',
        job_number: d.jobNumber || '',
        amount: Number(d.amount || 0),
        statut: d.statut || 'New',
        comment: d.comment || ''
      };
      const { error } = await sb.from('drafts').update(patch).eq('id', d.id);
      if (error) throw new Error(error.message);
      const hist = {
        id: 'h-' + Date.now() + '-' + Math.random().toString(36).slice(2, 6),
        fromStatus: d.statut || '',
        toStatus: d.statut || '',
        changedAt: new Date().toISOString().replace('T', ' ').slice(0, 19),
        changedBy: (CURRENT_USER && (CURRENT_USER.displayName || CURRENT_USER.username)) || 'User',
        note: note || 'Ticket details edited'
      };
      d.statusHistory = (d.statusHistory || []).concat([hist]);
      try {
        await sb.from('ticket_status_history').insert({
          id: hist.id, record_kind: 'draft', draft_id: d.id,
          from_status: hist.fromStatus, to_status: hist.toStatus,
          changed_at: hist.changedAt, changed_by: hist.changedBy,
          changed_by_user_id: CURRENT_USER ? CURRENT_USER.id : null,
          note: hist.note
        });
      } catch (e) {}
    }

    async function sbDeleteQueryRecord(id) {
      const sb = getSbClient();
      if (!sb || !CURRENT_USER || CURRENT_USER.role !== 'admin' || !id) return;
      const existing = (WB.queries || []).find(q => q.id === id);
      await sb.from('ticket_status_history').delete().eq('query_id', id);
      const { error } = await sb.from('queries').delete().eq('id', id);
      if (error) throw new Error(error.message);
      if (existing) await sbRestoreBasketFromDeletedRecord(existing, 'query');
    }

    async function sbDeleteDraftRecord(id) {
      const sb = getSbClient();
      if (!sb || !CURRENT_USER || CURRENT_USER.role !== 'admin' || !id) return;
      const existing = (WB.drafts || []).find(d => d.id === id);
      await sb.from('ticket_status_history').delete().eq('draft_id', id);
      const { error } = await sb.from('drafts').delete().eq('id', id);
      if (error) throw new Error(error.message);
      if (existing) await sbRestoreBasketFromDeletedRecord(existing, 'draft');
    }

    async function sbDeleteRequestRecord(id) {
      const sb = getSbClient();
      if (!sb || !CURRENT_USER || CURRENT_USER.role !== 'admin' || !id) return;
      const existing = (WB.requests || []).find(r => r.id === id);
      await sb.from('ticket_status_history').delete().eq('request_id', id);
      const { error } = await sb.from('requests').delete().eq('id', id);
      if (error) throw new Error(error.message);
      if (existing) await sbRestoreBasketFromDeletedRecord(existing, 'request');
    }

    async function sbImportTableRows(tableKey, rows) {
      const sb = getSbClient();
      if (!sb || !CURRENT_USER || CURRENT_USER.role !== 'admin') {
        throw new Error('Administrator authorization required to import table data.');
      }
      if (!Array.isArray(rows) || !rows.length) return 0;

      if (SB_MASTER_CFG[tableKey]) {
        for (const r of rows) await sbUpsertMasterRow(tableKey, r);
        return rows.length;
      }
      if (tableKey === 'drafts') {
        for (const d of rows) await sbInsertDraft(d);
        return rows.length;
      }
      if (tableKey === 'queries') {
        await sbInsertQueries(rows);
        return rows.length;
      }
      if (tableKey === 'requests') {
        await sbInsertRequests(rows);
        return rows.length;
      }
      if (tableKey === 'scenario_matrix') {
        await sbSyncScenarioMatrix();
        return rows.length;
      }
      if (tableKey === 'field_schemas') {
        await sbSyncFieldSchemas();
        return rows.length;
      }
      if (tableKey === 'unposted') {
        const dbRows = rows.map(r => ({
          id: r.id,
          source_type: 'unposted',
          ledger: r.Ledger || '',
          transaction_description: r.TransactionDescription || '',
          their_reference: r.TheirReference || '',
          queried: r.Queried || '',
          name: r.Name || '',
          account_number_source: r.AccountNumberSource || '',
          created_date: r.CreatedDate || '',
          txn_date: r.Date || '',
          company_code: r.CompanyCode || '',
          our_reference: r.OurReference || ''
        }));
        const { error } = await sb.from('unposted_transactions').upsert(dbRows, { onConflict: 'id' });
        if (error) throw new Error(error.message);
        return dbRows.length;
      }
      if (tableKey === 'identification_ie' || tableKey === 'identification_uk' || tableKey === 'identification_efs') {
        const dbRows = rows.map(r => ({
          id: r.id,
          our_reference: r.OurReference || '',
          their_reference: r.TheirReference || '',
          record_date: r.Date || '',
          created_date: r.CreatedDate || '',
          company_code: r.CompanyCode || '',
          name: r.Name || '',
          query_n: r.QueryN || '',
          responsable: r.Responsable || '',
          job_number: r.JobNumber || '',
          type_query: r.TypeQuery || '',
          statut: r.Statut || '',
          push1: r.push1 || '',
          push2: r.push2 || '',
          push3: r.push3 || ''
        }));
        const { error } = await sb.from(tableKey).upsert(dbRows, { onConflict: 'id' });
        if (error) throw new Error(error.message);
        return dbRows.length;
      }
      return 0;
    }

    async function sbLogout() {
      const sb = getSbClient();
      if (sb) {
        try { await sb.auth.signOut(); } catch (e) {}
      }
      CURRENT_USER = null;
      USERS = [];
      PDF_MEM_CACHE = {};
      PDF_META_MAP = {};
      HDR_SEARCH_OPEN = false;
      render();
    }
  `;
}
