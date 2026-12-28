import 'dotenv/config';
import crypto from 'node:crypto';
import fs from 'node:fs';
import path from 'node:path';
import zlib from 'node:zlib';
import { GoogleGenAI } from '@google/genai';
import express, { type NextFunction, type Request, type Response } from 'express';
import MDBReader from 'mdb-reader';
import { PDFDocument, StandardFonts, rgb } from 'pdf-lib';
import { createServer as createViteServer } from 'vite';
import * as XLSX from 'xlsx';
import type {
  AppBehaviorSettings,
  BasketFileItem,
  BrandConfig,
  DatasetSnapshot,
  DecisionRecord,
  DraftRecord,
  ExtractionSummary,
  FieldDataType,
  FieldSchemaRule,
  IdentificationRecord,
  QueryLineRecord,
  RequestLineRecord,
  ScenarioCellKey,
  ScenarioMatrixRule,
  ScreenKey,
  SlaSettings,
  StatusHistoryEntry,
  UnpostedRecord,
  UserAccount,
  UserRole,
  ViewPermissionKey,
  WorkbookData,
} from './src/types.ts';
import {
  createInitialDecisions,
  createInitialEdiTransactions,
  createInitialSnapshot,
} from './src/utils/enterpriseDefaults.ts';
import {
  analyzeTicketLifecycle,
  collectSortedHistory,
} from './src/utils/lifecycleAnalysis.ts';
import {
  applyParsedMdbTablesToWorkbook,
  buildWorkbookMdbBytes,
} from './src/utils/mdbCodec.ts';
import {
  formatDraftPdfFileName,
  formatQueryPdfFileName,
  formatRequestPdfFileName,
} from './src/utils/pdfNaming.ts';
import { generate60SampleRecords } from './src/utils/sampleSeeds.ts';
import { createDefaultScenarioMatrix, resolveScenarioRule } from './src/utils/scenarioMatrix.ts';
import {
  countCommentChars,
  findDuplicateInvoiceForSupplier,
  MIN_COMMENT_CHARS,
  validateStatusTransition,
} from './src/utils/validation.ts';

const MAX_AUTHORIZED_USERS = 5;

const PORT = Number(process.env.PORT || 3000);
const DATA_DIR = path.resolve(process.cwd(), 'data');
const PDF_DIR = path.resolve(DATA_DIR, 'pdfs');
const BASKET_DIR = path.resolve(DATA_DIR, 'basket');
const BRAND_DIR = path.resolve(DATA_DIR, 'brand');
const AUTH_FILE = path.resolve(DATA_DIR, 'auth.json');
const WORKBOOK_FILE = path.resolve(DATA_DIR, 'workbook.json');
const SQL_SECRET_FILE = path.resolve(DATA_DIR, 'sql-secret.json');

const SESSION_SECRET = process.env.SESSION_SECRET || crypto.randomBytes(32).toString('hex');
const SESSION_TTL_MS = 1000 * 60 * 60 * 12; // 12 hours

const ALL_SCREEN_KEYS: ScreenKey[] = [
  'dashboard',
  'executive_analytics',
  'priorities_alerts',
  'decision_center',
  'draft',
  'approvals_center',
  'finance_hub',
  'edi_monitoring',
  'erp_integration',
  'workflow_diagrams',
  'unposted',
  'identification_ie',
  'identification_uk',
  'identification_efs',
  'new_query',
  'query_followup',
  'query_search',
  'new_request',
  'request_followup',
  'reports_500',
  'documents_vault',
  'audit_trail',
  'suppliers',
  'companies',
  'responsible',
  'teams',
  'charge_types',
  'query_types',
  'statuses',
  'sql_config',
  'admin',
];

const ALL_VIEW_KEYS: ViewPermissionKey[] = [
  'ticket_cards',
  'table_grid',
  'seven_views',
  'pdf_split',
  'export_excel',
  'export_pdf',
  'help_showcase',
];

function createDefaultBrandConfig(): BrandConfig {
  return {
    groupName: 'FinLedger Corporate Group',
    groupLogoUrl: '',
    companyName: 'FinLedger Freight & Trade Finance',
    tagline: 'Global Air, Maritime & Land Freight Invoice Control Center',
    logoUrl: '',
    airImageUrl: '/src/assets/images/transport_air_1796332397342.jpg',
    maritimeImageUrl: '/src/assets/images/transport_maritime_1796332396571.jpg',
    terreImageUrl: '/src/assets/images/transport_terre_1796332397609.jpg',
  };
}

function createDefaultFieldSchemas(): FieldSchemaRule[] {
  return [
    { id: 'fs-1', sheet: 'Draft (tblDraft)', fieldName: 'Company', dataType: 'Chart / Lookup', maxDigitsOrLimit: 'tblCompanies', exigible: true, visibleTo: 'All Draft Users' },
    { id: 'fs-2', sheet: 'Draft (tblDraft)', fieldName: 'Supplier', dataType: 'Chart / Lookup', maxDigitsOrLimit: 'tblSuppliers', exigible: true, visibleTo: 'All Draft Users' },
    { id: 'fs-3', sheet: 'Draft (tblDraft)', fieldName: 'N invoice/credit', dataType: 'Text', maxDigitsOrLimit: 'Max 32 chars', exigible: true, visibleTo: 'All Draft Users' },
    { id: 'fs-4', sheet: 'Draft (tblDraft)', fieldName: 'RefAZ', dataType: 'Text', maxDigitsOrLimit: 'Unique · 20 chars', exigible: true, visibleTo: 'All Draft Users' },
    { id: 'fs-5', sheet: 'Draft (tblDraft)', fieldName: 'Lien direct (PDF)', dataType: 'Text', maxDigitsOrLimit: 'Max 20 MB PDF', exigible: true, visibleTo: 'All Draft Users' },
    { id: 'fs-6', sheet: 'NEW QUERY', fieldName: 'ID query', dataType: 'Text', maxDigitsOrLimit: 'Auto YYMMDD0001 (10 digits)', exigible: true, visibleTo: 'All Query Users' },
    { id: 'fs-7', sheet: 'NEW QUERY', fieldName: 'Company / Team / Resp.', dataType: 'Chart / Lookup', maxDigitsOrLimit: 'Cascading Lookup', exigible: true, visibleTo: 'All Query Users' },
    { id: 'fs-8', sheet: 'NEW QUERY', fieldName: 'Number invoices/query', dataType: 'Number / Amount', maxDigitsOrLimit: '1 to 20 lines', exigible: true, visibleTo: 'All Query Users' },
    { id: 'fs-9', sheet: 'NEW QUERY', fieldName: 'N invoice', dataType: 'Text', maxDigitsOrLimit: 'Max 30 chars', exigible: true, visibleTo: 'All Query Users' },
    { id: 'fs-10', sheet: 'NEW QUERY', fieldName: 'Date invoice', dataType: 'Date', maxDigitsOrLimit: 'YYYY-MM-DD <= Today', exigible: true, visibleTo: 'All Query Users' },
    { id: 'fs-11', sheet: 'NEW QUERY', fieldName: 'Amount', dataType: 'Number / Amount', maxDigitsOrLimit: '2 decimals · Max 9,999,999.99', exigible: true, visibleTo: 'All Query Users' },
    { id: 'fs-12', sheet: 'NEW QUERY', fieldName: 'Difference amount', dataType: 'Number / Amount', maxDigitsOrLimit: '2 decimals · Max Amount', exigible: true, visibleTo: 'All Query Users' },
    { id: 'fs-13', sheet: 'NEW QUERY', fieldName: 'Job number', dataType: 'Text', maxDigitsOrLimit: 'Max 24 chars', exigible: true, visibleTo: 'All Query Users' },
    { id: 'fs-14', sheet: 'NEW QUERY', fieldName: 'Type query / Type charge', dataType: 'Chart / Lookup', maxDigitsOrLimit: 'tblQueryTypes / tblChargeTypes', exigible: true, visibleTo: 'All Query Users' },
    { id: 'fs-15', sheet: 'NEW QUERY', fieldName: 'Comment', dataType: 'Text', maxDigitsOrLimit: 'Min 25 chars (Detailed Audit Text)', exigible: true, visibleTo: 'All Query Users' },
    { id: 'fs-16', sheet: 'QUERY FOLLOW-UP', fieldName: 'Statut', dataType: 'Chart / Lookup', maxDigitsOrLimit: 'tblStatuts (Editable)', exigible: true, visibleTo: 'Follow-up & Admin' },
    { id: 'fs-17', sheet: 'Identification (IE/UK/EFS)', fieldName: 'SQL Cols 1-6 (OurRef..Name)', dataType: 'Text', maxDigitsOrLimit: 'Read-only Locked', exigible: true, visibleTo: 'Identification Users' },
    { id: 'fs-18', sheet: 'Identification (IE/UK/EFS)', fieldName: 'Cols 7-14 (QueryN..push3)', dataType: 'Chart / Lookup', maxDigitsOrLimit: 'Max 40 chars', exigible: false, visibleTo: 'Identification Users' },
    { id: 'fs-19', sheet: 'Admin SLA Rules', fieldName: 'Query & Draft SLA Days', dataType: 'Number / Amount', maxDigitsOrLimit: '1 to 365 days', exigible: true, visibleTo: 'Admin Only' },
    { id: 'fs-20', sheet: 'NEW REQUEST', fieldName: 'Comment', dataType: 'Text', maxDigitsOrLimit: 'Min 25 chars (Detailed Audit Text)', exigible: true, visibleTo: 'All Request Users' },
  ];
}

interface StoredUser extends UserAccount {
  passwordHash: string; // salt:hash via scrypt
  standaloneSalt?: string;
  standaloneHash?: string; // sha256(salt:password) for 1-file HTML verification
}

interface AuthStore {
  users: StoredUser[];
}

interface AuthedRequest extends Request {
  user?: UserAccount;
}

function ensureDirectories() {
  if (!fs.existsSync(DATA_DIR)) fs.mkdirSync(DATA_DIR, { recursive: true });
  if (!fs.existsSync(PDF_DIR)) fs.mkdirSync(PDF_DIR, { recursive: true });
  if (!fs.existsSync(BASKET_DIR)) fs.mkdirSync(BASKET_DIR, { recursive: true });
  if (!fs.existsSync(BRAND_DIR)) fs.mkdirSync(BRAND_DIR, { recursive: true });
}

function computeStandaloneVerifier(password: string): { salt: string; hash: string } {
  const salt = crypto.randomBytes(16).toString('hex');
  const hash = crypto.createHash('sha256').update(`${salt}:${password}`).digest('hex');
  return { salt, hash };
}

function hashPassword(password: string): string {
  const salt = crypto.randomBytes(16).toString('hex');
  const derived = crypto.scryptSync(password, salt, 64).toString('hex');
  return `${salt}:${derived}`;
}

function verifyPassword(password: string, storedHash: string): boolean {
  const parts = storedHash.split(':');
  if (parts.length !== 2) return false;
  const [salt, keyHex] = parts;
  const keyBuf = Buffer.from(keyHex, 'hex');
  const derived = crypto.scryptSync(password, salt, 64);
  if (keyBuf.length !== derived.length) return false;
  return crypto.timingSafeEqual(keyBuf, derived);
}

function signToken(userId: string): string {
  const exp = Date.now() + SESSION_TTL_MS;
  const payload = Buffer.from(JSON.stringify({ uid: userId, exp })).toString('base64url');
  const sig = crypto.createHmac('sha256', SESSION_SECRET).update(payload).digest('base64url');
  return `${payload}.${sig}`;
}

function verifyToken(token: string): { uid: string; exp: number } | null {
  const parts = token.split('.');
  if (parts.length !== 2) return null;
  const [payload, sig] = parts;
  const expectedSig = crypto.createHmac('sha256', SESSION_SECRET).update(payload).digest('base64url');
  const sigBuf = Buffer.from(sig);
  const expectedBuf = Buffer.from(expectedSig);
  if (sigBuf.length !== expectedBuf.length || !crypto.timingSafeEqual(sigBuf, expectedBuf)) {
    return null;
  }
  try {
    const parsed = JSON.parse(Buffer.from(payload, 'base64url').toString('utf8')) as { uid: string; exp: number };
    if (!parsed.uid || typeof parsed.exp !== 'number' || parsed.exp < Date.now()) {
      return null;
    }
    return parsed;
  } catch {
    return null;
  }
}

function readAuthStore(): AuthStore {
  ensureDirectories();
  if (!fs.existsSync(AUTH_FILE)) {
    return { users: [] };
  }
  try {
    const raw = fs.readFileSync(AUTH_FILE, 'utf8');
    const parsed = JSON.parse(raw) as AuthStore;
    return Array.isArray(parsed.users) ? parsed : { users: [] };
  } catch {
    return { users: [] };
  }
}

function writeAuthStore(store: AuthStore) {
  ensureDirectories();
  fs.writeFileSync(AUTH_FILE, JSON.stringify(store, null, 2), 'utf8');
}

function toPublicUser(u: StoredUser): UserAccount {
  return {
    id: u.id,
    username: u.username,
    displayName: u.displayName,
    email: u.email,
    role: u.role,
    permissions: u.permissions,
    viewPermissions:
      u.role === 'admin'
        ? ALL_VIEW_KEYS
        : Array.isArray(u.viewPermissions) && u.viewPermissions.length > 0
          ? u.viewPermissions
          : ALL_VIEW_KEYS,
    active: u.active,
    createdAt: u.createdAt,
  };
}

function createInitialWorkbook(): WorkbookData {
  return {
    companies: [
      { id: 'cmp-1', company: 'BBL', codeAzyra: 'BBL-IE' },
      { id: 'cmp-2', company: 'BBL/1', codeAzyra: 'BBL-UK' },
      { id: 'cmp-3', company: 'EFS', codeAzyra: 'EFS-EU' },
    ],
    teams: [
      { id: 'tm-1', company: 'BBL', codeAzyra: 'AP-IE' },
      { id: 'tm-2', company: 'BBL/1', codeAzyra: 'AP-UK' },
      { id: 'tm-3', company: 'EFS', codeAzyra: 'AP-EFS' },
      { id: 'tm-4', company: 'BBL', codeAzyra: 'CUSTOMS-IE' },
    ],
    responsible: [
      { id: 'rsp-1', team: 'AP-IE', responsible: 'Claire Brennan', email: 'c.brennan@finledger.local' },
      { id: 'rsp-2', team: 'AP-IE', responsible: 'Liam OConnor', email: 'l.oconnor@finledger.local' },
      { id: 'rsp-3', team: 'AP-UK', responsible: 'Hannah Bennett', email: 'h.bennett@finledger.local' },
      { id: 'rsp-4', team: 'AP-EFS', responsible: 'Karim Mansour', email: 'k.mansour@finledger.local' },
      { id: 'rsp-5', team: 'CUSTOMS-IE', responsible: 'Niamh Doyle', email: 'n.doyle@finledger.local' },
    ],
    suppliers: [
      { id: 'sup-1', company: 'BBL', supplierName: 'Atlantic Freight Logistics Ltd', email: 'billing@atlanticfreight.ie', codeAzyra: 'SUP-AFL01' },
      { id: 'sup-2', company: 'BBL', supplierName: 'Dublin Port Terminal Services', email: 'ar@dublinport.ie', codeAzyra: 'SUP-DPT02' },
      { id: 'sup-3', company: 'BBL/1', supplierName: 'Thames Maritime Haulage PLC', email: 'accounts@thamesmaritime.co.uk', codeAzyra: 'SUP-TMH03' },
      { id: 'sup-4', company: 'BBL/1', supplierName: 'Midlands Customs Brokerage', email: 'invoices@midlandscustoms.co.uk', codeAzyra: 'SUP-MCB04' },
      { id: 'sup-5', company: 'EFS', supplierName: 'EuroTrans Express GmbH', email: 'buchhaltung@eurotrans.de', codeAzyra: 'SUP-ETE05' },
      { id: 'sup-6', company: 'EFS', supplierName: 'Rotterdam Container Depot BV', email: 'finance@rcd-bv.nl', codeAzyra: 'SUP-RCD06' },
    ],
    chargeTypes: [
      { id: 'chg-1', typeCharge: 'Ocean Freight', typeDisperancy: 'Rate Overcharge' },
      { id: 'chg-2', typeCharge: 'Customs Clearance', typeDisperancy: 'Missing Tariff Backup' },
      { id: 'chg-3', typeCharge: 'Demurrage & Detention', typeDisperancy: 'Unapproved Storage Days' },
      { id: 'chg-4', typeCharge: 'Fuel Surcharge (BAF)', typeDisperancy: 'Index Mismatch' },
      { id: 'chg-5', typeCharge: 'Port Handling (THC)', typeDisperancy: 'Duplicate Billing' },
    ],
    queryTypes: [
      { id: 'qt-1', concern: 'Pricing', typeQuery: 'Rate Discrepancy' },
      { id: 'qt-2', concern: 'Operations', typeQuery: 'Missing POD / Job Ref' },
      { id: 'qt-3', concern: 'Accounting', typeQuery: 'Duplicate Invoice' },
      { id: 'qt-4', concern: 'Compliance', typeQuery: 'Incorrect VAT / Entity' },
      { id: 'qt-5', concern: 'Commercial', typeQuery: 'Credit Note Requested' },
      { id: 'qt-6', concern: 'Ops', typeQuery: 'Invoice' },
    ],
    statuses: [
      { id: 'st-1', typeStatut: 'New', requireComment: true, minCommentChars: 25, requireRefAz: false },
      { id: 'st-2', typeStatut: 'Under Follow-up', requireComment: true, minCommentChars: 25, requireRefAz: false },
      { id: 'st-3', typeStatut: 'Supplier Contacted', requireComment: true, minCommentChars: 25, requireRefAz: false },
      { id: 'st-4', typeStatut: 'Credit Note Received', requireComment: true, minCommentChars: 25, requireRefAz: false },
      { id: 'st-5', typeStatut: 'Escalated', requireComment: true, minCommentChars: 25, requireRefAz: false },
      { id: 'st-6', typeStatut: 'Closed', requireComment: true, minCommentChars: 25, requireRefAz: false },
      { id: 'st-7', typeStatut: 'Drafted', requireComment: true, minCommentChars: 25, requireRefAz: true },
    ],
    drafts: generate60SampleRecords().drafts,
    unposted: [],
    identificationIE: [],
    identificationUK: [],
    identificationEFS: [],
    queries: generate60SampleRecords().queries,
    requests: generate60SampleRecords().requests,
    detailSQL: {
      username: 'sa_readonly',
      passwordSet: false,
      dbName: 'AzyraProdDB',
      serverName: 'SQL-FIN-01\\PROD',
      driver: 'ODBC Driver 13 for SQL Server',
    },
    slaSettings: {
      queryWarningDays: 5,
      queryCriticalDays: 10,
      draftWarningDays: 3,
      draftCriticalDays: 7,
    },
    brandConfig: createDefaultBrandConfig(),
    fieldSchemas: createDefaultFieldSchemas(),
    scenarioMatrix: createDefaultScenarioMatrix(),
    ediTransactions: createInitialEdiTransactions(),
    decisions: createInitialDecisions(),
    behaviorSettings: {
      newItemPosition: 'start',
      postAddTargetScreen: 'stay',
    },
    querySeqCounter: generate60SampleRecords().querySeqCounter,
    requestSeqCounter: generate60SampleRecords().requestSeqCounter,
    sqlStagingSource: generate60SampleRecords().sqlStagingSource,
  };
}

function readWorkbook(): WorkbookData {
  ensureDirectories();
  if (!fs.existsSync(WORKBOOK_FILE)) {
    const initial = createInitialWorkbook();
    fs.writeFileSync(WORKBOOK_FILE, JSON.stringify(initial, null, 2), 'utf8');
    return initial;
  }
  try {
    const raw = fs.readFileSync(WORKBOOK_FILE, 'utf8');
    const parsed = JSON.parse(raw) as WorkbookData;
    let changed = false;

    if (!parsed.slaSettings) {
      parsed.slaSettings = {
        queryWarningDays: 5,
        queryCriticalDays: 10,
        draftWarningDays: 3,
        draftCriticalDays: 7,
      };
      changed = true;
    }

    if (!parsed.brandConfig) {
      parsed.brandConfig = createDefaultBrandConfig();
      changed = true;
    } else {
      if (parsed.brandConfig.groupName === undefined) {
        parsed.brandConfig.groupName = 'FinLedger Corporate Group';
        changed = true;
      }
      if (parsed.brandConfig.groupLogoUrl === undefined) {
        parsed.brandConfig.groupLogoUrl = '';
        changed = true;
      }
    }

    if (!Array.isArray(parsed.fieldSchemas) || parsed.fieldSchemas.length === 0) {
      parsed.fieldSchemas = createDefaultFieldSchemas();
      changed = true;
    } else {
      const fs15 = parsed.fieldSchemas.find((f) => f.id === 'fs-15');
      if (
        fs15 &&
        (fs15.maxDigitsOrLimit === 'Max 250 chars' ||
          fs15.maxDigitsOrLimit === 'Min 18 words (Detailed Audit Text)')
      ) {
        fs15.maxDigitsOrLimit = 'Min 25 chars (Detailed Audit Text)';
        fs15.exigible = true;
        changed = true;
      }
      const fs20 = parsed.fieldSchemas.find((f) => f.id === 'fs-20');
      if (!fs20) {
        parsed.fieldSchemas.push({
          id: 'fs-20',
          sheet: 'NEW REQUEST',
          fieldName: 'Comment',
          dataType: 'Text',
          maxDigitsOrLimit: 'Min 25 chars (Detailed Audit Text)',
          exigible: true,
          visibleTo: 'All Request Users',
        });
        changed = true;
      } else if (fs20.maxDigitsOrLimit === 'Min 18 words (Detailed Audit Text)') {
        fs20.maxDigitsOrLimit = 'Min 25 chars (Detailed Audit Text)';
        changed = true;
      }
    }

    if (!parsed.behaviorSettings) {
      parsed.behaviorSettings = {
        newItemPosition: 'start',
        postAddTargetScreen: 'stay',
      };
      changed = true;
    }

    // Auto-upgrade small initial seed (<=2 drafts & <=3 queries) to the 60 realistic examples
    if ((parsed.drafts?.length || 0) <= 2 && (parsed.queries?.length || 0) <= 3) {
      const seeded = generate60SampleRecords();
      parsed.drafts = seeded.drafts;
      parsed.queries = seeded.queries;
      parsed.requests = seeded.requests;
      parsed.sqlStagingSource = seeded.sqlStagingSource;
      parsed.querySeqCounter = Math.max(parsed.querySeqCounter || 0, seeded.querySeqCounter);
      parsed.requestSeqCounter = Math.max(parsed.requestSeqCounter || 0, seeded.requestSeqCounter);
      changed = true;
    }

    if (!Array.isArray(parsed.requests)) {
      const seeded = generate60SampleRecords();
      parsed.requests = seeded.requests;
      parsed.requestSeqCounter = Math.max(parsed.requestSeqCounter || 0, seeded.requestSeqCounter);
      changed = true;
    }

    if (
      Array.isArray(parsed.queryTypes) &&
      !parsed.queryTypes.some((qt) => String(qt.typeQuery || '').toLowerCase() === 'invoice')
    ) {
      parsed.queryTypes.push({ id: 'qt-6', concern: 'Ops', typeQuery: 'Invoice' });
      changed = true;
    }
    if (
      Array.isArray(parsed.statuses) &&
      !parsed.statuses.some((st) => String(st.typeStatut || '').toLowerCase() === 'drafted')
    ) {
      parsed.statuses.push({
        id: 'st-7',
        typeStatut: 'Drafted',
        requireComment: true,
        minCommentChars: 25,
        requireRefAz: true,
      });
      changed = true;
    }

    parsed.drafts = (parsed.drafts || []).map((d) => {
      let rowChanged = false;
      let next = d;
      if (!next.statut) {
        next = { ...next, statut: 'New' };
        rowChanged = true;
      }
      if (!Array.isArray(next.statusHistory) || next.statusHistory.length === 0) {
        next = {
          ...next,
          statusHistory: [
            {
              id: `sh-drf-${next.id}`,
              fromStatus: 'Created',
              toStatus: next.statut || 'New',
              changedAt: (next.createdAt || new Date().toISOString()).slice(0, 19).replace('T', ' '),
              changedBy: next.createdBy || 'System',
              note: `Draft pre-posting registered (${next.refAZ})`,
            },
          ],
        };
        rowChanged = true;
      }
      if (!next.pdfFileName) {
        next = {
          ...next,
          pdfFileName: formatDraftPdfFileName({
            company: next.company,
            supplier: next.supplier,
            createdAt: next.createdAt,
            refAZ: next.refAZ,
            invoiceCreditNo: next.invoiceCreditNo,
          }),
        };
        rowChanged = true;
      }
      if (rowChanged) changed = true;
      return next;
    });

    parsed.requests = (parsed.requests || []).map((r) => {
      let rowChanged = false;
      let next = r;
      if (next.comment === undefined) {
        next = { ...next, comment: '' };
        rowChanged = true;
      }
      if (!Array.isArray(next.statusHistory) || next.statusHistory.length === 0) {
        next = {
          ...next,
          statusHistory: [
            {
              id: `sh-req-${next.id}`,
              fromStatus: 'Created',
              toStatus: next.statut || 'New',
              changedAt: next.dateHourRequest || new Date().toISOString().slice(0, 19).replace('T', ' '),
              changedBy: next.createdBy || next.responsable || 'System',
              note: `Initial request registration (${next.nInvoice})`,
            },
          ],
        };
        rowChanged = true;
      }
      if (!next.pdfFileName) {
        next = {
          ...next,
          pdfFileName: formatRequestPdfFileName({
            company: next.company,
            supplier: next.supplier,
            dateInvoice: next.dateInvoice,
            jobNumber: next.jobNumber,
            idRequest: next.idRequest,
            amount: next.amount,
          }),
        };
        rowChanged = true;
      }
      if (rowChanged) changed = true;
      return next;
    });

    parsed.queries = (parsed.queries || []).map((q) => {
      let rowChanged = false;
      let next = q;
      if (next.comment === undefined) {
        next = { ...next, comment: '' };
        rowChanged = true;
      }
      if (!Array.isArray(next.statusHistory) || next.statusHistory.length === 0) {
        next = {
          ...next,
          statusHistory: [
            {
              id: `sh-init-${next.id}`,
              fromStatus: 'Created',
              toStatus: next.statut || 'New',
              changedAt: next.dateHourQuery || new Date().toISOString().slice(0, 19).replace('T', ' '),
              changedBy: next.createdBy || next.responsable || 'System',
              note: 'Initial registration',
            },
          ],
        };
        rowChanged = true;
      }
      if (!next.pdfFileName) {
        next = {
          ...next,
          pdfFileName: formatQueryPdfFileName({
            company: next.company,
            supplier: next.supplier,
            dateInvoice: next.dateInvoice,
            jobNumber: next.jobNumber,
            idQuery: next.idQuery,
            amount: next.amount,
          }),
        };
        rowChanged = true;
      }
      if (rowChanged) changed = true;
      return next;
    });

    if (!Array.isArray(parsed.scenarioMatrix) || parsed.scenarioMatrix.length === 0) {
      parsed.scenarioMatrix = createDefaultScenarioMatrix();
      changed = true;
    }

    if (!Array.isArray(parsed.ediTransactions) || parsed.ediTransactions.length === 0) {
      parsed.ediTransactions = createInitialEdiTransactions();
      changed = true;
    }

    if (!Array.isArray(parsed.decisions) || parsed.decisions.length === 0) {
      parsed.decisions = createInitialDecisions();
      changed = true;
    }

    if (!Array.isArray(parsed.savedSnapshots) || parsed.savedSnapshots.length === 0) {
      const baseSnap = createInitialSnapshot({
        drafts: parsed.drafts || [],
        queries: parsed.queries || [],
        requests: parsed.requests || [],
        unposted: parsed.unposted || [],
        identificationIE: parsed.identificationIE || [],
        identificationUK: parsed.identificationUK || [],
        identificationEFS: parsed.identificationEFS || [],
        querySeqCounter: parsed.querySeqCounter || 0,
        requestSeqCounter: parsed.requestSeqCounter || 0,
      });
      parsed.savedSnapshots = [baseSnap];
      parsed.activeSnapshotId = baseSnap.id;
      changed = true;
    }

    if (changed) {
      fs.writeFileSync(WORKBOOK_FILE, JSON.stringify(parsed, null, 2), 'utf8');
    }
    return parsed;
  } catch {
    const initial = createInitialWorkbook();
    fs.writeFileSync(WORKBOOK_FILE, JSON.stringify(initial, null, 2), 'utf8');
    return initial;
  }
}

function writeWorkbook(data: WorkbookData) {
  ensureDirectories();
  fs.writeFileSync(WORKBOOK_FILE, JSON.stringify(data, null, 2), 'utf8');
}

function saveSqlSecret(password: string) {
  ensureDirectories();
  fs.writeFileSync(SQL_SECRET_FILE, JSON.stringify({ updatedAt: new Date().toISOString(), hasSecret: Boolean(password), passwordHashLength: password.length }), 'utf8');
}

function safeText(v: unknown): string {
  if (v === null || v === undefined) return '';
  return String(v);
}

// Implements exact ExtractUnpostedALL3 logic from VBA spec
function runExtractUnpostedAll3(wb: WorkbookData, incomingRows?: UnpostedRecord[], sourceMode = 'Staging SQL TransactionHeaders'): ExtractionSummary {
  const sourceRows = incomingRows && incomingRows.length > 0 ? incomingRows : wb.sqlStagingSource;

  const dictIE = new Set(wb.identificationIE.map((r) => safeText(r.OurReference).trim().toLowerCase()).filter(Boolean));
  const dictUK = new Set(wb.identificationUK.map((r) => safeText(r.OurReference).trim().toLowerCase()).filter(Boolean));
  const dictEFS = new Set(wb.identificationEFS.map((r) => safeText(r.OurReference).trim().toLowerCase()).filter(Boolean));

  // Clear previous Unposted data and reload all records from SQL source
  const freshUnposted: UnpostedRecord[] = [];
  let addedIE = 0;
  let addedUK = 0;
  let addedEFS = 0;
  let skippedExisting = 0;
  let skippedCompany = 0;
  let skippedLedger = 0;
  let skippedDescription = 0;
  let skippedName = 0;
  let skippedEmptyReference = 0;

  for (let i = 0; i < sourceRows.length; i++) {
    const row = sourceRows[i];
    const normalizedRow: UnpostedRecord = {
      id: row.id || `unp-${Date.now()}-${i}`,
      Ledger: safeText(row.Ledger),
      TransactionDescription: safeText(row.TransactionDescription),
      TheirReference: safeText(row.TheirReference),
      Queried: safeText(row.Queried),
      Name: safeText(row.Name),
      AccountNumberSource: safeText(row.AccountNumberSource),
      CreatedDate: safeText(row.CreatedDate),
      Date: safeText(row.Date),
      CompanyCode: safeText(row.CompanyCode),
      OurReference: safeText(row.OurReference),
    };

    // Always export all records to Unposted table
    freshUnposted.push(normalizedRow);

    // Condition 1: Ledger must contain Purchase
    if (!normalizedRow.Ledger.toLowerCase().includes('purchase')) {
      skippedLedger++;
      continue;
    }

    // Condition 2: Description must contain Invoice or Credit Note
    const descLower = normalizedRow.TransactionDescription.toLowerCase();
    if (!descLower.includes('invoice') && !descLower.includes('credit note')) {
      skippedDescription++;
      continue;
    }

    // Condition 3: Name must not be empty
    if (normalizedRow.Name.trim().length === 0) {
      skippedName++;
      continue;
    }

    // Condition 4: OurReference must not be empty
    const refTrimmed = normalizedRow.OurReference.trim();
    if (refTrimmed.length === 0) {
      skippedEmptyReference++;
      continue;
    }

    const refKey = refTrimmed.toLowerCase();
    const codeUpper = normalizedRow.CompanyCode.trim().toUpperCase();

    const makeIdentificationRow = (): IdentificationRecord => ({
      id: `id-${Date.now()}-${Math.random().toString(36).slice(2, 7)}`,
      OurReference: normalizedRow.OurReference,
      TheirReference: normalizedRow.TheirReference,
      Date: normalizedRow.Date,
      CreatedDate: normalizedRow.CreatedDate,
      CompanyCode: normalizedRow.CompanyCode,
      Name: normalizedRow.Name,
      QueryN: '',
      Responsable: '',
      JobNumber: '',
      TypeQuery: '',
      Statut: '',
      push1: '',
      push2: '',
      push3: '',
    });

    if (codeUpper === 'BBL') {
      if (dictIE.has(refKey)) {
        skippedExisting++;
      } else {
        dictIE.add(refKey);
        wb.identificationIE.push(makeIdentificationRow());
        addedIE++;
      }
    } else if (codeUpper === 'BBL/1') {
      if (dictUK.has(refKey)) {
        skippedExisting++;
      } else {
        dictUK.add(refKey);
        wb.identificationUK.push(makeIdentificationRow());
        addedUK++;
      }
    } else if (codeUpper === 'EFS') {
      if (dictEFS.has(refKey)) {
        skippedExisting++;
      } else {
        dictEFS.add(refKey);
        wb.identificationEFS.push(makeIdentificationRow());
        addedEFS++;
      }
    } else {
      skippedCompany++;
    }
  }

  wb.unposted = freshUnposted;
  const summary: ExtractionSummary = {
    totalExtracted: freshUnposted.length,
    addedIE,
    addedUK,
    addedEFS,
    skippedExisting,
    skippedCompany,
    skippedLedger,
    skippedDescription,
    skippedName,
    skippedEmptyReference,
    extractedAt: new Date().toISOString(),
    sourceMode,
  };
  wb.detailSQL.lastExtractAt = summary.extractedAt;
  wb.detailSQL.lastExtractSummary = summary;
  return summary;
}

function hasPermission(user: UserAccount, key: ScreenKey): boolean {
  return user.role === 'admin' || user.permissions.includes(key);
}

function requireAuth(req: AuthedRequest, res: Response, next: NextFunction) {
  const header = req.headers.authorization;
  if (!header || !header.startsWith('Bearer ')) {
    res.status(401).json({ error: 'Authentication required.' });
    return;
  }
  const token = header.slice('Bearer '.length).trim();
  const payload = verifyToken(token);
  if (!payload) {
    res.status(401).json({ error: 'Session expired or invalid.' });
    return;
  }

  if (payload.uid === 'env-admin' && process.env.ADMIN_PASSCODE) {
    req.user = {
      id: 'env-admin',
      username: 'admin',
      displayName: 'System Administrator',
      email: 'admin@finledger.local',
      role: 'admin',
      permissions: ALL_SCREEN_KEYS,
      viewPermissions: ALL_VIEW_KEYS,
      active: true,
      createdAt: new Date().toISOString(),
    };
    next();
    return;
  }

  const store = readAuthStore();
  const found = store.users.find((u) => u.id === payload.uid && u.active);
  if (!found) {
    res.status(401).json({ error: 'Account inactive or not found.' });
    return;
  }
  req.user = toPublicUser(found);
  next();
}

function requirePermission(key: ScreenKey) {
  return (req: AuthedRequest, res: Response, next: NextFunction) => {
    if (!req.user || !hasPermission(req.user, key)) {
      res.status(403).json({ error: 'Permission denied for this module.' });
      return;
    }
    next();
  };
}

function requireAdmin(req: AuthedRequest, res: Response, next: NextFunction) {
  if (!req.user || req.user.role !== 'admin') {
    res.status(403).json({ error: 'Administrator privileges required.' });
    return;
  }
  next();
}

function filterWorkbookForUser(wb: WorkbookData, user: UserAccount): WorkbookData {
  const isAdm = user.role === 'admin';
  const can = (k: ScreenKey) => isAdm || user.permissions.includes(k);
  const needsMasterLookups =
    can('draft') ||
    can('new_query') ||
    can('query_followup') ||
    can('query_search') ||
    can('new_request') ||
    can('request_followup') ||
    can('dashboard');

  return {
    drafts: can('draft') || can('dashboard') ? wb.drafts : [],
    unposted: can('unposted') ? wb.unposted : [],
    identificationIE: can('identification_ie') || can('dashboard') ? wb.identificationIE : [],
    identificationUK: can('identification_uk') || can('dashboard') ? wb.identificationUK : [],
    identificationEFS: can('identification_efs') || can('dashboard') ? wb.identificationEFS : [],
    queries: can('query_followup') || can('query_search') || can('dashboard') || can('new_query') ? wb.queries : [],
    requests: can('request_followup') || can('new_request') || can('dashboard') || can('query_search') ? (wb.requests || []) : [],
    responsible: can('responsible') || needsMasterLookups ? wb.responsible : [],
    suppliers: can('suppliers') || needsMasterLookups ? wb.suppliers : [],
    companies: can('companies') || needsMasterLookups ? wb.companies : [],
    teams: can('teams') || needsMasterLookups ? wb.teams : [],
    chargeTypes: can('charge_types') || needsMasterLookups ? wb.chargeTypes : [],
    queryTypes: can('query_types') || needsMasterLookups ? wb.queryTypes : [],
    statuses: can('statuses') || needsMasterLookups ? wb.statuses : [],
    detailSQL: can('sql_config') || can('unposted')
      ? wb.detailSQL
      : { username: '', passwordSet: false, dbName: '', serverName: '', driver: '' },
    slaSettings: wb.slaSettings,
    brandConfig: wb.brandConfig,
    fieldSchemas: wb.fieldSchemas,
    scenarioMatrix: wb.scenarioMatrix || createDefaultScenarioMatrix(),
    savedSnapshots: wb.savedSnapshots || [],
    activeSnapshotId: wb.activeSnapshotId,
    ediTransactions: wb.ediTransactions || [],
    decisions: wb.decisions || [],
    basketFiles: wb.basketFiles || [],
    sqlPresets: wb.sqlPresets || [],
    behaviorSettings: wb.behaviorSettings || { newItemPosition: 'start', postAddTargetScreen: 'stay' },
    querySeqCounter: wb.querySeqCounter,
    requestSeqCounter: wb.requestSeqCounter || 0,
    sqlStagingSource: can('sql_config') || can('unposted') ? wb.sqlStagingSource : [],
  };
}

function renamePdfInStore(currentPdfId: string | undefined, targetFileName: string): { pdfId?: string; pdfFileName: string } {
  const safeTarget = path.basename(targetFileName).replace(/[^a-zA-Z0-9._-]/g, '_');
  const finalBase = safeTarget.toLowerCase().endsWith('.pdf') ? safeTarget : `${safeTarget}.pdf`;
  if (!currentPdfId) return { pdfId: undefined, pdfFileName: finalBase };
  const rawCurrent = path.basename(currentPdfId);
  if (rawCurrent.includes('..') || !/^[a-zA-Z0-9._-]+\.pdf$/.test(rawCurrent)) {
    return { pdfId: currentPdfId, pdfFileName: finalBase };
  }
  const srcPath = path.resolve(PDF_DIR, rawCurrent);
  if (!srcPath.startsWith(PDF_DIR + path.sep) || !fs.existsSync(srcPath)) {
    return { pdfId: currentPdfId, pdfFileName: finalBase };
  }
  let candidate = finalBase;
  let counter = 2;
  while (candidate !== rawCurrent && fs.existsSync(path.resolve(PDF_DIR, candidate))) {
    candidate = finalBase.replace(/\.pdf$/i, `-${counter}.pdf`);
    counter++;
  }
  const destPath = path.resolve(PDF_DIR, candidate);
  if (!destPath.startsWith(PDF_DIR + path.sep)) {
    return { pdfId: currentPdfId, pdfFileName: finalBase };
  }
  if (srcPath !== destPath) {
    fs.renameSync(srcPath, destPath);
  }
  return { pdfId: candidate, pdfFileName: candidate };
}

function formatShortAammjjId(seq: number): string {
  const now = new Date();
  const yy = String(now.getFullYear()).slice(-2);
  const mm = String(now.getMonth() + 1).padStart(2, '0');
  const dd = String(now.getDate()).padStart(2, '0');
  const seqStr = String(seq).padStart(4, '0');
  return `${yy}${mm}${dd}${seqStr}`;
}

function generateQueryId(seq: number): string {
  return formatShortAammjjId(seq);
}

function generateRequestId(seq: number): string {
  return formatShortAammjjId(seq);
}

function formatDateTime(d: Date): string {
  const yyyy = d.getFullYear();
  const mm = String(d.getMonth() + 1).padStart(2, '0');
  const dd = String(d.getDate()).padStart(2, '0');
  const hh = String(d.getHours()).padStart(2, '0');
  const min = String(d.getMinutes()).padStart(2, '0');
  const ss = String(d.getSeconds()).padStart(2, '0');
  return `${yyyy}-${mm}-${dd} ${hh}:${min}:${ss}`;
}

interface ServerDossierLine {
  id: string;
  refId: string;
  dateHour: string;
  company: string;
  supplier: string;
  team: string;
  responsable: string;
  nInvoice: string;
  dateInvoice: string;
  amount: number;
  differenceAmount: number;
  categoryType: string;
  jobNumber: string;
  comment: string;
  statut: string;
  createdBy?: string;
  pdfId?: string;
  pdfFileName: string;
  statusHistory?: StatusHistoryEntry[];
}

async function tryEmbedServerBrandLogo(
  pdfDoc: PDFDocument,
  logoUrl?: string
): Promise<Awaited<ReturnType<PDFDocument['embedPng']>> | null> {
  const src = String(logoUrl || '').trim();
  if (!src) return null;
  try {
    let bytes: Buffer | null = null;
    if (src.startsWith('/api/brand-assets/')) {
      const file = path.basename(src.slice('/api/brand-assets/'.length));
      if (file && !file.includes('..') && /^[a-zA-Z0-9._-]+$/.test(file)) {
        const resolved = path.resolve(BRAND_DIR, file);
        if (resolved.startsWith(BRAND_DIR + path.sep) && fs.existsSync(resolved)) {
          bytes = fs.readFileSync(resolved);
        }
      }
    } else if (src.startsWith('data:image/')) {
      const b64 = src.split(',')[1];
      if (b64) bytes = Buffer.from(b64, 'base64');
    }
    if (!bytes || bytes.length < 8) return null;
    if (bytes[0] === 0x89 && bytes[1] === 0x50 && bytes[2] === 0x4e && bytes[3] === 0x47) {
      return await pdfDoc.embedPng(bytes);
    }
    if (bytes[0] === 0xff && bytes[1] === 0xd8) {
      return await pdfDoc.embedJpg(bytes);
    }
    return null;
  } catch {
    return null;
  }
}

async function buildNewspaperDossierPdfBuffer(params: {
  wb: WorkbookData;
  dossierTitle: string;
  refLabel: string;
  refValue: string;
  lines: ServerDossierLine[];
}): Promise<Buffer> {
  const { wb, dossierTitle, refLabel, refValue, lines } = params;
  const head = lines[0];
  const toAscii = (v: string) =>
    String(v ?? '')
      .replace(/\u2014|\u2013/g, '-')
      .replace(/\u2192/g, '->')
      .replace(/\u2265/g, '>=')
      .normalize('NFD')
      .replace(/[\u0300-\u036f]/g, '')
      .replace(/[^\x20-\x7e]/g, ' ');

  const wrapLines = (text: string, maxLen = 46): string[] => {
    const clean = toAscii(text || '-');
    const words = clean.split(/\s+/).filter(Boolean);
    const out: string[] = [];
    let cur = '';
    for (const w of words) {
      if ((cur ? cur + ' ' + w : w).length > maxLen) {
        if (cur) out.push(cur);
        cur = w.slice(0, maxLen);
      } else {
        cur = cur ? cur + ' ' + w : w;
      }
    }
    if (cur) out.push(cur);
    return out.length ? out : ['-'];
  };

  const pdfDoc = await PDFDocument.create();
  const fontReg = await pdfDoc.embedFont(StandardFonts.Helvetica);
  const fontBold = await pdfDoc.embedFont(StandardFonts.HelveticaBold);

  const brand = wb.brandConfig;
  const companyDisplay = brand?.companyName || head.company || 'FinLedger Freight & Trade Finance';
  const groupDisplay = brand?.groupName || 'FinLedger Corporate Group';
  const embeddedLogo = await tryEmbedServerBrandLogo(pdfDoc, brand?.logoUrl || brand?.groupLogoUrl);

  const history = collectSortedHistory(
    lines.map((l) => ({
      id: l.id,
      statut: l.statut,
      dateHour: l.dateHour,
      responsable: l.responsable,
      createdBy: l.createdBy,
      refLabel: l.nInvoice,
      statusHistory: l.statusHistory,
    }))
  );
  const lifecycle = analyzeTicketLifecycle({
    refId: refValue,
    dateEntered: head.dateHour,
    responsable: head.responsable,
    team: head.team,
    currentStatus: head.statut,
    invoiceNos: lines.map((l) => l.nInvoice),
    jobNumbers: lines.map((l) => l.jobNumber),
    history,
    workbook: wb,
  });

  const pageW = 595.28;
  const pageH = 841.89;
  const ink = rgb(0.06, 0.08, 0.11);
  const inkMuted = rgb(0.36, 0.39, 0.44);
  const newsCream = rgb(0.973, 0.965, 0.941);
  const newsAlt = rgb(0.955, 0.945, 0.918);
  const accentRed = rgb(0.68, 0.11, 0.11);
  const accentBlue = rgb(0.11, 0.24, 0.56);

  let page = pdfDoc.addPage([pageW, pageH]);
  let y = pageH - 26;
  const ensureSpace = (needed: number) => {
    if (y - needed < 40) {
      page = pdfDoc.addPage([pageW, pageH]);
      y = pageH - 36;
    }
  };

  // Masthead
  const mastH = 54;
  page.drawRectangle({
    x: 28,
    y: y - mastH,
    width: pageW - 56,
    height: mastH,
    color: newsCream,
    borderColor: ink,
    borderWidth: 1.5,
  });
  page.drawLine({ start: { x: 28, y: y - 3 }, end: { x: pageW - 28, y: y - 3 }, thickness: 0.8, color: ink });
  page.drawLine({ start: { x: 28, y: y - mastH + 3 }, end: { x: pageW - 28, y: y - mastH + 3 }, thickness: 0.8, color: ink });

  if (embeddedLogo) {
    const scaled = embeddedLogo.scaleToFit(42, 40);
    page.drawImage(embeddedLogo, {
      x: 36,
      y: y - 47 + (40 - scaled.height) / 2,
      width: scaled.width,
      height: scaled.height,
    });
  } else {
    page.drawRectangle({ x: 36, y: y - 46, width: 38, height: 38, color: ink });
    const initials =
      toAscii(companyDisplay)
        .split(/\s+/)
        .map((w) => w[0])
        .filter(Boolean)
        .slice(0, 2)
        .join('')
        .toUpperCase() || 'FL';
    page.drawText(initials, { x: 44, y: y - 32, size: 13, font: fontBold, color: rgb(1, 1, 1) });
  }

  page.drawText(toAscii(companyDisplay).toUpperCase().slice(0, 48), { x: 84, y: y - 20, size: 11, font: fontBold, color: ink });
  page.drawText(`${toAscii(groupDisplay).slice(0, 42)}  |  ${toAscii(dossierTitle)}`, {
    x: 84,
    y: y - 34,
    size: 8,
    font: fontReg,
    color: inkMuted,
  });
  page.drawText(`EDITION: ${new Date().toISOString().slice(0, 16).replace('T', ' ')} UTC`, {
    x: pageW - 182,
    y: y - 20,
    size: 7.5,
    font: fontBold,
    color: ink,
  });
  page.drawText(`COMPANY CODE: ${toAscii(head.company)}`, {
    x: pageW - 182,
    y: y - 34,
    size: 8,
    font: fontBold,
    color: accentBlue,
  });
  y -= mastH + 14;

  // Large Bold Headline Ticket ID + Supplier
  page.drawText(`${toAscii(refLabel)}: ${toAscii(refValue)}`, { x: 28, y, size: 20, font: fontBold, color: ink });
  y -= 17;
  page.drawText(
    `SUPPLIER: ${toAscii(head.supplier).slice(0, 62)}   |   STATUS: ${toAscii(head.statut).toUpperCase()}`,
    { x: 28, y, size: 10.5, font: fontBold, color: accentBlue }
  );
  y -= 8;
  page.drawLine({ start: { x: 28, y }, end: { x: pageW - 28, y }, thickness: 2, color: ink });
  page.drawLine({ start: { x: 28, y: y - 2.5 }, end: { x: pageW - 28, y: y - 2.5 }, thickness: 0.7, color: ink });
  y -= 16;

  // Section 1: 2-Column Editorial Lead
  const totalAmount = lines.reduce((a, b) => a + (Number(b.amount) || 0), 0);
  const totalDiff = lines.reduce((a, b) => a + (Number(b.differenceAmount) || 0), 0);
  const combinedComments =
    Array.from(new Set(lines.map((l) => l.comment).filter(Boolean))).join(' | ') ||
    'No comment recorded.';
  const commentLines = wrapLines(combinedComments, 46);
  const pushSummary =
    lifecycle.linkedIdentifications.length > 0
      ? lifecycle.linkedIdentifications
          .map((p) => `${p.entity}: P1=${p.push1} | P2=${p.push2} | P3=${p.push3}`)
          .join(' ; ')
      : lifecycle.pushNotes.length > 0
        ? lifecycle.pushNotes.map((p) => `${p.changedAt.slice(0, 10)} (${p.toStatus})`).join(' ; ')
        : 'No ERP push recorded';
  const pushLines = wrapLines(pushSummary, 40);
  const leadBoxH = Math.max(92 + commentLines.length * 10.5, 112 + pushLines.length * 10.5, 138);

  ensureSpace(leadBoxH + 24);
  page.drawText('1. IDENTIFICATION DOSSIER, FINANCIALS & LIFECYCLE ANALYSIS', {
    x: 28,
    y,
    size: 9.5,
    font: fontBold,
    color: ink,
  });
  y -= 10;
  page.drawRectangle({
    x: 28,
    y: y - leadBoxH,
    width: pageW - 56,
    height: leadBoxH,
    color: newsCream,
    borderColor: ink,
    borderWidth: 1,
  });
  page.drawLine({ start: { x: 312, y }, end: { x: 312, y: y - leadBoxH }, thickness: 0.8, color: ink });

  let ly = y - 14;
  const drawLeftRow = (label: string, val: string) => {
    page.drawText(toAscii(label).toUpperCase(), { x: 36, y: ly, size: 7, font: fontBold, color: inkMuted });
    page.drawText(toAscii(val).slice(0, 44), { x: 112, y: ly, size: 8.5, font: fontBold, color: ink });
    ly -= 14;
  };
  drawLeftRow('Company / Team', `${head.company} / ${head.team}`);
  drawLeftRow('Coordinator', head.responsable);
  drawLeftRow('Date Entered', lifecycle.dateEntered);
  drawLeftRow('Documents', `${lines.length} doc(s) · Cat: ${head.categoryType}`);
  drawLeftRow('Job / Ref', head.jobNumber);
  page.drawText('AUDIT COMMENT:', { x: 36, y: ly, size: 7, font: fontBold, color: inkMuted });
  ly -= 11;
  for (const cl of commentLines) {
    page.drawText(cl, { x: 36, y: ly, size: 8, font: fontReg, color: ink });
    ly -= 10.5;
  }

  let ry = y - 14;
  const drawRightRow = (label: string, val: string, isAlert = false) => {
    page.drawText(toAscii(label).toUpperCase(), { x: 322, y: ry, size: 7, font: fontBold, color: inkMuted });
    page.drawText(toAscii(val).slice(0, 32), {
      x: 422,
      y: ry,
      size: 8.5,
      font: fontBold,
      color: isAlert ? accentRed : ink,
    });
    ry -= 14;
  };
  drawRightRow('Billed Amount', totalAmount.toFixed(2));
  drawRightRow('Variance Amount', totalDiff.toFixed(2), totalDiff > 0);
  drawRightRow('Total Elapsed', lifecycle.totalElapsedLabel);
  drawRightRow('1st Action Latency', lifecycle.firstActionLatencyLabel);
  drawRightRow('Current Stage Age', lifecycle.currentStageAgeLabel);
  drawRightRow('Status Changes', `${lifecycle.transitionCount} step(s)`);
  page.drawText('PUSH DATES & FOLLOW-UP:', { x: 322, y: ry, size: 7, font: fontBold, color: inkMuted });
  ry -= 11;
  for (const pl of pushLines) {
    page.drawText(pl, { x: 322, y: ry, size: 7.8, font: fontReg, color: accentBlue });
    ry -= 10.5;
  }
  y -= leadBoxH + 16;

  // Section 2: Chronological Status Audit Trail
  ensureSpace(58);
  page.drawText(`2. CHRONOLOGICAL STATUS AUDIT TRAIL (${lifecycle.timelineRows.length} TRANSITIONS)`, {
    x: 28,
    y,
    size: 9.5,
    font: fontBold,
    color: ink,
  });
  y -= 14;
  page.drawRectangle({ x: 28, y: y - 16, width: pageW - 56, height: 16, color: ink });
  page.drawText('Date Entered / Changed', { x: 34, y: y - 11, size: 7.5, font: fontBold, color: rgb(1, 1, 1) });
  page.drawText('Status Transition', { x: 146, y: y - 11, size: 7.5, font: fontBold, color: rgb(1, 1, 1) });
  page.drawText('Authorized User', { x: 334, y: y - 11, size: 7.5, font: fontBold, color: rgb(1, 1, 1) });
  page.drawText('Elapsed', { x: 452, y: y - 11, size: 7.5, font: fontBold, color: rgb(1, 1, 1) });
  page.drawText('Cumul.', { x: 512, y: y - 11, size: 7.5, font: fontBold, color: rgb(1, 1, 1) });
  y -= 18;

  for (let i = 0; i < lifecycle.timelineRows.length; i++) {
    const h = lifecycle.timelineRows[i];
    ensureSpace(22);
    if (i % 2 === 1) {
      page.drawRectangle({ x: 28, y: y - 14, width: pageW - 56, height: 16, color: newsAlt });
    }
    page.drawText(toAscii(h.changedAt.replace('T', ' ').slice(0, 19)), { x: 34, y: y - 10, size: 7.5, font: fontReg, color: ink });
    page.drawText(toAscii(`${h.fromStatus} -> ${h.toStatus}`).slice(0, 34), { x: 146, y: y - 10, size: 7.8, font: fontBold, color: ink });
    page.drawText(toAscii(h.changedBy || 'System').slice(0, 22), { x: 334, y: y - 10, size: 7.5, font: fontReg, color: ink });
    page.drawText(toAscii(h.stageElapsedLabel), { x: 452, y: y - 10, size: 7.5, font: fontBold, color: accentBlue });
    page.drawText(toAscii(h.cumulativeElapsedLabel), { x: 512, y: y - 10, size: 7.5, font: fontReg, color: inkMuted });
    y -= 16;
  }
  y -= 14;

  // Section 3: Attached Source Documents + Merge Binary PDFs at Bottom
  ensureSpace(64);
  page.drawText(`3. ATTACHED SOURCE DOCUMENTS (${lines.length})`, { x: 28, y, size: 9.5, font: fontBold, color: ink });
  y -= 14;
  page.drawRectangle({ x: 28, y: y - 16, width: pageW - 56, height: 16, color: ink });
  page.drawText('Invoice / Ref', { x: 34, y: y - 11, size: 7.5, font: fontBold, color: rgb(1, 1, 1) });
  page.drawText('Date', { x: 110, y: y - 11, size: 7.5, font: fontBold, color: rgb(1, 1, 1) });
  page.drawText('Job / RefAZ', { x: 170, y: y - 11, size: 7.5, font: fontBold, color: rgb(1, 1, 1) });
  page.drawText('Amount / Diff', { x: 245, y: y - 11, size: 7.5, font: fontBold, color: rgb(1, 1, 1) });
  page.drawText('Archived PDF Reference', { x: 335, y: y - 11, size: 7.5, font: fontBold, color: rgb(1, 1, 1) });
  y -= 18;

  for (const row of lines) {
    ensureSpace(22);
    page.drawText(toAscii(row.nInvoice), { x: 34, y: y - 10, size: 8, font: fontBold, color: ink });
    page.drawText(toAscii(row.dateInvoice), { x: 110, y: y - 10, size: 8, font: fontReg, color: ink });
    page.drawText(toAscii(row.jobNumber), { x: 170, y: y - 10, size: 8, font: fontReg, color: ink });
    page.drawText(`${row.amount.toFixed(2)} / ${row.differenceAmount.toFixed(2)}`, {
      x: 245,
      y: y - 10,
      size: 8,
      font: fontBold,
      color: accentRed,
    });
    page.drawText(toAscii(row.pdfFileName).slice(0, 44), { x: 335, y: y - 10, size: 7.5, font: fontReg, color: accentBlue });
    y -= 16;
  }

  const seenIds = new Set<string>();
  for (let i = 0; i < lines.length; i++) {
    const l = lines[i];
    const divPage = pdfDoc.addPage([pageW, pageH]);
    divPage.drawRectangle({ x: 28, y: pageH - 110, width: pageW - 56, height: 82, color: newsAlt, borderColor: accentBlue, borderWidth: 1 });
    divPage.drawText(toAscii(`ATTACHMENT #${i + 1} OF ${lines.length} - ${l.nInvoice || l.refId}`), { x: 40, y: pageH - 52, size: 12, font: fontBold, color: ink });
    divPage.drawText(toAscii(`Supplier: ${l.supplier} | Company: ${l.company} | Amount: ${l.amount.toFixed(2)} | Diff: ${l.differenceAmount.toFixed(2)}`), { x: 40, y: pageH - 72, size: 8.5, font: fontReg, color: inkMuted });
    divPage.drawText(toAscii(`File Reference: ${l.pdfFileName || 'No PDF uploaded'}`), { x: 40, y: pageH - 90, size: 8, font: fontBold, color: accentBlue });

    let mergedThis = false;
    if (l.pdfId && !seenIds.has(l.pdfId)) {
      seenIds.add(l.pdfId);
      const rawPdf = path.basename(l.pdfId);
      if (!rawPdf.includes('..') && /^[a-zA-Z0-9._-]+\.pdf$/i.test(rawPdf)) {
        const fullPath = path.resolve(PDF_DIR, rawPdf);
        if (fullPath.startsWith(PDF_DIR + path.sep) && fs.existsSync(fullPath)) {
          try {
            const srcPdf = await PDFDocument.load(fs.readFileSync(fullPath));
            const copied = await pdfDoc.copyPages(srcPdf, srcPdf.getPageIndices());
            copied.forEach((p) => pdfDoc.addPage(p));
            mergedThis = true;
          } catch {
            // Ignore non-mergeable attachment
          }
        }
      }
    }
    if (!mergedThis) {
      divPage.drawText(
        l.pdfId && seenIds.has(l.pdfId)
          ? 'Note: Attached PDF already included above in this merged dossier.'
          : 'Note: Live PDF binary not yet uploaded - metadata reference sheet included in sequence.',
        { x: 40, y: pageH - 132, size: 9, font: fontReg, color: inkMuted }
      );
      if (l.comment) {
        const cLines = wrapLines(l.comment, 76);
        let cy = pageH - 156;
        divPage.drawText('AUDIT COMMENT:', { x: 40, y: cy, size: 8, font: fontBold, color: ink });
        cy -= 14;
        for (const cl of cLines) {
          divPage.drawText(cl, { x: 40, y: cy, size: 8.5, font: fontReg, color: ink });
          cy -= 12;
        }
      }
    }
  }

  return Buffer.from(await pdfDoc.save());
}

const CRC_TABLE = (() => {
  const tbl = new Uint32Array(256);
  for (let i = 0; i < 256; i++) {
    let c = i;
    for (let j = 0; j < 8; j++) {
      c = (c & 1) ? (0xedb88320 ^ (c >>> 1)) : (c >>> 1);
    }
    tbl[i] = c >>> 0;
  }
  return tbl;
})();

function crc32(buf: Buffer): number {
  let c = 0xffffffff;
  for (let i = 0; i < buf.length; i++) {
    c = CRC_TABLE[(c ^ buf[i]) & 0xff] ^ (c >>> 8);
  }
  return (c ^ 0xffffffff) >>> 0;
}

function createZipArchive(entries: { zipPath: string; content: Buffer; mtime?: Date }[]): Buffer {
  const localParts: Buffer[] = [];
  const centralParts: Buffer[] = [];
  let offset = 0;

  const toDosDateTime = (d: Date): { dosTime: number; dosDate: number } => {
    const year = Math.max(1980, d.getFullYear());
    const month = d.getMonth() + 1;
    const day = d.getDate();
    const hours = d.getHours();
    const mins = d.getMinutes();
    const secs = Math.floor(d.getSeconds() / 2);
    const dosTime = ((hours & 0x1f) << 11) | ((mins & 0x3f) << 5) | (secs & 0x1f);
    const dosDate = (((year - 1980) & 0x7f) << 9) | ((month & 0x0f) << 5) | (day & 0x1f);
    return { dosTime, dosDate };
  };

  for (const entry of entries) {
    const nameBuf = Buffer.from(entry.zipPath, 'utf8');
    const crc = crc32(entry.content);
    const compressed = zlib.deflateRawSync(entry.content);
    const { dosTime, dosDate } = toDosDateTime(entry.mtime || new Date());

    const localHeader = Buffer.alloc(30 + nameBuf.length);
    localHeader.writeUInt32LE(0x04034b50, 0);
    localHeader.writeUInt16LE(20, 4);
    localHeader.writeUInt16LE(0, 6);
    localHeader.writeUInt16LE(8, 8); // deflate
    localHeader.writeUInt16LE(dosTime, 10);
    localHeader.writeUInt16LE(dosDate, 12);
    localHeader.writeUInt32LE(crc, 14);
    localHeader.writeUInt32LE(compressed.length, 18);
    localHeader.writeUInt32LE(entry.content.length, 22);
    localHeader.writeUInt16LE(nameBuf.length, 26);
    localHeader.writeUInt16LE(0, 28);
    nameBuf.copy(localHeader, 30);

    localParts.push(localHeader, compressed);

    const centralHeader = Buffer.alloc(46 + nameBuf.length);
    centralHeader.writeUInt32LE(0x02014b50, 0);
    centralHeader.writeUInt16LE(20, 4);
    centralHeader.writeUInt16LE(20, 6);
    centralHeader.writeUInt16LE(0, 8);
    centralHeader.writeUInt16LE(8, 10);
    centralHeader.writeUInt16LE(dosTime, 12);
    centralHeader.writeUInt16LE(dosDate, 14);
    centralHeader.writeUInt32LE(crc, 16);
    centralHeader.writeUInt32LE(compressed.length, 20);
    centralHeader.writeUInt32LE(entry.content.length, 24);
    centralHeader.writeUInt16LE(nameBuf.length, 28);
    centralHeader.writeUInt16LE(0, 30);
    centralHeader.writeUInt16LE(0, 32);
    centralHeader.writeUInt16LE(0, 34);
    centralHeader.writeUInt16LE(0, 36);
    centralHeader.writeUInt32LE(0, 38);
    centralHeader.writeUInt32LE(offset, 42);
    nameBuf.copy(centralHeader, 46);

    centralParts.push(centralHeader);
    offset += localHeader.length + compressed.length;
  }

  const centralDirBuf = Buffer.concat(centralParts);
  const endRecord = Buffer.alloc(22);
  endRecord.writeUInt32LE(0x06054b50, 0);
  endRecord.writeUInt16LE(0, 4);
  endRecord.writeUInt16LE(0, 6);
  endRecord.writeUInt16LE(entries.length, 8);
  endRecord.writeUInt16LE(entries.length, 10);
  endRecord.writeUInt32LE(centralDirBuf.length, 12);
  endRecord.writeUInt32LE(offset, 16);
  endRecord.writeUInt16LE(0, 20);

  return Buffer.concat([...localParts, centralDirBuf, endRecord]);
}

async function startServer() {
  ensureDirectories();
  const app = express();
  app.use(express.json({ limit: '25mb' }));

  // Explicit Origin allowlist CORS (for static GitHub Pages -> FinLedger server sync; never wildcard '*')
  const corsOrigins = (process.env.CORS_ALLOWED_ORIGINS || '')
    .split(',')
    .map((s) => s.trim())
    .filter(Boolean);
  if (corsOrigins.length > 0) {
    app.use((req, res, next) => {
      const origin = req.headers.origin;
      if (origin && corsOrigins.includes(origin)) {
        res.setHeader('Access-Control-Allow-Origin', origin);
        res.setHeader('Vary', 'Origin');
        res.setHeader('Access-Control-Allow-Headers', 'Content-Type, Authorization');
        res.setHeader('Access-Control-Allow-Methods', 'GET, POST, PUT, PATCH, DELETE, OPTIONS');
      }
      if (req.method === 'OPTIONS') {
        res.status(204).end();
        return;
      }
      next();
    });
  }

  // --- Auth Status & First-Run Bootstrap ---
  app.get('/api/auth/status', (_req, res) => {
    const store = readAuthStore();
    const envPasscode = (process.env.ADMIN_PASSCODE || '').trim();
    const hasAdmin = store.users.some((u) => u.role === 'admin' && u.active);
    res.json({
      needsBootstrap: !envPasscode && !hasAdmin,
      hasEnvPasscode: Boolean(envPasscode),
      maxUsers: MAX_AUTHORIZED_USERS,
      userCount: store.users.length,
    });
  });

  app.post('/api/auth/bootstrap', (req, res) => {
    const envPasscode = (process.env.ADMIN_PASSCODE || '').trim();
    const store = readAuthStore();
    const hasAdmin = store.users.some((u) => u.role === 'admin' && u.active);
    if (envPasscode || hasAdmin) {
      res.status(403).json({ error: 'Administrator account already configured.' });
      return;
    }

    const username = safeText(req.body?.username).trim() || 'admin';
    const displayName = safeText(req.body?.displayName).trim() || 'Finance Administrator';
    const email = safeText(req.body?.email).trim() || 'admin@finledger.local';
    const password = safeText(req.body?.password);

    if (password.length < 6) {
      res.status(400).json({ error: 'Password must be at least 6 characters.' });
      return;
    }

    const verifier = computeStandaloneVerifier(password);
    const adminUser: StoredUser = {
      id: `usr-${crypto.randomUUID()}`,
      username,
      displayName,
      email,
      role: 'admin',
      permissions: ALL_SCREEN_KEYS,
      viewPermissions: ALL_VIEW_KEYS,
      active: true,
      createdAt: new Date().toISOString(),
      passwordHash: hashPassword(password),
      standaloneSalt: verifier.salt,
      standaloneHash: verifier.hash,
    };

    store.users.push(adminUser);
    writeAuthStore(store);

    const token = signToken(adminUser.id);
    res.json({ token, user: toPublicUser(adminUser) });
  });

  app.post('/api/auth/login', (req, res) => {
    const username = safeText(req.body?.username).trim();
    const password = safeText(req.body?.password);

    if (!username || !password) {
      res.status(400).json({ error: 'Username and password are required.' });
      return;
    }

    const envPasscode = (process.env.ADMIN_PASSCODE || '').trim();
    if (envPasscode && username.toLowerCase() === 'admin') {
      const a = Buffer.from(password);
      const b = Buffer.from(envPasscode);
      if (a.length === b.length && crypto.timingSafeEqual(a, b)) {
        const user: UserAccount = {
          id: 'env-admin',
          username: 'admin',
          displayName: 'System Administrator',
          email: 'admin@finledger.local',
          role: 'admin',
          permissions: ALL_SCREEN_KEYS,
          viewPermissions: ALL_VIEW_KEYS,
          active: true,
          createdAt: new Date().toISOString(),
        };
        res.json({ token: signToken('env-admin'), user });
        return;
      }
    }

    const store = readAuthStore();
    const found = store.users.find((u) => u.username.toLowerCase() === username.toLowerCase() && u.active);
    if (!found || !verifyPassword(password, found.passwordHash)) {
      res.status(401).json({ error: 'Invalid credentials.' });
      return;
    }

    if (!found.standaloneSalt || !found.standaloneHash) {
      const verifier = computeStandaloneVerifier(password);
      found.standaloneSalt = verifier.salt;
      found.standaloneHash = verifier.hash;
      writeAuthStore(store);
    }

    res.json({ token: signToken(found.id), user: toPublicUser(found) });
  });

  app.get('/api/auth/me', requireAuth, (req: AuthedRequest, res) => {
    res.json({ user: req.user });
  });

  // --- Admin User & Permission Management (Max 5 Authorized Users) ---
  app.get('/api/users', requireAuth, requireAdmin, (_req, res) => {
    const store = readAuthStore();
    res.json({ users: store.users.map(toPublicUser), maxUsers: MAX_AUTHORIZED_USERS });
  });

  app.get('/api/admin/standalone-users', requireAuth, requireAdmin, (_req, res) => {
    const store = readAuthStore();
    const list = store.users
      .filter((u) => u.standaloneSalt && u.standaloneHash)
      .slice(0, MAX_AUTHORIZED_USERS)
      .map((u) => ({
        id: u.id,
        username: u.username,
        displayName: u.displayName,
        email: u.email,
        role: u.role,
        permissions: u.role === 'admin' ? ALL_SCREEN_KEYS : u.permissions,
        viewPermissions: u.role === 'admin' ? ALL_VIEW_KEYS : u.viewPermissions || ALL_VIEW_KEYS,
        salt: u.standaloneSalt!,
        hash: u.standaloneHash!,
        active: u.active,
      }));
    res.json({ users: list, maxUsers: MAX_AUTHORIZED_USERS });
  });

  app.post('/api/users', requireAuth, requireAdmin, (req, res) => {
    const username = safeText(req.body?.username).trim();
    const displayName = safeText(req.body?.displayName).trim();
    const email = safeText(req.body?.email).trim();
    const password = safeText(req.body?.password);
    const role = (req.body?.role as UserRole) || 'operator';
    const permissions: ScreenKey[] = Array.isArray(req.body?.permissions)
      ? (req.body.permissions as ScreenKey[]).filter((p) => ALL_SCREEN_KEYS.includes(p))
      : ['dashboard', 'draft', 'query_search'];
    const viewPermissions: ViewPermissionKey[] = Array.isArray(req.body?.viewPermissions)
      ? (req.body.viewPermissions as ViewPermissionKey[]).filter((v) => ALL_VIEW_KEYS.includes(v))
      : ALL_VIEW_KEYS;

    if (!username || !displayName || password.length < 6) {
      res.status(400).json({ error: 'Username, display name, and password (min 6 chars) are required.' });
      return;
    }

    const store = readAuthStore();
    if (store.users.length >= MAX_AUTHORIZED_USERS) {
      res.status(400).json({
        error: `Maximum of ${MAX_AUTHORIZED_USERS} authorized users reached. Edit or remove an existing user before adding another.`,
      });
      return;
    }
    if (store.users.some((u) => u.username.toLowerCase() === username.toLowerCase())) {
      res.status(409).json({ error: 'Username already exists.' });
      return;
    }

    const verifier = computeStandaloneVerifier(password);
    const newUser: StoredUser = {
      id: `usr-${crypto.randomUUID()}`,
      username,
      displayName,
      email,
      role,
      permissions: role === 'admin' ? ALL_SCREEN_KEYS : permissions,
      viewPermissions: role === 'admin' ? ALL_VIEW_KEYS : viewPermissions,
      active: true,
      createdAt: new Date().toISOString(),
      passwordHash: hashPassword(password),
      standaloneSalt: verifier.salt,
      standaloneHash: verifier.hash,
    };

    store.users.push(newUser);
    writeAuthStore(store);
    res.status(201).json({ user: toPublicUser(newUser) });
  });

  app.put('/api/users/:id', requireAuth, requireAdmin, (req, res) => {
    const store = readAuthStore();
    const idx = store.users.findIndex((u) => u.id === req.params.id);
    if (idx === -1) {
      res.status(404).json({ error: 'User not found.' });
      return;
    }

    const existing = store.users[idx];
    const role = (req.body?.role as UserRole) || existing.role;
    const nextUsername = safeText(req.body?.username).trim() || existing.username;
    if (
      nextUsername.toLowerCase() !== existing.username.toLowerCase() &&
      store.users.some((u) => u.id !== existing.id && u.username.toLowerCase() === nextUsername.toLowerCase())
    ) {
      res.status(409).json({ error: 'Username already taken by another user.' });
      return;
    }

    const permissions = Array.isArray(req.body?.permissions)
      ? (req.body.permissions as ScreenKey[]).filter((p) => ALL_SCREEN_KEYS.includes(p))
      : existing.permissions;
    const viewPermissions = Array.isArray(req.body?.viewPermissions)
      ? (req.body.viewPermissions as ViewPermissionKey[]).filter((v) => ALL_VIEW_KEYS.includes(v))
      : existing.viewPermissions || ALL_VIEW_KEYS;

    const newPwd = typeof req.body?.password === 'string' ? req.body.password.trim() : '';
    const newVerifier = newPwd.length >= 6 ? computeStandaloneVerifier(newPwd) : null;

    const updated: StoredUser = {
      ...existing,
      username: nextUsername,
      displayName: safeText(req.body?.displayName).trim() || existing.displayName,
      email: typeof req.body?.email === 'string' ? req.body.email.trim() : existing.email,
      role,
      permissions: role === 'admin' ? ALL_SCREEN_KEYS : permissions,
      viewPermissions: role === 'admin' ? ALL_VIEW_KEYS : viewPermissions,
      active: typeof req.body?.active === 'boolean' ? req.body.active : existing.active,
      passwordHash: newPwd.length >= 6 ? hashPassword(newPwd) : existing.passwordHash,
      standaloneSalt: newVerifier ? newVerifier.salt : existing.standaloneSalt,
      standaloneHash: newVerifier ? newVerifier.hash : existing.standaloneHash,
    };

    store.users[idx] = updated;
    writeAuthStore(store);
    res.json({ user: toPublicUser(updated) });
  });

  app.delete('/api/users/:id', requireAuth, requireAdmin, (req: AuthedRequest, res) => {
    if (req.user?.id === req.params.id) {
      res.status(400).json({ error: 'Cannot delete your own active session account.' });
      return;
    }
    const store = readAuthStore();
    const nextUsers = store.users.filter((u) => u.id !== req.params.id);
    if (nextUsers.length === store.users.length) {
      res.status(404).json({ error: 'User not found.' });
      return;
    }
    store.users = nextUsers;
    writeAuthStore(store);
    res.json({ ok: true });
  });

  // --- Workbook State Retrieval ---
  app.get('/api/workbook', requireAuth, (req: AuthedRequest, res) => {
    const wb = readWorkbook();
    res.json({ workbook: filterWorkbookForUser(wb, req.user!) });
  });

  // --- Document Basket (Multi-file PDF / Excel / Supporting Files Staging) ---
  const classifyBasketFile = (fileName: string, mimeType: string): 'pdf' | 'excel' | 'other' => {
    const lower = fileName.toLowerCase();
    const m = mimeType.toLowerCase();
    if (lower.endsWith('.pdf') || m === 'application/pdf') return 'pdf';
    if (
      lower.endsWith('.xlsx') ||
      lower.endsWith('.xls') ||
      lower.endsWith('.csv') ||
      m.includes('spreadsheet') ||
      m.includes('excel') ||
      m === 'text/csv'
    ) {
      return 'excel';
    }
    return 'other';
  };

  const ALLOWED_BASKET_EXTS = new Set([
    '.pdf',
    '.xlsx',
    '.xls',
    '.csv',
    '.txt',
    '.doc',
    '.docx',
    '.png',
    '.jpg',
    '.jpeg',
  ]);

  app.get('/api/basket', requireAuth, (_req: AuthedRequest, res) => {
    const wb = readWorkbook();
    res.json({ basketFiles: wb.basketFiles || [] });
  });

  // --- AI Invoice Extraction Agent (Gemini Interactions API, server-side only) ---
  app.post('/api/ai/extract-invoice', requireAuth, async (req: AuthedRequest, res) => {
    const apiKey = process.env.GEMINI_API_KEY;
    if (!apiKey) {
      res.status(503).json({
        error: 'GEMINI_API_KEY is not configured on the server. Add it in your environment settings to enable AI invoice extraction.',
      });
      return;
    }

    const basketId = safeText(req.body?.basketId).trim();
    const pdfId = safeText(req.body?.pdfId).trim();
    const reqFileName = path.basename(safeText(req.body?.fileName).trim());
    const reqMime = safeText(req.body?.mimeType).trim();
    const rawBase64 = safeText(req.body?.base64Data);

    let fileBuffer: Buffer | null = null;
    let fileName = reqFileName || 'document';
    let mimeType = reqMime || 'application/octet-stream';

    if (basketId) {
      const wb = readWorkbook();
      const item = (wb.basketFiles || []).find((b) => b.id === basketId);
      if (!item || !item.storagePath) {
        res.status(404).json({ error: 'Basket file not found for AI extraction.' });
        return;
      }
      const safeBase = path.basename(item.storagePath);
      const fullPath = path.resolve(BASKET_DIR, safeBase);
      if (!fullPath.startsWith(BASKET_DIR + path.sep) || !fs.existsSync(fullPath)) {
        res.status(404).json({ error: 'Stored basket file is missing on disk.' });
        return;
      }
      fileBuffer = fs.readFileSync(fullPath);
      fileName = item.fileName || safeBase;
      mimeType = item.fileKind === 'pdf' ? 'application/pdf' : (item.mimeType || 'application/octet-stream');
    } else if (pdfId) {
      const safeBase = path.basename(pdfId);
      const fullPath = path.resolve(PDF_DIR, safeBase);
      if (!fullPath.startsWith(PDF_DIR + path.sep) || !fs.existsSync(fullPath)) {
        res.status(404).json({ error: 'PDF file not found on disk for AI extraction.' });
        return;
      }
      fileBuffer = fs.readFileSync(fullPath);
      fileName = reqFileName || safeBase;
      mimeType = 'application/pdf';
    } else if (rawBase64) {
      const clean = rawBase64.includes(',') ? rawBase64.split(',')[1] : rawBase64;
      fileBuffer = Buffer.from(clean, 'base64');
    } else {
      res.status(400).json({ error: 'Provide basketId, pdfId, or base64Data for AI extraction.' });
      return;
    }

    if (!fileBuffer || fileBuffer.length === 0 || fileBuffer.length > 20 * 1024 * 1024) {
      res.status(400).json({ error: 'File must be between 1 byte and 20 MB.' });
      return;
    }

    const ext = path.extname(fileName).toLowerCase();
    const isPdf = mimeType === 'application/pdf' || ext === '.pdf';
    const isImage = mimeType.startsWith('image/') || ['.png', '.jpg', '.jpeg', '.webp'].includes(ext);
    const isExcel = ['.xlsx', '.xls', '.csv'].includes(ext) || mimeType.includes('spreadsheet') || mimeType.includes('excel') || mimeType === 'text/csv';

    const promptText = `You are a freight-forwarding accounts payable document extraction engine.
Analyze the attached invoice/document ("${fileName}") and extract structured JSON accurately.
Rules:
- invoiceDate must be YYYY-MM-DD if clearly present, otherwise "".
- totalAmount must be a number (0 if not found).
- jobNumbers must list every unique shipment/job/booking/container/AWB/BOL reference found.
- chargeLines must list each distinct charge line (jobNumber, description, typeCharge, amount).
- Never invent values not present in the document; explain uncertainty in confidenceNote.`;

    type InputPart =
      | { type: 'text'; text: string }
      | { type: 'document'; data: string; mime_type: string }
      | { type: 'image'; data: string; mime_type: string };

    const inputParts: InputPart[] = [{ type: 'text', text: promptText }];

    if (isPdf) {
      inputParts.push({
        type: 'document',
        data: fileBuffer.toString('base64'),
        mime_type: 'application/pdf',
      });
    } else if (isImage) {
      const resolvedMime =
        mimeType.startsWith('image/')
          ? mimeType
          : ext === '.png'
            ? 'image/png'
            : ext === '.webp'
              ? 'image/webp'
              : 'image/jpeg';
      inputParts.push({
        type: 'image',
        data: fileBuffer.toString('base64'),
        mime_type: resolvedMime,
      });
    } else if (isExcel) {
      try {
        const workbookParsed = XLSX.read(fileBuffer, { type: 'buffer' });
        const sheetSnippets = workbookParsed.SheetNames.slice(0, 5).map((name) => {
          const sheet = workbookParsed.Sheets[name];
          const csv = XLSX.utils.sheet_to_csv(sheet);
          return `--- SHEET: ${name} ---\n${csv.slice(0, 20000)}`;
        });
        inputParts.push({
          type: 'text',
          text: `Spreadsheet contents:\n${sheetSnippets.join('\n\n')}`,
        });
      } catch (parseErr) {
        res.status(400).json({
          error: `Unable to parse spreadsheet "${fileName}": ${parseErr instanceof Error ? parseErr.message : 'invalid file'}`,
        });
        return;
      }
    } else {
      inputParts.push({
        type: 'text',
        text: `Document text contents:\n${fileBuffer.toString('utf8').slice(0, 30000)}`,
      });
    }

    try {
      const ai = new GoogleGenAI({
        apiKey,
        httpOptions: { headers: { 'User-Agent': 'aistudio-build' } },
      });

      const interaction = await ai.interactions.create({
        model: 'gemini-helium',
        store: false,
        input: inputParts as unknown as string,
        response_format: {
          type: 'text',
          mime_type: 'application/json',
          schema: {
            type: 'object',
            properties: {
              invoiceNumber: { type: 'string' },
              invoiceDate: { type: 'string' },
              totalAmount: { type: 'number' },
              currency: { type: 'string' },
              supplierName: { type: 'string' },
              jobNumbers: { type: 'array', items: { type: 'string' } },
              chargeLines: {
                type: 'array',
                items: {
                  type: 'object',
                  properties: {
                    jobNumber: { type: 'string' },
                    description: { type: 'string' },
                    typeCharge: { type: 'string' },
                    amount: { type: 'number' },
                  },
                  required: ['jobNumber', 'description', 'typeCharge', 'amount'],
                },
              },
              confidenceNote: { type: 'string' },
            },
            required: [
              'invoiceNumber',
              'invoiceDate',
              'totalAmount',
              'currency',
              'supplierName',
              'jobNumbers',
              'chargeLines',
              'confidenceNote',
            ],
          },
        },
      });

      const rawText = interaction.output_text || '';
      if (!rawText) {
        res.status(502).json({ error: 'Gemini returned an empty extraction response.' });
        return;
      }
      const parsed = JSON.parse(rawText);
      res.json({
        fileName,
        extracted: {
          invoiceNumber: safeText(parsed.invoiceNumber).trim(),
          invoiceDate: safeText(parsed.invoiceDate).trim(),
          totalAmount: Number.isFinite(Number(parsed.totalAmount)) ? Number(parsed.totalAmount) : 0,
          currency: safeText(parsed.currency).trim() || 'EUR',
          supplierName: safeText(parsed.supplierName).trim(),
          jobNumbers: Array.isArray(parsed.jobNumbers)
            ? parsed.jobNumbers.map((j: unknown) => safeText(j).trim()).filter(Boolean)
            : [],
          chargeLines: Array.isArray(parsed.chargeLines)
            ? parsed.chargeLines.map((cl: Record<string, unknown>) => ({
                jobNumber: safeText(cl?.jobNumber).trim(),
                description: safeText(cl?.description).trim(),
                typeCharge: safeText(cl?.typeCharge).trim(),
                amount: Number.isFinite(Number(cl?.amount)) ? Number(cl?.amount) : 0,
              }))
            : [],
          confidenceNote: safeText(parsed.confidenceNote).trim(),
        },
      });
    } catch (err) {
      const msg = err instanceof Error ? err.message : 'AI extraction failed.';
      console.error('[AI Extract Error]', msg);
      res.status(502).json({ error: `AI extraction failed: ${msg}` });
    }
  });

  app.post('/api/basket', requireAuth, (req: AuthedRequest, res) => {
    const filesInput = Array.isArray(req.body?.files) ? req.body.files : [];
    if (filesInput.length === 0 || filesInput.length > 50) {
      res.status(400).json({ error: 'Upload between 1 and 50 files per batch.' });
      return;
    }

    ensureDirectories();
    const wb = readWorkbook();
    if (!Array.isArray(wb.basketFiles)) wb.basketFiles = [];

    const defaultCompany = safeText(req.body?.company).trim();
    const defaultSupplier = safeText(req.body?.supplier).trim();
    const created: BasketFileItem[] = [];
    for (let i = 0; i < filesInput.length; i++) {
      const f = filesInput[i];
      const rawName = path.basename(safeText(f?.fileName).trim());
      const mimeType = safeText(f?.mimeType).trim() || 'application/octet-stream';
      const base64Data = safeText(f?.base64Data);
      const itemCompany = safeText(f?.company).trim() || defaultCompany;
      const itemSupplier = safeText(f?.supplier).trim() || defaultSupplier;
      if (!rawName || !base64Data) continue;

      const ext = path.extname(rawName).toLowerCase();
      if (!ALLOWED_BASKET_EXTS.has(ext)) {
        res.status(400).json({
          error: `Unsupported file type "${ext || rawName}". Allowed: PDF, Excel (.xlsx/.xls/.csv), Word, Images, TXT.`,
        });
        return;
      }

      const cleanBase64 = base64Data.includes(',') ? base64Data.split(',')[1] : base64Data;
      const buffer = Buffer.from(cleanBase64, 'base64');
      if (buffer.length === 0 || buffer.length > 20 * 1024 * 1024) {
        res.status(400).json({ error: `File "${rawName}" must be between 1 byte and 20 MB.` });
        return;
      }

      const fileKind = classifyBasketFile(rawName, mimeType);
      if (fileKind === 'pdf' && !buffer.subarray(0, 1024).includes('%PDF-')) {
        res.status(400).json({ error: `File "${rawName}" is not a valid PDF document.` });
        return;
      }

      const id = `bsk-${Date.now()}-${i}-${crypto.randomBytes(3).toString('hex')}`;
      const safeFile = rawName.replace(/[^a-zA-Z0-9._-]/g, '_');
      const storedName = `${id}_${safeFile}`;
      const destPath = path.resolve(BASKET_DIR, storedName);
      if (!destPath.startsWith(BASKET_DIR + path.sep)) {
        res.status(400).json({ error: 'Invalid file destination.' });
        return;
      }
      fs.writeFileSync(destPath, buffer);

      let pdfId: string | undefined;
      if (fileKind === 'pdf') {
        const pdfStoredName = `${id}_${safeFile}`;
        const pdfDest = path.resolve(PDF_DIR, pdfStoredName);
        if (pdfDest.startsWith(PDF_DIR + path.sep)) {
          fs.writeFileSync(pdfDest, buffer);
          pdfId = pdfStoredName;
        }
      }

      const item: BasketFileItem = {
        id,
        fileName: rawName,
        mimeType,
        byteSize: buffer.length,
        uploadedAt: formatDateTime(new Date()),
        uploadedBy: req.user!.displayName,
        fileKind,
        storagePath: storedName,
        pdfId,
        company: itemCompany || undefined,
        supplier: itemSupplier || undefined,
        status: 'pending',
      };
      wb.basketFiles.unshift(item);
      created.push(item);
    }

    writeWorkbook(wb);
    res.status(201).json({ items: created, basketFiles: wb.basketFiles });
  });

  app.get('/api/basket/:id/raw', requireAuth, (req: AuthedRequest, res) => {
    const wb = readWorkbook();
    const item = (wb.basketFiles || []).find((b) => b.id === req.params.id);
    if (!item || !item.storagePath) {
      res.status(404).json({ error: 'Basket file not found.' });
      return;
    }
    const safeBase = path.basename(item.storagePath);
    const fullPath = path.resolve(BASKET_DIR, safeBase);
    if (!fullPath.startsWith(BASKET_DIR + path.sep) || !fs.existsSync(fullPath)) {
      res.status(404).json({ error: 'Stored basket file missing.' });
      return;
    }
    res.setHeader('X-Content-Type-Options', 'nosniff');
    res.setHeader('Content-Type', item.fileKind === 'pdf' ? 'application/pdf' : (item.mimeType || 'application/octet-stream'));
    const safeDisp = item.fileName.replace(/["\r\n]/g, '_');
    res.setHeader('Content-Disposition', `${item.fileKind === 'pdf' ? 'inline' : 'attachment'}; filename="${safeDisp}"`);
    res.sendFile(fullPath);
  });

  app.post('/api/basket/assign', requireAuth, (req: AuthedRequest, res) => {
    const ids = Array.isArray(req.body?.ids) ? req.body.ids.map((x: unknown) => safeText(x)) : [];
    const kindRaw = safeText(req.body?.kind);
    const refVal = safeText(req.body?.ref).trim();
    if (!ids.length || !['Query', 'Draft', 'Request'].includes(kindRaw)) {
      res.status(400).json({ error: 'Valid basket file IDs and assignment kind (Query, Draft, Request) are required.' });
      return;
    }
    const wb = readWorkbook();
    if (!Array.isArray(wb.basketFiles)) wb.basketFiles = [];
    const idSet = new Set(ids);
    const nowLabel = formatDateTime(new Date());
    // Mark identified files as 'assigned' so they disappear from the pending Basket immediately
    // while keeping identification audit stats (who identified & turnaround time) for Executive Analytics.
    wb.basketFiles = wb.basketFiles.map((item) => {
      if (!idSet.has(item.id)) return item;
      if (item.storagePath) {
        const safeBase = path.basename(item.storagePath);
        const fullPath = path.resolve(BASKET_DIR, safeBase);
        if (fullPath.startsWith(BASKET_DIR + path.sep) && fs.existsSync(fullPath)) {
          try { fs.unlinkSync(fullPath); } catch { /* ignore */ }
        }
      }
      return {
        ...item,
        status: 'assigned',
        assignedKind: kindRaw as 'Query' | 'Draft' | 'Request',
        assignedRef: refVal || item.assignedRef,
        identifiedAt: nowLabel,
        identifiedBy: req.user!.displayName,
        storagePath: undefined,
      };
    });
    writeWorkbook(wb);
    res.json({ basketFiles: wb.basketFiles });
  });

  app.post('/api/basket/bulk-delete', requireAuth, (req: AuthedRequest, res) => {
    const ids = Array.isArray(req.body?.ids) ? req.body.ids.map((x: unknown) => safeText(x)).filter(Boolean) : [];
    if (!ids.length) {
      res.status(400).json({ error: 'Select at least one basket file to delete.' });
      return;
    }
    const wb = readWorkbook();
    if (!Array.isArray(wb.basketFiles)) wb.basketFiles = [];
    const idSet = new Set(ids);
    let deletedCount = 0;
    const kept: BasketFileItem[] = [];
    for (const item of wb.basketFiles) {
      if (!idSet.has(item.id)) {
        kept.push(item);
        continue;
      }
      if (req.user!.role !== 'admin' && item.uploadedBy !== req.user!.displayName) {
        kept.push(item);
        continue;
      }
      if (item.storagePath) {
        const safeBase = path.basename(item.storagePath);
        const fullPath = path.resolve(BASKET_DIR, safeBase);
        if (fullPath.startsWith(BASKET_DIR + path.sep) && fs.existsSync(fullPath)) {
          try { fs.unlinkSync(fullPath); } catch { /* ignore */ }
        }
      }
      deletedCount++;
    }
    wb.basketFiles = kept;
    writeWorkbook(wb);
    res.json({ ok: true, deletedCount, basketFiles: wb.basketFiles });
  });

  app.delete('/api/basket/:id', requireAuth, (req: AuthedRequest, res) => {
    const wb = readWorkbook();
    if (!Array.isArray(wb.basketFiles)) wb.basketFiles = [];
    const idx = wb.basketFiles.findIndex((b) => b.id === req.params.id);
    if (idx === -1) {
      res.status(404).json({ error: 'Basket file not found.' });
      return;
    }
    const item = wb.basketFiles[idx];
    if (req.user!.role !== 'admin' && item.uploadedBy !== req.user!.displayName) {
      res.status(403).json({ error: 'Only an Administrator or uploader can remove this basket file.' });
      return;
    }
    if (item.storagePath) {
      const safeBase = path.basename(item.storagePath);
      const fullPath = path.resolve(BASKET_DIR, safeBase);
      if (fullPath.startsWith(BASKET_DIR + path.sep) && fs.existsSync(fullPath)) {
        try { fs.unlinkSync(fullPath); } catch { /* ignore */ }
      }
    }
    wb.basketFiles.splice(idx, 1);
    writeWorkbook(wb);
    res.json({ ok: true, basketFiles: wb.basketFiles });
  });

  // --- DetailSQL Local Schema Extraction Presets ---
  app.get('/api/sql-presets', requireAuth, (_req: AuthedRequest, res) => {
    const wb = readWorkbook();
    res.json({ sqlPresets: wb.sqlPresets || [] });
  });

  app.post('/api/sql-presets', requireAuth, (req: AuthedRequest, res) => {
    const name = safeText(req.body?.name).trim();
    const tableName = safeText(req.body?.tableName).trim();
    const schemaName = safeText(req.body?.schemaName).trim() || 'dbo';
    const columns = Array.isArray(req.body?.columns)
      ? req.body.columns.map((c: unknown) => safeText(c).trim()).filter(Boolean)
      : [];
    const whereClause = safeText(req.body?.whereClause).trim();
    const rowLimit = Number(req.body?.rowLimit) > 0 ? Math.min(100000, Number(req.body.rowLimit)) : 500;
    if (!name || !tableName || columns.length === 0) {
      res.status(400).json({ error: 'Preset name, table name, and at least one column header are required.' });
      return;
    }
    const wb = readWorkbook();
    if (!Array.isArray(wb.sqlPresets)) wb.sqlPresets = [];
    const preset = {
      id: `sqlp-${Date.now()}-${crypto.randomBytes(2).toString('hex')}`,
      name,
      tableName,
      schemaName,
      columns,
      whereClause: whereClause || undefined,
      rowLimit,
      createdAt: formatDateTime(new Date()),
      createdBy: req.user!.displayName,
    };
    wb.sqlPresets.unshift(preset);
    writeWorkbook(wb);
    res.status(201).json({ preset, sqlPresets: wb.sqlPresets });
  });

  app.delete('/api/sql-presets/:id', requireAuth, (req: AuthedRequest, res) => {
    const wb = readWorkbook();
    if (!Array.isArray(wb.sqlPresets)) wb.sqlPresets = [];
    wb.sqlPresets = wb.sqlPresets.filter((p) => p.id !== req.params.id);
    writeWorkbook(wb);
    res.json({ ok: true, sqlPresets: wb.sqlPresets });
  });

  // --- PDF Upload & Secure Retrieval ---
  app.post('/api/pdfs', requireAuth, (req: AuthedRequest, res) => {
    const canUpload =
      hasPermission(req.user!, 'draft') ||
      hasPermission(req.user!, 'new_query') ||
      hasPermission(req.user!, 'new_request');
    if (!canUpload) {
      res.status(403).json({ error: 'Permission denied to upload PDFs.' });
      return;
    }

    const fileName = safeText(req.body?.fileName).trim();
    const base64Data = safeText(req.body?.base64Data);
    if (!fileName || !base64Data) {
      res.status(400).json({ error: 'PDF file name and content are required.' });
      return;
    }

    const cleanBase64 = base64Data.includes(',') ? base64Data.split(',')[1] : base64Data;
    const buffer = Buffer.from(cleanBase64, 'base64');
    if (buffer.length === 0 || buffer.length > 20 * 1024 * 1024) {
      res.status(400).json({ error: 'PDF file size must be between 1 byte and 20 MB.' });
      return;
    }

    // Verify PDF magic signature %PDF- within first 1024 bytes per PDF spec
    const headerSlice = buffer.subarray(0, 1024);
    if (!headerSlice.includes('%PDF-')) {
      res.status(400).json({ error: 'Invalid file format. Only valid PDF documents are accepted.' });
      return;
    }

    const pdfId = `${crypto.randomUUID()}.pdf`;
    const resolved = path.resolve(PDF_DIR, pdfId);
    if (!resolved.startsWith(PDF_DIR + path.sep)) {
      res.status(400).json({ error: 'Invalid file destination.' });
      return;
    }

    fs.writeFileSync(resolved, buffer);
    res.status(201).json({ pdfId, fileName });
  });

  app.get('/api/pdfs/:pdfId', requireAuth, (req, res) => {
    const rawId = path.basename(safeText(req.params.pdfId));
    if (rawId.includes('..') || !/^[a-zA-Z0-9._-]+\.pdf$/.test(rawId)) {
      res.status(400).json({ error: 'Invalid PDF identifier.' });
      return;
    }
    const resolved = path.resolve(PDF_DIR, rawId);
    if (!resolved.startsWith(PDF_DIR + path.sep) || !fs.existsSync(resolved)) {
      res.status(404).json({ error: 'PDF document not found.' });
      return;
    }
    res.setHeader('Content-Type', 'application/pdf');
    res.setHeader('Content-Disposition', `inline; filename="${rawId}"`);
    fs.createReadStream(resolved).pipe(res);
  });

  // --- Draft Invoices (tblDraft) ---
  app.post('/api/drafts', requireAuth, requirePermission('draft'), (req: AuthedRequest, res) => {
    const company = safeText(req.body?.company).trim();
    const supplier = safeText(req.body?.supplier).trim();
    const invoiceCreditNo = safeText(req.body?.invoiceCreditNo).trim();
    const refAZ = safeText(req.body?.refAZ).trim();
    const directLink = safeText(req.body?.directLink).trim();
    const incomingPdfId = safeText(req.body?.pdfId).trim() || undefined;
    const rawAmt = req.body?.amount;
    const amount = rawAmt !== undefined && rawAmt !== '' && !Number.isNaN(Number(rawAmt)) ? Number(rawAmt) : undefined;
    const jobNumber = safeText(req.body?.jobNumber).trim() || undefined;
    const comment = safeText(req.body?.comment).trim() || undefined;

    if (!company || !supplier || !invoiceCreditNo || !refAZ || !directLink) {
      res.status(400).json({ error: 'All mandatory Draft fields (Company, Supplier, Invoice/Credit N°, RefAZ, PDF Path) are required.' });
      return;
    }

    const wb = readWorkbook();
    const duplicate = wb.drafts.some((d) => d.refAZ.trim().toLowerCase() === refAZ.toLowerCase());
    if (duplicate) {
      res.status(409).json({ error: `Duplicate prevented: RefAZ "${refAZ}" is already registered in tblDraft.` });
      return;
    }
    const invDup = findDuplicateInvoiceForSupplier(wb, supplier, invoiceCreditNo);
    if (invDup.exists) {
      res.status(409).json({
        error: `Duplicate invoice prevented: N° "${invoiceCreditNo}" is already registered for supplier "${supplier}" (${invDup.module} ${invDup.ref}).`,
      });
      return;
    }

    const createdAt = new Date().toISOString();
    const stdName = formatDraftPdfFileName({
      company,
      supplier,
      createdAt,
      refAZ,
      invoiceCreditNo,
    });
    const renamed = renamePdfInStore(incomingPdfId, stdName);

    const newDraft: DraftRecord = {
      id: `drf-${crypto.randomUUID()}`,
      company,
      supplier,
      invoiceCreditNo,
      refAZ,
      directLink: directLink.endsWith('.pdf') ? directLink : `${directLink}\\${renamed.pdfFileName}`,
      pdfId: renamed.pdfId,
      pdfFileName: renamed.pdfFileName,
      amount,
      jobNumber,
      statut: 'New',
      comment,
      statusHistory: [
        {
          id: `sh-drf-${crypto.randomUUID()}`,
          fromStatus: 'Created',
          toStatus: 'New',
          changedAt: formatDateTime(new Date()),
          changedBy: req.user!.displayName,
          note: `Draft pre-posting registered (${refAZ})`,
        },
      ],
      createdAt,
      createdBy: req.user!.displayName,
    };

    if (wb.behaviorSettings?.newItemPosition === 'end') {
      wb.drafts.push(newDraft);
    } else {
      wb.drafts.unshift(newDraft);
    }
    writeWorkbook(wb);
    res.status(201).json({ draft: newDraft });
  });

  app.patch('/api/drafts/:id/status', requireAuth, requirePermission('draft'), (req: AuthedRequest, res) => {
    const newStatus = safeText(req.body?.statut).trim();
    const note = safeText(req.body?.note).trim();
    const commentProvided = req.body?.comment !== undefined;
    const refAzProvided = req.body?.refAZ !== undefined;
    const commentInput = safeText(req.body?.comment).trim();
    const refAzInput = safeText(req.body?.refAZ).trim();
    if (!newStatus) {
      res.status(400).json({ error: 'Status value is required.' });
      return;
    }

    const wb = readWorkbook();
    const validStatus = wb.statuses.some((s) => s.typeStatut === newStatus);
    if (!validStatus) {
      res.status(400).json({ error: 'Status must match a valid value from tblStatuts.' });
      return;
    }

    const idx = wb.drafts.findIndex((d) => d.id === req.params.id);
    if (idx === -1) {
      res.status(404).json({ error: 'Draft record not found.' });
      return;
    }

    const prevRow = wb.drafts[idx];
    const effComment = commentProvided ? commentInput : (prevRow.comment || note || '');
    const effRefAz = refAzProvided ? refAzInput : (prevRow.refAZ || '');
    const ruleErr = validateStatusTransition(wb.statuses, newStatus, effComment, effRefAz);
    if (ruleErr) {
      res.status(400).json({ error: ruleErr });
      return;
    }

    const prevStatus = prevRow.statut || 'New';
    const nextHistory = [...(Array.isArray(prevRow.statusHistory) ? prevRow.statusHistory : [])];
    if (prevStatus !== newStatus || note || commentProvided || refAzProvided) {
      nextHistory.push({
        id: `sh-drf-${crypto.randomUUID()}`,
        fromStatus: prevStatus,
        toStatus: newStatus,
        changedAt: formatDateTime(new Date()),
        changedBy: req.user!.displayName,
        note: [note || (effComment ? effComment.slice(0, 120) : ''), effRefAz ? `Ref AZ: ${effRefAz}` : '']
          .filter(Boolean)
          .join(' | ') || undefined,
      });
    }

    wb.drafts[idx] = {
      ...prevRow,
      statut: newStatus,
      comment: commentProvided ? commentInput : prevRow.comment,
      refAZ: effRefAz || prevRow.refAZ,
      statusHistory: nextHistory,
    };
    writeWorkbook(wb);
    res.json({ draft: wb.drafts[idx] });
  });

  function restoreRecordFileToBasket(
    wb: WorkbookData,
    opts: { pdfId?: string; pdfFileName?: string; directLink?: string; fallbackLabel: string; uploadedBy: string }
  ) {
    if (!opts.pdfId && !opts.directLink) return;
    if (!wb.basketFiles) wb.basketFiles = [];
    // Avoid duplicating if the exact same pdfId or storagePath is already pending in basket
    const existing = wb.basketFiles.find(
      (b) =>
        b.status === 'pending' &&
        ((opts.pdfId && b.pdfId === opts.pdfId) ||
          (opts.directLink && b.storagePath === opts.directLink))
    );
    if (existing) return;
    const rawName = opts.pdfFileName || (opts.directLink ? path.basename(opts.directLink) : `${opts.fallbackLabel}.pdf`);
    const safeName = rawName.trim() || `${opts.fallbackLabel}.pdf`;
    const isPdf = safeName.toLowerCase().endsWith('.pdf') || Boolean(opts.pdfId);
    let byteSize = 0;
    let storagePath = opts.directLink || opts.pdfId || safeName;
    const candidateName = path.basename(opts.pdfId || storagePath);
    const candidateFull = path.resolve(PDF_DIR, candidateName);
    if (
      candidateName &&
      candidateFull.startsWith(PDF_DIR + path.sep) &&
      fs.existsSync(candidateFull)
    ) {
      storagePath = candidateName;
      try {
        byteSize = fs.statSync(candidateFull).size;
      } catch {
        // ignore stat failure
      }
    }
    const lower = safeName.toLowerCase();
    const fileKind: BasketFileItem['fileKind'] = isPdf
      ? 'pdf'
      : lower.endsWith('.xlsx') || lower.endsWith('.xls') || lower.endsWith('.csv')
        ? 'excel'
        : 'other';
    wb.basketFiles.unshift({
      id: `bsk-${crypto.randomUUID().slice(0, 8)}`,
      fileName: safeName,
      mimeType: fileKind === 'pdf' ? 'application/pdf' : 'application/octet-stream',
      byteSize,
      fileKind,
      storagePath,
      pdfId: opts.pdfId || undefined,
      status: 'pending',
      uploadedBy: opts.uploadedBy || 'Admin (Restored)',
      uploadedAt: formatDateTime(new Date()),
    });
  }

  app.patch('/api/drafts/:id', requireAuth, requirePermission('draft'), (req: AuthedRequest, res) => {
    const wb = readWorkbook();
    const idx = wb.drafts.findIndex((d) => d.id === req.params.id);
    if (idx === -1) {
      res.status(404).json({ error: 'Draft record not found.' });
      return;
    }
    const prev = wb.drafts[idx];
    const b = req.body || {};
    const updated: DraftRecord = {
      ...prev,
      company: b.company !== undefined ? safeText(b.company).trim() || prev.company : prev.company,
      supplier: b.supplier !== undefined ? safeText(b.supplier).trim() || prev.supplier : prev.supplier,
      invoiceCreditNo: b.invoiceCreditNo !== undefined ? safeText(b.invoiceCreditNo).trim() : prev.invoiceCreditNo,
      refAZ: b.refAZ !== undefined ? safeText(b.refAZ).trim() || prev.refAZ : prev.refAZ,
      jobNumber: b.jobNumber !== undefined ? safeText(b.jobNumber).trim() : prev.jobNumber,
      amount: b.amount !== undefined && b.amount !== '' && !Number.isNaN(Number(b.amount)) ? Number(b.amount) : prev.amount,
      statut: b.statut !== undefined ? safeText(b.statut).trim() || prev.statut : prev.statut,
      comment: b.comment !== undefined ? safeText(b.comment).trim() : prev.comment,
    };
    const hist = [...(Array.isArray(prev.statusHistory) ? prev.statusHistory : [])];
    hist.push({
      id: `sh-drf-${crypto.randomUUID()}`,
      fromStatus: prev.statut || 'New',
      toStatus: updated.statut || 'New',
      changedAt: formatDateTime(new Date()),
      changedBy: req.user!.displayName,
      note: 'Ticket details edited',
    });
    updated.statusHistory = hist;
    wb.drafts[idx] = updated;
    writeWorkbook(wb);
    res.json({ draft: updated });
  });

  app.delete('/api/drafts/:id', requireAuth, requireAdmin, (req: AuthedRequest, res) => {
    const wb = readWorkbook();
    const target = wb.drafts.find((d) => d.id === req.params.id);
    if (!target) {
      res.status(404).json({ error: 'Draft record not found.' });
      return;
    }
    restoreRecordFileToBasket(wb, {
      pdfId: target.pdfId,
      pdfFileName: target.pdfFileName,
      directLink: target.directLink,
      fallbackLabel: target.refAZ || target.invoiceCreditNo || 'Draft',
      uploadedBy: req.user?.displayName || 'Admin',
    });
    wb.drafts = wb.drafts.filter((d) => d.id !== req.params.id);
    writeWorkbook(wb);
    res.json({ ok: true, id: req.params.id, basketFiles: wb.basketFiles || [] });
  });

  app.patch('/api/drafts/:id/comment', requireAuth, requirePermission('draft'), (req: AuthedRequest, res) => {
    const comment = safeText(req.body?.comment).trim();
    const wb = readWorkbook();
    const idx = wb.drafts.findIndex((d) => d.id === req.params.id);
    if (idx === -1) {
      res.status(404).json({ error: 'Draft record not found.' });
      return;
    }
    const prevRow = wb.drafts[idx];
    const nextHistory = [...(Array.isArray(prevRow.statusHistory) ? prevRow.statusHistory : [])];
    nextHistory.push({
      id: `sh-drf-${crypto.randomUUID()}`,
      fromStatus: prevRow.statut || 'New',
      toStatus: prevRow.statut || 'New',
      changedAt: formatDateTime(new Date()),
      changedBy: req.user!.displayName,
      note: comment ? `Draft note updated: ${comment.slice(0, 72)}` : 'Draft note cleared',
    });
    wb.drafts[idx] = { ...prevRow, comment, statusHistory: nextHistory };
    writeWorkbook(wb);
    res.json({ draft: wb.drafts[idx] });
  });

  app.get('/api/drafts/:id/dossier-pdf', requireAuth, async (req: AuthedRequest, res) => {
    const canRead = hasPermission(req.user!, 'dashboard') || hasPermission(req.user!, 'draft');
    if (!canRead) {
      res.status(403).json({ error: 'Permission denied to export Draft dossier PDF.' });
      return;
    }

    const wb = readWorkbook();
    const d = wb.drafts.find((x) => x.id === req.params.id);
    if (!d) {
      res.status(404).json({ error: 'Draft record not found.' });
      return;
    }

    const outName =
      d.pdfFileName ||
      formatDraftPdfFileName({
        company: d.company,
        supplier: d.supplier,
        createdAt: d.createdAt,
        refAZ: d.refAZ,
        invoiceCreditNo: d.invoiceCreditNo,
      });

    const outBytes = await buildNewspaperDossierPdfBuffer({
      wb,
      dossierTitle: 'DRAFT IDENTIFICATION DOSSIER',
      refLabel: 'REFAZ KEY',
      refValue: d.refAZ,
      lines: [
        {
          id: d.id,
          refId: d.refAZ,
          dateHour: d.createdAt.replace('T', ' ').slice(0, 19),
          company: d.company,
          supplier: d.supplier,
          team: d.company,
          responsable: d.createdBy,
          nInvoice: d.invoiceCreditNo,
          dateInvoice: d.createdAt.slice(0, 10),
          amount: Number(d.amount) || 0,
          differenceAmount: 0,
          categoryType: 'Draft Pre-Posting',
          jobNumber: d.jobNumber || d.refAZ,
          comment: d.comment || `Pre-posting draft invoice registered under ${d.refAZ}.`,
          statut: d.statut || 'New',
          createdBy: d.createdBy,
          pdfId: d.pdfId,
          pdfFileName: outName,
          statusHistory: d.statusHistory,
        },
      ],
    });
    res.setHeader('Content-Type', 'application/pdf');
    res.setHeader('Content-Disposition', `attachment; filename="${outName}"`);
    res.send(outBytes);
  });

  // --- New Query Registration (NEW QUERY -> tblQueryFollowUp) ---
  app.post('/api/queries', requireAuth, requirePermission('new_query'), (req: AuthedRequest, res) => {
    const concern = safeText(req.body?.concern).trim();
    const company = safeText(req.body?.company).trim();
    const supplier = safeText(req.body?.supplier).trim();
    const team = safeText(req.body?.team).trim();
    const responsable = safeText(req.body?.responsable).trim();
    const linesInput = Array.isArray(req.body?.lines) ? req.body.lines : [];

    if (!company || !supplier || !responsable) {
      res.status(400).json({ error: 'Company, Supplier, and Responsable are mandatory. (Team is optional.)' });
      return;
    }

    if (linesInput.length < 1 || linesInput.length > 200) {
      res.status(400).json({ error: 'Line count must be between 1 and 200.' });
      return;
    }

    const wb = readWorkbook();
    const todayPrefix = formatShortAammjjId(0).slice(0, 6);
    const usedToday = [
      ...(wb.queries || []).map((q) => q.idQuery),
      ...(wb.requests || []).map((r) => r.idRequest),
      ...(wb.drafts || []).map((d) => d.refAZ),
    ].filter((id) => String(id || '').startsWith(todayPrefix));
    let nextSeq = usedToday.reduce((m, id) => {
      const n = parseInt(String(id).slice(6), 10);
      return Number.isFinite(n) && n > m ? n : m;
    }, 0) + 1;
    let idQuery = generateQueryId(nextSeq);
    while (wb.queries.some((q) => q.idQuery.toLowerCase() === idQuery.toLowerCase())) {
      nextSeq += 1;
      idQuery = generateQueryId(nextSeq);
    }
    wb.querySeqCounter = nextSeq;

    const dateHourQuery = formatDateTime(new Date());
    const createdRows: QueryLineRecord[] = [];
    const seenInvoiceCaseMap = new Map<string, number>();

    for (let i = 0; i < linesInput.length; i++) {
      const l = linesInput[i];
      const caseIndex = Number.isFinite(Number(l?.caseIndex)) && Number(l.caseIndex) > 0 ? Math.floor(Number(l.caseIndex)) : i + 1;
      const lineIndex = Number.isFinite(Number(l?.lineIndex)) && Number(l.lineIndex) > 0 ? Math.floor(Number(l.lineIndex)) : 1;
      const followUpTarget = safeText(l?.followUpTarget).trim();
      const typeQuery = safeText(l?.typeQuery).trim();
      const lineConcern = safeText(l?.concern).trim() || concern;
      const rule = resolveScenarioRule(wb.scenarioMatrix, typeQuery, 'Query', lineConcern);

      const browseLinkPdf = rule.browseLinkPdf === 'hidden' ? '' : safeText(l?.browseLinkPdf).trim();
      const nInvoice = rule.nInvoice === 'hidden' ? '' : safeText(l?.nInvoice).trim();
      const dateInvoice = rule.dateInvoice === 'hidden' ? '' : safeText(l?.dateInvoice).trim();
      const rawAmount = safeText(l?.amount).trim();
      const amount = rule.amount === 'hidden' || rawAmount === '' ? 0 : Number(l?.amount);
      const jobNumber = rule.jobNumber === 'hidden' ? '' : safeText(l?.jobNumber).trim();
      const typeCharge = rule.typeCharge === 'hidden' ? '' : safeText(l?.typeCharge).trim();
      const rawDiff = safeText(l?.differenceAmount).trim();
      const differenceAmount = rule.differenceAmount === 'hidden' || rawDiff === '' ? 0 : Number(l?.differenceAmount);
      const comment = rule.comment === 'hidden' ? '' : safeText(l?.comment).trim();
      const incomingPdfId = rule.browseLinkPdf === 'hidden' ? undefined : safeText(l?.pdfId).trim() || undefined;

      if (!typeQuery) {
        res.status(400).json({ error: `Case #${caseIndex} line #${lineIndex}: Type Query is required.` });
        return;
      }
      if (nInvoice) {
        const invKey = nInvoice.toLowerCase();
        const prevCase = seenInvoiceCaseMap.get(invKey);
        if (prevCase !== undefined && prevCase !== caseIndex) {
          res.status(409).json({
            error: `Duplicate invoice prevented: N° "${nInvoice}" appears in both Case #${prevCase} and Case #${caseIndex}.`,
          });
          return;
        }
        seenInvoiceCaseMap.set(invKey, caseIndex);
        if (prevCase === undefined) {
          const dup = findDuplicateInvoiceForSupplier(wb, supplier, nInvoice);
          if (dup.exists) {
            res.status(409).json({
              error: `Duplicate invoice prevented on Case #${caseIndex}: N° "${nInvoice}" already exists for supplier "${supplier}" (${dup.module} ${dup.ref}).`,
            });
            return;
          }
        }
      }
      if (rule.browseLinkPdf === 'required' && !browseLinkPdf) {
        res.status(400).json({ error: `Invoice line #${i + 1}: PDF Attachment is required by Scenario Matrix (${typeQuery}).` });
        return;
      }
      if (rule.nInvoice === 'required' && !nInvoice) {
        res.status(400).json({ error: `Invoice line #${i + 1}: Invoice Number is required by Scenario Matrix (${typeQuery}).` });
        return;
      }
      if (rule.dateInvoice === 'required' && !dateInvoice) {
        res.status(400).json({ error: `Invoice line #${i + 1}: Invoice Date is required by Scenario Matrix (${typeQuery}).` });
        return;
      }
      if (rule.amount === 'required' && (rawAmount === '' || Number.isNaN(amount))) {
        res.status(400).json({ error: `Invoice line #${i + 1}: Amount is required by Scenario Matrix (${typeQuery}).` });
        return;
      }
      if (rule.jobNumber === 'required' && !jobNumber) {
        res.status(400).json({ error: `Invoice line #${i + 1}: Job Number is required by Scenario Matrix (${typeQuery}).` });
        return;
      }
      if (rule.typeCharge === 'required' && !typeCharge) {
        res.status(400).json({ error: `Invoice line #${i + 1}: Charge Type is required by Scenario Matrix (${typeQuery}).` });
        return;
      }
      if (rule.differenceAmount === 'required' && (rawDiff === '' || Number.isNaN(differenceAmount))) {
        res.status(400).json({ error: `Invoice line #${i + 1}: Difference Amount is required by Scenario Matrix (${typeQuery}).` });
        return;
      }

      const charCount = countCommentChars(comment);
      if (rule.comment === 'required' && charCount < MIN_COMMENT_CHARS) {
        res.status(400).json({
          error: `Invoice line #${i + 1} audit comment must contain at least ${MIN_COMMENT_CHARS} characters (currently ${charCount} chars).`,
        });
        return;
      }

      const stdPdfName = formatQueryPdfFileName({
        company,
        supplier,
        dateInvoice: dateInvoice || new Date().toISOString().slice(0, 10),
        jobNumber: jobNumber || 'NOJOB',
        idQuery,
        amount,
      });
      const renamed = browseLinkPdf
        ? renamePdfInStore(incomingPdfId, stdPdfName)
        : { pdfId: undefined, pdfFileName: '' };

      const initialHistory: StatusHistoryEntry = {
        id: `sh-${crypto.randomUUID()}`,
        fromStatus: 'Created',
        toStatus: 'New',
        changedAt: dateHourQuery,
        changedBy: req.user!.displayName,
        note: 'Initial query creation',
      };

      createdRows.push({
        id: `ql-${crypto.randomUUID()}`,
        idQuery,
        dateHourQuery,
        company,
        supplier,
        team,
        responsable,
        numberInvoicesQuery: linesInput.length,
        browseLinkPdf: browseLinkPdf.toLowerCase().endsWith('.pdf')
          ? browseLinkPdf
          : `${browseLinkPdf}\\${renamed.pdfFileName}`,
        pdfId: renamed.pdfId,
        pdfFileName: renamed.pdfFileName,
        nInvoice,
        dateInvoice,
        amount,
        typeQuery,
        concern: lineConcern || undefined,
        jobNumber,
        typeCharge,
        differenceAmount,
        comment,
        statut: 'New',
        createdBy: req.user!.displayName,
        caseIndex,
        lineIndex,
        followUpTarget: followUpTarget || undefined,
        statusHistory: [initialHistory],
      });
    }

    if (wb.behaviorSettings?.newItemPosition === 'end') {
      wb.queries.push(...createdRows);
    } else {
      wb.queries.unshift(...createdRows);
    }
    writeWorkbook(wb);

    res.status(201).json({
      idQuery,
      dateHourQuery,
      invoiceCount: createdRows.length,
      rows: createdRows,
    });
  });

  // --- Query Follow-up: Statut updates enforce Admin status rules (25-char comment + Ref AZ for Drafted) ---
  app.patch('/api/queries/:id/status', requireAuth, requirePermission('query_followup'), (req: AuthedRequest, res) => {
    const newStatus = safeText(req.body?.statut).trim();
    const note = safeText(req.body?.note).trim();
    const commentProvided = req.body?.comment !== undefined;
    const refAzProvided = req.body?.refAZ !== undefined;
    const commentInput = safeText(req.body?.comment).trim();
    const refAzInput = safeText(req.body?.refAZ).trim();
    if (!newStatus) {
      res.status(400).json({ error: 'Statut value is required.' });
      return;
    }

    const wb = readWorkbook();
    const validStatus = wb.statuses.some((s) => s.typeStatut === newStatus);
    if (!validStatus) {
      res.status(400).json({ error: 'Status must match a valid value from tblStatuts.' });
      return;
    }

    const idx = wb.queries.findIndex((q) => q.id === req.params.id);
    if (idx === -1) {
      res.status(404).json({ error: 'Query line not found.' });
      return;
    }

    const prevRow = wb.queries[idx];
    const effComment = commentProvided ? commentInput : (prevRow.comment || note || '');
    const effRefAz = refAzProvided ? refAzInput : (prevRow.refAZ || '');
    const ruleErr = validateStatusTransition(wb.statuses, newStatus, effComment, effRefAz);
    if (ruleErr) {
      res.status(400).json({ error: ruleErr });
      return;
    }

    const prevStatus = prevRow.statut || 'New';
    const existingHistory = Array.isArray(prevRow.statusHistory) ? prevRow.statusHistory : [];
    const nextHistory = [...existingHistory];
    if (prevStatus !== newStatus || note || commentProvided || refAzProvided) {
      nextHistory.push({
        id: `sh-${crypto.randomUUID()}`,
        fromStatus: prevStatus,
        toStatus: newStatus,
        changedAt: formatDateTime(new Date()),
        changedBy: req.user!.displayName,
        note: [note || (effComment ? effComment.slice(0, 120) : ''), effRefAz ? `Ref AZ: ${effRefAz}` : '']
          .filter(Boolean)
          .join(' | ') || undefined,
      });
    }

    wb.queries[idx] = {
      ...prevRow,
      statut: newStatus,
      comment: commentProvided ? commentInput : prevRow.comment,
      refAZ: effRefAz || prevRow.refAZ,
      statusHistory: nextHistory,
    };
    writeWorkbook(wb);
    res.json({ row: wb.queries[idx] });
  });

  app.patch('/api/queries/:id', requireAuth, requirePermission('query_followup'), (req: AuthedRequest, res) => {
    const wb = readWorkbook();
    const idx = wb.queries.findIndex((q) => q.id === req.params.id);
    if (idx === -1) {
      res.status(404).json({ error: 'Query line not found.' });
      return;
    }
    const prev = wb.queries[idx];
    const b = req.body || {};
    const updated: QueryLineRecord = {
      ...prev,
      company: b.company !== undefined ? safeText(b.company).trim() || prev.company : prev.company,
      supplier: b.supplier !== undefined ? safeText(b.supplier).trim() || prev.supplier : prev.supplier,
      team: b.team !== undefined ? safeText(b.team).trim() : prev.team,
      responsable: b.responsable !== undefined ? safeText(b.responsable).trim() || prev.responsable : prev.responsable,
      nInvoice: b.nInvoice !== undefined ? safeText(b.nInvoice).trim() : prev.nInvoice,
      dateInvoice: b.dateInvoice !== undefined ? safeText(b.dateInvoice).trim() : prev.dateInvoice,
      jobNumber: b.jobNumber !== undefined ? safeText(b.jobNumber).trim() : prev.jobNumber,
      typeQuery: b.typeQuery !== undefined ? safeText(b.typeQuery).trim() || prev.typeQuery : prev.typeQuery,
      typeCharge: b.typeCharge !== undefined ? safeText(b.typeCharge).trim() : prev.typeCharge,
      amount: b.amount !== undefined && b.amount !== '' && !Number.isNaN(Number(b.amount)) ? Number(b.amount) : prev.amount,
      differenceAmount: b.differenceAmount !== undefined && b.differenceAmount !== '' && !Number.isNaN(Number(b.differenceAmount)) ? Number(b.differenceAmount) : prev.differenceAmount,
      refAZ: b.refAZ !== undefined ? safeText(b.refAZ).trim() : prev.refAZ,
      statut: b.statut !== undefined ? safeText(b.statut).trim() || prev.statut : prev.statut,
      comment: b.comment !== undefined ? safeText(b.comment).trim() : prev.comment,
    };
    const hist = [...(Array.isArray(prev.statusHistory) ? prev.statusHistory : [])];
    hist.push({
      id: `sh-qry-${crypto.randomUUID()}`,
      fromStatus: prev.statut,
      toStatus: updated.statut,
      changedAt: formatDateTime(new Date()),
      changedBy: req.user!.displayName,
      note: 'Ticket details edited',
    });
    updated.statusHistory = hist;
    wb.queries[idx] = updated;
    writeWorkbook(wb);
    res.json({ row: updated });
  });

  app.delete('/api/queries/:id', requireAuth, requireAdmin, (req: AuthedRequest, res) => {
    const wb = readWorkbook();
    const target = wb.queries.find((q) => q.id === req.params.id);
    if (!target) {
      res.status(404).json({ error: 'Query line not found.' });
      return;
    }
    restoreRecordFileToBasket(wb, {
      pdfId: target.pdfId,
      pdfFileName: target.pdfFileName,
      directLink: target.browseLinkPdf,
      fallbackLabel: `${target.idQuery}_${target.nInvoice || 'line'}`,
      uploadedBy: req.user?.displayName || 'Admin',
    });
    wb.queries = wb.queries.filter((q) => q.id !== req.params.id);
    writeWorkbook(wb);
    res.json({ ok: true, id: req.params.id, basketFiles: wb.basketFiles || [] });
  });

  // --- Query Paper Identification Dossier PDF Download (Newspaper Masthead + Lifecycle + History + Merged Attached PDFs) ---
  app.get('/api/queries/by-id/:idQuery/dossier-pdf', requireAuth, async (req: AuthedRequest, res) => {
    const canRead =
      hasPermission(req.user!, 'dashboard') ||
      hasPermission(req.user!, 'query_followup') ||
      hasPermission(req.user!, 'query_search');
    if (!canRead) {
      res.status(403).json({ error: 'Permission denied to export Query dossier PDF.' });
      return;
    }

    const idQuery = safeText(req.params.idQuery).trim();
    const wb = readWorkbook();
    const lines = wb.queries.filter((q) => q.idQuery === idQuery);
    if (lines.length === 0) {
      res.status(404).json({ error: `Query ${idQuery} not found.` });
      return;
    }

    const head = lines[0];
    const totalAmount = lines.reduce((a, b) => a + (Number(b.amount) || 0), 0);
    const outName = formatQueryPdfFileName({
      company: head.company,
      supplier: head.supplier,
      dateInvoice: head.dateInvoice,
      jobNumber: head.jobNumber,
      idQuery,
      amount: totalAmount,
    });
    const outBytes = await buildNewspaperDossierPdfBuffer({
      wb,
      dossierTitle: 'QUERY IDENTIFICATION DOSSIER',
      refLabel: 'QUERY ID',
      refValue: idQuery,
      lines: lines.map((l) => ({
        id: l.id,
        refId: l.idQuery,
        dateHour: l.dateHourQuery,
        company: l.company,
        supplier: l.supplier,
        team: l.team,
        responsable: l.responsable,
        nInvoice: l.nInvoice,
        dateInvoice: l.dateInvoice,
        amount: Number(l.amount) || 0,
        differenceAmount: Number(l.differenceAmount) || 0,
        categoryType: l.typeQuery,
        jobNumber: l.jobNumber,
        comment: l.comment || '',
        statut: l.statut,
        createdBy: l.createdBy,
        pdfId: l.pdfId,
        pdfFileName: l.pdfFileName || l.browseLinkPdf,
        statusHistory: l.statusHistory,
      })),
    });
    res.setHeader('Content-Type', 'application/pdf');
    res.setHeader('Content-Disposition', `attachment; filename="${outName}"`);
    res.send(outBytes);
  });

  app.patch('/api/queries/:id/comment', requireAuth, requirePermission('query_followup'), (req: AuthedRequest, res) => {
    const comment = safeText(req.body?.comment).trim();
    const charCount = countCommentChars(comment);
    if (charCount < MIN_COMMENT_CHARS) {
      res.status(400).json({
        error: `Query comment must contain at least ${MIN_COMMENT_CHARS} characters (currently ${charCount} chars).`,
      });
      return;
    }
    const wb = readWorkbook();
    const idx = wb.queries.findIndex((q) => q.id === req.params.id);
    if (idx === -1) {
      res.status(404).json({ error: 'Query line not found.' });
      return;
    }
    const prevRow = wb.queries[idx];
    const nextHistory = [...(Array.isArray(prevRow.statusHistory) ? prevRow.statusHistory : [])];
    nextHistory.push({
      id: `sh-${crypto.randomUUID()}`,
      fromStatus: prevRow.statut || 'New',
      toStatus: prevRow.statut || 'New',
      changedAt: formatDateTime(new Date()),
      changedBy: req.user!.displayName,
      note: `Audit comment updated: ${comment.slice(0, 72)}`,
    });
    wb.queries[idx] = { ...prevRow, comment, statusHistory: nextHistory };
    writeWorkbook(wb);
    res.json({ row: wb.queries[idx] });
  });

  // --- New Request Registration & Follow-up (NEW REQUEST -> tblRequests) ---
  app.post('/api/requests', requireAuth, requirePermission('new_request'), (req: AuthedRequest, res) => {
    const concern = safeText(req.body?.concern).trim();
    const company = safeText(req.body?.company).trim();
    const supplier = safeText(req.body?.supplier).trim();
    const team = safeText(req.body?.team).trim();
    const responsable = safeText(req.body?.responsable).trim();
    const linesInput = Array.isArray(req.body?.lines) ? req.body.lines : [];

    if (!company || !supplier || !responsable) {
      res.status(400).json({ error: 'Company, Supplier, and Responsable are mandatory. (Team is optional.)' });
      return;
    }

    if (linesInput.length < 1 || linesInput.length > 200) {
      res.status(400).json({ error: 'Line count must be between 1 and 200.' });
      return;
    }

    const wb = readWorkbook();
    if (!Array.isArray(wb.requests)) wb.requests = [];
    const todayPrefix = formatShortAammjjId(0).slice(0, 6);
    const usedToday = [
      ...(wb.queries || []).map((q) => q.idQuery),
      ...(wb.requests || []).map((r) => r.idRequest),
      ...(wb.drafts || []).map((d) => d.refAZ),
    ].filter((id) => String(id || '').startsWith(todayPrefix));
    let nextSeq = usedToday.reduce((m, id) => {
      const n = parseInt(String(id).slice(6), 10);
      return Number.isFinite(n) && n > m ? n : m;
    }, 0) + 1;
    let idRequest = generateRequestId(nextSeq);
    while (wb.requests.some((r) => r.idRequest.toLowerCase() === idRequest.toLowerCase())) {
      nextSeq += 1;
      idRequest = generateRequestId(nextSeq);
    }
    wb.requestSeqCounter = nextSeq;

    const dateHourRequest = formatDateTime(new Date());
    const createdRows: RequestLineRecord[] = [];
    const seenInvoiceCaseMap = new Map<string, number>();

    for (let i = 0; i < linesInput.length; i++) {
      const l = linesInput[i];
      const caseIndex = Number.isFinite(Number(l?.caseIndex)) && Number(l.caseIndex) > 0 ? Math.floor(Number(l.caseIndex)) : i + 1;
      const lineIndex = Number.isFinite(Number(l?.lineIndex)) && Number(l.lineIndex) > 0 ? Math.floor(Number(l.lineIndex)) : 1;
      const followUpTarget = safeText(l?.followUpTarget).trim();
      const typeRequest = safeText(l?.typeRequest).trim();
      const lineConcern = safeText(l?.concern).trim() || concern;
      const rule = resolveScenarioRule(wb.scenarioMatrix, typeRequest, 'Request', lineConcern);

      const browseLinkPdf = rule.browseLinkPdf === 'hidden' ? '' : safeText(l?.browseLinkPdf).trim();
      const nInvoice = rule.nInvoice === 'hidden' ? '' : safeText(l?.nInvoice).trim();
      const dateInvoice = rule.dateInvoice === 'hidden' ? '' : safeText(l?.dateInvoice).trim();
      const rawAmount = safeText(l?.amount).trim();
      const amount = rule.amount === 'hidden' || rawAmount === '' ? 0 : Number(l?.amount);
      const jobNumber = rule.jobNumber === 'hidden' ? '' : safeText(l?.jobNumber).trim();
      const typeCharge = rule.typeCharge === 'hidden' ? '' : safeText(l?.typeCharge).trim();
      const rawDiff = safeText(l?.differenceAmount).trim();
      const differenceAmount = rule.differenceAmount === 'hidden' || rawDiff === '' ? 0 : Number(l?.differenceAmount);
      const comment = rule.comment === 'hidden' ? '' : safeText(l?.comment).trim();
      const incomingPdfId = rule.browseLinkPdf === 'hidden' ? undefined : safeText(l?.pdfId).trim() || undefined;

      if (!typeRequest) {
        res.status(400).json({ error: `Case #${caseIndex} line #${lineIndex}: Request Type is required.` });
        return;
      }
      if (nInvoice) {
        const invKey = nInvoice.toLowerCase();
        const prevCase = seenInvoiceCaseMap.get(invKey);
        if (prevCase !== undefined && prevCase !== caseIndex) {
          res.status(409).json({
            error: `Duplicate invoice prevented: N° "${nInvoice}" appears in both Case #${prevCase} and Case #${caseIndex}.`,
          });
          return;
        }
        seenInvoiceCaseMap.set(invKey, caseIndex);
        if (prevCase === undefined) {
          const dup = findDuplicateInvoiceForSupplier(wb, supplier, nInvoice);
          if (dup.exists) {
            res.status(409).json({
              error: `Duplicate invoice prevented on Case #${caseIndex}: N° "${nInvoice}" already exists for supplier "${supplier}" (${dup.module} ${dup.ref}).`,
            });
            return;
          }
        }
      }
      if (rule.browseLinkPdf === 'required' && !browseLinkPdf) {
        res.status(400).json({ error: `Request line #${i + 1}: PDF Attachment is required by Scenario Matrix (${typeRequest}).` });
        return;
      }
      if (rule.nInvoice === 'required' && !nInvoice) {
        res.status(400).json({ error: `Request line #${i + 1}: Invoice Number is required by Scenario Matrix (${typeRequest}).` });
        return;
      }
      if (rule.dateInvoice === 'required' && !dateInvoice) {
        res.status(400).json({ error: `Request line #${i + 1}: Invoice Date is required by Scenario Matrix (${typeRequest}).` });
        return;
      }
      if (rule.amount === 'required' && (rawAmount === '' || Number.isNaN(amount))) {
        res.status(400).json({ error: `Request line #${i + 1}: Amount is required by Scenario Matrix (${typeRequest}).` });
        return;
      }
      if (rule.jobNumber === 'required' && !jobNumber) {
        res.status(400).json({ error: `Request line #${i + 1}: Job Number is required by Scenario Matrix (${typeRequest}).` });
        return;
      }
      if (rule.typeCharge === 'required' && !typeCharge) {
        res.status(400).json({ error: `Request line #${i + 1}: Charge Type is required by Scenario Matrix (${typeRequest}).` });
        return;
      }
      if (rule.differenceAmount === 'required' && (rawDiff === '' || Number.isNaN(differenceAmount))) {
        res.status(400).json({ error: `Request line #${i + 1}: Variance Amount is required by Scenario Matrix (${typeRequest}).` });
        return;
      }

      const charCount = countCommentChars(comment);
      if (rule.comment === 'required' && charCount < MIN_COMMENT_CHARS) {
        res.status(400).json({
          error: `Request line #${i + 1} audit comment must contain at least ${MIN_COMMENT_CHARS} characters (currently ${charCount} chars).`,
        });
        return;
      }

      const stdPdfName = formatRequestPdfFileName({
        company,
        supplier,
        dateInvoice: dateInvoice || new Date().toISOString().slice(0, 10),
        jobNumber: jobNumber || 'NOJOB',
        idRequest,
        amount,
      });
      const renamed = browseLinkPdf
        ? renamePdfInStore(incomingPdfId, stdPdfName)
        : { pdfId: undefined, pdfFileName: '' };

      const initialHistory: StatusHistoryEntry = {
        id: `sh-req-${crypto.randomUUID()}`,
        fromStatus: 'Created',
        toStatus: 'New',
        changedAt: dateHourRequest,
        changedBy: req.user!.displayName,
        note: `Initial request creation (${nInvoice || 'No Invoice'})`,
      };

      createdRows.push({
        id: `rq-${crypto.randomUUID()}`,
        idRequest,
        dateHourRequest,
        company,
        supplier,
        team,
        responsable,
        numberDocuments: linesInput.length,
        browseLinkPdf: browseLinkPdf.toLowerCase().endsWith('.pdf')
          ? browseLinkPdf
          : `${browseLinkPdf}\\${renamed.pdfFileName}`,
        pdfId: renamed.pdfId,
        pdfFileName: renamed.pdfFileName,
        nInvoice,
        dateInvoice,
        amount,
        typeRequest,
        concern: lineConcern || undefined,
        jobNumber,
        typeCharge,
        differenceAmount,
        comment,
        statut: 'New',
        createdBy: req.user!.displayName,
        caseIndex,
        lineIndex,
        followUpTarget: followUpTarget || undefined,
        statusHistory: [initialHistory],
      });
    }

    if (wb.behaviorSettings?.newItemPosition === 'end') {
      wb.requests.push(...createdRows);
    } else {
      wb.requests.unshift(...createdRows);
    }
    writeWorkbook(wb);

    res.status(201).json({
      idRequest,
      dateHourRequest,
      documentCount: createdRows.length,
      rows: createdRows,
    });
  });

  app.patch('/api/requests/:id/status', requireAuth, requirePermission('request_followup'), (req: AuthedRequest, res) => {
    const newStatus = safeText(req.body?.statut).trim();
    const note = safeText(req.body?.note).trim();
    const commentProvided = req.body?.comment !== undefined;
    const refAzProvided = req.body?.refAZ !== undefined;
    const commentInput = safeText(req.body?.comment).trim();
    const refAzInput = safeText(req.body?.refAZ).trim();
    if (!newStatus) {
      res.status(400).json({ error: 'Statut value is required.' });
      return;
    }

    const wb = readWorkbook();
    const validStatus = wb.statuses.some((s) => s.typeStatut === newStatus);
    if (!validStatus) {
      res.status(400).json({ error: 'Status must match a valid value from tblStatuts.' });
      return;
    }

    const idx = (wb.requests || []).findIndex((r) => r.id === req.params.id);
    if (idx === -1) {
      res.status(404).json({ error: 'Request line not found.' });
      return;
    }

    const prevRow = wb.requests[idx];
    const effComment = commentProvided ? commentInput : (prevRow.comment || note || '');
    const effRefAz = refAzProvided ? refAzInput : (prevRow.refAZ || '');
    const ruleErr = validateStatusTransition(wb.statuses, newStatus, effComment, effRefAz);
    if (ruleErr) {
      res.status(400).json({ error: ruleErr });
      return;
    }

    const prevStatus = prevRow.statut || 'New';
    const nextHistory = [...(Array.isArray(prevRow.statusHistory) ? prevRow.statusHistory : [])];
    if (prevStatus !== newStatus || note || commentProvided || refAzProvided) {
      nextHistory.push({
        id: `sh-req-${crypto.randomUUID()}`,
        fromStatus: prevStatus,
        toStatus: newStatus,
        changedAt: formatDateTime(new Date()),
        changedBy: req.user!.displayName,
        note: [note || (effComment ? effComment.slice(0, 120) : ''), effRefAz ? `Ref AZ: ${effRefAz}` : '']
          .filter(Boolean)
          .join(' | ') || undefined,
      });
    }

    wb.requests[idx] = {
      ...prevRow,
      statut: newStatus,
      comment: commentProvided ? commentInput : prevRow.comment,
      refAZ: effRefAz || prevRow.refAZ,
      statusHistory: nextHistory,
    };
    writeWorkbook(wb);
    res.json({ row: wb.requests[idx] });
  });

  app.patch('/api/requests/:id', requireAuth, requirePermission('request_followup'), (req: AuthedRequest, res) => {
    const wb = readWorkbook();
    const list = wb.requests || [];
    const idx = list.findIndex((r) => r.id === req.params.id);
    if (idx === -1) {
      res.status(404).json({ error: 'Request line not found.' });
      return;
    }
    const prev = list[idx];
    const b = req.body || {};
    const updated: RequestLineRecord = {
      ...prev,
      company: b.company !== undefined ? safeText(b.company).trim() || prev.company : prev.company,
      supplier: b.supplier !== undefined ? safeText(b.supplier).trim() || prev.supplier : prev.supplier,
      team: b.team !== undefined ? safeText(b.team).trim() : prev.team,
      responsable: b.responsable !== undefined ? safeText(b.responsable).trim() || prev.responsable : prev.responsable,
      nInvoice: b.nInvoice !== undefined ? safeText(b.nInvoice).trim() : prev.nInvoice,
      dateInvoice: b.dateInvoice !== undefined ? safeText(b.dateInvoice).trim() : prev.dateInvoice,
      jobNumber: b.jobNumber !== undefined ? safeText(b.jobNumber).trim() : prev.jobNumber,
      typeRequest: b.typeRequest !== undefined ? safeText(b.typeRequest).trim() || prev.typeRequest : prev.typeRequest,
      typeCharge: b.typeCharge !== undefined ? safeText(b.typeCharge).trim() : prev.typeCharge,
      amount: b.amount !== undefined && b.amount !== '' && !Number.isNaN(Number(b.amount)) ? Number(b.amount) : prev.amount,
      differenceAmount: b.differenceAmount !== undefined && b.differenceAmount !== '' && !Number.isNaN(Number(b.differenceAmount)) ? Number(b.differenceAmount) : prev.differenceAmount,
      refAZ: b.refAZ !== undefined ? safeText(b.refAZ).trim() : prev.refAZ,
      statut: b.statut !== undefined ? safeText(b.statut).trim() || prev.statut : prev.statut,
      comment: b.comment !== undefined ? safeText(b.comment).trim() : prev.comment,
    };
    const hist = [...(Array.isArray(prev.statusHistory) ? prev.statusHistory : [])];
    hist.push({
      id: `sh-req-${crypto.randomUUID()}`,
      fromStatus: prev.statut,
      toStatus: updated.statut,
      changedAt: formatDateTime(new Date()),
      changedBy: req.user!.displayName,
      note: 'Ticket details edited',
    });
    updated.statusHistory = hist;
    list[idx] = updated;
    wb.requests = list;
    writeWorkbook(wb);
    res.json({ row: updated });
  });

  app.delete('/api/requests/:id', requireAuth, requireAdmin, (req: AuthedRequest, res) => {
    const wb = readWorkbook();
    const list = wb.requests || [];
    const target = list.find((r) => r.id === req.params.id);
    if (!target) {
      res.status(404).json({ error: 'Request line not found.' });
      return;
    }
    restoreRecordFileToBasket(wb, {
      pdfId: target.pdfId,
      pdfFileName: target.pdfFileName,
      directLink: target.browseLinkPdf,
      fallbackLabel: `${target.idRequest}_${target.nInvoice || 'line'}`,
      uploadedBy: req.user?.displayName || 'Admin',
    });
    wb.requests = list.filter((r) => r.id !== req.params.id);
    writeWorkbook(wb);
    res.json({ ok: true, id: req.params.id, basketFiles: wb.basketFiles || [] });
  });

  app.patch('/api/requests/:id/comment', requireAuth, requirePermission('request_followup'), (req: AuthedRequest, res) => {
    const comment = safeText(req.body?.comment).trim();
    const charCount = countCommentChars(comment);
    if (charCount < MIN_COMMENT_CHARS) {
      res.status(400).json({
        error: `Request comment must contain at least ${MIN_COMMENT_CHARS} characters (currently ${charCount} chars).`,
      });
      return;
    }
    const wb = readWorkbook();
    const idx = (wb.requests || []).findIndex((r) => r.id === req.params.id);
    if (idx === -1) {
      res.status(404).json({ error: 'Request line not found.' });
      return;
    }
    const prevRow = wb.requests[idx];
    const nextHistory = [...(Array.isArray(prevRow.statusHistory) ? prevRow.statusHistory : [])];
    nextHistory.push({
      id: `sh-req-${crypto.randomUUID()}`,
      fromStatus: prevRow.statut || 'New',
      toStatus: prevRow.statut || 'New',
      changedAt: formatDateTime(new Date()),
      changedBy: req.user!.displayName,
      note: `Request note updated: ${comment.slice(0, 72)}`,
    });
    wb.requests[idx] = { ...prevRow, comment, statusHistory: nextHistory };
    writeWorkbook(wb);
    res.json({ row: wb.requests[idx] });
  });

  app.get('/api/requests/by-id/:idRequest/dossier-pdf', requireAuth, async (req: AuthedRequest, res) => {
    const canRead =
      hasPermission(req.user!, 'dashboard') ||
      hasPermission(req.user!, 'request_followup') ||
      hasPermission(req.user!, 'query_search');
    if (!canRead) {
      res.status(403).json({ error: 'Permission denied to export Request dossier PDF.' });
      return;
    }

    const idRequest = safeText(req.params.idRequest).trim();
    const wb = readWorkbook();
    const lines = (wb.requests || []).filter((r) => r.idRequest === idRequest);
    if (lines.length === 0) {
      res.status(404).json({ error: `Request ${idRequest} not found.` });
      return;
    }

    const head = lines[0];
    const totalAmount = lines.reduce((a, b) => a + (Number(b.amount) || 0), 0);
    const outName = formatRequestPdfFileName({
      company: head.company,
      supplier: head.supplier,
      dateInvoice: head.dateInvoice,
      jobNumber: head.jobNumber,
      idRequest,
      amount: totalAmount,
    });
    const outBytes = await buildNewspaperDossierPdfBuffer({
      wb,
      dossierTitle: 'REQUEST IDENTIFICATION DOSSIER',
      refLabel: 'REQUEST ID',
      refValue: idRequest,
      lines: lines.map((l) => ({
        id: l.id,
        refId: l.idRequest,
        dateHour: l.dateHourRequest,
        company: l.company,
        supplier: l.supplier,
        team: l.team,
        responsable: l.responsable,
        nInvoice: l.nInvoice,
        dateInvoice: l.dateInvoice,
        amount: Number(l.amount) || 0,
        differenceAmount: Number(l.differenceAmount) || 0,
        categoryType: l.typeRequest,
        jobNumber: l.jobNumber,
        comment: l.comment || '',
        statut: l.statut,
        createdBy: l.createdBy,
        pdfId: l.pdfId,
        pdfFileName: l.pdfFileName || l.browseLinkPdf,
        statusHistory: l.statusHistory,
      })),
    });
    res.setHeader('Content-Type', 'application/pdf');
    res.setHeader('Content-Disposition', `attachment; filename="${outName}"`);
    res.send(outBytes);
  });

  // --- Identification Processing Columns (cols 7-14 only; first 6 SQL columns remain locked) ---
  app.patch('/api/identification/:entity/:id', requireAuth, (req: AuthedRequest, res) => {
    const entity = safeText(req.params.entity).toLowerCase();
    const permMap: Record<string, ScreenKey> = {
      ie: 'identification_ie',
      uk: 'identification_uk',
      efs: 'identification_efs',
    };
    const permKey = permMap[entity];
    if (!permKey || !hasPermission(req.user!, permKey)) {
      res.status(403).json({ error: 'Permission denied for this identification register.' });
      return;
    }

    const wb = readWorkbook();
    const targetList =
      entity === 'ie' ? wb.identificationIE : entity === 'uk' ? wb.identificationUK : wb.identificationEFS;
    const idx = targetList.findIndex((r) => r.id === req.params.id);
    if (idx === -1) {
      res.status(404).json({ error: 'Identification record not found.' });
      return;
    }

    const existing = targetList[idx];
    targetList[idx] = {
      ...existing,
      QueryN: req.body?.QueryN !== undefined ? safeText(req.body.QueryN) : existing.QueryN,
      Responsable: req.body?.Responsable !== undefined ? safeText(req.body.Responsable) : existing.Responsable,
      JobNumber: req.body?.JobNumber !== undefined ? safeText(req.body.JobNumber) : existing.JobNumber,
      TypeQuery: req.body?.TypeQuery !== undefined ? safeText(req.body.TypeQuery) : existing.TypeQuery,
      Statut: req.body?.Statut !== undefined ? safeText(req.body.Statut) : existing.Statut,
      push1: req.body?.push1 !== undefined ? safeText(req.body.push1) : existing.push1,
      push2: req.body?.push2 !== undefined ? safeText(req.body.push2) : existing.push2,
      push3: req.body?.push3 !== undefined ? safeText(req.body.push3) : existing.push3,
    };

    writeWorkbook(wb);
    res.json({ row: targetList[idx] });
  });

  // --- SQL Configuration (DetailSQL) & ExtractUnpostedALL3 ---
  app.put('/api/sql/config', requireAuth, (req: AuthedRequest, res) => {
    if (!hasPermission(req.user!, 'sql_config') && req.user!.role !== 'admin') {
      res.status(403).json({ error: 'Permission denied to update DetailSQL.' });
      return;
    }

    const username = safeText(req.body?.username).trim();
    const dbName = safeText(req.body?.dbName).trim();
    const serverName = safeText(req.body?.serverName).trim();
    const driver = safeText(req.body?.driver).trim() || 'ODBC Driver 13 for SQL Server';
    const password = safeText(req.body?.password);

    if (!username || !dbName || !serverName) {
      res.status(400).json({ error: 'Username, DB name, and Server Name are required in DetailSQL.' });
      return;
    }

    const wb = readWorkbook();
    if (password) {
      saveSqlSecret(password);
    }

    wb.detailSQL = {
      ...wb.detailSQL,
      username,
      dbName,
      serverName,
      driver,
      passwordSet: password ? true : wb.detailSQL.passwordSet,
    };

    writeWorkbook(wb);
    res.json({ detailSQL: wb.detailSQL });
  });

  app.post('/api/sql/extract', requireAuth, (req: AuthedRequest, res) => {
    if (!hasPermission(req.user!, 'unposted') && !hasPermission(req.user!, 'sql_config') && req.user!.role !== 'admin') {
      res.status(403).json({ error: 'Permission denied to run SQL extraction.' });
      return;
    }

    const wb = readWorkbook();
    if (!wb.detailSQL.username || !wb.detailSQL.dbName || !wb.detailSQL.serverName) {
      res.status(400).json({ error: 'Missing SQL connection details in DetailSQL.' });
      return;
    }

    const customRows = Array.isArray(req.body?.rows) ? (req.body.rows as UnpostedRecord[]) : undefined;
    const sourceMode = customRows && customRows.length > 0 ? 'Imported SQL Query Result' : 'Configured DetailSQL Staging Feed';
    if (customRows && customRows.length > 0) {
      wb.sqlStagingSource = customRows;
    }

    const summary = runExtractUnpostedAll3(wb, customRows, sourceMode);
    writeWorkbook(wb);

    res.json({
      summary,
      unposted: wb.unposted,
      identificationIE: wb.identificationIE,
      identificationUK: wb.identificationUK,
      identificationEFS: wb.identificationEFS,
    });
  });

  // --- Master Data Tables CRUD ---
  app.put('/api/master/:tableKey', requireAuth, (req: AuthedRequest, res) => {
    const tableKey = safeText(req.params.tableKey);
    const keyMap: Record<string, { perm: ScreenKey; prop: keyof WorkbookData }> = {
      responsible: { perm: 'responsible', prop: 'responsible' },
      suppliers: { perm: 'suppliers', prop: 'suppliers' },
      companies: { perm: 'companies', prop: 'companies' },
      teams: { perm: 'teams', prop: 'teams' },
      chargeTypes: { perm: 'charge_types', prop: 'chargeTypes' },
      queryTypes: { perm: 'query_types', prop: 'queryTypes' },
      statuses: { perm: 'statuses', prop: 'statuses' },
    };

    const target = keyMap[tableKey];
    if (!target) {
      res.status(400).json({ error: 'Unknown master table.' });
      return;
    }
    if (!hasPermission(req.user!, target.perm) && req.user!.role !== 'admin') {
      res.status(403).json({ error: 'Permission denied to modify this master table.' });
      return;
    }

    const rows = req.body?.rows;
    if (!Array.isArray(rows)) {
      res.status(400).json({ error: 'Rows array is required.' });
      return;
    }

    const wb = readWorkbook();
    // eslint-disable-next-line @typescript-eslint/no-explicit-any
    (wb as any)[target.prop] = rows;
    writeWorkbook(wb);
    res.json({ rows });
  });

  // --- SLA Warning Duration Parameters (Admin only) ---
  app.put('/api/sla', requireAuth, requireAdmin, (req, res) => {
    const queryWarningDays = Math.max(1, Number(req.body?.queryWarningDays) || 5);
    const queryCriticalDays = Math.max(queryWarningDays + 1, Number(req.body?.queryCriticalDays) || 10);
    const draftWarningDays = Math.max(1, Number(req.body?.draftWarningDays) || 3);
    const draftCriticalDays = Math.max(draftWarningDays + 1, Number(req.body?.draftCriticalDays) || 7);

    const wb = readWorkbook();
    const slaSettings: SlaSettings = {
      queryWarningDays,
      queryCriticalDays,
      draftWarningDays,
      draftCriticalDays,
    };
    wb.slaSettings = slaSettings;
    writeWorkbook(wb);
    res.json({ slaSettings });
  });

  // --- Load 60 Corporate Examples (Admin only) ---
  app.post('/api/admin/seed-samples', requireAuth, requireAdmin, (_req, res) => {
    const wb = readWorkbook();
    const seeded = generate60SampleRecords();
    wb.drafts = seeded.drafts;
    wb.queries = seeded.queries;
    wb.requests = seeded.requests;
    wb.sqlStagingSource = seeded.sqlStagingSource;
    wb.querySeqCounter = Math.max(wb.querySeqCounter || 0, seeded.querySeqCounter);
    wb.requestSeqCounter = Math.max(wb.requestSeqCounter || 0, seeded.requestSeqCounter);
    writeWorkbook(wb);
    res.json({ workbook: wb });
  });

  // --- Admin Field Schemas / Data Dictionary ---
  app.put('/api/admin/field-schemas', requireAuth, requireAdmin, (req, res) => {
    const rows = Array.isArray(req.body?.fieldSchemas) ? (req.body.fieldSchemas as FieldSchemaRule[]) : null;
    if (!rows) {
      res.status(400).json({ error: 'fieldSchemas array is required.' });
      return;
    }
    const wb = readWorkbook();
    wb.fieldSchemas = rows.map((r, i) => ({
      id: safeText(r.id).trim() || `fs-${Date.now()}-${i}`,
      sheet: safeText(r.sheet).trim() || 'General',
      fieldName: safeText(r.fieldName).trim() || 'Field',
      dataType: (['Text', 'Chart / Lookup', 'Date', 'Number / Amount'].includes(r.dataType) ? r.dataType : 'Text'),
      maxDigitsOrLimit: safeText(r.maxDigitsOrLimit).trim(),
      exigible: Boolean(r.exigible),
      visibleTo: safeText(r.visibleTo).trim() || 'All Permitted Users',
    }));
    writeWorkbook(wb);
    res.json({ fieldSchemas: wb.fieldSchemas });
  });

  // --- Public Brand Config (for Login Screen Group/Company Logo) ---
  app.get('/api/brand-public', (_req, res) => {
    const wb = readWorkbook();
    res.json({ brandConfig: wb.brandConfig });
  });

  // --- Admin Brand Config & Asset Uploads (Group Logo + Company Logo + Air/Maritime/Terre Transport Photos) ---
  app.put('/api/admin/brand-config', requireAuth, requireAdmin, (req, res) => {
    const wb = readWorkbook();
    wb.brandConfig = {
      ...wb.brandConfig,
      groupName: safeText(req.body?.groupName).trim() || wb.brandConfig.groupName || 'FinLedger Corporate Group',
      companyName: safeText(req.body?.companyName).trim() || wb.brandConfig.companyName,
      tagline: safeText(req.body?.tagline).trim() || wb.brandConfig.tagline,
    };
    writeWorkbook(wb);
    res.json({ brandConfig: wb.brandConfig });
  });

  app.post('/api/admin/brand-assets', requireAuth, requireAdmin, (req, res) => {
    const slot = safeText(req.body?.slot).trim();
    const base64Data = safeText(req.body?.base64Data);
    if (!['group_logo', 'logo', 'air', 'maritime', 'terre'].includes(slot) || !base64Data) {
      res.status(400).json({ error: 'Valid asset slot (group_logo, logo, air, maritime, terre) and image data are required.' });
      return;
    }

    const match = base64Data.match(/^data:image\/(png|jpeg|jpg|webp|gif);base64,(.+)$/i);
    if (!match) {
      res.status(400).json({ error: 'Only PNG, JPEG, WEBP, or GIF images are supported.' });
      return;
    }

    const ext = match[1].toLowerCase() === 'jpeg' ? 'jpg' : match[1].toLowerCase();
    const buffer = Buffer.from(match[2], 'base64');
    if (buffer.length === 0 || buffer.length > 5 * 1024 * 1024) {
      res.status(400).json({ error: 'Image size must be between 1 byte and 5 MB.' });
      return;
    }

    const fileName = `${slot}_${Date.now()}.${ext}`;
    const resolved = path.resolve(BRAND_DIR, fileName);
    if (!resolved.startsWith(BRAND_DIR + path.sep)) {
      res.status(400).json({ error: 'Invalid destination path.' });
      return;
    }

    fs.writeFileSync(resolved, buffer);
    const assetUrl = `/api/brand-assets/${fileName}`;

    const wb = readWorkbook();
    if (slot === 'group_logo') wb.brandConfig.groupLogoUrl = assetUrl;
    if (slot === 'logo') wb.brandConfig.logoUrl = assetUrl;
    if (slot === 'air') wb.brandConfig.airImageUrl = assetUrl;
    if (slot === 'maritime') wb.brandConfig.maritimeImageUrl = assetUrl;
    if (slot === 'terre') wb.brandConfig.terreImageUrl = assetUrl;
    writeWorkbook(wb);

    res.json({ assetUrl, brandConfig: wb.brandConfig });
  });

  app.get('/api/brand-assets/:fileName', (req, res) => {
    const rawName = path.basename(safeText(req.params.fileName));
    if (!/^(group_logo|logo|air|maritime|terre)_[0-9]+\.(png|jpg|webp|gif)$/i.test(rawName)) {
      res.status(400).json({ error: 'Invalid brand asset name.' });
      return;
    }
    const resolved = path.resolve(BRAND_DIR, rawName);
    if (!resolved.startsWith(BRAND_DIR + path.sep) || !fs.existsSync(resolved)) {
      res.status(404).json({ error: 'Brand asset not found.' });
      return;
    }
    const ext = path.extname(rawName).toLowerCase();
    const mime =
      ext === '.png' ? 'image/png' : ext === '.webp' ? 'image/webp' : ext === '.gif' ? 'image/gif' : 'image/jpeg';
    res.setHeader('Content-Type', mime);
    res.setHeader('Cache-Control', 'public, max-age=3600');
    fs.createReadStream(resolved).pipe(res);
  });

  // --- Admin Behavior Settings (Insertion Order & Screen After Add) ---
  app.put('/api/admin/behavior', requireAuth, requireAdmin, (req, res) => {
    const newItemPosition = req.body?.newItemPosition === 'end' ? 'end' : 'start';
    const allowedTargets = ['stay', 'dashboard', 'query_followup', 'draft', 'request_followup'] as const;
    const rawTarget = safeText(req.body?.postAddTargetScreen).trim();
    const postAddTargetScreen = allowedTargets.includes(rawTarget as AppBehaviorSettings['postAddTargetScreen'])
      ? (rawTarget as AppBehaviorSettings['postAddTargetScreen'])
      : 'stay';

    const wb = readWorkbook();
    const behaviorSettings: AppBehaviorSettings = { newItemPosition, postAddTargetScreen };
    wb.behaviorSettings = behaviorSettings;
    writeWorkbook(wb);
    res.json({ behaviorSettings });
  });

  // --- Admin Scenario Matrix Rules (Unified Rules & Field Controls per Concern + Type Query/Request/Draft) ---
  app.put('/api/admin/scenario-matrix', requireAuth, requireAdmin, (req, res) => {
    const rawRules = Array.isArray(req.body?.scenarioMatrix)
      ? (req.body.scenarioMatrix as ScenarioMatrixRule[])
      : null;
    if (!rawRules) {
      res.status(400).json({ error: 'scenarioMatrix array is required.' });
      return;
    }
    const normMode = (v: unknown) => (v === 'optional' || v === 'hidden' ? v : 'required');
    const allowedDataTypes: FieldDataType[] = [
      'Text',
      'Long Text',
      'Chart / Lookup',
      'Dropdown List',
      'Email List',
      'Date',
      'Number / Amount',
      'PDF / File',
      'Boolean / Flag',
    ];
    const cleaned: ScenarioMatrixRule[] = rawRules.map((r, i) => {
      const cleanMeta: Partial<Record<ScenarioCellKey, { dataType?: FieldDataType; maxDigitsOrLimit?: string }>> = {};
      if (r.fieldMetadata && typeof r.fieldMetadata === 'object') {
        for (const [k, v] of Object.entries(r.fieldMetadata)) {
          if (v && typeof v === 'object') {
            cleanMeta[k as ScenarioCellKey] = {
              dataType: allowedDataTypes.includes(v.dataType as FieldDataType) ? (v.dataType as FieldDataType) : undefined,
              maxDigitsOrLimit: safeText(v.maxDigitsOrLimit).trim() || undefined,
            };
          }
        }
      }
      return {
        id: safeText(r.id).trim() || `sm-${Date.now()}-${i}`,
        concern: safeText(r.concern).trim() || undefined,
        typeQuery: safeText(r.typeQuery).trim() || 'Rate Discrepancy',
        appliesTo:
          r.appliesTo === 'Query' || r.appliesTo === 'Request' || r.appliesTo === 'Draft'
            ? r.appliesTo
            : 'Both',
        visibleTo: safeText(r.visibleTo).trim() || 'All Users',
        cells: {
          browseLinkPdf: normMode(r.cells?.browseLinkPdf),
          company: normMode(r.cells?.company),
          supplier: normMode(r.cells?.supplier),
          responsable: normMode(r.cells?.responsable),
          followUpTarget: normMode(r.cells?.followUpTarget),
          nInvoice: normMode(r.cells?.nInvoice),
          dateInvoice: normMode(r.cells?.dateInvoice),
          amount: normMode(r.cells?.amount),
          jobNumber: normMode(r.cells?.jobNumber),
          typeCharge: normMode(r.cells?.typeCharge),
          lineAmount: normMode(r.cells?.lineAmount),
          differenceAmount: normMode(r.cells?.differenceAmount),
          comment: normMode(r.cells?.comment),
          refAZ: normMode(r.cells?.refAZ),
        },
        ...(Object.keys(cleanMeta).length > 0 ? { fieldMetadata: cleanMeta } : {}),
      };
    });
    const wb = readWorkbook();
    wb.scenarioMatrix = cleaned;
    writeWorkbook(wb);
    res.json({ scenarioMatrix: wb.scenarioMatrix });
  });

  // --- Admin Table Import Endpoint (CSV / Excel / JSON mapped rows) ---
  app.post('/api/admin/import/:tableKey', requireAuth, requireAdmin, (req: AuthedRequest, res) => {
    const tableKey = safeText(req.params.tableKey).trim();
    const rawRows = Array.isArray(req.body?.rows) ? (req.body.rows as Record<string, unknown>[]) : null;
    if (!rawRows || rawRows.length === 0) {
      res.status(400).json({ error: 'Imported file contains no rows.' });
      return;
    }

    const pick = (r: Record<string, unknown>, ...keys: string[]): string => {
      const entries = Object.entries(r);
      for (const k of keys) {
        const direct = r[k];
        if (direct !== undefined && direct !== null && String(direct).trim() !== '') {
          return String(direct).trim();
        }
        const found = entries.find(([ek]) => ek.toLowerCase().replace(/[^a-z0-9]/g, '') === k.toLowerCase().replace(/[^a-z0-9]/g, ''));
        if (found && found[1] !== undefined && found[1] !== null && String(found[1]).trim() !== '') {
          return String(found[1]).trim();
        }
      }
      return '';
    };

    const wb = readWorkbook();
    const norm = (v: unknown) => String(v ?? '').trim().toLowerCase();
    const skippedReasons: string[] = [];
    let importedCount = 0;
    let ignoredCount = 0;
    let rejectedCount = 0;

    const addUnique = <T extends Record<string, unknown>>(
      existing: T[],
      candidates: T[],
      keysFn: (row: T) => { key: string; label: string }[],
      requiredCheck: (row: T) => string | null,
      prepend = false
    ): T[] => {
      const seenSets = new Map<string, Set<string>>();
      const mark = (k: string, val: string) => {
        if (!val) return;
        let s = seenSets.get(k);
        if (!s) {
          s = new Set<string>();
          seenSets.set(k, s);
        }
        s.add(val);
      };
      const has = (k: string, val: string) => Boolean(val && seenSets.get(k)?.has(val));

      for (const ex of existing) {
        for (const pair of keysFn(ex)) {
          if (pair.key) mark(pair.label, pair.key);
        }
      }

      const accepted: T[] = [];
      for (const row of candidates) {
        const reqErr = requiredCheck(row);
        if (reqErr) {
          rejectedCount++;
          if (skippedReasons.length < 40) skippedReasons.push(`Rejected: ${reqErr}`);
          continue;
        }
        const pairs = keysFn(row);
        const dupHit = pairs.find((p) => p.key && has(p.label, p.key));
        if (dupHit) {
          ignoredCount++;
          if (skippedReasons.length < 40) {
            skippedReasons.push(`Duplicate ignored (${dupHit.label}): ${dupHit.key}`);
          }
          continue;
        }
        for (const pair of pairs) {
          if (pair.key) mark(pair.label, pair.key);
        }
        accepted.push(row);
      }
      importedCount = accepted.length;
      return prepend ? [...accepted, ...existing] : [...existing, ...accepted];
    };

    if (tableKey === 'drafts') {
      const mapped: DraftRecord[] = rawRows.map((r, idx) => ({
        id: pick(r, 'id') || `drf-imp-${Date.now()}-${idx}`,
        company: pick(r, 'company', 'co'),
        supplier: pick(r, 'supplier'),
        invoiceCreditNo: pick(r, 'invoiceCreditNo', 'invoicecreditn', 'ninvoice', 'ninv'),
        refAZ: pick(r, 'refAZ', 'refaz') || `AZ-IMP-${Date.now().toString().slice(-4)}-${idx + 1}`,
        directLink: pick(r, 'directLink', 'pdfpath', 'pdf') || 'C:\\FinLedger\\Imported\\draft.pdf',
        amount: Number(pick(r, 'amount')) || 0,
        jobNumber: pick(r, 'jobNumber', 'jobn'),
        statut: pick(r, 'statut', 'status') || 'New',
        comment: pick(r, 'comment') || 'Imported record from Admin batch upload into Draft table.',
        createdAt: pick(r, 'createdAt', 'created') || new Date().toISOString(),
        createdBy: req.user!.displayName,
        statusHistory: [
          {
            id: `sh-imp-${Date.now()}-${idx}`,
            fromStatus: 'Imported',
            toStatus: pick(r, 'statut', 'status') || 'New',
            changedAt: formatDateTime(new Date()),
            changedBy: req.user!.displayName,
            note: 'Admin CSV/Excel/JSON import',
          },
        ],
      }));
      wb.drafts = addUnique(
        wb.drafts as unknown as Record<string, unknown>[],
        mapped as unknown as Record<string, unknown>[],
        (d) => [
          { label: 'id', key: norm(d.id) },
          { label: 'refAZ', key: norm(d.refAZ) },
          {
            label: 'supplier+invoice',
            key: norm(d.supplier) && norm(d.invoiceCreditNo) ? `${norm(d.supplier)}|${norm(d.invoiceCreditNo)}` : '',
          },
        ],
        (d) => (!norm(d.company) && !norm(d.supplier) && !norm(d.invoiceCreditNo) ? 'Missing company, supplier and invoice' : null),
        true
      ) as unknown as DraftRecord[];
    } else if (tableKey === 'queries') {
      const mapped: QueryLineRecord[] = rawRows.map((r, idx) => ({
        id: pick(r, 'id') || `ql-imp-${Date.now()}-${idx}`,
        idQuery: pick(r, 'idQuery', 'idquery') || generateQueryId((wb.querySeqCounter || 0) + idx + 1),
        dateHourQuery: pick(r, 'dateHourQuery', 'dateandhourquery', 'date') || formatDateTime(new Date()),
        company: pick(r, 'company', 'co'),
        supplier: pick(r, 'supplier'),
        team: pick(r, 'team') || 'Finance',
        responsable: pick(r, 'responsable', 'resp') || req.user!.displayName,
        numberInvoicesQuery: Number(pick(r, 'numberInvoicesQuery', 'numberinvoicesquery')) || 1,
        browseLinkPdf: pick(r, 'browseLinkPdf', 'browselinktoselectpdf', 'pdf') || 'Imported_Query.pdf',
        nInvoice: pick(r, 'nInvoice', 'ninvoice', 'ninv'),
        dateInvoice: pick(r, 'dateInvoice', 'dateinvoice') || new Date().toISOString().slice(0, 10),
        amount: Number(pick(r, 'amount')) || 0,
        typeQuery: pick(r, 'typeQuery', 'typequery') || 'Rate Discrepancy',
        concern: pick(r, 'concern') || undefined,
        refAZ: pick(r, 'refAZ', 'refaz') || undefined,
        jobNumber: pick(r, 'jobNumber', 'jobnumber', 'jobn'),
        typeCharge: pick(r, 'typeCharge', 'typecharge', 'chargetype'),
        differenceAmount: Number(pick(r, 'differenceAmount', 'differenceamount', 'diff', 'variance')) || 0,
        comment: pick(r, 'comment') || 'Imported query audit record from Admin table import tool.',
        statut: pick(r, 'statut', 'status') || 'New',
        createdBy: req.user!.displayName,
        statusHistory: [
          {
            id: `sh-qimp-${Date.now()}-${idx}`,
            fromStatus: 'Imported',
            toStatus: pick(r, 'statut', 'status') || 'New',
            changedAt: formatDateTime(new Date()),
            changedBy: req.user!.displayName,
            note: 'Admin CSV/Excel/JSON import',
          },
        ],
      }));
      wb.queries = addUnique(
        wb.queries as unknown as Record<string, unknown>[],
        mapped as unknown as Record<string, unknown>[],
        (q) => [
          { label: 'id', key: norm(q.id) },
          {
            label: 'supplier+invoice',
            key: norm(q.supplier) && norm(q.nInvoice) ? `${norm(q.supplier)}|${norm(q.nInvoice)}` : '',
          },
          {
            label: 'idQuery+invoice',
            key: norm(q.idQuery) && norm(q.nInvoice) ? `${norm(q.idQuery)}|${norm(q.nInvoice)}` : '',
          },
        ],
        (q) => (!norm(q.company) && !norm(q.supplier) && !norm(q.nInvoice) ? 'Missing company, supplier and invoice' : null),
        true
      ) as unknown as QueryLineRecord[];
    } else if (tableKey === 'requests') {
      const mapped: RequestLineRecord[] = rawRows.map((r, idx) => ({
        id: pick(r, 'id') || `rq-imp-${Date.now()}-${idx}`,
        idRequest: pick(r, 'idRequest', 'idrequest') || generateRequestId((wb.requestSeqCounter || 0) + idx + 1),
        dateHourRequest: pick(r, 'dateHourRequest', 'datehour', 'date') || formatDateTime(new Date()),
        company: pick(r, 'company', 'co'),
        supplier: pick(r, 'supplier'),
        team: pick(r, 'team') || 'Finance',
        responsable: pick(r, 'responsable', 'resp') || req.user!.displayName,
        numberDocuments: Number(pick(r, 'numberDocuments', 'docs')) || 1,
        browseLinkPdf: pick(r, 'browseLinkPdf', 'pdf') || 'Imported_Request.pdf',
        nInvoice: pick(r, 'nInvoice', 'ninvoice', 'ninv'),
        dateInvoice: pick(r, 'dateInvoice', 'dateinvoice') || new Date().toISOString().slice(0, 10),
        amount: Number(pick(r, 'amount')) || 0,
        typeRequest: pick(r, 'typeRequest', 'typerequest') || 'Credit Note Requested',
        concern: pick(r, 'concern') || undefined,
        refAZ: pick(r, 'refAZ', 'refaz') || undefined,
        jobNumber: pick(r, 'jobNumber', 'jobnumber', 'jobn'),
        typeCharge: pick(r, 'typeCharge', 'typecharge'),
        differenceAmount: Number(pick(r, 'differenceAmount', 'differenceamount', 'variance')) || 0,
        comment: pick(r, 'comment') || 'Imported request audit record from Admin table import tool.',
        statut: pick(r, 'statut', 'status') || 'New',
        createdBy: req.user!.displayName,
        statusHistory: [
          {
            id: `sh-rimp-${Date.now()}-${idx}`,
            fromStatus: 'Imported',
            toStatus: pick(r, 'statut', 'status') || 'New',
            changedAt: formatDateTime(new Date()),
            changedBy: req.user!.displayName,
            note: 'Admin CSV/Excel/JSON import',
          },
        ],
      }));
      wb.requests = addUnique(
        (wb.requests || []) as unknown as Record<string, unknown>[],
        mapped as unknown as Record<string, unknown>[],
        (q) => [
          { label: 'id', key: norm(q.id) },
          {
            label: 'supplier+invoice',
            key: norm(q.supplier) && norm(q.nInvoice) ? `${norm(q.supplier)}|${norm(q.nInvoice)}` : '',
          },
          {
            label: 'idRequest+invoice',
            key: norm(q.idRequest) && norm(q.nInvoice) ? `${norm(q.idRequest)}|${norm(q.nInvoice)}` : '',
          },
        ],
        (q) => (!norm(q.company) && !norm(q.supplier) && !norm(q.nInvoice) ? 'Missing company, supplier and invoice' : null),
        true
      ) as unknown as RequestLineRecord[];
    } else if (tableKey === 'suppliers') {
      const mapped = rawRows.map((r, idx) => ({
        id: pick(r, 'id') || `sup-imp-${Date.now()}-${idx}`,
        company: pick(r, 'company'),
        supplierName: pick(r, 'supplierName', 'supplier'),
        email: pick(r, 'email'),
        codeAzyra: pick(r, 'codeAzyra', 'codeazyra', 'code'),
      }));
      wb.suppliers = addUnique(
        wb.suppliers as unknown as Record<string, unknown>[],
        mapped as unknown as Record<string, unknown>[],
        (x) => [
          { label: 'id', key: norm(x.id) },
          { label: 'supplier', key: norm(x.supplierName) },
          {
            label: 'company+supplier',
            key: norm(x.company) && norm(x.supplierName) ? `${norm(x.company)}|${norm(x.supplierName)}` : '',
          },
          { label: 'codeAzyra', key: norm(x.codeAzyra) },
        ],
        (x) => (!norm(x.supplierName) ? 'Missing supplier name' : null)
      ) as unknown as typeof wb.suppliers;
    } else if (tableKey === 'companies') {
      const mapped = rawRows.map((r, idx) => ({
        id: pick(r, 'id') || `cmp-imp-${Date.now()}-${idx}`,
        company: pick(r, 'company', 'name'),
        codeAzyra: pick(r, 'codeAzyra', 'codeazyra', 'code'),
      }));
      wb.companies = addUnique(
        wb.companies as unknown as Record<string, unknown>[],
        mapped as unknown as Record<string, unknown>[],
        (x) => [
          { label: 'id', key: norm(x.id) },
          { label: 'company', key: norm(x.company) },
          { label: 'codeAzyra', key: norm(x.codeAzyra) },
        ],
        (x) => (!norm(x.company) ? 'Missing company name' : null)
      ) as unknown as typeof wb.companies;
    } else if (tableKey === 'responsible') {
      const mapped = rawRows.map((r, idx) => ({
        id: pick(r, 'id') || `rsp-imp-${Date.now()}-${idx}`,
        team: pick(r, 'team'),
        responsible: pick(r, 'responsible', 'responsable', 'name'),
        email: pick(r, 'email'),
      }));
      wb.responsible = addUnique(
        wb.responsible as unknown as Record<string, unknown>[],
        mapped as unknown as Record<string, unknown>[],
        (x) => [
          { label: 'id', key: norm(x.id) },
          { label: 'responsible', key: norm(x.responsible) },
        ],
        (x) => (!norm(x.responsible) ? 'Missing responsible name' : null)
      ) as unknown as typeof wb.responsible;
    } else if (tableKey === 'teams') {
      const mapped = rawRows.map((r, idx) => ({
        id: pick(r, 'id') || `tm-imp-${Date.now()}-${idx}`,
        company: pick(r, 'company', 'team'),
        codeAzyra: pick(r, 'codeAzyra', 'codeazyra', 'code'),
      }));
      wb.teams = addUnique(
        wb.teams as unknown as Record<string, unknown>[],
        mapped as unknown as Record<string, unknown>[],
        (x) => [
          { label: 'id', key: norm(x.id) },
          { label: 'codeAzyra', key: norm(x.codeAzyra) },
          {
            label: 'company+code',
            key: norm(x.company) && norm(x.codeAzyra) ? `${norm(x.company)}|${norm(x.codeAzyra)}` : '',
          },
        ],
        (x) => (!norm(x.company) && !norm(x.codeAzyra) ? 'Missing team company/code' : null)
      ) as unknown as typeof wb.teams;
    } else if (tableKey === 'chargeTypes') {
      const mapped = rawRows.map((r, idx) => ({
        id: pick(r, 'id') || `ct-imp-${Date.now()}-${idx}`,
        typeCharge: pick(r, 'typeCharge', 'typecharge'),
        typeDisperancy: pick(r, 'typeDisperancy', 'typedisperancy', 'discrepancy'),
      }));
      wb.chargeTypes = addUnique(
        wb.chargeTypes as unknown as Record<string, unknown>[],
        mapped as unknown as Record<string, unknown>[],
        (x) => [
          { label: 'id', key: norm(x.id) },
          { label: 'typeCharge', key: norm(x.typeCharge) },
        ],
        (x) => (!norm(x.typeCharge) ? 'Missing typeCharge' : null)
      ) as unknown as typeof wb.chargeTypes;
    } else if (tableKey === 'queryTypes') {
      const mapped = rawRows.map((r, idx) => ({
        id: pick(r, 'id') || `qt-imp-${Date.now()}-${idx}`,
        concern: pick(r, 'concern') || 'Ops',
        typeQuery: pick(r, 'typeQuery', 'typequery'),
      }));
      wb.queryTypes = addUnique(
        wb.queryTypes as unknown as Record<string, unknown>[],
        mapped as unknown as Record<string, unknown>[],
        (x) => [
          { label: 'id', key: norm(x.id) },
          { label: 'typeQuery', key: norm(x.typeQuery) },
          { label: 'concern+typeQuery', key: `${norm(x.concern)}|${norm(x.typeQuery)}` },
        ],
        (x) => (!norm(x.typeQuery) ? 'Missing typeQuery' : null)
      ) as unknown as typeof wb.queryTypes;
    } else if (tableKey === 'statuses') {
      const mapped = rawRows.map((r, idx) => ({
        id: pick(r, 'id') || `st-imp-${Date.now()}-${idx}`,
        typeStatut: pick(r, 'typeStatut', 'typestatut', 'status', 'statut'),
        requireComment: pick(r, 'requireComment') ? pick(r, 'requireComment').toLowerCase() !== 'false' : true,
        minCommentChars: Number(pick(r, 'minCommentChars')) || 25,
        requireRefAz:
          pick(r, 'requireRefAz').toLowerCase() === 'true' ||
          pick(r, 'typeStatut', 'typestatut', 'status').toLowerCase() === 'drafted',
      }));
      wb.statuses = addUnique(
        wb.statuses as unknown as Record<string, unknown>[],
        mapped as unknown as Record<string, unknown>[],
        (x) => [
          { label: 'id', key: norm(x.id) },
          { label: 'status', key: norm(x.typeStatut) },
        ],
        (x) => (!norm(x.typeStatut) ? 'Missing status name' : null)
      ) as unknown as typeof wb.statuses;
    } else if (
      tableKey === 'unposted' ||
      tableKey === 'identificationIE' ||
      tableKey === 'identificationUK' ||
      tableKey === 'identificationEFS'
    ) {
      const mapped = rawRows.map((r, idx) => ({
        ...(r as Record<string, unknown>),
        id: pick(r, 'id') || `${tableKey}-imp-${Date.now()}-${idx}`,
      }));
      const curList = (wb[tableKey] || []) as unknown as Record<string, unknown>[];
      const nextList = addUnique(
        curList,
        mapped,
        (x) => [
          { label: 'id', key: norm(x.id) },
          {
            label: 'company+ourRef+theirRef',
            key:
              norm(x.OurReference) || norm(x.TheirReference)
                ? `${norm(x.CompanyCode)}|${norm(x.OurReference)}|${norm(x.TheirReference)}`
                : '',
          },
        ],
        (x) => (!norm(x.OurReference) && !norm(x.TheirReference) ? 'Missing OurReference / TheirReference' : null)
      );
      (wb as unknown as Record<string, unknown>)[tableKey] = nextList;
    } else {
      res.status(400).json({ error: `Unsupported import table "${tableKey}".` });
      return;
    }

    writeWorkbook(wb);
    res.json({ ok: true, importedCount, ignoredCount, rejectedCount, skippedReasons, workbook: wb });
  });

  // --- Internal Dated Dataset Snapshots Vault (Save / Rename / Activate as Working Dataset / Delete) ---
  app.get('/api/snapshots', requireAuth, (_req, res) => {
    const wb = readWorkbook();
    res.json({
      savedSnapshots: wb.savedSnapshots || [],
      activeSnapshotId: wb.activeSnapshotId || '',
    });
  });

  app.post('/api/snapshots', requireAuth, (req: AuthedRequest, res) => {
    const wb = readWorkbook();
    const nowIso = new Date().toISOString();
    const dateTag = safeText(req.body?.dateTag).trim() || nowIso.slice(0, 10);
    const name =
      safeText(req.body?.name).trim() ||
      `Snapshot ${dateTag} (${nowIso.slice(11, 16)})`;

    const snap: DatasetSnapshot = {
      id: `snap-${crypto.randomUUID()}`,
      name,
      savedAt: formatDateTime(new Date()),
      dateTag,
      summary: `${wb.drafts.length} Drafts · ${wb.queries.length} Queries · ${(wb.requests || []).length} Requests`,
      data: {
        drafts: JSON.parse(JSON.stringify(wb.drafts)),
        queries: JSON.parse(JSON.stringify(wb.queries)),
        requests: JSON.parse(JSON.stringify(wb.requests || [])),
        unposted: JSON.parse(JSON.stringify(wb.unposted)),
        identificationIE: JSON.parse(JSON.stringify(wb.identificationIE)),
        identificationUK: JSON.parse(JSON.stringify(wb.identificationUK)),
        identificationEFS: JSON.parse(JSON.stringify(wb.identificationEFS)),
        querySeqCounter: wb.querySeqCounter,
        requestSeqCounter: wb.requestSeqCounter || 0,
      },
    };
    wb.savedSnapshots = [snap, ...(wb.savedSnapshots || [])];
    wb.activeSnapshotId = snap.id;
    writeWorkbook(wb);
    res.status(201).json({
      snapshot: snap,
      savedSnapshots: wb.savedSnapshots,
      activeSnapshotId: wb.activeSnapshotId,
    });
  });

  app.patch('/api/snapshots/:id', requireAuth, (req, res) => {
    const name = safeText(req.body?.name).trim();
    if (!name) {
      res.status(400).json({ error: 'Snapshot name cannot be empty.' });
      return;
    }
    const wb = readWorkbook();
    const list = wb.savedSnapshots || [];
    const idx = list.findIndex((s) => s.id === req.params.id);
    if (idx === -1) {
      res.status(404).json({ error: 'Dataset snapshot not found.' });
      return;
    }
    list[idx] = { ...list[idx], name };
    wb.savedSnapshots = list;
    writeWorkbook(wb);
    res.json({ snapshot: list[idx], savedSnapshots: list });
  });

  app.post('/api/snapshots/:id/activate', requireAuth, (req: AuthedRequest, res) => {
    const wb = readWorkbook();
    const list = wb.savedSnapshots || [];
    const snap = list.find((s) => s.id === req.params.id);
    if (!snap) {
      res.status(404).json({ error: 'Dataset snapshot not found.' });
      return;
    }
    wb.drafts = JSON.parse(JSON.stringify(snap.data.drafts || []));
    wb.queries = JSON.parse(JSON.stringify(snap.data.queries || []));
    wb.requests = JSON.parse(JSON.stringify(snap.data.requests || []));
    wb.unposted = JSON.parse(JSON.stringify(snap.data.unposted || []));
    wb.identificationIE = JSON.parse(JSON.stringify(snap.data.identificationIE || []));
    wb.identificationUK = JSON.parse(JSON.stringify(snap.data.identificationUK || []));
    wb.identificationEFS = JSON.parse(JSON.stringify(snap.data.identificationEFS || []));
    wb.querySeqCounter = snap.data.querySeqCounter || wb.querySeqCounter;
    wb.requestSeqCounter = snap.data.requestSeqCounter || wb.requestSeqCounter || 0;
    wb.activeSnapshotId = snap.id;
    writeWorkbook(wb);
    res.json({ workbook: filterWorkbookForUser(wb, req.user!) });
  });

  app.delete('/api/snapshots/:id', requireAuth, (req, res) => {
    const wb = readWorkbook();
    const list = wb.savedSnapshots || [];
    const nextList = list.filter((s) => s.id !== req.params.id);
    if (nextList.length === list.length) {
      res.status(404).json({ error: 'Dataset snapshot not found.' });
      return;
    }
    wb.savedSnapshots = nextList;
    if (wb.activeSnapshotId === req.params.id) {
      wb.activeSnapshotId = nextList[0]?.id || '';
    }
    writeWorkbook(wb);
    res.json({ savedSnapshots: nextList, activeSnapshotId: wb.activeSnapshotId });
  });

  // --- EDI Transaction Retry ---
  app.post('/api/edi/:id/retry', requireAuth, (req, res) => {
    const wb = readWorkbook();
    const list = wb.ediTransactions || createInitialEdiTransactions();
    const idx = list.findIndex((t) => t.id === req.params.id);
    if (idx === -1) {
      res.status(404).json({ error: 'EDI transaction not found.' });
      return;
    }
    const prev = list[idx];
    list[idx] = {
      ...prev,
      status: 'Processed',
      ackStatus: '997 Accepted (Retried)',
      errorCode: undefined,
      retryCount: (prev.retryCount || 0) + 1,
      durationMs: Math.min(480, Math.max(180, Math.round((prev.durationMs || 400) / 2))),
      transmittedAt: formatDateTime(new Date()),
    };
    wb.ediTransactions = list;
    writeWorkbook(wb);
    res.json({ transaction: list[idx], ediTransactions: list });
  });

  // --- Executive Decisions Actions ---
  app.patch('/api/decisions/:id', requireAuth, (req: AuthedRequest, res) => {
    const status = safeText(req.body?.status).trim() as DecisionRecord['status'];
    const allowed: DecisionRecord['status'][] = [
      'Pending',
      'Approved',
      'Rejected',
      'Escalated',
      'Deferred',
      'Info Requested',
    ];
    if (!allowed.includes(status)) {
      res.status(400).json({ error: 'Invalid decision status.' });
      return;
    }
    const note = safeText(req.body?.decisionNote).trim();
    const wb = readWorkbook();
    const list = wb.decisions || createInitialDecisions();
    const idx = list.findIndex((d) => d.id === req.params.id);
    if (idx === -1) {
      res.status(404).json({ error: 'Decision record not found.' });
      return;
    }
    list[idx] = {
      ...list[idx],
      status,
      decisionNote: note || list[idx].decisionNote,
      updatedAt: formatDateTime(new Date()),
      updatedBy: req.user!.displayName,
    };
    wb.decisions = list;
    writeWorkbook(wb);
    res.json({ decision: list[idx], decisions: list });
  });

  // --- Admin Database Direct Binary .MDB File Export & Active Data Reset ---
  app.get('/api/admin/mdb/export-file', requireAuth, requireAdmin, (_req, res) => {
    const wb = readWorkbook();
    const mdbBytes = buildWorkbookMdbBytes(wb);
    const dateStr = new Date().toISOString().slice(0, 10);
    res.setHeader('Content-Type', 'application/x-msaccess');
    res.setHeader('Content-Disposition', `attachment; filename="FinLedger_Database_${dateStr}.mdb"`);
    res.send(Buffer.from(mdbBytes));
  });

  app.post('/api/admin/data/clear-active', requireAuth, requireAdmin, (req: AuthedRequest, res) => {
    const includeMasterData = Boolean(req.body?.includeMasterData);
    const wb = readWorkbook();
    wb.drafts = [];
    wb.queries = [];
    wb.requests = [];
    wb.unposted = [];
    wb.identificationIE = [];
    wb.identificationUK = [];
    wb.identificationEFS = [];
    wb.ediTransactions = [];
    wb.decisions = [];
    wb.querySeqCounter = 0;
    wb.requestSeqCounter = 0;
    wb.activeSnapshotId = '';
    if (includeMasterData) {
      wb.suppliers = [];
      wb.responsible = [];
    }
    writeWorkbook(wb);
    res.json({ ok: true, workbook: filterWorkbookForUser(wb, req.user!) });
  });

  // --- Admin Database + PDFs Archive Export & MS Access (.mdb) Import ---
  app.get('/api/admin/mdb/export', requireAuth, requireAdmin, (_req, res) => {
    const wb = readWorkbook();
    const mdbBuffer = Buffer.from(buildWorkbookMdbBytes(wb));
    const toCsv = (headers: string[], rows: (string | number | boolean | undefined)[][]) => {
      const esc = (v: unknown) => {
        const s = String(v ?? '');
        return /[",\n\r]/.test(s) ? `"${s.replace(/"/g, '""')}"` : s;
      };
      return [headers.map(esc).join(','), ...rows.map((r) => r.map(esc).join(','))].join('\r\n');
    };

    const historyRows: (string | number)[][] = [];
    for (const q of wb.queries) {
      for (const h of q.statusHistory || []) {
        historyRows.push([q.idQuery, q.nInvoice, h.changedAt, h.fromStatus, h.toStatus, h.changedBy, h.note || '']);
      }
    }
    for (const r of wb.requests || []) {
      for (const h of r.statusHistory || []) {
        historyRows.push([r.idRequest, r.nInvoice, h.changedAt, h.fromStatus, h.toStatus, h.changedBy, h.note || '']);
      }
    }
    for (const d of wb.drafts) {
      for (const h of d.statusHistory || []) {
        historyRows.push([d.refAZ, d.invoiceCreditNo, h.changedAt, h.fromStatus, h.toStatus, h.changedBy, h.note || '']);
      }
    }

    const vbsBuilder = [
      `' FinLedger Access (.mdb) Generator for Windows`,
      `Dim cat, dbPath`,
      `dbPath = CreateObject("Scripting.FileSystemObject").GetParentFolderName(WScript.ScriptFullName) & "\\FinLedger_Database.mdb"`,
      `Set cat = CreateObject("ADOX.Catalog")`,
      `cat.Create "Provider=Microsoft.Jet.OLEDB.4.0;Data Source=" & dbPath`,
      `Set conn = CreateObject("ADODB.Connection")`,
      `conn.Open "Provider=Microsoft.Jet.OLEDB.4.0;Data Source=" & dbPath`,
      `conn.Execute "CREATE TABLE tblDraft (ID TEXT(64), Company TEXT(40), Supplier TEXT(120), InvoiceCreditNo TEXT(64), RefAZ TEXT(64), Amount DOUBLE, JobNumber TEXT(64), Statut TEXT(50), Comment MEMO, DirectLink MEMO, PdfFileName TEXT(200), CreatedAt TEXT(40), CreatedBy TEXT(80))"`,
      `conn.Execute "CREATE TABLE tblQueryFollowUp (ID TEXT(64), IdQuery TEXT(40), DateHourQuery TEXT(40), Company TEXT(40), Supplier TEXT(120), Team TEXT(40), Responsable TEXT(80), NInvoice TEXT(64), DateInvoice TEXT(30), Amount DOUBLE, TypeQuery TEXT(80), JobNumber TEXT(64), TypeCharge TEXT(80), DifferenceAmount DOUBLE, Comment MEMO, Statut TEXT(50), PdfFileName TEXT(200))"`,
      `conn.Execute "CREATE TABLE tblRequests (ID TEXT(64), IdRequest TEXT(40), DateHourRequest TEXT(40), Company TEXT(40), Supplier TEXT(120), Team TEXT(40), Responsable TEXT(80), NInvoice TEXT(64), DateInvoice TEXT(30), Amount DOUBLE, TypeRequest TEXT(80), JobNumber TEXT(64), TypeCharge TEXT(80), DifferenceAmount DOUBLE, Comment MEMO, Statut TEXT(50), PdfFileName TEXT(200))"`,
      `conn.Execute "CREATE TABLE tblStatusHistory (RecordRef TEXT(40), NInvoice TEXT(64), ChangedAt TEXT(40), FromStatus TEXT(50), ToStatus TEXT(50), ChangedBy TEXT(80), Note MEMO)"`,
      `MsgBox "Created " & dbPath & vbCrLf & "Use External Data -> Import Text File (CSV) in Access to load the included CSV tables.", 64, "FinLedger"`,
    ].join('\r\n');

    const entries: { zipPath: string; content: Buffer }[] = [
      { zipPath: 'FinLedger_Database.mdb', content: mdbBuffer },
      { zipPath: 'finledger_database.json', content: Buffer.from(JSON.stringify(wb, null, 2), 'utf8') },
      { zipPath: 'Create_Access_MDB.vbs', content: Buffer.from(vbsBuilder, 'utf8') },
      {
        zipPath: 'Tables_CSV/tblDraft.csv',
        content: Buffer.from(
          toCsv(
            ['ID', 'Company', 'Supplier', 'InvoiceCreditNo', 'RefAZ', 'Amount', 'JobNumber', 'Statut', 'Comment', 'DirectLink', 'PdfFileName', 'CreatedAt', 'CreatedBy'],
            wb.drafts.map((d) => [d.id, d.company, d.supplier, d.invoiceCreditNo, d.refAZ, d.amount ?? '', d.jobNumber || '', d.statut || 'New', d.comment || '', d.directLink, d.pdfFileName || '', d.createdAt, d.createdBy])
          ),
          'utf8'
        ),
      },
      {
        zipPath: 'Tables_CSV/tblQueryFollowUp.csv',
        content: Buffer.from(
          toCsv(
            ['ID', 'IdQuery', 'DateHourQuery', 'Company', 'Supplier', 'Team', 'Responsable', 'NInvoice', 'DateInvoice', 'Amount', 'TypeQuery', 'JobNumber', 'TypeCharge', 'DifferenceAmount', 'Comment', 'Statut', 'PdfFileName'],
            wb.queries.map((q) => [q.id, q.idQuery, q.dateHourQuery, q.company, q.supplier, q.team, q.responsable, q.nInvoice, q.dateInvoice, q.amount, q.typeQuery, q.jobNumber, q.typeCharge, q.differenceAmount, q.comment, q.statut, q.pdfFileName || ''])
          ),
          'utf8'
        ),
      },
      {
        zipPath: 'Tables_CSV/tblRequests_Access.csv',
        content: Buffer.from(
          toCsv(
            ['ID', 'IdRequest', 'DateHourRequest', 'Company', 'Supplier', 'Team', 'Responsable', 'NInvoice', 'DateInvoice', 'Amount', 'TypeRequest', 'JobNumber', 'TypeCharge', 'DifferenceAmount', 'Comment', 'Statut', 'PdfFileName'],
            (wb.requests || []).map((r) => [r.id, r.idRequest, r.dateHourRequest, r.company, r.supplier, r.team, r.responsable, r.nInvoice, r.dateInvoice, r.amount, r.typeRequest, r.jobNumber, r.typeCharge, r.differenceAmount, r.comment, r.statut, r.pdfFileName || ''])
          ),
          'utf8'
        ),
      },
      {
        zipPath: 'Tables_CSV/tblStatusHistory.csv',
        content: Buffer.from(
          toCsv(['RecordRef', 'NInvoice', 'ChangedAt', 'FromStatus', 'ToStatus', 'ChangedBy', 'Note'], historyRows),
          'utf8'
        ),
      },
      {
        zipPath: 'Tables_CSV/tblSuppliers.csv',
        content: Buffer.from(
          toCsv(['ID', 'Company', 'SupplierName', 'Email', 'CodeAzyra'], wb.suppliers.map((s) => [s.id, s.company, s.supplierName, s.email, s.codeAzyra])),
          'utf8'
        ),
      },
    ];

    // Include every stored PDF document under PDFs/
    if (fs.existsSync(PDF_DIR)) {
      for (const fname of fs.readdirSync(PDF_DIR)) {
        const full = path.resolve(PDF_DIR, fname);
        if (full.startsWith(PDF_DIR + path.sep) && fs.statSync(full).isFile()) {
          entries.push({ zipPath: `PDFs/${fname}`, content: fs.readFileSync(full) });
        }
      }
    }

    const zipBuffer = createZipArchive(entries);
    res.setHeader('Content-Type', 'application/zip');
    res.setHeader('Content-Disposition', 'attachment; filename="FinLedger_Database_Access_PDFs.zip"');
    res.send(zipBuffer);
  });

  app.post('/api/admin/mdb/import', requireAuth, requireAdmin, (req: AuthedRequest, res) => {
    const fileName = safeText(req.body?.fileName).trim();
    const base64Data = safeText(req.body?.base64Data);
    if (!fileName || !base64Data) {
      res.status(400).json({ error: 'Database file name and payload are required.' });
      return;
    }

    const cleanBase64 = base64Data.includes(',') ? base64Data.split(',')[1] : base64Data;
    const buffer = Buffer.from(cleanBase64, 'base64');
    if (buffer.length === 0 || buffer.length > 25 * 1024 * 1024) {
      res.status(400).json({ error: 'Database file must be between 1 byte and 25 MB.' });
      return;
    }

    const lowerName = fileName.toLowerCase();
    const wb = readWorkbook();

    if (lowerName.endsWith('.json')) {
      try {
        const parsed = JSON.parse(buffer.toString('utf8')) as Partial<WorkbookData>;
        if (Array.isArray(parsed.drafts)) wb.drafts = parsed.drafts;
        if (Array.isArray(parsed.queries)) wb.queries = parsed.queries;
        if (Array.isArray(parsed.requests)) wb.requests = parsed.requests;
        if (Array.isArray(parsed.suppliers)) wb.suppliers = parsed.suppliers;
        if (Array.isArray(parsed.companies)) wb.companies = parsed.companies;
        if (Array.isArray(parsed.teams)) wb.teams = parsed.teams;
        if (Array.isArray(parsed.responsible)) wb.responsible = parsed.responsible;
        if (Array.isArray(parsed.statuses)) wb.statuses = parsed.statuses;
        if (Array.isArray(parsed.scenarioMatrix)) wb.scenarioMatrix = parsed.scenarioMatrix;
        if (Array.isArray(parsed.savedSnapshots)) wb.savedSnapshots = parsed.savedSnapshots;
        if (parsed.activeSnapshotId) wb.activeSnapshotId = parsed.activeSnapshotId;
        if (Array.isArray(parsed.ediTransactions)) wb.ediTransactions = parsed.ediTransactions;
        if (Array.isArray(parsed.decisions)) wb.decisions = parsed.decisions;
        writeWorkbook(wb);
        res.json({
          mode: 'json',
          importedTables: ['drafts', 'queries', 'requests', 'master'],
          importedRows: wb.drafts.length + wb.queries.length + (wb.requests || []).length,
          workbook: wb,
        });
        return;
      } catch {
        res.status(400).json({ error: 'Invalid JSON database backup file.' });
        return;
      }
    }

    if (!lowerName.endsWith('.mdb')) {
      res.status(400).json({ error: 'Unsupported file. Please upload a Microsoft Access (.mdb) or JSON database backup (.json).' });
      return;
    }

    try {
      const reader = new MDBReader(buffer);
      const tableNames = reader.getTableNames();
      const tablesMap: Record<string, Record<string, unknown>[]> = {};
      for (const tblName of tableNames) {
        tablesMap[tblName] = reader.getTable(tblName).getData() as Record<string, unknown>[];
      }

      const applied = applyParsedMdbTablesToWorkbook(wb, tablesMap);
      writeWorkbook(applied.workbook);
      res.json({
        mode: 'mdb',
        tableNamesFound: tableNames,
        importedTables: applied.importedTables,
        importedRows: applied.importedRows,
        workbook: applied.workbook,
      });
    } catch (err) {
      res.status(400).json({
        error: err instanceof Error ? `Failed to parse .mdb file: ${err.message}` : 'Invalid Microsoft Access .mdb file.',
      });
    }
  });

  // --- Direct In-Place HTML Save on Server Project Directory (with dated filename) ---
  app.post('/api/admin/save-html-direct', requireAuth, requireAdmin, (req, res) => {
    const html = safeText(req.body?.html);
    if (!html || html.length < 1000) {
      res.status(400).json({ error: 'Valid HTML payload required.' });
      return;
    }
    const rawName = path.basename(safeText(req.body?.fileName).trim());
    const safeFileName = /^FinLedger_[0-9A-Za-z._-]+\.html$/.test(rawName)
      ? rawName
      : 'FinLedger_AllInOne.html';

    const rootDir = process.cwd();
    const targetDated = path.resolve(rootDir, safeFileName);
    const targetAllInOne = path.resolve(rootDir, 'FinLedger_AllInOne.html');
    if (
      !targetDated.startsWith(rootDir + path.sep) ||
      !targetAllInOne.startsWith(rootDir + path.sep)
    ) {
      res.status(400).json({ error: 'Invalid destination file name.' });
      return;
    }

    fs.writeFileSync(targetDated, html, 'utf8');
    if (targetDated !== targetAllInOne) {
      fs.writeFileSync(targetAllInOne, html, 'utf8');
    }
    res.json({
      ok: true,
      savedPath: safeFileName,
      updatedAt: new Date().toISOString(),
      bytes: Buffer.byteLength(html, 'utf8'),
    });
  });

  // --- Full Project Source & Compiled Preview ZIP Export (excludes data/, .env, node_modules) ---
  const buildFullProjectZipBuffer = (): Buffer => {
    const rootDir = process.cwd();
    const allowTopFiles = [
      'package.json',
      'tsconfig.json',
      'vite.config.ts',
      'index.html',
      'metadata.json',
      '.env.example',
      '.gitignore',
      'server.ts',
      'finledger_database.sql',
      'FinLedger_Supabase_index.html',
      'FINLEDGER_MASTER_PROMPT_AND_SETUP.md',
    ];
    const filesToZip: { zipPath: string; content: Buffer; mtime?: Date }[] = [];

    for (const rel of allowTopFiles) {
      const full = path.resolve(rootDir, rel);
      if (full.startsWith(rootDir + path.sep) && fs.existsSync(full) && fs.statSync(full).isFile()) {
        const stat = fs.statSync(full);
        const content = fs.readFileSync(full);
        filesToZip.push({ zipPath: rel, content, mtime: stat.mtime });
        if (rel === 'FinLedger_Supabase_index.html') {
          filesToZip.push({ zipPath: 'GITHUB_PAGES/index.html', content, mtime: stat.mtime });
        }
      }
    }

    const walkFolder = (folderName: string) => {
      const baseDir = path.resolve(rootDir, folderName);
      const walk = (dir: string) => {
        if (!fs.existsSync(dir)) return;
        for (const entry of fs.readdirSync(dir, { withFileTypes: true })) {
          const full = path.resolve(dir, entry.name);
          if (!full.startsWith(baseDir + path.sep)) continue;
          if (entry.isDirectory()) {
            walk(full);
          } else if (entry.isFile()) {
            const rel = path.relative(rootDir, full).replace(/\\/g, '/');
            const stat = fs.statSync(full);
            filesToZip.push({ zipPath: rel, content: fs.readFileSync(full), mtime: stat.mtime });
          }
        }
      };
      walk(baseDir);
    };
    walkFolder('src');
    walkFolder('supabase');
    walkFolder('public');
    walkFolder('dist');

    const readmeLines = [
      'FinLedger — Full Project Package Guide',
      '======================================',
      '',
      '1. dist/ (EXACT Live AI Studio Preview Build)',
      '   - Compiled production output of the React app shown in the AI Studio preview.',
      '   - Deploy dist/ to any static host or run the full Node server (`npm run build && npm start`).',
      '',
      '2. src/ + server.ts + package.json (Full Source Code)',
      '   - Complete editable React/TypeScript frontend and Express backend.',
      '   - Includes 3-level hierarchical Basket, DocumentBasketPanel, ExcelPreviewPane,',
      '     AzyraSchemaBrowser (DetailSQL), DashboardAnalyticsCarousel, and AI Auto-Extract API.',
      '',
      '3. FinLedger_Supabase_index.html & GITHUB_PAGES/index.html (Standalone Single-File HTML)',
      '   - Separate self-contained single-file HTML version for direct browser use, Supabase, or GitHub Pages.',
      '   - Includes 3-level Company -> Supplier -> Files Basket with drop modal, view size menu,',
      '     Excel report export, inline CSV preview, 70/30 side preview, tabbed multi-case/multi-line',
      '     Query Wizard, AI Auto-Extract toggle, 1,000 Scenario Matrix with dropdown schemas,',
      '     and Azyra local SQL Server schema browser & header exporter.',
      '   - Note: For the exact React codebase running in the live preview, use src/ + server.ts (or dist/).',
      '',
      '4. supabase/migrations/ (ALL 5 SQL Migrations)',
      '   - 20261208_username_auth_migration.sql',
      '   - 20261209_workflow_rules_and_admin_enhancements.sql',
      '   - 20261220_basket_and_short_ids.sql',
      '   - 20261226_fix_schema_cache_and_200_scenarios.sql',
      '   - 20261227_1000_scenarios_and_cases.sql',
      '   Run them in order in Supabase SQL Editor.',
      '',
      '5. public/assets/azyra_schema_index.json',
      '   - Complete local SQL Server table & header index for DetailSQL extraction.',
      '',
      'Security Note: .env files, private API keys, and service_role keys are excluded.',
      '',
    ];
    filesToZip.push({
      zipPath: 'README_PREVIEW_VS_STANDALONE.txt',
      content: Buffer.from(readmeLines.join('\n'), 'utf8'),
      mtime: new Date(),
    });

    return createZipArchive(filesToZip);
  };

  app.get('/api/export/zip', requireAuth, (req: AuthedRequest, res) => {
    if (!hasPermission(req.user!, 'admin') && req.user!.role !== 'admin') {
      res.status(403).json({ error: 'Administrator permission required to download project ZIP.' });
      return;
    }
    const zipBuffer = buildFullProjectZipBuffer();
    res.setHeader('Content-Type', 'application/zip');
    res.setHeader('Content-Disposition', 'attachment; filename="FinLedger_Full_Project.zip"');
    res.setHeader('Cache-Control', 'no-store, no-cache, must-revalidate, proxy-revalidate');
    res.setHeader('Pragma', 'no-cache');
    res.setHeader('Expires', '0');
    res.send(zipBuffer);
  });

  app.get('/finledger-full-project.zip', (_req, res) => {
    const zipBuffer = buildFullProjectZipBuffer();
    res.setHeader('Content-Type', 'application/zip');
    res.setHeader('Content-Disposition', 'attachment; filename="FinLedger_Full_Project.zip"');
    res.setHeader('Cache-Control', 'no-store, no-cache, must-revalidate, proxy-revalidate');
    res.setHeader('Pragma', 'no-cache');
    res.setHeader('Expires', '0');
    res.send(zipBuffer);
  });

  // --- Complete Data Tables + All Uploaded Files + Merged PDF Dossiers ZIP Export ---
  const rowsToCsvBuf = (rows: Record<string, unknown>[]): Buffer => {
    if (!rows || rows.length === 0) return Buffer.from('', 'utf8');
    const keys = Array.from(
      rows.reduce((set, row) => {
        Object.keys(row || {}).forEach((k) => set.add(k));
        return set;
      }, new Set<string>())
    );
    const escCsv = (val: unknown): string => {
      if (val === null || val === undefined) return '';
      const s = typeof val === 'object' ? JSON.stringify(val) : String(val);
      return /[",\r\n]/.test(s) ? `"${s.replace(/"/g, '""')}"` : s;
    };
    const lines = [keys.map(escCsv).join(',')];
    for (const r of rows) {
      lines.push(keys.map((k) => escCsv(r[k])).join(','));
    }
    return Buffer.from('\ufeff' + lines.join('\r\n'), 'utf8');
  };

  app.get('/api/export/data-zip', requireAuth, async (req: AuthedRequest, res) => {
    if (!hasPermission(req.user!, 'admin') && req.user!.role !== 'admin') {
      res.status(403).json({ error: 'Administrator permission required to export all files and tables.' });
      return;
    }
    try {
      ensureDirectories();
      const wb = readWorkbook();
      const filesToZip: { zipPath: string; content: Buffer }[] = [];

      // 1. Complete JSON Workbook
      filesToZip.push({
        zipPath: 'tables/workbook_complete.json',
        content: Buffer.from(JSON.stringify(wb, null, 2), 'utf8'),
      });

      // 2. Every table as CSV
      const tableEntries: [string, unknown[]][] = [
        ['companies', wb.companies || []],
        ['teams', wb.teams || []],
        ['responsible', wb.responsible || []],
        ['suppliers', wb.suppliers || []],
        ['charge_types', wb.chargeTypes || []],
        ['query_types', wb.queryTypes || []],
        ['statuses', wb.statuses || []],
        ['drafts', wb.drafts || []],
        ['queries', wb.queries || []],
        ['requests', wb.requests || []],
        ['unposted', wb.unposted || []],
        ['identification_ie', wb.identificationIE || []],
        ['identification_uk', wb.identificationUK || []],
        ['identification_efs', wb.identificationEFS || []],
        ['scenario_matrix', wb.scenarioMatrix || []],
        ['field_schemas', wb.fieldSchemas || []],
        ['decisions', wb.decisions || []],
        ['edi_transactions', wb.ediTransactions || []],
        ['basket_files', wb.basketFiles || []],
      ];
      for (const [name, list] of tableEntries) {
        filesToZip.push({
          zipPath: `tables/${name}.csv`,
          content: rowsToCsvBuf(list as Record<string, unknown>[]),
        });
      }

      // 3. All uploaded PDFs from data/pdfs/
      if (fs.existsSync(PDF_DIR)) {
        for (const entry of fs.readdirSync(PDF_DIR, { withFileTypes: true })) {
          if (!entry.isFile()) continue;
          const full = path.resolve(PDF_DIR, entry.name);
          if (!full.startsWith(PDF_DIR + path.sep)) continue;
          filesToZip.push({
            zipPath: `files/pdfs/${entry.name}`,
            content: fs.readFileSync(full),
          });
        }
      }

      // 4. All staged Basket files (PDF, Excel, etc.) from data/basket/
      if (fs.existsSync(BASKET_DIR)) {
        for (const entry of fs.readdirSync(BASKET_DIR, { withFileTypes: true })) {
          if (!entry.isFile()) continue;
          const full = path.resolve(BASKET_DIR, entry.name);
          if (!full.startsWith(BASKET_DIR + path.sep)) continue;
          filesToZip.push({
            zipPath: `files/basket/${entry.name}`,
            content: fs.readFileSync(full),
          });
        }
      }

      // 5. Optional MDB database binary
      try {
        const mdbBytes = buildWorkbookMdbBytes(wb);
        if (mdbBytes && mdbBytes.byteLength > 0) {
          filesToZip.push({
            zipPath: 'tables/FinLedger_Database.mdb',
            content: Buffer.from(mdbBytes),
          });
        }
      } catch {
        // Skip MDB gracefully if generation fails
      }

      // 6. Merged Query, Request, and Draft PDF Dossiers (all line PDFs merged one below one)
      const queryGroups = new Map<string, QueryLineRecord[]>();
      (wb.queries || []).forEach((q) => {
        const list = queryGroups.get(q.idQuery) || [];
        list.push(q);
        queryGroups.set(q.idQuery, list);
      });
      for (const [idQ, lines] of queryGroups.entries()) {
        try {
          const head = lines[0];
          const totAmt = lines.reduce((s, l) => s + (Number(l.amount) || 0), 0);
          const outName = formatQueryPdfFileName({
            company: head.company,
            supplier: head.supplier,
            dateInvoice: head.dateInvoice,
            jobNumber: head.jobNumber,
            idQuery: idQ,
            amount: totAmt,
          });
          const pdfBytes = await buildNewspaperDossierPdfBuffer({
            wb,
            dossierTitle: 'QUERY IDENTIFICATION DOSSIER',
            refLabel: 'QUERY ID',
            refValue: idQ,
            lines: lines.map((l) => ({
              id: l.id,
              refId: l.idQuery,
              dateHour: l.dateHourQuery,
              company: l.company,
              supplier: l.supplier,
              team: l.team,
              responsable: l.responsable,
              nInvoice: l.nInvoice,
              dateInvoice: l.dateInvoice,
              amount: Number(l.amount) || 0,
              differenceAmount: Number(l.differenceAmount) || 0,
              categoryType: l.typeQuery,
              jobNumber: l.jobNumber,
              typeCharge: l.typeCharge,
              comment: l.comment || '',
              statut: l.statut,
              createdBy: l.createdBy,
              pdfId: l.pdfId,
              pdfFileName: l.pdfFileName || outName,
              browseLinkPdf: l.browseLinkPdf,
              statusHistory: l.statusHistory,
            })),
          });
          filesToZip.push({ zipPath: `merged_dossiers/queries/${outName}`, content: pdfBytes });
        } catch {
          // Skip individual dossier failure
        }
      }

      const requestGroups = new Map<string, RequestLineRecord[]>();
      (wb.requests || []).forEach((r) => {
        const list = requestGroups.get(r.idRequest) || [];
        list.push(r);
        requestGroups.set(r.idRequest, list);
      });
      for (const [idR, lines] of requestGroups.entries()) {
        try {
          const head = lines[0];
          const totAmt = lines.reduce((s, l) => s + (Number(l.amount) || 0), 0);
          const outName = formatRequestPdfFileName({
            company: head.company,
            supplier: head.supplier,
            dateInvoice: head.dateInvoice,
            jobNumber: head.jobNumber,
            idRequest: idR,
            amount: totAmt,
          });
          const pdfBytes = await buildNewspaperDossierPdfBuffer({
            wb,
            dossierTitle: 'REQUEST IDENTIFICATION DOSSIER',
            refLabel: 'REQUEST ID',
            refValue: idR,
            lines: lines.map((l) => ({
              id: l.id,
              refId: l.idRequest,
              dateHour: l.dateHourRequest,
              company: l.company,
              supplier: l.supplier,
              team: l.team,
              responsable: l.responsable,
              nInvoice: l.nInvoice,
              dateInvoice: l.dateInvoice,
              amount: Number(l.amount) || 0,
              differenceAmount: Number(l.differenceAmount) || 0,
              categoryType: l.typeRequest,
              jobNumber: l.jobNumber,
              typeCharge: l.typeCharge,
              comment: l.comment || '',
              statut: l.statut,
              createdBy: l.createdBy,
              pdfId: l.pdfId,
              pdfFileName: l.pdfFileName || outName,
              browseLinkPdf: l.browseLinkPdf,
              statusHistory: l.statusHistory,
            })),
          });
          filesToZip.push({ zipPath: `merged_dossiers/requests/${outName}`, content: pdfBytes });
        } catch {
          // Skip individual dossier failure
        }
      }

      const zipBuffer = createZipArchive(filesToZip);
      const dt = new Date().toISOString().slice(0, 10);
      res.setHeader('Content-Type', 'application/zip');
      res.setHeader('Content-Disposition', `attachment; filename="FinLedger_All_Files_And_Tables_${dt}.zip"`);
      res.send(zipBuffer);
    } catch (err) {
      res.status(500).json({ error: err instanceof Error ? err.message : 'Failed to build complete ZIP archive.' });
    }
  });

  // --- ZIP Extractor (Method 0 Stored + Method 8 Deflated) & Dedup Import Route ---
  function extractZipEntries(buf: Buffer): Map<string, Buffer> {
    const out = new Map<string, Buffer>();
    // Locate End of Central Directory (EOCD) signature 0x06054b50 from end of buffer
    let eocdOffset = -1;
    const minSearch = Math.max(0, buf.length - 65557);
    for (let i = buf.length - 22; i >= minSearch; i--) {
      if (buf.readUInt32LE(i) === 0x06054b50) {
        eocdOffset = i;
        break;
      }
    }
    if (eocdOffset < 0) return out;
    const totalEntries = buf.readUInt16LE(eocdOffset + 10);
    let cdOffset = buf.readUInt32LE(eocdOffset + 16);
    for (let idx = 0; idx < totalEntries; idx++) {
      if (cdOffset + 46 > buf.length || buf.readUInt32LE(cdOffset) !== 0x02014b50) break;
      const method = buf.readUInt16LE(cdOffset + 10);
      const compSize = buf.readUInt32LE(cdOffset + 20);
      const nameLen = buf.readUInt16LE(cdOffset + 28);
      const extraLen = buf.readUInt16LE(cdOffset + 30);
      const commentLen = buf.readUInt16LE(cdOffset + 32);
      const localOffset = buf.readUInt32LE(cdOffset + 42);
      const entryName = buf.subarray(cdOffset + 46, cdOffset + 46 + nameLen).toString('utf8');
      cdOffset += 46 + nameLen + extraLen + commentLen;
      if (entryName.endsWith('/')) continue;
      if (localOffset + 30 > buf.length || buf.readUInt32LE(localOffset) !== 0x04034b50) continue;
      const lNameLen = buf.readUInt16LE(localOffset + 26);
      const lExtraLen = buf.readUInt16LE(localOffset + 28);
      const dataStart = localOffset + 30 + lNameLen + lExtraLen;
      const rawSlice = buf.subarray(dataStart, dataStart + compSize);
      try {
        if (method === 0) out.set(entryName, Buffer.from(rawSlice));
        else if (method === 8) out.set(entryName, zlib.inflateRawSync(rawSlice));
      } catch {
        // Ignore corrupt single entry
      }
    }
    return out;
  }

  app.post(
    '/api/import/data-zip',
    express.json({ limit: '60mb' }),
    requireAuth,
    (req: AuthedRequest, res) => {
      if (!hasPermission(req.user!, 'admin') && req.user!.role !== 'admin') {
        res.status(403).json({ error: 'Administrator permission required to import data archives.' });
        return;
      }
      try {
        ensureDirectories();
        const fileName = String(req.body?.fileName || 'import.zip');
        const rawB64 = String(req.body?.base64Data || '');
        if (!rawB64) {
          res.status(400).json({ error: 'No archive payload provided.' });
          return;
        }
        const stripped = rawB64.includes(',') ? rawB64.slice(rawB64.indexOf(',') + 1) : rawB64;
        const buf = Buffer.from(stripped, 'base64');

        let incomingWb: Partial<WorkbookData> | null = null;
        const zipEntries = new Map<string, Buffer>();
        const isZip = buf.length >= 4 && buf[0] === 0x50 && buf[1] === 0x4b;

        if (isZip) {
          const parsed = extractZipEntries(buf);
          parsed.forEach((v, k) => zipEntries.set(k.replace(/\\/g, '/'), v));
          const wbBuf =
            zipEntries.get('tables/workbook_complete.json') ||
            Array.from(zipEntries.entries()).find(([k]) =>
              /(?:^|\/)workbook_complete\.json$/i.test(k)
            )?.[1];
          if (wbBuf) {
            incomingWb = JSON.parse(wbBuf.toString('utf8')) as Partial<WorkbookData>;
          } else {
            res.status(400).json({ error: 'ZIP archive does not contain tables/workbook_complete.json (must match Export format).' });
            return;
          }
        } else {
          const parsedJson = JSON.parse(buf.toString('utf8')) as Record<string, unknown>;
          incomingWb = (
            parsedJson && typeof parsedJson.data === 'object' && parsedJson.data !== null
              ? parsedJson.data
              : parsedJson
          ) as Partial<WorkbookData>;
        }

        const wb = readWorkbook();
        type JEntry = { table: string; key: string; status: 'added' | 'ignored' | 'rejected'; reason: string };
        type JTable = { table: string; total: number; added: number; ignored: number; rejected: number };
        const entries: JEntry[] = [];
        const tables: JTable[] = [];

        const mergeTable = <T extends Record<string, unknown>>(
          tableName: string,
          target: T[],
          incoming: unknown,
          keyFn: (row: T) => string | string[],
          requiredCheck?: (row: T) => string | null
        ) => {
          const srcList = Array.isArray(incoming) ? (incoming as T[]) : [];
          if (!srcList.length) return;
          const toArr = (v: string | string[]) => (Array.isArray(v) ? v : [v]).filter(Boolean);
          const seenIds = new Set<string>();
          const seenBiz = new Set<string>();
          for (const ex of target) {
            if (ex && ex.id) seenIds.add(String(ex.id).trim().toLowerCase());
            for (const bk of toArr(keyFn(ex))) seenBiz.add(bk);
          }
          let added = 0;
          let ignored = 0;
          let rejected = 0;
          for (const row of srcList) {
            if (!row || typeof row !== 'object') {
              rejected++;
              entries.push({ table: tableName, key: '(invalid)', status: 'rejected', reason: 'Row is not a valid object' });
              continue;
            }
            const idKey = row.id ? String(row.id).trim().toLowerCase() : '';
            const bizKeys = toArr(keyFn(row));
            const displayKey = String(row.idQuery || row.idRequest || row.refAZ || row.company || row.supplierName || row.codeAzyra || row.responsible || row.typeCharge || row.typeQuery || row.typeStatut || row.fileName || row.id || bizKeys[0] || 'row');
            const invalidReason = requiredCheck ? requiredCheck(row) : null;
            if (invalidReason) {
              rejected++;
              entries.push({ table: tableName, key: displayKey, status: 'rejected', reason: invalidReason });
              continue;
            }
            const dupBiz = bizKeys.find((bk) => seenBiz.has(bk));
            if ((idKey && seenIds.has(idKey)) || dupBiz) {
              ignored++;
              entries.push({ table: tableName, key: displayKey, status: 'ignored', reason: dupBiz ? `Duplicate key: ${dupBiz}` : 'Already exists (ID)' });
              continue;
            }
            target.push(row);
            if (idKey) seenIds.add(idKey);
            for (const bk of bizKeys) seenBiz.add(bk);
            added++;
            entries.push({ table: tableName, key: displayKey, status: 'added', reason: 'Imported new record' });
          }
          tables.push({ table: tableName, total: srcList.length, added, ignored, rejected });
        };

        const low = (v: unknown) => String(v ?? '').trim().toLowerCase();

        mergeTable('companies', wb.companies as unknown as Record<string, unknown>[], incomingWb?.companies, (r) => [low(r.company) ? `co:${low(r.company)}` : '', low(r.codeAzyra) ? `code:${low(r.codeAzyra)}` : ''], (r) => (!low(r.company) ? 'Missing company name' : null));
        mergeTable('teams', wb.teams as unknown as Record<string, unknown>[], incomingWb?.teams, (r) => [low(r.codeAzyra) ? `code:${low(r.codeAzyra)}` : '', low(r.company) && low(r.codeAzyra) ? `${low(r.company)}|${low(r.codeAzyra)}` : ''], (r) => (!low(r.codeAzyra) ? 'Missing team codeAzyra' : null));
        mergeTable('responsible', wb.responsible as unknown as Record<string, unknown>[], incomingWb?.responsible, (r) => [low(r.responsible) ? `resp:${low(r.responsible)}` : ''], (r) => (!low(r.responsible) ? 'Missing responsible name' : null));
        mergeTable('suppliers', wb.suppliers as unknown as Record<string, unknown>[], incomingWb?.suppliers, (r) => [low(r.supplierName) ? `supp:${low(r.supplierName)}` : '', low(r.company) && low(r.supplierName) ? `${low(r.company)}|${low(r.supplierName)}` : '', low(r.codeAzyra) ? `code:${low(r.codeAzyra)}` : ''], (r) => (!low(r.supplierName) ? 'Missing supplier name' : null));
        mergeTable('chargeTypes', wb.chargeTypes as unknown as Record<string, unknown>[], incomingWb?.chargeTypes, (r) => low(r.typeCharge), (r) => (!low(r.typeCharge) ? 'Missing typeCharge' : null));
        mergeTable('queryTypes', wb.queryTypes as unknown as Record<string, unknown>[], incomingWb?.queryTypes, (r) => [low(r.typeQuery) ? `qt:${low(r.typeQuery)}` : '', `${low(r.concern)}|${low(r.typeQuery)}`], (r) => (!low(r.typeQuery) ? 'Missing typeQuery' : null));
        mergeTable('statuses', wb.statuses as unknown as Record<string, unknown>[], incomingWb?.statuses, (r) => low(r.typeStatut), (r) => (!low(r.typeStatut) ? 'Missing typeStatut' : null));
        mergeTable('drafts', wb.drafts as unknown as Record<string, unknown>[], incomingWb?.drafts, (r) => [low(r.refAZ) ? `ref:${low(r.refAZ)}` : '', low(r.supplier) && low(r.invoiceCreditNo) ? `inv:${low(r.supplier)}|${low(r.invoiceCreditNo)}` : ''], (r) => (!low(r.company) || !low(r.supplier) ? 'Missing company or supplier' : null));
        mergeTable('queries', wb.queries as unknown as Record<string, unknown>[], incomingWb?.queries, (r) => [low(r.supplier) && low(r.nInvoice) ? `inv:${low(r.supplier)}|${low(r.nInvoice)}` : '', low(r.idQuery) && low(r.nInvoice) ? `qid:${low(r.idQuery)}|${low(r.nInvoice)}` : ''], (r) => (!low(r.idQuery) ? 'Missing idQuery' : null));
        if (!wb.requests) wb.requests = [];
        mergeTable('requests', wb.requests as unknown as Record<string, unknown>[], incomingWb?.requests, (r) => [low(r.supplier) && low(r.nInvoice) ? `inv:${low(r.supplier)}|${low(r.nInvoice)}` : '', low(r.idRequest) && low(r.nInvoice) ? `rid:${low(r.idRequest)}|${low(r.nInvoice)}` : ''], (r) => (!low(r.idRequest) ? 'Missing idRequest' : null));
        mergeTable('unposted', wb.unposted as unknown as Record<string, unknown>[], incomingWb?.unposted, (r) => `${low(r.CompanyCode)}|${low(r.OurReference)}|${low(r.TheirReference)}`);
        mergeTable('identificationIE', wb.identificationIE as unknown as Record<string, unknown>[], incomingWb?.identificationIE, (r) => `${low(r.CompanyCode)}|${low(r.OurReference)}|${low(r.TheirReference)}`);
        mergeTable('identificationUK', wb.identificationUK as unknown as Record<string, unknown>[], incomingWb?.identificationUK, (r) => `${low(r.CompanyCode)}|${low(r.OurReference)}|${low(r.TheirReference)}`);
        mergeTable('identificationEFS', wb.identificationEFS as unknown as Record<string, unknown>[], incomingWb?.identificationEFS, (r) => `${low(r.CompanyCode)}|${low(r.OurReference)}|${low(r.TheirReference)}`);
        mergeTable('scenarioMatrix', wb.scenarioMatrix as unknown as Record<string, unknown>[], incomingWb?.scenarioMatrix, (r) => `${low(r.appliesTo)}|${low(r.concern)}|${low(r.typeQuery)}`);
        mergeTable('fieldSchemas', wb.fieldSchemas as unknown as Record<string, unknown>[], incomingWb?.fieldSchemas, (r) => `${low(r.sheet)}|${low(r.fieldName)}`);
        if (!wb.decisions) wb.decisions = [];
        mergeTable('decisions', wb.decisions as unknown as Record<string, unknown>[], incomingWb?.decisions, (r) => low(r.ref));
        if (!wb.ediTransactions) wb.ediTransactions = [];
        mergeTable('ediTransactions', wb.ediTransactions as unknown as Record<string, unknown>[], incomingWb?.ediTransactions, (r) => low(r.reference));
        if (!wb.basketFiles) wb.basketFiles = [];
        mergeTable('basketFiles', wb.basketFiles as unknown as Record<string, unknown>[], incomingWb?.basketFiles, (r) => low(r.storagePath));

        // Restore missing PDF & Basket files from ZIP safely
        let pdfAdded = 0, pdfIgnored = 0, pdfRejected = 0, pdfTotal = 0;
        let bskAdded = 0, bskIgnored = 0, bskRejected = 0, bskTotal = 0;
        for (const [entryPath, content] of zipEntries.entries()) {
          if (entryPath.startsWith('files/pdfs/')) {
            pdfTotal++;
            const base = path.basename(entryPath);
            const dest = path.resolve(PDF_DIR, base);
            if (!base || base.includes('..') || !dest.startsWith(PDF_DIR + path.sep)) {
              pdfRejected++;
              entries.push({ table: 'files/pdfs', key: entryPath, status: 'rejected', reason: 'Invalid file path' });
              continue;
            }
            if (fs.existsSync(dest)) {
              pdfIgnored++;
              entries.push({ table: 'files/pdfs', key: base, status: 'ignored', reason: 'File already exists' });
              continue;
            }
            fs.writeFileSync(dest, content);
            pdfAdded++;
            entries.push({ table: 'files/pdfs', key: base, status: 'added', reason: 'Restored PDF file' });
          } else if (entryPath.startsWith('files/basket/')) {
            bskTotal++;
            const base = path.basename(entryPath);
            const dest = path.resolve(BASKET_DIR, base);
            if (!base || base.includes('..') || !dest.startsWith(BASKET_DIR + path.sep)) {
              bskRejected++;
              entries.push({ table: 'files/basket', key: entryPath, status: 'rejected', reason: 'Invalid file path' });
              continue;
            }
            if (fs.existsSync(dest)) {
              bskIgnored++;
              entries.push({ table: 'files/basket', key: base, status: 'ignored', reason: 'File already exists' });
              continue;
            }
            fs.writeFileSync(dest, content);
            bskAdded++;
            entries.push({ table: 'files/basket', key: base, status: 'added', reason: 'Restored basket file' });
          }
        }
        if (pdfTotal > 0) tables.push({ table: 'files/pdfs', total: pdfTotal, added: pdfAdded, ignored: pdfIgnored, rejected: pdfRejected });
        if (bskTotal > 0) tables.push({ table: 'files/basket', total: bskTotal, added: bskAdded, ignored: bskIgnored, rejected: bskRejected });

        writeWorkbook(wb);

        const totals = tables.reduce(
          (acc, t) => ({
            added: acc.added + t.added,
            ignored: acc.ignored + t.ignored,
            rejected: acc.rejected + t.rejected,
          }),
          { added: 0, ignored: 0, rejected: 0 }
        );

        res.json({
          workbook: wb,
          journal: {
            fileName,
            importedAt: new Date().toISOString().replace('T', ' ').slice(0, 19),
            totals,
            tables,
            entries,
          },
        });
      } catch (err) {
        res.status(500).json({ error: err instanceof Error ? err.message : 'Failed to import archive.' });
      }
    }
  );

  // --- Direct Download Route for Supabase SQL Setup File ---
  app.get('/finledger_database.sql', (_req, res) => {
    const rootDir = process.cwd();
    const sqlPath = path.resolve(rootDir, 'finledger_database.sql');
    if (!sqlPath.startsWith(rootDir + path.sep) || !fs.existsSync(sqlPath)) {
      res.status(404).send('finledger_database.sql not found.');
      return;
    }
    res.setHeader('Content-Type', 'application/sql; charset=utf-8');
    res.setHeader('Content-Disposition', 'attachment; filename="finledger_database.sql"');
    res.sendFile(sqlPath);
  });

  // --- Direct Download Routes for GitHub Pages index.html, Migration SQL & Edge Functions ---
  app.get('/finledger-index.html', (_req, res) => {
    const rootDir = process.cwd();
    const htmlPath = path.resolve(rootDir, 'FinLedger_Supabase_index.html');
    if (!htmlPath.startsWith(rootDir + path.sep) || !fs.existsSync(htmlPath)) {
      res.status(404).send('FinLedger_Supabase_index.html not found.');
      return;
    }
    res.setHeader('Content-Type', 'text/html; charset=utf-8');
    res.setHeader('Content-Disposition', 'attachment; filename="index.html"');
    res.sendFile(htmlPath);
  });

  app.get('/finledger_username_auth_migration.sql', (_req, res) => {
    const rootDir = process.cwd();
    const sqlPath = path.resolve(rootDir, 'supabase', 'migrations', '20261208_username_auth_migration.sql');
    if (!sqlPath.startsWith(rootDir + path.sep) || !fs.existsSync(sqlPath)) {
      res.status(404).send('20261208_username_auth_migration.sql not found.');
      return;
    }
    res.setHeader('Content-Type', 'application/sql; charset=utf-8');
    res.setHeader('Content-Disposition', 'attachment; filename="20261208_username_auth_migration.sql"');
    res.sendFile(sqlPath);
  });

  app.get('/finledger_basket_and_short_ids_migration.sql', (_req, res) => {
    const rootDir = process.cwd();
    const sqlPath = path.resolve(rootDir, 'supabase', 'migrations', '20261220_basket_and_short_ids.sql');
    if (!sqlPath.startsWith(rootDir + path.sep) || !fs.existsSync(sqlPath)) {
      res.status(404).send('20261220_basket_and_short_ids.sql not found.');
      return;
    }
    res.setHeader('Content-Type', 'application/sql; charset=utf-8');
    res.setHeader('Content-Disposition', 'attachment; filename="20261220_basket_and_short_ids.sql"');
    res.sendFile(sqlPath);
  });

  app.get('/username-login.ts', (_req, res) => {
    const rootDir = process.cwd();
    const fnPath = path.resolve(rootDir, 'supabase', 'functions', 'username-login', 'index.ts');
    if (!fnPath.startsWith(rootDir + path.sep) || !fs.existsSync(fnPath)) {
      res.status(404).send('username-login/index.ts not found.');
      return;
    }
    res.setHeader('Content-Type', 'text/plain; charset=utf-8');
    res.setHeader('Content-Disposition', 'attachment; filename="username-login-index.ts"');
    res.sendFile(fnPath);
  });

  app.get('/admin-users.ts', (_req, res) => {
    const rootDir = process.cwd();
    const fnPath = path.resolve(rootDir, 'supabase', 'functions', 'admin-users', 'index.ts');
    if (!fnPath.startsWith(rootDir + path.sep) || !fs.existsSync(fnPath)) {
      res.status(404).send('admin-users/index.ts not found.');
      return;
    }
    res.setHeader('Content-Type', 'text/plain; charset=utf-8');
    res.setHeader('Content-Disposition', 'attachment; filename="admin-users-index.ts"');
    res.sendFile(fnPath);
  });

  app.get('/finledger-supabase-bundle.zip', (_req, res) => {
    const rootDir = process.cwd();
    const bundleSpecs = [
      { zipPath: 'index.html', fsPath: path.resolve(rootDir, 'FinLedger_Supabase_index.html') },
      { zipPath: 'supabase/config.toml', fsPath: path.resolve(rootDir, 'supabase', 'config.toml') },
      { zipPath: 'supabase/migrations/20261208_username_auth_migration.sql', fsPath: path.resolve(rootDir, 'supabase', 'migrations', '20261208_username_auth_migration.sql') },
      { zipPath: 'supabase/migrations/20261209_workflow_rules_and_admin_enhancements.sql', fsPath: path.resolve(rootDir, 'supabase', 'migrations', '20261209_workflow_rules_and_admin_enhancements.sql') },
      { zipPath: 'supabase/migrations/20261220_basket_and_short_ids.sql', fsPath: path.resolve(rootDir, 'supabase', 'migrations', '20261220_basket_and_short_ids.sql') },
      { zipPath: 'supabase/migrations/20261226_fix_schema_cache_and_200_scenarios.sql', fsPath: path.resolve(rootDir, 'supabase', 'migrations', '20261226_fix_schema_cache_and_200_scenarios.sql') },
      { zipPath: 'supabase/migrations/20261227_1000_scenarios_and_cases.sql', fsPath: path.resolve(rootDir, 'supabase', 'migrations', '20261227_1000_scenarios_and_cases.sql') },
      { zipPath: 'supabase/functions/username-login/index.ts', fsPath: path.resolve(rootDir, 'supabase', 'functions', 'username-login', 'index.ts') },
      { zipPath: 'supabase/functions/admin-users/index.ts', fsPath: path.resolve(rootDir, 'supabase', 'functions', 'admin-users', 'index.ts') },
    ];
    const filesToZip: { zipPath: string; content: Buffer; mtime: Date }[] = [];
    for (const item of bundleSpecs) {
      if (!item.fsPath.startsWith(rootDir + path.sep) || !fs.existsSync(item.fsPath)) {
        res.status(404).send(`Missing bundle file: ${item.zipPath}`);
        return;
      }
      const stat = fs.statSync(item.fsPath);
      filesToZip.push({ zipPath: item.zipPath, content: fs.readFileSync(item.fsPath), mtime: stat.mtime });
    }
    const zipBuffer = createZipArchive(filesToZip);
    res.setHeader('Content-Type', 'application/zip');
    res.setHeader('Content-Disposition', 'attachment; filename="FinLedger_Supabase_Files.zip"');
    res.setHeader('Cache-Control', 'no-store, no-cache, must-revalidate, proxy-revalidate');
    res.setHeader('Pragma', 'no-cache');
    res.setHeader('Expires', '0');
    res.send(zipBuffer);
  });

  // --- Vite / Static Serving ---
  if (process.env.NODE_ENV === 'production') {
    const distPath = path.resolve(process.cwd(), 'dist');
    app.use(express.static(distPath));
    app.get('*', (_req, res) => {
      res.sendFile(path.resolve(distPath, 'index.html'));
    });
  } else {
    let viteReady: Awaited<ReturnType<typeof createViteServer>> | null = null;
    const disableHmr = process.env.DISABLE_HMR === 'true';
    const viteInitPromise = createViteServer({
      server: {
        middlewareMode: true,
        ...(disableHmr ? { hmr: false, ws: false } : {}),
      },
      appType: 'spa',
    })
      .then((v) => {
        viteReady = v;
        return v;
      })
      .catch((err) => {
        console.error('Failed to initialize Vite dev middleware:', err);
        throw err;
      });

    app.use(async (req, res, next) => {
      try {
        const v = viteReady || (await viteInitPromise);
        v.middlewares(req, res, next);
      } catch (err) {
        next(err);
      }
    });
  }

  app.listen(PORT, '0.0.0.0', () => {
    console.log(`FinLedger server running on http://0.0.0.0:${PORT}`);
  });
}

startServer().catch((err) => {
  console.error('Failed to start server:', err);
  process.exit(1);
});
