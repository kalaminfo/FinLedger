import { PDFDocument, StandardFonts, rgb } from 'pdf-lib';
import type {
  DraftRecord,
  QueryLineRecord,
  RequestLineRecord,
  StatusHistoryEntry,
  WorkbookData,
} from '../types';
import { api } from './api';
import { analyzeTicketLifecycle, collectSortedHistory } from './lifecycleAnalysis';
import {
  formatDraftPdfFileName,
  formatQueryPdfFileName,
  formatRequestPdfFileName,
} from './pdfNaming';

function toAscii(s: string): string {
  return String(s ?? '')
    .replace(/\u2014|\u2013/g, '-')
    .replace(/\u2192/g, '->')
    .replace(/\u2265/g, '>=')
    .replace(/\u00b0/g, 'o')
    .normalize('NFD')
    .replace(/[\u0300-\u036f]/g, '')
    .replace(/[^\x20-\x7e]/g, ' ');
}

function wrapText(text: string, maxChars: number): string[] {
  const words = toAscii(text || '').split(/\s+/).filter(Boolean);
  if (words.length === 0) return ['-'];
  const lines: string[] = [];
  let cur = '';
  for (const w of words) {
    if ((cur + ' ' + w).trim().length <= maxChars) {
      cur = (cur + ' ' + w).trim();
    } else {
      if (cur) lines.push(cur);
      cur = w.length > maxChars ? w.slice(0, maxChars) : w;
    }
  }
  if (cur) lines.push(cur);
  return lines;
}

async function fetchPdfBytes(pdfId?: string): Promise<ArrayBuffer | null> {
  if (!pdfId) return null;
  try {
    const url = await api.fetchPdfBlobUrl(pdfId);
    try {
      const res = await fetch(url);
      if (!res.ok) return null;
      return await res.arrayBuffer();
    } finally {
      URL.revokeObjectURL(url);
    }
  } catch {
    return null;
  }
}

async function tryEmbedBrandLogo(
  pdfDoc: PDFDocument,
  logoUrl?: string
): Promise<Awaited<ReturnType<PDFDocument['embedPng']>> | null> {
  const src = String(logoUrl || '').trim();
  if (!src) return null;
  try {
    const res = await fetch(src);
    if (!res.ok) return null;
    const bytes = new Uint8Array(await res.arrayBuffer());
    if (bytes.length < 8) return null;
    // PNG magic bytes: 89 50 4E 47
    if (bytes[0] === 0x89 && bytes[1] === 0x50 && bytes[2] === 0x4e && bytes[3] === 0x47) {
      return await pdfDoc.embedPng(bytes);
    }
    // JPEG magic bytes: FF D8
    if (bytes[0] === 0xff && bytes[1] === 0xd8) {
      return await pdfDoc.embedJpg(bytes);
    }
    return null;
  } catch {
    return null;
  }
}

interface UnifiedDossierLine {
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
  typeCharge: string;
  comment: string;
  statut: string;
  createdBy?: string;
  pdfId?: string;
  pdfFileName: string;
  browseLinkPdf: string;
  statusHistory?: StatusHistoryEntry[];
}

async function buildAndDownloadUnifiedDossierPdf(params: {
  dossierTitle: string;
  refLabel: string;
  refValue: string;
  outputFileName: string;
  lines: UnifiedDossierLine[];
  workbook?: WorkbookData;
}): Promise<{ fileName: string; mergedAttachments: number }> {
  const { dossierTitle, refLabel, refValue, outputFileName, lines, workbook } = params;
  const head = lines[0];
  const pdfDoc = await PDFDocument.create();
  const fontReg = await pdfDoc.embedFont(StandardFonts.Helvetica);
  const fontBold = await pdfDoc.embedFont(StandardFonts.HelveticaBold);

  const brand = workbook?.brandConfig;
  const companyDisplay = brand?.companyName || head.company || 'FinLedger Freight & Trade Finance';
  const groupDisplay = brand?.groupName || 'FinLedger Corporate Group';
  const embeddedLogo = await tryEmbedBrandLogo(pdfDoc, brand?.logoUrl || brand?.groupLogoUrl);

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
    workbook,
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

  // --- NEWSPAPER PRESS EDITORIAL MASTHEAD ---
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

  // Top & Bottom Double Newspaper Rules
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
    page.drawRectangle({
      x: 36,
      y: y - 46,
      width: 38,
      height: 38,
      color: ink,
    });
    const initials = toAscii(companyDisplay)
      .split(/\s+/)
      .map((w) => w[0])
      .filter(Boolean)
      .slice(0, 2)
      .join('')
      .toUpperCase() || 'FL';
    page.drawText(initials, { x: 44, y: y - 32, size: 13, font: fontBold, color: rgb(1, 1, 1) });
  }

  page.drawText(toAscii(companyDisplay).toUpperCase().slice(0, 48), {
    x: 84,
    y: y - 20,
    size: 11,
    font: fontBold,
    color: ink,
  });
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

  // --- LARGE BOLD HEADLINE TICKET / QUERY / REFAZ ID + SUPPLIER ---
  page.drawText(`${toAscii(refLabel)}: ${toAscii(refValue)}`, {
    x: 28,
    y,
    size: 20,
    font: fontBold,
    color: ink,
  });
  y -= 17;
  page.drawText(
    `SUPPLIER: ${toAscii(head.supplier).slice(0, 62)}   |   STATUS: ${toAscii(head.statut).toUpperCase()}`,
    {
      x: 28,
      y,
      size: 10.5,
      font: fontBold,
      color: accentBlue,
    }
  );
  y -= 8;
  page.drawLine({ start: { x: 28, y }, end: { x: pageW - 28, y }, thickness: 2, color: ink });
  page.drawLine({ start: { x: 28, y: y - 2.5 }, end: { x: pageW - 28, y: y - 2.5 }, thickness: 0.7, color: ink });
  y -= 16;

  // --- SECTION 1: TWO-COLUMN EDITORIAL LEAD (DETAILS + LIFECYCLE & PUSH ANALYSIS) ---
  const totalAmount = lines.reduce((a, b) => a + (Number(b.amount) || 0), 0);
  const totalDiff = lines.reduce((a, b) => a + (Number(b.differenceAmount) || 0), 0);
  const combinedComments =
    Array.from(new Set(lines.map((l) => l.comment).filter(Boolean))).join(' | ') ||
    'No comment recorded.';
  const commentLines = wrapText(combinedComments, 46);
  const pushSummary =
    lifecycle.linkedIdentifications.length > 0
      ? lifecycle.linkedIdentifications
          .map((p) => `${p.entity}: P1=${p.push1} | P2=${p.push2} | P3=${p.push3}`)
          .join(' ; ')
      : lifecycle.pushNotes.length > 0
        ? lifecycle.pushNotes.map((p) => `${p.changedAt.slice(0, 10)} (${p.toStatus})`).join(' ; ')
        : 'No ERP push recorded';
  const pushLines = wrapText(pushSummary, 40);

  const leftColH = 92 + commentLines.length * 10.5;
  const rightColH = 112 + pushLines.length * 10.5;
  const leadBoxH = Math.max(leftColH, rightColH, 138);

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
  // Center vertical column rule
  page.drawLine({
    start: { x: 312, y },
    end: { x: 312, y: y - leadBoxH },
    thickness: 0.8,
    color: ink,
  });

  // Left Column: Party Identification & Comment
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

  // Right Column: Totals & Lifecycle/Push Duration Analysis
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

  // --- SECTION 2: CHRONOLOGICAL STATUS AUDIT TRAIL WITH STAGE ELAPSED ---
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

  // --- SECTION 3: ATTACHED SOURCE DOCUMENTS MANIFEST & MERGED PDFs ---
  ensureSpace(64);
  page.drawText(`3. ATTACHED SOURCE DOCUMENTS (${lines.length})`, {
    x: 28,
    y,
    size: 9.5,
    font: fontBold,
    color: ink,
  });
  y -= 14;

  page.drawRectangle({ x: 28, y: y - 16, width: pageW - 56, height: 16, color: ink });
  page.drawText('Invoice / Ref', { x: 34, y: y - 11, size: 7.5, font: fontBold, color: rgb(1, 1, 1) });
  page.drawText('Date', { x: 110, y: y - 11, size: 7.5, font: fontBold, color: rgb(1, 1, 1) });
  page.drawText('Job / RefAZ', { x: 170, y: y - 11, size: 7.5, font: fontBold, color: rgb(1, 1, 1) });
  page.drawText('Amount / Diff', { x: 245, y: y - 11, size: 7.5, font: fontBold, color: rgb(1, 1, 1) });
  page.drawText('Archived PDF Reference', { x: 335, y: y - 11, size: 7.5, font: fontBold, color: rgb(1, 1, 1) });
  y -= 18;

  for (let i = 0; i < lines.length; i++) {
    const row = lines[i];
    const rowComment = wrapText(row.comment ? `Comment: ${row.comment}` : '', 85);
    const blockH = 18 + (row.comment ? rowComment.length * 10 : 0);
    ensureSpace(blockH);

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
    y -= 15;

    if (row.comment) {
      for (const cl of rowComment) {
        page.drawText(cl, { x: 40, y: y - 8, size: 7.5, font: fontReg, color: inkMuted });
        y -= 10;
      }
    }
    y -= 4;
  }

  let mergedAttachments = 0;
  const seenPdfIds = new Set<string>();
  for (let i = 0; i < lines.length; i++) {
    const row = lines[i];
    const divPage = pdfDoc.addPage([pageW, pageH]);
    divPage.drawRectangle({
      x: 28,
      y: pageH - 114,
      width: pageW - 56,
      height: 86,
      color: newsAlt,
      borderColor: accentBlue,
      borderWidth: 1,
    });
    divPage.drawText(
      toAscii(`ATTACHMENT #${i + 1} OF ${lines.length} — ${row.nInvoice || row.refId}`),
      { x: 40, y: pageH - 52, size: 12, font: fontBold, color: ink }
    );
    divPage.drawText(
      toAscii(`Supplier: ${row.supplier} | Company: ${row.company} | Amount: ${row.amount.toFixed(2)} | Diff: ${row.differenceAmount.toFixed(2)}`),
      { x: 40, y: pageH - 72, size: 8.5, font: fontReg, color: inkMuted }
    );
    divPage.drawText(
      toAscii(`File Reference: ${row.pdfFileName || row.browseLinkPdf || 'No PDF uploaded'}`),
      { x: 40, y: pageH - 92, size: 8, font: fontBold, color: accentBlue }
    );

    let mergedThis = false;
    if (row.pdfId && !seenPdfIds.has(row.pdfId)) {
      seenPdfIds.add(row.pdfId);
      const bytes = await fetchPdfBytes(row.pdfId);
      if (bytes) {
        try {
          const srcPdf = await PDFDocument.load(bytes);
          const copied = await pdfDoc.copyPages(srcPdf, srcPdf.getPageIndices());
          copied.forEach((p) => pdfDoc.addPage(p));
          mergedAttachments++;
          mergedThis = true;
        } catch {
          // Skip malformed PDF safely
        }
      }
    }
    if (!mergedThis) {
      divPage.drawText(
        row.pdfId && seenPdfIds.has(row.pdfId)
          ? 'Note: Attached PDF already included above in this merged dossier.'
          : 'Note: Live PDF binary not yet uploaded — metadata reference sheet included in sequence.',
        { x: 40, y: pageH - 138, size: 9, font: fontReg, color: inkMuted }
      );
      if (row.comment) {
        const cLines = wrapText(row.comment, 76);
        let cy = pageH - 162;
        divPage.drawText('AUDIT COMMENT:', { x: 40, y: cy, size: 8, font: fontBold, color: ink });
        cy -= 14;
        for (const cl of cLines) {
          divPage.drawText(cl, { x: 40, y: cy, size: 8.5, font: fontReg, color: ink });
          cy -= 12;
        }
      }
    }
  }

  const outBytes = await pdfDoc.save();
  const blob = new Blob([new Uint8Array(outBytes)], { type: 'application/pdf' });
  const url = URL.createObjectURL(blob);
  const a = document.createElement('a');
  a.href = url;
  a.download = outputFileName;
  document.body.appendChild(a);
  a.click();
  document.body.removeChild(a);
  window.setTimeout(() => URL.revokeObjectURL(url), 1000);

  return { fileName: outputFileName, mergedAttachments };
}

export async function downloadQueryDossierPdf(
  idQuery: string,
  queryLines: QueryLineRecord[],
  workbook?: WorkbookData
): Promise<{ fileName: string; mergedAttachments: number }> {
  const lines = queryLines.filter((l) => l.idQuery === idQuery);
  if (lines.length === 0) throw new Error(`No lines found for Query ${idQuery}`);
  const head = lines[0];
  const totalAmount = lines.reduce((a, b) => a + (Number(b.amount) || 0), 0);
  return buildAndDownloadUnifiedDossierPdf({
    dossierTitle: 'QUERY IDENTIFICATION DOSSIER',
    refLabel: 'QUERY ID',
    refValue: idQuery,
    outputFileName: formatQueryPdfFileName({
      company: head.company,
      supplier: head.supplier,
      dateInvoice: head.dateInvoice,
      jobNumber: head.jobNumber,
      idQuery,
      amount: totalAmount,
    }),
    workbook,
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
      pdfFileName:
        l.pdfFileName ||
        formatQueryPdfFileName({
          company: l.company,
          supplier: l.supplier,
          dateInvoice: l.dateInvoice,
          jobNumber: l.jobNumber,
          idQuery: l.idQuery,
          amount: l.amount,
        }),
      browseLinkPdf: l.browseLinkPdf,
      statusHistory: l.statusHistory,
    })),
  });
}

export async function downloadRequestDossierPdf(
  idRequest: string,
  requestLines: RequestLineRecord[],
  workbook?: WorkbookData
): Promise<{ fileName: string; mergedAttachments: number }> {
  const lines = requestLines.filter((l) => l.idRequest === idRequest);
  if (lines.length === 0) throw new Error(`No lines found for Request ${idRequest}`);
  const head = lines[0];
  const totalAmount = lines.reduce((a, b) => a + (Number(b.amount) || 0), 0);
  return buildAndDownloadUnifiedDossierPdf({
    dossierTitle: 'REQUEST IDENTIFICATION DOSSIER',
    refLabel: 'REQUEST ID',
    refValue: idRequest,
    outputFileName: formatRequestPdfFileName({
      company: head.company,
      supplier: head.supplier,
      dateInvoice: head.dateInvoice,
      jobNumber: head.jobNumber,
      idRequest,
      amount: totalAmount,
    }),
    workbook,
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
      pdfFileName:
        l.pdfFileName ||
        formatRequestPdfFileName({
          company: l.company,
          supplier: l.supplier,
          dateInvoice: l.dateInvoice,
          jobNumber: l.jobNumber,
          idRequest: l.idRequest,
          amount: l.amount,
        }),
      browseLinkPdf: l.browseLinkPdf,
      statusHistory: l.statusHistory,
    })),
  });
}

export async function downloadDraftDossierPdf(
  draft: DraftRecord,
  workbook?: WorkbookData
): Promise<{ fileName: string; mergedAttachments: number }> {
  const stdName =
    draft.pdfFileName ||
    formatDraftPdfFileName({
      company: draft.company,
      supplier: draft.supplier,
      createdAt: draft.createdAt,
      refAZ: draft.refAZ,
      invoiceCreditNo: draft.invoiceCreditNo,
    });
  return buildAndDownloadUnifiedDossierPdf({
    dossierTitle: 'DRAFT IDENTIFICATION DOSSIER',
    refLabel: 'REFAZ KEY',
    refValue: draft.refAZ,
    outputFileName: stdName,
    workbook,
    lines: [
      {
        id: draft.id,
        refId: draft.refAZ,
        dateHour: draft.createdAt.replace('T', ' ').slice(0, 19),
        company: draft.company,
        supplier: draft.supplier,
        team: draft.company,
        responsable: draft.createdBy,
        nInvoice: draft.invoiceCreditNo,
        dateInvoice: draft.createdAt.slice(0, 10),
        amount: Number(draft.amount) || 0,
        differenceAmount: 0,
        categoryType: 'Draft Pre-Posting',
        jobNumber: draft.jobNumber || draft.refAZ,
        typeCharge: 'Pre-Posting Verification',
        comment: draft.comment || `Pre-posting draft invoice registered under ${draft.refAZ}.`,
        statut: draft.statut || 'New',
        createdBy: draft.createdBy,
        pdfId: draft.pdfId,
        pdfFileName: stdName,
        browseLinkPdf: draft.directLink,
        statusHistory: draft.statusHistory,
      },
    ],
  });
}
