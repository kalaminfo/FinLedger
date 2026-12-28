import type { BrandConfig, WorkbookData } from '../../types';

function encodeSvgDataUri(svg: string): string {
  return 'data:image/svg+xml;charset=utf-8,' + encodeURIComponent(svg.trim());
}

export const AIR_SVG_DATA_URI = encodeSvgDataUri(`<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 640 320"><defs><linearGradient id="g1" x1="0" y1="0" x2="1" y2="1"><stop offset="0%" stop-color="#0f172a"/><stop offset="60%" stop-color="#1e3a8a"/><stop offset="100%" stop-color="#0284c7"/></linearGradient></defs><rect width="640" height="320" fill="url(#g1)"/><circle cx="510" cy="70" r="46" fill="#38bdf8" opacity="0.22"/><path d="M90 190 L530 120 L575 135 L330 185 L275 245 L240 245 L265 192 L145 205 L108 232 L85 232 L105 196 Z" fill="#f8fafc"/><path d="M270 155 L360 72 L402 72 L345 148 Z" fill="#93c5fd"/><text x="28" y="42" fill="#e0f2fe" font-family="Segoe UI,sans-serif" font-size="18" font-weight="700">AIR FREIGHT EXPRESS · AWB &amp; CARGO CONTROL</text></svg>`);

export const MARITIME_SVG_DATA_URI = encodeSvgDataUri(`<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 640 320"><defs><linearGradient id="g2" x1="0" y1="0" x2="1" y2="1"><stop offset="0%" stop-color="#042f2e"/><stop offset="60%" stop-color="#0f766e"/><stop offset="100%" stop-color="#0369a1"/></linearGradient></defs><rect width="640" height="320" fill="url(#g2)"/><path d="M0 245 Q80 228 160 245 T320 245 T480 245 T640 245 L640 320 L0 320 Z" fill="#0284c7" opacity="0.55"/><polygon points="95,215 545,215 510,255 125,255" fill="#0f172a"/><rect x="145" y="165" width="70" height="50" fill="#dc2626"/><rect x="220" y="165" width="70" height="50" fill="#2563eb"/><rect x="295" y="165" width="70" height="50" fill="#d97706"/><rect x="370" y="165" width="70" height="50" fill="#16a34a"/><rect x="455" y="128" width="48" height="87" fill="#f8fafc"/><text x="28" y="42" fill="#ccfbf1" font-family="Segoe UI,sans-serif" font-size="18" font-weight="700">MARITIME FREIGHT · FCL / LCL &amp; DEMURRAGE</text></svg>`);

export const TERRE_SVG_DATA_URI = encodeSvgDataUri(`<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 640 320"><defs><linearGradient id="g3" x1="0" y1="0" x2="1" y2="1"><stop offset="0%" stop-color="#1e293b"/><stop offset="60%" stop-color="#334155"/><stop offset="100%" stop-color="#475569"/></linearGradient></defs><rect width="640" height="320" fill="url(#g3)"/><rect y="235" width="640" height="85" fill="#0f172a"/><line x1="20" y1="275" x2="620" y2="275" stroke="#facc15" stroke-width="5" stroke-dasharray="28 18"/><rect x="110" y="130" width="290" height="95" rx="6" fill="#2563eb"/><rect x="408" y="152" width="110" height="73" rx="8" fill="#f8fafc"/><rect x="435" y="164" width="65" height="32" rx="4" fill="#38bdf8"/><circle cx="170" cy="232" r="22" fill="#020617" stroke="#cbd5e1" stroke-width="5"/><circle cx="350" cy="232" r="22" fill="#020617" stroke="#cbd5e1" stroke-width="5"/><circle cx="472" cy="232" r="22" fill="#020617" stroke="#cbd5e1" stroke-width="5"/><text x="28" y="42" fill="#f1f5f9" font-family="Segoe UI,sans-serif" font-size="18" font-weight="700">LAND FREIGHT · CMR &amp; INTERMODAL HAULAGE</text></svg>`);

export function resolveOfflineBrandConfig(bc?: Partial<BrandConfig>): BrandConfig {
  const resolveImg = (url: string | undefined, fb: string) => {
    const s = String(url || '').trim();
    if (!s || s.startsWith('/src/assets/')) return fb;
    return s;
  };
  return {
    groupName: bc?.groupName || 'FinLedger Corporate Group',
    groupLogoUrl: bc?.groupLogoUrl || '',
    companyName: bc?.companyName || 'FinLedger Freight & Trade Finance',
    tagline: bc?.tagline || 'Global Air, Maritime & Land Freight Invoice Control Center',
    logoUrl: bc?.logoUrl || '',
    airImageUrl: resolveImg(bc?.airImageUrl, AIR_SVG_DATA_URI),
    maritimeImageUrl: resolveImg(bc?.maritimeImageUrl, MARITIME_SVG_DATA_URI),
    terreImageUrl: resolveImg(bc?.terreImageUrl, TERRE_SVG_DATA_URI),
  };
}

function asciiClean(v: string): string {
  return String(v ?? '')
    .replace(/\u2014|\u2013/g, '-')
    .replace(/\u2192/g, '->')
    .replace(/[^ -~]/g, ' ');
}

function pdfEsc(v: string): string {
  return asciiClean(v).replace(/\\/g, '\\\\').replace(/\(/g, '\\(').replace(/\)/g, '\\)');
}

interface SamplePdfMeta {
  kind: 'QUERY' | 'REQUEST' | 'DRAFT';
  refId: string;
  company: string;
  supplier: string;
  invoiceNo: string;
  dateInvoice: string;
  jobNumber: string;
  amount: number;
  variance: number;
  status: string;
  responsable: string;
  comment: string;
}

export function buildRichSampleInvoicePdfDataUrl(m: SamplePdfMeta): string {
  const amt = Number.isFinite(m.amount) ? m.amount : 1450.0;
  const diff = Number.isFinite(m.variance) ? m.variance : 0;
  const baseAmt = Math.max(0, amt - diff);
  const lines1: string[] = [
    '0.06 0.09 0.16 rg',
    '32 762 531 44 re f',
    '1 1 1 rg',
    `BT /F2 13 Tf 44 786 Td (${pdfEsc('COMMERCIAL FREIGHT & AUDIT DOCUMENT · ' + m.refId)}) Tj ET`,
    `BT /F1 8.5 Tf 44 771 Td (${pdfEsc('Entity: ' + m.company + '   |   Supplier: ' + m.supplier.slice(0, 48))}) Tj ET`,
    '0.06 0.09 0.16 rg',
    `BT /F2 10 Tf 36 734 Td (${pdfEsc('DOCUMENT SUMMARY & TARIFF BREAKDOWN (' + m.kind + ')')}) Tj ET`,
    `BT /F1 9 Tf 36 716 Td (${pdfEsc('Invoice / Credit Ref: ' + m.invoiceNo + '    Invoice Date: ' + m.dateInvoice + '    Job N: ' + (m.jobNumber || 'N/A'))}) Tj ET`,
    `BT /F1 9 Tf 36 700 Td (${pdfEsc('Responsable: ' + m.responsable + '    Current Statut: ' + m.status + '    Billed: ' + amt.toFixed(2) + '    Variance: ' + diff.toFixed(2))}) Tj ET`,
  ];

  const chargeItems = [
    ['1001', 'Primary Freight / Ocean & Air Carriage Charge', (baseAmt * 0.48).toFixed(2)],
    ['1002', 'Terminal Handling & Port Gate Operations (THC)', (baseAmt * 0.16).toFixed(2)],
    ['1003', 'Bunker Adjustment Factor (BAF) / Fuel Surcharge', (baseAmt * 0.11).toFixed(2)],
    ['1004', 'Customs Brokerage & Transit Clearance Filing', (baseAmt * 0.09).toFixed(2)],
    ['1005', 'Equipment Detention, Security & Manifest Fee', (baseAmt * 0.08).toFixed(2)],
    ['1006', 'Documentation, EDI Transmission & Archive Compliance', (baseAmt * 0.08).toFixed(2)],
    ['2001', 'Disputed Surcharge / Rate Variance Adjustment', diff.toFixed(2)],
  ];

  let y = 668;
  lines1.push('0.94 0.96 0.98 rg', '32 674 531 18 re f', '0.06 0.09 0.16 rg');
  lines1.push(`BT /F2 8 Tf 38 680 Td (CODE) Tj 105 680 Td (COMMERCIAL CHARGE LINE DESCRIPTION) Tj 485 680 Td (AMOUNT) Tj ET`);
  for (let i = 0; i < chargeItems.length; i++) {
    const it = chargeItems[i];
    y -= 20;
    lines1.push(`BT /F1 8.5 Tf 38 ${y} Td (${pdfEsc(it[0])}) Tj 105 ${y} Td (${pdfEsc(it[1])}) Tj 485 ${y} Td (${pdfEsc(it[2])}) Tj ET`);
  }
  y -= 28;
  lines1.push(`BT /F2 9 Tf 36 ${y} Td (${pdfEsc('TOTAL INVOICED: ' + amt.toFixed(2) + '   |   CONTRACTUAL AGREED: ' + baseAmt.toFixed(2) + '   |   OPEN VARIANCE: ' + diff.toFixed(2))}) Tj ET`);
  y -= 22;
  const note = m.comment || 'Archived offline commercial freight invoice voucher ready for AP verification and ERP reconciliation.';
  for (let c = 0; c < note.length && c < 360; c += 90) {
    lines1.push(`BT /F1 8 Tf 36 ${y} Td (${pdfEsc(note.slice(c, c + 90))}) Tj ET`);
    y -= 13;
  }

  // Pad detailed verification ledger lines on Page 2 to ensure rich inspectable audit voucher (~10-12KB base64 each)
  const lines2: string[] = [
    '0.06 0.09 0.16 rg',
    '32 762 531 36 re f',
    '1 1 1 rg',
    `BT /F2 11 Tf 44 776 Td (${pdfEsc('AUDIT VERIFICATION & ERP POSTING SCHEDULE · ' + m.refId)}) Tj ET`,
    '0.06 0.09 0.16 rg',
  ];
  let y2 = 735;
  for (let row = 1; row <= 32; row++) {
    lines2.push(
      `BT /F1 7.5 Tf 36 ${y2} Td (${pdfEsc(
        `CHK-${String(row).padStart(2, '0')} | Ledger:${m.company} | Inv:${m.invoiceNo} | Job:${m.jobNumber || 'NA'} | Party:${m.supplier.slice(0, 22)} | Verified:${amt.toFixed(2)} | Status:${m.status}`
      )}) Tj ET`
    );
    y2 -= 19;
  }

  const s1 = lines1.join('\n');
  const s2 = lines2.join('\n');
  const objs: string[] = [];
  objs[1] = '<< /Type /Catalog /Pages 2 0 R >>';
  objs[2] = '<< /Type /Pages /Kids [5 0 R 7 0 R] /Count 2 >>';
  objs[3] = '<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica >>';
  objs[4] = '<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica-Bold >>';
  objs[5] = '<< /Type /Page /Parent 2 0 R /MediaBox [0 0 595 842] /Resources << /Font << /F1 3 0 R /F2 4 0 R >> >> /Contents 6 0 R >>';
  objs[6] = `<< /Length ${s1.length} >>\nstream\n${s1}\nendstream`;
  objs[7] = '<< /Type /Page /Parent 2 0 R /MediaBox [0 0 595 842] /Resources << /Font << /F1 3 0 R /F2 4 0 R >> >> /Contents 8 0 R >>';
  objs[8] = `<< /Length ${s2.length} >>\nstream\n${s2}\nendstream`;

  let out = '%PDF-1.4\n';
  const offs = [0];
  for (let id = 1; id <= 8; id++) {
    offs[id] = out.length;
    out += `${id} 0 obj\n${objs[id]}\nendobj\n`;
  }
  const xOff = out.length;
  out += `xref\n0 9\n0000000000 65535 f \n`;
  for (let id = 1; id <= 8; id++) {
    out += `${String(offs[id]).padStart(10, '0')} 00000 n \n`;
  }
  out += `trailer\n<< /Size 9 /Root 1 0 R >>\nstartxref\n${xOff}\n%%EOF`;

  return 'data:application/pdf;base64,' + btoa(out);
}

export function buildEmbeddedPdfArchive(wb: WorkbookData): Record<string, string> {
  const archive: Record<string, string> = {};
  let totalBytes = 0;
  const MAX_ARCHIVE_BYTES = 920_000;

  const pushPdf = (key: string, meta: SamplePdfMeta) => {
    if (!key || archive[key] || totalBytes >= MAX_ARCHIVE_BYTES) return;
    const dataUrl = buildRichSampleInvoicePdfDataUrl(meta);
    archive[key] = dataUrl;
    totalBytes += dataUrl.length;
  };

  for (const q of wb.queries || []) {
    pushPdf(q.pdfId || q.id, {
      kind: 'QUERY',
      refId: q.idQuery,
      company: q.company,
      supplier: q.supplier,
      invoiceNo: q.nInvoice,
      dateInvoice: q.dateInvoice,
      jobNumber: q.jobNumber,
      amount: Number(q.amount) || 0,
      variance: Number(q.differenceAmount) || 0,
      status: q.statut,
      responsable: q.responsable,
      comment: q.comment || '',
    });
  }
  for (const r of wb.requests || []) {
    pushPdf(r.pdfId || r.id, {
      kind: 'REQUEST',
      refId: r.idRequest,
      company: r.company,
      supplier: r.supplier,
      invoiceNo: r.nInvoice,
      dateInvoice: r.dateInvoice,
      jobNumber: r.jobNumber,
      amount: Number(r.amount) || 0,
      variance: Number(r.differenceAmount) || 0,
      status: r.statut,
      responsable: r.responsable,
      comment: r.comment || '',
    });
  }
  for (const d of wb.drafts || []) {
    pushPdf(d.pdfId || d.id, {
      kind: 'DRAFT',
      refId: d.refAZ,
      company: d.company,
      supplier: d.supplier,
      invoiceNo: d.invoiceCreditNo,
      dateInvoice: String(d.createdAt || '').slice(0, 10),
      jobNumber: d.jobNumber || d.refAZ,
      amount: Number(d.amount) || 1250,
      variance: 0,
      status: d.statut || 'New',
      responsable: d.createdBy || 'AP Operator',
      comment: d.comment || 'Registered draft invoice pre-posting record.',
    });
  }

  return archive;
}
