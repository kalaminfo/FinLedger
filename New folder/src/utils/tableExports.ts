// Zero-dependency Excel (.xls SpreadsheetML) and multi-page A4 Landscape PDF (.pdf) table exporters

function escapeXml(value: string | number | boolean): string {
  return String(value ?? '')
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;')
    .replace(/'/g, '&apos;');
}

function triggerBlobDownload(blob: Blob, filename: string) {
  const url = URL.createObjectURL(blob);
  const a = document.createElement('a');
  a.href = url;
  a.download = filename;
  document.body.appendChild(a);
  a.click();
  document.body.removeChild(a);
  setTimeout(() => URL.revokeObjectURL(url), 1000);
}

/**
 * Exports any table as a styled Microsoft Excel SpreadsheetML (.xls) file
 * compatible with Excel without third-party dependencies.
 */
export function exportTableToExcel(
  filename: string,
  sheetTitle: string,
  headers: string[],
  rows: (string | number | boolean)[][]
) {
  const safeName = filename.toLowerCase().endsWith('.xls') ? filename : `${filename}.xls`;
  const cleanSheet = sheetTitle.replace(/[\\/?*[\]:]/g, ' ').slice(0, 31) || 'Report';

  const headerCells = headers
    .map((h) => `<Cell ss:StyleID="hdr"><Data ss:Type="String">${escapeXml(h)}</Data></Cell>`)
    .join('');

  const bodyRows = rows
    .map((row) => {
      const cells = row
        .map((val) => {
          if (typeof val === 'number' && !Number.isNaN(val)) {
            return `<Cell ss:StyleID="num"><Data ss:Type="Number">${val}</Data></Cell>`;
          }
          return `<Cell ss:StyleID="txt"><Data ss:Type="String">${escapeXml(val)}</Data></Cell>`;
        })
        .join('');
      return `<Row>${cells}</Row>`;
    })
    .join('');

  const xml = `<?xml version="1.0" encoding="UTF-8"?>
<?mso-application progid="Excel.Sheet"?>
<Workbook xmlns="urn:schemas-microsoft-com:office:spreadsheet"
 xmlns:ss="urn:schemas-microsoft-com:office:spreadsheet">
 <Styles>
  <Style ss:ID="title"><Font ss:Bold="1" ss:Size="12" ss:Color="#0F172A"/></Style>
  <Style ss:ID="hdr">
   <Font ss:Bold="1" ss:Size="10" ss:Color="#FFFFFF"/>
   <Interior ss:Color="#0F172A" ss:Pattern="Solid"/>
   <Borders><Border ss:Position="Bottom" ss:LineStyle="Continuous" ss:Weight="1" ss:Color="#CBD5E1"/></Borders>
  </Style>
  <Style ss:ID="txt">
   <Font ss:Size="10" ss:Color="#0F172A"/>
   <Borders><Border ss:Position="Bottom" ss:LineStyle="Continuous" ss:Weight="1" ss:Color="#E2E8F0"/></Borders>
  </Style>
  <Style ss:ID="num">
   <Font ss:Size="10" ss:Color="#0F172A"/>
   <NumberFormat ss:Format="#,##0.00"/>
   <Borders><Border ss:Position="Bottom" ss:LineStyle="Continuous" ss:Weight="1" ss:Color="#E2E8F0"/></Borders>
  </Style>
 </Styles>
 <Worksheet ss:Name="${escapeXml(cleanSheet)}">
  <Table>
   <Row><Cell ss:StyleID="title"><Data ss:Type="String">${escapeXml(sheetTitle)} (${rows.length} rows)</Data></Cell></Row>
   <Row>${headerCells}</Row>
   ${bodyRows}
  </Table>
 </Worksheet>
</Workbook>`;

  triggerBlobDownload(new Blob([xml], { type: 'application/vnd.ms-excel;charset=utf-8' }), safeName);
}

function toAsciiSafe(input: string): string {
  return input
    .replace(/\u2014|\u2013/g, '-')
    .replace(/\u2192/g, '->')
    .replace(/\u2265/g, '>=')
    .replace(/\u00b0/g, 'o')
    .normalize('NFD')
    .replace(/[\u0300-\u036f]/g, '')
    .replace(/[^\x20-\x7e]/g, ' ');
}

function pdfEsc(str: string): string {
  return toAsciiSafe(str)
    .replace(/\\/g, '\\\\')
    .replace(/\(/g, '\\(')
    .replace(/\)/g, '\\)');
}

function strToBytes(str: string): Uint8Array {
  const out = new Uint8Array(str.length);
  for (let i = 0; i < str.length; i++) {
    out[i] = str.charCodeAt(i) & 0xff;
  }
  return out;
}

/**
 * Generates a real multi-page A4 Landscape PDF document directly in memory
 * so downloads work reliably inside sandboxed iframes without popup blockers.
 */
export function exportTableToPdf(
  filename: string,
  title: string,
  headers: string[],
  rows: (string | number | boolean)[][]
) {
  const safeName = filename.toLowerCase().endsWith('.pdf') ? filename : `${filename}.pdf`;
  const pageW = 842;
  const pageH = 595;
  const marginX = 24;
  const usableW = pageW - marginX * 2;

  const colCount = Math.max(1, headers.length);
  const weights = headers.map((h, ci) => {
    let maxLen = h.length;
    for (let r = 0; r < Math.min(rows.length, 40); r++) {
      const len = String(rows[r]?.[ci] ?? '').length;
      if (len > maxLen) maxLen = len;
    }
    return Math.min(28, Math.max(6, maxLen));
  });
  const totalWeight = weights.reduce((a, b) => a + b, 0) || 1;
  const colWidths = weights.map((w) => (w / totalWeight) * usableW);

  const rowH = 16;
  const headerTopY = 528;
  const rowsPerPage = 29;
  const totalPages = Math.max(1, Math.ceil(rows.length / rowsPerPage));
  const timestamp = new Date().toISOString().replace('T', ' ').slice(0, 19);

  const pageStreams: string[] = [];

  for (let p = 0; p < totalPages; p++) {
    const slice = rows.slice(p * rowsPerPage, (p + 1) * rowsPerPage);
    const cmds: string[] = [];

    // Top corporate navy banner
    cmds.push(`0.059 0.090 0.165 rg`);
    cmds.push(`${marginX} 546 ${usableW} 30 re f`);
    cmds.push(`1 1 1 rg`);
    cmds.push(`BT /F2 11 Tf ${marginX + 10} 558 Td (${pdfEsc(title)}) Tj ET`);
    cmds.push(`0.796 0.835 0.882 rg`);
    cmds.push(
      `BT /F1 8 Tf ${pageW - marginX - 185} 558 Td (${pdfEsc(
        `${timestamp} | Page ${p + 1}/${totalPages}`
      )}) Tj ET`
    );

    // Table header row
    cmds.push(`0.118 0.161 0.231 rg`);
    cmds.push(`${marginX} ${headerTopY - rowH} ${usableW} ${rowH} re f`);
    cmds.push(`1 1 1 rg`);
    let cx = marginX;
    for (let c = 0; c < colCount; c++) {
      const cw = colWidths[c];
      const maxChars = Math.max(3, Math.floor((cw - 6) / 4.3));
      const hTxt = String(headers[c] ?? '').slice(0, maxChars);
      cmds.push(`BT /F2 7 Tf ${cx + 3} ${headerTopY - 11} Td (${pdfEsc(hTxt)}) Tj ET`);
      cx += cw;
    }

    // Data rows
    if (slice.length === 0) {
      cmds.push(`0.39 0.45 0.55 rg`);
      cmds.push(`BT /F1 8 Tf ${marginX + 8} ${headerTopY - 34} Td (No records in current filter) Tj ET`);
    } else {
      slice.forEach((row, rIdx) => {
        const yTop = headerTopY - rowH * (rIdx + 1);
        const yBot = yTop - rowH;
        if (rIdx % 2 === 1) {
          cmds.push(`0.973 0.980 0.988 rg`);
          cmds.push(`${marginX} ${yBot} ${usableW} ${rowH} re f`);
        }
        cmds.push(`0.886 0.910 0.941 RG 0.4 w`);
        cmds.push(`${marginX} ${yBot} m ${marginX + usableW} ${yBot} l S`);

        cmds.push(`0.059 0.090 0.165 rg`);
        let rx = marginX;
        for (let c = 0; c < colCount; c++) {
          const cw = colWidths[c];
          const maxChars = Math.max(3, Math.floor((cw - 6) / 4.1));
          let cellTxt = String(row[c] ?? '');
          if (cellTxt.length > maxChars) cellTxt = `${cellTxt.slice(0, maxChars - 2)}..`;
          cmds.push(`BT /F1 6.8 Tf ${rx + 3} ${yBot + 5} Td (${pdfEsc(cellTxt)}) Tj ET`);
          rx += cw;
        }
      });
    }

    // Footer summary
    cmds.push(`0.39 0.45 0.55 rg`);
    cmds.push(
      `BT /F1 7.5 Tf ${marginX} 22 Td (${pdfEsc(
        `FinLedger Query & Invoice Suite | Total Exported Rows: ${rows.length}`
      )}) Tj ET`
    );

    pageStreams.push(cmds.join('\n'));
  }

  // Assemble PDF objects
  const objects: string[] = [];
  // 1: Catalog, 2: Pages, 3: Font Regular, 4: Font Bold
  const pageIds: number[] = [];
  let nextObjId = 5;

  for (let i = 0; i < pageStreams.length; i++) {
    const contentId = nextObjId++;
    const pageId = nextObjId++;
    pageIds.push(pageId);
    objects[contentId] = `<< /Length ${pageStreams[i].length} >>\nstream\n${pageStreams[i]}\nendstream`;
    objects[pageId] = `<< /Type /Page /Parent 2 0 R /MediaBox [0 0 ${pageW} ${pageH}] /Resources << /Font << /F1 3 0 R /F2 4 0 R >> >> /Contents ${contentId} 0 R >>`;
  }

  objects[1] = `<< /Type /Catalog /Pages 2 0 R >>`;
  objects[2] = `<< /Type /Pages /Kids [${pageIds.map((id) => `${id} 0 R`).join(' ')}] /Count ${pageIds.length} >>`;
  objects[3] = `<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica >>`;
  objects[4] = `<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica-Bold >>`;

  const chunks: Uint8Array[] = [strToBytes('%PDF-1.4\n')];
  const offsets: number[] = [0];
  let byteLen = chunks[0].length;

  for (let id = 1; id < objects.length; id++) {
    offsets[id] = byteLen;
    const body = strToBytes(`${id} 0 obj\n${objects[id]}\nendobj\n`);
    chunks.push(body);
    byteLen += body.length;
  }

  const xrefOffset = byteLen;
  let xref = `xref\n0 ${objects.length}\n0000000000 65535 f \n`;
  for (let id = 1; id < objects.length; id++) {
    xref += `${String(offsets[id]).padStart(10, '0')} 00000 n \n`;
  }
  const trailer = `trailer\n<< /Size ${objects.length} /Root 1 0 R >>\nstartxref\n${xrefOffset}\n%%EOF`;
  chunks.push(strToBytes(xref + trailer));

  const totalBytes = chunks.reduce((acc, c) => acc + c.length, 0);
  const combined = new Uint8Array(totalBytes);
  let pos = 0;
  for (const c of chunks) {
    combined.set(c, pos);
    pos += c.length;
  }

  triggerBlobDownload(new Blob([combined], { type: 'application/pdf' }), safeName);
}

function splitCsvLine(line: string, delimiter: string): string[] {
  const out: string[] = [];
  let cur = '';
  let inQuotes = false;
  for (let i = 0; i < line.length; i++) {
    const ch = line[i];
    if (ch === '"') {
      if (inQuotes && line[i + 1] === '"') {
        cur += '"';
        i++;
      } else {
        inQuotes = !inQuotes;
      }
    } else if (ch === delimiter && !inQuotes) {
      out.push(cur.trim());
      cur = '';
    } else {
      cur += ch;
    }
  }
  out.push(cur.trim());
  return out;
}

export async function parseUploadedTableFile(
  file: File
): Promise<{ headers: string[]; rows: Record<string, string>[] }> {
  const text = (await file.text()).replace(/^\uFEFF/, '');
  const lowerName = file.name.toLowerCase();

  if (lowerName.endsWith('.json') || text.trim().startsWith('[') || text.trim().startsWith('{')) {
    const parsed = JSON.parse(text) as unknown;
    const arr = Array.isArray(parsed)
      ? parsed
      : parsed && typeof parsed === 'object' && Array.isArray((parsed as { rows?: unknown[] }).rows)
        ? (parsed as { rows: unknown[] }).rows
        : [];
    const normalized = arr
      .filter((item): item is Record<string, unknown> => Boolean(item && typeof item === 'object'))
      .map((obj) => {
        const rec: Record<string, string> = {};
        for (const [k, v] of Object.entries(obj)) {
          rec[k] = v == null ? '' : String(v);
        }
        return rec;
      });
    const headers = normalized.length > 0 ? Object.keys(normalized[0]) : [];
    return { headers, rows: normalized };
  }

  if (text.includes('<Workbook') || text.includes('<Row>')) {
    const doc = new DOMParser().parseFromString(text, 'text/xml');
    const xmlRows = Array.from(doc.getElementsByTagName('Row'));
    const matrix: string[][] = xmlRows.map((r) =>
      Array.from(r.getElementsByTagName('Cell')).map((c) => c.textContent?.trim() || '')
    );
    // Skip title row if first row only has 1 non-empty cell and second row has >= 2 headers
    const headerIdx = matrix.length > 1 && matrix[0].length === 1 && matrix[1].length > 1 ? 1 : 0;
    const headers = matrix[headerIdx] || [];
    const rows = matrix.slice(headerIdx + 1).map((cols) => {
      const rec: Record<string, string> = {};
      headers.forEach((h, idx) => {
        rec[h] = cols[idx] ?? '';
      });
      return rec;
    });
    return { headers, rows: rows.filter((r) => Object.values(r).some(Boolean)) };
  }

  const lines = text.split(/\r?\n/).filter((l) => l.trim().length > 0);
  if (lines.length === 0) return { headers: [], rows: [] };
  const delimiter = lines[0].includes(';') && !lines[0].includes(',') ? ';' : ',';
  const headers = splitCsvLine(lines[0], delimiter);
  const rows = lines.slice(1).map((line) => {
    const cols = splitCsvLine(line, delimiter);
    const rec: Record<string, string> = {};
    headers.forEach((h, idx) => {
      rec[h] = cols[idx] ?? '';
    });
    return rec;
  });
  return { headers, rows: rows.filter((r) => Object.values(r).some(Boolean)) };
}

