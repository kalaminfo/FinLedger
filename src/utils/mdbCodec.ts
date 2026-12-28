import type {
  CompanyRow,
  DecisionRecord,
  DraftRecord,
  EdiTransactionRecord,
  FieldSchemaRule,
  IdentificationRecord,
  QueryLineRecord,
  RequestLineRecord,
  ScenarioMatrixRule,
  StatusHistoryEntry,
  SupplierRow,
  WorkbookData,
} from '../types';

/**
 * Pure-JS/TS Microsoft Access Jet 4.0 (.mdb) Binary Codec
 * Runs identically in Node.js (server.ts) and Browser / 1-File Offline HTML.
 */

const PAGE_SIZE = 4096;
const HEADER_RC4_KEY = [0xc7, 0xda, 0x39, 0x6b];

export interface MdbColumnDef {
  name: string;
  type: 'long' | 'integer' | 'double' | 'text' | 'memo';
}

export interface MdbTableInput {
  name: string;
  columns: MdbColumnDef[];
  rows: Record<string, string | number | null | undefined>[];
}

function rc4(key: number[], data: Uint8Array): Uint8Array {
  const s = new Uint8Array(256);
  for (let i = 0; i < 256; i++) s[i] = i;
  let j = 0;
  for (let i = 0; i < 256; i++) {
    j = (j + s[i] + key[i % key.length]) & 0xff;
    const t = s[i];
    s[i] = s[j];
    s[j] = t;
  }
  const out = new Uint8Array(data.length);
  let i = 0;
  j = 0;
  for (let k = 0; k < data.length; k++) {
    i = (i + 1) & 0xff;
    j = (j + s[i]) & 0xff;
    const t = s[i];
    s[i] = s[j];
    s[j] = t;
    out[k] = data[k] ^ s[(s[i] + s[j]) & 0xff];
  }
  return out;
}

function encodeJetText(str: string): Uint8Array {
  const s = String(str ?? '');
  if (!s) return new Uint8Array(0);
  let allLatin1NoZero = true;
  for (let i = 0; i < s.length; i++) {
    const c = s.charCodeAt(i);
    if (c === 0 || c > 0xff) {
      allLatin1NoZero = false;
      break;
    }
  }
  if (allLatin1NoZero) {
    const out = new Uint8Array(2 + s.length);
    out[0] = 0xff;
    out[1] = 0xfe;
    for (let i = 0; i < s.length; i++) out[2 + i] = s.charCodeAt(i);
    return out;
  }
  const out = new Uint8Array(s.length * 2);
  const dv = new DataView(out.buffer);
  for (let i = 0; i < s.length; i++) {
    dv.setUint16(i * 2, s.charCodeAt(i), true);
  }
  return out;
}

function encodeUtf16Le(str: string): Uint8Array {
  const out = new Uint8Array(str.length * 2);
  const dv = new DataView(out.buffer);
  for (let i = 0; i < str.length; i++) {
    dv.setUint16(i * 2, str.charCodeAt(i), true);
  }
  return out;
}

function setU16(buf: Uint8Array, off: number, val: number) {
  buf[off] = val & 0xff;
  buf[off + 1] = (val >>> 8) & 0xff;
}

function setU32(buf: Uint8Array, off: number, val: number) {
  buf[off] = val & 0xff;
  buf[off + 1] = (val >>> 8) & 0xff;
  buf[off + 2] = (val >>> 16) & 0xff;
  buf[off + 3] = (val >>> 24) & 0xff;
}

function setI32(buf: Uint8Array, off: number, val: number) {
  const dv = new DataView(buf.buffer, buf.byteOffset, buf.byteLength);
  dv.setInt32(off, val | 0, true);
}

function setI16(buf: Uint8Array, off: number, val: number) {
  const dv = new DataView(buf.buffer, buf.byteOffset, buf.byteLength);
  dv.setInt16(off, val | 0, true);
}

function setF64(buf: Uint8Array, off: number, val: number) {
  const dv = new DataView(buf.buffer, buf.byteOffset, buf.byteLength);
  dv.setFloat64(off, Number(val) || 0, true);
}

function makeDataPage(tableDefPage: number): Uint8Array {
  const p = new Uint8Array(PAGE_SIZE);
  p[0] = 0x01; // DataPage
  p[1] = 0x01;
  setU32(p, 4, tableDefPage);
  setU16(p, 12, 0); // recordCount = 0
  return p;
}

function appendRecordToDataPage(page: Uint8Array, record: Uint8Array): number | null {
  const count = page[12] | (page[13] << 8);
  const prevTop = count === 0 ? PAGE_SIZE : ((page[12 + count * 2] | (page[13 + count * 2] << 8)) & 0x1fff);
  const headerEnd = 14 + (count + 1) * 2;
  const newStart = prevTop - record.length;
  if (newStart < headerEnd + 4) return null;
  page.set(record, newStart);
  setU16(page, 12, count + 1);
  setU16(page, 14 + count * 2, newStart);
  return count;
}

const COL_TYPE_CODE: Record<MdbColumnDef['type'], number> = {
  integer: 0x03,
  long: 0x04,
  double: 0x07,
  text: 0x0a,
  memo: 0x0c,
};

const COL_FIXED_SIZE: Partial<Record<MdbColumnDef['type'], number>> = {
  integer: 2,
  long: 4,
  double: 8,
};

export function buildJet4Mdb(tablesInput: MdbTableInput[]): Uint8Array {
  const pages: Uint8Array[] = [];
  const allocPage = (buf?: Uint8Array): number => {
    const idx = pages.length;
    pages.push(buf || new Uint8Array(PAGE_SIZE));
    return idx;
  };

  // Page 0: DatabaseDefinitionPage
  allocPage();
  // Page 1: Global PageUsageBitmaps placeholder
  const p1 = new Uint8Array(PAGE_SIZE);
  p1[0] = 0x05;
  allocPage(p1);
  // Page 2: MSysObjects TableDefinitionPage (reserved at index 2 per Jet4 spec)
  allocPage();

  interface BuiltTableMeta {
    name: string;
    defPage: number;
  }

  const writeTable = (
    tbl: MdbTableInput,
    fixedDefPage?: number
  ): BuiltTableMeta => {
    const defPage = fixedDefPage ?? allocPage();
    // Order columns: fixed first, then variable
    const fixedCols: { def: MdbColumnDef; origIdx: number; fixedOffset: number; size: number }[] = [];
    const varCols: { def: MdbColumnDef; origIdx: number; varIdx: number }[] = [];
    let fixedOffset = 0;
    tbl.columns.forEach((col, idx) => {
      const fSize = COL_FIXED_SIZE[col.type];
      if (fSize) {
        fixedCols.push({ def: col, origIdx: idx, fixedOffset, size: fSize });
        fixedOffset += fSize;
      } else {
        varCols.push({ def: col, origIdx: idx, varIdx: varCols.length });
      }
    });
    const orderedCols = [
      ...fixedCols.map((f) => ({ ...f, isFixed: true as const })),
      ...varCols.map((v) => ({ ...v, isFixed: false as const })),
    ];

    // Memo overflow pages (allocated lazily when a Memo field exceeds inline threshold)
    const memoOverflowPages: number[] = [];
    let curMemoPageIdx = -1;

    const allocLongValueRow = (payload: Uint8Array): number => {
      // Max single row payload on a blank data page ~ 3900 bytes
      if (payload.length <= 3600) {
        if (curMemoPageIdx === -1) {
          curMemoPageIdx = allocPage(makeDataPage(defPage));
          memoOverflowPages.push(curMemoPageIdx);
        }
        let rowIdx = appendRecordToDataPage(pages[curMemoPageIdx], payload);
        if (rowIdx === null) {
          curMemoPageIdx = allocPage(makeDataPage(defPage));
          memoOverflowPages.push(curMemoPageIdx);
          rowIdx = appendRecordToDataPage(pages[curMemoPageIdx], payload)!;
        }
        return (curMemoPageIdx << 8) | rowIdx;
      }
      // Multi-page chain (TYPE_OTHER_PAGES)
      const chunkMax = 3500;
      const chunks: Uint8Array[] = [];
      for (let off = 0; off < payload.length; off += chunkMax) {
        chunks.push(payload.subarray(off, off + chunkMax));
      }
      let nextPageRow = 0;
      for (let ci = chunks.length - 1; ci >= 0; ci--) {
        const ch = chunks[ci];
        const seg = new Uint8Array(4 + ch.length);
        setU32(seg, 0, nextPageRow);
        seg.set(ch, 4);
        const mp = allocPage(makeDataPage(defPage));
        memoOverflowPages.push(mp);
        const rIdx = appendRecordToDataPage(pages[mp], seg)!;
        nextPageRow = (mp << 8) | rIdx;
      }
      return nextPageRow;
    };

    const dataPageIndices: number[] = [];
    let curDataPageIdx = -1;

    const totalCols = orderedCols.length;
    const bitmaskSize = Math.ceil(totalCols / 8);

    for (const row of tbl.rows) {
      // Build fixed block + variable blocks
      const fixedBytes = new Uint8Array(fixedOffset);
      const nullMask = new Uint8Array(bitmaskSize);
      const varBuffers: Uint8Array[] = [];

      for (const f of fixedCols) {
        const raw = row[f.def.name];
        if (raw === null || raw === undefined || raw === '') continue;
        nullMask[f.origIdx >> 3] |= 1 << (f.origIdx & 7);
        const num = Number(raw) || 0;
        if (f.def.type === 'integer') setI16(fixedBytes, f.fixedOffset, num);
        else if (f.def.type === 'long') setI32(fixedBytes, f.fixedOffset, num);
        else if (f.def.type === 'double') setF64(fixedBytes, f.fixedOffset, num);
      }

      for (const v of varCols) {
        const raw = row[v.def.name];
        if (raw === null || raw === undefined || raw === '') {
          varBuffers.push(new Uint8Array(0));
          continue;
        }
        nullMask[v.origIdx >> 3] |= 1 << (v.origIdx & 7);
        const str = String(raw);
        if (v.def.type === 'text') {
          varBuffers.push(encodeJetText(str.slice(0, 255)));
        } else {
          const encoded = encodeJetText(str);
          if (encoded.length <= 280) {
            const memo = new Uint8Array(12 + encoded.length);
            memo[0] = encoded.length & 0xff;
            memo[1] = (encoded.length >>> 8) & 0xff;
            memo[2] = (encoded.length >>> 16) & 0xff;
            memo[3] = 0x80; // TYPE_THIS_PAGE
            memo.set(encoded, 12);
            varBuffers.push(memo);
          } else {
            const memoType = encoded.length <= 3600 ? 0x40 : 0x00;
            const ptr = allocLongValueRow(encoded);
            const memo = new Uint8Array(12);
            memo[0] = encoded.length & 0xff;
            memo[1] = (encoded.length >>> 8) & 0xff;
            memo[2] = (encoded.length >>> 16) & 0xff;
            memo[3] = memoType;
            setU32(memo, 4, ptr);
            varBuffers.push(memo);
          }
        }
      }

      const varCount = varCols.length;
      const varPayloadLen = varBuffers.reduce((s, b) => s + b.length, 0);
      const varFooterLen = varCount > 0 ? 2 + (varCount + 1) * 2 : 0;
      const recLen = 2 + fixedOffset + varPayloadLen + varFooterLen + bitmaskSize;
      const rec = new Uint8Array(recLen);

      setU16(rec, 0, totalCols);
      rec.set(fixedBytes, 2);

      let cursor = 2 + fixedOffset;
      const varOffsets: number[] = [];
      for (const vb of varBuffers) {
        varOffsets.push(cursor);
        rec.set(vb, cursor);
        cursor += vb.length;
      }
      varOffsets.push(cursor);

      const recEnd = recLen - 1;
      rec.set(nullMask, recEnd - bitmaskSize + 1);

      if (varCount > 0) {
        setU16(rec, recEnd - bitmaskSize - 1, varCount);
        for (let vi = 0; vi <= varCount; vi++) {
          setU16(rec, recEnd - bitmaskSize - 3 - vi * 2, varOffsets[vi]);
        }
      }

      if (curDataPageIdx === -1) {
        curDataPageIdx = allocPage(makeDataPage(defPage));
        dataPageIndices.push(curDataPageIdx);
      }
      if (appendRecordToDataPage(pages[curDataPageIdx], rec) === null) {
        curDataPageIdx = allocPage(makeDataPage(defPage));
        dataPageIndices.push(curDataPageIdx);
        if (appendRecordToDataPage(pages[curDataPageIdx], rec) === null) {
          throw new Error(`Row too large for Jet4 page in table ${tbl.name}`);
        }
      }
    }

    // Usage Map (type 0x00) inside its own page
    const maxDataPage = dataPageIndices.length ? Math.max(...dataPageIndices) : 0;
    const bitmapBytesLen = Math.max(4, Math.ceil((maxDataPage + 1) / 8));
    const usageRow = new Uint8Array(5 + bitmapBytesLen);
    usageRow[0] = 0x00;
    setU32(usageRow, 1, 0); // pageStart = 0
    for (const dp of dataPageIndices) {
      usageRow[5 + (dp >> 3)] |= 1 << (dp & 7);
    }
    const usagePageIdx = allocPage(makeDataPage(defPage));
    const usageRowIdx = appendRecordToDataPage(pages[usagePageIdx], usageRow)!;
    const usageMapPtr = (usagePageIdx << 8) | usageRowIdx;

    // Build TableDefinition binary stream (63 bytes header + N*25 col defs + names)
    const nameChunks = orderedCols.map((c) => {
      const u = encodeUtf16Le(c.def.name);
      const entry = new Uint8Array(2 + u.length);
      setU16(entry, 0, u.length);
      entry.set(u, 2);
      return entry;
    });
    const namesTotal = nameChunks.reduce((s, x) => s + x.length, 0);
    const tdefPayloadLen = 63 + totalCols * 25 + namesTotal;
    const tdefFull = new Uint8Array(tdefPayloadLen);

    setU32(tdefFull, 16, tbl.rows.length); // rowCount
    setU16(tdefFull, 43, varCols.length); // variableColumnCount
    setU16(tdefFull, 45, totalCols); // columnCount
    setU32(tdefFull, 47, 0); // logicalIndexCount
    setU32(tdefFull, 51, 0); // realIndexCount
    setU32(tdefFull, 55, usageMapPtr); // usageMapPtr

    let colPos = 63;
    for (const oc of orderedCols) {
      const colBuf = new Uint8Array(25);
      colBuf[0] = COL_TYPE_CODE[oc.def.type];
      setU16(colBuf, 5, oc.origIdx); // indexOffset (read as uint8 in Table.js)
      setU16(colBuf, 7, oc.isFixed ? 0 : oc.varIdx); // variableIndexOffset
      colBuf[15] = oc.isFixed ? 0x03 : 0x02; // fixedLength+nullable or nullable
      setU16(colBuf, 21, oc.isFixed ? oc.fixedOffset : 0);
      const colSize = oc.isFixed
        ? oc.size
        : oc.def.type === 'text'
          ? 510
          : 0;
      setU16(colBuf, 23, colSize);
      tdefFull.set(colBuf, colPos);
      colPos += 25;
    }

    for (const nc of nameChunks) {
      tdefFull.set(nc, colPos);
      colPos += nc.length;
    }

    // Split tdefFull across defPage (+ continuation pages if > 4096 bytes)
    const firstChunk = tdefFull.subarray(0, Math.min(PAGE_SIZE, tdefFull.length));
    const dpBuf = pages[defPage];
    dpBuf.set(firstChunk, 0);
    dpBuf[0] = 0x02; // TableDefinition
    dpBuf[1] = 0x01;
    let offset = firstChunk.length;
    let prevPageIdx = defPage;
    while (offset < tdefFull.length) {
      const contIdx = allocPage();
      setU32(pages[prevPageIdx], 4, contIdx);
      const slice = tdefFull.subarray(offset, Math.min(tdefFull.length, offset + (PAGE_SIZE - 8)));
      pages[contIdx][0] = 0x02;
      pages[contIdx][1] = 0x01;
      pages[contIdx].set(slice, 8);
      offset += slice.length;
      prevPageIdx = contIdx;
    }
    setU32(pages[prevPageIdx], 4, 0);

    // Silence unused variable lint
    void memoOverflowPages;

    return { name: tbl.name, defPage };
  };

  // Write all user tables first so we know their TableDefinition page IDs
  const builtTables: BuiltTableMeta[] = [];
  for (const tbl of tablesInput) {
    builtTables.push(writeTable(tbl));
  }

  // Write MSysObjects at Page 2
  const sysObjectsRows: Record<string, string | number>[] = [
    { Id: 2, Name: 'MSysObjects', Type: 1, Flags: -2147483648 },
    ...builtTables.map((bt) => ({
      Id: bt.defPage,
      Name: bt.name,
      Type: 1,
      Flags: 0,
    })),
  ];
  writeTable(
    {
      name: 'MSysObjects',
      columns: [
        { name: 'Id', type: 'long' },
        { name: 'Type', type: 'integer' },
        { name: 'Flags', type: 'long' },
        { name: 'Name', type: 'text' },
      ],
      rows: sysObjectsRows,
    },
    2
  );

  // Populate Page 0 header (Jet 4 + RC4 encrypted metadata block 0x18..0x97)
  const p0 = pages[0];
  p0[0] = 0x00;
  p0[1] = 0x01;
  const sig = 'Standard Jet DB\0';
  for (let i = 0; i < sig.length; i++) p0[4 + i] = sig.charCodeAt(i);
  setU32(p0, 0x14, 0x01); // JET 4

  const headerBlock = new Uint8Array(128);
  // defaultSortOrder at 0x6e - 0x18 = 0x56 (86)
  headerBlock[0x6e - 0x18] = 0x09;
  headerBlock[0x6e - 0x18 + 1] = 0x04;
  headerBlock[0x6e - 0x18 + 2] = 0x00;
  headerBlock[0x6e - 0x18 + 3] = 0x00;
  // creationDate at 0x72 - 0x18 = 0x5a (90)
  const accessDays = Date.now() / 86400000 + 25569;
  setF64(headerBlock, 0x72 - 0x18, accessDays);

  const encHeader = rc4(HEADER_RC4_KEY, headerBlock);
  p0.set(encHeader, 0x18);

  // Concatenate all pages
  const out = new Uint8Array(pages.length * PAGE_SIZE);
  for (let pi = 0; pi < pages.length; pi++) {
    out.set(pages[pi], pi * PAGE_SIZE);
  }
  return out;
}

/**
 * Pure-JS/Browser Jet 4/3 Reader for 1-File Standalone HTML .MDB imports
 * (Node server.ts continues using full `mdb-reader` npm package as well).
 */
export function parseJetMdbBrowser(bytes: Uint8Array): Record<string, Record<string, unknown>[]> {
  if (bytes.length < PAGE_SIZE || bytes[0] !== 0x00) {
    throw new Error('Invalid Microsoft Access .mdb file.');
  }
  const version = bytes[0x14];
  const isJet3 = version === 0x00;
  const p0 = new Uint8Array(bytes.slice(0, PAGE_SIZE));
  const decHdr = rc4(HEADER_RC4_KEY, p0.subarray(0x18, 0x18 + (isJet3 ? 126 : 128)));
  p0.set(decHdr, 0x18);

  const dv0 = new DataView(p0.buffer, p0.byteOffset, p0.byteLength);
  const key = [p0[0x3e], p0[0x3f], p0[0x40], p0[0x41]];
  const hasEnc = key.some((b) => b !== 0);

  const getPage = (pageIdx: number): Uint8Array => {
    if (pageIdx === 0) return p0;
    const off = pageIdx * PAGE_SIZE;
    if (off + PAGE_SIZE > bytes.length) throw new Error(`Missing page ${pageIdx}`);
    const raw = new Uint8Array(bytes.slice(off, off + PAGE_SIZE));
    if (!hasEnc) return raw;
    const pageKey = [
      key[0] ^ (pageIdx & 0xff),
      key[1] ^ ((pageIdx >>> 8) & 0xff),
      key[2] ^ ((pageIdx >>> 16) & 0xff),
      key[3] ^ ((pageIdx >>> 24) & 0xff),
    ];
    return rc4(pageKey, raw);
  };

  const uncompress = (buf: Uint8Array): string => {
    if (!buf.length) return '';
    if (isJet3) {
      let s = '';
      for (let i = 0; i < buf.length; i++) s += String.fromCharCode(buf[i]);
      return s;
    }
    if (buf.length > 2 && buf[0] === 0xff && buf[1] === 0xfe) {
      let compressed = true;
      let i = 2;
      let out = '';
      while (i < buf.length) {
        if (buf[i] === 0) {
          compressed = !compressed;
          i++;
        } else if (compressed) {
          out += String.fromCharCode(buf[i++]);
        } else if (i + 1 < buf.length) {
          out += String.fromCharCode(buf[i] | (buf[i + 1] << 8));
          i += 2;
        } else break;
      }
      return out;
    }
    let out = '';
    for (let i = 0; i + 1 < buf.length; i += 2) {
      out += String.fromCharCode(buf[i] | (buf[i + 1] << 8));
    }
    return out;
  };

  const findRow = (pageBuf: Uint8Array, row: number): Uint8Array => {
    const rco = isJet3 ? 8 : 12;
    const dv = new DataView(pageBuf.buffer, pageBuf.byteOffset, pageBuf.byteLength);
    const start = dv.getUint16(rco + 2 + row * 2, true) & 0x1fff;
    const nextStart = row === 0 ? PAGE_SIZE : (dv.getUint16(rco + row * 2, true) & 0x1fff);
    return pageBuf.subarray(start, nextStart);
  };

  const findPageRow = (ptr: number): Uint8Array => {
    return findRow(getPage(ptr >>> 8), ptr & 0xff);
  };

  const readTable = (defPageIdx: number): Record<string, unknown>[] => {
    const chunks: Uint8Array[] = [];
    let cur = defPageIdx;
    const seen = new Set<number>();
    while (cur > 0 && !seen.has(cur)) {
      seen.add(cur);
      const pg = getPage(cur);
      if (pg[0] !== 0x02) throw new Error('Expected TableDefinition page');
      chunks.push(chunks.length === 0 ? pg : pg.subarray(8));
      cur = new DataView(pg.buffer, pg.byteOffset, pg.byteLength).getUint32(4, true);
    }
    const totalLen = chunks.reduce((s, c) => s + c.length, 0);
    const tdef = new Uint8Array(totalLen);
    let cp = 0;
    for (const c of chunks) {
      tdef.set(c, cp);
      cp += c.length;
    }
    const tdv = new DataView(tdef.buffer, tdef.byteOffset, tdef.byteLength);
    const varColCount = tdv.getUint16(isJet3 ? 23 : 43, true);
    const colCount = tdv.getUint16(isJet3 ? 25 : 45, true);
    const realIdxCount = tdv.getInt32(isJet3 ? 31 : 51, true);
    const usagePtr = tdv.getUint32(isJet3 ? 35 : 55, true);

    const colEntrySize = isJet3 ? 18 : 25;
    let pos = (isJet3 ? 43 : 63) + realIdxCount * (isJet3 ? 8 : 12);
    let namePos = pos + colCount * colEntrySize;

    const cols: {
      name: string;
      type: number;
      index: number;
      varIdx: number;
      size: number;
      fixedIdx: number;
      fixed: boolean;
    }[] = [];

    for (let i = 0; i < colCount; i++) {
      const type = tdef[pos];
      const nameLen = isJet3 ? tdef[namePos] : tdv.getUint16(namePos, true);
      namePos += isJet3 ? 1 : 2;
      const name = uncompress(tdef.subarray(namePos, namePos + nameLen));
      namePos += nameLen;
      const flags = tdef[pos + (isJet3 ? 13 : 15)];
      cols.push({
        name,
        type,
        index: tdef[pos + (isJet3 ? 3 : 5)],
        varIdx: tdef[pos + (isJet3 ? 4 : 7)],
        size: type === 1 ? 0 : tdv.getUint16(pos + (isJet3 ? 16 : 23), true),
        fixedIdx: tdv.getUint16(pos + (isJet3 ? 14 : 21), true),
        fixed: !!(flags & 0x01),
      });
      pos += colEntrySize;
    }

    const uBuf = findPageRow(usagePtr);
    const dataPages: number[] = [];
    const readBitmap = (bm: Uint8Array, startPage: number) => {
      for (let bi = 0; bi < bm.length * 8; bi++) {
        if ((bm[bi >> 3] & (1 << (bi & 7))) !== 0) dataPages.push(startPage + bi);
      }
    };
    if (uBuf[0] === 0x00) {
      const pStart = new DataView(uBuf.buffer, uBuf.byteOffset, uBuf.byteLength).getUint32(1, true);
      readBitmap(uBuf.subarray(5), pStart);
    } else if (uBuf[0] === 0x01) {
      const udv = new DataView(uBuf.buffer, uBuf.byteOffset, uBuf.byteLength);
      const bmLen = (PAGE_SIZE - 4) * 8;
      const maps = Math.floor((uBuf.length - 1) / 4);
      for (let mi = 0; mi < maps; mi++) {
        const mp = udv.getUint32(1 + mi * 4, true);
        if (mp > 0) readBitmap(getPage(mp).subarray(4), mi * bmLen);
      }
    }

    const rows: Record<string, unknown>[] = [];
    for (const dpIdx of dataPages) {
      const dp = getPage(dpIdx);
      if (dp[0] !== 0x01) continue;
      const rco = isJet3 ? 8 : 12;
      const ddv = new DataView(dp.buffer, dp.byteOffset, dp.byteLength);
      const recCount = ddv.getUint16(rco, true);
      for (let r = 0; r < recCount; r++) {
        let rStart = ddv.getUint16(rco + 2 + r * 2, true);
        if (rStart & 0x4000) continue;
        rStart &= 0x1fff;
        const rNext = r === 0 ? PAGE_SIZE : (ddv.getUint16(rco + r * 2, true) & 0x1fff);
        const rEnd = rNext - 1;
        const rowCols = isJet3 ? dp[rStart] : ddv.getUint16(rStart, true);
        const bmSize = Math.ceil(rowCols / 8);
        let rowVarCount = 0;
        const varOffs: number[] = [];
        if (varColCount > 0) {
          if (isJet3) {
            rowVarCount = dp[rEnd - bmSize];
            const recLen = rEnd - rStart + 1;
            let jumps = Math.floor((recLen - 1) / 256);
            const colPtr = rEnd - bmSize - jumps - 1;
            if ((colPtr - rStart - rowVarCount) / 256 < jumps) jumps--;
            let used = 0;
            for (let vi = 0; vi <= rowVarCount; vi++) {
              while (used < jumps && vi === dp[rEnd - bmSize - used - 1]) used++;
              varOffs.push(dp[colPtr - vi] + used * 256);
            }
          } else {
            rowVarCount = ddv.getUint16(rEnd - bmSize - 1, true);
            for (let vi = 0; vi <= rowVarCount; vi++) {
              varOffs.push(ddv.getUint16(rEnd - bmSize - 3 - vi * 2, true));
            }
          }
        }
        const rowFixedCount = rowCols - rowVarCount;
        const nullMask = dp.subarray(rEnd - bmSize + 1, rEnd + 1);
        const obj: Record<string, unknown> = {};
        let fixedFound = 0;

        for (const col of [...cols].sort((a, b) => a.index - b.index)) {
          const isSet = (nullMask[col.index >> 3] & (1 << (col.index & 7))) !== 0;
          let val: unknown = isSet ? undefined : null;
          let st = 0;
          let sz = 0;
          if (col.fixed && fixedFound < rowFixedCount) {
            st = rStart + col.fixedIdx + (isJet3 ? 1 : 2);
            sz = col.size;
            fixedFound++;
          } else if (!col.fixed && col.varIdx < rowVarCount) {
            st = rStart + varOffs[col.varIdx];
            sz = varOffs[col.varIdx + 1] - varOffs[col.varIdx];
          } else {
            val = null;
          }
          if (col.type === 1) {
            val = val === undefined;
          } else if (val !== null) {
            const slice = dp.subarray(st, st + sz);
            const sdv = new DataView(slice.buffer, slice.byteOffset, slice.byteLength);
            if (col.type === 2) val = slice[0];
            else if (col.type === 3) val = sdv.getInt16(0, true);
            else if (col.type === 4) val = sdv.getInt32(0, true);
            else if (col.type === 6) val = sdv.getFloat32(0, true);
            else if (col.type === 7) val = sdv.getFloat64(0, true);
            else if (col.type === 0x0a) val = uncompress(slice);
            else if (col.type === 0x0c) {
              const mLen = slice[0] | (slice[1] << 8) | (slice[2] << 16);
              const mType = slice[3];
              if (mType === 0x80) val = uncompress(slice.subarray(12, 12 + mLen));
              else if (mType === 0x40) {
                const ptr = sdv.getUint32(4, true);
                val = uncompress(findPageRow(ptr).subarray(0, mLen));
              } else if (mType === 0x00) {
                let ptr = sdv.getUint32(4, true);
                const chunks: Uint8Array[] = [];
                let got = 0;
                const vset = new Set<number>();
                while (got < mLen && ptr > 0 && !vset.has(ptr)) {
                  vset.add(ptr);
                  const rb = findPageRow(ptr);
                  chunks.push(rb.subarray(4));
                  got += rb.length - 4;
                  ptr = new DataView(rb.buffer, rb.byteOffset, rb.byteLength).getUint32(0, true);
                }
                const full = new Uint8Array(Math.min(mLen, got));
                let fp = 0;
                for (const ch of chunks) {
                  const take = Math.min(ch.length, full.length - fp);
                  full.set(ch.subarray(0, take), fp);
                  fp += take;
                }
                val = uncompress(full);
              } else val = '';
            } else val = uncompress(slice);
          }
          obj[col.name] = val;
        }
        rows.push(obj);
      }
    }
    return rows;
  };

  void dv0;
  const sysRows = readTable(2);
  const result: Record<string, Record<string, unknown>[]> = {};
  for (const so of sysRows) {
    const objType = Number(so.Type || 0) & 0x7f;
    const flags = Number(so.Flags || 0);
    const name = String(so.Name || '');
    const id = Number(so.Id || 0) & 0x00ffffff;
    if (objType === 1 && flags === 0 && name && !name.startsWith('MSys') && id > 0) {
      result[name] = readTable(id);
    }
  }
  return result;
}

export function buildWorkbookMdbBytes(wb: WorkbookData): Uint8Array {
  const tables: MdbTableInput[] = [
    {
      name: 'tblDraft',
      columns: [
        { name: 'ID', type: 'text' },
        { name: 'Company', type: 'text' },
        { name: 'Supplier', type: 'text' },
        { name: 'NInvoiceCredit', type: 'text' },
        { name: 'RefAZ', type: 'text' },
        { name: 'JobNumber', type: 'text' },
        { name: 'Amount', type: 'double' },
        { name: 'Statut', type: 'text' },
        { name: 'DirectLink', type: 'memo' },
        { name: 'PdfFileName', type: 'text' },
        { name: 'PdfId', type: 'text' },
        { name: 'Comment', type: 'memo' },
        { name: 'CreatedAt', type: 'text' },
        { name: 'CreatedBy', type: 'text' },
        { name: 'StatusHistoryJson', type: 'memo' },
      ],
      rows: (wb.drafts || []).map((d: DraftRecord) => ({
        ID: d.id,
        Company: d.company,
        Supplier: d.supplier,
        NInvoiceCredit: d.invoiceCreditNo,
        RefAZ: d.refAZ,
        JobNumber: d.jobNumber || '',
        Amount: d.amount !== undefined && d.amount !== null ? Number(d.amount) || 0 : 0,
        Statut: d.statut || 'New',
        DirectLink: d.directLink || '',
        PdfFileName: d.pdfFileName || '',
        PdfId: d.pdfId || '',
        Comment: d.comment || '',
        CreatedAt: d.createdAt || '',
        CreatedBy: d.createdBy || '',
        StatusHistoryJson: JSON.stringify(d.statusHistory || []),
      })),
    },
    {
      name: 'tblQueryFollowUp',
      columns: [
        { name: 'ID', type: 'text' },
        { name: 'IDQuery', type: 'text' },
        { name: 'DateHourQuery', type: 'text' },
        { name: 'Company', type: 'text' },
        { name: 'Supplier', type: 'text' },
        { name: 'Team', type: 'text' },
        { name: 'Responsable', type: 'text' },
        { name: 'NumberInvoicesQuery', type: 'long' },
        { name: 'BrowseLinkPDF', type: 'memo' },
        { name: 'PdfFileName', type: 'text' },
        { name: 'PdfId', type: 'text' },
        { name: 'NInvoice', type: 'text' },
        { name: 'DateInvoice', type: 'text' },
        { name: 'Amount', type: 'double' },
        { name: 'TypeQuery', type: 'text' },
        { name: 'JobNumber', type: 'text' },
        { name: 'TypeCharge', type: 'text' },
        { name: 'DifferenceAmount', type: 'double' },
        { name: 'Comment', type: 'memo' },
        { name: 'Statut', type: 'text' },
        { name: 'CreatedBy', type: 'text' },
        { name: 'StatusHistoryJson', type: 'memo' },
      ],
      rows: (wb.queries || []).map((q: QueryLineRecord) => ({
        ID: q.id,
        IDQuery: q.idQuery,
        DateHourQuery: q.dateHourQuery,
        Company: q.company,
        Supplier: q.supplier,
        Team: q.team,
        Responsable: q.responsable,
        NumberInvoicesQuery: Number(q.numberInvoicesQuery) || 1,
        BrowseLinkPDF: q.browseLinkPdf || '',
        PdfFileName: q.pdfFileName || '',
        PdfId: q.pdfId || '',
        NInvoice: q.nInvoice,
        DateInvoice: q.dateInvoice,
        Amount: Number(q.amount) || 0,
        TypeQuery: q.typeQuery,
        JobNumber: q.jobNumber,
        TypeCharge: q.typeCharge,
        DifferenceAmount: Number(q.differenceAmount) || 0,
        Comment: q.comment || '',
        Statut: q.statut || 'New',
        CreatedBy: q.createdBy || '',
        StatusHistoryJson: JSON.stringify(q.statusHistory || []),
      })),
    },
    {
      name: 'tblRequests',
      columns: [
        { name: 'ID', type: 'text' },
        { name: 'IDRequest', type: 'text' },
        { name: 'DateHourRequest', type: 'text' },
        { name: 'Company', type: 'text' },
        { name: 'Supplier', type: 'text' },
        { name: 'Team', type: 'text' },
        { name: 'Responsable', type: 'text' },
        { name: 'NumberInvoicesRequest', type: 'long' },
        { name: 'BrowseLinkPDF', type: 'memo' },
        { name: 'PdfFileName', type: 'text' },
        { name: 'PdfId', type: 'text' },
        { name: 'NInvoice', type: 'text' },
        { name: 'DateInvoice', type: 'text' },
        { name: 'Amount', type: 'double' },
        { name: 'TypeRequest', type: 'text' },
        { name: 'JobNumber', type: 'text' },
        { name: 'TypeCharge', type: 'text' },
        { name: 'DifferenceAmount', type: 'double' },
        { name: 'Comment', type: 'memo' },
        { name: 'Statut', type: 'text' },
        { name: 'CreatedBy', type: 'text' },
        { name: 'StatusHistoryJson', type: 'memo' },
      ],
      rows: (wb.requests || []).map((r: RequestLineRecord) => ({
        ID: r.id,
        IDRequest: r.idRequest,
        DateHourRequest: r.dateHourRequest,
        Company: r.company,
        Supplier: r.supplier,
        Team: r.team,
        Responsable: r.responsable,
        NumberInvoicesRequest: Number(r.numberDocuments) || 1,
        BrowseLinkPDF: r.browseLinkPdf || '',
        PdfFileName: r.pdfFileName || '',
        PdfId: r.pdfId || '',
        NInvoice: r.nInvoice,
        DateInvoice: r.dateInvoice,
        Amount: Number(r.amount) || 0,
        TypeRequest: r.typeRequest,
        JobNumber: r.jobNumber,
        TypeCharge: r.typeCharge,
        DifferenceAmount: Number(r.differenceAmount) || 0,
        Comment: r.comment || '',
        Statut: r.statut || 'New',
        CreatedBy: r.createdBy || '',
        StatusHistoryJson: JSON.stringify(r.statusHistory || []),
      })),
    },
    {
      name: 'tblSuppliers',
      columns: [
        { name: 'ID', type: 'text' },
        { name: 'Company', type: 'text' },
        { name: 'SupplierName', type: 'text' },
        { name: 'Email', type: 'text' },
        { name: 'CodeAzyra', type: 'text' },
      ],
      rows: (wb.suppliers || []).map((s: SupplierRow) => ({
        ID: s.id,
        Company: s.company,
        SupplierName: s.supplierName,
        Email: s.email,
        CodeAzyra: s.codeAzyra,
      })),
    },
    {
      name: 'tblCompanies',
      columns: [
        { name: 'ID', type: 'text' },
        { name: 'Company', type: 'text' },
        { name: 'CodeAzyra', type: 'text' },
      ],
      rows: (wb.companies || []).map((c: CompanyRow) => ({
        ID: c.id,
        Company: c.company,
        CodeAzyra: c.codeAzyra,
      })),
    },
    {
      name: 'tblResponsible',
      columns: [
        { name: 'ID', type: 'text' },
        { name: 'Team', type: 'text' },
        { name: 'Responsible', type: 'text' },
        { name: 'Email', type: 'text' },
      ],
      rows: (wb.responsible || []).map((r) => ({
        ID: r.id,
        Team: r.team,
        Responsible: r.responsible,
        Email: r.email,
      })),
    },
    {
      name: 'tblTeams',
      columns: [
        { name: 'ID', type: 'text' },
        { name: 'Company', type: 'text' },
        { name: 'CodeAzyra', type: 'text' },
      ],
      rows: (wb.teams || []).map((t) => ({
        ID: t.id,
        Company: t.company,
        CodeAzyra: t.codeAzyra,
      })),
    },
    {
      name: 'tblChargeTypes',
      columns: [
        { name: 'ID', type: 'text' },
        { name: 'TypeCharge', type: 'text' },
        { name: 'TypeDisperancy', type: 'text' },
      ],
      rows: (wb.chargeTypes || []).map((c) => ({
        ID: c.id,
        TypeCharge: c.typeCharge,
        TypeDisperancy: c.typeDisperancy,
      })),
    },
    {
      name: 'tblQueryTypes',
      columns: [
        { name: 'ID', type: 'text' },
        { name: 'Concern', type: 'text' },
        { name: 'TypeQuery', type: 'text' },
      ],
      rows: (wb.queryTypes || []).map((q) => ({
        ID: q.id,
        Concern: q.concern,
        TypeQuery: q.typeQuery,
      })),
    },
    {
      name: 'tblStatuts',
      columns: [
        { name: 'ID', type: 'text' },
        { name: 'TypeStatut', type: 'text' },
      ],
      rows: (wb.statuses || []).map((s) => ({
        ID: s.id,
        TypeStatut: s.typeStatut,
      })),
    },
    {
      name: 'Unposted',
      columns: [
        { name: 'ID', type: 'text' },
        { name: 'Ledger', type: 'text' },
        { name: 'TransactionDescription', type: 'text' },
        { name: 'TheirReference', type: 'text' },
        { name: 'Queried', type: 'text' },
        { name: 'Name', type: 'text' },
        { name: 'AccountNumberSource', type: 'text' },
        { name: 'CreatedDate', type: 'text' },
        { name: 'Date', type: 'text' },
        { name: 'CompanyCode', type: 'text' },
        { name: 'OurReference', type: 'text' },
      ],
      rows: (wb.unposted || []).map((u) => ({
        ID: u.id,
        Ledger: u.Ledger,
        TransactionDescription: u.TransactionDescription,
        TheirReference: u.TheirReference,
        Queried: u.Queried,
        Name: u.Name,
        AccountNumberSource: u.AccountNumberSource,
        CreatedDate: u.CreatedDate,
        Date: u.Date,
        CompanyCode: u.CompanyCode,
        OurReference: u.OurReference,
      })),
    },
    ...(['identificationIE', 'identificationUK', 'identificationEFS'] as const).map((key) => {
      const tblName = key === 'identificationIE' ? 'IFQueryIE' : key === 'identificationUK' ? 'IFQueryUK' : 'IFQueryEFS';
      const rows = (wb[key] || []) as IdentificationRecord[];
      return {
        name: tblName,
        columns: [
          { name: 'ID', type: 'text' as const },
          { name: 'OurReference', type: 'text' as const },
          { name: 'TheirReference', type: 'text' as const },
          { name: 'Date', type: 'text' as const },
          { name: 'CreatedDate', type: 'text' as const },
          { name: 'CompanyCode', type: 'text' as const },
          { name: 'Name', type: 'text' as const },
          { name: 'QueryN', type: 'text' as const },
          { name: 'Responsable', type: 'text' as const },
          { name: 'JobNumber', type: 'text' as const },
          { name: 'TypeQuery', type: 'text' as const },
          { name: 'Statut', type: 'text' as const },
          { name: 'push1', type: 'text' as const },
          { name: 'push2', type: 'text' as const },
          { name: 'push3', type: 'text' as const },
        ],
        rows: rows.map((r) => ({
          ID: r.id,
          OurReference: r.OurReference,
          TheirReference: r.TheirReference,
          Date: r.Date,
          CreatedDate: r.CreatedDate,
          CompanyCode: r.CompanyCode,
          Name: r.Name,
          QueryN: r.QueryN,
          Responsable: r.Responsable,
          JobNumber: r.JobNumber,
          TypeQuery: r.TypeQuery,
          Statut: r.Statut,
          push1: r.push1,
          push2: r.push2,
          push3: r.push3,
        })),
      };
    }),
    {
      name: 'tblEDI',
      columns: [
        { name: 'ID', type: 'text' },
        { name: 'MessageType', type: 'text' },
        { name: 'Sender', type: 'text' },
        { name: 'Receiver', type: 'text' },
        { name: 'Reference', type: 'text' },
        { name: 'Status', type: 'text' },
        { name: 'AckStatus', type: 'text' },
        { name: 'ErrorCode', type: 'text' },
        { name: 'RetryCount', type: 'long' },
        { name: 'DurationMs', type: 'long' },
        { name: 'TransmittedAt', type: 'text' },
        { name: 'Amount', type: 'double' },
      ],
      rows: (wb.ediTransactions || []).map((e: EdiTransactionRecord) => ({
        ID: e.id,
        MessageType: e.messageType,
        Sender: e.sender,
        Receiver: e.receiver,
        Reference: e.reference,
        Status: e.status,
        AckStatus: e.ackStatus,
        ErrorCode: e.errorCode || '',
        RetryCount: e.retryCount,
        DurationMs: e.durationMs,
        TransmittedAt: e.transmittedAt,
        Amount: Number(e.amount) || 0,
      })),
    },
    {
      name: 'tblDecisions',
      columns: [
        { name: 'ID', type: 'text' },
        { name: 'Ref', type: 'text' },
        { name: 'Title', type: 'text' },
        { name: 'Problem', type: 'memo' },
        { name: 'Evidence', type: 'memo' },
        { name: 'FinancialImpact', type: 'text' },
        { name: 'OperationalImpact', type: 'text' },
        { name: 'RiskLevel', type: 'text' },
        { name: 'OptionsJson', type: 'memo' },
        { name: 'RecommendedAction', type: 'text' },
        { name: 'Owner', type: 'text' },
        { name: 'Status', type: 'text' },
        { name: 'Deadline', type: 'text' },
        { name: 'UpdatedAt', type: 'text' },
        { name: 'UpdatedBy', type: 'text' },
        { name: 'DecisionNote', type: 'memo' },
      ],
      rows: (wb.decisions || []).map((d: DecisionRecord) => ({
        ID: d.id,
        Ref: d.ref,
        Title: d.title,
        Problem: d.problem,
        Evidence: d.evidence,
        FinancialImpact: d.financialImpact,
        OperationalImpact: d.operationalImpact,
        RiskLevel: d.riskLevel,
        OptionsJson: JSON.stringify(d.options || []),
        RecommendedAction: d.recommendedAction,
        Owner: d.owner,
        Status: d.status,
        Deadline: d.deadline,
        UpdatedAt: d.updatedAt,
        UpdatedBy: d.updatedBy,
        DecisionNote: d.decisionNote || '',
      })),
    },
    {
      name: 'tblScenarioMatrix',
      columns: [
        { name: 'ID', type: 'text' },
        { name: 'TypeQuery', type: 'text' },
        { name: 'AppliesTo', type: 'text' },
        { name: 'CellsJson', type: 'memo' },
      ],
      rows: (wb.scenarioMatrix || []).map((m: ScenarioMatrixRule) => ({
        ID: m.id,
        TypeQuery: m.typeQuery,
        AppliesTo: m.appliesTo,
        CellsJson: JSON.stringify(m.cells || {}),
      })),
    },
    {
      name: 'tblFieldSchemas',
      columns: [
        { name: 'ID', type: 'text' },
        { name: 'Sheet', type: 'text' },
        { name: 'FieldName', type: 'text' },
        { name: 'DataType', type: 'text' },
        { name: 'MaxDigitsOrLimit', type: 'text' },
        { name: 'Exigible', type: 'text' },
        { name: 'VisibleTo', type: 'text' },
      ],
      rows: (wb.fieldSchemas || []).map((f: FieldSchemaRule) => ({
        ID: f.id,
        Sheet: f.sheet,
        FieldName: f.fieldName,
        DataType: f.dataType,
        MaxDigitsOrLimit: f.maxDigitsOrLimit,
        Exigible: f.exigible ? 'YES' : 'NO',
        VisibleTo: f.visibleTo,
      })),
    },
    {
      name: 'tblSavedSnapshots',
      columns: [
        { name: 'ID', type: 'text' },
        { name: 'Name', type: 'text' },
        { name: 'SavedAt', type: 'text' },
        { name: 'DateTag', type: 'text' },
        { name: 'Summary', type: 'text' },
        { name: 'DataJson', type: 'memo' },
      ],
      rows: (wb.savedSnapshots || []).map((s) => ({
        ID: s.id,
        Name: s.name,
        SavedAt: s.savedAt,
        DateTag: s.dateTag,
        Summary: s.summary,
        DataJson: JSON.stringify(s.data || {}),
      })),
    },
    {
      name: 'DetailSQL',
      columns: [
        { name: 'Username', type: 'text' },
        { name: 'DBName', type: 'text' },
        { name: 'ServerName', type: 'text' },
        { name: 'Driver', type: 'text' },
        { name: 'LastExtractAt', type: 'text' },
      ],
      rows: [
        {
          Username: wb.detailSQL?.username || '',
          DBName: wb.detailSQL?.dbName || '',
          ServerName: wb.detailSQL?.serverName || '',
          Driver: wb.detailSQL?.driver || '',
          LastExtractAt: wb.detailSQL?.lastExtractAt || '',
        },
      ],
    },
    {
      name: 'tblSLA',
      columns: [
        { name: 'QueryWarningDays', type: 'long' },
        { name: 'QueryCriticalDays', type: 'long' },
        { name: 'DraftWarningDays', type: 'long' },
        { name: 'DraftCriticalDays', type: 'long' },
        { name: 'NewItemPosition', type: 'text' },
        { name: 'PostAddTargetScreen', type: 'text' },
        { name: 'QuerySeqCounter', type: 'long' },
        { name: 'RequestSeqCounter', type: 'long' },
      ],
      rows: [
        {
          QueryWarningDays: wb.slaSettings?.queryWarningDays || 5,
          QueryCriticalDays: wb.slaSettings?.queryCriticalDays || 10,
          DraftWarningDays: wb.slaSettings?.draftWarningDays || 3,
          DraftCriticalDays: wb.slaSettings?.draftCriticalDays || 7,
          NewItemPosition: wb.behaviorSettings?.newItemPosition || 'start',
          PostAddTargetScreen: wb.behaviorSettings?.postAddTargetScreen || 'stay',
          QuerySeqCounter: wb.querySeqCounter || 0,
          RequestSeqCounter: wb.requestSeqCounter || 0,
        },
      ],
    },
  ];

  return buildJet4Mdb(tables);
}

/**
 * Maps parsed Access MDB tables (case-insensitive) onto an existing WorkbookData object.
 */
export function applyParsedMdbTablesToWorkbook(
  wb: WorkbookData,
  tablesMap: Record<string, Record<string, unknown>[]>
): { importedTables: string[]; importedRows: number; workbook: WorkbookData } {
  const next: WorkbookData = JSON.parse(JSON.stringify(wb));
  const importedTables: string[] = [];
  let importedRows = 0;

  const pickVal = (row: Record<string, unknown>, ...keys: string[]): string => {
    const entries = Object.entries(row);
    for (const k of keys) {
      const hit = entries.find(([ek]) => ek.toLowerCase() === k.toLowerCase());
      if (hit && hit[1] !== null && hit[1] !== undefined) return String(hit[1]).trim();
    }
    return '';
  };

  const tryJson = <T,>(raw: string, fallback: T): T => {
    if (!raw) return fallback;
    try {
      return JSON.parse(raw) as T;
    } catch {
      return fallback;
    }
  };

  for (const [tableName, rows] of Object.entries(tablesMap)) {
    if (!Array.isArray(rows) || rows.length === 0) continue;
    const lower = tableName.toLowerCase();

    if (lower.includes('draft')) {
      next.drafts = rows.map((r, i) => ({
        id: pickVal(r, 'id') || `drf-mdb-${Date.now()}-${i}`,
        company: pickVal(r, 'company', 'co') || 'BBL',
        supplier: pickVal(r, 'supplier', 'suppliername') || 'Unknown Supplier',
        invoiceCreditNo: pickVal(r, 'ninvoicecredit', 'n invoice/credit', 'invoicecreditno', 'invoice') || `INV-${i + 1}`,
        refAZ: pickVal(r, 'refaz', 'ref') || `AZ-MDB-${i + 1}`,
        directLink: pickVal(r, 'directlink', 'lien direct', 'pdf'),
        pdfFileName: pickVal(r, 'pdffilename') || undefined,
        pdfId: pickVal(r, 'pdfid') || undefined,
        amount: pickVal(r, 'amount') ? Number(pickVal(r, 'amount')) : undefined,
        jobNumber: pickVal(r, 'jobnumber') || undefined,
        comment: pickVal(r, 'comment') || undefined,
        statut: pickVal(r, 'statut', 'status') || 'New',
        createdAt: pickVal(r, 'createdat') || new Date().toISOString(),
        createdBy: pickVal(r, 'createdby') || 'MDB Import',
        statusHistory: tryJson<StatusHistoryEntry[]>(pickVal(r, 'statushistoryjson'), []),
      }));
      importedTables.push(tableName);
      importedRows += rows.length;
    } else if (lower.includes('queryfollowup') || lower === 'queries') {
      next.queries = rows.map((r, i) => ({
        id: pickVal(r, 'id') || `ql-mdb-${Date.now()}-${i}`,
        idQuery: pickVal(r, 'idquery', 'id query') || `QR-MDB-${String(i + 1).padStart(5, '0')}`,
        dateHourQuery: pickVal(r, 'datehourquery', 'date') || new Date().toISOString().replace('T', ' ').slice(0, 19),
        company: pickVal(r, 'company') || 'BBL',
        supplier: pickVal(r, 'supplier') || 'Unknown Supplier',
        team: pickVal(r, 'team') || 'AP-IE',
        responsable: pickVal(r, 'responsable', 'responsible') || 'AP Team',
        numberInvoicesQuery: Number(pickVal(r, 'numberinvoicesquery')) || 1,
        browseLinkPdf: pickVal(r, 'browselinkpdf', 'pdf') || '',
        pdfFileName: pickVal(r, 'pdffilename') || undefined,
        pdfId: pickVal(r, 'pdfid') || undefined,
        nInvoice: pickVal(r, 'ninvoice', 'n invoice') || `INV-${i + 1}`,
        dateInvoice: pickVal(r, 'dateinvoice', 'date invoice') || new Date().toISOString().slice(0, 10),
        amount: Number(pickVal(r, 'amount')) || 0,
        typeQuery: pickVal(r, 'typequery', 'type query') || 'Rate Discrepancy',
        jobNumber: pickVal(r, 'jobnumber', 'job number') || '',
        typeCharge: pickVal(r, 'typecharge', 'type charge') || 'Freight',
        differenceAmount: Number(pickVal(r, 'differenceamount', 'difference')) || 0,
        comment: pickVal(r, 'comment') || 'Imported from Microsoft Access (.mdb) database table.',
        statut: pickVal(r, 'statut', 'status') || 'New',
        createdBy: pickVal(r, 'createdby') || 'MDB Import',
        statusHistory: tryJson<StatusHistoryEntry[]>(pickVal(r, 'statushistoryjson'), []),
      }));
      importedTables.push(tableName);
      importedRows += rows.length;
    } else if (lower.includes('request')) {
      next.requests = rows.map((r, i) => ({
        id: pickVal(r, 'id') || `rq-mdb-${Date.now()}-${i}`,
        idRequest: pickVal(r, 'idrequest', 'id request') || `REQ-MDB-${String(i + 1).padStart(5, '0')}`,
        dateHourRequest: pickVal(r, 'datehourrequest', 'date') || new Date().toISOString().replace('T', ' ').slice(0, 19),
        company: pickVal(r, 'company') || 'BBL',
        supplier: pickVal(r, 'supplier') || 'Unknown Supplier',
        team: pickVal(r, 'team') || 'AP-IE',
        responsable: pickVal(r, 'responsable', 'responsible') || 'AP Team',
        numberDocuments: Number(pickVal(r, 'numberdocuments', 'numberinvoicesrequest')) || 1,
        browseLinkPdf: pickVal(r, 'browselinkpdf', 'pdf') || '',
        pdfFileName: pickVal(r, 'pdffilename') || undefined,
        pdfId: pickVal(r, 'pdfid') || undefined,
        nInvoice: pickVal(r, 'ninvoice') || `REQ-${i + 1}`,
        dateInvoice: pickVal(r, 'dateinvoice') || new Date().toISOString().slice(0, 10),
        amount: Number(pickVal(r, 'amount')) || 0,
        typeRequest: pickVal(r, 'typerequest') || 'Rate Discrepancy',
        jobNumber: pickVal(r, 'jobnumber') || '',
        typeCharge: pickVal(r, 'typecharge') || 'Freight',
        differenceAmount: Number(pickVal(r, 'differenceamount')) || 0,
        comment: pickVal(r, 'comment') || 'Imported from Microsoft Access (.mdb) database table.',
        statut: pickVal(r, 'statut', 'status') || 'New',
        createdBy: pickVal(r, 'createdby') || 'MDB Import',
        statusHistory: tryJson<StatusHistoryEntry[]>(pickVal(r, 'statushistoryjson'), []),
      }));
      importedTables.push(tableName);
      importedRows += rows.length;
    } else if (lower.includes('supplier')) {
      next.suppliers = rows.map((r, i) => ({
        id: pickVal(r, 'id') || `sup-mdb-${Date.now()}-${i}`,
        company: pickVal(r, 'company') || 'BBL',
        supplierName: pickVal(r, 'suppliername', 'supplier') || `Supplier ${i + 1}`,
        email: pickVal(r, 'email') || '',
        codeAzyra: pickVal(r, 'codeazyra') || '',
      }));
      importedTables.push(tableName);
      importedRows += rows.length;
    } else if (lower.includes('compani')) {
      next.companies = rows.map((r, i) => ({
        id: pickVal(r, 'id') || `cmp-mdb-${i}`,
        company: pickVal(r, 'company') || 'BBL',
        codeAzyra: pickVal(r, 'codeazyra') || '',
      }));
      importedTables.push(tableName);
      importedRows += rows.length;
    } else if (lower.includes('respons')) {
      next.responsible = rows.map((r, i) => ({
        id: pickVal(r, 'id') || `rsp-mdb-${i}`,
        team: pickVal(r, 'team') || 'AP-IE',
        responsible: pickVal(r, 'responsible') || 'User',
        email: pickVal(r, 'email') || '',
      }));
      importedTables.push(tableName);
      importedRows += rows.length;
    } else if (lower.includes('team')) {
      next.teams = rows.map((r, i) => ({
        id: pickVal(r, 'id') || `tm-mdb-${i}`,
        company: pickVal(r, 'company') || 'BBL',
        codeAzyra: pickVal(r, 'codeazyra') || '',
      }));
      importedTables.push(tableName);
      importedRows += rows.length;
    } else if (lower.includes('charge')) {
      next.chargeTypes = rows.map((r, i) => ({
        id: pickVal(r, 'id') || `ct-mdb-${i}`,
        typeCharge: pickVal(r, 'typecharge') || '',
        typeDisperancy: pickVal(r, 'typedisperancy') || '',
      }));
      importedTables.push(tableName);
      importedRows += rows.length;
    } else if (lower.includes('querytype')) {
      next.queryTypes = rows.map((r, i) => ({
        id: pickVal(r, 'id') || `qt-mdb-${i}`,
        concern: pickVal(r, 'concern') || '',
        typeQuery: pickVal(r, 'typequery') || '',
      }));
      importedTables.push(tableName);
      importedRows += rows.length;
    } else if (lower.includes('statut')) {
      next.statuses = rows.map((r, i) => ({
        id: pickVal(r, 'id') || `st-mdb-${i}`,
        typeStatut: pickVal(r, 'typestatut') || '',
      }));
      importedTables.push(tableName);
      importedRows += rows.length;
    } else if (lower === 'unposted') {
      next.unposted = rows.map((r, i) => ({
        id: pickVal(r, 'id') || `unp-mdb-${i}`,
        Ledger: pickVal(r, 'ledger'),
        TransactionDescription: pickVal(r, 'transactiondescription'),
        TheirReference: pickVal(r, 'theirreference'),
        Queried: pickVal(r, 'queried'),
        Name: pickVal(r, 'name'),
        AccountNumberSource: pickVal(r, 'accountnumbersource'),
        CreatedDate: pickVal(r, 'createddate'),
        Date: pickVal(r, 'date'),
        CompanyCode: pickVal(r, 'companycode'),
        OurReference: pickVal(r, 'ourreference'),
      }));
      importedTables.push(tableName);
      importedRows += rows.length;
    } else if (lower.includes('ifqueryie') || lower.includes('ifqueryuk') || lower.includes('ifqueryefs')) {
      const targetKey = lower.includes('ie') ? 'identificationIE' : lower.includes('uk') ? 'identificationUK' : 'identificationEFS';
      next[targetKey] = rows.map((r, i) => ({
        id: pickVal(r, 'id') || `${targetKey}-mdb-${i}`,
        OurReference: pickVal(r, 'ourreference'),
        TheirReference: pickVal(r, 'theirreference'),
        Date: pickVal(r, 'date'),
        CreatedDate: pickVal(r, 'createddate'),
        CompanyCode: pickVal(r, 'companycode'),
        Name: pickVal(r, 'name'),
        QueryN: pickVal(r, 'queryn'),
        Responsable: pickVal(r, 'responsable'),
        JobNumber: pickVal(r, 'jobnumber'),
        TypeQuery: pickVal(r, 'typequery'),
        Statut: pickVal(r, 'statut'),
        push1: pickVal(r, 'push1'),
        push2: pickVal(r, 'push2'),
        push3: pickVal(r, 'push3'),
      }));
      importedTables.push(tableName);
      importedRows += rows.length;
    } else if (lower === 'tbledi') {
      next.ediTransactions = rows.map((r, i) => ({
        id: pickVal(r, 'id') || `edi-mdb-${i}`,
        messageType: (pickVal(r, 'messagetype') || '810') as EdiTransactionRecord['messageType'],
        sender: pickVal(r, 'sender'),
        receiver: pickVal(r, 'receiver'),
        reference: pickVal(r, 'reference'),
        status: (pickVal(r, 'status') || 'Processed') as EdiTransactionRecord['status'],
        ackStatus: pickVal(r, 'ackstatus'),
        errorCode: pickVal(r, 'errorcode') || undefined,
        retryCount: Number(pickVal(r, 'retrycount')) || 0,
        durationMs: Number(pickVal(r, 'durationms')) || 0,
        transmittedAt: pickVal(r, 'transmittedat'),
        amount: pickVal(r, 'amount') ? Number(pickVal(r, 'amount')) : undefined,
      }));
      importedTables.push(tableName);
      importedRows += rows.length;
    } else if (lower === 'tbldecisions') {
      next.decisions = rows.map((r, i) => ({
        id: pickVal(r, 'id') || `dec-mdb-${i}`,
        ref: pickVal(r, 'ref'),
        title: pickVal(r, 'title'),
        problem: pickVal(r, 'problem'),
        evidence: pickVal(r, 'evidence'),
        financialImpact: pickVal(r, 'financialimpact'),
        operationalImpact: pickVal(r, 'operationalimpact'),
        riskLevel: (pickVal(r, 'risklevel') || 'MEDIUM') as DecisionRecord['riskLevel'],
        options: tryJson<string[]>(pickVal(r, 'optionsjson'), []),
        recommendedAction: pickVal(r, 'recommendedaction'),
        owner: pickVal(r, 'owner'),
        status: (pickVal(r, 'status') || 'Pending') as DecisionRecord['status'],
        deadline: pickVal(r, 'deadline'),
        updatedAt: pickVal(r, 'updatedat'),
        updatedBy: pickVal(r, 'updatedby'),
        decisionNote: pickVal(r, 'decisionnote') || undefined,
      }));
      importedTables.push(tableName);
      importedRows += rows.length;
    } else if (lower.includes('scenariomatrix')) {
      next.scenarioMatrix = rows.map((r, i) => ({
        id: pickVal(r, 'id') || `sm-mdb-${i}`,
        typeQuery: pickVal(r, 'typequery'),
        appliesTo: (pickVal(r, 'appliesto') || 'Both') as ScenarioMatrixRule['appliesTo'],
        cells: tryJson(pickVal(r, 'cellsjson'), {
          browseLinkPdf: 'required',
          company: 'required',
          supplier: 'required',
          responsable: 'required',
          followUpTarget: 'optional',
          nInvoice: 'required',
          dateInvoice: 'required',
          amount: 'required',
          jobNumber: 'required',
          typeCharge: 'required',
          lineAmount: 'optional',
          differenceAmount: 'required',
          comment: 'required',
          refAZ: 'optional',
        }),
      }));
      importedTables.push(tableName);
      importedRows += rows.length;
    } else if (lower.includes('fieldschema')) {
      next.fieldSchemas = rows.map((r, i) => ({
        id: pickVal(r, 'id') || `fs-mdb-${i}`,
        sheet: pickVal(r, 'sheet'),
        fieldName: pickVal(r, 'fieldname'),
        dataType: (pickVal(r, 'datatype') || 'Text') as FieldSchemaRule['dataType'],
        maxDigitsOrLimit: pickVal(r, 'maxdigitsorlimit'),
        exigible: pickVal(r, 'exigible').toUpperCase() === 'YES',
        visibleTo: pickVal(r, 'visibleto'),
      }));
      importedTables.push(tableName);
      importedRows += rows.length;
    } else if (lower.includes('savedsnapshot')) {
      next.savedSnapshots = rows.map((r, i) => ({
        id: pickVal(r, 'id') || `snap-mdb-${i}`,
        name: pickVal(r, 'name') || `Snapshot ${i + 1}`,
        savedAt: pickVal(r, 'savedat') || new Date().toISOString(),
        dateTag: pickVal(r, 'datetag') || new Date().toISOString().slice(0, 10),
        summary: pickVal(r, 'summary') || '',
        data: tryJson(pickVal(r, 'datajson'), {
          drafts: [],
          queries: [],
          requests: [],
          unposted: [],
          identificationIE: [],
          identificationUK: [],
          identificationEFS: [],
          querySeqCounter: 0,
          requestSeqCounter: 0,
        }),
      }));
      importedTables.push(tableName);
      importedRows += rows.length;
    } else if (lower === 'tblsla' && rows[0]) {
      const r = rows[0];
      next.slaSettings = {
        queryWarningDays: Number(pickVal(r, 'querywarningdays')) || 5,
        queryCriticalDays: Number(pickVal(r, 'querycriticaldays')) || 10,
        draftWarningDays: Number(pickVal(r, 'draftwarningdays')) || 3,
        draftCriticalDays: Number(pickVal(r, 'draftcriticaldays')) || 7,
      };
      next.behaviorSettings = {
        newItemPosition: pickVal(r, 'newitemposition') === 'end' ? 'end' : 'start',
        postAddTargetScreen: (pickVal(r, 'postaddtargetscreen') || 'stay') as NonNullable<WorkbookData['behaviorSettings']>['postAddTargetScreen'],
      };
      next.querySeqCounter = Number(pickVal(r, 'queryseqcounter')) || next.querySeqCounter || 0;
      next.requestSeqCounter = Number(pickVal(r, 'requestseqcounter')) || next.requestSeqCounter || 0;
      importedTables.push(tableName);
      importedRows += 1;
    }
  }

  return { importedTables, importedRows, workbook: next };
}
