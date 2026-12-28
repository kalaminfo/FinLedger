/**
 * Pure JavaScript Microsoft Access Jet 4.0 (.mdb) Codec snippet
 * Embedded inside FinLedger 1-File Standalone HTML for zero-dependency browser .mdb export & import.
 */
export function buildStandaloneMdbCodecJs(): string {
  return `
    const MDB_PAGE_SIZE = 4096;
    const MDB_HDR_RC4 = [0xc7, 0xda, 0x39, 0x6b];

    function mdbRc4(key, data) {
      const s = new Uint8Array(256);
      for (let i = 0; i < 256; i++) s[i] = i;
      let j = 0;
      for (let i = 0; i < 256; i++) {
        j = (j + s[i] + key[i % key.length]) & 0xff;
        const t = s[i]; s[i] = s[j]; s[j] = t;
      }
      const out = new Uint8Array(data.length);
      let i = 0; j = 0;
      for (let k = 0; k < data.length; k++) {
        i = (i + 1) & 0xff;
        j = (j + s[i]) & 0xff;
        const t = s[i]; s[i] = s[j]; s[j] = t;
        out[k] = data[k] ^ s[(s[i] + s[j]) & 0xff];
      }
      return out;
    }

    function mdbEncodeJetText(str) {
      const s = String(str == null ? '' : str);
      if (!s) return new Uint8Array(0);
      let allLatin1 = true;
      for (let i = 0; i < s.length; i++) {
        const c = s.charCodeAt(i);
        if (c === 0 || c > 0xff) { allLatin1 = false; break; }
      }
      if (allLatin1) {
        const out = new Uint8Array(2 + s.length);
        out[0] = 0xff; out[1] = 0xfe;
        for (let i = 0; i < s.length; i++) out[2 + i] = s.charCodeAt(i);
        return out;
      }
      const out = new Uint8Array(s.length * 2);
      const dv = new DataView(out.buffer);
      for (let i = 0; i < s.length; i++) dv.setUint16(i * 2, s.charCodeAt(i), true);
      return out;
    }

    function mdbEncodeUtf16(str) {
      const out = new Uint8Array(str.length * 2);
      const dv = new DataView(out.buffer);
      for (let i = 0; i < str.length; i++) dv.setUint16(i * 2, str.charCodeAt(i), true);
      return out;
    }

    function mdbSetU16(b, o, v) { b[o] = v & 0xff; b[o + 1] = (v >>> 8) & 0xff; }
    function mdbSetU32(b, o, v) { b[o] = v & 0xff; b[o + 1] = (v >>> 8) & 0xff; b[o + 2] = (v >>> 16) & 0xff; b[o + 3] = (v >>> 24) & 0xff; }
    function mdbSetI16(b, o, v) { new DataView(b.buffer, b.byteOffset, b.byteLength).setInt16(o, v | 0, true); }
    function mdbSetI32(b, o, v) { new DataView(b.buffer, b.byteOffset, b.byteLength).setInt32(o, v | 0, true); }
    function mdbSetF64(b, o, v) { new DataView(b.buffer, b.byteOffset, b.byteLength).setFloat64(o, Number(v) || 0, true); }

    function mdbMakeDataPage(defPage) {
      const p = new Uint8Array(MDB_PAGE_SIZE);
      p[0] = 0x01; p[1] = 0x01;
      mdbSetU32(p, 4, defPage);
      mdbSetU16(p, 12, 0);
      return p;
    }

    function mdbAppendRecord(page, rec) {
      const count = page[12] | (page[13] << 8);
      const prevTop = count === 0 ? MDB_PAGE_SIZE : ((page[12 + count * 2] | (page[13 + count * 2] << 8)) & 0x1fff);
      const hdrEnd = 14 + (count + 1) * 2;
      const newStart = prevTop - rec.length;
      if (newStart < hdrEnd + 4) return null;
      page.set(rec, newStart);
      mdbSetU16(page, 12, count + 1);
      mdbSetU16(page, 14 + count * 2, newStart);
      return count;
    }

    const MDB_TYPE_CODE = { integer: 0x03, long: 0x04, double: 0x07, text: 0x0a, memo: 0x0c };
    const MDB_FIXED_SZ = { integer: 2, long: 4, double: 8 };

    function buildJet4MdbJs(tablesInput) {
      const pages = [];
      const allocPage = (buf) => { const idx = pages.length; pages.push(buf || new Uint8Array(MDB_PAGE_SIZE)); return idx; };
      allocPage();
      const p1 = new Uint8Array(MDB_PAGE_SIZE); p1[0] = 0x05; allocPage(p1);
      allocPage();

      const writeTable = (tbl, fixedDefPage) => {
        const defPage = fixedDefPage != null ? fixedDefPage : allocPage();
        const fixedCols = [], varCols = [];
        let fixedOffset = 0;
        tbl.columns.forEach((col, idx) => {
          const fs = MDB_FIXED_SZ[col.type];
          if (fs) { fixedCols.push({ def: col, origIdx: idx, fixedOffset, size: fs, isFixed: true }); fixedOffset += fs; }
          else { varCols.push({ def: col, origIdx: idx, varIdx: varCols.length, isFixed: false }); }
        });
        const orderedCols = fixedCols.concat(varCols);
        let curMemoPageIdx = -1;
        const allocLongValue = (payload) => {
          if (payload.length <= 3600) {
            if (curMemoPageIdx === -1) curMemoPageIdx = allocPage(mdbMakeDataPage(defPage));
            let rowIdx = mdbAppendRecord(pages[curMemoPageIdx], payload);
            if (rowIdx === null) { curMemoPageIdx = allocPage(mdbMakeDataPage(defPage)); rowIdx = mdbAppendRecord(pages[curMemoPageIdx], payload); }
            return (curMemoPageIdx << 8) | rowIdx;
          }
          const chunks = [];
          for (let off = 0; off < payload.length; off += 3500) chunks.push(payload.subarray(off, off + 3500));
          let nextPtr = 0;
          for (let ci = chunks.length - 1; ci >= 0; ci--) {
            const ch = chunks[ci];
            const seg = new Uint8Array(4 + ch.length);
            mdbSetU32(seg, 0, nextPtr);
            seg.set(ch, 4);
            const mp = allocPage(mdbMakeDataPage(defPage));
            const rIdx = mdbAppendRecord(pages[mp], seg);
            nextPtr = (mp << 8) | rIdx;
          }
          return nextPtr;
        };

        const dataPages = [];
        let curDp = -1;
        const totalCols = orderedCols.length;
        const bmSize = Math.ceil(totalCols / 8);

        for (const row of tbl.rows) {
          const fixedBytes = new Uint8Array(fixedOffset);
          const nullMask = new Uint8Array(bmSize);
          const varBufs = [];

          for (const f of fixedCols) {
            const raw = row[f.def.name];
            if (raw === null || raw === undefined || raw === '') continue;
            nullMask[f.origIdx >> 3] |= 1 << (f.origIdx & 7);
            const num = Number(raw) || 0;
            if (f.def.type === 'integer') mdbSetI16(fixedBytes, f.fixedOffset, num);
            else if (f.def.type === 'long') mdbSetI32(fixedBytes, f.fixedOffset, num);
            else if (f.def.type === 'double') mdbSetF64(fixedBytes, f.fixedOffset, num);
          }

          for (const v of varCols) {
            const raw = row[v.def.name];
            if (raw === null || raw === undefined || raw === '') { varBufs.push(new Uint8Array(0)); continue; }
            nullMask[v.origIdx >> 3] |= 1 << (v.origIdx & 7);
            const str = String(raw);
            if (v.def.type === 'text') {
              varBufs.push(mdbEncodeJetText(str.slice(0, 255)));
            } else {
              const enc = mdbEncodeJetText(str);
              if (enc.length <= 280) {
                const m = new Uint8Array(12 + enc.length);
                m[0] = enc.length & 0xff; m[1] = (enc.length >>> 8) & 0xff; m[2] = (enc.length >>> 16) & 0xff; m[3] = 0x80;
                m.set(enc, 12); varBufs.push(m);
              } else {
                const mType = enc.length <= 3600 ? 0x40 : 0x00;
                const ptr = allocLongValue(enc);
                const m = new Uint8Array(12);
                m[0] = enc.length & 0xff; m[1] = (enc.length >>> 8) & 0xff; m[2] = (enc.length >>> 16) & 0xff; m[3] = mType;
                mdbSetU32(m, 4, ptr); varBufs.push(m);
              }
            }
          }

          const varCount = varCols.length;
          const varPayloadLen = varBufs.reduce((s, b) => s + b.length, 0);
          const varFooterLen = varCount > 0 ? 2 + (varCount + 1) * 2 : 0;
          const recLen = 2 + fixedOffset + varPayloadLen + varFooterLen + bmSize;
          const rec = new Uint8Array(recLen);
          mdbSetU16(rec, 0, totalCols);
          rec.set(fixedBytes, 2);
          let cur = 2 + fixedOffset;
          const varOffs = [];
          for (const vb of varBufs) { varOffs.push(cur); rec.set(vb, cur); cur += vb.length; }
          varOffs.push(cur);
          const recEnd = recLen - 1;
          rec.set(nullMask, recEnd - bmSize + 1);
          if (varCount > 0) {
            mdbSetU16(rec, recEnd - bmSize - 1, varCount);
            for (let vi = 0; vi <= varCount; vi++) mdbSetU16(rec, recEnd - bmSize - 3 - vi * 2, varOffs[vi]);
          }
          if (curDp === -1) { curDp = allocPage(mdbMakeDataPage(defPage)); dataPages.push(curDp); }
          if (mdbAppendRecord(pages[curDp], rec) === null) {
            curDp = allocPage(mdbMakeDataPage(defPage)); dataPages.push(curDp);
            if (mdbAppendRecord(pages[curDp], rec) === null) throw new Error('Row too large for Access page in ' + tbl.name);
          }
        }

        const maxDp = dataPages.length ? Math.max.apply(null, dataPages) : 0;
        const uBytesLen = Math.max(4, Math.ceil((maxDp + 1) / 8));
        const uRow = new Uint8Array(5 + uBytesLen);
        uRow[0] = 0x00; mdbSetU32(uRow, 1, 0);
        for (const dp of dataPages) uRow[5 + (dp >> 3)] |= 1 << (dp & 7);
        const uPage = allocPage(mdbMakeDataPage(defPage));
        const uRowIdx = mdbAppendRecord(pages[uPage], uRow);
        const usagePtr = (uPage << 8) | uRowIdx;

        const nameChunks = orderedCols.map((c) => {
          const u = mdbEncodeUtf16(c.def.name);
          const e = new Uint8Array(2 + u.length);
          mdbSetU16(e, 0, u.length); e.set(u, 2); return e;
        });
        const namesTotal = nameChunks.reduce((s, x) => s + x.length, 0);
        const tdef = new Uint8Array(63 + totalCols * 25 + namesTotal);
        mdbSetU32(tdef, 16, tbl.rows.length);
        mdbSetU16(tdef, 43, varCols.length);
        mdbSetU16(tdef, 45, totalCols);
        mdbSetU32(tdef, 55, usagePtr);

        let cp = 63;
        for (const oc of orderedCols) {
          const cb = new Uint8Array(25);
          cb[0] = MDB_TYPE_CODE[oc.def.type];
          mdbSetU16(cb, 5, oc.origIdx);
          mdbSetU16(cb, 7, oc.isFixed ? 0 : oc.varIdx);
          cb[15] = oc.isFixed ? 0x03 : 0x02;
          mdbSetU16(cb, 21, oc.isFixed ? oc.fixedOffset : 0);
          mdbSetU16(cb, 23, oc.isFixed ? oc.size : (oc.def.type === 'text' ? 510 : 0));
          tdef.set(cb, cp); cp += 25;
        }
        for (const nc of nameChunks) { tdef.set(nc, cp); cp += nc.length; }

        const firstChunk = tdef.subarray(0, Math.min(MDB_PAGE_SIZE, tdef.length));
        pages[defPage].set(firstChunk, 0);
        pages[defPage][0] = 0x02; pages[defPage][1] = 0x01;
        let off = firstChunk.length, prev = defPage;
        while (off < tdef.length) {
          const ci = allocPage();
          mdbSetU32(pages[prev], 4, ci);
          const sl = tdef.subarray(off, Math.min(tdef.length, off + (MDB_PAGE_SIZE - 8)));
          pages[ci][0] = 0x02; pages[ci][1] = 0x01; pages[ci].set(sl, 8);
          off += sl.length; prev = ci;
        }
        mdbSetU32(pages[prev], 4, 0);
        return { name: tbl.name, defPage };
      };

      const built = [];
      for (const tbl of tablesInput) built.push(writeTable(tbl));

      const sysRows = [{ Id: 2, Name: 'MSysObjects', Type: 1, Flags: -2147483648 }].concat(
        built.map((b) => ({ Id: b.defPage, Name: b.name, Type: 1, Flags: 0 }))
      );
      writeTable({
        name: 'MSysObjects',
        columns: [
          { name: 'Id', type: 'long' },
          { name: 'Type', type: 'integer' },
          { name: 'Flags', type: 'long' },
          { name: 'Name', type: 'text' }
        ],
        rows: sysRows
      }, 2);

      const p0 = pages[0];
      p0[0] = 0x00; p0[1] = 0x01;
      const sig = 'Standard Jet DB\\0';
      for (let i = 0; i < sig.length; i++) p0[4 + i] = sig.charCodeAt(i);
      mdbSetU32(p0, 0x14, 0x01);

      const hb = new Uint8Array(128);
      hb[0x6e - 0x18] = 0x09; hb[0x6e - 0x18 + 1] = 0x04;
      mdbSetF64(hb, 0x72 - 0x18, Date.now() / 86400000 + 25569);
      p0.set(mdbRc4(MDB_HDR_RC4, hb), 0x18);

      const out = new Uint8Array(pages.length * MDB_PAGE_SIZE);
      for (let pi = 0; pi < pages.length; pi++) out.set(pages[pi], pi * MDB_PAGE_SIZE);
      return out;
    }

    function parseJetMdbBrowserJs(bytes) {
      if (!bytes || bytes.length < MDB_PAGE_SIZE || bytes[0] !== 0x00) throw new Error('Invalid Microsoft Access .mdb file.');
      const ver = bytes[0x14];
      const isJet3 = ver === 0x00;
      const p0 = new Uint8Array(bytes.slice(0, MDB_PAGE_SIZE));
      p0.set(mdbRc4(MDB_HDR_RC4, p0.subarray(0x18, 0x18 + (isJet3 ? 126 : 128))), 0x18);
      const key = [p0[0x3e], p0[0x3f], p0[0x40], p0[0x41]];
      const hasEnc = key.some((b) => b !== 0);

      const getPage = (idx) => {
        if (idx === 0) return p0;
        const off = idx * MDB_PAGE_SIZE;
        if (off + MDB_PAGE_SIZE > bytes.length) throw new Error('Missing Access page ' + idx);
        const raw = new Uint8Array(bytes.slice(off, off + MDB_PAGE_SIZE));
        if (!hasEnc) return raw;
        return mdbRc4([key[0] ^ (idx & 0xff), key[1] ^ ((idx >>> 8) & 0xff), key[2] ^ ((idx >>> 16) & 0xff), key[3] ^ ((idx >>> 24) & 0xff)], raw);
      };

      const uncompress = (buf) => {
        if (!buf.length) return '';
        if (isJet3) { let s = ''; for (let i = 0; i < buf.length; i++) s += String.fromCharCode(buf[i]); return s; }
        if (buf.length > 2 && buf[0] === 0xff && buf[1] === 0xfe) {
          let comp = true, i = 2, out = '';
          while (i < buf.length) {
            if (buf[i] === 0) { comp = !comp; i++; }
            else if (comp) out += String.fromCharCode(buf[i++]);
            else if (i + 1 < buf.length) { out += String.fromCharCode(buf[i] | (buf[i + 1] << 8)); i += 2; }
            else break;
          }
          return out;
        }
        let out = '';
        for (let i = 0; i + 1 < buf.length; i += 2) out += String.fromCharCode(buf[i] | (buf[i + 1] << 8));
        return out;
      };

      const findRow = (pg, row) => {
        const rco = isJet3 ? 8 : 12;
        const dv = new DataView(pg.buffer, pg.byteOffset, pg.byteLength);
        const st = dv.getUint16(rco + 2 + row * 2, true) & 0x1fff;
        const nx = row === 0 ? MDB_PAGE_SIZE : (dv.getUint16(rco + row * 2, true) & 0x1fff);
        return pg.subarray(st, nx);
      };
      const findPageRow = (ptr) => findRow(getPage(ptr >>> 8), ptr & 0xff);

      const readTable = (defIdx) => {
        const chunks = [];
        let cur = defIdx; const seen = new Set();
        while (cur > 0 && !seen.has(cur)) {
          seen.add(cur);
          const pg = getPage(cur);
          if (pg[0] !== 0x02) throw new Error('Expected TableDefinition page');
          chunks.push(chunks.length === 0 ? pg : pg.subarray(8));
          cur = new DataView(pg.buffer, pg.byteOffset, pg.byteLength).getUint32(4, true);
        }
        const tdef = new Uint8Array(chunks.reduce((s, c) => s + c.length, 0));
        let cp = 0;
        for (const c of chunks) { tdef.set(c, cp); cp += c.length; }
        const tdv = new DataView(tdef.buffer, tdef.byteOffset, tdef.byteLength);
        const varColCount = tdv.getUint16(isJet3 ? 23 : 43, true);
        const colCount = tdv.getUint16(isJet3 ? 25 : 45, true);
        const realIdxCount = tdv.getInt32(isJet3 ? 31 : 51, true);
        const usagePtr = tdv.getUint32(isJet3 ? 35 : 55, true);
        const colSz = isJet3 ? 18 : 25;
        let pos = (isJet3 ? 43 : 63) + realIdxCount * (isJet3 ? 8 : 12);
        let nPos = pos + colCount * colSz;
        const cols = [];
        for (let i = 0; i < colCount; i++) {
          const type = tdef[pos];
          const nl = isJet3 ? tdef[nPos] : tdv.getUint16(nPos, true);
          nPos += isJet3 ? 1 : 2;
          const name = uncompress(tdef.subarray(nPos, nPos + nl));
          nPos += nl;
          const flags = tdef[pos + (isJet3 ? 13 : 15)];
          cols.push({
            name, type,
            index: tdef[pos + (isJet3 ? 3 : 5)],
            varIdx: tdef[pos + (isJet3 ? 4 : 7)],
            size: type === 1 ? 0 : tdv.getUint16(pos + (isJet3 ? 16 : 23), true),
            fixedIdx: tdv.getUint16(pos + (isJet3 ? 14 : 21), true),
            fixed: !!(flags & 0x01)
          });
          pos += colSz;
        }
        const uBuf = findPageRow(usagePtr);
        const dPages = [];
        const rdBm = (bm, sp) => { for (let bi = 0; bi < bm.length * 8; bi++) if (bm[bi >> 3] & (1 << (bi & 7))) dPages.push(sp + bi); };
        if (uBuf[0] === 0x00) rdBm(uBuf.subarray(5), new DataView(uBuf.buffer, uBuf.byteOffset, uBuf.byteLength).getUint32(1, true));
        else if (uBuf[0] === 0x01) {
          const udv = new DataView(uBuf.buffer, uBuf.byteOffset, uBuf.byteLength);
          const bl = (MDB_PAGE_SIZE - 4) * 8;
          const maps = Math.floor((uBuf.length - 1) / 4);
          for (let mi = 0; mi < maps; mi++) { const mp = udv.getUint32(1 + mi * 4, true); if (mp > 0) rdBm(getPage(mp).subarray(4), mi * bl); }
        }
        const rows = [];
        const sortedCols = cols.slice().sort((a, b) => a.index - b.index);
        for (const dpIdx of dPages) {
          const dp = getPage(dpIdx);
          if (dp[0] !== 0x01) continue;
          const rco = isJet3 ? 8 : 12;
          const ddv = new DataView(dp.buffer, dp.byteOffset, dp.byteLength);
          const rc = ddv.getUint16(rco, true);
          for (let r = 0; r < rc; r++) {
            let rs = ddv.getUint16(rco + 2 + r * 2, true);
            if (rs & 0x4000) continue;
            rs &= 0x1fff;
            const rn = r === 0 ? MDB_PAGE_SIZE : (ddv.getUint16(rco + r * 2, true) & 0x1fff);
            const re = rn - 1;
            const rCols = isJet3 ? dp[rs] : ddv.getUint16(rs, true);
            const bmSz = Math.ceil(rCols / 8);
            let rVar = 0; const vOff = [];
            if (varColCount > 0) {
              if (isJet3) {
                rVar = dp[re - bmSz];
                const rl = re - rs + 1;
                let jumps = Math.floor((rl - 1) / 256);
                const cPtr = re - bmSz - jumps - 1;
                if ((cPtr - rs - rVar) / 256 < jumps) jumps--;
                let used = 0;
                for (let vi = 0; vi <= rVar; vi++) { while (used < jumps && vi === dp[re - bmSz - used - 1]) used++; vOff.push(dp[cPtr - vi] + used * 256); }
              } else {
                rVar = ddv.getUint16(re - bmSz - 1, true);
                for (let vi = 0; vi <= rVar; vi++) vOff.push(ddv.getUint16(re - bmSz - 3 - vi * 2, true));
              }
            }
            const rFixed = rCols - rVar;
            const nm = dp.subarray(re - bmSz + 1, re + 1);
            const obj = {}; let ff = 0;
            for (const col of sortedCols) {
              const isSet = (nm[col.index >> 3] & (1 << (col.index & 7))) !== 0;
              let val = isSet ? undefined : null;
              let st = 0, sz = 0;
              if (col.fixed && ff < rFixed) { st = rs + col.fixedIdx + (isJet3 ? 1 : 2); sz = col.size; ff++; }
              else if (!col.fixed && col.varIdx < rVar) { st = rs + vOff[col.varIdx]; sz = vOff[col.varIdx + 1] - vOff[col.varIdx]; }
              else val = null;
              if (col.type === 1) val = val === undefined;
              else if (val !== null) {
                const sl = dp.subarray(st, st + sz);
                const sdv = new DataView(sl.buffer, sl.byteOffset, sl.byteLength);
                if (col.type === 2) val = sl[0];
                else if (col.type === 3) val = sdv.getInt16(0, true);
                else if (col.type === 4) val = sdv.getInt32(0, true);
                else if (col.type === 6) val = sdv.getFloat32(0, true);
                else if (col.type === 7) val = sdv.getFloat64(0, true);
                else if (col.type === 0x0a) val = uncompress(sl);
                else if (col.type === 0x0c) {
                  const ml = sl[0] | (sl[1] << 8) | (sl[2] << 16), mt = sl[3];
                  if (mt === 0x80) val = uncompress(sl.subarray(12, 12 + ml));
                  else if (mt === 0x40) val = uncompress(findPageRow(sdv.getUint32(4, true)).subarray(0, ml));
                  else if (mt === 0x00) {
                    let ptr = sdv.getUint32(4, true), got = 0; const chs = [], vs = new Set();
                    while (got < ml && ptr > 0 && !vs.has(ptr)) {
                      vs.add(ptr); const rb = findPageRow(ptr); chs.push(rb.subarray(4)); got += rb.length - 4;
                      ptr = new DataView(rb.buffer, rb.byteOffset, rb.byteLength).getUint32(0, true);
                    }
                    const full = new Uint8Array(Math.min(ml, got)); let fp = 0;
                    for (const ch of chs) { const tk = Math.min(ch.length, full.length - fp); full.set(ch.subarray(0, tk), fp); fp += tk; }
                    val = uncompress(full);
                  } else val = '';
                } else val = uncompress(sl);
              }
              obj[col.name] = val;
            }
            rows.push(obj);
          }
        }
        return rows;
      };

      const sysRows = readTable(2), out = {};
      for (const so of sysRows) {
        const tp = Number(so.Type || 0) & 0x7f, fl = Number(so.Flags || 0), nm = String(so.Name || ''), id = Number(so.Id || 0) & 0x00ffffff;
        if (tp === 1 && fl === 0 && nm && !nm.startsWith('MSys') && id > 0) out[nm] = readTable(id);
      }
      return out;
    }

    function buildWorkbookMdbBytesJs(wb) {
      const tables = [
        {
          name: 'tblDraft',
          columns: [
            { name: 'ID', type: 'text' }, { name: 'Company', type: 'text' }, { name: 'Supplier', type: 'text' },
            { name: 'NInvoiceCredit', type: 'text' }, { name: 'RefAZ', type: 'text' }, { name: 'JobNumber', type: 'text' },
            { name: 'Amount', type: 'double' }, { name: 'Statut', type: 'text' }, { name: 'DirectLink', type: 'memo' },
            { name: 'PdfFileName', type: 'text' }, { name: 'PdfId', type: 'text' }, { name: 'Comment', type: 'memo' },
            { name: 'CreatedAt', type: 'text' }, { name: 'CreatedBy', type: 'text' }, { name: 'StatusHistoryJson', type: 'memo' }
          ],
          rows: (wb.drafts || []).map(d => ({
            ID: d.id, Company: d.company, Supplier: d.supplier, NInvoiceCredit: d.invoiceCreditNo, RefAZ: d.refAZ,
            JobNumber: d.jobNumber || '', Amount: d.amount != null ? Number(d.amount) || 0 : 0, Statut: d.statut || 'New',
            DirectLink: d.directLink || '', PdfFileName: d.pdfFileName || '', PdfId: d.pdfId || '',
            Comment: d.comment || '', CreatedAt: d.createdAt || '', CreatedBy: d.createdBy || '',
            StatusHistoryJson: JSON.stringify(d.statusHistory || [])
          }))
        },
        {
          name: 'tblQueryFollowUp',
          columns: [
            { name: 'ID', type: 'text' }, { name: 'IDQuery', type: 'text' }, { name: 'DateHourQuery', type: 'text' },
            { name: 'Company', type: 'text' }, { name: 'Supplier', type: 'text' }, { name: 'Team', type: 'text' },
            { name: 'Responsable', type: 'text' }, { name: 'NumberInvoicesQuery', type: 'long' },
            { name: 'BrowseLinkPDF', type: 'memo' }, { name: 'PdfFileName', type: 'text' }, { name: 'PdfId', type: 'text' },
            { name: 'NInvoice', type: 'text' }, { name: 'DateInvoice', type: 'text' }, { name: 'Amount', type: 'double' },
            { name: 'TypeQuery', type: 'text' }, { name: 'JobNumber', type: 'text' }, { name: 'TypeCharge', type: 'text' },
            { name: 'DifferenceAmount', type: 'double' }, { name: 'Comment', type: 'memo' },
            { name: 'Statut', type: 'text' }, { name: 'CreatedBy', type: 'text' }, { name: 'StatusHistoryJson', type: 'memo' }
          ],
          rows: (wb.queries || []).map(q => ({
            ID: q.id, IDQuery: q.idQuery, DateHourQuery: q.dateHourQuery, Company: q.company, Supplier: q.supplier,
            Team: q.team, Responsable: q.responsable, NumberInvoicesQuery: Number(q.numberInvoicesQuery) || 1,
            BrowseLinkPDF: q.browseLinkPdf || '', PdfFileName: q.pdfFileName || '', PdfId: q.pdfId || '',
            NInvoice: q.nInvoice, DateInvoice: q.dateInvoice, Amount: Number(q.amount) || 0, TypeQuery: q.typeQuery,
            JobNumber: q.jobNumber, TypeCharge: q.typeCharge, DifferenceAmount: Number(q.differenceAmount) || 0,
            Comment: q.comment || '', Statut: q.statut || 'New', CreatedBy: q.createdBy || '',
            StatusHistoryJson: JSON.stringify(q.statusHistory || [])
          }))
        },
        {
          name: 'tblRequests',
          columns: [
            { name: 'ID', type: 'text' }, { name: 'IDRequest', type: 'text' }, { name: 'DateHourRequest', type: 'text' },
            { name: 'Company', type: 'text' }, { name: 'Supplier', type: 'text' }, { name: 'Team', type: 'text' },
            { name: 'Responsable', type: 'text' }, { name: 'NumberInvoicesRequest', type: 'long' },
            { name: 'BrowseLinkPDF', type: 'memo' }, { name: 'PdfFileName', type: 'text' }, { name: 'PdfId', type: 'text' },
            { name: 'NInvoice', type: 'text' }, { name: 'DateInvoice', type: 'text' }, { name: 'Amount', type: 'double' },
            { name: 'TypeRequest', type: 'text' }, { name: 'JobNumber', type: 'text' }, { name: 'TypeCharge', type: 'text' },
            { name: 'DifferenceAmount', type: 'double' }, { name: 'Comment', type: 'memo' },
            { name: 'Statut', type: 'text' }, { name: 'CreatedBy', type: 'text' }, { name: 'StatusHistoryJson', type: 'memo' }
          ],
          rows: (wb.requests || []).map(r => ({
            ID: r.id, IDRequest: r.idRequest, DateHourRequest: r.dateHourRequest, Company: r.company, Supplier: r.supplier,
            Team: r.team, Responsable: r.responsable, NumberInvoicesRequest: Number(r.numberDocuments) || 1,
            BrowseLinkPDF: r.browseLinkPdf || '', PdfFileName: r.pdfFileName || '', PdfId: r.pdfId || '',
            NInvoice: r.nInvoice, DateInvoice: r.dateInvoice, Amount: Number(r.amount) || 0, TypeRequest: r.typeRequest,
            JobNumber: r.jobNumber, TypeCharge: r.typeCharge, DifferenceAmount: Number(r.differenceAmount) || 0,
            Comment: r.comment || '', Statut: r.statut || 'New', CreatedBy: r.createdBy || '',
            StatusHistoryJson: JSON.stringify(r.statusHistory || [])
          }))
        },
        {
          name: 'tblSuppliers',
          columns: [{ name: 'ID', type: 'text' }, { name: 'Company', type: 'text' }, { name: 'SupplierName', type: 'text' }, { name: 'Email', type: 'text' }, { name: 'CodeAzyra', type: 'text' }],
          rows: (wb.suppliers || []).map(s => ({ ID: s.id, Company: s.company, SupplierName: s.supplierName, Email: s.email, CodeAzyra: s.codeAzyra }))
        },
        {
          name: 'tblCompanies',
          columns: [{ name: 'ID', type: 'text' }, { name: 'Company', type: 'text' }, { name: 'CodeAzyra', type: 'text' }],
          rows: (wb.companies || []).map(c => ({ ID: c.id, Company: c.company, CodeAzyra: c.codeAzyra }))
        },
        {
          name: 'tblResponsible',
          columns: [{ name: 'ID', type: 'text' }, { name: 'Team', type: 'text' }, { name: 'Responsible', type: 'text' }, { name: 'Email', type: 'text' }],
          rows: (wb.responsible || []).map(r => ({ ID: r.id, Team: r.team, Responsible: r.responsible, Email: r.email }))
        },
        {
          name: 'tblTeams',
          columns: [{ name: 'ID', type: 'text' }, { name: 'Company', type: 'text' }, { name: 'CodeAzyra', type: 'text' }],
          rows: (wb.teams || []).map(t => ({ ID: t.id, Company: t.company, CodeAzyra: t.codeAzyra }))
        },
        {
          name: 'tblChargeTypes',
          columns: [{ name: 'ID', type: 'text' }, { name: 'TypeCharge', type: 'text' }, { name: 'TypeDisperancy', type: 'text' }],
          rows: (wb.chargeTypes || []).map(c => ({ ID: c.id, TypeCharge: c.typeCharge, TypeDisperancy: c.typeDisperancy }))
        },
        {
          name: 'tblQueryTypes',
          columns: [{ name: 'ID', type: 'text' }, { name: 'Concern', type: 'text' }, { name: 'TypeQuery', type: 'text' }],
          rows: (wb.queryTypes || []).map(q => ({ ID: q.id, Concern: q.concern, TypeQuery: q.typeQuery }))
        },
        {
          name: 'tblStatuts',
          columns: [{ name: 'ID', type: 'text' }, { name: 'TypeStatut', type: 'text' }],
          rows: (wb.statuses || []).map(s => ({ ID: s.id, TypeStatut: s.typeStatut }))
        },
        {
          name: 'Unposted',
          columns: [
            { name: 'ID', type: 'text' }, { name: 'Ledger', type: 'text' }, { name: 'TransactionDescription', type: 'text' },
            { name: 'TheirReference', type: 'text' }, { name: 'Queried', type: 'text' }, { name: 'Name', type: 'text' },
            { name: 'AccountNumberSource', type: 'text' }, { name: 'CreatedDate', type: 'text' },
            { name: 'Date', type: 'text' }, { name: 'CompanyCode', type: 'text' }, { name: 'OurReference', type: 'text' }
          ],
          rows: (wb.unposted || []).map(u => ({
            ID: u.id, Ledger: u.Ledger, TransactionDescription: u.TransactionDescription, TheirReference: u.TheirReference,
            Queried: u.Queried, Name: u.Name, AccountNumberSource: u.AccountNumberSource, CreatedDate: u.CreatedDate,
            Date: u.Date, CompanyCode: u.CompanyCode, OurReference: u.OurReference
          }))
        },
        ...['identificationIE', 'identificationUK', 'identificationEFS'].map(k => ({
          name: k === 'identificationIE' ? 'IFQueryIE' : k === 'identificationUK' ? 'IFQueryUK' : 'IFQueryEFS',
          columns: [
            { name: 'ID', type: 'text' }, { name: 'OurReference', type: 'text' }, { name: 'TheirReference', type: 'text' },
            { name: 'Date', type: 'text' }, { name: 'CreatedDate', type: 'text' }, { name: 'CompanyCode', type: 'text' },
            { name: 'Name', type: 'text' }, { name: 'QueryN', type: 'text' }, { name: 'Responsable', type: 'text' },
            { name: 'JobNumber', type: 'text' }, { name: 'TypeQuery', type: 'text' }, { name: 'Statut', type: 'text' },
            { name: 'push1', type: 'text' }, { name: 'push2', type: 'text' }, { name: 'push3', type: 'text' }
          ],
          rows: (wb[k] || []).map(r => ({
            ID: r.id, OurReference: r.OurReference, TheirReference: r.TheirReference, Date: r.Date, CreatedDate: r.CreatedDate,
            CompanyCode: r.CompanyCode, Name: r.Name, QueryN: r.QueryN, Responsable: r.Responsable, JobNumber: r.JobNumber,
            TypeQuery: r.TypeQuery, Statut: r.Statut, push1: r.push1, push2: r.push2, push3: r.push3
          }))
        })),
        {
          name: 'tblEDI',
          columns: [
            { name: 'ID', type: 'text' }, { name: 'MessageType', type: 'text' }, { name: 'Sender', type: 'text' },
            { name: 'Receiver', type: 'text' }, { name: 'Reference', type: 'text' }, { name: 'Status', type: 'text' },
            { name: 'AckStatus', type: 'text' }, { name: 'ErrorCode', type: 'text' }, { name: 'RetryCount', type: 'long' },
            { name: 'DurationMs', type: 'long' }, { name: 'TransmittedAt', type: 'text' }, { name: 'Amount', type: 'double' }
          ],
          rows: (wb.ediTransactions || []).map(e => ({
            ID: e.id, MessageType: e.messageType, Sender: e.sender, Receiver: e.receiver, Reference: e.reference,
            Status: e.status, AckStatus: e.ackStatus, ErrorCode: e.errorCode || '', RetryCount: e.retryCount,
            DurationMs: e.durationMs, TransmittedAt: e.transmittedAt, Amount: Number(e.amount) || 0
          }))
        },
        {
          name: 'tblDecisions',
          columns: [
            { name: 'ID', type: 'text' }, { name: 'Ref', type: 'text' }, { name: 'Title', type: 'text' },
            { name: 'Problem', type: 'memo' }, { name: 'Evidence', type: 'memo' }, { name: 'FinancialImpact', type: 'text' },
            { name: 'OperationalImpact', type: 'text' }, { name: 'RiskLevel', type: 'text' }, { name: 'OptionsJson', type: 'memo' },
            { name: 'RecommendedAction', type: 'text' }, { name: 'Owner', type: 'text' }, { name: 'Status', type: 'text' },
            { name: 'Deadline', type: 'text' }, { name: 'UpdatedAt', type: 'text' }, { name: 'UpdatedBy', type: 'text' },
            { name: 'DecisionNote', type: 'memo' }
          ],
          rows: (wb.decisions || []).map(d => ({
            ID: d.id, Ref: d.ref, Title: d.title, Problem: d.problem, Evidence: d.evidence, FinancialImpact: d.financialImpact,
            OperationalImpact: d.operationalImpact, RiskLevel: d.riskLevel, OptionsJson: JSON.stringify(d.options || []),
            RecommendedAction: d.recommendedAction, Owner: d.owner, Status: d.status, Deadline: d.deadline,
            UpdatedAt: d.updatedAt, UpdatedBy: d.updatedBy, DecisionNote: d.decisionNote || ''
          }))
        },
        {
          name: 'tblScenarioMatrix',
          columns: [{ name: 'ID', type: 'text' }, { name: 'TypeQuery', type: 'text' }, { name: 'AppliesTo', type: 'text' }, { name: 'CellsJson', type: 'memo' }],
          rows: (wb.scenarioMatrix || []).map(m => ({ ID: m.id, TypeQuery: m.typeQuery, AppliesTo: m.appliesTo, CellsJson: JSON.stringify(m.cells || {}) }))
        },
        {
          name: 'tblFieldSchemas',
          columns: [
            { name: 'ID', type: 'text' }, { name: 'Sheet', type: 'text' }, { name: 'FieldName', type: 'text' },
            { name: 'DataType', type: 'text' }, { name: 'MaxDigitsOrLimit', type: 'text' }, { name: 'Exigible', type: 'text' }, { name: 'VisibleTo', type: 'text' }
          ],
          rows: (wb.fieldSchemas || []).map(f => ({
            ID: f.id, Sheet: f.sheet, FieldName: f.fieldName, DataType: f.dataType,
            MaxDigitsOrLimit: f.maxDigitsOrLimit, Exigible: f.exigible ? 'YES' : 'NO', VisibleTo: f.visibleTo
          }))
        },
        {
          name: 'tblSavedSnapshots',
          columns: [
            { name: 'ID', type: 'text' }, { name: 'Name', type: 'text' }, { name: 'SavedAt', type: 'text' },
            { name: 'DateTag', type: 'text' }, { name: 'Summary', type: 'text' }, { name: 'DataJson', type: 'memo' }
          ],
          rows: (wb.savedSnapshots || []).map(s => ({
            ID: s.id, Name: s.name, SavedAt: s.savedAt, DateTag: s.dateTag, Summary: s.summary, DataJson: JSON.stringify(s.data || {})
          }))
        },
        {
          name: 'DetailSQL',
          columns: [{ name: 'Username', type: 'text' }, { name: 'DBName', type: 'text' }, { name: 'ServerName', type: 'text' }, { name: 'Driver', type: 'text' }, { name: 'LastExtractAt', type: 'text' }],
          rows: [{
            Username: (wb.detailSQL && wb.detailSQL.username) || '', DBName: (wb.detailSQL && wb.detailSQL.dbName) || '',
            ServerName: (wb.detailSQL && wb.detailSQL.serverName) || '', Driver: (wb.detailSQL && wb.detailSQL.driver) || '',
            LastExtractAt: (wb.detailSQL && wb.detailSQL.lastExtractAt) || ''
          }]
        },
        {
          name: 'tblSLA',
          columns: [
            { name: 'QueryWarningDays', type: 'long' }, { name: 'QueryCriticalDays', type: 'long' },
            { name: 'DraftWarningDays', type: 'long' }, { name: 'DraftCriticalDays', type: 'long' },
            { name: 'NewItemPosition', type: 'text' }, { name: 'PostAddTargetScreen', type: 'text' },
            { name: 'QuerySeqCounter', type: 'long' }, { name: 'RequestSeqCounter', type: 'long' }
          ],
          rows: [{
            QueryWarningDays: (wb.slaSettings && wb.slaSettings.queryWarningDays) || 5,
            QueryCriticalDays: (wb.slaSettings && wb.slaSettings.queryCriticalDays) || 10,
            DraftWarningDays: (wb.slaSettings && wb.slaSettings.draftWarningDays) || 3,
            DraftCriticalDays: (wb.slaSettings && wb.slaSettings.draftCriticalDays) || 7,
            NewItemPosition: (wb.behaviorSettings && wb.behaviorSettings.newItemPosition) || 'start',
            PostAddTargetScreen: (wb.behaviorSettings && wb.behaviorSettings.postAddTargetScreen) || 'stay',
            QuerySeqCounter: wb.querySeqCounter || 0, RequestSeqCounter: wb.requestSeqCounter || 0
          }]
        }
      ];
      return buildJet4MdbJs(tables);
    }

    function applyParsedMdbToWorkbookJs(wb, tablesMap) {
      const next = JSON.parse(JSON.stringify(wb));
      const importedTables = [];
      let importedRows = 0;
      const pick = (row, keys) => {
        const ents = Object.entries(row);
        for (let ki = 0; ki < keys.length; ki++) {
          const k = keys[ki].toLowerCase();
          const hit = ents.find(([ek]) => String(ek).toLowerCase() === k);
          if (hit && hit[1] !== null && hit[1] !== undefined) return String(hit[1]).trim();
        }
        return '';
      };
      const tryJ = (raw, fb) => { if (!raw) return fb; try { return JSON.parse(raw); } catch (e) { return fb; } };

      Object.entries(tablesMap).forEach(([tblName, rows]) => {
        if (!Array.isArray(rows) || !rows.length) return;
        const lower = tblName.toLowerCase();
        if (lower.includes('draft')) {
          next.drafts = rows.map((r, i) => ({
            id: pick(r, ['id']) || 'drf-mdb-' + Date.now() + '-' + i,
            company: pick(r, ['company','co']) || 'BBL',
            supplier: pick(r, ['supplier','suppliername']) || 'Unknown Supplier',
            invoiceCreditNo: pick(r, ['ninvoicecredit','invoicecreditno','invoice']) || 'INV-' + (i+1),
            refAZ: pick(r, ['refaz','ref']) || 'AZ-MDB-' + (i+1),
            directLink: pick(r, ['directlink','pdf']),
            pdfFileName: pick(r, ['pdffilename']) || undefined,
            pdfId: pick(r, ['pdfid']) || undefined,
            amount: pick(r, ['amount']) ? Number(pick(r, ['amount'])) : undefined,
            jobNumber: pick(r, ['jobnumber']) || undefined,
            comment: pick(r, ['comment']) || undefined,
            statut: pick(r, ['statut','status']) || 'New',
            createdAt: pick(r, ['createdat']) || new Date().toISOString(),
            createdBy: pick(r, ['createdby']) || 'MDB Import',
            statusHistory: tryJ(pick(r, ['statushistoryjson']), [])
          }));
          importedTables.push(tblName); importedRows += rows.length;
        } else if (lower.includes('queryfollowup') || lower === 'queries') {
          next.queries = rows.map((r, i) => ({
            id: pick(r, ['id']) || 'ql-mdb-' + Date.now() + '-' + i,
            idQuery: pick(r, ['idquery']) || 'QR-MDB-' + String(i+1).padStart(5,'0'),
            dateHourQuery: pick(r, ['datehourquery','date']) || new Date().toISOString().replace('T',' ').slice(0,19),
            company: pick(r, ['company']) || 'BBL',
            supplier: pick(r, ['supplier']) || 'Unknown Supplier',
            team: pick(r, ['team']) || 'AP-IE',
            responsable: pick(r, ['responsable','responsible']) || 'AP Team',
            numberInvoicesQuery: Number(pick(r, ['numberinvoicesquery'])) || 1,
            browseLinkPdf: pick(r, ['browselinkpdf','pdf']) || '',
            pdfFileName: pick(r, ['pdffilename']) || undefined,
            pdfId: pick(r, ['pdfid']) || undefined,
            nInvoice: pick(r, ['ninvoice']) || 'INV-' + (i+1),
            dateInvoice: pick(r, ['dateinvoice']) || new Date().toISOString().slice(0,10),
            amount: Number(pick(r, ['amount'])) || 0,
            typeQuery: pick(r, ['typequery']) || 'Rate Discrepancy',
            jobNumber: pick(r, ['jobnumber']) || '',
            typeCharge: pick(r, ['typecharge']) || 'Freight',
            differenceAmount: Number(pick(r, ['differenceamount'])) || 0,
            comment: pick(r, ['comment']) || 'Imported from Microsoft Access (.mdb)',
            statut: pick(r, ['statut','status']) || 'New',
            createdBy: pick(r, ['createdby']) || 'MDB Import',
            statusHistory: tryJ(pick(r, ['statushistoryjson']), [])
          }));
          importedTables.push(tblName); importedRows += rows.length;
        } else if (lower.includes('request')) {
          next.requests = rows.map((r, i) => ({
            id: pick(r, ['id']) || 'rq-mdb-' + Date.now() + '-' + i,
            idRequest: pick(r, ['idrequest']) || 'REQ-MDB-' + String(i+1).padStart(5,'0'),
            dateHourRequest: pick(r, ['datehourrequest','date']) || new Date().toISOString().replace('T',' ').slice(0,19),
            company: pick(r, ['company']) || 'BBL',
            supplier: pick(r, ['supplier']) || 'Unknown Supplier',
            team: pick(r, ['team']) || 'AP-IE',
            responsable: pick(r, ['responsable','responsible']) || 'AP Team',
            numberDocuments: Number(pick(r, ['numberdocuments','numberinvoicesrequest'])) || 1,
            browseLinkPdf: pick(r, ['browselinkpdf','pdf']) || '',
            pdfFileName: pick(r, ['pdffilename']) || undefined,
            pdfId: pick(r, ['pdfid']) || undefined,
            nInvoice: pick(r, ['ninvoice']) || 'REQ-' + (i+1),
            dateInvoice: pick(r, ['dateinvoice']) || new Date().toISOString().slice(0,10),
            amount: Number(pick(r, ['amount'])) || 0,
            typeRequest: pick(r, ['typerequest']) || 'Rate Discrepancy',
            jobNumber: pick(r, ['jobnumber']) || '',
            typeCharge: pick(r, ['typecharge']) || 'Freight',
            differenceAmount: Number(pick(r, ['differenceamount'])) || 0,
            comment: pick(r, ['comment']) || 'Imported from Microsoft Access (.mdb)',
            statut: pick(r, ['statut','status']) || 'New',
            createdBy: pick(r, ['createdby']) || 'MDB Import',
            statusHistory: tryJ(pick(r, ['statushistoryjson']), [])
          }));
          importedTables.push(tblName); importedRows += rows.length;
        } else if (lower.includes('supplier')) {
          next.suppliers = rows.map((r, i) => ({ id: pick(r, ['id']) || 'sup-mdb-'+i, company: pick(r, ['company']) || 'BBL', supplierName: pick(r, ['suppliername','supplier']) || 'Supplier '+(i+1), email: pick(r, ['email']), codeAzyra: pick(r, ['codeazyra']) }));
          importedTables.push(tblName); importedRows += rows.length;
        } else if (lower.includes('compani')) {
          next.companies = rows.map((r, i) => ({ id: pick(r, ['id']) || 'cmp-mdb-'+i, company: pick(r, ['company']) || 'BBL', codeAzyra: pick(r, ['codeazyra']) }));
          importedTables.push(tblName); importedRows += rows.length;
        } else if (lower.includes('respons')) {
          next.responsible = rows.map((r, i) => ({ id: pick(r, ['id']) || 'rsp-mdb-'+i, team: pick(r, ['team']) || 'AP-IE', responsible: pick(r, ['responsible']) || 'User', email: pick(r, ['email']) }));
          importedTables.push(tblName); importedRows += rows.length;
        } else if (lower.includes('team')) {
          next.teams = rows.map((r, i) => ({ id: pick(r, ['id']) || 'tm-mdb-'+i, company: pick(r, ['company']) || 'BBL', codeAzyra: pick(r, ['codeazyra']) }));
          importedTables.push(tblName); importedRows += rows.length;
        } else if (lower.includes('charge')) {
          next.chargeTypes = rows.map((r, i) => ({ id: pick(r, ['id']) || 'ct-mdb-'+i, typeCharge: pick(r, ['typecharge']), typeDisperancy: pick(r, ['typedisperancy']) }));
          importedTables.push(tblName); importedRows += rows.length;
        } else if (lower.includes('querytype')) {
          next.queryTypes = rows.map((r, i) => ({ id: pick(r, ['id']) || 'qt-mdb-'+i, concern: pick(r, ['concern']), typeQuery: pick(r, ['typequery']) }));
          importedTables.push(tblName); importedRows += rows.length;
        } else if (lower.includes('statut')) {
          next.statuses = rows.map((r, i) => ({ id: pick(r, ['id']) || 'st-mdb-'+i, typeStatut: pick(r, ['typestatut']) }));
          importedTables.push(tblName); importedRows += rows.length;
        } else if (lower === 'unposted') {
          next.unposted = rows.map((r, i) => ({ id: pick(r, ['id']) || 'unp-mdb-'+i, Ledger: pick(r,['ledger']), TransactionDescription: pick(r,['transactiondescription']), TheirReference: pick(r,['theirreference']), Queried: pick(r,['queried']), Name: pick(r,['name']), AccountNumberSource: pick(r,['accountnumbersource']), CreatedDate: pick(r,['createddate']), Date: pick(r,['date']), CompanyCode: pick(r,['companycode']), OurReference: pick(r,['ourreference']) }));
          importedTables.push(tblName); importedRows += rows.length;
        } else if (lower.includes('ifqueryie') || lower.includes('ifqueryuk') || lower.includes('ifqueryefs')) {
          const tk = lower.includes('ie') ? 'identificationIE' : lower.includes('uk') ? 'identificationUK' : 'identificationEFS';
          next[tk] = rows.map((r, i) => ({ id: pick(r,['id']) || tk+'-mdb-'+i, OurReference: pick(r,['ourreference']), TheirReference: pick(r,['theirreference']), Date: pick(r,['date']), CreatedDate: pick(r,['createddate']), CompanyCode: pick(r,['companycode']), Name: pick(r,['name']), QueryN: pick(r,['queryn']), Responsable: pick(r,['responsable']), JobNumber: pick(r,['jobnumber']), TypeQuery: pick(r,['typequery']), Statut: pick(r,['statut']), push1: pick(r,['push1']), push2: pick(r,['push2']), push3: pick(r,['push3']) }));
          importedTables.push(tblName); importedRows += rows.length;
        } else if (lower === 'tbledi') {
          next.ediTransactions = rows.map((r, i) => ({ id: pick(r,['id'])||'edi-mdb-'+i, messageType: pick(r,['messagetype'])||'810', sender: pick(r,['sender']), receiver: pick(r,['receiver']), reference: pick(r,['reference']), status: pick(r,['status'])||'Processed', ackStatus: pick(r,['ackstatus']), errorCode: pick(r,['errorcode'])||undefined, retryCount: Number(pick(r,['retrycount']))||0, durationMs: Number(pick(r,['durationms']))||0, transmittedAt: pick(r,['transmittedat']), amount: pick(r,['amount'])?Number(pick(r,['amount'])):undefined }));
          importedTables.push(tblName); importedRows += rows.length;
        } else if (lower === 'tbldecisions') {
          next.decisions = rows.map((r, i) => ({ id: pick(r,['id'])||'dec-mdb-'+i, ref: pick(r,['ref']), title: pick(r,['title']), problem: pick(r,['problem']), evidence: pick(r,['evidence']), financialImpact: pick(r,['financialimpact']), operationalImpact: pick(r,['operationalimpact']), riskLevel: pick(r,['risklevel'])||'MEDIUM', options: tryJ(pick(r,['optionsjson']), []), recommendedAction: pick(r,['recommendedaction']), owner: pick(r,['owner']), status: pick(r,['status'])||'Pending', deadline: pick(r,['deadline']), updatedAt: pick(r,['updatedat']), updatedBy: pick(r,['updatedby']), decisionNote: pick(r,['decisionnote'])||undefined }));
          importedTables.push(tblName); importedRows += rows.length;
        } else if (lower.includes('scenariomatrix')) {
          next.scenarioMatrix = rows.map((r, i) => ({ id: pick(r,['id'])||'sm-mdb-'+i, typeQuery: pick(r,['typequery']), appliesTo: pick(r,['appliesto'])||'Both', cells: tryJ(pick(r,['cellsjson']), { browseLinkPdf:'required', company:'required', supplier:'required', responsable:'required', followUpTarget:'optional', nInvoice:'required', dateInvoice:'required', amount:'required', jobNumber:'required', typeCharge:'required', lineAmount:'optional', differenceAmount:'required', comment:'required', refAZ:'optional' }) }));
          importedTables.push(tblName); importedRows += rows.length;
        } else if (lower.includes('fieldschema')) {
          next.fieldSchemas = rows.map((r, i) => ({ id: pick(r,['id'])||'fs-mdb-'+i, sheet: pick(r,['sheet']), fieldName: pick(r,['fieldname']), dataType: pick(r,['datatype'])||'Text', maxDigitsOrLimit: pick(r,['maxdigitsorlimit']), exigible: pick(r,['exigible']).toUpperCase()==='YES', visibleTo: pick(r,['visibleto']) }));
          importedTables.push(tblName); importedRows += rows.length;
        } else if (lower.includes('savedsnapshot')) {
          next.savedSnapshots = rows.map((r, i) => ({ id: pick(r,['id'])||'snap-mdb-'+i, name: pick(r,['name'])||'Snapshot '+(i+1), savedAt: pick(r,['savedat'])||new Date().toISOString(), dateTag: pick(r,['datetag'])||new Date().toISOString().slice(0,10), summary: pick(r,['summary']), data: tryJ(pick(r,['datajson']), { drafts:[], queries:[], requests:[], unposted:[], identificationIE:[], identificationUK:[], identificationEFS:[], querySeqCounter:0, requestSeqCounter:0 }) }));
          importedTables.push(tblName); importedRows += rows.length;
        } else if (lower === 'tblsla' && rows[0]) {
          const r = rows[0];
          next.slaSettings = { queryWarningDays: Number(pick(r,['querywarningdays']))||5, queryCriticalDays: Number(pick(r,['querycriticaldays']))||10, draftWarningDays: Number(pick(r,['draftwarningdays']))||3, draftCriticalDays: Number(pick(r,['draftcriticaldays']))||7 };
          next.behaviorSettings = { newItemPosition: pick(r,['newitemposition'])==='end'?'end':'start', postAddTargetScreen: pick(r,['postaddtargetscreen'])||'stay' };
          next.querySeqCounter = Number(pick(r,['queryseqcounter'])) || next.querySeqCounter || 0;
          next.requestSeqCounter = Number(pick(r,['requestseqcounter'])) || next.requestSeqCounter || 0;
          importedTables.push(tblName); importedRows += 1;
        }
      });
      return { importedTables, importedRows, workbook: next };
    }
  `;
}
