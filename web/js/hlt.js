/* 오피스 라이트 — 지식재산처 전자문서(명세서) .HLT 읽기
 * 구조(공개 사양 없음, 실제 파일 분석):
 *   머리말 0x108바이트("HAN Lite Document", 서식 이름·기관·서식 날짜)
 *   + raw deflate 본문 + 끝 8바이트(CRC32, 원래 크기)
 * 본문:
 *   구조창 표 … FF FF FF FF … 글자 흐름(CP949, 줄마다 CR LF, 문단 끝 0x15, 쪽 나눔 0x0C)
 *   "~`!@#$%^&*()-+|=-TeCfMt\r\n"
 *   줄마다 [글자 수 n][n개의 개체 번호(u32)] — 글자마다 글자 모양 또는 그림 개체를 가리킴
 *   0xBF [개체 수] — 글자 모양(100바이트) 또는 그림(0x80, 머리 0x180바이트 + TIFF 등 그림 데이터)
 * 읽기 전용: 문서 편집기로 불러와 .docx·.hwpx·PDF 등으로 저장한다.
 */
(function () {
  'use strict';
  const OL = (window.OL = window.OL || {});
  const MAGIC = 'HAN Lite Document';
  const MARK = '~`!@#$%^&*()-+|=-TeCfMt\r\n';
  const MM = 96 / 25.4;
  /* character-shape flags (checked in NK-Editor): 0x01 underline, 0x02 bold, 0x04 italic, 0x10 superscript, 0x20 subscript;
     0x10000 marks a spell-check word and is not formatting */
  const F_U = 0x01, F_B = 0x02, F_I = 0x04, F_SUP = 0x10, F_SUB = 0x20, F_MASK = 0x37;
  // a text signature with formatting marks, built the same way when reading and when writing
  function fmtSig(pairs) {
    let out = '', cur = 0;
    for (const [t, fl] of pairs) {
      if (!t) continue;
      if (fl !== cur) { if (cur) out += '\u0002'; if (fl) out += '\u0001' + fl + ':'; cur = fl; }
      out += t;
    }
    if (cur) out += '\u0002';
    return out;
  }
  const fmtTags = (fl) => [fl & F_B ? 'b' : '', fl & F_I ? 'i' : '', fl & F_U ? 'u' : '', fl & F_SUP ? 'sup' : fl & F_SUB ? 'sub' : ''].filter(Boolean);

  const u32 = (b, o) => (b[o] | (b[o + 1] << 8) | (b[o + 2] << 16) | (b[o + 3] << 24)) >>> 0;
  const u16 = (b, o) => b[o] | (b[o + 1] << 8);
  function indexOf(b, pat, from, to) {
    const n = pat.length, end = Math.min(to == null ? b.length : to, b.length) - n;
    outer: for (let i = from || 0; i <= end; i++) {
      for (let j = 0; j < n; j++) if (b[i + j] !== pat[j]) continue outer;
      return i;
    }
    return -1;
  }
  function lastIndexOf(b, pat, before) {
    const n = pat.length;
    outer: for (let i = Math.min(before, b.length) - n; i >= 0; i--) {
      for (let j = 0; j < n; j++) if (b[i + j] !== pat[j]) continue outer;
      return i;
    }
    return -1;
  }
  const ascii = (s) => Uint8Array.from(s, (c) => c.charCodeAt(0));
  let dec = null;
  const cp949 = (bytes) => { if (!dec) dec = new TextDecoder('euc-kr'); return dec.decode(bytes); };
  const cstr = (b, o, max) => { let e = o; while (e < o + max && b[e]) e++; return cp949(b.subarray(o, e)); };
  const esc = (s) => String(s).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');

  /* ---------- raw deflate ---------- */
  async function inflateRaw(comp, size, crc) {
    if (typeof DecompressionStream !== 'undefined') {
      try {
        const ds = new DecompressionStream('deflate-raw');
        const out = new Uint8Array(await new Response(new Blob([comp]).stream().pipeThrough(ds)).arrayBuffer());
        if (out.length) return out;
      } catch (e) { /* fall back to JSZip */ }
    }
    // JSZip: wrap the stream as a one-file zip (method 8) and let it inflate
    const name = ascii('b');
    const lh = new Uint8Array(30 + name.length);
    const dv = new DataView(lh.buffer);
    dv.setUint32(0, 0x04034b50, true); dv.setUint16(4, 20, true); dv.setUint16(8, 8, true);
    dv.setUint32(14, crc, true); dv.setUint32(18, comp.length, true); dv.setUint32(22, size, true); dv.setUint16(26, name.length, true);
    lh.set(name, 30);
    const cd = new Uint8Array(46 + name.length);
    const cv = new DataView(cd.buffer);
    cv.setUint32(0, 0x02014b50, true); cv.setUint16(4, 20, true); cv.setUint16(6, 20, true); cv.setUint16(10, 8, true);
    cv.setUint32(16, crc, true); cv.setUint32(20, comp.length, true); cv.setUint32(24, size, true); cv.setUint16(28, name.length, true); cv.setUint32(42, 0, true);
    cd.set(name, 46);
    const eocd = new Uint8Array(22);
    const ev = new DataView(eocd.buffer);
    ev.setUint32(0, 0x06054b50, true); ev.setUint16(8, 1, true); ev.setUint16(10, 1, true); ev.setUint32(12, cd.length, true); ev.setUint32(16, lh.length + comp.length, true);
    const zip = await window.JSZip.loadAsync(new Blob([lh, comp, cd, eocd]));
    return new Uint8Array(await zip.file('b').async('uint8array'));
  }

  /* ---------- images: TIFF (uncompressed / PackBits / LZW) and browser formats → PNG ---------- */
  function tiffToRGBA(b) {
    const le = b[0] === 0x49;
    const r16 = (o) => (le ? b[o] | (b[o + 1] << 8) : (b[o] << 8) | b[o + 1]);
    const r32 = (o) => (le ? u32(b, o) : ((b[o] << 24) | (b[o + 1] << 16) | (b[o + 2] << 8) | b[o + 3]) >>> 0);
    const ifd = r32(4);
    const n = r16(ifd);
    const T = {};
    for (let i = 0; i < n; i++) {
      const p = ifd + 2 + i * 12, tag = r16(p), typ = r16(p + 2), cnt = r32(p + 4);
      const sz = { 1: 1, 2: 1, 3: 2, 4: 4, 5: 8 }[typ] || 1;
      const at = cnt * sz <= 4 ? p + 8 : r32(p + 8);
      const vals = [];
      for (let k = 0; k < Math.min(cnt, 1 << 16); k++) vals.push(typ === 3 ? r16(at + k * 2) : typ === 4 ? r32(at + k * 4) : typ === 5 ? r32(at + k * 8) / (r32(at + k * 8 + 4) || 1) : b[at + k]);
      T[tag] = vals;
    }
    const W = T[256][0], H = T[257][0];
    const comp = (T[259] || [1])[0], photo = (T[262] || [1])[0];
    const bps = (T[258] || [1])[0], spp = (T[277] || [1])[0];
    const rps = (T[278] || [H])[0] || H;
    const offs = T[273] || [], lens = T[279] || [];
    const pred = (T[317] || [1])[0];
    if (!offs.length || (comp !== 1 && comp !== 32773 && comp !== 5)) throw new Error('tiff-comp-' + comp);
    const rowBytes = Math.ceil((W * bps * spp) / 8);
    const raw = new Uint8Array(rowBytes * H);
    let at = 0;
    for (let s = 0; s < offs.length; s++) {
      const src = b.subarray(offs[s], offs[s] + (lens[s] || 0));
      let strip;
      if (comp === 1) strip = src;
      else if (comp === 32773) strip = unpackBits(src, rowBytes * Math.min(rps, H - s * rps));
      else strip = lzw(src, rowBytes * Math.min(rps, H - s * rps));
      raw.set(strip.subarray(0, Math.min(strip.length, raw.length - at)), at);
      at += Math.min(strip.length, rowBytes * rps);
    }
    if (pred === 2 && bps === 8) for (let y = 0; y < H; y++) for (let x = spp; x < W * spp; x++) raw[y * rowBytes + x] = (raw[y * rowBytes + x] + raw[y * rowBytes + x - spp]) & 255;
    const out = new Uint8ClampedArray(W * H * 4);
    const pal = T[320];
    for (let y = 0; y < H; y++) {
      const row = y * rowBytes;
      for (let x = 0; x < W; x++) {
        let r, g, bl, a = 255;
        if (bps === 1 || bps === 4 || (bps === 8 && spp === 1)) {
          let v;
          if (bps === 1) v = (raw[row + (x >> 3)] >> (7 - (x & 7))) & 1;
          else if (bps === 4) v = (raw[row + (x >> 1)] >> (x & 1 ? 0 : 4)) & 15;
          else v = raw[row + x];
          const max = (1 << bps) - 1;
          if (photo === 3 && pal) { const n3 = pal.length / 3; r = pal[v] >> 8; g = pal[n3 + v] >> 8; bl = pal[2 * n3 + v] >> 8; }
          else { let k = Math.round((v / max) * 255); if (photo === 0) k = 255 - k; r = g = bl = k; }
        } else if (bps === 8 && spp >= 3) {
          const o = row + x * spp; r = raw[o]; g = raw[o + 1]; bl = raw[o + 2]; if (spp >= 4 && (T[338] || []).length) a = raw[o + 3];
        } else if (bps === 16 && spp >= 3) {
          const o = row + x * spp * 2; r = raw[o + (le ? 1 : 0)]; g = raw[o + 2 + (le ? 1 : 0)]; bl = raw[o + 4 + (le ? 1 : 0)];
        } else throw new Error('tiff-format');
        const q = (y * W + x) * 4;
        out[q] = r; out[q + 1] = g; out[q + 2] = bl; out[q + 3] = a;
      }
    }
    const dpi = (T[282] || [0])[0];
    return { w: W, h: H, data: out, dpi };
  }
  function unpackBits(src, want) {
    const out = new Uint8Array(want);
    let i = 0, o = 0;
    while (i < src.length && o < want) {
      const n = (src[i++] << 24) >> 24;
      if (n >= 0) { for (let k = 0; k <= n && o < want; k++) out[o++] = src[i++]; }
      else if (n !== -128) { const v = src[i++]; for (let k = 0; k < 1 - n && o < want; k++) out[o++] = v; }
    }
    return out;
  }
  function lzw(src, want) {
    const out = new Uint8Array(want);
    let o = 0, bitPos = 0, codeLen = 9, dict = [], prev = null;
    const reset = () => { dict = []; for (let i = 0; i < 256; i++) dict[i] = [i]; dict[256] = null; dict[257] = null; codeLen = 9; prev = null; };
    reset();
    const read = () => { let v = 0; for (let k = 0; k < codeLen; k++) { const byte = src[(bitPos >> 3)]; if (byte === undefined) return 257; v = (v << 1) | ((byte >> (7 - (bitPos & 7))) & 1); bitPos++; } return v; };
    while (o < want) {
      const code = read();
      if (code === 257) break;
      if (code === 256) { reset(); continue; }
      let entry = dict[code];
      if (!entry) { if (prev && code === dict.length) entry = prev.concat(prev[0]); else break; }
      for (let k = 0; k < entry.length && o < want; k++) out[o++] = entry[k];
      if (prev) dict.push(prev.concat(entry[0]));
      prev = entry;
      if (dict.length + 1 >= (1 << codeLen) && codeLen < 12) codeLen++;
    }
    return out;
  }
  async function toPNG(bytes) {
    let w, h, canvas;
    if ((bytes[0] === 0x49 && bytes[1] === 0x49 && bytes[2] === 42) || (bytes[0] === 0x4d && bytes[1] === 0x4d && bytes[3] === 42)) {
      const t = tiffToRGBA(bytes);
      w = t.w; h = t.h;
      canvas = document.createElement('canvas'); canvas.width = w; canvas.height = h;
      canvas.getContext('2d').putImageData(new ImageData(t.data, w, h), 0, 0);
    } else {
      const bmp = await createImageBitmap(new Blob([bytes]));
      w = bmp.width; h = bmp.height;
      canvas = document.createElement('canvas'); canvas.width = w; canvas.height = h;
      const g = canvas.getContext('2d'); g.fillStyle = '#fff'; g.fillRect(0, 0, w, h); g.drawImage(bmp, 0, 0);
    }
    const blob = await new Promise((res) => canvas.toBlob(res, 'image/png'));
    return { bytes: new Uint8Array(await blob.arrayBuffer()), w, h };
  }

  /* ---------- Symbol font → Unicode (Adobe Symbol encoding, letters and common signs) ---------- */
  const SYM = { A: 'Α', B: 'Β', C: 'Χ', D: 'Δ', E: 'Ε', F: 'Φ', G: 'Γ', H: 'Η', I: 'Ι', J: 'ϑ', K: 'Κ', L: 'Λ', M: 'Μ', N: 'Ν', O: 'Ο', P: 'Π', Q: 'Θ', R: 'Ρ', S: 'Σ', T: 'Τ', U: 'Υ', V: 'ς', W: 'Ω', X: 'Ξ', Y: 'Ψ', Z: 'Ζ', a: 'α', b: 'β', c: 'χ', d: 'δ', e: 'ε', f: 'φ', g: 'γ', h: 'η', i: 'ι', j: 'ϕ', k: 'κ', l: 'λ', m: 'μ', n: 'ν', o: 'ο', p: 'π', q: 'θ', r: 'ρ', s: 'σ', t: 'τ', u: 'υ', v: 'ϖ', w: 'ω', x: 'ξ', y: 'ψ', z: 'ζ', '\'': '∋', '@': '≅', '\\': '∴', '^': '⊥', '`': '‾', '~': '∼' };
  const SYM_HI = { 0xa3: '≤', 0xa5: '∞', 0xb0: '°', 0xb1: '±', 0xb3: '≥', 0xb4: '×', 0xb5: '∝', 0xb6: '∂', 0xb7: '•', 0xb8: '÷', 0xb9: '≠', 0xba: '≡', 0xbb: '≈', 0xc5: '⊕', 0xc6: '∅', 0xc7: '∩', 0xc8: '∪', 0xce: '∈', 0xd1: '∇', 0xd5: '∏', 0xd6: '√', 0xd7: '⋅', 0xd8: '¬', 0xd9: '∧', 0xda: '∨', 0xe5: '∑', 0xf2: '∫' };
  function symbolText(bytes) { let s = ''; for (const c of bytes) s += c < 0x80 ? SYM[String.fromCharCode(c)] || String.fromCharCode(c) : SYM_HI[c] || ''; return s; }

  /* ---------- parse ---------- */
  function parseObjects(b, pos, warn) {
    const objs = [];
    if (b[pos] !== 0xbf) return { objs, ok: false, end: pos };
    const count = u32(b, pos + 1);
    pos += 5;
    for (let i = 0; i < count && pos < b.length; i++) {
      const t = u32(b, pos);
      if (t === 0x80) {
        const size = u32(b, pos + 0x17c);
        if (pos + 0x180 + size > b.length) { warn.add('일부 그림'); return { objs, ok: false, end: pos }; }
        objs.push({ kind: 'pic', w: u32(b, pos + 0x30), h: u32(b, pos + 0x34), path: cstr(b, pos + 0x68, 260), data: b.subarray(pos + 0x180, pos + 0x180 + size), raw: b.subarray(pos, pos + 0x180 + size) });
        pos += 0x180 + size;
      } else {
        objs.push({ kind: 'char', flags: t, pt: u32(b, pos + 4), font: cstr(b, pos + 8, 32), size: u32(b, pos + 0x28), raw: b.subarray(pos, pos + 0x64) });
        pos += 0x64;
      }
    }
    return { objs, ok: true, end: pos };
  }
  // a per-line table: 0xBF then n records of `size` bytes whose first u32 is small, followed by another 0xBF
  function findLineTable(b, from, n, size, check) {
    for (let p = from; p < b.length; p++) {
      if (b[p] !== 0xbf) continue;
      const e = p + 1 + n * size;
      if (e > b.length || (e < b.length && b[e] !== 0xbf)) continue;
      let ok = true;
      for (let k = 0; k < n && ok; k++) ok = check(b, p + 1 + k * size);
      if (ok) return p;
    }
    return -1;
  }

  /* settings between the per-line shapes and the per-line identifier numbers:
     paragraph shapes (72 B), two settings lists (184 B, 68 B), table rows (80 B), table cells (80 B), one more list (86 B), styles (192 B).
     Each list is 0xBF, a count, then the records; record 0 of the row and cell lists is an empty placeholder. */
  const TAIL_SIZES = [72, 184, 68, 80, 80, 86, 192];
  function parseTailA(b, from, to) {
    let p = from;
    const secs = [];
    for (const sz of TAIL_SIZES) {
      if (p + 5 > to || b[p] !== 0xbf) return null;
      const n = u32(b, p + 1);
      if (n > 100000 || p + 5 + n * sz > to) return null;
      const recs = [];
      for (let k = 0; k < n; k++) recs.push(b.slice(p + 5 + k * sz, p + 5 + (k + 1) * sz));
      secs.push(recs);
      p += 5 + n * sz;
    }
    if (p !== to) return null;
    return { pshapes: secs[0], s1: secs[1], s2: secs[2], rows: secs[3], cells: secs[4], s5: secs[5], styles: secs[6] };
  }
  // column boundaries (twips) of a table read from a file: every cell's x and x + width
  function tableGrid(it) {
    const xs = new Set();
    it.rows.forEach((r) => r.cells.forEach((c) => { if (c.rec) { xs.add(c.rec[4]); xs.add(c.rec[4] + c.rec[5]); } }));
    const g = Array.from(xs).sort((a, b) => a - b);
    return g.filter((x, i) => i === 0 || x - g[i - 1] > 2); // boundaries a few twips apart are one
  }
  const spanIn = (grid, x, w) => Math.max(1, grid.filter((g) => g > x && g <= x + w + 2).length);
  const i32s = (rec) => { const a = []; for (let i = 0; i + 4 <= rec.length; i += 4) a.push(u32(rec, i) | 0); return a; };

  async function read(data, o) {
    o = o || {};
    const b = data instanceof Uint8Array ? data : new Uint8Array(data);
    if (cp949(b.subarray(0, MAGIC.length)) !== MAGIC) throw new Error('지식재산처 전자문서(.HLT) 파일이 아니거나 지원하지 않는 버전입니다.');
    const meta = { form: cstr(b, 0x24, 0x70), office: cstr(b, 0x96, 0x39), formDate: cstr(b, 0xcf, 0x20) };
    const size = u32(b, b.length - 4), crc = u32(b, b.length - 8);
    const body = await inflateRaw(b.subarray(0x108, b.length - 8), size, crc);
    const warn = new Set();
    const mpos = indexOf(body, ascii(MARK), 0);
    if (mpos < 0) throw new Error('HLT 본문을 찾지 못했습니다.');
    let tpos = lastIndexOf(body, [0xff, 0xff, 0xff, 0xff], mpos);
    tpos = tpos < 0 ? 0 : tpos + 4;
    while (tpos < mpos && body[tpos] === 0) tpos++;
    const text = body.subarray(tpos, mpos);
    // lines (each ends with CR LF)
    const lines = [];
    for (let s = 0, i = 0; i < text.length; i++) {
      if (text[i] === 0x0d && text[i + 1] === 0x0a) { lines.push(text.subarray(s, i)); s = i + 2; i++; }
      else if (i === text.length - 1) lines.push(text.subarray(s, i + 1));
    }
    const nL = lines.length;
    // per-line object numbers
    let pos = mpos + MARK.length;
    const attrs = [], attrRaw = [];
    let attrOK = true;
    for (let li = 0; li < nL; li++) {
      if (pos + 4 > body.length) { attrOK = false; break; }
      const n = u32(body, pos);
      if (n > 100000 || pos + 4 + n * 4 > body.length) { attrOK = false; break; }
      const a = new Uint32Array(n);
      for (let k = 0; k < n; k++) a[k] = u32(body, pos + 4 + k * 4);
      attrs.push(a);
      attrRaw.push(body.subarray(pos, pos + 4 + n * 4));
      pos += 4 + n * 4;
    }
    let objs = [], objEnd = -1;
    if (attrOK) {
      let q = pos; while (q < body.length && body[q] !== 0xbf && q - pos < 64) q++;
      const r = parseObjects(body, q, warn);
      objs = r.objs;
      if (r.ok) objEnd = r.end;
    } else warn.add('글자 모양');
    // per-line paragraph shapes (12 bytes) and per-line identifier numbers (8 bytes)
    let shapeAt = -1, idAt = -1, pshapes = [];
    if (objEnd > 0 && body[objEnd] === 0xbf) {
      const e = objEnd + 1 + nL * 12;
      if (e < body.length && body[e] === 0xbf) shapeAt = objEnd;
    }
    const lineShape = [], lineCell = [];
    if (shapeAt > 0) {
      for (let k = 0; k < nL; k++) { lineShape.push(u32(body, shapeAt + 1 + k * 12)); lineCell.push(u32(body, shapeAt + 1 + k * 12 + 4)); }
      // paragraph shape list: 0xBF, count, count × 72 bytes
      const ps = shapeAt + 1 + nL * 12;
      const cnt = u32(body, ps + 1);
      if (cnt > 0 && cnt < 200) for (let k = 0; k < cnt; k++) { const q = ps + 5 + k * 72; pshapes.push({ indent: u32(body, q + 8), flags: u32(body, q + 12), spacing: u32(body, q + 40) }); }
      idAt = findLineTable(body, ps, nL, 8, (bb, q) => u32(bb, q) === 0 && u32(bb, q + 4) < 100000);
    }
    const lineId = [];
    if (idAt > 0) for (let k = 0; k < nL; k++) lineId.push(u32(body, idAt + 1 + k * 8));
    const tA = shapeAt > 0 && idAt > 0 ? parseTailA(body, shapeAt + 1 + nL * 12, idAt) : null;
    // build items: paragraphs (lines up to one ending with 0x15), page-break lines and tables
    // (a table cell is one or more lines ending with 0x13; a line holding only 0x12 ends a row)
    const items = [];
    let curLines = [];
    const isTableLine = (li) => { const L = lines[li]; return (lineCell[li] || 0) > 0 || L[L.length - 1] === 0x13 || (L.length === 1 && L[0] === 0x12); };
    for (let li = 0; li < nL; li++) {
      const L = lines[li];
      if (L.length === 1 && L[0] === 0x0c) { if (curLines.length) { items.push({ kind: 'p', lines: curLines }); curLines = []; } items.push({ kind: 'pb', lines: [li] }); continue; }
      if (isTableLine(li)) {
        if (curLines.length && !curLines.every(isTableLine)) { items.push({ kind: 'p', lines: curLines }); curLines = []; }
        let t = items[items.length - 1];
        if (!(t && t.kind === 't' && t.lines[t.lines.length - 1] === li - 1)) { t = { kind: 't', lines: [] }; items.push(t); }
        t.lines.push(li);
        continue;
      }
      curLines.push(li);
      if (L[L.length - 1] === 0x15) { items.push({ kind: 'p', lines: curLines }); curLines = []; }
    }
    if (curLines.length) items.push({ kind: 'p', lines: curLines });
    const runsOf = (lineList) => {
      const runs = [];
      for (const li of lineList) {
        const L = lines[li], A = attrs[li];
        const perByte = A && A.length === L.length;
        const lineObj = A && !perByte && A.length ? A[0] : 0;
        for (let i = 0; i < L.length;) {
          const c = L[i];
          const id = perByte ? A[i] : lineObj;
          if (c === 0x15 || c === 0x0c || (c < 0x20 && c !== 0x09)) { i++; continue; }
          const ob = objs[id];
          if (ob && ob.kind === 'pic') {
            const last = runs[runs.length - 1];
            if (!(last && last.pic === id)) runs.push({ pic: id });
            i += c >= 0x81 && i + 1 < L.length ? 2 : 1;
            continue;
          }
          const w = c >= 0x81 && i + 1 < L.length ? 2 : 1;
          const sym = !!(ob && ob.kind === 'char' && /symbol/i.test(ob.font));
          const fl = ob && ob.kind === 'char' ? ob.flags & F_MASK : 0;
          const last = runs[runs.length - 1];
          if (last && last.bytes && last.sym === sym && last.fl === fl) last.bytes.push(...L.subarray(i, i + w));
          else runs.push({ bytes: Array.from(L.subarray(i, i + w)), sym, fl });
          i += w;
        }
      }
      return runs;
    };
    const runText = (r) => (r.pic != null ? '\uFFFC' + r.pic : r.sym ? symbolText(r.bytes) : cp949(Uint8Array.from(r.bytes)));
    const sigOf = (runs) => runs.map(runText).join('');
    const fsigOf = (runs) => fmtSig(runs.map((r) => [runText(r), r.pic != null ? 0 : r.fl || 0]));
    let tablesOK = !!tA;
    for (const it of items) {
      if (it.kind === 'p') {
        it.runs = runsOf(it.lines);
        it.shape = lineShape.length ? lineShape[it.lines[0]] : 5;
        it.sig = sigOf(it.runs);
        it.fsig = fsigOf(it.runs);
      } else if (it.kind === 't') {
        // rows → cells → paragraphs
        it.rows = [];
        let row = { cells: [] }, cell = { lines: [] };
        for (const li of it.lines) {
          const L = lines[li];
          if (L.length === 1 && L[0] === 0x12) { row.end = li; it.rows.push(row); row = { cells: [] }; continue; }
          cell.lines.push(li);
          if (L[L.length - 1] === 0x13) { row.cells.push(cell); cell = { lines: [] }; }
        }
        if (cell.lines.length) row.cells.push(cell);
        if (row.cells.length) it.rows.push(row);
        for (const r of it.rows) for (const c of r.cells) {
          c.no = lineCell[c.lines[0]] || 0;
          c.rec = tA && tA.cells[c.no] ? i32s(tA.cells[c.no]) : null;
          if (!c.rec) tablesOK = false;
          const paras = [];
          let cur = [];
          c.lines.forEach((li) => { cur.push(li); const L = lines[li]; if (L[L.length - 1] === 0x15) { paras.push(cur); cur = []; } });
          if (cur.length) paras.push(cur);
          c.paras = paras.map((pl) => runsOf(pl));
          c.text = c.paras.map(sigOf).join('\n');
          c.fsig = c.paras.map(fsigOf).join('\n');
          const A = attrs[c.lines[0]];
          c.char = A && A.length ? A[0] : 0;
          c.shape = lineShape.length ? lineShape[c.lines[0]] : 0;
          c.covered = !!(c.rec && c.rec[16] & 0x10); // a cell under a vertically merged cell: an empty line, kept in the row
        }
        if (it.rows.length) {
          const rn = it.rows[0].cells[0] && it.rows[0].cells[0].rec ? it.rows[0].cells[0].rec[1] : 0;
          it.rowRecs = it.rows.map((r) => { const c0 = r.cells[0]; const no = c0 && c0.rec ? c0.rec[1] : 0; return tA && tA.rows[no] ? i32s(tA.rows[no]) : null; });
          if (!rn || it.rowRecs.some((x) => !x)) tablesOK = false;
        }
        for (const r of it.rows) { r.hidden = r.cells.filter((c) => c.covered); r.cells = r.cells.filter((c) => !c.covered); }
        it.sig = it.rows.map((r) => r.cells.map((c) => c.text).join('\t')).join('\n');
      }
    }
    // tables that follow each other with nothing between are one run of lines: split where a row has no previous row
    for (let k = items.length - 1; k >= 0; k--) {
      const it = items[k];
      if (it.kind !== 't' || !it.rowRecs || it.rows.length < 2) continue;
      const starts = it.rows.map((r, i) => i).filter((i) => i > 0 && it.rowRecs[i] && it.rowRecs[i][6] === -1);
      if (!starts.length) continue;
      const parts = [];
      [0].concat(starts).forEach((a, j, arr) => {
        const z = j + 1 < arr.length ? arr[j + 1] : it.rows.length;
        const rows = it.rows.slice(a, z), rowRecs = it.rowRecs.slice(a, z);
        const lns = [];
        rows.forEach((r) => { r.cells.concat(r.hidden || []).forEach((c) => lns.push(...c.lines)); if (r.end != null) lns.push(r.end); });
        lns.sort((a, b) => a - b);
        parts.push({ kind: 't', lines: lns, rows, rowRecs, sig: rows.map((r) => r.cells.map((c) => c.text).join('\t')).join('\n') });
      });
      items.splice(k, 1, ...parts);
    }
    // images → PNG
    const urls = {};
    const allRuns = [];
    for (const it of items) { if (it.runs) allRuns.push(...it.runs); if (it.rows) it.rows.forEach((r) => r.cells.forEach((c) => c.paras.forEach((p) => allRuns.push(...p)))); }
    for (const r of allRuns) {
      if (r.pic == null || urls[r.pic] !== undefined) continue;
      const ob = objs[r.pic];
      try {
        const png = await toPNG(ob.data);
        const url = o.registerImage ? o.registerImage(png.bytes, 'image/png') : URL.createObjectURL(new Blob([png.bytes], { type: 'image/png' }));
        let w = ob.w || png.w, h = ob.h || png.h;
        const maxW = (210 - 45) * MM;
        if (w > maxW) { h = (h * maxW) / w; w = maxW; }
        urls[r.pic] = { url, w: Math.round(w), h: Math.round(h) };
      } catch (e) {
        console.warn('HLT image', e);
        urls[r.pic] = null;
        warn.add('일부 그림(지원하지 않는 그림 형식)');
      }
    }
    // HTML (paragraphs keep a link to their source so unchanged ones are written back byte for byte)
    let html = '';
    let title = '';
    let prevSig = '';
    const runsHTML = (runs) => {
      let inner = '';
      for (const r of runs) {
        if (r.pic != null) { const u = urls[r.pic]; inner += u ? `<img src="${u.url}" data-hlt-obj="${r.pic}" style="width:${u.w}px;height:${u.h}px">` : '[그림]'; }
        else { const tg = fmtTags(r.fl || 0); inner += tg.map((x) => `<${x}>`).join('') + esc(r.sym ? symbolText(r.bytes) : cp949(Uint8Array.from(r.bytes))).replace(/\t/g, '&emsp;') + tg.reverse().map((x) => `</${x}>`).join(''); }
      }
      return inner;
    };
    const TW = 15; // twips per CSS pixel
    items.forEach((it, k) => {
      if (it.kind === 'pb') { html += `<div class="ol-pagebreak" contenteditable="false" data-hlt-p="${k}"></div>`; return; }
      if (it.kind === 't') {
        // column grid from every cell's x and x + width; a cell covering several grid columns is merged across them
        const grid = tableGrid(it);
        const widths = grid.slice(1).map((x, i) => Math.max(10, Math.round((x - grid[i]) / TW)));
        const total = widths.reduce((a, b) => a + b, 0);
        let t = `<table data-hlt-t="${k}" style="border-collapse:collapse;width:${total}px;margin:2pt auto"><colgroup>${widths.map((w) => `<col style="width:${w}px">`).join('')}</colgroup><tbody>`;
        for (const r of it.rows) {
          t += '<tr>';
          r.cells.forEach((c, ci) => {
            const span = c.rec ? spanIn(grid, c.rec[4], c.rec[5]) : 1;
            const rspan = c.rec && c.rec[17] > 1 ? c.rec[17] : 1;
            const ob = objs[c.char];
            const pt = ob && ob.kind === 'char' && ob.pt >= 6 && ob.pt <= 40 ? ob.pt : 10;
            const ps = pshapes[c.shape];
            const al = ps ? (ps.flags & 1 ? 'center' : ps.flags & 0x400 ? 'left' : 'justify') : 'center';
            const w = c.rec ? Math.max(20, Math.round(c.rec[5] / TW)) : widths[ci] || 120;
            t += `<td${span > 1 ? ` colspan="${span}"` : ''}${rspan > 1 ? ` rowspan="${rspan}"` : ''} style="border:1px solid #000000;width:${w}px;vertical-align:middle">${c.paras.map((p) => `<p style="text-align:${al};font-size:${pt}pt">${runsHTML(p) || '<br>'}</p>`).join('')}</td>`;
          });
          t += '</tr>';
        }
        html += t + '</tbody></table>';
        return;
      }
      let inner = '';
      let onlyPic = it.runs.length > 0;
      for (const r of it.runs) {
        if (r.pic != null) {
          const u = urls[r.pic];
          inner += u ? `<img src="${u.url}" data-hlt-obj="${r.pic}" style="width:${u.w}px;height:${u.h}px">` : '<span style="display:inline-block;padding:20px 30px;border:1px dashed #9aa3af;color:#9aa3af;font-size:9pt">그림</span>';
        } else {
          const t = r.sym ? symbolText(r.bytes) : cp949(Uint8Array.from(r.bytes));
          if (t.trim()) onlyPic = false;
          const tg = fmtTags(r.fl || 0);
          inner += tg.map((x) => `<${x}>`).join('') + esc(t).replace(/\t/g, '&emsp;') + tg.reverse().map((x) => `</${x}>`).join('');
        }
      }
      const ps = pshapes[it.shape] || null;
      const st = [];
      if (onlyPic && it.runs.some((r) => r.pic != null)) st.push('text-align:center');
      else if (ps) {
        if (ps.flags & 1) st.push('text-align:center');
        else if (ps.flags & 0x800) st.push('text-align:justify');
        if (ps.indent) st.push(`text-indent:${Math.round(ps.indent / 200 * 100) / 100}em`);
      }
      if (!title && /^【발명(?:\(고안\))?의 명칭】$/.test(prevSig.trim())) title = it.sig.trim();
      prevSig = it.sig;
      html += `<p data-hlt-p="${k}"${st.length ? ` style="${st.join(';')}"` : ''}>${inner || '<br>'}</p>`;
    });
    if (!html) html = '<p><br></p>';
    const src = (objEnd > 0 && shapeAt > 0 && idAt > 0) ? {
      header: b.slice(0, 0x108), pre: body.slice(0, tpos), lines, attrRaw, attrs, lineShape, lineCell, lineShapeRaw: Array.from({ length: nL }, (_, k) => body.slice(shapeAt + 1 + k * 12, shapeAt + 13 + k * 12)), items, objs, tA, tablesOK,
      tailA: body.slice(shapeAt + 1 + nL * 12, idAt), tailB: body.slice(idAt + 1 + nL * 8),
      treeNames: items.filter((it) => it.kind === 'p' && /^【[^】]+】$/.test(it.sig)).map((it) => it.sig),
    } : null;
    if (!src) warn.add('HLT 저장에 필요한 일부 구조');
    else if (items.some((x) => x.kind === 't') && !tablesOK) warn.add('표 구조 일부(저장하면 표가 글로 바뀔 수 있음)');
    return {
      html, title, meta, warn: Array.from(warn), src,
      def: { font: '바탕', size: 12, lh: 1.6, after: 0 },
      // 특허법 시행규칙 명세서 서식: 상단 40mm, 좌단 25mm, 하단·우단 20mm, A4
      page: { size: 'A4', w: 210 * MM, h: 297 * MM, mt: 40 * MM, mb: 20 * MM, ml: 25 * MM, mr: 20 * MM, hd: 15 * MM, fd: 10 * MM, landscape: false },
      pageNum: { pos: 'bottom', align: 'center', fmt: 'n' },
      stats: { lines: nL, paras: items.filter((x) => x.kind === 'p').length, tables: items.filter((x) => x.kind === 't').length, objects: objs.length, pictures: Object.keys(urls).length },
    };
  }

  /* ====================== writing ====================== */
  // CP949 encoder (built once from the browser's decoder)
  let ENC = null;
  function encoder() {
    if (ENC) return ENC;
    ENC = new Map();
    const d = new TextDecoder('euc-kr');
    const pair = new Uint8Array(2);
    for (let a = 0x81; a <= 0xfe; a++) for (let t = 0x41; t <= 0xfe; t++) {
      pair[0] = a; pair[1] = t;
      const c = d.decode(pair);
      if (c.length === 1 && c !== '\uFFFD' && !ENC.has(c)) ENC.set(c, [a, t]);
    }
    return ENC;
  }
  function encChar(ch, bad) {
    const c = ch.codePointAt(0);
    if (c < 0x80) return [c];
    const e = encoder().get(ch);
    if (e) return e;
    const alt = { '\u00a0': [0x20], '\u2002': [0x20], '\u2003': [0x20, 0x20], '\u2009': [0x20], '\u200b': [], '\u2011': [0x2d], '\u2012': [0x2d], '\u2013': [0x2d], '\u2014': [0xa1, 0xaa], '\u2212': [0xa3, 0xad], '\u2018': [0xa1, 0xae], '\u2019': [0xa1, 0xaf], '\u201c': [0xa1, 0xb0], '\u201d': [0xa1, 0xb1], '\ufeff': [] }[ch];
    if (alt) return alt;
    bad.add(ch);
    return [0x3f];
  }
  const CRC_T = (() => { const t = new Uint32Array(256); for (let n = 0; n < 256; n++) { let c = n; for (let k = 0; k < 8; k++) c = c & 1 ? 0xedb88320 ^ (c >>> 1) : c >>> 1; t[n] = c >>> 0; } return t; })();
  function crc32(b) { let c = 0xffffffff; for (let i = 0; i < b.length; i++) c = CRC_T[(c ^ b[i]) & 0xff] ^ (c >>> 8); return (c ^ 0xffffffff) >>> 0; }
  /* 통합명세서작성기는 압축을 풀 때 4KB 창만 기억해서, 그보다 먼 곳을 되짚는 압축(브라우저 기본 32KB 창)은
     글자가 엉뚱하게 바뀐다. 그래서 NK-Editor가 쓰는 것과 같은 4KB 창(zlib windowBits 12)으로만 압축한다. */
  const WBITS = 12;
  function deflateRaw(b) {
    if (!window.pako || !window.pako.deflateRaw) throw new Error('HLT 압축 라이브러리(pako)를 불러오지 못했습니다');
    return window.pako.deflateRaw(b, { level: 6, windowBits: WBITS, memLevel: 8 });
  }
  class Buf {
    constructor() { this.parts = []; this.len = 0; }
    bytes(a) { const u = a instanceof Uint8Array ? a : Uint8Array.from(a); this.parts.push(u); this.len += u.length; return this; }
    u32(v) { const u = new Uint8Array(4); new DataView(u.buffer).setUint32(0, v >>> 0, true); return this.bytes(u); }
    out() { const o = new Uint8Array(this.len); let p = 0; for (const u of this.parts) { o.set(u, p); p += u.length; } return o; }
  }
  // uncompressed TIFF laid out like NK-Editor's own: 1-bit 300 dpi (WhiteIsZero) when the picture is black and white, else 24-bit RGB 96 dpi
  function encodeTIFF(rgba, w, h) {
    let bw = true;
    for (let i = 0; i < rgba.length && bw; i += 4) { const r = rgba[i], g = rgba[i + 1], bl = rgba[i + 2], a = rgba[i + 3]; if (a > 16 && !((r < 40 && g < 40 && bl < 40) || (r > 215 && g > 215 && bl > 215))) bw = false; }
    const spp = bw ? 1 : 3, bps = bw ? 1 : 8;
    const rowBytes = bw ? Math.ceil(w / 8) : w * 3;
    const img = new Uint8Array(rowBytes * h);
    for (let y = 0; y < h; y++) for (let x = 0; x < w; x++) {
      const q = (y * w + x) * 4, a = rgba[q + 3] / 255;
      const r = Math.round(rgba[q] * a + 255 * (1 - a)), g = Math.round(rgba[q + 1] * a + 255 * (1 - a)), bl = Math.round(rgba[q + 2] * a + 255 * (1 - a));
      if (bw) { if (r + g + bl <= 382) img[y * rowBytes + (x >> 3)] |= 0x80 >> (x & 7); }
      else { const o = y * rowBytes + x * 3; img[o] = r; img[o + 1] = g; img[o + 2] = bl; }
    }
    const dpi = bw ? 300 : 96;
    const tags = [[254, 4, 1, 2], [256, 4, 1, w], [257, 4, 1, h], [258, 3, spp, bps], [259, 3, 1, 1], [262, 3, 1, bw ? 0 : 2], [266, 3, 1, 1], [273, 4, 1, 0], [274, 3, 1, 1], [277, 3, 1, spp], [278, 4, 1, h], [279, 4, 1, img.length], [282, 5, 1, 0], [283, 5, 1, 0]]
      .concat(bw ? [] : [[284, 3, 1, 1]], [[296, 3, 1, 2], [297, 3, 2, 0]]);
    const ifdSize = 2 + tags.length * 12 + 4;
    const extra = 6 + 16; // bits-per-sample triplet + two rationals
    const dataOff = 8 + ifdSize + extra;
    const out = new Uint8Array(dataOff + img.length);
    const dv = new DataView(out.buffer);
    out[0] = 0x49; out[1] = 0x49; dv.setUint16(2, 42, true); dv.setUint32(4, 8, true);
    dv.setUint16(8, tags.length, true);
    let ex = 8 + ifdSize;
    const bpsAt = ex, resAt = ex + 6;
    if (!bw) { dv.setUint16(bpsAt, 8, true); dv.setUint16(bpsAt + 2, 8, true); dv.setUint16(bpsAt + 4, 8, true); }
    dv.setUint32(resAt, dpi, true); dv.setUint32(resAt + 4, 1, true); dv.setUint32(resAt + 8, dpi, true); dv.setUint32(resAt + 12, 1, true);
    tags.forEach(([tag, typ, cnt, val], i) => {
      const p = 10 + i * 12;
      dv.setUint16(p, tag, true); dv.setUint16(p + 2, typ, true); dv.setUint32(p + 4, cnt, true);
      if (tag === 273) dv.setUint32(p + 8, dataOff, true);
      else if (tag === 258 && cnt === 3) dv.setUint32(p + 8, bpsAt, true);
      else if (tag === 282) dv.setUint32(p + 8, resAt, true);
      else if (tag === 283) dv.setUint32(p + 8, resAt + 8, true);
      else if (tag === 297) { dv.setUint16(p + 8, 0, true); dv.setUint16(p + 10, 1, true); }
      else if (typ === 3) dv.setUint16(p + 8, val, true);
      else dv.setUint32(p + 8, val, true);
    });
    out.set(img, dataOff);
    return out;
  }
  async function imageToTIFF(url) {
    const blob = await (await fetch(url)).blob();
    const bmp = await createImageBitmap(blob);
    const c = document.createElement('canvas'); c.width = bmp.width; c.height = bmp.height;
    const g = c.getContext('2d'); g.drawImage(bmp, 0, 0);
    return encodeTIFF(g.getImageData(0, 0, c.width, c.height).data, c.width, c.height);
  }
  function picRecord(tmpl, data, w, h, path) {
    const rec = new Uint8Array(0x180);
    if (tmpl) rec.set(tmpl.subarray(0, 0x180));
    else { rec[0] = 0x80; rec[0x28] = 3; rec[0x40] = rec[0x41] = rec[0x42] = 0xff; rec[0x50] = 1; rec[0x64] = 1; }
    const dv = new DataView(rec.buffer);
    dv.setUint32(0x30, w, true); dv.setUint32(0x34, h, true);
    dv.setUint32(0x16c, Math.round((h * 13) / 15), true); dv.setUint32(0x170, Math.round((w * 13) / 15), true);
    dv.setUint32(0x17c, data.length, true);
    if (path) { rec.fill(0, 0x68, 0x68 + 260); const pb = ascii(path); rec.set(pb.subarray(0, 259), 0x68); }
    const out = new Uint8Array(0x180 + data.length);
    out.set(rec); out.set(data, 0x180);
    return out;
  }

  /* collect the editor's paragraphs as runs */
  const TOP = new Set(['【발명의 설명】', '【발명(고안)의 설명】', '【청구범위】', '【요약서】', '【도면】']);
  function collect(root, warn) {
    const items = [];
    const fmtOf = (n, base) => {
      const f = Object.assign({}, base);
      if (n.nodeType !== 1) return f;
      const t = n.tagName;
      if (t === 'B' || t === 'STRONG') f.b = 1;
      if (t === 'I' || t === 'EM') f.i = 1;
      if (t === 'U' || t === 'INS') f.u = 1;
      if (t === 'SUP') f.sup = 1;
      if (t === 'SUB') f.sub = 1;
      const st = n.style;
      if (st) {
        if (st.fontWeight && (st.fontWeight === 'bold' || +st.fontWeight >= 600)) f.b = 1;
        if (st.fontStyle === 'italic') f.i = 1;
        if (/underline/.test(st.textDecoration || st.textDecorationLine || '')) f.u = 1;
        if (st.verticalAlign === 'super') f.sup = 1;
        if (st.verticalAlign === 'sub') f.sub = 1;
      }
      return f;
    };
    const para = (el) => {
      const runs = [];
      const walk = (n, f) => {
        if (n.nodeType === 3) { const t = n.nodeValue.replace(/\u00a0/g, ' ').replace(/[\r\n]+/g, ''); if (t) runs.push({ text: t, f }); return; }
        if (n.nodeType !== 1) return;
        if (n.tagName === 'IMG') { runs.push({ img: n }); return; }
        if (n.tagName === 'BR') { runs.push({ br: true }); return; }
        if (n.classList && n.classList.contains('ol-pagebreak')) return;
        const g = fmtOf(n, f);
        n.childNodes.forEach((c) => walk(c, g));
      };
      el.childNodes.forEach((c) => walk(c, {}));
      // a <br> inside a paragraph ends that paragraph (HLT has no line break inside a paragraph)
      let cur = [];
      const out = [];
      runs.forEach((r) => { if (r.br) { out.push(cur); cur = []; } else cur.push(r); });
      out.push(cur);
      while (out.length > 1 && !out[out.length - 1].length) out.pop();
      return out;
    };
    // a table NK-Editor can hold: every row has the same number of cells and nothing is merged
    const tableOK = (tb) => {
      const rows = Array.from(tb.rows);
      if (!rows.length || tb.querySelector('table')) return false;
      return !!layout(tb);
    };
    // place every cell on the column grid, rows below a vertically merged cell leave its columns to it
    const layout = (tb) => {
      const rows = Array.from(tb.rows);
      const n = Array.from(rows[0].cells).reduce((a, td) => a + (td.colSpan || 1), 0);
      const busy = rows.map(() => new Array(n).fill(null));
      const out = rows.map(() => ({ cells: [], covered: [] }));
      for (let r = 0; r < rows.length; r++) {
        let g = 0;
        for (const td of rows[r].cells) {
          while (g < n && busy[r][g]) g++;
          const span = td.colSpan || 1, rs = Math.min(td.rowSpan || 1, rows.length - r);
          if (g + span > n) return null;
          const ref = { td, gc: g, span, rspan: rs };
          for (let k = 0; k < rs; k++) for (let j = 0; j < span; j++) { if (busy[r + k][g + j]) return null; busy[r + k][g + j] = ref; }
          out[r].cells.push(ref);
          for (let k = 1; k < rs; k++) out[r + k].covered.push({ gc: g, span, by: ref });
          g += span;
        }
        if (busy[r].some((x) => !x)) return null;
      }
      return out;
    };
    const cellParas = (td) => {
      const out = [];
      const blocks = Array.from(td.children).filter((c) => /^(P|DIV|H[1-6]|LI|PRE|BLOCKQUOTE)$/.test(c.tagName));
      if (blocks.length && blocks.length === td.children.length) blocks.forEach((bk) => out.push(...para(bk)));
      else out.push(...para(td));
      while (out.length > 1 && !out[out.length - 1].length) out.pop();
      return out;
    };
    const cellAlign = (td) => {
      const p = td.querySelector('p,div,h1,h2,h3,h4,h5,h6') || td;
      const a = (p.style && p.style.textAlign) || (td.style && td.style.textAlign) || '';
      return a === 'center' ? 'center' : '';
    };
    const visit = (el) => {
      for (const n of el.children) {
        if (n.classList.contains('ol-pagebreak')) { items.push({ kind: 'pb', src: n.getAttribute('data-hlt-p') }); continue; }
        const t = n.tagName;
        if (/^(P|H[1-6]|LI|PRE|BLOCKQUOTE)$/.test(t) && !n.querySelector('p,h1,h2,h3,h4,h5,h6,li,table,div.ol-pagebreak')) {
          const parts = para(n);
          parts.forEach((runs, i) => items.push({ kind: 'p', runs, src: i === 0 && parts.length === 1 ? n.getAttribute('data-hlt-p') : null }));
        } else if (t === 'TABLE' && tableOK(n)) {
          const lay = layout(n);
          const rows = lay.map((r) => {
            const cells = r.cells.map((c) => { const td = c.td; c.cell = { paras: cellParas(td), align: cellAlign(td), span: c.span, rspan: c.rspan, gc: c.gc, px: /(px|%)$/.test(td.style.width || '') ? parseFloat(td.style.width) || 0 : 0 }; return c.cell; });
            cells.covered = r.covered;
            return cells;
          });
          rows.forEach((cells) => { cells.covered = cells.covered.map((cv) => ({ gc: cv.gc, span: cv.span, by: cv.by.cell })); });
          items.push({ kind: 't', rows, src: n.getAttribute('data-hlt-t') });
        } else if (t === 'TABLE') {
          warn.add('칸 배치가 맞지 않는 표(칸을 띄어 쓴 글로 바뀜)');
          n.querySelectorAll('tr').forEach((tr) => {
            const runs = [];
            Array.from(tr.children).forEach((td, i) => { if (i) runs.push({ text: '  ', f: {} }); para(td).forEach((rs, j) => { if (j) runs.push({ text: ' ', f: {} }); runs.push(...rs); }); });
            items.push({ kind: 'p', runs, src: null });
          });
        } else if (t === 'HR') continue;
        else if (n.children.length) visit(n);
        else { const parts = para(n); parts.forEach((runs) => items.push({ kind: 'p', runs, src: null })); }
      }
    };
    visit(root);
    return items;
  }

  const cols = (b) => (b >= 0x81 ? 2 : 1);
  const isWordByte = (c) => (c >= 0x30 && c <= 0x39) || (c >= 0x41 && c <= 0x5a) || (c >= 0x61 && c <= 0x7a);
  // NK-Editor keeps wrapped lines; edited paragraphs are wrapped by width in half-width columns
  function wrap(bytes, attrs, first, rest) {
    const out = [];
    let s = 0;
    while (s < bytes.length) {
      const cap = out.length ? rest : first;
      let c = 0, i = s, brk = -1;
      while (i < bytes.length) {
        const w = bytes[i] >= 0x81 && i + 1 < bytes.length ? 2 : 1;
        if (c + cols(bytes[i]) > cap && bytes[i] !== 0x20 && bytes[i] !== 0x15 && bytes[i] !== 0x13) { brk = i; break; }
        c += cols(bytes[i]); i += w;
      }
      if (brk < 0) { out.push([s, bytes.length]); break; }
      // keep a run of ASCII letters/digits together when it started on this line
      if (isWordByte(bytes[brk]) && brk > s && isWordByte(bytes[brk - 1])) {
        let ws = brk; while (ws > s && isWordByte(bytes[ws - 1])) ws--;
        if (ws > s) brk = ws;
      }
      out.push([s, brk]);
      s = brk;
    }
    return out.map(([a, z]) => ({ bytes: bytes.slice(a, z), attrs: attrs.slice(a, z) }));
  }

  async function write(ed, o) {
    o = o || {};
    const src = ed.hltSrc;
    if (!src) throw new Error('이 문서는 HLT에서 열지 않아 .HLT로 저장할 수 없습니다. 통합명세서작성기에서 만든 .HLT를 열어 고친 뒤 저장해 주세요.');
    const warn = new Set(), bad = new Set();
    const items = collect(ed.body, warn);
    // objects: keep every original object (same numbers), add new pictures at the end
    const objRaw = src.objs.map((x) => x.raw);
    const picTmpl = (src.objs.find((x) => x.kind === 'pic') || {}).raw || null;
    const imgObj = new Map();
    const objFor = async (img) => {
      const id = img.getAttribute('data-hlt-obj');
      const ratio = img.naturalWidth ? img.naturalHeight / img.naturalWidth : 1;
      let w = parseFloat(img.style.width) || parseFloat(img.getAttribute('width')) || img.naturalWidth || 100;
      let h = parseFloat(img.style.height) || parseFloat(img.getAttribute('height')) || w * ratio;
      w = Math.max(1, Math.round(w)); h = Math.max(1, Math.round(h));
      if (id != null && src.objs[+id] && src.objs[+id].kind === 'pic' && img.getAttribute('data-hlt-src') !== 'changed') {
        const ob = src.objs[+id];
        if (Math.abs(ob.w - w) <= 1 && Math.abs(ob.h - h) <= 1) return +id;
        objRaw[+id] = picRecord(ob.raw, ob.data, w, h, null);
        return +id;
      }
      const key = img.src + '|' + w + 'x' + h;
      if (imgObj.has(key)) return imgObj.get(key);
      const tif = await imageToTIFF(img.src);
      const n = objRaw.length;
      objRaw.push(picRecord(picTmpl, tif, w, h, `C:\\OfficeLite\\image${String(n).padStart(5, '0')}.tif`));
      imgObj.set(key, n);
      return n;
    };
    // formatted text: a character shape like the base one with the formatting flags set (NK-Editor makes them the same way)
    const flOf = (f) => (f ? (f.i ? F_I : 0) | (f.b ? F_B : 0) | (f.u ? F_U : 0) | (f.sup ? F_SUP : f.sub ? F_SUB : 0) : 0);
    const charCache = new Map();
    const charFor = (base, fl) => {
      if (!fl) return base;
      const key = base + ':' + fl;
      if (charCache.has(key)) return charCache.get(key);
      const b0 = objRaw[base];
      let id = base;
      if (b0 && u32(b0, 0) !== 0x80) {
        const want = b0.slice(0, 0x64);
        new DataView(want.buffer).setUint32(0, ((u32(b0, 0) & ~F_MASK & ~0x10000) | fl) >>> 0, true);
        id = objRaw.findIndex((r) => r.length === 0x64 && r.every((x, j) => x === want[j]));
        if (id < 0) { id = objRaw.length; objRaw.push(want); }
      }
      charCache.set(key, id);
      return id;
    };
    const outLines = []; // { bytes, attrRec, shape, ident, cell }
    let prevSig = '', claimN = 0, figN = 0;
    // tables: paragraph shapes and the character shape NK-Editor uses for cells (added when the file has none)
    const tA = src.tA && src.tablesOK !== false ? src.tA : null;
    const pshapes = tA ? tA.pshapes.slice() : null;
    const pshapeIdx = (flags, spacing) => {
      let i = pshapes.findIndex((r) => u32(r, 0) === 0 && u32(r, 4) === 0 && u32(r, 8) === 0 && u32(r, 12) === flags && u32(r, 40) === spacing && r.every((x, j) => j === 12 || j === 13 || j === 40 || j === 41 || !x));
      if (i < 0) { const r = new Uint8Array(72); const dv = new DataView(r.buffer); dv.setUint32(12, flags, true); dv.setUint32(40, spacing, true); pshapes.push(r); i = pshapes.length - 1; }
      return i;
    };
    let cellChar = -1;
    const cellCharId = () => {
      if (cellChar >= 0) return cellChar;
      cellChar = src.objs.findIndex((x) => x.kind === 'char' && x.flags === 0 && x.pt === 10 && /바탕/.test(x.font));
      if (cellChar < 0) {
        const base = (src.objs.find((x) => x.kind === 'char' && x.flags === 0) || {}).raw;
        const r = new Uint8Array(0x64);
        if (base) r.set(base.subarray(0, 0x64)); else { r[4] = 12; r.set(ascii('\xb9\xd9\xc5\xc1\xc3\xbc'), 8); r[0x28] = 0x10; r[0x40] = r[0x41] = r[0x42] = 0xff; r[0x50] = 1; }
        new DataView(r.buffer).setUint32(4, 10, true);
        cellChar = objRaw.length; objRaw.push(r);
      }
      return cellChar;
    };
    const rowRecs = [], cellRecs = []; // records 1.. of the row and cell lists, in document order
    // when every table comes back exactly as it was, at the same lines, the original lists are kept byte for byte
    // (NK-Editor leaves deleted rows and cells in them)
    let tablesVerbatim = true;
    const tablesSeen = [];
    const ROW_T = [1, 0, 0, 0, 0, 117, -1, -1, 800, 0, 40, 0, 0, 0, 0, 0, -1, -1, 0, 0];
    const CELL_T = [1, 0, -1, -1, 0, 0, 15, 15, 15, 15, 15, 40, 104, 0, 0, 0, 0, 1, 1, 0];
    const encRuns = (runs, base) => {
      const bytes = [], attrs = [];
      for (const r of runs) {
        if (r.img) { warn.add('표 안의 그림(빠짐)'); continue; }
        const id = charFor(base, flOf(r.f));
        for (const ch of r.text) encChar(ch, bad).forEach((x) => { bytes.push(x); attrs.push(id); });
      }
      return { bytes, attrs };
    };
    const runsText = (runs) => runs.map((r) => (r.img ? '\uFFFC' : r.text)).join('');
    const runsFsig = (runs) => fmtSig(runs.map((r) => (r.img ? ['\uFFFC' + (r.img.getAttribute('data-hlt-obj') || 'new'), 0] : [r.text, flOf(r.f)])));
    async function writeTable(it) {
      const k = it.src != null ? +it.src : -1;
      const orig = src.items[k] && src.items[k].kind === 't' ? src.items[k] : null;
      const nGrid = it.rows[0].reduce((a, c) => a + c.span, 0);
      // column boundaries (twips): the original table's when it has as many grid columns, else NK-Editor's default total width
      let grid = orig ? tableGrid(orig) : null;
      if (!grid || grid.length - 1 !== nGrid) {
        const T = 8544; // NK-Editor's default table width (3 × 2848 twips)
        const plain = it.rows.find((r) => r.length === nGrid && r.every((c) => c.px > 0)); // widths the table states (px or %)
        const px = plain ? plain.map((c) => c.px) : new Array(nGrid).fill(1);
        const sum = px.reduce((a, b) => a + b, 0);
        grid = [0];
        px.forEach((v, i) => grid.push(i === nGrid - 1 ? T : grid[i] + Math.max(300, Math.round((T * v) / sum))));
      }
      const origGrid = orig ? tableGrid(orig) : null;
      let same = !!orig && orig.rows.length === it.rows.length;
      const rowShape = pshapeIdx(0x800, 0x82), centerShape = pshapeIdx(1, 0x82); // same numbers NK-Editor gives them when it adds them
      it.rows.forEach((row, ri) => {
        const oRow = orig && orig.rows[ri] && orig.rows[ri].cells.length === row.length ? orig.rows[ri] : null;
        const rowNo = rowRecs.length + 1;
        const firstCell = cellRecs.length + 1;
        // the row's cells in column order: its own cells and the empty cells under vertically merged cells above
        const entries = row.map((cell, ci) => ({ cell, ci, gc: cell.gc })).concat((row.covered || []).map((cv) => ({ cover: cv, gc: cv.gc }))).sort((a, b) => a.gc - b.gc);
        entries.forEach((en, ei) => {
          const span = en.cell ? en.cell.span : en.cover.span;
          const x = grid[en.gc], w = grid[Math.min(en.gc + span, grid.length - 1)] - x;
          const cellNo = cellRecs.length + 1;
          const startLine = outLines.length;
          let rec;
          if (en.cover) {
            // NK-Editor keeps an empty cell (flag 0x10) under a vertically merged cell
            const oh = oRow && oRow.hidden ? oRow.hidden.find((hc) => hc.rec && Math.abs(hc.rec[4] - x) <= 2) : null;
            if (oh && oh.lines.length === 1 && oh.text === '') {
              if (oh.lines[0] !== startLine) same = false;
              const li = oh.lines[0];
              outLines.push({ bytes: src.lines[li], attrRec: src.attrRaw[li], shape: src.lineShape[li], ident: false, cell: cellNo, origCell: src.lineCell[li] });
              rec = oh.rec.slice();
            } else {
              same = false;
              const by = en.cover.by;
              outLines.push({ bytes: Uint8Array.of(0x13), attrRec: null, attrs: [by._chr != null ? by._chr : cellCharId()], shape: by._shape != null ? by._shape : rowShape, ident: false, cell: cellNo });
              rec = CELL_T.slice(); rec[12] = 0; rec[16] = 0x10; rec[17] = 1; rec[18] = span > 1 ? span : 0;
            }
          } else {
            const cell = en.cell;
            let oc = oRow ? oRow.cells[en.ci] : null;
            if (oc && oc.rec && origGrid && spanIn(origGrid, oc.rec[4], oc.rec[5]) !== cell.span) oc = null;
            const fsig = cell.paras.map(runsFsig).join('\n');
            const chr = oc ? oc.char : cellCharId();
            const shape = oc ? oc.shape : cell.align === 'center' ? centerShape : rowShape;
            cell._chr = chr; cell._shape = shape;
            if (oc && oc.fsig === fsig && !cell.paras.some((rs) => rs.some((r) => r.img))) {
              if (oc.lines[0] !== startLine) same = false;
              oc.lines.forEach((li) => outLines.push({ bytes: src.lines[li], attrRec: src.attrRaw[li], shape: src.lineShape[li], ident: false, cell: cellNo, origCell: src.lineCell[li] }));
            } else {
              same = false;
              // each paragraph in a cell ends with 0x15, the last one with 0x13
              const cap = Math.max(4, Math.floor(w / 100) - 2);
              const paras = cell.paras.length ? cell.paras : [[]];
              paras.forEach((rs, j) => {
                const e = encRuns(rs, chr);
                const pb = e.bytes.concat([j < paras.length - 1 ? 0x15 : 0x13]), pa = e.attrs.concat([chr]);
                wrap(pb, pa, cap, cap).forEach((pt) => outLines.push({ bytes: Uint8Array.from(pt.bytes), attrRec: null, attrs: pt.attrs, shape, ident: false, cell: cellNo }));
              });
            }
            rec = oc && oc.rec ? oc.rec.slice() : CELL_T.slice();
            rec[16] &= ~0x10;
            rec[17] = cell.rspan || 1;
            if (cell.span > 1) rec[18] = cell.span; else if (rec[18] > 1) rec[18] = 1;
          }
          rec[0] = 1; rec[1] = rowNo; rec[2] = ei < entries.length - 1 ? cellNo + 1 : -1; rec[3] = ei > 0 ? cellNo - 1 : -1;
          rec[4] = x; rec[5] = w; rec[13] = startLine; rec[14] = outLines.length - 1;
          cellRecs.push(rec);
        });
        const lastCell = cellRecs.length;
        if (!oRow || oRow.end !== outLines.length) same = false;
        if (oRow && oRow.end != null) outLines.push({ bytes: src.lines[oRow.end], attrRec: src.attrRaw[oRow.end], shape: src.lineShape[oRow.end], ident: false, cell: lastCell, origCell: src.lineCell[oRow.end] });
        else { const chr = oRow ? oRow.cells[0].char : cellCharId(); outLines.push({ bytes: Uint8Array.of(0x12), attrRec: null, attrs: [chr], shape: rowShape, ident: false, cell: lastCell }); }
        const rec = orig && orig.rowRecs && orig.rowRecs[ri] ? orig.rowRecs[ri].slice() : ROW_T.slice();
        rec[0] = 1; rec[2] = firstCell; rec[3] = lastCell;
        rec[6] = ri > 0 ? rowNo - 1 : -1; rec[7] = ri < it.rows.length - 1 ? rowNo + 1 : -1;
        if (!(orig && orig.rowRecs && orig.rowRecs[ri])) { rec[16] = -1; rec[17] = -1; } // NK-Editor leaves these at -1 for rows it has not laid out
        rowRecs.push(rec);
      });
      if (same) tablesSeen.push(k); else tablesVerbatim = false;
    }
    let lastKind = '';
    for (const it of items) {
      const kindNow = it.kind;
      if (it.kind === 't' && lastKind === 't') outLines.push({ bytes: Uint8Array.of(0x15), attrRec: null, attrs: [0], shape: 5, ident: false }); // keep a paragraph between two tables
      lastKind = kindNow;
      if (it.kind === 't') {
        if (tA) { await writeTable(it); prevSig = ''; continue; }
        warn.add('표(이 파일의 표 구조를 읽지 못해 칸을 띄어 쓴 글로 바뀜)');
        it.rows.forEach((row) => { const bytes = [], at = []; row.forEach((c, i) => { if (i) { bytes.push(0x20, 0x20); at.push(0, 0); } c.paras.forEach((rs, j) => { if (j) { bytes.push(0x20); at.push(0); } const e = encRuns(rs, 0); bytes.push(...e.bytes); at.push(...e.attrs); }); }); bytes.push(0x15); at.push(0); wrap(bytes, at, 70, 78).forEach((pt) => outLines.push({ bytes: Uint8Array.from(pt.bytes), attrRec: null, attrs: pt.attrs, shape: 5, ident: false })); });
        continue;
      }
      if (it.kind === 'pb') {
        const k = it.src != null ? +it.src : -1;
        const orig = src.items[k];
        if (orig && orig.kind === 'pb') { const li = orig.lines[0]; outLines.push({ bytes: src.lines[li], attrRec: src.attrRaw[li], shape: src.lineShape[li], ident: false }); }
        else outLines.push({ bytes: Uint8Array.of(0x0c), attrRec: null, attrs: [0], shape: 3, ident: false });
        continue;
      }
      // signature of the current paragraph
      let sig = '';
      for (const r of it.runs) {
        if (r.img) { sig += '\uFFFC' + (r.img.getAttribute('data-hlt-obj') || 'new'); continue; }
        sig += r.text;
      }
      const fsig = runsFsig(it.runs);
      const k = it.src != null ? +it.src : -1;
      const orig = src.items[k];
      const plain = sig.replace(/\uFFFC\w+/g, '');
      const ident = /^【[^】]+】$/.test(plain.trim()) && !/\uFFFC/.test(sig);
      if (orig && orig.kind === 'p' && orig.fsig === fsig) {
        // unchanged: original lines, object numbers and shapes
        let picsOK = true;
        for (const r of it.runs) if (r.img) { const id = await objFor(r.img); if (String(id) !== r.img.getAttribute('data-hlt-obj')) picsOK = false; }
        if (picsOK) {
          orig.lines.forEach((li, j) => outLines.push({ bytes: src.lines[li], attrRec: src.attrRaw[li], shape: src.lineShape[li], ident: ident && j === 0, name: plain.trim() }));
          prevSig = plain; continue;
        }
      }
      // changed or new paragraph: encode
      const bytes = [], attrs = [];
      for (const r of it.runs) {
        if (r.img) { const id = await objFor(r.img); bytes.push(0x5f); attrs.push(id); continue; }
        const id = charFor(0, flOf(r.f));
        for (const ch of r.text) { const e = encChar(ch, bad); e.forEach((x) => { bytes.push(x); attrs.push(id); }); }
      }
      bytes.push(0x15); attrs.push(0);
      const name = plain.trim();
      let shape = 5;
      if (ident) {
        const m = /^【(청구항|도)\s*(\d+)】$/.exec(name);
        if (TOP.has(name)) shape = 3;
        else if (/^【표\s*\d+】$/.test(name)) shape = 4;
        else if (m && +m[2] >= 2) shape = 7;
        else shape = 9;
      } else if (/^【발명(?:\(고안\))?의 명칭】$/.test(prevSig.trim())) shape = 10;
      if (orig && orig.kind === 'p' && orig.shape != null && !ident && shape === 5) shape = orig.shape;
      prevSig = plain;
      const indented = shape === 5 || shape === 10;
      const parts = ident ? [{ bytes, attrs }] : wrap(bytes, attrs, indented ? 70 : 78, 78);
      parts.forEach((pt, j) => outLines.push({ bytes: Uint8Array.from(pt.bytes), attrRec: null, attrs: pt.attrs, shape, ident: ident && j === 0, name, uniform: shape !== 5 && pt.attrs.every((a) => a === pt.attrs[0]) }));
    }
    if (bad.size) warn.add('HLT에 쓸 수 없는 글자(?로 바뀜): ' + Array.from(bad).slice(0, 12).join(' '));
    // identifiers (structure window)
    const idents = outLines.filter((l) => l.ident);
    const names = idents.map((l) => l.name);
    let identNo = 0;
    outLines.forEach((l) => { l.idNo = l.ident ? ++identNo : 0; });
    // body
    const B = new Buf();
    const sameTree = names.length === src.treeNames.length && names.every((n, i) => n === src.treeNames[i]);
    if (sameTree) B.bytes(src.pre);
    else {
      B.bytes(new Uint8Array(44));
      const base = 0x037db7e0;
      names.forEach((n, i) => {
        const nb = new Uint8Array(51); const eb = []; for (const ch of n) encChar(ch, bad).forEach((x) => eb.push(x));
        nb.set(eb.slice(0, 50));
        B.bytes(nb).u32(eb.length).u32(i + 1).u32(i < names.length - 1 ? base - 0x50 * i : 0).u32(i > 0 ? base - 0x50 * (i - 2) : 0);
      });
      B.bytes(new Uint8Array(51)).u32(0).u32(0xffffffff).u32(0).u32(0);
    }
    outLines.forEach((l) => { B.bytes(l.bytes); B.bytes([0x0d, 0x0a]); });
    B.bytes(ascii(MARK));
    outLines.forEach((l) => {
      if (l.attrRec) { B.bytes(l.attrRec); return; }
      if (l.uniform || l.bytes.length === 1 && l.bytes[0] === 0x0c) { B.u32(1).u32(l.attrs[0] || 0); return; }
      B.u32(l.bytes.length); l.attrs.forEach((a) => B.u32(a));
    });
    B.bytes([0xbf]).u32(objRaw.length); objRaw.forEach((r) => B.bytes(r));
    const origTables = src.items.map((x, i) => (x.kind === 't' ? i : -1)).filter((i) => i >= 0);
    const verbatim = tablesVerbatim && tablesSeen.length === origTables.length && tablesSeen.every((k, i) => k === origTables[i]);
    B.bytes([0xbf]); outLines.forEach((l) => B.u32(l.shape).u32((verbatim ? l.origCell : l.cell) || 0).u32(0));
    if (tA) {
      const sec = (recs) => { B.bytes([0xbf]).u32(recs.length); recs.forEach((r) => B.bytes(r)); };
      const recBytes = (a) => { const r = new Uint8Array(80); const dv = new DataView(r.buffer); a.forEach((v, i) => dv.setInt32(i * 4, v, true)); return r; };
      sec(pshapes);
      sec(tA.s1);
      // the second list keeps the index of the last line
      sec(tA.s2.map((r, i) => { if (i || r.length < 36) return r; const c = r.slice(); new DataView(c.buffer).setUint32(32, outLines.length - 1, true); return c; }));
      if (verbatim) { sec(tA.rows); sec(tA.cells); }
      else {
        sec([tA.rows[0] || recBytes([1, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, -1, -1, 0, 0])].concat(rowRecs.map(recBytes)));
        sec([tA.cells[0] || recBytes([1].concat(new Array(19).fill(0)))].concat(cellRecs.map(recBytes)));
      }
      sec(tA.s5);
      sec(tA.styles);
    } else B.bytes(src.tailA);
    B.bytes([0xbf]); outLines.forEach((l) => B.u32(0).u32(l.idNo));
    // after the identifier numbers: a list, then the caret (line, column) — keep the caret inside the document
    const tb = src.tailB.slice();
    if (tb[0] === 0xbf) {
      const q = 5 + u32(tb, 1) * 4;
      if (tb[q] === 0xbf && u32(tb, q + 1) >= outLines.length) { const dv = new DataView(tb.buffer); dv.setUint32(q + 1, 0, true); dv.setUint32(q + 5, 0, true); }
    }
    B.bytes(tb);
    const body = B.out();
    const comp = await deflateRaw(body);
    const F = new Buf();
    F.bytes(src.header).bytes(comp).u32(crc32(body)).u32(body.length);
    return { bytes: F.out(), warn: Array.from(warn), body };
  }

  OL.hlt = { read, write, _tiffToRGBA: tiffToRGBA, _encoder: encoder, _crc32: crc32, _deflateRaw: deflateRaw };
})();
