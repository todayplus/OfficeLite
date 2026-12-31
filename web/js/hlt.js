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
    if (b[pos] !== 0xbf) return { objs, ok: false };
    const count = u32(b, pos + 1);
    pos += 5;
    for (let i = 0; i < count && pos < b.length; i++) {
      const t = u32(b, pos);
      if (t === 0x80) {
        const size = u32(b, pos + 0x17c);
        if (pos + 0x180 + size > b.length) { warn.add('일부 그림'); break; }
        objs.push({ kind: 'pic', w: u32(b, pos + 0x30), h: u32(b, pos + 0x34), path: cstr(b, pos + 0x68, 260), data: b.subarray(pos + 0x180, pos + 0x180 + size) });
        pos += 0x180 + size;
      } else {
        objs.push({ kind: 'char', flags: t, font: cstr(b, pos + 8, 32), size: u32(b, pos + 0x28) });
        pos += 0x64;
      }
    }
    return { objs, ok: true, end: pos };
  }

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
    // lines
    const lines = [];
    for (let s = 0, i = 0; i <= text.length; i++) {
      if (i === text.length || (text[i] === 0x0d && text[i + 1] === 0x0a)) { lines.push(text.subarray(s, i)); s = i + 2; i++; }
    }
    // per-line object numbers
    let pos = mpos + MARK.length;
    const attrs = [];
    let attrOK = true;
    for (let li = 0; li < lines.length; li++) {
      if (pos + 4 > body.length || body[pos] === 0xbf) break;
      const n = u32(body, pos);
      if (n > 100000 || pos + 4 + n * 4 > body.length) { attrOK = false; break; }
      const a = new Uint32Array(n);
      for (let k = 0; k < n; k++) a[k] = u32(body, pos + 4 + k * 4);
      attrs.push(a);
      pos += 4 + n * 4;
    }
    let objs = [];
    if (attrOK) {
      // skip padding up to the object section marker
      let q = pos; while (q < body.length && body[q] !== 0xbf && q - pos < 64) q++;
      const r = parseObjects(body, q, warn);
      objs = r.objs;
    } else warn.add('글자 모양');
    // build paragraphs
    const paras = [];
    let cur = { runs: [], pageBreak: false };
    let pendingBreak = false;
    for (let li = 0; li < lines.length; li++) {
      const L = lines[li], A = attrs[li];
      const perByte = A && A.length === L.length;
      const lineObj = A && !perByte && A.length ? A[0] : 0;
      let endPara = false;
      for (let i = 0; i < L.length;) {
        const c = L[i];
        const id = perByte ? A[i] : lineObj;
        if (c === 0x15) { endPara = true; i++; continue; }
        if (c === 0x0c) { pendingBreak = true; i++; continue; }
        if (c < 0x20 && c !== 0x09) { i++; continue; }
        const ob = objs[id];
        if (ob && ob.kind === 'pic') {
          const last = cur.runs[cur.runs.length - 1];
          if (!(last && last.pic === id)) cur.runs.push({ pic: id });
          i += c >= 0x81 && i + 1 < L.length ? 2 : 1;
          continue;
        }
        const w = c >= 0x81 && i + 1 < L.length ? 2 : 1;
        const sym = ob && ob.kind === 'char' && /symbol/i.test(ob.font);
        const last = cur.runs[cur.runs.length - 1];
        if (last && last.bytes && last.sym === sym) last.bytes.push(...L.subarray(i, i + w));
        else cur.runs.push({ bytes: Array.from(L.subarray(i, i + w)), sym });
        i += w;
      }
      if (endPara || li === lines.length - 1) {
        if (cur.runs.length || endPara) {
          if (pendingBreak && paras.length) cur.pageBreak = true;
          pendingBreak = false;
          paras.push(cur);
        }
        cur = { runs: [], pageBreak: false };
      }
    }
    // images → PNG
    const urls = {};
    for (const p of paras) for (const r of p.runs) {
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
    // HTML
    let html = '';
    let title = '';
    for (let pi = 0; pi < paras.length; pi++) {
      const p = paras[pi];
      let inner = '';
      let onlyPic = p.runs.length > 0;
      for (const r of p.runs) {
        if (r.pic != null) {
          const u = urls[r.pic];
          inner += u ? `<img src="${u.url}" style="width:${u.w}px;height:${u.h}px">` : '<span style="display:inline-block;padding:20px 30px;border:1px dashed #9aa3af;color:#9aa3af;font-size:9pt">그림</span>';
        } else {
          const t = r.sym ? symbolText(r.bytes) : cp949(Uint8Array.from(r.bytes));
          if (t.trim()) onlyPic = false;
          inner += esc(t).replace(/\t/g, '&emsp;');
        }
      }
      if (p.pageBreak) html += '<div class="ol-pagebreak" contenteditable="false"></div>';
      const plain = p.runs.filter((r) => r.bytes).map((r) => cp949(Uint8Array.from(r.bytes))).join('');
      if (!title && pi > 0 && /^【발명(?:\(고안\))?의 명칭】$/.test(paras[pi - 1].runs.filter((r) => r.bytes).map((r) => cp949(Uint8Array.from(r.bytes))).join('').trim())) title = plain.trim();
      html += `<p${onlyPic && p.runs.some((r) => r.pic != null) ? ' style="text-align:center"' : ''}>${inner || '<br>'}</p>`;
    }
    if (!html) html = '<p><br></p>';
    return {
      html, title, meta, warn: Array.from(warn),
      def: { font: '바탕', size: 12, lh: 1.6, after: 0 },
      // 특허법 시행규칙 명세서 서식: 상단 40mm, 좌단 25mm, 하단·우단 20mm, A4
      page: { size: 'A4', w: 210 * MM, h: 297 * MM, mt: 40 * MM, mb: 20 * MM, ml: 25 * MM, mr: 20 * MM, hd: 15 * MM, fd: 10 * MM, landscape: false },
      pageNum: { pos: 'bottom', align: 'center', fmt: 'n' },
      stats: { lines: lines.length, paras: paras.length, objects: objs.length, pictures: Object.keys(urls).length },
    };
  }

  OL.hlt = { read, _tiffToRGBA: tiffToRGBA };
})();
