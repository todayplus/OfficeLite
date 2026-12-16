/* 오피스 라이트 — 스프레드시트 모델 · xlsx/csv 읽기/쓰기 */
(function () {
  'use strict';
  const OL = window.OL;
  const KC = 16384;

  /* ---------- styles (interned flat objects) ---------- */
  const styleCache = new Map();
  function intern(s) {
    if (!s) return null;
    const clean = {};
    Object.keys(s).sort().forEach((k) => { const v = s[k]; if (v !== undefined && v !== null && v !== false && v !== '') clean[k] = v; });
    const key = JSON.stringify(clean);
    if (key === '{}') return null;
    let o = styleCache.get(key);
    if (!o) { o = Object.freeze(clean); styleCache.set(key, o); }
    return o;
  }
  function patchStyle(s, p) { return intern(Object.assign({}, s || {}, p)); }

  /* ---------- sheet ---------- */
  class Sheet {
    constructor(name) {
      this.name = name;
      this.cells = new Map();
      this.colW = new Map(); this.rowH = new Map();
      this.hiddenR = new Set(); this.hiddenC = new Set(); this.fHidden = new Set();
      this.merges = []; this.freeze = { r: 0, c: 0 };
      this.filter = null; this.cf = []; this.charts = []; this.images = []; this.dv = new Map();
      this.showGrid = true; this.tabColor = null; this.state = 'visible';
      this.defW = 64; this.defH = 20;
      this._ext = null;
    }
    key(r, c) { return r * KC + c; }
    get(r, c) { return this.cells.get(r * KC + c); }
    setRaw(r, c, cell) { const k = r * KC + c; if (cell) this.cells.set(k, cell); else this.cells.delete(k); this._ext = null; }
    extent() {
      if (this._ext) return this._ext;
      let mr = -1, mc = -1;
      for (const [k, cell] of this.cells) {
        if (!cell) continue;
        const r = Math.floor(k / KC), c = k - r * KC;
        if (r > mr) mr = r;
        if (c > mc) mc = c;
      }
      this.merges.forEach((m) => { if (m.r2 > mr) mr = m.r2; if (m.c2 > mc) mc = m.c2; });
      this._ext = { rows: mr + 1, cols: mc + 1 };
      return this._ext;
    }
    dataExtent() {
      let mr = -1, mc = -1;
      for (const [k, cell] of this.cells) {
        if (!cell || (cell.v == null && cell.f == null)) continue;
        const r = Math.floor(k / KC), c = k - r * KC;
        if (r > mr) mr = r; if (c > mc) mc = c;
      }
      return { rows: mr + 1, cols: mc + 1 };
    }
    mergeAt(r, c) { for (const m of this.merges) if (r >= m.r1 && r <= m.r2 && c >= m.c1 && c <= m.c2) return m; return null; }
    clone(name) {
      const s = new Sheet(name || this.name);
      s.cells = new Map(this.cells); s.colW = new Map(this.colW); s.rowH = new Map(this.rowH);
      s.hiddenR = new Set(this.hiddenR); s.hiddenC = new Set(this.hiddenC); s.fHidden = new Set(this.fHidden);
      s.merges = this.merges.map((m) => ({ ...m })); s.freeze = { ...this.freeze };
      s.filter = this.filter ? { ...this.filter, crit: Object.fromEntries(Object.entries(this.filter.crit || {}).map(([k, v]) => [k, new Set(v)])) } : null;
      s.cf = JSON.parse(JSON.stringify(this.cf)); s.charts = JSON.parse(JSON.stringify(this.charts)); s.images = this.images.map((i) => ({ ...i }));
      s.dv = new Map(this.dv); s.showGrid = this.showGrid; s.tabColor = this.tabColor; s.state = this.state; s.defW = this.defW; s.defH = this.defH;
      return s;
    }
  }

  /* ---------- theme colours ---------- */
  const DEF_THEME = ['FFFFFF', '000000', 'E7E6E6', '44546A', '4472C4', 'ED7D31', 'A5A5A5', 'FFC000', '5B9BD5', '70AD47', '0563C1', '954F72'];
  const INDEXED = ['000000', 'FFFFFF', 'FF0000', '00FF00', '0000FF', 'FFFF00', 'FF00FF', '00FFFF', '000000', 'FFFFFF', 'FF0000', '00FF00', '0000FF', 'FFFF00', 'FF00FF', '00FFFF', '800000', '008000', '000080', '808000', '800080', '008080', 'C0C0C0', '808080', '9999FF', '993366', 'FFFFCC', 'CCFFFF', '660066', 'FF8080', '0066CC', 'CCCCFF', '000080', 'FF00FF', 'FFFF00', '00FFFF', '800080', '800000', '008080', '0000FF', '00CCFF', 'CCFFFF', 'CCFFCC', 'FFFF99', '99CCFF', 'FF99CC', 'CC99FF', 'FFCC99', '3366FF', '33CCCC', '99CC00', 'FFCC00', 'FF9900', 'FF6600', '666699', '969696', '003366', '339966', '003300', '333300', '993300', '993366', '333399', '333333'];
  function parseTheme(xml) {
    const out = DEF_THEME.slice();
    if (!xml) return out;
    try {
      const d = new DOMParser().parseFromString(xml, 'application/xml');
      const cs = d.getElementsByTagName('a:clrScheme')[0];
      if (!cs) return out;
      const pick = (n) => { const el = cs.getElementsByTagName('a:' + n)[0]; if (!el) return null; const s = el.getElementsByTagName('a:srgbClr')[0]; if (s) return s.getAttribute('val'); const y = el.getElementsByTagName('a:sysClr')[0]; return y ? y.getAttribute('lastClr') : null; };
      const order = ['lt1', 'dk1', 'lt2', 'dk2', 'accent1', 'accent2', 'accent3', 'accent4', 'accent5', 'accent6', 'hlink', 'folHlink'];
      order.forEach((n, i) => { const v = pick(n); if (v) out[i] = v.toUpperCase(); });
    } catch (e) {}
    return out;
  }
  function applyTint(hex, tint) {
    if (!tint) return hex;
    let r = parseInt(hex.slice(0, 2), 16), g = parseInt(hex.slice(2, 4), 16), b = parseInt(hex.slice(4, 6), 16);
    // HLS tint as Excel does
    const toHls = (r, g, b) => { r /= 255; g /= 255; b /= 255; const mx = Math.max(r, g, b), mn = Math.min(r, g, b); let h = 0, s = 0; const l = (mx + mn) / 2; if (mx !== mn) { const d = mx - mn; s = l > 0.5 ? d / (2 - mx - mn) : d / (mx + mn); h = mx === r ? (g - b) / d + (g < b ? 6 : 0) : mx === g ? (b - r) / d + 2 : (r - g) / d + 4; h /= 6; } return [h, l, s]; };
    const fromHls = (h, l, s) => { if (!s) return [l, l, l]; const q = l < 0.5 ? l * (1 + s) : l + s - l * s, p = 2 * l - q; const f = (t) => { if (t < 0) t += 1; if (t > 1) t -= 1; if (t < 1 / 6) return p + (q - p) * 6 * t; if (t < 1 / 2) return q; if (t < 2 / 3) return p + (q - p) * (2 / 3 - t) * 6; return p; }; return [f(h + 1 / 3), f(h), f(h - 1 / 3)]; };
    let [hh, l, s] = toHls(r, g, b);
    l = tint < 0 ? l * (1 + tint) : l * (1 - tint) + tint;
    const [R, G, B] = fromHls(hh, l, s);
    return [R, G, B].map((x) => Math.round(x * 255).toString(16).padStart(2, '0')).join('').toUpperCase();
  }
  function colorOf(c, theme) {
    if (!c) return null;
    let hex = null;
    if (c.argb) hex = c.argb.length === 8 ? c.argb.slice(2) : c.argb;
    else if (c.theme != null) hex = theme[c.theme] || null;
    else if (c.indexed != null) hex = c.indexed === 64 ? null : INDEXED[c.indexed] || null;
    if (!hex) return null;
    if (c.tint) hex = applyTint(hex, c.tint);
    return '#' + hex.toLowerCase();
  }
  const argb = (hex) => (hex ? 'FF' + hex.replace('#', '').toUpperCase() : undefined);

  function styleFromX(st, theme) {
    if (!st) return null;
    const s = {};
    const f = st.font;
    if (f) {
      if (f.bold) s.b = 1;
      if (f.italic) s.i = 1;
      if (f.underline && f.underline !== 'none') s.u = f.underline === 'double' ? 2 : 1;
      if (f.strike) s.s = 1;
      const col = colorOf(f.color, theme);
      if (col && col !== '#000000') s.color = col;
      if (f.name && f.name !== '맑은 고딕') s.font = f.name;
      if (f.size && f.size !== 11) s.size = f.size;
      if (f.vertAlign === 'superscript') s.va = 'super';
      if (f.vertAlign === 'subscript') s.va = 'sub';
    }
    const fl = st.fill;
    if (fl && fl.type === 'pattern' && fl.pattern && fl.pattern !== 'none') {
      const col = colorOf(fl.fgColor, theme) || colorOf(fl.bgColor, theme);
      if (col) s.fill = col;
    } else if (fl && fl.type === 'gradient' && fl.stops && fl.stops[0]) {
      const col = colorOf(fl.stops[0].color, theme);
      if (col) s.fill = col;
    }
    const a = st.alignment;
    if (a) {
      if (a.horizontal && a.horizontal !== 'general') s.h = a.horizontal === 'centerContinuous' ? 'center' : a.horizontal;
      if (a.vertical) s.v = a.vertical === 'center' ? 'middle' : a.vertical;
      if (a.wrapText) s.wrap = 1;
      if (a.indent) s.indent = a.indent;
      if (a.textRotation) s.rot = a.textRotation;
    }
    const b = st.border;
    if (b) {
      ['top', 'right', 'bottom', 'left'].forEach((side) => {
        const x = b[side];
        if (x && x.style) s['b' + side[0]] = x.style + ' ' + (colorOf(x.color, theme) || '#000000');
      });
    }
    if (st.numFmt && st.numFmt !== 'General') s.nf = st.numFmt;
    return intern(s);
  }
  function styleToX(s) {
    if (!s) return {};
    const o = {};
    const font = { name: s.font || '맑은 고딕', size: s.size || 11 };
    if (s.b) font.bold = true;
    if (s.i) font.italic = true;
    if (s.u) font.underline = s.u === 2 ? 'double' : true;
    if (s.s) font.strike = true;
    if (s.color) font.color = { argb: argb(s.color) };
    if (s.va) font.vertAlign = s.va === 'super' ? 'superscript' : 'subscript';
    o.font = font;
    if (s.fill) o.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: argb(s.fill) } };
    if (s.h || s.v || s.wrap || s.indent || s.rot) {
      o.alignment = {};
      if (s.h) o.alignment.horizontal = s.h;
      if (s.v) o.alignment.vertical = s.v === 'middle' ? 'middle' : s.v;
      if (s.wrap) o.alignment.wrapText = true;
      if (s.indent) o.alignment.indent = s.indent;
      if (s.rot) o.alignment.textRotation = s.rot;
    }
    const br = {};
    [['t', 'top'], ['r', 'right'], ['b', 'bottom'], ['l', 'left']].forEach(([k, side]) => {
      const v = s['b' + k];
      if (v) { const [sty, col] = v.split(' '); br[side] = { style: sty, color: { argb: argb(col || '#000000') } }; }
    });
    if (Object.keys(br).length) o.border = br;
    if (s.nf) o.numFmt = s.nf;
    return o;
  }

  /* ---------- xlsx normalisation for files written by other tools ---------- */
  async function normalizeXlsx(buf, strip) {
    const z = await JSZip.loadAsync(buf);
    const relFiles = () => Object.keys(z.files).filter((n) => /\.rels$/.test(n) && z.file(n));
    for (const name of relFiles()) {
      const x = await z.file(name).async('string');
      const dir = name.replace(/_rels\/[^/]+$/, '');
      let y = x.replace(/Target="\/([^"]+)"/g, (m, p) => {
        const from = dir.split('/').filter(Boolean), to = p.split('/');
        let i = 0;
        while (i < from.length && i < to.length - 1 && from[i] === to[i]) i++;
        return 'Target="' + '../'.repeat(from.length - i) + to.slice(i).join('/') + '"';
      });
      if (strip) y = y.replace(/<Relationship [^>]*Type="[^"]*\/(comments|vmlDrawing|drawing|threadedComment)"[^>]*\/>/g, '');
      if (y !== x) z.file(name, y);
    }
    if (strip) {
      for (const name of Object.keys(z.files)) {
        if (!/^xl\/worksheets\/[^/]+\.xml$/.test(name)) continue;
        const x = await z.file(name).async('string');
        const y = x.replace(/<(drawing|legacyDrawing|legacyDrawingHF)\b[^>]*\/>/g, '');
        if (y !== x) z.file(name, y);
      }
    }
    for (const name of Object.keys(z.files)) {
      if (!/^xl\/drawings\/[^/]+\.xml$/.test(name)) continue;
      let x = await z.file(name).async('string');
      if (/<wsDr\s+xmlns="http:\/\/schemas\.openxmlformats\.org\/drawingml\/2006\/spreadsheetDrawing"/.test(x)) {
        x = x.replace(/<(\/?)([A-Za-z][\w]*)(?=[\s>/])/g, '<$1xdr:$2').replace('<xdr:wsDr xmlns=', '<xdr:wsDr xmlns:xdr=');
        z.file(name, x);
      }
    }
    const rename = async (from, to) => {
      z.file(to, await z.file(from).async('uint8array')); z.remove(from);
      const base = from.split('/').pop().replace(/[.]/g, '\\.');
      for (const r of relFiles()) {
        const x = await z.file(r).async('string');
        const y = x.replace(new RegExp('Target="([^"]*?)' + base + '"', 'g'), (m, pre) => 'Target="' + pre.replace(/comments\/$/, '') + to.split('/').pop() + '"');
        if (y !== x) z.file(r, y);
      }
      const ct = z.file('[Content_Types].xml');
      if (ct) { const s = await ct.async('string'); z.file('[Content_Types].xml', s.split('/' + from + '"').join('/' + to + '"')); }
    };
    let n = 900;
    for (const name of Object.keys(z.files)) {
      if (!z.file(name)) continue;
      if (/\.xml$/.test(name) && /comment/i.test(name) && !/^xl\/comments\d+\.xml$/.test(name) && !/_rels|threaded|person/i.test(name)) {
        const s = await z.file(name).async('string');
        if (/<comments[\s>]/.test(s)) await rename(name, `xl/comments${n++}.xml`);
      } else if (/^xl\/drawings\/[^/]+\.vml$/.test(name) && !/^xl\/drawings\/vmlDrawing\d+\.vml$/.test(name)) {
        await rename(name, `xl/drawings/vmlDrawing${n++}.vml`);
      }
    }
    return z.generateAsync({ type: 'uint8array' });
  }

  const EPOCH = Date.UTC(1899, 11, 30);
  const dateSerial = (d) => (d.getTime() - EPOCH) / 86400000;

  /* ---------- load xlsx ---------- */
  async function loadXlsx(ab) {
    await OL.need('excel');
    const warnings = [];
    let wb = new ExcelJS.Workbook();
    let zip = null;
    try { zip = await JSZip.loadAsync(ab); } catch (e) { throw new Error('xlsx 파일을 열 수 없습니다 (손상되었거나 암호가 걸린 파일일 수 있습니다).'); }
    if (zip.file('xl/charts/chart1.xml') || Object.keys(zip.files).some((n) => /^xl\/charts\//.test(n))) warnings.push('차트');
    if (Object.keys(zip.files).some((n) => /^xl\/pivot/.test(n))) warnings.push('피벗 테이블');
    if (zip.file('xl/vbaProject.bin')) warnings.push('매크로');
    try { await wb.xlsx.load(ab); }
    catch (e1) {
      console.warn('ExcelJS load failed, normalising', e1);
      try { wb = new ExcelJS.Workbook(); await wb.xlsx.load(await normalizeXlsx(ab)); }
      catch (e2) {
        console.warn('normalised load failed, stripping drawings', e2);
        wb = new ExcelJS.Workbook(); await wb.xlsx.load(await normalizeXlsx(ab, true));
        warnings.push('그림·메모');
      }
    }
    const theme = parseTheme(wb._themes && Object.values(wb._themes)[0]);
    const sheets = [];
    let chartMeta = null;
    wb.eachSheet((ws) => {
      if (ws.name === '_ol_charts') {
        try { chartMeta = JSON.parse(ws.getCell('A1').value || '{}'); } catch (e) {}
        return;
      }
      const sh = new Sheet(ws.name);
      sh.state = ws.state || 'visible';
      const props = ws.properties || {};
      if (props.tabColor) sh.tabColor = colorOf(props.tabColor, theme);
      if (props.defaultRowHeight) sh.defH = Math.round((props.defaultRowHeight * 96) / 72);
      if (props.defaultColWidth) sh.defW = Math.round(props.defaultColWidth * 7 + 5);
      const view = (ws.views || [])[0];
      if (view) {
        if (view.state === 'frozen') sh.freeze = { r: view.ySplit || 0, c: view.xSplit || 0 };
        if (view.showGridLines === false) sh.showGrid = false;
      }
      (ws.columns || []).forEach((col, i) => {
        if (!col) return;
        if (col.width) sh.colW.set(i, Math.round(col.width * 7 + 5));
        if (col.hidden) sh.hiddenC.add(i);
      });
      const fmtCache = new Map();
      ws.eachRow({ includeEmpty: true }, (row, rn) => {
        const r = rn - 1;
        if (row.height) sh.rowH.set(r, Math.round((row.height * 96) / 72));
        if (row.hidden) sh.hiddenR.add(r);
        row.eachCell({ includeEmpty: true }, (cell, cn) => {
          if (cell.isMerged && cell.master && cell.master.address !== cell.address) { const st = styleFromStyle(cell.style); if (st) sh.setRaw(r, cn - 1, { s: st }); return; }
          const out = {};
          let v = cell.value;
          const st = styleFromStyle(cell.style);
          if (st) out.s = st;
          if (v && typeof v === 'object' && !(v instanceof Date)) {
            if (v.formula != null || v.sharedFormula != null) {
              const f = cell.formula || v.formula;
              if (f) { out.f = String(f).replace(/^=/, ''); out.cv = resultOf(v.result); }
              else out.v = resultOf(v.result);
            } else if (v.richText) { out.v = v.richText.map((x) => x.text).join(''); }
            else if (v.hyperlink) { out.v = v.text != null ? (typeof v.text === 'object' && v.text.richText ? v.text.richText.map((x) => x.text).join('') : v.text) : v.hyperlink; out.link = v.hyperlink; }
            else if (v.error) { out.v = new OL.F.FErr(v.error); }
            else out.v = null;
          } else if (v instanceof Date) { out.v = dateSerial(v); }
          else if (v !== undefined) out.v = v;
          if (out.v === undefined) delete out.v;
          if (cell.note) { const t = typeof cell.note === 'string' ? cell.note : (cell.note.texts || []).map((x) => x.text).join(''); if (t) out.note = t; }
          if (out.v == null && out.f == null && !out.s && !out.note) return;
          sh.setRaw(r, cn - 1, out);
        });
      });
      function styleFromStyle(s) {
        if (!s) return null;
        const k = s; // ExcelJS shares style objects per style id
        if (fmtCache.has(k)) return fmtCache.get(k);
        const v = styleFromX(s, theme);
        fmtCache.set(k, v);
        return v;
      }
      (ws.model.merges || []).forEach((m) => { const p = OL.F.parseRangeAddr(m); if (p) sh.merges.push(p); });
      if (ws.autoFilter) {
        const ref = typeof ws.autoFilter === 'string' ? ws.autoFilter : ws.autoFilter.from ? OL.F.rangeAddr(ws.autoFilter.from.row - 1, ws.autoFilter.from.column - 1, ws.autoFilter.to.row - 1, ws.autoFilter.to.column - 1) : null;
        const p = ref && OL.F.parseRangeAddr(ref);
        if (p) sh.filter = { ...p, crit: {} };
      }
      (ws.conditionalFormattings || []).forEach((cf) => {
        const ranges = String(cf.ref || '').split(/\s+/).map((x) => OL.F.parseRangeAddr(x)).filter(Boolean);
        (cf.rules || []).forEach((rule) => { ranges.forEach((range) => { const c = cfFromX(rule, range, theme); if (c) sh.cf.push(c); }); });
      });
      try {
        const dvm = ws.dataValidations && ws.dataValidations.model;
        if (dvm) for (const a in dvm) {
          const d = dvm[a];
          if (!d || d.type !== 'list' || !d.formulae || !d.formulae[0]) continue;
          const f0 = String(d.formulae[0]);
          const def = f0.startsWith('"') ? { list: f0.replace(/^"|"$/g, '').split(',') } : { src: f0.replace(/^=/, '') };
          String(a).split(/\s+/).forEach((part) => { const p = OL.F.parseRangeAddr(part.replace(/\$/g, '')); if (!p) return; for (let r = p.r1; r <= p.r2; r++) for (let c = p.c1; c <= p.c2; c++) sh.dv.set(r * KC + c, def); });
        }
      } catch (e) {}
      try {
        ws.getImages().forEach((im) => {
          const media = wb.getImage(+im.imageId);
          if (!media) return;
          const ext = (media.extension || 'png').toLowerCase();
          const mime = ext === 'jpg' || ext === 'jpeg' ? 'image/jpeg' : ext === 'gif' ? 'image/gif' : 'image/png';
          const bytes = media.buffer ? new Uint8Array(media.buffer) : media.base64 ? OL.dataURLToBytes('data:' + mime + ';base64,' + media.base64.replace(/^data:[^,]+,/, '')).bytes : null;
          if (!bytes) return;
          const rg = im.range || {};
          const tl = rg.tl || {};
          const nc = tl.nativeCol != null ? tl.nativeCol : Math.floor(tl.col || 0), nr = tl.nativeRow != null ? tl.nativeRow : Math.floor(tl.row || 0);
          const dx = tl.nativeColOff != null ? tl.nativeColOff / 9525 : ((tl.col || 0) - nc) * 64, dy = tl.nativeRowOff != null ? tl.nativeRowOff / 9525 : ((tl.row || 0) - nr) * 20;
          let w = 0, h = 0;
          if (rg.ext) { w = rg.ext.width; h = rg.ext.height; }
          if ((!w || !h) && rg.br) {
            const br = rg.br;
            const bc = br.nativeCol != null ? br.nativeCol : Math.floor(br.col || 0), brr = br.nativeRow != null ? br.nativeRow : Math.floor(br.row || 0);
            let x2 = 0, y2 = 0;
            for (let c = nc; c < bc; c++) x2 += sh.colW.get(c) ?? sh.defW;
            for (let r = nr; r < brr; r++) y2 += sh.rowH.get(r) ?? sh.defH;
            w = x2 + (br.nativeColOff || 0) / 9525 - dx; h = y2 + (br.nativeRowOff || 0) / 9525 - dy;
          }
          sh.images.push({ id: OL.uid('img'), bytes, mime, r: nr, c: nc, dx, dy, w: Math.max(10, Math.round(w || 120)), h: Math.max(10, Math.round(h || 80)) });
        });
      } catch (e) { console.warn('images', e); }
      sheets.push(sh);
    });
    if (chartMeta && chartMeta.sheets) {
      sheets.forEach((sh) => {
        const list = chartMeta.sheets[sh.name];
        if (!list) return;
        sh.charts = list;
        sh.images = sh.images.filter((im) => !list.some((ch) => ch.snap && ch.snap.r === im.r && ch.snap.c === im.c && Math.abs(ch.snap.w - im.w) < 4));
      });
    }
    if (!sheets.length) sheets.push(new Sheet('Sheet1'));
    let active = 0;
    try { const v = wb.views && wb.views[0]; if (v && v.activeTab != null) active = Math.min(v.activeTab, sheets.length - 1); } catch (e) {}
    return { sheets, active, warnings };
  }
  function resultOf(r) {
    if (r == null) return null;
    if (r instanceof Date) return dateSerial(r);
    if (typeof r === 'object') { if (r.error) return new OL.F.FErr(r.error); return null; }
    return r;
  }
  const CF_STYLE = {
    red: { fill: '#ffc7ce', color: '#9c0006', label: '연한 빨강 채우기 + 진한 빨강 텍스트' },
    yellow: { fill: '#ffeb9c', color: '#9c5700', label: '노랑 채우기 + 진한 노랑 텍스트' },
    green: { fill: '#c6efce', color: '#006100', label: '초록 채우기 + 진한 초록 텍스트' },
    lightred: { fill: '#ffc7ce', label: '연한 빨강 채우기' },
    redtext: { color: '#c00000', label: '빨강 텍스트' },
    bold: { b: 1, label: '굵게' },
    blue: { fill: '#ddebf7', color: '#1f4e78', label: '연한 파랑 채우기' },
  };
  function cfFromX(rule, range, theme) {
    const st = rule.style ? styleFromX(rule.style, theme) : null;
    const style = st ? { fill: st.fill, color: st.color, b: st.b, i: st.i } : null;
    const f = rule.formulae || [];
    const num = (x) => { const n = parseFloat(x); return isNaN(n) ? String(x).replace(/^"|"$/g, '') : n; };
    switch (rule.type) {
      case 'cellIs': {
        const map = { greaterThan: 'gt', lessThan: 'lt', between: 'between', equal: 'eq', greaterThanOrEqual: 'ge', lessThanOrEqual: 'le', notEqual: 'ne', notBetween: 'nbetween' };
        const t = map[rule.operator];
        if (!t) return null;
        return { id: OL.uid('cf'), range, type: t, v1: num(f[0]), v2: f[1] != null ? num(f[1]) : null, style };
      }
      case 'containsText': return { id: OL.uid('cf'), range, type: 'text', v1: rule.text || '', style };
      case 'top10': return { id: OL.uid('cf'), range, type: rule.bottom ? 'bottom' : 'top', v1: rule.rank || 10, pct: !!rule.percent, style };
      case 'aboveAverage': return { id: OL.uid('cf'), range, type: rule.aboveAverage === false ? 'belowavg' : 'aboveavg', style };
      case 'duplicateValues': return { id: OL.uid('cf'), range, type: 'dup', style };
      case 'uniqueValues': return { id: OL.uid('cf'), range, type: 'unique', style };
      case 'colorScale': {
        const cols = (rule.color || []).map((c) => colorOf(c, theme) || '#ffffff');
        return { id: OL.uid('cf'), range, type: cols.length >= 3 ? 'scale3' : 'scale2', colors: cols };
      }
      case 'dataBar': return { id: OL.uid('cf'), range, type: 'bar', color: colorOf(rule.color, theme) || '#638ec6' };
      case 'expression': {
        const m = /^COUNTIF\(\$?[A-Z]+\$?\d+:\$?[A-Z]+\$?\d+,\$?[A-Z]+\$?\d+\)>1$/i.exec(f[0] || '');
        if (m) return { id: OL.uid('cf'), range, type: 'dup', style };
        return null;
      }
    }
    return null;
  }
  function cfToX(c) {
    const style = c.style ? styleToX({ fill: c.style.fill, color: c.style.color, b: c.style.b, i: c.style.i }) : undefined;
    if (style) { delete style.numFmt; if (style.font && !c.style.color && !c.style.b) delete style.font; else if (style.font) { delete style.font.name; delete style.font.size; } if (style.fill) style.fill = { type: 'pattern', pattern: 'solid', bgColor: style.fill.fgColor }; }
    const q = (v) => (typeof v === 'number' ? String(v) : '"' + String(v).replace(/"/g, '""') + '"');
    const tl = OL.F.addr(c.range.r1, c.range.c1);
    switch (c.type) {
      case 'gt': case 'lt': case 'ge': case 'le': case 'eq': case 'ne':
        return { type: 'cellIs', operator: { gt: 'greaterThan', lt: 'lessThan', ge: 'greaterThanOrEqual', le: 'lessThanOrEqual', eq: 'equal', ne: 'notEqual' }[c.type], formulae: [q(c.v1)], style };
      case 'between': case 'nbetween': return { type: 'cellIs', operator: c.type === 'between' ? 'between' : 'notBetween', formulae: [q(c.v1), q(c.v2)], style };
      case 'text': return { type: 'containsText', operator: 'containsText', text: String(c.v1), formulae: [`NOT(ISERROR(SEARCH(${q(String(c.v1))},${tl})))`], style };
      case 'top': case 'bottom': return { type: 'top10', rank: c.v1 || 10, percent: !!c.pct, bottom: c.type === 'bottom', style };
      case 'aboveavg': case 'belowavg': return { type: 'aboveAverage', aboveAverage: c.type === 'aboveavg', style };
      case 'dup': return { type: 'expression', formulae: [`COUNTIF(${OL.F.addr(c.range.r1, c.range.c1, true, true)}:${OL.F.addr(c.range.r2, c.range.c2, true, true)},${tl})>1`], style };
      case 'unique': return { type: 'expression', formulae: [`COUNTIF(${OL.F.addr(c.range.r1, c.range.c1, true, true)}:${OL.F.addr(c.range.r2, c.range.c2, true, true)},${tl})=1`], style };
      case 'scale2': return { type: 'colorScale', cfvo: [{ type: 'min' }, { type: 'max' }], color: c.colors.slice(0, 2).map((x) => ({ argb: argb(x) })) };
      case 'scale3': return { type: 'colorScale', cfvo: [{ type: 'min' }, { type: 'percentile', value: 50 }, { type: 'max' }], color: c.colors.slice(0, 3).map((x) => ({ argb: argb(x) })) };
      case 'bar': return { type: 'dataBar', cfvo: [{ type: 'min' }, { type: 'max' }], color: { argb: argb(c.color) } };
    }
    return null;
  }

  /* ---------- save xlsx ---------- */
  async function saveXlsx(sheets, active, chartSnaps) {
    await OL.need('excel');
    const wb = new ExcelJS.Workbook();
    wb.creator = OL.settings.get('author', '') || OL.APP_NAME;
    wb.created = new Date();
    wb.views = [{ activeTab: active, firstSheet: 0, visibility: 'visible' }];
    const chartMeta = { sheets: {} };
    sheets.forEach((sh, si) => {
      const ws = wb.addWorksheet(sh.name, {
        properties: Object.assign({ defaultRowHeight: (sh.defH * 72) / 96 }, sh.tabColor ? { tabColor: { argb: argb(sh.tabColor) } } : {}),
        views: [Object.assign({ showGridLines: sh.showGrid }, sh.freeze.r || sh.freeze.c ? { state: 'frozen', xSplit: sh.freeze.c, ySplit: sh.freeze.r, topLeftCell: OL.F.addr(sh.freeze.r, sh.freeze.c) } : { state: 'normal' })],
        state: sh.state === 'hidden' ? 'hidden' : 'visible',
      });
      if (sh.defW !== 64) ws.properties.defaultColWidth = (sh.defW - 5) / 7;
      const ext = sh.extent();
      const maxC = Math.max(ext.cols, ...Array.from(sh.colW.keys()).map((x) => x + 1), 0);
      for (let c = 0; c < maxC; c++) {
        const col = ws.getColumn(c + 1);
        if (sh.colW.has(c)) col.width = Math.max(0.5, Math.round(((sh.colW.get(c) - 5) / 7) * 100) / 100);
        if (sh.hiddenC.has(c)) col.hidden = true;
      }
      sh.rowH.forEach((h, r) => { ws.getRow(r + 1).height = Math.round(((h * 72) / 96) * 100) / 100; });
      sh.hiddenR.forEach((r) => { ws.getRow(r + 1).hidden = true; });
      sh.fHidden.forEach((r) => { ws.getRow(r + 1).hidden = true; });
      const styleX = new Map();
      for (const [k, cell] of sh.cells) {
        if (!cell) continue;
        const r = Math.floor(k / KC), c = k - r * KC;
        const xc = ws.getCell(r + 1, c + 1);
        if (cell.f != null) {
          let res = cell.cv;
          if (res instanceof OL.F.FErr) res = res.code === '#CIRC!' ? 0 : { error: res.code };
          xc.value = { formula: cell.f, result: res == null ? undefined : res };
        } else if (cell.link) xc.value = { text: cell.v == null ? cell.link : String(cell.v), hyperlink: cell.link };
        else if (cell.v instanceof OL.F.FErr) xc.value = { error: cell.v.code };
        else if (cell.v != null) xc.value = cell.v;
        if (cell.s) { let x = styleX.get(cell.s); if (!x) { x = styleToX(cell.s); styleX.set(cell.s, x); } xc.style = x; }
        if (cell.note) xc.note = cell.note;
      }
      sh.merges.forEach((m) => { try { ws.mergeCells(m.r1 + 1, m.c1 + 1, m.r2 + 1, m.c2 + 1); } catch (e) {} });
      if (sh.filter) ws.autoFilter = OL.F.rangeAddr(sh.filter.r1, sh.filter.c1, sh.filter.r2, sh.filter.c2);
      sh.cf.forEach((c) => { const rule = cfToX(c); if (rule) { try { ws.addConditionalFormatting({ ref: OL.F.rangeAddr(c.range.r1, c.range.c1, c.range.r2, c.range.c2), rules: [rule] }); } catch (e) { console.warn(e); } } });
      sh.dv.forEach((d, k) => {
        const r = Math.floor(k / KC), c = k - r * KC;
        const formulae = d.list ? ['"' + d.list.join(',') + '"'] : [d.src];
        try { ws.getCell(r + 1, c + 1).dataValidation = { type: 'list', allowBlank: true, formulae, showErrorMessage: false }; } catch (e) {}
      });
      const place = (img) => {
        const ext2 = img.mime === 'image/jpeg' ? 'jpeg' : img.mime === 'image/gif' ? 'gif' : 'png';
        const id = wb.addImage({ base64: OL.bytesToDataURL(img.bytes, img.mime), extension: ext2 });
        const cw = (c) => sh.colW.get(c) ?? sh.defW, rh = (r) => sh.rowH.get(r) ?? sh.defH;
        ws.addImage(id, { tl: { col: img.c + Math.min(0.99, img.dx / cw(img.c)), row: img.r + Math.min(0.99, img.dy / rh(img.r)) }, ext: { width: img.w, height: img.h }, editAs: 'oneCell' });
      };
      sh.images.forEach(place);
      const snaps = (chartSnaps && chartSnaps[si]) || [];
      if (sh.charts.length) {
        chartMeta.sheets[sh.name] = sh.charts.map((ch) => {
          const snap = snaps.find((s) => s.id === ch.id);
          const pos = { r: ch.r, c: ch.c, w: ch.w, h: ch.h };
          if (snap) place({ bytes: snap.bytes, mime: 'image/png', r: ch.r, c: ch.c, dx: ch.dx || 0, dy: ch.dy || 0, w: ch.w, h: ch.h });
          return Object.assign({}, ch, { snap: pos });
        });
      }
    });
    if (Object.keys(chartMeta.sheets).length) {
      const hs = wb.addWorksheet('_ol_charts', { state: 'veryHidden' });
      hs.getCell('A1').value = JSON.stringify(chartMeta);
    }
    const buf = await wb.xlsx.writeBuffer();
    return new Blob([buf], { type: OL.FILE_TYPES.excel.mime });
  }

  /* ---------- CSV ---------- */
  function parseCSV(text) {
    const delim = (text.split('\n')[0].match(/\t/g) || []).length > (text.split('\n')[0].match(/,/g) || []).length ? '\t' : ',';
    const rows = [];
    let row = [], f = '', q = false;
    for (let i = 0; i < text.length; i++) {
      const ch = text[i];
      if (q) {
        if (ch === '"') { if (text[i + 1] === '"') { f += '"'; i++; } else q = false; }
        else f += ch;
      } else if (ch === '"' && f === '') q = true;
      else if (ch === delim) { row.push(f); f = ''; }
      else if (ch === '\n') { row.push(f); rows.push(row); row = []; f = ''; }
      else if (ch !== '\r') f += ch;
    }
    if (f !== '' || row.length) { row.push(f); rows.push(row); }
    return rows;
  }
  function toCSV(sh, displayFn) {
    const ext = sh.dataExtent();
    const lines = [];
    for (let r = 0; r < ext.rows; r++) {
      const cells = [];
      for (let c = 0; c < ext.cols; c++) {
        const t = displayFn(r, c);
        cells.push(/[",\n\r]/.test(t) ? '"' + t.replace(/"/g, '""') + '"' : t);
      }
      lines.push(cells.join(','));
    }
    return '﻿' + lines.join('\r\n') + '\r\n';
  }

  OL.xl = { Sheet, KC, intern, patchStyle, loadXlsx, saveXlsx, parseCSV, toCSV, CF_STYLE, styleFromX, styleToX };
})();
