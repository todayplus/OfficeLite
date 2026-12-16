/* 오피스 라이트 — 스프레드시트(Excel) 편집기 : 그리드 · 선택 · 편집 · 클립보드 · 실행 취소 */
(function () {
  'use strict';
  const OL = window.OL;
  const h = OL.h;
  const KC = 16384;
  const F = () => OL.F;
  const PTPX = 96 / 72;

  const BORDER_CSS = { thin: '1px solid', hair: '1px dotted', dotted: '1px dotted', dashed: '1px dashed', dashDot: '1px dashed', dashDotDot: '1px dashed', medium: '2px solid', mediumDashed: '2px dashed', mediumDashDot: '2px dashed', mediumDashDotDot: '2px dashed', slantDashDot: '2px dashed', thick: '3px solid', double: '3px double' };
  const measureCtx = document.createElement('canvas').getContext('2d');
  const measureCache = new Map();
  function textWidth(text, font) {
    const k = font + '|' + text;
    let w = measureCache.get(k);
    if (w === undefined) {
      if (measureCache.size > 20000) measureCache.clear();
      measureCtx.font = font;
      w = measureCtx.measureText(text).width;
      measureCache.set(k, w);
    }
    return w;
  }
  function general(v) {
    if (Number.isInteger(v) && Math.abs(v) < 1e11) return String(v);
    const a = Math.abs(v);
    if (a >= 1e11 || (a < 1e-9 && a !== 0)) return v.toExponential(5).replace(/\.?0+e/, 'E').replace('e', 'E').replace(/E\+?/, 'E+').replace('E+-', 'E-');
    return String(parseFloat(v.toPrecision(10)));
  }
  OL.xlGeneral = general;

  class ExcelEditor {
    constructor(tab) {
      this.type = 'excel';
      this.tab = tab;
      this.sheets = [new OL.xl.Sheet('Sheet1')];
      this.si = 0;
      this.sel = { ar: 0, ac: 0, r1: 0, c1: 0, r2: 0, c2: 0 };
      this.zoom = 1;
      this.editing = null;
      this.undoStack = []; this.redoStack = []; this.txn = null;
      this.VR = 200; this.VC = 26;
      this.dispCache = new WeakMap();
      this.chartObjs = new Map();
      this.build();
      this.renderSoon = OL.raf(() => this.render());
      this.recalc();
    }
    get sh() { return this.sheets[this.si]; }

    /* ================= DOM ================= */
    build() {
      this.el = h('div', { class: 'doc-view excel-view' });
      this.nameBox = h('input', { class: 'xl-name', spellcheck: 'false', title: '이름 상자 — 주소를 입력하고 Enter (예: B3, A1:D10)' });
      this.fx = h('textarea', { class: 'xl-fx', rows: 1, spellcheck: 'false', placeholder: '' });
      this.fxBtn = h('button', { class: 'icon-btn xl-fxbtn', title: '함수 삽입', html: OL.icon('fx'), onclick: () => this.functionDialog() });
      const fbar = h('div', { class: 'xl-fbar' }, this.nameBox, this.fxBtn, this.fx);
      this.mainEl = h('div', { class: 'xl-main' });
      this.spacer = h('div', { class: 'xl-spacer' });
      this.scroller = h('div', { class: 'xl-scroller' }, this.spacer);
      this.canvas = h('div', { class: 'xl-canvas', tabindex: '-1' });
      const P = (cls) => h('div', { class: 'xl-pane ' + cls });
      this.panes = { corner: P('pc'), top: P('pt'), left: P('pl'), main: P('pm') };
      this.objs = h('div', { class: 'xl-objs' });
      this.hdr = { corner: h('div', { class: 'xl-hc', title: '전체 선택' }), colF: h('div', { class: 'xl-hcol' }), colS: h('div', { class: 'xl-hcol' }), rowF: h('div', { class: 'xl-hrow' }), rowS: h('div', { class: 'xl-hrow' }) };
      this.ed = h('textarea', { class: 'xl-ed', spellcheck: 'false', autocomplete: 'off', wrap: 'off' });
      this.acEl = h('div', { class: 'xl-ac', hidden: true });
      this.tipEl = h('div', { class: 'xl-tip', hidden: true });
      this.canvas.append(this.panes.main, this.panes.left, this.panes.top, this.panes.corner, this.objs, this.hdr.colS, this.hdr.colF, this.hdr.rowS, this.hdr.rowF, this.hdr.corner, this.ed, this.acEl, this.tipEl);
      this.mainEl.append(this.scroller, this.canvas);
      this.tabsEl = h('div', { class: 'xl-tabs' });
      this.el.append(fbar, this.mainEl, this.tabsEl);
      this.bind();
      this.renderTabs();
    }

    /* ================= geometry ================= */
    colW(c, sh) { sh = sh || this.sh; if (sh.hiddenC.has(c)) return 0; const w = sh.colW.get(c); return w == null ? sh.defW : w; }
    rowH(r, sh) { sh = sh || this.sh; if (sh.hiddenR.has(r) || sh.fHidden.has(r)) return 0; const v = sh.rowH.get(r); return v == null ? sh.defH : v; }
    invalidateGeo() { this._geo = null; }
    geo() {
      if (this._geo) return this._geo;
      const sh = this.sh, ext = sh.extent();
      this.VR = Math.max(this.VR, ext.rows + 60, 100, sh.freeze.r + 50);
      this.VC = Math.max(this.VC, ext.cols + 6, 26, sh.freeze.c + 20);
      const rowY = new Float64Array(this.VR + 1), colX = new Float64Array(this.VC + 1);
      for (let r = 0; r < this.VR; r++) rowY[r + 1] = rowY[r] + this.rowH(r);
      for (let c = 0; c < this.VC; c++) colX[c + 1] = colX[c] + this.colW(c);
      this._geo = { rowY, colX };
      return this._geo;
    }
    ensureVisibleExtent(r, c) {
      let grow = false;
      if (r >= this.VR - 5) { this.VR = r + 200; grow = true; }
      if (c >= this.VC - 3) { this.VC = c + 20; grow = true; }
      if (grow) this.invalidateGeo();
    }
    rowAt(y) {
      const a = this.geo().rowY;
      let lo = 0, hi = this.VR - 1;
      if (y <= 0) return 0;
      while (lo < hi) { const m = (lo + hi + 1) >> 1; if (a[m] <= y) lo = m; else hi = m - 1; }
      while (lo > 0 && a[lo + 1] === a[lo]) lo--;
      return lo;
    }
    colAt(x) {
      const a = this.geo().colX;
      let lo = 0, hi = this.VC - 1;
      if (x <= 0) return 0;
      while (lo < hi) { const m = (lo + hi + 1) >> 1; if (a[m] <= x) lo = m; else hi = m - 1; }
      while (lo > 0 && a[lo + 1] === a[lo]) lo--;
      return lo;
    }
    // canvas point → sheet cell (also returns region)
    hit(px, py) {
      const g = this.geo(), z = this.zoom, sh = this.sh;
      const RW = this.RW, CH = this.CH;
      const fr = sh.freeze.r, fc = sh.freeze.c;
      const FW = g.colX[fc] * z, FH = g.rowY[fr] * z;
      const sx = this.scroller.scrollLeft, sy = this.scroller.scrollTop;
      const x = px < RW + FW ? (px - RW) / z : (px - RW - FW + g.colX[fc] * z + sx) / z;
      const y = py < CH + FH ? (py - CH) / z : (py - CH - FH + g.rowY[fr] * z + sy) / z;
      return { r: this.rowAt(y), c: this.colAt(x), x, y, inColHdr: py < CH, inRowHdr: px < RW };
    }
    // sheet rect → canvas rect (taking the pane into account)
    cellRect(r1, c1, r2, c2) {
      const g = this.geo(), z = this.zoom, sh = this.sh;
      const fr = sh.freeze.r, fc = sh.freeze.c;
      const FW = g.colX[fc] * z, FH = g.rowY[fr] * z;
      const sx = this.scroller.scrollLeft, sy = this.scroller.scrollTop;
      const X = (c) => (c < fc ? this.RW + g.colX[c] * z : this.RW + FW + g.colX[c] * z - g.colX[fc] * z - sx);
      const Y = (r) => (r < fr ? this.CH + g.rowY[r] * z : this.CH + FH + g.rowY[r] * z - g.rowY[fr] * z - sy);
      const x = X(c1), y = Y(r1);
      return { x, y, w: (g.colX[c2 + 1] - g.colX[c1]) * z, h: (g.rowY[r2 + 1] - g.rowY[r1]) * z };
    }

    /* ================= display ================= */
    valueOf(cell) { if (!cell) return null; return cell.f != null ? cell.cv : cell.v; }
    display(cell) {
      if (!cell) return { t: '', a: 'l' };
      let d = this.dispCache.get(cell);
      if (d) return d;
      const v = this.valueOf(cell);
      const nf = cell.s && cell.s.nf;
      let t = '', a = 'l';
      if (v == null) t = '';
      else if (v instanceof OL.F.FErr) { t = v.code === '#CIRC!' ? '0' : v.code; a = 'c'; }
      else if (typeof v === 'boolean') { t = v ? 'TRUE' : 'FALSE'; a = 'c'; }
      else if (typeof v === 'number') {
        a = 'r';
        if (!nf || nf === 'General') t = general(v);
        else { try { t = window.SSF ? SSF.format(nf, v) : general(v); } catch (e) { t = general(v); } }
        if (/^\s*#+\s*$/.test(t)) t = '';
      } else {
        t = String(v);
        if (nf && nf.includes('@') && nf !== '@' && window.SSF) { try { t = SSF.format(nf, t); } catch (e) {} }
      }
      d = { t, a };
      this.dispCache.set(cell, d);
      return d;
    }
    text(r, c, sh) { const cell = (sh || this.sh).get(r, c); return this.display(cell).t; }
    rawInput(cell) {
      if (!cell) return '';
      if (cell.f != null) return '=' + cell.f;
      const v = cell.v;
      if (v == null) return '';
      if (v instanceof OL.F.FErr) return v.code;
      if (typeof v === 'boolean') return v ? 'TRUE' : 'FALSE';
      if (typeof v === 'number') {
        const nf = (cell.s && cell.s.nf) || '';
        if (/[ymd]/i.test(nf) && !/\[/.test(nf) && v > 0 && v < 2958466) { const d = F().serialToDate(v); const p = (n) => String(n).padStart(2, '0'); const ds = `${d.getFullYear()}-${p(d.getMonth() + 1)}-${p(d.getDate())}`; return /h/i.test(nf) ? ds + ` ${p(d.getHours())}:${p(d.getMinutes())}` : ds; }
        if (/h/i.test(nf) && v < 1) { const s = Math.round(v * 86400); return `${Math.floor(s / 3600)}:${String(Math.floor((s % 3600) / 60)).padStart(2, '0')}`; }
        if (/%/.test(nf)) return parseFloat((v * 100).toPrecision(12)) + '%';
        return String(parseFloat(v.toPrecision(15)));
      }
      const s = String(v);
      if (/^[=+\-]/.test(s) || (!isNaN(parseFloat(s)) && isFinite(s))) return "'" + s;
      return s;
    }

    /* ================= rendering ================= */
    render() {
      if (!this.el.isConnected || this.el.offsetParent === null) return;
      const sbw = this.scroller.offsetWidth - this.scroller.clientWidth, sbh = this.scroller.offsetHeight - this.scroller.clientHeight;
      if (this._sbw !== sbw || this._sbh !== sbh) { this._sbw = sbw; this._sbh = sbh; this.canvas.style.right = sbw + 'px'; this.canvas.style.bottom = sbh + 'px'; }
      const sh = this.sh, z = this.zoom;
      const g = this.geo();
      const zz = OL.clamp(z, 0.75, 1.6);
      const W = this.canvas.clientWidth, H = this.canvas.clientHeight;
      this.CH = Math.round(21 * zz);
      const fr = sh.freeze.r, fc = sh.freeze.c;
      const FW = g.colX[fc] * z, FH = g.rowY[fr] * z;
      const sy0 = this.scroller.scrollTop;
      const approxLast = this.rowAt((g.rowY[fr] * z + sy0 + H) / z);
      this.RW = Math.round((Math.max(3, String(approxLast + 1).length) * 7.6 + 14) * zz);
      const RW = this.RW, CH = this.CH;
      // spacer (scroll area)
      const totalW = RW + FW + (g.colX[this.VC] - g.colX[fc]) * z + 40;
      const totalH = CH + FH + (g.rowY[this.VR] - g.rowY[fr]) * z + 40;
      if (this._spW !== totalW || this._spH !== totalH) { this.spacer.style.width = totalW + 'px'; this.spacer.style.height = totalH + 'px'; this._spW = totalW; this._spH = totalH; }
      const sx = this.scroller.scrollLeft, sy = this.scroller.scrollTop;
      const mx0 = g.colX[fc] * z + sx, my0 = g.rowY[fr] * z + sy;
      const mainW = Math.max(0, W - RW - FW), mainH = Math.max(0, H - CH - FH);
      const rowsIn = (y0, y1, from) => { const out = []; for (let r = Math.max(from, this.rowAt(y0)); r < this.VR; r++) { if (g.rowY[r] >= y1) break; if (g.rowY[r + 1] > g.rowY[r]) out.push(r); } return out; };
      const colsIn = (x0, x1, from) => { const out = []; for (let c = Math.max(from, this.colAt(x0)); c < this.VC; c++) { if (g.colX[c] >= x1) break; if (g.colX[c + 1] > g.colX[c]) out.push(c); } return out; };
      const rowsM = rowsIn(my0 / z, (my0 + mainH) / z, fr);
      const colsM = colsIn(mx0 / z, (mx0 + mainW) / z, fc);
      const rowsF = []; for (let r = 0; r < fr; r++) if (this.rowH(r)) rowsF.push(r);
      const colsF = []; for (let c = 0; c < fc; c++) if (this.colW(c)) colsF.push(c);
      // grow virtual area when near the end
      if (rowsM.length && rowsM[rowsM.length - 1] > this.VR - 30) { this.VR += 300; this.invalidateGeo(); this.renderSoon(); }
      if (colsM.length && colsM[colsM.length - 1] > this.VC - 4) { this.VC += 15; this.invalidateGeo(); this.renderSoon(); }
      this.view = { rowsM, colsM, rowsF, colsF, mx0, my0, FW, FH, mainW, mainH };
      this.cfPrep(rowsF.concat(rowsM), colsF.concat(colsM));
      const fontPx = 11 * PTPX * z;
      const place = (el, l, t, w, hh) => { el.style.cssText = `left:${l}px;top:${t}px;width:${w}px;height:${hh}px;font-size:${fontPx}px`; };
      place(this.panes.corner, RW, CH, FW, FH);
      place(this.panes.top, RW + FW, CH, mainW, FH);
      place(this.panes.left, RW, CH + FH, FW, mainH);
      place(this.panes.main, RW + FW, CH + FH, mainW, mainH);
      this.panes.corner.innerHTML = fr && fc ? this.paneHTML(rowsF, colsF, 0, 0) : '';
      this.panes.top.innerHTML = fr ? this.paneHTML(rowsF, colsM, mx0, 0) : '';
      this.panes.left.innerHTML = fc ? this.paneHTML(rowsM, colsF, 0, my0) : '';
      this.panes.main.innerHTML = this.paneHTML(rowsM, colsM, mx0, my0);
      this.canvas.classList.toggle('has-freeze', !!(fr || fc));
      // headers
      const hfs = 11 * zz;
      const sel = this.sel;
      const selC = (c) => c >= sel.c1 && c <= sel.c2, selR = (r) => r >= sel.r1 && r <= sel.r2;
      const fullCol = sel.full === 'col' || sel.full === 'all', fullRow = sel.full === 'row' || sel.full === 'all';
      const colHTML = (cols, ox) => cols.map((c) => `<div class="hc${selC(c) ? (fullCol ? ' sel full' : ' sel') : ''}" data-c="${c}" style="left:${g.colX[c] * z - ox}px;width:${this.colW(c) * z}px">${F().colName(c)}</div>`).join('');
      const rowHTML = (rows, oy) => rows.map((r) => `<div class="hr${selR(r) ? (fullRow ? ' sel full' : ' sel') : ''}${sh.fHidden.size && sh.filter && r > sh.filter.r1 && r <= sh.filter.r2 ? ' filt' : ''}" data-r="${r}" style="top:${g.rowY[r] * z - oy}px;height:${this.rowH(r) * z}px">${r + 1}</div>`).join('');
      this.hdr.corner.style.cssText = `width:${RW}px;height:${CH}px`;
      this.hdr.colF.style.cssText = `left:${RW}px;width:${FW}px;height:${CH}px;font-size:${hfs}px`;
      this.hdr.colS.style.cssText = `left:${RW + FW}px;width:${mainW}px;height:${CH}px;font-size:${hfs}px`;
      this.hdr.rowF.style.cssText = `top:${CH}px;width:${RW}px;height:${FH}px;font-size:${hfs}px`;
      this.hdr.rowS.style.cssText = `top:${CH + FH}px;width:${RW}px;height:${mainH}px;font-size:${hfs}px`;
      this.hdr.colF.innerHTML = colHTML(colsF, 0);
      this.hdr.colS.innerHTML = colHTML(colsM, mx0);
      this.hdr.rowF.innerHTML = rowHTML(rowsF, 0);
      this.hdr.rowS.innerHTML = rowHTML(rowsM, my0);
      // objects
      this.objs.style.cssText = `left:${RW}px;top:${CH}px;width:${FW + mainW}px;height:${FH + mainH}px`;
      this.placeObjects(sx, sy);
      this.positionEditor();
      this.syncBars();
    }
    paneHTML(rows, cols, ox, oy) {
      if (!rows.length || !cols.length) return '';
      const sh = this.sh, g = this.geo(), z = this.zoom;
      const r0 = rows[0], r1 = rows[rows.length - 1], c0 = cols[0], c1 = cols[cols.length - 1];
      const covered = new Set();
      let out = '';
      // merged cells
      for (const m of sh.merges) {
        if (m.r2 < r0 || m.r1 > r1 || m.c2 < c0 || m.c1 > c1) continue;
        for (let r = m.r1; r <= m.r2; r++) for (let c = m.c1; c <= m.c2; c++) covered.add(r * KC + c);
        const x = g.colX[m.c1] * z - ox, y = g.rowY[m.r1] * z - oy;
        const w = (g.colX[m.c2 + 1] - g.colX[m.c1]) * z, hh = (g.rowY[m.r2 + 1] - g.rowY[m.r1]) * z;
        if (w <= 0 || hh <= 0) continue;
        out += this.cellHTML(m.r1, m.c1, sh.get(m.r1, m.c1), x, y, w, hh, true, null, m);
      }
      const grid = sh.showGrid;
      for (const r of rows) {
        const y = g.rowY[r] * z - oy, hh = this.rowH(r) * z;
        let skipUntil = -1;
        for (let ci = 0; ci < cols.length; ci++) {
          const c = cols[ci];
          const k = r * KC + c;
          if (covered.has(k)) continue;
          const x = g.colX[c] * z - ox, w = this.colW(c) * z;
          const cell = sh.get(r, c);
          if (c <= skipUntil && !cell) { out += grid ? `<div class="c e" style="left:${x}px;top:${y}px;width:${w}px;height:${hh}px;box-shadow:none"></div>` : ''; continue; }
          let ow = null;
          if (cell && !(cell.s && cell.s.wrap)) {
            const d = this.display(cell);
            if (d.a === 'r' && d.t && typeof this.valueOf(cell) === 'number' && !this.sh.mergeAt(r, c)) {
              const tw = textWidth(d.t, this.fontOf(cell.s)) + 5;
              if (tw > w) { out += this.cellHTML(r, c, Object.assign({}, cell, { _hash: Math.max(1, Math.floor((w - 5) / Math.max(4, textWidth('#', this.fontOf(cell.s))))) }), x, y, w, hh, false, null); continue; }
            }
            const halign = (cell.s && cell.s.h) || (d.a === 'l' ? 'left' : d.a === 'r' ? 'right' : 'center');
            if (d.t && d.a === 'l' && halign === 'left' && !/\n/.test(d.t)) {
              const tw = textWidth(d.t, this.fontOf(cell.s)) + 6;
              if (tw > w) {
                let ww = w, cc = c + 1;
                while (ww < tw && cc < this.VC && cc - c < 40) { const nx = sh.get(r, cc); if ((nx && (nx.v != null || nx.f != null)) || covered.has(r * KC + cc) || sh.mergeAt(r, cc)) break; ww += this.colW(cc) * z; cc++; }
                if (ww > w) { ow = ww; skipUntil = cc - 1; }
              }
            }
          }
          if (!cell && !grid) continue;
          out += this.cellHTML(r, c, cell, x, y, w, hh, false, ow);
        }
      }
      // filter buttons
      if (sh.filter && rows.includes(sh.filter.r1)) {
        const fy = g.rowY[sh.filter.r1] * z - oy, fh = this.rowH(sh.filter.r1) * z;
        for (let c = Math.max(sh.filter.c1, c0); c <= Math.min(sh.filter.c2, c1); c++) {
          if (!this.colW(c)) continue;
          const on = sh.filter.crit && sh.filter.crit[c];
          const s = Math.min(18, fh - 2) ;
          out += `<div class="fbtn${on ? ' on' : ''}" data-fc="${c}" style="left:${g.colX[c + 1] * z - ox - s - 1}px;top:${fy + fh - s - 1}px;width:${s}px;height:${s}px"></div>`;
        }
      }
      // selection
      out += this.selHTML(ox, oy);
      return out;
    }
    fontOf(s) {
      const size = ((s && s.size) || 11) * PTPX * this.zoom;
      return `${s && s.i ? 'italic ' : ''}${s && s.b ? 'bold ' : ''}${size}px ${OL.fontStack(s && s.font)}`;
    }
    cellHTML(r, c, cell, x, y, w, hh, merged, ow, m) {
      const s = cell && cell.s;
      const d = this.display(cell);
      const cf = this.cfFor(r, c, cell);
      let st = `left:${x}px;top:${y}px;width:${(ow || w)}px;height:${hh}px;`;
      let cls = 'c';
      const fill = (cf && cf.fill) || (s && s.fill);
      if (fill) { st += `background:${fill};`; cls += ' f'; }
      else if (ow) st += 'background:var(--xl-bg);';
      if (!this.sh.showGrid) cls += ' ng';
      if (ow) cls += ' ov';
      if (merged) cls += ' m';
      if (s) {
        if (s.font) st += `font-family:${OL.fontStack(s.font)};`;
        if (s.size) st += `font-size:${s.size * PTPX * this.zoom}px;`;
        if (s.b || (cf && cf.b)) st += 'font-weight:bold;';
        if (s.i) st += 'font-style:italic;';
        if (s.u || s.s) st += `text-decoration:${s.u ? 'underline' : ''} ${s.s ? 'line-through' : ''};`;
        if (s.bt) st += 'border-top:' + this.bcss(s.bt) + ';';
        if (s.bl) st += 'border-left:' + this.bcss(s.bl) + ';';
        if (s.br) st += 'border-right:' + this.bcss(s.br) + ';';
        if (s.bb) st += 'border-bottom:' + this.bcss(s.bb) + ';';
      } else if (cf && cf.b) st += 'font-weight:bold;';
      if (merged && m) {
        // borders of merged area: take from right/bottom edge cells too
        const rb = this.sh.get(m.r1, m.c2), bb = this.sh.get(m.r2, m.c1);
        if (rb && rb.s && rb.s.br && !(s && s.br)) st += 'border-right:' + this.bcss(rb.s.br) + ';';
        if (bb && bb.s && bb.s.bb && !(s && s.bb)) st += 'border-bottom:' + this.bcss(bb.s.bb) + ';';
      }
      const color = (cf && cf.color) || (s && s.color) || (cell && cell.link ? '#0563c1' : null);
      if (color) st += `color:${color};`;
      const ha = (s && s.h) || (d.a === 'r' ? 'right' : d.a === 'c' ? 'center' : 'left');
      const va = (s && s.v) || 'bottom';
      cls += ' h' + ha[0] + ' v' + va[0];
      if (s && s.wrap) cls += ' w';
      if (s && s.indent) st += `padding-left:${s.indent * 9 * this.zoom + 2}px;`;
      if (cell && cell.link) cls += ' lnk';
      let inner = cell && cell._hash ? '#'.repeat(cell._hash) : OL.esc(d.t);
      if (cf && cf.bar != null) inner = `<span class="bar" style="width:${Math.round(cf.bar * 100)}%;background:${cf.barColor}"></span>` + inner;
      if (cell && cell.note) inner += '<i class="nt"></i>';
      const title = cell && cell.note ? ` title="${OL.esc(cell.note)}"` : d.t.length > 40 && !ow && !(s && s.wrap) ? ` title="${OL.esc(d.t.slice(0, 300))}"` : '';
      return `<div class="${cls}" style="${st}"${title}><span class="t">${inner}</span></div>`;
    }
    bcss(v) { const [sty, col] = v.split(' '); return (BORDER_CSS[sty] || '1px solid') + ' ' + (col || '#000'); }
    selHTML(ox, oy) {
      const g = this.geo(), z = this.zoom, sel = this.sel;
      let out = '';
      const box = (r1, c1, r2, c2, cls, extra) => {
        const x = g.colX[c1] * z - ox, y = g.rowY[r1] * z - oy;
        const w = (g.colX[Math.min(c2 + 1, this.VC)] - g.colX[c1]) * z, hh = (g.rowY[Math.min(r2 + 1, this.VR)] - g.rowY[r1]) * z;
        return `<div class="${cls}" style="left:${x}px;top:${y}px;width:${w}px;height:${hh}px${extra || ''}"></div>`;
      };
      // copy marquee
      if (this.clip && this.clip.si === this.si && this.clip.marquee) { const k = this.clip; out += box(k.r1, k.c1, k.r2, k.c2, 'marq'); }
      // formula reference highlights
      if (this.refBoxes) this.refBoxes.forEach((b) => { out += box(b.r1, b.c1, Math.min(b.r2, this.VR - 1), Math.min(b.c2, this.VC - 1), 'refbox', `;border-color:${b.color};background:${b.color}1a`); });
      if (this.selObj) return out;
      const r2 = Math.min(sel.r2, this.VR - 1), c2 = Math.min(sel.c2, this.VC - 1);
      const multi = sel.r1 !== r2 || sel.c1 !== c2;
      const am = this.sh.mergeAt(sel.ar, sel.ac) || { r1: sel.ar, c1: sel.ac, r2: sel.ar, c2: sel.ac };
      if (multi) {
        // tint everything but the active cell
        if (am.r1 > sel.r1) out += box(sel.r1, sel.c1, am.r1 - 1, c2, 'stint');
        if (am.r2 < r2) out += box(am.r2 + 1, sel.c1, r2, c2, 'stint');
        if (am.c1 > sel.c1) out += box(am.r1, sel.c1, am.r2, am.c1 - 1, 'stint');
        if (am.c2 < c2) out += box(am.r1, am.c2 + 1, am.r2, c2, 'stint');
      }
      out += box(sel.r1, sel.c1, r2, c2, 'sbox' + (this.editing ? ' editing' : ''));
      if (!this.editing) {
        const fx = g.colX[c2 + 1] * z - ox, fy = g.rowY[r2 + 1] * z - oy;
        out += `<div class="fillh" style="left:${fx - 4}px;top:${fy - 4}px"></div>`;
      }
      if (this.fillPreview) { const p = this.fillPreview; out += box(p.r1, p.c1, p.r2, p.c2, 'fillbox'); }
      if (!multi || true) {
        const dv = this.sh.dv.get(sel.ar * KC + sel.ac);
        if (dv && !this.editing) {
          const x = g.colX[am.c2 + 1] * z - ox, y = g.rowY[am.r1] * z - oy, hh = (g.rowY[am.r2 + 1] - g.rowY[am.r1]) * z;
          out += `<div class="dvbtn" style="left:${x + 1}px;top:${y + hh - 18}px"></div>`;
        }
      }
      return out;
    }
    syncBars() {
      const sel = this.sel;
      if (document.activeElement !== this.nameBox) this.nameBox.value = sel.r1 === sel.r2 && sel.c1 === sel.c2 ? F().addr(sel.ar, sel.ac) : (sel.full === 'col' ? F().colName(sel.c1) + ':' + F().colName(sel.c2) : sel.full === 'row' ? sel.r1 + 1 + ':' + (sel.r2 + 1) : F().rangeAddr(sel.r1, sel.c1, sel.r2, sel.c2));
      if (!this.editing && document.activeElement !== this.fx) {
        const cell = this.sh.get(sel.ar, sel.ac);
        const raw = this.rawInput(cell);
        this.fx.value = raw.startsWith("'") && !(cell && typeof cell.v === 'string' && cell.v.startsWith("'")) ? raw.slice(1) : raw;
      }
    }

    /* ================= events ================= */
    bind() {
      this.scroller.addEventListener('scroll', () => { this.renderSoon(); });
      this.canvas.addEventListener('wheel', (e) => {
        if (e.target.closest('.xl-ac')) return;
        e.preventDefault();
        if (e.ctrlKey || e.metaKey) { this.setZoom(this.zoom * (e.deltaY < 0 ? 1.1 : 1 / 1.1)); OL.emit('status'); return; }
        const k = e.deltaMode === 1 ? 40 : e.deltaMode === 2 ? this.canvas.clientHeight : 1;
        if (e.shiftKey && !e.deltaX) this.scroller.scrollLeft += e.deltaY * k;
        else { this.scroller.scrollTop += e.deltaY * k; this.scroller.scrollLeft += e.deltaX * k; }
      }, { passive: false });
      this.canvas.addEventListener('mousedown', (e) => this.onMouseDown(e));
      this.canvas.addEventListener('dblclick', (e) => this.onDblClick(e));
      this.canvas.addEventListener('contextmenu', (e) => this.onContext(e));
      this.canvas.addEventListener('mousemove', (e) => this.onHover(e));
      this.ed.addEventListener('keydown', (e) => this.onKey(e));
      this.ed.addEventListener('input', () => this.onEdInput());
      this.ed.addEventListener('compositionstart', () => { if (!this.editing) this.beginEdit('enter', ''); });
      this.ed.addEventListener('copy', (e) => { if (!this.editing) { e.preventDefault(); this.copy(e.clipboardData, false); } });
      this.ed.addEventListener('cut', (e) => { if (!this.editing) { e.preventDefault(); this.copy(e.clipboardData, true); } });
      this.ed.addEventListener('paste', (e) => { if (!this.editing) { e.preventDefault(); this.pasteFrom(e.clipboardData); } });
      this.ed.addEventListener('blur', () => { setTimeout(() => { if (this.editing && document.activeElement !== this.ed && document.activeElement !== this.fx && !this.el.contains(document.activeElement) && !OL.modalOpen()) { /* keep editing state */ } }, 0); });
      this.fx.addEventListener('focus', () => { if (!this.editing) { this.beginEdit('edit', this.fx.value, true); } this.editing.viaFx = true; });
      this.fx.addEventListener('input', () => { if (this.editing) { this.ed.value = this.fx.value; this.updateEditor(); } });
      this.fx.addEventListener('keydown', (e) => {
        if (e.isComposing || e.keyCode === 229) return;
        if (e.key === 'Enter' && !e.altKey) { e.preventDefault(); this.commitEdit(); this.move(e.shiftKey ? -1 : 1, 0); this.focus(); }
        else if (e.key === 'Escape') { e.preventDefault(); this.cancelEdit(); this.focus(); }
        else if (e.key === 'Tab') { e.preventDefault(); this.commitEdit(); this.move(0, e.shiftKey ? -1 : 1); this.focus(); }
      });
      this.nameBox.addEventListener('keydown', (e) => {
        if (e.key === 'Enter') { e.preventDefault(); this.gotoAddress(this.nameBox.value); this.focus(); }
        if (e.key === 'Escape') { this.syncBars(); this.focus(); }
      });
      this.nameBox.addEventListener('focus', () => this.nameBox.select());
      new ResizeObserver(() => { this.renderSoon(); }).observe(this.mainEl);
      this.objs.addEventListener('mousedown', (e) => this.onObjMouseDown(e));
      this.objs.addEventListener('dblclick', (e) => { const o = e.target.closest('.xl-obj'); if (o && o.dataset.kind === 'chart') this.editChart(o.dataset.id); });
      this.objs.addEventListener('contextmenu', (e) => { const o = e.target.closest('.xl-obj'); if (o) { e.preventDefault(); e.stopPropagation(); this.objMenu(o, e); } });
    }
    focus() { if (!this.editing) { this.ed.value = ''; } this.ed.focus({ preventScroll: true }); }
    isActive() { return OL.app && OL.app.activeTab() === this.tab; }

    onHover(e) {
      if (this._drag) return;
      const rect = this.canvas.getBoundingClientRect();
      const px = e.clientX - rect.left, py = e.clientY - rect.top;
      let cur = '';
      if (py < this.CH && px > this.RW) { const b = this.colBorderAt(px); if (b != null) cur = 'col-resize'; }
      else if (px < this.RW && py > this.CH) { const b = this.rowBorderAt(py); if (b != null) cur = 'row-resize'; }
      else if (e.target.classList.contains('fillh')) cur = 'crosshair';
      this.canvas.style.cursor = cur;
      if (e.ctrlKey && e.target.closest('.lnk')) this.canvas.style.cursor = 'pointer';
    }
    colBorderAt(px) {
      const h1 = this.hit(px - 4, 1), h2 = this.hit(px + 4, 1);
      if (h1.c !== h2.c) return h1.c;
      return null;
    }
    rowBorderAt(py) {
      const a = this.hit(1, py - 3), b = this.hit(1, py + 3);
      if (a.r !== b.r) return a.r;
      return null;
    }
    onMouseDown(e) {
      if (e.button === 2) {
        const rect = this.canvas.getBoundingClientRect();
        const ht = this.hit(e.clientX - rect.left, e.clientY - rect.top);
        const inSel = ht.r >= this.sel.r1 && ht.r <= this.sel.r2 && ht.c >= this.sel.c1 && ht.c <= this.sel.c2;
        if (!inSel && !ht.inColHdr && !ht.inRowHdr) { this.selectCell(ht.r, ht.c); }
        else if (!inSel && ht.inColHdr) this.selectCols(ht.c, ht.c);
        else if (!inSel && ht.inRowHdr) this.selectRows(ht.r, ht.r);
        return;
      }
      if (e.button !== 0) return;
      const t = e.target;
      this.deselectObj();
      if (t.classList.contains('fbtn')) { e.preventDefault(); this.filterMenu(+t.dataset.fc, t); return; }
      if (t.classList.contains('dvbtn')) { e.preventDefault(); this.dvMenu(t); return; }
      const rect = this.canvas.getBoundingClientRect();
      const px = e.clientX - rect.left, py = e.clientY - rect.top;
      const ht = this.hit(px, py);
      e.preventDefault();
      // formula point mode
      if (this.editing && this.pointModeOK()) {
        if (ht.inColHdr || ht.inRowHdr) return;
        this.startPoint(ht, e);
        return;
      }
      if (this.editing) this.commitEdit();
      if (px < this.RW && py < this.CH) { this.selectAll(); this.focus(); return; }
      if (py < this.CH) {
        const b = this.colBorderAt(px);
        if (b != null) { this.startResize('col', b, e); return; }
        if (e.shiftKey) this.selectCols(this.sel.ac, ht.c); else this.selectCols(ht.c, ht.c);
        this.dragSelect(e, 'col', ht.c);
        this.focus();
        return;
      }
      if (px < this.RW) {
        const b = this.rowBorderAt(py);
        if (b != null) { this.startResize('row', b, e); return; }
        if (e.shiftKey) this.selectRows(this.sel.ar, ht.r); else this.selectRows(ht.r, ht.r);
        this.dragSelect(e, 'row', ht.r);
        this.focus();
        return;
      }
      if (t.classList.contains('fillh')) { this.startFill(e); return; }
      if ((e.ctrlKey || e.metaKey) && t.closest('.lnk')) { const cell = this.sh.get(ht.r, ht.c); if (cell && cell.link) { OL.openExternal(cell.link); return; } }
      if (this.painter) { this.selectRange(this.sel.ar, this.sel.ac, ht.r, ht.c, ht.r, ht.c); }
      if (e.shiftKey) this.extendTo(ht.r, ht.c); else this.selectCell(ht.r, ht.c);
      this.dragSelect(e, 'cell');
      this.focus();
    }
    dragSelect(e, mode, anchor) {
      const rect = this.canvas.getBoundingClientRect();
      let lastEv = e, timer = null;
      const step = () => {
        const px = lastEv.clientX - rect.left, py = lastEv.clientY - rect.top;
        const W = this.canvas.clientWidth, H = this.canvas.clientHeight;
        let dx = 0, dy = 0;
        if (px > W - 10) dx = 20; else if (px < this.RW + 4 && mode !== 'row') dx = -20;
        if (py > H - 10) dy = 20; else if (py < this.CH + 4 && mode !== 'col') dy = -20;
        if (dx || dy) { this.scroller.scrollLeft += dx; this.scroller.scrollTop += dy; }
        const ht = this.hit(OL.clamp(px, this.RW + 1, W - 2), OL.clamp(py, this.CH + 1, H - 2));
        if (mode === 'col') this.selectCols(anchor, ht.c, true);
        else if (mode === 'row') this.selectRows(anchor, ht.r, true);
        else this.extendTo(ht.r, ht.c);
      };
      const mv = (ev) => { lastEv = ev; step(); };
      timer = setInterval(step, 60);
      const up = () => { clearInterval(timer); document.removeEventListener('mousemove', mv); document.removeEventListener('mouseup', up); this._drag = false; if (this.painter) this.applyPainter(); };
      this._drag = true;
      document.addEventListener('mousemove', mv);
      document.addEventListener('mouseup', up);
    }
    startResize(kind, idx, e) {
      const start = kind === 'col' ? e.clientX : e.clientY;
      const orig = kind === 'col' ? this.colW(idx) : this.rowH(idx);
      const targets = kind === 'col' && this.sel.full && idx >= this.sel.c1 && idx <= this.sel.c2 ? range(this.sel.c1, this.sel.c2) : kind === 'row' && this.sel.full && idx >= this.sel.r1 && idx <= this.sel.r2 ? range(this.sel.r1, this.sel.r2) : [idx];
      const guide = h('div', { class: 'xl-rguide ' + kind });
      this.canvas.appendChild(guide);
      let val = orig;
      const rect = this.canvas.getBoundingClientRect();
      const mv = (ev) => {
        val = Math.max(kind === 'col' ? 8 : 6, orig + ((kind === 'col' ? ev.clientX : ev.clientY) - start) / this.zoom);
        if (kind === 'col') guide.style.left = ev.clientX - rect.left + 'px'; else guide.style.top = ev.clientY - rect.top + 'px';
        guide.dataset.v = kind === 'col' ? `너비: ${Math.round(val)}px` : `높이: ${Math.round(val * 0.75 * 10) / 10}pt`;
      };
      const up = () => {
        document.removeEventListener('mousemove', mv); document.removeEventListener('mouseup', up); guide.remove(); this._drag = false;
        if (Math.abs(val - orig) < 1) return;
        this.tx(() => { targets.forEach((i) => (kind === 'col' ? this.sh.colW : this.sh.rowH).set(i, Math.round(val))); }, true);
      };
      this._drag = true;
      mv(e);
      document.addEventListener('mousemove', mv); document.addEventListener('mouseup', up);
    }
    onDblClick(e) {
      const rect = this.canvas.getBoundingClientRect();
      const px = e.clientX - rect.left, py = e.clientY - rect.top;
      if (py < this.CH && px > this.RW) { const b = this.colBorderAt(px); if (b != null) { this.autoFitCols(this.sel.full === 'col' && b >= this.sel.c1 && b <= this.sel.c2 ? range(this.sel.c1, this.sel.c2) : [b]); } return; }
      if (px < this.RW && py > this.CH) { const b = this.rowBorderAt(py); if (b != null) this.autoFitRows([b]); return; }
      if (px < this.RW || py < this.CH) return;
      if (e.target.closest('.fbtn,.dvbtn')) return;
      this.beginEdit('edit');
    }

    /* ================= selection ================= */
    normSel(r1, c1, r2, c2) {
      let a = Math.min(r1, r2), b = Math.min(c1, c2), cc = Math.max(r1, r2), d = Math.max(c1, c2);
      // expand to merges
      let changed = true, guard = 0;
      while (changed && guard++ < 20) {
        changed = false;
        for (const m of this.sh.merges) {
          if (m.r2 < a || m.r1 > cc || m.c2 < b || m.c1 > d) continue;
          if (m.r1 < a) { a = m.r1; changed = true; } if (m.c1 < b) { b = m.c1; changed = true; }
          if (m.r2 > cc) { cc = m.r2; changed = true; } if (m.c2 > d) { d = m.c2; changed = true; }
        }
      }
      return { r1: a, c1: b, r2: cc, c2: d };
    }
    selectCell(r, c, keep) {
      r = Math.max(0, r); c = Math.max(0, c);
      this.ensureVisibleExtent(r, c);
      const m = this.sh.mergeAt(r, c);
      if (m) { r = m.r1; c = m.c1; }
      const n = this.normSel(r, c, r, c);
      this.sel = { ar: r, ac: c, ...n };
      this.afterSelect(keep);
    }
    selectRange(ar, ac, r1, c1, r2, c2) {
      const n = this.normSel(r1, c1, r2, c2);
      this.sel = { ar, ac, ...n };
      this.afterSelect();
    }
    extendTo(r, c) {
      const s = this.sel;
      const n = this.normSel(s.ar, s.ac, r, c);
      this.sel = { ar: s.ar, ac: s.ac, ...n };
      this.afterSelect(true);
    }
    selectCols(a, b, keepActive) {
      const c1 = Math.min(a, b), c2 = Math.max(a, b);
      const rows = Math.max(this.sh.extent().rows, 1);
      this.sel = { ar: keepActive ? this.sel.ar : 0, ac: keepActive ? this.sel.ac : a, r1: 0, c1, r2: Math.max(rows - 1, this.VR - 1), c2, full: 'col' };
      this.afterSelect(true);
    }
    selectRows(a, b, keepActive) {
      const r1 = Math.min(a, b), r2 = Math.max(a, b);
      this.sel = { ar: keepActive ? this.sel.ar : a, ac: keepActive ? this.sel.ac : 0, r1, c1: 0, r2, c2: this.VC - 1, full: 'row' };
      this.afterSelect(true);
    }
    selectAll() { this.sel = { ar: 0, ac: 0, r1: 0, c1: 0, r2: this.VR - 1, c2: this.VC - 1, full: 'all' }; this.afterSelect(true); }
    afterSelect(noScroll) {
      if (!noScroll) this.scrollTo(this.sel.ar, this.sel.ac);
      this.renderSoon();
      OL.emit('status');
      OL.emit('ribbon-state');
    }
    // iteration bounds for "selection" (full rows/cols clamp to used area)
    selBounds() {
      const s = this.sel, ext = this.sh.extent();
      let { r1, c1, r2, c2 } = s;
      if (s.full === 'col' || s.full === 'all') r2 = Math.max(r1, Math.min(r2, ext.rows - 1));
      if (s.full === 'row' || s.full === 'all') c2 = Math.max(c1, Math.min(c2, ext.cols - 1));
      return { r1, c1, r2, c2 };
    }
    forSel(fn) { const b = this.selBounds(); for (let r = b.r1; r <= b.r2; r++) for (let c = b.c1; c <= b.c2; c++) fn(r, c); }
    scrollTo(r, c) {
      const g = this.geo(), z = this.zoom, sh = this.sh;
      const fr = sh.freeze.r, fc = sh.freeze.c;
      const W = this.canvas.clientWidth - (this.RW || 40) - g.colX[fc] * z, H = this.canvas.clientHeight - (this.CH || 22) - g.rowY[fr] * z;
      if (r >= fr) {
        const top = (g.rowY[r] - g.rowY[fr]) * z, bot = (g.rowY[r + 1] - g.rowY[fr]) * z;
        if (top < this.scroller.scrollTop) this.scroller.scrollTop = top;
        else if (bot > this.scroller.scrollTop + H) this.scroller.scrollTop = bot - H + 2;
      }
      if (c >= fc) {
        const left = (g.colX[c] - g.colX[fc]) * z, right = (g.colX[c + 1] - g.colX[fc]) * z;
        if (left < this.scroller.scrollLeft) this.scroller.scrollLeft = left;
        else if (right > this.scroller.scrollLeft + W) this.scroller.scrollLeft = right - W + 2;
      }
    }
    move(dr, dc, extend, jump) {
      const s = this.sel;
      let r = extend ? (this._ext && this._ext.r != null ? this._ext.r : s.ar) : s.ar;
      let c = extend ? (this._ext && this._ext.c != null ? this._ext.c : s.ac) : s.ac;
      if (!extend) { const m = this.sh.mergeAt(r, c); if (m) { if (dr > 0) r = m.r2; if (dc > 0) c = m.c2; } }
      if (jump) { const p = this.jumpEdge(r, c, dr, dc); r = p.r; c = p.c; }
      else {
        r += dr; c += dc;
        while (dr && r > 0 && r < F().MAXR - 1 && this.rowH(r) === 0) r += dr;
        while (dc && c > 0 && c < F().MAXC - 1 && this.colW(c) === 0) c += dc;
      }
      r = OL.clamp(r, 0, F().MAXR - 1); c = OL.clamp(c, 0, F().MAXC - 1);
      this.ensureVisibleExtent(r, c);
      if (extend) { this._ext = { r, c }; this.extendTo(r, c); this.scrollTo(r, c); }
      else { this._ext = null; this.selectCell(r, c); }
    }
    jumpEdge(r, c, dr, dc) {
      const sh = this.sh;
      const filled = (rr, cc) => { const x = sh.get(rr, cc); return !!(x && (x.v != null || x.f != null)); };
      const ext = sh.extent();
      const maxR = Math.max(ext.rows, 1) - 1, maxC = Math.max(ext.cols, 1) - 1;
      const inb = (rr, cc) => rr >= 0 && cc >= 0 && rr <= Math.max(maxR, r) && cc <= Math.max(maxC, c);
      let rr = r + dr, cc = c + dc;
      if (!inb(rr, cc)) return { r: dr > 0 ? Math.max(maxR, r) : dr < 0 ? 0 : r, c: dc > 0 ? Math.max(maxC, c) : dc < 0 ? 0 : c };
      if (filled(r, c) && filled(rr, cc)) { while (inb(rr + dr, cc + dc) && filled(rr + dr, cc + dc)) { rr += dr; cc += dc; } return { r: rr, c: cc }; }
      while (inb(rr, cc) && !filled(rr, cc)) { rr += dr; cc += dc; }
      if (!inb(rr, cc)) return { r: dr > 0 ? Math.max(maxR, r) : dr < 0 ? 0 : r, c: dc > 0 ? Math.max(maxC, c) : dc < 0 ? 0 : c };
      return { r: rr, c: cc };
    }
    gotoAddress(a) {
      a = (a || '').trim().replace(/\s/g, '');
      let sheetName = null;
      const m = /^(?:'([^']+)'|([^!]+))!(.+)$/.exec(a);
      if (m) { sheetName = m[1] || m[2]; a = m[3]; }
      if (sheetName) { const i = this.sheets.findIndex((s) => s.name === sheetName); if (i >= 0) this.switchSheet(i); }
      const p = F().parseRangeAddr(a.toUpperCase());
      if (!p) { OL.toast('올바른 주소가 아닙니다: ' + a, 'warn'); this.syncBars(); return; }
      this.ensureVisibleExtent(p.r2, p.c2);
      this.selectRange(p.r1, p.c1, p.r1, p.c1, p.r2, p.c2);
    }
    currentRegion(r, c) {
      const sh = this.sh;
      const filled = (rr, cc) => { if (rr < 0 || cc < 0) return false; const x = sh.get(rr, cc); return !!(x && (x.v != null || x.f != null)); };
      let r1 = r, r2 = r, c1 = c, c2 = c, grew = true, guard = 0;
      while (grew && guard++ < 200) {
        grew = false;
        for (let cc = c1 - 1; cc <= c2 + 1; cc++) { if (filled(r1 - 1, cc)) { r1--; grew = true; break; } }
        for (let cc = c1 - 1; cc <= c2 + 1; cc++) { if (filled(r2 + 1, cc)) { r2++; grew = true; break; } }
        for (let rr = r1 - 1; rr <= r2 + 1; rr++) { if (filled(rr, c1 - 1)) { c1--; grew = true; break; } }
        for (let rr = r1 - 1; rr <= r2 + 1; rr++) { if (filled(rr, c2 + 1)) { c2++; grew = true; break; } }
      }
      return { r1, c1, r2, c2 };
    }
    // selection if multi-cell, else the current region around the active cell
    workRange() {
      const s = this.sel;
      if (s.r1 !== s.r2 || s.c1 !== s.c2) return this.selBounds();
      return this.currentRegion(s.ar, s.ac);
    }

    /* ================= editing ================= */
    beginEdit(mode, initial, fromFx) {
      const cell = this.sh.get(this.sel.ar, this.sel.ac);
      const raw = this.rawInput(cell);
      const orig = raw.startsWith("'") && !(cell && typeof cell.v === 'string' && cell.v.startsWith("'")) ? raw.slice(1) : raw;
      this.editing = { mode, r: this.sel.ar, c: this.sel.ac, si: this.si, orig };
      if (initial === undefined) this.ed.value = orig; else if (initial !== null) this.ed.value = initial;
      this.fx.value = this.ed.value;
      this.canvas.classList.add('editing');
      this.updateEditor();
      if (!fromFx) { this.ed.focus({ preventScroll: true }); const L = this.ed.value.length; this.ed.setSelectionRange(L, L); }
      this.renderSoon();
    }
    onEdInput() {
      if (!this.editing) {
        const v = this.ed.value;
        if (!v) return;
        this.beginEdit('enter', null);
      }
      this.fx.value = this.ed.value;
      this.updateEditor();
    }
    updateEditor() {
      this.positionEditor();
      this.updateRefBoxes();
      this.autocomplete();
    }
    positionEditor() {
      const ed = this.ed;
      if (!this.editing) {
        const r = this.cellRect(this.sel.ar, this.sel.ac, this.sel.ar, this.sel.ac);
        ed.style.cssText = `left:${r.x}px;top:${r.y}px;width:20px;height:${Math.max(10, r.h)}px`;
        ed.classList.remove('on');
        return;
      }
      const e = this.editing;
      if (e.si !== this.si) { ed.classList.remove('on'); return; }
      const m = this.sh.mergeAt(e.r, e.c) || { r1: e.r, c1: e.c, r2: e.r, c2: e.c };
      const rc = this.cellRect(m.r1, m.c1, m.r2, m.c2);
      const s = (this.sh.get(e.r, e.c) || {}).s || {};
      const font = this.fontOf(s);
      const lines = ed.value.split('\n');
      const tw = Math.max(...lines.map((l) => textWidth(l || ' ', font))) + 14;
      const maxW = this.canvas.clientWidth - rc.x - 4;
      const w = Math.max(rc.w + 1, Math.min(tw, Math.max(rc.w, maxW)));
      const lh = (s.size || 11) * PTPX * this.zoom * 1.35;
      const hh = Math.max(rc.h + 1, lines.length * lh + 4);
      ed.classList.add('on');
      ed.style.cssText = `left:${rc.x - 1}px;top:${rc.y - 1}px;width:${w}px;height:${hh}px;font:${font};color:${s.color || '#000'};text-align:${s.h === 'center' ? 'center' : s.h === 'right' ? 'right' : 'left'};${s.wrap ? 'white-space:pre-wrap;' : ''}`;
      this.acEl.style.left = rc.x + 'px'; this.acEl.style.top = rc.y + hh + 2 + 'px';
      this.tipEl.style.left = rc.x + 'px'; this.tipEl.style.top = rc.y + hh + 2 + 'px';
    }
    pointModeOK() {
      if (!this.editing) return false;
      const v = this.ed.value;
      if (!v.startsWith('=')) return false;
      if (this.editing.pointing) return true;
      const pos = this.editing.viaFx ? this.fx.selectionStart : this.ed.selectionStart;
      const before = v.slice(0, pos).replace(/\s+$/, '');
      return /[=+\-*/^&(,:<>;]$/.test(before);
    }
    startPoint(ht, e) {
      const ed = this.editing.viaFx ? this.fx : this.ed;
      const v = ed.value;
      let pos = ed.selectionStart;
      const pt = this.editing.pointing || { start: pos, len: 0 };
      if (this.editing.pointing) pos = pt.start;
      const sheetPrefix = this.si !== this.editing.si ? F().quoteSheet(this.sh.name) + '!' : '';
      const a = { r: ht.r, c: ht.c };
      const write = (r2, c2) => {
        const ref = sheetPrefix + (r2 === a.r && c2 === a.c ? F().addr(a.r, a.c) : F().rangeAddr(Math.min(a.r, r2), Math.min(a.c, c2), Math.max(a.r, r2), Math.max(a.c, c2)));
        const nv = v.slice(0, pt.start) + ref + v.slice(pt.start + pt.len);
        ed.value = nv;
        if (ed === this.fx) this.ed.value = nv; else this.fx.value = nv;
        this.editing.pointing = { start: pt.start, len: ref.length };
        ed.setSelectionRange(pt.start + ref.length, pt.start + ref.length);
        this.updateEditor();
        this.renderSoon();
      };
      write(a.r, a.c);
      const rect = this.canvas.getBoundingClientRect();
      const mv = (ev) => { const h2 = this.hit(ev.clientX - rect.left, ev.clientY - rect.top); write(h2.r, h2.c); };
      const up = () => { document.removeEventListener('mousemove', mv); document.removeEventListener('mouseup', up); ed.focus(); };
      document.addEventListener('mousemove', mv); document.addEventListener('mouseup', up);
    }
    updateRefBoxes() {
      const v = this.editing ? this.ed.value : '';
      if (!v.startsWith('=')) { if (this.refBoxes) { this.refBoxes = null; this.renderSoon(); } return; }
      const COLORS = ['#3c78d8', '#e06666', '#8e7cc3', '#6aa84f', '#c27ba0', '#e69138', '#45818e'];
      const out = [];
      F().refsIn(v.slice(1)).forEach((t, i) => {
        const sheet = t.sheet || this.sheets[this.editing.si].name;
        if (sheet !== this.sh.name) return;
        out.push({ r1: Math.min(t.r1, t.r2 ?? t.r1), c1: Math.min(t.c1, t.c2 ?? t.c1), r2: Math.max(t.r1, t.r2 ?? t.r1), c2: Math.max(t.c1, t.c2 ?? t.c1), color: COLORS[i % COLORS.length] });
      });
      this.refBoxes = out;
      this.renderSoon();
    }
    autocomplete() {
      const v = this.ed.value;
      this.acEl.hidden = true; this.tipEl.hidden = true;
      if (!v.startsWith('=')) return;
      const pos = this.editing && this.editing.viaFx ? this.fx.selectionStart : this.ed.selectionStart;
      const before = v.slice(0, pos);
      const m = /(?:^=|[=+\-*/^&(,:<>;\s])([A-Za-z][A-Za-z0-9.]*)$/.exec(before);
      const DOCS = OL.xlFuncs || {};
      if (m && m[1].length >= 1) {
        const q = m[1].toUpperCase();
        const names = Object.keys(DOCS).filter((n) => n.startsWith(q)).slice(0, 9);
        if (names.length && !(names.length === 1 && names[0] === q)) {
          this.acItems = names; this.acIdx = 0; this.acTok = m[1];
          this.acEl.innerHTML = names.map((n, i) => `<div class="ac-i${i === 0 ? ' on' : ''}" data-n="${n}"><b>${n}</b><span>${OL.esc(DOCS[n][1])}</span></div>`).join('');
          this.acEl.hidden = false;
          this.acEl.onmousedown = (e) => { e.preventDefault(); const it = e.target.closest('.ac-i'); if (it) this.acceptAC(it.dataset.n); };
          return;
        }
      }
      this.acItems = null;
      // syntax tip for innermost open function
      let depth = 0, fnName = null, argIdx = 0;
      for (let i = before.length - 1; i >= 0; i--) {
        const ch = before[i];
        if (ch === '"') { const j = before.lastIndexOf('"', i - 1); if (j < 0) break; i = j; continue; }
        if (ch === ')') depth++;
        else if (ch === '(') { if (depth === 0) { const mm = /([A-Za-z][A-Za-z0-9.]*)$/.exec(before.slice(0, i)); fnName = mm ? mm[1].toUpperCase() : null; break; } depth--; }
        else if ((ch === ',' || ch === ';') && depth === 0) argIdx++;
      }
      if (fnName && DOCS[fnName]) {
        const syn = DOCS[fnName][0];
        const args = syn.replace(/^[^(]*\(|\)$/g, '').split(',');
        const hi = args.map((a, i) => (i === argIdx ? `<b>${OL.esc(a.trim())}</b>` : OL.esc(a.trim()))).join(', ');
        this.tipEl.innerHTML = `${fnName}(${hi})`;
        this.tipEl.hidden = false;
      }
    }
    acceptAC(name) {
      const ed = this.editing && this.editing.viaFx ? this.fx : this.ed;
      const pos = ed.selectionStart;
      const v = ed.value;
      const start = pos - this.acTok.length;
      const nv = v.slice(0, start) + name + '(' + v.slice(pos);
      ed.value = nv; this.ed.value = nv; this.fx.value = nv;
      const np = start + name.length + 1;
      ed.setSelectionRange(np, np);
      this.acItems = null; this.acEl.hidden = true;
      this.updateEditor();
    }
    toggleAbs() {
      const ed = this.ed, pos = ed.selectionStart, v = ed.value;
      const re = /(\$?[A-Z]{1,3}\$?\d+)(?::(\$?[A-Z]{1,3}\$?\d+))?/gi;
      let m;
      while ((m = re.exec(v))) {
        if (pos >= m.index && pos <= m.index + m[0].length) {
          const cyc = (a) => { const mm = /^(\$?)([A-Z]{1,3})(\$?)(\d+)$/i.exec(a); const st = (mm[1] ? 2 : 0) + (mm[3] ? 1 : 0); const nx = { 0: 3, 3: 1, 1: 2, 2: 0 }[st]; return (nx & 2 ? '$' : '') + mm[2] + (nx & 1 ? '$' : '') + mm[4]; };
          const rep = cyc(m[1]) + (m[2] ? ':' + cyc(m[2]) : '');
          ed.value = v.slice(0, m.index) + rep + v.slice(m.index + m[0].length);
          ed.setSelectionRange(m.index + rep.length, m.index + rep.length);
          this.onEdInput();
          return;
        }
      }
    }
    cancelEdit() {
      if (!this.editing) return;
      const e = this.editing;
      this.editing = null;
      this.refBoxes = null;
      this.acEl.hidden = true; this.tipEl.hidden = true;
      this.canvas.classList.remove('editing');
      this.ed.value = '';
      if (this.si !== e.si) this.switchSheet(e.si);
      this.renderSoon();
      this.syncBars();
    }
    commitEdit(fillSel) {
      if (!this.editing) return true;
      const e = this.editing;
      const text = (e.viaFx ? this.fx.value : this.ed.value);
      if (text.startsWith('=') && text.length > 1) {
        try { F().parse(text.slice(1)); } catch (err) {
          OL.toast('수식에 오류가 있습니다: ' + err.message, 'error');
          return false;
        }
      }
      this.editing = null;
      this.refBoxes = null;
      this.acEl.hidden = true; this.tipEl.hidden = true;
      this.canvas.classList.remove('editing');
      this.ed.value = '';
      if (this.si !== e.si) this.si = e.si, this.invalidateGeo(), this.renderTabs();
      if (text !== e.orig || fillSel) {
        this.tx(() => {
          if (fillSel) {
            const b = this.selBounds();
            for (let r = b.r1; r <= b.r2; r++) for (let c = b.c1; c <= b.c2; c++) {
              const t = text.startsWith('=') ? '=' + F().shift(text.slice(1), r - e.r, c - e.c) : text;
              this.setInput(r, c, t);
            }
          } else this.setInput(e.r, e.c, text);
        });
      }
      this.renderSoon();
      return true;
    }
    // parse user input text into cell
    setInput(r, c, text, si) {
      si = si == null ? this.si : si;
      const sh = this.sheets[si];
      const old = sh.get(r, c) || {};
      const nc = { s: old.s };
      if (old.note) nc.note = old.note;
      if (old.link) nc.link = old.link;
      const isTextFmt = old.s && old.s.nf === '@';
      const t = text;
      let nfPatch = null;
      if (t === '') { /* clear value */ }
      else if (isTextFmt) nc.v = t;
      else if (t.startsWith('=') && t.length > 1) {
        nc.f = t.slice(1);
        try { const ast = F().parse(nc.f); const df = F().returnsDate(ast); if (df && !(old.s && old.s.nf)) nfPatch = df; } catch (e) {}
      } else if (t.startsWith("'")) nc.v = t.slice(1);
      else {
        const p = parseValue(t);
        nc.v = p.v;
        if (p.nf && !(old.s && old.s.nf && (p.kind !== 'date' || /[ymd]/i.test(old.s.nf)))) nfPatch = p.nf;
      }
      if (nfPatch) nc.s = OL.xl.patchStyle(nc.s, { nf: nfPatch });
      if (nc.v === undefined) delete nc.v;
      if (!nc.s) delete nc.s;
      if (nc.v == null && nc.f == null && !nc.s && !nc.note) this.put(si, r, c, null);
      else this.put(si, r, c, nc);
      // auto wrap row height for line breaks
      if (typeof nc.v === 'string' && nc.v.includes('\n')) {
        const s2 = OL.xl.patchStyle(nc.s, { wrap: 1 });
        this.put(si, r, c, Object.assign({}, nc, { s: s2 }));
        const lines = nc.v.split('\n').length;
        const need = Math.round(lines * ((s2.size || 11) * PTPX * 1.3) + 4);
        if (need > this.rowH(r, sh)) { this.markMeta(); sh.rowH.set(r, need); }
      }
    }

    /* ================= transactions / undo ================= */
    begin(full) {
      if (this.txn) { this.txn.depth++; if (full && !this.txn.snap) { this.txn.snap = this.capture(this.txn.cells); } return; }
      this.txn = { depth: 1, cells: new Map(), snap: full ? this.capture() : null, sel: { ...this.sel }, si: this.si };
    }
    put(si, r, c, cell) {
      const sh = this.sheets[si];
      if (this.txn && !this.txn.snap) {
        const tk = si + ':' + (r * KC + c);
        if (!this.txn.cells.has(tk)) this.txn.cells.set(tk, { si, r, c, before: sh.get(r, c) || null });
      }
      sh.setRaw(r, c, cell || null);
    }
    markMeta() { if (this.txn && !this.txn.snap) this.txn.snap = this.capture(this.txn.cells); }
    end() {
      const t = this.txn;
      if (!t) return;
      if (--t.depth > 0) return;
      this.txn = null;
      if (t.snap) t.after = this.capture();
      else { if (!t.cells.size) { this.renderSoon(); return; } t.cells.forEach((x) => { x.after = this.sheets[x.si].get(x.r, x.c) || null; }); }
      t.selAfter = { ...this.sel }; t.siAfter = this.si;
      this.undoStack.push(t);
      if (this.undoStack.length > 120) this.undoStack.shift();
      this.redoStack = [];
      this.afterChange();
    }
    tx(fn, full) { this.begin(full); try { fn(); } finally { this.end(); } }
    capture(pending) {
      // when upgrading a cell-level txn to a snapshot, rebuild 'before' from pending diffs
      const sheets = this.sheets.map((s) => s.clone());
      if (pending) pending.forEach((x) => { sheets[x.si] && sheets[x.si].setRaw(x.r, x.c, x.before); });
      return { sheets, si: this.si };
    }
    restoreCapture(cap) { this.sheets = cap.sheets.map((s) => s.clone()); this.si = Math.min(cap.si, this.sheets.length - 1); }
    undo() {
      if (this.editing) { this.cancelEdit(); return; }
      const t = this.undoStack.pop();
      if (!t) return;
      if (t.snap) this.restoreCapture(t.snap);
      else t.cells.forEach((x) => this.sheets[x.si] && this.sheets[x.si].setRaw(x.r, x.c, x.before));
      this.si = Math.min(t.si, this.sheets.length - 1);
      this.sel = { ...t.sel };
      this.redoStack.push(t);
      this.afterChange(true);
    }
    redo() {
      const t = this.redoStack.pop();
      if (!t) return;
      if (t.snap) this.restoreCapture(t.after);
      else t.cells.forEach((x) => this.sheets[x.si] && this.sheets[x.si].setRaw(x.r, x.c, x.after));
      this.si = Math.min(t.siAfter, this.sheets.length - 1);
      this.sel = { ...t.selAfter };
      this.undoStack.push(t);
      this.afterChange(true);
    }
    afterChange() {
      this.invalidateGeo();
      this.recalc();
      this.renderTabs();
      this.syncObjects();
      this.markDirty();
      this.renderSoon();
      this.syncBars();
      OL.emit('status'); OL.emit('ribbon-state');
      if (OL.app && OL.app.findbar) OL.app.findbar.refreshIfOpen();
    }
    markDirty() { if (this.tab) OL.app.setDirty(this.tab, true); }

    /* ================= calculation ================= */
    recalc() {
      this.calcCache = new Map();
      this.visiting = new Set();
      this.sheetIdx = new Map(this.sheets.map((s, i) => [s.name.toLowerCase(), i]));
      let circ = false;
      this.sheets.forEach((sh, si) => {
        for (const [k, cell] of sh.cells) {
          if (cell && cell.f != null) { const v = this.evalCell(si, k, cell); if (v instanceof OL.F.FErr && v.code === '#CIRC!') circ = true; }
        }
      });
      this.dispCache = new WeakMap();
      this.cfStats = null;
      if (circ && !this._circWarned) { this._circWarned = true; OL.toast('순환 참조가 있습니다. 해당 수식은 0으로 표시됩니다.', 'warn'); }
      if (!circ) this._circWarned = false;
    }
    evalCell(si, k, cell) {
      const key = si * 1e11 + k;
      if (this.calcCache.has(key)) return this.calcCache.get(key);
      if (this.visiting.has(key)) return new OL.F.FErr('#CIRC!');
      this.visiting.add(key);
      if (cell._f !== cell.f) { try { cell._ast = OL.F.parse(cell.f); } catch (e) { cell._ast = null; } cell._f = cell.f; }
      const r = Math.floor(k / KC), c = k - r * KC;
      const self = this;
      const ctx = {
        sheet: this.sheets[si].name, row: r, col: c,
        hasSheet: (n) => self.sheetIdx.has(String(n).toLowerCase()),
        bounds: (n) => { const s = self.sheets[self.sheetIdx.get(String(n).toLowerCase())]; const e = s.extent(); return { rows: e.rows, cols: e.cols }; },
        get: (n, rr, cc) => {
          const sj = self.sheetIdx.get(String(n).toLowerCase());
          if (sj == null) return new OL.F.FErr('#REF!');
          const x = self.sheets[sj].get(rr, cc);
          if (!x) return null;
          if (x.f != null) { const v = self.evalCell(sj, rr * KC + cc, x); return v instanceof OL.F.FErr && v.code === '#CIRC!' ? 0 : v; }
          return x.v === undefined ? null : x.v;
        },
        isFormula: (n, rr, cc) => { const sj = self.sheetIdx.get(String(n).toLowerCase()); const x = sj != null && self.sheets[sj].get(rr, cc); return !!(x && x.f != null); },
      };
      let v = cell._ast ? OL.F.evaluate(cell._ast, ctx) : new OL.F.FErr('#NAME?');
      if (v == null) v = 0;
      this.visiting.delete(key);
      this.calcCache.set(key, v);
      cell.cv = v;
      return v;
    }

    /* ================= keyboard ================= */
    onKey(e) {
      if (e.isComposing || e.keyCode === 229) return;
      const k = OL.shortcut(e);
      const ed = this.editing;
      if (ed) {
        if (this.acItems && !this.acEl.hidden) {
          if (e.key === 'ArrowDown' || e.key === 'ArrowUp') { e.preventDefault(); this.acIdx = (this.acIdx + (e.key === 'ArrowDown' ? 1 : -1) + this.acItems.length) % this.acItems.length; OL.$$('.ac-i', this.acEl).forEach((x, i) => x.classList.toggle('on', i === this.acIdx)); return; }
          if (e.key === 'Tab' || (e.key === 'Enter' && !e.altKey)) { e.preventDefault(); this.acceptAC(this.acItems[this.acIdx]); return; }
          if (e.key === 'Escape') { e.preventDefault(); this.acItems = null; this.acEl.hidden = true; return; }
        }
        if (e.key === 'Enter' && (e.altKey)) { e.preventDefault(); const s = this.ed.selectionStart, v = this.ed.value; this.ed.value = v.slice(0, s) + '\n' + v.slice(this.ed.selectionEnd); this.ed.setSelectionRange(s + 1, s + 1); this.onEdInput(); return; }
        if (e.key === 'Enter') { e.preventDefault(); if (this.commitEdit(e.ctrlKey)) { if (!e.ctrlKey) this.move(e.shiftKey ? -1 : 1, 0); } return; }
        if (e.key === 'Tab') { e.preventDefault(); if (this.commitEdit()) this.move(0, e.shiftKey ? -1 : 1); return; }
        if (e.key === 'Escape') { e.preventDefault(); this.cancelEdit(); return; }
        if (e.key === 'F4') { e.preventDefault(); this.toggleAbs(); return; }
        if (e.key === 'F2') { e.preventDefault(); ed.mode = ed.mode === 'enter' ? 'edit' : 'enter'; return; }
        if (ed.mode === 'enter' && /^Arrow/.test(e.key) && !e.shiftKey) {
          if (this.pointModeOK() || ed.pointing) { return; }
          e.preventDefault();
          if (this.commitEdit()) this.move(e.key === 'ArrowUp' ? -1 : e.key === 'ArrowDown' ? 1 : 0, e.key === 'ArrowLeft' ? -1 : e.key === 'ArrowRight' ? 1 : 0);
          return;
        }
        if (ed.pointing && !/^(Shift|Control|Alt)$/.test(e.key)) ed.pointing = null;
        if (k === 'Ctrl+Z') { e.preventDefault(); this.cancelEdit(); return; }
        return;
      }
      if (this.selObj) {
        if (e.key === 'Delete' || e.key === 'Backspace') { e.preventDefault(); this.deleteObj(this.selObj); return; }
        if (e.key === 'Escape') { this.deselectObj(); return; }
      }
      const nav = { ArrowUp: [-1, 0], ArrowDown: [1, 0], ArrowLeft: [0, -1], ArrowRight: [0, 1] };
      if (nav[e.key]) { e.preventDefault(); this.move(nav[e.key][0], nav[e.key][1], e.shiftKey, e.ctrlKey || e.metaKey); return; }
      switch (k) {
        case 'Enter': e.preventDefault(); this.moveInSel(1, 0); return;
        case 'Shift+Enter': e.preventDefault(); this.moveInSel(-1, 0); return;
        case 'Tab': e.preventDefault(); this.moveInSel(0, 1); return;
        case 'Shift+Tab': e.preventDefault(); this.moveInSel(0, -1); return;
        case 'Home': e.preventDefault(); this.selectCell(this.sel.ar, 0); return;
        case 'Ctrl+Home': e.preventDefault(); this.selectCell(this.sh.freeze.r, this.sh.freeze.c); return;
        case 'Ctrl+End': { e.preventDefault(); const x = this.sh.dataExtent(); this.selectCell(Math.max(0, x.rows - 1), Math.max(0, x.cols - 1)); return; }
        case 'PageDown': case 'PageUp': { e.preventDefault(); const n = Math.max(1, Math.floor(this.canvas.clientHeight / (this.sh.defH * this.zoom)) - 2); this.move(k === 'PageDown' ? n : -n, 0, false); return; }
        case 'Delete': e.preventDefault(); this.clearSel('contents'); return;
        case 'Backspace': e.preventDefault(); this.clearSel('contents', true); this.beginEdit('enter', ''); return;
        case 'F2': e.preventDefault(); this.beginEdit('edit'); return;
        case 'Escape': if (this.clip && this.clip.marquee) { this.clip.marquee = false; this.renderSoon(); } if (this.painter) { this.painter = null; OL.emit('ribbon-state'); } return;
        case 'Ctrl+Z': e.preventDefault(); this.undo(); return;
        case 'Ctrl+Y': case 'Ctrl+Shift+Z': e.preventDefault(); this.redo(); return;
        case 'Ctrl+B': e.preventDefault(); this.toggleStyle('b'); return;
        case 'Ctrl+I': e.preventDefault(); this.toggleStyle('i'); return;
        case 'Ctrl+U': e.preventDefault(); this.toggleStyle('u'); return;
        case 'Ctrl+5': e.preventDefault(); this.toggleStyle('s'); return;
        case 'Ctrl+A': e.preventDefault(); { const reg = this.currentRegion(this.sel.ar, this.sel.ac); const s = this.sel; if (reg.r1 === s.r1 && reg.r2 === s.r2 && reg.c1 === s.c1 && reg.c2 === s.c2) this.selectAll(); else this.selectRange(s.ar, s.ac, reg.r1, reg.c1, reg.r2, reg.c2); } return;
        case 'Ctrl+D': e.preventDefault(); this.fillDir('down'); return;
        case 'Ctrl+R': e.preventDefault(); this.fillDir('right'); return;
        case 'Ctrl+;': e.preventDefault(); this.tx(() => this.setInput(this.sel.ar, this.sel.ac, OL.today())); return;
        case 'Ctrl+1': e.preventDefault(); this.formatDialog(); return;
        case 'Ctrl+Space': e.preventDefault(); this.selectCols(this.sel.c1, this.sel.c2); return;
        case 'Shift+Space': if (!this.editing) { e.preventDefault(); this.selectRows(this.sel.r1, this.sel.r2); } return;
        case 'Alt+=': e.preventDefault(); this.autoSum('SUM'); return;
        case 'Ctrl+Shift+L': e.preventDefault(); this.toggleFilter(); return;
        case 'F9': e.preventDefault(); this.recalc(); this.renderSoon(); return;
        case 'Shift+F11': e.preventDefault(); this.addSheet(); return;
        case 'Ctrl+PageDown': e.preventDefault(); this.switchSheet(Math.min(this.sheets.length - 1, this.si + 1)); return;
        case 'Ctrl+PageUp': e.preventDefault(); this.switchSheet(Math.max(0, this.si - 1)); return;
      }
    }
    moveInSel(dr, dc) {
      const s = this.sel;
      if (s.r1 === s.r2 && s.c1 === s.c2) { this.move(dr, dc); return; }
      let r = s.ar + dr, c = s.ac + dc;
      if (dc) { if (c > s.c2) { c = s.c1; r++; } if (c < s.c1) { c = s.c2; r--; } if (r > s.r2) r = s.r1; if (r < s.r1) r = s.r2; }
      if (dr) { if (r > s.r2) { r = s.r1; c++; } if (r < s.r1) { r = s.r2; c--; } if (c > s.c2) c = s.c1; if (c < s.c1) c = s.c2; }
      this.sel = { ...s, ar: r, ac: c };
      this.scrollTo(r, c);
      this.renderSoon(); OL.emit('ribbon-state');
    }

    /* ================= clipboard ================= */
    copy(cd, cut) {
      const b = this.selBounds();
      const rows = [], tsv = [];
      let html = '<table style="border-collapse:collapse">';
      for (let r = b.r1; r <= b.r2; r++) {
        if (this.rowH(r) === 0 && this.sh.fHidden.has(r)) continue;
        const row = [], t = [];
        html += '<tr>';
        for (let c = b.c1; c <= b.c2; c++) {
          const cell = this.sh.get(r, c) || null;
          row.push(cell);
          const d = this.display(cell);
          t.push(/[\t\n"]/.test(d.t) ? '"' + d.t.replace(/"/g, '""') + '"' : d.t);
          html += `<td style="${this.cssForExport(cell, d)}">${OL.esc(d.t).replace(/\n/g, '<br>')}</td>`;
        }
        html += '</tr>';
        rows.push(row); tsv.push(t.join('\t'));
      }
      html += '</table>';
      const text = tsv.join('\r\n');
      this.clip = { si: this.si, ...b, rows, cut, marquee: true, text, merges: this.sh.merges.filter((m) => m.r1 >= b.r1 && m.r2 <= b.r2 && m.c1 >= b.c1 && m.c2 <= b.c2).map((m) => ({ ...m })) };
      try { cd.setData('text/plain', text); cd.setData('text/html', '<meta charset="utf-8">' + html); } catch (e) {}
      OL.toast(cut ? '잘라냈습니다. 붙여넣을 셀을 선택하고 Ctrl+V' : '복사했습니다.', { ms: 1500 });
      this.renderSoon();
    }
    cssForExport(cell, d) {
      const s = (cell && cell.s) || {};
      let st = 'border:1px solid #bfbfbf;padding:2px 6px;';
      if (s.b) st += 'font-weight:bold;';
      if (s.i) st += 'font-style:italic;';
      if (s.color) st += 'color:' + s.color + ';';
      if (s.fill) st += 'background-color:' + s.fill + ';';
      const ha = s.h || (d && d.a === 'r' ? 'right' : d && d.a === 'c' ? 'center' : '');
      if (ha) st += 'text-align:' + ha + ';';
      if (s.size && s.size !== 11) st += `font-size:${s.size}pt;`;
      return st;
    }
    async pasteFromMenu(valuesOnly) {
      if (this.clip) { this.pasteInternal(valuesOnly); return; }
      try {
        const text = await navigator.clipboard.readText();
        this.pasteText(text);
      } catch (e) { OL.toast('붙여넣기는 Ctrl+V 를 눌러 주세요.', 'info'); }
    }
    pasteFrom(cd) {
      const text = cd.getData('text/plain');
      const html = cd.getData('text/html');
      const files = Array.from(cd.files || []).filter((f) => f.type.startsWith('image/'));
      if (this.clip && text && text.replace(/\r/g, '') === this.clip.text.replace(/\r/g, '')) { this.pasteInternal(false); return; }
      if (files.length && !text) { this.insertImage(files[0]); return; }
      if (html && /<table/i.test(html)) { this.pasteHTML(html); return; }
      if (text) this.pasteText(text);
    }
    pasteInternal(valuesOnly) {
      const k = this.clip;
      if (!k) return;
      const dr0 = this.sel.r1, dc0 = this.sel.c1;
      const R = k.rows.length, C = k.rows[0] ? k.rows[0].length : 0;
      if (!R || !C) return;
      const selR = this.sel.r2 - this.sel.r1 + 1, selC = this.sel.c2 - this.sel.c1 + 1;
      const repR = !this.sel.full && selR % R === 0 ? selR / R : 1, repC = !this.sel.full && selC % C === 0 ? selC / C : 1;
      const src = this.sheets[k.si];
      const full = !!k.cut || k.merges.length > 0;
      this.tx(() => {
        if (k.cut && src) {
          // move: clear source first (capture values), then write
          const vals = k.rows;
          for (let r = k.r1; r <= k.r2; r++) for (let c = k.c1; c <= k.c2; c++) this.put(k.si, r, c, null);
          src.merges = src.merges.filter((m) => !(m.r1 >= k.r1 && m.r2 <= k.r2 && m.c1 >= k.c1 && m.c2 <= k.c2));
          vals.forEach((row, i) => row.forEach((cell, j) => this.put(this.si, dr0 + i, dc0 + j, cell ? { ...cell } : null)));
          // update references to the moved block
          const dr = dr0 - k.r1, dc = dc0 - k.c1;
          if (k.si === this.si) this.sheets.forEach((sh, si) => { for (const [key, cell] of sh.cells) { if (cell && cell.f != null) { const nf = F().moveRefs(cell.f, sh.name, { sheet: src.name, r1: k.r1, c1: k.c1, r2: k.r2, c2: k.c2 }, dr, dc); if (nf !== cell.f) { const r = Math.floor(key / KC); this.put(si, r, key - r * KC, { ...cell, f: nf }); } } } });
          k.merges.forEach((m) => this.sh.merges.push({ r1: m.r1 + dr, c1: m.c1 + dc, r2: m.r2 + dr, c2: m.c2 + dc }));
          this.clip = null;
        } else {
          for (let a = 0; a < repR; a++) for (let b = 0; b < repC; b++) {
            k.rows.forEach((row, i) => row.forEach((cell, j) => {
              const r = dr0 + a * R + i, c = dc0 + b * C + j;
              if (!cell) { this.put(this.si, r, c, null); return; }
              if (valuesOnly) {
                const old = this.sh.get(r, c);
                const v = cell.f != null ? cell.cv : cell.v;
                const nc = { v: v instanceof OL.F.FErr ? v : v, s: old && old.s };
                if (!nc.s) delete nc.s;
                this.put(this.si, r, c, nc.v == null && !nc.s ? null : nc);
                return;
              }
              const nc = { ...cell };
              delete nc._ast; delete nc._f;
              if (cell.f != null) nc.f = F().shift(cell.f, r - (k.r1 + i), c - (k.c1 + j));
              this.put(this.si, r, c, nc);
            }));
            if (!valuesOnly) k.merges.forEach((m) => { const dr = dr0 + a * R - k.r1, dc = dc0 + b * C - k.c1; this.sh.merges = this.sh.merges.filter((x) => !(x.r1 === m.r1 + dr && x.c1 === m.c1 + dc)); this.sh.merges.push({ r1: m.r1 + dr, c1: m.c1 + dc, r2: m.r2 + dr, c2: m.c2 + dc }); });
          }
          if (k.marquee) k.marquee = true;
        }
      }, full);
      this.selectRange(dr0, dc0, dr0, dc0, dr0 + R * repR - 1, dc0 + C * repC - 1);
    }
    pasteText(text) {
      const rows = text.replace(/\r\n/g, '\n').replace(/\n$/, '').split('\n').map((l) => l.split('\t'));
      const r0 = this.sel.r1, c0 = this.sel.c1;
      this.tx(() => rows.forEach((row, i) => row.forEach((v, j) => this.setInput(r0 + i, c0 + j, v.replace(/^"([\s\S]*)"$/, (m, x) => x.replace(/""/g, '"'))))));
      this.selectRange(r0, c0, r0, c0, r0 + rows.length - 1, c0 + Math.max(...rows.map((r) => r.length)) - 1);
    }
    pasteHTML(html) {
      const doc = new DOMParser().parseFromString(html, 'text/html');
      const table = doc.querySelector('table');
      if (!table) return;
      const r0 = this.sel.r1, c0 = this.sel.c1;
      const occupied = new Set();
      let maxC = 0;
      this.tx(() => {
        Array.from(table.rows).forEach((tr, i) => {
          let c = 0;
          Array.from(tr.cells).forEach((td) => {
            while (occupied.has(i + ',' + c)) c++;
            const text = td.innerText !== undefined ? td.innerText : td.textContent;
            const val = (text || '').replace(/ /g, ' ').trim();
            const r = r0 + i, cc = c0 + c;
            this.setInput(r, cc, val);
            const st = {};
            const s = td.getAttribute('style') || '';
            const bold = td.querySelector('b,strong') || /font-weight:\s*(bold|[6-9]00)/i.test(s) || td.tagName === 'TH';
            if (bold) st.b = 1;
            const bg = /background(?:-color)?:\s*([^;]+)/i.exec(s); if (bg) { const x = OL.rgbToHex(bg[1].trim()); if (x && x !== '#ffffff') st.fill = x; }
            const col = /(?:^|;)\s*color:\s*([^;]+)/i.exec(s); if (col) { const x = OL.rgbToHex(col[1].trim()); if (x && x !== '#000000') st.color = x; }
            const al = /text-align:\s*(left|center|right)/i.exec(s); if (al) st.h = al[1].toLowerCase();
            if (Object.keys(st).length) { const cell = this.sh.get(r, cc) || {}; this.put(this.si, r, cc, { ...cell, s: OL.xl.patchStyle(cell.s, st) }); }
            for (let a = 0; a < (td.rowSpan || 1); a++) for (let b = 0; b < (td.colSpan || 1); b++) occupied.add(i + a + ',' + (c + b));
            if (td.colSpan > 1 || td.rowSpan > 1) { this.markMeta(); this.sh.merges.push({ r1: r, c1: cc, r2: r + (td.rowSpan || 1) - 1, c2: cc + (td.colSpan || 1) - 1 }); }
            c += td.colSpan || 1;
            maxC = Math.max(maxC, c);
          });
        });
      });
      this.selectRange(r0, c0, r0, c0, r0 + table.rows.length - 1, c0 + Math.max(1, maxC) - 1);
    }

    /* ================= sheets ================= */
    renderTabs() {
      const t = this.tabsEl;
      t.innerHTML = '';
      const list = h('div', { class: 'xl-tlist' });
      this.sheets.forEach((sh, i) => {
        if (sh.state !== 'visible') return;
        const b = h('button', { class: 'xl-tab' + (i === this.si ? ' active' : ''), text: sh.name, title: sh.name });
        if (sh.tabColor) b.style.setProperty('--tabc', sh.tabColor);
        b.addEventListener('mousedown', (e) => { if (e.button === 0) { this.commitEdit(); this.switchSheet(i); } });
        b.addEventListener('dblclick', () => this.renameSheet(i));
        b.addEventListener('contextmenu', (e) => { e.preventDefault(); this.switchSheet(i); this.sheetMenu(i, e); });
        list.appendChild(b);
      });
      const add = h('button', { class: 'icon-btn xl-tadd', title: '새 시트 (Shift+F11)', html: OL.icon('plus'), onclick: () => this.addSheet() });
      const hiddenCount = this.sheets.filter((s) => s.state !== 'visible').length;
      t.append(list, add);
      if (hiddenCount) t.appendChild(h('span', { class: 'xl-thid', text: `숨긴 시트 ${hiddenCount}`, title: '시트 탭을 마우스 오른쪽 단추로 눌러 숨기기 취소', onclick: (e) => this.sheetMenu(this.si, e) }));
    }
    switchSheet(i) {
      if (i < 0 || i >= this.sheets.length || i === this.si && this._geo) { if (i === this.si) return; }
      if (this.editing && !this.pointModeOK()) this.commitEdit();
      this.si = i;
      this.invalidateGeo();
      this.VR = 200; this.VC = 26;
      if (!this.editing) { this.sel = { ar: this.sh.freeze.r, ac: this.sh.freeze.c, r1: this.sh.freeze.r, c1: this.sh.freeze.c, r2: this.sh.freeze.r, c2: this.sh.freeze.c }; this.scroller.scrollTop = 0; this.scroller.scrollLeft = 0; }
      this.renderTabs();
      this.syncObjects();
      this.renderSoon();
      OL.emit('status'); OL.emit('ribbon-state');
    }
    uniqueSheetName(base) {
      let n = 1, name = base;
      const has = (x) => this.sheets.some((s) => s.name.toLowerCase() === x.toLowerCase());
      if (!has(name)) return name;
      while (has(base + ' (' + ++n + ')')) {}
      return base + ' (' + n + ')';
    }
    addSheet(after) {
      let n = this.sheets.length + 1;
      while (this.sheets.some((s) => s.name === 'Sheet' + n)) n++;
      const at = after == null ? this.sheets.length : after + 1;
      this.tx(() => { this.sheets.splice(at, 0, new OL.xl.Sheet('Sheet' + n)); }, true);
      this.switchSheet(at);
    }
    async renameSheet(i) {
      const old = this.sheets[i].name;
      const v = await OL.prompt('시트 이름 바꾸기', '새 이름', old);
      if (v == null) return;
      const name = v.trim().replace(/[\\/?*[\]:]/g, '').slice(0, 31);
      if (!name || name === old) return;
      if (this.sheets.some((s, j) => j !== i && s.name.toLowerCase() === name.toLowerCase())) { OL.toast('같은 이름의 시트가 있습니다.', 'warn'); return; }
      this.tx(() => {
        this.sheets[i].name = name;
        this.sheets.forEach((sh) => { for (const [k, cell] of sh.cells) if (cell && cell.f != null && cell.f.includes(old)) sh.cells.set(k, { ...cell, f: F().renameSheet(cell.f, old, name) }); });
      }, true);
    }
    async deleteSheet(i) {
      if (this.sheets.filter((s) => s.state === 'visible').length <= 1) { OL.toast('시트가 하나뿐이면 삭제할 수 없습니다.', 'warn'); return; }
      const sh = this.sheets[i];
      if (sh.cells.size && !(await OL.confirm(`'${sh.name}' 시트를 삭제할까요?`, { ok: '삭제', danger: true }))) return;
      this.tx(() => { this.sheets.splice(i, 1); }, true);
      this.si = Math.min(i, this.sheets.length - 1);
      if (this.sheets[this.si].state !== 'visible') this.si = this.sheets.findIndex((s) => s.state === 'visible');
      this.switchSheet(this.si);
      this.afterChange();
    }
    async sheetMenu(i, e) {
      const hidden = this.sheets.map((s, j) => ({ s, j })).filter((x) => x.s.state !== 'visible');
      const v = await OL.menu([
        { label: '삽입', value: 'ins', icon: 'plus' }, { label: '삭제', value: 'del', icon: 'trash' }, { label: '이름 바꾸기', value: 'ren' }, { label: '복사본 만들기', value: 'dup', icon: 'duplicate' },
        { sep: true }, { label: '왼쪽으로 이동', value: 'left', disabled: i === 0 }, { label: '오른쪽으로 이동', value: 'right', disabled: i === this.sheets.length - 1 },
        { label: '탭 색', submenu: [{ label: '없음', value: 'tc:' }, ...['#c00000', '#ff9900', '#ffc000', '#70ad47', '#0070c0', '#7030a0', '#7f7f7f'].map((c) => ({ label: c, swatch: c, value: 'tc:' + c }))] },
        { sep: true }, { label: '숨기기', value: 'hide' }, { label: '숨기기 취소…', value: 'unhide', disabled: !hidden.length },
      ], { x: e.clientX, y: e.clientY });
      if (!v) return;
      if (v === 'ins') this.addSheet(i);
      else if (v === 'del') this.deleteSheet(i);
      else if (v === 'ren') this.renameSheet(i);
      else if (v === 'dup') { const c = this.sheets[i].clone(this.uniqueSheetName(this.sheets[i].name)); this.tx(() => this.sheets.splice(i + 1, 0, c), true); this.switchSheet(i + 1); }
      else if (v === 'left' || v === 'right') { const j = v === 'left' ? i - 1 : i + 1; this.tx(() => { const [s] = this.sheets.splice(i, 1); this.sheets.splice(j, 0, s); }, true); this.switchSheet(j); }
      else if (v.startsWith('tc:')) this.tx(() => { this.sheets[i].tabColor = v.slice(3) || null; }, true);
      else if (v === 'hide') { if (this.sheets.filter((s) => s.state === 'visible').length <= 1) return OL.toast('표시된 시트가 하나 이상 있어야 합니다.', 'warn'); this.tx(() => { this.sheets[i].state = 'hidden'; }, true); this.switchSheet(this.sheets.findIndex((s) => s.state === 'visible')); }
      else if (v === 'unhide') { const pick = await OL.menu(hidden.map((x) => ({ label: x.s.name, value: x.j })), { x: e.clientX, y: e.clientY }); if (pick != null) { this.tx(() => { this.sheets[pick].state = 'visible'; }, true); this.switchSheet(pick); } }
    }

    /* ================= zoom ================= */
    setZoom(z) {
      this.zoom = OL.clamp(Math.round(z * 100) / 100, 0.3, 4);
      this.invalidateGeo();
      this.dispCache = new WeakMap();
      this.renderSoon();
      this.syncObjects();
    }
    fitWidth() { this.setZoom(1); }

    onActivate() { this.invalidateGeo(); this.renderSoon(); setTimeout(() => { this.focus(); this.syncObjects(); }, 0); }
    destroy() { this.chartObjs.forEach((o) => { try { o.chart && o.chart.destroy(); } catch (e) {} }); }
  }

  function range(a, b) { const o = []; for (let i = a; i <= b; i++) o.push(i); return o; }
  // value parsing for typed text
  function parseValue(t) {
    const s = t.trim();
    if (/^(true|false)$/i.test(s)) return { v: s.toUpperCase() === 'TRUE' };
    let m;
    if ((m = /^([-+]?)(\d{1,3}(,\d{3})+|\d+)(\.\d+)?([eE][-+]?\d+)?$/.exec(s))) {
      const v = parseFloat(s.replace(/,/g, ''));
      const nf = s.includes(',') ? (m[4] ? '#,##0.' + '0'.repeat(Math.min(4, m[4].length - 1)) : '#,##0') : null;
      return { v, nf };
    }
    if ((m = /^([-+]?\d*\.?\d+)%$/.exec(s))) { const dec = (m[1].split('.')[1] || '').length; return { v: parseFloat(m[1]) / 100, nf: dec ? '0.' + '0'.repeat(dec) + '%' : '0%' }; }
    if ((m = /^([-+]?)[₩\\]\s?([\d,]+(\.\d+)?)$/.exec(s))) return { v: parseFloat((m[1] || '') + m[2].replace(/,/g, '')), nf: '"₩"#,##0' };
    if ((m = /^([-+]?)\$\s?([\d,]+(\.\d+)?)$/.exec(s))) return { v: parseFloat((m[1] || '') + m[2].replace(/,/g, '')), nf: '"$"#,##0.00' };
    if ((m = /^(\d{4})[-./](\d{1,2})[-./](\d{1,2})\.?$/.exec(s))) { const d = new Date(+m[1], +m[2] - 1, +m[3]); if (d.getMonth() === +m[2] - 1) return { v: F().dateToSerial(d), nf: 'yyyy-mm-dd', kind: 'date' }; }
    if ((m = /^(\d{4})[-./](\d{1,2})[-./](\d{1,2})\s+(\d{1,2}):(\d{2})(?::(\d{2}))?$/.exec(s))) { const d = new Date(+m[1], +m[2] - 1, +m[3], +m[4], +m[5], +(m[6] || 0)); return { v: F().dateToSerial(d), nf: 'yyyy-mm-dd h:mm', kind: 'date' }; }
    if ((m = /^(\d{1,2})\/(\d{1,2})$/.exec(s))) { const y = new Date().getFullYear(); const d = new Date(y, +m[1] - 1, +m[2]); if (+m[1] <= 12 && d.getDate() === +m[2]) return { v: F().dateToSerial(d), nf: 'm"월" d"일"', kind: 'date' }; }
    if ((m = /^(\d{1,2})월\s*(\d{1,2})일$/.exec(s))) { const y = new Date().getFullYear(); return { v: F().dateToSerial(new Date(y, +m[1] - 1, +m[2])), nf: 'm"월" d"일"', kind: 'date' }; }
    if ((m = /^(\d{4})년\s*(\d{1,2})월\s*(\d{1,2})일$/.exec(s))) return { v: F().dateToSerial(new Date(+m[1], +m[2] - 1, +m[3])), nf: 'yyyy"년" m"월" d"일"', kind: 'date' };
    if ((m = /^(\d{1,2}):(\d{2})(?::(\d{2}))?$/.exec(s))) { if (+m[1] < 24) return { v: (+m[1] * 3600 + +m[2] * 60 + +(m[3] || 0)) / 86400, nf: m[3] ? 'h:mm:ss' : 'h:mm', kind: 'time' }; }
    if (/^[-+]?(\d+\.?\d*|\.\d+)([eE][-+]?\d+)?$/.test(s)) return { v: parseFloat(s) };
    return { v: t };
  }
  OL.xlParseValue = parseValue;
  OL.ExcelEditor = ExcelEditor;
  OL.xlRange = range;
})();
