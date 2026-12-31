/* 오피스 라이트 — 프레젠테이션(PowerPoint) 편집기 */
(function () {
  'use strict';
  const OL = window.OL;
  const h = OL.h;
  const PP = OL.pp;
  const PTPX = 96 / 72;

  const THEMES = [
    { name: '기본 흰색', bg: '#ffffff', title: '#1f2937', text: '#374151', accent: '#2f5fb3' },
    { name: '네이비', bg: '#1f2a44', title: '#ffffff', text: '#e5e7eb', accent: '#f0b429' },
    { name: '연한 회색', bg: '#f3f4f6', title: '#111827', text: '#374151', accent: '#0f766e' },
    { name: '숲 초록', bg: '#ffffff', title: '#1e7b4d', text: '#2d3a33', accent: '#1e7b4d' },
    { name: '따뜻한 베이지', bg: '#fbf6ee', title: '#7c2d12', text: '#44403c', accent: '#c2410c' },
    { name: '블랙', bg: '#111111', title: '#ffffff', text: '#d4d4d4', accent: '#38bdf8' },
    { name: '스카이', bg: '#eef6ff', title: '#0b4a8b', text: '#1e3a5f', accent: '#2563eb' },
  ];
  const LAYOUTS = [
    { id: 'title', label: '제목 슬라이드' }, { id: 'content', label: '제목 및 내용' }, { id: 'section', label: '구역 머리글' },
    { id: 'two', label: '콘텐츠 2개' }, { id: 'compare', label: '비교' }, { id: 'titleOnly', label: '제목만' }, { id: 'blank', label: '빈 화면' },
  ];
  const NUMFMT = {
    arabicPeriod: (n) => n + '.', arabicParenR: (n) => n + ')', arabicParenBoth: (n) => '(' + n + ')', arabicPlain: (n) => String(n),
    alphaLcPeriod: (n) => String.fromCharCode(96 + ((n - 1) % 26) + 1) + '.', alphaUcPeriod: (n) => String.fromCharCode(64 + ((n - 1) % 26) + 1) + '.', alphaLcParenR: (n) => String.fromCharCode(96 + ((n - 1) % 26) + 1) + ')',
    romanLcPeriod: (n) => roman(n).toLowerCase() + '.', romanUcPeriod: (n) => roman(n) + '.', circleNumDbPlain: (n) => String.fromCharCode(0x2460 + n - 1),
  };
  function roman(n) { const m = [[1000, 'M'], [900, 'CM'], [500, 'D'], [400, 'CD'], [100, 'C'], [90, 'XC'], [50, 'L'], [40, 'XL'], [10, 'X'], [9, 'IX'], [5, 'V'], [4, 'IV'], [1, 'I']]; let s = ''; for (const [v, r] of m) while (n >= v) { s += r; n -= v; } return s; }

  /* ================= rendering (shared) ================= */
  function runCSS(r, model, ph) {
    const fonts = [r.font, r.fontEA, ph === 'title' ? model.theme.head : model.theme.font].filter(Boolean);
    let s = `font-family:${fonts.map((f) => `'${f}'`).join(',')},'Malgun Gothic',sans-serif;`;
    const size = r.size || 18;
    if (r.va) s += `vertical-align:${r.va};font-size:${size * PTPX * 0.65}px;`;
    else s += `font-size:${size * PTPX}px;`;
    if (r.b) s += 'font-weight:bold;';
    if (r.i) s += 'font-style:italic;';
    if (r.u || r.s) s += `text-decoration:${r.u ? 'underline' : ''} ${r.s ? 'line-through' : ''};`;
    if (r.color) s += `color:${r.color};`;
    if (r.hl) s += `background:${r.hl};`;
    return s;
  }
  function parasHTML(paras, model, ph, imgURL) {
    let html = '';
    const counters = {};
    (paras || []).forEach((p) => {
      const lvl = p.lvl || 0;
      Object.keys(counters).forEach((k) => { if (+k > lvl) delete counters[k]; });
      let bu = '';
      const firstRun = p.runs[0] || { size: p.endSize };
      if (p.bullet && p.runs.some((r) => r.t.trim())) {
        let txt;
        if (p.bullet.num) { counters[lvl] = (counters[lvl] || (p.bullet.start || 1) - 1) + 1; txt = (NUMFMT[p.bullet.num] || NUMFMT.arabicPeriod)(counters[lvl]); }
        else { delete counters[lvl]; txt = p.bullet.char || '•'; }
        const ind = -(p.indent != null ? p.indent : -24);
        bu = `<span class="bu" contenteditable="false" style="${runCSS(Object.assign({}, firstRun, { u: 0, s: 0, hl: null, link: null, color: p.buColor || firstRun.color }), model, ph)};display:inline-block;min-width:${Math.max(8, ind)}px;text-indent:0">${OL.esc(txt)}</span>`;
      } else if (!p.bullet) delete counters[lvl];
      const st = [];
      st.push('text-align:' + (p.align || 'left'));
      const marL = p.marL != null ? p.marL : p.bullet ? 24 + lvl * 24 : lvl * 24;
      if (marL) st.push(`padding-left:${marL}px`);
      if (p.bullet) st.push(`text-indent:${p.indent != null ? p.indent : -24}px`);
      else if (p.indent) st.push(`text-indent:${p.indent}px`);
      if (p.lhPt) st.push(`line-height:${p.lhPt * PTPX}px`);
      else st.push(`line-height:${Math.round((p.lh || 1) * 1.2 * 100) / 100}`);
      if (p.sb) st.push(`margin-top:${p.sb * PTPX}px`);
      if (p.sa) st.push(`margin-bottom:${p.sa * PTPX}px`);
      const data = { lvl: p.lvl || 0 };
      if (p.bullet) data.bullet = p.bullet;
      ['marL', 'indent', 'lh', 'lhPt', 'sb', 'sa', 'buColor'].forEach((k) => { if (p[k] != null) data[k] = p[k]; });
      let inner = '';
      p.runs.forEach((r) => {
        const parts = String(r.t).split('\n');
        parts.forEach((t, i) => {
          if (i > 0) inner += '<br>';
          if (t) inner += r.link ? `<a href="${OL.esc(r.link)}" style="${runCSS(r, model, ph)}">${OL.esc(t)}</a>` : `<span style="${runCSS(r, model, ph)}">${OL.esc(t)}</span>`;
        });
      });
      if (!inner || /<br>$/.test(inner)) inner += `<br>`;
      const emptyStyle = !p.runs.length || !p.runs.some((r) => r.t) ? `font-size:${(p.endSize || firstRun.size || 18) * PTPX}px;` : '';
      html += `<p style="${st.join(';')};${emptyStyle}" data-p='${OL.esc(JSON.stringify(data))}'>${bu}${inner}</p>`;
    });
    return html;
  }
  function shapeSVG(el) {
    const w = Math.max(1, el.w), hh = Math.max(1, el.h);
    const S = PP.SHAPES[el.shape] || PP.SHAPES.rect;
    const ln = el.line;
    const sw = ln ? Math.max(0.5, ln.w) : 0;
    const dash = ln && ln.dash === 'dash' ? ` stroke-dasharray="${sw * 4} ${sw * 3}"` : ln && ln.dash === 'dot' ? ` stroke-dasharray="${sw} ${sw * 2}"` : '';
    const flip = el.flipH || el.flipV ? ` transform="translate(${el.flipH ? w : 0} ${el.flipV ? hh : 0}) scale(${el.flipH ? -1 : 1} ${el.flipV ? -1 : 1})"` : '';
    return `<svg class="pe-svg" width="${w}" height="${hh}" viewBox="0 0 ${w} ${hh}" overflow="visible"><path d="${S.path(w, hh)}"${flip} fill="${el.fill || 'none'}"${el.fill && el.fillA != null ? ` fill-opacity="${el.fillA}"` : ''} stroke="${ln ? ln.color : 'none'}" stroke-width="${sw}"${dash} fill-rule="evenodd"/></svg>`;
  }
  function lineSVG(el) {
    const w = Math.max(1, el.w), hh = Math.max(0, el.h);
    const ln = el.line || { color: '#000', w: 1 };
    let x1 = 0, y1 = 0, x2 = w, y2 = hh;
    if (el.flipH) { x1 = w; x2 = 0; }
    if (el.flipV) { y1 = hh; y2 = 0; }
    const id = 'ar' + el.id;
    const dash = ln.dash === 'dash' ? ` stroke-dasharray="${ln.w * 4} ${ln.w * 3}"` : ln.dash === 'dot' ? ` stroke-dasharray="${ln.w} ${ln.w * 2}"` : '';
    const marker = `<defs><marker id="${id}" viewBox="0 0 10 10" refX="8" refY="5" markerWidth="${Math.max(3, 6 - ln.w / 2)}" markerHeight="${Math.max(3, 6 - ln.w / 2)}" orient="auto-start-reverse"><path d="M0 0L10 5L0 10z" fill="${ln.color}"/></marker></defs>`;
    return `<svg class="pe-svg" width="${w}" height="${Math.max(1, hh)}" viewBox="0 0 ${w} ${Math.max(1, hh)}" overflow="visible">${marker}<line x1="${x1}" y1="${y1}" x2="${x2}" y2="${y2}" stroke="${ln.color}" stroke-width="${ln.w}"${dash}${ln.tail ? ` marker-end="url(#${id})"` : ''}${ln.head ? ` marker-start="url(#${id})"` : ''}/></svg>`;
  }
  function imgHTML(el, urlOf) {
    const src = urlOf(el.img);
    if (el.crop) {
      const c = el.crop;
      const fw = el.w / Math.max(0.01, 1 - c.l - c.r), fh = el.h / Math.max(0.01, 1 - c.t - c.b);
      return `<div class="pe-crop"><img src="${src}" draggable="false" style="position:absolute;left:${-c.l * fw}px;top:${-c.t * fh}px;width:${fw}px;height:${fh}px"></div>`;
    }
    return `<img src="${src}" draggable="false" style="width:100%;height:100%${el.round ? ';border-radius:50%' : ''}">`;
  }
  function tableHTML(el, model) {
    const t = el.table;
    const totalW = t.colW.reduce((a, b) => a + b, 0) || el.w;
    const sx = el.w / totalW;
    const bw = (t.border && t.border.w) || 1, bc = (t.border && t.border.color) || '#000';
    let html = `<table class="pe-table" style="width:${el.w}px"><colgroup>${t.colW.map((w) => `<col style="width:${w * sx}px">`).join('')}</colgroup>`;
    t.rows.forEach((row, ri) => {
      html += `<tr style="height:${t.rowH[ri] || 30}px">`;
      row.forEach((c, ci) => {
        if (c.merged) return;
        html += `<td data-r="${ri}" data-c="${ci}"${c.cs > 1 ? ` colspan="${c.cs}"` : ''}${c.rs > 1 ? ` rowspan="${c.rs}"` : ''} style="border:${bw}px solid ${bc};${c.fill ? `background:${c.fill};` : ''}vertical-align:${c.valign || 'top'}"><div class="pe-tx">${parasHTML(c.paras, model, null)}</div></td>`;
      });
      html += '</tr>';
    });
    return html + '</table>';
  }
  function elHTML(el, model, urlOf, o) {
    const tf = [];
    if (el.rot) tf.push(`rotate(${el.rot}deg)`);
    let inner = '';
    if (el.type === 'shape') inner += shapeSVG(el);
    else if (el.type === 'line') inner += lineSVG(el);
    else if (el.type === 'image') inner += imgHTML(el, urlOf);
    else if (el.type === 'table') inner += tableHTML(el, model);
    else if (el.type === 'chart') inner += OL.chartx ? OL.chartx.svg(el.chart, el.w, el.h) : '';
    if (el.type === 'text' || el.type === 'shape') {
      const pad = el.pad || [9.6, 4.8, 9.6, 4.8];
      const hasText = el.paras && el.paras.some((p) => p.runs.some((r) => r.t));
      const hint = !hasText && el.hint && o && o.hints ? `<div class="ph-hint" style="${runCSS((el.paras && el.paras[0] && el.paras[0].runs[0]) || { size: el.ph === 'title' ? 32 : 20 }, model, el.ph)};text-align:${(el.paras && el.paras[0] && el.paras[0].align) || 'left'}">${OL.esc(el.hint)}</div>` : '';
      inner += `<div class="pe-text v-${el.valign || 'top'}${el.nowrap ? ' nowrap' : ''}" style="padding:${pad[1]}px ${pad[2]}px ${pad[3]}px ${pad[0]}px">${hint}<div class="pe-tx">${parasHTML(el.paras && el.paras.length ? el.paras : [PP.para('')], model, el.ph)}</div></div>`;
    }
    return `<div class="pe pe-${el.type}${el.locked ? ' locked' : ''}" data-id="${el.id}" style="left:${el.x}px;top:${el.y}px;width:${Math.max(1, el.w)}px;height:${Math.max(el.type === 'line' ? 1 : 1, el.h)}px${tf.length ? ';transform:' + tf.join(' ') : ''}">${inner}</div>`;
  }
  function slideHTML(slide, model, urlOf, o) {
    const bg = slide.bg || {};
    let bgCss = `background:${bg.color || '#ffffff'};`;
    if (bg.grad) bgCss = `background:linear-gradient(135deg,${bg.grad.join(',')});`;
    if (bg.img) bgCss = `background:#fff url('${urlOf(bg.img)}') center/cover no-repeat;`;
    return `<div class="ps" style="width:${model.w}px;height:${model.h}px;${bgCss}">${slide.els.map((el) => elHTML(el, model, urlOf, o)).join('')}</div>`;
  }

  /* ================= editor ================= */
  class PptEditor {
    constructor(tab) {
      this.type = 'ppt';
      this.tab = tab;
      this.model = PP.newPres(1280, 720);
      this.cur = 0;
      this.sel = [];
      this.zoom = null; // null = fit
      this.undoStack = []; this.redoStack = [];
      this.urls = new Map();
      this.build();
      this.renderSoon = OL.raf(() => this.render());
      this.thumbsSoon = OL.debounce(() => this.renderThumbs(), 250);
    }
    get slide() { return this.model.slides[this.cur]; }
    urlOf(img) {
      if (!img) return '';
      let u = this.urls.get(img.bytes);
      if (!u) { u = URL.createObjectURL(new Blob([img.bytes], { type: img.mime })); this.urls.set(img.bytes, u); }
      return u;
    }
    dataURLOf(img) { return OL.bytesToDataURL(img.bytes, img.mime); }

    build() {
      this.el = h('div', { class: 'doc-view ppt-view' });
      this.panel = h('div', { class: 'pv-left', tabindex: '0' });
      this.stage = h('div', { class: 'pv-stage', tabindex: '0' });
      this.wrap = h('div', { class: 'pv-wrap' });
      this.overlay = h('div', { class: 'pv-overlay' });
      this.stage.append(this.wrap, this.overlay);
      this.notes = h('textarea', { class: 'pv-notes', placeholder: '여기에 슬라이드 노트(발표자 메모)를 입력하세요', spellcheck: 'false' });
      this.notesBar = h('div', { class: 'pv-notesbar' }, this.notes);
      const center = h('div', { class: 'pv-center' }, this.stage, this.notesBar);
      this.el.append(this.panel, center);
      this.bind();
    }
    bind() {
      new ResizeObserver(() => this.renderSoon()).observe(this.stage);
      this.stage.addEventListener('mousedown', (e) => this.onDown(e));
      this.stage.addEventListener('dblclick', (e) => this.onDbl(e));
      this.stage.addEventListener('contextmenu', (e) => this.onContext(e));
      this.stage.addEventListener('keydown', (e) => this.onKey(e));
      this.stage.addEventListener('paste', (e) => this.onPaste(e));
      this.stage.addEventListener('copy', (e) => { if (!this.editing && this.sel.length) { e.preventDefault(); this.copySel(e.clipboardData, false); } });
      this.stage.addEventListener('cut', (e) => { if (!this.editing && this.sel.length) { e.preventDefault(); this.copySel(e.clipboardData, true); } });
      this.stage.addEventListener('wheel', (e) => {
        if (e.ctrlKey) { e.preventDefault(); this.setZoom((this.zoom || this.fitScale()) * (e.deltaY < 0 ? 1.1 : 1 / 1.1)); OL.emit('status'); }
        else if (!this.editing && this.stage.scrollHeight <= this.stage.clientHeight + 2) {
          const now = Date.now(); if (now - (this._wheelT || 0) < 350 || Math.abs(e.deltaY) < 20) return; this._wheelT = now;
          this.go(this.cur + (e.deltaY > 0 ? 1 : -1));
        }
      }, { passive: false });
      this.notes.addEventListener('focus', () => { this.notesBefore = this.slide.notes || ''; });
      this.notes.addEventListener('input', () => { this.slide.notes = this.notes.value; this.markDirty(); });
      this.notes.addEventListener('blur', () => { if ((this.notesBefore || '') !== this.notes.value) { const now = this.notes.value; this.slide.notes = this.notesBefore; this.snap(); this.slide.notes = now; } });
      this.panel.addEventListener('keydown', (e) => this.onPanelKey(e));
      this.panel.addEventListener('contextmenu', (e) => { const t = e.target.closest('.pv-th'); e.preventDefault(); if (t) this.go(+t.dataset.i); this.slideMenu(e); });
      this.panel.addEventListener('mousedown', (e) => this.onPanelDown(e));
    }
    isActive() { return OL.app && OL.app.activeTab() === this.tab; }
    focus() { if (!this.editing) this.stage.focus({ preventScroll: true }); }
    markDirty() { if (this.tab) OL.app.setDirty(this.tab, true); }

    /* ----- undo ----- */
    snap() {
      this.undoStack.push({ model: PP.clone(this.model), cur: this.cur });
      if (this.undoStack.length > 80) this.undoStack.shift();
      this.redoStack = [];
    }
    changed(structural) {
      this.markDirty();
      this.renderSoon();
      if (structural) this.renderThumbs(); else this.updateThumb(this.cur);
      OL.emit('ribbon-state'); OL.emit('status');
    }
    undo() {
      if (this.editing) { document.execCommand('undo'); return; }
      const s = this.undoStack.pop(); if (!s) return;
      this.redoStack.push({ model: PP.clone(this.model), cur: this.cur });
      this.model = s.model; this.cur = Math.min(s.cur, this.model.slides.length - 1); this.sel = [];
      this.changed(true);
    }
    redo() {
      if (this.editing) { document.execCommand('redo'); return; }
      const s = this.redoStack.pop(); if (!s) return;
      this.undoStack.push({ model: PP.clone(this.model), cur: this.cur });
      this.model = s.model; this.cur = Math.min(s.cur, this.model.slides.length - 1); this.sel = [];
      this.changed(true);
    }

    /* ----- geometry ----- */
    fitScale() {
      const W = this.stage.clientWidth - 64, H = this.stage.clientHeight - 48;
      return Math.max(0.05, Math.min(W / this.model.w, H / this.model.h));
    }
    scale() { return this.zoom || this.fitScale(); }
    setZoom(z) { this.zoom = z ? OL.clamp(z, 0.1, 4) : null; this.renderSoon(); }
    toSlide(e) { const r = this.wrap.getBoundingClientRect(); const s = this.scale(); return { x: (e.clientX - r.left) / s, y: (e.clientY - r.top) / s }; }
    findEl(id) { return this.slide.els.find((x) => x.id === id); }

    /* ----- render ----- */
    render() {
      if (!this.el.isConnected || this.el.offsetParent === null || !this.slide) return;
      if (this.editing) { this.renderOverlay(); return; }
      const s = this.scale();
      const W = this.model.w * s, H = this.model.h * s;
      const sw = this.stage.clientWidth, sh = this.stage.clientHeight;
      this.wrap.style.width = W + 'px'; this.wrap.style.height = H + 'px';
      this.wrap.style.left = Math.max(32, (sw - W) / 2) + 'px'; this.wrap.style.top = Math.max(24, (sh - H) / 2) + 'px';
      this.stage.classList.toggle('scrolly', H + 48 > sh || W + 64 > sw);
      this.wrap.innerHTML = slideHTML(this.slide, this.model, (i) => this.urlOf(i), { hints: true });
      const ps = this.wrap.firstChild;
      ps.style.transform = `scale(${s})`;
      ps.style.transformOrigin = '0 0';
      if (document.activeElement !== this.notes) this.notes.value = this.slide.notes || '';
      this.renderOverlay();
      if (!this._thumbsBuilt) this.renderThumbs();
      this.highlightThumb();
    }
    renderOverlay() {
      const s = this.scale();
      const wr = this.wrap.getBoundingClientRect(), sr = this.stage.getBoundingClientRect();
      const ox = wr.left - sr.left + this.stage.scrollLeft, oy = wr.top - sr.top + this.stage.scrollTop;
      let html = '';
      const els = this.sel.map((id) => this.findEl(id)).filter(Boolean);
      els.forEach((el) => {
        const x = ox + el.x * s, y = oy + el.y * s, w = el.w * s, hh = Math.max(el.type === 'line' ? 2 : 1, el.h * s);
        html += `<div class="sel-box${this.editing && this.editing.id === el.id ? ' editing' : ''}" style="left:${x}px;top:${y}px;width:${w}px;height:${hh}px;${el.rot ? `transform:rotate(${el.rot}deg)` : ''}">`;
        if (els.length === 1 && !this.editing) {
          ['nw', 'n', 'ne', 'e', 'se', 's', 'sw', 'w'].forEach((d) => { html += `<i class="hd ${d}" data-h="${d}"></i>`; });
          if (el.type !== 'line') html += '<i class="rot" data-h="rot"></i>';
        }
        html += '</div>';
      });
      if (this.marquee) { const m = this.marquee; html += `<div class="marquee" style="left:${ox + Math.min(m.x1, m.x2) * s}px;top:${oy + Math.min(m.y1, m.y2) * s}px;width:${Math.abs(m.x2 - m.x1) * s}px;height:${Math.abs(m.y2 - m.y1) * s}px"></div>`; }
      if (this.guides) this.guides.forEach((g) => { html += g.v != null ? `<div class="guide v" style="left:${ox + g.v * s}px;top:${oy}px;height:${this.model.h * s}px"></div>` : `<div class="guide h" style="top:${oy + g.h * s}px;left:${ox}px;width:${this.model.w * s}px"></div>`; });
      this.overlay.innerHTML = html;
    }
    renderThumbs() {
      if (!this.model.slides.length) return;
      this._thumbsBuilt = true;
      const tw = 168, sc = tw / this.model.w;
      this.panel.innerHTML = '';
      this.model.slides.forEach((sl, i) => {
        const th = h('div', { class: 'pv-th' + (i === this.cur ? ' active' : '') + (sl.hidden ? ' hidden-slide' : ''), dataset: { i } });
        const num = h('span', { class: 'pv-num', text: String(i + 1) });
        const box = h('div', { class: 'pv-tbox', style: { width: tw + 'px', height: this.model.h * sc + 'px' } });
        box.innerHTML = slideHTML(sl, this.model, (im) => this.urlOf(im));
        const ps = box.firstChild; ps.style.transform = `scale(${sc})`; ps.style.transformOrigin = '0 0';
        th.append(num, box);
        this.panel.appendChild(th);
      });
      this.panel.appendChild(h('button', { class: 'pv-add', html: OL.icon('plus') + '<span>새 슬라이드</span>', onclick: () => this.addSlide('content') }));
      this.highlightThumb();
    }
    updateThumb(i) {
      const th = this.panel.querySelector(`.pv-th[data-i="${i}"] .pv-tbox`);
      if (!th) { this.thumbsSoon(); return; }
      const sc = 168 / this.model.w;
      th.innerHTML = slideHTML(this.model.slides[i], this.model, (im) => this.urlOf(im));
      const ps = th.firstChild; ps.style.transform = `scale(${sc})`; ps.style.transformOrigin = '0 0';
    }
    highlightThumb() {
      OL.$$('.pv-th', this.panel).forEach((t) => t.classList.toggle('active', +t.dataset.i === this.cur));
      const a = this.panel.querySelector('.pv-th.active');
      if (a) { const r = a.getBoundingClientRect(), pr = this.panel.getBoundingClientRect(); if (r.top < pr.top || r.bottom > pr.bottom) a.scrollIntoView({ block: 'nearest' }); }
    }
    go(i) {
      if (this.editing) this.endEdit();
      i = OL.clamp(i, 0, this.model.slides.length - 1);
      if (i === this.cur) return;
      this.cur = i; this.sel = [];
      this.render(); OL.emit('status'); OL.emit('ribbon-state');
    }

    /* ----- slides ----- */
    makeLayout(kind) {
      const W = this.model.w, H = this.model.h;
      const th = this.model.themeInfo || THEMES[0];
      const title = (x, y, w, hh, size, align, hint) => ({ id: OL.uid('e'), type: 'text', ph: 'title', hint: hint || '제목을 입력하세요', x: W * x, y: H * y, w: W * w, h: H * hh, valign: 'middle', pad: [9.6, 4.8, 9.6, 4.8], paras: [PP.para('', { align }, { size, b: 1, color: th.title })] });
      const body = (x, y, w, hh, size, bullets, hint, align) => ({ id: OL.uid('e'), type: 'text', ph: 'body', hint: hint || '텍스트를 입력하세요', x: W * x, y: H * y, w: W * w, h: H * hh, valign: 'top', pad: [9.6, 4.8, 9.6, 4.8], paras: [Object.assign(PP.para('', { align: align || 'left' }, { size, color: th.text }), bullets ? { bullet: { char: '•' }, marL: 24, indent: -24, sa: 6 } : {})] });
      switch (kind) {
        case 'title': return [title(0.08, 0.28, 0.84, 0.22, 40, 'center', '제목을 입력하세요'), body(0.12, 0.54, 0.76, 0.14, 20, false, '부제목을 입력하세요', 'center')];
        case 'content': return [title(0.05, 0.05, 0.9, 0.14, 32, 'left'), body(0.05, 0.22, 0.9, 0.7, 20, true)];
        case 'section': return [title(0.08, 0.36, 0.84, 0.18, 36, 'left', '구역 제목'), body(0.08, 0.56, 0.84, 0.12, 18, false, '설명')];
        case 'two': return [title(0.05, 0.05, 0.9, 0.14, 32, 'left'), body(0.05, 0.22, 0.435, 0.7, 18, true), body(0.515, 0.22, 0.435, 0.7, 18, true)];
        case 'compare': return [title(0.05, 0.05, 0.9, 0.14, 32, 'left'), body(0.05, 0.21, 0.435, 0.08, 20, false, '비교 항목 1'), body(0.05, 0.3, 0.435, 0.62, 18, true), body(0.515, 0.21, 0.435, 0.08, 20, false, '비교 항목 2'), body(0.515, 0.3, 0.435, 0.62, 18, true)];
        case 'titleOnly': return [title(0.05, 0.05, 0.9, 0.14, 32, 'left')];
        default: return [];
      }
    }
    newSlide(kind) {
      const th = this.model.themeInfo;
      return { id: OL.uid('s'), els: this.makeLayout(kind), notes: '', bg: { color: th ? th.bg : (this.slide && this.slide.bg && this.slide.bg.color) || '#ffffff' } };
    }
    addSlide(kind, at) {
      this.snap();
      const i = at == null ? this.cur + 1 : at;
      this.model.slides.splice(i, 0, this.newSlide(kind || 'content'));
      this.cur = i; this.sel = [];
      this.changed(true);
    }
    dupSlide(i) { i = i == null ? this.cur : i; this.snap(); const c = PP.clone(this.model.slides[i]); c.id = OL.uid('s'); c.els.forEach((e) => (e.id = OL.uid('e'))); this.model.slides.splice(i + 1, 0, c); this.cur = i + 1; this.changed(true); }
    delSlide(i) {
      i = i == null ? this.cur : i;
      this.snap();
      this.model.slides.splice(i, 1);
      if (!this.model.slides.length) this.model.slides.push(this.newSlide('title'));
      this.cur = Math.min(i, this.model.slides.length - 1); this.sel = [];
      this.changed(true);
    }
    moveSlide(from, to) {
      if (from === to) return;
      this.snap();
      const [s] = this.model.slides.splice(from, 1);
      this.model.slides.splice(to, 0, s);
      this.cur = to;
      this.changed(true);
    }
    toggleHidden(i) { i = i == null ? this.cur : i; this.snap(); this.model.slides[i].hidden = !this.model.slides[i].hidden; this.changed(true); }
    applyLayout(kind) {
      this.snap();
      const sl = this.slide;
      const old = sl.els.filter((e) => e.ph);
      const fresh = this.makeLayout(kind);
      // keep existing text in matching placeholders
      fresh.forEach((f) => { const o = old.find((x) => x.ph === f.ph && !x.used); if (o && o.paras && o.paras.some((p) => p.runs.some((r) => r.t))) { f.paras = o.paras; o.used = true; } });
      sl.els = sl.els.filter((e) => !e.ph).concat(fresh);
      old.forEach((o) => delete o.used);
      this.sel = [];
      this.changed();
    }
    async slideMenu(e) {
      const v = await OL.menu([
        { label: '새 슬라이드', value: 'new', icon: 'newslide', shortcut: 'Ctrl+M' }, { label: '슬라이드 복제', value: 'dup', icon: 'duplicate' }, { label: '슬라이드 삭제', value: 'del', icon: 'trash' },
        { sep: true }, { label: this.slide.hidden ? '슬라이드 숨기기 취소' : '슬라이드 숨기기', value: 'hide' },
        { label: '위로 이동', value: 'up', disabled: this.cur === 0 }, { label: '아래로 이동', value: 'down', disabled: this.cur === this.model.slides.length - 1 },
        { sep: true }, { label: '레이아웃', submenu: LAYOUTS.map((l) => ({ label: l.label, value: 'lay:' + l.id })) },
      ], { x: e.clientX, y: e.clientY });
      if (!v) return;
      if (v === 'new') this.addSlide('content'); else if (v === 'dup') this.dupSlide(); else if (v === 'del') this.delSlide(); else if (v === 'hide') this.toggleHidden();
      else if (v === 'up') this.moveSlide(this.cur, this.cur - 1); else if (v === 'down') this.moveSlide(this.cur, this.cur + 1);
      else if (v.startsWith('lay:')) this.applyLayout(v.slice(4));
    }
    onPanelKey(e) {
      const k = OL.shortcut(e);
      if (k === 'Delete' || k === 'Backspace') { e.preventDefault(); this.delSlide(); this.panel.focus(); }
      else if (k === 'ArrowDown' || k === 'ArrowRight' || k === 'PageDown') { e.preventDefault(); this.go(this.cur + 1); }
      else if (k === 'ArrowUp' || k === 'ArrowLeft' || k === 'PageUp') { e.preventDefault(); this.go(this.cur - 1); }
      else if (k === 'Ctrl+D') { e.preventDefault(); this.dupSlide(); }
      else if (k === 'Enter' || k === 'Ctrl+M') { e.preventDefault(); this.addSlide('content'); }
      else if (k === 'Ctrl+C') { e.preventDefault(); this.slideClip = PP.clone(this.slide); OL.toast('슬라이드를 복사했습니다.', { ms: 1200 }); }
      else if (k === 'Ctrl+V' && this.slideClip) { e.preventDefault(); this.snap(); const c = PP.clone(this.slideClip); c.id = OL.uid('s'); c.els.forEach((x) => (x.id = OL.uid('e'))); this.model.slides.splice(this.cur + 1, 0, c); this.cur++; this.changed(true); }
      else if (k === 'Ctrl+Z') { e.preventDefault(); this.undo(); }
      else if (k === 'Ctrl+Y') { e.preventDefault(); this.redo(); }
    }
    onPanelDown(e) {
      const t = e.target.closest('.pv-th');
      if (!t || e.button !== 0) return;
      const from = +t.dataset.i;
      this.go(from);
      this.panel.focus();
      const sy = e.clientY;
      let moved = false, line = null, to = from;
      const mv = (ev) => {
        if (Math.abs(ev.clientY - sy) > 6) moved = true;
        if (!moved) return;
        const ths = OL.$$('.pv-th', this.panel);
        to = ths.length;
        for (let i = 0; i < ths.length; i++) { const r = ths[i].getBoundingClientRect(); if (ev.clientY < r.top + r.height / 2) { to = i; break; } }
        if (!line) { line = h('div', { class: 'pv-dropline' }); this.panel.appendChild(line); }
        const ref = ths[Math.min(to, ths.length - 1)].getBoundingClientRect(), pr = this.panel.getBoundingClientRect();
        line.style.top = (to < ths.length ? ref.top : ref.bottom) - pr.top + this.panel.scrollTop - 3 + 'px';
      };
      const up = () => {
        document.removeEventListener('mousemove', mv); document.removeEventListener('mouseup', up);
        if (line) line.remove();
        if (moved) this.moveSlide(from, to > from ? to - 1 : to);
      };
      document.addEventListener('mousemove', mv); document.addEventListener('mouseup', up);
    }

    /* ----- stage mouse ----- */
    onDown(e) {
      if (e.button === 2) { const pe = e.target.closest('.pe'); if (pe && !pe.classList.contains('locked') && !this.sel.includes(pe.dataset.id)) { this.sel = [pe.dataset.id]; this.renderOverlay(); } return; }
      if (e.button !== 0) return;
      const hd = e.target.dataset && e.target.dataset.h;
      if (hd) { e.preventDefault(); if (hd === 'rot') this.startRotate(e); else this.startResize(e, hd); return; }
      const pe = e.target.closest('.pe');
      if (this.editing) {
        if (pe && pe.dataset.id === this.editing.id && (e.target.closest('.pe-tx') || this.editing.cell)) return;
        this.endEdit();
      }
      e.preventDefault();
      this.stage.focus({ preventScroll: true });
      if (pe && !pe.classList.contains('locked')) {
        const id = pe.dataset.id;
        if (e.shiftKey || e.ctrlKey) { this.sel = this.sel.includes(id) ? this.sel.filter((x) => x !== id) : this.sel.concat(id); this.renderOverlay(); OL.emit('ribbon-state'); return; }
        if (!this.sel.includes(id)) this.sel = [id];
        this.renderOverlay(); OL.emit('ribbon-state');
        this.startMove(e);
        return;
      }
      this.sel = [];
      const p0 = this.toSlide(e);
      this.marquee = { x1: p0.x, y1: p0.y, x2: p0.x, y2: p0.y };
      const mv = (ev) => { const p = this.toSlide(ev); this.marquee.x2 = p.x; this.marquee.y2 = p.y; this.renderOverlay(); };
      const up = () => {
        document.removeEventListener('mousemove', mv); document.removeEventListener('mouseup', up);
        const m = this.marquee; this.marquee = null;
        const x1 = Math.min(m.x1, m.x2), x2 = Math.max(m.x1, m.x2), y1 = Math.min(m.y1, m.y2), y2 = Math.max(m.y1, m.y2);
        if (x2 - x1 > 3 || y2 - y1 > 3) this.sel = this.slide.els.filter((el) => !el.locked && el.x >= x1 && el.y >= y1 && el.x + el.w <= x2 && el.y + el.h <= y2).map((el) => el.id);
        this.renderOverlay(); OL.emit('ribbon-state');
      };
      document.addEventListener('mousemove', mv); document.addEventListener('mouseup', up);
      this.renderOverlay(); OL.emit('ribbon-state');
    }
    snapTo(rect, ids) {
      const T = 6 / this.scale();
      const W = this.model.w, H = this.model.h;
      const xs = [0, W / 2, W], ys = [0, H / 2, H];
      this.slide.els.forEach((el) => { if (ids.includes(el.id) || el.locked && el.w > W * 0.9) return; xs.push(el.x, el.x + el.w / 2, el.x + el.w); ys.push(el.y, el.y + el.h / 2, el.y + el.h); });
      const guides = [];
      let dx = 0, dy = 0, best = T;
      [rect.x, rect.x + rect.w / 2, rect.x + rect.w].forEach((v) => xs.forEach((g) => { const d = g - v; if (Math.abs(d) < best) { best = Math.abs(d); dx = d; } }));
      best = T;
      [rect.y, rect.y + rect.h / 2, rect.y + rect.h].forEach((v) => ys.forEach((g) => { const d = g - v; if (Math.abs(d) < best) { best = Math.abs(d); dy = d; } }));
      const nx = rect.x + dx, ny = rect.y + dy;
      if (dx || best < T) { [nx, nx + rect.w / 2, nx + rect.w].forEach((v) => { if (xs.some((g) => Math.abs(g - v) < 0.5)) guides.push({ v }); }); }
      [ny, ny + rect.h / 2, ny + rect.h].forEach((v) => { if (ys.some((g) => Math.abs(g - v) < 0.5)) guides.push({ h: v }); });
      return { dx, dy, guides };
    }
    startMove(e) {
      const p0 = this.toSlide(e);
      const els = this.sel.map((id) => this.findEl(id)).filter(Boolean);
      const start = els.map((el) => ({ el, x: el.x, y: el.y }));
      let moved = false, snapped = false;
      const bb = () => { const x1 = Math.min(...els.map((x) => x.x)), y1 = Math.min(...els.map((x) => x.y)), x2 = Math.max(...els.map((x) => x.x + x.w)), y2 = Math.max(...els.map((x) => x.y + x.h)); return { x: x1, y: y1, w: x2 - x1, h: y2 - y1 }; };
      const mv = (ev) => {
        const p = this.toSlide(ev);
        let dx = p.x - p0.x, dy = p.y - p0.y;
        if (!moved && Math.abs(dx) + Math.abs(dy) < 3 / this.scale()) return;
        if (!moved) { moved = true; this.snap(); }
        if (ev.shiftKey) { if (Math.abs(dx) > Math.abs(dy)) dy = 0; else dx = 0; }
        start.forEach((s) => { s.el.x = s.x + dx; s.el.y = s.y + dy; });
        const sn = ev.altKey ? { dx: 0, dy: 0, guides: [] } : this.snapTo(bb(), this.sel);
        start.forEach((s) => { s.el.x += sn.dx; s.el.y += sn.dy; });
        this.guides = sn.guides; snapped = true;
        start.forEach((s) => { const d = this.wrap.querySelector(`.pe[data-id="${s.el.id}"]`); if (d) { d.style.left = s.el.x + 'px'; d.style.top = s.el.y + 'px'; } });
        this.renderOverlay();
      };
      const up = () => {
        document.removeEventListener('mousemove', mv); document.removeEventListener('mouseup', up);
        this.guides = null;
        start.forEach((s) => { s.el.x = Math.round(s.el.x * 10) / 10; s.el.y = Math.round(s.el.y * 10) / 10; });
        if (moved) this.changed(); else this.renderOverlay();
      };
      document.addEventListener('mousemove', mv); document.addEventListener('mouseup', up);
    }
    startResize(e, hd) {
      const el = this.findEl(this.sel[0]);
      if (!el) return;
      this.snap();
      const p0 = this.toSlide(e);
      const o = { x: el.x, y: el.y, w: el.w, h: el.h };
      const ratio = o.w / Math.max(1, o.h);
      const keep = el.type === 'image';
      const cos = Math.cos((-(el.rot || 0) * Math.PI) / 180), sin = Math.sin((-(el.rot || 0) * Math.PI) / 180);
      const mv = (ev) => {
        const p = this.toSlide(ev);
        let dx = p.x - p0.x, dy = p.y - p0.y;
        if (el.rot) { const rx = dx * cos - dy * sin, ry = dx * sin + dy * cos; dx = rx; dy = ry; }
        let { x, y, w, h: hh } = o;
        if (hd.includes('e')) w = o.w + dx;
        if (hd.includes('s')) hh = o.h + dy;
        if (hd.includes('w')) { w = o.w - dx; x = o.x + dx; }
        if (hd.includes('n')) { hh = o.h - dy; y = o.y + dy; }
        const minS = el.type === 'line' ? 0 : 8;
        if (w < minS) { if (hd.includes('w')) x -= minS - w; w = minS; }
        if (hh < minS) { if (hd.includes('n')) y -= minS - hh; hh = minS; }
        if ((keep !== ev.shiftKey) && hd.length === 2) { const nh = w / ratio; if (hd.includes('n')) y = o.y + o.h - nh; hh = nh; }
        Object.assign(el, { x, y, w, h: hh });
        if (el.type === 'table') this.scaleTable(el, o);
        const d = this.wrap.querySelector(`.pe[data-id="${el.id}"]`);
        if (d) d.outerHTML = elHTML(el, this.model, (i) => this.urlOf(i), { hints: true });
        this.renderOverlay();
      };
      const up = () => { document.removeEventListener('mousemove', mv); document.removeEventListener('mouseup', up); this.changed(); };
      document.addEventListener('mousemove', mv); document.addEventListener('mouseup', up);
    }
    scaleTable(el, o) {
      const t = el.table;
      const tw = t.colW.reduce((a, b) => a + b, 0), th = t.rowH.reduce((a, b) => a + b, 0);
      if (tw) t.colW = t.colW.map((w) => (w * el.w) / tw);
      if (th) t.rowH = t.rowH.map((x) => (x * el.h) / th);
    }
    startRotate(e) {
      const el = this.findEl(this.sel[0]);
      if (!el) return;
      this.snap();
      const cx = el.x + el.w / 2, cy = el.y + el.h / 2;
      const mv = (ev) => {
        const p = this.toSlide(ev);
        let a = (Math.atan2(p.y - cy, p.x - cx) * 180) / Math.PI + 90;
        if (ev.shiftKey) a = Math.round(a / 15) * 15; else if (Math.abs(((a % 90) + 90) % 90) < 4 || Math.abs(((a % 90) + 90) % 90) > 86) a = Math.round(a / 90) * 90;
        el.rot = ((Math.round(a) % 360) + 360) % 360;
        const d = this.wrap.querySelector(`.pe[data-id="${el.id}"]`);
        if (d) d.style.transform = el.rot ? `rotate(${el.rot}deg)` : '';
        this.renderOverlay();
      };
      const up = () => { document.removeEventListener('mousemove', mv); document.removeEventListener('mouseup', up); this.changed(); };
      document.addEventListener('mousemove', mv); document.addEventListener('mouseup', up);
    }
    onDbl(e) {
      const pe = e.target.closest('.pe');
      if (!pe || pe.classList.contains('locked')) return;
      const el = this.findEl(pe.dataset.id);
      if (!el) return;
      if (el.type === 'table') { const td = e.target.closest('td'); if (td) this.startEdit(el, { r: +td.dataset.r, c: +td.dataset.c }); return; }
      if (el.type === 'text' || el.type === 'shape') this.startEdit(el, null, e);
    }

    /* ----- text editing ----- */
    startEdit(el, cell, clickEv, selectAll) {
      if (this.editing) this.endEdit();
      this.sel = [el.id];
      this.render();
      const pe = this.wrap.querySelector(`.pe[data-id="${el.id}"]`);
      if (!pe) return;
      const tx = cell ? pe.querySelector(`td[data-r="${cell.r}"][data-c="${cell.c}"] .pe-tx`) : pe.querySelector('.pe-tx');
      if (!tx) return;
      const hint = pe.querySelector('.ph-hint'); if (hint) hint.remove();
      this.editing = { id: el.id, cell, tx, before: PP.clone(this.model) };
      pe.classList.add('editing');
      tx.contentEditable = 'true';
      tx.spellcheck = false;
      tx.focus();
      try { document.execCommand('styleWithCSS', false, true); document.execCommand('defaultParagraphSeparator', false, 'p'); } catch (er) {}
      const r = document.createRange();
      if (clickEv && document.caretRangeFromPoint) {
        const cr = document.caretRangeFromPoint(clickEv.clientX, clickEv.clientY);
        if (cr && tx.contains(cr.startContainer)) { r.setStart(cr.startContainer, cr.startOffset); r.collapse(true); }
        else { r.selectNodeContents(tx); r.collapse(false); }
      } else { r.selectNodeContents(tx); if (!selectAll) r.collapse(false); }
      const s = getSelection(); s.removeAllRanges(); s.addRange(r);
      tx.addEventListener('input', this._onTxInput = () => { this.markDirty(); this.fixSizeSpans(); });
      tx.addEventListener('keydown', this._onTxKey = (ev) => this.onTxKey(ev));
      tx.addEventListener('paste', this._onTxPaste = (ev) => { ev.preventDefault(); const t = ev.clipboardData.getData('text/plain'); document.execCommand('insertText', false, t); });
      this.renderOverlay();
      OL.emit('ribbon-state');
    }
    onTxKey(e) {
      const k = OL.shortcut(e);
      if (k === 'Escape') { e.preventDefault(); this.endEdit(); this.stage.focus(); return; }
      if (k === 'Tab' || k === 'Shift+Tab') {
        e.preventDefault();
        if (this.editing.cell) { this.moveCell(k === 'Tab' ? 1 : -1); return; }
        this.paraLevel(k === 'Tab' ? 1 : -1);
        return;
      }
      if (k === 'Ctrl+B') { e.preventDefault(); this.fmt('bold'); }
      else if (k === 'Ctrl+I') { e.preventDefault(); this.fmt('italic'); }
      else if (k === 'Ctrl+U') { e.preventDefault(); this.fmt('underline'); }
      else if (k === 'Ctrl+E') { e.preventDefault(); this.alignText('center'); }
      else if (k === 'Ctrl+L') { e.preventDefault(); this.alignText('left'); }
      else if (k === 'Ctrl+R') { e.preventDefault(); this.alignText('right'); }
      else if (k === 'Ctrl+]' || k === 'Ctrl+Shift+.') { e.preventDefault(); this.growFont(1); }
      else if (k === 'Ctrl+[' || k === 'Ctrl+Shift+,') { e.preventDefault(); this.growFont(-1); }
      else if (k === 'Enter') {
        // keep bullets/level on new paragraph: browser clones the p with data attr — fine
        setTimeout(() => this.refreshBullets(), 0);
      }
      else if (k === 'Backspace' || k === 'Delete') setTimeout(() => this.refreshBullets(), 0);
    }
    moveCell(d) {
      const el = this.findEl(this.editing.id);
      const cell = this.editing.cell;
      this.endEdit();
      const t = el.table;
      const list = [];
      t.rows.forEach((row, r) => row.forEach((c, ci) => { if (!c.merged) list.push({ r, c: ci }); }));
      const i = list.findIndex((x) => x.r === cell.r && x.c === cell.c) + d;
      if (i >= list.length) { this.tableOp(el, 'rowBelow', list[list.length - 1]); this.startEdit(this.findEl(el.id), { r: t.rows.length - 1, c: 0 }); return; }
      if (i < 0) return;
      this.startEdit(el, list[i], null, true);
    }
    endEdit() {
      const ed = this.editing;
      if (!ed) return;
      this.editing = null;
      const el = this.findEl(ed.id);
      ed.tx.removeEventListener('input', this._onTxInput);
      ed.tx.removeEventListener('keydown', this._onTxKey);
      ed.tx.removeEventListener('paste', this._onTxPaste);
      if (el) {
        const paras = this.parseParas(ed.tx, el);
        const target = ed.cell ? el.table.rows[ed.cell.r][ed.cell.c] : el;
        const prev = JSON.stringify(target.paras || []);
        target.paras = paras;
        if (!ed.cell && el.empty) delete el.empty;
        if (prev !== JSON.stringify(paras)) {
          this.undoStack.push({ model: ed.before, cur: this.cur });
          this.redoStack = [];
          if (!ed.cell && el.type === 'text' && !paras.some((p) => p.runs.some((r) => r.t.trim())) && !el.ph) { this.slide.els = this.slide.els.filter((x) => x !== el); this.sel = []; }
          if (!ed.cell && el.type === 'text' && el.autoGrow) this.autoGrow(el);
          this.markDirty();
        }
      }
      this.render();
      this.updateThumb(this.cur);
      OL.emit('ribbon-state');
    }
    autoGrow(el) {
      const d = this.wrap.querySelector(`.pe[data-id="${el.id}"] .pe-tx`);
      if (!d) return;
      const pad = el.pad || [9.6, 4.8, 9.6, 4.8];
      const need = d.scrollHeight + pad[1] + pad[3];
      if (need > el.h) el.h = Math.ceil(need);
    }
    parseParas(tx, el) {
      const paras = [];
      const blocks = Array.from(tx.children).filter((n) => /^(P|DIV|LI|H\d)$/.test(n.tagName));
      const list = blocks.length ? blocks : [tx];
      list.forEach((p) => {
        let data = {};
        try { data = JSON.parse(p.dataset.p || '{}'); } catch (e) {}
        const para = Object.assign({ align: (p.style.textAlign && p.style.textAlign !== 'start' ? p.style.textAlign : getComputedStyle(p).textAlign.replace('start', 'left').replace('end', 'right')) || 'left', runs: [] }, data);
        const pcs = getComputedStyle(p);
        const walk = (n) => {
          for (const c of n.childNodes) {
            if (c.nodeType === 3) {
              const t = c.nodeValue.replace(/​/g, '');
              if (!t) continue;
              const e = c.parentElement;
              if (e.closest('.bu')) continue;
              const cs = getComputedStyle(e);
              const r = { t };
              r.size = Math.round((parseFloat(cs.fontSize) / PTPX) * 10) / 10;
              if ((parseInt(cs.fontWeight, 10) || 400) >= 600) r.b = 1;
              if (cs.fontStyle === 'italic') r.i = 1;
              let u = false, s = false, hl = null;
              for (let a = e; a && a !== p; a = a.parentElement) { const l = getComputedStyle(a).textDecorationLine; if (l.includes('underline')) u = true; if (l.includes('line-through')) s = true; if (!hl) { const b = OL.rgbToHex(getComputedStyle(a).backgroundColor); if (b) hl = b; } }
              if (u) r.u = 1; if (s) r.s = 1; if (hl) r.hl = hl;
              const col = OL.rgbToHex(cs.color); if (col) r.color = col;
              const fams = cs.fontFamily.split(',').map((x) => x.trim().replace(/^['"]|['"]$/g, ''));
              if (fams[0] && !/^(Malgun Gothic|sans-serif)$/i.test(fams[0])) r.font = fams[0];
              if (fams[1] && fams[1] !== fams[0] && !/^(Malgun Gothic|sans-serif)$/i.test(fams[1])) r.fontEA = fams[1];
              if (cs.verticalAlign === 'super' || cs.verticalAlign === 'sub') { r.va = cs.verticalAlign; r.size = Math.round((r.size / 0.65) * 10) / 10; }
              const a = e.closest('a'); if (a && a.getAttribute('href')) r.link = a.getAttribute('href');
              const last = para.runs[para.runs.length - 1];
              if (last && JSON.stringify(Object.assign({}, last, { t: '' })) === JSON.stringify(Object.assign({}, r, { t: '' }))) last.t += t; else para.runs.push(r);
            } else if (c.nodeType === 1) {
              if (c.classList.contains('bu')) continue;
              if (c.tagName === 'BR') { if (c.nextSibling || (c.parentNode !== p && c.parentNode.nextSibling)) { const last = para.runs[para.runs.length - 1]; if (last) para.runs.push(Object.assign({}, last, { t: '\n' })); } continue; }
              walk(c);
            }
          }
        };
        walk(p);
        // trim trailing newline runs
        while (para.runs.length && para.runs[para.runs.length - 1].t === '\n') para.runs.pop();
        if (!para.runs.length) para.endSize = Math.round((parseFloat(pcs.fontSize) / PTPX) * 10) / 10;
        paras.push(para);
      });
      return paras.length ? paras : [PP.para('')];
    }
    refreshBullets() {
      if (!this.editing) return;
      const tx = this.editing.tx;
      const counters = {};
      Array.from(tx.children).forEach((p) => {
        let d = {};
        try { d = JSON.parse(p.dataset.p || '{}'); } catch (e) {}
        const lvl = d.lvl || 0;
        Object.keys(counters).forEach((k) => { if (+k > lvl) delete counters[k]; });
        let bu = p.querySelector(':scope > .bu');
        const hasText = p.textContent.replace(bu ? bu.textContent : '', '').trim().length > 0;
        if (!d.bullet) { if (bu) bu.remove(); delete counters[lvl]; return; }
        let txt;
        if (d.bullet.num) { counters[lvl] = (counters[lvl] || (d.bullet.start || 1) - 1) + 1; txt = (NUMFMT[d.bullet.num] || NUMFMT.arabicPeriod)(counters[lvl]); } else { delete counters[lvl]; txt = d.bullet.char || '•'; }
        if (!hasText) { if (bu) bu.style.visibility = 'hidden'; }
        if (!bu) { bu = document.createElement('span'); bu.className = 'bu'; bu.contentEditable = 'false'; bu.style.cssText = `display:inline-block;min-width:${-(d.indent != null ? d.indent : -24)}px;text-indent:0`; p.insertBefore(bu, p.firstChild); }
        else if (hasText) bu.style.visibility = '';
        bu.textContent = txt;
      });
    }
    selectedParas() {
      if (!this.editing) return [];
      const r = getSelection().rangeCount ? getSelection().getRangeAt(0) : null;
      const ps = Array.from(this.editing.tx.children);
      if (!r) return ps;
      const hit = ps.filter((p) => r.intersectsNode(p));
      return hit.length ? hit : ps;
    }
    setParaData(fn) {
      if (this.editing) {
        this.selectedParas().forEach((p) => {
          let d = {};
          try { d = JSON.parse(p.dataset.p || '{}'); } catch (e) {}
          fn(d);
          p.dataset.p = JSON.stringify(d);
          const marL = d.marL != null ? d.marL : d.bullet ? 24 + (d.lvl || 0) * 24 : (d.lvl || 0) * 24;
          p.style.paddingLeft = marL ? marL + 'px' : '';
          p.style.textIndent = d.bullet ? (d.indent != null ? d.indent : -24) + 'px' : d.indent ? d.indent + 'px' : '';
          p.style.lineHeight = d.lhPt ? d.lhPt * PTPX + 'px' : String(Math.round((d.lh || 1) * 1.2 * 100) / 100);
          p.style.marginTop = d.sb ? d.sb * PTPX + 'px' : '';
          p.style.marginBottom = d.sa ? d.sa * PTPX + 'px' : '';
        });
        this.refreshBullets();
        this.markDirty();
        return;
      }
      const els = this.selEls().filter((e) => e.paras);
      if (!els.length) return;
      this.snap();
      els.forEach((el) => el.paras.forEach((p) => { const d = p; fn(d); }));
      this.changed();
    }
    paraLevel(d) {
      this.setParaData((p) => { p.lvl = OL.clamp((p.lvl || 0) + d, 0, 8); if (p.marL != null) p.marL = Math.max(0, p.marL + d * 24); });
    }
    toggleBullet(kind, val) {
      this.setParaData((p) => {
        if (kind === 'none') { delete p.bullet; return; }
        const want = kind === 'num' ? { num: val || 'arabicPeriod', start: 1 } : { char: val || '•' };
        const same = p.bullet && ((kind === 'num' && p.bullet.num) || (kind === 'char' && p.bullet.char)) && !val;
        if (same) delete p.bullet; else { p.bullet = want; if (p.indent == null) p.indent = -24; }
      });
    }
    setLineSpacing(v) { this.setParaData((p) => { p.lh = v; delete p.lhPt; }); }

    /* ----- formatting ----- */
    selEls() { return this.sel.map((id) => this.findEl(id)).filter(Boolean); }
    textTargets(el) { if (el.type === 'table') { const out = []; el.table.rows.forEach((r) => r.forEach((c) => { if (!c.merged) out.push(c); })); return out; } return el.paras ? [el] : []; }
    fmtRuns(fn) {
      const els = this.selEls();
      if (!els.length) return;
      this.snap();
      els.forEach((el) => this.textTargets(el).forEach((t) => (t.paras || []).forEach((p) => { p.runs.forEach(fn); if (!p.runs.length) { const fake = { size: p.endSize }; fn(fake); p.endSize = fake.size; } })));
      this.changed();
    }
    fmt(cmd, val) {
      if (this.editing) {
        document.execCommand('styleWithCSS', false, true);
        document.execCommand(cmd, false, val);
        this.markDirty();
        OL.emit('ribbon-state');
        return;
      }
      const els = this.selEls();
      if (!els.length) return;
      const first = this.firstRun();
      const map = { bold: 'b', italic: 'i', underline: 'u', strikeThrough: 's' };
      if (map[cmd]) { const k = map[cmd]; const on = !(first && first[k]); this.fmtRuns((r) => { if (on) r[k] = 1; else delete r[k]; }); }
      else if (cmd === 'foreColor') this.fmtRuns((r) => { r.color = val; });
      else if (cmd === 'hiliteColor') this.fmtRuns((r) => { if (val === 'transparent' || val === 'none') delete r.hl; else r.hl = val; });
      else if (cmd === 'fontName') this.fmtRuns((r) => { r.font = val; r.fontEA = val; });
      else if (cmd === 'superscript' || cmd === 'subscript') { const v = cmd === 'superscript' ? 'super' : 'sub'; const on = !(first && first.va === v); this.fmtRuns((r) => { if (on) r.va = v; else delete r.va; }); }
      else if (cmd === 'removeFormat') this.fmtRuns((r) => { delete r.b; delete r.i; delete r.u; delete r.s; delete r.hl; delete r.va; });
    }
    firstRun() {
      const el = this.selEls()[0];
      if (!el) return null;
      const t = this.textTargets(el)[0];
      const p = t && t.paras && t.paras[0];
      return p ? p.runs[0] || { size: p.endSize } : null;
    }
    setSize(pt) {
      pt = parseFloat(pt);
      if (!(pt > 0 && pt < 400)) return;
      if (this.editing) {
        this.pendingSize = pt;
        document.execCommand('styleWithCSS', false, true);
        document.execCommand('fontSize', false, '7');
        this.fixSizeSpans();
        this.markDirty();
        return;
      }
      this.fmtRuns((r) => { r.size = pt; });
    }
    fixSizeSpans() {
      if (!this.editing || !this.pendingSize) return;
      this.editing.tx.querySelectorAll('span[style*="xxx-large"], font[size="7"]').forEach((s) => {
        if (s.tagName === 'FONT') { const sp = document.createElement('span'); sp.append(...s.childNodes); s.replaceWith(sp); sp.style.fontSize = this.pendingSize * PTPX + 'px'; }
        else s.style.fontSize = this.pendingSize * PTPX + 'px';
      });
    }
    growFont(d) {
      const cur = (this.state().size && parseFloat(this.state().size)) || 18;
      const list = OL.SIZES;
      const next = d > 0 ? list.find((x) => x > cur) || cur + 4 : [...list].reverse().find((x) => x < cur) || Math.max(1, cur - 2);
      this.setSize(next);
    }
    alignText(a) {
      if (this.editing) { document.execCommand({ left: 'justifyLeft', center: 'justifyCenter', right: 'justifyRight', justify: 'justifyFull' }[a]); this.markDirty(); OL.emit('ribbon-state'); return; }
      const els = this.selEls();
      if (!els.length) return;
      this.snap();
      els.forEach((el) => this.textTargets(el).forEach((t) => (t.paras || []).forEach((p) => (p.align = a))));
      this.changed();
    }
    setVAlign(v) {
      const els = this.selEls().filter((e) => e.type === 'text' || e.type === 'shape' || e.type === 'table');
      if (!els.length) return;
      if (this.editing) this.endEdit();
      this.snap();
      els.forEach((el) => { if (el.type === 'table') el.table.rows.forEach((r) => r.forEach((c) => (c.valign = v))); else el.valign = v; });
      this.changed();
    }
    setFill(c) {
      const els = this.selEls().filter((e) => e.type !== 'line' && e.type !== 'image' && e.type !== 'chart');
      if (!els.length) return OL.toast('채울 도형이나 텍스트 상자를 선택하세요.', 'warn');
      if (this.editing && this.editing.cell) { const el = this.findEl(this.editing.id); const cell = this.editing.cell; this.endEdit(); this.snap(); el.table.rows[cell.r][cell.c].fill = c === 'none' ? null : c; this.changed(); return; }
      if (this.editing) this.endEdit();
      this.snap();
      els.forEach((el) => { if (el.type === 'table') el.table.rows.forEach((r) => r.forEach((x) => (x.fill = c === 'none' ? null : c))); else if (el.type !== 'chart') { el.fill = c === 'none' ? null : c; delete el.fillA; if (el.type === 'text' && el.fill) { el.type = 'shape'; el.shape = 'rect'; } } });
      this.changed();
    }
    setLine(patch) {
      const els = this.selEls().filter((e) => e.type !== 'table' && e.type !== 'chart');
      if (!els.length) return OL.toast('윤곽선을 바꿀 개체를 선택하세요.', 'warn');
      if (this.editing) this.endEdit();
      this.snap();
      els.forEach((el) => {
        if (patch === null) { if (el.type !== 'line') el.line = null; return; }
        el.line = Object.assign({ color: '#000000', w: 1, dash: 'solid' }, el.line || {}, patch);
        if (el.type === 'text') { el.type = 'shape'; el.shape = 'rect'; }
      });
      this.changed();
    }

    /* ----- inserts ----- */
    center(w, hh) { return { x: (this.model.w - w) / 2, y: (this.model.h - hh) / 2 }; }
    addEl(el, edit) {
      this.snap();
      this.slide.els.push(el);
      this.sel = [el.id];
      this.changed();
      if (edit) setTimeout(() => this.startEdit(this.findEl(el.id), null, null, true), 0);
    }
    insertTextBox() {
      const w = 420, hh = 60;
      const th = this.model.themeInfo || THEMES[0];
      const p = this.center(w, hh);
      this.addEl({ id: OL.uid('e'), type: 'text', x: p.x, y: p.y, w, h: hh, autoGrow: true, valign: 'top', pad: [9.6, 4.8, 9.6, 4.8], paras: [PP.para('텍스트를 입력하세요', { align: 'left' }, { size: 20, color: th.text })] }, true);
    }
    insertShape(shape) {
      const th = this.model.themeInfo || THEMES[0];
      if (shape === 'line' || shape === 'arrow') {
        const p = this.center(300, 0);
        this.addEl({ id: OL.uid('e'), type: 'line', x: p.x, y: p.y, w: 300, h: 0, line: { color: th.title === '#ffffff' ? '#ffffff' : '#404040', w: 2, dash: 'solid', tail: shape === 'arrow' } });
        return;
      }
      const w = 240, hh = shape === 'rightArrow' || shape === 'leftArrow' || shape === 'leftRightArrow' ? 120 : 160;
      const p = this.center(w, hh);
      this.addEl({ id: OL.uid('e'), type: 'shape', shape, x: p.x, y: p.y, w, h: hh, fill: th.accent || '#4472c4', line: null, valign: 'middle', pad: [9.6, 4.8, 9.6, 4.8], paras: [PP.para('', { align: 'center' }, { size: 18, color: '#ffffff' })] });
    }
    async insertImage(blob) {
      const im = blob ? await OL.normalizeImage(blob) : await OL.readImageFile();
      if (!im) return;
      this.insertImageBytes(im.bytes, im.mime, im.w, im.h);
    }
    insertImageBytes(bytes, mime, w, hh) {
      const maxW = this.model.w * 0.7, maxH = this.model.h * 0.7;
      const k = Math.min(1, maxW / w, maxH / hh);
      w *= k; hh *= k;
      const p = this.center(w, hh);
      this.addEl({ id: OL.uid('e'), type: 'image', x: p.x, y: p.y, w, h: hh, img: { bytes, mime } });
    }
    insertTable(rows, cols, data) {
      const th = this.model.themeInfo || THEMES[0];
      const acc = th.accent || '#4472c4';
      const w = Math.min(this.model.w * 0.88, cols * 180), rh = 40;
      const hh = rows * rh;
      const p = this.center(w, hh);
      const t = { colW: Array(cols).fill(w / cols), rowH: Array(rows).fill(rh), border: { color: '#ffffff', w: 1 }, rows: [] };
      for (let r = 0; r < rows; r++) {
        const row = [];
        for (let c = 0; c < cols; c++) {
          const d = data && data[r] && data[r][c];
          const text = d ? (typeof d === 'object' ? d.text : String(d)) : '';
          const head = r === 0;
          const ro = { size: data ? 14 : 16, color: head ? '#ffffff' : '#222222' };
          if (head || (d && d.b)) ro.b = 1;
          if (d && d.color && !head) ro.color = d.color;
          row.push({ paras: [PP.para(text, { align: (d && d.align) || (head ? 'center' : 'left') }, ro)], fill: head ? acc : d && d.fill ? d.fill : r % 2 ? PP.mixHex(acc, '#ffffff', 0.8) : PP.mixHex(acc, '#ffffff', 0.9), valign: 'middle' });
        }
        t.rows.push(row);
      }
      if (hh > this.model.h * 0.8) { const k = (this.model.h * 0.8) / hh; t.rowH = t.rowH.map((x) => x * k); }
      this.addEl({ id: OL.uid('e'), type: 'table', x: p.x, y: Math.max(this.model.h * 0.18, p.y), w, h: t.rowH.reduce((a, b) => a + b, 0), table: t });
    }
    tableGridMenu() {
      const wrap = h('div', { class: 'tgrid' });
      const lab = h('div', { class: 'tgrid-l', text: '표 삽입' });
      const grid = h('div', { class: 'tgrid-g' });
      for (let r = 0; r < 8; r++) for (let c = 0; c < 10; c++) grid.appendChild(h('i', { dataset: { r, c } }));
      grid.addEventListener('mouseover', (e) => { const t = e.target; if (t.tagName !== 'I') return; const rr = +t.dataset.r, cc = +t.dataset.c; grid.querySelectorAll('i').forEach((x) => x.classList.toggle('on', +x.dataset.r <= rr && +x.dataset.c <= cc)); lab.textContent = `${cc + 1} × ${rr + 1} 표`; });
      grid.addEventListener('click', (e) => { const t = e.target; if (t.tagName !== 'I') return; OL.closeMenus(); this.insertTable(+t.dataset.r + 1, +t.dataset.c + 1); });
      wrap.append(lab, grid);
      return wrap;
    }
    tableOp(el, op, cell) {
      const t = el.table;
      this.snap();
      const R = t.rows.length, C = t.colW.length;
      const blank = (src) => ({ paras: [PP.para('', { align: 'left' }, { size: (src && src.paras && src.paras[0] && src.paras[0].runs[0] && src.paras[0].runs[0].size) || 16, color: '#222222' })], fill: src ? src.fill : null, valign: 'middle' });
      if (op === 'rowAbove' || op === 'rowBelow') { const at = op === 'rowAbove' ? cell.r : cell.r + 1; const src = t.rows[Math.min(cell.r + (op === 'rowBelow' && cell.r === 0 ? 1 : 0), R - 1)]; t.rows.splice(at, 0, src.map((c) => blank(c))); t.rowH.splice(at, 0, t.rowH[cell.r] || 40); el.h += t.rowH[cell.r] || 40; }
      else if (op === 'colLeft' || op === 'colRight') { const at = op === 'colLeft' ? cell.c : cell.c + 1; t.rows.forEach((row) => row.splice(at, 0, blank(row[cell.c]))); const w = t.colW[cell.c]; t.colW.splice(at, 0, w); el.w += w; }
      else if (op === 'delRow' && R > 1) { el.h -= t.rowH[cell.r]; t.rows.splice(cell.r, 1); t.rowH.splice(cell.r, 1); }
      else if (op === 'delCol' && C > 1) { el.w -= t.colW[cell.c]; t.rows.forEach((row) => row.splice(cell.c, 1)); t.colW.splice(cell.c, 1); }
      t.rows.forEach((row) => row.forEach((c) => { delete c.merged; delete c.cs; delete c.rs; }));
      this.changed();
    }

    /* ----- arrange ----- */
    zorder(op) {
      const els = this.slide.els;
      const ids = this.sel;
      if (!ids.length) return;
      this.snap();
      const picked = els.filter((e) => ids.includes(e.id)), rest = els.filter((e) => !ids.includes(e.id));
      if (op === 'front') this.slide.els = rest.concat(picked);
      else if (op === 'back') { const locked = rest.filter((e) => e.locked), other = rest.filter((e) => !e.locked); this.slide.els = locked.concat(picked, other); }
      else {
        const arr = els.slice();
        const order = op === 'forward' ? [...arr.keys()].reverse() : [...arr.keys()];
        order.forEach((i) => { if (!ids.includes(arr[i].id)) return; const j = op === 'forward' ? i + 1 : i - 1; if (j < 0 || j >= arr.length || ids.includes(arr[j].id)) return; [arr[i], arr[j]] = [arr[j], arr[i]]; });
        this.slide.els = arr;
      }
      this.changed();
    }
    alignObjs(op) {
      const els = this.selEls();
      if (!els.length) return;
      this.snap();
      const multi = els.length > 1;
      const box = multi ? { x: Math.min(...els.map((e) => e.x)), y: Math.min(...els.map((e) => e.y)), x2: Math.max(...els.map((e) => e.x + e.w)), y2: Math.max(...els.map((e) => e.y + e.h)) } : { x: 0, y: 0, x2: this.model.w, y2: this.model.h };
      if (op === 'disth' || op === 'distv') {
        const k = op === 'disth' ? 'x' : 'y', s = op === 'disth' ? 'w' : 'h';
        const sorted = els.slice().sort((a, b) => a[k] - b[k]);
        if (sorted.length < 3) { this.changed(); return; }
        const total = sorted.reduce((a, e) => a + e[s], 0);
        const span = sorted[sorted.length - 1][k] + sorted[sorted.length - 1][s] - sorted[0][k];
        const gap = (span - total) / (sorted.length - 1);
        let pos = sorted[0][k];
        sorted.forEach((e) => { e[k] = pos; pos += e[s] + gap; });
      } else els.forEach((e) => {
        if (op === 'left') e.x = box.x; if (op === 'right') e.x = box.x2 - e.w; if (op === 'center') e.x = (box.x + box.x2) / 2 - e.w / 2;
        if (op === 'top') e.y = box.y; if (op === 'bottom') e.y = box.y2 - e.h; if (op === 'middle') e.y = (box.y + box.y2) / 2 - e.h / 2;
      });
      this.changed();
    }
    rotateSel(deg, flip) {
      const els = this.selEls();
      if (!els.length) return;
      this.snap();
      els.forEach((e) => { if (flip === 'h') e.flipH = !e.flipH; else if (flip === 'v') e.flipV = !e.flipV; else e.rot = (((e.rot || 0) + deg) % 360 + 360) % 360; });
      this.changed();
    }
    deleteSel() { if (!this.sel.length) return; this.snap(); this.slide.els = this.slide.els.filter((e) => !this.sel.includes(e.id)); this.sel = []; this.changed(); }
    duplicateSel() {
      const els = this.selEls();
      if (!els.length) return;
      this.snap();
      const copies = els.map((e) => { const c = PP.clone(e); c.id = OL.uid('e'); c.x += 20; c.y += 20; delete c.ph; delete c.locked; return c; });
      this.slide.els.push(...copies);
      this.sel = copies.map((c) => c.id);
      this.changed();
    }
    copySel(cd, cut) {
      const els = this.selEls();
      this.clip = PP.clone(els);
      const text = els.map((e) => (e.type === 'table' ? e.table.rows.map((r) => r.map((c) => PP.elText(c)).join('\t')).join('\n') : PP.elText(e))).filter(Boolean).join('\n');
      this.clipText = '⁣' + (text || '[개체]');
      try { cd.setData('text/plain', this.clipText); } catch (e) {}
      if (cut) this.deleteSel();
    }
    onPaste(e) {
      if (this.editing) return;
      const cd = e.clipboardData;
      const text = cd.getData('text/plain');
      const files = Array.from(cd.files || []).filter((f) => f.type.startsWith('image/'));
      e.preventDefault();
      if (this.clip && text === this.clipText) {
        this.snap();
        const copies = this.clip.map((x) => { const c = PP.clone(x); c.id = OL.uid('e'); if (this.slide.els.some((y) => y.x === c.x && y.y === c.y)) { c.x += 20; c.y += 20; } delete c.locked; return c; });
        this.slide.els.push(...copies);
        this.sel = copies.map((c) => c.id);
        this.clip = copies.map((c) => PP.clone(c));
        this.changed();
        return;
      }
      if (files.length) { this.insertImage(files[0]); return; }
      const html = cd.getData('text/html');
      if (html && /<table/i.test(html)) {
        const doc = new DOMParser().parseFromString(html, 'text/html');
        const tb = doc.querySelector('table');
        const data = Array.from(tb.rows).map((tr) => Array.from(tr.cells).map((td) => ({ text: td.textContent.trim() })));
        if (data.length && data[0].length) { this.insertTable(data.length, Math.max(...data.map((r) => r.length)), data); return; }
      }
      if (text) {
        const th = this.model.themeInfo || THEMES[0];
        const lines = text.replace(/\r/g, '').split('\n');
        const w = 600, hh = Math.min(this.model.h * 0.7, 30 * lines.length + 20);
        const p = this.center(w, hh);
        this.addEl({ id: OL.uid('e'), type: 'text', x: p.x, y: p.y, w, h: hh, autoGrow: true, valign: 'top', pad: [9.6, 4.8, 9.6, 4.8], paras: lines.map((l) => PP.para(l, { align: 'left' }, { size: 18, color: th.text })) });
      }
    }

    /* ----- keyboard ----- */
    onKey(e) {
      if (this.editing) return;
      const k = OL.shortcut(e);
      const nudge = { ArrowLeft: [-1, 0], ArrowRight: [1, 0], ArrowUp: [0, -1], ArrowDown: [0, 1] };
      const base = k.replace(/^(Shift|Ctrl)\+/, '');
      if (nudge[base] && this.sel.length) {
        e.preventDefault();
        const step = e.shiftKey ? 10 : e.ctrlKey ? 0.5 : 2;
        if (!this._nudgeSnap) { this.snap(); this._nudgeSnap = true; setTimeout(() => (this._nudgeSnap = false), 800); }
        this.selEls().forEach((el) => { el.x += nudge[base][0] * step; el.y += nudge[base][1] * step; });
        this.changed();
        return;
      }
      if (nudge[base] && !this.sel.length) { e.preventDefault(); this.go(this.cur + (base === 'ArrowRight' || base === 'ArrowDown' ? 1 : -1)); return; }
      switch (k) {
        case 'Delete': case 'Backspace': e.preventDefault(); if (this.sel.length) this.deleteSel(); return;
        case 'Escape': this.sel = []; this.renderOverlay(); OL.emit('ribbon-state'); return;
        case 'Ctrl+A': e.preventDefault(); this.sel = this.slide.els.filter((x) => !x.locked).map((x) => x.id); this.renderOverlay(); return;
        case 'Ctrl+D': e.preventDefault(); this.duplicateSel(); return;
        case 'Ctrl+Z': e.preventDefault(); this.undo(); return;
        case 'Ctrl+Y': case 'Ctrl+Shift+Z': e.preventDefault(); this.redo(); return;
        case 'Ctrl+M': e.preventDefault(); this.addSlide('content'); return;
        case 'Ctrl+B': e.preventDefault(); this.fmt('bold'); return;
        case 'Ctrl+I': e.preventDefault(); this.fmt('italic'); return;
        case 'Ctrl+U': e.preventDefault(); this.fmt('underline'); return;
        case 'F5': e.preventDefault(); this.startShow(0); return;
        case 'Shift+F5': e.preventDefault(); this.startShow(this.cur); return;
        case 'PageDown': e.preventDefault(); this.go(this.cur + 1); return;
        case 'PageUp': e.preventDefault(); this.go(this.cur - 1); return;
        case 'Home': e.preventDefault(); this.go(0); return;
        case 'End': e.preventDefault(); this.go(this.model.slides.length - 1); return;
        case 'Enter': case 'F2': { const el = this.selEls()[0]; if (el && (el.type === 'text' || el.type === 'shape')) { e.preventDefault(); this.startEdit(el, null, null, k === 'Enter'); } return; }
      }
      if (e.key.length === 1 && !e.ctrlKey && !e.metaKey && !e.altKey) {
        const el = this.selEls()[0];
        if (el && this.sel.length === 1 && (el.type === 'text' || el.type === 'shape')) { this.startEdit(el, null, null, true); }
      }
    }
    async onContext(e) {
      e.preventDefault();
      if (this.editing) return;
      const pe = e.target.closest('.pe');
      const el = pe && this.findEl(pe.dataset.id);
      const at = { x: e.clientX, y: e.clientY };
      if (!el || el.locked) {
        const v = await OL.menu([{ label: '붙여넣기', value: 'paste', icon: 'paste', disabled: !this.clip }, { sep: true }, { label: '새 슬라이드', value: 'new', icon: 'newslide' }, { label: '레이아웃', submenu: LAYOUTS.map((l) => ({ label: l.label, value: 'lay:' + l.id })) }, { label: '배경 서식…', value: 'bg', icon: 'background' }], at);
        if (v === 'paste') { const dt = new DataTransfer(); dt.setData('text/plain', this.clipText); this.onPaste({ clipboardData: dt, preventDefault() {} }); }
        else if (v === 'new') this.addSlide('content'); else if (v === 'bg') this.bgMenu(e.target); else if (v && v.startsWith('lay:')) this.applyLayout(v.slice(4));
        return;
      }
      const td = e.target.closest('td');
      const items = [
        { label: '잘라내기', value: 'cut', icon: 'cut' }, { label: '복사', value: 'copy', icon: 'copy' }, { label: '복제', value: 'dup', icon: 'duplicate', shortcut: 'Ctrl+D' }, { label: '삭제', value: 'del', icon: 'trash' },
        { sep: true }, { label: '맨 앞으로 가져오기', value: 'z:front', icon: 'tofront' }, { label: '앞으로 가져오기', value: 'z:forward', icon: 'front' }, { label: '뒤로 보내기', value: 'z:backward', icon: 'back' }, { label: '맨 뒤로 보내기', value: 'z:back', icon: 'toback' },
      ];
      if (el.type === 'text' || el.type === 'shape') items.splice(4, 0, { label: '텍스트 편집', value: 'edit' });
      if (el.type === 'table' && td) items.push({ sep: true }, { label: '위에 행 삽입', value: 't:rowAbove', icon: 'insrow' }, { label: '아래에 행 삽입', value: 't:rowBelow', icon: 'insrow' }, { label: '왼쪽에 열 삽입', value: 't:colLeft', icon: 'inscol' }, { label: '오른쪽에 열 삽입', value: 't:colRight', icon: 'inscol' }, { label: '행 삭제', value: 't:delRow', icon: 'delrow' }, { label: '열 삭제', value: 't:delCol', icon: 'delcol' }, { label: '셀 채우기…', value: 't:fill', icon: 'fill' });
      if (el.type === 'image') items.push({ sep: true }, { label: '원래 비율로', value: 'ratio' }, { label: '원형으로 자르기', value: 'round' });
      const v = await OL.menu(items, at);
      if (!v) return;
      if (v === 'cut' || v === 'copy') { const dt = new DataTransfer(); this.copySel(dt, v === 'cut'); try { await navigator.clipboard.writeText(this.clipText); } catch (er) {} }
      else if (v === 'dup') this.duplicateSel(); else if (v === 'del') this.deleteSel(); else if (v === 'edit') this.startEdit(el, null, null, true);
      else if (v.startsWith('z:')) this.zorder(v.slice(2));
      else if (v.startsWith('t:')) { const cell = { r: +td.dataset.r, c: +td.dataset.c }; if (v === 't:fill') { const c = await OL.colorPicker(td, { allowNone: true }); if (c) { this.snap(); el.table.rows[cell.r][cell.c].fill = c === 'none' ? null : c; this.changed(); } } else this.tableOp(el, v.slice(2), cell); }
      else if (v === 'ratio') { const im = new Image(); im.src = this.urlOf(el.img); await im.decode().catch(() => {}); if (im.naturalWidth) { this.snap(); el.h = (el.w * im.naturalHeight) / im.naturalWidth; this.changed(); } }
      else if (v === 'round') { this.snap(); el.round = !el.round; this.changed(); }
    }

    /* ----- design ----- */
    async bgMenu(anchor) {
      const v = await OL.menu([{ label: '단색 채우기 (이 슬라이드)…', value: 'one' }, { label: '단색 채우기 (모든 슬라이드)…', value: 'all' }, { label: '그림으로 채우기…', value: 'img' }, { label: '배경 지우기 (흰색)', value: 'reset' }], anchor);
      if (!v) return;
      if (v === 'img') { const im = await OL.readImageFile(); if (!im) return; this.snap(); this.slide.bg = { img: { bytes: im.bytes, mime: im.mime } }; this.changed(); return; }
      if (v === 'reset') { this.snap(); this.slide.bg = { color: '#ffffff' }; this.changed(); return; }
      const c = await OL.colorPicker(anchor, {});
      if (!c) return;
      this.snap();
      (v === 'all' ? this.model.slides : [this.slide]).forEach((s) => (s.bg = { color: c }));
      this.changed(true);
    }
    applyTheme(t) {
      this.snap();
      this.model.themeInfo = t;
      this.model.theme.accent = [t.accent].concat(this.model.theme.accent.slice(1));
      this.model.slides.forEach((s) => {
        s.bg = { color: t.bg };
        s.els.forEach((el) => {
          if (!el.paras || el.locked) return;
          const col = el.ph === 'title' ? t.title : el.ph ? t.text : null;
          if (col) el.paras.forEach((p) => p.runs.forEach((r) => (r.color = col)));
        });
        s.els = s.els.filter((el) => !el.locked);
      });
      this.changed(true);
    }
    async slideSize(kind) {
      const sizes = { wide: [1280, 720], std: [960, 720], a4: [1123, 794] };
      const [nw, nh] = sizes[kind];
      if (nw === this.model.w && nh === this.model.h) return;
      this.snap();
      const k = Math.min(nw / this.model.w, nh / this.model.h);
      const ox = (nw - this.model.w * k) / 2, oy = (nh - this.model.h * k) / 2;
      this.model.slides.forEach((s) => s.els.forEach((el) => {
        el.x = el.x * k + ox; el.y = el.y * k + oy; el.w *= k; el.h *= k;
        const scaleParas = (ps) => (ps || []).forEach((p) => { p.runs.forEach((r) => { if (r.size) r.size = Math.round(r.size * k * 10) / 10; }); if (p.endSize) p.endSize = Math.round(p.endSize * k * 10) / 10; });
        scaleParas(el.paras);
        if (el.table) { el.table.colW = el.table.colW.map((w) => w * k); el.table.rowH = el.table.rowH.map((x) => x * k); el.table.rows.forEach((r) => r.forEach((c) => scaleParas(c.paras))); }
      }));
      this.model.w = nw; this.model.h = nh;
      this.changed(true);
    }

    /* ----- slideshow ----- */
    startShow(from) {
      if (this.editing) this.endEdit();
      const slides = this.model.slides.map((s, i) => ({ s, i })).filter((x) => !x.s.hidden || x.i === from);
      if (!slides.length) return;
      let pos = Math.max(0, slides.findIndex((x) => x.i >= from));
      const ov = h('div', { class: 'pv-show', tabindex: '0' });
      const holder = h('div', { class: 'pv-show-slide' });
      const notes = h('div', { class: 'pv-show-notes', hidden: true });
      const bar = h('div', { class: 'pv-show-bar' });
      const cnt = h('span');
      bar.append(h('button', { html: OL.icon('chevleft'), title: '이전 (←)', onclick: (e) => { e.stopPropagation(); step(-1); } }), cnt, h('button', { html: OL.icon('chevright'), title: '다음 (→)', onclick: (e) => { e.stopPropagation(); step(1); } }), h('button', { html: OL.icon('notes'), title: '노트 보기 (S)', onclick: (e) => { e.stopPropagation(); notes.hidden = !notes.hidden; } }), h('button', { html: OL.icon('close'), title: '끝내기 (Esc)', onclick: (e) => { e.stopPropagation(); end(); } }));
      ov.append(holder, notes, bar);
      document.body.appendChild(ov);
      let blank = null, typed = '';
      const show = () => {
        if (pos >= slides.length) { holder.innerHTML = '<div class="pv-show-end">슬라이드 쇼를 마치려면 클릭하거나 Esc를 누르세요.</div>'; cnt.textContent = '끝'; notes.hidden = true; return; }
        const { s } = slides[pos];
        const W = window.innerWidth, H = window.innerHeight;
        const k = Math.min(W / this.model.w, H / this.model.h);
        holder.innerHTML = slideHTML(s, this.model, (im) => this.urlOf(im));
        const ps = holder.firstChild;
        ps.style.transform = `scale(${k})`; ps.style.transformOrigin = '0 0';
        holder.style.width = this.model.w * k + 'px'; holder.style.height = this.model.h * k + 'px';
        holder.classList.remove('fade'); void holder.offsetWidth; holder.classList.add('fade');
        cnt.textContent = `${pos + 1} / ${slides.length}`;
        notes.textContent = s.notes || '(노트 없음)';
        holder.querySelectorAll('a[href]').forEach((a) => a.addEventListener('click', (ev) => { ev.preventDefault(); ev.stopPropagation(); OL.openExternal(a.href); }));
      };
      const step = (d) => { if (blank) { blank.remove(); blank = null; return; } pos = OL.clamp(pos + d, 0, slides.length); if (pos === slides.length && d > 0 && holder.querySelector('.pv-show-end')) { end(); return; } show(); };
      const key = (e) => {
        e.preventDefault(); e.stopPropagation();
        const k = e.key;
        if (/^\d$/.test(k)) { typed += k; return; }
        if (k === 'Enter' && typed) { pos = OL.clamp(+typed - 1, 0, slides.length - 1); typed = ''; show(); return; }
        typed = '';
        if (['ArrowRight', 'ArrowDown', ' ', 'Enter', 'PageDown', 'n', 'N'].includes(k)) step(1);
        else if (['ArrowLeft', 'ArrowUp', 'Backspace', 'PageUp', 'p', 'P'].includes(k)) step(-1);
        else if (k === 'Home') { pos = 0; show(); } else if (k === 'End') { pos = slides.length - 1; show(); }
        else if (k === 'Escape') end();
        else if (k === 'b' || k === 'B' || k === '.' || k === 'w' || k === 'W' || k === ',') { if (blank) { blank.remove(); blank = null; } else { blank = h('div', { class: 'pv-blank', style: { background: k === 'w' || k === 'W' || k === ',' ? '#fff' : '#000' } }); ov.appendChild(blank); } }
        else if (k === 's' || k === 'S') notes.hidden = !notes.hidden;
      };
      const onResize = () => show();
      let hideT;
      const onMove = () => { bar.classList.add('show'); ov.style.cursor = ''; clearTimeout(hideT); hideT = setTimeout(() => { bar.classList.remove('show'); ov.style.cursor = 'none'; }, 2000); };
      const end = () => {
        document.removeEventListener('keydown', key, true); window.removeEventListener('resize', onResize); ov.removeEventListener('mousemove', onMove);
        if (document.fullscreenElement) document.exitFullscreen().catch(() => {});
        ov.remove();
        this.go(slides[Math.min(pos, slides.length - 1)].i);
        this.render();
        this.stage.focus();
      };
      ov.addEventListener('click', (e) => { if (e.target.closest('.pv-show-bar,.pv-show-notes')) return; step(1); });
      ov.addEventListener('contextmenu', (e) => { e.preventDefault(); step(-1); });
      ov.addEventListener('wheel', (e) => { step(e.deltaY > 0 ? 1 : -1); }, { passive: true });
      ov.addEventListener('mousemove', onMove);
      document.addEventListener('keydown', key, true);
      window.addEventListener('resize', onResize);
      if (ov.requestFullscreen) ov.requestFullscreen().catch(() => {});
      ov.focus();
      show();
      onMove();
    }

    /* ----- io ----- */
    async load(data, name) {
      if (!data) { this.model = PP.newPres(1280, 720); this.model.slides.push({ id: OL.uid('s'), els: this.makeLayout('title'), notes: '', bg: { color: '#ffffff' } }); }
      else {
        const m = await PP.importPptx(data);
        this.model = m;
        if (m.warnings && m.warnings.length) this.importWarn = `이 파일의 ${m.warnings.join('·')}은(는) 이 앱에서 그대로 표시·편집되지 않아 저장 시 바뀌거나 빠질 수 있습니다. 원본을 지키려면 '다른 이름으로 저장'을 쓰세요.`;
        delete m.warnings;
      }
      this.cur = 0; this.sel = []; this.undoStack = []; this.redoStack = [];
      this._thumbsBuilt = false;
      this.renderSoon();
    }
    async toBlob(fmt) {
      if (this.editing) this.endEdit();
      return PP.exportPptx(this.model);
    }
    serialize() { return { v: 1, model: PP.clone(this.model), cur: this.cur }; }
    async deserialize(s) { this.model = s.model; this.cur = Math.min(s.cur || 0, this.model.slides.length - 1); this._thumbsBuilt = false; this.renderSoon(); }
    slideHTMLFor(i, useData) { return slideHTML(this.model.slides[i], this.model, (im) => (useData ? this.dataURLOf(im) : this.urlOf(im))); }
    printJob() { return { kind: 'slides', editor: this, title: this.tab.title }; }
    onActivate() { this._thumbsBuilt = false; this.renderSoon(); setTimeout(() => this.focus(), 0); }
    destroy() { this.urls.forEach((u) => URL.revokeObjectURL(u)); }
    getOutline() {
      return this.model.slides.map((s) => {
        const title = s.els.find((e) => e.ph === 'title' && e.paras) || s.els.filter((e) => e.paras && !e.locked).sort((a, b) => a.y - b.y)[0];
        const body = s.els.filter((e) => e !== title && e.paras && !e.locked).sort((a, b) => a.y - b.y || a.x - b.x);
        return { title: title ? PP.elText(title).replace(/\n/g, ' ') : '', items: body.flatMap((e) => e.paras.map((p) => ({ text: PP.paraText(p), lvl: p.lvl || 0, bullet: !!p.bullet })).filter((x) => x.text.trim())), tables: s.els.filter((e) => e.type === 'table').map((e) => e.table.rows.map((r) => r.filter((c) => !c.merged).map((c) => PP.elText(c)))), images: s.els.filter((e) => e.type === 'image' && !e.locked).map((e) => e.img), notes: s.notes || '' };
      });
    }
    /** build slides from outline [{title, items:[{text,lvl}], table, image}] */
    loadOutline(title, sections) {
      const th = THEMES[0];
      this.model = PP.newPres(1280, 720);
      this.model.themeInfo = th;
      const W = 1280, H = 720;
      const mk = (kind) => { const s = { id: OL.uid('s'), els: this.makeLayout(kind), notes: '', bg: { color: th.bg } }; return s; };
      const cover = mk('title');
      cover.els[0].paras = [PP.para(title || '제목', { align: 'center' }, { size: 40, b: 1, color: th.title })];
      cover.els[1].paras = [PP.para(OL.today('long'), { align: 'center' }, { size: 20, color: th.text })];
      this.model.slides.push(cover);
      sections.forEach((sec) => {
        if (sec.section) { const s = mk('section'); s.els[0].paras = [PP.para(sec.title, { align: 'left' }, { size: 36, b: 1, color: th.title })]; s.els[1].paras = [PP.para('', {}, { size: 18, color: th.text })]; this.model.slides.push(s); return; }
        const chunks = [];
        const items = sec.items || [];
        for (let i = 0; i < Math.max(1, items.length); i += 7) chunks.push(items.slice(i, i + 7));
        chunks.forEach((chunk, ci) => {
          const s = mk(sec.image ? 'two' : 'content');
          s.els[0].paras = [PP.para(sec.title + (ci ? ' (계속)' : ''), { align: 'left' }, { size: 32, b: 1, color: th.title })];
          const body = s.els[1];
          body.paras = chunk.length ? chunk.map((it) => Object.assign(PP.para(it.text, { align: 'left', lvl: it.lvl || 0 }, { size: it.lvl ? 18 : 20, color: th.text }), { bullet: { char: it.lvl ? '–' : '•' }, indent: -24, sa: 6 })) : [PP.para('', {}, { size: 20, color: th.text })];
          if (sec.image && ci === 0) {
            const box = s.els[2];
            const k = Math.min(box.w / sec.image.w, box.h / sec.image.h, 1);
            s.els.splice(2, 1, { id: OL.uid('e'), type: 'image', x: box.x + (box.w - sec.image.w * k) / 2, y: box.y + (box.h - sec.image.h * k) / 2, w: sec.image.w * k, h: sec.image.h * k, img: { bytes: sec.image.bytes, mime: sec.image.mime } });
          } else if (sec.image) s.els.splice(2, 1);
          if (!chunk.length && !sec.table) s.els.splice(1, 1);
          if (sec.notes) s.notes = sec.notes;
          this.model.slides.push(s);
        });
        if (sec.table && sec.table.length) {
          const s = mk('titleOnly');
          s.els[0].paras = [PP.para(sec.title + ' — 표', { align: 'left' }, { size: 28, b: 1, color: th.title })];
          this.model.slides.push(s);
          const keep = this.cur; this.cur = this.model.slides.length - 1;
          const save = this.undoStack.length;
          this.insertTable(Math.min(sec.table.length, 12), Math.max(...sec.table.map((r) => r.length)), sec.table.slice(0, 12).map((r) => r.map((t) => ({ text: t }))));
          this.undoStack.length = save; this.cur = keep;
        }
      });
      this.cur = 0; this.sel = []; this._thumbsBuilt = false;
      this.renderSoon();
    }

    /* ----- status / zoom ----- */
    status() { return [`슬라이드 ${this.cur + 1} / ${this.model.slides.length}`, this.model.w === 960 ? '4:3' : this.model.w === 1280 ? '16:9' : '사용자 지정']; }
    fitWidth() { this.setZoom(null); }
    get zoomValue() { return this.scale(); }

    /* ----- find ----- */
    get finder() {
      const self = this;
      return {
        selectedText: () => (self.editing ? getSelection().toString() : ''),
        focus: () => self.focus(),
        search(q, o) {
          const re = OL.ui.findRegex(q, o);
          const hits = [];
          self.model.slides.forEach((s, si) => s.els.forEach((el) => { self.textTargets(el).forEach((t) => { (t.paras || []).forEach((p, pi) => { p.runs.forEach((r, ri) => { re.lastIndex = 0; let m; while ((m = re.exec(r.t))) { hits.push({ si, id: el.id, t, pi, ri, idx: m.index, len: m[0].length }); if (!m[0].length) re.lastIndex++; } }); }); }); }));
          self._hits = hits;
          return hits.length;
        },
        go(i) { const x = self._hits && self._hits[i]; if (!x) return; if (self.cur !== x.si) self.go(x.si); self.sel = [x.id]; self.render(); },
        replace(i, t) { const x = self._hits && self._hits[i]; if (!x) return 0; self.snap(); const r = x.t.paras[x.pi].runs[x.ri]; r.t = r.t.slice(0, x.idx) + t + r.t.slice(x.idx + x.len); self.changed(true); return 1; },
        replaceAll(q, t, o) { const n = this.search(q, o); if (!n) return 0; self.snap(); const re = OL.ui.findRegex(q, o); const done = new Set(); self._hits.forEach((x) => { const r = x.t.paras[x.pi].runs[x.ri]; if (done.has(r)) return; done.add(r); r.t = r.t.replace(re, () => t); }); self.changed(true); return n; },
        clear() {},
      };
    }

    /* ----- ribbon ----- */
    state() {
      const st = {};
      if (this.editing) {
        const s = getSelection();
        const n = s.rangeCount ? s.getRangeAt(0).startContainer : null;
        const e = n ? (n.nodeType === 3 ? n.parentElement : n) : null;
        if (e) {
          const cs = getComputedStyle(e);
          st.font = cs.fontFamily.split(',')[0].replace(/['"]/g, '').trim();
          st.size = String(Math.round((parseFloat(cs.fontSize) / PTPX) * 10) / 10);
          st.bold = (parseInt(cs.fontWeight, 10) || 400) >= 600; st.italic = cs.fontStyle === 'italic';
          let u = false, sk = false; for (let a = e; a && !a.classList.contains('pe-tx'); a = a.parentElement) { const l = getComputedStyle(a).textDecorationLine; if (l.includes('underline')) u = true; if (l.includes('line-through')) sk = true; }
          st.underline = u; st.strike = sk;
          const p = e.closest('p');
          const ta = p ? getComputedStyle(p).textAlign : 'left';
          st.alignleft = ta === 'left' || ta === 'start'; st.aligncenter = ta === 'center'; st.alignright = ta === 'right'; st.alignjustify = ta === 'justify';
        }
      } else {
        const r = this.firstRun();
        const el = this.selEls()[0];
        if (r) { st.font = r.fontEA || r.font || this.model.theme.font; st.size = String(r.size || 18); st.bold = !!r.b; st.italic = !!r.i; st.underline = !!r.u; st.strike = !!r.s; }
        else { st.font = ''; st.size = ''; }
        const p = el && this.textTargets(el)[0] && this.textTargets(el)[0].paras && this.textTargets(el)[0].paras[0];
        const a = p ? p.align : '';
        st.alignleft = a === 'left'; st.aligncenter = a === 'center'; st.alignright = a === 'right'; st.alignjustify = a === 'justify';
      }
      st.hasSel = { disabled: !this.sel.length };
      st.undo = { disabled: !this.undoStack.length && !this.editing };
      st.redo = { disabled: !this.redoStack.length && !this.editing };
      return st;
    }
    ribbon() {
      const E = this;
      const shapeMenu = () => [{ label: '선', value: 'line', icon: 'line' }, { label: '화살표', value: 'arrow', icon: 'arrow' }, { sep: true }].concat(PP.SHAPE_MENU.map((k) => ({ label: PP.SHAPES[k].label, value: k, icon: { rect: 'rect', roundRect: 'roundrect', ellipse: 'ellipse', triangle: 'triangle', diamond: 'diamond', rightArrow: 'rightarrow', star5: 'star', wedgeRectCallout: 'callout' }[k] || 'shape' })));
      const layoutMenu = () => LAYOUTS.map((l) => ({ label: l.label, value: l.id }));
      return {
        tabs: [
          {
            id: 'home', label: '홈', groups: [
              { label: '클립보드', items: [
                { t: 'big', icon: 'paste', label: '붙여넣기', cmd: () => OL.app.pasteHint() },
                { t: 'col', items: [{ t: 'btn', icon: 'cut', title: '잘라내기 (Ctrl+X)', cmd: () => { E.stage.focus(); document.execCommand('cut'); } }, { t: 'btn', icon: 'copy', title: '복사 (Ctrl+C)', cmd: () => { if (!E.editing) E.stage.focus(); document.execCommand('copy'); } }, { t: 'btn', icon: 'duplicate', title: '복제 (Ctrl+D)', cmd: () => E.duplicateSel() }] },
              ] },
              { label: '슬라이드', items: [
                { t: 'big', icon: 'newslide', label: '새 슬라이드', menu: layoutMenu, onMenu: (v) => E.addSlide(v) },
                { t: 'col', items: [{ t: 'btn', icon: 'layout', label: '레이아웃', menu: layoutMenu, onMenu: (v) => E.applyLayout(v) }, { t: 'btn', icon: 'duplicate', label: '복제', cmd: () => E.dupSlide() }, { t: 'btn', icon: 'trash', label: '삭제', cmd: () => E.delSlide() }] },
              ] },
              { label: '글꼴', items: [{ t: 'col', items: [
                { t: 'row', items: [
                  { t: 'select', id: 'font', title: '글꼴', width: 120, options: OL.FONTS, onChange: (v) => E.fmt('fontName', v) },
                  { t: 'select', id: 'size', title: '글꼴 크기', width: 50, options: OL.SIZES.map(String), onChange: (v) => E.setSize(v) },
                  { t: 'btn', icon: 'textsize', title: '글꼴 크게 (Ctrl+])', cmd: () => E.growFont(1) },
                ] },
                { t: 'row', items: [
                  { t: 'btn', id: 'bold', icon: 'bold', title: '굵게 (Ctrl+B)', cmd: () => E.fmt('bold') },
                  { t: 'btn', id: 'italic', icon: 'italic', title: '기울임꼴 (Ctrl+I)', cmd: () => E.fmt('italic') },
                  { t: 'btn', id: 'underline', icon: 'underline', title: '밑줄 (Ctrl+U)', cmd: () => E.fmt('underline') },
                  { t: 'btn', id: 'strike', icon: 'strike', title: '취소선', cmd: () => E.fmt('strikeThrough') },
                  { t: 'btn', icon: 'clearformat', title: '서식 지우기', cmd: () => E.fmt('removeFormat') },
                  { t: 'color', icon: 'fontcolor', title: '글꼴 색', color: '#c00000', onPick: (c) => E.fmt('foreColor', c === 'auto' ? '#000000' : c), autoLabel: '자동(검정)' },
                ] },
              ] }] },
              { label: '단락', items: [{ t: 'col', items: [
                { t: 'row', items: [
                  { t: 'split', icon: 'bullets', title: '글머리 기호', cmd: () => E.toggleBullet('char'), menu: [{ label: '● 채운 원', value: '•' }, { label: '○ 빈 원', value: '○' }, { label: '■ 사각형', value: '■' }, { label: '◆ 마름모', value: '◆' }, { label: '✓ 체크', value: '✓' }, { label: '– 대시', value: '–' }, { label: '➢ 화살표', value: '➢' }, { sep: true }, { label: '없음', value: 'none' }], onMenu: (v) => (v === 'none' ? E.toggleBullet('none') : E.toggleBullet('char', v)) },
                  { t: 'split', icon: 'numbering', title: '번호 매기기', cmd: () => E.toggleBullet('num'), menu: [{ label: '1. 2. 3.', value: 'arabicPeriod' }, { label: '1) 2) 3)', value: 'arabicParenR' }, { label: '① ② ③', value: 'circleNumDbPlain' }, { label: 'a. b. c.', value: 'alphaLcPeriod' }, { label: 'A. B. C.', value: 'alphaUcPeriod' }, { label: 'i. ii. iii.', value: 'romanLcPeriod' }, { label: 'I. II. III.', value: 'romanUcPeriod' }], onMenu: (v) => E.toggleBullet('num', v) },
                  { t: 'btn', icon: 'outdent', title: '목록 수준 줄임 (Shift+Tab)', cmd: () => E.paraLevel(-1) },
                  { t: 'btn', icon: 'indent', title: '목록 수준 늘림 (Tab)', cmd: () => E.paraLevel(1) },
                  { t: 'btn', icon: 'linespacing', title: '줄 간격', menu: ['1.0', '1.15', '1.5', '2.0', '2.5', '3.0'].map((v) => ({ label: v, value: v })), onMenu: (v) => E.setLineSpacing(parseFloat(v)) },
                ] },
                { t: 'row', items: [
                  { t: 'btn', id: 'alignleft', icon: 'alignleft', title: '왼쪽 맞춤', cmd: () => E.alignText('left') },
                  { t: 'btn', id: 'aligncenter', icon: 'aligncenter', title: '가운데 맞춤', cmd: () => E.alignText('center') },
                  { t: 'btn', id: 'alignright', icon: 'alignright', title: '오른쪽 맞춤', cmd: () => E.alignText('right') },
                  { t: 'btn', id: 'alignjustify', icon: 'alignjustify', title: '양쪽 맞춤', cmd: () => E.alignText('justify') },
                  { t: 'btn', icon: 'valignmiddle', title: '텍스트 세로 맞춤', menu: [{ label: '위쪽', value: 'top', icon: 'valigntop' }, { label: '가운데', value: 'middle', icon: 'valignmiddle' }, { label: '아래쪽', value: 'bottom', icon: 'valignbottom' }], onMenu: (v) => E.setVAlign(v) },
                ] },
              ] }] },
              { label: '그리기', items: [
                { t: 'big', icon: 'shape', label: '도형', menu: shapeMenu, onMenu: (v) => E.insertShape(v) },
                { t: 'col', items: [
                  { t: 'color', icon: 'fill', title: '도형 채우기', color: '#4472c4', allowNone: true, noneLabel: '채우기 없음', onPick: (c) => E.setFill(c) },
                  { t: 'color', icon: 'borders', title: '도형 윤곽선', color: '#000000', allowNone: true, noneLabel: '윤곽선 없음', onPick: (c) => E.setLine(c === 'none' ? null : { color: c }) },
                  { t: 'btn', icon: 'line', title: '윤곽선 두께·대시', menu: [{ header: '두께' }, ...[0.75, 1, 1.5, 2.25, 3, 4.5, 6].map((v) => ({ label: v + 'pt', value: 'w:' + v })), { sep: true }, { label: '실선', value: 'd:solid' }, { label: '파선', value: 'd:dash' }, { label: '점선', value: 'd:dot' }], onMenu: (v) => { const [k, x] = v.split(':'); E.setLine(k === 'w' ? { w: (parseFloat(x) * 96) / 72 } : { dash: x }); } },
                ] },
              ] },
              { label: '정렬', items: [{ t: 'col', items: [
                { t: 'btn', icon: 'tofront', label: '앞으로', menu: [{ label: '맨 앞으로 가져오기', value: 'front' }, { label: '앞으로 가져오기', value: 'forward' }], onMenu: (v) => E.zorder(v) },
                { t: 'btn', icon: 'toback', label: '뒤로', menu: [{ label: '맨 뒤로 보내기', value: 'back' }, { label: '뒤로 보내기', value: 'backward' }], onMenu: (v) => E.zorder(v) },
                { t: 'btn', icon: 'objcenter', label: '맞춤', menu: [{ label: '왼쪽 맞춤', value: 'left', icon: 'objleft' }, { label: '가운데 맞춤', value: 'center', icon: 'objcenter' }, { label: '오른쪽 맞춤', value: 'right', icon: 'objright' }, { sep: true }, { label: '위쪽 맞춤', value: 'top', icon: 'objtop' }, { label: '중간 맞춤', value: 'middle', icon: 'objmiddle' }, { label: '아래쪽 맞춤', value: 'bottom', icon: 'objbottom' }, { sep: true }, { label: '가로 간격 동일하게', value: 'disth', icon: 'disth' }, { label: '세로 간격 동일하게', value: 'distv', icon: 'distv' }], onMenu: (v) => E.alignObjs(v) },
              ] }, { t: 'col', items: [
                { t: 'btn', icon: 'recover', label: '회전', menu: [{ label: '오른쪽으로 90° 회전', value: 'r90' }, { label: '왼쪽으로 90° 회전', value: 'l90' }, { label: '좌우 대칭', value: 'fh' }, { label: '상하 대칭', value: 'fv' }], onMenu: (v) => ({ r90: () => E.rotateSel(90), l90: () => E.rotateSel(-90), fh: () => E.rotateSel(0, 'h'), fv: () => E.rotateSel(0, 'v') }[v]()) },
                { t: 'btn', icon: 'trash', label: '삭제', cmd: () => E.deleteSel() },
              ] }] },
              { label: '편집', items: [{ t: 'col', items: [{ t: 'btn', icon: 'find', label: '찾기', cmd: () => OL.app.openFind(false) }, { t: 'btn', icon: 'replace', label: '바꾸기', cmd: () => OL.app.openFind(true) }] }] },
            ],
          },
          {
            id: 'insert', label: '삽입', groups: [
              { label: '슬라이드', items: [{ t: 'big', icon: 'newslide', label: '새 슬라이드', menu: layoutMenu, onMenu: (v) => E.addSlide(v) }] },
              { label: '표', items: [{ t: 'big', icon: 'table', label: '표', menu: () => [{ node: E.tableGridMenu() }] }] },
              { label: '이미지', items: [{ t: 'big', icon: 'image', label: '그림', cmd: () => E.insertImage() }] },
              { label: '일러스트레이션', items: [{ t: 'big', icon: 'shape', label: '도형', menu: shapeMenu, onMenu: (v) => E.insertShape(v) }] },
              { label: '텍스트', items: [{ t: 'big', icon: 'textbox', label: '텍스트 상자', cmd: () => E.insertTextBox() }, { t: 'col', items: [{ t: 'btn', icon: 'date', label: '날짜', cmd: () => { E.insertTextBox(); setTimeout(() => document.execCommand('insertText', false, OL.today('long')), 30); } }, { t: 'btn', icon: 'symbol', label: '슬라이드 번호', cmd: () => E.addSlideNumbers() }] }] },
            ],
          },
          {
            id: 'design', label: '디자인', groups: [
              { label: '테마', items: THEMES.map((t) => ({ t: 'btn', label: t.name, icon: 'background', title: t.name + ' 테마 적용 (배경과 제목·본문 글자 색)', cmd: () => E.applyTheme(t) })).reduce((acc, it, i) => { if (i % 3 === 0) acc.push({ t: 'col', items: [] }); acc[acc.length - 1].items.push(it); return acc; }, []) },
              { label: '사용자 지정', items: [
                { t: 'big', icon: 'autofit', label: '슬라이드 크기', menu: [{ label: '와이드스크린 (16:9)', value: 'wide', checked: E.model.w === 1280 }, { label: '표준 (4:3)', value: 'std', checked: E.model.w === 960 }, { label: 'A4 용지', value: 'a4', checked: E.model.w === 1123 }], onMenu: (v) => E.slideSize(v) },
                { t: 'big', icon: 'background', label: '배경 서식', cmd: (e) => E.bgMenu(e.currentTarget) },
              ] },
            ],
          },
          {
            id: 'show', label: '슬라이드 쇼', groups: [
              { label: '슬라이드 쇼 시작', items: [
                { t: 'big', icon: 'play', label: '처음부터', title: 'F5', cmd: () => E.startShow(0) },
                { t: 'big', icon: 'playfrom', label: '현재 슬라이드부터', title: 'Shift+F5', cmd: () => E.startShow(E.cur) },
              ] },
              { label: '설정', items: [{ t: 'big', icon: 'lock', label: '슬라이드 숨기기', cmd: () => E.toggleHidden() }] },
              { label: '도움말', items: [{ t: 'big', icon: 'help', label: '쇼 단축키', cmd: () => OL.alert('→ / Space / 클릭: 다음\n← / Backspace: 이전\n숫자 + Enter: 해당 슬라이드로 이동\nB: 검은 화면, W: 흰 화면\nS: 발표자 노트 보기\nEsc: 끝내기', '슬라이드 쇼 단축키') }] },
            ],
          },
          {
            id: 'view', label: '보기', groups: [
              { label: '표시', items: [{ t: 'big', icon: 'notes', label: '노트', cmd: () => { E.notesBar.hidden = !E.notesBar.hidden; E.renderSoon(); } }] },
              { label: '확대/축소', items: [{ t: 'big', icon: 'autofit', label: '창에 맞춤', cmd: () => { E.setZoom(null); OL.emit('status'); } }, { t: 'big', icon: 'zoomin', label: '100%', cmd: () => { E.setZoom(1); OL.emit('status'); } }] },
            ],
          },
          {
            id: 'link', label: '연계', cls: 'accent', groups: [
              { label: '문서', items: [{ t: 'big', icon: 'sendword', label: '개요를 문서로', title: '슬라이드 제목·내용·노트로 문서(Word)를 만듭니다', cmd: () => OL.bridge.pptToWord(E) }] },
            ],
          },
        ],
      };
    }
    addSlideNumbers() {
      this.snap();
      const th = this.model.themeInfo || THEMES[0];
      this.model.slides.forEach((s, i) => {
        s.els = s.els.filter((e) => !e.slideNo);
        if (i === 0) return;
        s.els.push({ id: OL.uid('e'), type: 'text', slideNo: true, x: this.model.w - 130, y: this.model.h - 50, w: 110, h: 34, valign: 'middle', pad: [4, 2, 4, 2], paras: [PP.para(String(i + 1), { align: 'right' }, { size: 12, color: th.text })] });
      });
      this.changed(true);
      OL.toast('슬라이드 번호를 넣었습니다. (표지 제외, 슬라이드 순서를 바꾸면 다시 누르세요)', 'ok');
    }
  }

  OL.PptEditor = PptEditor;
  OL.ppRender = { slideHTML, elHTML, THEMES };
})();
