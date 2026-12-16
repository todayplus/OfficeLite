/* 오피스 라이트 — ribbon, find bar */
(function () {
  'use strict';
  const OL = window.OL;
  const h = OL.h;
  const UI = (OL.ui = {});

  /* ================= Ribbon ================= */
  UI.renderRibbon = function (host, def, ctx) {
    host.innerHTML = '';
    const tabsBar = h('div', { class: 'rb-tabs', role: 'tablist' });
    const qa = h('div', { class: 'rb-qa' });
    (def.quick || []).forEach((it) => qa.appendChild(makeItem(it, ctx, true)));
    tabsBar.appendChild(qa);
    const panels = h('div', { class: 'rb-panels' });
    let activeId = ctx.lastTab && def.tabs.some((t) => t.id === ctx.lastTab) ? ctx.lastTab : (def.tabs[1] || def.tabs[0]).id;
    const tabBtns = {};
    def.tabs.forEach((tab) => {
      const b = h('button', { class: 'rb-tab' + (tab.cls ? ' ' + tab.cls : ''), role: 'tab', text: tab.label, onclick: () => select(tab.id), ondblclick: () => host.classList.toggle('collapsed') });
      tabBtns[tab.id] = b;
      tabsBar.appendChild(b);
      const panel = h('div', { class: 'rb-panel', role: 'tabpanel', dataset: { tab: tab.id } });
      tab.groups.forEach((g, gi) => {
        if (g.hidden) return;
        const grp = h('div', { class: 'rb-group' + (g.cls ? ' ' + g.cls : '') });
        const body = h('div', { class: 'rb-gbody' });
        g.items.forEach((it) => body.appendChild(makeItem(it, ctx)));
        grp.appendChild(body);
        if (g.label) grp.appendChild(h('div', { class: 'rb-glabel', text: g.label }));
        panel.appendChild(grp);
        if (gi < tab.groups.length - 1) panel.appendChild(h('div', { class: 'rb-gsep' }));
      });
      panels.appendChild(panel);
    });
    tabsBar.appendChild(h('div', { class: 'spacer' }));
    const collapse = h('button', { class: 'icon-btn rb-collapse', title: '리본 접기/펴기', html: OL.icon('chevdown'), onclick: () => host.classList.toggle('collapsed') });
    tabsBar.appendChild(collapse);
    host.append(tabsBar, panels);
    function select(id) {
      activeId = id;
      ctx.lastTab = id;
      for (const k in tabBtns) tabBtns[k].classList.toggle('active', k === id);
      OL.$$('.rb-panel', panels).forEach((p) => p.classList.toggle('active', p.dataset.tab === id));
      host.classList.remove('collapsed-open');
      if (host.classList.contains('collapsed')) host.classList.add('collapsed-open');
    }
    select(activeId);
    host.__select = select;
  };

  function cmdWrap(it, ctx) {
    return (e) => {
      if (e) e.preventDefault();
      if (it.disabled) return;
      try {
        const r = it.cmd && it.cmd(e);
        if (r && r.catch) r.catch((err) => { console.error(err); OL.toast(err.message || String(err), 'error'); });
      } catch (err) { console.error(err); OL.toast(err.message || String(err), 'error'); }
      if (ctx && ctx.after) ctx.after();
    };
  }
  function keepFocus(el) {
    // keep editor selection while clicking ribbon buttons
    el.addEventListener('mousedown', (e) => { if (!(e.target.closest('input,select,textarea'))) e.preventDefault(); });
  }

  function makeItem(it, ctx, quick) {
    if (it.t === 'sep') return h('div', { class: 'rb-isep' });
    if (it.t === 'col' || it.t === 'row') {
      const box = h('div', { class: 'rb-' + it.t });
      it.items.forEach((x) => box.appendChild(makeItem(x, ctx)));
      return box;
    }
    if (it.t === 'select') {
      const listId = OL.uid('dl');
      const inp = h('input', { class: 'rb-select', title: it.title || '', style: { width: (it.width || 90) + 'px' }, dataset: { id: it.id }, list: listId, spellcheck: 'false', autocomplete: 'off' });
      const dl = h('datalist', { id: listId });
      const fill = () => { dl.innerHTML = ''; (typeof it.options === 'function' ? it.options() : it.options).forEach((o) => dl.appendChild(h('option', { value: typeof o === 'object' ? o.value : o, label: typeof o === 'object' ? o.label : null }))); };
      fill();
      let before = '';
      inp.addEventListener('focus', () => { before = inp.value; inp.select(); fill(); });
      const commit = () => { if (inp.value !== before) { before = inp.value; it.onChange && it.onChange(inp.value); } };
      inp.addEventListener('change', commit);
      inp.addEventListener('keydown', (e) => {
        if (e.key === 'Enter') { e.preventDefault(); commit(); ctx && ctx.focus && ctx.focus(); }
        if (e.key === 'Escape') { inp.value = before; ctx && ctx.focus && ctx.focus(); }
      });
      const wrap = h('div', { class: 'rb-selwrap' }, inp, dl);
      return wrap;
    }
    if (it.t === 'color') {
      const box = h('div', { class: 'rb-split rb-color', dataset: { id: it.id }, title: it.title || '' });
      let current = it.color || '#d93025';
      const main = h('button', { class: 'rb-btn', html: OL.icon(it.icon), 'aria-label': it.title });
      main.style.setProperty('--ic', current === 'none' ? 'transparent' : current);
      const arrow = h('button', { class: 'rb-arrow', html: OL.icon('chevdown'), 'aria-label': it.title + ' 색 선택' });
      keepFocus(main); keepFocus(arrow);
      main.addEventListener('click', (e) => { e.preventDefault(); it.onPick(current); ctx && ctx.after && ctx.after(); });
      arrow.addEventListener('click', async (e) => {
        e.preventDefault();
        const saved = ctx && ctx.saveSel ? ctx.saveSel() : null;
        const c = await OL.colorPicker(box, { allowNone: it.allowNone, noneLabel: it.noneLabel, autoLabel: it.autoLabel, current });
        if (saved && ctx.restoreSel) ctx.restoreSel(saved);
        if (!c) return;
        current = c;
        main.style.setProperty('--ic', c === 'none' || c === 'auto' ? (c === 'auto' ? '#000' : 'transparent') : c);
        it.onPick(c);
        ctx && ctx.after && ctx.after();
      });
      box.append(main, arrow);
      return box;
    }
    if (it.t === 'big') {
      const b = h('button', { class: 'rb-big' + (it.menu ? ' has-menu' : ''), title: it.title || it.label, dataset: { id: it.id || '' } });
      b.innerHTML = OL.icon(it.icon) + `<span>${OL.esc(it.label)}${it.menu ? ' ▾' : ''}</span>`;
      keepFocus(b);
      if (it.menu) b.addEventListener('click', async (e) => { e.preventDefault(); const saved = ctx && ctx.saveSel ? ctx.saveSel() : null; const items = typeof it.menu === 'function' ? await it.menu() : it.menu; const v = await OL.menu(items, b); if (saved && ctx.restoreSel) ctx.restoreSel(saved); if (v != null && it.onMenu) { it.onMenu(v); ctx && ctx.after && ctx.after(); } });
      else b.addEventListener('click', cmdWrap(it, ctx));
      return b;
    }
    if (it.t === 'split') {
      const box = h('div', { class: 'rb-split', dataset: { id: it.id || '' }, title: it.title || '' });
      const main = h('button', { class: 'rb-btn' + (it.label ? ' labeled' : ''), html: OL.icon(it.icon) + (it.label ? `<span>${OL.esc(it.label)}</span>` : '') });
      const arrow = h('button', { class: 'rb-arrow', html: OL.icon('chevdown') });
      keepFocus(main); keepFocus(arrow);
      main.addEventListener('click', cmdWrap(it, ctx));
      arrow.addEventListener('click', async (e) => { e.preventDefault(); const saved = ctx && ctx.saveSel ? ctx.saveSel() : null; const items = typeof it.menu === 'function' ? await it.menu() : it.menu; const v = await OL.menu(items, box); if (saved && ctx.restoreSel) ctx.restoreSel(saved); if (v != null && it.onMenu) { it.onMenu(v); ctx && ctx.after && ctx.after(); } });
      box.append(main, arrow);
      return box;
    }
    // small button
    const b = h('button', { class: 'rb-btn' + (it.label ? ' labeled' : '') + (quick ? ' quick' : '') + (it.menu ? ' has-menu' : ''), title: it.title || it.label || '', dataset: { id: it.id || '' }, 'aria-label': it.title || it.label || '' });
    b.innerHTML = (it.icon ? OL.icon(it.icon) : '') + (it.label ? `<span>${OL.esc(it.label)}</span>` : '') + (it.menu ? OL.icon('chevdown', 'tiny') : '');
    keepFocus(b);
    if (it.menu) b.addEventListener('click', async (e) => { e.preventDefault(); const saved = ctx && ctx.saveSel ? ctx.saveSel() : null; const items = typeof it.menu === 'function' ? await it.menu() : it.menu; const v = await OL.menu(items, b); if (saved && ctx.restoreSel) ctx.restoreSel(saved); if (v != null && it.onMenu) { it.onMenu(v); ctx && ctx.after && ctx.after(); } });
    else b.addEventListener('click', cmdWrap(it, ctx));
    return b;
  }
  UI.makeItem = makeItem;

  UI.updateRibbon = function (host, state) {
    if (!host || !state) return;
    for (const id in state) {
      const els = host.querySelectorAll(`[data-id="${CSS.escape(id)}"]`);
      const v = state[id];
      els.forEach((el) => {
        if (el.classList.contains('rb-select')) {
          if (document.activeElement !== el) el.value = v == null ? '' : v;
        } else if (v && typeof v === 'object') {
          if ('disabled' in v) { el.classList.toggle('disabled', !!v.disabled); el.querySelectorAll('button').forEach((b) => (b.disabled = !!v.disabled)); if (el.tagName === 'BUTTON') el.disabled = !!v.disabled; }
          if ('active' in v) el.classList.toggle('active', !!v.active);
        } else {
          el.classList.toggle('active', !!v);
        }
      });
    }
  };

  /* ================= Find bar ================= */
  UI.FindBar = class {
    constructor(host) {
      this.host = host;
      this.provider = null;
      this.count = 0; this.index = -1;
      const el = (this.el = h('div', { class: 'findbar', hidden: true }));
      this.q = h('input', { class: 'input', placeholder: '찾을 내용', spellcheck: 'false' });
      this.r = h('input', { class: 'input', placeholder: '바꿀 내용', spellcheck: 'false' });
      this.info = h('span', { class: 'fb-info', text: '' });
      this.caseBox = h('input', { type: 'checkbox' });
      this.wordBox = h('input', { type: 'checkbox' });
      const btn = (icon, title, fn) => h('button', { class: 'icon-btn', title, html: OL.icon(icon), onclick: fn });
      const row1 = h('div', { class: 'fb-row' },
        this.toggleBtn = h('button', { class: 'icon-btn fb-toggle', title: '바꾸기 표시', html: OL.icon('chevright'), onclick: () => this.setReplace(!this.replaceMode) }),
        this.q, this.info,
        h('button', { class: 'icon-btn flip', title: '이전 (Shift+Enter)', html: OL.icon('chevdown'), onclick: () => this.step(-1) }),
        btn('chevdown', '다음 (Enter)', () => this.step(1)),
        h('label', { class: 'fb-opt', title: '대/소문자 구분' }, this.caseBox, h('span', { text: 'Aa' })),
        h('label', { class: 'fb-opt', title: '단어 단위' }, this.wordBox, h('span', { text: '단어' })),
        btn('close', '닫기 (Esc)', () => this.close()));
      this.row2 = h('div', { class: 'fb-row fb-rep', hidden: true }, h('span', { class: 'fb-pad' }), this.r,
        h('button', { class: 'btn sm', text: '바꾸기', onclick: () => this.replaceOne() }),
        h('button', { class: 'btn sm', text: '모두 바꾸기', onclick: () => this.replaceAll() }));
      el.append(row1, this.row2);
      host.appendChild(el);
      const run = OL.debounce(() => this.search(), 180);
      this.q.addEventListener('input', run);
      this.caseBox.addEventListener('change', () => this.search());
      this.wordBox.addEventListener('change', () => this.search());
      this.q.addEventListener('keydown', (e) => {
        if (e.key === 'Enter') { e.preventDefault(); run.cancel(); if (this.dirty) this.search(true); else this.step(e.shiftKey ? -1 : 1); }
        if (e.key === 'Escape') { e.preventDefault(); this.close(); }
      });
      this.r.addEventListener('keydown', (e) => {
        if (e.key === 'Enter') { e.preventDefault(); this.replaceOne(); }
        if (e.key === 'Escape') { e.preventDefault(); this.close(); }
      });
      this.q.addEventListener('input', () => { this.dirty = true; });
    }
    opts() { return { matchCase: this.caseBox.checked, wholeWord: this.wordBox.checked }; }
    open(provider, replace) {
      if (this.provider && this.provider !== provider) this.provider.clear && this.provider.clear();
      this.provider = provider;
      this.el.hidden = false;
      this.setReplace(!!replace);
      const sel = provider.selectedText ? provider.selectedText() : '';
      if (sel && sel.length < 80 && !sel.includes('\n')) this.q.value = sel;
      this.q.focus(); this.q.select();
      if (this.q.value) this.search();
    }
    setReplace(on) { this.replaceMode = on; this.row2.hidden = !on; this.toggleBtn.classList.toggle('open', on); }
    close() {
      this.el.hidden = true;
      if (this.provider) { this.provider.clear && this.provider.clear(); this.provider.focus && this.provider.focus(); }
      this.provider = null;
    }
    search(andGo) {
      this.dirty = false;
      if (!this.provider) return;
      const q = this.q.value;
      if (!q) { this.provider.clear(); this.count = 0; this.index = -1; this.info.textContent = ''; return; }
      this.count = this.provider.search(q, this.opts());
      this.index = this.count ? 0 : -1;
      if (this.count) this.provider.go(0);
      this.show();
    }
    show() {
      this.info.textContent = this.q.value ? (this.count ? `${this.index + 1}/${this.count}` : '결과 없음') : '';
      this.info.classList.toggle('none', !!this.q.value && !this.count);
    }
    step(d) {
      if (!this.provider) return;
      if (this.dirty) { this.search(); return; }
      if (!this.count) return;
      this.index = (this.index + d + this.count) % this.count;
      this.provider.go(this.index);
      this.show();
    }
    replaceOne() {
      if (!this.provider || !this.count) { this.search(); return; }
      const c = this.provider.replace(this.index, this.r.value);
      this.count = this.provider.search(this.q.value, this.opts());
      if (this.count) { this.index = Math.min(this.index, this.count - 1); this.provider.go(this.index); } else this.index = -1;
      this.show();
      return c;
    }
    replaceAll() {
      if (!this.provider || !this.q.value) return;
      const n = this.provider.replaceAll(this.q.value, this.r.value, this.opts());
      OL.toast(n ? `${n}개 항목을 바꿨습니다.` : '바꿀 항목이 없습니다.', n ? 'ok' : 'info');
      this.count = this.provider.search(this.q.value, this.opts());
      this.index = this.count ? 0 : -1;
      this.show();
    }
    refreshIfOpen() { if (!this.el.hidden && this.provider && this.q.value) { const i = this.index; this.count = this.provider.search(this.q.value, this.opts()); this.index = Math.min(Math.max(i, 0), this.count - 1); this.show(); } }
  };

  /* build a regex for find */
  UI.findRegex = function (q, o) {
    const esc = q.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
    const src = o && o.wholeWord ? `(?<![\\p{L}\\p{N}_])${esc}(?![\\p{L}\\p{N}_])` : esc;
    return new RegExp(src, 'gu' + (o && o.matchCase ? '' : 'i'));
  };

  /* simple tabbed panel helper */
  UI.segmented = function (options, value, onChange) {
    const wrap = h('div', { class: 'seg' });
    options.forEach((o) => {
      const b = h('button', { class: 'seg-b' + (o.value === value ? ' active' : ''), text: o.label, onclick: () => { OL.$$('.seg-b', wrap).forEach((x) => x.classList.remove('active')); b.classList.add('active'); onChange(o.value); } });
      wrap.appendChild(b);
    });
    return wrap;
  };
})();
