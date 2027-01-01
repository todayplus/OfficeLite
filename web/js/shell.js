/* 오피스 라이트 — 앱 셸 (홈 · 탭 · 리본 · 상태 표시줄 · 파일 · 복구) */
(function () {
  'use strict';
  const OL = window.OL;
  const h = OL.h;
  const desk = window.olDesktop || null;
  const TYPE_INFO = {
    word: { label: '문서', newLabel: '새 문서', icon: 'word', cls: 't-word', Editor: () => OL.WordEditor, ext: 'docx' },
    excel: { label: '스프레드시트', newLabel: '새 스프레드시트', icon: 'excel', cls: 't-excel', Editor: () => OL.ExcelEditor, ext: 'xlsx' },
    ppt: { label: '프레젠테이션', newLabel: '새 프레젠테이션', icon: 'ppt', cls: 't-ppt', Editor: () => OL.PptEditor, ext: 'pptx' },
    compare: { label: '비교 결과', icon: 'compare', cls: 't-compare' },
  };
  OL.TYPE_INFO = TYPE_INFO;
  OL.openExternal = (url) => { if (desk && desk.openExternal) desk.openExternal(url); else window.open(url, '_blank', 'noopener'); };

  const App = {
    tabs: [],
    activeId: 'home',
    untitled: { word: 0, excel: 0, ppt: 0 },

    init() {
      this.applyTheme();
      this.applyUIScale();
      this.buildDOM();
      this.bindGlobal();
      this.renderTabs();
      this.showHome();
      this.findbar = new OL.ui.FindBar(OL.$('#workspace'));
      OL.on('status', OL.raf(() => this.updateStatus()));
      OL.on('ribbon-state', OL.raf(() => this.updateRibbonState()));
      this.sid = OL.uid('w'); // 창마다 다른 값: 복구 백업이 어느 창의 것인지 구분
      if (desk && desk.registerWindow) desk.registerWindow(this.sid);
      this.startHeartbeat();
      this.checkRecovery();
      this.renderRecent();
      this.startBackupTimer();
      this.setupLaunch();
      if ('serviceWorker' in navigator && location.protocol.startsWith('http') && !desk && !OL.inFrame && !OL.inArtifact) this.setupWebUpdates();
      this.setupDeskUpdates();
      document.title = OL.APP_NAME;
    },

    /* ---------- DOM ---------- */
    buildDOM() {
      const app = OL.$('#app');
      app.innerHTML = '';
      this.titlebar = h('header', { id: 'titlebar' });
      const brand = h('button', { class: 'brand', title: '홈', onclick: () => this.showHome() }, h('span', { class: 'logo', html: '<svg viewBox="0 0 32 32"><rect x="2" y="7" width="15" height="19" rx="3" fill="#2f5fb3"/><rect x="9" y="4" width="15" height="19" rx="3" fill="#1e7b4d" opacity=".92"/><rect x="16" y="9" width="14" height="19" rx="3" fill="#c4512e" opacity=".92"/><path d="M19.5 15h7M19.5 18.5h7M19.5 22h4.5" stroke="#fff" stroke-width="1.6" stroke-linecap="round"/></svg>' }), h('span', { class: 'brand-name', text: OL.APP_NAME }));
      this.tabstrip = h('nav', { id: 'tabstrip', role: 'tablist' });
      this.updBtn = h('button', { class: 'upd-pill', hidden: true, onclick: () => this.updateDialog() });
      const actions = h('div', { class: 'title-actions' },
        this.updBtn,
        h('button', { class: 'icon-btn', id: 'btn-theme', title: '밝게/어둡게', html: OL.icon('moon'), onclick: () => this.toggleTheme() }),
        h('button', { class: 'icon-btn', title: '화면 크기', html: OL.icon('textsize'), onclick: (e) => this.uiScaleMenu(e.currentTarget) }),
        h('button', { class: 'icon-btn', title: '설정', html: OL.icon('settings'), onclick: () => this.settingsDialog() }),
        h('button', { class: 'icon-btn', title: '도움말', html: OL.icon('help'), onclick: (e) => this.helpMenu(e.currentTarget) }));
      this.titlebar.append(brand, this.tabstrip, actions);
      this.ribbonEl = h('div', { id: 'ribbon', hidden: true });
      this.workspace = h('main', { id: 'workspace' });
      this.home = this.buildHome();
      this.workspace.appendChild(this.home);
      this.status = h('footer', { id: 'statusbar' });
      this.statusL = h('div', { class: 'st-left' });
      this.statusR = h('div', { class: 'st-right' });
      this.status.append(this.statusL, this.statusR);
      this.buildZoom();
      this.dropOverlay = h('div', { id: 'drop-overlay', hidden: true }, h('div', { class: 'drop-box' }, h('div', { html: OL.icon('open') }), h('b', { text: '여기에 놓으면 파일을 엽니다' }), h('span', { text: '.docx · .xlsx · .csv · .pptx · .txt' })));
      app.append(this.titlebar, this.ribbonEl, this.workspace, this.status, this.dropOverlay);
    },
    buildHome() {
      const home = h('section', { id: 'home-view', class: 'home' });
      const inner = h('div', { class: 'home-inner' });
      const card = (type, label, desc) => h('button', { class: 'new-card ' + TYPE_INFO[type].cls, onclick: () => this.newDoc(type) }, h('span', { class: 'nc-ic', html: OL.icon(TYPE_INFO[type].icon) }), h('b', { text: label }), h('span', { text: desc }));
      inner.append(
        h('div', { class: 'home-head' }, h('h1', { text: '무엇을 만들까요?' }), h('p', { text: '문서·스프레드시트·프레젠테이션을 열고, 작성하고, 저장하세요. 파일을 이 창으로 끌어다 놓아도 열립니다.' })),
        h('div', { class: 'new-cards' },
          card('word', '새 문서', '보고서·공문·회의록 (.docx·.hwpx·.HLT)'),
          card('excel', '새 스프레드시트', '표·계산·차트 (.xlsx)'),
          card('ppt', '새 프레젠테이션', '발표 슬라이드 (.pptx)'),
          h('button', { class: 'new-card t-open', onclick: () => this.openPicker() }, h('span', { class: 'nc-ic', html: OL.icon('open') }), h('b', { text: '파일 열기' }), h('span', { text: 'Ctrl+O · 끌어다 놓기' }))),
        this.recoverBox = h('div', { class: 'home-recover', hidden: true }),
        h('div', { class: 'home-grid' },
          h('section', { class: 'home-templates' }, h('div', { class: 'sec-head' }, h('h2', { text: '업무 서식' }), this.tplTabs = h('div', { class: 'seg' })), this.tplGrid = h('div', { class: 'tpl-grid' })),
          h('section', { class: 'home-recent' }, h('div', { class: 'sec-head' }, h('h2', { text: '최근 파일' }), h('button', { class: 'link-btn', text: '목록 지우기', onclick: async () => { if (await OL.confirm('최근 파일 목록을 모두 지울까요? (파일은 지워지지 않습니다)')) { await OL.db.clear('recent'); this.renderRecent(); } } })), this.recentList = h('div', { class: 'recent-list' }))),
        h('footer', { class: 'home-foot' }, h('span', { text: `${OL.APP_NAME} v${OL.VERSION}` }), h('span', { text: '© 2026 jkwoo. All rights reserved.' }), h('a', { href: 'manual.html', target: '_blank', text: '사용 설명서', onclick: (e) => { if (desk) { e.preventDefault(); desk.openManual && desk.openManual(); } } }), h('a', { href: '#', text: '오픈소스 라이선스', onclick: (e) => { e.preventDefault(); this.licenses(); } }), h('span', { class: 'mode', text: desk ? '데스크톱 앱' : OL.inArtifact ? 'Claude 미리보기 (저장하면 내 PC로 내려받기 · 인쇄는 인쇄용 파일로)' : OL.fileio.mode === 'fsa' ? '브라우저 (원본 파일에 바로 저장 가능)' : '브라우저 (저장 시 내려받기)' })));
      home.appendChild(inner);
      this.renderTemplates('all');
      return home;
    },
    renderTemplates(kind) {
      if (!this.tplTabs) return;
      this.tplTabs.innerHTML = '';
      [['all', '전체'], ['word', '문서'], ['excel', '스프레드시트'], ['ppt', '프레젠테이션']].forEach(([k, l]) => this.tplTabs.appendChild(h('button', { class: 'seg-b' + (k === kind ? ' active' : ''), text: l, onclick: () => this.renderTemplates(k) })));
      this.tplGrid.innerHTML = '';
      (OL.templates || []).filter((t) => kind === 'all' || t.type === kind).forEach((t) => {
        this.tplGrid.appendChild(h('button', { class: 'tpl-card ' + TYPE_INFO[t.type].cls, onclick: () => this.newDoc(t.type, t) }, h('div', { class: 'tpl-thumb', html: t.thumb || '' }), h('div', { class: 'tpl-meta' }, h('span', { class: 'tpl-ic', html: OL.icon(TYPE_INFO[t.type].icon) }), h('b', { text: t.name })), h('span', { class: 'tpl-desc', text: t.desc })));
      });
    },
    async renderRecent() {
      if (!this.recentList) return;
      const all = (await OL.db.all('recent')).map((x) => x.value).sort((a, b) => b.time - a.time).slice(0, 20);
      this.recentList.innerHTML = '';
      if (!all.length) { this.recentList.appendChild(h('div', { class: 'empty', text: '아직 연 파일이 없습니다.' })); return; }
      all.forEach((r) => {
        // the name above, the folder below (the name is already shown); a long folder keeps its start and its end
        const full = r.ref && r.ref.kind === 'path' ? r.ref.path : '';
        const folder = full ? full.replace(/[\\/][^\\/]*$/, '') || full : '';
        const where = folder || (r.ref ? '내 PC · 다시 열 때 권한 확인' : '내려받은 파일 · 다시 열려면 파일 열기를 사용');
        const row = h('div', { class: 'recent-row ' + (TYPE_INFO[r.type] ? TYPE_INFO[r.type].cls : ''), title: full || r.name },
          h('span', { class: 'rr-ic', html: OL.icon(TYPE_INFO[r.type] ? TYPE_INFO[r.type].icon : 'new') }),
          h('div', { class: 'rr-main' }, h('b', { text: r.name }), h('span', { class: 'rr-path' + (folder ? ' is-path' : ''), 'data-full': where, text: where })),
          h('span', { class: 'rr-time', text: OL.fmtTime(r.time) }),
          h('button', { class: 'icon-btn rr-x', title: '목록에서 제거', html: OL.icon('close'), onclick: async (e) => { e.stopPropagation(); await OL.db.del('recent', r.id); this.renderRecent(); } }));
        row.addEventListener('click', () => this.openRecent(r));
        this.recentList.appendChild(row);
      });
      this.fitRecentPaths();
      if (!this._recentRO && window.ResizeObserver) {
        let raf = 0;
        this._recentRO = new ResizeObserver(() => { cancelAnimationFrame(raf); raf = requestAnimationFrame(() => this.fitRecentPaths()); });
        this._recentRO.observe(this.recentList);
      }
    },
    // shorten a folder that does not fit from its middle: "F:\사무소\…\브라켓#1", the whole path stays in the tooltip
    fitRecentPaths() {
      if (!this.recentList) return;
      this.recentList.querySelectorAll('.rr-path.is-path').forEach((el) => {
        const full = el.getAttribute('data-full') || '';
        el.textContent = full;
        if (!el.clientWidth || el.scrollWidth <= el.clientWidth + 1) return;
        const cut = (n) => { const keep = full.length - n; const head = Math.max(3, Math.ceil(keep * 0.3)); return full.slice(0, head) + '…' + full.slice(full.length - Math.max(0, keep - head)); };
        let lo = 1, hi = full.length - 4;
        while (lo < hi) { const mid = (lo + hi) >> 1; el.textContent = cut(mid); if (el.scrollWidth <= el.clientWidth + 1) hi = mid; else lo = mid + 1; }
        el.textContent = cut(lo);
      });
    },
    async addRecent(tab) {
      if (!tab || tab.type === 'compare') return;
      const all = (await OL.db.all('recent')).map((x) => x.value);
      const same = all.find((r) => (tab.ref && r.ref && ((r.ref.kind === 'path' && tab.ref.kind === 'path' && r.ref.path === tab.ref.path))) || (!tab.ref && r.name === tab.fileName));
      let id = same ? same.id : OL.uid('r');
      if (!same && tab.ref && tab.ref.kind === 'handle') {
        for (const r of all) { try { if (r.ref && r.ref.kind === 'handle' && (await r.ref.handle.isSameEntry(tab.ref.handle))) { id = r.id; break; } } catch (e) {} }
      }
      await OL.db.set('recent', id, { id, name: tab.fileName || tab.title, type: tab.type, time: Date.now(), ref: tab.ref || null });
      const list = (await OL.db.all('recent')).map((x) => x.value).sort((a, b) => b.time - a.time);
      for (const r of list.slice(30)) await OL.db.del('recent', r.id);
      this.renderRecent();
    },
    async openRecent(r) {
      if (!r.ref) { OL.toast('이 항목은 파일 위치를 알 수 없습니다. [파일 열기]로 다시 선택하세요.', 'warn'); this.openPicker([r.type]); return; }
      const open = this.tabs.find((t) => t.ref && r.ref.kind === 'path' && t.ref.kind === 'path' && t.ref.path === r.ref.path);
      if (open) { this.activate(open.id); return; }
      try {
        const f = await OL.fileio.readRef(r.ref);
        await this.openFiles([{ name: f.name, data: f.data, ref: r.ref }]);
      } catch (e) { OL.toast('파일을 열 수 없습니다: ' + e.message, 'error'); }
    },

    /* ---------- zoom ---------- */
    buildZoom() {
      const minus = h('button', { class: 'icon-btn sm', title: '축소', html: OL.icon('minus'), onclick: () => this.zoomBy(1 / 1.1) });
      const plus = h('button', { class: 'icon-btn sm', title: '확대', html: OL.icon('plus'), onclick: () => this.zoomBy(1.1) });
      this.zoomRange = h('input', { type: 'range', min: '10', max: '400', value: '100', class: 'zoom-range', title: '확대/축소 (Ctrl+마우스 휠)' });
      this.zoomRange.addEventListener('input', () => { const t = this.activeTab(); if (t && t.editor) { t.editor.setZoom(+this.zoomRange.value / 100); this.zoomLabel.textContent = this.zoomRange.value + '%'; } });
      this.zoomLabel = h('button', { class: 'zoom-label', text: '100%', title: '확대/축소 비율', onclick: async (e) => { const v = await OL.menu([400, 200, 150, 125, 100, 75, 50, 25].map((x) => ({ label: x + '%', value: x })).concat([{ sep: true }, { label: '창/페이지 너비에 맞춤', value: 'fit' }]), e.currentTarget); const t = this.activeTab(); if (!t || v == null) return; if (v === 'fit') t.editor.fitWidth(); else t.editor.setZoom(v / 100); this.updateStatus(); } });
      this.zoomBox = h('div', { class: 'zoom-box' }, minus, this.zoomRange, plus, this.zoomLabel);
      this.saveState = h('span', { class: 'save-state' });
      this.statusR.append(this.saveState, this.zoomBox);
    },
    zoomBy(f) { const t = this.activeTab(); if (!t || !t.editor || !t.editor.setZoom) return; const z = (t.editor.zoomValue || t.editor.zoom || 1) * f; t.editor.setZoom(z); this.updateStatus(); },

    /* ---------- tabs ---------- */
    activeTab() { return this.tabs.find((t) => t.id === this.activeId) || null; },
    renderTabs() {
      const ts = this.tabstrip;
      ts.innerHTML = '';
      const homeBtn = h('button', { class: 'tab home-tab' + (this.activeId === 'home' ? ' active' : ''), title: '홈 (새로 만들기·최근 파일)', html: OL.icon('home') + '<span>홈</span>', onclick: () => this.showHome() });
      ts.appendChild(homeBtn);
      this.tabs.forEach((t) => {
        const b = h('div', { class: 'tab doc-tab ' + TYPE_INFO[t.type].cls + (t.id === this.activeId ? ' active' : '') + (t.dirty ? ' dirty' : ''), role: 'tab', title: (t.ref && t.ref.kind === 'path' ? t.ref.path : t.fileName || t.title) + (t.dirty ? ' (저장 안 됨)' : '') });
        b.innerHTML = `<span class="tab-ic">${OL.icon(TYPE_INFO[t.type].icon)}</span><span class="tab-t"></span><span class="tab-dot"></span>`;
        b.querySelector('.tab-t').textContent = t.title;
        // × 단추: 누르는 순간 탭 줄이 다시 그려지면 click이 사라지므로, 탭 활성화(mousedown)와 분리
        const x = h('button', { class: 'tab-x', title: '닫기 (Ctrl+W)', html: OL.icon('close'), onclick: (e) => { e.stopPropagation(); this.closeTab(t.id); } });
        x.addEventListener('mousedown', (e) => { e.stopPropagation(); if (e.button === 0) e.preventDefault(); });
        b.appendChild(x);
        b.dataset.tid = t.id;
        b.addEventListener('pointerdown', (e) => this.tabPointerDown(e, t));
        b.addEventListener('mousedown', (e) => { if (e.button === 1) { e.preventDefault(); this.closeTab(t.id); } else if (e.button === 0 && t.id !== this.activeId) this.activate(t.id); });
        b.addEventListener('contextmenu', async (e) => { e.preventDefault(); const v = await OL.menu([{ label: '저장', value: 'save', icon: 'save' }, { label: '다른 이름으로 저장', value: 'saveas', icon: 'saveas' }, { sep: true }, { label: '닫기', value: 'close', icon: 'close' }, { label: '다른 탭 모두 닫기', value: 'others' }], { x: e.clientX, y: e.clientY }); if (v === 'save') this.save(t); else if (v === 'saveas') this.save(t, true); else if (v === 'close') this.closeTab(t.id); else if (v === 'others') { for (const o of this.tabs.slice()) if (o !== t) { if (!(await this.closeTab(o.id))) break; } } });
        ts.appendChild(b);
      });
      const add = h('button', { class: 'icon-btn tab-add', title: '새로 만들기', html: OL.icon('plus'), onclick: async (e) => { const v = await OL.menu([{ label: '새 문서', value: 'word', icon: 'word' }, { label: '새 스프레드시트', value: 'excel', icon: 'excel' }, { label: '새 프레젠테이션', value: 'ppt', icon: 'ppt' }, { sep: true }, { label: '파일 열기…', value: 'open', icon: 'open', shortcut: 'Ctrl+O' }], e.currentTarget); if (v === 'open') this.openPicker(); else if (v) this.newDoc(v); } });
      ts.appendChild(add);
    },
    /* ---------- 탭 끌기: 탭 줄 안에서는 순서 바꾸기, 창 밖(또는 탭 줄 아래로 멀리)에 놓으면 새 창 ---------- */
    detachMode() {
      if (desk) return desk.detachTab ? 'desk' : null;
      return !OL.inArtifact && !OL.inFrame && typeof window.open === 'function' ? 'web' : null;
    },
    tabPointerDown(e, t) {
      if (e.button !== 0 || e.pointerType === 'touch' || e.target.closest('.tab-x')) return;
      const ts = this.tabstrip, sx = e.clientX, sy = e.clientY, pid = e.pointerId;
      // 탭이 둘 이상이면 새 창으로, 데스크톱 앱에서는 하나뿐인 탭도 다른 창 위에 놓아 옮길 수 있음
      const mode = this.detachMode();
      const canDetach = typeof t.editor.serialize === 'function' && !!mode && (this.tabs.length > 1 || mode === 'desk');
      let drag = null;
      try { ts.setPointerCapture(pid); } catch (err) { /* 무시 */ }
      const move = (ev) => {
        if (ev.pointerId !== pid) return;
        if (!drag) {
          if (Math.hypot(ev.clientX - sx, ev.clientY - sy) < 6) return;
          drag = this.startTabDrag(t);
        }
        this.moveTabDrag(drag, ev, canDetach);
      };
      const end = (ev) => {
        if (ev.pointerId !== pid) return;
        ts.removeEventListener('pointermove', move);
        ts.removeEventListener('pointerup', end);
        ts.removeEventListener('pointercancel', end);
        document.removeEventListener('keydown', esc, true);
        try { ts.releasePointerCapture(pid); } catch (err) { /* 무시 */ }
        if (drag) this.endTabDrag(drag, ev, canDetach && ev.type === 'pointerup' && !drag.cancelled);
      };
      const esc = (ev) => { if (ev.key === 'Escape' && drag) { ev.preventDefault(); drag.cancelled = true; drag.ghost.classList.remove('out'); this.renderTabs(); } };
      ts.addEventListener('pointermove', move);
      ts.addEventListener('pointerup', end);
      ts.addEventListener('pointercancel', end);
      document.addEventListener('keydown', esc, true);
    },
    startTabDrag(t) {
      const ghost = h('div', { class: 'tab-ghost ' + TYPE_INFO[t.type].cls });
      const hint = this.tabs.length < 2 ? '다른 창 위에 놓으면 그 창으로' : desk ? '놓으면 새 창 · 다른 창 위면 그 창으로' : '놓으면 새 창으로 열림';
      ghost.innerHTML = `<span class="tab-ic">${OL.icon(TYPE_INFO[t.type].icon)}</span><span class="gh-t"></span><span class="gh-hint">${hint}</span>`;
      ghost.querySelector('.gh-t').textContent = t.title;
      document.body.appendChild(ghost);
      document.body.classList.add('tab-dragging');
      const el = this.tabstrip.querySelector(`[data-tid="${t.id}"]`);
      if (el) el.classList.add('dragging');
      return { t, ghost, out: false, cancelled: false };
    },
    /** 창 밖이거나 탭 줄에서 아래로 멀리 끌었는가 (최대화한 창은 '밖'이 없으므로 아래로 끌어 내는 것도 인정) */
    tabDragOut(ev) {
      const sx = ev.screenX, sy = ev.screenY;
      const outside = sx < window.screenX || sy < window.screenY || sx >= window.screenX + window.outerWidth || sy >= window.screenY + window.outerHeight;
      const r = this.tabstrip.getBoundingClientRect();
      return outside || ev.clientY > r.bottom + 70 || ev.clientY < r.top - 50;
    },
    moveTabDrag(d, ev, canDetach) {
      if (d.cancelled) return;
      d.ghost.style.left = ev.clientX + 12 + 'px';
      d.ghost.style.top = ev.clientY + 10 + 'px';
      d.out = canDetach && this.tabDragOut(ev);
      d.ghost.classList.toggle('out', d.out);
      if (d.out) return;
      // 탭 줄 안: 놓을 자리로 탭을 옮김
      const el = this.tabstrip.querySelector(`[data-tid="${d.t.id}"]`);
      if (!el) return;
      const others = Array.from(this.tabstrip.querySelectorAll('.doc-tab')).filter((x) => x !== el);
      const before = others.find((x) => { const r = x.getBoundingClientRect(); return ev.clientX < r.left + r.width / 2; });
      const add = this.tabstrip.querySelector('.tab-add');
      const ref = before || add;
      if (ref && el.nextSibling !== ref) this.tabstrip.insertBefore(el, ref);
    },
    endTabDrag(d, ev, allowDetach) {
      d.ghost.remove();
      document.body.classList.remove('tab-dragging');
      if (d.cancelled) return this.renderTabs();
      if (allowDetach && d.out) { this.renderTabs(); return this.detachTab(d.t, { x: Math.round(ev.screenX), y: Math.round(ev.screenY) }); }
      // 순서 바꾸기 반영
      const order = Array.from(this.tabstrip.querySelectorAll('.doc-tab')).map((x) => x.dataset.tid);
      this.tabs.sort((a, b) => order.indexOf(a.id) - order.indexOf(b.id));
      this.renderTabs();
    },
    tabPayload(t) {
      if (t.editor.endEdit) t.editor.endEdit();
      if (t.editor.editing && t.editor.commitEdit) t.editor.commitEdit();
      return { type: t.type, title: t.title, fileName: t.fileName || null, ref: t.ref || null, dirty: !!t.dirty, state: t.editor.serialize() };
    },
    async detachTab(t, pt) {
      let payload;
      try { payload = this.tabPayload(t); } catch (e) { console.error(e); OL.toast('이 탭은 새 창으로 옮길 수 없습니다: ' + e.message, 'error'); return; }
      const mode = this.detachMode();
      // 웹: 팝업 차단을 피하려면 창부터 바로 열어야 함(사용자 동작 직후)
      let popup = null, token = null;
      if (mode === 'web') {
        token = OL.uid('dt');
        const w = Math.min(window.outerWidth, screen.availWidth), hh = Math.min(window.outerHeight, screen.availHeight);
        const left = Math.max(0, pt.x - 160), top = Math.max(0, pt.y - 16);
        popup = window.open(location.pathname + '?detach=' + encodeURIComponent(token), '_blank', `popup=yes,width=${w},height=${hh},left=${left},top=${top}`);
        if (!popup) { OL.toast('브라우저가 새 창(팝업)을 막았습니다. 주소창 오른쪽의 팝업 차단 표시에서 이 사이트를 허용한 뒤 다시 해 보세요.', { type: 'warn', ms: 9000 }); return; }
      }
      const busy = this.busy('새 창으로 옮기는 중…');
      try {
        const single = this.tabs.length === 1;
        const r = mode === 'desk' ? await desk.detachTab(payload, pt, { single }) : await this.handoverWeb(token, payload, popup);
        if (r && r.ok) {
          this.removeTab(t);
          if (single && mode === 'desk' && !this.tabs.length) { desk.confirmClose(); return; } // 빈 창은 닫음
          if (r.merged) OL.toast(`'${t.title}'을(를) 다른 창으로 옮겼습니다.`, 'ok');
        } else if (!r || r.reason !== 'noop') OL.toast('새 창에서 열지 못해 탭을 그대로 두었습니다.', 'warn');
      } catch (e) { console.error(e); OL.toast('새 창으로 옮기지 못했습니다: ' + e.message, 'error'); }
      finally { busy(); }
    },
    /** 웹: 새 창이 탭을 다 열었다고 알려 오면 성공 (그 전에는 원래 탭을 닫지 않음) */
    async handoverWeb(token, payload, popup) {
      const key = 'detach:' + token;
      if (!(await OL.db.set('kv', key, payload))) { try { popup.close(); } catch (e) {} return { ok: false }; }
      return new Promise((resolve) => {
        let bc = null, timer = null, poll = null;
        const done = (ok) => { clearTimeout(timer); clearInterval(poll); try { bc && bc.close(); } catch (e) {} if (!ok) OL.db.del('kv', key); resolve({ ok }); };
        try { bc = new BroadcastChannel('officelite'); bc.onmessage = (m) => { const d = m.data || {}; if (d.type === 'detach-ack' && d.token === token) done(!!d.ok); }; } catch (e) { /* 지원 안 함 */ }
        poll = setInterval(() => { try { if (popup.closed) done(false); } catch (e) {} }, 500);
        timer = setTimeout(() => done(false), 20000);
      });
    },
    async receiveDetached(token) {
      try { history.replaceState(null, '', location.pathname); } catch (e) { /* 무시 */ }
      const key = 'detach:' + token;
      let payload = null;
      for (let i = 0; i < 80 && !payload; i++) { payload = await OL.db.get('kv', key); if (!payload) await new Promise((r) => setTimeout(r, 100)); }
      let ok = false;
      if (payload) { await OL.db.del('kv', key); ok = await this.restoreTab(payload); }
      try { const bc = new BroadcastChannel('officelite'); bc.postMessage({ type: 'detach-ack', token, ok }); bc.close(); } catch (e) { /* 무시 */ }
      if (!ok) OL.toast('옮겨 온 탭을 열지 못했습니다. 원래 창에 그대로 남아 있습니다.', 'warn');
    },
    async receiveTabs(list) {
      for (const it of list || []) {
        const ok = await this.restoreTab(it.tab);
        if (desk && desk.ackTabs) desk.ackTabs(it.token, ok);
        if (!ok) OL.toast(`'${(it.tab && it.tab.title) || '탭'}'을(를) 이 창에서 열지 못했습니다. 원래 창에 그대로 남아 있습니다.`, 'warn');
      }
    },
    /** 다른 창에서 옮겨 온 탭을 그대로 되살림 (저장 위치·저장 안 된 변경 포함) */
    async restoreTab(p) {
      if (!p || !TYPE_INFO[p.type] || !p.state) return false;
      let tab = null;
      try {
        tab = this.createTab(p.type, p.title, p.ref || null, p.fileName || null);
        this.activate(tab.id);
        await tab.editor.load(null, '');
        await tab.editor.deserialize(p.state);
        tab.dirty = !!p.dirty;
        this.renderTabs();
        this.activate(tab.id);
        if (tab.dirty) this.backupAll();
        return true;
      } catch (e) {
        console.error(e);
        if (tab) this.removeTab(tab);
        return false;
      }
    },
    showHome() {
      this.activeId = 'home';
      this.tabs.forEach((t) => (t.editor.el.hidden = true));
      this.home.hidden = false;
      this.ribbonEl.hidden = true;
      this.findbar && this.findbar.close();
      this.renderTabs();
      this.renderRecent();
      this.updateStatus();
      document.title = OL.APP_NAME;
      if (desk && desk.setTitle) desk.setTitle(OL.APP_NAME);
    },
    activate(id) {
      const t = this.tabs.find((x) => x.id === id);
      if (!t) return;
      const prev = this.activeTab();
      if (prev && prev !== t && prev.editor.endEdit) prev.editor.endEdit();
      if (prev && prev !== t && prev.editor.editing && prev.editor.commitEdit) prev.editor.commitEdit();
      if (this.findbar && this.findbar.provider) this.findbar.close();
      this.activeId = id;
      this.home.hidden = true;
      this.tabs.forEach((x) => (x.editor.el.hidden = x !== t));
      this.ribbonEl.hidden = false;
      this.ribbonEl.className = TYPE_INFO[t.type].cls;
      this.renderRibbon(t);
      this.renderTabs();
      if (t.editor.onActivate) t.editor.onActivate();
      else setTimeout(() => t.editor.focus && t.editor.focus(), 0);
      this.updateStatus();
      this.updateRibbonState();
      document.title = (t.dirty ? '● ' : '') + t.title + ' - ' + OL.APP_NAME;
      if (desk && desk.setTitle) desk.setTitle(t.title + ' - ' + OL.APP_NAME);
    },
    createTab(type, title, ref, fileName) {
      const Ed = TYPE_INFO[type].Editor();
      const tab = { id: OL.uid('t'), type, title, ref: ref || null, fileName: fileName || null, dirty: false };
      tab.editor = new Ed(tab);
      tab.editor.el.hidden = true;
      this.workspace.appendChild(tab.editor.el);
      this.tabs.push(tab);
      return tab;
    },
    addTab(tab) {
      if (!this.tabs.includes(tab)) this.tabs.push(tab);
      if (!tab.editor.el.isConnected) this.workspace.appendChild(tab.editor.el);
    },
    nextUntitled(type) { this.untitled[type]++; return { word: '문서', excel: '통합 문서', ppt: '프레젠테이션' }[type] + this.untitled[type]; },
    async newDoc(type, tpl) {
      const tab = this.createTab(type, tpl ? tpl.name : this.nextUntitled(type));
      this.activate(tab.id);
      const busy = this.busy(tpl ? '서식을 여는 중…' : '');
      try {
        await tab.editor.load(null, '');
        if (tpl) { await tpl.build(tab.editor); if (tab.editor.resetUndo) tab.editor.resetUndo(); else { tab.editor.undoStack = []; tab.editor.redoStack = []; } }
      } catch (e) { console.error(e); OL.toast('만들기에 실패했습니다: ' + e.message, 'error'); }
      finally { busy(); }
      tab.dirty = false;
      this.renderTabs();
      this.activate(tab.id);
      return tab;
    },
    busy(msg) {
      if (!msg) return () => {};
      const el = h('div', { class: 'busy' }, h('div', { class: 'spinner' }), h('span', { text: msg }));
      document.body.appendChild(el);
      return () => el.remove();
    },
    async openPicker(types) {
      try {
        const files = await OL.fileio.pickOpen({ types, multiple: true });
        await this.openFiles(files);
      } catch (e) { console.error(e); OL.toast('파일을 열지 못했습니다: ' + e.message, 'error'); }
    },
    async openFiles(files) {
      let last = null;
      for (const f of files) {
        const type = OL.typeFromName(f.name);
        if (!type) { OL.toast(OL.unsupportedReason(f.name), { type: 'warn', ms: 6000 }); continue; }
        const dup = this.tabs.find((t) => t.ref && f.ref && t.ref.kind === 'path' && f.ref.kind === 'path' && t.ref.path === f.ref.path);
        if (dup) { this.activate(dup.id); continue; }
        const ext = OL.extOf(f.name);
        const native = this.isNativeExt(type, ext);
        const tab = this.createTab(type, OL.baseName(f.name), native ? f.ref : null, native ? f.name : null);
        this.activate(tab.id);
        const done = this.busy(`'${f.name}' 여는 중…`);
        try {
          await tab.editor.load(f.data, f.name);
          tab.dirty = false;
          if (!native) { tab.dirty = false; OL.toast(ext === 'hlt' && tab.editor.hltSrc ? 'HLT 파일을 열었습니다. 저장하면 원본은 그대로 두고 새 .HLT 파일로 저장합니다. [다른 이름으로]에서 .docx·.hwpx·PDF로도 저장할 수 있습니다.' : `${ext.toUpperCase()} 파일을 열었습니다. 저장하면 .${TYPE_INFO[type].ext} 형식으로 저장됩니다.`, { ms: 5500 }); }
          if (tab.editor.importWarn) OL.toast(tab.editor.importWarn, { type: 'warn', ms: 9000 });
          if (native || f.ref) { tab.fileName = f.name; await this.addRecent(Object.assign({}, tab, { ref: f.ref })); }
          last = tab;
        } catch (e) {
          console.error(e);
          OL.toast(`'${f.name}'을(를) 열지 못했습니다: ${e.message || e}`, 'error');
          this.removeTab(tab);
        } finally { done(); }
        this.renderTabs();
      }
      if (last) this.activate(last.id);
    },
    removeTab(tab) {
      const i = this.tabs.indexOf(tab);
      if (i < 0) return;
      this.tabs.splice(i, 1);
      try { tab.editor.destroy && tab.editor.destroy(); } catch (e) {}
      tab.editor.el.remove();
      OL.db.del('recovery', tab.id);
      if (this.activeId === tab.id) { const n = this.tabs[Math.min(i, this.tabs.length - 1)]; if (n) this.activate(n.id); else this.showHome(); }
      else this.renderTabs();
    },
    async closeTab(id) {
      const tab = this.tabs.find((t) => t.id === id);
      if (!tab) return true;
      if (tab.editor.endEdit) tab.editor.endEdit();
      if (tab.editor.editing && tab.editor.commitEdit) tab.editor.commitEdit();
      if (tab.dirty) {
        this.activate(id);
        const v = await OL.modal({ title: '저장', body: h('div', { class: 'msg', text: `'${tab.title}'의 변경 내용을 저장할까요?` }), closeValue: 'cancel', buttons: [{ label: '취소', value: 'cancel' }, { label: '저장 안 함', value: 'discard', danger: true }, { label: '저장', value: 'save', primary: true }] });
        if (v === 'cancel' || v == null) return false;
        if (v === 'save') { const ok = await this.save(tab); if (!ok) return false; }
      }
      this.removeTab(tab);
      return true;
    },
    setDirty(tab, v) {
      if (!tab || tab.dirty === v) { if (v && tab) this.scheduleAutosave(tab); return; }
      tab.dirty = v;
      this.renderTabs();
      if (tab.id === this.activeId) { document.title = (v ? '● ' : '') + tab.title + ' - ' + OL.APP_NAME; }
      if (v) this.scheduleAutosave(tab);
    },

    /* ---------- ribbon ---------- */
    renderRibbon(tab) {
      const ed = tab.editor;
      const def = ed.ribbon();
      const fileTab = {
        id: 'file', label: '파일', cls: 'file', groups: [
          { label: '새로 만들기', items: [{ t: 'big', icon: 'new', label: '새로 만들기', menu: [{ label: '새 문서', value: 'word', icon: 'word' }, { label: '새 스프레드시트', value: 'excel', icon: 'excel' }, { label: '새 프레젠테이션', value: 'ppt', icon: 'ppt' }, { sep: true }, { label: '업무 서식…', value: 'tpl', icon: 'template' }], onMenu: (v) => (v === 'tpl' ? this.showHome() : this.newDoc(v)) }, { t: 'big', icon: 'open', label: '열기', title: 'Ctrl+O', cmd: () => this.openPicker() }] },
          { label: '저장', items: [
            { t: 'big', icon: 'save', label: '저장', title: 'Ctrl+S', cmd: () => this.save(tab) },
            { t: 'big', icon: 'saveas', label: '다른 이름으로', title: 'Ctrl+Shift+S', menu: this.saveAsMenu(tab), onMenu: (v) => (v === 'native' ? this.save(tab, true) : v === 'docx' || v === 'hwpx' ? this.save(tab, true, v) : this.exportAs(tab, v)) },
          ] },
          { label: '내보내기·인쇄', items: [
            { t: 'big', icon: 'pdf', label: 'PDF로 저장', cmd: () => OL.print.preview(tab, 'pdf') },
            { t: 'big', icon: 'preview', label: '인쇄 미리보기', title: 'Ctrl+P', cmd: () => OL.print.preview(tab) },
          ] },
          { label: '정보', items: [{ t: 'big', icon: 'info', label: '파일 정보', cmd: () => this.fileInfo(tab) }, { t: 'big', icon: 'close', label: '닫기', title: 'Ctrl+W', cmd: () => this.closeTab(tab.id) }] },
        ],
      };
      def.tabs.unshift(fileTab);
      def.quick = [
        { t: 'btn', id: 'save', icon: 'save', title: '저장 (Ctrl+S)', cmd: () => this.save(tab) },
        { t: 'btn', id: 'undo', icon: 'undo', title: '실행 취소 (Ctrl+Z)', cmd: () => ed.undo && ed.undo() },
        { t: 'btn', id: 'redo', icon: 'redo', title: '다시 실행 (Ctrl+Y)', cmd: () => ed.redo && ed.redo() },
        { t: 'btn', icon: 'print', title: '인쇄 미리보기 (Ctrl+P)', cmd: () => OL.print.preview(tab) },
      ];
      if (!tab.ribbonCtx) tab.ribbonCtx = { lastTab: 'home' };
      Object.assign(tab.ribbonCtx, {
        saveSel: () => (ed.saveSel ? ed.saveSel() : null),
        restoreSel: (r) => ed.restoreSel && ed.restoreSel(r),
        focus: () => ed.focus && ed.focus(),
        after: () => { OL.emit('ribbon-state'); OL.emit('status'); },
      });
      OL.ui.renderRibbon(this.ribbonEl, def, tab.ribbonCtx);
    },
    /** 저장 형식: 문서는 파일 이름이 .hwpx면 한글 문서, 아니면 .docx */
    nativeExt(tab) {
      if (tab.type === 'word' && tab.editor && tab.editor.hltSrc && (!tab.fileName || OL.extOf(tab.fileName) === 'hlt')) return 'hlt';
      return tab.type === 'word' && OL.extOf(tab.fileName || '') === 'hwpx' ? 'hwpx' : TYPE_INFO[tab.type].ext;
    },
    isNativeExt(type, ext) { return ext === TYPE_INFO[type].ext || (type === 'word' && ext === 'hwpx'); },
    saveAsMenu(tab) {
      if (tab.type === 'word') {
        const cur = this.nativeExt(tab);
        const m = [{ label: 'Word 문서 (.docx)', value: 'docx', icon: cur === 'docx' ? 'save' : undefined }, { label: '한글 문서 (.hwpx)', value: 'hwpx', icon: cur === 'hwpx' ? 'save' : undefined }, { label: '텍스트 (.txt)', value: 'txt' }, { label: '웹 페이지 (.html)', value: 'html' }, { label: 'PDF (.pdf)', value: 'pdf', icon: 'pdf' }];
        if (tab.editor && tab.editor.hltSrc) m.splice(2, 0, { label: '지식재산처 전자문서 (.HLT)', value: 'hlt', icon: cur === 'hlt' ? 'save' : undefined });
        return m;
      }
      const base = [{ label: `${TYPE_INFO[tab.type].label} (.${TYPE_INFO[tab.type].ext})`, value: 'native', icon: 'save' }];
      if (tab.type === 'excel') base.push({ label: 'CSV UTF-8 (.csv) — 현재 시트', value: 'csv' });
      base.push({ label: 'PDF (.pdf)', value: 'pdf', icon: 'pdf' });
      return base;
    },
    updateRibbonState() {
      const t = this.activeTab();
      if (!t || this.ribbonEl.hidden) return;
      try { OL.ui.updateRibbon(this.ribbonEl, Object.assign({ save: { active: false } }, t.editor.state ? t.editor.state() : {})); } catch (e) { console.warn(e); }
    },
    updateStatus() {
      const t = this.activeTab();
      this.statusL.innerHTML = '';
      if (!t) { this.statusL.appendChild(h('span', { text: '준비' })); this.zoomBox.hidden = true; this.saveState.textContent = ''; return; }
      this.zoomBox.hidden = !t.editor.setZoom;
      const parts = t.editor.status ? t.editor.status() : [];
      parts.forEach((p) => this.statusL.appendChild(h('span', { text: p })));
      const z = Math.round(((t.editor.zoomValue || t.editor.zoom || 1)) * 100);
      this.zoomRange.value = String(OL.clamp(z, 10, 400));
      this.zoomLabel.textContent = z + '%';
      const where = t.ref ? (t.ref.kind === 'path' ? '원본 파일에 저장' : '내 PC 파일에 저장') : '저장 시 위치 선택';
      this.saveState.textContent = t.autosaved ? `자동 저장됨 ${OL.fmtTime(t.autosaved).replace('오늘 ', '')}` : where;
    },

    /* ---------- save / export ---------- */
    async save(tab, saveAs, fmt) {
      tab = tab || this.activeTab();
      if (!tab) return false;
      if (tab.type === 'compare') return tab.editor.saveTracked();
      const ed = tab.editor;
      if (ed.endEdit) ed.endEdit();
      if (ed.editing && ed.commitEdit) ed.commitEdit();
      const ext = fmt || this.nativeExt(tab);
      if (ext !== this.nativeExt(tab)) saveAs = true;
      const desc = ext === 'hwpx' ? '한글 문서' : ext === 'hlt' ? '지식재산처 전자문서' : OL.FILE_TYPES[tab.type].desc;
      if (ext === 'hlt' && !tab._hltOK) {
        const ok = await OL.confirm('.HLT로 저장합니다. 원본 HLT 파일은 바꾸지 않고 새 파일로 저장합니다. HLT는 공개 사양이 없는 형식이라, 저장한 파일은 반드시 통합명세서작성기(NK-Editor)에서 열어 내용과 그림을 확인하고 [XML 변환]이 되는지 본 뒤 출원·보정에 쓰세요.', { ok: 'HLT로 저장' });
        if (!ok) return false;
        tab._hltOK = true;
      }
      const done = this.busy('저장하는 중…');
      try {
        const blob = await ed.toBlob(ext);
        if (!saveAs && tab.ref && OL.fileio.canWrite(tab.ref)) {
          await OL.fileio.writeRef(tab.ref, blob);
          OL.toast(`'${tab.fileName || tab.title}' 저장됨`, { type: 'ok', ms: 1600 });
        } else {
          const name = (ext === 'hlt' && !tab.ref ? tab.title + '_수정' : tab.fileName && OL.extOf(tab.fileName) === ext ? OL.baseName(tab.fileName) : tab.title) + '.' + (ext === 'hlt' ? 'HLT' : ext);
          const r = await OL.fileio.saveAs(blob, name, ext, desc);
          if (!r) return false;
          if (r.ref) { tab.ref = r.ref; tab.fileName = r.name; tab.title = OL.baseName(r.name); }
          else { tab.fileName = r.name; OL.toast(`'${r.name}' 파일을 내려받았습니다. (브라우저는 원본에 바로 저장할 수 없어 내려받기로 저장합니다)`, { type: 'ok', ms: 4000 }); }
          if (r.ref) OL.toast(`'${r.name}' 저장됨`, { type: 'ok', ms: 1600 });
        }
        tab.dirty = false;
        tab.autosaved = null;
        if (ext === 'hlt' && ed.lastSaveWarn && ed.lastSaveWarn.length) OL.toast('HLT 저장 참고: ' + ed.lastSaveWarn.join(' / '), { type: 'warn', ms: 10000 });
        ed.lastSaveWarn = null;
        OL.db.del('recovery', tab.id);
        await this.addRecent(tab);
        this.renderTabs();
        if (this.activeId === tab.id) this.activate(tab.id);
        return true;
      } catch (e) {
        console.error(e);
        OL.toast('저장하지 못했습니다: ' + (e.message || e), 'error');
        return false;
      } finally { done(); }
    },
    async exportAs(tab, fmt) {
      tab = tab || this.activeTab();
      if (fmt === 'pdf') return OL.print.preview(tab, 'pdf');
      const done = this.busy('내보내는 중…');
      try {
        const blob = await tab.editor.toBlob(fmt);
        const name = tab.title + (tab.type === 'excel' && fmt === 'csv' && tab.editor.sheets.length > 1 ? '_' + tab.editor.sh.name : '') + '.' + fmt;
        await OL.fileio.exportFile(blob, name, fmt, fmt.toUpperCase());
      } catch (e) { OL.toast('내보내지 못했습니다: ' + e.message, 'error'); }
      finally { done(); }
    },
    fileInfo(tab) {
      const rows = [['이름', tab.fileName || tab.title], ['종류', TYPE_INFO[tab.type].label], ['위치', tab.ref ? (tab.ref.kind === 'path' ? tab.ref.path : '내 PC (브라우저 파일 권한)') : '아직 저장하지 않음'], ['상태', tab.dirty ? '저장하지 않은 변경 있음' : '저장됨']];
      const st = tab.editor.stats ? tab.editor.stats() : null;
      if (st) rows.push(['쪽(예상)', st.pages], ['단어', st.words], ['글자(공백 제외)', st.noSpace]);
      if (tab.type === 'excel') rows.push(['시트', tab.editor.sheets.length + '개']);
      if (tab.type === 'ppt') rows.push(['슬라이드', tab.editor.model.slides.length + '장']);
      OL.modal({ title: '파일 정보', body: h('table', { class: 'kv' }, rows.map(([k, v]) => h('tr', null, h('th', { text: k }), h('td', { text: String(v) })))), buttons: [{ label: '닫기', value: true, primary: true }] });
    },

    /* ---------- autosave / recovery ---------- */
    startBackupTimer() {
      clearInterval(this._bk);
      const sec = +OL.settings.get('backupSec', 30);
      this._bk = setInterval(() => this.backupAll(), Math.max(10, sec) * 1000);
      document.addEventListener('visibilitychange', () => { if (document.visibilityState === 'hidden') this.backupAll(); });
    },
    async backupAll() {
      for (const t of this.tabs) {
        if (!t.dirty || !t.editor.serialize || t.type === 'compare') continue;
        if (t._lastBackup && Date.now() - t._lastBackup < 5000) continue;
        try {
          const state = t.editor.serialize();
          await OL.db.set('recovery', t.id, { id: t.id, sid: this.sid, type: t.type, title: t.title, fileName: t.fileName, ref: t.ref, time: Date.now(), state });
          t._lastBackup = Date.now();
        } catch (e) { console.warn('backup failed', e); }
      }
    },
    /** 이 창이 살아 있다는 표시: 다른 창이 이 창의 백업을 '복구할 문서'로 잘못 보이지 않게 */
    startHeartbeat() {
      // 웹 잠금: 창이 닫히거나 새로 고쳐지거나 비정상 종료되면 브라우저가 바로 풀어 줌
      if (navigator.locks && navigator.locks.request) {
        try { navigator.locks.request('ol-win:' + this.sid, () => new Promise(() => {})).catch(() => {}); this._useLocks = true; return; } catch (e) { /* 아래 방식으로 */ }
      }
      const key = 'alive:' + this.sid;
      const beat = () => OL.db.set('kv', key, Date.now());
      beat();
      setInterval(beat, 10000);
      window.addEventListener('pagehide', () => { OL.db.del('kv', key); });
    },
    async liveWindows() {
      if (desk && desk.liveWindows) { try { return new Set(await desk.liveWindows()); } catch (e) { /* 아래 방식으로 */ } }
      if (this._useLocks) {
        try { const q = await navigator.locks.query(); return new Set((q.held || []).map((l) => l.name).filter((n) => n && n.startsWith('ol-win:')).map((n) => n.slice(7))); } catch (e) { /* 아래 방식으로 */ }
      }
      const now = Date.now(), live = new Set();
      for (const r of await OL.db.all('kv')) {
        if (typeof r.key !== 'string' || !r.key.startsWith('alive:')) continue;
        if (now - r.value < 30000) live.add(r.key.slice(6));
        else if (now - r.value > 86400000) OL.db.del('kv', r.key);
      }
      return live;
    },
    async checkRecovery() {
      const live = await this.liveWindows();
      // 지금 열려 있는 다른 창의 문서는 복구 대상이 아님
      const all = (await OL.db.all('recovery')).map((x) => x.value).filter((x) => x && x.state && x.sid !== this.sid);
      const items = all.filter((x) => !x.sid || !live.has(x.sid));
      // 방금 비정상 종료된 창은 잠시 '살아 있음'으로 보일 수 있으므로 조금 뒤 다시 확인 (웹)
      if (!desk && !this._useLocks && all.length > items.length && !this._recheck) this._recheck = setTimeout(() => { this._recheck = null; this.checkRecovery(); }, 35000);
      const box = this.recoverBox;
      if (!items.length) { box.hidden = true; return; }
      box.hidden = false;
      box.innerHTML = '';
      box.append(h('span', { class: 'rc-ic', html: OL.icon('recover') }),
        h('div', { class: 'rc-main' }, h('b', { text: `저장하지 않은 문서 ${items.length}개를 복구할 수 있습니다.` }), h('span', { text: items.map((i) => `${i.title} (${OL.fmtTime(i.time)})`).join(', ') })),
        h('button', { class: 'btn primary', text: '모두 복구', onclick: () => this.recover(items) }),
        h('button', { class: 'btn', text: '삭제', onclick: async () => { if (await OL.confirm('복구용 백업을 삭제할까요? 삭제하면 되돌릴 수 없습니다.', { ok: '삭제', danger: true })) { for (const i of items) await OL.db.del('recovery', i.id); box.hidden = true; } } }));
    },
    async recover(items) {
      for (const it of items) {
        try {
          const tab = this.createTab(it.type, it.title, it.ref, it.fileName);
          this.activate(tab.id);
          await tab.editor.load(null, '');
          await tab.editor.deserialize(it.state);
          await OL.db.del('recovery', it.id);
          tab.dirty = true;
          this.renderTabs();
        } catch (e) { console.error(e); OL.toast(`'${it.title}' 복구 실패: ${e.message}`, 'error'); }
      }
      this.recoverBox.hidden = true;
      OL.toast('복구했습니다. 확인 후 저장하세요.', 'ok');
      const t = this.tabs[this.tabs.length - 1];
      if (t) this.activate(t.id);
      this.backupAll();
    },
    scheduleAutosave(tab) {
      if (!OL.settings.get('autosaveFile', false)) return;
      if (!tab.ref || !OL.fileio.canWrite(tab.ref) || tab.type === 'compare' || this.nativeExt(tab) === 'hlt') return;
      clearTimeout(tab._as);
      tab._as = setTimeout(async () => {
        if (!tab.dirty || !this.tabs.includes(tab)) return;
        if (tab.editor.editing || tab._saving) { this.scheduleAutosave(tab); return; }
        tab._saving = true;
        try {
          const blob = await tab.editor.toBlob(this.nativeExt(tab));
          await OL.fileio.writeRef(tab.ref, blob);
          tab.dirty = false; tab.autosaved = Date.now();
          OL.db.del('recovery', tab.id);
          this.renderTabs(); this.updateStatus();
        } catch (e) { console.warn('autosave failed', e); }
        finally { tab._saving = false; }
      }, 4000);
    },

    /* ---------- global input ---------- */
    bindGlobal() {
      document.addEventListener('keydown', (e) => {
        if (OL.modalOpen()) return;
        const k = OL.shortcut(e);
        const t = this.activeTab();
        switch (k) {
          case 'Ctrl+S': e.preventDefault(); if (t) this.save(t); return;
          case 'Ctrl+Shift+S': e.preventDefault(); if (t) this.save(t, true); return;
          case 'Ctrl+O': e.preventDefault(); this.openPicker(); return;
          case 'Ctrl+N': e.preventDefault(); this.newDoc(t && t.type !== 'compare' ? t.type : 'word'); return;
          case 'Ctrl+P': e.preventDefault(); if (t) OL.print.preview(t); return;
          case 'Ctrl+W': e.preventDefault(); if (t) this.closeTab(t.id); return;
          case 'Ctrl+F': if (t && t.editor.finder) { e.preventDefault(); this.openFind(false); } return;
          case 'Ctrl+H': if (t && t.editor.finder) { e.preventDefault(); this.openFind(true); } return;
          case 'Ctrl+Tab': case 'Ctrl+Shift+Tab': { e.preventDefault(); const ids = ['home'].concat(this.tabs.map((x) => x.id)); let i = ids.indexOf(this.activeId) + (k === 'Ctrl+Tab' ? 1 : -1); i = (i + ids.length) % ids.length; if (ids[i] === 'home') this.showHome(); else this.activate(ids[i]); return; }
          case 'F1': e.preventDefault(); window.open('manual.html', '_blank'); return;
        }
      });
      window.addEventListener('beforeunload', (e) => {
        if (desk) return;
        this.backupAll();
        if (this.tabs.some((t) => t.dirty)) { e.preventDefault(); e.returnValue = ''; }
      });
      // drag & drop files
      let depth = 0;
      const isFiles = (e) => e.dataTransfer && Array.from(e.dataTransfer.types || []).includes('Files');
      window.addEventListener('dragenter', (e) => { if (!isFiles(e)) return; depth++; this.dropOverlay.hidden = false; });
      window.addEventListener('dragleave', (e) => { if (!isFiles(e)) return; depth = Math.max(0, depth - 1); if (!depth) this.dropOverlay.hidden = true; });
      window.addEventListener('dragover', (e) => { if (isFiles(e)) e.preventDefault(); });
      window.addEventListener('drop', async (e) => {
        if (!isFiles(e)) return;
        e.preventDefault();
        depth = 0; this.dropOverlay.hidden = true;
        // 끌어다 놓은 파일은 drop 이벤트 안에서(await 전에) 모두 꺼내야 함: 이벤트가 끝나면 브라우저가 비움
        const dt = e.dataTransfer;
        const items = Array.from(dt.items || []).filter((i) => i.kind === 'file');
        let files = items.map((i) => i.getAsFile());
        if (!files.some(Boolean)) { files = Array.from(dt.files || []); items.length = 0; }
        const useHandles = !desk && OL.fileio.mode === 'fsa';
        const hp = items.map((i) => { if (!useHandles || !i.getAsFileSystemHandle) return null; try { return i.getAsFileSystemHandle().catch(() => null); } catch (err) { return null; } });
        const paths = desk && desk.pathForFile ? files.map((f) => (f ? desk.pathForFile(f) : null)) : [];
        const handles = await Promise.all(hp);
        const t = this.activeTab();
        const imgs = files.filter((f) => f && /^image\//.test(f.type));
        if (imgs.length === files.length && t) {
          const ed = t.editor;
          for (const f of imgs) { if (ed.insertImageFile) await ed.insertImageFile(f); else if (ed.insertImage) await ed.insertImage(f); }
          return;
        }
        const list = [];
        for (let i = 0; i < files.length; i++) {
          const f = files[i];
          if (!f) continue;
          let ref = null;
          if (paths[i]) ref = { kind: 'path', path: paths[i] };
          else if (handles[i] && handles[i].kind === 'file') ref = { kind: 'handle', handle: handles[i] };
          try { list.push({ name: f.name, data: await f.arrayBuffer(), ref }); }
          catch (err) { OL.toast(`'${f.name}' 파일을 읽지 못했습니다. 폴더가 아닌 파일을 끌어다 놓으세요.`, 'error'); }
        }
        if (!list.length) { if (!files.length) OL.toast('끌어다 놓은 파일을 읽지 못했습니다. [파일 열기]로 열어 보세요.', 'warn'); return; }
        this.openFiles(list);
      });
      window.addEventListener('resize', OL.raf(() => { const t = this.activeTab(); if (t && t.editor.renderSoon) t.editor.renderSoon(); }));
    },
    openFind(replace) {
      const t = this.activeTab();
      if (!t || !t.editor.finder) return;
      this.findbar.open(t.editor.finder, replace);
    },
    pasteHint() { OL.toast('붙여넣기는 Ctrl+V 를 누르세요. (브라우저 보안상 버튼으로는 클립보드를 읽을 수 없습니다)', { ms: 3500 }); },

    setupLaunch() {
      if (desk) {
        desk.onOpenFiles && desk.onOpenFiles((list) => this.openFiles((list || []).map((f) => ({ name: f.name, data: toAB(f.data), ref: { kind: 'path', path: f.path } }))));
        desk.getInitialFiles && desk.getInitialFiles().then((list) => { if (list && list.length) this.openFiles(list.map((f) => ({ name: f.name, data: toAB(f.data), ref: { kind: 'path', path: f.path } }))); })
          .then(() => desk.getInitialTabs && desk.getInitialTabs()).then((list) => { if (list && list.length) this.receiveTabs(list); });
        desk.onReceiveTabs && desk.onReceiveTabs((list) => this.receiveTabs(list));
        desk.onRequestClose && desk.onRequestClose(async () => {
          for (const t of this.tabs.slice()) { if (t.dirty) { const ok = await this.closeTab(t.id); if (!ok) return; } }
          desk.confirmClose();
        });
      }
      if ('launchQueue' in window) {
        window.launchQueue.setConsumer(async (params) => {
          if (!params.files || !params.files.length) return;
          const list = [];
          for (const hnd of params.files) { const f = await hnd.getFile(); list.push({ name: f.name, data: await f.arrayBuffer(), ref: { kind: 'handle', handle: hnd } }); }
          this.openFiles(list);
        });
      }
      const p = new URLSearchParams(location.search);
      const dt = p.get('detach');
      if (dt && !desk) this.receiveDetached(dt);
      const nw = p.get('new');
      if (nw && TYPE_INFO[nw] && nw !== 'compare') setTimeout(() => this.newDoc(nw), 50);
    },

    /* ---------- theme / scale / settings ---------- */
    applyTheme() {
      const pref = OL.settings.get('theme', 'light');
      const dark = pref === 'dark' || (pref === 'system' && window.matchMedia && matchMedia('(prefers-color-scheme: dark)').matches);
      document.documentElement.dataset.theme = dark ? 'dark' : 'light';
      document.documentElement.dataset.docDark = dark && OL.settings.get('docDark', false) ? '1' : '';
      const b = OL.$('#btn-theme');
      if (b) b.innerHTML = OL.icon(dark ? 'sun' : 'moon');
    },
    toggleTheme() { const dark = document.documentElement.dataset.theme === 'dark'; OL.settings.set('theme', dark ? 'light' : 'dark'); this.applyTheme(); },
    applyUIScale() { const s = +OL.settings.get('uiScale', 100); document.documentElement.style.setProperty('--ui', s / 100); },
    async uiScaleMenu(anchor) {
      const cur = +OL.settings.get('uiScale', 100);
      const v = await OL.menu([{ header: '화면(메뉴·글자) 크기' }].concat([90, 100, 110, 125, 150].map((x) => ({ label: x + '%' + (x === 100 ? ' (기본)' : ''), value: x, checked: x === cur }))), anchor, { alignRight: true });
      if (v) { OL.settings.set('uiScale', v); this.applyUIScale(); const t = this.activeTab(); if (t && t.editor.renderSoon) setTimeout(() => t.editor.renderSoon(), 50); }
    },
    async settingsDialog() {
      const r = await OL.form('설정', [
        { id: 'theme', label: '화면 테마', type: 'select', value: OL.settings.get('theme', 'light'), options: [{ value: 'light', label: '밝게' }, { value: 'dark', label: '어둡게' }, { value: 'system', label: '시스템 설정 따르기' }] },
        { id: 'docDark', label: '어두운 테마에서 문서·시트 영역도 어둡게 보기 (인쇄·저장에는 영향 없음)', type: 'checkbox', value: OL.settings.get('docDark', false) },
        { id: 'uiScale', label: '화면 크기', type: 'select', value: String(OL.settings.get('uiScale', 100)), options: ['90', '100', '110', '125', '150'].map((x) => ({ value: x, label: x + '%' })) },
        { id: 'autosaveFile', label: '원본 파일에 자동 저장 (열어 둔 파일을 편집하면 몇 초 뒤 자동 저장)', type: 'checkbox', value: OL.settings.get('autosaveFile', false) },
        { id: 'backupSec', label: '복구용 자동 백업 간격', type: 'select', value: String(OL.settings.get('backupSec', 30)), options: [{ value: '15', label: '15초' }, { value: '30', label: '30초' }, { value: '60', label: '1분' }, { value: '180', label: '3분' }] },
        { id: 'wordFont', label: '새 문서 기본 글꼴', type: 'select', value: OL.settings.get('wordFont', '맑은 고딕'), options: OL.FONTS },
        { id: 'wordSize', label: '새 문서 기본 글자 크기 (pt)', type: 'number', value: OL.settings.get('wordSize', 10), min: 6, max: 30, step: 0.5 },
        { id: 'author', label: '작성자 이름 (문서 정보·변경 내용 추적에 표시)', value: OL.settings.get('author', '') },
      ].concat(desk && desk.updateConfig ? [{ id: 'autoUpdate', label: '자동 업데이트 (새 버전을 뒤에서 내려받아 앱을 닫을 때 설치)', type: 'checkbox', value: OL.settings.get('autoUpdate', true) }] : []), { width: 520 });
      if (!r) return;
      Object.keys(r).forEach((k) => OL.settings.set(k, k === 'uiScale' || k === 'backupSec' || k === 'wordSize' ? +r[k] : r[k]));
      this.applyTheme(); this.applyUIScale(); this.startBackupTimer();
      if (desk && desk.updateConfig && 'autoUpdate' in r) desk.updateConfig({ auto: !!r.autoUpdate });
      if (r.autosaveFile) this.tabs.forEach((t) => t.dirty && this.scheduleAutosave(t));
      OL.toast('설정을 저장했습니다.', 'ok');
    },
    /* ---------- 업데이트 ---------- */
    setupDeskUpdates() {
      if (!desk || !desk.onUpdate) return;
      desk.onUpdate((st) => this.onUpdate(st));
      desk.updateConfig({ auto: !!OL.settings.get('autoUpdate', true) }).then((st) => this.onUpdate(st)).catch(() => {});
    },
    onUpdate(st) {
      if (!st) return;
      const prev = this.upd ? this.upd.state : null;
      this.upd = st;
      const b = this.updBtn;
      const show = { downloading: `업데이트 받는 중 ${st.percent || 0}%`, ready: '업데이트 설치', available: '새 버전', portable: '새 버전' }[st.state];
      b.hidden = !show;
      if (show) { b.textContent = show; b.title = st.version ? `새 버전 v${st.version}` : ''; b.classList.toggle('ready', st.state === 'ready' || st.state === 'portable' || st.state === 'available'); }
      if (st.state === 'ready' && prev !== 'ready') OL.toast(`새 버전 v${st.version}을 받아 두었습니다. 앱을 닫으면 설치되고, 바로 적용하려면 다시 시작하세요.`, { ms: 15000, action: { label: '지금 다시 시작', fn: () => this.restartForUpdate() } });
      if (st.state === 'portable' && prev !== 'portable') OL.toast(`새 버전 v${st.version}이 나왔습니다. 포터블판은 새 파일을 내려받아 쓰세요.`, { ms: 12000, action: { label: '내려받기', fn: () => OL.openExternal(st.url) } });
      if (this._updManual && !['checking', 'downloading'].includes(st.state)) {
        this._updManual = false;
        if (st.state === 'latest') OL.toast(`최신 버전입니다 (v${st.current || OL.VERSION}).`, 'ok');
        else if (st.state === 'error') OL.toast('업데이트를 확인하지 못했습니다: ' + (st.error || '인터넷 연결을 확인하세요.'), 'warn');
        else if (st.state === 'dev') OL.toast('개발용 실행에서는 업데이트를 확인하지 않습니다.', 'info');
        else if (st.state === 'unavailable') OL.toast('이 실행 방식에서는 자동 업데이트를 쓸 수 없습니다.', 'warn');
      }
      if (this._updManual && st.state === 'downloading' && prev !== 'downloading') OL.toast(`새 버전 v${st.version}을 내려받는 중입니다.`, { ms: 4000 });
    },
    async checkUpdates() {
      if (desk && desk.updateCheck) {
        if (this.upd && (this.upd.state === 'ready' || this.upd.state === 'portable')) return this.updateDialog();
        this._updManual = true;
        OL.toast('업데이트를 확인하는 중…', { ms: 2000 });
        try { this.onUpdate(await desk.updateCheck()); } catch (e) { this._updManual = false; OL.toast('업데이트를 확인하지 못했습니다.', 'warn'); }
        return;
      }
      if (this.swReg) {
        try {
          await this.swReg.update();
          if (this.swReg.installing || this.swReg.waiting) OL.toast('새 버전을 받는 중입니다. 잠시 뒤 새로고침 안내가 나옵니다.', { ms: 4000 });
          else OL.toast(`최신 버전입니다 (v${OL.VERSION}).`, 'ok');
        } catch (e) { OL.toast('업데이트를 확인하지 못했습니다. 인터넷 연결을 확인하세요.', 'warn'); }
      }
    },
    async updateDialog() {
      const st = this.upd;
      if (this.webUpdate) return this.reloadForUpdate();
      if (!st) return;
      if (st.state === 'downloading') { OL.toast(`새 버전 v${st.version}을 내려받는 중입니다 (${st.percent || 0}%). 다 받으면 알려 드립니다.`, { ms: 3500 }); return; }
      if (st.state === 'portable') {
        const v = await OL.modal({ title: '새 버전', body: h('div', { class: 'msg', text: `오피스 라이트 v${st.version}이 나왔습니다. (지금 v${st.current || OL.VERSION})\n포터블판은 스스로 바뀔 수 없으니, 새 파일을 내려받아 지금 파일 대신 쓰세요.` }), buttons: [{ label: '닫기', value: false }, { label: '내려받기', value: true, primary: true }] });
        if (v) OL.openExternal(st.url);
        return;
      }
      if (st.state === 'available') { this._updManual = true; this.onUpdate(await desk.updateCheck()); return; }
      if (st.state !== 'ready') return;
      const v = await OL.modal({ title: '업데이트 설치', body: h('div', { class: 'msg', text: `새 버전 v${st.version}을 받아 두었습니다. (지금 v${st.current || OL.VERSION})\n\n· 지금 다시 시작: 저장하지 않은 문서는 저장할지 물은 뒤 창을 닫고, 설치가 끝나면 다시 엽니다.\n· 나중에: 다음에 앱을 닫을 때 자동으로 설치됩니다.` }), buttons: [{ label: '나중에', value: false }, { label: '지금 다시 시작', value: true, primary: true }] });
      if (v) this.restartForUpdate();
    },
    async restartForUpdate() {
      if (!desk || !desk.updateRestart) return;
      const ok = await desk.updateRestart();
      if (!ok) OL.toast('지금은 다시 시작할 수 없습니다. 앱을 닫으면 설치됩니다.', 'warn');
    },
    setupWebUpdates() {
      const had = !!navigator.serviceWorker.controller;
      navigator.serviceWorker.register('sw.js').then((reg) => {
        this.swReg = reg;
        setInterval(() => reg.update().catch(() => {}), 60 * 60 * 1000);
      }).catch(() => {});
      // 새 버전의 서비스 워커가 자리 잡으면(배포 뒤) 새로고침 안내
      navigator.serviceWorker.addEventListener('controllerchange', () => {
        if (!had || this.webUpdate) return;
        this.webUpdate = true;
        this.updBtn.hidden = false; this.updBtn.textContent = '새 버전 · 새로고침'; this.updBtn.classList.add('ready');
        OL.toast('오피스 라이트 새 버전이 나왔습니다. 문서를 저장한 뒤 새로고침하면 적용됩니다.', { ms: 15000, action: { label: '새로고침', fn: () => this.reloadForUpdate() } });
      });
    },
    async reloadForUpdate() {
      if (this.tabs.some((t) => t.dirty)) {
        const v = await OL.modal({ title: '새로고침', body: h('div', { class: 'msg', text: '저장하지 않은 문서가 있습니다. 새로고침해도 자동 백업에서 복구할 수 있지만, 먼저 저장하는 것이 안전합니다.' }), buttons: [{ label: '취소', value: false }, { label: '그래도 새로고침', value: true, danger: true }] });
        if (!v) return;
        try { await this.backupAll(); } catch (e) { /* 그대로 진행 */ }
      }
      location.reload();
    },
    async helpMenu(anchor) {
      const canUpd = !!(desk && desk.updateCheck) || !!this.swReg;
      const v = await OL.menu([{ label: '사용 설명서', value: 'manual', icon: 'help', shortcut: 'F1' }, { label: '단축키 보기', value: 'keys' }, { sep: true }].concat(canUpd ? [{ label: '업데이트 확인', value: 'update' }] : [], [{ label: '오픈소스 라이선스', value: 'lic' }, { label: `${OL.APP_NAME} 정보`, value: 'about', icon: 'info' }]), anchor, { alignRight: true });
      if (v === 'update') return this.checkUpdates();
      if (v === 'manual') { if (desk && desk.openManual) desk.openManual(); else window.open('manual.html', '_blank'); }
      else if (v === 'keys') this.shortcuts();
      else if (v === 'lic') this.licenses();
      else if (v === 'about') OL.alert(`${OL.APP_NAME} v${OL.VERSION}\n문서·스프레드시트·프레젠테이션을 가볍게 열고 편집하는 오피스 앱\n\n© 2026 jkwoo. All rights reserved.\n이 앱은 있는 그대로 제공되며, 중요한 파일은 사본을 두고 사용하세요.`, '정보');
    },
    shortcuts() {
      const rows = [['공통', 'Ctrl+N 새로 만들기 · Ctrl+O 열기 · Ctrl+S 저장 · Ctrl+Shift+S 다른 이름으로 · Ctrl+P 인쇄 미리보기 · Ctrl+W 탭 닫기 · Ctrl+Tab 다음 탭 · Ctrl+F 찾기 · Ctrl+H 바꾸기 · Ctrl+Z/Y 실행 취소/다시 실행 · Ctrl+휠 확대/축소'],
        ['문서', 'Ctrl+B/I/U 굵게/기울임/밑줄 · Ctrl+L/E/R/J 정렬 · Ctrl+Alt+1~3 제목 1~3 · Ctrl+Enter 페이지 나누기 · Ctrl+K 링크 · Ctrl+]/[ 글자 크기 · Ctrl+Shift+= 위 첨자 · Ctrl+= 아래 첨자 · Ctrl+F10 특수 문자 · Tab 표 다음 칸/목록 수준'],
        ['스프레드시트', 'F2 셀 편집 · Alt+Enter 셀 안 줄 바꿈 · Ctrl+Enter 선택 영역에 같은 값 · F4 절대/상대 참조 · Alt+= 자동 합계 · Ctrl+; 오늘 날짜 · Ctrl+D/R 아래/오른쪽 채우기 · Ctrl+1 셀 서식 · Ctrl+Shift+L 필터 · Ctrl+방향키 데이터 끝으로 · Shift+F11 새 시트'],
        ['프레젠테이션', 'F5 처음부터 쇼 · Shift+F5 현재부터 · Ctrl+M 새 슬라이드 · Ctrl+D 복제 · 방향키 이동(Shift 크게) · Enter/F2 텍스트 편집 · Esc 편집 끝내기 · Tab 목록 수준']];
      OL.modal({ title: '단축키', width: 640, body: h('table', { class: 'kv keys' }, rows.map(([k, v]) => h('tr', null, h('th', { text: k }), h('td', { text: v })))), buttons: [{ label: '닫기', value: true, primary: true }] });
    },
    licenses() {
      const libs = [['JSZip', 'MIT'], ['docx-preview', 'Apache-2.0'], ['docx', 'MIT'], ['ExcelJS', 'MIT'], ['formula.js (@formulajs/formulajs)', 'MIT'], ['SSF (SheetJS Format)', 'Apache-2.0'], ['PptxGenJS', 'MIT'], ['Chart.js', 'MIT'], ['jsdiff', 'BSD-3-Clause'], ['python-hwpx (빈 한글 문서 골격)', 'Apache-2.0']].concat(desk ? [['Electron', 'MIT'], ['electron-updater (자동 업데이트, 의존: semver ISC, js-yaml·fs-extra·lazy-val·lodash.isequal·lodash.escaperegexp·tiny-typed-emitter·builder-util-runtime MIT)', 'MIT']] : []);
      OL.modal({ title: '오픈소스 라이선스', width: 520, body: h('div', null, h('p', { class: 'hint', text: '이 앱은 다음 오픈소스 라이브러리를 사용합니다. 각 라이브러리의 저작권은 해당 저작자에게 있으며, 전문은 THIRD_PARTY_NOTICES.txt 에 있습니다.' }), h('table', { class: 'kv' }, libs.map(([n, l]) => h('tr', null, h('th', { text: n }), h('td', { text: l })))), h('p', { class: 'hint' }, h('a', { href: 'THIRD_PARTY_NOTICES.txt', target: '_blank', text: '라이선스 전문 보기 (THIRD_PARTY_NOTICES.txt)', onclick: (e) => { if (desk) { e.preventDefault(); OL.modal({ title: '라이선스 전문', width: 760, body: h('iframe', { src: 'THIRD_PARTY_NOTICES.txt', style: { width: '100%', height: '60vh', border: '1px solid var(--line)', background: '#fff' } }), buttons: [{ label: '닫기', value: true, primary: true }] }); } } }))), buttons: [{ label: '닫기', value: true, primary: true }] });
    },
  };
  function toAB(d) { if (d instanceof ArrayBuffer) return d; if (d && d.buffer) return d.buffer.slice(d.byteOffset, d.byteOffset + d.byteLength); return d; }

  OL.app = App;
  window.addEventListener('DOMContentLoaded', () => App.init());
})();
