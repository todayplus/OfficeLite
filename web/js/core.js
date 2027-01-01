/* 오피스 라이트 — core utilities
 * © 2026 jkwoo. All rights reserved.
 */
(function () {
  'use strict';
  const OL = (window.OL = window.OL || {});
  OL.VERSION = '1.3.1';
  OL.APP_NAME = '오피스 라이트';

  /* ---------- DOM helpers ---------- */
  OL.$ = (sel, root) => (root || document).querySelector(sel);
  OL.$$ = (sel, root) => Array.from((root || document).querySelectorAll(sel));
  OL.h = function (tag, attrs, ...kids) {
    const el = document.createElement(tag);
    if (attrs) {
      for (const k in attrs) {
        const v = attrs[k];
        if (v == null || v === false) continue;
        if (k === 'class') el.className = v;
        else if (k === 'style' && typeof v === 'object') Object.assign(el.style, v);
        else if (k === 'html') el.innerHTML = v;
        else if (k === 'text') el.textContent = v;
        else if (k === 'dataset') Object.assign(el.dataset, v);
        else if (k.startsWith('on') && typeof v === 'function') el.addEventListener(k.slice(2), v);
        else if (v === true) el.setAttribute(k, '');
        else el.setAttribute(k, v);
      }
    }
    for (const kid of kids.flat(Infinity)) {
      if (kid == null || kid === false) continue;
      el.appendChild(kid instanceof Node ? kid : document.createTextNode(String(kid)));
    }
    return el;
  };
  OL.esc = (s) => String(s == null ? '' : s).replace(/[&<>"']/g, (c) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));
  let _uid = 0;
  OL.uid = (p) => (p || 'id') + '_' + Date.now().toString(36) + '_' + (++_uid).toString(36);
  OL.clamp = (v, a, b) => Math.max(a, Math.min(b, v));
  OL.debounce = (fn, ms) => {
    let t;
    const f = function (...a) { clearTimeout(t); t = setTimeout(() => fn.apply(this, a), ms); };
    f.cancel = () => clearTimeout(t);
    f.flush = function (...a) { clearTimeout(t); fn.apply(this, a); };
    return f;
  };
  OL.raf = (fn) => {
    let req = 0;
    return (...a) => { if (req) return; req = requestAnimationFrame(() => { req = 0; fn(...a); }); };
  };
  OL.sleep = (ms) => new Promise((r) => setTimeout(r, ms));
  OL.nextFrame = () => new Promise((r) => requestAnimationFrame(() => r()));

  /* Claude 아티팩트(미리보기 창) 안에서는 파일 내려받기를 플랫폼 기능으로 처리 */
  OL.inFrame = (() => { try { return window.self !== window.top; } catch (e) { return true; } })();
  OL.inArtifact = !!(window.claude && typeof window.claude.use === 'function');
  let dlNS;
  if (OL.inArtifact) { try { window.claude.use('downloads').then((ns) => { dlNS = ns || null; }, () => { dlNS = null; }); } catch (e) { dlNS = null; } }
  /** returns true (saved), false (cancelled/failed) */
  OL.download = async (blob, name) => {
    if (dlNS) {
      try { await dlNS.save({ filename: name, data: blob }); return true; }
      catch (e) {
        const code = e && e.code;
        if (code === 'declined') { OL.toast('저장을 취소했습니다.'); return false; }
        if (code === 'rate_limited') { OL.toast('저장 확인 창이 이미 열려 있습니다. 잠시 후 다시 시도하세요.', 'warn'); return false; }
        if (code === 'rejected_extension' || code === 'extension_not_enabled') { OL.toast('이 화면에서는 이 형식의 파일을 저장할 수 없습니다.', 'warn'); return false; }
        if (code === 'host_unavailable') { OL.toast('이 앱 화면에서는 파일을 저장할 수 없습니다. 브라우저나 컴퓨터에서 여세요.', 'warn'); return false; }
        if (code !== 'unavailable' && code !== 'not_granted' && code !== 'capability_disabled' && code !== 'capability_removed') { OL.toast('저장하지 못했습니다: ' + ((e && e.message) || code || e), 'error'); return false; }
        dlNS = null;
      }
    }
    const url = URL.createObjectURL(blob);
    const a = OL.h('a', { href: url, download: name, style: { display: 'none' } });
    document.body.appendChild(a);
    a.click();
    setTimeout(() => { a.remove(); URL.revokeObjectURL(url); }, 4000);
    return true;
  };
  OL.blobToDataURL = (blob) => new Promise((res, rej) => { const r = new FileReader(); r.onload = () => res(r.result); r.onerror = rej; r.readAsDataURL(blob); });
  OL.dataURLToBytes = (url) => {
    const i = url.indexOf(',');
    const meta = url.slice(5, i);
    const b64 = meta.includes(';base64');
    const mime = meta.split(';')[0] || 'application/octet-stream';
    const raw = b64 ? atob(url.slice(i + 1)) : decodeURIComponent(url.slice(i + 1));
    const bytes = new Uint8Array(raw.length);
    for (let k = 0; k < raw.length; k++) bytes[k] = raw.charCodeAt(k);
    return { bytes, mime };
  };
  OL.bytesToBase64 = (bytes) => {
    let s = '';
    const CH = 0x8000;
    for (let i = 0; i < bytes.length; i += CH) s += String.fromCharCode.apply(null, bytes.subarray(i, i + CH));
    return btoa(s);
  };
  OL.bytesToDataURL = (bytes, mime) => 'data:' + (mime || 'application/octet-stream') + ';base64,' + OL.bytesToBase64(bytes);
  OL.fmtTime = (t) => {
    const d = new Date(t), now = new Date();
    const p = (n) => String(n).padStart(2, '0');
    if (d.toDateString() === now.toDateString()) return '오늘 ' + p(d.getHours()) + ':' + p(d.getMinutes());
    return d.getFullYear() + '.' + p(d.getMonth() + 1) + '.' + p(d.getDate()) + ' ' + p(d.getHours()) + ':' + p(d.getMinutes());
  };
  OL.today = (fmt) => {
    const d = new Date(), p = (n) => String(n).padStart(2, '0');
    if (fmt === 'long') return d.getFullYear() + '년 ' + (d.getMonth() + 1) + '월 ' + d.getDate() + '일';
    return d.getFullYear() + '-' + p(d.getMonth() + 1) + '-' + p(d.getDate());
  };
  OL.rgbToHex = (c) => {
    if (!c) return null;
    if (c[0] === '#') return c.length === 4 ? '#' + c[1] + c[1] + c[2] + c[2] + c[3] + c[3] : c.slice(0, 7);
    const m = c.match(/rgba?\(\s*([\d.]+)[,\s]+([\d.]+)[,\s]+([\d.]+)(?:[,\s/]+([\d.]+%?))?/);
    if (!m) return null;
    if (m[4] !== undefined && parseFloat(m[4]) === 0) return null;
    return '#' + [m[1], m[2], m[3]].map((x) => Math.round(+x).toString(16).padStart(2, '0')).join('');
  };
  OL.isMac = /Mac/.test(navigator.platform);

  /* ---------- event bus ---------- */
  const bus = {};
  OL.on = (e, fn) => { (bus[e] = bus[e] || []).push(fn); };
  OL.emit = (e, d) => { (bus[e] || []).forEach((fn) => { try { fn(d); } catch (err) { console.error(err); } }); };

  /* ---------- settings ---------- */
  OL.settings = {
    _c: null,
    _load() {
      if (this._c) return this._c;
      try { this._c = JSON.parse(localStorage.getItem('ol.settings') || '{}'); } catch (e) { this._c = {}; }
      return this._c;
    },
    get(k, d) { const c = this._load(); return k in c ? c[k] : d; },
    set(k, v) { const c = this._load(); c[k] = v; try { localStorage.setItem('ol.settings', JSON.stringify(c)); } catch (e) {} OL.emit('settings', { k, v }); },
  };

  /* ---------- IndexedDB key-value ---------- */
  OL.db = (function () {
    let dbp = null;
    const STORES = ['kv', 'recovery', 'recent'];
    function open() {
      if (dbp) return dbp;
      dbp = new Promise((res, rej) => {
        let req;
        try { req = indexedDB.open('office-lite', 1); } catch (e) { rej(e); return; }
        req.onupgradeneeded = () => { const db = req.result; STORES.forEach((s) => { if (!db.objectStoreNames.contains(s)) db.createObjectStore(s); }); };
        req.onsuccess = () => res(req.result);
        req.onerror = () => rej(req.error);
      });
      return dbp;
    }
    async function tx(store, mode, fn) {
      const db = await open();
      return new Promise((res, rej) => {
        const t = db.transaction(store, mode);
        const s = t.objectStore(store);
        let out;
        Promise.resolve(fn(s)).then((r) => { out = r; });
        t.oncomplete = () => res(out && out.result !== undefined && out instanceof IDBRequest ? out.result : out);
        t.onerror = () => rej(t.error);
        t.onabort = () => rej(t.error);
      });
    }
    return {
      async get(store, key) { try { const db = await open(); return await new Promise((res, rej) => { const r = db.transaction(store).objectStore(store).get(key); r.onsuccess = () => res(r.result); r.onerror = () => rej(r.error); }); } catch (e) { return undefined; } },
      async set(store, key, val) { try { await tx(store, 'readwrite', (s) => s.put(val, key)); return true; } catch (e) { console.warn('db.set', e); return false; } },
      async del(store, key) { try { await tx(store, 'readwrite', (s) => s.delete(key)); } catch (e) {} },
      async all(store) {
        try {
          const db = await open();
          return await new Promise((res, rej) => {
            const out = [];
            const r = db.transaction(store).objectStore(store).openCursor();
            r.onsuccess = () => { const c = r.result; if (c) { out.push({ key: c.key, value: c.value }); c.continue(); } else res(out); };
            r.onerror = () => rej(r.error);
          });
        } catch (e) { return []; }
      },
      async clear(store) { try { await tx(store, 'readwrite', (s) => s.clear()); } catch (e) {} },
    };
  })();

  /* ---------- script loader ---------- */
  const scriptCache = {};
  OL.loadScript = (src) => {
    if (scriptCache[src]) return scriptCache[src];
    scriptCache[src] = new Promise((res, rej) => {
      const s = document.createElement('script');
      s.src = src;
      s.onload = () => res();
      s.onerror = () => { delete scriptCache[src]; rej(new Error('라이브러리를 불러오지 못했습니다: ' + src)); };
      document.head.appendChild(s);
    });
    return scriptCache[src];
  };
  /* 같은 버전의 공개 CDN 사본: 내장 파일(vendor/)이 없거나 못 읽을 때 사용 */
  const CDN = 'https://cdn.jsdelivr.net/npm/';
  OL.CDN = {
    'vendor/jszip.min.js': ['jszip@3.10.2/dist/jszip.min.js'],
    'vendor/docx-preview.min.js': ['docx-preview@0.4.1/dist/docx-preview.min.js'],
    'vendor/docx.min.js': ['docx@9.17.0/dist/index.iife.js', 'docx@9.17.0/dist/math.iife.js', 'docx@9.17.0/dist/html.iife.js'],
    'vendor/exceljs.min.js': ['exceljs@4.4.0/dist/exceljs.min.js'],
    'vendor/formula.min.js': ['@formulajs/formulajs@4.6.1/lib/browser/formula.min.js'],
    'vendor/ssf.min.js': ['ssf@0.11.2/ssf.js'],
    'vendor/chart.umd.min.js': ['chart.js@4.6.3/dist/chart.umd.min.js'],
    'vendor/pptxgen.min.js': ['pptxgenjs@4.0.1/dist/pptxgen.min.js'],
    'vendor/diff.min.js': ['diff@9.0.0/dist/diff.min.js'],
    'vendor/pako_deflate.min.js': ['pako@2.1.0/dist/pako_deflate.min.js'],
  };
  const useCDN = () => OL.inArtifact || document.documentElement.dataset.libs === 'cdn';
  async function loadLib(src) {
    const alt = OL.CDN[src];
    if (alt && useCDN()) { for (const u of alt) await OL.loadScript(CDN + u); return; }
    try { await OL.loadScript(src); }
    catch (e) { if (!alt) throw e; for (const u of alt) await OL.loadScript(CDN + u); }
  }
  OL.LIBS = {
    zip: ['vendor/jszip.min.js'],
    word: ['vendor/jszip.min.js', 'vendor/docx-preview.min.js', '@alias-docx-preview', 'vendor/docx.min.js'],
    excel: ['vendor/exceljs.min.js', 'vendor/formula.min.js', 'vendor/ssf.min.js', 'vendor/jszip.min.js'],
    chart: ['vendor/chart.umd.min.js'],
    ppt: ['vendor/jszip.min.js', 'vendor/pptxgen.min.js'],
    diff: ['vendor/diff.min.js'],
    hwpx: ['vendor/jszip.min.js', 'js/hwpx-tpl.js', 'js/hwpx.js'],
    hlt: ['vendor/jszip.min.js', 'vendor/pako_deflate.min.js', 'js/hlt.js'],
    charmap: ['js/charmap.js'],
  };
  OL.need = async (...groups) => {
    for (const g of groups) {
      for (const src of OL.LIBS[g] || []) {
        if (src === '@alias-docx-preview') {
          if (!window.docxPreview && window.docx && window.docx.renderAsync) window.docxPreview = window.docx;
          continue;
        }
        if (src === 'vendor/docx.min.js' && window.docxHtml) continue;
        await loadLib(src);
      }
    }
  };

  /* ---------- icons ---------- */
  const T = (txt, o = {}) => `<text x="${o.x || 12}" y="${o.y || 17}" text-anchor="middle" font-size="${o.s || 15}" font-weight="${o.w || 700}" font-style="${o.i ? 'italic' : 'normal'}" font-family="${o.f || 'Arial, sans-serif'}" fill="currentColor" stroke="none">${txt}</text>`;
  const BAR = '<rect class="ib" x="3.5" y="19.5" width="17" height="3" rx=".6" fill="var(--ic,#d93025)" stroke="none"/>';
  const ICONS = {
    new: '<path d="M14 3H7a2 2 0 0 0-2 2v14a2 2 0 0 0 2 2h10a2 2 0 0 0 2-2V8z"/><path d="M14 3v5h5"/><path d="M12 11v6M9 14h6"/>',
    open: '<path d="M3 7.5A2.5 2.5 0 0 1 5.5 5H9l2 2h7.5A2.5 2.5 0 0 1 21 9.5V17a2.5 2.5 0 0 1-2.5 2.5h-13A2.5 2.5 0 0 1 3 17z"/>',
    save: '<path d="M5 3.5h11l3.5 3.5v12a1.5 1.5 0 0 1-1.5 1.5H6A1.5 1.5 0 0 1 4.5 19V5A1.5 1.5 0 0 1 5 3.5z"/><path d="M8 3.5V8h7V3.5"/><rect x="7.5" y="13" width="9" height="7.5" rx="1"/>',
    saveas: '<path d="M12 20.5H6A1.5 1.5 0 0 1 4.5 19V5A1.5 1.5 0 0 1 6 3.5h10L19.5 7v3"/><path d="M8 3.5V8h7V3.5"/><path d="M14 21v-2.5l5.5-5.5 2.5 2.5-5.5 5.5z"/>',
    pdf: '<path d="M14 3H7a2 2 0 0 0-2 2v14a2 2 0 0 0 2 2h10a2 2 0 0 0 2-2V8z"/><path d="M14 3v5h5"/>' + T('PDF', { y: 17, s: 6.5, w: 800 }),
    print: '<path d="M7 8V3.5h10V8"/><rect x="3" y="8" width="18" height="9" rx="2"/><path d="M7 14h10v6.5H7z"/>',
    preview: '<path d="M14 3H7a2 2 0 0 0-2 2v14a2 2 0 0 0 2 2h3"/><path d="M14 3v5h5v2"/><circle cx="16" cy="16" r="3.5"/><path d="M18.5 18.5L21 21"/>',
    close: '<path d="M6 6l12 12M18 6L6 18"/>',
    undo: '<path d="M9 14L4 9l5-5"/><path d="M4 9h10.5a5.5 5.5 0 0 1 0 11H11"/>',
    redo: '<path d="M15 14l5-5-5-5"/><path d="M20 9H9.5a5.5 5.5 0 0 0 0 11H13"/>',
    cut: '<circle cx="6" cy="17.5" r="2.8"/><circle cx="6" cy="6.5" r="2.8"/><path d="M8.2 8.2L20 19M8.2 15.8L20 5"/>',
    copy: '<rect x="8.5" y="8.5" width="11.5" height="12.5" rx="2"/><path d="M15.5 8.5V5.5a2 2 0 0 0-2-2H6a2 2 0 0 0-2 2V15a2 2 0 0 0 2 2h2.5"/>',
    paste: '<rect x="4.5" y="4.5" width="15" height="17" rx="2"/><rect x="8.5" y="2.5" width="7" height="4" rx="1"/><path d="M8.5 12h7M8.5 16h5"/>',
    bold: T('B', { w: 900, s: 16 }),
    italic: T('I', { w: 700, s: 16, i: 1, f: 'Georgia, serif' }),
    underline: T('U', { w: 700, s: 14, y: 15 }) + '<path d="M6 20h12"/>',
    strike: T('S', { w: 700, s: 15 }) + '<path d="M5 12h14"/>',
    sup: T('x', { x: 9, w: 600, s: 14 }) + T('2', { x: 17, y: 10, s: 9 }),
    sub: T('x', { x: 9, w: 600, s: 14 }) + T('2', { x: 17, y: 21, s: 9 }),
    fontcolor: T('A', { y: 16, s: 15, w: 800 }) + BAR,
    highlight: '<path d="M14.5 4l5 5-7.5 7.5-5-5z"/><path d="M7 11.5L5 16.5l2.5.5 1-1.5"/>' + BAR,
    fill: '<path d="M4.5 11.5l7-7 7 7-7 7z"/><path d="M4.5 11.5h14"/><path d="M20 14.5s1.6 1.9 1.6 3a1.6 1.6 0 0 1-3.2 0c0-1.1 1.6-3 1.6-3z" fill="currentColor"/>' + BAR,
    clearformat: T('A', { x: 10, y: 15, s: 13, w: 800 }) + '<path d="M15 14l6 6M21 14l-6 6"/>',
    alignleft: '<path d="M4 6h16M4 10h10M4 14h16M4 18h10"/>',
    aligncenter: '<path d="M4 6h16M7 10h10M4 14h16M7 18h10"/>',
    alignright: '<path d="M4 6h16M10 10h10M4 14h16M10 18h10"/>',
    alignjustify: '<path d="M4 6h16M4 10h16M4 14h16M4 18h16"/>',
    valigntop: '<path d="M4 4h16"/><path d="M12 20V8M8 12l4-4 4 4"/>',
    valignmiddle: '<path d="M4 12h16"/><path d="M12 3v6M9.5 6.5L12 9l2.5-2.5M12 21v-6M9.5 17.5L12 15l2.5 2.5"/>',
    valignbottom: '<path d="M4 20h16"/><path d="M12 4v12M8 12l4 4 4-4"/>',
    bullets: '<circle cx="5" cy="7" r="1.4" fill="currentColor"/><circle cx="5" cy="12" r="1.4" fill="currentColor"/><circle cx="5" cy="17" r="1.4" fill="currentColor"/><path d="M9.5 7H20M9.5 12H20M9.5 17H20"/>',
    numbering: T('1', { x: 5, y: 9, s: 7 }) + T('2', { x: 5, y: 14, s: 7 }) + T('3', { x: 5, y: 19.5, s: 7 }) + '<path d="M9.5 7H20M9.5 12H20M9.5 17H20"/>',
    indent: '<path d="M4 5h16M11 10h9M11 14h9M4 19h16"/><path d="M4 9l3 3-3 3"/>',
    outdent: '<path d="M4 5h16M11 10h9M11 14h9M4 19h16"/><path d="M7 9l-3 3 3 3"/>',
    linespacing: '<path d="M10 6h10M10 12h10M10 18h10"/><path d="M5 4v16M3 6.5L5 4l2 2.5M3 17.5L5 20l2-2.5"/>',
    table: '<rect x="3" y="4" width="18" height="16" rx="1.5"/><path d="M3 9.3h18M3 14.7h18M9 4v16M15 4v16"/>',
    image: '<rect x="3" y="4" width="18" height="16" rx="2"/><circle cx="8.5" cy="9.5" r="1.8"/><path d="M21 15.5l-5-5L6.5 20"/>',
    link: '<path d="M10 14a4 4 0 0 0 5.7 0l3-3a4 4 0 0 0-5.7-5.7l-1 1"/><path d="M14 10a4 4 0 0 0-5.7 0l-3 3a4 4 0 0 0 5.7 5.7l1-1"/>',
    pagebreak: '<path d="M6 3v6h12V3M6 21v-6h12v6"/><path d="M3 12h2M8 12h3M13 12h3M19 12h2"/>',
    header: '<rect x="5" y="3" width="14" height="18" rx="1.5"/><path d="M5 8h14" /><rect x="7.5" y="4.7" width="9" height="1.8" fill="currentColor" stroke="none"/><path d="M8 12h8M8 15h8"/>',
    footer: '<rect x="5" y="3" width="14" height="18" rx="1.5"/><path d="M5 16h14" /><rect x="7.5" y="17.6" width="9" height="1.8" fill="currentColor" stroke="none"/><path d="M8 7h8M8 10h8"/>',
    pagenumber: '<rect x="5" y="3" width="14" height="18" rx="1.5"/>' + T('#', { y: 16, s: 10 }),
    date: '<rect x="3.5" y="5" width="17" height="15.5" rx="2"/><path d="M3.5 9.5h17M8 3v4M16 3v4"/><path d="M7.5 13.5h2M11 13.5h2M14.5 13.5h2M7.5 16.5h2M11 16.5h2"/>',
    hr: '<path d="M3 12h18"/><path d="M6 7h12M6 17h12" stroke-dasharray="1.5 2.5"/>',
    symbol: T('Ω', { s: 15, w: 600, f: 'Georgia, serif' }),
    find: '<circle cx="11" cy="11" r="6"/><path d="M20 20l-4.5-4.5"/>',
    replace: T('a', { x: 7, y: 10, s: 9 }) + T('b', { x: 17, y: 20, s: 9 }) + '<path d="M11 5.5h4.5a3 3 0 0 1 3 3V11M16.5 9l2 2 2-2M13 18.5H8.5a3 3 0 0 1-3-3V13M7.5 15l-2-2-2 2"/>',
    compare: '<rect x="3" y="4" width="7.5" height="16" rx="1.2"/><rect x="13.5" y="4" width="7.5" height="16" rx="1.2"/><path d="M5.5 8h2.5M5.5 11h2.5M16 8h2.5M16 11h2.5"/><path d="M15.5 15h3" stroke="#1e8e3e"/><path d="M5.5 15h3" stroke="#d93025"/>',
    count: T('123', { s: 8, y: 15.5, w: 800 }) + '<rect x="3" y="5" width="18" height="14" rx="2"/>',
    zoomin: '<circle cx="11" cy="11" r="6"/><path d="M20 20l-4.5-4.5M8.5 11h5M11 8.5v5"/>',
    zoomout: '<circle cx="11" cy="11" r="6"/><path d="M20 20l-4.5-4.5M8.5 11h5"/>',
    word: '<path d="M14 3H7a2 2 0 0 0-2 2v14a2 2 0 0 0 2 2h10a2 2 0 0 0 2-2V8z"/><path d="M14 3v5h5"/><path d="M8.5 12h7M8.5 15h7M8.5 18h4.5"/>',
    excel: '<rect x="3" y="3.5" width="18" height="17" rx="2"/><path d="M3 9h18M3 14.5h18M9 3.5v17M15 3.5v17"/>',
    ppt: '<rect x="3" y="4" width="18" height="12.5" rx="1.5"/><path d="M12 16.5V20M8.5 21h7"/><path d="M7 13l3-3 2 2 4-4"/>',
    sun: '<circle cx="12" cy="12" r="4"/><path d="M12 2.5v2M12 19.5v2M2.5 12h2M19.5 12h2M5.3 5.3l1.4 1.4M17.3 17.3l1.4 1.4M5.3 18.7l1.4-1.4M17.3 6.7l1.4-1.4"/>',
    moon: '<path d="M20 14.5A8 8 0 1 1 9.5 4a6.5 6.5 0 0 0 10.5 10.5z"/>',
    textsize: T('A', { x: 8, y: 17, s: 15, w: 700 }) + T('a', { x: 17.5, y: 17, s: 11, w: 700 }),
    home: '<path d="M3.5 11L12 4l8.5 7"/><path d="M6 9.5V20h12V9.5"/><path d="M10 20v-5.5h4V20"/>',
    plus: '<path d="M12 5v14M5 12h14"/>',
    minus: '<path d="M5 12h14"/>',
    trash: '<path d="M4 7h16M9 7V4.5h6V7M6.5 7l1 13h9l1-13"/><path d="M10 11v5.5M14 11v5.5"/>',
    duplicate: '<rect x="8" y="8" width="12" height="12" rx="2"/><path d="M16 8V6a2 2 0 0 0-2-2H6a2 2 0 0 0-2 2v8a2 2 0 0 0 2 2h2"/><path d="M14 11v6M11 14h6"/>',
    play: '<path d="M7 4.5v15l12-7.5z"/>',
    playfrom: '<rect x="3" y="5" width="18" height="12" rx="1.5"/><path d="M10 8.5v5.5l4.5-2.75z" fill="currentColor"/><path d="M8 21h8"/>',
    textbox: '<rect x="3.5" y="4.5" width="17" height="15" rx="1" stroke-dasharray="2.5 2"/>' + T('T', { y: 16.5, s: 11, w: 800 }),
    shape: '<rect x="3" y="10" width="10" height="10" rx="1"/><circle cx="15.5" cy="8.5" r="5.5"/>',
    rect: '<rect x="3.5" y="6" width="17" height="12" rx="1"/>',
    roundrect: '<rect x="3.5" y="6" width="17" height="12" rx="4"/>',
    ellipse: '<ellipse cx="12" cy="12" rx="8.5" ry="6.5"/>',
    triangle: '<path d="M12 5l8.5 14h-17z"/>',
    diamond: '<path d="M12 3.5l8.5 8.5-8.5 8.5L3.5 12z"/>',
    line: '<path d="M4 19L20 5"/>',
    arrow: '<path d="M4 12h13M13 7l5 5-5 5"/>',
    rightarrow: '<path d="M3.5 9h9V5l8 7-8 7v-4h-9z"/>',
    star: '<path d="M12 3.5l2.6 5.4 5.9.8-4.3 4.1 1 5.8L12 16.9l-5.2 2.7 1-5.8L3.5 9.7l5.9-.8z"/>',
    callout: '<path d="M4 5h16v10H11l-4 4v-4H4z"/>',
    front: '<rect x="3" y="3" width="11" height="11" rx="1.2" fill="currentColor" fill-opacity=".25"/><rect x="10" y="10" width="11" height="11" rx="1.2"/>',
    back: '<rect x="10" y="10" width="11" height="11" rx="1.2" fill="currentColor" fill-opacity=".25"/><rect x="3" y="3" width="11" height="11" rx="1.2"/>',
    tofront: '<rect x="7" y="7" width="10" height="10" rx="1.2" fill="currentColor" fill-opacity=".3"/><path d="M3 11V3h8M21 13v8h-8"/>',
    toback: '<rect x="7" y="7" width="10" height="10" rx="1.2"/><path d="M3 11V3h8M21 13v8h-8" stroke-dasharray="2 2"/>',
    objleft: '<path d="M4 3v18"/><rect x="7" y="6" width="11" height="4" rx="1"/><rect x="7" y="14" width="7" height="4" rx="1"/>',
    objcenter: '<path d="M12 3v18"/><rect x="6" y="6" width="12" height="4" rx="1"/><rect x="8" y="14" width="8" height="4" rx="1"/>',
    objright: '<path d="M20 3v18"/><rect x="6" y="6" width="11" height="4" rx="1"/><rect x="10" y="14" width="7" height="4" rx="1"/>',
    objtop: '<path d="M3 4h18"/><rect x="6" y="7" width="4" height="11" rx="1"/><rect x="14" y="7" width="4" height="7" rx="1"/>',
    objmiddle: '<path d="M3 12h18"/><rect x="6" y="6" width="4" height="12" rx="1"/><rect x="14" y="8" width="4" height="8" rx="1"/>',
    objbottom: '<path d="M3 20h18"/><rect x="6" y="6" width="4" height="11" rx="1"/><rect x="14" y="10" width="4" height="7" rx="1"/>',
    disth: '<path d="M3 4v16M21 4v16"/><rect x="9.5" y="7" width="5" height="10" rx="1"/>',
    distv: '<path d="M4 3h16M4 21h16"/><rect x="7" y="9.5" width="10" height="5" rx="1"/>',
    chart: '<path d="M4 20h16"/><rect x="5.5" y="11" width="3" height="9" rx=".5"/><rect x="10.5" y="6" width="3" height="14" rx=".5"/><rect x="15.5" y="13" width="3" height="7" rx=".5"/>',
    sortasc: T('가', { x: 8, y: 10, s: 8, w: 700 }) + T('하', { x: 8, y: 20.5, s: 8, w: 700 }) + '<path d="M17 4v16M14 17l3 3 3-3"/>',
    sortdesc: T('하', { x: 8, y: 10, s: 8, w: 700 }) + T('가', { x: 8, y: 20.5, s: 8, w: 700 }) + '<path d="M17 4v16M14 17l3 3 3-3"/>',
    sort: '<path d="M8 4v16M5 7l3-3 3 3M16 20V4M13 17l3 3 3-3"/>',
    filter: '<path d="M3.5 5h17l-6.5 7.5V19l-4 2v-8.5z"/>',
    freeze: '<rect x="3" y="3" width="18" height="18" rx="1.5"/><path d="M3 9h18M9 3v18" stroke-width="2.6"/><path d="M15 3v18M3 15h18" stroke-opacity=".4"/>',
    merge: '<rect x="3" y="5" width="18" height="14" rx="1.5"/><path d="M8 12h8M10 9.5L7.5 12l2.5 2.5M14 9.5l2.5 2.5-2.5 2.5"/>',
    wrap: '<path d="M4 6h16M4 12h13a3 3 0 0 1 0 6h-4M4 18h5"/><path d="M14.5 16l-2 2 2 2"/>',
    borders: '<rect x="3.5" y="3.5" width="17" height="17" stroke-width="2.2"/><path d="M12 3.5v17M3.5 12h17" stroke-dasharray="1.5 2" stroke-width="1.2"/>',
    currency: T('₩', { s: 15, w: 700 }),
    percent: T('%', { s: 15, w: 700 }),
    comma: T('000', { s: 9, w: 800, y: 15 }) + '<path d="M8.5 17.5l-1 2.5"/>',
    decinc: T('.0', { x: 7, y: 10, s: 8 }) + T('.00', { x: 15, y: 20, s: 8 }) + '<path d="M5 15h5M8 13l2 2-2 2"/>',
    decdec: T('.00', { x: 9, y: 10, s: 8 }) + T('.0', { x: 17, y: 20, s: 8 }) + '<path d="M10 15H5M7 13l-2 2 2 2"/>',
    sum: T('Σ', { s: 16, w: 600, f: 'Georgia, serif' }),
    fx: T('fx', { s: 13, w: 700, i: 1, f: 'Georgia, serif' }),
    insrow: '<rect x="3" y="3.5" width="18" height="6" rx="1"/><rect x="3" y="14.5" width="18" height="6" rx="1"/><path d="M12 10v4M10 12h4" stroke="#1e8e3e"/>',
    delrow: '<rect x="3" y="3.5" width="18" height="6" rx="1"/><rect x="3" y="14.5" width="18" height="6" rx="1"/><path d="M10 12h4" stroke="#d93025"/>',
    inscol: '<rect x="3.5" y="3" width="6" height="18" rx="1"/><rect x="14.5" y="3" width="6" height="18" rx="1"/><path d="M12 10v4M10 12h4" stroke="#1e8e3e"/>',
    delcol: '<rect x="3.5" y="3" width="6" height="18" rx="1"/><rect x="14.5" y="3" width="6" height="18" rx="1"/><path d="M10 12h4" stroke="#d93025"/>',
    condformat: '<rect x="3" y="3" width="18" height="18" rx="1.5"/><path d="M3 9h18M3 15h18M10 3v18"/><rect x="11.5" y="10.5" width="8" height="3" fill="#d93025" stroke="none"/><rect x="11.5" y="16.5" width="8" height="3" fill="#1e8e3e" stroke="none"/>',
    dedupe: '<rect x="3" y="4" width="11" height="4" rx="1"/><rect x="3" y="10" width="11" height="4" rx="1"/><rect x="3" y="16" width="11" height="4" rx="1" stroke-dasharray="2 1.5"/><path d="M17 15l4 4M21 15l-4 4"/>',
    sendword: '<path d="M14 3H7a2 2 0 0 0-2 2v6M19 8v11a2 2 0 0 1-2 2h-6"/><path d="M14 3v5h5"/><path d="M3 17h7M7 14l3 3-3 3"/>',
    sendppt: '<rect x="3" y="4" width="18" height="12" rx="1.5"/><path d="M12 16v4M8.5 21h7"/><path d="M8 10h7M12 7l3 3-3 3"/>',
    template: '<rect x="3" y="3" width="8" height="8" rx="1.5"/><rect x="13" y="3" width="8" height="8" rx="1.5"/><rect x="3" y="13" width="8" height="8" rx="1.5"/><path d="M17 14v6M14 17h6"/>',
    recent: '<circle cx="12" cy="12" r="8.5"/><path d="M12 7.5V12l3 2"/>',
    settings: '<circle cx="12" cy="12" r="3"/><path d="M19.4 13.5a7.6 7.6 0 0 0 0-3l2-1.6-2-3.4-2.4 1a7.6 7.6 0 0 0-2.6-1.5L14 2.5h-4l-.4 2.5A7.6 7.6 0 0 0 7 6.5l-2.4-1-2 3.4 2 1.6a7.6 7.6 0 0 0 0 3l-2 1.6 2 3.4 2.4-1a7.6 7.6 0 0 0 2.6 1.5l.4 2.5h4l.4-2.5a7.6 7.6 0 0 0 2.6-1.5l2.4 1 2-3.4z"/>',
    help: '<circle cx="12" cy="12" r="9"/><path d="M9.5 9.5a2.6 2.6 0 0 1 5 .9c0 1.7-2.5 2.2-2.5 3.8"/><circle cx="12" cy="17.2" r=".9" fill="currentColor"/>',
    notes: '<rect x="4" y="3.5" width="16" height="17" rx="2"/><path d="M8 8h8M8 12h8M8 16h5"/>',
    background: '<rect x="3" y="4" width="18" height="16" rx="2" fill="currentColor" fill-opacity=".18"/><path d="M3 15l5-5 4 4 3-3 6 6"/>',
    check: '<path d="M5 12.5l4.5 4.5L19 7.5"/>',
    chevdown: '<path d="M6 9l6 6 6-6"/>',
    chevright: '<path d="M9 6l6 6-6 6"/>',
    chevleft: '<path d="M15 6l-6 6 6 6"/>',
    more: '<circle cx="6" cy="12" r="1.3" fill="currentColor"/><circle cx="12" cy="12" r="1.3" fill="currentColor"/><circle cx="18" cy="12" r="1.3" fill="currentColor"/>',
    recover: '<path d="M4 12a8 8 0 1 0 2.4-5.7"/><path d="M4 4v4h4"/><path d="M12 8v4l3 2"/>',
    grid: '<path d="M3 8h18M3 13h18M3 18h18M8 3v18M13 3v18M18 3v18" stroke-opacity=".7"/>',
    slide: '<rect x="3" y="5" width="18" height="12" rx="1.5"/><path d="M7 9h10M7 12.5h6"/>',
    newslide: '<rect x="3" y="5" width="14" height="10" rx="1.2"/><path d="M19.5 14v7M16 17.5h7"/>',
    layout: '<rect x="3" y="4" width="18" height="16" rx="1.5"/><path d="M3 9h18M12 9v11"/>',
    thumbs: '<rect x="3" y="4" width="18" height="16" rx="1.5"/><path d="M9.5 4v16"/><rect x="5" y="6.5" width="2.6" height="3.4" rx=".4"/><rect x="5" y="12.5" width="2.6" height="3.4" rx=".4"/>',
    outline: '<path d="M4 5h16M8 10h12M8 15h12M4 20h16"/><circle cx="5" cy="10" r=".8" fill="currentColor"/><circle cx="5" cy="15" r=".8" fill="currentColor"/>',
    autofit: '<rect x="3" y="5" width="18" height="14" rx="1.5"/><path d="M7 12h10M9 9.5L6.5 12 9 14.5M15 9.5l2.5 2.5-2.5 2.5"/>',
    sheet: '<rect x="3" y="3.5" width="18" height="17" rx="2"/><path d="M3 9h18M9 3.5v17"/>',
    function: T('fx', { s: 12, w: 700, i: 1, f: 'Georgia, serif' }),
    eraser: '<path d="M8.5 20H20M4.5 14.5l9-9 6 6-6.5 6.5H9.5z"/><path d="M9 10l6 6"/>',
    lock: '<rect x="5" y="10.5" width="14" height="10" rx="2"/><path d="M8 10.5V7.5a4 4 0 0 1 8 0v3"/>',
    fullscreen: '<path d="M4 9V4h5M15 4h5v5M20 15v5h-5M9 20H4v-5"/>',
    star2: '<path d="M12 3.5l2.6 5.4 5.9.8-4.3 4.1 1 5.8L12 16.9l-5.2 2.7 1-5.8L3.5 9.7l5.9-.8z"/>',
    info: '<circle cx="12" cy="12" r="9"/><path d="M12 11v6"/><circle cx="12" cy="7.8" r=".9" fill="currentColor"/>',
    warn: '<path d="M12 4l9 16H3z"/><path d="M12 10v4.5"/><circle cx="12" cy="17.3" r=".8" fill="currentColor"/>',
    pin: '<path d="M9 4h6l-1 6 3 3H7l3-3z"/><path d="M12 13v7"/>',
    paragraph: T('¶', { s: 16, w: 600, f: 'Georgia, serif' }),
    style: T('가', { x: 9, y: 16, s: 12, w: 700 }) + T('A', { x: 17, y: 16, s: 10, w: 400 }),
    case: T('Aa', { s: 12, w: 600 }),
    spacing: '<path d="M10 5h10M10 19h10M10 12h10"/><path d="M5 3v6M3 7l2 2 2-2M5 21v-6M3 17l2-2 2 2"/>',
  };
  OL.icon = (name, cls) => `<svg class="ic${cls ? ' ' + cls : ''}" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.7" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true">${ICONS[name] || ICONS.more}</svg>`;
  OL.iconNames = Object.keys(ICONS);

  /* ---------- toast ---------- */
  OL.toast = (msg, opts) => {
    opts = typeof opts === 'string' ? { type: opts } : opts || {};
    let host = OL.$('#toasts');
    if (!host) { host = OL.h('div', { id: 'toasts' }); document.body.appendChild(host); }
    const t = OL.h('div', { class: 'toast ' + (opts.type || 'info'), role: 'status' });
    t.innerHTML = OL.icon(opts.type === 'error' || opts.type === 'warn' ? 'warn' : opts.type === 'ok' ? 'check' : 'info') + '<span></span>';
    t.querySelector('span').textContent = msg;
    if (opts.action) {
      const b = OL.h('button', { class: 'toast-act', text: opts.action.label, onclick: () => { opts.action.fn(); t.remove(); } });
      t.appendChild(b);
    }
    host.appendChild(t);
    requestAnimationFrame(() => t.classList.add('show'));
    setTimeout(() => { t.classList.remove('show'); setTimeout(() => t.remove(), 300); }, opts.ms || (opts.type === 'error' ? 6000 : 3200));
  };

  /* ---------- modal ---------- */
  const modalStack = [];
  OL.modal = (o) => new Promise((resolve) => {
    const back = OL.h('div', { class: 'modal-back' });
    const box = OL.h('div', { class: 'modal' + (o.cls ? ' ' + o.cls : ''), role: 'dialog', 'aria-modal': 'true', style: { width: o.width ? (typeof o.width === 'number' ? o.width + 'px' : o.width) : null } });
    const head = OL.h('div', { class: 'modal-head' }, OL.h('div', { class: 'modal-title', text: o.title || '' }), OL.h('button', { class: 'icon-btn modal-x', title: '닫기 (Esc)', html: OL.icon('close'), onclick: () => close(o.closeValue === undefined ? null : o.closeValue) }));
    const body = OL.h('div', { class: 'modal-body' });
    if (typeof o.body === 'string') body.innerHTML = o.body; else if (o.body) body.appendChild(o.body);
    box.append(head, body);
    let foot = null;
    if (o.buttons && o.buttons.length) {
      foot = OL.h('div', { class: 'modal-foot' });
      if (o.footLeft) foot.appendChild(o.footLeft);
      foot.appendChild(OL.h('div', { class: 'spacer' }));
      o.buttons.forEach((b) => {
        foot.appendChild(OL.h('button', {
          class: 'btn' + (b.primary ? ' primary' : '') + (b.danger ? ' danger' : ''),
          text: b.label,
          onclick: async () => {
            if (b.validate) { const ok = await b.validate(); if (!ok) return; }
            close(typeof b.value === 'function' ? b.value() : b.value);
          },
        }));
      });
      box.appendChild(foot);
    }
    back.appendChild(box);
    document.body.appendChild(back);
    const prevFocus = document.activeElement;
    function onKey(e) {
      if (modalStack[modalStack.length - 1] !== api) return;
      if (e.key === 'Escape') { e.preventDefault(); e.stopPropagation(); close(o.closeValue === undefined ? null : o.closeValue); }
      else if (e.key === 'Enter' && !e.shiftKey && e.target.tagName !== 'TEXTAREA' && !e.target.isContentEditable && foot && !o.noEnter) {
        const p = foot.querySelector('.btn.primary');
        if (p) { e.preventDefault(); p.click(); }
      }
    }
    function close(v) {
      document.removeEventListener('keydown', onKey, true);
      const i = modalStack.indexOf(api);
      if (i >= 0) modalStack.splice(i, 1);
      back.classList.remove('show');
      setTimeout(() => back.remove(), 150);
      if (o.onClose) o.onClose(v);
      try { prevFocus && prevFocus.focus && prevFocus.focus({ preventScroll: true }); } catch (e) {}
      resolve(v);
    }
    const api = { close, el: box, body };
    modalStack.push(api);
    document.addEventListener('keydown', onKey, true);
    if (!o.noBackdropClose) back.addEventListener('mousedown', (e) => { if (e.target === back) close(o.closeValue === undefined ? null : o.closeValue); });
    requestAnimationFrame(() => {
      back.classList.add('show');
      const f = box.querySelector('[autofocus]') || box.querySelector('input:not([type=checkbox]):not([type=radio]),select,textarea') || box.querySelector('.btn.primary');
      if (f) { f.focus(); if (f.select && f.type !== 'number') try { f.select(); } catch (e) {} }
      if (o.onOpen) o.onOpen(api);
    });
  });
  OL.modalOpen = () => modalStack.length > 0;
  OL.alert = (msg, title) => OL.modal({ title: title || OL.APP_NAME, body: OL.h('div', { class: 'msg', text: msg }), buttons: [{ label: '확인', value: true, primary: true }] });
  OL.confirm = (msg, o = {}) => OL.modal({ title: o.title || '확인', body: OL.h('div', { class: 'msg', text: msg }), closeValue: false, buttons: [{ label: o.cancel || '취소', value: false }, { label: o.ok || '확인', value: true, primary: true, danger: o.danger }] });
  OL.prompt = (title, label, value, o = {}) => {
    const inp = OL.h('input', { class: 'input', type: o.type || 'text', value: value == null ? '' : value, placeholder: o.placeholder || '' });
    const body = OL.h('div', { class: 'form' }, OL.h('label', { class: 'field' }, OL.h('span', { text: label }), inp), o.hint ? OL.h('div', { class: 'hint', text: o.hint }) : null);
    return OL.modal({ title, body, buttons: [{ label: '취소', value: null }, { label: o.ok || '확인', primary: true, value: () => inp.value }] });
  };
  OL.form = (title, fields, o = {}) => {
    const body = OL.h('div', { class: 'form' });
    const getters = {};
    fields.forEach((f) => {
      let inp;
      if (f.type === 'select') {
        inp = OL.h('select', { class: 'input' }, f.options.map((op) => { const v = typeof op === 'object' ? op.value : op; const l = typeof op === 'object' ? op.label : op; return OL.h('option', { value: v, text: l, selected: String(v) === String(f.value) }); }));
        getters[f.id] = () => inp.value;
      } else if (f.type === 'checkbox') {
        inp = OL.h('input', { type: 'checkbox', checked: !!f.value });
        getters[f.id] = () => inp.checked;
        body.appendChild(OL.h('label', { class: 'check' }, inp, OL.h('span', { text: f.label })));
        return;
      } else if (f.type === 'textarea') {
        inp = OL.h('textarea', { class: 'input', rows: f.rows || 4, text: f.value || '' });
        getters[f.id] = () => inp.value;
      } else if (f.type === 'color') {
        inp = OL.h('input', { type: 'color', class: 'input color', value: f.value || '#000000' });
        getters[f.id] = () => inp.value;
      } else {
        inp = OL.h('input', { class: 'input', type: f.type || 'text', value: f.value == null ? '' : f.value, placeholder: f.placeholder || '', min: f.min, max: f.max, step: f.step });
        getters[f.id] = () => (f.type === 'number' ? parseFloat(inp.value) : inp.value);
      }
      if (f.onInput) inp.addEventListener('input', () => f.onInput(inp.value));
      body.appendChild(OL.h('label', { class: 'field' + (f.inline ? ' inline' : '') }, OL.h('span', { text: f.label }), inp));
      if (f.hint) body.appendChild(OL.h('div', { class: 'hint', text: f.hint }));
    });
    if (o.extra) body.appendChild(o.extra);
    return OL.modal({ title, body, width: o.width, buttons: [{ label: '취소', value: null }, { label: o.ok || '확인', primary: true, value: () => { const r = {}; for (const k in getters) r[k] = getters[k](); return r; } }] });
  };

  /* ---------- popup menu ---------- */
  let openMenu = null;
  OL.closeMenus = () => { if (openMenu) { openMenu.close(null); } };
  OL.menu = (items, at, o = {}) => new Promise((resolve) => {
    OL.closeMenus();
    const el = OL.h('div', { class: 'menu' + (o.cls ? ' ' + o.cls : ''), role: 'menu' });
    let done = false;
    const close = (v) => {
      if (done) return; done = true;
      el.remove(); document.removeEventListener('mousedown', outside, true); document.removeEventListener('keydown', key, true); window.removeEventListener('blur', blur);
      if (openMenu && openMenu.el === el) openMenu = null;
      resolve(v);
    };
    const build = (list, host) => {
      list.forEach((it) => {
        if (!it) return;
        if (it.sep) { host.appendChild(OL.h('div', { class: 'menu-sep' })); return; }
        if (it.header) { host.appendChild(OL.h('div', { class: 'menu-head', text: it.header })); return; }
        if (it.node) { host.appendChild(it.node); return; }
        const row = OL.h('button', { class: 'menu-item' + (it.disabled ? ' disabled' : '') + (it.checked ? ' checked' : ''), role: 'menuitem', disabled: !!it.disabled });
        row.innerHTML = `<span class="mi-ic">${it.checked ? OL.icon('check') : it.icon ? OL.icon(it.icon) : it.swatch ? `<i class="sw" style="background:${it.swatch}"></i>` : ''}</span><span class="mi-l"></span><span class="mi-k">${OL.esc(it.shortcut || '')}</span>${it.submenu ? OL.icon('chevright', 'mi-sub') : ''}`;
        row.querySelector('.mi-l').textContent = it.label;
        if (it.style) row.querySelector('.mi-l').setAttribute('style', it.style);
        if (it.submenu) {
          const sub = OL.h('div', { class: 'menu submenu' });
          build(it.submenu, sub);
          row.appendChild(sub);
          row.classList.add('has-sub');
        } else {
          row.addEventListener('click', (e) => { e.stopPropagation(); if (it.disabled) return; close(it.value !== undefined ? it.value : it.label); if (it.fn) it.fn(); });
        }
        host.appendChild(row);
      });
    };
    build(items, el);
    document.body.appendChild(el);
    let x, y;
    if (at instanceof Element) { const r = at.getBoundingClientRect(); x = r.left; y = r.bottom + 2; if (o.alignRight) x = r.right - el.offsetWidth; }
    else { x = at.x; y = at.y; }
    const W = window.innerWidth, H = window.innerHeight;
    if (x + el.offsetWidth > W - 4) x = Math.max(4, W - el.offsetWidth - 4);
    if (y + el.offsetHeight > H - 4) y = Math.max(4, (at instanceof Element ? at.getBoundingClientRect().top - el.offsetHeight - 2 : H - el.offsetHeight - 4));
    el.style.left = x + 'px'; el.style.top = y + 'px';
    function outside(e) { if (!el.contains(e.target) && !(at instanceof Element && at.contains(e.target))) close(null); }
    function key(e) { if (e.key === 'Escape') { e.preventDefault(); e.stopPropagation(); close(null); } }
    function blur() { close(null); }
    setTimeout(() => { document.addEventListener('mousedown', outside, true); document.addEventListener('keydown', key, true); window.addEventListener('blur', blur); }, 0);
    openMenu = { el, close };
  });

  /* ---------- color picker ---------- */
  const THEME_COLS = ['#ffffff', '#000000', '#e7e6e6', '#44546a', '#4472c4', '#ed7d31', '#a5a5a5', '#ffc000', '#5b9bd5', '#70ad47'];
  function shade(hex, f) {
    const n = parseInt(hex.slice(1), 16);
    let r = (n >> 16) & 255, g = (n >> 8) & 255, b = n & 255;
    if (f > 0) { r += (255 - r) * f; g += (255 - g) * f; b += (255 - b) * f; } else { r *= 1 + f; g *= 1 + f; b *= 1 + f; }
    return '#' + [r, g, b].map((x) => Math.round(x).toString(16).padStart(2, '0')).join('');
  }
  const STD_COLS = ['#c00000', '#ff0000', '#ffc000', '#ffff00', '#92d050', '#00b050', '#00b0f0', '#0070c0', '#002060', '#7030a0'];
  OL.shade = shade;
  OL.colorPicker = (anchor, o = {}) => new Promise((resolve) => {
    const wrap = OL.h('div', { class: 'cp' });
    const pick = (c) => { m.close(c); };
    if (o.noneLabel !== false && o.allowNone) wrap.appendChild(OL.h('button', { class: 'cp-none', text: o.noneLabel || '색 없음', onclick: () => pick('none') }));
    if (o.autoLabel) wrap.appendChild(OL.h('button', { class: 'cp-none', text: o.autoLabel, onclick: () => pick('auto') }));
    wrap.appendChild(OL.h('div', { class: 'cp-cap', text: '테마 색' }));
    const g = OL.h('div', { class: 'cp-grid' });
    const rows = [0, 0.8, 0.6, 0.4, -0.25, -0.5];
    rows.forEach((f) => THEME_COLS.forEach((c) => {
      let col = f === 0 ? c : (c === '#ffffff' ? shade('#ffffff', -Math.abs(f) * 0.5) : c === '#000000' ? shade('#000000', Math.abs(f)) : shade(c, f));
      g.appendChild(OL.h('button', { class: 'cp-sw', title: col, style: { background: col }, onclick: () => pick(col) }));
    }));
    wrap.appendChild(g);
    wrap.appendChild(OL.h('div', { class: 'cp-cap', text: '표준 색' }));
    const s = OL.h('div', { class: 'cp-grid' });
    STD_COLS.forEach((c) => s.appendChild(OL.h('button', { class: 'cp-sw', title: c, style: { background: c }, onclick: () => pick(c) })));
    wrap.appendChild(s);
    const custom = OL.h('input', { type: 'color', value: o.current && o.current[0] === '#' ? o.current : '#3366cc' });
    custom.addEventListener('change', () => pick(custom.value));
    wrap.appendChild(OL.h('label', { class: 'cp-custom' }, custom, OL.h('span', { text: '다른 색…' })));
    const m = { close: null };
    OL.menu([{ node: wrap }], anchor, { cls: 'cp-menu' }).then((v) => resolve(v));
    m.close = (v) => { resolve(v); OL.closeMenus(); };
  });

  /* ---------- misc ---------- */
  OL.FONTS = ['맑은 고딕', '나눔고딕', '굴림', '돋움', '바탕', '궁서', '함초롬바탕', '함초롬돋움', 'Arial', 'Calibri', 'Times New Roman', 'Georgia', 'Verdana', 'Tahoma', 'Consolas', 'Segoe UI'];
  OL.SIZES = [8, 9, 10, 10.5, 11, 12, 14, 16, 18, 20, 22, 24, 28, 32, 36, 40, 48, 54, 60, 72];
  OL.fontStack = (f) => {
    if (!f) return "'맑은 고딕', 'Malgun Gothic', sans-serif";
    const map = { '맑은 고딕': "'맑은 고딕','Malgun Gothic'", '굴림': "'굴림',Gulim", '돋움': "'돋움',Dotum", '바탕': "'바탕',Batang", '궁서': "'궁서',Gungsuh", '나눔고딕': "'나눔고딕','NanumGothic'" };
    return (map[f] || `'${f}'`) + ", 'Malgun Gothic', sans-serif";
  };
  OL.pickFile = (accept, multiple) => new Promise((resolve) => {
    const inp = OL.h('input', { type: 'file', accept: accept || '', multiple: !!multiple, style: { display: 'none' } });
    document.body.appendChild(inp);
    let settled = false;
    inp.addEventListener('change', () => { settled = true; resolve(Array.from(inp.files || [])); inp.remove(); });
    window.addEventListener('focus', () => setTimeout(() => { if (!settled) { resolve([]); inp.remove(); } }, 800), { once: true });
    inp.click();
  });
  OL.readImageFile = async () => {
    const files = await OL.pickFile('image/png,image/jpeg,image/gif,image/bmp,image/svg+xml,image/webp');
    if (!files.length) return null;
    return OL.normalizeImage(files[0]);
  };
  // convert to png/jpeg bytes Word/PPT can show; returns {bytes, mime, w, h, url}
  OL.normalizeImage = async (blob) => {
    let mime = blob.type || 'image/png';
    const url = URL.createObjectURL(blob);
    const img = await new Promise((res, rej) => { const i = new Image(); i.onload = () => res(i); i.onerror = rej; i.src = url; });
    let w = img.naturalWidth || 300, h = img.naturalHeight || 200;
    if (!/^image\/(png|jpeg|gif)$/.test(mime)) {
      const c = document.createElement('canvas'); c.width = w; c.height = h;
      c.getContext('2d').drawImage(img, 0, 0, w, h);
      const b = await new Promise((r) => c.toBlob(r, 'image/png'));
      URL.revokeObjectURL(url);
      return OL.normalizeImage(b);
    }
    const bytes = new Uint8Array(await blob.arrayBuffer());
    return { bytes, mime, w, h, url };
  };
  OL.shortcut = (e) => {
    const k = [];
    if (e.ctrlKey || e.metaKey) k.push('Ctrl');
    if (e.altKey) k.push('Alt');
    if (e.shiftKey) k.push('Shift');
    let key = e.key.length === 1 ? e.key.toUpperCase() : e.key;
    if (e.code && /^Key[A-Z]$/.test(e.code)) key = e.code.slice(3);
    if (e.code && /^Digit\d$/.test(e.code)) key = e.code.slice(5);
    k.push(key);
    return k.join('+');
  };
})();
