/* 오피스 라이트 — service worker (offline cache) */
const CACHE = 'office-lite-v1.3.0';
const CORE = ['./', 'index.html', 'manual.html', 'css/app.css', 'manifest.webmanifest', 'THIRD_PARTY_NOTICES.txt', 'icons/icon.svg', 'icons/icon-192.png', 'icons/icon-512.png',
  'js/core.js', 'js/fileio.js', 'js/ui.js', 'js/print.js', 'js/word.js', 'js/hwpx.js', 'js/hlt.js', 'js/charmap.js', 'js/hwpx-tpl.js', 'js/compare.js', 'js/formula.js', 'js/excel-io.js', 'js/excel.js', 'js/excel-cmds.js', 'js/chart-svg.js', 'js/ppt-io.js', 'js/ppt.js', 'js/bridge.js', 'js/templates.js', 'js/shell.js',
  'vendor/jszip.min.js', 'vendor/docx-preview.min.js', 'vendor/docx.min.js', 'vendor/exceljs.min.js', 'vendor/formula.min.js', 'vendor/ssf.min.js', 'vendor/chart.umd.min.js', 'vendor/pptxgen.min.js', 'vendor/diff.min.js', 'vendor/pako_deflate.min.js'];
self.addEventListener('install', (e) => { e.waitUntil(caches.open(CACHE).then((c) => c.addAll(CORE)).then(() => self.skipWaiting())); });
self.addEventListener('activate', (e) => { e.waitUntil(caches.keys().then((ks) => Promise.all(ks.filter((k) => k !== CACHE).map((k) => caches.delete(k)))).then(() => self.clients.claim())); });
self.addEventListener('fetch', (e) => {
  const req = e.request;
  if (req.method !== 'GET' || new URL(req.url).origin !== location.origin) return;
  e.respondWith(caches.match(req, { ignoreSearch: true }).then((hit) => hit || fetch(req).then((res) => { if (res.ok) { const copy = res.clone(); caches.open(CACHE).then((c) => c.put(req, copy)); } return res; })));
});
