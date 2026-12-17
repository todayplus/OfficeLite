/* 오피스 라이트 — Windows 데스크톱 앱 (Electron 메인 프로세스)
 * © 2026 jkwoo. All rights reserved.
 *
 * 창 여러 개를 지원합니다. 탭을 창 밖으로 끌어 놓으면 새 창이 열리고,
 * 다른 오피스 라이트 창 위에 놓으면 그 창으로 옮겨집니다.
 */
'use strict';
const { app, BrowserWindow, ipcMain, dialog, shell, Menu, screen } = require('electron');
const path = require('path');
const fs = require('fs');
const os = require('os');
const crypto = require('crypto');

const WEB = path.join(__dirname, '..', 'web');
const ICON = path.join(__dirname, '..', 'build', 'icon.png');
const OPEN_EXTS = new Set(['.docx', '.xlsx', '.xlsm', '.pptx', '.csv', '.txt', '.md', '.htm', '.html']);
const MAX_FILE = 300 * 1024 * 1024;
const HANDOVER_TIMEOUT = 20000;

/** webContents.id -> { win, ready, closeConfirmed, primary, pendingTabs } */
const wins = new Map();
/** 옮기는 중인 탭: token -> { resolve, timer } (받는 창이 다 열었다고 알려야 원래 창에서 닫음) */
const handovers = new Map();
let lastFocused = null;
let pendingFiles = []; // 첫 창이 준비되기 전에 들어온 파일

/* ---------- single instance: 두 번째 실행에서 연 파일은 기존 창으로 ---------- */
if (!app.requestSingleInstanceLock()) {
  app.quit();
} else {
  app.on('second-instance', (_e, argv, cwd) => {
    const files = filesFromArgv(argv, cwd);
    const st = targetWindow();
    if (st) {
      if (st.win.isMinimized()) st.win.restore();
      st.win.show();
      st.win.focus();
    }
    if (files.length) sendFiles(files);
  });
}

function targetWindow() {
  if (lastFocused && wins.has(lastFocused.id) && !lastFocused.win.isDestroyed()) return lastFocused;
  for (const st of wins.values()) if (!st.win.isDestroyed()) return st;
  return null;
}

function filesFromArgv(argv, cwd) {
  const args = argv.slice(app.isPackaged ? 1 : 2);
  const out = [];
  for (const a of args) {
    if (!a || a.startsWith('-')) continue;
    const p = path.resolve(cwd || process.cwd(), a);
    if (!OPEN_EXTS.has(path.extname(p).toLowerCase())) continue;
    try { if (fs.statSync(p).isFile()) out.push(p); } catch (e) { /* 없는 파일 무시 */ }
  }
  return out;
}

function readEntry(p) {
  const st = fs.statSync(p);
  if (st.size > MAX_FILE) throw new Error('파일이 너무 큽니다 (300MB 초과).');
  return { name: path.basename(p), path: p, data: new Uint8Array(fs.readFileSync(p)) };
}

function readMany(paths, parent) {
  const list = [];
  for (const p of paths) {
    try { list.push(readEntry(p)); } catch (e) { dialog.showErrorBox('파일을 열 수 없습니다', `${p}\n${e.message}`); }
  }
  return list;
}

function sendFiles(paths) {
  const st = targetWindow();
  if (!st || !st.ready) { pendingFiles.push(...paths); return; }
  const list = readMany(paths, st.win);
  if (list.length) st.win.webContents.send('ol:open-files', list);
}

/* ---------- windows ---------- */
function createWindow(opts = {}) {
  const wa = screen.getPrimaryDisplay().workAreaSize;
  const b = opts.bounds || { width: Math.min(1440, Math.round(wa.width * 0.9)), height: Math.min(940, Math.round(wa.height * 0.9)) };
  const win = new BrowserWindow({
    ...b,
    minWidth: 760,
    minHeight: 520,
    show: false,
    title: '오피스 라이트',
    icon: ICON,
    backgroundColor: '#f5f6f8',
    autoHideMenuBar: true,
    webPreferences: {
      preload: path.join(__dirname, 'preload.js'),
      contextIsolation: true,
      nodeIntegration: false,
      sandbox: true,
      spellcheck: false,
    },
  });
  const id = win.webContents.id;
  const st = { id, win, ready: false, closeConfirmed: false, primary: !!opts.primary, pendingTabs: opts.tabs || [] };
  wins.set(id, st);
  win.once('ready-to-show', () => { if (opts.primary) win.maximize(); win.show(); win.focus(); });
  win.loadFile(path.join(WEB, 'index.html'));

  // 앱 밖으로 이동하지 않음: 외부 링크는 기본 브라우저로
  win.webContents.on('will-navigate', (e, url) => {
    if (!url.startsWith('file://')) { e.preventDefault(); openExternalSafe(url); }
  });
  win.webContents.setWindowOpenHandler(({ url }) => {
    if (url.startsWith('file://') && url.includes('manual.html')) { openManual(); return { action: 'deny' }; }
    openExternalSafe(url);
    return { action: 'deny' };
  });

  win.on('focus', () => { lastFocused = st; });
  win.on('close', (e) => {
    if (st.closeConfirmed || !st.ready) return;
    e.preventDefault();
    win.webContents.send('ol:request-close');
  });
  win.on('closed', () => {
    wins.delete(id);
    if (lastFocused === st) lastFocused = null;
  });
  // 렌더러가 죽으면, 이 창에 넘기려던 탭은 원래 창에 남도록 실패로 처리
  win.webContents.on('render-process-gone', () => {
    for (const t of st.pendingTabs) finishHandover(t.token, false);
    st.pendingTabs = [];
  });
  return st;
}

function openExternalSafe(url) {
  try {
    const u = new URL(url);
    if (['http:', 'https:', 'mailto:'].includes(u.protocol)) shell.openExternal(url);
  } catch (e) { /* 잘못된 주소 무시 */ }
}

let manualWin = null;
function openManual() {
  if (manualWin) { manualWin.focus(); return; }
  manualWin = new BrowserWindow({
    width: 1100, height: 860, title: '오피스 라이트 사용 설명서', autoHideMenuBar: true, icon: ICON,
    webPreferences: { contextIsolation: true, nodeIntegration: false, sandbox: true },
  });
  manualWin.loadFile(path.join(WEB, 'manual.html'));
  manualWin.webContents.setWindowOpenHandler(({ url }) => { openExternalSafe(url); return { action: 'deny' }; });
  manualWin.webContents.on('will-navigate', (e, url) => { if (!url.startsWith('file://')) { e.preventDefault(); openExternalSafe(url); } });
  manualWin.on('closed', () => { manualWin = null; });
}

/* ---------- 탭 옮기기 ---------- */
function finishHandover(token, ok) {
  const h = handovers.get(token);
  if (!h) return;
  clearTimeout(h.timer);
  handovers.delete(token);
  h.resolve({ ok: !!ok });
}

function waitHandover(token) {
  return new Promise((resolve) => {
    const timer = setTimeout(() => { handovers.delete(token); resolve({ ok: false, reason: 'timeout' }); }, HANDOVER_TIMEOUT);
    handovers.set(token, { resolve, timer });
  });
}

function inside(b, p) { return p.x >= b.x && p.x < b.x + b.width && p.y >= b.y && p.y < b.y + b.height; }

/** 놓은 지점 아래에 있는 다른 오피스 라이트 창 (맨 위 창 우선) */
function windowAt(pt, except) {
  const focused = BrowserWindow.getFocusedWindow();
  const list = [...wins.values()].filter((s) => s !== except && s.ready && !s.win.isDestroyed() && s.win.isVisible() && !s.win.isMinimized() && inside(s.win.getBounds(), pt));
  return list.find((s) => s.win === focused) || list.find((s) => s === lastFocused) || list[0] || null;
}

/* ---------- 인쇄용 숨은 창 ---------- */
async function withPrintWindow(html, fn) {
  const tmp = path.join(os.tmpdir(), `officelite-print-${process.pid}-${Date.now()}.html`);
  fs.writeFileSync(tmp, html, 'utf8');
  const pw = new BrowserWindow({ show: false, width: 900, height: 1200, webPreferences: { sandbox: true, contextIsolation: true, nodeIntegration: false, javascript: false } });
  try {
    await pw.loadFile(tmp);
    await new Promise((r) => setTimeout(r, 250));
    return await fn(pw);
  } finally {
    pw.destroy();
    fs.unlink(tmp, () => {});
  }
}

/* ---------- IPC ---------- */
/** 요청을 보낸 오피스 라이트 창 (다른 곳에서 온 요청은 거부) */
function from(e) { return wins.get(e.sender.id) || null; }
function must(e) { const st = from(e); if (!st) throw new Error('잘못된 요청'); return st; }

ipcMain.handle('ol:ready', (e) => {
  const st = from(e);
  if (!st) return [];
  st.ready = true;
  if (!st.primary) return [];
  const initial = filesFromArgv(process.argv, process.cwd()).concat(pendingFiles);
  pendingFiles = [];
  return readMany(Array.from(new Set(initial)), st.win);
});

ipcMain.handle('ol:take-tabs', (e) => {
  const st = from(e);
  if (!st) return [];
  const t = st.pendingTabs;
  st.pendingTabs = [];
  return t;
});

// 창마다 복구 백업에 붙이는 표시: 지금 열린 창의 것은 다른 창에서 '복구할 문서'로 보이지 않게
ipcMain.on('ol:register', (e, sid) => { const st = from(e); if (st && typeof sid === 'string') st.sid = sid.slice(0, 80); });
ipcMain.handle('ol:live-windows', (e) => (from(e) ? [...wins.values()].map((s) => s.sid).filter(Boolean) : []));

ipcMain.on('ol:ack-tabs', (e, token, ok) => { if (from(e)) finishHandover(String(token), ok); });

ipcMain.handle('ol:detach-tab', async (e, tab, pt, opts = {}) => {
  const src = must(e);
  if (!tab || typeof tab !== 'object' || !pt || !Number.isFinite(pt.x) || !Number.isFinite(pt.y)) throw new Error('잘못된 요청');
  const target = windowAt(pt, src);
  // 창에 탭이 하나뿐이면 다른 창 위에 놓았을 때만 옮김 (빈 곳에 놓으면 같은 창이 하나 더 생길 뿐)
  if (!target && opts && opts.single) return { ok: false, reason: 'noop' };
  const token = crypto.randomUUID();
  const done = waitHandover(token);
  if (target) {
    target.win.webContents.send('ol:receive-tabs', [{ token, tab }]);
    target.win.focus();
    return { ...(await done), merged: true };
  }
  // 새 창: 원래 창 크기 그대로, 놓은 지점에 탭이 오도록 (화면 밖으로 나가지 않게)
  const sb = src.win.isMaximized() ? src.win.getNormalBounds() : src.win.getBounds();
  const area = screen.getDisplayNearestPoint({ x: Math.round(pt.x), y: Math.round(pt.y) }).workArea;
  const width = Math.min(sb.width, area.width), height = Math.min(sb.height, area.height);
  const x = Math.round(Math.min(Math.max(pt.x - 160, area.x), area.x + area.width - width));
  const y = Math.round(Math.min(Math.max(pt.y - 16, area.y), area.y + area.height - height));
  createWindow({ bounds: { x, y, width, height }, tabs: [{ token, tab }] });
  return { ...(await done), merged: false };
});

ipcMain.handle('ol:open-dialog', async (e, o = {}) => {
  const st = from(e);
  if (!st) return [];
  const r = await dialog.showOpenDialog(st.win, {
    title: '열기',
    properties: ['openFile'].concat(o.multiple ? ['multiSelections'] : []),
    filters: (o.filters || []).concat([{ name: '모든 파일', extensions: ['*'] }]),
  });
  if (r.canceled) return [];
  return readMany(r.filePaths, st.win);
});

ipcMain.handle('ol:read-file', (e, p) => {
  must(e);
  if (typeof p !== 'string') throw new Error('잘못된 요청');
  return readEntry(p);
});

ipcMain.handle('ol:write-file', (e, p, data) => {
  must(e);
  if (typeof p !== 'string' || !(data instanceof Uint8Array)) throw new Error('잘못된 요청');
  // 안전한 저장: 같은 폴더에 임시 파일로 쓴 뒤 바꿔치기 (쓰는 도중 실패해도 원본이 깨지지 않음)
  const dir = path.dirname(p);
  const tmp = path.join(dir, `~$ol-${process.pid}-${Date.now()}.tmp`);
  try {
    fs.writeFileSync(tmp, data);
    fs.renameSync(tmp, p);
  } catch (err) {
    try { fs.unlinkSync(tmp); } catch (e2) { /* ignore */ }
    if (err.code === 'EBUSY' || err.code === 'EPERM' || err.code === 'EACCES') throw new Error('파일이 다른 프로그램에서 열려 있거나 쓰기 권한이 없습니다. 파일을 닫고 다시 저장하거나 [다른 이름으로 저장]을 이용하세요.');
    throw err;
  }
  return true;
});

ipcMain.handle('ol:save-dialog', async (e, o = {}) => {
  const st = from(e);
  if (!st) return null;
  const r = await dialog.showSaveDialog(st.win, { title: '다른 이름으로 저장', defaultPath: o.defaultPath, filters: o.filters || [] });
  return r.canceled ? null : r.filePath;
});

ipcMain.handle('ol:print-to-pdf', async (e, html) => {
  must(e);
  if (typeof html !== 'string') throw new Error('잘못된 요청');
  return withPrintWindow(html, async (pw) => new Uint8Array(await pw.webContents.printToPDF({ preferCSSPageSize: true, printBackground: true, displayHeaderFooter: false })));
});

ipcMain.handle('ol:print', async (e, html) => {
  must(e);
  if (typeof html !== 'string') throw new Error('잘못된 요청');
  return withPrintWindow(html, (pw) => new Promise((resolve) => {
    pw.webContents.print({ silent: false, printBackground: true }, (ok, reason) => resolve({ ok, reason }));
  }));
});

ipcMain.on('ol:open-external', (e, url) => { if (from(e)) openExternalSafe(String(url)); });
ipcMain.on('ol:set-title', (e, t) => { const st = from(e); if (st) st.win.setTitle(String(t).slice(0, 200)); });
ipcMain.on('ol:open-manual', (e) => { if (from(e)) openManual(); });
ipcMain.on('ol:confirm-close', (e) => { const st = from(e); if (st) { st.closeConfirmed = true; st.win.close(); } });

/* ---------- app lifecycle ---------- */
app.whenReady().then(() => {
  Menu.setApplicationMenu(null);
  lastFocused = createWindow({ primary: true });
});
app.on('window-all-closed', () => app.quit());
