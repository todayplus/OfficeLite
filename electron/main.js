/* 오피스 라이트 — Windows 데스크톱 앱 (Electron 메인 프로세스)
 * © 2026 jkwoo. All rights reserved.
 */
'use strict';
const { app, BrowserWindow, ipcMain, dialog, shell, Menu, screen } = require('electron');
const path = require('path');
const fs = require('fs');
const os = require('os');

const WEB = path.join(__dirname, '..', 'web');
const OPEN_EXTS = new Set(['.docx', '.xlsx', '.xlsm', '.pptx', '.csv', '.txt', '.md', '.htm', '.html']);
const MAX_FILE = 300 * 1024 * 1024;

let win = null;
let closeConfirmed = false;
let pendingFiles = [];
let rendererReady = false;

/* ---------- single instance: 두 번째 실행에서 연 파일은 기존 창으로 ---------- */
if (!app.requestSingleInstanceLock()) {
  app.quit();
} else {
  app.on('second-instance', (_e, argv, cwd) => {
    const files = filesFromArgv(argv, cwd);
    if (win) {
      if (win.isMinimized()) win.restore();
      win.show();
      win.focus();
      if (files.length) sendFiles(files);
    }
  });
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

function sendFiles(paths) {
  const list = [];
  for (const p of paths) {
    try { list.push(readEntry(p)); } catch (e) { dialog.showErrorBox('파일을 열 수 없습니다', `${p}\n${e.message}`); }
  }
  if (!list.length) return;
  if (rendererReady && win) win.webContents.send('ol:open-files', list);
  else pendingFiles.push(...paths);
}

/* ---------- main window ---------- */
function createWindow() {
  const { width, height } = screen.getPrimaryDisplay().workAreaSize;
  win = new BrowserWindow({
    width: Math.min(1440, Math.round(width * 0.9)),
    height: Math.min(940, Math.round(height * 0.9)),
    minWidth: 760,
    minHeight: 520,
    show: false,
    title: '오피스 라이트',
    icon: path.join(__dirname, '..', 'build', 'icon.png'),
    backgroundColor: '#f5f6f8',
    autoHideMenuBar: true,
    webPreferences: {
      preload: path.join(__dirname, 'preload.js'),
      contextIsolation: true,
      nodeIntegration: false,
      sandbox: true,
      spellcheck: false,
      plugins: true,
    },
  });
  win.once('ready-to-show', () => { win.maximize(); win.show(); });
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

  win.on('close', (e) => {
    if (closeConfirmed || !rendererReady) return;
    e.preventDefault();
    win.webContents.send('ol:request-close');
  });
  win.on('closed', () => { win = null; });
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
    width: 1100, height: 860, title: '오피스 라이트 사용 설명서', autoHideMenuBar: true,
    icon: path.join(__dirname, '..', 'build', 'icon.png'),
    webPreferences: { contextIsolation: true, nodeIntegration: false, sandbox: true },
  });
  manualWin.loadFile(path.join(WEB, 'manual.html'));
  manualWin.webContents.setWindowOpenHandler(({ url }) => { openExternalSafe(url); return { action: 'deny' }; });
  manualWin.webContents.on('will-navigate', (e, url) => { if (!url.startsWith('file://')) { e.preventDefault(); openExternalSafe(url); } });
  manualWin.on('closed', () => { manualWin = null; });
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
function senderOK(e) { return win && e.sender === win.webContents; }

ipcMain.handle('ol:ready', (e) => {
  if (!senderOK(e)) return [];
  rendererReady = true;
  const initial = filesFromArgv(process.argv, process.cwd()).concat(pendingFiles);
  pendingFiles = [];
  const list = [];
  for (const p of Array.from(new Set(initial))) {
    try { list.push(readEntry(p)); } catch (err) { dialog.showErrorBox('파일을 열 수 없습니다', `${p}\n${err.message}`); }
  }
  return list;
});

ipcMain.handle('ol:open-dialog', async (e, o = {}) => {
  if (!senderOK(e)) return [];
  const r = await dialog.showOpenDialog(win, {
    title: '열기',
    properties: ['openFile'].concat(o.multiple ? ['multiSelections'] : []),
    filters: (o.filters || []).concat([{ name: '모든 파일', extensions: ['*'] }]),
  });
  if (r.canceled) return [];
  const out = [];
  for (const p of r.filePaths) {
    try { out.push(readEntry(p)); } catch (err) { dialog.showErrorBox('파일을 열 수 없습니다', `${p}\n${err.message}`); }
  }
  return out;
});

ipcMain.handle('ol:read-file', (e, p) => {
  if (!senderOK(e) || typeof p !== 'string') throw new Error('잘못된 요청');
  return readEntry(p);
});

ipcMain.handle('ol:write-file', (e, p, data) => {
  if (!senderOK(e) || typeof p !== 'string' || !(data instanceof Uint8Array)) throw new Error('잘못된 요청');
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
  if (!senderOK(e)) return null;
  const r = await dialog.showSaveDialog(win, { title: '다른 이름으로 저장', defaultPath: o.defaultPath, filters: o.filters || [] });
  return r.canceled ? null : r.filePath;
});

ipcMain.handle('ol:print-to-pdf', async (e, html) => {
  if (!senderOK(e) || typeof html !== 'string') throw new Error('잘못된 요청');
  return withPrintWindow(html, async (pw) => new Uint8Array(await pw.webContents.printToPDF({ preferCSSPageSize: true, printBackground: true, displayHeaderFooter: false })));
});

ipcMain.handle('ol:print', async (e, html) => {
  if (!senderOK(e) || typeof html !== 'string') throw new Error('잘못된 요청');
  return withPrintWindow(html, (pw) => new Promise((resolve) => {
    pw.webContents.print({ silent: false, printBackground: true }, (ok, reason) => resolve({ ok, reason }));
  }));
});

ipcMain.on('ol:open-external', (e, url) => { if (senderOK(e)) openExternalSafe(String(url)); });
ipcMain.on('ol:set-title', (e, t) => { if (senderOK(e)) win.setTitle(String(t).slice(0, 200)); });
ipcMain.on('ol:open-manual', (e) => { if (senderOK(e)) openManual(); });
ipcMain.on('ol:confirm-close', (e) => { if (senderOK(e)) { closeConfirmed = true; win.close(); } });

/* ---------- app lifecycle ---------- */
app.whenReady().then(() => {
  Menu.setApplicationMenu(null);
  createWindow();
});
app.on('window-all-closed', () => app.quit());
