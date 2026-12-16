/* 오피스 라이트 — 화면(웹)과 데스크톱 기능을 잇는 안전한 다리
 * © 2026 jkwoo. All rights reserved.
 */
'use strict';
const { contextBridge, ipcRenderer, webUtils } = require('electron');

contextBridge.exposeInMainWorld('olDesktop', {
  platform: process.platform,
  getInitialFiles: () => ipcRenderer.invoke('ol:ready'),
  onOpenFiles: (fn) => { ipcRenderer.on('ol:open-files', (_e, list) => fn(list)); },
  onRequestClose: (fn) => { ipcRenderer.on('ol:request-close', () => fn()); },
  confirmClose: () => ipcRenderer.send('ol:confirm-close'),
  openDialog: (o) => ipcRenderer.invoke('ol:open-dialog', o),
  readFile: (p) => ipcRenderer.invoke('ol:read-file', p),
  writeFile: (p, data) => ipcRenderer.invoke('ol:write-file', p, data),
  saveDialog: (o) => ipcRenderer.invoke('ol:save-dialog', o),
  printToPDF: (html) => ipcRenderer.invoke('ol:print-to-pdf', html),
  print: (html) => ipcRenderer.invoke('ol:print', html),
  openExternal: (url) => ipcRenderer.send('ol:open-external', url),
  setTitle: (t) => ipcRenderer.send('ol:set-title', t),
  openManual: () => ipcRenderer.send('ol:open-manual'),
  pathForFile: (file) => { try { return webUtils.getPathForFile(file) || null; } catch (e) { return null; } },
});
