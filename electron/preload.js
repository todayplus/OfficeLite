/* 오피스 라이트 — 화면(웹)과 데스크톱 기능을 잇는 안전한 다리
 * © 2026 jkwoo. All rights reserved.
 */
'use strict';
const { contextBridge, ipcRenderer, webUtils } = require('electron');

contextBridge.exposeInMainWorld('olDesktop', {
  platform: process.platform,
  getInitialFiles: () => ipcRenderer.invoke('ol:ready'),
  // 탭을 다른 창으로 옮기기
  detachTab: (tab, point, opts) => ipcRenderer.invoke('ol:detach-tab', tab, point, opts || {}),
  getInitialTabs: () => ipcRenderer.invoke('ol:take-tabs'),
  onReceiveTabs: (fn) => { ipcRenderer.on('ol:receive-tabs', (_e, list) => fn(list)); },
  ackTabs: (token, ok) => ipcRenderer.send('ol:ack-tabs', token, !!ok),
  registerWindow: (sid) => ipcRenderer.send('ol:register', sid),
  liveWindows: () => ipcRenderer.invoke('ol:live-windows'),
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
  // 자동 업데이트
  updateStatus: () => ipcRenderer.invoke('ol:update-status'),
  updateCheck: () => ipcRenderer.invoke('ol:update-check'),
  updateConfig: (o) => ipcRenderer.invoke('ol:update-config', o || {}),
  updateRestart: () => ipcRenderer.invoke('ol:update-restart'),
  onUpdate: (fn) => { ipcRenderer.on('ol:update', (_e, s) => fn(s)); },
});
