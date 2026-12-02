/**
 * preload.js —— 安全桥接层
 * ------------------------------------------------------------
 * 渲染进程（页面）不能直接 require Node 模块。
 * 这里通过 contextBridge 只暴露必要的、白名单式的本地能力：
 *   - 本地文件读写（base64）
 *   - 系统文件对话框
 *   - 配置读写 / 密码校验 / 自动保存
 *
 * 注意：这里没有任何网络请求能力，也没有统计、埋点、遥测相关接口。
 */

'use strict';

const { contextBridge, ipcRenderer } = require('electron');

contextBridge.exposeInMainWorld('api', {
  /* 密码锁 */
  authState: () => ipcRenderer.invoke('auth:state'),
  authCheck: (password) => ipcRenderer.invoke('auth:check', password),
  authSet: (oldPassword, newPassword) =>
    ipcRenderer.invoke('auth:set', { oldPassword, newPassword }),
  authClear: (password) => ipcRenderer.invoke('auth:clear', password),

  /* 配置与自动保存 */
  configGet: (key) => ipcRenderer.invoke('config:get', key),
  configSet: (key, value) => ipcRenderer.invoke('config:set', key, value),
  autosaveLoad: () => ipcRenderer.invoke('autosave:load'),
  autosaveSave: (data) => ipcRenderer.invoke('autosave:save', data),

  /* 本地文件 */
  readFile: (filePath) => ipcRenderer.invoke('file:read', filePath),
  writeFile: (filePath, base64) => ipcRenderer.invoke('file:write', filePath, base64),
  readStyles: (filePath) => ipcRenderer.invoke('file:read-styles', filePath),
  saveDialog: (options) => ipcRenderer.invoke('dialog:save', options),
  openDialog: (options) => ipcRenderer.invoke('dialog:open', options),
  messageBox: (options) => ipcRenderer.invoke('dialog:message', options),

  /* 应用信息 */
  version: () => ipcRenderer.invoke('app:version'),
  userDataPath: () => ipcRenderer.invoke('app:user-data-path'),
  workspacePath: () => ipcRenderer.invoke('app:workspace-path'),
  openPath: (target) => ipcRenderer.invoke('app:open-path', target),

  /* 打印与 PDF（本地生成，不联网） */
  printDocument: (html, options) => ipcRenderer.invoke('print:document',
    typeof html === 'string' ? Object.assign({ html }, options || {}) : html),
  exportPdf: (html, filePath, options) => ipcRenderer.invoke('pdf:export',
    Object.assign({ html, filePath }, options || {})),

  /* 主进程主动通知渲染进程：双击文件打开 */
  onOpenFile: (callback) => {
    ipcRenderer.on('app:open-file', (event, filePath) => callback(filePath));
  },

  /* 退出前的未保存提醒：同步脏标记、请求保存、回报结果 */
  setDirty: (value) => ipcRenderer.invoke('app:set-dirty', !!value),
  onSaveThenClose: (callback) => {
    ipcRenderer.on('app:save-then-close', () => callback());
  },
  closeDecision: (payload) => ipcRenderer.invoke('app:close-decision', payload || {})
});
