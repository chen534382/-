/**
 * main.js —— Electron 主进程
 * ------------------------------------------------------------
 * 职责：
 *   1. 创建与管理窗口
 *   2. 本地配置 / 密码锁 / 自动保存文件的读写
 *   3. 系统文件对话框与文件读写（渲染进程通过 preload 安全调用）
 *
 * 说明：
 *   - 本程序所有数据都保存在本机 userData 目录或用户指定的路径，
 *     不会向任何第三方服务器发送数据。
 *   - 密码锁采用 SHA-256 + 随机盐的简易校验，定位是“防误开/防随手翻看”，
 *     不是高安全加密，请勿用于保护敏感机密数据。
 */

'use strict';

const { app, BrowserWindow, ipcMain, dialog, Menu, shell } = require('electron');
const path = require('path');
const fs = require('fs');
const crypto = require('crypto');
const styleReader = require('./style-reader');

/* ------------------------------------------------------------------ */
/* 本地存储路径                                                        */
/* ------------------------------------------------------------------ */
const userDir = app.getPath('userData');
const configFile = path.join(userDir, 'config.json');
const autosaveFile = path.join(userDir, 'autosave.json');

/** 默认配置：只在第一次启动时写入 */
const defaultConfig = {
  salt: '',            // 密码盐（随机生成）
  passwordHash: '',    // 密码哈希，为空表示未设置密码
  recentFiles: [],     // 最近打开的文件（最多 10 个）
  lastFile: '',        // 上次打开的文件
  autoSave: true,      // 是否开启本地自动保存
  workspaceDir: ''     // 默认工作区路径，为空时自动使用“当前文件夹”
};

/**
 * 默认工作区 = 当前文件夹。
 * 打包后为 exe 所在目录（桌面\表格工具\local-sheet）；
 * 源码运行时为本项目的根目录。用户可在配置中覆盖。
 */
function defaultWorkspaceDir() {
  return app.isPackaged ? path.dirname(app.getPath('exe')) : __dirname;
}

function getWorkspaceDir() {
  const custom = String(config.workspaceDir || '');
  if (custom && fs.existsSync(custom)) return custom;
  return defaultWorkspaceDir();
}

let config = Object.assign({}, defaultConfig);

/** 读取本地配置 */
function loadConfig() {
  try {
    if (fs.existsSync(configFile)) {
      config = Object.assign({}, defaultConfig, JSON.parse(fs.readFileSync(configFile, 'utf8')));
    }
  } catch (err) {
    console.warn('[LocalSheet] 读取配置失败，使用默认配置：', err.message);
  }
  if (!config.salt) {
    config.salt = crypto.randomBytes(16).toString('hex');
    saveConfig();
  }
}

/** 保存本地配置 */
function saveConfig() {
  try {
    fs.mkdirSync(userDir, { recursive: true });
    fs.writeFileSync(configFile, JSON.stringify(config, null, 2), 'utf8');
  } catch (err) {
    console.error('[LocalSheet] 保存配置失败：', err.message);
  }
}

/** 计算密码哈希：salt + '|' + 明文密码 */
function hashPassword(plain) {
  return crypto.createHash('sha256')
    .update(config.salt + '|' + String(plain || ''))
    .digest('hex');
}

loadConfig();

/* ------------------------------------------------------------------ */
/* 窗口管理                                                            */
/* ------------------------------------------------------------------ */
let mainWindow = null;
let documentDirty = false;   // 由渲染进程同步：工作簿是否有未保存改动
let closePending = false;    // 退出确认弹窗正在等待用户选择
let forceClose = false;      // 用户已确认，允许真正关闭
let closeTimer = null;

function createWindow() {
  mainWindow = new BrowserWindow({
    width: 1400,
    height: 860,
    minWidth: 960,
    minHeight: 620,
    show: true,
    backgroundColor: '#f5f6f8',
    title: '本地表格',
    webPreferences: {
      preload: path.join(__dirname, 'preload.js'),
      contextIsolation: true,   // 安全隔离，渲染进程无法直接访问 Node
      nodeIntegration: false,
      sandbox: false,
      spellcheck: false,
      webSecurity: true
    }
  });

  // 使用自绘菜单栏，隐藏 Electron 默认菜单，界面更统一
  Menu.setApplicationMenu(null);

  mainWindow.loadFile(path.join(__dirname, 'src', 'index.html'));

  // 支持双击 .xlsx/.csv 文件时把路径传给渲染进程打开
  mainWindow.webContents.on('did-finish-load', () => {
    const fileArg = process.argv.find(a => /\.(xlsx|xlsm|csv)$/i.test(a));
    if (fileArg) {
      mainWindow.webContents.send('app:open-file', path.resolve(fileArg));
    }
  });

  mainWindow.on('closed', () => { mainWindow = null; });

  // 退出前询问是否保存：渲染进程通过 app:set-dirty 同步改动状态
  mainWindow.on('close', async (event) => {
    if (forceClose || !documentDirty) return;
    event.preventDefault();
    if (closePending) return;
    closePending = true;
    try {
      const result = await dialog.showMessageBox(mainWindow, {
        type: 'question',
        title: '未保存的更改',
        message: '当前工作簿有未保存的更改，是否保存后退出？',
        detail: '“保存并退出”会写入本地 xlsx 文件；“不保存退出”将放弃本次改动。',
        buttons: ['保存并退出', '不保存退出', '取消'],
        defaultId: 0,
        cancelId: 2,
        noLink: true
      });
      if (result.response === 2) {
        closePending = false;                      // 取消：继续留在程序里
        return;
      }
      if (result.response === 1) {
        closePending = false;
        forceClose = true;
        if (mainWindow && !mainWindow.isDestroyed()) mainWindow.close();
        return;
      }
      // 保存并退出：交给渲染进程执行保存（可能需要选择保存路径）
      closeTimer = setTimeout(() => { closePending = false; }, 60000);
      if (mainWindow && !mainWindow.isDestroyed()) {
        mainWindow.webContents.send('app:save-then-close');
      } else {
        closePending = false;
      }
    } catch (err) {
      closePending = false;
    }
  });
}

// 单实例：重复启动时把文件路径转发给已有窗口
const gotLock = app.requestSingleInstanceLock();
if (!gotLock) {
  app.quit();
} else {
  app.on('second-instance', (event, argv) => {
    if (mainWindow) {
      if (mainWindow.isMinimized()) mainWindow.restore();
      mainWindow.focus();
      const fileArg = argv.find(a => /\.(xlsx|xlsm|csv)$/i.test(a));
      if (fileArg) mainWindow.webContents.send('app:open-file', path.resolve(fileArg));
    }
  });

  app.whenReady().then(() => {
    createWindow();
    app.on('activate', () => {
      if (BrowserWindow.getAllWindows().length === 0) createWindow();
    });
  });
}

app.on('window-all-closed', () => {
  if (process.platform !== 'darwin') app.quit();
});

/* ------------------------------------------------------------------ */
/* IPC：密码锁                                                          */
/* ------------------------------------------------------------------ */
ipcMain.handle('auth:state', () => ({
  locked: !!config.passwordHash,
  hasPassword: !!config.passwordHash
}));

ipcMain.handle('auth:check', (event, plain) => ({
  ok: !!config.passwordHash && hashPassword(plain) === config.passwordHash
}));

ipcMain.handle('auth:set', (event, payload) => {
  const { oldPassword = '', newPassword = '' } = payload || {};
  if (!newPassword) return { ok: false, msg: '新密码不能为空' };
  if (config.passwordHash && hashPassword(oldPassword) !== config.passwordHash) {
    return { ok: false, msg: '原密码不正确' };
  }
  config.passwordHash = hashPassword(newPassword);
  saveConfig();
  return { ok: true, msg: '密码已设置' };
});

ipcMain.handle('auth:clear', (event, plain) => {
  if (!config.passwordHash) return { ok: true, msg: '当前未设置密码' };
  if (hashPassword(plain) !== config.passwordHash) return { ok: false, msg: '密码不正确' };
  config.passwordHash = '';
  saveConfig();
  return { ok: true, msg: '已移除密码' };
});

/* ------------------------------------------------------------------ */
/* IPC：配置 / 自动保存                                                 */
/* ------------------------------------------------------------------ */
ipcMain.handle('config:get', (event, key) => config[key]);
ipcMain.handle('config:set', (event, key, value) => {
  config[key] = value;
  saveConfig();
  return true;
});

/* ------------------------------------------------------------------ */
/* IPC：退出前的未保存确认                                              */
/* ------------------------------------------------------------------ */
ipcMain.handle('app:set-dirty', (event, value) => {
  documentDirty = !!value;
  return true;
});

ipcMain.handle('app:close-decision', (event, payload) => {
  if (closeTimer) { clearTimeout(closeTimer); closeTimer = null; }
  closePending = false;
  if (payload && payload.saved) {
    forceClose = true;
    if (mainWindow && !mainWindow.isDestroyed()) mainWindow.close();
  } else if (mainWindow && !mainWindow.isDestroyed()) {
    // 保存被取消或失败：留在程序里，避免误丢数据
    dialog.showMessageBox(mainWindow, {
      type: 'info',
      title: '已取消退出',
      message: '文件尚未保存，已取消退出。可继续编辑，或手动保存后再退出。',
      buttons: ['知道了'],
      noLink: true
    }).catch(() => {});
  }
  return true;
});

ipcMain.handle('autosave:load', () => {
  try {
    if (fs.existsSync(autosaveFile)) {
      return JSON.parse(fs.readFileSync(autosaveFile, 'utf8'));
    }
  } catch (err) {
    console.warn('[LocalSheet] 读取自动保存失败：', err.message);
  }
  return null;
});

ipcMain.handle('autosave:save', (event, data) => {
  try {
    fs.mkdirSync(userDir, { recursive: true });
    fs.writeFileSync(autosaveFile, JSON.stringify(data), 'utf8');
    return true;
  } catch (err) {
    console.error('[LocalSheet] 自动保存失败：', err.message);
    return false;
  }
});

/* ------------------------------------------------------------------ */
/* IPC：文件读写与对话框（全部为本地操作）                              */
/* ------------------------------------------------------------------ */

/** 读取本地文件，返回 base64 字符串 */
ipcMain.handle('file:read', async (event, filePath) => {
  try {
    const buf = fs.readFileSync(filePath);
    return { ok: true, data: buf.toString('base64') };
  } catch (err) {
    return { ok: false, error: err.message };
  }
});

/** 写入本地文件，接收 base64 字符串 */
ipcMain.handle('file:write', async (event, filePath, base64) => {
  try {
    fs.mkdirSync(path.dirname(filePath), { recursive: true });
    fs.writeFileSync(filePath, Buffer.from(base64, 'base64'));
    return { ok: true };
  } catch (err) {
    return { ok: false, error: err.message };
  }
});

/**
 * 读取 xlsx 单元格样式（开源版 xlsx-js-style 只读填充色，
 * 这里用 Node 内置 zlib 解析 styles.xml 补全字体/对齐/边框）。
 */
ipcMain.handle('file:read-styles', async (event, filePath) => {
  try {
    return { ok: true, data: styleReader.readStyles(filePath) };
  } catch (err) {
    return { ok: false, error: err.message };
  }
});

ipcMain.handle('dialog:save', async (event, options) => {
  if (!mainWindow) return { canceled: true };
  const opts = Object.assign({}, options || {});
  // 统一落在“当前文件夹”（默认工作区）：相对文件名也解析到工作区
  if (!opts.defaultPath) opts.defaultPath = path.join(getWorkspaceDir(), '工作簿.xlsx');
  else if (!path.isAbsolute(opts.defaultPath)) opts.defaultPath = path.join(getWorkspaceDir(), opts.defaultPath);
  return dialog.showSaveDialog(mainWindow, opts);
});

ipcMain.handle('dialog:open', async (event, options) => {
  if (!mainWindow) return { canceled: true };
  const opts = Object.assign({}, options || {});
  if (!opts.defaultPath) opts.defaultPath = getWorkspaceDir();
  else if (!path.isAbsolute(opts.defaultPath)) opts.defaultPath = path.join(getWorkspaceDir(), opts.defaultPath);
  return dialog.showOpenDialog(mainWindow, opts);
});

ipcMain.handle('dialog:message', async (event, options) => {
  if (!mainWindow) return { response: 0 };
  return dialog.showMessageBox(mainWindow, options || {});
});

ipcMain.handle('app:version', () => app.getVersion());
ipcMain.handle('app:user-data-path', () => userDir);

/* ------------------------------------------------------------------ */
/* IPC：默认工作区 / 打印 / PDF                                         */
/* ------------------------------------------------------------------ */

ipcMain.handle('app:workspace-path', () => ({
  path: getWorkspaceDir(),
  custom: !!config.workspaceDir
}));

ipcMain.handle('app:open-path', async (event, target) => {
  const result = await shell.openPath(target || getWorkspaceDir());
  return { ok: !result, error: result };
});

/**
 * 用一个隐藏窗口承载“打印专用 HTML”，避免把工具栏/网格控件打印进去。
 * HTML 由渲染进程根据当前工作簿生成，内容全部来自本地。
 */
async function openPrintWindow(html) {
  const win = new BrowserWindow({
    show: false,
    width: 900,
    height: 1200,
    webPreferences: {
      nodeIntegration: false,
      contextIsolation: true,
      sandbox: false
    }
  });
  await new Promise((resolve, reject) => {
    win.webContents.once('did-finish-load', resolve);
    win.webContents.once('did-fail-load', (code, desc) => reject(new Error(desc)));
    win.loadURL('data:text/html;charset=utf-8,' + encodeURIComponent(String(html || '')));
  });
  return win;
}

/** 打印当前工作簿（打开系统打印对话框） */
ipcMain.handle('print:document', async (event, payload) => {
  // 兼容旧调用：payload 可以是 HTML 字符串，也可以是 { html, pageSize, landscape }
  const input = (payload && typeof payload === 'object') ? payload : { html: payload };
  const html = input.html;
  const pageSize = /^(A3|A4|A5|B4|B5|Letter|Legal|Tabloid)$/i.test(input.pageSize || '') ? input.pageSize : 'A4';
  const landscape = !!input.landscape;
  let win = null;
  try {
    win = await openPrintWindow(html);
    return await new Promise(resolve => {
      win.webContents.print({ printBackground: true, silent: false, pageSize, landscape }, (success, reason) => {
        resolve({ ok: !!success, error: reason || '' });
      });
    });
  } catch (err) {
    return { ok: false, error: err.message };
  } finally {
    if (win && !win.isDestroyed()) win.close();
  }
});

/** 导出当前工作簿为 PDF（纯本地生成，无第三方服务） */
ipcMain.handle('pdf:export', async (event, payload) => {
  const { html, filePath } = payload || {};
  if (!filePath) return { ok: false, error: '未指定保存路径' };
  const pageSize = /^(A3|A4|A5|B4|B5|Letter|Legal|Tabloid)$/i.test(payload.pageSize || '') ? payload.pageSize : 'A4';
  const landscape = !!payload.landscape;
  let win = null;
  try {
    win = await openPrintWindow(html);
    const pdf = await win.webContents.printToPDF({
      printBackground: true,
      pageSize,
      landscape,
      marginsType: 0
    });
    fs.mkdirSync(path.dirname(filePath), { recursive: true });
    fs.writeFileSync(filePath, pdf);
    return { ok: true };
  } catch (err) {
    return { ok: false, error: err.message };
  } finally {
    if (win && !win.isDestroyed()) win.close();
  }
});
