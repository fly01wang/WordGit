'use strict';

const { app, BrowserWindow, ipcMain, dialog, shell, Menu } = require('electron');
const fs = require('fs');
const os = require('os');
const http = require('http');
const path = require('path');
const { WordRepo } = require('../core/repository');
const { parseFlatOpc, parseDocxBuffer } = require('../core/docx');
const { DraftPoller } = require('./draft-poller');
const {
  addWatchedFolder,
  startGuiHeartbeat,
  clearGuiHeartbeat,
  ensureBackgroundWatcher,
  setupLoginAutostart,
  runWatchOnly,
} = require('./background-watcher');

const APP_NAME = 'WordGit';
const WATCH_ONLY = process.argv.includes('--watch-only');
const watchStateArg = process.argv.find(a => a.startsWith('--watch-state-dir='));
let WATCH_STATE_DIR = (watchStateArg ? watchStateArg.slice('--watch-state-dir='.length) : '')
  || process.env.WORDGIT_WATCH_STATE_DIR || process.env.WORDGIT_USER_DATA || null;
if (WATCH_ONLY) {
  try {
    // Keep Electron's own profile separate so the headless watcher never locks
    // the GUI's userData directory.
    WATCH_STATE_DIR = WATCH_STATE_DIR || app.getPath('userData');
    app.setPath('userData', path.join(WATCH_STATE_DIR, 'watch-only-profile'));
    app.disableHardwareAcceleration();
  } catch (_) { /* ignore */ }
}
const RENDERER_ROOT = path.join(__dirname, '..', 'renderer');
const STATIC_MIME = {
  '.html': 'text/html; charset=utf-8',
  '.js': 'application/javascript; charset=utf-8',
  '.mjs': 'application/javascript; charset=utf-8',
  '.css': 'text/css; charset=utf-8',
  '.json': 'application/json; charset=utf-8',
  '.png': 'image/png',
  '.jpg': 'image/jpeg',
  '.jpeg': 'image/jpeg',
  '.gif': 'image/gif',
  '.svg': 'image/svg+xml',
  '.ico': 'image/x-icon',
  '.woff2': 'font/woff2',
  '.woff': 'font/woff',
  '.ttf': 'font/ttf',
  '.wasm': 'application/wasm',
};

let mainWindow = null;
let repo = null;
let currentFolder = null;
let rendererServer = null;
let rendererBaseUrl = null;
let settings = { lastWorkspace: null, liveDraftsEnabled: true };
let settingsFile = null;
let poller = null;
let draftStatus = { connected: false, message: '打开 Word 后自动追踪未保存修改', isError: false };
let lastWordDocs = [];

function loadSettings() {
  settingsFile = path.join(app.getPath('userData'), 'settings.json');
  try {
    const data = JSON.parse(fs.readFileSync(settingsFile, 'utf8'));
    if (data && typeof data === 'object') {
      settings = {
        lastWorkspace: typeof data.lastWorkspace === 'string' ? data.lastWorkspace : null,
        // 监听常驻运行，不再允许关闭实时草稿追踪
        liveDraftsEnabled: true,
      };
    }
  } catch (_) {
    // first launch or unreadable settings
  }
}

function saveSettings() {
  try {
    fs.mkdirSync(path.dirname(settingsFile), { recursive: true });
    fs.writeFileSync(settingsFile, JSON.stringify(settings, null, 2), 'utf8');
  } catch (_) { /* non fatal */ }
}

function send(channel, payload) {
  if (mainWindow && !mainWindow.isDestroyed()) {
    mainWindow.webContents.send(channel, payload);
  }
}

function currentState() {
  const files = repo ? repo.listFiles() : [];
  return {
    workspace: repo ? {
      folder: repo.folder,
      name: path.basename(repo.folder) || repo.folder,
      repoDir: repo.repoDir,
    } : null,
    files,
    settings: {
      liveDraftsEnabled: settings.liveDraftsEnabled,
      lastWorkspace: settings.lastWorkspace || null,
    },
    wordStatus: draftStatus,
  };
}

function broadcastState(reason = 'update', extra = {}) {
  send('repo:update', { ...currentState(), reason, ...extra });
}

function applyWordDocs(docs) {
  lastWordDocs = docs || [];
  if (!repo || !settings.liveDraftsEnabled) return;
  const openRels = new Set();
  for (const doc of lastWordDocs) {
    if (!doc || !doc.path) continue;
    const rel = repo.toRel(doc.path);
    if (!rel) continue;
    openRels.add(rel);
    if (doc.xml) {
      repo.updateDraftFromWord(doc.path, !!doc.saved, doc.xml, parseFlatOpc);
    } else if (doc.saved) {
      repo.markDraftClean(doc.path);
    }
  }
  repo.clearDraftsNotOpen(openRels);
}

function isBusyError(err) {
  const code = err && err.code;
  return code === 'EBUSY' || code === 'EPERM' || code === 'EACCES' || code === 'ENOTEMPTY';
}

async function syncDocToWord(absPath, tempPath) {
  try {
    if (!poller) setupPoller();
    if (!poller) return { ok: false, open: false, synced: false, error: 'Word 同步服务不可用' };
    if (poller.stopped) poller.start();
    return await poller.syncToWord(absPath, tempPath, 25000);
  } catch (err) {
    return { ok: false, open: false, synced: false, error: (err && err.message) || 'Word 同步失败' };
  }
}

function isWordPollingActive() {
  const win = mainWindow;
  if (!win || win.isDestroyed()) return false;
  try {
    return win.isVisible() && !win.isMinimized() && win.isFocused();
  } catch (_) {
    return false;
  }
}

function refreshPollerActivity() {
  if (poller) poller.refreshActivity();
}

function setupPoller() {
  poller = new DraftPoller({
    intervalMs: 1600,
    timeoutMs: 9000,
    getWorkspaceFolder: () => currentFolder,
    isActive: isWordPollingActive,
  });
  poller.on('status', status => {
    if (!settings.liveDraftsEnabled) return;
    draftStatus = { connected: !!status.connected, message: status.message, isError: !!status.isError };
    send('word:status', draftStatus);
  });
  poller.on('docs', docs => applyWordDocs(docs));
  if (settings.liveDraftsEnabled) poller.start();
}

async function openWorkspace(folderPath) {
  const resolved = path.resolve(folderPath);
  if (!fs.existsSync(resolved) || !fs.statSync(resolved).isDirectory()) {
    throw new Error('文件夹不存在或已被移动');
  }
  const newRepo = new WordRepo(resolved, { liveDraftsEnabled: settings.liveDraftsEnabled });
  try {
    await newRepo.init();
  } catch (err) {
    newRepo.close();
    throw err;
  }

  const oldRepo = repo;
  if (oldRepo) oldRepo.close();
  repo = newRepo;
  currentFolder = resolved;

  repo.on('update', (evt) => {
    if (repo !== newRepo) return;
    broadcastState(evt.reason || 'update', { rel: evt.rel || null, versionId: evt.versionId || null });
  });
  repo.on('draft', evt => {
    if (repo !== newRepo) return;
    send('draft:update', { ...evt, rel: evt.rel });
  });
  repo.on('watch:error', evt => {
    if (repo !== newRepo) return;
    send('watch:error', evt);
  });

  settings.lastWorkspace = resolved;
  saveSettings();
  try {
    const userDataDir = app.getPath('userData');
    addWatchedFolder(userDataDir, resolved);
    ensureBackgroundWatcher({
      userDataDir,
      isPackaged: app.isPackaged,
      appPath: app.getAppPath(),
      execPath: process.execPath,
    });
    setupLoginAutostart({ isPackaged: app.isPackaged, execPath: process.execPath });
  } catch (_) { /* background watch is best-effort */ }

  if (settings.liveDraftsEnabled) {
    if (!poller) setupPoller();
    else if (poller.stopped) poller.start();
    draftStatus = { connected: false, message: '正在连接 Word，实时草稿会自动出现', isError: false };
    send('word:status', draftStatus);
    applyWordDocs(lastWordDocs);
  }
  broadcastState('workspace');
  return currentState();
}

// Serve the renderer from a loopback-only HTTP server on a random port. The
// bundled DOCX editor engine loads its module/worker assets from the page
// origin, which Chromium only permits over http(s) rather than file://.
function startRendererServer() {
  return new Promise((resolve, reject) => {
    const server = http.createServer((req, res) => {
      try {
        const reqUrl = new URL(req.url, 'http://127.0.0.1');
        let rel = decodeURIComponent(reqUrl.pathname || '/');
        if (rel === '/' || rel === '') rel = '/index.html';
        const filePath = path.normalize(path.join(RENDERER_ROOT, rel));
        if (filePath !== RENDERER_ROOT && !filePath.startsWith(RENDERER_ROOT + path.sep)) {
          res.writeHead(403);
          res.end('Forbidden');
          return;
        }
        if (!fs.existsSync(filePath) || !fs.statSync(filePath).isFile()) {
          res.writeHead(404);
          res.end('Not found');
          return;
        }
        const ext = path.extname(filePath).toLowerCase();
        const data = fs.readFileSync(filePath);
        res.writeHead(200, {
          'Content-Type': STATIC_MIME[ext] || 'application/octet-stream',
          'Cache-Control': 'no-store',
          'X-Content-Type-Options': 'nosniff',
        });
        res.end(data);
      } catch (_) {
        res.writeHead(404);
        res.end('Not found');
      }
    });
    server.on('error', reject);
    server.listen(0, '127.0.0.1', () => {
      rendererServer = server;
      const { port } = server.address();
      rendererBaseUrl = `http://127.0.0.1:${port}/`;
      resolve(rendererBaseUrl);
    });
  });
}

function createWindow() {
  const iconPath = path.join(__dirname, '..', '..', 'assets', 'icon.png');
  mainWindow = new BrowserWindow({
    width: 1460,
    height: 920,
    minWidth: 1120,
    minHeight: 720,
    show: false,
    backgroundColor: '#f2efe7',
    title: APP_NAME,
    icon: fs.existsSync(iconPath) ? iconPath : undefined,
    autoHideMenuBar: true,
    webPreferences: {
      preload: path.join(__dirname, 'preload.js'),
      contextIsolation: true,
      nodeIntegration: false,
      spellcheck: false,
      sandbox: false,
    },
  });
  Menu.setApplicationMenu(null);
  mainWindow.loadURL(rendererBaseUrl + 'index.html' + (process.env.WORDGIT_DEBUG ? '?debug=1' : ''));
  mainWindow.once('ready-to-show', () => {
    mainWindow.show();
  });
  mainWindow.webContents.setWindowOpenHandler(() => ({ action: 'deny' }));
  mainWindow.webContents.on('will-navigate', (event) => event.preventDefault());
  for (const evt of ['focus', 'blur', 'show', 'hide', 'minimize', 'restore', 'move', 'resize']) {
    mainWindow.on(evt, refreshPollerActivity);
  }
  if (process.env.WORDGIT_DEBUG) {
    mainWindow.webContents.on('console-message', (_e, level, message, line, sourceId) => {
      console.log('[renderer]', level, message, sourceId, line);
    });
  }
  mainWindow.on('closed', () => { mainWindow = null; });
}

function registerIpc() {
  ipcMain.handle('app:bootstrap', async () => currentState());

  ipcMain.handle('workspace:choose', async () => {
    const result = await dialog.showOpenDialog(mainWindow, {
      title: '选择要管理的文档文件夹',
      buttonLabel: '开始管理',
      properties: ['openDirectory', 'createDirectory'],
    });
    if (result.canceled || !result.filePaths[0]) return { canceled: true };
    const state = await openWorkspace(result.filePaths[0]);
    return { canceled: false, state };
  });

  ipcMain.handle('workspace:open', async (_event, folder) => {
    const state = await openWorkspace(folder);
    return { ok: true, state };
  });

  ipcMain.handle('workspace:reveal', async () => {
    if (!repo) return false;
    await shell.openPath(repo.folder);
    return true;
  });

  ipcMain.handle('history:get', async (_event, rel) => {
    if (!repo) return null;
    try {
      return repo.getHistory(rel);
    } catch (err) {
      return { error: err.message || '读取版本历史失败' };
    }
  });

  ipcMain.handle('diff:get', async (_event, args) => {
    if (!repo) return { error: '尚未打开工作区' };
    try {
      return repo.getDiff(args.rel, args.fromId, args.toId);
    } catch (err) {
      return { error: err.message || '生成差异失败' };
    }
  });

  ipcMain.handle('doc:checkpoint', async (_event, args) => {
    if (!repo) return { ok: false, error: '尚未打开工作区' };
    try {
      const res = await repo.checkpoint(args.rel, args.message);
      if (res.ok && res.unchanged) {
        return { ok: false, unchanged: true, error: '当前内容与最新版本一致，无需重复保存' };
      }
      if (res.busy) return { ok: false, error: '正在记录上一个版本，请稍候再试' };
      if (res.ok) broadcastState('checkpoint', { rel: args.rel, versionId: res.version && res.version.id });
      return res;
    } catch (err) {
      return { ok: false, error: err.message || '保存检查点失败' };
    }
  });

  ipcMain.handle('doc:restore', async (_event, args) => {
    if (!repo) return { ok: false, error: '尚未打开工作区' };
    try {
      const res = await repo.restore(args.rel, args.versionId);
      if (res.ok) broadcastState('restore', { rel: args.rel, versionId: res.version && res.version.id });
      return res;
    } catch (err) {
      return { ok: false, error: err.message || '恢复版本失败' };
    }
  });

  ipcMain.handle('doc:open', async (_event, rel) => {
    if (!repo) return { ok: false, error: '尚未打开工作区' };
    try {
      const abs = repo.toAbs(rel);
      if (!fs.existsSync(abs)) return { ok: false, error: '文件当前不存在，请先恢复一个历史版本' };
      const err = await shell.openPath(abs);
      if (err) return { ok: false, error: '无法打开文档：' + err };
      return { ok: true };
    } catch (err) {
      return { ok: false, error: err.message || '无法打开文档' };
    }
  });

  ipcMain.handle('editor:load', async (_event, rel) => {
    if (!repo) return { ok: false, error: '尚未打开工作区' };
    try {
      const abs = repo.toAbs(rel);
      if (!fs.existsSync(abs)) return { ok: false, error: '文件当前不存在，请先恢复一个历史版本再编辑' };
      const buf = fs.readFileSync(abs);
      if (!buf.length) return { ok: false, error: '文件是空的，无法编辑' };
      const draft = repo.drafts.get(rel);
      return {
        ok: true,
        rel,
        name: path.basename(rel),
        dataBase64: buf.toString('base64'),
        size: buf.length,
        draftActive: !!(draft && draft.state && draft.state.active),
        wordConnected: !!(draftStatus && draftStatus.connected),
      };
    } catch (err) {
      return { ok: false, error: err.message || '无法读取文档' };
    }
  });

  ipcMain.handle('editor:save', async (_event, args) => {
    if (!repo) return { ok: false, error: '尚未打开工作区' };
    const rel = args && args.rel;
    const b64 = args && args.dataBase64;
    if (!rel || typeof b64 !== 'string' || !b64) return { ok: false, error: '保存参数不完整' };
    let buffer;
    try {
      buffer = Buffer.from(b64, 'base64');
    } catch (_) {
      return { ok: false, error: '导出的文档数据无法解析' };
    }
    if (!buffer.length) return { ok: false, error: '导出的文档为空' };

    let parsed;
    try {
      parsed = parseDocxBuffer(buffer);
    } catch (err) {
      return { ok: false, error: '导出的 Word 内容无效：' + ((err && err.message) || '解析失败') };
    }

    const entry = repo.repo.files[rel];
    if (!entry || !entry.history || !entry.history.length) {
      return { ok: false, error: '当前文档不在版本库中，请先返回并刷新' };
    }
    const latest = entry.history[entry.history.length - 1];
    if (parsed.semanticSig === latest.semanticSig && parsed.layoutSig === latest.layoutSig) {
      return { ok: true, unchanged: true, version: latest, synced: false };
    }
    if (repo.processing && repo.processing.has(rel)) {
      return { ok: false, error: '正在记录上一个版本，请稍候再试' };
    }

    const abs = repo.toAbs(rel);
    const tempPath = path.join(os.tmpdir(), `wordgit-sync-${process.pid}-${Date.now()}-${Math.random().toString(16).slice(2, 8)}.docx`);
    let synced = false;
    let wordWasOpen = false;
    let replacedUnsaved = false;
    try {
      fs.writeFileSync(tempPath, buffer);
      const syncRes = await syncDocToWord(abs, tempPath);
      wordWasOpen = !!(syncRes && syncRes.open);
      if (wordWasOpen) {
        if (syncRes.ok && syncRes.synced) {
          synced = true;
          replacedUnsaved = !!syncRes.replacedUnsaved;
        } else {
          return {
            ok: false,
            error: (syncRes && syncRes.error) || '同步到 Word 失败，请先保存并关闭 Word 中的该文档后再试',
          };
        }
      } else {
        // Word 没有打开这份文档：直接原子写入磁盘（不触发冲突）。
        const tmp = path.join(path.dirname(abs), '.' + path.basename(abs) + '.wordgit-edit.tmp');
        try {
          fs.writeFileSync(tmp, buffer);
          fs.renameSync(tmp, abs);
        } catch (err) {
          try { if (fs.existsSync(tmp)) fs.unlinkSync(tmp); } catch (_) { /* ignore */ }
          if (isBusyError(err)) {
            return { ok: false, error: '文档正被其他程序占用，请关闭 Word 中的该文档后再保存' };
          }
          return { ok: false, error: '写入文档失败：' + ((err && err.message) || '无法写入文件') };
        }
      }

      let res = await repo.processFile(rel, { type: 'auto' });
      for (let i = 0; res && res.busy && i < 4; i++) {
        await new Promise(r => setTimeout(r, 260));
        res = await repo.processFile(rel, { type: 'auto' });
      }
      if (res && res.busy) return { ok: false, error: '正在记录上一个版本，请稍后再保存' };
      broadcastState('editor-save', { rel, versionId: (res && res.version && res.version.id) || null });
      return {
        ok: true,
        unchanged: !!(res && res.unchanged),
        version: (res && res.version) || null,
        synced,
        wordWasOpen,
        replacedUnsaved,
      };
    } catch (err) {
      return { ok: false, error: (err && err.message) || '保存失败' };
    } finally {
      try { if (fs.existsSync(tempPath)) fs.unlinkSync(tempPath); } catch (_) { /* ignore */ }
    }
  });

  ipcMain.handle('doc:reveal', async (_event, rel) => {
    if (!repo) return false;
    try {
      const abs = repo.toAbs(rel);
      if (fs.existsSync(abs)) shell.showItemInFolder(abs);
      else await shell.openPath(path.dirname(abs));
      return true;
    } catch (_) {
      return false;
    }
  });

  ipcMain.handle('settings:update', async (_event, args) => {
    // 监听与 Word 实时草稿现在始终开启，不再接受关闭请求。
    settings.liveDraftsEnabled = true;
    if (repo) repo.setLiveDraftsEnabled(true);
    if (!poller && currentFolder) setupPoller();
    else if (poller && poller.stopped) poller.start();
    return currentState();
  });
}

function runScreenshotHook() {
  const shotPath = process.env.WORDGIT_SCREENSHOT;
  if (!shotPath || !mainWindow) return;
  const scriptPath = process.env.WORDGIT_SCREENSHOT_SCRIPT;
  const delay = Number(process.env.WORDGIT_SCREENSHOT_DELAY || 2400);
  setTimeout(async () => {
    try {
      if (scriptPath && fs.existsSync(scriptPath)) {
        const code = fs.readFileSync(scriptPath, 'utf8');
        let scriptResult = await mainWindow.webContents.executeJavaScript(code, true);
        if (process.env.WORDGIT_DEBUG) console.log('[SCRIPT]', JSON.stringify(scriptResult));
        if (scriptResult && Array.isArray(scriptResult.__wgInput)) {
          for (const act of scriptResult.__wgInput) {
            mainWindow.webContents.sendInputEvent(act);
            await new Promise(r => setTimeout(r, act.delay || 60));
          }
          const script2Path = process.env.WORDGIT_SCREENSHOT_SCRIPT2;
          if (script2Path && fs.existsSync(script2Path)) {
            await new Promise(r => setTimeout(r, Number(process.env.WORDGIT_SCRIPT2_WAIT || 3500)));
            const code2 = fs.readFileSync(script2Path, 'utf8');
            const result2 = await mainWindow.webContents.executeJavaScript(code2, true);
            if (process.env.WORDGIT_DEBUG) console.log('[SCRIPT2]', JSON.stringify(result2));
          }
        }
        await new Promise(r => setTimeout(r, 900));
      }
      const image = await mainWindow.webContents.capturePage();
      fs.mkdirSync(path.dirname(shotPath), { recursive: true });
      fs.writeFileSync(shotPath, image.toPNG());
      if (process.env.WORDGIT_SCREENSHOT_QUIT !== '0') {
        setTimeout(() => app.quit(), 250);
      }
    } catch (err) {
      console.error('[WORDGIT_SCREENSHOT]', err);
      app.exit(1);
    }
  }, delay);
}

let guiHeartbeatTimer = null;

if (WATCH_ONLY) {
  app.whenReady().then(async () => {
    const debug = process.env.WORDGIT_DEBUG === '1';
    const res = await runWatchOnly({
      userDataDir: WATCH_STATE_DIR || app.getPath('userData'),
      log: debug ? (...args) => console.log('[watch]', ...args) : null,
    });
    if (!res || !res.started) {
      app.quit();
    }
  });
} else {
  const gotLock = app.requestSingleInstanceLock();
  if (!gotLock) {
    app.quit();
  } else {
    app.on('second-instance', () => {
      if (mainWindow) {
        if (mainWindow.isMinimized()) mainWindow.restore();
        mainWindow.focus();
      }
    });

    app.whenReady().then(async () => {
      loadSettings();
      const userDataDir = app.getPath('userData');
      guiHeartbeatTimer = startGuiHeartbeat(userDataDir);
      try {
        ensureBackgroundWatcher({
          userDataDir,
          isPackaged: app.isPackaged,
          appPath: app.getAppPath(),
          execPath: process.execPath,
        });
        setupLoginAutostart({ isPackaged: app.isPackaged, execPath: process.execPath });
      } catch (_) { /* background watch is best-effort */ }
      try {
        await startRendererServer();
      } catch (err) {
        console.error('无法启动本地界面服务', err);
      }
      registerIpc();
      createWindow();

      mainWindow.webContents.once('did-finish-load', async () => {
        const forced = process.env.WORDGIT_OPEN_FOLDER;
        const target = forced || settings.lastWorkspace;
        if (target && fs.existsSync(target)) {
          try {
            await openWorkspace(target);
          } catch (err) {
            send('watch:error', { rel: null, message: '无法打开上次的文件夹：' + (err.message || '') });
            broadcastState('workspace-error');
          }
        }
      });

      if (process.env.WORDGIT_SCREENSHOT) runScreenshotHook();
    });

    app.on('activate', () => {
      if (BrowserWindow.getAllWindows().length === 0) createWindow();
    });

    app.on('window-all-closed', () => {
      app.quit();
    });

    app.on('before-quit', () => {
      if (poller) poller.stop();
      if (repo) repo.close();
      repo = null;
      if (rendererServer) {
        try { rendererServer.close(); } catch (_) { /* ignore */ }
        rendererServer = null;
      }
      if (guiHeartbeatTimer) {
        clearInterval(guiHeartbeatTimer);
        guiHeartbeatTimer = null;
        try { clearGuiHeartbeat(app.getPath('userData')); } catch (_) { /* ignore */ }
      }
    });
  }
}