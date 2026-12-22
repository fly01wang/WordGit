'use strict';

const fs = require('fs');
const path = require('path');
const { spawnSync } = require('child_process');
const { WordRepo } = require('../core/repository');

const CONFIG_FILE = 'background-watch.json';
const HEARTBEAT_FILE = 'gui-heartbeat.json';
const LOCK_FILE = 'background-watch.lock';
const HEARTBEAT_INTERVAL_MS = 1000;
const HEARTBEAT_STALE_MS = 5000;
const WATCH_TICK_MS = 500;

function configPath(userDataDir) { return path.join(userDataDir, CONFIG_FILE); }
function heartbeatPath(userDataDir) { return path.join(userDataDir, HEARTBEAT_FILE); }
function lockPath(userDataDir) { return path.join(userDataDir, LOCK_FILE); }

function readJson(file) {
  try { return JSON.parse(fs.readFileSync(file, 'utf8')); } catch (_) { return null; }
}

function writeJson(file, data) {
  try {
    fs.mkdirSync(path.dirname(file), { recursive: true });
    fs.writeFileSync(file, JSON.stringify(data, null, 2), 'utf8');
  } catch (_) { /* non fatal */ }
}

function pidAlive(pid) {
  if (!pid || !Number.isFinite(pid)) return false;
  try { process.kill(pid, 0); return true; } catch (err) {
    return err && err.code === 'EPERM';
  }
}

function loadWatchConfig(userDataDir) {
  const data = readJson(configPath(userDataDir));
  const folders = Array.isArray(data && data.folders)
    ? data.folders.filter(f => typeof f === 'string' && f.trim())
    : [];
  return { folders: Array.from(new Set(folders.map(f => path.resolve(f)))) };
}

function addWatchedFolder(userDataDir, folder) {
  if (!folder) return null;
  const resolved = path.resolve(folder);
  const cfg = loadWatchConfig(userDataDir);
  if (!cfg.folders.some(f => f.toLowerCase() === resolved.toLowerCase())) {
    cfg.folders.push(resolved);
    writeJson(configPath(userDataDir), cfg);
  }
  return cfg;
}

function writeGuiHeartbeat(userDataDir) {
  writeJson(heartbeatPath(userDataDir), { pid: process.pid, ts: Date.now() });
}

function clearGuiHeartbeat(userDataDir) {
  try { fs.unlinkSync(heartbeatPath(userDataDir)); } catch (_) { /* ignore */ }
}

function isGuiAlive(userDataDir) {
  const hb = readJson(heartbeatPath(userDataDir));
  if (!hb || !hb.ts) return false;
  if (Date.now() - hb.ts > HEARTBEAT_STALE_MS) return false;
  if (hb.pid && hb.pid !== process.pid && !pidAlive(hb.pid)) return false;
  return true;
}

function startGuiHeartbeat(userDataDir) {
  writeGuiHeartbeat(userDataDir);
  const timer = setInterval(() => writeGuiHeartbeat(userDataDir), HEARTBEAT_INTERVAL_MS);
  if (timer.unref) timer.unref();
  return timer;
}

function getWatcherLock(userDataDir) {
  return readJson(lockPath(userDataDir));
}

function isWatcherRunning(userDataDir) {
  const lock = getWatcherLock(userDataDir);
  return !!(lock && pidAlive(lock.pid));
}

function acquireWatcherLock(userDataDir) {
  const lock = getWatcherLock(userDataDir);
  if (lock && lock.pid !== process.pid && pidAlive(lock.pid)) return false;
  writeJson(lockPath(userDataDir), { pid: process.pid, startedAt: Date.now() });
  return true;
}

function releaseWatcherLock(userDataDir) {
  const lock = getWatcherLock(userDataDir);
  if (lock && lock.pid === process.pid) {
    try { fs.unlinkSync(lockPath(userDataDir)); } catch (_) { /* ignore */ }
  }
}

const psQuote = s => "'" + String(s).replace(/'/g, "''") + "'";

function ensureBackgroundWatcher(opts) {
  const { userDataDir, isPackaged, appPath, execPath } = opts;
  if (process.env.WORDGIT_DISABLE_BACKGROUND_WATCH === '1') return false;
  if (isWatcherRunning(userDataDir)) return true;
  try {
    const cmdArgs = isPackaged
      ? ['--watch-only']
      : [appPath, '--watch-only'];
    cmdArgs.push('--watch-state-dir=' + userDataDir);
    // Start through WMI so the watcher is not inside the GUI Electron process
    // tree/job (otherwise Windows terminates it when the GUI exits).
    const cmdLine = [execPath, ...cmdArgs].map(a => '"' + String(a).replace(/"/g, '\\"') + '"').join(' ');
    let workDir = path.dirname(execPath);
    try {
      if (!isPackaged && appPath && fs.statSync(appPath).isDirectory()) workDir = appPath;
    } catch (_) { /* fall back to executable directory */ }
    const script = `$r = Invoke-CimMethod -ClassName Win32_Process -MethodName Create -Arguments @{ CommandLine = ${psQuote(cmdLine)}; CurrentDirectory = ${psQuote(workDir)} }; if ($null -eq $r -or $r.ReturnValue -ne 0) { exit 1 }`;
    const encoded = Buffer.from(script, 'utf16le').toString('base64');
    const helper = spawnSync('powershell.exe', ['-NoProfile', '-NonInteractive', '-WindowStyle', 'Hidden', '-EncodedCommand', encoded], {
      windowsHide: true,
      stdio: 'ignore',
      timeout: 8000,
    });
    return helper.status === 0;
  } catch (_) {
    return false;
  }
}

function setupLoginAutostart(opts) {
  const { isPackaged, execPath } = opts;
  if (process.env.WORDGIT_DISABLE_BACKGROUND_WATCH === '1') return;
  if (process.env.WORDGIT_NO_AUTOSTART === '1') return;
  if (!isPackaged) return;
  try {
    const { app } = require('electron');
    app.setLoginItemSettings({
      openAtLogin: true,
      path: execPath,
      args: ['--watch-only'],
    });
  } catch (_) { /* best effort */ }
}

/**
 * Headless watcher process (`--watch-only`). Keeps watching every recorded
 * workspace while the GUI is closed; pauses its own repositories while the GUI
 * is alive (the GUI has its own live watcher and drafts).
 */
function runWatchOnly(opts) {
  const { userDataDir, log } = opts;
  const logFn = log || (() => {});
  if (!acquireWatcherLock(userDataDir)) {
    return Promise.resolve(false);
  }

  const repos = new Map(); // folder -> WordRepo
  let applying = false;
  let lastFoldersKey = '';

  const closeAll = () => {
    for (const repo of repos.values()) {
      try { repo.close(); } catch (_) { /* ignore */ }
    }
    repos.clear();
  };

  const syncRepos = async () => {
    if (applying) return;
    applying = true;
    try {
      if (isGuiAlive(userDataDir)) {
        if (repos.size) {
          closeAll();
          logFn('paused: GUI alive');
        }
        return;
      }
      const cfg = loadWatchConfig(userDataDir);
      const wanted = cfg.folders.filter(f => {
        try { return fs.existsSync(f) && fs.statSync(f).isDirectory(); } catch (_) { return false; }
      });
      const key = wanted.join('|').toLowerCase();
      if (key === lastFoldersKey && repos.size === wanted.length) return;
      for (const [folder, repo] of Array.from(repos.entries())) {
        if (!wanted.some(f => f.toLowerCase() === folder.toLowerCase())) {
          try { repo.close(); } catch (_) { /* ignore */ }
          repos.delete(folder);
        }
      }
      for (const folder of wanted) {
        if (repos.has(folder)) continue;
        try {
          const repo = new WordRepo(folder, { liveDraftsEnabled: false });
          await repo.init();
          repo.on('update', evt => logFn('update ' + folder + ' ' + (evt && evt.rel || '')));
          repos.set(folder, repo);
          logFn('watching ' + folder);
        } catch (err) {
          logFn('failed ' + folder + ': ' + (err && err.message));
        }
      }
      lastFoldersKey = key;
    } finally {
      applying = false;
    }
  };

  const timer = setInterval(() => { syncRepos().catch(() => {}); }, WATCH_TICK_MS);
  syncRepos().catch(() => {});

  const shutdown = () => {
    clearInterval(timer);
    closeAll();
    releaseWatcherLock(userDataDir);
  };

  try {
    const { app } = require('electron');
    app.on('before-quit', shutdown);
    process.on('exit', shutdown);
    process.on('SIGINT', () => { shutdown(); app.quit(); });
    process.on('SIGTERM', () => { shutdown(); app.quit(); });
  } catch (_) { /* ignore */ }

  return Promise.resolve(true).then(v => ({ started: v, timer, shutdown }));
}

module.exports = {
  addWatchedFolder,
  loadWatchConfig,
  startGuiHeartbeat,
  clearGuiHeartbeat,
  isGuiAlive,
  ensureBackgroundWatcher,
  setupLoginAutostart,
  runWatchOnly,
  isWatcherRunning,
  getWatcherLock,
};