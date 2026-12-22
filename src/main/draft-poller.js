'use strict';

const { spawn } = require('child_process');
const readline = require('readline');
const path = require('path');
const { EventEmitter } = require('events');

const BRIDGE_SCRIPT = String.raw`
$ErrorActionPreference = 'Stop'
[Console]::InputEncoding = New-Object System.Text.UTF8Encoding($false)
[Console]::OutputEncoding = New-Object System.Text.UTF8Encoding($false)
$OutputEncoding = [Console]::OutputEncoding

Add-Type -TypeDefinition @"
using System;
using System.Collections.Generic;
using System.Runtime.InteropServices;
using System.Runtime.InteropServices.ComTypes;

public static class WordGitRot {
    [StructLayout(LayoutKind.Sequential)]
    struct POINT { public int X; public int Y; }

    [DllImport("ole32.dll", PreserveSig = false)]
    static extern void GetRunningObjectTable(int reserved, out IRunningObjectTable prot);
    [DllImport("ole32.dll", PreserveSig = false)]
    static extern void CreateBindCtx(int reserved, out IBindCtx ppbc);
    [DllImport("user32.dll")]
    static extern bool GetCursorPos(out POINT lpPoint);
    [DllImport("user32.dll")]
    static extern IntPtr WindowFromPoint(POINT point);
    [DllImport("user32.dll")]
    static extern uint GetWindowThreadProcessId(IntPtr hWnd, out uint processId);

    // True when the mouse pointer is hovering over a Microsoft Word window.
    // The bridge skips COM polling in that case so Word's UI thread is never
    // interrupted while the user points at or works inside Word.
    public static bool IsCursorOverWord() {
        try {
            POINT p;
            if (!GetCursorPos(out p)) return false;
            IntPtr h = WindowFromPoint(p);
            if (h == IntPtr.Zero) return false;
            uint pid;
            GetWindowThreadProcessId(h, out pid);
            if (pid == 0) return false;
            using (var proc = System.Diagnostics.Process.GetProcessById((int)pid)) {
                return string.Equals(proc.ProcessName, "WINWORD", StringComparison.OrdinalIgnoreCase);
            }
        } catch {
            return false;
        }
    }

    public static List<object> Documents() {
        var result = new List<object>();
        IRunningObjectTable rot;
        GetRunningObjectTable(0, out rot);
        IEnumMoniker enumMoniker;
        rot.EnumRunning(out enumMoniker);
        var monikers = new IMoniker[1];
        var fetched = IntPtr.Zero;
        IBindCtx bindCtx;
        CreateBindCtx(0, out bindCtx);
        while (enumMoniker.Next(1, monikers, fetched) == 0) {
            try {
                object obj;
                rot.GetObject(monikers[0], out obj);
                if (obj != null) {
                    string tn = obj.GetType().FullName ?? "";
                    if (tn.IndexOf("Word.Document", StringComparison.OrdinalIgnoreCase) >= 0) {
                        result.Add(obj);
                    }
                }
            } catch {
            }
        }
        return result;
    }
}
"@

[Console]::Out.WriteLine('{"type":"ready"}')
[Console]::Out.Flush()

while ($true) {
  $line = [Console]::In.ReadLine()
  if ($null -eq $line) { break }
  if ($line -eq 'exit') { break }

  $folder = ''
  $parts = $line.Split([char]9, 2)
  if ($parts.Length -gt 0 -and $parts[0] -eq 'sync') {
    $syncResult = @{ type = 'sync'; ok = $false; open = $false; synced = $false; error = '' }
    try {
      $rawParts = $line.Split([char]9)
      $targetPath = [Text.Encoding]::UTF8.GetString([Convert]::FromBase64String($rawParts[1]))
      $tempPath = [Text.Encoding]::UTF8.GetString([Convert]::FromBase64String($rawParts[2]))
      $targetFull = [IO.Path]::GetFullPath($targetPath)
      $target = $null
      foreach ($doc in [WordGitRot]::Documents()) {
        try {
          if (([string]$doc.FullName) -ieq $targetFull) { $target = $doc; break }
        } catch {}
      }
      if (-not $target) {
        try {
          $word = [Runtime.InteropServices.Marshal]::GetActiveObject('Word.Application')
          foreach ($doc in $word.Documents) {
            try {
              if (([string]$doc.FullName) -ieq $targetFull) { $target = $doc; break }
            } catch {}
          }
        } catch {}
      }
      if (-not $target) {
        $syncResult.ok = $true
        $syncResult.open = $false
        $syncResult.synced = $false
      } else {
        $syncResult.open = $true
        $app = $null
        try { $app = $target.Application } catch {}
        if (-not $app) { throw 'Word 文档没有可用的 Application 对象' }
        $prevAlerts = $null
        try { $prevAlerts = $app.DisplayAlerts } catch {}
        try { try { $app.DisplayAlerts = 0 } catch {} } catch {}
        $wasSaved = $false
        try { $wasSaved = [bool]$target.Saved } catch {}
        try {
          # Replace only the main story via InsertFile: no temporary document
          # window is opened, so the user's visible Word window is not activated.
          $target.Content.Text = ''
          $rng = $target.Content
          $rng.InsertFile($tempPath)
          $target.Save()
          $syncResult.ok = $true
          $syncResult.synced = $true
          $syncResult.replacedUnsaved = -not $wasSaved
        } catch {
          $syncResult.error = $_.Exception.Message
        } finally {
          if ($null -ne $prevAlerts) { try { $app.DisplayAlerts = $prevAlerts } catch {} }
        }
      }
    } catch {
      $syncResult.ok = $false
      $syncResult.error = $_.Exception.Message
    }
    try {
      [Console]::Out.WriteLine(($syncResult | ConvertTo-Json -Compress -Depth 4))
      [Console]::Out.Flush()
    } catch {}
    continue
  }

  if ($parts.Length -gt 1 -and $parts[1]) {
    try { $folder = [Text.Encoding]::UTF8.GetString([Convert]::FromBase64String($parts[1])).TrimEnd('\') } catch { $folder = '' }
  }

  $result = @{ type = 'data'; ok = $true; docs = @(); error = '' }
  try {
    if (-not $folder) {
      $result.ok = $true
      $result.docs = @()
    } elseif ([WordGitRot]::IsCursorOverWord()) {
      # Pointer is over Word: skip all Word COM calls this cycle. The previous
      # draft stays visible in the renderer instead of making Word show a busy cursor.
      $result.ok = $true
      $result.skipped = $true
      $result.docs = @()
    } else {
      $prefix = $folder + '\'
      $seen = @{}
      $docs = New-Object System.Collections.ArrayList

      $addDoc = {
        param($doc)
        try {
          $full = [string]$doc.FullName
          if (-not $full) { return }
          if ($full -notmatch '\.(docx|docm)$') { return }
          if (-not $full.StartsWith($prefix, [StringComparison]::OrdinalIgnoreCase)) { return }
          $key = $full.ToLowerInvariant()
          if ($seen.ContainsKey($key)) { return }
          $seen[$key] = $true
          $saved = $false
          try { $saved = [bool]$doc.Saved } catch { $saved = $false }
          $xml = $null
          if (-not $saved) {
            try { $xml = [string]$doc.Range().WordOpenXML } catch { $xml = $null }
          }
          [void]$docs.Add(@{ path = $full; saved = $saved; xml = $xml })
        } catch {}
      }

      $rotDocs = @([WordGitRot]::Documents())
      foreach ($doc in $rotDocs) { & $addDoc $doc }

      # Fallback for setups where a document is exposed only through the active
      # application object rather than the running object table. Only use it when
      # the ROT returned nothing at all: enumerating $word.Documents on every poll
      # forces extra cross-process calls into Word's UI thread.
      if ($rotDocs.Count -eq 0) {
        try {
          $word = [Runtime.InteropServices.Marshal]::GetActiveObject('Word.Application')
          foreach ($doc in $word.Documents) { & $addDoc $doc }
        } catch {}
      }

      $result.ok = $true
      $result.docs = $docs
    }
  } catch {
    $result.ok = $false
    $result.error = $_.Exception.Message
  }

  try {
    $json = $result | ConvertTo-Json -Compress -Depth 6
    [Console]::Out.WriteLine($json)
    [Console]::Out.Flush()
  } catch {
    [Console]::Out.WriteLine('{"type":"data","ok":false,"docs":[],"error":"serialize error"}')
    [Console]::Out.Flush()
  }
}
`;

function powershellPath() {
  const root = process.env.SystemRoot || 'C:\\Windows';
  return path.join(root, 'System32', 'WindowsPowerShell', 'v1.0', 'powershell.exe');
}

class DraftPoller extends EventEmitter {
  constructor(options = {}) {
    super();
    this.intervalMs = options.intervalMs || 1600;
    this.timeoutMs = options.timeoutMs || 9000;
    this.getWorkspaceFolder = options.getWorkspaceFolder || (() => null);
    this.isActive = options.isActive || (() => true);
    this.suspended = false;
    this.stopped = true;
    this._ready = false;
    this.child = null;
    this.rl = null;
    this.inFlight = false;
    this.nextTimer = null;
    this.hardTimer = null;
    this.restartTimer = null;
    this.lastStatusKey = null;
    this._syncQueue = [];
    this._syncCurrent = null;
    this._syncTimer = null;
  }

  _isActiveNow() {
    try { return this.isActive() !== false; } catch (_) { return true; }
  }

  // Pause Word COM polling while the user is working in Word (or any other
  // window). Every cross-process COM call runs on Word's UI thread; polling
  // WordOpenXML while the pointer is over Word makes Windows flicker the
  // busy cursor. Resume with an immediate refresh when the app becomes active.
  refreshActivity() {
    if (this.stopped) return;
    if (this._isActiveNow()) {
      if (this.suspended) {
        this.suspended = false;
        if (this.child && this._ready && !this.inFlight && !this.nextTimer) {
          this._scheduleNext(60);
        }
      }
    } else {
      this.suspended = true;
      if (this.nextTimer) clearTimeout(this.nextTimer);
      this.nextTimer = null;
    }
  }

  _cancelSync(message) {
    if (this._syncTimer) clearTimeout(this._syncTimer);
    this._syncTimer = null;
    const current = this._syncCurrent;
    this._syncCurrent = null;
    if (current) current.resolve({ ok: false, open: false, synced: false, error: message });
    const queued = this._syncQueue.splice(0);
    for (const item of queued) item.resolve({ ok: false, open: false, synced: false, error: message });
  }

  syncToWord(targetPath, tempPath, timeoutMs = 25000) {
    if (process.platform !== 'win32') {
      return Promise.resolve({ ok: false, open: false, synced: false, unsupported: true, error: '实时同步到 Word 仅支持 Windows 版 Microsoft Word' });
    }
    if (this.stopped) this.start();
    return new Promise(resolve => {
      this._syncQueue.push({ targetPath, tempPath, resolve, timeoutMs });
      this._flushSync();
    });
  }

  _flushSync() {
    if (this._syncCurrent || !this._ready || !this.child || !this._syncQueue.length) return;
    const item = this._syncQueue.shift();
    this._syncCurrent = item;
    const enc = s => Buffer.from(String(s), 'utf8').toString('base64');
    try {
      if (!this.child.stdin || this.child.stdin.destroyed || !this.child.stdin.writable) {
        throw new Error('stdin closed');
      }
      this.child.stdin.write(`sync\t${enc(item.targetPath)}\t${enc(item.tempPath)}\n`);
    } catch (_) {
      this._syncCurrent = null;
      item.resolve({ ok: false, open: false, synced: false, error: 'Word 同步通道已断开，请重试' });
      this._flushSync();
      return;
    }
    this._syncTimer = setTimeout(() => {
      if (this._syncCurrent === item) {
        this._syncCurrent = null;
        this._syncTimer = null;
        item.resolve({ ok: false, open: false, synced: false, timedOut: true, error: 'Word 响应超时，请稍后重试' });
        this._flushSync();
      }
    }, item.timeoutMs || 25000);
  }

  start() {
    if (!this.stopped) return;
    if (process.platform !== 'win32') {
      this._emitStatus(false, '实时草稿仅支持 Windows 版 Word', true);
      return;
    }
    this.stopped = false;
    this._spawn();
  }

  stop() {
    this.stopped = true;
    this.suspended = false;
    this._clearTimers();
    this._cancelSync('Word 连接已关闭');
    if (this.rl) {
      try { this.rl.close(); } catch (_) { /* ignore */ }
      this.rl = null;
    }
    if (this.child) {
      const child = this.child;
      this.child = null;
      // Do not write to stdin here: the PowerShell helper may already be exiting,
      // and writing to a closed pipe raises an uncaught EPIPE on Windows.
      try { child.kill(); } catch (_) { /* ignore */ }
    }
    this.inFlight = false;
  }

  _clearTimers() {
    if (this.nextTimer) clearTimeout(this.nextTimer);
    if (this.hardTimer) clearTimeout(this.hardTimer);
    if (this.restartTimer) clearTimeout(this.restartTimer);
    this.nextTimer = null;
    this.hardTimer = null;
    this.restartTimer = null;
  }

  _spawn() {
    this._clearTimers();
    if (this.stopped) return;
    if (this.child) {
      try { this.child.kill(); } catch (_) { /* ignore */ }
      this.child = null;
    }
    const encoded = Buffer.from(BRIDGE_SCRIPT, 'utf16le').toString('base64');
    let child;
    try {
      child = spawn(powershellPath(), [
        '-NoProfile', '-NonInteractive', '-STA', '-ExecutionPolicy', 'Bypass',
        '-EncodedCommand', encoded,
      ], {
        windowsHide: true,
        stdio: ['pipe', 'pipe', 'pipe'],
      });
    } catch (err) {
      this._emitStatus(false, '无法启动 Word 草稿读取服务', true);
      this._scheduleRestart();
      return;
    }
    this.child = child;
    this.inFlight = false;
    this._ready = false;
    // Writing to a pipe whose PowerShell process just exited emits an async EPIPE
    // error on the stream. Without a listener Node treats it as an uncaught
    // exception and Electron shows a main-process error dialog.
    if (child.stdin) {
      child.stdin.on('error', () => {
        if (this.child === child) {
          this.inFlight = false;
          this._ready = false;
        }
      });
    }
    this.rl = readline.createInterface({ input: child.stdout });
    if (child.stdout) child.stdout.on('error', () => { /* pipe closed on exit */ });
    this.rl.on('line', line => this._onLine(line));
    if (child.stderr) child.stderr.on('error', () => { /* pipe closed on exit */ });
    child.stderr.on('data', () => { /* diagnostics intentionally ignored */ });
    child.on('error', () => {
      if (this.child === child) {
        this.child = null;
        this.inFlight = false;
        this._cancelSync('Word 服务连接失败，请先打开 Word 后重试');
        this._emitStatus(false, '无法启动 Word 草稿读取服务', true);
        this._scheduleRestart();
      }
    });
    child.on('exit', () => {
      if (this.child === child) {
        this.child = null;
        this.inFlight = false;
        this._ready = false;
        this._cancelSync('Word 连接已断开，请重试');
        if (!this.stopped) {
          this._emitStatus(false, 'Word 草稿读取服务已断开，正在重连', true);
          this._scheduleRestart();
        }
      }
    });
    this.hardTimer = setTimeout(() => {
      if (this.child === child && !this._ready) {
        try { child.kill(); } catch (_) { /* ignore */ }
      }
    }, 8000);
  }

  _scheduleRestart() {
    if (this.stopped || this.restartTimer) return;
    this.restartTimer = setTimeout(() => {
      this.restartTimer = null;
      if (!this.stopped) this._spawn();
    }, 2500);
  }

  _onLine(line) {
    const text = String(line || '').trim();
    if (!text || text[0] !== '{') return;
    let msg;
    try { msg = JSON.parse(text); } catch (_) { return; }
    if (msg.type === 'ready') {
      this._ready = true;
      if (this.hardTimer) clearTimeout(this.hardTimer);
      this.hardTimer = null;
      this._emitStatus(true, '已连接 Word，正在等待工作区文档');
      this._flushSync();
      this._scheduleNext(200);
      return;
    }
    if (msg.type === 'sync') {
      if (this._syncTimer) clearTimeout(this._syncTimer);
      this._syncTimer = null;
      const current = this._syncCurrent;
      this._syncCurrent = null;
      if (current) current.resolve(msg);
      this._flushSync();
      return;
    }
    if (msg.type === 'data') {
      this.inFlight = false;
      if (this.hardTimer) clearTimeout(this.hardTimer);
      this.hardTimer = null;
      if (msg.ok) {
        if (msg.skipped) {
          this._scheduleNext(this.intervalMs);
          return;
        }
        const docs = Array.isArray(msg.docs) ? msg.docs : [];
        this._emitStatus(true, docs.length ? `正在实时跟踪 ${docs.length} 个打开的文档` : '已连接 Word，打开工作区文档即可追踪草稿');
        this.emit('docs', docs);
      } else {
        const errText = String(msg.error || '');
        const noWord = /0x800401E3|operation unavailable|无效的类字符串|没有注册类|class not registered/i.test(errText);
        this._emitStatus(false, noWord ? '未检测到正在运行的 Word（打开文档后自动追踪）' : '暂时无法读取 Word 窗口');
        this.emit('docs', []);
      }
      this._scheduleNext(this.intervalMs);
    }
  }

  _emitStatus(connected, message, isError = false) {
    const key = connected + '|' + message + '|' + isError;
    if (key === this.lastStatusKey) return;
    this.lastStatusKey = key;
    this.emit('status', { connected, message, isError });
  }

  _scheduleNext(delay) {
    if (this.stopped) return;
    if (this.nextTimer) clearTimeout(this.nextTimer);
    this.nextTimer = null;
    if (!this._isActiveNow()) {
      this.suspended = true;
      return;
    }
    this.suspended = false;
    this.nextTimer = setTimeout(() => {
      this.nextTimer = null;
      this._poll();
    }, delay);
  }

  _poll() {
    if (this.stopped || this.suspended || !this.child || this.inFlight) return;
    if (!this._isActiveNow()) {
      this.suspended = true;
      return;
    }
    let folder = '';
    try { folder = this.getWorkspaceFolder() || ''; } catch (_) { folder = ''; }
    const token = folder ? Buffer.from(String(folder), 'utf8').toString('base64') : '';
    try {
      if (!this.child.stdin || this.child.stdin.destroyed || !this.child.stdin.writable) {
        throw new Error('stdin closed');
      }
      this.inFlight = true;
      this.child.stdin.write('poll' + (token ? '\t' + token : '') + '\n');
    } catch (_) {
      this.inFlight = false;
      return;
    }
    if (this.hardTimer) clearTimeout(this.hardTimer);
    this.hardTimer = setTimeout(() => {
      if (this.inFlight && this.child) {
        this.inFlight = false;
        this._emitStatus(false, 'Word 响应超时，正在重新连接');
        try { this.child.kill(); } catch (_) { /* ignore */ }
      }
    }, this.timeoutMs);
  }
}

module.exports = { DraftPoller };