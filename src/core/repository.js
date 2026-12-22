'use strict';

const fs = require('fs');
const path = require('path');
const crypto = require('crypto');
const AdmZip = require('adm-zip');
const { EventEmitter } = require('events');
const {
  parseDocxBuffer,
  emptyDocument,
  sha256,
  mediaMime,
  BROWSER_IMAGE_RE,
} = require('./docx');
const { diffDocuments } = require('./diff');

const REPO_DIR_NAME = '.wordgit';
const CACHE_VERSION = 2;
const SUPPORTED_RE = /\.(docx|docm)$/i;
const SKIP_DIRS = new Set(['.wordgit', '.git', 'node_modules', '$RECYCLE.BIN', 'System Volume Information']);

function nowIso() {
  return new Date().toISOString();
}

function sleep(ms) {
  return new Promise(resolve => setTimeout(resolve, ms));
}

function isBusyError(err) {
  return err && ['EBUSY', 'EPERM', 'EACCES', 'ENOTEMPTY'].includes(err.code);
}

function shortId(seed) {
  return sha256(seed).slice(0, 7);
}

function formatAutoMessage(diff) {
  if (!diff) return '自动保存';
  const s = diff.summary;
  if (diff.formatOnly || (s.addedChars === 0 && s.removedChars === 0 &&
      s.paragraphsAdded === 0 && s.paragraphsRemoved === 0 &&
      s.paragraphsModified === 0 && s.tablesAdded === 0 &&
      s.tablesRemoved === 0 && s.tablesModified === 0 &&
      (s.imagesAdded || 0) === 0 && (s.imagesRemoved || 0) === 0 && (s.imagesModified || 0) === 0)) {
    return '格式或排版调整';
  }
  const bits = [];
  if (s.addedChars || s.removedChars) bits.push(`+${s.addedChars} −${s.removedChars} 字`);
  if (s.paragraphsAdded) bits.push(`新增 ${s.paragraphsAdded} 段`);
  if (s.paragraphsRemoved) bits.push(`删除 ${s.paragraphsRemoved} 段`);
  if (s.paragraphsModified) bits.push(`修改 ${s.paragraphsModified} 段`);
  if (s.tablesAdded) bits.push(`新增 ${s.tablesAdded} 表`);
  if (s.tablesRemoved) bits.push(`删除 ${s.tablesRemoved} 表`);
  if (s.tablesModified) bits.push(`修改 ${s.tablesModified} 表`);
  if (s.imagesAdded) bits.push(`新增 ${s.imagesAdded} 张图片`);
  if (s.imagesRemoved) bits.push(`删除 ${s.imagesRemoved} 张图片`);
  if (s.imagesModified) bits.push(`替换 ${s.imagesModified} 张图片`);
  if (!bits.length) return '自动保存';
  return '自动保存 · ' + bits.join(' · ');
}

class WordRepo extends EventEmitter {
  constructor(folder, options = {}) {
    super();
    this.folder = path.resolve(folder);
    this.repoDir = path.join(this.folder, REPO_DIR_NAME);
    this.objectsDir = path.join(this.repoDir, 'objects');
    this.cacheDir = path.join(this.repoDir, 'cache');
    this.repoFile = path.join(this.repoDir, 'repo.json');
    this.repo = null;
    this.fileStates = new Map();
    this.processing = new Set();
    this.drafts = new Map();
    this.scanTimer = null;
    this.fsWatcher = null;
    this.fsWatchTimer = null;
    this.scanning = false;
    this.closed = false;
    this.liveDraftsEnabled = options.liveDraftsEnabled !== false;
  }

  // ---------- setup & persistence ----------

  async init() {
    if (!fs.existsSync(this.folder) || !fs.statSync(this.folder).isDirectory()) {
      throw new Error('所选文件夹不存在');
    }
    fs.mkdirSync(this.objectsDir, { recursive: true });
    fs.mkdirSync(this.cacheDir, { recursive: true });
    this._loadRepo();

    const files = this._listDocFiles();
    const seen = new Set(files.map(f => f.rel));
    for (const f of files) {
      const entry = this.repo.files[f.rel];
      if (!entry || !entry.history || !entry.history.length) {
        await this.processFile(f.rel, { type: 'import', message: '初始版本', skipIfUnchanged: false });
      } else {
        if (entry.deletedAt) {
          entry.deletedAt = null;
          this._saveRepo();
        }
        await this.processFile(f.rel, { type: 'auto', silent: true });
      }
      this.fileStates.set(f.rel, {
        mtimeMs: f.mtimeMs,
        size: f.size,
        pending: null,
        missingSince: null,
      });
    }

    for (const rel of Object.keys(this.repo.files)) {
      const entry = this.repo.files[rel];
      if (!entry.history || !entry.history.length) continue;
      if (!seen.has(rel) && !entry.deletedAt) {
        entry.deletedAt = nowIso();
        this._saveRepo();
      }
    }

    this._startWatcher();
    return this.getState();
  }

  close() {
    this.closed = true;
    if (this.scanTimer) clearInterval(this.scanTimer);
    if (this.fsWatcher) {
      try { this.fsWatcher.close(); } catch (_) { /* ignore */ }
    }
    if (this.fsWatchTimer) clearTimeout(this.fsWatchTimer);
    this.scanTimer = null;
    this.fsWatcher = null;
  }

  _loadRepo() {
    if (fs.existsSync(this.repoFile)) {
      try {
        const data = JSON.parse(fs.readFileSync(this.repoFile, 'utf8'));
        if (data && data.files) {
          this.repo = data;
          return;
        }
      } catch (err) {
        // Keep the damaged repository aside rather than silently overwriting it.
        const backup = this.repoFile + '.corrupted-' + Date.now();
        try { fs.renameSync(this.repoFile, backup); } catch (_) { /* ignore */ }
      }
    }
    this.repo = { version: 1, createdAt: nowIso(), files: {} };
    this._saveRepo();
  }

  _saveRepo() {
    const tmp = this.repoFile + '.tmp';
    fs.writeFileSync(tmp, JSON.stringify(this.repo, null, 2), 'utf8');
    try {
      fs.renameSync(tmp, this.repoFile);
    } catch (err) {
      fs.copyFileSync(tmp, this.repoFile);
      try { fs.unlinkSync(tmp); } catch (_) { /* ignore */ }
    }
  }

  // ---------- file discovery ----------

  _listDocFiles() {
    const results = [];
    const walk = (dir, relPrefix) => {
      let entries;
      try {
        entries = fs.readdirSync(dir, { withFileTypes: true });
      } catch (_) {
        return;
      }
      for (const entry of entries) {
        const rel = relPrefix ? relPrefix + '/' + entry.name : entry.name;
        if (entry.isDirectory()) {
          if (SKIP_DIRS.has(entry.name) || entry.name.startsWith('.wordgit')) continue;
          walk(path.join(dir, entry.name), rel);
        } else if (entry.isFile()) {
          if (!SUPPORTED_RE.test(entry.name)) continue;
          if (entry.name.startsWith('~$') || entry.name.startsWith('.~')) continue;
          const abs = path.join(dir, entry.name);
          try {
            const st = fs.statSync(abs);
            results.push({
              rel,
              abs,
              name: entry.name,
              mtimeMs: st.mtimeMs,
              size: st.size,
            });
          } catch (_) { /* file disappeared */ }
        }
      }
    };
    walk(this.folder, '');
    return results;
  }

  toAbs(rel) {
    const safeRel = String(rel || '').split('/').filter(Boolean).join(path.sep);
    const abs = path.resolve(this.folder, safeRel);
    const root = this.folder.endsWith(path.sep) ? this.folder : this.folder + path.sep;
    if (abs !== this.folder && !abs.startsWith(root)) {
      throw new Error('非法文件路径');
    }
    return abs;
  }

  toRel(absPath) {
    const abs = path.resolve(absPath);
    const rel = path.relative(this.folder, abs);
    if (!rel || rel.startsWith('..') || path.isAbsolute(rel)) return null;
    return rel.split(path.sep).join('/');
  }

  // ---------- watcher ----------

  _startWatcher() {
    this.scanTimer = setInterval(() => this.scan(), 1000);
    try {
      this.fsWatcher = fs.watch(this.folder, { recursive: true }, () => {
        if (this.fsWatchTimer) return;
        this.fsWatchTimer = setTimeout(() => {
          this.fsWatchTimer = null;
          this.scan();
        }, 180);
      });
      this.fsWatcher.on('error', () => { /* polling keeps working */ });
    } catch (_) {
      // Polling fallback is always active.
    }
  }

  scan() {
    if (this.closed || this.scanning) return;
    this.scanning = true;
    try {
      const files = this._listDocFiles();
      const seen = new Set();
      const now = Date.now();
      for (const f of files) {
        seen.add(f.rel);
        let st = this.fileStates.get(f.rel);
        if (!st) {
          st = { mtimeMs: -1, size: -1, pending: null, missingSince: null };
          this.fileStates.set(f.rel, st);
        }
        st.missingSince = null;
        if (st.mtimeMs !== f.mtimeMs || st.size !== f.size) {
          const changed = !st.pending || st.pending.mtimeMs !== f.mtimeMs || st.pending.size !== f.size;
          st.pending = {
            mtimeMs: f.mtimeMs,
            size: f.size,
            firstSeenAt: changed ? now : st.pending.firstSeenAt,
            lastSeenAt: changed ? now : st.pending.lastSeenAt,
          };
        }
        if (st.pending) {
          const p = st.pending;
          const stableFor = now - p.lastSeenAt;
          const totalWait = now - p.firstSeenAt;
          if (stableFor >= 750 || totalWait >= 2800) {
            if (this.processing.has(f.rel)) continue;
            this.processFile(f.rel, { type: 'auto' }).catch(() => {});
          }
        }
      }

      for (const [rel, st] of this.fileStates) {
        if (seen.has(rel)) continue;
        if (this.processing.has(rel)) continue;
        if (!this.repo.files[rel]) continue;
        if (!st.missingSince) {
          st.missingSince = now;
        } else if (now - st.missingSince >= 2200 && !this.repo.files[rel].deletedAt) {
          this._markDeleted(rel);
        }
      }
    } finally {
      this.scanning = false;
    }
  }

  _markDeleted(rel) {
    const entry = this.repo.files[rel];
    if (!entry || entry.deletedAt) return;
    entry.deletedAt = nowIso();
    this._saveRepo();
    this.emit('update', { reason: 'deleted', rel });
  }

  // ---------- version storage ----------

  _objectPath(hash) {
    return path.join(this.objectsDir, hash + '.docx');
  }

  _cachePath(hash) {
    return path.join(this.cacheDir, hash + '.json');
  }

  _storeObject(hash, buffer) {
    const obj = this._objectPath(hash);
    if (!fs.existsSync(obj)) {
      const tmp = obj + '.' + process.pid + '.tmp';
      fs.writeFileSync(tmp, buffer);
      fs.renameSync(tmp, obj);
    }
  }

  _storeParsedCache(hash, parsed) {
    const cache = this._cachePath(hash);
    try {
      let existing = null;
      if (fs.existsSync(cache)) {
        try { existing = JSON.parse(fs.readFileSync(cache, 'utf8')); } catch (_) { existing = null; }
      }
      if (!existing || existing.v !== CACHE_VERSION) {
        fs.writeFileSync(cache, JSON.stringify({
          v: CACHE_VERSION,
          blocks: parsed.blocks,
          meta: parsed.meta,
          mediaHashes: parsed.mediaHashes,
          contentSig: parsed.contentSig,
          semanticSig: parsed.semanticSig,
          layoutSig: parsed.layoutSig,
          imageCount: parsed.imageCount,
        }), 'utf8');
      }
    } catch (_) { /* cache is optional */ }
  }

  _loadParsedByHash(hash) {
    const cache = this._cachePath(hash);
    if (fs.existsSync(cache)) {
      try {
        const data = JSON.parse(fs.readFileSync(cache, 'utf8'));
        if (data && data.v === CACHE_VERSION && Array.isArray(data.blocks)) return data;
      } catch (_) { /* rebuild cache below */ }
    }
    const obj = this._objectPath(hash);
    if (!fs.existsSync(obj)) {
      throw new Error('版本对象文件缺失：' + hash.slice(0, 8));
    }
    const parsed = parseDocxBuffer(fs.readFileSync(obj));
    this._storeParsedCache(hash, parsed);
    return parsed;
  }

  _getEntry(rel) {
    return this.repo.files[rel] || null;
  }

  _latest(rel) {
    const entry = this._getEntry(rel);
    if (!entry || !entry.history || !entry.history.length) return null;
    return entry.history[entry.history.length - 1];
  }

  _makeVersionId(rel, seed) {
    const entry = this._getEntry(rel);
    const used = new Set((entry ? entry.history : []).map(v => v.id));
    let salt = 0;
    let id = shortId(seed + ':' + salt);
    while (used.has(id)) {
      salt += 1;
      id = shortId(seed + ':' + salt);
    }
    return id;
  }

  async _readFileStable(abs) {
    let lastErr = null;
    for (let i = 0; i < 7; i++) {
      try {
        const buffer = fs.readFileSync(abs);
        if (buffer.length > 0) return buffer;
      } catch (err) {
        lastErr = err;
        if (err.code === 'ENOENT') throw err;
      }
      await sleep(380);
      if (this.closed) break;
    }
    throw lastErr || new Error('文件为空');
  }

  async processFile(rel, opts = {}) {
    if (this.processing.has(rel)) {
      return { ok: false, busy: true, error: '正在记录上一个版本，请稍候再试' };
    }
    this.processing.add(rel);
    const abs = this.toAbs(rel);
    try {
      let stat;
      let buffer;
      try {
        stat = fs.statSync(abs);
        buffer = await this._readFileStable(abs);
      } catch (err) {
        const st = this.fileStates.get(rel);
        if (st && st.pending) st.pending = null;
        if (err.code === 'ENOENT') return { ok: false, missing: true, error: '文件不存在' };
        return { ok: false, error: '无法读取文档，可能正在被 Word 写入，请稍后重试' };
      }
      const rawHash = sha256(buffer);
      let parsed;
      try {
        parsed = parseDocxBuffer(buffer);
      } catch (err) {
        const st = this.fileStates.get(rel);
        if (st) {
          st.mtimeMs = stat.mtimeMs;
          st.size = stat.size;
          st.pending = null;
        }
        this.emit('watch:error', { rel, message: err.message || '无法解析这个 Word 文档' });
        return { ok: false, error: err.message || '无法解析这个 Word 文档' };
      }

      const existing = this._getEntry(rel);
      const isFirst = !existing || !existing.history || !existing.history.length;
      const latest = isFirst ? null : existing.history[existing.history.length - 1];

      // Fast path: exact same bytes as latest stored object.
      if (latest && latest.rawHash === rawHash) {
        this._finishFileState(rel, stat);
        if (existing.deletedAt) {
          existing.deletedAt = null;
          this._saveRepo();
          this.emit('update', { reason: 'restored-presence', rel });
        }
        return { ok: true, unchanged: true, version: latest };
      }

      if (latest) {
        const semanticSame = parsed.semanticSig === latest.semanticSig;
        const layoutSame = parsed.layoutSig === latest.layoutSig;
        if (semanticSame && layoutSame) {
          this._finishFileState(rel, stat);
          if (existing.deletedAt) {
            existing.deletedAt = null;
            this._saveRepo();
            this.emit('update', { reason: 'restored-presence', rel });
          }
          return { ok: true, unchanged: true, version: latest };
        }
      }

      if (existing && existing.deletedAt) {
        existing.deletedAt = null;
      }

      const parentDoc = latest ? this._loadParsedByHash(latest.objectHash) : emptyDocument();
      const diff = diffDocuments(parentDoc, parsed);
      const history = existing ? existing.history : [];
      const versionType = isFirst ? 'import' : (opts.type || 'auto');
      let message = (opts.message || '').trim();
      if (!message) {
        if (versionType === 'import') message = '初始版本';
        else if (versionType === 'restore') message = '恢复历史版本';
        else message = formatAutoMessage(diff);
      }

      const ts = nowIso();
      const seed = rel + '|' + ts + '|' + rawHash + '|' + history.length + '|' + Math.random();
      const id = this._makeVersionId(rel, seed);
      const version = {
        id,
        seq: history.length + 1,
        ts,
        type: versionType,
        message,
        objectHash: rawHash,
        rawHash,
        parentId: latest ? latest.id : null,
        semanticSig: parsed.semanticSig,
        layoutSig: parsed.layoutSig,
        contentSig: parsed.contentSig,
        summary: diff.summary,
        formatOnly: !!diff.formatOnly,
        meta: parsed.meta,
        size: buffer.length,
      };

      this._storeObject(rawHash, buffer);
      this._storeParsedCache(rawHash, parsed);

      if (!existing) {
        this.repo.files[rel] = {
          addedAt: ts,
          deletedAt: null,
          history: [version],
        };
      } else {
        existing.history.push(version);
        existing.deletedAt = null;
      }
      this._saveRepo();
      this._finishFileState(rel, stat);

      this._reconcileDraftAfterCommit(rel, parsed);
      this.emit('update', { reason: 'commit', rel, versionId: version.id });
      return { ok: true, unchanged: false, version };
    } finally {
      this.processing.delete(rel);
    }
  }

  _finishFileState(rel, stat) {
    let st = this.fileStates.get(rel);
    if (!st) {
      st = { pending: null, missingSince: null };
      this.fileStates.set(rel, st);
    }
    st.mtimeMs = stat.mtimeMs;
    st.size = stat.size;
    st.pending = null;
    st.missingSince = null;
  }

  // ---------- public operations ----------

  async checkpoint(rel, message) {
    const entry = this._getEntry(rel);
    if (!entry) throw new Error('文档尚未纳入版本管理');
    const text = String(message || '').trim();
    if (!text) return { ok: false, error: '请填写检查点说明' };
    if (text.length > 120) return { ok: false, error: '检查点说明请控制在 120 字以内' };
    return this.processFile(rel, { type: 'checkpoint', message: text });
  }

  async restore(rel, versionId) {
    const entry = this._getEntry(rel);
    if (!entry) return { ok: false, error: '文档尚未纳入版本管理' };
    const version = entry.history.find(v => v.id === versionId);
    if (!version) return { ok: false, error: '找不到这个历史版本' };
    const obj = this._objectPath(version.objectHash);
    if (!fs.existsSync(obj)) return { ok: false, error: '历史版本文件缺失，无法恢复' };
    const abs = this.toAbs(rel);
    fs.mkdirSync(path.dirname(abs), { recursive: true });

    // 先确保磁盘上现有的最新内容已经进入历史，避免覆盖掉尚未被监听器提交的保存。
    if (fs.existsSync(abs)) {
      const backup = await this.processFile(rel, { type: 'auto' });
      if (backup && backup.busy) {
        return { ok: false, error: backup.error || '正在记录上一个版本，请稍候再试' };
      }
    }

    const tmp = path.join(path.dirname(abs), '.' + path.basename(abs) + '.wordgit-restore.tmp');
    try {
      const data = fs.readFileSync(obj);
      fs.writeFileSync(tmp, data);
      fs.renameSync(tmp, abs);
    } catch (err) {
      try { if (fs.existsSync(tmp)) fs.unlinkSync(tmp); } catch (_) { /* ignore */ }
      if (isBusyError(err)) {
        return { ok: false, error: '该文档正在 Word 中打开，请先关闭它，再恢复版本' };
      }
      return { ok: false, error: '恢复失败：' + (err.message || '无法写入文件') };
    }
    // Let the watcher see the new mtime/size immediately.
    const st = this.fileStates.get(rel);
    if (st) st.pending = null;
    const res = await this.processFile(rel, {
      type: 'restore',
      message: `恢复自 ${versionId}`,
    });
    if (res.ok && res.unchanged) {
      return {
        ok: true,
        unchanged: true,
        version: res.version,
        message: '目标内容与当前版本一致，文件已恢复为原样',
      };
    }
    return res;
  }

  listFiles() {
    const out = [];
    for (const [rel, entry] of Object.entries(this.repo.files)) {
      if (!entry.history || !entry.history.length) continue;
      const latest = entry.history[entry.history.length - 1];
      const name = rel.split('/').pop();
      out.push({
        rel,
        name,
        dir: rel.split('/').slice(0, -1).join('/'),
        exists: !entry.deletedAt,
        deletedAt: entry.deletedAt || null,
        versionCount: entry.history.length,
        updatedAt: latest.ts,
        createdAt: entry.history[0].ts,
        size: latest.size || null,
        latest: {
          id: latest.id,
          seq: latest.seq,
          ts: latest.ts,
          type: latest.type,
          message: latest.message,
          meta: latest.meta,
          summary: latest.summary,
          formatOnly: latest.formatOnly,
        },
      });
    }
    out.sort((a, b) => {
      if (a.exists !== b.exists) return a.exists ? -1 : 1;
      return new Date(b.updatedAt).getTime() - new Date(a.updatedAt).getTime();
    });
    return out;
  }

  getHistory(rel) {
    const entry = this._getEntry(rel);
    if (!entry) return null;
    const exists = fs.existsSync(this.toAbs(rel));
    const draft = this.getDraftState(rel);
    return {
      rel,
      exists,
      deletedAt: entry.deletedAt || null,
      addedAt: entry.addedAt,
      draft,
      versions: entry.history.slice().reverse().map(v => ({ ...v })),
    };
  }

  getState() {
    return {
      folder: this.folder,
      repoDir: this.repoDir,
      files: this.listFiles(),
    };
  }

  getDiff(rel, fromId, toId) {
    const entry = this._getEntry(rel);
    if (!entry) throw new Error('文档尚未纳入版本管理');
    let targetDoc;
    let targetDescriptor;
    let targetObjectHash = null;
    let targetDraftDataUrls = null;
    if (toId === 'draft') {
      const draft = this.drafts.get(rel);
      if (!draft) throw new Error('当前没有可用的实时草稿');
      targetDoc = draft.parsed;
      targetDraftDataUrls = draft.parsed.mediaDataUrls || null;
      targetDescriptor = {
        id: 'draft',
        type: 'draft',
        message: '实时草稿（未保存）',
        ts: draft.updatedAt,
        meta: draft.parsed.meta,
      };
    } else {
      const targetVersion = entry.history.find(v => v.id === toId);
      if (!targetVersion) throw new Error('找不到目标版本');
      targetObjectHash = targetVersion.objectHash;
      targetDoc = this._loadParsedByHash(targetVersion.objectHash);
      targetDescriptor = {
        id: targetVersion.id,
        type: targetVersion.type,
        message: targetVersion.message,
        ts: targetVersion.ts,
        meta: targetVersion.meta,
        seq: targetVersion.seq,
        parentId: targetVersion.parentId,
      };
    }

    let sourceDoc;
    let sourceDescriptor;
    let sourceObjectHash = null;
    let resolvedFrom = fromId;
    if (!resolvedFrom) {
      if (toId === 'draft') {
        const latest = this._latest(rel);
        resolvedFrom = latest ? latest.id : 'empty';
      } else {
        resolvedFrom = targetDescriptor.parentId || 'empty';
      }
    }
    if (resolvedFrom === 'empty') {
      sourceDoc = emptyDocument();
      sourceDescriptor = { id: 'empty', type: 'empty', message: '空文档', ts: null, meta: sourceDoc.meta };
    } else {
      const baseVersion = entry.history.find(v => v.id === resolvedFrom);
      if (!baseVersion) throw new Error('找不到比较基准版本');
      sourceObjectHash = baseVersion.objectHash;
      sourceDoc = this._loadParsedByHash(baseVersion.objectHash);
      sourceDescriptor = {
        id: baseVersion.id,
        type: baseVersion.type,
        message: baseVersion.message,
        ts: baseVersion.ts,
        meta: baseVersion.meta,
        seq: baseVersion.seq,
      };
    }
    const diff = diffDocuments(sourceDoc, targetDoc);

    // Attach image previews for image blocks so the diff view can show the actual
    // inserted / removed / replaced pictures instead of only a format-change note.
    const mediaCache = new Map();
    const mediaUrlFromObject = (objectHash, media) => {
      if (!objectHash || !media || !BROWSER_IMAGE_RE.test(media)) return null;
      const key = objectHash + '|' + media;
      if (mediaCache.has(key)) return mediaCache.get(key);
      let url = null;
      try {
        const obj = this._objectPath(objectHash);
        if (fs.existsSync(obj)) {
          const zip = new AdmZip(fs.readFileSync(obj));
          const entry = zip.getEntry(media);
          if (entry) url = `data:${mediaMime(media)};base64,${entry.getData().toString('base64')}`;
        }
      } catch (_) { /* missing or unreadable media only loses the preview */ }
      mediaCache.set(key, url);
      return url;
    };
    const targetUrl = (media) => {
      if (toId === 'draft') {
        return (targetDraftDataUrls && media && targetDraftDataUrls[media]) || null;
      }
      return mediaUrlFromObject(targetObjectHash, media);
    };
    const sourceUrl = (media) => mediaUrlFromObject(sourceObjectHash, media);

    for (const hunk of diff.hunks || []) {
      for (const block of hunk.blocks || []) {
        if (!block || block.type !== 'image') continue;
        if (block.kind === 'added') {
          block.dataUrl = targetUrl(block.media);
        } else if (block.kind === 'removed') {
          block.dataUrl = sourceUrl(block.media);
        } else if (block.kind === 'modified') {
          block.oldDataUrl = sourceUrl(block.oldMedia);
          block.newDataUrl = targetUrl(block.media);
        } else {
          block.dataUrl = targetUrl(block.media) || sourceUrl(block.media);
        }
        const lacksPreview = block.kind === 'modified'
          ? (!block.oldDataUrl || !block.newDataUrl)
          : !block.dataUrl;
        if (lacksPreview && block.media && !BROWSER_IMAGE_RE.test(block.media)) {
          block.previewUnsupported = true;
        }
      }
    }

    return {
      ...diff,
      rel,
      from: sourceDescriptor,
      to: targetDescriptor,
    };
  }

  // ---------- live drafts (unsaved Word windows) ----------

  setLiveDraftsEnabled(enabled) {
    this.liveDraftsEnabled = !!enabled;
    if (!enabled && this.drafts.size) {
      const rels = Array.from(this.drafts.keys());
      this.drafts.clear();
      for (const rel of rels) this.emit('draft', { rel, state: { active: false } });
    }
  }

  updateDraftFromWord(absPath, savedFlag, flatOpcXml, parseFlatOpc) {
    if (!this.liveDraftsEnabled || this.closed) return;
    const rel = this.toRel(absPath);
    if (!rel || !SUPPORTED_RE.test(rel)) return;
    if (!this.repo.files[rel] || !this.repo.files[rel].history.length) return;
    if (savedFlag && !flatOpcXml) {
      this.markDraftClean(absPath);
      return;
    }
    const latest = this._latest(rel);
    let parsed;
    try {
      parsed = parseFlatOpc(flatOpcXml);
    } catch (_) {
      return;
    }
    const prev = this.drafts.get(rel);
    let latestDoc;
    try {
      latestDoc = this._loadParsedByHash(latest.objectHash);
    } catch (_) {
      latestDoc = null;
    }
    const sameAsLatest = !!latestDoc && parsed.contentSig === latestDoc.contentSig;
    const state = {
      active: !sameAsLatest,
      changed: !sameAsLatest,
      savedFlag: !!savedFlag,
      updatedAt: nowIso(),
      contentSig: parsed.contentSig,
      summary: null,
      meta: parsed.meta,
    };
    if (!sameAsLatest && latestDoc) {
      const diff = diffDocuments(latestDoc, parsed);
      state.summary = diff.summary;
      state.identicalContent = diff.identical;
    }
    const prevState = prev ? prev.state : null;
    const unchanged = prevState &&
      prevState.active === state.active &&
      prevState.contentSig === state.contentSig &&
      prevState.savedFlag === state.savedFlag;
    if (unchanged) {
      prev.state.updatedAt = state.updatedAt;
      return;
    }
    if (state.active) {
      this.drafts.set(rel, { parsed, state });
    } else if (prev) {
      // Keep the entry while Word still has the file open so we know its state,
      // but mark it inactive for the UI.
      prev.parsed = parsed;
      prev.state = state;
    } else {
      this.drafts.set(rel, { parsed, state });
    }
    this.emit('draft', { rel, state: { ...state } });
  }

  markDraftClean(absPath) {
    const rel = this.toRel(absPath);
    if (!rel) return;
    const d = this.drafts.get(rel);
    if (!d || !d.state || !d.state.active) return;
    d.state = {
      ...d.state,
      active: false,
      changed: false,
      savedFlag: true,
      updatedAt: nowIso(),
    };
    this.emit('draft', { rel, state: { ...d.state } });
  }

  clearDraftsNotOpen(openRelSet) {
    for (const [rel, draft] of Array.from(this.drafts.entries())) {
      if (openRelSet.has(rel)) continue;
      this.drafts.delete(rel);
      const wasActive = draft.state && draft.state.active;
      this.emit('draft', { rel, state: { active: false, cleared: true, wasActive } });
    }
  }

  getDraftState(rel) {
    const d = this.drafts.get(rel);
    if (!d || !d.state || !d.state.active) return { active: false };
    return { ...d.state };
  }

  _reconcileDraftAfterCommit(rel, parsed) {
    const d = this.drafts.get(rel);
    if (!d) return;
    if (d.state.contentSig === parsed.contentSig) {
      d.state.active = false;
      d.state.changed = false;
      d.state.savedFlag = true;
      this.emit('draft', { rel, state: { ...d.state } });
    }
  }
}

module.exports = { WordRepo, formatAutoMessage, REPO_DIR_NAME };