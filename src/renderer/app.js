'use strict';

(() => {
  const api = window.wordgit;
  const $ = sel => document.querySelector(sel);

  const state = {
    workspace: null,
    files: [],
    settings: { liveDraftsEnabled: true },
    wordStatus: { connected: false, message: '打开 Word 后自动追踪未保存修改' },
    selectedRel: null,
    history: null,
    selectedTarget: null,
    baseId: null,
    diff: null,
    followLatest: true,
    loadingDiff: false,
    diffError: null,
    diffRequestId: 0,
    search: '',
    draftStates: new Map(),
    modal: null,
    busy: false,
    editor: {
      open: false,
      rel: null,
      instance: null,
      ready: false,
      loading: false,
      error: null,
      dirty: false,
      saving: false,
      savedAt: null,
      revision: 0,
      saveTimer: null,
      pendingSave: false,
      synced: false,
    },
  };

  function hhmmss(d) { return `${pad2(d.getHours())}:${pad2(d.getMinutes())}:${pad2(d.getSeconds())}`; }

  function base64ToBytes(b64) {
    const bin = atob(String(b64 || ''));
    const len = bin.length;
    const bytes = new Uint8Array(len);
    for (let i = 0; i < len; i++) bytes[i] = bin.charCodeAt(i);
    return bytes;
  }

  function bytesToBase64(bytes) {
    let binary = '';
    const chunk = 0x8000;
    for (let i = 0; i < bytes.length; i += chunk) {
      binary += String.fromCharCode.apply(null, bytes.subarray(i, i + chunk));
    }
    return btoa(binary);
  }

  let superDocAssetsPromise = null;
  function ensureSuperDocAssets() {
    window.SUPERDOC_ENGINE_CDN_BASE_URL = new URL('vendor/superdoc/engine', window.location.href).href;
    if (window.SuperDoc) return Promise.resolve(window.SuperDoc);
    if (superDocAssetsPromise) return superDocAssetsPromise;
    superDocAssetsPromise = new Promise((resolve, reject) => {
      if (!document.querySelector('link[data-wordgit-superdoc]')) {
        const link = document.createElement('link');
        link.rel = 'stylesheet';
        link.href = 'vendor/superdoc/superdoc.min.css';
        link.dataset.wordgitSuperdoc = '1';
        document.head.appendChild(link);
      }
      const existing = document.querySelector('script[data-wordgit-superdoc]');
      const onLoad = () => {
        if (window.SuperDoc) resolve(window.SuperDoc);
        else reject(new Error('编辑器脚本已加载，但没有找到可用的编辑器接口'));
      };
      const onError = () => reject(new Error('无法加载内置编辑器组件，请检查安装文件是否完整'));
      if (existing) {
        existing.addEventListener('load', onLoad, { once: true });
        existing.addEventListener('error', onError, { once: true });
        return;
      }
      const script = document.createElement('script');
      script.src = 'vendor/superdoc/superdoc.min.js';
      script.dataset.wordgitSuperdoc = '1';
      script.onload = onLoad;
      script.onerror = onError;
      document.head.appendChild(script);
    });
    return superDocAssetsPromise;
  }

  const QUICK_MESSAGES = ['完成初稿', '按导师意见修改', '补充实验与结果', '格式校对', '定稿存档'];

  const ICONS = {
    timeline: '<svg viewBox="0 0 24 24" fill="none"><path d="M6 4v16" stroke="currentColor" stroke-width="1.8" stroke-linecap="round"/><circle cx="6" cy="7" r="2.2" fill="currentColor"/><circle cx="6" cy="17" r="2.2" fill="currentColor"/><path d="M11 7h8M11 12h6M11 17h8" stroke="currentColor" stroke-width="1.7" stroke-linecap="round"/></svg>',
    versions: '<svg viewBox="0 0 24 24" fill="none"><rect x="4" y="4" width="13" height="16" rx="2.5" stroke="currentColor" stroke-width="1.7"/><path d="M8 9h5M8 13h5" stroke="currentColor" stroke-width="1.6" stroke-linecap="round"/><path d="M8 2h10a2 2 0 0 1 2 2v13" stroke="currentColor" stroke-width="1.7" stroke-linecap="round"/></svg>',
    words: '<svg viewBox="0 0 24 24" fill="none"><path d="M5 6h14M12 6v13M8 19h8" stroke="currentColor" stroke-width="1.8" stroke-linecap="round"/><path d="M16.5 12.5l3 3-3 3" stroke="currentColor" stroke-width="1.6" stroke-linecap="round" stroke-linejoin="round"/></svg>',
    structure: '<svg viewBox="0 0 24 24" fill="none"><rect x="3.5" y="4.5" width="17" height="15" rx="2.5" stroke="currentColor" stroke-width="1.7"/><path d="M3.5 9.5h17M3.5 14.5h17M9.5 9.5v10" stroke="currentColor" stroke-width="1.5"/></svg>',
    clock: '<svg viewBox="0 0 24 24" fill="none"><circle cx="12" cy="12" r="8.2" stroke="currentColor" stroke-width="1.7"/><path d="M12 7.5V12l3 2" stroke="currentColor" stroke-width="1.7" stroke-linecap="round" stroke-linejoin="round"/></svg>',
    open: '<svg viewBox="0 0 24 24" fill="none"><path d="M14 4h6v6M20 4l-9 9" stroke="currentColor" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round"/><path d="M18 13v5a2 2 0 0 1-2 2H6a2 2 0 0 1-2-2V8a2 2 0 0 1 2-2h5" stroke="currentColor" stroke-width="1.7" stroke-linecap="round"/></svg>',
    folder: '<svg viewBox="0 0 24 24" fill="none"><path d="M3.5 7.5C3.5 6.4 4.4 5.5 5.5 5.5H9.2L11 7.5H18.5C19.6 7.5 20.5 8.4 20.5 9.5V16.5C20.5 17.6 19.6 18.5 18.5 18.5H5.5C4.4 18.5 3.5 17.6 3.5 16.5V7.5Z" stroke="currentColor" stroke-width="1.7" stroke-linejoin="round"/></svg>',
    plus: '<svg viewBox="0 0 24 24" fill="none"><path d="M12 5v14M5 12h14" stroke="currentColor" stroke-width="2" stroke-linecap="round"/></svg>',
    restore: '<svg viewBox="0 0 24 24" fill="none"><path d="M4 8v5h5" stroke="currentColor" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round"/><path d="M5.2 13a7.5 7.5 0 1 0 1.6-6.4L4 9" stroke="currentColor" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round"/></svg>',
    checkCircle: '<svg viewBox="0 0 24 24" fill="none"><circle cx="12" cy="12" r="8.5" stroke="currentColor" stroke-width="1.7"/><path d="M8.2 12.3l2.6 2.5 5-5.2" stroke="currentColor" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round"/></svg>',
    info: '<svg viewBox="0 0 24 24" fill="none"><circle cx="12" cy="12" r="8.5" stroke="currentColor" stroke-width="1.7"/><path d="M12 11v5" stroke="currentColor" stroke-width="1.8" stroke-linecap="round"/><circle cx="12" cy="8" r="1" fill="currentColor"/></svg>',
    alert: '<svg viewBox="0 0 24 24" fill="none"><path d="M12 4.5l8.2 14.2a1 1 0 0 1-.9 1.5H4.7a1 1 0 0 1-.9-1.5L12 4.5Z" stroke="currentColor" stroke-width="1.7" stroke-linejoin="round"/><path d="M12 9.5v4.2" stroke="currentColor" stroke-width="1.8" stroke-linecap="round"/><circle cx="12" cy="16.6" r="1" fill="currentColor"/></svg>',
    sparkles: '<svg viewBox="0 0 24 24" fill="none"><path d="M12 3.5l1.7 4.8 4.8 1.7-4.8 1.7L12 16.5l-1.7-4.8L5.5 10l4.8-1.7L12 3.5Z" stroke="currentColor" stroke-width="1.6" stroke-linejoin="round"/><path d="M18.5 15.5l.8 2.2 2.2.8-2.2.8-.8 2.2-.8-2.2-2.2-.8 2.2-.8.8-2.2Z" fill="currentColor" opacity=".65"/><path d="M5 16l.6 1.6L7.2 18l-1.6.6L5 20l-.6-1.6L2.8 18l1.6-.4L5 16Z" fill="currentColor" opacity=".5"/></svg>',
    arrowRight: '<svg viewBox="0 0 20 20" fill="none"><path d="M4 10h11M11 6l4 4-4 4" stroke="currentColor" stroke-width="1.7" stroke-linecap="round" stroke-linejoin="round"/></svg>',
    edit: '<svg viewBox="0 0 24 24" fill="none"><path d="M4.5 19.5l.8-4.2L16.5 4.1a1.8 1.8 0 0 1 2.6 0l.8.8a1.8 1.8 0 0 1 0 2.6L8.7 18.7l-4.2.8Z" stroke="currentColor" stroke-width="1.7" stroke-linejoin="round"/><path d="M14.5 6.2l3.3 3.3" stroke="currentColor" stroke-width="1.7" stroke-linecap="round"/></svg>',
    hunk: '<svg viewBox="0 0 24 24" fill="none"><path d="M7 5v14M17 5v14" stroke="currentColor" stroke-width="1.7" stroke-linecap="round" stroke-dasharray="2.2 3.2"/><path d="M4 9h6M14 15h6" stroke="currentColor" stroke-width="1.7" stroke-linecap="round"/></svg>',
    branch: '<svg viewBox="0 0 24 24" fill="none"><circle cx="6" cy="5.5" r="2.2" stroke="currentColor" stroke-width="1.7"/><circle cx="6" cy="18.5" r="2.2" stroke="currentColor" stroke-width="1.7"/><circle cx="18" cy="9" r="2.2" stroke="currentColor" stroke-width="1.7"/><path d="M6 7.7v8.6M18 11.2c0 3-2.6 4-6 4.3-2.2.2-3.8.8-4.6 1.8" stroke="currentColor" stroke-width="1.7" stroke-linecap="round"/></svg>',
    close: '<svg viewBox="0 0 24 24" fill="none"><path d="M6 6l12 12M18 6L6 18" stroke="currentColor" stroke-width="1.8" stroke-linecap="round"/></svg>',
  };

  const icon = (name, cls = '') => `<span class="ico ${cls}">${ICONS[name] || ''}</span>`;

  function esc(value) {
    return String(value == null ? '' : value)
      .replace(/&/g, '&amp;')
      .replace(/</g, '&lt;')
      .replace(/>/g, '&gt;')
      .replace(/"/g, '&quot;')
      .replace(/'/g, '&#39;');
  }

  function pad2(n) { return String(n).padStart(2, '0'); }
  function hhmm(d) { return `${pad2(d.getHours())}:${pad2(d.getMinutes())}`; }

  function fullTime(iso) {
    if (!iso) return '';
    const d = new Date(iso);
    if (Number.isNaN(d.getTime())) return '';
    return `${d.getFullYear()}-${pad2(d.getMonth() + 1)}-${pad2(d.getDate())} ${pad2(d.getHours())}:${pad2(d.getMinutes())}:${pad2(d.getSeconds())}`;
  }

  function relativeTime(iso) {
    if (!iso) return '';
    const d = new Date(iso);
    if (Number.isNaN(d.getTime())) return '';
    const now = new Date();
    const diff = now.getTime() - d.getTime();
    if (diff < 45000) return '刚刚';
    if (diff < 3600000) return `${Math.floor(diff / 60000)} 分钟前`;
    const startToday = new Date(now.getFullYear(), now.getMonth(), now.getDate()).getTime();
    const startDay = new Date(d.getFullYear(), d.getMonth(), d.getDate()).getTime();
    const dayDiff = Math.round((startToday - startDay) / 86400000);
    if (dayDiff === 0) return `${Math.floor(diff / 3600000)} 小时前`;
    if (dayDiff === 1) return `昨天 ${hhmm(d)}`;
    if (d.getFullYear() === now.getFullYear()) return `${d.getMonth() + 1}月${d.getDate()}日 ${hhmm(d)}`;
    return `${d.getFullYear()}年${d.getMonth() + 1}月${d.getDate()}日`;
  }

  function fmtNum(n) {
    return new Intl.NumberFormat('zh-CN').format(Number(n) || 0);
  }

  function truncate(text, max = 26) {
    const s = String(text || '');
    return s.length > max ? s.slice(0, max - 1) + '…' : s;
  }

  function selectedFile() {
    return state.files.find(f => f.rel === state.selectedRel) || null;
  }

  function currentVersions() {
    return (state.history && state.history.versions) || [];
  }

  function currentTargetVersion() {
    if (!state.selectedTarget || state.selectedTarget === 'draft') return null;
    return currentVersions().find(v => v.id === state.selectedTarget) || null;
  }

  function currentDraft() {
    return state.history && state.history.draft && state.history.draft.active ? state.history.draft : null;
  }

  function draftFor(rel) {
    const d = state.draftStates.get(rel);
    return d && d.active ? d : null;
  }

  function summaryDeltaHtml(summary) {
    if (!summary) return '';
    let out = '';
    if (summary.addedChars) out += `<span class="delta add">+${summary.addedChars}</span>`;
    if (summary.removedChars) out += `<span class="delta del">−${summary.removedChars}</span>`;
    if (!out) {
      if (summary.imagesAdded) out += '<span class="delta" style="color:#2c7a7b">+图</span>';
      else if (summary.imagesRemoved) out += '<span class="delta" style="color:#b4534b">−图</span>';
      else if (summary.imagesModified) out += '<span class="delta" style="color:var(--amber)">图片</span>';
      else if (summary.tablesModified || summary.paragraphsModified) out = '<span class="delta" style="color:var(--amber)">样式</span>';
    } else if (summary.imagesAdded || summary.imagesRemoved || summary.imagesModified) {
      out += '<span class="delta" style="color:#2c7a7b">图</span>';
    }
    return out;
  }

  function summaryChipsHtml(summary, opts = {}) {
    const s = summary || {};
    const chips = [];
    if (opts.identical && !opts.formatOnly) {
      chips.push('<span class="meta-chip neutral">内容完全一致</span>');
      return chips.join('');
    }
    if (opts.formatOnly) chips.push('<span class="meta-chip amber">仅格式 / 排版变化</span>');
    if (s.addedChars) chips.push(`<span class="meta-chip add">+${fmtNum(s.addedChars)} 字</span>`);
    if (s.removedChars) chips.push(`<span class="meta-chip del">−${fmtNum(s.removedChars)} 字</span>`);
    if (s.paragraphsAdded) chips.push(`<span class="meta-chip neutral">新增 ${s.paragraphsAdded} 段</span>`);
    if (s.paragraphsRemoved) chips.push(`<span class="meta-chip neutral">删除 ${s.paragraphsRemoved} 段</span>`);
    if (s.paragraphsModified) chips.push(`<span class="meta-chip neutral">修改 ${s.paragraphsModified} 段</span>`);
    if (s.tablesAdded) chips.push(`<span class="meta-chip neutral">新增 ${s.tablesAdded} 表</span>`);
    if (s.tablesRemoved) chips.push(`<span class="meta-chip neutral">删除 ${s.tablesRemoved} 表</span>`);
    if (s.tablesModified) chips.push(`<span class="meta-chip neutral">修改 ${s.tablesModified} 表</span>`);
    if (s.imagesAdded) chips.push(`<span class="meta-chip image">新增 ${s.imagesAdded} 张图片</span>`);
    if (s.imagesRemoved) chips.push(`<span class="meta-chip image">删除 ${s.imagesRemoved} 张图片</span>`);
    if (s.imagesModified) chips.push(`<span class="meta-chip image">替换 ${s.imagesModified} 张图片</span>`);
    if (s.styleOnlyChanges) chips.push(`<span class="meta-chip amber">样式调整 ${s.styleOnlyChanges} 处</span>`);
    if (!chips.length) chips.push('<span class="meta-chip neutral">无内容差异</span>');
    return chips.join('');
  }

  // ================= Sidebar =================

  function renderWorkspaceCard() {
    const nameEl = $('#workspaceName');
    const pathEl = $('#workspacePath');
    if (state.workspace) {
      nameEl.textContent = state.workspace.name;
      pathEl.textContent = state.workspace.folder;
      pathEl.title = state.workspace.folder;
      $('#workspaceCard').title = '切换文档文件夹';
    } else {
      nameEl.textContent = '选择文档文件夹';
      pathEl.textContent = '尚未打开工作区';
      pathEl.title = '';
    }
  }

  function renderSidebarStatus() {
    // 监听与 Word 实时草稿始终在后台运行，侧边栏不再显示状态模块。
  }

  function renderFileList() {
    const list = $('#fileList');
    const q = state.search.trim().toLowerCase();
    const files = state.files.filter(f => !q || f.rel.toLowerCase().includes(q));
    $('#fileCount').textContent = String(state.files.length);
    $('#searchClear').hidden = !state.search;

    if (!state.workspace) {
      list.innerHTML = '<div class="file-empty">选择文件夹后，<br>Word 文档会出现在这里</div>';
      return;
    }
    if (!state.files.length) {
      list.innerHTML = '<div class="file-empty">还没有发现 Word 文档</div>';
      return;
    }
    if (!files.length) {
      list.innerHTML = '<div class="file-empty">没有匹配的文档<br>试试其他关键词</div>';
      return;
    }

    list.innerHTML = files.map(f => {
      const draft = draftFor(f.rel);
      const active = f.rel === state.selectedRel;
      const ext = /\.docm$/i.test(f.name) ? 'M' : 'W';
      const meta = f.exists
        ? `${f.versionCount} 个版本 · ${relativeTime(f.updatedAt)}`
        : `<span class="file-deleted-tag">已删除 · ${f.versionCount} 个版本</span>`;
      return `<button class="file-item${active ? ' active' : ''}" type="button" data-rel="${esc(f.rel)}" role="listitem" title="${esc(f.rel)}&#10;单击查看版本历史，双击用 Word 打开">
        <span class="file-icon${f.exists ? '' : ' deleted'}">${ext}${draft ? '<span class="draft-ping"></span>' : ''}</span>
        <span class="file-info">
          <span class="file-name">${esc(f.name)}</span>
          <span class="file-meta">${meta}</span>
        </span>
      </button>`;
    }).join('');
  }

  function renderSidebar() {
    renderWorkspaceCard();
    renderSidebarStatus();
    renderFileList();
  }

  // ================= Empty states =================

  function renderWelcome() {
    $('#main').innerHTML = `<section class="empty-screen">
      <div class="empty-art" aria-hidden="true">
        <div class="paper-sheet sheet-back"></div>
        <div class="paper-sheet">
          <div class="paper-dot"></div>
          <div class="paper-line heading"></div>
          <div class="paper-line"></div>
          <div class="paper-line w80"></div>
          <div class="paper-line diff-add"></div>
          <div class="paper-line diff-del"></div>
          <div class="paper-line w60"></div>
          <div class="paper-badge"><span class="dot"></span>v3 · 自动保存</div>
        </div>
        <div class="paper-float plus">+12 字</div>
        <div class="paper-float minus">−3 字</div>
      </div>
      <div class="empty-eyebrow">Word 的本地时光机</div>
      <h1 class="empty-title">让每一次修改，<br>都有迹可循，也<em>随时可退</em></h1>
      <p class="empty-desc">像使用 Git 一样管理 Word 文档：保存即自动生成版本，逐字查看改动，在 Word 里尚未保存的修改也能实时预览差异。</p>
      <div class="empty-features">
        <div class="feature-card">
          <div class="feature-icon">${ICONS.timeline}</div>
          <div class="feature-title">自动版本时间线</div>
          <div class="feature-desc">每次保存自动留痕，重复内容不会产生多余版本。</div>
        </div>
        <div class="feature-card">
          <div class="feature-icon">${ICONS.branch}</div>
          <div class="feature-title">逐字差异对比</div>
          <div class="feature-desc">正文、标题、表格与页眉页脚，新增和删除一眼看清。</div>
        </div>
        <div class="feature-card">
          <div class="feature-icon">${ICONS.restore}</div>
          <div class="feature-title">安全回退</div>
          <div class="feature-desc">恢复任意历史版本，当前内容仍保留在时间线中。</div>
        </div>
      </div>
      <div class="empty-actions">
        <button class="btn primary large" id="welcomeChoose" type="button">${ICONS.folder}<span>选择文档文件夹</span></button>
      </div>
      <div class="empty-note">支持 .docx / .docm · 版本数据只保存在本机的 .wordgit 文件夹中</div>
    </section>`;
  }

  function renderNoDocs() {
    $('#main').innerHTML = `<section class="empty-screen compact">
      <div class="empty-art" style="transform:scale(.86); margin-bottom:14px;" aria-hidden="true">
        <div class="paper-sheet sheet-back"></div>
        <div class="paper-sheet">
          <div class="paper-dot"></div>
          <div class="paper-line heading"></div>
          <div class="paper-line"></div>
          <div class="paper-line w80"></div>
          <div class="paper-line w60"></div>
        </div>
      </div>
      <div class="empty-eyebrow">工作区已就绪</div>
      <h1 class="empty-title" style="font-size:25px;">这个文件夹里还没有 Word 文档</h1>
      <p class="empty-desc">把 <b>.docx</b> 文档放进这个文件夹，或在这里新建并保存一个 Word 文档，WordGit 会自动为它建立初始版本。</p>
      <div class="empty-actions">
        <button class="btn primary large" id="noDocsReveal" type="button">${ICONS.folder}<span>打开文件夹</span></button>
        <button class="btn ghost large" id="noDocsChoose" type="button">重新选择文件夹</button>
      </div>
      <div class="empty-note">当前文件夹：${esc(state.workspace.folder)}</div>
    </section>`;
  }

  // ================= Workspace shell =================

  function renderWorkspaceShell() {
    $('#main').innerHTML = `<div class="main-workspace">
      <header class="topbar">
        <div class="doc-head">
          <div class="doc-tile" id="docTile">W</div>
          <div class="doc-title-wrap">
            <h1 class="doc-title" id="docTitle"></h1>
            <div class="doc-path" id="docPath"></div>
          </div>
        </div>
        <div class="top-actions">
          <button class="btn edit" id="btnEdit" type="button" title="在 WordGit 内直接编辑这篇文档，保存后自动生成版本">${ICONS.edit}<span>编辑</span></button>
          <button class="btn ghost" id="btnOpen" type="button" title="在 Word 中打开当前文档">${ICONS.open}<span>打开</span></button>
          <button class="btn ghost icon" id="btnReveal" type="button" title="在文件夹中显示" aria-label="在文件夹中显示">${ICONS.folder}</button>
          <button class="btn primary" id="btnCheckpoint" type="button" title="为磁盘上的当前内容保存一个带说明的版本">${ICONS.plus}<span>保存检查点</span></button>
        </div>
      </header>
      <section class="stats-row" id="statsRow"></section>
      <div class="workspace-grid">
        <aside class="timeline-pane">
          <div class="pane-head">
            <span class="pane-title">${ICONS.timeline}<span>版本时间线</span></span>
            <span class="pane-count" id="timelineCount">0 个版本</span>
          </div>
          <div class="timeline" id="timeline"></div>
        </aside>
        <section class="diff-pane">
          <div class="diff-toolbar" id="diffToolbar"></div>
          <div class="diff-meta" id="diffMeta"></div>
          <div class="diff-body" id="diffBody"></div>
        </section>
      </div>
    </div>`;
  }

  function updateHeader() {
    const f = selectedFile();
    if (!f) return;
    const tile = $('#docTile');
    if (!tile) return;
    tile.textContent = /\.docm$/i.test(f.name) ? 'M' : 'W';
    const titleEl = $('#docTitle');
    titleEl.innerHTML = esc(f.name) + (!f.exists ? '<span class="doc-deleted-chip">文件已删除</span>' : '');
    titleEl.title = f.name;
    const pathEl = $('#docPath');
    pathEl.textContent = `${state.workspace ? state.workspace.name : ''} / ${f.rel}`;
    pathEl.title = `${state.workspace ? state.workspace.folder : ''}${f.rel}`;
    const openBtn = $('#btnOpen');
    if (openBtn) openBtn.title = f.exists ? '在 Word 中打开当前文档' : '文件当前不存在，请先恢复一个历史版本';
    const editBtn = $('#btnEdit');
    if (editBtn) {
      editBtn.disabled = !f.exists;
      editBtn.title = f.exists ? '在 WordGit 内直接编辑这篇文档，保存后自动生成版本' : '文件当前不存在，请先恢复一个历史版本再编辑';
    }
  }

  function updateStats() {
    const wrap = $('#statsRow');
    if (!wrap) return;
    const h = state.history;
    const versions = currentVersions();
    const draft = currentDraft();
    const target = currentTargetVersion();
    const meta = (state.selectedTarget === 'draft' && draft && draft.meta) || (target && target.meta) || (selectedFile() && selectedFile().latest && selectedFile().latest.meta) || {};
    const latest = versions[0];
    const countSub = latest ? `最新 ${latest.id}${draft ? ' · 草稿进行中' : ''}` : '尚无版本';
    const chars = meta.charCount != null ? `${fmtNum(meta.charCount)} 字符` : '—';
    const structureSub = meta.paragraphCount != null
      ? `${meta.tableCount || 0} 个表格${meta.imageCount ? ` · ${meta.imageCount} 张图片` : ''}${meta.headingCount ? ` · ${meta.headingCount} 个标题` : ''}`
      : '—';
    let timeIso = null;
    let timeLabel = '最近更新';
    if (state.selectedTarget === 'draft' && draft) { timeIso = draft.updatedAt; timeLabel = '草稿更新'; }
    else if (target) timeIso = target.ts;
    else if (latest) timeIso = latest.ts;
    const timeVal = timeIso ? relativeTime(timeIso) : '—';
    const timeSub = timeIso ? fullTime(timeIso).slice(0, 16) : '—';

    wrap.innerHTML = `
      <div class="stat-card">
        <div class="stat-icon">${ICONS.versions}</div>
        <div class="stat-copy"><div class="stat-label">版本</div><div class="stat-value">${versions.length}</div><div class="stat-sub">${esc(countSub)}</div></div>
      </div>
      <div class="stat-card">
        <div class="stat-icon">${ICONS.words}</div>
        <div class="stat-copy"><div class="stat-label">字数</div><div class="stat-value">${fmtNum(meta.wordCount || 0)}</div><div class="stat-sub">${chars}</div></div>
      </div>
      <div class="stat-card">
        <div class="stat-icon">${ICONS.structure}</div>
        <div class="stat-copy"><div class="stat-label">结构</div><div class="stat-value">${meta.paragraphCount != null ? `${meta.paragraphCount} 段` : '—'}</div><div class="stat-sub">${esc(structureSub)}</div></div>
      </div>
      <div class="stat-card">
        <div class="stat-icon">${ICONS.clock}</div>
        <div class="stat-copy"><div class="stat-label">${timeLabel}</div><div class="stat-value" title="${esc(timeIso ? fullTime(timeIso) : '')}">${esc(timeVal)}</div><div class="stat-sub">${esc(timeSub)}</div></div>
      </div>`;
  }

  function versionTypeBadge(v, isLatest, fileExists) {
    const extra = v.type === 'checkpoint'
      ? '<span class="ti-badge checkpoint">检查点</span>'
      : v.type === 'restore'
        ? '<span class="ti-badge restore">恢复</span>'
        : '';
    if (isLatest) {
      if (!fileExists) return '<span class="ti-badge deleted">已删除</span>' + extra;
      return '<span class="ti-badge current">当前</span>' + extra;
    }
    if (v.type === 'import') return '<span class="ti-badge import">初始</span>';
    return extra;
  }

  function renderTimeline() {
    const wrap = $('#timeline');
    const countEl = $('#timelineCount');
    if (!wrap || !state.history) return;
    const versions = currentVersions();
    const draft = currentDraft();
    const exists = state.history.exists;
    const scroll = wrap.scrollTop;
    countEl.textContent = `${versions.length} 个版本${draft ? ' + 草稿' : ''}`;

    if (!versions.length) {
      wrap.innerHTML = '<div class="timeline-empty">还没有版本记录。<br>文档保存后会自动出现在这里。</div>';
      return;
    }

    let html = '';
    if (draft) {
      const active = state.selectedTarget === 'draft';
      const s = draft.summary || {};
      const parts = [];
      if (s.addedChars) parts.push(`<span class="delta add">+${s.addedChars}</span>`);
      if (s.removedChars) parts.push(`<span class="delta del">−${s.removedChars}</span>`);
      if (s.imagesAdded) parts.push('<span class="delta" style="color:#2c7a7b">+图</span>');
      if (s.imagesRemoved) parts.push('<span class="delta" style="color:#b4534b">−图</span>');
      if (s.imagesModified) parts.push('<span class="delta" style="color:var(--amber)">图</span>');
      if (!parts.length) parts.push('<span>正文有改动</span>');
      html += `<button class="timeline-item draft-item${active ? ' active' : ''}" type="button" data-target="draft" title="点击查看未保存草稿与最新版本的差异">
        <span class="node"></span>
        <span class="ti-main">
          <span class="ti-top"><span class="ti-id">未保存草稿</span><span class="ti-badge unsaved">实时</span></span>
          <span class="ti-msg">正在 Word 中编辑 · 点击查看实时差异</span>
          <span class="ti-sub">${parts.join('')}<span>${esc(relativeTime(draft.updatedAt))}</span></span>
        </span>
      </button>`;
    }

    versions.forEach((v, idx) => {
      const isLatest = idx === 0;
      const active = state.selectedTarget === v.id && state.selectedTarget !== 'draft';
      const deltas = summaryDeltaHtml(v.summary);
      html += `<button class="timeline-item${active ? ' active' : ''}${isLatest ? ' latest' : ''}" type="button" data-target="${esc(v.id)}" title="${esc(v.message)}\n${esc(fullTime(v.ts))}">
        <span class="node"></span>
        <span class="ti-main">
          <span class="ti-top"><span class="ti-id">v${v.seq} · ${esc(v.id)}</span>${versionTypeBadge(v, isLatest, exists)}</span>
          <span class="ti-msg">${esc(v.message)}</span>
          <span class="ti-sub">${deltas}<span>${esc(relativeTime(v.ts))}</span></span>
        </span>
      </button>`;
    });

    wrap.innerHTML = html;
    wrap.scrollTop = scroll;

    // On first render of a newly selected file, make the active item visible.
    if (!wrap.dataset.initialized) {
      wrap.dataset.initialized = '1';
      const activeEl = wrap.querySelector('.timeline-item.active');
      if (activeEl && activeEl.scrollIntoView) activeEl.scrollIntoView({ block: 'nearest' });
    }
  }

  function versionOptionLabel(v) {
    return `v${v.seq} · ${v.id} · ${truncate(v.message, 24)}`;
  }

  function updateToolbar() {
    const bar = $('#diffToolbar');
    if (!bar || !state.history) return;
    const versions = currentVersions();
    const draft = currentDraft();
    const target = state.selectedTarget;
    if (!target && versions.length) {
      state.selectedTarget = versions[0].id;
    }
    const sig = JSON.stringify({
      target: state.selectedTarget,
      base: state.baseId,
      draft: !!draft,
      exists: !!state.history.exists,
      versions: versions.map(v => [v.id, v.seq, v.message, v.parentId]),
    });
    if (bar.dataset.sig === sig) return;
    bar.dataset.sig = sig;

    const targetOptions = [];
    if (draft) {
      targetOptions.push(`<option value="draft"${target === 'draft' ? ' selected' : ''}>● 实时草稿（未保存）</option>`);
    }
    for (const v of versions) {
      targetOptions.push(`<option value="${esc(v.id)}"${target === v.id ? ' selected' : ''}>${esc(versionOptionLabel(v))}</option>`);
    }
    const baseOptions = [`<option value="empty"${state.baseId === 'empty' ? ' selected' : ''}>空文档（初始状态）</option>`];
    for (const v of versions.slice().reverse()) {
      if (v.id === target) continue;
      baseOptions.push(`<option value="${esc(v.id)}"${state.baseId === v.id ? ' selected' : ''}>${esc(versionOptionLabel(v))}</option>`);
    }

    const targetVersion = currentTargetVersion();
    const exists = state.history.exists;
    const latest = versions[0];
    let actionHtml = '';
    if (target === 'draft') {
      actionHtml = '<span class="meta-time">保存后自动成为正式版本</span>';
    } else if (targetVersion) {
      const isLatest = latest && targetVersion.id === latest.id;
      if (isLatest && exists) {
        actionHtml = `<button class="btn ghost" type="button" disabled>${ICONS.checkCircle}<span>已是最新</span></button>`;
      } else {
        actionHtml = `<button class="btn danger-ghost" type="button" data-restore="${esc(targetVersion.id)}">${ICONS.restore}<span>恢复此版本</span></button>`;
      }
    }

    bar.innerHTML = `<div class="compare-group">
        <span class="compare-label">基准</span>
        <span class="select-wrap"><select id="baseSelect" aria-label="选择基准版本">${baseOptions.join('')}</select></span>
        <span class="compare-arrow">${ICONS.arrowRight}</span>
        <span class="compare-label">目标</span>
        <span class="select-wrap"><select id="targetSelect" aria-label="选择目标版本">${targetOptions.join('')}</select></span>
      </div>
      <div class="diff-actions">${actionHtml}</div>`;
  }

  function updateMeta() {
    const wrap = $('#diffMeta');
    if (!wrap || !state.history) return;
    const versions = currentVersions();
    const draft = currentDraft();
    const target = currentTargetVersion();
    const diff = state.diff;

    let pill = '';
    let ts = null;
    let summary = null;
    let identical = false;
    let formatOnly = false;

    if (state.selectedTarget === 'draft' && draft) {
      pill = '<span class="version-pill"><span class="dot" style="background:#f0b45b"></span>实时草稿 · 未保存</span>';
      ts = draft.updatedAt;
      summary = draft.summary || {};
      if (diff && !diff.error) {
        summary = diff.summary || summary;
        identical = !!diff.identical;
        formatOnly = !!diff.formatOnly;
      }
    } else if (target) {
      pill = `<span class="version-pill"><span class="dot"></span>v${target.seq} · ${esc(target.id)}</span>`;
      ts = target.ts;
      summary = target.summary || {};
      if (diff && !diff.error) {
        summary = diff.summary || summary;
        identical = !!diff.identical;
        formatOnly = !!diff.formatOnly;
      }
    } else {
      wrap.innerHTML = '<span class="meta-time">请选择一个版本查看详情</span>';
      return;
    }

    const chips = summaryChipsHtml(summary, { identical, formatOnly });
    wrap.innerHTML = `${pill}${chips}<span class="meta-spacer"></span><span class="meta-time" title="${esc(ts ? fullTime(ts) : '')}">${esc(ts ? relativeTime(ts) : '')}</span>`;
  }

  function updateAllMetaUI() {
    updateHeader();
    updateStats();
    renderTimeline();
    updateToolbar();
    updateMeta();
  }

  // ================= Diff rendering =================

  const GUTTER = { context: '·', added: '+', removed: '−', modified: '~' };

  function renderSegments(segments) {
    return (segments || []).map(seg => {
      if (seg.type === 'add') return `<span class="seg-add">${esc(seg.text)}</span>`;
      if (seg.type === 'del') return `<span class="seg-del">${esc(seg.text)}</span>`;
      return esc(seg.text);
    }).join('');
  }

  function styleChipHtml(style) {
    if (!style || style === '正文') return '';
    const heading = /^标题/.test(style) ? ' heading' : '';
    return `<span class="style-chip${heading}">${esc(style)}</span>`;
  }

  function renderParagraphBlock(b) {
    const kind = b.kind || 'context';
    const gutter = GUTTER[kind] || '·';
    const isModified = kind === 'modified';
    let meta = `<span class="block-label">${esc(b.label || '')}</span>`;
    if (b.style) meta += styleChipHtml(b.style);
    if (b.styleChange) {
      meta += `<span class="change-chip">样式 ${esc(b.styleChange.from)} → ${esc(b.styleChange.to)}</span>`;
    }
    if (b.section && !/页眉|页脚/.test(b.label || '')) {
      meta += `<span class="section-chip">${esc(b.section)}</span>`;
    }

    let content;
    if (isModified) {
      const segs = b.segments || [{ type: 'same', text: b.text || '' }];
      content = renderSegments(segs);
    } else {
      content = esc(b.text || '');
    }
    return `<div class="block ${kind}">
      <div class="gutter">${gutter}</div>
      <div class="block-content">
        <div class="block-meta">${meta}</div>
        <p class="block-text">${content}</p>
      </div>
    </div>`;
  }

  function renderTableBlock(b) {
    const kind = b.kind || 'context';
    const gutter = GUTTER[kind] || '·';
    const rows = b.rows || [];
    const cols = b.colCount || rows.reduce((m, r) => Math.max(m, (r.cells || []).length), 0);
    let meta = `<span class="block-label">${esc(b.label || '')}</span>`;
    meta += `<span class="section-chip">${rows.length} 行 × ${cols} 列</span>`;
    if (b.kind === 'modified') meta += '<span class="change-chip">表格内容变化</span>';

    const rowsHtml = rows.map(row => {
      const rk = row.kind || 'context';
      const cells = row.cells || [];
      let tds = `<td class="gutter-cell">${GUTTER[rk] || '·'}</td>`;
      for (let c = 0; c < cols; c++) {
        const cell = cells[c];
        if (!cell) {
          tds += '<td class="cell-empty"></td>';
        } else {
          const segs = cell.segments || [{ type: 'same', text: cell.text || '' }];
          tds += `<td>${renderSegments(segs)}</td>`;
        }
      }
      return `<tr class="row-${rk}">${tds}</tr>`;
    }).join('');

    return `<div class="block table-block ${kind}">
      <div class="gutter">${gutter}</div>
      <div class="block-content">
        <div class="block-meta">${meta}</div>
        <div class="table-scroll"><table class="diff-table"><tbody>${rowsHtml}</tbody></table></div>
      </div>
    </div>`;
  }

  function renderImageFigure(src, caption, extraClass = '', unsupported = false) {
    if (src && /^data:image\//i.test(src)) {
      return `<figure class="image-figure ${extraClass}">
        <img src="${esc(src)}" alt="${esc(caption)}" loading="lazy" />
        <figcaption>${esc(caption)}</figcaption>
      </figure>`;
    }
    const hint = unsupported
      ? '这种矢量图格式（EMF / WMF / TIFF）无法在应用内预览，但图片已完整保存在版本里'
      : '已检测到这张图片，但当前来源（例如未保存草稿）暂时无法生成预览';
    return `<figure class="image-figure ${extraClass} image-placeholder">
      <div class="image-placeholder-icon">${ICONS.structure}</div>
      <div class="image-placeholder-text">${esc(hint)}</div>
      <figcaption>${esc(caption)}</figcaption>
    </figure>`;
  }

  function renderImageBlock(b) {
    const kind = b.kind || 'context';
    const gutter = GUTTER[kind] || '·';
    const shortHash = h => (h ? String(h).slice(0, 8) : '');
    let meta = `<span class="block-label">${esc(b.label || '图片')}</span>`;
    let badge = '';
    if (kind === 'added') badge = '<span class="change-chip add-chip">新增图片</span>';
    else if (kind === 'removed') badge = '<span class="change-chip del-chip">删除图片</span>';
    else if (kind === 'modified') badge = '<span class="change-chip">替换图片</span>';
    else badge = '<span class="section-chip">未变化</span>';
    if (b.section && !/页眉|页脚/.test(b.label || '')) {
      meta += `<span class="section-chip">${esc(b.section)}</span>`;
    }
    meta += badge;

    let body = '';
    if (kind === 'modified') {
      const oldCap = `旧图片 · ${shortHash(b.oldHash)}${b.oldMedia ? ' · ' + b.oldMedia.split('/').pop() : ''}`;
      const newCap = `新图片 · ${shortHash(b.newHash)}${b.media ? ' · ' + b.media.split('/').pop() : ''}`;
      body = `<div class="image-compare">
        <div class="image-side old">${renderImageFigure(b.oldDataUrl, oldCap, 'removed', b.previewUnsupported)}</div>
        <div class="image-arrow">${ICONS.arrowRight}</div>
        <div class="image-side new">${renderImageFigure(b.newDataUrl, newCap, 'added', b.previewUnsupported)}</div>
      </div>`;
    } else {
      const cap = `${shortHash(b.hash)}${b.media ? ' · ' + b.media.split('/').pop() : ''}` + (kind === 'added' ? ' · 新增' : kind === 'removed' ? ' · 已删除' : '');
      body = `<div class="image-single">${renderImageFigure(b.dataUrl, cap, kind, b.previewUnsupported)}</div>`;
    }

    return `<div class="block image-block ${kind}">
      <div class="gutter">${gutter}</div>
      <div class="block-content">
        <div class="block-meta">${meta}</div>
        ${body}
      </div>
    </div>`;
  }

  function renderHunk(hunk) {
    const blocksHtml = (hunk.blocks || []).map(b => {
      if (b.type === 'table') return renderTableBlock(b);
      if (b.type === 'image') return renderImageBlock(b);
      return renderParagraphBlock(b);
    }).join('');
    return `<section class="hunk">
      <div class="hunk-head">${ICONS.hunk}<span class="hunk-label">${esc(hunk.label || '修改')}</span><span class="hunk-count">${hunk.changeCount || 1} 处变化</span></div>
      <div class="hunk-body">${blocksHtml}</div>
    </section>`;
  }

  function renderDiffBody() {
    const wrap = $('#diffBody');
    if (!wrap) return;

    if (state.loadingDiff && !state.diff) {
      wrap.innerHTML = '<div class="diff-loading"><div class="skeleton"></div><div class="skeleton" style="height:120px"></div><div class="skeleton" style="height:84px"></div></div>';
      return;
    }
    if (state.diffError) {
      wrap.innerHTML = `<div class="diff-error"><div class="diff-empty-title">暂时无法生成对比</div><div class="diff-empty-sub">${esc(state.diffError)}</div></div>`;
      return;
    }
    const diff = state.diff;
    if (!diff) {
      wrap.innerHTML = '<div class="diff-empty"><div class="diff-empty-title">选择一个版本开始查看</div><div class="diff-empty-sub">点击左侧时间线中的任意版本，或选择实时草稿查看未保存修改。</div></div>';
      return;
    }
    if (diff.error) {
      wrap.innerHTML = `<div class="diff-error"><div class="diff-empty-title">暂时无法生成对比</div><div class="diff-empty-sub">${esc(diff.error)}</div></div>`;
      return;
    }

    if (diff.identical) {
      if (diff.formatOnly) {
        wrap.innerHTML = `<div class="format-banner">
          <div class="format-icon">${ICONS.sparkles}</div>
          <div><div class="format-title">文字内容没有变化，检测到格式或排版调整</div>
          <div class="format-sub">字体、加粗、段落样式或页眉页脚等版式发生了变化。这个版本已经完整保存原文件，点击「恢复此版本」可以还原排版。</div></div>
        </div>`;
      } else {
        wrap.innerHTML = `<div class="format-banner">
          <div class="format-icon neutral">${ICONS.info}</div>
          <div><div class="format-title">两个版本的内容完全一致</div>
          <div class="format-sub">所选的基准版本与目标版本在文字、样式和图片上完全相同，没有需要显示的差异。</div></div>
        </div>`;
      }
      return;
    }

    const hunks = diff.hunks || [];
    if (!hunks.length) {
      wrap.innerHTML = `<div class="format-banner">
        <div class="format-icon neutral">${ICONS.info}</div>
        <div><div class="format-title">没有可显示的段落差异</div>
        <div class="format-sub">可能只有文档属性或不可见结构发生了变化，原文件已完整保留在历史中。</div></div>
      </div>`;
      return;
    }
    wrap.innerHTML = `<div class="hunks">${hunks.map(renderHunk).join('')}</div>`;
  }

  // ================= Data loading =================

  function defaultBaseForTarget(targetId, versions) {
    if (!targetId) return 'empty';
    if (targetId === 'draft') return versions[0] ? versions[0].id : 'empty';
    const v = versions.find(x => x.id === targetId);
    if (!v) return 'empty';
    return v.parentId || 'empty';
  }

  async function loadDiff(opts = {}) {
    if (!state.history || !state.selectedTarget || !state.selectedRel) return;
    const reqId = ++state.diffRequestId;
    state.loadingDiff = true;
    state.diffError = null;
    if (!opts.silent) {
      state.diff = null;
      renderDiffBody();
      updateMeta();
    } else if ($('#diffBody')) {
      $('#diffBody').style.opacity = '0.72';
    }
    let res;
    try {
      res = await api.getDiff({ rel: state.selectedRel, fromId: state.baseId, toId: state.selectedTarget });
    } catch (err) {
      res = { error: err && err.message ? err.message : '无法生成差异' };
    }
    if (reqId !== state.diffRequestId) return;
    state.loadingDiff = false;
    if (res && res.error) {
      state.diffError = res.error;
      state.diff = null;
    } else {
      state.diff = res;
    }
    if ($('#diffBody')) $('#diffBody').style.opacity = '';
    updateMeta();
    renderDiffBody();
  }

  async function loadHistory(rel, opts = {}) {
    if (state.selectedRel !== rel) return;
    let h;
    try {
      h = await api.getHistory(rel);
    } catch (err) {
      h = { error: err && err.message ? err.message : '读取版本历史失败' };
    }
    if (state.selectedRel !== rel) return;
    if (!h || h.error) {
      state.history = null;
      state.diff = null;
      state.diffError = (h && h.error) || '读取版本历史失败';
      updateAllMetaUI();
      renderDiffBody();
      return;
    }
    state.history = h;
    if (h.draft && h.draft.active) state.draftStates.set(rel, h.draft);
    else state.draftStates.delete(rel);

    const versions = h.versions || [];
    let target = state.selectedTarget;
    let base = state.baseId;
    let follow = state.followLatest;

    if (opts.follow) {
      follow = true;
      if (!opts.forceVersion && h.draft && h.draft.active) target = 'draft';
      else target = versions[0] ? versions[0].id : null;
      base = defaultBaseForTarget(target, versions);
    } else if (opts.keepSelection && target &&
        (target === 'draft' ? (h.draft && h.draft.active) : versions.some(v => v.id === target))) {
      // keep the user's current target and comparison base
      if (base && base !== 'empty' && !versions.some(v => v.id === base)) base = 'empty';
      if (base === target) base = defaultBaseForTarget(target, versions);
    } else {
      if (opts.preferDraft && h.draft && h.draft.active) target = 'draft';
      else target = versions[0] ? versions[0].id : null;
      base = defaultBaseForTarget(target, versions);
      follow = true;
    }

    if (target !== 'draft' && !versions.some(v => v.id === target)) {
      target = versions[0] ? versions[0].id : null;
      base = defaultBaseForTarget(target, versions);
    }
    if (base !== 'empty' && !versions.some(v => v.id === base)) base = 'empty';
    if (base === target) base = defaultBaseForTarget(target, versions);

    state.selectedTarget = target;
    state.baseId = base;
    state.followLatest = follow;
    updateAllMetaUI();
    if (!opts.skipDiff) await loadDiff({ silent: true });
  }

  async function selectFile(rel) {
    if (!state.files.some(f => f.rel === rel)) return;
    if (state.editor.open) {
      if (rel === state.selectedRel) return;
      const left = await closeEditor();
      if (!left) return;
    }
    if (state.selectedRel === rel && state.history) return;
    state.selectedRel = rel;
    state.history = null;
    state.selectedTarget = null;
    state.baseId = null;
    state.diff = null;
    state.diffError = null;
    state.followLatest = true;
    // 仅更新选中态，避免重建列表 DOM 打断双击事件
    document.querySelectorAll('#fileList .file-item').forEach(el => {
      el.classList.toggle('active', el.dataset.rel === rel);
    });
    renderWorkspaceShell();
    await loadHistory(rel, { follow: true });
  }

  async function chooseWorkspace() {
    if (state.busy) return;
    if (state.editor.open) {
      const left = await closeEditor();
      if (!left) return;
    }
    setBusy(true, '等待选择文件夹', '选择存放 Word 文档的文件夹');
    try {
      const res = await api.chooseWorkspace();
      if (!res || res.canceled) {
        setBusy(false);
        return;
      }
      setBusy(true, '正在整理版本历史', '首次打开文件夹时会为已有文档建立初始版本');
      await applyIncomingState(res.state, { reset: true });
      setBusy(false);
      toast('已开始管理这个文件夹，保存文档即自动记录版本', 'success');
    } catch (err) {
      setBusy(false);
      toast((err && err.message) || '无法打开这个文件夹', 'error', 5000);
    }
  }

  async function applyIncomingState(payload, opts = {}) {
    const prevFolder = state.workspace ? state.workspace.folder : null;
    const prevSelected = state.selectedRel;
    state.workspace = payload.workspace || null;
    state.files = payload.files || [];
    if (payload.settings) state.settings = { ...state.settings, ...payload.settings };
    if (payload.wordStatus) state.wordStatus = payload.wordStatus;

    const relSet = new Set(state.files.map(f => f.rel));
    for (const key of Array.from(state.draftStates.keys())) {
      if (!relSet.has(key)) state.draftStates.delete(key);
    }

    renderSidebar();

    if (!state.workspace) {
      state.selectedRel = null;
      state.history = null;
      state.selectedTarget = null;
      state.diff = null;
      renderWelcome();
      return;
    }
    if (!state.files.length) {
      state.selectedRel = null;
      state.history = null;
      state.selectedTarget = null;
      state.diff = null;
      renderNoDocs();
      return;
    }

    const folderChanged = prevFolder !== state.workspace.folder || opts.reset;
    const selectedStillThere = !folderChanged && prevSelected && relSet.has(prevSelected);
    if (!selectedStillThere) {
      state.selectedRel = state.files[0].rel;
      state.history = null;
      state.selectedTarget = null;
      state.baseId = null;
      state.diff = null;
      state.diffError = null;
      state.followLatest = true;
    }
    const timelineEl = $('#timeline');
    if (timelineEl) timelineEl.dataset.initialized = '';
    renderWorkspaceShell();
    renderFileList();
    await loadHistory(state.selectedRel, { follow: true, preferDraft: true });
  }

  // ================= Draft events =================

  function applyDraftEvent(payload) {
    const { rel, state: incoming } = payload || {};
    if (!rel) return;
    if (incoming && incoming.active) state.draftStates.set(rel, incoming);
    else state.draftStates.delete(rel);
    renderFileList();
    if (state.editor.open) {
      refreshEditorStatus();
      return;
    }
    if (rel !== state.selectedRel || !state.history) return;

    if (incoming && incoming.active) state.history.draft = { ...incoming };
    else state.history.draft = { active: false };

    const versions = currentVersions();

    if (incoming && incoming.active) {
      if (state.followLatest || state.selectedTarget === 'draft') {
        const wasDraft = state.selectedTarget === 'draft';
        state.selectedTarget = 'draft';
        state.baseId = versions[0] ? versions[0].id : 'empty';
        state.followLatest = true;
        updateAllMetaUI();
        // Avoid flashing a skeleton for every keystroke; swap diff when ready.
        loadDiff({ silent: wasDraft });
        return;
      }
      updateAllMetaUI();
      return;
    }

    // Draft disappeared (saved / closed / undone / disabled)
    if (state.selectedTarget === 'draft') {
      state.selectedTarget = versions[0] ? versions[0].id : null;
      state.baseId = defaultBaseForTarget(state.selectedTarget, versions);
      state.followLatest = true;
      updateAllMetaUI();
      loadDiff({ silent: true });
      return;
    }
    updateAllMetaUI();
  }

  // ================= In-app editor =================

  function editorNoticeText() {
    const ed = state.editor;
    const rel = ed.rel;
    const draft = draftFor(rel);
    const parts = [];
    if (draft) parts.push('检测到 Word 中有未保存的草稿：在应用内保存会覆盖 Word 里的未保存内容。');
    if (state.wordStatus && state.wordStatus.connected) {
      parts.push('若该文档正在 Word 中打开，应用内保存（停止输入约 1.5 秒后自动保存）会即时把正文和图片同步到 Word 窗口。');
    } else {
      parts.push('修改停止约 1.5 秒后会自动保存并生成新版本；如果同时用 Word 打开这篇文档，保存时会自动把内容同步到 Word。');
    }
    parts.push('Ctrl+S 可立即保存。');
    return parts.join('');
  }

  function refreshEditorStatus() {
    const el = $('#editorSaveState');
    const ed = state.editor;
    if (el) {
      el.classList.remove('saving', 'dirty', 'saved', 'error');
      if (!ed.ready && !ed.error) {
        el.textContent = '准备编辑器…';
      } else if (ed.error && (!ed.ready || (!ed.saving && ed.dirty))) {
        el.textContent = ed.ready ? '保存失败 · 请点击保存重试' : '编辑器加载失败';
        el.classList.add('error');
      } else if (ed.saving) {
        el.textContent = '正在保存…';
        el.classList.add('saving');
      } else if (ed.dirty) {
        el.textContent = '有未保存修改';
        el.classList.add('dirty');
      } else if (ed.savedAt) {
        el.textContent = `已保存${ed.synced ? '并同步到 Word' : ''} · ${hhmmss(ed.savedAt)}`;
        el.classList.add('saved');
      } else if (ed.ready) {
        el.textContent = '已就绪 · 编辑后自动保存';
        el.classList.add('saved');
      } else {
        el.textContent = '准备编辑器…';
      }
    }
    const notice = $('#editorNotice');
    if (notice) notice.textContent = editorNoticeText();
    const saveBtn = $('#btnEditorSave');
    if (saveBtn) saveBtn.disabled = !ed.ready || !!ed.error && !ed.dirty;
  }

  function editorShellHtml() {
    const rel = state.editor.rel || state.selectedRel || '';
    const f = state.files.find(x => x.rel === rel);
    const name = f ? f.name : rel.split('/').pop();
    const tile = /\.docm$/i.test(name) ? 'M' : 'W';
    return `<div class="editor-shell">
      <header class="editor-topbar">
        <div class="editor-head-left">
          <button class="btn ghost" id="btnEditorBack" type="button" title="保存并返回版本历史">← 返回版本历史</button>
          <div class="doc-tile">${tile}</div>
          <div class="doc-title-wrap">
            <h1 class="doc-title">${esc(name)}<span class="editor-mode-chip">${ICONS.edit} 软件内编辑</span></h1>
            <div class="doc-path">${esc(state.workspace ? state.workspace.name : '')} / ${esc(rel)}</div>
          </div>
        </div>
        <div class="top-actions editor-actions">
          <span class="editor-save-state" id="editorSaveState">准备编辑器…</span>
          <button class="btn ghost" id="btnEditorOpenWord" type="button" title="在 Microsoft Word 中打开这份文档">${ICONS.open}<span>在 Word 中打开</span></button>
          <button class="btn primary" id="btnEditorSave" type="button" title="立即保存（Ctrl+S）" disabled>${ICONS.checkCircle}<span>保存</span></button>
        </div>
      </header>
      <div class="editor-notice" id="editorNotice"></div>
      <div class="editor-stage">
        <div class="editor-toolbar-host" id="sdToolbar"></div>
        <div class="editor-doc-host" id="sdEditor"></div>
        <div class="editor-loading" id="editorLoading">
          <div class="editor-loading-card">
            <div class="editor-spinner"></div>
            <div class="editor-loading-title">正在载入内置编辑器…</div>
            <div class="editor-loading-sub">首次打开需要加载编辑器组件，稍等片刻</div>
          </div>
        </div>
      </div>
    </div>`;
  }

  function renderEditorShell() {
    $('#main').innerHTML = editorShellHtml();
    refreshEditorStatus();
  }

  function showEditorError(message) {
    const loadingEl = $('#editorLoading');
    if (loadingEl) loadingEl.remove();
    const host = $('#sdEditor');
    if (host) {
      host.innerHTML = `<div class="editor-error-card">
        <div class="editor-error-title">无法在内置编辑器中打开这篇文档</div>
        <div class="editor-error-sub">${esc(message || '未知错误')}</div>
        <button class="btn primary" id="btnEditorBack2" type="button">返回版本历史</button>
      </div>`;
    }
    const tb = $('#sdToolbar');
    if (tb) tb.innerHTML = '';
  }

  async function openEditor(rel) {
    const ed = state.editor;
    if (ed.open || state.busy || !rel) return;
    const f = state.files.find(x => x.rel === rel);
    if (!f || !f.exists) {
      toast('文件当前不存在，请先恢复一个历史版本再编辑', 'error');
      return;
    }
    Object.assign(ed, {
      open: true,
      rel,
      instance: null,
      ready: false,
      loading: true,
      error: null,
      dirty: false,
      saving: false,
      savedAt: null,
      revision: 0,
      pendingSave: false,
      synced: false,
    });
    if (ed.saveTimer) { clearTimeout(ed.saveTimer); ed.saveTimer = null; }
    renderEditorShell();

    let res;
    try {
      res = await api.editorLoad(rel);
    } catch (err) {
      res = { ok: false, error: (err && err.message) || '无法读取文档' };
    }
    if (!ed.open || ed.rel !== rel) return;
    if (!res || !res.ok) {
      ed.loading = false;
      ed.error = (res && res.error) || '无法读取文档';
      showEditorError(ed.error);
      refreshEditorStatus();
      return;
    }
    if (res.draftActive && !draftFor(rel)) {
      // Keep sidebar badge in sync even if the draft event was missed.
      state.draftStates.set(rel, { active: true });
      renderFileList();
    }

    try {
      const SuperDocCtor = await ensureSuperDocAssets();
      if (!ed.open || ed.rel !== rel) return;
      const bytes = base64ToBytes(res.dataBase64);
      const blob = new Blob([bytes], { type: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document' });
      const hostToolbar = $('#sdToolbar');
      const hostDoc = $('#sdEditor');
      if (!hostToolbar || !hostDoc) return;
      const sd = new SuperDocCtor({
        selector: '#sdEditor',
        document: blob,
        documentMode: 'editing',
        title: f.name,
        user: { name: 'WordGit 用户', email: 'wordgit@local' },
        telemetry: { enabled: false },
        ui: {
          toolbar: { container: '#sdToolbar' },
          comments: false,
          loading: false,
        },
        onReady: () => {
          if (!ed.open || ed.rel !== rel) return;
          if (ed.instance && ed.instance !== sd) return;
          ed.ready = true;
          ed.loading = false;
          const loadingEl = $('#editorLoading');
          if (loadingEl) loadingEl.remove();
          refreshEditorStatus();
        },
        onEditorUpdate: () => {
          if (!ed.open || ed.rel !== rel || !ed.ready) return;
          if (ed.instance && ed.instance !== sd) return;
          markEditorDirty();
        },
        onContentError: (payload) => {
          const msg = (payload && (payload.errorMessage || payload.message)) || '文档内容解析遇到问题';
          toast('编辑器提示：' + String(msg).slice(0, 200), 'info', 4200);
        },
        onException: (payload) => {
          console.error('SuperDoc exception', payload);
        },
      });
      ed.instance = sd;
    } catch (err) {
      if (!ed.open || ed.rel !== rel) return;
      ed.loading = false;
      ed.error = (err && err.message) || '无法启动内置编辑器';
      showEditorError(ed.error);
      refreshEditorStatus();
    }
  }

  function markEditorDirty() {
    const ed = state.editor;
    if (!ed.open || !ed.ready) return;
    ed.dirty = true;
    ed.revision += 1;
    ed.error = null;
    refreshEditorStatus();
    if (ed.saveTimer) clearTimeout(ed.saveTimer);
    ed.saveTimer = setTimeout(() => {
      ed.saveTimer = null;
      saveEditorNow({ auto: true });
    }, 1400);
  }

  function scheduleEditorRetry() {
    const ed = state.editor;
    if (!ed.open || !ed.ready) return;
    if (ed.saveTimer) clearTimeout(ed.saveTimer);
    ed.saveTimer = setTimeout(() => {
      ed.saveTimer = null;
      saveEditorNow({ auto: true });
    }, 600);
  }

  async function saveEditorNow(opts = {}) {
    const ed = state.editor;
    if (!ed.open || !ed.ready || !ed.instance) {
      return { ok: false, error: ed.error || '编辑器尚未就绪' };
    }
    if (ed.saving) {
      ed.pendingSave = true;
      return { ok: false, pending: true };
    }
    if (!ed.dirty && !opts.force) return { ok: true, unchanged: true };
    if (ed.saveTimer) { clearTimeout(ed.saveTimer); ed.saveTimer = null; }
    const rel = ed.rel;
    const revAtStart = ed.revision;
    ed.saving = true;
    ed.error = null;
    ed.pendingSave = false;
    refreshEditorStatus();
    try {
      let blob;
      try {
        blob = await ed.instance.export({ triggerDownload: false });
      } catch (err) {
        throw new Error('导出 Word 内容失败：' + ((err && err.message) || '未知错误'));
      }
      if (!blob) throw new Error('导出 Word 内容失败');
      const buf = await blob.arrayBuffer();
      const dataBase64 = bytesToBase64(new Uint8Array(buf));
      const res = await api.editorSave({ rel, dataBase64 });
      if (!ed.open || ed.rel !== rel) return res || { ok: false };
      if (!res || !res.ok) throw new Error((res && res.error) || '保存失败');
      ed.savedAt = new Date();
      ed.synced = !!res.synced;
      ed.error = null;
      if (ed.revision === revAtStart) ed.dirty = false;
      else { ed.dirty = true; scheduleEditorRetry(); }
      ed.saving = false;
      refreshEditorStatus();
      if (ed.pendingSave && ed.dirty) { ed.pendingSave = false; saveEditorNow({ auto: true }); }
      if (!opts.auto) {
        if (res.synced) toast('已保存，并同步到 Word 中打开的文档', 'success');
        else if (res.unchanged) toast('内容没有变化', 'info');
        else toast('已保存，并生成新版本', 'success');
      }
      return res;
    } catch (err) {
      ed.saving = false;
      ed.dirty = true;
      ed.error = (err && err.message) || '保存失败';
      refreshEditorStatus();
      if (!opts.auto) toast(ed.error, 'error', 5200);
      else toast('自动保存失败：' + ed.error, 'error', 4800);
      return { ok: false, error: ed.error };
    }
  }

  async function closeEditor(opts = {}) {
    const ed = state.editor;
    if (!ed.open) return true;
    if (ed.ready && ed.dirty) {
      const saved = await saveEditorNow({ auto: false });
      if (!saved || !saved.ok) {
        let leave = false;
        try {
          leave = window.confirm('文档还没有保存成功：' + (ed.error || '未知错误') + '\n\n仍要放弃这些修改并返回吗？');
        } catch (_) {
          leave = false;
        }
        if (!leave) return false;
      }
    }
    const rel = ed.rel;
    if (ed.saveTimer) { clearTimeout(ed.saveTimer); ed.saveTimer = null; }
    try {
      if (ed.instance && typeof ed.instance.destroy === 'function') ed.instance.destroy();
    } catch (_) { /* ignore */ }
    Object.assign(ed, {
      open: false,
      rel: null,
      instance: null,
      ready: false,
      loading: false,
      error: null,
      dirty: false,
      saving: false,
      savedAt: null,
      revision: 0,
      pendingSave: false,
      synced: false,
    });
    if (rel && state.files.some(f => f.rel === rel)) state.selectedRel = rel;
    if (opts.skipReload) return true;
    if (state.selectedRel && state.files.some(f => f.rel === state.selectedRel)) {
      renderWorkspaceShell();
      renderFileList();
      state.history = null;
      state.selectedTarget = null;
      state.baseId = null;
      state.diff = null;
      state.diffError = null;
      state.followLatest = true;
      await loadHistory(state.selectedRel, { follow: true, preferDraft: true });
    } else {
      renderSidebar();
      renderWelcome();
    }
    return true;
  }

  // ================= Actions =================

  async function openCurrentDoc() {
    if (!state.selectedRel) return;
    const res = await api.openDoc(state.selectedRel);
    if (!res || !res.ok) toast((res && res.error) || '无法打开文档', 'error');
  }

  async function openDocByRel(rel) {
    if (!rel) return;
    const f = state.files.find(x => x.rel === rel);
    if (f && !f.exists) {
      toast('文件当前不存在，请先恢复一个历史版本再打开', 'error');
      return;
    }
    const res = await api.openDoc(rel);
    if (!res || !res.ok) toast((res && res.error) || '无法打开文档', 'error');
  }

  async function revealCurrentDoc() {
    if (!state.selectedRel) return;
    await api.revealDoc(state.selectedRel);
  }

  async function toggleDraftFeature() {
    if (state.busy) return;
    const next = !state.settings.liveDraftsEnabled;
    state.settings.liveDraftsEnabled = next;
    renderSidebarStatus();
    try {
      const newState = await api.updateSettings({ liveDraftsEnabled: next });
      if (newState) {
        state.settings = { ...state.settings, ...(newState.settings || {}) };
        state.wordStatus = newState.wordStatus || state.wordStatus;
      }
      renderSidebarStatus();
      toast(next ? '已开启 Word 实时草稿追踪' : '已暂停 Word 实时草稿追踪', 'info');
    } catch (err) {
      toast('切换设置失败', 'error');
    }
  }

  // ================= Modals =================

  function renderModal() {
    const root = $('#modalRoot');
    if (!state.modal) {
      root.innerHTML = '';
      return;
    }
    const m = state.modal;
    if (m.type === 'checkpoint') {
      const f = selectedFile();
      const draft = draftFor(m.rel);
      root.innerHTML = `<div class="modal-backdrop" data-backdrop="1">
        <div class="modal" role="dialog" aria-modal="true" aria-label="保存检查点">
          <div class="modal-head">
            <div class="modal-icon">${ICONS.edit}</div>
            <div><div class="modal-title">保存检查点</div><div class="modal-sub">${esc(f ? f.name : '')}</div></div>
            <button class="modal-close" type="button" data-modal-close="1" aria-label="关闭">×</button>
          </div>
          <label class="modal-label" for="checkpointInput">给这个版本写一句说明</label>
          <input id="checkpointInput" class="modal-input" type="text" maxlength="120" placeholder="例如：按导师意见完成第二节修改" value="${esc(m.value || '')}" autocomplete="off" ${m.busy ? 'disabled' : ''} />
          <div class="quick-chips">${QUICK_MESSAGES.map(t => `<button class="chip-btn" type="button" data-quick="${esc(t)}" ${m.busy ? 'disabled' : ''}>${esc(t)}</button>`).join('')}</div>
          ${draft ? `<div class="modal-note warn">检测到 Word 中有未保存的修改。检查点记录的是磁盘上已保存的内容，请先在 Word 中按 Ctrl+S 保存，再创建检查点。</div>` : ''}
          <div class="modal-note">检查点会永久保留在时间线中，方便以后快速定位和恢复。最多 120 字。</div>
          <div class="modal-error" id="modalError">${esc(m.error || '')}</div>
          <div class="modal-actions">
            <button class="btn ghost" type="button" data-modal-close="1" ${m.busy ? 'disabled' : ''}>取消</button>
            <button class="btn primary" id="checkpointSubmit" type="button" ${m.busy ? 'disabled' : ''}>${m.busy ? '正在保存…' : '保存检查点'}</button>
          </div>
        </div>
      </div>`;
      const input = $('#checkpointInput');
      if (input && !m.busy) {
        setTimeout(() => { input.focus(); input.setSelectionRange(input.value.length, input.value.length); }, 20);
      }
    } else if (m.type === 'restore') {
      const f = selectedFile();
      const versions = currentVersions();
      const v = versions.find(x => x.id === m.versionId);
      const draft = draftFor(m.rel);
      root.innerHTML = `<div class="modal-backdrop" data-backdrop="1">
        <div class="modal" role="dialog" aria-modal="true" aria-label="恢复历史版本">
          <div class="modal-head">
            <div class="modal-icon danger">${ICONS.restore}</div>
            <div><div class="modal-title">恢复到 v${v ? v.seq : ''}？</div><div class="modal-sub">恢复操作会生成一个新版本，历史不会丢失</div></div>
            <button class="modal-close" type="button" data-modal-close="1" aria-label="关闭" ${m.busy ? 'disabled' : ''}>×</button>
          </div>
          <div class="confirm-target">
            <div class="confirm-doc">${esc(f ? f.name : '')}</div>
            <div class="confirm-version">
              <span class="mono">v${v ? v.seq : ''} · ${esc(v ? v.id : '')}</span>
              <span>${esc(v ? v.message : '')}</span>
              <span>· ${esc(v ? relativeTime(v.ts) : '')}</span>
            </div>
          </div>
          <div class="modal-note">当前文件内容会先保留在时间线中。恢复完成后，WordGit 会以「恢复自 ${esc(m.versionId)}」为说明创建一个新版本，你随时可以再退回。</div>
          ${draft ? '<div class="modal-note warn">Word 中有未保存的修改：建议先在 Word 中保存或关闭该文档，再执行恢复，以免未保存内容覆盖恢复结果。</div>' : '<div class="modal-note warn">如果该文档正在 Word 中打开，请先关闭它；否则恢复可能失败。</div>'}
          <div class="modal-error" id="modalError">${esc(m.error || '')}</div>
          <div class="modal-actions">
            <button class="btn ghost" type="button" data-modal-close="1" ${m.busy ? 'disabled' : ''}>取消</button>
            <button class="btn danger" id="restoreConfirm" type="button" ${m.busy ? 'disabled' : ''}>${m.busy ? '正在恢复…' : '确认恢复'}</button>
          </div>
        </div>
      </div>`;
    }
  }

  function openCheckpointModal() {
    const f = selectedFile();
    if (!f) return;
    if (!f.exists) {
      toast('文件已被删除，请先从时间线恢复一个版本', 'error');
      return;
    }
    state.modal = { type: 'checkpoint', rel: f.rel, value: '', error: '', busy: false };
    renderModal();
  }

  function openRestoreModal(versionId) {
    const f = selectedFile();
    if (!f) return;
    if (!currentVersions().some(v => v.id === versionId)) return;
    state.modal = { type: 'restore', rel: f.rel, versionId, error: '', busy: false };
    renderModal();
  }

  function closeModal() {
    if (state.modal && state.modal.busy) return;
    state.modal = null;
    renderModal();
  }

  function setModalError(message) {
    if (!state.modal) return;
    state.modal.error = message || '';
    const el = $('#modalError');
    if (el) el.textContent = state.modal.error;
  }

  async function submitCheckpoint() {
    if (!state.modal || state.modal.type !== 'checkpoint' || state.modal.busy) return;
    const input = $('#checkpointInput');
    const message = input ? input.value.trim() : '';
    if (!message) {
      setModalError('请先写一句版本说明');
      if (input) input.focus();
      return;
    }
    const modal = state.modal;
    modal.value = message;
    modal.busy = true;
    modal.error = '';
    renderModal();
    let res;
    try {
      res = await api.checkpoint({ rel: modal.rel, message });
    } catch (err) {
      res = { ok: false, error: (err && err.message) || '保存检查点失败' };
    }
    if (!res || !res.ok) {
      if (state.modal) {
        state.modal.busy = false;
        state.modal.value = message;
        state.modal.error = (res && res.error) || '保存检查点失败';
        renderModal();
      }
      return;
    }
    state.modal = null;
    renderModal();
    toast(`检查点已保存 · v${res.version.seq} ${res.version.id}`, 'success');
    state.followLatest = true;
    await loadHistory(modal.rel, { follow: true, forceVersion: true, keepSelection: true });
  }

  async function confirmRestore() {
    if (!state.modal || state.modal.type !== 'restore' || state.modal.busy) return;
    const modal = state.modal;
    modal.busy = true;
    modal.error = '';
    renderModal();
    let res;
    try {
      res = await api.restore({ rel: modal.rel, versionId: modal.versionId });
    } catch (err) {
      res = { ok: false, error: (err && err.message) || '恢复版本失败' };
    }
    if (!res || !res.ok) {
      if (state.modal) {
        state.modal.busy = false;
        state.modal.error = (res && res.error) || '恢复版本失败';
        renderModal();
      }
      return;
    }
    state.modal = null;
    renderModal();
    if (res.unchanged) {
      toast(res.message || '文件已恢复为原样', 'info');
    } else {
      const targetSeq = currentVersions().find(v => v.id === modal.versionId)?.seq;
      toast(`已恢复到${targetSeq ? ` v${targetSeq}` : ''}，并生成版本 ${res.version.id}`, 'success', 4500);
    }
    state.followLatest = true;
    await loadHistory(modal.rel, { follow: true, forceVersion: true, keepSelection: true });
  }

  // ================= Toast & Busy =================

  function toast(message, type = 'info', duration = 3800) {
    const root = $('#toastRoot');
    const node = document.createElement('div');
    node.className = `toast ${type}`;
    const ic = document.createElement('span');
    ic.className = 'toast-icon';
    ic.innerHTML = type === 'success' ? ICONS.checkCircle : type === 'error' ? ICONS.alert : ICONS.info;
    const text = document.createElement('span');
    text.textContent = message;
    node.appendChild(ic);
    node.appendChild(text);
    root.appendChild(node);
    const remove = () => {
      if (!node.isConnected) return;
      node.classList.add('leaving');
      setTimeout(() => node.remove(), 200);
    };
    setTimeout(remove, duration);
    node.addEventListener('click', remove);
  }

  function setBusy(show, title, sub) {
    state.busy = !!show;
    const overlay = $('#busyOverlay');
    if (!overlay) return;
    overlay.hidden = !show;
    if (title) $('#busyTitle').textContent = title;
    if (sub) $('#busySub').textContent = sub;
  }

  // ================= Event wiring =================

  function bindEvents() {
    $('#workspaceCard').addEventListener('click', chooseWorkspace);

    $('#searchInput').addEventListener('input', (e) => {
      state.search = e.target.value || '';
      renderFileList();
    });
    $('#searchClear').addEventListener('click', () => {
      state.search = '';
      $('#searchInput').value = '';
      renderFileList();
      $('#searchInput').focus();
    });
    $('#fileList').addEventListener('click', (e) => {
      const btn = e.target.closest('.file-item');
      if (btn && btn.dataset.rel) selectFile(btn.dataset.rel);
    });
    $('#fileList').addEventListener('dblclick', (e) => {
      const btn = e.target.closest('.file-item');
      if (btn && btn.dataset.rel) openDocByRel(btn.dataset.rel);
    });
    
    $('#main').addEventListener('click', (e) => {
      const restoreBtn = e.target.closest('[data-restore]');
      if (restoreBtn) {
        openRestoreModal(restoreBtn.dataset.restore);
        return;
      }
      const targetEl = e.target.closest('[data-target]');
      if (targetEl && targetEl.classList.contains('timeline-item')) {
        changeTarget(targetEl.dataset.target);
        return;
      }
      const id = e.target.closest('button') ? e.target.closest('button').id : null;
      if (id === 'welcomeChoose' || id === 'noDocsChoose') chooseWorkspace();
      else if (id === 'noDocsReveal') api.revealWorkspace();
      else if (id === 'btnOpen') openCurrentDoc();
      else if (id === 'btnEdit') openEditor(state.selectedRel);
      else if (id === 'btnEditorBack' || id === 'btnEditorBack2') closeEditor();
      else if (id === 'btnEditorSave') saveEditorNow({ auto: false });
      else if (id === 'btnEditorOpenWord') openDocByRel(state.editor.rel || state.selectedRel);
      else if (id === 'btnReveal') revealCurrentDoc();
      else if (id === 'btnCheckpoint') openCheckpointModal();
    });

    $('#main').addEventListener('change', (e) => {
      if (e.target.id === 'targetSelect') {
        changeTarget(e.target.value);
      } else if (e.target.id === 'baseSelect') {
        state.baseId = e.target.value || 'empty';
        if (state.baseId === state.selectedTarget) {
          state.baseId = defaultBaseForTarget(state.selectedTarget, currentVersions());
        }
        updateToolbar();
        updateMeta();
        loadDiff();
      }
    });

    $('#modalRoot').addEventListener('click', (e) => {
      if (e.target.dataset && e.target.dataset.backdrop) {
        closeModal();
        return;
      }
      const closeBtn = e.target.closest('[data-modal-close]');
      if (closeBtn) {
        closeModal();
        return;
      }
      const quick = e.target.closest('[data-quick]');
      if (quick && state.modal && !state.modal.busy) {
        const input = $('#checkpointInput');
        if (input) { input.value = quick.dataset.quick; input.focus(); }
        setModalError('');
        return;
      }
      const submit = e.target.closest('#checkpointSubmit');
      if (submit) { submitCheckpoint(); return; }
      const confirm = e.target.closest('#restoreConfirm');
      if (confirm) confirmRestore();
    });

    $('#modalRoot').addEventListener('input', (e) => {
      if (e.target.id === 'checkpointInput' && state.modal) {
        state.modal.value = e.target.value;
        setModalError('');
      }
    });

    $('#modalRoot').addEventListener('keydown', (e) => {
      if (e.key === 'Enter' && e.target.id === 'checkpointInput') {
        e.preventDefault();
        submitCheckpoint();
      }
    });

    document.addEventListener('keydown', (e) => {
      if (e.key === 'Escape' && state.modal) closeModal();
      if ((e.ctrlKey || e.metaKey) && (e.key === 's' || e.key === 'S') && state.editor.open) {
        e.preventDefault();
        saveEditorNow({ auto: false });
      }
    });
  }

  function changeTarget(target) {
    if (!state.history) return;
    if (target !== 'draft' && !currentVersions().some(v => v.id === target)) return;
    if (target === 'draft' && !currentDraft()) return;
    const versions = currentVersions();
    state.selectedTarget = target;
    state.baseId = defaultBaseForTarget(target, versions);
    state.followLatest = target === 'draft' || (versions[0] && versions[0].id === target);
    const timeline = $('#timeline');
    if (timeline) timeline.dataset.initialized = '';
    updateAllMetaUI();
    loadDiff();
  }

  function subscribeEvents() {
    api.onRepoUpdate(payload => {
      if (!payload) return;
      const prevFolder = state.workspace ? state.workspace.folder : null;
      state.workspace = payload.workspace || null;
      state.files = payload.files || [];
      if (payload.settings) state.settings = { ...state.settings, ...payload.settings };
      if (payload.wordStatus) state.wordStatus = payload.wordStatus;
      const relSet = new Set(state.files.map(f => f.rel));
      for (const key of Array.from(state.draftStates.keys())) {
        if (!relSet.has(key)) state.draftStates.delete(key);
      }
      renderWorkspaceCard();
      renderSidebarStatus();
      if (state.editor.open) {
        if (state.workspace) {
          renderFileList();
          refreshEditorStatus();
          return;
        }
      }
      if (!state.workspace) {
        renderSidebar();
        renderWelcome();
        return;
      }
      if (!state.files.length) {
        renderSidebar();
        renderNoDocs();
        return;
      }
      const selectedExists = state.selectedRel && relSet.has(state.selectedRel);
      const folderChanged = !!(prevFolder && state.workspace.folder !== prevFolder);
      const forceReinit = payload.reason === 'workspace' || folderChanged || !selectedExists || !$('.main-workspace');
      if (forceReinit) {
        const keepRel = state.selectedRel;
        applyIncomingState(payload, { reset: payload.reason === 'workspace' || folderChanged })
          .then(() => {
            if (keepRel && state.files.some(f => f.rel === keepRel) && state.selectedRel !== keepRel) {
              selectFile(keepRel);
            }
          });
        return;
      }
      renderFileList();
      if (payload.rel && payload.rel !== state.selectedRel &&
          ['commit', 'deleted', 'restored-presence'].includes(payload.reason)) {
        updateHeader();
        updateStats();
        return;
      }
      const reason = payload.reason || 'update';
      const shouldFollow = state.followLatest || reason === 'checkpoint' || reason === 'restore';
      const forceVersion = reason === 'checkpoint' || reason === 'restore';
      loadHistory(state.selectedRel, {
        follow: shouldFollow,
        forceVersion,
        keepSelection: !shouldFollow,
        silent: true,
      });
    });

    api.onDraftUpdate(payload => applyDraftEvent(payload));

    api.onWordStatus(status => {
      state.wordStatus = status || state.wordStatus;
      renderSidebarStatus();
      if (state.editor.open) refreshEditorStatus();
    });

    api.onWatchError(err => {
      if (!err) return;
      const prefix = err.rel ? `${err.rel.split('/').pop()}：` : '';
      toast(prefix + (err.message || '监听文档时遇到问题'), 'error', 5200);
    });
  }

  async function init() {
    bindEvents();
    subscribeEvents();
    try {
      const initial = await api.bootstrap();
      if (initial) {
        state.workspace = initial.workspace || null;
        state.files = initial.files || [];
        state.settings = { ...state.settings, ...(initial.settings || {}) };
        state.wordStatus = initial.wordStatus || state.wordStatus;
        state._lastAppliedFolder = state.workspace ? state.workspace.folder : null;
        renderSidebar();
        if (!state.workspace) {
          renderWelcome();
        } else if (!state.files.length) {
          renderNoDocs();
        } else {
          state.selectedRel = state.files[0].rel;
          renderWorkspaceShell();
          await loadHistory(state.selectedRel, { follow: true, preferDraft: true });
        }
      } else {
        renderSidebar();
        renderWelcome();
      }
    } catch (err) {
      renderSidebar();
      renderWelcome();
      toast('启动时遇到问题：' + ((err && err.message) || '未知错误'), 'error', 5000);
    }
  }

  if (new URLSearchParams(window.location.search).has('debug')) {
    window.__wg = { state, openEditor, closeEditor, saveEditorNow, selectFile, openDocByRel };
  }

  init();
})();