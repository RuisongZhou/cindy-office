'use strict';
// File list of the Office 文件 tab. Files other computers shared with this one come first; below
// them, one folder at a time of the user's home folder (or the task's working folder), with
// common folder shortcuts (Task folder, Desktop, Documents, Downloads, Home), history back / up
// navigation, type filtering and sorting. The chosen file opens in the sidebar editors, with a
// clear back button in the top bar to return to the directory.

(() => {
  const P = window.OfficePreview;
  if (!P) return;
  const TEXT = {
    en: {
      browse: 'Back to files', browseLabel: 'Files', title: 'Files', search: 'Filter this folder', clearSearch: 'Clear filter',
      backToDoc: 'Back to file', historyBack: 'Back',
      loading: 'Loading…', none: 'No folders or Word, Excel or PowerPoint files here.',
      noMatch: 'Nothing here matches.', failed: 'Could not read this folder.', opening: 'Opening…',
      retry: 'Retry', clearFilter: 'Clear filter', info: 'About this panel',
      open: 'Open', up: 'Up one folder', home: 'Home', task: 'Task', desktop: 'Desktop', documents: 'Documents', downloads: 'Downloads', reload: 'Refresh',
      panelNote: 'Not part of a task. Edit by hand, or ask the AI: a new task is started for that file and its proposal shows up here for you to review.',
      sharedTitle: 'Shared from other computers',
      sharedEmpty: 'File on another computer? Ask the AI in the source task to share it with this computer.',
      readOnly: 'Read-only',
      editable: 'Editable', otherComputer: 'Another computer',
      shareExpired: 'Share expired. Share the file again from its source task.',
      shareUnavailable: 'This share is no longer available. Ask the source task to share the file again.',
      shareStale: 'Could not refresh right now',
      from: (device, folder) => `from ${device}${folder ? ` · in ${folder}` : folder === '' ? ' · in its task folder' : ''}`,
      minutesLeft: (minutes) => `${minutes} min left`,
      reveal: 'Show in folder', openFolder: 'Open this folder in the file manager',
      truncated: (n) => `Showing the first ${n} items of this folder.`,
      fellBack: 'The last folder is gone; showing your home folder.',
      emptyButton: 'Choose a file', badge: { ppt: 'P', word: 'W', excel: 'X' },
      filters: { all: 'All', word: 'Word', excel: 'Excel', ppt: 'PPT' },
      sortLabel: 'Sort by',
      sorts: { recent: 'Recent', name: 'Name', size: 'Size' },
      justNow: 'Just now',
      today: (hm) => `Today ${hm}`,
      yesterday: (hm) => `Yesterday ${hm}`,
      counts: (folders, files) => {
        const parts = [];
        if (folders) parts.push(`${folders} folder${folders === 1 ? '' : 's'}`);
        if (files) parts.push(`${files} file${files === 1 ? '' : 's'}`);
        return parts.join(' · ');
      },
    },
    zh: {
      browse: '返回文件目录', browseLabel: '目录', title: '文件目录', search: '在当前目录中搜索', clearSearch: '清除搜索',
      backToDoc: '返回文档', historyBack: '后退',
      loading: '加载中…', none: '这里没有文件夹，也没有 Word、Excel 或 PowerPoint 文件。',
      noMatch: '没有匹配的项目。', failed: '无法读取这个文件夹。', opening: '正在打开…',
      retry: '重试', clearFilter: '清除筛选', info: '关于此面板',
      open: '已打开', up: '上一级', home: '用户目录', task: '任务目录', desktop: '桌面', documents: '文稿', downloads: '下载', reload: '刷新',
      panelNote: '这里不属于任何任务，可以手动编辑；也可以直接请 AI 修改，插件会为这个文件新建一个任务，AI 的修改建议回到这里由你确认。',
      sharedTitle: '其他电脑共享来的',
      sharedEmpty: '文件在另一台电脑上？让源任务里的 AI 把文件共享给这台电脑。',
      readOnly: '只读',
      editable: '可编辑', otherComputer: '另一台电脑',
      shareExpired: '共享已过期，请在源任务重新共享。',
      shareUnavailable: '此共享已不可用，请在源任务重新共享。',
      shareStale: '暂时无法刷新',
      from: (device, folder) => `来自 ${device}${folder ? ` · 位于 ${folder}` : folder === '' ? ' · 位于任务目录' : ''}`,
      minutesLeft: (minutes) => `还剩 ${minutes} 分钟`,
      reveal: '打开所在目录', openFolder: '打开此文件夹',
      truncated: (n) => `只显示这个文件夹的前 ${n} 项。`,
      fellBack: '上次的文件夹已不存在，已回到用户目录。',
      emptyButton: '选择文件', badge: { ppt: 'P', word: 'W', excel: 'X' },
      filters: { all: '全部', word: 'Word', excel: 'Excel', ppt: 'PPT' },
      sortLabel: '排序方式',
      sorts: { recent: '最近修改', name: '按名称', size: '按大小' },
      justNow: '刚刚',
      today: (hm) => `今天 ${hm}`,
      yesterday: (hm) => `昨天 ${hm}`,
      counts: (folders, files) => {
        const parts = [];
        if (folders) parts.push(`${folders} 个文件夹`);
        if (files) parts.push(`${files} 个文件`);
        return parts.join(' · ');
      },
    },
  };
  const T = () => TEXT[P.lang] || TEXT.en;
  const $ = (id) => document.getElementById(id);
  const button = $('browse');
  const buttonLabel = button.querySelector('.browse-label');
  const panel = $('browser');
  const SORT_KEY = 'office-kit-browser-sort';
  const collator = new Intl.Collator(undefined, { numeric: true, sensitivity: 'base' });

  let folder = null;   // the listed folder: { dir, crumbs, parent, home, workdir, shortcuts, folders, files, truncated, fellBack }
  let shared = [];     // Last successfully fetched list of files shared with this computer.
  let sharedRequest = null;
  let sharedTimer = 0;
  let lastSharedRefresh = -Infinity;
  let sharedFailures = 0;
  let lastSharedSection = null;
  let lastSharedKey = '';
  let panelVisible = typeof IntersectionObserver !== 'function';
  let panelObserver;
  const lifetime = new AbortController();
  let teardownSignalAttached = false;
  const SHARE_REFRESH_MS = 30000;
  let history = [];    // visited folder paths for Back navigation
  let histIndex = -1;
  let loadSeq = 0;
  let loading = false;
  let opening = '';
  let query = '';
  let filterKind = 'all';
  let sortBy = 'recent';
  let error = '';
  let showPanelHint = false;

  try {
    const savedSort = localStorage.getItem(SORT_KEY);
    if (savedSort && ['recent', 'name', 'size'].includes(savedSort)) sortBy = savedSort;
  } catch { /* no storage */ }

  function h(tag, attrs, ...children) {
    const el = document.createElement(tag);
    for (const [key, value] of Object.entries(attrs || {})) {
      if (value === undefined || value === null || value === false) continue;
      if (key === 'text') el.textContent = value;
      else if (key === 'hidden') el.hidden = true;
      else if (key.startsWith('on')) el.addEventListener(key.slice(2), value);
      else el.setAttribute(key, value === true ? '' : value);
    }
    el.append(...children.filter(Boolean));
    return el;
  }
  function svg(d, cls) {
    const el = document.createElementNS('http://www.w3.org/2000/svg', 'svg');
    el.setAttribute('viewBox', '0 0 24 24');
    el.setAttribute('aria-hidden', 'true');
    if (cls) el.setAttribute('class', cls);
    for (const part of [].concat(d)) {
      const p = document.createElementNS('http://www.w3.org/2000/svg', 'path');
      p.setAttribute('d', part);
      el.append(p);
    }
    return el;
  }
  const FOLDER = 'M3 7a2 2 0 0 1 2-2h4l2 2h8a2 2 0 0 1 2 2v8a2 2 0 0 1-2 2H5a2 2 0 0 1-2-2z';
  const REVEAL = [FOLDER, 'M10 13h7M14 10l3 3-3 3'];
  const SEARCH = ['M11 4a7 7 0 1 0 0 14 7 7 0 0 0 0-14z', 'M20 20l-4.2-4.2'];
  const CLOSE = ['M6 6l12 12', 'M18 6l-12 12'];
  const CHEV_R = 'M9 6l6 6-6 6';
  const INFO = ['M12 22a10 10 0 1 0 0-20 10 10 0 0 0 0 20z', 'M12 16v-4', 'M12 8h.01'];
  const SHARE_DEV = ['M4 6a2 2 0 0 1 2-2h12a2 2 0 0 1 2 2v9H4V6z', 'M2 18h20'];
  const ALERT = ['M12 22a10 10 0 1 0 0-20 10 10 0 0 0 0 20z', 'M12 8v5', 'M12 16.5h.01'];
  const SHORTCUT_ICONS = {
    home: ['M3 10.5L12 3l9 7.5', 'M5 9.5V20h5v-6h4v6h5V9.5'],
    task: ['M4 6a2 2 0 0 1 2-2h12a2 2 0 0 1 2 2v12a2 2 0 0 1-2 2H6a2 2 0 0 1-2-2z', 'M8 9h8M8 13h5'],
    desktop: ['M3 5a2 2 0 0 1 2-2h14a2 2 0 0 1 2 2v10a2 2 0 0 1-2 2H5a2 2 0 0 1-2-2z', 'M8 21h8M12 17v4'],
    documents: ['M14 3H7a2 2 0 0 0-2 2v14a2 2 0 0 0 2 2h10a2 2 0 0 0 2-2V8z', 'M14 3v5h5'],
    downloads: ['M12 3v12M7 10l5 5 5-5', 'M5 20h14'],
  };

  function highlightName(text, words) {
    if (!words.length) return [text];
    const escaped = words.map((w) => w.replace(/[.*+?^${}()|[\]\\]/g, '\\$&')).filter(Boolean);
    if (!escaped.length) return [text];
    const re = new RegExp(`(${escaped.join('|')})`, 'gi');
    const out = [];
    let last = 0;
    for (const match of text.matchAll(re)) {
      if (match.index > last) out.push(text.slice(last, match.index));
      out.push(h('mark', { class: 'fb-hl', text: match[0] }));
      last = match.index + match[0].length;
    }
    if (last < text.length) out.push(text.slice(last));
    return out.length ? out : [text];
  }

  const panelKind = () => P.embed?.kind === 'remote-ppt';
  const enabled = () => P.embed?.kind === 'sidebar' || panelKind();
  const inTask = () => Boolean(P.embed?.task); // the editor in a task's own sidebar tab
  const isOpen = () => !panel.hidden;
  const canRefreshShared = () => !lifetime.signal.aborted && enabled() && panelVisible && !document.hidden;

  function shortcutLabel(key) {
    const t = T();
    return t[key] || key;
  }

  function crumbLabel(crumb, index) {
    const t = T();
    if (crumb.name === '~') return t.home;
    if (index === 1 && folder && folder.crumbs[0] && folder.crumbs[0].name === '~') {
      const lower = crumb.name.toLowerCase();
      if (lower === 'desktop') return t.desktop;
      if (lower === 'documents') return t.documents;
      if (lower === 'downloads') return t.downloads;
    }
    return crumb.name;
  }

  function when(ms) {
    if (!ms) return '';
    const t = T();
    const now = new Date();
    const date = new Date(ms);
    const diff = now.getTime() - date.getTime();
    if (diff >= 0 && diff < 2 * 60 * 1000) return t.justNow;
    const locale = P.lang === 'zh' ? 'zh-CN' : 'en';
    const hm = date.toLocaleTimeString(locale, { hour: '2-digit', minute: '2-digit' });
    if (date.toDateString() === now.toDateString()) return t.today(hm);
    const yest = new Date(now);
    yest.setDate(now.getDate() - 1);
    if (date.toDateString() === yest.toDateString()) return t.yesterday(hm);
    if (date.getFullYear() === now.getFullYear()) {
      return date.toLocaleDateString(locale, { month: 'short', day: 'numeric' });
    }
    return date.toLocaleDateString(locale, { year: 'numeric', month: 'numeric', day: 'numeric' });
  }

  function size(bytes) {
    if (bytes < 1024 * 1024) return `${Math.max(1, Math.round(bytes / 1024))} KB`;
    return `${(bytes / 1024 / 1024).toFixed(1)} MB`;
  }

  function updateBrowseButton() {
    const t = T();
    button.title = t.browse;
    button.setAttribute('aria-label', t.browse);
    if (buttonLabel) buttonLabel.textContent = t.browseLabel;
    button.classList.toggle('on', isOpen());
  }

  function render() {
    updateBrowseButton();
    if (!isOpen()) return;
    const t = T();
    const prevSearch = panel.querySelector('.fb-search');
    const focused = document.activeElement === prevSearch;
    const infoBtn = panelKind() && !inTask() ? h('button', {
      class: `icon fb-info-btn${showPanelHint ? ' on' : ''}`, type: 'button',
      title: t.info, 'aria-label': t.info, 'aria-expanded': showPanelHint ? 'true' : 'false',
      onclick: () => {
        showPanelHint = !showPanelHint;
        infoBtn.classList.toggle('on', showPanelHint);
        infoBtn.setAttribute('aria-expanded', showPanelHint ? 'true' : 'false');
        const box = panel.querySelector('.fb-panel-hint');
        if (box) box.hidden = !showPanelHint;
      },
    }, svg(INFO)) : null;
    const head = h('div', { class: 'fb-head' },
      h('b', { text: t.title }),
      infoBtn,
      h('span', { class: 'fb-count' }),
      P.doc ? h('button', {
        class: 'small fb-back', type: 'button',
        title: `${t.backToDoc}: ${P.doc.name || ''}`.trim(),
        onclick: () => close(),
      }, t.backToDoc, svg(CHEV_R)) : null);
    const nav = h('div', { class: 'fb-nav' });
    const kbdHint = h('span', { class: 'fb-kbd', text: '/', hidden: Boolean(query), 'aria-hidden': 'true' });
    const input = h('input', {
      class: 'fb-search', type: 'text', placeholder: t.search, 'aria-label': t.search, value: query,
      oninput: (e) => {
        query = e.target.value;
        const clr = panel.querySelector('.fb-clear');
        if (clr) clr.hidden = !query;
        kbdHint.hidden = Boolean(query);
        renderList();
      },
    });
    const clearBtn = h('button', {
      class: 'fb-clear', type: 'button', title: t.clearSearch, 'aria-label': t.clearSearch, hidden: !query,
      onclick: () => {
        query = '';
        input.value = '';
        clearBtn.hidden = true;
        kbdHint.hidden = false;
        renderList();
        input.focus();
      },
    }, svg(CLOSE));
    const searchWrap = h('div', { class: 'fb-search-wrap' }, svg(SEARCH, 'fb-search-ico'), input, kbdHint, clearBtn);

    const filters = h('div', { class: 'fb-filters', role: 'tablist' },
      ...['all', 'word', 'excel', 'ppt'].map((kind) => h('button', {
        class: `fb-filter${filterKind === kind ? ' on' : ''}`, type: 'button', role: 'tab',
        'aria-selected': filterKind === kind ? 'true' : 'false',
        onclick: () => { filterKind = kind; renderTools(); renderList(); },
      }, t.filters[kind])));
    const sortSelect = h('select', {
      class: 'fb-sort', 'aria-label': t.sortLabel, title: t.sortLabel,
      onchange: (e) => {
        sortBy = e.target.value;
        try { localStorage.setItem(SORT_KEY, sortBy); } catch { /* ignore */ }
        renderList();
      },
    }, ...['recent', 'name', 'size'].map((mode) => {
      const opt = h('option', { value: mode, text: t.sorts[mode] });
      if (mode === sortBy) opt.selected = true;
      return opt;
    }));
    const tools = h('div', { class: 'fb-tools' }, filters, sortSelect);

    const list = h('div', { class: 'fb-list', role: 'list' });
    const note = h('div', { class: 'fb-note', hidden: true });
    const hint = panelKind() && !inTask() ? h('div', { class: 'fb-hint fb-panel-hint', hidden: !showPanelHint },
      svg(INFO), h('span', { class: 'fb-hint-text', text: t.panelNote })) : null;
    panel.replaceChildren(...[head, hint, nav, searchWrap, tools, list, note].filter(Boolean));
    renderNav();
    renderTools();
    renderList();
    if (focused) { input.focus(); input.setSelectionRange(query.length, query.length); }
  }

  function renderTools() {
    const t = T();
    const tabs = panel.querySelectorAll('.fb-filter');
    const kinds = ['all', 'word', 'excel', 'ppt'];
    const files = folder && !loading ? folder.files : null;
    const counts = files ? {
      all: files.length,
      word: files.filter((f) => f.kind === 'word').length,
      excel: files.filter((f) => f.kind === 'excel').length,
      ppt: files.filter((f) => f.kind === 'ppt').length,
    } : null;
    tabs.forEach((btn, idx) => {
      const kind = kinds[idx];
      const n = counts ? counts[kind] : null;
      btn.classList.toggle('on', filterKind === kind);
      btn.classList.toggle('is-empty', kind !== 'all' && n === 0);
      btn.setAttribute('aria-selected', filterKind === kind ? 'true' : 'false');
      if (n !== null && n > 0 && kind !== 'all') {
        btn.replaceChildren(t.filters[kind], h('span', { class: 'fb-fnum', text: String(n) }));
      } else {
        btn.textContent = t.filters[kind];
      }
    });
  }

  /** History back, up button, path breadcrumbs, and common folder shortcuts. */
  function renderNav() {
    const t = T();
    const nav = panel.querySelector('.fb-nav');
    if (!nav) return;
    if (!folder) { nav.replaceChildren(); return; }
    const back = h('button', {
      class: 'icon fb-up', type: 'button', title: t.historyBack, 'aria-label': t.historyBack,
      disabled: histIndex <= 0 || loading, onclick: () => goBack(),
    }, svg('M15 6l-6 6 6 6'));
    const up = h('button', {
      class: 'icon fb-up', type: 'button', title: t.up, 'aria-label': t.up,
      disabled: !folder.parent || loading, onclick: () => go(folder.parent),
    }, svg('M12 19V5M5 12l7-7 7 7'));
    const crumbs = h('div', { class: 'fb-crumbs' });
    folder.crumbs.forEach((c, i) => {
      if (i) crumbs.append(h('span', { class: 'fb-sep', 'aria-hidden': 'true' }, svg(CHEV_R)));
      const last = i === folder.crumbs.length - 1;
      crumbs.append(h('button', {
        class: `fb-crumb${last ? ' here' : ''}`, type: 'button', title: c.path,
        disabled: last || loading, onclick: () => go(c.path),
      }, crumbLabel(c, i)));
    });

    const rawShortcuts = Array.isArray(folder.shortcuts) && folder.shortcuts.length
      ? folder.shortcuts
      : [
          ...(folder.workdir ? [{ key: 'task', path: folder.workdir }] : []),
          { key: 'home', path: folder.home },
        ];
    const chips = h('div', { class: 'fb-chips' },
      ...rawShortcuts.map((s) => h('button', {
        class: `fb-chip${folder.dir === s.path ? ' on' : ''}`, type: 'button', title: s.path,
        // The panel stays while the user switches tasks: "Task" means the one in front by now.
        disabled: loading, onclick: () => go(s.path, s.key === 'task' ? { seen: '' } : {}),
      }, svg(SHORTCUT_ICONS[s.key] || FOLDER), shortcutLabel(s.key))));

    const reload = h('button', {
      class: 'icon fb-up', type: 'button', title: t.reload, 'aria-label': t.reload,
      disabled: loading, onclick: () => { loadShared(); go(folder.dir, { fromHistory: true }); },
    }, svg(['M20 11a8 8 0 0 0-14.9-4M4 4v4h4', 'M4 13a8 8 0 0 0 14.9 4M20 20v-4h-4']));
    const finder = h('button', {
      class: 'icon fb-up', type: 'button', title: t.openFolder, 'aria-label': t.openFolder,
      onclick: () => reveal(folder.dir),
    }, svg(REVEAL));
    nav.replaceChildren(
      h('div', { class: 'fb-path' },
        back, up, h('span', { class: 'fb-path-sep', 'aria-hidden': 'true' }),
        crumbs,
        h('span', { class: 'fb-path-sep', 'aria-hidden': 'true' }), finder, reload),
      chips);
    // Keep the end of a long path in view.
    requestAnimationFrame(() => { crumbs.scrollLeft = crumbs.scrollWidth; });
  }

  function sortFiles(list) {
    const copy = list.slice();
    if (sortBy === 'name') return copy.sort((a, b) => collator.compare(a.name, b.name));
    if (sortBy === 'size') return copy.sort((a, b) => (b.size - a.size) || collator.compare(a.name, b.name));
    return copy.sort((a, b) => (b.modifiedAt - a.modifiedAt) || collator.compare(a.name, b.name));
  }

  function sortFolders(list) {
    const copy = list.slice();
    if (sortBy === 'recent') {
      // Keep alphabetical order for folders (matches Finder/Explorer habit when browsing directories).
      return copy.sort((a, b) => collator.compare(a.name, b.name));
    }
    return copy.sort((a, b) => collator.compare(a.name, b.name));
  }

  function renderShared() {
    const section = panel.querySelector('.fb-shared');
    if (!isOpen() || !section) return;
    const t = T();
    const words = query.trim().toLowerCase().split(/\s+/).filter(Boolean);
    const now = Date.now();
    const available = shared.map((doc) => ({ doc, ...window.describeOfficeShare(doc, now) })).filter((item) => item.visible);
    const matches = available.filter(({ doc }) => (filterKind === 'all' || filterKind === (doc.editor || 'ppt')) &&
      words.every((word) => doc.name.toLowerCase().includes(word)));
    const key = JSON.stringify([P.lang, available.length > 0, opening, P.doc?.docId, matches]);
    if (section === lastSharedSection && key === lastSharedKey) return;
    lastSharedSection = section;
    lastSharedKey = key;
    const focused = section.contains(document.activeElement) ? document.activeElement.dataset.shareId : null;

    if (!available.length) {
      if (inTask()) return section.replaceChildren();
      section.replaceChildren(h('div', { class: 'fb-shared-empty' }, svg(SHARE_DEV), h('span', { text: t.sharedEmpty })));
      return;
    }
    if (!matches.length) {
      section.replaceChildren();
      return;
    }
    const rows = matches.map(({ doc, expired, minutes, mode }) => {
      const kind = doc.editor || 'ppt';
      const isCurrent = !expired && P.doc?.docId === doc.docId;
      const isOpening = opening === doc.docId;
      const source = t.from(cleanSyncDeviceName(doc.device, t.otherComputer), relativeSyncPath(doc.folder));
      const sub = [source, expired ? t.shareExpired : t.minutesLeft(minutes), doc.stale ? t.shareStale : ''].filter(Boolean).join(' · ');
      return h('button', {
        class: `fb-row${isCurrent ? ' current' : ''}${isOpening ? ' is-opening' : ''}${expired ? ' expired' : ''}${doc.stale ? ' stale' : ''}`,
        type: 'button', role: 'listitem', title: sub, 'data-share-id': doc.docId,
        'aria-disabled': expired ? 'true' : null, disabled: Boolean(opening), onclick: () => chooseShared(doc),
      },
      h('span', { class: `fb-badge ${kind}`, text: t.badge[kind] }),
      h('span', { class: 'fb-text' },
        h('span', { class: 'fb-name' }, ...highlightName(doc.name, words)),
        h('span', { class: 'fb-sub', text: sub })),
      isOpening
        ? h('span', { class: 'fb-tag is-opening-tag' }, h('span', { class: 'fb-spin', 'aria-hidden': 'true' }), t.opening)
        : expired ? null : h('span', { class: `fb-tag fb-share-badge${mode === 'editable' ? ' is-edit' : ''}`, text: mode === 'editable' ? t.editable : t.readOnly }));
    });
    const lastCrumb = folder?.crumbs.at(-1);
    const card = h('div', { class: 'fb-shared-card' },
      h('div', { class: 'fb-group' }, svg(SHARE_DEV), t.sharedTitle),
      ...rows);
    section.replaceChildren(card,
      ...(lastCrumb ? [h('div', { class: 'fb-group' }, svg(FOLDER), crumbLabel(lastCrumb, folder.crumbs.length - 1))] : []));
    if (focused) rows.find((row) => row.dataset.shareId === focused)?.focus({ preventScroll: true });
  }

  function renderSkeleton() {
    const widths = ['62%', '74%', '54%', '68%', '48%'];
    return h('div', { class: 'fb-skel-list', 'aria-label': T().loading },
      ...widths.map((w) => h('div', { class: 'fb-skel-row' },
        h('span', { class: 'fb-skel-ico' }),
        h('span', { class: 'fb-skel-lines' },
          h('span', { class: 'fb-skel-bar', style: `width:${w}` }),
          h('span', { class: 'fb-skel-bar short' })))));
  }

  function resetFilters() {
    query = '';
    filterKind = 'all';
    const search = panel.querySelector('.fb-search');
    if (search) search.value = '';
    const clr = panel.querySelector('.fb-clear');
    if (clr) clr.hidden = true;
    const kbd = panel.querySelector('.fb-kbd');
    if (kbd) kbd.hidden = false;
    renderTools();
    renderList();
  }

  function renderList() {
    const t = T();
    const list = panel.querySelector('.fb-list');
    const note = panel.querySelector('.fb-note');
    const countEl = panel.querySelector('.fb-count');
    if (!list) return;
    renderTools();
    const words = query.trim().toLowerCase().split(/\s+/).filter(Boolean);
    const match = (text) => words.every((w) => text.toLowerCase().includes(w));
    const matchKind = (kind) => filterKind === 'all' || kind === filterKind;
    const current = P.doc && P.docs.find((d) => d.docId === P.doc.docId);
    const rows = [h('div', { class: 'fb-shared', role: 'presentation' })];

    if (error) {
      if (countEl) countEl.textContent = '';
      rows.push(h('div', { class: 'fb-msg error' },
        svg(ALERT),
        h('span', { text: error }),
        h('button', { type: 'button', class: 'small', text: t.retry, onclick: () => go(folder ? folder.dir : '', { fromHistory: true }) })));
    } else if (!folder || loading) {
      if (countEl) countEl.textContent = '';
      rows.push(renderSkeleton());
    } else {
      const folders = sortFolders(folder.folders.filter((f) => match(f.name)));
      const files = sortFiles(folder.files.filter((f) => matchKind(f.kind) && match(f.name)));
      if (countEl) countEl.textContent = t.counts(folders.length, files.length);
      if (!folders.length && !files.length) {
        const filtered = Boolean(words.length || filterKind !== 'all');
        rows.push(h('div', { class: 'fb-msg' },
          svg(filtered ? SEARCH : FOLDER),
          h('span', { text: filtered ? t.noMatch : t.none }),
          filtered ? h('button', { type: 'button', class: 'small', text: t.clearFilter, onclick: resetFilters }) : null));
      }
      rows.push(...folders.map((f) => h('button', {
        class: 'fb-row fb-folder', type: 'button', role: 'listitem', title: f.path,
        disabled: Boolean(opening), onclick: () => go(f.path),
      },
      h('span', { class: 'fb-ficon' }, svg(FOLDER)),
      h('span', { class: 'fb-text' }, h('span', { class: 'fb-name' }, ...highlightName(f.name, words))),
      h('span', { class: 'fb-chev' }, svg(CHEV_R)))));
      rows.push(...files.map((f) => {
        const isCurrent = Boolean(current && !current.remote && current.path === f.display);
        const isOpening = opening === f.path;
        const sub = [when(f.modifiedAt), size(f.size)].filter(Boolean).join(' · ');
        return h('div', { class: 'fb-item', role: 'listitem' },
          h('button', {
            class: `fb-row${isCurrent ? ' current' : ''}${isOpening ? ' is-opening' : ''}`, type: 'button', title: f.display,
            disabled: Boolean(opening), onclick: () => choose(f),
          },
          h('span', { class: `fb-badge ${f.kind}`, text: t.badge[f.kind] }),
          h('span', { class: 'fb-text' },
            h('span', { class: 'fb-name' }, ...highlightName(f.name, words)),
            h('span', { class: 'fb-sub', text: sub })),
          isOpening
            ? h('span', { class: 'fb-tag is-opening-tag' }, h('span', { class: 'fb-spin', 'aria-hidden': 'true' }), t.opening)
            : isCurrent ? h('span', { class: 'fb-tag is-open', text: t.open }) : null),
          isOpening ? null : h('button', {
            class: 'icon fb-reveal', type: 'button', title: t.reveal, 'aria-label': `${t.reveal}: ${f.name}`,
            onclick: () => reveal(f.path),
          }, svg(REVEAL)));
      }));
    }
    list.replaceChildren(...rows);
    renderShared();
    if (note) {
      const text = folder && !loading ? [folder.fellBack ? t.fellBack : '', folder.truncated ? t.truncated(folder.folders.length + folder.files.length) : ''].filter(Boolean).join(' ') : '';
      note.textContent = text;
      note.hidden = !text;
    }
  }

  /**
   * List `dir`; without one, the task's working folder. `seen` (the global panel only) is the task
   * folder shown so far: when the task in front has another one, the list goes there instead.
   */
  async function go(dir, opts) {
    const options = opts || {};
    const mine = ++loadSeq;
    loading = true;
    error = '';
    query = '';
    const search = panel.querySelector('.fb-search');
    if (search) search.value = '';
    const clr = panel.querySelector('.fb-clear');
    if (clr) clr.hidden = true;
    const kbd = panel.querySelector('.fb-kbd');
    if (kbd) kbd.hidden = false;
    renderNav();
    renderList();
    try {
      const data = await P.ask('files', {
        ...(dir ? { path: dir } : {}), ...(panelKind() && typeof options.seen === 'string' ? { seen: options.seen } : {}),
      });
      if (mine !== loadSeq) return;
      folder = data;
      if (!options.fromHistory && data && data.dir) {
        if (history[histIndex] !== data.dir) {
          history = history.slice(0, histIndex + 1);
          history.push(data.dir);
          if (history.length > 50) history.shift();
          histIndex = history.length - 1;
        }
      }
    } catch (e) {
      if (mine !== loadSeq) return;
      error = (e && e.message) || T().failed;
    } finally {
      if (mine === loadSeq) {
        loading = false;
        renderNav();
        renderList();
        panel.querySelector('.fb-list')?.scrollTo(0, 0);
      }
    }
  }

  function goBack() {
    if (histIndex <= 0 || loading) return;
    histIndex -= 1;
    return go(history[histIndex], { fromHistory: true });
  }

  function scheduleShared() {
    clearTimeout(sharedTimer);
    if (!canRefreshShared() || sharedRequest) return;
    const delay = SHARE_REFRESH_MS * 2 ** Math.min(2, Math.max(0, sharedFailures - 1));
    sharedTimer = setTimeout(loadShared, Math.max(0, delay - (Date.now() - lastSharedRefresh)));
  }

  function loadShared() {
    if (!canRefreshShared() || sharedRequest) return;
    renderShared();
    sharedRequest = P.ask('shared', {}).then((data) => {
      shared = data.docs || [];
      sharedFailures = data.refreshFailed ? Math.min(sharedFailures + 1, 3) : 0;
    }, () => {
      shared = shared.map((doc) => ({ ...doc, stale: true }));
      sharedFailures = Math.min(sharedFailures + 1, 3);
    }).finally(() => {
      sharedRequest = null;
      lastSharedRefresh = Date.now();
      if (canRefreshShared()) renderShared();
      scheduleShared();
    });
  }

  /** The panel came back into view: when another task is in front now, list that task's folder. */
  async function followTask() {
    if (!panelKind() || !isOpen() || !folder || loading || opening) return;
    const mine = loadSeq;
    const seen = folder.workdir || '';
    try {
      const { workdir } = await P.ask('files', { path: folder.dir });
      if (mine === loadSeq && isOpen() && !opening && workdir && workdir !== seen) await go(folder.dir, { seen });
    } catch { /* the list stays as it is */ }
  }

  /**
   * Show the list: first in the task's working folder, then where the user left it (or in
   * `targetDir`). Read again each time, since files change.
   */
  function open(targetDir) {
    if (!enabled()) return;
    query = '';
    document.body.classList.add('browsing');
    panel.hidden = false;
    render();
    scheduleShared();
    if (typeof targetDir === 'string' && targetDir) return go(targetDir);
    return folder ? go(folder.dir, { seen: folder.workdir || '' }) : go('');
  }

  function close() {
    if (!isOpen() || opening) return;
    panel.hidden = true;
    document.body.classList.remove('browsing');
    render();
    P.renderChrome();
  }

  async function openWith(id, run) {
    if (opening) return;
    // Leaving a file with unsaved edits asks first, as switching files does.
    if (P.hooks.leave && !await P.hooks.leave()) return;
    opening = id;
    renderList();
    try {
      const target = await run();
      opening = '';
      panel.hidden = true;
      document.body.classList.remove('browsing');
      render();
      await P.openDoc(target.docId, undefined, true, target.slideId);
    } catch (e) {
      opening = '';
      renderList();
      P.setStatus((e && e.message) || T().failed, true);
    }
  }
  /** Show the file (or folder) in Finder / Explorer on this computer. */
  async function reveal(target) {
    try { await P.ask('reveal', { path: target }); } catch (e) { P.setStatus((e && e.message) || T().failed, true); }
  }
  const choose = (file) => openWith(file.path, () => P.ask('open-file', { path: file.path }));
  const chooseShared = (doc) => {
    if (window.describeOfficeShare(doc).expired) {
      renderShared();
      return P.setStatus(T().shareExpired, true);
    }
    return openWith(doc.docId, async () => {
      const { docs } = await P.refreshList();
      if (window.describeOfficeShare(doc).expired) throw new Error(T().shareExpired);
      if (!docs.some((item) => item.docId === doc.docId)) throw new Error(T().shareUnavailable);
      return { docId: doc.docId };
    });
  };

  const listenerOptions = { signal: lifetime.signal };
  button.addEventListener('click', () => (isOpen() ? close() : open()), listenerOptions);
  document.addEventListener('visibilitychange', () => { scheduleShared(); if (!document.hidden) followTask(); }, listenerOptions);
  document.addEventListener('keydown', (e) => {
    if (!isOpen() || e.isComposing) return;
    const inInput = e.target && (e.target.tagName === 'INPUT' || e.target.tagName === 'TEXTAREA');
    if (e.key === 'Escape') {
      if (query) {
        e.preventDefault();
        query = '';
        const search = panel.querySelector('.fb-search');
        if (search) search.value = '';
        const clr = panel.querySelector('.fb-clear');
        if (clr) clr.hidden = true;
        const kbd = panel.querySelector('.fb-kbd');
        if (kbd) kbd.hidden = false;
        renderList();
        return;
      }
      if (filterKind !== 'all') {
        e.preventDefault();
        filterKind = 'all';
        renderTools();
        renderList();
        return;
      }
      if (P.doc) { e.preventDefault(); close(); }
      return;
    }
    if (!inInput && !e.metaKey && !e.ctrlKey && !e.altKey && e.key === '/') {
      const search = panel.querySelector('.fb-search');
      if (search) { e.preventDefault(); search.focus(); search.select(); }
      return;
    }
    if (!e.altKey && !e.metaKey && !e.ctrlKey && (e.key === 'ArrowDown' || e.key === 'ArrowUp')) {
      const items = [...panel.querySelectorAll('.fb-list .fb-row:not([disabled])')];
      if (!items.length) return;
      if (e.target && e.target.classList && e.target.classList.contains('fb-search')) {
        if (e.key === 'ArrowDown') { e.preventDefault(); items[0].focus(); }
        return;
      }
      const idx = items.indexOf(document.activeElement);
      if (idx >= 0) {
        e.preventDefault();
        const next = idx + (e.key === 'ArrowDown' ? 1 : -1);
        if (next < 0) panel.querySelector('.fb-search')?.focus();
        else if (next < items.length) items[next].focus();
      } else if (!inInput && e.key === 'ArrowDown') {
        e.preventDefault();
        items[0].focus();
      }
      return;
    }
    if (!inInput && !e.metaKey && !e.ctrlKey && !e.altKey && e.key === 'Backspace' && folder && folder.parent && !loading) {
      e.preventDefault();
      go(folder.parent);
    } else if (!inInput && e.altKey && e.key === 'ArrowLeft' && histIndex > 0) {
      e.preventDefault();
      goBack();
    } else if (!inInput && e.altKey && e.key === 'ArrowUp' && folder && folder.parent) {
      e.preventDefault();
      go(folder.parent);
    }
  }, listenerOptions);

  // A "Choose a file" button on the empty page.
  const emptyButton = h('button', { class: 'browse small', type: 'button', hidden: true, onclick: () => open() });
  P.els.empty.append(emptyButton);
  lifetime.signal.addEventListener('abort', () => {
    clearTimeout(sharedTimer);
    panelObserver?.disconnect();
  }, { once: true });

  window.OfficeFileBrowser = {
    open, close, isOpen,
    backToFiles: open,
    backToFile: close,
    /** Called by task.js once the page knows what it is (and on locale updates). */
    setup() {
      if (!teardownSignalAttached && P.embed?.signal) {
        teardownSignalAttached = true;
        if (P.embed.signal.aborted) lifetime.abort();
        else P.embed.signal.addEventListener('abort', () => lifetime.abort(), { once: true });
      }
      if (lifetime.signal.aborted) return;
      button.hidden = !enabled();
      emptyButton.hidden = !enabled();
      emptyButton.textContent = T().emptyButton;
      render();
      if (enabled() && !panelObserver && typeof IntersectionObserver === 'function') {
        // Cindy can hide a mounted sidebar tab without hiding the application window.
        panelObserver = new IntersectionObserver(([entry]) => {
          const shown = entry.isIntersecting && entry.intersectionRatio > 0;
          if (shown && !panelVisible) followTask();
          panelVisible = shown;
          scheduleShared();
        });
        panelObserver.observe(document.body);
      }
      scheduleShared();
    },
  };
})();
