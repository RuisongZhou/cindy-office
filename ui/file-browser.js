'use strict';
// File list of the Office 文件 tab. Files other computers shared with this one come first; below
// them, one folder at a time of the user's home folder (or the task's working folder), with its
// sub-folders and PowerPoint, Word and Excel files. It opens where the user last was on this
// computer, or in the home folder when that folder is gone. The chosen file opens in the sidebar
// editors. Only the task's own sidebar has it; the card and the global shared-files panel keep
// their fixed files.

(() => {
  const P = window.OfficePreview;
  if (!P) return;
  const TEXT = {
    en: {
      browse: 'Open a file', title: 'Choose a file', search: 'Filter this folder', back: 'Back',
      loading: 'Loading…', none: 'No folders or Word, Excel or PowerPoint files here.',
      noMatch: 'Nothing here matches.', failed: 'Could not read this folder.', opening: 'Opening…',
      open: 'Open', up: 'Up one folder', home: 'Home', task: 'Task folder', reload: 'Refresh',
      panelNote: 'Not part of a task: edit by hand here. To ask the AI, right-click a task and choose Office 文件.',
      sharedTitle: 'Shared from other computers',
      from: (device, folder, minutes) => `from ${device} · ${folder ? `in ${folder}` : 'in its task folder'} · ${minutes} min left`,
      reveal: 'Show in folder', openFolder: 'Open this folder in the file manager',
      truncated: (n) => `Showing the first ${n} items of this folder.`,
      fellBack: 'The last folder is gone; showing your home folder.',
      emptyButton: 'Choose a file', badge: { ppt: 'P', word: 'W', excel: 'X' },
    },
    zh: {
      browse: '打开文件', title: '选择文件', search: '在当前文件夹中筛选', back: '返回',
      loading: '加载中…', none: '这里没有文件夹，也没有 Word、Excel 或 PowerPoint 文件。',
      noMatch: '没有匹配的项目。', failed: '无法读取这个文件夹。', opening: '正在打开…',
      open: '已打开', up: '上一级', home: '用户目录', task: '任务目录', reload: '刷新',
      panelNote: '这里不属于任何任务，可以手动编辑。要请 AI 修改，请在任务上右键，选「Office 文件」。',
      sharedTitle: '其他电脑共享来的',
      from: (device, folder, minutes) => `来自 ${device} · ${folder ? `位于 ${folder}` : '位于任务目录'} · 还剩 ${minutes} 分钟`,
      reveal: '打开所在目录', openFolder: '打开此文件夹',
      truncated: (n) => `只显示这个文件夹的前 ${n} 项。`,
      fellBack: '上次的文件夹已不存在，已回到用户目录。',
      emptyButton: '选择文件', badge: { ppt: 'P', word: 'W', excel: 'X' },
    },
  };
  const T = () => TEXT[P.lang] || TEXT.en;
  const $ = (id) => document.getElementById(id);
  const button = $('browse');
  const panel = $('browser');
  let folder = null;   // the listed folder: { dir, crumbs, parent, home, workdir, folders, files, truncated, fellBack }
  let shared = [];     // files other computers shared with this one; empty when none or unreachable
  let loadSeq = 0;
  let loading = false;
  let opening = '';
  let query = '';
  let error = '';

  function h(tag, attrs, ...children) {
    const el = document.createElement(tag);
    for (const [key, value] of Object.entries(attrs || {})) {
      if (value === undefined || value === null || value === false) continue;
      if (key === 'text') el.textContent = value;
      else if (key.startsWith('on')) el.addEventListener(key.slice(2), value);
      else el.setAttribute(key, value === true ? '' : value);
    }
    el.append(...children.filter(Boolean));
    return el;
  }
  function svg(d) {
    const el = document.createElementNS('http://www.w3.org/2000/svg', 'svg');
    el.setAttribute('viewBox', '0 0 24 24');
    el.setAttribute('aria-hidden', 'true');
    for (const part of [].concat(d)) {
      const p = document.createElementNS('http://www.w3.org/2000/svg', 'path');
      p.setAttribute('d', part);
      el.append(p);
    }
    return el;
  }
  const FOLDER = 'M3 7a2 2 0 0 1 2-2h4l2 2h8a2 2 0 0 1 2 2v8a2 2 0 0 1-2 2H5a2 2 0 0 1-2-2z';
  const REVEAL = [FOLDER, 'M10 13h7M14 10l3 3-3 3'];

  const panelKind = () => P.embed?.kind === 'remote-ppt';
  const enabled = () => P.embed?.kind === 'sidebar' || panelKind();
  const isOpen = () => !panel.hidden;

  function when(ms) {
    const date = new Date(ms);
    const sameDay = date.toDateString() === new Date().toDateString();
    return date.toLocaleString(P.lang === 'zh' ? 'zh-CN' : 'en', sameDay
      ? { hour: '2-digit', minute: '2-digit' } : { year: 'numeric', month: 'numeric', day: 'numeric' });
  }
  function size(bytes) {
    if (bytes < 1024 * 1024) return `${Math.max(1, Math.round(bytes / 1024))} KB`;
    return `${(bytes / 1024 / 1024).toFixed(1)} MB`;
  }

  function render() {
    const t = T();
    button.title = t.browse;
    button.setAttribute('aria-label', t.browse);
    button.classList.toggle('on', isOpen());
    if (!isOpen()) return;
    const search = panel.querySelector('.fb-search');
    const focused = document.activeElement === search;
    const head = h('div', { class: 'fb-head' },
      h('b', { text: t.title }),
      h('span', { class: 'fb-root' }),
      P.doc ? h('button', { class: 'small fb-back', type: 'button', title: t.back, onclick: () => close() },
        svg('M15 6l-6 6 6 6'), t.back) : null);
    const nav = h('div', { class: 'fb-nav' });
    const input = h('input', { class: 'fb-search', type: 'search', placeholder: t.search, 'aria-label': t.search, value: query,
      oninput: (e) => { query = e.target.value; renderList(); } });
    const list = h('div', { class: 'fb-list', role: 'list' });
    const note = h('div', { class: 'fb-note', hidden: true });
    const hint = panelKind() ? h('div', { class: 'fb-hint', text: t.panelNote }) : null;
    panel.replaceChildren(...[head, hint, nav, input, list, note].filter(Boolean));
    renderNav();
    renderList();
    if (focused) { input.focus(); input.setSelectionRange(query.length, query.length); }
  }

  /** Up button, the path from the home folder, and shortcuts to the home and task folders. */
  function renderNav() {
    const t = T();
    const nav = panel.querySelector('.fb-nav');
    if (!nav) return;
    if (!folder) { nav.replaceChildren(); return; }
    const up = h('button', { class: 'icon fb-up', type: 'button', title: t.up, 'aria-label': t.up,
      disabled: !folder.parent || loading, onclick: () => go(folder.parent) }, svg('M12 19V5M5 12l7-7 7 7'));
    const crumbs = h('div', { class: 'fb-crumbs' });
    folder.crumbs.forEach((c, i) => {
      if (i) crumbs.append(h('span', { class: 'fb-sep', text: '/' }));
      const last = i === folder.crumbs.length - 1;
      crumbs.append(h('button', { class: `fb-crumb${last ? ' here' : ''}`, type: 'button', title: c.path,
        disabled: last || loading, onclick: () => go(c.path) }, c.name === '~' ? t.home : c.name));
    });
    const chips = h('div', { class: 'fb-chips' },
      h('button', { class: `fb-chip${folder.dir === folder.home ? ' on' : ''}`, type: 'button', title: folder.home,
        disabled: loading, onclick: () => go(folder.home) }, t.home),
      folder.workdir && !panelKind() ? h('button', { class: `fb-chip${folder.dir === folder.workdir ? ' on' : ''}`, type: 'button', title: folder.workdir,
        disabled: loading, onclick: () => go(folder.workdir) }, t.task) : null);
    const reload = h('button', { class: 'icon fb-up', type: 'button', title: t.reload, 'aria-label': t.reload,
      disabled: loading, onclick: () => { loadShared(); go(folder.dir); } },
    svg(['M20 11a8 8 0 0 0-14.9-4M4 4v4h4', 'M4 13a8 8 0 0 0 14.9 4M20 20v-4h-4']));
    const finder = h('button', { class: 'icon fb-up', type: 'button', title: t.openFolder, 'aria-label': t.openFolder,
      onclick: () => reveal(folder.dir) }, svg(REVEAL));
    nav.replaceChildren(h('div', { class: 'fb-path' }, up, crumbs, finder, reload), chips);
    // Keep the end of a long path in view.
    requestAnimationFrame(() => { crumbs.scrollLeft = crumbs.scrollWidth; });
  }

  function renderList() {
    const t = T();
    const list = panel.querySelector('.fb-list');
    const note = panel.querySelector('.fb-note');
    if (!list) return;
    const words = query.trim().toLowerCase().split(/\s+/).filter(Boolean);
    const match = (text) => words.every((w) => text.toLowerCase().includes(w));
    const current = P.doc && P.docs.find((d) => d.docId === P.doc.docId);
    const rows = [];

    const sharedShown = shared.filter((d) => d.expiresAt > Date.now() && match(d.name));
    if (sharedShown.length) {
      rows.push(h('div', { class: 'fb-group', text: t.sharedTitle }));
      rows.push(...sharedShown.map((d) => {
        const kind = d.editor || 'ppt';
        const isCurrent = Boolean(current && current.docId === d.docId);
        const device = d.device || String(d.path || '').split(' · ').slice(1).join(' · ') || '';
        const minutes = Math.max(1, Math.round((d.expiresAt - Date.now()) / 60000));
        const sub = t.from(device, d.folder, minutes);
        return h('button', { class: `fb-row${isCurrent ? ' current' : ''}`, type: 'button', role: 'listitem', title: sub,
          disabled: Boolean(opening), onclick: () => chooseShared(d) },
        h('span', { class: `fb-badge ${kind}`, text: t.badge[kind] }),
        h('span', { class: 'fb-text' }, h('span', { class: 'fb-name', text: d.name }), h('span', { class: 'fb-sub', text: sub })),
        opening === d.docId ? h('span', { class: 'fb-tag', text: t.opening }) : isCurrent ? h('span', { class: 'fb-tag', text: t.open }) : null);
      }));
      if (folder) rows.push(h('div', { class: 'fb-group', text: folder.crumbs[folder.crumbs.length - 1].name === '~' ? t.home : folder.crumbs[folder.crumbs.length - 1].name }));
    }

    if (error) rows.push(h('div', { class: 'fb-msg error', text: error }));
    else if (!folder || loading) rows.push(h('div', { class: 'fb-msg', text: t.loading }));
    else {
      const folders = folder.folders.filter((f) => match(f.name));
      const files = folder.files.filter((f) => match(f.name));
      if (!folders.length && !files.length) rows.push(h('div', { class: 'fb-msg', text: words.length ? t.noMatch : t.none }));
      rows.push(...folders.map((f) => h('button', { class: 'fb-row fb-folder', type: 'button', role: 'listitem', title: f.path,
        disabled: Boolean(opening), onclick: () => go(f.path) },
      h('span', { class: 'fb-ficon' }, svg(FOLDER)),
      h('span', { class: 'fb-text' }, h('span', { class: 'fb-name', text: f.name })),
      h('span', { class: 'fb-chev' }, svg('M9 6l6 6-6 6')))));
      rows.push(...files.map((f) => {
        const isCurrent = Boolean(current && !current.remote && current.path === f.display);
        const sub = [when(f.modifiedAt), size(f.size)].join(' · ');
        return h('div', { class: 'fb-item', role: 'listitem' },
          h('button', { class: `fb-row${isCurrent ? ' current' : ''}`, type: 'button', title: f.display,
            disabled: Boolean(opening), onclick: () => choose(f) },
          h('span', { class: `fb-badge ${f.kind}`, text: t.badge[f.kind] }),
          h('span', { class: 'fb-text' }, h('span', { class: 'fb-name', text: f.name }), h('span', { class: 'fb-sub', text: sub })),
          opening === f.path ? h('span', { class: 'fb-tag', text: t.opening }) : isCurrent ? h('span', { class: 'fb-tag', text: t.open }) : null),
          h('button', { class: 'icon fb-reveal', type: 'button', title: t.reveal, 'aria-label': `${t.reveal}: ${f.name}`,
            onclick: () => reveal(f.path) }, svg(REVEAL)));
      }));
    }
    list.replaceChildren(...rows);
    if (note) {
      const text = folder && !loading ? [folder.fellBack ? t.fellBack : '', folder.truncated ? t.truncated(folder.folders.length + folder.files.length) : ''].filter(Boolean).join(' ') : '';
      note.textContent = text;
      note.hidden = !text;
    }
  }

  /** List `dir`; without one, the folder the user was last in on this computer. */
  async function go(dir) {
    const mine = ++loadSeq;
    loading = true;
    error = '';
    query = '';
    const search = panel.querySelector('.fb-search');
    if (search) search.value = '';
    renderNav();
    renderList();
    try {
      const data = await P.ask('files', dir ? { path: dir } : {});
      if (mine !== loadSeq) return;
      folder = data;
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

  function loadShared() {
    // Shares arrive over device sync and may take a few seconds; the folder shows first.
    P.ask('shared', {}).then((data) => { shared = data.docs || []; }, () => { shared = []; }).finally(renderList);
  }

  /** Show the list where the user left it; it is read again each time, since files change. */
  function open() {
    if (!enabled()) return;
    query = '';
    document.body.classList.add('browsing');
    panel.hidden = false;
    render();
    loadShared();
    return go(folder ? folder.dir : '');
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
  const chooseShared = (doc) => openWith(doc.docId, async () => { await P.refreshList(); return { docId: doc.docId }; });

  button.addEventListener('click', () => (isOpen() ? close() : open()));
  document.addEventListener('keydown', (e) => {
    if (e.key === 'Escape' && isOpen() && P.doc) { e.preventDefault(); close(); }
  });

  // A "Choose a file" button on the empty page.
  const emptyButton = h('button', { class: 'browse small', type: 'button', hidden: true, onclick: () => open() });
  P.els.empty.append(emptyButton);

  window.OfficeFileBrowser = {
    open, close, isOpen,
    /** Called by task.js once the page knows what it is. */
    setup() {
      button.hidden = !enabled();
      emptyButton.hidden = !enabled();
      emptyButton.textContent = T().emptyButton;
      render();
    },
  };
})();
