'use strict';
// Office preview in the task's right sidebar. The page has no bridge of its own: it talks to the
// plugin's logic page (main.js) over a same-origin BroadcastChannel and wakes it with /wake.

(() => {
  const TEXT = {
    en: {
      emptyTitle: 'No file open',
      emptyHint: '',
      rendering: (n) => `Rendering page ${n}…`, loading: 'Loading…', checking: 'Reloading…',
      page: 'page', slide: 'slide', sheet: 'sheet',
      count: (n, unit) => `${n} ${unit}${n === 1 ? '' : 's'}`, of: (i, n) => `${i} / ${n}`, by: (name) => `rendered by ${name}`,
      modified: (d) => `modified ${d}`, fit: 'Fit',
      prev: 'Previous', next: 'Next', refresh: 'Reload', zoomIn: 'Zoom in', zoomOut: 'Zoom out', zoomFit: 'Fit to width',
      docs: 'Documents', pages: 'Go to page',
      saveTo: (name) => `Saved to: ${name}`, saveToNew: (path) => `${path} — created next to the original the first time you save`,
      reveal: /Mac/i.test(navigator.platform || navigator.userAgent) ? 'Show in Finder' : /Win/i.test(navigator.platform || navigator.userAgent) ? 'Show in Explorer' : 'Show in folder',
      engineOffice: 'Local Office', engineOfficeTip: (name) => `Rendered by local Office (${name})`,
      engineCli: 'OfficeCLI', engineCliTip: (name) => `Rendered by built-in ${name}`,
      engineBuiltin: 'Built-in', engineBuiltinTip: 'Parsed directly by the built-in OOXML editor (without local Office or OfficeCLI)',
      enginePdf: 'PDF', enginePdfTip: (name) => `PDF rendered by ${name}`,
      engineOtherTip: (name) => `Rendered by ${name}`,
      updated: 'Updated', missing: 'File not found.',
      notRunning: 'Office plugin unavailable.', failed: 'Could not load this page.',
      alt: (name, unit, i) => `${name}, ${unit} ${i}`,
    },
    zh: {
      emptyTitle: '未打开文件',
      emptyHint: '',
      rendering: (n) => `渲染第 ${n} 页…`, loading: '加载中…', checking: '刷新中…',
      page: '页', slide: '页', sheet: '个工作表',
      count: (n, unit) => `${n} ${unit}`, of: (i, n) => `${i} / ${n}`, by: (name) => `${name} 渲染`,
      modified: (d) => `修改于 ${d}`, fit: '适合',
      prev: '上一页', next: '下一页', refresh: '刷新', zoomIn: '放大', zoomOut: '缩小', zoomFit: '适合宽度',
      docs: '文档列表', pages: '跳转页面',
      saveTo: (name) => `保存到：${name}`, saveToNew: (path) => `${path}（第一次保存时在原文件旁创建）`,
      reveal: /Mac/i.test(navigator.platform || navigator.userAgent) ? '在访达中显示' : /Win/i.test(navigator.platform || navigator.userAgent) ? '在资源管理器中显示' : '打开所在目录',
      engineOffice: '本地Office', engineOfficeTip: (name) => `由本地 Office 渲染（${name}）`,
      engineCli: 'OfficeCLI', engineCliTip: (name) => `由内置 ${name} 渲染`,
      engineBuiltin: '内置解析', engineBuiltinTip: '由插件内置 OOXML 直接解析并编辑（未调用本地 Office 或 OfficeCLI）',
      enginePdf: 'PDF 渲染', enginePdfTip: (name) => `由 ${name} 渲染 PDF`,
      engineOtherTip: (name) => `渲染引擎：${name}`,
      updated: '已更新', missing: '文件不存在。',
      notRunning: 'Office 插件无响应。', failed: '加载失败。',
      alt: (name, unit, i) => `${name} 第 ${i} ${unit}`,
    },
  };
  const ZOOMS = [1, 1.25, 1.5, 2, 3];

  // Inside the editor card (MCP App) the page has no channel to the logic page: OfficeEmbed
  // (set up by ui/embed-shell.js) carries every request as a presentation_ui tool call instead.
  const embed = window.OfficeEmbed || null;
  const panel = embed?.panel === true;
  let session = embed ? '' : new URLSearchParams(location.search).get('session') || '';
  const channel = panel ? new BroadcastChannel('office-kit-remote-ppt') : embed ? null : new BroadcastChannel('office-kit-preview');
  const $ = (id) => document.getElementById(id);
  const els = {
    docs: $('docs'), docKind: $('docKind'), refresh: $('refresh'), meta: $('meta'), viewer: $('viewer'), stage: $('stage'), img: $('page'),
    empty: $('empty'), emptyTitle: $('emptyTitle'), emptyHint: $('emptyHint'), overlay: $('overlay'),
    prev: $('prev'), next: $('next'), pageSelect: $('pageSelect'), engineBadge: $('engineBadge'),
    zoomOut: $('zoomOut'), zoomFit: $('zoomFit'), zoomIn: $('zoomIn'),
    status: $('status'),
  };

  let t = TEXT.en;
  let lang = 'en';
  let docs = [];        // [{ docId, name, path, kind, lastPage }]
  let doc = null;       // last rendered page: { docId, name, path, kind, family, pageCount, page, labels, modifiedAt }
  let zoom = 0;         // index into ZOOMS
  let busy = false;
  let seq = 0;
  let checking = false;
  let started = false;
  let firstShow = null;
  const pending = new Map();
  // The sidebar routes each editable file to its format's editor.
  const hooks = {};

  // ------------------------------------------------------------------ messaging

  if (channel) channel.onmessage = (event) => {
    const m = event.data;
    if (!m || m.to !== 'page') return;
    const entry = m.reqId ? pending.get(m.reqId) : null;
    if (m.type === 'deliveries-changed') { window.OfficeFileBrowser?.loadShared(); return; }
    if (m.type === 'ack') { if (entry) entry.acked = true; return; }
    if (m.type === 'progress') { if (entry && entry.onProgress) entry.onProgress(m.message); return; }
    if (m.type === 'result') {
      if (!entry) return;
      entry.cleanup();
      if (m.ok) entry.resolve(m.data);
      else entry.reject(Object.assign(new Error(m.message || t.failed), { code: m.code }));
      return;
    }
    if (m.type === 'show' && m.session === session) {
      if (m.edit) return showEditor();
      if (started) guard(() => openDoc(m.docId, m.page, true, m.slideId));
      else firstShow = m;
      return;
    }
    if (m.type === 'locale') loadLocale().then(() => { renderChrome(); window.OfficeFileBrowser?.setup(); if (hooks.locale) hooks.locale(); });
  };

  function wake() {
    return fetch('/wake').catch(() => null);
  }

  /** Ask main.js; resend (waking it) until it acknowledges, then wait for the result. */
  function ask(op, fields, onProgress) {
    if (embed) return embed.transport.ask(op, fields || {}, onProgress);
    return channelRequest(op, fields, onProgress);
  }

  function channelRequest(op, fields, onProgress, { timeout, signal } = {}) {
    const reqId = (crypto.randomUUID && crypto.randomUUID()) || `${Date.now()}-${Math.random().toString(36).slice(2)}`;
    const message = Object.assign({ to: 'brain', reqId, session, op }, fields || {});
    return new Promise((resolve, reject) => {
      const entry = { resolve, reject, onProgress, acked: false, started: Date.now() };
      let deadline;
      const fail = (message) => { entry.cleanup(); reject(new Error(message)); };
      const abort = () => fail(t.failed);
      entry.cleanup = () => {
        pending.delete(reqId);
        clearInterval(entry.timer);
        clearTimeout(deadline);
        signal?.removeEventListener('abort', abort);
      };
      if (signal?.aborted) return abort();
      pending.set(reqId, entry);
      signal?.addEventListener('abort', abort, { once: true });
      if (timeout) deadline = setTimeout(() => fail(t.failed), timeout);
      const post = () => { if (!entry.acked && pending.has(reqId)) channel.postMessage(message); };
      wake().then(post);
      entry.timer = setInterval(() => {
        const age = Date.now() - entry.started;
        if (!entry.acked && age > 20000) {
          fail(t.notRunning);
        } else if (entry.acked && age > 16 * 60 * 1000) {
          fail(t.failed);
        } else if (!entry.acked) {
          wake().then(post);
        }
      }, 800);
    });
  }

  /**
   * A page image as an <img> source. A slide too large for one reply arrives as { chunks } and is
   * fetched piece by piece, then drawn here by Cindy's own browser engine.
   */
  async function imageSrc(image, onProgress) {
    if (!image) throw new Error(t.failed);
    if (typeof image.data === 'string') return `data:${image.mimeType};base64,${image.data}`;
    const id = image.chunks && image.chunks.id;
    if (typeof id !== 'string') throw new Error(t.failed);
    const parts = [];
    let offset = 0;
    for (let guard = 0; offset !== null && guard < 200; guard++) {
      const piece = await ask('image-chunk', { chunk: id, docId: image.chunks.docId, offset }, onProgress);
      if (!piece || typeof piece.data !== 'string') throw new Error(t.failed);
      parts.push(piece.data);
      offset = piece.next;
    }
    if (offset !== null) throw new Error(t.failed);
    return `data:${image.mimeType};base64,${parts.join('')}`;
  }

  // A restarted worker has lost its chunk grants. Re-request the rendered image once.
  async function retryPreview(read) {
    try { return await read(); }
    catch (error) {
      if (error.code !== 'PREVIEW_EXPIRED' && error.code !== 'SYNC_PREVIEW_EXPIRED') throw error;
      return read();
    }
  }

  // ------------------------------------------------------------------ where changes are saved
  // Under the file name, while an editor shows a file of this computer: the edited copy changes go
  // to, and a button that shows it in Finder (Explorer). saveTo: { name, path, exists } or null.
  let saveInfo = null;
  function setSaveLine(info) {
    saveInfo = info && info.saveTo && info.docId ? info : null;
    const line = $('saveTo');
    if (!line) return;
    line.hidden = !saveInfo;
    if (!saveInfo) { window.officeCollaboration?.show(null); return; }
    const name = $('saveToName');
    name.textContent = t.saveTo(saveInfo.saveTo.name);
    name.title = saveInfo.saveTo.remote ? (lang === 'zh' ? '自动保存到来源电脑的 Office 副本。原任务可写时同步到原文件旁。' : 'Autosaved in Office on the source computer. Synced beside the original when the source task allows writes.') : saveInfo.saveTo.exists ? saveInfo.saveTo.path : t.saveToNew(saveInfo.saveTo.path);
    const button = $('saveToReveal');
    button.hidden = Boolean(saveInfo.saveTo.remote || (embed?.standalone && !embed.local));
    window.officeCollaboration?.show(info);
    const label = $('saveToRevealLabel');
    if (label) label.textContent = t.reveal;
    else button.textContent = t.reveal;
    button.title = t.reveal;
    button.setAttribute('aria-label', t.reveal);
  }
  if ($('saveToReveal')) $('saveToReveal').onclick = async () => {
    if (!saveInfo) return;
    try { await ask('reveal-save', { docId: saveInfo.docId }); } catch (error) { setStatus((error && error.message) || t.failed, true); }
  };

  function docTypeBadge(d) {
    if (!d) return null;
    if (d.editor === 'word' || d.family === 'writer') return { cls: 'word', text: 'W' };
    if (d.editor === 'excel' || d.family === 'calc') return { cls: 'excel', text: 'X' };
    if (d.family === 'impress') return { cls: 'ppt', text: 'P' };
    if (d.family === 'pdf') return { cls: 'pdf', text: 'PDF' };
    const ext = String(d.name || d.path || '').toLowerCase().match(/\.([a-z0-9]+)$/)?.[1] || '';
    if (['pptx', 'pptm', 'ppt', 'potx', 'ppsx'].includes(ext)) return { cls: 'ppt', text: 'P' };
    if (['docx', 'docm', 'doc', 'dotx', 'rtf'].includes(ext)) return { cls: 'word', text: 'W' };
    if (['xlsx', 'xlsm', 'xls', 'xltx', 'xlsb'].includes(ext)) return { cls: 'excel', text: 'X' };
    if (ext === 'pdf') return { cls: 'pdf', text: 'PDF' };
    return null;
  }

  function renderDocKind(d) {
    const el = els.docKind;
    if (!el) return;
    const badge = docTypeBadge(d);
    if (!badge) { el.hidden = true; return; }
    el.hidden = false;
    el.className = `doc-kind ${badge.cls}`;
    el.textContent = badge.text;
    const engine = describeEngine(d);
    el.title = engine ? engine.tip : '';
  }

  // ------------------------------------------------------------------ engine status badge
  const SVG_NS = 'http://www.w3.org/2000/svg';
  function engineIcon(kind) {
    const svg = document.createElementNS(SVG_NS, 'svg');
    svg.setAttribute('viewBox', '0 0 24 24');
    svg.setAttribute('aria-hidden', 'true');
    const add = (tag, attrs) => {
      const el = document.createElementNS(SVG_NS, tag);
      for (const [k, v] of Object.entries(attrs)) el.setAttribute(k, v);
      svg.append(el);
    };
    if (kind === 'office') {
      add('rect', { x: '3', y: '4', width: '18', height: '12', rx: '2' });
      add('path', { d: 'M8 20h8M12 16v4' });
    } else if (kind === 'officecli') {
      add('rect', { x: '3', y: '4', width: '18', height: '16', rx: '2' });
      add('path', { d: 'M8 10l3 2.5L8 15M13 15h3' });
    } else if (kind === 'builtin') {
      add('path', { d: 'M12 3l9 4.5-9 4.5-9-4.5L12 3zM3 12l9 4.5 9-4.5M3 16.5l9 4.5 9-4.5' });
    } else {
      add('path', { d: 'M14 3H7a2 2 0 0 0-2 2v14a2 2 0 0 0 2 2h10a2 2 0 0 0 2-2V8z' });
      add('path', { d: 'M14 3v5h5' });
    }
    return svg;
  }

  function describeEngine(d) {
    if (!d) return null;
    const raw = typeof d.renderer === 'string' ? d.renderer.trim() : '';
    if (raw) {
      if (/^Microsoft\b/i.test(raw)) return { kind: 'office', label: t.engineOffice, tip: t.engineOfficeTip(raw) };
      if (/^OfficeCLI\b/i.test(raw)) return { kind: 'officecli', label: t.engineCli, tip: t.engineCliTip(raw) };
      if (/^Poppler\b/i.test(raw)) return { kind: 'pdf', label: 'Poppler', tip: t.enginePdfTip(raw) };
      if (/^QuickLook\b/i.test(raw)) return { kind: 'pdf', label: 'QuickLook', tip: t.enginePdfTip(raw) };
      if (/^PDF\b/i.test(raw)) return { kind: 'pdf', label: t.enginePdf, tip: t.enginePdfTip(raw) };
      return { kind: 'other', label: raw, tip: t.engineOtherTip(raw) };
    }
    if (d.editor === 'word' || d.editor === 'excel') {
      return { kind: 'builtin', label: t.engineBuiltin, tip: t.engineBuiltinTip };
    }
    if (d.family === 'pdf') {
      return { kind: 'pdf', label: t.enginePdf, tip: t.enginePdf };
    }
    return null;
  }

  let lastEngineKey = '';
  function renderEngineBadge(d) {
    const el = els.engineBadge;
    if (!el) return;
    const info = describeEngine(d);
    if (!info) {
      el.hidden = true;
      lastEngineKey = '';
      return;
    }
    const key = `${info.kind}|${info.label}|${info.tip}`;
    el.hidden = false;
    if (key === lastEngineKey) return;
    lastEngineKey = key;
    el.className = `engine-badge is-${info.kind}`;
    el.title = info.tip;
    el.setAttribute('aria-label', info.tip);
    const label = document.createElement('span');
    label.className = 'eb-label';
    label.textContent = info.label;
    el.replaceChildren(engineIcon(info.kind), label);
  }

  // ------------------------------------------------------------------ rendering

  function unitWord(d) {
    const target = d || doc;
    if (!target) return t.page;
    if (target.family === 'calc' && target.labels) return t.sheet;
    if (target.family === 'impress') return t.slide;
    return t.page;
  }

  let statusTimer = 0;
  function setStatus(text, error, ttlMs) {
    clearTimeout(statusTimer);
    els.status.textContent = text || '';
    els.status.classList.toggle('error', Boolean(error));
    if (text && !error && ttlMs) {
      statusTimer = setTimeout(() => {
        if (!els.status.classList.contains('error')) els.status.textContent = '';
      }, ttlMs);
    }
  }

  function setBusy(on, label) {
    busy = on;
    els.viewer.classList.toggle('loading', on);
    els.overlay.textContent = on ? (label || t.loading) : '';
    renderChrome();
  }

  function renderChrome() {
    els.emptyTitle.textContent = t.emptyTitle;
    els.emptyHint.textContent = t.emptyHint;
    for (const [el, label] of [[els.prev, t.prev], [els.next, t.next], [els.refresh, t.refresh], [els.zoomIn, t.zoomIn], [els.zoomOut, t.zoomOut], [els.zoomFit, t.zoomFit], [els.docs, t.docs], [els.pageSelect, t.pages]]) {
      el.title = label;
      el.setAttribute('aria-label', label);
    }
    els.zoomFit.textContent = zoom === 0 ? t.fit : `${Math.round(ZOOMS[zoom] * 100)}%`;
    els.empty.hidden = Boolean(doc) || busy;

    if (els.docs.options.length !== docs.length || docs.some((d, i) => els.docs.options[i].value !== d.docId)) {
      els.docs.replaceChildren(...docs.map((d) => {
        const option = document.createElement('option');
        option.value = d.docId;
        // Two previewed files can share a name (e.g. a/deck.pptx and b/deck.pptx): show their paths then.
        // Shared files always name the computer they come from.
        option.textContent = d.remote || docs.some((o) => o !== d && o.name === d.name) ? d.path : d.name;
        option.title = d.path;
        return option;
      }));
    }
    if (doc) els.docs.value = doc.docId;
    els.docs.classList.toggle('single', docs.length <= 1);

    const editing = Boolean(hooks.active && hooks.active());
    if (!editing) setSaveLine(null); // only the editors save
    if (editing) {
      hooks.chrome();
    } else if (doc) {
      const tip = [doc.path || doc.name, doc.kind, t.count(doc.pageCount, unitWord())];
      if (doc.renderer) tip.push(t.by(doc.renderer));
      const date = new Date(doc.modifiedAt);
      if (!Number.isNaN(date.getTime())) tip.push(t.modified(date.toLocaleString(lang === 'zh' ? 'zh-CN' : 'en')));
      els.docs.title = tip.join(' · ');
      els.meta.textContent = '';
      els.meta.title = '';
      if (els.pageSelect.options.length !== doc.pageCount || els.pageSelect.dataset.doc !== doc.docId) {
        els.pageSelect.dataset.doc = doc.docId;
        els.pageSelect.replaceChildren();
        for (let i = 1; i <= doc.pageCount; i++) {
          const option = document.createElement('option');
          option.value = String(i);
          option.textContent = doc.labels ? doc.labels[i - 1] : t.of(i, doc.pageCount);
          els.pageSelect.append(option);
        }
      }
      els.pageSelect.value = String(doc.page);
    } else {
      els.meta.textContent = '';
      els.pageSelect.replaceChildren();
    }
    renderDocKind(doc);
    renderEngineBadge(doc);
    document.body.classList.toggle('single-page', Boolean(doc && doc.pageCount <= 1));
    const ready = Boolean(doc) && !busy;
    els.docs.disabled = busy || docs.length <= 1;
    els.refresh.disabled = embed?.kind === 'remote-ppt' ? busy : !ready;
    if (!(hooks.active && hooks.active())) {
      els.prev.disabled = !ready || doc.page <= 1;
      els.next.disabled = !ready || doc.page >= doc.pageCount;
      els.pageSelect.disabled = !ready || doc.pageCount < 2;
    }
    els.zoomOut.disabled = !doc || zoom === 0;
    els.zoomIn.disabled = !doc || zoom === ZOOMS.length - 1;
    els.zoomFit.disabled = !doc;
  }

  function applyZoom() {
    const width = `${ZOOMS[zoom] * 100}%`;
    const slide = els.viewer.querySelector('.slide.current');
    const top = slide?.getBoundingClientRect().top;
    els.stage.style.width = width;
    els.viewer.style.setProperty('--slide-preview-width', width);
    if (slide) els.viewer.scrollTop += slide.getBoundingClientRect().top - top;
    hooks.zoomed?.();
    renderChrome();
  }

  async function loadPage(docId, page, options) {
    const opts = options || {};
    const mine = ++seq;
    setBusy(true, opts.refresh ? t.checking : t.rendering(page || 1));
    if (!opts.keepStatus) setStatus('');
    try {
      const { data, src } = await retryPreview(async () => {
        const data = await ask('page', { docId, page, refresh: Boolean(opts.refresh) }, (message) => {
          if (mine === seq && message) els.overlay.textContent = message;
        });
        return { data, src: mine === seq ? await imageSrc(data.image) : null };
      });
      if (mine !== seq) return;
      const previous = doc;
      doc = { docId: data.docId, name: data.name, path: data.path, kind: data.kind, family: data.family, pageCount: data.pageCount, page: data.page, labels: data.labels || null, modifiedAt: data.modifiedAt, revision: data.revision, renderer: data.renderer || null };
      if (!previous || previous.docId !== doc.docId) els.viewer.scrollTo(0, 0);
      els.img.src = src;
      els.img.width = data.image.width;
      els.img.height = data.image.height;
      els.img.alt = t.alt(doc.name, unitWord(), doc.page);
      els.img.hidden = false;
      const listed = docs.find((d) => d.docId === doc.docId);
      if (listed) listed.lastPage = doc.page;
      if (opts.announce && data.updated) setStatus(t.updated, false, 4000);
      return true;
    } catch (error) {
      if (mine !== seq) return false;
      if (error.code === 'PREVIEW_EXPIRED' || error.code === 'NOT_FOUND') await refreshList();
      if (mine === seq && !(embed?.standalone && opts.keepStatus && els.status.textContent)) setStatus(error.message || t.failed, true);
      return false;
    } finally {
      if (mine === seq) setBusy(false);
    }
  }

  async function refreshList() {
    const valid = embed?.editing ? guardEdit() : null;
    const state = await ask('state', {});
    if (valid && !valid()) return state;
    docs = state.docs || [];
    if (doc && !docs.some((d) => d.docId === doc.docId)) {
      doc = null;
      els.img.hidden = true;
    }
    renderChrome();
    return state;
  }

  async function openDoc(docId, page, fromAi, slideId) {
    try {
      if (!docs.some((d) => d.docId === docId)) await refreshList();
      else if (fromAi) {
        // Move the file to the top of the list, as main.js already did.
        docs = [docs.find((d) => d.docId === docId), ...docs.filter((d) => d.docId !== docId)];
      }
    } catch (error) {
      setStatus(error.message || t.failed, true);
      return;
    }
    const listed = docs.find((d) => d.docId === docId);
    if (embed?.kind !== 'card-preview' && hooks.open && listed?.editable) {
      await hooks.open(listed, { fromAi, slideId });
      return;
    }
    if (hooks.close) hooks.close();
    await loadPage(docId, page, { refresh: fromAi, announce: false });
  }

  let installed = false;
  function installEditors() {
    const documents = window.OfficeDocumentEditor;
    if (!documents || installed) return;
    installed = true;
    const slides = { ...hooks };
    let editor = slides;
    for (const name of ['active', 'close', 'chrome', 'step', 'select', 'reload', 'fileChanged',
      'leave', 'locale', 'relayout', 'zoomed', 'cardDraft', 'cardLocation', 'resumeCard']) {
      hooks[name] = (...args) => editor[name]?.(...args);
    }
    hooks.open = async (summary, options) => {
      const next = summary.editor ? documents : slides;
      if (editor !== next) editor.close?.();
      editor = next;
      await editor.open(summary, options);
    };
    hooks.proposal = async (target) => {
      if (!docs.some((item) => item.docId === target.docId)) await refreshList().catch(() => {});
      const summary = docs.find((item) => item.docId === target.docId);
      if (!summary) return;
      if (editor !== (summary.editor ? documents : slides) || doc?.docId !== target.docId) {
        if (!await hooks.leave()) return;
        await hooks.open(summary, { fromAi: true, slideId: target.slideId });
      }
      await editor.proposal?.(target);
    };
  }

  /** This tab of the task shows files the user opened to edit with the editor's own page. */
  function showEditor() {
    location.replace(`remote-panel.html?session=${encodeURIComponent(session)}`);
  }

  let startup;
  async function start() {
    if (embed) {
      await embed.ready;
      if (embed.standalone || embed.kind === 'summary-card') return;
      session = embed.transport.session;
    }
    return startup ||= startView();
  }

  async function startView() {
    if (embed && embed.kind !== 'card-preview') installEditors();
    await loadLocale();
    renderChrome();
    window.OfficeFileBrowser?.setup();
    if (!session) return;
    try {
      const state = await refreshList();
      if (!embed && !firstShow && docs.find((d) => d.docId === state.current)?.showEditor) return showEditor();
      const target = firstShow || embed?.transport.initial;
      started = true;
      firstShow = null;
      if (target && docs.some((item) => item.docId === target.docId)) {
        await openDoc(target.docId, target.page, true, target.slideId);
        if (target.requestId && hooks.proposal) await hooks.proposal(target);
        return;
      }
      // Opened without a file to show (from the tab or the task menu): let the user pick one.
      if ((embed?.kind === 'sidebar' || embed?.kind === 'remote-ppt') && window.OfficeFileBrowser) { window.OfficeFileBrowser.open(); return; }
      if (state.current) await openDoc(state.current, docs.find((d) => d.docId === state.current)?.lastPage);
    } catch (error) {
      setStatus(error.message || t.failed, true);
      started = true;
    }
  }

  async function loadLocale() {
    if (embed) {
      lang = embed.transport.lang();
      t = TEXT[lang];
      document.documentElement.lang = lang === 'zh' ? 'zh-CN' : 'en';
      return;
    }
    try {
      const reply = await (await fetch('/app-context')).json();
      const locale = String((reply.context && (reply.context.uiLocale || reply.context.locale)) || 'en');
      lang = locale === 'zh-CN' ? 'zh' : 'en'; // only Simplified Chinese is translated
    } catch {
      lang = 'en';
    }
    t = TEXT[lang];
    document.documentElement.lang = lang === 'zh' ? 'zh-CN' : 'en';
  }

  // Reload by itself when the file changes (e.g. the AI edited it), only while the page is visible.
  async function checkFile() {
    if (!doc || busy || checking || document.visibilityState !== 'visible') return;
    checking = true;
    const checked = doc.docId;
    const valid = guardEdit(true);
    const stale = () => embed?.standalone && (!valid() || doc?.docId !== checked);
    try {
      const result = await ask('check', { docId: doc.docId });
      if (stale()) return;
      if (!result.exists) setStatus(t.missing, true);
      else if (result.changed && !busy) {
        await new Promise((r) => setTimeout(r, 1200)); // let a burst of writes settle
        if (stale()) return;
        if (hooks.active && hooks.active()) await hooks.fileChanged();
        else await loadPage(doc.docId, doc.page, { refresh: true, announce: true });
      }
    } catch { /* plugin asleep or busy; try again on the next tick */ }
    finally { checking = false; }
  }
  if (!embed) setInterval(checkFile, 4000);
  else window.addEventListener('focus', () => {
    if (embed.kind === 'sidebar' || embed.editing) checkFile();
  });

  // ------------------------------------------------------------------ controls

  const deckOn = () => Boolean(hooks.active && hooks.active());
  const go = (page) => { if (doc && !busy && page >= 1 && page <= doc.pageCount && page !== doc.page) loadPage(doc.docId, page); };
  els.prev.onclick = () => (deckOn() ? hooks.step(-1) : doc && go(doc.page - 1));
  els.next.onclick = () => (deckOn() ? hooks.step(1) : doc && go(doc.page + 1));
  els.pageSelect.onchange = () => (deckOn() ? hooks.select(els.pageSelect.value) : go(Number(els.pageSelect.value)));
  els.refresh.onclick = () => {
    if (embed?.kind !== 'remote-ppt') return deckOn() ? hooks.reload() : doc && loadPage(doc.docId, doc.page, { refresh: true, announce: true });
    guard(async () => {
      const previous = doc?.docId;
      setBusy(true, t.checking);
      try {
        const state = await refreshList();
        if (previous && doc && deckOn()) await hooks.reload();
        else if (state.current) await openDoc(state.current);
        else hooks.close?.();
      } catch (error) { setStatus(error.message || t.failed, true); }
      finally { setBusy(false); }
    });
  };
  els.docs.onchange = () => {
    const target = docs.find((d) => d.docId === els.docs.value);
    if (!target) return;
    guard(async () => {
      if (target.editable && hooks.open) await hooks.open(target, {});
      else { if (hooks.close) hooks.close(); await loadPage(target.docId, target.lastPage || 1); }
    }, () => { if (doc) els.docs.value = doc.docId; });
  };
  /** Run `action` unless the editor has unsaved changes the user wants to keep. */
  function guard(action, onCancel) {
    if (hooks.leave) hooks.leave().then((ok) => (ok ? action() : onCancel && onCancel()));
    else action();
  }
  els.zoomIn.onclick = () => { if (zoom < ZOOMS.length - 1) { zoom++; applyZoom(); } };
  els.zoomOut.onclick = () => { if (zoom > 0) { zoom--; applyZoom(); } };
  els.zoomFit.onclick = () => { zoom = 0; applyZoom(); };
  document.addEventListener('keydown', (event) => {
    if (event.defaultPrevented || event.isComposing) return;
    if ((event.metaKey || event.ctrlKey) && !event.altKey && (event.key === 's' || event.key === 'S')) {
      if (doc && !document.body.classList.contains('browsing')) event.preventDefault();
    }
  });
  els.viewer.addEventListener('keydown', (event) => {
    if (!doc || event.defaultPrevented ||
        event.target.closest('input, textarea, select, button, [contenteditable="true"]')) return;
    const key = event.key;
    if (key === 'ArrowLeft' || key === 'PageUp') { event.preventDefault(); els.prev.click(); }
    else if (key === 'ArrowRight' || key === 'PageDown') { event.preventDefault(); els.next.click(); }
    else if (key === '+' || key === '=') { event.preventDefault(); els.zoomIn.click(); }
    else if (key === '-') { event.preventDefault(); els.zoomOut.click(); }
    else if (key === '0') { event.preventDefault(); els.zoomFit.click(); }
  });
  let scrollTimer = 0;
  els.viewer.addEventListener('scroll', () => {
    els.viewer.classList.add('is-scrolling');
    clearTimeout(scrollTimer);
    scrollTimer = setTimeout(() => els.viewer.classList.remove('is-scrolling'), 2000);
  }, { passive: true });

  // The same document can be reopened while an earlier async operation
  // is pending. Only the originating card turn and input revision may render it.
  function guardEdit(body = false) { return embed?.guard?.(body) || (() => true); }

  window.OfficePreview = {
    guardEdit,
    hooks, session, els, ask, channelRequest, imageSrc, retryPreview, setSaveLine, loadPage, openDoc, setStatus, setBusy, renderChrome, refreshList,
    get t() { return t; }, get lang() { return lang; }, get doc() { return doc; }, get docs() { return docs; },
    get zoom() { return ZOOMS[zoom]; },
    get busy() { return busy; }, clearDoc() { doc = null; els.img.hidden = true; renderChrome(); },
    embed, loadLocale, start, installEditors,
    cancelPage() {
      ++seq;
      setBusy(false);
      zoom = 0;
      applyZoom();
      els.viewer.scrollTo(0, 0);
    },
    /** The deck editor loads slide images itself; it reports the file shown so polling and the header keep working. */
    setDoc(next) { doc = next; renderChrome(); },
  };
  applyZoom();
  if (!embed && document.readyState === 'loading') document.addEventListener('DOMContentLoaded', start, { once: true });
  else setTimeout(start, 0);
})();
