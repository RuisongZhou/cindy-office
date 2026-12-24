
window.OfficeEmbed = (() => { let resolve; const ready = new Promise((r) => { resolve = r; }); return { kind: 'remote-ppt', panel: true, ready, resolve: () => resolve(), transport: null }; })();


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



'use strict';
// Helpers shared by the presentation editor (ui/deck/) and the Word / Excel editor (ui/doc/):
// building DOM nodes, and a word-level diff of two texts. scripts/build.cjs loads this before both.

window.OfficeEditorKit = (() => {
  /** h('div', { class, text, onclick, ...attributes }, ...children): a DOM element. */
  const h = (tag, attrs, ...children) => {
    const el = document.createElement(tag);
    for (const [k, v] of Object.entries(attrs || {})) {
      if (v === undefined || v === null || v === false) continue;
      if (k === 'class') el.className = v;
      else if (k === 'text') el.textContent = v;
      else if (k.startsWith('on')) el.addEventListener(k.slice(2), v);
      else el.setAttribute(k, v === true ? '' : v);
    }
    for (const c of children.flat()) if (c !== null && c !== undefined && c !== false) el.append(c.nodeType ? c : document.createTextNode(String(c)));
    return el;
  };

  /** Words, single CJK characters, spaces and punctuation, as the diff compares them. */
  function tokenize(text) {
    return String(text || '').match(/[\u3000-\u9fff\uac00-\ud7af\uff00-\uffef]|[A-Za-z0-9_\u00c0-\u024f'’-]+|\s+|[^\sA-Za-z0-9_\u3000-\u9fff]/g) || [];
  }

  /**
   * [kind, text] runs with kind 'eq', 'del' or 'ins'. When the two token counts multiplied exceed
   * maxCells the texts are too long to compare and come back as one deletion and one insertion.
   */
  function diffTokens(a, b, maxCells) {
    const x = tokenize(a);
    const y = tokenize(b);
    if (x.length * y.length > maxCells) return [['del', a], ['ins', b]];
    const n = x.length;
    const m = y.length;
    const dp = Array.from({ length: n + 1 }, () => new Uint16Array(m + 1));
    for (let i = n - 1; i >= 0; i--) {
      for (let j = m - 1; j >= 0; j--) {
        dp[i][j] = x[i] === y[j] ? dp[i + 1][j + 1] + 1 : Math.max(dp[i + 1][j], dp[i][j + 1]);
      }
    }
    const out = [];
    const push = (kind, text) => {
      const last = out[out.length - 1];
      if (last && last[0] === kind) last[1] += text;
      else out.push([kind, text]);
    };
    let i = 0;
    let j = 0;
    while (i < n && j < m) {
      if (x[i] === y[j]) { push('eq', x[i]); i++; j++; }
      else if (dp[i + 1][j] >= dp[i][j + 1]) { push('del', x[i]); i++; }
      else { push('ins', y[j]); j++; }
    }
    while (i < n) push('del', x[i++]);
    while (j < m) push('ins', y[j++]);
    return out;
  }

  /**
   * The card's sideways row of slides: slides near an edge with more beyond it shrink, fade and
   * slip under their neighbours, so the deck trails off instead of being cut. The effect fades
   * out as the row reaches its end, so the first and last slides show whole.
   */
  function shapeStrip(strip, row) {
    if (!strip || !row.children.length || !document.body.classList.contains('inline')) return;
    const W = row.clientWidth;
    const tw = row.firstChild.offsetWidth;
    if (!W || !tw) return;
    const left = row.scrollLeft;
    const max = row.scrollWidth - W;
    const zone = Math.min(tw, W * 0.25);
    const onRight = Math.min(Math.max((max - left) / (tw * 0.75), 0), 1);
    const onLeft = Math.min(Math.max(left / (tw * 0.75), 0), 1);
    const n = row.children.length;
    let i = 0;
    for (const slot of row.children) {
      const c = slot.offsetLeft - left + tw / 2;
      let p = 0;
      let dir = 0;
      if (c > W - zone) { p = Math.min((c - (W - zone)) / zone, 2.2) * onRight; dir = -1; }
      else if (c < zone) { p = Math.min((zone - c) / zone, 2.2) * onLeft; dir = 1; }
      const st = slot.firstChild;
      if (p < 0.01) {
        st.style.transform = ''; st.style.opacity = ''; st.style.visibility = ''; slot.style.zIndex = String(n + 1);
      } else {
        st.style.transformOrigin = dir < 0 ? 'left center' : 'right center';
        st.style.transform = `translateX(${(dir * tw * 0.55 * p).toFixed(1)}px) scale(${(1 - 0.22 * p).toFixed(3)})`;
        const opacity = Math.max(1 - 0.45 * p, 0);
        st.style.opacity = opacity.toFixed(2);
        st.style.visibility = opacity < 0.15 ? 'hidden' : ''; // about two per edge, then gone (and not clickable)
        slot.style.zIndex = String(dir < 0 ? n - i : i + 1);
      }
      i++;
    }
    strip.classList.toggle('more-left', left > 2);
    strip.classList.toggle('more-right', max - left > 2);
  }

  return Object.freeze({ h, tokenize, diffTokens, shapeStrip });
})();

'use strict';

const SYNC_DISPLAY_CONTROLS = /[\u0000-\u001f\u007f-\u009f\u200e\u200f\u202a-\u202e\u2066-\u2069]/u;

function cleanSyncDeviceName(value, fallback) {
  if (typeof value !== 'string') return fallback;
  const clean = value.replace(new RegExp(SYNC_DISPLAY_CONTROLS, 'gu'), '').replace(/\s+/gu, ' ').trim();
  return Array.from(clean).slice(0, 48).join('').trimEnd() || fallback;
}

/** Include only a relative, displayable path. Never try to repair an unsafe path. */
function relativeSyncPath(value) {
  if (typeof value !== 'string' || SYNC_DISPLAY_CONTROLS.test(value)) return undefined;
  const display = value.trim().replace(/\\/g, '/');
  if (/^[~/]|^[a-z]:/i.test(display) || display.split('/').includes('..')) return undefined;
  return display;
}
'use strict';
window.describeOfficeShare = (share) => {
  return { visible: true, expired: Boolean(share.stale), mode: share.readOnly ? 'read-only' : 'editable' };
};

window.createRemotePptTransport = (request, expired, currentDocId = () => undefined) => {
  let listedShares = new Map();
  let openShare;
  const routeOf = (docId) => listedShares.get(docId) ??
    (openShare?.docId === docId && currentDocId() === docId ? openShare : undefined);
  let previews = Promise.resolve();
  const transport = async (op, fields, onProgress, timeout) => {
    if (op === 'state') {
      const data = await request({ op }, onProgress, timeout);
      const open = routeOf(currentDocId());
      const docs = (data.docs || []).map((doc) => ({ ...doc, remote: true, shared: true }));
      const nextShares = new Map(docs.map((doc) => [doc.docId, doc]));
      const failedPeers = new Set(data.failedPeers || []);
      // The logic page can restart while the panel still has the last good list.
      for (const share of listedShares.values()) {
        if (!failedPeers.has(share.peer) || nextShares.has(share.docId)) continue;
        const stale = { ...share, stale: true, readOnly: true, editable: false };
        docs.push(stale);
        nextShares.set(stale.docId, stale);
      }
      // An inbox change must not dispatch the open editor's next operation to a local file.
      openShare = open && !nextShares.has(open.docId) ? open : undefined;
      listedShares = nextShares;
      return { ...data, docs };
    }
    const { docId, remember, refresh, ...args } = fields;
    const invoke = () => {
      const share = routeOf(docId);
      if (!share?.peer || window.describeOfficeShare(share).expired) throw expired();
      return request({ ...args, op, ticket: docId, sourceDeviceId: share.peer }, onProgress, timeout);
    };
    if (op !== 'page') return invoke();
    const next = previews.then(invoke);
    previews = next.catch(() => {});
    return next;
  };
  transport.has = (docId) => Boolean(routeOf(docId));
  transport.openableFiles = () => {
    const active = currentDocId();
    const docs = [...listedShares.values()].filter((share) => share.docId === active || !window.describeOfficeShare(share).expired);
    if (openShare && openShare.docId === active) docs.push(openShare);
    return docs;
  };
  return transport;
};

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
      sharedTitle: 'Partner documents',
      sharedEmpty: 'Partner documents appear here. You can also open the Office card in the conversation.',
      readOnly: 'Read-only',
      editable: 'Editable', otherComputer: 'Another computer',
      shareExpired: 'Source computer unavailable.', shareUnavailable: 'Open the original conversation to check this document.',
      shareStale: 'Could not refresh right now',
      from: (device, folder) => `from ${device}${folder ? ` · in ${folder}` : folder === '' ? ' · in its task folder' : ''}`,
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
      sharedTitle: '伙伴文档',
      sharedEmpty: '伙伴交付的文档会出现在这里。也可以打开原对话的 Office 卡片。',
      readOnly: '只读',
      editable: '可编辑', otherComputer: '另一台电脑',
      shareExpired: '暂时无法连接源电脑。', shareUnavailable: '暂时无法访问，请打开原对话。',
      shareStale: '暂时无法刷新',
      from: (device, folder) => `来自 ${device}${folder ? ` · 位于 ${folder}` : folder === '' ? ' · 位于任务目录' : ''}`,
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
    const key = JSON.stringify([P.lang, available.length > 0, sharedFailures, opening, P.doc?.docId, matches]);
    if (section === lastSharedSection && key === lastSharedKey) return;
    lastSharedSection = section;
    lastSharedKey = key;
    const focused = section.contains(document.activeElement) ? document.activeElement.dataset.shareId : null;

    if (!available.length) {
      if (inTask()) return section.replaceChildren();
      section.replaceChildren(h('div', { class: 'fb-shared-empty' }, svg(SHARE_DEV), h('span', { text: sharedFailures ? t.shareStale : t.sharedEmpty })));
      return;
    }
    if (!matches.length) {
      section.replaceChildren();
      return;
    }
    const rows = matches.map(({ doc, expired, mode }) => {
      const kind = doc.editor || 'ppt';
      const isCurrent = !expired && P.doc?.docId === doc.docId;
      const isOpening = opening === doc.docId;
      const source = t.from(cleanSyncDeviceName(doc.device, t.otherComputer), relativeSyncPath(doc.folder));
      const sub = [source, doc.target, doc.updated ? new Date(doc.updated).toLocaleString(P.lang === 'zh' ? 'zh-CN' : 'en') : '', doc.stale ? t.shareStale : ''].filter(Boolean).join(' · ');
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
    open, close, isOpen, loadShared,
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

// Partner edits are saved by the source plugin. The source card mirrors them into the task.
(() => {
  const P = window.OfficePreview;
  const line = document.getElementById('saveTo');
  if (!P?.embed || !line) return;
  const bar = document.createElement('div');
  bar.className = 'office-collaboration';
  bar.hidden = true;
  line.after(bar);
  let current, timer, running, picker, shownDraft;
  const zh = () => P.lang === 'zh';
  const button = (text, run) => {
    const b = document.createElement('button');
    b.type = 'button'; b.textContent = text;
    b.onclick = async () => {
      b.disabled = true;
      try { await run(); } catch (e) { P.setStatus(e.message, true); }
      finally { b.disabled = false; }
    };
    return b;
  };
  function renderPanel(info) {
    const docId = info.docId;
    bar.hidden = false;
    bar.classList.remove('has-draft');
    if (info.saveTo.remote) {
      const draft = info.saveTo.draft;
      if (draft) {
        bar.classList.add('has-draft');
        const recover = async op => {
          if (current !== docId || shownDraft !== draft.opId) return;
          if (P.hooks.leave && !await P.hooks.leave()) return;
          await P.ask(op, { docId, opId: draft.opId });
          if (current === docId) await P.hooks.reload();
        };
        bar.append([zh() ? '未写回的本机草稿' : 'Unpublished local draft', draft.location, draft.preview].filter(Boolean).join(' · '));
        if (draft.retry) bar.append(button(zh() ? '按原版本重试' : 'Retry original save', () => recover('retry-draft')));
        bar.append(button(zh() ? '清除本机草稿' : 'Delete local draft', () => recover('discard-draft')));
      }
      const tag = document.createElement('span');
      tag.className = 'oc-tag';
      const dot = document.createElement('span');
      dot.className = 'oc-dot';
      dot.setAttribute('aria-hidden', 'true');
      tag.append(dot, zh() ? '伙伴自动保存' : 'Partner AutoSave');
      bar.append(tag,
        button(zh() ? '隐藏' : 'Hide', () => leave('hide')),
        button(zh() ? '停止协作' : 'Stop sharing', () => leave('stop')));
      async function leave(op) {
        if (P.hooks.leave && !await P.hooks.leave()) return;
        await P.ask(op, { docId });
        P.hooks.close?.(); P.clearDoc(); window.OfficeFileBrowser.open();
      }
      return;
    }
    const partnerBtn = button(zh() ? '交给伙伴修改' : 'Partner edit', async () => {
      const { devices } = await P.ask('peers');
      if (current !== docId) return;
      if (!devices.length) throw new Error(zh() ? '没有可用的同账号电脑。' : 'No available computers on this account.');
      picker?.remove();
      picker = document.createElement('select');
      picker.setAttribute('aria-label', zh() ? '改稿电脑' : 'Review computer');
      picker.add(new Option(zh() ? '本机任务' : 'Local task', ''));
      for (const d of devices) picker.add(new Option(d.deviceName + ' · ' + d.deviceId.slice(-6), d.deviceId));
      picker.onchange = () => P.setStatus(picker.value ? (zh() ? '选中内容，点击「AI 修改」并输入要求。' : 'Select content and click Ask AI.') : '');
      bar.append(picker);
      picker.focus();
    });
    partnerBtn.title = zh() ? '选择另一台同账号电脑协作修改此文件' : 'Choose a partner computer on this account to review edits';
    bar.append(partnerBtn);
  }
  async function poll() {
    clearTimeout(timer);
    const docId = current;
    if (!docId || P.embed.panel || running) return;
    running = true;
    try {
      if (document.hidden || P.embed.editing === false || document.body.classList.contains('browsing')) return;
      const { linked, published } = await P.ask('delivery-sync', { docId });
      if (current !== docId) return;
      if (!linked) current = null;
      if (published) P.setStatus(zh() ? '伙伴文档已同步到原件旁的编辑副本。' : 'Partner changes synced to the copy beside the original.');
    } catch (error) {
      if (current === docId) P.setStatus(error.message, true);
    } finally {
      running = false;
      if (current && !P.embed.panel) timer = setTimeout(poll, 2500);
    }
  }
  window.officeCollaboration = {
    partner: id => id === current ? picker?.value : undefined,
    show(info) {
      if (info?.docId === current && shownDraft === info?.saveTo?.draft?.opId) return;
      shownDraft = info?.saveTo?.draft?.opId;
      clearTimeout(timer); current = info?.docId; picker = null;
      bar.hidden = true; bar.classList.remove('has-draft'); bar.replaceChildren();
      if (!current || P.embed.task) return;
      if (P.embed.panel) renderPanel(info);
      else poll();
    },
  };
  window.addEventListener('pagehide', () => { clearTimeout(timer); current = null; });
})();



'use strict';
(() => {
// ---- ui/deck/text.js

// Presentation editor for .pptx, shared by the Office sidebar tab and the editor card. It plugs
// into task.js through OfficePreview.hooks and talks to main.js with the same ask() channel.
//
// - All slides in one scrolling column; images load as they come into view. The slide in the
//   middle of the view is the current slide (outlined), the one "Ask AI" works on.
// - Text boxes of the current slide are outlined on it; clicking one opens a small editor
//   for its text. Saving writes <name>.edited.pptx (the original is never changed).
// - "Ask AI to change this slide" pins the slide id and its version and adds the request to the
//   conversation; the panel below shows only requests and the AI's proposals (before / after,
//   apply, discard, conflicts). Applied changes can be undone.
//
// This file starts the editor (it needs the Office page, task.js) and holds its text in both
// languages. Part of the presentation editor: scripts/build.cjs joins ui/deck/*.js into one function, so
// these files share their variables.

const P = window.OfficePreview;
if (!P) return;
const { els, hooks } = P;

const TEXT = {
  en: {
    slideLabel: (n, title) => `${n}${title ? ` · ${title}` : ''}`,
    slideOf: (n, total) => `Slide ${n} / ${total}`,
    readOnly: 'Read-only',
    hidden: 'Hidden slide',
    roles: { title: 'Title', subtitle: 'Subtitle', body: 'Body', text: 'Text box', footer: 'Footer' },
    locked: { footer: 'Footer locked', special: 'Not editable' },
    fixedParas: 'Keep paragraph count (animated).',
    editTitle: (n, name) => `Slide ${n} · ${name}`,
    cardConflict: 'This text box changed elsewhere or your last save already took effect.',
    reloadFailed: 'Saved, but reload failed.',
    latest: 'Latest text in the file', yourDraft: 'Your draft', overwrite: 'Overwrite with my draft',
    unsaved: 'Unsaved changes', saveBeforeSwitch: 'Save your changes before switching slides?', discardDraft: 'Discard',
    save: 'Save', saving: 'Saving…', saved: (p) => `Saved to ${p}`, alreadySaved: 'All changes saved',
    fmtFont: 'Font family', fmtSize: 'Font size', fmtBold: 'Bold', fmtItalic: 'Italic', fmtUnderline: 'Underline',
    fmtGrow: 'Increase font size', fmtShrink: 'Decrease font size', fmtDefaultFont: 'Default',
    askAi: 'Ask AI', askTitle: (n) => `Slide ${n}`,
    askPlaceholder: 'Describe changes for this slide…',
    send: 'Send', cancel: 'Cancel', sending: 'Sending…',
    selected: 'Selected', clearSel: 'Clear selection',
    boxSel: (name) => name,
    chooseBox: 'Choose a text box',
    waiting: (n) => `Slide ${n}`, requestFor: (n) => `Slide ${n}`,
    waitingNote: 'Waiting…',
    waitingStale: 'Slide edited; proposal may conflict.',
    manualNote: 'Copied — paste in chat to send.',
    copyAgain: 'Copy', copied: 'Copied.', copyFailed: 'Copy from the box below.',
    stopWaiting: 'Cancel',
    proposalFor: (n) => `Proposal · Slide ${n}`,
    otherProposal: (n) => `Proposal on slide ${n}`,
    otherWaiting: (n) => `Working on slide ${n}`,
    goSlide: 'View',
    badgeProposal: 'Proposal', badgeWaiting: 'Waiting', badgeConflict: 'Conflict',
    prog: {
      sending: () => 'Sending…',
      sent: (t) => `Waiting · ${t}`,
      queued: (t) => `Queued · ${t}`,
      working: (t) => `Working · ${t}`,
      read: (t) => `Working · ${t}`,
      approval: () => 'Needs approval in chat',
      question: () => 'Needs reply in chat',
      ended: () => 'No proposal returned',
      failed: () => 'Failed without proposal',
      interrupted: () => 'Interrupted',
      withdrawn: () => 'Withdrawn',
      uncertain: () => 'Delivery unconfirmed. Check the original conversation before sending again.',
      manual: () => 'Paste in chat to send',
    },
    progLong: '· check chat',
    short: { sending: 'Sending', sent: 'Waiting', queued: 'Queued', working: 'Working', approval: 'Needs you', question: 'Needs you', ended: 'No proposal', withdrawn: 'Withdrawn', manual: 'Paste' },
    askAgain: 'Retry',
    elapsed: (s) => (s < 60 ? `${s}s` : s < 3600 ? `${Math.floor(s / 60)}m ${s % 60}s` : `${Math.floor(s / 3600)}h ${Math.floor((s % 3600) / 60)}m`),
    apply: 'Apply', discard: 'Discard', applying: 'Applying…',
    applied: (n) => `Applied to slide ${n}`, discarded: 'Discarded',
    conflict: 'Slide changed; regenerate on the latest version.',
    regenerate: 'Regenerate',
    afterLoading: 'Rendering preview…', afterFailed: 'Preview unavailable.',
    afterLabel: 'Preview',
    undo: 'Undo', undone: (n) => `Undid slide ${n}`,
    export: 'Download', exporting: (p) => `Preparing ${p}…`,
    exported: (name) => `Downloaded ${name}`,
    exportNoDownload: (p) => `Saved: ${p}`,
    conflictTitle: 'Slide changed',
    conflictBody: 'This slide changed elsewhere. Loaded the latest version.',
    ok: 'OK',
    changedOutside: 'Updated',
    slideFailed: 'Preview unavailable.',
    stripHidden: 'Hidden', stripBack: 'Previous slides', stripMore: 'Next slides', stripFailed: 'Unavailable', stripOpen: (n) => `Open slide ${n}`,
    menuAsk: 'Ask AI', menuEdit: 'Edit', close: 'Close', view: 'Open',
    chatPlaceholder: 'Describe changes…',
    followPlaceholder: 'Follow up…',
    states: { applied: 'Applied', discarded: 'Discarded', superseded: 'Followed up', undone: 'Undone', cancelled: 'Cancelled' },
  },
  zh: {
    slideLabel: (n, title) => `${n}${title ? ` · ${title}` : ''}`,
    slideOf: (n, total) => `第 ${n} / ${total} 页`,
    readOnly: '只读模式',
    hidden: '隐藏页',
    roles: { title: '标题', subtitle: '副标题', body: '正文', text: '文本框', footer: '页脚' },
    locked: { footer: '页脚不可编辑', special: '暂不支持编辑' },
    fixedParas: '含段落动画，请保持段落数不变。',
    editTitle: (n, name) => `第 ${n} 页 · ${name}`,
    cardConflict: '此文本框可能在别处被修改，也可能是刚才的保存已经生效。',
    reloadFailed: '已保存，重新载入失败。',
    latest: '文件中的最新文字', yourDraft: '我的草稿', overwrite: '用我的草稿覆盖',
    unsaved: '有未保存的修改', saveBeforeSwitch: '切换幻灯片前要保存修改吗？', discardDraft: '放弃',
    save: '保存', saving: '保存中…', saved: (p) => `已保存到 ${p}`, alreadySaved: '已是最新，无需保存',
    fmtFont: '字体', fmtSize: '字号', fmtBold: '加粗', fmtItalic: '斜体', fmtUnderline: '下划线',
    fmtGrow: '增大字号', fmtShrink: '减小字号', fmtDefaultFont: '默认字体',
    askAi: 'AI 修改', askTitle: (n) => `第 ${n} 页`,
    askPlaceholder: '说明如何修改本页…',
    send: '发送', cancel: '取消', sending: '发送中…',
    selected: '已选', clearSel: '清除选择',
    boxSel: (name) => name,
    chooseBox: '选择文本框',
    waiting: (n) => `第 ${n} 页`, requestFor: (n) => `第 ${n} 页`,
    waitingNote: '等待 AI…',
    waitingStale: '本页已改动，返回后可能冲突。',
    manualNote: '已复制指令，请粘贴到对话发送。',
    copyAgain: '复制', copied: '已复制', copyFailed: '请从下方复制。',
    stopWaiting: '取消',
    proposalFor: (n) => `修改建议 · 第 ${n} 页`,
    otherProposal: (n) => `第 ${n} 页有修改建议`,
    otherWaiting: (n) => `第 ${n} 页处理中`,
    goSlide: '查看',
    badgeProposal: '有建议', badgeWaiting: '处理中', badgeConflict: '有冲突',
    prog: {
      sending: () => '发送中…',
      sent: (t) => `等待 AI · ${t}`,
      queued: (t) => `排队中 · ${t}`,
      working: (t) => `处理中 · ${t}`,
      read: (t) => `处理中 · ${t}`,
      approval: () => '请在对话中确认',
      question: () => '请在对话中回复',
      ended: () => '未返回建议',
      failed: () => '出错，未返回建议',
      interrupted: () => '已中断',
      withdrawn: () => '已撤回',
      uncertain: () => '尚未确认送达，请在原对话核对，避免重复发送。',
      manual: () => '请粘贴到对话发送',
    },
    progLong: '· 去对话查看',
    short: { sending: '发送中', sent: '等待中', queued: '排队中', working: '处理中', approval: '待确认', question: '待回复', ended: '无建议', withdrawn: '已撤回', manual: '待粘贴' },
    askAgain: '重试',
    elapsed: (s) => (s < 60 ? `${s} 秒` : s < 3600 ? `${Math.floor(s / 60)} 分 ${s % 60} 秒` : `${Math.floor(s / 3600)} 小时 ${Math.floor((s % 3600) / 60)} 分`),
    apply: '应用', discard: '放弃', applying: '应用中…',
    applied: (n) => `已应用到第 ${n} 页`, discarded: '已放弃',
    conflict: '本页已更新，请重新生成。',
    regenerate: '重新生成',
    afterLoading: '渲染预览…', afterFailed: '预览不可用。',
    afterLabel: '效果预览',
    undo: '撤销', undone: (n) => `已撤销第 ${n} 页`,
    export: '下载', exporting: (p) => `准备 ${p}…`,
    exported: (name) => `已下载 ${name}`,
    exportNoDownload: (p) => `已保存：${p}`,
    conflictTitle: '本页已更新',
    conflictBody: '本页已被其他操作修改，已载入最新版本。',
    ok: '知道了',
    changedOutside: '已更新',
    slideFailed: '预览不可用。',
    stripHidden: '隐藏页', stripBack: '上一批', stripMore: '下一批', stripFailed: '不可用', stripOpen: (n) => `打开第 ${n} 页`,
    menuAsk: 'AI 修改', menuEdit: '编辑', close: '关闭', view: '查看',
    chatPlaceholder: '说明如何修改…',
    followPlaceholder: '继续追问…',
    states: { applied: '已应用', discarded: '已放弃', superseded: '已追问', undone: '已撤销', cancelled: '已取消' },
  },
};
let T = TEXT.en;
const syncLang = () => { T = TEXT[P.lang] || TEXT.en; };
const IS_MAC = /Mac|iPhone|iPad|iPod/i.test(navigator.platform || navigator.userAgent || '');
const MOD_KEY = IS_MAC ? '⌘' : 'Ctrl+';
const SAVE_SHORTCUT = IS_MAC ? '⌘S' : 'Ctrl+S';

// ---- ui/deck/state.js

// The editor's state, DOM helpers, dialogs, and the text and diff helpers.
// Part of the presentation editor: scripts/build.cjs joins ui/deck/*.js into one function, so
// these files share their variables.

// ------------------------------------------------------------------ state
let active = false;
let deck = null;          // deck-state result
// Files without a local task get no AI requests, except in the global Office panel (panelAi),
// where the plugin hands the file to a new task.
const deckAiOff = () => Boolean(deck && deck.remote && deck.panelAi !== true);
let currentId = null;     // slide in the middle of the view
const models = new Map(); // slideId -> deck-slide result (text boxes), for the current version
const images = new Map(); // slideId -> { version, src } | { version, failed }
const loading = new Map();
let selectedShape = null;
let selection = null;     // { shapeId, text } text the user selected while editing a box
let composer = null;      // { slideId, slideNumber, baseVersion, text, selection, replaces }
let fallback = null;      // { requestId, text, reason }
const afterImages = new Map(); // requestId -> { state, src }
let focusRequest = null;
let pollTimer = 0;
let observer = null;
let scrollRaf = 0;

const editor = document.getElementById('editor');
const slideIndEl = document.getElementById('slideInd');
const deckAskBtn = document.getElementById('deckAsk');
const thumbsEl = document.getElementById('thumbs');
const undoBtn = document.getElementById('undo');
const exportBtn = document.getElementById('export');
const modal = document.getElementById('modal');
const dialog = document.getElementById('dialog');
const list = document.createElement('div');
list.id = 'slides';
els.viewer.append(list);

const { h } = window.OfficeEditorKit;

const ICONS = {
  spark: '<svg class="spark-ico" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><path d="M12 3l1.9 5.1L19 10l-5.1 1.9L12 17l-1.9-5.1L5 10l5.1-1.9L12 3z"/><path d="M19 16l.9 2.1L22 19l-2.1.9L19 22l-.9-2.1L16 19l2.1-.9L19 16z"/></svg>',
  edit: '<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><path d="M12 20h9"/><path d="M16.5 3.5a2.1 2.1 0 0 1 3 3L7 19l-4 1 1-4Z"/></svg>',
  close: '<svg class="ico" viewBox="0 0 24 24" aria-hidden="true"><path d="M18 6L6 18M6 6l12 12"/></svg>',
  up: '<svg viewBox="0 0 24 24" aria-hidden="true"><path d="M12 19V5M6 11l6-6 6 6"/></svg>',
  btnSpark: '<svg class="btn-ico" viewBox="0 0 24 24" aria-hidden="true"><path d="M12 3l1.9 5.1L19 10l-5.1 1.9L12 17l-1.9-5.1L5 10l5.1-1.9L12 3z"/></svg>',
};
const iconEl = (name) => {
  const span = document.createElement('span');
  span.innerHTML = ICONS[name];
  return span.firstElementChild;
};
const autoGrow = (area, maxH) => {
  area.style.height = 'auto';
  area.style.height = `${Math.min(area.scrollHeight, maxH || 120)}px`;
};
const GENERIC_SHAPE_RE = /^(?:title|subtitle|content placeholder|text ?box|rectangle|rounded rectangle|oval|shape|object|placeholder|footer|slide number|date|freeform|标题|副标题|文本框|内容占位符|矩形|形状|对象|占位符|页脚|幻灯片编号|日期)\s*[\d_-]*$/i;
function shapeLabel(shape) {
  const role = T.roles[shape.role] || T.roles.text;
  const raw = (shape.name || '').trim();
  if (!raw || GENERIC_SHAPE_RE.test(raw) || raw.toLowerCase() === role.toLowerCase()) return role;
  return raw;
}

function status(text, error, action, ttlMs) {
  const ttl = ttlMs !== undefined ? ttlMs : (!error && text ? (action ? 8000 : 4000) : 0);
  P.setStatus(text, error, ttl);
  if (action) els.status.append(h('button', { type: 'button', onclick: action.run, text: action.label }));
}

function showDialog(nodes) {
  dialog.classList.remove('wide');
  dialog.replaceChildren(...nodes.filter((node) => node != null));
  modal.hidden = false;
}
function closeDialog() {
  if (shapeDraft && dialog.contains(shapeDraft.body)) {
    activeDeckFmt = null;
    shapeDraft = null;
  }
  modal.hidden = true;
  dialog.classList.remove('wide');
  dialog.replaceChildren();
}
function dialogAsk(title, body, buttons) {
  return new Promise((resolve) => {
    showDialog([
      h('p', { class: 't', text: title }),
      h('p', { text: body }),
      h('div', { class: 'actions' }, buttons.map((b) => h('button', {
        type: 'button', class: b.primary ? 'primary' : '', text: b.label, 'data-cancel': b.cancel ? '' : undefined,
        onclick: () => { closeDialog(); resolve(b.value); },
      }))),
    ]);
    const primary = dialog.querySelector('button.primary');
    if (primary) primary.focus();
  });
}
modal.addEventListener('keydown', (e) => { if (e.key === 'Escape') { const cancel = dialog.querySelector('[data-cancel]') || dialog.querySelector('.actions button:last-child'); if (cancel) cancel.click(); } });

// ------------------------------------------------------------------ text model helpers

const original = (shape) => shape.paragraphs.map((p) => p.text);
const same = (a, b) => a.length === b.length && a.every((x, i) => x === b[i]);

/** Paragraphs from a contenteditable body: block children are paragraphs, <br> inside is a line break. */
function readBody(body) {
  const paras = [];
  let currentText = null;
  const flushInline = () => { if (currentText !== null) { paras.push(currentText); currentText = null; } };
  const inlineText = (node) => {
    if (node.nodeType === 3) return node.nodeValue;
    if (node.nodeName === 'BR') return '\n';
    return Array.from(node.childNodes).map(inlineText).join('');
  };
  for (const node of Array.from(body.childNodes)) {
    if (node.nodeType === 1 && (node.nodeName === 'DIV' || node.nodeName === 'P')) {
      flushInline();
      let text = inlineText(node);
      if (text.endsWith('\n')) text = text.slice(0, -1); // trailing <br> placeholder
      paras.push(text);
    } else {
      currentText = (currentText || '') + inlineText(node);
    }
  }
  flushInline();
  return paras.length ? paras : [''];
}

function fillBody(body, paragraphs, levels) {
  body.replaceChildren(...paragraphs.map((text, i) => {
    const div = document.createElement('div');
    const lines = text.split('\n');
    lines.forEach((line, k) => { if (k) div.append(document.createElement('br')); if (line) div.append(document.createTextNode(line)); });
    if (!text || text.endsWith('\n')) div.append(document.createElement('br'));
    const level = levels && levels[i];
    if (level) div.style.paddingLeft = `${Math.min(level, 8) * 14}px`;
    return div;
  }));
}

// ------------------------------------------------------------------ token diff
const diffTokens = (a, b) => window.OfficeEditorKit.diffTokens(a, b, 400000);
/** Pair before/after paragraphs like the writer does: equal ones anchor, the rest pair in order. */
function pairParagraphs(before, after) {
  const n = before.length; const m = after.length;
  const dp = Array.from({ length: n + 1 }, () => new Array(m + 1).fill(0));
  for (let i = n - 1; i >= 0; i--) for (let j = m - 1; j >= 0; j--) dp[i][j] = before[i] === after[j] ? dp[i + 1][j + 1] + 1 : Math.max(dp[i + 1][j], dp[i][j + 1]);
  const anchors = []; let i = 0; let j = 0;
  while (i < n && j < m) { if (before[i] === after[j]) { anchors.push([i, j]); i++; j++; } else if (dp[i + 1][j] >= dp[i][j + 1]) i++; else j++; }
  anchors.push([n, m]);
  const rows = []; let oi = 0; let nj = 0;
  for (const [ai, aj] of anchors) {
    const olds = before.slice(oi, ai); const news = after.slice(nj, aj);
    for (let q = 0; q < Math.max(olds.length, news.length); q++) {
      if (q < olds.length && q < news.length) rows.push({ kind: 'mod', a: olds[q], b: news[q] });
      else if (q < olds.length) rows.push({ kind: 'del', a: olds[q] });
      else rows.push({ kind: 'add', b: news[q] });
    }
    if (ai < n) rows.push({ kind: 'eq', a: before[ai] });
    oi = ai + 1; nj = aj + 1;
  }
  return rows;
}
function diffLine(row) {
  const line = h('div', { class: `dline${row.kind === 'del' ? ' gone' : ''}` });
  if (row.kind === 'eq') line.append(row.a);
  else if (row.kind === 'del') line.append(h('del', { text: row.a || ' ' }));
  else if (row.kind === 'add') line.append(h('ins', { text: row.b || ' ' }));
  else {
    const parts = diffTokens(row.a, row.b);
    const kept = parts.filter(([kind]) => kind === 'eq').reduce((n, [, text]) => n + text.trim().length, 0);
    // Mostly rewritten: old line, then new line, reads better than interleaved fragments.
    if (kept < 0.4 * Math.max(row.a.trim().length, row.b.trim().length)) {
      const box = h('div', {});
      box.append(h('div', { class: 'dline gone' }, h('del', { text: row.a })), h('div', { class: 'dline' }, h('ins', { text: row.b })));
      return box;
    }
    for (const [kind, text] of parts) line.append(kind === 'eq' ? text : h(kind, { text }));
  }
  return line;
}

// ---- ui/deck/slides.js

// Loading the deck, the column of slides, the card's slide strip, request progress labels and the
// text boxes drawn on a slide. Part of the presentation editor: scripts/build.cjs joins ui/deck/*.js into one function, so
// these files share their variables.

// ------------------------------------------------------------------ loading

const deckId = () => (deck && deck.docId) || (P.doc && P.doc.docId);
const slideMeta = (id) => (deck ? deck.slides.find((s) => s.slideId === id) : null);
const current = () => slideMeta(currentId);

async function loadState() {
  const valid = P.guardEdit();
  const next = await P.ask('deck-state', { docId: deckId() });
  if (!valid() || (!active && P.embed?.standalone)) return null;
  deck = next;
  // Text models and images of slides whose version changed are stale.
  for (const [id, model] of models) { const meta = slideMeta(id); if (!meta || meta.version !== model.version) models.delete(id); }
  window.dispatchEvent(new Event('office-deck-changed'));
  if (active) chrome();
  return deck;
}

async function openDeck(summary, opts) {
  syncLang();
  const switching = !deck || deck.docId !== summary.docId;
  active = true;
  document.body.classList.add('deck');
  editor.hidden = false;
  thumbsEl.hidden = true;
  undoBtn.hidden = false;
  exportBtn.hidden = Boolean(deck?.remote) || Boolean(P.embed?.hideExport);
  if (switching) {
    deck = { docId: summary.docId, slides: [], requests: [] };
    currentId = null; models.clear(); images.clear(); loading.clear();
    selection = null; selectedShape = null; composer = null; fallback = null;
    list.replaceChildren();
    delete list.dataset.ids; // the same deck opened again must rebuild its slides
    clearStrip();
    // Name the deck in the header now; the first slide picture can take a while to render.
    if (!P.embed || P.embed.kind !== 'card-preview') {
      P.setDoc({ docId: summary.docId, name: summary.name, path: summary.path, kind: summary.kind, pageCount: summary.pageCount || 0, page: 1, labels: null });
    }
  }
  try {
    if (!await loadState()) return;
  } catch (error) {
    status(error.message || P.t.failed, true);
    return;
  }
  exportBtn.hidden = Boolean(deck.remote) || Boolean(P.embed?.hideExport);
  renderList();
  const target = (P.embed?.standalone && !slideMeta(opts?.slideId) ? null : opts?.slideId) || (!switching && currentId) || deck.lastSlideId || (deck.slides[0] && deck.slides[0].slideId);
  // Sent here from the card's strip while this deck is open: glide to the slide.
  setCurrent(target, { scroll: true, smooth: !switching && Boolean(opts && opts.slideId) });
  revealInStrip(target);
  schedulePoll();
}

function closeDeck() {
  if (!active) return;
  active = false;
  if (P.embed?.standalone) { els.viewer.inert = editor.inert = false; closeDialog(); afterImages.clear(); }
  deck = null; currentId = null; composer = null; fallback = null;
  models.clear(); images.clear(); loading.clear();
  P.setSaveLine(null);
  document.body.classList.remove('deck');
  if (slideIndEl) { slideIndEl.hidden = true; slideIndEl.textContent = ''; }
  if (deckAskBtn) deckAskBtn.hidden = true;
  editor.replaceChildren();
  editor.hidden = true;
  undoBtn.hidden = true;
  exportBtn.hidden = true;
  list.replaceChildren();
  delete list.dataset.ids;
  clearStrip();
  if (observer) observer.disconnect();
  clearTimeout(pollTimer);
}

/** The text boxes of one slide (cached per version). */
async function modelOf(slideId, remember) {
  const meta = slideMeta(slideId);
  const cached = models.get(slideId);
  if (cached && meta && cached.version === meta.version && !remember) return cached;
  const valid = P.guardEdit();
  const model = await P.ask('deck-slide', { docId: deckId(), slideId, remember: Boolean(remember) });
  if (!valid()) return null;
  models.set(slideId, model);
  if (meta) Object.assign(meta, { version: model.version, title: model.title });
  return model;
}

/** The picture of one slide, loaded once per version, when it scrolls into view. */
async function loadImage(slideId) {
  const meta = slideMeta(slideId);
  if (!meta || !meta.page || loading.has(slideId)) return;
  const have = images.get(slideId);
  if (have && have.version === meta.version) return;
  const valid = P.guardEdit();
  loading.set(slideId, valid);
  const docId = deckId();
  try {
    const { data, src } = await P.retryPreview(async () => {
      const data = await P.ask('page', { docId, page: meta.page });
      return { data, src: active && deckId() === docId ? await P.imageSrc(data.image) : null };
    });
    if (!active || !valid() || deckId() !== docId) return;
    images.set(slideId, { version: meta.version, src });
    P.setDoc({ docId: data.docId, name: data.name, path: data.path, kind: data.kind, family: data.family, pageCount: data.pageCount, page: data.page, labels: null, modifiedAt: data.modifiedAt, renderer: data.renderer || null });
  } catch (error) {
    if (!active || !valid() || deckId() !== docId) return;
    images.set(slideId, { version: meta.version, failed: true, message: (error && error.message) || '' });
  } finally {
    if (loading.get(slideId) === valid) {
      loading.delete(slideId);
      if (!valid() && P.embed?.editing && active) loadImage(slideId);
    }
  }
  renderSlide(slideId);
}

async function reload() {
  if (!active) return;
  if (P.embed?.standalone && els.viewer.inert) return reloadSavedSlide();
  const valid = P.guardEdit(true);
  await loadState().catch(() => {});
  if (!valid()) return;
  // A failed preview is not a cache hit after reconnecting. Re-observe just
  // these slides so a refresh retries visible pages without fetching the whole deck.
  for (const [id, image] of images) {
    if (!image.failed) continue;
    images.delete(id);
    const row = list.querySelector(`.slide[data-id="${CSS.escape(id)}"]`);
    if (row && observer) {
      observer.unobserve(row);
      observer.observe(row);
    }
  }
  if (currentId && !slideMeta(currentId)) currentId = null;
  renderList();
  setCurrent(currentId || deck.lastSlideId || (deck.slides[0] && deck.slides[0].slideId), {});
}

// ------------------------------------------------------------------ the slide column

function renderList() {
  if (!active || !deck) return;
  const ids = deck.slides.map((s) => s.slideId).join(',');
  if (list.dataset.ids !== ids) {
    list.dataset.ids = ids;
    pop = null;
    const ratio = deck.size && deck.size.width && deck.size.height ? `${deck.size.width} / ${deck.size.height}` : '16 / 9';
    list.style.setProperty('--slide-ratio', ratio);
    list.replaceChildren(...deck.slides.map((s) => h('section', { class: 'slide', 'data-id': s.slideId, onclick: (e) => { if (!e.target.closest('.box,button')) setCurrent(s.slideId, {}); } },
      h('div', { class: 'sframe' }, h('img', { alt: '', hidden: true }), h('div', { class: 'sboxes' }), h('div', { class: 'snote' }), h('div', { class: 'sbadge' }), h('div', { class: 'spop' })))));
    if (observer) observer.disconnect();
    observer = new IntersectionObserver((entries) => {
      for (const entry of entries) if (entry.isIntersecting) loadImage(entry.target.dataset.id);
    }, { root: document.body.classList.contains('inline') ? null : els.viewer, rootMargin: '400px 0px' });
    for (const el of list.children) observer.observe(el);
  }
  for (const s of deck.slides) renderSlide(s.slideId);
  renderStrip();
}

// ------------------------------------------------------------------ the card's slide strip
// In the card's compact view the deck is a sideways row of small slides, each about a quarter
// of the card's width. With more slides than fit, the row scrolls, and the slides near an edge
// with more beyond it recede: smaller, fainter and tucked under their neighbours, so the deck
// trails off instead of being cut. Clicking a slide shows it in the right sidebar.
const smalls = new Map(); // slideId -> { version, src } | { version, failed }
const wanted = new Set(); // slides that came near the visible part of the row
let smallsLoading = false;
let thumbnailGeneration = 0;
let stripObserver = null;
let stripRaf = 0;
const row = h('div', { class: 'srow' });
const navButton = (dir) => {
  const b = h('button', { type: 'button', class: `snav ${dir < 0 ? 'prev' : 'next'}`, tabindex: '-1',
    onclick: () => row.scrollBy({ left: dir * Math.max(row.clientWidth * 0.75, 120), behavior: 'smooth' }) });
  b.innerHTML = `<svg class="ico" viewBox="0 0 24 24" aria-hidden="true"><path d="${dir < 0 ? 'M15 6l-6 6 6 6' : 'M9 6l6 6-6 6'}"/></svg>`;
  return b;
};
const navPrev = navButton(-1);
const navNext = navButton(1);
const strip = P.embed && P.embed.kind === 'card' ? h('div', { id: 'strip', class: 'slide-strip' }, row, navPrev, navNext) : null;
if (strip) {
  els.viewer.prepend(strip);
  row.addEventListener('scroll', () => { if (!stripRaf) stripRaf = requestAnimationFrame(() => { stripRaf = 0; shapeStrip(); }); }, { passive: true });
  new ResizeObserver(() => shapeStrip()).observe(row);
}

function renderStrip() {
  if (!strip || P.embed?.standalone || !active || !deck || !document.body.classList.contains('inline')) return;
  syncLang();
  navPrev.setAttribute('aria-label', T.stripBack);
  navNext.setAttribute('aria-label', T.stripMore);
  const ids = deck.slides.map((s) => s.slideId).join(',');
  if (row.dataset.ids !== ids) {
    row.dataset.ids = ids;
    row.replaceChildren(...deck.slides.map((s) => h('button', { type: 'button', class: 'sslot', 'data-id': s.slideId, onclick: () => openFromStrip(s.slideId) },
      h('span', { class: 'st' },
        h('img', { alt: '', hidden: true, draggable: 'false' }),
        h('span', { class: 'stnote' }),
        h('span', { class: 'stnum', text: String(s.number) }),
        h('span', { class: 'stdot' })))));
    if (stripObserver) stripObserver.disconnect();
    stripObserver = new IntersectionObserver((entries) => {
      let added = false;
      for (const e of entries) if (e.isIntersecting && !wanted.has(e.target.dataset.id)) { wanted.add(e.target.dataset.id); added = true; }
      if (added) loadSmalls();
    }, { root: row, rootMargin: '0px 60%' });
    for (const el of row.children) stripObserver.observe(el);
  }
  strip.style.setProperty('--slide-ratio', deck.size && deck.size.width && deck.size.height ? `${deck.size.width} / ${deck.size.height}` : '16 / 9');
  for (const slot of row.children) {
    const meta = slideMeta(slot.dataset.id);
    if (!meta) continue;
    const small = smalls.get(meta.slideId);
    const st = slot.firstChild;
    const img = st.querySelector('img');
    const note = st.querySelector('.stnote');
    slot.classList.toggle('current', meta.slideId === currentId);
    slot.title = T.slideLabel(meta.number, meta.title);
    slot.setAttribute('aria-label', T.stripOpen(meta.number));
    st.classList.toggle('off', !meta.page);
    st.classList.toggle('loading', Boolean(meta.page && !(small && (small.src || small.failed))));
    if (!meta.page) { img.hidden = true; note.textContent = T.stripHidden; }
    else if (small && small.src) { if (img.getAttribute('src') !== small.src) img.src = small.src; img.hidden = false; note.textContent = ''; }
    else { img.hidden = true; note.textContent = small && small.failed ? T.stripFailed : ''; }
    st.querySelector('.stnum').textContent = String(meta.number);
    const reqs = deck.requests.filter((r) => r.slideId === meta.slideId);
    const state = !reqs.length ? '' : reqs.some((r) => r.conflict || (!r.proposal && stuck(phaseOf(r)))) ? 'bad' : reqs.some((r) => r.proposal) ? 'ok' : 'wait';
    st.querySelector('.stdot').className = `stdot ${state}`.trim();
  }
  shapeStrip();
  loadSmalls();
}

/** Small pictures for the slides near the visible part of the row, a few at a time. */
async function loadSmalls() {
  if (!strip || smallsLoading || !active || !deck || !document.body.classList.contains('inline')) return;
  const fresh = (s) => { const x = smalls.get(s.slideId); return x && x.version === s.version; };
  const need = deck.slides.filter((s) => s.page && wanted.has(s.slideId) && !fresh(s));
  if (!need.length) return;
  const run = [need[0]];
  for (const s of need.slice(1)) { if (s.page !== run[run.length - 1].page + 1 || run.length >= 8) break; run.push(s); }
  const byPage = new Map(run.map((s) => [s.page, { slideId: s.slideId, version: s.version }]));
  const docId = deckId();
  const generation = thumbnailGeneration;
  let got = 0;
  smallsLoading = true;
  try {
    const out = await P.ask('deck-thumbs', { docId, from: run[0].page, count: run.length });
    for (const image of generation === thumbnailGeneration && deckId() === docId ? out.images || [] : []) {
      const at = byPage.get(image.page);
      if (!at) continue;
      let next = image;
      const src = await P.retryPreview(async () => {
        const current = next || (await P.ask('deck-thumbs', { docId, from: image.page, count: 1 })).images?.[0];
        next = null;
        return current ? P.imageSrc(current) : null;
      }).catch(() => null);
      if (generation !== thumbnailGeneration || deckId() !== docId) break;
      if (src) { smalls.set(at.slideId, { version: at.version, src }); got++; }
    }
  } catch { /* marked below */ } finally {
    smallsLoading = false;
  }
  if (!active || deckId() !== docId) return;
  if (!got && generation === thumbnailGeneration) for (const s of run) smalls.set(s.slideId, { version: s.version, failed: true });
  renderStrip();
}

/** Slides near an edge with more beyond it shrink, fade and slip under their neighbours. */
function shapeStrip() {
  if (strip) window.OfficeEditorKit.shapeStrip(strip, row);
}

/** Scroll the row so a slide sits in its middle. */
function revealInStrip(slideId) {
  if (!strip || !slideId) return;
  const slot = row.querySelector(`.sslot[data-id="${CSS.escape(slideId)}"]`);
  if (!slot || !row.clientWidth) return;
  row.scrollLeft = slot.offsetLeft + slot.offsetWidth / 2 - row.clientWidth / 2;
  shapeStrip();
}

function clearStrip() {
  if (!strip) return;
  smalls.clear(); wanted.clear();
  row.replaceChildren(); row.dataset.ids = '';
}

/** A slide clicked in the strip: the right sidebar opens the deck there (an open one scrolls to it). */
function openFromStrip(slideId) {
  setCurrent(slideId, {});
  if (P.embed && P.embed.openAt) P.embed.openAt(slideId);
}

function badgeFor(slideId) {
  const reqs = deck.requests.filter((r) => r.slideId === slideId);
  if (!reqs.length) return null;
  if (reqs.some((r) => r.conflict)) return h('span', { class: 'pill bad', text: T.badgeConflict });
  if (reqs.some((r) => r.proposal)) return h('span', { class: 'pill ok', text: T.badgeProposal });
  return statusPill(reqs[reqs.length - 1]);
}

// ------------------------------------------------------------------ where a waiting request is

const phaseOf = (r) => {
  const p = r.progress;
  if (!p) return null;
  if (p.phase === 'ended') return p.outcome === 'failed' ? 'failed' : (p.outcome === 'interrupted' || p.outcome === 'cancelled') ? 'interrupted' : 'ended';
  return p.phase;
};
const stuck = (phase) => ['ended', 'failed', 'interrupted', 'withdrawn'].includes(phase);

/** One line saying where the request is, with the time it has been waiting or worked on. */
function progressText(r) {
  const phase = phaseOf(r);
  if (!phase || !T.prog[phase]) return T.waitingNote;
  const key = phase === 'working' && r.progress.read ? 'read' : phase;
  const seconds = r.progress.since ? Math.max(0, Math.round((Date.now() - r.progress.since) / 1000)) : 0;
  const text = T.prog[key](T.elapsed(seconds));
  return ['sent', 'queued', 'working'].includes(phase) && seconds > 600 ? `${text} ${T.progLong}` : text;
}

function statusPill(r) {
  const phase = phaseOf(r);
  const text = (phase && T.short[phase === 'failed' || phase === 'interrupted' ? 'ended' : phase]) || T.badgeWaiting;
  return h('span', { class: `pill ${stuck(phase) ? 'bad' : 'wait'}`, text });
}

function refreshProgressLabels() {
  for (const el of document.querySelectorAll('[data-progress]')) {
    const request = deck.requests.find((item) => item.requestId === el.dataset.progress);
    if (request) el.textContent = progressText(request);
  }
}

function renderSlide(slideId) {
  const el = list.querySelector(`.slide[data-id="${CSS.escape(slideId)}"]`);
  const meta = slideMeta(slideId);
  if (!el || !meta) return;
  const isCurrent = slideId === currentId;
  el.classList.toggle('current', isCurrent);
  // No number or title above the slide; only a request on it shows, as a tag in its corner.
  const badge = badgeFor(slideId);
  el.querySelector('.sbadge').replaceChildren(...(badge ? [badge] : []));
  el.setAttribute('aria-label', T.slideLabel(meta.number, meta.title));
  const img = el.querySelector('img');
  const note = el.querySelector('.snote');
  const image = images.get(slideId);
  const frame = el.querySelector('.sframe');
  frame.classList.toggle('hiddenSlide', !meta.page);
  const isLoading = Boolean(meta.page && (!image || (!image.src && !image.failed)));
  frame.classList.toggle('loading', isLoading);
  if (!meta.page) {
    img.hidden = true;
    note.textContent = T.hidden;
  } else if (image && image.src) {
    if (img.getAttribute('src') !== image.src) img.src = image.src;
    img.hidden = false;
    img.alt = T.slideLabel(meta.number, meta.title);
    note.textContent = '';
  } else {
    img.hidden = true;
    note.textContent = image && image.failed ? (image.message || T.slideFailed) : '';
  }
  if (image && image.version !== meta.version) loadImage(slideId);
  renderBoxes(el, slideId);
}

function renderBoxes(el, slideId) {
  const layer = el.querySelector('.sboxes');
  const meta = slideMeta(slideId);
  const model = models.get(slideId);
  layer.replaceChildren();
  if (slideId !== currentId || !model) return;
  const proposed = new Set();
  for (const r of deck.requests) if (r.slideId === slideId && r.proposal) for (const c of r.proposal.changes) proposed.add(c.shapeId);
  if (!meta.page) {
    // Hidden slides have no picture: offer their text boxes as buttons.
    layer.classList.add('chips');
    for (const shape of model.shapes) {
      if (!hasText(shape)) continue;
      layer.append(h('button', { type: 'button', class: 'small', text: shapeText(shape, 24) || shape.name, onclick: () => openPop(slideId, shape.id, 'menu') }));
    }
    return;
  }
  layer.classList.remove('chips');
  const shapes = model.shapes.filter((x) => x.box && hasText(x));
  for (const shape of shapes) {
    const b = shape.box;
    const label = shapeLabel(shape);
    const box = h('button', {
      type: 'button', class: `box${shape.editable ? '' : ' locked'}${selectedShape === shape.id ? ' selected' : ''}${proposed.has(shape.id) ? ' changed' : ''}`,
      title: shapeText(shape, 80) || label, 'aria-label': label, 'data-shape-id': shape.id,
      onclick: (event) => {
        event.stopPropagation();
        if (event.detail > 0) {
          const frame = layer.getBoundingClientRect();
          const point = { x: (event.clientX - frame.left) / frame.width, y: (event.clientY - frame.top) / frame.height };
          const hits = shapes.filter((candidate) => candidate.editable && hitsTextBox(candidate, point)).reverse();
          if (hits.length > 1) { pickTextBox(slideId, hits, point); return; }
          if (hits.length === 1) { openTextBox(slideId, hits[0]); return; }
        }
        openTextBox(slideId, shape);
      },
      oncontextmenu: (event) => { event.preventDefault(); if (!deck.readOnly) openPop(slideId, shape.id, 'menu'); },
    });
    box.style.left = `${b.x * 100}%`; box.style.top = `${b.y * 100}%`; box.style.width = `${b.w * 100}%`; box.style.height = `${b.h * 100}%`;
    if (shape.quad) drawTransformedBox(box, shape);
    layer.append(box);
  }
}

function hitsTextBox({ box, quad }, { x, y }) {
  const epsilon = 1e-6;
  if (x < box.x - epsilon || x > box.x + box.w + epsilon || y < box.y - epsilon || y > box.y + box.h + epsilon) return false;
  if (!quad) return true;
  const sides = quad.map(([ax, ay], i) => {
    const [bx, by] = quad[(i + 1) % quad.length];
    return (bx - ax) * (y - ay) - (by - ay) * (x - ax);
  });
  return sides.every((side) => side >= -epsilon) || sides.every((side) => side <= epsilon);
}

function drawTransformedBox(button, { box, quad }) {
  const points = quad.map(([x, y]) => [(x - box.x) / box.w * 100, (y - box.y) / box.h * 100]);
  button.classList.add('box-transformed');
  button.style.clipPath = `polygon(${points.map(([x, y]) => `${x}% ${y}%`).join(',')})`;
  const ns = 'http://www.w3.org/2000/svg';
  const svg = document.createElementNS(ns, 'svg');
  svg.setAttribute('viewBox', '0 0 100 100');
  svg.setAttribute('preserveAspectRatio', 'none');
  svg.setAttribute('aria-hidden', 'true');
  const polygon = document.createElementNS(ns, 'polygon');
  polygon.setAttribute('points', points.map((point) => point.join(',')).join(' '));
  polygon.setAttribute('vector-effect', 'non-scaling-stroke');
  svg.append(polygon);
  button.append(svg);
}

// ---- ui/deck/element-chat.js

// The menu and conversation of one text box, the current slide and scrolling.
// Part of the presentation editor: scripts/build.cjs joins ui/deck/*.js into one function, so
// these files share their variables.

// ------------------------------------------------------------------ element menu and chat
// A point can hit several text boxes. The picker lists them in front-to-back order.
// "Ask for a change" opens a chat anchored to the element: what was asked about it, the AI's
// proposals (apply / discard), and a box for the next request. Follow-ups continue the thread.

const hasText = (shape) => shape.paragraphs.some((p) => p.text.trim());
const shapeText = (shape, n) => {
  const text = shape.paragraphs.map((p) => p.text).join(' ').replace(/\s+/g, ' ').trim();
  return text.length > n ? `${text.slice(0, n)}…` : text;
};
let pop = null; // { slideId, mode, shapeId?, draft?, shapeIds?, point? }

function closePop() {
  if (!pop) return;
  const el = list.querySelector(`.slide[data-id="${CSS.escape(pop.slideId)}"] .spop`);
  if (el) el.replaceChildren();
  pop = null;
  selectedShape = null;
  if (currentId) renderSlide(currentId);
}

async function openPop(slideId, shapeId, mode) {
  if (slideId !== currentId) await setCurrent(slideId, {});
  if (pop && (pop.slideId !== slideId)) closePop();
  pop = { slideId, shapeId, mode, draft: pop && pop.shapeId === shapeId ? pop.draft : '' };
  selectedShape = shapeId;
  selection = null;
  renderSlide(slideId);
  renderPop();
  if (mode === 'chat') {
    const area = list.querySelector('.elchat textarea');
    if (area) area.focus();
  }
}

function openTextBox(slideId, shape) {
  if (deck.readOnly) { closePop(); status(T.readOnly); return; }
  if (!shape.editable) { openPop(slideId, shape.id, 'menu'); return; }
  closePop();
  editShape(shape.id);
}

function pickTextBox(slideId, shapes, point) {
  closePop();
  pop = { slideId, mode: 'pick', shapeIds: shapes.map((shape) => shape.id), point };
  renderPop();
}

function renderPicker(layer, model) {
  const { slideId, shapeIds, point } = pop;
  const shapes = shapeIds.map((id) => model.shapes.find((shape) => shape.id === id)).filter((shape) => shape?.editable);
  if (shapes.length < 2) { closePop(); return; }
  const menu = h('div', { class: 'elmenu box-picker', role: 'group', 'aria-label': T.chooseBox },
    h('b', { class: 'pick-title', text: T.chooseBox }),
    shapes.map((shape) => {
      const name = shapeLabel(shape);
      const text = shapeText(shape, 60);
      return h('button', { type: 'button', class: 'mi', title: `${name} · ${text}`, 'data-shape-id': shape.id,
        onclick: () => openTextBox(slideId, shape),
      }, h('span', {}, h('b', { text: name }), h('small', { text })));
    }));
  menu.addEventListener('keydown', (e) => {
    if (e.key !== 'Escape') return;
    e.preventDefault();
    closePop();
    list.querySelector(`.slide.current .box[data-shape-id="${CSS.escape(shapeIds[0])}"]`)?.focus();
  });
  layer.replaceChildren(menu);
  const view = els.viewer.getBoundingClientRect();
  const frame = layer.getBoundingClientRect();
  menu.style.maxWidth = `${Math.max(0, view.width - 8)}px`;
  menu.style.maxHeight = `${Math.max(0, Math.min(240, view.height - 8))}px`;
  const x = frame.left + frame.width * point.x;
  const y = frame.top + frame.height * point.y;
  const left = Math.max(view.left + 4, Math.min(x, view.right - menu.offsetWidth - 4));
  const top = y + 6 + menu.offsetHeight <= view.bottom - 4 ? y + 6 : y - 6 - menu.offsetHeight;
  menu.style.left = `${left - frame.left}px`;
  menu.style.top = `${Math.max(view.top + 4, top) - frame.top}px`;
  menu.querySelector('button')?.focus({ preventScroll: true });
}

/** Requests about one element, oldest first: closed ones as history, open ones as cards. */
function elementThread(slideId, shapeId) {
  const mine = (r) => r.slideId === slideId && r.selection && r.selection.shapeId === shapeId;
  const closed = (deck.history || []).filter(mine).map((r) => ({ closed: true, r }));
  const open = deck.requests.filter(mine).map((r) => ({ closed: false, r }));
  return [...closed, ...open].sort((a, b) => a.r.createdAt - b.r.createdAt);
}

function renderThread(box, slideId, shapeId) {
  const items = elementThread(slideId, shapeId);
  const nodes = [];
  for (const { closed, r } of items) {
    if (closed) {
      nodes.push(h('div', { class: 'bubble user' }, h('span', { text: r.instruction || '' }), h('span', { class: 'pill', text: T.states[r.status] || r.status })));
      if (r.summary) nodes.push(h('div', { class: 'bubble ai', text: r.summary }));
    } else {
      nodes.push(h('div', { class: 'bubble user', text: r.instruction || '' }));
      nodes.push(r.proposal ? renderProposal(r, true) : renderWaiting(r, true));
    }
  }
  box.replaceChildren(...nodes);
}

function clampPop(el, slideEl) {
  requestAnimationFrame(() => {
    const sr = slideEl.getBoundingClientRect();
    const er = el.getBoundingClientRect();
    let dx = 0;
    if (er.right > sr.right - 4) dx -= er.right - (sr.right - 4);
    if (er.left + dx < sr.left + 4) dx += (sr.left + 4) - (er.left + dx);
    if (dx) el.style.left = dx < 0 ? `calc(${el.style.left} - ${Math.round(-dx)}px)` : `calc(${el.style.left} + ${Math.round(dx)}px)`;
    if (!document.body.classList.contains('inline')) {
      const vr = els.viewer.getBoundingClientRect();
      if (er.bottom > vr.bottom - 4 && er.top - er.height > vr.top + 4 && el.style.top) {
        const overflow = Math.round(er.bottom - (vr.bottom - 4));
        el.style.top = `calc(${el.style.top} - ${overflow}px)`;
      }
    }
  });
}

function renderPop() {
  if (!pop || !active) return;
  const slideEl = list.querySelector(`.slide[data-id="${CSS.escape(pop.slideId)}"]`);
  const model = models.get(pop.slideId);
  const shape = model && model.shapes.find((x) => x.id === pop.shapeId);
  const layer = slideEl && slideEl.querySelector('.spop');
  if (!layer) { closePop(); return; }
  if (!model) {
    // The slide changed (for example a proposal was applied): keep the chat, reload its text.
    const want = pop;
    modelOf(pop.slideId, false).then(() => { if (pop === want) renderPop(); }).catch(() => {});
    return;
  }
  if (pop.mode === 'pick') { renderPicker(layer, model); return; }
  if (!shape) { closePop(); return; }
  const b = shape.box || { x: 0, y: 0, w: 1, h: 0 };
  const below = pop.mode === 'chat' || b.y + b.h < 0.62;
  const place = (el) => {
    el.style.left = `${Math.min(Math.max(b.x, 0), 0.96) * 100}%`;
    if (below) { el.style.top = `calc(${(b.y + b.h) * 100}% + 6px)`; el.style.bottom = ''; }
    else { el.style.bottom = `calc(${(1 - b.y) * 100}% + 6px)`; el.style.top = ''; }
  };
  if (pop.mode === 'menu') {
    const items = [];
    if (!deck.readOnly && !deckAiOff()) items.push(h('button', { type: 'button', class: 'mi', onclick: () => openPop(pop.slideId, pop.shapeId, 'chat') }, iconEl('spark'), T.menuAsk));
    if (shape.editable && !deck.readOnly) items.push(h('button', { type: 'button', class: 'mi secondary', onclick: () => { const id = pop.shapeId; closePop(); editShape(id); } }, iconEl('edit'), T.menuEdit));
    if (!shape.editable) items.push(h('div', { class: 'scope', text: T.locked[shape.reason] || T.locked.special }));
    const menu = h('div', { class: 'elmenu', role: 'menu' }, ...items);
    place(menu);
    layer.replaceChildren(menu);
    clampPop(menu, slideEl);
    return;
  }
  const existing = layer.querySelector('.elchat');
  if (existing && existing.dataset.shape === pop.shapeId) {
    renderThread(existing.querySelector('.elthread'), pop.slideId, pop.shapeId);
    existing.querySelector('.elquote').textContent = shapeText(shape, 140);
    return;
  }
  const thread = h('div', { class: 'elthread' });
  renderThread(thread, pop.slideId, pop.shapeId);
  const area = h('textarea', { rows: '1', placeholder: elementThread(pop.slideId, pop.shapeId).length ? T.followPlaceholder : T.chatPlaceholder });
  area.value = pop.draft || '';
  const send = h('button', { type: 'button', class: 'primary send-btn', title: T.send, 'aria-label': T.send, disabled: !area.value.trim() }, iconEl('up'));
  area.addEventListener('input', () => { pop.draft = area.value; send.disabled = !area.value.trim(); autoGrow(area, 120); });
  area.addEventListener('keydown', (e) => {
    if (e.key === 'Enter' && !e.shiftKey && !e.isComposing) { e.preventDefault(); if (!send.disabled) send.click(); }
    if (e.key === 'Escape') { e.preventDefault(); closePop(); }
  });
  send.addEventListener('click', () => sendElement(area, send));
  const name = shapeLabel(shape);
  const chat = h('div', { class: 'elchat', 'data-shape': pop.shapeId, role: 'dialog', 'aria-label': name },
    h('div', { class: 'elhead' }, iconEl('spark'), h('b', { text: name }), h('span', { class: 'spacer' }),
      h('button', { type: 'button', class: 'icon ghost', title: T.close, 'aria-label': T.close, onclick: closePop }, iconEl('close'))),
    h('div', { class: 'elquote', text: shapeText(shape, 140) }),
    thread,
    h('div', { class: 'elinput-wrap' }, h('div', { class: 'elinput' }, area, send)));
  place(chat);
  layer.replaceChildren(chat);
  requestAnimationFrame(() => {
    autoGrow(area, 120);
    clampPop(chat, slideEl);
    if (!document.body.classList.contains('inline')) {
      quietUntil = Date.now() + 400; // revealing the chat is not the user scrolling to another slide
      chat.scrollIntoView({ block: 'nearest' });
    }
  });
}

async function sendElement(area, button) {
  const valid = P.guardEdit();
  const text = area.value.trim();
  if (!text || !pop) return;
  const { slideId, shapeId } = pop;
  button.disabled = true;
  status(T.sending, false, null, 0);
  try {
    const model = await modelOf(slideId, false);
    if (!valid() || !model) return;
    const meta = slideMeta(slideId);
    const thread = elementThread(slideId, shapeId);
    const last = thread.length ? thread[thread.length - 1].r : null;
    const r = await P.ask('deck-ask', {
      docId: deckId(), slideId, baseVersion: model.version, instruction: text,
      selection: { shapeId }, ...(last ? { replaces: last.requestId } : {}),
    });
    if (!valid()) return;
    status('');
    if (!r.sent && r.fallback) {
      fallback = { requestId: r.request.requestId, text: r.fallback.text, reason: r.fallback.reason };
      copyText(fallback.text);
    }
    if (pop) pop.draft = '';
    area.value = '';
    autoGrow(area, 120);
    area.placeholder = T.followPlaceholder;
    await loadState();
    if (!valid()) return;
    renderAll();
    schedulePoll();
    if (meta) status('');
  } catch (error) {
    if (!valid()) return;
    button.disabled = false;
    if (error.code === 'VERSION_CONFLICT') { status(error.message, true); await reload(); }
    else status(error.message || P.t.failed, true);
  }
}

// Clicking elsewhere closes the menu, and the chat too when nothing is typed in it.
document.addEventListener('pointerdown', (e) => {
  if (!pop || !active || !modal.hidden) return;
  if (e.target.closest('.elmenu,.elchat,.box')) return;
  if (pop.mode === 'chat' && (pop.draft || '').trim()) return;
  closePop();
}, true);

/** Make a slide current: outline it, show its text boxes and its AI requests. */
async function setCurrent(slideId, opts) {
  if (!slideId || !active) return;
  const valid = P.guardEdit();
  const changed = slideId !== currentId;
  const previous = currentId;
  if (changed && pop?.mode === 'pick') closePop();
  currentId = slideId;
  if (changed) { selectedShape = null; selection = null; }
  if (previous) renderSlide(previous);
  renderSlide(slideId);
  renderStrip();
  if (opts && opts.scroll && !document.body.classList.contains('inline')) {
    const el = list.querySelector(`.slide[data-id="${CSS.escape(slideId)}"]`);
    if (el) {
      // A sidebar that is not on screen yet (closed, hidden) cannot scroll: do it when it shows.
      const shown = els.viewer.clientHeight > 0 && document.visibilityState === 'visible';
      pendingReveal = shown ? null : slideId;
      // Keep explicit navigation selected until the user scrolls.
      userScrolling = false;
      quietUntil = Date.now() + (opts.smooth && shown ? 900 : 250);
      el.scrollIntoView({ block: 'start', behavior: opts.smooth && shown ? 'smooth' : 'auto' });
    }
  }
  renderPanel();
  P.renderChrome();
  try {
    await modelOf(slideId, changed && !document.body.classList.contains('inline'));
  } catch (error) {
    status(error.message || P.t.failed, true);
    return;
  }
  if (valid() && currentId === slideId) { renderSlide(slideId); renderPanel(); }
}

let pendingReveal = null;
function revealPending() {
  if (!pendingReveal || !active || !els.viewer.clientHeight || document.visibilityState !== 'visible') return;
  const id = pendingReveal;
  pendingReveal = null;
  const el = list.querySelector(`.slide[data-id="${CSS.escape(id)}"]`);
  if (el && id === currentId && !document.body.classList.contains('inline')) {
    quietUntil = Date.now() + 250;
    el.scrollIntoView({ block: 'start' });
  }
}
new ResizeObserver(revealPending).observe(els.viewer);
document.addEventListener('visibilitychange', revealPending);

/** The slide whose middle is nearest the middle of the view becomes current. */
let quietUntil = 0;
let userScrolling = false;
for (const event of ['wheel', 'touchmove', 'keydown', 'pointerdown']) {
  els.viewer.addEventListener(event, () => { userScrolling = true; }, { passive: true });
}
function trackScroll() {
  if (!userScrolling || scrollRaf || !active || document.body.classList.contains('inline') || Date.now() < quietUntil) return;
  scrollRaf = requestAnimationFrame(() => {
    scrollRaf = 0;
    const v = els.viewer;
    const slides = list.children;
    if (!slides.length) return;
    // At the top the first slide is current; elsewhere the slide crossing a line a third of the
    // way down the view. The column ends right after the last slide, so near the end the line
    // slides down to the bottom edge: every slide still gets its turn, and fully scrolled the
    // last slide is current.
    const s = v.scrollTop;
    const H = v.clientHeight;
    const max = v.scrollHeight - H;
    if (max <= 0) return; // everything fits: the slide the user clicks is current
    if (s <= 16) { if (slides[0].dataset.id !== currentId) setCurrent(slides[0].dataset.id, {}); return; }
    const f = Math.min(max < H ? s / max : Math.max(Math.min(s / H, 0.33), 1 - (max - s) / H), 1);
    const mid = v.getBoundingClientRect().top + v.clientTop + f * H - (f >= 1 ? 2 : 0);
    let best = null; let bestDist = Infinity;
    for (const el of list.children) {
      const r = el.getBoundingClientRect();
      const dist = r.top <= mid && r.bottom >= mid ? 0 : Math.min(Math.abs(r.top - mid), Math.abs(r.bottom - mid));
      if (dist < bestDist) { bestDist = dist; best = el; }
    }
    if (best && best.dataset.id !== currentId) setCurrent(best.dataset.id, {});
  });
}
els.viewer.addEventListener('scroll', trackScroll, { passive: true });

const goTo = (slideId) => setCurrent(slideId, { scroll: true, smooth: true });
const step = (delta) => {
  const i = deck ? deck.slides.findIndex((s) => s.slideId === currentId) : -1;
  const next = deck && deck.slides[i + delta];
  if (next) goTo(next.slideId);
};

// ---- ui/deck/actions.js

// Editing a text box, undo, download, and the AI requests (ask, cancel, apply, discard, poll).
// Part of the presentation editor: scripts/build.cjs joins ui/deck/*.js into one function, so
// these files share their variables.

// ------------------------------------------------------------------ editing a text box

const DECK_FONTS = [
  '微软雅黑', '苹方', '宋体', '黑体', '楷体', '仿宋',
  'Calibri', 'Arial', 'Times New Roman', 'Georgia', 'Helvetica', 'Cambria', 'Consolas', 'Courier New',
];
const DECK_SIZES = [8, 9, 10, 10.5, 11, 12, 14, 16, 18, 20, 24, 28, 32, 36, 40, 44, 48, 54, 60, 66, 72, 80, 88, 96];
const DECK_ZH_SIZE_LABELS = { 42: '初号', 36: '小初', 26: '一号', 24: '小一', 22: '二号', 18: '小二', 16: '三号', 15: '小三', 14: '四号', 12: '小四', 10.5: '五号', 9: '小五' };
let activeDeckFmt = null;
let shapeDraft = null;

function deckFontFamily(name) {
  if (!name) return '';
  const safe = String(name).replace(/["\\]/g, '');
  if (/[\u4e00-\u9fff]/.test(safe) || /Microsoft YaHei|SimSun|SimHei|PingFang|KaiTi|FangSong/i.test(safe)) {
    return `"${safe}", "PingFang SC", "Microsoft YaHei", sans-serif`;
  }
  return `"${safe}", -apple-system, BlinkMacSystemFont, "Segoe UI", sans-serif`;
}

function deckStepSize(cur, dir) {
  const n = Number(cur) || 18;
  if (dir > 0) {
    const next = DECK_SIZES.find((s) => s > n + 0.05);
    return next || Math.min(144, Math.round(n + 2));
  }
  for (let i = DECK_SIZES.length - 1; i >= 0; i--) {
    if (DECK_SIZES[i] < n - 0.05) return DECK_SIZES[i];
  }
  return Math.max(6, Math.round(n - 1));
}

function deckFormatSizeLabel(pt) {
  const num = Number.isInteger(pt) ? String(pt) : String(Math.round(pt * 10) / 10);
  if (P.lang === 'zh' && DECK_ZH_SIZE_LABELS[pt]) return `${num} (${DECK_ZH_SIZE_LABELS[pt]})`;
  return num;
}

async function editShape(shapeId) {
  const meta = current();
  const model = meta && models.get(meta.slideId);
  const shape = model && model.shapes.find((s) => s.id === shapeId);
  if (!shape) return;
  P.embed?.changed?.();
  selectedShape = shapeId;
  selection = null;
  renderSlide(meta.slideId);
  const name = shapeLabel(shape);
  if (!shape.editable || deck.readOnly) {
    status(deck.readOnly ? T.readOnly : T.locked[shape.reason] || T.locked.special);
    return;
  }
  let savedText = original(shape), savedVersion = model.version;
  let autoTimer, writing = false, composing = false;
  const baseStyle = (shape.style && typeof shape.style === 'object') ? { ...shape.style } : {};
  const stylePatch = {};
  const effectiveStyle = () => ({ ...baseStyle, ...stylePatch });
  const cleanStyleOut = () => {
    const out = {};
    for (const key of ['b', 'i', 'u', 'sz', 'f']) {
      if (!(key in stylePatch)) continue;
      const val = stylePatch[key];
      const base = baseStyle[key];
      const sameVal = key === 'b' || key === 'i' || key === 'u'
        ? Boolean(val) === Boolean(base)
        : val === base;
      if (!sameVal) out[key] = val;
    }
    return Object.keys(out).length ? out : null;
  };

  const body = h('div', { class: 'sbody', contenteditable: 'true', spellcheck: 'false', role: 'textbox', 'aria-multiline': 'true', 'aria-label': name });
  fillBody(body, original(shape), shape.paragraphs.map((p) => p.level));
  body.addEventListener('beforeinput', (e) => { if (/^format/.test(e.inputType)) e.preventDefault(); });
  body.addEventListener('paste', (e) => {
    e.preventDefault();
    document.execCommand('insertText', false, (e.clipboardData && e.clipboardData.getData('text/plain')) || '');
  });
  const saveBtn = h('button', { type: 'button', class: 'primary', 'data-role': 'deck-save', title: `${T.save} (${SAVE_SHORTCUT})`, text: T.save, disabled: true });
  const cancelBtn = h('button', { type: 'button', text: T.cancel, 'data-cancel': '', onclick: () => { activeDeckFmt = null; closeDialog(); } });
  const askBtn = !deckAiOff() ? h('button', {
    type: 'button', class: 'ghost push-left',
    onclick: () => { activeDeckFmt = null; closeDialog(); openPop(meta.slideId, shapeId, 'chat'); },
  }, iconEl('btnSpark'), T.menuAsk) : null;

  const syncDirty = () => {
    const unchanged = same(readBody(body), savedText) && !cleanStyleOut();
    saveBtn.disabled = writing || unchanged;
    if (askBtn) askBtn.disabled = writing || !unchanged;
    if (deck?.shared && savedVersion !== model.version) cancelBtn.textContent = unchanged
      ? (P.lang === 'zh' ? '完成' : 'Done') : (P.lang === 'zh' ? '放弃未保存修改' : 'Discard unsaved edits');
    return !unchanged;
  };
  function queueShapeSave() {
    clearTimeout(autoTimer);
    if (!deck?.shared || composing || writing || !body.isConnected || !syncDirty()) return;
    autoTimer = setTimeout(async () => {
      if (!body.isConnected || writing || composing || deck?.readOnly || !syncDirty()) return;
      const paragraphs = readBody(body), style = cleanStyleOut();
      const change = { shapeId, paragraphs, ...(style ? { style } : {}) };
      writing = cancelBtn.disabled = true;
      syncDirty();
      status(T.saving, false, null, 0);
      let saved = false;
      try {
        const result = await P.ask('deck-save', { docId: deckId(), slideId: meta.slideId, baseVersion: savedVersion, changes: [change] });
        if (!body.isConnected) return;
        savedVersion = result.version;
        savedText = paragraphs;
        Object.assign(baseStyle, style);
        saved = true;
        status(T.saved(deck.saveTo?.name || result.editing));
        await reload();
      } catch (error) {
        if (body.isConnected) status(error.message || P.t.failed, true);
      } finally {
        writing = cancelBtn.disabled = false;
        if (body.isConnected && syncDirty() && saved) queueShapeSave();
      }
    }, 900);
  }
  body.addEventListener('compositionstart', () => { composing = true; clearTimeout(autoTimer); });
  body.addEventListener('compositionend', () => { composing = false; queueShapeSave(); });

  // Formatting bar (font family, size, A+/A-, bold, italic, underline).
  const fontSel = h('select', { class: 'dfmt-font', title: T.fmtFont, 'aria-label': T.fmtFont });
  const sizeSel = h('select', { class: 'dfmt-size', title: T.fmtSize, 'aria-label': T.fmtSize });
  const growBtn = h('button', { type: 'button', class: 'dfmt-btn dfmt-sz', title: `${T.fmtGrow} (${MOD_KEY}Shift+> / ${MOD_KEY}])`, text: 'A+' });
  const shrinkBtn = h('button', { type: 'button', class: 'dfmt-btn dfmt-sz', title: `${T.fmtShrink} (${MOD_KEY}Shift+< / ${MOD_KEY}[)`, text: 'A-' });
  const boldBtn = h('button', { type: 'button', class: 'dfmt-btn dfmt-b', title: `${T.fmtBold} (${MOD_KEY}B)`, text: 'B' });
  const italicBtn = h('button', { type: 'button', class: 'dfmt-btn dfmt-i', title: `${T.fmtItalic} (${MOD_KEY}I)`, text: 'I' });
  const underlineBtn = h('button', { type: 'button', class: 'dfmt-btn dfmt-u', title: `${T.fmtUnderline} (${MOD_KEY}U)`, text: 'U' });

  const syncFmtUi = () => {
    const cur = effectiveStyle();
    // Apply live visual preview to the editor body.
    body.style.fontWeight = cur.b ? '700' : '';
    body.style.fontStyle = cur.i ? 'italic' : '';
    body.style.textDecoration = cur.u ? 'underline' : '';
    body.style.fontFamily = cur.f ? deckFontFamily(cur.f) : '';
    if (cur.sz) {
      body.style.fontSize = `${Math.min(28, Math.max(11, Math.round(cur.sz * 0.85 * 10) / 10))}px`;
    } else {
      body.style.fontSize = '';
    }
    // Sync font select
    const fonts = cur.f && !DECK_FONTS.includes(cur.f) ? [cur.f, ...DECK_FONTS] : DECK_FONTS;
    fontSel.replaceChildren(
      h('option', { value: '', text: T.fmtDefaultFont }),
      ...fonts.map((name) => h('option', { value: name, text: name })),
    );
    fontSel.value = cur.f || '';
    // Sync size select
    const sizes = cur.sz && !DECK_SIZES.includes(cur.sz) ? [cur.sz, ...DECK_SIZES].sort((a, b) => a - b) : DECK_SIZES;
    sizeSel.replaceChildren(
      ...(!cur.sz ? [h('option', { value: '', text: '—' })] : []),
      ...sizes.map((pt) => h('option', { value: String(pt), text: deckFormatSizeLabel(pt) })),
    );
    sizeSel.value = cur.sz ? String(cur.sz) : '';
    boldBtn.classList.toggle('is-active', Boolean(cur.b));
    italicBtn.classList.toggle('is-active', Boolean(cur.i));
    underlineBtn.classList.toggle('is-active', Boolean(cur.u));
    boldBtn.setAttribute('aria-pressed', cur.b ? 'true' : 'false');
    italicBtn.setAttribute('aria-pressed', cur.i ? 'true' : 'false');
    underlineBtn.setAttribute('aria-pressed', cur.u ? 'true' : 'false');
  };

  const applyFmt = (action, value) => {
    const cur = effectiveStyle();
    if (action === 'bold') stylePatch.b = !cur.b;
    else if (action === 'italic') stylePatch.i = !cur.i;
    else if (action === 'underline') stylePatch.u = !cur.u;
    else if (action === 'grow') stylePatch.sz = deckStepSize(cur.sz || 18, 1);
    else if (action === 'shrink') stylePatch.sz = deckStepSize(cur.sz || 18, -1);
    else if (action === 'grow1') stylePatch.sz = Math.min(144, Math.round(((cur.sz || 18) + 1) * 10) / 10);
    else if (action === 'shrink1') stylePatch.sz = Math.max(6, Math.round(((cur.sz || 18) - 1) * 10) / 10);
    else if (action === 'size') {
      const sz = Number(value);
      if (Number.isFinite(sz) && sz >= 6 && sz <= 144) stylePatch.sz = Math.round(sz * 10) / 10;
    } else if (action === 'font') {
      const f = String(value || '').trim();
      if (f) stylePatch.f = f;
      else delete stylePatch.f;
    }
    P.embed?.changed?.();
    syncFmtUi();
    syncDirty(); queueShapeSave();
  };

  for (const btn of [growBtn, shrinkBtn, boldBtn, italicBtn, underlineBtn]) {
    btn.addEventListener('mousedown', (e) => e.preventDefault());
  }
  fontSel.addEventListener('change', () => { applyFmt('font', fontSel.value); body.focus(); });
  sizeSel.addEventListener('change', () => { applyFmt('size', sizeSel.value); body.focus(); });
  growBtn.addEventListener('click', () => applyFmt('grow'));
  shrinkBtn.addEventListener('click', () => applyFmt('shrink'));
  boldBtn.addEventListener('click', () => applyFmt('bold'));
  italicBtn.addEventListener('click', () => applyFmt('italic'));
  underlineBtn.addEventListener('click', () => applyFmt('underline'));

  const fmtBar = h('div', { class: 'dfmt', role: 'toolbar', 'aria-label': T.fmtFont },
    fontSel,
    sizeSel,
    growBtn,
    shrinkBtn,
    h('span', { class: 'dfmt-sep', 'aria-hidden': 'true' }),
    boldBtn,
    italicBtn,
    underlineBtn,
  );
  syncFmtUi();

  body.addEventListener('input', () => { P.embed?.changed?.(); syncDirty(); queueShapeSave(); });
  body.addEventListener('keydown', (e) => {
    if (e.isComposing) return;
    if ((e.metaKey || e.ctrlKey) && e.key === 'Enter') { e.preventDefault(); saveBtn.click(); }
  });
  let retry = false;
  let approvedVersion;
  const compare = (latest, version) => {
    dialog.querySelector('.shape-conflict')?.remove();
    const conflict = h('div', { class: 'shape-conflict' },
      h('p', { text: T.cardConflict }),
      h('p', { class: 't', text: T.latest }),
      h('p', { class: 'latest-text', text: original(latest).join('\n') }),
      h('div', { class: 'actions' },
        h('button', { type: 'button', text: T.discardDraft, onclick: () => { closeDialog(); reload(); } }),
        h('button', { type: 'button', text: T.overwrite, onclick: () => {
          approvedVersion = version;
          conflict.remove();
          submit();
        } })),
      h('p', { class: 't', text: T.yourDraft }));
    body.before(conflict);
  };

  const save = async (automatic) => {
    clearTimeout(autoTimer);
    if (writing) return false;
    const paragraphs = readBody(body);
    const styleOut = cleanStyleOut();
    if (same(paragraphs, savedText) && !styleOut) { activeDeckFmt = null; closeDialog(); return; }
    saveBtn.disabled = true;
    cancelBtn.disabled = true;
    activeDeckFmt = null;
    body.inert = fmtBar.inert = true;
    try {
      let version = approvedVersion || savedVersion;
      if (retry && !approvedVersion) {
        const valid = P.guardEdit();
        const latest = await P.ask('deck-slide', { docId: deckId(), slideId: meta.slideId, remember: false });
        if (!valid()) return false;
        const other = latest.shapes.find(s => s.id === shapeId);
        if (!other?.editable) throw new Error(T.cardConflict);
        if (!shape.fingerprint || other.fingerprint !== shape.fingerprint) {
          if (!automatic) compare(other, latest.version);
          status(T.cardConflict, true);
          return false;
        }
        version = latest.version;
      }
      approvedVersion = null;
      const ok = await saveShape(meta.slideId, version, shapeId, paragraphs, styleOut);
      retry = P.embed?.standalone && !ok;
      return ok;
    } catch (error) {
      status(error.message || P.t.failed, true);
      return false;
    } finally {
      if (body.isConnected) {
        body.inert = fmtBar.inert = false;
        activeDeckFmt = { body, applyFmt };
        cancelBtn.disabled = false;
        syncDirty();
        if (!automatic && P.embed?.editing !== false && document.hasFocus()) body.focus();
      }
    }
  };
  const submit = ({ automatic = false } = {}) => P.embed?.standalone
    ? P.embed.trackSave(JSON.stringify([meta.slideId, shapeId, readBody(body), cleanStyleOut()]), () => save(automatic), automatic)
    : save();
  saveBtn.addEventListener('click', submit);
  if (P.embed?.standalone) shapeDraft = {
    body, slideId: meta.slideId, save: submit,
    dirty: () => !same(readBody(body), original(shape)) || Boolean(cleanStyleOut()),
  };
  activeDeckFmt = { body, applyFmt };
  showDialog([
    h('p', { class: 't', text: T.editTitle(meta.number, name) }),
    fmtBar,
    body,
    shape.fixedParagraphs ? h('p', { class: 'scope', text: T.fixedParas }) : null,
    h('div', { class: 'actions' }, askBtn, cancelBtn, saveBtn),
  ]);
  dialog.classList.add('wide');
  body.focus();
  const range = document.createRange();
  range.selectNodeContents(body);
  range.collapse(false);
  const sel = getSelection();
  sel.removeAllRanges();
  sel.addRange(range);
}

async function reloadSavedSlide() {
  const valid = P.guardEdit();
  try {
    if (!await loadState() || !valid()) return;
    await modelOf(currentId, false);
    if (!valid()) return;
    els.viewer.inert = editor.inert = false;
    renderAll();
    status(T.saved(deck.editing || ''));
  } catch {
    if (valid()) status(T.reloadFailed, true, { label: P.t.refresh, run: reloadSavedSlide });
  }
}

async function saveShape(slideId, baseVersion, shapeId, paragraphs, style) {
  status(T.saving, false, null, 0);
  try {
    const change = { shapeId, paragraphs };
    if (style && Object.keys(style).length) change.style = style;
    const r = await P.ask('deck-save', { docId: deckId(), slideId, baseVersion, changes: [change] });
    closeDialog();
    if (P.embed?.standalone) {
      P.embed.saved(r.editing || deck.saveTo?.name);
      models.delete(slideId);
      if (P.embed.editing) {
        els.viewer.inert = editor.inert = true;
        await reloadSavedSlide();
      }
      return true;
    }
    await loadState();
    renderList();
    await setCurrent(slideId, {});
    status(T.saved(r.editing || ''));
    return true;
  } catch (error) {
    // A remote write can fail before delivery. Keep the user's text and formatting
    // available for copying or manual retry. Never automatically replay a write.
    if (error.code === 'VERSION_CONFLICT' && !P.embed?.standalone && !deck?.shared) {
      closeDialog();
      await reload();
      await dialogAsk(T.conflictTitle, T.conflictBody, [{ label: T.ok, value: 'ok', primary: true }]);
    } else status(error.message || P.t.failed, true);
    return false;
  }
}

// Global PowerPoint shortcuts: Ctrl/Cmd+S, formatting inside the shape editor, undo, Enter to edit, and slide arrows.
document.addEventListener('keydown', (e) => {
  if (!active || P.embed?.editing === false || els.viewer.inert || document.body.classList.contains('browsing') || e.isComposing) return;
  const mod = (e.metaKey || e.ctrlKey) && !e.altKey;
  if (mod && (e.key === 's' || e.key === 'S')) {
    e.preventDefault();
    e.stopPropagation();
    const saveBtn = !modal.hidden && dialog.querySelector('[data-role="deck-save"]');
    if (saveBtn) {
      if (!saveBtn.disabled) saveBtn.click();
      else status(T.alreadySaved, false, null, 2000);
      return;
    }
    if (deck && deck.readOnly) status(T.readOnly, true);
    else status(T.alreadySaved, false, null, 2000);
    return;
  }
  // Formatting shortcuts inside the shape editor dialog (consistent with PowerPoint).
  if (!modal.hidden && activeDeckFmt && dialog.contains(activeDeckFmt.body) && mod) {
    const lower = e.key.length === 1 ? e.key.toLowerCase() : e.key;
    let action = null;
    if (!e.shiftKey && lower === 'b') action = 'bold';
    else if (!e.shiftKey && lower === 'i') action = 'italic';
    else if (!e.shiftKey && lower === 'u') action = 'underline';
    else if (e.shiftKey && (e.key === '>' || e.code === 'Period')) action = 'grow';
    else if (e.shiftKey && (e.key === '<' || e.code === 'Comma')) action = 'shrink';
    else if (!e.shiftKey && (e.key === ']' || e.code === 'BracketRight')) action = 'grow1';
    else if (!e.shiftKey && (e.key === '[' || e.code === 'BracketLeft')) action = 'shrink1';
    if (action) {
      e.preventDefault();
      e.stopPropagation();
      activeDeckFmt.applyFmt(action);
    }
    return;
  }
  if (!modal.hidden) return;
  const target = e.target;
  const inInput = target && (target.tagName === 'INPUT' || target.tagName === 'TEXTAREA' || target.tagName === 'SELECT' || target.isContentEditable);
  if (inInput) return;
  if (mod && !e.shiftKey && (e.key === 'z' || e.key === 'Z')) {
    if (deck && !deck.readOnly && deck.undo) {
      e.preventDefault();
      e.stopPropagation();
      undo();
    }
    return;
  }
  if (!e.metaKey && !e.ctrlKey && !e.altKey && !e.shiftKey) {
    if (e.key === 'Enter' && selectedShape && (!target || !target.closest('button, a'))) {
      e.preventDefault();
      editShape(selectedShape);
    } else if (e.key === 'ArrowLeft' || e.key === 'PageUp') {
      e.preventDefault();
      hooks.step(-1);
    } else if (e.key === 'ArrowRight' || e.key === 'PageDown') {
      e.preventDefault();
      hooks.step(1);
    }
  }
}, true);

// Remember the text the user selects while editing a box (for "Ask AI").
document.addEventListener('selectionchange', () => {
  if (!active || modal.hidden) return;
  const sel = window.getSelection();
  if (!sel || sel.isCollapsed || !sel.rangeCount) return;
  const node = sel.anchorNode && (sel.anchorNode.nodeType === 1 ? sel.anchorNode : sel.anchorNode.parentElement);
  if (!node || !node.closest || !node.closest('#dialog .sbody')) return;
  const text = sel.toString().trim();
  if (text && selectedShape) selection = { shapeId: selectedShape, text: text.slice(0, 2000) };
});

async function undo() {
  if (!deck || deck.readOnly || !deck.undo) return;
  const valid = P.guardEdit(true);
  try {
    const r = await P.ask('deck-undo', { docId: deckId(), undoId: deck.undo.id });
    if (!valid()) return;
    await loadState();
    if (!valid()) return;
    renderList();
    await setCurrent(r.slideId, { scroll: r.slideId !== currentId });
    if (valid()) status(T.undone(r.slideNumber));
  } catch (error) {
    if (valid()) status(error.message || P.t.failed, true);
  }
}

async function exportDeck() {
  const docId = deckId();
  try {
    let offset = 0; const parts = []; let info = null;
    status(T.exporting((deck && deck.editing) || (deck && deck.path) || ''), false, null, 0);
    do {
      const r = await P.ask('deck-export', { docId, offset, ...(info ? { baseVersion: info.version } : {}) });
      info = info || r;
      const bin = atob(r.data); const bytes = new Uint8Array(bin.length);
      for (let i = 0; i < bin.length; i++) bytes[i] = bin.charCodeAt(i);
      parts.push(bytes);
      offset = r.next;
    } while (offset);
    const mime = 'application/vnd.openxmlformats-officedocument.presentationml.presentation';
    // The Office page is an MCP App: Cindy saves the file through its own save dialog.
    if (P.embed && P.embed.download) {
      let bin = '';
      for (const part of parts) for (let i = 0; i < part.length; i += 0x8000) bin += String.fromCharCode.apply(null, part.subarray(i, i + 0x8000));
      const saved = await P.embed.download(info.name, btoa(bin), mime);
      status(saved ? T.exported(info.name, info.path) : T.exportNoDownload(info.path));
      return;
    }
    const blob = new Blob(parts, { type: mime });
    const url = URL.createObjectURL(blob);
    const a = h('a', { href: url, download: info.name });
    document.body.append(a);
    try { a.click(); status(T.exported(info.name, info.path)); } catch { status(T.exportNoDownload(info.path)); }
    a.remove();
    setTimeout(() => URL.revokeObjectURL(url), 60000);
  } catch (error) { status(error.message || P.t.failed, true); }
}

// ------------------------------------------------------------------ AI requests

function startAsk() {
  const meta = current();
  const model = meta && models.get(meta.slideId);
  if (!meta || !model) return;
  composer = { slideId: meta.slideId, slideNumber: meta.number, baseVersion: model.version, text: composer ? composer.text : '', selection: currentSelection() };
  renderPanel();
  const area = editor.querySelector('textarea[data-role="ask"]');
  if (area) area.focus();
}

function currentSelection() {
  if (selection && selection.text) return { shapeId: selection.shapeId, text: selection.text };
  if (selectedShape) return { shapeId: selectedShape };
  return null;
}

async function sendAsk(button) {
  const valid = P.guardEdit();
  const text = (composer.text || '').trim();
  if (!text) return;
  button.disabled = true;
  status(T.sending, false, null, 0);
  try {
    const r = await P.ask('deck-ask', {
      docId: deckId(), slideId: composer.slideId, baseVersion: composer.baseVersion, instruction: text,
      selection: composer.selection || undefined, replaces: composer.replaces,
    });
    if (!valid()) return;
    composer = null;
    status('');
    if (r.selected) status(P.lang === 'zh' ? '选区已准备好，请在目标伙伴对话说「修改我选好的内容」。' : 'Ask your partner to edit the selected content in their conversation.', false, null, 0);
    if (!r.sent && r.fallback) {
      fallback = { requestId: r.request.requestId, text: r.fallback.text, reason: r.fallback.reason };
      copyText(fallback.text);
    }
    pollStep = 0;
    focusRequest = r.request.requestId;
    await loadState();
    if (!valid()) return;
    renderAll();
    schedulePoll();
  } catch (error) {
    if (!valid()) return;
    button.disabled = false;
    if (error.code === 'VERSION_CONFLICT') { status(error.message, true); composer = null; await reload(); }
    else status(error.message || P.t.failed, true);
  }
}

async function copyText(text) {
  try { await navigator.clipboard.writeText(text); status(T.copied); return true; } catch { status(T.copyFailed); return false; }
}

async function cancelRequest(r) {
  try { await P.ask('deck-cancel', { docId: deckId(), requestId: r.requestId }); } catch (error) { status(error.message, true); }
  if (fallback && fallback.requestId === r.requestId) fallback = null;
  await loadState().catch(() => {});
  renderAll();
}

async function resolve(r, action, button) {
  let saved;
  const valid = P.guardEdit();
  const unchanged = P.guardEdit(true);
  if (button) button.disabled = true;
  if (action === 'apply') status(T.applying, false, null, 0);
  try {
    await P.ask('deck-resolve', { docId: deckId(), requestId: r.requestId, action });
    afterImages.delete(r.requestId);
    if (!valid()) return;
    if (action === 'apply' && deck.shared) {
      saved = T.saved(deck.saveTo?.name || deck.name);
      status(saved);
    }
    await loadState();
    if (!valid()) return;
    renderAll();
    if (action === 'apply') {
      if (!unchanged()) return;
      await setCurrent(r.slideId, { scroll: r.slideId !== currentId });
      if (valid()) status(saved || T.applied(r.slideNumber), false, deck.undo ? { label: T.undo, run: undo } : null);
    } else {
      status(T.discarded);
    }
  } catch (error) {
    if (!valid()) return;
    if (button) button.disabled = false;
    await loadState().catch(() => {});
    if (!valid()) return;
    renderAll();
    status(error.message || P.t.failed, true);
  }
}

async function regenerate(r) {
  if (currentId !== r.slideId) await setCurrent(r.slideId, { scroll: true });
  const meta = current();
  const model = meta && await modelOf(meta.slideId, false).catch(() => null);
  if (!model) return;
  composer = { slideId: meta.slideId, slideNumber: meta.number, baseVersion: model.version, text: r.instruction, selection: r.selection, replaces: r.requestId };
  if (!r.instruction) { renderPanel(); return; }
  await sendAsk(h('button'));
}

async function loadAfter(r) {
  if (afterImages.get(r.requestId)) return;
  const valid = P.guardEdit();
  const pending = { state: 'loading' };
  afterImages.set(r.requestId, pending);
  try {
    const docId = deckId();
    const src = await P.retryPreview(async () => {
      const out = await P.ask('deck-proposal-preview', { docId, requestId: r.requestId });
      return P.imageSrc(out.image);
    });
    if (!valid()) return;
    afterImages.set(r.requestId, { state: 'done', src });
  } catch (error) {
    if (!valid()) return;
    afterImages.set(r.requestId, { state: 'failed', message: error.message });
  } finally {
    if (afterImages.get(r.requestId) === pending) afterImages.delete(r.requestId);
  }
  if (active) renderPanel();
}

// Only the open editor follows waiting requests.
const pollsRequests = () => P.embed?.editing || P.embed?.kind === 'sidebar' || (P.embed?.kind === 'remote-ppt' && deck?.panelAi === true);

function refreshVisible() {
  if (active && deck && pollsRequests() && document.visibilityState === 'visible') pollNow();
}
document.addEventListener('visibilitychange', refreshVisible);
window.addEventListener('focus', refreshVisible);

let pollStep = 0;
function schedulePoll() {
  clearTimeout(pollTimer);
  if (!active || !deck || !pollsRequests() || document.visibilityState !== 'visible' ||
      !deck.requests.some((r) => r.status === 'waiting' && !['ended', 'failed', 'interrupted', 'withdrawn'].includes(phaseOf(r)))) return;
  pollTimer = setTimeout(pollNow, [2000, 5000, 10000][Math.min(2, pollStep++)]);
}

async function pollNow() {
  clearTimeout(pollTimer);
  if (!active || !deck || !pollsRequests()) return;
  if (document.visibilityState !== 'visible') { schedulePoll(); return; }
  const seen = () => JSON.stringify([deck.readOnly, deck.requests.map((r) => [r.requestId, r.status, phaseOf(r), r.progress && r.progress.since])]);
  const before = seen();
  await loadState().catch(() => {});
  if (!active || !deck) return;
  if (seen() !== before) renderAll();
  else refreshProgressLabels();
  schedulePoll();
}

// ---- ui/deck/panel.js

// The panel under the slides (requests and proposals), and the hooks task.js calls.
// Part of the presentation editor: scripts/build.cjs joins ui/deck/*.js into one function, so
// these files share their variables.

// ------------------------------------------------------------------ rendering

function renderAll() {
  P.renderChrome();
  renderList();
  renderPanel();
  renderPop();
}

function chrome() {
  syncLang();
  els.meta.textContent = deck && deck.readOnly ? T.readOnly : '';
  els.meta.title = els.meta.textContent;
  // For partner files the source computer supplies the copy name.
  P.setSaveLine(deck && deck.saveTo ? { docId: deck.docId, saveTo: deck.saveTo } : null);
  if (deck) {
    const tip = [deck.path, deck.editing ? `→ ${deck.editing}` : ''].filter(Boolean).join(' ');
    if (tip) els.docs.title = tip;
  }
  undoBtn.disabled = !deck || deck.readOnly || !deck.undo || els.viewer.inert;
  exportBtn.disabled = !deck;
  els.refresh.disabled = !deck;
  for (const [el, label] of [[undoBtn, T.undo], [exportBtn, T.export]]) { el.title = label; el.setAttribute('aria-label', label); }
  els.prev.disabled = false; // arrow keys move between slides
  els.next.disabled = false;
  els.empty.hidden = true;
}

function selectionLabel(sel) {
  if (!sel) return '';
  const model = models.get(currentId);
  const shape = model && model.shapes.find((s) => s.id === sel.shapeId);
  if (sel.text) return `“${sel.text.length > 40 ? `${sel.text.slice(0, 40)}…` : sel.text}”`;
  return shape ? T.boxSel(shapeLabel(shape)) : '';
}

/** Bottom bar controls for deck mode: slide indicator on the left, Ask AI next to zoom on the right. */
function renderDeckBar(meta) {
  if (!slideIndEl || !deckAskBtn) return;
  if (!active || !deck || !meta) {
    slideIndEl.hidden = true;
    slideIndEl.textContent = '';
    deckAskBtn.hidden = true;
    return;
  }
  slideIndEl.textContent = T.slideOf(meta.number, deck.slides.length);
  slideIndEl.hidden = false;
  const showAsk = !composer && !deck.readOnly && !deckAiOff();
  deckAskBtn.hidden = !showAsk;
  if (showAsk) {
    deckAskBtn.disabled = els.viewer.inert || !models.get(meta.slideId);
    deckAskBtn.onclick = startAsk;
    if (deckAskBtn.dataset.label !== T.askAi) {
      deckAskBtn.dataset.label = T.askAi;
      deckAskBtn.replaceChildren(iconEl('btnSpark'), T.askAi);
    }
  }
}

/** The panel below the slides: AI composer, requests and proposals (hidden via :empty when idle). */
function renderPanel() {
  if (!active) return;
  syncLang();
  const keepScroll = editor.scrollTop;
  const meta = current();
  renderDeckBar(meta);
  if (!deck || !meta) { editor.replaceChildren(); return; }
  const nodes = [];
  const mine = deck.requests.filter((r) => r.slideId === meta.slideId);
  const others = deck.requests.filter((r) => r.slideId !== meta.slideId);
  if (others.length) {
    nodes.push(h('div', { class: 'banner' }, ...others.slice(0, 3).map((r) => h('span', { class: 'msg' },
      h('span', { text: r.proposal ? T.otherProposal(r.slideNumber) : T.otherWaiting(r.slideNumber) }),
      h('button', { type: 'button', class: 'small', text: T.goSlide, onclick: () => goTo(r.slideId) })))));
  }
  if (composer) nodes.push(renderComposer());
  for (const r of mine) {
    const shapeId = r.selection && r.selection.shapeId && !r.selection.text ? r.selection.shapeId : null;
    if (!shapeId) { nodes.push(r.proposal ? renderProposal(r) : renderWaiting(r)); continue; }
    const model = models.get(r.slideId);
    const shape = model && model.shapes.find((x) => x.id === shapeId);
    const label = shape ? shapeText(shape, 28) || shapeLabel(shape) : (r.selection.shapeName || shapeId);
    const state = r.conflict ? h('span', { class: 'pill bad', text: T.badgeConflict }) : r.proposal ? h('span', { class: 'pill ok', text: T.badgeProposal }) : statusPill(r);
    nodes.push(h('div', { class: 'elrow' }, iconEl('spark'), h('span', { class: 'elname', text: label }), state,
      h('button', { type: 'button', class: 'small ghost', text: T.view, onclick: () => openPop(r.slideId, shapeId, 'chat') })));
  }
  editor.replaceChildren(...nodes);
  editor.scrollTop = keepScroll;
  if (focusRequest) {
    const card = editor.querySelector(`[data-request="${focusRequest}"]`);
    if (card) card.scrollIntoView({ block: 'nearest' });
    focusRequest = null;
  }
}

function renderComposer() {
  const area = h('textarea', { 'data-role': 'ask', placeholder: T.askPlaceholder, rows: '2' });
  area.value = composer.text || '';
  const send = h('button', { type: 'button', class: 'small primary', text: T.send, disabled: !area.value.trim(), onclick: () => sendAsk(send) });
  area.addEventListener('input', () => { composer.text = area.value; send.disabled = !area.value.trim(); autoGrow(area, 160); });
  area.addEventListener('keydown', (e) => {
    if (e.key === 'Enter' && (e.metaKey || e.ctrlKey)) { e.preventDefault(); if (!send.disabled) sendAsk(send); }
    if (e.key === 'Escape') { e.preventDefault(); composer = null; renderPanel(); }
  });
  const chip = composer.selection ? h('span', { class: 'chip' },
    h('span', { text: `${T.selected}: ${selectionLabel(composer.selection)}` }),
    h('button', { type: 'button', title: T.clearSel, 'aria-label': T.clearSel, text: '×', onclick: () => { composer.selection = null; renderPanel(); } })) : null;
  requestAnimationFrame(() => autoGrow(area, 160));
  return h('div', { class: 'card focus' },
    h('div', { class: 'head' }, iconEl('spark'), h('b', { text: T.askTitle(composer.slideNumber) })),
    chip, area,
    h('div', { class: 'actions' }, h('button', { type: 'button', class: 'small ghost', text: T.cancel, onclick: () => { composer = null; renderPanel(); } }), send));
}

function renderWaiting(r, compact) {
  const phase = phaseOf(r);
  const isStuck = stuck(phase);
  const isWaitUser = phase === 'approval' || phase === 'question';
  const liveCls = `live-row${isStuck ? ' bad' : isWaitUser ? ' warn' : ''}`;
  const card = h('div', { class: 'card', 'data-request': r.requestId });
  if (!compact && r.instruction) card.append(h('div', { class: 'summary', text: r.instruction }));
  if (r.selection && !compact) card.append(h('span', { class: 'chip' }, h('span', { text: `${T.selected}: ${selectionLabel(r.selection)}` })));
  if (fallback && fallback.requestId === r.requestId) {
    const box = h('textarea', { readonly: true, rows: '4' });
    box.value = fallback.text;
    card.append(h('div', { class: 'banner fallback' }, h('span', { class: 'msg', text: `${T.manualNote}${fallback.reason ? ` (${fallback.reason})` : ''}` }),
      h('button', { type: 'button', class: 'small', text: T.copyAgain, onclick: () => copyText(fallback.text) })), box);
  } else {
    card.append(h('div', { class: liveCls },
      h('span', { class: 'live-dot', 'aria-hidden': 'true' }),
      h('span', { 'data-progress': r.requestId, text: progressText(r) })));
  }
  if (r.stale) card.append(h('div', { class: 'banner' }, h('span', { class: 'msg', text: T.waitingStale })));
  const again = isStuck && !deck.readOnly && r.instruction
    ? h('button', { type: 'button', class: 'small primary', text: T.askAgain, onclick: () => regenerate(r) }) : null;
  card.append(h('div', { class: 'actions' }, h('button', { type: 'button', class: 'small ghost', text: T.stopWaiting, onclick: () => cancelRequest(r) }), again));
  return card;
}

function renderProposal(r, compact) {
  const p = r.proposal;
  const model = models.get(r.slideId);
  const card = h('div', { class: `card${r.conflict ? '' : ' focus'}`, 'data-request': r.requestId },
    h('div', { class: 'head' }, h('b', { text: compact ? T.badgeProposal : T.proposalFor(r.slideNumber) }), h('span', { class: 'spacer' }),
      r.conflict ? h('span', { class: 'pill bad', text: T.badgeConflict }) : null));
  if (p.summary) card.append(h('div', { class: 'summary', text: p.summary }));
  const diff = h('div', { class: 'diff' });
  for (const c of p.changes) {
    const shape = model && model.shapes.find((s) => s.id === c.shapeId);
    const name = shape ? shapeLabel(shape) : c.name || c.shapeId;
    diff.append(h('div', { class: 'dshape' }, h('div', { class: 'dn', text: name, onclick: () => { selectedShape = c.shapeId; renderSlide(r.slideId); } }),
      ...pairParagraphs(c.before, c.after).map(diffLine)));
  }
  card.append(diff);
  const meta = slideMeta(r.slideId);
  if (meta && meta.page && !r.conflict && !compact) {
    const after = afterImages.get(r.requestId);
    const wrap = h('div', { class: 'afterWrap' });
    if (!after || after.state === 'loading') { wrap.append(h('div', { class: 'after-skel', 'aria-label': T.afterLoading })); loadAfter(r); }
    else if (after.state === 'done') wrap.append(h('img', { class: 'after', src: after.src, alt: T.afterLabel }));
    else wrap.append(h('div', { class: 'wait', text: T.afterFailed }));
    card.append(wrap);
  }
  if (r.conflict) {
    card.append(h('div', { class: 'banner' }, h('span', { class: 'msg', text: T.conflict })));
    card.append(h('div', { class: 'actions' },
      h('button', { type: 'button', class: 'small ghost', text: T.discard, onclick: (e) => resolve(r, 'discard', e.currentTarget) }),
      h('button', { type: 'button', class: 'small primary', text: T.regenerate, onclick: () => regenerate(r) })));
  } else {
    card.append(h('div', { class: 'actions' },
      h('button', { type: 'button', class: 'small ghost', text: T.discard, onclick: (e) => resolve(r, 'discard', e.currentTarget) }),
      h('button', { type: 'button', class: 'small primary', text: T.apply, disabled: deck.readOnly, onclick: (e) => resolve(r, 'apply', e.currentTarget) })));
  }
  return card;
}

P.embedDeck = () => (active ? deck : null);
undoBtn.addEventListener('click', undo);
exportBtn.addEventListener('click', exportDeck);

// ------------------------------------------------------------------ hooks for task.js
Object.assign(hooks, {
  active: () => active,
  cardDraft: () => shapeDraft?.dirty() ? shapeDraft : null,
  cardLocation: () => shapeDraft?.slideId || currentId,
  async resumeCard(slideId) {
    schedulePoll();
    if (!shapeDraft) return els.viewer.inert && reloadSavedSlide();
    const draft = shapeDraft;
    if (!slideId || slideId === draft.slideId || !slideMeta(slideId)) {
      draft.body.focus();
      return;
    }
    // Keep the actual contenteditable and formatting handlers while asking.
    const nodes = [...dialog.childNodes];
    const choice = await dialogAsk(T.unsaved, T.saveBeforeSwitch, [
      { label: T.save, value: 'save', primary: true },
      { label: T.discardDraft, value: 'discard' },
      { label: T.cancel, value: 'stay', cancel: true },
    ]);
    showDialog(nodes);
    dialog.classList.add('wide');
    if (!P.embed.editing || choice === 'stay') return;
    if (choice === 'save' && !await draft.save()) return;
    if (choice === 'discard') closeDialog();
    if (P.embed.editing) await goTo(slideId);
  },
  open: (summary, opts) => openDeck(summary, opts),
  close: closeDeck,
  chrome,
  step,
  select: (value) => goTo(value),
  reload: () => reload(),
  async refreshCard() {
    if (!active) return;
    await loadState();
    thumbnailGeneration++;
    smalls.clear();
    if (!slideMeta(currentId)) currentId = deck.lastSlideId || deck.slides[0]?.slideId;
    renderList();
  },
  // The card's theme or size changed.
  relayout() {
    if (active) renderList();
  },
  // Edits are saved from their own editor, so nothing is left unsaved when switching files.
  leave: () => Promise.resolve(modal.hidden),
  locale: () => { syncLang(); if (active) renderAll(); },
  async fileChanged() {
    if (!active) return;
    await reload();
    status(P.t.updated || T.changedOutside);
  },
  async proposal(m) {
    if (!P.docs.some((d) => d.docId === m.docId)) await P.refreshList().catch(() => {});
    const summary = P.docs.find((d) => d.docId === m.docId);
    focusRequest = m.requestId;
    if (!active || !deck || deck.docId !== m.docId) {
      if (summary && modal.hidden) await openDeck(summary, {});
      return;
    }
    await loadState().catch(() => {});
    renderAll();
    schedulePoll();
  },
});
syncLang();
})();


'use strict';
(() => {
// ---- ui/doc/text.js

// Word (.docx) and Excel (.xlsx) collaborative editor for the Office sidebar.
// Plugs into task.js via window.OfficeDocumentEditor (wired by installEditors) and communicates
// through OfficePreview.ask('doc-*', ...). All editor DOM lives inside #viewer (#docEditor).
//
// This file starts the editor (it needs the Office page, task.js) and holds its limits, text in
// both languages and icons. Part of the Word and Excel editor: scripts/build.cjs joins ui/doc/*.js into one function, so
// these files share their variables.

const P = window.OfficePreview;
if (!P) return;
const { els } = P;

const DEFAULT_RANGE = 'A1:J20';
const MAX_COLS = 30;
const MAX_ROWS = 100;
const MAX_CELLS = 2000;
const AI_MAX_COLS = 12;
const AI_MAX_ROWS = 30;
const MAX_EXCEL_COL = 16384; // XFD
const MAX_EXCEL_ROW = 1048576;
const MAX_VALUE_LEN = 32767;

const TEXT = {
  en: {
    editedCopyTip: (p) => `Saved copy: ${p}`,
    readOnly: 'Read-only',
    unsaved: (n) => `${n} unsaved`,
    save: 'Save',
    saving: 'Saving…', reloadFailed: 'Saved, but reload failed.',
    saved: (p) => (p ? `Saved to ${p}` : 'Saved'),
    alreadySaved: 'All changes saved',
    revert: 'Revert',
    reverted: 'Reverted',
    undo: 'Undo',
    undone: (label) => (label ? `Undid in ${label}` : 'Undid'),
    export: 'Download',
    exporting: (p) => `Preparing ${p}…`,
    exported: (name) => `Downloaded ${name}`,
    exportNoDownload: (p) => `Saved: ${p}`,
    rangePlaceholder: 'A1:J25',
    rangeGo: 'Go',
    nameBoxTip: 'Cell address or range (e.g. A1, B5:M40) — press Enter to jump',
    rangeNavLeft: 'Previous columns',
    rangeNavRight: 'Next columns',
    rangeNavUp: 'Previous rows',
    rangeNavDown: 'Next rows',
    rangeInvalid: 'Invalid range (max 30 columns × 100 rows, 2,000 cells).',
    sheetExtent: (range, cols, rows) => `Showing ${range} · Sheet ${cols}×${rows}`,
    formulaPlaceholder: 'Value or =FORMULA',
    locked: 'Locked',
    lockedCell: 'Cell cannot be edited.',
    lockedPara: 'This paragraph holds images, links or other special content, so its text cannot be edited here.',
    emptyPara: '(empty)',
    emptyWord: 'No paragraphs in this section.',
    emptySheet: 'No cells in this range.',
    wordPlainHint: 'Line breaks replaced with spaces.',
    wordEnterHint: 'Paragraphs cannot be added or split here; Enter moves to the next one.',
    fmtFont: 'Font family',
    fmtSize: 'Font size',
    fmtBold: 'Bold',
    fmtItalic: 'Italic',
    fmtUnderline: 'Underline',
    fmtGrow: 'Increase font size',
    fmtShrink: 'Decrease font size',
    fmtAlignLeft: 'Align left',
    fmtAlignCenter: 'Align center',
    fmtAlignRight: 'Align right',
    fmtDefaultFont: 'Default',
    fmtMixed: 'Mixed',
    wholeDoc: 'Whole document',
    landscape: (paper) => `${paper} landscape`,
    pageOf: (n, count) => `${n} / ${count}`,
    pagesOn: (paper, n) => `${paper} · ${n} page${n === 1 ? '' : 's'}`,
    mixedPaper: 'Mixed paper',
    image: 'Image',
    imageUnsupported: (type) => `${type} image cannot be displayed here`,
    object: 'Object',
    emptyFormula: 'Formula cannot be empty.',
    tooLong: 'Exceeds 32,767 characters.',
    noSelection: (scope) => scope,
    targetLabel: (id) => id,
    paraLabel: (n, text) => (text ? `¶${n} “${text}”` : `Paragraph ${n}`),
    clearTarget: 'Clear selection',
    askAi: 'Ask AI',
    askPara: 'Ask AI about this paragraph',
    revertPara: 'Revert paragraph',
    askTitle: (scope) => scope,
    askNear: (where) => `Ask AI · around ${where}`,
    onPages: (pages) => (pages.includes('–') ? `pages ${pages}` : `page ${pages}`),
    askPlaceholder: 'Describe changes…',
    send: 'Send',
    sending: 'Sending…',
    cancel: 'Cancel',
    close: 'Close',
    draftHint: (n) => `${n} unsaved edit${n === 1 ? '' : 's'}. Save first.`,
    saveFirst: 'Save',
    waitingNote: 'Waiting…',
    waitingStale: 'File changed; proposal may conflict.',
    manualNote: 'Copied — paste in chat to send.',
    copyAgain: 'Copy',
    copied: 'Copied',
    copyFailed: 'Copy from the box below.',
    stopWaiting: 'Cancel',
    askAgain: 'Retry',
    proposalFor: (scope) => `Proposal · ${scope}`,
    badgeProposal: 'Proposal',
    badgeWaiting: 'Waiting',
    badgeConflict: 'Conflict',
    otherProposal: (where) => `Proposal in ${where}`,
    otherWaiting: (where) => `Working on ${where}`,
    view: 'View',
    apply: 'Apply',
    applying: 'Applying…',
    applied: (where) => `Applied to ${where}`,
    discard: 'Discard',
    discarded: 'Discarded',
    conflict: 'Document changed; regenerate on the latest version.',
    regenerate: 'Regenerate',
    emptyVal: '(empty)',
    clearedVal: '(cleared)',
    changesCount: (n) => `${n} change${n === 1 ? '' : 's'}`,
    changedOutside: 'Updated',
    externalDirty: 'File updated externally; unsaved edits kept.',
    reloadLatest: 'Reload',
    keepEditing: 'Keep',
    unsavedTitle: 'Unsaved changes',
    unsavedBody: (n) => `${n} unsaved edit${n === 1 ? '' : 's'}. Save before continuing?`,
    saveAndContinue: 'Save',
    discardChanges: 'Discard',
    stay: 'Cancel',
    cardConflict: 'The file changed elsewhere or your last save already took effect. Review your draft before saving again.',
    formatOnly: 'Formatting only',
    copyDrafts: 'Some edits cannot be put back in place. All drafts are still here. Copy them before reloading, or cancel to keep editing.',
    conflictSaveTitle: 'File changed',
    conflictSaveBody: 'The file changed elsewhere. Your edits were not overwritten.',
    rebaseLatest: 'Keep edits on latest',
    discardAndReload: 'Reload latest',
    applyDirtyTitle: 'Apply proposal?',
    applyDirtyBody: (n) => `Applying will discard ${n} unsaved edit${n === 1 ? '' : 's'}.`,
    applyAnyway: 'Apply anyway',
    prog: {
      sending: () => 'Sending…',
      sent: (t) => `Waiting · ${t}`,
      queued: (t) => `Queued · ${t}`,
      working: (t) => `Working · ${t}`,
      read: (t) => `Working · ${t}`,
      approval: () => 'Needs approval in chat',
      question: () => 'Needs reply in chat',
      ended: () => 'No proposal returned',
      failed: () => 'Failed without proposal',
      interrupted: () => 'Interrupted',
      withdrawn: () => 'Withdrawn',
      uncertain: () => 'Delivery unconfirmed. Check the original conversation before sending again.',
      manual: () => 'Paste in chat to send',
    },
    progLong: '· check chat',
    elapsed: (s) => (s < 60 ? `${s}s` : s < 3600 ? `${Math.floor(s / 60)}m ${s % 60}s` : `${Math.floor(s / 3600)}h ${Math.floor((s % 3600) / 60)}m`),
  },
  zh: {
    editedCopyTip: (p) => `编辑副本：${p}`,
    readOnly: '只读模式',
    unsaved: (n) => `${n} 处未保存`,
    save: '保存',
    saving: '保存中…', reloadFailed: '已保存，重新载入失败。',
    saved: (p) => (p ? `已保存到 ${p}` : '已保存'),
    alreadySaved: '已是最新，无需保存',
    revert: '还原',
    reverted: '已还原',
    undo: '撤销',
    undone: (label) => (label ? `已撤销「${label}」` : '已撤销'),
    export: '下载',
    exporting: (p) => `准备 ${p}…`,
    exported: (name) => `已下载 ${name}`,
    exportNoDownload: (p) => `已保存：${p}`,
    rangePlaceholder: 'A1:J25',
    rangeGo: '跳转',
    nameBoxTip: '输入单元格地址或区域（如 A1、B5:M40），按回车跳转',
    rangeNavLeft: '向左翻列',
    rangeNavRight: '向右翻列',
    rangeNavUp: '向上翻行',
    rangeNavDown: '向下翻行',
    rangeInvalid: '区域格式无效（最多 30 列 × 100 行，不超过 2000 格）。',
    sheetExtent: (range, cols, rows) => `当前显示 ${range} · 全表 ${cols} 列 × ${rows} 行`,
    formulaPlaceholder: '值或 =公式',
    locked: '只读',
    lockedCell: '此单元格不可编辑。',
    lockedPara: '这段含有图片、链接等特殊内容，暂不能在这里改字。',
    emptyPara: '（空）',
    emptyWord: '当前分区无段落。',
    emptySheet: '当前区域无单元格。',
    wordPlainHint: '已将换行替换为空格。',
    wordEnterHint: '这里不能新增或拆分段落，回车会跳到下一段。',
    fmtFont: '字体',
    fmtSize: '字号',
    fmtBold: '加粗',
    fmtItalic: '斜体',
    fmtUnderline: '下划线',
    fmtGrow: '增大字号',
    fmtShrink: '减小字号',
    fmtAlignLeft: '左对齐',
    fmtAlignCenter: '居中对齐',
    fmtAlignRight: '右对齐',
    fmtDefaultFont: '默认字体',
    fmtMixed: '多种',
    wholeDoc: '全文',
    landscape: (paper) => `${paper} 横向`,
    pageOf: (n, count) => `${n} / ${count}`,
    pagesOn: (paper, n) => `${paper} · ${n} 页`,
    mixedPaper: '多种纸张',
    image: '图片',
    imageUnsupported: (type) => `暂不支持在侧栏显示 ${type} 格式图片`,
    object: '对象',
    emptyFormula: '公式不能为空。',
    tooLong: '超出 32,767 字符上限。',
    noSelection: (scope) => scope,
    targetLabel: (id) => id,
    paraLabel: (n, text) => (text ? `第 ${n} 段「${text}」` : `第 ${n} 段`),
    clearTarget: '清除选中',
    askAi: 'AI 修改',
    askPara: 'AI 修改此段',
    revertPara: '还原此段',
    askTitle: (scope) => scope,
    askNear: (where) => `AI 修改 · ${where}附近`,
    onPages: (pages) => `第 ${pages} 页`,
    askPlaceholder: '说明如何修改…',
    send: '发送',
    sending: '发送中…',
    cancel: '取消',
    close: '关闭',
    draftHint: (n) => `有 ${n} 处未保存修改，建议先保存。`,
    saveFirst: '先保存',
    waitingNote: '等待 AI…',
    waitingStale: '文档已改动，返回后可能冲突。',
    manualNote: '已复制指令，请粘贴到对话发送。',
    copyAgain: '复制',
    copied: '已复制',
    copyFailed: '请从下方复制。',
    stopWaiting: '取消',
    askAgain: '重试',
    proposalFor: (scope) => `修改建议 · ${scope}`,
    badgeProposal: '有建议',
    badgeWaiting: '处理中',
    badgeConflict: '有冲突',
    otherProposal: (where) => `${where} 有修改建议`,
    otherWaiting: (where) => `${where} 处理中`,
    view: '查看',
    apply: '应用',
    applying: '应用中…',
    applied: (where) => `已应用到 ${where}`,
    discard: '放弃',
    discarded: '已放弃',
    conflict: '文档已更新，请重新生成。',
    regenerate: '重新生成',
    emptyVal: '（空）',
    clearedVal: '（已清空）',
    changesCount: (n) => `${n} 处`,
    changedOutside: '已更新',
    externalDirty: '文件已在外部更新，未保存修改已保留。',
    reloadLatest: '重新载入',
    keepEditing: '保留',
    unsavedTitle: '有未保存的修改',
    unsavedBody: (n) => `有 ${n} 处未保存修改，是否先保存？`,
    saveAndContinue: '保存',
    discardChanges: '放弃',
    stay: '取消',
    cardConflict: '文件可能在别处被修改，也可能是刚才的保存已经生效。请确认如何处理草稿。',
    formatOnly: '仅修改格式',
    copyDrafts: '部分修改无法放回原处，已保留全部草稿。请先复制下方内容再重新载入，或取消并继续编辑。',
    conflictSaveTitle: '文件已更新',
    conflictSaveBody: '文件已在外部更新，未覆盖你的修改。',
    rebaseLatest: '在新版上保留草稿',
    discardAndReload: '放弃草稿并刷新',
    applyDirtyTitle: '应用修改建议？',
    applyDirtyBody: (n) => `应用将覆盖 ${n} 处未保存修改。`,
    applyAnyway: '继续应用',
    prog: {
      sending: () => '发送中…',
      sent: (t) => `等待 AI · ${t}`,
      queued: (t) => `排队中 · ${t}`,
      working: (t) => `处理中 · ${t}`,
      read: (t) => `处理中 · ${t}`,
      approval: () => '请在对话中确认',
      question: () => '请在对话中回复',
      ended: () => '未返回建议',
      failed: () => '出错，未返回建议',
      interrupted: () => '已中断',
      withdrawn: () => '已撤回',
      uncertain: () => '尚未确认送达，请在原对话核对，避免重复发送。',
      manual: () => '请粘贴到对话发送',
    },
    progLong: '· 去对话查看',
    elapsed: (s) => (s < 60 ? `${s} 秒` : s < 3600 ? `${Math.floor(s / 60)} 分 ${s % 60} 秒` : `${Math.floor(s / 3600)} 小时 ${Math.floor((s % 3600) / 60)} 分`),
  },
};

let T = TEXT.en;
const syncLang = () => { T = TEXT[P.lang] || TEXT.en; };
const IS_MAC = /Mac|iPhone|iPad|iPod/i.test(navigator.platform || navigator.userAgent || '');
const MOD_KEY = IS_MAC ? '⌘' : 'Ctrl+';
const SAVE_SHORTCUT = IS_MAC ? '⌘S' : 'Ctrl+S';

const ICONS = {
  spark: '<svg class="de-spark" viewBox="0 0 24 24" aria-hidden="true"><path d="M12 3l1.9 5.1L19 10l-5.1 1.9L12 17l-1.9-5.1L5 10l5.1-1.9L12 3z"/></svg>',
  left: '<svg viewBox="0 0 24 24" aria-hidden="true"><path d="M15 6l-6 6 6 6"/></svg>',
  right: '<svg viewBox="0 0 24 24" aria-hidden="true"><path d="M9 6l6 6-6 6"/></svg>',
  up: '<svg viewBox="0 0 24 24" aria-hidden="true"><path d="M6 15l6-6 6 6"/></svg>',
  down: '<svg viewBox="0 0 24 24" aria-hidden="true"><path d="M6 9l6 6 6-6"/></svg>',
  undo: '<svg viewBox="0 0 24 24" aria-hidden="true"><path d="M9 14L4 9l5-5"/><path d="M4 9h10.5a5.5 5.5 0 0 1 0 11H11"/></svg>',
  lock: '<svg viewBox="0 0 24 24" aria-hidden="true"><rect x="5" y="11" width="14" height="10" rx="2"/><path d="M8 11V7a4 4 0 0 1 8 0v4"/></svg>',
  alignLeft: '<svg viewBox="0 0 24 24" aria-hidden="true"><path d="M4 6h16M4 12h10M4 18h14"/></svg>',
  alignCenter: '<svg viewBox="0 0 24 24" aria-hidden="true"><path d="M4 6h16M7 12h10M5 18h14"/></svg>',
  alignRight: '<svg viewBox="0 0 24 24" aria-hidden="true"><path d="M4 6h16M10 12h10M6 18h14"/></svg>',
  save: '<svg viewBox="0 0 24 24" aria-hidden="true"><path d="M19 21H5a2 2 0 0 1-2-2V5a2 2 0 0 1 2-2h11l5 5v11a2 2 0 0 1-2 2z"/><polyline points="17 21 17 13 7 13 7 21"/><polyline points="7 3 7 8 15 8"/></svg>',
};

// ---- ui/doc/state.js

// DOM helpers, the editor's state, diff, status and dialog helpers, drafts and progress labels.
// Part of the Word and Excel editor: scripts/build.cjs joins ui/doc/*.js into one function, so
// these files share their variables.

// ------------------------------------------------------------------ DOM helpers
const undoBtn = document.getElementById('undo');
const exportBtn = document.getElementById('export');
const editorPane = document.getElementById('editor');
const modal = document.getElementById('modal');
const dialog = document.getElementById('dialog');

const { h } = window.OfficeEditorKit;

const iconEl = (name) => {
  const span = document.createElement('span');
  span.innerHTML = ICONS[name] || '';
  return span.firstElementChild;
};

const autoGrow = (area, maxH) => {
  if (!area) return;
  area.style.height = 'auto';
  const next = Math.max(area.scrollHeight, 26);
  area.style.height = `${maxH ? Math.min(next, maxH) : next}px`;
};

// Root container inside #viewer (all CSS is scoped to #docEditor).
const root = h('div', { id: 'docEditor', hidden: true });
const toolbarEl = h('div', { class: 'de-toolbar' });
const fmtSlotEl = h('div', { class: 'de-fmt-slot' });
const wordBarEl = h('div', { class: 'de-word-bar', hidden: true });
const excelFmtBarEl = h('div', { class: 'de-excel-fmt', hidden: true });
const toolbarActionsEl = h('div', { class: 'de-toolbar-actions' });
fmtSlotEl.append(wordBarEl, excelFmtBarEl);
toolbarEl.append(fmtSlotEl, toolbarActionsEl);

const excelBarEl = h('div', { class: 'de-excel-bar', hidden: true });
const bannersEl = h('div', { class: 'de-banners' });
const workspaceEl = h('div', { class: 'de-workspace' });
const aiEl = h('div', { class: 'de-ai' });
const excelFooterEl = h('div', { class: 'de-excel-footer', hidden: true });
const sheetTabsEl = h('div', { class: 'de-sheet-tabs', hidden: true });
const excelRangeSlotEl = h('div', { class: 'de-excel-range-slot', hidden: true });
const aiHeadEl = h('div', { class: 'de-ai-head', hidden: true });
excelFooterEl.append(sheetTabsEl, excelRangeSlotEl);
root.append(toolbarEl, excelBarEl, bannersEl, workspaceEl, aiEl, excelFooterEl);
els.viewer.append(root);

const docBarMetaEl = document.getElementById('docBarMeta');
const docBarAiEl = document.getElementById('docBarAi');

function updateScrollFade(el) {
  if (!el) return;
  const max = el.scrollWidth - el.clientWidth;
  el.classList.toggle('has-left', max > 2 && el.scrollLeft > 2);
  el.classList.toggle('has-right', max > 2 && el.scrollLeft < max - 2);
}

function syncOverflowFades() {
  requestAnimationFrame(() => {
    updateScrollFade(fmtSlotEl);
    updateScrollFade(sheetTabsEl);
  });
}

function wireHorizontalScroll(el) {
  el.addEventListener('wheel', (e) => {
    if (el.scrollWidth <= el.clientWidth + 1) return;
    if (Math.abs(e.deltaY) > Math.abs(e.deltaX)) {
      el.scrollLeft += e.deltaY;
      e.preventDefault();
    }
  }, { passive: false });
  el.addEventListener('scroll', () => updateScrollFade(el), { passive: true });
}
wireHorizontalScroll(fmtSlotEl);
wireHorizontalScroll(sheetTabsEl);
if (typeof ResizeObserver === 'function') {
  const fadeObserver = new ResizeObserver(() => {
    updateScrollFade(fmtSlotEl);
    updateScrollFade(sheetTabsEl);
  });
  fadeObserver.observe(fmtSlotEl);
  fadeObserver.observe(sheetTabsEl);
}

// ------------------------------------------------------------------ state
let active = false;
let docState = null;       // latest doc-state response
let currentUnit = null;    // latest doc-unit response
let currentUnitId = null;
let currentRange = DEFAULT_RANGE;
const sheetRanges = new Map(); // unitId -> last range string
const drafts = new Map();      // itemId -> draft string value
const formatDrafts = new Map(); // Word itemId -> Array<{ text, style }> rich-run formatting drafts
const cellStyleDrafts = new Map(); // Excel cellId -> { b?, i?, u?, sz?, f?, ha? }
let savedWordSel = null;       // { itemId, start, end } preserved across toolbar select focus
let selectedId = null;         // currently focused/selected paragraph or cell id
let editingCellId = null;      // Excel inline editing cell id
let cellPreEditVal = '';
let composer = null;           // { text, targetId, infoOpen }
const fallbacks = new Map();   // requestId -> { text, reason }
let focusRequestId = null;
let externalChanged = false;
let loadError = null;
let loadingUnit = false;
let saving = false;
let checkVersion = false;
let needsReload = false;
let undoing = false;
let exporting = false;
let asking = false;
const resolvingIds = new Set();
let pollTimer = 0;
let openSeq = 0;
let unitSeq = 0;
let modalOpenByUs = false;

// Saved original visibility of host elements we temporarily hide while open.
let savedStageHidden = false;
let savedZoomHidden = [false, false, false];

// References to live Word formatting toolbar elements.
let wordFontSelectEl = null;
let wordSizeSelectEl = null;
let wordBoldBtn = null;
let wordItalicBtn = null;
let wordUnderlineBtn = null;
let wordGrowBtn = null;
let wordShrinkBtn = null;

// References to live Excel formatting & formula bar elements to avoid clobbering focus on updates.
let excelFontSelectEl = null;
let excelSizeSelectEl = null;
let excelGrowBtn = null;
let excelShrinkBtn = null;
let excelBoldBtn = null;
let excelItalicBtn = null;
let excelUnderlineBtn = null;
let excelAlignBtns = {};
let rangeInputEl = null;
let rangeBarEl = null;
let rangeMetaEl = null;
let cellAddrEl = null;
let fxTagEl = null;
let formulaInputEl = null;
let lockTagEl = null;
let navButtons = {};

// ------------------------------------------------------------------ Diff helpers (the diff itself is in ui/shared/editor-kit.js)
const diffTokens = (a, b) => window.OfficeEditorKit.diffTokens(a, b, 360000);

function renderDiffContent(before, after) {
  const wrap = h('div', { class: 'de-diff-body' });
  if (!before && after) {
    wrap.append(
      h('div', { class: 'de-diff-line' }, h('span', { class: 'de-diff-empty', text: T.emptyVal }), ' → ', h('ins', { text: after })),
    );
    return wrap;
  }
  if (before && !after) {
    wrap.append(
      h('div', { class: 'de-diff-line is-gone' }, h('del', { text: before }), ' ', h('span', { class: 'de-diff-empty', text: T.clearedVal })),
    );
    return wrap;
  }
  // For formulas or heavy rewrites, stacked before/after is far easier to read than fragmented tokens.
  const isFormula = before.startsWith('=') || after.startsWith('=');
  const parts = isFormula ? null : diffTokens(before, after);
  const kept = parts ? parts.filter(([k]) => k === 'eq').reduce((sum, [, s]) => sum + s.trim().length, 0) : 0;
  if (isFormula || kept < 0.4 * Math.max(before.trim().length, after.trim().length)) {
    wrap.append(
      h('div', { class: 'de-diff-line is-gone' }, h('del', { text: before })),
      h('div', { class: 'de-diff-line' }, h('ins', { text: after })),
    );
    return wrap;
  }
  const line = h('div', { class: 'de-diff-line' });
  for (const [kind, text] of parts) {
    line.append(kind === 'eq' ? text : h(kind, { text }));
  }
  wrap.append(line);
  return wrap;
}

// ------------------------------------------------------------------ Status & Dialog helpers
function status(text, error, action, ttlMs) {
  const ttl = ttlMs !== undefined ? ttlMs : (!error && text ? (action ? 8000 : 4000) : 0);
  P.setStatus(text, error, ttl);
  if (action && els.status) {
    els.status.append(h('button', { type: 'button', onclick: action.run, text: action.label }));
  }
}

function closeModal() {
  modalOpenByUs = false;
  modal.hidden = true;
  dialog.classList.remove('wide');
  dialog.replaceChildren();
}

function dialogAsk(title, body, buttons) {
  return new Promise((resolve) => {
    modalOpenByUs = true;
    dialog.classList.remove('wide');
    dialog.replaceChildren(
      h('p', { class: 't', text: title }),
      typeof body === 'string' ? h('p', { text: body }) : body,
      h('div', { class: 'actions' }, buttons.map((b) => h('button', {
        type: 'button',
        class: b.primary ? 'primary' : '',
        'data-cancel': b.cancel ? '' : undefined,
        text: b.label,
        onclick: () => { closeModal(); resolve(b.value); },
      }))),
    );
    modal.hidden = false;
    const focusTarget = dialog.querySelector('button.primary') || dialog.querySelector('button');
    if (focusTarget) focusTarget.focus();
  });
}

async function copyText(text) {
  try {
    await navigator.clipboard.writeText(text);
    status(T.copied);
    return true;
  } catch {
    status(T.copyFailed);
    return false;
  }
}

// ------------------------------------------------------------------ Model & Draft helpers
const docIdOf = () => (docState && docState.docId) || (P.doc && P.doc.docId);
const isWord = () => (docState && docState.kind === 'word') || (currentUnit && currentUnit.kind === 'word');
const isExcel = () => (docState && docState.kind === 'excel') || (currentUnit && currentUnit.kind === 'excel');
const isWritable = () => Boolean(docState && !docState.readOnly && !needsReload);
// A file without a local task (global Office panel or shared from another computer).
const isRemote = () => Boolean((docState && docState.remote) || (P.embed && P.embed.kind === 'remote-ppt'));
// The global Office panel can still ask the AI: the plugin hands the file to a new task.
const aiOff = () => isRemote() && !(docState && docState.panelAi === true);
// A file shared from another computer over device sync.
const isShared = () => Boolean(docState && docState.shared);
const canAsk = () => isWritable() && !aiOff();

// The Word page view shows the whole document as one unit; the AI works on docState.sections of it.
function unitById(id) {
  if (!docState) return null;
  return (docState.units || []).find((u) => u.id === id)
    || (docState.sections || []).find((u) => u.id === id)
    || (currentUnit && currentUnit.units || []).find((u) => u.id === id) || null;
}

/** The AI section matching `id` (prefers sections over the page view that starts at the same id). */
function sectionById(id) {
  if (!docState) return null;
  return (docState.sections || []).find((u) => u.id === id)
    || (currentUnit && currentUnit.units || []).find((u) => u.id === id)
    || (docState.units || []).find((u) => u.id === id) || null;
}

/** The section an AI request without a chosen paragraph works on. */
function askScopeId() {
  return isWord() ? sectionOf(selectedId || visibleItemId()) : currentUnitId;
}

/** Whether the shown page view (or Excel range) holds section `unitId`. */
function coversUnit(unitId) {
  if (!currentUnit) return false;
  return currentUnit.id === unitId || Boolean(currentUnit.units && currentUnit.units.some((u) => u.id === unitId));
}

/** The AI's section holding Word paragraph `itemId` (the shown unit for Excel). */
function sectionOf(itemId) {
  const list = currentUnit && currentUnit.units;
  if (!isWord() || !list || !list.length) return currentUnit && currentUnit.id;
  const n = Number(String(itemId || '').slice(1));
  return (list.find((u) => n >= u.start && n <= u.end) || list[0]).id;
}

const itemIndexes = new WeakMap(); // items array -> Map of id to item
function itemById(id) {
  const items = currentUnit && currentUnit.items;
  if (!items) return null;
  if (!itemIndexes.has(items)) itemIndexes.set(items, new Map(items.map((it) => [it.id, it])));
  return itemIndexes.get(items).get(id) || null;
}

function valueOf(id) {
  if (drafts.has(id)) return drafts.get(id);
  const it = itemById(id);
  return it ? it.value : '';
}

const dirtyItems = () => new Set([...drafts.keys(), ...formatDrafts.keys(), ...cellStyleDrafts.keys()]);
const dirtyItemCount = () => dirtyItems().size;
function isItemDirty(id) {
  return drafts.has(id) || formatDrafts.has(id) || cellStyleDrafts.has(id);
}
function clearAllDrafts() {
  clearTimeout(autoTimer); autoTimer = null; composing = false;
  checkVersion = false;
  drafts.clear();
  formatDrafts.clear();
  cellStyleDrafts.clear();
}

function setDraft(id, nextValue) {
  const it = itemById(id);
  if (!it || !it.editable) return;
  P.embed?.changed?.();
  queuePartnerSave();
  const normalized = String(nextValue ?? '');
  if (normalized === it.value) drafts.delete(id);
  else drafts.set(id, normalized);
  renderToolbar();
  syncWorkspaceMarks();
  syncAiDraftHint();
}

function scopeText(unitId, range) {
  // Paragraphs carry no numbers on the page: name a part of a Word document by its pages.
  const pages = isWord() && pagesOfSection(unitId || askScopeId());
  if (pages) return T.onPages(pages);
  const u = (isWord() ? sectionById : unitById)(unitId || currentUnitId);
  const label = (u && u.label) || (currentUnit && currentUnit.label) || unitId || '';
  if (isExcel() && (range || (currentUnit && currentUnit.range))) {
    return `${label} · ${range || currentUnit.range}`;
  }
  return label;
}

/** How a paragraph or cell is named to the user: a Word paragraph by its number and first words. */
function itemLabel(id, short) {
  if (!isWord()) return T.targetLabel(id);
  const n = Number(String(id || '').slice(1)) || id;
  const text = !short && itemById(id) ? valueOf(id).trim() : '';
  const words = [...text];
  return T.paraLabel(n, words.length > 12 ? `${words.slice(0, 12).join('')}…` : text);
}

function activeTargetId() {
  if (!selectedId) return null;
  const it = itemById(selectedId);
  return it && it.editable ? it.id : null;
}

function rangeContains(outerStr, innerStr) {
  if (!outerStr || !innerStr) return false;
  const o = parseExactRange(outerStr);
  const i = parseExactRange(innerStr);
  return i.start.col >= o.start.col && i.end.col <= o.end.col && i.start.row >= o.start.row && i.end.row <= o.end.row;
}

function rangesOverlap(aStr, bStr) {
  if (!aStr || !bStr) return false;
  const a = parseExactRange(aStr);
  const b = parseExactRange(bStr);
  return a.start.col <= b.end.col && a.end.col >= b.start.col && a.start.row <= b.end.row && a.end.row >= b.start.row;
}

/** Valid AI range (<= 12 cols x 30 rows) inside the current Excel viewport, centered on targetId. */
function excelAiRange(targetId) {
  const cur = (currentUnit && currentUnit.range) || currentRange || DEFAULT_RANGE;
  const { start, end } = parseExactRange(cur);
  const cols = end.col - start.col + 1;
  const rows = end.row - start.row + 1;
  if (cols <= AI_MAX_COLS && rows <= AI_MAX_ROWS) return cur;
  const focus = parseCellAddr(targetId || selectedId) || start;
  const c1 = Math.max(start.col, Math.min(focus.col - Math.floor(AI_MAX_COLS / 2), end.col - AI_MAX_COLS + 1));
  const c2 = Math.min(end.col, c1 + AI_MAX_COLS - 1);
  const r1 = Math.max(start.row, Math.min(focus.row - Math.floor(AI_MAX_ROWS / 2), end.row - AI_MAX_ROWS + 1));
  const r2 = Math.min(end.row, r1 + AI_MAX_ROWS - 1);
  return formatRange(c1, r1, c2, r2);
}

function proposedItemIds() {
  const set = new Set();
  if (!docState || !currentUnit) return set;
  for (const r of docState.requests || []) {
    if (r.status !== 'proposed' || !r.proposal) continue;
    if (!coversUnit(r.unitId)) continue;
    if (isExcel() && r.range && currentUnit.range && !rangesOverlap(currentUnit.range, r.range)) continue;
    for (const ch of r.proposal.changes || []) set.add(ch.id);
  }
  return set;
}

function requestMatchesCurrent(r) {
  if (!currentUnit) return false;
  if (!coversUnit(r.unitId)) return false;
  if (isExcel() && r.range && currentUnit.range) {
    return rangesOverlap(currentUnit.range, r.range);
  }
  return true;
}

// ------------------------------------------------------------------ Progress helpers (aligned with ui/deck/slides.js)
function phaseOf(r) {
  const p = r.progress;
  if (!p) return null;
  if (p.phase === 'ended') {
    if (p.outcome === 'failed') return 'failed';
    if (p.outcome === 'interrupted' || p.outcome === 'cancelled') return 'interrupted';
    return 'ended';
  }
  return p.phase;
}

const isStuckPhase = (phase) => ['ended', 'failed', 'interrupted', 'withdrawn'].includes(phase);

function progressText(r) {
  const phase = phaseOf(r);
  if (!phase || !T.prog[phase]) return T.waitingNote;
  const key = phase === 'working' && r.progress && r.progress.read ? 'read' : phase;
  const seconds = r.progress && r.progress.since ? Math.max(0, Math.round((Date.now() - r.progress.since) / 1000)) : 0;
  const text = T.prog[key](T.elapsed(seconds));
  return ['sent', 'queued', 'working'].includes(phase) && seconds > 600 ? `${text} ${T.progLong}` : text;
}

function refreshProgressLabels() {
  for (const el of root.querySelectorAll('[data-doc-progress]')) {
    const request = docState.requests.find((r) => r.requestId === el.dataset.docProgress);
    if (request) el.textContent = progressText(request);
  }
}

// ---- ui/doc/data.js

// Reading and writing through the logic page: load, save (and its conflicts), revert, undo, download.
// Part of the Word and Excel editor: scripts/build.cjs joins ui/doc/*.js into one function, so
// these files share their variables.

// Keep the active input and selection in place while the other computer writes the file.
let autoTimer, composing = false, autoWrite;
function queuePartnerSave() {
  clearTimeout(autoTimer);
  if (!active || !isShared() || composing || !isWritable()) return;
  const unit = currentUnit;
  autoTimer = setTimeout(() => {
    if (unit === currentUnit && !saving && !undoing && !loadingUnit && !modalOpenByUs &&
        !externalChanged && !composing && dirtyItemCount()) saveEdits({ automatic: true });
  }, 900);
}
root.addEventListener('compositionstart', () => { composing = true; clearTimeout(autoTimer); });
root.addEventListener('compositionend', () => { composing = false; queuePartnerSave(); });

async function savePartnerEdits(target, unit, edits) {
  const sent = edits.map(edit => ({ edit, runs: isWord() && currentRunsOf(itemById(edit.id)), format: formatDrafts.get(edit.id) }));
  saving = true;
  renderToolbar(); P.renderChrome();
  status(T.saving, false, null, 0);
  try {
    const result = await sendEdits(target, unit, edits);
    if (!active || currentUnit !== unit || docIdOf() !== target.docId) return true;
    unit.version = docState.version = result.version;
    if (result.undo) docState.undo = { id: result.undo, unitId: unit.id };
    docState.editing = result.editing;
    if (docState.saveTo) docState.saveTo.exists = true;
    for (const { edit, runs, format } of sent) {
      const { id, value, style } = edit;
      const item = itemById(id);
      // Read before changing the baseline. The user may have typed the old value again.
      const now = valueOf(id);
      if (runs) item.savedRuns = runs;
      if (style) item.savedStyle = { ...item.savedStyle, ...style };
      if (isExcel() && item.look && item.value !== value) { delete item.look.d; delete item.look.r; }
      item.value = value;
      if (now === value) drafts.delete(id);
      else drafts.set(id, now);
      if (formatDrafts.get(id) === format) formatDrafts.delete(id);
      if (cellStyleDrafts.get(id) === style) cellStyleDrafts.delete(id);
    }
    syncWorkspaceMarks(); syncAiDraftHint();
    if (dirtyItemCount()) { queuePartnerSave(); status(T.unsaved(dirtyItemCount())); }
    else status(T.saved(docState.saveTo?.name || result.editing));
    return true;
  } catch (error) {
    clearTimeout(autoTimer);
    if (currentUnit === unit) {
      if (error.code === 'VERSION_CONFLICT') { externalChanged = true; renderBanners(); }
      status(error.message || P.t.failed, true);
    }
    return false;
  } finally {
    saving = false;
    autoWrite = null;
    if (active) { renderToolbar(); P.renderChrome(); }
  }
}

// ------------------------------------------------------------------ Draft protection
async function confirmDiscardDrafts(options) {
  if (autoWrite && !await autoWrite) return false;
  if (saving || undoing) return false;
  const opts = options || {};
  if (autoTimer && isShared() && dirtyItemCount() && !externalChanged && !composing && opts.allowSave !== false && isWritable()) {
    if (await saveEdits({ automatic: true })) return dirtyItemCount() === 0;
  }
  const count = dirtyItemCount();
  if (count === 0) return true;
  const buttons = [];
  if (opts.allowSave !== false && isWritable()) {
    buttons.push({ label: T.saveAndContinue, value: 'save', primary: true });
  }
  buttons.push({ label: opts.discardLabel || T.discardChanges, value: 'discard', primary: buttons.length === 0 });
  buttons.push({ label: T.stay, value: 'stay', cancel: true });

  const choice = await dialogAsk(
    opts.title || T.unsavedTitle,
    opts.body || T.unsavedBody(count),
    buttons,
  );
  if (choice === 'stay') return false;
  if (choice === 'save') {
    return await saveEdits();
  }
  clearAllDrafts();
  externalChanged = false;
  renderToolbar();
  syncWordFormatBar();
  return true;
}

window.addEventListener('beforeunload', (e) => {
  if (active && dirtyItemCount() > 0) {
    e.preventDefault();
    e.returnValue = '';
  }
});

// ------------------------------------------------------------------ Backend API calls
async function loadState(docId) {
  const id = docId || docIdOf();
  const valid = P.guardEdit();
  const next = await P.ask('doc-state', { docId: id });
  if (!active || docIdOf() !== id || !valid()) return null;
  docState = next.kind === 'word' ? wholeDocument(next) : next;
  P.setDoc({
    docId: next.docId,
    name: next.name,
    path: next.path,
    kind: next.kind,
    editor: next.kind,
    editable: true,
  });
  return next;
}

/** Word shows every page view of the document together, as one unit. */
function wholeDocument(state) {
  const id = state.units[0] ? state.units[0].id : 'w1';
  return { ...state, sections: state.sections || state.units, views: state.units, units: [{ id, label: T.wholeDoc }], lastUnitId: id };
}

/** Put the page views of a document together: their formatting tables are numbered per view. */
function joinViews(models) {
  const [first] = models;
  if (models.length === 1 || !models.every((m) => m.look)) {
    return { ...first, items: models.flatMap((m) => m.items), units: models.flatMap((m) => m.units || []) };
  }
  const runs = [];
  const paras = [];
  const sections = new Map();
  const items = [];
  for (const model of models) {
    const runAt = runs.length;
    const paraAt = paras.length;
    runs.push(...model.look.runs);
    paras.push(...model.look.paras.map((p) => ({ ...p, m: p.m + runAt })));
    for (const section of model.look.sections || []) sections.set(section.at, section);
    for (const item of model.items) {
      const { look } = item;
      items.push(!look ? item : { ...item, look: {
        ...look, p: look.p + paraAt,
        ...(look.l ? { l: { ...look.l, s: look.l.s + runAt } } : {}),
        ...(look.r ? { r: look.r.map((r) => (r.s === undefined ? r : { ...r, s: r.s + runAt })) } : {}),
      } });
    }
  }
  return { ...first, items, units: models.flatMap((m) => m.units || []), look: {
    ...first.look, runs, paras, tables: Object.assign({}, ...models.map((m) => m.look.tables)),
    ...(sections.size ? { sections: [...sections.values()].sort((a, b) => a.at - b.at) } : {}),
  } };
}

/** The shown Excel range, or the whole Word document read view by view from one version of the file. */
async function readUnit(docId, unitId, range, remember) {
  const ask = (id, keep) => P.ask('doc-unit', { docId, unitId: id, ...(range ? { range } : {}), remember: Boolean(keep) });
  if (!isWord()) return ask(unitId, remember);
  for (let attempt = 0; ; attempt++) {
    const views = (docState && docState.views) || [];
    const number = (id) => Number(String(id).slice(1));
    // Remembering names the section wanted, in the view that holds it.
    const holder = views.findLast((v) => number(v.id) <= number(unitId));
    const read = (view) => (remember && view === holder ? ask(unitId, true) : ask(view.id, false));
    if (!views.length) return ask(unitId, remember);
    const models = [await read(views[0])];
    if (isShared()) for (const view of views.slice(1)) models.push(await read(view));
    else models.push(...await Promise.all(views.slice(1).map(read)));
    const whole = models.every((m) => m.version === models[0].version)
      && models.reduce((n, m) => n + m.items.length, 0) === (models[0].paragraphCount ?? models[0].items.length);
    if (whole) return joinViews(models);
    // Saved elsewhere while it was read: start over from the current list of views.
    if (attempt === 2) throw new Error(P.t.failed);
    if (docIdOf() !== docId || !await loadState(docId)) return null;
  }
}

async function loadUnit(unitId, range, opts) {
  const options = opts || {};
  const valid = P.guardEdit(true);
  const mine = ++unitSeq;
  const id = docIdOf();
  const targetUnit = unitId || currentUnitId || (docState && docState.lastUnitId) || (docState && docState.units[0] && docState.units[0].id);
  if (!targetUnit) return false;
  const targetRange = isExcel() ? (range || sheetRanges.get(targetUnit) || undefined) : undefined;

  loadingUnit = true;
  loadError = null;
  editingCellId = null;
  renderToolbar();
  // A Word document stays on screen while it reloads, so the reader keeps their place.
  if (!currentUnit || !(P.embed?.standalone || isWord())) renderWorkspaceLoading();
  P.renderChrome();

  try {
    const model = options.model || await readUnit(id, targetUnit, targetRange, options.remember);
    if (!model || !active || !valid() || mine !== unitSeq || docIdOf() !== id) return false;
    const switchedUnit = Boolean(currentUnitId && currentUnitId !== model.id);
    currentUnit = model;
    if (needsReload) { needsReload = false; root.inert = saving; }
    currentUnitId = model.id;
    if (model.kind === 'excel') {
      currentRange = model.range || targetRange || DEFAULT_RANGE;
      sheetRanges.set(model.id, currentRange);
    }
    if (!options.keepDrafts) clearAllDrafts();
    externalChanged = false;
    loadError = null;

    // Pick selection: explicit focusId, keep existing on same unit, else first item.
    if (options.focusId && model.items.some((it) => it.id === options.focusId)) {
      selectedId = options.focusId;
    } else if (switchedUnit || !selectedId || !model.items.some((it) => it.id === selectedId)) {
      // A page starts with nothing selected; a sheet starts on its first cell.
      const firstEditable = model.items.find((it) => it.editable);
      selectedId = model.kind === 'word' ? null : (firstEditable || model.items[0] || {}).id || null;
    }
    if (composer && composer.targetId && !model.items.some((it) => it.id === composer.targetId && it.editable)) {
      composer.targetId = null;
    }
    return true;
  } catch (error) {
    if (!active || !valid() || mine !== unitSeq) return false;
    loadError = (error && error.message) || P.t.failed;
    status(loadError, true);
    return false;
  } finally {
    if (mine === unitSeq) {
      loadingUnit = false;
      if (active && valid()) renderAll({ rebuildWorkspace: true });
    }
  }
}

function sendEdits(target, unit, edits) {
  return P.ask('doc-save', { ...target, baseVersion: unit.version, edits });
}

function saveEdits(options) {
  if (!P.embed?.standalone) return writeEdits(options);
  const key = JSON.stringify([currentUnitId, currentRange, [...drafts], [...formatDrafts], [...cellStyleDrafts]]);
  return P.embed.trackSave(key, () => writeEdits(options), options?.automatic);
}

async function writeEdits(options) {
  const opts = options || {};
  if (!active || !docState || !currentUnit || saving) return false;
  if (!isWritable()) {
    status(T.readOnly, true);
    return false;
  }
  const background = opts.automatic && isShared();
  clearTimeout(autoTimer); autoTimer = null;
  if (!background) commitActiveCellEdit(false);
  const edits = [];
  for (const id of dirtyItems()) {
    const orig = itemById(id);
    if (!orig || !orig.editable) continue;
    const hasFormat = isWord() && formatDrafts.has(id);
    const hasCellStyle = isExcel() && cellStyleDrafts.has(id);
    const rawRuns = hasFormat ? formatDrafts.get(id) : null;
    const rawVal = hasFormat ? rawRuns.map((r) => r.text).join('') : drafts.get(id);
    const val = rawVal !== undefined ? rawVal : orig.value;
    if (!hasFormat && !hasCellStyle && orig.value === val) continue;
    if (val.length > MAX_VALUE_LEN) {
      status(`${id}: ${T.tooLong}`, true);
      if (!opts.automatic && P.embed?.editing !== false) focusItem(id);
      return false;
    }
    if (isExcel() && /^=\s*$/.test(val)) {
      status(`${id}: ${T.emptyFormula}`, true);
      if (!opts.automatic && P.embed?.editing !== false) focusItem(id);
      return false;
    }
    const cleanVal = isWord() ? val.replace(/[\r\n\t]+/g, ' ') : val;
    if (hasFormat) {
      const cleanedRuns = serializeRunsForSave(rawRuns.map((r) => ({ ...r, text: r.text.replace(/[\r\n\t]+/g, ' ') })));
      edits.push({ id, value: cleanVal, runs: cleanedRuns });
    } else if (hasCellStyle) {
      edits.push({ id, value: cleanVal, style: cellStyleDrafts.get(id) });
    } else {
      edits.push({ id, value: cleanVal });
    }
  }
  if (!edits.length) {
    clearAllDrafts();
    renderToolbar();
    syncWordFormatBar();
    syncWorkspaceMarks();
    if (opts.announceNoop) status(T.alreadySaved, false, null, 2000);
    return true;
  }

  const card = P.embed?.standalone;
  const target = { docId: docIdOf(), unitId: currentUnit.id, ...(isExcel() ? { range: currentUnit.range } : {}) };
  if (background) return autoWrite = savePartnerEdits(target, currentUnit, edits);
  const original = currentUnit;
  let written = false;
  let reloadTurn;

  // The response replaces the workspace. Do not let input made in flight be
  // silently discarded when the saved revision arrives.
  saving = true;
  root.inert = true;
  renderToolbar();
  syncWordFormatBar();
  status(T.saving, false, null, 0);
  try {
    if (card && checkVersion) {
      // The original section or worksheet may no longer exist.
      const latest = await P.ask('doc-state', { docId: target.docId });
      if (currentUnit !== original) return false;
      if (latest.version !== original.version) {
        if (!opts.automatic && P.embed.editing) await handleSaveConflict();
        else status(T.cardConflict, true);
        return false;
      }
    }
    const result = await sendEdits(target, original, edits);
    written = true;
    if (card) {
      P.embed.saved(result.editing || docState.saveTo?.name);
      needsReload = true;
    }
    clearAllDrafts();
    externalChanged = false;
    if (card && !P.embed.editing) return true;
    reloadTurn = P.guardEdit();
    const scroll = [workspaceEl.scrollLeft, workspaceEl.scrollTop];
    await loadState();
    if (!reloadTurn()) return true;
    const loaded = await loadUnit(target.unitId, target.range, { remember: false });
    if (!reloadTurn()) return true;
    if (card && !loaded) throw new Error(T.reloadFailed);
    if (card) workspaceEl.scrollTo(...scroll);
    status(T.saved(result.editing || docState?.editing || ''), false, docState?.undo ? { label: T.undo, run: undo } : null);
    return true;
  } catch (error) {
    if (card && written) {
      if (reloadTurn?.()) {
        status(T.reloadFailed, true, { label: P.t.refresh, run: reload });
      }
      return true;
    }
    if (card && ['SAVE_UNKNOWN', 'VERSION_CONFLICT'].includes(error.code)) checkVersion = true;
    if (card && !P.embed.editing) return false;
    if (error.code === 'VERSION_CONFLICT' && !opts.automatic) {
      status('');
      await handleSaveConflict();
      return false;
    }
    status(error.message || P.t.failed, true);
    if (!card) { await loadState().catch(() => {}); renderAll(); }
    return false;
  } finally {
    saving = false;
    root.inert = needsReload;
    if (active) {
      P.renderChrome();
      renderToolbar();
      syncWordFormatBar();
      // Reopened while the previous turn was reloading. Fetch a fresh
      // model for this turn before allowing the next input.
      if (needsReload && P.embed?.editing && reloadTurn && !reloadTurn()) reload();
    }
  }
}

// Restoring drafts is all-or-nothing. Keep both the displayed model and the
// draft maps until the user has a complete, editable destination.
async function restoreDrafts(valid) {
  const ids = [...dirtyItems()];
  const model = await readUnit(docIdOf(), currentUnitId, isExcel() ? currentRange : undefined, false).catch(() => null);
  if (!valid()) return;
  const sameLocation = model && (isWord()
    ? Number.isInteger(model.paragraphCount) && model.paragraphCount === currentUnit.paragraphCount
    : Array.isArray(currentUnit.sheets) && Array.isArray(model.sheets) &&
      model.id === currentUnit.id && model.label === currentUnit.label);
  if (sameLocation && ids.every(id => {
    const latest = model.items.find(item => item.id === id);
    return latest?.editable && latest.value === itemById(id)?.value;
  })) {
    // The sheet list and cells must come from the same workbook revision.
    if (isExcel()) docState.units = model.sheets;
    if (!await loadUnit(model.id, model.range, { model, keepDrafts: true }) || !valid()) return;
    checkVersion = false;
    P.embed?.draftsRestored?.();
    status(T.unsaved(ids.length));
    return;
  }
  const list = ids.map(id => id + '  ' + (drafts.has(id) ? valueOf(id) : T.formatOnly)).join('\n');
  const choice = await dialogAsk(T.conflictSaveTitle, h('div', {}, h('p', { text: T.copyDrafts }),
    h('textarea', { readonly: true, rows: 6, text: list, 'aria-label': T.unsaved(ids.length) })), [
    { label: T.discardAndReload, value: 'reload' }, { label: T.cancel, value: 'cancel', cancel: true },
  ]);
  if (valid() && choice === 'reload') await reloadConflict(valid);
}

async function reloadConflict(valid) {
  await loadState().catch(() => {});
  if (!valid()) return;
  const unit = !P.embed?.standalone || docState.units.some(u => u.id === currentUnitId) ? currentUnitId : docState.units[0]?.id;
  if (unit && await loadUnit(unit, isExcel() ? currentRange : undefined, { remember: false })) status(T.changedOutside);
}

async function handleSaveConflict() {
  const valid = P.guardEdit(true);
  status('');
  const choice = await dialogAsk(T.conflictSaveTitle, P.embed?.standalone ? T.cardConflict : T.conflictSaveBody, [
    { label: T.rebaseLatest, value: 'rebase', primary: true },
    { label: T.discardAndReload, value: 'reload' },
    { label: T.cancel, value: 'cancel', cancel: true },
  ]);
  if (!valid()) return;
  if (choice === 'cancel') {
    externalChanged = true;
    renderBanners();
    return;
  }
  if (choice === 'reload') return reloadConflict(valid);
  return restoreDrafts(valid);
}

async function revertAllDrafts() {
  if (!dirtyItemCount()) return;
  commitActiveCellEdit(false);
  clearAllDrafts();
  renderAll({ rebuildWorkspace: true });
  status(T.reverted);
}

async function undo() {
  if (!active || !docState || !isWritable() || !docState.undo || undoing) return;
  if (!await confirmDiscardDrafts({ allowSave: false })) return;
  const valid = P.guardEdit(true);
  undoing = true;
  root.inert = true;
  P.renderChrome();
  try {
    const r = await P.ask('doc-undo', { docId: docIdOf(), ...(docState.undo.id ? { undoId: docState.undo.id } : {}) });
    if (!valid()) return;
    await loadState();
    if (!valid()) return;
    const targetUnit = (r && r.unitId) || currentUnitId;
    const targetRange = isExcel() ? ((r && r.range) || currentRange) : undefined;
    await loadUnit(targetUnit, targetRange, { remember: true });
    if (!valid()) return;
    const u = unitById(targetUnit);
    status(T.undone(isWord() ? scopeText(targetUnit) : u ? u.label : ''));
  } catch (error) {
    if (!valid()) return;
    status((error && error.message) || P.t.failed, true);
    await loadState().catch(() => {});
    if (valid()) renderAll();
  } finally {
    undoing = false;
    root.inert = false;
    if (active) P.renderChrome();
  }
}

async function exportDocument() {
  if (!active || !docState || exporting) return;
  const docId = docIdOf();
  const kind = docState.kind;
  exporting = true;
  P.renderChrome();
  try {
    let offset = 0;
    const parts = [];
    let info = null;
    status(T.exporting(docState.editing || docState.path || docState.name || ''), false, null, 0);
    do {
      const r = await P.ask('doc-export', { docId, offset, ...(info ? { baseVersion: info.version } : {}) });
      info = info || r;
      const bin = atob(r.data || '');
      const bytes = new Uint8Array(bin.length);
      for (let i = 0; i < bin.length; i++) bytes[i] = bin.charCodeAt(i);
      parts.push(bytes);
      offset = r.next;
    } while (offset);
    const mime = kind === 'excel'
      ? 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
      : 'application/vnd.openxmlformats-officedocument.wordprocessingml.document';
    if (P.embed && P.embed.download) {
      let bin = '';
      for (const part of parts) {
        for (let i = 0; i < part.length; i += 0x8000) {
          bin += String.fromCharCode.apply(null, part.subarray(i, i + 0x8000));
        }
      }
      const saved = await P.embed.download(info.name, btoa(bin), mime);
      status(saved ? T.exported(info.name) : T.exportNoDownload(info.path));
      return;
    }
    const blob = new Blob(parts, { type: mime });
    const url = URL.createObjectURL(blob);
    const a = h('a', { href: url, download: info.name });
    document.body.append(a);
    try {
      a.click();
      status(T.exported(info.name));
    } catch {
      status(T.exportNoDownload(info.path));
    }
    a.remove();
    setTimeout(() => URL.revokeObjectURL(url), 60000);
  } catch (error) {
    status((error && error.message) || P.t.failed, true);
  } finally {
    exporting = false;
    if (active) P.renderChrome();
  }
}

// ---- ui/doc/requests.js

// AI requests (ask, cancel, apply, discard, follow up) and polling for changes.
// Part of the Word and Excel editor: scripts/build.cjs joins ui/doc/*.js into one function, so
// these files share their variables.

// ------------------------------------------------------------------ AI requests
function openComposer(overrideTargetId) {
  if (!canAsk() || !currentUnit) return;
  let targetId = overrideTargetId !== undefined ? overrideTargetId : activeTargetId();
  if (targetId) {
    const it = itemById(targetId);
    if (!it || !it.editable) targetId = null;
  }
  composer = {
    text: (composer && composer.text) || '',
    targetId: targetId || null,
  };
  renderAiDock();
  const area = aiEl.querySelector('.de-ask-area');
  if (area) {
    area.focus();
    autoGrow(area, 140);
  }
}

async function sendAsk(custom) {
  if (!active || !currentUnit || asking) return;
  const instruction = String((custom ? custom.instruction : composer && composer.text) || '').trim();
  if (!instruction) return;
  if (dirtyItemCount() && !await saveEdits()) return;
  const targetId = custom ? (custom.targetId || null) : (composer && composer.targetId) || null;
  const validTarget = targetId && itemById(targetId) && itemById(targetId).editable ? targetId : null;

  const valid = P.guardEdit();
  asking = true;
  renderAiDock();
  status(T.sending, false, null, 0);
  try {
    const r = await P.ask('doc-ask', {
      docId: docIdOf(),
      // The AI works on one section: the one holding the paragraph (or a <=12x30 Excel range).
      unitId: validTarget ? sectionOf(validTarget) : askScopeId(),
      ...(isExcel() ? { range: excelAiRange(validTarget || selectedId) } : {}),
      baseVersion: currentUnit.version,
      instruction,
      ...(validTarget ? { targetId: validTarget } : {}),
    });
    if (!valid()) return;
    if (!custom) composer = null;
    status('');
    if (r.selected) status(P.lang === 'zh' ? '选区已准备好，请在目标伙伴对话说「修改我选好的内容」。' : 'Ask your partner to edit the selected content in their conversation.', false, null, 0);
    if (!r.sent && r.fallback) {
      fallbacks.set(r.request.requestId, { text: r.fallback.text, reason: r.fallback.reason });
      copyText(r.fallback.text);
    }
    pollStep = 0;
    focusRequestId = r.request.requestId;
    await loadState();
    if (!valid()) return;
    renderAll();
    schedulePoll();
  } catch (error) {
    if (!valid()) return;
    if (error && error.code === 'VERSION_CONFLICT') {
      status(error.message, true);
      if (!dirtyItemCount()) {
        await loadState().catch(() => {});
        if (!valid() || dirtyItemCount()) return;
        await loadUnit(currentUnitId, isExcel() ? currentRange : undefined, { remember: false });
      } else {
        externalChanged = true;
        renderBanners();
      }
    } else {
      status((error && error.message) || P.t.failed, true);
    }
  } finally {
    asking = false;
    if (active) renderAiDock();
  }
}

async function cancelRequest(r) {
  try {
    await P.ask('doc-cancel', { docId: docIdOf(), requestId: r.requestId });
  } catch (error) {
    status((error && error.message) || P.t.failed, true);
  }
  fallbacks.delete(r.requestId);
  await loadState().catch(() => {});
  renderAll();
}

async function resolveRequest(r, action) {
  if (resolvingIds.has(r.requestId) || saving) return;
  if (action === 'apply') {
    if (!isWritable()) {
      status(T.readOnly, true);
      return;
    }
    if (dirtyItemCount() > 0) {
      const ok = await confirmDiscardDrafts({
        allowSave: false,
        title: T.applyDirtyTitle,
        body: T.applyDirtyBody(dirtyItemCount()),
        discardLabel: T.applyAnyway,
      });
      if (!ok) return;
    }
  }
  const valid = P.guardEdit();
  const unchanged = P.guardEdit(true);
  const applying = action === 'apply' && isShared();
  if (applying) root.inert = true;
  let saved;
  resolvingIds.add(r.requestId);
  renderAiDock();
  if (action === 'apply') status(T.applying, false, null, 0);
  try {
    await P.ask('doc-resolve', { docId: docIdOf(), requestId: r.requestId, action });
    if (!valid()) return;
    if (applying) {
      saved = T.saved(docState.saveTo?.name || docState.name);
      status(saved);
    }
    fallbacks.delete(r.requestId);
    await loadState();
    if (!valid()) return;
    if (action === 'apply') {
      if (!unchanged()) {
        externalChanged = true;
        renderAll();
        status(T.externalDirty);
        return;
      }
      clearAllDrafts();
      const targetRange = isExcel() ? (rangeContains(currentRange, r.range) ? currentRange : (r.range || currentRange)) : undefined;
      await loadUnit(r.unitId, targetRange, { remember: true });
      if (!valid()) return;
      status(saved || T.applied(scopeText(r.unitId, r.range)), false, docState && docState.undo ? { label: T.undo, run: undo } : null);
    } else {
      renderAll();
      status(T.discarded);
    }
  } catch (error) {
    if (!valid()) return;
    await loadState().catch(() => {});
    if (!valid()) return;
    renderAll();
    status(saved ? saved + ' · ' + T.reloadFailed : (error && error.message) || P.t.failed, true);
  } finally {
    if (applying) root.inert = false;
    resolvingIds.delete(r.requestId);
    if (active) renderAiDock();
  }
}

async function regenerateRequest(r) {
  if (!isWritable()) return;
  if (!await confirmDiscardDrafts()) return;
  const targetRange = isExcel() ? (r.range || DEFAULT_RANGE) : undefined;
  if (!coversUnit(r.unitId) || (isExcel() && targetRange && currentRange !== targetRange)) {
    const ok = await loadUnit(r.unitId, targetRange, { remember: true });
    if (!ok) return;
  } else {
    await loadUnit(currentUnitId, targetRange, { remember: false });
  }
  if (!r.instruction) {
    openComposer(r.targetId || null);
    return;
  }
  await sendAsk({ instruction: r.instruction, targetId: r.targetId });
}

async function jumpToRequest(r) {
  if (!r) return;
  focusRequestId = r.requestId;
  const sameUnit = coversUnit(r.unitId);
  const sameRange = !isExcel() || !r.range || (currentUnit && currentUnit.range && rangeContains(currentUnit.range, r.range));
  if (!sameUnit || !sameRange) {
    if (!await confirmDiscardDrafts()) return;
    await loadUnit(r.unitId, isExcel() ? (r.range || DEFAULT_RANGE) : undefined, { remember: true, focusId: r.targetId });
  } else if (r.targetId) {
    focusItem(r.targetId);
  }
  renderAiDock();
}

// ------------------------------------------------------------------ Polling
function stateSignature(s) {
  if (!s) return '';
  return JSON.stringify([
    s.readOnly,
    s.editing,
    s.undo && s.undo.unitId,
    (s.units || []).map((u) => [u.id, u.label]),
    (s.requests || []).map((r) => [
      r.requestId, r.status, r.conflict, r.unitId, r.range,
      phaseOf(r), r.progress && r.progress.since, r.progress && r.progress.read,
    ]),
  ]);
}

let pollStep = 0;
function schedulePoll() {
  clearTimeout(pollTimer);
  if (!active || P.embed?.editing === false || !docState || document.visibilityState !== 'visible' ||
      !(docState.requests || []).some((r) => r.status === 'waiting' && !isStuckPhase(phaseOf(r)))) return;
  pollTimer = setTimeout(pollNow, [2000, 5000, 10000][Math.min(2, pollStep++)]);
}

async function pollNow() {
  clearTimeout(pollTimer);
  if (!active || P.embed?.editing === false || !docState) return;
  if (document.visibilityState !== 'visible') {
    schedulePoll();
    return;
  }
  const before = stateSignature(docState);
  const prevWritable = isWritable();
  await loadState().catch(() => {});
  if (!active) return;
  if (stateSignature(docState) !== before) {
    P.renderChrome();
    renderToolbar();
    renderBanners();
    syncWorkspaceMarks();
    renderAiDock();
    // If readOnly flipped, rebuild workspace inputs to enable/disable cleanly.
    if (isWritable() !== prevWritable && !dirtyItemCount()) {
      renderWorkspace();
      renderExcelBar();
    }
  }
  refreshProgressLabels();
  schedulePoll();
}

function refreshVisible() {
  if (active && P.embed?.editing !== false && document.visibilityState === 'visible') pollNow();
}
document.addEventListener('visibilitychange', refreshVisible);
window.addEventListener('focus', refreshVisible);

// ---- ui/doc/excel.js

// Excel: native spreadsheet view with styles, number/date formatting, column widths, row heights,
// merged cells, frozen panes, sheet tabs, formula bar with editable Name Box, and inline editing.
// Part of the Word and Excel editor: scripts/build.cjs joins ui/doc/*.js into one function, so
// these files share their variables.

// ------------------------------------------------------------------ Excel address / range helpers
function parseCellAddr(raw) {
  const m = /^([A-Z]{1,3})([1-9]\d{0,6})$/.exec(String(raw || '').trim().toUpperCase());
  if (!m) return null;
  let col = 0;
  for (const ch of m[1]) col = col * 26 + ch.charCodeAt(0) - 64;
  const row = Number(m[2]);
  if (col < 1 || col > MAX_EXCEL_COL || row < 1 || row > MAX_EXCEL_ROW) return null;
  return { col, row };
}

function colToLetters(n) {
  let out = '';
  let x = n;
  while (x > 0) {
    x--;
    out = String.fromCharCode((x % 26) + 65) + out;
    x = Math.floor(x / 26);
  }
  return out;
}

function formatRange(startCol, startRow, endCol, endRow) {
  const c1 = Math.max(1, Math.min(MAX_EXCEL_COL, startCol));
  const r1 = Math.max(1, Math.min(MAX_EXCEL_ROW, startRow));
  const c2 = Math.max(c1, Math.min(MAX_EXCEL_COL, endCol));
  const r2 = Math.max(r1, Math.min(MAX_EXCEL_ROW, endRow));
  return `${colToLetters(c1)}${r1}:${colToLetters(c2)}${r2}`;
}

function parseRangeInput(raw) {
  const cleaned = String(raw || '').trim().toUpperCase().replace(/\s+/g, '');
  if (!cleaned) return { range: undefined, focusId: null };
  const parts = cleaned.split(':');
  if (parts.length > 2) return null;
  const start = parseCellAddr(parts[0]);
  if (!start) return null;
  if (parts.length === 1) {
    // If the cell is already in the current viewport, focus it without reloading.
    if (currentUnit && currentUnit.range && rangeContains(currentUnit.range, parts[0])) {
      return { range: currentUnit.range, focusId: parts[0], inView: true };
    }
    // Otherwise open a comfortable viewport anchored at that cell and focus it.
    const endCol = Math.min(MAX_EXCEL_COL, start.col + 11);
    const endRow = Math.min(MAX_EXCEL_ROW, start.row + 29);
    return { range: formatRange(start.col, start.row, endCol, endRow), focusId: parts[0] };
  }
  const end = parseCellAddr(parts[1]);
  if (!end || end.col < start.col || end.row < start.row) return null;
  const cols = end.col - start.col + 1;
  const rows = end.row - start.row + 1;
  if (cols > MAX_COLS || rows > MAX_ROWS || cols * rows > MAX_CELLS) return null;
  return { range: `${parts[0]}:${parts[1]}`, focusId: parts[0] };
}

function parseExactRange(range) {
  const parts = String(range || DEFAULT_RANGE).trim().toUpperCase().split(':');
  const start = parseCellAddr(parts[0]);
  const end = parseCellAddr(parts[1] || parts[0]);
  if (!start || !end) return { start: { col: 1, row: 1 }, end: { col: 10, row: 20 } };
  return { start, end };
}

function isNumericString(v) {
  return typeof v === 'string' && v !== '' && /^-?(?:0|[1-9]\d*)(?:\.\d+)?(?:[eE][+-]?\d+)?$/.test(v.trim());
}

// ------------------------------------------------------------------ Excel look / style helpers
const sheetLook = () => (currentUnit && currentUnit.look) || null;
const excelStyleOf = (i) => {
  const look = sheetLook();
  return look && look.styles && i !== undefined && i >= 0 ? look.styles[i] : null;
};

function borderCss(b) {
  if (!b || !b.s) return '';
  const c = b.c || '#000000';
  switch (b.s) {
    case 'hair': return `0.75px solid ${c}`;
    case 'thin': return `1px solid ${c}`;
    case 'medium': return `2px solid ${c}`;
    case 'thick': return `3px solid ${c}`;
    case 'double': return `3px double ${c}`;
    case 'dotted': return `1px dotted ${c}`;
    case 'dashed': case 'dashDot': case 'dashDotDot': return `1px dashed ${c}`;
    case 'mediumDashed': case 'mediumDashDot': case 'mediumDashDotDot': case 'slantDashDot': return `2px dashed ${c}`;
    default: return `1px solid ${c}`;
  }
}

function excelFontCss(style) {
  if (!style) return {};
  const css = {};
  if (style.b) css.fontWeight = '700';
  if (style.i) css.fontStyle = 'italic';
  const lines = [style.u ? 'underline' : '', style.s ? 'line-through' : ''].filter(Boolean);
  if (lines.length) css.textDecorationLine = lines.join(' ');
  if (style.sz) css.fontSize = `${style.sz}pt`;
  if (style.c) css.color = style.c;
  if (style.f) css.fontFamily = fontFamily(style.f);
  return css;
}

function applyCellStyle(td, style, itemLook) {
  if (style) {
    Object.assign(td.style, excelFontCss(style));
    if (style.bg) td.style.backgroundColor = style.bg;
    if (style.bd) {
      if (style.bd.t) td.style.borderTop = borderCss(style.bd.t);
      if (style.bd.r) td.style.borderRight = borderCss(style.bd.r);
      if (style.bd.b) td.style.borderBottom = borderCss(style.bd.b);
      if (style.bd.l) td.style.borderLeft = borderCss(style.bd.l);
    }
    if (style.va) {
      td.style.verticalAlign = style.va === 'top' ? 'top' : style.va === 'bottom' ? 'bottom' : 'middle';
    }
    if (style.ha) {
      td.style.textAlign = (style.ha === 'center' || style.ha === 'centerContinuous') ? 'center'
        : style.ha === 'right' ? 'right'
        : (style.ha === 'justify' || style.ha === 'distributed') ? 'justify' : 'left';
    }
    if (style.w) td.classList.add('is-wrap');
    if (style.in) td.style.setProperty('--cell-indent', `${style.in * 10}px`);
  }
  if (itemLook && itemLook.c) td.style.color = itemLook.c;
}

/** What a cell shows when not being edited: draft if dirty, else formatted display / cached formula result. */
function cellDisplayText(item) {
  if (!item) return '';
  if (drafts.has(item.id)) return drafts.get(item.id);
  if (item.look && item.look.d !== undefined) return item.look.d;
  return item.value || '';
}

function cellIsRawFormula(item) {
  if (!item) return false;
  const val = valueOf(item.id);
  if (!val.startsWith('=')) return false;
  if (drafts.has(item.id)) return true;
  return !(item.look && item.look.d !== undefined);
}

function effectiveExcelStyle(item) {
  const baseFont = (sheetLook() && sheetLook().font) || {};
  const cellStyle = item && item.look ? excelStyleOf(item.look.s) : null;
  const draft = item && cellStyleDrafts.get(item.id);
  const out = { ...baseFont, ...(cellStyle || {}), ...item?.savedStyle };
  if (draft) {
    if (draft.b !== undefined) out.b = draft.b ? 1 : 0;
    if (draft.i !== undefined) out.i = draft.i ? 1 : 0;
    if (draft.u !== undefined) out.u = draft.u ? 1 : 0;
    if (draft.sz !== undefined) out.sz = draft.sz;
    if (draft.f !== undefined) out.f = draft.f;
    if (draft.ha !== undefined) out.ha = draft.ha;
  }
  return out;
}

function applyLiveCellFormat(td, item) {
  if (!td || !item) return;
  const st = effectiveExcelStyle(item);
  td.style.fontWeight = st.b ? '700' : '';
  td.style.fontStyle = st.i ? 'italic' : '';
  const lines = [st.u ? 'underline' : '', st.s ? 'line-through' : ''].filter(Boolean);
  td.style.textDecorationLine = lines.length ? lines.join(' ') : '';
  td.style.fontSize = st.sz ? `${st.sz}pt` : '';
  td.style.fontFamily = st.f ? fontFamily(st.f) : '';
  if (st.ha) {
    td.style.textAlign = (st.ha === 'center' || st.ha === 'centerContinuous') ? 'center'
      : st.ha === 'right' ? 'right'
      : (st.ha === 'justify' || st.ha === 'distributed') ? 'justify' : 'left';
  } else {
    td.style.textAlign = '';
  }
}

function cellDefaultAlign(item, displayText) {
  const st = effectiveExcelStyle(item);
  if (st && st.ha) return '';
  if (cellIsRawFormula(item)) return '';
  const t = item && item.look && item.look.t;
  if (t === 'b' || t === 'e') return 'is-center';
  if (t === 'n' || isNumericString(displayText)) return 'is-num';
  return '';
}

function renderCellContent(td, item, autoFilter) {
  const span = h('span', { class: 'de-cell-text' });
  const dirty = drafts.has(item.id);
  if (!dirty && item.look && item.look.r && item.look.r.length) {
    for (const run of item.look.r) {
      const s = run.s !== undefined ? excelStyleOf(run.s) : null;
      const part = h('span', { text: run.t });
      if (s) Object.assign(part.style, excelFontCss(s));
      span.append(part);
    }
  } else {
    span.textContent = cellDisplayText(item);
  }
  const children = [span];
  if (autoFilter) children.push(h('span', { class: 'de-af-btn', 'aria-hidden': 'true', text: '▾' }));
  td.replaceChildren(...children);
}

function refreshCellDisplay(td, item) {
  if (!td || !item) return;
  const val = valueOf(item.id);
  const disp = cellDisplayText(item);
  const rawFormula = cellIsRawFormula(item);
  const alignCls = cellDefaultAlign(item, disp);
  const hasAf = Boolean(td.dataset.af);
  renderCellContent(td, item, hasAf);
  td.title = cellTooltip(item, val);
  td.classList.toggle('is-formula', rawFormula);
  td.classList.toggle('is-num', alignCls === 'is-num');
  td.classList.toggle('is-center', alignCls === 'is-center');
}

// ------------------------------------------------------------------ Excel inline cell editing
function startCellEdit(cellId, initialChar) {
  if (!isExcel() || !isWritable() || !currentUnit) return;
  const item = itemById(cellId);
  if (!item || !item.editable) return;
  if (editingCellId && editingCellId !== cellId) commitActiveCellEdit(false);
  selectedId = cellId;
  editingCellId = cellId;
  cellPreEditVal = valueOf(cellId);
  const td = root.querySelector(`.de-cell[data-item-id="${CSS.escape(cellId)}"]`);
  if (!td) return;

  td.classList.add('is-editing');
  const input = h('input', {
    type: 'text',
    class: 'de-cell-editor',
    'aria-label': cellId,
  });
  input.value = initialChar !== undefined ? initialChar : cellPreEditVal;
  if (initialChar !== undefined) setDraft(cellId, input.value);

  input.addEventListener('input', () => {
    setDraft(cellId, input.value);
    if (formulaInputEl && document.activeElement !== formulaInputEl) {
      formulaInputEl.value = input.value;
    }
    updateCellAddrStyle(input.value);
  });

  input.addEventListener('keydown', (e) => {
    if (e.isComposing) return;
    if ((e.metaKey || e.ctrlKey) && e.key.toLowerCase() === 's') {
      e.preventDefault();
      e.stopPropagation();
      commitActiveCellEdit(false);
      saveEdits();
      return;
    }
    if (e.key === 'Enter') {
      e.preventDefault();
      e.stopPropagation();
      commitActiveCellEdit(false);
      moveGridSelection(cellId, 0, e.shiftKey ? -1 : 1);
      return;
    }
    if (e.key === 'Tab') {
      e.preventDefault();
      e.stopPropagation();
      commitActiveCellEdit(false);
      moveGridSelection(cellId, e.shiftKey ? -1 : 1, 0, true);
      return;
    }
    if (e.key === 'Escape') {
      e.preventDefault();
      e.stopPropagation();
      setDraft(cellId, cellPreEditVal);
      commitActiveCellEdit(true);
    }
  });

  input.addEventListener('blur', (e) => {
    if (editingCellId !== cellId) return;
    const keepFormulaFocus = e.relatedTarget === formulaInputEl;
    commitActiveCellEdit(false, !keepFormulaFocus);
  });

  td.replaceChildren(input);
  syncWorkspaceMarks();
  syncExcelFormulaBar();
  input.focus();
  if (initialChar === undefined) {
    input.setSelectionRange(input.value.length, input.value.length);
  }
}

function commitActiveCellEdit(refocusCell, allowBlur) {
  if (!editingCellId) return;
  const cellId = editingCellId;
  editingCellId = null;
  const td = root.querySelector(`.de-cell[data-item-id="${CSS.escape(cellId)}"]`);
  const item = itemById(cellId);
  if (td && item) {
    td.classList.remove('is-editing');
    refreshCellDisplay(td, item);
    if (refocusCell && !allowBlur) td.focus();
  }
  syncWorkspaceMarks();
  syncExcelFormulaBar();
}

// Per-render lookup from (rIdx, cIdx) -> anchor cell id, for stepping cleanly across merged cells.
let cellGridMap = null;

function moveGridSelection(fromId, dCol, dRow, wrapCols) {
  if (!currentUnit || !currentUnit.columns || !currentUnit.rows) return;
  const addr = parseCellAddr(fromId);
  if (!addr) return;
  const colLetters = colToLetters(addr.col);
  let ci = currentUnit.columns.indexOf(colLetters);
  let ri = currentUnit.rows.indexOf(addr.row);
  if (ci < 0 || ri < 0) return;

  const look = sheetLook();
  const colsMeta = (look && look.cols) || [];
  const rowsMeta = (look && look.rows) || [];
  const td = root.querySelector(`.de-cell[data-item-id="${CSS.escape(fromId)}"]`);
  // Jump past the full span when moving out of a merged cell.
  if (dCol > 0 && td && td.colSpan > 1) ci += td.colSpan - 1;
  if (dRow > 0 && td && td.rowSpan > 1) ri += td.rowSpan - 1;

  const maxC = currentUnit.columns.length;
  const maxR = currentUnit.rows.length;
  for (let steps = 0; steps < maxC * maxR; steps++) {
    ci += dCol;
    ri += dRow;
    if (wrapCols) {
      if (ci >= maxC) { ci = 0; ri++; }
      else if (ci < 0) { ci = maxC - 1; ri--; }
    }
    if (ci < 0 || ci >= maxC || ri < 0 || ri >= maxR) return;
    if (colsMeta[ci]?.h || rowsMeta[ri]?.hid) continue;
    const targetId = (cellGridMap && cellGridMap.get(`${ri}:${ci}`)) || `${currentUnit.columns[ci]}${currentUnit.rows[ri]}`;
    if (targetId === fromId) continue;
    focusItem(targetId);
    return;
  }
}

function cellTooltip(item, val) {
  if (!item) return '';
  if (!item.editable) return `${item.id}: ${T.lockedCell}`;
  const disp = cellDisplayText(item);
  if (val && val.startsWith('=') && disp && disp !== val) return `${item.id}: ${disp}  (${val})`;
  return val ? `${item.id}: ${val}` : item.id;
}

function updateCellAddrStyle(val) {
  const isF = String(val || '').startsWith('=');
  if (fxTagEl) fxTagEl.classList.toggle('is-formula', isF);
}

// ------------------------------------------------------------------ Excel Formula Bar & Sheet Tabs
function applyExcelFormat(kind, val) {
  if (!active || !isExcel() || !isWritable() || !selectedId) return false;
  const item = itemById(selectedId);
  if (!item || !item.editable) return false;
  const cur = effectiveExcelStyle(item);
  const next = { ...(cellStyleDrafts.get(item.id) || {}) };

  if (kind === 'bold') next.b = !cur.b;
  else if (kind === 'italic') next.i = !cur.i;
  else if (kind === 'underline') next.u = !cur.u;
  else if (kind === 'font') {
    const font = String(val || '').trim();
    if (!font) return false;
    next.f = font;
  } else if (kind === 'size') {
    const sz = Number(val);
    if (!Number.isFinite(sz) || sz < 5 || sz > 144) return false;
    next.sz = Math.round(sz * 2) / 2;
  } else if (kind === 'growStep' || kind === 'shrinkStep' || kind === 'grow1' || kind === 'shrink1') {
    const baseSz = Number(cur.sz) || 11;
    if (kind === 'growStep') next.sz = stepPresetSize(baseSz, 1);
    else if (kind === 'shrinkStep') next.sz = stepPresetSize(baseSz, -1);
    else if (kind === 'grow1') next.sz = Math.min(144, Math.round((baseSz + 1) * 2) / 2);
    else next.sz = Math.max(5, Math.round((baseSz - 1) * 2) / 2);
  } else if (kind === 'align') {
    if (!['left', 'center', 'right'].includes(val)) return false;
    next.ha = val;
  } else {
    return false;
  }

  P.embed?.changed?.();
  queuePartnerSave();
  cellStyleDrafts.set(item.id, next);
  const td = root.querySelector(`.de-cell[data-item-id="${CSS.escape(item.id)}"]`);
  if (td) {
    applyLiveCellFormat(td, item);
    if (editingCellId !== item.id) refreshCellDisplay(td, item);
  }
  renderToolbar();
  syncExcelFormulaBar();
  syncWorkspaceMarks();
  syncAiDraftHint();
  return true;
}

function syncExcelFormatBar() {
  if (!isExcel() || !excelFmtBarEl) return;
  const writable = isWritable();
  excelFmtBarEl.hidden = !writable;
  if (!writable) return;
  const item = selectedId ? itemById(selectedId) : null;
  const canFmt = Boolean(item && item.editable && !saving && !loadingUnit);
  const controls = [
    excelFontSelectEl, excelSizeSelectEl, excelGrowBtn, excelShrinkBtn,
    excelBoldBtn, excelItalicBtn, excelUnderlineBtn,
    excelAlignBtns.left, excelAlignBtns.center, excelAlignBtns.right,
  ];
  for (const el of controls) if (el) el.disabled = !canFmt;

  const st = canFmt ? effectiveExcelStyle(item) : {};
  excelBoldBtn.classList.toggle('is-active', Boolean(canFmt && st.b));
  excelBoldBtn.setAttribute('aria-pressed', canFmt && st.b ? 'true' : 'false');
  excelItalicBtn.classList.toggle('is-active', Boolean(canFmt && st.i));
  excelItalicBtn.setAttribute('aria-pressed', canFmt && st.i ? 'true' : 'false');
  excelUnderlineBtn.classList.toggle('is-active', Boolean(canFmt && st.u));
  excelUnderlineBtn.setAttribute('aria-pressed', canFmt && st.u ? 'true' : 'false');
  for (const dir of ['left', 'center', 'right']) {
    const on = Boolean(canFmt && st.ha === dir);
    excelAlignBtns[dir].classList.toggle('is-active', on);
    excelAlignBtns[dir].setAttribute('aria-pressed', on ? 'true' : 'false');
  }

  const curFont = canFmt ? primaryFontName(st.f) : '';
  const fontOpts = [];
  if (!curFont) fontOpts.push(h('option', { value: '', text: T.fmtDefaultFont }));
  else if (!WORD_FONTS.some((f) => f.value === curFont)) fontOpts.push(h('option', { value: curFont, text: curFont }));
  for (const f of WORD_FONTS) fontOpts.push(h('option', { value: f.value, text: P.lang === 'zh' ? f.zh : f.en }));
  excelFontSelectEl.replaceChildren(...fontOpts);
  excelFontSelectEl.value = curFont;

  const curSize = canFmt && st.sz ? Number(st.sz) : 0;
  const sizeOpts = [];
  if (!curSize) sizeOpts.push(h('option', { value: '', text: '—' }));
  const allSizes = curSize && !WORD_SIZES.includes(curSize)
    ? [...WORD_SIZES, curSize].sort((a, b) => a - b)
    : WORD_SIZES;
  for (const sz of allSizes) sizeOpts.push(h('option', { value: String(sz), text: formatSizeLabel(sz) }));
  excelSizeSelectEl.replaceChildren(...sizeOpts);
  excelSizeSelectEl.value = curSize ? String(curSize) : '';
}

function renderExcelBar() {
  if (!isExcel()) {
    excelBarEl.hidden = true;
    excelFmtBarEl.hidden = true;
    excelRangeSlotEl.hidden = true;
    excelFooterEl.hidden = true;
    return;
  }
  excelBarEl.hidden = false;
  excelFmtBarEl.hidden = !isWritable();
  excelFooterEl.hidden = false;

  const langKey = P.lang;
  if (excelBarEl.dataset.lang !== langKey || !formulaInputEl) {
    excelBarEl.dataset.lang = langKey;
    navButtons = {
      left: h('button', { type: 'button', class: 'de-btn de-icon', title: T.rangeNavLeft, 'aria-label': T.rangeNavLeft, onclick: () => shiftExcelRange(-1, 0) }, iconEl('left')),
      up: h('button', { type: 'button', class: 'de-btn de-icon', title: T.rangeNavUp, 'aria-label': T.rangeNavUp, onclick: () => shiftExcelRange(0, -1) }, iconEl('up')),
      down: h('button', { type: 'button', class: 'de-btn de-icon', title: T.rangeNavDown, 'aria-label': T.rangeNavDown, onclick: () => shiftExcelRange(0, 1) }, iconEl('down')),
      right: h('button', { type: 'button', class: 'de-btn de-icon', title: T.rangeNavRight, 'aria-label': T.rangeNavRight, onclick: () => shiftExcelRange(1, 0) }, iconEl('right')),
    };

    // Editable Excel Name Box: shows current cell address; type a cell or range + Enter to jump.
    cellAddrEl = h('input', {
      type: 'text',
      class: 'de-name-box',
      title: T.nameBoxTip,
      'aria-label': T.nameBoxTip,
      spellcheck: 'false',
    });
    rangeInputEl = cellAddrEl;
    cellAddrEl.addEventListener('focus', () => cellAddrEl.select());
    cellAddrEl.addEventListener('keydown', async (e) => {
      if (e.isComposing) return;
      if (e.key === 'Escape') {
        e.preventDefault();
        cellAddrEl.value = selectedId || '';
        cellAddrEl.blur();
        return;
      }
      if (e.key === 'Enter') {
        e.preventDefault();
        e.stopPropagation();
        const parsed = parseRangeInput(cellAddrEl.value);
        if (!parsed) {
          status(T.rangeInvalid, true);
          cellAddrEl.select();
          return;
        }
        status('');
        if (parsed.inView && parsed.focusId) {
          focusItem(parsed.focusId);
        } else {
          await navigateUnit(currentUnitId, parsed.range, { remember: false, focusId: parsed.focusId });
        }
      }
    });
    cellAddrEl.addEventListener('blur', () => {
      cellAddrEl.value = selectedId || '';
    });

    fxTagEl = h('span', { class: 'de-fx-tag', 'aria-hidden': 'true', text: 'fx' });
    formulaInputEl = h('input', {
      type: 'text',
      class: 'de-formula-input',
      placeholder: T.formulaPlaceholder,
      'aria-label': T.formulaPlaceholder,
    });
    lockTagEl = h('span', { class: 'de-lock-tag', hidden: true }, iconEl('lock'), h('span', { text: T.locked }));

    formulaInputEl.addEventListener('focus', () => {
      if (editingCellId) commitActiveCellEdit(false, true);
      if (selectedId) cellPreEditVal = valueOf(selectedId);
    });
    formulaInputEl.addEventListener('input', () => {
      if (!selectedId || !isWritable()) return;
      const item = itemById(selectedId);
      if (!item || !item.editable) return;
      const val = formulaInputEl.value;
      setDraft(selectedId, val);
      const td = root.querySelector(`.de-cell[data-item-id="${CSS.escape(selectedId)}"]`);
      if (td && editingCellId !== selectedId) refreshCellDisplay(td, item);
      updateCellAddrStyle(val);
    });
    formulaInputEl.addEventListener('keydown', (e) => {
      if (e.isComposing) return;
      if ((e.metaKey || e.ctrlKey) && e.key.toLowerCase() === 's') {
        e.preventDefault();
        e.stopPropagation();
        saveEdits();
        return;
      }
      if (e.key === 'Enter' && selectedId) {
        e.preventDefault();
        e.stopPropagation();
        moveGridSelection(selectedId, 0, e.shiftKey ? -1 : 1);
        return;
      }
      if (e.key === 'Escape' && selectedId) {
        e.preventDefault();
        e.stopPropagation();
        setDraft(selectedId, cellPreEditVal);
        const item = itemById(selectedId);
        const td = root.querySelector(`.de-cell[data-item-id="${CSS.escape(selectedId)}"]`);
        if (td && item) refreshCellDisplay(td, item);
        formulaInputEl.value = cellPreEditVal;
        focusItem(selectedId);
      }
    });

    rangeMetaEl = h('span', { class: 'de-range-meta' });
    rangeBarEl = h('div', { class: 'de-range-bar', hidden: true },
      h('div', { class: 'de-nav-group' }, navButtons.left, navButtons.up, navButtons.down, navButtons.right),
      rangeMetaEl,
    );

    excelFontSelectEl = h('select', {
      class: 'de-fmt-select de-fmt-font',
      'aria-label': T.fmtFont,
      title: T.fmtFont,
      onchange: () => { if (excelFontSelectEl.value) applyExcelFormat('font', excelFontSelectEl.value); },
    });
    excelSizeSelectEl = h('select', {
      class: 'de-fmt-select de-fmt-size',
      'aria-label': T.fmtSize,
      title: T.fmtSize,
      onchange: () => { if (excelSizeSelectEl.value) applyExcelFormat('size', Number(excelSizeSelectEl.value)); },
    });
    const mkExcelBtn = (cls, content, kind, val, title) => h('button', {
      type: 'button',
      class: `de-fmt-btn ${cls}`,
      title,
      'aria-label': title,
      onmousedown: (e) => e.preventDefault(),
      onclick: () => applyExcelFormat(kind, val),
    }, typeof content === 'string' ? content : content);
    excelGrowBtn = mkExcelBtn('de-fmt-sz', 'A+', 'growStep', null, `${T.fmtGrow} (${MOD_KEY}⇧> / ${MOD_KEY}])`);
    excelShrinkBtn = mkExcelBtn('de-fmt-sz', 'A-', 'shrinkStep', null, `${T.fmtShrink} (${MOD_KEY}⇧< / ${MOD_KEY}[)`);
    excelBoldBtn = mkExcelBtn('de-fmt-b', 'B', 'bold', null, `${T.fmtBold} (${MOD_KEY}B)`);
    excelItalicBtn = mkExcelBtn('de-fmt-i', 'I', 'italic', null, `${T.fmtItalic} (${MOD_KEY}I)`);
    excelUnderlineBtn = mkExcelBtn('de-fmt-u', 'U', 'underline', null, `${T.fmtUnderline} (${MOD_KEY}U)`);
    excelAlignBtns = {
      left: mkExcelBtn('', iconEl('alignLeft'), 'align', 'left', T.fmtAlignLeft),
      center: mkExcelBtn('', iconEl('alignCenter'), 'align', 'center', T.fmtAlignCenter),
      right: mkExcelBtn('', iconEl('alignRight'), 'align', 'right', T.fmtAlignRight),
    };
    excelFmtBarEl.replaceChildren(
      excelFontSelectEl,
      excelSizeSelectEl,
      excelGrowBtn,
      excelShrinkBtn,
      h('span', { class: 'de-fmt-sep', 'aria-hidden': 'true' }),
      excelBoldBtn,
      excelItalicBtn,
      excelUnderlineBtn,
      h('span', { class: 'de-fmt-sep', 'aria-hidden': 'true' }),
      excelAlignBtns.left,
      excelAlignBtns.center,
      excelAlignBtns.right,
    );

    excelBarEl.replaceChildren(
      h('div', { class: 'de-formula-row' }, cellAddrEl, fxTagEl, formulaInputEl, lockTagEl),
    );
    excelRangeSlotEl.replaceChildren(rangeBarEl);
  }

  syncExcelFormulaBar();
  syncOverflowFades();
}

function syncExcelFormulaBar() {
  if (!isExcel() || !formulaInputEl) return;
  syncExcelFormatBar();
  const curRange = (currentUnit && currentUnit.range) || currentRange || DEFAULT_RANGE;
  const { start, end } = parseExactRange(curRange);
  const used = sheetLook()?.used;
  const overflows = Boolean(
    start.col > 1 || start.row > 1
    || (used && (used.cols > end.col || used.rows > end.row)),
  );
  if (rangeBarEl) {
    excelRangeSlotEl.hidden = !overflows;
    rangeBarEl.hidden = !overflows;
    if (overflows && rangeMetaEl) {
      const full = used
        ? T.sheetExtent(curRange, Math.max(used.cols, end.col), Math.max(used.rows, end.row))
        : curRange;
      rangeMetaEl.textContent = curRange;
      rangeMetaEl.title = full;
    }
  }
  navButtons.left.disabled = loadingUnit || start.col <= 1;
  navButtons.right.disabled = loadingUnit || end.col >= MAX_EXCEL_COL;
  navButtons.up.disabled = loadingUnit || start.row <= 1;
  navButtons.down.disabled = loadingUnit || end.row >= MAX_EXCEL_ROW;

  const item = selectedId ? itemById(selectedId) : null;
  const val = item ? valueOf(item.id) : '';
  if (document.activeElement !== cellAddrEl) {
    cellAddrEl.value = item ? item.id : '';
  }
  updateCellAddrStyle(val);
  const canEdit = Boolean(item && item.editable && isWritable());
  formulaInputEl.disabled = !canEdit;
  if (document.activeElement !== formulaInputEl) {
    formulaInputEl.value = val;
  }
  lockTagEl.hidden = !(item && !item.editable);
  lockTagEl.title = item && !item.editable ? T.lockedCell : '';
}

function renderExcelSheetTabs() {
  const units = (docState && docState.units) || [];
  if (!isExcel()) {
    excelFooterEl.hidden = true;
    sheetTabsEl.hidden = true;
    return;
  }
  excelFooterEl.hidden = false;
  if (!units.length) {
    sheetTabsEl.hidden = true;
    sheetTabsEl.replaceChildren();
    return;
  }
  sheetTabsEl.hidden = false;
  sheetTabsEl.replaceChildren(
    ...units.map((u) => h('button', {
      type: 'button',
      class: `de-sheet-tab${u.id === currentUnitId ? ' is-active' : ''}`,
      title: u.label,
      text: u.label,
      onclick: () => navigateUnit(u.id, sheetRanges.get(u.id), { remember: true }),
    })),
  );
  syncOverflowFades();
}

// ------------------------------------------------------------------ Excel Spreadsheet Grid
function renderExcelWorkspace() {
  const rows = currentUnit.rows || [];
  const cols = currentUnit.columns || [];
  if (!rows.length || !cols.length) {
    workspaceEl.replaceChildren(h('div', { class: 'de-empty-state', text: T.emptySheet }));
    return;
  }
  const look = sheetLook() || {};
  const colsMeta = look.cols || [];
  const rowsMeta = look.rows || [];
  const byId = new Map((currentUnit.items || []).map((it) => [it.id, it]));
  const proposed = proposedItemIds();

  // Visible columns and rows (skipping Excel hidden columns/rows).
  const visCols = [];
  for (let c = 0; c < cols.length; c++) {
    if (!colsMeta[c]?.h) visCols.push(c);
  }
  const visRows = [];
  for (let r = 0; r < rows.length; r++) {
    if (!rowsMeta[r]?.hid) visRows.push(r);
  }

  // Merge maps: anchor -> { colSpan, rowSpan }, covered -> anchorId.
  const mergeSpan = new Map();
  const covered = new Map();
  const startCoord = parseExactRange(currentUnit.range).start;
  for (const m of look.merges || []) {
    const mVisRows = visRows.filter((r) => r >= m.r1 && r <= m.r2);
    const mVisCols = visCols.filter((c) => c >= m.c1 && c <= m.c2);
    if (!mVisRows.length || !mVisCols.length) continue;
    const ar = mVisRows[0];
    const ac = mVisCols[0];
    const anchorId = `${cols[ac]}${rows[ar]}`;
    mergeSpan.set(`${ar}:${ac}`, { colSpan: mVisCols.length, rowSpan: mVisRows.length });
    for (const r of mVisRows) {
      for (const c of mVisCols) {
        if (r === ar && c === ac) continue;
        covered.set(`${r}:${c}`, anchorId);
      }
    }
  }
  cellGridMap = new Map();
  for (const r of visRows) {
    for (const c of visCols) {
      const k = `${r}:${c}`;
      cellGridMap.set(k, covered.get(k) || `${cols[c]}${rows[r]}`);
    }
  }

  // Frozen panes: only apply when the sheet starts at row 1 (for freeze.r) / col 1 (for freeze.c).
  const freezeR = look.freeze && startCoord.row === 1 ? Math.min(look.freeze.r || 0, rows.length) : 0;
  const freezeC = look.freeze && startCoord.col === 1 ? Math.min(look.freeze.c || 0, cols.length) : 0;
  const colWidthOf = (c) => (colsMeta[c] && colsMeta[c].w) || 72;
  const rowHeightOf = (r) => (rowsMeta[r] && rowsMeta[r].h) || 22;

  const ROW_HDR_W = 40;
  const COL_HDR_H = 24;
  const frozenLeft = new Map();
  let accLeft = ROW_HDR_W;
  let lastFrozenC = -1;
  for (const c of visCols) {
    if (c < freezeC) {
      frozenLeft.set(c, accLeft);
      accLeft += colWidthOf(c);
      lastFrozenC = c;
    }
  }
  const frozenTop = new Map();
  let accTop = COL_HDR_H;
  let lastFrozenR = -1;
  for (const r of visRows) {
    if (r < freezeR) {
      frozenTop.set(r, accTop);
      accTop += rowHeightOf(r);
      lastFrozenR = r;
    }
  }

  // AutoFilter header row bounds.
  const af = look.autoFilter ? parseExactRange(look.autoFilter) : null;

  // Colgroup for exact column widths.
  const colgroup = h('colgroup', {},
    h('col', { style: `width:${ROW_HDR_W}px` }),
    ...visCols.map((c) => h('col', { style: `width:${colWidthOf(c)}px` })),
  );

  // Column headers (A, B, C...).
  const headRow = h('tr', {}, h('th', { class: 'de-corner', text: '' }));
  for (const c of visCols) {
    const col = cols[c];
    const th = h('th', {
      class: `${frozenLeft.has(c) ? 'is-frozen-col' : ''}${c === lastFrozenC ? ' is-freeze-right' : ''}`.trim() || undefined,
      'data-col-hdr': col,
      text: col,
    });
    if (frozenLeft.has(c)) th.style.left = `${frozenLeft.get(c)}px`;
    headRow.append(th);
  }

  const tbody = h('tbody');
  for (const r of visRows) {
    const rNum = rows[r];
    const rH = rowHeightOf(r);
    const isFRow = frozenTop.has(r);
    const tr = h('tr', {});
    tr.style.height = `${rH}px`;
    const rowHdr = h('th', {
      class: `de-row-hdr${isFRow ? ' is-frozen-row' : ''}${r === lastFrozenR ? ' is-freeze-bottom' : ''}`,
      'data-row-hdr': String(rNum),
      text: String(rNum),
    });
    if (isFRow) rowHdr.style.top = `${frozenTop.get(r)}px`;
    tr.append(rowHdr);

    for (const c of visCols) {
      const k = `${r}:${c}`;
      if (covered.has(k)) continue;
      const col = cols[c];
      const id = `${col}${rNum}`;
      const item = byId.get(id) || { id, value: '', editable: false };
      const val = valueOf(id);
      const disp = cellDisplayText(item);
      const rawFormula = cellIsRawFormula(item);
      const alignCls = cellDefaultAlign(item, disp);
      const span = mergeSpan.get(k);
      const isFCol = frozenLeft.has(c);
      const isAf = Boolean(af && rNum === af.start.row && (startCoord.col + c) >= af.start.col && (startCoord.col + c) <= af.end.col);

      const classes = [
        'de-cell',
        item.editable ? '' : 'is-locked',
        selectedId === id ? 'is-selected' : '',
        isItemDirty(id) ? 'is-dirty' : '',
        proposed.has(id) ? 'is-proposed' : '',
        rawFormula ? 'is-formula' : '',
        alignCls,
        isFRow ? 'is-frozen-row' : '',
        isFCol ? 'is-frozen-col' : '',
        r === lastFrozenR ? 'is-freeze-bottom' : '',
        c === lastFrozenC ? 'is-freeze-right' : '',
      ].filter(Boolean).join(' ');

      const td = h('td', {
        class: classes,
        'data-item-id': id,
        'data-col': col,
        'data-row': String(rNum),
        ...(isAf ? { 'data-af': '1' } : {}),
        ...(span && span.colSpan > 1 ? { colspan: String(span.colSpan) } : {}),
        ...(span && span.rowSpan > 1 ? { rowspan: String(span.rowSpan) } : {}),
        tabindex: selectedId === id ? '0' : '-1',
        title: cellTooltip(item, val),
      });

      const style = item.look ? excelStyleOf(item.look.s) : null;
      applyCellStyle(td, style, item.look);
      if (cellStyleDrafts.has(id)) applyLiveCellFormat(td, item);
      if (isFRow) td.style.top = `${frozenTop.get(r)}px`;
      if (isFCol) td.style.left = `${frozenLeft.get(c)}px`;
      renderCellContent(td, item, isAf);

      td.addEventListener('mousedown', () => {
        if (editingCellId === id) return;
        selectItem(id);
      });
      td.addEventListener('dblclick', () => {
        if (item.editable && isWritable()) startCellEdit(id);
      });
      td.addEventListener('keydown', (e) => {
        if (editingCellId === id || e.isComposing) return;
        if ((e.metaKey || e.ctrlKey) && e.key.toLowerCase() === 's') {
          e.preventDefault();
          e.stopPropagation();
          saveEdits();
          return;
        }
        if (e.key === 'ArrowUp') { e.preventDefault(); e.stopPropagation(); moveGridSelection(id, 0, -1); return; }
        if (e.key === 'ArrowDown') { e.preventDefault(); e.stopPropagation(); moveGridSelection(id, 0, 1); return; }
        if (e.key === 'ArrowLeft') { e.preventDefault(); e.stopPropagation(); moveGridSelection(id, -1, 0); return; }
        if (e.key === 'ArrowRight') { e.preventDefault(); e.stopPropagation(); moveGridSelection(id, 1, 0); return; }
        if (e.key === 'Tab') { e.preventDefault(); e.stopPropagation(); moveGridSelection(id, e.shiftKey ? -1 : 1, 0, true); return; }
        if (e.key === 'Enter' || e.key === 'F2') {
          e.preventDefault();
          e.stopPropagation();
          if (item.editable && isWritable()) startCellEdit(id);
          return;
        }
        if ((e.key === 'Backspace' || e.key === 'Delete') && item.editable && isWritable()) {
          e.preventDefault();
          e.stopPropagation();
          setDraft(id, '');
          refreshCellDisplay(td, item);
          syncExcelFormulaBar();
          return;
        }
        if (!e.ctrlKey && !e.metaKey && !e.altKey && e.key.length === 1 && item.editable && isWritable()) {
          e.preventDefault();
          e.stopPropagation();
          startCellEdit(id, e.key);
        }
      });

      tr.append(td);
    }
    tbody.append(tr);
  }

  const table = h('table', {
    class: `de-grid${look.gridLines === false ? ' no-gridlines' : ''}`,
    role: 'grid',
  }, colgroup, h('thead', {}, headRow), tbody);
  if (look.font) {
    if (look.font.f) table.style.fontFamily = fontFamily(look.font.f);
    if (look.font.sz) table.style.fontSize = `${look.font.sz}pt`;
  }
  workspaceEl.replaceChildren(h('div', { class: 'de-sheet-wrap' }, table));
}

// ---- ui/doc/word-pages.js

// Word pages: paper of the size the document asks for, line heights as Word sets them, page
// breaks, zoom, page numbers and moving between pages. The browser breaks the text into pages: each
// run of pages with the same paper is a multi-column box whose columns are one page's text area
// high and are stacked down the desk, so typing moves lines, table rows and images across pages.
// Part of the Word and Excel editor: scripts/build.cjs joins ui/doc/*.js into one function, so
// these files share their variables.

const DEFAULT_PAGE = { w: 793.73, h: 1122.53, ml: 96, mr: 96, mt: 96, mb: 96 };
const PAGE_GAP = 18;
// Without stacked columns (before Chromium 145) a run of pages shows as one long sheet.
const PAGED = CSS.supports('column-wrap', 'wrap') && CSS.supports('column-height', '100px');

// ------------------------------------------------------------------ paper
const PAPERS = [
  ['A3', 297, 420], ['A4', 210, 297], ['A5', 148, 210], ['A6', 105, 148], ['B4', 257, 364], ['B5', 182, 257], ['B5', 176, 250],
  ['Letter', 215.9, 279.4], ['Legal', 215.9, 355.6], ['Tabloid', 279.4, 431.8], ['Executive', 184.2, 266.7], ['16K', 184, 260], ['16K', 195, 270],
];
/** "A4", "Letter", or the size in millimetres; landscape paper says so. */
function paperName(page) {
  const mm = [page.w, page.h].map((v) => v * 25.4 / 96);
  const [short, long] = [Math.min(...mm), Math.max(...mm)];
  const known = PAPERS.find(([, w, hgt]) => Math.abs(w - short) < 1.5 && Math.abs(hgt - long) < 1.5);
  const name = known ? known[0] : `${Math.round(mm[0])} × ${Math.round(mm[1])} mm`;
  return known && page.w > page.h ? T.landscape(name) : name;
}

/** The section paragraph `n` (counted from 1) belongs to: where it starts and its paper. */
function sectionsOfDoc() {
  const look = pageLook();
  if (look && look.sections && look.sections.length) return look.sections;
  return [{ at: 1, page: { ...DEFAULT_PAGE, ...((look && look.page) || {}) } }];
}

// ------------------------------------------------------------------ line heights
// Height of a single line over the font size, as Microsoft Word sets it.
const CJK_LINE = 1.3;
const LATIN_LINE = 1.15;
const LINE_FACTORS = {
  微软雅黑: 1.715, 'Microsoft YaHei': 1.715, 'Microsoft YaHei UI': 1.715, 华文中宋: 1.725, STZhongsong: 1.725, 'Songti SC': 1.82,
  等线: 1.355, DengXian: 1.355, 'PingFang SC': 1.3, 'Heiti SC': 1.3,
  Calibri: 1.22, Cambria: 1.172, Aptos: 1.22, Arial: 1.15, 'Times New Roman': 1.15, Georgia: 1.136, Verdana: 1.216, Tahoma: 1.207,
  'Courier New': 1.133, Consolas: 1.172, Helvetica: 1.2, 'Segoe UI': 1.33,
};
const CJK_FONT = /[\u3000-\u9fff]|^(Sim|NSim|Fang|Kai|STSong|STKai|STHeiti|STFang|STXihei|STZhong|DengXian|Microsoft YaHei|PingFang|Songti|Heiti|Hiragino|MS (P?Gothic|P?Mincho)|Yu |Malgun|Batang|Noto (Sans|Serif) CJK|Source Han)/;
const CJK_TEXT = /[\u2e80-\u312f\u3130-\u9fff\uac00-\ud7af\uf900-\ufaff\uff00-\uffef]/;

/** Height of a single line of text in run style `style`, in px. */
function naturalLine(style, cjk) {
  const names = String((style && style.f) || '').split('|').filter(Boolean);
  const own = names[cjk ? names.length - 1 : 0] || '';
  const font = cjk && own && !CJK_FONT.test(own) ? '' : own;
  const factor = LINE_FACTORS[font] || (cjk || CJK_FONT.test(font) ? CJK_LINE : LATIN_LINE);
  return ((style && style.sz) || 10) * 4 / 3 * factor;
}

/** Word's line height for a paragraph whose tallest text needs `natural` px. */
function spacedLine(style, natural, page, cell) {
  const p = style || {};
  const pitch = p.ng || (cell && !page.cellGrid) ? 0 : page.line || 0;
  const single = pitch ? Math.ceil(natural / pitch - 0.02) * pitch : natural;
  if (p.lp) return p.la ? Math.max(p.lp, single) : p.lp;
  return pitch ? Math.max(single, (p.lh || 1) * pitch) : natural * (p.lh || 1);
}

/** Room above a picture that is `height` px high: on a line grid it takes whole lines. */
function linePad(height, look, para) {
  const page = (para && para.pageGeometry) || DEFAULT_PAGE;
  const style = paraStyleOf(look.p) || {};
  if (!page.line || style.ng || style.lp || (para.inCell && !page.cellGrid) || !(height > 0)) return 0;
  const shown = Math.min(height, page.h - page.mt - page.mb);
  return Math.round((Math.ceil(shown / page.line - 0.02) * page.line - shown) * 100) / 100;
}

/** How much of a line's spacing Word lets hang below the last line of a page. */
function lineSlack(style, natural, page) {
  const p = style || {};
  if (p.lp || !(p.lh > 1)) return 0;
  const single = spacedLine({ ng: p.ng }, natural, page);
  const slack = spacedLine(p, natural, page) - single;
  return page.line && !p.ng ? slack / 2 : slack;
}

// Word puts more space between Chinese and Latin text than text-autospace does; the rest is a margin.
const IDEOGRAPH = /[\u2e80-\u2fff\u3040-\u30ff\u3400-\u9fff\uf900-\ufaff]/;
const LETTER = /[0-9A-Za-z\u00c0-\u024f\u0370-\u04ff]/;
/** Fill `span` with `text`, which follows `before` and precedes `after` in its paragraph. */
function spaceText(span, text, before, after) {
  if (!LETTER.test(text) || !IDEOGRAPH.test(before.slice(-1) + text + after.slice(0, 1))) return;
  const pieces = text.split(/([\u2e80-\u2fff\u3040-\u30ff\u3400-\u9fff\uf900-\ufaff]+)/).filter(Boolean);
  span.replaceChildren(...pieces.map((piece, i) => {
    const left = IDEOGRAPH.test(i ? pieces[i - 1] : before.slice(-1)) && LETTER.test(piece[0]);
    const right = IDEOGRAPH.test(i + 1 < pieces.length ? pieces[i + 1] : after.slice(0, 1)) && LETTER.test(piece.at(-1));
    if (!left && !right) return document.createTextNode(piece);
    return h('span', { class: `${left ? 'de-gap-l' : ''} ${right ? 'de-gap-r' : ''}`.trim(), text: piece });
  }));
}

/**
 * Give paragraph `para` the line height Word would: that of its usual text, with larger runs making
 * their own lines taller. Other runs take part with no height of their own, so a font that stands in
 * for a missing one never changes the lines.
 */
function paintLines(para, item) {
  const look = item.look || {};
  const style = paraStyleOf(look.p);
  const page = para.pageGeometry || DEFAULT_PAGE;
  const mark = style ? runStyleOf(style.m) : null;
  const text = para.textContent;
  const cjk = CJK_TEXT.test(text);
  const spans = [...para.querySelectorAll('.de-run')].filter((el) => el.textContent);
  const lines = spans.map((el) => spacedLine(style, naturalLine(el.runStyle || mark, cjk), page, para.inCell));
  const base = lines.length ? Math.min(...lines) : spacedLine(style, naturalLine(mark, cjk), page, para.inCell);
  para.pageSlack = { px: lineSlack(style, naturalLine((spans[0] && spans[0].runStyle) || mark, cjk), page), weight: text.length };
  para.style.lineHeight = `${base.toFixed(2)}px`;
  spans.forEach((el, i) => { el.style.lineHeight = lines[i] > base + 0.5 ? `${lines[i].toFixed(2)}px` : '0'; });
}

// ------------------------------------------------------------------ building the pages
let pageParts = []; // { el, paper, flow, page, count, scale } per run of pages with the same paper
const paperKey = (page) => [page.w, page.h, page.ml, page.mr, page.mt, page.mb].join();

/** The desk the pages lie on, filled in document order. */
function pageDesk() {
  const desk = h('div', { class: 'de-desk' });
  const sections = sectionsOfDoc();
  // Editors of earlier versions share the file without its sections: every section end is a new page.
  const plain = !(pageLook() && pageLook().sections);
  const parts = [];
  let part = null;
  let host = null;
  let section = null;
  let breaking = false;
  let broken = false;

  const newPart = (page) => {
    const flow = h('div', { class: 'de-flow' });
    const paper = h('div', { class: 'de-paper' }, flow);
    const set = (name, value) => paper.style.setProperty(name, `${value}px`);
    set('--page-w', page.w); set('--page-h', page.h);
    set('--page-ml', page.ml); set('--page-mr', page.mr); set('--page-mt', page.mt); set('--page-mb', page.mb);
    set('--body-h', Math.max(48, page.h - page.mt - page.mb));
    set('--page-gap', page.mt + page.mb + PAGE_GAP);
    part = { el: h('div', { class: 'de-part' }, paper), paper, flow, page, count: 0, scale: 1, slack: new Map() };
    parts.push(part);
    desk.append(part.el);
    host = flow;
    breaking = false;
  };
  const enter = (next) => {
    const same = part && paperKey(part.page) === paperKey(next.page);
    if (!same) newPart(next.page);
    else if (!next.continues) breakPage();
    section = next;
    host = part.flow;
    broken = false;
    if (next.page.cols) {
      host = h('div', { class: 'de-cols' });
      host.style.columnCount = String(next.page.cols.n);
      host.style.columnGap = `${next.page.cols.gap}px`;
      place(part.flow, host);
    }
  };
  function breakPage() {
    if (!part || !part.flow.childElementCount) return;
    broken = true;
    if (PAGED) breaking = true; else { const { page } = part; newPart(page); }
  }
  function place(into, el) {
    if (breaking) { el.style.breakBefore = 'column'; breaking = false; }
    into.append(el);
  }
  return {
    desk,
    /** The paper paragraph `n` is on; starts its section when it is the first. */
    at(n) {
      const next = sections.findLast((s) => s.at <= n) || sections[0];
      if (next !== section) enter(next);
      return section.page;
    },
    breakPage,
    endSection: () => { if (plain) breakPage(); },
    /** Whether the next element comes right after a page break of its own section. */
    get broken() { return broken; },
    append(el) {
      place(host, el);
      broken = false;
      const { pageSlack } = el.querySelector('.de-p') || {};
      if (pageSlack && el.matches('.de-pw')) part.slack.set(pageSlack.px, (part.slack.get(pageSlack.px) || 0) + pageSlack.weight);
    },
    done() {
      // The spacing most of the text has decides how far a page's last line may hang.
      for (const { paper, slack } of parts) {
        const [px] = [...slack].sort((a, b) => b[1] - a[1])[0] || [0];
        paper.style.setProperty('--slack', `${px.toFixed(2)}px`);
      }
      pageParts = parts;
    },
  };
}

// ------------------------------------------------------------------ size, zoom and page count
let pageCount = 0;
let shownPage = 0;
let pagePicked = null; // { page, top }: the page asked for, until the view scrolls away from it
const deskWidth = () => workspaceEl.clientWidth - 20;

/** Fit every page to the sidebar's width (never above its real size), times the zoom chosen below. */
function scalePages() {
  const width = deskWidth();
  if (width <= 0) return;
  for (const part of pageParts) {
    part.scale = Math.min(1, width / part.page.w) * (P.zoom || 1);
    part.paper.style.transform = `scale(${part.scale})`;
    part.paper.style.setProperty('--unscale', String(1 / part.scale));
  }
}

/** Lay a sheet of paper under every page the text takes, and size the desk to match. */
function countPages() {
  let total = 0;
  for (const part of pageParts) {
    const { page, flow } = part;
    const body = flow.offsetHeight;
    const step = page.h + PAGE_GAP;
    const count = PAGED ? Math.max(1, Math.round((body + page.mt + page.mb + PAGE_GAP) / step)) : 1;
    const height = PAGED ? page.h : Math.max(page.h, body + page.mt + page.mb);
    if (count !== part.count || height !== part.sheetHeight) {
      const sheets = [...part.paper.querySelectorAll(':scope > .de-sheet')];
      for (let i = sheets.length; i < count; i++) {
        const sheet = h('div', { class: 'de-sheet' });
        sheet.style.top = `${i * step}px`;
        part.paper.insertBefore(sheet, flow);
      }
      for (const sheet of sheets.slice(count)) sheet.remove();
      for (const sheet of part.paper.querySelectorAll(':scope > .de-sheet')) sheet.style.height = `${height}px`;
      part.count = count;
      part.sheetHeight = height;
    }
    part.first = total;
    total += count;
    part.el.style.width = `${page.w * part.scale}px`;
    part.el.style.height = `${(count * (height + PAGE_GAP) - PAGE_GAP) * part.scale}px`;
  }
  return total;
}

/** Where page `index` starts in the workspace's scroll height. */
function pageTop(index) {
  const part = pageParts.findLast((p) => p.first <= index) || pageParts[0];
  return part ? part.el.offsetTop + (index - part.first) * (part.page.h + PAGE_GAP) * part.scale : 0;
}
function pageAt(y) {
  const part = pageParts.findLast((p) => p.el.offsetTop <= y) || pageParts[0];
  if (!part) return 0;
  const inside = Math.floor((y - part.el.offsetTop) / ((part.page.h + PAGE_GAP) * part.scale));
  return part.first + Math.max(0, Math.min(part.count - 1, inside));
}

/** Refit the pages, keeping the text at the top and in the middle of the view where it is. */
function layoutPages() {
  if (!active || !isWord() || !pageParts.length || !workspaceEl.clientWidth) return;
  const { scrollTop } = workspaceEl;
  const middle = (workspaceEl.scrollLeft + workspaceEl.clientWidth / 2) / workspaceEl.scrollWidth;
  const index = pageCount ? pageAt(scrollTop) : 0;
  const before = pageParts[0].scale;
  const from = pageTop(index);
  scalePages();
  const scaled = pageParts[0].scale !== before;
  const total = countPages();
  if (scaled) workspaceEl.scrollLeft = middle * workspaceEl.scrollWidth - workspaceEl.clientWidth / 2;
  if (scaled && scrollTop) workspaceEl.scrollTop = pageTop(index) + (scrollTop - from) * pageParts[0].scale / before;
  if (total !== pageCount) {
    pageCount = total;
    shownPage = -1;
    renderToolbar();
  }
  syncShownPage();
}

function syncShownPage() {
  if (!active || !isWord() || !pageParts.length) return;
  const { scrollTop, clientHeight, scrollHeight } = workspaceEl;
  if (pagePicked && Math.abs(pagePicked.top - scrollTop) > 1) pagePicked = null;
  const end = scrollTop > 0 && scrollTop + clientHeight >= scrollHeight - 2;
  // The page at a third of the view, or the one at its top when several fit in it.
  const top = pageParts.findLast((p) => p.el.offsetTop <= scrollTop + 12) || pageParts[0];
  const page = pagePicked ? pagePicked.page : end ? pageCount - 1
    : pageAt(scrollTop + Math.min(clientHeight * 0.35, top.page.h * top.scale / 2));
  if (page === shownPage) return;
  shownPage = page;
  P.renderChrome();
  rememberPlace();
}

const pageObserver = new ResizeObserver(() => layoutPages());
let scrollFrame = 0;
workspaceEl.addEventListener('scroll', () => {
  if (scrollFrame || !active || !isWord()) return;
  scrollFrame = requestAnimationFrame(() => {
    scrollFrame = 0;
    syncShownPage();
    syncComposerTitle();
  });
}, { passive: true });

/** Put a freshly built desk on screen, at the scroll position of the one it replaces. */
function showDesk(desk, top) {
  pageObserver.disconnect();
  const left = pageCount ? workspaceEl.scrollLeft : null;
  pageCount = 0;
  pagePicked = null;
  workspaceEl.replaceChildren(desk);
  layoutPages();
  workspaceEl.scrollTop = top;
  workspaceEl.scrollLeft = left ?? (workspaceEl.scrollWidth - workspaceEl.clientWidth) / 2;
  syncShownPage();
  pageObserver.observe(workspaceEl);
  for (const part of pageParts) pageObserver.observe(part.flow);
}

function clearPages() {
  pageObserver.disconnect();
  clearTimeout(placeTimer);
  pageParts = [];
  pageCount = 0;
  shownPage = 0;
  pagePicked = null;
}

// ------------------------------------------------------------------ moving between pages
function goToPage(index) {
  if (!pageCount) return;
  const page = Math.max(0, Math.min(pageCount - 1, index));
  workspaceEl.scrollTop = Math.max(0, pageTop(page) - 10);
  pagePicked = { page, top: workspaceEl.scrollTop };
  syncShownPage();
}

/** The paragraph at the top of the view: what "this part of the document" means when none is selected. */
function visibleItemId() {
  if (!workspaceEl.clientHeight) return null;
  const top = workspaceEl.getBoundingClientRect().top + 24;
  const rows = workspaceEl.querySelectorAll('.de-pw');
  let low = 0;
  let high = rows.length - 1;
  while (low < high) {
    const mid = (low + high) >> 1;
    if (rows[mid].getBoundingClientRect().bottom < top) low = mid + 1; else high = mid;
  }
  return rows[low] ? rows[low].dataset.itemId : null;
}

/** The pages section `unitId` is on, such as "2–3"; empty when it is not laid out. */
function pagesOfSection(unitId) {
  const section = currentUnit && (currentUnit.units || []).find((u) => u.id === unitId);
  if (!section || !pageCount) return '';
  const edge = (n) => workspaceEl.querySelector(`.de-pw[data-item-id="p${n}"]`);
  const [first, last] = [edge(section.start), edge(section.end)];
  if (!first || !last) return '';
  const offset = workspaceEl.scrollTop - workspaceEl.getBoundingClientRect().top;
  const from = pageAt(first.getClientRects()[0].top + offset + 1) + 1;
  const to = pageAt([...last.getClientRects()].at(-1).bottom + offset - 1) + 1;
  return from === to ? String(from) : `${from}–${to}`;
}

/** Remember the section being read, so the file opens there next time. */
let placeTimer = 0;
let placeSaved = null;
function rememberPlace() {
  clearTimeout(placeTimer);
  if (isShared()) return;
  placeTimer = setTimeout(() => {
    if (!active || !isWord() || !currentUnit || saving || loadingUnit) return;
    const id = docIdOf();
    const unitId = sectionOf(visibleItemId());
    const key = `${id}:${unitId}`;
    if (!unitId || key === placeSaved) return;
    placeSaved = key;
    P.ask('doc-unit', { docId: id, unitId, remember: true }).catch(() => {});
  }, 1500);
}

// ---- ui/doc/word.js

// Word: the page view. Paragraphs are drawn with the document's own formatting (styles, lists,
// tables, images) on pages of the file's own paper (word-pages.js), and their text is edited in place. The toolbar
// changes bold, italic, underline, font and size of a selection; new paragraphs stay as they are.
// Saving sends each edited paragraph's text with its runs; the file keeps every property of a run
// that the user did not change (character styles, highlight, superscript, East Asian fonts).
// Part of the Word and Excel editor: scripts/build.cjs joins ui/doc/*.js into one function, so
// these files share their variables.

// Fonts Word documents name that a Mac or Windows computer may lack, with a close local font. The
// "Office …" fonts (workspace.css) are local Latin letters scaled to the width of the missing ones.
const FONT_FALLBACK = {
  宋体: 'Office SimSun|Songti SC', SimSun: 'Office SimSun|Songti SC', 新宋体: 'Office SimSun|Songti SC', NSimSun: 'Office SimSun|Songti SC',
  黑体: 'Office SimSun|Heiti SC', SimHei: 'Office SimSun|Heiti SC', 微软雅黑: 'Office YaHei|PingFang SC', 'Microsoft YaHei': 'Office YaHei|PingFang SC',
  等线: 'Office DengXian|PingFang SC', DengXian: 'Office DengXian|PingFang SC', 楷体: 'Office SimSun|Kaiti SC', KaiTi: 'Office SimSun|Kaiti SC', 楷体_GB2312: 'Office SimSun|Kaiti SC',
  仿宋: 'Office SimSun|STFangsong', FangSong: 'Office SimSun|STFangsong', 仿宋_GB2312: 'Office SimSun|STFangsong',
  Calibri: 'Office Calibri', Cambria: 'Office Cambria', Aptos: 'Office Aptos', 'Songti SC': 'SimSun', 'PingFang SC': 'Microsoft YaHei',
};
const MAX_IMAGES = 40;
const images = new Map(); // `${docId}:${version}:${id}` -> Promise<{ src?, unsupported? }>

const WORD_FONTS = [
  { value: '宋体', zh: '宋体', en: 'SimSun (宋体)' },
  { value: '黑体', zh: '黑体', en: 'SimHei (黑体)' },
  { value: '微软雅黑', zh: '微软雅黑', en: 'Microsoft YaHei' },
  { value: '楷体', zh: '楷体', en: 'KaiTi (楷体)' },
  { value: '仿宋', zh: '仿宋', en: 'FangSong (仿宋)' },
  { value: '等线', zh: '等线', en: 'DengXian (等线)' },
  { value: 'PingFang SC', zh: '苹方', en: 'PingFang SC' },
  { value: 'Calibri', zh: 'Calibri', en: 'Calibri' },
  { value: 'Aptos', zh: 'Aptos', en: 'Aptos' },
  { value: 'Arial', zh: 'Arial', en: 'Arial' },
  { value: 'Times New Roman', zh: 'Times New Roman', en: 'Times New Roman' },
  { value: 'Georgia', zh: 'Georgia', en: 'Georgia' },
  { value: 'Cambria', zh: 'Cambria', en: 'Cambria' },
  { value: 'Courier New', zh: 'Courier New', en: 'Courier New' },
];
const WORD_SIZES = [8, 9, 10, 10.5, 11, 12, 14, 15, 16, 18, 20, 22, 24, 26, 28, 36, 48, 72];
const ZH_SIZE_NAMES = { 10.5: '五号', 12: '小四', 14: '四号', 15: '小三', 16: '三号', 18: '小二', 22: '二号', 26: '一号', 36: '小初' };
const primaryFontName = (f) => String(f || '').split('|').map((s) => s.trim()).filter(Boolean)[0] || '';

function cloneRunStyle(style) {
  const src = style || {};
  const out = {};
  if (src.b) out.b = 1;
  if (src.i) out.i = 1;
  if (src.u) out.u = 1;
  if (src.s) out.s = 1;
  if (src.caps) out.caps = 1;
  if (src.sc) out.sc = 1;
  if (src.h) out.h = 1;
  if (src.sz) out.sz = Number(src.sz);
  if (src.f) out.f = src.f;
  if (src.c) out.c = src.c;
  if (src.hl) out.hl = src.hl;
  if (src.bg) out.bg = src.bg;
  if (src.va) out.va = src.va;
  return out;
}

function styleKey(style) {
  const s = style || {};
  return JSON.stringify([s.b ? 1 : 0, s.i ? 1 : 0, s.u ? 1 : 0, s.s ? 1 : 0, s.sz || 0, primaryFontName(s.f), s.c || '', s.hl || '', s.bg || '', s.va || '', s.caps ? 1 : 0, s.sc ? 1 : 0]);
}

function mergeAdjacentRuns(runs) {
  const out = [];
  for (const r of runs) {
    if (!r.text) continue;
    const prev = out[out.length - 1];
    if (prev && styleKey(prev.style) === styleKey(r.style)) prev.text += r.text;
    else out.push({ text: r.text, style: cloneRunStyle(r.style) });
  }
  if (!out.length) {
    const fallback = runs[0] ? cloneRunStyle(runs[0].style) : {};
    out.push({ text: '', style: fallback });
  }
  return out;
}

function baseRunStyleOf(item) {
  const look = item && item.look;
  const pStyle = look ? paraStyleOf(look.p) : null;
  return cloneRunStyle(pStyle ? runStyleOf(pStyle.m) : { sz: 10 });
}

function initialRunsOf(item) {
  if (item?.savedRuns) return item.savedRuns;
  const look = (item && item.look) || {};
  const value = (item && item.value) || '';
  const base = baseRunStyleOf(item);
  if (!look.r || !look.r.length) return [{ text: value, style: base }];
  const out = [];
  let at = 0;
  for (const run of look.r) {
    if (run.n !== undefined) {
      const text = value.slice(at, at + run.n);
      at += run.n;
      if (text) out.push({ text, style: cloneRunStyle(runStyleOf(run.s) || base) });
    }
  }
  if (at < value.length) out.push({ text: value.slice(at), style: base });
  return mergeAdjacentRuns(out.length ? out : [{ text: value, style: base }]);
}

function applyTextDiffToRuns(runs, nextText) {
  const normalized = mergeAdjacentRuns(runs);
  const oldText = normalized.map((r) => r.text).join('');
  if (oldText === nextText) return normalized;
  if (!nextText) return [{ text: '', style: cloneRunStyle(normalized[0]?.style) }];
  if (!oldText) return [{ text: nextText, style: cloneRunStyle(normalized[0]?.style) }];
  let start = 0;
  while (start < oldText.length && start < nextText.length && oldText[start] === nextText[start]) start += 1;
  let oldEnd = oldText.length;
  let newEnd = nextText.length;
  while (oldEnd > start && newEnd > start && oldText[oldEnd - 1] === nextText[newEnd - 1]) { oldEnd -= 1; newEnd -= 1; }
  const inserted = nextText.slice(start, newEnd);
  const out = [];
  let pos = 0;
  let didInsert = false;
  for (let idx = 0; idx < normalized.length; idx += 1) {
    const r = normalized[idx];
    const limit = pos + r.text.length;
    const left = r.text.slice(0, Math.max(0, start - pos));
    const right = r.text.slice(Math.max(0, oldEnd - pos));
    let mid = '';
    if (!didInsert && (start < limit || idx === normalized.length - 1)) {
      mid = inserted;
      didInsert = true;
    }
    const piece = left + mid + right;
    if (piece) out.push({ text: piece, style: cloneRunStyle(r.style) });
    pos = limit;
  }
  return mergeAdjacentRuns(out.length ? out : [{ text: nextText, style: cloneRunStyle(normalized[0]?.style) }]);
}

function currentRunsOf(item) {
  if (formatDrafts.has(item.id)) return formatDrafts.get(item.id);
  const initial = initialRunsOf(item);
  if (drafts.has(item.id)) return applyTextDiffToRuns(initial, drafts.get(item.id));
  return initial;
}

function applyStyleRange(runs, start, end, updater) {
  const normalized = mergeAdjacentRuns(runs);
  const total = normalized.reduce((sum, r) => sum + r.text.length, 0);
  if (total === 0) {
    const st = cloneRunStyle(normalized[0]?.style);
    updater(st);
    return [{ text: '', style: st }];
  }
  const s = Math.max(0, Math.min(total, start));
  const e = Math.max(s, Math.min(total, end));
  const targetStart = e > s ? s : 0;
  const targetEnd = e > s ? e : total;
  const out = [];
  let pos = 0;
  for (const r of normalized) {
    const limit = pos + r.text.length;
    if (limit <= targetStart || pos >= targetEnd) {
      out.push({ text: r.text, style: cloneRunStyle(r.style) });
    } else {
      if (pos < targetStart) {
        out.push({ text: r.text.slice(0, targetStart - pos), style: cloneRunStyle(r.style) });
      }
      const midStart = Math.max(pos, targetStart) - pos;
      const midEnd = Math.min(limit, targetEnd) - pos;
      const st = cloneRunStyle(r.style);
      updater(st);
      out.push({ text: r.text.slice(midStart, midEnd), style: st });
      if (limit > targetEnd) {
        out.push({ text: r.text.slice(targetEnd - pos), style: cloneRunStyle(r.style) });
      }
    }
    pos = limit;
  }
  return mergeAdjacentRuns(out);
}

function runsInSelection(runs, start, end) {
  const normalized = mergeAdjacentRuns(runs);
  const total = normalized.reduce((sum, r) => sum + r.text.length, 0);
  if (total === 0) return normalized;
  const s = Math.max(0, Math.min(total, start));
  const e = Math.max(s, Math.min(total, end));
  if (e === s) {
    // Collapsed caret: inspect the run right before or at the caret.
    let pos = 0;
    for (const r of normalized) {
      const limit = pos + r.text.length;
      if (s <= limit) return [r];
      pos = limit;
    }
    return [normalized[normalized.length - 1]];
  }
  const covered = [];
  let pos = 0;
  for (const r of normalized) {
    const limit = pos + r.text.length;
    if (limit > s && pos < e) covered.push(r);
    pos = limit;
  }
  return covered.length ? covered : [normalized[0]];
}

function serializeRunsForSave(runs) {
  return mergeAdjacentRuns(runs).map((r) => {
    const st = r.style || {};
    const out = { text: r.text, b: Boolean(st.b), i: Boolean(st.i), u: Boolean(st.u), s: Boolean(st.s) };
    if (st.sz && Number.isFinite(Number(st.sz))) out.sz = Math.max(5, Math.min(144, Math.round(Number(st.sz) * 2) / 2));
    const font = primaryFontName(st.f);
    if (font) out.f = font.slice(0, 120);
    if (st.c && /^#[0-9a-f]{6}$/i.test(st.c)) out.c = st.c.toUpperCase();
    return out;
  });
}

function fontFamily(list) {
  const names = [];
  for (const name of String(list || '').split('|').filter(Boolean)) {
    names.push(name);
    if (FONT_FALLBACK[name]) names.push(...FONT_FALLBACK[name].split('|'));
  }
  return [...new Set(names)].map((n) => `"${n.replace(/["\\]/g, '')}"`)
    .concat(['-apple-system', 'BlinkMacSystemFont', '"PingFang SC"', '"Microsoft YaHei"', 'sans-serif']).join(', ');
}

/** CSS of a run style from the page view's tables. */
function runCss(style) {
  if (!style) return {};
  const css = {};
  if (style.b) css.fontWeight = '700';
  if (style.i) css.fontStyle = 'italic';
  const lines = [style.u ? 'underline' : '', style.s ? 'line-through' : ''].filter(Boolean);
  if (lines.length) css.textDecorationLine = lines.join(' ');
  if (style.sz) css.fontSize = `${style.va ? style.sz * 0.65 : style.sz}pt`;
  if (style.va) css.verticalAlign = style.va === 'sup' ? 'super' : 'sub';
  if (style.c) css.color = style.c;
  if (style.hl || style.bg) css.backgroundColor = style.hl || style.bg;
  if (style.caps) css.textTransform = 'uppercase';
  if (style.sc) css.fontVariant = 'small-caps';
  if (style.h) css.display = 'none';
  if (style.f) css.fontFamily = fontFamily(style.f);
  return css;
}

function styledSpan(text, style) {
  const span = h('span', { class: 'de-run', text });
  Object.assign(span.style, runCss(style));
  span.runStyle = style;
  return span;
}

const pageLook = () => (currentUnit && currentUnit.look) || null;
const runStyleOf = (i) => { const look = pageLook(); return look && look.runs ? look.runs[i] : null; };
const paraStyleOf = (i) => { const look = pageLook(); return look && look.paras ? look.paras[i] : null; };

/** A converted picture without the blank page around it. */
function trimMargins(src) {
  return new Promise((resolve) => {
    const img = new Image();
    img.onerror = () => resolve(src);
    img.onload = () => {
      try {
        const w = img.naturalWidth;
        const hgt = img.naturalHeight;
        const canvas = document.createElement('canvas');
        canvas.width = w;
        canvas.height = hgt;
        const ctx = canvas.getContext('2d', { willReadFrequently: true });
        ctx.drawImage(img, 0, 0);
        const data = ctx.getImageData(0, 0, w, hgt).data;
        let top = hgt; let left = w; let right = -1; let bottom = -1;
        for (let y = 0; y < hgt; y++) {
          const row = y * w * 4;
          for (let x = 0; x < w; x++) {
            const i = row + x * 4;
            if (data[i + 3] > 16 && (data[i] < 245 || data[i + 1] < 245 || data[i + 2] < 245)) {
              if (x < left) left = x;
              if (x > right) right = x;
              if (y < top) top = y;
              bottom = y;
            }
          }
        }
        if (right < 0) { resolve(src); return; }
        const pad = 2;
        left = Math.max(0, left - pad); top = Math.max(0, top - pad);
        right = Math.min(w - 1, right + pad); bottom = Math.min(hgt - 1, bottom + pad);
        const out = document.createElement('canvas');
        out.width = right - left + 1;
        out.height = bottom - top + 1;
        out.getContext('2d').drawImage(canvas, left, top, out.width, out.height, 0, 0, out.width, out.height);
        resolve(out.toDataURL('image/png'));
      } catch { resolve(src); }
    };
    img.src = src;
  });
}

/** Fetch a Word image, assembling multiple chunks transparently when it exceeds the RPC line limit. */
async function loadMedia(docId, mediaId) {
  let offset = 0;
  let mimeType = '';
  let trim = false;
  const parts = [];
  let totalBytes = 0;
  let singleData = null;
  do {
    const r = await P.ask('doc-media', offset ? { docId, mediaId, offset } : { docId, mediaId });
    if (!r || !r.image) return { unsupported: r && r.unsupported };
    mimeType = mimeType || r.image.mimeType;
    trim = trim || Boolean(r.image.trim);
    if (offset === 0 && !r.next) {
      singleData = r.image.data;
      break;
    }
    const bin = atob(r.image.data);
    const bytes = new Uint8Array(bin.length);
    for (let i = 0; i < bin.length; i++) bytes[i] = bin.charCodeAt(i);
    parts.push(bytes);
    totalBytes += bytes.length;
    offset = r.next || 0;
  } while (offset);

  let data = singleData;
  if (data === null) {
    const joined = new Uint8Array(totalBytes);
    let pos = 0;
    for (const part of parts) { joined.set(part, pos); pos += part.length; }
    let bin = '';
    for (let i = 0; i < joined.length; i += 0x8000) {
      bin += String.fromCharCode.apply(null, joined.subarray(i, i + 0x8000));
    }
    data = btoa(bin);
  }
  const src = `data:${mimeType};base64,${data}`;
  return { src: trim ? await trimMargins(src) : src };
}

/** A picture text does not wrap around takes no room: it sits at its offset from the paragraph. */
function placeImage(el, at, pad) {
  if (!at) {
    if (pad) el.style.marginTop = `${pad}px`;
    return;
  }
  el.classList.add('de-img-free');
  el.style.left = at.px ? `calc(${at.x}px - var(--page-ml))` : `${at.x}px`;
  // Measured from the page or its margin: such a picture belongs to a paragraph near the top.
  el.style.top = at.py === 'page' ? `calc(${at.y}px - var(--page-mt))` : `${at.y}px`;
  if (at.behind) el.style.zIndex = '-1';
}

/** An image of the document, loaded once per file version. Cross-device shared files show a placeholder. */
function imageEl(token, pad) {
  const hasSize = token.w > 0 && token.h > 0;
  const phW = token.w || 120;
  const phH = token.h || 80;
  const holder = h('span', { class: 'de-img-ph', title: T.image, contenteditable: 'false' });
  placeImage(holder, token.at, pad);
  holder.style.width = `${phW}px`;
  holder.style.aspectRatio = `${phW} / ${phH}`;
  holder.append(h('span', { text: T.image }));
  if (!currentUnit) return holder;
  const docId = docIdOf();
  const key = `${docId}:${currentUnit.version}:${token.img}`;
  if (!images.has(key)) {
    while (images.size >= MAX_IMAGES) images.delete(images.keys().next().value);
    images.set(key, loadMedia(docId, token.img).catch(() => {
      images.delete(key);
      return {};
    }));
  }
  holder.classList.add('is-loading');
  images.get(key).then(({ src, unsupported }) => {
    holder.classList.remove('is-loading');
    if (!holder.isConnected) return;
    if (!src) {
      holder.firstChild.textContent = unsupported ? T.imageUnsupported(unsupported) : T.image;
      return;
    }
    const img = h('img', { class: 'de-img', src, alt: T.image, draggable: 'false' });
    if (hasSize) {
      img.style.width = `${token.w}px`;
      img.style.aspectRatio = `${token.w} / ${token.h}`;
    }
    placeImage(img, token.at, pad);
    img.addEventListener('error', () => {
      if (img.isConnected) {
        holder.firstChild.textContent = T.image;
        img.replaceWith(holder);
      }
    }, { once: true });
    holder.replaceWith(img);
  });
  return holder;
}

/** Fill a paragraph's text with its runs and set its line height. */
function fillRuns(host, item) {
  drawRuns(host, item);
  if (host.parentElement) paintLines(host.parentElement, item);
}

/** The runs come from formatDrafts when formatted, else look.r. */
function drawRuns(host, item) {
  const look = item.look || {};
  host.replaceChildren();
  if (formatDrafts.has(item.id)) {
    for (const run of formatDrafts.get(item.id)) {
      if (run.text) host.append(styledSpan(run.text, run.style));
    }
    spaceRuns(host);
    return;
  }
  const value = drafts.has(item.id) ? drafts.get(item.id) : item.value;
  if (drafts.has(item.id) || !look.r) {
    if (value) host.append(document.createTextNode(value));
    return;
  }
  let at = 0;
  for (const run of look.r) {
    if (run.n !== undefined) {
      const text = value.slice(at, at + run.n);
      at += run.n;
      if (text) host.append(styledSpan(text, runStyleOf(run.s)));
    } else if (run.t !== undefined) host.append(styledSpan(run.t, runStyleOf(run.s)));
    else if (run.tab) {
      const tab = styledSpan('\u2003\u2003', runStyleOf(run.s));
      tab.classList.add('de-tab');
      host.append(tab);
    } else if (run.br) host.append(h('br'));
    else if (run.img) host.append(imageEl(run, linePad(run.h, look, host.parentElement)));
    else if (run.obj) host.append(h('span', { class: 'de-obj', text: T.object, contenteditable: 'false' }));
  }
  // A paragraph cut short for size shows its shortened end too.
  if (look.r.some((r) => r.n !== undefined) && at < value.length) host.append(document.createTextNode(value.slice(at)));
  spaceRuns(host);
}

/** Space between Chinese and Latin text, also where one run ends and the next begins. */
function spaceRuns(host) {
  const text = (el) => (el && el.matches('.de-run') ? el.textContent : '');
  const around = [...host.children].map((el) => [el, text(el), text(el.previousElementSibling), text(el.nextElementSibling)]);
  for (const [el, own, before, after] of around) if (own) spaceText(el, own, before, after);
}

function paragraphCss(style, page) {
  const css = {};
  if (!style) return css;
  Object.assign(css, runCss(runStyleOf(style.m)));
  delete css.backgroundColor;
  delete css.verticalAlign;
  delete css.display;
  if (style.al) css.textAlign = style.al;
  if (style.il) css.marginLeft = `${style.il}px`;
  if (style.ir) css.marginRight = `${style.ir}px`;
  if (style.fi) css.textIndent = `${style.fi}px`;
  if (page.char) css.letterSpacing = `${page.char}px`;
  if (!style.nw) { css.orphans = '2'; css.widows = '2'; }
  if (style.bg) css.backgroundColor = style.bg;
  for (const [side, b] of Object.entries(style.bd || {})) {
    const name = side[0].toUpperCase() + side.slice(1);
    css[`border${name}`] = `${b.w}pt solid ${b.c}`;
    css[`padding${name}`] = `${b.gap}pt`;
  }
  return css;
}

function paragraphEl(item, inCell, page) {
  const look = item.look || {};
  const style = paraStyleOf(look.p);
  const writable = isWritable();
  const editable = item.editable && writable;
  const wrap = h('div', {
    class: `de-pw${item.editable ? '' : ' is-locked'}${selectedId === item.id ? ' is-selected' : ''}`,
    'data-item-id': item.id,
    title: writable && !item.editable ? T.lockedPara : undefined,
  });
  if (style) {
    // Margins, not padding: neighbours share the larger one, and it goes away at a page break.
    if (style.sb) wrap.style.marginTop = `${style.sb}px`;
    if (style.sa) wrap.style.marginBottom = `${style.sa}px`;
    if (style.kl) wrap.style.breakInside = 'avoid';
    if (style.kn && !inCell) wrap.style.breakAfter = 'avoid';
  }
  const para = h('div', { class: 'de-p' });
  para.pageGeometry = page;
  para.inCell = inCell;
  Object.assign(para.style, paragraphCss(style, page));
  if (look.l) {
    const mark = styledSpan(look.l.t, runStyleOf(look.l.s));
    mark.classList.add('de-mark');
    mark.setAttribute('contenteditable', 'false');
    const hanging = style && style.fi < 0 ? -style.fi : 0;
    if (look.l.tab) mark.style.minWidth = hanging ? `${hanging}px` : '2em';
    else mark.style.marginRight = '0.3em';
    para.append(mark);
  }
  const host = h('span', { class: 'de-t' });
  para.append(host);
  fillRuns(host, item);
  wrap.append(para);

  if (editable) {
    host.setAttribute('contenteditable', 'plaintext-only');
    host.setAttribute('spellcheck', 'false');
    host.setAttribute('role', 'textbox');
    host.setAttribute('aria-label', item.id);
    wireParagraph(host, item);
    // Clicks beside the text (an empty line, the indent) still edit this paragraph.
    para.addEventListener('mousedown', (e) => {
      if (host.contains(e.target)) return;
      e.preventDefault();
      placeCaret(host, true);
    });
  } else {
    wrap.addEventListener('click', () => selectItem(item.id));
  }

  if (item.editable && writable) {
    const tools = h('div', { class: 'de-ptools' });
    tools.append(h('button', {
      type: 'button',
      class: 'de-btn de-icon',
      'data-role': 'revert-item',
      hidden: !isItemDirty(item.id),
      title: T.revertPara,
      'aria-label': T.revertPara,
      onmousedown: (e) => e.preventDefault(),
      onclick: (e) => {
        e.stopPropagation();
        drafts.delete(item.id);
        formatDrafts.delete(item.id);
        fillRuns(host, item);
        renderToolbar();
        syncWordFormatBar();
        syncWorkspaceMarks();
        syncAiDraftHint();
      },
    }, iconEl('undo')));
    if (canAsk()) {
      tools.append(h('button', {
        type: 'button',
        class: 'de-btn de-icon',
        title: T.askPara,
        'aria-label': T.askPara,
        onmousedown: (e) => e.preventDefault(),
        onclick: (e) => {
          e.stopPropagation();
          selectItem(item.id);
          openComposer(item.id);
        },
      }, iconEl('spark')));
    }
    wrap.append(tools);
  }
  return wrap;
}

function caretOffset(host) {
  const sel = window.getSelection();
  if (!sel || !sel.rangeCount || !sel.isCollapsed) return -1;
  const range = sel.getRangeAt(0);
  if (!host.contains(range.startContainer)) return -1;
  const before = document.createRange();
  before.selectNodeContents(host);
  before.setEnd(range.startContainer, range.startOffset);
  return before.toString().length;
}

function selectionOffsets(host) {
  const sel = window.getSelection();
  if (!sel || !sel.rangeCount) return null;
  const range = sel.getRangeAt(0);
  if (!host.contains(range.startContainer) || !host.contains(range.endContainer)) return null;
  const preStart = document.createRange();
  preStart.selectNodeContents(host);
  preStart.setEnd(range.startContainer, range.startOffset);
  const start = preStart.toString().length;
  const preEnd = document.createRange();
  preEnd.selectNodeContents(host);
  preEnd.setEnd(range.endContainer, range.endOffset);
  const end = preEnd.toString().length;
  return start <= end ? { start, end } : { start: end, end: start };
}

function restoreSelection(host, start, end) {
  host.focus({ preventScroll: true });
  const walker = document.createTreeWalker(host, NodeFilter.SHOW_TEXT);
  let node = walker.nextNode();
  let pos = 0;
  let startNode = null;
  let startOffset = 0;
  let endNode = null;
  let endOffset = 0;
  while (node) {
    const len = node.nodeValue.length;
    if (!startNode && pos + len >= start) {
      startNode = node;
      startOffset = Math.max(0, start - pos);
    }
    if (!endNode && pos + len >= end) {
      endNode = node;
      endOffset = Math.max(0, end - pos);
      break;
    }
    pos += len;
    node = walker.nextNode();
  }
  const range = document.createRange();
  if (startNode && endNode) {
    range.setStart(startNode, startOffset);
    range.setEnd(endNode, endOffset);
  } else {
    range.selectNodeContents(host);
    range.collapse(false);
  }
  const sel = window.getSelection();
  sel.removeAllRanges();
  sel.addRange(range);
}

function wordHostOf(itemId) {
  if (!itemId) return null;
  return root.querySelector(`.de-pw[data-item-id="${CSS.escape(itemId)}"] .de-t[contenteditable]`);
}

function captureWordSelection() {
  if (!active || !isWord()) return null;
  const sel = window.getSelection();
  if (sel && sel.rangeCount) {
    const anchor = sel.anchorNode && (sel.anchorNode.nodeType === 1 ? sel.anchorNode : sel.anchorNode.parentElement);
    const host = anchor && anchor.closest && anchor.closest('.de-pw .de-t[contenteditable]');
    if (host) {
      const row = host.closest('.de-pw');
      const itemId = row && row.dataset.itemId;
      const off = selectionOffsets(host);
      if (itemId && off) {
        savedWordSel = { itemId, start: off.start, end: off.end };
        return savedWordSel;
      }
    }
  }
  if (selectedId) {
    const it = itemById(selectedId);
    if (it && it.editable) {
      if (savedWordSel && savedWordSel.itemId === selectedId) return savedWordSel;
      return { itemId: selectedId, start: 0, end: 0 };
    }
  }
  return null;
}

function stepPresetSize(current, delta) {
  const cur = Number(current) || 11;
  if (delta > 0) {
    for (const sz of WORD_SIZES) if (sz > cur + 0.01) return sz;
    return Math.min(144, cur + 2);
  }
  for (let i = WORD_SIZES.length - 1; i >= 0; i -= 1) if (WORD_SIZES[i] < cur - 0.01) return WORD_SIZES[i];
  return Math.max(5, cur - 1);
}

function applyWordFormat(kind, val) {
  if (!active || !isWord() || !isWritable()) return false;
  const sel = captureWordSelection();
  if (!sel) return false;
  const item = itemById(sel.itemId);
  if (!item || !item.editable) return false;
  const host = wordHostOf(item.id);
  const runs = currentRunsOf(item);
  const hasRange = sel.end > sel.start;
  const covered = hasRange ? runsInSelection(runs, sel.start, sel.end) : runs;

  let nextRuns;
  if (kind === 'bold' || kind === 'italic' || kind === 'underline') {
    const key = kind === 'bold' ? 'b' : kind === 'italic' ? 'i' : 'u';
    const turnOn = !covered.every((r) => Boolean(r.style && r.style[key]));
    nextRuns = applyStyleRange(runs, sel.start, sel.end, (st) => {
      if (turnOn) st[key] = 1;
      else delete st[key];
    });
  } else if (kind === 'font') {
    const font = String(val || '').trim();
    if (!font) return false;
    nextRuns = applyStyleRange(runs, sel.start, sel.end, (st) => { st.f = font; });
  } else if (kind === 'size') {
    const sz = Number(val);
    if (!Number.isFinite(sz) || sz < 5 || sz > 144) return false;
    const clamped = Math.round(sz * 2) / 2;
    nextRuns = applyStyleRange(runs, sel.start, sel.end, (st) => { st.sz = clamped; });
  } else if (kind === 'growStep' || kind === 'shrinkStep' || kind === 'grow1' || kind === 'shrink1') {
    nextRuns = applyStyleRange(runs, sel.start, sel.end, (st) => {
      const cur = Number(st.sz) || 11;
      if (kind === 'growStep') st.sz = stepPresetSize(cur, 1);
      else if (kind === 'shrinkStep') st.sz = stepPresetSize(cur, -1);
      else if (kind === 'grow1') st.sz = Math.min(144, Math.round((cur + 1) * 2) / 2);
      else st.sz = Math.max(5, Math.round((cur - 1) * 2) / 2);
    });
  } else {
    return false;
  }

  P.embed?.changed?.();
  queuePartnerSave();
  formatDrafts.set(item.id, nextRuns);
  const fullText = nextRuns.map((r) => r.text).join('');
  if (fullText !== item.value) drafts.set(item.id, fullText);
  if (host) {
    fillRuns(host, item);
    restoreSelection(host, sel.start, sel.end);
    savedWordSel = { itemId: item.id, start: sel.start, end: sel.end };
  }
  renderToolbar();
  syncWordFormatBar();
  syncWorkspaceMarks();
  syncAiDraftHint();
  return true;
}

function formatSizeLabel(sz) {
  if (P.lang === 'zh' && ZH_SIZE_NAMES[sz]) return `${sz} ${ZH_SIZE_NAMES[sz]}`;
  return String(sz);
}

function renderWordFormatBar() {
  if (!active || !isWord() || !isWritable()) {
    wordBarEl.hidden = true;
    return;
  }
  wordBarEl.hidden = false;
  if (!wordFontSelectEl) {
    wordFontSelectEl = h('select', {
      class: 'de-fmt-select de-fmt-font',
      'aria-label': T.fmtFont,
      title: T.fmtFont,
      onmousedown: () => { captureWordSelection(); },
      onfocus: () => { captureWordSelection(); },
      onchange: () => {
        if (wordFontSelectEl.value) applyWordFormat('font', wordFontSelectEl.value);
      },
    });
    wordSizeSelectEl = h('select', {
      class: 'de-fmt-select de-fmt-size',
      'aria-label': T.fmtSize,
      title: T.fmtSize,
      onmousedown: () => { captureWordSelection(); },
      onfocus: () => { captureWordSelection(); },
      onchange: () => {
        if (wordSizeSelectEl.value) applyWordFormat('size', Number(wordSizeSelectEl.value));
      },
    });
    const mkBtn = (cls, text, kind) => h('button', {
      type: 'button',
      class: `de-fmt-btn ${cls}`,
      text,
      onmousedown: (e) => { e.preventDefault(); captureWordSelection(); },
      onclick: () => applyWordFormat(kind),
    });
    wordGrowBtn = mkBtn('de-fmt-sz', 'A+', 'growStep');
    wordShrinkBtn = mkBtn('de-fmt-sz', 'A-', 'shrinkStep');
    wordBoldBtn = mkBtn('de-fmt-b', 'B', 'bold');
    wordItalicBtn = mkBtn('de-fmt-i', 'I', 'italic');
    wordUnderlineBtn = mkBtn('de-fmt-u', 'U', 'underline');
    wordBarEl.replaceChildren(
      wordFontSelectEl,
      wordSizeSelectEl,
      wordGrowBtn,
      wordShrinkBtn,
      h('span', { class: 'de-fmt-sep', 'aria-hidden': 'true' }),
      wordBoldBtn,
      wordItalicBtn,
      wordUnderlineBtn,
    );
  }
  wordFontSelectEl.title = T.fmtFont;
  wordFontSelectEl.setAttribute('aria-label', T.fmtFont);
  wordSizeSelectEl.title = T.fmtSize;
  wordSizeSelectEl.setAttribute('aria-label', T.fmtSize);
  wordGrowBtn.title = `${T.fmtGrow} (${MOD_KEY}⇧> / ${MOD_KEY}])`;
  wordGrowBtn.setAttribute('aria-label', T.fmtGrow);
  wordShrinkBtn.title = `${T.fmtShrink} (${MOD_KEY}⇧< / ${MOD_KEY}[)`;
  wordShrinkBtn.setAttribute('aria-label', T.fmtShrink);
  wordBoldBtn.title = `${T.fmtBold} (${MOD_KEY}B)`;
  wordBoldBtn.setAttribute('aria-label', T.fmtBold);
  wordItalicBtn.title = `${T.fmtItalic} (${MOD_KEY}I)`;
  wordItalicBtn.setAttribute('aria-label', T.fmtItalic);
  wordUnderlineBtn.title = `${T.fmtUnderline} (${MOD_KEY}U)`;
  wordUnderlineBtn.setAttribute('aria-label', T.fmtUnderline);
  syncWordFormatBar();
  syncOverflowFades();
}

function syncWordFormatBar() {
  if (!active || !isWord() || !isWritable() || !wordFontSelectEl) return;
  const sel = captureWordSelection();
  const item = sel && itemById(sel.itemId);
  const canFmt = Boolean(item && item.editable && !saving && !loadingUnit);

  for (const el of [wordFontSelectEl, wordSizeSelectEl, wordGrowBtn, wordShrinkBtn, wordBoldBtn, wordItalicBtn, wordUnderlineBtn]) {
    el.disabled = !canFmt;
  }

  let covered = [];
  if (canFmt) {
    const runs = currentRunsOf(item);
    covered = sel.end > sel.start ? runsInSelection(runs, sel.start, sel.end) : runsInSelection(runs, sel.start, sel.start);
  }

  const allBold = canFmt && covered.length > 0 && covered.every((r) => Boolean(r.style && r.style.b));
  const allItalic = canFmt && covered.length > 0 && covered.every((r) => Boolean(r.style && r.style.i));
  const allUnderline = canFmt && covered.length > 0 && covered.every((r) => Boolean(r.style && r.style.u));
  wordBoldBtn.classList.toggle('is-active', allBold);
  wordBoldBtn.setAttribute('aria-pressed', allBold ? 'true' : 'false');
  wordItalicBtn.classList.toggle('is-active', allItalic);
  wordItalicBtn.setAttribute('aria-pressed', allItalic ? 'true' : 'false');
  wordUnderlineBtn.classList.toggle('is-active', allUnderline);
  wordUnderlineBtn.setAttribute('aria-pressed', allUnderline ? 'true' : 'false');

  const fonts = [...new Set(covered.map((r) => primaryFontName(r.style && r.style.f)).filter(Boolean))];
  const curFont = fonts.length === 1 ? fonts[0] : '';
  const fontOpts = [];
  if (fonts.length > 1) fontOpts.push(h('option', { value: '', text: T.fmtMixed, disabled: true }));
  else if (!curFont) fontOpts.push(h('option', { value: '', text: T.fmtDefaultFont }));
  else if (!WORD_FONTS.some((f) => f.value === curFont)) fontOpts.push(h('option', { value: curFont, text: curFont }));
  for (const f of WORD_FONTS) {
    fontOpts.push(h('option', { value: f.value, text: P.lang === 'zh' ? f.zh : f.en }));
  }
  wordFontSelectEl.replaceChildren(...fontOpts);
  wordFontSelectEl.value = curFont;

  const sizes = [...new Set(covered.map((r) => (r.style && r.style.sz ? Number(r.style.sz) : 0)).filter(Boolean))];
  const curSize = sizes.length === 1 ? sizes[0] : 0;
  const sizeOpts = [];
  if (sizes.length > 1) sizeOpts.push(h('option', { value: '', text: T.fmtMixed, disabled: true }));
  else if (!curSize) sizeOpts.push(h('option', { value: '', text: '—' }));
  const allSizes = curSize && !WORD_SIZES.includes(curSize)
    ? [...WORD_SIZES, curSize].sort((a, b) => a - b)
    : WORD_SIZES;
  for (const sz of allSizes) {
    sizeOpts.push(h('option', { value: String(sz), text: formatSizeLabel(sz) }));
  }
  wordSizeSelectEl.replaceChildren(...sizeOpts);
  wordSizeSelectEl.value = curSize ? String(curSize) : '';
}

document.addEventListener('selectionchange', () => {
  if (!active || !isWord() || !isWritable()) return;
  const sel = window.getSelection();
  if (!sel || !sel.rangeCount) return;
  const anchor = sel.anchorNode && (sel.anchorNode.nodeType === 1 ? sel.anchorNode : sel.anchorNode.parentElement);
  const host = anchor && anchor.closest && anchor.closest('.de-pw .de-t[contenteditable]');
  if (!host) return;
  const row = host.closest('.de-pw');
  const itemId = row && row.dataset.itemId;
  if (itemId && itemId !== selectedId) {
    selectedId = itemId;
    syncWorkspaceMarks();
    syncAiScope();
  }
  captureWordSelection();
  syncWordFormatBar();
});

function placeCaret(host, atEnd) {
  host.focus({ preventScroll: true });
  const range = document.createRange();
  range.selectNodeContents(host);
  range.collapse(!atEnd);
  const sel = window.getSelection();
  sel.removeAllRanges();
  sel.addRange(range);
}

const cleanText = (text) => String(text || '').replace(/[\r\n\t\u2028\u2029]+/g, ' ');

function wireParagraph(host, item) {
  host.addEventListener('focus', () => {
    selectItem(item.id);
    captureWordSelection();
    syncWordFormatBar();
  });
  host.addEventListener('beforeinput', (e) => {
    if (e.inputType === 'insertParagraph' || e.inputType === 'insertLineBreak') {
      e.preventDefault();
      status(T.wordEnterHint, false, null, 3000);
    }
  });
  host.addEventListener('paste', (e) => {
    const text = e.clipboardData && e.clipboardData.getData('text/plain');
    e.preventDefault();
    if (!text) return;
    const clean = cleanText(text);
    document.execCommand('insertText', false, clean);
    if (clean !== text) status(T.wordPlainHint, false, null, 3000);
  });
  host.addEventListener('drop', (e) => e.preventDefault());
  host.addEventListener('input', () => {
    let value = host.textContent;
    if (/[\r\n\t\u2028\u2029]/.test(value)) {
      value = cleanText(value);
      host.textContent = value;
      placeCaret(host, true);
      status(T.wordPlainHint, false, null, 3000);
    }
    if (formatDrafts.has(item.id)) {
      const nextRuns = applyTextDiffToRuns(formatDrafts.get(item.id), value);
      formatDrafts.set(item.id, nextRuns);
    }
    setDraft(item.id, value);
    paintLines(host.parentElement, item);
    captureWordSelection();
    syncWordFormatBar();
  });
  host.addEventListener('keydown', (e) => {
    if (e.isComposing) return;
    if ((e.metaKey || e.ctrlKey) && (e.key.toLowerCase() === 's' || e.key === 'Enter')) {
      e.preventDefault();
      e.stopPropagation();
      saveEdits({ announceNoop: true });
      return;
    }
    if (e.key === 'Enter') {
      e.preventDefault();
      stepWordFocus(item.id, e.shiftKey ? -1 : 1);
      return;
    }
    const at = caretOffset(host);
    if ((e.key === 'ArrowUp' || e.key === 'ArrowLeft') && at === 0) {
      if (stepWordFocus(item.id, -1)) e.preventDefault();
    } else if ((e.key === 'ArrowDown' || e.key === 'ArrowRight') && at === host.textContent.length) {
      if (stepWordFocus(item.id, 1)) e.preventDefault();
    }
  });
}

/** Paragraphs of consecutive cells of one table, laid out as that table. */
function tableEl(group, tableIndex, page) {
  const look = pageLook();
  const meta = (look && look.tables && look.tables[tableIndex]) || { cols: [] };
  const rows = new Map();
  for (const item of group) {
    const cell = item.look.cell;
    if (!rows.has(cell.r)) rows.set(cell.r, new Map());
    const row = rows.get(cell.r);
    if (!row.has(cell.c)) row.set(cell.c, { cell, items: [] });
    row.get(cell.c).items.push(item);
  }
  const table = h('table', { class: 'de-tbl' });
  const total = meta.cols.reduce((a, b) => a + b, 0);
  if (total) {
    table.style.width = `${Math.round(total)}px`;
    table.append(h('colgroup', null, ...meta.cols.map((w) => {
      const col = h('col');
      col.style.width = `${(w / total * 100).toFixed(2)}%`;
      return col;
    })));
  }
  if (meta.al === 'center') table.style.marginInline = 'auto';
  else if (meta.al === 'right') table.style.marginLeft = 'auto';
  const border = meta.b ? `${meta.b.w}pt solid ${meta.b.c}` : '';
  const tablePad = meta.pad || [0, 7.2, 0, 7.2];
  const tbody = h('tbody');
  const thead = h('thead');
  let heading = true; // header rows are the ones the table starts with; Word repeats them on every page
  const opened = new Map(); // column -> td that a vertical merge continues
  for (const r of [...rows.keys()].sort((a, b) => a - b)) {
    const tr = h('tr');
    const rule = ([...rows.get(r).values()].find(({ cell }) => cell.c === 0) || {}).cell || {};
    if (rule.rh) tr.style.height = `${rule.rh}px`;
    if (rule.rs) tr.style.breakInside = 'avoid';
    heading = heading && Boolean(rule.hd);
    for (const c of [...rows.get(r).keys()].sort((a, b) => a - b)) {
      const { cell, items } = rows.get(r).get(c);
      const continued = cell.vm === 'c' && opened.get(c);
      if (continued) {
        continued.rowSpan += 1;
        // Text of a merged-away cell (usually none) stays editable in the cell it joins.
        for (const item of items) if (item.value || !item.editable) continued.append(paragraphEl(item, true, page));
        continue;
      }
      const td = h('td');
      td.style.padding = tablePad.map((side, i) => `${(cell.pad && cell.pad[i]) ?? side}px`).join(' ');
      if (cell.cs) td.colSpan = cell.cs;
      if (cell.bg) td.style.backgroundColor = cell.bg;
      if (cell.va) td.style.verticalAlign = cell.va === 'center' ? 'middle' : 'bottom';
      if (border) td.style.border = border;
      if (cell.vm === 'r') opened.set(c, td); else opened.delete(c);
      for (const item of items) td.append(paragraphEl(item, true, page));
      tr.append(td);
    }
    (heading ? thead : tbody).append(tr);
  }
  if (thead.childElementCount) table.append(thead);
  table.append(tbody);
  return table;
}

/** A paragraph's text, and what follows a page break inside it, as separate blocks. */
function splitAtPageBreaks(look) {
  const pieces = [[]];
  for (const run of look.r || []) {
    if (run.br === 'page') pieces.push([]); else pieces.at(-1).push(run);
  }
  return pieces;
}

function renderWordWorkspace() {
  const items = currentUnit.items || [];
  const top = workspaceEl.scrollTop;
  const pages = pageDesk();
  if (!items.length) {
    pages.at(1);
    pages.append(h('div', { class: 'de-empty-state', text: T.emptyWord }));
  }
  let previous = null;
  for (let i = 0; i < items.length; i++) {
    const item = items[i];
    const look = item.look || {};
    const page = pages.at(Number(item.id.slice(1)));
    if (look.cell) {
      const group = [item];
      while (i + 1 < items.length && items[i + 1].look && items[i + 1].look.cell && items[i + 1].look.cell.t === look.cell.t) group.push(items[++i]);
      pages.append(tableEl(group, look.cell.t, page));
      previous = null;
      if (group.some((g) => g.look.se)) pages.endSection();
      continue;
    }
    if (look.pb) pages.breakPage();
    const pieces = item.editable ? [look.r] : splitAtPageBreaks(look);
    pieces.forEach((runs, n) => {
      if (n) {
        pages.breakPage();
        // Nothing after the break: the next paragraph starts the page.
        if (n === pieces.length - 1 && !runs.length) return;
      }
      const el = paragraphEl(pieces.length > 1 ? { ...item, look: { ...look, r: runs, ...(n ? { l: undefined } : {}) } } : item, false, page);
      const style = paraStyleOf(look.p);
      // Word drops the space above a paragraph that starts a page.
      if (n || pages.broken) el.style.marginTop = '0';
      // Contextual spacing: no space between paragraphs of the same style.
      if (previous && style && style.cs && previous.look.p === look.p) {
        el.style.marginTop = '0';
        previous.el.style.marginBottom = '0';
      }
      pages.append(el);
      previous = { el, look };
    });
    if (look.se) pages.endSection();
  }
  pages.done();
  showDesk(pages.desk, top);
}

// ---- ui/doc/render.js

// Moving between sections and ranges, focus, and drawing the toolbar, banners and workspace.
// Part of the Word and Excel editor: scripts/build.cjs joins ui/doc/*.js into one function, so
// these files share their variables.

// ------------------------------------------------------------------ Navigation (units & Excel ranges)
async function navigateUnit(unitId, range, opts) {
  if (!active || !docState) return false;
  const options = opts || {};
  const sameUnit = unitId === currentUnitId;
  const sameRange = !isExcel() || !range || range.toUpperCase() === String(currentRange || '').toUpperCase();
  if (sameUnit && sameRange && !options.force) return true;
  if (!await confirmDiscardDrafts()) {
    P.renderChrome();
    return false;
  }
  return await loadUnit(unitId, range, { remember: options.remember !== false, focusId: options.focusId });
}

async function shiftExcelRange(dCol, dRow) {
  if (!isExcel() || !currentUnit) return;
  const { start, end } = parseExactRange(currentUnit.range);
  const cols = end.col - start.col + 1;
  const rows = end.row - start.row + 1;
  let nextStartCol = start.col + dCol * cols;
  let nextStartRow = start.row + dRow * rows;
  nextStartCol = Math.max(1, Math.min(MAX_EXCEL_COL - cols + 1, nextStartCol));
  nextStartRow = Math.max(1, Math.min(MAX_EXCEL_ROW - rows + 1, nextStartRow));
  const nextRange = formatRange(nextStartCol, nextStartRow, nextStartCol + cols - 1, nextStartRow + rows - 1);
  if (nextRange === currentUnit.range) return;
  await navigateUnit(currentUnit.id, nextRange, { remember: false });
}

// ------------------------------------------------------------------ Focus & Selection helpers
function selectItem(id, opts) {
  const options = opts || {};
  if (editingCellId && editingCellId !== id) commitActiveCellEdit(false);
  selectedId = id;
  syncWorkspaceMarks();
  syncWordFormatBar();
  syncExcelFormulaBar();
  syncAiScope();
  if (options.scroll) {
    const target = root.querySelector(`[data-item-id="${CSS.escape(id)}"]`);
    if (target) target.scrollIntoView({ block: 'nearest', inline: 'nearest' });
  }
}

function focusItem(id, atStart) {
  selectItem(id, { scroll: true });
  if (isWord()) {
    const host = root.querySelector(`.de-pw[data-item-id="${CSS.escape(id)}"] .de-t[contenteditable]`);
    if (host) placeCaret(host, !atStart);
  } else if (isExcel()) {
    const cell = root.querySelector(`.de-cell[data-item-id="${CSS.escape(id)}"]`);
    if (cell) cell.focus();
  }
}

/** Move to the next (or previous) editable paragraph; false when there is none. */
function stepWordFocus(fromId, delta) {
  if (!currentUnit) return false;
  const editableItems = currentUnit.items.filter((it) => it.editable);
  const idx = editableItems.findIndex((it) => it.id === fromId);
  const next = editableItems[idx + delta];
  if (next) focusItem(next.id, delta > 0);
  return Boolean(next);
}

// ------------------------------------------------------------------ Rendering
function renderAll(opts) {
  if (!active) return;
  const options = opts || {};
  syncLang();
  const word = isWord();
  const excel = isExcel();
  root.classList.toggle('de-word', word);
  root.classList.toggle('de-excel', excel);
  root.classList.toggle('de-readonly', !isWritable());
  document.body.classList.toggle('doc-word', word);
  document.body.classList.toggle('doc-excel', excel);
  P.renderChrome();
  renderToolbar();
  renderWordFormatBar();
  renderExcelBar();
  renderExcelSheetTabs();
  renderBanners();
  if (options.rebuildWorkspace) renderWorkspace();
  else syncWorkspaceMarks();
  syncWordFormatBar();
  renderAiDock();
}

function renderToolbar() {
  if (!active) return;
  const word = isWord();
  const dirtyCount = dirtyItemCount();
  const writable = isWritable();

  if (docBarMetaEl) {
    if (word) {
      const label = paperLabel();
      docBarMetaEl.hidden = false;
      docBarMetaEl.replaceChildren(h('span', {
        class: 'de-unit-title',
        text: label,
        title: docState && docState.editing ? `${label} · ${T.editedCopyTip(docState.editing)}` : label,
      }));
    } else {
      docBarMetaEl.hidden = true;
      docBarMetaEl.replaceChildren();
    }
  }

  toolbarEl.hidden = !writable && dirtyCount === 0;
  toolbarEl.classList.toggle('has-drafts', dirtyCount > 0);
  const actions = [];
  if (dirtyCount > 0) {
    actions.push(
      h('span', { class: 'de-dirty-pill', title: T.unsaved(dirtyCount) },
        h('span', { class: 'de-dirty-num', text: String(dirtyCount) }),
        h('span', { class: 'de-dirty-txt', text: T.unsaved(dirtyCount) }),
      ),
      h('button', {
        type: 'button',
        class: 'de-btn de-ghost',
        disabled: saving,
        text: T.revert,
        onclick: revertAllDrafts,
      }),
    );
  }
  if (writable) {
    actions.push(h('button', {
      type: 'button',
      class: `de-btn de-primary${dirtyCount > 0 ? ' has-drafts' : ''}`,
      disabled: saving || loadingUnit || dirtyCount === 0,
      title: `${T.save} (${SAVE_SHORTCUT})`,
      onclick: () => saveEdits({ announceNoop: true }),
    }, iconEl('save'), saving ? T.saving : T.save));
  }
  toolbarActionsEl.replaceChildren(...actions);
  syncOverflowFades();
}

function paperLabel() {
  if (!pageCount || !pageParts.length) return T.wholeDoc;
  let papers = new Set(pageParts.map((part) => paperName(part.page)));
  // Pages of one size, some of them turned.
  if (papers.size > 1) papers = new Set(pageParts.map(({ page }) => paperName({ w: Math.min(page.w, page.h), h: Math.max(page.w, page.h) })));
  return T.pagesOn(papers.size === 1 ? [...papers][0] : T.mixedPaper, pageCount);
}

function renderBanners() {
  const nodes = [];
  if (loadError) {
    nodes.push(h('div', { class: 'de-banner de-banner-error' },
      h('span', { class: 'de-banner-msg', text: loadError }),
      h('div', { class: 'de-banner-actions' },
        h('button', { type: 'button', class: 'de-btn', text: P.t.refresh, onclick: () => reload() }),
      ),
    ));
  }
  if (externalChanged) {
    nodes.push(h('div', { class: 'de-banner' },
      h('span', { class: 'de-banner-msg', text: T.externalDirty }),
      h('div', { class: 'de-banner-actions' },
        h('button', {
          type: 'button',
          class: 'de-btn de-ghost',
          text: T.keepEditing,
          onclick: () => { externalChanged = false; renderBanners(); },
        }),
        h('button', {
          type: 'button',
          class: 'de-btn de-primary',
          text: T.reloadLatest,
          onclick: async () => {
            if (!await confirmDiscardDrafts({ allowSave: false })) return;
            await loadState().catch(() => {});
            await loadUnit(currentUnitId, isExcel() ? currentRange : undefined, { remember: false });
            status(T.changedOutside);
          },
        }),
      ),
    ));
  }
  const others = (docState && docState.requests ? docState.requests : []).filter((r) => !requestMatchesCurrent(r));
  if (others.length) {
    for (const r of others.slice(0, 3)) {
      const where = scopeText(r.unitId, r.range);
      nodes.push(h('div', { class: 'de-banner de-banner-info' },
        h('span', { class: 'de-banner-msg', text: r.proposal ? T.otherProposal(where) : T.otherWaiting(where) }),
        h('div', { class: 'de-banner-actions' },
          r.conflict ? h('span', { class: 'de-pill bad', text: T.badgeConflict }) : null,
          h('button', { type: 'button', class: 'de-btn', text: T.view, onclick: () => jumpToRequest(r) }),
        ),
      ));
    }
  }
  bannersEl.replaceChildren(...nodes);
}

function renderWorkspaceLoading() {
  clearPages();
  workspaceEl.replaceChildren(
    h('div', { class: 'de-loading', 'aria-busy': 'true' },
      h('div', { class: 'de-skel' }),
      h('div', { class: 'de-skel' }),
      h('div', { class: 'de-skel' }),
    ),
  );
}

function renderWorkspace() {
  if (!currentUnit) {
    clearPages();
    workspaceEl.replaceChildren();
    return;
  }
  if (currentUnit.kind === 'word') renderWordWorkspace();
  else renderExcelWorkspace();
  syncWorkspaceMarks();
}

/** Lightweight class & badge sync without destroying active inputs or scroll positions. */
function syncWorkspaceMarks() {
  if (!active || !currentUnit) return;
  const proposed = proposedItemIds();

  if (isWord()) {
    for (const row of workspaceEl.querySelectorAll('.de-pw')) {
      const id = row.dataset.itemId;
      const dirty = isItemDirty(id);
      const prop = proposed.has(id);
      row.classList.toggle('is-selected', id === selectedId);
      row.classList.toggle('is-dirty', dirty);
      row.classList.toggle('is-proposed', prop);
      const revertBtn = row.querySelector('[data-role="revert-item"]');
      if (revertBtn) revertBtn.hidden = !dirty;
    }
    return;
  }

  if (isExcel()) {
    const selCell = selectedId ? root.querySelector(`.de-cell[data-item-id="${CSS.escape(selectedId)}"]`) : null;
    const selAddr = selectedId ? parseCellAddr(selectedId) : null;
    const selColStart = selAddr ? selAddr.col : -1;
    const selColEnd = selAddr ? selAddr.col + Math.max(1, (selCell && selCell.colSpan) || 1) - 1 : -1;
    const selRowStart = selAddr ? selAddr.row : -1;
    const selRowEnd = selAddr ? selAddr.row + Math.max(1, (selCell && selCell.rowSpan) || 1) - 1 : -1;
    for (const th of workspaceEl.querySelectorAll('[data-col-hdr]')) {
      const c = parseCellAddr(`${th.dataset.colHdr}1`)?.col ?? -1;
      th.classList.toggle('is-active-hdr', c >= selColStart && c <= selColEnd);
    }
    for (const th of workspaceEl.querySelectorAll('[data-row-hdr]')) {
      const r = Number(th.dataset.rowHdr);
      th.classList.toggle('is-active-hdr', r >= selRowStart && r <= selRowEnd);
    }
    for (const td of workspaceEl.querySelectorAll('.de-cell')) {
      const id = td.dataset.itemId;
      const isSel = id === selectedId;
      td.classList.toggle('is-selected', isSel);
      td.classList.toggle('is-dirty', isItemDirty(id));
      td.classList.toggle('is-proposed', proposed.has(id));
      td.setAttribute('tabindex', isSel ? '0' : '-1');
    }
  }
}

// ---- ui/doc/ai-dock.js

// The AI collaboration dock: scope, composer, waiting and proposal cards.
// Part of the Word and Excel editor: scripts/build.cjs joins ui/doc/*.js into one function, so
// these files share their variables.

// ------------------------------------------------------------------ AI collaboration dock
function mountAiHead() {
  if (isWord() && docBarAiEl) {
    if (aiHeadEl.parentElement !== docBarAiEl) docBarAiEl.replaceChildren(aiHeadEl);
  } else if (isExcel()) {
    if (docBarAiEl) docBarAiEl.hidden = true;
    if (aiHeadEl.parentElement !== excelFooterEl) excelFooterEl.append(aiHeadEl);
  }
}

function renderAiDock() {
  const off = !active || !docState || aiOff();
  aiEl.hidden = off;
  if (off) {
    aiHeadEl.hidden = true;
    aiHeadEl.replaceChildren();
    if (docBarAiEl) docBarAiEl.hidden = true;
    aiEl.replaceChildren();
    return;
  }
  const keepScroll = aiEl.scrollTop;
  // Preserve composer focus/selection if the user is actively typing in the ask textarea.
  const prevAsk = aiEl.querySelector('.de-ask-area');
  const wasAskFocused = prevAsk && document.activeElement === prevAsk;
  const prevSelStart = wasAskFocused ? prevAsk.selectionStart : null;
  const prevSelEnd = wasAskFocused ? prevAsk.selectionEnd : null;

  mountAiHead();
  const scopeEl = h('div', { class: 'de-ai-scope', 'data-role': 'ai-scope' });
  fillAiScope(scopeEl);

  const askBtn = !composer && isWritable() && currentUnit
    ? h('button', {
      type: 'button',
      class: 'de-btn de-primary',
      disabled: loadingUnit || saving || resolvingIds.size > 0,
      onclick: () => openComposer(),
    }, iconEl('spark'), T.askAi)
    : null;

  const showHead = Boolean(askBtn || scopeEl.childElementCount);
  aiHeadEl.hidden = !showHead;
  aiHeadEl.replaceChildren(scopeEl, ...(askBtn ? [askBtn] : []));
  if (docBarAiEl && isWord()) docBarAiEl.hidden = !showHead;

  const nodes = [];
  if (composer) nodes.push(renderComposer());

  const mine = (docState.requests || []).filter(requestMatchesCurrent);
  if (mine.length) {
    const reqList = h('div', { class: 'de-requests' });
    for (const r of mine) {
      reqList.append(r.proposal ? renderProposalCard(r) : renderWaitingCard(r));
    }
    nodes.push(reqList);
  }

  aiEl.replaceChildren(...nodes);
  aiEl.scrollTop = keepScroll;

  if (wasAskFocused) {
    const nextAsk = aiEl.querySelector('.de-ask-area');
    if (nextAsk) {
      nextAsk.focus();
      try { nextAsk.setSelectionRange(prevSelStart, prevSelEnd); } catch { /* ignore */ }
    }
  }

  if (focusRequestId) {
    const card = aiEl.querySelector(`[data-request="${CSS.escape(focusRequestId)}"]`);
    if (card) card.scrollIntoView({ block: 'nearest' });
    focusRequestId = null;
  }
}

function fillAiScope(container) {
  const tid = !composer && isWritable() ? activeTargetId() : null;
  if (tid) {
    const label = itemLabel(tid);
    container.replaceChildren(
      h('span', { class: 'de-scope-chip', title: label },
        h('span', { text: label }),
        h('button', {
          type: 'button',
          title: T.clearTarget,
          'aria-label': T.clearTarget,
          text: '×',
          onclick: () => {
            selectedId = null;
            if (composer) composer.targetId = null;
            syncWorkspaceMarks();
            syncExcelFormulaBar();
            renderAiDock();
          },
        }),
      ),
    );
  } else {
    container.replaceChildren();
  }
}

function syncAiScope() {
  const scopeEl = aiHeadEl.querySelector('[data-role="ai-scope"]');
  if (scopeEl) fillAiScope(scopeEl);
}

function syncAiDraftHint() {
  const hint = aiEl.querySelector('[data-role="draft-hint"]');
  if (!hint) return;
  const count = dirtyItemCount();
  hint.hidden = count === 0;
  const msg = hint.querySelector('.de-banner-msg');
  if (msg) msg.textContent = T.draftHint(count);
}

/** What a request from the composer is about; follows the view while nothing is selected. */
function composerTitle() {
  if (!isWord()) return T.askTitle(scopeText(askScopeId(), excelAiRange()));
  return composer.targetId ? T.askAi : T.askNear(scopeText(askScopeId()));
}

function syncComposerTitle() {
  const title = composer && aiEl.querySelector('[data-role="ask-title"]');
  if (title) title.textContent = composerTitle();
}

function renderComposer() {
  const area = h('textarea', {
    class: 'de-ask-area',
    rows: '2',
    placeholder: T.askPlaceholder,
    disabled: asking,
  });
  area.value = composer.text || '';

  const sendBtn = h('button', {
    type: 'button',
    class: 'de-btn de-primary',
    disabled: asking || !area.value.trim(),
    text: asking ? T.sending : T.send,
    onclick: () => sendAsk(),
  });

  area.addEventListener('input', () => {
    composer.text = area.value;
    sendBtn.disabled = asking || !area.value.trim();
    autoGrow(area, 140);
  });
  area.addEventListener('keydown', (e) => {
    if (e.isComposing) return;
    if (e.key === 'Enter' && (e.metaKey || e.ctrlKey)) {
      e.preventDefault();
      if (!sendBtn.disabled) sendAsk();
    } else if (e.key === 'Escape') {
      e.preventDefault();
      composer = null;
      renderAiDock();
    }
  });

  const chip = composer.targetId
    ? h('span', { class: 'de-scope-chip' },
      h('span', { text: itemLabel(composer.targetId) }),
      h('button', {
        type: 'button',
        title: T.clearTarget,
        'aria-label': T.clearTarget,
        text: '×',
        onclick: () => { composer.targetId = null; renderAiDock(); },
      }),
    )
    : null;

  const count = dirtyItemCount();
  const draftHint = h('div', { class: 'de-banner', 'data-role': 'draft-hint', hidden: count === 0 },
    h('span', { class: 'de-banner-msg', text: T.draftHint(count) }),
    h('div', { class: 'de-banner-actions' },
      h('button', { type: 'button', class: 'de-btn', text: T.saveFirst, onclick: () => saveEdits() }),
    ),
  );

  requestAnimationFrame(() => autoGrow(area, 140));

  return h('div', { class: 'de-card is-focus' },
    h('div', { class: 'de-card-head' }, iconEl('spark'), h('b', { 'data-role': 'ask-title', text: composerTitle() })),
    chip,
    draftHint,
    area,
    h('div', { class: 'de-card-actions' },
      h('button', { type: 'button', class: 'de-btn de-ghost', text: T.cancel, disabled: asking, onclick: () => { composer = null; renderAiDock(); } }),
      sendBtn,
    ),
  );
}

function renderWaitingCard(r) {
  const phase = phaseOf(r);
  const stuck = isStuckPhase(phase);
  const waitUser = phase === 'approval' || phase === 'question';
  const liveCls = `de-live-row${stuck ? ' is-bad' : waitUser ? ' is-warn' : ''}`;
  const fb = fallbacks.get(r.requestId);

  const card = h('div', { class: 'de-card', 'data-request': r.requestId });
  if (r.instruction) card.append(h('div', { class: 'de-summary', text: r.instruction }));
  if (r.targetId) {
    card.append(h('span', { class: 'de-scope-chip' }, h('span', { text: itemLabel(r.targetId) })));
  }

  if (fb) {
    const box = h('textarea', { class: 'de-fallback-box', readonly: true, rows: '3' });
    box.value = fb.text;
    card.append(
      h('div', { class: 'de-banner' },
        h('span', { class: 'de-banner-msg', text: `${T.manualNote}${fb.reason ? ` (${fb.reason})` : ''}` }),
        h('div', { class: 'de-banner-actions' },
          h('button', { type: 'button', class: 'de-btn', text: T.copyAgain, onclick: () => copyText(fb.text) }),
        ),
      ),
      box,
    );
  } else {
    card.append(h('div', { class: liveCls },
      h('span', { class: 'de-live-dot', 'aria-hidden': 'true' }),
      h('span', { 'data-doc-progress': r.requestId, text: progressText(r) }),
    ));
  }

  if (r.conflict) {
    card.append(h('div', { class: 'de-banner' }, h('span', { class: 'de-banner-msg', text: T.waitingStale })));
  }

  const actions = h('div', { class: 'de-card-actions' },
    h('button', { type: 'button', class: 'de-btn de-ghost', text: T.stopWaiting, onclick: () => cancelRequest(r) }),
  );
  if (stuck && isWritable() && r.instruction) {
    actions.append(h('button', { type: 'button', class: 'de-btn de-primary', text: T.askAgain, onclick: () => regenerateRequest(r) }));
  }
  card.append(actions);
  return card;
}

function renderProposalCard(r) {
  const p = r.proposal;
  const busyReq = resolvingIds.has(r.requestId);
  const changes = (p && p.changes) || [];
  const card = h('div', { class: `de-card${r.conflict ? '' : ' is-focus'}`, 'data-request': r.requestId },
    h('div', { class: 'de-card-head' },
      h('b', { text: T.proposalFor(scopeText(r.unitId, r.range)) }),
      h('span', { class: 'de-spacer' }),
      h('span', { class: 'de-pill', text: T.changesCount(changes.length) }),
      r.conflict ? h('span', { class: 'de-pill bad', text: T.badgeConflict }) : null,
    ),
  );

  if (p && p.summary) card.append(h('div', { class: 'de-summary', text: p.summary }));

  const diffList = h('div', { class: 'de-diff' });
  for (const ch of changes) {
    diffList.append(h('div', { class: 'de-diff-item' },
      h('button', {
        type: 'button',
        class: 'de-diff-id',
        text: itemLabel(ch.id, true),
        onclick: () => focusItem(ch.id),
      }),
      renderDiffContent(ch.before || '', ch.after || ''),
    ));
  }
  card.append(diffList);

  const discardDisabled = busyReq;
  if (r.conflict) {
    card.append(h('div', { class: 'de-banner' }, h('span', { class: 'de-banner-msg', text: T.conflict })));
    card.append(h('div', { class: 'de-card-actions' },
      h('button', { type: 'button', class: 'de-btn de-ghost', disabled: discardDisabled, text: T.discard, onclick: () => resolveRequest(r, 'discard') }),
      h('button', { type: 'button', class: 'de-btn de-primary', disabled: busyReq || !isWritable(), text: T.regenerate, onclick: () => regenerateRequest(r) }),
    ));
  } else {
    card.append(h('div', { class: 'de-card-actions' },
      h('button', { type: 'button', class: 'de-btn de-ghost', disabled: discardDisabled, text: T.discard, onclick: () => resolveRequest(r, 'discard') }),
      h('button', { type: 'button', class: 'de-btn de-primary', disabled: busyReq || !isWritable(), text: busyReq ? T.applying : T.apply, onclick: () => resolveRequest(r, 'apply') }),
    ));
  }

  return card;
}

// ---- ui/doc/hooks.js

// Host event wiring, keyboard shortcuts and the OfficeDocumentEditor hooks task.js calls.
// Part of the Word and Excel editor: scripts/build.cjs joins ui/doc/*.js into one function, so
// these files share their variables.

// ------------------------------------------------------------------ Host event wiring
// Intercept top-bar Undo and Export clicks in capture phase while active so the presentation editor's (ui/deck/) bubble listeners never fire.
const topBar = undoBtn && undoBtn.parentElement;
if (topBar) {
  topBar.addEventListener('click', (e) => {
    if (!active) return;
    const hitUndo = e.target && e.target.closest && e.target.closest('#undo');
    const hitExport = e.target && e.target.closest && e.target.closest('#export');
    if (hitUndo) {
      e.stopPropagation();
      e.preventDefault();
      undo();
    } else if (hitExport) {
      e.stopPropagation();
      e.preventDefault();
      exportDocument();
    }
  }, true);
}

// Global Ctrl/Cmd+S and Word formatting shortcuts (⌘/Ctrl + B / I / U / Shift+> / Shift+< / ] / [).
document.addEventListener('keydown', (e) => {
  if (!active || P.embed?.editing === false || document.body.classList.contains('browsing') || e.isComposing) return;
  const mod = (e.metaKey || e.ctrlKey) && !e.altKey;
  if (!mod) return;
  const lower = String(e.key || '').toLowerCase();
  if (lower === 's') {
    e.preventDefault();
    e.stopPropagation();
    if (!isWritable()) {
      status(T.readOnly, true);
      return;
    }
    if (saving) return;
    commitActiveCellEdit(false);
    if (dirtyItemCount() > 0) saveEdits({ announceNoop: true });
    else status(T.alreadySaved, false, null, 2000);
    return;
  }
  if (!isWritable() || !modal.hidden || (P.embed?.standalone && saving)) return;
  if (e.target && e.target.tagName === 'TEXTAREA') return;
  if (e.target && e.target.tagName === 'INPUT' && e.target === cellAddrEl) return;
  let fmt = null;
  if (!e.shiftKey && lower === 'b') fmt = 'bold';
  else if (!e.shiftKey && lower === 'i') fmt = 'italic';
  else if (!e.shiftKey && lower === 'u') fmt = 'underline';
  else if ((e.key === '>' || (e.shiftKey && e.code === 'Period'))) fmt = 'growStep';
  else if ((e.key === '<' || (e.shiftKey && e.code === 'Comma'))) fmt = 'shrinkStep';
  else if (!e.shiftKey && (e.key === ']' || e.code === 'BracketRight')) fmt = 'grow1';
  else if (!e.shiftKey && (e.key === '[' || e.code === 'BracketLeft')) fmt = 'shrink1';
  if (fmt) {
    const applied = isWord() ? applyWordFormat(fmt) : isExcel() ? applyExcelFormat(fmt) : false;
    if (applied) {
      e.preventDefault();
      e.stopPropagation();
    }
  }
}, true);

// Prevent #viewer's preview keyboard shortcuts (=, +, -, 0, arrows) from hijacking editor typing / grid navigation.
root.addEventListener('keydown', (e) => {
  if (!active) return;
  const inText = e.target && (e.target.tagName === 'INPUT' || e.target.tagName === 'TEXTAREA' || e.target.isContentEditable);
  if ((e.metaKey || e.ctrlKey) && !e.shiftKey && e.key.toLowerCase() === 'z' && !inText && dirtyItemCount() === 0 && isWritable() && docState && docState.undo) {
    e.preventDefault();
    e.stopPropagation();
    undo();
    return;
  }
  if (e.altKey && (e.key === 'ArrowLeft' || e.key === 'PageUp')) {
    e.preventDefault();
    e.stopPropagation();
    step(-1);
    return;
  }
  if (e.altKey && (e.key === 'ArrowRight' || e.key === 'PageDown')) {
    e.preventDefault();
    e.stopPropagation();
    step(1);
    return;
  }
  if (inText || (e.target && e.target.closest && e.target.closest('.de-grid'))) {
    e.stopPropagation();
  }
});

// ------------------------------------------------------------------ OfficeDocumentEditor hooks
async function open(record, options) {
  syncLang();
  const opts = options || {};
  const mine = ++openSeq;
  const switching = !active || !docState || docState.docId !== record.docId;

  if (!switching && opts.slideId && !coversUnit(opts.slideId)) {
    if (!await confirmDiscardDrafts()) return;
  }

  if (!active) {
    savedStageHidden = els.stage.hidden;
    savedZoomHidden = [els.zoomOut.hidden, els.zoomFit.hidden, els.zoomIn.hidden];
  }

  active = true;
  els.stage.hidden = true;
  els.empty.hidden = true;
  // Word pages zoom; a sheet does not.
  const pages = (record.editor || record.kind) === 'word';
  document.body.classList.toggle('doc-word', pages);
  document.body.classList.toggle('doc-excel', !pages);
  for (const el of [els.zoomOut, els.zoomFit, els.zoomIn]) el.hidden = !pages;
  if (editorPane) editorPane.hidden = true;
  undoBtn.hidden = false;
  // Downloading needs the whole file, which the sync channel does not carry.
  exportBtn.hidden = Boolean(record.remote) || isRemote() || Boolean(P.embed?.hideExport);
  root.hidden = false;

  if (switching) {
    docState = { docId: record.docId, name: record.name, path: record.path, kind: record.editor || record.kind, units: [], requests: [], readOnly: true, undo: null, remote: Boolean(record.remote), shared: Boolean(record.shared) };
    currentUnit = null;
    currentUnitId = null;
    currentRange = DEFAULT_RANGE;
    sheetRanges.clear();
    clearAllDrafts();
    savedWordSel = null;
    fallbacks.clear();
    selectedId = null;
    editingCellId = null;
    composer = null;
    focusRequestId = null;
    externalChanged = false;
    loadError = null;
    P.setDoc({ docId: record.docId, name: record.name, path: record.path, kind: record.editor || record.kind, editor: record.editor || record.kind, editable: true });
  }

  renderToolbar();
  renderWorkspaceLoading();

  try {
    if (!await loadState(record.docId)) return;
  } catch (error) {
    if (!active || mine !== openSeq) return;
    loadError = (error && error.message) || P.t.failed;
    status(loadError, true);
    renderAll();
    return;
  }
  if (!active || mine !== openSeq) return;

  const targetUnit = (P.embed?.standalone && !unitById(opts.slideId) ? null : opts.slideId)
    || (!switching && currentUnitId && unitById(currentUnitId) ? currentUnitId : null)
    || (P.embed?.standalone && unitById(docState.lastSectionId) && docState.lastSectionId)
    || (docState.lastUnitId && unitById(docState.lastUnitId) ? docState.lastUnitId : null)
    || (docState.units[0] && docState.units[0].id);

  const sameAlreadyLoaded = !switching && currentUnit && coversUnit(targetUnit) && dirtyItemCount() > 0;
  if (sameAlreadyLoaded) {
    renderAll();
  } else if (targetUnit) {
    await loadUnit(targetUnit, isExcel() ? sheetRanges.get(targetUnit) : undefined, { remember: Boolean(opts.slideId) });
  } else {
    renderAll({ rebuildWorkspace: true });
  }

  if (active && mine === openSeq) {
    if (P.embed?.standalone) revealSection(targetUnit);
    else if (switching || opts.slideId) revealSection(opts.slideId || docState.lastSectionId, true);
  }
  schedulePoll();
}

// The whole Word document is loaded; bring the wanted section into view. `quiet` leaves the
// selection alone.
function revealSection(unitId, quiet) {
  const section = isWord() && currentUnit?.units?.find((u) => u.id === unitId);
  if (!section) return;
  const id = 'p' + section.start;
  if (quiet && section.start <= 1) return;
  if (!quiet) selectItem(id);
  workspaceEl.querySelector(`[data-item-id="${id}"]`)?.scrollIntoView({ block: 'start', inline: 'nearest' });
}

function cardLocation() {
  return isWord() ? sectionOf(selectedId || visibleItemId()) : currentUnitId;
}

async function resumeCard(unitId) {
  renderAll({ rebuildWorkspace: true });
  schedulePoll();
  const valid = P.guardEdit(true);
  if (!unitId || unitId === cardLocation() || !unitById(unitId)) return;
  if (coversUnit(unitId)) {
    if (!await confirmDiscardDrafts() || !valid()) return;
    renderWorkspace();
  } else await select(unitId);
  if (valid()) revealSection(unitId);
}

function close() {
  if (!active) return;
  active = false;
  ++openSeq;
  ++unitSeq;
  clearTimeout(pollTimer);
  if (modalOpenByUs) closeModal();
  P.setSaveLine(null);

  needsReload = false;
  root.inert = false;
  docState = null;
  currentUnit = null;
  currentUnitId = null;
  currentRange = DEFAULT_RANGE;
  sheetRanges.clear();
  clearAllDrafts();
  savedWordSel = null;
  fallbacks.clear();
  selectedId = null;
  editingCellId = null;
  composer = null;
  focusRequestId = null;
  externalChanged = false;
  loadError = null;
  loadingUnit = false;

  root.hidden = true;
  root.classList.remove('de-word', 'de-excel', 'de-readonly');
  document.body.classList.remove('doc-word', 'doc-excel');
  toolbarEl.hidden = true;
  toolbarEl.classList.remove('has-drafts');
  toolbarActionsEl.replaceChildren();
  wordBarEl.hidden = true;
  excelFmtBarEl.hidden = true;
  excelBarEl.hidden = true;
  excelFooterEl.hidden = true;
  excelRangeSlotEl.hidden = true;
  sheetTabsEl.hidden = true;
  sheetTabsEl.replaceChildren();
  aiHeadEl.hidden = true;
  aiHeadEl.replaceChildren();
  if (docBarMetaEl) { docBarMetaEl.hidden = true; docBarMetaEl.replaceChildren(); }
  if (docBarAiEl) { docBarAiEl.hidden = true; docBarAiEl.replaceChildren(); }
  clearPages();
  bannersEl.replaceChildren();
  workspaceEl.replaceChildren();
  aiEl.replaceChildren();

  els.stage.hidden = savedStageHidden;
  els.zoomOut.hidden = savedZoomHidden[0];
  els.zoomFit.hidden = savedZoomHidden[1];
  els.zoomIn.hidden = savedZoomHidden[2];
  undoBtn.hidden = true;
  exportBtn.hidden = true;
  els.pageSelect.dataset.doc = '';
}

function chrome() {
  syncLang();
  els.meta.textContent = docState?.readOnly ? T.readOnly : '';
  els.meta.title = els.meta.textContent;
  // The source computer owns shared files and supplies the copy name.
  P.setSaveLine(docState && docState.saveTo ? { docId: docState.docId, saveTo: docState.saveTo } : null);
  if (docState) {
    const tip = [docState.path || docState.name, docState.editing ? `→ ${docState.editing}` : ''].filter(Boolean).join(' ');
    if (tip) els.docs.title = tip;
  }
  undoBtn.disabled = !docState || !isWritable() || !docState.undo || undoing || saving;
  exportBtn.disabled = !docState || exporting;
  els.refresh.disabled = !docState || loadingUnit;
  undoBtn.title = T.undo;
  undoBtn.setAttribute('aria-label', T.undo);
  exportBtn.title = T.export;
  exportBtn.setAttribute('aria-label', T.export);

  els.empty.hidden = true;
  if (isWord()) { pageChrome(); return; }
  const units = (docState && docState.units) || [];
  const key = `${docIdOf() || ''}:${units.map((u) => `${u.id}=${u.label}`).join('|')}`;
  if (els.pageSelect.dataset.doc !== key) {
    els.pageSelect.dataset.doc = key;
    els.pageSelect.replaceChildren(...units.map((u) => h('option', { value: u.id, text: u.label })));
  }
  if (currentUnitId && units.some((u) => u.id === currentUnitId)) {
    els.pageSelect.value = currentUnitId;
  }
  const idx = units.findIndex((u) => u.id === currentUnitId);
  els.prev.disabled = loadingUnit || idx <= 0;
  els.next.disabled = loadingUnit || idx < 0 || idx >= units.length - 1;
  els.pageSelect.disabled = loadingUnit || units.length < 2;
}

/** The bottom bar's page list and arrows move between the pages of a Word document. */
function pageChrome() {
  const key = `${docIdOf() || ''}:pages:${pageCount}`;
  if (els.pageSelect.dataset.doc !== key) {
    els.pageSelect.dataset.doc = key;
    els.pageSelect.replaceChildren(...Array.from({ length: pageCount }, (_, i) => h('option', { value: `page:${i}`, text: T.pageOf(i + 1, pageCount) })));
  }
  if (pageCount) els.pageSelect.value = `page:${Math.max(0, shownPage)}`;
  els.prev.disabled = !pageCount || shownPage <= 0;
  els.next.disabled = !pageCount || shownPage >= pageCount - 1;
  els.pageSelect.disabled = pageCount < 2;
}

async function step(delta) {
  if (!active || !docState || !docState.units || !docState.units.length) return;
  if (isWord()) { goToPage(Math.max(0, shownPage) + delta); return; }
  const idx = docState.units.findIndex((u) => u.id === currentUnitId);
  const next = docState.units[idx + delta];
  if (next) await navigateUnit(next.id, isExcel() ? sheetRanges.get(next.id) : undefined, { remember: true });
}

async function select(unitId) {
  if (active && isWord() && String(unitId).startsWith('page:')) { goToPage(Number(unitId.slice(5))); return; }
  if (!active || !docState || !unitById(unitId)) return;
  await navigateUnit(unitId, isExcel() ? sheetRanges.get(unitId) : undefined, { remember: true });
}

async function reload() {
  if (!active || !docState) return;
  if (!await confirmDiscardDrafts()) return;
  const valid = P.guardEdit(true);
  await loadState().catch((e) => { if (valid()) status((e && e.message) || P.t.failed, true); });
  if (!active || !valid()) return;
  const validUnit = (currentUnitId && unitById(currentUnitId)) ? currentUnitId : (docState.units[0] && docState.units[0].id);
  if (!await loadUnit(validUnit, isExcel() ? currentRange : undefined, { remember: false })) return;
  if (valid()) status(P.t.updated || T.changedOutside);
}

async function fileChanged() {
  if (saving || !active || !docState) return;
  const prevVersion = currentUnit && currentUnit.version;
  const valid = P.guardEdit(true);
  await loadState().catch(() => {});
  if (!active || !currentUnitId || (P.embed?.standalone && (!valid() || saving))) return;
  const id = docIdOf();
  const targetUnit = unitById(currentUnitId) ? currentUnitId : (docState.units[0] && docState.units[0].id);
  if (!targetUnit) return;

  if (dirtyItemCount() === 0) {
    await loadUnit(targetUnit, isExcel() ? currentRange : undefined, { remember: false });
    if (valid() && currentUnit && currentUnit.version !== prevVersion) {
      status(P.t.updated || T.changedOutside);
    }
    return;
  }

  // Has unsaved drafts: check whether version actually changed on disk before showing warning banner.
  try {
    const probe = await P.ask('doc-unit', {
      docId: id,
      unitId: targetUnit,
      ...(isExcel() ? { range: currentRange } : {}),
      remember: false,
    });
    if (active && valid() && probe && probe.version !== prevVersion) {
      externalChanged = true;
      renderBanners();
    }
  } catch {
    if (active && valid()) {
      externalChanged = true;
      renderBanners();
    }
  }
}

async function leave() {
  if (!active) return true;
  if (!modal.hidden) return false;
  return await confirmDiscardDrafts();
}

async function proposal(target) {
  if (!active || !docState) return;
  focusRequestId = target && target.requestId ? target.requestId : null;
  await loadState().catch(() => {});
  if (!active) return;
  const req = focusRequestId && (docState.requests || []).find((r) => r.requestId === focusRequestId);
  if (req && !requestMatchesCurrent(req) && dirtyItemCount() === 0) {
    await loadUnit(req.unitId, isExcel() ? (req.range || DEFAULT_RANGE) : undefined, { remember: true, focusId: req.targetId });
  } else {
    renderAll();
    if (req && isWord()) {
      if (req.targetId) selectItem(req.targetId, { scroll: true });
      else revealSection(req.unitId, true);
    }
  }
  schedulePoll();
}

function locale() {
  syncLang();
  if (!active) return;
  renderAll({ rebuildWorkspace: true });
  if (docState) {
    loadState().then(() => {
      if (!active) return;
      P.renderChrome();
      renderToolbar();
      renderBanners();
      renderAiDock();
    }).catch(() => {});
  }
}

function relayout() {
  if (active) layoutPages();
}

window.OfficeDocumentEditor = {
  active: () => active,
  cardDraft() {
    commitActiveCellEdit(false);
    return dirtyItemCount() ? { save: saveEdits } : null;
  },
  cardLocation,
  resumeCard,
  open,
  close,
  chrome,
  step,
  select,
  reload,
  fileChanged,
  leave,
  proposal,
  locale,
  relayout,
  zoomed: relayout,
};
syncLang();
})();


'use strict';
// Transport of the global Office panel (right sidebar "+" menu). It belongs to no task: files the
// user opens from its file list are read and saved through the panel's own operations, and files
// other computers share travel over device sync.
// With ?session= the same page is the editor in that task's sidebar tab (ui/task.html switches to
// it): it shows the files the user opened there, and AI requests go to that task.
(() => {
  const embed = window.OfficeEmbed;
  const preview = window.OfficePreview;
  const lifetime = new AbortController();
  const task = new URLSearchParams(location.search).get('session');
  embed.task = task;
  embed.signal = lifetime.signal;
  window.addEventListener('pagehide', () => lifetime.abort(), { once: true });
  let locale = 'en';
  const expired = () => new Error(locale === 'zh' ? '暂时无法访问，请打开原对话。' : 'Open the original conversation to check this document.');
  const remote = window.createRemotePptTransport(
    (args, progress) => preview.channelRequest('remote', { args }, progress, args.op === 'state'
      ? { timeout: 20000, signal: lifetime.signal } : undefined), expired, () => preview.doc?.docId);
  const local = (op, fields, progress) => preview.channelRequest('local', { args: { ...fields, op, ...(task ? { task } : {}) } }, progress);
  embed.transport = {
    session: 'remote',
    embedded: true,
    lang: () => locale,
    async ask(op, fields = {}, onProgress) {
      if (task) {
        if (op === 'shared') return { docs: [] };
        const data = await local(op, fields, onProgress);
        if (op === 'state' && data.current) embed.transport.initial ||= { docId: data.current };
        return data;
      }
      if (op === 'peers') return preview.channelRequest('remote', { args: { op } });
      if (op === 'shared') return remote('state', {}, onProgress);
      if (remote.has(fields.docId)) return remote(op, fields, onProgress);
      if (op === 'state') {
        const own = await local('state', fields, onProgress);
        return { ...own, docs: [...own.docs, ...remote.openableFiles()] };
      }
      if (op === 'doc-ask' || op === 'deck-ask') {
        const partnerDevice = window.officeCollaboration?.partner(fields.docId);
        if (partnerDevice) fields = { ...fields, partnerDevice };
      }
      return local(op, fields, onProgress);
    },
  };
  if (task) {
    const shows = new BroadcastChannel('office-kit-preview');
    const follow = async (m) => {
      await preview.start();
      if (m.edit && preview.doc?.docId === m.docId) return window.OfficeFileBrowser.close();
      if (preview.hooks.leave && !await preview.hooks.leave()) return;
      if (!m.edit) return location.replace(`task.html?session=${encodeURIComponent(task)}`);
      window.OfficeFileBrowser.close();
      preview.setStatus(''); // it was about the previous file, and may offer to undo there
      await preview.openDoc(m.docId, undefined, true, m.slideId);
    };
    shows.onmessage = ({ data: m }) => { if (m?.to === 'page' && m.type === 'show' && m.session === task) follow(m); };
    lifetime.signal.addEventListener('abort', () => shows.close(), { once: true });
  }
  fetch('/app-context').then((response) => response.json()).then(({ context }) => {
    const language = context?.uiLocale || context?.locale || navigator.language;
    if (/^zh(?:-|$)/i.test(language)) locale = 'zh';
  }).catch(() => {}).finally(embed.resolve);
})();

