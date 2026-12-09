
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
    docs: $('docs'), refresh: $('refresh'), meta: $('meta'), viewer: $('viewer'), stage: $('stage'), img: $('page'),
    empty: $('empty'), emptyTitle: $('emptyTitle'), emptyHint: $('emptyHint'), overlay: $('overlay'),
    prev: $('prev'), next: $('next'), pageSelect: $('pageSelect'), zoomOut: $('zoomOut'), zoomFit: $('zoomFit'), zoomIn: $('zoomIn'),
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
    if (m.type === 'ack') { if (entry) entry.acked = true; return; }
    if (m.type === 'progress') { if (entry && entry.onProgress) entry.onProgress(m.message); return; }
    if (m.type === 'result') {
      if (!entry) return;
      pending.delete(m.reqId);
      clearInterval(entry.timer);
      if (m.ok) entry.resolve(m.data);
      else entry.reject(Object.assign(new Error(m.message || t.failed), { code: m.code }));
      return;
    }
    if (m.type === 'show' && m.session === session) {
      if (started) guard(() => openDoc(m.docId, m.page, true, m.slideId));
      else firstShow = m;
      return;
    }
    if (m.type === 'locale') loadLocale().then(() => { renderChrome(); if (hooks.locale) hooks.locale(); });
  };

  function wake() {
    return fetch('/wake').catch(() => null);
  }

  /** Ask main.js; resend (waking it) until it acknowledges, then wait for the result. */
  function ask(op, fields, onProgress) {
    if (embed) return embed.transport.ask(op, fields || {}, onProgress);
    return channelRequest(op, fields, onProgress);
  }

  function channelRequest(op, fields, onProgress) {
    const reqId = (crypto.randomUUID && crypto.randomUUID()) || `${Date.now()}-${Math.random().toString(36).slice(2)}`;
    const message = Object.assign({ to: 'brain', reqId, session, op }, fields || {});
    return new Promise((resolve, reject) => {
      const entry = { resolve, reject, onProgress, acked: false, started: Date.now() };
      pending.set(reqId, entry);
      const post = () => { if (!entry.acked && pending.has(reqId)) channel.postMessage(message); };
      wake().then(post);
      entry.timer = setInterval(() => {
        const age = Date.now() - entry.started;
        if (!entry.acked && age > 20000) {
          clearInterval(entry.timer); pending.delete(reqId); reject(new Error(t.notRunning));
        } else if (entry.acked && age > 16 * 60 * 1000) {
          clearInterval(entry.timer); pending.delete(reqId); reject(new Error(t.failed));
        } else if (!entry.acked) {
          wake().then(post);
        }
      }, 800);
    });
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

    if (hooks.active && hooks.active()) {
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
    renderChrome();
  }

  async function loadPage(docId, page, options) {
    const opts = options || {};
    const mine = ++seq;
    setBusy(true, opts.refresh ? t.checking : t.rendering(page || 1));
    if (!opts.keepStatus) setStatus('');
    try {
      const data = await ask('page', { docId, page, refresh: Boolean(opts.refresh) }, (message) => {
        if (mine === seq && message) els.overlay.textContent = message;
      });
      if (mine !== seq) return;
      const previous = doc;
      doc = { docId: data.docId, name: data.name, path: data.path, kind: data.kind, family: data.family, pageCount: data.pageCount, page: data.page, labels: data.labels || null, modifiedAt: data.modifiedAt, revision: data.revision, renderer: data.renderer || null };
      if (!previous || previous.docId !== doc.docId) els.viewer.scrollTo(0, 0);
      els.img.src = `data:${data.image.mimeType};base64,${data.image.data}`;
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
      setStatus(error.message || t.failed, true);
      return false;
    } finally {
      if (mine === seq) setBusy(false);
    }
  }

  async function refreshList() {
    const state = await ask('state', {});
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

  function installEditors() {
    const documents = window.OfficeDocumentEditor;
    if (!documents) return;
    const slides = { ...hooks };
    let editor = slides;
    for (const name of ['active', 'close', 'chrome', 'step', 'select', 'reload', 'fileChanged',
      'leave', 'locale', 'relayout']) {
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

  let startup;
  async function start() {
    if (embed) {
      await embed.ready;
      if (embed.kind === 'summary-card') return;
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
    try {
      const result = await ask('check', { docId: doc.docId });
      if (!result.exists) setStatus(t.missing, true);
      else if (result.changed && !busy) {
        await new Promise((r) => setTimeout(r, 1200)); // let a burst of writes settle
        if (hooks.active && hooks.active()) await hooks.fileChanged();
        else await loadPage(doc.docId, doc.page, { refresh: true, announce: true });
      }
    } catch { /* plugin asleep or busy; try again on the next tick */ }
    finally { checking = false; }
  }
  if (!embed) setInterval(checkFile, 4000);
  else window.addEventListener('focus', () => {
    if (embed.kind === 'sidebar') checkFile();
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

  window.OfficePreview = {
    hooks, session, els, ask, channelRequest, loadPage, openDoc, setStatus, setBusy, renderChrome, refreshList,
    get t() { return t; }, get lang() { return lang; }, get doc() { return doc; }, get docs() { return docs; },
    get busy() { return busy; }, clearDoc() { doc = null; els.img.hidden = true; renderChrome(); },
    embed, loadLocale, start,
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
window.createRemotePptTransport = (request, expired) => {
  const peers = new Map();
  let previews = Promise.resolve();
  return async (op, fields, onProgress, timeout) => {
    if (op === 'state') {
      const data = await request({ op }, onProgress, timeout);
      peers.clear();
      for (const doc of data.docs) peers.set(doc.docId, doc.peer);
      return data;
    }
    const { docId, remember, refresh, ...args } = fields;
    const sourceDeviceId = peers.get(docId);
    if (!sourceDeviceId) throw expired();
    const invoke = () => request({ ...args, op, ticket: docId, sourceDeviceId }, onProgress, timeout);
    if (op !== 'page') return invoke();
    const next = previews.then(() => {
      if (peers.get(docId) !== sourceDeviceId) throw expired();
      return invoke();
    });
    previews = next.catch(() => {});
    return next;
  };
};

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
    save: 'Save', saving: 'Saving…', saved: (p) => `Saved to ${p}`,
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
    save: '保存', saving: '保存中…', saved: (p) => `已保存到 ${p}`,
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

// ---- ui/deck/state.js

// The editor's state, DOM helpers, dialogs, and the text and diff helpers.
// Part of the presentation editor: scripts/build.cjs joins ui/deck/*.js into one function, so
// these files share their variables.

// ------------------------------------------------------------------ state
let active = false;
let deck = null;          // deck-state result
let currentId = null;     // slide in the middle of the view
const models = new Map(); // slideId -> deck-slide result (text boxes), for the current version
const images = new Map(); // slideId -> { version, src } | { version, failed }
const loading = new Set();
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
function closeDialog() { modal.hidden = true; dialog.classList.remove('wide'); dialog.replaceChildren(); }
function dialogAsk(title, body, buttons) {
  return new Promise((resolve) => {
    showDialog([
      h('p', { class: 't', text: title }),
      h('p', { text: body }),
      h('div', { class: 'actions' }, buttons.map((b) => h('button', {
        type: 'button', class: b.primary ? 'primary' : '', text: b.label,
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
  deck = await P.ask('deck-state', { docId: deckId() });
  // Text models and images of slides whose version changed are stale.
  for (const [id, model] of models) { const meta = slideMeta(id); if (!meta || meta.version !== model.version) models.delete(id); }
  window.dispatchEvent(new Event('office-deck-changed'));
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
  exportBtn.hidden = Boolean(deck?.remote);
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
    await loadState();
  } catch (error) {
    status(error.message || P.t.failed, true);
    return;
  }
  exportBtn.hidden = Boolean(deck.remote);
  renderList();
  const target = (opts && opts.slideId) || (!switching && currentId) || deck.lastSlideId || (deck.slides[0] && deck.slides[0].slideId);
  // Sent here from the card's strip while this deck is open: glide to the slide.
  setCurrent(target, { scroll: true, smooth: !switching && Boolean(opts && opts.slideId) });
  revealInStrip(target);
  schedulePoll();
}

function closeDeck() {
  if (!active) return;
  active = false;
  deck = null; currentId = null; composer = null; fallback = null;
  models.clear(); images.clear(); loading.clear();
  document.body.classList.remove('deck');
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
  const model = await P.ask('deck-slide', { docId: deckId(), slideId, remember: Boolean(remember) });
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
  loading.add(slideId);
  const docId = deckId();
  try {
    const data = await P.ask('page', { docId, page: meta.page });
    if (!active || deckId() !== docId) return;
    images.set(slideId, { version: meta.version, src: `data:${data.image.mimeType};base64,${data.image.data}` });
    P.setDoc({ docId: data.docId, name: data.name, path: data.path, kind: data.kind, family: data.family, pageCount: data.pageCount, page: data.page, labels: null, modifiedAt: data.modifiedAt, renderer: data.renderer || null });
  } catch (error) {
    if (!active || deckId() !== docId) return;
    images.set(slideId, { version: meta.version, failed: true, message: (error && error.message) || '' });
  } finally {
    if (deckId() === docId) loading.delete(slideId);
  }
  renderSlide(slideId);
}

async function reload() {
  if (!active) return;
  await loadState().catch(() => {});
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
  if (!strip || !active || !deck || !document.body.classList.contains('inline')) return;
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
      if (at) { smalls.set(at.slideId, { version: at.version, src: `data:${image.mimeType};base64,${image.data}` }); got++; }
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
    if (!deck.readOnly && !deck.remote) items.push(h('button', { type: 'button', class: 'mi', onclick: () => openPop(pop.slideId, pop.shapeId, 'chat') }, iconEl('spark'), T.menuAsk));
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
  const text = area.value.trim();
  if (!text || !pop) return;
  const { slideId, shapeId } = pop;
  button.disabled = true;
  status(T.sending, false, null, 0);
  try {
    const model = await modelOf(slideId, false);
    const meta = slideMeta(slideId);
    const thread = elementThread(slideId, shapeId);
    const last = thread.length ? thread[thread.length - 1].r : null;
    const r = await P.ask('deck-ask', {
      docId: deckId(), slideId, baseVersion: model.version, instruction: text,
      selection: { shapeId }, ...(last ? { replaces: last.requestId } : {}),
    });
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
    renderAll();
    schedulePoll();
    if (meta) status('');
  } catch (error) {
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
  if (currentId === slideId) { renderSlide(slideId); renderPanel(); }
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

async function editShape(shapeId) {
  const meta = current();
  const model = meta && models.get(meta.slideId);
  const shape = model && model.shapes.find((s) => s.id === shapeId);
  if (!shape) return;
  selectedShape = shapeId;
  selection = null;
  renderSlide(meta.slideId);
  const name = shapeLabel(shape);
  if (!shape.editable || deck.readOnly) {
    status(deck.readOnly ? T.readOnly : T.locked[shape.reason] || T.locked.special);
    return;
  }
  const body = h('div', { class: 'sbody', contenteditable: 'true', spellcheck: 'false', role: 'textbox', 'aria-multiline': 'true', 'aria-label': name });
  fillBody(body, original(shape), shape.paragraphs.map((p) => p.level));
  body.addEventListener('beforeinput', (e) => { if (/^format/.test(e.inputType)) e.preventDefault(); });
  body.addEventListener('paste', (e) => {
    e.preventDefault();
    document.execCommand('insertText', false, (e.clipboardData && e.clipboardData.getData('text/plain')) || '');
  });
  const saveBtn = h('button', { type: 'button', class: 'primary', text: T.save, disabled: true });
  const cancelBtn = h('button', { type: 'button', text: T.cancel, 'data-cancel': '', onclick: closeDialog });
  const askBtn = !deck.remote ? h('button', {
    type: 'button', class: 'ghost push-left',
    onclick: () => { closeDialog(); openPop(meta.slideId, shapeId, 'chat'); },
  }, iconEl('btnSpark'), T.menuAsk) : null;
  body.addEventListener('input', () => {
    const unchanged = same(readBody(body), original(shape));
    saveBtn.disabled = unchanged;
    if (askBtn) askBtn.disabled = !unchanged;
  });
  body.addEventListener('keydown', (e) => {
    if ((e.metaKey || e.ctrlKey) && (e.key === 'Enter' || e.key.toLowerCase() === 's')) { e.preventDefault(); saveBtn.click(); }
  });
  saveBtn.addEventListener('click', async () => {
    const paragraphs = readBody(body);
    if (same(paragraphs, original(shape))) { closeDialog(); return; }
    saveBtn.disabled = true;
    cancelBtn.disabled = true;
    await saveShape(meta.slideId, model.version, shapeId, paragraphs);
  });
  showDialog([
    h('p', { class: 't', text: T.editTitle(meta.number, name) }),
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

async function saveShape(slideId, baseVersion, shapeId, paragraphs) {
  status(T.saving, false, null, 0);
  try {
    const r = await P.ask('deck-save', { docId: deckId(), slideId, baseVersion, changes: [{ shapeId, paragraphs }] });
    closeDialog();
    await loadState();
    renderList();
    await setCurrent(slideId, {});
    status(T.saved(r.editing || ''));
  } catch (error) {
    closeDialog();
    if (error.code === 'VERSION_CONFLICT') {
      await reload();
      await dialogAsk(T.conflictTitle, T.conflictBody, [{ label: T.ok, value: 'ok', primary: true }]);
    } else status(error.message || P.t.failed, true);
  }
}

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
  try {
    const r = await P.ask('deck-undo', { docId: deckId(), ...(deck.remote ? { undoId: deck.undo.id } : {}) });
    await loadState();
    renderList();
    await setCurrent(r.slideId, { scroll: r.slideId !== currentId });
    status(T.undone(r.slideNumber));
  } catch (error) { status(error.message || P.t.failed, true); }
}

async function exportDeck() {
  try {
    let offset = 0; const parts = []; let info = null;
    status(T.exporting((deck && deck.editing) || (deck && deck.path) || ''), false, null, 0);
    do {
      const r = await P.ask('deck-export', { docId: deckId(), offset });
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
  const text = (composer.text || '').trim();
  if (!text) return;
  button.disabled = true;
  status(T.sending, false, null, 0);
  try {
    const r = await P.ask('deck-ask', {
      docId: deckId(), slideId: composer.slideId, baseVersion: composer.baseVersion, instruction: text,
      selection: composer.selection || undefined, replaces: composer.replaces,
    });
    composer = null;
    status('');
    if (!r.sent && r.fallback) {
      fallback = { requestId: r.request.requestId, text: r.fallback.text, reason: r.fallback.reason };
      copyText(fallback.text);
    }
    focusRequest = r.request.requestId;
    await loadState();
    renderAll();
    schedulePoll();
  } catch (error) {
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
  if (button) button.disabled = true;
  if (action === 'apply') status(T.applying, false, null, 0);
  try {
    await P.ask('deck-resolve', { docId: deckId(), requestId: r.requestId, action });
    afterImages.delete(r.requestId);
    await loadState();
    renderAll();
    if (action === 'apply') {
      await setCurrent(r.slideId, { scroll: r.slideId !== currentId });
      status(T.applied(r.slideNumber), false, deck.undo ? { label: T.undo, run: undo } : null);
    } else {
      status(T.discarded);
    }
  } catch (error) {
    if (button) button.disabled = false;
    await loadState().catch(() => {});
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
  afterImages.set(r.requestId, { state: 'loading' });
  try {
    const out = await P.ask('deck-proposal-preview', { docId: deckId(), requestId: r.requestId });
    afterImages.set(r.requestId, { state: 'done', src: `data:${out.image.mimeType};base64,${out.image.data}` });
  } catch (error) {
    afterImages.set(r.requestId, { state: 'failed', message: error.message });
  }
  if (active) renderPanel();
}

function refreshVisible() {
  if (active && deck && P.embed?.kind === 'sidebar' && document.visibilityState === 'visible') pollNow();
}
document.addEventListener('visibilitychange', refreshVisible);
window.addEventListener('focus', refreshVisible);

function schedulePoll() {
  clearTimeout(pollTimer);
  if (!active || !deck || P.embed?.kind !== 'sidebar' || document.visibilityState !== 'visible' ||
      !deck.requests.some((r) => r.status === 'waiting' && !['ended', 'failed', 'interrupted', 'withdrawn'].includes(phaseOf(r)))) return;
  pollTimer = setTimeout(pollNow, 4000);
}

async function pollNow() {
  clearTimeout(pollTimer);
  if (!active || !deck) return;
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
  if (deck) {
    const tip = [deck.path, deck.editing ? `→ ${deck.editing}` : ''].filter(Boolean).join(' ');
    if (tip) els.docs.title = tip;
  }
  undoBtn.disabled = !deck || deck.readOnly || !deck.undo;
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

/** The panel below the slides: current slide bar, AI requests and proposals. */
function renderPanel() {
  if (!active) return;
  syncLang();
  const keepScroll = editor.scrollTop;
  const meta = current();
  if (!deck || !meta) { editor.replaceChildren(); return; }
  const nodes = [];
  const mine = deck.requests.filter((r) => r.slideId === meta.slideId);
  const others = deck.requests.filter((r) => r.slideId !== meta.slideId);
  const askBtn = !composer && !deck.readOnly && !deck.remote
    ? h('button', { type: 'button', class: 'small primary', disabled: !models.get(meta.slideId), onclick: startAsk }, iconEl('btnSpark'), T.askAi)
    : null;
  nodes.push(h('div', { class: 'phead' },
    h('span', { class: 'slide-ind', text: T.slideOf(meta.number, deck.slides.length) }),
    askBtn));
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
    saving: 'Saving…',
    saved: (p) => (p ? `Saved to ${p}` : 'Saved'),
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
    wholeDoc: 'Whole document',
    image: 'Image',
    imageUnsupported: (type) => `${type} picture: install LibreOffice to show it here`,
    object: 'Object',
    viewBefore: (label) => `Back to ${label}`,
    viewAfter: (label) => `Continue: ${label}`,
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
    saving: '保存中…',
    saved: (p) => (p ? `已保存到 ${p}` : '已保存'),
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
    wholeDoc: '全文',
    image: '图片',
    imageUnsupported: (type) => `${type} 格式图片，安装 LibreOffice 后可在这里显示`,
    object: '对象',
    viewBefore: (label) => `回到${label}`,
    viewAfter: (label) => `继续：${label}`,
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
      manual: () => '请粘贴到对话发送',
    },
    progLong: '· 去对话查看',
    elapsed: (s) => (s < 60 ? `${s} 秒` : s < 3600 ? `${Math.floor(s / 60)} 分 ${s % 60} 秒` : `${Math.floor(s / 3600)} 小时 ${Math.floor((s % 3600) / 60)} 分`),
  },
};

let T = TEXT.en;
const syncLang = () => { T = TEXT[P.lang] || TEXT.en; };

const ICONS = {
  spark: '<svg class="de-spark" viewBox="0 0 24 24" aria-hidden="true"><path d="M12 3l1.9 5.1L19 10l-5.1 1.9L12 17l-1.9-5.1L5 10l5.1-1.9L12 3z"/></svg>',
  left: '<svg viewBox="0 0 24 24" aria-hidden="true"><path d="M15 6l-6 6 6 6"/></svg>',
  right: '<svg viewBox="0 0 24 24" aria-hidden="true"><path d="M9 6l6 6-6 6"/></svg>',
  up: '<svg viewBox="0 0 24 24" aria-hidden="true"><path d="M6 15l6-6 6 6"/></svg>',
  down: '<svg viewBox="0 0 24 24" aria-hidden="true"><path d="M6 9l6 6 6-6"/></svg>',
  undo: '<svg viewBox="0 0 24 24" aria-hidden="true"><path d="M9 14L4 9l5-5"/><path d="M4 9h10.5a5.5 5.5 0 0 1 0 11H11"/></svg>',
  lock: '<svg viewBox="0 0 24 24" aria-hidden="true"><rect x="5" y="11" width="14" height="10" rx="2"/><path d="M8 11V7a4 4 0 0 1 8 0v4"/></svg>',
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
const excelBarEl = h('div', { class: 'de-excel-bar', hidden: true });
const bannersEl = h('div', { class: 'de-banners' });
const workspaceEl = h('div', { class: 'de-workspace' });
const sheetTabsEl = h('div', { class: 'de-sheet-tabs', hidden: true });
const aiEl = h('div', { class: 'de-ai' });
root.append(toolbarEl, excelBarEl, bannersEl, workspaceEl, sheetTabsEl, aiEl);
els.viewer.append(root);

// ------------------------------------------------------------------ state
let active = false;
let docState = null;       // latest doc-state response
let currentUnit = null;    // latest doc-unit response
let currentUnitId = null;
let currentRange = DEFAULT_RANGE;
const sheetRanges = new Map(); // unitId -> last range string
const drafts = new Map();      // itemId -> draft string value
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

// References to live Excel formula bar elements to avoid clobbering focus on updates.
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
      h('p', { text: body }),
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
const isWritable = () => Boolean(docState && !docState.readOnly);
// A file shared from another computer: edit, save and undo only; AI requests stay with its source task.
const isRemote = () => Boolean((docState && docState.remote) || (P.embed && P.embed.kind === 'remote-ppt'));
const canAsk = () => isWritable() && !isRemote();

// Word's page view (docState.units) may span several of the AI's sections (docState.sections).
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
  return isWord() ? sectionOf(selectedId || (currentUnit && currentUnit.items && currentUnit.items[0] && currentUnit.items[0].id)) : currentUnitId;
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

function itemById(id) {
  return currentUnit && currentUnit.items ? currentUnit.items.find((it) => it.id === id) || null : null;
}

function valueOf(id) {
  if (drafts.has(id)) return drafts.get(id);
  const it = itemById(id);
  return it ? it.value : '';
}

function setDraft(id, nextValue) {
  const it = itemById(id);
  if (!it || !it.editable) return;
  const normalized = String(nextValue ?? '');
  if (normalized === it.value) drafts.delete(id);
  else drafts.set(id, normalized);
  renderToolbar();
  syncWorkspaceMarks();
  syncAiDraftHint();
}

function scopeText(unitId, range) {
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

// ------------------------------------------------------------------ Draft protection
async function confirmDiscardDrafts(options) {
  const opts = options || {};
  if (drafts.size === 0) return true;
  const buttons = [];
  if (opts.allowSave !== false && isWritable()) {
    buttons.push({ label: T.saveAndContinue, value: 'save', primary: true });
  }
  buttons.push({ label: opts.discardLabel || T.discardChanges, value: 'discard', primary: buttons.length === 0 });
  buttons.push({ label: T.stay, value: 'stay', cancel: true });

  const choice = await dialogAsk(
    opts.title || T.unsavedTitle,
    opts.body || T.unsavedBody(drafts.size),
    buttons,
  );
  if (choice === 'stay') return false;
  if (choice === 'save') {
    return await saveEdits();
  }
  drafts.clear();
  externalChanged = false;
  renderToolbar();
  return true;
}

window.addEventListener('beforeunload', (e) => {
  if (active && drafts.size > 0) {
    e.preventDefault();
    e.returnValue = '';
  }
});

// ------------------------------------------------------------------ Backend API calls
async function loadState(docId) {
  const id = docId || docIdOf();
  const next = await P.ask('doc-state', { docId: id });
  if (!active || docIdOf() !== id) return null;
  docState = next;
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

async function loadUnit(unitId, range, opts) {
  const options = opts || {};
  const mine = ++unitSeq;
  const id = docIdOf();
  const targetUnit = unitId || currentUnitId || (docState && docState.lastUnitId) || (docState && docState.units[0] && docState.units[0].id);
  if (!targetUnit) return false;
  const targetRange = isExcel() ? (range || sheetRanges.get(targetUnit) || undefined) : undefined;

  loadingUnit = true;
  loadError = null;
  editingCellId = null;
  renderToolbar();
  renderWorkspaceLoading();
  P.renderChrome();

  try {
    const model = await P.ask('doc-unit', {
      docId: id,
      unitId: targetUnit,
      ...(targetRange ? { range: targetRange } : {}),
      remember: Boolean(options.remember),
    });
    if (!active || mine !== unitSeq || docIdOf() !== id) return false;
    const switchedUnit = Boolean(currentUnitId && currentUnitId !== model.id);
    currentUnit = model;
    currentUnitId = model.id;
    if (model.kind === 'excel') {
      currentRange = model.range || targetRange || DEFAULT_RANGE;
      sheetRanges.set(model.id, currentRange);
    }
    if (!options.keepDrafts) drafts.clear();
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
    if (!active || mine !== unitSeq) return false;
    loadError = (error && error.message) || P.t.failed;
    status(loadError, true);
    return false;
  } finally {
    if (mine === unitSeq) {
      loadingUnit = false;
      if (active) renderAll({ rebuildWorkspace: true });
    }
  }
}

async function saveEdits() {
  if (!active || !docState || !currentUnit || saving) return false;
  if (!isWritable()) {
    status(T.readOnly, true);
    return false;
  }
  commitActiveCellEdit(false);
  const edits = [];
  for (const [id, val] of drafts.entries()) {
    const orig = itemById(id);
    if (!orig || !orig.editable || orig.value === val) continue;
    if (val.length > MAX_VALUE_LEN) {
      status(`${id}: ${T.tooLong}`, true);
      focusItem(id);
      return false;
    }
    if (isExcel() && /^=\s*$/.test(val)) {
      status(`${id}: ${T.emptyFormula}`, true);
      focusItem(id);
      return false;
    }
    edits.push({ id, value: isWord() ? val.replace(/[\r\n\t]+/g, ' ') : val });
  }
  if (!edits.length) {
    drafts.clear();
    renderToolbar();
    syncWorkspaceMarks();
    return true;
  }

  saving = true;
  renderToolbar();
  status(T.saving, false, null, 0);
  try {
    const r = await P.ask('doc-save', {
      docId: docIdOf(),
      unitId: currentUnit.id,
      ...(isExcel() ? { range: currentUnit.range } : {}),
      baseVersion: currentUnit.version,
      edits,
    });
    drafts.clear();
    externalChanged = false;
    await loadState();
    await loadUnit(currentUnit.id, isExcel() ? currentUnit.range : undefined, { remember: false });
    status(T.saved(r.editing || (docState && docState.editing) || ''), false, docState && docState.undo ? { label: T.undo, run: undo } : null);
    return true;
  } catch (error) {
    if (error && error.code === 'VERSION_CONFLICT') {
      status('');
      await handleSaveConflict();
      return false;
    }
    status((error && error.message) || P.t.failed, true);
    await loadState().catch(() => {});
    renderAll();
    return false;
  } finally {
    saving = false;
    if (active) {
      P.renderChrome();
      renderToolbar();
    }
  }
}

async function handleSaveConflict() {
  const choice = await dialogAsk(T.conflictSaveTitle, T.conflictSaveBody, [
    { label: T.rebaseLatest, value: 'rebase', primary: true },
    { label: T.discardAndReload, value: 'reload' },
    { label: T.cancel, value: 'cancel', cancel: true },
  ]);
  if (choice === 'cancel') {
    externalChanged = true;
    renderBanners();
    return;
  }
  if (choice === 'reload') {
    drafts.clear();
    await loadState().catch(() => {});
    await loadUnit(currentUnitId, isExcel() ? currentRange : undefined, { remember: false });
    status(T.changedOutside);
    return;
  }
  // Rebase: keep user's modified drafts on top of the freshly loaded latest version.
  const savedDrafts = new Map(drafts);
  await loadState().catch(() => {});
  const ok = await loadUnit(currentUnitId, isExcel() ? currentRange : undefined, { remember: false, keepDrafts: true });
  if (!ok || !currentUnit) return;
  drafts.clear();
  for (const [id, val] of savedDrafts.entries()) {
    const latestItem = itemById(id);
    if (latestItem && latestItem.editable && latestItem.value !== val) {
      drafts.set(id, val);
    }
  }
  renderAll({ rebuildWorkspace: true });
  status(drafts.size ? T.unsaved(drafts.size) : T.changedOutside);
}

async function revertAllDrafts() {
  if (!drafts.size) return;
  commitActiveCellEdit(false);
  drafts.clear();
  renderAll({ rebuildWorkspace: true });
  status(T.reverted);
}

async function undo() {
  if (!active || !docState || !isWritable() || !docState.undo || undoing) return;
  if (!await confirmDiscardDrafts({ allowSave: false })) return;
  undoing = true;
  P.renderChrome();
  try {
    const r = await P.ask('doc-undo', { docId: docIdOf(), ...(isRemote() && docState.undo.id ? { undoId: docState.undo.id } : {}) });
    await loadState();
    const targetUnit = (r && r.unitId) || currentUnitId;
    const targetRange = isExcel() ? ((r && r.range) || currentRange) : undefined;
    await loadUnit(targetUnit, targetRange, { remember: true });
    const u = unitById(targetUnit);
    status(T.undone(u ? u.label : ''));
  } catch (error) {
    status((error && error.message) || P.t.failed, true);
    await loadState().catch(() => {});
    renderAll();
  } finally {
    undoing = false;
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
  const targetId = custom ? (custom.targetId || null) : (composer && composer.targetId) || null;
  const validTarget = targetId && itemById(targetId) && itemById(targetId).editable ? targetId : null;

  asking = true;
  renderAiDock();
  status(T.sending, false, null, 0);
  try {
    const r = await P.ask('doc-ask', {
      docId: docIdOf(),
      // The AI works on one section: the one holding the paragraph (or a <=12x30 Excel range).
      unitId: sectionOf(validTarget || selectedId || (currentUnit.items[0] && currentUnit.items[0].id)),
      ...(isExcel() ? { range: excelAiRange(validTarget || selectedId) } : {}),
      baseVersion: currentUnit.version,
      instruction,
      ...(validTarget ? { targetId: validTarget } : {}),
    });
    if (!custom) composer = null;
    status('');
    if (!r.sent && r.fallback) {
      fallbacks.set(r.request.requestId, { text: r.fallback.text, reason: r.fallback.reason });
      copyText(r.fallback.text);
    }
    focusRequestId = r.request.requestId;
    await loadState();
    renderAll();
    schedulePoll();
  } catch (error) {
    if (error && error.code === 'VERSION_CONFLICT') {
      status(error.message, true);
      if (!drafts.size) {
        await loadState().catch(() => {});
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
  if (resolvingIds.has(r.requestId)) return;
  if (action === 'apply') {
    if (!isWritable()) {
      status(T.readOnly, true);
      return;
    }
    if (drafts.size > 0) {
      const ok = await confirmDiscardDrafts({
        allowSave: false,
        title: T.applyDirtyTitle,
        body: T.applyDirtyBody(drafts.size),
        discardLabel: T.applyAnyway,
      });
      if (!ok) return;
    }
  }
  resolvingIds.add(r.requestId);
  renderAiDock();
  if (action === 'apply') status(T.applying, false, null, 0);
  try {
    await P.ask('doc-resolve', { docId: docIdOf(), requestId: r.requestId, action });
    fallbacks.delete(r.requestId);
    await loadState();
    if (action === 'apply') {
      drafts.clear();
      const targetRange = isExcel() ? (rangeContains(currentRange, r.range) ? currentRange : (r.range || currentRange)) : undefined;
      await loadUnit(r.unitId, targetRange, { remember: true });
      status(T.applied(scopeText(r.unitId, r.range)), false, docState && docState.undo ? { label: T.undo, run: undo } : null);
    } else {
      renderAll();
      status(T.discarded);
    }
  } catch (error) {
    await loadState().catch(() => {});
    renderAll();
    status((error && error.message) || P.t.failed, true);
  } finally {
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

function schedulePoll() {
  clearTimeout(pollTimer);
  if (!active || !docState || document.visibilityState !== 'visible' ||
      !(docState.requests || []).some((r) => r.status === 'waiting' && !isStuckPhase(phaseOf(r)))) return;
  pollTimer = setTimeout(pollNow, 4000);
}

async function pollNow() {
  clearTimeout(pollTimer);
  if (!active || !docState) return;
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
    if (isWritable() !== prevWritable && !drafts.size) {
      renderWorkspace();
      renderExcelBar();
    }
  }
  refreshProgressLabels();
  schedulePoll();
}

function refreshVisible() {
  if (active && document.visibilityState === 'visible') pollNow();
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

function cellDefaultAlign(item, displayText) {
  const st = item && item.look ? excelStyleOf(item.look.s) : null;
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
function renderExcelBar() {
  if (!isExcel()) {
    excelBarEl.hidden = true;
    return;
  }
  excelBarEl.hidden = false;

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

    excelBarEl.replaceChildren(
      h('div', { class: 'de-formula-row' }, cellAddrEl, fxTagEl, formulaInputEl, lockTagEl),
      rangeBarEl,
    );
  }

  syncExcelFormulaBar();
}

function syncExcelFormulaBar() {
  if (!isExcel() || !formulaInputEl) return;
  const curRange = (currentUnit && currentUnit.range) || currentRange || DEFAULT_RANGE;
  const { start, end } = parseExactRange(curRange);
  const used = sheetLook()?.used;
  const overflows = Boolean(
    start.col > 1 || start.row > 1
    || (used && (used.cols > end.col || used.rows > end.row)),
  );
  if (rangeBarEl) {
    rangeBarEl.hidden = !overflows;
    if (overflows && rangeMetaEl) {
      rangeMetaEl.textContent = used
        ? T.sheetExtent(curRange, Math.max(used.cols, end.col), Math.max(used.rows, end.row))
        : curRange;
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
  if (!isExcel() || !units.length) {
    sheetTabsEl.hidden = true;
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
        drafts.has(id) ? 'is-dirty' : '',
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

// ---- ui/doc/word.js

// Word: the page view. Paragraphs are drawn with the document's own formatting (styles, lists,
// tables, images) on a page shaped like the file's, and their text is edited in place. Only text
// changes: new paragraphs and formatting stay as they are, and saving sends the same paragraph
// edits as before.
// Part of the Word and Excel editor: scripts/build.cjs joins ui/doc/*.js into one function, so
// these files share their variables.

// Fonts Word documents name that a Mac or Windows computer may lack, with a close local font.
const FONT_FALLBACK = {
  宋体: 'Songti SC', SimSun: 'Songti SC', 新宋体: 'Songti SC', NSimSun: 'Songti SC',
  黑体: 'Heiti SC', SimHei: 'Heiti SC', 微软雅黑: 'PingFang SC', 'Microsoft YaHei': 'PingFang SC',
  等线: 'PingFang SC', DengXian: 'PingFang SC', 楷体: 'Kaiti SC', KaiTi: 'Kaiti SC', 楷体_GB2312: 'Kaiti SC',
  仿宋: 'STFangsong', FangSong: 'STFangsong', 仿宋_GB2312: 'STFangsong', 'Songti SC': 'SimSun', 'PingFang SC': 'Microsoft YaHei',
};
const DEFAULT_PAGE = { w: 794, ml: 96, mr: 96, mt: 96, mb: 96 };
const MAX_IMAGES = 40;
const images = new Map(); // `${docId}:${version}:${id}` -> Promise<{ src?, unsupported? }>

function fontFamily(list) {
  const names = [];
  for (const name of String(list || '').split('|').filter(Boolean)) {
    names.push(name);
    if (FONT_FALLBACK[name]) names.push(FONT_FALLBACK[name]);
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
  const span = h('span', { text });
  Object.assign(span.style, runCss(style));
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

/** An image of the document, loaded once per file version. Shared files show a placeholder. */
function imageEl(token) {
  const w = token.w || 120;
  const hgt = token.h || 80;
  const holder = h('span', { class: 'de-img-ph', title: T.image, contenteditable: 'false' });
  holder.style.width = `${w}px`;
  holder.style.aspectRatio = `${w} / ${hgt}`;
  holder.append(h('span', { text: T.image }));
  if (isRemote() || !currentUnit) return holder;
  const key = `${docIdOf()}:${currentUnit.version}:${token.img}`;
  if (!images.has(key)) {
    while (images.size >= MAX_IMAGES) images.delete(images.keys().next().value);
    images.set(key, P.ask('doc-media', { docId: docIdOf(), mediaId: token.img })
      .then(async (r) => {
        if (!r || !r.image) return { unsupported: r && r.unsupported };
        const src = `data:${r.image.mimeType};base64,${r.image.data}`;
        return { src: r.image.trim ? await trimMargins(src) : src };
      }, () => ({})));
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
    img.style.width = `${w}px`;
    img.style.aspectRatio = `${w} / ${hgt}`;
    holder.replaceWith(img);
  });
  return holder;
}

/** Fill a paragraph's text with its runs; a draft shows as plain text in the paragraph's style. */
function fillRuns(host, item) {
  const look = item.look || {};
  host.replaceChildren();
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
      tab.className = 'de-tab';
      host.append(tab);
    } else if (run.br) host.append(h('br'));
    else if (run.img) host.append(imageEl(run));
    else if (run.obj) host.append(h('span', { class: 'de-obj', text: T.object, contenteditable: 'false' }));
  }
  // A paragraph cut short for size shows its shortened end too.
  if (look.r.some((r) => r.n !== undefined) && at < value.length) host.append(document.createTextNode(value.slice(at)));
}

function paragraphCss(style, cell) {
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
  if (style.lp) css.lineHeight = `${style.lp}px`;
  else css.lineHeight = String(Math.round((style.lh || 1) * 1.2 * 100) / 100);
  if (style.bg) css.backgroundColor = style.bg;
  for (const [side, b] of Object.entries(style.bd || {})) {
    const name = side[0].toUpperCase() + side.slice(1);
    css[`border${name}`] = `${b.w}pt solid ${b.c}`;
    css[`padding${name}`] = `${b.gap}pt`;
  }
  if (cell) { delete css.marginLeft; delete css.marginRight; if (style.il) css.paddingLeft = `${Math.min(style.il, 24)}px`; }
  return css;
}

function paragraphEl(item, inCell) {
  const look = item.look || {};
  const style = paraStyleOf(look.p);
  const writable = isWritable();
  const editable = item.editable && writable;
  const wrap = h('div', {
    class: `de-pw${item.editable ? '' : ' is-locked'}${selectedId === item.id ? ' is-selected' : ''}`,
    'data-item-id': item.id,
    title: writable && !item.editable ? T.lockedPara : undefined,
  });
  if (style && !inCell) {
    if (style.sb) wrap.style.paddingTop = `${style.sb}px`;
    if (style.sa) wrap.style.paddingBottom = `${style.sa}px`;
  } else if (style && inCell && style.sa) wrap.style.paddingBottom = `${Math.min(style.sa, 6)}px`;
  const para = h('div', { class: 'de-p' });
  Object.assign(para.style, paragraphCss(style, inCell));
  if (look.l) {
    const mark = styledSpan(look.l.t, runStyleOf(look.l.s));
    mark.className = 'de-mark';
    mark.setAttribute('contenteditable', 'false');
    const hanging = style && style.fi < 0 ? -style.fi : 0;
    if (look.l.tab) mark.style.minWidth = hanging ? `${hanging}px` : '2em';
    else mark.style.marginRight = '0.3em';
    para.append(mark);
  }
  const host = h('span', { class: 'de-t' });
  fillRuns(host, item);
  para.append(host);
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
      hidden: !drafts.has(item.id),
      title: T.revertPara,
      'aria-label': T.revertPara,
      onmousedown: (e) => e.preventDefault(),
      onclick: (e) => {
        e.stopPropagation();
        drafts.delete(item.id);
        fillRuns(host, item);
        renderToolbar();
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
  host.addEventListener('focus', () => selectItem(item.id));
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
    setDraft(item.id, value);
  });
  host.addEventListener('keydown', (e) => {
    if (e.isComposing) return;
    if ((e.metaKey || e.ctrlKey) && (e.key.toLowerCase() === 's' || e.key === 'Enter')) {
      e.preventDefault();
      e.stopPropagation();
      saveEdits();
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
function tableEl(group, tableIndex) {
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
  const tbody = h('tbody');
  const opened = new Map(); // column -> td that a vertical merge continues
  for (const r of [...rows.keys()].sort((a, b) => a - b)) {
    const tr = h('tr');
    for (const c of [...rows.get(r).keys()].sort((a, b) => a - b)) {
      const { cell, items } = rows.get(r).get(c);
      const continued = cell.vm === 'c' && opened.get(c);
      if (continued) {
        continued.rowSpan += 1;
        // Text of a merged-away cell (usually none) stays editable in the cell it joins.
        for (const item of items) if (item.value || !item.editable) continued.append(paragraphEl(item, true));
        continue;
      }
      const td = h('td');
      if (cell.cs) td.colSpan = cell.cs;
      if (cell.bg) td.style.backgroundColor = cell.bg;
      if (cell.va) td.style.verticalAlign = cell.va === 'center' ? 'middle' : 'bottom';
      if (border) td.style.border = border;
      if (cell.vm === 'r') opened.set(c, td); else opened.delete(c);
      for (const item of items) td.append(paragraphEl(item, true));
      tr.append(td);
    }
    tbody.append(tr);
  }
  table.append(tbody);
  return h('div', { class: 'de-tbl-wrap' }, table);
}

function viewNav(delta) {
  const units = (docState && docState.units) || [];
  const at = units.findIndex((u) => u.id === currentUnitId);
  const target = units[at + delta];
  if (at < 0 || !target) return null;
  return h('button', {
    type: 'button',
    class: `de-view-nav ${delta < 0 ? 'up' : 'down'}`,
    onclick: () => step(delta),
  }, iconEl(delta < 0 ? 'left' : 'right'), delta < 0 ? T.viewBefore(target.label) : T.viewAfter(target.label));
}

function renderWordWorkspace() {
  const items = currentUnit.items || [];
  const page = (pageLook() && pageLook().page) || DEFAULT_PAGE;
  const desk = h('div', { class: 'de-desk' });
  desk.style.setProperty('--page-w', `${page.w}px`);
  // Margins shrink with the page when the sidebar is narrower than the paper.
  const margin = (value, least) => `clamp(${least}px, ${(value / page.w * 100).toFixed(2)}%, ${Math.max(least, value)}px)`;
  desk.style.setProperty('--page-ml', margin(page.ml, 18));
  desk.style.setProperty('--page-mr', margin(page.mr, 18));
  desk.style.setProperty('--page-mt', margin(page.mt, 22));
  desk.style.setProperty('--page-mb', margin(page.mb, 22));
  const before = viewNav(-1);
  if (before) desk.append(before);
  let sheet = h('div', { class: 'de-sheet' });
  desk.append(sheet);
  const newSheet = () => {
    if (!sheet.childElementCount) return;
    sheet = h('div', { class: 'de-sheet' });
    desk.append(sheet);
  };
  if (!items.length) sheet.append(h('div', { class: 'de-empty-state', text: T.emptyWord }));
  let previous = null;
  for (let i = 0; i < items.length; i++) {
    const item = items[i];
    const look = item.look || {};
    if (look.pb) newSheet();
    if (look.cell) {
      const group = [item];
      while (i + 1 < items.length && items[i + 1].look && items[i + 1].look.cell && items[i + 1].look.cell.t === look.cell.t) group.push(items[++i]);
      sheet.append(tableEl(group, look.cell.t));
      previous = null;
      if (group.some((g) => g.look.se)) newSheet();
      continue;
    }
    const el = paragraphEl(item, false);
    // Contextual spacing: no space between paragraphs of the same style.
    const style = paraStyleOf(look.p);
    if (previous && style && style.cs && previous.look.p === look.p) {
      el.style.paddingTop = '0';
      previous.el.style.paddingBottom = '0';
    }
    sheet.append(el);
    previous = { el, look };
    const breaksAfter = look.se || (look.r || []).some((r) => r.br === 'page');
    if (breaksAfter && i < items.length - 1) { newSheet(); previous = null; }
  }
  const after = viewNav(1);
  if (after) desk.append(after);
  workspaceEl.replaceChildren(desk);
}

// The page view sizes itself; nothing to grow by hand.
function autoGrowAllWordInputs() {}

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
  root.classList.toggle('de-word', isWord());
  root.classList.toggle('de-excel', isExcel());
  root.classList.toggle('de-readonly', !isWritable());
  P.renderChrome();
  renderToolbar();
  renderExcelBar();
  renderExcelSheetTabs();
  renderBanners();
  if (options.rebuildWorkspace) renderWorkspace();
  else syncWorkspaceMarks();
  renderAiDock();
}

function renderToolbar() {
  if (!active) return;
  const u = unitById(currentUnitId);
  // A document that fits on one page view needs no section name.
  const whole = isWord() && docState && docState.units && docState.units.length === 1;
  const label = whole ? T.wholeDoc : (currentUnit && currentUnit.label) || (u && u.label) || '';
  const dirtyCount = drafts.size;

  const info = h('div', { class: 'de-toolbar-info' },
    h('span', {
      class: 'de-unit-title',
      text: label,
      title: docState && docState.editing ? `${label} · ${T.editedCopyTip(docState.editing)}` : label,
    }),
  );

  const actions = h('div', { class: 'de-toolbar-actions' });
  if (dirtyCount > 0) {
    actions.append(
      h('span', { class: 'de-dirty-pill', text: T.unsaved(dirtyCount) }),
      h('button', {
        type: 'button',
        class: 'de-btn de-ghost',
        disabled: saving,
        text: T.revert,
        onclick: revertAllDrafts,
      }),
    );
  }
  if (isWritable()) {
    actions.append(h('button', {
      type: 'button',
      class: 'de-btn de-primary',
      disabled: saving || loadingUnit || dirtyCount === 0,
      title: `${T.save} (⌘/Ctrl+S)`,
      onclick: saveEdits,
    }, iconEl('save'), saving ? T.saving : T.save));
  }
  toolbarEl.replaceChildren(info, actions);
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
      const dirty = drafts.has(id);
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
      td.classList.toggle('is-dirty', drafts.has(id));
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
function renderAiDock() {
  aiEl.hidden = isRemote();
  if (!active || !docState || isRemote()) {
    aiEl.replaceChildren();
    return;
  }
  const keepScroll = aiEl.scrollTop;
  // Preserve composer focus/selection if the user is actively typing in the ask textarea.
  const prevAsk = aiEl.querySelector('.de-ask-area');
  const wasAskFocused = prevAsk && document.activeElement === prevAsk;
  const prevSelStart = wasAskFocused ? prevAsk.selectionStart : null;
  const prevSelEnd = wasAskFocused ? prevAsk.selectionEnd : null;

  const nodes = [];
  const scopeEl = h('div', { class: 'de-ai-scope', 'data-role': 'ai-scope' });
  fillAiScope(scopeEl);

  const askBtn = !composer && isWritable() && currentUnit
    ? h('button', {
      type: 'button',
      class: 'de-btn de-primary',
      disabled: loadingUnit,
      onclick: () => openComposer(),
    }, iconEl('spark'), T.askAi)
    : null;

  nodes.push(h('div', { class: 'de-ai-head' }, scopeEl, askBtn));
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
  const tid = activeTargetId();
  if (tid) {
    container.replaceChildren(
      h('span', { class: 'de-scope-chip' },
        h('span', { text: itemLabel(tid) }),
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
    container.replaceChildren(h('span', { text: T.noSelection(scopeText(askScopeId(), isExcel() ? excelAiRange() : currentRange)) }));
  }
}

function syncAiScope() {
  const scopeEl = aiEl.querySelector('[data-role="ai-scope"]');
  if (scopeEl) fillAiScope(scopeEl);
}

function syncAiDraftHint() {
  const hint = aiEl.querySelector('[data-role="draft-hint"]');
  if (!hint) return;
  hint.hidden = drafts.size === 0;
  const msg = hint.querySelector('.de-banner-msg');
  if (msg) msg.textContent = T.draftHint(drafts.size);
}

function renderComposer() {
  const scope = scopeText(askScopeId(), isExcel() ? excelAiRange() : currentRange);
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

  const draftHint = h('div', { class: 'de-banner', 'data-role': 'draft-hint', hidden: drafts.size === 0 },
    h('span', { class: 'de-banner-msg', text: T.draftHint(drafts.size) }),
    h('div', { class: 'de-banner-actions' },
      h('button', { type: 'button', class: 'de-btn', text: T.saveFirst, onclick: () => saveEdits() }),
    ),
  );

  requestAnimationFrame(() => autoGrow(area, 140));

  return h('div', { class: 'de-card is-focus' },
    h('div', { class: 'de-card-head' }, iconEl('spark'), h('b', { text: T.askTitle(scope) })),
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

// Prevent #viewer's preview keyboard shortcuts (=, +, -, 0, arrows) from hijacking editor typing / grid navigation.
root.addEventListener('keydown', (e) => {
  if (!active) return;
  if ((e.metaKey || e.ctrlKey) && e.key.toLowerCase() === 's') {
    e.preventDefault();
    e.stopPropagation();
    if (drafts.size > 0) saveEdits();
    return;
  }
  const inText = e.target && (e.target.tagName === 'INPUT' || e.target.tagName === 'TEXTAREA' || e.target.isContentEditable);
  if ((e.metaKey || e.ctrlKey) && !e.shiftKey && e.key.toLowerCase() === 'z' && !inText && drafts.size === 0 && isWritable() && docState && docState.undo) {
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
  els.zoomOut.hidden = true;
  els.zoomFit.hidden = true;
  els.zoomIn.hidden = true;
  if (editorPane) editorPane.hidden = true;
  undoBtn.hidden = false;
  // Downloading needs the whole file, which the sync channel does not carry.
  exportBtn.hidden = Boolean(record.remote) || isRemote();
  root.hidden = false;

  if (switching) {
    docState = { docId: record.docId, name: record.name, path: record.path, kind: record.editor || record.kind, units: [], requests: [], readOnly: true, undo: null, remote: Boolean(record.remote) };
    currentUnit = null;
    currentUnitId = null;
    currentRange = DEFAULT_RANGE;
    sheetRanges.clear();
    drafts.clear();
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
    await loadState(record.docId);
  } catch (error) {
    if (!active || mine !== openSeq) return;
    loadError = (error && error.message) || P.t.failed;
    status(loadError, true);
    renderAll();
    return;
  }
  if (!active || mine !== openSeq) return;

  const targetUnit = opts.slideId
    || (!switching && currentUnitId && unitById(currentUnitId) ? currentUnitId : null)
    || (docState.lastUnitId && unitById(docState.lastUnitId) ? docState.lastUnitId : null)
    || (docState.units[0] && docState.units[0].id);

  const sameAlreadyLoaded = !switching && currentUnit && coversUnit(targetUnit) && drafts.size > 0;
  if (sameAlreadyLoaded) {
    renderAll();
  } else if (targetUnit) {
    await loadUnit(targetUnit, isExcel() ? sheetRanges.get(targetUnit) : undefined, { remember: Boolean(opts.slideId) });
  } else {
    renderAll({ rebuildWorkspace: true });
  }

  schedulePoll();
}

function close() {
  if (!active) return;
  active = false;
  clearTimeout(pollTimer);
  if (modalOpenByUs) closeModal();

  docState = null;
  currentUnit = null;
  currentUnitId = null;
  currentRange = DEFAULT_RANGE;
  sheetRanges.clear();
  drafts.clear();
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
  toolbarEl.replaceChildren();
  excelBarEl.hidden = true;
  sheetTabsEl.hidden = true;
  sheetTabsEl.replaceChildren();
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
  els.empty.hidden = true;
}

async function step(delta) {
  if (!active || !docState || !docState.units || !docState.units.length) return;
  const idx = docState.units.findIndex((u) => u.id === currentUnitId);
  const next = docState.units[idx + delta];
  if (next) await navigateUnit(next.id, isExcel() ? sheetRanges.get(next.id) : undefined, { remember: true });
}

async function select(unitId) {
  if (!active || !docState || !unitById(unitId)) return;
  await navigateUnit(unitId, isExcel() ? sheetRanges.get(unitId) : undefined, { remember: true });
}

async function reload() {
  if (!active || !docState) return;
  if (!await confirmDiscardDrafts()) return;
  await loadState().catch((e) => status((e && e.message) || P.t.failed, true));
  if (!active) return;
  const validUnit = (currentUnitId && unitById(currentUnitId)) ? currentUnitId : (docState.units[0] && docState.units[0].id);
  await loadUnit(validUnit, isExcel() ? currentRange : undefined, { remember: false });
  status(P.t.updated || T.changedOutside);
}

async function fileChanged() {
  if (!active || !docState) return;
  const prevVersion = currentUnit && currentUnit.version;
  await loadState().catch(() => {});
  if (!active || !currentUnitId) return;
  const id = docIdOf();
  const targetUnit = unitById(currentUnitId) ? currentUnitId : (docState.units[0] && docState.units[0].id);
  if (!targetUnit) return;

  if (drafts.size === 0) {
    await loadUnit(targetUnit, isExcel() ? currentRange : undefined, { remember: false });
    if (currentUnit && currentUnit.version !== prevVersion) {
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
    if (active && probe && probe.version !== prevVersion) {
      externalChanged = true;
      renderBanners();
    }
  } catch {
    if (active) {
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
  if (req && !requestMatchesCurrent(req) && drafts.size === 0) {
    await loadUnit(req.unitId, isExcel() ? (req.range || DEFAULT_RANGE) : undefined, { remember: true, focusId: req.targetId });
  } else {
    renderAll();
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
  if (active) autoGrowAllWordInputs();
}

window.OfficeDocumentEditor = {
  active: () => active,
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
};
syncLang();
})();


'use strict';
// Transport of the global Office panel (right sidebar "+" menu). It belongs to no task: files the
// user opens from its file list are read and saved through the panel's own operations, and files
// other computers share travel over device sync.
(() => {
  const embed = window.OfficeEmbed;
  const preview = window.OfficePreview;
  let locale = 'en';
  const expired = () => new Error(locale === 'zh' ? '共享已过期，请从源任务重新共享。' : 'Share expired. Share the file again from its source task.');
  const remote = window.createRemotePptTransport(
    (args, progress) => preview.channelRequest('remote', { args }, progress), expired);
  const local = (op, fields, progress) => preview.channelRequest('local', { args: { ...fields, op } }, progress);
  let shared = [];
  const isShared = (docId) => typeof docId === 'string' && shared.some((d) => d.docId === docId);
  embed.transport = {
    session: 'remote',
    embedded: true,
    lang: () => locale,
    async ask(op, fields = {}, onProgress) {
      if (op === 'shared') {
        const data = await remote('state', {}, onProgress);
        shared = (data.docs || []).map((d) => ({ ...d, remote: true }));
        return { docs: shared };
      }
      if (isShared(fields.docId)) return remote(op, fields, onProgress);
      if (op === 'state') {
        const own = await local('state', fields, onProgress);
        shared = shared.filter((d) => d.expiresAt > Date.now());
        return { ...own, docs: [...own.docs, ...shared] };
      }
      return local(op, fields, onProgress);
    },
  };
  fetch('/app-context').then((response) => response.json()).then(({ context }) => {
    const language = context?.uiLocale || context?.locale || navigator.language;
    if (/^zh(?:-|$)/i.test(language)) locale = 'zh';
  }).catch(() => {}).finally(embed.resolve);
})();

