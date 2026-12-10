// Slide card shell (MCP App). Inlined into ui/editor.html by scripts/build.cjs after task.js and
// the editors (ui/deck/, ui/doc/). It connects the standard App SDK, reads the deck from the
// card's tool result, and gives task.js a transport that turns every request into a
// presentation_ui call.
//
// Clicking the file heading opens it in the task's right sidebar. The slide thumbnails and
// document sections open it at a specific location. Editing happens in the sidebar.
import { App } from '@modelcontextprotocol/ext-apps';

const E = window.OfficeEmbed;
const P = window.OfficePreview;
const TEXT = {
  en: {
    open: 'Open', opening: 'Opening…',
    slides: (n) => `${n} slide${n === 1 ? '' : 's'}`,
    sheets: (n) => `${n} sheet${n === 1 ? '' : 's'}`,
    sections: (n) => `${n} section${n === 1 ? '' : 's'}`,
    edited: 'edited',
    waiting: 'Loading…', missing: 'File unavailable.',
    openFailed: 'Could not open.',
    openTimeout: 'Opening timed out. Try again.',
    previewUnavailable: 'Preview unavailable.',
    syncExpired: 'Connection expired. Share the file again from the source task.',
    stripHidden: 'Hidden', stripFailed: 'Unavailable', stripBack: 'Previous slides', stripMore: 'Next slides',
    stripShow: (n) => `Show slide ${n}`,
    sidebarOpened: 'Requested the Office sidebar on the computer running this task.',
  },
  zh: {
    open: '打开', opening: '打开中…',
    slides: (n) => `${n} 页`,
    sheets: (n) => `${n} 个工作表`,
    sections: (n) => `${n} 组段落`,
    edited: '已编辑',
    waiting: '载入中…', missing: '未找到文件。',
    openFailed: '无法打开。',
    openTimeout: '打开超时，请重试。',
    previewUnavailable: '预览不可用。',
    syncExpired: '连接已过期，请在源任务重新共享。',
    stripHidden: '隐藏页', stripFailed: '不可用', stripBack: '上一批', stripMore: '下一批',
    stripShow: (n) => `查看第 ${n} 页`,
    sidebarOpened: '已向运行任务的电脑请求打开 Office 侧栏。',
  },
};
const app = new App({ name: 'Office', version: '1.0.0' }, {}, { autoResize: document.body.classList.contains('inline') });
const lifetime = new AbortController();
let deck = null;
let documentCard = null;
let ctx = {};
let sidebar = false;
let remotePpt = false;
let cardCanOpen = false;
let opening = false;
let resolveDeck;
const deckReady = new Promise((resolve) => { resolveDeck = resolve; });

const lang = () => {
  const locale = String(ctx.locale || navigator.language || 'en');
  return /^zh(-CN|-Hans|$)/i.test(locale) ? 'zh' : 'en';
};
const T = () => TEXT[lang()];
const options = (onProgress, timeout = 30 * 60 * 1000) => ({
  timeout, maxTotalTimeout: timeout, signal: lifetime.signal,
  onprogress: (p) => { if (onProgress && p && p.message) onProgress(p.message); },
});

async function tool(name, args, onProgress, timeout) {
  const r = await app.callServerTool({ name, arguments: args }, options(onProgress, timeout));
  if (r.isError) {
    const sc = r.structuredContent || {};
    const text = (r.content || []).filter((c) => c.type === 'text').map((c) => c.text).join('\n');
    const message = sc.code === 'SYNC_SHARE_UNAVAILABLE' ? T().syncExpired : sc.message || text || 'Error';
    throw Object.assign(new Error(message), { code: sc.code });
  }
  return r.structuredContent;
}

const callRemote = window.createRemotePptTransport(
  (args, onProgress, timeout) => tool('office_remote_ppt_ui', args, onProgress, timeout),
  () => new Error(T().syncExpired),
);

// Files other computers shared with this one, as last read for the editor tab's file list.
// Requests about them travel over device sync; everything else stays with the task.
let shared = [];
const isShared = (docId) => typeof docId === 'string' && shared.some((d) => d.docId === docId);

async function call(op, fields, onProgress, timeout) {
  if (remotePpt) return callRemote(op, fields, onProgress, timeout);
  if (sidebar) {
    if (op === 'shared') {
      const data = await callRemote('state', {}, onProgress, timeout);
      shared = (data.docs || []).map((d) => ({ ...d, remote: true }));
      return { docs: shared };
    }
    if (isShared(fields?.docId)) return callRemote(op, fields, onProgress, timeout);
    if (op === 'state') {
      const local = await tool('presentation_ui', { ...fields, op }, onProgress, timeout);
      // Expired shares drop out of the list; the task's files keep their order.
      shared = shared.filter((d) => d.expiresAt > Date.now());
      return { ...local, docs: [...local.docs, ...shared] };
    }
  }
  const card = documentCard || deck;
  const args = { ...(!sidebar && card ? { docId: card.docId } : {}), ...fields, op };
  return tool('presentation_ui', args, onProgress, timeout);
}

E.transport = {
  session: 'card',
  lang,
  embedded: true,
  ask(op, fields, onProgress) {
    if (op === 'forget') return Promise.resolve({ docs: [], current: null });
    if (E.kind === 'card-preview') {
      if (!['state', 'page', 'check', 'image-chunk'].includes(op)) return Promise.reject(new Error(T().previewUnavailable));
      return call(op, { ...fields, remember: false }, onProgress, 30000).catch((error) => {
        if (lifetime.signal.aborted) throw error;
        throw Object.assign(new Error(T().previewUnavailable), { code: error.code });
      });
    }
    return call(op, fields, onProgress);
  },
};

function syncOpeningState() {
  const btn = bar.querySelector('button.eb-heading');
  if (!btn) return;
  if (opening) btn.setAttribute('aria-disabled', 'true');
  else btn.removeAttribute('aria-disabled');
  btn.classList.toggle('is-opening', opening);
  const label = btn.querySelector('.eb-open-label');
  if (label) label.textContent = opening ? T().opening : T().open;
}

/** Open the Office editor on the viewing computer when the host can do so. */
async function openAt(locationId) {
  if (opening || !cardCanOpen) return;
  opening = true;
  syncOpeningState();
  P.setStatus('');
  const fields = locationId ? (documentCard ? { unitId: locationId } : { slideId: locationId }) : {};
  try {
    const result = await call('open-sidebar', fields, undefined, 8000);
    const opened = await app.callServerTool({
      name: 'cindy.ui.open',
      arguments: { viewId: 'slide-editor', input: result.target },
    }, options(undefined, 6000));
    const message = opened.content?.find((item) => item.type === 'text')?.text;
    if (opened.isError) throw new Error(message || 'MCP_APP_ACTION_UNAVAILABLE');
    const receipt = opened.structuredContent || JSON.parse(message || '{}');
    if (receipt.opened !== true) throw new Error('MCP_APP_ACTION_UNAVAILABLE');
  } catch (error) {
    const detail = String(error?.message || '');
    P.setStatus(/timeout|timed out/i.test(detail) ? T().openTimeout : T().openFailed, true);
  } finally {
    opening = false;
    syncOpeningState();
  }
}
E.openAt = openAt;

// ------------------------------------------------------------------ the card's own bar
const bar = document.getElementById('embedBar');
const h = (tag, attrs, ...kids) => {
  const el = document.createElement(tag);
  for (const [k, v] of Object.entries(attrs || {})) {
    if (v === undefined || v === false || v === null) continue;
    if (k === 'class') el.className = v; else if (k === 'text') el.textContent = v;
    else if (k.startsWith('on')) el.addEventListener(k.slice(2), v); else el.setAttribute(k, v);
  }
  for (const c of kids) if (c) el.append(c);
  return el;
};

let barKey = '';
function barMessage(text) { barKey = ''; bar.replaceChildren(h('span', { class: 'eb-meta', text })); }

const DECK_ICON = '<svg viewBox="0 0 24 24" aria-hidden="true"><rect x="3" y="4" width="18" height="13" rx="2"/><path d="M8 21h8M12 17v4M7 9h6M7 12.5h4"/></svg>';
const WORD_ICON = '<svg viewBox="0 0 24 24" aria-hidden="true"><path d="M6 3h8l4 4v14H6zM14 3v5h4M9 12h6M9 16h6"/></svg>';
const EXCEL_ICON = '<svg viewBox="0 0 24 24" aria-hidden="true"><rect x="4" y="4" width="16" height="16" rx="2"/><path d="M4 10h16M4 15h16M10 4v16M15 4v16"/></svg>';
const CHEVRON_ICON = '<svg class="btn-ico" viewBox="0 0 24 24" aria-hidden="true"><path d="M9 6l6 6-6 6"/></svg>';
const strip = h('div', { class: 'doc-strip', hidden: true });
bar.after(strip);

function renderFileHeading(file, icon, description, detail) {
  const glyph = h('span', { class: `eb-glyph ${file.kind || ''}`, 'aria-hidden': 'true' });
  glyph.innerHTML = icon;
  const body = h('span', { class: 'eb-body' },
    h('span', { class: 'eb-name', title: file.path, text: file.name }),
    description && h('span', { class: 'eb-meta', title: detail, text: description }));
  if (!cardCanOpen) {
    bar.replaceChildren(h('div', { class: 'eb-heading' }, glyph, body));
    return;
  }
  const cue = h('span', { class: 'eb-open' }, h('span', { class: 'eb-open-label', text: opening ? T().opening : T().open }));
  cue.insertAdjacentHTML('beforeend', CHEVRON_ICON);
  bar.replaceChildren(h('button', {
    type: 'button',
    class: `eb-heading${opening ? ' is-opening' : ''}`,
    'aria-disabled': opening ? 'true' : undefined,
    onclick: () => openAt(),
  }, glyph, body, cue));
}

function renderBar() {
  if (sidebar) return;
  const t = T();
  if (documentCard) {
    renderDocumentCard(t);
    return;
  }
  if (!deck) { barMessage(t.waiting); return; }
  const editing = P && P.embedDeck && P.embedDeck();
  const facts = [t.slides((editing && editing.slides.length) || deck.slideCount)];
  const copy = (editing && editing.editing) || deck.editing;
  if (copy) facts.push(t.edited);
  // Keep keyboard focus on the file heading during preview updates and while it opens.
  const key = JSON.stringify([lang(), deck.name, deck.path, copy || '', facts, cardCanOpen]);
  if (key === barKey) return;
  barKey = key;
  renderFileHeading(deck, DECK_ICON, facts.join(' · '), copy);
}

function documentMeta(file, t) {
  const units = file.units || [];
  const facts = [];
  if (units.length === 1) facts.push(units[0].label);
  else if (units.length > 1) facts.push(file.kind === 'excel' ? t.sheets(units.length) : t.sections(units.length));
  else facts.push(file.kind === 'excel' ? 'Excel' : 'Word');
  if (file.editing) facts.push(t.edited);
  return facts.join(' · ');
}

function renderDocumentCard(t) {
  const file = documentCard;
  const units = file.units || [];
  const key = JSON.stringify([lang(), file.docId, file.name, file.path, file.kind, file.editing || '', units, cardCanOpen]);
  if (barKey === key) return;
  barKey = key;
  const excel = file.kind === 'excel';
  renderFileHeading(file, excel ? EXCEL_ICON : WORD_ICON, documentMeta(file, t), file.editing || undefined);
  const showStrip = units.length > 1;
  strip.replaceChildren(...(showStrip ? units : []).map((unit) => (
    cardCanOpen
      ? h('button', { type: 'button', class: 'small', text: unit.label, title: unit.label, onclick: () => openAt(unit.id) })
      : h('span', { class: 'doc-tag', text: unit.label, title: unit.label })
  )));
  strip.hidden = !showStrip;
  document.body.classList.add('document-card');
}

function applyContext() {
  const previousLanguage = lang();
  ctx = app.getHostContext() || {};
  document.body.classList.toggle('is-fullscreen', ctx.displayMode === 'fullscreen');
  if (E.kind === 'card-preview') setPreviewSize();
  if (ctx.theme) document.documentElement.style.colorScheme = ctx.theme;
  const vars = (ctx.styles && ctx.styles.variables) || {};
  for (const [key, value] of Object.entries(vars)) if (key.startsWith('--') && typeof value === 'string') document.documentElement.style.setProperty(key, value);
  renderBar();
  if (P && P.renderChrome) P.renderChrome();
  if (P && P.hooks && P.hooks.relayout) P.hooks.relayout();
  if (previousLanguage !== lang() && P.hooks.locale) P.loadLocale().then(() => { P.renderChrome(); window.OfficeFileBrowser?.setup(); P.hooks.locale(); });
}

function setPreviewSize() {
  const wasInline = document.body.classList.contains('inline');
  document.body.classList.toggle('inline', ctx.displayMode !== 'fullscreen');
  if (!wasInline && ctx.displayMode !== 'fullscreen' && previewStrip) requestAnimationFrame(() => previewStrip.returned());
}

function acceptDeck(result) {
  const file = result?._meta?.officeDocument;
  if (file && ['word', 'excel'].includes(file.kind) && /^[0-9a-f]{32}$/.test(String(file.docId))) {
    documentCard = file;
    resolveDeck(file);
    renderBar();
    return;
  }
  const d = result && result._meta && result._meta.officeDeck;
  if (d && /^[0-9a-f]{32}$/.test(String(d.docId))) { deck = d; resolveDeck(d); renderBar(); }
}

app.ontoolresult = acceptDeck;
let previewStrip = null;
let nativeEditor = false;
let acceptedInput;
let navigation = Promise.resolve();

app.onhostcontextchanged = () => {
  applyContext();
  const target = ctx.cindy?.input;
  if (!nativeEditor || !target?.docId || target.seq === acceptedInput) return;
  acceptedInput = target.seq;
  navigation = navigation.then(async () => {
    await P.start();
    if (lifetime.signal.aborted || !await P.hooks.leave()) return;
    await P.openDoc(target.docId, undefined, true, target.slideId);
    if (target.requestId) await P.hooks.proposal(target);
  }).catch((error) => P.setStatus(error.message, true));
};
app.onteardown = async () => { lifetime.abort(); return {}; };

/**
 * The open editor follows the file and slide the AI worked on last (an opened file, a proposed
 * edit or a change made with OfficeCLI), checking every few seconds while it is visible. Unsaved
 * text is kept: hooks.leave() asks before moving away.
 */
function followNavigation(seen = 0) {
  let last = Number(seen) || 0;
  const tick = async () => {
    if (lifetime.signal.aborted) return;
    if (document.visibilityState === 'visible') {
      try {
        const target = await call('nav', {}, undefined, 8000);
        if (target.docId && Number(target.seq) > Math.max(last, Number(acceptedInput) || 0)) {
          last = Number(target.seq);
          navigation = navigation.then(async () => {
            await P.start();
            if (lifetime.signal.aborted || !await P.hooks.leave()) return;
            await P.openDoc(target.docId, undefined, true, target.slideId);
            if (target.requestId) await P.hooks.proposal(target);
          }).catch((error) => P.setStatus(error.message, true));
        }
      } catch { /* the next check retries */ }
    }
    if (!lifetime.signal.aborted) setTimeout(tick, 2500);
  };
  setTimeout(tick, 2500);
}

function startCardPolling() {
  let visible = false;
  let timer;
  let running = false;
  let revision = '';
  const canPoll = () => visible && document.visibilityState === 'visible' && !lifetime.signal.aborted;
  function schedule() {
    clearTimeout(timer);
    if (canPoll() && !running) timer = setTimeout(poll, 4000);
  }
  async function poll() {
    if (!canPoll()) return;
    running = true;
    try {
      const preview = E.kind === 'card-preview';
      const file = documentCard || deck;
      const page = P.doc;
      if (!file || opening || P.busy || (preview && !page?.revision)) return;
      const result = await call('check', { docId: file.docId, revision: preview ? page.revision : revision }, undefined, 8000);
      if (!canPoll() || !result.exists || !result.changed) return;
      if (preview) {
        if (P.doc === page && !P.busy) await P.loadPage(page.docId, page.page, { refresh: true, keepStatus: true });
        if (previewStrip) await previewStrip.reload();
        return;
      }
      if (documentCard) {
        const state = await call('doc-state', { docId: file.docId }, undefined, 10000);
        Object.assign(file, { units: state.units, editing: state.editing });
        renderBar();
      } else {
        await P.hooks.refreshCard();
      }
      revision = result.revision;
    } catch { /* Keep the last preview while a transient connection error clears. */ }
    finally { running = false; schedule(); }
  }
  const observer = new IntersectionObserver(([entry]) => { visible = entry.isIntersecting; schedule(); });
  observer.observe(document.body);
  document.addEventListener('visibilitychange', schedule, { signal: lifetime.signal });
  lifetime.signal.addEventListener('abort', () => { clearTimeout(timer); observer.disconnect(); }, { once: true });
}

try {
  await app.connect();
  applyContext();
  const viewId = ctx.cindy?.source?.viewId;
  cardCanOpen = viewId === 'slide-card';
  remotePpt = viewId === 'remote-ppt-editor';
  sidebar = viewId === 'slide-editor' || remotePpt;
  if (sidebar) {
    document.body.classList.remove('inline');
    bar.hidden = true;
    const input = ctx.cindy?.input;
    const target = remotePpt ? {} : input?.docId ? input : await call('nav', {}, undefined, 8000).catch(() => ({}));
    acceptedInput = target.seq;
    nativeEditor = !remotePpt;
    if (nativeEditor) followNavigation(target.seq);
    E.kind = remotePpt ? 'remote-ppt' : 'sidebar';
    E.transport.initial = target;
    E.resolve();
  } else {
    const result = ctx.cindy?.context?.tool?.result;
    acceptDeck(result);
    const path = result?.structuredContent?.input || ctx.cindy?.context?.tool?.input?.input;
    if (cardCanOpen && !deck && !documentCard && typeof path === 'string') {
      const state = await call('state', {});
      const doc = state.docs.find((item) => item.path === path);
      if (doc?.editor) {
        const data = await call('doc-state', { docId: doc.docId });
        documentCard = { ...doc, kind: doc.editor, units: data.units, unitId: data.lastUnitId, editing: data.editing };
        resolveDeck(documentCard);
        renderBar();
      } else if (doc) {
        const data = await call('deck-state', { docId: doc.docId });
        deck = { ...doc, slideCount: data.slides.length, editing: data.editing };
        resolveDeck(deck);
      }
    }
    const found = await Promise.race([deckReady, new Promise((resolve) => setTimeout(() => resolve(null), 15000))]);
    if (!found) barMessage(T().missing);
    else {
      if (!cardCanOpen && deck) {
        E.kind = 'card-preview';
        document.body.classList.add('card-preview');
        setPreviewSize();
        enablePreviewSwipe();
        previewStrip = await startPreviewStrip().catch(() => null);
      } else if (documentCard) {
        E.kind = 'summary-card';
        document.body.classList.add('document-card');
      }
      renderBar();
      E.resolve();
      startCardPolling();
    }
  }
} catch {
  barMessage(T().missing);
}
window.addEventListener('office-deck-changed', renderBar);

function enablePreviewSwipe() {
  let start = null;
  P.els.viewer.addEventListener('touchstart', (e) => {
    if (e.touches.length !== 1) return;
    start = { x: e.touches[0].clientX, y: e.touches[0].clientY };
  }, { passive: true });
  P.els.viewer.addEventListener('touchend', (e) => {
    if (!start || !e.changedTouches.length) return;
    const dx = e.changedTouches[0].clientX - start.x;
    const dy = e.changedTouches[0].clientY - start.y;
    start = null;
    if (Math.abs(dx) < 40 || Math.abs(dx) < Math.abs(dy) * 1.4) return;
    if (dx < 0) P.els.next.click();
    else P.els.prev.click();
  }, { passive: true });
}

// ------------------------------------------------------------------ the preview card's slide strip
// A card that cannot open the sidebar still shows the deck as a sideways row of slides, as the
// openable card does. Clicking a slide expands the card and shows that slide large; the page
// controls there move through the deck.
async function startPreviewStrip() {
  const data = await call('deck-state', { docId: deck.docId }, undefined, 15000);
  let slides = data.slides || [];
  if (!slides.length) return null;
  const smalls = new Map(); // slideId -> { version, src } | { version, failed }
  const wanted = new Set();
  let loading = false;
  let generation = 0;
  let raf = 0;
  let sidebarPage = 0; // the slide last opened in the sidebar, marked in the row
  const row = h('div', { class: 'srow' });
  const navButton = (dir) => {
    const b = h('button', { type: 'button', class: `snav ${dir < 0 ? 'prev' : 'next'}`, tabindex: '-1',
      onclick: () => row.scrollBy({ left: dir * Math.max(row.clientWidth * 0.75, 120), behavior: 'smooth' }) });
    b.innerHTML = `<svg class="ico" viewBox="0 0 24 24" aria-hidden="true"><path d="${dir < 0 ? 'M15 6l-6 6 6 6' : 'M9 6l6 6-6 6'}"/></svg>`;
    return b;
  };
  const navPrev = navButton(-1);
  const navNext = navButton(1);
  const stripEl = h('div', { class: 'slide-strip preview' }, row, navPrev, navNext);
  bar.after(stripEl);
  document.body.classList.add('has-strip');
  const shape = () => window.OfficeEditorKit.shapeStrip(stripEl, row);
  row.addEventListener('scroll', () => { if (!raf) raf = requestAnimationFrame(() => { raf = 0; shape(); }); }, { passive: true });
  new ResizeObserver(shape).observe(row);
  let observer = null;

  async function show(slide) {
    if (!slide.page || opening) return;
    // First the task's Office sidebar at this slide; if it cannot open, the expanded card.
    opening = true;
    P.setStatus('');
    try {
      const out = await call('open-preview-sidebar', { docId: deck.docId, page: slide.page }, undefined, 20000);
      if (out && out.opened) {
        sidebarPage = out.page || slide.page;
        render();
        P.setStatus(T().sidebarOpened, false, 4000);
        return;
      }
    } catch { /* falls back to the expanded card below */ } finally {
      opening = false;
    }
    if ((ctx.availableDisplayModes || []).includes('fullscreen')) {
      try { await app.requestDisplayMode({ mode: 'fullscreen' }); } catch { /* stays inline */ }
    }
    sidebarPage = 0;
    if (!P.busy) await P.loadPage(deck.docId, slide.page, {});
    render();
  }

  function render() {
    const t = T();
    navPrev.setAttribute('aria-label', t.stripBack);
    navNext.setAttribute('aria-label', t.stripMore);
    const ids = slides.map((s) => s.slideId).join(',');
    if (row.dataset.ids !== ids) {
      row.dataset.ids = ids;
      row.replaceChildren(...slides.map((s) => h('button', { type: 'button', class: 'sslot', 'data-id': s.slideId },
        h('span', { class: 'st' },
          h('img', { alt: '', hidden: true, draggable: 'false' }),
          h('span', { class: 'stnote' }),
          h('span', { class: 'stnum' })))));
      if (observer) observer.disconnect();
      observer = new IntersectionObserver((entries) => {
        let added = false;
        for (const e of entries) if (e.isIntersecting && !wanted.has(e.target.dataset.id)) { wanted.add(e.target.dataset.id); added = true; }
        if (added) loadSmalls();
      }, { root: row, rootMargin: '0px 60%' });
      for (const el of row.children) observer.observe(el);
    }
    stripEl.style.setProperty('--slide-ratio', data.size && data.size.width && data.size.height ? `${data.size.width} / ${data.size.height}` : '16 / 9');
    const currentPage = sidebarPage || (P.doc && P.doc.docId === deck.docId ? P.doc.page : 0);
    for (const slot of row.children) {
      const meta = slides.find((s) => s.slideId === slot.dataset.id);
      if (!meta) continue;
      const small = smalls.get(meta.slideId);
      const st = slot.firstChild;
      const img = st.querySelector('img');
      const note = st.querySelector('.stnote');
      slot.onclick = () => show(meta);
      slot.classList.toggle('current', Boolean(currentPage && meta.page === currentPage));
      slot.title = meta.title ? `${meta.number}. ${meta.title}` : String(meta.number);
      slot.setAttribute('aria-label', t.stripShow(meta.number));
      st.classList.toggle('off', !meta.page);
      st.classList.toggle('loading', Boolean(meta.page && !(small && (small.src || small.failed))));
      if (!meta.page) { img.hidden = true; note.textContent = t.stripHidden; }
      else if (small && small.src) { if (img.getAttribute('src') !== small.src) img.src = small.src; img.hidden = false; note.textContent = ''; }
      else { img.hidden = true; note.textContent = small && small.failed ? t.stripFailed : ''; }
      st.querySelector('.stnum').textContent = String(meta.number);
    }
    shape();
    loadSmalls();
  }

  /** A thumbnail as an <img> source; a large slide SVG is fetched in pieces. */
  async function cardImageSrc(image) {
    if (typeof image.data === 'string') return `data:${image.mimeType};base64,${image.data}`;
    const id = image.chunks && image.chunks.id;
    if (typeof id !== 'string') return null;
    const parts = [];
    let offset = 0;
    for (let guard = 0; offset !== null && guard < 200; guard++) {
      const piece = await call('image-chunk', { chunk: id, docId: image.chunks.docId, offset }, undefined, 60000);
      if (!piece || typeof piece.data !== 'string') return null;
      parts.push(piece.data);
      offset = piece.next;
    }
    return offset === null ? `data:${image.mimeType};base64,${parts.join('')}` : null;
  }

  /** Small pictures for the slides near the visible part of the row, a few at a time. */
  async function loadSmalls() {
    if (loading || lifetime.signal.aborted) return;
    const fresh = (s) => { const x = smalls.get(s.slideId); return x && x.version === s.version; };
    const need = slides.filter((s) => s.page && wanted.has(s.slideId) && !fresh(s));
    if (!need.length) return;
    const run = [need[0]];
    for (const s of need.slice(1)) { if (s.page !== run[run.length - 1].page + 1 || run.length >= 8) break; run.push(s); }
    const byPage = new Map(run.map((s) => [s.page, { slideId: s.slideId, version: s.version }]));
    const requestedGeneration = generation;
    const docId = deck.docId;
    let got = 0;
    loading = true;
    try {
      const out = await call('deck-thumbs', { docId, from: run[0].page, count: run.length }, undefined, 60000);
      for (const image of out.images || []) {
        if (requestedGeneration !== generation || lifetime.signal.aborted) break;
        const at = byPage.get(image.page);
        if (!at) continue;
        let next = image;
        const src = await P.retryPreview(async () => {
          const current = next || (await call('deck-thumbs', { docId, from: image.page, count: 1 }, undefined, 60000)).images?.[0];
          next = null;
          return current ? cardImageSrc(current) : null;
        }).catch(() => null);
        if (requestedGeneration !== generation || lifetime.signal.aborted) break;
        if (src) { smalls.set(at.slideId, { version: at.version, src }); got++; }
      }
    } catch { /* marked below */ } finally {
      loading = false;
    }
    if (lifetime.signal.aborted) return;
    if (!got && requestedGeneration === generation) {
      for (const s of run) smalls.set(s.slideId, { version: s.version, failed: true });
    }
    render();
  }

  render();
  return {
    /** Back in the chat after the expanded view: mark and centre the slide shown last. */
    returned() {
      render();
      const slot = row.querySelector('.sslot.current');
      if (slot && row.clientWidth) row.scrollLeft = slot.offsetLeft + slot.offsetWidth / 2 - row.clientWidth / 2;
      shape();
    },
    /** The file changed: re-read the slide list; slides whose version changed get new pictures. */
    async reload() {
      const next = await call('deck-state', { docId: deck.docId }, undefined, 15000);
      generation++;
      slides = next.slides || slides;
      data.size = next.size || data.size;
      render();
    },
  };
}
