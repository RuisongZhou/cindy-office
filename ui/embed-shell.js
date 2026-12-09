// Slide card shell (MCP App). Inlined into ui/editor.html by scripts/build-editor.cjs after
// task.js and deck.js. It connects the standard App SDK, reads the deck from the card's tool
// result, and gives task.js a transport that turns every request into a presentation_ui call.
//
// The card only finds slides: it shows the deck as a sideways strip of small slides, and clicking
// one opens the deck in the task's right sidebar at that slide (an open sidebar scrolls there).
// Editing, requests to the AI and downloading all happen in the sidebar.
import { App } from '@modelcontextprotocol/ext-apps';

const E = window.OfficeEmbed;
const P = window.OfficePreview;
const TEXT = {
  en: {
    sidebar: 'Open in sidebar',
    slides: (n) => `${n} slide${n === 1 ? '' : 's'}`, edited: 'edited',
    waiting: 'Loading Office file…', missing: 'No Office file linked. Ask the AI to open it again.',
    sidebarFailed: (why) => `Could not open sidebar${why ? `: ${why}` : '.'}`,
  },
  zh: {
    sidebar: '在侧栏打开',
    slides: (n) => `${n} 页`, edited: '已编辑',
    waiting: '正在载入…', missing: '未关联 Office 文件，请让 AI 重新打开。',
    sidebarFailed: (why) => `无法打开右侧栏${why ? `：${why}` : '。'}`,
  },
};
const app = new App({ name: 'Office', version: '1.0.0' }, {}, { autoResize: document.body.classList.contains('inline') });
const lifetime = new AbortController();
let deck = null;
let documentCard = null;
let ctx = {};
let sidebar = false;
let resolveDeck;
const deckReady = new Promise((resolve) => { resolveDeck = resolve; });

const lang = () => {
  const locale = String(ctx.locale || navigator.language || 'en');
  return /^zh(-CN|-Hans|$)/i.test(locale) ? 'zh' : 'en';
};
const T = () => TEXT[lang()];
const options = (onProgress) => ({
  timeout: 30 * 60 * 1000, maxTotalTimeout: 30 * 60 * 1000, signal: lifetime.signal,
  onprogress: (p) => { if (onProgress && p && p.message) onProgress(p.message); },
});

async function call(op, fields, onProgress) {
  const card = documentCard || deck;
  const args = { ...(!sidebar && card ? { docId: card.docId } : {}), ...fields, op };
  const r = await app.callServerTool({ name: 'presentation_ui', arguments: args }, options(onProgress));
  if (r.isError) {
    const sc = r.structuredContent || {};
    const text = (r.content || []).filter((c) => c.type === 'text').map((c) => c.text).join('\n');
    throw Object.assign(new Error(sc.message || text || 'Error'), { code: sc.code });
  }
  return r.structuredContent;
}

E.transport = {
  session: 'card',
  lang,
  embedded: true,
  ask(op, fields, onProgress) {
    if (op === 'forget') return Promise.resolve({ docs: [], current: null });
    return call(op, fields, onProgress);
  },
};

/** Open the deck in the right sidebar at a slide (an open sidebar scrolls to it). */
async function openAt(slideId) {
  try {
    const fields = slideId ? (documentCard ? { unitId: slideId } : { slideId }) : {};
    const result = await call('open-sidebar', { ...fields, taskSidebar: !ctx.cindy?.source });
    if (ctx.cindy?.source) {
      const opened = await app.callServerTool({
        name: 'cindy.ui.open',
        arguments: { viewId: 'slide-editor', input: result.target },
      }, options());
      if (opened.isError) throw new Error(opened.content?.find((item) => item.type === 'text')?.text || '');
    } else {
      startSidebarBridge();
    }
    P.setStatus('');
  } catch (error) {
    P.setStatus(T().sidebarFailed(error && error.message), true);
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
const strip = h('div', { class: 'doc-strip', hidden: true });
bar.after(strip);

const SIDEBAR_ICON = '<svg class="btn-ico" viewBox="0 0 24 24" aria-hidden="true"><rect x="3" y="4" width="18" height="16" rx="2.5"/><path d="M15 4v16"/></svg>';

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
  // The deck is re-read every few seconds; the bar is rebuilt only when what it shows changes,
  // so a click or keyboard focus on its button is never lost.
  const key = JSON.stringify([lang(), deck.name, deck.path, copy || '', facts]);
  if (key === barKey) return;
  barKey = key;
  const glyph = h('div', { class: 'eb-glyph', 'aria-hidden': 'true' });
  glyph.innerHTML = DECK_ICON;
  const openBtn = h('button', { type: 'button', class: 'primary small', onclick: () => openAt(P.currentSlide && P.currentSlide()) });
  openBtn.innerHTML = SIDEBAR_ICON;
  openBtn.append(document.createTextNode(t.sidebar));
  bar.replaceChildren(
    glyph,
    h('div', { class: 'eb-body' },
      h('div', { class: 'eb-name', title: deck.path, text: deck.name }),
      h('div', { class: 'eb-meta', title: copy || '', text: facts.join(' · ') })),
    h('div', { class: 'eb-actions' }, openBtn),
  );
}

function renderDocumentCard(t) {
  const file = documentCard;
  const key = JSON.stringify([lang(), file.docId, file.unitId]);
  if (barKey === key) return;
  barKey = key;
  const glyph = h('div', { class: `eb-glyph ${file.kind}`, 'aria-hidden': 'true' });
  glyph.innerHTML = file.kind === 'excel' ? EXCEL_ICON : WORD_ICON;
  const button = h('button', { type: 'button', class: 'primary small', onclick: () => openAt(file.unitId) });
  button.innerHTML = SIDEBAR_ICON;
  button.append(document.createTextNode(t.sidebar));
  bar.replaceChildren(glyph, h('div', { class: 'eb-body' },
    h('div', { class: 'eb-name', title: file.path, text: file.name }),
    h('div', { class: 'eb-meta', text: file.kind === 'word' ? 'Word' : 'Excel' })),
  h('div', { class: 'eb-actions' }, button));
  strip.replaceChildren(...(file.units || []).map((unit) => h('button', {
    type: 'button', class: 'small', text: unit.label, title: unit.label, onclick: () => openAt(unit.id),
  })));
  strip.hidden = !file.units?.length;
  document.body.classList.add('document-card');
}

function applyContext() {
  ctx = app.getHostContext() || {};
  if (ctx.theme) document.documentElement.style.colorScheme = ctx.theme;
  const vars = (ctx.styles && ctx.styles.variables) || {};
  for (const [key, value] of Object.entries(vars)) if (key.startsWith('--') && typeof value === 'string') document.documentElement.style.setProperty(key, value);
  renderBar();
  if (P && P.renderChrome) P.renderChrome();
  if (P && P.hooks && P.hooks.relayout) P.hooks.relayout();
  if (P && P.hooks && P.hooks.locale) P.loadLocale().then(() => { P.renderChrome(); P.hooks.locale(); });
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
app.onhostcontextchanged = applyContext;
let navTimer;
let bridgeTimer;
let bridgeRunning = false;
let bridgeRequested = false;
app.onteardown = async () => { lifetime.abort(); clearTimeout(navTimer); clearTimeout(bridgeTimer); return {}; };

function startSidebarBridge() {
  if ((!deck && !documentCard) || lifetime.signal.aborted) return;
  bridgeRequested = true;
  if (bridgeRunning) return;
  bridgeRunning = true;
  const poll = async () => {
    bridgeRequested = false;
    let active = false;
    try {
      active = (await call('editor-poll', {})).active;
    } catch { /* a closed or suspended card cannot authorize sidebar edits */ }
    if ((active || bridgeRequested) && !lifetime.signal.aborted) {
      bridgeTimer = setTimeout(poll, 1000);
      return;
    }
    bridgeRunning = false;
  };
  poll();
}

async function followNavigation(after = 0) {
  try {
    if (document.visibilityState === 'visible') {
      const target = await call('nav', { after });
      if (target.docId && !await P.hooks.leave()) { after = target.seq; return; }
      if (target.docId) {
        await P.openDoc(target.docId, undefined, true, target.slideId);
        if (target.requestId) await P.hooks.proposal(target);
      }
      after = target.seq;
    }
  } catch { /* the next poll can retry an interrupted call */ }
  finally {
    if (!lifetime.signal.aborted) navTimer = setTimeout(() => followNavigation(after), 1200);
  }
}

try {
  await app.connect();
  applyContext();
  sidebar = ctx.cindy?.source?.viewId === 'slide-editor';
  if (sidebar) {
    document.body.classList.remove('inline');
    bar.hidden = true;
    const target = await call('nav', { after: 0 });
    E.transport.initial = target;
    E.resolve();
    navTimer = setTimeout(() => followNavigation(target.seq), 1200);
  } else {
    const result = ctx.cindy?.context?.tool?.result;
    acceptDeck(result);
    const path = result?.structuredContent?.input || ctx.cindy?.context?.tool?.input?.input;
    if (!deck && !documentCard && typeof path === 'string') {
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
      if (documentCard) E.kind = 'document-card';
      E.resolve();
      if (!ctx.cindy?.source) startSidebarBridge();
    }
  }
} catch {
  barMessage(T().missing);
}
window.addEventListener('office-deck-changed', renderBar);
