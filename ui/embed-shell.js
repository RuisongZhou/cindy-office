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
    slides: (n) => `${n} slide${n === 1 ? '' : 's'}`, copy: (p) => `editing ${p}`, original: 'changes go to a copy',
    waiting: 'Loading the presentation…', missing: 'This card has no presentation. Ask the AI to open the deck again.',
    sidebarFailed: (why) => `The sidebar could not be opened${why ? `: ${why}` : '.'}`,
  },
  zh: {
    sidebar: '在侧栏打开',
    slides: (n) => `${n} 页`, copy: (p) => `正在编辑 ${p}`, original: '修改会另存为副本',
    waiting: '正在载入演示文稿…', missing: '这张卡片没有关联的演示文稿，请让 AI 重新打开。',
    sidebarFailed: (why) => `没能打开右侧栏${why ? `：${why}` : '。'}`,
  },
};
const FIELDS = ['slideId', 'remember', 'from', 'count'];

const app = new App({ name: 'Office', version: '1.0.0' }, {}, { autoResize: true });
const lifetime = new AbortController();
let deck = null;
let ctx = {};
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
  const args = { op, docId: deck.docId };
  for (const key of FIELDS) if (fields && fields[key] !== undefined) args[key] = fields[key];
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
    await call('open-sidebar', slideId ? { slideId } : {});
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

function renderBar() {
  const t = T();
  if (!deck) { barMessage(t.waiting); return; }
  const editing = P && P.embedDeck && P.embedDeck();
  const facts = [t.slides((editing && editing.slides.length) || deck.slideCount)];
  const copy = (editing && editing.editing) || deck.editing;
  facts.push(copy ? t.copy(copy) : t.original);
  // The deck is re-read every few seconds; the bar is rebuilt only when what it shows changes,
  // so a click or keyboard focus on its button is never lost.
  const key = JSON.stringify([lang(), deck.name, deck.path, facts]);
  if (key === barKey) return;
  barKey = key;
  bar.replaceChildren(
    h('div', { class: 'eb-glyph', 'aria-hidden': 'true' }, h('span'), h('span'), h('span')),
    h('div', { class: 'eb-body' }, h('div', { class: 'eb-name', title: deck.path, text: deck.name }), h('div', { class: 'eb-meta', text: facts.join(' · ') })),
    h('div', { class: 'eb-actions' }, h('button', { type: 'button', class: 'primary', text: t.sidebar, onclick: () => openAt(P.currentSlide && P.currentSlide()) })),
  );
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

app.ontoolresult = (result) => {
  const d = result && result._meta && result._meta.officeDeck;
  if (d && /^[0-9a-f]{32}$/.test(String(d.docId))) { deck = d; resolveDeck(d); renderBar(); }
};
app.onhostcontextchanged = applyContext;
app.onteardown = async () => { lifetime.abort(); return {}; };

try {
  await app.connect();
  applyContext();
  const found = await Promise.race([deckReady, new Promise((resolve) => setTimeout(() => resolve(null), 15000))]);
  if (!found) barMessage(T().missing);
  else E.resolve();
} catch {
  barMessage(T().missing);
}
window.addEventListener('office-deck-changed', renderBar);
