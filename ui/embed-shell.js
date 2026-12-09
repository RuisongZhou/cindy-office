// Slide card shell (MCP App). Inlined into ui/editor.html by scripts/build.cjs after task.js and
// the editors (ui/deck/, ui/doc/). It connects the standard App SDK, reads the deck from the
// card's tool result, and gives task.js a transport that turns every request into a
// presentation_ui call.
//
// The card only finds slides: it shows the deck as a sideways strip of small slides, and clicking
// one opens the deck in the task's right sidebar at that slide (an open sidebar scrolls there).
// Editing, requests to the AI and downloading all happen in the sidebar.
import { App } from '@modelcontextprotocol/ext-apps';

const E = window.OfficeEmbed;
const P = window.OfficePreview;
const TEXT = {
  en: {
    sidebar: 'Open in sidebar', opening: 'Opening Office…',
    slides: (n) => `${n} slide${n === 1 ? '' : 's'}`, edited: 'edited',
    waiting: 'Loading Office file…', missing: 'No Office file linked. Ask the AI to open it again.',
    sidebarFailed: 'Could not open Office. Try the Office button in the task title bar.',
    sidebarUnavailable: 'Open Office from the task title bar on the computer running the task.',
    sidebarTimeout: 'Cindy did not finish opening Office in time. Try again.',
    remoteEntry: 'Use the task’s Office button for local editing, or Remote PowerPoint for shared decks.',
    syncExpired: 'The Office connection expired. Share the PowerPoint again from the source task.',
  },
  zh: {
    sidebar: '在侧栏打开', opening: '正在打开 Office…',
    slides: (n) => `${n} 页`, edited: '已编辑',
    waiting: '正在载入…', missing: '未关联 Office 文件，请让 AI 重新打开。',
    sidebarFailed: '无法打开 Office，请尝试任务标题栏的 Office 按钮。',
    sidebarUnavailable: '请在运行任务的电脑上从任务标题栏打开 Office。',
    sidebarTimeout: 'Cindy 未能及时打开 Office，请重试。',
    remoteEntry: '本机编辑请用任务标题栏的 Office。跨机编辑请用「Office · PPT」。',
    syncExpired: 'Office 连接已过期，请在源任务重新共享 PPT。',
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
const remoteShares = new Map();
let previewQueue = Promise.resolve();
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

async function call(op, fields, onProgress, timeout) {
  if (remotePpt) {
    const { docId, remember, refresh, ...args } = fields;
    if (op === 'state') {
      const data = await tool('office_remote_ppt_ui', { op }, onProgress, timeout);
      remoteShares.clear();
      for (const doc of data.docs) remoteShares.set(doc.docId, doc.peer);
      return data;
    }
    const sourceDeviceId = remoteShares.get(docId);
    if (!sourceDeviceId) throw new Error(T().syncExpired);
    const request = () => tool('office_remote_ppt_ui', { ...args, op, sourceDeviceId, ticket: docId }, onProgress, timeout);
    if (op !== 'page') return request();
    const preview = previewQueue.then(() => {
      if (!remoteShares.has(docId)) throw new Error(T().syncExpired);
      return request();
    });
    previewQueue = preview.catch(() => {});
    return preview;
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
    return call(op, fields, onProgress);
  },
};

/** Open the Office editor on the viewing computer when the host can do so. */
async function openAt(slideId) {
  if (opening || !cardCanOpen) return;
  opening = true;
  barKey = '';
  renderBar();
  P.setStatus(T().opening);
  const fields = slideId ? (documentCard ? { unitId: slideId } : { slideId }) : {};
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
    P.setStatus('');
  } catch (error) {
    const detail = String(error?.message || '');
    const unavailable = !ctx.cindy?.source ||
      /MCP_APP_(?:OWNER_ONLY|FRAME_REQUIRED|SOURCE_UNAVAILABLE|ACTION_UNAVAILABLE)|unknown tool|tool not found/i.test(detail);
    P.setStatus(/timeout|timed out/i.test(detail) ? T().sidebarTimeout :
      unavailable ? T().sidebarUnavailable : T().sidebarFailed, true);
  } finally {
    opening = false;
    barKey = '';
    renderBar();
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
  const key = JSON.stringify([lang(), deck.name, deck.path, copy || '', facts, cardCanOpen, opening]);
  if (key === barKey) return;
  barKey = key;
  const glyph = h('div', { class: 'eb-glyph', 'aria-hidden': 'true' });
  glyph.innerHTML = DECK_ICON;
  const openBtn = h('button', { type: 'button', class: 'primary small', disabled: opening, onclick: () => openAt(P.currentSlide && P.currentSlide()) });
  openBtn.innerHTML = SIDEBAR_ICON;
  openBtn.append(document.createTextNode(t.sidebar));
  bar.replaceChildren(
    glyph,
    h('div', { class: 'eb-body' },
      h('div', { class: 'eb-name', title: deck.path, text: deck.name }),
      h('div', { class: 'eb-meta', title: copy || '', text: facts.join(' · ') }),
      !cardCanOpen && h('div', { class: 'eb-meta', text: t.remoteEntry })),
    cardCanOpen && h('div', { class: 'eb-actions' }, openBtn),
  );
}

function renderDocumentCard(t) {
  const file = documentCard;
  const key = JSON.stringify([lang(), file.docId, file.unitId, cardCanOpen, opening]);
  if (barKey === key) return;
  barKey = key;
  const glyph = h('div', { class: `eb-glyph ${file.kind}`, 'aria-hidden': 'true' });
  glyph.innerHTML = file.kind === 'excel' ? EXCEL_ICON : WORD_ICON;
  const button = h('button', { type: 'button', class: 'primary small', disabled: opening, onclick: () => openAt(file.unitId) });
  button.innerHTML = SIDEBAR_ICON;
  button.append(document.createTextNode(t.sidebar));
  bar.replaceChildren(glyph, h('div', { class: 'eb-body' },
    h('div', { class: 'eb-name', title: file.path, text: file.name }),
    h('div', { class: 'eb-meta', text: file.kind === 'word' ? 'Word' : 'Excel' }),
    !cardCanOpen && h('div', { class: 'eb-meta', text: t.sidebarUnavailable })),
  cardCanOpen && h('div', { class: 'eb-actions' }, button));
  strip.replaceChildren(...(cardCanOpen ? file.units || [] : []).map((unit) => h('button', {
    type: 'button', class: 'small', text: unit.label, title: unit.label, onclick: () => openAt(unit.id),
  })));
  strip.hidden = !cardCanOpen || !file.units?.length;
  document.body.classList.add('document-card');
}

function applyContext() {
  const previousLanguage = lang();
  ctx = app.getHostContext() || {};
  if (ctx.theme) document.documentElement.style.colorScheme = ctx.theme;
  const vars = (ctx.styles && ctx.styles.variables) || {};
  for (const [key, value] of Object.entries(vars)) if (key.startsWith('--') && typeof value === 'string') document.documentElement.style.setProperty(key, value);
  renderBar();
  if (P && P.renderChrome) P.renderChrome();
  if (P && P.hooks && P.hooks.relayout) P.hooks.relayout();
  if (previousLanguage !== lang() && P.hooks.locale) P.loadLocale().then(() => { P.renderChrome(); P.hooks.locale(); });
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
      if (!cardCanOpen || documentCard) {
        E.kind = 'summary-card';
        document.body.classList.add('document-card');
      }
      renderBar();
      E.resolve();
    }
  }
} catch {
  barMessage(T().missing);
}
window.addEventListener('office-deck-changed', renderBar);
