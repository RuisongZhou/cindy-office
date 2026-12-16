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
