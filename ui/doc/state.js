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
