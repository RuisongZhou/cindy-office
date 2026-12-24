// Slide card shell (MCP App). Inlined into ui/editor.html by scripts/build.cjs after task.js and
// the editors (ui/deck/, ui/doc/). It connects the standard App SDK, reads the deck from the
// card's tool result, and gives task.js a transport that turns every request into a
// presentation_ui call.
//
// Standalone result cards edit in place. A slide-card still opens the task sidebar.
import { App } from '@modelcontextprotocol/ext-apps';

const E = window.OfficeEmbed;
const P = window.OfficePreview;
const TEXT = {
  en: {
    saving: 'Saving…', unknown: 'Save result unknown. Check the file before saving again.',
    downloadCancelled: 'Download cancelled.', downloadFailed: 'Download failed.',
    open: 'Open', opening: 'Opening…',
    slides: (n) => `${n} slide${n === 1 ? '' : 's'}`,
    sheets: (n) => `${n} sheet${n === 1 ? '' : 's'}`,
    sections: (n) => `${n} section${n === 1 ? '' : 's'}`,
    edited: 'edited',
    waiting: 'Loading…', missing: 'File unavailable.',
    openFailed: 'Could not open.',
    saved: (name) => `Saved to ${name}`, unsaved: 'Unsaved changes. Click to continue editing.',
    openTimeout: 'Opening timed out. Try again.',
    previewUnavailable: 'Preview unavailable.',
    syncExpired: 'Open the original conversation to check this document.',
    stripHidden: 'Hidden', stripFailed: 'Unavailable', stripBack: 'Previous slides', stripMore: 'Next slides',
    stripShow: (n) => `Show slide ${n}`,
    sidebarOpened: 'Requested the Office sidebar on the computer running this task.',
  },
  zh: {
    saving: '正在保存…', unknown: '保存结果未知，再次保存时将核对文件。',
    downloadCancelled: '已取消下载。', downloadFailed: '下载失败。',
    open: '打开', opening: '打开中…',
    slides: (n) => `${n} 页`,
    sheets: (n) => `${n} 个工作表`,
    sections: (n) => `${n} 组段落`,
    edited: '已编辑',
    waiting: '载入中…', missing: '未找到文件。',
    openFailed: '无法打开。',
    saved: (name) => `已保存到 ${name}`, unsaved: '有未保存的修改，点击继续编辑',
    openTimeout: '打开超时，请重试。',
    previewUnavailable: '预览不可用。',
    syncExpired: '请打开原对话检查文档。',
    stripHidden: '隐藏页', stripFailed: '不可用', stripBack: '上一批', stripMore: '下一批',
    stripShow: (n) => `查看第 ${n} 页`,
    sidebarOpened: '已向运行任务的电脑请求打开 Office 侧栏。',
  },
};
const app = new App({ name: 'Office', version: '1.0.0' }, {}, { autoResize: false });
const lifetime = new AbortController();
E.signal = lifetime.signal;
let deck = null;
let documentCard = null;
let ctx = {};
let sidebar = false;
let remotePpt = false;
let cardCanOpen = false;
let opening = false;
let connected = false;
let resultTimer;
let stopSizing;
const SAVE_TIMEOUT = 12000;

function sizeInline(on) {
  stopSizing?.();
  stopSizing = on ? app.setupSizeChangedNotifications?.() : null;
}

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
    throw Object.assign(new Error(message), { code: sc.code, refused: true });
  }
  return r.structuredContent;
}

const callRemote = window.createRemotePptTransport(
  (args, onProgress, timeout) => tool('office_remote_ppt_ui', args, onProgress, args.op === 'state' ? 20000 : timeout),
  () => new Error(T().syncExpired),
  () => P.doc?.docId,
);

async function call(op, fields, onProgress, timeout) {
  if (remotePpt) {
    if (op === 'shared') return callRemote('state', fields, onProgress, timeout);
    const data = await callRemote(op, fields, onProgress, timeout);
    return op === 'state' ? { ...data, docs: callRemote.openableFiles() } : data;
  }
  if (sidebar) {
    if (op === 'shared') return callRemote('state', {}, onProgress, timeout);
    if (callRemote.has(fields?.docId)) return callRemote(op, fields, onProgress, timeout);
    if (op === 'state') {
      const local = await tool('presentation_ui', { ...fields, op }, onProgress, timeout);
      return { ...local, docs: [...local.docs, ...callRemote.openableFiles()] };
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
    if (E.standalone && (op === 'doc-save' || op === 'deck-save')) {
      return timedCall(op, fields, true);
    }
    if (E.kind === 'card-preview') {
      if (!['state', 'page', 'check', 'image-chunk'].includes(op)) return Promise.reject(new Error(T().previewUnavailable));
      return call(op, { ...fields, remember: false }, onProgress, 30000).catch((error) => {
        if (lifetime.signal.aborted) throw error;
        throw Object.assign(new Error(T().previewUnavailable), { code: error.code });
      });
    }
    if (E.kind === 'card-editor' && ['state', 'doc-state', 'doc-unit', 'deck-state', 'deck-slide'].includes(op)) {
      return timedCall(op, fields, false);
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
  if (E.standalone) return requestEditor(locationId);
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
  if (sidebar || fullscreen) return;
  const t = T();
  if (documentCard) {
    renderDocumentCard(t);
    return;
  }
  if (!deck) { barMessage(t.waiting); return; }
  const editing = !E.standalone && P.embedDeck?.();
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

// Standalone cards have one display-mode owner. The SDK response and the host
// notification can arrive in either order. A notification consumes the request,
// so a late response can never undo an intervening exit.
let cardReady = false;
let fullscreen = false;
let pendingMode = null;
let lastLocation;
let transition = Promise.resolve();
let generation = 0;
let saving = null;
let failedDraft = null;
let savedName = '';

function updateCapability() {
  cardCanOpen = (ctx.availableDisplayModes || []).includes('fullscreen');
  document.body.classList.toggle('can-expand', cardCanOpen);
}

async function requestEditor(location) {
  if (fullscreen) return;
  const request = pendingMode = { location };
  opening = true;
  syncOpeningState();
  let timer;
  try {
    const result = await Promise.race([
      app.requestDisplayMode({ mode: 'fullscreen' }),
      new Promise((resolve) => { timer = setTimeout(resolve, 8000); }),
    ]);
    if (pendingMode === request && result?.mode === 'fullscreen') setCardMode(true);
  } catch { /* report refusal below, unless the host already changed mode */ }
  finally {
    clearTimeout(timer);
    if (pendingMode === request) {
      pendingMode = null;
      opening = false;
      syncOpeningState();
      P.setStatus(T().openFailed, true);
    }
  }
}

// SDK timeouts alone are insufficient for a disconnected transport. Never
// replay an ambiguous write. The editor checks the saved version on manual retry.
async function timedCall(op, fields, write) {
  let timer;
  try {
    return await Promise.race([
      call(op, fields, undefined, SAVE_TIMEOUT),
      new Promise((_, reject) => { timer = setTimeout(() => reject(new Error('Timeout')), SAVE_TIMEOUT); }),
    ]);
  } catch (error) {
    const lost = /timeout|timed out|disconnected|offline|connection (closed|lost)|network|ECONN|断线|超时/i;
    if (!write || error.refused || !lost.test([error.code, error.message].join(' '))) throw error;
    throw Object.assign(new Error(T().unknown), { code: 'SAVE_UNKNOWN' });
  } finally { clearTimeout(timer); }
}

// Receipts and previews belong to an editor turn. Only destructive UI
// changes also need to know if the user typed in the meantime.
let inputVersion = 0;
E.changed = () => { if (E.standalone) inputVersion++; };
E.guard = (body) => {
  const turn = generation;
  const input = inputVersion;
  return () => !E.standalone || (E.editing && turn === generation && (!body || input === inputVersion));
};

E.draftsRestored = () => { failedDraft = null; };
E.trackSave = (key, save, automatic) => {
  if (saving) return saving.key === key ? saving.promise : Promise.resolve(false);
  if (automatic && key === failedDraft) return Promise.resolve(false);
  savedName = '';
  failedDraft = key;
  const promise = save().then((ok) => {
    if (ok) failedDraft = null;
    return ok;
  }).finally(() => {
    saving = null;
    if (E.editing && P.els.status.textContent === T().saving) P.setStatus('');
  });
  saving = { key, promise };
  return promise;
};
E.saved = (path) => { savedName = path?.split(/[\\/]/).pop() || ''; };

function saveDraft() {
  if (saving) return saving.promise;
  return P.hooks.cardDraft?.()?.save({ automatic: true });
}

function saveOnBlur() {
  if (!E.editing || !P.hooks.active()) return;
  cancelPrompt();
  saveDraft()?.catch(() => {});
}

function cancelPrompt() {
  document.querySelector('#dialog:not(:has(.sbody)) [data-cancel]')?.click();
}

function continueEditing() {
  if (fullscreen) return;
  P.setStatus(T().unsaved, true);
  if (!cardCanOpen) return;
  const button = h('button', { type: 'button', class: 'continue-editing', text: T().unsaved, onclick: () => openAt() });
  P.els.status.replaceChildren(button);
}

function setCardMode(full) {
  if (full === fullscreen) return;
  const location = pendingMode?.location;
  pendingMode = null;
  opening = false;
  syncOpeningState();
  fullscreen = full;
  sizeInline(!full);
  const turn = ++generation;
  // Immediately hide the old surface, even while a previous save is finishing.
  const body = document.body;
  body.classList.toggle('inline', !full);
  body.classList.toggle('is-fullscreen', full);
  body.classList.toggle('document-card', !full && !!documentCard);
  body.classList.toggle('card-preview', !full && !!deck);
  body.classList.toggle('has-strip', !full && !!previewStrip);
  body.classList.toggle('deck', full && !!P.embedDeck());
  body.classList.toggle('switching', full);
  bar.hidden = full;
  strip.hidden = full || !strip.childElementCount;
  if (!full) {
    E.editing = false;
    cancelPrompt();
    renderBar();
    window.scrollTo(0, 0);
  } else P.setStatus(T().waiting);
  transition = transition.then(() => {
    if (lifetime.signal.aborted) return;
    if (full) {
      if (turn !== generation) return;
      enterEditor(location).catch((error) => {
        if (turn === generation) P.setStatus(error.message || T().openFailed, true);
      });
    } else if (E.kind === 'card-editor') {
      exitEditor(turn);
    }
  }).catch((error) => {
    body.classList.remove('switching');
    P.setStatus(error.message || T().openFailed, true);
  });
}

async function enterEditor(location) {
  E.kind = 'card-editor';
  E.editing = true;
  P.cancelPage();
  P.installEditors();
  P.setStatus('');
  const valid = E.guard();
  const retained = P.hooks.active() && (saving || P.hooks.cardDraft());
  if (!retained) P.hooks.close();
  document.body.classList.toggle('deck', !!P.embedDeck());
  document.body.classList.remove('switching');
  if (retained) {
    P.hooks.relayout();
    if (saving) P.setStatus(T().saving);
    P.hooks.resumeCard(saving ? undefined : location).catch((error) => {
      if (valid()) P.setStatus(error.message, true);
    });
    return;
  }
  P.clearDoc();
  P.setBusy(true, T().waiting);
  try {
    await P.refreshList();
    if (!valid()) return;
    const file = P.docs.find((d) => d.docId === (documentCard || deck).docId);
    if (!file?.editable) throw new Error(T().missing);
    if (E.editing) await P.hooks.open(file, {
      slideId: location || lastLocation || (documentCard && ('requestedUnitId' in documentCard ? documentCard.requestedUnitId : documentCard.unitId)) || deck?.slideId,
    });
  } finally { if (valid()) P.setBusy(false); }
}

function exitEditor(turn) {
  P.setBusy(false);
  lastLocation = P.hooks.cardLocation?.() || lastLocation;
  const pending = saveDraft();
  E.kind = deck ? 'card-preview' : 'summary-card';
  if (!pending) return finishExit(turn);
  P.setStatus(T().saving);
  // Write completion must not hold the mode queue. A later entry owns the
  // retained editor, so only this exact inline turn is allowed to close it.
  pending.then(() => finishExit(turn), () => finishExit(turn));
}

function finishExit(turn) {
  if (turn !== generation || lifetime.signal.aborted) return;
  if (P.hooks.cardDraft?.()) continueEditing();
  else {
    P.hooks.close();
    P.clearDoc();
    failedDraft = null;
    P.setStatus(savedName ? T().saved(savedName) : '');
    savedName = '';
    P.els.viewer.scrollTo(0, 0);
  }
  window.scrollTo(0, 0);
  refreshCard(turn).catch(() => {});
}

async function refreshCard(turn) {
  if (documentCard) {
    const state = await call('doc-state', {}, undefined, 10000);
    if (turn !== generation) return;
    documentCard.units = state.sections || state.units;
    documentCard.editing = state.editing;
    renderBar();
  } else {
    const page = await previewStrip?.reload();
    if (turn !== generation) return;
    previewStrip?.returned();
    if (!P.hooks.active()) await P.loadPage(deck.docId, page || P.doc?.page || 1, { refresh: true, keepStatus: true });
  }
}

function applyContext(modeChanged = false) {
  const previousLanguage = lang();
  const previousMode = ctx.displayMode;
  ctx = { ...app.getHostContext() };
  if (E.standalone) {
    E.local = !!ctx.cindy?.window;
    updateCapability();
    if (cardReady && (previousMode !== ctx.displayMode || modeChanged)) setCardMode(ctx.displayMode === 'fullscreen');
  } else {
    document.body.classList.toggle('is-fullscreen', ctx.displayMode === 'fullscreen');
    if (E.kind === 'card-preview') setPreviewSize();
  }
  if (ctx.theme) document.documentElement.style.colorScheme = ctx.theme;
  const vars = (ctx.styles && ctx.styles.variables) || {};
  for (const [key, value] of Object.entries(vars)) if (key.startsWith('--') && typeof value === 'string') document.documentElement.style.setProperty(key, value);
  renderBar();
  if (P && P.renderChrome) P.renderChrome();
  if (E.editing !== false) P.hooks.relayout?.();
  if (previousLanguage !== lang() && P.hooks.locale) P.loadLocale().then(() => {
    P.renderChrome();
    window.OfficeFileBrowser?.setup();
    if (E.editing !== false) P.hooks.locale();
  });
}

function setPreviewSize() {
  const wasInline = document.body.classList.contains('inline');
  document.body.classList.toggle('inline', ctx.displayMode !== 'fullscreen');
  if (!wasInline && ctx.displayMode !== 'fullscreen' && previewStrip) requestAnimationFrame(() => previewStrip.returned());
}

function acceptDeck(result) {
  if (cardReady || sidebar) return;
  const file = result?._meta?.officeDocument;
  if (file && ['word', 'excel'].includes(file.kind) && /^[0-9a-f]{32}$/.test(String(file.docId))) {
    documentCard = { ...file };
    initializeCard();
    return;
  }
  const d = result && result._meta && result._meta.officeDeck;
  if (d && /^[0-9a-f]{32}$/.test(String(d.docId))) { deck = { ...d }; initializeCard(); }
}

app.ontoolresult = acceptDeck;
let previewStrip = null;
let nativeEditor = false;
let acceptedInput;
let navigation = Promise.resolve();

/** Move the open editor to a file the AI or the host points at, also from the file list. */
function showTarget(target) {
  navigation = navigation.then(async () => {
    await P.start();
    if (lifetime.signal.aborted || !await P.hooks.leave()) return;
    window.OfficeFileBrowser?.close(); // it covers the editor
    await P.openDoc(target.docId, undefined, true, target.slideId);
    if (target.requestId) await P.hooks.proposal(target);
  }).catch((error) => P.setStatus(error.message, true));
}

app.onhostcontextchanged = (changes) => {
  applyContext(!changes || changes.displayMode !== undefined);
  const target = ctx.cindy?.input;
  if (!nativeEditor || !target?.docId || target.seq === acceptedInput) return;
  acceptedInput = target.seq;
  showTarget(target);
};
app.onteardown = async () => {
  clearTimeout(resultTimer);
  sizeInline(false);
  if (E.standalone) {
    saveOnBlur();
    if (saving) await Promise.race([saving.promise.catch(() => {}), new Promise(resolve => setTimeout(resolve, 800))]);
  }
  lifetime.abort();
  return {};
};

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
          showTarget(target);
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
      if (fullscreen || saving || E.kind === 'card-editor') return;
      const turn = generation;
      const preview = E.kind === 'card-preview';
      const file = documentCard || deck;
      const page = P.doc;
      if (!file || opening || P.busy || (preview && !E.standalone && !page?.revision)) return;
      const result = await call('check', { docId: file.docId, revision: preview ? page?.revision || revision : revision }, undefined, 8000);
      if (!canPoll() || turn !== generation || !result.exists || !result.changed) return;
      if (E.standalone) {
        await refreshCard(turn);
        revision = result.revision;
        return;
      }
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
  E.standalone = !viewId;
  cardCanOpen = viewId === 'slide-card';
  remotePpt = viewId === 'remote-ppt-editor';
  sidebar = viewId === 'slide-editor' || remotePpt;
  // The task sidebar fills its host. Signal first layout without measuring
  // max-content on later resizes, which resets the editor's scroll position.
  if (viewId === 'slide-editor') {
    const sendInitialSize = () => {
      if (!innerWidth || !innerHeight) return;
      window.removeEventListener('resize', sendInitialSize);
      app.sendSizeChanged({ width: innerWidth, height: innerHeight }).catch(() => {});
    };
    window.addEventListener('resize', sendInitialSize, { signal: lifetime.signal });
    sendInitialSize();
  } else sizeInline(true);
  if (E.standalone || viewId === 'slide-editor') {
    if (app.getHostCapabilities?.()?.downloadFile && typeof app.downloadFile === 'function') {
      E.download = async (name, blob, mimeType) => {
        const resource = { uri: 'file:///' + name, blob, mimeType };
        const receipt = await app.downloadFile({ contents: [{ type: 'resource', resource }] })
          .catch(() => { throw new Error(T().downloadFailed); });
        if (receipt?.isError === true) throw new Error(T().downloadCancelled);
        if (!receipt || typeof receipt !== 'object') throw new Error(T().downloadFailed);
        return true;
      };
    }
    E.hideExport = !E.download;
  }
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
    if (E.standalone) {
      E.editing = false;
      E.local = !!ctx.cindy?.window;
      window.addEventListener('blur', () => {
        // Native select popups can transiently blur an iframe.
        if (document.activeElement?.matches('select:open') || document.hasFocus()) return;
        saveOnBlur();
      }, { signal: lifetime.signal });
      document.addEventListener('visibilitychange', () => { if (document.hidden) saveOnBlur(); }, { signal: lifetime.signal });
      await P.loadLocale();
      updateCapability();
    }
    const result = ctx.cindy?.context?.tool?.result;
    acceptDeck(result);
    const path = result?.structuredContent?.input || ctx.cindy?.context?.tool?.input?.input;
    if (viewId === 'slide-card' && !deck && !documentCard && typeof path === 'string') {
      const state = await call('state', {});
      const doc = state.docs.find((item) => item.path === path);
      if (doc?.editor) {
        const data = await call('doc-state', { docId: doc.docId });
        documentCard = { ...doc, kind: doc.editor, units: data.units, unitId: data.lastUnitId, editing: data.editing };
      } else if (doc) {
        const data = await call('deck-state', { docId: doc.docId });
        deck = { ...doc, slideCount: data.slides.length, editing: data.editing };
      }
    }
    connected = true;
    initializeCard();
    if (!cardReady) resultTimer = setTimeout(() => barMessage(T().missing), 15000);
  }
} catch {
  barMessage(T().missing);
}
window.addEventListener('office-deck-changed', renderBar);

// Both initial context and ontoolresult reach this point. A late result
// remains valid even after the loading hint has timed out.
function initializeCard() {
  if (!connected || cardReady || (!documentCard && !deck)) return;
  cardReady = true;
  clearTimeout(resultTimer);
  if (deck && ctx.cindy?.source?.viewId !== 'slide-card') {
    E.kind = 'card-preview';
    document.body.classList.add('card-preview');
    if (!E.standalone) setPreviewSize();
    enablePreviewSwipe();
    startPreviewStrip().then((value) => { previewStrip = value; }).catch(() => {});
  } else if (documentCard) {
    E.kind = 'summary-card';
    document.body.classList.add('document-card');
  }
  renderBar();
  E.resolve();
  startCardPolling();
  if (!E.standalone) return;
  if (ctx.displayMode === 'fullscreen') setCardMode(true);
  else if (deck) {
    const turn = generation;
    P.refreshList().then((state) => {
      if (turn === generation) {
        const page = state.docs?.find((d) => d.docId === deck.docId)?.lastPage;
        P.loadPage(deck.docId, page, { keepStatus: true });
      }
    }).catch((error) => { if (turn === generation) P.setStatus(error.message, true); });
  }
}

function enablePreviewSwipe() {
  let start = null;
  P.els.viewer.addEventListener('touchstart', (e) => {
    if (E.kind !== 'card-preview' || e.touches.length !== 1) return;
    start = { x: e.touches[0].clientX, y: e.touches[0].clientY };
  }, { passive: true });
  P.els.viewer.addEventListener('touchend', (e) => {
    if (E.kind !== 'card-preview' || !start || !e.changedTouches.length) return;
    const dx = e.changedTouches[0].clientX - start.x;
    const dy = e.changedTouches[0].clientY - start.y;
    start = null;
    if (Math.abs(dx) < 40 || Math.abs(dx) < Math.abs(dy) * 1.4) return;
    if (dx < 0) P.els.next.click();
    else P.els.prev.click();
  }, { passive: true });
}

// ------------------------------------------------------------------ the preview card's slide strip
// Desktop cards target slides by ID, including hidden slides without a rendered
// page. Inline-only clients retain the preview sidebar fallback.
async function startPreviewStrip() {
  const data = await call('deck-state', { docId: deck.docId }, undefined, 15000);
  let slides = data.slides || [];
  if (!slides.length) return null;
  const smalls = new Map(); // slideId -> { version, src } | { version, failed }
  const wanted = new Set();
  let loading = false;
  let thumbnailGeneration = 0;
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
  document.body.classList.toggle('has-strip', !fullscreen);
  const shape = () => window.OfficeEditorKit.shapeStrip(stripEl, row);
  row.addEventListener('scroll', () => { if (!raf) raf = requestAnimationFrame(() => { raf = 0; shape(); }); }, { passive: true });
  new ResizeObserver(shape).observe(row);
  let observer = null;

  async function show(slide) {
    if (E.standalone && cardCanOpen) return openAt(slide.slideId);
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
    if (fullscreen) return;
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
      slot.classList.toggle('current', lastLocation && !sidebarPage ? meta.slideId === lastLocation : Boolean(currentPage && meta.page === currentPage));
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
    const requestedGeneration = thumbnailGeneration;
    const docId = deck.docId;
    let got = 0;
    loading = true;
    try {
      const out = await call('deck-thumbs', { docId, from: run[0].page, count: run.length }, undefined, 60000);
      for (const image of out.images || []) {
        if (requestedGeneration !== thumbnailGeneration || lifetime.signal.aborted) break;
        const at = byPage.get(image.page);
        if (!at) continue;
        let next = image;
        const src = await P.retryPreview(async () => {
          const current = next || (await call('deck-thumbs', { docId, from: image.page, count: 1 }, undefined, 60000)).images?.[0];
          next = null;
          return current ? cardImageSrc(current) : null;
        }).catch(() => null);
        if (requestedGeneration !== thumbnailGeneration || lifetime.signal.aborted) break;
        if (src) { smalls.set(at.slideId, { version: at.version, src }); got++; }
      }
    } catch { /* marked below */ } finally {
      loading = false;
    }
    if (lifetime.signal.aborted) return;
    if (!got && requestedGeneration === thumbnailGeneration) {
      for (const s of run) smalls.set(s.slideId, { version: s.version, failed: true });
    }
    render();
  }

  render();
  return {
    /** Back in the chat after the expanded view: mark and centre the slide shown last. */
    returned() {
      sidebarPage = 0;
      render();
      const slot = row.querySelector('.sslot.current');
      if (slot && row.clientWidth) row.scrollLeft = slot.offsetLeft + slot.offsetWidth / 2 - row.clientWidth / 2;
      shape();
    },
    /** The file changed: re-read the slide list; slides whose version changed get new pictures. */
    async reload(turn = generation) {
      const next = await call('deck-state', { docId: deck.docId }, undefined, 15000);
      if (turn !== generation) return;
      thumbnailGeneration++;
      slides = next.slides || slides;
      deck.slideCount = slides.length;
      deck.editing = next.editing;
      renderBar();
      data.size = next.size || data.size;
      render();
      return slides.find((slide) => slide.slideId === lastLocation)?.page;
    },
  };
}
