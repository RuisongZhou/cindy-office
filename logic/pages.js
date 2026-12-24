// The pages that talk to the logic page: the task sidebar (BroadcastChannel), the Office page and
// slide card (MCP Apps, through presentation_ui) and the settings page. Part of main.js (see core.js).

// ---------------------------------------------- pages: task sidebar and settings page
// Both pages wake this logic page with /wake and resend each request until it is acknowledged.

const seenRequests = new Map(); // reqId -> time, so a page's resends are answered once

function servePage(pageChannel, handlers, needsSession) {
  const reply = (message) => pageChannel.postMessage(Object.assign({ to: 'page' }, message));
  pageChannel.onmessage = async (event) => {
    const m = event.data;
    if (!m || m.to !== 'brain' || typeof m.reqId !== 'string' || m.reqId.length > 80) return;
    if (needsSession && typeof m.session !== 'string') return;
    reply({ type: 'ack', reqId: m.reqId });
    if (seenRequests.has(m.reqId)) return;
    const now = Date.now();
    seenRequests.set(m.reqId, now);
    for (const [id, at] of seenRequests) if (now - at > 10 * 60 * 1000) seenRequests.delete(id);
    const handler = Object.hasOwn(handlers, m.op) && handlers[m.op];
    if (!handler) {
      reply({ type: 'result', reqId: m.reqId, ok: false, message: t('unknownRequest') });
      return;
    }
    try {
      reply({ type: 'result', reqId: m.reqId, ok: true, data: await handler(m) });
    } catch (error) {
      reply({ type: 'result', reqId: m.reqId, ok: false, code: error.code, message: (error && error.message) || t('requestFailed') });
    }
  };
}

// The task sidebar (ui/task.html) reaches these operations over BroadcastChannel.
const PAGE_OPS = {
  state: (m) => worker('office/preview-state', { sessionId: m.session }, m.reqId),
  // chunked: a slide too large for one reply comes back as { chunks } and the page fetches it
  // with image-chunk, then draws the SVG itself (no external browser).
  page: (m) => worker('office/preview-page', Object.assign({ sessionId: m.session, docId: m.docId, page: m.page, chunked: true },
    m.partnerSlide === true ? { partnerSlide: true } : {},
    m.refresh === true ? { refresh: true } : {}, m.remember === false ? { remember: false } : {}), m.reqId),
  check: (m) => worker('office/preview-check', { sessionId: m.session, docId: m.docId, revision: m.revision }, m.reqId),
  forget: (m) => worker('office/preview-forget', { sessionId: m.session, docId: m.docId }, m.reqId),
  'image-chunk': (m) => worker('office/image-chunk', { id: m.chunk, offset: m.offset, sessionId: m.session, docId: m.docId }, m.reqId),
};

// ------------------------------------------- Office page and slide card (MCP Apps pages)
// Both pages reach the plugin only through presentation_ui calls. Cindy adds the task's current
// session_context to every such call, so each operation knows which task it serves and whether
// that task may write files right now (plan mode or a read-only task may not).
//
// Navigation is retained so a newly mounted editor and an already open editor use the same target.
const navTargets = new Map(); // sessionId -> { seq, at, docId, slideId, requestId? }
// An open editor only follows a higher seq. Cindy stops this page after a few idle minutes while
// the editor stays open, so seq starts from the clock: it keeps rising across restarts.
let navSeq = 0;
function navigate(sessionId, target) {
  navSeq = Math.max(navSeq + 1, Date.now());
  const navigation = { seq: navSeq, at: Date.now(), ...target };
  navTargets.set(sessionId, navigation);
  void offerEditor(sessionId, navigation);
  return navigation;
}

// ------------------------------------------- "Edit" buttons above the input box and under the reply
// After the AI opens or changes a Word, Excel or PowerPoint file through this plugin, a short
// button above the input box ("Edit PPT") and a button at the end of that AI reply ("Edit
// deck.pptx") appear. Either opens the native editor view, which asks `nav` where to go and lands
// on that file and slide. Cindy shows these buttons in local desktop tasks only.
const EDIT_BUTTON = 'edit-office-file';
const TURN_BUTTON = 'edit-office-file-turn';
const MAX_OFFERS = 50;
const MAX_SEEN_FOOTERS = 512;
// Cindy keeps showing a button after it stopped this idle page, and the click starts the page
// again. What each button opens is therefore stored, or the click would only show the file list.
const OFFER_STORAGE_KEY = 'office-kit-editor-offers';
const editorOffers = new Map(readOffers()); // sessionId -> { target, name }

function readOffers() {
  try {
    const stored = JSON.parse(localStorage.getItem(OFFER_STORAGE_KEY));
    return stored.filter(([sessionId, offer]) => typeof sessionId === 'string' && typeof offer.name === 'string'
      && /^[0-9a-f]{32}$/.test(offer.target.docId));
  } catch { return []; } // nothing stored yet, or not readable
}
function storeOffers() {
  try { localStorage.setItem(OFFER_STORAGE_KEY, JSON.stringify([...editorOffers])); } catch { /* kept until the page stops */ }
}
// The reply a button belongs to is not named by Cindy. A reply's footer is first reported once
// the reply has finished, so the first new footer after an offer is the reply that made it.
const footerSeen = new Map(); // sessionId -> Set(clientId) of reply footers already reported
const turnButtons = new Map(); // sessionId -> { clientId, pending }
let footersPrimed = false;

async function offerEditor(sessionId, target) {
  if (!target || !target.docId) return;
  try {
    const all = await worker('office/preview-state', { sessionId }, `offer:${sessionId}`);
    const doc = (all.docs || []).find((item) => item.docId === target.docId);
    if (!doc || !doc.editable) return;
    editorOffers.delete(sessionId);
    editorOffers.set(sessionId, { target, name: doc.name });
    while (editorOffers.size > MAX_OFFERS) editorOffers.delete(editorOffers.keys().next().value);
    storeOffers();
    const slot = turnButtons.get(sessionId);
    turnButtons.set(sessionId, { clientId: slot && slot.clientId, pending: true });
    while (turnButtons.size > MAX_OFFERS) turnButtons.delete(turnButtons.keys().next().value);
    publishEditorOffer(sessionId);
    publishTurnButton(sessionId);
  } catch { /* the buttons are a convenience; the tool call itself already succeeded */ }
}

function fileKind(name) {
  const ext = String(name || '').toLowerCase().match(/\.(pptx|docx|xlsx)$/);
  return ext ? { pptx: 'PPT', docx: 'Word', xlsx: 'Excel' }[ext[1]] : 'Office';
}

/** `build` gives the button's state. A page that just started first waits for the interface language. */
function updateButton(id, build, target) {
  if (!cindy.ui || typeof cindy.ui.updateContribution !== 'function') return;
  localeReady.then(() => cindy.ui.updateContribution(id, build, target)).catch(() => {});
}

function publishEditorOffer(sessionId) {
  const offer = editorOffers.get(sessionId);
  if (offer) updateButton(EDIT_BUTTON, () => ({ title: t('editKind', fileKind(offer.name)), visible: true }), { sessionId });
}

function publishTurnButton(sessionId) {
  const offer = editorOffers.get(sessionId);
  const slot = turnButtons.get(sessionId);
  if (offer && slot && slot.clientId) {
    updateButton(TURN_BUTTON, () => ({ title: t('editInSidebar', offer.name), visible: true }), { sessionId, clientId: slot.clientId });
  }
}

function rememberFooters(consumers, assign) {
  const fresh = new Map(); // sessionId -> newest footer not reported before
  for (const consumer of consumers || []) {
    if (!consumer || consumer.id !== TURN_BUTTON || !consumer.sessionId || !consumer.clientId) continue;
    let seen = footerSeen.get(consumer.sessionId);
    if (!seen) {
      footerSeen.set(consumer.sessionId, seen = new Set());
      while (footerSeen.size > MAX_OFFERS) footerSeen.delete(footerSeen.keys().next().value);
    }
    if (seen.has(consumer.clientId)) continue;
    seen.add(consumer.clientId);
    if (seen.size > MAX_SEEN_FOOTERS) seen.delete(seen.values().next().value);
    if (assign) fresh.set(consumer.sessionId, consumer.clientId);
  }
  footersPrimed = true;
  for (const [sessionId, clientId] of fresh) {
    const slot = turnButtons.get(sessionId);
    if (!slot || !slot.pending) continue;
    // One reply button per task: it moves to the newest reply that worked on a file.
    if (slot.clientId && slot.clientId !== clientId) updateButton(TURN_BUTTON, () => ({ visible: false }), { sessionId, clientId: slot.clientId });
    turnButtons.set(sessionId, { clientId, pending: false });
  }
}

/** Cindy reports the input boxes and reply footers on screen whenever that set changes. */
function onUiConsumers(consumers) {
  rememberFooters(consumers, footersPrimed);
  for (const consumer of consumers || []) {
    if (!consumer || !consumer.sessionId) continue;
    if (consumer.id === EDIT_BUTTON) publishEditorOffer(consumer.sessionId);
    if (consumer.id === TURN_BUTTON && turnButtons.get(consumer.sessionId)?.clientId === consumer.clientId) {
      publishTurnButton(consumer.sessionId);
    }
  }
}

function republishEditorButtons() {
  for (const sessionId of editorOffers.keys()) { publishEditorOffer(sessionId); publishTurnButton(sessionId); }
}

/** A file the AI changed with document_edit or document_fill becomes the button's file. */
async function offerEditedFile(ctx, file, slide) {
  const sessionId = ctx && ctx.sessionId;
  const ext = String(file || '').toLowerCase().match(/\.(pptx|docx|xlsx)$/);
  if (!sessionId || !ext) return;
  try {
    if (ext[1] === 'pptx') {
      const d = await worker('deck/open', { input: file, ...(slide ? { slide } : {}), ctx, sessionId }, `offer:${sessionId}`);
      navigate(sessionId, { docId: d.docId, slideId: d.slideId });
    } else {
      const d = await worker('doc/open', { input: file, ctx, sessionId }, `offer:${sessionId}`);
      navigate(sessionId, { docId: d.docId, slideId: d.unitId, editor: d.kind });
    }
  } catch { /* not a file the editors can open; no button */ }
}
const NAV_FRESH_MS = 2 * 60 * 1000;
function documentWorker(method, m) {
  const fields = pick(m, ['docId', 'unitId', 'range', 'remember', 'baseVersion', 'undoId', 'edits',
    'instruction', 'targetId', 'requestId', 'action', 'delivery', 'offset', 'view', 'look', 'mediaId']);
  return worker(`doc/${method}`, { ...fields, sessionId: m.session, access: m.access }, m.reqId);
}

async function openEditorTarget(m) {
  const all = await worker('office/preview-state', { sessionId: m.session }, m.reqId);
  const record = all.docs.find((doc) => doc.docId === m.docId);
  if (!record?.editable) throw new ToolError('PREVIEW_EXPIRED', t('requestFailed'));
  if (record.editor) {
    const unit = await documentWorker('unit', { ...m, remember: true, view: true });
    return { docId: m.docId, slideId: unit.id, editor: record.editor };
  }
  const { lastSlideId } = await worker('deck/locate', { docId: m.docId, sessionId: m.session }, m.reqId);
  const slideId = m.slideId || lastSlideId;
  const slide = slideId && await worker('deck/slide', { sessionId: m.session, docId: m.docId, slideId, remember: true }, m.reqId);
  return { docId: m.docId, ...(slide ? { slideId: slide.slideId } : {}) };
}

/**
 * Open a file the user chose, so it may lie outside the working folder. how.opened: it opens in
 * the task's sidebar tab; how.anywhere: Cindy named the file, not a page.
 */
async function openPicked(m, how = {}) {
  const ext = typeof m.path === 'string' && m.path.length <= 4096 ? m.path.toLowerCase().match(/\.(pptx|docx|xlsx)$/) : null;
  if (!ext) throw new ToolError('INVALID_ARGS', t('unknownRequest'));
  const params = { ...how, input: m.path, ctx: m.access, sessionId: m.session, picked: true };
  if (ext[1] === 'pptx') {
    const d = await worker('deck/open', params, m.reqId);
    return { docId: d.docId, slideId: d.slideId };
  }
  const d = await worker('doc/open', params, m.reqId);
  return { docId: d.docId, slideId: d.unitId, editor: d.kind };
}

const UI_OPS = {
  // The card lists its own deck; the Office page lists the task's presentations, latest first.
  state: async (m) => {
    const all = await worker('office/preview-state', { sessionId: m.session }, m.reqId);
    const docs = (all.docs || []).filter((d) => (m.docId ? d.docId === m.docId : d.editable));
    return { docs, current: docs.length ? docs[0].docId : null };
  },
  page: PAGE_OPS.page,
  check: PAGE_OPS.check,
  // The task may enter or leave plan mode at any time: what the editor shows follows this call.
  'deck-state': async (m) => Object.assign(await stateWithProgress(m), { readOnly: m.access.readOnly !== false || m.access.local !== true }),
  'deck-slide': (m) => worker('deck/slide', { sessionId: m.session, docId: m.docId, slideId: m.slideId, remember: m.remember === true }, m.reqId),
  'deck-thumbs': (m) => worker('deck/thumbs', { sessionId: m.session, docId: m.docId, from: m.from, count: m.count, chunked: true }, m.reqId),
  'deck-proposal-preview': (m) => worker('deck/proposal-preview', { sessionId: m.session, docId: m.docId, requestId: m.requestId, chunked: true }, m.reqId),
  'image-chunk': PAGE_OPS['image-chunk'],
  // "Show in Finder" under the file name: the edited copy (or the original it will sit next to),
  // on the computer that has the file.
  'reveal-save': (m) => {
    if (m.access.local !== true) throw new ToolError('NOT_LOCAL', t('revealNotLocal'));
    return worker('office/reveal-save', { sessionId: m.session, docId: m.docId }, m.reqId);
  },
  'deck-export': (m) => worker('deck/export', { sessionId: m.session, baseVersion: m.baseVersion, docId: m.docId, offset: m.offset }, m.reqId),
  'deck-ask': (m) => askAi(m),
  'deck-cancel': (m) => cancelRequest(m),
  // Writes: the worker refuses unless this very call says the task can write files now.
  'deck-save': (m) => worker('deck/save', { sessionId: m.session, docId: m.docId, slideId: m.slideId, baseVersion: m.baseVersion, changes: m.changes, access: m.access }, m.reqId),
  'deck-undo': (m) => worker('deck/undo', { sessionId: m.session, undoId: m.undoId, docId: m.docId, access: m.access }, m.reqId),
  'deck-resolve': (m) => worker('deck/resolve', { sessionId: m.session, docId: m.docId, requestId: m.requestId, action: m.action === 'discard' ? 'discard' : 'apply', access: m.access }, m.reqId),
  'doc-state': async (m) => Object.assign(await stateWithProgress(m, 'doc'), {
    readOnly: m.access.readOnly !== false || m.access.local !== true,
  }),
  // The editor reads and saves page views, drawn with the document's own formatting.
  'doc-unit': (m) => documentWorker('unit', { ...m, view: true, look: true }),
  'doc-save': (m) => documentWorker('save', { ...m, view: true }),
  'doc-media': (m) => documentWorker('media', m),
  'doc-undo': (m) => documentWorker('undo', m),
  'doc-ask': (m) => askDocument(m),
  'doc-cancel': (m) => cancelRequest(m, 'doc'),
  'doc-resolve': (m) => documentWorker('resolve', m),
  'doc-export': (m) => documentWorker('export', m),
  'open-sidebar': async (m) => ({ target: navigate(m.session, await openEditorTarget(m)) }),
  // The editor's file picker: list the task folder's Office files, then open the one chosen.
  // Without a folder, the list opens in the task's working folder.
  reveal: (m) => worker('office/reveal', { ctx: m.access, path: m.path }, m.reqId),
  files: (m) => worker('office/list-dir', {
    ctx: m.access, dir: typeof m.path === 'string' ? m.path : '',
    ...(m.front !== undefined ? { front: m.front, seen: m.seen } : {}), // set by the global panel only
  }, m.reqId),
  'open-file': (m) => openPicked(m),
  // A card without Cindy's file-card entry (for example one sent through a plugin call) cannot
  // open the editor view. It opens the task's Office preview tab at the slide instead. Cindy opens
  // that tab only in the main window of the computer running the task.
  'open-preview-sidebar': async (m) => {
    const view = await worker('office/preview-page', { sessionId: m.session, docId: m.docId, page: m.page }, m.reqId);
    const opened = await cindy.taskView({ sessionId: m.session });
    if (!opened || !opened.ok) throw new ToolError('SIDEBAR_UNAVAILABLE', t('sidebarUnavailable', opened && opened.message));
    toPage({ type: 'show', session: m.session, docId: m.docId, page: view.page || m.page });
    return { opened: true, page: view.page || m.page };
  },
  nav: (m) => {
    const target = navTargets.get(m.session);
    if (target && Date.now() - target.at < NAV_FRESH_MS) return target;
    // Opened later from the button: the file it names, without an old request to show.
    const offer = editorOffers.get(m.session);
    if (!offer) return {};
    const { requestId, ...rest } = offer.target;
    void requestId;
    return rest;
  },
};
const UI_FIELDS = ['chunk', 'docId', 'slideId', 'remember', 'from', 'count', 'page', 'refresh', 'revision', 'baseVersion', 'undoId', 'changes', 'instruction', 'selection', 'replaces', 'requestId', 'action', 'offset', 'unitId', 'range', 'edits', 'targetId', 'path', 'mediaId'];
const UI_DOCLESS = new Set(['state', 'nav', 'files', 'open-file', 'reveal']);

servePage(channel, PAGE_OPS, true);

const remotePanel = new BroadcastChannel('office-kit-remote-ppt');
// The panel is not part of any task: it edits files of the user's home folder (opened by hand in
// its file list), and the files other computers share. When the user asks the AI about one of its
// files, the plugin creates a task for that file and hands the file to it (see panelTaskFor); the
// panel then follows the request there, and the user reviews the AI's proposal in the panel.
const PANEL_SESSION = 'office-panel';
const PANEL_OPS = new Set(['state', 'page', 'check', 'files', 'open-file', 'reveal', 'deck-state', 'deck-slide', 'deck-save', 'deck-undo',
  'doc-state', 'doc-unit', 'doc-save', 'doc-undo', 'doc-media', 'image-chunk', 'reveal-save',
  'deck-ask', 'deck-cancel', 'deck-resolve', 'deck-proposal-preview', 'doc-ask', 'doc-cancel', 'doc-resolve']);
const PANEL_ASK = new Set(['deck-ask', 'doc-ask']);

/** The panel can hand files to new tasks when Cindy lets this plugin create tasks and send to them. */
const panelCanAsk = () => Boolean(cindy.tasks && typeof cindy.tasks.create === 'function'
  && cindy.targets && typeof cindy.targets.send === 'function' && typeof cindy.targets.resolve === 'function');

async function taskAvailable(sessionId) {
  try {
    const target = await cindy.targets.resolve({ session: sessionId });
    return Boolean(target && target.kind === 'task');
  } catch { return false; }
}

const panelHandOffs = new Map(); // docId -> Promise of the task session, so two quick asks share one task
/** The task that handles AI requests about a panel file: the one it was handed to, or a new one. */
function panelTaskFor(docId) {
  if (panelHandOffs.has(docId)) return panelHandOffs.get(docId);
  const run = (async () => {
    const { owner, name, task } = await worker('office/panel-owner', { docId, panelSession: PANEL_SESSION });
    if (task && owner !== PANEL_SESSION && await taskAvailable(owner)) return owner;
    if (!panelCanAsk()) throw new ToolError('UNSUPPORTED', t('panelAskUnavailable'));
    let created;
    try {
      created = await cindy.tasks.create({ requestKey: `office-panel:${docId}:${token()}`, title: t('panelTaskTitle', name) });
    } catch (error) {
      throw new ToolError((error && error.code) || 'TASK_UNAVAILABLE', t('panelTaskFailed', (error && error.message) || ''));
    }
    if (!created || typeof created.taskId !== 'string') throw new ToolError('TASK_UNAVAILABLE', t('panelTaskFailed', ''));
    await worker('office/panel-adopt', { docId, from: owner, to: created.taskId, panelSession: PANEL_SESSION });
    return created.taskId;
  })();
  panelHandOffs.set(docId, run);
  run.finally(() => panelHandOffs.delete(docId)).catch(() => {});
  return run;
}

/**
 * The task in front in Cindy and its working folder on this computer, where the panel's file list
 * starts. Null without one, or when the task runs on another computer. Both come from Cindy, never
 * from the page.
 */
async function taskInFront() {
  try {
    const peek = await cindy.taskView({ peek: true });
    return peek && peek.ok && peek.sessionId ? await taskFolder(peek.sessionId) : null;
  } catch { return null; }
}

async function taskFolder(sessionId) {
  try {
    const target = await cindy.targets.resolve({ session: sessionId });
    // A task's detail is its working folder; a companion's is its description.
    if (target && target.kind === 'task' && target.detail) return { dir: target.detail, sessionId };
  } catch { /* not a task Cindy describes, such as a companion's or a team worker's */ }
  // Those are known once their AI has used an Office tool.
  const seen = syncContexts.get(sessionId);
  return seen && seen.local && seen.workdir ? { dir: seen.workdir, sessionId } : null;
}

async function panelOperation(args) {
  const op = typeof args.op === 'string' && PANEL_OPS.has(args.op) ? args.op : null;
  if (!op) throw new ToolError('INVALID_ARGS', t('unknownRequest'));
  if (args.docId !== undefined && (typeof args.docId !== 'string' || !/^[0-9a-f]{32}$/.test(args.docId))) {
    throw new ToolError('INVALID_ARGS', t('unknownRequest'));
  }
  // The editor in a task's sidebar tab names its task; the global panel has none.
  const task = args.task;
  if (task !== undefined && (typeof task !== 'string' || !/^[A-Za-z0-9-]{1,64}$/.test(task) || task === PANEL_SESSION)) {
    throw new ToolError('INVALID_ARGS', t('unknownRequest'));
  }
  const home = await worker('office/home', {});
  // The panel's own picker authorized editing a sibling copy. Adoption gives the AI task
  // access to the same record and proposals while the panel keeps its user-initiated editor.
  let session = task || PANEL_SESSION;
  if (task) {
    if (args.docId !== undefined) await worker('office/panel-owner', { docId: args.docId, panelSession: PANEL_SESSION, task });
  } else if (typeof args.docId === 'string') {
    session = PANEL_ASK.has(op) && !args.partnerDevice ? await panelTaskFor(args.docId)
      : (await worker('office/panel-owner', { docId: args.docId, panelSession: PANEL_SESSION })).owner;
  }
  const access = { sessionId: session, workdir: home.dir, local: true, readOnly: false };
  const m = { session, access, reqId: `panel:${token()}` };
  for (const key of UI_FIELDS) if (args[key] !== undefined) m[key] = args[key];
  if (op === 'files') {
    m.front = await (task ? taskFolder(task) : taskInFront());
    if (typeof args.seen === 'string') m.seen = args.seen.slice(0, 4096);
  }
  if (op === 'state') {
    const { docs } = await worker('office/panel-docs', { panelSession: PANEL_SESSION, ...(task ? { task } : {}) }, m.reqId);
    const editable = docs.filter((d) => d.editable).map(({ owner, ...doc }) => doc);
    return { docs: editable, current: editable.length ? editable[0].docId : null };
  }
  if (op === 'open-file' && task) return openPicked(m, { opened: true });
  if (args.partnerDevice && PANEL_ASK.has(op)) {
    ensure(!task);
    return selectForPartner(args.partnerDevice, op, m);
  }
  const data = await UI_OPS[op](m);
  if (op === 'open-file') {
    const merged = await worker('office/panel-merge', { docId: data.docId, panelSession: PANEL_SESSION }, m.reqId);
    if (merged.docId === data.docId) return data;
    return { ...data, docId: merged.docId, ...(merged.editor && merged.lastUnitId ? { slideId: merged.lastUnitId } : {}) };
  }
  // remote: the editors treat panel files like shared ones (no export, no task sidebar); panelAi
  // lets them ask the AI, which happens in the task the file is handed to.
  if (op === 'deck-state' || op === 'doc-state') return { ...data, remote: true, panelAi: panelCanAsk() };
  return data;
}
servePage(remotePanel, {
  remote: (message) => remotePptOperation(message.args || {}),
  local: (message) => panelOperation(message.args || {}),
}, false);

// ------------------------------------------- files opened from a conversation (fileOpener)
// The user picked this plugin in a file link's right-click menu, or opened the file with its
// default app while the plugin handles that type: Cindy sends both alike. The file opens in the
// editor, in the sidebar tab of the task in front, and belongs to that task, so the user can ask
// its AI about it. On `false` Cindy opens the default app, or says the plugin could not open it.
const OPEN_FILE_MARGIN_MS = 1000; // answer before Cindy gives up, or both would open the file

async function openForEditing(path, inTime) {
  const peek = await cindy.taskView({ peek: true });
  if (!peek || !peek.ok || !peek.sessionId) return false;
  const session = peek.sessionId;
  const home = await worker('office/home', {});
  const access = { sessionId: session, workdir: home.dir, local: true, readOnly: false };
  const { docId } = await openPicked({ session, access, path, reqId: `open:${token()}` }, { opened: true, anywhere: true });
  if (!inTime()) return false;
  const shown = await cindy.taskView({ sessionId: session });
  if (!shown || !shown.ok) return false;
  // A tab that is already open switches to the file; a new one finds it as the task's latest.
  toPage({ type: 'show', session, docId, edit: true });
  return true;
}

async function onOpenFile(msg) {
  const deadline = Number.isFinite(msg.deadline) ? msg.deadline : Date.now() + 15000;
  const left = Math.max(0, deadline - OPEN_FILE_MARGIN_MS - Date.now());
  let late = false;
  let timer;
  const timeout = new Promise((resolve) => { timer = setTimeout(() => { late = true; resolve(false); }, left); });
  // No path or error text in logs or replies: Cindy tells the user when this fails.
  const opened = openForEditing(msg.data && msg.data.path, () => !late).catch(() => false);
  const ok = await Promise.race([opened, timeout]);
  clearTimeout(timer);
  await cindy.send({ type: 'file-open-result', requestId: msg.requestId, ok });
}

/**
 * App-only tool behind the Office page and the slide card. The task comes from Cindy's
 * session_context of this call, never from the page; without it nothing is read or written.
 */
MODEL_TOOLS.presentation_ui = async function (msg, args, ctx) {
  requireString(args, 'op');
  if (args.op === 'delivery-sync') {
    localSource(ctx);
    return uiData(await syncPartnerCopy(ctx, args.docId));
  }
  const handler = Object.hasOwn(UI_OPS, args.op) && UI_OPS[args.op];
  if (!handler) throw new ToolError('INVALID_ARGS', t('unknownRequest'));
  if (!ctx || !ctx.sessionId) throw new ToolError('NO_SESSION', t('noSession'));
  if (args.docId !== undefined || !UI_DOCLESS.has(args.op)) {
    if (typeof args.docId !== 'string' || !/^[0-9a-f]{32}$/.test(args.docId)) throw new ToolError('INVALID_ARGS', t('unknownRequest'));
  }
  const m = { session: ctx.sessionId, access: ctx, reqId: `call:${msg.callId}` };
  for (const key of UI_FIELDS) if (args[key] !== undefined) m[key] = args[key];
  const data = await handler(m);
  return uiData(data);
};

// The settings page reads what is installed on this computer and lets the user pick an OfficeCLI
// they installed themselves (checked before it is used). Nothing is downloaded.
const settingsChannel = new BroadcastChannel('office-kit-settings');
servePage(settingsChannel, {
  engines: (m) => worker('office/status', { refresh: m.refresh === true }, m.reqId),
  'oc-candidates': (m) => worker('office/officecli-candidates', {}, m.reqId),
  'oc-choose': (m) => worker('office/officecli-choose', {
    path: typeof m.path === 'string' ? m.path.slice(0, 4096) : null,
    save: m.save !== false,
  }, m.reqId),
}, false);
