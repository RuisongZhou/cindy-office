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
  page: (m) => worker('office/preview-page', Object.assign({ sessionId: m.session, docId: m.docId, page: m.page },
    m.refresh === true ? { refresh: true } : {}), m.reqId),
  check: (m) => worker('office/preview-check', { sessionId: m.session, docId: m.docId }, m.reqId),
  forget: (m) => worker('office/preview-forget', { sessionId: m.session, docId: m.docId }, m.reqId),
};

// ------------------------------------------- Office page and slide card (MCP Apps pages)
// Both pages reach the plugin only through presentation_ui calls. Cindy adds the task's current
// session_context to every such call, so each operation knows which task it serves and whether
// that task may write files right now (plan mode or a read-only task may not).
//
// Navigation is retained so a newly mounted editor and an already open editor use the same target.
const navTargets = new Map(); // sessionId -> { seq, at, docId, slideId, requestId? }
let navSeq = 0;
function navigate(sessionId, target) {
  const navigation = { seq: ++navSeq, at: Date.now(), ...target };
  navTargets.set(sessionId, navigation);
  return navigation;
}
const NAV_FRESH_MS = 2 * 60 * 1000;
function documentWorker(method, m) {
  const fields = pick(m, ['docId', 'unitId', 'range', 'remember', 'baseVersion', 'edits',
    'instruction', 'targetId', 'requestId', 'action', 'delivery', 'offset']);
  return worker(`doc/${method}`, { ...fields, sessionId: m.session, access: m.access }, m.reqId);
}

async function openEditorTarget(m) {
  const all = await worker('office/preview-state', { sessionId: m.session }, m.reqId);
  const record = all.docs.find((doc) => doc.docId === m.docId);
  if (!record?.editable) throw new ToolError('PREVIEW_EXPIRED', t('requestFailed'));
  if (record.editor) {
    const unit = await documentWorker('unit', { ...m, remember: true });
    return { docId: m.docId, slideId: unit.id, editor: record.editor };
  }
  const { lastSlideId } = await worker('deck/locate', { docId: m.docId }, m.reqId);
  const slideId = m.slideId || lastSlideId;
  const slide = slideId && await worker('deck/slide', { sessionId: m.session, docId: m.docId, slideId, remember: true }, m.reqId);
  return { docId: m.docId, ...(slide ? { slideId: slide.slideId } : {}) };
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
  'deck-thumbs': (m) => worker('deck/thumbs', { sessionId: m.session, docId: m.docId, from: m.from, count: m.count }, m.reqId),
  'deck-proposal-preview': (m) => worker('deck/proposal-preview', { sessionId: m.session, docId: m.docId, requestId: m.requestId }, m.reqId),
  'deck-export': (m) => worker('deck/export', { sessionId: m.session, docId: m.docId, offset: m.offset }, m.reqId),
  'deck-ask': (m) => askAi(m),
  'deck-cancel': (m) => cancelRequest(m),
  // Writes: the worker refuses unless this very call says the task can write files now.
  'deck-save': (m) => worker('deck/save', { sessionId: m.session, docId: m.docId, slideId: m.slideId, baseVersion: m.baseVersion, changes: m.changes, access: m.access }, m.reqId),
  'deck-undo': (m) => worker('deck/undo', { sessionId: m.session, docId: m.docId, access: m.access }, m.reqId),
  'deck-resolve': (m) => worker('deck/resolve', { sessionId: m.session, docId: m.docId, requestId: m.requestId, action: m.action === 'discard' ? 'discard' : 'apply', access: m.access }, m.reqId),
  'doc-state': async (m) => Object.assign(await stateWithProgress(m, 'doc'), {
    readOnly: m.access.readOnly !== false || m.access.local !== true,
  }),
  'doc-unit': (m) => documentWorker('unit', m),
  'doc-save': (m) => documentWorker('save', m),
  'doc-undo': (m) => documentWorker('undo', m),
  'doc-ask': (m) => askDocument(m),
  'doc-cancel': (m) => cancelRequest(m, 'doc'),
  'doc-resolve': (m) => documentWorker('resolve', m),
  'doc-export': (m) => documentWorker('export', m),
  'open-sidebar': async (m) => ({ target: navigate(m.session, await openEditorTarget(m)) }),
  nav: (m) => {
    const target = navTargets.get(m.session);
    return target && Date.now() - target.at < NAV_FRESH_MS ? target : {};
  },
};
const UI_FIELDS = ['docId', 'slideId', 'remember', 'from', 'count', 'page', 'refresh', 'baseVersion', 'changes', 'instruction', 'selection', 'replaces', 'requestId', 'action', 'offset', 'unitId', 'range', 'edits', 'targetId'];
const UI_DOCLESS = new Set(['state', 'nav']);

servePage(channel, PAGE_OPS, true);

/**
 * App-only tool behind the Office page and the slide card. The task comes from Cindy's
 * session_context of this call, never from the page; without it nothing is read or written.
 */
MODEL_TOOLS.presentation_ui = async function (msg, args, ctx) {
  requireString(args, 'op');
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

// The settings page only reads what is installed on this computer; nothing is downloaded.
const settingsChannel = new BroadcastChannel('office-kit-settings');
servePage(settingsChannel, {
  engines: (m) => worker('office/status', { refresh: m.refresh === true }, m.reqId),
}, false);
