// Sidebar requests for the AI: the message added to the task's conversation, and where a
// waiting request is (queued, being worked on, waiting for the user). Part of main.js (see core.js).

async function askDocument(m) {
  const created = await documentWorker('request', m);
  const { request, name, label } = created;
  const where = [name, label, request.range, request.targetId].filter(Boolean).join(' · ');
  const text = t('askDocVisible', where, request.instruction);
  const brief = t('askDocBrief', request.requestId);
  const context = [brief, request.targetId && t('askDocSelected', request.targetId)].filter(Boolean).join('\n');
  const sent = await deliverRequest(m.session, { text, brief, context }, `office-kit:${request.requestId}`, m.expectedTarget);
  const delivery = sent.ok ? sent.delivery : sent.uncertain ? 'uncertain' : 'manual';
  await documentWorker('request-mark', { ...m, requestId: request.requestId, delivery }).catch(() => {});
  return {
    request: { ...request, delivery }, sent: sent.ok,
    ...(sent.ok || sent.uncertain ? {} : { fallback: { reason: sent.message, code: sent.code, text: `${text}\n\n${brief}` } }),
  };
}

/**
 * The request as a message: a short visible line, the full details for the AI (sent as hidden
 * context where the host supports it) and a brief version for when everything must be visible
 * (the card, older hosts, a copied fallback): it points the AI to presentation_read_slide.
 */
function requestMessage(created) {
  const { request, slide, deck } = created;
  const clip = (text, n) => (text.length > n ? `${text.slice(0, n)}…` : text);
  let selected = '';
  if (request.selection) {
    const shape = request.selection.shapeId ? slide.shapes.find((s) => s.id === request.selection.shapeId) : null;
    if (request.selection.text) selected = t('askText', clip(request.selection.text, 80));
    else if (shape) selected = t('askBox', shape.name || shape.id, clip(shape.paragraphs.map((p) => p.text).join(' / '), 40));
  }
  const text = t('askVisible', deck.name, slide.number, request.instruction) + (selected ? t('askSelected', selected) : '');
  const lines = [t('askContextHead'), `request_id: ${request.requestId}`];
  const copy = deck.editing || deck.name.replace(/\.pptx$/i, '.edited.pptx');
  lines.push(t('askFile', deck.path, copy));
  lines.push(t('askTarget', slide.number, slide.slideId, slide.version));
  if (request.selection) {
    const shape = request.selection.shapeId ? slide.shapes.find((s) => s.id === request.selection.shapeId) : null;
    const parts = [];
    if (shape) parts.push(`shape_id ${shape.id}${shape.name ? ` (${shape.name})` : ''}`);
    if (request.selection.text) parts.push(`“${clip(request.selection.text, 1500)}”`);
    if (parts.length) lines.push(t('askSelection', parts.join(' · ')));
    if (shape && !request.selection.text) lines.push(t('askElement'));
  }
  if (created.previous && created.previous.length) {
    lines.push(t('askPrevious'));
    created.previous.forEach((p, i) => {
      lines.push(`  ${i + 1}. ${clip(p.instruction || '', 500)}`);
      for (const c of p.proposal || []) lines.push(t('askPreviousProposal', c.shapeId, clip(JSON.stringify(c.after), 600)));
    });
  }
  lines.push(t('askShapes'));
  let budget = 24000;
  for (const s of slide.shapes) {
    lines.push(t('askShapeLine', s.id, s.role, s.name, s.editable));
    s.paragraphs.forEach((p, i) => {
      const line = `    ${i + 1}. ${JSON.stringify(p.text)}`;
      if (budget > 0) lines.push(budget > line.length ? line : `${line.slice(0, budget)}…`);
      budget -= line.length;
    });
  }
  if (slide.unsupported.length) {
    const counts = {};
    for (const u of slide.unsupported) counts[u.kind] = (counts[u.kind] || 0) + 1;
    const kinds = TEXT[lang].kinds || TEXT.en.kinds;
    lines.push(t('askUnsupported', Object.entries(counts).map(([k, n]) => `${kinds[k] || k} × ${n}`).join(', ')));
  }
  lines.push(t('askHow', request.requestId));
  const elementShape = request.selection && request.selection.shapeId && !request.selection.text ? request.selection.shapeId : null;
  const brief = [t('briefHead', request.requestId), t('briefRead', slide.number, elementShape)];
  if (created.previous && created.previous.length) brief.push(t('briefFollow'));
  brief.push(t('briefHow'));
  return { text, context: lines.join('\n'), brief: brief.join('\n') };
}

/** Add the request to the task's own conversation (the same task, or the companion's main chat). */
async function deliverRequest(sessionId, message, requestKey, expected) {
  if (!cindy.targets || typeof cindy.targets.send !== 'function') return { ok: false, code: 'UNSUPPORTED', message: t('sendUnavailable') };
  try {
    const target = await cindy.targets.resolve({ session: sessionId });
    if (expected && (target.kind !== expected.kind || target.id !== expected.id)) throw syncError('TARGET_UNAVAILABLE', 'sendUnavailable');
    let useContext = false;
    try {
      const caps = await cindy.tasks.capabilities();
      useContext = Boolean(caps && caps.messageContext === true);
    } catch { /* older host: put everything in the text */ }
    const res = await cindy.targets.send(Object.assign({
      target: { kind: target.kind, id: target.id }, requestKey, delivery: 'queue',
    }, useContext ? { text: message.text, context: message.context } : { text: `${message.text}\n\n${message.brief}` }));
    if (res?.taskId && res.taskId !== sessionId) return { ok: false, code: 'TARGET_CHANGED', uncertain: true };
    return { ok: true, delivery: (res && res.delivery) || 'queue', target: target.kind };
  } catch (error) {
    if (error?.code === 'DELIVERY_UNCERTAIN') return { ok: false, code: error.code, uncertain: true };
    return { ok: false, code: (error && error.code) || 'SEND_FAILED', message: (error && error.message) || t('sendUnavailable') };
  }
}

async function createSlideRequest(m) {
  return worker('deck/request', {
    sessionId: m.session, docId: m.docId, slideId: m.slideId, baseVersion: m.baseVersion,
    instruction: m.instruction, selection: m.selection, replaces: m.replaces,
  }, m.reqId);
}

async function askAi(m) {
  const created = await createSlideRequest(m);
  const message = requestMessage(created);
  const sent = await deliverRequest(m.session, message, `office-kit:${created.request.requestId}`, m.expectedTarget);
  await worker('deck/request-mark', {
    sessionId: m.session, docId: m.docId, requestId: created.request.requestId, delivery: sent.ok ? sent.delivery : sent.uncertain ? 'uncertain' : 'manual',
  }, m.reqId).catch(() => {});
  return {
    request: Object.assign({}, created.request, { delivery: sent.ok ? sent.delivery : sent.uncertain ? 'uncertain' : 'manual' }),
    sent: sent.ok,
    ...(sent.ok || sent.uncertain ? {} : { fallback: { reason: sent.message, code: sent.code, text: `${message.text}\n\n${message.brief}` } }),
  };
}

// ------------------------------------------------------------ request progress
// While a request waits for the AI, the editor says where it is: still queued behind earlier
// work, being worked on, waiting for the user in the conversation, or finished without a
// proposal. Two sources: the receipt of the plugin's own message (targets.get: delivered,
// withdrawn, or the outcome of the turn that handled it), and the task's turn and approval
// timing events (subscribe topics "turn" and "activity": timing only, no content).

const taskActivity = new Map(); // sessionId -> { running, startedAt, approvals:Set, questions:Set }
const TASK_EVENTS = new Set(['did-turn-start', 'did-turn-end', 'did-approval-start', 'did-approval-end', 'did-user-input-start', 'did-user-input-end']);

function onTaskEvent(msg) {
  if (msg.dropped) taskActivity.clear(); // events were missed: forget what we thought we knew
  const d = msg.data || {};
  if (typeof d.sessionId !== 'string') return;
  let a = taskActivity.get(d.sessionId);
  if (!a) { a = { running: null, startedAt: 0, approvals: new Set(), questions: new Set() }; taskActivity.set(d.sessionId, a); }
  const at = typeof msg.ts === 'number' ? msg.ts : (Date.parse(msg.ts) || Date.now());
  if (msg.name === 'did-turn-start') { a.running = true; a.startedAt = at; }
  else if (msg.name === 'did-turn-end') a.running = false;
  else if (msg.name === 'did-approval-start') a.approvals.add(d.requestId);
  else if (msg.name === 'did-approval-end') a.approvals.delete(d.requestId);
  else if (msg.name === 'did-user-input-start') a.questions.add(d.requestId);
  else if (msg.name === 'did-user-input-end') a.questions.delete(d.requestId);
}

/**
 * Where a waiting request is: { phase, since?, outcome? }. Phases: sending, sent (no more is
 * known), queued, working, approval, question (the AI waits for the user), ended (the turn
 * that handled it is over and nothing came back), withdrawn, manual (copied for pasting).
 */
async function requestProgress(sessionId, r) {
  if (r.status !== 'waiting') return null;
  if (r.delivery === 'manual') return { phase: 'manual' };
  let receipt = null;
  if (cindy.targets && typeof cindy.targets.get === 'function') {
    try { receipt = await cindy.targets.get({ requestKey: `office-kit:${r.requestId}` }); } catch { receipt = null; }
  }
  if (r.delivery === 'uncertain' && (!receipt?.found || receipt.status === 'pending' || receipt.taskId && receipt.taskId !== sessionId)) return { phase: 'uncertain' };
  const sentAt = r.createdAt || 0;
  if (receipt && receipt.found) {
    if (receipt.status === 'cancelled') return { phase: 'withdrawn' };
    if (receipt.result) return { phase: 'ended', outcome: receipt.result.outcome || 'completed' };
    if (receipt.status === 'pending') return { phase: 'sending', since: sentAt };
  }
  const a = taskActivity.get(sessionId);
  if (a && a.approvals.size) return { phase: 'approval' };
  if (a && a.questions.size) return { phase: 'question' };
  if (r.seenAt) return { phase: 'working', since: r.seenAt, read: true };
  if (a && a.running === true) return a.startedAt >= sentAt ? { phase: 'working', since: a.startedAt } : { phase: 'queued', since: sentAt };
  if (a && a.running === false && receipt && receipt.found) return { phase: 'queued', since: sentAt };
  return { phase: 'sent', since: sentAt };
}

async function stateWithProgress(m, type = 'deck') {
  // Word and Excel editors show page views, which may span several of the AI's sections.
  const state = await worker(`${type}/state`, { sessionId: m.session, docId: m.docId, access: m.access, ...(type === 'doc' ? { view: true } : {}) }, m.reqId);
  await Promise.all((state.requests || []).map(async (r) => {
    const progress = await requestProgress(m.session, r);
    if (progress) r.progress = progress;
  }));
  return state;
}

async function cancelRequest(m, type = 'deck') {
  const out = await worker(`${type}/request-mark`, { sessionId: m.session, docId: m.docId, requestId: m.requestId, cancel: true }, m.reqId);
  if (cindy.targets && typeof cindy.targets.cancel === 'function') {
    await cindy.targets.cancel({ requestKey: `office-kit:${m.requestId}` }).catch(() => {});
  }
  return out;
}
