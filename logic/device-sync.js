// Office collaboration. Only the receiving host can identify the authenticated peer.
// A delivery references a document, never a filesystem path or a durable write permission.
const SYNC_PROTOCOL = 'office-edit/2';
const SYNC_DEVICE = /^[a-f0-9]{64}$/;
const SYNC_ID = /^[a-f0-9]{8}-(?:[a-f0-9]{4}-){3}[a-f0-9]{12}$/;
const SYNC_MAX_BYTES = 48 * 1024;
const OFFER_MS = 120000;
const syncContexts = new Map();
const recoveredDrafts = new WeakSet();
const invitations = new Map();
const incoming = new Map();
const selections = new Map();

// /kv is scoped to the installed instance and survives a change of WebView origin.
// Keep only a random file identifier there. Document data can exceed its 64 KiB limit.
const office = { protocol: SYNC_PROTOCOL, deliveries: {}, routes: {}, receipts: {}, inbox: {}, hidden: {} };
let officeStore, loadingOffice;
let officeWrites = Promise.resolve();
async function loadOffice() {
  const response = await fetch('/kv');
  if (!response.ok) throw new Error();
  const settings = await response.json();
  officeStore = settings.officeCollaboration;
  if (!officeStore) return;
  if (!SYNC_ID.test(officeStore)) throw new Error();
  let text = '';
  for (;;) {
    const part = await worker('office/collaboration-store', { store: officeStore, op: 'read', offset: text.length });
    if (part.empty) return;
    text += part.chunk;
    if (part.end) break;
  }
  const state = JSON.parse(text);
  if (state.protocol !== SYNC_PROTOCOL) throw new Error();
  Object.assign(office, state);
  for (const entry of Object.values(office.inbox)) if (entry.draft) recoveredDrafts.add(entry.draft);
}
function officeReady() {
  return loadingOffice ||= loadOffice().catch(() => {
    loadingOffice = null;
    throw new ToolError('STORAGE_FAILED', t('syncStorage'));
  });
}
// Snapshot just the changed entries. Failed keys are retried with their latest value.
const failedKeys = new Map();
function persistOffice(...keys) {
  const snapshot = ([table,key]) => [table, key, office[table][key] ?? null];
  const frozen = JSON.stringify(keys.map(snapshot));
  const write = officeWrites.then(async () => {
    const pending = new Map(failedKeys);
    for (const pair of keys) pending.delete(pair.join(':'));
    const text = pending.size ? JSON.stringify([...pending.values()].map(snapshot).concat(JSON.parse(frozen))) : frozen;
    if (!officeStore) {
      const response = await fetch('/kv');
      if (!response.ok) throw new Error();
      const settings = await response.json();
      const id = crypto.randomUUID();
      const saved = await fetch('/kv', { method: 'PUT', body: JSON.stringify({ ...settings, officeCollaboration: id }) });
      if (!saved.ok) throw new Error();
      officeStore = id;
    }
    const size = 100000;
    for (let offset = 0; offset < text.length; offset += size) {
      await worker('office/collaboration-store', { store: officeStore, op: 'write', offset,
        chunk: text.slice(offset, offset + size), end: offset + size >= text.length });
    }
    failedKeys.clear();
  });
  officeWrites = write.catch(() => {
    for (const pair of keys) failedKeys.set(pair.join(':'), pair);
  });
  return write.catch(() => { throw new ToolError('STORAGE_FAILED', t('syncStorage')); });
}
const syncError = (code, key = 'syncInvalidPacket') => new ToolError(code, t(key));
function ensure(test, code = 'INVALID_SYNC_PACKET', key) {
  if (!test) throw syncError(code, key);
}
function observeSyncContext(ctx) {
  if (!ctx?.sessionId) return;
  syncContexts.delete(ctx.sessionId);
  syncContexts.set(ctx.sessionId, ctx);
  if (syncContexts.size > 256) syncContexts.delete(syncContexts.keys().next().value);
}
function localSource(ctx) {
  ensure(ctx?.sessionId && ctx.local && ctx.workdir && !ctx.archived, 'NO_LOCAL_TASK', 'syncNeedsLocalTask');
  return ctx.sessionId;
}
function cleanTransient(map) {
  for (const [key, item] of map) if (item.until <= Date.now()) map.delete(key);
}
function offer(map, id, data) {
  cleanTransient(map);
  ensure(map.size < 64, 'SYNC_LIMIT', 'syncTooManyGrants');
  map.set(id, { ...data, until: Date.now() + OFFER_MS });
}
function getOffer(map, id, peer) {
  cleanTransient(map);
  const found = map.get(id);
  ensure(found && (!peer || found.peer === peer), 'SYNC_UNAVAILABLE', 'syncGrantUnavailable');
  return found;
}
async function officePeers() {
  const [status, listing] = await Promise.all([cindy.deviceSync({ op: 'status' }), cindy.host.call('cindy_helper', 'host_devices', {})]);
  ensure(status?.ok && status.online !== false, 'SYNC_OFFLINE', 'syncOffline');
  let directory;
  try { directory = JSON.parse(listing.content.find(x => x.type === 'text').text); } catch { /* fail closed */ }
  ensure(directory?.crossDeviceAvailable && !directory.partial && !directory.stale && Array.isArray(directory.devices), 'SYNC_DIRECTORY', 'syncInboxUnavailable');
  const allowed = new Set(directory.devices.filter(d => d.available && d.online && !d.local).map(d => d.deviceId));
  return status.peers.filter(p => SYNC_DEVICE.test(p.deviceId) && allowed.has(p.deviceId)).map(p => ({
    maxBytes: Number.isSafeInteger(status.maxBytes) ? Math.min(SYNC_MAX_BYTES, status.maxBytes - 1024) : SYNC_MAX_BYTES,
    deviceId: p.deviceId, deviceName: cleanSyncDeviceName(p.deviceName, t('syncOtherComputer')),
  }));
}
async function checkPeer(peer) {
  ensure(SYNC_DEVICE.test(peer));
  const device = (await officePeers()).find(d => d.deviceId === peer);
  ensure(device, 'SYNC_PEER_UNAVAILABLE', 'syncPeerUnavailable');
  return device;
}
async function originalTarget(session) {
  const target = await cindy.targets.resolve({ session });
  ensure(['task', 'bot'].includes(target?.kind) && target.id, 'TARGET_UNAVAILABLE', 'sendUnavailable');
  return { kind: target.kind, id: target.id, label: cleanSyncDeviceName(target.label, '') };
}
async function verifyTarget(record) {
  const target = await originalTarget(record.session);
  ensure(target.kind === record.target.kind && target.id === record.target.id, 'TARGET_UNAVAILABLE', 'sendUnavailable');
  if (record.docId) {
    const { identity } = await worker('office/delivery-identity', { docId: record.docId, sessionId: record.session });
    ensure(identity && identity === record.identity, 'VERSION_CONFLICT', 'syncConflict');
  }
  ensure(!syncContexts.get(record.session)?.archived, 'TARGET_UNAVAILABLE', 'sendUnavailable');
}
function attachable(record) {
  const ctx = syncContexts.get(record.session);
  return ctx?.local && !ctx.archived && ctx.readOnly === false;
}
function requireDelivery(peer, id) {
  const record = SYNC_ID.test(id) && office.deliveries[id];
  ensure(record && record.peer === peer, 'SYNC_UNAVAILABLE', 'syncGrantUnavailable');
  return record;
}
// Stop rejects queued work and waits for any in-flight commit and receipt.
const closing = new Map(), writes = new Map();
function trackWrite(id, run) {
  ensure(!closing.has(id), 'SYNC_UNAVAILABLE', 'syncGrantUnavailable');
  const previous = writes.get(id) || Promise.resolve();
  const next = previous.then(() => {
    ensure(!closing.has(id), 'SYNC_UNAVAILABLE', 'syncGrantUnavailable');
    return run();
  });
  const tail = next.catch(() => {});
  writes.set(id, tail);
  return next.finally(() => { if (writes.get(id) === tail) writes.delete(id); });
}
function removeDelivery(id) {
  if (closing.has(id)) return closing.get(id);
  const stop = (async () => {
    await writes.get(id);
    const record = office.deliveries[id];
    if (!record) return;
    const receipts = Object.entries(office.receipts).filter(([, r]) => r.ticket === id);
    delete office.deliveries[id];
    for (const [key] of receipts) delete office.receipts[key];
    try { await persistOffice(['deliveries', id], ...receipts.map(([key]) => ['receipts', key])); }
    catch (error) {
      office.deliveries[id] = record;
      Object.assign(office.receipts, Object.fromEntries(receipts));
      throw error;
    }
    await worker('office/delivery-identity', { docId: record.docId, sessionId: record.session, unpin: id }).catch(() => {});
  })().finally(() => closing.delete(id));
  closing.set(id, stop);
  return stop;
}
async function announce(ctx, peer, data) {
  const session = localSource(ctx);
  await checkPeer(peer);
  if (data.docId) data.identity = (await worker('office/delivery-identity', { sessionId: session, docId: data.docId })).identity;
  const target = await originalTarget(session);
  const offerId = crypto.randomUUID();
  offer(invitations, offerId, { ...data, session, target, peer });
  await exchange(peer, 'announce', { offerId, purpose: data.purpose });
  return { offerId, deliveryStatus: 'offered' };
}
async function offerDocument(ctx, peer, doc, kind) {
  if (!peer) return {};
  try { return await announce(ctx, peer, { docId: doc.docId, name: doc.name, kind, purpose: 'deliver' }); }
  catch (error) { return { deliveryStatus: 'unavailable', deliveryError: error.code || 'SYNC_UNAVAILABLE', deliveryHint: t('syncInboxUnavailable') }; }
}
function summary(ticket, record) {
  return { ticket, name: record.name, kind: record.kind, target: record.target.label,
    readOnly: !attachable(record), updated: record.updated };
}
async function claimDocument(peer, id) {
  const item = getOffer(invitations, id, peer);
  ensure(item.purpose === 'deliver');
  await verifyTarget(item);
  if (item.deliveryId) {
    requireDelivery(peer, item.deliveryId);
    return { deliveryId: item.deliveryId };
  }
  const { docId, session, target, kind, name } = item;
  const existing = Object.entries(office.deliveries).find(([, r]) => r.peer === peer && r.session === session && r.docId === docId);
  ensure(existing || Object.keys(office.deliveries).length < 64, 'SYNC_LIMIT', 'syncTooManyGrants');
  if (existing && existing[1].identity !== item.identity) await removeDelivery(existing[0]);
  const deliveryId = existing?.[1].identity === item.identity ? existing[0] : crypto.randomUUID();
  ensure(!closing.has(deliveryId), 'SYNC_UNAVAILABLE', 'syncGrantUnavailable');
  if (existing && deliveryId === existing[0]) {
    item.deliveryId = deliveryId;
    return { deliveryId };
  }
  await worker('office/delivery-identity', { docId, sessionId: session, pin: deliveryId, expected: item.identity });
  office.deliveries[deliveryId] = { peer, docId, session, target, kind, name, identity: item.identity, updated: Date.now() };
  try { await persistOffice(['deliveries', deliveryId]); } catch (e) {
    delete office.deliveries[deliveryId];
    await worker('office/delivery-identity', { docId, sessionId: session, unpin: deliveryId }).catch(() => {});
    throw e;
  }
  item.deliveryId = deliveryId;
  return { deliveryId };
}
MODEL_TOOLS.office_receive = async function (_msg, args, ctx) {
  await officeReady();
  // This entry is for sessionless remote calls only. The matching offer came over Device Sync.
  ensure(!ctx?.sessionId && SYNC_ID.test(args.offerId));
  const request = getOffer(incoming, args.offerId);
  await checkPeer(request.peer);
  if (args.action === 'selected' && request.purpose === 'select') {
    const linked = linkedSelection(request.peer, args.offerId);
    if (linked) return { result: { selectionRef: linked[1].ref } };
    const chosen = getOffer(selections, request.peer);
    ensure(!chosen.offerId || chosen.offerId === args.offerId);
    chosen.offerId = args.offerId;
    return { result: { selectionRef: chosen.ref } };
  }
  ensure(args.action === 'claim' && request.purpose === 'deliver');
  const { deliveryId } = await exchange(request.peer, 'claim', { offerId: args.offerId });
  ensure(SYNC_ID.test(deliveryId));
  ensure(!office.inbox[deliveryId] || office.inbox[deliveryId].peer === request.peer);
  office.inbox[deliveryId] ||= { peer: request.peer };
  delete office.hidden[deliveryId];
  await persistOffice(['inbox', deliveryId], ['hidden', deliveryId]);
  remotePanel.postMessage({ to: 'page', type: 'deliveries-changed' });
  return { result: { deliveryId, deliveryStatus: 'received' } };
};
MODEL_TOOLS.office_delivery_status = async function (_msg, args, ctx) {
  await officeReady();
  const session = localSource(ctx);
  const item = args.offerId && getOffer(invitations, args.offerId);
  if (item) ensure(item.session === session);
  const deliveryId = item ? item.deliveryId : args.deliveryId;
  if (item && !deliveryId) return { result: { deliveryStatus: 'offered' } };
  const record = SYNC_ID.test(deliveryId) && office.deliveries[deliveryId];
  ensure(record?.session === session, 'SYNC_UNAVAILABLE', 'syncGrantUnavailable');
  const receipt = args.opId && office.receipts[args.opId];
  const sync = await syncPartnerCopy(ctx, record.docId);
  return { result: { deliveryId, deliveryStatus: 'claimed', updated: record.updated, ...sync,
    ...(args.opId ? { operation: receipt?.ticket === deliveryId ? receipt.state : 'unknown' } : {}) } };
};
MODEL_TOOLS.office_delivery_stop = async function (_msg, args, ctx) {
  await officeReady();
  const session = localSource(ctx);
  const record = SYNC_ID.test(args.deliveryId) && office.deliveries[args.deliveryId];
  if (record?.session === session) await removeDelivery(args.deliveryId);
  return { result: { stopped: !office.deliveries[args.deliveryId] } };
};

// The panel saves a complete Office document. Workspace publication requires fresh task access.
const READS = new Set(['doc-state','doc-unit','doc-media','deck-state','deck-slide','page','check','image-chunk','deck-proposal-preview']);
const WRITES = new Set(['doc-save','doc-undo','doc-resolve','deck-save','deck-undo','deck-resolve']);
const REQUESTS = new Set(['doc-ask','deck-ask','doc-cancel','deck-cancel']);
async function syncPartnerCopy(ctx, docId) {
  await officeReady();
  cleanTransient(invitations);
  const match = r => r.session === ctx.sessionId && r.docId === docId;
  const record = Object.values(office.deliveries).find(match);
  if (!record) return { linked: [...invitations.values()].some(match) };
  const ref = { sessionId: ctx.sessionId, docId };
  const { identity, managed } = await worker('office/delivery-identity', ref);
  if (!managed) return { linked: true };
  if (ctx.readOnly !== false || !ctx.local || ctx.archived) return { linked: true, managed: true };
  ensure(record.identity === identity, 'VERSION_CONFLICT', 'syncConflict');
  return { linked: true, ...await worker('office/publish-copy', { ...ref, access: ctx, ppt: record.kind === 'ppt' }) };
}
function describeDraft(id, d) {
  const f = d.fields;
  const items = f.edits || f.changes || [];
  return { opId: id, op: d.op, action: f.action, at: d.at, state: d.state,
    location: f.range || f.slideId || f.unitId,
    count: items.length, preview: d.preview || items.slice(0, 6).map(i => String(i.id || i.shapeId) + ' → ' + String(i.value ?? i.paragraphs?.join(' ')).slice(0, 180)).join('\n') };
}
async function finishReceipt(id, ticket, state, result, fingerprint = office.receipts[id]?.fingerprint) {
  office.receipts[id] = { ticket, state, result, fingerprint, at: Date.now() };
  const changes = [['receipts', id]];
  if (state === 'saved') changes.push(['deliveries', ticket]);
  for (const key of Object.keys(office.receipts).slice(0, -256)) {
    if (office.receipts[key].state === 'started' && Date.now() - office.receipts[key].at < OFFER_MS) continue;
    delete office.receipts[key];
    changes.push(['receipts', key]);
  }
  await persistOffice(...changes);
}
async function runOnce(id, ticket, payload, perform, state = 'accepted') {
  ensure(SYNC_ID.test(id));
  const bytes = new TextEncoder().encode(JSON.stringify(payload));
  const fingerprint = Array.from(new Uint8Array(await crypto.subtle.digest('SHA-256', bytes)), n => n.toString(16).padStart(2, '0')).join('');
  const receipt = office.receipts[id];
  if (receipt) {
    ensure(receipt.ticket === ticket && receipt.fingerprint === fingerprint);
    if (receipt.state === 'conflict') throw syncError('VERSION_CONFLICT', 'syncConflict');
    ensure(receipt.state === 'accepted' || receipt.state === 'saved', 'SYNC_RESULT_UNKNOWN', 'syncRequestFailed');
    return receipt.result;
  }
  await finishReceipt(id, ticket, 'started', {}, fingerprint);
  let result;
  try { result = await perform(); }
  catch (error) {
    if (error.code === 'VERSION_CONFLICT') await finishReceipt(id, ticket, 'conflict', {});
    else if (['READ_ONLY','INVALID_ARGS','REQUEST_CLOSED'].includes(error.code)) { delete office.receipts[id]; await persistOffice(['receipts', id]); }
    throw error;
  }
  await finishReceipt(id, ticket, state, result);
  return result;
}
async function collaborationAction(peer, packet) {
  const { action: op, ticket, opId } = packet;
  const record = requireDelivery(peer, ticket);
  if (op === 'stop') { await removeDelivery(ticket); return {}; }
  await verifyTarget(record);
  ensure(office.deliveries[ticket] === record);
  if (op === 'receipt') {
    const receipt = SYNC_ID.test(opId) && office.receipts[opId];
    if (!receipt) return { state: 'missing' };
    ensure(receipt.ticket === ticket);
    return receipt;
  }
  ensure(READS.has(op) || WRITES.has(op) || REQUESTS.has(op));
  const ppt = record.kind === 'ppt';
  ensure(ppt ? !op.startsWith('doc-') : !op.startsWith('deck-'));
  const fields = pick(packet.fields || {}, UI_FIELDS.filter(k => k !== 'path' && k !== 'docId'));
  const access = syncContexts.get(record.session);
  const m = { ...fields, docId: record.docId, session: record.session, access, expectedTarget: record.target, reqId: 'sync:' + token() };
  if (WRITES.has(op)) {
    return trackWrite(ticket, () => runOnce(opId, ticket, [op, fields], async () => {
      ensure(office.deliveries[ticket] === record && attachable(record), 'READ_ONLY', 'syncTaskReadOnly');
      if (op.endsWith('-save')) ensure(typeof fields.baseVersion === 'string' && fields.baseVersion && Array.isArray(fields.edits || fields.changes));
      if (op.endsWith('-undo')) ensure(typeof fields.undoId === 'string' && fields.undoId.length);
      if (op.endsWith('-resolve')) ensure(['apply','discard'].includes(fields.action) && typeof fields.requestId === 'string');
      // Never grant a Device Sync packet access to the working directory.
      const data = await UI_OPS[op]({ ...m, access: { sessionId: record.session, partnerCopy: record.identity } });
      record.updated = Date.now();
      return { ...pick(data, ['version','slideId','slideNumber','unitId','range','undo','status']), editing: t('syncSourceEditedCopy') };
    }, 'saved'));
  }
  if (REQUESTS.has(op)) {
    ensure(attachable(record), 'READ_ONLY', 'syncTaskReadOnly');
    return trackWrite(ticket, () => runOnce(opId, ticket, [op, fields], async () => {
      ensure(office.deliveries[ticket] === record && attachable(record));
      const reply = await UI_OPS[op](m);
      if (!reply.sent && reply.fallback) delete reply.fallback.reason;
      return reply;
    }));
  }
  if (op.endsWith('-state')) {
    const state = await stateWithProgress(m, ppt ? 'deck' : 'doc');
    return { ...pick(state, ['name','kind','lastUnitId','lastSlideId','units','sections','slides','size','version','undo','requests']),
      docId: ticket, path: record.name, editing: state.editing ? t('syncSourceEditedCopy') : null,
      copyName: state.saveTo?.name, remote: true, shared: true, history: [], panelAi: true, readOnly: !attachable(record) };
  }
  if (ppt && op === 'page') m.partnerSlide = true;
  const reply = await UI_OPS[op](m);
  if (reply.image?.chunks) reply.image.chunks.docId = ticket;
  if (op === 'page' || op === 'check') return { ...pick(reply, ['name','kind','family','pageCount','page','modifiedAt','renderer','image','revision','exists','changed','updated']), docId: ticket };
  return reply;
}

// Reverse handoff: the owner creates a real, versioned request from a UI selection.
// The partner receives only the selected snapshot and may submit a proposal, never a save.
const ROUTE_TTL = 30 * 24 * 3600 * 1000;
function linkedSelection(peer, offerId) {
  return Object.entries(office.routes).find(([, r]) => r.owner && r.peer === peer &&
    r.offerId === offerId && Date.now() < r.at + OFFER_MS);
}
async function saveRoute(id, route) {
  const changes = [['routes', id]];
  for (const [key, item] of Object.entries(office.routes)) {
    if (key !== id && item.at && Date.now() - item.at >= ROUTE_TTL) {
      changes.push(['routes', key]);
      delete office.routes[key];
    }
  }
  const previous = office.routes[id];
  office.routes[id] = { ...route, at: Date.now() };
  try { await persistOffice(...changes); }
  catch (error) {
    if (previous) office.routes[id] = previous;
    else delete office.routes[id];
    throw error;
  }
}
async function selectForPartner(peer, op, m) {
  ensure(m.session === PANEL_SESSION && ['doc-ask','deck-ask'].includes(op));
  await checkPeer(peer);
  cleanTransient(selections);
  ensure(!selections.has(peer), 'SELECTION_PENDING', 'syncSelectionPending');
  const ppt = op === 'deck-ask';
  const created = ppt ? await createSlideRequest(m) : await documentWorker('request', m);
  const requestId = created.request.requestId;
  offer(selections, peer, { ref: crypto.randomUUID(), requestId, docId: m.docId, ppt });
  return { request: created.request, sent: true, selected: true };
}
MODEL_TOOLS.office_attach_selection = async function (_msg, args, ctx) {
  await officeReady();
  const session = localSource(ctx);
  if (args.action === 'prepare') return { result: await announce(ctx, args.ownerDevice, { purpose: 'select' }) };
  const item = getOffer(invitations, args.offerId);
  ensure(args.action === 'claim' && item.session === session && item.purpose === 'select' && SYNC_ID.test(args.selectionRef));
  await verifyTarget(item);
  const result = await exchange(item.peer, 'attach', { offerId: args.offerId, selectionRef: args.selectionRef });
  ensure(/^[a-f0-9]{24}$/.test(result.request_id));
  await saveRoute(result.request_id, { session, peer: item.peer, ppt: result.ppt, ref: args.selectionRef, target: item.target });
  return { result };
};
async function selectedOperation(peer, packet) {
  const { requestId, ref, action, fields } = packet;
  ensure(/^[a-f0-9]{24}$/.test(requestId));
  const route = office.routes[requestId];
  ensure(route?.owner && route.peer === peer && route.ref === ref);
  const { owner } = await worker('office/panel-owner', { docId: route.docId, panelSession: PANEL_SESSION });
  ensure(owner === PANEL_SESSION);
  const ctx = { sessionId: owner, workdir: (await worker('office/home', {})).dir, local: true };
  const params = { sessionId: owner, requestId, ctx };
  const out = await worker(route.ppt ? 'deck/read' : 'doc/read', params);
  ensure(out.request?.status === 'waiting' && !out.request.conflict && (!route.ppt || out.slide.version === out.request.baseVersion), 'VERSION_CONFLICT', 'syncEditFailed');
  if (action === 'snapshot') {
    delete out.request.previous;
    if (route.ppt) {
      const id = out.request.selection?.shapeId;
      return { request: out.request, slide: { ...out.slide, shapes: out.slide.shapes.filter(s => !id || s.id === id) } };
    }
    const id = out.request.targetId;
    return { request: out.request, unit: { ...out.unit, items: out.unit.items.filter(i => !id || i.id === id) } };
  }
  return runOnce(packet.opId, ref, [requestId, action, fields], async () => {
    const id = route.ppt ? out.request.selection?.shapeId : out.request.targetId;
    const edits = route.ppt ? fields.changes : fields.edits;
    ensure(Array.isArray(edits) && (!id || edits.every(e => (route.ppt ? e.shape_id : e.id) === id && e.shapeId === undefined)));
    await worker(route.ppt ? 'deck/propose' : 'doc/propose', { ...params, ...pick(fields, ['edits','changes','summary']) });
    return { request_id: requestId, status: 'waiting for the user' };
  });
}
async function partnerTool(ctx, args, ppt, proposal) {
  const id = args.request_id;
  if (!id) return null;
  ensure(!args.input && /^[a-f0-9]{24}$/.test(id));
  await officeReady();
  const route = office.routes[id];
  if (!route) return null;
  ensure(!route.owner && route.session === localSource(ctx) && route.ppt === ppt);
  await verifyTarget(route);
  const result = await exchange(route.peer, proposal ? 'proposal' : 'snapshot', {
    requestId: id, ref: route.ref, opId: crypto.randomUUID(), fields: pick(args, ['edits','changes','summary']),
  });
  if (ppt && result.slide) result.slide = { slide_id: result.slide.slideId, number: result.slide.number, version: result.slide.version,
    shapes: result.slide.shapes.map(s => ({ shape_id: s.id, editable: s.editable, paragraphs: s.paragraphs.map(p => p.text) })) };
  return { result };
}

async function dispatchSync(peer, data) {
  await officeReady();
  const { action, offerId } = data;
  if (action === 'announce') {
    ensure(SYNC_ID.test(offerId) && ['deliver','select'].includes(data.purpose));
    ensure(!incoming.has(offerId) || incoming.get(offerId).peer === peer);
    offer(incoming, offerId, { peer, purpose: data.purpose });
    return {};
  }
  if (action === 'claim') return claimDocument(peer, offerId);
  if (action === 'attach') {
    ensure(SYNC_ID.test(offerId) && SYNC_ID.test(data.selectionRef));
    const linked = linkedSelection(peer, offerId);
    if (linked) {
      ensure(linked[1].ref === data.selectionRef);
      return { request_id: linked[0], ppt: linked[1].ppt };
    }
    const chosen = getOffer(selections, peer);
    ensure(chosen.offerId === offerId && chosen.ref === data.selectionRef && SYNC_ID.test(offerId));
    const { requestId, ref, docId, ppt } = chosen;
    await saveRoute(requestId, { owner: true, peer, docId, ref, ppt, offerId });
    selections.delete(peer);
    return { request_id: requestId, ppt };
  }
  if (action === 'snapshot' || action === 'proposal') return selectedOperation(peer, data);
  if (action === 'inbox') {
    const docs = [];
    for (const [ticket, record] of Object.entries(office.deliveries)) {
      if (record.peer !== peer || !Array.isArray(data.tickets) || !data.tickets.includes(ticket)) continue;
      try { await verifyTarget(record); } catch { continue; }
      if (record === office.deliveries[ticket]) docs.push(summary(ticket, record));
    }
    return docs;
  }
  return collaborationAction(peer, data);
}

// Chunks cross the pipe as JSON strings. Bound both directions and isolate concurrent peers.
const buffers = new Map();
const byteCount = data => new TextEncoder().encode(JSON.stringify(data)).length;
const MAX_JSON = 1500000;
// Reserve space for metadata and measure the JSON-escaped UTF-8 payload. A base64
// image can use nearly the whole packet. Mixed text may require smaller slices.
function splitWire(text, limit) {
  const budget = limit - 512;
  ensure(budget >= 1024 && text.length <= MAX_JSON, 'SYNC_RESULT_TOO_LARGE', 'syncSectionTooLarge');
  const parts = [];
  for (let offset = 0; offset < text.length;) {
    let n = Math.min(text.length - offset, budget - 2);
    let chunk = text.slice(offset, offset + n);
    while (byteCount(chunk) > budget) {
      n = Math.max(1, Math.floor(n * budget / byteCount(chunk) * 0.98));
      chunk = text.slice(offset, offset + n);
    }
    parts.push(chunk);
    offset += n;
  }
  return parts;
}
function partOf(transfer, entry, index) {
  const chunk = entry.parts[index];
  ensure(Number.isSafeInteger(index) && typeof chunk === 'string');
  entry.parts[index] = null;
  if (!--entry.remaining) buffers.delete(transfer);
  return { transfer, chunk, index, count: entry.parts.length, length: entry.length };
}
async function serveSyncPacket(peer, data) {
  ensure(data?.protocol === SYNC_PROTOCOL && byteCount(data) <= SYNC_MAX_BYTES);
  const { action, transfer, offset, chunk } = data;
  cleanTransient(buffers);
  if (action === 'chunk') {
    const entry = getOffer(buffers, transfer, peer);
    ensure(entry.parts);
    // Reuse checks only within one immutable response. The live delivery and
    // archive/stop flags are checked for every part, including parallel reads.
    if (Date.now() >= entry.checkAt) {
      entry.checking ||= (async () => {
        await checkPeer(peer);
        if (entry.record) await verifyTarget(entry.record);
        entry.checkAt = Date.now() + 500;
      })().finally(() => { entry.checking = null; });
      await entry.checking;
    }
    if (entry.ticket) ensure(requireDelivery(peer, entry.ticket) === entry.record &&
      !closing.has(entry.ticket) && !syncContexts.get(entry.record.session)?.archived);
    return partOf(transfer, entry, data.index);
  }
  const device = await checkPeer(peer);
  ensure(byteCount(data) <= device.maxBytes);
  if (action === 'upload') {
    ensure(SYNC_ID.test(transfer) && typeof chunk === 'string' && chunk.length && chunk.length <= device.maxBytes);
    if (offset === 0 && !buffers.has(transfer)) offer(buffers, transfer, { peer, text: '' });
    const entry = getOffer(buffers, transfer, peer);
    ensure(!entry.parts && offset === entry.text.length && offset + chunk.length <= MAX_JSON);
    entry.text += chunk;
    if (!data.end) return {};
    buffers.delete(transfer);
    data = JSON.parse(entry.text);
    ensure(data.protocol === SYNC_PROTOCOL && !['chunk','upload'].includes(data.action));
  }
  const out = await dispatchSync(peer, data);
  // A stop may finish immediately after the commit. Return its definitive
  // acknowledgement so the receiver won't retain a draft for a successful save.
  if (data.ticket && data.action !== 'stop' && !WRITES.has(data.action)) requireDelivery(peer, data.ticket);
  if (byteCount({ ok: true, result: out }) <= device.maxBytes) return out;
  const text = JSON.stringify(out);
  const parts = splitWire(text, device.maxBytes);
  const id = crypto.randomUUID();
  offer(buffers, id, { peer, ticket: data.ticket, record: office.deliveries[data.ticket],
    parts, length: text.length, remaining: parts.length, checkAt: Date.now() + 500 });
  return partOf(id, buffers.get(id), 0);
}
async function replyToSyncPacket(msg) {
  if (typeof msg.requestId !== 'string' || !SYNC_DEVICE.test(msg.peer)) return;
  let data;
  try { data = { ok: true, result: await serveSyncPacket(msg.peer, msg.data) }; }
  catch (err) {
    const code = err instanceof ToolError ? err.code : 'SYNC_FAILED';
    const reason = code === 'READ_ONLY' ? 'syncTaskReadOnly' : code === 'VERSION_CONFLICT' ? 'syncConflict' : 'syncEditFailed';
    data = { ok: false, code, message: code.startsWith('SYNC_') ? err.message : t(reason) };
  }
  await cindy.deviceSync({ op: 'reply', requestId: msg.requestId, data });
}
// Schedule packets instead of entire transfers so queued saves can overtake images.
const packetQueue = [[], [], []];
let activePackets = 0;
async function requestPacket(peer, data, priority) {
  if (activePackets >= 2) await new Promise(resolve => packetQueue[priority].push(resolve));
  else activePackets++;
  try { return await cindy.deviceSync({ op: 'request', peer, data }); }
  finally {
    const queue = packetQueue.find(q => q.length);
    if (queue) queue.shift()(); else activePackets--;
  }
}
async function exchange(peer, action, fields = {}) {
  const { maxBytes } = await checkPeer(peer);
  const priority = WRITES.has(action) || action === 'receipt' || action === 'stop' ? 0 :
    ['page','image-chunk','doc-media','deck-proposal-preview'].includes(action) ? 2 : 1;
  const send = async body => {
    const data = { ...body, protocol: SYNC_PROTOCOL };
    ensure(byteCount(data) <= maxBytes);
    let reply;
    for (let i = 0; i <= 3; i++) {
      reply = await requestPacket(peer, data, priority);
      if (reply?.ok || !['SYNC_BUSY','SYNC_CONNECTING'].includes(reply?.errorCode)) break;
      await new Promise(resolve => setTimeout(resolve, 250 * (i + 1)));
    }
    ensure(reply?.ok, reply?.errorCode || 'SYNC_FAILED', 'syncRequestFailed');
    if (!reply.data?.ok) throw new ToolError(reply.data?.code || 'SYNC_FAILED', reply.data?.message || t('syncRequestFailed'));
    return reply.data.result;
  };
  const packet = { ...fields, action, protocol: SYNC_PROTOCOL };
  let result;
  if (byteCount(packet) <= maxBytes) result = await send(packet);
  else {
    const text = JSON.stringify(packet), transfer = crypto.randomUUID();
    let offset = 0;
    for (const chunk of splitWire(text, maxBytes)) {
      result = await send({ action: 'upload', transfer, offset, chunk, end: offset + chunk.length === text.length });
      offset += chunk.length;
    }
  }
  if (!result?.transfer) return result;
  const { transfer, count, length } = result;
  ensure(SYNC_ID.test(transfer) && Number.isSafeInteger(count) && count >= 2 && count <= 10000 &&
    Number.isSafeInteger(length) && length > 0 && length <= MAX_JSON);
  const chunks = [];
  let received = 0;
  function accept(part, index) {
    ensure(part?.transfer === transfer && part.index === index && part.count === count && part.length === length &&
      typeof part.chunk === 'string' && part.chunk.length && part.chunk.length <= maxBytes);
    received += part.chunk.length;
    ensure(received <= length);
    chunks[index] = part.chunk;
  }
  accept(result, 0);
  for (let index = 1; index < count; index += 2) {
    const load = async i => accept(await send({ action: 'chunk', transfer, index: i }), i);
    await Promise.all([load(index), index + 1 < count && load(index + 1)]);
  }
  ensure(received === length);
  return JSON.parse(chunks.join(''));
}
async function partnerInbox() {
  const peers = await officePeers();
  const online = new Set(peers.map(p => p.deviceId));
  const docs = [], failedPeers = [...new Set(Object.entries(office.inbox)
    .filter(([id, entry]) => !office.hidden[id] && !online.has(entry.peer)).map(([, entry]) => entry.peer))];
  await Promise.all(peers.map(async ({ deviceId: peer, deviceName: device }) => {
    const tickets = Object.keys(office.inbox).filter(id => office.inbox[id].peer === peer && !office.hidden[id]);
    if (!tickets.length) return;
    let items;
    try { items = await exchange(peer, 'inbox', { tickets }); }
    catch { failedPeers.push(peer); return; }
    for (const item of items) {
      if (!tickets.includes(item.ticket)) continue;
      docs.push({ docId: item.ticket, peer, device, name: item.name, path: item.name + ' · ' + device,
        ...(item.kind !== 'ppt' ? { kind: item.kind, editor: item.kind } : {}), editable: true,
        readOnly: item.readOnly, updated: item.updated, target: item.target });
    }
  }));
  docs.sort((a,b) => b.updated - a.updated);
  return { docs, current: docs[0]?.docId || null, failedPeers, refreshFailed: !!failedPeers.length };
}
async function remotePptOperation(args) {
  await officeReady();
  const { op, ticket, sourceDeviceId: peer } = args;
  if (op === 'state') return partnerInbox();
  if (op === 'peers') return { devices: await officePeers() };
  ensure(SYNC_ID.test(ticket) && office.inbox[ticket]?.peer === peer);
  if (op === 'hide') { office.hidden[ticket] = true; await persistOffice(['hidden', ticket]); return {}; }
  if (op === 'stop') {
    ensure(!office.inbox[ticket].draft, 'DRAFT_PENDING', 'syncPendingDraft');
    await exchange(peer, 'stop', { ticket });
    delete office.inbox[ticket]; delete office.hidden[ticket];
    await persistOffice(['inbox', ticket], ['hidden', ticket]);
    return {};
  }
  const inbox = office.inbox[ticket];
  const draft = inbox.draft;
  if (op === 'retry-draft' || op === 'discard-draft') {
    ensure(draft && args.opId === draft.opId);
    if (op === 'discard-draft') { delete inbox.draft; await persistOffice(['inbox', ticket]); return {}; }
    return remotePptOperation({ ...draft.fields, op: draft.op, ticket, sourceDeviceId: peer });
  }
  ensure(READS.has(op) || WRITES.has(op) || REQUESTS.has(op));
  const fields = pick(args, UI_FIELDS.filter(k => k !== 'path' && k !== 'docId'));
  const same = draft && draft.op === op && JSON.stringify(draft.fields) === JSON.stringify(fields);
  const opId = same ? draft.opId : crypto.randomUUID();
  const saving = op.endsWith('-save');
  if (draft && !same && WRITES.has(op)) {
    // A successful write may have lost its reply. A conflict may be retried
    // with the same edits on a base the user has reviewed. Never drop other input.
    const receipt = await exchange(peer, 'receipt', { ticket, opId: draft.opId });
    const rebased = receipt.state === 'conflict' && draft.op === op &&
      JSON.stringify({ ...draft.fields, baseVersion: fields.baseVersion }) === JSON.stringify(fields);
    ensure(inbox.draft === draft && (receipt.state === 'saved' || rebased), 'DRAFT_PENDING', 'syncPendingDraft');
  }
  if (saving && !same) {
    inbox.draft = { op, opId, fields, at: Date.now() };
    try { await persistOffice(['inbox', ticket]); } catch (error) { inbox.draft = draft; throw error; }
  }
  // Keep resolve's action distinct from the transport action.
  let result;
  try { result = await exchange(peer, op, { ticket, opId, fields }); }
  catch (e) {
    if (op === 'page' || op === 'image-chunk') throw syncError(e.code || 'SYNC_FAILED', 'syncPreviewFailed');
    if (READS.has(op) || !['SYNC_RESULT_UNKNOWN','SYNC_TIMEOUT','SYNC_FAILED','TIMEOUT','SYNC_DISCONNECTED'].includes(e.code)) throw e;
    const receipt = await exchange(peer, 'receipt', { ticket, opId }).catch(() => null);
    if (!receipt || !['saved','accepted'].includes(receipt.state)) throw e;
    result = receipt.result;
  }
  // Remove the recovery copy only once the owner confirms the save.
  if (saving && inbox.draft?.opId === opId) { delete inbox.draft; await persistOffice(['inbox', ticket]); }
  if (op.endsWith('-state') && result.copyName) {
    const name = (await checkPeer(peer)).deviceName + ' · Office · ' + result.copyName;
    result.saveTo = { name, path: name, remote: true, exists: Boolean(result.editing) };
    if (draft) {
      const receipt = await exchange(peer, 'receipt', { ticket, opId: draft.opId });
      if (inbox.draft === draft) {
        if (['saved','accepted','discarded'].includes(receipt.state)) { delete inbox.draft; await persistOffice(['inbox', ticket]); }
        else {
          result.saveTo.draft = { ...describeDraft(draft.opId, draft), retry: receipt.state === 'missing' && !result.readOnly };
          // A reopened editor must resolve an offline save before accepting a new one.
          if (recoveredDrafts.has(draft)) result.readOnly = true;
        }
      }
    }
  }
  return result;
}
MODEL_TOOLS.office_remote_ppt_ui = async function (_msg, args, ctx) {
  if (ctx?.sessionId && ctx.local !== true) throw syncError('INVALID_SYNC_PACKET', 'syncRemotePptLocalOnly');
  return uiData(await remotePptOperation(args));
};
