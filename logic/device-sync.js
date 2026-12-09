// Experimental Office device sync: a file grant for another computer of the same account, the
// packets it may send (read / save Word and Excel, PowerPoint slides) and the remote PowerPoint
// sidebar on the receiving computer. Part of main.js (see core.js).

// A short-lived lease binds one host-approved file to one peer. Files and paths
// are resolved locally when the lease is issued, never from an incoming packet.
const SYNC_PROTOCOL = 'office-edit/1';
const SYNC_MAX_BYTES = 48 * 1024;
const SYNC_LEASE_MS = 15 * 60 * 1000;
const SYNC_MAX_LEASES = 20;
const SYNC_LOOPBACK = 'loopback';
const SYNC_TICKET = /^[a-f0-9]{8}(?:-[a-f0-9]{4}){3}-[a-f0-9]{12}$/;
const SYNC_DEVICE = /^[a-f0-9]{64}$/;
const PPT_SLIDE = /^\d{1,10}$/;
const PPT_CHUNK_SIZE = 24 * 1024;
const PPT_IMAGE_LIMIT = 850 * 1024;
const PPT_GRANT_STORAGE_KEY = 'office-kit:shared-ppt:v1';
const PPT_SYNC_METHODS = {
  'deck-state': 'deck/state', 'deck-slide': 'deck/slide', page: 'office/preview-page',
  check: 'office/preview-check', 'deck-save': 'deck/save', 'deck-undo': 'deck/undo',
};
const syncLeases = new Map();
try {
  const stored = JSON.parse(localStorage.getItem(PPT_GRANT_STORAGE_KEY) || '[]');
  for (const [id, lease] of stored) {
    if (syncLeases.size >= SYNC_MAX_LEASES) break;
    if (lease?.kind === 'ppt' && lease.expiresAt > Date.now() && SYNC_TICKET.test(id) && SYNC_DEVICE.test(lease.peer)) {
      syncLeases.set(id, { ...lease, images: new Map() });
    }
  }
} catch { /* The plugin may start with an empty or unavailable browser store. */ }

function syncError(code, key) { return new ToolError(code, t(key)); }
function syncFits(data) {
  return new TextEncoder().encode(JSON.stringify(data)).byteLength <= SYNC_MAX_BYTES;
}
function persistPptGrants() {
  const stored = [];
  for (const [id, lease] of syncLeases) {
    if (lease.kind !== 'ppt') continue;
    const { images, ...grant } = lease;
    stored.push([id, grant]);
  }
  localStorage.setItem(PPT_GRANT_STORAGE_KEY, JSON.stringify(stored));
}
function activeLeases() {
  for (const [id, lease] of syncLeases) if (Date.now() >= lease.expiresAt) syncLeases.delete(id);
  return syncLeases;
}
function syncContext(ctx, write) {
  if (!ctx?.sessionId || !ctx.workdir || ctx.local !== true) {
    throw syncError('NO_LOCAL_TASK', 'syncNeedsLocalTask');
  }
  if (write && ctx.readOnly !== false) {
    throw syncError('READ_ONLY', 'syncTaskReadOnly');
  }
}
function requireSync() {
  if (typeof cindy.deviceSync !== 'function') throw syncError('SYNC_UNAVAILABLE', 'syncUnsupportedHost');
}
function syncResponse(reply) {
  if (!reply?.ok) throw syncError(reply?.code || reply?.errorCode || 'SYNC_FAILED', 'syncRequestFailed');
  return reply.data;
}
function validateSyncPacket(data) {
  if (!data || data.protocol !== SYNC_PROTOCOL ||
      (!['read', 'save', 'page-chunk'].includes(data.action) && !Object.hasOwn(PPT_SYNC_METHODS, data.action)) ||
      typeof data.share !== 'string' || !SYNC_TICKET.test(data.share) || !syncFits(data)) {
    throw syncError('INVALID_SYNC_PACKET', 'syncInvalidPacket');
  }
  if (data.action === 'save' &&
      (!/^[a-f0-9]{64}$/.test(data.baseVersion || '') || typeof data.unitId !== 'string' ||
       !Array.isArray(data.edits) || !data.edits.length)) {
    throw syncError('INVALID_SYNC_EDIT', 'syncInvalidEdit');
  }
}

function pptChunk(lease, imageId, offset) {
  const data = lease.images.get(imageId);
  if (!data || !Number.isSafeInteger(offset) || offset < 0 || offset >= data.length || offset % PPT_CHUNK_SIZE) {
    throw syncError('SYNC_PREVIEW_EXPIRED', 'syncPreviewExpired');
  }
  const chunk = data.slice(offset, offset + PPT_CHUNK_SIZE);
  const next = offset + chunk.length;
  if (next === data.length) lease.images.delete(imageId);
  return { chunk, next: next < data.length ? next : null };
}

async function servePptSync(lease, data) {
  const { action, share, slideId, baseVersion, changes, page, undoId } = data;
  if (action === 'page-chunk') return pptChunk(lease, data.imageId, data.offset);
  if (!Object.hasOwn(PPT_SYNC_METHODS, action) ||
      (['deck-slide', 'deck-save'].includes(action) && (typeof slideId !== 'string' || !PPT_SLIDE.test(slideId))) ||
      (action === 'deck-save' && (!/^[a-f0-9]{16}$/.test(baseVersion || '') || !Array.isArray(changes) || !changes.length)) ||
      (action === 'deck-undo' && !/^[a-f0-9]{16}$/.test(undoId || '')) ||
      (action === 'page' && (!Number.isSafeInteger(page) || page < 1))) {
    throw syncError('INVALID_SYNC_PACKET', 'syncInvalidPptRequest');
  }
  if ((action === 'deck-save' || action === 'deck-undo') && !lease.writable)
    throw syncError('READ_ONLY', 'syncGrantReadOnly');
  const { docId, sessionId, access } = lease;
  const reply = await worker(PPT_SYNC_METHODS[action], { docId, sessionId, access, slideId, page, baseVersion, changes, undoId });
  if (action === 'deck-state') return {
    ...pick(reply, ['name', 'lastSlideId', 'slides', 'size']), docId: share, path: reply.name,
    editing: reply.editing ? t('syncSavedToSourceCopy') : null,
    readOnly: !lease.writable, remote: true, requests: [], history: [],
    undo: lease.writable && reply.undo ? pick(reply.undo, ['id', 'slideId']) : null,
  };
  if (action === 'deck-save') return { ...pick(reply, ['slideId', 'version']), editing: reply.editing ? t('syncSourceEditedCopy') : null };
  if (action !== 'page') return reply;
  const { image } = reply;
  if (!image?.data || image.data.length > PPT_IMAGE_LIMIT) throw syncError('SYNC_RESULT_TOO_LARGE', 'syncPreviewTooLarge');
  if (lease.images.size >= 8) lease.images.delete(lease.images.keys().next().value);
  const imageId = crypto.randomUUID();
  lease.images.set(imageId, image.data);
  return { ...pick(reply, ['name', 'kind', 'family', 'pageCount', 'page', 'modifiedAt', 'renderer']),
    docId: share, path: reply.name, image: { ...pick(image, ['mimeType', 'width', 'height']), imageId, ...pptChunk(lease, imageId, 0) } };
}

async function serveSyncPacket(peer, data) {
  if (data?.protocol === SYNC_PROTOCOL && data.action === 'ppt-inbox' && Object.keys(data).length === 2) {
    return [...activeLeases()].filter(([, lease]) => lease.kind === 'ppt' && lease.peer === peer)
      .map(([ticket, lease]) => ({ ticket, name: lease.name, expiresAt: lease.expiresAt }));
  }
  validateSyncPacket(data);
  const lease = activeLeases().get(data.share);
  if (!lease || lease.peer !== peer) throw syncError('SYNC_SHARE_UNAVAILABLE', 'syncGrantUnavailable');
  if (lease.kind === 'ppt') {
    const result = await servePptSync(lease, data);
    if (!syncFits(result)) throw syncError('SYNC_RESULT_TOO_LARGE', 'syncPptTooLarge');
    return result;
  }
  if (!['read', 'save'].includes(data.action)) throw syncError('INVALID_SYNC_PACKET', 'syncGrantWordExcelOnly');
  if (data.action === 'save' && !lease.writable) throw syncError('READ_ONLY', 'syncGrantReadOnly');
  const { docId, sessionId, access } = lease;
  const request = pick(data, ['unitId', 'range', 'baseVersion', 'edits']);
  const reply = await worker(data.action === 'read' ? 'doc/unit' : 'doc/save', { ...request, docId, sessionId, access });
  const result = data.action === 'read' ? reply : { version: reply.version, savedToCopy: Boolean(reply.editing) };
  if (!syncFits(result)) throw syncError('SYNC_RESULT_TOO_LARGE', 'syncSectionTooLarge');
  return result;
}

async function requestSync(peer, packet, retryBusy = false) {
  requireSync();
  let response = await cindy.deviceSync({ op: 'request', peer, data: packet });
  for (let attempt = 0; retryBusy && !response?.ok && ['SYNC_CONNECTING', 'SYNC_BUSY'].includes(response?.errorCode) && attempt < 4; attempt++) {
    await new Promise(resolve => setTimeout(resolve, 250 * (attempt + 1)));
    response = await cindy.deviceSync({ op: 'request', peer, data: packet });
  }
  const reply = syncResponse(response);
  if (!reply?.ok) throw new ToolError(reply?.code || 'SYNC_FAILED', reply?.message || t('failed'));
  return reply.result;
}

MODEL_TOOLS.office_sync_status = async function () {
  requireSync();
  const result = await cindy.deviceSync({ op: 'status' });
  if (!result?.ok) syncResponse(result);
  return { result };
};

MODEL_TOOLS.office_sync_share = async function (msg, args, ctx) {
  requireString(args, 'input');
  requireString(args, 'peer');
  optional(args, 'writable', 'boolean');
  syncContext(ctx, args.writable === true);
  if (args.peer !== SYNC_LOOPBACK) {
    requireSync();
    const status = await cindy.deviceSync({ op: 'status' });
    if (!status?.ok) syncResponse(status);
    if (!status.peers?.some((device) => device.deviceId === args.peer)) {
      throw syncError('SYNC_PEER_UNAVAILABLE', 'syncPeerUnavailable');
    }
  }
  const leases = activeLeases();
  const writable = args.writable === true;
  if (/\.pptx$/i.test(args.input)) {
    if (args.peer === SYNC_LOOPBACK) throw syncError('INVALID_SYNC_PACKET', 'syncPptNeedsPeer');
    const { result: ppt } = await callWorker(msg, 'deck/open', { input: args.input, sessionId: ctx.sessionId, ctx });
    const existing = [...leases].find(([, lease]) => lease.kind === 'ppt' && lease.peer === args.peer &&
      lease.sessionId === ctx.sessionId && lease.docId === ppt.docId);
    if (!existing && leases.size >= SYNC_MAX_LEASES) throw syncError('SYNC_LIMIT', 'syncTooManyGrants');
    const id = crypto.randomUUID();
    const expiresAt = Date.now() + SYNC_LEASE_MS;
    if (existing) leases.delete(existing[0]);
    leases.set(id, { kind: 'ppt', peer: args.peer, name: ppt.name, writable, docId: ppt.docId,
      sessionId: ctx.sessionId, access: ctx, expiresAt, images: new Map() });
    try { persistPptGrants(); } catch (error) {
      leases.delete(id);
      if (existing) leases.set(...existing);
      throw error;
    }
    return { result: { share_id: id, kind: 'ppt', name: ppt.name, expiresAt, writable,
      note: t('syncOpenPptOnPeer') } };
  }
  if (leases.size >= SYNC_MAX_LEASES) throw syncError('SYNC_LIMIT', 'syncTooManyGrants');
  const { result: doc } = await callWorker(msg, 'doc/open', { input: args.input, sessionId: ctx.sessionId, ctx });
  const id = crypto.randomUUID();
  const expiresAt = Date.now() + SYNC_LEASE_MS;
  syncLeases.set(id, { peer: args.peer, writable: args.writable === true, docId: doc.docId, sessionId: ctx.sessionId, access: ctx, expiresAt });
  return { result: { share_id: id, name: doc.name, kind: doc.kind, units: doc.units, expiresAt, writable: args.writable === true } };
};

MODEL_TOOLS.office_sync_revoke = async function (_msg, args, ctx) {
  requireString(args, 'share_id');
  syncContext(ctx, false);
  const lease = activeLeases().get(args.share_id);
  if (lease?.sessionId !== ctx.sessionId) return { result: { revoked: false } };
  syncLeases.delete(args.share_id);
  if (lease.kind === 'ppt') {
    try { persistPptGrants(); } catch (error) { syncLeases.set(args.share_id, lease); throw error; }
  }
  return { result: { revoked: true } };
};

MODEL_TOOLS.office_sync_edit = async function (_msg, args, ctx) {
  requireString(args, 'peer');
  requireString(args, 'share_id');
  syncContext(ctx, args.action === 'save');
  const packet = { protocol: SYNC_PROTOCOL, action: args.action, share: args.share_id,
    unitId: args.unit_id, range: args.range, baseVersion: args.base_version, edits: args.edits };
  validateSyncPacket(packet);
  if (args.peer === SYNC_LOOPBACK) {
    const lease = activeLeases().get(args.share_id);
    if (lease?.sessionId !== ctx.sessionId) throw syncError('SYNC_SHARE_UNAVAILABLE', 'syncLoopbackOtherTask');
    return { result: await serveSyncPacket(SYNC_LOOPBACK, packet) };
  }
  return { result: await requestSync(args.peer, packet) };
};

async function replyToSyncPacket(msg) {
  if (typeof msg.requestId !== 'string' || typeof msg.peer !== 'string' || msg.peer === SYNC_LOOPBACK) return;
  let response;
  try {
    response = { ok: true, result: await serveSyncPacket(msg.peer, msg.data) };
  } catch (error) {
    // File errors from the worker may contain an absolute path. Only grant and
    // protocol errors have user-facing details on the other device.
    const code = error instanceof ToolError ? error.code : 'SYNC_FAILED';
    const message = code.startsWith('SYNC_') || code.startsWith('INVALID_SYNC_') || code === 'READ_ONLY'
      ? error.message : t('syncEditFailed');
    response = { ok: false, code, message };
  }
  await cindy.deviceSync({ op: 'reply', requestId: msg.requestId, data: response });
}

async function remotePptInbox() {
  requireSync();
  const status = await cindy.deviceSync({ op: 'status' });
  if (!status?.ok) syncResponse(status);
  if (status.online === false) throw syncError('SYNC_OFFLINE', 'syncOffline');
  const peers = (status.peers || []).filter((peer) => SYNC_DEVICE.test(peer.deviceId));
  const results = await Promise.allSettled(peers.map(async (peer) => {
    const shares = await requestSync(peer.deviceId, { protocol: SYNC_PROTOCOL, action: 'ppt-inbox' }, true);
    if (!Array.isArray(shares)) return [];
    return shares.filter((share) => SYNC_TICKET.test(share?.ticket || '') && typeof share.name === 'string' &&
      Number.isFinite(share.expiresAt) && share.expiresAt > Date.now()).map((share) => ({
      docId: share.ticket, name: share.name, path: `${share.name} · ${peer.deviceName || peer.deviceId.slice(0, 8)}`,
      editable: true, peer: peer.deviceId, expiresAt: share.expiresAt,
    }));
  }));
  if (results.length && results.every((entry) => entry.status === 'rejected')) {
    throw syncError('SYNC_INBOX_UNAVAILABLE', 'syncInboxUnavailable');
  }
  const docs = results.flatMap((entry) => entry.status === 'fulfilled' ? entry.value : []).sort((a, b) => b.expiresAt - a.expiresAt);
  return { docs, current: docs[0]?.docId ?? null };
}

async function remotePptOperation(args) {
  const { op, ticket, sourceDeviceId } = args;
  if (op === 'state') return remotePptInbox();
  if (!SYNC_TICKET.test(ticket || '') || !SYNC_DEVICE.test(sourceDeviceId || '') || !Object.hasOwn(PPT_SYNC_METHODS, op)) {
    throw syncError('INVALID_SYNC_PACKET', 'syncInvalidRemotePptRequest');
  }
  const ask = (action, fields) => {
    const packet = { protocol: SYNC_PROTOCOL, action, share: ticket, ...fields };
    validateSyncPacket(packet);
    return requestSync(sourceDeviceId, packet, true);
  };
  const reply = await ask(op, pick(args, ['slideId', 'baseVersion', 'changes', 'page', 'undoId']));
  if (op === 'page') {
    const { imageId, chunk, next, ...meta } = reply.image;
    let data = '';
    let part = { chunk, next };
    for (;;) {
      if (typeof part.chunk !== 'string' || !part.chunk.length || part.chunk.length > PPT_CHUNK_SIZE ||
          data.length + part.chunk.length > PPT_IMAGE_LIMIT) throw syncError('INVALID_SYNC_PACKET', 'syncInvalidPreviewData');
      data += part.chunk;
      if (part.next === null) break;
      if (part.next !== data.length || part.chunk.length !== PPT_CHUNK_SIZE) throw syncError('INVALID_SYNC_PACKET', 'syncInvalidPreviewData');
      part = await ask('page-chunk', { imageId, offset: part.next });
    }
    reply.image = { ...meta, data };
  }
  return reply;
}

MODEL_TOOLS.office_remote_ppt_ui = async function (_msg, args, ctx) {
  if (ctx?.sessionId) throw syncError('INVALID_SYNC_PACKET', 'syncRemotePptLocalOnly');
  return uiData(await remotePptOperation(args));
};
