// Experimental Office device sync: a file grant for another computer of the same account, the
// packets it may send (read / save Word and Excel, PowerPoint slides) and the Office 文件
// sidebar that edits shared files on the receiving computer. Part of main.js (see core.js).

// A short-lived lease binds one host-approved file to one peer. Files and paths
// are resolved locally when the lease is issued, never from an incoming packet.
const SYNC_PROTOCOL = 'office-edit/1';
const SYNC_MAX_BYTES = 48 * 1024;
const SYNC_LEASE_MS = 15 * 60 * 1000;
const SYNC_EXPIRED_DISPLAY_MS = 10 * 60 * 1000;
const SYNC_INBOX_TIMEOUT_MS = 10000;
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
// Word and Excel in the Office 文件 sidebar. The older read / save actions stay for the AI tool.
const DOC_SYNC_METHODS = {
  'doc-state': 'doc/state', 'doc-unit': 'doc/unit', 'doc-save': 'doc/save', 'doc-undo': 'doc/undo',
};
const SHARED_KINDS = new Set(['ppt', 'doc']);
const DOC_UNIT = /^[A-Za-z0-9_.:-]{1,32}$/;
const DOC_RANGE = /^[A-Za-z0-9:$]{1,32}$/;
const DOC_UNDO = /^[a-f0-9]{20}$/;
const syncLeases = new Map();
const expiredSyncShares = new Map();
const receivedSyncShares = new Map();
let syncInboxRequest = null;
const syncContexts = new Map();
const MAX_SYNC_CONTEXTS = 256;
let syncBlockSequence = 0;
let syncShareSequence = 0;
try {
  const stored = JSON.parse(localStorage.getItem(PPT_GRANT_STORAGE_KEY) || '[]');
  for (const [id, lease] of stored) {
    if (syncLeases.size >= SYNC_MAX_LEASES) break;
    if (SHARED_KINDS.has(lease?.kind) && lease.expiresAt > Date.now() && SYNC_TICKET.test(id) && SYNC_DEVICE.test(lease.peer)) {
      // A restarted logic page has not observed the source task for these grants.
      syncLeases.set(id, { ...lease, shareSequence: 0, writable: false, writeRevoked: lease.writable === true || lease.writeRevoked === true, images: new Map() });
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
    if (!SHARED_KINDS.has(lease.kind)) continue;
    const { images, ...grant } = lease;
    stored.push([id, grant]);
  }
  localStorage.setItem(PPT_GRANT_STORAGE_KEY, JSON.stringify(stored));
}
function activeLeases() {
  const now = Date.now();
  for (const [id, share] of expiredSyncShares) {
    if (now >= share.expiresAt + SYNC_EXPIRED_DISPLAY_MS) expiredSyncShares.delete(id);
  }
  for (const [id, lease] of syncLeases) {
    if (now < lease.expiresAt) continue;
    syncLeases.delete(id);
    if (lease.peer === SYNC_LOOPBACK || now >= lease.expiresAt + SYNC_EXPIRED_DISPLAY_MS) continue;
    // Keep display metadata only. This map never provides an access context or an image grant.
    expiredSyncShares.set(id, { peer: lease.peer, ...shareSummary(id, lease, true, true) });
    if (expiredSyncShares.size > SYNC_MAX_LEASES * 2) expiredSyncShares.delete(expiredSyncShares.keys().next().value);
  }
  return syncLeases;
}

function syncCanWrite(ctx, workdir) {
  return ctx?.local === true && ctx.readOnly === false && !ctx.archived && !!workdir && ctx.workdir === workdir;
}

function revokeSyncWrite(lease) {
  lease.writable = false;
  lease.writeRevoked = true;
  try { persistPptGrants(); } catch { /* Restored grants are read-only even if this write fails. */ }
}

function observeSyncContext(ctx) {
  if (!ctx?.sessionId) return;
  const previous = syncContexts.get(ctx.sessionId);
  const blockedAt = !previous || !syncCanWrite(ctx, previous.workdir) ? ++syncBlockSequence : previous.blockedAt;
  syncContexts.delete(ctx.sessionId);
  syncContexts.set(ctx.sessionId, { ...ctx, blockedAt, observedAt: Date.now() });
  if (syncContexts.size > MAX_SYNC_CONTEXTS) syncContexts.delete(syncContexts.keys().next().value);
  for (const lease of activeLeases().values()) {
    if (lease.sessionId === ctx.sessionId) currentSyncWriteAccess(lease);
  }
}

function currentSyncWriteAccess(lease) {
  const latest = syncContexts.get(lease.sessionId);
  if (lease.writable && (!latest || Date.now() >= lease.expiresAt || Date.now() - latest.observedAt >= SYNC_LEASE_MS ||
      latest.blockedAt !== lease.blockedAt || !syncCanWrite(latest, lease.access.workdir))) revokeSyncWrite(lease);
  return lease.writable ? latest : null;
}

function syncWriteAccess(lease) {
  const access = currentSyncWriteAccess(lease);
  if (!access) throw syncError('READ_ONLY', lease.writeRevoked ? 'syncGrantNeedsRenewal' : 'syncGrantReadOnly');
  return access;
}

function syncShareWrite(ctx, args, started) {
  const requested = args.writable === true;
  const latest = syncContexts.get(ctx.sessionId);
  const changedDuringShare = requested && (started?.blockedAt !== latest?.blockedAt || !latest);
  const writable = requested && !changedDuringShare && Date.now() - latest.observedAt < SYNC_LEASE_MS &&
    syncCanWrite(ctx, ctx.workdir) && syncCanWrite(latest, ctx.workdir);
  return { writable, writeRevoked: requested && !writable, blockedAt: started?.blockedAt, changedDuringShare };
}

function syncShareNote(args, { writable, writeRevoked, changedDuringShare }) {
  const notes = args.peer === SYNC_LOOPBACK ? [] : [t('syncOpenPptOnPeer')];
  if (writable) notes.push(t('syncWritePolicy'));
  if (writeRevoked) notes.push(t(changedDuringShare ? 'syncSharePermissionChanged' : 'syncGrantNeedsRenewal'));
  if (args.peer !== SYNC_LOOPBACK) notes.push(t('syncShareTellUser'));
  return notes.length ? { note: notes.join(' ') } : {};
}

function syncShareDetails(args, receiver, writable, expiresAt, savesTo) {
  return {
    ...(receiver ? { receiver } : {}),
    mode: writable ? 'editable' : 'read-only',
    expiresInMinutes: Math.max(0, Math.ceil((expiresAt - Date.now()) / 60000)),
    ...(writable && savesTo ? { savesTo } : {}),
    howToOpen: t(args.peer === SYNC_LOOPBACK ? 'syncOpenLoopback' : 'syncOpenPptOnPeer'),
  };
}

function syncContext(ctx, write) {
  if (!ctx?.sessionId || !ctx.workdir || ctx.local !== true) {
    throw syncError('NO_LOCAL_TASK', 'syncNeedsLocalTask');
  }
  if (write && !syncCanWrite(ctx, ctx.workdir)) {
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
      (!['read', 'save', 'page-chunk', 'result-chunk'].includes(data.action) && !Object.hasOwn(PPT_SYNC_METHODS, data.action) &&
       !Object.hasOwn(DOC_SYNC_METHODS, data.action)) ||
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
  const { docId, sessionId } = lease;
  const access = action === 'deck-save' || action === 'deck-undo' ? syncWriteAccess(lease) : lease.access;
  const reply = await worker(PPT_SYNC_METHODS[action], { docId, sessionId, access, slideId, page, baseVersion, changes, undoId });
  if (action === 'deck-state') {
    const writable = Boolean(currentSyncWriteAccess(lease));
    return {
      ...pick(reply, ['name', 'lastSlideId', 'slides', 'size']), docId: share, path: reply.name,
      editing: reply.editing ? t('syncSavedToSourceCopy') : null,
      readOnly: !writable, remote: true, requests: [], history: [],
      undo: writable && reply.undo ? pick(reply.undo, ['id', 'slideId']) : null,
    };
  }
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

async function serveDocSync(lease, data) {
  const { action, unitId, range, baseVersion, edits, undoId } = data;
  if ((action !== 'doc-state' && action !== 'doc-undo' && (typeof unitId !== 'string' || !DOC_UNIT.test(unitId))) ||
      (range !== undefined && (typeof range !== 'string' || !DOC_RANGE.test(range))) ||
      (action === 'doc-save' && (!/^[a-f0-9]{64}$/.test(baseVersion || '') || !Array.isArray(edits) || !edits.length)) ||
      (action === 'doc-undo' && !DOC_UNDO.test(undoId || ''))) {
    throw syncError('INVALID_SYNC_PACKET', 'syncInvalidDocRequest');
  }
  const { docId, sessionId } = lease;
  const access = action === 'doc-save' || action === 'doc-undo' ? syncWriteAccess(lease) : lease.access;
  // The receiving sidebar shows page views with their formatting, like a local file.
  const view = action !== 'doc-undo';
  let reply = await worker(DOC_SYNC_METHODS[action], { docId, sessionId, access, unitId, range, baseVersion, edits, undoId,
    ...(view ? { view: true } : {}), ...(action === 'doc-unit' ? { look: true } : {}) });
  if (data.chunked !== true && action === 'doc-unit' && reply.kind === 'excel' && !range && !syncFits(reply)) {
    // A wide auto-fitted sheet did not fit in one sync packet: fall back to the default A1:J20 window.
    reply = await worker(DOC_SYNC_METHODS[action], { docId, sessionId, access, unitId, range: 'A1:J20', look: true });
  }
  if (data.chunked !== true && action === 'doc-unit' && reply.look && !syncFits(reply)) {
    // Too much to send with the formatting: send the text alone.
    delete reply.look;
    for (const item of reply.items || []) delete item.look;
  }
  if (action === 'doc-state') {
    const writable = Boolean(currentSyncWriteAccess(lease));
    return {
      ...pick(reply, ['name', 'kind', 'lastUnitId', 'units', 'sections']), docId: data.share, path: reply.name,
      editing: reply.editing ? t('syncSavedToSourceCopy') : null,
      readOnly: !writable, remote: true, shared: true, requests: [],
      undo: writable && reply.undo?.id ? pick(reply.undo, ['id', 'unitId']) : null,
    };
  }
  if (action === 'doc-save') return { version: reply.version, editing: reply.editing ? t('syncSourceEditedCopy') : null };
  if (action === 'doc-undo') return { ...pick(reply, ['unitId', 'range', 'version']), editing: reply.editing ? t('syncSourceEditedCopy') : null };
  return reply;
}

/** The folder of a shared file on this computer, as the task shows it ("" for the task folder). */
function folderOf(display) {
  return relativeSyncPath(display)?.split('/').slice(0, -1).join('/').slice(0, 200);
}

function shareSummary(ticket, lease, all, expired = false) {
  const folder = all ? relativeSyncPath(lease.folder)?.slice(0, 200) : undefined;
  return {
    ticket, name: lease.name, expiresAt: lease.expiresAt, readOnly: expired || !currentSyncWriteAccess(lease),
    ...(all ? { kind: lease.kind === 'ppt' ? 'ppt' : lease.editor } : {}),
    ...(folder !== undefined ? { folder } : {}),
    ...(expired ? { expired: true } : {}),
  };
}

/** Shares this computer grants to `peer`; `all` adds Word and Excel for receivers that can edit them. */
function sharedWith(peer, all) {
  const shares = [...activeLeases()].filter(([, lease]) => lease.peer === peer && (lease.kind === 'ppt' || (all && lease.kind === 'doc')))
    .map(([ticket, lease]) => shareSummary(ticket, lease, all));
  if (all) {
    const expired = [...expiredSyncShares.values()].filter((share) => share.peer === peer).sort((a, b) => b.expiresAt - a.expiresAt);
    for (const { peer: _peer, ...share } of expired) {
      if (!syncFits({ ok: true, result: [...shares, share] })) break;
      shares.push(share);
    }
  }
  return shares;
}

// Only the receiver opts into chunked *reads*. Keep the worker's response immutable
// across requests, in memory only, scoped to the grant and its authenticated peer.
const CHUNKED_READS = new Set(['doc-unit', 'doc-state', 'deck-state', 'deck-slide']);
const RESULT_CHARS = 14 * 1024; // JSON inside JSON, up to three UTF-8 bytes per code unit
const RESULT_LIMIT = 1000000; // worker line limit
const resultCache = new WeakMap();

function resultChunk(lease, resultId, offset) {
  const cache = resultCache.get(lease);
  const entry = cache?.get(resultId);
  if (!entry || entry.expiresAt <= Date.now() || !Number.isSafeInteger(offset) ||
      offset < 0 || offset >= entry.json.length || offset % RESULT_CHARS) {
    throw syncError('INVALID_SYNC_PACKET', 'syncInvalidPacket');
  }
  const chunk = entry.json.slice(offset, offset + RESULT_CHARS);
  const next = offset + chunk.length;
  if (next === entry.json.length) cache.delete(resultId);
  return { resultId, offset, chunk, next: next < entry.json.length ? next : null };
}

function fitReadResult(lease, data, result) {
  if (syncFits(result)) return result;
  const json = JSON.stringify(result);
  if (!CHUNKED_READS.has(data.action) || data.chunked !== true || json.length > RESULT_LIMIT) {
    throw syncError('SYNC_RESULT_TOO_LARGE', lease.kind === 'ppt' ? 'syncPptTooLarge' : 'syncSectionTooLarge');
  }
  const cache = resultCache.get(lease) || new Map();
  if (cache.size >= 2) cache.delete(cache.keys().next().value);
  const id = crypto.randomUUID();
  cache.set(id, { json, expiresAt: Date.now() + 120000 });
  resultCache.set(lease, cache);
  return resultChunk(lease, id, 0);
}

async function receiveResult(first, ask) {
  const { resultId } = first;
  let part = first;
  let json = '';
  const invalid = () => syncError('INVALID_SYNC_PACKET', 'syncInvalidPacket');
  if (typeof resultId !== 'string' || !SYNC_TICKET.test(resultId)) throw invalid();
  for (;;) {
    if (part?.resultId !== resultId || part.offset !== json.length || typeof part.chunk !== 'string' ||
        !part.chunk.length || part.chunk.length > RESULT_CHARS || json.length + part.chunk.length > RESULT_LIMIT) throw invalid();
    json += part.chunk;
    if (part.next === null) break;
    if (part.next !== json.length || part.chunk.length !== RESULT_CHARS) throw invalid();
    part = await ask('result-chunk', { resultId, offset: json.length });
  }
  try { return JSON.parse(json); } catch { throw invalid(); }
}

async function serveSyncPacket(peer, data) {
  if (data?.protocol === SYNC_PROTOCOL && ['ppt-inbox', 'inbox'].includes(data.action) && Object.keys(data).length === 2) {
    return sharedWith(peer, data.action === 'inbox');
  }
  validateSyncPacket(data);
  const lease = activeLeases().get(data.share);
  if (!lease && expiredSyncShares.get(data.share)?.peer === peer) throw syncError('SYNC_SHARE_EXPIRED', 'syncShareExpired');
  if (!lease || lease.peer !== peer) throw syncError('SYNC_SHARE_UNAVAILABLE', 'syncGrantUnavailable');
  if (data.action === 'result-chunk') return resultChunk(lease, data.resultId, data.offset);
  if (lease.kind === 'ppt' || Object.hasOwn(DOC_SYNC_METHODS, data.action)) {
    const result = await (lease.kind === 'ppt' ? servePptSync(lease, data) : serveDocSync(lease, data));
    if (CHUNKED_READS.has(data.action) && activeLeases().get(data.share) !== lease) {
      throw syncError('SYNC_SHARE_UNAVAILABLE', 'syncGrantUnavailable');
    }
    return fitReadResult(lease, data, result);
  }
  if (!['read', 'save'].includes(data.action)) throw syncError('INVALID_SYNC_PACKET', 'syncGrantWordExcelOnly');
  const { docId, sessionId } = lease;
  const access = data.action === 'save' ? syncWriteAccess(lease) : lease.access;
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
  const peers = Array.isArray(result.peers) ? result.peers.map((peer) => ({
    ...peer, deviceName: cleanSyncDeviceName(peer?.deviceName, t('syncOtherComputer')),
  })) : result.peers;
  return { result: { ...result, peers, note: t('syncStatusNote') } };
};

MODEL_TOOLS.office_sync_share = async function (msg, args, ctx) {
  requireString(args, 'input');
  requireString(args, 'peer');
  optional(args, 'writable', 'boolean');
  syncContext(ctx, false);
  const started = syncContexts.get(ctx.sessionId);
  const shareSequence = ++syncShareSequence;
  let receiver;
  if (args.peer !== SYNC_LOOPBACK) {
    requireSync();
    const status = await cindy.deviceSync({ op: 'status' });
    if (!status?.ok) syncResponse(status);
    const peer = status.peers?.find((device) => device.deviceId === args.peer);
    if (!peer) throw syncError('SYNC_PEER_UNAVAILABLE', 'syncPeerUnavailable');
    receiver = cleanSyncDeviceName(peer.deviceName, t('syncOtherComputer'));
  }
  const ppt = /\.pptx$/i.test(args.input);
  if (ppt && args.peer === SYNC_LOOPBACK) throw syncError('INVALID_SYNC_PACKET', 'syncPptNeedsPeer');
  const { result: doc } = await callWorker(msg, ppt ? 'deck/open' : 'doc/open', {
    input: args.input, sessionId: ctx.sessionId, ctx, includeSaveTarget: args.writable === true,
  });
  const kind = ppt ? 'ppt' : 'doc';
  const leases = activeLeases();
  // Opening the same source concurrently may return two index records. Use the normalized
  // path returned by the worker as well as the record ID to recognize the same file.
  const existing = [...leases].find(([, lease]) => lease.kind === kind && lease.peer === args.peer && lease.sessionId === ctx.sessionId &&
    (lease.docId === doc.docId || (lease.file === doc.path && lease.access.workdir === ctx.workdir)));
  const result = { name: doc.name, kind: ppt ? 'ppt' : doc.kind, ...(!ppt ? { units: doc.units } : {}) };
  if (existing && existing[1].shareSequence > shareSequence) {
    // No lease was allocated by the old call. The worker's open record is a shared task
    // cache entry, not lease-owned state, and may also be in use by an editor.
    const [id, lease] = existing;
    const writable = Boolean(currentSyncWriteAccess(lease));
    return { result: { ...result, share_id: id, expiresAt: lease.expiresAt,
      writable, ...syncShareDetails(args, receiver, writable, lease.expiresAt, lease.savesTo),
      note: [t('syncShareSuperseded'), syncShareNote(args, { writable }).note].filter(Boolean).join(' ') } };
  }
  if (!existing && leases.size >= SYNC_MAX_LEASES) throw syncError('SYNC_LIMIT', 'syncTooManyGrants');

  const grant = syncShareWrite(ctx, args, started);
  const savesTo = grant.writable && doc.saveTo?.name;
  const id = crypto.randomUUID();
  const expiresAt = Date.now() + SYNC_LEASE_MS;
  if (existing) leases.delete(existing[0]);
  leases.set(id, { kind, ...(ppt ? { images: new Map() } : { editor: doc.kind }), peer: args.peer, name: doc.name,
    folder: folderOf(doc.path), file: doc.path, shareSequence, ...grant, docId: doc.docId,
    sessionId: ctx.sessionId, access: ctx, expiresAt, ...(savesTo ? { savesTo } : {}) });
  try { persistPptGrants(); } catch (error) {
    leases.delete(id);
    if (existing) leases.set(...existing);
    throw error;
  }
  return { result: { ...result, share_id: id, expiresAt, writable: grant.writable,
    ...syncShareDetails(args, receiver, grant.writable, expiresAt, savesTo), ...syncShareNote(args, grant) } };
};

MODEL_TOOLS.office_sync_revoke = async function (_msg, args, ctx) {
  requireString(args, 'share_id');
  syncContext(ctx, false);
  const lease = activeLeases().get(args.share_id);
  if (lease?.sessionId !== ctx.sessionId) return { result: { revoked: false } };
  syncLeases.delete(args.share_id);
  if (SHARED_KINDS.has(lease.kind)) {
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

async function requestSyncInbox(peer) {
  let timer;
  let timedOut = false;
  const timeout = new Promise((_, reject) => {
    timer = setTimeout(() => {
      timedOut = true;
      reject(syncError('SYNC_INBOX_TIMEOUT', 'syncInboxUnavailable'));
    }, SYNC_INBOX_TIMEOUT_MS);
  });
  const ask = (action) => requestSync(peer, { protocol: SYNC_PROTOCOL, action }, true);
  try {
    // PowerPoint-only senders reject this exact packet with INVALID_SYNC_PACKET.
    const inbox = ask('inbox').catch((error) => {
      if (!timedOut && error.code === 'INVALID_SYNC_PACKET') return ask('ppt-inbox');
      throw error;
    });
    return await Promise.race([inbox, timeout]);
  } finally {
    clearTimeout(timer);
  }
}

async function remotePptInbox() {
  requireSync();
  const status = await cindy.deviceSync({ op: 'status' });
  if (!status?.ok) syncResponse(status);
  if (status.online === false) throw syncError('SYNC_OFFLINE', 'syncOffline');
  const peers = (status.peers || []).filter((peer) => SYNC_DEVICE.test(peer?.deviceId));
  const approved = new Set(peers.map((peer) => peer.deviceId));
  for (const peer of receivedSyncShares.keys()) if (!approved.has(peer)) receivedSyncShares.delete(peer);
  const results = await Promise.all(peers.map(async (peer) => {
    const shares = await requestSyncInbox(peer.deviceId).catch(() => null);
    const now = Date.now();
    const device = cleanSyncDeviceName(peer.deviceName, t('syncOtherComputer'));
    const previous = (receivedSyncShares.get(peer.deviceId) || [])
      .filter((share) => share.expiresAt + SYNC_EXPIRED_DISPLAY_MS > now);
    if (!Array.isArray(shares)) {
      const docs = previous.map((share) => {
        const expired = share.expired || share.expiresAt <= now;
        return { ...share, device, path: `${share.name} · ${device}`, stale: true,
          expired, readOnly: expired || share.readOnly, editable: !expired };
      });
      receivedSyncShares.set(peer.deviceId, docs);
      return { docs, failedPeer: peer.deviceId };
    }
    const received = shares.filter((share) => SYNC_TICKET.test(share?.ticket || '') && typeof share.name === 'string' &&
      Number.isFinite(share.expiresAt) && share.expiresAt + SYNC_EXPIRED_DISPLAY_MS > now &&
      [undefined, 'ppt', 'word', 'excel'].includes(share.kind)).map((share) => {
      const folder = relativeSyncPath(share.folder)?.slice(0, 200);
      const expired = share.expired === true || share.expiresAt <= now;
      return {
        docId: share.ticket, name: share.name, path: `${share.name} · ${device}`,
        peer: peer.deviceId, expiresAt: share.expiresAt, device,
        expired, readOnly: expired || share.readOnly !== false,
        ...(folder !== undefined ? { folder } : {}),
        ...(share.kind === 'word' || share.kind === 'excel' ? { kind: share.kind, editor: share.kind } : {}),
      };
    });
    const listed = new Set(received.map((share) => share.docId));
    // Older senders remove a ticket at expiry. Keep already seen items for the same brief display window.
    for (const share of previous) {
      if (!listed.has(share.docId) && share.expiresAt <= now) {
        received.push({ ...share, device, path: `${share.name} · ${device}`, expired: true, readOnly: true, stale: false });
      }
    }
    const docs = received.map((share) => ({ ...share, editable: !share.expired }));
    receivedSyncShares.set(peer.deviceId, docs);
    return { docs };
  }));
  const docs = results.flatMap((entry) => entry.docs).sort((a, b) => b.expiresAt - a.expiresAt);
  const failedPeers = results.map((entry) => entry.failedPeer).filter(Boolean);
  return { docs, current: docs.find((doc) => !doc.expired)?.docId ?? null, refreshFailed: failedPeers.length > 0, failedPeers };
}

async function remotePptOperation(args) {
  const { op, ticket, sourceDeviceId } = args;
  if (op === 'state') {
    if (!syncInboxRequest) syncInboxRequest = remotePptInbox().finally(() => { syncInboxRequest = null; });
    return syncInboxRequest;
  }
  if (!SYNC_TICKET.test(ticket || '') || !SYNC_DEVICE.test(sourceDeviceId || '') ||
      (!Object.hasOwn(PPT_SYNC_METHODS, op) && !Object.hasOwn(DOC_SYNC_METHODS, op))) {
    throw syncError('INVALID_SYNC_PACKET', 'syncInvalidRemotePptRequest');
  }
  const listed = receivedSyncShares.get(sourceDeviceId)?.find((share) => share.docId === ticket);
  if (listed && (listed.expired || listed.expiresAt <= Date.now())) throw syncError('SYNC_SHARE_EXPIRED', 'syncShareExpired');
  const ask = (action, fields) => {
    const packet = { protocol: SYNC_PROTOCOL, action, share: ticket, ...(CHUNKED_READS.has(action) ? { chunked: true } : {}), ...fields };
    validateSyncPacket(packet);
    return requestSync(sourceDeviceId, packet, true);
  };
  const reply = await ask(op, pick(args, ['slideId', 'baseVersion', 'changes', 'page', 'undoId', 'unitId', 'range', 'edits']));
  if (CHUNKED_READS.has(op) && reply?.resultId !== undefined) return receiveResult(reply, ask);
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
  // The global panel calls without a task; the editor tab calls from a task on this computer.
  if (ctx?.sessionId && ctx.local !== true) throw syncError('INVALID_SYNC_PACKET', 'syncRemotePptLocalOnly');
  return uiData(await remotePptOperation(args));
};
