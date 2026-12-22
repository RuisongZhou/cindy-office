'use strict';
// Device sync test: two copies of the built main.js stand in for two computers. The source one
// shares Word, Excel and PowerPoint files from a task; the receiving one lists them and edits
// them the way the Office Editor sidebar does (office_remote_ppt_ui). Packets travel through a
// stand-in for cindy.deviceSync; the source's worker calls reach the real node/worker.cjs.
//   node scripts/build.cjs && node test/sync.cjs

const { spawn } = require('node:child_process');
const fs = require('node:fs');
const os = require('node:os');
const path = require('node:path');
const readline = require('node:readline');
const vm = require('node:vm');

const ROOT = path.join(__dirname, '..');
const sandbox = fs.mkdtempSync(path.join(os.tmpdir(), 'office-kit-sync-'));
for (const dir of ['home', 'tmp', 'work']) fs.mkdirSync(path.join(sandbox, dir));
const work = fs.realpathSync(path.join(sandbox, 'work'));
for (const name of fs.readdirSync(path.join(__dirname, 'fixtures'))) fs.copyFileSync(path.join(__dirname, 'fixtures', name), path.join(work, name));

const child = spawn(process.execPath, [path.join(ROOT, 'node', 'worker.cjs')], {
  env: { ...process.env, OFFICE_KIT_NO_MSOFFICE: '1', HOME: path.join(sandbox, 'home'), TMPDIR: path.join(sandbox, 'tmp') }, stdio: ['pipe', 'pipe', 'inherit'],
});
const pending = new Map();
let rpcId = 0;
readline.createInterface({ input: child.stdout }).on('line', (line) => {
  const msg = JSON.parse(line);
  if (pending.has(msg.id)) { pending.get(msg.id)({ ok: true, result: msg.result }); pending.delete(msg.id); }
});
const nodeRequest = ({ method, params }) => new Promise((resolve) => {
  pending.set(++rpcId, resolve);
  child.stdin.write(JSON.stringify({ jsonrpc: '2.0', id: rpcId, method, params }) + '\n');
});

const SOURCE = 'a'.repeat(64);
const RECEIVER = 'b'.repeat(64);
const SECOND_SOURCE = 'c'.repeat(64);
const computers = {};
const replies = new Map();
let syncId = 0;
let timeOffset = 0;
let pauseSourceOpen = null;
let legacySender = false;
let namesAvailable = true;
let deviceLabel = 'Other';
let extraPeer = false;
let ignoreSlowInbox = false;
let inboxIntercept;
let openDisplay;
let workerRequests = 0;

async function deliverPacket(from, to, data) {
  const requestId = `r${++syncId}`;
  const answer = new Promise((resolve) => replies.set(requestId, resolve));
  computers[to].onHostMessage({ type: 'device-sync-request', requestId, peer: from, data: JSON.parse(JSON.stringify(data)) });
  try { return await answer; } finally { replies.delete(requestId); }
}

function computer(deviceId, peerId) {
  const results = new Map();
  const store = new Map();
  const self = { results, onHostMessage: null };
  const cindy = {
    request: async () => ({ ok: true, context: { uiLocale: 'en' } }),
    node: { request: async (request) => {
      workerRequests++;
      if (deviceId === SOURCE && pauseSourceOpen && request.method === 'doc/open') {
        const pause = pauseSourceOpen;
        pauseSourceOpen = null;
        await pause();
      }
      const reply = await nodeRequest(request);
      if (openDisplay !== undefined && request.method === 'doc/open') {
        return { ...reply, result: { ...reply.result, result: { ...reply.result.result, path: openDisplay } } };
      }
      return reply;
    } },
    send: async (message) => results.get(message.callId)(message),
    onHostMessage: (fn) => { self.onHostMessage = fn; },
    taskView: async () => ({ ok: true }),
    deviceSync: async (req) => {
      if (req.op === 'status') return { ok: true, online: true,
        peers: [{ deviceId: peerId, ...(namesAvailable ? { deviceName: deviceLabel } : {}) },
          ...(extraPeer && deviceId === RECEIVER ? [{ deviceId: SECOND_SOURCE, deviceName: 'Second' }] : [])] };
      if (req.op === 'reply') {
        const data = legacySender && deviceId === SOURCE && Array.isArray(req.data.result)
          ? { ...req.data, result: req.data.result.filter((item) => item.expiresAt > Date.now() + timeOffset)
            .map(({ ticket, name, expiresAt, kind }) => ({ ticket, name, expiresAt, kind })) } : req.data;
        replies.get(req.requestId)({ ok: true, data: JSON.parse(JSON.stringify(data)) });
        return { ok: true };
      }
      if (req.op === 'request') {
        // Packets cross the wire as JSON, like the real channel.
        const intercepted = inboxIntercept?.(req);
        if (intercepted) return intercepted;
        return deliverPacket(deviceId, req.peer, req.data);
      }
      return { ok: false, errorCode: 'UNKNOWN' };
    },
  };
  vm.runInContext(fs.readFileSync(path.join(ROOT, 'main.js'), 'utf8'), vm.createContext({
    cindy, console, clearTimeout, TextEncoder, crypto: globalThis.crypto,
    setTimeout: (fn, delay) => setTimeout(fn, ignoreSlowInbox && delay === 10000 ? 25 : delay),
    Date: class extends Date { static now() { return Date.now() + timeOffset; } },
    BroadcastChannel: class {
      constructor(name) { if (name === 'office-kit-remote-ppt') self.channel = this; }
      postMessage(msg) { if (msg.type === 'result') self.panelReply?.(msg); }
    },
    localStorage: { getItem: (k) => store.get(k) ?? null, setItem: (k, v) => store.set(k, String(v)) },
  }), { filename: 'main.js' });
  computers[deviceId] = self;
  return self;
}

const source = computer(SOURCE, RECEIVER);
const receiver = computer(RECEIVER, SOURCE);
const session = { session_id: 'sync', workdir: work, workdir_is_local: true, workdir_is_read_only: false };
let callId = 0;
let failures = 0;

async function call(on, label, name, args, expectError = false) {
  const id = `c${++callId}`;
  const reply = await new Promise((resolve) => {
    on.results.set(id, resolve);
    on.onHostMessage({ type: 'tool-call', callId: id, tool: name, args });
  });
  const failed = !reply.ok || Boolean(reply.result && reply.result.isError);
  const ok = failed === expectError;
  if (!ok) failures++;
  console.log(`${ok ? 'ok  ' : 'FAIL'} ${label}${ok ? '' : ` -> ${JSON.stringify(reply).slice(0, 400)}`}`);
  const r = reply.result || {};
  return r.structuredContent || r;
}
const share = (label, input, writable) => call(source, label, 'office_sync_share', { input, peer: RECEIVER, writable, session_context: session });
// The sidebar's transport adds the ticket and the device it came from.
const panel = (label, op, fields, expectError) => call(receiver, label, 'office_remote_ppt_ui', { op, ...fields }, expectError);
function check(label, ok, detail) {
  if (!ok) failures++;
  console.log(`${ok ? 'ok  ' : 'FAIL'} ${label}${ok || detail === undefined ? '' : ` -> ${JSON.stringify(detail).slice(0, 400)}`}`);
}

async function document(input, kind, value) {
  const granted = await share(`${input}: share`, input, true);
  check(`${input}: editable share reports receiver, mode, expiry, destination and instructions`,
    granted.receiver === 'Other' && granted.mode === 'editable' && granted.expiresInMinutes === 15 &&
    granted.savesTo === input.replace(/\.(docx|xlsx)$/, '.edited.$1') && /right sidebar/i.test(granted.howToOpen || '') &&
    /tell the user/i.test(granted.note || ''), granted);
  const list = await panel(`${input}: listed`, 'state', {});
  const entry = list.docs.find((d) => d.docId === granted.share_id);
  check(`${input}: listed as ${kind}`, entry && entry.editor === kind && entry.peer === SOURCE, list);
  check(`${input}: names its folder on the source computer`, entry && entry.folder === '' && entry.device === 'Other', entry);
  const at = { ticket: granted.share_id, sourceDeviceId: SOURCE };
  const state = await panel(`${input}: state`, 'doc-state', at);
  check(`${input}: state is remote and writable`, state.remote === true && state.readOnly === false && state.kind === kind && state.units.length > 0, state);
  const unit = await panel(`${input}: read section`, 'doc-unit', { ...at, unitId: state.lastUnitId, ...(kind === 'excel' ? { range: 'A1:J20' } : {}) });
  if (kind === 'word') {
    check(`${input}: remote page view carries formatting`, Boolean(state.sections && unit.look && unit.look.page && unit.items[0].look), { sections: state.sections, look: unit.look });
  } else if (kind === 'excel') {
    check(`${input}: remote spreadsheet view carries formatting`, Boolean(unit.look && unit.look.styles.length && unit.look.freeze?.r === 1), unit.look);
  }
  const item = unit.items.find((i) => i.editable);
  const edit = { ...at, unitId: unit.id, ...(unit.range ? { range: unit.range } : {}), baseVersion: unit.version, edits: [{ id: item.id, value }] };
  const saved = await panel(`${input}: save`, 'doc-save', edit);
  check(`${input}: saved to the source's copy`, typeof saved.version === 'string' && Boolean(saved.editing), saved);
  await panel(`${input}: stale save refused`, 'doc-save', edit, true);
  const after = await panel(`${input}: state after save`, 'doc-state', at);
  check(`${input}: undo offered`, Boolean(after.undo && after.undo.id), after.undo);
  await panel(`${input}: undo of another change refused`, 'doc-undo', { ...at, undoId: 'f'.repeat(20) }, true);
  await panel(`${input}: undo`, 'doc-undo', { ...at, undoId: after.undo.id });
  const fresh = await panel(`${input}: read again`, 'doc-unit', { ...at, unitId: unit.id, ...(unit.range ? { range: unit.range } : {}) });
  check(`${input}: undo restored the value`, fresh.items.find((i) => i.id === item.id).value === item.value, fresh.items.find((i) => i.id === item.id));
  // Formatting travels the same way: runs for a paragraph, a style for a cell.
  const formatting = kind === 'word' ? { runs: [{ text: item.value, b: true, sz: 12 }] } : { style: { b: true, ha: 'center' } };
  const formatted = await panel(`${input}: save formatting from the other computer`, 'doc-save',
    { ...edit, baseVersion: fresh.version, edits: [{ id: item.id, value: item.value, ...formatting }] });
  check(`${input}: formatting saved to the source's copy`, typeof formatted.version === 'string' && Boolean(formatted.editing), formatted);
  await panel(`${input}: formatting undo`, 'doc-undo', { ...at, undoId: (await panel(`${input}: state before undo`, 'doc-state', at)).undo.id });
  await panel(`${input}: AI request refused`, 'doc-ask', { ...at, unitId: unit.id }, true);
  return granted.share_id;
}

async function recovery(ppt, deck) {
  const at = { ticket: ppt.share_id, sourceDeviceId: SOURCE };
  const slideId = deck.slides[0].slideId;
  const slide = await panel('pptx: read slide', 'deck-slide', { ...at, slideId });
  const page = await panel('pptx: render through device sync', 'page', { ...at, page: 1 });
  check('pptx: actual slide image', page.image?.data?.length > 0 && page.image.mimeType);
  const shape = slide.shapes.find(s => s.editable);
  let deliveries = 0;
  inboxIntercept = async req => {
    if (req.data.action !== 'deck-save') return deliverPacket(RECEIVER, SOURCE, req.data);
    deliveries++;
    await deliverPacket(RECEIVER, SOURCE, req.data);
    return { ok: false, errorCode: 'SYNC_RESULT_UNKNOWN' };
  };
  const failure = await panel('pptx: drop reply after saving', 'deck-save', { ...at, slideId, baseVersion: slide.version,
    changes: [{ shapeId: shape.id, paragraphs: shape.paragraphs.map(() => 'Remote edit') }] }, true);
  inboxIntercept = undefined;
  const changed = await panel('pptx: reconnect and read', 'deck-slide', { ...at, slideId });
  check('pptx: one delivery, saved on source', failure.code === 'SYNC_RESULT_UNKNOWN' && deliveries === 1 &&
    changed.version !== slide.version && changed.shapes.some(s => s.paragraphs.some(p => p.text === 'Remote edit')));
  const state = await panel('pptx: reconcile after lost reply', 'deck-state', at);
  await panel('pptx: remote undo', 'deck-undo', { ...at, undoId: state.undo.id });
  let tries = 0;
  inboxIntercept = () => ++tries === 1 ? { ok: false, errorCode: 'SYNC_CONNECTING' } : null;
  const connected = await panel('reconnect: first inbox after key negotiation', 'state', {});
  inboxIntercept = undefined;
  check('reconnect: did not wait for the next polling cycle', tries === 2 && !connected.refreshFailed);
}

async function largeReply() {
  const zip = require('../node/lib/zip.cjs');
  const entries = zip.parse(fs.readFileSync(path.join(work, 'sample-report.docx')));
  const part = 'word/document.xml';
  const paragraph = '测试😄'.repeat(400);
  const xml = zip.inflate(entries.find(e => e.name === part)).toString().replace(/<w:body>/,
    '<w:body>' + ('<w:p><w:r><w:t>' + paragraph + '</w:t></w:r></w:p>').repeat(20));
  fs.writeFileSync(path.join(work, 'large.docx'), zip.build(entries, new Map([[part, Buffer.from(xml)]])));
  const grant = await share('large Word: share', 'large.docx', false);
  const at = { ticket: grant.share_id, sourceDeviceId: SOURCE };
  const state = await panel('large Word: state', 'doc-state', at);
  const fields = { ...at, unitId: state.lastUnitId };
  let chunks = 0;
  inboxIntercept = req => { if (req.data.action === 'result-chunk') chunks++; };
  const result = await panel('large Word: read formatted unit', 'doc-unit', fields);
  inboxIntercept = undefined;
  check('large Word: bounded chunks preserve unicode and formatting', chunks > 0 && result.items?.[0]?.value === paragraph &&
    !!result.look && Buffer.byteLength(JSON.stringify(result)) > 48 * 1024);
  const legacy = await deliverPacket(RECEIVER, SOURCE, { protocol: 'office-edit/1', action: 'doc-unit', unitId: fields.unitId, share: at.ticket });
  check('large Word: legacy reader gets the original error', legacy.data.code === 'SYNC_RESULT_TOO_LARGE');
  if (!chunks) return;
  inboxIntercept = async req => {
    const answer = await deliverPacket(RECEIVER, SOURCE, req.data);
    if (req.data.action === 'result-chunk') answer.data.result.offset++;
    return answer;
  };
  await panel('large Word: reject out-of-order data', 'doc-unit', fields, true);
  inboxIntercept = undefined;
  const packet = { protocol: 'office-edit/1', action: 'doc-unit', unitId: fields.unitId, share: at.ticket, chunked: true };
  const { data: { result: first } } = await deliverPacket(RECEIVER, SOURCE, packet);
  const continuation = { protocol: packet.protocol, action: 'result-chunk', share: at.ticket, resultId: first.resultId, offset: first.next };
  const wrong = await deliverPacket(SECOND_SOURCE, SOURCE, continuation);
  await call(source, 'large Word: revoke mid-transfer', 'office_sync_revoke', { share_id: at.ticket, session_context: session });
  const revoked = await deliverPacket(RECEIVER, SOURCE, continuation);
  check('large Word: chunks require the same peer and an active lease', !wrong.data.ok && !revoked.data.ok);
}

async function observedWriteRevocation() {
  const grant = await share('revocation: share Word', 'sample-report.docx', true);
  const doc = { ticket: grant.share_id, sourceDeviceId: SOURCE };
  const state = await panel('revocation: Word state', 'doc-state', doc);
  const unit = await panel('revocation: Word unit', 'doc-unit', { ...doc, unitId: state.lastUnitId });
  const item = unit.items.find((entry) => entry.editable);
  await call(source, 'revocation: observe a read-only source', 'office_sync_status', {
    session_context: { ...session, workdir_is_read_only: true },
  });
  const wordDenied = await panel('revocation: Word save refused', 'doc-save', {
    ...doc, unitId: unit.id, baseVersion: unit.version, edits: [{ id: item.id, value: 'Blocked edit' }],
  }, true);
  check('revocation: Word save asks to share again', wordDenied.code === 'READ_ONLY' && /share the file again/i.test(wordDenied.message));
  await call(source, 'revocation: source becomes writable again', 'office_sync_status', { session_context: session });
  const wordReadOnly = await panel('revocation: Word state after permission recovers', 'doc-state', doc);
  check('revocation: the old Word grant stays read-only', wordReadOnly.readOnly === true);

  const ppt = await share('revocation: share PPT', 'deck.pptx', true);
  const at = { ticket: ppt.share_id, sourceDeviceId: SOURCE };
  const deck = await panel('revocation: PPT state', 'deck-state', at);
  const slide = await panel('revocation: PPT slide', 'deck-slide', { ...at, slideId: deck.slides[0].slideId });
  const shape = slide.shapes.find((entry) => entry.editable);
  const changes = [{ shapeId: shape.id, paragraphs: shape.paragraphs.map((p, i) => i === 0 ? 'Changed' : p.text) }];
  await panel('revocation: PPT save before workdir changes', 'deck-save', { ...at, slideId: slide.slideId, baseVersion: slide.version, changes });
  const saved = await panel('revocation: PPT undo state', 'deck-state', at);
  await call(source, 'revocation: observe a different source directory', 'office_sync_status', {
    session_context: { ...session, workdir: sandbox },
  });
  const pptDenied = await panel('revocation: PPT undo refused', 'deck-undo', { ...at, undoId: saved.undo.id }, true);
  check('revocation: PPT undo asks to share again', pptDenied.code === 'READ_ONLY' && /share the file again/i.test(pptDenied.message));
  const pptReadOnly = await panel('revocation: PPT state after workdir changes', 'deck-state', at);
  check('revocation: PPT state is read-only with no undo', pptReadOnly.readOnly === true && pptReadOnly.undo === null);

  const unconfirmed = await call(source, 'revocation: share without a known write permission', 'office_sync_share', {
    input: 'budget.xlsx', peer: RECEIVER, writable: true, session_context: { ...session, workdir_is_read_only: undefined },
  });
  check('revocation: unknown write permission grants read access only', unconfirmed.writable === false && !!unconfirmed.share_id);
}

async function sharePausedAtOpen(label) {
  let release;
  const paused = new Promise((resolve) => {
    pauseSourceOpen = () => new Promise((resume) => { release = resume; resolve(); });
  });
  const shareResult = share(label, 'sample-report.docx', true);
  await paused;
  return { release, shareResult };
}

async function sharingRaces() {
  const pendingShare = await sharePausedAtOpen('in flight: share across a transient read-only observation');
  try {
    await call(source, 'in flight: observe read-only', 'office_sync_status', {
      session_context: { ...session, workdir_is_read_only: true },
    });
    await call(source, 'in flight: observe write permissions return', 'office_sync_status', { session_context: session });
  } finally { pendingShare.release(); }
  const denied = await pendingShare.shareResult;
  check('in flight: grant stays read-only despite write permissions returning',
    denied.writable === false && /changed while sharing/i.test(denied.note));
  check('in flight: result reports the downgraded mode and omits the editing destination',
    denied.mode === 'read-only' && !Object.hasOwn(denied, 'savesTo'));

  const oldShare = await sharePausedAtOpen('ordering: older share finishes last');
  let newer;
  try {
    await call(source, 'ordering: observe read-only', 'office_sync_status', {
      session_context: { ...session, workdir_is_read_only: true },
    });
    // This tool call also gives the source a new writable observation.
    newer = await share('ordering: newer share finishes first', 'sample-report.docx', true);
  } finally { oldShare.release(); }
  const old = await oldShare.shareResult;
  const shares = await panel('ordering: list after older share finished', 'state', {});
  const current = shares.docs.filter((entry) => entry.name === 'sample-report.docx');
  check('ordering: the newer writable ticket survives the older completion',
    newer.writable === true && old.share_id === newer.share_id && /newer share/i.test(old.note) &&
    current.length === 1 && current[0].docId === newer.share_id && current[0].readOnly === false);

  const agingShare = await sharePausedAtOpen('expiration: start share before observations age out');
  timeOffset += 14 * 60 * 1000;
  agingShare.release();
  const aged = await agingShare.shareResult;
  const at = { ticket: aged.share_id, sourceDeviceId: SOURCE };
  timeOffset += 2 * 60 * 1000;
  const list = await panel('expiration: shared list', 'state', {});
  const entry = list.docs.find((record) => record.docId === aged.share_id);
  const state = await panel('expiration: shared state', 'doc-state', at);
  timeOffset += 15 * 60 * 1000;
  const expired = await panel('expiration: list after the lease expires', 'state', {});
  check('expiration: the share is read-only after observations age out and then becomes display-only',
    aged.writable === true && entry?.readOnly === true && state.readOnly === true &&
      expired.docs.some((record) => record.docId === aged.share_id && record.expired && !record.editable));
}

async function discovery() {
  const status = await call(source, 'discovery: English status', 'office_sync_status', {});
  check('discovery: status keeps peers and explains all prerequisites in English',
    status.peers?.[0]?.deviceId === RECEIVER && /same source.*device sync enabled.*approval.*office_sync_share/i.test(status.note || ''), status);

  await source.onHostMessage({ type: 'host-context-changed', context: { uiLocale: 'zh-CN' } });
  const chinese = await call(source, 'discovery: Chinese status', 'office_sync_status', {});
  const read = await share('discovery: default share in Chinese', 'sample-report.docx', undefined);
  check('discovery: Chinese status and share explain the same workflow',
    /同一来源.*设备同步.*批准.*office_sync_share/.test(chinese.note || '') &&
    /右侧栏.*本机任务.*右键.*最上方/.test(read.howToOpen || '') && /接收电脑.*文件.*权限模式.*到期时间.*打开方式/.test(read.note || ''), { chinese, read });
  await source.onHostMessage({ type: 'host-context-changed', context: { uiLocale: 'en' } });
  check('discovery: omitted writable defaults to read-only and omits the destination',
    read.writable === false && read.mode === 'read-only' && read.receiver === 'Other' &&
    read.expiresInMinutes === 15 && !Object.hasOwn(read, 'savesTo'), read);

  const unseen = await share('discovery: writable share not yet listed', 'budget.xlsx', true);
  timeOffset += 16 * 60 * 1000;
  const afterExpiry = await panel('discovery: first list after expiry', 'state', {});
  const expired = afterExpiry.docs.find((item) => item.docId === unseen.share_id);
  check('discovery: source lists an expired share as a display-only entry even before the receiver has seen it',
    expired?.expired === true && expired.readOnly === true && expired.editable === false && !afterExpiry.current, afterExpiry);
  const at = { ticket: unseen.share_id, sourceDeviceId: SOURCE };
  const denied = await panel('discovery: expired open refused', 'doc-state', at, true);
  const save = await panel('discovery: expired save refused', 'doc-save', { ...at, unitId: 'sheet1', baseVersion: 'a'.repeat(64), edits: [{ id: 'A1', value: 'expired' }] }, true);
  check('discovery: expired open and save both direct the user to the source task',
    [denied, save].every((reply) => reply.code === 'SYNC_SHARE_EXPIRED' && /share the file again.*source task/i.test(reply.message)),
    { denied, save });
  timeOffset += 10 * 60 * 1000;
  const gone = await panel('discovery: list past the expiry display window', 'state', {});
  check('discovery: retained expired entries age out', Boolean(expired) && !gone.docs.some((item) => item.docId === unseen.share_id), gone);

  legacySender = true;
  namesAvailable = false;
  const legacy = await share('discovery: share with no host device name', 'deck.pptx', true);
  check('discovery: editable PPT names the existing edited copy and uses a fallback receiver name',
    legacy.mode === 'editable' && /^deck\.edited(?: \(\d+\))?\.pptx$/.test(legacy.savesTo || '') && legacy.receiver === 'Another computer', legacy);
  const list = await panel('discovery: legacy sender omits optional fields', 'state', {});
  const oldRecord = list.docs.find((item) => item.docId === legacy.share_id);
  check('discovery: legacy entries still list, with a fallback device name and conservative badge',
    oldRecord?.device === 'Another computer' && oldRecord.readOnly === true && oldRecord.expired === false && oldRecord.editable === true, oldRecord);
  const oldState = await panel('discovery: legacy entry opens', 'deck-state', { ticket: legacy.share_id, sourceDeviceId: SOURCE });
  check('discovery: a legacy entry with fallback metadata opens the authoritative state',
    oldRecord?.device === 'Another computer' && oldState.remote === true, oldState);
  timeOffset += 16 * 60 * 1000;
  const oldExpired = await panel('discovery: legacy sender drops expired entry', 'state', {});
  check('discovery: a seen legacy ticket remains visible as expired',
    oldExpired.docs.some((item) => item.docId === legacy.share_id && item.expired && !item.editable), oldExpired);
  legacySender = false;
  namesAvailable = true;
}

async function panelPresentation() {
  const window = {};
  let now = 100;
  vm.runInNewContext(fs.readFileSync(path.join(ROOT, 'ui', 'shared', 'remote-ppt.js'), 'utf8'),
    { window, Date: { now: () => now } });
  const entry = { docId: 'one', peer: SOURCE, expiresAt: 60101, readOnly: false };
  const describeOfficeShare = window.describeOfficeShare || (() => ({}));
  check('panel: rounds minutes up and uses explicit permissions for badges',
    describeOfficeShare(entry).minutes === 2 && describeOfficeShare(entry).mode === 'editable' &&
    describeOfficeShare({ ...entry, readOnly: true }).mode === 'read-only' &&
    describeOfficeShare({ ...entry, readOnly: undefined }).mode === 'read-only');
  let operations = 0;
  const transport = window.createRemotePptTransport(async ({ op }) => {
    if (op === 'state') return { docs: [entry] };
    operations++;
  }, () => new Error('expired'));
  await transport('state', {});
  await transport('doc-state', { docId: entry.docId });
  now = entry.expiresAt;
  const expired = describeOfficeShare(entry);
  const blocked = await transport('doc-state', { docId: entry.docId }).then(() => false, (error) => error.message === 'expired');
  check('panel: entry stays visible at expiry and transport blocks it without a file request',
    expired.visible && expired.expired && expired.mode === 'expired' && expired.minutes === 0 && blocked && operations === 1);
  now += 10 * 60 * 1000;
  check('panel: hides old expiry entries', describeOfficeShare(entry).visible === false);
}

async function partialRefresh() {
  const grant = await share('refresh: create a share on the first peer', 'sample-report.docx', false);
  const ticket = 'a'.repeat(8) + '-aaaa-aaaa-aaaa-' + 'a'.repeat(12);
  const packet = { ticket, name: 'second.pptx', expiresAt: Date.now() + timeOffset + 10 * 60 * 1000 };
  const calls = [];
  let mode = 'reject-legacy';
  let finishSlow;
  extraPeer = true;
  inboxIntercept = (req) => {
    const { peer, data: { action } } = req;
    if (!['inbox', 'ppt-inbox'].includes(action)) return;
    calls.push([peer, action]);
    if (mode === 'all-fail') return { ok: false, errorCode: 'SYNC_OFFLINE' };
    if (peer !== SECOND_SOURCE) return;
    if (mode === 'slow' && action === 'inbox') return new Promise((resolve) => { finishSlow = resolve; });
    if (mode === 'reject-legacy' && action === 'inbox') return { ok: true, data: { ok: false, code: 'INVALID_SYNC_PACKET' } };
    return { ok: true, data: { ok: true, result: [packet] } };
  };
  try {
    const first = await panel('refresh: get both peers', 'state', {});
    check('refresh: legacy refusal alone triggers the PPT inbox fallback',
      first.docs.some((doc) => doc.docId === ticket) &&
      calls.filter(([peer]) => peer === SECOND_SOURCE).map(([, action]) => action).join(',') === 'inbox,ppt-inbox' &&
      first.refreshFailed === false);
    calls.length = 0;
    mode = 'slow';
    ignoreSlowInbox = true;
    const refresh = panel('refresh: one peer times out', 'state', {});
    // On the baseline there is no deadline. Release its pending request after measuring.
    let watchdog;
    const timely = await Promise.race([refresh, new Promise((resolve) => { watchdog = setTimeout(() => resolve(null), 500); })]);
    clearTimeout(watchdog);
    finishSlow?.({ ok: false, errorCode: 'SYNC_OFFLINE' });
    const partial = await refresh;
    check('refresh: one slow peer is bounded and its previous valid share is stale, while the other peer stays fresh',
      timely && partial.refreshFailed && partial.docs.some((doc) => doc.docId === grant.share_id && !doc.stale) &&
      partial.docs.some((doc) => doc.docId === ticket && doc.peer === SECOND_SOURCE && doc.stale && doc.editable), partial);
    check('refresh: timeout does not try the legacy inbox', calls.filter(([peer]) => peer === SECOND_SOURCE).length === 1, calls);
    calls.length = 0;
    mode = 'all-fail';
    const failed = await panel('refresh: all peers fail', 'state', {});
    check('refresh: when every peer fails the inbox preserves both previous routes as stale',
      failed.refreshFailed && failed.docs?.some((doc) => doc.docId === ticket && doc.stale) &&
      failed.docs.some((doc) => doc.docId === grant.share_id && doc.stale), failed);
    check('refresh: offline errors do not try the legacy inbox', calls.every(([, action]) => action === 'inbox'), calls);
    mode = 'success';
    const full = await panel('refresh: peers recover', 'state', {});
    check('refresh: successful refresh clears the failed flag and stale markers',
      full.refreshFailed === false && full.docs.some((doc) => doc.docId === ticket && !doc.stale));
  } finally {
    extraPeer = false;
    ignoreSlowInbox = false;
    inboxIntercept = undefined;
  }
}

async function safeDisplay() {
  deviceLabel = ' \u202eOffice\u0000\u200f  Desk\t  ' + 'x'.repeat(100);
  const expected = 'Office Desk ' + 'x'.repeat(36);
  const status = await call(source, 'display: raw host peer name', 'office_sync_status', {});
  const grant = await share('display: issue a share with that name', 'sample-report.docx', false);
  const listing = await panel('display: show the source name', 'state', {});
  const entry = listing.docs.find((doc) => doc.docId === grant.share_id);
  check('display: status, receiver and inbox sanitize the label and retain the original device ID',
    status.peers?.[0]?.deviceName === expected && status.peers[0].deviceId === RECEIVER &&
    grant.receiver === expected && entry?.device === expected && entry.peer === SOURCE, { status, receiver: grant.receiver, entry });
  deviceLabel = 'Other';

  const unsafe = ['~/Private', '/outside', 'C:drive', '\\\\host\\share', 'safe/../secret', 'bad\u0007name'];
  const raw = [];
  for (const badFolder of unsafe) {
    openDisplay = `${badFolder}/sample-report.docx`;
    const opened = await share('display: use a cached worker path', 'sample-report.docx', false);
    const listing = await deliverPacket(RECEIVER, SOURCE, { protocol: 'office-edit/1', action: 'inbox' });
    raw.push(listing.data.result.find((doc) => doc.ticket === opened.share_id));
  }
  openDisplay = 'safe/subfolder/sample-report.docx';
  const normal = await share('display: ordinary relative folder', 'sample-report.docx', false);
  const sourceList = await deliverPacket(RECEIVER, SOURCE, { protocol: 'office-edit/1', action: 'inbox' });
  openDisplay = undefined;
  check('display: source omits unsafe folders while keeping a valid relative folder',
    raw.every((entry) => entry && !Object.hasOwn(entry, 'folder')) &&
    sourceList.data.result.some((doc) => doc.ticket === normal.share_id && doc.folder === 'safe/subfolder'), { raw, sourceList });

  const now = Date.now() + timeOffset;
  const injected = unsafe.map((folder, i) => ({ ticket: `0000000${i}-aaaa-aaaa-aaaa-aaaaaaaaaaaa`, name: `bad-${i}.pptx`,
    folder, expiresAt: now + 2000 })).concat({
    ticket: '00000009-aaaa-aaaa-aaaa-aaaaaaaaaaaa', name: 'good.pptx', folder: 'nested\\dir', expiresAt: now + 2000,
  });
  inboxIntercept = (req) => req.data.action === 'inbox' ? { ok: true, data: { ok: true, result: injected } } : null;
  const received = await panel('display: malicious folder fields from a peer', 'state', {});
  timeOffset += 3000;
  inboxIntercept = (req) => req.data.action === 'inbox' ? { ok: true, data: { ok: true, result: [] } } : null;
  const expired = await panel('display: retain expired entries', 'state', {});
  inboxIntercept = undefined;
  check('display: incoming unsafe folders are absent before and after expiry',
    [received, expired].every((list) => list.docs.filter((doc) => doc.name.startsWith('bad-')).length === unsafe.length &&
      list.docs.filter((doc) => doc.name.startsWith('bad-')).every((doc) => !Object.hasOwn(doc, 'folder'))) &&
    received.docs.some((doc) => doc.name === 'good.pptx' && doc.folder === 'nested/dir'), { received, expired });
}

async function expiredAtSource() {
  const word = await share('source expiry: Word share', 'sample-report.docx', true);
  const ppt = await share('source expiry: PPT share', 'deck.pptx', true);
  timeOffset += 16 * 60 * 1000;
  const before = workerRequests;
  const packets = [
    [word, 'doc-state', {}], [word, 'doc-unit', { unitId: 'w1' }],
    [word, 'doc-save', { unitId: 'w1', baseVersion: 'a'.repeat(64), edits: [{ id: 'a', value: 'expired' }] }],
    [word, 'doc-undo', { undoId: 'a'.repeat(20) }],
    [ppt, 'deck-state', {}], [ppt, 'deck-slide', { slideId: '1' }],
    [ppt, 'deck-save', { slideId: '1', baseVersion: 'a'.repeat(16), changes: [{ shapeId: 'a' }] }],
    [ppt, 'deck-undo', { undoId: 'a'.repeat(16) }], [ppt, 'page', { page: 1 }],
    [ppt, 'page-chunk', { imageId: 'expired', offset: 0 }],
  ];
  const errors = [];
  for (const [grant, action, fields] of packets) {
    const reply = await deliverPacket(RECEIVER, SOURCE, { protocol: 'office-edit/1', share: grant.share_id, action, ...fields });
    errors.push(reply.data);
  }
  const unrelated = await deliverPacket(SECOND_SOURCE, SOURCE, { protocol: 'office-edit/1', share: ppt.share_id, action: 'deck-state' });
  const revoke = await call(source, 'source expiry: revoke expired grant', 'office_sync_revoke',
    { share_id: word.share_id, session_context: session });
  check('source expiry: expired Word and PPT operations are distinguished for their peer and never reach the worker',
    errors.every((error) => !error.ok && error.code === 'SYNC_SHARE_EXPIRED') && workerRequests === before &&
    unrelated.data.code === 'SYNC_SHARE_UNAVAILABLE' && revoke.revoked === false, { errors, unrelated, revoke });
}

async function openedRoute() {
  const grant = { docId: 'opened', peer: SOURCE, name: 'report.docx', expiresAt: Date.now() + 60000 };
  let shown = [grant];
  let failedPeers = [];
  const calls = [];
  const window = {
    OfficeEmbed: { resolve() {} }, addEventListener() {},
    OfficePreview: {
      doc: null,
      channelRequest: async (channel, { args }) => {
        calls.push({ channel, ...args });
        return args.op === 'state' && channel === 'remote' ? { docs: shown, failedPeers } : { docs: [] };
      },
    },
  };
  const context = vm.createContext({ window, AbortController, URLSearchParams, location: { search: '' }, navigator: { language: 'en' },
    fetch: async () => ({ json: async () => ({ context: { uiLocale: 'en' } }) }) });
  for (const file of ['shared/remote-ppt.js', 'remote-panel.js']) {
    vm.runInContext(fs.readFileSync(path.join(ROOT, 'ui', file), 'utf8'), context);
  }
  const { transport } = window.OfficeEmbed;
  await transport.ask('shared');
  window.OfficePreview.doc = grant;
  shown = [];
  failedPeers = [SOURCE];
  const stale = await transport.ask('shared');
  check('panel: a failed peer keeps its last listed share even after the logic page loses its cache',
    stale.docs.some((doc) => doc.docId === grant.docId && doc.stale));
  failedPeers = [];
  const list = await transport.ask('shared');
  const state = await transport.ask('state');
  failedPeers = [SOURCE];
  const afterRemoval = await transport.ask('shared');
  await transport.ask('doc-save', { docId: grant.docId });
  check('panel: refresh removes an item from the list without dropping the open file’s remote save route',
    list.docs.length === 0 && afterRemoval.docs.length === 0 && state.docs.some((doc) => doc.docId === grant.docId) &&
    calls.at(-1)?.channel === 'remote' && calls.at(-1).sourceDeviceId === SOURCE && calls.at(-1).ticket === grant.docId, calls);
}

async function polling() {
  const element = () => ({
    hidden: true, querySelector: () => null, setAttribute() {}, append() {}, addEventListener() {},
    classList: { toggle() {} },
  });
  const listeners = new Map();
  const elements = { browse: element(), browser: element() };
  const document = {
    hidden: false, body: element(), getElementById: (id) => elements[id], createElement: element,
    addEventListener: (name, fn, options) => listeners.set(name, { fn, options }),
  };
  let answer;
  let requests = 0;
  const appLifetime = new AbortController();
  const window = { OfficePreview: { embed: { kind: 'remote-ppt', signal: appLifetime.signal }, lang: 'en',
    els: { empty: element() }, ask: () => { requests++; return new Promise((resolve) => { answer = resolve; }); } } };
  const timers = new Map();
  let timerId = 0;
  let now = 100;
  let intersect;
  let disconnected = false;
  const context = vm.createContext({
    window, document, AbortController,
    IntersectionObserver: class {
      constructor(fn) { intersect = fn; }
      observe() {}
      disconnect() { disconnected = true; }
    },
    Date: { now: () => now },
    setTimeout: (fn, ms) => { timers.set(++timerId, { fn, ms }); return timerId; },
    clearTimeout: (id) => timers.delete(id),
  });
  vm.runInContext(fs.readFileSync(path.join(ROOT, 'ui', 'file-browser.js'), 'utf8'), context);
  window.OfficeFileBrowser.setup();
  const show = (visible) => intersect?.([{ isIntersecting: visible, intersectionRatio: visible ? 1 : 0 }]);
  const delay = () => timers.values().next().value?.ms;
  const fire = () => {
    const [id, timer] = timers.entries().next().value || [];
    if (!timer) return;
    timers.delete(id);
    now += timer.ms;
    timer.fn();
  };
  const settle = async (failed) => {
    answer?.({ docs: [], refreshFailed: failed });
    await new Promise(setImmediate);
  };
  const hiddenStartsClear = !timers.size;
  show(true);
  const opensImmediately = delay() === 0;
  fire();
  show(true);
  const singleFlight = requests === 1 && timers.size === 0;
  const delays = [];
  for (const failed of [true, true, true, true, false]) {
    await settle(failed);
    delays.push(delay());
    if (failed) fire();
  }
  check('polling: one request, 30/60/120 second retry schedule, and success resets to 30 seconds',
    hiddenStartsClear && opensImmediately && singleFlight && delays.join(',') === '30000,60000,120000,120000,30000', delays);
  show(false);
  const tabPaused = timers.size === 0;
  now += 31000;
  document.hidden = true;
  show(true);
  const windowPaused = timers.size === 0;
  document.hidden = false;
  listeners.get('visibilitychange')?.fn();
  const resumes = delay() === 0;
  appLifetime.abort();
  check('polling: hidden tabs and windows pause, showing resumes, and teardown releases timer, observer and listener',
    tabPaused && windowPaused && resumes && disconnected && !timers.size &&
      listeners.get('visibilitychange')?.options?.signal.aborted);
}

(async () => {
  try {
    if (process.argv.includes('--cards')) {
      await require('./cards.cjs')({ source, session, work });
      return;
    }
    if (process.argv.includes('--browser')) {
      await require('./sidebar.cjs')({ source, receiver, share, session, work, intercept: fn => { inboxIntercept = fn; } });
      process.exitCode = failures ? 1 : 0;
      return;
    }
    // The viewing computer's tool must accept what the editor sends, as the task's own tool does.
    const tools = JSON.parse(fs.readFileSync(path.join(ROOT, 'ghost.json'), 'utf8')).tools;
    const editsOf = (name) => tools.find((tool) => tool.name === name).parameters.properties.edits.items.properties;
    check('remote tool schema takes formatted edits like the task tool',
      JSON.stringify(editsOf('office_remote_ppt_ui').runs) === JSON.stringify(editsOf('presentation_ui').runs)
        && JSON.stringify(editsOf('office_remote_ppt_ui').style) === JSON.stringify(editsOf('presentation_ui').style));
    await document('sample-report.docx', 'word', 'Edited from the other computer');
    const xlsx = await document('budget.xlsx', 'excel', '42');
    const read = await share('read-only share', 'budget.xlsx', false);
    check('sharing again replaces the earlier grant', read.share_id !== xlsx);
    const at = { ticket: read.share_id, sourceDeviceId: SOURCE };
    const state = await panel('read-only: state', 'doc-state', at);
    check('read-only: no undo, read-only', state.readOnly === true && state.undo === null, state);
    const unit = await panel('read-only: read section', 'doc-unit', { ...at, unitId: state.lastUnitId, range: 'A1:J20' });
    const item = unit.items.find((i) => i.editable);
    await panel('read-only: save refused', 'doc-save', { ...at, unitId: unit.id, range: unit.range, baseVersion: unit.version, edits: [{ id: item.id, value: '1' }] }, true);
    await panel('old ticket refused', 'doc-state', { ticket: xlsx, sourceDeviceId: SOURCE }, true);

    const ppt = await share('pptx: share', 'deck.pptx', true);
    const list = await panel('all shares listed', 'state', {});
    check('pptx listed without an editor', list.docs.some((d) => d.docId === ppt.share_id && !d.editor), list);
    check('word and excel still listed', list.docs.filter((d) => d.editor).length === 2, list);
    const deck = await panel('pptx: state', 'deck-state', { ticket: ppt.share_id, sourceDeviceId: SOURCE });
    check('pptx: slides', deck.slides && deck.slides.length > 0, deck);
    await panel('doc op on a pptx share refused', 'doc-state', { ticket: ppt.share_id, sourceDeviceId: SOURCE }, true);

    // The Office Editor tab of a task on the receiving computer lists and edits shares too.
    const task = { session_id: 'receiver-task', workdir: work, workdir_is_local: true, workdir_is_read_only: false };
    const fromTask = await call(receiver, 'editor tab: shares listed', 'office_remote_ppt_ui', { op: 'state', session_context: task });
    check('editor tab: sees the shared presentation', fromTask.docs && fromTask.docs.some((d) => d.docId === ppt.share_id), fromTask);
    await call(receiver, 'editor tab: remote task refused', 'office_remote_ppt_ui', { op: 'state', session_context: { ...task, workdir_is_local: false } }, true);

    // The AI tool's own read / save on one computer keeps working.
    const loop = await call(source, 'loopback: share', 'office_sync_share', { input: 'sample-report.docx', peer: 'loopback', writable: true, session_context: session });
    const section = await call(source, 'loopback: read', 'office_sync_edit', { peer: 'loopback', share_id: loop.share_id, action: 'read', session_context: session });
    const first = section.items.find((i) => i.editable);
    await call(source, 'loopback: save', 'office_sync_edit', { peer: 'loopback', share_id: loop.share_id, action: 'save', unit_id: section.id,
      base_version: section.version, edits: [{ id: first.id, value: 'Loopback edit' }], session_context: session });
    await recovery(ppt, deck);
    const files = await call(source, 'archive: open files', 'presentation_ui', { op: 'state', session_context: session });
    const archived = await call(source, 'archive: task is no longer editable', 'presentation_ui',
      { op: 'deck-state', docId: files.docs.find(d => d.name === 'deck.pptx').docId,
        session_context: { ...session, archived: true } });
    check('archive: archived context overrides a stale writable flag', archived.readOnly === true);
    const denied = await call(source, 'archive: undo rejected before accessing history', 'presentation_ui',
      { op: 'deck-undo', docId: archived.docId, session_context: { ...session, archived: true } }, true);
    check('archive: write blocked at the worker', denied.code === 'READ_ONLY', denied);
    await observedWriteRevocation();
    await sharingRaces();
    await discovery();
    await panelPresentation();
    await partialRefresh();
    await safeDisplay();
    await expiredAtSource();
    await openedRoute();
    await polling();
    await largeReply();
  } finally {
    const closed = new Promise(resolve => child.once('close', resolve));
    child.stdin.end();
    await closed;
    fs.rmSync(sandbox, { recursive: true, force: true });
  }
  console.log(failures ? `${failures} check(s) failed` : 'all checks passed');
  process.exitCode = failures ? 1 : 0;
})();
