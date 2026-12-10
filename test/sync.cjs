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
  env: { ...process.env, HOME: path.join(sandbox, 'home'), TMPDIR: path.join(sandbox, 'tmp') }, stdio: ['pipe', 'pipe', 'inherit'],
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
const computers = {};
const replies = new Map();
let syncId = 0;
let timeOffset = 0;
let pauseSourceOpen = null;

function computer(deviceId, peerId) {
  const results = new Map();
  const store = new Map();
  const self = { results, onHostMessage: null };
  const cindy = {
    request: async () => ({ ok: true, context: { uiLocale: 'en' } }),
    node: { request: async (request) => {
      if (deviceId === SOURCE && pauseSourceOpen && request.method === 'doc/open') {
        const pause = pauseSourceOpen;
        pauseSourceOpen = null;
        await pause();
      }
      return nodeRequest(request);
    } },
    send: async (message) => results.get(message.callId)(message),
    onHostMessage: (fn) => { self.onHostMessage = fn; },
    taskView: async () => ({ ok: true }),
    deviceSync: async (req) => {
      if (req.op === 'status') return { ok: true, online: true, peers: [{ deviceId: peerId, deviceName: 'Other' }] };
      if (req.op === 'reply') { replies.get(req.requestId)({ ok: true, data: req.data }); return { ok: true }; }
      if (req.op === 'request') {
        // Packets cross the wire as JSON, like the real channel.
        const requestId = `r${++syncId}`;
        const answer = new Promise((resolve) => replies.set(requestId, resolve));
        computers[req.peer].onHostMessage({ type: 'device-sync-request', requestId, peer: deviceId, data: JSON.parse(JSON.stringify(req.data)) });
        return answer;
      }
      return { ok: false, errorCode: 'UNKNOWN' };
    },
  };
  vm.runInContext(fs.readFileSync(path.join(ROOT, 'main.js'), 'utf8'), vm.createContext({
    cindy, console, setTimeout, clearTimeout, TextEncoder, crypto: globalThis.crypto,
    Date: class extends Date { static now() { return Date.now() + timeOffset; } },
    BroadcastChannel: class { postMessage() {} },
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
  check('expiration: the share is read-only after its observation ages out and absent after its lease ends',
    aged.writable === true && entry?.readOnly === true && state.readOnly === true &&
      !expired.docs.some((record) => record.docId === aged.share_id));
}

(async () => {
  try {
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
    await observedWriteRevocation();
    await sharingRaces();
  } finally {
    child.stdin.end();
    fs.rmSync(sandbox, { recursive: true, force: true });
  }
  console.log(failures ? `${failures} check(s) failed` : 'all checks passed');
  process.exitCode = failures ? 1 : 0;
})();
