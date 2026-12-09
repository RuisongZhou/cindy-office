'use strict';
// End-to-end smoke test: loads the built main.js in a stand-in for Cindy's plugin host, whose
// worker calls reach the real node/worker.cjs, and runs the core flows on copies of the files in
// test/fixtures: PowerPoint, Word and Excel open, save, undo, ask the AI, propose and apply.
//   node scripts/build.cjs && node test/smoke.cjs [--no-render]
// --no-render skips the rendering check, which needs LibreOffice or Microsoft Office.

const { spawn } = require('node:child_process');
const fs = require('node:fs');
const os = require('node:os');
const path = require('node:path');
const readline = require('node:readline');
const vm = require('node:vm');

const ROOT = path.join(__dirname, '..');
const RENDER = !process.argv.includes('--no-render');

const sandbox = fs.mkdtempSync(path.join(os.tmpdir(), 'office-kit-smoke-'));
for (const dir of ['home', 'tmp', 'work']) fs.mkdirSync(path.join(sandbox, dir));
const work = fs.realpathSync(path.join(sandbox, 'work'));
for (const name of fs.readdirSync(path.join(__dirname, 'fixtures'))) fs.copyFileSync(path.join(__dirname, 'fixtures', name), path.join(work, name));

// The worker, as cindy.node.request reaches it.
const child = spawn(process.execPath, [path.join(ROOT, 'node', 'worker.cjs')], {
  env: { ...process.env, HOME: path.join(sandbox, 'home'), TMPDIR: path.join(sandbox, 'tmp') }, stdio: ['pipe', 'pipe', 'inherit'],
});
const pending = new Map();
let rpcId = 0;
readline.createInterface({ input: child.stdout }).on('line', (line) => {
  const msg = JSON.parse(line);
  if (pending.has(msg.id)) { pending.get(msg.id)({ ok: true, result: msg.result }); pending.delete(msg.id); }
});

// The host: only what the logic page uses in these flows.
const results = new Map();
let onHostMessage = null;
const cindy = {
  request: async () => ({ ok: true, context: { uiLocale: 'en' } }),
  node: {
    request: ({ method, params }) => new Promise((resolve) => {
      pending.set(++rpcId, resolve);
      child.stdin.write(JSON.stringify({ jsonrpc: '2.0', id: rpcId, method, params }) + '\n');
    }),
  },
  send: async (message) => results.get(message.callId)(message),
  onHostMessage: (fn) => { onHostMessage = fn; },
  taskView: async () => ({ ok: true, sessionId: 'smoke' }),
  targets: { resolve: async () => ({ kind: 'task', id: 'smoke' }), send: async () => ({ delivery: 'queue' }), get: async () => ({ found: false }) },
  tasks: { capabilities: async () => ({ messageContext: true }) },
};
const store = new Map();
vm.runInContext(fs.readFileSync(path.join(ROOT, 'main.js'), 'utf8'), vm.createContext({
  cindy, console, setTimeout, clearTimeout, TextEncoder, crypto: globalThis.crypto,
  BroadcastChannel: class { postMessage() {} },
  localStorage: { getItem: (k) => store.get(k) ?? null, setItem: (k, v) => store.set(k, String(v)) },
}), { filename: 'main.js' });

const session = { session_id: 'smoke', workdir: work, workdir_is_local: true, workdir_is_read_only: false };
let callId = 0;
let failures = 0;

/** Call a tool; check it succeeded (or failed, with expectError) and return its data. */
async function tool(label, name, args, expectError = false) {
  const id = `c${++callId}`;
  const reply = await new Promise((resolve) => {
    results.set(id, resolve);
    onHostMessage({ type: 'tool-call', callId: id, tool: name, args: { ...args, session_context: session } });
  });
  const failed = !reply.ok || Boolean(reply.result && reply.result.isError);
  const ok = failed === expectError;
  if (!ok) failures++;
  console.log(`${ok ? 'ok  ' : 'FAIL'} ${label}${ok ? '' : ` -> ${JSON.stringify(reply).slice(0, 300)}`}`);
  const r = reply.result || {};
  return r.structuredContent ? { ...r.structuredContent, _meta: r._meta } : r;
}
const ui = (label, op, args, expectError) => tool(label, 'presentation_ui', { op, ...args }, expectError);

async function presentation() {
  const opened = await tool('pptx: open', 'presentation_open', { input: 'deck.pptx' });
  const docId = opened._meta.officeDeck.docId;
  const state = await ui('pptx: state', 'deck-state', { docId });
  const slideId = state.slides[0].slideId;
  const slide = await ui('pptx: read slide', 'deck-slide', { docId, slideId });
  const shape = slide.shapes.find((s) => s.editable);
  const changes = [{ shapeId: shape.id, paragraphs: shape.paragraphs.map((p) => `${p.text} (edited)`) }];
  await ui('pptx: save', 'deck-save', { docId, slideId, baseVersion: slide.version, changes });
  await ui('pptx: stale save refused', 'deck-save', { docId, slideId, baseVersion: slide.version, changes }, true);
  await ui('pptx: undo', 'deck-undo', { docId });
  const fresh = await ui('pptx: read slide again', 'deck-slide', { docId, slideId });
  const asked = await ui('pptx: ask AI', 'deck-ask', { docId, slideId, baseVersion: fresh.version, instruction: 'Shorter' });
  const requestId = asked.request.requestId;
  await tool('pptx: AI reads the request', 'presentation_read_slide', { request_id: requestId });
  await tool('pptx: AI proposes', 'presentation_propose_slide_edit', { request_id: requestId, changes: [{ shape_id: shape.id, paragraphs: ['Short'] }] });
  await ui('pptx: apply proposal', 'deck-resolve', { docId, requestId, action: 'apply' });
}

async function document(input, value) {
  const opened = await tool(`${input}: open`, 'document_open', { input });
  const docId = opened._meta.officeDocument.docId;
  const state = await ui(`${input}: state`, 'doc-state', { docId });
  const unit = await ui(`${input}: read section`, 'doc-unit', { docId, unitId: state.lastUnitId });
  const item = unit.items.find((i) => i.editable);
  const edit = { docId, unitId: unit.id, range: unit.range, baseVersion: unit.version, edits: [{ id: item.id, value }] };
  await ui(`${input}: save`, 'doc-save', edit);
  await ui(`${input}: stale save refused`, 'doc-save', edit, true);
  await ui(`${input}: undo`, 'doc-undo', { docId });
  const fresh = await ui(`${input}: read section again`, 'doc-unit', { docId, unitId: unit.id, range: unit.range });
  const asked = await ui(`${input}: ask AI`, 'doc-ask', { docId, unitId: unit.id, range: unit.range, baseVersion: fresh.version, instruction: 'Improve', targetId: item.id });
  const requestId = asked.request.requestId;
  await tool(`${input}: AI reads the request`, 'document_read_section', { request_id: requestId });
  await tool(`${input}: AI proposes`, 'document_propose_edit', { request_id: requestId, edits: [{ id: item.id, value }] });
  await ui(`${input}: apply proposal`, 'doc-resolve', { docId, requestId, action: 'apply' });
}

(async () => {
  try {
    await tool('unknown tool refused', 'no_such_tool', {}, true);
    await tool('path outside the task folder refused', 'presentation_open', { input: '../outside.pptx' }, true);
    await presentation();
    await document('sample-report.docx', 'Edited paragraph');
    await document('budget.xlsx', '42');
    if (RENDER) await tool('render a sheet', 'document_render', { input: 'budget.xlsx', pages: [1] });
  } finally {
    child.stdin.end();
    fs.rmSync(sandbox, { recursive: true, force: true });
  }
  console.log(failures ? `${failures} check(s) failed` : 'all checks passed');
  process.exitCode = failures ? 1 : 0;
})();
