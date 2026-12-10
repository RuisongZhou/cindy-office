'use strict';
// End-to-end smoke test: loads the built main.js in a stand-in for Cindy's plugin host, whose
// worker calls reach the real node/worker.cjs, and runs the core flows on copies of the files in
// test/fixtures: PowerPoint, Word and Excel open, save, undo, ask the AI, propose and apply.
//   node scripts/build.cjs && node test/smoke.cjs [--no-render]
// --no-render skips the rendering check (useful when no headless browser or MS Office is present).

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

// A stand-in for macOS `open`, so "show in folder" can be checked without launching anything.
const fakeBin = path.join(sandbox, 'bin');
const openLog = path.join(sandbox, 'open.log');
fs.mkdirSync(fakeBin);
fs.writeFileSync(path.join(fakeBin, 'open'), `#!/bin/sh\necho "$@" >> "${openLog}"\n`, { mode: 0o755 });

// The worker, as cindy.node.request reaches it.
const child = spawn(process.execPath, [path.join(ROOT, 'node', 'worker.cjs')], {
  env: { ...process.env, PATH: `${fakeBin}${path.delimiter}${process.env.PATH}`, HOME: path.join(sandbox, 'home'), TMPDIR: path.join(sandbox, 'tmp') },
  stdio: ['pipe', 'pipe', 'inherit'],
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
  targets: {
    resolve: async ({ session: id }) => ({ kind: 'task', id }),
    send: async (message) => { sent.push(message); return { delivery: 'queue' }; },
    get: async () => ({ found: false }),
  },
  tasks: {
    capabilities: async () => ({ messageContext: true }),
    create: async (request) => { created.push(request); return { taskId: `panel-task-${created.length}`, revision: 1 }; },
  },
};
const created = []; // tasks the logic page created (the global panel's AI requests)
const sent = [];    // messages it added to tasks
const channels = new Map(); // BroadcastChannel name -> the logic page's end
const store = new Map();
const logic = vm.createContext({
  cindy, console, setTimeout, clearTimeout, TextEncoder, crypto: globalThis.crypto,
  BroadcastChannel: class {
    constructor(name) { this.name = name; this.replies = []; channels.set(name, this); }
    postMessage(message) { this.replies.push(message); }
  },
  localStorage: { getItem: (k) => store.get(k) ?? null, setItem: (k, v) => store.set(k, String(v)) },
});
vm.runInContext(fs.readFileSync(path.join(ROOT, 'main.js'), 'utf8'), logic, { filename: 'main.js' });

const session = { session_id: 'smoke', workdir: work, workdir_is_local: true, workdir_is_read_only: false };
let callId = 0;
let failures = 0;

/** Call a tool; check it succeeded (or failed, with expectError) and return its data. */
async function tool(label, name, args, expectError = false, context = session) {
  const id = `c${++callId}`;
  const reply = await new Promise((resolve) => {
    results.set(id, resolve);
    onHostMessage({ type: 'tool-call', callId: id, tool: name, args: { ...args, session_context: context } });
  });
  const failed = !reply.ok || Boolean(reply.result && reply.result.isError);
  const ok = failed === expectError;
  if (!ok) failures++;
  console.log(`${ok ? 'ok  ' : 'FAIL'} ${label}${ok ? '' : ` -> ${JSON.stringify(reply).slice(0, 300)}`}`);
  const r = reply.result || {};
  return r.structuredContent ? { ...r.structuredContent, _meta: r._meta } : r;
}
const ui = (label, op, args, expectError) => tool(label, 'presentation_ui', { op, ...args }, expectError);
function check(label, ok, detail) {
  if (!ok) failures++;
  console.log(`${ok ? 'ok  ' : 'FAIL'} ${label}${ok || detail === undefined ? '' : ` -> ${JSON.stringify(detail).slice(0, 300)}`}`);
}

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
  if (input.endsWith('.docx')) {
    check(`${input}: page view spans multiple AI sections`, state.units.length === 1 && state.sections.length > 1 && unit.units.length === state.sections.length, { views: state.units, sections: state.sections });
    check(`${input}: page view carries formatting tables`, Boolean(unit.look && unit.look.page && unit.look.runs.length && unit.look.paras.length && unit.items[0].look), unit.look);
    const missingMedia = await ui(`${input}: missing media returns null`, 'doc-media', { docId, mediaId: 'rId999' });
    check(`${input}: missing media is null`, missingMedia && missingMedia.image === null, missingMedia);
    await ui(`${input}: invalid mediaId refused`, 'doc-media', { docId, mediaId: '../bad' }, true);
  } else if (input.endsWith('.xlsx')) {
    const b2 = unit.items.find((i) => i.id === 'B2');
    const e2 = unit.items.find((i) => i.id === 'E2');
    check(`${input}: spreadsheet view carries styles, freeze and number formats`,
      Boolean(unit.look && unit.look.styles.length && unit.look.freeze?.r === 1 && unit.look.autoFilter === 'A1:E6' && b2?.look?.d === '1,200' && e2?.look?.d === '0.0%'),
      { look: unit.look && { styles: unit.look.styles.length, freeze: unit.look.freeze, autoFilter: unit.look.autoFilter }, b2, e2 });
    const wide = await ui(`${input}: larger sidebar viewport allowed`, 'doc-unit', { docId, unitId: state.lastUnitId, range: 'A1:P40' });
    check(`${input}: larger viewport returned 16x40`, wide.columns.length === 16 && wide.rows.length === 40, { cols: wide.columns.length, rows: wide.rows.length });
    const { formatExcelValue } = require(path.join(ROOT, 'node', 'lib', 'document', 'excel-look.cjs'));
    check('excel-look: date format with escaped hyphens', formatExcelValue('46310', 'n', 'yyyy\\-mm\\-dd', false).text === '2026-10-15');
    check('excel-look: negative red currency format', (() => {
      const r = formatExcelValue('-13200', 'n', '¥#,##0.00;[Red](¥#,##0.00);"-"', false);
      return r.text === '(¥13,200.00)' && r.color === '#C00000';
    })());
  }
  const item = unit.items.find((i) => i.editable);
  const secondSection = input.endsWith('.docx') ? unit.units[1] : null;
  const secondItem = secondSection ? unit.items.find((i) => i.editable && Number(i.id.slice(1)) >= secondSection.start) : null;
  const edit = { docId, unitId: unit.id, range: unit.range, baseVersion: unit.version, edits: [{ id: item.id, value }, ...(secondItem ? [{ id: secondItem.id, value: `${value} 2` }] : [])] };
  await ui(`${input}: save`, 'doc-save', edit);
  await ui(`${input}: stale save refused`, 'doc-save', edit, true);
  await ui(`${input}: undo`, 'doc-undo', { docId });
  const fresh = await ui(`${input}: read section again`, 'doc-unit', { docId, unitId: unit.id, range: unit.range });
  const askTarget = secondItem || item;
  const askUnit = secondSection ? secondSection.id : unit.id;
  const asked = await ui(`${input}: ask AI`, 'doc-ask', { docId, unitId: askUnit, range: unit.range, baseVersion: fresh.version, instruction: 'Improve', targetId: askTarget.id });
  const requestId = asked.request.requestId;
  await tool(`${input}: AI reads the request`, 'document_read_section', { request_id: requestId });
  await tool(`${input}: AI proposes`, 'document_propose_edit', { request_id: requestId, edits: [{ id: askTarget.id, value }] });
  await ui(`${input}: apply proposal`, 'doc-resolve', { docId, requestId, action: 'apply' });
}

async function filePicker() {
  // The worker's home folder is sandbox/home; the task folder sandbox/work lies outside it.
  const home = fs.realpathSync(path.join(sandbox, 'home'));
  fs.mkdirSync(path.join(work, 'sub', '.hidden'), { recursive: true });
  fs.copyFileSync(path.join(work, 'budget.xlsx'), path.join(work, 'sub', 'nested.xlsx'));
  fs.copyFileSync(path.join(work, 'budget.xlsx'), path.join(work, 'sub', '.hidden', 'skip.xlsx'));
  fs.copyFileSync(path.join(work, 'budget.xlsx'), path.join(work, '~$budget.xlsx'));
  fs.writeFileSync(path.join(work, 'notes.txt'), 'x');
  fs.mkdirSync(path.join(home, 'Docs'), { recursive: true });
  fs.mkdirSync(path.join(home, 'Desktop'), { recursive: true });
  fs.copyFileSync(path.join(work, 'sample-report.docx'), path.join(home, 'Docs', 'mine.docx'));

  const first = await ui('file list: opens in the home folder', 'files', {});
  check('file list: home folder first, with its folders', first.dir === home && first.folders.some((f) => f.name === 'Docs'), first);
  check('file list: includes common folder shortcuts (task, desktop, home)',
    Array.isArray(first.shortcuts)
      && first.shortcuts.some((s) => s.key === 'task' && s.path === work)
      && first.shortcuts.some((s) => s.key === 'desktop' && s.path === path.join(home, 'Desktop'))
      && first.shortcuts.some((s) => s.key === 'home' && s.path === home), first.shortcuts);
  const task = await ui('file list: task folder', 'files', { path: work });
  check('file list: folders and Office files only, no hidden or lock files',
    task.folders.map((f) => f.name).join() === 'sub' && task.files.map((f) => f.name).sort().join() === 'budget.xlsx,deck.pptx,sample-report.docx', task);
  const sub = await ui('file list: sub-folder', 'files', { path: path.join(work, 'sub') });
  check('file list: sub-folder listed with a way up', sub.parent === work && sub.files.map((f) => f.name).join() === 'nested.xlsx', sub);
  const again = await ui('file list: reopened', 'files', {});
  check('file list: reopens in the last folder', again.dir === sub.dir, again);
  fs.rmSync(path.join(work, 'sub'), { recursive: true });
  const gone = await ui('file list: last folder removed', 'files', {});
  check('file list: falls back to the home folder', gone.dir === home && gone.fellBack === true, gone);
  const outside = await ui('file list: folder outside home and task refused', 'files', { path: sandbox });
  check('file list: shows the home folder instead', outside.dir === home, outside);

  const mine = path.join(home, 'Docs', 'mine.docx');
  const opened = await ui('file list: open a home-folder file', 'open-file', { path: mine });
  check('file list: opens in the Word editor', opened.editor === 'word', opened);
  const state = await ui('file list: home-folder file state', 'doc-state', { docId: opened.docId });
  const unit = await ui('file list: read a section', 'doc-unit', { docId: opened.docId, unitId: state.lastUnitId });
  const item = unit.items.find((i) => i.editable);
  await ui('file list: save', 'doc-save', { docId: opened.docId, unitId: unit.id, baseVersion: unit.version, edits: [{ id: item.id, value: 'Edited at home' }] });
  check('file list: edited copy written next to the file', fs.existsSync(path.join(home, 'Docs', 'mine.edited.docx')));
  await tool('file list: AI still limited to the task folder', 'document_open', { input: mine }, true);
  const fresh = await ui('file list: read again', 'doc-unit', { docId: opened.docId, unitId: unit.id });
  const asked = await ui('file list: ask AI about a home-folder file', 'doc-ask', { docId: opened.docId, unitId: unit.id, baseVersion: fresh.version, instruction: 'Shorter', targetId: item.id });
  const requestId = asked.request.requestId;
  await tool('file list: AI reads the request', 'document_read_section', { request_id: requestId });
  await tool('file list: AI proposes', 'document_propose_edit', { request_id: requestId, edits: [{ id: item.id, value: 'Short' }] });
  await ui('file list: apply proposal', 'doc-resolve', { docId: opened.docId, requestId, action: 'apply' });
  fs.copyFileSync(path.join(work, 'deck.pptx'), path.join(home, 'Docs', 'talk.pptx'));
  const deckOpened = await ui('file list: open a home-folder deck', 'open-file', { path: path.join(home, 'Docs', 'talk.pptx') });
  const deckState = await ui('file list: deck state', 'deck-state', { docId: deckOpened.docId });
  const slide = await ui('file list: read slide', 'deck-slide', { docId: deckOpened.docId, slideId: deckState.slides[0].slideId });
  const shape = slide.shapes.find((x) => x.editable);
  await ui('file list: save the deck', 'deck-save', { docId: deckOpened.docId, slideId: slide.slideId, baseVersion: slide.version,
    changes: [{ shapeId: shape.id, paragraphs: shape.paragraphs.map((x) => `${x.text}!`) }] });
  check('file list: deck copy written next to it', fs.existsSync(path.join(home, 'Docs', 'talk.edited.pptx')));

  fs.copyFileSync(path.join(work, 'budget.xlsx'), path.join(sandbox, 'outside.xlsx'));
  await ui('file list: file outside home and task refused', 'open-file', { path: path.join(sandbox, 'outside.xlsx') }, true);
  await ui('file list: relative path refused', 'open-file', { path: 'budget.xlsx' }, true);
  await ui('file list: other file types refused', 'open-file', { path: path.join(work, 'notes.txt') }, true);
  for (const file of ['~$budget.xlsx', 'notes.txt']) fs.rmSync(path.join(work, file));

  // The global panel: no task, the home folder; asking the AI hands the file to a new task.
  const panel = async (label, args, expectError = false) => {
    let data; let failed = false;
    try { data = await logic.panelOperation(args); } catch (error) { failed = true; data = error.message; }
    check(label, failed === expectError, data);
    return data;
  };
  const listed = await panel('panel: file list', { op: 'files' });
  check('panel: opens in the last folder', listed && listed.dir === gone.dir, listed);
  const docs = await panel('panel: list Docs', { op: 'files', path: path.join(home, 'Docs') });
  const reopened = await ui('task tab: reopens where the panel was', 'files', {});
  check('task tab: same remembered folder as the panel', reopened.dir === docs.dir, reopened);
  const saved = JSON.parse(fs.readFileSync(path.join(sandbox, 'home', 'Library', 'Caches', 'cindy-office-kit', 'file-list.json'), 'utf8'));
  check('remembered folder kept in a file', saved.dir === docs.dir, saved);
  const pick = docs.files.find((f) => f.name === 'talk.pptx');
  const deckDoc = await panel('panel: open a deck', { op: 'open-file', path: pick.path });
  const panelDeck = await panel('panel: deck state', { op: 'deck-state', docId: deckDoc.docId });
  check('panel: writable, asks the AI through a new task', panelDeck.readOnly === false && panelDeck.remote === true && panelDeck.panelAi === true, panelDeck);
  const s1 = await panel('panel: read slide', { op: 'deck-slide', docId: deckDoc.docId, slideId: panelDeck.slides[0].slideId });
  const box = s1.shapes.find((x) => x.editable);
  await panel('panel: save', { op: 'deck-save', docId: deckDoc.docId, slideId: s1.slideId, baseVersion: s1.version,
    changes: [{ shapeId: box.id, paragraphs: box.paragraphs.map((x) => `${x.text}?`) }] });
  const tasksBefore = created.length;
  await panel('panel: an AI request starts a task', { op: 'deck-ask', docId: deckDoc.docId, slideId: s1.slideId, instruction: 'x' });
  check('panel: one task created for the deck', created.length === tasksBefore + 1, created);
  await panel('panel: showing a folder outside home refused', { op: 'reveal', path: sandbox }, true);
  await ui('task tab: showing a missing file refused', 'reveal', { path: path.join(home, 'nope.docx') }, true);
  await panel('panel: file outside home refused', { op: 'open-file', path: path.join(sandbox, 'outside.xlsx') }, true);
}

async function msOfficeStaging() {
  const msoffice = require(path.join(ROOT, 'node', 'lib', 'msoffice.cjs'));
  const { OfficeError } = require(path.join(ROOT, 'node', 'lib', 'util.cjs'));
  const eperm = () => Object.assign(new Error('EPERM: operation not permitted'), { code: 'EPERM' });
  const cands = msoffice.stagingCandidates('powerpoint', () => true);
  check('msoffice: staging candidates order (group -> app container -> cache -> temp)',
    cands.length === 4 && cands[0].sandboxed && cands[1].sandboxed && cands[1].root.includes('com.microsoft.Powerpoint') && !cands[2].sandboxed && !cands[3].sandboxed, cands);

  // Primary EPERM falls back to the app's own sandbox container first.
  const hitApp = await msoffice.createStagingWork('powerpoint', 'PowerPoint', {
    candidates: cands,
    pruneOlderThan: async () => { throw eperm(); },
    makeTempDir: async (root) => { if (root === cands[0].root) throw eperm(); return path.join(root, 'job-1'); },
  });
  check('msoffice: Group Containers EPERM falls back to app container', hitApp.work === path.join(cands[1].root, 'job-1') && hitApp.sandboxed && hitApp.fellBack, hitApp);

  // Both sandboxed roots EPERM -> falls back to writable cache dir with sandboxed:false.
  const hitCache = await msoffice.createStagingWork('powerpoint', 'PowerPoint', {
    candidates: cands,
    pruneOlderThan: async () => {},
    makeTempDir: async (root) => { if (root === cands[0].root || root === cands[1].root) throw eperm(); return path.join(root, 'job-2'); },
  });
  check('msoffice: both containers EPERM fall back to cache', hitCache.work === path.join(cands[2].root, 'job-2') && !hitCache.sandboxed && hitCache.fellBack, hitCache);

  // Every candidate EPERM -> throws actionable OFFICE_DISK_ACCESS OfficeError.
  let diskErr = null;
  try {
    await msoffice.createStagingWork('powerpoint', 'PowerPoint', {
      candidates: cands,
      pruneOlderThan: async () => {},
      makeTempDir: async () => { throw eperm(); },
    });
  } catch (err) { diskErr = err; }
  check('msoffice: all EPERM throws OFFICE_DISK_ACCESS with Full Disk Access hint',
    diskErr instanceof OfficeError && diskErr.code === 'OFFICE_DISK_ACCESS' && /Full Disk Access|完全磁盘访问权限/.test(diskErr.hint || ''), diskErr);

  // Windows COM static checks (no Windows host required).
  const detectPs = msoffice.winDetectScript();
  check('msoffice(win): detect script probes Word/Excel/PowerPoint ProgIDs',
    detectPs.includes('Word.Application') && detectPs.includes('Excel.Application') && detectPs.includes('PowerPoint.Application'), detectPs);
  const parsedWin = msoffice.parseWinDetectOutput(JSON.stringify({
    word: { path: 'C:\\Program Files\\Microsoft Office\\root\\Office16\\WINWORD.EXE', version: '16.0.17928.20114' },
    excel: { path: null, version: '16.0' },
  }));
  check('msoffice(win): parseWinDetectOutput extracts installed apps and falls back to ProgID path',
    parsedWin && parsedWin.word.version === '16.0.17928.20114' && parsedWin.excel.path === 'Excel.Application' && !parsedWin.powerpoint, parsedWin);
  check('msoffice(win): parseWinDetectOutput returns null on empty/invalid output',
    msoffice.parseWinDetectOutput('') === null && msoffice.parseWinDetectOutput('{}') === null && msoffice.parseWinDetectOutput('not-json') === null);

  const wordPdfPs = msoffice.winScriptFor('word', 'pdf', false);
  check('msoffice(win): word pdf script disables macros, saves wdFormatPDF(17) and releases COM',
    wordPdfPs.includes("New-Object -ComObject 'Word.Application'") && wordPdfPs.includes('AutomationSecurity = 3')
      && wordPdfPs.includes('SaveAs2([ref]$outPath, [ref]17)') && wordPdfPs.includes('ReleaseComObject($app)'), wordPdfPs);
  const excelRecalcPs = msoffice.winScriptFor('excel', 'xlsx', true);
  check('msoffice(win): excel recalc script runs CalculateFullRebuild and SaveAs(51)',
    excelRecalcPs.includes('CalculateFullRebuild()') && excelRecalcPs.includes('SaveAs($outPath, 51)'), excelRecalcPs);
  const excelPdfPs = msoffice.winScriptFor('excel', 'pdf', false);
  check('msoffice(win): excel pdf script uses ExportAsFixedFormat',
    excelPdfPs.includes('ExportAsFixedFormat(0, $outPath)'), excelPdfPs);
  const pptPdfPs = msoffice.winScriptFor('powerpoint', 'pdf', false);
  check('msoffice(win): powerpoint pdf script opens windowless and saves ppSaveAsPDF(32)',
    pptPdfPs.includes('Presentations.Open($inPath, -1, 0, 0)') && pptPdfPs.includes('SaveAs($outPath, 32)'), pptPdfPs);

  check('msoffice(win): winFailureOf classifies timeout, class-not-reg, access-denied and rpc-busy',
    msoffice.winFailureOf('word', { timedOut: true }).skip === true
      && msoffice.winFailureOf('excel', { code: 1, stderr: '0x80040154 REGDB_E_CLASSNOTREG' }).skip === true
      && msoffice.winFailureOf('powerpoint', { code: 1, stderr: '0x80070005 E_ACCESSDENIED' }).error.code === 'OFFICE_NOT_ALLOWED'
      && msoffice.winFailureOf('word', { code: 1, stderr: '0x80010001 RPC_E_CALL_REJECTED' }).skip === true);

  // i18n catalog parity check
  const en = require(path.join(ROOT, 'node', 'lib', 'i18n', 'en.cjs'));
  const zh = require(path.join(ROOT, 'node', 'lib', 'i18n', 'zh.cjs'));
  const missingZh = Object.keys(en).filter((k) => !Object.hasOwn(zh, k));
  const extraZh = Object.keys(zh).filter((k) => !Object.hasOwn(en, k));
  check('i18n: en.cjs and zh.cjs keys match exactly', missingZh.length === 0 && extraZh.length === 0, { missingZh, extraZh });

  msoffice.forget();
}

async function bundledOfficeCli() {
  const st = await tool('status: reports bundled OfficeCLI and no LibreOffice', 'document_status', {});
  check('status: officecli bundled and available, no libreoffice field',
    st && st.officecli && st.officecli.available === true && st.officecli.source === 'bundled' && st.libreoffice === undefined, st);

  const html = await tool('convert: docx -> html via bundled OfficeCLI', 'document_convert', { input: 'sample-report.docx', format: 'html' });
  check('convert: docx -> html produced file with OfficeCLI',
    html && html.convertedWith && html.convertedWith.startsWith('OfficeCLI') && fs.existsSync(path.join(work, html.output)), html);

  const svg = await tool('convert: pptx -> svg via bundled OfficeCLI', 'document_convert', { input: 'deck.pptx', format: 'svg' });
  check('convert: pptx -> svg produced file with OfficeCLI',
    svg && svg.convertedWith && svg.convertedWith.startsWith('OfficeCLI') && fs.existsSync(path.join(work, svg.output)), svg);

  const recalc = await tool('recalculate: budget.xlsx formulas', 'document_recalculate', { input: 'budget.xlsx' });
  check('recalculate: reports 13 formulas and 2 error cells',
    recalc && recalc.formulas === 13 && recalc.errorCount === 2 && fs.existsSync(path.join(work, recalc.output)), recalc);

  const inspected = await tool('inspect: deck.pptx outline via bundled OfficeCLI', 'document_inspect', { input: 'deck.pptx', view: 'stats' });
  check('inspect: deck.pptx has 4 slides', inspected && inspected.data && inspected.data.slides === 4, inspected);
}

async function wordImages() {
  const zip = require(path.join(ROOT, 'node', 'lib', 'zip.cjs'));
  const baseBytes = fs.readFileSync(path.join(work, 'sample-report.docx'));
  const entries = zip.parse(baseBytes);
  // Minimal valid 1x1 PNG + a 900 KB PNG payload (exceeds 600 KB chunk & 720 KB single JSON-RPC line limit).
  const tinyPng = Buffer.from(
    '89504e470d0a1a0a0000000d49484452000000010000000108060000001f15c4890000000d49444154789c6360000000020001e221bc330000000049454e44ae426082',
    'hex',
  );
  const bigPng = Buffer.concat([tinyPng, Buffer.alloc(900 * 1024, 0x41)]);

  const relsEntry = entries.find((e) => e.name === 'word/_rels/document.xml.rels');
  const relsXml = zip.inflate(relsEntry).toString('utf8').replace(
    '</Relationships>',
    '<Relationship Id="rIdAltImg" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media\\AltImg.PNG"/>'
    + '<Relationship Id="rIdBigImg" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/big.png"/>'
    + '</Relationships>',
  );
  const docEntry = entries.find((e) => e.name === 'word/document.xml');
  const imgPara = '<w:p>'
    + '<w:r><mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006">'
    + '<mc:Choice Requires="wps"><w:drawing><wp:inline xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing">'
    + '<wp:extent cx="1905000" cy="952500"/>'
    + '<a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:graphicData><pic:pic xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture">'
    + '<pic:blipFill><a:blip xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" r:embed="rIdAltImg"/></pic:blipFill>'
    + '</pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></mc:Choice>'
    + '<mc:Fallback><w:pict><v:shape xmlns:v="urn:schemas-microsoft-com:vml" style="width:100pt;height:50pt"><v:imagedata xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" r:id="rIdAltImg"/></v:shape></w:pict></mc:Fallback>'
    + '</mc:AlternateContent></w:r>'
    + '<w:r><w:drawing><wp:inline xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing">'
    + '<wp:extent cx="2857500" cy="1905000"/>'
    + '<a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:graphicData><pic:pic xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture">'
    + '<pic:blipFill><a:blip xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" r:embed="rIdBigImg"/></pic:blipFill>'
    + '</pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r>'
    + '</w:p>';
  const docXml = zip.inflate(docEntry).toString('utf8').replace('</w:body>', `${imgPara}</w:body>`);

  const makeEntry = (name) => ({
    name, nameBytes: Buffer.from(name, 'utf8'), method: 0, crc: 0, compressedSize: 0, size: 0,
    raw: Buffer.alloc(0), flags: 0, time: 0, date: 0, versionMadeBy: 20, internalAttr: 0, externalAttr: 0,
  });
  const extraEntries = [
    ...entries,
    makeEntry('word/media/altimg.png'),
    makeEntry('word/media/big.png'),
  ];
  const docxBytes = zip.build(extraEntries, new Map([
    ['word/_rels/document.xml.rels', Buffer.from(relsXml, 'utf8')],
    ['word/document.xml', Buffer.from(docXml, 'utf8')],
    ['word/media/altimg.png', tinyPng],
    ['word/media/big.png', bigPng],
  ]));
  const home = fs.realpathSync(path.join(sandbox, 'home'));
  const imgDocPath = path.join(home, 'Docs', 'with-images.docx');
  fs.mkdirSync(path.dirname(imgDocPath), { recursive: true });
  fs.writeFileSync(imgDocPath, docxBytes);

  // Open via global Office panel (panelOperation) where remote:true must NOT block local doc-media.
  const opened = await logic.panelOperation({ op: 'open-file', path: imgDocPath });
  const pState = await logic.panelOperation({ op: 'doc-state', docId: opened.docId });
  check('word-images: panel doc-state is remote (no AI) but not shared (allows local media)',
    pState && pState.remote === true && !pState.shared, pState);
  const pUnit = await logic.panelOperation({ op: 'doc-unit', docId: opened.docId, unitId: pState.lastUnitId });
  const imgRuns = (pUnit.items || []).flatMap((it) => (it.look && it.look.r) || []).filter((r) => r.img);
  check('word-images: extracts mc:AlternateContent image once (no fallback duplicate) and large drawing image',
    imgRuns.length === 2 && imgRuns[0].img === 'rIdAltImg' && imgRuns[0].w === 200 && imgRuns[0].h === 100
      && imgRuns[1].img === 'rIdBigImg' && imgRuns[1].w === 300 && imgRuns[1].h === 200, imgRuns);

  const altRes = await logic.panelOperation({ op: 'doc-media', docId: opened.docId, mediaId: 'rIdAltImg' });
  check('word-images: resolves backslash + mixed-case target via panel doc-media in one chunk',
    altRes && altRes.image && altRes.image.mimeType === 'image/png' && !altRes.next
      && Buffer.from(altRes.image.data, 'base64').equals(tinyPng), altRes && { mimeType: altRes.image?.mimeType, next: altRes.next });

  // Large 900 KB image streams cleanly across multiple chunks without hitting RESULT_TOO_LARGE.
  let offset = 0;
  let chunks = 0;
  const parts = [];
  do {
    const res = await logic.panelOperation({ op: 'doc-media', docId: opened.docId, mediaId: 'rIdBigImg', ...(offset ? { offset } : {}) });
    check(`word-images: chunk ${chunks + 1} returned valid image slice`, Boolean(res && res.image && res.image.data), res && { next: res.next });
    parts.push(Buffer.from(res.image.data, 'base64'));
    offset = res.next || 0;
    chunks += 1;
  } while (offset);
  check('word-images: reassembled 900 KB chunked image matches original bytes',
    chunks >= 2 && Buffer.concat(parts).equals(bigPng), { chunks, total: Buffer.concat(parts).length, expected: bigPng.length });
}

async function wordFormatting() {
  const fmtDoc = 'format-test.docx';
  fs.copyFileSync(path.join(work, 'sample-report.docx'), path.join(work, fmtDoc));
  const opened = await ui('word-fmt: open', 'open-file', { path: path.join(work, fmtDoc) });
  const st = await ui('word-fmt: state', 'doc-state', { docId: opened.docId });
  const unit = await ui('word-fmt: read unit', 'doc-unit', { docId: opened.docId, unitId: st.lastUnitId });
  const item = unit.items.find((i) => i.editable && i.value.length >= 6);
  check('word-fmt: found editable paragraph', Boolean(item), item);
  const left = item.value.slice(0, 3);
  const right = item.value.slice(3);
  const saved = await ui('word-fmt: save rich runs (bold, italic, underline, font, size)', 'doc-save', {
    docId: opened.docId,
    unitId: unit.id,
    baseVersion: unit.version,
    edits: [{
      id: item.id,
      value: item.value,
      runs: [
        { text: left, b: true, i: true, u: true, sz: 10.5, f: '微软雅黑' },
        { text: right, b: false, i: false, u: false, sz: 16, f: 'Arial' },
      ],
    }],
  });
  check('word-fmt: edited copy created', Boolean(saved && saved.editing && fs.existsSync(path.join(work, saved.editing))), saved);

  const after = await ui('word-fmt: read formatted unit', 'doc-unit', { docId: opened.docId, unitId: unit.id });
  const updated = after.items.find((i) => i.id === item.id);
  const runList = (updated && updated.look && updated.look.r) || [];
  const runStyles = (after && after.look && after.look.runs) || [];
  const s0 = runList[0] ? runStyles[runList[0].s] : null;
  const s1 = runList[1] ? runStyles[runList[1].s] : null;
  check('word-fmt: preserves bold/italic/underline, half-pt size 10.5/16, and explicit fonts over theme',
    runList.length === 2
      && runList[0].n === left.length && s0 && s0.b === 1 && s0.i === 1 && s0.u === 1 && s0.sz === 10.5 && String(s0.f || '').includes('微软雅黑')
      && runList[1].n === right.length && s1 && !s1.b && !s1.i && !s1.u && s1.sz === 16 && String(s1.f || '').includes('Arial'),
    { runList, s0, s1 });

  // Validate OOXML schema with bundled OfficeCLI: formatting must introduce zero new schema errors.
  const beforeCheck = await tool('word-fmt: baseline schema check', 'document_check', { input: fmtDoc });
  const afterCheck = await tool('word-fmt: validate formatted docx with OfficeCLI', 'document_check', { input: saved.editing });
  check('word-fmt: formatted docx introduces zero new OpenXML schema errors',
    afterCheck && beforeCheck && afterCheck.schemaErrorCount <= beforeCheck.schemaErrorCount,
    { before: beforeCheck?.schemaErrorCount, after: afterCheck?.schemaErrorCount, sample: afterCheck?.schemaErrors?.slice(0, 3) });

  await ui('word-fmt: undo restores original', 'doc-undo', { docId: opened.docId });
}

async function excelFormatting() {
  const fmtXlsx = 'format-test.xlsx';
  fs.copyFileSync(path.join(work, 'budget.xlsx'), path.join(work, fmtXlsx));
  const opened = await ui('excel-fmt: open', 'open-file', { path: path.join(work, fmtXlsx) });
  const st = await ui('excel-fmt: state', 'doc-state', { docId: opened.docId });
  const unit = await ui('excel-fmt: read sheet', 'doc-unit', { docId: opened.docId, unitId: st.lastUnitId });
  const cell = unit.items.find((i) => i.editable && i.value !== '');
  check('excel-fmt: found editable cell', Boolean(cell), cell);

  const saved = await ui('excel-fmt: save cell style (bold, italic, underline, font, size, alignment)', 'doc-save', {
    docId: opened.docId,
    unitId: unit.id,
    baseVersion: unit.version,
    edits: [{
      id: cell.id,
      value: cell.value,
      style: { b: true, i: true, u: true, sz: 14, f: '微软雅黑', ha: 'center' },
    }],
  });
  check('excel-fmt: edited copy created', Boolean(saved && saved.editing && fs.existsSync(path.join(work, saved.editing))), saved);

  const after = await ui('excel-fmt: read formatted sheet', 'doc-unit', { docId: opened.docId, unitId: unit.id });
  const updated = after.items.find((i) => i.id === cell.id);
  const styleIdx = updated && updated.look ? updated.look.s : undefined;
  const stObj = styleIdx !== undefined && after.look && after.look.styles ? after.look.styles[styleIdx] : null;
  check('excel-fmt: preserves bold/italic/underline, size 14, explicit font, and center alignment',
    Boolean(stObj && stObj.b === 1 && stObj.i === 1 && stObj.u === 1 && stObj.sz === 14
      && String(stObj.f || '').includes('微软雅黑') && stObj.ha === 'center'),
    { cellId: cell.id, styleIdx, stObj });

  // Validate OOXML schema with bundled OfficeCLI: cell formatting must introduce zero new schema errors.
  const beforeCheck = await tool('excel-fmt: baseline schema check', 'document_check', { input: fmtXlsx });
  const afterCheck = await tool('excel-fmt: validate formatted xlsx with OfficeCLI', 'document_check', { input: saved.editing });
  check('excel-fmt: formatted xlsx introduces zero new OpenXML schema errors',
    afterCheck && beforeCheck && afterCheck.schemaErrorCount <= beforeCheck.schemaErrorCount,
    { before: beforeCheck?.schemaErrorCount, after: afterCheck?.schemaErrorCount, sample: afterCheck?.schemaErrors?.slice(0, 3) });

  await ui('excel-fmt: undo restores original', 'doc-undo', { docId: opened.docId });
}

async function deckFormatting() {
  const fmtPptx = 'format-test.pptx';
  fs.copyFileSync(path.join(work, 'deck.pptx'), path.join(work, fmtPptx));
  const opened = await ui('deck-fmt: open', 'open-file', { path: path.join(work, fmtPptx) });
  const st = await ui('deck-fmt: state', 'deck-state', { docId: opened.docId });
  const firstSlide = st.slides && st.slides[0];
  check('deck-fmt: has slide', Boolean(firstSlide), st);
  const model = await ui('deck-fmt: read slide', 'deck-slide', { docId: opened.docId, slideId: firstSlide.slideId });
  const shape = model.shapes.find((s) => s.editable && s.paragraphs && s.paragraphs.length > 0);
  check('deck-fmt: found editable shape with style metadata', Boolean(shape && typeof shape.style === 'object'), shape);

  const paras = shape.paragraphs.map((p) => p.text);
  const saved = await ui('deck-fmt: save shape formatting (bold, italic, underline, font, size)', 'deck-save', {
    docId: opened.docId,
    slideId: firstSlide.slideId,
    baseVersion: model.version,
    changes: [{
      shapeId: shape.id,
      paragraphs: paras,
      style: { b: true, i: true, u: true, sz: 24, f: '微软雅黑' },
    }],
  });
  check('deck-fmt: edited copy created', Boolean(saved && saved.editing && fs.existsSync(path.join(work, saved.editing))), saved);

  const after = await ui('deck-fmt: read formatted slide', 'deck-slide', { docId: opened.docId, slideId: firstSlide.slideId });
  const updated = after.shapes.find((s) => s.id === shape.id);
  const s = updated && updated.style;
  check('deck-fmt: preserves bold/italic/underline, size 24, and explicit font',
    Boolean(s && s.b === true && s.i === true && s.u === true && s.sz === 24 && s.f === '微软雅黑'),
    { shapeId: shape.id, style: s });

  // Validate OOXML schema with bundled OfficeCLI: shape formatting must introduce zero new schema errors.
  const beforeCheck = await tool('deck-fmt: baseline schema check', 'document_check', { input: fmtPptx });
  const afterCheck = await tool('deck-fmt: validate formatted pptx with OfficeCLI', 'document_check', { input: saved.editing });
  check('deck-fmt: formatted pptx introduces zero new OpenXML schema errors',
    afterCheck && beforeCheck && afterCheck.schemaErrorCount <= beforeCheck.schemaErrorCount,
    { before: beforeCheck?.schemaErrorCount, after: afterCheck?.schemaErrorCount, sample: afterCheck?.schemaErrors?.slice(0, 3) });

  await ui('deck-fmt: undo restores original', 'deck-undo', { docId: opened.docId });
}


// ---- Fixes from the 0.16.1 review: saving keeps whatever the user did not change.
const zipLib = () => require(path.join(ROOT, 'node', 'lib', 'zip.cjs'));
const partOf = (file, name) => {
  const zip = zipLib();
  const entry = zip.parse(fs.readFileSync(file)).find((e) => e.name === name);
  return entry ? zip.inflate(entry).toString('utf8') : '';
};
const withParts = (from, to, parts) => {
  const zip = zipLib();
  const entries = zip.parse(fs.readFileSync(from));
  fs.writeFileSync(to, zip.build(entries, new Map(Object.entries(parts).map(([name, text]) => [name, Buffer.from(text, 'utf8')]))));
};
const waitFor = async (test) => { for (let i = 0; i < 40 && !test(); i++) await new Promise((resolve) => setTimeout(resolve, 50)); return test(); };

async function excelFormatOnly() {
  const source = path.join(work, 'format-only.xlsx');
  const sheetName = 'xl/worksheets/sheet1.xml';
  const row = '<row r="1" spans="1:6">'
    + '<c r="A1" s="4" t="inlineStr"><is><t>13800138000</t></is></c>'
    + '<c r="B1" s="5"><v>0.30000000000000004</v></c>'
    + '<c r="C1" s="5"><f>1+1</f><v>2</v></c>'
    + '<c r="D1" s="5" t="inlineStr"><is><t>TRUE</t></is></c>'
    + '<c r="E1" s="6" t="inlineStr"><is><t>=SUM(1)</t></is></c>'
    + '<c r="F1" s="6" t="inlineStr"><is><t>\'quoted</t></is></c>'
    + '</row>';
  withParts(path.join(work, 'budget.xlsx'), source, { [sheetName]: partOf(path.join(work, 'budget.xlsx'), sheetName).replace(/<row r="1"[\s\S]*?<\/row>/, row) });
  const opened = await ui('excel-format-only: open', 'open-file', { path: source });
  const st = await ui('excel-format-only: state', 'doc-state', { docId: opened.docId });
  const unit = await ui('excel-format-only: read sheet', 'doc-unit', { docId: opened.docId, unitId: st.lastUnitId });
  const ids = ['A1', 'B1', 'C1', 'D1', 'E1', 'F1'];
  const items = ids.map((id) => unit.items.find((i) => i.id === id));
  check('excel-format-only: cells read as stored', items.every(Boolean) && items[0].value === '13800138000' && items[1].value === '0.30000000000000004'
    && items[2].value === '=1+1' && items[3].value === 'TRUE', items);
  const saved = await ui('excel-format-only: bold and a quoted font name on every cell, values unchanged', 'doc-save', {
    docId: opened.docId, unitId: unit.id, baseVersion: unit.version,
    edits: items.map((i) => ({ id: i.id, value: i.value, style: { b: true, f: 'Seg"oe & <UI>' } })),
  });
  const file = path.join(work, saved.editing);
  const before = partOf(source, sheetName);
  const after = partOf(file, sheetName);
  const cellOf = (xmlText, id) => (new RegExp(`<c r="${id}"[^>]*?(?:/>|>[\\s\\S]*?</c>)`).exec(xmlText) || [''])[0];
  const bare = (cell) => cell.replace(/ s="\d+"/, '');
  check('excel-format-only: type, value and formula of every cell stay as written',
    ids.every((id) => cellOf(before, id) && bare(cellOf(before, id)) === bare(cellOf(after, id))), ids.map((id) => [cellOf(before, id), cellOf(after, id)]));
  check('excel-format-only: the cells point to a new style', ids.every((id) => cellOf(after, id).match(/ s="(\d+)"/)[1] !== cellOf(before, id).match(/ s="(\d+)"/)[1]));
  check('excel-format-only: a font name with quotes is written escaped',
    partOf(file, 'xl/styles.xml').includes('<name val="Seg&quot;oe &amp; &lt;UI&gt;"/>'));
  await ui('excel-format-only: undo', 'doc-undo', { docId: opened.docId });
}

async function wordFormatKeepsRuns() {
  const source = path.join(work, 'keep-runs.docx');
  const original = partOf(path.join(work, 'sample-report.docx'), 'word/document.xml');
  const first = '<w:r w:rsidR="00A1B2C3"><w:rPr><w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman" w:eastAsia="仿宋"/><w:caps/><w:highlight w:val="yellow"/><w:vertAlign w:val="superscript"/></w:rPr><w:t xml:space="preserve">Alpha </w:t></w:r>';
  const second = '<w:r><w:rPr><w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman" w:eastAsia="仿宋"/><w:i/><w:lang w:val="en-US"/></w:rPr><w:t>Beta</w:t></w:r>';
  const paragraph = `<w:p>${first}${second}</w:p>`;
  const at = original.lastIndexOf('<w:sectPr');
  const cut = at > original.lastIndexOf('</w:p>') ? at : original.lastIndexOf('</w:body>');
  withParts(path.join(work, 'sample-report.docx'), source, { 'word/document.xml': original.slice(0, cut) + paragraph + original.slice(cut) });
  const opened = await ui('word-keep-runs: open', 'open-file', { path: source });
  const st = await ui('word-keep-runs: state', 'doc-state', { docId: opened.docId });
  let unit = await ui('word-keep-runs: read unit', 'doc-unit', { docId: opened.docId, unitId: st.lastUnitId });
  const find = (u) => u.items.find((i) => i.value === 'Alpha Beta');
  let item = find(unit);
  if (!item) {
    const last = st.units[st.units.length - 1];
    unit = await ui('word-keep-runs: read last unit', 'doc-unit', { docId: opened.docId, unitId: last.id });
    item = find(unit);
  }
  check('word-keep-runs: found the paragraph with two runs', Boolean(item && item.look && item.look.r && item.look.r.length === 2), item);
  // What the page view sends back: every run's formatting as shown, with only the user's change.
  const shown = (u, it, change) => {
    let at = 0;
    return it.look.r.map((r, i) => {
      const style = u.look.runs[r.s];
      const text = it.value.slice(at, at + r.n);
      at += r.n;
      return { text, b: Boolean(style.b), i: Boolean(style.i), u: Boolean(style.u), s: Boolean(style.s), sz: style.sz, f: String(style.f || '').split('|')[0], ...(change[i] || {}) };
    });
  };
  let saved = await ui('word-keep-runs: bold the second word', 'doc-save', {
    docId: opened.docId, unitId: unit.id, baseVersion: unit.version,
    edits: [{ id: item.id, value: item.value, runs: shown(unit, item, { 1: { b: true } }) }],
  });
  let xmlText = partOf(path.join(work, saved.editing), 'word/document.xml');
  check('word-keep-runs: the run that was not touched stays byte for byte', xmlText.includes(first), xmlText.slice(xmlText.indexOf('Alpha') - 400, xmlText.indexOf('Beta') + 100));
  check('word-keep-runs: bold added to the other run in place, its fonts and language kept',
    xmlText.includes('<w:r><w:rPr><w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman" w:eastAsia="仿宋"/><w:b/><w:bCs/><w:i/><w:lang w:val="en-US"/></w:rPr><w:t xml:space="preserve">Beta</w:t></w:r>'), xmlText.slice(xmlText.indexOf('Beta') - 300, xmlText.indexOf('Beta') + 40));

  unit = await ui('word-keep-runs: read again', 'doc-unit', { docId: opened.docId, unitId: unit.id });
  item = unit.items.find((i) => i.value === 'Alpha Beta');
  saved = await ui('word-keep-runs: new font with a quote for the second word, text typed after it', 'doc-save', {
    docId: opened.docId, unitId: unit.id, baseVersion: unit.version,
    edits: [{ id: item.id, value: 'Alpha Beta!', runs: shown(unit, item, { 1: { f: 'Arial "X"', text: 'Beta!' } }) }],
  });
  xmlText = partOf(path.join(work, saved.editing), 'word/document.xml');
  check('word-keep-runs: the first run is still untouched after a second save', xmlText.includes(first));
  check('word-keep-runs: font replaced for the changed run only, name escaped, other properties kept',
    xmlText.includes('<w:rFonts w:ascii="Arial &quot;X&quot;" w:hAnsi="Arial &quot;X&quot;" w:eastAsia="Arial &quot;X&quot;" w:cs="Arial &quot;X&quot;"/><w:b/><w:bCs/><w:i/><w:lang w:val="en-US"/></w:rPr><w:t xml:space="preserve">Beta!</w:t>'));
  const beforeCheck = await tool('word-keep-runs: baseline schema check', 'document_check', { input: 'keep-runs.docx' });
  const afterCheck = await tool('word-keep-runs: schema check of the edited copy', 'document_check', { input: saved.editing });
  check('word-keep-runs: editing the runs introduces zero new OpenXML schema errors',
    afterCheck && beforeCheck && afterCheck.schemaErrorCount <= beforeCheck.schemaErrorCount,
    { before: beforeCheck && beforeCheck.schemaErrorCount, after: afterCheck && afterCheck.schemaErrorCount });
  await ui('word-keep-runs: undo', 'doc-undo', { docId: opened.docId });
}

async function deckInheritedStyle() {
  const pptx = require(path.join(ROOT, 'node', 'lib', 'pptx.cjs'));
  const { files } = await pptx.load(path.join(work, 'deck.pptx'));
  const info = pptx.deckInfo(files);
  const slide = info.slides[0];
  const part = slide.part;
  const slideXml = files.get(part);
  // The title becomes a placeholder that says nothing itself: size and weight come from the master.
  const bare = slideXml.replace('<p:nvPr></p:nvPr>', '<p:nvPr><p:ph type="title"/></p:nvPr>').replace('<a:rPr lang="en-US" sz="4400" b="1" dirty="0">', '<a:rPr lang="en-US" dirty="0">');
  files.set(part, bare);
  let shape = pptx.slideModel(files, info, slide).shapes[0];
  check('deck-inherit: size of a placeholder comes from the master title style', shape.style.sz === 44 && !shape.style.b, shape.style);
  const masterName = 'ppt/slideMasters/slideMaster1.xml';
  const master = files.get(masterName);
  files.set(masterName, master.replace('<a:defRPr sz="4400" kern="1200">', '<a:defRPr sz="4400" b="1" kern="1200">'));
  shape = pptx.slideModel(files, info, slide).shapes[0];
  check('deck-inherit: bold from the master title style', shape.style.sz === 44 && shape.style.b === true, shape.style);
  files.set(part, bare.replace('<a:rPr lang="en-US" dirty="0">', '<a:rPr lang="en-US" b="0" sz="3000" dirty="0">'));
  shape = pptx.slideModel(files, info, slide).shapes[0];
  check('deck-inherit: what the run says wins over the master', shape.style.sz === 30 && !shape.style.b, shape.style);
  // A plain text box takes the presentation's default size.
  files.set(part, slideXml.replace('<a:rPr lang="en-US" sz="1800" dirty="0">', '<a:rPr lang="en-US" dirty="0">').replace('<a:endParaRPr lang="en-US" sz="1800" dirty="0"/>', ''));
  shape = pptx.slideModel(files, info, slide).shapes[1];
  check('deck-inherit: a text box without a size shows a size', shape.style.sz > 0, shape.style);

  const copy = path.join(work, 'escape-test.pptx');
  fs.copyFileSync(path.join(work, 'deck.pptx'), copy);
  const opened = await ui('deck-escape: open', 'open-file', { path: copy });
  const state = await ui('deck-escape: state', 'deck-state', { docId: opened.docId });
  const model = await ui('deck-escape: read slide', 'deck-slide', { docId: opened.docId, slideId: state.slides[0].slideId });
  const editable = model.shapes.find((s) => s.editable);
  const saved = await ui('deck-escape: save a font name with quotes', 'deck-save', {
    docId: opened.docId, slideId: model.slideId, baseVersion: model.version,
    changes: [{ shapeId: editable.id, paragraphs: editable.paragraphs.map((p) => p.text), style: { f: 'Seg"oe' } }],
  });
  check('deck-escape: typeface written escaped', partOf(path.join(work, saved.editing), 'ppt/slides/slide1.xml').includes('typeface="Seg&quot;oe"'));
  await ui('deck-escape: undo', 'deck-undo', { docId: opened.docId });
}

/** A request from the global Office panel (right sidebar "+" menu), which belongs to no task. */
async function panel(label, op, args, expectError = false) {
  const end = channels.get('office-kit-remote-ppt');
  const reqId = `p${++callId}`;
  end.onmessage({ data: { to: 'brain', reqId, op: 'local', args: { ...args, op } } });
  const found = () => end.replies.find((m) => m.reqId === reqId && m.type === 'result');
  for (let i = 0; i < 2400 && !found(); i++) await new Promise((resolve) => setTimeout(resolve, 50));
  const reply = found();
  const ok = Boolean(reply && reply.ok) !== expectError;
  if (!ok) failures++;
  console.log(`${ok ? 'ok  ' : 'FAIL'} ${label}${ok ? '' : ` -> ${JSON.stringify(reply).slice(0, 300)}`}`);
  return (reply && reply.data) || {};
}

async function panelAsksTheAi() {
  const home = fs.realpathSync(path.join(sandbox, 'home'));
  const dir = path.join(home, 'Panel');
  fs.mkdirSync(dir, { recursive: true });
  for (const name of ['sample-report.docx', 'deck.pptx']) fs.copyFileSync(path.join(__dirname, 'fixtures', name), path.join(dir, name));
  // The task the plugin creates has a folder of its own; the panel's file lies outside it.
  const taskDir = path.join(sandbox, 'tmp', 'panel-task');
  fs.mkdirSync(taskDir, { recursive: true });
  const taskContext = (id) => ({ session_id: id, workdir: fs.realpathSync(taskDir), workdir_is_local: true, workdir_is_read_only: false });

  const base = created.length;
  const task1 = `panel-task-${base + 1}`;
  const task2 = `panel-task-${base + 2}`;
  const opened = await panel('panel: open a Word file', 'open-file', { path: path.join(dir, 'sample-report.docx') });
  const docId = opened.docId;
  const state = await panel('panel: Word state', 'doc-state', { docId });
  check('panel: the editor may ask the AI', state.remote === true && state.panelAi === true, { remote: state.remote, panelAi: state.panelAi });
  const unit = await panel('panel: read a section', 'doc-unit', { docId, unitId: state.lastUnitId });
  const item = unit.items.find((i) => i.editable);
  const asked = await panel('panel: ask the AI', 'doc-ask', { docId, unitId: unit.id, range: unit.range, baseVersion: unit.version, instruction: 'Improve', targetId: item.id });
  check('panel: a task was created for the file', created.length === base + 1 && created.at(-1).title === 'Office · sample-report.docx', created);
  check('panel: the request went to that task', asked.sent === true && sent.at(-1)?.target?.id === task1, sent.at(-1)?.target);
  const requestId = asked.request && asked.request.requestId;
  await tool('panel: the task reads the request', 'document_read_section', { request_id: requestId }, false, taskContext(task1));
  await tool('panel: the task proposes', 'document_propose_edit', { request_id: requestId, edits: [{ id: item.id, value: 'From the panel' }] }, false, taskContext(task1));
  await tool('panel: another task cannot read the request', 'document_read_section', { request_id: requestId }, true, taskContext('someone-else'));
  const waiting = await panel('panel: state shows the proposal', 'doc-state', { docId });
  check('panel: proposal listed', (waiting.requests || []).some((r) => r.requestId === requestId && r.proposal), waiting.requests);
  await panel('panel: apply the proposal', 'doc-resolve', { docId, requestId, action: 'apply' });
  const again = await panel('panel: reopen the same file', 'open-file', { path: path.join(dir, 'sample-report.docx') });
  check('panel: reopening keeps the handed file', again.docId === docId, { again: again.docId, docId });
  const listed = await panel('panel: list files', 'state', {});
  check('panel: the file is listed once', listed.docs.filter((d) => d.name === 'sample-report.docx').length === 1, listed.docs);
  const fresh = await panel('panel: read the section again', 'doc-unit', { docId, unitId: unit.id, range: unit.range });
  await panel('panel: ask again', 'doc-ask', { docId, unitId: unit.id, range: unit.range, baseVersion: fresh.version, instruction: 'Shorter', targetId: item.id });
  check('panel: a second request reuses the task', created.length === base + 1 && sent.at(-1)?.target?.id === task1, created);

  const deck = await panel('panel: open a deck', 'open-file', { path: path.join(dir, 'deck.pptx') });
  const deckState = await panel('panel: deck state', 'deck-state', { docId: deck.docId });
  check('panel: the deck may ask the AI', deckState.panelAi === true, deckState.panelAi);
  const slide = await panel('panel: read a slide', 'deck-slide', { docId: deck.docId, slideId: deckState.slides[0].slideId });
  const shape = slide.shapes.find((s) => s.editable);
  const deckAsk = await panel('panel: ask the AI about a slide', 'deck-ask', { docId: deck.docId, slideId: slide.slideId, baseVersion: slide.version, instruction: 'Shorter' });
  check('panel: the deck gets its own task', created.length === base + 2 && sent.at(-1)?.target?.id === task2, created);
  const deckRequest = deckAsk.request && deckAsk.request.requestId;
  await tool('panel: the deck task reads the request', 'presentation_read_slide', { request_id: deckRequest }, false, taskContext(task2));
  await tool('panel: the deck task proposes', 'presentation_propose_slide_edit', { request_id: deckRequest, changes: [{ shape_id: shape.id, paragraphs: ['Short'] }] }, false, taskContext(task2));
  await panel('panel: apply the deck proposal', 'deck-resolve', { docId: deck.docId, requestId: deckRequest, action: 'apply' });
}

async function revealPackages() {
  const home = fs.realpathSync(path.join(sandbox, 'home'));
  const dir = path.join(home, 'Reveal');
  fs.mkdirSync(path.join(dir, 'Tool.app'), { recursive: true });
  fs.mkdirSync(path.join(dir, 'Plain'), { recursive: true });
  fs.copyFileSync(path.join(work, 'budget.xlsx'), path.join(dir, 'a.xlsx'));
  const listed = await ui('reveal: list a folder with an application inside', 'files', { path: dir });
  const names = listed.folders.map((f) => f.name);
  check(process.platform === 'darwin' ? 'reveal: macOS applications are not listed as folders' : 'reveal: folders listed',
    process.platform === 'darwin' ? names.join() === 'Plain' : names.includes('Plain'), names);
  if (process.platform !== 'darwin') return;
  fs.rmSync(openLog, { force: true });
  const lastOpen = async () => {
    await waitFor(() => fs.existsSync(openLog));
    const line = fs.readFileSync(openLog, 'utf8').trim();
    fs.rmSync(openLog, { force: true });
    return line;
  };
  await ui('reveal: an application folder', 'reveal', { path: path.join(dir, 'Tool.app') });
  check('reveal: an application is selected in Finder, never launched', await lastOpen() === `-R ${path.join(dir, 'Tool.app')}`);
  await ui('reveal: a plain folder', 'reveal', { path: path.join(dir, 'Plain') });
  check('reveal: a plain folder is opened', await lastOpen() === path.join(dir, 'Plain'));
  await ui('reveal: a file', 'reveal', { path: path.join(dir, 'a.xlsx') });
  check('reveal: a file is selected in Finder', await lastOpen() === `-R ${path.join(dir, 'a.xlsx')}`);
}

(async () => {
  try {
    await tool('unknown tool refused', 'no_such_tool', {}, true);
    await tool('path outside the task folder refused', 'presentation_open', { input: '../outside.pptx' }, true);
    await msOfficeStaging();
    await filePicker();
    await wordImages();
    await wordFormatting();
    await excelFormatting();
    await deckFormatting();
    await excelFormatOnly();
    await wordFormatKeepsRuns();
    await deckInheritedStyle();
    await revealPackages();
    await panelAsksTheAi();
    await bundledOfficeCli();
    await presentation();
    await document('sample-report.docx', 'Edited paragraph');
    await document('budget.xlsx', '42');
    if (RENDER) {
      await tool('render a sheet', 'document_render', { input: 'budget.xlsx', pages: [1] });
      await tool('render a slide', 'document_render', { input: 'deck.pptx', pages: [1] });
      await tool('preview: open deck.pptx', 'document_preview', { input: 'deck.pptx', page: 1 });
      const pState = await ui('preview: list task previews', 'state', {});
      const page1 = await ui('preview: fetch page 1', 'page', { docId: pState.current, page: 1 });
      check('preview: deck page 1 returned SVG image via OfficeCLI',
        Boolean(page1 && page1.image && page1.image.data && page1.image.mimeType === 'image/svg+xml' && page1.renderer && page1.renderer.startsWith('OfficeCLI')),
        page1 && { renderer: page1.renderer, mimeType: page1.image && page1.image.mimeType, bytes: page1.image && page1.image.data.length });
      const thumbs = await ui('pptx: thumbnails via OfficeCLI SVG', 'deck-thumbs', { docId: pState.current, from: 1, count: 4 });
      check('pptx: returned all 4 slide thumbnails', Boolean(thumbs && thumbs.pageCount === 4 && thumbs.images && thumbs.images.length === 4), thumbs && { pageCount: thumbs.pageCount, count: thumbs.images && thumbs.images.length });
    }
  } finally {
    child.stdin.end();
    fs.rmSync(sandbox, { recursive: true, force: true });
  }
  console.log(failures ? `${failures} check(s) failed` : 'all checks passed');
  process.exitCode = failures ? 1 : 0;
})();
