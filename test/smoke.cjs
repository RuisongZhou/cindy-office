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
const logic = vm.createContext({
  cindy, console, setTimeout, clearTimeout, TextEncoder, crypto: globalThis.crypto,
  BroadcastChannel: class { postMessage() {} },
  localStorage: { getItem: (k) => store.get(k) ?? null, setItem: (k, v) => store.set(k, String(v)) },
});
vm.runInContext(fs.readFileSync(path.join(ROOT, 'main.js'), 'utf8'), logic, { filename: 'main.js' });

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
  fs.copyFileSync(path.join(work, 'sample-report.docx'), path.join(home, 'Docs', 'mine.docx'));

  const first = await ui('file list: opens in the home folder', 'files', {});
  check('file list: home folder first, with its folders', first.dir === home && first.folders.some((f) => f.name === 'Docs'), first);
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

  // The global panel: no task, the home folder, no AI.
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
  check('panel: writable, without AI requests', panelDeck.readOnly === false && panelDeck.remote === true, panelDeck);
  const s1 = await panel('panel: read slide', { op: 'deck-slide', docId: deckDoc.docId, slideId: panelDeck.slides[0].slideId });
  const box = s1.shapes.find((x) => x.editable);
  await panel('panel: save', { op: 'deck-save', docId: deckDoc.docId, slideId: s1.slideId, baseVersion: s1.version,
    changes: [{ shapeId: box.id, paragraphs: box.paragraphs.map((x) => `${x.text}?`) }] });
  await panel('panel: AI requests refused', { op: 'deck-ask', docId: deckDoc.docId, slideId: s1.slideId, instruction: 'x' }, true);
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

(async () => {
  try {
    await tool('unknown tool refused', 'no_such_tool', {}, true);
    await tool('path outside the task folder refused', 'presentation_open', { input: '../outside.pptx' }, true);
    await msOfficeStaging();
    await filePicker();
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
