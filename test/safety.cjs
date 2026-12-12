'use strict';

const assert = require('node:assert/strict');
const { spawnSync } = require('node:child_process');
const fs = require('node:fs');
const fsp = require('node:fs/promises');
const os = require('node:os');
const path = require('node:path');

const fixtures = path.join(__dirname, 'fixtures');
const work = process.argv[2];

if (!work) {
  const sandbox = fs.realpathSync(fs.mkdtempSync(path.join(os.tmpdir(), 'office-kit-safety-')));
  try {
    const home = path.join(sandbox, 'home');
    const tmp = path.join(sandbox, 'tmp');
    const project = path.join(sandbox, 'work');
    for (const dir of [home, tmp, project]) fs.mkdirSync(dir);
    const result = spawnSync(process.execPath, [__filename, project], {
      env: { ...process.env, HOME: home, USERPROFILE: home, LOCALAPPDATA: home, TMPDIR: tmp, TEMP: tmp, TMP: tmp, OFFICE_KIT_NO_MSOFFICE: '1' },
      stdio: 'inherit',
    });
    if (result.error) throw result.error;
    process.exitCode = result.status ?? 1;
  } finally { fs.rmSync(sandbox, { recursive: true, force: true }); }
} else {
  const { test } = require('node:test');
  const { withIndex, previewPage, imageChunk, panelAdopt } = require('../node/lib/ops/preview.cjs');
  const deck = require('../node/lib/deck/index.cjs');
  const document = require('../node/lib/document/editor.cjs');
  const officecli = require('../node/lib/officecli.cjs');
  const { stageRenderSource } = require('../node/lib/ops/shared.cjs');
  const { verifyRecordedFile } = require('../node/lib/paths.cjs');
  const ops = require('../node/lib/ops/tools.cjs');
  const dir = (name) => fs.mkdtempSync(path.join(work, name));
  const fixture = (root, input) => fs.copyFileSync(path.join(fixtures, input), path.join(root, input));
  const context = (sessionId, workdir = work) => ({ sessionId, workdir, local: true, readOnly: false });
  const tick = () => {};
  const getRecord = (docId) => withIndex((index) => ({ dirty: false, value: index[docId] }));

  async function firstSlide(ctx, docId) {
    const state = await deck.deckState({ sessionId: ctx.sessionId, docId });
    return deck.slideDetail({ sessionId: ctx.sessionId, docId, slideId: state.slides[0].slideId });
  }

  function saveDeck(ctx, docId, slide, value) {
    const shape = slide.shapes.find((item) => item.editable);
    return deck.saveSlide({
      sessionId: ctx.sessionId, docId, access: ctx, slideId: slide.slideId, baseVersion: slide.version,
      changes: [{ shapeId: shape.id, paragraphs: shape.paragraphs.map((p, i) => i === 0 ? value : p.text) }],
    });
  }

  test('indexed preview, deck read and export reject a symlink outside the recorded root', async (t) => {
    const root = dir('recorded-');
    const foreign = dir('outside-');
    fixture(root, 'deck.pptx');
    fixture(foreign, 'deck.pptx');
    const ctx = context('path-test', root);
    const opened = await deck.openDeck({ sessionId: ctx.sessionId, input: 'deck.pptx', ctx });
    const params = { sessionId: ctx.sessionId, docId: opened.docId, slideId: opened.slideId, page: 1 };
    await fsp.unlink(path.join(root, 'deck.pptx'));
    try { await fsp.symlink(path.join(foreign, 'deck.pptx'), path.join(root, 'deck.pptx'), 'file'); }
    catch (error) {
      if (!['EPERM', 'EACCES', 'ENOSYS', 'ENOTSUP', 'EOPNOTSUPP'].includes(error.code)) throw error;
      t.skip(`Cannot create a test symlink on this system (${error.code})`);
      return;
    }
    const operations = [
      ['preview read', () => previewPage(params, tick)],
      ['deck read', () => deck.slideDetail(params)],
      ['deck export', () => deck.exportChunk(params)],
    ];
    for (const [title, operation] of operations) {
      await t.test(title, () => assert.rejects(operation,
        (error) => ['PATH_NOT_ALLOWED', 'NOT_FOUND'].includes(error.code) && !error.message.includes(foreign)));
    }
  });

  test('indexed reads refuse a different file opened after path verification', async (t) => {
    const checks = [
      ['deck read', 'deck.pptx', null, (params) => deck.slideDetail({ ...params, slideId: '256' })],
      ['deck export', 'deck.pptx', null, deck.exportChunk],
      ['Word read', 'sample-report.docx', document.open, document.unit],
      ['Word export', 'sample-report.docx', document.open, document.exportChunk],
      ['render input', 'deck.pptx', null, (params) => previewPage({ ...params, page: 1 }, tick)],
    ];
    for (const [title, input, open, read] of checks) {
      await t.test(title, async () => {
        const root = dir('fd-');
        const file = path.join(root, input);
        fixture(root, input);
        const ctx = context('fd-' + title.replace(' ', '-'), root);
        // Register the PPT record without warming its pages, which would compete for the open hook.
        const item = open ? await open({ input, sessionId: ctx.sessionId, ctx }) : await withIndex((index) => {
          const docId = require('node:crypto').randomBytes(16).toString('hex');
          index[docId] = { sessionId: ctx.sessionId, path: file, root, name: input, display: input, family: 'impress', lastUsed: Date.now() };
          return { value: { docId } };
        });
        const replacement = path.join(root, 'replacement');
        await fsp.copyFile(file, replacement);
        const originalOpen = fsp.open;
        let swapped = false;
        fsp.open = async (name, ...args) => {
          if (name === file && !swapped) {
            swapped = true;
            await fsp.rename(replacement, file);
          }
          return originalOpen(name, ...args);
        };
        try {
          await assert.rejects(() => read({ docId: item.docId, sessionId: ctx.sessionId, unitId: item.unitId, item }),
            (error) => ['PATH_NOT_ALLOWED', 'NOT_FOUND'].includes(error.code) && !error.message.includes(root));
          assert(swapped);
        } finally { fsp.open = originalOpen; }
      });
    }
  });

  test('the Word preview hands only a private file to the render engine', async () => {
    const root = dir('render-input-');
    const input = 'sample-report.docx';
    fixture(root, input);
    const ctx = context('render-input', root);
    const item = await document.open({ input, sessionId: ctx.sessionId, ctx });
    const documentInfo = officecli.documentInfo;
    const stop = new Error('stop before image rendering');
    let engineInput;
    officecli.documentInfo = async (file) => { engineInput = file; throw stop; };
    try {
      await assert.rejects(() => previewPage({ docId: item.docId, sessionId: ctx.sessionId, page: 1 }, tick), (error) => error === stop);
      assert.notEqual(engineInput, path.join(root, input));
      assert.equal(path.basename(path.dirname(engineInput)), 'render-inputs');
      assert.deepEqual(fs.readFileSync(engineInput), fs.readFileSync(path.join(root, input)));
    } finally { officecli.documentInfo = documentInfo; }
  });

  test('a long-running worker trims old render snapshots and keeps recent ones', async () => {
    const root = dir('render-trim-');
    const input = path.join(root, 'report.docx');
    const record = { path: input, root, name: 'report.docx' };
    const now = Date.now;
    const start = now();
    Date.now = () => start;
    try {
      const oldCopies = [];
      for (let revision = 0; revision < 130; revision++) {
        await fsp.writeFile(input, `revision ${revision}`);
        oldCopies.push(await stageRenderSource(verifyRecordedFile(record), 'writer', record.name));
      }
      // The first trim started during warmup. Let it finish, then age the old snapshots.
      const past = new Date(start - 17 * 60 * 1000);
      for (const old of oldCopies) await fsp.utimes(old.path, past, past);
      // Reopening a copy just before trimming refreshes its protection.
      const recent = await stageRenderSource(verifyRecordedFile(record), 'writer', record.name);
      Date.now = () => start + 61 * 1000;
      await fsp.writeFile(input, 'latest revision');
      const latest = await stageRenderSource(verifyRecordedFile(record), 'writer', record.name);
      for (let attempt = 0; attempt < 100 && (await fsp.readdir(latest.root)).length > 128; attempt++) {
        await new Promise((resolve) => setTimeout(resolve, 10));
      }
      assert((await fsp.readdir(latest.root)).length <= 128);
      assert.equal(await fsp.readFile(latest.path, 'utf8'), 'latest revision');
      assert.equal(await fsp.readFile(recent.path, 'utf8'), 'revision 129');
    } finally { Date.now = now; }
  });

  test('engine errors display known paths without dropping the engine advice', async () => {
    const root = dir('redact-');
    const staging = dir('private-render-');
    const file = path.join(staging, 'snapshot-hash.docx');
    const source = { path: file, root: staging, inputPath: path.join(root, 'report.docx'), taskRoot: root, display: 'report.docx' };
    const util = require('../node/lib/util.cjs');
    const office = require('../node/lib/msoffice.cjs');
    const advice = 'Install Chrome or retry with a supported browser.';
    await fsp.writeFile(file, 'temporary document');
    const raw = `Cannot open snapshot-hash.docx ("${file}") from "${source.inputPath}". ${advice}`;
    const extra = `Check "${root}/assets/fonts" before retrying.`;
    const run = util.run;
    util.run = async (command, args, options) => {
      if (args.includes('screenshot') || args.includes('html')) {
        return { code: 1, stdout: JSON.stringify({ success: false, error: { code: 'NO_SCREENSHOT_BACKEND', error: raw, suggestion: extra } }), stderr: '' };
      }
      return run(command, args, options);
    };
    const safe = (message) => !message.includes(root) && !message.includes(staging) && !message.includes('snapshot-hash');
    try {
      const results = await Promise.allSettled([
        officecli.renderScreenshot(file, 'writer', path.join(staging, 'output.png'), { cwd: staging, source }),
        officecli.documentInfo(file, 'writer', { cwd: staging, source }),
        Promise.reject(office.winFailureOf('word', { code: 1, stderr: raw }, { source }).error),
      ]);
      assert(results.every(({ status, reason }) => status === 'rejected' && safe(reason.message) &&
        reason.message.includes('report.docx') && reason.message.includes(advice)));
      assert(safe(results[0].reason.hint) && results[0].reason.hint.includes('before retrying'));
      const win = util.engineErrorText('Open c:/WORK\\Reports\\Example.docx. Other C:/Workstation stays.', {
        platform: 'win32', source: { path: 'C:\\Work\\Reports\\Example.DOCX', root: 'C:\\Work', display: 'Example.docx' },
      });
      assert.equal(win, 'Open Example.docx. Other C:/Workstation stays.');
    } finally { util.run = run; }
  });

  test('unknown task write permission is rejected before edit, fill, convert or recalculate', async (t) => {
    const root = dir('write-permission-');
    fixture(root, 'sample-report.docx');
    fixture(root, 'budget.xlsx');
    const operations = [
      ['edit', (ctx) => officecli.edit({ ctx, input: 'blank.pptx', create: true, overwrite: true, operations: [
        { command: 'add', parent: '/', type: 'slide' },
      ] }, tick)],
      ['fill', (ctx) => officecli.fill({ ctx, template: 'sample-report.docx', output: 'filled.docx', overwrite: true, data: {} }, tick)],
      ['convert', (ctx) => ops.convert({ ctx, input: 'sample-report.docx', format: 'html' }, tick)],
      ['recalculate', (ctx) => ops.recalculate({ ctx, input: 'budget.xlsx', output: 'budget.xlsx', overwrite: true }, tick)],
    ];
    for (const readOnly of [null, undefined]) {
      for (const [title, operation] of operations) {
        await t.test(`${title}, readOnly=${readOnly}`, () =>
          assert.rejects(() => operation({ ...context('read-only', root), readOnly }), { code: 'PLAN_UNKNOWN' }));
      }
    }
    await assert.rejects(() => officecli.edit({ ctx: { ...context('read-only', root), readOnly: true } }, tick), { code: 'READ_ONLY_TASK' });
  });

  test('concurrent opens of one deck in one task share one record and edit history', async () => {
    const root = dir('same-open-');
    fixture(root, 'deck.pptx');
    const ctx = context('concurrent-open', root);
    const args = { input: 'deck.pptx', ctx, sessionId: ctx.sessionId };
    const opened = await Promise.all(Array.from({ length: 4 }, () => deck.openDeck(args)));
    assert.equal(new Set(opened.map(item => item.docId)).size, 1);
    const first = await firstSlide(ctx, opened[0].docId);
    await saveDeck(ctx, opened[0].docId, first, 'visible from the other window');
    const second = await firstSlide(ctx, opened[1].docId);
    assert.notEqual(first.version, second.version);
    await assert.rejects(saveDeck(ctx, opened[1].docId, first, 'stale'), { code: 'VERSION_CONFLICT' });
  });

  test('concurrent first saves from separate sessions publish independent intact PPTX copies', async () => {
    const root = dir('concurrent-');
    fixture(root, 'deck.pptx');
    const first = context('first', root);
    const second = context('second', root);
    const a = await deck.openDeck({ sessionId: first.sessionId, input: 'deck.pptx', ctx: first });
    const b = await deck.openDeck({ sessionId: second.sessionId, input: 'deck.pptx', ctx: second });
    const [slideA, slideB] = await Promise.all([firstSlide(first, a.docId), firstSlide(second, b.docId)]);
    const [one, two] = await Promise.all([
      saveDeck(first, a.docId, slideA, 'First task'),
      saveDeck(second, b.docId, slideB, 'Second task'),
    ]);
    assert.notEqual(a.docId, b.docId);
    assert.deepEqual([one.editing, two.editing].sort(), ['deck.edited (2).pptx', 'deck.edited.pptx']);
    for (const [ctx, id, result, phrase] of [[first, a.docId, one, 'First task'], [second, b.docId, two, 'Second task']]) {
      const record = await getRecord(id);
      assert.equal(record.editPath, path.join(root, result.editing));
      const live = await firstSlide(ctx, id);
      assert(live.shapes.some((shape) => shape.paragraphs.some((p) => p.text === phrase)));
    }
    assert.deepEqual(fs.readFileSync(path.join(root, 'deck.pptx')), fs.readFileSync(path.join(fixtures, 'deck.pptx')));
  });

  test('a file created after first-save name selection is never overwritten', async () => {
    const root = dir('collision-');
    fixture(root, 'deck.pptx');
    const ctx = context('collision', root);
    const item = await deck.openDeck({ sessionId: ctx.sessionId, input: 'deck.pptx', ctx });
    const slide = await firstSlide(ctx, item.docId);
    const rival = path.join(root, 'deck.edited.pptx');
    const protectedBytes = fs.readFileSync(path.join(fixtures, 'deck.pptx'));
    const writeFile = fsp.writeFile;
    fsp.writeFile = async function (file, ...args) {
      if (path.dirname(file) === root && file.endsWith('.tmp')) fs.writeFileSync(rival, protectedBytes, { flag: 'wx' });
      return writeFile(file, ...args);
    };
    try {
      const saved = await saveDeck(ctx, item.docId, slide, 'My copy');
      assert.equal(saved.editing, 'deck.edited (2).pptx');
      assert.deepEqual(fs.readFileSync(rival), protectedBytes);
    } finally { fsp.writeFile = writeFile; }
  });

  test('first save falls back to exclusive copying on a disk without hard links', async () => {
    const root = dir('no-links-');
    fixture(root, 'deck.pptx');
    const ctx = context('no-links', root);
    const item = await deck.openDeck({ sessionId: ctx.sessionId, input: 'deck.pptx', ctx });
    const slide = await firstSlide(ctx, item.docId);
    const rival = path.join(root, 'deck.edited.pptx');
    const protectedBytes = fs.readFileSync(path.join(fixtures, 'deck.pptx'));
    const link = fsp.link;
    fsp.link = async (_source, destination) => {
      if (destination === rival) fs.writeFileSync(rival, protectedBytes, { flag: 'wx' });
      throw Object.assign(new Error('hard links unavailable'), { code: 'EPERM' });
    };
    try {
      const saved = await saveDeck(ctx, item.docId, slide, 'My copy');
      assert.equal(saved.editing, 'deck.edited (2).pptx');
      assert.deepEqual(fs.readFileSync(rival), protectedBytes);
      assert((await firstSlide(ctx, item.docId)).shapes.some((s) => s.paragraphs.some((p) => p.text === 'My copy')));
    } finally { fsp.link = link; }
  });

  test('first-save retry refuses to publish after the source changed', async () => {
    const root = dir('retry-');
    fixture(root, 'deck.pptx');
    const ctx = context('retry', root);
    const item = await deck.openDeck({ sessionId: ctx.sessionId, input: 'deck.pptx', ctx });
    const slide = await firstSlide(ctx, item.docId);
    const link = fsp.link;
    fsp.link = async (file, target) => {
      if (!target.endsWith('deck.edited.pptx')) return link(file, target);
      await fsp.appendFile(path.join(root, 'deck.pptx'), 'source changed');
      throw Object.assign(new Error('name taken'), { code: 'EEXIST' });
    };
    try {
      await assert.rejects(() => saveDeck(ctx, item.docId, slide, 'My copy'), { code: 'VERSION_CONFLICT' });
      assert.equal((await getRecord(item.docId)).editPath, undefined);
    } finally { fsp.link = link; }
  });

  test('a parent replaced by a file yields a path-free error for indexed exports', async () => {
    const root = dir('enotdir-');
    const folder = path.join(root, 'folder');
    fs.mkdirSync(folder);
    fixture(folder, 'sample-report.docx');
    fixture(folder, 'deck.pptx');
    const ctx = context('enotdir', root);
    const presentation = await deck.openDeck({ sessionId: ctx.sessionId, input: 'folder/deck.pptx', ctx });
    const item = await document.open({ sessionId: ctx.sessionId, input: 'folder/sample-report.docx', ctx });
    const params = { docId: item.docId, sessionId: ctx.sessionId, unitId: item.unitId, access: ctx };
    const unit = await document.unit(params);
    const editable = unit.items.find((entry) => entry.editable);
    await document.save({ ...params, baseVersion: unit.version, edits: [{ id: editable.id, value: 'Before replacing the parent' }] });
    await fsp.rename(folder, path.join(root, 'old-folder'));
    await fsp.writeFile(folder, 'a file in place of the folder');
    const safeError = (name) => (error) => error.code === 'NOT_FOUND' && !error.message.includes(work) && error.message.includes(name);
    await Promise.all([
      assert.rejects(() => document.exportChunk(params), safeError('sample-report.docx')),
      assert.rejects(() => deck.exportChunk({ docId: presentation.docId, sessionId: ctx.sessionId }), safeError('deck.pptx')),
    ]);
  });

  test('an expired preview chunk can be replaced by requesting the page again', async () => {
    const root = dir('expired-chunk-');
    fixture(root, 'deck.pptx');
    const ctx = context('expired-chunk', root);
    const originalInfo = officecli.documentInfo;
    const originalSvg = officecli.viewSvg;
    const now = Date.now;
    const svg = '<svg width="1" height="1">' + ' '.repeat(700000) + '</svg>';
    officecli.documentInfo = async () => ({ pageCount: 1, version: 'chunk-grant-test' });
    officecli.viewSvg = async () => ({ svg, width: 1, height: 1 });
    try {
      const item = await deck.openDeck({ sessionId: ctx.sessionId, input: 'deck.pptx', ctx });
      const params = { docId: item.docId, sessionId: ctx.sessionId, chunked: true, page: 1 };
      const first = (await previewPage(params, tick)).result.image.chunks;
      const read = (id) => imageChunk({ ...params, id, offset: 0 });
      await read(first.id);
      const later = now() + 6 * 60 * 1000;
      Date.now = () => later;
      await assert.rejects(() => read(first.id), { code: 'PREVIEW_EXPIRED' });
      const renewed = (await previewPage(params, tick)).result.image.chunks;
      assert.notEqual(renewed.id, first.id);
      assert.equal(Buffer.from((await read(renewed.id)).result.data, 'base64').subarray(0, 4).toString(), '<svg');
    } finally {
      Date.now = now;
      officecli.documentInfo = originalInfo;
      officecli.viewSvg = originalSvg;
    }
  });

  test('the panel adopts a nested file into its own folder and saves only a sibling copy', async () => {
    const root = dir('panel-');
    fixture(root, 'sample-report.docx');
    const panel = context('office-panel');
    const target = context('panel-task');
    const item = await document.open({ sessionId: panel.sessionId, input: path.join(root, 'sample-report.docx'), ctx: panel, picked: true });
    await panelAdopt({ docId: item.docId, from: panel.sessionId, to: target.sessionId, panelSession: panel.sessionId });
    const payload = { sessionId: target.sessionId, docId: item.docId, unitId: item.unitId, access: target };
    const unit = await document.unit(payload);
    const editable = unit.items.find((entry) => entry.editable);
    await document.save({ ...payload, baseVersion: unit.version, edits: [{ id: editable.id, value: 'Panel copy' }] });
    const record = await getRecord(item.docId);
    assert.deepEqual(fs.readFileSync(path.join(root, 'sample-report.docx')), fs.readFileSync(path.join(fixtures, 'sample-report.docx')));
    assert.equal(record.editPath, path.join(root, 'sample-report.edited.docx'));
    assert.equal(record.root, root);
    assert.equal(record.editDisplay, 'sample-report.edited.docx');
  });
}
