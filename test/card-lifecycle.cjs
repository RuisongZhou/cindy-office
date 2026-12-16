'use strict';
// Regression cases for the iframe lifecycle, delayed replies and real conflicts.
// Uses the SDK harness in cards.cjs and fresh copies of the fixture files.
const assert = require('node:assert/strict');
const fs = require('node:fs');
const path = require('node:path');
const zip = require('../node/lib/zip.cjs');

module.exports = async ({ open, invoke, work }) => {
  const word = 'sample-report.docx';
  const ppt = 'deck.pptx';
  const excel = 'budget.xlsx';
  const para = '[data-item-id=p3] .de-t';
  const box = '.slide.current .box:not(.locked)';
  const docSave = '.de-toolbar .de-primary';
  const pptSave = '[data-role=deck-save]';
  const inline = f => f.evaluate(() => update({ displayMode: 'inline' }));
  const enter = async f => {
    await f.locator('button.eb-heading').click();
    await f.locator('.de-pw,td.de-cell,.slide.current .box').first().waitFor();
    await f.waitForFunction(() => innerHeight > 500 && !OfficePreview.busy);
    await f.waitForTimeout(150);
  };
  const hold = (f, op) => f.evaluate(op => { window.release = null; window.hold = op; }, op);
  const held = f => f.waitForFunction(() => !!window.release);
  const release = async f => {
    await f.evaluate(() => release());
    await f.waitForTimeout(300);
  };
  const count = (f, op) => f.evaluate(op => calls.filter(c => c.op === op).length, op);
  const fresh = async (file, prefix, args = {}) => {
    const input = prefix + '-' + file;
    fs.copyFileSync(path.join(__dirname, 'fixtures', file), path.join(work, input));
    const result = await invoke(file === ppt ? 'presentation_open' : 'document_open', { input, ...args });
    const docId = (result._meta.officeDeck || result._meta.officeDocument).docId;
    const ui = async (op, fields) => {
      const reply = await invoke('presentation_ui', { op, docId, ...fields });
      assert(!reply.isError, JSON.stringify(reply));
      return reply.structuredContent;
    };
    const contains = text => {
      const copy = path.join(work, input.replace(/\.(\w+)$/, '.edited.$1'));
      return fs.existsSync(copy) && zip.parse(fs.readFileSync(copy)).some(e => e.name.endsWith('.xml') && zip.inflate(e).includes(text));
    };
    return { result, ui, contains };
  };

  await require('./card-recovery.cjs')({ word, excel, ppt, work, fresh, invoke, open, enter, inline, hold, held, release, count, para, box, docSave, pptSave });

  for (const file of [word, excel, ppt]) {
    const { result, contains } = await fresh(file, 'destroy');
    const f = await open(result, { remote: true });
    await enter(f);
    assert(!await f.locator('#export').isVisible() && !await f.locator('#saveToReveal').isVisible());
    if (file === ppt) await f.locator(box).first().press('Enter');
    if (file === excel) await f.locator('td.de-cell').first().press('F2');
    const input = f.locator(file === word ? para : file === ppt ? '.sbody' : '.de-cell-editor');
    await input.fill('BeforeDestroy');
    await f.page().locator('#outside').click();
    await f.waitForFunction(() => calls.some(c => /-save$/.test(c.op)), null, { timeout: 1200 });
    await f.evaluate(() => app.onteardown());
    await f.page().evaluate(() => document.querySelector('iframe').remove());
    assert(contains('BeforeDestroy'));
    await f.page().close();
    console.log('ok   A3/A4/B5 blur before teardown, remote controls', file);
  }

  {
    const { result, contains } = await fresh(word, 'late', { unit_id: 'w21' });
    const f = await open(result, { lateResult: true });
    await enter(f);
    await f.locator('[data-item-id=p21].is-selected').waitFor();
    assert.equal(await count(f, 'doc-unit'), 1);
    await f.locator('[data-item-id=p21] .de-t').fill('LateResult');
    await inline(f);
    await f.locator('#status').filter({ hasText: '已保存到' }).waitFor();
    assert(contains('LateResult'));
    await enter(f);
    await f.locator('[data-item-id=p21].is-selected').waitFor();
    assert(await f.locator('#saveToReveal').isVisible());
    for (const [flag, message] of [['cancelDownload', '已取消下载'], ['downloadError', '下载失败'], ['', '已下载']]) {
      await f.evaluate(flag => { window.cancelDownload = flag === 'cancelDownload'; window.downloadError = flag === 'downloadError'; }, flag);
      await f.locator('#export').click();
      await f.locator('#status').filter({ hasText: message }).waitFor();
    }
    const payload = await f.evaluate(() => downloads.at(-1));
    assert(payload.uri.endsWith('.docx') && payload.blob.startsWith('UEs'));
    await hold(f, 'doc-state');
    await f.locator('#refresh').click();
    await held(f);
    const field = f.locator('[data-item-id=p21] .de-t');
    await field.fill('SameTurnInput');
    await release(f);
    assert.equal(await field.innerText(), 'SameTurnInput');
    const before = await count(f, 'doc-save');
    await f.locator('.de-word-bar select').first().focus();
    await f.waitForTimeout(100);
    assert.equal(await count(f, 'doc-save'), before, 'internal focus did not save');
    await f.page().locator('#outside').click();
    await f.locator('#status').filter({ hasText: '已保存到' }).waitFor();
    await f.waitForTimeout(300);
    assert(contains('SameTurnInput'));
    assert(await field.evaluate(el => {
      const top = el.closest('.de-workspace').getBoundingClientRect().top;
      return !document.hasFocus() && el.closest('.is-selected') !== null && Math.abs(el.getBoundingClientRect().top - top) < 80;
    }), 'blur save preserved selection and scroll without stealing focus');
    await f.page().close();
    console.log('ok   B2/B5/B7 delayed duplicate result, precise title, download receipts');
  }

  {
    const { result, contains } = await fresh(word, 'timeout');
    const f = await open(result, { initial: true, fastTimeout: true });
    await enter(f);
    await f.locator(para).fill('WriteOnce');
    await f.evaluate(() => { window.loseReply = 'doc-save'; });
    await inline(f);
    await enter(f);
    assert.equal(await f.locator(para).innerText(), 'WriteOnce');
    await f.locator('#status').filter({ hasText: '结果未知' }).waitFor({ timeout: 2500 });
    assert(contains('WriteOnce'));
    const reads = await count(f, 'doc-state');
    await f.locator(docSave).click();
    await f.locator('#dialog').filter({ hasText: '已经生效' }).waitFor();
    assert(await count(f, 'doc-state') > reads);
    assert.equal(await count(f, 'doc-save'), 1);
    await f.page().close();
    console.log('ok   B3 lost acknowledgement, immediate return and read-before-retry');
  }

  for (const op of ['doc-state', 'doc-resolve']) {
    const { result, contains, ui } = await fresh(word, op);
    if (op === 'doc-resolve') {
      const model = await ui('doc-unit', { unitId: 'w1' });
      const proposal = await invoke('document_propose_edit', { input: op + '-' + word,
        unit_id: 'w1', base_version: model.version, edits: [{ id: 'p3', value: 'OlderChange' }] });
      assert(!proposal.isError);
    }
    const f = await open(result);
    await enter(f);
    await hold(f, op);
    await f.locator(op === 'doc-state' ? '#refresh' : '[data-request] .de-primary').click();
    await held(f);
    await inline(f);
    await enter(f);
    await f.locator(para).fill('NewDraft');
    await release(f);
    assert.equal(await f.locator(para).innerText(), 'NewDraft');
    await inline(f);
    await f.locator('#status').filter({ hasText: op === 'doc-state' ? '已保存到' : '有未保存' }).waitFor();
    assert.equal(await count(f, 'doc-save'), 1);
    if (op === 'doc-state') assert(contains('NewDraft'));
    else {
      await f.locator('#status').click();
      assert.equal(await f.locator(para).innerText(), 'NewDraft');
    }
    await f.page().close();
    console.log('ok   B1 previous turn cannot discard new draft', op);
  }

  {
    const { result, ui } = await fresh(word, 'focus');
    const f = await open(result);
    await enter(f);
    await f.page().locator('#outside').click();
    const model = await ui('doc-unit', { unitId: 'w1' });
    await ui('doc-save', { unitId: 'w1', baseVersion: model.version, edits: [{ id: 'p3', value: 'Seed' }] });
    // A write outside the worker leaves the task index's file stat stale.
    const copy = path.join(work, 'focus-sample-report.edited.docx');
    const entries = zip.parse(fs.readFileSync(copy));
    const name = 'word/document.xml';
    const xml = zip.inflate(entries.find(e => e.name === name)).toString().replace('Seed', 'ExternalFocus');
    fs.writeFileSync(copy, zip.build(entries, new Map([[name, Buffer.from(xml)]])));
    await f.locator(para).focus();
    await f.locator(para).filter({ hasText: 'ExternalFocus' }).waitFor({ timeout: 5000 });
    await f.locator(para).fill('DuringRefresh');
    await f.evaluate(() => {
      Object.defineProperty(document, 'hidden', { value: true });
      document.dispatchEvent(new Event('visibilitychange'));
    });
    await f.waitForFunction(() => calls.some(c => c.op === 'doc-save'));
    await f.evaluate(() => app.onteardown());
    assert.equal(await count(f, 'doc-save'), 1);
    await f.page().close();
    console.log('ok   B6/A3 focus sees external change, hidden flushes once');
  }

  {
    const { result, contains, ui } = await fresh(ppt, 'versions', { slide: 2 });
    const f = await open(result);
    await enter(f);
    const slideId = await f.locator('.slide.current').getAttribute('data-id');
    assert.equal(slideId, (await ui('deck-state')).slides[1].slideId);
    const shapeId = await f.locator(box).first().getAttribute('data-shape-id');
    const edit = async text => {
      await f.locator(box).first().press('Enter');
      await f.locator('.sbody').fill(text);
    };
    await edit('FirstSave');
    await hold(f, 'deck-state');
    await f.locator(pptSave).click();
    await held(f);
    assert(await f.locator('#viewer').evaluate(el => el.inert));
    await release(f);
    await edit('SecondSave');
    await f.locator(pptSave).click();
    await f.locator('#modal').waitFor({ state: 'hidden' });
    await f.waitForFunction(() => !document.querySelector('#viewer').inert);
    assert(contains('SecondSave') && await count(f, 'deck-save') === 2);
    console.log('ok   B4/B7 PPT title and consecutive saves across a delayed refresh');

    for (const same of [false, true]) {
      const draft = same ? 'NeedsConsent' : 'SeparateBox';
      await edit(draft);
      const model = await ui('deck-slide', { slideId });
      const external = model.shapes.find(s => s.editable && (s.id === shapeId) === same);
      assert(external);
      await ui('deck-save', { slideId, baseVersion: model.version,
        changes: [{ shapeId: external.id, paragraphs: ['ExternalBox'] }] });
      await inline(f);
      await f.locator('#status.error').filter({ hasText: '有未保存' }).waitFor();
      await f.locator('#status').click();
      await f.locator(pptSave).click();
      if (same) {
        await f.locator('.latest-text').filter({ hasText: 'ExternalBox' }).waitFor();
        assert.equal(await f.locator('.sbody').innerText(), draft);
        assert(!contains(draft));
        await f.locator('.shape-conflict button').filter({ hasText: '覆盖' }).click();
      }
      await f.locator('#modal').waitFor({ state: 'hidden' });
      await f.waitForFunction(() => !document.querySelector('#viewer').inert);
      assert(contains(draft));
    }
    await edit('DiscardDraft');
    const model = await ui('deck-slide', { slideId });
    await ui('deck-save', { slideId, baseVersion: model.version,
      changes: [{ shapeId, paragraphs: ['KeepExternal'] }] });
    await inline(f);
    await f.locator('#status.error button').click();
    await f.locator(pptSave).click();
    await f.locator('.shape-conflict button').filter({ hasText: '放弃' }).click();
    await f.locator('#modal').waitFor({ state: 'hidden' });
    assert(contains('KeepExternal') && !contains('DiscardDraft'));
    await f.page().close();
    console.log('ok   B8 real PPT conflicts on other and same box, explicit overwrite');
  }
};
