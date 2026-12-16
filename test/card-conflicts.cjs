'use strict';
const assert = require('node:assert/strict');
const path = require('node:path');
const fs = require('node:fs');
const zip = require('../node/lib/zip.cjs');

module.exports = async ({ word, excel, ppt, work, fresh, open, enter, inline, hold, held, release, count, para, box, docSave, pptSave }) => {
  for (const kind of ['sheetOrder', 'fmtOnly', 'sameCount', 'retryExit', 'refreshTabs']) {
    const sheet = kind === 'sheetOrder' || kind === 'refreshTabs';
    const file = sheet ? excel : word;
    const { result, ui } = await fresh(file, kind);
    const f = await open(result);
    await enter(f);
    const unit = () => ui('doc-unit', { unitId: sheet ? 's1' : 'w1' });
    const original = await unit();
    const target = sheet ? 'A10' : 'p3';
    const value = model => model.items.find(item => item.id === target).value;
    if (sheet) {
      // A10 is blank on both sheets. Text equality cannot catch a swapped sheet.
      await f.locator('td[data-item-id=A10]').press('F2');
      await f.locator('.de-cell-editor').fill('CardDraft');
      await f.locator('.de-cell-editor').press('Enter');
    } else if (kind === 'fmtOnly') {
      await f.locator(para).click();
      await f.locator('.de-fmt-i:visible').click();
    } else await f.locator(para).fill('CardDraft');

    if (sheet || kind === 'sameCount') {
      const src = path.join(work, kind + '-' + file);
      const entries = zip.parse(fs.readFileSync(src));
      const part = sheet ? 'xl/workbook.xml' : 'word/document.xml';
      const before = zip.inflate(entries.find(e => e.name === part)).toString();
      let after;
      if (kind === 'sameCount') {
        const ps = before.match(/<w:p[ >][\s\S]*?<\/w:p>/g);
        after = before.replace(ps[2], 'SWAP_MARK').replace(ps[3], ps[2]).replace('SWAP_MARK', ps[3]);
      } else if (kind === 'sheetOrder') {
        after = before.replace(/(<sheet [^>]+\/>)(<sheet [^>]+\/>)/, '$2$1');
      } else after = before.replace('name="汇总 2"', 'name="Renamed"');
      assert.notEqual(after, before);
      fs.writeFileSync(src, zip.build(entries, new Map([[part, Buffer.from(after)]])));
    } else {
      await ui('doc-save', { unitId: 'w1', baseVersion: original.version,
        edits: [{ id: kind === 'fmtOnly' ? 'p3' : 'p4', value: 'OtherUserText' }] });
    }
    const changed = await unit();
    if (kind === 'sheetOrder') {
      assert.notEqual(changed.label, original.label);
      assert.equal(value(changed), value(original));
    } else if (kind === 'sameCount') {
      assert.equal(changed.paragraphCount, original.paragraphCount);
      assert.notEqual(value(changed), value(original));
    }
    await f.locator(docSave).click();
    await f.locator('#dialog button.primary').click();
    if (kind === 'retryExit' || kind === 'refreshTabs') {
      await f.waitForFunction(() => !document.querySelector('#docEditor').inert);
      if (sheet) {
        assert.equal(await f.locator('.de-sheet-tab').nth(1).innerText(), 'Renamed');
        assert.equal(await f.locator('.de-sheet-tab.is-active').innerText(), original.label);
        await f.page().locator('#outside').click();
      } else await inline(f);
      await f.locator('#status').filter({ hasText: '已保存到' }).waitFor();
      const saved = await unit();
      assert.equal(value(saved), 'CardDraft');
      if (!sheet) assert.equal(saved.items.find(it => it.id === 'p4').value, 'OtherUserText');
      assert.equal(await count(f, 'doc-save'), 2);
    } else {
      const list = await f.locator('#dialog textarea[readonly]').inputValue();
      assert(list.includes(target) && list.includes(kind === 'fmtOnly' ? '仅修改格式' : 'CardDraft'));
      await f.locator('#dialog [data-cancel]').click();
      assert.equal(await f.locator('.is-dirty').count(), 1);
      if (sheet) assert.equal(await f.locator('.de-sheet-tab.is-active').innerText(), original.label);
      if (kind === 'fmtOnly') {
        assert.equal(await f.locator('.de-fmt-i:visible').getAttribute('aria-pressed'), 'true');
        assert.equal(await f.locator(para).innerText(), value(original));
      } else assert((await f.locator('.de-workspace').innerText()).includes('CardDraft'));
      await inline(f);
      await f.locator('#status.error button').waitFor();
      assert.equal(await count(f, 'doc-save'), 1);
      const latest = await unit();
      assert.equal(latest.version, changed.version);
      assert.equal(value(latest), value(changed));
    }
    await f.page().close();
    console.log('ok   restore drafts', kind);
  }

  for (const kind of ['insert', 'delete', 'formula', 'number', 'anchor', 'covered']) {
    const doc = kind === 'insert' || kind === 'delete';
    const file = doc ? word : excel;
    const { result } = await fresh(file, kind);
    const f = await open(result);
    await enter(f);
    const value = kind === 'formula' ? '=SUM(B4:C4)' : '3456';
    const edit = async (address, text) => {
      await f.locator('td[data-item-id=' + address + ']').press('F2');
      await f.locator('.de-cell-editor').fill(text);
      await f.locator('.de-cell-editor').press('Enter');
    };
    if (doc) {
      await f.locator(para).fill('WordDraft');
      await f.locator('[data-item-id=p4] .de-t').fill('AnotherDraft');
    } else {
      await edit(kind === 'covered' ? 'C2' : 'B2', value);
      if (kind === 'covered') await edit('A2', 'AnotherDraft');
    }
    await f.evaluate(() => { window.offline = 'doc-save'; });
    await f.locator(docSave).click();
    await f.locator('#status.error').filter({ hasText: '结果未知' }).waitFor();
    const src = path.join(work, kind + '-' + file);
    const entries = zip.parse(fs.readFileSync(src));
    const part = doc ? 'word/document.xml' : 'xl/worksheets/sheet1.xml';
    const before = zip.inflate(entries.find(e => e.name === part)).toString();
    let after;
    if (doc) {
      after = before.replace(/<w:p[ >][\s\S]*?<\/w:p>/g, p => !p.includes('Office 插件') ? p
        : kind === 'delete' ? '' : p.replace(/w14:paraId="\w+"/g, 'w14:paraId="70EB1234"') + p);
    } else if (kind === 'formula' || kind === 'number') {
      after = before.replace('<c r="B2" s="8"><v>1200</v></c>',
        '<c r="B2" s="8" t="inlineStr"><is><t>' + (kind === 'number' ? '1200' : value) + '</t></is></c>');
    } else {
      after = before.replace('</sheetData>', '</sheetData><mergeCells count="1"><mergeCell ref="B2:C2"/></mergeCells>')
        .replace('<c r="C2" s="8"><v>1300</v></c>', '');
    }
    assert.notEqual(after, before);
    fs.writeFileSync(src, zip.build(entries, new Map([[part, Buffer.from(after)]])));
    await f.locator(docSave).click();
    await f.locator('#dialog').filter({ hasText: '已经生效' }).waitFor();
    assert.equal(await count(f, 'doc-save'), 1);
    if (doc || kind === 'covered') {
      await f.locator('#dialog button.primary').click();
      const list = f.locator('#dialog textarea[readonly]');
      const text = await list.inputValue();
      assert(text.includes('AnotherDraft') && text.includes(doc ? 'WordDraft' : 'C2  3456'));
      await f.locator('#dialog [data-cancel]').click();
      assert.equal(await f.locator('.is-dirty').count(), 2);
      assert((await f.locator('.de-workspace').innerText()).includes('AnotherDraft'));
      assert((await f.locator('.de-workspace').innerText()).includes(doc ? 'WordDraft' : '3456'));
      await f.locator(docSave).click();
      await f.locator('#dialog button.primary').click();
      await list.waitFor();
      await f.locator('#dialog .actions button').first().click();
      await f.waitForFunction(() => !document.querySelector('.is-dirty') && !document.querySelector('#docEditor').inert);
    }
    assert(!fs.existsSync(src.replace(/\.(\w+)$/, '.edited.$1')));
    await f.page().close();
    console.log('ok   M1/M2/M3 changed version requires consent, no silent write', kind);
  }

  const { result, ui } = await fresh(ppt, 'bold');
  const f = await open(result);
  await enter(f);
  const slideId = await f.locator('.slide.current').getAttribute('data-id');
  const shapeId = await f.locator(box).first().getAttribute('data-shape-id');
  const bold = async () => (await ui('deck-slide', { slideId })).shapes.find(s => s.id === shapeId).style.b;
  const leave = () => f.page().locator('#outside').click();
  await f.locator(box).first().press('Enter');
  await leave();
  assert(await f.locator('.sbody').isVisible());
  assert.equal(await count(f, 'deck-save'), 0);
  await f.locator('.sbody').focus();
  await f.locator('.dfmt-b').click();
  await hold(f, 'deck-slide');
  await leave();
  await held(f);
  assert(!await f.locator('.sbody').isVisible() && await f.locator('#viewer').evaluate(el => el.inert));
  assert(!await bold());
  await release(f);
  await f.locator(box).first().press('Enter');
  assert.equal(await f.locator('.dfmt-b').getAttribute('aria-pressed'), 'false');
  await f.locator('.dfmt-b').click();
  await inline(f);
  await f.locator('#status').filter({ hasText: '已保存到' }).waitFor();
  assert(await bold());
  assert.equal(await count(f, 'deck-save'), 2);
  await enter(f);
  await f.locator(box).first().press('Enter');
  await f.locator('.sbody').fill('ReloadSlide');
  await f.evaluate(() => { window.fail = 'deck-slide'; window.code = 'OFFLINE'; });
  await f.locator(pptSave).click();
  await f.locator('#status.error').filter({ hasText: '重新载入失败' }).waitFor();
  assert(await f.locator('#viewer').evaluate(el => el.inert));
  await f.evaluate(() => { window.fail = null; });
  await f.locator('#status button').click();
  await f.waitForFunction(() => !document.querySelector('#viewer').inert);
  assert.equal(await f.locator(box).first().getAttribute('title'), 'ReloadSlide');
  await f.page().close();
  console.log('ok   M4 PPT blur closes dirty box, reload lock and retry, bold restored on disk');
};
