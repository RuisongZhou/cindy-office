'use strict';
const assert = require('node:assert/strict');
const fs = require('node:fs');
const path = require('node:path');
const zip = require('../node/lib/zip.cjs');

module.exports = async ({ word, excel, ppt, work, fresh, invoke, open, enter, inline, hold, held, release, count, para, box, docSave, pptSave }) => {
  const saved = f => f.locator('#status').filter({ hasText: '已保存到' }).waitFor();
  const unknown = f => f.locator('#status.error').filter({ hasText: '结果未知' }).waitFor();
  const change = async (f, file, value) => {
    if (file === word) return f.locator(para).fill(value);
    if (file === ppt) {
      await f.locator(box).first().press('Enter');
      return f.locator('.sbody').fill(value);
    }
    await f.locator('td.de-cell').first().press('F2');
    await f.locator('.de-cell-editor').fill(value);
  };
  await require('./card-conflicts.cjs')({ word, excel, ppt, work, fresh, open, enter, inline, hold, held, release, count, para, box, docSave, pptSave });

  for (const file of [word, excel, ppt]) {
    const { result, contains } = await fresh(file, 'partial');
    const f = await open(result);
    for (let i = 0; i < 2; i++) {
      await hold(f, file === ppt ? 'deck-state' : 'doc-unit');
      await f.locator('button.eb-heading').click();
      await held(f);
      await inline(f);
      await enter(f);
      await release(f);
      if (!i) await inline(f);
    }
    await change(f, file, 'BlurInPrompt');
    if (file === ppt) {
      await f.evaluate(() => { window.fail = 'deck-save'; });
      await inline(f);
      await f.locator('#status.error button').waitFor();
      await f.evaluate(() => { window.fail = null; });
      await f.locator('.preview .st').nth(1).click();
      await f.locator('#dialog:not(:has(.sbody)) .actions button').first().waitFor();
      await f.locator('#dialog:not(:has(.sbody)) button').first().focus();
      await f.page().locator('#outside').click();
      await f.locator('.sbody').waitFor();
      assert.equal(await count(f, 'deck-save'), 1, 'dismiss the prompt without replaying the failed write');
      await f.locator(pptSave).click();
      await saved(f);
      await change(f, ppt, 'BlurInPrompt2');
      await f.page().locator('#outside').click();
    } else {
      if (file === excel) await f.locator('.de-sheet-tab').nth(1).click();
      else await f.locator('#refresh').click();
      await f.locator('#dialog .actions').waitFor();
      await f.page().locator('#outside').click();
    }
    await saved(f);
    assert(!await f.locator('#dialog:not(:has(.sbody)) .actions').isVisible());
    assert(contains(file === ppt ? 'BlurInPrompt2' : 'BlurInPrompt'));
    await f.page().close();
    console.log('ok   N1/N6 repeated partial opens and blur', file);
  }

  {
    const { result, ui } = await fresh(excel, 'cross');
    const f = await open(result, { fastTimeout: true });
    await enter(f);
    await change(f, excel, 'SameValue');
    await f.evaluate(() => { window.loseReply = 'doc-save'; });
    await f.locator(docSave).click();
    await unknown(f);
    await f.locator('.de-sheet-tab').nth(1).click();
    await f.locator('#dialog .actions button').nth(1).click();
    await f.locator('.de-sheet-tab.is-active').filter({ hasText: '汇总' }).waitFor();
    await change(f, excel, 'SameValue');
    await f.locator(docSave).click();
    await saved(f);
    assert.equal(await count(f, 'doc-save'), 2);
    for (const unitId of ['s1', 's2']) assert.equal((await ui('doc-unit', { unitId })).items[0].value, 'SameValue');
    await f.page().close();
    console.log('ok   N2 lost reply on s1, discarded, identical value actually written to s2');
  }

  {
    const { result, contains } = await fresh(word, 'styles');
    const f = await open(result);
    await enter(f);
    const format = async key => {
      await f.locator(para).click();
      await f.locator('.de-fmt-' + key + ':visible').click();
      await f.locator(docSave).click();
    };
    await hold(f, 'doc-unit');
    await format('i');
    await held(f);
    assert(await f.locator('#docEditor').evaluate(el => el.inert));
    await release(f);
    await saved(f);
    await format('b');
    await saved(f);
    await f.locator('#undo:enabled').waitFor();
    await inline(f);
    await enter(f);
    await f.locator(para).click();
    for (const k of ['i', 'b']) assert.equal(await f.locator('.de-fmt-' + k + ':visible').getAttribute('aria-pressed'), 'true');
    await f.locator(para).fill('ReloadFailure');
    await f.evaluate(() => { window.fail = 'doc-unit'; window.code = 'OFFLINE'; });
    await f.locator(docSave).click();
    await f.locator('#status.error').filter({ hasText: '重新载入失败' }).waitFor();
    assert(contains('ReloadFailure') && await f.locator('#docEditor').evaluate(el => el.inert));
    await f.evaluate(() => { window.fail = null; });
    await f.locator('#refresh').click();
    await f.waitForFunction(() => !document.querySelector('#docEditor').inert);
    assert.equal(await f.locator(para).innerText(), 'ReloadFailure');
    await f.page().close();
    console.log('ok   N3 blocked through reload, italic + bold, undo, reload failure and recovery');
  }

  {
    const { result } = await fresh(ppt, 'mixed');
    const f = await open(result);
    await enter(f);
    await f.locator(box).first().press('Enter');
    await f.locator('.dfmt-size').selectOption('24');
    const src = path.join(work, 'mixed-deck.pptx');
    const entries = zip.parse(fs.readFileSync(src));
    const part = 'ppt/slides/slide1.xml';
    const xml = zip.inflate(entries.find(e => e.name === part)).toString().replace('<a:t>Office 插件</a:t>',
      '<a:t>Office </a:t></a:r><a:r><a:rPr lang="en-US" sz="6300" b="1"/><a:t>插件</a:t>');
    assert(xml.includes('sz="6300"'));
    fs.writeFileSync(src, zip.build(entries, new Map([[part, Buffer.from(xml)]])));
    await inline(f);
    await f.locator('#status.error button').click();
    await f.locator(pptSave).click();
    await f.locator('.shape-conflict').waitFor();
    assert.equal(await count(f, 'deck-save'), 1);
    assert(!fs.existsSync(src.replace('.pptx', '.edited.pptx')));
    const read = await invoke('presentation_read_slide', { input: 'mixed-deck.pptx', slide: 1 });
    assert(!read.isError && !JSON.stringify(read).includes('fingerprint'));
    await f.page().close();
    console.log('ok   N4 mixed 63pt run requires consent, fingerprints private');
  }

  for (const file of [excel, ppt]) {
    const { result } = await fresh(file, 'ambiguous');
    const f = await open(result, { fastTimeout: true });
    await enter(f);
    const deck = file === ppt;
    const save = f.locator(deck ? pptSave : docSave);
    const op = deck ? 'deck-save' : 'doc-save';
    if (deck) await f.locator(box).first().press('Enter');
    else await f.locator('td.de-cell').first().focus();
    await f.locator(deck ? '.dfmt-i' : '.de-fmt-i:visible').click();
    await f.evaluate(op => { window.loseReply = op; }, op);
    await save.click();
    await unknown(f);
    await save.click();
    await f.locator(deck ? '.shape-conflict' : '#dialog').filter({ hasText: '已经生效' }).waitFor();
    assert.equal(await count(f, op), 1);
    await f.page().close();
    console.log('ok   D1/D2 format-only lost reply requires consent', file);
  }

  for (const type of ['text', 'format']) {
    for (const state of ['written', 'unwritten', 'conflict']) {
      const { result, ui } = await fresh(word, type + state);
      const f = await open(result, { fastTimeout: true });
      await enter(f);
      if (type === 'format') {
        await f.locator(para).click();
        await f.locator('.de-fmt-i:visible').click();
      } else await f.locator(para).fill('DraftAfterLoss');
      await f.evaluate(written => { window[written ? 'loseReply' : 'offline'] = 'doc-save'; }, state === 'written');
      await f.locator(docSave).click();
      await unknown(f);
      if (state === 'conflict') {
        const model = await ui('doc-unit', { unitId: 'w1' });
        const item = model.items.find(it => it.id === 'p3');
        const edit = type === 'format' ? { id: 'p3', value: item.value, runs: [{ text: item.value, b: true }] } : { id: 'p3', value: 'Other' };
        await ui('doc-save', { unitId: 'w1', baseVersion: model.version, edits: [edit] });
      }
      await f.locator(docSave).click();
      if (state === 'written') {
        await f.locator('#dialog').filter({ hasText: '已经生效' }).waitFor();
      } else if (state === 'conflict') {
        await f.locator('#dialog button.primary').waitFor();
        await hold(f, 'doc-unit');
        await f.locator('#dialog button.primary').click();
        await held(f);
        await inline(f);
        await enter(f);
        await release(f);
        assert(!/保存中|正在保存/.test(await f.locator('#status').innerText()));
        if (type === 'text') assert.equal(await f.locator(para).innerText(), 'DraftAfterLoss');
        else assert.equal(await f.locator('.de-fmt-i:visible').getAttribute('aria-pressed'), 'true');
      } else await saved(f);
      assert.equal(await count(f, 'doc-save'), state === 'unwritten' ? 2 : 1);
      await f.page().close();
      console.log('ok   D1/M5 version conflict and interrupted reload', type, state);
    }
  }

  for (const file of [word, ppt]) {
    const deck = file === ppt;
    const { result } = await fresh(file, 'receipts');
    const f = await open(result);
    await enter(f);
    const shape = deck && await f.locator(box).first().getAttribute('data-shape-id');
    await hold(f, deck ? 'deck-ask' : 'doc-ask');
    await f.locator(deck ? '#deckAsk' : '.de-ai-head .de-primary').press('Enter');
    const area = f.locator(deck ? 'textarea[data-role=ask]' : '.de-ask-area');
    await area.fill('Shorten');
    await area.press('Control+Enter');
    await held(f);
    await change(f, file, 'TypingDuringAsk');
    await release(f);
    const req = await f.locator('[data-request]').first().getAttribute('data-request');
    assert(!await f.locator('#status').filter({ hasText: '发送中' }).count());
    if (deck) await hold(f, 'deck-proposal-preview');
    const proposal = deck
      ? await invoke('presentation_propose_slide_edit', { request_id: req, changes: [{ shape_id: shape, paragraphs: ['Short'] }] })
      : await invoke('document_propose_edit', { request_id: req, edits: [{ id: 'p1', value: 'Short' }] });
    assert(!proposal.isError);
    if (deck) {
      await held(f);
      await f.locator('.sbody').fill('TypingDuringPreview');
      await release(f);
      await f.locator('img.after').waitFor();
      assert.equal(await f.locator('.sbody').innerText(), 'TypingDuringPreview');
    } else {
      await f.locator('[data-request] .de-diff').waitFor();
      assert.equal(await f.locator(para).innerText(), 'TypingDuringAsk');
    }
    await f.page().close();
    console.log('ok   N7/N8 receipt, polling and preview survive input', file);
  }

  {
    const { result } = await fresh(word, 'refused');
    const f = await open(result);
    await enter(f);
    await change(f, word, 'Denied');
    await f.evaluate(() => { window.fail = 'doc-save'; window.code = 'READ_ONLY'; });
    await f.locator(docSave).click();
    await f.locator('#status.error').filter({ hasText: 'save failed' }).waitFor();
    assert.equal(await f.locator(para).innerText(), 'Denied');
    await f.page().close();
    console.log('ok   N9 explicit refusal kept original error');
  }
};
