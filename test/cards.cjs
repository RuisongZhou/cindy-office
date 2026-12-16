'use strict';
// NODE_PATH=<directory containing playwright-core> node test/sync.cjs --cards
// Only the SDK and injected failures are simulated. Every successful write goes
// through main.js and the source worker. Check the actual edited ZIP packages.
const assert = require('node:assert/strict');
const fs = require('node:fs');
const path = require('node:path');
const { chromium } = require('playwright-core');
const zip = require('../node/lib/zip.cjs');
const shots = process.env.OFFICE_CARD_SCREENSHOTS;
function changePart(file, part, modify) {
  const entries = zip.parse(fs.readFileSync(file));
  const before = zip.inflate(entries.find(e => e.name === part)).toString();
  const after = modify(before);
  assert.notEqual(after, before);
  fs.writeFileSync(file, zip.build(entries, new Map([[part, Buffer.from(after)]])));
}

module.exports = async ({ source, session, work }) => {
  const browser = await chromium.launch({ channel: 'chrome', headless: true });
  const errors = [];
  let id = 0;
  async function invoke(tool, args, readOnly = false) {
    const callId = 'card-' + ++id;
    const reply = await new Promise(resolve => {
      source.results.set(callId, msg => { if (msg.type === 'tool-result') resolve(msg); });
      source.onHostMessage({ type: 'tool-call', callId, tool, args: { ...args,
        session_context: { ...session, workdir_is_read_only: readOnly } } });
    });
    source.results.delete(callId);
    assert(reply.ok, reply.message);
    return reply.result;
  }

  const open = (result, options) => require('./app-frame.cjs')({ browser, errors, invoke, result, options });

  async function exercise(input) {
    const ppt = input.endsWith('pptx');
    const word = input.endsWith('docx');
    const kind = ppt ? 'ppt' : word ? 'word' : 'excel';
    const src = path.join(work, input);
    const copy = src.replace(/\.(\w+)$/, '.edited.$1');
    if (ppt) changePart(src, 'ppt/slides/slide4.xml', s => s.replace('<p:sld ', '<p:sld show="0" '));
    const original = fs.readFileSync(src);
    const contains = value => zip.parse(fs.readFileSync(copy)).some(e => e.name.endsWith('.xml') && zip.inflate(e).includes(value));
    const result = await invoke(ppt ? 'presentation_open' : 'document_open', { input });
    const file = result._meta.officeDocument || result._meta.officeDeck;
    const page = await open(result);
    const loc = selector => page.locator(selector);
    const heading = loc('button.eb-heading');
    const tags = loc(ppt ? '.preview .sslot .st' : '.doc-strip button');
    const saveOp = ppt ? 'deck-save' : 'doc-save';
    const save = loc(ppt ? '[data-role="deck-save"]' : '.de-toolbar .de-primary');
    const count = op => page.evaluate(op => calls.filter(c => c.op === op).length, op);
    const mode = displayMode => page.evaluate(displayMode => update({ displayMode }), displayMode);
    const inline = async () => {
      await mode('inline');
      await page.waitForFunction(() => OfficeEmbed.kind !== 'card-editor' && !document.querySelector('#status').innerText.includes('正在保存'));
      await page.waitForFunction(() => innerHeight < 300);
      await heading.waitFor();
      assert(!await loc('#viewer').isVisible());
      assert(!await loc('#modal').isVisible());
      assert(await page.evaluate(() => !scrollY && document.body.offsetHeight < 300));
    };
    const shot = async state => {
      if (!shots) return;
      fs.mkdirSync(shots, { recursive: true });
      for (const theme of ['light', 'dark']) {
        await page.page().emulateMedia({ colorScheme: theme });
        await page.evaluate(theme => update({ theme }), theme);
        await page.waitForTimeout(300);
        await loc('body').screenshot({ path: path.join(shots, [kind, state, theme].join('-') + '.png') });
      }
    };
    const at = async index => {
      const target = ppt ? await tags.nth(index).evaluate(el => el.parentElement.dataset.id) : file.units[index].id;
      const sheet = !ppt && !word && await tags.nth(index).textContent();
      const current = ppt ? loc('.slide.current[data-id="' + target + '"]')
        : word ? loc('.de-pw.is-selected[data-item-id="p' + target.slice(1) + '"]') : loc('.de-sheet-tab.is-active').filter({ hasText: sheet });
      await current.waitFor();
      await page.waitForFunction(() => innerHeight > 500 && !OfficePreview.busy);
      if (ppt) await current.locator(index === 3 ? '.chips button' : '.box').first().waitFor();
      if (!ppt && !word) assert.equal(await current.innerText(), sheet);
      assert(await current.evaluate(el => {
        const r = el.getBoundingClientRect();
        const v = el.closest('.de-workspace,#viewer').getBoundingClientRect();
        return el.matches('.de-sheet-tab') || (r.top >= v.top - 2 && r.top < v.top + v.height * .5);
      }), 'clicked location in viewport');
      assert.equal(await loc('#docs option').count(), 1);
      assert.equal(await loc('#docs').inputValue(), file.docId);
      assert(await loc('#export').isVisible() && !await loc('#browse').isVisible() && !await heading.isVisible());
    };
    const field = loc(ppt ? '.sbody' : word ? '.de-pw[data-item-id="p1"] .de-t' : 'td.de-cell').first();
    async function edit(value) {
      if (ppt) await loc('.slide.current .box:not(.locked)').first().press('Enter');
      if (!ppt && !word) {
        await field.press('F2');
        await loc('.de-cell-editor').fill(value); // leave it in edit mode
      } else await field.fill(value);
      await save.and(loc(':enabled')).waitFor();
    }
    try {
      await tags.nth(1).waitFor();
      if (ppt) {
        await page.waitForFunction(() => !document.querySelector('.preview .loading'));
        await loc('.preview img[src]').first().evaluate(img => img.decode());
      }
      await shot('card');
      await tags.nth(1).click();
      await at(1);
      await page.page().setViewportSize({ width: 1080, height: 680 });
      await page.waitForTimeout(200);
      await at(1);
      await page.page().setViewportSize({ width: 1080, height: 760 });
      await inline();
      await heading.click();
      await at(1);
      await inline();
      if (ppt) {
        await tags.nth(3).click();
        await at(3);
        await inline();
      }
      assert(!fs.existsSync(copy) && await count(saveOp) === 0);
      assert.equal(await count('open-preview-sidebar'), 0);
      console.log('ok  ', kind, '1/5 title, target, clean exit');
      await tags.first().click();
      await at(0);
      if (ppt) await loc('.slide.current img[src]').evaluate(img => img.decode());
      await shot('editor');
      const manual = kind + 'Manual';
      await edit(manual);
      await save.click();
      await loc('#undo:enabled').waitFor();
      assert(contains(manual));
      await loc('#undo').click();
      await loc('#undo:disabled').waitFor();
      for (let i = 0; i < 100 && contains(manual); i++) await page.waitForTimeout(30);
      assert(!contains(manual));
      await page.waitForFunction(() => !document.querySelector('#docEditor').inert && !document.querySelector('.de-loading'));
      assert.deepEqual(fs.readFileSync(src), original);
      console.log('ok  ', kind, '2 manual save and undo verified in ZIP');
      const auto = kind + 'Autosaved';
      await edit(auto);
      await inline();
      await loc('#status').filter({ hasText: '已保存到 ' + path.basename(copy) }).waitFor();
      assert(contains(auto));
      await loc('.eb-meta').filter({ hasText: '已编辑' }).waitFor();
      if (ppt) {
        await loc('.preview .current img[src]').evaluate(img => img.decode());
        await page.waitForFunction(() => OfficePreview.doc?.revision);
      }
      if (ppt) await page.waitForFunction(() => !document.querySelector('.preview .loading'));
      await shot('saved');
      console.log('ok  ', kind, '3 exit saves copy and refreshes card');
      await heading.click();
      await at(0);
      if (ppt) await loc('.slide.current .box:not(.locked)').first().press('Enter');
      else await field.click();
      const italic = loc(ppt ? '.dfmt-i' : '.de-fmt-i:visible');
      const pressed = await italic.getAttribute('aria-pressed');
      const priorSaves = await count(saveOp);
      await italic.click();
      await inline();
      assert.equal(await count(saveOp), priorSaves + 1);
      await heading.click();
      await at(0);
      if (ppt) await loc('.slide.current .box:not(.locked)').first().press('Enter');
      else await field.click();
      assert.notEqual(await italic.getAttribute('aria-pressed'), pressed, 'format-only edit persisted');
      await inline();
      assert.equal(await count(saveOp), priorSaves + 1, 'unchanged dialog or cell does not save');
      console.log('ok  ', kind, '3/5 format-only save and clean reopen');
      await heading.click();
      await at(0);
      const value = kind + 'KeepMyDraft';
      await edit(value);
      await page.evaluate(op => { window.fail = op; }, saveOp);
      await inline();
      await loc('#status.error').filter({ hasText: '有未保存的修改，点击继续编辑' }).waitFor();
      const writes = await count(saveOp);
      assert(!contains(value));
      assert.equal(writes, priorSaves + 2, 'one attempted write');
      await shot('failure');
      await loc('#status button').press('Enter');
      await field.waitFor();
      assert.equal((await field.innerText()).split("\n")[0], value);
      await inline();
      assert.equal(await count(saveOp), writes, 'failed write never automatically retried');
      await tags.nth(1).click();
      await loc('#dialog:not(:has(.sbody)) [data-cancel]').click();
      assert.equal((await field.innerText()).split("\n")[0], value);
      await page.evaluate(op => { window.fail = null; window.hold = op; }, saveOp);
      await save.click();
      await page.waitForFunction(() => !!window.release);
      await mode('inline');
      await mode('fullscreen');
      await loc('#status').filter({ hasText: '正在保存' }).waitFor({ timeout: 1500 });
      assert((await field.innerText()).includes(value));
      await page.evaluate(() => { window.hold = null; release(); });
      await page.waitForFunction(() => !document.querySelector('#status').innerText.includes('正在保存'));
      await at(0);
      await loc('#undo:enabled').waitFor();
      assert.equal(await count(saveOp), writes + 1);
      assert(contains(value));
      await inline();
      assert.deepEqual(fs.readFileSync(src), original);
      console.log('ok  ', kind, '4 conflict, retained draft, cancel navigation, pending save exactly once');
      for (const state of ['fullscreen', 'inline', 'fullscreen', 'inline', 'fullscreen']) await mode(state);
      await at(0);
      await inline();
      assert.equal(await count('nav'), 0);
      assert.deepEqual(errors, []);
      console.log('ok  ', kind, '6 rapid host mode changes');
      if (!word && !ppt) {
        await heading.click();
        await at(0);
        await edit('=');
        const before = await count(saveOp);
        await inline();
        await loc('#status.error').filter({ hasText: '有未保存的修改' }).waitFor();
        assert.equal(await count(saveOp), before);
        await heading.click();
        assert.equal((await field.innerText()).split('\n')[0], '=');
        await inline();
        await tags.nth(1).click();
        await loc('#dialog .actions button').nth(1).click();
        await at(1);
        await inline();
        console.log('ok   excel 4 invalid formula retained, discard navigates');
      }
      if (ppt) {
        await page.waitForFunction(() => OfficePreview.doc?.revision);
        const thumb = loc('.preview img[src]').first();
        await page.waitForFunction(() => !document.querySelector('.preview .loading'));
        const checks = await count('check');
        const prior = await thumb.getAttribute('src');
        changePart(copy, 'ppt/slides/slide1.xml', s => s.replace(value, 'ExternalRevision'));
        await page.waitForFunction(n => calls.filter(c => c.op === 'check').length > n, checks);
        await page.waitForFunction(old => document.querySelector('.preview img[src]').src !== old, prior);
        assert((await loc('.preview .sslot').first().getAttribute('title')).includes('ExternalRevision'));
        await thumb.evaluate(img => img.decode());
        console.log('ok   ppt 10 external change refreshes thumbnail and title');
      } else {
        if (word) {
          changePart(copy, 'word/document.xml', s => s.replace('<w:body>',
            '<w:body>' + '<w:p><w:r><w:t>External</w:t></w:r></w:p>'.repeat(20)));
          await tags.nth(3).waitFor();
          assert.match(await tags.nth(3).innerText(), /61/);
        } else {
          changePart(copy, 'xl/workbook.xml', s => s.replace('name="Summary"', 'name="External"'));
          await tags.first().filter({ hasText: 'External' }).waitFor();
        }
        console.log('ok  ', kind, '10 external change refreshes labels');
      }
      await tags.first().click();
      await at(0);
      const next = kind + 'Proposal';
      const shape = ppt && await loc('.slide.current .box:not(.locked)').first().getAttribute('data-shape-id');
      await loc(ppt ? '#deckAsk' : '.de-ai-head .de-primary').press('Enter');
      const area = loc(ppt ? 'textarea[data-role=ask]' : '.de-ask-area');
      await area.fill('Shorten this');
      await area.press('Control+Enter');
      const req = await loc('[data-request]').first().getAttribute('data-request');
      const proposal = ppt
        ? await invoke('presentation_propose_slide_edit', { request_id: req, changes: [{ shape_id: shape, paragraphs: [next] }] })
        : await invoke('document_propose_edit', { request_id: req, edits: [{ id: word ? 'p1' : 'A1', value: next }] });
      assert(!proposal.isError, JSON.stringify(proposal));
      const card = loc('[data-request]').filter({ hasText: next });
      if (ppt) await card.locator('img.after').waitFor();
      await card.locator(ppt ? 'button.primary' : 'button.de-primary').press('Enter');
      for (let i = 0; i < 100 && !contains(next); i++) await page.waitForTimeout(30);
      assert(contains(next) && !await count('nav'));
      assert.deepEqual(fs.readFileSync(src), original);
      console.log('ok  ', kind, 'AI request, poll and apply, no nav');
    } catch (e) {
      console.error(kind, errors, await page.evaluate(() => [document.body.className, document.body.innerText.slice(0, 300), calls.map(c => c.op)]));
      throw e;
    } finally { await page.page().close(); }
    return result;
  }

  try {
    await require('./card-lifecycle.cjs')({ open, invoke, work });
    const word = await exercise('sample-report.docx');
    await exercise('budget.xlsx');
    const deck = await exercise('deck.pptx');
    await boundaries(word, deck);
    assert.deepEqual(errors, []);
  } finally { await browser.close(); }

  async function boundaries(word, deck) {
    const page = await open(word);
    for (const deny of ['reject', 'inline', 'timeout']) {
      await page.evaluate(deny => { window.deny = deny; }, deny);
      await page.locator('button.eb-heading').click();
      await page.waitForFunction(() => !document.querySelector('.is-opening') && document.querySelector('#status').innerText.includes('无法打开'));
      assert.equal(await page.evaluate(() => OfficeEmbed.kind), 'summary-card');
    }
    await page.evaluate(() => {
      window.deny = null;
      window.late = true;
      document.querySelector('.eb-heading').click();
      document.querySelector('.doc-strip button').click();
      update({ displayMode: 'fullscreen' });
      update({ displayMode: 'inline' });
      reply();
    });
    assert.equal(await page.evaluate(() => modes.length), 4);
    await page.waitForFunction(() => OfficeEmbed.kind === 'summary-card');
    await page.evaluate(() => { window.reply = null; });
    await page.locator('.doc-strip button').nth(1).click();
    await page.waitForFunction(() => !!window.reply);
    await page.evaluate(() => reply()); // No notification at all.
    await page.locator('[data-item-id=p21].is-selected').waitFor({ timeout: 1500 });
    assert.equal(await page.evaluate(() => modes.length), 5);
    await page.evaluate(() => { update({ displayMode: 'inline' }); window.reply = null; });
    await page.locator('.doc-strip button').first().click();
    await page.waitForFunction(() => !!window.reply);
    await page.evaluate(() => update({ displayMode: 'fullscreen' })); // Response withheld.
    await page.locator('[data-item-id=p1].is-selected').waitFor({ timeout: 1500 });
    await page.page().close();
    console.log('ok   7 denied, inline, timeout, late reply and retry');
    for (const result of [word, deck]) {
      const mobile = await open(result, { mobile: true });
      assert.equal(await mobile.locator('button.eb-heading,.doc-strip button').count(), 0);
      if (result === deck) {
        await mobile.locator('.preview .st').first().click();
        await mobile.waitForFunction(() => calls.some(c => c.op === 'open-preview-sidebar' && c.page === 1));
      } else assert.equal(await mobile.locator('.doc-tag').count(), word._meta.officeDocument.units.length);
      assert.deepEqual(await mobile.evaluate(() => modes), []);
      await mobile.evaluate(() => update({ availableDisplayModes: ['inline', 'fullscreen'] }));
      await mobile.locator('button.eb-heading').waitFor();
      await mobile.evaluate(() => update({ availableDisplayModes: ['inline'] }));
      assert(!await mobile.locator('button.eb-heading').count());
      await mobile.page().close();
      const sidebar = await open(result, { viewId: 'slide-card' });
      await sidebar.locator(result === deck ? '#strip .st' : '.doc-strip button').nth(1).click();
      await sidebar.waitForFunction(() => calls.some(c => c.name === 'cindy.ui.open'));
      const target = await sidebar.evaluate(() => calls.find(c => c.name === 'cindy.ui.open'));
      assert.equal(target.viewId, 'slide-editor');
      assert.equal(target.input.slideId, result === deck ? await sidebar.locator('#strip .sslot').nth(1).getAttribute('data-id') : 'w1');
      assert.deepEqual(await sidebar.evaluate(() => modes), []);
      await sidebar.page().close();
    }
    const plan = await open(word, { readOnly: true });
    await plan.locator('button.eb-heading').click();
    await plan.locator('.de-pw').first().waitFor();
    assert.equal(await plan.locator('.de-t[contenteditable], .de-toolbar .de-primary').count(), 0);
    await plan.page().close();
    const missing = await open({ _meta: { officeDocument: { ...word._meta.officeDocument, docId: '0'.repeat(32) } } });
    await missing.locator('button.eb-heading').click();
    await missing.locator('#status.error').filter({ hasText: '未找到文件' }).waitFor();
    assert(!await missing.locator('.de-pw').count());
    await missing.page().close();
    console.log('ok   read-only and missing file');
    console.log('ok   8/9 inline-only fallback, capability changes and slide-card sidebar');
  }
};
