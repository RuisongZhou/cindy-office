'use strict';
// Optional: make playwright-core available to Node and run node test/sync.cjs --browser.
// Isolated Chrome contexts with simulated Cindy App SDK, BroadcastChannel, and device link.
// The generated pages, both logic pages, the source worker and OfficeCLI are real.
const assert = require('node:assert/strict');
const fs = require('node:fs');
const path = require('node:path');
const { chromium } = require('playwright-core');
const zip = require('../node/lib/zip.cjs');
const openFrame = require('./app-frame.cjs');

module.exports = async ({ source, receiver, share, session, work, intercept, forward }) => {
  const browser = await chromium.launch({ channel: 'chrome', headless: true });
  const errors = [];
  let id = 0;
  const invoke = async (tool, args) => {
    const callId = 'browser-' + ++id;
    const reply = await new Promise(resolve => {
      source.results.set(callId, msg => { if (msg.type === 'tool-result') resolve(msg); });
      source.onHostMessage({ type: 'tool-call', callId, tool, args: { ...args, session_context: session } });
    });
    source.results.delete(callId);
    assert(reply.ok, reply.message);
    return reply.result;
  };
  const sidebarTarget = async docId => {
    const reply = await invoke('presentation_ui', { op: 'open-sidebar', docId });
    const target = reply.structuredContent.target;
    assert(target.seq > 0 && target.docId === docId);
    return target;
  };
  try {
    for (const remote of [false, true]) {
      const context = await browser.newContext({ colorScheme: remote ? 'dark' : 'light', locale: remote ? 'zh-CN' : 'en-US' });
      for (const input of ['sample-report.docx', 'budget.xlsx', 'deck.pptx']) {
        const original = fs.readFileSync(path.join(work, input));
        const ppt = input.endsWith('.pptx');
        const word = input.endsWith('.docx');
        const item = await invoke(ppt ? 'presentation_open' : 'document_open', { input });
        const docId = (item._meta.officeDeck || item._meta.officeDocument).docId;
        const ticket = remote && (await share('browser: share ' + input, input, true)).share_id;
        const target = !remote && await sidebarTarget(docId);
        const page = remote ? await context.newPage() : await openFrame({ browser, errors, invoke, result: item,
          options: { viewId: 'slide-editor', input: target } });
        const host = remote ? page : page.page();
        if (remote) {
          page.setDefaultTimeout(10000);
          page.on('pageerror', e => errors.push(e.message));
          await page.exposeFunction('panelMessage', data => receiver.channel.onmessage({ data }));
          receiver.panelReply = msg => page.evaluate(data => window.panel.onmessage({ data }), msg).catch(() => {});
          await page.addInitScript(() => {
            window.BroadcastChannel = class {
              constructor() { window.panel = this; }
              postMessage(msg) { window.panelMessage(msg); }
            };
          });
          await page.route('**/*', route => {
            const name = new URL(route.request().url()).pathname.slice(1);
            if (['remote-panel.html', 'remote-panel.bundle.js', 'remote-panel.css'].includes(name)) {
              const body = fs.readFileSync(path.join(__dirname, '../ui', name), 'utf8');
              return route.fulfill({ body, contentType: name.endsWith('html') ? 'text/html' : name.endsWith('js') ? 'text/javascript' : 'text/css' });
            }
            return route.fulfill({ json: { context: { uiLocale: 'zh-CN' } } });
          });
        }
        try {
          if (remote) await page.goto('https://office.test/remote-panel.html');
          if (!remote) {
            await sidebarHostTest(page, input, original);
            const unsupported = await openFrame({ browser, errors, invoke, result: item,
              options: { viewId: 'slide-editor', input: target, remote: true } });
            assert(await unsupported.locator('#export').isHidden(), 'no sandbox download fallback');
            await unsupported.page().close();
          }
          if (remote && ppt) {
            intercept(req => req.data.action === 'page' && req.data.fields?.page === 1 ? { ok: false, errorCode: 'SYNC_OFFLINE' } : null);
          }
          if (remote) await page.locator(`[data-share-id="${ticket}"]`).click();
          const text = (remote ? 'MBP' : 'Mini') + 'Test' + ++id;
          if (ppt) {
            if (remote) {
              await page.locator('.slide .snote').first().waitFor();
              intercept(undefined);
              await page.locator('#refresh').click();
            }
            await page.locator('.slide img').first().waitFor();
            await page.locator('.slide img').first().evaluate(img => img.decode());
            await page.locator('.box:not(.locked)').first().click();
            await page.locator('.sbody').fill(text);
            const save = page.locator('[data-role="deck-save"]');
            if (remote) {
              intercept(req => req.data.action === 'deck-save' ? { ok: false, errorCode: 'SYNC_OFFLINE' } : null);
              await save.click();
              await page.locator('#status.error').waitFor();
              assert.equal(await page.locator('.sbody').count(), 1, 'offline save keeps the draft');
              assert.equal(await page.locator('.sbody').innerText(), text);
              intercept(undefined);
            }
            await save.click();
          } else {
            if (word) await page.locator('.de-t[contenteditable]').first().fill(text);
            else {
              await page.locator('td.de-cell').first().dblclick();
              await page.locator('.de-cell-editor').fill(text);
              await host.keyboard.press('Enter');
            }
            let release;
            if (remote) {
              const delay = new Promise(resolve => { release = resolve; });
              intercept(req => req.data.action === 'doc-save' && delay.then(() => ({ ok: false, errorCode: 'SYNC_OFFLINE' })));
            }
            const save = page.locator('#docEditor .de-primary').first();
            await save.click();
            if (remote) {
              try {
                assert(await page.locator('#docEditor').evaluate(e => e.inert), 'cannot lose newer input while saving');
              } finally {
                release();
              }
              await page.locator('#status.error').waitFor();
              intercept(undefined);
              await save.click();
            }
          }
          await page.locator('#undo:enabled').waitFor();
          const copy = path.join(work, input.replace(/\./, '.edited.'));
          const contains = () => zip.parse(fs.readFileSync(copy)).some(e => e.name.endsWith('.xml') && zip.inflate(e).includes(text));
          assert(contains(), 'edited value present in the saved package');
          await page.locator('#undo').click();
          await page.locator('#undo:disabled').waitFor();
          // The button is disabled as soon as the request is sent.
          for (let i = 0; i < 100 && contains(); i++) await new Promise(resolve => setTimeout(resolve, 30));
          assert(!contains(), 'undo persisted');
          assert.deepEqual(fs.readFileSync(path.join(work, input)), original);
          if (remote) {
            if (!ppt) {
              // The file can be restored before the editor replaces its old input nodes.
              // Start composition only after the new document is interactive.
              await page.locator('#docEditor:not([inert]) .de-toolbar-actions .de-primary').waitFor();
              const aiHost = word ? '#docBarAi' : '.de-excel-footer';
              await page.locator(aiHost + ' .de-ai-head .de-primary').waitFor();
            }
            const op = ppt ? 'deck-save' : 'doc-save';
            const inputField = page.locator(ppt ? '.sbody' : word ? '[data-item-id=p3] .de-t' : '.de-cell-editor').first();
            if (ppt) await page.locator('.box:not(.locked)').first().click();
            if (!ppt && !word) await page.locator('td[data-item-id=A2]').dblclick();
            const before = fs.readFileSync(copy);
            let release, writes = 0;
            const hold = new Promise(done => { release = done; });
            intercept(req => {
              if (req.data.action !== op) return;
              writes++;
              return hold.then(() => forward(req));
            });
            const waitWrites = async n => {
              for (let i = 0; i < 100 && writes < n; i++) await page.waitForTimeout(60);
              assert.equal(writes, n);
            };
            try {
              await inputField.focus();
              await inputField.evaluate(el => el.dispatchEvent(new CompositionEvent('compositionstart', { bubbles: true })));
              await inputField.fill('输入中');
              await page.waitForTimeout(1100);
              assert.equal(writes, 0, 'no incomplete IME input');
              await inputField.evaluate(el => el.dispatchEvent(new CompositionEvent('compositionend', { bubbles: true })));
              await inputField.fill('AutoFirst');
              await waitWrites(1);
              await inputField.fill('AutoSecond');
              release();
              await waitWrites(2);
              await page.waitForFunction(() => !document.querySelector('.is-dirty') && !document.querySelector('.de-dirty-pill') &&
                (!document.querySelector('.sbody') || document.querySelector('#dialog [data-cancel]:enabled')?.innerText === '完成'));
              assert(await inputField.evaluate(el => document.activeElement === el), 'typing focus preserved');
              assert(before.equals(fs.readFileSync(copy)), 'no write to task directory without a source call');
            } finally { release(); intercept(undefined); }
            if (ppt) await page.locator('#dialog [data-cancel]').click();
            else if (!word) await inputField.press('Enter');
            const sync = await invoke('presentation_ui', { op: 'delivery-sync', docId });
            assert(sync.structuredContent.published);
            assert(zip.parse(fs.readFileSync(copy)).some(e => e.name.endsWith('.xml') && zip.inflate(e).includes('AutoSecond')));
            for (let i=0; i<2; i++) {
              await page.locator('#undo:enabled').click();
              await page.waitForTimeout(350);
            }
            await page.locator('#undo:disabled').waitFor();
            assert.deepEqual(fs.readFileSync(path.join(work, input)), original);
            console.log('ok   autosave during continued typing, IME, focus, undo', input);
          }
          if (!ppt) await conflictTest({ page, remote, word, invoke, docId, receiver });
          if (word && !remote) {
            const writes = () => page.evaluate(() => calls.filter(c => c.op === 'doc-save').length);
            const before = await writes();
            await page.locator('[data-item-id=p3] .de-t').fill('StillEditing');
            await host.locator('#outside').click();
            await invoke('document_open', { input: 'budget.xlsx' });
            await page.locator('#dialog').filter({ hasText: '有未保存的修改' }).waitFor();
            assert.equal(await writes(), before, 'sidebar blur must not save');
            await page.locator('#dialog button').filter({ hasText: '放弃' }).click();
            await page.locator('td.de-cell').first().waitFor();
            console.log('ok   sidebar follows new AI navigation after asking about the draft');
          }
          assert.deepEqual(errors, []);
          console.log('ok  ', remote ? 'shared panel' : 'task sidebar', input, 'render/edit/save/undo/original intact');
        } catch (error) {
          console.error(errors, await page.locator('body').innerText().then(s => s.slice(0, 450)));
          throw error;
        } finally { await host.close(); }
      }
      await context.close();
    }
    await startupNavigation({ browser, errors, invoke, sidebarTarget });
    await listFollowsAi({ browser, errors, invoke, sidebarTarget });
    assert.deepEqual(errors, []);
  } finally { await browser.close(); }
};

async function startupNavigation({ browser, errors, invoke, sidebarTarget }) {
  const input = 'budget.xlsx';
  for (const reviewProbe of [false, true]) {
    const result = await invoke('document_open', { input, unit_id: 's1' });
    const { docId } = result._meta.officeDocument;
    const target = await sidebarTarget(docId);
    // Only the review reproducer omits the sequence. Real sidebar opens carry the full target.
    let release;
    const ready = new Promise(resolve => { release = resolve; });
    const frame = await openFrame({ browser, errors, result,
      options: { viewId: 'slide-editor', input: reviewProbe ? { docId } : target },
      invoke: async (tool, args) => {
        if (args.op === 'nav') await ready;
        return invoke(tool, args);
      } });
    const active = frame.locator('.de-sheet-tab.is-active');
    assert.equal(await active.innerText(), 'Summary');
    await frame.waitForFunction(() => calls.some(c => c.op === 'nav'));
    const next = await invoke('document_open', { input, unit_id: 's2' });
    assert.equal(next._meta.officeDocument.docId, docId);
    assert.equal(next.structuredContent.unitId, 's2');
    release();
    await active.filter({ hasText: '汇总 2' }).waitFor({ timeout: 4000 });
    console.log('ok   sidebar startup Summary -> 汇总 2', reviewProbe ? 'review probe' : 'open-sidebar target');
    await frame.page().close();
  }
}

/** The file list covers the editor: a file the AI opens meanwhile has to replace it. */
async function listFollowsAi({ browser, errors, invoke, sidebarTarget }) {
  const result = await invoke('document_open', { input: 'budget.xlsx', unit_id: 's1' });
  const target = await sidebarTarget(result._meta.officeDocument.docId);
  const frame = await openFrame({ browser, errors, invoke, result, options: { viewId: 'slide-editor', input: target } });
  await frame.locator('#browse').click();
  await frame.locator('.fb-row').first().waitFor();
  await frame.waitForFunction(() => calls.some(c => c.op === 'nav'));
  assert(await frame.locator('body.browsing').count(), 'the list stays until the AI opens a file');
  await invoke('document_open', { input: 'sample-report.docx' });
  await frame.locator('.de-pw').first().waitFor({ timeout: 6000 });
  assert.equal(await frame.locator('body.browsing').count(), 0);
  console.log('ok   file list gives way to a file the AI opens');
  await frame.page().close();
}

async function sidebarHostTest(frame, input, original) {
  const host = frame.page();
  const viewport = host.viewportSize();
  const scroll = frame.locator(input.endsWith('pptx') ? '#viewer' : '.de-workspace');
  const settle = () => frame.evaluate(() => new Promise(resolve =>
    requestAnimationFrame(() => requestAnimationFrame(() => requestAnimationFrame(resolve)))));
  await settle();
  const before = await scroll.evaluate(el => { el.scrollTop = 600; return el.scrollTop; });
  if (!input.endsWith('xlsx')) assert(before > 300, 'started below the first screen');
  await host.setViewportSize({ width: 995, height: 710 });
  await settle();
  const after = await scroll.evaluate(el => el.scrollTop);
  assert(Math.abs(after - before) < 3, 'resize moved scroll from ' + before + ' to ' + after);
  const sizes = await frame.evaluate(() => sizes);
  assert.equal(sizes.length, 1);
  assert(sizes[0].width > 0 && sizes[0].height > 0);
  await host.setViewportSize(viewport);
  await scroll.evaluate(el => { el.scrollTop = 0; });
  console.log('ok   P2 sidebar', input, 'single size notification, scroll', before, after);
  for (const [flag, message] of [['cancelDownload', '已取消下载'], ['downloadError', '下载失败'], ['', '已下载']]) {
    await frame.evaluate(flag => {
      window.cancelDownload = flag === 'cancelDownload';
      window.downloadError = flag === 'downloadError';
    }, flag);
    await frame.locator('#export').click();
    await frame.locator('#status').filter({ hasText: message }).waitFor();
  }
  const downloads = await frame.evaluate(() => window.downloads);
  assert.equal(downloads.length, 3);
  assert.equal(downloads[2].uri, 'file:///' + input);
  assert(Buffer.from(downloads[2].blob, 'base64').equals(original));
  console.log('ok   P1 sidebar', input, 'download cancelled, failed, succeeded with original bytes');
}

async function conflictTest({ page, remote, word, invoke, docId, receiver }) {
  const unitId = word ? 'w1' : 's1';
  const tool = async (op, fields = {}) => {
    const reply = await invoke('presentation_ui', { op, docId, unitId, ...fields });
    assert(!reply.isError, JSON.stringify(reply));
    return reply.structuredContent;
  };
  await page.waitForFunction(() => !document.querySelector('#docEditor').inert && !document.querySelector('.de-loading'));
  const model = await tool('doc-unit');
  const id = word ? 'p3' : 'A2';
  const original = model.items.find(it => it.id === id).value;
  const field = page.locator(word ? '[data-item-id=p3] .de-t' : 'td[data-item-id=A2]');
  const save = page.locator('.de-toolbar .de-primary');
  if (word) {
    await field.click();
    await page.locator('.de-fmt-i:visible').click();
  } else {
    await field.press('F2');
    await page.locator('.de-cell-editor').fill('KeepThisCell');
    await page.locator('.de-cell-editor').press('Enter');
  }
  const external = 'External' + (remote ? 'Panel' : 'Sidebar');
  await tool('doc-save', { baseVersion: model.version, edits: [{ id, value: external }] });
  const keep = async () => {
    await save.click();
    await page.locator('#dialog button.primary').click();
    await page.waitForFunction(() => !!document.querySelector('#dialog textarea') || !document.querySelector('#docEditor').inert);
  };
  const checkCopy = async () => {
    await keep();
    const list = page.locator('#dialog textarea[readonly]');
    assert(await list.isVisible(), 'expected copy list, got ' + await page.locator('#status').innerText());
    assert((await list.inputValue()).includes(word ? '仅修改格式' : 'KeepThisCell'));
    await page.locator('#dialog [data-cancel]').click();
    assert(await save.isEnabled());
    assert.equal(await page.locator('.is-dirty').count(), 1);
    assert.equal(await field.innerText().then(s => s.split('\n')[0]), word ? original : 'KeepThisCell');
  };
  await checkCopy();
  assert.equal((await tool('doc-unit')).items.find(it => it.id === id).value, external);
  await tool('doc-undo');
  const other = word ? 'p4' : 'A3';
  await tool('doc-save', { baseVersion: model.version, edits: [{ id: other, value: external }] });
  if (remote) {
    // On an otherwise safe retry, an incomplete response cannot prove the location.
    const reply = receiver.panelReply;
    const key = word ? 'paragraphCount' : 'sheets';
    let stripped = false;
    receiver.panelReply = msg => {
      if (msg.data?.items && key in msg.data) {
        delete msg.data[key];
        stripped = true;
      }
      return reply(msg);
    };
    try { await checkCopy(); } finally { receiver.panelReply = reply; }
    assert(stripped, 'simulated response missing ' + key);
    console.log('ok   P3 shared panel without', key, 'keeps draft');
  }
  await keep();
  assert(!await page.locator('#dialog textarea').isVisible());
  assert.equal(await page.locator('.is-dirty').count(), 1);
  assert((await page.locator('.de-workspace').innerText()).includes(external));
  if (word) assert.equal(await page.locator('.de-fmt-i:visible').getAttribute('aria-pressed'), 'true');
  else assert.equal(await field.innerText(), 'KeepThisCell');
  await save.click();
  await page.locator('#undo:enabled').waitFor();
  const latest = await tool('doc-unit');
  assert.equal(latest.items.find(it => it.id === other).value, external);
  assert.equal(latest.items.find(it => it.id === id).value, word ? original : 'KeepThisCell');
  await tool('doc-undo');
  await tool('doc-undo');
  console.log('ok   P3', remote ? 'shared panel' : 'sidebar', id, 'unsafe draft kept, safe retry saved');
}
