'use strict';
// Optional: make playwright-core available to Node and run node test/sync.cjs --browser.
// Isolated Chrome contexts with simulated Cindy App SDK, BroadcastChannel, and device link.
// The generated pages, both logic pages, the source worker and OfficeCLI are real.
const assert = require('node:assert/strict');
const fs = require('node:fs');
const path = require('node:path');
const { chromium } = require('playwright-core');
const zip = require('../node/lib/zip.cjs');

module.exports = async ({ source, receiver, share, session, work, intercept }) => {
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
        const page = await context.newPage();
        page.setDefaultTimeout(10000);
        page.on('pageerror', e => errors.push(e.message));
        await page.exposeFunction('serverTool', ({ name, arguments: args }) => invoke(name, args));
        await page.exposeFunction('panelMessage', data => receiver.channel.onmessage({ data }));
        receiver.panelReply = msg => page.evaluate(data => window.panel.onmessage({ data }), msg).catch(() => {});
        await page.addInitScript(({ docId }) => {
          window.BroadcastChannel = class {
            constructor() { window.panel = this; }
            postMessage(msg) { window.panelMessage(msg); }
          };
          window.MockApp = class {
            async connect() {}
            getHostContext() { return { theme: 'light', locale: 'en', cindy: { source: { viewId: 'slide-editor' }, input: { docId } } }; }
            callServerTool(req) { return window.serverTool(req); }
          };
        }, { docId });
        await page.route('**/*', route => {
          const name = new URL(route.request().url()).pathname.slice(1);
          if (['editor.html', 'remote-panel.html', 'remote-panel.bundle.js', 'remote-panel.css'].includes(name)) {
            let body = fs.readFileSync(path.join(__dirname, '../ui', name), 'utf8');
            if (name === 'editor.html') body = body.replace("import { App } from '@modelcontextprotocol/ext-apps';", 'const App = window.MockApp;');
            return route.fulfill({ body, contentType: name.endsWith('html') ? 'text/html' : name.endsWith('js') ? 'text/javascript' : 'text/css' });
          }
          return route.fulfill({ json: { context: { uiLocale: remote ? 'zh-CN' : 'en' } } });
        });
        try {
          await page.goto('https://office.test/' + (remote ? 'remote-panel.html' : 'editor.html'));
          if (remote && ppt) {
            intercept(req => req.data.action === 'page' && req.data.page === 1 ? { ok: false, errorCode: 'SYNC_OFFLINE' } : null);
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
              await page.keyboard.press('Enter');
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
          assert.deepEqual(errors, []);
          console.log('ok  ', remote ? 'shared panel' : 'task sidebar', input, 'render/edit/save/undo/original intact');
        } catch (error) {
          console.error(errors, await page.locator('body').innerText().then(s => s.slice(0, 450)));
          throw error;
        } finally { await page.close(); }
      }
      await context.close();
    }
  } finally { await browser.close(); }
};
