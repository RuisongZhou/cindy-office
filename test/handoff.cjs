'use strict';
// Saving while the editor is closed must not depend on a heartbeat or click.
const assert = require('node:assert/strict');
const { chromium } = require('playwright-core');
module.exports = async ({ source, session, share, panel, SOURCE, advance }) => {
  const browser = await chromium.launch({ channel: 'chrome', headless: true });
  const errors = [];
  try {
    let id = 0;
    const invoke = async (tool, args) => {
      const callId = 'handoff-' + ++id;
      const result = await new Promise(resolve => {
        source.results.set(callId, msg => { if (msg.type === 'tool-result') resolve(msg); });
        source.onHostMessage({ type: 'tool-call', callId, tool, args: { ...args, session_context: session } });
      });
      source.results.delete(callId);
      assert(result.ok, result.message);
      return result.result;
    };
    const input = 'sample-report.docx';
    const { share_id: ticket } = await share('handoff to panel', input);
    const result = await invoke('document_open', { input });
    const open = async () => {
      const frame = await require('./app-frame.cjs')({ browser, errors, invoke, result, options: { remote: true } });
      await frame.locator('button.eb-heading').click();
      await frame.waitForFunction(() => calls.some(c => c.op === 'delivery-sync'));
      return frame;
    };
    const at = { sourceDeviceId: SOURCE, ticket };
    const unitId = (await panel('state', 'doc-state', at)).lastUnitId;
    const unit = () => panel('read', 'doc-unit', { ...at, unitId });
    const before = await unit();
    const item = before.items.find(i => i.editable);
    const save = (baseVersion, value, pending = false) => panel('save', 'doc-save', {
      ...at, unitId, baseVersion, edits: [{ id: item.id, value }],
    }, pending);
    const value = async () => (await unit()).items.find(i => i.id === item.id).value;
    const active = await open();
    await save(before.version, 'Live edit');
    assert.equal(await value(), 'Live edit');
    await active.page().close();
    advance(20000);
    const next = await unit();
    const started = Date.now();
    const saved = await save(next.version, 'Closed card edit');
    assert(Date.now() - started < 2000, 'save does not wait for a card');
    assert.equal((await unit()).version, saved.version);
    assert.equal(await value(), 'Closed card edit');
    const restored = await open();
    await restored.locator('.office-collaboration').waitFor({ state: 'hidden' });
    assert.equal(await value(), 'Closed card edit');
    assert.deepEqual(errors, []);
    console.log('ok   remote card saves live edit and saves immediately with the card closed');
  } finally { await browser.close(); }
};
