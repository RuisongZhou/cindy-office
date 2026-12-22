'use strict';
// Browser test of files opened from a conversation: the task's sidebar tab switches between the
// preview (ui/task.html) and the editor (ui/remote-panel.html). Needs playwright-core and Chrome:
//   NODE_PATH=<directory containing playwright-core> node test/open-file.cjs [screenshot folder]
// Cindy's plugin host is simulated; the pages, the logic page and the worker are real.
const assert = require('node:assert/strict');
const { spawn } = require('node:child_process');
const fs = require('node:fs');
const os = require('node:os');
const path = require('node:path');
const readline = require('node:readline');
const vm = require('node:vm');
const { chromium } = require('playwright-core');

const ROOT = path.join(__dirname, '..');
const SESSION = 'chat-task';
const HOST_CSP = "default-src 'self'; style-src 'self' 'unsafe-inline'; img-src 'self' data: blob: https:; media-src 'self' data: blob:";
const shots = process.argv[2];

(async () => {
  const sandbox = fs.realpathSync(fs.mkdtempSync(path.join(os.tmpdir(), 'office-kit-open-')));
  for (const dir of ['home/work', 'tmp', 'elsewhere']) fs.mkdirSync(path.join(sandbox, dir), { recursive: true });
  const file = (dir, name) => path.join(sandbox, dir, name);
  for (const name of ['sample-report.docx', 'budget.xlsx', 'deck.pptx']) {
    for (const dir of ['home/work', 'elsewhere']) fs.copyFileSync(path.join(__dirname, 'fixtures', name), file(dir, name));
  }
  const child = spawn(process.execPath, [path.join(ROOT, 'node', 'worker.cjs')], {
    env: { ...process.env, OFFICE_KIT_NO_MSOFFICE: '1', HOME: path.join(sandbox, 'home'), TMPDIR: path.join(sandbox, 'tmp') },
    stdio: ['pipe', 'pipe', 'inherit'],
  });
  const rpc = new Map();
  readline.createInterface({ input: child.stdout }).on('line', (line) => {
    const msg = JSON.parse(line);
    rpc.get(msg.id)?.({ ok: true, result: msg.result });
    rpc.delete(msg.id);
  });
  const browser = await chromium.launch({ channel: 'chrome', headless: true });
  try {
    const page = await (await browser.newContext({ viewport: { width: 460, height: 820 }, locale: 'zh-CN' })).newPage();
    page.setDefaultTimeout(20000);
    const errors = [];
    page.on('pageerror', (e) => errors.push(e.message));
    page.on('console', (m) => { if (m.type() === 'error' && /Content Security Policy/.test(m.text())) errors.push(m.text()); });

    // ---- the stand-in host
    const ends = new Map();
    const answers = new Map();
    let id = 0;
    let receive;
    let tabOpen = false;
    const cindy = {
      request: async () => ({ ok: true, context: { uiLocale: 'zh-CN' } }),
      node: { request: ({ method, params }) => new Promise((resolve) => {
        rpc.set(++id, resolve);
        child.stdin.write(`${JSON.stringify({ jsonrpc: '2.0', id, method, params })}\n`);
      }) },
      send: async (m) => answers.get(m.requestId || m.callId)?.(m),
      onHostMessage: (fn) => { receive = fn; },
      taskView: async (req = {}) => {
        if (!req.peek && !tabOpen) {
          tabOpen = true;
          page.goto(`https://office.test/ui/task.html?session=${SESSION}`).catch(() => {}); // replaced by the editor
        }
        return { ok: true, sessionId: SESSION };
      },
      targets: { resolve: async () => ({ kind: 'task', id: SESSION, detail: path.join(sandbox, 'home/work') }), send: async () => ({ delivery: 'queue' }), get: async () => ({ found: false }) },
      tasks: { capabilities: async () => ({}), create: async () => assert.fail('no task is created') },
    };
    vm.runInNewContext(fs.readFileSync(path.join(ROOT, 'main.js'), 'utf8'), {
      cindy, console, setTimeout, clearTimeout, TextEncoder, crypto: globalThis.crypto,
      localStorage: { getItem: () => null, setItem() {} },
      BroadcastChannel: class {
        constructor(name) { this.name = name; ends.set(name, this); }
        postMessage(data) { page.evaluate(([name, d]) => window.deliver?.(name, d), [this.name, data]).catch(() => {}); }
      },
    });
    await page.exposeFunction('toLogic', (name, data) => ends.get(name)?.onmessage?.({ data }));
    await page.addInitScript(() => {
      const open = [];
      window.deliver = (name, data) => { for (const c of open) if (c.name === name) c.onmessage?.({ data }); };
      window.BroadcastChannel = class {
        constructor(name) { this.name = name; open.push(this); }
        postMessage(data) { window.toLogic(this.name, data); }
        close() { open.splice(open.indexOf(this), 1); }
      };
    });
    await page.route('**/*', (route) => {
      const { pathname } = new URL(route.request().url());
      if (pathname === '/app-context') return route.fulfill({ json: { context: { uiLocale: 'zh-CN' } } });
      if (!pathname.startsWith('/ui/')) return route.fulfill({ json: { state: 'running' } });
      const type = { '.html': 'text/html', '.js': 'text/javascript', '.css': 'text/css' }[path.extname(pathname)];
      return route.fulfill({ body: fs.readFileSync(path.join(ROOT, pathname), 'utf8'), contentType: type, headers: { 'Content-Security-Policy': HOST_CSP } });
    });
    const ask = (key, message) => new Promise((resolve) => { answers.set(key, (m) => { if (m.type !== 'tool-progress') resolve(m); }); receive(message); });
    const openFile = async (target) => {
      const requestId = `open-${++id}`;
      const reply = await ask(requestId, { type: 'event', name: 'open-file', requestId, deadline: Date.now() + 15000, data: { path: target } });
      assert.equal(reply.ok, true, `${path.basename(target)} opens`);
    };
    const shot = async (name) => { if (shots) { fs.mkdirSync(shots, { recursive: true }); await page.screenshot({ path: path.join(shots, `${name}.png`) }); } };
    const title = () => page.locator('#docs option:checked').innerText();
    const ok = (label) => console.log(`ok   ${label}`);

    // ---- a tab that was not open yet
    await openFile(file('elsewhere', 'deck.pptx'));
    await page.waitForURL(/remote-panel\.html\?session=chat-task$/);
    await page.locator('.slide img').first().waitFor();
    assert.equal(await title(), 'deck.pptx');
    assert.equal(await page.locator('#browser').isVisible(), false, 'the file, not the file list');
    await shot('1-deck');
    await page.locator('.box:not(.locked)').first().click();
    await page.locator('.sbody').fill('FromTheConversation');
    await page.locator('[data-role="deck-save"]').click();
    await page.locator('#undo:enabled').waitFor();
    assert(fs.existsSync(file('elsewhere', 'deck.edited.pptx')));
    ok('a new tab opens the deck in the editor, and saving writes the copy');

    // ---- the open editor follows the next file
    await openFile(file('home/work', 'sample-report.docx'));
    await page.locator('.de-t[contenteditable]').first().waitFor();
    assert.equal(await title(), 'sample-report.docx');
    await shot('2-word');
    ok('the open editor switches to a Word file');

    // ---- unsaved text is not lost
    await page.locator('.de-t[contenteditable]').first().fill('NotSavedYet');
    await openFile(file('home/work', 'budget.xlsx'));
    await page.locator('#modal:not([hidden]) #dialog button').first().waitFor();
    assert.equal(await title(), 'sample-report.docx', 'asks before leaving');
    await page.waitForTimeout(shots ? 400 : 0);
    await shot('3-unsaved');
    await page.locator('#dialog button', { hasText: '取消' }).click();
    await page.locator('#modal[hidden]').waitFor({ state: 'attached' });
    assert((await page.locator('.de-t[contenteditable]').first().innerText()).includes('NotSavedYet'));
    ok('unsaved text asks first and is kept');
    await openFile(file('home/work', 'budget.xlsx'));
    await page.locator('#dialog button', { hasText: '保存' }).click();
    await page.locator('td.de-cell').first().waitFor();
    assert.equal(await title(), 'budget.xlsx');
    assert(!(await page.locator('#status').innerText()).includes('sample-report'), 'no message about the previous file');
    await shot('4-excel');
    ok('then switches to the workbook');

    // ---- the file list of the tab
    await page.locator('#browse').click();
    await page.locator('.fb-list .fb-row').first().waitFor();
    assert.equal(await page.locator('.fb-info-btn').count(), 0, 'no hint about the global panel');
    await shot('5-files');
    await openFile(file('home/work', 'budget.xlsx'));
    await page.locator('#browser').waitFor({ state: 'hidden' });
    ok('opening the file on screen closes the file list');

    // ---- the AI's preview and back
    const callId = `call-${++id}`;
    const preview = await ask(callId, { type: 'tool-call', callId, tool: 'document_preview', args: { input: 'deck.pptx',
      session_context: { session_id: SESSION, workdir: path.join(sandbox, 'home/work'), workdir_is_local: true, workdir_is_read_only: false } } });
    assert(preview.ok, preview.message);
    await page.waitForURL(/task\.html\?session=chat-task$/);
    await page.locator('#page:not([hidden])').waitFor();
    assert.equal(await title(), 'deck.pptx');
    await shot('6-preview');
    ok("the AI's preview shows the plain preview again");
    await openFile(file('home/work', 'budget.xlsx'));
    await page.waitForURL(/remote-panel\.html/);
    await page.locator('td.de-cell').first().waitFor();
    ok('and opening a file returns to the editor');
    await page.reload();
    await page.locator('td.de-cell').first().waitFor();
    assert.equal(await title(), 'budget.xlsx');
    ok('a reloaded tab shows the same file');
    assert.deepEqual(errors, []);
  } finally {
    await browser.close();
    child.stdin.end();
    setTimeout(() => child.kill(), 1000);
    await new Promise((resolve) => child.once('exit', resolve));
    fs.rmSync(sandbox, { recursive: true, force: true });
  }
  console.log('all checks passed');
})().catch((error) => { console.error(error); process.exit(1); });
