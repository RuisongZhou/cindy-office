'use strict';
// One Office sidebar tab in Chrome for the browser tests: the pages, the logic page (main.js) and
// the worker are real, Cindy's plugin host is simulated. Needs playwright-core and Chrome.
const assert = require('node:assert/strict');
const { spawn } = require('node:child_process');
const fs = require('node:fs');
const path = require('node:path');
const readline = require('node:readline');
const vm = require('node:vm');
const { chromium } = require('playwright-core');

const ROOT = path.join(__dirname, '..');
const SESSION = 'chat-task';
const HOST_CSP = "default-src 'self'; style-src 'self' 'unsafe-inline'; img-src 'self' data: blob: https:; media-src 'self' data: blob:";

/**
 * `sandbox` holds home/work (the task's folder) and tmp. Set CHROME_PATH to test with another
 * Chromium, such as the version inside Cindy. The caller closes the tab.
 */
module.exports = async function editorTab(sandbox, { width = 460, height = 820 } = {}) {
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
  const browser = await chromium.launch({ headless: true, ...(process.env.CHROME_PATH ? { executablePath: process.env.CHROME_PATH } : { channel: 'chrome' }) });
  const page = await (await browser.newContext({ viewport: { width, height }, locale: 'zh-CN' })).newPage();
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
    fetch: async () => ({ ok: true, json: async () => ({}) }),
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
  const close = async () => {
    await browser.close().catch(() => {});
    child.stdin.end();
    setTimeout(() => child.kill(), 1000);
    if (child.exitCode === null && child.signalCode === null) await new Promise((resolve) => child.once('exit', resolve));
  };
  return { page, errors, ask, openFile, close, nextId: () => ++id, version: browser.version() };
};
