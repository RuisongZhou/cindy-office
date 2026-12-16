'use strict';
// The same sandbox and measuring behavior for chat cards and the fixed-height task sidebar.
const fs = require('node:fs');
const path = require('node:path');
const html = fs.readFileSync(path.join(__dirname, '../ui/editor.html'), 'utf8')
  .replace("import { App } from '@modelcontextprotocol/ext-apps';", 'const App = window.MockApp;');

module.exports = async ({ browser, errors, invoke, result, options = {} }) => {
  const sidebar = options.viewId === 'slide-editor';
  const page = await browser.newPage({ viewport: { width: 1080, height: 760 }, locale: 'zh-CN' });
  page.setDefaultTimeout(12000);
  page.on('pageerror', err => errors.push(err.stack));
  await page.exposeFunction('serverTool', ({ name, arguments: args }) => invoke(name, args, options.readOnly));
  await page.addInitScript(({ result, options }) => {
    if (window === window.top) return;
    const context = {
      locale: 'zh-CN', theme: 'light', displayMode: 'inline',
      availableDisplayModes: options.mobile ? ['inline'] : ['inline', 'fullscreen'],
      cindy: { source: { viewId: options.viewId }, input: options.input,
        ...(!options.remote && { window: { visible: true, focused: true } }),
        ...(options.initial && { context: { tool: { result } } }) },
    };
    window.calls = [];
    window.downloads = [];
    window.sizes = [];
    window.deliver = () => app.ontoolresult(result);
    // Keep the real 15 s / 12 s branches, with a controllable test clock.
    const later = window.setTimeout;
    window.setTimeout = (fn, ms, ...args) => later(fn,
      options.lateResult && ms === 15000 ? 100 : options.fastTimeout && ms === 12000 ? 700 : ms, ...args);
    window.modes = [];
    window.update = patch => {
      if (patch.displayMode) parent.postMessage({ mode: patch.displayMode }, '*');
      Object.assign(context, patch);
      window.app.onhostcontextchanged(patch);
    };
    window.MockApp = class {
      constructor(info, caps, settings) { this.settings = settings; }
      async connect() {
        window.app = this;
        if (this.settings.autoResize) this.setupSizeChangedNotifications();
        if (!options.initial && !options.lateResult) setTimeout(window.deliver, 10);
      }
      getHostCapabilities() { return options.remote ? {} : { downloadFile: {} }; }
      async downloadFile({ contents }) {
        downloads.push(contents[0].resource);
        if (window.downloadError) throw Error('disk full');
        return window.cancelDownload ? { isError: true } : {};
      }
      async sendSizeChanged(size) {
        window.sizes.push(size);
        parent.postMessage(size, '*');
      }
      setupSizeChangedNotifications() {
        const measure = () => requestAnimationFrame(() => {
          const root = document.documentElement;
          const prev = root.style.height;
          root.style.height = 'max-content';
          const height = Math.ceil(root.getBoundingClientRect().height);
          root.style.height = prev;
          this.sendSizeChanged({ height, width: innerWidth });
          window.measures = (window.measures || 0) + 1;
        });
        const observer = new ResizeObserver(measure);
        observer.observe(document.documentElement);
        observer.observe(document.body);
        measure();
        return () => observer.disconnect();
      }
      getHostContext() { return context; }
      async requestDisplayMode({ mode }) {
        window.modes.push(mode);
        if (window.deny === 'reject') throw Error('denied');
        if (window.deny === 'inline') return { mode: 'inline' };
        if (window.deny === 'timeout') return new Promise(() => {});
        if (window.late) return new Promise(resolve => { window.reply = () => resolve({ mode }); });
        window.update({ displayMode: mode });
        return { mode };
      }
      async callServerTool(req) {
        const args = req.arguments;
        window.calls.push({ name: req.name, ...args });
        if (req.name === 'cindy.ui.open') return { structuredContent: { opened: true } };
        if (args.op === window.hold) {
          window.hold = null;
          await new Promise(resolve => { window.release = resolve; });
        }
        if (args.op === window.offline) {
          window.offline = null;
          throw Error('connection lost');
        }
        if (args.op === window.fail) {
          return { isError: true, structuredContent: { code: window.code || 'VERSION_CONFLICT', message: 'save failed' } };
        }
        const reply = await window.serverTool(req);
        if (args.op === window.loseReply) {
          window.loseReply = null;
          return new Promise(() => {});
        }
        return reply;
      }
    };
  }, { result, options });
  const host = `<style>body{margin:0}iframe{width:100%;border:0;height:${sidebar ? '94vh' : '80px'};display:block}</style>
    <iframe sandbox="allow-scripts allow-same-origin allow-forms" src="https://office.test/editor.html"></iframe>
    <button id="outside">Host</button>
    <script>
      const card = document.querySelector('iframe');
      let full = false;
      onmessage = ({ data }) => {
        if (data.mode) full = data.mode === 'fullscreen';
        if (!${sidebar} && (full || data.height)) card.style.height = full ? '94vh' : Math.max(80, data.height) + 'px';
      };
    </script>`;
  await page.route('**/*', route => route.fulfill({ contentType: 'text/html',
    body: route.request().url().includes('host.test') ? host : html }));
  await page.goto('https://host.test/');
  const frame = page.frame({ url: 'https://office.test/editor.html' });
  if (options.lateResult) {
    await frame.locator('#embedBar').filter({ hasText: '未找到文件' }).waitFor();
    await frame.evaluate(() => { deliver(); deliver(); });
  }
  if (sidebar) await frame.locator('.de-pw,td.de-cell,.slide.current .box').first().waitFor();
  else await frame.locator('.eb-heading').waitFor();
  return frame;
};
