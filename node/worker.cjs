'use strict';
// Office plugin worker: one JSON-RPC 2.0 message per line on stdin/stdout. Logs go to stderr.
// Business failures come back as { ok:false, code, message, hint } results so the logic page
// can show them; JSON-RPC errors are only used for protocol problems. Every request carries
// Cindy's interface language (params.locale), which the messages it produces follow.

const readline = require('node:readline');
const ops = require('./lib/ops.cjs');
const officecli = require('./lib/officecli.cjs');
const { OfficeError } = require('./lib/util.cjs');
const { t, withLocale } = require('./lib/i18n.cjs');

const MAX_LINE_BYTES = 1000 * 1000;

function write(message) {
  const line = JSON.stringify(message);
  if (Buffer.byteLength(line) > MAX_LINE_BYTES) {
    process.stdout.write(JSON.stringify({
      jsonrpc: '2.0', id: message.id,
      result: { ok: false, code: 'RESULT_TOO_LARGE', message: t('resultTooLarge'), hint: t('resultTooLargeHint') },
    }) + '\n');
    return;
  }
  process.stdout.write(line + '\n');
}

function progress(token) {
  let last = 0;
  return (message) => {
    if (!token) return;
    const now = Date.now();
    if (now - last < 1500) return;
    last = now;
    write({ jsonrpc: '2.0', method: 'progress', params: { token, message } });
  };
}

const METHODS = {
  'office/status': async (params) => ({ result: { ...(await ops.status(params)), officecli: await officecli.status() } }),
  'office/render': ops.render,
  'office/convert': ops.convert,
  'office/recalculate': ops.recalculate,
  'office/preview-open': ops.previewOpen,
  'office/preview-state': ops.previewState,
  'office/preview-page': ops.previewPage,
  'office/preview-check': ops.previewCheck,
  'office/preview-forget': ops.previewForget,
  'office/officecli-state': officecli.state,
  'office/officecli-start': officecli.start,
  'office/inspect': officecli.inspect,
  'office/edit': officecli.edit,
  'office/check': officecli.check,
  'office/fill': officecli.fill,
  'office/reference': officecli.reference,
};

async function handle(request) {
  const method = METHODS[request.method];
  if (!method) {
    write({ jsonrpc: '2.0', id: request.id, error: { code: -32601, message: 'Method not found' } });
    return;
  }
  const params = request.params && typeof request.params === 'object' ? request.params : {};
  try {
    const out = await method(params, progress(params.progressToken));
    write({ jsonrpc: '2.0', id: request.id, result: { ok: true, ...out } });
  } catch (error) {
    if (error instanceof OfficeError) {
      write({ jsonrpc: '2.0', id: request.id, result: { ok: false, code: error.code, message: error.message, hint: error.hint } });
      return;
    }
    process.stderr.write(`[office-kit] ${request.method} failed: ${error && error.stack || error}\n`);
    write({ jsonrpc: '2.0', id: request.id, result: { ok: false, code: 'INTERNAL_ERROR', message: t('unexpected', String(error && error.message || error).slice(0, 300)) } });
  }
}

readline.createInterface({ input: process.stdin }).on('line', (line) => {
  if (!line.trim()) return;
  let request;
  try {
    request = JSON.parse(line);
  } catch {
    write({ jsonrpc: '2.0', id: null, error: { code: -32700, message: 'Parse error' } });
    return;
  }
  if (!request || request.id === undefined || typeof request.method !== 'string') return;
  const locale = request.params && typeof request.params === 'object' ? request.params.locale : undefined;
  withLocale(locale, () => handle(request));
});
