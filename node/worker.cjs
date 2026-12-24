'use strict';
// Office plugin worker: one JSON-RPC 2.0 message per line on stdin/stdout. Logs go to stderr.
// Business failures come back as { ok:false, code, message, hint } results so the logic page
// can show them; JSON-RPC errors are only used for protocol problems. Every request carries
// Cindy's interface language (params.locale), which the messages it produces follow.

const readline = require('node:readline');
const ops = { ...require('./lib/ops/tools.cjs'), ...require('./lib/ops/preview.cjs'), ...require('./lib/ops/files.cjs') };
const officecli = require('./lib/officecli.cjs');
const deck = require('./lib/deck/index.cjs');
const documentEditor = require('./lib/document/editor.cjs');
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
  'office/status': async (params) => ({ result: await ops.status(params) }),
  'office/officecli-choose': officecli.choose,
  'office/officecli-candidates': officecli.candidates,
  'office/render': ops.render,
  'office/convert': ops.convert,
  'office/recalculate': ops.recalculate,
  'office/preview-open': ops.previewOpen,
  'office/preview-state': ops.previewState,
  'office/preview-page': ops.previewPage,
  'office/preview-check': ops.previewCheck,
  'office/preview-forget': ops.previewForget,
  'office/image-chunk': ops.imageChunk,
  'office/reveal-save': ops.revealSave,
  'office/panel-docs': ops.panelDocs,
  'office/collaboration-store': require('./lib/ops/collaboration.cjs').collaborationStore,
  'office/publish-copy': async params => ({ result: await (params.ppt ? require('./lib/deck/store.cjs') : documentEditor).publish(params) }),
  'office/delivery-identity': ops.deliveryIdentity,
  'office/panel-owner': ops.panelOwner,
  'office/panel-merge': ops.panelMerge,
  'office/panel-adopt': ops.panelAdopt,
  'office/list-dir': ops.listDir,
  'office/home': ops.home,
  'office/reveal': ops.reveal,
  'office/inspect': officecli.inspect,
  'office/edit': officecli.edit,
  'office/check': officecli.check,
  'office/fill': officecli.fill,
  'office/reference': officecli.reference,
  // presentation editor (sidebar and AI tools)
  'deck/open': async (params) => ({ result: await deck.openDeck(params) }),
  'deck/state': async (params) => ({ result: await deck.deckState(params) }),
  'deck/slide': async (params) => ({ result: await deck.slideDetail(params) }),
  'deck/thumbs': async (params, tick) => ({ result: await deck.thumbnails(params, tick) }),
  'deck/save': async (params) => ({ result: await deck.saveSlide(params) }),
  'deck/undo': async (params) => ({ result: await deck.undo(params) }),
  'deck/request': async (params) => ({ result: await deck.createRequest(params) }),
  'deck/request-mark': async (params) => ({ result: await deck.markRequest(params) }),
  'deck/propose': async (params) => ({ result: await deck.propose(params) }),
  'deck/proposal-preview': async (params, tick) => ({ result: await deck.proposalPreview(params, tick) }),
  'deck/resolve': async (params) => ({ result: await deck.resolveProposal(params) }),
  'deck/export': async (params) => ({ result: await deck.exportChunk(params) }),
  'deck/read': async (params) => ({ result: await deck.readSlide(params) }),
  'deck/locate': async (params) => ({ result: await deck.locate(params) }),
  'doc/open': async (params) => ({ result: await documentEditor.open(params) }),
  'doc/state': async (params) => ({ result: await documentEditor.state(params) }),
  'doc/unit': async (params) => ({ result: await documentEditor.unit(params) }),
  'doc/media': async (params) => ({ result: await documentEditor.media(params) }),
  'doc/save': async (params) => ({ result: await documentEditor.save(params) }),
  'doc/undo': async (params) => ({ result: await documentEditor.undo(params) }),
  'doc/request': async (params) => ({ result: await documentEditor.createRequest(params) }),
  'doc/request-mark': async (params) => ({ result: await documentEditor.markRequest(params) }),
  'doc/propose': async (params) => ({ result: await documentEditor.propose(params) }),
  'doc/resolve': async (params) => ({ result: await documentEditor.resolve(params) }),
  'doc/export': async (params) => ({ result: await documentEditor.exportChunk(params) }),
  'doc/read': async (params) => ({ result: await documentEditor.read(params) }),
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
    write({ jsonrpc: '2.0', id: request.id, result: { ok: false, code: 'INTERNAL_ERROR', message: t('unexpected') } });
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
