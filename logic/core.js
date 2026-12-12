// Shared by every part of the logic page: the worker channel, tool errors, argument checks and
// small helpers. Part of main.js, which scripts/build.cjs assembles from the files in logic/.

const NODE_TIMEOUT_MS = 120000; // silence window: the worker reports progress while Office or OfficeCLI runs
const NODE_MAX_TOTAL_MS = 900000;
const progressTokens = new Map(); // token -> { callId } for tool calls, { reqId } for sidebar requests

// The task sidebar page (ui/task.html) and this logic page share an origin and talk over this channel.
const channel = new BroadcastChannel('office-kit-preview');
function toPage(message) {
  channel.postMessage(Object.assign({ to: 'page' }, message));
}

function token() {
  try { return crypto.randomUUID(); } catch { return `${Date.now()}-${Math.random().toString(36).slice(2)}`; }
}

function sessionContext(args) {
  const raw = args && args.session_context;
  if (!raw || typeof raw !== 'object') return null;
  return {
    sessionId: typeof raw.session_id === 'string' ? raw.session_id : null,
    workdir: raw.workdir || null,
    local: raw.workdir_is_local === true,
    readOnly: raw.archived === true ? true :
      typeof raw.workdir_is_read_only === 'boolean' ? raw.workdir_is_read_only : null,
    archived: raw.archived === true,
  };
}

function withoutContext(args) {
  const copy = Object.assign({}, args || {});
  delete copy.session_context;
  return copy;
}

/** "message. hint" in English, "message。hint" in Chinese, ending the message with a full stop when it has none. */
function withHint(message, hint) {
  if (!hint) return message;
  const stop = /[.。!！?？)）:：]$/.test(message) ? '' : lang === 'zh' ? '。' : '.';
  return `${message}${stop}${lang === 'zh' ? '' : ' '}${hint}`;
}

class ToolError extends Error {
  constructor(code, message, hint) {
    super(withHint(message, hint));
    this.code = code;
  }
}

/** Run a worker method. `msg` is the tool call (its lifetime bounds the request) or null for sidebar requests. */
async function callWorker(msg, method, params, sidebarReqId) {
  await localeReady;
  const progressToken = token();
  progressTokens.set(progressToken, msg ? { callId: msg.callId } : { reqId: sidebarReqId });
  try {
    const response = await cindy.node.request(Object.assign({
      method,
      params: Object.assign({}, params, { progressToken, locale: lang }),
      timeoutMs: NODE_TIMEOUT_MS,
      maxTotalMs: NODE_MAX_TOTAL_MS,
    }, msg ? { callId: msg.callId, cancelWithCall: true } : {}));
    if (!response || !response.ok) {
      throw new ToolError('WORKER_UNAVAILABLE', t('workerUnavailable', response && response.message), t('workerUnavailableHint'));
    }
    const out = response.result || {};
    if (!out.ok) throw new ToolError(out.code || 'OFFICE_ERROR', out.message || t('failed'), out.hint);
    return out;
  } finally {
    progressTokens.delete(progressToken);
  }
}

function requireString(args, name) {
  if (typeof args[name] !== 'string' || !args[name].trim()) throw new ToolError('INVALID_ARGS', t('nonEmptyString', name));
}

function optional(args, name, type) {
  if (args[name] === undefined || args[name] === null) return;
  const ok = type === 'integer' ? Number.isInteger(args[name])
    : type === 'array' ? Array.isArray(args[name])
      : typeof args[name] === type;
  if (!ok) throw new ToolError('INVALID_ARGS', t('mustBe', name, type));
}

function pick(args, names) {
  const out = {};
  for (const name of names) if (args[name] !== undefined && args[name] !== null) out[name] = args[name];
  return out;
}

function send(msg, payload) {
  return cindy.send(Object.assign({ type: 'tool-result', callId: msg.callId }, payload));
}

const worker = async (method, params, reqId) => (await callWorker(null, method, params, reqId)).result;

function uiData(data) {
  return { mcp: true, result: { content: [{ type: 'text', text: JSON.stringify({ ok: true }) }], structuredContent: data } };
}
