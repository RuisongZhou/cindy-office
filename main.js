'use strict';
// Office plugin logic page. It validates tool calls, hands the work to the Node worker
// (node/worker.cjs) together with the task's working folder from Cindy's session context,
// forwards progress as tool heartbeats, opens previews in the task's right sidebar and
// answers the sidebar page's requests.

const NODE_TIMEOUT_MS = 120000; // silence window: the worker reports progress while LibreOffice runs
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
    local: raw.workdir_is_local !== false,
    readOnly: raw.workdir_is_read_only === true,
  };
}

function withoutContext(args) {
  const copy = Object.assign({}, args || {});
  delete copy.session_context;
  return copy;
}

class ToolError extends Error {
  constructor(code, message, hint) {
    super(hint ? `${message} ${hint}` : message);
    this.code = code;
  }
}

/** Run a worker method. `msg` is the tool call (its lifetime bounds the request) or null for sidebar requests. */
async function callWorker(msg, method, params, sidebarReqId) {
  const progressToken = token();
  progressTokens.set(progressToken, msg ? { callId: msg.callId } : { reqId: sidebarReqId });
  try {
    const response = await cindy.node.request(Object.assign({
      method,
      params: Object.assign({}, params, { progressToken }),
      timeoutMs: NODE_TIMEOUT_MS,
      maxTotalMs: NODE_MAX_TOTAL_MS,
    }, msg ? { callId: msg.callId, cancelWithCall: true } : {}));
    if (!response || !response.ok) {
      throw new ToolError('WORKER_UNAVAILABLE', `The Office worker could not run: ${(response && response.message) || 'no response'}.`,
        'Try again; if it keeps failing, disable and re-enable the Office plugin.');
    }
    const out = response.result || {};
    if (!out.ok) throw new ToolError(out.code || 'OFFICE_ERROR', out.message || 'The Office operation failed.', out.hint);
    return out;
  } finally {
    progressTokens.delete(progressToken);
  }
}

function requireString(args, name) {
  if (typeof args[name] !== 'string' || !args[name].trim()) throw new ToolError('INVALID_ARGS', `${name} must be a non-empty string.`);
}

function optional(args, name, type) {
  if (args[name] === undefined || args[name] === null) return;
  const ok = type === 'integer' ? Number.isInteger(args[name])
    : type === 'array' ? Array.isArray(args[name])
      : typeof args[name] === type;
  if (!ok) throw new ToolError('INVALID_ARGS', `${name} must be ${type === 'integer' ? 'an integer' : `a ${type}`}.`);
}

function send(msg, payload) {
  return cindy.send(Object.assign({ type: 'tool-result', callId: msg.callId }, payload));
}

// ----------------------------------------------------------------------- model tools

const MODEL_TOOLS = {
  async document_status(msg) {
    const out = await callWorker(msg, 'office/status', {});
    return { result: out.result };
  },

  async document_render(msg, args, ctx) {
    requireString(args, 'input');
    optional(args, 'pages', 'array');
    optional(args, 'sheet', 'string');
    optional(args, 'dpi', 'integer');
    optional(args, 'renderer', 'string');
    const out = await callWorker(msg, 'office/render', {
      input: args.input, pages: args.pages, sheet: args.sheet, dpi: args.dpi, renderer: args.renderer, ctx,
    });
    return { result: out.result, images: out.images && out.images.length ? out.images : undefined };
  },

  async document_convert(msg, args, ctx) {
    requireString(args, 'input');
    requireString(args, 'format');
    optional(args, 'output', 'string');
    optional(args, 'sheet', 'string');
    optional(args, 'overwrite', 'boolean');
    const out = await callWorker(msg, 'office/convert', {
      input: args.input, format: args.format, output: args.output, sheet: args.sheet, overwrite: args.overwrite === true, ctx,
    });
    return { result: out.result };
  },

  async document_recalculate(msg, args, ctx) {
    requireString(args, 'input');
    optional(args, 'format', 'string');
    optional(args, 'output', 'string');
    optional(args, 'overwrite', 'boolean');
    const out = await callWorker(msg, 'office/recalculate', {
      input: args.input, format: args.format, output: args.output, overwrite: args.overwrite === true, ctx,
    });
    return { result: out.result };
  },
};

// ------------------------------------------------------------------ sidebar preview

MODEL_TOOLS.document_preview = async function (msg, args, ctx) {
  requireString(args, 'input');
  optional(args, 'page', 'integer');
  let sessionId = ctx && ctx.sessionId;
  if (!sessionId) {
    const peek = await cindy.taskView({ peek: true });
    if (peek && peek.ok) sessionId = peek.sessionId;
  }
  if (!sessionId) throw new ToolError('NO_TASK', 'There is no task whose sidebar can show the preview.');
  const out = await callWorker(msg, 'office/preview-open', { input: args.input, page: args.page, ctx, sessionId });
  const p = out.result;
  const opened = await cindy.taskView({ sessionId });
  if (!opened || !opened.ok) {
    throw new ToolError('SIDEBAR_UNAVAILABLE', `The preview could not be opened in the sidebar (${(opened && opened.message) || 'no window'}).`,
      'Use document_render to look at the pages instead.');
  }
  // An already open sidebar page switches to this file; a newly opened one asks for the current file itself.
  toPage({ type: 'show', session: sessionId, docId: p.docId, page: p.page });
  const unit = p.family === 'calc' && p.labels ? 'sheet' : p.family === 'impress' ? 'slide' : 'page';
  return {
    result: {
      shownIn: 'Office tab of this task\'s right sidebar',
      input: p.path,
      kind: p.kind,
      pageCount: p.pageCount,
      page: p.page,
      ...(p.labels ? { sheets: p.labels } : {}),
      note: `The user now sees ${unit} ${p.page} of ${p.pageCount} in the sidebar; it reloads by itself when the file changes. `
        + 'Do not describe the pages from this result; use document_render if you need to see them.',
    },
  };
};

// ------------------------------------------------------------- OfficeCLI-backed tools

function pick(args, names) {
  const out = {};
  for (const name of names) if (args[name] !== undefined && args[name] !== null) out[name] = args[name];
  return out;
}

MODEL_TOOLS.document_inspect = async function (msg, args, ctx) {
  requireString(args, 'input');
  for (const [name, type] of [['view', 'string'], ['path', 'string'], ['selector', 'string'], ['range', 'string'],
    ['depth', 'integer'], ['start', 'integer'], ['end', 'integer'], ['maxLines', 'integer']]) optional(args, name, type);
  const out = await callWorker(msg, 'office/inspect', Object.assign(pick(args, ['input', 'view', 'path', 'depth', 'selector', 'start', 'end', 'maxLines', 'range']), { ctx }));
  return { result: out.result };
};

MODEL_TOOLS.document_edit = async function (msg, args, ctx) {
  requireString(args, 'input');
  optional(args, 'operations', 'array');
  optional(args, 'create', 'boolean');
  optional(args, 'output', 'string');
  optional(args, 'overwrite', 'boolean');
  if (!Array.isArray(args.operations) || !args.operations.length) throw new ToolError('INVALID_ARGS', 'operations must be a non-empty array.');
  const out = await callWorker(msg, 'office/edit', Object.assign(pick(args, ['input', 'operations', 'create', 'output', 'overwrite']), { ctx }));
  return { result: out.result };
};

MODEL_TOOLS.document_check = async function (msg, args, ctx) {
  requireString(args, 'input');
  optional(args, 'type', 'string');
  const out = await callWorker(msg, 'office/check', Object.assign(pick(args, ['input', 'type']), { ctx }));
  return { result: out.result };
};

MODEL_TOOLS.document_fill = async function (msg, args, ctx) {
  requireString(args, 'template');
  requireString(args, 'output');
  optional(args, 'overwrite', 'boolean');
  if (!args.data || typeof args.data !== 'object' || Array.isArray(args.data)) throw new ToolError('INVALID_ARGS', 'data must be an object of placeholder values.');
  const out = await callWorker(msg, 'office/fill', Object.assign(pick(args, ['template', 'output', 'data', 'overwrite']), { ctx }));
  return { result: out.result };
};

MODEL_TOOLS.document_reference = async function (msg, args) {
  requireString(args, 'format');
  optional(args, 'command', 'string');
  optional(args, 'element', 'string');
  const out = await callWorker(msg, 'office/reference', pick(args, ['format', 'command', 'element']));
  return { result: out.result };
};

// ---------------------------------------------- pages: task sidebar and settings page
// Both pages wake this logic page with /wake and resend each request until it is acknowledged.

const seenRequests = new Map(); // reqId -> time, so a page's resends are answered once

function servePage(pageChannel, handlers, needsSession) {
  const reply = (message) => pageChannel.postMessage(Object.assign({ to: 'page' }, message));
  pageChannel.onmessage = async (event) => {
    const m = event.data;
    if (!m || m.to !== 'brain' || typeof m.reqId !== 'string' || m.reqId.length > 80) return;
    if (needsSession && typeof m.session !== 'string') return;
    reply({ type: 'ack', reqId: m.reqId });
    if (seenRequests.has(m.reqId)) return;
    const now = Date.now();
    seenRequests.set(m.reqId, now);
    for (const [id, at] of seenRequests) if (now - at > 10 * 60 * 1000) seenRequests.delete(id);
    const handler = handlers[m.op];
    if (!handler) {
      reply({ type: 'result', reqId: m.reqId, ok: false, message: 'Unknown request.' });
      return;
    }
    try {
      reply({ type: 'result', reqId: m.reqId, ok: true, data: await handler(m) });
    } catch (error) {
      reply({ type: 'result', reqId: m.reqId, ok: false, code: error.code, message: (error && error.message) || 'The request failed.' });
    }
  };
}

const worker = async (method, params, reqId) => (await callWorker(null, method, params, reqId)).result;

servePage(channel, {
  state: (m) => worker('office/preview-state', { sessionId: m.session }, m.reqId),
  page: (m) => worker('office/preview-page', Object.assign({ sessionId: m.session, docId: m.docId, page: m.page },
    m.refresh === true ? { refresh: true } : {}), m.reqId),
  check: (m) => worker('office/preview-check', { sessionId: m.session, docId: m.docId }, m.reqId),
  forget: (m) => worker('office/preview-forget', { sessionId: m.session, docId: m.docId }, m.reqId),
}, true);

// The settings page only chooses an action; the worker decides what to download and from where.
const settingsChannel = new BroadcastChannel('office-kit-settings');
servePage(settingsChannel, {
  engines: async (m) => {
    const [engines, officecli] = await Promise.all([
      worker('office/status', {}, m.reqId),
      worker('office/officecli-state', { checkLatest: m.checkLatest === true, refresh: m.refresh === true }, m.reqId),
    ]);
    return { engines, officecli };
  },
  job: (m) => worker('office/officecli-state', {}, m.reqId),
  start: (m) => {
    if (!['install', 'update', 'remove'].includes(m.action)) throw new ToolError('INVALID_ARGS', 'Unknown action.');
    return worker('office/officecli-start', { action: m.action }, m.reqId);
  },
}, false);

cindy.onHostMessage(async (msg) => {
  if (msg.type === 'event' && msg.name === 'node-notification') {
    if (msg.method === 'progress' && msg.params) {
      const target = progressTokens.get(msg.params.token);
      const message = String(msg.params.message || '').slice(0, 200);
      if (target && target.callId) cindy.send({ type: 'tool-progress', callId: target.callId, message });
      if (target && target.reqId) toPage({ type: 'progress', reqId: target.reqId, message });
    }
    return;
  }
  if (msg.type === 'host-context-changed') {
    toPage({ type: 'locale' });
    settingsChannel.postMessage({ to: 'page', type: 'locale' });
    return;
  }
  if (msg.type !== 'tool-call') return;
  const ctx = sessionContext(msg.args);
  const args = withoutContext(msg.args);
  const handler = MODEL_TOOLS[msg.tool];
  if (!handler) {
    await send(msg, { ok: false, errorCode: 'UNKNOWN_TOOL', message: `The Office plugin has no tool named ${msg.tool}.` });
    return;
  }
  try {
    const out = await handler(msg, args, ctx);
    await send(msg, Object.assign({ ok: true, result: out.result }, out.images ? { images: out.images } : {}));
  } catch (error) {
    await send(msg, {
      ok: false,
      errorCode: error instanceof ToolError ? error.code : 'OFFICE_ERROR',
      message: (error && error.message) || 'The Office operation failed.',
    });
  }
});
