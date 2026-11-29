'use strict';
// Office plugin logic page. It validates tool calls, hands the work to the Node worker
// (node/worker.cjs) together with the task's working folder from Cindy's session context,
// forwards progress as tool heartbeats, opens previews in the task's right sidebar and
// answers the sidebar and settings pages. Messages follow Cindy's interface language
// (Simplified Chinese, otherwise English); the worker gets it with every request.

const NODE_TIMEOUT_MS = 120000; // silence window: the worker reports progress while Office or LibreOffice runs
const NODE_MAX_TOTAL_MS = 900000;
const progressTokens = new Map(); // token -> { callId } for tool calls, { reqId } for sidebar requests

// The task sidebar page (ui/task.html) and this logic page share an origin and talk over this channel.
const channel = new BroadcastChannel('office-kit-preview');
function toPage(message) {
  channel.postMessage(Object.assign({ to: 'page' }, message));
}

// ------------------------------------------------------------------------- language

const TEXT = {
  en: {
    workerUnavailable: (detail) => `The Office worker could not run: ${detail || 'no response'}.`,
    workerUnavailableHint: 'Try again; if it keeps failing, disable and re-enable the Office plugin.',
    failed: 'The Office operation failed.',
    nonEmptyString: (name) => `${name} must be a non-empty string.`,
    mustBe: (name, type) => `${name} must be ${{ integer: 'an integer', array: 'an array', boolean: 'true or false', string: 'a string', object: 'an object' }[type] || `a ${type}`}.`,
    operationsNonEmpty: 'operations must be a non-empty array.',
    dataObject: 'data must be an object of placeholder values.',
    noTask: 'There is no task whose sidebar can show the preview.',
    sidebarUnavailable: (detail) => `The preview could not be opened in the sidebar (${detail || 'no window'}).`,
    sidebarHint: 'Use document_render to look at the pages instead.',
    shownIn: 'Office tab of this task\'s right sidebar',
    previewNote: (unit, page, count) => `The user now sees ${{ sheet: 'sheet', slide: 'slide', page: 'page' }[unit]} ${page} of ${count} in the sidebar; it reloads by itself when the file changes. `
      + 'Do not describe the pages from this result; use document_render if you need to see them.',
    unknownRequest: 'Unknown request.',
    requestFailed: 'The request failed.',
    unknownAction: 'Unknown action.',
    unknownTool: (name) => `The Office plugin has no tool named ${name}.`,
  },
  zh: {
    workerUnavailable: (detail) => `Office 后台进程无法运行：${detail || '没有响应'}。`,
    workerUnavailableHint: '请重试；如果一直失败，先停用再启用 Office 插件。',
    failed: 'Office 操作失败。',
    nonEmptyString: (name) => `${name} 必须是非空字符串。`,
    mustBe: (name, type) => `${name} 必须是${{ integer: '整数', array: '数组', boolean: 'true 或 false', string: '字符串', object: '对象' }[type] || type}。`,
    operationsNonEmpty: 'operations 必须是非空数组。',
    dataObject: 'data 必须是由占位符值组成的对象。',
    noTask: '没有可以在侧栏显示预览的任务。',
    sidebarUnavailable: (detail) => `无法在侧栏打开预览（${detail || '没有窗口'}）。`,
    sidebarHint: '请改用 document_render 查看页面。',
    shownIn: '这个任务右侧栏的 Office 标签页',
    previewNote: (unit, page, count) => `用户现在在侧栏看到的是第 ${page}/${count} ${{ sheet: '个工作表', slide: '张幻灯片', page: '页' }[unit]}，文件改动后会自动刷新。`
      + '不要根据这个结果描述页面内容；需要查看时用 document_render。',
    unknownRequest: '未知的请求。',
    requestFailed: '请求失败。',
    unknownAction: '未知的操作。',
    unknownTool: (name) => `Office 插件没有名为 ${name} 的工具。`,
  },
};

// Only Simplified Chinese has a translation; every other interface language gets English.
const langOf = (context) => (context && (context.uiLocale || context.locale)) === 'zh-CN' ? 'zh' : 'en';
let lang = 'en';
// Read once at start; never hold a request for more than two seconds if the host is slow to answer.
const localeReady = Promise.race([
  Promise.resolve()
    .then(() => cindy.request({ kind: 'app-context' }))
    .then((reply) => { if (reply && reply.ok) lang = langOf(reply.context); })
    .catch(() => {}),
  new Promise((resolve) => setTimeout(resolve, 2000)),
]);

function t(key, ...args) {
  const entry = TEXT[lang][key] ?? TEXT.en[key];
  return typeof entry === 'function' ? entry(...args) : entry;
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
  if (!sessionId) throw new ToolError('NO_TASK', t('noTask'));
  const out = await callWorker(msg, 'office/preview-open', { input: args.input, page: args.page, ctx, sessionId });
  const p = out.result;
  const opened = await cindy.taskView({ sessionId });
  if (!opened || !opened.ok) {
    throw new ToolError('SIDEBAR_UNAVAILABLE', t('sidebarUnavailable', opened && opened.message), t('sidebarHint'));
  }
  // An already open sidebar page switches to this file; a newly opened one asks for the current file itself.
  toPage({ type: 'show', session: sessionId, docId: p.docId, page: p.page });
  const unit = p.family === 'calc' && p.labels ? 'sheet' : p.family === 'impress' ? 'slide' : 'page';
  return {
    result: {
      shownIn: t('shownIn'),
      input: p.path,
      kind: p.kind,
      pageCount: p.pageCount,
      page: p.page,
      ...(p.labels ? { sheets: p.labels } : {}),
      note: t('previewNote', unit, p.page, p.pageCount),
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
  if (!Array.isArray(args.operations) || !args.operations.length) throw new ToolError('INVALID_ARGS', t('operationsNonEmpty'));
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
  if (!args.data || typeof args.data !== 'object' || Array.isArray(args.data)) throw new ToolError('INVALID_ARGS', t('dataObject'));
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
      reply({ type: 'result', reqId: m.reqId, ok: false, message: t('unknownRequest') });
      return;
    }
    try {
      reply({ type: 'result', reqId: m.reqId, ok: true, data: await handler(m) });
    } catch (error) {
      reply({ type: 'result', reqId: m.reqId, ok: false, code: error.code, message: (error && error.message) || t('requestFailed') });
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
// It asks for what is on this computer first and for the latest release (network) separately,
// so the page is usable before GitHub answers.
const settingsChannel = new BroadcastChannel('office-kit-settings');
servePage(settingsChannel, {
  officecli: (m) => worker('office/officecli-state', { refresh: m.refresh === true }, m.reqId),
  latest: (m) => worker('office/officecli-state', { checkLatest: true, refresh: m.refresh === true }, m.reqId),
  engines: (m) => worker('office/status', { refresh: m.refresh === true }, m.reqId),
  job: (m) => worker('office/officecli-state', {}, m.reqId),
  start: (m) => {
    if (!['install', 'update', 'remove'].includes(m.action)) throw new ToolError('INVALID_ARGS', t('unknownAction'));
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
    if (msg.context) lang = langOf(msg.context);
    toPage({ type: 'locale' });
    settingsChannel.postMessage({ to: 'page', type: 'locale' });
    return;
  }
  if (msg.type !== 'tool-call') return;
  const ctx = sessionContext(msg.args);
  const args = withoutContext(msg.args);
  const handler = MODEL_TOOLS[msg.tool];
  if (!handler) {
    await localeReady;
    await send(msg, { ok: false, errorCode: 'UNKNOWN_TOOL', message: t('unknownTool', msg.tool) });
    return;
  }
  try {
    await localeReady;
    const out = await handler(msg, args, ctx);
    await send(msg, Object.assign({ ok: true, result: out.result }, out.images ? { images: out.images } : {}));
  } catch (error) {
    await send(msg, {
      ok: false,
      errorCode: error instanceof ToolError ? error.code : 'OFFICE_ERROR',
      message: (error && error.message) || t('failed'),
    });
  }
});
