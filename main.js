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
    shownIn: 'Office Preview tab of this task\'s right sidebar',
    previewNote: (unit, page, count) => `The user now sees ${{ sheet: 'sheet', slide: 'slide', page: 'page' }[unit]} ${page} of ${count} in the sidebar; it reloads by itself when the file changes. `
      + 'Do not describe the pages from this result; use document_render if you need to see them.',
    unknownRequest: 'Unknown request.',
    requestFailed: 'The request failed.',
    unknownTool: (name) => `The Office plugin has no tool named ${name}.`,
    // presentation editor
    cardSlides: (n) => `${n} slide${n === 1 ? '' : 's'}`,
    cardHidden: (n) => `${n} hidden`,
    cardOpen: 'Open and edit',
    cardEditing: (p) => `Changes are saved to ${p}; the original stays as it is.`,
    cardCopyNote: 'Changes are saved to a copy; the original stays as it is.',
    openNote: 'The reply shows the deck as a card with its slides. The user edits it in the Office page, opened with the Office button in the task\'s title bar; clicking a slide in the card shows that slide there. Do not describe the slides from this result.',
    proposeNote: 'The proposal is shown in the Office page (the Office button in the task\'s title bar opens it) with a before / after view. The user decides there whether to apply it; nothing was written yet. Do not edit the file yourself for this request.',
    proposeConflictNote: 'The slide changed after this request was made, so the editor marks the proposal as a conflict; the user can ask for a new proposal from the latest version.',
    noSession: 'Cindy did not say which task this page belongs to. Reopen the Office page from the task\'s title bar.',
    askVisible: (name, n, instruction) => `Edit slide ${n} of ${name}: ${instruction}`,
    askSelected: (what) => ` (selected: ${what})`,
    askBox: (name, text) => `text box ${name}${text ? ` “${text}”` : ''}`,
    askText: (text) => `“${text}”`,
    askContextHead: '[Presentation change request from the Office editor]',
    askFile: (name, copy) => `File: ${name}. Applied changes are saved to ${copy}; the original file is not changed.`,
    askTarget: (n, id, v) => `Target: slide ${n} (slide_id ${id}, version ${v}). Work on this slide only, even if the user moves to another slide.`,
    askSelection: (what) => `The user selected: ${what}.`,
    askShapes: 'Text boxes on this slide (id, role, paragraphs):',
    askElement: 'The user asked about this one element: change that text box; change other text boxes on the slide only if the request needs it.',
    askPrevious: 'This continues an earlier request about the same slide. Earlier instructions, oldest first:',
    askPreviousProposal: (id, text) => `    your last proposal for shape_id ${id}: ${text}`,
    askShapeLine: (id, role, name, editable) => `- id ${id} (${role}${name ? `, ${name}` : ''})${editable ? '' : ' [left unchanged]'}`,
    askUnsupported: (list) => `Objects left unchanged in this version: ${list}.`,
    askHow: (id) => `How to answer: call the Office plugin (office-kit) tool presentation_propose_slide_edit with request_id "${id}", changes listing each text box to change (shape_id and its complete new paragraphs, "\\n" inside a paragraph is a line break) and a one-sentence summary. Do not edit the file yourself or with document_edit; the user previews the proposal in the editor and decides whether to apply it. Keep paragraphs you do not change exactly as they are.`,
    briefHead: (id) => `[Office editor request · request_id: ${id}]`,
    briefRead: (n, shape) => `First read the slide with presentation_read_slide (the request_id above). Change slide ${n} only${shape ? `; the user means text box shape_id ${shape}, change others only if the request needs it` : ''}.`,
    briefFollow: 'This adds to the user\'s earlier request on the same text: build on your last proposal.',
    briefHow: 'Then answer with presentation_propose_slide_edit (same request_id; changes: each text box to change, with its shape_id and complete new paragraphs). Do not edit the file yourself; the user previews the proposal in the editor and decides.',
    kinds: { chart: 'chart', table: 'table', smartart: 'SmartArt', picture: 'picture', media: 'video/audio', ink: 'ink', object: 'embedded object' },
    sendUnavailable: 'Cindy could not add the request to this conversation.',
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
    shownIn: '这个任务右侧栏的 Office 预览标签页',
    previewNote: (unit, page, count) => `用户现在在侧栏看到的是第 ${page}/${count} ${{ sheet: '个工作表', slide: '张幻灯片', page: '页' }[unit]}，文件改动后会自动刷新。`
      + '不要根据这个结果描述页面内容；需要查看时用 document_render。',
    unknownRequest: '未知的请求。',
    requestFailed: '请求失败。',
    unknownTool: (name) => `Office 插件没有名为 ${name} 的工具。`,
    cardSlides: (n) => `${n} 页`,
    cardHidden: (n) => `${n} 页隐藏`,
    cardOpen: '打开并编辑',
    cardEditing: (p) => `修改会保存到 ${p}，原文件保持不变。`,
    cardCopyNote: '修改会另存为副本，原文件保持不变。',
    openNote: '回复里已显示这份演示文稿的卡片。用户在 Office 页面里编辑它（点任务标题栏的「Office」按钮打开）；点卡片里的某一页，Office 页面会定位到那一页。不要根据这个结果描述幻灯片内容。',
    proposeNote: '建议已显示在 Office 页面里（点任务标题栏的「Office」按钮打开），带修改前后对照。用户会在那里决定是否应用，现在还没有写入文件。不要为这条请求自己去改文件。',
    proposeConflictNote: '这条请求发出后，这一页又被改过，编辑器会把建议标为版本冲突；用户可以让你基于最新版本重新生成。',
    noSession: 'Cindy 没有告诉插件这个页面属于哪个任务。请从任务标题栏重新打开 Office 页面。',
    askVisible: (name, n, instruction) => `修改「${name}」第 ${n} 页：${instruction}`,
    askSelected: (what) => `（选中：${what}）`,
    askBox: (name, text) => `文本框 ${name}${text ? `「${text}」` : ''}`,
    askText: (text) => `「${text}」`,
    askContextHead: '[来自 Office 演示文稿编辑器的修改请求]',
    askFile: (name, copy) => `文件：${name}。应用后的修改保存到 ${copy}，原文件不变。`,
    askTarget: (n, id, v) => `目标：第 ${n} 页（slide_id ${id}，版本 ${v}）。只处理这一页，用户之后翻到别的页面也不影响。`,
    askSelection: (what) => `用户选中了：${what}。`,
    askShapes: '这一页的文本框（id、角色、段落）：',
    askElement: '用户是针对这一个元素提的要求：修改这个文本框；只有确实需要时才改本页其他文本框。',
    askPrevious: '这是接着之前对同一页的要求继续提的。之前的要求（从早到晚）：',
    askPreviousProposal: (id, text) => `    你上一次对 shape_id ${id} 的建议：${text}`,
    askShapeLine: (id, role, name, editable) => `- id ${id}（${role}${name ? `，${name}` : ''}）${editable ? '' : '［保持原样］'}`,
    askUnsupported: (list) => `首版保持原样、不参与修改的对象：${list}。`,
    askHow: (id) => `回复方式：调用 Office 插件（office-kit）的 presentation_propose_slide_edit 工具，request_id 填 "${id}"，changes 列出每个要改的文本框（shape_id 和它完整的新 paragraphs 列表，段内换行用 "\\n"），summary 用一句话说明改了什么。不要自己改文件，也不要用 document_edit；用户会在编辑器里预览建议后决定是否应用。不改的段落保持原文。`,
    briefHead: (id) => `[Office 编辑器的修改请求 · request_id: ${id}]`,
    briefRead: (n, shape) => `先用 presentation_read_slide（填上面的 request_id）读取这一页的文本框；只改第 ${n} 页${shape ? `，用户指的是 shape_id ${shape} 这个文本框，确有需要才改其他文本框` : ''}。`,
    briefFollow: '这是对同一处的追加要求，在你上一次建议的基础上改。',
    briefHow: '然后用 presentation_propose_slide_edit 提交建议（同一个 request_id；changes 写每个要改的文本框的 shape_id 和完整的新段落）。不要自己改文件，用户会在编辑器里预览后决定是否应用。',
    kinds: { chart: '图表', table: '表格', smartart: 'SmartArt', picture: '图片', media: '音视频', ink: '墨迹', object: '嵌入对象' },
    sendUnavailable: 'Cindy 没能把请求加入这条对话。',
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
    local: raw.workdir_is_local === true,
    readOnly: typeof raw.workdir_is_read_only === 'boolean' ? raw.workdir_is_read_only : null,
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

// ------------------------------------------------------------ presentation editor

async function taskSession(ctx) {
  if (ctx && ctx.sessionId) return ctx.sessionId;
  const peek = await cindy.taskView({ peek: true });
  if (peek && peek.ok && peek.sessionId) return peek.sessionId;
  throw new ToolError('NO_TASK', t('noTask'));
}

MODEL_TOOLS.presentation_open = async function (msg, args, ctx) {
  requireString(args, 'input');
  optional(args, 'slide', 'integer');
  const sessionId = await taskSession(ctx);
  const out = await callWorker(msg, 'deck/open', { input: args.input, slide: args.slide, ctx, sessionId });
  const d = out.result;
  navigate(sessionId, { docId: d.docId, slideId: d.slideId });
  const forModel = {
    input: d.path, slideCount: d.slideCount, ...(d.hiddenCount ? { hiddenSlides: d.hiddenCount } : {}),
    ...(d.editing ? { editedCopy: d.editing } : {}), note: t('openNote'),
  };
  // The editor card (ui/editor.html) reads the deck from _meta; the AI sees content only.
  return {
    result: {
      content: [{ type: 'text', text: JSON.stringify(forModel) }],
      structuredContent: forModel,
      _meta: { officeDeck: { docId: d.docId, name: d.name, path: d.path, slideCount: d.slideCount, title: d.title, editing: d.editing } },
    },
  };
};

MODEL_TOOLS.presentation_read_slide = async function (msg, args, ctx) {
  optional(args, 'request_id', 'string');
  optional(args, 'input', 'string');
  optional(args, 'slide', 'integer');
  if (!args.request_id) requireString(args, 'input');
  const sessionId = await taskSession(ctx);
  const out = await callWorker(msg, 'deck/read', { requestId: args.request_id, input: args.input, slide: args.slide, ctx, sessionId });
  const r = out.result;
  return {
    result: {
      input: r.path, ...(r.editing ? { editedCopy: r.editing } : {}), slideCount: r.slideCount,
      slide: {
        number: r.slide.number, slide_id: r.slide.slideId, version: r.slide.version, hidden: r.slide.hidden,
        shapes: r.slide.shapes.map((s) => ({
          shape_id: s.id, name: s.name, role: s.role, editable: s.editable, ...(s.fixedParagraphs ? { fixedParagraphCount: true } : {}),
          paragraphs: s.paragraphs.map((p) => p.text),
        })),
        unchangedObjects: r.slide.unsupported.map((u) => u.kind),
      },
      ...(r.request ? { request: r.request } : {}),
    },
  };
};

MODEL_TOOLS.presentation_propose_slide_edit = async function (msg, args, ctx) {
  optional(args, 'request_id', 'string');
  optional(args, 'input', 'string');
  optional(args, 'slide', 'integer');
  optional(args, 'summary', 'string');
  optional(args, 'changes', 'array');
  if (!args.request_id) requireString(args, 'input');
  const sessionId = await taskSession(ctx);
  const out = await callWorker(msg, 'deck/propose', {
    requestId: args.request_id, input: args.input, slide: args.slide, summary: args.summary, changes: args.changes, ctx, sessionId,
  });
  const r = out.result;
  // Retain the target for the next opening of the native editor.
  navigate(sessionId, { docId: r.docId, slideId: r.request.slideId, requestId: r.request.requestId });
  return {
    result: {
      request_id: r.request.requestId, slide: r.request.slideNumber, changedTextBoxes: r.request.proposal.changes.length,
      appliesTo: r.copyPath, status: 'waiting for the user',
      note: `${t('proposeNote')}${r.request.conflict ? ` ${t('proposeConflictNote')}` : ''}`,
    },
  };
};

MODEL_TOOLS.document_open = async function (msg, args, ctx) {
  requireString(args, 'input');
  optional(args, 'unit_id', 'string');
  const sessionId = await taskSession(ctx);
  const { result: document } = await callWorker(msg, 'doc/open', { input: args.input, unitId: args.unit_id, ctx, sessionId });
  navigate(sessionId, { docId: document.docId, slideId: document.unitId, editor: document.kind });
  const forModel = {
    input: document.path, kind: document.kind, unitId: document.unitId, units: document.units,
    ...(document.editing ? { editedCopy: document.editing } : {}),
    note: lang === 'zh'
      ? '文件卡片可在 Office 侧栏打开。请用 document_read_section 和 document_propose_edit 协助修改。'
      : 'Open the file card in the Office sidebar. Use document_read_section and document_propose_edit to collaborate.',
  };
  return { result: {
    content: [{ type: 'text', text: JSON.stringify(forModel) }],
    structuredContent: forModel,
    _meta: { officeDocument: document },
  } };
};

async function documentToolParams(args, ctx) {
  optional(args, 'request_id', 'string');
  optional(args, 'unit_id', 'string');
  optional(args, 'range', 'string');
  if (!args.request_id) requireString(args, 'input');
  return {
    sessionId: await taskSession(ctx), ctx, input: args.input,
    requestId: args.request_id, unitId: args.unit_id, range: args.range,
  };
}

MODEL_TOOLS.document_read_section = async function (msg, args, ctx) {
  return callWorker(msg, 'doc/read', await documentToolParams(args, ctx));
};

MODEL_TOOLS.document_propose_edit = async function (msg, args, ctx) {
  optional(args, 'base_version', 'string');
  optional(args, 'summary', 'string');
  optional(args, 'edits', 'array');
  const params = await documentToolParams(args, ctx);
  if (!params.requestId) requireString(args, 'base_version');
  const { result } = await callWorker(msg, 'doc/propose', {
    ...params, baseVersion: args.base_version, edits: args.edits, summary: args.summary,
  });
  const { docId, request, kind } = result;
  const target = { docId, requestId: request.requestId, slideId: request.unitId, editor: kind };
  navigate(params.sessionId, target);
  return { result: {
    request_id: request.requestId, changedItems: request.proposal.changes.length,
    status: 'waiting for the user', note: t('proposeNote'),
  } };
};

// A short-lived lease binds one host-approved file to one peer. Files and paths
// are resolved locally when the lease is issued, never from an incoming packet.
const SYNC_PROTOCOL = 'office-edit/1';
const SYNC_MAX_BYTES = 48 * 1024;
const SYNC_LEASE_MS = 15 * 60 * 1000;
const SYNC_MAX_LEASES = 20;
const SYNC_LOOPBACK = 'loopback';
const SYNC_TICKET = /^[a-f0-9]{8}(?:-[a-f0-9]{4}){3}-[a-f0-9]{12}$/;
const SYNC_DEVICE = /^[a-f0-9]{64}$/;
const PPT_SLIDE = /^\d{1,10}$/;
const PPT_CHUNK_SIZE = 24 * 1024;
const PPT_IMAGE_LIMIT = 850 * 1024;
const PPT_GRANT_STORAGE_KEY = 'office-kit:shared-ppt:v1';
const PPT_SYNC_METHODS = {
  'deck-state': 'deck/state', 'deck-slide': 'deck/slide', page: 'office/preview-page',
  check: 'office/preview-check', 'deck-save': 'deck/save', 'deck-undo': 'deck/undo',
};
const syncLeases = new Map();
try {
  const stored = JSON.parse(localStorage.getItem(PPT_GRANT_STORAGE_KEY) || '[]');
  for (const [id, lease] of stored) {
    if (syncLeases.size >= SYNC_MAX_LEASES) break;
    if (lease?.kind === 'ppt' && lease.expiresAt > Date.now() && SYNC_TICKET.test(id) && SYNC_DEVICE.test(lease.peer)) {
      syncLeases.set(id, { ...lease, images: new Map() });
    }
  }
} catch { /* The plugin may start with an empty or unavailable browser store. */ }

function syncText(zh, en) { return lang === 'zh' ? zh : en; }
function syncError(code, zh, en) { return new ToolError(code, syncText(zh, en)); }
function syncFits(data) {
  return new TextEncoder().encode(JSON.stringify(data)).byteLength <= SYNC_MAX_BYTES;
}
function persistPptGrants() {
  const stored = [];
  for (const [id, lease] of syncLeases) {
    if (lease.kind !== 'ppt') continue;
    const { images, ...grant } = lease;
    stored.push([id, grant]);
  }
  localStorage.setItem(PPT_GRANT_STORAGE_KEY, JSON.stringify(stored));
}
function activeLeases() {
  for (const [id, lease] of syncLeases) if (Date.now() >= lease.expiresAt) syncLeases.delete(id);
  return syncLeases;
}
function syncContext(ctx, write) {
  if (!ctx?.sessionId || !ctx.workdir || ctx.local !== true) {
    throw syncError('NO_LOCAL_TASK', '请在本机项目任务中使用此工具。', 'Use this tool in a local project task.');
  }
  if (write && ctx.readOnly !== false) {
    throw syncError('READ_ONLY', '当前任务无法写入文件。', 'The current task cannot write files.');
  }
}
function requireSync() {
  if (typeof cindy.deviceSync !== 'function') throw syncError('SYNC_UNAVAILABLE', '当前 Cindy 不支持设备同步。', 'This Cindy version does not support device sync.');
}
function syncResponse(reply) {
  if (!reply?.ok) throw syncError(reply?.code || reply?.errorCode || 'SYNC_FAILED', '设备同步请求未完成。请先读取当前版本再决定是否重试。', 'The sync request did not complete. Read the current version before retrying.');
  return reply.data;
}
function validateSyncPacket(data) {
  if (!data || data.protocol !== SYNC_PROTOCOL ||
      (!['read', 'save', 'page-chunk'].includes(data.action) && !Object.hasOwn(PPT_SYNC_METHODS, data.action)) ||
      typeof data.share !== 'string' || !SYNC_TICKET.test(data.share) || !syncFits(data)) {
    throw syncError('INVALID_SYNC_PACKET', '同步请求格式无效或超出大小限制。', 'The sync request is invalid or exceeds the size limit.');
  }
  if (data.action === 'save' &&
      (!/^[a-f0-9]{64}$/.test(data.baseVersion || '') || typeof data.unitId !== 'string' ||
       !Array.isArray(data.edits) || !data.edits.length)) {
    throw syncError('INVALID_SYNC_EDIT', '保存需要读取得到的段落组或工作表、版本号和改动。', 'Saving requires a section, its version, and edits from a prior read.');
  }
}

function pptChunk(lease, imageId, offset) {
  const data = lease.images.get(imageId);
  if (!data || !Number.isSafeInteger(offset) || offset < 0 || offset >= data.length || offset % PPT_CHUNK_SIZE) {
    throw syncError('SYNC_PREVIEW_EXPIRED', '幻灯片预览已失效，请重试。', 'The slide preview has expired. Try again.');
  }
  const chunk = data.slice(offset, offset + PPT_CHUNK_SIZE);
  const next = offset + chunk.length;
  if (next === data.length) lease.images.delete(imageId);
  return { chunk, next: next < data.length ? next : null };
}

async function servePptSync(lease, data) {
  const { action, share, slideId, baseVersion, changes, page, undoId } = data;
  if (action === 'page-chunk') return pptChunk(lease, data.imageId, data.offset);
  if (!Object.hasOwn(PPT_SYNC_METHODS, action) ||
      (['deck-slide', 'deck-save'].includes(action) && (typeof slideId !== 'string' || !PPT_SLIDE.test(slideId))) ||
      (action === 'deck-save' && (!/^[a-f0-9]{16}$/.test(baseVersion || '') || !Array.isArray(changes) || !changes.length)) ||
      (action === 'deck-undo' && !/^[a-f0-9]{16}$/.test(undoId || '')) ||
      (action === 'page' && (!Number.isSafeInteger(page) || page < 1))) {
    throw syncError('INVALID_SYNC_PACKET', 'PPT 同步请求参数无效。', 'Invalid PowerPoint sync request.');
  }
  if ((action === 'deck-save' || action === 'deck-undo') && !lease.writable)
    throw syncError('READ_ONLY', '此文件授权仅允许读取。', 'This file grant permits reading only.');
  const { docId, sessionId, access } = lease;
  const reply = await worker(PPT_SYNC_METHODS[action], { docId, sessionId, access, slideId, page, baseVersion, changes, undoId });
  if (action === 'deck-state') return {
    ...pick(reply, ['name', 'lastSlideId', 'slides', 'size']), docId: share, path: reply.name,
    editing: reply.editing ? syncText('已保存到源设备的副本', 'Saved to a copy on the source device') : null,
    readOnly: !lease.writable, remote: true, requests: [], history: [],
    undo: lease.writable && reply.undo ? pick(reply.undo, ['id', 'slideId']) : null,
  };
  if (action === 'deck-save') return { ...pick(reply, ['slideId', 'version']), editing: reply.editing ? syncText('源设备的编辑副本', 'the edited copy on the source device') : null };
  if (action !== 'page') return reply;
  const { image } = reply;
  if (!image?.data || image.data.length > PPT_IMAGE_LIMIT) throw syncError('SYNC_RESULT_TOO_LARGE', '幻灯片预览超出传输限制。', 'The slide preview exceeds the transfer limit.');
  if (lease.images.size >= 8) lease.images.delete(lease.images.keys().next().value);
  const imageId = crypto.randomUUID();
  lease.images.set(imageId, image.data);
  return { ...pick(reply, ['name', 'kind', 'family', 'pageCount', 'page', 'modifiedAt', 'renderer']),
    docId: share, path: reply.name, image: { ...pick(image, ['mimeType', 'width', 'height']), imageId, ...pptChunk(lease, imageId, 0) } };
}

async function serveSyncPacket(peer, data) {
  if (data?.protocol === SYNC_PROTOCOL && data.action === 'ppt-inbox' && Object.keys(data).length === 2) {
    return [...activeLeases()].filter(([, lease]) => lease.kind === 'ppt' && lease.peer === peer)
      .map(([ticket, lease]) => ({ ticket, name: lease.name, expiresAt: lease.expiresAt }));
  }
  validateSyncPacket(data);
  const lease = activeLeases().get(data.share);
  if (!lease || lease.peer !== peer) throw syncError('SYNC_SHARE_UNAVAILABLE', '此设备的文件授权已过期或无效。', 'The file grant for this device is unavailable or has expired.');
  if (lease.kind === 'ppt') {
    const result = await servePptSync(lease, data);
    if (!syncFits(result)) throw syncError('SYNC_RESULT_TOO_LARGE', 'PPT 内容超出同步大小限制。', 'The PowerPoint data exceeds the sync limit.');
    return result;
  }
  if (!['read', 'save'].includes(data.action)) throw syncError('INVALID_SYNC_PACKET', '此授权只能读取或保存 Word 和 Excel。', 'This grant supports Word and Excel reads and saves only.');
  if (data.action === 'save' && !lease.writable) throw syncError('READ_ONLY', '此文件授权仅允许读取。', 'This file grant permits reading only.');
  const { docId, sessionId, access } = lease;
  const request = pick(data, ['unitId', 'range', 'baseVersion', 'edits']);
  const reply = await worker(data.action === 'read' ? 'doc/unit' : 'doc/save', { ...request, docId, sessionId, access });
  const result = data.action === 'read' ? reply : { version: reply.version, savedToCopy: Boolean(reply.editing) };
  if (!syncFits(result)) throw syncError('SYNC_RESULT_TOO_LARGE', '内容超出同步大小限制。Excel 可缩小读取区域。', 'The section exceeds the sync limit. In Excel, request a smaller range.');
  return result;
}

async function requestSync(peer, packet, retryBusy = false) {
  requireSync();
  let response = await cindy.deviceSync({ op: 'request', peer, data: packet });
  for (let attempt = 0; retryBusy && !response?.ok && ['SYNC_CONNECTING', 'SYNC_BUSY'].includes(response?.errorCode) && attempt < 4; attempt++) {
    await new Promise(resolve => setTimeout(resolve, 250 * (attempt + 1)));
    response = await cindy.deviceSync({ op: 'request', peer, data: packet });
  }
  const reply = syncResponse(response);
  if (!reply?.ok) throw new ToolError(reply?.code || 'SYNC_FAILED', reply?.message || t('failed'));
  return reply.result;
}

MODEL_TOOLS.office_sync_status = async function () {
  requireSync();
  const result = await cindy.deviceSync({ op: 'status' });
  if (!result?.ok) syncResponse(result);
  return { result };
};

MODEL_TOOLS.office_sync_share = async function (msg, args, ctx) {
  requireString(args, 'input');
  requireString(args, 'peer');
  optional(args, 'writable', 'boolean');
  syncContext(ctx, args.writable === true);
  if (args.peer !== SYNC_LOOPBACK) {
    requireSync();
    const status = await cindy.deviceSync({ op: 'status' });
    if (!status?.ok) syncResponse(status);
    if (!status.peers?.some((device) => device.deviceId === args.peer)) {
      throw syncError('SYNC_PEER_UNAVAILABLE', '此设备当前不在可用同步设备列表中。', 'The selected device is not available for sync.');
    }
  }
  const leases = activeLeases();
  const writable = args.writable === true;
  if (/\.pptx$/i.test(args.input)) {
    if (args.peer === SYNC_LOOPBACK) throw syncError('INVALID_SYNC_PACKET', '请为 PPT 选择实际的接收设备。', 'Select a receiving device for PowerPoint.');
    const { result: ppt } = await callWorker(msg, 'deck/open', { input: args.input, sessionId: ctx.sessionId, ctx });
    const existing = [...leases].find(([, lease]) => lease.kind === 'ppt' && lease.peer === args.peer &&
      lease.sessionId === ctx.sessionId && lease.docId === ppt.docId);
    if (!existing && leases.size >= SYNC_MAX_LEASES) throw syncError('SYNC_LIMIT', '当前文件授权过多，请撤销一项后再试。', 'Revoke an existing file grant before sharing another.');
    const id = crypto.randomUUID();
    const expiresAt = Date.now() + SYNC_LEASE_MS;
    if (existing) leases.delete(existing[0]);
    leases.set(id, { kind: 'ppt', peer: args.peer, name: ppt.name, writable, docId: ppt.docId,
      sessionId: ctx.sessionId, access: ctx, expiresAt, images: new Map() });
    try { persistPptGrants(); } catch (error) {
      leases.delete(id);
      if (existing) leases.set(...existing);
      throw error;
    }
    return { result: { share_id: id, kind: 'ppt', name: ppt.name, expiresAt, writable,
      note: syncText('请在接收设备打开「Office · PPT」。', 'Open Office · PPT on the receiving device.') } };
  }
  if (leases.size >= SYNC_MAX_LEASES) throw syncError('SYNC_LIMIT', '当前文件授权过多，请撤销一项后再试。', 'Revoke an existing file grant before sharing another.');
  const { result: doc } = await callWorker(msg, 'doc/open', { input: args.input, sessionId: ctx.sessionId, ctx });
  const id = crypto.randomUUID();
  const expiresAt = Date.now() + SYNC_LEASE_MS;
  syncLeases.set(id, { peer: args.peer, writable: args.writable === true, docId: doc.docId, sessionId: ctx.sessionId, access: ctx, expiresAt });
  return { result: { share_id: id, name: doc.name, kind: doc.kind, units: doc.units, expiresAt, writable: args.writable === true } };
};

MODEL_TOOLS.office_sync_revoke = async function (_msg, args, ctx) {
  requireString(args, 'share_id');
  syncContext(ctx, false);
  const lease = activeLeases().get(args.share_id);
  if (lease?.sessionId !== ctx.sessionId) return { result: { revoked: false } };
  syncLeases.delete(args.share_id);
  if (lease.kind === 'ppt') {
    try { persistPptGrants(); } catch (error) { syncLeases.set(args.share_id, lease); throw error; }
  }
  return { result: { revoked: true } };
};

MODEL_TOOLS.office_sync_edit = async function (_msg, args, ctx) {
  requireString(args, 'peer');
  requireString(args, 'share_id');
  syncContext(ctx, args.action === 'save');
  const packet = { protocol: SYNC_PROTOCOL, action: args.action, share: args.share_id,
    unitId: args.unit_id, range: args.range, baseVersion: args.base_version, edits: args.edits };
  validateSyncPacket(packet);
  if (args.peer === SYNC_LOOPBACK) {
    const lease = activeLeases().get(args.share_id);
    if (lease?.sessionId !== ctx.sessionId) throw syncError('SYNC_SHARE_UNAVAILABLE', '单机测试授权只在创建它的任务内有效。', 'A loopback grant is only valid in its originating task.');
    return { result: await serveSyncPacket(SYNC_LOOPBACK, packet) };
  }
  return { result: await requestSync(args.peer, packet) };
};

async function replyToSyncPacket(msg) {
  if (typeof msg.requestId !== 'string' || typeof msg.peer !== 'string' || msg.peer === SYNC_LOOPBACK) return;
  let response;
  try {
    response = { ok: true, result: await serveSyncPacket(msg.peer, msg.data) };
  } catch (error) {
    // File errors from the worker may contain an absolute path. Only grant and
    // protocol errors have user-facing details on the other device.
    const code = error instanceof ToolError ? error.code : 'SYNC_FAILED';
    const message = code.startsWith('SYNC_') || code.startsWith('INVALID_SYNC_') || code === 'READ_ONLY'
      ? error.message : syncText('文件操作未完成。请在文件所在电脑检查文件，或重新读取当前版本。', 'The edit did not complete. Check the source file or read the current version.');
    response = { ok: false, code, message };
  }
  await cindy.deviceSync({ op: 'reply', requestId: msg.requestId, data: response });
}

async function askDocument(m) {
  const created = await documentWorker('request', m);
  const { request, name, label } = created;
  const where = [name, label, request.range, request.targetId].filter(Boolean).join(' · ');
  const text = lang === 'zh'
    ? `Office 修改请求（${where}）：${request.instruction}`
    : `Office change request (${where}): ${request.instruction}`;
  const brief = lang === 'zh'
    ? `请用 Office 插件（office-kit）的 document_read_section 读取 request_id "${request.requestId}"，再用 document_propose_edit 提出同一 request_id 的修改。edits 列出 {id, value}。用户在侧栏审核应用。`
    : `Use the Office plugin (office-kit) document_read_section with request_id "${request.requestId}", then document_propose_edit with the same request_id and edits as {id, value}. The user reviews and applies the proposal in the sidebar.`;
  const context = [brief, request.targetId && (lang === 'zh' ? `用户选中了 ${request.targetId}。` : `The user selected ${request.targetId}.`)].filter(Boolean).join('\n');
  const sent = await deliverRequest(m.session, { text, brief, context }, `office-kit:${request.requestId}`);
  const delivery = sent.ok ? sent.delivery : 'manual';
  await documentWorker('request-mark', { ...m, requestId: request.requestId, delivery }).catch(() => {});
  return {
    request: { ...request, delivery }, sent: sent.ok,
    ...(sent.ok ? {} : { fallback: { reason: sent.message, code: sent.code, text: `${text}\n\n${brief}` } }),
  };
}

/**
 * The request as a message: a short visible line, the full details for the AI (sent as hidden
 * context where the host supports it) and a brief version for when everything must be visible
 * (the card, older hosts, a copied fallback): it points the AI to presentation_read_slide.
 */
function requestMessage(created) {
  const { request, slide, deck } = created;
  const clip = (text, n) => (text.length > n ? `${text.slice(0, n)}…` : text);
  let selected = '';
  if (request.selection) {
    const shape = request.selection.shapeId ? slide.shapes.find((s) => s.id === request.selection.shapeId) : null;
    if (request.selection.text) selected = t('askText', clip(request.selection.text, 80));
    else if (shape) selected = t('askBox', shape.name || shape.id, clip(shape.paragraphs.map((p) => p.text).join(' / '), 40));
  }
  const text = t('askVisible', deck.name, slide.number, request.instruction) + (selected ? t('askSelected', selected) : '');
  const lines = [t('askContextHead'), `request_id: ${request.requestId}`];
  const copy = deck.editing || deck.name.replace(/\.pptx$/i, '.edited.pptx');
  lines.push(t('askFile', deck.path, copy));
  lines.push(t('askTarget', slide.number, slide.slideId, slide.version));
  if (request.selection) {
    const shape = request.selection.shapeId ? slide.shapes.find((s) => s.id === request.selection.shapeId) : null;
    const parts = [];
    if (shape) parts.push(`shape_id ${shape.id}${shape.name ? ` (${shape.name})` : ''}`);
    if (request.selection.text) parts.push(`“${clip(request.selection.text, 1500)}”`);
    if (parts.length) lines.push(t('askSelection', parts.join(' · ')));
    if (shape && !request.selection.text) lines.push(t('askElement'));
  }
  if (created.previous && created.previous.length) {
    lines.push(t('askPrevious'));
    created.previous.forEach((p, i) => {
      lines.push(`  ${i + 1}. ${clip(p.instruction || '', 500)}`);
      for (const c of p.proposal || []) lines.push(t('askPreviousProposal', c.shapeId, clip(JSON.stringify(c.after), 600)));
    });
  }
  lines.push(t('askShapes'));
  let budget = 24000;
  for (const s of slide.shapes) {
    lines.push(t('askShapeLine', s.id, s.role, s.name, s.editable));
    s.paragraphs.forEach((p, i) => {
      const line = `    ${i + 1}. ${JSON.stringify(p.text)}`;
      if (budget > 0) lines.push(budget > line.length ? line : `${line.slice(0, budget)}…`);
      budget -= line.length;
    });
  }
  if (slide.unsupported.length) {
    const counts = {};
    for (const u of slide.unsupported) counts[u.kind] = (counts[u.kind] || 0) + 1;
    const kinds = TEXT[lang].kinds || TEXT.en.kinds;
    lines.push(t('askUnsupported', Object.entries(counts).map(([k, n]) => `${kinds[k] || k} × ${n}`).join(', ')));
  }
  lines.push(t('askHow', request.requestId));
  const elementShape = request.selection && request.selection.shapeId && !request.selection.text ? request.selection.shapeId : null;
  const brief = [t('briefHead', request.requestId), t('briefRead', slide.number, elementShape)];
  if (created.previous && created.previous.length) brief.push(t('briefFollow'));
  brief.push(t('briefHow'));
  return { text, context: lines.join('\n'), brief: brief.join('\n') };
}

/** Add the request to the task's own conversation (the same task, or the companion's main chat). */
async function deliverRequest(sessionId, message, requestKey) {
  if (!cindy.targets || typeof cindy.targets.send !== 'function') return { ok: false, code: 'UNSUPPORTED', message: t('sendUnavailable') };
  try {
    const target = await cindy.targets.resolve({ session: sessionId });
    let useContext = false;
    try {
      const caps = await cindy.tasks.capabilities();
      useContext = Boolean(caps && caps.messageContext === true);
    } catch { /* older host: put everything in the text */ }
    const res = await cindy.targets.send(Object.assign({
      target: { kind: target.kind, id: target.id }, requestKey, delivery: 'queue',
    }, useContext ? { text: message.text, context: message.context } : { text: `${message.text}\n\n${message.brief}` }));
    return { ok: true, delivery: (res && res.delivery) || 'queue', target: target.kind };
  } catch (error) {
    return { ok: false, code: (error && error.code) || 'SEND_FAILED', message: (error && error.message) || t('sendUnavailable') };
  }
}

async function askAi(m) {
  const created = await worker('deck/request', {
    sessionId: m.session, docId: m.docId, slideId: m.slideId, baseVersion: m.baseVersion,
    instruction: m.instruction, selection: m.selection, replaces: m.replaces,
  }, m.reqId);
  const message = requestMessage(created);
  const sent = await deliverRequest(m.session, message, `office-kit:${created.request.requestId}`);
  await worker('deck/request-mark', {
    sessionId: m.session, docId: m.docId, requestId: created.request.requestId, delivery: sent.ok ? sent.delivery : 'manual',
  }, m.reqId).catch(() => {});
  return {
    request: Object.assign({}, created.request, { delivery: sent.ok ? sent.delivery : 'manual' }),
    sent: sent.ok,
    ...(sent.ok ? {} : { fallback: { reason: sent.message, code: sent.code, text: `${message.text}\n\n${message.brief}` } }),
  };
}

// ------------------------------------------------------------ request progress
// While a request waits for the AI, the editor says where it is: still queued behind earlier
// work, being worked on, waiting for the user in the conversation, or finished without a
// proposal. Two sources: the receipt of the plugin's own message (targets.get: delivered,
// withdrawn, or the outcome of the turn that handled it), and the task's turn and approval
// timing events (subscribe topics "turn" and "activity": timing only, no content).

const taskActivity = new Map(); // sessionId -> { running, startedAt, approvals:Set, questions:Set }
const TASK_EVENTS = new Set(['did-turn-start', 'did-turn-end', 'did-approval-start', 'did-approval-end', 'did-user-input-start', 'did-user-input-end']);

function onTaskEvent(msg) {
  if (msg.dropped) taskActivity.clear(); // events were missed: forget what we thought we knew
  const d = msg.data || {};
  if (typeof d.sessionId !== 'string') return;
  let a = taskActivity.get(d.sessionId);
  if (!a) { a = { running: null, startedAt: 0, approvals: new Set(), questions: new Set() }; taskActivity.set(d.sessionId, a); }
  const at = typeof msg.ts === 'number' ? msg.ts : (Date.parse(msg.ts) || Date.now());
  if (msg.name === 'did-turn-start') { a.running = true; a.startedAt = at; }
  else if (msg.name === 'did-turn-end') a.running = false;
  else if (msg.name === 'did-approval-start') a.approvals.add(d.requestId);
  else if (msg.name === 'did-approval-end') a.approvals.delete(d.requestId);
  else if (msg.name === 'did-user-input-start') a.questions.add(d.requestId);
  else if (msg.name === 'did-user-input-end') a.questions.delete(d.requestId);
}

/**
 * Where a waiting request is: { phase, since?, outcome? }. Phases: sending, sent (no more is
 * known), queued, working, approval, question (the AI waits for the user), ended (the turn
 * that handled it is over and nothing came back), withdrawn, manual (copied for pasting).
 */
async function requestProgress(sessionId, r) {
  if (r.status !== 'waiting') return null;
  if (r.delivery === 'manual') return { phase: 'manual' };
  let receipt = null;
  if (cindy.targets && typeof cindy.targets.get === 'function') {
    try { receipt = await cindy.targets.get({ requestKey: `office-kit:${r.requestId}` }); } catch { receipt = null; }
  }
  const sentAt = r.createdAt || 0;
  if (receipt && receipt.found) {
    if (receipt.status === 'cancelled') return { phase: 'withdrawn' };
    if (receipt.result) return { phase: 'ended', outcome: receipt.result.outcome || 'completed' };
    if (receipt.status === 'pending') return { phase: 'sending', since: sentAt };
  }
  const a = taskActivity.get(sessionId);
  if (a && a.approvals.size) return { phase: 'approval' };
  if (a && a.questions.size) return { phase: 'question' };
  if (r.seenAt) return { phase: 'working', since: r.seenAt, read: true };
  if (a && a.running === true) return a.startedAt >= sentAt ? { phase: 'working', since: a.startedAt } : { phase: 'queued', since: sentAt };
  if (a && a.running === false && receipt && receipt.found) return { phase: 'queued', since: sentAt };
  return { phase: 'sent', since: sentAt };
}

async function stateWithProgress(m, type = 'deck') {
  const state = await worker(`${type}/state`, { sessionId: m.session, docId: m.docId, access: m.access }, m.reqId);
  await Promise.all((state.requests || []).map(async (r) => {
    const progress = await requestProgress(m.session, r);
    if (progress) r.progress = progress;
  }));
  return state;
}

async function cancelRequest(m, type = 'deck') {
  const out = await worker(`${type}/request-mark`, { sessionId: m.session, docId: m.docId, requestId: m.requestId, cancel: true }, m.reqId);
  if (cindy.targets && typeof cindy.targets.cancel === 'function') {
    await cindy.targets.cancel({ requestKey: `office-kit:${m.requestId}` }).catch(() => {});
  }
  return out;
}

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
    const handler = Object.hasOwn(handlers, m.op) && handlers[m.op];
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

// The task sidebar (ui/task.html) reaches these operations over BroadcastChannel.
const PAGE_OPS = {
  state: (m) => worker('office/preview-state', { sessionId: m.session }, m.reqId),
  page: (m) => worker('office/preview-page', Object.assign({ sessionId: m.session, docId: m.docId, page: m.page },
    m.refresh === true ? { refresh: true } : {}), m.reqId),
  check: (m) => worker('office/preview-check', { sessionId: m.session, docId: m.docId }, m.reqId),
  forget: (m) => worker('office/preview-forget', { sessionId: m.session, docId: m.docId }, m.reqId),
};

// ------------------------------------------- Office page and slide card (MCP Apps pages)
// Both pages reach the plugin only through presentation_ui calls. Cindy adds the task's current
// session_context to every such call, so each operation knows which task it serves and whether
// that task may write files right now (plan mode or a read-only task may not).
//
// Navigation is retained so a newly mounted editor and an already open editor use the same target.
const navTargets = new Map(); // sessionId -> { seq, at, docId, slideId, requestId? }
let navSeq = 0;
function navigate(sessionId, target) {
  const navigation = { seq: ++navSeq, at: Date.now(), ...target };
  navTargets.set(sessionId, navigation);
  return navigation;
}
const NAV_FRESH_MS = 2 * 60 * 1000;
function documentWorker(method, m) {
  const fields = pick(m, ['docId', 'unitId', 'range', 'remember', 'baseVersion', 'edits',
    'instruction', 'targetId', 'requestId', 'action', 'delivery', 'offset']);
  return worker(`doc/${method}`, { ...fields, sessionId: m.session, access: m.access }, m.reqId);
}

async function openEditorTarget(m) {
  const all = await worker('office/preview-state', { sessionId: m.session }, m.reqId);
  const record = all.docs.find((doc) => doc.docId === m.docId);
  if (!record?.editable) throw new ToolError('PREVIEW_EXPIRED', t('requestFailed'));
  if (record.editor) {
    const unit = await documentWorker('unit', { ...m, remember: true });
    return { docId: m.docId, slideId: unit.id, editor: record.editor };
  }
  const { lastSlideId } = await worker('deck/locate', { docId: m.docId }, m.reqId);
  const slideId = m.slideId || lastSlideId;
  const slide = slideId && await worker('deck/slide', { sessionId: m.session, docId: m.docId, slideId, remember: true }, m.reqId);
  return { docId: m.docId, ...(slide ? { slideId: slide.slideId } : {}) };
}

function uiData(data) {
  return { mcp: true, result: { content: [{ type: 'text', text: JSON.stringify({ ok: true }) }], structuredContent: data } };
}

async function remotePptInbox() {
  requireSync();
  const status = await cindy.deviceSync({ op: 'status' });
  if (!status?.ok) syncResponse(status);
  if (status.online === false) throw syncError('SYNC_OFFLINE', '设备同步尚未连接，请确认两台电脑在线。', 'Device sync is offline. Make sure both computers are online.');
  const peers = (status.peers || []).filter((peer) => SYNC_DEVICE.test(peer.deviceId));
  const results = await Promise.allSettled(peers.map(async (peer) => {
    const shares = await requestSync(peer.deviceId, { protocol: SYNC_PROTOCOL, action: 'ppt-inbox' }, true);
    if (!Array.isArray(shares)) return [];
    return shares.filter((share) => SYNC_TICKET.test(share?.ticket || '') && typeof share.name === 'string' &&
      Number.isFinite(share.expiresAt) && share.expiresAt > Date.now()).map((share) => ({
      docId: share.ticket, name: share.name, path: `${share.name} · ${peer.deviceName || peer.deviceId.slice(0, 8)}`,
      editable: true, peer: peer.deviceId, expiresAt: share.expiresAt,
    }));
  }));
  if (results.length && results.every((entry) => entry.status === 'rejected')) {
    throw syncError('SYNC_INBOX_UNAVAILABLE', '无法读取对端共享。请确认两台电脑已安装支持远程 PPT 的 Office 插件，并启用设备同步。', 'Cannot read shares. Install Office with remote PowerPoint support and enable device sync on both computers.');
  }
  const docs = results.flatMap((entry) => entry.status === 'fulfilled' ? entry.value : []).sort((a, b) => b.expiresAt - a.expiresAt);
  return { docs, current: docs[0]?.docId ?? null };
}

MODEL_TOOLS.office_remote_ppt_ui = async function (_msg, args, ctx) {
  const { op, ticket, sourceDeviceId } = args;
  if (ctx?.sessionId) throw syncError('INVALID_SYNC_PACKET', '请在本机打开「Office · PPT」。', 'Open Office · PPT on your computer.');
  if (op === 'state') return uiData(await remotePptInbox());
  if (!SYNC_TICKET.test(ticket || '') || !SYNC_DEVICE.test(sourceDeviceId || '') || !Object.hasOwn(PPT_SYNC_METHODS, op)) {
    throw syncError('INVALID_SYNC_PACKET', '远程 PPT 侧栏参数无效。', 'Invalid remote PowerPoint sidebar request.');
  }
  const ask = (action, fields) => {
    const packet = { protocol: SYNC_PROTOCOL, action, share: ticket, ...fields };
    validateSyncPacket(packet);
    return requestSync(sourceDeviceId, packet, true);
  };
  const reply = await ask(op, pick(args, ['slideId', 'baseVersion', 'changes', 'page', 'undoId']));
  if (op === 'page') {
    const { imageId, chunk, next, ...meta } = reply.image;
    let data = '';
    let part = { chunk, next };
    for (;;) {
      if (typeof part.chunk !== 'string' || !part.chunk.length || part.chunk.length > PPT_CHUNK_SIZE ||
          data.length + part.chunk.length > PPT_IMAGE_LIMIT) throw syncError('INVALID_SYNC_PACKET', '幻灯片预览数据无效。', 'Invalid slide preview data.');
      data += part.chunk;
      if (part.next === null) break;
      if (part.next !== data.length || part.chunk.length !== PPT_CHUNK_SIZE) throw syncError('INVALID_SYNC_PACKET', '幻灯片预览数据无效。', 'Invalid slide preview data.');
      part = await ask('page-chunk', { imageId, offset: part.next });
    }
    reply.image = { ...meta, data };
  }
  return uiData(reply);
};

const UI_OPS = {
  // The card lists its own deck; the Office page lists the task's presentations, latest first.
  state: async (m) => {
    const all = await worker('office/preview-state', { sessionId: m.session }, m.reqId);
    const docs = (all.docs || []).filter((d) => (m.docId ? d.docId === m.docId : d.editable));
    return { docs, current: docs.length ? docs[0].docId : null };
  },
  page: PAGE_OPS.page,
  check: PAGE_OPS.check,
  // The task may enter or leave plan mode at any time: what the editor shows follows this call.
  'deck-state': async (m) => Object.assign(await stateWithProgress(m), { readOnly: m.access.readOnly !== false || m.access.local !== true }),
  'deck-slide': (m) => worker('deck/slide', { sessionId: m.session, docId: m.docId, slideId: m.slideId, remember: m.remember === true }, m.reqId),
  'deck-thumbs': (m) => worker('deck/thumbs', { sessionId: m.session, docId: m.docId, from: m.from, count: m.count }, m.reqId),
  'deck-proposal-preview': (m) => worker('deck/proposal-preview', { sessionId: m.session, docId: m.docId, requestId: m.requestId }, m.reqId),
  'deck-export': (m) => worker('deck/export', { sessionId: m.session, docId: m.docId, offset: m.offset }, m.reqId),
  'deck-ask': (m) => askAi(m),
  'deck-cancel': (m) => cancelRequest(m),
  // Writes: the worker refuses unless this very call says the task can write files now.
  'deck-save': (m) => worker('deck/save', { sessionId: m.session, docId: m.docId, slideId: m.slideId, baseVersion: m.baseVersion, changes: m.changes, access: m.access }, m.reqId),
  'deck-undo': (m) => worker('deck/undo', { sessionId: m.session, docId: m.docId, access: m.access }, m.reqId),
  'deck-resolve': (m) => worker('deck/resolve', { sessionId: m.session, docId: m.docId, requestId: m.requestId, action: m.action === 'discard' ? 'discard' : 'apply', access: m.access }, m.reqId),
  'doc-state': async (m) => Object.assign(await stateWithProgress(m, 'doc'), {
    readOnly: m.access.readOnly !== false || m.access.local !== true,
  }),
  'doc-unit': (m) => documentWorker('unit', m),
  'doc-save': (m) => documentWorker('save', m),
  'doc-undo': (m) => documentWorker('undo', m),
  'doc-ask': (m) => askDocument(m),
  'doc-cancel': (m) => cancelRequest(m, 'doc'),
  'doc-resolve': (m) => documentWorker('resolve', m),
  'doc-export': (m) => documentWorker('export', m),
  'open-sidebar': async (m) => ({ target: navigate(m.session, await openEditorTarget(m)) }),
  nav: (m) => {
    const target = navTargets.get(m.session);
    return target && Date.now() - target.at < NAV_FRESH_MS ? target : {};
  },
};
const UI_FIELDS = ['docId', 'slideId', 'remember', 'from', 'count', 'page', 'refresh', 'baseVersion', 'changes', 'instruction', 'selection', 'replaces', 'requestId', 'action', 'offset', 'unitId', 'range', 'edits', 'targetId'];
const UI_DOCLESS = new Set(['state', 'nav']);

servePage(channel, PAGE_OPS, true);

/**
 * App-only tool behind the Office page and the slide card. The task comes from Cindy's
 * session_context of this call, never from the page; without it nothing is read or written.
 */
MODEL_TOOLS.presentation_ui = async function (msg, args, ctx) {
  requireString(args, 'op');
  const handler = Object.hasOwn(UI_OPS, args.op) && UI_OPS[args.op];
  if (!handler) throw new ToolError('INVALID_ARGS', t('unknownRequest'));
  if (!ctx || !ctx.sessionId) throw new ToolError('NO_SESSION', t('noSession'));
  if (args.docId !== undefined || !UI_DOCLESS.has(args.op)) {
    if (typeof args.docId !== 'string' || !/^[0-9a-f]{32}$/.test(args.docId)) throw new ToolError('INVALID_ARGS', t('unknownRequest'));
  }
  const m = { session: ctx.sessionId, access: ctx, reqId: `call:${msg.callId}` };
  for (const key of UI_FIELDS) if (args[key] !== undefined) m[key] = args[key];
  const data = await handler(m);
  return uiData(data);
};

// The settings page only reads what is installed on this computer; nothing is downloaded.
const settingsChannel = new BroadcastChannel('office-kit-settings');
servePage(settingsChannel, {
  engines: (m) => worker('office/status', { refresh: m.refresh === true }, m.reqId),
}, false);

cindy.onHostMessage(async (msg) => {
  if (msg.type === 'device-sync-request') {
    await replyToSyncPacket(msg).catch(() => {}); // The sender receives the host timeout if delivery was lost.
    return;
  }
  if (msg.type === 'event' && TASK_EVENTS.has(msg.name)) { onTaskEvent(msg); return; }
  if (msg.type === 'event' && msg.name === 'node-notification') {
    if (msg.method === 'progress' && msg.params) {
      const target = progressTokens.get(msg.params.token);
      const message = String(msg.params.message || '').slice(0, 200);
      if (target && target.callId) cindy.send({ type: 'tool-progress', callId: target.callId, message });
      if (target && target.reqId && target.reqId.startsWith('call:')) cindy.send({ type: 'tool-progress', callId: target.reqId.slice(5), message });
      else if (target && target.reqId) toPage({ type: 'progress', reqId: target.reqId, message });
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
    if (msg.tool === 'presentation_ui' || msg.tool === 'office_remote_ppt_ui') {
      // Pages read isError; the code lets the editor react (e.g. VERSION_CONFLICT).
      const code = error instanceof ToolError ? error.code : 'OFFICE_ERROR';
      const message = (error && error.message) || t('failed');
      await send(msg, { ok: true, result: { isError: true, content: [{ type: 'text', text: message }], structuredContent: { code, message } } });
      return;
    }
    await send(msg, {
      ok: false,
      errorCode: error instanceof ToolError ? error.code : 'OFFICE_ERROR',
      message: (error && error.message) || t('failed'),
    });
  }
});
