// The plugin tools that read, render, convert and edit files: document_* tools backed by
// LibreOffice / Microsoft Office and by OfficeCLI. Part of main.js (see core.js).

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

MODEL_TOOLS.document_inspect = async function (msg, args, ctx) {
  requireString(args, 'input');
  for (const [name, type] of [['view', 'string'], ['path', 'string'], ['selector', 'string'], ['range', 'string'],
    ['depth', 'integer'], ['start', 'integer'], ['end', 'integer'], ['maxLines', 'integer']]) optional(args, name, type);
  const out = await callWorker(msg, 'office/inspect', Object.assign(pick(args, ['input', 'view', 'path', 'depth', 'selector', 'start', 'end', 'maxLines', 'range']), { ctx }));
  return { result: out.result };
};

/** The first slide number an edit names (/slide[3]/shape[1] → 3), so the button opens there. */
function editedSlide(operations) {
  for (const op of operations || []) {
    for (const key of ['path', 'parent', 'to']) {
      const match = /^\/slide\[(\d{1,4})\]/.exec(String((op && op[key]) || ''));
      if (match) return Number(match[1]);
    }
  }
  return undefined;
}

MODEL_TOOLS.document_edit = async function (msg, args, ctx) {
  requireString(args, 'input');
  optional(args, 'operations', 'array');
  optional(args, 'create', 'boolean');
  optional(args, 'output', 'string');
  optional(args, 'overwrite', 'boolean');
  if (!Array.isArray(args.operations) || !args.operations.length) throw new ToolError('INVALID_ARGS', t('operationsNonEmpty'));
  const out = await callWorker(msg, 'office/edit', Object.assign(pick(args, ['input', 'operations', 'create', 'output', 'overwrite']), { ctx }));
  void offerEditedFile(ctx, out.result && out.result.file, editedSlide(args.operations));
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
  void offerEditedFile(ctx, out.result && out.result.output);
  return { result: out.result };
};

MODEL_TOOLS.document_reference = async function (msg, args) {
  requireString(args, 'format');
  optional(args, 'command', 'string');
  optional(args, 'element', 'string');
  const out = await callWorker(msg, 'office/reference', pick(args, ['format', 'command', 'element']));
  return { result: out.result };
};
