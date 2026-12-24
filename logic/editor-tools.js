// The AI's tools for the sidebar editors: open a deck or a Word / Excel file, read a slide or
// section, and propose an edit the user reviews in the sidebar. Part of main.js (see core.js).

// ------------------------------------------------------------ presentation editor

async function taskSession(ctx) {
  return localSource(ctx);
}

async function syncOpenedCopy(ctx, doc, ppt) {
  if (!doc.managed || ctx.readOnly !== false) return;
  const result = await worker('office/publish-copy', { sessionId: ctx.sessionId, docId: doc.docId, access: ctx, ppt });
  if (result.published) { doc.editing = result.editing; delete doc.managed; }
}

MODEL_TOOLS.presentation_open = async function (msg, args, ctx) {
  requireString(args, 'input');
  optional(args, 'slide', 'integer');
  const sessionId = await taskSession(ctx);
  const out = await callWorker(msg, 'deck/open', { input: args.input, slide: args.slide, ctx, sessionId });
  const d = out.result;
  await syncOpenedCopy(ctx, d, true);
  navigate(sessionId, { docId: d.docId, slideId: d.slideId });
  const forModel = {
    ...await offerDocument(ctx, args.delivery_device, d, 'ppt'), input: d.path, slideCount: d.slideCount, ...(d.hiddenCount ? { hiddenSlides: d.hiddenCount } : {}),
    ...(d.editing ? { editedCopy: d.editing } : {}), note: t('openNote'),
  };
  // The editor card (ui/editor.html) reads the deck from _meta; the AI sees content only.
  return {
    result: {
      content: [{ type: 'text', text: JSON.stringify(forModel) }],
      structuredContent: forModel,
      _meta: { officeDeck: { ...(args.slide ? { slideId: d.slideId } : {}), docId: d.docId, name: d.name, path: d.path, slideCount: d.slideCount, title: d.title, editing: d.editing } },
    },
  };
};

MODEL_TOOLS.presentation_read_slide = async function (msg, args, ctx) {
  const remote = await partnerTool(ctx, args, true, false);
  if (remote) return remote;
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
  const remote = await partnerTool(ctx, args, true, true);
  if (remote) return remote;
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
  await syncOpenedCopy(ctx, document, false);
  navigate(sessionId, { docId: document.docId, slideId: document.unitId, editor: document.kind });
  const forModel = {
    ...await offerDocument(ctx, args.delivery_device, document, document.kind), input: document.path, kind: document.kind, unitId: document.unitId, units: document.units,
    ...(document.editing ? { editedCopy: document.editing } : {}),
    note: t('documentOpenNote'),
  };
  return { result: {
    content: [{ type: 'text', text: JSON.stringify(forModel) }],
    structuredContent: forModel,
    _meta: { officeDocument: { ...document, requestedUnitId: args.unit_id || null } },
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
  const remote = await partnerTool(ctx, args, false, false);
  if (remote) return remote;
  return callWorker(msg, 'doc/read', await documentToolParams(args, ctx));
};

MODEL_TOOLS.document_propose_edit = async function (msg, args, ctx) {
  const remote = await partnerTool(ctx, args, false, true);
  if (remote) return remote;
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
