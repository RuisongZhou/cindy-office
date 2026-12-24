'use strict';
// The presentation editor's AI change requests: a request pinned to one slide and its version,
// the AI's proposal for it, a preview of the proposal, and apply / discard.

const fsp = require('node:fs/promises');
const path = require('node:path');
const util = require('../util.cjs');
const { OfficeError } = util;
const engines = require('../engines.cjs');
const officecli = require('../officecli.cjs');
const pdf = require('../pdf.cjs');
const zip = require('../zip.cjs');
const pptx = require('../pptx.cjs');
const { tryOfficePdf } = require('../ops/shared.cjs');
const { withIndex, checkSession, bindImageChunks, previewImage, previewOfficeCliImage } = require('../ops/preview.cjs');
const { dirs } = require('../paths.cjs');
const { t } = require('../i18n.cjs');
const {
  readState, writeState, serial, recordFor, followReadOnly, loadDeck, editingDisplay, copyTarget,
  assertWritable, requestView, cleanChanges, writeSlide,
} = require('./store.cjs');
const { openDeck } = require('./slides.cjs');

const MAX_INSTRUCTION = 4000;
const MAX_SELECTION = 2000;
const REQUEST_RE = /^[0-9a-f]{24}$/;

// ------------------------------------------------------------------------ AI requests

function cleanSelection(selection, model) {
  if (!selection || typeof selection !== 'object') return null;
  const shapeId = selection.shapeId !== undefined ? String(selection.shapeId) : null;
  const shape = shapeId ? model.shapes.find((s) => s.id === shapeId) : null;
  if (shapeId && !shape) throw new OfficeError('INVALID_ARGS', t('shapeNotFound', shapeId));
  const text = typeof selection.text === 'string' ? selection.text.slice(0, MAX_SELECTION) : '';
  if (!shape && !text) return null;
  return { shapeId: shape ? shape.id : null, shapeName: shape ? shape.name : null, text: text || null };
}

/** Sidebar: pin an AI change request to one slide and its current version. */
function createRequest(params) {
  return serial(params.sessionId, params.docId, async (record) => {
    const instruction = typeof params.instruction === 'string' ? params.instruction.trim() : '';
    if (!instruction) throw new OfficeError('INVALID_ARGS', t('instructionRequired'));
    if (instruction.length > MAX_INSTRUCTION) throw new OfficeError('INVALID_ARGS', t('instructionTooLong', MAX_INSTRUCTION));
    const deck = await loadDeck(record);
    const slide = pptx.findSlide(deck.info, params.slideId);
    if (params.baseVersion && params.baseVersion !== slide.version) {
      throw new OfficeError('VERSION_CONFLICT', t('slideChangedSinceOpen', slide.number), t('slideChangedHint'));
    }
    const model = pptx.slideModel(deck.files, deck.info, slide);
    const state = await readState(params.docId);
    // A follow-up replaces the request it continues and carries the conversation so far:
    // the earlier instructions and what the AI proposed last.
    const replaced = params.replaces ? state.requests[params.replaces] : null;
    if (replaced && ['waiting', 'proposed'].includes(replaced.status)) replaced.status = 'superseded';
    let previous = [];
    if (replaced && replaced.slideId === slide.slideId) {
      previous = [...(replaced.previous || []), {
        instruction: replaced.instruction,
        ...(replaced.proposal ? { proposal: replaced.proposal.changes.map((c) => ({ shapeId: c.shapeId, after: c.after })).slice(0, 20) } : {}),
      }].slice(-6);
    }
    const request = {
      ...(previous.length ? { previous } : {}),
      requestId: util.randomId(12), slideId: slide.slideId, slideNumber: slide.number, baseVersion: slide.version,
      instruction, selection: cleanSelection(params.selection, model), status: 'waiting', createdAt: Date.now(),
      base: model.shapes.map((s) => ({ id: s.id, paragraphs: s.paragraphs.map((p) => p.text) })),
    };
    state.requests[request.requestId] = request;
    await writeState(params.docId, state);
    return { request: requestView(request, deck), previous, slide: model, deck: { name: record.name, path: record.display, editing: editingDisplay(record), docId: params.docId } };
  });
}

/** Sidebar: note how the request reached the conversation (or that it was cancelled). */
function markRequest(params) {
  return serial(params.sessionId, params.docId, async () => {
    const state = await readState(params.docId);
    const request = state.requests[params.requestId];
    if (!request) throw new OfficeError('REQUEST_NOT_FOUND', t('requestNotFound'));
    if (params.delivery) request.delivery = String(params.delivery).slice(0, 20);
    if (params.cancel && ['waiting', 'proposed'].includes(request.status)) request.status = 'cancelled';
    await writeState(params.docId, state);
    return { requestId: request.requestId, status: request.status };
  });
}

/** Find the request a proposal answers, across this task's decks. */
async function findRequest(sessionId, requestId) {
  if (typeof requestId !== 'string' || !REQUEST_RE.test(requestId)) throw new OfficeError('REQUEST_NOT_FOUND', t('requestNotFound'), t('requestNotFoundHint'));
  const docs = await withIndex((index) => ({ dirty: false, value: Object.entries(index).filter(([, r]) => r.sessionId === sessionId) }));
  for (const [docId] of docs) {
    const state = await readState(docId);
    if (state.requests[requestId]) return docId;
  }
  throw new OfficeError('REQUEST_NOT_FOUND', t('requestNotFound'), t('requestNotFoundHint'));
}

/**
 * AI tool: a proposed text change for one slide. With request_id it answers a sidebar request
 * (pinned slide and version); otherwise input + slide pin the slide as it is now.
 */
async function propose(params) {
  const sessionId = checkSession(params.sessionId);
  let docId;
  let requestId = params.requestId;
  if (requestId) {
    docId = await findRequest(sessionId, requestId);
    await followReadOnly(docId, params.ctx);
  } else {
    if (!Number.isInteger(params.slide) || params.slide < 1) throw new OfficeError('INVALID_ARGS', t('slideOrRequest'));
    docId = (await openDeck({ sessionId, input: params.input, ctx: params.ctx, slide: params.slide })).docId;
  }
  return serial(sessionId, docId, async (record) => {
    const deck = await loadDeck(record);
    const state = await readState(docId);
    let request;
    if (requestId) {
      request = state.requests[requestId];
      if (['applied', 'undone'].includes(request.status)) throw new OfficeError('REQUEST_CLOSED', t('requestApplied'), t('requestClosedHint'));
      if (['discarded', 'cancelled', 'superseded'].includes(request.status)) throw new OfficeError('REQUEST_CLOSED', t('requestClosed'), t('requestClosedHint'));
    } else {
      const slide = deck.info.slides[params.slide - 1];
      if (!slide) throw new OfficeError('SLIDE_NOT_FOUND', t('slideNumberMissing', params.slide, deck.info.slides.length));
      const model = pptx.slideModel(deck.files, deck.info, slide);
      request = {
        requestId: util.randomId(12), slideId: slide.slideId, slideNumber: slide.number, baseVersion: slide.version,
        instruction: '', selection: null, status: 'waiting', createdAt: Date.now(), fromChat: true,
        base: model.shapes.map((s) => ({ id: s.id, paragraphs: s.paragraphs.map((p) => p.text) })),
      };
      state.requests[request.requestId] = request;
      requestId = request.requestId;
    }
    // Validate against the slide as it was when the request was made.
    const live = deck.info.slides.find((s) => s.slideId === request.slideId);
    const liveShapes = live ? pptx.slideModel(deck.files, deck.info, live).shapes : [];
    const baseModel = {
      shapes: (request.base || []).map((b) => {
        const liveShape = liveShapes.find((s) => s.id === b.id);
        return {
          id: b.id, name: liveShape ? liveShape.name : '', editable: liveShape ? liveShape.editable : true, reason: liveShape && liveShape.reason,
          fixedParagraphs: liveShape && liveShape.fixedParagraphs, paragraphs: b.paragraphs.map((text) => ({ text })),
        };
      }),
    };
    const changes = cleanChanges(params.changes, baseModel);
    const selected = request.selection?.shapeId;
    if (selected && changes.some(c => c.shapeId !== selected)) throw new OfficeError('INVALID_ARGS', t('shapeNotFound', selected));
    const effective = changes.filter((c) => {
      const before = baseModel.shapes.find((s) => s.id === c.shapeId).paragraphs.map((p) => p.text);
      return before.length !== c.paragraphs.length || before.some((p, i) => p !== c.paragraphs[i]);
    });
    if (!effective.length) throw new OfficeError('NO_CHANGE', t('proposalNoChange'));
    const summary = typeof params.summary === 'string' ? params.summary.trim().slice(0, 600) : '';
    request.proposal = {
      summary, at: Date.now(),
      changes: effective.map((c) => ({
        shapeId: c.shapeId,
        name: (baseModel.shapes.find((s) => s.id === c.shapeId) || {}).name || '',
        before: baseModel.shapes.find((s) => s.id === c.shapeId).paragraphs.map((p) => p.text),
        after: c.paragraphs,
      })),
    };
    request.status = 'proposed';
    await writeState(docId, state);
    const view = requestView(request, deck);
    return {
      docId, request: view, name: record.name, path: record.display,
      copyPath: editingDisplay(record) || path.relative(record.root, copyTarget(record)),
    };
  });
}

/** Sidebar: how the slide would look with the proposal applied (rendered from a scratch copy). */
async function proposalPreview(params, tick) {
  const record = await recordFor(params.sessionId, params.docId);
  const state = await readState(params.docId);
  const request = state.requests[params.requestId];
  if (!request || !request.proposal) throw new OfficeError('REQUEST_NOT_FOUND', t('requestNotFound'));
  const deck = await loadDeck(record);
  const slide = pptx.findSlide(deck.info, request.slideId);
  if (slide.hidden) throw new OfficeError('SLIDE_HIDDEN', t('slideHiddenPreview'));
  const after = pptx.applyText(deck.files.get(slide.part), request.proposal.changes.map((c) => ({ shapeId: c.shapeId, paragraphs: c.after })));
  const scratch = await util.makeTempDir(path.join(dirs().temp, 'work'), 'proposal-');
  try {
    const file = path.join(scratch, 'proposal.pptx');
    await fsp.writeFile(file, zip.build(deck.entries, new Map([[slide.part, Buffer.from(after, 'utf8')]])));
    const eng = await engines.detectEngines();
    const source = { path: file, family: 'impress', root: scratch, display: 'proposal.pptx' };
    const pdfDoc = await tryOfficePdf(eng, source, 'render', tick);
    let image;
    if (pdfDoc.fallback) {
      const info = await officecli.documentInfo(file, 'impress', { cwd: scratch, tick, source });
      if (!slide.page || slide.page > info.pageCount) throw new OfficeError('RENDER_FAILED', t('noPages'));
      image = await previewOfficeCliImage(eng, source, slide.page, null, info.version, tick, { chunked: params.chunked === true });
    } else {
      const info = await pdf.inspect(pdfDoc.file);
      if (!slide.page || slide.page > info.pageCount) throw new OfficeError('RENDER_FAILED', t('noPages'));
      image = await previewImage(eng, pdfDoc, info, slide.page, tick, 'impress', { chunked: params.chunked === true });
    }
    return { requestId: request.requestId, slideId: slide.slideId, image: bindImageChunks(image, params) };
  } finally {
    await util.removeQuietly(scratch);
  }
}

/** Sidebar: apply or discard a proposal. Applying checks that the slide is still the version the AI saw. */
function resolveProposal(params) {
  return serial(params.sessionId, params.docId, async (record) => {
    const state = await readState(params.docId);
    const request = state.requests[params.requestId];
    if (!request) throw new OfficeError('REQUEST_NOT_FOUND', t('requestNotFound'));
    if (params.action === 'discard') {
      if (['waiting', 'proposed'].includes(request.status)) request.status = 'discarded';
      await writeState(params.docId, state);
      return { requestId: request.requestId, status: request.status };
    }
    if (request.status !== 'proposed' || !request.proposal) throw new OfficeError('REQUEST_CLOSED', t('requestClosed'));
    assertWritable(record, params.access);
    const deck = await loadDeck(record, true);
    const slide = pptx.findSlide(deck.info, request.slideId);
    if (slide.version !== request.baseVersion) {
      throw new OfficeError('VERSION_CONFLICT', t('proposalConflict', slide.number), t('proposalConflictHint'));
    }
    const changes = request.proposal.changes.map((c) => ({ shapeId: c.shapeId, paragraphs: c.after }));
    const { version, entry } = await writeSlide(record, deck, slide, changes, { docId: params.docId, source: 'ai', requestId: request.requestId, access: params.access });
    request.status = 'applied';
    request.appliedAt = Date.now();
    if (entry) state.history.push(entry);
    await writeState(params.docId, state);
    return { requestId: request.requestId, status: 'applied', slideId: slide.slideId, version, editing: editingDisplay(record) };
  });
}

/** AI tool: the text boxes of one slide, by request_id or by input + slide number. */
async function readSlide(params) {
  const sessionId = checkSession(params.sessionId);
  let docId;
  let slideId;
  let request = null;
  if (params.requestId) {
    docId = await findRequest(sessionId, params.requestId);
    await followReadOnly(docId, params.ctx);
    request = (await readState(docId)).requests[params.requestId];
    slideId = request.slideId;
    // The AI has picked the request up: the editor can say so while it works.
    if (request.status === 'waiting' && !request.seenAt) {
      await serial(sessionId, docId, async () => {
        const state = await readState(docId);
        const r = state.requests[params.requestId];
        if (r && r.status === 'waiting' && !r.seenAt) { r.seenAt = Date.now(); await writeState(docId, state); }
      });
    }
  } else {
    if (!Number.isInteger(params.slide) || params.slide < 1) throw new OfficeError('INVALID_ARGS', t('slideOrRequest'));
    const opened = await openDeck({ sessionId, input: params.input, ctx: params.ctx, slide: params.slide });
    docId = opened.docId;
    if (params.slide > opened.slideCount) throw new OfficeError('SLIDE_NOT_FOUND', t('slideNumberMissing', params.slide, opened.slideCount));
    slideId = opened.slideId;
  }
  const record = await recordFor(sessionId, docId);
  const deck = await loadDeck(record);
  const slide = pptx.findSlide(deck.info, slideId);
  const model = pptx.slideModel(deck.files, deck.info, slide);
  return {
    docId, name: record.name, path: record.display, editing: editingDisplay(record), slideCount: deck.info.slides.length,
    slide: model,
    ...(request ? { request: {
      requestId: request.requestId, status: request.status, baseVersion: request.baseVersion, instruction: request.instruction,
      ...(request.selection ? { selection: request.selection } : {}),
      // a follow-up on the same text: the earlier instructions and the AI's last proposal
      ...(request.previous && request.previous.length ? { previous: request.previous } : {}),
    } } : {}),
  };
}

module.exports = { createRequest, markRequest, propose, proposalPreview, resolveProposal, readSlide };
