'use strict';
// The presentation editor behind the sidebar: a .pptx opened for editing in a task, its slides
// with stable ids and per-slide versions, the user's own text edits, the AI change requests
// pinned to one slide and version, the AI's proposals, and apply / discard / undo.
//
// Changes never touch the original file. The first saved change creates "<name>.edited.pptx"
// next to it (a new name if that is taken) and every later change goes there. A slide's version
// is a hash of its XML, so a proposal made for an older version of that slide is reported as a
// conflict instead of overwriting what the user did meanwhile.
//
// Everything is bound to the task (session) that opened the deck, like the previews.

const fs = require('node:fs');
const fsp = require('node:fs/promises');
const path = require('node:path');
const util = require('./util.cjs');
const { OfficeError } = util;
const engines = require('./engines.cjs');
const pdf = require('./pdf.cjs');
const zip = require('./zip.cjs');
const pptx = require('./pptx.cjs');
const ops = require('./ops.cjs');
const { dirs, resolveInput, realpath, isInside } = require('./paths.cjs');
const { t } = require('./i18n.cjs');

const { documentPdf, previewImage, withIndex, checkSession, sessionRecord, effectivePath, housekeeping, MAX_DOCS_PER_SESSION } = ops.internal;

const THUMB_LONG_SIDE = 320;
const MAX_THUMBS_PER_REPLY = 24;
const MAX_HISTORY = 30;
const MAX_REQUESTS = 60;
const MAX_INSTRUCTION = 4000;
const MAX_SELECTION = 2000;
const EXPORT_CHUNK = 600 * 1024;
const REQUEST_RE = /^[0-9a-f]{24}$/;

// ------------------------------------------------------------------------ storage

function stateDir() { return path.join(dirs().cache, 'decks'); }
function stateFile(docId) { return path.join(stateDir(), `${docId}.json`); }
function undoFile(docId, entryId) { return path.join(stateDir(), docId, `${entryId}.xml`); }

async function readState(docId) {
  try {
    const state = JSON.parse(await fsp.readFile(stateFile(docId), 'utf8'));
    if (state && typeof state === 'object') return { requests: {}, history: [], ...state };
  } catch { /* first use */ }
  return { requests: {}, history: [] };
}

async function writeState(docId, state) {
  const requests = Object.entries(state.requests || {}).sort((a, b) => b[1].createdAt - a[1].createdAt).slice(0, MAX_REQUESTS);
  state.requests = Object.fromEntries(requests);
  const dropped = (state.history || []).slice(0, Math.max(0, (state.history || []).length - MAX_HISTORY));
  state.history = (state.history || []).slice(-MAX_HISTORY);
  await fsp.mkdir(stateDir(), { recursive: true });
  const tmp = `${stateFile(docId)}.${util.randomId(4)}.tmp`;
  await fsp.writeFile(tmp, JSON.stringify(state));
  await fsp.rename(tmp, stateFile(docId));
  for (const entry of dropped) await util.removeQuietly(undoFile(docId, entry.id));
}

// One change at a time per deck: reads, version checks and writes never interleave.
const queues = new Map();
function serial(docId, fn) {
  const prev = queues.get(docId) || Promise.resolve();
  const next = prev.then(fn, fn);
  queues.set(docId, next.catch(() => {}));
  return next;
}

async function recordFor(sessionId, docId) {
  checkSession(sessionId);
  const record = await withIndex((index) => ({ dirty: false, value: sessionRecord(index, docId, sessionId) }));
  if (path.extname(record.path).toLowerCase() !== '.pptx') throw new OfficeError('UNSUPPORTED_FORMAT', t('deckOnlyPptx'));
  return record;
}

/**
 * Plan mode (read-only task) can change after a deck was opened: every call that carries the
 * task's current state (the AI's tools, the card) brings the deck's record up to date.
 */
async function followReadOnly(docId, ctx) {
  if (!ctx || typeof ctx.readOnly !== 'boolean') return;
  await withIndex((index) => {
    const r = index[docId];
    if (!r || (r.readOnly === true) === ctx.readOnly) return { dirty: false };
    index[docId] = { ...r, readOnly: ctx.readOnly };
  });
}

async function updateRecord(docId, patch) {
  await withIndex((index) => {
    if (!index[docId]) return { dirty: false };
    index[docId] = { ...index[docId], ...patch, lastUsed: Date.now() };
  });
}

/** Current package of a deck: { file, entries, files, info }. */
async function loadDeck(record) {
  const file = effectivePath(record);
  if (!util.isFile(file)) throw new OfficeError('NOT_FOUND', t('movedFile', record.name), t('movedFileHint'));
  const { entries, files } = await pptx.load(file);
  return { file, entries, files, info: pptx.deckInfo(files) };
}

function editingDisplay(record) {
  return record.editPath && util.isFile(record.editPath) ? record.editDisplay : null;
}

/** Where saved changes go: the existing edited copy, or a new free name next to the original. */
function copyTarget(record) {
  if (record.editPath && util.isFile(record.editPath)) return record.editPath;
  const dir = path.dirname(record.path);
  const stem = path.basename(record.path, path.extname(record.path));
  return util.firstFreePath(dir, `${stem}.edited`, '.pptx');
}

/**
 * Writes need the task's state as Cindy reported it with the very call that asked for the write
 * (session_context of the editor page's presentation_ui call), never a state remembered from when
 * the deck was opened. Plan mode or a read-only task refuses; so does a call without that state.
 */
function assertWritable(record, access) {
  if (!access || typeof access.readOnly !== 'boolean' || access.sessionId !== record.sessionId) {
    throw new OfficeError('PLAN_UNKNOWN', t('deckPlanUnknown'), t('deckPlanUnknownHint'));
  }
  if (access.readOnly) throw new OfficeError('READ_ONLY', t('deckReadOnly'), t('deckReadOnlyHint'));
  if (access.local !== true) throw new OfficeError('NOT_LOCAL', t('deckNotLocal'));
}

/** Write `buffer` as the deck's edited copy (atomically). Returns the record patch. */
async function writeCopy(record, buffer, access) {
  assertWritable(record, access);
  const target = copyTarget(record);
  const parent = realpath(path.dirname(target));
  if (!parent || !isInside(parent, record.root)) throw new OfficeError('PATH_NOT_ALLOWED', t('outsideWorkdir', target));
  const staging = path.join(path.dirname(target), `.${path.basename(target)}.${util.randomId(4)}.tmp`);
  await fsp.writeFile(staging, buffer);
  await fsp.stat(record.path).then((st) => fsp.chmod(staging, st.mode & 0o777)).catch(() => {});
  try { await fsp.rename(staging, target); } catch (error) { await util.removeQuietly(staging); throw error; }
  const stat = fs.statSync(target);
  return { editPath: target, editDisplay: path.relative(record.root, target), mtimeMs: stat.mtimeMs, size: stat.size };
}

// ------------------------------------------------------------------------- opening

/** Register a deck for a task (AI tool presentation_open, or a proposal by path). */
async function openDeck(params) {
  await housekeeping();
  const sessionId = checkSession(params.sessionId);
  const ctx = params.ctx || {};
  const source = resolveInput(params.input, ctx);
  if (path.extname(source.path).toLowerCase() !== '.pptx') {
    throw new OfficeError('UNSUPPORTED_FORMAT', t('deckOnlyPptx'), t('deckConvertHint'));
  }
  const found = await withIndex((index) => ({
    dirty: false,
    value: Object.entries(index).find(([, r]) => r.sessionId === sessionId && (r.path === source.path || r.editPath === source.path)),
  }));
  const docId = found ? found[0] : util.randomId(16);
  const base = found ? found[1] : {
    sessionId, path: source.path, root: source.root, display: source.display, name: path.basename(source.path), family: source.family, createdAt: Date.now(),
  };
  const record = { ...base, readOnly: ctx.readOnly === true };
  const deck = await loadDeck(record);
  const visible = deck.info.slides;
  let slideNumber = Number.isInteger(params.slide) ? Math.min(Math.max(1, params.slide), visible.length || 1) : null;
  if (!slideNumber && record.lastSlideId) {
    const last = visible.find((s) => s.slideId === record.lastSlideId);
    if (last) slideNumber = last.number;
  }
  slideNumber = slideNumber || 1;
  const slide = visible[slideNumber - 1];
  await withIndex((index) => {
    index[docId] = { ...(index[docId] || base), readOnly: record.readOnly, lastUsed: Date.now(), ...(slide ? { lastSlideId: slide.slideId, lastPage: slide.page || 1 } : {}) };
    const mine = Object.entries(index).filter(([, r]) => r.sessionId === sessionId).sort((a, b) => b[1].lastUsed - a[1].lastUsed);
    for (const [id] of mine.slice(MAX_DOCS_PER_SESSION)) delete index[id];
  });
  const first = deck.info.slides[0] ? pptx.slideModel(deck.files, deck.info, deck.info.slides[0]) : null;
  return {
    docId, name: record.name, path: record.display, slideCount: deck.info.slides.length,
    hiddenCount: deck.info.slides.filter((s) => s.hidden).length,
    slideId: slide ? slide.slideId : null, slide: slide ? slide.number : null,
    title: first ? first.title : '', editing: editingDisplay(record), readOnly: record.readOnly,
  };
}

// --------------------------------------------------------------------------- reading

function slideList(deck) {
  return deck.info.slides.map((s) => {
    let title = '';
    try { title = pptx.slideModel(deck.files, deck.info, s).title; } catch { /* unreadable slide */ }
    return { slideId: s.slideId, number: s.number, hidden: s.hidden, page: s.page, version: s.version, title };
  });
}

function requestView(r, deck) {
  const current = deck && deck.info.slides.find((s) => s.slideId === r.slideId);
  const view = {
    requestId: r.requestId, slideId: r.slideId, slideNumber: current ? current.number : r.slideNumber,
    instruction: r.instruction, selection: r.selection || null, status: r.status, createdAt: r.createdAt,
    baseVersion: r.baseVersion, delivery: r.delivery || null, ...(r.seenAt ? { seenAt: r.seenAt } : {}),
    ...(r.previous ? { previous: r.previous.map((p) => p.instruction) } : {}),
  };
  if (r.proposal) {
    view.proposal = r.proposal;
    view.conflict = !current || current.version !== r.baseVersion;
  }
  if (r.status === 'waiting' && current && current.version !== r.baseVersion) view.stale = true;
  return view;
}

/** Sidebar: the deck's slides, requests and undo state. */
async function deckState(params) {
  const record = await recordFor(params.sessionId, params.docId);
  const deck = await loadDeck(record);
  const state = await readState(params.docId);
  const requests = Object.values(state.requests)
    .filter((r) => ['waiting', 'proposed'].includes(r.status))
    .sort((a, b) => a.createdAt - b.createdAt)
    .map((r) => requestView(r, deck));
  // Recent closed requests, so an element's conversation can show what was asked and applied.
  const history = Object.values(state.requests)
    .filter((r) => !['waiting', 'proposed'].includes(r.status))
    .sort((a, b) => b.createdAt - a.createdAt).slice(0, 30).reverse()
    .map((r) => ({ requestId: r.requestId, slideId: r.slideId, instruction: r.instruction, selection: r.selection || null, status: r.status, createdAt: r.createdAt,
      ...(r.proposal ? { summary: r.proposal.summary, changed: r.proposal.changes.map((c) => c.shapeId) } : {}) }));
  const undo = [...state.history].reverse().find((h) => !h.undone);
  return {
    history,
    docId: params.docId, name: record.name, path: record.display, editing: editingDisplay(record), readOnly: record.readOnly === true,
    slides: slideList(deck), lastSlideId: record.lastSlideId || null, requests, size: { width: deck.info.width, height: deck.info.height },
    undo: undo ? { id: undo.id, slideId: undo.slideId, source: undo.source, at: undo.at } : null,
  };
}

/** Sidebar and AI: one slide's text model. */
async function slideDetail(params) {
  const record = await recordFor(params.sessionId, params.docId);
  const deck = await loadDeck(record);
  const slide = pptx.findSlide(deck.info, params.slideId);
  if (params.remember) await updateRecord(params.docId, { lastSlideId: slide.slideId, ...(slide.page ? { lastPage: slide.page } : {}) });
  return { ...pptx.slideModel(deck.files, deck.info, slide), count: deck.info.slides.length };
}

/** Small images of the visible slides, from the same PDF the preview uses. */
async function thumbnails(params, tick) {
  const record = await recordFor(params.sessionId, params.docId);
  const eng = await engines.detectEngines();
  const file = effectivePath(record);
  const pdfDoc = await documentPdf(eng, { path: file, family: 'impress', root: record.root, display: record.display }, 'render', tick);
  const info = await pdf.inspect(pdfDoc.file);
  const from = Math.max(1, Number.isInteger(params.from) ? params.from : 1);
  const count = Number.isInteger(params.count) && params.count > 0 ? Math.min(params.count, MAX_THUMBS_PER_REPLY) : MAX_THUMBS_PER_REPLY;
  const to = Math.min(info.pageCount, from + count - 1);
  const pagesDir = dirs().pages;
  await fsp.mkdir(pagesDir, { recursive: true });
  const images = [];
  let budget = 800 * 1024;
  for (let page = from; page <= to; page++) {
    const base = path.join(pagesDir, `${pdfDoc.key}-p${page}-${THUMB_LONG_SIDE}`);
    let out = [`${base}.jpg`, `${base}.png`].find(util.isFile);
    if (!out) {
      tick(t('tickThumbs', page, info.pageCount));
      const r = await pdf.renderPage(eng, info, pdfDoc.file, page, { dpi: 144, maxSide: THUMB_LONG_SIDE, format: 'jpeg', quality: 70, outFile: `${base}.jpg`, renderer: 'auto' });
      out = r.file;
    }
    const data = (await fsp.readFile(out)).toString('base64');
    if (data.length > budget) break;
    budget -= data.length;
    images.push({ page, data, mimeType: out.endsWith('.png') ? 'image/png' : 'image/jpeg' });
  }
  return { pageCount: info.pageCount, images, next: images.length && images[images.length - 1].page < info.pageCount ? images[images.length - 1].page + 1 : null };
}

// ------------------------------------------------------------------------- writing

function cleanChanges(changes, model) {
  if (!Array.isArray(changes) || !changes.length) throw new OfficeError('INVALID_ARGS', t('changesRequired'));
  if (changes.length > 100) throw new OfficeError('INVALID_ARGS', t('changesTooMany'));
  const seen = new Set();
  return changes.map((c) => {
    const shapeId = String(c && (c.shapeId !== undefined ? c.shapeId : c.shape_id));
    const shape = model.shapes.find((s) => s.id === shapeId);
    if (!shape) throw new OfficeError('SHAPE_NOT_FOUND', t('shapeNotFound', shapeId), t('shapeNotFoundHint'));
    if (!shape.editable) throw new OfficeError('SHAPE_NOT_EDITABLE', t(shape.reason === 'footer' ? 'shapeFooter' : 'shapeSpecial', shapeId));
    if (seen.has(shapeId)) throw new OfficeError('INVALID_ARGS', t('shapeTwice', shapeId));
    seen.add(shapeId);
    const paragraphs = c.paragraphs;
    if (!Array.isArray(paragraphs) || paragraphs.length > 200 || paragraphs.some((p) => typeof p !== 'string')) {
      throw new OfficeError('INVALID_ARGS', t('paragraphsInvalid', shapeId));
    }
    if (shape.fixedParagraphs && paragraphs.length !== shape.paragraphs.length) {
      throw new OfficeError('PARAGRAPHS_FIXED', t('paragraphsAnimated', shapeId));
    }
    return { shapeId, paragraphs: paragraphs.map((p) => p.replace(/\r\n?/g, '\n')) };
  });
}

/** Write changes to one slide; returns { version, entry }. Caller holds the deck's queue. */
async function writeSlide(record, deck, slide, changes, meta) {
  const before = deck.files.get(slide.part);
  const after = pptx.applyText(before, changes);
  if (after === before) return { version: slide.version, entry: null, unchanged: true };
  const buffer = zip.build(deck.entries, new Map([[slide.part, Buffer.from(after, 'utf8')]]));
  const patch = await writeCopy(record, buffer, meta.access);
  await updateRecord(meta.docId, patch);
  Object.assign(record, patch);
  const entry = {
    id: util.randomId(8), slideId: slide.slideId, part: slide.part, before: slide.version, after: pptx.versionOf(after),
    source: meta.source, requestId: meta.requestId || null, at: Date.now(), undone: false,
  };
  await fsp.mkdir(path.dirname(undoFile(meta.docId, entry.id)), { recursive: true });
  await fsp.writeFile(undoFile(meta.docId, entry.id), before);
  return { version: entry.after, entry };
}

/** Editor page: save the user's own edits of one slide. */
function saveSlide(params) {
  return serial(params.docId, async () => {
    const record = await recordFor(params.sessionId, params.docId);
    assertWritable(record, params.access);
    const deck = await loadDeck(record);
    const slide = pptx.findSlide(deck.info, params.slideId);
    if (params.baseVersion && params.baseVersion !== slide.version) {
      throw new OfficeError('VERSION_CONFLICT', t('slideChangedSinceOpen', slide.number), t('slideChangedHint'));
    }
    const model = pptx.slideModel(deck.files, deck.info, slide);
    const changes = cleanChanges(params.changes, model);
    const { version, entry } = await writeSlide(record, deck, slide, changes, { docId: params.docId, source: 'manual', access: params.access });
    if (entry) {
      const state = await readState(params.docId);
      state.history.push(entry);
      await writeState(params.docId, state);
    }
    return { slideId: slide.slideId, version, editing: editingDisplay(record) };
  });
}

/** Editor page: undo the latest change still in effect. */
function undo(params) {
  return serial(params.docId, async () => {
    const record = await recordFor(params.sessionId, params.docId);
    assertWritable(record, params.access);
    const state = await readState(params.docId);
    const entry = [...state.history].reverse().find((h) => !h.undone);
    if (!entry) throw new OfficeError('NOTHING_TO_UNDO', t('nothingToUndo'));
    if (params.undoId !== undefined && params.undoId !== entry.id) {
      throw new OfficeError('VERSION_CONFLICT', t('undoConflict'), t('undoConflictHint'));
    }
    const deck = await loadDeck(record);
    const slide = deck.info.slides.find((s) => s.slideId === entry.slideId);
    if (!slide || slide.version !== entry.after) {
      throw new OfficeError('VERSION_CONFLICT', t('undoConflict'), t('undoConflictHint'));
    }
    let previous;
    try { previous = await fsp.readFile(undoFile(params.docId, entry.id)); } catch {
      throw new OfficeError('UNDO_UNAVAILABLE', t('undoUnavailable'));
    }
    const buffer = zip.build(deck.entries, new Map([[slide.part, previous]]));
    const patch = await writeCopy(record, buffer, params.access);
    await updateRecord(params.docId, patch);
    entry.undone = true;
    if (entry.requestId && state.requests[entry.requestId]) state.requests[entry.requestId].status = 'undone';
    await writeState(params.docId, state);
    await util.removeQuietly(undoFile(params.docId, entry.id));
    return { slideId: slide.slideId, slideNumber: slide.number, version: pptx.versionOf(previous.toString('utf8')) };
  });
}

// ------------------------------------------------------------------------ AI requests

function cleanSelection(selection, model) {
  if (!selection || typeof selection !== 'object') return null;
  const shapeId = selection.shapeId !== undefined ? String(selection.shapeId) : null;
  const shape = shapeId ? model.shapes.find((s) => s.id === shapeId) : null;
  const text = typeof selection.text === 'string' ? selection.text.slice(0, MAX_SELECTION) : '';
  if (!shape && !text) return null;
  return { shapeId: shape ? shape.id : null, shapeName: shape ? shape.name : null, text: text || null };
}

/** Sidebar: pin an AI change request to one slide and its current version. */
function createRequest(params) {
  return serial(params.docId, async () => {
    const record = await recordFor(params.sessionId, params.docId);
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
  return serial(params.docId, async () => {
    await recordFor(params.sessionId, params.docId);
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
  return serial(docId, async () => {
    const record = await recordFor(sessionId, docId);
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
      copyPath: record.editPath && util.isFile(record.editPath) ? record.editDisplay : path.relative(record.root, copyTarget(record)),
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
    const pdfDoc = await documentPdf(eng, { path: file, family: 'impress', root: scratch, display: 'proposal.pptx' }, 'render', tick);
    const info = await pdf.inspect(pdfDoc.file);
    if (!slide.page || slide.page > info.pageCount) throw new OfficeError('RENDER_FAILED', t('noPages'));
    const image = await previewImage(eng, pdfDoc, info, slide.page, tick);
    return { requestId: request.requestId, slideId: slide.slideId, image };
  } finally {
    await util.removeQuietly(scratch);
  }
}

/** Sidebar: apply or discard a proposal. Applying checks that the slide is still the version the AI saw. */
function resolveProposal(params) {
  return serial(params.docId, async () => {
    const record = await recordFor(params.sessionId, params.docId);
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
    const deck = await loadDeck(record);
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
      await serial(docId, async () => {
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

/** Logic page: the task a deck belongs to (for a click on its chat card). */
async function locate(params) {
  const record = await withIndex((index) => ({ dirty: false, value: index[params.docId] || null }));
  if (!record) throw new OfficeError('PREVIEW_EXPIRED', t('previewExpired'), t('previewExpiredHint'));
  if (params.touch) await updateRecord(params.docId, {});
  if (typeof params.readOnly === 'boolean') await followReadOnly(params.docId, { readOnly: params.readOnly });
  return { sessionId: record.sessionId, lastSlideId: record.lastSlideId };
}

// ---------------------------------------------------------------------------- export

/** Sidebar: the deck's current file in chunks, for a download. */
async function exportChunk(params) {
  const record = await recordFor(params.sessionId, params.docId);
  const file = effectivePath(record);
  const stat = await fsp.stat(file);
  const offset = Math.max(0, Number.isInteger(params.offset) ? params.offset : 0);
  const handle = await fsp.open(file, 'r');
  try {
    const length = Math.min(EXPORT_CHUNK, Math.max(0, stat.size - offset));
    const buf = Buffer.alloc(length);
    if (length) await handle.read(buf, 0, length, offset);
    return {
      name: path.basename(file), path: path.relative(record.root, file), size: stat.size, offset, data: buf.toString('base64'),
      next: offset + length < stat.size ? offset + length : null, edited: file !== record.path,
    };
  } finally {
    await handle.close();
  }
}

module.exports = {
  openDeck, deckState, slideDetail, thumbnails, saveSlide, undo, createRequest, markRequest, propose,
  proposalPreview, resolveProposal, exportChunk, readSlide, locate,
};
