'use strict';
// The presentation editor's deck and slides: opening a deck for a task, reading its slides and
// thumbnails, saving the user's own text edits, undo, and download.

const fsp = require('node:fs/promises');
const path = require('node:path');
const util = require('../util.cjs');
const { OfficeError } = util;
const engines = require('../engines.cjs');
const officecli = require('../officecli.cjs');
const pdf = require('../pdf.cjs');
const zip = require('../zip.cjs');
const pptx = require('../pptx.cjs');
const renderCopy = require('./render-copy.cjs');
const { housekeeping, stageRenderSource, tryOfficePdf } = require('../ops/shared.cjs');
const { withIndex, checkSession, sessionRecord, bindImageChunks, previewOfficeCliImage, warmAhead, MAX_DOCS_PER_SESSION } = require('../ops/preview.cjs');
const { dirs, resolveInput, resolvePicked, currentRecordedFile, withRecordedFile } = require('../paths.cjs');
const { t } = require('../i18n.cjs');
const {
  readState, writeState, undoFile, serial, recordFor, followReadOnly, updateRecord, loadDeck, editingDisplay, saveTarget,
  assertWritable, requestView, cleanChanges, writeSlide, writeCopy,
} = require('./store.cjs');

const THUMB_LONG_SIDE = 320;
const MAX_THUMBS_PER_REPLY = 24;
const EXPORT_CHUNK = 600 * 1024;

// ------------------------------------------------------------------------- opening

/** Register a deck for a task (AI tool presentation_open, or a proposal by path). */
async function openDeck(params) {
  await housekeeping();
  const sessionId = checkSession(params.sessionId);
  const ctx = params.ctx || {};
  // params.picked: the user chose the file in the editor's file list (never set by AI tools).
  const source = params.picked === true ? resolvePicked(params.input, ctx) : resolveInput(params.input, ctx);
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
    ...(source.picked ? { picked: true } : {}),
  };
  const record = { ...base, readOnly: ctx.readOnly !== false };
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
  // Start drawing the slides now (and Microsoft Office's export with them), before the sidebar asks.
  const shownPages = visible.filter((s) => s.page).length;
  warmAhead({ ...record, family: 'impress' }, Math.max(0, ((slide && slide.page) || 1) - 1), shownPages);
  const first = deck.info.slides[0] ? pptx.slideModel(deck.files, deck.info, deck.info.slides[0]) : null;
  let saveTo;
  if (params.includeSaveTarget) {
    try { saveTo = saveTarget(record); } catch { /* The optional name is advisory. */ }
  }
  return {
    docId, name: record.name, path: record.display, slideCount: deck.info.slides.length,
    hiddenCount: deck.info.slides.filter((s) => s.hidden).length,
    slideId: slide ? slide.slideId : null, slide: slide ? slide.number : null,
    title: first ? first.title : '', editing: editingDisplay(record), readOnly: record.readOnly,
    ...(saveTo ? { saveTo } : {}),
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
    docId: params.docId, name: record.name, path: record.display, editing: editingDisplay(record), saveTo: saveTarget(record), readOnly: record.readOnly === true,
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

/** Small images of the visible slides (Microsoft Office PDF when available, else OfficeCLI SVG). */
async function thumbnails(params, tick) {
  const record = await recordFor(params.sessionId, params.docId);
  const eng = await engines.detectEngines();
  const source = await stageRenderSource(currentRecordedFile(record), 'impress', record.display);
  const pdfDoc = await tryOfficePdf(eng, source, 'render', tick);
  const from = Math.max(1, Number.isInteger(params.from) ? params.from : 1);
  const count = Number.isInteger(params.count) && params.count > 0 ? Math.min(params.count, MAX_THUMBS_PER_REPLY) : MAX_THUMBS_PER_REPLY;

  if (pdfDoc.fallback) {
    const info = await officecli.documentInfo(await renderCopy.renderCopy(source.path), 'impress', { cwd: source.root, tick, source });
    const to = Math.min(info.pageCount, from + count - 1);
    const images = [];
    let budget = 800 * 1024;
    for (let page = from; page <= to; page++) {
      tick(t('tickThumbs', page, info.pageCount));
      const img = bindImageChunks(await previewOfficeCliImage(eng, source, page, null, info.version, tick, { chunked: params.chunked === true }), params);
      const cost = img.data ? img.data.length : 1024;
      if (cost > budget && images.length > 0) break;
      budget -= cost;
      images.push({ page, mimeType: img.mimeType, ...(img.data ? { data: img.data } : { chunks: img.chunks }) });
    }
    return { pageCount: info.pageCount, images, next: images.length && images[images.length - 1].page < info.pageCount ? images[images.length - 1].page + 1 : null };
  }

  const info = await pdf.inspect(pdfDoc.file);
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
      out = await util.shared(`${base}.jpg`, async () => (await pdf.renderPage(eng, info, pdfDoc.file, page, { dpi: 144, maxSide: THUMB_LONG_SIDE, format: 'jpeg', quality: 70, outFile: `${base}.jpg`, renderer: 'auto' })).file, tick);
    }
    const data = (await fsp.readFile(out)).toString('base64');
    if (data.length > budget) break;
    budget -= data.length;
    images.push({ page, data, mimeType: out.endsWith('.png') ? 'image/png' : 'image/jpeg' });
  }
  return { pageCount: info.pageCount, images, next: images.length && images[images.length - 1].page < info.pageCount ? images[images.length - 1].page + 1 : null };
}

// ------------------------------------------------------------------------- writing

/** Editor page: save the user's own edits of one slide. */
function saveSlide(params) {
  return serial(params.sessionId, params.docId, async (record) => {
    assertWritable(record, params.access);
    const deck = await loadDeck(record, true);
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
  return serial(params.sessionId, params.docId, async (record) => {
    assertWritable(record, params.access);
    const state = await readState(params.docId);
    const entry = [...state.history].reverse().find((h) => !h.undone);
    if (!entry) throw new OfficeError('NOTHING_TO_UNDO', t('nothingToUndo'));
    if (params.undoId !== undefined && params.undoId !== entry.id) {
      throw new OfficeError('VERSION_CONFLICT', t('undoConflict'), t('undoConflictHint'));
    }
    const deck = await loadDeck(record, true);
    const slide = deck.info.slides.find((s) => s.slideId === entry.slideId);
    if (!slide || slide.version !== entry.after) {
      throw new OfficeError('VERSION_CONFLICT', t('undoConflict'), t('undoConflictHint'));
    }
    let previous;
    try { previous = await fsp.readFile(undoFile(params.docId, entry.id)); } catch {
      throw new OfficeError('UNDO_UNAVAILABLE', t('undoUnavailable'));
    }
    const buffer = zip.build(deck.entries, new Map([[slide.part, previous]]));
    const patch = await writeCopy(record, deck, buffer, params.access);
    await updateRecord(params.docId, patch);
    entry.undone = true;
    if (entry.requestId && state.requests[entry.requestId]) state.requests[entry.requestId].status = 'undone';
    await writeState(params.docId, state);
    await util.removeQuietly(undoFile(params.docId, entry.id));
    return { slideId: slide.slideId, slideNumber: slide.number, version: pptx.versionOf(previous.toString('utf8')) };
  });
}

/** Logic page: the task a deck belongs to (for a click on its chat card). */
async function locate(params) {
  const record = await withIndex((index) => ({ dirty: false, value: sessionRecord(index, params.docId, checkSession(params.sessionId)) }));
  currentRecordedFile(record);
  if (params.touch) await updateRecord(params.docId, {});
  if (typeof params.readOnly === 'boolean') await followReadOnly(params.docId, { readOnly: params.readOnly });
  return { sessionId: record.sessionId, lastSlideId: record.lastSlideId };
}

// ---------------------------------------------------------------------------- export

/** Sidebar: the deck's current file in chunks, for a download. */
async function exportChunk(params) {
  const record = await recordFor(params.sessionId, params.docId);
  const verified = currentRecordedFile(record);
  const { path: file, stat } = verified;
  const offset = Math.max(0, Number.isInteger(params.offset) ? params.offset : 0);
  return withRecordedFile(verified, async (handle) => {
    const length = Math.min(EXPORT_CHUNK, Math.max(0, stat.size - offset));
    const buf = Buffer.alloc(length);
    const { bytesRead } = length ? await handle.read(buf, 0, length, offset) : { bytesRead: 0 };
    return {
      name: path.basename(file), path: path.relative(record.root, file), size: stat.size, offset,
      data: buf.subarray(0, bytesRead).toString('base64'),
      next: bytesRead && offset + bytesRead < stat.size ? offset + bytesRead : null, edited: file !== record.path,
    };
  });
}

module.exports = { openDeck, deckState, slideDetail, thumbnails, saveSlide, undo, locate, exportChunk };
