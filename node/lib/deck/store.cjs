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
//
// This module keeps each deck's saved state (requests, undo history) and writes the edited copy.

const fs = require('node:fs');
const fsp = require('node:fs/promises');
const path = require('node:path');
const util = require('../util.cjs');
const { OfficeError } = util;
const copies = require('../partner-copy.cjs');
const zip = require('../zip.cjs');
const pptx = require('../pptx.cjs');
const { withIndex, checkSession, sessionRecord } = require('../ops/preview.cjs');
const { dirs, realpath, isInside, verifyRecordedFile, verifyEditedTarget, currentRecordedFile, withRecordedFile, sameFile } = require('../paths.cjs');
const { t } = require('../i18n.cjs');

const MAX_HISTORY = 30;
const MAX_REQUESTS = 60;
const LINK_UNSUPPORTED = new Set(['EPERM', 'ENOTSUP', 'EOPNOTSUPP', 'EXDEV', 'EMLINK']);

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

// Serialize mutations of the same source deck, including records in different tasks.
const queues = new Map();
async function serial(sessionId, docId, fn) {
  const first = await recordFor(sessionId, docId);
  const key = verifyRecordedFile(first).path;
  const run = async () => {
    const current = await recordFor(sessionId, docId);
    if (verifyRecordedFile(current).path !== key) throw new OfficeError('PATH_NOT_ALLOWED', t('recordPathChanged', current.name));
    return fn(current);
  };
  const next = (queues.get(key) || Promise.resolve()).then(run, run);
  queues.set(key, next);
  return next.finally(() => { if (queues.get(key) === next) queues.delete(key); });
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
async function loadDeck(record, forWrite = false) {
  const verified = currentRecordedFile(record);
  const original = forWrite && (verified.path === record.path ? verified : verifyRecordedFile(record));
  const { entries, files } = await withRecordedFile(verified, (handle) => pptx.load(handle));
  return { file: verified.path, stat: verified.stat, original, entries, files, info: pptx.deckInfo(files) };
}

function editingDisplay(record) {
  return record.editPath && currentRecordedFile(record).path === record.editPath ? record.editDisplay : null;
}

/** Where saves go, for the sidebar: { name, path } of the edited copy (to be) written. */
function saveTarget(record) {
  const target = copyTarget(record);
  return { name: path.basename(target), path: record.partner ? record.editDisplay : path.join(path.dirname(record.display), path.basename(target)), exists: util.isFile(target) };
}

/** Where saved changes go: the existing edited copy, or a new free name next to the original. */
function copyTarget(record) {
  if (record.editPath && currentRecordedFile(record).path === record.editPath) return record.editPath;
  return newCopyTarget(record);
}

function newCopyTarget(record) {
  const dir = path.dirname(record.path);
  const stem = path.basename(record.path, path.extname(record.path));
  return util.firstFreePath(dir, `${stem}.edited`, path.extname(record.path));
}

/**
 * Writes need the task's state as Cindy reported it with the very call that asked for the write
 * (session_context of the editor page's presentation_ui call), never a state remembered from when
 * the deck was opened. Plan mode or a read-only task refuses; so does a call without that state.
 */
function assertWritable(record, access) {
  if (copies.privateAccess(record, access)) return;
  if (!access || typeof access.readOnly !== 'boolean' || access.sessionId !== record.sessionId) {
    throw new OfficeError('PLAN_UNKNOWN', t('deckPlanUnknown'), t('deckPlanUnknownHint'));
  }
  if (access.readOnly !== false) throw new OfficeError('READ_ONLY', t('deckReadOnly'), t('deckReadOnlyHint'));
  if (access.local !== true || (!record.picked && realpath(access.workdir) !== record.root)) {
    throw new OfficeError('NOT_LOCAL', t('deckNotLocal'));
  }
}

/** Publish the deck's edited copy. Returns the record patch. */
async function writeCopy(record, deck, buffer, access) {
  assertWritable(record, access);
  const dest = await copies.plan(record, access, copyTarget(record), deck);
  const dir = path.dirname(dest.target);
  const assertUnchanged = () => {
    const root = realpath(record.root);
    const parent = realpath(path.dirname(record.path));
    if (dest.partner) copies.checkBase(record, dest.partner);
    if (!root || parent !== path.dirname(record.path) || !isInside(parent, root)) {
      throw new OfficeError('PATH_NOT_ALLOWED', t('recordPathChanged', record.name));
    }
    const original = verifyRecordedFile(record);
    const live = currentRecordedFile(record);
    if (!sameFile(original.stat, deck.original.stat) || live.path !== deck.file || !sameFile(live.stat, deck.stat)) {
      throw new OfficeError('VERSION_CONFLICT', t('deckFileChanged'));
    }
  };
  assertUnchanged();
  const staging = path.join(dir, `.${record.name}.${util.randomId(6)}.tmp`);
  const replacing = deck.file === dest.target;
  let target = dest.target;
  const output = { ...record, partner: dest.partner };
  try {
    await fsp.writeFile(staging, buffer, { flag: 'wx', mode: dest.partner ? 0o600 : deck.original.stat.mode & 0o777 });
    if (replacing) {
      assertUnchanged();
      await fsp.rename(staging, target);
    } else {
      for (let attempt = 0; ; attempt++) {
        assertUnchanged();
        verifyEditedTarget(output, target);
        try {
          try { await fsp.link(staging, target); }
          catch (error) {
            if (!LINK_UNSUPPORTED.has(error.code)) throw error;
            assertUnchanged();
            await fsp.copyFile(staging, target, fs.constants.COPYFILE_EXCL);
          }
          break;
        }
        catch (error) {
          if (error instanceof OfficeError) throw error;
          if (error.code !== 'EEXIST') throw new OfficeError('SAVE_COPY_UNAVAILABLE', t('saveCopyUnavailable'));
          if (dest.partner || attempt >= 15) throw new OfficeError('OUTPUT_EXISTS', t('editedCopyBusy'));
          target = newCopyTarget(record);
        }
      }
    }
    const { stat } = verifyRecordedFile(output, target);
    return { partner: dest.partner, editPath: target, editDisplay: copies.display(output, target), mtimeMs: stat.mtimeMs, size: stat.size };
  } finally { await util.removeQuietly(staging); }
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
    let style;
    if (c.style !== undefined) {
      if (!c.style || typeof c.style !== 'object' || Array.isArray(c.style)) {
        throw new OfficeError('INVALID_ARGS', t('paragraphsInvalid', shapeId));
      }
      const next = {};
      for (const flag of ['b', 'i', 'u']) {
        if (c.style[flag] !== undefined) {
          if (typeof c.style[flag] !== 'boolean') throw new OfficeError('INVALID_ARGS', t('paragraphsInvalid', shapeId));
          next[flag] = c.style[flag];
        }
      }
      if (c.style.sz !== undefined) {
        if (typeof c.style.sz !== 'number' || !Number.isFinite(c.style.sz) || c.style.sz < 5 || c.style.sz > 144) {
          throw new OfficeError('INVALID_ARGS', t('paragraphsInvalid', shapeId));
        }
        next.sz = Math.round(c.style.sz * 2) / 2;
      }
      if (c.style.f !== undefined) {
        if (typeof c.style.f !== 'string' || !c.style.f.trim() || c.style.f.length > 120 || /[\u0000-\u001f]/u.test(c.style.f)) {
          throw new OfficeError('INVALID_ARGS', t('paragraphsInvalid', shapeId));
        }
        next.f = c.style.f.trim();
      }
      if (Object.keys(next).length) style = next;
    }
    return { shapeId, paragraphs: paragraphs.map((p) => p.replace(/\r\n?/g, '\n')), ...(style ? { style } : {}) };
  });
}

/** Write changes to one slide; returns { version, entry }. Caller holds the deck's queue. */
async function writeSlide(record, deck, slide, changes, meta) {
  const before = deck.files.get(slide.part);
  const after = pptx.applyText(before, changes);
  if (after === before) return { version: slide.version, entry: null, unchanged: true };
  const buffer = zip.build(deck.entries, new Map([[slide.part, Buffer.from(after, 'utf8')]]));
  const patch = await writeCopy(record, deck, buffer, meta.access);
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

function publish(params) {
  return serial(params.sessionId, params.docId, record => copies.publish(record, params.access, patch => updateRecord(params.docId, patch)));
}
module.exports = { publish,
  readState, writeState, undoFile, serial, recordFor, followReadOnly, updateRecord, loadDeck, editingDisplay,
  copyTarget, saveTarget, assertWritable, writeCopy, requestView, cleanChanges, writeSlide,
};
