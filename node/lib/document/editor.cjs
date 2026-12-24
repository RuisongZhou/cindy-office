'use strict';
// The Word (.docx) and Excel (.xlsx) editor behind the sidebar: units (paragraph runs or sheet
// ranges) with a package version, the user's edits, AI requests and proposals, undo and download.
// Changes go to "<name>.edited.<ext>" next to the original, which is never changed.

const fs = require('node:fs');
const fsp = require('node:fs/promises');
const path = require('node:path');
const crypto = require('node:crypto');
const copies = require('../partner-copy.cjs');
const zip = require('../zip.cjs');
const content = require('./content.cjs');
const util = require('../util.cjs');
const { lang, t } = require('../i18n.cjs');
const { dirs, realpath, resolveInput, resolvePicked, verifyRecordedFile, verifyEditedTarget, currentRecordedFile,
  statRecordedPath, withRecordedFile, EXPORT_CHUNK, exportRecordedChunk } = require('../paths.cjs');
const { housekeeping } = require('../ops/shared.cjs');
const { withIndex, checkSession, sessionRecord, OPENED } = require('../ops/preview.cjs');

const kinds = { '.docx': 'word', '.xlsx': 'excel' };
const queues = new Map();
const hash = (bytes) => crypto.createHash('sha256').update(bytes).digest('hex');
const kindOf = (file) => kinds[path.extname(file).toLowerCase()];
const active = (r) => ['waiting', 'proposed'].includes(r.status);
const MAX_HISTORY = 5;
const MAX_REQUESTS = 20;
const MAX_EDITS_TEXT = 30000;
// The page view shows and saves a whole Word document at once.
const MAX_SAVE_TEXT = 200000;
const MAX_SAVE_EDITS = 2000;
const empty = () => ({ history: [], requests: {} });
let recent = null;

function fail(code, key, ...args) { throw new util.OfficeError(code, t(key, ...args)); }
function conflict() { fail('VERSION_CONFLICT', 'editorVersionConflict'); }
function serialize(key, run) {
  const previous = queues.get(key) || Promise.resolve();
  const next = previous.then(run, run);
  queues.set(key, next);
  return next.finally(() => { if (queues.get(key) === next) queues.delete(key); });
}

function stateFolder(id) { return path.join(dirs().cache, 'document-editor', id); }
function undoFile(id, entry) { return path.join(stateFolder(id), `${entry.id}.undo`); }
async function getState(id) {
  try { return JSON.parse(await fsp.readFile(path.join(stateFolder(id), 'state.json'), 'utf8')); }
  catch (e) { if (e.code === 'ENOENT') return empty(); throw e; }
}
async function putState(id, state) {
  const folder = stateFolder(id);
  await fsp.mkdir(folder, { recursive: true, mode: 0o700 });
  const temp = path.join(folder, `.${util.randomId(6)}.tmp`);
  try {
    await fsp.writeFile(temp, JSON.stringify(state), { mode: 0o600 });
    await fsp.rename(temp, path.join(folder, 'state.json'));
  } finally { await util.removeQuietly(temp); }
}

function patchRecord(docId, patch) {
  return withIndex((index) => {
    if (!index[docId]) fail('PREVIEW_EXPIRED', 'previewExpired');
    Object.assign(index[docId], patch);
  });
}

// A pending save records the package checksum before publishing its file. If the host
// stopped after publishing, the next read can finish recording the same operation.
async function reconcile(record, id, state) {
  const pending = state.pending;
  if (!pending) return state;
  const { target, version, next, partner } = pending;
  const dest = { ...record, partner };
  verifyEditedTarget(dest, target);
  const published = statRecordedPath(target, record.name) && verifyRecordedFile(dest, target);
  if (published && await withRecordedFile(published, util.sha256Handle) === version) {
    const { stat } = published;
    const patch = { partner, editPath: target, editDisplay: copies.display(dest, target), mtimeMs: stat.mtimeMs, size: stat.size };
    await patchRecord(id, patch);
    Object.assign(record, patch);
    await putState(id, next);
    const keep = new Set(next.history.map((entry) => entry.id));
    for (const entry of state.history) if (!keep.has(entry.id)) await util.removeQuietly(undoFile(id, entry));
    return next;
  }
  delete state.pending;
  await putState(id, state);
  if (pending.snapshot) await util.removeQuietly(undoFile(id, pending.snapshot));
  return state;
}

async function load(record, fresh = false) {
  const verified = currentRecordedFile(record);
  const { path: file, stat } = verified;
  const key = JSON.stringify([lang(), file, stat.dev, stat.ino, stat.size, stat.mtimeMs, stat.ctimeMs]);
  return withRecordedFile(verified, async (handle) => {
    if (!fresh && recent?.key === key) return recent.package;
    const bytes = await handle.readFile();
    const packageData = { file, stat, bytes, version: hash(bytes), model: content.open(zip.parse(bytes), kindOf(record.path)) };
    recent = { key, package: packageData };
    return packageData;
  });
}

async function access(params, run) {
  const record = await withIndex((index) => ({ dirty: false, value: sessionRecord(index, params.docId, params.sessionId) }));
  if (!record.editor || kindOf(record.path) !== record.editor) fail('UNSUPPORTED_FORMAT', 'editorFormat');
  return serialize(record.path, async () => {
    const current = await withIndex((index) => ({ dirty: false, value: sessionRecord(index, params.docId, params.sessionId) }));
    currentRecordedFile(current);
    if (params.access && !copies.privateAccess(current, params.access)) requireTaskFolder(current, params.access);
    const state = await reconcile(current, params.docId, await getState(params.docId));
    return run(current, state);
  });
}

function assertWritable(record, access) {
  if (copies.privateAccess(record, access)) return;
  if (!access || typeof access.readOnly !== 'boolean' || access.sessionId !== record.sessionId) fail('PLAN_UNKNOWN', 'deckPlanUnknown');
  if (access.readOnly !== false) fail('READ_ONLY', 'deckReadOnly');
  requireTaskFolder(record, access);
}

// options.view: the sidebar's page view, which may span several sections; options.look adds its formatting.
function getUnit(packageData, id, range, options) {
  return { ...packageData.model.read(id, range, options), version: packageData.version };
}
const viewOptions = (params) => ({ view: params.view === true, look: params.look === true });

function requireTaskFolder(record, ctx) {
  if (ctx?.local !== true) fail('NOT_LOCAL', 'deckNotLocal');
  // A file the user chose outside the working folder belongs to the task that opened it.
  if (record.picked) {
    if (ctx.sessionId && ctx.sessionId !== record.sessionId) fail('NOT_LOCAL', 'deckNotLocal');
    return;
  }
  if (realpath(ctx.workdir || '') !== record.root) fail('NOT_LOCAL', 'deckNotLocal');
}

function copyTarget(record, file) {
  const ext = path.extname(record.path);
  return file.file === record.editPath ? file.file
    : util.firstFreePath(path.dirname(record.path), path.basename(record.path, ext) + '.edited', ext);
}

async function open(params) {
  await housekeeping();
  const sessionId = checkSession(params.sessionId);
  // params.picked: the user chose the file in the editor's file list (never set by AI tools).
  const source = params.picked === true ? resolvePicked(params.input, params.ctx, params.anywhere === true) : resolveInput(params.input, params.ctx);
  const editor = kindOf(source.path);
  if (!editor) fail('UNSUPPORTED_FORMAT', 'editorFormat');
  return serialize(source.path, async () => {
    const existing = await withIndex((index) => ({
      dirty: false, value: Object.entries(index).find(([, r]) => r.sessionId === sessionId && (r.path === source.path || r.editPath === source.path)),
    }));
    let docId = existing?.[0] || util.randomId(16);
    const record = existing?.[1] || {
      sessionId, name: path.basename(source.path), display: source.display, root: source.root,
      path: source.path, family: source.family, createdAt: Date.now(), editor,
      ...(source.picked ? { picked: true } : {}),
    };
    const file = await load(record);
    const previous = file.model.units.some((unit) => unit.id === record.lastUnitId) ? record.lastUnitId : null;
    const unitId = params.unitId || previous || file.model.units[0].id;
    if (!file.model.units.some((unit) => unit.id === unitId)) fail('INVALID_ARGS', 'editorUnknownUnit');
    await withIndex((index) => {
      if (!existing) docId = Object.keys(index).find(id => index[id].sessionId === sessionId && index[id].path === source.path) || docId;
      index[docId] = { ...(index[docId] || record), ...(params.opened === true ? OPENED : {}), editor, lastUnitId: unitId, lastSectionId: params.unitId || record.lastSectionId || unitId, lastUsed: Date.now(), mtimeMs: file.stat.mtimeMs, size: file.stat.size };
    });
    let saveTo;
    if (params.includeSaveTarget) {
      try { saveTo = { name: path.basename(copyTarget(record, file)) }; } catch { /* The optional name is advisory. */ }
    }
    return { docId, name: record.name, path: record.display, kind: editor, unitId, units: file.model.units, editing: record.editDisplay || null, ...(record.partner ? { managed: true } : {}),
      ...(saveTo ? { saveTo } : {}) };
  });
}

function viewRequest(r, version) {
  const { base, ...view } = r;
  return { ...view, conflict: r.baseVersion !== version };
}

function state(params) {
  return access(params, async (record, saved) => {
    const file = await load(record);
    const activeRequests = Object.values(saved.requests).filter(active);
    const requests = [];
    let budget = 130000;
    // Keep the newest pending suggestions with their complete diff in the polling response.
    for (const request of activeRequests.reverse()) {
      const view = viewRequest(request, file.version);
      const size = JSON.stringify(view).length;
      if (budget - size < 0) break;
      budget -= size;
      requests.unshift(view);
    }
    const latest = saved.history.at(-1);
    const view = params.view === true;
    let lastUnitId = record.lastUnitId;
    try { if (view && lastUnitId) lastUnitId = file.model.viewOf(lastUnitId); } catch { lastUnitId = null; }
    // Where saves go: the edited copy being shown, or the name the first save will take.
    const target = copyTarget(record, file);
    return {
      docId: params.docId, name: record.name, path: record.display, kind: record.editor,
      editing: file.file === record.editPath ? record.editDisplay : null,
      saveTo: { name: path.basename(target), path: record.partner ? record.editDisplay : path.join(path.dirname(record.display), path.basename(target)), exists: file.file === record.editPath },
      lastUnitId, ...(view ? { version: file.version, lastSectionId: record.lastSectionId || record.lastUnitId } : {}), units: view ? file.model.views : file.model.units, ...(view ? { sections: file.model.units } : {}),
      requests, undo: latest ? { id: latest.id, unitId: latest.unitId } : null,
    };
  });
}

function unit(params) {
  return access(params, async (record) => {
    const file = await load(record);
    const model = getUnit(file, params.unitId || record.lastUnitId, params.range, viewOptions(params));
    if (params.remember) await patchRecord(params.docId, {
      lastUnitId: model.id, lastSectionId: params.unitId || model.id, lastUsed: Date.now(), mtimeMs: file.stat.mtimeMs, size: file.stat.size,
    });
    return model;
  });
}

function cleanRuns(rawRuns, expectedValue, itemId) {
  if (!Array.isArray(rawRuns) || !rawRuns.length || rawRuns.length > 200) fail('INVALID_ARGS', 'editorInvalidEdit', itemId);
  const out = [];
  let joined = '';
  for (const r of rawRuns) {
    if (!r || typeof r !== 'object' || typeof r.text !== 'string') fail('INVALID_ARGS', 'editorInvalidEdit', itemId);
    const text = r.text.replace(/\r\n?/g, '\n');
    if (/[\u0000-\u0008\u000b\u000c\u000e-\u001f\ufffe\uffff\n\t]/u.test(text) || /[\ud800-\udfff]/u.test(text)) {
      fail('INVALID_ARGS', 'editorWordPlainText');
    }
    const clean = { text };
    for (const flag of ['b', 'i', 'u', 's']) {
      if (r[flag] !== undefined) {
        if (typeof r[flag] !== 'boolean') fail('INVALID_ARGS', 'editorInvalidEdit', itemId);
        clean[flag] = r[flag];
      }
    }
    if (r.sz !== undefined) {
      if (typeof r.sz !== 'number' || !Number.isFinite(r.sz) || r.sz < 5 || r.sz > 144) fail('INVALID_ARGS', 'editorInvalidEdit', itemId);
      clean.sz = Math.round(r.sz * 2) / 2;
    }
    if (r.f !== undefined) {
      if (typeof r.f !== 'string' || !r.f.trim() || r.f.length > 120 || /[\u0000-\u001f]/u.test(r.f)) fail('INVALID_ARGS', 'editorInvalidEdit', itemId);
      clean.f = r.f.trim();
    }
    if (r.c !== undefined) {
      if (typeof r.c !== 'string' || !/^#[0-9a-f]{6}$/i.test(r.c)) fail('INVALID_ARGS', 'editorInvalidEdit', itemId);
      clean.c = r.c.toUpperCase();
    }
    joined += text;
    out.push(clean);
  }
  if (joined !== expectedValue) fail('INVALID_ARGS', 'editorInvalidEdit', itemId);
  return out;
}

function cleanCellStyle(raw, itemId) {
  if (!raw || typeof raw !== 'object' || Array.isArray(raw)) fail('INVALID_ARGS', 'editorInvalidEdit', itemId);
  const out = {};
  for (const flag of ['b', 'i', 'u']) {
    if (raw[flag] !== undefined) {
      if (typeof raw[flag] !== 'boolean') fail('INVALID_ARGS', 'editorInvalidEdit', itemId);
      out[flag] = raw[flag];
    }
  }
  if (raw.sz !== undefined) {
    if (typeof raw.sz !== 'number' || !Number.isFinite(raw.sz) || raw.sz < 5 || raw.sz > 144) fail('INVALID_ARGS', 'editorInvalidEdit', itemId);
    out.sz = Math.round(raw.sz * 2) / 2;
  }
  if (raw.f !== undefined) {
    if (typeof raw.f !== 'string' || !raw.f.trim() || raw.f.length > 120 || /[\u0000-\u001f]/u.test(raw.f)) fail('INVALID_ARGS', 'editorInvalidEdit', itemId);
    out.f = raw.f.trim();
  }
  if (raw.ha !== undefined) {
    if (!['left', 'center', 'right'].includes(raw.ha)) fail('INVALID_ARGS', 'editorInvalidEdit', itemId);
    out.ha = raw.ha;
  }
  return Object.keys(out).length ? out : undefined;
}

function changesFor(edits, model, maxEdits = 360, maxText = MAX_EDITS_TEXT) {
  if (!Array.isArray(edits) || !edits.length || edits.length > maxEdits) fail('INVALID_ARGS', 'editorEdits');
  const input = new Map(model.items.map((item) => [item.id, item]));
  const seen = new Set();
  let bytes = 0;
  const changes = [];
  for (const edit of edits) {
    const item = input.get(edit?.id);
    const value = typeof edit?.value === 'string' ? edit.value.replace(/\r\n?/g, '\n') : null;
    if (!item?.editable || value === null || value.length > content.MAX_VALUE || seen.has(edit.id)) fail('INVALID_ARGS', 'editorInvalidEdit', edit?.id || '');
    if (/[\u0000-\u0008\u000b\u000c\u000e-\u001f\ufffe\uffff]/u.test(value) || /[\ud800-\udfff]/u.test(value)) fail('INVALID_ARGS', 'editorInvalidEdit', edit.id);
    if (model.kind === 'word' && /[\n\t]/.test(value)) fail('INVALID_ARGS', 'editorWordPlainText');
    if (model.kind === 'excel' && value.startsWith('=')) {
      if (/^=\s*$/.test(value)) fail('INVALID_ARGS', 'editorEmptyFormula');
      if (value.length > content.MAX_FORMULA + 1) fail('INVALID_ARGS', 'editorFormulaLength');
    }
    const runs = edit.runs !== undefined ? (model.kind === 'word' ? cleanRuns(edit.runs, value, edit.id) : fail('INVALID_ARGS', 'editorInvalidEdit', edit.id)) : undefined;
    const style = edit.style !== undefined ? (model.kind === 'excel' ? cleanCellStyle(edit.style, edit.id) : fail('INVALID_ARGS', 'editorInvalidEdit', edit.id)) : undefined;
    seen.add(edit.id);
    if (item.value !== value || runs || style) {
      bytes += Buffer.byteLength(item.value) + Buffer.byteLength(value);
      if (bytes > maxText) fail('INVALID_ARGS', 'editorEdits');
      changes.push({ id: edit.id, before: item.value, after: value, ...(runs ? { runs } : {}), ...(style ? { style } : {}) });
    }
  }
  return changes;
}

async function commit(record, params, old, next, file, bytes, snapshot) {
  const { target, partner } = await copies.plan(record, params.access, copyTarget(record, file), file);
  const dir = path.dirname(target);
  const replacing = file.file === target;
  verifyRecordedFile(record);
  verifyEditedTarget({ ...record, partner }, target);
  const version = hash(bytes);
  const temporary = path.join(dir, `.${path.basename(target)}.${util.randomId(6)}.tmp`);
  try {
    await fsp.writeFile(temporary, bytes, { flag: 'wx', mode: partner ? 0o600 : file.stat.mode & 0o777 });
    if (snapshot) {
      await fsp.mkdir(stateFolder(params.docId), { recursive: true, mode: 0o700 });
      await fsp.writeFile(undoFile(params.docId, snapshot), file.bytes, { flag: 'wx', mode: 0o600 });
    }
    await putState(params.docId, { ...old, pending: { target, partner, version, next, snapshot } });
    verifyRecordedFile(record);
    if (await withRecordedFile(verifyRecordedFile(record, file.file), util.sha256Handle) !== file.version) conflict();
    if (partner) copies.checkBase(record, partner);
    if (replacing) await fsp.rename(temporary, target);
    else await fsp.link(temporary, target);
    const finalized = await reconcile(record, params.docId, await getState(params.docId));
    if (JSON.stringify(finalized) !== JSON.stringify(next)) conflict();
    return { version, editing: record.editDisplay, undo: next.history.at(-1)?.id };
  } finally { await util.removeQuietly(temporary); }
}

function addHistory(saved, entry) {
  return { ...saved, history: [...saved.history, entry].slice(-MAX_HISTORY) };
}

function write(record, params, old, next, file, model, changes, requestId) {
  if (!changes.length) return { version: file.version, editing: record.editDisplay || null };
  // `keep` marks a format-only edit: the cell's content stays exactly as it is in the file.
  const bytes = file.model.write(model.id, model.range, changes.map(({ id, before, after, runs, style }) => ({
    id, value: after, ...(runs ? { runs } : {}), ...(style ? { style } : {}), ...(style && before === after ? { keep: true } : {}),
  })), { view: params.view === true });
  const entry = { id: util.randomId(10), unitId: model.id, range: model.range, version: hash(bytes), requestId };
  return commit(record, params, old, addHistory(next, entry), file, bytes, entry);
}

function save(params) {
  return access(params, async (record, saved) => {
    assertWritable(record, params.access);
    const file = await load(record, true);
    if (file.version !== params.baseVersion) conflict();
    const whole = params.view === true && record.editor === 'word';
    const model = getUnit(file, params.unitId, params.range, { view: params.view === true, whole });
    const changes = whole ? changesFor(params.edits, model, MAX_SAVE_EDITS, MAX_SAVE_TEXT) : changesFor(params.edits, model);
    // Undo goes back to the section the first change is in.
    if (whole && changes.length) model.id = file.model.sectionOf(changes[0].id);
    return write(record, params, saved, saved, file, model, changes);
  });
}

function undo(params) {
  return access(params, async (record, saved) => {
    assertWritable(record, params.access);
    const entry = saved.history.at(-1);
    if (!entry) fail('NOTHING_TO_UNDO', 'nothingToUndo');
    // The remote sidebar names the change it shows, so it never undoes a newer one.
    if (params.undoId !== undefined && params.undoId !== entry.id) conflict();
    const file = await load(record, true);
    if (file.version !== entry.version || file.file !== record.editPath) conflict();
    const bytes = await fsp.readFile(undoFile(params.docId, entry));
    const requests = { ...saved.requests };
    if (requests[entry.requestId]) requests[entry.requestId] = { ...requests[entry.requestId], status: 'undone' };
    const next = { requests, history: saved.history.slice(0, -1) };
    return { ...(await commit(record, params, saved, next, file, bytes)), unitId: entry.unitId, range: entry.range };
  });
}

function createRequest(params) {
  return access(params, async (record, saved) => {
    const file = await load(record);
    if (file.version !== params.baseVersion) conflict();
    const model = getUnit(file, params.unitId, params.range);
    const instruction = typeof params.instruction === 'string' ? params.instruction.trim() : '';
    if (!instruction || instruction.length > 4000) fail('INVALID_ARGS', 'editorInstruction');
    if (params.targetId && !model.items.some((item) => item.id === params.targetId && item.editable)) fail('INVALID_ARGS', 'editorInvalidEdit', params.targetId);
    const request = {
      requestId: util.randomId(12), unitId: model.id, range: model.range, baseVersion: file.version,
      status: 'waiting', instruction, targetId: params.targetId || null, createdAt: Date.now(), base: model,
    };
    rememberRequest(saved, request);
    await putState(params.docId, saved);
    return { request: viewRequest(request, file.version), name: record.name, label: model.label, kind: record.editor };
  });
}

function rememberRequest(saved, request) {
  const entries = Object.values(saved.requests);
  if (entries.filter(active).length >= MAX_REQUESTS) fail('INVALID_ARGS', 'editorTooManyRequests');
  const keep = [...entries.filter(active), ...entries.filter((r) => !active(r)).slice(-MAX_REQUESTS)];
  saved.requests = Object.fromEntries([...keep, request].map((r) => [r.requestId, r]));
}

function findRequest(saved, id) {
  if (!/^[0-9a-f]{24}$/.test(id || '') || !Object.hasOwn(saved.requests, id)) fail('REQUEST_NOT_FOUND', 'requestNotFound');
  return saved.requests[id];
}

async function locateRequest(sessionId, requestId) {
  checkSession(sessionId);
  if (!/^[0-9a-f]{24}$/.test(requestId || '')) fail('REQUEST_NOT_FOUND', 'requestNotFound');
  const ids = await withIndex((index) => ({
    dirty: false, value: Object.keys(index).filter((id) => index[id].sessionId === sessionId && index[id].editor),
  }));
  for (const id of ids) {
    if (Object.hasOwn((await getState(id)).requests, requestId)) return id;
  }
  fail('REQUEST_NOT_FOUND', 'requestNotFound');
}

function markRequest(params) {
  return access(params, async (_record, saved) => {
    const request = findRequest(saved, params.requestId);
    if (params.delivery) request.delivery = params.delivery;
    if (params.cancel && active(request)) request.status = 'cancelled';
    await putState(params.docId, saved);
    return { requestId: request.requestId, status: request.status };
  });
}

async function modelParams(params) {
  if (params.requestId) return { ...params, docId: await locateRequest(params.sessionId, params.requestId) };
  return { ...params, docId: (await open(params)).docId };
}

async function read(params) {
  const resolved = await modelParams(params);
  return access(resolved, async (record, saved) => {
    requireTaskFolder(record, params.ctx);
    const file = await load(record);
    const request = resolved.requestId ? findRequest(saved, resolved.requestId) : null;
    if (request?.status === 'waiting' && !request.seenAt) {
      request.seenAt = Date.now();
      await putState(resolved.docId, saved);
    }
    return {
      input: record.display, editedCopy: record.editDisplay || null,
      unit: request ? request.base : getUnit(file, resolved.unitId || record.lastUnitId, resolved.range),
      ...(request ? { request: viewRequest(request, file.version) } : {}),
    };
  });
}

async function propose(params) {
  const resolved = await modelParams(params);
  return access(resolved, async (record, saved) => {
    requireTaskFolder(record, params.ctx);
    const file = await load(record);
    let request;
    if (resolved.requestId) {
      request = findRequest(saved, resolved.requestId);
      if (!active(request)) fail('REQUEST_CLOSED', 'requestClosed');
    } else {
      if (file.version !== params.baseVersion) conflict();
      const base = getUnit(file, resolved.unitId || record.lastUnitId, resolved.range);
      request = { requestId: util.randomId(12), unitId: base.id, range: base.range, baseVersion: base.version, status: 'waiting', instruction: '', createdAt: Date.now(), base };
      rememberRequest(saved, request);
    }
    if (file.version !== request.baseVersion) conflict();
    const changes = changesFor(params.edits, request.base);
    if (request.targetId && changes.some(c => c.id !== request.targetId)) fail('INVALID_ARGS', 'editorInvalidEdit', request.targetId);
    if (!changes.length) fail('NO_CHANGE', 'proposalNoChange');
    request.status = 'proposed';
    request.proposal = { summary: (params.summary || '').trim().slice(0, 600), changes };
    await putState(resolved.docId, saved);
    return { docId: resolved.docId, kind: record.editor, request: viewRequest(request, file.version) };
  });
}

function resolve(params) {
  return access(params, async (record, saved) => {
    const request = findRequest(saved, params.requestId);
    if (params.action === 'discard' && active(request)) {
      request.status = 'discarded';
      await putState(params.docId, saved);
      return { requestId: request.requestId, status: request.status };
    }
    if (params.action !== 'apply' || request.status !== 'proposed') fail('REQUEST_CLOSED', 'requestClosed');
    assertWritable(record, params.access);
    const file = await load(record, true);
    if (file.version !== request.baseVersion) conflict();
    const model = getUnit(file, request.unitId, request.range);
    const next = { ...saved, requests: { ...saved.requests, [request.requestId]: { ...request, status: 'applied' } } };
    return { ...(await write(record, params, saved, next, file, model, request.proposal.changes, request.requestId)), requestId: request.requestId, status: 'applied' };
  });
}

/** An image of a Word document, for the page view (chunked when over EXPORT_CHUNK); null when it cannot be shown. */
function media(params) {
  if (typeof params.mediaId !== 'string' || !/^[A-Za-z0-9_.-]{1,64}$/.test(params.mediaId)) fail('INVALID_ARGS', 'editorUnknownUnit');
  return access(params, async (record) => {
    const file = await load(record);
    const found = file.model.media(params.mediaId);
    if (!found) return { image: null };
    if (found.vector) return { image: null, unsupported: found.vector.slice(1).toUpperCase() };
    const total = found.bytes.length;
    const offset = Number.isInteger(params.offset) ? Math.min(total, Math.max(0, params.offset)) : 0;
    const end = Math.min(total, offset + EXPORT_CHUNK);
    const slice = offset === 0 && end === total ? found.bytes : found.bytes.subarray(offset, end);
    return {
      image: { mimeType: found.mimeType, data: slice.toString('base64') },
      offset,
      size: total,
      next: end < total ? end : null,
    };
  });
}

function exportChunk(params) {
  return access(params, (record) => exportRecordedChunk(record, params));
}

function publish(params) {
  return access(params, record => copies.publish(record, params.access, patch => patchRecord(params.docId, patch)));
}
module.exports = { publish, open, state, unit, save, undo, createRequest, markRequest, read, propose, resolve, exportChunk, media };
