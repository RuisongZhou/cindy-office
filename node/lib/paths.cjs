'use strict';
// Paths shared by every tool: the plugin's own folders, and the checks that keep each tool
// inside the task's working folder handed over by Cindy.

const crypto = require('node:crypto');
const fs = require('node:fs');
const fsp = require('node:fs/promises');
const os = require('node:os');
const path = require('node:path');
const util = require('./util.cjs');
const { OfficeError } = util;
const formats = require('./formats.cjs');
const engines = require('./engines.cjs');
const { t } = require('./i18n.cjs');

const MAX_INPUT_BYTES = 300 * 1024 * 1024;

function dirs() {
  const { cache, temp } = engines.pluginDirs();
  return {
    cache, temp,
    pdf: path.join(cache, 'pdf'), pages: path.join(cache, 'pages'),
    renders: path.join(temp, 'renders'), outputs: path.join(temp, 'outputs'), backups: path.join(temp, 'backups'), work: path.join(temp, 'work'),
  };
}

function realpath(p) {
  try { return fs.realpathSync.native(p); } catch { return null; }
}

function isInside(child, parent) {
  const rel = path.relative(parent, child);
  return rel === '' || (!rel.startsWith('..') && !path.isAbsolute(rel));
}

/** Recheck canonical paths from the index before using them. Only mention the original name in errors. */
function verifyRecordedFile(record, file = record.path) {
  const root = isPartnerFile(record, file) ? path.dirname(file) : realpath(record.root);
  const resolved = realpath(file);
  if (!root || !resolved) {
    throw recordedFileUnavailable(record.name);
  }
  if (resolved !== file || !isInside(resolved, root) || formats.extOf(resolved) !== formats.extOf(record.path)) {
    throw new OfficeError('PATH_NOT_ALLOWED', t('recordPathChanged', record.name));
  }
  const stat = statRecordedPath(resolved, record.name);
  if (!stat?.isFile()) throw recordedFileUnavailable(record.name);
  if (stat.size > MAX_INPUT_BYTES) {
    throw new OfficeError('INPUT_TOO_LARGE', t('tooLarge', record.name, MAX_INPUT_BYTES / 1024 / 1024));
  }
  return { path: resolved, root, stat, name: record.name };
}

function recordedFileUnavailable(name) {
  return new OfficeError('NOT_FOUND', t('movedFile', name), t('movedFileHint'));
}

function statRecordedPath(file, name) {
  try { return fs.lstatSync(file, { throwIfNoEntry: false }); }
  catch { throw recordedFileUnavailable(name); }
}

const FILE_ID_FIELDS = ['dev', 'ino', 'size', 'mtimeMs', 'ctimeMs'];
const sameFile = (a, b) => FILE_ID_FIELDS.every((key) => a[key] === b[key]);

// Keep downloads on one revision even if the user saves or switches files between chunks.
const EXPORT_CHUNK = 600 * 1024;
function exportRecordedChunk(record, params) {
  const verified = currentRecordedFile(record);
  const { path: file, stat } = verified;
  return withRecordedFile(verified, async (handle) => {
    const version = crypto.createHash('sha256').update(JSON.stringify([file, ...FILE_ID_FIELDS.map(k => stat[k])])).digest('hex');
    const offset = Number.isSafeInteger(params.offset) ? Math.max(0, params.offset) : 0;
    const conflict = () => new OfficeError('VERSION_CONFLICT', t('editorVersionConflict'));
    if (offset > stat.size || (offset && params.baseVersion !== version)) throw conflict();
    const buffer = Buffer.alloc(Math.min(EXPORT_CHUNK, stat.size - offset));
    const { bytesRead } = await handle.read(buffer, 0, buffer.length, offset);
    if (bytesRead !== buffer.length || !sameFile(stat, await handle.stat())) throw conflict();
    const end = offset + bytesRead;
    return {
      name: path.basename(file), path: record.partner ? path.basename(file) : path.relative(record.root, file), size: stat.size, offset, version,
      data: buffer.toString('base64'), next: end < stat.size ? end : null, edited: file === record.editPath,
    };
  });
}

async function withRecordedFile(verified, run) {
  let handle;
  try {
    handle = await fsp.open(verified.path, fs.constants.O_RDONLY | fs.constants.O_NOFOLLOW | fs.constants.O_NONBLOCK);
    const opened = await handle.stat();
    if (!opened.isFile() || !sameFile(verified.stat, opened)) throw recordedFileUnavailable(verified.name);
    return await run(handle);
  } catch (error) {
    if (error instanceof OfficeError || !error.code) throw error;
    throw recordedFileUnavailable(verified.name);
  } finally {
    if (handle) await handle.close();
  }
}

// No remote path participates in this calculation. The private document survives cache cleanup.
function partnerFolder(record) {
  const id = crypto.createHash('sha256').update(JSON.stringify([record.sessionId, record.path])).digest('hex');
  return path.join(homeDir(), '.cindy-office-kit', 'documents', id);
}
function isPartnerFile(record, file) {
  return file !== record.path && record.partner && path.dirname(file) === partnerFolder(record) &&
    path.basename(file) === path.basename(record.partner.target);
}
function verifyEditedTarget(record, file) {
  const ext = path.extname(record.path);
  const stem = path.basename(record.path, ext) + '.edited';
  const fileExt = path.extname(file);
  const name = path.basename(file, fileExt);
  if ((!isPartnerFile(record, file) && path.dirname(file) !== path.dirname(record.path)) || fileExt.toLowerCase() !== ext.toLowerCase() ||
      !name.startsWith(stem) || !/^(?:| \(\d+\)|-[a-f0-9]{8})$/.test(name.slice(stem.length))) {
    throw new OfficeError('PATH_NOT_ALLOWED', t('recordPathChanged', record.name));
  }
}

/** Fall back only when the copy was removed. A replacement symlink or directory is an error. */
function currentRecordedFile(record) {
  if (record.editPath) {
    verifyEditedTarget(record, record.editPath);
    if (record.partner || statRecordedPath(record.editPath, record.name)) return verifyRecordedFile(record, record.editPath);
  }
  return verifyRecordedFile(record);
}

function assertKnownWritePermission(ctx) {
  if (ctx?.readOnly !== true && ctx?.readOnly !== false) {
    throw new OfficeError('PLAN_UNKNOWN', t('taskWriteUnknown'), t('taskWriteUnknownHint'));
  }
}

function assertTaskWritable(ctx, key) {
  assertKnownWritePermission(ctx);
  if (ctx.readOnly !== false) throw new OfficeError('READ_ONLY_TASK', t(key), t('readOnlyEditHint'));
}

function requireWorkdir(ctx) {
  if (!ctx || !ctx.workdir) {
    throw new OfficeError('NO_WORKDIR', t('noWorkdir'), t('noWorkdirHint'));
  }
  if (ctx.local === false) {
    throw new OfficeError('REMOTE_WORKDIR', t('remoteWorkdir'), t('remoteWorkdirHint'));
  }
  const root = realpath(ctx.workdir);
  if (!root) throw new OfficeError('NO_WORKDIR', t('workdirMissing'));
  return root;
}

function resolveInput(input, ctx) {
  if (typeof input !== 'string' || !input.trim()) {
    throw new OfficeError('INVALID_ARGS', t('inputRequired'));
  }
  const root = requireWorkdir(ctx);
  const raw = path.isAbsolute(input) ? input : path.join(root, input);
  const real = realpath(raw);
  if (!real) throw new OfficeError('NOT_FOUND', t('notFound', input), t('notFoundHint'));
  if (!isInside(real, root)) {
    throw new OfficeError('PATH_NOT_ALLOWED', t('outsideWorkdir', input), t('copyIntoWorkdirHint'));
  }
  const stat = fs.statSync(real);
  if (!stat.isFile()) throw new OfficeError('INVALID_ARGS', t('notAFile', input));
  if (stat.size > MAX_INPUT_BYTES) throw new OfficeError('INPUT_TOO_LARGE', t('tooLarge', input, MAX_INPUT_BYTES / 1024 / 1024));
  const family = formats.familyOf(real);
  if (!family) {
    throw new OfficeError('UNSUPPORTED_FORMAT', t('unsupportedType', path.extname(real)), t('supported', formats.supportedInputs().join(', ')));
  }
  return { path: real, root, family, size: stat.size, mtimeMs: stat.mtimeMs, display: path.relative(root, real) || path.basename(real) };
}

/** The user's home folder, the limit of what the editor's file list shows. */
function homeDir() {
  return realpath(os.homedir());
}

/** "~/a/b.pptx" for files in the home folder. */
function homeDisplay(file) {
  const home = homeDir();
  return home && isInside(file, home) ? path.join('~', path.relative(home, file)) : file;
}

/**
 * A file the user chose in the Office 文件's file list. Files inside the task's working folder
 * resolve as usual; others must be in the user's home folder, on this computer. Their record is
 * bound to the folder holding the file, where the edited copy goes.
 * anywhere: Cindy itself named the file (the user opened it from a conversation), so it may lie
 * outside the home folder too.
 */
function resolvePicked(input, ctx, anywhere = false) {
  const root = requireWorkdir(ctx);
  if (typeof input !== 'string' || !path.isAbsolute(input)) throw new OfficeError('INVALID_ARGS', t('inputRequired'));
  const real = realpath(input);
  if (!real) throw new OfficeError('NOT_FOUND', t('notFound', input), t('notFoundHint'));
  if (!anywhere && isInside(real, root)) return resolveInput(real, ctx);
  const home = homeDir();
  if (!anywhere && (!home || !isInside(real, home))) throw new OfficeError('PATH_NOT_ALLOWED', t('outsideHome', input));
  const stat = fs.statSync(real);
  if (!stat.isFile()) throw new OfficeError('INVALID_ARGS', t('notAFile', input));
  if (stat.size > MAX_INPUT_BYTES) throw new OfficeError('INPUT_TOO_LARGE', t('tooLarge', input, MAX_INPUT_BYTES / 1024 / 1024));
  const family = formats.familyOf(real);
  if (!family) throw new OfficeError('UNSUPPORTED_FORMAT', t('unsupportedType', path.extname(real)), t('supported', formats.supportedInputs().join(', ')));
  return { path: real, root: path.dirname(real), family, size: stat.size, mtimeMs: stat.mtimeMs, display: homeDisplay(real), picked: true };
}

/** Where a produced file goes. Read-only tasks get a temporary folder instead of the workdir. */
function resolveOutput(source, ctx, output, ext, fallbackStem) {
  assertKnownWritePermission(ctx);
  const stem = fallbackStem || path.basename(source.path, path.extname(source.path));
  if (ctx.readOnly !== false) {
    const dir = path.join(dirs().outputs, util.randomId(6));
    return { path: path.join(dir, `${stem}${ext}`), temporary: true };
  }
  if (output === undefined || output === null || output === '') {
    return { path: util.firstFreePath(path.dirname(source.path), stem, ext), temporary: false, chosen: true };
  }
  if (typeof output !== 'string') throw new OfficeError('INVALID_ARGS', t('outputMustBeString'));
  let target = path.isAbsolute(output) ? output : path.join(source.root, output);
  if (/[\\/]$/.test(output) || util.isDir(target)) target = path.join(target, `${stem}${ext}`);
  else if (path.extname(target).toLowerCase() !== ext) target += ext;
  const parent = realpath(path.dirname(target)) || findExistingAncestor(path.dirname(target));
  if (!parent || !isInside(parent, source.root)) {
    throw new OfficeError('PATH_NOT_ALLOWED', t('outsideWorkdir', output), t('chooseOutputInside'));
  }
  const resolved = path.join(realpath(path.dirname(target)) || path.dirname(target), path.basename(target));
  return { path: resolved, temporary: false };
}

function findExistingAncestor(dir) {
  let current = dir;
  for (let i = 0; i < 64; i++) {
    const real = realpath(current);
    if (real) return real;
    const up = path.dirname(current);
    if (up === current) return null;
    current = up;
  }
  return null;
}

function display(file, root) {
  return root && isInside(file, root) ? path.relative(root, file) : file;
}


/** A file that does not exist yet (or may be replaced), inside the working folder. */
function resolveNewFile(file, ctx, allowedExts) {
  if (typeof file !== 'string' || !file.trim()) throw new OfficeError('INVALID_ARGS', t('filePathRequired'));
  const root = requireWorkdir(ctx);
  const target = path.isAbsolute(file) ? file : path.join(root, file);
  const ext = path.extname(target).toLowerCase();
  if (allowedExts && !allowedExts.includes(ext)) {
    throw new OfficeError('UNSUPPORTED_FORMAT', t('mustEndWith', file, allowedExts.join(', ')));
  }
  const parent = realpath(path.dirname(target)) || findExistingAncestor(path.dirname(target));
  if (!parent || !isInside(parent, root)) {
    throw new OfficeError('PATH_NOT_ALLOWED', t('outsideWorkdir', file), t('choosePathInside'));
  }
  const resolved = path.join(realpath(path.dirname(target)) || path.dirname(target), path.basename(target));
  return { path: resolved, root, exists: fs.existsSync(resolved), display: path.relative(root, resolved) };
}

module.exports = { partnerFolder, isPartnerFile, MAX_INPUT_BYTES, EXPORT_CHUNK, exportRecordedChunk, dirs, realpath, isInside, verifyRecordedFile, verifyEditedTarget, currentRecordedFile,
  recordedFileUnavailable, statRecordedPath, sameFile, withRecordedFile,
  assertKnownWritePermission, assertTaskWritable, requireWorkdir, resolveInput, resolvePicked, homeDir, homeDisplay,
  resolveOutput, resolveNewFile, findExistingAncestor, display };
