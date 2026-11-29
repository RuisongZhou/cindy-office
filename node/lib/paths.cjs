'use strict';
// Paths shared by every tool: the plugin's own folders, and the checks that keep each tool
// inside the task's working folder handed over by Cindy.

const fs = require('node:fs');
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

/** Where a produced file goes. Read-only tasks get a temporary folder instead of the workdir. */
function resolveOutput(source, ctx, output, ext, fallbackStem) {
  const stem = fallbackStem || path.basename(source.path, path.extname(source.path));
  if (ctx.readOnly) {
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

module.exports = { MAX_INPUT_BYTES, dirs, realpath, isInside, requireWorkdir, resolveInput, resolveOutput, resolveNewFile, findExistingAncestor, display };
