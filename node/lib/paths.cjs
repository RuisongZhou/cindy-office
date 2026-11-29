'use strict';
// Paths shared by every tool: the plugin's own folders, and the checks that keep each tool
// inside the task's working folder handed over by Cindy.

const fs = require('node:fs');
const path = require('node:path');
const util = require('./util.cjs');
const { OfficeError } = util;
const formats = require('./formats.cjs');
const engines = require('./engines.cjs');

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
    throw new OfficeError('NO_WORKDIR', 'This task has no working folder, so the Office tools cannot reach files.',
      'Open the conversation in a project folder, or save the file into the task\'s working folder first.');
  }
  if (ctx.local === false) {
    throw new OfficeError('REMOTE_WORKDIR', 'The task runs in a remote (SSH) workspace; the Office tools only work with files on this computer.',
      'Copy the file to a local project folder and run the task there.');
  }
  const root = realpath(ctx.workdir);
  if (!root) throw new OfficeError('NO_WORKDIR', 'The task\'s working folder does not exist on this computer.');
  return root;
}

function resolveInput(input, ctx) {
  if (typeof input !== 'string' || !input.trim()) {
    throw new OfficeError('INVALID_ARGS', 'input must be the path of a file in the task\'s working folder.');
  }
  const root = requireWorkdir(ctx);
  const raw = path.isAbsolute(input) ? input : path.join(root, input);
  const real = realpath(raw);
  if (!real) throw new OfficeError('NOT_FOUND', `File not found: ${input}`, 'Check the path; relative paths start at the task\'s working folder.');
  if (!isInside(real, root)) {
    throw new OfficeError('PATH_NOT_ALLOWED', `${input} is outside the task's working folder.`,
      'Copy the file into the working folder first, then pass the copy.');
  }
  const stat = fs.statSync(real);
  if (!stat.isFile()) throw new OfficeError('INVALID_ARGS', `${input} is not a file.`);
  if (stat.size > MAX_INPUT_BYTES) throw new OfficeError('INPUT_TOO_LARGE', `${input} is larger than ${MAX_INPUT_BYTES / 1024 / 1024} MB.`);
  const family = formats.familyOf(real);
  if (!family) {
    throw new OfficeError('UNSUPPORTED_FORMAT', `${path.extname(real) || 'This file type'} is not an Office or PDF format the tools support.`,
      `Supported: ${formats.supportedInputs().join(', ')}.`);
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
  if (typeof output !== 'string') throw new OfficeError('INVALID_ARGS', 'output must be a path string.');
  let target = path.isAbsolute(output) ? output : path.join(source.root, output);
  if (/[\\/]$/.test(output) || util.isDir(target)) target = path.join(target, `${stem}${ext}`);
  else if (path.extname(target).toLowerCase() !== ext) target += ext;
  const parent = realpath(path.dirname(target)) || findExistingAncestor(path.dirname(target));
  if (!parent || !isInside(parent, source.root)) {
    throw new OfficeError('PATH_NOT_ALLOWED', `${output} is outside the task's working folder.`, 'Choose an output path inside the working folder.');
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
  if (typeof file !== 'string' || !file.trim()) throw new OfficeError('INVALID_ARGS', 'A file path inside the task\'s working folder is required.');
  const root = requireWorkdir(ctx);
  const target = path.isAbsolute(file) ? file : path.join(root, file);
  const ext = path.extname(target).toLowerCase();
  if (allowedExts && !allowedExts.includes(ext)) {
    throw new OfficeError('UNSUPPORTED_FORMAT', `${file} must end with ${allowedExts.join(', ')}.`);
  }
  const parent = realpath(path.dirname(target)) || findExistingAncestor(path.dirname(target));
  if (!parent || !isInside(parent, root)) {
    throw new OfficeError('PATH_NOT_ALLOWED', `${file} is outside the task's working folder.`, 'Choose a path inside the working folder.');
  }
  const resolved = path.join(realpath(path.dirname(target)) || path.dirname(target), path.basename(target));
  return { path: resolved, root, exists: fs.existsSync(resolved), display: path.relative(root, resolved) };
}

module.exports = { MAX_INPUT_BYTES, dirs, realpath, isInside, requireWorkdir, resolveInput, resolveOutput, resolveNewFile, findExistingAncestor, display };
