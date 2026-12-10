'use strict';
// Small process and file helpers shared by the Office worker. No third-party code.

const { spawn } = require('node:child_process');
const fs = require('node:fs');
const fsp = require('node:fs/promises');
const path = require('node:path');
const crypto = require('node:crypto');
const { t } = require('./i18n.cjs');

/** A business failure that the logic page turns into a readable tool error. */
class OfficeError extends Error {
  constructor(code, message, hint) {
    super(message);
    this.code = code;
    if (hint) this.hint = hint;
  }
}

const MAX_CAPTURE = 64 * 1024;
const liveChildren = new Set();

/** Stop every helper still running when the worker is told to exit (disable, update, idle stop). */
function stopAllChildren() {
  for (const child of liveChildren) killTree(child);
  liveChildren.clear();
}
process.once('exit', stopAllChildren);
for (const signal of ['SIGTERM', 'SIGINT', 'SIGHUP']) {
  process.once(signal, () => { stopAllChildren(); process.exit(0); });
}

/**
 * Run a program without a shell. The process gets its own group on POSIX so a timeout
 * can stop helpers it started (LibreOffice starts soffice.bin on Linux).
 */
function run(command, args, options = {}) {
  const { env, cwd, timeoutMs = 120000, onTick, maxCapture = MAX_CAPTURE } = options;
  return new Promise((resolve, reject) => {
    let child;
    try {
      child = spawn(command, args, {
        cwd,
        env: env || process.env,
        stdio: ['ignore', 'pipe', 'pipe'],
        detached: process.platform !== 'win32',
        windowsHide: true,
      });
    } catch (error) {
      reject(error);
      return;
    }
    liveChildren.add(child);
    let stdout = '';
    let stderr = '';
    let timedOut = false;
    const outChunks = [];
    let outBytes = 0;
    const keep = (current, chunk) => (current.length >= MAX_CAPTURE ? current : current + chunk.toString('utf8'));
    // Collect stdout as bytes so multi-byte characters split across chunks decode correctly.
    child.stdout.on('data', (chunk) => { if (outBytes < maxCapture) { outChunks.push(chunk); outBytes += chunk.length; } });
    child.stderr.on('data', (chunk) => { stderr = keep(stderr, chunk); });
    const tick = onTick ? setInterval(onTick, 10000) : null;
    const timer = setTimeout(() => {
      timedOut = true;
      killTree(child);
    }, timeoutMs);
    child.once('error', (error) => {
      liveChildren.delete(child);
      clearTimeout(timer);
      if (tick) clearInterval(tick);
      reject(error);
    });
    child.once('close', (code, signal) => {
      liveChildren.delete(child);
      clearTimeout(timer);
      if (tick) clearInterval(tick);
      stdout = Buffer.concat(outChunks).subarray(0, maxCapture).toString('utf8');
      resolve({ code, signal, stdout, stderr, timedOut, truncated: outBytes > maxCapture });
    });
  });
}

function killTree(child) {
  if (!child || child.exitCode !== null) return;
  try {
    if (process.platform === 'win32') {
      spawn('taskkill', ['/PID', String(child.pid), '/T', '/F'], { stdio: 'ignore', windowsHide: true });
    } else {
      process.kill(-child.pid, 'SIGKILL');
    }
  } catch {
    try { child.kill('SIGKILL'); } catch { /* already gone */ }
  }
}

function isFile(p) {
  try { return fs.statSync(p).isFile(); } catch { return false; }
}

function isDir(p) {
  try { return fs.statSync(p).isDirectory(); } catch { return false; }
}

function isExecutable(p) {
  if (!isFile(p)) return false;
  if (process.platform === 'win32') return true;
  try { fs.accessSync(p, fs.constants.X_OK); return true; } catch { return false; }
}

// Content hashes by file identity (device, inode, size, change times): every page of a preview
// asks for the hash of the same file, and a large deck takes tens of milliseconds to read.
const knownHashes = new Map();
async function sha256File(file) {
  const before = await fsp.stat(file);
  const id = `${file}|${before.dev}|${before.ino}|${before.size}|${before.mtimeMs}|${before.ctimeMs}`;
  if (knownHashes.has(id)) return knownHashes.get(id);
  const hash = crypto.createHash('sha256');
  await new Promise((resolve, reject) => {
    fs.createReadStream(file).on('data', (d) => hash.update(d)).on('error', reject).on('end', resolve);
  });
  const digest = hash.digest('hex');
  const after = await fsp.stat(file).catch(() => null);
  // A file changed while it was read is hashed again next time.
  if (after && after.size === before.size && after.mtimeMs === before.mtimeMs && after.ctimeMs === before.ctimeMs) {
    if (knownHashes.size >= 200) knownHashes.delete(knownHashes.keys().next().value);
    knownHashes.set(id, digest);
  }
  return digest;
}

// Work shared by everyone who asks for the same thing while it runs (one export of a document
// for all its pages, one picture of a page). Each caller's progress callback hears the work's
// progress, so a caller that joined late is not timed out for silence.
const flights = new Map();
function shared(key, run, tick) {
  let flight = flights.get(key);
  if (!flight) {
    const ticks = new Set();
    flight = { ticks };
    flight.promise = Promise.resolve()
      .then(() => run((...args) => { for (const fn of ticks) { try { fn(...args); } catch { /* a caller gone */ } } }))
      .finally(() => { if (flights.get(key) === flight) flights.delete(key); });
    flights.set(key, flight);
  }
  if (typeof tick === 'function') {
    flight.ticks.add(tick);
    const drop = () => flight.ticks.delete(tick);
    flight.promise.then(drop, drop);
  }
  return flight.promise;
}

function randomId(bytes = 16) {
  return crypto.randomBytes(bytes).toString('hex');
}

async function makeTempDir(root, prefix) {
  await fsp.mkdir(root, { recursive: true });
  return fsp.mkdtemp(path.join(root, prefix));
}

async function removeQuietly(target) {
  try { await fsp.rm(target, { recursive: true, force: true }); } catch { /* best effort */ }
}

/** Remove direct children of `dir` whose mtime is older than `maxAgeMs`. */
async function pruneOlderThan(dir, maxAgeMs) {
  let entries;
  try { entries = await fsp.readdir(dir, { withFileTypes: true }); } catch { return; }
  const now = Date.now();
  for (const entry of entries) {
    const full = path.join(dir, entry.name);
    try {
      const stat = await fsp.stat(full);
      if (now - stat.mtimeMs > maxAgeMs) await removeQuietly(full);
    } catch { /* raced with another cleanup */ }
  }
}

/** Keep the newest files of `dir` within `maxBytes` and `maxFiles`. */
async function trimDirectory(dir, maxBytes, maxFiles) {
  let names;
  try { names = await fsp.readdir(dir); } catch { return; }
  const files = [];
  for (const name of names) {
    try {
      const stat = await fsp.stat(path.join(dir, name));
      if (stat.isFile()) files.push({ name, size: stat.size, time: Math.max(stat.mtimeMs, stat.atimeMs) });
    } catch { /* gone */ }
  }
  files.sort((a, b) => b.time - a.time);
  let total = 0;
  for (let i = 0; i < files.length; i++) {
    total += files[i].size;
    if (i >= maxFiles || total > maxBytes) await removeQuietly(path.join(dir, files[i].name));
  }
}

/** Copy `from` to `to`. Without `overwrite`, an existing target is never replaced. */
async function publishFile(from, to, overwrite) {
  await fsp.mkdir(path.dirname(to), { recursive: true });
  if (!overwrite) {
    try {
      await fsp.copyFile(from, to, fs.constants.COPYFILE_EXCL);
    } catch (error) {
      if (error && error.code === 'EEXIST') {
        throw new OfficeError('OUTPUT_EXISTS', t('outputExists', to), t('outputExistsHint'));
      }
      throw error;
    }
    return;
  }
  const staging = path.join(path.dirname(to), `.${path.basename(to)}.${randomId(4)}.tmp`);
  await fsp.copyFile(from, staging);
  try {
    await fsp.rename(staging, to);
  } catch (error) {
    await removeQuietly(staging);
    throw error;
  }
}

/** First free name among `stem.ext`, `stem (2).ext`, `stem (3).ext` … */
function firstFreePath(dir, stem, ext) {
  for (let i = 1; i < 1000; i++) {
    const candidate = path.join(dir, i === 1 ? `${stem}${ext}` : `${stem} (${i})${ext}`);
    if (!fs.existsSync(candidate)) return candidate;
  }
  return path.join(dir, `${stem}-${randomId(4)}${ext}`);
}

module.exports = {
  OfficeError,
  run,
  killTree,
  isFile,
  isDir,
  isExecutable,
  sha256File,
  shared,
  randomId,
  makeTempDir,
  removeQuietly,
  pruneOlderThan,
  trimDirectory,
  publishFile,
  firstFreePath,
};
