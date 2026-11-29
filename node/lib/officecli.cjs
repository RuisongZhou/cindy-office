'use strict';
// OfficeCLI (https://github.com/iOfficeAI/OfficeCLI, Apache-2.0) integration:
// - finds an OfficeCLI the plugin installed, or one the user installed (Homebrew, Scoop, npm…);
// - installs / updates / removes the plugin's own copy when the user clicks in the settings page:
//   official GitHub release (mirror d.officecli.ai as fallback), SHA-256 and size checked,
//   Developer ID team checked on macOS, version probed before it is activated;
// - runs it without side effects: no self-update, no skill installs into other agents,
//   no background "resident" processes, and its HOME redirected into the plugin's folder.

const fs = require('node:fs');
const fsp = require('node:fs/promises');
const os = require('node:os');
const path = require('node:path');
const crypto = require('node:crypto');
const util = require('./util.cjs');
const { OfficeError } = util;
const paths = require('./paths.cjs');

const REPO = 'https://github.com/iOfficeAI/OfficeCLI';
const API_LATEST = 'https://api.github.com/repos/iOfficeAI/OfficeCLI/releases/latest';
const MIRROR = 'https://d.officecli.ai';
const ORIGINS = ['https://api.github.com', 'https://github.com', 'https://release-assets.githubusercontent.com',
  'https://objects.githubusercontent.com', MIRROR];
const MAC_TEAM_ID = '52JQX2HUSC'; // Developer ID Application: AionUi Inc.
const MAX_BINARY_BYTES = 160 * 1024 * 1024;
const VERSION_RE = /^\d+\.\d+\.\d+$/;
const OFFICE_EXTS = ['.docx', '.xlsx', '.pptx'];
const MAX_OUTPUT_CHARS = 80000;
const win = process.platform === 'win32';

// ----------------------------------------------------------------------------- places

function managedDir() {
  if (process.env.OFFICE_KIT_TEST_ROOT) return path.join(process.env.OFFICE_KIT_TEST_ROOT, 'officecli');
  const home = os.homedir();
  if (process.platform === 'darwin') return path.join(home, 'Library', 'Application Support', 'cindy-office-kit', 'officecli');
  if (win) return path.join(process.env.LOCALAPPDATA || path.join(home, 'AppData', 'Local'), 'cindy-office-kit', 'officecli');
  return path.join(home, '.local', 'share', 'cindy-office-kit', 'officecli');
}
const managedBinary = () => path.join(managedDir(), win ? 'officecli.exe' : 'officecli');

function assetName() {
  const arch = { x64: 'x64', arm64: 'arm64' }[process.arch];
  if (!arch) return null;
  if (process.platform === 'darwin') return `officecli-mac-${arch}`;
  if (win) return `officecli-win-${arch}.exe`;
  if (process.platform === 'linux') {
    const glibc = process.report && process.report.getReport().header.glibcVersionRuntime;
    return glibc ? `officecli-linux-${arch}` : `officecli-linux-alpine-${arch}`;
  }
  return null;
}

/** Environment for every OfficeCLI run: nothing outside the plugin's folder changes. */
function runEnv() {
  const home = path.join(managedDir(), 'home');
  fs.mkdirSync(home, { recursive: true });
  return {
    ...process.env,
    HOME: home,
    OFFICECLI_SKIP_UPDATE: '1',
    OFFICECLI_NO_AUTO_INSTALL: '1',
    OFFICECLI_NO_AUTO_RESIDENT: '1',
    DOTNET_CLI_TELEMETRY_OPTOUT: '1',
  };
}

// --------------------------------------------------------------------------- detection

function pathCandidates() {
  const names = win ? ['officecli.exe'] : ['officecli'];
  const dirs = (process.env.PATH || process.env.Path || '').split(path.delimiter).filter(Boolean);
  if (!win) dirs.push('/opt/homebrew/bin', '/usr/local/bin', path.join(os.homedir(), '.local', 'bin'), path.join(os.homedir(), 'bin'));
  else if (process.env.LOCALAPPDATA) dirs.push(path.join(process.env.LOCALAPPDATA, 'OfficeCLI'), path.join(process.env.LOCALAPPDATA, 'Programs', 'OfficeCLI'));
  const out = [];
  for (const dir of [...new Set(dirs)]) for (const name of names) out.push(path.join(dir, name));
  return out;
}

const versionCache = new Map();
async function probeVersion(file) {
  let stat;
  try { stat = fs.statSync(file); } catch { return null; }
  const key = `${file}:${stat.mtimeMs}:${stat.size}`;
  if (versionCache.has(key)) return versionCache.get(key);
  let version = null;
  try {
    const r = await util.run(file, ['--version'], { env: runEnv(), timeoutMs: 20000 });
    const m = `${r.stdout}\n${r.stderr}`.match(/(\d+\.\d+\.\d+)/);
    if (r.code === 0 && m) version = m[1];
  } catch { /* not runnable */ }
  versionCache.set(key, version);
  return version;
}

let detected = null;
let detectedAt = 0;
/** The OfficeCLI to use: the plugin's own copy first, then one already installed by the user. */
async function detect(force) {
  if (!force && detected !== null && Date.now() - detectedAt < 30000) return detected;
  let found = false;
  const candidates = [{ file: managedBinary(), source: 'plugin' }, ...pathCandidates().map((file) => ({ file, source: 'system' }))];
  for (const c of candidates) {
    if (!util.isExecutable(c.file)) continue;
    const version = await probeVersion(c.file);
    if (version) { found = { path: c.file, version, source: c.source }; break; }
  }
  detected = found;
  detectedAt = Date.now();
  return detected;
}

function requireOfficeCli(found) {
  if (!found) {
    throw new OfficeError('OFFICECLI_UNAVAILABLE', 'OfficeCLI is not installed, so this tool cannot run.',
      'Ask the user to open Cindy → Plugins → Office and click "Install OfficeCLI" (one click, about 35 MB). Meanwhile python-docx / openpyxl / python-pptx can do simpler edits.');
  }
  return found;
}

// ------------------------------------------------------------------------- downloading

function failInstall(code, message) {
  throw Object.assign(new Error(message || code), { installCode: code });
}

async function fetchAllowed(url, { timeoutMs = 20000, headers } = {}) {
  const signal = AbortSignal.timeout(timeoutMs);
  for (let hop = 0; hop < 5; hop++) {
    const target = new URL(url);
    if (!ORIGINS.includes(target.origin) || target.username || target.password) failInstall('source', `Refused to download from ${target.origin}.`);
    const response = await fetch(target, { redirect: 'manual', signal, headers: { 'User-Agent': 'cindy-office-kit', ...(headers || {}) } })
      .catch((e) => failInstall('network', `Could not reach ${target.host}: ${e && e.message}`));
    if (response.ok && response.body) return response;
    const location = response.headers.get('location');
    if (response.body) await response.body.cancel().catch(() => {});
    if (![301, 302, 303, 307, 308].includes(response.status) || !location) failInstall('network', `${target.host} answered HTTP ${response.status}.`);
    url = new URL(location, target).href;
  }
  return failInstall('network', 'Too many redirects.');
}

async function fetchText(url, limit, opts) {
  const response = await fetchAllowed(url, opts);
  const chunks = [];
  let size = 0;
  for await (const chunk of response.body) {
    size += chunk.byteLength;
    if (size > limit) failInstall('source', 'Unexpected response size.');
    chunks.push(chunk);
  }
  return Buffer.concat(chunks).toString('utf8');
}

/** Latest release: version, expected SHA-256 and size of this platform's binary, download URLs. */
async function latestRelease() {
  const asset = assetName();
  if (!asset) failInstall('unsupported', `OfficeCLI has no build for ${process.platform}/${process.arch}.`);
  try {
    const release = JSON.parse(await fetchText(API_LATEST, 512 * 1024, { headers: { Accept: 'application/vnd.github+json' } }));
    const version = String(release.tag_name || '').replace(/^v/, '');
    const item = (release.assets || []).find((a) => a.name === asset);
    const digest = item && /^sha256:([a-f0-9]{64})$/.exec(String(item.digest || ''));
    if (VERSION_RE.test(version) && item && digest && Number.isSafeInteger(item.size)) {
      return { version, asset, sha256: digest[1], size: item.size, checksumSource: 'GitHub release',
        urls: [`${REPO}/releases/download/v${version}/${asset}`, `${MIRROR}/releases/download/v${version}/${asset}`] };
    }
  } catch { /* fall back to redirects + SHA256SUMS (API rate limit or blocked) */ }
  let version = null;
  for (const base of [REPO, MIRROR]) {
    try {
      const response = await fetch(`${base}/releases/latest`, { redirect: 'manual', signal: AbortSignal.timeout(15000), headers: { 'User-Agent': 'cindy-office-kit' } });
      const m = /\/releases\/tag\/v(\d+\.\d+\.\d+)$/.exec(response.headers.get('location') || '');
      if (m) { version = m[1]; break; }
    } catch { /* try the next */ }
  }
  if (!version) failInstall('network', 'Could not find the latest OfficeCLI release on GitHub or its mirror.');
  for (const base of [REPO, MIRROR]) {
    try {
      const sums = await fetchText(`${base}/releases/download/v${version}/SHA256SUMS`, 64 * 1024);
      const line = sums.split(/\r?\n/).map((l) => l.trim().split(/\s+/)).find((parts) => parts[1] === asset || parts[1] === `*${asset}`);
      if (line && /^[a-f0-9]{64}$/.test(line[0])) {
        return { version, asset, sha256: line[0], size: null, checksumSource: base === REPO ? 'GitHub SHA256SUMS' : 'mirror SHA256SUMS',
          urls: [`${REPO}/releases/download/v${version}/${asset}`, `${MIRROR}/releases/download/v${version}/${asset}`] };
      }
    } catch { /* try the next */ }
  }
  return failInstall('source', 'The release has no checksum for this platform.');
}

async function downloadTo(release, file, onBytes) {
  let lastError;
  for (const url of release.urls) {
    try {
      await fsp.rm(file, { force: true });
      const response = await fetchAllowed(url, { timeoutMs: 15 * 60 * 1000 });
      const declared = Number(response.headers.get('content-length'));
      const total = release.size || (Number.isSafeInteger(declared) && declared > 0 ? declared : undefined);
      const hash = crypto.createHash('sha256');
      const out = fs.createWriteStream(file, { flags: 'wx', mode: 0o600 });
      let received = 0;
      let stalled;
      const reader = response.body.getReader();
      try {
        for (;;) {
          const read = await Promise.race([reader.read(), new Promise((_, reject) => { stalled = setTimeout(() => reject(new Error('stalled')), 60000); })]);
          clearTimeout(stalled);
          if (read.done) break;
          received += read.value.byteLength;
          if (received > MAX_BINARY_BYTES || (release.size && received > release.size)) failInstall('integrity', 'The download is larger than expected.');
          hash.update(read.value);
          if (!out.write(read.value)) await new Promise((r) => out.once('drain', r));
          onBytes(received, total);
        }
      } finally {
        clearTimeout(stalled);
        await new Promise((r) => out.end(r));
      }
      if (release.size && received !== release.size) failInstall('integrity', 'The download is incomplete.');
      if (hash.digest('hex') !== release.sha256) failInstall('integrity', 'The download does not match the published SHA-256.');
      return { url, bytes: received };
    } catch (error) {
      lastError = error;
      if (error && error.installCode === 'integrity') throw error;
    }
  }
  throw lastError || failInstall('network', 'Download failed.');
}

async function verifyMacSignature(file) {
  if (process.platform !== 'darwin') return null;
  const check = await util.run('/usr/bin/codesign', ['--verify', '--strict', file], { timeoutMs: 60000 });
  if (check.code !== 0) failInstall('signature', 'The binary\'s code signature is not valid.');
  const info = await util.run('/usr/bin/codesign', ['-dv', '--verbose=2', file], { timeoutMs: 60000 });
  const team = /TeamIdentifier=(\S+)/.exec(info.stderr || '');
  if (!team || team[1] !== MAC_TEAM_ID) failInstall('signature', 'The binary is not signed by OfficeCLI\'s developer (AionUi Inc.).');
  return MAC_TEAM_ID;
}

// --------------------------------------------------------------- install state machine

const STEPS = { install: ['resolve', 'download', 'verify', 'probe', 'activate'], update: ['resolve', 'download', 'verify', 'probe', 'activate'], remove: ['remove'] };
let job = null;        // the current or last install / update / remove
let latestCache = null;

function snapshot() {
  if (!job) return null;
  const { action, step, steps, loaded, total, startedAt, endedAt, log, result, error, version } = job;
  return { action, step, index: steps.indexOf(step) + 1, count: steps.length, loaded, total, startedAt, endedAt, log: log.slice(-60), result, error, version, active: !endedAt };
}

function cleanLog(text) {
  const home = os.homedir();
  return String(text).replace(new RegExp(home.replace(/[.*+?^${}()|[\]\\]/g, '\\$&'), 'g'), '~').slice(0, 240);
}

async function state(params) {
  const found = await detect(Boolean(params && params.refresh));
  let latest = null;
  if (params && params.checkLatest) {
    if (!latestCache || Date.now() - latestCache.at > 10 * 60 * 1000 || params.refresh) {
      try { latestCache = { at: Date.now(), value: await latestRelease() }; } catch (e) { latestCache = { at: Date.now(), error: e.message }; }
    }
    latest = latestCache.value ? { version: latestCache.value.version } : { error: latestCache.error };
  }
  return {
    result: {
      installed: found ? { version: found.version, path: cleanLog(found.path), source: found.source } : null,
      managedPath: cleanLog(managedBinary()),
      latest,
      job: snapshot(),
      platformSupported: Boolean(assetName()),
    },
  };
}

function start(params) {
  const action = params && params.action;
  if (!STEPS[action]) throw new OfficeError('INVALID_ARGS', 'Unknown action.');
  if (job && !job.endedAt) return { result: { job: snapshot(), busy: true } };
  job = { action, steps: STEPS[action], step: STEPS[action][0], loaded: 0, total: 0, startedAt: Date.now(), endedAt: 0, log: [], result: null, error: null, version: null };
  const note = (text) => { job.log.push({ at: Date.now() - job.startedAt, text: cleanLog(text) }); };
  const step = (id) => { job.step = id; job.loaded = 0; job.total = 0; };
  (async () => {
    if (action === 'remove') {
      await fsp.rm(managedDir(), { recursive: true, force: true });
      note('Removed the plugin\'s copy of OfficeCLI.');
      job.result = 'removed';
      return;
    }
    step('resolve');
    const release = await latestRelease();
    job.version = release.version;
    note(`Latest OfficeCLI ${release.version} (${release.asset}); checksum from ${release.checksumSource}.`);
    const current = await probeVersion(managedBinary());
    if (current === release.version) { note('Already installed.'); job.result = 'current'; return; }
    await fsp.mkdir(managedDir(), { recursive: true });
    const stage = await fsp.mkdtemp(path.join(managedDir(), '.stage-'));
    try {
      const file = path.join(stage, win ? 'officecli.exe' : 'officecli');
      step('download');
      const got = await downloadTo(release, file, (loaded, total) => { job.loaded = loaded; job.total = total || 0; });
      note(`Downloaded ${(got.bytes / 1048576).toFixed(1)} MB from ${new URL(got.url).host}.`);
      step('verify');
      note('SHA-256 matches the release.');
      if (!win) await fsp.chmod(file, 0o755);
      const team = await verifyMacSignature(file);
      if (team) note(`Signed by AionUi Inc. (team ${team}).`);
      step('probe');
      const probed = await util.run(file, ['--version'], { env: runEnv(), timeoutMs: 30000 });
      const version = (`${probed.stdout}\n${probed.stderr}`.match(/(\d+\.\d+\.\d+)/) || [])[1];
      if (probed.code !== 0 || version !== release.version) failInstall('verify', `The downloaded binary reports ${version || 'no version'} instead of ${release.version}.`);
      note(`officecli --version → ${version}`);
      step('activate');
      await fsp.rename(file, managedBinary()).catch((error) => {
        if (['EBUSY', 'EPERM', 'EACCES'].includes(error.code)) failInstall('busy', 'OfficeCLI is in use; try again in a moment.');
        throw error;
      });
      versionCache.clear();
      job.result = action === 'update' ? 'updated' : 'installed';
      note(`Installed to ${managedBinary()}.`);
    } finally {
      await fsp.rm(stage, { recursive: true, force: true }).catch(() => {});
    }
  })().catch((error) => {
    job.error = { code: error.installCode || 'failed', message: cleanLog(error.message || 'Failed.') };
    note(job.error.message);
  }).finally(() => {
    job.endedAt = Date.now();
    detected = null;
  });
  return { result: { job: snapshot() } };
}

// ----------------------------------------------------------------------------- running

async function runCli(found, args, { cwd, timeoutMs = 120000, tick } = {}) {
  const r = await util.run(found.path, args, { env: runEnv(), cwd, timeoutMs, maxCapture: 8 * 1024 * 1024, onTick: tick ? () => tick('OfficeCLI is still working…') : undefined });
  if (r.timedOut) throw new OfficeError('ENGINE_TIMEOUT', `OfficeCLI did not finish within ${Math.round(timeoutMs / 1000)} seconds.`);
  return r;
}

/** Parse OfficeCLI's --json envelope (stdout, or stderr when the command failed); otherwise plain text. */
function envelope(r) {
  for (const stream of [r.stdout, r.stderr]) {
    const text = (stream || '').trim();
    if (!text) continue;
    try { return JSON.parse(text); } catch { /* not pure JSON */ }
    const start = text.indexOf('{');
    if (start > 0) { try { return JSON.parse(text.slice(start)); } catch { /* ignore */ } }
  }
  return { success: r.code === 0, text: ((r.stdout || '').trim() || (r.stderr || '').trim()) };
}

function failure(env, fallback) {
  const err = (env && env.error) || {};
  const message = typeof err === 'string' ? err : err.error || env.message || (env.text || '').split('\n').slice(-3).join(' ') || fallback;
  return new OfficeError(err.code ? `OFFICECLI_${String(err.code).toUpperCase()}` : 'OFFICECLI_FAILED', String(message).slice(0, 600),
    err.suggestion ? String(err.suggestion).slice(0, 400) : 'Use document_reference to check element and property names, or document_inspect to find the right path.');
}

function bound(value) {
  const text = JSON.stringify(value);
  if (text.length <= MAX_OUTPUT_CHARS) return { value, truncated: false };
  return { value: text.slice(0, MAX_OUTPUT_CHARS), truncated: true };
}

function officeSource(input, ctx) {
  const source = paths.resolveInput(input, ctx);
  const ext = path.extname(source.path).toLowerCase();
  if (!OFFICE_EXTS.includes(ext)) {
    throw new OfficeError('UNSUPPORTED_FORMAT', `OfficeCLI works with .docx, .xlsx and .pptx; ${source.display} is ${ext || 'another type'}.`,
      'Convert it first with document_convert (e.g. doc → docx, xls → xlsx, ppt → pptx).');
  }
  return source;
}

// ---------------------------------------------------------------------------- tools

async function inspect(params, tick) {
  const found = requireOfficeCli(await detect());
  const source = officeSource(params.input, params.ctx || {});
  let args;
  if (params.selector) {
    args = ['query', source.path, String(params.selector), '--json'];
  } else if (params.path) {
    const depth = Number.isInteger(params.depth) ? Math.min(Math.max(params.depth, 0), 5) : 1;
    args = ['get', source.path, String(params.path), '--depth', String(depth), '--json'];
  } else {
    const view = params.view || 'outline';
    if (!['outline', 'text', 'annotated', 'stats', 'issues'].includes(view)) throw new OfficeError('INVALID_ARGS', 'view must be outline, text, annotated, stats or issues.');
    args = ['view', source.path, view, '--json'];
    if (Number.isInteger(params.start)) args.push('--start', String(params.start));
    if (Number.isInteger(params.end)) args.push('--end', String(params.end));
    args.push('--max-lines', String(Number.isInteger(params.maxLines) ? Math.min(Math.max(params.maxLines, 1), 2000) : 300));
    if (params.range) args.push('--range', String(params.range));
  }
  const r = await runCli(found, args, { cwd: source.root, tick });
  const env = envelope(r);
  if (env.success === false) throw failure(env, 'OfficeCLI could not read the document.');
  const out = bound(env.data !== undefined ? env.data : env.text);
  return { result: { input: source.display, data: out.value, ...(out.truncated ? { truncated: true, note: 'Output was cut; narrow it with path, selector, start/end or maxLines.' } : {}) } };
}

const EDIT_COMMANDS = ['set', 'add', 'remove', 'move', 'swap', 'raw-set'];
const OP_FIELDS = new Set(['command', 'path', 'parent', 'type', 'props', 'to', 'index', 'after', 'before', 'path2', 'part', 'xpath', 'action', 'xml']);
// A prop value that names a local file (picture, media, OLE object, data file…) must stay inside
// the working folder. Detected by file extension so cell ranges like /Sheet1/A1:B5 pass untouched.
const FILE_EXT = /\.(png|jpe?g|gif|svg|webp|bmp|tiff?|emf|wmf|ico|heic|mp4|mov|m4v|avi|wmv|webm|mkv|mp3|wav|m4a|aac|ogg|flac|glb|gltf|pdf|docx?|xlsx?|pptx?|csv|tsv|json|txt|bin|zip)$/i;

function checkFileProps(op, root, index) {
  for (const [key, value] of Object.entries(op.props || {})) {
    if (typeof value !== 'string') continue;
    if (/^file:/i.test(value)) throw new OfficeError('PATH_NOT_ALLOWED', `operations[${index}].props.${key}: file: URLs are not allowed; pass a path inside the working folder.`);
    if (/^[a-z][a-z0-9+.-]*:\/\//i.test(value) || /^data:/i.test(value) || !FILE_EXT.test(value.trim())) continue;
    const resolved = path.resolve(root, value.trim().replace(/^~(?=$|[\\/])/, os.homedir()));
    const real = paths.realpath(resolved) || resolved;
    if (!paths.isInside(real, root)) {
      throw new OfficeError('PATH_NOT_ALLOWED', `operations[${index}].props.${key} points outside the task's working folder (${value}).`, 'Copy the file into the working folder first.');
    }
  }
}

function checkOperations(operations, root) {
  if (!Array.isArray(operations) || !operations.length || operations.length > 200) {
    throw new OfficeError('INVALID_ARGS', 'operations must be an array of 1–200 objects.');
  }
  return operations.map((op, i) => {
    if (!op || typeof op !== 'object' || Array.isArray(op)) throw new OfficeError('INVALID_ARGS', `operations[${i}] must be an object.`);
    if (!EDIT_COMMANDS.includes(op.command)) throw new OfficeError('INVALID_ARGS', `operations[${i}].command must be one of ${EDIT_COMMANDS.join(', ')}.`);
    if (op.props !== undefined && (!op.props || typeof op.props !== 'object' || Array.isArray(op.props))) throw new OfficeError('INVALID_ARGS', `operations[${i}].props must be an object.`);
    const unknown = Object.keys(op).filter((key) => !OP_FIELDS.has(key));
    if (unknown.length) throw new OfficeError('INVALID_ARGS', `operations[${i}] has unknown field(s): ${unknown.join(', ')}.`, `Allowed: ${[...OP_FIELDS].join(', ')}.`);
    const clean = {};
    for (const key of OP_FIELDS) {
      if (key === 'props' || op[key] === undefined || op[key] === null) continue;
      if (key === 'index' ? !Number.isInteger(op[key]) || op[key] < 0 : typeof op[key] !== 'string') {
        throw new OfficeError('INVALID_ARGS', `operations[${i}].${key} must be ${key === 'index' ? 'a non-negative integer' : 'a string'}.`);
      }
      clean[key] = op[key];
    }
    const props = {};
    for (const [k, v] of Object.entries(op.props || {})) {
      if (v === null || typeof v === 'object') throw new OfficeError('INVALID_ARGS', `operations[${i}].props.${k} must be a string, number or boolean.`);
      props[k] = String(v);
    }
    if (Object.keys(props).length) clean.props = props;
    checkFileProps(clean, root, i);
    return clean;
  });
}

/** Schema errors from `validate --json`, in either of the shapes OfficeCLI emits. */
function schemaErrorsOf(env) {
  if (!env || env.success !== false) return [];
  if (env.data && Array.isArray(env.data.errors)) {
    return env.data.errors.map((e) => ({ type: e.type, message: String(e.description || e.message || '').slice(0, 500), part: e.part, path: e.path }));
  }
  const out = [];
  let current = null;
  for (const w of env.warnings || []) {
    const m = String(w.message || '');
    if (/^\[/.test(m)) { current = { message: m.slice(0, 500) }; out.push(current); }
    else if (current && /^(Part|Path):/.test(m)) current[m.startsWith('Part') ? 'part' : 'path'] = m.replace(/^(Part|Path):\s*/, '');
  }
  return out;
}

async function validationErrors(found, file, cwd) {
  try {
    const env = envelope(await runCli(found, ['validate', file, '--json'], { cwd, timeoutMs: 60000 }));
    if (env.success !== false) return 0;
    if (env.data && Number.isInteger(env.data.count)) return env.data.count;
    return schemaErrorsOf(env).length || null;
  } catch { return null; }
}

async function edit(params, tick) {
  const ctx = params.ctx || {};
  if (ctx.readOnly) throw new OfficeError('READ_ONLY_TASK', 'The task is read-only (plan mode); documents cannot be edited.', 'Leave plan mode, then edit.');
  const found = requireOfficeCli(await detect());
  const create = params.create === true;
  const source = create ? paths.resolveNewFile(params.input, ctx, OFFICE_EXTS) : officeSource(params.input, ctx);
  if (create && source.exists && !params.overwrite) {
    throw new OfficeError('OUTPUT_EXISTS', `${source.display} already exists.`, 'Edit it without create, or pass overwrite:true when the user wants it replaced.');
  }
  const ops = checkOperations(params.operations, source.root);
  let target = { path: source.path, display: source.display, inPlace: !create };
  if (params.output) {
    const out = paths.resolveNewFile(params.output, ctx, [path.extname(source.path).toLowerCase()]);
    if (out.path === source.path) throw new OfficeError('INVALID_ARGS', 'output is the input file; omit output to edit in place.');
    if (out.exists && !params.overwrite) throw new OfficeError('OUTPUT_EXISTS', `${out.display} already exists.`, 'Choose another output, or overwrite:true when the user asked for it.');
    target = { path: out.path, display: out.display, inPlace: false };
  }

  const scratch = await util.makeTempDir(paths.dirs().work, 'edit-');
  try {
    const ext = path.extname(source.path).toLowerCase();
    const working = path.join(scratch, `document${ext}`);
    let before = null;
    if (create) {
      const made = envelope(await runCli(found, ['create', working, '--json'], { cwd: source.root }));
      if (made.success === false) throw failure(made, 'OfficeCLI could not create the document.');
    } else {
      await fsp.copyFile(source.path, working);
      before = await validationErrors(found, working, source.root);
    }
    const opsFile = path.join(scratch, 'operations.json');
    await fsp.writeFile(opsFile, JSON.stringify(ops));
    tick(`Applying ${ops.length} change(s) with OfficeCLI…`);
    const env = envelope(await runCli(found, ['batch', working, '--input', opsFile, '--json'], { cwd: source.root, timeoutMs: 300000, tick }));
    const data = env.data || {};
    const results = Array.isArray(data.results) ? data.results.map((r) => ({
      index: r.index, success: r.success, ...(r.output ? { output: String(r.output).slice(0, 300) } : {}),
      ...(r.error ? { error: typeof r.error === 'string' ? r.error.slice(0, 400) : r.error } : {}),
      ...(r.suggestion ? { suggestion: String(r.suggestion).slice(0, 300) } : {}),
    })) : undefined;
    if (env.success === false || (data.summary && data.summary.failed > 0)) {
      const err = failure(env, 'OfficeCLI rejected the changes.');
      err.message = `Nothing was changed: ${err.message}${results ? ` Results: ${JSON.stringify(results.filter((r) => !r.success)).slice(0, 1500)}` : ''}`;
      throw err;
    }
    const after = await validationErrors(found, working, source.root);
    let backup = null;
    if (target.inPlace) {
      const dir = path.join(paths.dirs().backups, `${Date.now()}-${util.randomId(3)}`);
      await fsp.mkdir(dir, { recursive: true });
      backup = path.join(dir, path.basename(source.path));
      await fsp.copyFile(source.path, backup);
    }
    await util.publishFile(working, target.path, target.inPlace || Boolean(params.overwrite));
    const notes = [];
    if (after !== null && before !== null && after > before) notes.push(`Schema validation errors rose from ${before} to ${after}; run document_check for details.`);
    if (backup) notes.push('The previous version is kept for 24 hours at backup.');
    return {
      result: {
        file: target.display, created: create || undefined, applied: ops.length,
        results: results && results.length <= 40 ? results : undefined,
        validationErrors: after, ...(backup ? { backup } : {}), notes,
      },
    };
  } finally {
    await util.removeQuietly(scratch);
  }
}

async function check(params, tick) {
  const found = requireOfficeCli(await detect());
  const source = officeSource(params.input, params.ctx || {});
  tick('Validating with OfficeCLI…');
  const validation = envelope(await runCli(found, ['validate', source.path, '--json'], { cwd: source.root, timeoutMs: 120000 }));
  const schemaErrors = schemaErrorsOf(validation);
  const args = ['view', source.path, 'issues', '--json', '--limit', '200'];
  if (params.type) args.push('--type', String(params.type));
  const issuesEnv = envelope(await runCli(found, args, { cwd: source.root, timeoutMs: 120000, tick }));
  const issues = issuesEnv.success !== false && issuesEnv.data ? issuesEnv.data.issues || [] : null;
  return {
    result: {
      input: source.display,
      schemaValid: validation.success !== false,
      schemaErrorCount: schemaErrors.length,
      schemaErrors: schemaErrors.slice(0, 40),
      issueCount: issues ? (issuesEnv.data.count ?? issues.length) : null,
      issues: issues ? issues.slice(0, 120).map((i) => ({ type: i.subtype, severity: i.severity, path: i.path, message: String(i.message || '').slice(0, 300), context: i.context })) : null,
      ...(issues ? {} : { issuesError: String((issuesEnv.error && (issuesEnv.error.error || issuesEnv.error)) || issuesEnv.text || 'The issue check failed.').slice(0, 300) }),
    },
  };
}

async function fill(params, tick) {
  const ctx = params.ctx || {};
  if (ctx.readOnly) throw new OfficeError('READ_ONLY_TASK', 'The task is read-only (plan mode); no file can be written.');
  const found = requireOfficeCli(await detect());
  const template = officeSource(params.template, ctx);
  const ext = path.extname(template.path).toLowerCase();
  const out = paths.resolveNewFile(params.output, ctx, [ext]);
  if (out.path === template.path) throw new OfficeError('INVALID_ARGS', 'output must differ from the template.');
  if (out.exists && !params.overwrite) throw new OfficeError('OUTPUT_EXISTS', `${out.display} already exists.`, 'Choose another output, or overwrite:true when the user asked for it.');
  if (!params.data || typeof params.data !== 'object' || Array.isArray(params.data)) throw new OfficeError('INVALID_ARGS', 'data must be an object of placeholder values.');
  const scratch = await util.makeTempDir(paths.dirs().work, 'fill-');
  try {
    const dataFile = path.join(scratch, 'data.json');
    await fsp.writeFile(dataFile, JSON.stringify(params.data));
    const produced = path.join(scratch, `filled${ext}`);
    tick('Filling the template with OfficeCLI…');
    const env = envelope(await runCli(found, ['merge', template.path, produced, '--data', dataFile, '--json'], { cwd: template.root, timeoutMs: 120000 }));
    if (env.success === false || !util.isFile(produced)) throw failure(env, 'OfficeCLI could not fill the template.');
    await util.publishFile(produced, out.path, Boolean(params.overwrite));
    const report = env.data && typeof env.data === 'object' ? { ...env.data } : env.data;
    if (report && typeof report === 'object') delete report.output; // a scratch path, not useful to the caller
    return { result: { template: template.display, output: out.display, report: typeof report === 'string' ? report.slice(0, 600) : report } };
  } finally {
    await util.removeQuietly(scratch);
  }
}

async function reference(params) {
  const found = requireOfficeCli(await detect());
  const format = String(params.format || '');
  if (!['docx', 'xlsx', 'pptx'].includes(format)) throw new OfficeError('INVALID_ARGS', 'format must be docx, xlsx or pptx.');
  const args = ['help', format];
  if (params.command) {
    if (!/^[a-z-]{2,20}$/.test(params.command)) throw new OfficeError('INVALID_ARGS', 'command is a word such as set, add, query or remove.');
    args.push(params.command);
    if (params.element) {
      if (!/^[A-Za-z][A-Za-z0-9-]{0,40}$/.test(params.element)) throw new OfficeError('INVALID_ARGS', 'element is a word such as shape, paragraph, cell or chart.');
      args.push(params.element);
    }
  }
  const r = await runCli(found, args, { timeoutMs: 30000 });
  const text = (r.stdout || r.stderr || '').trim();
  if (!text) throw new OfficeError('OFFICECLI_FAILED', 'OfficeCLI returned no help for that topic.');
  return { result: { topic: args.slice(1).join(' '), help: text.length > 40000 ? `${text.slice(0, 40000)}\n… (cut; ask for a narrower topic)` : text } };
}

async function status() {
  const found = await detect(true);
  return found
    ? { available: true, version: found.version, path: cleanLog(found.path), source: found.source }
    : { available: false, install: 'One click: Cindy → Plugins → Office → Install OfficeCLI.' };
}

module.exports = { state, start, inspect, edit, check, fill, reference, status };
