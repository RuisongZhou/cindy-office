'use strict';
// Bundled OfficeCLI (https://github.com/iOfficeAI/OfficeCLI, Apache-2.0) integration:
// - prefers the platform binary bundled in node/vendor/officecli/ (prepared from officecli.lock.json),
//   falling back to a system-installed binary only during unbundled local development;
// - runs isolated with a private HOME, no self-update, no skill installs, and no background resident;
// - provides both the structured OfficeCLI tools (inspect/edit/check/fill/reference) and the fallback
//   rendering, HTML/SVG export, and Excel formula recalculation when Microsoft Office is unavailable.

const fs = require('node:fs');
const fsp = require('node:fs/promises');
const os = require('node:os');
const path = require('node:path');
const util = require('./util.cjs');
const { OfficeError } = util;
const paths = require('./paths.cjs');
const ooxml = require('./ooxml.cjs');
const { rememberedVersion } = require('./engines.cjs');
const { t } = require('./i18n.cjs');
const bundled = require('../vendor/officecli.lock.json');

const OFFICE_EXTS = ['.docx', '.xlsx', '.pptx'];
const MAX_OUTPUT_CHARS = 80000;
const PNG_MAGIC = Buffer.from([0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a]);
const win = process.platform === 'win32';

// ----------------------------------------------------------------------------- places

/** The plugin's data folder holds the private HOME. The executable lives in the package. */
function dataDir() {
  if (process.env.OFFICE_KIT_TEST_ROOT) return path.join(process.env.OFFICE_KIT_TEST_ROOT, 'officecli');
  const home = os.homedir();
  if (process.platform === 'darwin') return path.join(home, 'Library', 'Application Support', 'cindy-office-kit', 'officecli');
  if (win) return path.join(process.env.LOCALAPPDATA || path.join(home, 'AppData', 'Local'), 'cindy-office-kit', 'officecli');
  return path.join(home, '.local', 'share', 'cindy-office-kit', 'officecli');
}

// OfficeCLI takes screenshots with a Chrome-family browser, which it looks for on PATH before
// /Applications. Started with OfficeCLI's private HOME, Chrome looks for the macOS keychain there,
// finds none and asks the user to create one ("找不到用于储存 Chrome 的钥匙串"). A launcher named
// google-chrome, first on PATH, starts the real browser without the keychain and with a throwaway
// profile of its own, so neither the keychain nor the user's browser profile is touched.
const MAC_BROWSERS = [
  '/Applications/Google Chrome.app/Contents/MacOS/Google Chrome',
  '/Applications/Chromium.app/Contents/MacOS/Chromium',
  '/Applications/Microsoft Edge.app/Contents/MacOS/Microsoft Edge',
];
let launcherDir;
function browserLauncher() {
  if (process.platform !== 'darwin') return null;
  if (launcherDir !== undefined) return launcherDir;
  launcherDir = null;
  const browser = [...MAC_BROWSERS, ...MAC_BROWSERS.map((p) => path.join(os.homedir(), p))].find((p) => util.isFile(p));
  if (!browser) return null;
  try {
    const dir = path.join(dataDir(), 'bin');
    const profiles = path.join(dataDir(), 'browser-profiles');
    fs.mkdirSync(dir, { recursive: true });
    fs.mkdirSync(profiles, { recursive: true });
    const q = (text) => `'${String(text).replace(/'/g, `'\\''`)}'`;
    const script = [
      '#!/bin/sh',
      '# Written by the Cindy Office plugin: OfficeCLI screenshots without the macOS keychain.',
      `profile=$(/usr/bin/mktemp -d ${q(path.join(profiles, 'run-XXXXXX'))}) || exit 1`,
      `${q(browser)} --use-mock-keychain --password-store=basic --user-data-dir="$profile" --no-first-run --no-default-browser-check "$@"`,
      'code=$?',
      '/bin/rm -rf "$profile"',
      'exit $code',
      '',
    ].join('\n');
    const file = path.join(dir, 'google-chrome');
    let current = null;
    try { current = fs.readFileSync(file, 'utf8'); } catch { /* first use */ }
    if (current !== script) {
      const tmp = `${file}.${util.randomId(4)}.tmp`;
      fs.writeFileSync(tmp, script, { mode: 0o755 });
      fs.renameSync(tmp, file);
    }
    fs.chmodSync(file, 0o755);
    launcherDir = dir;
  } catch { /* screenshots fall back to OfficeCLI's own browser lookup */ }
  return launcherDir;
}

/** Environment for every OfficeCLI run: nothing outside the plugin's folder changes. */
function runEnv() {
  const home = path.join(dataDir(), 'home');
  fs.mkdirSync(home, { recursive: true });
  const launcher = browserLauncher();
  return {
    ...process.env,
    ...(launcher ? { PATH: [launcher, process.env.PATH || '/usr/bin:/bin'].join(path.delimiter) } : {}),
    HOME: home,
    OFFICECLI_SKIP_UPDATE: '1',
    OFFICECLI_NO_AUTO_INSTALL: '1',
    OFFICECLI_NO_AUTO_RESIDENT: '1',
    DOTNET_CLI_TELEMETRY_OPTOUT: '1',
  };
}

// --------------------------------------------------------------------------- detection

// Only the common platforms carry OfficeCLI in the package (Linux x64, macOS Apple silicon,
// Windows x64): each binary adds about 12 MB to it. Elsewhere the user installs OfficeCLI from its
// official release page and picks it in the plugin's settings, where it is checked before use.
const MIN_VERSION = '1.0.164';
const RELEASES_URL = 'https://github.com/iOfficeAI/OfficeCLI/releases';

/** The release file name OfficeCLI publishes for a platform (bundled or not), or null. */
function releaseAssetName(plat = process.platform, arch = process.arch) {
  const osTag = { darwin: 'mac', linux: 'linux', win32: 'win' }[plat];
  if (!osTag || !['x64', 'arm64'].includes(arch)) return null;
  return `officecli-${osTag}-${arch}${plat === 'win32' ? '.exe' : ''}`;
}

function bundledAssetName(plat = process.platform, arch = process.arch) {
  const name = releaseAssetName(plat, arch);
  if (name && Object.hasOwn(bundled.assets, name)) return name;
  // Windows on Arm runs x64 programs (emulated, slower): the x64 build stands in.
  if (plat === 'win32' && arch === 'arm64' && Object.hasOwn(bundled.assets, 'officecli-win-x64.exe')) return 'officecli-win-x64.exe';
  return null;
}

function bundledExecutable(plat = process.platform, arch = process.arch) {
  const name = bundledAssetName(plat, arch);
  return name ? path.join(__dirname, '..', 'vendor', 'officecli', name) : null;
}

/** Places a user may have put OfficeCLI: PATH, the usual program folders, Downloads (release name). */
function systemCandidates() {
  const names = [win ? 'officecli.exe' : 'officecli', releaseAssetName()].filter(Boolean);
  const home = os.homedir();
  const dirs = (process.env.PATH || process.env.Path || '').split(path.delimiter)
    .map((dir) => (win ? dir.replace(/^"(.*)"$/, '$1') : dir))
    .filter((dir) => path.isAbsolute(dir));
  if (win) {
    const local = process.env.LOCALAPPDATA || path.join(home, 'AppData', 'Local');
    dirs.push(path.join(local, 'OfficeCLI'), path.join(local, 'Programs', 'OfficeCLI'));
  } else {
    dirs.push('/opt/homebrew/bin', '/usr/local/bin', path.join(home, '.local', 'bin'), path.join(home, 'bin'));
  }
  dirs.push(path.join(home, 'Downloads'));
  return [...new Set(dirs)].flatMap((dir) => names.map((name) => path.join(dir, name)));
}

/** `officecli --version`, run once per binary and remembered across worker restarts. */
function probeVersion(file) {
  return rememberedVersion(file, async () => {
    try {
      const r = await util.run(file, ['--version'], { env: runEnv(), timeoutMs: 20000 });
      const m = `${r.stdout}\n${r.stderr}`.match(/(\d+\.\d+\.\d+)/);
      return r.code === 0 && m ? m[1] : null;
    } catch { return null; }
  });
}

function versionAtLeast(version, min) {
  const a = String(version || '').split('.').map(Number);
  const b = String(min).split('.').map(Number);
  for (let i = 0; i < 3; i++) {
    if ((a[i] || 0) !== (b[i] || 0)) return (a[i] || 0) > (b[i] || 0);
  }
  return true;
}

// ------------------------------------------------------------ the user's own OfficeCLI
// Saved in the plugin's data folder: { path, version, size, mtimeMs } of a binary that passed the
// check. A binary changed since (updated, replaced) is checked again before it is used.
const settingsFile = () => path.join(dataDir(), 'settings.json');
function readChosen() {
  try {
    const saved = JSON.parse(fs.readFileSync(settingsFile(), 'utf8'));
    return saved && typeof saved.path === 'string' && path.isAbsolute(saved.path) ? saved : null;
  } catch { return null; }
}
async function writeChosen(value) {
  await fsp.mkdir(dataDir(), { recursive: true });
  const tmp = `${settingsFile()}.${util.randomId(4)}.tmp`;
  await fsp.writeFile(tmp, JSON.stringify(value || {}));
  await fsp.rename(tmp, settingsFile());
}

/**
 * Check that `file` is an OfficeCLI this plugin can use: an executable file, version MIN_VERSION
 * or later, and able to create a deck, add a slide, count it and draw it (in a scratch folder).
 * Returns { ok, version, steps: [{ step, ok, detail }], problem }.
 */
async function verifyBinary(file) {
  const steps = [];
  const fail = (step, detail) => { steps.push({ step, ok: false, detail }); return { ok: false, steps, problem: step, detail }; };
  const pass = (step, detail) => steps.push({ step, ok: true, ...(detail ? { detail } : {}) });
  if (typeof file !== 'string' || !path.isAbsolute(file.trim())) return fail('path', t('ocPickAbsolute'));
  file = file.trim();
  let stat;
  try { stat = await fsp.stat(file); } catch { return fail('path', t('ocPickMissing')); }
  if (!stat.isFile()) return fail('path', t('ocPickNotFile'));
  if (!win && !util.isExecutable(file)) return fail('path', t('ocPickNotExecutable', cleanLog(file)));
  pass('path');
  let version = null;
  try {
    const r = await util.run(file, ['--version'], { env: runEnv(), timeoutMs: 20000 });
    const m = `${r.stdout}\n${r.stderr}`.match(/(\d+\.\d+\.\d+)/);
    version = r.code === 0 && m ? m[1] : null;
    if (!version) return fail('version', t('ocPickNoVersion', cleanLog((r.stderr || r.stdout || '').trim().split('\n').pop() || '')));
  } catch (error) {
    return fail('version', t('ocPickNoRun', cleanLog(error && error.message || error)));
  }
  if (!versionAtLeast(version, MIN_VERSION)) return fail('version', t('ocPickTooOld', version, MIN_VERSION));
  pass('version', version);
  const scratch = await util.makeTempDir(paths.dirs().work, 'oc-check-');
  try {
    const deck = path.join(scratch, 'check.pptx');
    const found = { path: file, version };
    const step = async (name, args, accept) => {
      const r = await runCli(found, args, { cwd: scratch, timeoutMs: 60000 });
      const env = envelope(r);
      if (env.success === false || !accept(env)) {
        const err = env.error || {};
        const detail = typeof err === 'string' ? err : err.error || env.message || env.text || '';
        throw Object.assign(new Error(util.engineErrorText(detail, engineContexts.get(env)).slice(0, 240)), { step: name });
      }
    };
    await step('create', ['create', deck, '--locale', 'en-US', '--json'], () => util.isFile(deck));
    await step('edit', ['add', deck, '/', '--type', 'slide', '--json'], () => true);
    await step('read', ['view', deck, 'stats', '--json'], (env) => Number(env.data && env.data.slides) === 1);
    await step('draw', ['view', deck, 'svg', '--page', '1', '--json'], (env) => typeof env.data === 'string' && env.data.trim().startsWith('<svg'));
    pass('run');
  } catch (error) {
    return fail(error.step ? `run-${error.step}` : 'run', t('ocPickRunFailed', error.message || ''));
  } finally {
    await util.removeQuietly(scratch);
  }
  return { ok: true, version, steps };
}

/** The chosen binary when it is still the one that passed the check (or passes it again). */
async function chosenBinary() {
  const saved = readChosen();
  if (!saved) return null;
  let stat;
  try { stat = await fsp.stat(saved.path); } catch { return { saved, problem: t('ocPickMissing') }; }
  if (stat.size === saved.size && stat.mtimeMs === saved.mtimeMs && saved.version) {
    return { saved, found: { path: saved.path, version: saved.version, source: 'custom' } };
  }
  const check = await verifyBinary(saved.path);
  if (!check.ok) return { saved, problem: check.detail };
  await writeChosen({ path: saved.path, version: check.version, size: stat.size, mtimeMs: stat.mtimeMs }).catch(() => {});
  return { saved, found: { path: saved.path, version: check.version, source: 'custom' } };
}

let detected = null;
let detectedAt = 0;
let chosenProblem = null;
/** Locate OfficeCLI: the one the user chose in settings, else the bundled one, else one on this computer. */
async function detect(force) {
  if (!force && detected !== null && Date.now() - detectedAt < 30000) return detected;
  let found = false;
  chosenProblem = null;
  const chosen = await chosenBinary().catch(() => null);
  if (chosen && chosen.found) found = chosen.found;
  else if (chosen) chosenProblem = { path: chosen.saved.path, problem: chosen.problem };
  const packaged = bundledExecutable();
  if (!found && packaged && util.isExecutable(packaged)) {
    const version = await probeVersion(packaged);
    if (version) found = { path: packaged, version, source: 'bundled' };
  }
  if (!found) {
    for (const file of systemCandidates()) {
      if (!util.isExecutable(file)) continue;
      const version = await probeVersion(file);
      if (version && versionAtLeast(version, MIN_VERSION)) { found = { path: file, version, source: 'system' }; break; }
    }
  }
  detected = found;
  detectedAt = Date.now();
  return detected;
}

/** Settings: check a binary and, when it passes, use it from now on (path null: back to automatic). */
async function choose(params) {
  if (params.path === null || params.path === '') {
    await writeChosen({});
    await detect(true);
    return { result: { chosen: null, status: await status() } };
  }
  const check = await verifyBinary(params.path);
  if (check.ok && params.save !== false) {
    const file = params.path.trim();
    const stat = await fsp.stat(file);
    await writeChosen({ path: file, version: check.version, size: stat.size, mtimeMs: stat.mtimeMs });
    await detect(true);
  }
  return { result: { check, status: await status() } };
}

/** Settings: OfficeCLI binaries found in the usual places, for the user to pick from. */
async function candidates() {
  const list = [];
  const seen = new Set();
  for (const file of systemCandidates()) {
    if (seen.has(file) || !util.isFile(file)) continue;
    seen.add(file);
    list.push({ path: file, display: cleanLog(file), version: util.isExecutable(file) || win ? await probeVersion(file) : null });
  }
  return { result: { candidates: list.slice(0, 8) } };
}

function requireOfficeCli(found) {
  if (!found) {
    if (!bundledAssetName()) throw new OfficeError('OFFICECLI_UNAVAILABLE', t('ocMissingOwn'), t('ocMissingOwnHint', releaseAssetName() || 'officecli'));
    throw new OfficeError('OFFICECLI_UNAVAILABLE', t('ocMissing'), t('ocMissingHint'));
  }
  return found;
}

function cleanLog(text) {
  return util.engineErrorText(text).slice(0, 240);
}

// ----------------------------------------------------------------------------- running

const engineContexts = new WeakMap();
async function runCli(found, args, { cwd, timeoutMs = 120000, tick, source } = {}) {
  const env = runEnv();
  const r = await util.run(found.path, args, {
    env, cwd, timeoutMs, maxCapture: 8 * 1024 * 1024,
    onTick: tick ? () => tick(t('tickOfficeCliWorking')) : undefined,
  });
  if (r.timedOut) throw new OfficeError('ENGINE_TIMEOUT', t('ocTimeout', Math.round(timeoutMs / 1000)));
  const inputFile = args[1];
  const inputDisplay = source?.display && !path.isAbsolute(source.display) ? source.display : path.basename(source?.path || inputFile || '');
  const aliases = [[dataDir(), '~'], [env.HOME, '~'], [paths.dirs().temp, '.'], [found.path], [inputFile, inputDisplay]];
  for (const flag of ['-o', '--input', '--data']) {
    const index = args.indexOf(flag);
    if (index >= 0) aliases.push([args[index + 1]]);
  }
  engineContexts.set(r, { root: cwd, source, aliases });
  return r;
}

/** Parse OfficeCLI's --json envelope (stdout, or stderr when the command failed); otherwise plain text. */
function envelope(r) {
  const parsed = parseEnvelope(r);
  if (parsed && typeof parsed === 'object') engineContexts.set(parsed, engineContexts.get(r));
  return parsed;
}

function parseEnvelope(r) {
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
  return new OfficeError(err.code ? `OFFICECLI_${String(err.code).toUpperCase()}` : 'OFFICECLI_FAILED',
    util.engineErrorText(message, engineContexts.get(env)).slice(0, 600),
    err.suggestion ? util.engineErrorText(err.suggestion, engineContexts.get(env)).slice(0, 400) : t('ocDefaultHint'));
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
    throw new OfficeError('UNSUPPORTED_FORMAT', t('officeOnly', source.display, ext), t('officeOnlyHint'));
  }
  return source;
}

/** Read width and height from a PNG IHDR chunk, or null if the file is not a valid PNG. */
async function readPngSize(file) {
  try {
    const fh = await fsp.open(file, 'r');
    try {
      const header = Buffer.alloc(24);
      const { bytesRead } = await fh.read(header, 0, 24, 0);
      if (bytesRead < 24 || !header.subarray(0, 8).equals(PNG_MAGIC)) return null;
      const width = header.readUInt32BE(16);
      const height = header.readUInt32BE(20);
      if (!width || !height) return null;
      return { width, height };
    } finally {
      await fh.close();
    }
  } catch { return null; }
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
    if (!['outline', 'text', 'annotated', 'stats', 'issues'].includes(view)) throw new OfficeError('INVALID_ARGS', t('viewValues'));
    args = ['view', source.path, view, '--json'];
    if (Number.isInteger(params.start)) args.push('--start', String(params.start));
    if (Number.isInteger(params.end)) args.push('--end', String(params.end));
    args.push('--max-lines', String(Number.isInteger(params.maxLines) ? Math.min(Math.max(params.maxLines, 1), 2000) : 300));
    if (params.range) args.push('--range', String(params.range));
  }
  const r = await runCli(found, args, { cwd: source.root, tick, source });
  const env = envelope(r);
  if (env.success === false) throw failure(env, t('ocReadFailed'));
  const out = bound(env.data !== undefined ? env.data : env.text);
  return { result: { input: source.display, data: out.value, ...(out.truncated ? { truncated: true, note: t('noteOutputCut') } : {}) } };
}

const EDIT_COMMANDS = ['set', 'add', 'remove', 'move', 'swap', 'raw-set'];
const OP_FIELDS = new Set(['command', 'path', 'parent', 'type', 'props', 'to', 'index', 'after', 'before', 'path2', 'part', 'xpath', 'action', 'xml']);
const FILE_EXT = /\.(png|jpe?g|gif|svg|webp|bmp|tiff?|emf|wmf|ico|heic|mp4|mov|m4v|avi|wmv|webm|mkv|mp3|wav|m4a|aac|ogg|flac|glb|gltf|pdf|docx?|xlsx?|pptx?|csv|tsv|json|txt|bin|zip)$/i;

function checkFileProps(op, root, index) {
  for (const [key, value] of Object.entries(op.props || {})) {
    if (typeof value !== 'string') continue;
    if (/^file:/i.test(value)) throw new OfficeError('PATH_NOT_ALLOWED', t('fileUrl', index, key));
    if (/^[a-z][a-z0-9+.-]*:\/\//i.test(value) || /^data:/i.test(value) || !FILE_EXT.test(value.trim())) continue;
    const resolved = path.resolve(root, value.trim().replace(/^~(?=$|[\\/])/, os.homedir()));
    const real = paths.realpath(resolved) || resolved;
    if (!paths.isInside(real, root)) {
      throw new OfficeError('PATH_NOT_ALLOWED', t('propOutside', index, key, value), t('copyFirstHint'));
    }
  }
}

function checkOperations(operations, root) {
  if (!Array.isArray(operations) || !operations.length || operations.length > 200) {
    throw new OfficeError('INVALID_ARGS', t('opsArray'));
  }
  return operations.map((op, i) => {
    if (!op || typeof op !== 'object' || Array.isArray(op)) throw new OfficeError('INVALID_ARGS', t('opObject', i));
    if (!EDIT_COMMANDS.includes(op.command)) throw new OfficeError('INVALID_ARGS', t('opCommand', i, EDIT_COMMANDS.join(', ')));
    if (op.props !== undefined && (!op.props || typeof op.props !== 'object' || Array.isArray(op.props))) throw new OfficeError('INVALID_ARGS', t('opProps', i));
    const unknown = Object.keys(op).filter((key) => !OP_FIELDS.has(key));
    if (unknown.length) throw new OfficeError('INVALID_ARGS', t('opUnknown', i, unknown.join(', ')), t('opAllowed', [...OP_FIELDS].join(', ')));
    const clean = {};
    for (const key of OP_FIELDS) {
      if (key === 'props' || op[key] === undefined || op[key] === null) continue;
      if (key === 'index' ? !Number.isInteger(op[key]) || op[key] < 0 : typeof op[key] !== 'string') {
        throw new OfficeError('INVALID_ARGS', key === 'index' ? t('opInteger', i, key) : t('opString', i, key));
      }
      clean[key] = op[key];
    }
    const props = {};
    for (const [k, v] of Object.entries(op.props || {})) {
      if (v === null || typeof v === 'object') throw new OfficeError('INVALID_ARGS', t('opPropScalar', i, k));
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
  paths.assertTaskWritable(ctx, 'readOnlyEdit');
  const found = requireOfficeCli(await detect());
  const create = params.create === true;
  const source = create ? paths.resolveNewFile(params.input, ctx, OFFICE_EXTS) : officeSource(params.input, ctx);
  if (create && source.exists && !params.overwrite) {
    throw new OfficeError('OUTPUT_EXISTS', t('alreadyExists', source.display), t('createExistsHint'));
  }
  const ops = checkOperations(params.operations, source.root);
  let target = { path: source.path, display: source.display, inPlace: !create };
  if (params.output) {
    const out = paths.resolveNewFile(params.output, ctx, [path.extname(source.path).toLowerCase()]);
    if (out.path === source.path) throw new OfficeError('INVALID_ARGS', t('outputIsInputEdit'));
    if (out.exists && !params.overwrite) throw new OfficeError('OUTPUT_EXISTS', t('alreadyExists', out.display), t('chooseAnotherOutputHint'));
    target = { path: out.path, display: out.display, inPlace: false };
  }

  const scratch = await util.makeTempDir(paths.dirs().work, 'edit-');
  try {
    const ext = path.extname(source.path).toLowerCase();
    const working = path.join(scratch, `document${ext}`);
    let before = null;
    if (create) {
      const made = envelope(await runCli(found, ['create', working, '--json'], { cwd: source.root, source }));
      if (made.success === false) throw failure(made, t('ocCreateFailed'));
    } else {
      await fsp.copyFile(source.path, working);
      before = await validationErrors(found, working, source.root);
    }
    const opsFile = path.join(scratch, 'operations.json');
    await fsp.writeFile(opsFile, JSON.stringify(ops));
    tick(t('tickApplying', ops.length));
    const env = envelope(await runCli(found, ['batch', working, '--input', opsFile, '--json'], { cwd: source.root, timeoutMs: 300000, tick, source }));
    const data = env.data || {};
    const results = Array.isArray(data.results) ? data.results.map((r) => ({
      index: r.index, success: r.success, ...(r.output ? { output: String(r.output).slice(0, 300) } : {}),
      ...(r.error ? { error: typeof r.error === 'string' ? r.error.slice(0, 400) : r.error } : {}),
      ...(r.suggestion ? { suggestion: String(r.suggestion).slice(0, 300) } : {}),
    })) : undefined;
    if (env.success === false || (data.summary && data.summary.failed > 0)) {
      const err = failure(env, t('ocRejected'));
      err.message = t('nothingChanged', err.message) + (results ? t('failedResults', util.engineErrorText(JSON.stringify(results.filter((r) => !r.success)), engineContexts.get(env)).slice(0, 1500)) : '');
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
    if (after !== null && before !== null && after > before) notes.push(t('noteValidationRose', before, after));
    if (backup) notes.push(t('noteBackupKept'));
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
  tick(t('tickValidating'));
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
      ...(issues ? {} : { issuesError: String((issuesEnv.error && (issuesEnv.error.error || issuesEnv.error)) || issuesEnv.text || t('issueCheckFailed')).slice(0, 300) }),
    },
  };
}

async function fill(params, tick) {
  const ctx = params.ctx || {};
  paths.assertTaskWritable(ctx, 'readOnlyWrite');
  const found = requireOfficeCli(await detect());
  const template = officeSource(params.template, ctx);
  const ext = path.extname(template.path).toLowerCase();
  const out = paths.resolveNewFile(params.output, ctx, [ext]);
  if (out.path === template.path) throw new OfficeError('INVALID_ARGS', t('outputDiffersTemplate'));
  if (out.exists && !params.overwrite) throw new OfficeError('OUTPUT_EXISTS', t('alreadyExists', out.display), t('chooseAnotherOutputHint'));
  if (!params.data || typeof params.data !== 'object' || Array.isArray(params.data)) throw new OfficeError('INVALID_ARGS', t('dataObject'));
  const scratch = await util.makeTempDir(paths.dirs().work, 'fill-');
  try {
    const dataFile = path.join(scratch, 'data.json');
    await fsp.writeFile(dataFile, JSON.stringify(params.data));
    const produced = path.join(scratch, `filled${ext}`);
    tick(t('tickFilling'));
    const env = envelope(await runCli(found, ['merge', template.path, produced, '--data', dataFile, '--json'], { cwd: template.root, timeoutMs: 120000, source: template }));
    if (env.success === false || !util.isFile(produced)) throw failure(env, t('ocFillFailed'));
    await util.publishFile(produced, out.path, Boolean(params.overwrite));
    const report = env.data && typeof env.data === 'object' ? { ...env.data } : env.data;
    if (report && typeof report === 'object') delete report.output;
    return { result: { template: template.display, output: out.display, report: typeof report === 'string' ? report.slice(0, 600) : report } };
  } finally {
    await util.removeQuietly(scratch);
  }
}

async function reference(params) {
  const found = requireOfficeCli(await detect());
  const format = String(params.format || '');
  if (!['docx', 'xlsx', 'pptx'].includes(format)) throw new OfficeError('INVALID_ARGS', t('refFormat'));
  const args = ['help', format];
  if (params.command) {
    if (!/^[a-z-]{2,20}$/.test(params.command)) throw new OfficeError('INVALID_ARGS', t('refCommand'));
    args.push(params.command);
    if (params.element) {
      if (!/^[A-Za-z][A-Za-z0-9-]{0,40}$/.test(params.element)) throw new OfficeError('INVALID_ARGS', t('refElement'));
      args.push(params.element);
    }
  }
  const r = await runCli(found, args, { timeoutMs: 30000 });
  const text = (r.stdout || r.stderr || '').trim();
  if (!text) throw new OfficeError('OFFICECLI_FAILED', t('refNoHelp'));
  return { result: { topic: args.slice(1).join(' '), help: text.length > 40000 ? `${text.slice(0, 40000)}\n${t('refCut')}` : text } };
}

// ------------------------------------------------ fallback rendering, export & recalc

/** Export standalone HTML via `officecli view <file> html -o <outFile>`. */
async function viewHtml(file, outFile, { cwd, page, tick, source } = {}) {
  const found = requireOfficeCli(await detect());
  const args = ['view', file, 'html', '-o', outFile, '--json'];
  if (page !== undefined && page !== null) args.push('--page', String(page));
  const env = envelope(await runCli(found, args, { cwd, timeoutMs: 120000, tick, source }));
  if (env.success === false || !util.isFile(outFile)) throw failure(env, t('ocRenderFailed'));
  return { file: outFile, version: found.version };
}

// ------------------------------------------------ residents for the plugin's own copies
// Each OfficeCLI command reads the whole document again (about half a second for a large deck);
// a resident keeps it in memory, and a slide then takes about 0.2 s, several at once. Residents
// are only started for the copies the plugin prepares for its pictures (render copies), which
// nothing else reads or writes: a resident holds its file and writes it back. At most two run,
// each closed after a short idle time and when the worker exits (on its own, OfficeCLI keeps one
// for 12 minutes).
const RESIDENT_IDLE_MS = 45 * 1000;
const MAX_RESIDENTS = 2;
const residents = new Map(); // file -> { ready: Promise<boolean>, timer, found }

function residentAllowed(file) {
  const root = path.join(paths.dirs().temp, 'render-copies');
  const rel = path.relative(root, file);
  return Boolean(rel) && !rel.startsWith('..') && !path.isAbsolute(rel) && !rel.includes(path.sep);
}

function closeResident(file) {
  const resident = residents.get(file);
  if (!resident) return;
  residents.delete(file);
  clearTimeout(resident.timer);
  resident.ready.then((open) => (open ? runCli(resident.found, ['close', file, '--json'], { timeoutMs: 30000 }) : null)).catch(() => {});
}

function idleLater(file, resident) {
  clearTimeout(resident.timer);
  resident.timer = setTimeout(() => {
    if (residents.get(file) !== resident) return;
    if (resident.busy > 0) idleLater(file, resident);
    else closeResident(file);
  }, RESIDENT_IDLE_MS);
  if (resident.timer.unref) resident.timer.unref();
}

/** Run `command` with `file` kept in a resident when it is a render copy (otherwise as is). */
async function withResident(found, file, command) {
  if (!residentAllowed(file)) return command();
  let resident = residents.get(file);
  if (!resident) {
    while (residents.size >= MAX_RESIDENTS) {
      const [oldest, other] = residents.entries().next().value;
      if (other.busy > 0) break;
      closeResident(oldest);
    }
    resident = { found, timer: null, busy: 0 };
    resident.ready = runCli(found, ['open', file, '--json'], { timeoutMs: 30000 })
      .then((r) => envelope(r).success !== false).catch(() => false);
    residents.set(file, resident);
  }
  resident.busy++;
  try {
    await resident.ready;
    return await command();
  } finally {
    resident.busy--;
    idleLater(file, resident);
  }
}

process.once('exit', () => {
  for (const [file, resident] of residents) {
    try { require('node:child_process').spawnSync(resident.found.path, ['close', file, '--json'], { env: runEnv(), timeout: 5000, stdio: 'ignore' }); } catch { /* it exits on its own */ }
  }
  residents.clear();
});

/** Render one .pptx slide to an SVG string (fast, no browser required). */
async function viewSvg(file, page, { cwd, tick, source } = {}) {
  const found = requireOfficeCli(await detect());
  const args = ['view', file, 'svg', '--page', String(page), '--json'];
  const env = envelope(await withResident(found, file, () => runCli(found, args, { cwd, timeoutMs: 60000, tick, source })));
  const svg = typeof env.data === 'string' ? env.data : typeof env.text === 'string' ? env.text : '';
  if (env.success === false || !svg.trim().startsWith('<svg')) {
    throw failure(env, t('ocRenderFailed'));
  }
  const width = Number((svg.match(/\bwidth="(\d+(?:\.\d+)?)"/) || [])[1]) || 1920;
  const height = Number((svg.match(/\bheight="(\d+(?:\.\d+)?)"/) || [])[1]) || 1080;
  return { svg, width: Math.round(width), height: Math.round(height), version: found.version };
}

/**
 * Page count and labels for modern Office files when Microsoft Office is unavailable.
 * Returns { pageCount, labels, version }.
 */
// Page counts by content: each page of a preview asks, and OfficeCLI reads the whole file to
// answer (about a second for a large deck, longer for a long Word document).
const knownInfo = new Map();
async function documentInfo(file, family, { cwd, tick, source } = {}) {
  const found = requireOfficeCli(await detect());
  const key = `${await util.sha256File(file)}|${family}|${found.version}`;
  if (knownInfo.has(key)) return knownInfo.get(key);
  const info = await util.shared(`oc-info|${key}`, (progress) => readDocumentInfo(found, file, family, { cwd, tick: progress, source }), tick);
  if (knownInfo.size >= 100) knownInfo.delete(knownInfo.keys().next().value);
  knownInfo.set(key, info);
  return info;
}

async function readDocumentInfo(found, file, family, { cwd, tick, source } = {}) {
  if (family === 'impress') {
    const env = envelope(await withResident(found, file, () => runCli(found, ['view', file, 'stats', '--json'], { cwd, timeoutMs: 60000, tick, source })));
    if (env.success === false || !env.data) throw failure(env, t('ocReadFailed'));
    const count = Number(env.data.slides) || 0;
    return { pageCount: count, labels: null, version: found.version };
  }
  if (family === 'calc') {
    const sheets = await ooxml.workbookSheets(file).catch(() => []);
    const visible = sheets.filter((s) => !s.hidden).map((s) => s.name);
    return { pageCount: visible.length || 1, labels: visible.length ? visible : null, version: found.version };
  }
  // Word (.docx): inspect rendered HTML page wrappers as a fast baseline; screenshot calls refine if paginated.
  const scratch = await util.makeTempDir(paths.dirs().work, 'oc-pages-');
  try {
    const htmlFile = path.join(scratch, 'doc.html');
    await viewHtml(file, htmlFile, { cwd, tick, source });
    const html = await fsp.readFile(htmlFile, 'utf8');
    let maxPage = 0;
    for (const m of html.matchAll(/data-page="(\d+)"/g)) {
      const n = Number(m[1]);
      if (n > maxPage) maxPage = n;
    }
    return { pageCount: maxPage || 1, labels: null, version: found.version };
  } finally {
    await util.removeQuietly(scratch);
  }
}

/**
 * Render one page/slide/sheet to a PNG via `officecli view <file> screenshot`.
 * Tolerates a headless-browser teardown warning when OfficeCLI already wrote a valid PNG.
 */
async function renderScreenshot(file, family, outFile, { cwd, page, range, width = 1600, height = 1200, tick, source } = {}) {
  const found = requireOfficeCli(await detect());
  const args = ['view', file, 'screenshot', '-o', outFile, '--render', 'html',
    '--screenshot-width', String(width), '--screenshot-height', String(height), '--json'];
  if (family === 'calc') {
    if (range) args.push('--range', String(range));
  } else if (page !== undefined && page !== null) {
    args.push('--page', String(page));
  }
  const r = await runCli(found, args, { cwd, timeoutMs: 120000, tick, source });
  const env = envelope(r);
  const size = await readPngSize(outFile);
  if (size) {
    return { file: outFile, width: size.width, height: size.height, version: found.version };
  }
  const errMsg = String((env.error && env.error.error) || env.message || env.text || '');
  const totalMatch = errMsg.match(/total (?:pages|slides):\s*(\d+)/i);
  const err = failure(env, t('ocRenderFailed'));
  if (totalMatch) err.totalPages = Number(totalMatch[1]);
  throw err;
}

/**
 * Recalculate every formula of an .xlsx workbook with OfficeCLI by rewriting formulas in batches
 * so OfficeCLI's built-in evaluator refreshes the cached <v> values on disk.
 */
async function recalculateWorkbook(sourcePath, { cwd, tick, source } = {}) {
  const found = requireOfficeCli(await detect());
  const ext = path.extname(sourcePath).toLowerCase();
  if (ext !== '.xlsx') {
    throw new OfficeError('UNSUPPORTED_FORMAT', t('ocRecalcOnlyXlsx', ext), t('ocRecalcOnlyXlsxHint'));
  }
  const work = await util.makeTempDir(paths.dirs().work, 'oc-recalc-');
  try {
    const working = path.join(work, 'workbook.xlsx');
    await fsp.copyFile(sourcePath, working);
    const formulas = await ooxml.workbookFormulas(working);
    const CHUNK = 150;
    for (let i = 0; i < formulas.length; i += CHUNK) {
      const slice = formulas.slice(i, i + CHUNK);
      const ops = slice.map((item) => ({
        command: 'set',
        path: `/${item.sheet}/${item.cell}`,
        props: { formula: item.formula.startsWith('=') ? item.formula : `=${item.formula}` },
      }));
      const opsFile = path.join(work, `recalc-${i}.json`);
      await fsp.writeFile(opsFile, JSON.stringify(ops));
      if (tick) tick(t('tickRecalculating'));
      const env = envelope(await runCli(found, ['batch', working, '--input', opsFile, '--json'], { cwd, timeoutMs: 300000, tick, source: source || { path: sourcePath, root: cwd } }));
      const data = env.data || {};
      if (env.success === false || (data.summary && data.summary.failed > 0)) {
        throw failure(env, t('ocRecalcFailed'));
      }
    }
    return { work, files: [working], version: found.version };
  } catch (error) {
    await util.removeQuietly(work);
    throw error;
  }
}

async function status() {
  const found = await detect(true);
  const saved = readChosen();
  const platform = {
    os: process.platform, arch: process.arch, asset: releaseAssetName(),
    bundled: Boolean(bundledAssetName()), emulated: Boolean(bundledAssetName()) && bundledAssetName() !== releaseAssetName(),
  };
  const common = {
    platform, minVersion: MIN_VERSION, releasesUrl: RELEASES_URL,
    chosen: saved ? { path: saved.path, display: cleanLog(saved.path), ...(chosenProblem && chosenProblem.path === saved.path ? { problem: chosenProblem.problem } : {}) } : null,
  };
  return found
    ? { available: true, version: found.version, path: cleanLog(found.path), source: found.source, ...common }
    : { available: false, bundledVersion: bundled.version, install: t(platform.bundled ? 'ocInstallHint' : 'ocInstallOwnHint', releaseAssetName() || 'officecli'), ...common };
}

module.exports = {
  residentAllowed,
  verifyBinary,
  choose,
  candidates,
  releaseAssetName,
  versionAtLeast,
  MIN_VERSION,
  browserLauncher,
  inspect,
  edit,
  check,
  fill,
  reference,
  status,
  detect,
  viewHtml,
  viewSvg,
  documentInfo,
  renderScreenshot,
  recalculateWorkbook,
  bundledAssetName,
  bundledExecutable,
  readPngSize,
};
