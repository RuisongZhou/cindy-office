'use strict';
// OfficeCLI (https://github.com/iOfficeAI/OfficeCLI, Apache-2.0) integration:
// - finds an OfficeCLI the user installed themselves (Homebrew, Scoop, npm, the official script…);
//   the plugin never downloads, installs or updates it;
// - runs it without side effects: no self-update, no skill installs into other agents,
//   no background "resident" processes, and its HOME redirected into the plugin's folder.

const fs = require('node:fs');
const fsp = require('node:fs/promises');
const os = require('node:os');
const path = require('node:path');
const util = require('./util.cjs');
const { OfficeError } = util;
const paths = require('./paths.cjs');
const { rememberedVersion } = require('./engines.cjs');
const { t } = require('./i18n.cjs');

const OFFICE_EXTS = ['.docx', '.xlsx', '.pptx'];
const MAX_OUTPUT_CHARS = 80000;
const win = process.platform === 'win32';

// ----------------------------------------------------------------------------- places

/** The plugin's own folder: only holds the HOME OfficeCLI runs with, never a program. */
function dataDir() {
  if (process.env.OFFICE_KIT_TEST_ROOT) return path.join(process.env.OFFICE_KIT_TEST_ROOT, 'officecli');
  const home = os.homedir();
  if (process.platform === 'darwin') return path.join(home, 'Library', 'Application Support', 'cindy-office-kit', 'officecli');
  if (win) return path.join(process.env.LOCALAPPDATA || path.join(home, 'AppData', 'Local'), 'cindy-office-kit', 'officecli');
  return path.join(home, '.local', 'share', 'cindy-office-kit', 'officecli');
}

/** Environment for every OfficeCLI run: nothing outside the plugin's folder changes. */
function runEnv() {
  const home = path.join(dataDir(), 'home');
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
  const name = win ? 'officecli.exe' : 'officecli';
  const home = os.homedir();
  const dirs = (process.env.PATH || process.env.Path || '').split(path.delimiter)
    .map((dir) => win ? dir.replace(/^"(.*)"$/, '$1') : dir)
    .filter((dir) => path.isAbsolute(dir));
  // The running app's PATH may predate the official installer. Also check its
  // per-user destination directly so a settings refresh works without a restart.
  if (win) {
    const local = process.env.LOCALAPPDATA || path.join(home, 'AppData', 'Local');
    dirs.push(path.join(local, 'OfficeCLI'), path.join(local, 'Programs', 'OfficeCLI'));
  } else {
    dirs.push('/opt/homebrew/bin', '/usr/local/bin', path.join(home, '.local', 'bin'), path.join(home, 'bin'));
  }
  return [...new Set(dirs)].map((dir) => path.join(dir, name));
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

let detected = null;
let detectedAt = 0;
/** The OfficeCLI the user installed. */
async function detect(force) {
  if (!force && detected !== null && Date.now() - detectedAt < 30000) return detected;
  let found = false;
  const candidates = pathCandidates().map((file) => ({ file, source: 'system' }));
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
    throw new OfficeError('OFFICECLI_UNAVAILABLE', t('ocMissing'), t('ocMissingHint'));
  }
  return found;
}

function cleanLog(text) {
  const home = os.homedir();
  return String(text).replace(new RegExp(home.replace(/[.*+?^${}()|[\]\\]/g, '\\$&'), 'g'), '~').slice(0, 240);
}

// ----------------------------------------------------------------------------- running

async function runCli(found, args, { cwd, timeoutMs = 120000, tick } = {}) {
  const r = await util.run(found.path, args, { env: runEnv(), cwd, timeoutMs, maxCapture: 8 * 1024 * 1024, onTick: tick ? () => tick(t('tickOfficeCliWorking')) : undefined });
  if (r.timedOut) throw new OfficeError('ENGINE_TIMEOUT', t('ocTimeout', Math.round(timeoutMs / 1000)));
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
    err.suggestion ? String(err.suggestion).slice(0, 400) : t('ocDefaultHint'));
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
  const r = await runCli(found, args, { cwd: source.root, tick });
  const env = envelope(r);
  if (env.success === false) throw failure(env, t('ocReadFailed'));
  const out = bound(env.data !== undefined ? env.data : env.text);
  return { result: { input: source.display, data: out.value, ...(out.truncated ? { truncated: true, note: t('noteOutputCut') } : {}) } };
}

const EDIT_COMMANDS = ['set', 'add', 'remove', 'move', 'swap', 'raw-set'];
const OP_FIELDS = new Set(['command', 'path', 'parent', 'type', 'props', 'to', 'index', 'after', 'before', 'path2', 'part', 'xpath', 'action', 'xml']);
// A prop value that names a local file (picture, media, OLE object, data file…) must stay inside
// the working folder. Detected by file extension so cell ranges like /Sheet1/A1:B5 pass untouched.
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
  if (ctx.readOnly) throw new OfficeError('READ_ONLY_TASK', t('readOnlyEdit'), t('readOnlyEditHint'));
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
      const made = envelope(await runCli(found, ['create', working, '--json'], { cwd: source.root }));
      if (made.success === false) throw failure(made, t('ocCreateFailed'));
    } else {
      await fsp.copyFile(source.path, working);
      before = await validationErrors(found, working, source.root);
    }
    const opsFile = path.join(scratch, 'operations.json');
    await fsp.writeFile(opsFile, JSON.stringify(ops));
    tick(t('tickApplying', ops.length));
    const env = envelope(await runCli(found, ['batch', working, '--input', opsFile, '--json'], { cwd: source.root, timeoutMs: 300000, tick }));
    const data = env.data || {};
    const results = Array.isArray(data.results) ? data.results.map((r) => ({
      index: r.index, success: r.success, ...(r.output ? { output: String(r.output).slice(0, 300) } : {}),
      ...(r.error ? { error: typeof r.error === 'string' ? r.error.slice(0, 400) : r.error } : {}),
      ...(r.suggestion ? { suggestion: String(r.suggestion).slice(0, 300) } : {}),
    })) : undefined;
    if (env.success === false || (data.summary && data.summary.failed > 0)) {
      const err = failure(env, t('ocRejected'));
      err.message = t('nothingChanged', err.message) + (results ? t('failedResults', JSON.stringify(results.filter((r) => !r.success)).slice(0, 1500)) : '');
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
  if (ctx.readOnly) throw new OfficeError('READ_ONLY_TASK', t('readOnlyWrite'), t('readOnlyEditHint'));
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
    const env = envelope(await runCli(found, ['merge', template.path, produced, '--data', dataFile, '--json'], { cwd: template.root, timeoutMs: 120000 }));
    if (env.success === false || !util.isFile(produced)) throw failure(env, t('ocFillFailed'));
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

async function status() {
  const found = await detect(true);
  return found
    ? { available: true, version: found.version, path: cleanLog(found.path), source: found.source }
    : { available: false, install: t('ocInstallHint') };
}

module.exports = { inspect, edit, check, fill, reference, status };
