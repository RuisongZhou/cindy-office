'use strict';
// Microsoft Office for Mac as the renderer of record. Word, Excel and PowerPoint export PDFs,
// save their own formats and recalculate workbooks, so pages look as they do in Office.
//
// - Driven with AppleScript (osascript). macOS asks once per app whether Cindy may control it.
// - Each file is copied, under a unique name, into a private folder inside Office's shared group
//   container, which the sandboxed Office apps can read and write without asking for file
//   access. Nothing is written next to the user's file and the copy is removed afterwards.
// - While a copy is open, alerts are suppressed and macros are force-disabled; the app's previous
//   settings are restored afterwards.
// - An app this plugin launched is quit again after two idle minutes, unless a document is open.
// - An app that is not allowed, does not respond or does not open the file (for example while
//   it shows a sign-in window) is skipped for ten minutes so callers fall back at once.

const fsp = require('node:fs/promises');
const os = require('node:os');
const path = require('node:path');
const util = require('./util.cjs');
const { OfficeError } = util;
const { rememberedVersion, pluginDirs } = require('./engines.cjs');
const { t } = require('./i18n.cjs');

const APPS = {
  word: { bundle: 'com.microsoft.Word', app: 'Microsoft Word', label: 'Word', documents: 'documents' },
  excel: { bundle: 'com.microsoft.Excel', app: 'Microsoft Excel', label: 'Excel', documents: 'workbooks' },
  powerpoint: { bundle: 'com.microsoft.Powerpoint', app: 'Microsoft PowerPoint', label: 'PowerPoint', documents: 'presentations' },
};

// Files each app opens natively; OpenDocument, CSV and plain text stay with LibreOffice.
const APP_BY_EXT = {
  '.doc': 'word', '.docx': 'word', '.docm': 'word', '.dot': 'word', '.dotx': 'word', '.rtf': 'word',
  '.xls': 'excel', '.xlsx': 'excel', '.xlsm': 'excel', '.xlsb': 'excel', '.xlt': 'excel', '.xltx': 'excel',
  // Not .pptm: PowerPoint for Mac cannot be told by script to disable macros, and its macro prompt would block.
  '.ppt': 'powerpoint', '.pptx': 'powerpoint', '.pps': 'powerpoint', '.ppsx': 'powerpoint', '.pot': 'powerpoint', '.potx': 'powerpoint',
};

// Formats each app writes, as the AppleScript enumerator of its save command.
const SAVE_FORMATS = {
  word: { pdf: 'format PDF', docx: 'format document', doc: 'format document97', rtf: 'format rtf' },
  excel: { pdf: 'PDF file format', xlsx: 'Excel XML file format', xlsm: 'macro enabled XML file format', xls: 'Excel98to2004 file format' },
  powerpoint: { pdf: 'save as PDF', pptx: 'save as Open XML presentation', ppt: 'save as presentation' },
};

const OPEN_SECONDS = 45;
const FALLBACK_OPEN_SECONDS = 15;
const SAVE_SECONDS = 600;
const SKIP_MS = 10 * 60 * 1000;
const IDLE_QUIT_MS = 2 * 60 * 1000;
const OPEN_TIMEOUT = 9001; // our own AppleScript error number

// --------------------------------------------------------------------------- detection

function appDir(key) {
  for (const root of ['/Applications', path.join(os.homedir(), 'Applications')]) {
    const dir = path.join(root, `${APPS[key].app}.app`);
    if (util.isDir(dir)) return dir;
  }
  return null;
}

function appVersion(dir) {
  const plist = path.join(dir, 'Contents', 'Info.plist');
  return rememberedVersion(plist, async () => {
    try {
      const r = await util.run('/usr/bin/plutil', ['-extract', 'CFBundleShortVersionString', 'raw', '-o', '-', plist], { timeoutMs: 10000 });
      const version = r.stdout.trim();
      return r.code === 0 && /^\d+(\.\d+)*$/.test(version) ? version : null;
    } catch { return null; }
  });
}

/** Installed Office apps: { word: { path, version }, ... }, or null when there is none (or not macOS). */
async function detect() {
  if (process.platform !== 'darwin' || process.env.OFFICE_KIT_NO_MSOFFICE === '1') return null;
  const apps = {};
  for (const key of Object.keys(APPS)) {
    const dir = appDir(key);
    if (dir) apps[key] = { path: dir, version: await appVersion(dir) };
  }
  return Object.keys(apps).length ? apps : null;
}

const skipped = {}; // key -> { at, code, message }

function skipReason(key) {
  const s = skipped[key];
  if (s && Date.now() - s.at < SKIP_MS) return s;
  delete skipped[key];
  return null;
}

/**
 * The Office app that can handle `file` (and write `format`, when given), or null.
 * `{ key, label, version }`, or `{ skipped }` when it exists but recently failed.
 */
async function pick(file, format) {
  const key = APP_BY_EXT[path.extname(file).toLowerCase()];
  if (!key || (format && !SAVE_FORMATS[key][format])) return null;
  const apps = await detect();
  if (!apps || !apps[key]) return null;
  const label = APPS[key].label;
  const reason = skipReason(key);
  if (reason) return { key, label, version: apps[key].version, skipped: reason };
  return { key, label, version: apps[key].version };
}

function forget() {
  for (const key of Object.keys(skipped)) delete skipped[key];
}

async function status() {
  const apps = await detect();
  const out = { available: Boolean(apps), apps: {} };
  for (const key of Object.keys(APPS)) {
    const app = apps && apps[key];
    const reason = app && skipReason(key);
    out.apps[key] = app
      ? { installed: true, version: app.version, path: app.path, ...(reason ? { notResponding: reason.message } : {}) }
      : { installed: false };
  }
  return out;
}

// ------------------------------------------------------------------------- AppleScript

const quote = (text) => `"${String(text).replace(/\\/g, '\\\\').replace(/"/g, '\\"')}"`;

/** The script that opens argv[0] (named argv[1]), saves it as argv[2] and closes it. */
function scriptFor(key, format, recalc, openSeconds = OPEN_SECONDS) {
  const id = quote(APPS[key].bundle);
  const fmt = SAVE_FORMATS[key][format];
  const wait = (getter) => [
    '      set theDoc to missing value',
    `      repeat ${openSeconds * 4} times`,
    `        try`,
    `          set theDoc to ${getter} docName`,
    '          exit repeat',
    '        end try',
    '        delay 0.25',
    '      end repeat',
    `      if theDoc is missing value then error "not opened" number ${OPEN_TIMEOUT}`,
  ];
  const lines = ['on run argv', '  set inPath to item 1 of argv', '  set docName to item 2 of argv',
    '  set outPath to item 3 of argv', '  set outName to item 4 of argv', `  tell application id ${id}`];
  const quiet = { word: 'alerts none', excel: 'false' }[key];
  lines.push('    set oldAlerts to missing value', '    set oldSecurity to missing value');
  if (quiet) lines.push('    try', '      set oldAlerts to display alerts', `      set display alerts to ${quiet}`, '    end try');
  lines.push('    try', '      set oldSecurity to automation security', '      set automation security to msoAutomationSecurityForceDisable',
    '    on error', '      set oldSecurity to missing value', '    end try');
  if (key === 'word') {
    lines.push('    try',
      `      with timeout of ${openSeconds} seconds`, '        open (POSIX file inPath)', '      end timeout',
      ...wait('document'),
      `      with timeout of ${SAVE_SECONDS} seconds`,
      `        save as theDoc file name outPath file format ${fmt}`,
      '      end timeout');
  } else if (key === 'excel') {
    lines.push('    try',
      `      with timeout of ${openSeconds} seconds`,
      '        set theDoc to open workbook workbook file name inPath update links do not update links',
      '      end timeout');
    if (recalc) {
      // A full rebuild recalculates every open workbook; with the user's own workbooks open,
      // calculate this workbook's sheets instead (twice, for chains across sheets).
      lines.push('      if (count of workbooks) is 1 then',
        '        calculate full rebuild',
        '      else',
        '        repeat 2 times',
        '          repeat with sheetIndex from 1 to (count of worksheets of theDoc)',
        '            calculate worksheet sheetIndex of theDoc',
        '          end repeat',
        '        end repeat',
        '      end if');
    }
    lines.push(`      with timeout of ${SAVE_SECONDS} seconds`,
      `        save workbook as theDoc filename outPath file format ${fmt}`,
      '      end timeout');
  } else {
    lines.push('    try',
      `      with timeout of ${openSeconds} seconds`, '        open (POSIX file inPath)', '      end timeout',
      ...wait('presentation'),
      `      with timeout of ${SAVE_SECONDS} seconds`,
      `        save theDoc in (POSIX file outPath) as ${fmt}`,
      '      end timeout');
  }
  const getter = key === 'word' ? 'document' : key === 'excel' ? 'workbook' : 'presentation';
  const restore = [
    ...(quiet ? ['    if oldAlerts is not missing value then', '      try', '        set display alerts to oldAlerts', '      end try', '    end if'] : []),
    '    if oldSecurity is not missing value then', '      try', '        set automation security to oldSecurity', '      end try', '    end if',
  ];
  // Saving under a new name renames the open copy, so close it by either name.
  const closeIt = [
    `      try`, '        close theDoc saving no', '      on error',
    '        try', `          close ${getter} outName saving no`, '        end try',
    '      end try',
  ];
  lines.push(...closeIt,
    '    on error errText number errNumber',
    `      try`, `        close ${getter} docName saving no`, '      end try',
    ...restore.map((l) => `  ${l}`),
    '      error errText number errNumber',
    '    end try',
    ...restore,
    '  end tell',
    '  return "ok"',
    'end run');
  return lines;
}

function idleQuitScript(key) {
  const id = quote(APPS[key].bundle);
  return [
    `if application id ${id} is running then`,
    `  tell application id ${id}`,
    `    if (count of ${APPS[key].documents}) is 0 then quit saving no`,
    '  end tell',
    'end if',
  ];
}

const osaArgs = (lines, args) => [...lines.flatMap((line) => ['-e', line]), ...args];

/** The OfficeError for a failed run, and whether the app should be skipped for a while. */
function failureOf(key, result) {
  const label = APPS[key].label;
  const text = `${result.stderr || ''}\n${result.stdout || ''}`.trim();
  const number = Number((/\((-?\d+)\)\s*$/m.exec(text) || [])[1]);
  if (result.timedOut || number === -1712) {
    return { skip: true, error: new OfficeError('OFFICE_NOT_RESPONDING', t('msNoResponse', label), t('msWindowHint', label)) };
  }
  if (number === OPEN_TIMEOUT || number === -9074) { // -9074: PowerPoint refused to open while a start-up window is up
    return { skip: true, error: new OfficeError('OFFICE_NOT_RESPONDING', t('msNotOpened', label), t('msWindowHint', label)) };
  }
  if (number === -1743 || number === -1744) {
    return { skip: true, error: new OfficeError('OFFICE_NOT_ALLOWED', t('msNotAllowed', label), t('msNotAllowedHint', label)) };
  }
  const detail = text.replace(/^.*?execution error:\s*/s, '').replace(/\s*\(-?\d+\)\s*$/, '')
    .replace(/^[“"]?Microsoft [A-Za-z]+[”"]?\s*(遇到一个错误：|got an error:)\s*/, '').slice(0, 300);
  return { skip: false, error: new OfficeError('OFFICE_FAILED', t('msFailed', label, detail || String(result.code))) };
}

// ---------------------------------------------------------------- one app, one file at a time

const queues = {};
function inQueue(key, task) {
  const next = (queues[key] || Promise.resolve()).then(task, task);
  queues[key] = next.catch(() => {});
  return next;
}

const launchedByUs = {};
const idleTimers = {};

async function isRunning(key) {
  try { return (await util.run('/usr/bin/pgrep', ['-x', APPS[key].app], { timeoutMs: 5000 })).code === 0; } catch { return false; }
}

function scheduleIdleQuit(key) {
  clearTimeout(idleTimers[key]);
  if (!launchedByUs[key]) return;
  idleTimers[key] = setTimeout(() => {
    inQueue(key, async () => {
      if (!launchedByUs[key]) return;
      await util.run('/usr/bin/osascript', osaArgs(idleQuitScript(key), []), { timeoutMs: 20000 }).catch(() => null);
      if (!(await isRunning(key))) launchedByUs[key] = false;
    });
  }, IDLE_QUIT_MS);
  if (idleTimers[key].unref) idleTimers[key].unref();
}

function stagingRoot() {
  return path.join(os.homedir(), 'Library', 'Group Containers', 'UBF8T346G9.Office', 'cindy-office-kit');
}

/**
 * Candidate staging roots in preference order:
 * 1. Office's shared group container (no Office sandbox prompt; requires macOS Full Disk Access on newer macOS).
 * 2. The app's own sandbox container when it already exists (no Office sandbox prompt, often writable without FDA).
 * 3. Plugin cache and temp directories (always writable; if sandboxed Office cannot read there, we report a clear
 *    disk-access error so callers fall back to LibreOffice or show actionable guidance).
 */
function stagingCandidates(key, checkDir = util.isDir) {
  const list = [{ root: stagingRoot(), sandboxed: true }];
  const appData = path.join(os.homedir(), 'Library', 'Containers', APPS[key].bundle, 'Data');
  if (checkDir(appData)) {
    list.push({ root: path.join(appData, 'tmp', 'cindy-office-kit'), sandboxed: true });
  }
  const dirs = pluginDirs();
  list.push({ root: path.join(dirs.cache, 'ms-office'), sandboxed: false });
  list.push({ root: path.join(dirs.temp, 'ms-office'), sandboxed: false });
  return list;
}

const prunedRoots = new Set();
const isPermissionError = (error) => Boolean(error && (error.code === 'EPERM' || error.code === 'EACCES'));

function diskAccessError(label) {
  return new OfficeError('OFFICE_DISK_ACCESS', t('msDiskAccess', label), t('msDiskAccessHint'));
}

async function createStagingWork(key, label, ops = {}) {
  const makeDir = ops.makeTempDir || util.makeTempDir;
  const prune = ops.pruneOlderThan || util.pruneOlderThan;
  const candidates = ops.candidates || stagingCandidates(key);
  let sawPermissionError = false;
  for (const candidate of candidates) {
    if (!prunedRoots.has(candidate.root)) {
      prunedRoots.add(candidate.root);
      await Promise.resolve(prune(candidate.root, 3600 * 1000)).catch(() => {});
    }
    try {
      const work = await makeDir(candidate.root, 'job-');
      return { work, sandboxed: candidate.sandboxed, fellBack: sawPermissionError };
    } catch (error) {
      if (isPermissionError(error)) {
        sawPermissionError = true;
        continue;
      }
      throw error;
    }
  }
  const error = diskAccessError(label);
  skipped[key] = { at: Date.now(), code: error.code, message: error.message };
  throw error;
}

/**
 * Save `input` as `format` with the Office app `key`; `recalc` recalculates a workbook first.
 * Returns { work, files: [output] } like soffice.convert; the caller removes `work`.
 */
function save(key, input, format, { recalc = false, tick } = {}) {
  const label = APPS[key].label;
  return inQueue(key, async () => {
    clearTimeout(idleTimers[key]);
    const { work, sandboxed, fellBack } = await createStagingWork(key, label);
    if (!(await isRunning(key))) launchedByUs[key] = true;
    try {
      const id = util.randomId(6);
      const docName = `ck-${id}${path.extname(input).toLowerCase()}`;
      const outName = `ck-${id}-out.${format}`;
      await fsp.copyFile(input, path.join(work, docName));
      const outPath = path.join(work, outName);
      if (tick) tick(t('tickOffice', label));
      const openSeconds = sandboxed ? OPEN_SECONDS : FALLBACK_OPEN_SECONDS;
      const result = await util.run('/usr/bin/osascript',
        osaArgs(scriptFor(key, format, recalc, openSeconds), [path.join(work, docName), docName, outPath, outName]),
        { timeoutMs: (openSeconds + SAVE_SECONDS + 30) * 1000, onTick: tick ? () => tick(t('tickOfficeStill', label)) : undefined });
      if (result.code !== 0 || result.timedOut || !util.isFile(outPath)) {
        const { skip, error } = result.code === 0 && !result.timedOut
          ? { skip: false, error: new OfficeError('OFFICE_FAILED', t('msNoOutput', label)) }
          : failureOf(key, result);
        if (!sandboxed && fellBack && error.code !== 'OFFICE_NOT_ALLOWED') {
          const diskErr = diskAccessError(label);
          skipped[key] = { at: Date.now(), code: diskErr.code, message: diskErr.message };
          throw diskErr;
        }
        if (skip) skipped[key] = { at: Date.now(), code: error.code, message: error.message };
        throw error;
      }
      delete skipped[key];
      await util.removeQuietly(path.join(work, docName));
      return { work, files: [outPath] };
    } catch (error) {
      await util.removeQuietly(work);
      throw error;
    } finally {
      scheduleIdleQuit(key);
    }
  });
}

module.exports = { APPS, SAVE_FORMATS, detect, pick, save, status, forget, scriptFor, stagingCandidates, createStagingWork, appLabel: (key) => APPS[key].label };
