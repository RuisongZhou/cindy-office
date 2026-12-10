'use strict';
// Microsoft Office as the preferred renderer and converter on macOS (AppleScript) and Windows (COM).
// Word, Excel and PowerPoint export PDFs, save native formats and recalculate workbooks so pages
// look as they do in Microsoft Office. When Microsoft Office is absent or unavailable, callers fall
// back to the bundled OfficeCLI.
//
// - macOS: driven with AppleScript (osascript). Files are staged in a private folder inside Office's
//   group/sandbox container so sandboxed Office apps need no file-access prompt.
// - Windows: driven with PowerShell COM automation (Word.Application, Excel.Application,
//   PowerPoint.Application). Each job runs silently with alerts off and macros force-disabled, and
//   releases its COM instance in a finally block.
// - An app that is not allowed, does not respond or fails to open is skipped for ten minutes so
//   callers fall back to OfficeCLI immediately.

const fsp = require('node:fs/promises');
const os = require('node:os');
const path = require('node:path');
const util = require('./util.cjs');
const { OfficeError } = util;
const { rememberedVersion, pluginDirs } = require('./engines.cjs');
const { t } = require('./i18n.cjs');

const APPS = {
  word: { bundle: 'com.microsoft.Word', app: 'Microsoft Word', label: 'Word', documents: 'documents', progId: 'Word.Application', exe: 'WINWORD.EXE' },
  excel: { bundle: 'com.microsoft.Excel', app: 'Microsoft Excel', label: 'Excel', documents: 'workbooks', progId: 'Excel.Application', exe: 'EXCEL.EXE' },
  powerpoint: { bundle: 'com.microsoft.Powerpoint', app: 'Microsoft PowerPoint', label: 'PowerPoint', documents: 'presentations', progId: 'PowerPoint.Application', exe: 'POWERPNT.EXE' },
};

// Files each app opens natively.
const APP_BY_EXT = {
  '.doc': 'word', '.docx': 'word', '.docm': 'word', '.dot': 'word', '.dotx': 'word', '.rtf': 'word',
  '.xls': 'excel', '.xlsx': 'excel', '.xlsm': 'excel', '.xlsb': 'excel', '.xlt': 'excel', '.xltx': 'excel',
  // Not .pptm on macOS: PowerPoint for Mac cannot be told by script to disable macros.
  '.ppt': 'powerpoint', '.pptx': 'powerpoint', '.pps': 'powerpoint', '.ppsx': 'powerpoint', '.pot': 'powerpoint', '.potx': 'powerpoint',
};

// Formats each app writes, as the macOS AppleScript enumerator of its save command.
const SAVE_FORMATS = {
  word: { pdf: 'format PDF', docx: 'format document', doc: 'format document97', rtf: 'format rtf' },
  excel: { pdf: 'PDF file format', xlsx: 'Excel XML file format', xlsm: 'macro enabled XML file format', xls: 'Excel98to2004 file format' },
  powerpoint: { pdf: 'save as PDF', pptx: 'save as Open XML presentation', ppt: 'save as presentation' },
};

// Windows Office COM FileFormat constants (Word WdSaveFormat, Excel XlFileFormat, PowerPoint PpSaveAsFileType).
const WIN_SAVE_FORMATS = {
  word: { pdf: 17, docx: 16, doc: 0, rtf: 6 },
  excel: { pdf: 'export-pdf', xlsx: 51, xlsm: 52, xls: 56 },
  powerpoint: { pdf: 32, pptx: 24, ppt: 1 },
};

const OPEN_SECONDS = 45;
const SAVE_SECONDS = 600;
// After Office fails, later requests in this window fail at once with the same message instead
// of each waiting for it again; short, so the user can retry soon after fixing Office.
const SKIP_MS = 30 * 1000;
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

function extractVersionToken(text) {
  const m = String(text || '').trim().match(/^(\d+(?:\.\d+)+)/);
  return m ? m[1] : null;
}

function appVersion(dir) {
  const plist = path.join(dir, 'Contents', 'Info.plist');
  return rememberedVersion(plist, async () => {
    for (const key of ['CFBundleShortVersionString', 'CFBundleVersion']) {
      try {
        const r = await util.run('/usr/bin/plutil', ['-extract', key, 'raw', '-o', '-', plist], { timeoutMs: 10000 });
        const version = r.code === 0 ? extractVersionToken(r.stdout) : null;
        if (version) return version;
      } catch { /* try next */ }
    }
    try {
      const xml = await fsp.readFile(plist, 'utf8');
      for (const key of ['CFBundleShortVersionString', 'CFBundleVersion']) {
        const m = new RegExp(`<key>${key}</key>\\s*<string>([^<]+)</string>`).exec(xml);
        const version = m ? extractVersionToken(m[1]) : null;
        if (version) return version;
      }
    } catch { /* binary plist or unreadable */ }
    return null;
  });
}

function powershellExe() {
  const sysRoot = process.env.SystemRoot || 'C:\\Windows';
  const full = path.join(sysRoot, 'System32', 'WindowsPowerShell', 'v1.0', 'powershell.exe');
  return util.isExecutable(full) ? full : 'powershell.exe';
}

function encodePs(script) {
  return Buffer.from(String(script), 'utf16le').toString('base64');
}

/** PowerShell probe checking COM ProgIDs and App Paths for Word, Excel and PowerPoint. */
function winDetectScript() {
  return [
    "$ErrorActionPreference = 'SilentlyContinue'",
    '$specs = @(',
    "  @{ key='word'; prog='Word.Application'; exe='WINWORD.EXE' },",
    "  @{ key='excel'; prog='Excel.Application'; exe='EXCEL.EXE' },",
    "  @{ key='powerpoint'; prog='PowerPoint.Application'; exe='POWERPNT.EXE' }",
    ')',
    '$out = @{}',
    'foreach ($s in $specs) {',
    '  $progOk = (Test-Path ("Registry::HKEY_CLASSES_ROOT\\" + $s.prog + "\\CLSID")) -or (Test-Path ("Registry::HKEY_CLASSES_ROOT\\" + $s.prog + "\\CurVer"))',
    '  if (-not $progOk) { continue }',
    '  $exePath = $null',
    '  foreach ($reg in @("HKLM:\\SOFTWARE\\Microsoft\\Windows\\CurrentVersion\\App Paths\\" + $s.exe, "HKLM:\\SOFTWARE\\WOW6432Node\\Microsoft\\Windows\\CurrentVersion\\App Paths\\" + $s.exe, "HKCU:\\SOFTWARE\\Microsoft\\Windows\\CurrentVersion\\App Paths\\" + $s.exe)) {',
    '    $val = (Get-ItemProperty -Path $reg -Name "(default)")."(default)"',
    '    if ($val) { $clean = $val.Trim(\'"\'); if (Test-Path $clean) { $exePath = $clean; break } }',
    '  }',
    '  $ver = $null',
    '  if ($exePath) {',
    '    $vi = (Get-Item $exePath).VersionInfo',
    '    $ver = if ($vi.ProductVersion) { $vi.ProductVersion } else { $vi.FileVersion }',
    '  }',
    '  if (-not $ver) {',
    '    $ver = (Get-ItemProperty -Path "HKLM:\\SOFTWARE\\Microsoft\\Office\\ClickToRun\\Configuration" -Name "VersionToReport").VersionToReport',
    '  }',
    '  if (-not $ver) {',
    '    $cur = (Get-ItemProperty -Path ("Registry::HKEY_CLASSES_ROOT\\" + $s.prog + "\\CurVer") -Name "(default)")."(default)"',
    '    if ($cur -match "\\.(\\d+)$") { $ver = $Matches[1] + ".0" }',
    '  }',
    '  $out[$s.key] = @{ path = $exePath; version = $ver }',
    '}',
    '$out | ConvertTo-Json -Compress',
  ].join('\n');
}

/** Parse JSON emitted by winDetectScript() into { word: { path, version }, ... } or null. */
function parseWinDetectOutput(stdout) {
  const text = String(stdout || '').trim();
  if (!text) return null;
  let parsed;
  try { parsed = JSON.parse(text); } catch { return null; }
  if (!parsed || typeof parsed !== 'object' || Array.isArray(parsed)) return null;
  const apps = {};
  for (const key of Object.keys(APPS)) {
    const entry = parsed[key];
    if (!entry || typeof entry !== 'object') continue;
    const version = typeof entry.version === 'string' && entry.version.trim() ? entry.version.trim() : null;
    const exePath = typeof entry.path === 'string' && entry.path.trim() ? entry.path.trim() : APPS[key].progId;
    apps[key] = { path: exePath, version };
  }
  return Object.keys(apps).length ? apps : null;
}

let winDetectCache = null;
let winDetectAt = 0;

async function detectWin(force = false) {
  if (!force && winDetectCache !== null && Date.now() - winDetectAt < 60000) return winDetectCache;
  try {
    const r = await util.run(powershellExe(), ['-NoProfile', '-NonInteractive', '-EncodedCommand', encodePs(winDetectScript())], { timeoutMs: 15000 });
    winDetectCache = r.code === 0 ? parseWinDetectOutput(r.stdout) : null;
  } catch {
    winDetectCache = null;
  }
  winDetectAt = Date.now();
  return winDetectCache;
}

/** Installed Office apps: { word: { path, version }, ... }, or null when unavailable. */
async function detect(force = false) {
  if (process.env.OFFICE_KIT_NO_MSOFFICE === '1') return null;
  if (process.platform === 'win32') return detectWin(force);
  if (process.platform !== 'darwin') return null;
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
  const formatsMap = process.platform === 'win32' ? WIN_SAVE_FORMATS : SAVE_FORMATS;
  if (!key || (format && formatsMap[key][format] === undefined)) return null;
  const apps = await detect();
  if (!apps || !apps[key]) return null;
  const label = APPS[key].label;
  const reason = skipReason(key);
  if (reason) return { key, label, version: apps[key].version, skipped: reason };
  return { key, label, version: apps[key].version };
}

function forget() {
  for (const key of Object.keys(skipped)) delete skipped[key];
  winDetectCache = null;
  winDetectAt = 0;
}

async function status(force = false) {
  const apps = await detect(force);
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

// ------------------------------------------------------------------------- AppleScript (macOS)

const quote = (text) => `"${String(text).replace(/\\/g, '\\\\').replace(/"/g, '\\"')}"`;

/** The macOS AppleScript that opens argv[0] (named argv[1]), saves it as argv[2] and closes it. */
// Files in these formats cannot carry macros.
const MACRO_FREE = new Set(['.docx', '.dotx', '.xlsx', '.xltx', '.pptx', '.potx', '.ppsx']);

/**
 * AppleScript that opens argv's file with the Office app `key` and saves it as `format`.
 * `input` (the original file name) decides whether macros need to be switched off first.
 */
function scriptFor(key, format, recalc, openSeconds = OPEN_SECONDS, input = '') {
  const id = quote(APPS[key].bundle);
  const fmt = SAVE_FORMATS[key][format];
  const wait = (getter) => [
    '      set theDoc to missing value',
    `      repeat ${openSeconds * 4} times`,
    '        try',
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
  // PowerPoint 16.115 for Mac refuses to open any file (error -9074) once automation security is
  // set to force-disable, and it never reports the setting back. A file that cannot carry macros
  // needs no switch; a macro-enabled one keeps it (and falls back to OfficeCLI when refused).
  const macroFree = MACRO_FREE.has(path.extname(String(input)).toLowerCase());
  if (!(key === 'powerpoint' && macroFree)) {
    lines.push('    try', '      set oldSecurity to automation security', '      set automation security to msoAutomationSecurityForceDisable',
      '    on error', '      set oldSecurity to missing value', '    end try');
  }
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
  const closeIt = [
    '      try', '        close theDoc saving no', '      on error',
    '        try', `          close ${getter} outName saving no`, '        end try',
    '      end try',
  ];
  lines.push(...closeIt,
    '    on error errText number errNumber',
    '      try', `        close ${getter} docName saving no`, '      end try',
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

/** The OfficeError for a failed macOS run, and whether the app should be skipped for a while. */
function failureOf(key, result, details) {
  const label = APPS[key].label;
  const text = `${result.stderr || ''}\n${result.stdout || ''}`.trim();
  const number = Number((/\((-?\d+)\)\s*$/m.exec(text) || [])[1]);
  if (result.timedOut || number === -1712) {
    return { skip: true, error: new OfficeError('OFFICE_NOT_RESPONDING', t('msNoResponse', label), t('msWindowHint', label)) };
  }
  if (number === OPEN_TIMEOUT || number === -9074) {
    return { skip: true, error: new OfficeError('OFFICE_NOT_RESPONDING', t('msNotOpened', label), t('msWindowHint', label)) };
  }
  if (number === -1743 || number === -1744) {
    return { skip: true, error: new OfficeError('OFFICE_NOT_ALLOWED', t('msNotAllowed', label), t('msNotAllowedHint', label)) };
  }
  const detail = util.engineErrorText(text, details).replace(/^.*?execution error:\s*/s, '').replace(/\s*\(-?\d+\)\s*$/, '')
    .replace(/^[“"]?Microsoft [A-Za-z]+[”"]?\s*(遇到一个错误：|got an error:)\s*/, '').slice(0, 300);
  return { skip: false, error: new OfficeError('OFFICE_FAILED', t('msFailed', label, detail || String(result.code))) };
}

// ------------------------------------------------------------------------- Windows COM (PowerShell)

/**
 * PowerShell script that opens $env:OFFICE_KIT_IN via COM (alerts off, macros force-disabled),
 * optionally recalculates Excel formulas, saves to $env:OFFICE_KIT_OUT and releases COM objects.
 */
function winScriptFor(key, format, recalc = false) {
  const fmt = WIN_SAVE_FORMATS[key] && WIN_SAVE_FORMATS[key][format];
  if (fmt === undefined) throw new OfficeError('UNSUPPORTED_FORMAT', `Microsoft ${APPS[key].label} cannot write ${format}`);
  const lines = [
    "$ErrorActionPreference = 'Stop'",
    '$inPath = $env:OFFICE_KIT_IN',
    '$outPath = $env:OFFICE_KIT_OUT',
    '$app = $null',
    '$doc = $null',
    'try {',
    `  $app = New-Object -ComObject '${APPS[key].progId}'`,
  ];
  if (key === 'word') {
    lines.push(
      '  $app.Visible = $false',
      '  $app.DisplayAlerts = 0', // wdAlertsNone
      '  try { $app.AutomationSecurity = 3 } catch {}', // msoAutomationSecurityForceDisable
      '  $doc = $app.Documents.Open($inPath, $false, $true, $false)',
      `  $doc.SaveAs2([ref]$outPath, [ref]${fmt})`,
    );
  } else if (key === 'excel') {
    lines.push(
      '  $app.Visible = $false',
      '  $app.DisplayAlerts = $false',
      '  try { $app.AskToUpdateLinks = $false } catch {}',
      '  try { $app.AutomationSecurity = 3 } catch {}',
      '  $doc = $app.Workbooks.Open($inPath, 0, $true)',
    );
    if (recalc) {
      lines.push('  $app.CalculateFullRebuild()');
    }
    if (fmt === 'export-pdf') {
      lines.push('  $doc.ExportAsFixedFormat(0, $outPath)');
    } else {
      lines.push(`  $doc.SaveAs($outPath, ${fmt})`);
    }
  } else {
    lines.push(
      '  try { $app.DisplayAlerts = 1 } catch {}', // ppAlertsNone
      '  try { $app.AutomationSecurity = 3 } catch {}',
      // ReadOnly = msoTrue (-1), Untitled = msoFalse (0), WithWindow = msoFalse (0)
      '  $doc = $app.Presentations.Open($inPath, -1, 0, 0)',
      `  $doc.SaveAs($outPath, ${fmt})`,
    );
  }
  lines.push(
    '} finally {',
    '  if ($doc -ne $null) {',
    key === 'powerpoint' ? '    try { $doc.Close() } catch {}' : '    try { $doc.Close($false) } catch {}',
    '    try { [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($doc) } catch {}',
    '  }',
    '  if ($app -ne $null) {',
    '    try { $app.Quit() } catch {}',
    '    try { [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($app) } catch {}',
    '  }',
    '  [GC]::Collect()',
    '  [GC]::WaitForPendingFinalizers()',
    '}',
    "Write-Output 'ok'",
  );
  return lines.join('\n');
}

/** The OfficeError for a failed Windows COM run, and whether the app should be skipped briefly. */
function winFailureOf(key, result, details) {
  const label = APPS[key].label;
  const text = `${result.stderr || ''}\n${result.stdout || ''}`.trim();
  if (result.timedOut) {
    return { skip: true, error: new OfficeError('OFFICE_NOT_RESPONDING', t('msNoResponse', label), t('msWindowHint', label)) };
  }
  if (/80040154|REGDB_E_CLASSNOTREG|Retrieving the COM class factory/i.test(text)) {
    return { skip: true, error: new OfficeError('OFFICE_NOT_RESPONDING', t('msNotOpened', label), t('msWindowHint', label)) };
  }
  if (/80070005|E_ACCESSDENIED|Access is denied/i.test(text)) {
    return { skip: true, error: new OfficeError('OFFICE_NOT_ALLOWED', t('msNotAllowed', label), t('msNotAllowedHint', label)) };
  }
  if (/80010001|RPC_E_CALL_REJECTED|8001010A|RPC_E_SERVERCALL_RETRYLATER/i.test(text)) {
    return { skip: true, error: new OfficeError('OFFICE_NOT_RESPONDING', t('msNoResponse', label), t('msWindowHint', label)) };
  }
  const detail = util.engineErrorText(text, details).split(/\r?\n/).map((l) => l.trim()).filter(Boolean).slice(0, 3).join(' ').slice(0, 300);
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
 * Candidate macOS staging roots in preference order:
 * 1. Office's shared group container (no Office sandbox prompt; requires macOS Full Disk Access on newer macOS).
 * 2. The app's own sandbox container when it already exists.
 * Nothing else: Office for Mac is sandboxed, so a copy anywhere else (the plugin's cache, or the
 * temporary folder under /var/folders) makes it stop on a "grant file access" window. When neither
 * container can be written, Office is skipped and modern files use bundled OfficeCLI.
 */
function stagingCandidates(key, checkDir = util.isDir) {
  const list = [{ root: stagingRoot(), sandboxed: true }];
  const appData = path.join(os.homedir(), 'Library', 'Containers', APPS[key].bundle, 'Data');
  if (checkDir(appData)) {
    list.push({ root: path.join(appData, 'tmp', 'cindy-office-kit'), sandboxed: true });
  }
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
      return { work, fellBack: sawPermissionError };
    } catch (error) {
      if (isPermissionError(error)) {
        sawPermissionError = true;
        continue;
      }
      throw error;
    }
  }
  const error = diskAccessError(label);
  skipped[key] = { at: Date.now(), code: error.code, message: error.message, hint: error.hint };
  throw error;
}

function saveWin(key, input, format, { recalc = false, tick, source = { path: input } } = {}) {
  const label = APPS[key].label;
  return inQueue(key, async () => {
    const work = await util.makeTempDir(path.join(pluginDirs().temp, 'ms-office'), 'win-');
    try {
      const id = util.randomId(6);
      const inPath = path.join(work, `ck-${id}${path.extname(input).toLowerCase()}`);
      const outPath = path.join(work, `ck-${id}-out.${format}`);
      await fsp.copyFile(input, inPath);
      if (tick) tick(t('tickOffice', label));
      const script = winScriptFor(key, format, recalc);
      const result = await util.run(
        powershellExe(),
        ['-NoProfile', '-NonInteractive', '-EncodedCommand', encodePs(script)],
        {
          env: { ...process.env, OFFICE_KIT_IN: inPath, OFFICE_KIT_OUT: outPath },
          timeoutMs: (OPEN_SECONDS + SAVE_SECONDS + 30) * 1000,
          onTick: tick ? () => tick(t('tickOfficeStill', label)) : undefined,
        },
      );
      if (result.code !== 0 || result.timedOut || !util.isFile(outPath)) {
        const { skip, error } = result.code === 0 && !result.timedOut
          ? { skip: false, error: new OfficeError('OFFICE_FAILED', t('msNoOutput', label)) }
          : winFailureOf(key, result, { source, root: work, aliases: [[input, source.display], [inPath, source.display || path.basename(input)], [outPath]] });
        if (skip) skipped[key] = { at: Date.now(), code: error.code, message: error.message, hint: error.hint };
        throw error;
      }
      delete skipped[key];
      await util.removeQuietly(inPath);
      return { work, files: [outPath] };
    } catch (error) {
      await util.removeQuietly(work);
      throw error;
    }
  });
}

/**
 * Save `input` as `format` with the Office app `key`; `recalc` recalculates a workbook first.
 * Returns { work, files: [output] }; the caller removes `work`.
 */
function save(key, input, format, options = {}) {
  if (process.platform === 'win32') return saveWin(key, input, format, options);
  const { recalc = false, tick, source = { path: input } } = options;
  const label = APPS[key].label;
  return inQueue(key, async () => {
    // Requests queued behind one that just failed get its error instead of waiting again.
    const recent = skipReason(key);
    if (recent) throw new OfficeError(recent.code || 'OFFICE_NOT_RESPONDING', recent.message, recent.hint);
    clearTimeout(idleTimers[key]);
    const { work } = await createStagingWork(key, label);
    if (!(await isRunning(key))) launchedByUs[key] = true;
    try {
      const id = util.randomId(6);
      const docName = `ck-${id}${path.extname(input).toLowerCase()}`;
      const outName = `ck-${id}-out.${format}`;
      await fsp.copyFile(input, path.join(work, docName));
      const outPath = path.join(work, outName);
      if (tick) tick(t('tickOffice', label));
      const result = await util.run('/usr/bin/osascript',
        osaArgs(scriptFor(key, format, recalc, OPEN_SECONDS, input), [path.join(work, docName), docName, outPath, outName]),
        { timeoutMs: (OPEN_SECONDS + SAVE_SECONDS + 30) * 1000, onTick: tick ? () => tick(t('tickOfficeStill', label)) : undefined });
      if (result.code !== 0 || result.timedOut || !util.isFile(outPath)) {
        const { skip, error } = result.code === 0 && !result.timedOut
          ? { skip: false, error: new OfficeError('OFFICE_FAILED', t('msNoOutput', label)) }
          : failureOf(key, result, { source, root: work, aliases: [[input, source.display], [path.join(work, docName), source.display || path.basename(input)], [outPath]] });
        if (skip) skipped[key] = { at: Date.now(), code: error.code, message: error.message, hint: error.hint };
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

module.exports = {
  APPS,
  SAVE_FORMATS,
  WIN_SAVE_FORMATS,
  detect,
  pick,
  save,
  status,
  forget,
  scriptFor,
  winDetectScript,
  parseWinDetectOutput,
  winScriptFor,
  winFailureOf,
  stagingCandidates,
  createStagingWork,
  appLabel: (key) => APPS[key].label,
};
