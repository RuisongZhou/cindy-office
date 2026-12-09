'use strict';
// Finds Poppler and macOS QuickLook installed on this computer for PDF rasterization,
// plus shared cache/version helpers for Microsoft Office and bundled OfficeCLI.

const fs = require('node:fs');
const os = require('node:os');
const path = require('node:path');
const { run, isExecutable, isDir } = require('./util.cjs');
const { t } = require('./i18n.cjs');

const platform = process.platform;
const home = os.homedir();

/** Per-user directories owned by this plugin (cache survives restarts; temp is pruned). */
function pluginDirs() {
  let cache;
  if (platform === 'darwin') cache = path.join(home, 'Library', 'Caches', 'cindy-office-kit');
  else if (platform === 'win32') cache = path.join(process.env.LOCALAPPDATA || path.join(home, 'AppData', 'Local'), 'cindy-office-kit', 'Cache');
  else cache = path.join(home, '.cache', 'cindy-office-kit');
  const temp = path.join(os.tmpdir(), `cindy-office-kit-${typeof process.getuid === 'function' ? process.getuid() : 'user'}`);
  return { cache, temp };
}

function pathDirs() {
  const extra = platform === 'win32' ? [] : ['/opt/homebrew/bin', '/usr/local/bin', '/usr/bin', '/bin', '/snap/bin'];
  const fromEnv = (process.env.PATH || process.env.Path || '').split(path.delimiter).filter(Boolean);
  return [...new Set([...fromEnv, ...extra])];
}

function findOnPath(names) {
  for (const dir of pathDirs()) {
    for (const name of names) {
      const candidate = path.join(dir, name);
      if (isExecutable(candidate)) return candidate;
    }
  }
  return null;
}

function globProgramDirs(root, prefix, tail) {
  try {
    return fs.readdirSync(root)
      .filter((name) => name.toLowerCase().startsWith(prefix))
      .sort().reverse()
      .map((name) => path.join(root, name, ...tail));
  } catch { return []; }
}

function popplerCandidates(name) {
  const exe = platform === 'win32' ? `${name}.exe` : name;
  if (platform !== 'win32') return [findOnPath([exe])].filter(Boolean);
  const roots = [process.env.ProgramFiles, process.env.LOCALAPPDATA && path.join(process.env.LOCALAPPDATA, 'Programs')].filter(Boolean);
  return [findOnPath([exe]),
    ...roots.flatMap((root) => globProgramDirs(root, 'poppler', ['Library', 'bin', exe]))].filter(Boolean);
}

// Program versions, probed once per binary (path, size, modification time) and kept on disk.
let versions = null;
const versionsFile = () => path.join(pluginDirs().cache, 'versions.json');

function loadVersions() {
  if (versions) return versions;
  try { versions = JSON.parse(fs.readFileSync(versionsFile(), 'utf8')); } catch { versions = {}; }
  if (!versions || typeof versions !== 'object' || Array.isArray(versions)) versions = {};
  return versions;
}

function saveVersions() {
  try {
    fs.mkdirSync(path.dirname(versionsFile()), { recursive: true });
    const tmp = `${versionsFile()}.${process.pid}.tmp`;
    fs.writeFileSync(tmp, JSON.stringify(versions));
    fs.renameSync(tmp, versionsFile());
  } catch { /* only a cache */ }
}

/** The version `probe()` reports for `file`, remembered until the file changes. */
async function rememberedVersion(file, probe) {
  let stat;
  try { stat = fs.statSync(file); } catch { return null; }
  const key = `${file}|${stat.size}|${stat.mtimeMs}`;
  const known = loadVersions();
  if (typeof known[key] === 'string') return known[key];
  const version = await probe();
  if (version) {
    for (const old of Object.keys(known)) if (old.startsWith(`${file}|`)) delete known[old];
    known[key] = version;
    saveVersions();
  }
  return version;
}

function programVersion(file, args, pattern) {
  return rememberedVersion(file, async () => {
    try {
      const result = await run(file, args, { timeoutMs: 30000 });
      const match = (result.stdout + '\n' + result.stderr).match(pattern);
      return match ? match[1] : null;
    } catch { return null; }
  });
}

let detected = null;
let detectedAt = 0;

/** Detect PDF rasterization engines; reused for a minute to avoid repeated probes. */
async function detectEngines(force = false) {
  if (!force && detected && Date.now() - detectedAt < 60000) {
    return detected;
  }
  const pdftoppm = popplerCandidates('pdftoppm')[0] || null;
  const pdfinfo = popplerCandidates('pdfinfo')[0] || null;
  const poppler = pdftoppm
    ? { pdftoppm, pdfinfo, pdftocairo: popplerCandidates('pdftocairo')[0] || null, version: await programVersion(pdftoppm, ['-v'], /pdftoppm version ([0-9.]+)/i) }
    : null;
  const quicklook = platform === 'darwin' && isExecutable('/usr/bin/qlmanage') && isExecutable('/usr/bin/sips')
    ? { qlmanage: '/usr/bin/qlmanage', sips: '/usr/bin/sips' }
    : null;
  detected = { platform, poppler, quicklook };
  detectedAt = Date.now();
  return detected;
}

function installHints() {
  if (platform === 'darwin') return { poppler: t('popplerInstallMac') };
  if (platform === 'win32') return { poppler: t('popplerInstallWin') };
  return { poppler: t('popplerInstallLinux') };
}

/** Folders with fonts that Microsoft Office installs privately (macOS). */
function officeFontDirs() {
  if (platform !== 'darwin') return [];
  const apps = ['Microsoft Word', 'Microsoft Excel', 'Microsoft PowerPoint', 'Microsoft Outlook'];
  const dirs = apps.map((app) => `/Applications/${app}.app/Contents/Resources/DFonts`);
  dirs.push(path.join(home, 'Library', 'Group Containers', 'UBF8T346G9.Office', 'FontCache', '4', 'CloudFonts'));
  return dirs.filter(isDir);
}

module.exports = { pluginDirs, detectEngines, installHints, officeFontDirs, rememberedVersion };
