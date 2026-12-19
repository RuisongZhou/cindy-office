'use strict';
// The Office 文件's file list: one folder at a time, anywhere in the user's home folder. It
// shows sub-folders and PowerPoint, Word and Excel files. Only names, sizes and dates leave the
// worker; a chosen file is opened through the editors, which check the path again.

const fsp = require('node:fs/promises');
const { spawn } = require('node:child_process');
const path = require('node:path');
const { dirs, requireWorkdir, realpath, isInside, homeDir, homeDisplay } = require('../paths.cjs');
const { OfficeError } = require('../util.cjs');
const { t } = require('../i18n.cjs');

const EDITABLE = { '.pptx': 'ppt', '.docx': 'word', '.xlsx': 'excel' };
const MAX_ENTRIES = 1000;
const MAX_SIZE = 300 * 1024 * 1024;
// Folders of the home folder that hold app data, not documents.
const HOME_SKIP = new Set(['Library', 'Applications', 'node_modules']);
// Folders macOS treats as one application or document: `open` on them would launch them, so the list
// leaves them out and "show in folder" only selects them in Finder.
const MAC_PACKAGES = /\.(?:app|xcodeproj|xcworkspace|playground|framework|bundle|plugin|kext|pkg|mpkg|prefPane|saver|workflow|action|appex|xpc|xcarchive|dSYM|photoslibrary|musiclibrary|tvlibrary|imovielibrary|fcpbundle|logicx|band|pages|numbers|key|rtfd|sparsebundle)$/i;
const isMacPackage = (name) => process.platform === 'darwin' && MAC_PACKAGES.test(name);
const COMMON_HOME_FOLDERS = [
  { key: 'desktop', name: 'Desktop' },
  { key: 'documents', name: 'Documents' },
  { key: 'downloads', name: 'Downloads' },
];

async function commonShortcuts(home, workdir) {
  const list = [];
  const seen = new Set();
  const add = (key, target) => {
    const real = target && realpath(target);
    if (!real || seen.has(real)) return;
    seen.add(real);
    list.push({ key, path: real });
  };
  if (workdir && workdir !== home) add('task', workdir);
  for (const item of COMMON_HOME_FOLDERS) {
    const full = path.join(home, item.name);
    try {
      const st = await fsp.stat(full);
      if (st.isDirectory()) add(item.key, full);
    } catch { /* absent or inaccessible */ }
  }
  add('home', home);
  return list;
}

/** The place the list may show that holds `dir`: the home folder, or the task's working folder. */
function baseOf(dir, home, workdir) {
  if (isInside(dir, home)) return home;
  if (isInside(dir, workdir)) return workdir;
  return null;
}

/** The folder to show: `dir` when it still exists in a place the list may show, otherwise the home folder. */
function folderToShow(dir, home, workdir) {
  if (typeof dir === 'string' && path.isAbsolute(dir)) {
    const real = realpath(dir);
    if (real && baseOf(real, home, workdir)) return { dir: real, fellBack: false };
  }
  return { dir: home, fellBack: typeof dir === 'string' && dir !== '' };
}

// The folder the list was last in, on this computer, for when no task folder can be shown. A file,
// so it outlives restarts of Cindy.
const lastFile = () => path.join(dirs().cache, 'file-list.json');
async function lastFolder() {
  try { return JSON.parse(await fsp.readFile(lastFile(), 'utf8')).dir || ''; } catch { return ''; }
}
async function rememberFolder(dir) {
  try {
    await fsp.mkdir(path.dirname(lastFile()), { recursive: true });
    await fsp.writeFile(lastFile(), JSON.stringify({ dir }), { mode: 0o600 });
  } catch { /* the list still works, it just starts in the home folder next time */ }
}

async function home() {
  const dir = homeDir();
  if (!dir) throw new Error('No home folder');
  return { result: { dir } };
}

/** Whether the list would be empty in `dir`: no folders and no Office files. */
async function nothingToPick(dir) {
  const entries = await fsp.readdir(dir, { withFileTypes: true }).catch(() => []);
  return !entries.some((entry) => !entry.name.startsWith('.') && !entry.name.startsWith('~$')
    && (entry.isDirectory() || (entry.isFile() && EDITABLE[path.extname(entry.name).toLowerCase()])));
}

/**
 * List `params.dir`; without one, start in the task's working folder. A task page lists for its own
 * task. The global panel belongs to none and passes `front`, the task in front in Cindy (or null):
 * its folder counts when it is in the home folder, the limit of what the panel shows. `seen` is the
 * task folder the panel last showed: when another one is in front now, the list moves there.
 * Without a task folder the list starts where it was last, or in the home folder.
 */
async function listDir(params) {
  const workdir = requireWorkdir(params.ctx);
  const home = homeDir();
  if (!home) throw new Error('No home folder');
  const task = params.front === undefined ? { dir: workdir, sessionId: params.ctx.sessionId } : params.front;
  const real = task && typeof task.dir === 'string' && path.isAbsolute(task.dir) ? realpath(task.dir) : null;
  const taskDir = real && baseOf(real, home, workdir) ? real : null;
  let wanted = typeof params.dir === 'string' ? params.dir : '';
  if (!wanted || (typeof params.seen === 'string' && taskDir && taskDir !== params.seen)) {
    // A chat without a project works in a folder Cindy made for it, named after the task. Until it
    // holds something to pick, the list is more useful elsewhere.
    const emptyChat = taskDir && path.basename(taskDir) === task.sessionId && await nothingToPick(taskDir);
    wanted = taskDir && !emptyChat ? taskDir : wanted || await lastFolder();
  }
  let { dir, fellBack } = folderToShow(wanted, home, workdir);
  let entries;
  try {
    entries = await fsp.readdir(dir, { withFileTypes: true });
  } catch {
    // Not a folder any more, or no permission: start again from the home folder.
    dir = home;
    fellBack = true;
    entries = await fsp.readdir(dir, { withFileTypes: true }).catch(() => []);
  }
  const folders = [];
  const files = [];
  let truncated = false;
  for (const entry of entries) {
    const name = entry.name;
    if (name.startsWith('.') || name.startsWith('~$')) continue; // hidden files and Office lock files
    const full = path.join(dir, name);
    if (folders.length + files.length >= MAX_ENTRIES) { truncated = true; break; }
    if (entry.isDirectory()) {
      if (dir === home && HOME_SKIP.has(name)) continue;
      if (isMacPackage(name)) continue;
      let modifiedAt = 0;
      try { modifiedAt = (await fsp.stat(full)).mtimeMs || 0; } catch { /* ignore */ }
      folders.push({ name, path: full, modifiedAt });
      continue;
    }
    if (!entry.isFile()) continue;
    const kind = EDITABLE[path.extname(name).toLowerCase()];
    if (!kind) continue;
    let stat;
    try { stat = await fsp.stat(full); } catch { continue; }
    if (stat.size > MAX_SIZE) continue;
    files.push({ name, path: full, display: isInside(full, workdir) ? path.relative(workdir, full) : homeDisplay(full),
      kind, size: stat.size, modifiedAt: stat.mtimeMs });
  }
  await rememberFolder(dir);
  const collator = new Intl.Collator(undefined, { numeric: true, sensitivity: 'base' });
  folders.sort((a, b) => collator.compare(a.name, b.name));
  files.sort((a, b) => b.modifiedAt - a.modifiedAt);
  // Steps from the home folder down to this one, for the path bar.
  const base = baseOf(dir, home, workdir);
  const crumbs = [{ name: base === home ? '~' : path.basename(base), path: base }];
  for (const part of path.relative(base, dir).split(path.sep).filter(Boolean)) {
    crumbs.push({ name: part, path: path.join(crumbs[crumbs.length - 1].path, part) });
  }
  const shortcuts = await commonShortcuts(home, taskDir);
  return {
    result: {
      dir, display: homeDisplay(dir), home, workdir: taskDir, shortcuts,
      parent: dir === base ? null : path.dirname(dir), crumbs, folders, files, truncated, fellBack,
    },
  };
}

/**
 * Show a listed file in the system's file manager (Finder on a Mac), or open a listed folder.
 * Only places the list may show; the path is checked again here.
 */
async function reveal(params) {
  const workdir = requireWorkdir(params.ctx);
  const home = homeDir();
  const real = typeof params.path === 'string' && path.isAbsolute(params.path) ? realpath(params.path) : null;
  if (!real || !baseOf(real, home, workdir)) throw new OfficeError('NOT_FOUND', t('notFound', String(params.path || '')));
  await showInFileManager(real);
  return { result: { revealed: true } };
}

/** Select a file (or open a folder) in Finder / Explorer / the file manager. */
async function showInFileManager(real) {
  const stat = await fsp.stat(real);
  let command;
  let args;
  const options = { stdio: 'ignore', detached: true };
  if (process.platform === 'darwin') {
    command = 'open';
    args = stat.isDirectory() && !isMacPackage(real) ? [real] : ['-R', real];
  } else if (process.platform === 'win32') {
    // Explorer reads its own command line: the path after /select, has to be quoted by itself, so
    // the arguments are passed as written instead of being quoted as a whole when they hold spaces.
    command = 'explorer.exe';
    args = stat.isDirectory() ? [`"${real}"`] : [`/select,"${real}"`];
    options.windowsVerbatimArguments = true;
  } else { command = 'xdg-open'; args = [stat.isDirectory() ? real : path.dirname(real)]; }
  await new Promise((resolve, reject) => {
    const child = spawn(command, args, options);
    child.once('error', () => reject(new OfficeError('REVEAL_FAILED', t('revealFailed'))));
    child.once('spawn', () => { child.unref(); resolve(); });
  });
}

module.exports = { listDir, home, reveal, showInFileManager };
