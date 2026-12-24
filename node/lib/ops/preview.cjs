'use strict';
// Previews are bound to the task (session) that opened them: the sidebar page of that task
// can only page through files the AI opened there with document_preview.
// Microsoft Office is preferred when installed; otherwise bundled OfficeCLI renders modern files.

const fs = require('node:fs');
const fsp = require('node:fs/promises');
const path = require('node:path');
const crypto = require('node:crypto');
const util = require('../util.cjs');
const { OfficeError } = util;
const formats = require('../formats.cjs');
const engines = require('../engines.cjs');
const officecli = require('../officecli.cjs');
const pdf = require('../pdf.cjs');
const { dirs, realpath, resolveInput, homeDir, homeDisplay, currentRecordedFile, verifyRecordedFile } = require('../paths.cjs');
const { t } = require('../i18n.cjs');
const { housekeeping, stageRenderSource, tryOfficePdf, pageLabels, PREVIEW_LONG_SIDE, MAX_PREVIEW_BASE64 } = require('./shared.cjs');
const renderCopy = require('../deck/render-copy.cjs');

const MAX_DOCS_PER_SESSION = 12;
const SESSION_RE = /^[A-Za-z0-9._:-]{1,128}$/;
const DOC_RE = /^[0-9a-f]{32}$/;
// Marks a file the user opened to edit in the task's sidebar tab: the tab shows it in the editor
// (until the AI previews it), and like any file the user chose it may lie outside the task's folder.
const OPENED = { opened: true, showEditor: true, picked: true };
// A slide SVG too large for one reply is fetched in pieces by the page, which draws it itself
// (Cindy's own browser engine) instead of a screenshot through an external browser.
const SVG_CHUNK_BYTES = 600 * 1024; // a multiple of 3: the base64 pieces join into one string
const MAX_CHUNKED_SVG = 48 * 1024 * 1024;
const CHUNK_ID_RE = /^[0-9a-f]{32}$/;
const SVG_CACHE_RE = /^[0-9a-f]{64}-p\d{1,5}-(?:oc|vec)\.svg$/;
const CHUNK_TTL_MS = 5 * 60 * 1000;
const MAX_CHUNK_GRANTS = 1024;
const chunkGrants = new Map();
const PREVIEW_VARIANTS = [PREVIEW_LONG_SIDE, 1200, 900].map((longSide) => ({ longSide, format: 'jpeg', quality: 80 }));
const OFFICE_PREVIEW_VARIANTS = [
  { longSide: 2400, format: 'png', cacheSuffix: '-png' },
  { longSide: 2400, format: 'jpeg', quality: 90, cacheSuffix: '-jpeg90' },
  ...PREVIEW_VARIANTS,
];

// Keep deliveries and unpublished copies outside the preview LRU. Both sections
// move together in one atomic rename when a document changes categories.
const retained = r => !!r.partner || !!r.deliveryIds?.length;
async function readIndex(file) {
  try {
    const data = JSON.parse(await fsp.readFile(file, 'utf8'));
    if (!data || typeof data !== 'object' || Array.isArray(data)) throw new Error('Invalid document index');
    return data;
  } catch (e) { if (e.code !== 'ENOENT') throw e; }
}
let indexQueue = Promise.resolve();
function withIndex(update) {
  const next = indexQueue.then(async () => {
    const dir = path.join(homeDir(), '.cindy-office-kit', 'documents');
    const file = path.join(dir, 'index.json');
    const data = await readIndex(file);
    const index = data ? { ...data.recent, ...data.active } : await readIndex(path.join(dirs().cache, 'previews.json')) || {};
    const result = await update(index);
    if (result?.dirty === false) return result.value;
    const active = {}, recent = {}, counts = new Map();
    let total = 0;
    for (const [id, r] of Object.entries(index).sort((a,b) => b[1].lastUsed - a[1].lastUsed)) {
      if (retained(r)) { active[id] = r; continue; }
      const n = counts.get(r.sessionId) || 0;
      if (total >= 300 || n >= MAX_DOCS_PER_SESSION) continue;
      recent[id] = r;
      counts.set(r.sessionId, n + 1);
      total++;
    }
    await fsp.mkdir(dir, { recursive: true, mode: 0o700 });
    const tmp = file + '.' + util.randomId(4) + '.tmp';
    try {
      await fsp.writeFile(tmp, JSON.stringify({ active, recent }), { flag: 'wx', mode: 0o600 });
      await fsp.rename(tmp, file);
    } finally { await util.removeQuietly(tmp); }
    return result?.value;
  });
  indexQueue = next.catch(() => {});
  return next;
}

function checkSession(sessionId) {
  if (typeof sessionId !== 'string' || !SESSION_RE.test(sessionId)) throw new OfficeError('INVALID_ARGS', t('previewNoTask'));
  return sessionId;
}

function sessionRecord(index, docId, sessionId) {
  if (typeof docId !== 'string' || !DOC_RE.test(docId)) throw new OfficeError('INVALID_ARGS', t('unknownPreview'));
  const record = index[docId];
  if (!record || record.sessionId !== sessionId) {
    throw new OfficeError('PREVIEW_EXPIRED', t('previewExpired'), t('previewExpiredHint'));
  }
  return record;
}

async function previewVector(pdftocairo, pdfDoc, info, page, pagesDir, tick, options = {}) {
  // An empty file records a page too large to draw as a vector picture.
  const file = path.join(pagesDir, `${pdfDoc.key}-p${page}-vec.svg`);
  let svg = await fsp.readFile(file, 'utf8').catch(() => null);
  if (svg === null) {
    svg = await util.shared(file, async (progress) => {
      const pageNumber = String(page);
      progress(t('tickRendering', page));
      const reply = await util.run(pdftocairo, ['-f', pageNumber, '-l', pageNumber, '-svg', pdfDoc.file, '-'], {
        timeoutMs: 30000, maxCapture: MAX_CHUNKED_SVG + 1,
      });
      if (reply.timedOut || reply.code !== 0) return null;
      const drawn = reply.truncated || Buffer.byteLength(reply.stdout) > MAX_CHUNKED_SVG ? '' : reply.stdout;
      if (drawn && !drawn.trimEnd().endsWith('</svg>')) return null;
      const staging = `${file}.${util.randomId(4)}.tmp`;
      try {
        await fsp.writeFile(staging, drawn);
        await fsp.rename(staging, file);
      } finally { await util.removeQuietly(staging); }
      return drawn;
    }, tick);
  }
  if (!svg) return null;
  const { width, height } = pdf.pixelSize(info.pages[page - 1], 96, Infinity);
  const bytes = Buffer.byteLength(svg, 'utf8');
  if (Math.ceil(bytes / 3) * 4 <= MAX_PREVIEW_BASE64) {
    return { data: Buffer.from(svg, 'utf8').toString('base64'), mimeType: 'image/svg+xml', width, height };
  }
  if (options.chunked === true) return { chunks: { id: path.basename(file), size: bytes }, mimeType: 'image/svg+xml', width, height };
  return null;
}

/**
 * Picture of one page of an exported PDF: slides as vector SVG when Poppler is there (in pieces
 * when options.chunked and too large for one reply), otherwise and for documents a raster image.
 */
async function previewImage(eng, pdfDoc, info, page, tick, family, options = {}) {
  const pagesDir = dirs().pages;
  await fsp.mkdir(pagesDir, { recursive: true });
  if (family === 'impress' && eng.poppler?.pdftocairo) {
    const vector = await previewVector(eng.poppler.pdftocairo, pdfDoc, info, page, pagesDir, tick, options).catch(() => null);
    if (vector) return vector;
  }
  const variants = ['writer', 'calc', 'impress'].includes(family) ? OFFICE_PREVIEW_VARIANTS : PREVIEW_VARIANTS;
  for (const { longSide, format, quality, cacheSuffix = '' } of variants) {
    const base = path.join(pagesDir, `${pdfDoc.key}-p${page}-${longSide}${cacheSuffix}`);
    const outFile = format === 'png' ? `${base}.png` : `${base}.jpg`;
    const candidates = format === 'png' ? [outFile] : [outFile, `${base}.png`];
    let file = candidates.find(util.isFile);
    if (!file) {
      try {
        file = await util.shared(outFile, async (progress) => {
          progress(t('tickRendering', page));
          const rendered = await pdf.renderPage(eng, info, pdfDoc.file, page, { dpi: 600, maxSide: longSide, format, quality, outFile, renderer: 'auto', onTick: () => progress(t('tickRendering', page)) });
          return rendered.file;
        }, tick);
      } catch (error) {
        if (longSide <= PREVIEW_LONG_SIDE) throw error;
        continue;
      }
    }
    const { size } = await fsp.stat(file);
    if (Math.ceil(size / 3) * 4 > MAX_PREVIEW_BASE64) continue;
    const data = (await fsp.readFile(file)).toString('base64');
    const { width, height } = pdf.pixelSize(info.pages[page - 1], 600, longSide);
    if (data.length <= MAX_PREVIEW_BASE64) {
      return { data, mimeType: file.endsWith('.png') ? 'image/png' : 'image/jpeg', width, height };
    }
  }
  throw new OfficeError('RENDER_FAILED', t('pageTooLarge', page));
}

/**
 * OfficeCLI preview image for modern .pptx (fast SVG) or .docx/.xlsx (cached PNG screenshot).
 * options.chunked: the caller (a sidebar page on this computer) can fetch a large slide SVG in
 * pieces with imageChunk; the image then carries { chunks: { id, size } } instead of data.
 */
async function previewOfficeCliImage(eng, source, page, labels, version, tick, options = {}) {
  const pagesDir = dirs().pages;
  await fsp.mkdir(pagesDir, { recursive: true });
  const contentHash = await util.sha256File(source.path);
  // Slides are drawn from a copy prepared for OfficeCLI (see deck/render-copy.cjs); its version
  // is part of the key, so pictures drawn before a change to the copy are not reused.
  const deck = source.family === 'impress' && formats.isModernOffice(source.path);
  const key = crypto.createHash('sha256').update(`${contentHash}|oc|${version}|${source.family}${deck ? `|rc${renderCopy.PREPARE_VERSION}` : ''}`).digest('hex');
  let copy = null;
  const drawn = () => (deck ? (copy = copy || renderCopy.renderCopy(source.path)) : Promise.resolve(source.path));

  if (source.family === 'impress') {
    const svgFile = path.join(pagesDir, `${key}-p${page}-oc.svg`);
    let svg = await fsp.readFile(svgFile, 'utf8').catch(() => null);
    let width = 1920;
    let height = 1080;
    if (!svg) {
      const res = await util.shared(svgFile, async (progress) => {
        progress(t('tickRendering', page));
        const made = await officecli.viewSvg(await drawn(), page, { cwd: source.root, tick: progress, source });
        const tmp = `${svgFile}.${util.randomId(4)}.tmp`;
        try {
          await fsp.writeFile(tmp, made.svg, 'utf8');
          await fsp.rename(tmp, svgFile);
        } finally { await util.removeQuietly(tmp); }
        return made;
      }, tick);
      svg = res.svg;
      width = res.width;
      height = res.height;
    } else {
      width = Number((svg.match(/\bwidth="(\d+(?:\.\d+)?)"/) || [])[1]) || 1920;
      height = Number((svg.match(/\bheight="(\d+(?:\.\d+)?)"/) || [])[1]) || 1080;
    }
    const bytes = Buffer.byteLength(svg, 'utf8');
    if (Math.ceil(bytes / 3) * 4 <= MAX_PREVIEW_BASE64) {
      return { data: Buffer.from(svg, 'utf8').toString('base64'), mimeType: 'image/svg+xml', width: Math.round(width), height: Math.round(height) };
    }
    if (options.chunked === true && bytes <= MAX_CHUNKED_SVG) {
      return { chunks: { id: path.basename(svgFile), size: bytes }, mimeType: 'image/svg+xml', width: Math.round(width), height: Math.round(height) };
    }
  }

  const pngFile = path.join(pagesDir, `${key}-p${page}-oc.png`);
  let size = await officecli.readPngSize(pngFile);
  if (!size) {
    size = await util.shared(pngFile, async (progress) => {
      progress(t('tickRendering', page));
      const sheetName = source.family === 'calc' && labels && page > 1 ? labels[page - 1] : null;
      try {
        const shot = await officecli.renderScreenshot(await drawn(), source.family, pngFile, {
          cwd: source.root, source, page, ...(sheetName ? { range: `${sheetName}!A1:Z50` } : {}), tick: progress,
        });
        return { width: shot.width, height: shot.height };
      } catch (error) {
        if (!sheetName) throw error;
        const shot = await officecli.renderScreenshot(source.path, source.family, pngFile, { cwd: source.root, tick: progress, source });
        return { width: shot.width, height: shot.height };
      }
    }, tick);
  }
  const pngBuf = await fsp.readFile(pngFile);
  const pngB64 = pngBuf.toString('base64');
  if (pngB64.length <= MAX_PREVIEW_BASE64) {
    return { data: pngB64, mimeType: 'image/png', width: size.width, height: size.height };
  }
  if (eng.quicklook) {
    const jpgFile = path.join(pagesDir, `${key}-p${page}-oc.jpg`);
    await util.run(eng.quicklook.sips, ['-Z', String(PREVIEW_LONG_SIDE), '-s', 'format', 'jpeg', '-s', 'formatOptions', '80', pngFile, '--out', jpgFile], { timeoutMs: 60000 });
    if (util.isFile(jpgFile)) {
      const data = (await fsp.readFile(jpgFile)).toString('base64');
      if (data.length <= MAX_PREVIEW_BASE64) {
        return { data, mimeType: 'image/jpeg', width: size.width, height: size.height };
      }
    }
  }
  throw new OfficeError('RENDER_FAILED', t('pageTooLarge', page));
}

/**
 * Show where an open file's changes are saved: its edited copy when there is one, otherwise the
 * original (the copy will be written next to it). Only files recorded for this session.
 */
async function revealSave(params) {
  const sessionId = checkSession(params.sessionId);
  const record = await withIndex((index) => ({ dirty: false, value: sessionRecord(index, params.docId, sessionId) }));
  const { path: target } = currentRecordedFile(record);
  await require('./files.cjs').showInFileManager(target);
  return { result: { revealed: true, edited: target === record.editPath } };
}

function pruneChunkGrants() {
  const now = Date.now();
  for (const [id, grant] of chunkGrants) {
    if (grant.expiresAt <= now) chunkGrants.delete(id);
  }
}

// Rendering still shares a content cache. Only the response to this task gets a read grant.
function bindImageChunks(image, { sessionId, docId }) {
  if (!image.chunks) return image;
  const { id: cacheName, size } = image.chunks;
  if (!SVG_CACHE_RE.test(cacheName)) throw new OfficeError('PREVIEW_EXPIRED', t('previewExpired'), t('previewExpiredHint'));
  pruneChunkGrants();
  while (chunkGrants.size >= MAX_CHUNK_GRANTS) chunkGrants.delete(chunkGrants.keys().next().value);
  const id = util.randomId(16);
  const pages = realpath(dirs().pages);
  if (!pages) throw new OfficeError('PREVIEW_EXPIRED', t('previewExpired'), t('previewExpiredHint'));
  chunkGrants.set(id, { sessionId, docId, file: path.join(pages, cacheName), size, expiresAt: Date.now() + CHUNK_TTL_MS });
  return { ...image, chunks: { id, docId, size } };
}

/** One piece of a large slide SVG, base64: { data, next } (next is null after the last piece). */
async function imageChunk(params) {
  const expired = () => new OfficeError('PREVIEW_EXPIRED', t('previewExpired'), t('previewExpiredHint'));
  pruneChunkGrants();
  const { id, sessionId, docId, offset } = params;
  const grant = typeof id === 'string' && CHUNK_ID_RE.test(id) && chunkGrants.get(id);
  if (!grant || grant.sessionId !== sessionId || grant.docId !== docId) throw expired();
  const record = await withIndex((index) => ({ dirty: false, value: sessionRecord(index, docId, sessionId) }));
  currentRecordedFile(record);
  const file = grant.file;
  if (realpath(file) !== file) {
    chunkGrants.delete(id);
    throw expired();
  }
  const handle = await fsp.open(file, fs.constants.O_RDONLY | fs.constants.O_NOFOLLOW).catch(() => {
    chunkGrants.delete(id);
    throw expired();
  });
  try {
    const stat = await handle.stat();
    const { size } = stat;
    if (!stat.isFile() || size !== grant.size) throw expired();
    if (!Number.isSafeInteger(offset) || offset < 0 || offset % SVG_CHUNK_BYTES !== 0 || offset >= size) {
      throw new OfficeError('INVALID_ARGS', t('unknownPreview'));
    }
    const buffer = Buffer.alloc(Math.min(SVG_CHUNK_BYTES, size - offset));
    const { bytesRead } = await handle.read(buffer, 0, buffer.length, offset);
    const next = offset + bytesRead < size ? offset + bytesRead : null;
    return { result: { data: buffer.subarray(0, bytesRead).toString('base64'), next, size } };
  } finally {
    await handle.close();
  }
}

/** Render `page` of a recorded document; withImage:false only prepares and counts pages. */
async function renderRecord(record, page, tick, withImage, options = {}) {
  const eng = await engines.detectEngines();
  const verified = currentRecordedFile(record);
  const { path: real, stat } = verified;
  const source = await stageRenderSource(verified, record.family, record.display);
  // A partner thumbnail must fit in a device request even when PowerPoint is waiting for input.
  const useSvg = options.partnerSlide && source.family === 'impress' && formats.isModernOffice(source.path) && await officecli.detect();
  const pdfDoc = useSvg ? { fallback: true } : await tryOfficePdf(eng, source, 'render', tick);
  if (pdfDoc.fallback) {
    // A deck is counted from the copy its slides are drawn from (held in memory by OfficeCLI).
    const counted = source.family === 'impress' && formats.isModernOffice(source.path) ? await renderCopy.renderCopy(source.path) : source.path;
    const info = await officecli.documentInfo(counted, source.family, { cwd: source.root, tick, source });
    if (!info.pageCount) throw new OfficeError('RENDER_FAILED', t('noPages'));
    const current = Math.min(Math.max(1, Number.isInteger(page) ? page : 1), info.pageCount);
    const view = {
      name: record.name,
      path: record.display,
      ...(record.editDisplay && real !== record.path ? { editing: record.editDisplay } : {}),
      kind: formats.FAMILY_LABEL[record.family],
      family: record.family,
      pageCount: info.pageCount,
      page: current,
      labels: info.labels,
      modifiedAt: new Date(stat.mtimeMs).toISOString(),
      revision: fileRevision(stat),
      renderer: `OfficeCLI ${info.version || ''}`.trim(),
    };
    if (withImage) view.image = await previewOfficeCliImage(eng, source, current, info.labels, info.version, tick, options);
    return { view, stat: { mtimeMs: stat.mtimeMs, size: stat.size } };
  }

  const info = await pdf.inspect(pdfDoc.file);
  if (!info.pageCount) throw new OfficeError('RENDER_FAILED', t('noPages'));
  const current = Math.min(Math.max(1, Number.isInteger(page) ? page : 1), info.pageCount);
  const pdfRenderer = pdfDoc.renderer || (record.family === 'pdf'
    ? (eng.poppler ? `Poppler ${eng.poppler.version || ''}`.trim() : eng.quicklook ? 'QuickLook' : 'PDF')
    : undefined);
  const view = {
    name: record.name,
    path: record.display,
    ...(record.editDisplay && real !== record.path ? { editing: record.editDisplay } : {}),
    kind: formats.FAMILY_LABEL[record.family],
    family: record.family,
    pageCount: info.pageCount,
    page: current,
    labels: await pageLabels(source, info.pageCount),
    modifiedAt: new Date(stat.mtimeMs).toISOString(),
    revision: fileRevision(stat),
    renderer: pdfRenderer,
  };
  if (withImage) view.image = await previewImage(eng, pdfDoc, info, current, tick, record.family, options);
  return { view, stat: { mtimeMs: stat.mtimeMs, size: stat.size } };
}

// ------------------------------------------------------------ pages drawn ahead
// While a page is looked at, the next ones are drawn in the background (two at a time), so
// paging and scrolling find them ready. Opening a deck starts this at its first slide, which also
// starts Microsoft Office's export before the sidebar asks for a page. A page asked for while it
// is being drawn ahead waits for that drawing instead of starting another.
const AHEAD = { impress: 12, writer: 3, calc: 2 };
const WARM_AT_ONCE = 2;
const warmJobs = new Map(); // id -> { record, page, options }
let warmRunning = 0;
const warmDoc = (record) => `${record.path}|${record.editPath || ''}`;

/** Draw pages after `page` (up to the family's look-ahead) in the background. */
function warmAhead(record, page, pageCount, options = {}) {
  if (!record || !record.path || !Number.isInteger(pageCount) || pageCount < 1) return;
  const doc = warmDoc(record);
  // The reader moved on: pages queued for an earlier position of this file give way.
  for (const [id, job] of warmJobs) if (job.doc === doc) warmJobs.delete(id);
  const last = Math.min(pageCount, page + (AHEAD[record.family] || 3));
  for (let p = Math.max(1, page + 1); p <= last; p++) {
    warmJobs.set(`${doc}|${p}`, { doc, record, page: p, options: { ...options, chunked: true } });
  }
  pumpWarm();
}

function pumpWarm() {
  while (warmRunning < WARM_AT_ONCE && warmJobs.size) {
    const [id, job] = warmJobs.entries().next().value;
    warmJobs.delete(id);
    warmRunning++;
    renderRecord(job.record, job.page, () => {}, true, job.options)
      .catch(() => { /* shown, with its error, when the page is asked for */ })
      .finally(() => { warmRunning--; pumpWarm(); });
  }
}

function docSummary(docId, record) {
  return {
    docId, name: record.name, path: record.display, kind: formats.FAMILY_LABEL[record.family], lastPage: record.lastPage || 1,
    editable: Boolean(record.editor) || path.extname(record.path).toLowerCase() === '.pptx',
    ...(record.editor ? { editor: record.editor } : {}),
    ...(record.showEditor ? { showEditor: true } : {}),
  };
}

/** AI tool: render the first page (warming the cache) and make the file current in the task's sidebar. */
async function previewOpen(params, tick) {
  await housekeeping();
  const sessionId = checkSession(params.sessionId);
  const source = resolveInput(params.input, params.ctx || {});
  const existing = await withIndex((index) => ({
    dirty: false,
    value: Object.entries(index).find(([, r]) => r.sessionId === sessionId && r.path === source.path),
  }));
  let docId = existing ? existing[0] : util.randomId(16);
  const base = existing ? existing[1] : {
    sessionId, path: source.path, root: source.root, display: source.display, name: path.basename(source.path), family: source.family, createdAt: Date.now(),
  };
  const page = Number.isInteger(params.page) ? params.page : (existing ? existing[1].lastPage : 1);
  const { view, stat } = await renderRecord(base, page, tick, true);
  warmAhead(base, view.page, view.pageCount);
  await withIndex((index) => {
    // Rendering may finish after a concurrent editor has registered the file.
    if (!existing) docId = Object.keys(index).find(id => index[id].sessionId === sessionId && index[id].path === source.path) || docId;
    const { showEditor, ...current } = index[docId] || base;
    void showEditor; // a preview was asked for: the sidebar tab leaves the editor
    const renderedCurrent = current.editPath === base.editPath;
    index[docId] = { ...current, readOnly: params.ctx?.readOnly !== false, lastPage: view.page, lastUsed: Date.now(), ...(renderedCurrent ? stat : {}) };
  });
  delete view.image;
  return { result: { docId, ...view } };
}

/** Sidebar: which files this task has previewed, most recent first. */
async function previewState(params) {
  const sessionId = checkSession(params.sessionId);
  return withIndex((index) => {
    const docs = Object.entries(index).filter(([, r]) => r.sessionId === sessionId)
      .sort((a, b) => b[1].lastUsed - a[1].lastUsed).map(([id, r]) => docSummary(id, r));
    return { dirty: false, value: { result: { docs, current: docs.length ? docs[0].docId : null } } };
  });
}

/** Render a page. The chat preview can browse without changing the sidebar's last page. */
async function previewPage(params, tick) {
  await housekeeping();
  const sessionId = checkSession(params.sessionId);
  const record = await withIndex((index) => ({ dirty: false, value: sessionRecord(index, params.docId, sessionId) }));
  const changed = await fileChanged(record);
  const options = { chunked: params.chunked === true, partnerSlide: params.partnerSlide === true };
  const { view, stat } = await renderRecord(record, params.page, tick, true, options);
  view.image = bindImageChunks(view.image, params);
  warmAhead(record, view.page, view.pageCount, options);
  if (params.remember !== false) {
    await withIndex((index) => {
      if (!index[params.docId]) return { dirty: false };
      index[params.docId] = { ...index[params.docId], lastPage: view.page, lastUsed: Date.now(), mtimeMs: stat.mtimeMs, size: stat.size };
    });
  }
  return { result: { docId: params.docId, ...view, updated: Boolean(params.refresh && changed) } };
}

async function fileChanged(record) {
  try {
    const { stat } = currentRecordedFile(record);
    return stat.mtimeMs !== record.mtimeMs || stat.size !== record.size;
  } catch { return true; }
}

/** Sidebar polling: has the file changed since the page on screen was rendered? (a stat only) */
async function previewCheck(params) {
  const sessionId = checkSession(params.sessionId);
  const record = await withIndex((index) => ({ dirty: false, value: sessionRecord(index, params.docId, sessionId) }));
  let stat;
  try { ({ stat } = currentRecordedFile(record)); }
  catch (error) {
    if (error.code === 'NOT_FOUND') return { result: { exists: false, changed: false } };
    throw error;
  }
  const revision = fileRevision(stat);
  const changed = typeof params.revision === 'string' ? revision !== params.revision :
    stat.mtimeMs !== record.mtimeMs || stat.size !== record.size;
  return { result: { exists: true, changed, revision } };
}

function fileRevision(stat) {
  return `${stat.ino}:${stat.size}:${stat.mtimeMs}:${stat.ctimeMs}`;
}

/** Sidebar: forget a file in this task's list. */
async function previewForget(params) {
  const sessionId = checkSession(params.sessionId);
  await withIndex((index) => {
    const record = sessionRecord(index, params.docId, sessionId);
    if (!retained(record)) delete index[params.docId];
  });
  return previewState(params);
}

// ------------------------------------------------------------ global Office panel
// The panel belongs to no task. Its files live under the panel's own session until the user asks
// the AI about one: that file then moves to a task the plugin creates for it (panelTask), so the
// AI's tools in that task find the file and its requests. The panel keeps listing such files.
// The same editor also runs in a task's sidebar tab (`task` set): it only reaches files the user
// opened there, which belong to that task from the start.

const panelFile = (record, panelSession, task) => (task ? record.sessionId === task && record.opened === true
  : record.sessionId === panelSession || record.panelTask === true);
const panelTask = (params) => (params.task === undefined ? null : checkSession(params.task));

/** The panel's files: its own and the ones handed to a task, most recent first. */
async function panelDocs(params) {
  const panelSession = checkSession(params.panelSession);
  const task = panelTask(params);
  return withIndex((index) => {
    const docs = Object.entries(index).filter(([, r]) => panelFile(r, panelSession, task))
      .sort((a, b) => b[1].lastUsed - a[1].lastUsed)
      .map(([id, r]) => ({ ...docSummary(id, r), owner: r.sessionId }));
    return { dirty: false, value: { result: { docs } } };
  });
}

/** Which session a panel file belongs to now (the panel's own, or the task it was handed to). */
async function panelOwner(params) {
  const panelSession = checkSession(params.panelSession);
  const task = panelTask(params);
  return withIndex((index) => {
    const record = typeof params.docId === 'string' && DOC_RE.test(params.docId) ? index[params.docId] : null;
    if (!record || !panelFile(record, panelSession, task)) throw new OfficeError('PREVIEW_EXPIRED', t('previewExpired'), t('previewExpiredHint'));
    return { dirty: false, value: { result: { owner: record.sessionId, name: record.name, task: record.panelTask === true } } };
  });
}

/**
 * A file just opened from the panel's list: when the same file was already handed to a task, use
 * that record (its requests and history) and drop the duplicate.
 */
async function panelMerge(params) {
  const panelSession = checkSession(params.panelSession);
  return withIndex((index) => {
    const record = sessionRecord(index, params.docId, panelSession);
    const handed = Object.entries(index).find(([id, r]) => id !== params.docId && r.panelTask === true && r.path === record.path);
    if (!handed) return { dirty: false, value: { result: { docId: params.docId } } };
    delete index[params.docId];
    index[handed[0]] = { ...handed[1], lastUsed: Date.now() };
    return { value: { result: { docId: handed[0], editor: handed[1].editor || null, lastUnitId: handed[1].lastUnitId || null } } };
  });
}

/**
 * Hand a panel file to a task. The file stays where it is; it is marked as chosen by the user
 * (picked), so the task may read and change it although it lies outside the task's folder.
 */
async function panelAdopt(params) {
  const panelSession = checkSession(params.panelSession);
  const from = checkSession(params.from);
  const to = checkSession(params.to);
  if (to === panelSession) throw new OfficeError('INVALID_ARGS', t('previewNoTask'));
  return withIndex((index) => {
    const record = sessionRecord(index, params.docId, from);
    if (!panelFile(record, panelSession)) throw new OfficeError('PREVIEW_EXPIRED', t('previewExpired'), t('previewExpiredHint'));
    currentRecordedFile(record);
    index[params.docId] = {
      ...record, sessionId: to, panelTask: true, picked: true, root: path.dirname(record.path),
      ...(record.editPath ? { editDisplay: path.basename(record.editPath) } : {}),
      display: record.picked ? record.display : homeDisplay(record.path), lastUsed: Date.now(),
    };
    return { value: { result: { docId: params.docId, owner: to } } };
  });
}

// A persistent delivery is valid only for the indexed source file. Never accept a path from a peer.
async function deliveryIdentity({ docId, sessionId, pin, unpin, expected }) {
  return withIndex((index) => {
    const record = sessionRecord(index, docId, checkSession(sessionId));
    if (unpin) {
      record.deliveryIds = (record.deliveryIds || []).filter(id => id !== unpin);
      return { value: { result: {} } };
    }
    const identity = require('../partner-copy.cjs').identity(record);
    if (pin) {
      if (expected !== identity) throw new OfficeError('VERSION_CONFLICT', t('editorVersionConflict'));
      record.deliveryIds = [...new Set([...(record.deliveryIds || []), pin])];
      return { value: { result: { identity } } };
    }
    return { dirty: false, value: { result: { identity, managed: !!record.partner } } };
  });
}

module.exports = {
  deliveryIdentity, previewOpen, previewState, previewPage, previewCheck, previewForget, imageChunk, revealSave, panelDocs, panelOwner, panelMerge, panelAdopt,
  // shared with the presentation, Word and Excel editors
  withIndex, checkSession, sessionRecord, previewImage, previewOfficeCliImage, bindImageChunks, docSummary, warmAhead, OPENED,
};
