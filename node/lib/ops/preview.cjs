'use strict';
// Previews are bound to the task (session) that opened them: the sidebar page of that task
// can only page through files the AI opened there with document_preview.

const fs = require('node:fs');
const fsp = require('node:fs/promises');
const path = require('node:path');
const util = require('../util.cjs');
const { OfficeError } = util;
const formats = require('../formats.cjs');
const engines = require('../engines.cjs');
const pdf = require('../pdf.cjs');
const { dirs, realpath, resolveInput } = require('../paths.cjs');
const { t } = require('../i18n.cjs');
const { housekeeping, documentPdf, pageLabels, PREVIEW_LONG_SIDE, MAX_PREVIEW_BASE64 } = require('./shared.cjs');

const MAX_DOCS_PER_SESSION = 12;
const SESSION_RE = /^[A-Za-z0-9._:-]{1,128}$/;
const DOC_RE = /^[0-9a-f]{32}$/;
const MAX_SVG_BYTES = Math.floor(MAX_PREVIEW_BASE64 / 4) * 3;
const PREVIEW_VARIANTS = [PREVIEW_LONG_SIDE, 1200, 900].map((longSide) => ({ longSide, format: 'jpeg', quality: 80 }));
const OFFICE_PREVIEW_VARIANTS = [
  { longSide: 2400, format: 'png', cacheSuffix: '-png' },
  { longSide: 2400, format: 'jpeg', quality: 90, cacheSuffix: '-jpeg90' },
  ...PREVIEW_VARIANTS,
];

function previewIndexFile() {
  return path.join(dirs().cache, 'previews.json');
}

let indexQueue = Promise.resolve();
/** Read-modify-write of the preview index, one at a time. */
function withIndex(update) {
  const next = indexQueue.then(async () => {
    let index = {};
    try { index = JSON.parse(await fsp.readFile(previewIndexFile(), 'utf8')); } catch { /* first use */ }
    if (!index || typeof index !== 'object' || Array.isArray(index)) index = {};
    const result = await update(index);
    if (result && result.dirty === false) return result.value;
    const entries = Object.entries(index).sort((a, b) => b[1].lastUsed - a[1].lastUsed).slice(0, 300);
    await fsp.mkdir(dirs().cache, { recursive: true });
    const tmp = `${previewIndexFile()}.${util.randomId(4)}.tmp`;
    await fsp.writeFile(tmp, JSON.stringify(Object.fromEntries(entries)));
    await fsp.rename(tmp, previewIndexFile());
    return result ? result.value : undefined;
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

async function previewVector(pdftocairo, pdfDoc, info, page, pagesDir, tick) {
  const file = path.join(pagesDir, `${pdfDoc.key}-p${page}-pdf.svg`);
  let svg = await fsp.readFile(file, 'utf8').catch(() => null);
  if (svg === null) {
    const pageNumber = String(page);
    tick(t('tickRendering', page));
    const reply = await util.run(pdftocairo, ['-f', pageNumber, '-l', pageNumber, '-svg', pdfDoc.file, '-'], {
      timeoutMs: 15000, maxCapture: MAX_SVG_BYTES + 1,
    });
    if (reply.timedOut || reply.code !== 0) return null;
    // Cache an empty result for oversized pages to avoid regenerating them on every open.
    svg = reply.truncated || Buffer.byteLength(reply.stdout) > MAX_SVG_BYTES ? '' : reply.stdout;
    if (svg && !svg.trimEnd().endsWith('</svg>')) return null;
    const staging = `${file}.${util.randomId(4)}.tmp`;
    try {
      await fsp.writeFile(staging, svg);
      await fsp.rename(staging, file);
    } finally { await util.removeQuietly(staging); }
  }
  if (!svg) return null;
  const data = Buffer.from(svg).toString('base64');
  if (data.length > MAX_PREVIEW_BASE64) return null;
  const { width, height } = pdf.pixelSize(info.pages[page - 1], 96, Infinity);
  return { data, mimeType: 'image/svg+xml', width, height };
}

async function previewImage(eng, pdfDoc, info, page, tick, family) {
  const pagesDir = dirs().pages;
  await fsp.mkdir(pagesDir, { recursive: true });
  if (family === 'impress' && eng.poppler?.pdftocairo) {
    const vector = await previewVector(eng.poppler.pdftocairo, pdfDoc, info, page, pagesDir, tick).catch(() => null);
    if (vector) return vector;
  }
  const variants = ['writer', 'calc', 'impress'].includes(family) ? OFFICE_PREVIEW_VARIANTS : PREVIEW_VARIANTS;
  for (const { longSide, format, quality, cacheSuffix = '' } of variants) {
    const base = path.join(pagesDir, `${pdfDoc.key}-p${page}-${longSide}${cacheSuffix}`);
    const outFile = format === 'png' ? `${base}.png` : `${base}.jpg`;
    const candidates = format === 'png' ? [outFile] : [outFile, `${base}.png`];
    let file = candidates.find(util.isFile);
    if (!file) {
      tick(t('tickRendering', page));
      try {
        const rendered = await pdf.renderPage(eng, info, pdfDoc.file, page, { dpi: 600, maxSide: longSide, format, quality, outFile, renderer: 'auto', onTick: () => tick(t('tickRendering', page)) });
        file = rendered.file;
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

/** Render `page` of a recorded document; withImage:false only prepares and counts pages. */
async function renderRecord(record, page, tick, withImage) {
  const eng = await engines.detectEngines();
  const real = realpath(effectivePath(record));
  if (!real || !util.isFile(real)) {
    throw new OfficeError('NOT_FOUND', t('movedFile', record.name), t('movedFileHint'));
  }
  const stat = fs.statSync(real);
  const source = { path: real, family: record.family, root: record.root, display: record.display };
  const pdfDoc = await documentPdf(eng, source, 'render', tick);
  const info = await pdf.inspect(pdfDoc.file);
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
    labels: await pageLabels(source, info.pageCount),
    modifiedAt: new Date(stat.mtimeMs).toISOString(),
    revision: fileRevision(stat),
    renderer: pdfDoc.renderer,
  };
  if (withImage) view.image = await previewImage(eng, pdfDoc, info, current, tick, record.family);
  return { view, stat: { mtimeMs: stat.mtimeMs, size: stat.size } };
}

function docSummary(docId, record) {
  return {
    docId, name: record.name, path: record.display, kind: formats.FAMILY_LABEL[record.family], lastPage: record.lastPage || 1,
    editable: Boolean(record.editor) || path.extname(record.path).toLowerCase() === '.pptx',
    ...(record.editor ? { editor: record.editor } : {}),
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
  const docId = existing ? existing[0] : util.randomId(16);
  const base = existing ? existing[1] : {
    sessionId, path: source.path, root: source.root, display: source.display, name: path.basename(source.path), family: source.family, createdAt: Date.now(),
  };
  const page = Number.isInteger(params.page) ? params.page : (existing ? existing[1].lastPage : 1);
  const { view, stat } = await renderRecord(base, page, tick, true);
  await withIndex((index) => {
    // Rendering can finish after a sidebar save. Keep the current record's edited copy.
    const current = index[docId] || base;
    const renderedCurrent = current.editPath === base.editPath;
    index[docId] = { ...current, readOnly: (params.ctx || {}).readOnly === true, lastPage: view.page, lastUsed: Date.now(), ...(renderedCurrent ? stat : {}) };
    const mine = Object.entries(index).filter(([, r]) => r.sessionId === sessionId).sort((a, b) => b[1].lastUsed - a[1].lastUsed);
    for (const [id] of mine.slice(MAX_DOCS_PER_SESSION)) delete index[id];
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
  const { view, stat } = await renderRecord(record, params.page, tick, true);
  if (params.remember !== false) {
    await withIndex((index) => {
      if (!index[params.docId]) return { dirty: false };
      index[params.docId] = { ...index[params.docId], lastPage: view.page, lastUsed: Date.now(), mtimeMs: stat.mtimeMs, size: stat.size };
    });
  }
  return { result: { docId: params.docId, ...view, updated: Boolean(params.refresh && changed) } };
}

/** The file the sidebar shows: the edited copy once the user saved a change, otherwise the original. */
function effectivePath(record) {
  return record.editPath && util.isFile(record.editPath) ? record.editPath : record.path;
}

async function fileChanged(record) {
  try {
    const stat = await fsp.stat(effectivePath(record));
    return stat.mtimeMs !== record.mtimeMs || stat.size !== record.size;
  } catch { return true; }
}

/** Sidebar polling: has the file changed since the page on screen was rendered? (a stat only) */
async function previewCheck(params) {
  const sessionId = checkSession(params.sessionId);
  const record = await withIndex((index) => ({ dirty: false, value: sessionRecord(index, params.docId, sessionId) }));
  const stat = await fsp.stat(effectivePath(record)).catch(() => null);
  const exists = stat?.isFile() === true;
  if (!exists) return { result: { exists, changed: false } };
  const revision = fileRevision(stat);
  const changed = typeof params.revision === 'string' ? revision !== params.revision :
    stat.mtimeMs !== record.mtimeMs || stat.size !== record.size;
  return { result: { exists, changed, revision } };
}

function fileRevision(stat) {
  return `${stat.ino}:${stat.size}:${stat.mtimeMs}:${stat.ctimeMs}`;
}

/** Sidebar: forget a file in this task's list. */
async function previewForget(params) {
  const sessionId = checkSession(params.sessionId);
  await withIndex((index) => {
    sessionRecord(index, params.docId, sessionId);
    delete index[params.docId];
  });
  return previewState(params);
}

module.exports = {
  previewOpen, previewState, previewPage, previewCheck, previewForget,
  // shared with the presentation, Word and Excel editors
  withIndex, checkSession, sessionRecord, previewImage, effectivePath, docSummary, MAX_DOCS_PER_SESSION,
};
