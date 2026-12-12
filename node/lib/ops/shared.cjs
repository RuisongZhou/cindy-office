'use strict';
// Helpers shared by the operations and the previews: cache housekeeping, the PDF made by
// Microsoft Office (cached by content), page labels, font reports and inline page images.

const fs = require('node:fs');
const fsp = require('node:fs/promises');
const { pipeline } = require('node:stream/promises');
const path = require('node:path');
const crypto = require('node:crypto');
const util = require('../util.cjs');
const { OfficeError } = util;
const formats = require('../formats.cjs');
const msoffice = require('../msoffice.cjs');
const pdf = require('../pdf.cjs');
const ooxml = require('../ooxml.cjs');
const { dirs, statRecordedPath, withRecordedFile, sameFile, recordedFileUnavailable } = require('../paths.cjs');
const { t } = require('../i18n.cjs');

const MAX_RENDER_PAGES = 20;
const INLINE_LONG_SIDE = 1100;
const PREVIEW_LONG_SIDE = 1600;
const MAX_PREVIEW_BASE64 = 850 * 1024; // one worker reply line is capped at 1 MB
const RENDER_TRIM_INTERVAL_MS = 60 * 1000;
// A worker request can live for 15 minutes. Protect snapshots recently handed to an engine.
const RENDER_SNAPSHOT_GRACE_MS = 16 * 60 * 1000;
let lastRenderInputTrim = -Infinity;
let renderInputTrim = null;

function trimRenderInputs(root) {
  const now = Date.now();
  if (renderInputTrim || now - lastRenderInputTrim < RENDER_TRIM_INTERVAL_MS) return renderInputTrim;
  lastRenderInputTrim = now;
  renderInputTrim = util.trimDirectory(root, 512 * 1024 * 1024, 128, {
    maxAgeMs: 24 * 3600 * 1000, protectMs: RENDER_SNAPSHOT_GRACE_MS,
  }).catch(() => {}).finally(() => { renderInputTrim = null; });
  return renderInputTrim;
}

let housekeepingDone = false;
async function housekeeping() {
  if (housekeepingDone) return;
  housekeepingDone = true;
  const d = dirs();
  await util.pruneOlderThan(d.renders, 24 * 3600 * 1000);
  await util.pruneOlderThan(d.outputs, 24 * 3600 * 1000);
  await util.pruneOlderThan(d.backups, 24 * 3600 * 1000);
  await util.pruneOlderThan(path.join(d.temp, 'work'), 3600 * 1000);
  await util.trimDirectory(d.pdf, 1024 * 1024 * 1024, 300);
  await util.trimDirectory(d.pages, 300 * 1024 * 1024, 2000);
  await trimRenderInputs(path.join(d.cache, 'render-inputs'));
  await util.pruneOlderThan(path.join(d.cache, 'document-editor'), 30 * 24 * 3600 * 1000);
}

/** Pass a verified snapshot to path-only renderers; reuse it across pages of the same revision. */
async function stageRenderSource(verified, family, display) {
  const root = path.join(dirs().cache, 'render-inputs');
  const { dev, ino, size, mtimeMs, ctimeMs } = verified.stat;
  const key = crypto.createHash('sha256').update(JSON.stringify([verified.path, dev, ino, size, mtimeMs, ctimeMs])).digest('hex');
  const file = path.join(root, key + path.extname(verified.path));
  await util.shared(file, async () => {
    await withRecordedFile(verified, async (handle) => {
      const cached = statRecordedPath(file, verified.name);
      if (cached?.isFile() && cached.size === size) {
        // A touch invalidates the content hash. Renew only when less than a full
        // worker request (15 minutes) plus a clock margin remains before eviction.
        const now = Date.now();
        if (now - cached.mtimeMs >= 30000) await fsp.utimes(file, new Date(now), new Date(now));
        return;
      }
      await fsp.mkdir(root, { recursive: true, mode: 0o700 });
      const staging = `${file}.${util.randomId(6)}.tmp`;
      try {
        await pipeline(handle.createReadStream({ autoClose: false }), fs.createWriteStream(staging, { flags: 'wx', mode: 0o600 }));
        if (!sameFile(verified.stat, await handle.stat())) throw recordedFileUnavailable(verified.name);
        await fsp.rename(staging, file);
        void trimRenderInputs(root);
      } finally { await util.removeQuietly(staging); }
    });
  });
  return { path: file, root, family, display, inputPath: verified.path, taskRoot: verified.root };
}

// ------------------------------------------------------------------------- PDF cache (MS Office)

function hasPdfRasterizer(eng) {
  return Boolean(eng && (eng.poppler || eng.quicklook));
}

/**
 * Produce a cached PDF for `source`:
 * - PDF inputs return themselves immediately.
 * - Office inputs use Microsoft Office when installed and a PDF rasterizer is available.
 * - When no Microsoft Office app handles the file (or no PDF rasterizer exists) and it is a
 *   modern .docx/.xlsx/.pptx, returns `{ fallback: true, notes }` so callers render directly via
 *   bundled OfficeCLI. When the Office app is installed but fails, its error is thrown.
 */
async function tryOfficePdf(eng, source, mode, tick, { requireRasterizer = true } = {}) {
  if (source.family === 'pdf') {
    return { file: source.path, cached: true, key: await util.sha256File(source.path), engine: 'pdf', notes: [] };
  }
  const canFallback = formats.isModernOffice(source.path);
  const notes = [];
  if (requireRasterizer && !hasPdfRasterizer(eng)) {
    if (canFallback) return { fallback: true, notes };
    throw new OfficeError('ENGINE_UNAVAILABLE', t('noPdfRenderer'), require('../engines.cjs').installHints().poppler);
  }
  const office = await msoffice.pick(source.path, 'pdf');
  if (!office) {
    if (canFallback) return { fallback: true, notes };
    throw new OfficeError('ENGINE_UNAVAILABLE', t('msRequiredForFormat', formats.extOf(source.path)), t('msRequiredHint'));
  }
  // Office is installed for this file: pictures come from it or not at all. When it fails, the
  // error (what went wrong, what to do) is shown instead of a picture from bundled OfficeCLI.
  if (office.skipped) {
    throw new OfficeError(office.skipped.code || 'OFFICE_NOT_RESPONDING', office.skipped.message, office.skipped.hint);
  }

  const contentHash = await util.sha256File(source.path);
  const id = `ms|${office.key}|${office.version}`;
  const key = crypto.createHash('sha256').update(`${contentHash}|${formats.extOf(source.path)}|${mode}|${id}|v2`).digest('hex');
  const renderer = `Microsoft ${office.label} ${office.version || ''}`.trim();
  const cached = path.join(dirs().pdf, `${key}.pdf`);
  if (util.isFile(cached)) {
    const now = new Date();
    await fsp.utimes(cached, now, now).catch(() => {});
    return { file: cached, cached: true, key, engine: 'office', renderer, notes };
  }

  // One export per document: the pages asked for while Office works wait for the same PDF
  // (each used to export the whole document again, one after another in Office's queue).
  await util.shared(`office-pdf|${cached}`, async (progress) => {
    if (util.isFile(cached)) return;
    const result = await msoffice.save(office.key, source.path, 'pdf', { tick: progress, source });
    try {
      const produced = result.files.find((f) => f.toLowerCase().endsWith('.pdf'));
      if (!produced) throw new OfficeError('CONVERSION_FAILED', t('noPdfProduced'));
      await fsp.mkdir(dirs().pdf, { recursive: true });
      await fsp.rename(produced, cached).catch(async () => { await fsp.copyFile(produced, cached); });
    } finally {
      await util.removeQuietly(result.work);
    }
    util.trimDirectory(dirs().pdf, 1024 * 1024 * 1024, 300).catch(() => {});
  }, tick);
  return { file: cached, cached: false, key, engine: 'office', renderer, notes };
}

/** Page labels: sheet names for workbooks when they line up with the exported pages. */
async function pageLabels(source, pageCount) {
  if (source.family !== 'calc') return null;
  const sheets = await ooxml.workbookSheets(source.path).catch(() => []);
  const visible = sheets.filter((s) => !s.hidden).map((s) => s.name);
  return visible.length === pageCount ? visible : null;
}

function normalizeFont(name) {
  return name.toLowerCase()
    .replace(/[-_ ](regular|bold|italic|oblique|light|medium|semibold|demibold|black|heavy|thin|book|roman|w\d)+$/g, '')
    .replace(/[\s\-_]/g, '');
}

async function fontReport(source, doc) {
  if (source.family === 'pdf' || !doc) return null;
  const requested = await ooxml.requestedFonts(source.path).catch(() => []);
  const used = pdf.embeddedFonts(doc);
  const usedNorm = used.map(normalizeFont);
  const notRendered = requested.filter((r) => {
    const n = normalizeFont(r);
    return n && !usedNorm.some((u) => u === n || u.startsWith(n) || n.startsWith(u));
  });
  return { usedInRender: used.slice(0, 20), namedButNotRendered: notRendered.slice(0, 20) };
}

function parsePages(pages, pageCount) {
  if (pages === undefined || pages === null) return null;
  if (!Array.isArray(pages) || !pages.length) throw new OfficeError('INVALID_ARGS', t('pagesArray'));
  const list = [];
  for (const p of pages) {
    if (!Number.isInteger(p) || p < 1) throw new OfficeError('INVALID_ARGS', t('badPage', JSON.stringify(p)));
    if (p > pageCount) throw new OfficeError('INVALID_ARGS', t('noSuchPage', p, pageCount));
    if (!list.includes(p)) list.push(p);
  }
  return list;
}

function clampDpi(dpi) {
  if (dpi === undefined || dpi === null) return 144;
  if (!Number.isInteger(dpi) || dpi < 24 || dpi > 600) throw new OfficeError('INVALID_ARGS', t('dpiRange'));
  return dpi;
}

function checkRenderer(renderer) {
  if (renderer === undefined || renderer === null || renderer === 'auto') return 'auto';
  if (renderer === 'poppler') return renderer;
  throw new OfficeError('INVALID_ARGS', t('rendererValues'));
}

async function encodeInline(eng, info, pdfFile, page, rendered, scratch, renderer) {
  if (eng.poppler) {
    const r = await pdf.renderPage(eng, info, pdfFile, page, { dpi: 144, maxSide: INLINE_LONG_SIDE, format: 'jpeg', quality: 70, outFile: path.join(scratch, `inline-${page}.jpg`), renderer: 'poppler' });
    return { data: (await fsp.readFile(r.file)).toString('base64') };
  }
  return encodeInlineImage(eng, rendered.file, scratch, page);
}

/** Encode an already-rendered PNG (e.g. from OfficeCLI screenshot) for inline model display. */
async function encodeInlineImage(eng, pngFile, scratch, page) {
  if (eng && eng.quicklook) {
    const out = path.join(scratch, `inline-${page}.jpg`);
    await util.run(eng.quicklook.sips, ['-Z', String(INLINE_LONG_SIDE), '-s', 'format', 'jpeg', '-s', 'formatOptions', '70', pngFile, '--out', out], { timeoutMs: 60000 });
    if (util.isFile(out)) return { data: (await fsp.readFile(out)).toString('base64') };
  }
  const stat = await fsp.stat(pngFile);
  if (stat.size > 6 * 1024 * 1024) return null;
  return { data: (await fsp.readFile(pngFile)).toString('base64') };
}

module.exports = {
  housekeeping,
  stageRenderSource,
  hasPdfRasterizer,
  tryOfficePdf,
  pageLabels,
  fontReport,
  parsePages,
  clampDpi,
  checkRenderer,
  encodeInline,
  encodeInlineImage,
  MAX_RENDER_PAGES,
  INLINE_LONG_SIDE,
  PREVIEW_LONG_SIDE,
  MAX_PREVIEW_BASE64,
};
