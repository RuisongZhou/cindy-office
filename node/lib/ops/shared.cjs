'use strict';
// Helpers shared by the operations and the previews: cache housekeeping, the PDF made from a
// document (by Microsoft Office or LibreOffice, cached by content), page labels, font reports
// and inline page images.

const fsp = require('node:fs/promises');
const path = require('node:path');
const crypto = require('node:crypto');
const util = require('../util.cjs');
const { OfficeError } = util;
const formats = require('../formats.cjs');
const engines = require('../engines.cjs');
const soffice = require('../soffice.cjs');
const msoffice = require('../msoffice.cjs');
const pdf = require('../pdf.cjs');
const ooxml = require('../ooxml.cjs');
const { dirs } = require('../paths.cjs');
const { t } = require('../i18n.cjs');

const MAX_RENDER_PAGES = 20;
const INLINE_LONG_SIDE = 1100;
const PREVIEW_LONG_SIDE = 1600;
const MAX_PREVIEW_BASE64 = 850 * 1024; // one worker reply line is capped at 1 MB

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
  await util.pruneOlderThan(path.join(d.cache, 'document-editor'), 30 * 24 * 3600 * 1000);
}

// ------------------------------------------------------------------------- PDF cache

/**
 * The document as a PDF, made by Microsoft Office when it is installed and can open the file,
 * otherwise by LibreOffice. Cached by content and by the engine that made it.
 * Returns { file, cached, key, engine: 'office' | 'libreoffice', renderer, notes }.
 */
async function documentPdf(eng, source, mode, tick) {
  if (source.family === 'pdf') return { file: source.path, cached: true, key: await util.sha256File(source.path), notes: [] };
  const contentHash = await util.sha256File(source.path);
  const notes = [];
  const office = await msoffice.pick(source.path, 'pdf');
  const attempts = [];
  // A recently failing Office app is skipped while LibreOffice can stand in; never when it cannot.
  if (office && (!office.skipped || !eng.soffice)) attempts.push('office');
  else if (office) notes.push(t('noteOfficeFallback', office.label, office.skipped.message));
  if (eng.soffice) attempts.push('libreoffice');
  if (!attempts.length) throw new OfficeError('ENGINE_UNAVAILABLE', t('loMissing'), engines.installHints().libreoffice);
  for (const engine of attempts) {
    const id = engine === 'office' ? `ms|${office.key}|${office.version}` : `lo|${eng.soffice.path}|${eng.soffice.version}`;
    const key = crypto.createHash('sha256').update(`${contentHash}|${path.extname(source.path).toLowerCase()}|${mode}|${id}|v2`).digest('hex');
    const renderer = engine === 'office' ? `Microsoft ${office.label} ${office.version || ''}`.trim() : `LibreOffice ${eng.soffice.version || ''}`.trim();
    const cached = path.join(dirs().pdf, `${key}.pdf`);
    if (util.isFile(cached)) {
      const now = new Date();
      await fsp.utimes(cached, now, now).catch(() => {});
      return { file: cached, cached: true, key, engine, renderer, notes };
    }
    let result;
    try {
      if (engine === 'office') {
        result = await msoffice.save(office.key, source.path, 'pdf', { tick });
      } else {
        tick(t('tickConverting'));
        const filter = mode === 'render' ? formats.renderPdfFilter(source.family) : formats.CONVERT_FILTERS[source.family].pdf;
        result = await soffice.convert(eng, { input: source.path, filter, onTick: () => tick(t('tickStillConverting')) });
      }
    } catch (error) {
      if (engine === 'office' && attempts.length > 1 && error instanceof OfficeError) {
        notes.push(t('noteOfficeFallback', office.label, error.message));
        continue;
      }
      throw error;
    }
    try {
      const produced = result.files.find((f) => f.toLowerCase().endsWith('.pdf'));
      if (!produced) throw new OfficeError('CONVERSION_FAILED', t('noPdfProduced'));
      await fsp.mkdir(dirs().pdf, { recursive: true });
      await fsp.rename(produced, cached).catch(async () => { await fsp.copyFile(produced, cached); });
    } finally {
      await util.removeQuietly(result.work);
    }
    util.trimDirectory(dirs().pdf, 1024 * 1024 * 1024, 300).catch(() => {});
    return { file: cached, cached: false, key, engine, renderer, notes };
  }
  throw new OfficeError('ENGINE_UNAVAILABLE', t('loMissing'), engines.installHints().libreoffice);
}

/**
 * Save `source` as `format` with Microsoft Office when it can, otherwise with LibreOffice
 * (`loFilter`). Returns { result: { work, files }, by, notes }.
 */
async function saveWith(eng, source, format, loFilter, options) {
  const { tick, recalc = false, profile = 'default', tickKey = 'tickConverting', stillKey = 'tickStillConverting' } = options;
  const notes = [];
  const office = await msoffice.pick(source.path, format);
  if (office && (!office.skipped || !eng.soffice)) {
    try {
      const result = await msoffice.save(office.key, source.path, format, { tick, recalc });
      return { result, by: `Microsoft ${office.label} ${office.version || ''}`.trim(), engine: 'office', notes };
    } catch (error) {
      if (!eng.soffice || !(error instanceof OfficeError)) throw error;
      notes.push(t('noteOfficeFallback', office.label, error.message));
    }
  } else if (office) {
    notes.push(t('noteOfficeFallback', office.label, office.skipped.message));
  }
  tick(t(tickKey));
  const result = await soffice.convert(eng, { input: source.path, filter: loFilter, profile, onTick: () => tick(t(stillKey)) });
  return { result, by: `LibreOffice ${(eng.soffice && eng.soffice.version) || ''}`.trim(), engine: 'libreoffice', notes };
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
  if (source.family === 'pdf') return null;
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
  if (renderer === 'poppler' || renderer === 'libreoffice') return renderer;
  throw new OfficeError('INVALID_ARGS', t('rendererValues'));
}

async function encodeInline(eng, info, pdfFile, page, rendered, scratch, renderer) {
  if (eng.poppler && renderer !== 'libreoffice') {
    const r = await pdf.renderPage(eng, info, pdfFile, page, { dpi: 144, maxSide: INLINE_LONG_SIDE, format: 'jpeg', quality: 70, outFile: path.join(scratch, `inline-${page}.jpg`), renderer: 'poppler' });
    return { data: (await fsp.readFile(r.file)).toString('base64') };
  }
  if (eng.quicklook) {
    const out = path.join(scratch, `inline-${page}.jpg`);
    await util.run(eng.quicklook.sips, ['-Z', String(INLINE_LONG_SIDE), '-s', 'format', 'jpeg', '-s', 'formatOptions', '70', rendered.file, '--out', out], { timeoutMs: 60000 });
    if (util.isFile(out)) return { data: (await fsp.readFile(out)).toString('base64') };
  }
  const stat = await fsp.stat(rendered.file);
  if (stat.size > 6 * 1024 * 1024) return null;
  return { data: (await fsp.readFile(rendered.file)).toString('base64') };
}

module.exports = {
  housekeeping, documentPdf, saveWith, pageLabels, fontReport, parsePages, clampDpi, checkRenderer, encodeInline,
  MAX_RENDER_PAGES, INLINE_LONG_SIDE, PREVIEW_LONG_SIDE, MAX_PREVIEW_BASE64,
};
