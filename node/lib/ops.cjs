'use strict';
// The LibreOffice-backed operations behind the plugin tools (render, convert, recalculate,
// preview). Every path is checked against the task's working folder handed over by Cindy.

const fs = require('node:fs');
const fsp = require('node:fs/promises');
const path = require('node:path');
const crypto = require('node:crypto');
const util = require('./util.cjs');
const { OfficeError } = util;
const formats = require('./formats.cjs');
const engines = require('./engines.cjs');
const soffice = require('./soffice.cjs');
const msoffice = require('./msoffice.cjs');
const pdf = require('./pdf.cjs');
const ooxml = require('./ooxml.cjs');
const { dirs, realpath, resolveInput, resolveOutput, display } = require('./paths.cjs');
const { t } = require('./i18n.cjs');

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

// ------------------------------------------------------------------------- operations

async function status(params) {
  if (params && params.refresh) msoffice.forget();
  const eng = await engines.detectEngines(true);
  const hints = engines.installHints();
  const office = await msoffice.status();
  return {
    platform: eng.platform,
    microsoftOffice: office,
    documentRenderer: office.available ? 'Microsoft Office' : eng.soffice ? 'LibreOffice' : null,
    libreoffice: eng.soffice ? { available: true, path: eng.soffice.path, version: eng.soffice.version } : { available: false, install: hints.libreoffice },
    poppler: eng.poppler ? { available: true, path: eng.poppler.pdftoppm, version: eng.poppler.version } : { available: false, install: hints.poppler },
    quicklook: Boolean(eng.quicklook),
    pageRenderer: eng.poppler ? 'poppler' : eng.quicklook ? 'quicklook' : eng.soffice ? 'libreoffice' : null,
    officeFontFolders: engines.officeFontDirs(),
    canRenderOffice: Boolean(eng.soffice || office.available),
    canRenderPdf: Boolean(eng.poppler || eng.quicklook || eng.soffice),
    inputs: formats.supportedInputs(),
  };
}

async function render(params, tick) {
  await housekeeping();
  const ctx = params.ctx || {};
  const source = resolveInput(params.input, ctx);
  const dpi = clampDpi(params.dpi);
  const renderer = checkRenderer(params.renderer);
  const eng = await engines.detectEngines();
  if (source.family === 'pdf' && !eng.poppler && !eng.quicklook && !eng.soffice) {
    throw new OfficeError('ENGINE_UNAVAILABLE', t('noPdfRenderer'), `${engines.installHints().poppler} ${engines.installHints().libreoffice}`);
  }
  const pdfDoc = await documentPdf(eng, source, 'render', tick);
  const info = await pdf.inspect(pdfDoc.file);
  if (!info.pageCount) throw new OfficeError('RENDER_FAILED', t('noPagesToRender'));
  const labels = await pageLabels(source, info.pageCount);
  let pages = parsePages(params.pages, info.pageCount);
  if (params.sheet !== undefined && params.sheet !== null) {
    if (source.family !== 'calc') throw new OfficeError('INVALID_ARGS', t('sheetOnlySpreadsheets'));
    if (!labels) throw new OfficeError('INVALID_ARGS', t('sheetsUnmatched'), t('sheetsUnmatchedHint'));
    const index = labels.indexOf(params.sheet);
    if (index < 0) throw new OfficeError('INVALID_ARGS', t('noVisibleSheet', JSON.stringify(params.sheet)), t('visibleSheets', labels.join(', ')));
    pages = [index + 1];
  }
  let truncated = 0;
  if (!pages) {
    pages = Array.from({ length: Math.min(info.pageCount, MAX_RENDER_PAGES) }, (_, i) => i + 1);
    truncated = info.pageCount - pages.length;
  } else if (pages.length > MAX_RENDER_PAGES) {
    throw new OfficeError('INVALID_ARGS', t('maxRenderPages', MAX_RENDER_PAGES));
  }

  const outDir = path.join(dirs().renders, `${Date.now()}-${util.randomId(4)}`);
  await fsp.mkdir(outDir, { recursive: true });
  const stem = path.basename(source.path, path.extname(source.path)).replace(/[^\p{L}\p{N}._-]+/gu, '_').slice(0, 60) || 'document';
  const rendered = [];
  const images = [];
  let usedRenderer = null;
  const scratch = await util.makeTempDir(path.join(dirs().temp, 'work'), 'inline-');
  try {
  for (const page of pages) {
    tick(t('tickRenderingOf', page, info.pageCount));
    // Small sheets export as tiny pages; raise their resolution so the text stays readable.
    const natural = pdf.pixelSize(info.pages[page - 1], dpi, Infinity).longSide;
    const pageDpi = source.family === 'calc' && natural < 900 ? Math.min(600, Math.ceil((dpi * 900) / natural)) : dpi;
    const r = await pdf.renderPage(eng, info, pdfDoc.file, page, { dpi: pageDpi, maxSide: 4096, format: 'png', outFile: path.join(outDir, `${stem}-p${page}.png`), renderer, onTick: () => tick(t('tickRendering', page)) });
    usedRenderer = r.renderer;
    rendered.push({ page, label: labels ? labels[page - 1] : undefined, path: r.file, width: r.width, height: r.height });
    if (images.length < 2) {
      const inline = await encodeInline(eng, info, pdfDoc.file, page, r, scratch, renderer).catch(() => null);
      if (inline) { images.push(inline); rendered[rendered.length - 1].shownInline = true; }
    }
  }
  } finally {
    await util.removeQuietly(scratch);
  }
  const notes = [];
  notes.push(...pdfDoc.notes);
  if (truncated > 0) notes.push(t('noteTruncatedPages', pages.length, info.pageCount));
  if (rendered.length > images.length) notes.push(t('notePngSaved'));
  if (pdfDoc.engine === 'libreoffice') notes.push(t('noteLoLayout'));
  if (source.family === 'calc') notes.push(pdfDoc.engine === 'office' ? t('noteExcelPages') : t('noteSheetPages'));
  return {
    result: {
      input: source.display,
      kind: formats.FAMILY_LABEL[source.family],
      pageCount: info.pageCount,
      ...(labels ? { sheets: labels } : {}),
      rendered,
      converter: source.family === 'pdf' ? undefined : pdfDoc.renderer,
      pageRenderer: usedRenderer,
      fonts: await fontReport(source, info.doc),
      notes,
    },
    images,
  };
}

async function convert(params, tick) {
  await housekeeping();
  const ctx = params.ctx || {};
  const source = resolveInput(params.input, ctx);
  const format = String(params.format || '').toLowerCase().replace(/^\./, '');
  if (source.family === 'pdf') {
    throw new OfficeError('UNSUPPORTED_FORMAT', t('pdfNoBack'), t('pdfNoBackHint'));
  }
  const filters = formats.CONVERT_FILTERS[source.family];
  if (!filters[format]) {
    throw new OfficeError('UNSUPPORTED_FORMAT', t('cannotConvertTo', formats.FAMILY_LABEL[source.family], format), t('chooseOneOf', Object.keys(filters).join(', ')));
  }
  if (params.sheet !== undefined && format !== 'csv') throw new OfficeError('INVALID_ARGS', t('sheetOnlyCsv'));
  const eng = await engines.detectEngines();
  const ext = `.${format}`;
  if (format === 'csv') return convertCsv(eng, source, ctx, params, tick);

  const saved = await saveWith(eng, source, format, filters[format], { tick });
  const { result } = saved;
  try {
    const produced = result.files.find((f) => f.toLowerCase().endsWith(ext)) || result.files[0];
    const target = resolveOutput(source, ctx, params.output, ext);
    if (target.path === source.path) {
      throw new OfficeError('OUTPUT_IS_INPUT', t('outputIsInput'), t('outputIsInputHint'));
    }
    await util.publishFile(produced, target.path, Boolean(params.overwrite) && !target.temporary);
    const bytes = (await fsp.stat(target.path)).size;
    return {
      result: {
        input: source.display,
        format,
        output: display(target.path, source.root),
        bytes,
        convertedWith: saved.by,
        ...(saved.notes.length || target.temporary ? { notes: [...saved.notes, ...(target.temporary ? [t('noteReadOnlyTemp')] : [])] } : {}),
      },
    };
  } finally {
    await util.removeQuietly(result.work);
  }
}

async function convertCsv(eng, source, ctx, params, tick) {
  const sheets = await ooxml.workbookSheets(source.path).catch(() => []);
  let number = -1;
  if (params.sheet !== undefined && params.sheet !== null) {
    if (typeof params.sheet !== 'string') throw new OfficeError('INVALID_ARGS', t('sheetExactName'));
    const index = sheets.findIndex((s) => s.name === params.sheet);
    if (index < 0) throw new OfficeError('INVALID_ARGS', t('noSheet', JSON.stringify(params.sheet)), sheets.length ? t('sheetsList', sheets.map((s) => s.name).join(', ')) : undefined);
    number = index + 1;
  } else if (sheets.length <= 1 || path.extname(source.path).toLowerCase() === '.csv') {
    number = 1;
  }
  tick(t('tickExportingCsv'));
  const result = await soffice.convert(eng, { input: source.path, filter: formats.csvFilter(number), onTick: () => tick(t('tickStillExporting')) });
  try {
    const csvs = result.files.filter((f) => f.toLowerCase().endsWith('.csv'));
    if (!csvs.length) throw new OfficeError('CONVERSION_FAILED', t('noCsvProduced'));
    if (csvs.length > 1 && params.output && !/[\\/]$/.test(params.output)
      && !util.isDir(path.isAbsolute(params.output) ? params.output : path.join(source.root, params.output))) {
      throw new OfficeError('INVALID_ARGS', t('csvNeedsFolder'));
    }
    const stem = path.basename(source.path, path.extname(source.path));
    const outputs = [];
    for (const file of csvs) {
      // LibreOffice names per-sheet exports document-<Sheet>.csv and a whole-file export document.csv.
      const sheetName = path.basename(file, '.csv').replace(/^document-?/, '') || (sheets[0] && sheets[0].name) || '';
      const safeSheet = sheetName.replace(/[\\/:*?"<>|]/g, '_');
      const fileStem = csvs.length > 1 || params.sheet ? `${stem}-${safeSheet}` : stem;
      const target = resolveOutput(source, ctx, params.output, '.csv', fileStem);
      if (target.path === source.path) throw new OfficeError('OUTPUT_IS_INPUT', t('outputIsInput'), t('outputIsInputHint'));
      await util.publishFile(file, target.path, Boolean(params.overwrite) && !target.temporary);
      outputs.push({ sheet: sheetName || undefined, output: display(target.path, source.root), bytes: (await fsp.stat(target.path)).size });
    }
    return {
      result: {
        input: source.display,
        format: 'csv',
        outputs,
        note: [t('noteCsvValues'), ...(ctx.readOnly ? [t('noteCsvReadOnly')] : [])].join(' '),
      },
    };
  } finally {
    await util.removeQuietly(result.work);
  }
}

async function recalculate(params, tick) {
  await housekeeping();
  const ctx = params.ctx || {};
  const source = resolveInput(params.input, ctx);
  const inputExt = path.extname(source.path).toLowerCase().slice(1);
  if (source.family !== 'calc' || inputExt === 'csv') {
    throw new OfficeError('UNSUPPORTED_FORMAT', t('recalcNeedsWorkbook'));
  }
  const format = String(params.format || (inputExt === 'xlsm' || inputExt === 'ods' || inputExt === 'xls' ? inputExt : 'xlsx')).toLowerCase();
  if (!formats.RECALC_FILTERS[format]) throw new OfficeError('INVALID_ARGS', t('formatOneOf', Object.keys(formats.RECALC_FILTERS).join(', ')));
  const eng = await engines.detectEngines();
  const ext = `.${format}`;
  const stem = `${path.basename(source.path, path.extname(source.path))}.recalculated`;
  let target;
  const replaceInput = params.output && !ctx.readOnly
    && path.resolve(path.isAbsolute(params.output) ? params.output : path.join(source.root, params.output)) === source.path;
  if (replaceInput) {
    if (!params.overwrite) throw new OfficeError('OUTPUT_EXISTS', t('outputIsWorkbook'), t('outputIsWorkbookHint'));
    if (path.extname(source.path).toLowerCase() !== ext) throw new OfficeError('INVALID_ARGS', t('replaceSameFormat'));
    target = { path: source.path, temporary: false };
  } else {
    target = resolveOutput(source, ctx, params.output, ext, params.output ? undefined : stem);
  }

  const saved = await saveWith(eng, source, format, formats.RECALC_FILTERS[format],
    { tick, recalc: true, profile: 'recalc', tickKey: 'tickRecalculating', stillKey: 'tickStillRecalculating' });
  const { result } = saved;
  try {
    const produced = result.files.find((f) => f.toLowerCase().endsWith(ext)) || result.files[0];
    const report = format === 'xlsx' || format === 'xlsm' ? await ooxml.formulaReport(produced).catch(() => null) : null;
    await util.publishFile(produced, target.path, replaceInput || (Boolean(params.overwrite) && !target.temporary));
    const notes = [...saved.notes, saved.engine === 'office' ? t('noteRecalcExcel', saved.by) : t('noteRecalcResaved')];
    if (target.temporary) notes.push(t('noteRecalcReadOnly'));
    if (!report) notes.push(t('noteErrorCellsXlsx'));
    return {
      result: {
        input: source.display,
        output: display(target.path, source.root),
        recalculatedWith: saved.by,
        replacedInput: replaceInput || undefined,
        ...(report ? { formulas: report.formulas, errorCount: report.errors, errorCells: report.samples, bySheet: report.bySheet } : {}),
        notes,
      },
    };
  } finally {
    await util.removeQuietly(result.work);
  }
}

// --------------------------------------------------------------------------- preview
// Previews are bound to the task (session) that opened them: the sidebar page of that task
// can only page through files the AI opened there with document_preview.

const MAX_DOCS_PER_SESSION = 12;
const SESSION_RE = /^[A-Za-z0-9._:-]{1,128}$/;
const DOC_RE = /^[0-9a-f]{32}$/;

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

async function previewImage(eng, pdfDoc, info, page, tick) {
  const pagesDir = dirs().pages;
  await fsp.mkdir(pagesDir, { recursive: true });
  for (const longSide of [PREVIEW_LONG_SIDE, 1200, 900]) {
    const base = path.join(pagesDir, `${pdfDoc.key}-p${page}-${longSide}`);
    let file = [`${base}.jpg`, `${base}.png`].find(util.isFile);
    if (!file) {
      tick(t('tickRendering', page));
      const r = await pdf.renderPage(eng, info, pdfDoc.file, page, { dpi: 600, maxSide: longSide, format: 'jpeg', quality: 80, outFile: `${base}.jpg`, renderer: 'auto', onTick: () => tick(t('tickRendering', page)) });
      file = r.file;
    }
    const { width, height } = pdf.pixelSize(info.pages[page - 1], 600, longSide);
    const data = (await fsp.readFile(file)).toString('base64');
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
    renderer: pdfDoc.renderer,
  };
  if (withImage) view.image = await previewImage(eng, pdfDoc, info, current, tick);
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

/** Sidebar: one page as an image. refresh re-reads the file; the page shown is remembered. */
async function previewPage(params, tick) {
  await housekeeping();
  const sessionId = checkSession(params.sessionId);
  const record = await withIndex((index) => ({ dirty: false, value: sessionRecord(index, params.docId, sessionId) }));
  const changed = await fileChanged(record);
  const { view, stat } = await renderRecord(record, params.page, tick, true);
  await withIndex((index) => {
    if (!index[params.docId]) return { dirty: false };
    index[params.docId] = { ...index[params.docId], lastPage: view.page, lastUsed: Date.now(), mtimeMs: stat.mtimeMs, size: stat.size };
  });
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
  const exists = util.isFile(effectivePath(record));
  return { result: { exists, changed: exists ? await fileChanged(record) : false } };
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
  status, render, convert, recalculate, previewOpen, previewState, previewPage, previewCheck, previewForget,
  // shared with the presentation editor (deck.cjs)
  internal: { housekeeping, documentPdf, previewImage, withIndex, checkSession, sessionRecord, effectivePath, docSummary, MAX_DOCS_PER_SESSION },
};
