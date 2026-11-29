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
const pdf = require('./pdf.cjs');
const ooxml = require('./ooxml.cjs');
const { dirs, realpath, resolveInput, resolveOutput, display } = require('./paths.cjs');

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
}

// ------------------------------------------------------------------------- PDF cache

async function documentPdf(eng, source, mode, tick) {
  if (source.family === 'pdf') return { file: source.path, cached: true, key: await util.sha256File(source.path) };
  const contentHash = await util.sha256File(source.path);
  const version = eng.soffice ? `${eng.soffice.path}|${eng.soffice.version}` : 'none';
  const key = crypto.createHash('sha256').update(`${contentHash}|${path.extname(source.path).toLowerCase()}|${mode}|${version}|v1`).digest('hex');
  const cached = path.join(dirs().pdf, `${key}.pdf`);
  if (util.isFile(cached)) {
    const now = new Date();
    await fsp.utimes(cached, now, now).catch(() => {});
    return { file: cached, cached: true, key };
  }
  tick('Converting with LibreOffice…');
  const filter = mode === 'render' ? formats.renderPdfFilter(source.family) : formats.CONVERT_FILTERS[source.family].pdf;
  const result = await soffice.convert(eng, { input: source.path, filter, onTick: () => tick('LibreOffice is still converting…') });
  try {
    const produced = result.files.find((f) => f.toLowerCase().endsWith('.pdf'));
    if (!produced) throw new OfficeError('CONVERSION_FAILED', 'LibreOffice did not produce a PDF.');
    await fsp.mkdir(dirs().pdf, { recursive: true });
    await fsp.rename(produced, cached).catch(async () => { await fsp.copyFile(produced, cached); });
  } finally {
    await util.removeQuietly(result.work);
  }
  util.trimDirectory(dirs().pdf, 1024 * 1024 * 1024, 300).catch(() => {});
  return { file: cached, cached: false, key };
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
  if (!Array.isArray(pages) || !pages.length) throw new OfficeError('INVALID_ARGS', 'pages must be a non-empty array of page numbers starting at 1.');
  const list = [];
  for (const p of pages) {
    if (!Number.isInteger(p) || p < 1) throw new OfficeError('INVALID_ARGS', `Invalid page number ${JSON.stringify(p)}; pages start at 1.`);
    if (p > pageCount) throw new OfficeError('INVALID_ARGS', `Page ${p} does not exist; the document has ${pageCount} page(s).`);
    if (!list.includes(p)) list.push(p);
  }
  return list;
}

function clampDpi(dpi) {
  if (dpi === undefined || dpi === null) return 144;
  if (!Number.isInteger(dpi) || dpi < 24 || dpi > 600) throw new OfficeError('INVALID_ARGS', 'dpi must be an integer from 24 to 600.');
  return dpi;
}

function checkRenderer(renderer) {
  if (renderer === undefined || renderer === null || renderer === 'auto') return 'auto';
  if (renderer === 'poppler' || renderer === 'libreoffice') return renderer;
  throw new OfficeError('INVALID_ARGS', 'renderer must be "auto", "poppler" or "libreoffice".');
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

async function status() {
  const eng = await engines.detectEngines(true);
  const hints = engines.installHints();
  return {
    platform: eng.platform,
    libreoffice: eng.soffice ? { available: true, path: eng.soffice.path, version: eng.soffice.version } : { available: false, install: hints.libreoffice },
    poppler: eng.poppler ? { available: true, path: eng.poppler.pdftoppm, version: eng.poppler.version } : { available: false, install: hints.poppler },
    quicklook: Boolean(eng.quicklook),
    pageRenderer: eng.poppler ? 'poppler' : eng.quicklook ? 'quicklook' : eng.soffice ? 'libreoffice' : null,
    officeFontFolders: engines.officeFontDirs(),
    canRenderOffice: Boolean(eng.soffice),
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
    throw new OfficeError('ENGINE_UNAVAILABLE', 'No PDF renderer is available on this computer.', `${engines.installHints().poppler} ${engines.installHints().libreoffice}`);
  }
  const pdfDoc = await documentPdf(eng, source, 'render', tick);
  const info = await pdf.inspect(pdfDoc.file);
  if (!info.pageCount) throw new OfficeError('RENDER_FAILED', 'The document has no pages to render.');
  const labels = await pageLabels(source, info.pageCount);
  let pages = parsePages(params.pages, info.pageCount);
  if (params.sheet !== undefined && params.sheet !== null) {
    if (source.family !== 'calc') throw new OfficeError('INVALID_ARGS', 'sheet only applies to spreadsheets.');
    if (!labels) throw new OfficeError('INVALID_ARGS', 'The sheets of this workbook could not be matched to pages.', 'Pass pages instead; each visible sheet is one page in sheet order.');
    const index = labels.indexOf(params.sheet);
    if (index < 0) throw new OfficeError('INVALID_ARGS', `No visible sheet named ${JSON.stringify(params.sheet)}.`, `Visible sheets: ${labels.join(', ')}.`);
    pages = [index + 1];
  }
  let truncated = 0;
  if (!pages) {
    pages = Array.from({ length: Math.min(info.pageCount, MAX_RENDER_PAGES) }, (_, i) => i + 1);
    truncated = info.pageCount - pages.length;
  } else if (pages.length > MAX_RENDER_PAGES) {
    throw new OfficeError('INVALID_ARGS', `Render at most ${MAX_RENDER_PAGES} pages per call.`);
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
    tick(`Rendering page ${page} of ${info.pageCount}…`);
    // Small sheets export as tiny pages; raise their resolution so the text stays readable.
    const natural = pdf.pixelSize(info.pages[page - 1], dpi, Infinity).longSide;
    const pageDpi = source.family === 'calc' && natural < 900 ? Math.min(600, Math.ceil((dpi * 900) / natural)) : dpi;
    const r = await pdf.renderPage(eng, info, pdfDoc.file, page, { dpi: pageDpi, maxSide: 4096, format: 'png', outFile: path.join(outDir, `${stem}-p${page}.png`), renderer, onTick: () => tick(`Rendering page ${page}…`) });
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
  if (truncated > 0) notes.push(`Only the first ${pages.length} of ${info.pageCount} pages were rendered; pass pages to render others.`);
  if (rendered.length > images.length) notes.push('Pages not shown inline are saved as PNG files; open them with your image or file reading tool when needed.');
  if (source.family !== 'pdf') notes.push('Rendered with LibreOffice; layout can differ slightly from Microsoft Office, especially when fonts are substituted.');
  if (source.family === 'calc') notes.push('Each visible sheet is rendered as one page. Formulas show their saved results; run document_recalculate first when values may be stale.');
  return {
    result: {
      input: source.display,
      kind: formats.FAMILY_LABEL[source.family],
      pageCount: info.pageCount,
      ...(labels ? { sheets: labels } : {}),
      rendered,
      converter: source.family === 'pdf' ? undefined : `LibreOffice ${eng.soffice.version || ''}`.trim(),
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
    throw new OfficeError('UNSUPPORTED_FORMAT', 'PDF files cannot be converted back to Office formats with these tools.',
      'Use document_render to look at the pages, or a PDF text extractor (e.g. pypdf) to read the text.');
  }
  const filters = formats.CONVERT_FILTERS[source.family];
  if (!filters[format]) {
    throw new OfficeError('UNSUPPORTED_FORMAT', `This ${formats.FAMILY_LABEL[source.family]} file cannot be converted to ${format || '(missing format)'}.`,
      `Choose one of: ${Object.keys(filters).join(', ')}.`);
  }
  if (params.sheet !== undefined && format !== 'csv') throw new OfficeError('INVALID_ARGS', 'sheet only applies to CSV output.');
  const eng = await engines.detectEngines();
  const ext = `.${format}`;
  if (format === 'csv') return convertCsv(eng, source, ctx, params, tick);

  tick('Converting with LibreOffice…');
  const result = await soffice.convert(eng, { input: source.path, filter: filters[format], onTick: () => tick('LibreOffice is still converting…') });
  try {
    const produced = result.files.find((f) => f.toLowerCase().endsWith(ext)) || result.files[0];
    const target = resolveOutput(source, ctx, params.output, ext);
    if (target.path === source.path) {
      throw new OfficeError('OUTPUT_IS_INPUT', 'The output would replace the input file.', 'Choose a different output path; the original is kept by default.');
    }
    await util.publishFile(produced, target.path, Boolean(params.overwrite) && !target.temporary);
    const bytes = (await fsp.stat(target.path)).size;
    return {
      result: {
        input: source.display,
        format,
        output: display(target.path, source.root),
        bytes,
        ...(target.temporary ? { note: 'The task is read-only (plan mode), so the file was saved to a temporary folder instead of the working folder.' } : {}),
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
    if (typeof params.sheet !== 'string') throw new OfficeError('INVALID_ARGS', 'sheet must be the exact worksheet name.');
    const index = sheets.findIndex((s) => s.name === params.sheet);
    if (index < 0) throw new OfficeError('INVALID_ARGS', `No sheet named ${JSON.stringify(params.sheet)}.`, sheets.length ? `Sheets: ${sheets.map((s) => s.name).join(', ')}.` : undefined);
    number = index + 1;
  } else if (sheets.length <= 1 || path.extname(source.path).toLowerCase() === '.csv') {
    number = 1;
  }
  tick('Exporting CSV with LibreOffice…');
  const result = await soffice.convert(eng, { input: source.path, filter: formats.csvFilter(number), onTick: () => tick('LibreOffice is still exporting…') });
  try {
    const csvs = result.files.filter((f) => f.toLowerCase().endsWith('.csv'));
    if (!csvs.length) throw new OfficeError('CONVERSION_FAILED', 'LibreOffice did not produce a CSV file.');
    if (csvs.length > 1 && params.output && !/[\\/]$/.test(params.output)
      && !util.isDir(path.isAbsolute(params.output) ? params.output : path.join(source.root, params.output))) {
      throw new OfficeError('INVALID_ARGS', 'The workbook has several sheets, so output must be a folder (or pass sheet to export one sheet).');
    }
    const stem = path.basename(source.path, path.extname(source.path));
    const outputs = [];
    for (const file of csvs) {
      // LibreOffice names per-sheet exports document-<Sheet>.csv and a whole-file export document.csv.
      const sheetName = path.basename(file, '.csv').replace(/^document-?/, '') || (sheets[0] && sheets[0].name) || '';
      const safeSheet = sheetName.replace(/[\\/:*?"<>|]/g, '_');
      const fileStem = csvs.length > 1 || params.sheet ? `${stem}-${safeSheet}` : stem;
      const target = resolveOutput(source, ctx, params.output, '.csv', fileStem);
      if (target.path === source.path) throw new OfficeError('OUTPUT_IS_INPUT', 'The output would replace the input file.');
      await util.publishFile(file, target.path, Boolean(params.overwrite) && !target.temporary);
      outputs.push({ sheet: sheetName || undefined, output: display(target.path, source.root), bytes: (await fsp.stat(target.path)).size });
    }
    return {
      result: {
        input: source.display,
        format: 'csv',
        outputs,
        note: 'CSV holds the values the workbook has saved; run document_recalculate first if formulas may be stale.'
          + (ctx.readOnly ? ' The task is read-only (plan mode), so files went to a temporary folder.' : ''),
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
    throw new OfficeError('UNSUPPORTED_FORMAT', 'document_recalculate needs a workbook (xlsx, xlsm, xls, xlsb or ods).');
  }
  const format = String(params.format || (inputExt === 'xlsm' || inputExt === 'ods' || inputExt === 'xls' ? inputExt : 'xlsx')).toLowerCase();
  if (!formats.RECALC_FILTERS[format]) throw new OfficeError('INVALID_ARGS', `format must be one of ${Object.keys(formats.RECALC_FILTERS).join(', ')}.`);
  const eng = await engines.detectEngines();
  const ext = `.${format}`;
  const stem = `${path.basename(source.path, path.extname(source.path))}.recalculated`;
  let target;
  const replaceInput = params.output && !ctx.readOnly
    && path.resolve(path.isAbsolute(params.output) ? params.output : path.join(source.root, params.output)) === source.path;
  if (replaceInput) {
    if (!params.overwrite) throw new OfficeError('OUTPUT_EXISTS', 'output is the input workbook itself.', 'Pass overwrite:true only when the user asked to replace the original.');
    if (path.extname(source.path).toLowerCase() !== ext) throw new OfficeError('INVALID_ARGS', 'Replacing the original requires the same format as the input.');
    target = { path: source.path, temporary: false };
  } else {
    target = resolveOutput(source, ctx, params.output, ext, params.output ? undefined : stem);
  }

  tick('Recalculating with LibreOffice…');
  const result = await soffice.convert(eng, { input: source.path, filter: formats.RECALC_FILTERS[format], profile: 'recalc', onTick: () => tick('LibreOffice is still recalculating…') });
  try {
    const produced = result.files.find((f) => f.toLowerCase().endsWith(ext)) || result.files[0];
    const report = format === 'xlsx' || format === 'xlsm' ? await ooxml.formulaReport(produced).catch(() => null) : null;
    await util.publishFile(produced, target.path, replaceInput || (Boolean(params.overwrite) && !target.temporary));
    const notes = ['LibreOffice re-saved the workbook. Check charts, pivot tables, conditional formatting and macros against the original before replacing it.'];
    if (target.temporary) notes.push('The task is read-only (plan mode), so the workbook was saved to a temporary folder.');
    if (!report) notes.push('Error cells are listed only for xlsx and xlsm output.');
    return {
      result: {
        input: source.display,
        output: display(target.path, source.root),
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
  if (typeof sessionId !== 'string' || !SESSION_RE.test(sessionId)) throw new OfficeError('INVALID_ARGS', 'The preview is not bound to a task.');
  return sessionId;
}

function sessionRecord(index, docId, sessionId) {
  if (typeof docId !== 'string' || !DOC_RE.test(docId)) throw new OfficeError('INVALID_ARGS', 'Unknown preview.');
  const record = index[docId];
  if (!record || record.sessionId !== sessionId) {
    throw new OfficeError('PREVIEW_EXPIRED', 'This preview is no longer available.', 'Ask the AI to preview the file again.');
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
      tick(`Rendering page ${page}…`);
      const r = await pdf.renderPage(eng, info, pdfDoc.file, page, { dpi: 600, maxSide: longSide, format: 'jpeg', quality: 80, outFile: `${base}.jpg`, renderer: 'auto', onTick: () => tick(`Rendering page ${page}…`) });
      file = r.file;
    }
    const { width, height } = pdf.pixelSize(info.pages[page - 1], 600, longSide);
    const data = (await fsp.readFile(file)).toString('base64');
    if (data.length <= MAX_PREVIEW_BASE64) {
      return { data, mimeType: file.endsWith('.png') ? 'image/png' : 'image/jpeg', width, height };
    }
  }
  throw new OfficeError('RENDER_FAILED', `Page ${page} is too large to preview.`);
}

/** Render `page` of a recorded document; withImage:false only prepares and counts pages. */
async function renderRecord(record, page, tick, withImage) {
  const eng = await engines.detectEngines();
  const real = realpath(record.path);
  if (!real || !util.isFile(real)) {
    throw new OfficeError('NOT_FOUND', `${record.name} no longer exists at its original location.`, 'Ask the AI to preview the file at its new location.');
  }
  const stat = fs.statSync(real);
  const source = { path: real, family: record.family, root: record.root, display: record.display };
  const pdfDoc = await documentPdf(eng, source, 'render', tick);
  const info = await pdf.inspect(pdfDoc.file);
  if (!info.pageCount) throw new OfficeError('RENDER_FAILED', 'The document has no pages.');
  const current = Math.min(Math.max(1, Number.isInteger(page) ? page : 1), info.pageCount);
  const view = {
    name: record.name,
    path: record.display,
    kind: formats.FAMILY_LABEL[record.family],
    family: record.family,
    pageCount: info.pageCount,
    page: current,
    labels: await pageLabels(source, info.pageCount),
    modifiedAt: new Date(stat.mtimeMs).toISOString(),
  };
  if (withImage) view.image = await previewImage(eng, pdfDoc, info, current, tick);
  return { view, stat: { mtimeMs: stat.mtimeMs, size: stat.size } };
}

function docSummary(docId, record) {
  return { docId, name: record.name, path: record.display, kind: formats.FAMILY_LABEL[record.family], lastPage: record.lastPage || 1 };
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
    index[docId] = { ...base, lastPage: view.page, lastUsed: Date.now(), mtimeMs: stat.mtimeMs, size: stat.size };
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

async function fileChanged(record) {
  try {
    const stat = await fsp.stat(record.path);
    return stat.mtimeMs !== record.mtimeMs || stat.size !== record.size;
  } catch { return true; }
}

/** Sidebar polling: has the file changed since the page on screen was rendered? (a stat only) */
async function previewCheck(params) {
  const sessionId = checkSession(params.sessionId);
  const record = await withIndex((index) => ({ dirty: false, value: sessionRecord(index, params.docId, sessionId) }));
  const exists = util.isFile(record.path);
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

module.exports = { status, render, convert, recalculate, previewOpen, previewState, previewPage, previewCheck, previewForget };
