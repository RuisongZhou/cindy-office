'use strict';
// The LibreOffice-backed operations behind the plugin tools: status, render, convert and
// recalculate. Every path is checked against the task's working folder handed over by Cindy.

const fsp = require('node:fs/promises');
const path = require('node:path');
const util = require('../util.cjs');
const { OfficeError } = util;
const formats = require('../formats.cjs');
const engines = require('../engines.cjs');
const soffice = require('../soffice.cjs');
const msoffice = require('../msoffice.cjs');
const pdf = require('../pdf.cjs');
const ooxml = require('../ooxml.cjs');
const { dirs, resolveInput, resolveOutput, display } = require('../paths.cjs');
const { t } = require('../i18n.cjs');
const {
  housekeeping, documentPdf, saveWith, pageLabels, fontReport, parsePages, clampDpi, checkRenderer, encodeInline,
  MAX_RENDER_PAGES,
} = require('./shared.cjs');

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

module.exports = { status, render, convert, recalculate };
