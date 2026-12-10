'use strict';
// Operations behind the plugin tools: status, render, convert and recalculate.
// Microsoft Office is preferred when installed (macOS AppleScript / Windows COM);
// otherwise bundled OfficeCLI handles modern .docx, .xlsx and .pptx files.

const fsp = require('node:fs/promises');
const path = require('node:path');
const util = require('../util.cjs');
const { OfficeError } = util;
const formats = require('../formats.cjs');
const engines = require('../engines.cjs');
const msoffice = require('../msoffice.cjs');
const officecli = require('../officecli.cjs');
const renderCopy = require('../deck/render-copy.cjs');
const pdf = require('../pdf.cjs');
const ooxml = require('../ooxml.cjs');
const { dirs, resolveInput, resolveOutput, display, verifyRecordedFile } = require('../paths.cjs');
const { t } = require('../i18n.cjs');
const {
  housekeeping, stageRenderSource, hasPdfRasterizer, tryOfficePdf, pageLabels, fontReport, parsePages, clampDpi, checkRenderer,
  encodeInline, encodeInlineImage, MAX_RENDER_PAGES,
} = require('./shared.cjs');

async function status(params) {
  if (params && params.refresh) msoffice.forget();
  const eng = await engines.detectEngines(true);
  const hints = engines.installHints();
  const office = await msoffice.status(Boolean(params && params.refresh));
  const oc = await officecli.status();
  const canPdf = hasPdfRasterizer(eng);
  return {
    platform: eng.platform,
    microsoftOffice: office,
    officecli: oc,
    documentRenderer: office.available ? 'Microsoft Office' : oc.available ? 'OfficeCLI' : null,
    poppler: eng.poppler ? { available: true, path: eng.poppler.pdftoppm, version: eng.poppler.version } : { available: false, install: hints.poppler },
    quicklook: Boolean(eng.quicklook),
    pageRenderer: eng.poppler ? 'poppler' : eng.quicklook ? 'quicklook' : oc.available ? 'officecli' : null,
    officeFontFolders: engines.officeFontDirs(),
    canRenderOffice: Boolean((office.available && canPdf) || oc.available),
    canRenderPdf: canPdf,
    inputs: formats.supportedInputs(),
  };
}

async function renderWithOfficeCli(eng, source, params, notes, tick) {
  const info = await officecli.documentInfo(source.path, source.family, { cwd: source.root, tick, source });
  let pageCount = info.pageCount;
  if (!pageCount) throw new OfficeError('RENDER_FAILED', t('noPagesToRender'));
  const labels = info.labels;
  const rendererName = `OfficeCLI ${info.version || ''}`.trim();

  let pages;
  let truncated = 0;
  let requestedSheet = null;
  if (params.sheet !== undefined && params.sheet !== null) {
    if (source.family !== 'calc') throw new OfficeError('INVALID_ARGS', t('sheetOnlySpreadsheets'));
    if (!labels) throw new OfficeError('INVALID_ARGS', t('sheetsUnmatched'), t('sheetsUnmatchedHint'));
    const index = labels.indexOf(params.sheet);
    if (index < 0) throw new OfficeError('INVALID_ARGS', t('noVisibleSheet', JSON.stringify(params.sheet)), t('visibleSheets', labels.join(', ')));
    requestedSheet = params.sheet;
    pages = [index + 1];
  } else if (source.family === 'calc') {
    pages = parsePages(params.pages, pageCount) || [1];
    if (pages.length > 1) pages = [pages[0]];
  } else {
    pages = parsePages(params.pages, pageCount);
    if (!pages) {
      pages = Array.from({ length: Math.min(pageCount, MAX_RENDER_PAGES) }, (_, i) => i + 1);
      truncated = pageCount - pages.length;
    } else if (pages.length > MAX_RENDER_PAGES) {
      throw new OfficeError('INVALID_ARGS', t('maxRenderPages', MAX_RENDER_PAGES));
    }
  }

  const outDir = path.join(dirs().renders, `${Date.now()}-${util.randomId(4)}`);
  await fsp.mkdir(outDir, { recursive: true });
  const stem = path.basename(source.display, path.extname(source.display)).replace(/[^\p{L}\p{N}._-]+/gu, '_').slice(0, 60) || 'document';
  const rendered = [];
  const images = [];
  const scratch = await util.makeTempDir(path.join(dirs().temp, 'work'), 'inline-');
  try {
    for (const page of pages) {
      tick(t('tickRenderingOf', page, pageCount));
      const outFile = path.join(outDir, `${stem}-p${page}.png`);
      let shot;
      if (source.family === 'calc') {
        const sheetName = requestedSheet || (labels && labels[page - 1]) || null;
        if (sheetName && page > 1) {
          try {
            shot = await officecli.renderScreenshot(source.path, source.family, outFile, { cwd: source.root, source, range: `${sheetName}!A1:Z50`, tick });
          } catch {
            notes.push(t('noteOcActiveSheet'));
            shot = await officecli.renderScreenshot(source.path, source.family, outFile, { cwd: source.root, tick, source });
          }
        } else {
          shot = await officecli.renderScreenshot(source.path, source.family, outFile, { cwd: source.root, tick, source });
        }
      } else {
        // Slides are drawn from a copy prepared for OfficeCLI (see deck/render-copy.cjs).
        const drawn = source.family === 'impress' ? await renderCopy.renderCopy(source.path) : source.path;
        shot = await officecli.renderScreenshot(drawn, source.family, outFile, { cwd: source.root, source, page, tick });
      }
      rendered.push({ page, label: labels ? labels[page - 1] : undefined, path: shot.file, width: shot.width, height: shot.height });
      if (images.length < 2) {
        const inline = await encodeInlineImage(eng, shot.file, scratch, page).catch(() => null);
        if (inline) { images.push(inline); rendered[rendered.length - 1].shownInline = true; }
      }
    }
  } finally {
    await util.removeQuietly(scratch);
  }

  if (truncated > 0) notes.push(t('noteTruncatedPages', pages.length, pageCount));
  if (rendered.length > images.length) notes.push(t('notePngSaved'));
  notes.push(t('noteOcLayout'));
  return {
    result: {
      input: source.display,
      kind: formats.FAMILY_LABEL[source.family],
      pageCount,
      ...(labels ? { sheets: labels } : {}),
      rendered,
      converter: rendererName,
      pageRenderer: 'officecli',
      notes,
    },
    images,
  };
}

async function render(params, tick) {
  await housekeeping();
  const ctx = params.ctx || {};
  const input = resolveInput(params.input, ctx);
  const source = await stageRenderSource(verifyRecordedFile({ ...input, name: path.basename(input.path) }), input.family, input.display);
  const dpi = clampDpi(params.dpi);
  const renderer = checkRenderer(params.renderer);
  const eng = await engines.detectEngines();
  if (source.family === 'pdf' && !hasPdfRasterizer(eng)) {
    throw new OfficeError('ENGINE_UNAVAILABLE', t('noPdfRenderer'), engines.installHints().poppler);
  }
  const pdfDoc = await tryOfficePdf(eng, source, 'render', tick);
  if (pdfDoc.fallback) {
    return renderWithOfficeCli(eng, source, params, pdfDoc.notes, tick);
  }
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
  const stem = path.basename(source.display, path.extname(source.display)).replace(/[^\p{L}\p{N}._-]+/gu, '_').slice(0, 60) || 'document';
  const rendered = [];
  const images = [];
  let usedRenderer = null;
  const scratch = await util.makeTempDir(path.join(dirs().temp, 'work'), 'inline-');
  try {
    for (const page of pages) {
      tick(t('tickRenderingOf', page, info.pageCount));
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
  const notes = [...pdfDoc.notes];
  if (truncated > 0) notes.push(t('noteTruncatedPages', pages.length, info.pageCount));
  if (rendered.length > images.length) notes.push(t('notePngSaved'));
  if (source.family === 'calc') notes.push(t('noteExcelPages'));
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
  const allowed = formats.CONVERT_TARGETS[source.family] || [];
  if (!allowed.includes(format)) {
    throw new OfficeError('UNSUPPORTED_FORMAT', t('cannotConvertTo', formats.FAMILY_LABEL[source.family], format), t('chooseOneOf', allowed.join(', ')));
  }
  const ext = `.${format}`;
  const target = resolveOutput(source, ctx, params.output, ext);
  if (target.path === source.path) {
    throw new OfficeError('OUTPUT_IS_INPUT', t('outputIsInput'), t('outputIsInputHint'));
  }

  // HTML and PowerPoint SVG export run directly through bundled OfficeCLI for modern formats.
  if (format === 'html' || (format === 'svg' && source.family === 'impress')) {
    if (!formats.isModernOffice(source.path)) {
      throw new OfficeError('UNSUPPORTED_FORMAT', t('officeOnly', source.display, formats.extOf(source.path)), t('officeOnlyHint'));
    }
    const work = await util.makeTempDir(dirs().work, 'oc-conv-');
    try {
      const produced = path.join(work, `document${ext}`);
      tick(t('tickConverting'));
      let ver;
      if (format === 'html') {
        const res = await officecli.viewHtml(source.path, produced, { cwd: source.root, tick, source });
        ver = res.version;
      } else {
        const res = await officecli.viewSvg(source.path, 1, { cwd: source.root, tick, source });
        await fsp.writeFile(produced, res.svg, 'utf8');
        ver = res.version;
      }
      await util.publishFile(produced, target.path, Boolean(params.overwrite) && !target.temporary);
      const bytes = (await fsp.stat(target.path)).size;
      return {
        result: {
          input: source.display,
          format,
          output: display(target.path, source.root),
          bytes,
          convertedWith: `OfficeCLI ${ver || ''}`.trim(),
          ...(target.temporary ? { notes: [t('noteReadOnlyTemp')] } : {}),
        },
      };
    } finally {
      await util.removeQuietly(work);
    }
  }

  // Native Office format conversions (including PDF and legacy doc/xls/ppt) require Microsoft Office.
  const office = await msoffice.pick(source.path, format);
  if (!office) {
    throw new OfficeError('ENGINE_UNAVAILABLE', t('msConvertRequired', format), t('msRequiredHint'));
  }
  if (office.skipped) {
    throw new OfficeError(office.skipped.code || 'OFFICE_NOT_RESPONDING', office.skipped.message);
  }
  const result = await msoffice.save(office.key, source.path, format, { tick, source });
  try {
    const produced = result.files.find((f) => f.toLowerCase().endsWith(ext)) || result.files[0];
    await util.publishFile(produced, target.path, Boolean(params.overwrite) && !target.temporary);
    const bytes = (await fsp.stat(target.path)).size;
    return {
      result: {
        input: source.display,
        format,
        output: display(target.path, source.root),
        bytes,
        convertedWith: `Microsoft ${office.label} ${office.version || ''}`.trim(),
        ...(target.temporary ? { notes: [t('noteReadOnlyTemp')] } : {}),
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
  if (source.family !== 'calc') {
    throw new OfficeError('UNSUPPORTED_FORMAT', t('recalcNeedsWorkbook'));
  }
  const format = String(params.format || (inputExt === 'xlsm' || inputExt === 'xls' ? inputExt : 'xlsx')).toLowerCase();
  if (!formats.RECALC_TARGETS.includes(format)) {
    throw new OfficeError('INVALID_ARGS', t('formatOneOf', formats.RECALC_TARGETS.join(', ')));
  }
  const ext = `.${format}`;
  const stem = `${path.basename(source.path, path.extname(source.path))}.recalculated`;
  let target;
  const replaceInput = params.output && ctx.readOnly === false
    && path.resolve(path.isAbsolute(params.output) ? params.output : path.join(source.root, params.output)) === source.path;
  if (replaceInput) {
    if (!params.overwrite) throw new OfficeError('OUTPUT_EXISTS', t('outputIsWorkbook'), t('outputIsWorkbookHint'));
    if (path.extname(source.path).toLowerCase() !== ext) throw new OfficeError('INVALID_ARGS', t('replaceSameFormat'));
    target = { path: source.path, temporary: false };
  } else {
    target = resolveOutput(source, ctx, params.output, ext, params.output ? undefined : stem);
  }

  const notes = [];
  let result = null;
  let by = null;
  let engine = null;

  const canFallback = inputExt === 'xlsx' && format === 'xlsx';
  const office = await msoffice.pick(source.path, format);
  if (office && !office.skipped) {
    try {
      result = await msoffice.save(office.key, source.path, format, { tick, recalc: true, source });
      by = `Microsoft ${office.label} ${office.version || ''}`.trim();
      engine = 'office';
    } catch (error) {
      if (!canFallback || !(error instanceof OfficeError)) throw error;
      notes.push(t('noteOfficeFallback', office.label, error.message));
    }
  } else if (office && office.skipped) {
    if (!canFallback) throw new OfficeError(office.skipped.code || 'OFFICE_NOT_RESPONDING', office.skipped.message);
    notes.push(t('noteOfficeFallback', office.label, office.skipped.message));
  }

  if (!result) {
    if (!canFallback) {
      throw new OfficeError('ENGINE_UNAVAILABLE', t('ocRecalcOnlyXlsx', `.${inputExt}`), t('ocRecalcOnlyXlsxHint'));
    }
    const ocRes = await officecli.recalculateWorkbook(source.path, { cwd: source.root, tick, source });
    result = { work: ocRes.work, files: ocRes.files };
    by = `OfficeCLI ${ocRes.version || ''}`.trim();
    engine = 'officecli';
  }

  try {
    const produced = result.files.find((f) => f.toLowerCase().endsWith(ext)) || result.files[0];
    const report = format === 'xlsx' || format === 'xlsm' ? await ooxml.formulaReport(produced).catch(() => null) : null;
    await util.publishFile(produced, target.path, replaceInput || (Boolean(params.overwrite) && !target.temporary));
    notes.push(engine === 'office' ? t('noteRecalcExcel', by) : t('noteRecalcOfficeCli', by));
    if (target.temporary) notes.push(t('noteRecalcReadOnly'));
    if (!report) notes.push(t('noteErrorCellsXlsx'));
    return {
      result: {
        input: source.display,
        output: display(target.path, source.root),
        recalculatedWith: by,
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
