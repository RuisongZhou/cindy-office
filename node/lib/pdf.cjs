'use strict';
// PDF inspection (pdf-lib, MIT) and page rasterization with the best renderer available:
// Poppler pdftoppm, then macOS QuickLook, then LibreOffice Draw.

const fsp = require('node:fs/promises');
const path = require('node:path');
const { run, OfficeError, isFile, makeTempDir, removeQuietly } = require('./util.cjs');
const soffice = require('./soffice.cjs');
const { pluginDirs } = require('./engines.cjs');

let pdfLib = null;
function lib() {
  if (!pdfLib) pdfLib = require('../vendor/pdf-lib.min.js');
  return pdfLib;
}

async function loadPdf(file) {
  const bytes = await fsp.readFile(file);
  try {
    return await lib().PDFDocument.load(bytes, { ignoreEncryption: true, updateMetadata: false, throwOnInvalidObject: false });
  } catch (error) {
    throw new OfficeError('INVALID_DOCUMENT', `The PDF could not be read: ${String(error && error.message || error).slice(0, 200)}`,
      'Check that the PDF opens in a PDF viewer and is not damaged.');
  }
}

/** Page count and sizes in points (rotation applied). */
async function inspect(file) {
  const doc = await loadPdf(file);
  const pages = doc.getPages().map((page) => {
    const { width, height } = page.getSize();
    const rotation = ((page.getRotation().angle % 360) + 360) % 360;
    return rotation === 90 || rotation === 270 ? { width: height, height: width } : { width, height };
  });
  return { doc, pageCount: pages.length, pages };
}

/** Base font names embedded in the PDF, without subset prefixes (ABCDEF+Name). */
function embeddedFonts(doc) {
  const { PDFName, PDFDict } = lib();
  const names = new Set();
  for (const [, object] of doc.context.enumerateIndirectObjects()) {
    if (!(object instanceof PDFDict)) continue;
    const type = object.get(PDFName.of('Type'));
    if (!type || type.toString() !== '/Font') continue;
    const base = object.get(PDFName.of('BaseFont'));
    if (!base) continue;
    const name = base.toString().replace(/^\//, '').replace(/^[A-Z]{6}\+/, '').replace(/#20/g, ' ');
    if (name) names.add(name);
  }
  return [...names];
}

/** Pixel size for a page at `dpi`, scaled down so the long side stays within `maxSide`. */
function pixelSize(page, dpi, maxSide) {
  let width = (page.width / 72) * dpi;
  let height = (page.height / 72) * dpi;
  const scale = Math.min(1, maxSide / Math.max(width, height));
  width = Math.max(1, Math.round(width * scale));
  height = Math.max(1, Math.round(height * scale));
  return { width, height, longSide: Math.max(width, height) };
}

async function splitPage(doc, index, file) {
  const out = await lib().PDFDocument.create();
  const [copied] = await out.copyPages(doc, [index]);
  out.addPage(copied);
  await fsp.writeFile(file, await out.save());
}

/**
 * Rasterize one page. format is 'png' or 'jpeg'; JPEG falls back to PNG where no encoder exists.
 * Returns { file, width, height, renderer, mimeType }.
 */
async function renderPage(engines, info, pdfFile, pageNumber, options) {
  const { dpi, maxSide, format, outFile, onTick } = options;
  const page = info.pages[pageNumber - 1];
  const size = pixelSize(page, dpi, maxSide);
  const wantJpeg = format === 'jpeg';
  const prefer = options.renderer;

  if (engines.poppler && prefer !== 'libreoffice') {
    const stem = outFile.replace(/\.(png|jpe?g)$/i, '');
    const args = ['-f', String(pageNumber), '-l', String(pageNumber), '-singlefile'];
    args.push('-scale-to', String(size.longSide));
    if (wantJpeg) args.push('-jpeg', '-jpegopt', `quality=${options.quality || 78}`);
    else args.push('-png');
    args.push(pdfFile, stem);
    const result = await run(engines.poppler.pdftoppm, args, { timeoutMs: 120000, onTick });
    const file = `${stem}.${wantJpeg ? 'jpg' : 'png'}`;
    if (!result.timedOut && isFile(file)) {
      return { file, width: size.width, height: size.height, renderer: 'poppler', mimeType: wantJpeg ? 'image/jpeg' : 'image/png' };
    }
    if (prefer === 'poppler') {
      throw new OfficeError('RENDER_FAILED', `Poppler could not render page ${pageNumber}.`, 'Try renderer:"libreoffice".');
    }
  } else if (prefer === 'poppler') {
    throw new OfficeError('ENGINE_UNAVAILABLE', 'Poppler (pdftoppm) is not installed on this computer.',
      require('./engines.cjs').installHints().poppler);
  }

  const scratch = await makeTempDir(path.join(pluginDirs().temp, 'work'), 'page-');
  try {
    const single = path.join(scratch, 'page.pdf');
    await splitPage(info.doc, pageNumber - 1, single);

    if (engines.quicklook && prefer !== 'libreoffice') {
      const result = await run(engines.quicklook.qlmanage, ['-t', '-s', String(size.longSide), '-o', scratch, single], { timeoutMs: 60000, onTick });
      const png = path.join(scratch, 'page.pdf.png');
      if (!result.timedOut && isFile(png)) {
        return await finishMacImage(engines, png, outFile, wantJpeg, options.quality, 'quicklook');
      }
    }

    const filter = `png:draw_png_Export:{"PixelWidth":{"type":"long","value":"${size.width}"},"PixelHeight":{"type":"long","value":"${size.height}"}}`;
    const converted = await soffice.convert(engines, { input: single, filter, onTick });
    try {
      const png = converted.files.find((f) => f.toLowerCase().endsWith('.png'));
      if (!png) throw new OfficeError('RENDER_FAILED', `LibreOffice could not render page ${pageNumber}.`);
      if (engines.quicklook && wantJpeg) {
        return await finishMacImage(engines, png, outFile, true, options.quality, 'libreoffice');
      }
      const file = outFile.replace(/\.(png|jpe?g)$/i, '.png');
      await fsp.copyFile(png, file);
      return { file, width: size.width, height: size.height, renderer: 'libreoffice', mimeType: 'image/png' };
    } finally {
      await removeQuietly(converted.work);
    }
  } finally {
    await removeQuietly(scratch);
  }
}

/** macOS: copy or re-encode with sips (built in), reading the real pixel size back. */
async function finishMacImage(engines, png, outFile, wantJpeg, quality, renderer) {
  const sips = engines.quicklook.sips;
  const file = outFile.replace(/\.(png|jpe?g)$/i, wantJpeg ? '.jpg' : '.png');
  if (wantJpeg) {
    await run(sips, ['-s', 'format', 'jpeg', '-s', 'formatOptions', String(quality || 78), png, '--out', file], { timeoutMs: 60000 });
  } else {
    await fsp.copyFile(png, file);
  }
  if (!isFile(file)) throw new OfficeError('RENDER_FAILED', 'The page image could not be written.');
  const probe = await run(sips, ['-g', 'pixelWidth', '-g', 'pixelHeight', file], { timeoutMs: 30000 });
  const width = Number((probe.stdout.match(/pixelWidth:\s*(\d+)/) || [])[1]) || undefined;
  const height = Number((probe.stdout.match(/pixelHeight:\s*(\d+)/) || [])[1]) || undefined;
  return { file, width, height, renderer, mimeType: wantJpeg ? 'image/jpeg' : 'image/png' };
}

module.exports = { inspect, embeddedFonts, renderPage, pixelSize };
