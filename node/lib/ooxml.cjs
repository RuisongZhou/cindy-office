'use strict';
// Reads a few parts of OOXML packages (zip) with Node's own zlib:
// sheet names, formula cells/errors after recalculation, and the fonts a document asks for.

const fsp = require('node:fs/promises');
const zlib = require('node:zlib');
const path = require('node:path');

const MAX_ENTRY_BYTES = 64 * 1024 * 1024;

/** Return a map name -> Buffer for the entries accepted by `want(name)`. */
async function readZip(file, want) {
  const buf = await fsp.readFile(file);
  let eocd = -1;
  for (let i = buf.length - 22; i >= Math.max(0, buf.length - 65557); i--) {
    if (buf.readUInt32LE(i) === 0x06054b50) { eocd = i; break; }
  }
  if (eocd < 0) return null; // not a zip (legacy binary formats)
  const count = buf.readUInt16LE(eocd + 10);
  let offset = buf.readUInt32LE(eocd + 16);
  const out = new Map();
  for (let n = 0; n < count && offset + 46 <= buf.length; n++) {
    if (buf.readUInt32LE(offset) !== 0x02014b50) break;
    const method = buf.readUInt16LE(offset + 10);
    const compressed = buf.readUInt32LE(offset + 20);
    const size = buf.readUInt32LE(offset + 24);
    const nameLen = buf.readUInt16LE(offset + 28);
    const extraLen = buf.readUInt16LE(offset + 30);
    const commentLen = buf.readUInt16LE(offset + 32);
    const local = buf.readUInt32LE(offset + 42);
    const name = buf.toString('utf8', offset + 46, offset + 46 + nameLen);
    offset += 46 + nameLen + extraLen + commentLen;
    if (!want(name) || size > MAX_ENTRY_BYTES || local + 30 > buf.length) continue;
    const dataStart = local + 30 + buf.readUInt16LE(local + 26) + buf.readUInt16LE(local + 28);
    const raw = buf.subarray(dataStart, dataStart + compressed);
    try {
      if (method === 0) out.set(name, Buffer.from(raw));
      else if (method === 8) out.set(name, zlib.inflateRawSync(raw, { maxOutputLength: MAX_ENTRY_BYTES }));
    } catch { /* skip unreadable entry */ }
  }
  return out;
}

function decodeXml(text) {
  return text
    .replace(/&lt;/g, '<').replace(/&gt;/g, '>').replace(/&quot;/g, '"').replace(/&apos;/g, "'")
    .replace(/&#x([0-9a-f]+);/gi, (_, h) => String.fromCodePoint(parseInt(h, 16)))
    .replace(/&#(\d+);/g, (_, d) => String.fromCodePoint(Number(d)))
    .replace(/&amp;/g, '&');
}

function attr(tag, name) {
  const m = tag.match(new RegExp(`\\s${name}="([^"]*)"`));
  return m ? decodeXml(m[1]) : undefined;
}

/** Sheets in workbook order: [{ name, hidden, part }]. Empty for non-workbooks or legacy .xls. */
async function workbookSheets(file) {
  const parts = await readZip(file, (n) => n === 'xl/workbook.xml' || n === 'xl/_rels/workbook.xml.rels');
  const workbook = parts && parts.get('xl/workbook.xml');
  if (!workbook) return [];
  const rels = new Map();
  const relXml = parts.get('xl/_rels/workbook.xml.rels');
  if (relXml) {
    for (const m of relXml.toString('utf8').matchAll(/<(?:[A-Za-z0-9_-]+:)?Relationship\b[^>]*>/g)) {
      const id = attr(m[0], 'Id');
      const target = attr(m[0], 'Target');
      if (id && target) rels.set(id, target.startsWith('/') ? target.slice(1) : `xl/${target.replace(/^\.\//, '')}`);
    }
  }
  const sheets = [];
  for (const m of workbook.toString('utf8').matchAll(/<(?:[A-Za-z0-9_-]+:)?sheet\b[^>]*\/?>/g)) {
    const name = attr(m[0], 'name');
    if (name === undefined) continue;
    const state = attr(m[0], 'state');
    const rid = attr(m[0], 'r:id');
    sheets.push({ name, hidden: state === 'hidden' || state === 'veryHidden', part: rid ? rels.get(rid) : undefined });
  }
  return sheets;
}

/** Every cell with an ordinary formula in an xlsx / xlsm workbook: [{ sheet, cell, formula }]. */
async function workbookFormulas(file) {
  const sheets = await workbookSheets(file);
  if (!sheets.length || !sheets.some((s) => s.part)) return [];
  const partNames = new Set(sheets.map((s) => s.part).filter(Boolean));
  const parts = await readZip(file, (n) => partNames.has(n));
  if (!parts) return [];
  const list = [];
  for (const sheet of sheets) {
    const xml = sheet.part && parts.get(sheet.part);
    if (!xml) continue;
    const text = xml.toString('utf8');
    for (const m of text.matchAll(/<(?:[A-Za-z0-9_-]+:)?c\b([^>]*?)(?:\/>|>([\s\S]*?)<\/(?:[A-Za-z0-9_-]+:)?c>)/g)) {
      const body = m[2] || '';
      const fMatch = body.match(/<(?:[A-Za-z0-9_-]+:)?f\b([^>]*)>([\s\S]*?)<\/(?:[A-Za-z0-9_-]+:)?f>/);
      if (!fMatch) continue;
      const fAttrs = fMatch[1] || '';
      // Skip shared/array formula followers without their own formula text.
      const formula = decodeXml(fMatch[2]).trim();
      const cell = attr(m[1], 'r');
      if (cell && formula && !/\bt="array"/.test(fAttrs)) {
        list.push({ sheet: sheet.name, cell, formula });
      }
    }
  }
  return list;
}

/** After recalculation: formula count and error cells per sheet (xlsx / xlsm only). */
async function formulaReport(file, maxSamples = 30) {
  const sheets = await workbookSheets(file);
  if (!sheets.length || !sheets.some((s) => s.part)) return null;
  const partNames = new Set(sheets.map((s) => s.part).filter(Boolean));
  const parts = await readZip(file, (n) => partNames.has(n));
  if (!parts) return null;
  let formulas = 0;
  let errors = 0;
  const bySheet = [];
  const samples = [];
  for (const sheet of sheets) {
    const xml = sheet.part && parts.get(sheet.part);
    if (!xml) continue;
    const text = xml.toString('utf8');
    let sheetFormulas = 0;
    let sheetErrors = 0;
    for (const m of text.matchAll(/<(?:[A-Za-z0-9_-]+:)?c\b([^>]*?)(?:\/>|>([\s\S]*?)<\/(?:[A-Za-z0-9_-]+:)?c>)/g)) {
      const body = m[2] || '';
      if (/<(?:[A-Za-z0-9_-]+:)?f[\s>/]/.test(body)) sheetFormulas++;
      if (attr(m[1], 't') === 'e') {
        sheetErrors++;
        if (samples.length < maxSamples) {
          const value = (body.match(/<(?:[A-Za-z0-9_-]+:)?v>([^<]*)<\/(?:[A-Za-z0-9_-]+:)?v>/) || [])[1];
          const formula = (body.match(/<(?:[A-Za-z0-9_-]+:)?f\b[^>]*>([^<]*)<\/(?:[A-Za-z0-9_-]+:)?f>/) || [])[1];
          samples.push({ sheet: sheet.name, cell: attr(m[1], 'r'), value: value ? decodeXml(value) : '#ERROR', formula: formula ? decodeXml(formula) : undefined });
        }
      }
    }
    formulas += sheetFormulas;
    errors += sheetErrors;
    if (sheetFormulas || sheetErrors) bySheet.push({ sheet: sheet.name, formulas: sheetFormulas, errors: sheetErrors });
  }
  return { formulas, errors, bySheet, samples };
}

const FONT_PARTS = /^(word\/(fontTable|styles|document|theme\/theme\d*)\.xml|ppt\/(theme\/theme\d*|slides\/slide\d+|slideMasters\/slideMaster\d+|slideLayouts\/slideLayout\d+)\.xml|xl\/(styles|theme\/theme\d*)\.xml|content\.xml|styles\.xml)$/;

/** Font families a document names (OOXML or OpenDocument). Theme placeholders are skipped. */
async function requestedFonts(file) {
  const parts = await readZip(file, (n) => FONT_PARTS.test(n));
  if (!parts) return [];
  const fonts = new Set();
  const add = (value) => {
    const name = value && decodeXml(value).trim();
    if (name && !name.startsWith('+') && name.length < 64) fonts.add(name);
  };
  for (const [, xml] of parts) {
    const text = xml.toString('utf8');
    for (const m of text.matchAll(/<w:font\s+w:name="([^"]+)"/g)) add(m[1]);
    for (const m of text.matchAll(/<w:rFonts\b([^>]*)>/g)) {
      for (const a of ['w:ascii', 'w:hAnsi', 'w:eastAsia', 'w:cs']) add(attr(m[1], a));
    }
    for (const m of text.matchAll(/<a:(?:latin|ea|cs)\s+typeface="([^"]*)"/g)) add(m[1]);
    for (const m of text.matchAll(/<name\s+val="([^"]+)"/g)) add(m[1]);
    for (const m of text.matchAll(/(?:style:font-name|svg:font-family|fo:font-family)="([^"]+)"/g)) add(m[1].replace(/^'|'$/g, ''));
  }
  return [...fonts];
}

module.exports = { workbookSheets, workbookFormulas, formulaReport, requestedFonts };
