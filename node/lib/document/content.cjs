'use strict';

const path = require('node:path').posix;
const xml = require('../xml.cjs');
const zip = require('../zip.cjs');
const { OfficeError } = require('../util.cjs');
const { t } = require('../i18n.cjs');
const { wordLook } = require('./word-look.cjs');
const { excelLook } = require('./excel-look.cjs');

const WORD = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const SHEETS = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';
const STRICT = 'http://purl.oclc.org/ooxml/';
const PARAGRAPHS_PER_UNIT = 20;
const MAX_VALUE = 32767;
const MAX_FORMULA = 8192;
const MAX_WINDOW_TEXT = 80000;
// The sidebar's page view shows several sections at once, up to these limits.
const VIEW_PARAGRAPHS = 200;
const VIEW_BYTES = 24000;
// Excel sidebar viewport: fits normal sheets in one view; AI tools stay at 12 x 30.
const EXCEL_VIEW_MAX_COLS = 30;
const EXCEL_VIEW_MAX_ROWS = 100;
const EXCEL_VIEW_MAX_CELLS = 2000;
const MAX_VIEW_WINDOW_TEXT = 160000;
const MAX_IMAGE_BYTES = 12 * 1024 * 1024;
const IMAGE_TYPES = {
  '.png': 'image/png', '.jpg': 'image/jpeg', '.jpeg': 'image/jpeg', '.jfif': 'image/jpeg',
  '.gif': 'image/gif', '.bmp': 'image/bmp', '.webp': 'image/webp', '.svg': 'image/svg+xml', '.ico': 'image/x-icon',
};
// Formats Chromium/browsers cannot display natively in <img>: vector metafiles and TIFF.
const VECTOR_TYPES = ['.emf', '.wmf', '.emz', '.wmz', '.tif', '.tiff'];
// Elements that may sit between the runs of a paragraph, or inside a run, without making its
// text harder to edit: bookmarks, proofing marks and Word's last page-break hint.
const PARAGRAPH_MARKS = ['pPr', 'r', 'bookmarkStart', 'bookmarkEnd', 'proofErr', 'permStart', 'permEnd'];
const RUN_MARKS = ['rPr', 't', 'lastRenderedPageBreak'];
const WRAPPERS = ['sdt', 'sdtContent', 'customXml', 'ins', 'del'];

const local = (node) => node.name.split(':').pop();
const prefix = (node) => node.name.slice(0, node.name.lastIndexOf(':') + 1);
const children = (node, name) => node ? xml.kids(node).filter((el) => local(el) === name) : [];
const child = (node, name) => children(node, name)[0];
const string = (node) => node ? xml.textOf('', node) : '';
const selfClosing = (node) => node.closeStart === node.openEnd;
const openTag = (src, node) => src.slice(node.start, node.openEnd).replace(/\s*\/>$/, '>');
const attributes = (src, node, name, values) => {
  let tag = openTag(src, node);
  for (const key of name) tag = tag.replace(new RegExp(`\\s+${key}\\s*=\\s*(?:"[^"]*"|'[^']*')`, 'g'), '');
  return tag.slice(0, -1) + values + '>';
};

function fail(code, key, ...args) { throw new OfficeError(code, t(key, ...args)); }
function splice(src, patches) {
  for (const { start, end, value } of patches.sort((a, b) => b.start - a.start || b.end - a.end)) {
    src = src.slice(0, start) + value + src.slice(end);
  }
  return src;
}
function replace(node, value) { return { start: node.start, end: node.end, value }; }
function part(entries, name) {
  const entry = entries.find((candidate) => candidate.name === name);
  if (!entry) return null;
  const src = zip.inflate(entry).toString('utf8');
  return { name, src, root: xml.kids(xml.parse(src))[0] };
}
function mainRoot(part, name, uri, strictName) {
  const root = part?.root;
  const ns = root?.attrs[prefix(root) ? `xmlns:${prefix(root).slice(0, -1)}` : 'xmlns'];
  if (!root || local(root) !== name || (ns !== uri && ns !== STRICT + strictName)) {
    fail('INVALID_DOCUMENT', 'editorInvalidPackage');
  }
  return root;
}
function targetPart(base, target) {
  if (!target || /^[a-z][a-z\d+.-]*:/i.test(target)) return null;
  const cleaned = String(target).replace(/\\/g, '/');
  const name = cleaned.startsWith('/') ? path.normalize(cleaned.slice(1)) : path.normalize(path.join(path.dirname(base), cleaned));
  return name.startsWith('../') ? null : name;
}
function findZipEntry(entries, name) {
  if (!name) return null;
  let found = entries.find((candidate) => candidate.name === name);
  if (found) return found;
  let decoded = name;
  try { decoded = decodeURIComponent(name); } catch { /* malformed percent-encoding */ }
  if (decoded !== name) {
    found = entries.find((candidate) => candidate.name === decoded);
    if (found) return found;
  }
  const lower = decoded.toLowerCase();
  return entries.find((candidate) => candidate.name.toLowerCase() === lower) || null;
}
function relationships(entries, base) {
  const rels = part(entries, path.join(path.dirname(base), '_rels', path.basename(base) + '.rels'));
  return { rels, items: children(rels?.root, 'Relationship').filter((rel) => rel.attrs.TargetMode !== 'External') };
}
function mainPart(entries, fallback) {
  const rels = part(entries, '_rels/.rels');
  const relationship = children(rels?.root, 'Relationship').find((rel) => rel.attrs.Type?.endsWith('/officeDocument'));
  return relationship ? targetPart('_rels.xml', relationship.attrs.Target) : fallback;
}

function readParagraph(p, supported) {
  const tag = prefix(p);
  const runs = children(p, 'r').filter((r) => r.name === tag + 'r');
  const text = [];
  let editable = supported && xml.kids(p).every((el) => PARAGRAPH_MARKS.some((name) => el.name === tag + name));
  for (const run of runs) {
    for (const el of xml.kids(run)) {
      if (el.name === tag + 't') text.push(el);
      else if (!RUN_MARKS.some((name) => el.name === tag + name)) editable = false;
    }
  }
  const value = editable ? text.map(string).join('') : xml.findAll(p, (el) => el.name === tag + 't', false).map(string).join('');
  return { p, tag, runs, text, value, editable };
}

function wordModel(entries) {
  const document = part(entries, mainPart(entries, 'word/document.xml'));
  const root = mainRoot(document, 'document', WORD, 'wordprocessingml/main');
  const body = child(root, 'body');
  if (!body) fail('INVALID_DOCUMENT', 'editorInvalidPackage');
  const rels = relationships(entries, document.name).items;
  const settings = rels.find((rel) => rel.attrs.Type?.endsWith('/settings'));
  const protection = settings && child(part(entries, targetPart(document.name, settings.attrs.Target))?.root, 'documentProtection');
  const protectedDocument = protection && !['0', 'false', 'off'].includes(protection.attrs[prefix(protection) + 'enforcement'] || '0');
  const paragraphs = [];
  const tables = [];
  // `cell`: where a paragraph sits in a top-level table (nested tables count as their cell's text).
  const walk = (container, supported, cell) => {
    for (const el of xml.kids(container)) {
      if (el.name === prefix(root) + 'p') paragraphs.push(Object.assign(readParagraph(el, supported), cell ? { cell } : {}));
      else if (local(el) === 'tbl' && !cell) walkTable(el, supported);
      else if (['tbl', 'tr', 'tc'].includes(local(el))) walk(el, supported, cell);
      else if (WRAPPERS.includes(local(el))) walk(el, false, cell);
    }
  };
  const walkTable = (tbl, supported) => {
    const table = tables.push(tbl) - 1;
    let row = 0;
    const cellsIn = (node, tr, ok, position) => {
      for (const el of xml.kids(node)) {
        if (local(el) === 'tc') {
          walk(el, ok, { table, row, column: position.column, tc: el, tr });
          position.column += Math.max(1, Number(child(child(el, 'tcPr'), 'gridSpan')?.attrs[prefix(el) + 'val']) || 1);
        } else if (WRAPPERS.includes(local(el))) cellsIn(el, tr, false, position);
      }
    };
    const rowsIn = (node, ok) => {
      for (const el of xml.kids(node)) {
        if (local(el) === 'tr') { cellsIn(el, el, ok, { column: 0 }); row++; }
        else if (WRAPPERS.includes(local(el))) rowsIn(el, false);
      }
    };
    rowsIn(tbl, supported);
  };
  walk(body, !protectedDocument);
  const units = [];
  for (let i = 0; i < paragraphs.length; i += PARAGRAPHS_PER_UNIT) {
    units.push({ id: 'w' + (i + 1), label: t('editorParagraphs', i + 1, Math.min(i + PARAGRAPHS_PER_UNIT, paragraphs.length)), start: i,
      end: Math.min(i + PARAGRAPHS_PER_UNIT, paragraphs.length) });
  }
  if (!units.length) units.push({ id: 'w1', label: t('editorEmptyWord'), start: 0, end: 0 });
  // Views: runs of whole sections for the page view, so most documents show on one page.
  const views = [];
  for (const unit of units) {
    const bytes = paragraphs.slice(unit.start, unit.end).reduce((n, p) => n + Buffer.byteLength(p.value), 0);
    const last = views[views.length - 1];
    if (last && unit.end - last.start <= VIEW_PARAGRAPHS && last.bytes + bytes <= VIEW_BYTES) {
      Object.assign(last, { end: unit.end, bytes: last.bytes + bytes });
      last.units.push(unit);
    } else views.push({ id: unit.id, start: unit.start, end: unit.end, bytes, units: [unit] });
  }
  for (const view of views) view.label = view.end ? t('editorParagraphs', view.start + 1, view.end) : t('editorEmptyWord');
  let looks = null;
  /** Formatting helpers and every paragraph's list marker, worked out on first use. */
  const look = () => {
    if (!looks) {
      const helper = wordLook((name) => part(entries, name), document, rels, targetPart);
      const markers = paragraphs.map((p) => {
        const list = helper.listOf(p.p);
        return list ? helper.numbering.next(list) : null;
      });
      // A section's settings close it: in its last paragraph, or in the body for the last section.
      const sections = [];
      let at = 0;
      const close = (sect, next) => {
        sections.push({ at: at + 1, end: next, ...(helper.continues(sect) ? { continues: 1 } : {}), page: helper.page(sect) });
        at = next;
      };
      paragraphs.forEach((p, i) => {
        const sect = !p.cell && child(child(p.p, 'pPr'), 'sectPr');
        if (sect) close(sect, i + 1);
      });
      if (at < paragraphs.length || !sections.length) close(child(body, 'sectPr'), paragraphs.length);
      looks = { helper, markers, sections, tables: new Map() };
    }
    return looks;
  };
  return { document, paragraphs, units, views, body, tables, look };
}

/** The page view's description of paragraphs [from, to): formatting tables plus one look per paragraph. */
function describeWord(model, from, items) {
  const { helper, markers, sections, tables } = model.look();
  const runs = [];
  const paras = [];
  const index = (list, keys) => (style) => {
    const key = JSON.stringify(style);
    let i = keys.get(key);
    if (i === undefined) { i = list.push(style) - 1; keys.set(key, i); }
    return i;
  };
  const addRun = index(runs, new Map());
  const addPara = index(paras, new Map());
  const usedTables = {};
  const looks = items.map((item, i) => {
    const paragraph = model.paragraphs[from + i];
    // A shortened paragraph shows its shortened value in the paragraph's style.
    const look = helper.describe(paragraph.p, item.editable, markers[from + i], addRun, addPara);
    if (!item.editable && item.value.endsWith('…') && item.value !== paragraph.value) delete look.r;
    if (look.r && item.editable && look.r.some((r) => r.n === undefined)) delete look.r;
    const pPr = child(paragraph.p, 'pPr');
    if (child(pPr, 'sectPr')) look.se = 1;
    if (paragraph.cell) {
      const { table, row, column, tc, tr } = paragraph.cell;
      if (!tables.has(table)) tables.set(table, helper.table(model.tables[table]));
      usedTables[table] = tables.get(table);
      look.cell = { t: table, ...helper.cell(tc, row, column, tr) };
    }
    return look;
  });
  // `page` is the last section's paper, for editors that show one paper size.
  const shown = sections.filter((s) => s.at <= from + items.length && s.end > from).map(({ end, ...section }) => section);
  return { looks, look: { page: sections.at(-1).page, sections: shown, runs, paras, tables: usedTables } };
}

// Run properties in the order ECMA-376 lists them in <w:rPr>; elements added to a run go in their place.
const RPR_ORDER = ['rStyle', 'rFonts', 'b', 'bCs', 'i', 'iCs', 'caps', 'smallCaps', 'strike', 'dstrike', 'outline', 'shadow',
  'emboss', 'imprint', 'noProof', 'snapToGrid', 'vanish', 'webHidden', 'color', 'spacing', 'w', 'kern', 'position', 'sz', 'szCs',
  'highlight', 'u', 'effect', 'bdr', 'shd', 'fitText', 'vertAlign', 'rtl', 'cs', 'em', 'lang', 'eastAsianLayout', 'specVanish', 'oMath'];
const rprOrder = (name) => {
  const i = RPR_ORDER.indexOf(name);
  return i >= 0 ? i : name === 'rPrChange' ? 100 : 99;
};

/** What differs between a run of an edit and the formatting the page view showed for the text (`shown`). */
function runChange(shown, spec) {
  const out = {};
  for (const key of ['b', 'i', 'u', 's']) if (spec[key] !== undefined && (!shown || Boolean(shown[key]) !== spec[key])) out[key] = spec[key];
  if (spec.sz !== undefined && (!shown || Math.max(5, Math.min(144, Math.round(shown.sz * 2) / 2)) !== spec.sz)) out.sz = spec.sz;
  if (spec.f !== undefined && (!shown || String(shown.f || '').split('|')[0].trim() !== spec.f)) out.f = spec.f;
  if (spec.c !== undefined && (!shown || String(shown.c || '').toUpperCase() !== spec.c)) out.c = spec.c;
  return out;
}

/** Swap the `drop` properties of a run for `add` ([name, xml] pairs) among its `items`, in schema order. */
function replaceRunProps(items, drop, add) {
  for (let i = items.length - 1; i >= 0; i--) if (drop.includes(items[i].name)) items.splice(i, 1);
  for (const [name, text] of add) {
    const at = items.findIndex((item) => rprOrder(item.name) > rprOrder(name));
    items.splice(at < 0 ? items.length : at, 0, { name, xml: text });
  }
}

/**
 * The <w:rPr> of a run with `change` applied. Properties the change leaves alone stay as the file has
 * them (character style, highlight, superscript, East Asian fonts, ...). `fromMark` takes the paragraph
 * mark's properties as the starting point, for text typed into a paragraph that has no runs yet.
 */
function runProperties(src, tag, rPr, change, fromMark = false) {
  if (rPr && !fromMark && !Object.keys(change).length) return src.slice(rPr.start, rPr.end);
  const items = rPr ? xml.kids(rPr)
    .filter((el) => !fromMark || (RPR_ORDER.includes(local(el))))
    .map((el) => ({ name: local(el), xml: src.slice(el.start, el.end) })) : [];
  if (change.f !== undefined) {
    const f = xml.encodeAttr(change.f);
    replaceRunProps(items, ['rFonts'], [['rFonts', `<${tag}rFonts ${tag}ascii="${f}" ${tag}hAnsi="${f}" ${tag}eastAsia="${f}" ${tag}cs="${f}"/>`]]);
  }
  for (const name of ['b', 'i']) {
    if (change[name] === undefined) continue;
    const val = change[name] ? '' : ` ${tag}val="0"`;
    replaceRunProps(items, [name, name + 'Cs'], [[name, `<${tag}${name}${val}/>`], [name + 'Cs', `<${tag}${name}Cs${val}/>`]]);
  }
  if (change.s !== undefined) replaceRunProps(items, ['strike', 'dstrike'], [['strike', `<${tag}strike${change.s ? '' : ` ${tag}val="0"`}/>`]]);
  if (change.c !== undefined) replaceRunProps(items, ['color'], [['color', `<${tag}color ${tag}val="${change.c.slice(1).toUpperCase()}"/>`]]);
  if (change.sz !== undefined) {
    const half = Math.round(change.sz * 2);
    replaceRunProps(items, ['sz', 'szCs'], [['sz', `<${tag}sz ${tag}val="${half}"/>`], ['szCs', `<${tag}szCs ${tag}val="${half}"/>`]]);
  }
  if (change.u !== undefined) replaceRunProps(items, ['u'], [['u', `<${tag}u ${tag}val="${change.u ? 'single' : 'none'}"/>`]]);
  if (!items.length) return '';
  const open = rPr && !fromMark ? openTag(src, rPr) : `<${tag}rPr>`;
  return `${open}${items.map((item) => item.xml).join('')}</${rPr && !fromMark ? rPr.name : tag + 'rPr'}>`;
}

/**
 * Patches for a paragraph saved with formatted runs. Each original run keeps its own properties and
 * is rewritten only where its text or something the user changed differs; text that was typed takes
 * the properties of the run at the start of the edited span. Returns null for an empty result, which
 * the plain text path handles.
 */
function patchParagraphRuns(src, model, value, runsSpec, helper) {
  const { p, tag, runs } = model;
  const before = Array.from(model.value);
  const after = Array.from(value);
  if (!after.length) return null;
  const specOf = runsSpec.flatMap((r, i) => Array.from(r.text).map(() => i));
  if (specOf.length !== after.length) fail('INVALID_ARGS', 'editorInvalidEdit', '');

  const texts = runs.map((node) => xml.kids(node).filter((el) => el.name === tag + 't').map(string).join(''));
  const lengths = texts.map((text) => Array.from(text).length);
  const starts = lengths.map((_, i) => lengths.slice(0, i).reduce((sum, n) => sum + n, 0));
  const lastWithText = lengths.reduce((last, n, i) => (n ? i : last), runs.length - 1);
  const runAt = (index) => {
    for (let i = 0; i < runs.length; i++) if (lengths[i] && index < starts[i] + lengths[i]) return i;
    return lastWithText;
  };
  let start = 0;
  while (start < before.length && start < after.length && before[start] === after[start]) start++;
  let end = before.length;
  let afterEnd = after.length;
  while (end > start && afterEnd > start && before[end - 1] === after[afterEnd - 1]) { end--; afterEnd--; }
  // The run each character comes from; typed text belongs to the run at the start of the edited span.
  const ownerOf = (q) => (!runs.length ? -1 : runAt(q < start ? q : q >= afterEnd ? q - afterEnd + end : start));

  const shown = helper ? helper.effectiveRuns(p, runs) : null;
  const pieces = [];
  for (let q = 0; q < after.length; q++) {
    const owner = ownerOf(q);
    const last = pieces[pieces.length - 1];
    if (last && last.owner === owner && last.spec === specOf[q]) last.text += after[q];
    else pieces.push({ owner, spec: specOf[q], text: after[q] });
  }
  const segments = [];
  for (const piece of pieces) {
    const change = runChange(shown && (piece.owner >= 0 ? shown.runs[piece.owner] : shown.mark), runsSpec[piece.spec]);
    const last = segments[segments.length - 1];
    if (last && last.owner === piece.owner && JSON.stringify(last.change) === JSON.stringify(change)) last.text += piece.text;
    else segments.push({ owner: piece.owner, text: piece.text, change });
  }
  const textXml = (text) => `<${tag}t xml:space="preserve">${xml.encode(text)}</${tag}t>`;

  if (!runs.length) {
    const mark = child(child(p, 'pPr'), 'rPr');
    const built = segments.map((seg) => `<${tag}r>${runProperties(src, tag, mark, seg.change, true)}${textXml(seg.text)}</${tag}r>`).join('');
    return selfClosing(p)
      ? [replace(p, `${openTag(src, p)}${built}</${p.name}>`)]
      : [{ start: p.closeStart, end: p.closeStart, value: built }];
  }
  const patches = [];
  runs.forEach((node, i) => {
    const own = segments.filter((seg) => seg.owner === i);
    if (!lengths[i] && !own.length) return;
    if (own.length === 1 && own[0].text === texts[i] && !Object.keys(own[0].change).length) return;
    const rebuilt = own.map((seg) => `${openTag(src, node)}${runProperties(src, tag, child(node, 'rPr'), seg.change)}${textXml(seg.text)}</${node.name}>`);
    patches.push(replace(node, rebuilt.join('')));
  });
  return patches;
}

function patchParagraph(src, model, value, runsSpec, helper) {
  const { p, tag, runs, text } = model;
  const textTag = `${tag}t`;
  const makeText = (next) => `<${textTag} xml:space="preserve">${xml.encode(next)}</${textTag}>`;
  if (value.includes('\n') || value.includes('\t')) fail('INVALID_ARGS', 'editorWordPlainText');
  if (Array.isArray(runsSpec) && runsSpec.length) {
    const patches = patchParagraphRuns(src, model, value, runsSpec, helper);
    if (patches) return patches;
  }
  if (!text.length) {
    const run = runs.find((r) => !selfClosing(r));
    if (run) return [{ start: run.closeStart, end: run.closeStart, value: makeText(value) }];
    const next = `<${tag}r>${makeText(value)}</${tag}r>`;
    return selfClosing(p)
      ? [replace(p, `${openTag(src, p)}${next}</${p.name}>`)]
      : [{ start: p.closeStart, end: p.closeStart, value: next }];
  }

  // Keep the unchanged prefix and suffix in their existing runs. The replacement takes
  // the formatting at the start of the edited span, leaving all run properties in place.
  const before = Array.from(model.value);
  const after = Array.from(value);
  let start = 0;
  while (start < before.length && before[start] === after[start]) start++;
  let end = before.length;
  let afterEnd = after.length;
  while (end > start && afterEnd > start && before[end - 1] === after[afterEnd - 1]) { end--; afterEnd--; }
  const insertion = after.slice(start, afterEnd).join('');
  let offset = 0;
  let inserted = false;
  return text.flatMap((node, i) => {
    const original = Array.from(string(node));
    const limit = offset + original.length;
    const left = original.slice(0, Math.max(0, start - offset));
    const right = original.slice(Math.max(0, end - offset));
    let middle = '';
    if (!inserted && (start < limit || i === text.length - 1)) { middle = insertion; inserted = true; }
    const next = left.join('') + middle + right.join('');
    offset = limit;
    return next === original.join('') ? [] : [replace(node, makeText(next))];
  });
}

function cellAddress(value) {
  const m = /^([A-Z]{1,3})([1-9]\d{0,6})$/.exec(value || '');
  if (!m) return null;
  const column = [...m[1]].reduce((n, ch) => n * 26 + ch.charCodeAt(0) - 64, 0);
  const row = Number(m[2]);
  return column <= 16384 && row <= 1048576 ? { column, row } : null;
}
function columnName(n) {
  let name = '';
  while (n) { n--; name = String.fromCharCode(n % 26 + 65) + name; n = Math.floor(n / 26); }
  return name;
}
function bounds(value) {
  const [a, b = a, extra] = value.split(':');
  if (extra !== undefined) return null;
  const start = cellAddress(a);
  const end = cellAddress(b);
  if (!start || !end || end.column < start.column || end.row < start.row) return null;
  return { start, end };
}
function rangeOf(value, view = false) {
  const range = typeof value === 'string' && value.trim() ? value.trim().toUpperCase() : 'A1:J20';
  const rectangle = bounds(range);
  const cols = rectangle ? rectangle.end.column - rectangle.start.column + 1 : 0;
  const rows = rectangle ? rectangle.end.row - rectangle.start.row + 1 : 0;
  const ok = view
    ? (cols <= EXCEL_VIEW_MAX_COLS && rows <= EXCEL_VIEW_MAX_ROWS && cols * rows <= EXCEL_VIEW_MAX_CELLS)
    : (cols <= 12 && rows <= 30);
  if (!rectangle || !ok) {
    fail('INVALID_ARGS', 'editorRange');
  }
  return { range, ...rectangle };
}
function contains({ start, end }, { row, column }) {
  return row >= start.row && row <= end.row && column >= start.column && column <= end.column;
}
function sqText(element) {
  return xml.kids(element || { children: [] }).map((el) => local(el) === 't' ? string(el) : local(el) === 'r' ? string(child(el, 't')) : '').join('');
}
function decodeExcel(text) {
  return text.replace(/_x([0-9a-f]{4})_/gi, (_, code) => String.fromCharCode(parseInt(code, 16)));
}
function excelText(value) {
  return xml.encode(value.replace(/_x[0-9a-f]{4}_/gi, (match) => '_x005F_' + match.slice(1)));
}

function excelModel(entries) {
  const workbook = part(entries, mainPart(entries, 'xl/workbook.xml'));
  const root = mainRoot(workbook, 'workbook', SHEETS, 'spreadsheetml/main');
  const { rels, items } = relationships(entries, workbook.name);
  const units = children(child(root, 'sheets'), 'sheet').flatMap((sheet, index) => {
    const id = Object.entries(sheet.attrs).find(([key]) => key.endsWith(':id'))?.[1];
    const link = items.find((rel) => rel.attrs.Id === id && rel.attrs.Type?.endsWith('/worksheet'));
    const name = link && targetPart(workbook.name, link.attrs.Target);
    return name && (sheet.attrs.state || 'visible') === 'visible'
      ? [{ id: 's' + (index + 1), label: sheet.attrs.name || String(index + 1), part: name }] : [];
  });
  if (!units.length) fail('INVALID_DOCUMENT', 'editorNoSheets');
  const sharedStrings = items.find((rel) => rel.attrs.Type?.endsWith('/sharedStrings'));
  const readStrings = () => {
    const table = sharedStrings && part(entries, targetPart(workbook.name, sharedStrings.attrs.Target));
    return children(table?.root, 'si').map((node) => ({ value: decodeExcel(sqText(node)), rich: Boolean(child(node, 'r')), node }));
  };
  let looks = null;
  const look = () => {
    if (!looks) looks = excelLook((name) => part(entries, name), workbook, items, targetPart);
    return looks;
  };
  return { workbook, units, entries, rels, links: items, readStrings, look };
}

function autoExcelRange(used) {
  const endCol = Math.min(EXCEL_VIEW_MAX_COLS, Math.max(10, Math.min(used.cols + 2, 26)));
  const maxRows = Math.max(25, Math.floor(1600 / endCol));
  const endRow = Math.min(EXCEL_VIEW_MAX_ROWS, maxRows, Math.max(25, used.rows + 5));
  return `A1:${columnName(endCol)}${endRow}`;
}

function readSheet(model, unit, requestedRange, options = {}) {
  const sheet = part(model.entries, unit.part);
  const root = mainRoot(sheet, 'worksheet', SHEETS, 'spreadsheetml/main');
  const data = child(root, 'sheetData');
  if (!data) fail('INVALID_DOCUMENT', 'editorInvalidPackage');
  const protectedSheet = Boolean(child(root, 'sheetProtection'));
  const merges = children(child(root, 'mergeCells'), 'mergeCell').map((el) => bounds(el.attrs.ref || '')).filter(Boolean);
  const dim = bounds(child(root, 'dimension')?.attrs.ref || '');
  const used = { cols: dim ? dim.end.column : 0, rows: dim ? dim.end.row : 0 };
  for (const m of merges) {
    if (m.end.column > used.cols) used.cols = m.end.column;
    if (m.end.row > used.rows) used.rows = m.end.row;
  }
  const formulaRanges = [];
  const rows = new Map();
  const allCells = [];
  let valid = true;
  let lastRow = 0;
  for (const row of children(data, 'row')) {
    const number = Number(row.attrs.r);
    if (!Number.isInteger(number) || number <= lastRow || number > 1048576) valid = false;
    lastRow = number;
    if (number > used.rows) used.rows = number;
    rows.set(number, row);
    let lastColumn = 0;
    for (const cell of children(row, 'c')) {
      const address = cellAddress(cell.attrs.r);
      if (!address || address.row !== number || address.column <= lastColumn) { valid = false; continue; }
      lastColumn = address.column;
      if (address.column > used.cols) used.cols = address.column;
      const formula = child(cell, 'f');
      if (formula?.attrs.t && formula.attrs.t !== 'normal' && formula.attrs.ref) {
        const area = bounds(formula.attrs.ref);
        if (area) formulaRanges.push(area);
      }
      allCells.push({ address, cell });
    }
  }
  const targetRange = options.view && !requestedRange ? autoExcelRange(used) : requestedRange;
  const { range, start, end } = rangeOf(targetRange, options.view === true);
  const cells = new Map();
  for (const { address, cell } of allCells) {
    if (contains({ start, end }, address)) cells.set(cell.attrs.r, cell);
  }
  const shared = [...cells.values()].some((cell) => cell.attrs.t === 's') ? model.readStrings() : [];
  const viewRows = [];
  const columns = [];
  const items = [];
  for (let col = start.column; col <= end.column; col++) columns.push(columnName(col));
  for (let row = start.row; row <= end.row; row++) {
    viewRows.push(row);
    for (const col of columns) {
      const id = col + row;
      const address = cellAddress(id);
      const cell = cells.get(id);
      const formula = child(cell, 'f');
      const type = cell?.attrs.t || 'n';
      const raw = string(child(cell, 'v'));
      const sharedItem = type === 's' && raw !== '' && shared[Number(raw)];
      const inline = child(cell, 'is');
      let value = decodeExcel(raw);
      if (type === 's') value = sharedItem?.value || '';
      if (type === 'inlineStr') value = decodeExcel(sqText(inline));
      if (type === 'b') value = raw === '1' ? 'TRUE' : 'FALSE';
      const expression = string(formula);
      if (expression) value = '=' + expression;
      const merged = merges.some((area) => contains(area, address) && (address.row !== area.start.row || address.column !== area.start.column));
      const specialFormula = (formula?.attrs.t && formula.attrs.t !== 'normal') || formulaRanges.some((area) => contains(area, address));
      const metadata = cell && (cell.attrs.cm !== undefined || cell.attrs.vm !== undefined || xml.kids(cell).some((el) => !['f', 'v', 'is'].includes(local(el))));
      const editable = valid && !protectedSheet && !merged && !specialFormula && !metadata && !sharedItem?.rich && !child(inline, 'r');
      items.push({ id, value, editable });
    }
  }
  return { sheet, root, data, cells, rows, merges, shared, start, end, used, view: { range, rows: viewRows, columns, items } };
}

function cellText(tag, id, value, src, cell, styleIndex) {
  const p = tag.slice(0, tag.lastIndexOf(':') + 1);
  let type = '';
  let content = '';
  if (value.startsWith("'")) {
    content = `<${p}is><${p}t xml:space="preserve">${excelText(value.slice(1))}</${p}t></${p}is>`;
    type = ' t="inlineStr"';
  } else if (value.startsWith('=')) {
    if (/^=\s*$/.test(value)) fail('INVALID_ARGS', 'editorEmptyFormula');
    if (value.length > MAX_FORMULA + 1) fail('INVALID_ARGS', 'editorFormulaLength');
    content = `<${p}f>${xml.encode(value.slice(1))}</${p}f>`;
  } else if (/^(?:TRUE|FALSE)$/i.test(value)) {
    type = ' t="b"';
    content = `<${p}v>${value.toUpperCase() === 'TRUE' ? 1 : 0}</${p}v>`;
  } else if (/^-?(?:0|[1-9]\d*)(?:\.\d+)?(?:[eE][+-]?\d+)?$/.test(value) &&
    Number.isFinite(Number(value)) && value.split(/[eE]/)[0].replace(/[^0-9]/g, '').replace(/^0+/, '').length <= 15) {
    content = `<${p}v>${value}</${p}v>`;
  } else if (value !== '') {
    type = ' t="inlineStr"';
    content = `<${p}is><${p}t xml:space="preserve">${excelText(value)}</${p}t></${p}is>`;
  }
  const styleAttr = styleIndex !== undefined ? ` s="${styleIndex}"` : '';
  const opening = cell
    ? attributes(src, cell, styleIndex !== undefined ? ['t', 's'] : ['t'], `${type}${styleAttr}`)
    : `<${tag} r="${id}"${styleAttr}${type}>`;
  return content ? `${opening}${content}</${tag}>` : opening.slice(0, -1) + '/>';
}

/** Build a cloned SpreadsheetML <font> XML string with updated b/i/u/sz/f properties. */
function buildExcelFontXml(stylesSrc, sp, baseFont, patch) {
  const kept = new Map();
  if (baseFont) {
    for (const el of xml.kids(baseFont)) {
      const name = local(el);
      kept.set(name, stylesSrc.slice(el.start, el.end));
    }
  }
  if (patch.b !== undefined) {
    if (patch.b) kept.set('b', `<${sp}b/>`);
    else kept.delete('b');
  }
  if (patch.i !== undefined) {
    if (patch.i) kept.set('i', `<${sp}i/>`);
    else kept.delete('i');
  }
  if (patch.u !== undefined) {
    if (patch.u) kept.set('u', `<${sp}u/>`);
    else kept.delete('u');
  }
  if (patch.sz !== undefined) kept.set('sz', `<${sp}sz val="${patch.sz}"/>`);
  if (patch.f !== undefined) {
    kept.set('name', `<${sp}name val="${xml.encodeAttr(patch.f)}"/>`);
    kept.delete('scheme');
  }
  const order = ['b', 'i', 'strike', 'outline', 'shadow', 'condense', 'extend', 'u', 'vertAlign', 'sz', 'color', 'name', 'family', 'charset', 'scheme'];
  const body = [];
  for (const key of order) if (kept.has(key)) body.push(kept.get(key));
  for (const [key, val] of kept) if (!order.includes(key)) body.push(val);
  return `<${sp}font>${body.join('')}</${sp}font>`;
}

/** Build a cloned SpreadsheetML <xf> XML string with updated fontId and/or alignment. */
function buildExcelXfXml(stylesSrc, sp, baseXf, nextFontId, ha) {
  const attrs = { ...(baseXf ? baseXf.attrs : { numFmtId: '0', fontId: '0', fillId: '0', borderId: '0', xfId: '0' }) };
  if (nextFontId !== undefined) {
    attrs.fontId = String(nextFontId);
    attrs.applyFont = '1';
  }
  let alignEl = baseXf ? child(baseXf, 'alignment') : null;
  let alignXml = alignEl ? stylesSrc.slice(alignEl.start, alignEl.end) : '';
  if (ha !== undefined) {
    attrs.applyAlignment = '1';
    const alignAttrs = { ...(alignEl ? alignEl.attrs : {}), horizontal: ha };
    const aPairs = Object.entries(alignAttrs).map(([k, v]) => `${k}="${xml.encodeAttr(v)}"`).join(' ');
    alignXml = `<${sp}alignment ${aPairs}/>`;
  }
  const otherChildren = baseXf
    ? xml.kids(baseXf).filter((el) => local(el) !== 'alignment').map((el) => stylesSrc.slice(el.start, el.end)).join('')
    : '';
  const inner = `${alignXml}${otherChildren}`;
  const xfPairs = Object.entries(attrs).map(([k, v]) => `${k}="${xml.encodeAttr(v)}"`).join(' ');
  return inner ? `<${sp}xf ${xfPairs}>${inner}</${sp}xf>` : `<${sp}xf ${xfPairs}/>`;
}

/** Update xl/styles.xml for Excel edits carrying `style`, returning Map<cellId, newStyleIndex>. */
function patchExcelStyles(model, view, edits, changed) {
  const styledEdits = edits.filter((e) => e.style && Object.keys(e.style).length);
  if (!styledEdits.length) return new Map();
  const stylesRel = model.links.find((rel) => rel.attrs.Type?.endsWith('/styles'));
  const stylesName = stylesRel ? targetPart(model.workbook.name, stylesRel.attrs.Target) : null;
  const stylesPart = stylesName && part(model.entries, stylesName);
  if (!stylesPart?.root) return new Map();

  const src = stylesPart.src;
  const sp = prefix(stylesPart.root);
  const fontsEl = child(stylesPart.root, 'fonts');
  const cellXfsEl = child(stylesPart.root, 'cellXfs');
  if (!fontsEl || !cellXfsEl) return new Map();

  const existingFonts = children(fontsEl, 'font');
  const existingXfs = children(cellXfsEl, 'xf');
  const fontIndexByXml = new Map(existingFonts.map((el, idx) => [src.slice(el.start, el.end), idx]));
  const xfIndexByXml = new Map(existingXfs.map((el, idx) => [src.slice(el.start, el.end), idx]));
  const addedFonts = [];
  const addedXfs = [];

  const cellStyleMap = new Map();
  for (const edit of styledEdits) {
    const cell = view.cells.get(edit.id);
    const baseXfIdx = Number(cell?.attrs.s || 0);
    const baseXf = existingXfs[baseXfIdx] || existingXfs[0] || null;
    const baseFontIdx = Number(baseXf?.attrs.fontId || 0);
    const baseFont = existingFonts[baseFontIdx] || existingFonts[0] || null;

    const hasFontChange = ['b', 'i', 'u', 'sz', 'f'].some((k) => edit.style[k] !== undefined);
    let nextFontId;
    if (hasFontChange) {
      const fontXml = buildExcelFontXml(src, sp, baseFont, edit.style);
      if (fontIndexByXml.has(fontXml)) {
        nextFontId = fontIndexByXml.get(fontXml);
      } else {
        nextFontId = existingFonts.length + addedFonts.length;
        fontIndexByXml.set(fontXml, nextFontId);
        addedFonts.push(fontXml);
      }
    }

    const xfXml = buildExcelXfXml(src, sp, baseXf, nextFontId, edit.style.ha);
    let nextXfIdx;
    if (xfIndexByXml.has(xfXml)) {
      nextXfIdx = xfIndexByXml.get(xfXml);
    } else {
      nextXfIdx = existingXfs.length + addedXfs.length;
      xfIndexByXml.set(xfXml, nextXfIdx);
      addedXfs.push(xfXml);
    }
    cellStyleMap.set(edit.id, nextXfIdx);
  }

  if (addedFonts.length || addedXfs.length) {
    const patches = [];
    if (addedFonts.length) {
      const nextCount = existingFonts.length + addedFonts.length;
      if (selfClosing(fontsEl)) {
        patches.push(replace(fontsEl, `${attributes(src, fontsEl, ['count'], ` count="${nextCount}"`)}${addedFonts.join('')}</${fontsEl.name}>`));
      } else {
        patches.push({ start: fontsEl.start, end: fontsEl.openEnd, value: attributes(src, fontsEl, ['count'], ` count="${nextCount}"`) });
        patches.push({ start: fontsEl.closeStart, end: fontsEl.closeStart, value: addedFonts.join('') });
      }
    }
    if (addedXfs.length) {
      const nextCount = existingXfs.length + addedXfs.length;
      if (selfClosing(cellXfsEl)) {
        patches.push(replace(cellXfsEl, `${attributes(src, cellXfsEl, ['count'], ` count="${nextCount}"`)}${addedXfs.join('')}</${cellXfsEl.name}>`));
      } else {
        patches.push({ start: cellXfsEl.start, end: cellXfsEl.openEnd, value: attributes(src, cellXfsEl, ['count'], ` count="${nextCount}"`) });
        patches.push({ start: cellXfsEl.closeStart, end: cellXfsEl.closeStart, value: addedXfs.join('') });
      }
    }
    changed.set(stylesPart.name, splice(src, patches));
  }
  return cellStyleMap;
}

function patchSheet(view, edits, cellStyleMap = new Map()) {
  const { sheet, data, cells, rows } = view;
  const src = sheet.src;
  const p = prefix(data);
  const rowEdits = new Map();
  for (const edit of edits) {
    const address = cellAddress(edit.id);
    if (!rowEdits.has(address.row)) rowEdits.set(address.row, []);
    rowEdits.get(address.row).push({ ...edit, ...address });
  }
  const patches = [];
  const rowInserts = new Map();
  const insert = (map, at, text) => map.set(at, (map.get(at) || '') + text);
  const flush = (map, list) => {
    for (const [start, value] of map) list.push({ start, end: start, value });
  };
  for (const [number, changes] of [...rowEdits].sort((a, b) => a[0] - b[0])) {
    const row = rows.get(number);
    const existing = children(row, 'c');
    const cellPatches = [];
    const inserts = new Map();
    let added = false;
    for (const change of changes.sort((a, b) => a.column - b.column)) {
      const cell = cells.get(change.id);
      const styleIdx = cellStyleMap.has(change.id) ? cellStyleMap.get(change.id) : undefined;
      if (!cell && change.value === '' && styleIdx === undefined) continue;
      if (cell && change.keep && styleIdx !== undefined) {
        // Only the format changed: swap the style index on the cell's opening tag and leave its
        // type, value, formula and cached result as the file has them.
        const open = attributes(src, cell, ['s'], ` s="${styleIdx}"`);
        cellPatches.push({ start: cell.start, end: cell.openEnd, value: selfClosing(cell) ? open.slice(0, -1) + '/>' : open });
        continue;
      }
      const text = cellText(cell?.name || p + 'c', change.id, change.value, src, cell, styleIdx);
      if (cell) cellPatches.push(replace(cell, text));
      else {
        added = true;
        const next = existing.find((candidate) => cellAddress(candidate.attrs.r)?.column > change.column);
        const at = next?.start ?? existing.at(-1)?.end ?? row?.openEnd;
        insert(inserts, at, text);
      }
    }
    if (!row) {
      if (!inserts.size) continue;
      const next = [...rows].find(([n]) => n > number)?.[1];
      insert(rowInserts, next?.start ?? data.closeStart, `<${p}row r="${number}">${[...inserts.values()].join('')}</${p}row>`);
    } else if (selfClosing(row)) {
      if (inserts.size) patches.push(replace(row, `${attributes(src, row, ['spans'], '')}${[...inserts.values()].join('')}</${row.name}>`));
    } else {
      flush(inserts, cellPatches);
      if (added && row.attrs.spans) cellPatches.push({ start: row.start, end: row.openEnd, value: attributes(src, row, ['spans'], '') });
      patches.push(...cellPatches);
    }
  }
  if (selfClosing(data) && rowInserts.size) {
    patches.push(replace(data, `${openTag(src, data)}${[...rowInserts.values()].join('')}</${data.name}>`));
  } else flush(rowInserts, patches);
  const dimension = child(sheet.root, 'dimension');
  const current = bounds(dimension?.attrs.ref || '');
  if (current && edits.some((e) => !contains(current, cellAddress(e.id)))) {
    for (const e of edits) {
      const { column, row } = cellAddress(e.id);
      current.start.column = Math.min(current.start.column, column);
      current.start.row = Math.min(current.start.row, row);
      current.end.column = Math.max(current.end.column, column);
      current.end.row = Math.max(current.end.row, row);
    }
    const ref = `${columnName(current.start.column)}${current.start.row}:${columnName(current.end.column)}${current.end.row}`;
    const tag = attributes(src, dimension, ['ref'], ` ref="${ref}"`);
    patches.push({ start: dimension.start, end: dimension.openEnd, value: selfClosing(dimension) ? tag.slice(0, -1) + '/>' : tag });
  }
  return splice(src, patches);
}

function setRecalculation(model, changed, removed) {
  const { workbook, rels, links, entries } = model;
  const p = prefix(workbook.root);
  const calc = child(workbook.root, 'calcPr');
  if (calc) {
    const tag = attributes(workbook.src, calc, ['fullCalcOnLoad', 'forceFullCalc'], ' fullCalcOnLoad="1" forceFullCalc="1"');
    changed.set(workbook.name, splice(workbook.src, [{ start: calc.start, end: calc.openEnd, value: selfClosing(calc) ? tag.slice(0, -1) + '/>' : tag }]));
  } else {
    const afterCalc = ['oleSize', 'customWorkbookViews', 'pivotCaches', 'smartTagPr', 'smartTagTypes', 'webPublishing', 'fileRecoveryPr', 'webPublishObjects', 'extLst'];
    const at = xml.kids(workbook.root).find((el) => afterCalc.includes(local(el)))?.start ?? workbook.root.closeStart;
    changed.set(workbook.name, splice(workbook.src, [{ start: at, end: at, value: `<${p}calcPr fullCalcOnLoad="1" forceFullCalc="1"/>` }]));
  }
  const chain = links.find((rel) => rel.attrs.Type?.endsWith('/calcChain'));
  if (chain) {
    const name = targetPart(workbook.name, chain.attrs.Target);
    if (name) {
      removed.add(name);
      changed.set(rels.name, splice(rels.src, [replace(chain, '')]));
      const types = part(entries, '[Content_Types].xml');
      const override = children(types?.root, 'Override').find((el) => el.attrs.PartName === '/' + name);
      if (override) changed.set(types.name, splice(types.src, [replace(override, '')]));
    }
  }
}

function open(entries, kind) {
  const model = kind === 'word' ? wordModel(entries) : excelModel(entries);
  const units = model.units.map(({ id, label }) => ({ id, label }));
  const signed = entries.some((entry) => /(?:^|\/)_xmlsignatures\//i.test(entry.name));
  function unitById(id) {
    const unit = id ? model.units.find((candidate) => candidate.id === id) : model.units[0];
    if (!unit) fail('INVALID_ARGS', 'editorUnknownUnit');
    return unit;
  }
  /** The page view that holds section `id` (each section id names the view it starts). */
  function viewOf(id) {
    const unit = unitById(id);
    return model.views.find((view) => view.units.includes(unit));
  }
  /**
   * Read section `id`. With `options.view` (the sidebar's page view), the view holding it, which
   * may span several sections; with `options.look`, the formatting the page view draws; with
   * `options.whole`, every paragraph of a Word document as its page views show it.
   */
  function read(id, range, options = {}) {
    if (options.whole && kind === 'word') {
      return { ...read(id, range, { view: true }), items: model.views.flatMap((view) => read(view.id, range, { view: true }).items) };
    }
    let unit = unitById(id);
    let content;
    let extra = {};
    let sheetData = null;
    if (kind === 'word') {
      let end = unit.end;
      if (options.view) {
        const view = viewOf(id);
        unit = { id: view.id, label: view.label, start: view.start };
        end = view.end;
        extra = { paragraphCount: model.paragraphs.length, units: view.units.map((u) => ({ id: u.id, label: u.label, start: u.start + 1, end: u.end })) };
      }
      const paragraphs = model.paragraphs.slice(unit.start, end);
      content = { items: paragraphs.map((p, i) => ({ id: 'p' + (unit.start + i + 1), value: p.value, editable: p.editable })) };
    } else {
      sheetData = readSheet(model, unit, range, options);
      content = sheetData.view;
      if (options.view) extra.sheets = units;
    }
    const size = content.items.reduce((total, item) => total + Buffer.byteLength(item.value), 0);
    const maxText = options.view ? MAX_VIEW_WINDOW_TEXT : MAX_WINDOW_TEXT;
    if (kind === 'excel' && size > maxText) fail('RESULT_TOO_LARGE', 'editorWindowTooLarge');
    const paragraphBudget = size > MAX_WINDOW_TEXT ? Math.floor(MAX_WINDOW_TEXT / content.items.length) : MAX_WINDOW_TEXT;
    const items = content.items.map((item) => {
      if (kind === 'word' && (item.value.length > MAX_VALUE || Buffer.byteLength(item.value) > paragraphBudget)) {
        const value = Buffer.from(item.value.slice(0, MAX_VALUE)).subarray(0, paragraphBudget - 3).toString('utf8');
        return { ...item, value: value.replace(/\uFFFD$/, '') + '…', editable: false };
      }
      return { ...item, editable: item.editable && !signed };
    });
    if (kind === 'word' && options.look) {
      try {
        const { looks, look } = describeWord(model, unit.start, items.map((item, i) => ({ ...item, editable: item.editable || (signed && content.items[i].editable) })));
        items.forEach((item, i) => { item.look = looks[i]; });
        extra.look = look;
      } catch { /* Formatting that cannot be read leaves the plain text view. */ }
    } else if (kind === 'excel' && options.look && sheetData) {
      try {
        const { look, itemLooks } = model.look().describeSheet({
          sheetRoot: sheetData.root, start: sheetData.start, end: sheetData.end,
          viewRows: content.rows, columns: content.columns, rows: sheetData.rows,
          cells: sheetData.cells, merges: sheetData.merges, shared: sheetData.shared,
          items, used: sheetData.used, decodeExcel,
        });
        items.forEach((item, i) => { if (itemLooks[i]) item.look = itemLooks[i]; });
        extra.look = look;
      } catch { /* Formatting that cannot be read leaves the plain spreadsheet grid. */ }
    }
    return { ...content, ...extra, items, id: unit.id, label: unit.label, kind };
  }
  /**
   * An image of the document, by its relationship id, for the page view: { mimeType, bytes }, or
   * { vector: '.emf', bytes } for a picture that has to be converted first; null when there is none.
   */
  function media(id) {
    if (kind !== 'word') fail('INVALID_ARGS', 'editorUnknownUnit');
    const name = model.look().helper.images.get(id);
    const entry = findZipEntry(entries, name);
    const ext = entry ? path.extname(entry.name).toLowerCase() : (name ? path.extname(name).toLowerCase() : '');
    if (!entry || (!IMAGE_TYPES[ext] && !VECTOR_TYPES.includes(ext))) return null;
    const bytes = zip.inflate(entry);
    if (bytes.length > MAX_IMAGE_BYTES) return null;
    return IMAGE_TYPES[ext] ? { mimeType: IMAGE_TYPES[ext], bytes } : { vector: ext, bytes };
  }
  function write(id, range, edits, options = {}) {
    if (signed) fail('READ_ONLY', 'editorSigned');
    const unit = unitById(id);
    const changed = new Map();
    const removed = new Set();
    if (kind === 'word') {
      const { src, name } = model.document;
      // Formatting that cannot be read leaves every property of the edit to be written.
      const lookHelper = () => { try { return model.look().helper; } catch { return null; } };
      const helper = edits.some((edit) => edit.runs) ? lookHelper() : null;
      const patches = edits.flatMap((edit) => patchParagraph(src, model.paragraphs[Number(edit.id.slice(1)) - 1], edit.value, edit.runs, helper));
      changed.set(name, splice(src, patches));
    } else {
      const view = readSheet(model, unit, range, { view: options.view === true });
      const cellStyleMap = patchExcelStyles(model, view, edits, changed);
      changed.set(unit.part, patchSheet(view, edits, cellStyleMap));
      setRecalculation(model, changed, removed);
    }
    const replacements = new Map([...changed].map(([name, src]) => [name, Buffer.from(src, 'utf8')]));
    return zip.build(entries.filter((entry) => !removed.has(entry.name)), replacements);
  }
  const views = kind === 'word' ? model.views.map(({ id, label }) => ({ id, label })) : units;
  return { kind, units, views, viewOf: kind === 'word' ? (id) => viewOf(id).id : (id) => unitById(id).id,
    /** The section holding Word paragraph `id`. */
    sectionOf: (id) => model.units.find((unit) => Number(id.slice(1)) <= unit.end)?.id, read, write, media };
}

module.exports = { open, MAX_VALUE, MAX_FORMULA };
