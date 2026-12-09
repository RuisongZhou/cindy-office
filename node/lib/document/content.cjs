'use strict';

const path = require('node:path').posix;
const xml = require('../xml.cjs');
const zip = require('../zip.cjs');
const { OfficeError } = require('../util.cjs');
const { t } = require('../i18n.cjs');

const WORD = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const SHEETS = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';
const STRICT = 'http://purl.oclc.org/ooxml/';
const PARAGRAPHS_PER_UNIT = 20;
const MAX_VALUE = 32767;
const MAX_FORMULA = 8192;
const MAX_WINDOW_TEXT = 80000;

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
  if (!target || /^[a-z][a-z\d+.-]*:/i.test(target) || target.includes('\\')) return null;
  const name = target.startsWith('/') ? path.normalize(target.slice(1)) : path.normalize(path.join(path.dirname(base), target));
  return name.startsWith('../') ? null : name;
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
  let editable = supported && xml.kids(p).every((el) => [tag + 'pPr', tag + 'r'].includes(el.name));
  for (const run of runs) {
    for (const el of xml.kids(run)) {
      if (el.name === tag + 't') text.push(el);
      else if (el.name !== tag + 'rPr') editable = false;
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
  const walk = (container, supported) => {
    for (const el of xml.kids(container)) {
      if (el.name === prefix(root) + 'p') paragraphs.push(readParagraph(el, supported));
      else if (['tbl', 'tr', 'tc'].includes(local(el))) walk(el, supported);
      else if (['sdt', 'sdtContent', 'customXml', 'ins', 'del'].includes(local(el))) walk(el, false);
    }
  };
  walk(body, !protectedDocument);
  const units = [];
  for (let i = 0; i < paragraphs.length; i += PARAGRAPHS_PER_UNIT) {
    units.push({ id: 'w' + (i + 1), label: t('editorParagraphs', i + 1, Math.min(i + PARAGRAPHS_PER_UNIT, paragraphs.length)), start: i });
  }
  if (!units.length) units.push({ id: 'w1', label: t('editorEmptyWord'), start: 0 });
  return { document, paragraphs, units };
}

function patchParagraph(src, model, value) {
  const { p, tag, runs, text } = model;
  const textTag = `${tag}t`;
  const makeText = (next) => `<${textTag} xml:space="preserve">${xml.encode(next)}</${textTag}>`;
  if (value.includes('\n') || value.includes('\t')) fail('INVALID_ARGS', 'editorWordPlainText');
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
function rangeOf(value) {
  const range = typeof value === 'string' ? value.trim().toUpperCase() : 'A1:J20';
  const rectangle = bounds(range);
  if (!rectangle || rectangle.end.column - rectangle.start.column >= 12 || rectangle.end.row - rectangle.start.row >= 30) {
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
    return children(table?.root, 'si').map((node) => ({ value: decodeExcel(sqText(node)), rich: Boolean(child(node, 'r')) }));
  };
  return { workbook, units, entries, rels, links: items, readStrings };
}

function readSheet(model, unit, requestedRange) {
  const { range, start, end } = rangeOf(requestedRange);
  const sheet = part(model.entries, unit.part);
  const root = mainRoot(sheet, 'worksheet', SHEETS, 'spreadsheetml/main');
  const data = child(root, 'sheetData');
  if (!data) fail('INVALID_DOCUMENT', 'editorInvalidPackage');
  const protectedSheet = Boolean(child(root, 'sheetProtection'));
  const merges = children(child(root, 'mergeCells'), 'mergeCell').map((el) => bounds(el.attrs.ref || '')).filter(Boolean);
  const formulaRanges = [];
  const rows = new Map();
  const cells = new Map();
  let valid = true;
  let lastRow = 0;
  for (const row of children(data, 'row')) {
    const number = Number(row.attrs.r);
    if (!Number.isInteger(number) || number <= lastRow || number > 1048576) valid = false;
    lastRow = number;
    rows.set(number, row);
    let lastColumn = 0;
    for (const cell of children(row, 'c')) {
      const address = cellAddress(cell.attrs.r);
      if (!address || address.row !== number || address.column <= lastColumn) { valid = false; continue; }
      lastColumn = address.column;
      const formula = child(cell, 'f');
      if (formula?.attrs.t && formula.attrs.t !== 'normal' && formula.attrs.ref) {
        const area = bounds(formula.attrs.ref);
        if (area) formulaRanges.push(area);
      }
      if (contains({ start, end }, address)) cells.set(cell.attrs.r, cell);
    }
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
  return { sheet, data, cells, rows, view: { range, rows: viewRows, columns, items } };
}

function cellText(tag, id, value, src, cell) {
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
  const opening = cell ? attributes(src, cell, ['t'], type) : `<${tag} r="${id}"${type}>`;
  return content ? `${opening}${content}</${tag}>` : opening.slice(0, -1) + '/>';
}

function patchSheet(view, edits) {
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
      if (!cell && change.value === '') continue;
      const text = cellText(cell?.name || p + 'c', change.id, change.value, src, cell);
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
  function read(id, range) {
    const unit = unitById(id);
    let content;
    if (kind === 'word') {
      const paragraphs = model.paragraphs.slice(unit.start, unit.start + PARAGRAPHS_PER_UNIT);
      content = { items: paragraphs.map((p, i) => ({ id: 'p' + (unit.start + i + 1), value: p.value, editable: p.editable })) };
    } else {
      content = readSheet(model, unit, range).view;
    }
    const size = content.items.reduce((total, item) => total + Buffer.byteLength(item.value), 0);
    if (kind === 'excel' && size > MAX_WINDOW_TEXT) fail('RESULT_TOO_LARGE', 'editorWindowTooLarge');
    const paragraphBudget = size > MAX_WINDOW_TEXT ? Math.floor(MAX_WINDOW_TEXT / content.items.length) : MAX_WINDOW_TEXT;
    const items = content.items.map((item) => {
      if (kind === 'word' && (item.value.length > MAX_VALUE || Buffer.byteLength(item.value) > paragraphBudget)) {
        const value = Buffer.from(item.value.slice(0, MAX_VALUE)).subarray(0, paragraphBudget - 3).toString('utf8');
        return { ...item, value: value.replace(/\uFFFD$/, '') + '…', editable: false };
      }
      return { ...item, editable: item.editable && !signed };
    });
    return { ...content, items, id: unit.id, label: unit.label, kind };
  }
  function write(id, range, edits) {
    if (signed) fail('READ_ONLY', 'editorSigned');
    const unit = unitById(id);
    const changed = new Map();
    const removed = new Set();
    if (kind === 'word') {
      const { src, name } = model.document;
      const patches = edits.flatMap((edit) => patchParagraph(src, model.paragraphs[Number(edit.id.slice(1)) - 1], edit.value));
      changed.set(name, splice(src, patches));
    } else {
      const view = readSheet(model, unit, range);
      changed.set(unit.part, patchSheet(view, edits));
      setRecalculation(model, changed, removed);
    }
    const replacements = new Map([...changed].map(([name, src]) => [name, Buffer.from(src, 'utf8')]));
    return zip.build(entries.filter((entry) => !removed.has(entry.name)), replacements);
  }
  return { kind, units, read, write };
}

module.exports = { open, MAX_VALUE, MAX_FORMULA };
