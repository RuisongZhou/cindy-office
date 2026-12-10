'use strict';
// A small XML reader for OOXML parts that keeps every element's position in the source text,
// so the editor can splice in only the paragraphs it changes and leave the rest byte for byte.
// It handles what Office writes (declarations, comments, CDATA, quoted attributes); it does
// not resolve DTDs or entities beyond the predefined and numeric ones.

function decode(text) {
  return text
    .replace(/&lt;/g, '<').replace(/&gt;/g, '>').replace(/&quot;/g, '"').replace(/&apos;/g, "'")
    .replace(/&#x([0-9a-f]+);/gi, (_, h) => String.fromCodePoint(parseInt(h, 16)))
    .replace(/&#(\d+);/g, (_, d) => String.fromCodePoint(Number(d)))
    .replace(/&amp;/g, '&');
}

function encode(text) {
  // Characters XML 1.0 does not allow are dropped; everything else is escaped as needed.
  return String(text)
    // eslint-disable-next-line no-control-regex
    .replace(/[\u0000-\u0008\u000b\u000c\u000e-\u001f￾￿]/g, '')
    .replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;');
}

/** `encode` for the inside of a double-quoted attribute value: a quote would end the value early. */
function encodeAttr(text) {
  return encode(text).replace(/"/g, '&quot;').replace(/\t/g, '&#9;').replace(/\n/g, '&#10;').replace(/\r/g, '&#13;');
}

const ATTR_RE =/([^\s=/>]+)\s*=\s*("([^"]*)"|'([^']*)')/g;

function parseAttrs(text) {
  const attrs = {};
  ATTR_RE.lastIndex = 0;
  let m;
  while ((m = ATTR_RE.exec(text))) attrs[m[1]] = decode(m[3] !== undefined ? m[3] : m[4]);
  return attrs;
}

/**
 * Parse `src` into a tree of { name, attrs, children, start, end, openEnd, closeStart, parent }.
 * start/end cover the whole element; openEnd is just after the start tag; closeStart is where
 * the end tag begins (equal to end for self-closing elements). Text nodes are { text, start, end }.
 */
function parse(src) {
  const root = { name: '#document', attrs: {}, children: [], start: 0, end: src.length, openEnd: 0, closeStart: src.length, parent: null };
  let node = root;
  let i = 0;
  const n = src.length;
  while (i < n) {
    const lt = src.indexOf('<', i);
    if (lt < 0) break;
    if (lt > i) node.children.push({ text: src.slice(i, lt), start: i, end: lt });
    if (src.startsWith('<?', lt)) { i = src.indexOf('?>', lt) + 2; if (i < 2) break; continue; }
    if (src.startsWith('<!--', lt)) { i = src.indexOf('-->', lt) + 3; if (i < 3) break; continue; }
    if (src.startsWith('<![CDATA[', lt)) {
      const close = src.indexOf(']]>', lt);
      if (close < 0) break;
      node.children.push({ text: src.slice(lt + 9, close), cdata: true, start: lt, end: close + 3 });
      i = close + 3;
      continue;
    }
    if (src.startsWith('<!', lt)) { i = src.indexOf('>', lt) + 1; if (i < 1) break; continue; }
    // Find the end of the tag, skipping '>' inside quoted attribute values.
    let j = lt + 1;
    let quote = null;
    for (; j < n; j++) {
      const c = src[j];
      if (quote) { if (c === quote) quote = null; } else if (c === '"' || c === "'") quote = c; else if (c === '>') break;
    }
    if (j >= n) break;
    const inner = src.slice(lt + 1, j);
    if (inner[0] === '/') {
      const name = inner.slice(1).trim();
      // Close up to the matching element; tolerate stray end tags.
      let target = node;
      while (target && target !== root && target.name !== name) target = target.parent;
      if (target && target !== root) {
        let cur = node;
        while (cur !== target) { cur.end = lt; cur.closeStart = lt; cur = cur.parent; }
        target.closeStart = lt;
        target.end = j + 1;
        node = target.parent;
      }
      i = j + 1;
      continue;
    }
    const selfClosing = inner.endsWith('/');
    const body = selfClosing ? inner.slice(0, -1) : inner;
    const space = body.search(/\s/);
    const name = space < 0 ? body : body.slice(0, space);
    const el = {
      name, attrs: parseAttrs(space < 0 ? '' : body.slice(space)), children: [],
      start: lt, openEnd: j + 1, end: j + 1, closeStart: j + 1, parent: node,
    };
    node.children.push(el);
    if (!selfClosing) node = el;
    i = j + 1;
  }
  return root;
}

function isEl(x) { return x && typeof x.name === 'string'; }

function kids(el, name) {
  return el.children.filter((c) => isEl(c) && (!name || c.name === name));
}

function kid(el, name) {
  return el.children.find((c) => isEl(c) && c.name === name) || null;
}

/** Depth-first search for elements accepted by `test`; does not descend into matches unless deep. */
function findAll(el, test, deep, out = []) {
  for (const c of el.children) {
    if (!isEl(c)) continue;
    if (test(c)) { out.push(c); if (!deep) continue; }
    findAll(c, test, deep, out);
  }
  return out;
}

function path(el, ...names) {
  let cur = el;
  for (const name of names) { cur = cur && kid(cur, name); if (!cur) return null; }
  return cur;
}

/** Concatenated text content. */
function textOf(src, el) {
  if (!isEl(el)) return el.cdata ? el.text : decode(el.text);
  return el.children.map((c) => textOf(src, c)).join('');
}

module.exports = { parse, decode, encode, encodeAttr, kids, kid, findAll, path, textOf, isEl };
