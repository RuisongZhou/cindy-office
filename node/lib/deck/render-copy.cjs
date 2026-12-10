'use strict';
// A copy of a presentation prepared for bundled OfficeCLI's slide pictures. OfficeCLI 1.0.164
// draws decks built on a template differently from PowerPoint:
// - the prompt text of the layout's and master's placeholders ("Click to edit Master title
//   style") is drawn on every slide, although PowerPoint never shows it there;
// - pictures placed on the layout or master (logos) are left out (their other shapes are drawn);
// - bullets in symbol fonts (Wingdings "p" is a hollow square) come out as plain letters, since
//   those fonts are not installed outside Microsoft Office;
// - a shape filled and outlined by the theme (<p:style> fillRef / lnRef, as PowerPoint's default
//   shapes are) is drawn without fill or outline, so white title text on a coloured bar vanishes.
// The copy fixes the file, not the pictures: prompt text is cleared, the layout's and master's
// pictures are put behind each slide's shapes, symbol bullets become the matching Unicode
// characters, and theme fills and outlines are written onto the shapes that use them. Only pictures are made from the copy; the user's file is never changed.

const fsp = require('node:fs/promises');
const path = require('node:path');
const crypto = require('node:crypto');
const zip = require('../zip.cjs');
const util = require('../util.cjs');
const { dirs } = require('../paths.cjs');

// Bullet characters of the symbol fonts, by character code (PUA forms U+F0xx use the low byte).
const WINGDINGS = {
  0x6c: '●', 0x6d: '❍', 0x6e: '■', 0x6f: '□', 0x70: '□', 0x71: '❑', 0x72: '❒', 0x73: '⬧', 0x74: '⧫',
  0x75: '◆', 0x76: '❖', 0x77: '⬥', 0x78: '⌧', 0x9f: '•', 0xa1: '○', 0xa2: '◯', 0xa7: '▪', 0xa8: '◻',
  0xd8: '➢', 0xe0: '➔', 0xe8: '➔', 0xef: '⇦', 0xf0: '⇨', 0xfb: '✗', 0xfc: '✓', 0xfe: '☑', 0x46: '☞',
};
const SYMBOL = { 0xb7: '•', 0xae: '→', 0xde: '⇒', 0xa8: '♦', 0xa9: '♥', 0xaa: '♠', 0xa7: '♣' };
const SYMBOL_FONTS = new Map([['wingdings', WINGDINGS], ['wingdings 2', {}], ['wingdings 3', {}], ['webdings', {}], ['symbol', SYMBOL]]);

const unescapeXml = (s) => s.replace(/&(lt|gt|quot|apos|amp|#x[0-9a-f]+|#\d+);/gi, (m, e) => {
  const map = { lt: '<', gt: '>', quot: '"', apos: "'", amp: '&' };
  if (map[e.toLowerCase()]) return map[e.toLowerCase()];
  return String.fromCodePoint(e[1] === 'x' || e[1] === 'X' ? parseInt(e.slice(2), 16) : parseInt(e.slice(1), 10));
});
const escapeXml = (s) => s.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');

/** Symbol-font bullets as Unicode characters in an ordinary font. */
function plainBullets(xml) {
  return xml.replace(/<a:buFont\b([^>]*?)\/>(\s*)<a:buChar\s+char="([^"]*)"\s*\/>/g, (whole, attrs, space, char) => {
    const face = (/\btypeface="([^"]*)"/.exec(attrs) || [])[1];
    const table = face && SYMBOL_FONTS.get(unescapeXml(face).trim().toLowerCase());
    if (!table) return whole;
    const code = unescapeXml(char).codePointAt(0) || 0;
    const mapped = table[code >= 0xf000 && code <= 0xf0ff ? code - 0xf000 : code] || '•';
    return `<a:buFont typeface="Arial"/>${space}<a:buChar char="${escapeXml(mapped)}"/>`;
  });
}

const FILLS = /<a:(solidFill|gradFill|blipFill|pattFill|noFill|grpFill)\b/;
const LINE_WIDTHS = [0, 9525, 19050, 28575]; // the usual theme line styles, by lnRef idx

/** Fill and outline of shapes that take them from the theme (<p:style>), written on the shape. */
function styleFills(xml) {
  return xml.replace(/<p:(sp|cxnSp)\b[\s\S]*?<\/p:\1>/g, (shape) => {
    const style = /<p:style>([\s\S]*?)<\/p:style>/.exec(shape);
    const spPr = /<p:spPr\b[^>]*>([\s\S]*?)<\/p:spPr>/.exec(shape);
    if (!style || !spPr) return shape;
    const ref = (name) => {
      const m = new RegExp(`<a:${name}\\s+idx="(\\d+)"\\s*>([\\s\\S]*?)<\\/a:${name}>`).exec(style[1]);
      return m && Number(m[1]) > 0 && m[2].trim() ? { idx: Number(m[1]), color: m[2].trim() } : null;
    };
    const fill = ref('fillRef');
    const line = ref('lnRef');
    const own = spPr[1].replace(/<a:ln\b[\s\S]*?<\/a:ln>|<a:ln\b[^>]*\/>/g, '');
    let add = '';
    if (fill && !FILLS.test(own) && /^<p:sp\b/.test(shape)) add += `<a:solidFill>${fill.color}</a:solidFill>`;
    if (line && !/<a:ln\b/.test(spPr[1])) add += `<a:ln w="${LINE_WIDTHS[line.idx] || 12700}"><a:solidFill>${line.color}</a:solidFill></a:ln>`;
    if (!add) return shape;
    // spPr children: xfrm, geometry, fill, line, ...: the additions go after the geometry.
    const geometry = /<\/a:prstGeom>|<a:prstGeom\b[^>]*\/>|<\/a:custGeom>/.exec(spPr[1]);
    const xfrm = /<\/a:xfrm>/.exec(spPr[1]);
    const at = geometry ? geometry.index + geometry[0].length : xfrm ? xfrm.index + xfrm[0].length : 0;
    const body = spPr[1].slice(0, at) + add + spPr[1].slice(at);
    return shape.replace(spPr[0], spPr[0].replace(spPr[1], () => body));
  });
}

/** Layout and master placeholders keep their place and formatting but lose their prompt text. */
function silentPlaceholders(xml) {
  return xml.replace(/<p:sp\b[\s\S]*?<\/p:sp>/g, (sp) => (/<p:ph\b/.test(sp)
    ? sp.replace(/<a:r>[\s\S]*?<\/a:r>|<a:r\s[^>]*>[\s\S]*?<\/a:r>|<a:fld\b[^>]*>[\s\S]*?<\/a:fld>|<a:fld\b[^>]*\/>/g, '')
    : sp));
}

/** The relationships part of an XML part, and its id -> { type, target, mode } map. */
const relsName = (part) => path.posix.join(path.posix.dirname(part), '_rels', `${path.posix.basename(part)}.rels`);
function readRels(xml) {
  const rels = new Map();
  for (const m of (xml || '').matchAll(/<Relationship\b([^>]*?)\/?>/g)) {
    const attr = (name) => (new RegExp(`\\b${name}="([^"]*)"`).exec(m[1]) || [])[1];
    if (attr('Id')) rels.set(attr('Id'), { type: attr('Type') || '', target: attr('Target') || '', mode: attr('TargetMode') });
  }
  return rels;
}
const resolveTarget = (part, target) => path.posix.normalize(path.posix.join(path.posix.dirname(part), target));

/** Top-level shapes of a shape tree that are not placeholders (with ph, shapes come from the slide). */
function ownShapes(xml) {
  const tree = /<p:spTree>([\s\S]*)<\/p:spTree>/.exec(xml);
  if (!tree) return [];
  const body = tree[1];
  const shapes = [];
  // Walk the direct children of spTree, counting nesting so groups stay whole.
  const tag = /<(\/?)(p:sp|p:pic|p:grpSp|p:cxnSp|p:graphicFrame|mc:AlternateContent)\b[^>]*?(\/?)>/g;
  let depth = 0;
  let start = -1;
  for (let m = tag.exec(body); m; m = tag.exec(body)) {
    const closing = m[1] === '/';
    const selfClosing = m[3] === '/';
    if (!closing && !selfClosing) {
      if (depth === 0) start = m.index;
      depth++;
    } else if (closing) {
      depth--;
      if (depth === 0 && start >= 0) {
        const shape = body.slice(start, m.index + m[0].length);
        if (!/<p:ph\b/.test(shape)) shapes.push(shape);
        start = -1;
      }
    }
  }
  return shapes;
}

/**
 * Put the layout's (and, unless hidden, the master's) pictures behind the slide's shapes, with
 * their relationships copied to the slide. Only pictures: OfficeCLI draws the other shapes of the
 * layout and master itself. Returns the new slide XML and relationships XML.
 */
function inheritShapes(slidePart, slideXml, relsXml, parts) {
  const slideRels = readRels(relsXml);
  const layoutRel = [...slideRels.values()].find((r) => r.type.endsWith('/slideLayout'));
  if (!layoutRel) return null;
  const layoutPart = resolveTarget(slidePart, layoutRel.target);
  const layoutXml = parts.get(layoutPart);
  if (!layoutXml) return null;
  const sources = [];
  const hides = (xml) => /<p:sld(?:Layout)?\b[^>]*\bshowMasterSp="(?:0|false)"/.test(xml);
  if (!hides(slideXml)) {
    if (!hides(layoutXml)) {
      const masterRel = [...readRels(parts.get(relsName(layoutPart))).values()].find((r) => r.type.endsWith('/slideMaster'));
      const masterPart = masterRel && resolveTarget(layoutPart, masterRel.target);
      if (masterPart && parts.get(masterPart)) sources.push(masterPart);
    }
    sources.push(layoutPart);
  }
  let added = '';
  let rels = relsXml;
  let n = 0;
  let nextShapeId = 900000;
  for (const part of sources) {
    const partRels = readRels(parts.get(relsName(part)));
    for (let shape of ownShapes(parts.get(part)).filter((item) => item.startsWith('<p:pic'))) {
      // Relationship ids are per part: give each referenced target an id of the slide.
      shape = shape.replace(/\br:(embed|link|id|pict)="([^"]*)"/g, (whole, kind, id) => {
        const rel = partRels.get(id);
        if (!rel) return whole;
        const newId = `rIdRenderCopy${++n}`;
        const target = rel.mode === 'External' ? rel.target : path.posix.relative(path.posix.dirname(slidePart), resolveTarget(part, rel.target));
        rels = rels.replace('</Relationships>', `<Relationship Id="${newId}" Type="${escapeXml(rel.type)}" Target="${escapeXml(target)}"${rel.mode ? ` TargetMode="${escapeXml(rel.mode)}"` : ''}/></Relationships>`);
        return `r:${kind}="${newId}"`;
      });
      // Shape ids must stay unique within the slide.
      shape = shape.replace(/(<p:cNvPr\b[^>]*?\bid=")\d+(")/g, (whole, a, b) => `${a}${nextShapeId++}${b}`);
      added += shape;
    }
  }
  if (!added) return null;
  const xml = slideXml.replace(/(<p:spTree>[\s\S]*?<\/p:grpSpPr>|<p:spTree>[\s\S]*?<p:grpSpPr\s*\/>)/, (head) => head + added);
  return xml === slideXml ? null : { xml, rels };
}

/** The prepared copy's bytes, or null when the file needs no change (or cannot be read as a deck). */
function prepare(bytes) {
  const entries = zip.parse(bytes);
  const xmlName = (name) => /^ppt\/(slides|slideLayouts|slideMasters)\/(_rels\/)?[^/]+\.xml(\.rels)?$/.test(name);
  const parts = zip.texts(entries, xmlName);
  const replace = new Map();
  for (const [name, xml] of parts) {
    if (!name.endsWith('.xml') || name.includes('/_rels/')) continue;
    let next = styleFills(plainBullets(xml));
    if (/^ppt\/(slideLayouts|slideMasters)\//.test(name)) next = silentPlaceholders(next);
    if (next !== xml) replace.set(name, next);
  }
  // Inherited shapes come from the original layout and master parts (their prompt text does not matter: placeholders are skipped).
  for (const [name, xml] of parts) {
    if (!/^ppt\/slides\/[^/]+\.xml$/.test(name)) continue;
    const rName = relsName(name);
    if (!parts.has(rName)) continue;
    const inherited = inheritShapes(name, replace.get(name) || xml, parts.get(rName), parts);
    if (inherited) {
      replace.set(name, inherited.xml);
      replace.set(rName, inherited.rels);
    }
  }
  if (!replace.size) return null;
  return zip.build(entries, new Map([...replace].map(([k, v]) => [k, Buffer.from(v, 'utf8')])));
}

// Part of the copy's name: a change to how copies are prepared must not reuse older copies.
const PREPARE_VERSION = 2;

const pending = new Map();
/**
 * Path of the prepared copy of `file` for OfficeCLI (kept in the plugin's temporary folder by
 * content), or `file` itself when the copy cannot be made. A deck that needs no change is copied
 * as it is: OfficeCLI may keep the copy open in memory (see officecli.cjs), never the user's file.
 */
async function renderCopy(file) {
  const hash = await util.sha256File(file);
  const out = path.join(dirs().temp, 'render-copies', `${hash}-v${PREPARE_VERSION}.pptx`);
  if (util.isFile(out)) return out;
  if (pending.has(out)) return pending.get(out);
  const job = (async () => {
    try {
      const bytes = await fsp.readFile(file);
      let prepared = null;
      try { prepared = prepare(bytes); } catch { /* drawn as it is */ }
      await fsp.mkdir(path.dirname(out), { recursive: true });
      await util.pruneOlderThan(path.dirname(out), 24 * 3600 * 1000).catch(() => {});
      const tmp = `${out}.${crypto.randomBytes(3).toString('hex')}.tmp`;
      await fsp.writeFile(tmp, prepared || bytes);
      await fsp.rename(tmp, out);
      return out;
    } catch {
      return file;
    }
  })();
  pending.set(out, job);
  try { return await job; } finally { pending.delete(out); }
}

module.exports = { PREPARE_VERSION, renderCopy, prepare, plainBullets, silentPlaceholders, styleFills, ownShapes };
