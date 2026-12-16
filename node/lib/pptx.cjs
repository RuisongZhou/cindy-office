'use strict';
// PowerPoint (.pptx) text model for the sidebar editor: the slides in show order with stable
// ids, the text boxes of a slide with their paragraphs and position, the objects the first
// version leaves alone (charts, tables, SmartArt, pictures, media, special content), and a
// writer that changes only the paragraphs whose text changed. Unchanged runs keep their
// formatting; a changed stretch of text takes the formatting of the run it starts in.

const crypto = require('node:crypto');
const posix = require('node:path').posix;
const xml = require('./xml.cjs');
const zip = require('./zip.cjs');
const { OfficeError } = require('./util.cjs');
const { t } = require('./i18n.cjs');

const SLIDE_REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide';
const LAYOUT_REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout';
const MASTER_REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideMaster';
const MAX_SHAPES = 200;
const MAX_PARAGRAPH_CHARS = 20000;

function versionOf(text) {
  return crypto.createHash('sha256').update(text).digest('hex').slice(0, 16);
}

function relsPartOf(part) {
  return posix.join(posix.dirname(part), '_rels', `${posix.basename(part)}.rels`);
}

/** Relationships of a part: Map id -> { type, target (package path) }. */
function readRels(files, part) {
  const src = files.get(relsPartOf(part));
  const out = new Map();
  if (!src) return out;
  const doc = xml.parse(src);
  for (const rel of xml.findAll(doc, (e) => e.name === 'Relationship', false)) {
    if (rel.attrs.TargetMode === 'External') continue;
    const target = rel.attrs.Target || '';
    const resolved = target.startsWith('/') ? target.slice(1) : posix.normalize(posix.join(posix.dirname(part), target));
    out.set(rel.attrs.Id, { type: rel.attrs.Type, target: resolved });
  }
  return out;
}

/** Read the parts the editor needs. Returns { entries, files } where files maps name -> text. */
async function load(file) {
  const entries = typeof file === 'string' ? await zip.readEntries(file) : zip.parse(await file.readFile());
  return { entries, files: textsOf(entries) };
}

function textsOf(entries) {
  return zip.texts(entries, (name) => /^ppt\/(presentation\.xml|_rels\/presentation\.xml\.rels|slides\/[^/]+\.xml|slides\/_rels\/[^/]+\.rels|slideLayouts\/[^/]+\.xml|slideLayouts\/_rels\/[^/]+\.rels|slideMasters\/[^/]+\.xml|slideMasters\/_rels\/[^/]+\.rels)$/.test(name));
}

/** Slides in show order: [{ slideId, part, number, hidden, version }] plus the slide size. */
function deckInfo(files) {
  const pres = files.get('ppt/presentation.xml');
  if (!pres) throw new OfficeError('INVALID_DOCUMENT', t('deckNotPptx'));
  const doc = xml.parse(pres);
  const root = xml.kid(doc, 'p:presentation');
  if (!root) throw new OfficeError('INVALID_DOCUMENT', t('deckNotPptx'));
  const rels = readRels(files, 'ppt/presentation.xml');
  const size = xml.kid(root, 'p:sldSz');
  const cx = Number(size && size.attrs.cx) || 12192000;
  const cy = Number(size && size.attrs.cy) || 6858000;
  const list = xml.kid(root, 'p:sldIdLst');
  const slides = [];
  let visible = 0;
  for (const s of list ? xml.kids(list, 'p:sldId') : []) {
    const rel = rels.get(s.attrs['r:id']);
    if (!rel || rel.type !== SLIDE_REL || !files.has(rel.target)) continue;
    const src = files.get(rel.target);
    const head = src.slice(0, 2000);
    const hidden = /<p:sld\b[^>]*\sshow="(0|false)"/.test(head);
    slides.push({
      slideId: String(s.attrs.id), part: rel.target, number: slides.length + 1, hidden,
      page: hidden ? null : ++visible, version: versionOf(src),
    });
  }
  return { slides, width: cx, height: cy };
}

function findSlide(info, slideId) {
  const slide = info.slides.find((s) => s.slideId === String(slideId));
  if (!slide) throw new OfficeError('SLIDE_NOT_FOUND', t('slideNotFound'), t('slideNotFoundHint'));
  return slide;
}

// --------------------------------------------------------------------------- reading

function num(v) { const n = Number(v); return Number.isFinite(n) ? n : 0; }
const xmlBool = (v) => v === '1' || v === 'true';
const fraction = (v) => Math.round(v * 1e6) / 1e6;

function xfrmOf(el) {
  const sp = xml.kid(el, 'p:spPr') || xml.kid(el, 'p:grpSpPr') || el;
  const x = xml.kid(sp, 'a:xfrm') || xml.kid(el, 'p:xfrm');
  if (!x) return null;
  const off = xml.kid(x, 'a:off');
  const ext = xml.kid(x, 'a:ext');
  if (!off || !ext) return null;
  const box = {
    x: num(off.attrs.x), y: num(off.attrs.y), w: num(ext.attrs.cx), h: num(ext.attrs.cy),
    angle: (num(x.attrs.rot) % 21600000) * Math.PI / 10800000,
    flipH: xmlBool(x.attrs.flipH), flipV: xmlBool(x.attrs.flipV),
  };
  const chOff = xml.kid(x, 'a:chOff');
  const chExt = xml.kid(x, 'a:chExt');
  if (chOff && chExt) box.child = { x: num(chOff.attrs.x), y: num(chOff.attrs.y), w: num(chExt.attrs.cx), h: num(chExt.attrs.cy) };
  return box;
}

/** DrawingML flips and rotates about the center, in screen coordinates (positive y is down). */
function orient(box) {
  const cx = box.x + box.w / 2;
  const cy = box.y + box.h / 2;
  const cos = Math.cos(box.angle);
  const sin = Math.sin(box.angle);
  return ([x, y]) => {
    const dx = (x - cx) * (box.flipH ? -1 : 1);
    const dy = (y - cy) * (box.flipV ? -1 : 1);
    return [cx + dx * cos - dy * sin, cy + dx * sin + dy * cos];
  };
}

function groupPlacement(group, parent) {
  const child = group?.child;
  if (!parent || !child) return null;
  const transform = orient(group);
  const sx = child.w > 0 ? group.w / child.w : 1;
  const sy = child.h > 0 ? group.h / child.h : 1;
  return {
    center: ([x, y]) => parent.center(transform([group.x + (x - child.x) * sx, group.y + (y - child.y) * sy])),
    sx: parent.sx * sx, sy: parent.sy * sy,
    angle: parent.angle + (parent.flipH !== parent.flipV ? -group.angle : group.angle),
    flipH: parent.flipH !== group.flipH, flipV: parent.flipV !== group.flipV,
  };
}

function shapeGeometry(box, parent, { width, height }) {
  if (!parent || !box || box.w <= 0 || box.h <= 0) return { box: null };
  // DrawingML maps the center through the group chain, but scales a rotated box along its
  // own edges. Transforming the corners through anisotropically scaled groups would shear it.
  const [cx, cy] = parent.center([box.x + box.w / 2, box.y + box.h / 2]);
  const w = box.w * parent.sx;
  const h = box.h * parent.sy;
  const x = cx - w / 2;
  const y = cy - h / 2;
  const transform = orient({
    x, y, w, h,
    angle: parent.angle + (parent.flipH !== parent.flipV ? -box.angle : box.angle),
    flipH: parent.flipH !== box.flipH, flipV: parent.flipV !== box.flipV,
  });
  const corners = [[x, y], [x + w, y], [x + w, y + h], [x, y + h]].map((point) => {
    const [sx, sy] = transform(point);
    return [fraction(sx / width), fraction(sy / height)];
  });
  const xs = corners.map(([px]) => px);
  const ys = corners.map(([, py]) => py);
  const left = Math.min(...xs);
  const top = Math.min(...ys);
  const bounds = { x: left, y: top, w: fraction(Math.max(...xs) - left), h: fraction(Math.max(...ys) - top) };
  if (bounds.w <= 0 || bounds.h <= 0) return { box: null };
  const axisAligned = corners.every(([px, py], i) => {
    const [nx, ny] = corners[(i + 1) % corners.length];
    return px === nx || py === ny;
  });
  return axisAligned ? { box: bounds } : { box: bounds, quad: corners };
}

function placeholderOf(el) {
  const nv = el.children.find((c) => xml.isEl(c) && /^p:nv\w+Pr$/.test(c.name));
  const ph = nv && xml.path(nv, 'p:nvPr', 'p:ph');
  if (!ph) return null;
  return { type: ph.attrs.type || 'obj', idx: ph.attrs.idx };
}

function cNvPrOf(el) {
  const nv = el.children.find((c) => xml.isEl(c) && /^p:nv\w+Pr$/.test(c.name));
  return nv ? xml.kid(nv, 'p:cNvPr') : null;
}

// Layouts and masters are read for every shape of a slide: parse each of them once per set of files.
const parsedParts = new WeakMap();
function parsedPart(files, name) {
  const src = files.get(name);
  if (src === undefined) return null;
  let cache = parsedParts.get(files);
  if (!cache) parsedParts.set(files, cache = new Map());
  const hit = cache.get(name);
  if (hit && hit.src === src) return hit.doc;
  const doc = xml.parse(src);
  cache.set(name, { src, doc });
  return doc;
}

/** The parts a slide inherits from: its layout, then that layout's master. */
function inheritanceParts(files, slidePart) {
  const layoutRel = [...readRels(files, slidePart).values()].find((r) => r.type === LAYOUT_REL);
  const chain = [];
  if (layoutRel && files.has(layoutRel.target)) {
    chain.push(layoutRel.target);
    const masterRel = [...readRels(files, layoutRel.target).values()].find((r) => r.type === MASTER_REL);
    if (masterRel && files.has(masterRel.target)) chain.push(masterRel.target);
  }
  return chain;
}

/** The shape of a layout (`isLayout`) or master that the placeholder `ph` of a slide takes its settings from. */
function matchingPlaceholder(files, part, ph, isLayout) {
  const norm = (type) => (type === 'ctrTitle' ? 'title' : type === 'subTitle' ? 'body' : type);
  let match = null;
  for (const sp of xml.findAll(parsedPart(files, part), (e) => e.name === 'p:sp', true)) {
    const other = placeholderOf(sp);
    if (!other) continue;
    if (isLayout && ph.idx !== undefined && other.idx === ph.idx) return sp;
    if (!match && (isLayout ? other.type === ph.type : norm(other.type) === norm(ph.type))) match = sp;
  }
  return match;
}

/** Position of a placeholder from the slide's layout, then its master. */
function inheritedBox(files, slidePart, ph) {
  const chain = inheritanceParts(files, slidePart);
  for (let level = 0; level < chain.length; level++) {
    const match = matchingPlaceholder(files, chain[level], ph, level === 0);
    const box = match && xfrmOf(match);
    if (box) return box;
  }
  return null;
}

const MASTER_TEXT_STYLE = { title: 'p:titleStyle', ctrTitle: 'p:titleStyle', dt: 'p:otherStyle', ftr: 'p:otherStyle', sldNum: 'p:otherStyle', hdr: 'p:otherStyle' };

/**
 * What text of paragraph level `level` takes when its runs say nothing about bold, italic,
 * underline or size: the text box's own list style, the layout's and master's placeholder, the
 * master's title/body/other text styles, then the presentation's defaults (first one that sets it).
 */
function inheritedRunStyle(files, slidePart, ph, level, txBody) {
  const lvl = `a:lvl${Math.min(9, Math.max(0, level) + 1)}pPr`;
  const chain = inheritanceParts(files, slidePart);
  const sources = [xml.kid(txBody, 'a:lstStyle')];
  if (ph) chain.forEach((part, i) => {
    const match = matchingPlaceholder(files, part, ph, i === 0);
    sources.push(match && xml.path(match, 'p:txBody', 'a:lstStyle'));
  });
  const master = chain[1] && parsedPart(files, chain[1]);
  sources.push(master && xml.path(xml.kid(master, 'p:sldMaster'), 'p:txStyles', ph ? MASTER_TEXT_STYLE[ph.type] || 'p:bodyStyle' : 'p:otherStyle'));
  const presentation = parsedPart(files, 'ppt/presentation.xml');
  sources.push(presentation && xml.path(xml.kid(presentation, 'p:presentation'), 'p:defaultTextStyle'));
  const out = {};
  for (const source of sources) {
    const defaults = source && xml.path(source, lvl, 'a:defRPr');
    if (!defaults) continue;
    for (const key of ['b', 'i']) if (out[key] === undefined && defaults.attrs[key] !== undefined) out[key] = xmlBool(defaults.attrs[key]);
    if (out.u === undefined && defaults.attrs.u !== undefined) out.u = defaults.attrs.u !== 'none';
    if (out.sz === undefined && defaults.attrs.sz !== undefined) out.sz = Number(defaults.attrs.sz);
  }
  return out;
}

/** Paragraphs of a txBody: [{ text, level, el }]. Soft line breaks are '\n'. */
function paragraphsOf(src, txBody) {
  return xml.kids(txBody, 'a:p').map((p) => {
    const pPr = xml.kid(p, 'a:pPr');
    let text = '';
    for (const c of p.children) {
      if (!xml.isEl(c)) continue;
      if (c.name === 'a:r' || c.name === 'a:fld') { const tEl = xml.kid(c, 'a:t'); text += tEl ? xml.textOf(src, tEl) : ''; }
      else if (c.name === 'a:br') text += '\n';
    }
    return { text, level: pPr ? num(pPr.attrs.lvl) : 0, el: p };
  });
}

const PLAIN_PARAGRAPH_PARTS = new Set(['a:pPr', 'a:r', 'a:br', 'a:fld', 'a:endParaRPr']);

/**
 * Text holding more than runs, line breaks and fields (an inline equation, for example). A text
 * edit could not keep such content in its place in the sentence, so the text box is left as is.
 */
function hasInlineSpecial(txBody) {
  for (const c of txBody.children) {
    if (!xml.isEl(c)) continue;
    if (c.name === 'a:p') {
      for (const part of c.children) if (xml.isEl(part) && !PLAIN_PARAGRAPH_PARTS.has(part.name)) return true;
    } else if (c.name !== 'a:bodyPr' && c.name !== 'a:lstStyle') return true;
  }
  return false;
}

/** Shapes animated paragraph by paragraph: adding or removing paragraphs would break those animations. */
function paragraphAnimated(root) {
  const ids = new Set();
  const timing = xml.kid(root, 'p:timing');
  if (!timing) return ids;
  for (const tgt of xml.findAll(timing, (e) => e.name === 'p:spTgt', true)) {
    if (xml.kid(tgt, 'p:txEl')) ids.add(String(tgt.attrs.spid));
  }
  const bld = xml.kid(timing, 'p:bldLst');
  if (bld) for (const b of xml.kids(bld, 'p:bldP')) if (b.attrs.build && b.attrs.build !== 'whole') ids.add(String(b.attrs.spid));
  return ids;
}

function graphicKind(el) {
  const data = xml.findAll(el, (e) => e.name === 'a:graphicData', true)[0];
  const uri = (data && data.attrs.uri) || '';
  if (/\/chart$|chartex|\/chart\b/i.test(uri)) return 'chart';
  if (/\/table$/.test(uri)) return 'table';
  if (/diagram/i.test(uri)) return 'smartart';
  return 'object';
}

function roleOf(ph) {
  if (!ph) return 'text';
  if (ph.type === 'title' || ph.type === 'ctrTitle') return 'title';
  if (ph.type === 'subTitle') return 'subtitle';
  if (['dt', 'ftr', 'sldNum', 'hdr'].includes(ph.type)) return 'footer';
  return 'body';
}

/**
 * Primary character formatting of a text body: its first run's (or end-of-paragraph) properties over
 * what `inherited(level)` gives for the paragraph's level, so a title that is bold or 44 pt in the
 * layout reads as that and not as unset.
 */
function shapeStyleOf(txBody, inherited) {
  const paragraphs = xml.kids(txBody, 'a:p');
  const find = (name) => {
    for (const para of paragraphs) {
      const found = xml.findAll(para, (e) => e.name === name, false)[0];
      if (found) return { rPr: found, para };
    }
    return null;
  };
  const hit = find('a:rPr') || find('a:endParaRPr');
  const rPr = hit ? hit.rPr : null;
  const para = hit ? hit.para : paragraphs[0];
  const pPr = para && xml.kid(para, 'a:pPr');
  const inherits = inherited ? inherited(pPr ? num(pPr.attrs.lvl) : 0) : {};
  const direct = rPr ? rPr.attrs : {};
  const out = {};
  if (direct.b !== undefined ? xmlBool(direct.b) : inherits.b) out.b = true;
  if (direct.i !== undefined ? xmlBool(direct.i) : inherits.i) out.i = true;
  if (direct.u !== undefined ? direct.u !== 'none' : inherits.u) out.u = true;
  const sz = direct.sz !== undefined ? Number(direct.sz) : inherits.sz;
  if (Number.isFinite(sz) && sz >= 500 && sz <= 14400) out.sz = Math.round((sz / 100) * 2) / 2;
  const ea = rPr && xml.kid(rPr, 'a:ea')?.attrs.typeface;
  const latin = rPr && xml.kid(rPr, 'a:latin')?.attrs.typeface;
  const face = [ea, latin].find((t) => t && !t.startsWith('+'));
  if (face) out.f = face;
  return out;
}

/** Patch a DrawingML <a:rPr> or <a:endParaRPr> element with b/i/u/sz/f in exact ECMA-376 order. */
function patchRunPrXml(raw, style, tagName = 'a:rPr') {
  if (!style || !Object.keys(style).length) return raw;
  const parsed = raw ? xml.kid(xml.parse(raw), tagName) : null;
  const attrs = { ...(parsed ? parsed.attrs : {}) };
  if (style.b !== undefined) attrs.b = style.b ? '1' : '0';
  if (style.i !== undefined) attrs.i = style.i ? '1' : '0';
  if (style.u !== undefined) attrs.u = style.u ? 'sng' : 'none';
  if (style.sz !== undefined) attrs.sz = String(Math.round(style.sz * 100));

  const AFTER_FONTS = new Set(['a:sym', 'a:hlinkClick', 'a:hlinkMouseOver', 'a:rtl', 'a:extLst']);
  const FONT_TAGS = new Set(['a:latin', 'a:ea', 'a:cs']);
  const before = [];
  const after = [];
  if (parsed) {
    for (const childEl of parsed.children) {
      if (!xml.isEl(childEl)) continue;
      if (style.f !== undefined && FONT_TAGS.has(childEl.name)) continue;
      const chunk = raw.slice(childEl.start, childEl.end);
      if (AFTER_FONTS.has(childEl.name)) after.push(chunk);
      else before.push(chunk);
    }
  }
  const fontXml = style.f !== undefined
    ? (() => {
        const tf = xml.encodeAttr(style.f);
        return `<a:latin typeface="${tf}"/><a:ea typeface="${tf}"/><a:cs typeface="${tf}"/>`;
      })()
    : '';
  const inner = `${before.join('')}${fontXml}${after.join('')}`;
  const attrStr = Object.entries(attrs).map(([k, v]) => ` ${k}="${xml.encodeAttr(v)}"`).join('');
  return inner ? `<${tagName}${attrStr}>${inner}</${tagName}>` : `<${tagName}${attrStr}/>`;
}

/** Rewrite every run property (<a:rPr> and <a:endParaRPr>) in one <a:p> string with `style`. */
function applyStyleToParagraphXml(paraXml, style) {
  if (!style || !Object.keys(style).length) return paraXml;
  const p = xml.kid(xml.parse(paraXml), 'a:p');
  if (!p) return paraXml;
  const splices = [];
  for (const childEl of p.children) {
    if (!xml.isEl(childEl)) continue;
    if (childEl.name === 'a:r' || childEl.name === 'a:fld') {
      const rPr = xml.kid(childEl, 'a:rPr');
      if (rPr) {
        splices.push({ start: rPr.start, end: rPr.end, text: patchRunPrXml(paraXml.slice(rPr.start, rPr.end), style, 'a:rPr') });
      } else {
        splices.push({ start: childEl.openEnd, end: childEl.openEnd, text: patchRunPrXml('', style, 'a:rPr') });
      }
    } else if (childEl.name === 'a:endParaRPr') {
      splices.push({ start: childEl.start, end: childEl.end, text: patchRunPrXml(paraXml.slice(childEl.start, childEl.end), style, 'a:endParaRPr') });
    }
  }
  splices.sort((a, b) => b.start - a.start);
  let out = paraXml;
  for (const s of splices) out = out.slice(0, s.start) + s.text + out.slice(s.end);
  return out;
}

/**
 * The editable model of one slide:
 * { slideId, number, hidden, version, title, shapes:[{ id, name, role, editable, reason?, paragraphs:[{text, level}], box }],
 *   unsupported:[{ kind, name }], animations }
 * box is the bounding rectangle as fractions of the slide, or null when the position is unknown.
 * An oblique rectangle also carries its four transformed corners as quad.
 */
function slideModel(files, info, slide, fingerprints = false) {
  const src = files.get(slide.part);
  const doc = xml.parse(src);
  const root = xml.kid(doc, 'p:sld');
  const tree = root && xml.path(root, 'p:cSld', 'p:spTree');
  if (!tree) throw new OfficeError('INVALID_DOCUMENT', t('slideUnreadable', slide.number));
  const animated = paragraphAnimated(root);
  const shapes = [];
  const unsupported = [];
  // The shape tree is walked in paint order, back to front.
  const walk = (parent, placement, special) => {
    for (const el of parent.children) {
      if (!xml.isEl(el)) continue;
      if (el.name === 'mc:AlternateContent') {
        const choice = xml.kid(el, 'mc:Choice') || xml.kid(el, 'mc:Fallback');
        if (choice) walk(choice, placement, true);
        continue;
      }
      const c = cNvPrOf(el);
      const name = (c && c.attrs.name) || '';
      const id = c ? String(c.attrs.id) : '';
      if (el.name === 'p:grpSp') {
        walk(el, groupPlacement(xfrmOf(el), placement), special);
        continue;
      }
      if (el.name === 'p:graphicFrame') { unsupported.push({ kind: graphicKind(el), name }); continue; }
      if (el.name === 'p:pic') {
        const media = xml.findAll(el, (e) => /^(a:videoFile|a:audioFile|p14:media|a:quickTimeFile)$/.test(e.name), true).length > 0;
        unsupported.push({ kind: media ? 'media' : 'picture', name });
        continue;
      }
      if (el.name === 'p:contentPart') { unsupported.push({ kind: 'ink', name }); continue; }
      if (el.name !== 'p:sp') continue;
      const txBody = xml.kid(el, 'p:txBody');
      if (!txBody) continue;
      const ph = placeholderOf(el);
      const own = xfrmOf(el);
      const raw = own || (ph ? inheritedBox(files, slide.part, ph) : null);
      const geometry = shapeGeometry(raw, placement, info);
      const paragraphs = paragraphsOf(src, txBody).map(({ text, level }) => ({ text, level }));
      const role = roleOf(ph);
      const locked = special || hasInlineSpecial(txBody);
      const style = shapeStyleOf(txBody, (level) => inheritedRunStyle(files, slide.part, ph, level, txBody));
      const shape = { id, name, role, editable: !locked && !!id && role !== 'footer', paragraphs, style, ...geometry };
      if (fingerprints) shape.fingerprint = crypto.createHash('sha256').update(src.slice(txBody.start, txBody.end)).digest('hex');
      if (locked) shape.reason = 'special';
      else if (role === 'footer') shape.reason = 'footer';
      if (animated.has(id)) shape.fixedParagraphs = true;
      if (shapes.length < MAX_SHAPES) shapes.push(shape);
    }
  };
  walk(tree, { center: (point) => point, sx: 1, sy: 1, angle: 0, flipH: false, flipV: false }, false);
  const titled = shapes.find((s) => s.role === 'title' && s.paragraphs.some((p) => p.text.trim()))
    || shapes.filter((s) => s.role !== 'footer' && s.paragraphs.some((p) => p.text.trim()))
      .sort((a, b) => (a.box ? a.box.y : 1) - (b.box ? b.box.y : 1))[0];
  return {
    slideId: slide.slideId, number: slide.number, hidden: slide.hidden, page: slide.page, version: versionOf(src),
    title: titled ? titled.paragraphs.map((p) => p.text).join(' ').replace(/\s+/g, ' ').trim().slice(0, 120) : '',
    shapes, unsupported, animations: !!xml.kid(root, 'p:timing'),
  };
}

// --------------------------------------------------------------------------- writing

/** Items of a paragraph, in order, with the source text of each. */
function paragraphItems(src, p) {
  const items = [];
  for (const c of p.children) {
    if (!xml.isEl(c)) continue;
    const raw = src.slice(c.start, c.end);
    if (c.name === 'a:r' || c.name === 'a:fld') {
      const rPr = xml.kid(c, 'a:rPr');
      const tEl = xml.kid(c, 'a:t');
      items.push({ kind: c.name === 'a:r' ? 'r' : 'fld', raw, rPr: rPr ? src.slice(rPr.start, rPr.end) : '', text: tEl ? xml.textOf(src, tEl) : '' });
    } else if (c.name === 'a:br') {
      items.push({ kind: 'br', raw, text: '\n' });
    } else {
      items.push({ kind: 'other', name: c.name, raw, text: '' });
    }
  }
  return items;
}

function runXml(rPr, text) {
  return `<a:r>${rPr}<a:t>${xml.encode(text)}</a:t></a:r>`;
}

/** The rPr to use for text typed into an empty paragraph: its endParaRPr as a run property. */
function endParaAsRunPr(items) {
  const end = items.find((i) => i.kind === 'other' && i.name === 'a:endParaRPr');
  if (!end) return '';
  return end.raw.replace(/^<a:endParaRPr\b/, '<a:rPr').replace(/<\/a:endParaRPr>$/, '</a:rPr>');
}

/**
 * New source of paragraph `p` with text `next` ('\n' = soft line break). The common start and
 * end of the old and new text keep their runs; the changed stretch goes into the run where it starts.
 */
function rewriteParagraph(src, p, next) {
  const items = paragraphItems(src, p);
  const old = items.map((i) => i.text).join('');
  if (old === next) return src.slice(p.start, p.end);
  if (next.length > MAX_PARAGRAPH_CHARS) throw new OfficeError('INVALID_ARGS', t('paragraphTooLong'));
  // Owner of every old character.
  const owners = [];
  items.forEach((item, index) => { for (let k = 0; k < item.text.length; k++) owners.push(index); });
  let pre = 0;
  const maxPre = Math.min(old.length, next.length);
  while (pre < maxPre && old[pre] === next[pre]) pre++;
  let suf = 0;
  while (suf < Math.min(old.length, next.length) - pre && old[old.length - 1 - suf] === next[next.length - 1 - suf]) suf++;
  const textRuns = items.map((it, idx) => (it.kind === 'r' || it.kind === 'fld' ? idx : -1)).filter((i) => i >= 0);
  const pickAnchor = () => {
    const usable = (idx) => idx >= 0 && items[idx].kind !== 'br';
    const replaced = pre < old.length - suf ? owners[pre] : -1; // first replaced character
    const before = pre > 0 ? owners[pre - 1] : -1;
    const after = pre < old.length ? owners[pre] : -1;
    for (const idx of [replaced, before, after]) if (usable(idx)) return idx;
    const near = textRuns.filter((i) => i <= Math.max(before, after, 0)).pop();
    return near !== undefined ? near : (textRuns[0] !== undefined ? textRuns[0] : -1);
  };
  const anchor = pickAnchor();
  const anchorPr = anchor >= 0 ? items[anchor].rPr : endParaAsRunPr(items);
  // New character stream: [owner, char]; owner -1 means "new text in the anchor's format".
  const stream = [];
  for (let k = 0; k < pre; k++) stream.push([owners[k], old[k]]);
  for (const ch of next.slice(pre, next.length - suf)) stream.push([-1, ch]);
  for (let k = old.length - suf; k < old.length; k++) stream.push([owners[k], old[k]]);
  // Which items survive untouched (all their characters kept, in place)?
  const kept = new Map();
  for (const [owner] of stream) if (owner >= 0) kept.set(owner, (kept.get(owner) || 0) + 1);
  const intact = (idx) => kept.get(idx) === items[idx].text.length && items[idx].text.length > 0;

  let out = '';
  const pPr = items.find((i) => i.kind === 'other' && i.name === 'a:pPr');
  if (pPr) out += pPr.raw;
  // Pending text run, merged with following text of the same formatting.
  let runPr = null;
  let runText = '';
  const flush = () => { if (runText) out += runXml(runPr, runText); runPr = null; runText = ''; };
  let k = 0;
  while (k < stream.length) {
    const [owner, ch] = stream[k];
    if (ch === '\n') {
      flush();
      out += owner >= 0 && items[owner].kind === 'br' ? items[owner].raw : `<a:br>${anchorPr}</a:br>`;
      k++;
      continue;
    }
    if (owner >= 0 && items[owner].kind === 'fld' && intact(owner)) {
      flush();
      out += items[owner].raw;
      k += items[owner].text.length;
      continue;
    }
    const rPr = owner >= 0 ? items[owner].rPr : anchorPr;
    if (runPr !== null && runPr !== rPr) flush();
    runPr = rPr;
    runText += ch;
    k++;
  }
  flush();
  for (const item of items) {
    if (item.kind === 'other' && item.name !== 'a:pPr') out += item.raw;
  }
  const open = src.slice(p.start, p.openEnd);
  if (open.endsWith('/>')) return `${open.slice(0, -2)}>${out}</a:p>`;
  return `${open}${out}</a:p>`;
}

/** Pair old and new paragraph lists: identical texts anchor, the rest pair up in order. */
function alignParagraphs(oldTexts, newTexts) {
  const n = oldTexts.length;
  const m = newTexts.length;
  const dp = Array.from({ length: n + 1 }, () => new Array(m + 1).fill(0));
  for (let i = n - 1; i >= 0; i--) {
    for (let j = m - 1; j >= 0; j--) {
      dp[i][j] = oldTexts[i] === newTexts[j] ? dp[i + 1][j + 1] + 1 : Math.max(dp[i + 1][j], dp[i][j + 1]);
    }
  }
  const anchors = [];
  let i = 0;
  let j = 0;
  while (i < n && j < m) {
    if (oldTexts[i] === newTexts[j]) { anchors.push([i, j]); i++; j++; }
    else if (dp[i + 1][j] >= dp[i][j + 1]) i++;
    else j++;
  }
  anchors.push([n, m]);
  // plan: for each new paragraph, the old paragraph it rewrites (or a template to clone).
  const plan = [];
  let oi = 0;
  let nj = 0;
  for (const [ai, aj] of anchors) {
    const olds = [];
    for (let x = oi; x < ai; x++) olds.push(x);
    const news = [];
    for (let y = nj; y < aj; y++) news.push(y);
    for (let q = 0; q < news.length; q++) {
      if (q < olds.length) plan.push({ from: olds[q], text: newTexts[news[q]], clone: false });
      else {
        const template = olds.length ? olds[olds.length - 1] : (ai < n ? ai : (oi > 0 ? oi - 1 : 0));
        plan.push({ from: template, text: newTexts[news[q]], clone: true });
      }
    }
    if (ai < n && aj < m) plan.push({ from: ai, text: newTexts[aj], clone: false });
    oi = ai + 1;
    nj = aj + 1;
  }
  return plan;
}

function findShape(root, id) {
  return xml.findAll(root, (e) => e.name === 'p:sp' && (cNvPrOf(e) || { attrs: {} }).attrs.id === String(id), true)[0] || null;
}

function insideAlternate(el) {
  for (let cur = el.parent; cur; cur = cur.parent) if (cur.name === 'mc:AlternateContent') return true;
  return false;
}

/**
 * Apply text changes to a slide's XML. changes: [{ shapeId, paragraphs: [string] }].
 * Returns the new XML text. Shapes or paragraphs that did not change are left byte for byte.
 */
function applyText(src, changes) {
  const doc = xml.parse(src);
  const root = xml.kid(doc, 'p:sld');
  if (!root) throw new OfficeError('INVALID_DOCUMENT', t('slideUnreadable', '?'));
  const animated = paragraphAnimated(root);
  const splices = [];
  for (const change of changes) {
    const sp = findShape(root, change.shapeId);
    if (!sp) throw new OfficeError('SHAPE_NOT_FOUND', t('shapeNotFound', change.shapeId), t('shapeNotFoundHint'));
    if (insideAlternate(sp)) throw new OfficeError('SHAPE_NOT_EDITABLE', t('shapeSpecial', change.shapeId));
    const txBody = xml.kid(sp, 'p:txBody');
    if (!txBody) throw new OfficeError('SHAPE_NOT_EDITABLE', t('shapeNoText', change.shapeId));
    if (hasInlineSpecial(txBody)) throw new OfficeError('SHAPE_NOT_EDITABLE', t('shapeSpecial', change.shapeId));
    const paras = xml.kids(txBody, 'a:p');
    const oldTexts = paragraphsOf(src, txBody).map((p) => p.text);
    const newTexts = (Array.isArray(change.paragraphs) && change.paragraphs.length ? change.paragraphs : ['']).map((s) => String(s).replace(/\r\n?/g, '\n'));
    const hasStyle = Boolean(change.style && Object.keys(change.style).length);
    if (!hasStyle && oldTexts.length === newTexts.length && oldTexts.every((s, i) => s === newTexts[i])) continue;
    if (animated.has(String(change.shapeId)) && oldTexts.length !== newTexts.length) {
      throw new OfficeError('PARAGRAPHS_FIXED', t('paragraphsAnimated', change.shapeId));
    }
    if (!paras.length) {
      // A text body without paragraphs is invalid OOXML anyway; give it one.
      const rPr = hasStyle ? patchRunPrXml('', change.style, 'a:rPr') : '';
      const body = newTexts.map((text) => `<a:p>${text ? runXml(rPr, text) : ''}</a:p>`).join('');
      splices.push({ start: txBody.closeStart, end: txBody.closeStart, text: body });
      continue;
    }
    const plan = alignParagraphs(oldTexts, newTexts);
    const rebuilt = plan.map((step) => {
      const pXml = rewriteParagraph(src, paras[step.from], step.text);
      return hasStyle ? applyStyleToParagraphXml(pXml, change.style) : pXml;
    }).join('');
    splices.push({ start: paras[0].start, end: paras[paras.length - 1].end, text: rebuilt });
  }
  splices.sort((a, b) => b.start - a.start);
  let out = src;
  for (const s of splices) out = out.slice(0, s.start) + s.text + out.slice(s.end);
  return out;
}

module.exports = {
  versionOf, load, textsOf, deckInfo, findSlide, slideModel, applyText, alignParagraphs, paragraphsOf,
};
