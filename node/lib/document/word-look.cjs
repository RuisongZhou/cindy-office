'use strict';
// How a Word document looks, for the sidebar's page view: paragraph and run formatting resolved
// through docDefaults, styles.xml, numbering.xml and the theme fonts, list markers, table cells,
// images and the paper of each section. It only reads; saving goes through content.cjs, which changes the text
// and the few run properties the editor's toolbar sets, and leaves every other property in place.

const path = require('node:path').posix;
const xml = require('../xml.cjs');

const local = (node) => node.name.split(':').pop();
const elements = (node) => (node ? xml.kids(node) : []);
const child = (node, name) => elements(node).find((el) => local(el) === name);
const children = (node, name) => elements(node).filter((el) => local(el) === name);
function attr(node, name) {
  if (!node) return undefined;
  for (const key of Object.keys(node.attrs)) if (key.split(':').pop() === name) return node.attrs[key];
  return undefined;
}
const number = (value) => (value === undefined || value === '' || !Number.isFinite(Number(value)) ? undefined : Number(value));
const px = (twips) => Math.round(twips / 15 * 10) / 10;
// Page geometry decides where lines and pages break, so it keeps more precision.
const fine = (twips) => Math.round(twips / 15 * 100) / 100;
const hex = (value) => (/^[0-9a-f]{6}$/i.test(value || '') ? '#' + value.toUpperCase() : undefined);
// On/off properties: <w:b/> is on, <w:b w:val="0"/> is off.
const toggle = (node) => (node ? !['0', 'false', 'off'].includes(String(attr(node, 'val') ?? '1').toLowerCase()) : undefined);
const HIGHLIGHT = {
  yellow: '#FFFF00', green: '#00FF00', cyan: '#00FFFF', magenta: '#FF00FF', blue: '#0000FF', red: '#FF0000',
  darkBlue: '#000080', darkCyan: '#008080', darkGreen: '#008000', darkMagenta: '#800080', darkRed: '#800000',
  darkYellow: '#808000', darkGray: '#808080', lightGray: '#C0C0C0', black: '#000000', white: '#FFFFFF',
};
const EMU_PER_PX = 9525;
const mergeRun = (a, b) => ({ ...a, ...b, ...(a.fonts || b.fonts ? { fonts: { ...a.fonts, ...b.fonts } } : {}) });

/** Run properties of one rPr element, merged over `into`. */
function runProps(rPr, into = {}) {
  if (!rPr) return into;
  const out = { ...into };
  for (const el of elements(rPr)) {
    switch (local(el)) {
      case 'b': out.b = toggle(el); break;
      case 'i': out.i = toggle(el); break;
      case 'u': out.u = !['none', '0', 'false'].includes(attr(el, 'val') || 'single'); break;
      case 'strike': case 'dstrike': out.s = toggle(el); break;
      case 'caps': out.caps = toggle(el); break;
      case 'smallCaps': out.sc = toggle(el); break;
      case 'vanish': out.h = toggle(el); break;
      case 'sz': if (number(attr(el, 'val'))) out.sz = number(attr(el, 'val')) / 2; break;
      case 'color': { const c = attr(el, 'val'); if (c === 'auto') delete out.c; else if (hex(c)) out.c = hex(c); break; }
      case 'highlight': { const c = HIGHLIGHT[attr(el, 'val')]; if (c) out.hl = c; else delete out.hl; break; }
      case 'shd': { const c = hex(attr(el, 'fill')); if (c) out.bg = c; break; }
      case 'vertAlign': { const v = attr(el, 'val'); if (v === 'superscript') out.va = 'sup'; else if (v === 'subscript') out.va = 'sub'; else delete out.va; break; }
      case 'rFonts': {
        const next = { ...(out.fonts || {}) };
        for (const [direct, themedKey] of [['ascii', 'asciiTheme'], ['hAnsi', 'hAnsiTheme'], ['eastAsia', 'eastAsiaTheme']]) {
          const dv = attr(el, direct);
          const tv = attr(el, themedKey);
          if (tv) next[themedKey] = tv;
          if (dv) {
            next[direct] = dv;
            if (!tv) delete next[themedKey];
          }
        }
        out.fonts = next;
        break;
      }
      default:
    }
  }
  return out;
}

/** Paragraph properties of one pPr element, merged over `into`. */
function paraProps(pPr, into = {}) {
  if (!pPr) return into;
  const out = { ...into };
  for (const el of elements(pPr)) {
    switch (local(el)) {
      case 'jc': {
        const v = attr(el, 'val');
        out.al = v === 'center' ? 'center' : ['right', 'end'].includes(v) ? 'right'
          : ['both', 'distribute', 'thaiDistribute', 'lowKashida', 'mediumKashida', 'highKashida'].includes(v) ? 'justify' : 'left';
        break;
      }
      case 'ind': {
        const ind = { ...(out.ind || {}) };
        for (const [key, names] of [['left', ['left', 'start']], ['right', ['right', 'end']], ['firstLine', ['firstLine']], ['hanging', ['hanging']]]) {
          for (const n of names) if (number(attr(el, n)) !== undefined) ind[key] = number(attr(el, n));
        }
        if (number(attr(el, 'hanging')) !== undefined) delete ind.firstLine;
        else if (number(attr(el, 'firstLine')) !== undefined) delete ind.hanging;
        out.ind = ind;
        break;
      }
      case 'spacing': {
        const sp = { ...(out.sp || {}) };
        for (const key of ['before', 'after', 'line']) if (number(attr(el, key)) !== undefined) sp[key] = number(attr(el, key));
        if (attr(el, 'lineRule')) sp.rule = attr(el, 'lineRule');
        out.sp = sp;
        break;
      }
      case 'shd': { const c = hex(attr(el, 'fill')); if (c) out.bg = c; else if (attr(el, 'fill') === 'auto') delete out.bg; break; }
      case 'pBdr': {
        const borders = { ...(out.bdr || {}) };
        for (const side of ['top', 'bottom', 'left', 'right']) {
          const b = child(el, side);
          if (!b) continue;
          if (['nil', 'none'].includes(attr(b, 'val'))) { delete borders[side]; continue; }
          borders[side] = { w: Math.max(0.5, (number(attr(b, 'sz')) || 4) / 8), c: hex(attr(b, 'color')) || '#000000', gap: number(attr(b, 'space')) || 0 };
        }
        out.bdr = borders;
        break;
      }
      case 'numPr': {
        const id = attr(child(el, 'numId'), 'val');
        const level = number(attr(child(el, 'ilvl'), 'val'));
        out.num = { id: id ?? out.num?.id, level: level ?? out.num?.level ?? 0 };
        break;
      }
      case 'pageBreakBefore': out.pb = toggle(el); break;
      case 'contextualSpacing': out.cs = toggle(el); break;
      case 'keepNext': out.kn = toggle(el); break;
      case 'keepLines': out.kl = toggle(el); break;
      case 'widowControl': out.wc = toggle(el); break;
      case 'snapToGrid': out.grid = toggle(el); break;
      default:
    }
  }
  return out;
}

function styleSheet(stylesRoot) {
  const styles = new Map();
  let defaultPara = null;
  for (const el of children(stylesRoot, 'style')) {
    const id = attr(el, 'styleId');
    if (!id) continue;
    const type = attr(el, 'type');
    styles.set(`${type}:${id}`, { type, basedOn: attr(child(el, 'basedOn'), 'val'), pPr: child(el, 'pPr'), rPr: child(el, 'rPr'), tblPr: child(el, 'tblPr') });
    if (type === 'paragraph' && ['1', 'true', 'on'].includes(attr(el, 'default'))) defaultPara = id;
  }
  const defaults = child(stylesRoot, 'docDefaults');
  const base = {
    run: runProps(child(child(defaults, 'rPrDefault'), 'rPr')),
    para: paraProps(child(child(defaults, 'pPrDefault'), 'pPr')),
  };
  const cache = new Map();
  /** Merged properties of a style and the styles it is based on. */
  function resolve(type, id, depth = 0) {
    const key = `${type}:${id}`;
    if (cache.has(key)) return cache.get(key);
    const style = styles.get(key);
    let result = { run: {}, para: {}, tblPr: null };
    if (style && depth < 20) {
      const parent = style.basedOn ? resolve(type, style.basedOn, depth + 1) : result;
      result = {
        run: runProps(style.rPr, parent.run),
        para: paraProps(style.pPr, parent.para),
        tblPr: style.tblPr || parent.tblPr || null,
      };
    }
    cache.set(key, result);
    return result;
  }
  return { base, defaultPara, resolve };
}

function themeFonts(themeRoot) {
  const scheme = themeRoot && xml.findAll(themeRoot, (el) => local(el) === 'fontScheme', false)[0];
  const fonts = {};
  for (const [kind, name] of [['major', 'majorFont'], ['minor', 'minorFont']]) {
    const group = child(scheme, name);
    fonts[kind] = { latin: attr(child(group, 'latin'), 'typeface') || '', ea: attr(child(group, 'ea'), 'typeface') || '' };
  }
  return fonts;
}

// ------------------------------------------------------------------ list numbering
const ROMAN = [[1000, 'm'], [900, 'cm'], [500, 'd'], [400, 'cd'], [100, 'c'], [90, 'xc'], [50, 'l'], [40, 'xl'], [10, 'x'], [9, 'ix'], [5, 'v'], [4, 'iv'], [1, 'i']];
const CJK_DIGITS = '〇一二三四五六七八九';
function roman(n) {
  let out = '';
  for (const [value, text] of ROMAN) while (n >= value) { out += text; n -= value; }
  return out;
}
function letters(n) {
  const ch = String.fromCharCode(97 + ((n - 1) % 26));
  return ch.repeat(Math.floor((n - 1) / 26) + 1);
}
function chinese(n) {
  if (n <= 0 || n >= 100000) return String(n);
  if (n < 10) return CJK_DIGITS[n];
  if (n < 20) return '十' + (n % 10 ? CJK_DIGITS[n % 10] : '');
  if (n < 100) return CJK_DIGITS[Math.floor(n / 10)] + '十' + (n % 10 ? CJK_DIGITS[n % 10] : '');
  return String(n);
}
function formatNumber(n, fmt) {
  switch (fmt) {
    case 'lowerLetter': return letters(n);
    case 'upperLetter': return letters(n).toUpperCase();
    case 'lowerRoman': return roman(n);
    case 'upperRoman': return roman(n).toUpperCase();
    case 'decimalZero': return n < 10 ? '0' + n : String(n);
    case 'chineseCounting': case 'chineseCountingThousand': case 'japaneseCounting': case 'taiwaneseCounting':
    case 'ideographDigital': case 'chineseLegalSimplified': return chinese(n);
    case 'ideographTraditional': return '甲乙丙丁戊己庚辛壬癸'[(n - 1) % 10];
    case 'ideographZodiac': return '子丑寅卯辰巳午未申酉戌亥'[(n - 1) % 12];
    case 'decimalEnclosedCircle': case 'decimalEnclosedCircleChinese': return n >= 1 && n <= 20 ? String.fromCharCode(0x2460 + n - 1) : String(n);
    case 'decimalEnclosedParen': return `(${n})`;
    case 'none': return '';
    default: return String(n);
  }
}
// Bullets drawn with Symbol or Wingdings use private-use code points.
const BULLETS = { '': '•', '': '▪', '': '➢', '': '✓', '': '❖', '': '■', '': '□', '': '◆', '': '•', '': '●', '': '➔' };
function bulletText(text) {
  const chars = [...(text || '')].map((ch) => BULLETS[ch] || (ch >= '' && ch <= '' ? '•' : ch)).join('');
  return chars === 'o' ? '◦' : chars || '•';
}

function numberingOf(numberingRoot) {
  const abstracts = new Map();
  for (const el of children(numberingRoot, 'abstractNum')) {
    const levels = [];
    for (const lvl of children(el, 'lvl')) {
      const index = number(attr(lvl, 'ilvl')) || 0;
      levels[index] = {
        start: number(attr(child(lvl, 'start'), 'val')) ?? 1,
        fmt: attr(child(lvl, 'numFmt'), 'val') || 'decimal',
        text: attr(child(lvl, 'lvlText'), 'val') ?? '',
        pPr: child(lvl, 'pPr'), rPr: child(lvl, 'rPr'),
        suffix: attr(child(lvl, 'suff'), 'val') || 'tab',
      };
    }
    abstracts.set(attr(el, 'abstractNumId'), levels);
  }
  const nums = new Map();
  for (const el of children(numberingRoot, 'num')) {
    const starts = {};
    for (const o of children(el, 'lvlOverride')) {
      const start = number(attr(child(o, 'startOverride'), 'val'));
      if (start !== undefined) starts[number(attr(o, 'ilvl')) || 0] = start;
    }
    nums.set(attr(el, 'numId'), { abstract: attr(child(el, 'abstractNumId'), 'val'), starts });
  }
  const counters = new Map();
  const restarted = new Set();
  return {
    level(num) {
      const instance = num && nums.get(String(num.id));
      const levels = instance && abstracts.get(instance.abstract);
      return levels ? levels[num.level || 0] || null : null;
    },
    /** The marker of the next paragraph of list `num`; call in document order. */
    next(num) {
      const instance = nums.get(String(num.id));
      const levels = instance && abstracts.get(instance.abstract);
      const level = num.level || 0;
      const def = levels && levels[level];
      if (!def) return null;
      // Lists sharing a definition continue each other's numbers unless one restarts them.
      const key = instance.abstract;
      let counts = counters.get(key);
      if (!counts || (Object.keys(instance.starts).length && !restarted.has(num.id))) {
        counts = [];
        counters.set(key, counts);
        restarted.add(num.id);
      }
      const startOf = (i) => instance.starts[i] ?? levels[i]?.start ?? 1;
      counts[level] = counts[level] === undefined ? startOf(level) : counts[level] + 1;
      counts.length = level + 1;
      if (def.fmt === 'bullet') return bulletText(def.text);
      return def.text.replace(/%([1-9])/g, (_, d) => {
        const i = Number(d) - 1;
        const value = counts[i] ?? startOf(i);
        // Legal numbering shows every level in decimal.
        return formatNumber(value, i === level ? def.fmt : (levels[i]?.fmt === 'bullet' ? 'decimal' : levels[i]?.fmt || 'decimal'));
      });
    },
  };
}

// ------------------------------------------------------------------ the document
/**
 * `part(name)` returns { name, root } of a package part; `documentPart` is word/document.xml.
 * Returns the helpers content.cjs needs to describe paragraphs for the page view.
 */
function wordLook(part, documentPart, relationshipItems, targetPart) {
  const relTarget = (type) => {
    const rel = relationshipItems.find((r) => r.attrs.Type?.endsWith('/' + type));
    return rel ? targetPart(documentPart.name, rel.attrs.Target) : null;
  };
  const stylesName = relTarget('styles');
  const sheet = styleSheet(stylesName ? part(stylesName)?.root : null);
  const numberingName = relTarget('numbering');
  const numbering = numberingOf(numberingName ? part(numberingName)?.root : null);
  const themeName = relTarget('theme');
  const theme = themeFonts(themeName ? part(themeName)?.root : null);
  const images = new Map(relationshipItems.filter((r) => r.attrs.Type?.toLowerCase().endsWith('/image'))
    .map((r) => [r.attrs.Id, targetPart(documentPart.name, r.attrs.Target)])
    .filter(([, target]) => Boolean(target)));

  const paraStyle = (pPr) => {
    const id = attr(child(pPr, 'pStyle'), 'val') || sheet.defaultPara;
    return id ? sheet.resolve('paragraph', id) : { run: {}, para: {} };
  };
  /** The list a paragraph belongs to (its own numPr, else its style's), or null. */
  function listOf(p) {
    const pPr = child(p, 'pPr');
    const num = paraProps(pPr, paraStyle(pPr).para).num;
    return num && num.id && num.id !== '0' ? num : null;
  }

  function fontList(fonts) {
    if (!fonts) return undefined;
    const themed = (key) => {
      const name = fonts[key + 'Theme'];
      if (!name) return fonts[key];
      const group = name.startsWith('major') ? theme.major : theme.minor;
      return name.endsWith('EastAsia') ? group.ea || fonts[key] : group.latin || fonts[key];
    };
    const names = [themed('ascii'), themed('hAnsi'), themed('eastAsia')].filter(Boolean);
    return names.length ? [...new Set(names)].join('|') : undefined;
  }
  /** Run properties as the page view uses them. */
  function runStyle(props) {
    const out = {};
    for (const key of ['b', 'i', 'u', 's', 'caps', 'sc', 'h']) if (props[key]) out[key] = 1;
    for (const key of ['c', 'hl', 'bg', 'va']) if (props[key]) out[key] = props[key];
    // A link without a character style of its own.
    if (props.link && !props.c) { out.c = '#0563C1'; out.u = 1; }
    out.sz = props.sz || 10;
    const fonts = fontList(props.fonts);
    if (fonts) out.f = fonts;
    return out;
  }

  /**
   * The formatting the page view showed for paragraph `p`: of its mark (what new text in an empty
   * paragraph takes) and of each run in `runNodes` (the paragraph's own <w:r> elements, in order).
   * Saving compares an edit's runs with these, so only what the user changed is written.
   */
  function effectiveRuns(p, runNodes) {
    const pPr = child(p, 'pPr');
    const baseRun = mergeRun(sheet.base.run, paraStyle(pPr).run);
    return {
      mark: runStyle(runProps(child(pPr, 'rPr'), baseRun)),
      runs: runNodes.map((r) => {
        const rPr = child(r, 'rPr');
        const charStyle = attr(child(rPr, 'rStyle'), 'val');
        const props = charStyle ? mergeRun(baseRun, sheet.resolve('character', charStyle).run) : baseRun;
        return runStyle(runProps(rPr, props));
      }),
    };
  }

  /**
   * The look of paragraph `p`. `editable` paragraphs give run lengths into their value; others
   * carry their own text. `addRun(style)` and `addPara(style)` return indexes into shared tables.
   */
  function describe(p, editable, marker, addRun, addPara) {
    const pPr = child(p, 'pPr');
    const style = paraStyle(pPr);
    const list = listOf(p);
    const level = list && numbering.level(list);
    let para = sheet.base.para;
    para = { ...para, ...style.para, sp: { ...para.sp, ...style.para.sp }, ind: { ...para.ind, ...style.para.ind } };
    if (level) para = paraProps(level.pPr, para);
    para = paraProps(pPr, para);
    const baseRun = mergeRun(sheet.base.run, style.run);
    const mark = runProps(child(pPr, 'rPr'), baseRun);
    const sp = para.sp || {};
    const ind = para.ind || {};
    const view = { m: addRun(runStyle(mark)) };
    if (para.al && para.al !== 'left') view.al = para.al;
    if (ind.left) view.il = px(ind.left);
    if (ind.right) view.ir = px(ind.right);
    if (ind.hanging) view.fi = -px(ind.hanging);
    else if (ind.firstLine) view.fi = px(ind.firstLine);
    if (sp.before) view.sb = px(sp.before);
    if (sp.after) view.sa = px(sp.after);
    if (sp.line) {
      if (!sp.rule || sp.rule === 'auto') view.lh = Math.round(sp.line / 240 * 100) / 100;
      else {
        view.lp = px(sp.line);
        if (sp.rule === 'atLeast') view.la = 1;
      }
    }
    // Page breaks: kept with the next paragraph, kept whole, no widow control, off the line grid.
    if (para.kn) view.kn = 1;
    if (para.kl) view.kl = 1;
    if (para.wc === false) view.nw = 1;
    if (para.grid === false) view.ng = 1;
    if (para.cs) view.cs = 1;
    if (para.bg) view.bg = para.bg;
    if (para.bdr && Object.keys(para.bdr).length) view.bd = para.bdr;
    const look = { p: addPara(view) };
    if (para.pb) look.pb = 1;
    if (marker) look.l = { t: marker, s: addRun(runStyle(runProps(level?.rPr, mark))), tab: level?.suffix !== 'space' && level?.suffix !== 'nothing' };

    const runs = [];
    const push = (entry) => {
      const last = runs[runs.length - 1];
      if (entry.n !== undefined && last && last.n !== undefined && last.s === entry.s) last.n += entry.n;
      else if (entry.t !== undefined && last && last.t !== undefined && last.s === entry.s) last.t += entry.t;
      else runs.push(entry);
    };
    const tag = p.name.slice(0, p.name.lastIndexOf(':') + 1);
    const visitRunChildren = (node, s) => {
      for (const el of elements(node)) {
        const name = local(el);
        if (el.name === tag + 't') {
          const text = xml.textOf('', el);
          if (text) push(editable ? { n: text.length, s } : { t: text, s });
        } else if (editable) continue;
        else if (name === 'tab' || name === 'ptab') runs.push({ tab: 1, s });
        else if (name === 'br' || name === 'cr') runs.push({ br: attr(el, 'type') === 'page' ? 'page' : 1 });
        else if (name === 'noBreakHyphen') push({ t: '-', s });
        else if (name === 'AlternateContent') {
          const before = runs.length;
          const choices = children(el, 'Choice');
          for (const choice of choices) visitRunChildren(choice, s);
          if (runs.length === before) {
            for (const fb of children(el, 'Fallback')) visitRunChildren(fb, s);
          }
        } else if (name === 'drawing' || name === 'pict' || name === 'object') {
          const found = imagesOf(el);
          if (found.length) runs.push(...found);
          else runs.push({ obj: 1 });
        }
      }
    };
    const visitRun = (r, inherited) => {
      const rPr = child(r, 'rPr');
      const charStyle = attr(child(rPr, 'rStyle'), 'val');
      let props = { ...baseRun, ...inherited };
      if (charStyle) props = mergeRun(props, sheet.resolve('character', charStyle).run);
      const s = addRun(runStyle(runProps(rPr, props)));
      visitRunChildren(r, s);
    };
    const visit = (node, inherited) => {
      for (const el of elements(node)) {
        const name = local(el);
        if (name === 'r') visitRun(el, inherited);
        else if (name === 'hyperlink') visit(el, { ...inherited, link: 1 });
        else if (name === 'AlternateContent') {
          const before = runs.length;
          for (const choice of children(el, 'Choice')) visit(choice, inherited);
          if (runs.length === before) {
            for (const fb of children(el, 'Fallback')) visit(fb, inherited);
          }
        } else if (['ins', 'smartTag', 'fldSimple', 'sdt', 'sdtContent', 'customXml', 'moveTo', 'dir', 'bdo'].includes(name)) visit(el, inherited);
      }
    };
    visit(p, {});
    if (runs.length) look.r = runs;
    return look;
  }

  /** Images of a drawing or VML picture: relationship ids and pixel sizes. */
  function imagesOf(el) {
    let nodes = xml.findAll(el, (n) => local(n) === 'blip' || local(n) === 'imagedata', false);
    if (!nodes.length) nodes = xml.findAll(el, (n) => local(n) === 'svgBlip', false);
    const ids = [];
    const seen = new Set();
    for (const node of nodes) {
      const id = attr(node, 'embed') || attr(node, 'id') || attr(node, 'relid') || attr(node, 'pict');
      if (id && images.has(id) && !seen.has(id)) {
        seen.add(id);
        ids.push(id);
      }
    }
    if (!ids.length) return [];
    const extent = xml.findAll(el, (n) => local(n) === 'extent', false)[0]
      || xml.findAll(el, (n) => local(n) === 'ext' && attr(n, 'cx') && attr(n, 'cy'), false)[0];
    let w = number(attr(extent, 'cx'));
    let h = number(attr(extent, 'cy'));
    if (w && h) { w = Math.round(w / EMU_PER_PX); h = Math.round(h / EMU_PER_PX); }
    else {
      // VML: style="width:120pt;height:80pt" (also supports px, in, cm, mm)
      const shape = xml.findAll(el, (n) => local(n) === 'shape', false)[0];
      const css = attr(shape, 'style') || '';
      const vmlSize = (key) => {
        const m = new RegExp(`(?:^|;)\\s*${key}\\s*:\\s*([\\d.]+)(pt|px|in|cm|mm)?`, 'i').exec(css);
        if (!m) return 0;
        const val = Number(m[1]);
        const unit = (m[2] || 'pt').toLowerCase();
        if (unit === 'in') return val * 96;
        if (unit === 'cm') return val * 96 / 2.54;
        if (unit === 'mm') return val * 96 / 25.4;
        if (unit === 'px') return val;
        return val * 4 / 3;
      };
      w = Math.round(vmlSize('width'));
      h = Math.round(vmlSize('height'));
    }
    const at = floating(el);
    return ids.map((id) => ({ img: id, w: w || 0, h: h || 0, ...(at ? { at } : {}) }));
  }

  /**
   * Where a picture that text does not wrap around sits, from its paragraph's corner (`page`: from
   * the corner of the sheet); undefined for one that takes room in the text.
   */
  function floating(el) {
    const anchor = xml.findAll(el, (n) => local(n) === 'anchor', false)[0];
    if (!anchor || !child(anchor, 'wrapNone')) return undefined;
    const place = (name) => {
      const node = child(anchor, name);
      const offset = number(xml.textOf('', child(node, 'posOffset') || { children: [] }));
      return { from: attr(node, 'relativeFrom'), offset: Math.round((offset || 0) / EMU_PER_PX) };
    };
    const x = place('positionH');
    const y = place('positionV');
    return {
      x: x.offset, y: y.offset,
      ...(x.from === 'page' ? { px: 1 } : {}), ...(['page', 'margin'].includes(y.from) ? { py: y.from } : {}),
      ...(['1', 'true'].includes(attr(anchor, 'behindDoc')) ? { behind: 1 } : {}),
    };
  }

  /** Top, right, bottom and left cell margins from the first of `sources` that sets each side. */
  function cellMargins(sources, standard) {
    return [['top', 'top'], ['right', 'end'], ['bottom', 'bottom'], ['left', 'start']].map(([side, alias], i) => {
      const width = number(attr(sources.map((m) => child(m, side) || child(m, alias)).find(Boolean), 'w'));
      return width === undefined ? standard[i] : px(width);
    });
  }

  /** Table layout: column widths and borders. */
  function table(tbl) {
    const tblPr = child(tbl, 'tblPr');
    const styleId = attr(child(tblPr, 'tblStyle'), 'val');
    const styled = styleId ? sheet.resolve('table', styleId).tblPr : null;
    const borders = child(tblPr, 'tblBorders') || child(styled, 'tblBorders');
    let border = null;
    if (borders) {
      const sides = elements(borders).filter((b) => !['nil', 'none'].includes(attr(b, 'val')));
      if (sides.length) {
        const b = sides.find((s) => local(s) === 'insideH') || sides[0];
        border = { w: Math.max(0.5, (number(attr(b, 'sz')) || 4) / 8), c: hex(attr(b, 'color')) || '#000000' };
      }
    }
    const cols = children(child(tbl, 'tblGrid'), 'gridCol').map((c) => px(number(attr(c, 'w')) || 0));
    const jc = attr(child(tblPr, 'jc'), 'val');
    // Cell margins; Word's own default is 108 twips left and right.
    const pad = cellMargins([child(tblPr, 'tblCellMar'), child(styled, 'tblCellMar')], [0, 7.2, 0, 7.2]);
    return { cols, pad, ...(border ? { b: border } : {}), ...(jc === 'center' ? { al: 'center' } : jc === 'right' || jc === 'end' ? { al: 'right' } : {}) };
  }
  /** A cell's place in its table; the first cell of a row carries the row's height and page break rules. */
  function cell(tc, row, column, tr) {
    const tcPr = child(tc, 'tcPr');
    const out = { r: row, c: column };
    const span = number(attr(child(tcPr, 'gridSpan'), 'val'));
    if (span > 1) out.cs = span;
    const vMerge = child(tcPr, 'vMerge');
    if (vMerge) out.vm = attr(vMerge, 'val') === 'restart' ? 'r' : 'c';
    const fill = hex(attr(child(tcPr, 'shd'), 'fill'));
    if (fill) out.bg = fill;
    const align = attr(child(tcPr, 'vAlign'), 'val');
    if (align === 'center' || align === 'bottom') out.va = align;
    if (child(tcPr, 'tcMar')) out.pad = cellMargins([child(tcPr, 'tcMar')], [null, null, null, null]);
    if (column === 0 && tr) {
      const trPr = child(tr, 'trPr');
      const height = child(trPr, 'trHeight');
      if (number(attr(height, 'val'))) {
        out.rh = px(number(attr(height, 'val')));
        if (attr(height, 'hRule') === 'exact') out.rx = 1;
      }
      if (toggle(child(trPr, 'cantSplit'))) out.rs = 1;
      if (toggle(child(trPr, 'tblHeader'))) out.hd = 1;
    }
    return out;
  }

  // Word keeps table text off the line grid unless this compatibility setting is on.
  const settingsName = relTarget('settings');
  const compat = child(settingsName ? part(settingsName)?.root : null, 'compat');
  const cellGrid = Boolean(toggle(child(compat, 'adjustLineHeightInTable')));

  /** The paper, margins, line grid and columns of a section, in px. */
  function page(sect) {
    const size = child(sect, 'pgSz');
    const margins = child(sect, 'pgMar');
    const side = (name) => Math.abs(number(attr(margins, name)) ?? 1440);
    const out = {
      w: fine(number(attr(size, 'w')) || 11906), h: fine(number(attr(size, 'h')) || 16838),
      ml: fine(side('left') + (number(attr(margins, 'gutter')) || 0)), mr: fine(side('right')),
      mt: fine(side('top')), mb: fine(side('bottom')),
    };
    // East Asian documents put lines on a grid; one with characters also spaces them out.
    const grid = child(sect, 'docGrid');
    const type = attr(grid, 'type');
    if (['lines', 'linesAndChars', 'snapToChars'].includes(type) && number(attr(grid, 'linePitch')) > 0) {
      out.line = fine(number(attr(grid, 'linePitch')));
      if (cellGrid) out.cellGrid = 1;
      const space = number(attr(grid, 'charSpace'));
      if (type !== 'lines' && space) out.char = Math.round(space / 4096 * 4 / 3 * 1000) / 1000;
    }
    const cols = child(sect, 'cols');
    const count = number(attr(cols, 'num')) || children(cols, 'col').length;
    if (count > 1) out.cols = { n: Math.min(count, 12), gap: fine(number(attr(cols, 'space')) ?? 720) };
    return out;
  }
  /** How a section starts: a new page unless it is continuous. */
  const continues = (sect) => attr(child(sect, 'type'), 'val') === 'continuous';

  return { listOf, numbering, describe, effectiveRuns, table, cell, page, continues, images };
}

module.exports = { wordLook };
