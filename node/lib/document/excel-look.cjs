'use strict';
// How an Excel worksheet looks, for the sidebar's spreadsheet view: styles.xml (fonts, fills,
// borders, alignment, number/date formats), theme colors, column widths, row heights, merged
// cells, frozen panes, gridlines and rich-text runs. Read-only; saving goes through content.cjs.

const xml = require('../xml.cjs');

const local = (node) => node.name.split(':').pop();
const elements = (node) => (node ? xml.kids(node) : []);
const child = (node, name) => elements(node).find((el) => local(el) === name);
const children = (node, name) => elements(node).filter((el) => local(el) === name);
const num = (v) => (v === undefined || v === '' || !Number.isFinite(Number(v)) ? undefined : Number(v));
const bool = (v) => v === '1' || v === 'true';
const toggle = (el) => (el ? !['0', 'false'].includes(String(el.attrs.val ?? '1').toLowerCase()) : false);

// Standard Office default theme colors (used when xl/theme/theme1.xml is absent).
// Note Excel theme index order: 0=lt1, 1=dk1, 2=lt2, 3=dk2, 4..9=accent1..6, 10=hlink, 11=folHlink.
const DEFAULT_THEME = [
  '#FFFFFF', '#000000', '#E7E6E6', '#44546A',
  '#4472C4', '#ED7D31', '#A5A5A5', '#FFC000', '#5B9BD5', '#70AD47',
  '#0563C1', '#954F72',
];
const THEME_SLOTS = ['lt1', 'dk1', 'lt2', 'dk2', 'accent1', 'accent2', 'accent3', 'accent4', 'accent5', 'accent6', 'hlink', 'folHlink'];

// Standard Excel 64-color indexed palette (BIFF8 / OOXML §18.8.27).
const INDEXED_COLORS = [
  '#000000', '#FFFFFF', '#FF0000', '#00FF00', '#0000FF', '#FFFF00', '#FF00FF', '#00FFFF',
  '#000000', '#FFFFFF', '#FF0000', '#00FF00', '#0000FF', '#FFFF00', '#FF00FF', '#00FFFF',
  '#800000', '#008000', '#000080', '#808000', '#800080', '#008080', '#C0C0C0', '#808080',
  '#9999FF', '#993366', '#FFFFCC', '#CCFFFF', '#660066', '#FF8080', '#0066CC', '#CCCCFF',
  '#000080', '#FF00FF', '#FFFF00', '#00FFFF', '#800080', '#800000', '#008080', '#0000FF',
  '#00CCFF', '#CCFFFF', '#CCFFCC', '#FFFF99', '#99CCFF', '#FF99CC', '#CC99FF', '#FFCC99',
  '#3366FF', '#33CCCC', '#99CC00', '#FFCC00', '#FF9900', '#FF6600', '#666699', '#969696',
  '#003366', '#339966', '#003300', '#333300', '#993300', '#993366', '#333399', '#333333',
];

const NAMED_COLORS = {
  black: '#000000', white: '#FFFFFF', red: '#C00000', green: '#008000',
  blue: '#0000FF', yellow: '#996600', magenta: '#C000C0', cyan: '#008080',
};

// Built-in Excel number format codes (OOXML §18.8.30 + common CJK built-in IDs).
const BUILTIN_FMTS = {
  0: 'General',
  1: '0',
  2: '0.00',
  3: '#,##0',
  4: '#,##0.00',
  5: '$#,##0;($#,##0)',
  6: '$#,##0;[Red]($#,##0)',
  7: '$#,##0.00;($#,##0.00)',
  8: '$#,##0.00;[Red]($#,##0.00)',
  9: '0%',
  10: '0.00%',
  11: '0.00E+00',
  12: '# ?/?',
  13: '# ??/??',
  14: 'yyyy-mm-dd',
  15: 'd-mmm-yy',
  16: 'd-mmm',
  17: 'mmm-yy',
  18: 'h:mm AM/PM',
  19: 'h:mm:ss AM/PM',
  20: 'h:mm',
  21: 'h:mm:ss',
  22: 'yyyy-mm-dd h:mm',
  27: 'yyyy"年"m"月"',
  28: 'm"月"d"日"',
  29: 'm"月"d"日"',
  30: 'm-d-yy',
  31: 'yyyy"年"m"月"d"日"',
  32: 'h"时"mm"分"',
  33: 'h"时"mm"分"ss"秒"',
  34: 'yyyy"年"m"月"',
  35: 'm"月"d"日"',
  36: 'yyyy"年"m"月"',
  37: '#,##0;(#,##0)',
  38: '#,##0;[Red](#,##0)',
  39: '#,##0.00;(#,##0.00)',
  40: '#,##0.00;[Red](#,##0.00)',
  41: '#,##0;(#,##0);"-"',
  42: '$#,##0;($#,##0);"-"',
  43: '#,##0.00;(#,##0.00);"-"',
  44: '$#,##0.00;($#,##0.00);"-"',
  45: 'mm:ss',
  46: '[h]:mm:ss',
  47: 'mm:ss.0',
  48: '##0.0E+0',
  49: '@',
  50: 'yyyy"年"m"月"',
  51: 'm"月"d"日"',
  52: 'yyyy"年"m"月"',
  53: 'm"月"d"日"',
  54: 'm"月"d"日"',
  55: 'yyyy"年"m"月"',
  56: 'm"月"d"日"',
  57: 'yyyy"年"m"月"',
  58: 'm"月"d"日"',
};

const MONTHS_SHORT = ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec'];
const MONTHS_LONG = ['January', 'February', 'March', 'April', 'May', 'June', 'July', 'August', 'September', 'October', 'November', 'December'];
const DAYS_SHORT = ['Sun', 'Mon', 'Tue', 'Wed', 'Thu', 'Fri', 'Sat'];
const DAYS_LONG = ['Sunday', 'Monday', 'Tuesday', 'Wednesday', 'Thursday', 'Friday', 'Saturday'];

// ------------------------------------------------------------------ Color helpers
function hexColor(raw) {
  if (!raw) return undefined;
  const s = String(raw).trim();
  if (/^[0-9a-f]{8}$/i.test(s)) return '#' + s.slice(2).toUpperCase();
  if (/^[0-9a-f]{6}$/i.test(s)) return '#' + s.toUpperCase();
  return undefined;
}

/** Apply OOXML HSL luminance tint (-1..1) to a #RRGGBB color. */
function applyTint(hex, tint) {
  if (!hex || !tint) return hex;
  const r = parseInt(hex.slice(1, 3), 16) / 255;
  const g = parseInt(hex.slice(3, 5), 16) / 255;
  const b = parseInt(hex.slice(5, 7), 16) / 255;
  const max = Math.max(r, g, b);
  const min = Math.min(r, g, b);
  let h = 0;
  let s = 0;
  let l = (max + min) / 2;
  if (max !== min) {
    const d = max - min;
    s = l > 0.5 ? d / (2 - max - min) : d / (max + min);
    if (max === r) h = (g - b) / d + (g < b ? 6 : 0);
    else if (max === g) h = (b - r) / d + 2;
    else h = (r - g) / d + 4;
    h /= 6;
  }
  l = tint < 0 ? l * (1 + tint) : l * (1 - tint) + tint;
  l = Math.max(0, Math.min(1, l));
  const hue = (p, q, t) => {
    let x = t;
    if (x < 0) x += 1;
    if (x > 1) x -= 1;
    if (x < 1 / 6) return p + (q - p) * 6 * x;
    if (x < 1 / 2) return q;
    if (x < 2 / 3) return p + (q - p) * (2 / 3 - x) * 6;
    return p;
  };
  let nr; let ng; let nb;
  if (s === 0) { nr = ng = nb = l; }
  else {
    const q = l < 0.5 ? l * (1 + s) : l + s - l * s;
    const p = 2 * l - q;
    nr = hue(p, q, h + 1 / 3);
    ng = hue(p, q, h);
    nb = hue(p, q, h - 1 / 3);
  }
  const toHex = (v) => Math.round(v * 255).toString(16).padStart(2, '0').toUpperCase();
  return '#' + toHex(nr) + toHex(ng) + toHex(nb);
}

function themePalette(themeRoot) {
  const colors = [...DEFAULT_THEME];
  if (!themeRoot) return colors;
  const scheme = xml.findAll(themeRoot, (el) => local(el) === 'clrScheme', false)[0];
  if (!scheme) return colors;
  THEME_SLOTS.forEach((slot, idx) => {
    const node = child(scheme, slot);
    if (!node) return;
    const srgb = child(node, 'srgbClr');
    const sys = child(node, 'sysClr');
    const found = hexColor(srgb?.attrs.val || sys?.attrs.lastClr || sys?.attrs.val);
    if (found) colors[idx] = found;
  });
  return colors;
}

function resolveColor(el, theme, indexed) {
  if (!el) return undefined;
  if (bool(el.attrs.auto)) return undefined;
  let base;
  if (el.attrs.rgb) base = hexColor(el.attrs.rgb);
  else if (el.attrs.theme !== undefined) base = theme[Number(el.attrs.theme)];
  else if (el.attrs.indexed !== undefined) {
    const idx = Number(el.attrs.indexed);
    if (idx === 64) base = '#000000';
    else if (idx === 65) return undefined;
    else base = indexed[idx];
  }
  if (!base) return undefined;
  const tint = num(el.attrs.tint);
  return tint ? applyTint(base, tint) : base;
}

// ------------------------------------------------------------------ Number & date formatting
function splitSections(code) {
  const sections = [];
  let cur = '';
  let inQuote = false;
  let inBracket = false;
  for (let i = 0; i < code.length; i++) {
    const ch = code[i];
    if (ch === '\\' && i + 1 < code.length) { cur += ch + code[++i]; continue; }
    if (ch === '"') { inQuote = !inQuote; cur += ch; continue; }
    if (!inQuote) {
      if (ch === '[') inBracket = true;
      else if (ch === ']') inBracket = false;
      else if (ch === ';' && !inBracket) { sections.push(cur); cur = ''; continue; }
    }
    cur += ch;
  }
  sections.push(cur);
  return sections;
}

/** Parse brackets in one format section: extract color and strip locale/condition tags, keeping currency symbols. */
function parseSection(raw) {
  let color;
  let out = '';
  let inQuote = false;
  for (let i = 0; i < raw.length; i++) {
    const ch = raw[i];
    if (ch === '\\' && i + 1 < raw.length) { out += ch + raw[++i]; continue; }
    if (ch === '"') { inQuote = !inQuote; out += ch; continue; }
    if (!inQuote && ch === '[') {
      const end = raw.indexOf(']', i + 1);
      if (end > i) {
        const inner = raw.slice(i + 1, end);
        const low = inner.toLowerCase();
        if (NAMED_COLORS[low]) color = NAMED_COLORS[low];
        else if (/^color\d+$/.test(low)) {
          const ci = Number(low.slice(5)) - 1;
          if (INDEXED_COLORS[ci]) color = INDEXED_COLORS[ci];
        } else if (inner.startsWith('$')) {
          const sym = inner.slice(1).split('-')[0];
          if (sym) out += `"${sym.replace(/"/g, '')}"`;
        } else if (/^(h+|m+|s+)$/i.test(inner)) {
          // Elapsed time tokens like [h]:mm:ss stay intact.
          out += raw.slice(i, end + 1);
        }
        i = end;
        continue;
      }
    }
    out += ch;
  }
  return { fmt: out, color };
}

/** True when an Excel format section contains unquoted date/time tokens. */
function isDateFormat(fmt) {
  let stripped = '';
  let inQuote = false;
  for (let i = 0; i < fmt.length; i++) {
    const ch = fmt[i];
    if (ch === '\\' && i + 1 < fmt.length) { stripped += ' '; i++; continue; }
    if (ch === '"') { inQuote = !inQuote; stripped += ' '; continue; }
    if (ch === '_' && i + 1 < fmt.length) { stripped += ' '; i++; continue; }
    if (ch === '*' && i + 1 < fmt.length) { stripped += ' '; i++; continue; }
    if (!inQuote) stripped += ch;
  }
  if (/\[[hms]+\]/i.test(stripped)) return true;
  if (/[#0?%]/.test(stripped) && !/(?:^|[^a-z])(y+|d+|h+|s+|am\/pm|a\/p)(?:[^a-z]|$)/i.test(stripped)) return false;
  return /(?:^|[^a-z])(y+|m+|d+|h+|s+|am\/pm|a\/p)(?:[^a-z]|$)/i.test(stripped);
}

function excelSerialToDate(serial, date1904) {
  let days = Math.floor(serial);
  let frac = serial - days;
  if (frac < 0) { days -= 1; frac += 1; }
  const totalSec = Math.round(frac * 86400);
  const extraDays = Math.floor(totalSec / 86400);
  const secOfDay = totalSec % 86400;
  days += extraDays;
  const epoch = date1904 ? Date.UTC(1904, 0, 1) : (days >= 60 ? Date.UTC(1899, 11, 30) : Date.UTC(1899, 11, 31));
  const d = new Date(epoch + days * 86400000);
  const hours = Math.floor(secOfDay / 3600);
  const minutes = Math.floor((secOfDay % 3600) / 60);
  const seconds = secOfDay % 60;
  return {
    y: d.getUTCFullYear(), M: d.getUTCMonth() + 1, d: d.getUTCDate(), dow: d.getUTCDay(),
    h: hours, m: minutes, s: seconds,
    totalHours: Math.floor(serial * 24 + 1e-9),
    totalMinutes: Math.floor(serial * 1440 + 1e-9),
    totalSeconds: Math.round(serial * 86400),
  };
}

function formatDate(serial, fmt, date1904) {
  if (!Number.isFinite(serial) || serial < -1 || serial > 2958466) return String(serial);
  const dt = excelSerialToDate(serial, date1904);
  // Tokenize preserving literals and detecting AM/PM.
  const tokens = [];
  let hasAmPm = false;
  let i = 0;
  while (i < fmt.length) {
    const ch = fmt[i];
    if (ch === '\\' && i + 1 < fmt.length) { tokens.push({ lit: fmt[i + 1] }); i += 2; continue; }
    if (ch === '"') {
      const end = fmt.indexOf('"', i + 1);
      const endPos = end < 0 ? fmt.length : end;
      tokens.push({ lit: fmt.slice(i + 1, endPos) });
      i = endPos + 1;
      continue;
    }
    if (ch === '_' && i + 1 < fmt.length) { tokens.push({ lit: ' ' }); i += 2; continue; }
    if (ch === '*' && i + 1 < fmt.length) { i += 2; continue; }
    const rest = fmt.slice(i);
    const ampm = /^(AM\/PM|am\/pm|A\/P|a\/p)/.exec(rest);
    if (ampm) { hasAmPm = true; tokens.push({ tok: ampm[1] }); i += ampm[1].length; continue; }
    const elapsed = /^\[(h+|m+|s+)\]/i.exec(rest);
    if (elapsed) { tokens.push({ tok: '[' + elapsed[1].toLowerCase() + ']' }); i += elapsed[0].length; continue; }
    const run = /^([yMdHhms])\1*/i.exec(rest);
    if (run) { tokens.push({ tok: run[0].toLowerCase() }); i += run[0].length; continue; }
    tokens.push({ lit: ch });
    i++;
  }
  // Disambiguate m/mm as minutes when next to h or s.
  for (let k = 0; k < tokens.length; k++) {
    const t = tokens[k].tok;
    if (!t || (t !== 'm' && t !== 'mm')) continue;
    let prevTok = null;
    for (let j = k - 1; j >= 0; j--) if (tokens[j].tok) { prevTok = tokens[j].tok; break; }
    let nextTok = null;
    for (let j = k + 1; j < tokens.length; j++) if (tokens[j].tok) { nextTok = tokens[j].tok; break; }
    if ((prevTok && prevTok.includes('h')) || (nextTok && nextTok.includes('s'))) tokens[k].min = true;
  }
  const pad = (v, n = 2) => String(v).padStart(n, '0');
  const h12 = dt.h % 12 || 12;
  return tokens.map((entry) => {
    if (entry.lit !== undefined) return entry.lit;
    const t = entry.tok;
    if (entry.min) return t.length >= 2 ? pad(dt.m) : String(dt.m);
    if (t === '[h]' || t === '[hh]') return pad(dt.totalHours, t.length - 2);
    if (t === '[m]' || t === '[mm]') return pad(dt.totalMinutes, t.length - 2);
    if (t === '[s]' || t === '[ss]') return pad(dt.totalSeconds, t.length - 2);
    if (t === 'yyyy' || t === 'yyy') return String(dt.y);
    if (t === 'yy' || t === 'y') return pad(dt.y % 100);
    if (t === 'm') return String(dt.M);
    if (t === 'mm') return pad(dt.M);
    if (t === 'mmm') return MONTHS_SHORT[dt.M - 1];
    if (t === 'mmmm') return MONTHS_LONG[dt.M - 1];
    if (t === 'mmmmm') return MONTHS_SHORT[dt.M - 1][0];
    if (t === 'd') return String(dt.d);
    if (t === 'dd') return pad(dt.d);
    if (t === 'ddd') return DAYS_SHORT[dt.dow];
    if (t === 'dddd') return DAYS_LONG[dt.dow];
    if (t === 'h') return String(hasAmPm ? h12 : dt.h);
    if (t === 'hh') return pad(hasAmPm ? h12 : dt.h);
    if (t === 's') return String(dt.s);
    if (t === 'ss') return pad(dt.s);
    if (t === 'AM/PM') return dt.h < 12 ? 'AM' : 'PM';
    if (t === 'am/pm') return dt.h < 12 ? 'am' : 'pm';
    if (t === 'A/P') return dt.h < 12 ? 'A' : 'P';
    if (t === 'a/p') return dt.h < 12 ? 'a' : 'p';
    return t;
  }).join('');
}

function formatGeneral(val) {
  if (!Number.isFinite(val)) return String(val);
  if (val === 0) return '0';
  // Clean IEEE-754 noise like 1.2000000000000002 while keeping full precision for normal numbers.
  const clean = Number(val.toPrecision(12));
  const abs = Math.abs(clean);
  if (abs >= 1e11 || (abs > 0 && abs < 1e-4)) return clean.toExponential(5).replace(/\.?0+e/, 'E');
  return String(clean);
}

function formatNumericSection(val, fmt) {
  // Split into prefix literals, core numeric pattern, and suffix literals.
  const parts = [];
  let inQuote = false;
  for (let i = 0; i < fmt.length; i++) {
    const ch = fmt[i];
    if (ch === '\\' && i + 1 < fmt.length) { parts.push({ lit: fmt[++i] }); continue; }
    if (ch === '"') {
      const end = fmt.indexOf('"', i + 1);
      const endPos = end < 0 ? fmt.length : end;
      parts.push({ lit: fmt.slice(i + 1, endPos) });
      i = endPos;
      continue;
    }
    if (ch === '_' && i + 1 < fmt.length) { parts.push({ lit: ' ' }); i++; continue; }
    if (ch === '*' && i + 1 < fmt.length) { i++; continue; }
    if (ch === '%') { parts.push({ pct: true, lit: '%' }); continue; }
    if ('#0?.,Ee+-'.includes(ch)) parts.push({ pat: ch });
    else parts.push({ lit: ch });
  }
  const pctCount = parts.filter((p) => p.pct).length;
  let scaled = val * (100 ** pctCount);

  const firstPat = parts.findIndex((p) => p.pat && '#0?.'.includes(p.pat));
  if (firstPat < 0) {
    // Literal-only section (e.g. "-" for zero in accounting formats).
    return parts.map((p) => p.lit || p.pat || '').join('').trim() || formatGeneral(val);
  }
  let lastPat = firstPat;
  for (let i = parts.length - 1; i >= firstPat; i--) {
    if (parts[i].pat && '#0?.,Ee+-'.includes(parts[i].pat)) { lastPat = i; break; }
  }
  const prefixText = parts.slice(0, firstPat).map((p) => p.lit || p.pat || '').join('');
  const suffixText = parts.slice(lastPat + 1).map((p) => p.lit || p.pat || '').join('');
  const core = parts.slice(firstPat, lastPat + 1).map((p) => p.pat || '').join('');

  // Scientific notation (e.g. 0.00E+00)
  const sci = /^([#0?,]+(?:\.([#0?]+))?)[Ee]([+-])([0#]+)$/.exec(core);
  if (sci) {
    const dec = sci[2] ? sci[2].length : 0;
    const raw = scaled.toExponential(dec).toUpperCase();
    const [m, e] = raw.split('E');
    const sign = e[0];
    const exp = e.slice(1).padStart(sci[4].length, '0');
    return `${prefixText}${m}E${sign === '+' && sci[3] === '-' ? '' : sign}${exp}${suffixText}`;
  }

  // Trailing commas scale by 1000 each (e.g. #,##0,"K").
  let coreClean = core;
  let scaleCommas = 0;
  while (coreClean.endsWith(',')) { scaleCommas++; coreClean = coreClean.slice(0, -1); }
  if (scaleCommas) scaled /= 1000 ** scaleCommas;

  const [intPat = '', fracPat = ''] = coreClean.split('.');
  const useGrouping = intPat.includes(',');
  const minIntDigits = (intPat.match(/0/g) || []).length;
  const maxFracDigits = (fracPat.match(/[0#?]/g) || []).length;
  const minFracDigits = (fracPat.match(/0/g) || []).length;

  const fixed = Math.abs(scaled).toFixed(maxFracDigits);
  let [intStr, fracStr = ''] = fixed.split('.');
  if (intStr === '0' && minIntDigits === 0 && maxFracDigits > 0) intStr = '';
  else intStr = intStr.padStart(minIntDigits, '0');
  if (useGrouping && intStr.length > 3) intStr = intStr.replace(/\B(?=(\d{3})+(?!\d))/g, ',');
  if (fracStr.length > minFracDigits) {
    let end = fracStr.length;
    while (end > minFracDigits && fracStr[end - 1] === '0') end--;
    fracStr = fracStr.slice(0, end);
  }
  const numStr = fracStr ? `${intStr}.${fracStr}` : (intStr || '0');
  const sign = scaled < 0 && !prefixText.includes('-') && !prefixText.includes('(') ? '-' : '';
  return `${sign}${prefixText}${numStr}${suffixText}`.trim();
}

function formatExcelValue(raw, type, fmtCode, date1904) {
  if (raw === '' || raw === undefined || raw === null) return { text: '' };
  if (type === 'e') return { text: String(raw) };
  if (type === 'b') return { text: raw === '1' || raw === true ? 'TRUE' : 'FALSE' };
  if (type === 's' || type === 'str' || type === 'inlineStr') return { text: String(raw) };
  const n = Number(raw);
  if (!Number.isFinite(n)) return { text: String(raw) };
  const code = fmtCode && fmtCode !== 'General' ? fmtCode : '';
  if (!code || code === '@') return { text: formatGeneral(n) };
  const sections = splitSections(code);
  let chosen;
  let value = n;
  if (n > 0) chosen = sections[0];
  else if (n < 0) {
    if (sections.length >= 2) { chosen = sections[1]; value = Math.abs(n); }
    else chosen = sections[0];
  } else {
    chosen = sections.length >= 3 ? sections[2] : sections[0];
  }
  const { fmt, color } = parseSection(chosen);
  if (!fmt || fmt === 'General') return { text: formatGeneral(n), color };
  if (isDateFormat(fmt)) return { text: formatDate(n, fmt, date1904), color };
  return { text: formatNumericSection(value, fmt), color };
}

// ------------------------------------------------------------------ Stylesheet parsing
function parseFont(fontEl, theme, indexed) {
  if (!fontEl) return {};
  const out = {};
  if (toggle(child(fontEl, 'b'))) out.b = 1;
  if (toggle(child(fontEl, 'i'))) out.i = 1;
  const u = child(fontEl, 'u');
  if (u && !['none', '0', 'false'].includes(String(u.attrs.val || 'single').toLowerCase())) out.u = 1;
  if (toggle(child(fontEl, 'strike'))) out.s = 1;
  const sz = num(child(fontEl, 'sz')?.attrs.val);
  if (sz) out.sz = sz;
  const c = resolveColor(child(fontEl, 'color'), theme, indexed);
  if (c) out.c = c;
  const name = child(fontEl, 'name')?.attrs.val || child(fontEl, 'rFont')?.attrs.val;
  if (name) out.f = name;
  return out;
}

function parseStyles(stylesRoot, themeRoot) {
  const theme = themePalette(themeRoot);
  const indexed = [...INDEXED_COLORS];
  const customIdx = children(child(child(stylesRoot, 'colors'), 'indexedColors'), 'rgbColor');
  customIdx.forEach((el, i) => { const c = hexColor(el.attrs.rgb); if (c) indexed[i] = c; });

  const numFmts = { ...BUILTIN_FMTS };
  for (const el of children(child(stylesRoot, 'numFmts'), 'numFmt')) {
    const id = num(el.attrs.numFmtId);
    if (id !== undefined && el.attrs.formatCode) numFmts[id] = el.attrs.formatCode;
  }

  const fonts = children(child(stylesRoot, 'fonts'), 'font').map((f) => parseFont(f, theme, indexed));
  const fills = children(child(stylesRoot, 'fills'), 'fill').map((f, idx) => {
    const pf = child(f, 'patternFill');
    if (!pf) return null;
    const pt = pf.attrs.patternType || 'none';
    if (pt === 'none') return null;
    if (pt === 'solid') return resolveColor(child(pf, 'fgColor'), theme, indexed) || null;
    // Built-in fill #1 is gray125; only paint other non-solid fills when explicitly colored.
    if (idx <= 1 && pt === 'gray125') return null;
    return resolveColor(child(pf, 'bgColor'), theme, indexed) || resolveColor(child(pf, 'fgColor'), theme, indexed) || null;
  });

  const borders = children(child(stylesRoot, 'borders'), 'border').map((b) => {
    const out = {};
    for (const side of ['top', 'right', 'bottom', 'left']) {
      const el = child(b, side);
      const st = el?.attrs.style;
      if (!st || st === 'none') continue;
      out[side[0]] = { s: st, c: resolveColor(child(el, 'color'), theme, indexed) || '#000000' };
    }
    return Object.keys(out).length ? out : null;
  });

  const xfs = children(child(stylesRoot, 'cellXfs'), 'xf').map((xf) => {
    const style = {};
    const fontId = num(xf.attrs.fontId) ?? 0;
    const fillId = num(xf.attrs.fillId) ?? 0;
    const borderId = num(xf.attrs.borderId) ?? 0;
    const numFmtId = num(xf.attrs.numFmtId) ?? 0;
    Object.assign(style, fonts[fontId] || {});
    if (fills[fillId]) style.bg = fills[fillId];
    if (borders[borderId]) style.bd = borders[borderId];
    const align = child(xf, 'alignment');
    if (align) {
      if (align.attrs.horizontal && align.attrs.horizontal !== 'general') style.ha = align.attrs.horizontal;
      if (align.attrs.vertical) style.va = align.attrs.vertical;
      if (bool(align.attrs.wrapText)) style.w = 1;
      const indent = num(align.attrs.indent);
      if (indent > 0) style.in = Math.min(indent, 12);
    }
    const fmt = numFmts[numFmtId] || 'General';
    return { style, fmt };
  });

  const defaultFont = fonts[0] || {};
  return { xfs, theme, indexed, defaultFont };
}

// ------------------------------------------------------------------ Workbook & sheet helpers
function colPx(widthChars) {
  return Math.max(24, Math.min(420, Math.round(widthChars * 7.5 + 8)));
}
function rowPx(heightPt) {
  return Math.max(18, Math.min(420, Math.round(heightPt * 4 / 3)));
}

/**
 * `part(name)` returns { name, root } of a package part; `workbook` is xl/workbook.xml.
 * Returns helpers content.cjs uses to describe an Excel worksheet for the spreadsheet view.
 */
function excelLook(part, workbook, rels, targetPart) {
  const relTarget = (type) => {
    const rel = rels.find((r) => r.attrs.Type?.endsWith('/' + type));
    return rel ? targetPart(workbook.name, rel.attrs.Target) : null;
  };
  const stylesName = relTarget('styles');
  const themeName = relTarget('theme');
  const parsed = parseStyles(stylesName ? part(stylesName)?.root : null, themeName ? part(themeName)?.root : null);
  const wbPr = child(workbook.root, 'workbookPr');
  const date1904 = bool(wbPr?.attrs.date1904);

  function richRuns(container, addStyle) {
    const runs = [];
    for (const r of children(container, 'r')) {
      const text = xml.textOf('', child(r, 't'));
      if (!text) continue;
      const props = parseFont(child(r, 'rPr'), parsed.theme, parsed.indexed);
      const s = Object.keys(props).length ? addStyle(props) : -1;
      runs.push(s >= 0 ? { t: text, s } : { t: text });
    }
    return runs.length ? runs : null;
  }

  /**
   * Build the sheet-level `look` and per-item `look` array for one readSheet window.
   */
  function describeSheet({ sheetRoot, start, end, viewRows, columns, rows, cells, merges, shared, items, used, decodeExcel }) {
    const styles = [];
    const styleKeys = new Map();
    const addStyle = (obj) => {
      const key = JSON.stringify(obj);
      let idx = styleKeys.get(key);
      if (idx === undefined) { idx = styles.push(obj) - 1; styleKeys.set(key, idx); }
      return idx;
    };
    const xfStyleIdx = new Map();
    const styleIndexFor = (xfIdx) => {
      const key = xfIdx ?? 0;
      if (xfStyleIdx.has(key)) return xfStyleIdx.get(key);
      const entry = parsed.xfs[key];
      const idx = entry && Object.keys(entry.style).length ? addStyle(entry.style) : -1;
      xfStyleIdx.set(key, idx);
      return idx;
    };

    const fmtPr = child(sheetRoot, 'sheetFormatPr');
    const defaultColW = num(fmtPr?.attrs.defaultColWidth) || 8.43;
    const defaultRowH = num(fmtPr?.attrs.defaultRowHeight) || 15;

    // Column metadata: width, hidden, default style.
    const colMeta = new Map();
    for (const colEl of children(child(sheetRoot, 'cols'), 'col')) {
      const min = num(colEl.attrs.min);
      const max = num(colEl.attrs.max);
      if (!min || !max) continue;
      const w = num(colEl.attrs.width);
      const hidden = bool(colEl.attrs.hidden);
      const st = num(colEl.attrs.style);
      const lo = Math.max(min, start.column);
      const hi = Math.min(max, end.column);
      for (let c = lo; c <= hi; c++) {
        colMeta.set(c, { w: w !== undefined ? colPx(w) : colPx(defaultColW), hidden, s: st });
      }
    }
    const cols = [];
    for (let c = start.column; c <= end.column; c++) {
      const m = colMeta.get(c);
      cols.push({ w: m ? m.w : colPx(defaultColW), ...(m?.hidden ? { h: 1 } : {}) });
    }

    // Row metadata: height, hidden, default style.
    const rowMeta = [];
    for (const rNum of viewRows) {
      const rowEl = rows.get(rNum);
      const ht = num(rowEl?.attrs.ht);
      const custom = bool(rowEl?.attrs.customHeight);
      const hidden = bool(rowEl?.attrs.hidden);
      rowMeta.push({
        h: ht !== undefined ? rowPx(ht) : rowPx(defaultRowH),
        ...(custom ? { ch: 1 } : {}),
        ...(hidden ? { hid: 1 } : {}),
      });
    }

    // Sheet view: gridlines and frozen panes.
    const viewEl = child(child(sheetRoot, 'sheetViews'), 'sheetView');
    const gridLines = !['0', 'false'].includes(String(viewEl?.attrs.showGridLines ?? '1').toLowerCase());
    let freeze = null;
    const pane = child(viewEl, 'pane');
    if (pane && (pane.attrs.state === 'frozen' || pane.attrs.state === 'frozenSplit')) {
      const fc = num(pane.attrs.xSplit) || 0;
      const fr = num(pane.attrs.ySplit) || 0;
      if (fc > 0 || fr > 0) freeze = { c: fc, r: fr };
    }

    // AutoFilter header range (for subtle filter icons on header cells).
    const afRef = child(sheetRoot, 'autoFilter')?.attrs.ref || '';

    // Merges intersecting the current window (clipped to visible rows/cols).
    const visibleMerges = [];
    for (const m of merges) {
      if (m.end.row < start.row || m.start.row > end.row || m.end.column < start.column || m.start.column > end.column) continue;
      visibleMerges.push({
        r1: Math.max(m.start.row, start.row) - start.row,
        c1: Math.max(m.start.column, start.column) - start.column,
        r2: Math.min(m.end.row, end.row) - start.row,
        c2: Math.min(m.end.column, end.column) - start.column,
        anchor: m.start.row === Math.max(m.start.row, start.row) && m.start.column === Math.max(m.start.column, start.column),
      });
    }

    // Per-cell look.
    const itemLooks = items.map((item, idx) => {
      const rIdx = Math.floor(idx / columns.length);
      const cIdx = idx % columns.length;
      const rNum = viewRows[rIdx];
      const cNum = start.column + cIdx;
      const cell = cells.get(item.id);
      const rowEl = rows.get(rNum);
      const xfIdx = num(cell?.attrs.s) ?? (bool(rowEl?.attrs.customFormat) ? num(rowEl?.attrs.s) : undefined) ?? colMeta.get(cNum)?.s ?? 0;
      const s = styleIndexFor(xfIdx);
      const fmtCode = parsed.xfs[xfIdx]?.fmt || 'General';
      const look = {};
      if (s >= 0) look.s = s;

      if (!cell) return Object.keys(look).length ? look : null;

      const type = cell.attrs.t || 'n';
      const formula = child(cell, 'f');
      const vNode = child(cell, 'v');
      const raw = vNode ? xml.textOf('', vNode) : '';
      const hasV = Boolean(vNode) && raw !== '';

      // Type hint for Excel's default horizontal alignment (numbers right, bool/error center, text left).
      if (type === 'b' || type === 'e') look.t = type;
      else if (type === 'n' && (hasV || (!formula && item.value !== ''))) look.t = 'n';
      else if (formula && hasV && type === 'n') look.t = 'n';

      if (formula) {
        // Show cached formula value in the cell (formatted), while the formula bar edits `=EXPR`.
        if (hasV) {
          const vType = type === 'str' ? 'str' : type;
          const formatted = formatExcelValue(vType === 'str' ? decodeExcel(raw) : raw, vType, fmtCode, date1904);
          look.d = formatted.text;
          if (formatted.color) look.c = formatted.color;
        } else {
          // No cached value yet (e.g. just edited before recalculation): show the formula itself.
          look.f = 1;
        }
      } else if (type === 's') {
        const si = raw !== '' ? shared[Number(raw)] : null;
        if (si?.node && si.rich) {
          const runs = richRuns(si.node, addStyle);
          if (runs) look.r = runs;
        }
      } else if (type === 'inlineStr') {
        const inline = child(cell, 'is');
        if (inline && child(inline, 'r')) {
          const runs = richRuns(inline, addStyle);
          if (runs) look.r = runs;
        }
      } else if (type === 'n' && hasV) {
        const formatted = formatExcelValue(raw, 'n', fmtCode, date1904);
        if (formatted.text !== item.value) look.d = formatted.text;
        if (formatted.color) look.c = formatted.color;
      } else if (type === 'e' && hasV) {
        look.d = raw;
      }

      return Object.keys(look).length ? look : null;
    });

    const sheetLook = {
      styles,
      cols,
      rows: rowMeta,
      gridLines,
      ...(visibleMerges.length ? { merges: visibleMerges } : {}),
      ...(freeze ? { freeze } : {}),
      ...(afRef ? { autoFilter: afRef } : {}),
      ...(used ? { used } : {}),
      ...(parsed.defaultFont && Object.keys(parsed.defaultFont).length ? { font: parsed.defaultFont } : {}),
    };
    return { look: sheetLook, itemLooks };
  }

  return { describeSheet };
}

module.exports = { excelLook, formatExcelValue };
