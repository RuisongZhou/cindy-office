// Word: the page view. Paragraphs are drawn with the document's own formatting (styles, lists,
// tables, images) on pages of the file's own paper (word-pages.js), and their text is edited in place. The toolbar
// changes bold, italic, underline, font and size of a selection; new paragraphs stay as they are.
// Saving sends each edited paragraph's text with its runs; the file keeps every property of a run
// that the user did not change (character styles, highlight, superscript, East Asian fonts).
// Part of the Word and Excel editor: scripts/build.cjs joins ui/doc/*.js into one function, so
// these files share their variables.

// Fonts Word documents name that a Mac or Windows computer may lack, with a close local font. The
// "Office …" fonts (workspace.css) are local Latin letters scaled to the width of the missing ones.
const FONT_FALLBACK = {
  宋体: 'Office SimSun|Songti SC', SimSun: 'Office SimSun|Songti SC', 新宋体: 'Office SimSun|Songti SC', NSimSun: 'Office SimSun|Songti SC',
  黑体: 'Office SimSun|Heiti SC', SimHei: 'Office SimSun|Heiti SC', 微软雅黑: 'Office YaHei|PingFang SC', 'Microsoft YaHei': 'Office YaHei|PingFang SC',
  等线: 'Office DengXian|PingFang SC', DengXian: 'Office DengXian|PingFang SC', 楷体: 'Office SimSun|Kaiti SC', KaiTi: 'Office SimSun|Kaiti SC', 楷体_GB2312: 'Office SimSun|Kaiti SC',
  仿宋: 'Office SimSun|STFangsong', FangSong: 'Office SimSun|STFangsong', 仿宋_GB2312: 'Office SimSun|STFangsong',
  Calibri: 'Office Calibri', Cambria: 'Office Cambria', Aptos: 'Office Aptos', 'Songti SC': 'SimSun', 'PingFang SC': 'Microsoft YaHei',
};
const MAX_IMAGES = 40;
const images = new Map(); // `${docId}:${version}:${id}` -> Promise<{ src?, unsupported? }>

const WORD_FONTS = [
  { value: '宋体', zh: '宋体', en: 'SimSun (宋体)' },
  { value: '黑体', zh: '黑体', en: 'SimHei (黑体)' },
  { value: '微软雅黑', zh: '微软雅黑', en: 'Microsoft YaHei' },
  { value: '楷体', zh: '楷体', en: 'KaiTi (楷体)' },
  { value: '仿宋', zh: '仿宋', en: 'FangSong (仿宋)' },
  { value: '等线', zh: '等线', en: 'DengXian (等线)' },
  { value: 'PingFang SC', zh: '苹方', en: 'PingFang SC' },
  { value: 'Calibri', zh: 'Calibri', en: 'Calibri' },
  { value: 'Aptos', zh: 'Aptos', en: 'Aptos' },
  { value: 'Arial', zh: 'Arial', en: 'Arial' },
  { value: 'Times New Roman', zh: 'Times New Roman', en: 'Times New Roman' },
  { value: 'Georgia', zh: 'Georgia', en: 'Georgia' },
  { value: 'Cambria', zh: 'Cambria', en: 'Cambria' },
  { value: 'Courier New', zh: 'Courier New', en: 'Courier New' },
];
const WORD_SIZES = [8, 9, 10, 10.5, 11, 12, 14, 15, 16, 18, 20, 22, 24, 26, 28, 36, 48, 72];
const ZH_SIZE_NAMES = { 10.5: '五号', 12: '小四', 14: '四号', 15: '小三', 16: '三号', 18: '小二', 22: '二号', 26: '一号', 36: '小初' };
const primaryFontName = (f) => String(f || '').split('|').map((s) => s.trim()).filter(Boolean)[0] || '';

function cloneRunStyle(style) {
  const src = style || {};
  const out = {};
  if (src.b) out.b = 1;
  if (src.i) out.i = 1;
  if (src.u) out.u = 1;
  if (src.s) out.s = 1;
  if (src.caps) out.caps = 1;
  if (src.sc) out.sc = 1;
  if (src.h) out.h = 1;
  if (src.sz) out.sz = Number(src.sz);
  if (src.f) out.f = src.f;
  if (src.c) out.c = src.c;
  if (src.hl) out.hl = src.hl;
  if (src.bg) out.bg = src.bg;
  if (src.va) out.va = src.va;
  return out;
}

function styleKey(style) {
  const s = style || {};
  return JSON.stringify([s.b ? 1 : 0, s.i ? 1 : 0, s.u ? 1 : 0, s.s ? 1 : 0, s.sz || 0, primaryFontName(s.f), s.c || '', s.hl || '', s.bg || '', s.va || '', s.caps ? 1 : 0, s.sc ? 1 : 0]);
}

function mergeAdjacentRuns(runs) {
  const out = [];
  for (const r of runs) {
    if (!r.text) continue;
    const prev = out[out.length - 1];
    if (prev && styleKey(prev.style) === styleKey(r.style)) prev.text += r.text;
    else out.push({ text: r.text, style: cloneRunStyle(r.style) });
  }
  if (!out.length) {
    const fallback = runs[0] ? cloneRunStyle(runs[0].style) : {};
    out.push({ text: '', style: fallback });
  }
  return out;
}

function baseRunStyleOf(item) {
  const look = item && item.look;
  const pStyle = look ? paraStyleOf(look.p) : null;
  return cloneRunStyle(pStyle ? runStyleOf(pStyle.m) : { sz: 10 });
}

function initialRunsOf(item) {
  if (item?.savedRuns) return item.savedRuns;
  const look = (item && item.look) || {};
  const value = (item && item.value) || '';
  const base = baseRunStyleOf(item);
  if (!look.r || !look.r.length) return [{ text: value, style: base }];
  const out = [];
  let at = 0;
  for (const run of look.r) {
    if (run.n !== undefined) {
      const text = value.slice(at, at + run.n);
      at += run.n;
      if (text) out.push({ text, style: cloneRunStyle(runStyleOf(run.s) || base) });
    }
  }
  if (at < value.length) out.push({ text: value.slice(at), style: base });
  return mergeAdjacentRuns(out.length ? out : [{ text: value, style: base }]);
}

function applyTextDiffToRuns(runs, nextText) {
  const normalized = mergeAdjacentRuns(runs);
  const oldText = normalized.map((r) => r.text).join('');
  if (oldText === nextText) return normalized;
  if (!nextText) return [{ text: '', style: cloneRunStyle(normalized[0]?.style) }];
  if (!oldText) return [{ text: nextText, style: cloneRunStyle(normalized[0]?.style) }];
  let start = 0;
  while (start < oldText.length && start < nextText.length && oldText[start] === nextText[start]) start += 1;
  let oldEnd = oldText.length;
  let newEnd = nextText.length;
  while (oldEnd > start && newEnd > start && oldText[oldEnd - 1] === nextText[newEnd - 1]) { oldEnd -= 1; newEnd -= 1; }
  const inserted = nextText.slice(start, newEnd);
  const out = [];
  let pos = 0;
  let didInsert = false;
  for (let idx = 0; idx < normalized.length; idx += 1) {
    const r = normalized[idx];
    const limit = pos + r.text.length;
    const left = r.text.slice(0, Math.max(0, start - pos));
    const right = r.text.slice(Math.max(0, oldEnd - pos));
    let mid = '';
    if (!didInsert && (start < limit || idx === normalized.length - 1)) {
      mid = inserted;
      didInsert = true;
    }
    const piece = left + mid + right;
    if (piece) out.push({ text: piece, style: cloneRunStyle(r.style) });
    pos = limit;
  }
  return mergeAdjacentRuns(out.length ? out : [{ text: nextText, style: cloneRunStyle(normalized[0]?.style) }]);
}

function currentRunsOf(item) {
  if (formatDrafts.has(item.id)) return formatDrafts.get(item.id);
  const initial = initialRunsOf(item);
  if (drafts.has(item.id)) return applyTextDiffToRuns(initial, drafts.get(item.id));
  return initial;
}

function applyStyleRange(runs, start, end, updater) {
  const normalized = mergeAdjacentRuns(runs);
  const total = normalized.reduce((sum, r) => sum + r.text.length, 0);
  if (total === 0) {
    const st = cloneRunStyle(normalized[0]?.style);
    updater(st);
    return [{ text: '', style: st }];
  }
  const s = Math.max(0, Math.min(total, start));
  const e = Math.max(s, Math.min(total, end));
  const targetStart = e > s ? s : 0;
  const targetEnd = e > s ? e : total;
  const out = [];
  let pos = 0;
  for (const r of normalized) {
    const limit = pos + r.text.length;
    if (limit <= targetStart || pos >= targetEnd) {
      out.push({ text: r.text, style: cloneRunStyle(r.style) });
    } else {
      if (pos < targetStart) {
        out.push({ text: r.text.slice(0, targetStart - pos), style: cloneRunStyle(r.style) });
      }
      const midStart = Math.max(pos, targetStart) - pos;
      const midEnd = Math.min(limit, targetEnd) - pos;
      const st = cloneRunStyle(r.style);
      updater(st);
      out.push({ text: r.text.slice(midStart, midEnd), style: st });
      if (limit > targetEnd) {
        out.push({ text: r.text.slice(targetEnd - pos), style: cloneRunStyle(r.style) });
      }
    }
    pos = limit;
  }
  return mergeAdjacentRuns(out);
}

function runsInSelection(runs, start, end) {
  const normalized = mergeAdjacentRuns(runs);
  const total = normalized.reduce((sum, r) => sum + r.text.length, 0);
  if (total === 0) return normalized;
  const s = Math.max(0, Math.min(total, start));
  const e = Math.max(s, Math.min(total, end));
  if (e === s) {
    // Collapsed caret: inspect the run right before or at the caret.
    let pos = 0;
    for (const r of normalized) {
      const limit = pos + r.text.length;
      if (s <= limit) return [r];
      pos = limit;
    }
    return [normalized[normalized.length - 1]];
  }
  const covered = [];
  let pos = 0;
  for (const r of normalized) {
    const limit = pos + r.text.length;
    if (limit > s && pos < e) covered.push(r);
    pos = limit;
  }
  return covered.length ? covered : [normalized[0]];
}

function serializeRunsForSave(runs) {
  return mergeAdjacentRuns(runs).map((r) => {
    const st = r.style || {};
    const out = { text: r.text, b: Boolean(st.b), i: Boolean(st.i), u: Boolean(st.u), s: Boolean(st.s) };
    if (st.sz && Number.isFinite(Number(st.sz))) out.sz = Math.max(5, Math.min(144, Math.round(Number(st.sz) * 2) / 2));
    const font = primaryFontName(st.f);
    if (font) out.f = font.slice(0, 120);
    if (st.c && /^#[0-9a-f]{6}$/i.test(st.c)) out.c = st.c.toUpperCase();
    return out;
  });
}

function fontFamily(list) {
  const names = [];
  for (const name of String(list || '').split('|').filter(Boolean)) {
    names.push(name);
    if (FONT_FALLBACK[name]) names.push(...FONT_FALLBACK[name].split('|'));
  }
  return [...new Set(names)].map((n) => `"${n.replace(/["\\]/g, '')}"`)
    .concat(['-apple-system', 'BlinkMacSystemFont', '"PingFang SC"', '"Microsoft YaHei"', 'sans-serif']).join(', ');
}

/** CSS of a run style from the page view's tables. */
function runCss(style) {
  if (!style) return {};
  const css = {};
  if (style.b) css.fontWeight = '700';
  if (style.i) css.fontStyle = 'italic';
  const lines = [style.u ? 'underline' : '', style.s ? 'line-through' : ''].filter(Boolean);
  if (lines.length) css.textDecorationLine = lines.join(' ');
  if (style.sz) css.fontSize = `${style.va ? style.sz * 0.65 : style.sz}pt`;
  if (style.va) css.verticalAlign = style.va === 'sup' ? 'super' : 'sub';
  if (style.c) css.color = style.c;
  if (style.hl || style.bg) css.backgroundColor = style.hl || style.bg;
  if (style.caps) css.textTransform = 'uppercase';
  if (style.sc) css.fontVariant = 'small-caps';
  if (style.h) css.display = 'none';
  if (style.f) css.fontFamily = fontFamily(style.f);
  return css;
}

function styledSpan(text, style) {
  const span = h('span', { class: 'de-run', text });
  Object.assign(span.style, runCss(style));
  span.runStyle = style;
  return span;
}

const pageLook = () => (currentUnit && currentUnit.look) || null;
const runStyleOf = (i) => { const look = pageLook(); return look && look.runs ? look.runs[i] : null; };
const paraStyleOf = (i) => { const look = pageLook(); return look && look.paras ? look.paras[i] : null; };

/** A converted picture without the blank page around it. */
function trimMargins(src) {
  return new Promise((resolve) => {
    const img = new Image();
    img.onerror = () => resolve(src);
    img.onload = () => {
      try {
        const w = img.naturalWidth;
        const hgt = img.naturalHeight;
        const canvas = document.createElement('canvas');
        canvas.width = w;
        canvas.height = hgt;
        const ctx = canvas.getContext('2d', { willReadFrequently: true });
        ctx.drawImage(img, 0, 0);
        const data = ctx.getImageData(0, 0, w, hgt).data;
        let top = hgt; let left = w; let right = -1; let bottom = -1;
        for (let y = 0; y < hgt; y++) {
          const row = y * w * 4;
          for (let x = 0; x < w; x++) {
            const i = row + x * 4;
            if (data[i + 3] > 16 && (data[i] < 245 || data[i + 1] < 245 || data[i + 2] < 245)) {
              if (x < left) left = x;
              if (x > right) right = x;
              if (y < top) top = y;
              bottom = y;
            }
          }
        }
        if (right < 0) { resolve(src); return; }
        const pad = 2;
        left = Math.max(0, left - pad); top = Math.max(0, top - pad);
        right = Math.min(w - 1, right + pad); bottom = Math.min(hgt - 1, bottom + pad);
        const out = document.createElement('canvas');
        out.width = right - left + 1;
        out.height = bottom - top + 1;
        out.getContext('2d').drawImage(canvas, left, top, out.width, out.height, 0, 0, out.width, out.height);
        resolve(out.toDataURL('image/png'));
      } catch { resolve(src); }
    };
    img.src = src;
  });
}

/** Fetch a Word image, assembling multiple chunks transparently when it exceeds the RPC line limit. */
async function loadMedia(docId, mediaId) {
  let offset = 0;
  let mimeType = '';
  let trim = false;
  const parts = [];
  let totalBytes = 0;
  let singleData = null;
  do {
    const r = await P.ask('doc-media', offset ? { docId, mediaId, offset } : { docId, mediaId });
    if (!r || !r.image) return { unsupported: r && r.unsupported };
    mimeType = mimeType || r.image.mimeType;
    trim = trim || Boolean(r.image.trim);
    if (offset === 0 && !r.next) {
      singleData = r.image.data;
      break;
    }
    const bin = atob(r.image.data);
    const bytes = new Uint8Array(bin.length);
    for (let i = 0; i < bin.length; i++) bytes[i] = bin.charCodeAt(i);
    parts.push(bytes);
    totalBytes += bytes.length;
    offset = r.next || 0;
  } while (offset);

  let data = singleData;
  if (data === null) {
    const joined = new Uint8Array(totalBytes);
    let pos = 0;
    for (const part of parts) { joined.set(part, pos); pos += part.length; }
    let bin = '';
    for (let i = 0; i < joined.length; i += 0x8000) {
      bin += String.fromCharCode.apply(null, joined.subarray(i, i + 0x8000));
    }
    data = btoa(bin);
  }
  const src = `data:${mimeType};base64,${data}`;
  return { src: trim ? await trimMargins(src) : src };
}

/** A picture text does not wrap around takes no room: it sits at its offset from the paragraph. */
function placeImage(el, at, pad) {
  if (!at) {
    if (pad) el.style.marginTop = `${pad}px`;
    return;
  }
  el.classList.add('de-img-free');
  el.style.left = at.px ? `calc(${at.x}px - var(--page-ml))` : `${at.x}px`;
  // Measured from the page or its margin: such a picture belongs to a paragraph near the top.
  el.style.top = at.py === 'page' ? `calc(${at.y}px - var(--page-mt))` : `${at.y}px`;
  if (at.behind) el.style.zIndex = '-1';
}

/** An image of the document, loaded once per file version. Cross-device shared files show a placeholder. */
function imageEl(token, pad) {
  const hasSize = token.w > 0 && token.h > 0;
  const phW = token.w || 120;
  const phH = token.h || 80;
  const holder = h('span', { class: 'de-img-ph', title: T.image, contenteditable: 'false' });
  placeImage(holder, token.at, pad);
  holder.style.width = `${phW}px`;
  holder.style.aspectRatio = `${phW} / ${phH}`;
  holder.append(h('span', { text: T.image }));
  if (!currentUnit) return holder;
  const docId = docIdOf();
  const key = `${docId}:${currentUnit.version}:${token.img}`;
  if (!images.has(key)) {
    while (images.size >= MAX_IMAGES) images.delete(images.keys().next().value);
    images.set(key, loadMedia(docId, token.img).catch(() => {
      images.delete(key);
      return {};
    }));
  }
  holder.classList.add('is-loading');
  images.get(key).then(({ src, unsupported }) => {
    holder.classList.remove('is-loading');
    if (!holder.isConnected) return;
    if (!src) {
      holder.firstChild.textContent = unsupported ? T.imageUnsupported(unsupported) : T.image;
      return;
    }
    const img = h('img', { class: 'de-img', src, alt: T.image, draggable: 'false' });
    if (hasSize) {
      img.style.width = `${token.w}px`;
      img.style.aspectRatio = `${token.w} / ${token.h}`;
    }
    placeImage(img, token.at, pad);
    img.addEventListener('error', () => {
      if (img.isConnected) {
        holder.firstChild.textContent = T.image;
        img.replaceWith(holder);
      }
    }, { once: true });
    holder.replaceWith(img);
  });
  return holder;
}

/** Fill a paragraph's text with its runs and set its line height. */
function fillRuns(host, item) {
  drawRuns(host, item);
  if (host.parentElement) paintLines(host.parentElement, item);
}

/** The runs come from formatDrafts when formatted, else look.r. */
function drawRuns(host, item) {
  const look = item.look || {};
  host.replaceChildren();
  if (formatDrafts.has(item.id)) {
    for (const run of formatDrafts.get(item.id)) {
      if (run.text) host.append(styledSpan(run.text, run.style));
    }
    spaceRuns(host);
    return;
  }
  const value = drafts.has(item.id) ? drafts.get(item.id) : item.value;
  if (drafts.has(item.id) || !look.r) {
    if (value) host.append(document.createTextNode(value));
    return;
  }
  let at = 0;
  for (const run of look.r) {
    if (run.n !== undefined) {
      const text = value.slice(at, at + run.n);
      at += run.n;
      if (text) host.append(styledSpan(text, runStyleOf(run.s)));
    } else if (run.t !== undefined) host.append(styledSpan(run.t, runStyleOf(run.s)));
    else if (run.tab) {
      const tab = styledSpan('\u2003\u2003', runStyleOf(run.s));
      tab.classList.add('de-tab');
      host.append(tab);
    } else if (run.br) host.append(h('br'));
    else if (run.img) host.append(imageEl(run, linePad(run.h, look, host.parentElement)));
    else if (run.obj) host.append(h('span', { class: 'de-obj', text: T.object, contenteditable: 'false' }));
  }
  // A paragraph cut short for size shows its shortened end too.
  if (look.r.some((r) => r.n !== undefined) && at < value.length) host.append(document.createTextNode(value.slice(at)));
  spaceRuns(host);
}

/** Space between Chinese and Latin text, also where one run ends and the next begins. */
function spaceRuns(host) {
  const text = (el) => (el && el.matches('.de-run') ? el.textContent : '');
  const around = [...host.children].map((el) => [el, text(el), text(el.previousElementSibling), text(el.nextElementSibling)]);
  for (const [el, own, before, after] of around) if (own) spaceText(el, own, before, after);
}

function paragraphCss(style, page) {
  const css = {};
  if (!style) return css;
  Object.assign(css, runCss(runStyleOf(style.m)));
  delete css.backgroundColor;
  delete css.verticalAlign;
  delete css.display;
  if (style.al) css.textAlign = style.al;
  if (style.il) css.marginLeft = `${style.il}px`;
  if (style.ir) css.marginRight = `${style.ir}px`;
  if (style.fi) css.textIndent = `${style.fi}px`;
  if (page.char) css.letterSpacing = `${page.char}px`;
  if (!style.nw) { css.orphans = '2'; css.widows = '2'; }
  if (style.bg) css.backgroundColor = style.bg;
  for (const [side, b] of Object.entries(style.bd || {})) {
    const name = side[0].toUpperCase() + side.slice(1);
    css[`border${name}`] = `${b.w}pt solid ${b.c}`;
    css[`padding${name}`] = `${b.gap}pt`;
  }
  return css;
}

function paragraphEl(item, inCell, page) {
  const look = item.look || {};
  const style = paraStyleOf(look.p);
  const writable = isWritable();
  const editable = item.editable && writable;
  const wrap = h('div', {
    class: `de-pw${item.editable ? '' : ' is-locked'}${selectedId === item.id ? ' is-selected' : ''}`,
    'data-item-id': item.id,
    title: writable && !item.editable ? T.lockedPara : undefined,
  });
  if (style) {
    // Margins, not padding: neighbours share the larger one, and it goes away at a page break.
    if (style.sb) wrap.style.marginTop = `${style.sb}px`;
    if (style.sa) wrap.style.marginBottom = `${style.sa}px`;
    if (style.kl) wrap.style.breakInside = 'avoid';
    if (style.kn && !inCell) wrap.style.breakAfter = 'avoid';
  }
  const para = h('div', { class: 'de-p' });
  para.pageGeometry = page;
  para.inCell = inCell;
  Object.assign(para.style, paragraphCss(style, page));
  if (look.l) {
    const mark = styledSpan(look.l.t, runStyleOf(look.l.s));
    mark.classList.add('de-mark');
    mark.setAttribute('contenteditable', 'false');
    const hanging = style && style.fi < 0 ? -style.fi : 0;
    if (look.l.tab) mark.style.minWidth = hanging ? `${hanging}px` : '2em';
    else mark.style.marginRight = '0.3em';
    para.append(mark);
  }
  const host = h('span', { class: 'de-t' });
  para.append(host);
  fillRuns(host, item);
  wrap.append(para);

  if (editable) {
    host.setAttribute('contenteditable', 'plaintext-only');
    host.setAttribute('spellcheck', 'false');
    host.setAttribute('role', 'textbox');
    host.setAttribute('aria-label', item.id);
    wireParagraph(host, item);
    // Clicks beside the text (an empty line, the indent) still edit this paragraph.
    para.addEventListener('mousedown', (e) => {
      if (host.contains(e.target)) return;
      e.preventDefault();
      placeCaret(host, true);
    });
  } else {
    wrap.addEventListener('click', () => selectItem(item.id));
  }

  if (item.editable && writable) {
    const tools = h('div', { class: 'de-ptools' });
    tools.append(h('button', {
      type: 'button',
      class: 'de-btn de-icon',
      'data-role': 'revert-item',
      hidden: !isItemDirty(item.id),
      title: T.revertPara,
      'aria-label': T.revertPara,
      onmousedown: (e) => e.preventDefault(),
      onclick: (e) => {
        e.stopPropagation();
        drafts.delete(item.id);
        formatDrafts.delete(item.id);
        fillRuns(host, item);
        renderToolbar();
        syncWordFormatBar();
        syncWorkspaceMarks();
        syncAiDraftHint();
      },
    }, iconEl('undo')));
    if (canAsk()) {
      tools.append(h('button', {
        type: 'button',
        class: 'de-btn de-icon',
        title: T.askPara,
        'aria-label': T.askPara,
        onmousedown: (e) => e.preventDefault(),
        onclick: (e) => {
          e.stopPropagation();
          selectItem(item.id);
          openComposer(item.id);
        },
      }, iconEl('spark')));
    }
    wrap.append(tools);
  }
  return wrap;
}

function caretOffset(host) {
  const sel = window.getSelection();
  if (!sel || !sel.rangeCount || !sel.isCollapsed) return -1;
  const range = sel.getRangeAt(0);
  if (!host.contains(range.startContainer)) return -1;
  const before = document.createRange();
  before.selectNodeContents(host);
  before.setEnd(range.startContainer, range.startOffset);
  return before.toString().length;
}

function selectionOffsets(host) {
  const sel = window.getSelection();
  if (!sel || !sel.rangeCount) return null;
  const range = sel.getRangeAt(0);
  if (!host.contains(range.startContainer) || !host.contains(range.endContainer)) return null;
  const preStart = document.createRange();
  preStart.selectNodeContents(host);
  preStart.setEnd(range.startContainer, range.startOffset);
  const start = preStart.toString().length;
  const preEnd = document.createRange();
  preEnd.selectNodeContents(host);
  preEnd.setEnd(range.endContainer, range.endOffset);
  const end = preEnd.toString().length;
  return start <= end ? { start, end } : { start: end, end: start };
}

function restoreSelection(host, start, end) {
  host.focus({ preventScroll: true });
  const walker = document.createTreeWalker(host, NodeFilter.SHOW_TEXT);
  let node = walker.nextNode();
  let pos = 0;
  let startNode = null;
  let startOffset = 0;
  let endNode = null;
  let endOffset = 0;
  while (node) {
    const len = node.nodeValue.length;
    if (!startNode && pos + len >= start) {
      startNode = node;
      startOffset = Math.max(0, start - pos);
    }
    if (!endNode && pos + len >= end) {
      endNode = node;
      endOffset = Math.max(0, end - pos);
      break;
    }
    pos += len;
    node = walker.nextNode();
  }
  const range = document.createRange();
  if (startNode && endNode) {
    range.setStart(startNode, startOffset);
    range.setEnd(endNode, endOffset);
  } else {
    range.selectNodeContents(host);
    range.collapse(false);
  }
  const sel = window.getSelection();
  sel.removeAllRanges();
  sel.addRange(range);
}

function wordHostOf(itemId) {
  if (!itemId) return null;
  return root.querySelector(`.de-pw[data-item-id="${CSS.escape(itemId)}"] .de-t[contenteditable]`);
}

function captureWordSelection() {
  if (!active || !isWord()) return null;
  const sel = window.getSelection();
  if (sel && sel.rangeCount) {
    const anchor = sel.anchorNode && (sel.anchorNode.nodeType === 1 ? sel.anchorNode : sel.anchorNode.parentElement);
    const host = anchor && anchor.closest && anchor.closest('.de-pw .de-t[contenteditable]');
    if (host) {
      const row = host.closest('.de-pw');
      const itemId = row && row.dataset.itemId;
      const off = selectionOffsets(host);
      if (itemId && off) {
        savedWordSel = { itemId, start: off.start, end: off.end };
        return savedWordSel;
      }
    }
  }
  if (selectedId) {
    const it = itemById(selectedId);
    if (it && it.editable) {
      if (savedWordSel && savedWordSel.itemId === selectedId) return savedWordSel;
      return { itemId: selectedId, start: 0, end: 0 };
    }
  }
  return null;
}

function stepPresetSize(current, delta) {
  const cur = Number(current) || 11;
  if (delta > 0) {
    for (const sz of WORD_SIZES) if (sz > cur + 0.01) return sz;
    return Math.min(144, cur + 2);
  }
  for (let i = WORD_SIZES.length - 1; i >= 0; i -= 1) if (WORD_SIZES[i] < cur - 0.01) return WORD_SIZES[i];
  return Math.max(5, cur - 1);
}

function applyWordFormat(kind, val) {
  if (!active || !isWord() || !isWritable()) return false;
  const sel = captureWordSelection();
  if (!sel) return false;
  const item = itemById(sel.itemId);
  if (!item || !item.editable) return false;
  const host = wordHostOf(item.id);
  const runs = currentRunsOf(item);
  const hasRange = sel.end > sel.start;
  const covered = hasRange ? runsInSelection(runs, sel.start, sel.end) : runs;

  let nextRuns;
  if (kind === 'bold' || kind === 'italic' || kind === 'underline') {
    const key = kind === 'bold' ? 'b' : kind === 'italic' ? 'i' : 'u';
    const turnOn = !covered.every((r) => Boolean(r.style && r.style[key]));
    nextRuns = applyStyleRange(runs, sel.start, sel.end, (st) => {
      if (turnOn) st[key] = 1;
      else delete st[key];
    });
  } else if (kind === 'font') {
    const font = String(val || '').trim();
    if (!font) return false;
    nextRuns = applyStyleRange(runs, sel.start, sel.end, (st) => { st.f = font; });
  } else if (kind === 'size') {
    const sz = Number(val);
    if (!Number.isFinite(sz) || sz < 5 || sz > 144) return false;
    const clamped = Math.round(sz * 2) / 2;
    nextRuns = applyStyleRange(runs, sel.start, sel.end, (st) => { st.sz = clamped; });
  } else if (kind === 'growStep' || kind === 'shrinkStep' || kind === 'grow1' || kind === 'shrink1') {
    nextRuns = applyStyleRange(runs, sel.start, sel.end, (st) => {
      const cur = Number(st.sz) || 11;
      if (kind === 'growStep') st.sz = stepPresetSize(cur, 1);
      else if (kind === 'shrinkStep') st.sz = stepPresetSize(cur, -1);
      else if (kind === 'grow1') st.sz = Math.min(144, Math.round((cur + 1) * 2) / 2);
      else st.sz = Math.max(5, Math.round((cur - 1) * 2) / 2);
    });
  } else {
    return false;
  }

  P.embed?.changed?.();
  queuePartnerSave();
  formatDrafts.set(item.id, nextRuns);
  const fullText = nextRuns.map((r) => r.text).join('');
  if (fullText !== item.value) drafts.set(item.id, fullText);
  if (host) {
    fillRuns(host, item);
    restoreSelection(host, sel.start, sel.end);
    savedWordSel = { itemId: item.id, start: sel.start, end: sel.end };
  }
  renderToolbar();
  syncWordFormatBar();
  syncWorkspaceMarks();
  syncAiDraftHint();
  return true;
}

function formatSizeLabel(sz) {
  if (P.lang === 'zh' && ZH_SIZE_NAMES[sz]) return `${sz} ${ZH_SIZE_NAMES[sz]}`;
  return String(sz);
}

function renderWordFormatBar() {
  if (!active || !isWord() || !isWritable()) {
    wordBarEl.hidden = true;
    return;
  }
  wordBarEl.hidden = false;
  if (!wordFontSelectEl) {
    wordFontSelectEl = h('select', {
      class: 'de-fmt-select de-fmt-font',
      'aria-label': T.fmtFont,
      title: T.fmtFont,
      onmousedown: () => { captureWordSelection(); },
      onfocus: () => { captureWordSelection(); },
      onchange: () => {
        if (wordFontSelectEl.value) applyWordFormat('font', wordFontSelectEl.value);
      },
    });
    wordSizeSelectEl = h('select', {
      class: 'de-fmt-select de-fmt-size',
      'aria-label': T.fmtSize,
      title: T.fmtSize,
      onmousedown: () => { captureWordSelection(); },
      onfocus: () => { captureWordSelection(); },
      onchange: () => {
        if (wordSizeSelectEl.value) applyWordFormat('size', Number(wordSizeSelectEl.value));
      },
    });
    const mkBtn = (cls, text, kind) => h('button', {
      type: 'button',
      class: `de-fmt-btn ${cls}`,
      text,
      onmousedown: (e) => { e.preventDefault(); captureWordSelection(); },
      onclick: () => applyWordFormat(kind),
    });
    wordGrowBtn = mkBtn('de-fmt-sz', 'A+', 'growStep');
    wordShrinkBtn = mkBtn('de-fmt-sz', 'A-', 'shrinkStep');
    wordBoldBtn = mkBtn('de-fmt-b', 'B', 'bold');
    wordItalicBtn = mkBtn('de-fmt-i', 'I', 'italic');
    wordUnderlineBtn = mkBtn('de-fmt-u', 'U', 'underline');
    wordBarEl.replaceChildren(
      wordFontSelectEl,
      wordSizeSelectEl,
      wordGrowBtn,
      wordShrinkBtn,
      h('span', { class: 'de-fmt-sep', 'aria-hidden': 'true' }),
      wordBoldBtn,
      wordItalicBtn,
      wordUnderlineBtn,
    );
  }
  wordFontSelectEl.title = T.fmtFont;
  wordFontSelectEl.setAttribute('aria-label', T.fmtFont);
  wordSizeSelectEl.title = T.fmtSize;
  wordSizeSelectEl.setAttribute('aria-label', T.fmtSize);
  wordGrowBtn.title = `${T.fmtGrow} (${MOD_KEY}⇧> / ${MOD_KEY}])`;
  wordGrowBtn.setAttribute('aria-label', T.fmtGrow);
  wordShrinkBtn.title = `${T.fmtShrink} (${MOD_KEY}⇧< / ${MOD_KEY}[)`;
  wordShrinkBtn.setAttribute('aria-label', T.fmtShrink);
  wordBoldBtn.title = `${T.fmtBold} (${MOD_KEY}B)`;
  wordBoldBtn.setAttribute('aria-label', T.fmtBold);
  wordItalicBtn.title = `${T.fmtItalic} (${MOD_KEY}I)`;
  wordItalicBtn.setAttribute('aria-label', T.fmtItalic);
  wordUnderlineBtn.title = `${T.fmtUnderline} (${MOD_KEY}U)`;
  wordUnderlineBtn.setAttribute('aria-label', T.fmtUnderline);
  syncWordFormatBar();
  syncOverflowFades();
}

function syncWordFormatBar() {
  if (!active || !isWord() || !isWritable() || !wordFontSelectEl) return;
  const sel = captureWordSelection();
  const item = sel && itemById(sel.itemId);
  const canFmt = Boolean(item && item.editable && !saving && !loadingUnit);

  for (const el of [wordFontSelectEl, wordSizeSelectEl, wordGrowBtn, wordShrinkBtn, wordBoldBtn, wordItalicBtn, wordUnderlineBtn]) {
    el.disabled = !canFmt;
  }

  let covered = [];
  if (canFmt) {
    const runs = currentRunsOf(item);
    covered = sel.end > sel.start ? runsInSelection(runs, sel.start, sel.end) : runsInSelection(runs, sel.start, sel.start);
  }

  const allBold = canFmt && covered.length > 0 && covered.every((r) => Boolean(r.style && r.style.b));
  const allItalic = canFmt && covered.length > 0 && covered.every((r) => Boolean(r.style && r.style.i));
  const allUnderline = canFmt && covered.length > 0 && covered.every((r) => Boolean(r.style && r.style.u));
  wordBoldBtn.classList.toggle('is-active', allBold);
  wordBoldBtn.setAttribute('aria-pressed', allBold ? 'true' : 'false');
  wordItalicBtn.classList.toggle('is-active', allItalic);
  wordItalicBtn.setAttribute('aria-pressed', allItalic ? 'true' : 'false');
  wordUnderlineBtn.classList.toggle('is-active', allUnderline);
  wordUnderlineBtn.setAttribute('aria-pressed', allUnderline ? 'true' : 'false');

  const fonts = [...new Set(covered.map((r) => primaryFontName(r.style && r.style.f)).filter(Boolean))];
  const curFont = fonts.length === 1 ? fonts[0] : '';
  const fontOpts = [];
  if (fonts.length > 1) fontOpts.push(h('option', { value: '', text: T.fmtMixed, disabled: true }));
  else if (!curFont) fontOpts.push(h('option', { value: '', text: T.fmtDefaultFont }));
  else if (!WORD_FONTS.some((f) => f.value === curFont)) fontOpts.push(h('option', { value: curFont, text: curFont }));
  for (const f of WORD_FONTS) {
    fontOpts.push(h('option', { value: f.value, text: P.lang === 'zh' ? f.zh : f.en }));
  }
  wordFontSelectEl.replaceChildren(...fontOpts);
  wordFontSelectEl.value = curFont;

  const sizes = [...new Set(covered.map((r) => (r.style && r.style.sz ? Number(r.style.sz) : 0)).filter(Boolean))];
  const curSize = sizes.length === 1 ? sizes[0] : 0;
  const sizeOpts = [];
  if (sizes.length > 1) sizeOpts.push(h('option', { value: '', text: T.fmtMixed, disabled: true }));
  else if (!curSize) sizeOpts.push(h('option', { value: '', text: '—' }));
  const allSizes = curSize && !WORD_SIZES.includes(curSize)
    ? [...WORD_SIZES, curSize].sort((a, b) => a - b)
    : WORD_SIZES;
  for (const sz of allSizes) {
    sizeOpts.push(h('option', { value: String(sz), text: formatSizeLabel(sz) }));
  }
  wordSizeSelectEl.replaceChildren(...sizeOpts);
  wordSizeSelectEl.value = curSize ? String(curSize) : '';
}

document.addEventListener('selectionchange', () => {
  if (!active || !isWord() || !isWritable()) return;
  const sel = window.getSelection();
  if (!sel || !sel.rangeCount) return;
  const anchor = sel.anchorNode && (sel.anchorNode.nodeType === 1 ? sel.anchorNode : sel.anchorNode.parentElement);
  const host = anchor && anchor.closest && anchor.closest('.de-pw .de-t[contenteditable]');
  if (!host) return;
  const row = host.closest('.de-pw');
  const itemId = row && row.dataset.itemId;
  if (itemId && itemId !== selectedId) {
    selectedId = itemId;
    syncWorkspaceMarks();
    syncAiScope();
  }
  captureWordSelection();
  syncWordFormatBar();
});

function placeCaret(host, atEnd) {
  host.focus({ preventScroll: true });
  const range = document.createRange();
  range.selectNodeContents(host);
  range.collapse(!atEnd);
  const sel = window.getSelection();
  sel.removeAllRanges();
  sel.addRange(range);
}

const cleanText = (text) => String(text || '').replace(/[\r\n\t\u2028\u2029]+/g, ' ');

function wireParagraph(host, item) {
  host.addEventListener('focus', () => {
    selectItem(item.id);
    captureWordSelection();
    syncWordFormatBar();
  });
  host.addEventListener('beforeinput', (e) => {
    if (e.inputType === 'insertParagraph' || e.inputType === 'insertLineBreak') {
      e.preventDefault();
      status(T.wordEnterHint, false, null, 3000);
    }
  });
  host.addEventListener('paste', (e) => {
    const text = e.clipboardData && e.clipboardData.getData('text/plain');
    e.preventDefault();
    if (!text) return;
    const clean = cleanText(text);
    document.execCommand('insertText', false, clean);
    if (clean !== text) status(T.wordPlainHint, false, null, 3000);
  });
  host.addEventListener('drop', (e) => e.preventDefault());
  host.addEventListener('input', () => {
    let value = host.textContent;
    if (/[\r\n\t\u2028\u2029]/.test(value)) {
      value = cleanText(value);
      host.textContent = value;
      placeCaret(host, true);
      status(T.wordPlainHint, false, null, 3000);
    }
    if (formatDrafts.has(item.id)) {
      const nextRuns = applyTextDiffToRuns(formatDrafts.get(item.id), value);
      formatDrafts.set(item.id, nextRuns);
    }
    setDraft(item.id, value);
    paintLines(host.parentElement, item);
    captureWordSelection();
    syncWordFormatBar();
  });
  host.addEventListener('keydown', (e) => {
    if (e.isComposing) return;
    if ((e.metaKey || e.ctrlKey) && (e.key.toLowerCase() === 's' || e.key === 'Enter')) {
      e.preventDefault();
      e.stopPropagation();
      saveEdits({ announceNoop: true });
      return;
    }
    if (e.key === 'Enter') {
      e.preventDefault();
      stepWordFocus(item.id, e.shiftKey ? -1 : 1);
      return;
    }
    const at = caretOffset(host);
    if ((e.key === 'ArrowUp' || e.key === 'ArrowLeft') && at === 0) {
      if (stepWordFocus(item.id, -1)) e.preventDefault();
    } else if ((e.key === 'ArrowDown' || e.key === 'ArrowRight') && at === host.textContent.length) {
      if (stepWordFocus(item.id, 1)) e.preventDefault();
    }
  });
}

/** Paragraphs of consecutive cells of one table, laid out as that table. */
function tableEl(group, tableIndex, page) {
  const look = pageLook();
  const meta = (look && look.tables && look.tables[tableIndex]) || { cols: [] };
  const rows = new Map();
  for (const item of group) {
    const cell = item.look.cell;
    if (!rows.has(cell.r)) rows.set(cell.r, new Map());
    const row = rows.get(cell.r);
    if (!row.has(cell.c)) row.set(cell.c, { cell, items: [] });
    row.get(cell.c).items.push(item);
  }
  const table = h('table', { class: 'de-tbl' });
  const total = meta.cols.reduce((a, b) => a + b, 0);
  if (total) {
    table.style.width = `${Math.round(total)}px`;
    table.append(h('colgroup', null, ...meta.cols.map((w) => {
      const col = h('col');
      col.style.width = `${(w / total * 100).toFixed(2)}%`;
      return col;
    })));
  }
  if (meta.al === 'center') table.style.marginInline = 'auto';
  else if (meta.al === 'right') table.style.marginLeft = 'auto';
  const border = meta.b ? `${meta.b.w}pt solid ${meta.b.c}` : '';
  const tablePad = meta.pad || [0, 7.2, 0, 7.2];
  const tbody = h('tbody');
  const thead = h('thead');
  let heading = true; // header rows are the ones the table starts with; Word repeats them on every page
  const opened = new Map(); // column -> td that a vertical merge continues
  for (const r of [...rows.keys()].sort((a, b) => a - b)) {
    const tr = h('tr');
    const rule = ([...rows.get(r).values()].find(({ cell }) => cell.c === 0) || {}).cell || {};
    if (rule.rh) tr.style.height = `${rule.rh}px`;
    if (rule.rs) tr.style.breakInside = 'avoid';
    heading = heading && Boolean(rule.hd);
    for (const c of [...rows.get(r).keys()].sort((a, b) => a - b)) {
      const { cell, items } = rows.get(r).get(c);
      const continued = cell.vm === 'c' && opened.get(c);
      if (continued) {
        continued.rowSpan += 1;
        // Text of a merged-away cell (usually none) stays editable in the cell it joins.
        for (const item of items) if (item.value || !item.editable) continued.append(paragraphEl(item, true, page));
        continue;
      }
      const td = h('td');
      td.style.padding = tablePad.map((side, i) => `${(cell.pad && cell.pad[i]) ?? side}px`).join(' ');
      if (cell.cs) td.colSpan = cell.cs;
      if (cell.bg) td.style.backgroundColor = cell.bg;
      if (cell.va) td.style.verticalAlign = cell.va === 'center' ? 'middle' : 'bottom';
      if (border) td.style.border = border;
      if (cell.vm === 'r') opened.set(c, td); else opened.delete(c);
      for (const item of items) td.append(paragraphEl(item, true, page));
      tr.append(td);
    }
    (heading ? thead : tbody).append(tr);
  }
  if (thead.childElementCount) table.append(thead);
  table.append(tbody);
  return table;
}

/** A paragraph's text, and what follows a page break inside it, as separate blocks. */
function splitAtPageBreaks(look) {
  const pieces = [[]];
  for (const run of look.r || []) {
    if (run.br === 'page') pieces.push([]); else pieces.at(-1).push(run);
  }
  return pieces;
}

function renderWordWorkspace() {
  const items = currentUnit.items || [];
  const top = workspaceEl.scrollTop;
  const pages = pageDesk();
  if (!items.length) {
    pages.at(1);
    pages.append(h('div', { class: 'de-empty-state', text: T.emptyWord }));
  }
  let previous = null;
  for (let i = 0; i < items.length; i++) {
    const item = items[i];
    const look = item.look || {};
    const page = pages.at(Number(item.id.slice(1)));
    if (look.cell) {
      const group = [item];
      while (i + 1 < items.length && items[i + 1].look && items[i + 1].look.cell && items[i + 1].look.cell.t === look.cell.t) group.push(items[++i]);
      pages.append(tableEl(group, look.cell.t, page));
      previous = null;
      if (group.some((g) => g.look.se)) pages.endSection();
      continue;
    }
    if (look.pb) pages.breakPage();
    const pieces = item.editable ? [look.r] : splitAtPageBreaks(look);
    pieces.forEach((runs, n) => {
      if (n) {
        pages.breakPage();
        // Nothing after the break: the next paragraph starts the page.
        if (n === pieces.length - 1 && !runs.length) return;
      }
      const el = paragraphEl(pieces.length > 1 ? { ...item, look: { ...look, r: runs, ...(n ? { l: undefined } : {}) } } : item, false, page);
      const style = paraStyleOf(look.p);
      // Word drops the space above a paragraph that starts a page.
      if (n || pages.broken) el.style.marginTop = '0';
      // Contextual spacing: no space between paragraphs of the same style.
      if (previous && style && style.cs && previous.look.p === look.p) {
        el.style.marginTop = '0';
        previous.el.style.marginBottom = '0';
      }
      pages.append(el);
      previous = { el, look };
    });
    if (look.se) pages.endSection();
  }
  pages.done();
  showDesk(pages.desk, top);
}
