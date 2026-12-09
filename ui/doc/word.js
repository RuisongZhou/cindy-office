// Word: the page view. Paragraphs are drawn with the document's own formatting (styles, lists,
// tables, images) on a page shaped like the file's, and their text is edited in place. Only text
// changes: new paragraphs and formatting stay as they are, and saving sends the same paragraph
// edits as before.
// Part of the Word and Excel editor: scripts/build.cjs joins ui/doc/*.js into one function, so
// these files share their variables.

// Fonts Word documents name that a Mac or Windows computer may lack, with a close local font.
const FONT_FALLBACK = {
  宋体: 'Songti SC', SimSun: 'Songti SC', 新宋体: 'Songti SC', NSimSun: 'Songti SC',
  黑体: 'Heiti SC', SimHei: 'Heiti SC', 微软雅黑: 'PingFang SC', 'Microsoft YaHei': 'PingFang SC',
  等线: 'PingFang SC', DengXian: 'PingFang SC', 楷体: 'Kaiti SC', KaiTi: 'Kaiti SC', 楷体_GB2312: 'Kaiti SC',
  仿宋: 'STFangsong', FangSong: 'STFangsong', 仿宋_GB2312: 'STFangsong', 'Songti SC': 'SimSun', 'PingFang SC': 'Microsoft YaHei',
};
const DEFAULT_PAGE = { w: 794, ml: 96, mr: 96, mt: 96, mb: 96 };
const MAX_IMAGES = 40;
const images = new Map(); // `${docId}:${version}:${id}` -> Promise<{ src?, unsupported? }>

function fontFamily(list) {
  const names = [];
  for (const name of String(list || '').split('|').filter(Boolean)) {
    names.push(name);
    if (FONT_FALLBACK[name]) names.push(FONT_FALLBACK[name]);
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
  const span = h('span', { text });
  Object.assign(span.style, runCss(style));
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

/** An image of the document, loaded once per file version. Shared files show a placeholder. */
function imageEl(token) {
  const w = token.w || 120;
  const hgt = token.h || 80;
  const holder = h('span', { class: 'de-img-ph', title: T.image, contenteditable: 'false' });
  holder.style.width = `${w}px`;
  holder.style.aspectRatio = `${w} / ${hgt}`;
  holder.append(h('span', { text: T.image }));
  if (isRemote() || !currentUnit) return holder;
  const key = `${docIdOf()}:${currentUnit.version}:${token.img}`;
  if (!images.has(key)) {
    while (images.size >= MAX_IMAGES) images.delete(images.keys().next().value);
    images.set(key, P.ask('doc-media', { docId: docIdOf(), mediaId: token.img })
      .then(async (r) => {
        if (!r || !r.image) return { unsupported: r && r.unsupported };
        const src = `data:${r.image.mimeType};base64,${r.image.data}`;
        return { src: r.image.trim ? await trimMargins(src) : src };
      }, () => ({})));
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
    img.style.width = `${w}px`;
    img.style.aspectRatio = `${w} / ${hgt}`;
    holder.replaceWith(img);
  });
  return holder;
}

/** Fill a paragraph's text with its runs; a draft shows as plain text in the paragraph's style. */
function fillRuns(host, item) {
  const look = item.look || {};
  host.replaceChildren();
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
      tab.className = 'de-tab';
      host.append(tab);
    } else if (run.br) host.append(h('br'));
    else if (run.img) host.append(imageEl(run));
    else if (run.obj) host.append(h('span', { class: 'de-obj', text: T.object, contenteditable: 'false' }));
  }
  // A paragraph cut short for size shows its shortened end too.
  if (look.r.some((r) => r.n !== undefined) && at < value.length) host.append(document.createTextNode(value.slice(at)));
}

function paragraphCss(style, cell) {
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
  if (style.lp) css.lineHeight = `${style.lp}px`;
  else css.lineHeight = String(Math.round((style.lh || 1) * 1.2 * 100) / 100);
  if (style.bg) css.backgroundColor = style.bg;
  for (const [side, b] of Object.entries(style.bd || {})) {
    const name = side[0].toUpperCase() + side.slice(1);
    css[`border${name}`] = `${b.w}pt solid ${b.c}`;
    css[`padding${name}`] = `${b.gap}pt`;
  }
  if (cell) { delete css.marginLeft; delete css.marginRight; if (style.il) css.paddingLeft = `${Math.min(style.il, 24)}px`; }
  return css;
}

function paragraphEl(item, inCell) {
  const look = item.look || {};
  const style = paraStyleOf(look.p);
  const writable = isWritable();
  const editable = item.editable && writable;
  const wrap = h('div', {
    class: `de-pw${item.editable ? '' : ' is-locked'}${selectedId === item.id ? ' is-selected' : ''}`,
    'data-item-id': item.id,
    title: writable && !item.editable ? T.lockedPara : undefined,
  });
  if (style && !inCell) {
    if (style.sb) wrap.style.paddingTop = `${style.sb}px`;
    if (style.sa) wrap.style.paddingBottom = `${style.sa}px`;
  } else if (style && inCell && style.sa) wrap.style.paddingBottom = `${Math.min(style.sa, 6)}px`;
  const para = h('div', { class: 'de-p' });
  Object.assign(para.style, paragraphCss(style, inCell));
  if (look.l) {
    const mark = styledSpan(look.l.t, runStyleOf(look.l.s));
    mark.className = 'de-mark';
    mark.setAttribute('contenteditable', 'false');
    const hanging = style && style.fi < 0 ? -style.fi : 0;
    if (look.l.tab) mark.style.minWidth = hanging ? `${hanging}px` : '2em';
    else mark.style.marginRight = '0.3em';
    para.append(mark);
  }
  const host = h('span', { class: 'de-t' });
  fillRuns(host, item);
  para.append(host);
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
      hidden: !drafts.has(item.id),
      title: T.revertPara,
      'aria-label': T.revertPara,
      onmousedown: (e) => e.preventDefault(),
      onclick: (e) => {
        e.stopPropagation();
        drafts.delete(item.id);
        fillRuns(host, item);
        renderToolbar();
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
  host.addEventListener('focus', () => selectItem(item.id));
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
    setDraft(item.id, value);
  });
  host.addEventListener('keydown', (e) => {
    if (e.isComposing) return;
    if ((e.metaKey || e.ctrlKey) && (e.key.toLowerCase() === 's' || e.key === 'Enter')) {
      e.preventDefault();
      e.stopPropagation();
      saveEdits();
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
function tableEl(group, tableIndex) {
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
  const tbody = h('tbody');
  const opened = new Map(); // column -> td that a vertical merge continues
  for (const r of [...rows.keys()].sort((a, b) => a - b)) {
    const tr = h('tr');
    for (const c of [...rows.get(r).keys()].sort((a, b) => a - b)) {
      const { cell, items } = rows.get(r).get(c);
      const continued = cell.vm === 'c' && opened.get(c);
      if (continued) {
        continued.rowSpan += 1;
        // Text of a merged-away cell (usually none) stays editable in the cell it joins.
        for (const item of items) if (item.value || !item.editable) continued.append(paragraphEl(item, true));
        continue;
      }
      const td = h('td');
      if (cell.cs) td.colSpan = cell.cs;
      if (cell.bg) td.style.backgroundColor = cell.bg;
      if (cell.va) td.style.verticalAlign = cell.va === 'center' ? 'middle' : 'bottom';
      if (border) td.style.border = border;
      if (cell.vm === 'r') opened.set(c, td); else opened.delete(c);
      for (const item of items) td.append(paragraphEl(item, true));
      tr.append(td);
    }
    tbody.append(tr);
  }
  table.append(tbody);
  return h('div', { class: 'de-tbl-wrap' }, table);
}

function viewNav(delta) {
  const units = (docState && docState.units) || [];
  const at = units.findIndex((u) => u.id === currentUnitId);
  const target = units[at + delta];
  if (at < 0 || !target) return null;
  return h('button', {
    type: 'button',
    class: `de-view-nav ${delta < 0 ? 'up' : 'down'}`,
    onclick: () => step(delta),
  }, iconEl(delta < 0 ? 'left' : 'right'), delta < 0 ? T.viewBefore(target.label) : T.viewAfter(target.label));
}

function renderWordWorkspace() {
  const items = currentUnit.items || [];
  const page = (pageLook() && pageLook().page) || DEFAULT_PAGE;
  const desk = h('div', { class: 'de-desk' });
  desk.style.setProperty('--page-w', `${page.w}px`);
  // Margins shrink with the page when the sidebar is narrower than the paper.
  const margin = (value, least) => `clamp(${least}px, ${(value / page.w * 100).toFixed(2)}%, ${Math.max(least, value)}px)`;
  desk.style.setProperty('--page-ml', margin(page.ml, 18));
  desk.style.setProperty('--page-mr', margin(page.mr, 18));
  desk.style.setProperty('--page-mt', margin(page.mt, 22));
  desk.style.setProperty('--page-mb', margin(page.mb, 22));
  const before = viewNav(-1);
  if (before) desk.append(before);
  let sheet = h('div', { class: 'de-sheet' });
  desk.append(sheet);
  const newSheet = () => {
    if (!sheet.childElementCount) return;
    sheet = h('div', { class: 'de-sheet' });
    desk.append(sheet);
  };
  if (!items.length) sheet.append(h('div', { class: 'de-empty-state', text: T.emptyWord }));
  let previous = null;
  for (let i = 0; i < items.length; i++) {
    const item = items[i];
    const look = item.look || {};
    if (look.pb) newSheet();
    if (look.cell) {
      const group = [item];
      while (i + 1 < items.length && items[i + 1].look && items[i + 1].look.cell && items[i + 1].look.cell.t === look.cell.t) group.push(items[++i]);
      sheet.append(tableEl(group, look.cell.t));
      previous = null;
      if (group.some((g) => g.look.se)) newSheet();
      continue;
    }
    const el = paragraphEl(item, false);
    // Contextual spacing: no space between paragraphs of the same style.
    const style = paraStyleOf(look.p);
    if (previous && style && style.cs && previous.look.p === look.p) {
      el.style.paddingTop = '0';
      previous.el.style.paddingBottom = '0';
    }
    sheet.append(el);
    previous = { el, look };
    const breaksAfter = look.se || (look.r || []).some((r) => r.br === 'page');
    if (breaksAfter && i < items.length - 1) { newSheet(); previous = null; }
  }
  const after = viewNav(1);
  if (after) desk.append(after);
  workspaceEl.replaceChildren(desk);
}

// The page view sizes itself; nothing to grow by hand.
function autoGrowAllWordInputs() {}
