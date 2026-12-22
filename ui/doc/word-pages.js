// Word pages: paper of the size the document asks for, line heights as Word sets them, page
// breaks, zoom, page numbers and moving between pages. The browser breaks the text into pages: each
// run of pages with the same paper is a multi-column box whose columns are one page's text area
// high and are stacked down the desk, so typing moves lines, table rows and images across pages.
// Part of the Word and Excel editor: scripts/build.cjs joins ui/doc/*.js into one function, so
// these files share their variables.

const DEFAULT_PAGE = { w: 793.73, h: 1122.53, ml: 96, mr: 96, mt: 96, mb: 96 };
const PAGE_GAP = 18;
// Without stacked columns (before Chromium 145) a run of pages shows as one long sheet.
const PAGED = CSS.supports('column-wrap', 'wrap') && CSS.supports('column-height', '100px');

// ------------------------------------------------------------------ paper
const PAPERS = [
  ['A3', 297, 420], ['A4', 210, 297], ['A5', 148, 210], ['A6', 105, 148], ['B4', 257, 364], ['B5', 182, 257], ['B5', 176, 250],
  ['Letter', 215.9, 279.4], ['Legal', 215.9, 355.6], ['Tabloid', 279.4, 431.8], ['Executive', 184.2, 266.7], ['16K', 184, 260], ['16K', 195, 270],
];
/** "A4", "Letter", or the size in millimetres; landscape paper says so. */
function paperName(page) {
  const mm = [page.w, page.h].map((v) => v * 25.4 / 96);
  const [short, long] = [Math.min(...mm), Math.max(...mm)];
  const known = PAPERS.find(([, w, hgt]) => Math.abs(w - short) < 1.5 && Math.abs(hgt - long) < 1.5);
  const name = known ? known[0] : `${Math.round(mm[0])} × ${Math.round(mm[1])} mm`;
  return known && page.w > page.h ? T.landscape(name) : name;
}

/** The section paragraph `n` (counted from 1) belongs to: where it starts and its paper. */
function sectionsOfDoc() {
  const look = pageLook();
  if (look && look.sections && look.sections.length) return look.sections;
  return [{ at: 1, page: { ...DEFAULT_PAGE, ...((look && look.page) || {}) } }];
}

// ------------------------------------------------------------------ line heights
// Height of a single line over the font size, as Microsoft Word sets it.
const CJK_LINE = 1.3;
const LATIN_LINE = 1.15;
const LINE_FACTORS = {
  微软雅黑: 1.715, 'Microsoft YaHei': 1.715, 'Microsoft YaHei UI': 1.715, 华文中宋: 1.725, STZhongsong: 1.725, 'Songti SC': 1.82,
  等线: 1.355, DengXian: 1.355, 'PingFang SC': 1.3, 'Heiti SC': 1.3,
  Calibri: 1.22, Cambria: 1.172, Aptos: 1.22, Arial: 1.15, 'Times New Roman': 1.15, Georgia: 1.136, Verdana: 1.216, Tahoma: 1.207,
  'Courier New': 1.133, Consolas: 1.172, Helvetica: 1.2, 'Segoe UI': 1.33,
};
const CJK_FONT = /[\u3000-\u9fff]|^(Sim|NSim|Fang|Kai|STSong|STKai|STHeiti|STFang|STXihei|STZhong|DengXian|Microsoft YaHei|PingFang|Songti|Heiti|Hiragino|MS (P?Gothic|P?Mincho)|Yu |Malgun|Batang|Noto (Sans|Serif) CJK|Source Han)/;
const CJK_TEXT = /[\u2e80-\u312f\u3130-\u9fff\uac00-\ud7af\uf900-\ufaff\uff00-\uffef]/;

/** Height of a single line of text in run style `style`, in px. */
function naturalLine(style, cjk) {
  const names = String((style && style.f) || '').split('|').filter(Boolean);
  const own = names[cjk ? names.length - 1 : 0] || '';
  const font = cjk && own && !CJK_FONT.test(own) ? '' : own;
  const factor = LINE_FACTORS[font] || (cjk || CJK_FONT.test(font) ? CJK_LINE : LATIN_LINE);
  return ((style && style.sz) || 10) * 4 / 3 * factor;
}

/** Word's line height for a paragraph whose tallest text needs `natural` px. */
function spacedLine(style, natural, page, cell) {
  const p = style || {};
  const pitch = p.ng || (cell && !page.cellGrid) ? 0 : page.line || 0;
  const single = pitch ? Math.ceil(natural / pitch - 0.02) * pitch : natural;
  if (p.lp) return p.la ? Math.max(p.lp, single) : p.lp;
  return pitch ? Math.max(single, (p.lh || 1) * pitch) : natural * (p.lh || 1);
}

/** Room above a picture that is `height` px high: on a line grid it takes whole lines. */
function linePad(height, look, para) {
  const page = (para && para.pageGeometry) || DEFAULT_PAGE;
  const style = paraStyleOf(look.p) || {};
  if (!page.line || style.ng || style.lp || (para.inCell && !page.cellGrid) || !(height > 0)) return 0;
  const shown = Math.min(height, page.h - page.mt - page.mb);
  return Math.round((Math.ceil(shown / page.line - 0.02) * page.line - shown) * 100) / 100;
}

/** How much of a line's spacing Word lets hang below the last line of a page. */
function lineSlack(style, natural, page) {
  const p = style || {};
  if (p.lp || !(p.lh > 1)) return 0;
  const single = spacedLine({ ng: p.ng }, natural, page);
  const slack = spacedLine(p, natural, page) - single;
  return page.line && !p.ng ? slack / 2 : slack;
}

// Word puts more space between Chinese and Latin text than text-autospace does; the rest is a margin.
const IDEOGRAPH = /[\u2e80-\u2fff\u3040-\u30ff\u3400-\u9fff\uf900-\ufaff]/;
const LETTER = /[0-9A-Za-z\u00c0-\u024f\u0370-\u04ff]/;
/** Fill `span` with `text`, which follows `before` and precedes `after` in its paragraph. */
function spaceText(span, text, before, after) {
  if (!LETTER.test(text) || !IDEOGRAPH.test(before.slice(-1) + text + after.slice(0, 1))) return;
  const pieces = text.split(/([\u2e80-\u2fff\u3040-\u30ff\u3400-\u9fff\uf900-\ufaff]+)/).filter(Boolean);
  span.replaceChildren(...pieces.map((piece, i) => {
    const left = IDEOGRAPH.test(i ? pieces[i - 1] : before.slice(-1)) && LETTER.test(piece[0]);
    const right = IDEOGRAPH.test(i + 1 < pieces.length ? pieces[i + 1] : after.slice(0, 1)) && LETTER.test(piece.at(-1));
    if (!left && !right) return document.createTextNode(piece);
    return h('span', { class: `${left ? 'de-gap-l' : ''} ${right ? 'de-gap-r' : ''}`.trim(), text: piece });
  }));
}

/**
 * Give paragraph `para` the line height Word would: that of its usual text, with larger runs making
 * their own lines taller. Other runs take part with no height of their own, so a font that stands in
 * for a missing one never changes the lines.
 */
function paintLines(para, item) {
  const look = item.look || {};
  const style = paraStyleOf(look.p);
  const page = para.pageGeometry || DEFAULT_PAGE;
  const mark = style ? runStyleOf(style.m) : null;
  const text = para.textContent;
  const cjk = CJK_TEXT.test(text);
  const spans = [...para.querySelectorAll('.de-run')].filter((el) => el.textContent);
  const lines = spans.map((el) => spacedLine(style, naturalLine(el.runStyle || mark, cjk), page, para.inCell));
  const base = lines.length ? Math.min(...lines) : spacedLine(style, naturalLine(mark, cjk), page, para.inCell);
  para.pageSlack = { px: lineSlack(style, naturalLine((spans[0] && spans[0].runStyle) || mark, cjk), page), weight: text.length };
  para.style.lineHeight = `${base.toFixed(2)}px`;
  spans.forEach((el, i) => { el.style.lineHeight = lines[i] > base + 0.5 ? `${lines[i].toFixed(2)}px` : '0'; });
}

// ------------------------------------------------------------------ building the pages
let pageParts = []; // { el, paper, flow, page, count, scale } per run of pages with the same paper
const paperKey = (page) => [page.w, page.h, page.ml, page.mr, page.mt, page.mb].join();

/** The desk the pages lie on, filled in document order. */
function pageDesk() {
  const desk = h('div', { class: 'de-desk' });
  const sections = sectionsOfDoc();
  // Editors of earlier versions share the file without its sections: every section end is a new page.
  const plain = !(pageLook() && pageLook().sections);
  const parts = [];
  let part = null;
  let host = null;
  let section = null;
  let breaking = false;
  let broken = false;

  const newPart = (page) => {
    const flow = h('div', { class: 'de-flow' });
    const paper = h('div', { class: 'de-paper' }, flow);
    const set = (name, value) => paper.style.setProperty(name, `${value}px`);
    set('--page-w', page.w); set('--page-h', page.h);
    set('--page-ml', page.ml); set('--page-mr', page.mr); set('--page-mt', page.mt); set('--page-mb', page.mb);
    set('--body-h', Math.max(48, page.h - page.mt - page.mb));
    set('--page-gap', page.mt + page.mb + PAGE_GAP);
    part = { el: h('div', { class: 'de-part' }, paper), paper, flow, page, count: 0, scale: 1, slack: new Map() };
    parts.push(part);
    desk.append(part.el);
    host = flow;
    breaking = false;
  };
  const enter = (next) => {
    const same = part && paperKey(part.page) === paperKey(next.page);
    if (!same) newPart(next.page);
    else if (!next.continues) breakPage();
    section = next;
    host = part.flow;
    broken = false;
    if (next.page.cols) {
      host = h('div', { class: 'de-cols' });
      host.style.columnCount = String(next.page.cols.n);
      host.style.columnGap = `${next.page.cols.gap}px`;
      place(part.flow, host);
    }
  };
  function breakPage() {
    if (!part || !part.flow.childElementCount) return;
    broken = true;
    if (PAGED) breaking = true; else { const { page } = part; newPart(page); }
  }
  function place(into, el) {
    if (breaking) { el.style.breakBefore = 'column'; breaking = false; }
    into.append(el);
  }
  return {
    desk,
    /** The paper paragraph `n` is on; starts its section when it is the first. */
    at(n) {
      const next = sections.findLast((s) => s.at <= n) || sections[0];
      if (next !== section) enter(next);
      return section.page;
    },
    breakPage,
    endSection: () => { if (plain) breakPage(); },
    /** Whether the next element comes right after a page break of its own section. */
    get broken() { return broken; },
    append(el) {
      place(host, el);
      broken = false;
      const { pageSlack } = el.querySelector('.de-p') || {};
      if (pageSlack && el.matches('.de-pw')) part.slack.set(pageSlack.px, (part.slack.get(pageSlack.px) || 0) + pageSlack.weight);
    },
    done() {
      // The spacing most of the text has decides how far a page's last line may hang.
      for (const { paper, slack } of parts) {
        const [px] = [...slack].sort((a, b) => b[1] - a[1])[0] || [0];
        paper.style.setProperty('--slack', `${px.toFixed(2)}px`);
      }
      pageParts = parts;
    },
  };
}

// ------------------------------------------------------------------ size, zoom and page count
let pageCount = 0;
let shownPage = 0;
let pagePicked = null; // { page, top }: the page asked for, until the view scrolls away from it
const deskWidth = () => workspaceEl.clientWidth - 20;

/** Fit every page to the sidebar's width (never above its real size), times the zoom chosen below. */
function scalePages() {
  const width = deskWidth();
  if (width <= 0) return;
  for (const part of pageParts) {
    part.scale = Math.min(1, width / part.page.w) * (P.zoom || 1);
    part.paper.style.transform = `scale(${part.scale})`;
    part.paper.style.setProperty('--unscale', String(1 / part.scale));
  }
}

/** Lay a sheet of paper under every page the text takes, and size the desk to match. */
function countPages() {
  let total = 0;
  for (const part of pageParts) {
    const { page, flow } = part;
    const body = flow.offsetHeight;
    const step = page.h + PAGE_GAP;
    const count = PAGED ? Math.max(1, Math.round((body + page.mt + page.mb + PAGE_GAP) / step)) : 1;
    const height = PAGED ? page.h : Math.max(page.h, body + page.mt + page.mb);
    if (count !== part.count || height !== part.sheetHeight) {
      const sheets = [...part.paper.querySelectorAll(':scope > .de-sheet')];
      for (let i = sheets.length; i < count; i++) {
        const sheet = h('div', { class: 'de-sheet' });
        sheet.style.top = `${i * step}px`;
        part.paper.insertBefore(sheet, flow);
      }
      for (const sheet of sheets.slice(count)) sheet.remove();
      for (const sheet of part.paper.querySelectorAll(':scope > .de-sheet')) sheet.style.height = `${height}px`;
      part.count = count;
      part.sheetHeight = height;
    }
    part.first = total;
    total += count;
    part.el.style.width = `${page.w * part.scale}px`;
    part.el.style.height = `${(count * (height + PAGE_GAP) - PAGE_GAP) * part.scale}px`;
  }
  return total;
}

/** Where page `index` starts in the workspace's scroll height. */
function pageTop(index) {
  const part = pageParts.findLast((p) => p.first <= index) || pageParts[0];
  return part ? part.el.offsetTop + (index - part.first) * (part.page.h + PAGE_GAP) * part.scale : 0;
}
function pageAt(y) {
  const part = pageParts.findLast((p) => p.el.offsetTop <= y) || pageParts[0];
  if (!part) return 0;
  const inside = Math.floor((y - part.el.offsetTop) / ((part.page.h + PAGE_GAP) * part.scale));
  return part.first + Math.max(0, Math.min(part.count - 1, inside));
}

/** Refit the pages, keeping the text at the top and in the middle of the view where it is. */
function layoutPages() {
  if (!active || !isWord() || !pageParts.length || !workspaceEl.clientWidth) return;
  const { scrollTop } = workspaceEl;
  const middle = (workspaceEl.scrollLeft + workspaceEl.clientWidth / 2) / workspaceEl.scrollWidth;
  const index = pageCount ? pageAt(scrollTop) : 0;
  const before = pageParts[0].scale;
  const from = pageTop(index);
  scalePages();
  const scaled = pageParts[0].scale !== before;
  const total = countPages();
  if (scaled) workspaceEl.scrollLeft = middle * workspaceEl.scrollWidth - workspaceEl.clientWidth / 2;
  if (scaled && scrollTop) workspaceEl.scrollTop = pageTop(index) + (scrollTop - from) * pageParts[0].scale / before;
  if (total !== pageCount) {
    pageCount = total;
    shownPage = -1;
    renderToolbar();
  }
  syncShownPage();
}

function syncShownPage() {
  if (!active || !isWord() || !pageParts.length) return;
  const { scrollTop, clientHeight, scrollHeight } = workspaceEl;
  if (pagePicked && Math.abs(pagePicked.top - scrollTop) > 1) pagePicked = null;
  const end = scrollTop > 0 && scrollTop + clientHeight >= scrollHeight - 2;
  // The page at a third of the view, or the one at its top when several fit in it.
  const top = pageParts.findLast((p) => p.el.offsetTop <= scrollTop + 12) || pageParts[0];
  const page = pagePicked ? pagePicked.page : end ? pageCount - 1
    : pageAt(scrollTop + Math.min(clientHeight * 0.35, top.page.h * top.scale / 2));
  if (page === shownPage) return;
  shownPage = page;
  P.renderChrome();
  rememberPlace();
}

const pageObserver = new ResizeObserver(() => layoutPages());
let scrollFrame = 0;
workspaceEl.addEventListener('scroll', () => {
  if (scrollFrame || !active || !isWord()) return;
  scrollFrame = requestAnimationFrame(() => {
    scrollFrame = 0;
    syncShownPage();
    syncComposerTitle();
  });
}, { passive: true });

/** Put a freshly built desk on screen, at the scroll position of the one it replaces. */
function showDesk(desk, top) {
  pageObserver.disconnect();
  const left = pageCount ? workspaceEl.scrollLeft : null;
  pageCount = 0;
  pagePicked = null;
  workspaceEl.replaceChildren(desk);
  layoutPages();
  workspaceEl.scrollTop = top;
  workspaceEl.scrollLeft = left ?? (workspaceEl.scrollWidth - workspaceEl.clientWidth) / 2;
  syncShownPage();
  pageObserver.observe(workspaceEl);
  for (const part of pageParts) pageObserver.observe(part.flow);
}

function clearPages() {
  pageObserver.disconnect();
  clearTimeout(placeTimer);
  pageParts = [];
  pageCount = 0;
  shownPage = 0;
  pagePicked = null;
}

// ------------------------------------------------------------------ moving between pages
function goToPage(index) {
  if (!pageCount) return;
  const page = Math.max(0, Math.min(pageCount - 1, index));
  workspaceEl.scrollTop = Math.max(0, pageTop(page) - 10);
  pagePicked = { page, top: workspaceEl.scrollTop };
  syncShownPage();
}

/** The paragraph at the top of the view: what "this part of the document" means when none is selected. */
function visibleItemId() {
  if (!workspaceEl.clientHeight) return null;
  const top = workspaceEl.getBoundingClientRect().top + 24;
  const rows = workspaceEl.querySelectorAll('.de-pw');
  let low = 0;
  let high = rows.length - 1;
  while (low < high) {
    const mid = (low + high) >> 1;
    if (rows[mid].getBoundingClientRect().bottom < top) low = mid + 1; else high = mid;
  }
  return rows[low] ? rows[low].dataset.itemId : null;
}

/** The pages section `unitId` is on, such as "2–3"; empty when it is not laid out. */
function pagesOfSection(unitId) {
  const section = currentUnit && (currentUnit.units || []).find((u) => u.id === unitId);
  if (!section || !pageCount) return '';
  const edge = (n) => workspaceEl.querySelector(`.de-pw[data-item-id="p${n}"]`);
  const [first, last] = [edge(section.start), edge(section.end)];
  if (!first || !last) return '';
  const offset = workspaceEl.scrollTop - workspaceEl.getBoundingClientRect().top;
  const from = pageAt(first.getClientRects()[0].top + offset + 1) + 1;
  const to = pageAt([...last.getClientRects()].at(-1).bottom + offset - 1) + 1;
  return from === to ? String(from) : `${from}–${to}`;
}

/** Remember the section being read, so the file opens there next time. */
let placeTimer = 0;
let placeSaved = null;
function rememberPlace() {
  clearTimeout(placeTimer);
  if (isShared()) return;
  placeTimer = setTimeout(() => {
    if (!active || !isWord() || !currentUnit || saving || loadingUnit) return;
    const id = docIdOf();
    const unitId = sectionOf(visibleItemId());
    const key = `${id}:${unitId}`;
    if (!unitId || key === placeSaved) return;
    placeSaved = key;
    P.ask('doc-unit', { docId: id, unitId, remember: true }).catch(() => {});
  }, 1500);
}
