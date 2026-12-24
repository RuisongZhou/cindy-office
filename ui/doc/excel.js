// Excel: native spreadsheet view with styles, number/date formatting, column widths, row heights,
// merged cells, frozen panes, sheet tabs, formula bar with editable Name Box, and inline editing.
// Part of the Word and Excel editor: scripts/build.cjs joins ui/doc/*.js into one function, so
// these files share their variables.

// ------------------------------------------------------------------ Excel address / range helpers
function parseCellAddr(raw) {
  const m = /^([A-Z]{1,3})([1-9]\d{0,6})$/.exec(String(raw || '').trim().toUpperCase());
  if (!m) return null;
  let col = 0;
  for (const ch of m[1]) col = col * 26 + ch.charCodeAt(0) - 64;
  const row = Number(m[2]);
  if (col < 1 || col > MAX_EXCEL_COL || row < 1 || row > MAX_EXCEL_ROW) return null;
  return { col, row };
}

function colToLetters(n) {
  let out = '';
  let x = n;
  while (x > 0) {
    x--;
    out = String.fromCharCode((x % 26) + 65) + out;
    x = Math.floor(x / 26);
  }
  return out;
}

function formatRange(startCol, startRow, endCol, endRow) {
  const c1 = Math.max(1, Math.min(MAX_EXCEL_COL, startCol));
  const r1 = Math.max(1, Math.min(MAX_EXCEL_ROW, startRow));
  const c2 = Math.max(c1, Math.min(MAX_EXCEL_COL, endCol));
  const r2 = Math.max(r1, Math.min(MAX_EXCEL_ROW, endRow));
  return `${colToLetters(c1)}${r1}:${colToLetters(c2)}${r2}`;
}

function parseRangeInput(raw) {
  const cleaned = String(raw || '').trim().toUpperCase().replace(/\s+/g, '');
  if (!cleaned) return { range: undefined, focusId: null };
  const parts = cleaned.split(':');
  if (parts.length > 2) return null;
  const start = parseCellAddr(parts[0]);
  if (!start) return null;
  if (parts.length === 1) {
    // If the cell is already in the current viewport, focus it without reloading.
    if (currentUnit && currentUnit.range && rangeContains(currentUnit.range, parts[0])) {
      return { range: currentUnit.range, focusId: parts[0], inView: true };
    }
    // Otherwise open a comfortable viewport anchored at that cell and focus it.
    const endCol = Math.min(MAX_EXCEL_COL, start.col + 11);
    const endRow = Math.min(MAX_EXCEL_ROW, start.row + 29);
    return { range: formatRange(start.col, start.row, endCol, endRow), focusId: parts[0] };
  }
  const end = parseCellAddr(parts[1]);
  if (!end || end.col < start.col || end.row < start.row) return null;
  const cols = end.col - start.col + 1;
  const rows = end.row - start.row + 1;
  if (cols > MAX_COLS || rows > MAX_ROWS || cols * rows > MAX_CELLS) return null;
  return { range: `${parts[0]}:${parts[1]}`, focusId: parts[0] };
}

function parseExactRange(range) {
  const parts = String(range || DEFAULT_RANGE).trim().toUpperCase().split(':');
  const start = parseCellAddr(parts[0]);
  const end = parseCellAddr(parts[1] || parts[0]);
  if (!start || !end) return { start: { col: 1, row: 1 }, end: { col: 10, row: 20 } };
  return { start, end };
}

function isNumericString(v) {
  return typeof v === 'string' && v !== '' && /^-?(?:0|[1-9]\d*)(?:\.\d+)?(?:[eE][+-]?\d+)?$/.test(v.trim());
}

// ------------------------------------------------------------------ Excel look / style helpers
const sheetLook = () => (currentUnit && currentUnit.look) || null;
const excelStyleOf = (i) => {
  const look = sheetLook();
  return look && look.styles && i !== undefined && i >= 0 ? look.styles[i] : null;
};

function borderCss(b) {
  if (!b || !b.s) return '';
  const c = b.c || '#000000';
  switch (b.s) {
    case 'hair': return `0.75px solid ${c}`;
    case 'thin': return `1px solid ${c}`;
    case 'medium': return `2px solid ${c}`;
    case 'thick': return `3px solid ${c}`;
    case 'double': return `3px double ${c}`;
    case 'dotted': return `1px dotted ${c}`;
    case 'dashed': case 'dashDot': case 'dashDotDot': return `1px dashed ${c}`;
    case 'mediumDashed': case 'mediumDashDot': case 'mediumDashDotDot': case 'slantDashDot': return `2px dashed ${c}`;
    default: return `1px solid ${c}`;
  }
}

function excelFontCss(style) {
  if (!style) return {};
  const css = {};
  if (style.b) css.fontWeight = '700';
  if (style.i) css.fontStyle = 'italic';
  const lines = [style.u ? 'underline' : '', style.s ? 'line-through' : ''].filter(Boolean);
  if (lines.length) css.textDecorationLine = lines.join(' ');
  if (style.sz) css.fontSize = `${style.sz}pt`;
  if (style.c) css.color = style.c;
  if (style.f) css.fontFamily = fontFamily(style.f);
  return css;
}

function applyCellStyle(td, style, itemLook) {
  if (style) {
    Object.assign(td.style, excelFontCss(style));
    if (style.bg) td.style.backgroundColor = style.bg;
    if (style.bd) {
      if (style.bd.t) td.style.borderTop = borderCss(style.bd.t);
      if (style.bd.r) td.style.borderRight = borderCss(style.bd.r);
      if (style.bd.b) td.style.borderBottom = borderCss(style.bd.b);
      if (style.bd.l) td.style.borderLeft = borderCss(style.bd.l);
    }
    if (style.va) {
      td.style.verticalAlign = style.va === 'top' ? 'top' : style.va === 'bottom' ? 'bottom' : 'middle';
    }
    if (style.ha) {
      td.style.textAlign = (style.ha === 'center' || style.ha === 'centerContinuous') ? 'center'
        : style.ha === 'right' ? 'right'
        : (style.ha === 'justify' || style.ha === 'distributed') ? 'justify' : 'left';
    }
    if (style.w) td.classList.add('is-wrap');
    if (style.in) td.style.setProperty('--cell-indent', `${style.in * 10}px`);
  }
  if (itemLook && itemLook.c) td.style.color = itemLook.c;
}

/** What a cell shows when not being edited: draft if dirty, else formatted display / cached formula result. */
function cellDisplayText(item) {
  if (!item) return '';
  if (drafts.has(item.id)) return drafts.get(item.id);
  if (item.look && item.look.d !== undefined) return item.look.d;
  return item.value || '';
}

function cellIsRawFormula(item) {
  if (!item) return false;
  const val = valueOf(item.id);
  if (!val.startsWith('=')) return false;
  if (drafts.has(item.id)) return true;
  return !(item.look && item.look.d !== undefined);
}

function effectiveExcelStyle(item) {
  const baseFont = (sheetLook() && sheetLook().font) || {};
  const cellStyle = item && item.look ? excelStyleOf(item.look.s) : null;
  const draft = item && cellStyleDrafts.get(item.id);
  const out = { ...baseFont, ...(cellStyle || {}), ...item?.savedStyle };
  if (draft) {
    if (draft.b !== undefined) out.b = draft.b ? 1 : 0;
    if (draft.i !== undefined) out.i = draft.i ? 1 : 0;
    if (draft.u !== undefined) out.u = draft.u ? 1 : 0;
    if (draft.sz !== undefined) out.sz = draft.sz;
    if (draft.f !== undefined) out.f = draft.f;
    if (draft.ha !== undefined) out.ha = draft.ha;
  }
  return out;
}

function applyLiveCellFormat(td, item) {
  if (!td || !item) return;
  const st = effectiveExcelStyle(item);
  td.style.fontWeight = st.b ? '700' : '';
  td.style.fontStyle = st.i ? 'italic' : '';
  const lines = [st.u ? 'underline' : '', st.s ? 'line-through' : ''].filter(Boolean);
  td.style.textDecorationLine = lines.length ? lines.join(' ') : '';
  td.style.fontSize = st.sz ? `${st.sz}pt` : '';
  td.style.fontFamily = st.f ? fontFamily(st.f) : '';
  if (st.ha) {
    td.style.textAlign = (st.ha === 'center' || st.ha === 'centerContinuous') ? 'center'
      : st.ha === 'right' ? 'right'
      : (st.ha === 'justify' || st.ha === 'distributed') ? 'justify' : 'left';
  } else {
    td.style.textAlign = '';
  }
}

function cellDefaultAlign(item, displayText) {
  const st = effectiveExcelStyle(item);
  if (st && st.ha) return '';
  if (cellIsRawFormula(item)) return '';
  const t = item && item.look && item.look.t;
  if (t === 'b' || t === 'e') return 'is-center';
  if (t === 'n' || isNumericString(displayText)) return 'is-num';
  return '';
}

function renderCellContent(td, item, autoFilter) {
  const span = h('span', { class: 'de-cell-text' });
  const dirty = drafts.has(item.id);
  if (!dirty && item.look && item.look.r && item.look.r.length) {
    for (const run of item.look.r) {
      const s = run.s !== undefined ? excelStyleOf(run.s) : null;
      const part = h('span', { text: run.t });
      if (s) Object.assign(part.style, excelFontCss(s));
      span.append(part);
    }
  } else {
    span.textContent = cellDisplayText(item);
  }
  const children = [span];
  if (autoFilter) children.push(h('span', { class: 'de-af-btn', 'aria-hidden': 'true', text: '▾' }));
  td.replaceChildren(...children);
}

function refreshCellDisplay(td, item) {
  if (!td || !item) return;
  const val = valueOf(item.id);
  const disp = cellDisplayText(item);
  const rawFormula = cellIsRawFormula(item);
  const alignCls = cellDefaultAlign(item, disp);
  const hasAf = Boolean(td.dataset.af);
  renderCellContent(td, item, hasAf);
  td.title = cellTooltip(item, val);
  td.classList.toggle('is-formula', rawFormula);
  td.classList.toggle('is-num', alignCls === 'is-num');
  td.classList.toggle('is-center', alignCls === 'is-center');
}

// ------------------------------------------------------------------ Excel inline cell editing
function startCellEdit(cellId, initialChar) {
  if (!isExcel() || !isWritable() || !currentUnit) return;
  const item = itemById(cellId);
  if (!item || !item.editable) return;
  if (editingCellId && editingCellId !== cellId) commitActiveCellEdit(false);
  selectedId = cellId;
  editingCellId = cellId;
  cellPreEditVal = valueOf(cellId);
  const td = root.querySelector(`.de-cell[data-item-id="${CSS.escape(cellId)}"]`);
  if (!td) return;

  td.classList.add('is-editing');
  const input = h('input', {
    type: 'text',
    class: 'de-cell-editor',
    'aria-label': cellId,
  });
  input.value = initialChar !== undefined ? initialChar : cellPreEditVal;
  if (initialChar !== undefined) setDraft(cellId, input.value);

  input.addEventListener('input', () => {
    setDraft(cellId, input.value);
    if (formulaInputEl && document.activeElement !== formulaInputEl) {
      formulaInputEl.value = input.value;
    }
    updateCellAddrStyle(input.value);
  });

  input.addEventListener('keydown', (e) => {
    if (e.isComposing) return;
    if ((e.metaKey || e.ctrlKey) && e.key.toLowerCase() === 's') {
      e.preventDefault();
      e.stopPropagation();
      commitActiveCellEdit(false);
      saveEdits();
      return;
    }
    if (e.key === 'Enter') {
      e.preventDefault();
      e.stopPropagation();
      commitActiveCellEdit(false);
      moveGridSelection(cellId, 0, e.shiftKey ? -1 : 1);
      return;
    }
    if (e.key === 'Tab') {
      e.preventDefault();
      e.stopPropagation();
      commitActiveCellEdit(false);
      moveGridSelection(cellId, e.shiftKey ? -1 : 1, 0, true);
      return;
    }
    if (e.key === 'Escape') {
      e.preventDefault();
      e.stopPropagation();
      setDraft(cellId, cellPreEditVal);
      commitActiveCellEdit(true);
    }
  });

  input.addEventListener('blur', (e) => {
    if (editingCellId !== cellId) return;
    const keepFormulaFocus = e.relatedTarget === formulaInputEl;
    commitActiveCellEdit(false, !keepFormulaFocus);
  });

  td.replaceChildren(input);
  syncWorkspaceMarks();
  syncExcelFormulaBar();
  input.focus();
  if (initialChar === undefined) {
    input.setSelectionRange(input.value.length, input.value.length);
  }
}

function commitActiveCellEdit(refocusCell, allowBlur) {
  if (!editingCellId) return;
  const cellId = editingCellId;
  editingCellId = null;
  const td = root.querySelector(`.de-cell[data-item-id="${CSS.escape(cellId)}"]`);
  const item = itemById(cellId);
  if (td && item) {
    td.classList.remove('is-editing');
    refreshCellDisplay(td, item);
    if (refocusCell && !allowBlur) td.focus();
  }
  syncWorkspaceMarks();
  syncExcelFormulaBar();
}

// Per-render lookup from (rIdx, cIdx) -> anchor cell id, for stepping cleanly across merged cells.
let cellGridMap = null;

function moveGridSelection(fromId, dCol, dRow, wrapCols) {
  if (!currentUnit || !currentUnit.columns || !currentUnit.rows) return;
  const addr = parseCellAddr(fromId);
  if (!addr) return;
  const colLetters = colToLetters(addr.col);
  let ci = currentUnit.columns.indexOf(colLetters);
  let ri = currentUnit.rows.indexOf(addr.row);
  if (ci < 0 || ri < 0) return;

  const look = sheetLook();
  const colsMeta = (look && look.cols) || [];
  const rowsMeta = (look && look.rows) || [];
  const td = root.querySelector(`.de-cell[data-item-id="${CSS.escape(fromId)}"]`);
  // Jump past the full span when moving out of a merged cell.
  if (dCol > 0 && td && td.colSpan > 1) ci += td.colSpan - 1;
  if (dRow > 0 && td && td.rowSpan > 1) ri += td.rowSpan - 1;

  const maxC = currentUnit.columns.length;
  const maxR = currentUnit.rows.length;
  for (let steps = 0; steps < maxC * maxR; steps++) {
    ci += dCol;
    ri += dRow;
    if (wrapCols) {
      if (ci >= maxC) { ci = 0; ri++; }
      else if (ci < 0) { ci = maxC - 1; ri--; }
    }
    if (ci < 0 || ci >= maxC || ri < 0 || ri >= maxR) return;
    if (colsMeta[ci]?.h || rowsMeta[ri]?.hid) continue;
    const targetId = (cellGridMap && cellGridMap.get(`${ri}:${ci}`)) || `${currentUnit.columns[ci]}${currentUnit.rows[ri]}`;
    if (targetId === fromId) continue;
    focusItem(targetId);
    return;
  }
}

function cellTooltip(item, val) {
  if (!item) return '';
  if (!item.editable) return `${item.id}: ${T.lockedCell}`;
  const disp = cellDisplayText(item);
  if (val && val.startsWith('=') && disp && disp !== val) return `${item.id}: ${disp}  (${val})`;
  return val ? `${item.id}: ${val}` : item.id;
}

function updateCellAddrStyle(val) {
  const isF = String(val || '').startsWith('=');
  if (fxTagEl) fxTagEl.classList.toggle('is-formula', isF);
}

// ------------------------------------------------------------------ Excel Formula Bar & Sheet Tabs
function applyExcelFormat(kind, val) {
  if (!active || !isExcel() || !isWritable() || !selectedId) return false;
  const item = itemById(selectedId);
  if (!item || !item.editable) return false;
  const cur = effectiveExcelStyle(item);
  const next = { ...(cellStyleDrafts.get(item.id) || {}) };

  if (kind === 'bold') next.b = !cur.b;
  else if (kind === 'italic') next.i = !cur.i;
  else if (kind === 'underline') next.u = !cur.u;
  else if (kind === 'font') {
    const font = String(val || '').trim();
    if (!font) return false;
    next.f = font;
  } else if (kind === 'size') {
    const sz = Number(val);
    if (!Number.isFinite(sz) || sz < 5 || sz > 144) return false;
    next.sz = Math.round(sz * 2) / 2;
  } else if (kind === 'growStep' || kind === 'shrinkStep' || kind === 'grow1' || kind === 'shrink1') {
    const baseSz = Number(cur.sz) || 11;
    if (kind === 'growStep') next.sz = stepPresetSize(baseSz, 1);
    else if (kind === 'shrinkStep') next.sz = stepPresetSize(baseSz, -1);
    else if (kind === 'grow1') next.sz = Math.min(144, Math.round((baseSz + 1) * 2) / 2);
    else next.sz = Math.max(5, Math.round((baseSz - 1) * 2) / 2);
  } else if (kind === 'align') {
    if (!['left', 'center', 'right'].includes(val)) return false;
    next.ha = val;
  } else {
    return false;
  }

  P.embed?.changed?.();
  queuePartnerSave();
  cellStyleDrafts.set(item.id, next);
  const td = root.querySelector(`.de-cell[data-item-id="${CSS.escape(item.id)}"]`);
  if (td) {
    applyLiveCellFormat(td, item);
    if (editingCellId !== item.id) refreshCellDisplay(td, item);
  }
  renderToolbar();
  syncExcelFormulaBar();
  syncWorkspaceMarks();
  syncAiDraftHint();
  return true;
}

function syncExcelFormatBar() {
  if (!isExcel() || !excelFmtBarEl) return;
  const writable = isWritable();
  excelFmtBarEl.hidden = !writable;
  if (!writable) return;
  const item = selectedId ? itemById(selectedId) : null;
  const canFmt = Boolean(item && item.editable && !saving && !loadingUnit);
  const controls = [
    excelFontSelectEl, excelSizeSelectEl, excelGrowBtn, excelShrinkBtn,
    excelBoldBtn, excelItalicBtn, excelUnderlineBtn,
    excelAlignBtns.left, excelAlignBtns.center, excelAlignBtns.right,
  ];
  for (const el of controls) if (el) el.disabled = !canFmt;

  const st = canFmt ? effectiveExcelStyle(item) : {};
  excelBoldBtn.classList.toggle('is-active', Boolean(canFmt && st.b));
  excelBoldBtn.setAttribute('aria-pressed', canFmt && st.b ? 'true' : 'false');
  excelItalicBtn.classList.toggle('is-active', Boolean(canFmt && st.i));
  excelItalicBtn.setAttribute('aria-pressed', canFmt && st.i ? 'true' : 'false');
  excelUnderlineBtn.classList.toggle('is-active', Boolean(canFmt && st.u));
  excelUnderlineBtn.setAttribute('aria-pressed', canFmt && st.u ? 'true' : 'false');
  for (const dir of ['left', 'center', 'right']) {
    const on = Boolean(canFmt && st.ha === dir);
    excelAlignBtns[dir].classList.toggle('is-active', on);
    excelAlignBtns[dir].setAttribute('aria-pressed', on ? 'true' : 'false');
  }

  const curFont = canFmt ? primaryFontName(st.f) : '';
  const fontOpts = [];
  if (!curFont) fontOpts.push(h('option', { value: '', text: T.fmtDefaultFont }));
  else if (!WORD_FONTS.some((f) => f.value === curFont)) fontOpts.push(h('option', { value: curFont, text: curFont }));
  for (const f of WORD_FONTS) fontOpts.push(h('option', { value: f.value, text: P.lang === 'zh' ? f.zh : f.en }));
  excelFontSelectEl.replaceChildren(...fontOpts);
  excelFontSelectEl.value = curFont;

  const curSize = canFmt && st.sz ? Number(st.sz) : 0;
  const sizeOpts = [];
  if (!curSize) sizeOpts.push(h('option', { value: '', text: '—' }));
  const allSizes = curSize && !WORD_SIZES.includes(curSize)
    ? [...WORD_SIZES, curSize].sort((a, b) => a - b)
    : WORD_SIZES;
  for (const sz of allSizes) sizeOpts.push(h('option', { value: String(sz), text: formatSizeLabel(sz) }));
  excelSizeSelectEl.replaceChildren(...sizeOpts);
  excelSizeSelectEl.value = curSize ? String(curSize) : '';
}

function renderExcelBar() {
  if (!isExcel()) {
    excelBarEl.hidden = true;
    excelFmtBarEl.hidden = true;
    excelRangeSlotEl.hidden = true;
    excelFooterEl.hidden = true;
    return;
  }
  excelBarEl.hidden = false;
  excelFmtBarEl.hidden = !isWritable();
  excelFooterEl.hidden = false;

  const langKey = P.lang;
  if (excelBarEl.dataset.lang !== langKey || !formulaInputEl) {
    excelBarEl.dataset.lang = langKey;
    navButtons = {
      left: h('button', { type: 'button', class: 'de-btn de-icon', title: T.rangeNavLeft, 'aria-label': T.rangeNavLeft, onclick: () => shiftExcelRange(-1, 0) }, iconEl('left')),
      up: h('button', { type: 'button', class: 'de-btn de-icon', title: T.rangeNavUp, 'aria-label': T.rangeNavUp, onclick: () => shiftExcelRange(0, -1) }, iconEl('up')),
      down: h('button', { type: 'button', class: 'de-btn de-icon', title: T.rangeNavDown, 'aria-label': T.rangeNavDown, onclick: () => shiftExcelRange(0, 1) }, iconEl('down')),
      right: h('button', { type: 'button', class: 'de-btn de-icon', title: T.rangeNavRight, 'aria-label': T.rangeNavRight, onclick: () => shiftExcelRange(1, 0) }, iconEl('right')),
    };

    // Editable Excel Name Box: shows current cell address; type a cell or range + Enter to jump.
    cellAddrEl = h('input', {
      type: 'text',
      class: 'de-name-box',
      title: T.nameBoxTip,
      'aria-label': T.nameBoxTip,
      spellcheck: 'false',
    });
    rangeInputEl = cellAddrEl;
    cellAddrEl.addEventListener('focus', () => cellAddrEl.select());
    cellAddrEl.addEventListener('keydown', async (e) => {
      if (e.isComposing) return;
      if (e.key === 'Escape') {
        e.preventDefault();
        cellAddrEl.value = selectedId || '';
        cellAddrEl.blur();
        return;
      }
      if (e.key === 'Enter') {
        e.preventDefault();
        e.stopPropagation();
        const parsed = parseRangeInput(cellAddrEl.value);
        if (!parsed) {
          status(T.rangeInvalid, true);
          cellAddrEl.select();
          return;
        }
        status('');
        if (parsed.inView && parsed.focusId) {
          focusItem(parsed.focusId);
        } else {
          await navigateUnit(currentUnitId, parsed.range, { remember: false, focusId: parsed.focusId });
        }
      }
    });
    cellAddrEl.addEventListener('blur', () => {
      cellAddrEl.value = selectedId || '';
    });

    fxTagEl = h('span', { class: 'de-fx-tag', 'aria-hidden': 'true', text: 'fx' });
    formulaInputEl = h('input', {
      type: 'text',
      class: 'de-formula-input',
      placeholder: T.formulaPlaceholder,
      'aria-label': T.formulaPlaceholder,
    });
    lockTagEl = h('span', { class: 'de-lock-tag', hidden: true }, iconEl('lock'), h('span', { text: T.locked }));

    formulaInputEl.addEventListener('focus', () => {
      if (editingCellId) commitActiveCellEdit(false, true);
      if (selectedId) cellPreEditVal = valueOf(selectedId);
    });
    formulaInputEl.addEventListener('input', () => {
      if (!selectedId || !isWritable()) return;
      const item = itemById(selectedId);
      if (!item || !item.editable) return;
      const val = formulaInputEl.value;
      setDraft(selectedId, val);
      const td = root.querySelector(`.de-cell[data-item-id="${CSS.escape(selectedId)}"]`);
      if (td && editingCellId !== selectedId) refreshCellDisplay(td, item);
      updateCellAddrStyle(val);
    });
    formulaInputEl.addEventListener('keydown', (e) => {
      if (e.isComposing) return;
      if ((e.metaKey || e.ctrlKey) && e.key.toLowerCase() === 's') {
        e.preventDefault();
        e.stopPropagation();
        saveEdits();
        return;
      }
      if (e.key === 'Enter' && selectedId) {
        e.preventDefault();
        e.stopPropagation();
        moveGridSelection(selectedId, 0, e.shiftKey ? -1 : 1);
        return;
      }
      if (e.key === 'Escape' && selectedId) {
        e.preventDefault();
        e.stopPropagation();
        setDraft(selectedId, cellPreEditVal);
        const item = itemById(selectedId);
        const td = root.querySelector(`.de-cell[data-item-id="${CSS.escape(selectedId)}"]`);
        if (td && item) refreshCellDisplay(td, item);
        formulaInputEl.value = cellPreEditVal;
        focusItem(selectedId);
      }
    });

    rangeMetaEl = h('span', { class: 'de-range-meta' });
    rangeBarEl = h('div', { class: 'de-range-bar', hidden: true },
      h('div', { class: 'de-nav-group' }, navButtons.left, navButtons.up, navButtons.down, navButtons.right),
      rangeMetaEl,
    );

    excelFontSelectEl = h('select', {
      class: 'de-fmt-select de-fmt-font',
      'aria-label': T.fmtFont,
      title: T.fmtFont,
      onchange: () => { if (excelFontSelectEl.value) applyExcelFormat('font', excelFontSelectEl.value); },
    });
    excelSizeSelectEl = h('select', {
      class: 'de-fmt-select de-fmt-size',
      'aria-label': T.fmtSize,
      title: T.fmtSize,
      onchange: () => { if (excelSizeSelectEl.value) applyExcelFormat('size', Number(excelSizeSelectEl.value)); },
    });
    const mkExcelBtn = (cls, content, kind, val, title) => h('button', {
      type: 'button',
      class: `de-fmt-btn ${cls}`,
      title,
      'aria-label': title,
      onmousedown: (e) => e.preventDefault(),
      onclick: () => applyExcelFormat(kind, val),
    }, typeof content === 'string' ? content : content);
    excelGrowBtn = mkExcelBtn('de-fmt-sz', 'A+', 'growStep', null, `${T.fmtGrow} (${MOD_KEY}⇧> / ${MOD_KEY}])`);
    excelShrinkBtn = mkExcelBtn('de-fmt-sz', 'A-', 'shrinkStep', null, `${T.fmtShrink} (${MOD_KEY}⇧< / ${MOD_KEY}[)`);
    excelBoldBtn = mkExcelBtn('de-fmt-b', 'B', 'bold', null, `${T.fmtBold} (${MOD_KEY}B)`);
    excelItalicBtn = mkExcelBtn('de-fmt-i', 'I', 'italic', null, `${T.fmtItalic} (${MOD_KEY}I)`);
    excelUnderlineBtn = mkExcelBtn('de-fmt-u', 'U', 'underline', null, `${T.fmtUnderline} (${MOD_KEY}U)`);
    excelAlignBtns = {
      left: mkExcelBtn('', iconEl('alignLeft'), 'align', 'left', T.fmtAlignLeft),
      center: mkExcelBtn('', iconEl('alignCenter'), 'align', 'center', T.fmtAlignCenter),
      right: mkExcelBtn('', iconEl('alignRight'), 'align', 'right', T.fmtAlignRight),
    };
    excelFmtBarEl.replaceChildren(
      excelFontSelectEl,
      excelSizeSelectEl,
      excelGrowBtn,
      excelShrinkBtn,
      h('span', { class: 'de-fmt-sep', 'aria-hidden': 'true' }),
      excelBoldBtn,
      excelItalicBtn,
      excelUnderlineBtn,
      h('span', { class: 'de-fmt-sep', 'aria-hidden': 'true' }),
      excelAlignBtns.left,
      excelAlignBtns.center,
      excelAlignBtns.right,
    );

    excelBarEl.replaceChildren(
      h('div', { class: 'de-formula-row' }, cellAddrEl, fxTagEl, formulaInputEl, lockTagEl),
    );
    excelRangeSlotEl.replaceChildren(rangeBarEl);
  }

  syncExcelFormulaBar();
  syncOverflowFades();
}

function syncExcelFormulaBar() {
  if (!isExcel() || !formulaInputEl) return;
  syncExcelFormatBar();
  const curRange = (currentUnit && currentUnit.range) || currentRange || DEFAULT_RANGE;
  const { start, end } = parseExactRange(curRange);
  const used = sheetLook()?.used;
  const overflows = Boolean(
    start.col > 1 || start.row > 1
    || (used && (used.cols > end.col || used.rows > end.row)),
  );
  if (rangeBarEl) {
    excelRangeSlotEl.hidden = !overflows;
    rangeBarEl.hidden = !overflows;
    if (overflows && rangeMetaEl) {
      const full = used
        ? T.sheetExtent(curRange, Math.max(used.cols, end.col), Math.max(used.rows, end.row))
        : curRange;
      rangeMetaEl.textContent = curRange;
      rangeMetaEl.title = full;
    }
  }
  navButtons.left.disabled = loadingUnit || start.col <= 1;
  navButtons.right.disabled = loadingUnit || end.col >= MAX_EXCEL_COL;
  navButtons.up.disabled = loadingUnit || start.row <= 1;
  navButtons.down.disabled = loadingUnit || end.row >= MAX_EXCEL_ROW;

  const item = selectedId ? itemById(selectedId) : null;
  const val = item ? valueOf(item.id) : '';
  if (document.activeElement !== cellAddrEl) {
    cellAddrEl.value = item ? item.id : '';
  }
  updateCellAddrStyle(val);
  const canEdit = Boolean(item && item.editable && isWritable());
  formulaInputEl.disabled = !canEdit;
  if (document.activeElement !== formulaInputEl) {
    formulaInputEl.value = val;
  }
  lockTagEl.hidden = !(item && !item.editable);
  lockTagEl.title = item && !item.editable ? T.lockedCell : '';
}

function renderExcelSheetTabs() {
  const units = (docState && docState.units) || [];
  if (!isExcel()) {
    excelFooterEl.hidden = true;
    sheetTabsEl.hidden = true;
    return;
  }
  excelFooterEl.hidden = false;
  if (!units.length) {
    sheetTabsEl.hidden = true;
    sheetTabsEl.replaceChildren();
    return;
  }
  sheetTabsEl.hidden = false;
  sheetTabsEl.replaceChildren(
    ...units.map((u) => h('button', {
      type: 'button',
      class: `de-sheet-tab${u.id === currentUnitId ? ' is-active' : ''}`,
      title: u.label,
      text: u.label,
      onclick: () => navigateUnit(u.id, sheetRanges.get(u.id), { remember: true }),
    })),
  );
  syncOverflowFades();
}

// ------------------------------------------------------------------ Excel Spreadsheet Grid
function renderExcelWorkspace() {
  const rows = currentUnit.rows || [];
  const cols = currentUnit.columns || [];
  if (!rows.length || !cols.length) {
    workspaceEl.replaceChildren(h('div', { class: 'de-empty-state', text: T.emptySheet }));
    return;
  }
  const look = sheetLook() || {};
  const colsMeta = look.cols || [];
  const rowsMeta = look.rows || [];
  const byId = new Map((currentUnit.items || []).map((it) => [it.id, it]));
  const proposed = proposedItemIds();

  // Visible columns and rows (skipping Excel hidden columns/rows).
  const visCols = [];
  for (let c = 0; c < cols.length; c++) {
    if (!colsMeta[c]?.h) visCols.push(c);
  }
  const visRows = [];
  for (let r = 0; r < rows.length; r++) {
    if (!rowsMeta[r]?.hid) visRows.push(r);
  }

  // Merge maps: anchor -> { colSpan, rowSpan }, covered -> anchorId.
  const mergeSpan = new Map();
  const covered = new Map();
  const startCoord = parseExactRange(currentUnit.range).start;
  for (const m of look.merges || []) {
    const mVisRows = visRows.filter((r) => r >= m.r1 && r <= m.r2);
    const mVisCols = visCols.filter((c) => c >= m.c1 && c <= m.c2);
    if (!mVisRows.length || !mVisCols.length) continue;
    const ar = mVisRows[0];
    const ac = mVisCols[0];
    const anchorId = `${cols[ac]}${rows[ar]}`;
    mergeSpan.set(`${ar}:${ac}`, { colSpan: mVisCols.length, rowSpan: mVisRows.length });
    for (const r of mVisRows) {
      for (const c of mVisCols) {
        if (r === ar && c === ac) continue;
        covered.set(`${r}:${c}`, anchorId);
      }
    }
  }
  cellGridMap = new Map();
  for (const r of visRows) {
    for (const c of visCols) {
      const k = `${r}:${c}`;
      cellGridMap.set(k, covered.get(k) || `${cols[c]}${rows[r]}`);
    }
  }

  // Frozen panes: only apply when the sheet starts at row 1 (for freeze.r) / col 1 (for freeze.c).
  const freezeR = look.freeze && startCoord.row === 1 ? Math.min(look.freeze.r || 0, rows.length) : 0;
  const freezeC = look.freeze && startCoord.col === 1 ? Math.min(look.freeze.c || 0, cols.length) : 0;
  const colWidthOf = (c) => (colsMeta[c] && colsMeta[c].w) || 72;
  const rowHeightOf = (r) => (rowsMeta[r] && rowsMeta[r].h) || 22;

  const ROW_HDR_W = 40;
  const COL_HDR_H = 24;
  const frozenLeft = new Map();
  let accLeft = ROW_HDR_W;
  let lastFrozenC = -1;
  for (const c of visCols) {
    if (c < freezeC) {
      frozenLeft.set(c, accLeft);
      accLeft += colWidthOf(c);
      lastFrozenC = c;
    }
  }
  const frozenTop = new Map();
  let accTop = COL_HDR_H;
  let lastFrozenR = -1;
  for (const r of visRows) {
    if (r < freezeR) {
      frozenTop.set(r, accTop);
      accTop += rowHeightOf(r);
      lastFrozenR = r;
    }
  }

  // AutoFilter header row bounds.
  const af = look.autoFilter ? parseExactRange(look.autoFilter) : null;

  // Colgroup for exact column widths.
  const colgroup = h('colgroup', {},
    h('col', { style: `width:${ROW_HDR_W}px` }),
    ...visCols.map((c) => h('col', { style: `width:${colWidthOf(c)}px` })),
  );

  // Column headers (A, B, C...).
  const headRow = h('tr', {}, h('th', { class: 'de-corner', text: '' }));
  for (const c of visCols) {
    const col = cols[c];
    const th = h('th', {
      class: `${frozenLeft.has(c) ? 'is-frozen-col' : ''}${c === lastFrozenC ? ' is-freeze-right' : ''}`.trim() || undefined,
      'data-col-hdr': col,
      text: col,
    });
    if (frozenLeft.has(c)) th.style.left = `${frozenLeft.get(c)}px`;
    headRow.append(th);
  }

  const tbody = h('tbody');
  for (const r of visRows) {
    const rNum = rows[r];
    const rH = rowHeightOf(r);
    const isFRow = frozenTop.has(r);
    const tr = h('tr', {});
    tr.style.height = `${rH}px`;
    const rowHdr = h('th', {
      class: `de-row-hdr${isFRow ? ' is-frozen-row' : ''}${r === lastFrozenR ? ' is-freeze-bottom' : ''}`,
      'data-row-hdr': String(rNum),
      text: String(rNum),
    });
    if (isFRow) rowHdr.style.top = `${frozenTop.get(r)}px`;
    tr.append(rowHdr);

    for (const c of visCols) {
      const k = `${r}:${c}`;
      if (covered.has(k)) continue;
      const col = cols[c];
      const id = `${col}${rNum}`;
      const item = byId.get(id) || { id, value: '', editable: false };
      const val = valueOf(id);
      const disp = cellDisplayText(item);
      const rawFormula = cellIsRawFormula(item);
      const alignCls = cellDefaultAlign(item, disp);
      const span = mergeSpan.get(k);
      const isFCol = frozenLeft.has(c);
      const isAf = Boolean(af && rNum === af.start.row && (startCoord.col + c) >= af.start.col && (startCoord.col + c) <= af.end.col);

      const classes = [
        'de-cell',
        item.editable ? '' : 'is-locked',
        selectedId === id ? 'is-selected' : '',
        isItemDirty(id) ? 'is-dirty' : '',
        proposed.has(id) ? 'is-proposed' : '',
        rawFormula ? 'is-formula' : '',
        alignCls,
        isFRow ? 'is-frozen-row' : '',
        isFCol ? 'is-frozen-col' : '',
        r === lastFrozenR ? 'is-freeze-bottom' : '',
        c === lastFrozenC ? 'is-freeze-right' : '',
      ].filter(Boolean).join(' ');

      const td = h('td', {
        class: classes,
        'data-item-id': id,
        'data-col': col,
        'data-row': String(rNum),
        ...(isAf ? { 'data-af': '1' } : {}),
        ...(span && span.colSpan > 1 ? { colspan: String(span.colSpan) } : {}),
        ...(span && span.rowSpan > 1 ? { rowspan: String(span.rowSpan) } : {}),
        tabindex: selectedId === id ? '0' : '-1',
        title: cellTooltip(item, val),
      });

      const style = item.look ? excelStyleOf(item.look.s) : null;
      applyCellStyle(td, style, item.look);
      if (cellStyleDrafts.has(id)) applyLiveCellFormat(td, item);
      if (isFRow) td.style.top = `${frozenTop.get(r)}px`;
      if (isFCol) td.style.left = `${frozenLeft.get(c)}px`;
      renderCellContent(td, item, isAf);

      td.addEventListener('mousedown', () => {
        if (editingCellId === id) return;
        selectItem(id);
      });
      td.addEventListener('dblclick', () => {
        if (item.editable && isWritable()) startCellEdit(id);
      });
      td.addEventListener('keydown', (e) => {
        if (editingCellId === id || e.isComposing) return;
        if ((e.metaKey || e.ctrlKey) && e.key.toLowerCase() === 's') {
          e.preventDefault();
          e.stopPropagation();
          saveEdits();
          return;
        }
        if (e.key === 'ArrowUp') { e.preventDefault(); e.stopPropagation(); moveGridSelection(id, 0, -1); return; }
        if (e.key === 'ArrowDown') { e.preventDefault(); e.stopPropagation(); moveGridSelection(id, 0, 1); return; }
        if (e.key === 'ArrowLeft') { e.preventDefault(); e.stopPropagation(); moveGridSelection(id, -1, 0); return; }
        if (e.key === 'ArrowRight') { e.preventDefault(); e.stopPropagation(); moveGridSelection(id, 1, 0); return; }
        if (e.key === 'Tab') { e.preventDefault(); e.stopPropagation(); moveGridSelection(id, e.shiftKey ? -1 : 1, 0, true); return; }
        if (e.key === 'Enter' || e.key === 'F2') {
          e.preventDefault();
          e.stopPropagation();
          if (item.editable && isWritable()) startCellEdit(id);
          return;
        }
        if ((e.key === 'Backspace' || e.key === 'Delete') && item.editable && isWritable()) {
          e.preventDefault();
          e.stopPropagation();
          setDraft(id, '');
          refreshCellDisplay(td, item);
          syncExcelFormulaBar();
          return;
        }
        if (!e.ctrlKey && !e.metaKey && !e.altKey && e.key.length === 1 && item.editable && isWritable()) {
          e.preventDefault();
          e.stopPropagation();
          startCellEdit(id, e.key);
        }
      });

      tr.append(td);
    }
    tbody.append(tr);
  }

  const table = h('table', {
    class: `de-grid${look.gridLines === false ? ' no-gridlines' : ''}`,
    role: 'grid',
  }, colgroup, h('thead', {}, headRow), tbody);
  if (look.font) {
    if (look.font.f) table.style.fontFamily = fontFamily(look.font.f);
    if (look.font.sz) table.style.fontSize = `${look.font.sz}pt`;
  }
  workspaceEl.replaceChildren(h('div', { class: 'de-sheet-wrap' }, table));
}
