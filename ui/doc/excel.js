// Excel: cell addresses and ranges, editing a cell in place, the range and formula bar, and the grid.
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
  if (!cleaned) return { range: DEFAULT_RANGE, focusId: null };
  const parts = cleaned.split(':');
  if (parts.length > 2) return null;
  const start = parseCellAddr(parts[0]);
  if (!start) return null;
  if (parts.length === 1) {
    // Single cell address: open a comfortable 10x20 window anchored at that cell and focus it.
    const endCol = Math.min(MAX_EXCEL_COL, start.col + 9);
    const endRow = Math.min(MAX_EXCEL_ROW, start.row + 19);
    return { range: formatRange(start.col, start.row, endCol, endRow), focusId: parts[0] };
  }
  const end = parseCellAddr(parts[1]);
  if (!end || end.col < start.col || end.row < start.row) return null;
  if (end.col - start.col + 1 > MAX_COLS || end.row - start.row + 1 > MAX_ROWS) return null;
  return { range: `${parts[0]}:${parts[1]}`, focusId: null };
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
  if (td) {
    td.classList.remove('is-editing');
    const val = valueOf(cellId);
    td.replaceChildren(h('span', { class: 'de-cell-text', text: val }));
    td.title = cellTooltip(itemById(cellId), val);
    td.classList.toggle('is-formula', val.startsWith('='));
    td.classList.toggle('is-num', isNumericString(val));
    if (refocusCell && !allowBlur) td.focus();
  }
  syncWorkspaceMarks();
  syncExcelFormulaBar();
}

function moveGridSelection(fromId, dCol, dRow, wrapCols) {
  if (!currentUnit || !currentUnit.columns || !currentUnit.rows) return;
  const addr = parseCellAddr(fromId);
  if (!addr) return;
  const colLetters = colToLetters(addr.col);
  let ci = currentUnit.columns.indexOf(colLetters);
  let ri = currentUnit.rows.indexOf(addr.row);
  if (ci < 0 || ri < 0) return;

  ci += dCol;
  ri += dRow;
  if (wrapCols) {
    if (ci >= currentUnit.columns.length) { ci = 0; ri++; }
    else if (ci < 0) { ci = currentUnit.columns.length - 1; ri--; }
  }
  ci = Math.max(0, Math.min(currentUnit.columns.length - 1, ci));
  ri = Math.max(0, Math.min(currentUnit.rows.length - 1, ri));
  const nextId = `${currentUnit.columns[ci]}${currentUnit.rows[ri]}`;
  focusItem(nextId);
}

function cellTooltip(item, val) {
  if (!item) return '';
  if (!item.editable) return `${item.id}: ${T.lockedCell}`;
  return val ? `${item.id}: ${val}` : item.id;
}

function updateCellAddrStyle(val) {
  if (cellAddrEl) cellAddrEl.classList.toggle('is-formula', String(val || '').startsWith('='));
}

function renderExcelBar() {
  if (!isExcel()) {
    excelBarEl.hidden = true;
    return;
  }
  excelBarEl.hidden = false;

  // Build Excel bar once (or rebuild on locale change), then sync values in-place.
  const langKey = P.lang;
  if (excelBarEl.dataset.lang !== langKey || !rangeInputEl) {
    excelBarEl.dataset.lang = langKey;
    navButtons = {
      left: h('button', { type: 'button', class: 'de-btn de-icon', title: T.rangeNavLeft, 'aria-label': T.rangeNavLeft, onclick: () => shiftExcelRange(-1, 0) }, iconEl('left')),
      up: h('button', { type: 'button', class: 'de-btn de-icon', title: T.rangeNavUp, 'aria-label': T.rangeNavUp, onclick: () => shiftExcelRange(0, -1) }, iconEl('up')),
      down: h('button', { type: 'button', class: 'de-btn de-icon', title: T.rangeNavDown, 'aria-label': T.rangeNavDown, onclick: () => shiftExcelRange(0, 1) }, iconEl('down')),
      right: h('button', { type: 'button', class: 'de-btn de-icon', title: T.rangeNavRight, 'aria-label': T.rangeNavRight, onclick: () => shiftExcelRange(1, 0) }, iconEl('right')),
    };
    rangeInputEl = h('input', {
      type: 'text',
      class: 'de-range-input',
      placeholder: T.rangePlaceholder,
      'aria-label': T.rangePlaceholder,
    });
    const goBtn = h('button', { type: 'submit', class: 'de-btn', text: T.rangeGo });
    const rangeForm = h('form', {
      class: 'de-range-form',
      onsubmit: async (e) => {
        e.preventDefault();
        const parsed = parseRangeInput(rangeInputEl.value);
        if (!parsed) {
          status(T.rangeInvalid, true);
          rangeInputEl.focus();
          rangeInputEl.select();
          return;
        }
        status('');
        await navigateUnit(currentUnitId, parsed.range, { remember: false, focusId: parsed.focusId });
      },
    }, rangeInputEl, goBtn);

    cellAddrEl = h('span', { class: 'de-cell-addr', text: '—' });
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
      if (td && editingCellId !== selectedId) {
        const span = td.querySelector('.de-cell-text');
        if (span) span.textContent = val;
        td.title = cellTooltip(item, val);
        td.classList.toggle('is-formula', val.startsWith('='));
        td.classList.toggle('is-num', isNumericString(val));
      }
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
        const td = root.querySelector(`.de-cell[data-item-id="${CSS.escape(selectedId)}"]`);
        if (td) {
          const span = td.querySelector('.de-cell-text');
          if (span) span.textContent = cellPreEditVal;
          td.classList.toggle('is-formula', cellPreEditVal.startsWith('='));
          td.classList.toggle('is-num', isNumericString(cellPreEditVal));
        }
        formulaInputEl.value = cellPreEditVal;
        focusItem(selectedId);
      }
    });

    excelBarEl.replaceChildren(
      h('div', { class: 'de-range-row' },
        h('div', { class: 'de-nav-group' }, navButtons.left, navButtons.up, navButtons.down, navButtons.right),
        rangeForm,
      ),
      h('div', { class: 'de-formula-row' }, cellAddrEl, formulaInputEl, lockTagEl),
    );
  }

  syncExcelFormulaBar();
}

function syncExcelFormulaBar() {
  if (!isExcel() || !rangeInputEl) return;
  if (document.activeElement !== rangeInputEl) {
    rangeInputEl.value = (currentUnit && currentUnit.range) || currentRange || DEFAULT_RANGE;
  }
  const { start, end } = parseExactRange((currentUnit && currentUnit.range) || currentRange);
  navButtons.left.disabled = loadingUnit || start.col <= 1;
  navButtons.right.disabled = loadingUnit || end.col >= MAX_EXCEL_COL;
  navButtons.up.disabled = loadingUnit || start.row <= 1;
  navButtons.down.disabled = loadingUnit || end.row >= MAX_EXCEL_ROW;

  const item = selectedId ? itemById(selectedId) : null;
  const val = item ? valueOf(item.id) : '';
  cellAddrEl.textContent = item ? item.id : '—';
  updateCellAddrStyle(val);
  const canEdit = Boolean(item && item.editable && isWritable());
  formulaInputEl.disabled = !canEdit;
  if (document.activeElement !== formulaInputEl) {
    formulaInputEl.value = val;
  }
  lockTagEl.hidden = !(item && !item.editable);
  lockTagEl.title = item && !item.editable ? T.lockedCell : '';
}

function renderExcelWorkspace() {
  const rows = currentUnit.rows || [];
  const cols = currentUnit.columns || [];
  if (!rows.length || !cols.length) {
    workspaceEl.replaceChildren(h('div', { class: 'de-empty-state', text: T.emptySheet }));
    return;
  }
  const byId = new Map((currentUnit.items || []).map((it) => [it.id, it]));
  const proposed = proposedItemIds();

  const headRow = h('tr', {}, h('th', { class: 'de-corner', text: '' }));
  for (const col of cols) {
    headRow.append(h('th', { 'data-col-hdr': col, text: col }));
  }

  const tbody = h('tbody');
  for (const rNum of rows) {
    const tr = h('tr', {}, h('th', { class: 'de-row-hdr', 'data-row-hdr': String(rNum), text: String(rNum) }));
    for (const col of cols) {
      const id = `${col}${rNum}`;
      const item = byId.get(id) || { id, value: '', editable: false };
      const val = valueOf(id);
      const td = h('td', {
        class: `de-cell${item.editable ? '' : ' is-locked'}${selectedId === id ? ' is-selected' : ''}${drafts.has(id) ? ' is-dirty' : ''}${proposed.has(id) ? ' is-proposed' : ''}${val.startsWith('=') ? ' is-formula' : ''}${isNumericString(val) ? ' is-num' : ''}`,
        'data-item-id': id,
        'data-col': col,
        'data-row': String(rNum),
        tabindex: selectedId === id ? '0' : '-1',
        title: cellTooltip(item, val),
      }, h('span', { class: 'de-cell-text', text: val }));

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
          const span = td.querySelector('.de-cell-text');
          if (span) span.textContent = '';
          td.title = cellTooltip(item, '');
          td.classList.remove('is-formula', 'is-num');
          syncExcelFormulaBar();
          return;
        }
        // Printable character starts editing directly (like native spreadsheets).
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

  const table = h('table', { class: 'de-grid', role: 'grid' }, h('thead', {}, headRow), tbody);
  workspaceEl.replaceChildren(h('div', { class: 'de-sheet-wrap' }, table));
}
