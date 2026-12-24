// Moving between sections and ranges, focus, and drawing the toolbar, banners and workspace.
// Part of the Word and Excel editor: scripts/build.cjs joins ui/doc/*.js into one function, so
// these files share their variables.

// ------------------------------------------------------------------ Navigation (units & Excel ranges)
async function navigateUnit(unitId, range, opts) {
  if (!active || !docState) return false;
  const options = opts || {};
  const sameUnit = unitId === currentUnitId;
  const sameRange = !isExcel() || !range || range.toUpperCase() === String(currentRange || '').toUpperCase();
  if (sameUnit && sameRange && !options.force) return true;
  if (!await confirmDiscardDrafts()) {
    P.renderChrome();
    return false;
  }
  return await loadUnit(unitId, range, { remember: options.remember !== false, focusId: options.focusId });
}

async function shiftExcelRange(dCol, dRow) {
  if (!isExcel() || !currentUnit) return;
  const { start, end } = parseExactRange(currentUnit.range);
  const cols = end.col - start.col + 1;
  const rows = end.row - start.row + 1;
  let nextStartCol = start.col + dCol * cols;
  let nextStartRow = start.row + dRow * rows;
  nextStartCol = Math.max(1, Math.min(MAX_EXCEL_COL - cols + 1, nextStartCol));
  nextStartRow = Math.max(1, Math.min(MAX_EXCEL_ROW - rows + 1, nextStartRow));
  const nextRange = formatRange(nextStartCol, nextStartRow, nextStartCol + cols - 1, nextStartRow + rows - 1);
  if (nextRange === currentUnit.range) return;
  await navigateUnit(currentUnit.id, nextRange, { remember: false });
}

// ------------------------------------------------------------------ Focus & Selection helpers
function selectItem(id, opts) {
  const options = opts || {};
  if (editingCellId && editingCellId !== id) commitActiveCellEdit(false);
  selectedId = id;
  syncWorkspaceMarks();
  syncWordFormatBar();
  syncExcelFormulaBar();
  syncAiScope();
  if (options.scroll) {
    const target = root.querySelector(`[data-item-id="${CSS.escape(id)}"]`);
    if (target) target.scrollIntoView({ block: 'nearest', inline: 'nearest' });
  }
}

function focusItem(id, atStart) {
  selectItem(id, { scroll: true });
  if (isWord()) {
    const host = root.querySelector(`.de-pw[data-item-id="${CSS.escape(id)}"] .de-t[contenteditable]`);
    if (host) placeCaret(host, !atStart);
  } else if (isExcel()) {
    const cell = root.querySelector(`.de-cell[data-item-id="${CSS.escape(id)}"]`);
    if (cell) cell.focus();
  }
}

/** Move to the next (or previous) editable paragraph; false when there is none. */
function stepWordFocus(fromId, delta) {
  if (!currentUnit) return false;
  const editableItems = currentUnit.items.filter((it) => it.editable);
  const idx = editableItems.findIndex((it) => it.id === fromId);
  const next = editableItems[idx + delta];
  if (next) focusItem(next.id, delta > 0);
  return Boolean(next);
}

// ------------------------------------------------------------------ Rendering
function renderAll(opts) {
  if (!active) return;
  const options = opts || {};
  syncLang();
  const word = isWord();
  const excel = isExcel();
  root.classList.toggle('de-word', word);
  root.classList.toggle('de-excel', excel);
  root.classList.toggle('de-readonly', !isWritable());
  document.body.classList.toggle('doc-word', word);
  document.body.classList.toggle('doc-excel', excel);
  P.renderChrome();
  renderToolbar();
  renderWordFormatBar();
  renderExcelBar();
  renderExcelSheetTabs();
  renderBanners();
  if (options.rebuildWorkspace) renderWorkspace();
  else syncWorkspaceMarks();
  syncWordFormatBar();
  renderAiDock();
}

function renderToolbar() {
  if (!active) return;
  const word = isWord();
  const dirtyCount = dirtyItemCount();
  const writable = isWritable();

  if (docBarMetaEl) {
    if (word) {
      const label = paperLabel();
      docBarMetaEl.hidden = false;
      docBarMetaEl.replaceChildren(h('span', {
        class: 'de-unit-title',
        text: label,
        title: docState && docState.editing ? `${label} · ${T.editedCopyTip(docState.editing)}` : label,
      }));
    } else {
      docBarMetaEl.hidden = true;
      docBarMetaEl.replaceChildren();
    }
  }

  toolbarEl.hidden = !writable && dirtyCount === 0;
  toolbarEl.classList.toggle('has-drafts', dirtyCount > 0);
  const actions = [];
  if (dirtyCount > 0) {
    actions.push(
      h('span', { class: 'de-dirty-pill', title: T.unsaved(dirtyCount) },
        h('span', { class: 'de-dirty-num', text: String(dirtyCount) }),
        h('span', { class: 'de-dirty-txt', text: T.unsaved(dirtyCount) }),
      ),
      h('button', {
        type: 'button',
        class: 'de-btn de-ghost',
        disabled: saving,
        text: T.revert,
        onclick: revertAllDrafts,
      }),
    );
  }
  if (writable) {
    actions.push(h('button', {
      type: 'button',
      class: `de-btn de-primary${dirtyCount > 0 ? ' has-drafts' : ''}`,
      disabled: saving || loadingUnit || dirtyCount === 0,
      title: `${T.save} (${SAVE_SHORTCUT})`,
      onclick: () => saveEdits({ announceNoop: true }),
    }, iconEl('save'), saving ? T.saving : T.save));
  }
  toolbarActionsEl.replaceChildren(...actions);
  syncOverflowFades();
}

function paperLabel() {
  if (!pageCount || !pageParts.length) return T.wholeDoc;
  let papers = new Set(pageParts.map((part) => paperName(part.page)));
  // Pages of one size, some of them turned.
  if (papers.size > 1) papers = new Set(pageParts.map(({ page }) => paperName({ w: Math.min(page.w, page.h), h: Math.max(page.w, page.h) })));
  return T.pagesOn(papers.size === 1 ? [...papers][0] : T.mixedPaper, pageCount);
}

function renderBanners() {
  const nodes = [];
  if (loadError) {
    nodes.push(h('div', { class: 'de-banner de-banner-error' },
      h('span', { class: 'de-banner-msg', text: loadError }),
      h('div', { class: 'de-banner-actions' },
        h('button', { type: 'button', class: 'de-btn', text: P.t.refresh, onclick: () => reload() }),
      ),
    ));
  }
  if (externalChanged) {
    nodes.push(h('div', { class: 'de-banner' },
      h('span', { class: 'de-banner-msg', text: T.externalDirty }),
      h('div', { class: 'de-banner-actions' },
        h('button', {
          type: 'button',
          class: 'de-btn de-ghost',
          text: T.keepEditing,
          onclick: () => { externalChanged = false; renderBanners(); },
        }),
        h('button', {
          type: 'button',
          class: 'de-btn de-primary',
          text: T.reloadLatest,
          onclick: async () => {
            if (!await confirmDiscardDrafts({ allowSave: false })) return;
            await loadState().catch(() => {});
            await loadUnit(currentUnitId, isExcel() ? currentRange : undefined, { remember: false });
            status(T.changedOutside);
          },
        }),
      ),
    ));
  }
  const others = (docState && docState.requests ? docState.requests : []).filter((r) => !requestMatchesCurrent(r));
  if (others.length) {
    for (const r of others.slice(0, 3)) {
      const where = scopeText(r.unitId, r.range);
      nodes.push(h('div', { class: 'de-banner de-banner-info' },
        h('span', { class: 'de-banner-msg', text: r.proposal ? T.otherProposal(where) : T.otherWaiting(where) }),
        h('div', { class: 'de-banner-actions' },
          r.conflict ? h('span', { class: 'de-pill bad', text: T.badgeConflict }) : null,
          h('button', { type: 'button', class: 'de-btn', text: T.view, onclick: () => jumpToRequest(r) }),
        ),
      ));
    }
  }
  bannersEl.replaceChildren(...nodes);
}

function renderWorkspaceLoading() {
  clearPages();
  workspaceEl.replaceChildren(
    h('div', { class: 'de-loading', 'aria-busy': 'true' },
      h('div', { class: 'de-skel' }),
      h('div', { class: 'de-skel' }),
      h('div', { class: 'de-skel' }),
    ),
  );
}

function renderWorkspace() {
  if (!currentUnit) {
    clearPages();
    workspaceEl.replaceChildren();
    return;
  }
  if (currentUnit.kind === 'word') renderWordWorkspace();
  else renderExcelWorkspace();
  syncWorkspaceMarks();
}

/** Lightweight class & badge sync without destroying active inputs or scroll positions. */
function syncWorkspaceMarks() {
  if (!active || !currentUnit) return;
  const proposed = proposedItemIds();

  if (isWord()) {
    for (const row of workspaceEl.querySelectorAll('.de-pw')) {
      const id = row.dataset.itemId;
      const dirty = isItemDirty(id);
      const prop = proposed.has(id);
      row.classList.toggle('is-selected', id === selectedId);
      row.classList.toggle('is-dirty', dirty);
      row.classList.toggle('is-proposed', prop);
      const revertBtn = row.querySelector('[data-role="revert-item"]');
      if (revertBtn) revertBtn.hidden = !dirty;
    }
    return;
  }

  if (isExcel()) {
    const selCell = selectedId ? root.querySelector(`.de-cell[data-item-id="${CSS.escape(selectedId)}"]`) : null;
    const selAddr = selectedId ? parseCellAddr(selectedId) : null;
    const selColStart = selAddr ? selAddr.col : -1;
    const selColEnd = selAddr ? selAddr.col + Math.max(1, (selCell && selCell.colSpan) || 1) - 1 : -1;
    const selRowStart = selAddr ? selAddr.row : -1;
    const selRowEnd = selAddr ? selAddr.row + Math.max(1, (selCell && selCell.rowSpan) || 1) - 1 : -1;
    for (const th of workspaceEl.querySelectorAll('[data-col-hdr]')) {
      const c = parseCellAddr(`${th.dataset.colHdr}1`)?.col ?? -1;
      th.classList.toggle('is-active-hdr', c >= selColStart && c <= selColEnd);
    }
    for (const th of workspaceEl.querySelectorAll('[data-row-hdr]')) {
      const r = Number(th.dataset.rowHdr);
      th.classList.toggle('is-active-hdr', r >= selRowStart && r <= selRowEnd);
    }
    for (const td of workspaceEl.querySelectorAll('.de-cell')) {
      const id = td.dataset.itemId;
      const isSel = id === selectedId;
      td.classList.toggle('is-selected', isSel);
      td.classList.toggle('is-dirty', isItemDirty(id));
      td.classList.toggle('is-proposed', proposed.has(id));
      td.setAttribute('tabindex', isSel ? '0' : '-1');
    }
  }
}
