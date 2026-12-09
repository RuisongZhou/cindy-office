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
  syncExcelFormulaBar();
  syncAiScope();
  if (options.scroll) {
    const target = root.querySelector(`[data-item-id="${CSS.escape(id)}"]`);
    if (target) target.scrollIntoView({ block: 'nearest', inline: 'nearest' });
  }
}

function focusItem(id) {
  selectItem(id, { scroll: true });
  if (isWord()) {
    const area = root.querySelector(`.de-para[data-item-id="${CSS.escape(id)}"] .de-para-input`);
    if (area) area.focus();
  } else if (isExcel()) {
    const cell = root.querySelector(`.de-cell[data-item-id="${CSS.escape(id)}"]`);
    if (cell) cell.focus();
  }
}

function stepWordFocus(fromId, delta) {
  if (!currentUnit) return;
  const editableItems = currentUnit.items.filter((it) => it.editable);
  const idx = editableItems.findIndex((it) => it.id === fromId);
  const next = editableItems[idx + delta];
  if (next) focusItem(next.id);
}

// ------------------------------------------------------------------ Rendering
function renderAll(opts) {
  if (!active) return;
  const options = opts || {};
  syncLang();
  root.classList.toggle('de-word', isWord());
  root.classList.toggle('de-excel', isExcel());
  root.classList.toggle('de-readonly', !isWritable());
  P.renderChrome();
  renderToolbar();
  renderExcelBar();
  renderBanners();
  if (options.rebuildWorkspace) renderWorkspace();
  else syncWorkspaceMarks();
  renderAiDock();
}

function renderToolbar() {
  if (!active) return;
  const u = unitById(currentUnitId);
  const label = (currentUnit && currentUnit.label) || (u && u.label) || '';
  const dirtyCount = drafts.size;

  const info = h('div', { class: 'de-toolbar-info' },
    h('span', { class: 'de-kind-badge', text: isExcel() ? T.excel : T.word }),
    h('span', { class: 'de-unit-title', text: label, title: label }),
    docState && docState.editing
      ? h('span', { class: 'de-copy-pill', text: T.editedCopy, title: T.editedCopyTip(docState.editing) })
      : null,
  );

  const actions = h('div', { class: 'de-toolbar-actions' });
  if (dirtyCount > 0) {
    actions.append(
      h('span', { class: 'de-dirty-pill', text: T.unsaved(dirtyCount) }),
      h('button', {
        type: 'button',
        class: 'de-btn de-ghost',
        disabled: saving,
        text: T.revert,
        onclick: revertAllDrafts,
      }),
    );
  }
  if (isWritable()) {
    actions.append(h('button', {
      type: 'button',
      class: 'de-btn de-primary',
      disabled: saving || loadingUnit || dirtyCount === 0,
      title: `${T.save} (⌘/Ctrl+S)`,
      onclick: saveEdits,
    }, iconEl('save'), saving ? T.saving : T.save));
  }
  toolbarEl.replaceChildren(info, actions);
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
    for (const row of workspaceEl.querySelectorAll('.de-para')) {
      const id = row.dataset.itemId;
      const dirty = drafts.has(id);
      const prop = proposed.has(id);
      row.classList.toggle('is-selected', id === selectedId);
      row.classList.toggle('is-dirty', dirty);
      row.classList.toggle('is-proposed', prop);
      const revertBtn = row.querySelector('[data-role="revert-item"]');
      if (revertBtn) revertBtn.hidden = !dirty;
      const flags = row.querySelector('.de-para-flags');
      if (flags) {
        let dirtyEl = flags.querySelector('[data-flag="dirty"]');
        if (dirty && !dirtyEl) {
          dirtyEl = h('span', { class: 'de-flag dirty', 'data-flag': 'dirty', text: '*' });
          flags.append(dirtyEl);
        } else if (!dirty && dirtyEl) dirtyEl.remove();

        let propEl = flags.querySelector('[data-flag="proposed"]');
        if (prop && !propEl) {
          propEl = h('span', { class: 'de-flag proposed', 'data-flag': 'proposed', text: T.badgeProposal });
          flags.append(propEl);
        } else if (!prop && propEl) propEl.remove();
      }
    }
    return;
  }

  if (isExcel()) {
    const selAddr = selectedId ? parseCellAddr(selectedId) : null;
    const selCol = selAddr ? colToLetters(selAddr.col) : '';
    const selRow = selAddr ? String(selAddr.row) : '';
    for (const th of workspaceEl.querySelectorAll('[data-col-hdr]')) {
      th.classList.toggle('is-active-hdr', th.dataset.colHdr === selCol);
    }
    for (const th of workspaceEl.querySelectorAll('[data-row-hdr]')) {
      th.classList.toggle('is-active-hdr', th.dataset.rowHdr === selRow);
    }
    for (const td of workspaceEl.querySelectorAll('.de-cell')) {
      const id = td.dataset.itemId;
      const isSel = id === selectedId;
      td.classList.toggle('is-selected', isSel);
      td.classList.toggle('is-dirty', drafts.has(id));
      td.classList.toggle('is-proposed', proposed.has(id));
      td.setAttribute('tabindex', isSel ? '0' : '-1');
    }
  }
}
