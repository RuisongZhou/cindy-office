// Host event wiring, keyboard shortcuts and the OfficeDocumentEditor hooks task.js calls.
// Part of the Word and Excel editor: scripts/build.cjs joins ui/doc/*.js into one function, so
// these files share their variables.

// ------------------------------------------------------------------ Host event wiring
// Intercept top-bar Undo and Export clicks in capture phase while active so the presentation editor's (ui/deck/) bubble listeners never fire.
const topBar = undoBtn && undoBtn.parentElement;
if (topBar) {
  topBar.addEventListener('click', (e) => {
    if (!active) return;
    const hitUndo = e.target && e.target.closest && e.target.closest('#undo');
    const hitExport = e.target && e.target.closest && e.target.closest('#export');
    if (hitUndo) {
      e.stopPropagation();
      e.preventDefault();
      undo();
    } else if (hitExport) {
      e.stopPropagation();
      e.preventDefault();
      exportDocument();
    }
  }, true);
}

// Global Ctrl/Cmd+S and Word formatting shortcuts (⌘/Ctrl + B / I / U / Shift+> / Shift+< / ] / [).
document.addEventListener('keydown', (e) => {
  if (!active || P.embed?.editing === false || document.body.classList.contains('browsing') || e.isComposing) return;
  const mod = (e.metaKey || e.ctrlKey) && !e.altKey;
  if (!mod) return;
  const lower = String(e.key || '').toLowerCase();
  if (lower === 's') {
    e.preventDefault();
    e.stopPropagation();
    if (!isWritable()) {
      status(T.readOnly, true);
      return;
    }
    if (saving) return;
    commitActiveCellEdit(false);
    if (dirtyItemCount() > 0) saveEdits({ announceNoop: true });
    else status(T.alreadySaved, false, null, 2000);
    return;
  }
  if (!isWritable() || !modal.hidden || (P.embed?.standalone && saving)) return;
  if (e.target && e.target.tagName === 'TEXTAREA') return;
  if (e.target && e.target.tagName === 'INPUT' && e.target === cellAddrEl) return;
  let fmt = null;
  if (!e.shiftKey && lower === 'b') fmt = 'bold';
  else if (!e.shiftKey && lower === 'i') fmt = 'italic';
  else if (!e.shiftKey && lower === 'u') fmt = 'underline';
  else if ((e.key === '>' || (e.shiftKey && e.code === 'Period'))) fmt = 'growStep';
  else if ((e.key === '<' || (e.shiftKey && e.code === 'Comma'))) fmt = 'shrinkStep';
  else if (!e.shiftKey && (e.key === ']' || e.code === 'BracketRight')) fmt = 'grow1';
  else if (!e.shiftKey && (e.key === '[' || e.code === 'BracketLeft')) fmt = 'shrink1';
  if (fmt) {
    const applied = isWord() ? applyWordFormat(fmt) : isExcel() ? applyExcelFormat(fmt) : false;
    if (applied) {
      e.preventDefault();
      e.stopPropagation();
    }
  }
}, true);

// Prevent #viewer's preview keyboard shortcuts (=, +, -, 0, arrows) from hijacking editor typing / grid navigation.
root.addEventListener('keydown', (e) => {
  if (!active) return;
  const inText = e.target && (e.target.tagName === 'INPUT' || e.target.tagName === 'TEXTAREA' || e.target.isContentEditable);
  if ((e.metaKey || e.ctrlKey) && !e.shiftKey && e.key.toLowerCase() === 'z' && !inText && dirtyItemCount() === 0 && isWritable() && docState && docState.undo) {
    e.preventDefault();
    e.stopPropagation();
    undo();
    return;
  }
  if (e.altKey && (e.key === 'ArrowLeft' || e.key === 'PageUp')) {
    e.preventDefault();
    e.stopPropagation();
    step(-1);
    return;
  }
  if (e.altKey && (e.key === 'ArrowRight' || e.key === 'PageDown')) {
    e.preventDefault();
    e.stopPropagation();
    step(1);
    return;
  }
  if (inText || (e.target && e.target.closest && e.target.closest('.de-grid'))) {
    e.stopPropagation();
  }
});

// ------------------------------------------------------------------ OfficeDocumentEditor hooks
async function open(record, options) {
  syncLang();
  const opts = options || {};
  const mine = ++openSeq;
  const switching = !active || !docState || docState.docId !== record.docId;

  if (!switching && opts.slideId && !coversUnit(opts.slideId)) {
    if (!await confirmDiscardDrafts()) return;
  }

  if (!active) {
    savedStageHidden = els.stage.hidden;
    savedZoomHidden = [els.zoomOut.hidden, els.zoomFit.hidden, els.zoomIn.hidden];
  }

  active = true;
  els.stage.hidden = true;
  els.empty.hidden = true;
  // Word pages zoom; a sheet does not.
  const pages = (record.editor || record.kind) === 'word';
  document.body.classList.toggle('doc-word', pages);
  document.body.classList.toggle('doc-excel', !pages);
  for (const el of [els.zoomOut, els.zoomFit, els.zoomIn]) el.hidden = !pages;
  if (editorPane) editorPane.hidden = true;
  undoBtn.hidden = false;
  // Downloading needs the whole file, which the sync channel does not carry.
  exportBtn.hidden = Boolean(record.remote) || isRemote() || Boolean(P.embed?.hideExport);
  root.hidden = false;

  if (switching) {
    docState = { docId: record.docId, name: record.name, path: record.path, kind: record.editor || record.kind, units: [], requests: [], readOnly: true, undo: null, remote: Boolean(record.remote), shared: Boolean(record.shared) };
    currentUnit = null;
    currentUnitId = null;
    currentRange = DEFAULT_RANGE;
    sheetRanges.clear();
    clearAllDrafts();
    savedWordSel = null;
    fallbacks.clear();
    selectedId = null;
    editingCellId = null;
    composer = null;
    focusRequestId = null;
    externalChanged = false;
    loadError = null;
    P.setDoc({ docId: record.docId, name: record.name, path: record.path, kind: record.editor || record.kind, editor: record.editor || record.kind, editable: true });
  }

  renderToolbar();
  renderWorkspaceLoading();

  try {
    if (!await loadState(record.docId)) return;
  } catch (error) {
    if (!active || mine !== openSeq) return;
    loadError = (error && error.message) || P.t.failed;
    status(loadError, true);
    renderAll();
    return;
  }
  if (!active || mine !== openSeq) return;

  const targetUnit = (P.embed?.standalone && !unitById(opts.slideId) ? null : opts.slideId)
    || (!switching && currentUnitId && unitById(currentUnitId) ? currentUnitId : null)
    || (P.embed?.standalone && unitById(docState.lastSectionId) && docState.lastSectionId)
    || (docState.lastUnitId && unitById(docState.lastUnitId) ? docState.lastUnitId : null)
    || (docState.units[0] && docState.units[0].id);

  const sameAlreadyLoaded = !switching && currentUnit && coversUnit(targetUnit) && dirtyItemCount() > 0;
  if (sameAlreadyLoaded) {
    renderAll();
  } else if (targetUnit) {
    await loadUnit(targetUnit, isExcel() ? sheetRanges.get(targetUnit) : undefined, { remember: Boolean(opts.slideId) });
  } else {
    renderAll({ rebuildWorkspace: true });
  }

  if (active && mine === openSeq) {
    if (P.embed?.standalone) revealSection(targetUnit);
    else if (switching || opts.slideId) revealSection(opts.slideId || docState.lastSectionId, true);
  }
  schedulePoll();
}

// The whole Word document is loaded; bring the wanted section into view. `quiet` leaves the
// selection alone.
function revealSection(unitId, quiet) {
  const section = isWord() && currentUnit?.units?.find((u) => u.id === unitId);
  if (!section) return;
  const id = 'p' + section.start;
  if (quiet && section.start <= 1) return;
  if (!quiet) selectItem(id);
  workspaceEl.querySelector(`[data-item-id="${id}"]`)?.scrollIntoView({ block: 'start', inline: 'nearest' });
}

function cardLocation() {
  return isWord() ? sectionOf(selectedId || visibleItemId()) : currentUnitId;
}

async function resumeCard(unitId) {
  renderAll({ rebuildWorkspace: true });
  schedulePoll();
  const valid = P.guardEdit(true);
  if (!unitId || unitId === cardLocation() || !unitById(unitId)) return;
  if (coversUnit(unitId)) {
    if (!await confirmDiscardDrafts() || !valid()) return;
    renderWorkspace();
  } else await select(unitId);
  if (valid()) revealSection(unitId);
}

function close() {
  if (!active) return;
  active = false;
  ++openSeq;
  ++unitSeq;
  clearTimeout(pollTimer);
  if (modalOpenByUs) closeModal();
  P.setSaveLine(null);

  needsReload = false;
  root.inert = false;
  docState = null;
  currentUnit = null;
  currentUnitId = null;
  currentRange = DEFAULT_RANGE;
  sheetRanges.clear();
  clearAllDrafts();
  savedWordSel = null;
  fallbacks.clear();
  selectedId = null;
  editingCellId = null;
  composer = null;
  focusRequestId = null;
  externalChanged = false;
  loadError = null;
  loadingUnit = false;

  root.hidden = true;
  root.classList.remove('de-word', 'de-excel', 'de-readonly');
  document.body.classList.remove('doc-word', 'doc-excel');
  toolbarEl.hidden = true;
  toolbarEl.classList.remove('has-drafts');
  toolbarActionsEl.replaceChildren();
  wordBarEl.hidden = true;
  excelFmtBarEl.hidden = true;
  excelBarEl.hidden = true;
  excelFooterEl.hidden = true;
  excelRangeSlotEl.hidden = true;
  sheetTabsEl.hidden = true;
  sheetTabsEl.replaceChildren();
  aiHeadEl.hidden = true;
  aiHeadEl.replaceChildren();
  if (docBarMetaEl) { docBarMetaEl.hidden = true; docBarMetaEl.replaceChildren(); }
  if (docBarAiEl) { docBarAiEl.hidden = true; docBarAiEl.replaceChildren(); }
  clearPages();
  bannersEl.replaceChildren();
  workspaceEl.replaceChildren();
  aiEl.replaceChildren();

  els.stage.hidden = savedStageHidden;
  els.zoomOut.hidden = savedZoomHidden[0];
  els.zoomFit.hidden = savedZoomHidden[1];
  els.zoomIn.hidden = savedZoomHidden[2];
  undoBtn.hidden = true;
  exportBtn.hidden = true;
  els.pageSelect.dataset.doc = '';
}

function chrome() {
  syncLang();
  els.meta.textContent = docState?.readOnly ? T.readOnly : '';
  els.meta.title = els.meta.textContent;
  // The source computer owns shared files and supplies the copy name.
  P.setSaveLine(docState && docState.saveTo ? { docId: docState.docId, saveTo: docState.saveTo } : null);
  if (docState) {
    const tip = [docState.path || docState.name, docState.editing ? `→ ${docState.editing}` : ''].filter(Boolean).join(' ');
    if (tip) els.docs.title = tip;
  }
  undoBtn.disabled = !docState || !isWritable() || !docState.undo || undoing || saving;
  exportBtn.disabled = !docState || exporting;
  els.refresh.disabled = !docState || loadingUnit;
  undoBtn.title = T.undo;
  undoBtn.setAttribute('aria-label', T.undo);
  exportBtn.title = T.export;
  exportBtn.setAttribute('aria-label', T.export);

  els.empty.hidden = true;
  if (isWord()) { pageChrome(); return; }
  const units = (docState && docState.units) || [];
  const key = `${docIdOf() || ''}:${units.map((u) => `${u.id}=${u.label}`).join('|')}`;
  if (els.pageSelect.dataset.doc !== key) {
    els.pageSelect.dataset.doc = key;
    els.pageSelect.replaceChildren(...units.map((u) => h('option', { value: u.id, text: u.label })));
  }
  if (currentUnitId && units.some((u) => u.id === currentUnitId)) {
    els.pageSelect.value = currentUnitId;
  }
  const idx = units.findIndex((u) => u.id === currentUnitId);
  els.prev.disabled = loadingUnit || idx <= 0;
  els.next.disabled = loadingUnit || idx < 0 || idx >= units.length - 1;
  els.pageSelect.disabled = loadingUnit || units.length < 2;
}

/** The bottom bar's page list and arrows move between the pages of a Word document. */
function pageChrome() {
  const key = `${docIdOf() || ''}:pages:${pageCount}`;
  if (els.pageSelect.dataset.doc !== key) {
    els.pageSelect.dataset.doc = key;
    els.pageSelect.replaceChildren(...Array.from({ length: pageCount }, (_, i) => h('option', { value: `page:${i}`, text: T.pageOf(i + 1, pageCount) })));
  }
  if (pageCount) els.pageSelect.value = `page:${Math.max(0, shownPage)}`;
  els.prev.disabled = !pageCount || shownPage <= 0;
  els.next.disabled = !pageCount || shownPage >= pageCount - 1;
  els.pageSelect.disabled = pageCount < 2;
}

async function step(delta) {
  if (!active || !docState || !docState.units || !docState.units.length) return;
  if (isWord()) { goToPage(Math.max(0, shownPage) + delta); return; }
  const idx = docState.units.findIndex((u) => u.id === currentUnitId);
  const next = docState.units[idx + delta];
  if (next) await navigateUnit(next.id, isExcel() ? sheetRanges.get(next.id) : undefined, { remember: true });
}

async function select(unitId) {
  if (active && isWord() && String(unitId).startsWith('page:')) { goToPage(Number(unitId.slice(5))); return; }
  if (!active || !docState || !unitById(unitId)) return;
  await navigateUnit(unitId, isExcel() ? sheetRanges.get(unitId) : undefined, { remember: true });
}

async function reload() {
  if (!active || !docState) return;
  if (!await confirmDiscardDrafts()) return;
  const valid = P.guardEdit(true);
  await loadState().catch((e) => { if (valid()) status((e && e.message) || P.t.failed, true); });
  if (!active || !valid()) return;
  const validUnit = (currentUnitId && unitById(currentUnitId)) ? currentUnitId : (docState.units[0] && docState.units[0].id);
  if (!await loadUnit(validUnit, isExcel() ? currentRange : undefined, { remember: false })) return;
  if (valid()) status(P.t.updated || T.changedOutside);
}

async function fileChanged() {
  if (saving || !active || !docState) return;
  const prevVersion = currentUnit && currentUnit.version;
  const valid = P.guardEdit(true);
  await loadState().catch(() => {});
  if (!active || !currentUnitId || (P.embed?.standalone && (!valid() || saving))) return;
  const id = docIdOf();
  const targetUnit = unitById(currentUnitId) ? currentUnitId : (docState.units[0] && docState.units[0].id);
  if (!targetUnit) return;

  if (dirtyItemCount() === 0) {
    await loadUnit(targetUnit, isExcel() ? currentRange : undefined, { remember: false });
    if (valid() && currentUnit && currentUnit.version !== prevVersion) {
      status(P.t.updated || T.changedOutside);
    }
    return;
  }

  // Has unsaved drafts: check whether version actually changed on disk before showing warning banner.
  try {
    const probe = await P.ask('doc-unit', {
      docId: id,
      unitId: targetUnit,
      ...(isExcel() ? { range: currentRange } : {}),
      remember: false,
    });
    if (active && valid() && probe && probe.version !== prevVersion) {
      externalChanged = true;
      renderBanners();
    }
  } catch {
    if (active && valid()) {
      externalChanged = true;
      renderBanners();
    }
  }
}

async function leave() {
  if (!active) return true;
  if (!modal.hidden) return false;
  return await confirmDiscardDrafts();
}

async function proposal(target) {
  if (!active || !docState) return;
  focusRequestId = target && target.requestId ? target.requestId : null;
  await loadState().catch(() => {});
  if (!active) return;
  const req = focusRequestId && (docState.requests || []).find((r) => r.requestId === focusRequestId);
  if (req && !requestMatchesCurrent(req) && dirtyItemCount() === 0) {
    await loadUnit(req.unitId, isExcel() ? (req.range || DEFAULT_RANGE) : undefined, { remember: true, focusId: req.targetId });
  } else {
    renderAll();
    if (req && isWord()) {
      if (req.targetId) selectItem(req.targetId, { scroll: true });
      else revealSection(req.unitId, true);
    }
  }
  schedulePoll();
}

function locale() {
  syncLang();
  if (!active) return;
  renderAll({ rebuildWorkspace: true });
  if (docState) {
    loadState().then(() => {
      if (!active) return;
      P.renderChrome();
      renderToolbar();
      renderBanners();
      renderAiDock();
    }).catch(() => {});
  }
}

function relayout() {
  if (active) layoutPages();
}

window.OfficeDocumentEditor = {
  active: () => active,
  cardDraft() {
    commitActiveCellEdit(false);
    return dirtyItemCount() ? { save: saveEdits } : null;
  },
  cardLocation,
  resumeCard,
  open,
  close,
  chrome,
  step,
  select,
  reload,
  fileChanged,
  leave,
  proposal,
  locale,
  relayout,
  zoomed: relayout,
};
syncLang();
