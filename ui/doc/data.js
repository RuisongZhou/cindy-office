// Reading and writing through the logic page: load, save (and its conflicts), revert, undo, download.
// Part of the Word and Excel editor: scripts/build.cjs joins ui/doc/*.js into one function, so
// these files share their variables.

// ------------------------------------------------------------------ Draft protection
async function confirmDiscardDrafts(options) {
  if (saving || undoing) return false;
  const opts = options || {};
  const count = dirtyItemCount();
  if (count === 0) return true;
  const buttons = [];
  if (opts.allowSave !== false && isWritable()) {
    buttons.push({ label: T.saveAndContinue, value: 'save', primary: true });
  }
  buttons.push({ label: opts.discardLabel || T.discardChanges, value: 'discard', primary: buttons.length === 0 });
  buttons.push({ label: T.stay, value: 'stay', cancel: true });

  const choice = await dialogAsk(
    opts.title || T.unsavedTitle,
    opts.body || T.unsavedBody(count),
    buttons,
  );
  if (choice === 'stay') return false;
  if (choice === 'save') {
    return await saveEdits();
  }
  clearAllDrafts();
  externalChanged = false;
  renderToolbar();
  syncWordFormatBar();
  return true;
}

window.addEventListener('beforeunload', (e) => {
  if (active && dirtyItemCount() > 0) {
    e.preventDefault();
    e.returnValue = '';
  }
});

// ------------------------------------------------------------------ Backend API calls
async function loadState(docId) {
  const id = docId || docIdOf();
  const next = await P.ask('doc-state', { docId: id });
  if (!active || docIdOf() !== id) return null;
  docState = next;
  P.setDoc({
    docId: next.docId,
    name: next.name,
    path: next.path,
    kind: next.kind,
    editor: next.kind,
    editable: true,
  });
  return next;
}

async function loadUnit(unitId, range, opts) {
  const options = opts || {};
  const mine = ++unitSeq;
  const id = docIdOf();
  const targetUnit = unitId || currentUnitId || (docState && docState.lastUnitId) || (docState && docState.units[0] && docState.units[0].id);
  if (!targetUnit) return false;
  const targetRange = isExcel() ? (range || sheetRanges.get(targetUnit) || undefined) : undefined;

  loadingUnit = true;
  loadError = null;
  editingCellId = null;
  renderToolbar();
  renderWorkspaceLoading();
  P.renderChrome();

  try {
    const model = await P.ask('doc-unit', {
      docId: id,
      unitId: targetUnit,
      ...(targetRange ? { range: targetRange } : {}),
      remember: Boolean(options.remember),
    });
    if (!active || mine !== unitSeq || docIdOf() !== id) return false;
    const switchedUnit = Boolean(currentUnitId && currentUnitId !== model.id);
    currentUnit = model;
    currentUnitId = model.id;
    if (model.kind === 'excel') {
      currentRange = model.range || targetRange || DEFAULT_RANGE;
      sheetRanges.set(model.id, currentRange);
    }
    if (!options.keepDrafts) clearAllDrafts();
    externalChanged = false;
    loadError = null;

    // Pick selection: explicit focusId, keep existing on same unit, else first item.
    if (options.focusId && model.items.some((it) => it.id === options.focusId)) {
      selectedId = options.focusId;
    } else if (switchedUnit || !selectedId || !model.items.some((it) => it.id === selectedId)) {
      // A page starts with nothing selected; a sheet starts on its first cell.
      const firstEditable = model.items.find((it) => it.editable);
      selectedId = model.kind === 'word' ? null : (firstEditable || model.items[0] || {}).id || null;
    }
    if (composer && composer.targetId && !model.items.some((it) => it.id === composer.targetId && it.editable)) {
      composer.targetId = null;
    }
    return true;
  } catch (error) {
    if (!active || mine !== unitSeq) return false;
    loadError = (error && error.message) || P.t.failed;
    status(loadError, true);
    return false;
  } finally {
    if (mine === unitSeq) {
      loadingUnit = false;
      if (active) renderAll({ rebuildWorkspace: true });
    }
  }
}

async function saveEdits(options) {
  const opts = options || {};
  if (!active || !docState || !currentUnit || saving) return false;
  if (!isWritable()) {
    status(T.readOnly, true);
    return false;
  }
  commitActiveCellEdit(false);
  const edits = [];
  const dirtyIds = new Set(drafts.keys());
  for (const id of formatDrafts.keys()) dirtyIds.add(id);
  for (const id of cellStyleDrafts.keys()) dirtyIds.add(id);
  for (const id of dirtyIds) {
    const orig = itemById(id);
    if (!orig || !orig.editable) continue;
    const hasFormat = isWord() && formatDrafts.has(id);
    const hasCellStyle = isExcel() && cellStyleDrafts.has(id);
    const rawRuns = hasFormat ? formatDrafts.get(id) : null;
    const rawVal = hasFormat ? rawRuns.map((r) => r.text).join('') : drafts.get(id);
    const val = rawVal !== undefined ? rawVal : orig.value;
    if (!hasFormat && !hasCellStyle && orig.value === val) continue;
    if (val.length > MAX_VALUE_LEN) {
      status(`${id}: ${T.tooLong}`, true);
      focusItem(id);
      return false;
    }
    if (isExcel() && /^=\s*$/.test(val)) {
      status(`${id}: ${T.emptyFormula}`, true);
      focusItem(id);
      return false;
    }
    const cleanVal = isWord() ? val.replace(/[\r\n\t]+/g, ' ') : val;
    if (hasFormat) {
      const cleanedRuns = serializeRunsForSave(rawRuns.map((r) => ({ ...r, text: r.text.replace(/[\r\n\t]+/g, ' ') })));
      edits.push({ id, value: cleanVal, runs: cleanedRuns });
    } else if (hasCellStyle) {
      edits.push({ id, value: cleanVal, style: cellStyleDrafts.get(id) });
    } else {
      edits.push({ id, value: cleanVal });
    }
  }
  if (!edits.length) {
    clearAllDrafts();
    renderToolbar();
    syncWordFormatBar();
    syncWorkspaceMarks();
    if (opts.announceNoop) status(T.alreadySaved, false, null, 2000);
    return true;
  }

  // The response replaces the workspace. Do not let input made in flight be
  // silently discarded when the saved revision arrives.
  saving = true;
  root.inert = true;
  renderToolbar();
  syncWordFormatBar();
  status(T.saving, false, null, 0);
  try {
    const r = await P.ask('doc-save', {
      docId: docIdOf(),
      unitId: currentUnit.id,
      ...(isExcel() ? { range: currentUnit.range } : {}),
      baseVersion: currentUnit.version,
      edits,
    });
    clearAllDrafts();
    externalChanged = false;
    await loadState();
    await loadUnit(currentUnit.id, isExcel() ? currentUnit.range : undefined, { remember: false });
    status(T.saved(r.editing || (docState && docState.editing) || ''), false, docState && docState.undo ? { label: T.undo, run: undo } : null);
    return true;
  } catch (error) {
    if (error && error.code === 'VERSION_CONFLICT') {
      status('');
      await handleSaveConflict();
      return false;
    }
    status((error && error.message) || P.t.failed, true);
    await loadState().catch(() => {});
    renderAll();
    return false;
  } finally {
    saving = false;
    root.inert = false;
    if (active) {
      P.renderChrome();
      renderToolbar();
    }
  }
}

async function handleSaveConflict() {
  const choice = await dialogAsk(T.conflictSaveTitle, T.conflictSaveBody, [
    { label: T.rebaseLatest, value: 'rebase', primary: true },
    { label: T.discardAndReload, value: 'reload' },
    { label: T.cancel, value: 'cancel', cancel: true },
  ]);
  if (choice === 'cancel') {
    externalChanged = true;
    renderBanners();
    return;
  }
  if (choice === 'reload') {
    clearAllDrafts();
    await loadState().catch(() => {});
    await loadUnit(currentUnitId, isExcel() ? currentRange : undefined, { remember: false });
    status(T.changedOutside);
    return;
  }
  // Rebase: keep user's modified drafts on top of the freshly loaded latest version.
  const savedDrafts = new Map(drafts);
  const savedFormats = new Map(formatDrafts);
  const savedCellStyles = new Map(cellStyleDrafts);
  // The text each formatted paragraph had when the user started: a format-only draft still carries it.
  const baseTexts = new Map([...savedFormats.keys()].map((id) => [id, (itemById(id) || {}).value]));
  await loadState().catch(() => {});
  const ok = await loadUnit(currentUnitId, isExcel() ? currentRange : undefined, { remember: false, keepDrafts: true });
  if (!ok || !currentUnit) return;
  clearAllDrafts();
  for (const [id, val] of savedDrafts.entries()) {
    const latestItem = itemById(id);
    if (latestItem && latestItem.editable && latestItem.value !== val) {
      drafts.set(id, val);
    }
  }
  let droppedFormats = 0;
  for (const [id, runs] of savedFormats.entries()) {
    const latestItem = itemById(id);
    if (!latestItem || !latestItem.editable) continue;
    // Saving a format-only draft would put the paragraph's old text back over the text now in the file.
    if (runs.map((r) => r.text).join('') === baseTexts.get(id) && latestItem.value !== baseTexts.get(id)) {
      droppedFormats += 1;
      continue;
    }
    formatDrafts.set(id, runs);
  }
  for (const [id, st] of savedCellStyles.entries()) {
    const latestItem = itemById(id);
    if (latestItem && latestItem.editable) cellStyleDrafts.set(id, st);
  }
  renderAll({ rebuildWorkspace: true });
  const count = dirtyItemCount();
  status(droppedFormats ? T.formatDropped(droppedFormats) : count ? T.unsaved(count) : T.changedOutside, droppedFormats > 0);
}

async function revertAllDrafts() {
  if (!dirtyItemCount()) return;
  commitActiveCellEdit(false);
  clearAllDrafts();
  renderAll({ rebuildWorkspace: true });
  status(T.reverted);
}

async function undo() {
  if (!active || !docState || !isWritable() || !docState.undo || undoing) return;
  if (!await confirmDiscardDrafts({ allowSave: false })) return;
  undoing = true;
  root.inert = true;
  P.renderChrome();
  try {
    const r = await P.ask('doc-undo', { docId: docIdOf(), ...(docState.undo.id ? { undoId: docState.undo.id } : {}) });
    await loadState();
    const targetUnit = (r && r.unitId) || currentUnitId;
    const targetRange = isExcel() ? ((r && r.range) || currentRange) : undefined;
    await loadUnit(targetUnit, targetRange, { remember: true });
    const u = unitById(targetUnit);
    status(T.undone(u ? u.label : ''));
  } catch (error) {
    status((error && error.message) || P.t.failed, true);
    await loadState().catch(() => {});
    renderAll();
  } finally {
    undoing = false;
    root.inert = false;
    if (active) P.renderChrome();
  }
}

async function exportDocument() {
  if (!active || !docState || exporting) return;
  const docId = docIdOf();
  const kind = docState.kind;
  exporting = true;
  P.renderChrome();
  try {
    let offset = 0;
    const parts = [];
    let info = null;
    status(T.exporting(docState.editing || docState.path || docState.name || ''), false, null, 0);
    do {
      const r = await P.ask('doc-export', { docId, offset, ...(info ? { baseVersion: info.version } : {}) });
      info = info || r;
      const bin = atob(r.data || '');
      const bytes = new Uint8Array(bin.length);
      for (let i = 0; i < bin.length; i++) bytes[i] = bin.charCodeAt(i);
      parts.push(bytes);
      offset = r.next;
    } while (offset);
    const mime = kind === 'excel'
      ? 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
      : 'application/vnd.openxmlformats-officedocument.wordprocessingml.document';
    if (P.embed && P.embed.download) {
      let bin = '';
      for (const part of parts) {
        for (let i = 0; i < part.length; i += 0x8000) {
          bin += String.fromCharCode.apply(null, part.subarray(i, i + 0x8000));
        }
      }
      const saved = await P.embed.download(info.name, btoa(bin), mime);
      status(saved ? T.exported(info.name) : T.exportNoDownload(info.path));
      return;
    }
    const blob = new Blob(parts, { type: mime });
    const url = URL.createObjectURL(blob);
    const a = h('a', { href: url, download: info.name });
    document.body.append(a);
    try {
      a.click();
      status(T.exported(info.name));
    } catch {
      status(T.exportNoDownload(info.path));
    }
    a.remove();
    setTimeout(() => URL.revokeObjectURL(url), 60000);
  } catch (error) {
    status((error && error.message) || P.t.failed, true);
  } finally {
    exporting = false;
    if (active) P.renderChrome();
  }
}
