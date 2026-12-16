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
  const valid = P.guardEdit();
  const next = await P.ask('doc-state', { docId: id });
  if (!active || docIdOf() !== id || !valid()) return null;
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
  const valid = P.guardEdit(true);
  const mine = ++unitSeq;
  const id = docIdOf();
  const targetUnit = unitId || currentUnitId || (docState && docState.lastUnitId) || (docState && docState.units[0] && docState.units[0].id);
  if (!targetUnit) return false;
  const targetRange = isExcel() ? (range || sheetRanges.get(targetUnit) || undefined) : undefined;

  loadingUnit = true;
  loadError = null;
  editingCellId = null;
  renderToolbar();
  if (!P.embed?.standalone || !currentUnit) renderWorkspaceLoading();
  P.renderChrome();

  try {
    const model = options.model || await P.ask('doc-unit', {
      docId: id,
      unitId: targetUnit,
      ...(targetRange ? { range: targetRange } : {}),
      remember: Boolean(options.remember),
    });
    if (!active || !valid() || mine !== unitSeq || docIdOf() !== id) return false;
    const switchedUnit = Boolean(currentUnitId && currentUnitId !== model.id);
    currentUnit = model;
    if (needsReload) { needsReload = false; root.inert = saving; }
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
    if (!active || !valid() || mine !== unitSeq) return false;
    loadError = (error && error.message) || P.t.failed;
    status(loadError, true);
    return false;
  } finally {
    if (mine === unitSeq) {
      loadingUnit = false;
      if (active && valid()) renderAll({ rebuildWorkspace: true });
    }
  }
}

function saveEdits(options) {
  if (!P.embed?.standalone) return writeEdits(options);
  const key = JSON.stringify([currentUnitId, currentRange, [...drafts], [...formatDrafts], [...cellStyleDrafts]]);
  return P.embed.trackSave(key, () => writeEdits(options), options?.automatic);
}

async function writeEdits(options) {
  const opts = options || {};
  if (!active || !docState || !currentUnit || saving) return false;
  if (!isWritable()) {
    status(T.readOnly, true);
    return false;
  }
  commitActiveCellEdit(false);
  const edits = [];
  for (const id of dirtyItems()) {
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
      if (!opts.automatic && P.embed?.editing !== false) focusItem(id);
      return false;
    }
    if (isExcel() && /^=\s*$/.test(val)) {
      status(`${id}: ${T.emptyFormula}`, true);
      if (!opts.automatic && P.embed?.editing !== false) focusItem(id);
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

  const card = P.embed?.standalone;
  const target = { docId: docIdOf(), unitId: currentUnit.id, ...(isExcel() ? { range: currentUnit.range } : {}) };
  const original = currentUnit;
  let written = false;
  let reloadTurn;

  // The response replaces the workspace. Do not let input made in flight be
  // silently discarded when the saved revision arrives.
  saving = true;
  root.inert = true;
  renderToolbar();
  syncWordFormatBar();
  status(T.saving, false, null, 0);
  try {
    if (card && checkVersion) {
      // The original section or worksheet may no longer exist.
      const latest = await P.ask('doc-state', { docId: target.docId });
      if (currentUnit !== original) return false;
      if (latest.version !== original.version) {
        if (!opts.automatic && P.embed.editing) await handleSaveConflict();
        else status(T.cardConflict, true);
        return false;
      }
    }
    const result = await P.ask('doc-save', { ...target, baseVersion: original.version, edits });
    written = true;
    if (card) {
      P.embed.saved(result.editing || docState.saveTo?.name);
      needsReload = true;
    }
    clearAllDrafts();
    externalChanged = false;
    if (card && !P.embed.editing) return true;
    reloadTurn = P.guardEdit();
    const scroll = [workspaceEl.scrollLeft, workspaceEl.scrollTop];
    await loadState();
    if (!reloadTurn()) return true;
    const loaded = await loadUnit(target.unitId, target.range, { remember: false });
    if (!reloadTurn()) return true;
    if (card && !loaded) throw new Error(T.reloadFailed);
    if (card) workspaceEl.scrollTo(...scroll);
    status(T.saved(result.editing || docState?.editing || ''), false, docState?.undo ? { label: T.undo, run: undo } : null);
    return true;
  } catch (error) {
    if (card && written) {
      if (reloadTurn?.()) {
        status(T.reloadFailed, true, { label: P.t.refresh, run: reload });
      }
      return true;
    }
    if (card && ['SAVE_UNKNOWN', 'VERSION_CONFLICT'].includes(error.code)) checkVersion = true;
    if (card && !P.embed.editing) return false;
    if (error.code === 'VERSION_CONFLICT' && !opts.automatic) {
      status('');
      await handleSaveConflict();
      return false;
    }
    status(error.message || P.t.failed, true);
    if (!card) { await loadState().catch(() => {}); renderAll(); }
    return false;
  } finally {
    saving = false;
    root.inert = needsReload;
    if (active) {
      P.renderChrome();
      renderToolbar();
      syncWordFormatBar();
      // Reopened while the previous turn was reloading. Fetch a fresh
      // model for this turn before allowing the next input.
      if (needsReload && P.embed?.editing && reloadTurn && !reloadTurn()) reload();
    }
  }
}

// Restoring drafts is all-or-nothing. Keep both the displayed model and the
// draft maps until the user has a complete, editable destination.
async function restoreDrafts(valid) {
  const ids = [...dirtyItems()];
  const model = await P.ask('doc-unit', { docId: docIdOf(), unitId: currentUnitId,
    ...(isExcel() ? { range: currentRange } : {}), remember: false }).catch(() => null);
  if (!valid()) return;
  const sameLocation = model && (isWord()
    ? Number.isInteger(model.paragraphCount) && model.paragraphCount === currentUnit.paragraphCount
    : Array.isArray(currentUnit.sheets) && Array.isArray(model.sheets) &&
      model.id === currentUnit.id && model.label === currentUnit.label);
  if (sameLocation && ids.every(id => {
    const latest = model.items.find(item => item.id === id);
    return latest?.editable && latest.value === itemById(id)?.value;
  })) {
    // The sheet list and cells must come from the same workbook revision.
    if (isExcel()) docState.units = model.sheets;
    if (!await loadUnit(model.id, model.range, { model, keepDrafts: true }) || !valid()) return;
    checkVersion = false;
    P.embed?.draftsRestored?.();
    status(T.unsaved(ids.length));
    return;
  }
  const list = ids.map(id => id + '  ' + (drafts.has(id) ? valueOf(id) : T.formatOnly)).join('\n');
  const choice = await dialogAsk(T.conflictSaveTitle, h('div', {}, h('p', { text: T.copyDrafts }),
    h('textarea', { readonly: true, rows: 6, text: list, 'aria-label': T.unsaved(ids.length) })), [
    { label: T.discardAndReload, value: 'reload' }, { label: T.cancel, value: 'cancel', cancel: true },
  ]);
  if (valid() && choice === 'reload') await reloadConflict(valid);
}

async function reloadConflict(valid) {
  await loadState().catch(() => {});
  if (!valid()) return;
  const unit = !P.embed?.standalone || docState.units.some(u => u.id === currentUnitId) ? currentUnitId : docState.units[0]?.id;
  if (unit && await loadUnit(unit, isExcel() ? currentRange : undefined, { remember: false })) status(T.changedOutside);
}

async function handleSaveConflict() {
  const valid = P.guardEdit(true);
  status('');
  const choice = await dialogAsk(T.conflictSaveTitle, P.embed?.standalone ? T.cardConflict : T.conflictSaveBody, [
    { label: T.rebaseLatest, value: 'rebase', primary: true },
    { label: T.discardAndReload, value: 'reload' },
    { label: T.cancel, value: 'cancel', cancel: true },
  ]);
  if (!valid()) return;
  if (choice === 'cancel') {
    externalChanged = true;
    renderBanners();
    return;
  }
  if (choice === 'reload') return reloadConflict(valid);
  return restoreDrafts(valid);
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
  const valid = P.guardEdit(true);
  undoing = true;
  root.inert = true;
  P.renderChrome();
  try {
    const r = await P.ask('doc-undo', { docId: docIdOf(), ...(docState.undo.id ? { undoId: docState.undo.id } : {}) });
    if (!valid()) return;
    await loadState();
    if (!valid()) return;
    const targetUnit = (r && r.unitId) || currentUnitId;
    const targetRange = isExcel() ? ((r && r.range) || currentRange) : undefined;
    await loadUnit(targetUnit, targetRange, { remember: true });
    if (!valid()) return;
    const u = unitById(targetUnit);
    status(T.undone(u ? u.label : ''));
  } catch (error) {
    if (!valid()) return;
    status((error && error.message) || P.t.failed, true);
    await loadState().catch(() => {});
    if (valid()) renderAll();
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
