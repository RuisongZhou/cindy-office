// Reading and writing through the logic page: load, save (and its conflicts), revert, undo, download.
// Part of the Word and Excel editor: scripts/build.cjs joins ui/doc/*.js into one function, so
// these files share their variables.

// Keep the active input and selection in place while the other computer writes the file.
let autoTimer, composing = false, autoWrite;
function queuePartnerSave() {
  clearTimeout(autoTimer);
  if (!active || !isShared() || composing || !isWritable()) return;
  const unit = currentUnit;
  autoTimer = setTimeout(() => {
    if (unit === currentUnit && !saving && !undoing && !loadingUnit && !modalOpenByUs &&
        !externalChanged && !composing && dirtyItemCount()) saveEdits({ automatic: true });
  }, 900);
}
root.addEventListener('compositionstart', () => { composing = true; clearTimeout(autoTimer); });
root.addEventListener('compositionend', () => { composing = false; queuePartnerSave(); });

async function savePartnerEdits(target, unit, edits) {
  const sent = edits.map(edit => ({ edit, runs: isWord() && currentRunsOf(itemById(edit.id)), format: formatDrafts.get(edit.id) }));
  saving = true;
  renderToolbar(); P.renderChrome();
  status(T.saving, false, null, 0);
  try {
    const result = await sendEdits(target, unit, edits);
    if (!active || currentUnit !== unit || docIdOf() !== target.docId) return true;
    unit.version = docState.version = result.version;
    if (result.undo) docState.undo = { id: result.undo, unitId: unit.id };
    docState.editing = result.editing;
    if (docState.saveTo) docState.saveTo.exists = true;
    for (const { edit, runs, format } of sent) {
      const { id, value, style } = edit;
      const item = itemById(id);
      // Read before changing the baseline. The user may have typed the old value again.
      const now = valueOf(id);
      if (runs) item.savedRuns = runs;
      if (style) item.savedStyle = { ...item.savedStyle, ...style };
      if (isExcel() && item.look && item.value !== value) { delete item.look.d; delete item.look.r; }
      item.value = value;
      if (now === value) drafts.delete(id);
      else drafts.set(id, now);
      if (formatDrafts.get(id) === format) formatDrafts.delete(id);
      if (cellStyleDrafts.get(id) === style) cellStyleDrafts.delete(id);
    }
    syncWorkspaceMarks(); syncAiDraftHint();
    if (dirtyItemCount()) { queuePartnerSave(); status(T.unsaved(dirtyItemCount())); }
    else status(T.saved(docState.saveTo?.name || result.editing));
    return true;
  } catch (error) {
    clearTimeout(autoTimer);
    if (currentUnit === unit) {
      if (error.code === 'VERSION_CONFLICT') { externalChanged = true; renderBanners(); }
      status(error.message || P.t.failed, true);
    }
    return false;
  } finally {
    saving = false;
    autoWrite = null;
    if (active) { renderToolbar(); P.renderChrome(); }
  }
}

// ------------------------------------------------------------------ Draft protection
async function confirmDiscardDrafts(options) {
  if (autoWrite && !await autoWrite) return false;
  if (saving || undoing) return false;
  const opts = options || {};
  if (autoTimer && isShared() && dirtyItemCount() && !externalChanged && !composing && opts.allowSave !== false && isWritable()) {
    if (await saveEdits({ automatic: true })) return dirtyItemCount() === 0;
  }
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
  docState = next.kind === 'word' ? wholeDocument(next) : next;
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

/** Word shows every page view of the document together, as one unit. */
function wholeDocument(state) {
  const id = state.units[0] ? state.units[0].id : 'w1';
  return { ...state, sections: state.sections || state.units, views: state.units, units: [{ id, label: T.wholeDoc }], lastUnitId: id };
}

/** Put the page views of a document together: their formatting tables are numbered per view. */
function joinViews(models) {
  const [first] = models;
  if (models.length === 1 || !models.every((m) => m.look)) {
    return { ...first, items: models.flatMap((m) => m.items), units: models.flatMap((m) => m.units || []) };
  }
  const runs = [];
  const paras = [];
  const sections = new Map();
  const items = [];
  for (const model of models) {
    const runAt = runs.length;
    const paraAt = paras.length;
    runs.push(...model.look.runs);
    paras.push(...model.look.paras.map((p) => ({ ...p, m: p.m + runAt })));
    for (const section of model.look.sections || []) sections.set(section.at, section);
    for (const item of model.items) {
      const { look } = item;
      items.push(!look ? item : { ...item, look: {
        ...look, p: look.p + paraAt,
        ...(look.l ? { l: { ...look.l, s: look.l.s + runAt } } : {}),
        ...(look.r ? { r: look.r.map((r) => (r.s === undefined ? r : { ...r, s: r.s + runAt })) } : {}),
      } });
    }
  }
  return { ...first, items, units: models.flatMap((m) => m.units || []), look: {
    ...first.look, runs, paras, tables: Object.assign({}, ...models.map((m) => m.look.tables)),
    ...(sections.size ? { sections: [...sections.values()].sort((a, b) => a.at - b.at) } : {}),
  } };
}

/** The shown Excel range, or the whole Word document read view by view from one version of the file. */
async function readUnit(docId, unitId, range, remember) {
  const ask = (id, keep) => P.ask('doc-unit', { docId, unitId: id, ...(range ? { range } : {}), remember: Boolean(keep) });
  if (!isWord()) return ask(unitId, remember);
  for (let attempt = 0; ; attempt++) {
    const views = (docState && docState.views) || [];
    const number = (id) => Number(String(id).slice(1));
    // Remembering names the section wanted, in the view that holds it.
    const holder = views.findLast((v) => number(v.id) <= number(unitId));
    const read = (view) => (remember && view === holder ? ask(unitId, true) : ask(view.id, false));
    if (!views.length) return ask(unitId, remember);
    const models = [await read(views[0])];
    if (isShared()) for (const view of views.slice(1)) models.push(await read(view));
    else models.push(...await Promise.all(views.slice(1).map(read)));
    const whole = models.every((m) => m.version === models[0].version)
      && models.reduce((n, m) => n + m.items.length, 0) === (models[0].paragraphCount ?? models[0].items.length);
    if (whole) return joinViews(models);
    // Saved elsewhere while it was read: start over from the current list of views.
    if (attempt === 2) throw new Error(P.t.failed);
    if (docIdOf() !== docId || !await loadState(docId)) return null;
  }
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
  // A Word document stays on screen while it reloads, so the reader keeps their place.
  if (!currentUnit || !(P.embed?.standalone || isWord())) renderWorkspaceLoading();
  P.renderChrome();

  try {
    const model = options.model || await readUnit(id, targetUnit, targetRange, options.remember);
    if (!model || !active || !valid() || mine !== unitSeq || docIdOf() !== id) return false;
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

function sendEdits(target, unit, edits) {
  return P.ask('doc-save', { ...target, baseVersion: unit.version, edits });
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
  const background = opts.automatic && isShared();
  clearTimeout(autoTimer); autoTimer = null;
  if (!background) commitActiveCellEdit(false);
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
  if (background) return autoWrite = savePartnerEdits(target, currentUnit, edits);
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
    const result = await sendEdits(target, original, edits);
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
  const model = await readUnit(docIdOf(), currentUnitId, isExcel() ? currentRange : undefined, false).catch(() => null);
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
    status(T.undone(isWord() ? scopeText(targetUnit) : u ? u.label : ''));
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
