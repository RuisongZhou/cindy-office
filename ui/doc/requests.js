// AI requests (ask, cancel, apply, discard, follow up) and polling for changes.
// Part of the Word and Excel editor: scripts/build.cjs joins ui/doc/*.js into one function, so
// these files share their variables.

// ------------------------------------------------------------------ AI requests
function openComposer(overrideTargetId) {
  if (!canAsk() || !currentUnit) return;
  let targetId = overrideTargetId !== undefined ? overrideTargetId : activeTargetId();
  if (targetId) {
    const it = itemById(targetId);
    if (!it || !it.editable) targetId = null;
  }
  composer = {
    text: (composer && composer.text) || '',
    targetId: targetId || null,
  };
  renderAiDock();
  const area = aiEl.querySelector('.de-ask-area');
  if (area) {
    area.focus();
    autoGrow(area, 140);
  }
}

async function sendAsk(custom) {
  if (!active || !currentUnit || asking) return;
  const instruction = String((custom ? custom.instruction : composer && composer.text) || '').trim();
  if (!instruction) return;
  if (dirtyItemCount() && !await saveEdits()) return;
  const targetId = custom ? (custom.targetId || null) : (composer && composer.targetId) || null;
  const validTarget = targetId && itemById(targetId) && itemById(targetId).editable ? targetId : null;

  const valid = P.guardEdit();
  asking = true;
  renderAiDock();
  status(T.sending, false, null, 0);
  try {
    const r = await P.ask('doc-ask', {
      docId: docIdOf(),
      // The AI works on one section: the one holding the paragraph (or a <=12x30 Excel range).
      unitId: validTarget ? sectionOf(validTarget) : askScopeId(),
      ...(isExcel() ? { range: excelAiRange(validTarget || selectedId) } : {}),
      baseVersion: currentUnit.version,
      instruction,
      ...(validTarget ? { targetId: validTarget } : {}),
    });
    if (!valid()) return;
    if (!custom) composer = null;
    status('');
    if (r.selected) status(P.lang === 'zh' ? '选区已准备好，请在目标伙伴对话说「修改我选好的内容」。' : 'Ask your partner to edit the selected content in their conversation.', false, null, 0);
    if (!r.sent && r.fallback) {
      fallbacks.set(r.request.requestId, { text: r.fallback.text, reason: r.fallback.reason });
      copyText(r.fallback.text);
    }
    pollStep = 0;
    focusRequestId = r.request.requestId;
    await loadState();
    if (!valid()) return;
    renderAll();
    schedulePoll();
  } catch (error) {
    if (!valid()) return;
    if (error && error.code === 'VERSION_CONFLICT') {
      status(error.message, true);
      if (!dirtyItemCount()) {
        await loadState().catch(() => {});
        if (!valid() || dirtyItemCount()) return;
        await loadUnit(currentUnitId, isExcel() ? currentRange : undefined, { remember: false });
      } else {
        externalChanged = true;
        renderBanners();
      }
    } else {
      status((error && error.message) || P.t.failed, true);
    }
  } finally {
    asking = false;
    if (active) renderAiDock();
  }
}

async function cancelRequest(r) {
  try {
    await P.ask('doc-cancel', { docId: docIdOf(), requestId: r.requestId });
  } catch (error) {
    status((error && error.message) || P.t.failed, true);
  }
  fallbacks.delete(r.requestId);
  await loadState().catch(() => {});
  renderAll();
}

async function resolveRequest(r, action) {
  if (resolvingIds.has(r.requestId) || saving) return;
  if (action === 'apply') {
    if (!isWritable()) {
      status(T.readOnly, true);
      return;
    }
    if (dirtyItemCount() > 0) {
      const ok = await confirmDiscardDrafts({
        allowSave: false,
        title: T.applyDirtyTitle,
        body: T.applyDirtyBody(dirtyItemCount()),
        discardLabel: T.applyAnyway,
      });
      if (!ok) return;
    }
  }
  const valid = P.guardEdit();
  const unchanged = P.guardEdit(true);
  const applying = action === 'apply' && isShared();
  if (applying) root.inert = true;
  let saved;
  resolvingIds.add(r.requestId);
  renderAiDock();
  if (action === 'apply') status(T.applying, false, null, 0);
  try {
    await P.ask('doc-resolve', { docId: docIdOf(), requestId: r.requestId, action });
    if (!valid()) return;
    if (applying) {
      saved = T.saved(docState.saveTo?.name || docState.name);
      status(saved);
    }
    fallbacks.delete(r.requestId);
    await loadState();
    if (!valid()) return;
    if (action === 'apply') {
      if (!unchanged()) {
        externalChanged = true;
        renderAll();
        status(T.externalDirty);
        return;
      }
      clearAllDrafts();
      const targetRange = isExcel() ? (rangeContains(currentRange, r.range) ? currentRange : (r.range || currentRange)) : undefined;
      await loadUnit(r.unitId, targetRange, { remember: true });
      if (!valid()) return;
      status(saved || T.applied(scopeText(r.unitId, r.range)), false, docState && docState.undo ? { label: T.undo, run: undo } : null);
    } else {
      renderAll();
      status(T.discarded);
    }
  } catch (error) {
    if (!valid()) return;
    await loadState().catch(() => {});
    if (!valid()) return;
    renderAll();
    status(saved ? saved + ' · ' + T.reloadFailed : (error && error.message) || P.t.failed, true);
  } finally {
    if (applying) root.inert = false;
    resolvingIds.delete(r.requestId);
    if (active) renderAiDock();
  }
}

async function regenerateRequest(r) {
  if (!isWritable()) return;
  if (!await confirmDiscardDrafts()) return;
  const targetRange = isExcel() ? (r.range || DEFAULT_RANGE) : undefined;
  if (!coversUnit(r.unitId) || (isExcel() && targetRange && currentRange !== targetRange)) {
    const ok = await loadUnit(r.unitId, targetRange, { remember: true });
    if (!ok) return;
  } else {
    await loadUnit(currentUnitId, targetRange, { remember: false });
  }
  if (!r.instruction) {
    openComposer(r.targetId || null);
    return;
  }
  await sendAsk({ instruction: r.instruction, targetId: r.targetId });
}

async function jumpToRequest(r) {
  if (!r) return;
  focusRequestId = r.requestId;
  const sameUnit = coversUnit(r.unitId);
  const sameRange = !isExcel() || !r.range || (currentUnit && currentUnit.range && rangeContains(currentUnit.range, r.range));
  if (!sameUnit || !sameRange) {
    if (!await confirmDiscardDrafts()) return;
    await loadUnit(r.unitId, isExcel() ? (r.range || DEFAULT_RANGE) : undefined, { remember: true, focusId: r.targetId });
  } else if (r.targetId) {
    focusItem(r.targetId);
  }
  renderAiDock();
}

// ------------------------------------------------------------------ Polling
function stateSignature(s) {
  if (!s) return '';
  return JSON.stringify([
    s.readOnly,
    s.editing,
    s.undo && s.undo.unitId,
    (s.units || []).map((u) => [u.id, u.label]),
    (s.requests || []).map((r) => [
      r.requestId, r.status, r.conflict, r.unitId, r.range,
      phaseOf(r), r.progress && r.progress.since, r.progress && r.progress.read,
    ]),
  ]);
}

let pollStep = 0;
function schedulePoll() {
  clearTimeout(pollTimer);
  if (!active || P.embed?.editing === false || !docState || document.visibilityState !== 'visible' ||
      !(docState.requests || []).some((r) => r.status === 'waiting' && !isStuckPhase(phaseOf(r)))) return;
  pollTimer = setTimeout(pollNow, [2000, 5000, 10000][Math.min(2, pollStep++)]);
}

async function pollNow() {
  clearTimeout(pollTimer);
  if (!active || P.embed?.editing === false || !docState) return;
  if (document.visibilityState !== 'visible') {
    schedulePoll();
    return;
  }
  const before = stateSignature(docState);
  const prevWritable = isWritable();
  await loadState().catch(() => {});
  if (!active) return;
  if (stateSignature(docState) !== before) {
    P.renderChrome();
    renderToolbar();
    renderBanners();
    syncWorkspaceMarks();
    renderAiDock();
    // If readOnly flipped, rebuild workspace inputs to enable/disable cleanly.
    if (isWritable() !== prevWritable && !dirtyItemCount()) {
      renderWorkspace();
      renderExcelBar();
    }
  }
  refreshProgressLabels();
  schedulePoll();
}

function refreshVisible() {
  if (active && P.embed?.editing !== false && document.visibilityState === 'visible') pollNow();
}
document.addEventListener('visibilitychange', refreshVisible);
window.addEventListener('focus', refreshVisible);
