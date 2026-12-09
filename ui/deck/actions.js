// Editing a text box, undo, download, and the AI requests (ask, cancel, apply, discard, poll).
// Part of the presentation editor: scripts/build.cjs joins ui/deck/*.js into one function, so
// these files share their variables.

// ------------------------------------------------------------------ editing a text box

async function editShape(shapeId) {
  const meta = current();
  const model = meta && models.get(meta.slideId);
  const shape = model && model.shapes.find((s) => s.id === shapeId);
  if (!shape) return;
  selectedShape = shapeId;
  selection = null;
  renderSlide(meta.slideId);
  const name = shapeLabel(shape);
  if (!shape.editable || deck.readOnly) {
    status(deck.readOnly ? T.readOnly : T.locked[shape.reason] || T.locked.special);
    return;
  }
  const body = h('div', { class: 'sbody', contenteditable: 'true', spellcheck: 'false', role: 'textbox', 'aria-multiline': 'true', 'aria-label': name });
  fillBody(body, original(shape), shape.paragraphs.map((p) => p.level));
  body.addEventListener('beforeinput', (e) => { if (/^format/.test(e.inputType)) e.preventDefault(); });
  body.addEventListener('paste', (e) => {
    e.preventDefault();
    document.execCommand('insertText', false, (e.clipboardData && e.clipboardData.getData('text/plain')) || '');
  });
  const saveBtn = h('button', { type: 'button', class: 'primary', text: T.save, disabled: true });
  const cancelBtn = h('button', { type: 'button', text: T.cancel, 'data-cancel': '', onclick: closeDialog });
  const askBtn = !deck.remote ? h('button', {
    type: 'button', class: 'ghost push-left',
    onclick: () => { closeDialog(); openPop(meta.slideId, shapeId, 'chat'); },
  }, iconEl('btnSpark'), T.menuAsk) : null;
  body.addEventListener('input', () => {
    const unchanged = same(readBody(body), original(shape));
    saveBtn.disabled = unchanged;
    if (askBtn) askBtn.disabled = !unchanged;
  });
  body.addEventListener('keydown', (e) => {
    if ((e.metaKey || e.ctrlKey) && (e.key === 'Enter' || e.key.toLowerCase() === 's')) { e.preventDefault(); saveBtn.click(); }
  });
  saveBtn.addEventListener('click', async () => {
    const paragraphs = readBody(body);
    if (same(paragraphs, original(shape))) { closeDialog(); return; }
    saveBtn.disabled = true;
    cancelBtn.disabled = true;
    await saveShape(meta.slideId, model.version, shapeId, paragraphs);
  });
  showDialog([
    h('p', { class: 't', text: T.editTitle(meta.number, name) }),
    body,
    shape.fixedParagraphs ? h('p', { class: 'scope', text: T.fixedParas }) : null,
    h('div', { class: 'actions' }, askBtn, cancelBtn, saveBtn),
  ]);
  dialog.classList.add('wide');
  body.focus();
  const range = document.createRange();
  range.selectNodeContents(body);
  range.collapse(false);
  const sel = getSelection();
  sel.removeAllRanges();
  sel.addRange(range);
}

async function saveShape(slideId, baseVersion, shapeId, paragraphs) {
  status(T.saving, false, null, 0);
  try {
    const r = await P.ask('deck-save', { docId: deckId(), slideId, baseVersion, changes: [{ shapeId, paragraphs }] });
    closeDialog();
    await loadState();
    renderList();
    await setCurrent(slideId, {});
    status(T.saved(r.editing || ''));
  } catch (error) {
    closeDialog();
    if (error.code === 'VERSION_CONFLICT') {
      await reload();
      await dialogAsk(T.conflictTitle, T.conflictBody, [{ label: T.ok, value: 'ok', primary: true }]);
    } else status(error.message || P.t.failed, true);
  }
}

// Remember the text the user selects while editing a box (for "Ask AI").
document.addEventListener('selectionchange', () => {
  if (!active || modal.hidden) return;
  const sel = window.getSelection();
  if (!sel || sel.isCollapsed || !sel.rangeCount) return;
  const node = sel.anchorNode && (sel.anchorNode.nodeType === 1 ? sel.anchorNode : sel.anchorNode.parentElement);
  if (!node || !node.closest || !node.closest('#dialog .sbody')) return;
  const text = sel.toString().trim();
  if (text && selectedShape) selection = { shapeId: selectedShape, text: text.slice(0, 2000) };
});

async function undo() {
  if (!deck || deck.readOnly || !deck.undo) return;
  try {
    const r = await P.ask('deck-undo', { docId: deckId(), ...(deck.remote ? { undoId: deck.undo.id } : {}) });
    await loadState();
    renderList();
    await setCurrent(r.slideId, { scroll: r.slideId !== currentId });
    status(T.undone(r.slideNumber));
  } catch (error) { status(error.message || P.t.failed, true); }
}

async function exportDeck() {
  try {
    let offset = 0; const parts = []; let info = null;
    status(T.exporting((deck && deck.editing) || (deck && deck.path) || ''), false, null, 0);
    do {
      const r = await P.ask('deck-export', { docId: deckId(), offset });
      info = info || r;
      const bin = atob(r.data); const bytes = new Uint8Array(bin.length);
      for (let i = 0; i < bin.length; i++) bytes[i] = bin.charCodeAt(i);
      parts.push(bytes);
      offset = r.next;
    } while (offset);
    const mime = 'application/vnd.openxmlformats-officedocument.presentationml.presentation';
    // The Office page is an MCP App: Cindy saves the file through its own save dialog.
    if (P.embed && P.embed.download) {
      let bin = '';
      for (const part of parts) for (let i = 0; i < part.length; i += 0x8000) bin += String.fromCharCode.apply(null, part.subarray(i, i + 0x8000));
      const saved = await P.embed.download(info.name, btoa(bin), mime);
      status(saved ? T.exported(info.name, info.path) : T.exportNoDownload(info.path));
      return;
    }
    const blob = new Blob(parts, { type: mime });
    const url = URL.createObjectURL(blob);
    const a = h('a', { href: url, download: info.name });
    document.body.append(a);
    try { a.click(); status(T.exported(info.name, info.path)); } catch { status(T.exportNoDownload(info.path)); }
    a.remove();
    setTimeout(() => URL.revokeObjectURL(url), 60000);
  } catch (error) { status(error.message || P.t.failed, true); }
}

// ------------------------------------------------------------------ AI requests

function startAsk() {
  const meta = current();
  const model = meta && models.get(meta.slideId);
  if (!meta || !model) return;
  composer = { slideId: meta.slideId, slideNumber: meta.number, baseVersion: model.version, text: composer ? composer.text : '', selection: currentSelection() };
  renderPanel();
  const area = editor.querySelector('textarea[data-role="ask"]');
  if (area) area.focus();
}

function currentSelection() {
  if (selection && selection.text) return { shapeId: selection.shapeId, text: selection.text };
  if (selectedShape) return { shapeId: selectedShape };
  return null;
}

async function sendAsk(button) {
  const text = (composer.text || '').trim();
  if (!text) return;
  button.disabled = true;
  status(T.sending, false, null, 0);
  try {
    const r = await P.ask('deck-ask', {
      docId: deckId(), slideId: composer.slideId, baseVersion: composer.baseVersion, instruction: text,
      selection: composer.selection || undefined, replaces: composer.replaces,
    });
    composer = null;
    status('');
    if (!r.sent && r.fallback) {
      fallback = { requestId: r.request.requestId, text: r.fallback.text, reason: r.fallback.reason };
      copyText(fallback.text);
    }
    focusRequest = r.request.requestId;
    await loadState();
    renderAll();
    schedulePoll();
  } catch (error) {
    button.disabled = false;
    if (error.code === 'VERSION_CONFLICT') { status(error.message, true); composer = null; await reload(); }
    else status(error.message || P.t.failed, true);
  }
}

async function copyText(text) {
  try { await navigator.clipboard.writeText(text); status(T.copied); return true; } catch { status(T.copyFailed); return false; }
}

async function cancelRequest(r) {
  try { await P.ask('deck-cancel', { docId: deckId(), requestId: r.requestId }); } catch (error) { status(error.message, true); }
  if (fallback && fallback.requestId === r.requestId) fallback = null;
  await loadState().catch(() => {});
  renderAll();
}

async function resolve(r, action, button) {
  if (button) button.disabled = true;
  if (action === 'apply') status(T.applying, false, null, 0);
  try {
    await P.ask('deck-resolve', { docId: deckId(), requestId: r.requestId, action });
    afterImages.delete(r.requestId);
    await loadState();
    renderAll();
    if (action === 'apply') {
      await setCurrent(r.slideId, { scroll: r.slideId !== currentId });
      status(T.applied(r.slideNumber), false, deck.undo ? { label: T.undo, run: undo } : null);
    } else {
      status(T.discarded);
    }
  } catch (error) {
    if (button) button.disabled = false;
    await loadState().catch(() => {});
    renderAll();
    status(error.message || P.t.failed, true);
  }
}

async function regenerate(r) {
  if (currentId !== r.slideId) await setCurrent(r.slideId, { scroll: true });
  const meta = current();
  const model = meta && await modelOf(meta.slideId, false).catch(() => null);
  if (!model) return;
  composer = { slideId: meta.slideId, slideNumber: meta.number, baseVersion: model.version, text: r.instruction, selection: r.selection, replaces: r.requestId };
  if (!r.instruction) { renderPanel(); return; }
  await sendAsk(h('button'));
}

async function loadAfter(r) {
  if (afterImages.get(r.requestId)) return;
  afterImages.set(r.requestId, { state: 'loading' });
  try {
    const out = await P.ask('deck-proposal-preview', { docId: deckId(), requestId: r.requestId });
    afterImages.set(r.requestId, { state: 'done', src: `data:${out.image.mimeType};base64,${out.image.data}` });
  } catch (error) {
    afterImages.set(r.requestId, { state: 'failed', message: error.message });
  }
  if (active) renderPanel();
}

function refreshVisible() {
  if (active && deck && P.embed?.kind === 'sidebar' && document.visibilityState === 'visible') pollNow();
}
document.addEventListener('visibilitychange', refreshVisible);
window.addEventListener('focus', refreshVisible);

function schedulePoll() {
  clearTimeout(pollTimer);
  if (!active || !deck || P.embed?.kind !== 'sidebar' || document.visibilityState !== 'visible' ||
      !deck.requests.some((r) => r.status === 'waiting' && !['ended', 'failed', 'interrupted', 'withdrawn'].includes(phaseOf(r)))) return;
  pollTimer = setTimeout(pollNow, 4000);
}

async function pollNow() {
  clearTimeout(pollTimer);
  if (!active || !deck) return;
  if (document.visibilityState !== 'visible') { schedulePoll(); return; }
  const seen = () => JSON.stringify([deck.readOnly, deck.requests.map((r) => [r.requestId, r.status, phaseOf(r), r.progress && r.progress.since])]);
  const before = seen();
  await loadState().catch(() => {});
  if (!active || !deck) return;
  if (seen() !== before) renderAll();
  else refreshProgressLabels();
  schedulePoll();
}
