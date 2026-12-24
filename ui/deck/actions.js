// Editing a text box, undo, download, and the AI requests (ask, cancel, apply, discard, poll).
// Part of the presentation editor: scripts/build.cjs joins ui/deck/*.js into one function, so
// these files share their variables.

// ------------------------------------------------------------------ editing a text box

const DECK_FONTS = [
  '微软雅黑', '苹方', '宋体', '黑体', '楷体', '仿宋',
  'Calibri', 'Arial', 'Times New Roman', 'Georgia', 'Helvetica', 'Cambria', 'Consolas', 'Courier New',
];
const DECK_SIZES = [8, 9, 10, 10.5, 11, 12, 14, 16, 18, 20, 24, 28, 32, 36, 40, 44, 48, 54, 60, 66, 72, 80, 88, 96];
const DECK_ZH_SIZE_LABELS = { 42: '初号', 36: '小初', 26: '一号', 24: '小一', 22: '二号', 18: '小二', 16: '三号', 15: '小三', 14: '四号', 12: '小四', 10.5: '五号', 9: '小五' };
let activeDeckFmt = null;
let shapeDraft = null;

function deckFontFamily(name) {
  if (!name) return '';
  const safe = String(name).replace(/["\\]/g, '');
  if (/[\u4e00-\u9fff]/.test(safe) || /Microsoft YaHei|SimSun|SimHei|PingFang|KaiTi|FangSong/i.test(safe)) {
    return `"${safe}", "PingFang SC", "Microsoft YaHei", sans-serif`;
  }
  return `"${safe}", -apple-system, BlinkMacSystemFont, "Segoe UI", sans-serif`;
}

function deckStepSize(cur, dir) {
  const n = Number(cur) || 18;
  if (dir > 0) {
    const next = DECK_SIZES.find((s) => s > n + 0.05);
    return next || Math.min(144, Math.round(n + 2));
  }
  for (let i = DECK_SIZES.length - 1; i >= 0; i--) {
    if (DECK_SIZES[i] < n - 0.05) return DECK_SIZES[i];
  }
  return Math.max(6, Math.round(n - 1));
}

function deckFormatSizeLabel(pt) {
  const num = Number.isInteger(pt) ? String(pt) : String(Math.round(pt * 10) / 10);
  if (P.lang === 'zh' && DECK_ZH_SIZE_LABELS[pt]) return `${num} (${DECK_ZH_SIZE_LABELS[pt]})`;
  return num;
}

async function editShape(shapeId) {
  const meta = current();
  const model = meta && models.get(meta.slideId);
  const shape = model && model.shapes.find((s) => s.id === shapeId);
  if (!shape) return;
  P.embed?.changed?.();
  selectedShape = shapeId;
  selection = null;
  renderSlide(meta.slideId);
  const name = shapeLabel(shape);
  if (!shape.editable || deck.readOnly) {
    status(deck.readOnly ? T.readOnly : T.locked[shape.reason] || T.locked.special);
    return;
  }
  let savedText = original(shape), savedVersion = model.version;
  let autoTimer, writing = false, composing = false;
  const baseStyle = (shape.style && typeof shape.style === 'object') ? { ...shape.style } : {};
  const stylePatch = {};
  const effectiveStyle = () => ({ ...baseStyle, ...stylePatch });
  const cleanStyleOut = () => {
    const out = {};
    for (const key of ['b', 'i', 'u', 'sz', 'f']) {
      if (!(key in stylePatch)) continue;
      const val = stylePatch[key];
      const base = baseStyle[key];
      const sameVal = key === 'b' || key === 'i' || key === 'u'
        ? Boolean(val) === Boolean(base)
        : val === base;
      if (!sameVal) out[key] = val;
    }
    return Object.keys(out).length ? out : null;
  };

  const body = h('div', { class: 'sbody', contenteditable: 'true', spellcheck: 'false', role: 'textbox', 'aria-multiline': 'true', 'aria-label': name });
  fillBody(body, original(shape), shape.paragraphs.map((p) => p.level));
  body.addEventListener('beforeinput', (e) => { if (/^format/.test(e.inputType)) e.preventDefault(); });
  body.addEventListener('paste', (e) => {
    e.preventDefault();
    document.execCommand('insertText', false, (e.clipboardData && e.clipboardData.getData('text/plain')) || '');
  });
  const saveBtn = h('button', { type: 'button', class: 'primary', 'data-role': 'deck-save', title: `${T.save} (${SAVE_SHORTCUT})`, text: T.save, disabled: true });
  const cancelBtn = h('button', { type: 'button', text: T.cancel, 'data-cancel': '', onclick: () => { activeDeckFmt = null; closeDialog(); } });
  const askBtn = !deckAiOff() ? h('button', {
    type: 'button', class: 'ghost push-left',
    onclick: () => { activeDeckFmt = null; closeDialog(); openPop(meta.slideId, shapeId, 'chat'); },
  }, iconEl('btnSpark'), T.menuAsk) : null;

  const syncDirty = () => {
    const unchanged = same(readBody(body), savedText) && !cleanStyleOut();
    saveBtn.disabled = writing || unchanged;
    if (askBtn) askBtn.disabled = writing || !unchanged;
    if (deck?.shared && savedVersion !== model.version) cancelBtn.textContent = unchanged
      ? (P.lang === 'zh' ? '完成' : 'Done') : (P.lang === 'zh' ? '放弃未保存修改' : 'Discard unsaved edits');
    return !unchanged;
  };
  function queueShapeSave() {
    clearTimeout(autoTimer);
    if (!deck?.shared || composing || writing || !body.isConnected || !syncDirty()) return;
    autoTimer = setTimeout(async () => {
      if (!body.isConnected || writing || composing || deck?.readOnly || !syncDirty()) return;
      const paragraphs = readBody(body), style = cleanStyleOut();
      const change = { shapeId, paragraphs, ...(style ? { style } : {}) };
      writing = cancelBtn.disabled = true;
      syncDirty();
      status(T.saving, false, null, 0);
      let saved = false;
      try {
        const result = await P.ask('deck-save', { docId: deckId(), slideId: meta.slideId, baseVersion: savedVersion, changes: [change] });
        if (!body.isConnected) return;
        savedVersion = result.version;
        savedText = paragraphs;
        Object.assign(baseStyle, style);
        saved = true;
        status(T.saved(deck.saveTo?.name || result.editing));
        await reload();
      } catch (error) {
        if (body.isConnected) status(error.message || P.t.failed, true);
      } finally {
        writing = cancelBtn.disabled = false;
        if (body.isConnected && syncDirty() && saved) queueShapeSave();
      }
    }, 900);
  }
  body.addEventListener('compositionstart', () => { composing = true; clearTimeout(autoTimer); });
  body.addEventListener('compositionend', () => { composing = false; queueShapeSave(); });

  // Formatting bar (font family, size, A+/A-, bold, italic, underline).
  const fontSel = h('select', { class: 'dfmt-font', title: T.fmtFont, 'aria-label': T.fmtFont });
  const sizeSel = h('select', { class: 'dfmt-size', title: T.fmtSize, 'aria-label': T.fmtSize });
  const growBtn = h('button', { type: 'button', class: 'dfmt-btn dfmt-sz', title: `${T.fmtGrow} (${MOD_KEY}Shift+> / ${MOD_KEY}])`, text: 'A+' });
  const shrinkBtn = h('button', { type: 'button', class: 'dfmt-btn dfmt-sz', title: `${T.fmtShrink} (${MOD_KEY}Shift+< / ${MOD_KEY}[)`, text: 'A-' });
  const boldBtn = h('button', { type: 'button', class: 'dfmt-btn dfmt-b', title: `${T.fmtBold} (${MOD_KEY}B)`, text: 'B' });
  const italicBtn = h('button', { type: 'button', class: 'dfmt-btn dfmt-i', title: `${T.fmtItalic} (${MOD_KEY}I)`, text: 'I' });
  const underlineBtn = h('button', { type: 'button', class: 'dfmt-btn dfmt-u', title: `${T.fmtUnderline} (${MOD_KEY}U)`, text: 'U' });

  const syncFmtUi = () => {
    const cur = effectiveStyle();
    // Apply live visual preview to the editor body.
    body.style.fontWeight = cur.b ? '700' : '';
    body.style.fontStyle = cur.i ? 'italic' : '';
    body.style.textDecoration = cur.u ? 'underline' : '';
    body.style.fontFamily = cur.f ? deckFontFamily(cur.f) : '';
    if (cur.sz) {
      body.style.fontSize = `${Math.min(28, Math.max(11, Math.round(cur.sz * 0.85 * 10) / 10))}px`;
    } else {
      body.style.fontSize = '';
    }
    // Sync font select
    const fonts = cur.f && !DECK_FONTS.includes(cur.f) ? [cur.f, ...DECK_FONTS] : DECK_FONTS;
    fontSel.replaceChildren(
      h('option', { value: '', text: T.fmtDefaultFont }),
      ...fonts.map((name) => h('option', { value: name, text: name })),
    );
    fontSel.value = cur.f || '';
    // Sync size select
    const sizes = cur.sz && !DECK_SIZES.includes(cur.sz) ? [cur.sz, ...DECK_SIZES].sort((a, b) => a - b) : DECK_SIZES;
    sizeSel.replaceChildren(
      ...(!cur.sz ? [h('option', { value: '', text: '—' })] : []),
      ...sizes.map((pt) => h('option', { value: String(pt), text: deckFormatSizeLabel(pt) })),
    );
    sizeSel.value = cur.sz ? String(cur.sz) : '';
    boldBtn.classList.toggle('is-active', Boolean(cur.b));
    italicBtn.classList.toggle('is-active', Boolean(cur.i));
    underlineBtn.classList.toggle('is-active', Boolean(cur.u));
    boldBtn.setAttribute('aria-pressed', cur.b ? 'true' : 'false');
    italicBtn.setAttribute('aria-pressed', cur.i ? 'true' : 'false');
    underlineBtn.setAttribute('aria-pressed', cur.u ? 'true' : 'false');
  };

  const applyFmt = (action, value) => {
    const cur = effectiveStyle();
    if (action === 'bold') stylePatch.b = !cur.b;
    else if (action === 'italic') stylePatch.i = !cur.i;
    else if (action === 'underline') stylePatch.u = !cur.u;
    else if (action === 'grow') stylePatch.sz = deckStepSize(cur.sz || 18, 1);
    else if (action === 'shrink') stylePatch.sz = deckStepSize(cur.sz || 18, -1);
    else if (action === 'grow1') stylePatch.sz = Math.min(144, Math.round(((cur.sz || 18) + 1) * 10) / 10);
    else if (action === 'shrink1') stylePatch.sz = Math.max(6, Math.round(((cur.sz || 18) - 1) * 10) / 10);
    else if (action === 'size') {
      const sz = Number(value);
      if (Number.isFinite(sz) && sz >= 6 && sz <= 144) stylePatch.sz = Math.round(sz * 10) / 10;
    } else if (action === 'font') {
      const f = String(value || '').trim();
      if (f) stylePatch.f = f;
      else delete stylePatch.f;
    }
    P.embed?.changed?.();
    syncFmtUi();
    syncDirty(); queueShapeSave();
  };

  for (const btn of [growBtn, shrinkBtn, boldBtn, italicBtn, underlineBtn]) {
    btn.addEventListener('mousedown', (e) => e.preventDefault());
  }
  fontSel.addEventListener('change', () => { applyFmt('font', fontSel.value); body.focus(); });
  sizeSel.addEventListener('change', () => { applyFmt('size', sizeSel.value); body.focus(); });
  growBtn.addEventListener('click', () => applyFmt('grow'));
  shrinkBtn.addEventListener('click', () => applyFmt('shrink'));
  boldBtn.addEventListener('click', () => applyFmt('bold'));
  italicBtn.addEventListener('click', () => applyFmt('italic'));
  underlineBtn.addEventListener('click', () => applyFmt('underline'));

  const fmtBar = h('div', { class: 'dfmt', role: 'toolbar', 'aria-label': T.fmtFont },
    fontSel,
    sizeSel,
    growBtn,
    shrinkBtn,
    h('span', { class: 'dfmt-sep', 'aria-hidden': 'true' }),
    boldBtn,
    italicBtn,
    underlineBtn,
  );
  syncFmtUi();

  body.addEventListener('input', () => { P.embed?.changed?.(); syncDirty(); queueShapeSave(); });
  body.addEventListener('keydown', (e) => {
    if (e.isComposing) return;
    if ((e.metaKey || e.ctrlKey) && e.key === 'Enter') { e.preventDefault(); saveBtn.click(); }
  });
  let retry = false;
  let approvedVersion;
  const compare = (latest, version) => {
    dialog.querySelector('.shape-conflict')?.remove();
    const conflict = h('div', { class: 'shape-conflict' },
      h('p', { text: T.cardConflict }),
      h('p', { class: 't', text: T.latest }),
      h('p', { class: 'latest-text', text: original(latest).join('\n') }),
      h('div', { class: 'actions' },
        h('button', { type: 'button', text: T.discardDraft, onclick: () => { closeDialog(); reload(); } }),
        h('button', { type: 'button', text: T.overwrite, onclick: () => {
          approvedVersion = version;
          conflict.remove();
          submit();
        } })),
      h('p', { class: 't', text: T.yourDraft }));
    body.before(conflict);
  };

  const save = async (automatic) => {
    clearTimeout(autoTimer);
    if (writing) return false;
    const paragraphs = readBody(body);
    const styleOut = cleanStyleOut();
    if (same(paragraphs, savedText) && !styleOut) { activeDeckFmt = null; closeDialog(); return; }
    saveBtn.disabled = true;
    cancelBtn.disabled = true;
    activeDeckFmt = null;
    body.inert = fmtBar.inert = true;
    try {
      let version = approvedVersion || savedVersion;
      if (retry && !approvedVersion) {
        const valid = P.guardEdit();
        const latest = await P.ask('deck-slide', { docId: deckId(), slideId: meta.slideId, remember: false });
        if (!valid()) return false;
        const other = latest.shapes.find(s => s.id === shapeId);
        if (!other?.editable) throw new Error(T.cardConflict);
        if (!shape.fingerprint || other.fingerprint !== shape.fingerprint) {
          if (!automatic) compare(other, latest.version);
          status(T.cardConflict, true);
          return false;
        }
        version = latest.version;
      }
      approvedVersion = null;
      const ok = await saveShape(meta.slideId, version, shapeId, paragraphs, styleOut);
      retry = P.embed?.standalone && !ok;
      return ok;
    } catch (error) {
      status(error.message || P.t.failed, true);
      return false;
    } finally {
      if (body.isConnected) {
        body.inert = fmtBar.inert = false;
        activeDeckFmt = { body, applyFmt };
        cancelBtn.disabled = false;
        syncDirty();
        if (!automatic && P.embed?.editing !== false && document.hasFocus()) body.focus();
      }
    }
  };
  const submit = ({ automatic = false } = {}) => P.embed?.standalone
    ? P.embed.trackSave(JSON.stringify([meta.slideId, shapeId, readBody(body), cleanStyleOut()]), () => save(automatic), automatic)
    : save();
  saveBtn.addEventListener('click', submit);
  if (P.embed?.standalone) shapeDraft = {
    body, slideId: meta.slideId, save: submit,
    dirty: () => !same(readBody(body), original(shape)) || Boolean(cleanStyleOut()),
  };
  activeDeckFmt = { body, applyFmt };
  showDialog([
    h('p', { class: 't', text: T.editTitle(meta.number, name) }),
    fmtBar,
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

async function reloadSavedSlide() {
  const valid = P.guardEdit();
  try {
    if (!await loadState() || !valid()) return;
    await modelOf(currentId, false);
    if (!valid()) return;
    els.viewer.inert = editor.inert = false;
    renderAll();
    status(T.saved(deck.editing || ''));
  } catch {
    if (valid()) status(T.reloadFailed, true, { label: P.t.refresh, run: reloadSavedSlide });
  }
}

async function saveShape(slideId, baseVersion, shapeId, paragraphs, style) {
  status(T.saving, false, null, 0);
  try {
    const change = { shapeId, paragraphs };
    if (style && Object.keys(style).length) change.style = style;
    const r = await P.ask('deck-save', { docId: deckId(), slideId, baseVersion, changes: [change] });
    closeDialog();
    if (P.embed?.standalone) {
      P.embed.saved(r.editing || deck.saveTo?.name);
      models.delete(slideId);
      if (P.embed.editing) {
        els.viewer.inert = editor.inert = true;
        await reloadSavedSlide();
      }
      return true;
    }
    await loadState();
    renderList();
    await setCurrent(slideId, {});
    status(T.saved(r.editing || ''));
    return true;
  } catch (error) {
    // A remote write can fail before delivery. Keep the user's text and formatting
    // available for copying or manual retry. Never automatically replay a write.
    if (error.code === 'VERSION_CONFLICT' && !P.embed?.standalone && !deck?.shared) {
      closeDialog();
      await reload();
      await dialogAsk(T.conflictTitle, T.conflictBody, [{ label: T.ok, value: 'ok', primary: true }]);
    } else status(error.message || P.t.failed, true);
    return false;
  }
}

// Global PowerPoint shortcuts: Ctrl/Cmd+S, formatting inside the shape editor, undo, Enter to edit, and slide arrows.
document.addEventListener('keydown', (e) => {
  if (!active || P.embed?.editing === false || els.viewer.inert || document.body.classList.contains('browsing') || e.isComposing) return;
  const mod = (e.metaKey || e.ctrlKey) && !e.altKey;
  if (mod && (e.key === 's' || e.key === 'S')) {
    e.preventDefault();
    e.stopPropagation();
    const saveBtn = !modal.hidden && dialog.querySelector('[data-role="deck-save"]');
    if (saveBtn) {
      if (!saveBtn.disabled) saveBtn.click();
      else status(T.alreadySaved, false, null, 2000);
      return;
    }
    if (deck && deck.readOnly) status(T.readOnly, true);
    else status(T.alreadySaved, false, null, 2000);
    return;
  }
  // Formatting shortcuts inside the shape editor dialog (consistent with PowerPoint).
  if (!modal.hidden && activeDeckFmt && dialog.contains(activeDeckFmt.body) && mod) {
    const lower = e.key.length === 1 ? e.key.toLowerCase() : e.key;
    let action = null;
    if (!e.shiftKey && lower === 'b') action = 'bold';
    else if (!e.shiftKey && lower === 'i') action = 'italic';
    else if (!e.shiftKey && lower === 'u') action = 'underline';
    else if (e.shiftKey && (e.key === '>' || e.code === 'Period')) action = 'grow';
    else if (e.shiftKey && (e.key === '<' || e.code === 'Comma')) action = 'shrink';
    else if (!e.shiftKey && (e.key === ']' || e.code === 'BracketRight')) action = 'grow1';
    else if (!e.shiftKey && (e.key === '[' || e.code === 'BracketLeft')) action = 'shrink1';
    if (action) {
      e.preventDefault();
      e.stopPropagation();
      activeDeckFmt.applyFmt(action);
    }
    return;
  }
  if (!modal.hidden) return;
  const target = e.target;
  const inInput = target && (target.tagName === 'INPUT' || target.tagName === 'TEXTAREA' || target.tagName === 'SELECT' || target.isContentEditable);
  if (inInput) return;
  if (mod && !e.shiftKey && (e.key === 'z' || e.key === 'Z')) {
    if (deck && !deck.readOnly && deck.undo) {
      e.preventDefault();
      e.stopPropagation();
      undo();
    }
    return;
  }
  if (!e.metaKey && !e.ctrlKey && !e.altKey && !e.shiftKey) {
    if (e.key === 'Enter' && selectedShape && (!target || !target.closest('button, a'))) {
      e.preventDefault();
      editShape(selectedShape);
    } else if (e.key === 'ArrowLeft' || e.key === 'PageUp') {
      e.preventDefault();
      hooks.step(-1);
    } else if (e.key === 'ArrowRight' || e.key === 'PageDown') {
      e.preventDefault();
      hooks.step(1);
    }
  }
}, true);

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
  const valid = P.guardEdit(true);
  try {
    const r = await P.ask('deck-undo', { docId: deckId(), undoId: deck.undo.id });
    if (!valid()) return;
    await loadState();
    if (!valid()) return;
    renderList();
    await setCurrent(r.slideId, { scroll: r.slideId !== currentId });
    if (valid()) status(T.undone(r.slideNumber));
  } catch (error) {
    if (valid()) status(error.message || P.t.failed, true);
  }
}

async function exportDeck() {
  const docId = deckId();
  try {
    let offset = 0; const parts = []; let info = null;
    status(T.exporting((deck && deck.editing) || (deck && deck.path) || ''), false, null, 0);
    do {
      const r = await P.ask('deck-export', { docId, offset, ...(info ? { baseVersion: info.version } : {}) });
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
  const valid = P.guardEdit();
  const text = (composer.text || '').trim();
  if (!text) return;
  button.disabled = true;
  status(T.sending, false, null, 0);
  try {
    const r = await P.ask('deck-ask', {
      docId: deckId(), slideId: composer.slideId, baseVersion: composer.baseVersion, instruction: text,
      selection: composer.selection || undefined, replaces: composer.replaces,
    });
    if (!valid()) return;
    composer = null;
    status('');
    if (r.selected) status(P.lang === 'zh' ? '选区已准备好，请在目标伙伴对话说「修改我选好的内容」。' : 'Ask your partner to edit the selected content in their conversation.', false, null, 0);
    if (!r.sent && r.fallback) {
      fallback = { requestId: r.request.requestId, text: r.fallback.text, reason: r.fallback.reason };
      copyText(fallback.text);
    }
    pollStep = 0;
    focusRequest = r.request.requestId;
    await loadState();
    if (!valid()) return;
    renderAll();
    schedulePoll();
  } catch (error) {
    if (!valid()) return;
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
  let saved;
  const valid = P.guardEdit();
  const unchanged = P.guardEdit(true);
  if (button) button.disabled = true;
  if (action === 'apply') status(T.applying, false, null, 0);
  try {
    await P.ask('deck-resolve', { docId: deckId(), requestId: r.requestId, action });
    afterImages.delete(r.requestId);
    if (!valid()) return;
    if (action === 'apply' && deck.shared) {
      saved = T.saved(deck.saveTo?.name || deck.name);
      status(saved);
    }
    await loadState();
    if (!valid()) return;
    renderAll();
    if (action === 'apply') {
      if (!unchanged()) return;
      await setCurrent(r.slideId, { scroll: r.slideId !== currentId });
      if (valid()) status(saved || T.applied(r.slideNumber), false, deck.undo ? { label: T.undo, run: undo } : null);
    } else {
      status(T.discarded);
    }
  } catch (error) {
    if (!valid()) return;
    if (button) button.disabled = false;
    await loadState().catch(() => {});
    if (!valid()) return;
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
  const valid = P.guardEdit();
  const pending = { state: 'loading' };
  afterImages.set(r.requestId, pending);
  try {
    const docId = deckId();
    const src = await P.retryPreview(async () => {
      const out = await P.ask('deck-proposal-preview', { docId, requestId: r.requestId });
      return P.imageSrc(out.image);
    });
    if (!valid()) return;
    afterImages.set(r.requestId, { state: 'done', src });
  } catch (error) {
    if (!valid()) return;
    afterImages.set(r.requestId, { state: 'failed', message: error.message });
  } finally {
    if (afterImages.get(r.requestId) === pending) afterImages.delete(r.requestId);
  }
  if (active) renderPanel();
}

// Only the open editor follows waiting requests.
const pollsRequests = () => P.embed?.editing || P.embed?.kind === 'sidebar' || (P.embed?.kind === 'remote-ppt' && deck?.panelAi === true);

function refreshVisible() {
  if (active && deck && pollsRequests() && document.visibilityState === 'visible') pollNow();
}
document.addEventListener('visibilitychange', refreshVisible);
window.addEventListener('focus', refreshVisible);

let pollStep = 0;
function schedulePoll() {
  clearTimeout(pollTimer);
  if (!active || !deck || !pollsRequests() || document.visibilityState !== 'visible' ||
      !deck.requests.some((r) => r.status === 'waiting' && !['ended', 'failed', 'interrupted', 'withdrawn'].includes(phaseOf(r)))) return;
  pollTimer = setTimeout(pollNow, [2000, 5000, 10000][Math.min(2, pollStep++)]);
}

async function pollNow() {
  clearTimeout(pollTimer);
  if (!active || !deck || !pollsRequests()) return;
  if (document.visibilityState !== 'visible') { schedulePoll(); return; }
  const seen = () => JSON.stringify([deck.readOnly, deck.requests.map((r) => [r.requestId, r.status, phaseOf(r), r.progress && r.progress.since])]);
  const before = seen();
  await loadState().catch(() => {});
  if (!active || !deck) return;
  if (seen() !== before) renderAll();
  else refreshProgressLabels();
  schedulePoll();
}
