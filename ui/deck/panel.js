// The panel under the slides (requests and proposals), and the hooks task.js calls.
// Part of the presentation editor: scripts/build.cjs joins ui/deck/*.js into one function, so
// these files share their variables.

// ------------------------------------------------------------------ rendering

function renderAll() {
  P.renderChrome();
  renderList();
  renderPanel();
  renderPop();
}

function chrome() {
  syncLang();
  els.meta.textContent = deck && deck.readOnly ? T.readOnly : '';
  els.meta.title = els.meta.textContent;
  // Files shared from another computer are saved there: no line for them.
  P.setSaveLine(deck && deck.saveTo ? { docId: deck.docId, saveTo: deck.saveTo } : null);
  if (deck) {
    const tip = [deck.path, deck.editing ? `→ ${deck.editing}` : ''].filter(Boolean).join(' ');
    if (tip) els.docs.title = tip;
  }
  undoBtn.disabled = !deck || deck.readOnly || !deck.undo || els.viewer.inert;
  exportBtn.disabled = !deck;
  els.refresh.disabled = !deck;
  for (const [el, label] of [[undoBtn, T.undo], [exportBtn, T.export]]) { el.title = label; el.setAttribute('aria-label', label); }
  els.prev.disabled = false; // arrow keys move between slides
  els.next.disabled = false;
  els.empty.hidden = true;
}

function selectionLabel(sel) {
  if (!sel) return '';
  const model = models.get(currentId);
  const shape = model && model.shapes.find((s) => s.id === sel.shapeId);
  if (sel.text) return `“${sel.text.length > 40 ? `${sel.text.slice(0, 40)}…` : sel.text}”`;
  return shape ? T.boxSel(shapeLabel(shape)) : '';
}

/** Bottom bar controls for deck mode: slide indicator on the left, Ask AI next to zoom on the right. */
function renderDeckBar(meta) {
  if (!slideIndEl || !deckAskBtn) return;
  if (!active || !deck || !meta) {
    slideIndEl.hidden = true;
    slideIndEl.textContent = '';
    deckAskBtn.hidden = true;
    return;
  }
  slideIndEl.textContent = T.slideOf(meta.number, deck.slides.length);
  slideIndEl.hidden = false;
  const showAsk = !composer && !deck.readOnly && !deckAiOff();
  deckAskBtn.hidden = !showAsk;
  if (showAsk) {
    deckAskBtn.disabled = els.viewer.inert || !models.get(meta.slideId);
    deckAskBtn.onclick = startAsk;
    if (deckAskBtn.dataset.label !== T.askAi) {
      deckAskBtn.dataset.label = T.askAi;
      deckAskBtn.replaceChildren(iconEl('btnSpark'), T.askAi);
    }
  }
}

/** The panel below the slides: AI composer, requests and proposals (hidden via :empty when idle). */
function renderPanel() {
  if (!active) return;
  syncLang();
  const keepScroll = editor.scrollTop;
  const meta = current();
  renderDeckBar(meta);
  if (!deck || !meta) { editor.replaceChildren(); return; }
  const nodes = [];
  const mine = deck.requests.filter((r) => r.slideId === meta.slideId);
  const others = deck.requests.filter((r) => r.slideId !== meta.slideId);
  if (others.length) {
    nodes.push(h('div', { class: 'banner' }, ...others.slice(0, 3).map((r) => h('span', { class: 'msg' },
      h('span', { text: r.proposal ? T.otherProposal(r.slideNumber) : T.otherWaiting(r.slideNumber) }),
      h('button', { type: 'button', class: 'small', text: T.goSlide, onclick: () => goTo(r.slideId) })))));
  }
  if (composer) nodes.push(renderComposer());
  for (const r of mine) {
    const shapeId = r.selection && r.selection.shapeId && !r.selection.text ? r.selection.shapeId : null;
    if (!shapeId) { nodes.push(r.proposal ? renderProposal(r) : renderWaiting(r)); continue; }
    const model = models.get(r.slideId);
    const shape = model && model.shapes.find((x) => x.id === shapeId);
    const label = shape ? shapeText(shape, 28) || shapeLabel(shape) : (r.selection.shapeName || shapeId);
    const state = r.conflict ? h('span', { class: 'pill bad', text: T.badgeConflict }) : r.proposal ? h('span', { class: 'pill ok', text: T.badgeProposal }) : statusPill(r);
    nodes.push(h('div', { class: 'elrow' }, iconEl('spark'), h('span', { class: 'elname', text: label }), state,
      h('button', { type: 'button', class: 'small ghost', text: T.view, onclick: () => openPop(r.slideId, shapeId, 'chat') })));
  }
  editor.replaceChildren(...nodes);
  editor.scrollTop = keepScroll;
  if (focusRequest) {
    const card = editor.querySelector(`[data-request="${focusRequest}"]`);
    if (card) card.scrollIntoView({ block: 'nearest' });
    focusRequest = null;
  }
}

function renderComposer() {
  const area = h('textarea', { 'data-role': 'ask', placeholder: T.askPlaceholder, rows: '2' });
  area.value = composer.text || '';
  const send = h('button', { type: 'button', class: 'small primary', text: T.send, disabled: !area.value.trim(), onclick: () => sendAsk(send) });
  area.addEventListener('input', () => { composer.text = area.value; send.disabled = !area.value.trim(); autoGrow(area, 160); });
  area.addEventListener('keydown', (e) => {
    if (e.key === 'Enter' && (e.metaKey || e.ctrlKey)) { e.preventDefault(); if (!send.disabled) sendAsk(send); }
    if (e.key === 'Escape') { e.preventDefault(); composer = null; renderPanel(); }
  });
  const chip = composer.selection ? h('span', { class: 'chip' },
    h('span', { text: `${T.selected}: ${selectionLabel(composer.selection)}` }),
    h('button', { type: 'button', title: T.clearSel, 'aria-label': T.clearSel, text: '×', onclick: () => { composer.selection = null; renderPanel(); } })) : null;
  requestAnimationFrame(() => autoGrow(area, 160));
  return h('div', { class: 'card focus' },
    h('div', { class: 'head' }, iconEl('spark'), h('b', { text: T.askTitle(composer.slideNumber) })),
    chip, area,
    h('div', { class: 'actions' }, h('button', { type: 'button', class: 'small ghost', text: T.cancel, onclick: () => { composer = null; renderPanel(); } }), send));
}

function renderWaiting(r, compact) {
  const phase = phaseOf(r);
  const isStuck = stuck(phase);
  const isWaitUser = phase === 'approval' || phase === 'question';
  const liveCls = `live-row${isStuck ? ' bad' : isWaitUser ? ' warn' : ''}`;
  const card = h('div', { class: 'card', 'data-request': r.requestId });
  if (!compact && r.instruction) card.append(h('div', { class: 'summary', text: r.instruction }));
  if (r.selection && !compact) card.append(h('span', { class: 'chip' }, h('span', { text: `${T.selected}: ${selectionLabel(r.selection)}` })));
  if (fallback && fallback.requestId === r.requestId) {
    const box = h('textarea', { readonly: true, rows: '4' });
    box.value = fallback.text;
    card.append(h('div', { class: 'banner fallback' }, h('span', { class: 'msg', text: `${T.manualNote}${fallback.reason ? ` (${fallback.reason})` : ''}` }),
      h('button', { type: 'button', class: 'small', text: T.copyAgain, onclick: () => copyText(fallback.text) })), box);
  } else {
    card.append(h('div', { class: liveCls },
      h('span', { class: 'live-dot', 'aria-hidden': 'true' }),
      h('span', { 'data-progress': r.requestId, text: progressText(r) })));
  }
  if (r.stale) card.append(h('div', { class: 'banner' }, h('span', { class: 'msg', text: T.waitingStale })));
  const again = isStuck && !deck.readOnly && r.instruction
    ? h('button', { type: 'button', class: 'small primary', text: T.askAgain, onclick: () => regenerate(r) }) : null;
  card.append(h('div', { class: 'actions' }, h('button', { type: 'button', class: 'small ghost', text: T.stopWaiting, onclick: () => cancelRequest(r) }), again));
  return card;
}

function renderProposal(r, compact) {
  const p = r.proposal;
  const model = models.get(r.slideId);
  const card = h('div', { class: `card${r.conflict ? '' : ' focus'}`, 'data-request': r.requestId },
    h('div', { class: 'head' }, h('b', { text: compact ? T.badgeProposal : T.proposalFor(r.slideNumber) }), h('span', { class: 'spacer' }),
      r.conflict ? h('span', { class: 'pill bad', text: T.badgeConflict }) : null));
  if (p.summary) card.append(h('div', { class: 'summary', text: p.summary }));
  const diff = h('div', { class: 'diff' });
  for (const c of p.changes) {
    const shape = model && model.shapes.find((s) => s.id === c.shapeId);
    const name = shape ? shapeLabel(shape) : c.name || c.shapeId;
    diff.append(h('div', { class: 'dshape' }, h('div', { class: 'dn', text: name, onclick: () => { selectedShape = c.shapeId; renderSlide(r.slideId); } }),
      ...pairParagraphs(c.before, c.after).map(diffLine)));
  }
  card.append(diff);
  const meta = slideMeta(r.slideId);
  if (meta && meta.page && !r.conflict && !compact) {
    const after = afterImages.get(r.requestId);
    const wrap = h('div', { class: 'afterWrap' });
    if (!after || after.state === 'loading') { wrap.append(h('div', { class: 'after-skel', 'aria-label': T.afterLoading })); loadAfter(r); }
    else if (after.state === 'done') wrap.append(h('img', { class: 'after', src: after.src, alt: T.afterLabel }));
    else wrap.append(h('div', { class: 'wait', text: T.afterFailed }));
    card.append(wrap);
  }
  if (r.conflict) {
    card.append(h('div', { class: 'banner' }, h('span', { class: 'msg', text: T.conflict })));
    card.append(h('div', { class: 'actions' },
      h('button', { type: 'button', class: 'small ghost', text: T.discard, onclick: (e) => resolve(r, 'discard', e.currentTarget) }),
      h('button', { type: 'button', class: 'small primary', text: T.regenerate, onclick: () => regenerate(r) })));
  } else {
    card.append(h('div', { class: 'actions' },
      h('button', { type: 'button', class: 'small ghost', text: T.discard, onclick: (e) => resolve(r, 'discard', e.currentTarget) }),
      h('button', { type: 'button', class: 'small primary', text: T.apply, disabled: deck.readOnly, onclick: (e) => resolve(r, 'apply', e.currentTarget) })));
  }
  return card;
}

P.embedDeck = () => (active ? deck : null);
undoBtn.addEventListener('click', undo);
exportBtn.addEventListener('click', exportDeck);

// ------------------------------------------------------------------ hooks for task.js
Object.assign(hooks, {
  active: () => active,
  cardDraft: () => shapeDraft?.dirty() ? shapeDraft : null,
  cardLocation: () => shapeDraft?.slideId || currentId,
  async resumeCard(slideId) {
    schedulePoll();
    if (!shapeDraft) return els.viewer.inert && reloadSavedSlide();
    const draft = shapeDraft;
    if (!slideId || slideId === draft.slideId || !slideMeta(slideId)) {
      draft.body.focus();
      return;
    }
    // Keep the actual contenteditable and formatting handlers while asking.
    const nodes = [...dialog.childNodes];
    const choice = await dialogAsk(T.unsaved, T.saveBeforeSwitch, [
      { label: T.save, value: 'save', primary: true },
      { label: T.discardDraft, value: 'discard' },
      { label: T.cancel, value: 'stay', cancel: true },
    ]);
    showDialog(nodes);
    dialog.classList.add('wide');
    if (!P.embed.editing || choice === 'stay') return;
    if (choice === 'save' && !await draft.save()) return;
    if (choice === 'discard') closeDialog();
    if (P.embed.editing) await goTo(slideId);
  },
  open: (summary, opts) => openDeck(summary, opts),
  close: closeDeck,
  chrome,
  step,
  select: (value) => goTo(value),
  reload: () => reload(),
  async refreshCard() {
    if (!active) return;
    await loadState();
    thumbnailGeneration++;
    smalls.clear();
    if (!slideMeta(currentId)) currentId = deck.lastSlideId || deck.slides[0]?.slideId;
    renderList();
  },
  // The card's theme or size changed.
  relayout() {
    if (active) renderList();
  },
  // Edits are saved from their own editor, so nothing is left unsaved when switching files.
  leave: () => Promise.resolve(modal.hidden),
  locale: () => { syncLang(); if (active) renderAll(); },
  async fileChanged() {
    if (!active) return;
    await reload();
    status(P.t.updated || T.changedOutside);
  },
  async proposal(m) {
    if (!P.docs.some((d) => d.docId === m.docId)) await P.refreshList().catch(() => {});
    const summary = P.docs.find((d) => d.docId === m.docId);
    focusRequest = m.requestId;
    if (!active || !deck || deck.docId !== m.docId) {
      if (summary && modal.hidden) await openDeck(summary, {});
      return;
    }
    await loadState().catch(() => {});
    renderAll();
    schedulePoll();
  },
});
syncLang();
