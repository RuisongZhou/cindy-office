// The AI collaboration dock: scope, composer, waiting and proposal cards.
// Part of the Word and Excel editor: scripts/build.cjs joins ui/doc/*.js into one function, so
// these files share their variables.

// ------------------------------------------------------------------ AI collaboration dock
function mountAiHead() {
  if (isWord() && docBarAiEl) {
    if (aiHeadEl.parentElement !== docBarAiEl) docBarAiEl.replaceChildren(aiHeadEl);
  } else if (isExcel()) {
    if (docBarAiEl) docBarAiEl.hidden = true;
    if (aiHeadEl.parentElement !== excelFooterEl) excelFooterEl.append(aiHeadEl);
  }
}

function renderAiDock() {
  const off = !active || !docState || aiOff();
  aiEl.hidden = off;
  if (off) {
    aiHeadEl.hidden = true;
    aiHeadEl.replaceChildren();
    if (docBarAiEl) docBarAiEl.hidden = true;
    aiEl.replaceChildren();
    return;
  }
  const keepScroll = aiEl.scrollTop;
  // Preserve composer focus/selection if the user is actively typing in the ask textarea.
  const prevAsk = aiEl.querySelector('.de-ask-area');
  const wasAskFocused = prevAsk && document.activeElement === prevAsk;
  const prevSelStart = wasAskFocused ? prevAsk.selectionStart : null;
  const prevSelEnd = wasAskFocused ? prevAsk.selectionEnd : null;

  mountAiHead();
  const scopeEl = h('div', { class: 'de-ai-scope', 'data-role': 'ai-scope' });
  fillAiScope(scopeEl);

  const askBtn = !composer && isWritable() && currentUnit
    ? h('button', {
      type: 'button',
      class: 'de-btn de-primary',
      disabled: loadingUnit || saving || resolvingIds.size > 0,
      onclick: () => openComposer(),
    }, iconEl('spark'), T.askAi)
    : null;

  const showHead = Boolean(askBtn || scopeEl.childElementCount);
  aiHeadEl.hidden = !showHead;
  aiHeadEl.replaceChildren(scopeEl, ...(askBtn ? [askBtn] : []));
  if (docBarAiEl && isWord()) docBarAiEl.hidden = !showHead;

  const nodes = [];
  if (composer) nodes.push(renderComposer());

  const mine = (docState.requests || []).filter(requestMatchesCurrent);
  if (mine.length) {
    const reqList = h('div', { class: 'de-requests' });
    for (const r of mine) {
      reqList.append(r.proposal ? renderProposalCard(r) : renderWaitingCard(r));
    }
    nodes.push(reqList);
  }

  aiEl.replaceChildren(...nodes);
  aiEl.scrollTop = keepScroll;

  if (wasAskFocused) {
    const nextAsk = aiEl.querySelector('.de-ask-area');
    if (nextAsk) {
      nextAsk.focus();
      try { nextAsk.setSelectionRange(prevSelStart, prevSelEnd); } catch { /* ignore */ }
    }
  }

  if (focusRequestId) {
    const card = aiEl.querySelector(`[data-request="${CSS.escape(focusRequestId)}"]`);
    if (card) card.scrollIntoView({ block: 'nearest' });
    focusRequestId = null;
  }
}

function fillAiScope(container) {
  const tid = !composer && isWritable() ? activeTargetId() : null;
  if (tid) {
    const label = itemLabel(tid);
    container.replaceChildren(
      h('span', { class: 'de-scope-chip', title: label },
        h('span', { text: label }),
        h('button', {
          type: 'button',
          title: T.clearTarget,
          'aria-label': T.clearTarget,
          text: '×',
          onclick: () => {
            selectedId = null;
            if (composer) composer.targetId = null;
            syncWorkspaceMarks();
            syncExcelFormulaBar();
            renderAiDock();
          },
        }),
      ),
    );
  } else {
    container.replaceChildren();
  }
}

function syncAiScope() {
  const scopeEl = aiHeadEl.querySelector('[data-role="ai-scope"]');
  if (scopeEl) fillAiScope(scopeEl);
}

function syncAiDraftHint() {
  const hint = aiEl.querySelector('[data-role="draft-hint"]');
  if (!hint) return;
  const count = dirtyItemCount();
  hint.hidden = count === 0;
  const msg = hint.querySelector('.de-banner-msg');
  if (msg) msg.textContent = T.draftHint(count);
}

/** What a request from the composer is about; follows the view while nothing is selected. */
function composerTitle() {
  if (!isWord()) return T.askTitle(scopeText(askScopeId(), excelAiRange()));
  return composer.targetId ? T.askAi : T.askNear(scopeText(askScopeId()));
}

function syncComposerTitle() {
  const title = composer && aiEl.querySelector('[data-role="ask-title"]');
  if (title) title.textContent = composerTitle();
}

function renderComposer() {
  const area = h('textarea', {
    class: 'de-ask-area',
    rows: '2',
    placeholder: T.askPlaceholder,
    disabled: asking,
  });
  area.value = composer.text || '';

  const sendBtn = h('button', {
    type: 'button',
    class: 'de-btn de-primary',
    disabled: asking || !area.value.trim(),
    text: asking ? T.sending : T.send,
    onclick: () => sendAsk(),
  });

  area.addEventListener('input', () => {
    composer.text = area.value;
    sendBtn.disabled = asking || !area.value.trim();
    autoGrow(area, 140);
  });
  area.addEventListener('keydown', (e) => {
    if (e.isComposing) return;
    if (e.key === 'Enter' && (e.metaKey || e.ctrlKey)) {
      e.preventDefault();
      if (!sendBtn.disabled) sendAsk();
    } else if (e.key === 'Escape') {
      e.preventDefault();
      composer = null;
      renderAiDock();
    }
  });

  const chip = composer.targetId
    ? h('span', { class: 'de-scope-chip' },
      h('span', { text: itemLabel(composer.targetId) }),
      h('button', {
        type: 'button',
        title: T.clearTarget,
        'aria-label': T.clearTarget,
        text: '×',
        onclick: () => { composer.targetId = null; renderAiDock(); },
      }),
    )
    : null;

  const count = dirtyItemCount();
  const draftHint = h('div', { class: 'de-banner', 'data-role': 'draft-hint', hidden: count === 0 },
    h('span', { class: 'de-banner-msg', text: T.draftHint(count) }),
    h('div', { class: 'de-banner-actions' },
      h('button', { type: 'button', class: 'de-btn', text: T.saveFirst, onclick: () => saveEdits() }),
    ),
  );

  requestAnimationFrame(() => autoGrow(area, 140));

  return h('div', { class: 'de-card is-focus' },
    h('div', { class: 'de-card-head' }, iconEl('spark'), h('b', { 'data-role': 'ask-title', text: composerTitle() })),
    chip,
    draftHint,
    area,
    h('div', { class: 'de-card-actions' },
      h('button', { type: 'button', class: 'de-btn de-ghost', text: T.cancel, disabled: asking, onclick: () => { composer = null; renderAiDock(); } }),
      sendBtn,
    ),
  );
}

function renderWaitingCard(r) {
  const phase = phaseOf(r);
  const stuck = isStuckPhase(phase);
  const waitUser = phase === 'approval' || phase === 'question';
  const liveCls = `de-live-row${stuck ? ' is-bad' : waitUser ? ' is-warn' : ''}`;
  const fb = fallbacks.get(r.requestId);

  const card = h('div', { class: 'de-card', 'data-request': r.requestId });
  if (r.instruction) card.append(h('div', { class: 'de-summary', text: r.instruction }));
  if (r.targetId) {
    card.append(h('span', { class: 'de-scope-chip' }, h('span', { text: itemLabel(r.targetId) })));
  }

  if (fb) {
    const box = h('textarea', { class: 'de-fallback-box', readonly: true, rows: '3' });
    box.value = fb.text;
    card.append(
      h('div', { class: 'de-banner' },
        h('span', { class: 'de-banner-msg', text: `${T.manualNote}${fb.reason ? ` (${fb.reason})` : ''}` }),
        h('div', { class: 'de-banner-actions' },
          h('button', { type: 'button', class: 'de-btn', text: T.copyAgain, onclick: () => copyText(fb.text) }),
        ),
      ),
      box,
    );
  } else {
    card.append(h('div', { class: liveCls },
      h('span', { class: 'de-live-dot', 'aria-hidden': 'true' }),
      h('span', { 'data-doc-progress': r.requestId, text: progressText(r) }),
    ));
  }

  if (r.conflict) {
    card.append(h('div', { class: 'de-banner' }, h('span', { class: 'de-banner-msg', text: T.waitingStale })));
  }

  const actions = h('div', { class: 'de-card-actions' },
    h('button', { type: 'button', class: 'de-btn de-ghost', text: T.stopWaiting, onclick: () => cancelRequest(r) }),
  );
  if (stuck && isWritable() && r.instruction) {
    actions.append(h('button', { type: 'button', class: 'de-btn de-primary', text: T.askAgain, onclick: () => regenerateRequest(r) }));
  }
  card.append(actions);
  return card;
}

function renderProposalCard(r) {
  const p = r.proposal;
  const busyReq = resolvingIds.has(r.requestId);
  const changes = (p && p.changes) || [];
  const card = h('div', { class: `de-card${r.conflict ? '' : ' is-focus'}`, 'data-request': r.requestId },
    h('div', { class: 'de-card-head' },
      h('b', { text: T.proposalFor(scopeText(r.unitId, r.range)) }),
      h('span', { class: 'de-spacer' }),
      h('span', { class: 'de-pill', text: T.changesCount(changes.length) }),
      r.conflict ? h('span', { class: 'de-pill bad', text: T.badgeConflict }) : null,
    ),
  );

  if (p && p.summary) card.append(h('div', { class: 'de-summary', text: p.summary }));

  const diffList = h('div', { class: 'de-diff' });
  for (const ch of changes) {
    diffList.append(h('div', { class: 'de-diff-item' },
      h('button', {
        type: 'button',
        class: 'de-diff-id',
        text: itemLabel(ch.id, true),
        onclick: () => focusItem(ch.id),
      }),
      renderDiffContent(ch.before || '', ch.after || ''),
    ));
  }
  card.append(diffList);

  const discardDisabled = busyReq;
  if (r.conflict) {
    card.append(h('div', { class: 'de-banner' }, h('span', { class: 'de-banner-msg', text: T.conflict })));
    card.append(h('div', { class: 'de-card-actions' },
      h('button', { type: 'button', class: 'de-btn de-ghost', disabled: discardDisabled, text: T.discard, onclick: () => resolveRequest(r, 'discard') }),
      h('button', { type: 'button', class: 'de-btn de-primary', disabled: busyReq || !isWritable(), text: T.regenerate, onclick: () => regenerateRequest(r) }),
    ));
  } else {
    card.append(h('div', { class: 'de-card-actions' },
      h('button', { type: 'button', class: 'de-btn de-ghost', disabled: discardDisabled, text: T.discard, onclick: () => resolveRequest(r, 'discard') }),
      h('button', { type: 'button', class: 'de-btn de-primary', disabled: busyReq || !isWritable(), text: busyReq ? T.applying : T.apply, onclick: () => resolveRequest(r, 'apply') }),
    ));
  }

  return card;
}
