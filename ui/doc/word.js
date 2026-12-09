// Word: the paragraph list.
// Part of the Word and Excel editor: scripts/build.cjs joins ui/doc/*.js into one function, so
// these files share their variables.

function renderWordWorkspace() {
  const items = currentUnit.items || [];
  if (!items.length) {
    workspaceEl.replaceChildren(h('div', { class: 'de-empty-state', text: T.emptyWord }));
    return;
  }
  const proposed = proposedItemIds();
  const writable = isWritable();
  const list = h('div', { class: 'de-word-list' });

  for (const item of items) {
    const val = valueOf(item.id);
    const isDirty = drafts.has(item.id);
    const isProposed = proposed.has(item.id);
    const row = h('div', {
      class: `de-para${item.editable ? '' : ' is-locked'}${selectedId === item.id ? ' is-selected' : ''}${isDirty ? ' is-dirty' : ''}${isProposed ? ' is-proposed' : ''}`,
      'data-item-id': item.id,
      onclick: () => selectItem(item.id),
    });

    const flags = h('div', { class: 'de-para-flags' });
    if (!item.editable) flags.append(h('span', { class: 'de-flag locked', text: T.locked, title: T.lockedPara }));
    if (isDirty) flags.append(h('span', { class: 'de-flag dirty', 'data-flag': 'dirty', text: '*' }));
    if (isProposed) flags.append(h('span', { class: 'de-flag proposed', 'data-flag': 'proposed', text: T.badgeProposal }));

    const tools = h('div', { class: 'de-para-tools' });
    if (item.editable && writable) {
      const revertBtn = h('button', {
        type: 'button',
        class: 'de-btn de-icon',
        'data-role': 'revert-item',
        hidden: !isDirty,
        title: T.revertPara,
        'aria-label': T.revertPara,
        onclick: (e) => {
          e.stopPropagation();
          drafts.delete(item.id);
          const area = row.querySelector('.de-para-input');
          if (area) {
            area.value = item.value;
            autoGrow(area);
          }
          renderToolbar();
          syncWorkspaceMarks();
          syncAiDraftHint();
        },
      }, iconEl('undo'));
      const askBtn = h('button', {
        type: 'button',
        class: 'de-btn de-icon',
        title: T.askPara,
        'aria-label': T.askPara,
        onclick: (e) => {
          e.stopPropagation();
          selectItem(item.id);
          openComposer(item.id);
        },
      }, iconEl('spark'));
      tools.append(revertBtn);
      if (canAsk()) tools.append(askBtn);
    }

    row.append(h('div', { class: 'de-para-head' },
      h('span', { class: 'de-para-id', text: item.id }),
      flags,
      tools,
    ));

    if (item.editable && writable) {
      const area = h('textarea', {
        class: 'de-para-input',
        rows: '1',
        placeholder: T.emptyPara,
        'aria-label': item.id,
      });
      area.value = val;
      area.addEventListener('focus', () => selectItem(item.id));
      area.addEventListener('paste', (e) => {
        const text = e.clipboardData && e.clipboardData.getData('text/plain');
        if (text && /[\r\n\t]/.test(text)) {
          e.preventDefault();
          const clean = text.replace(/[\r\n\t]+/g, ' ');
          const start = area.selectionStart;
          const end = area.selectionEnd;
          area.setRangeText(clean, start, end, 'end');
          setDraft(item.id, area.value);
          autoGrow(area);
          status(T.wordPlainHint, false, null, 3000);
        }
      });
      area.addEventListener('input', () => {
        if (/[\r\n\t]/.test(area.value)) {
          const pos = area.selectionStart;
          area.value = area.value.replace(/[\r\n\t]+/g, ' ');
          try { area.setSelectionRange(pos, pos); } catch { /* ignore */ }
          status(T.wordPlainHint, false, null, 3000);
        }
        setDraft(item.id, area.value);
        autoGrow(area);
      });
      area.addEventListener('keydown', (e) => {
        if (e.isComposing) return;
        if ((e.metaKey || e.ctrlKey) && (e.key.toLowerCase() === 's' || e.key === 'Enter')) {
          e.preventDefault();
          e.stopPropagation();
          saveEdits();
          return;
        }
        if (e.key === 'Enter') {
          e.preventDefault();
          stepWordFocus(item.id, e.shiftKey ? -1 : 1);
          return;
        }
        if (e.key === 'ArrowUp' && area.selectionStart === 0 && area.selectionEnd === 0) {
          e.preventDefault();
          stepWordFocus(item.id, -1);
          return;
        }
        if (e.key === 'ArrowDown' && area.selectionStart === area.value.length && area.selectionEnd === area.value.length) {
          e.preventDefault();
          stepWordFocus(item.id, 1);
        }
      });
      row.append(area);
    } else {
      row.append(h('div', {
        class: `de-para-static${val ? '' : ' is-empty'}`,
        text: val || T.emptyPara,
        title: item.editable ? '' : T.lockedPara,
      }));
    }

    list.append(row);
  }

  workspaceEl.replaceChildren(list);
  requestAnimationFrame(autoGrowAllWordInputs);
}

function autoGrowAllWordInputs() {
  if (!active || !isWord()) return;
  for (const area of workspaceEl.querySelectorAll('.de-para-input')) {
    autoGrow(area);
  }
}
