'use strict';
// Word (.docx) and Excel (.xlsx) collaborative editor for the Office sidebar.
// Plugs into task.js via window.OfficeDocumentEditor (wired by installEditors) and communicates
// through OfficePreview.ask('doc-*', ...). All editor DOM lives inside #viewer (#docEditor).

(() => {
  const P = window.OfficePreview;
  if (!P) return;
  const { els } = P;

  const DEFAULT_RANGE = 'A1:J20';
  const MAX_COLS = 12;
  const MAX_ROWS = 30;
  const MAX_EXCEL_COL = 16384; // XFD
  const MAX_EXCEL_ROW = 1048576;
  const MAX_VALUE_LEN = 32767;

  const TEXT = {
    en: {
      word: 'Word',
      excel: 'Excel',
      editedCopy: 'Edited copy',
      editedCopyTip: (p) => `Saved copy: ${p} (original unchanged)`,
      readOnly: 'Read-only (plan mode)',
      disconnected: 'Editing paused. Click the file card or open Office from the title bar.',
      unsaved: (n) => `${n} unsaved`,
      save: 'Save',
      saving: 'Saving…',
      saved: (p) => (p ? `Saved to ${p}` : 'Saved.'),
      revert: 'Revert',
      reverted: 'Reverted unsaved changes.',
      undo: 'Undo',
      undone: (label) => (label ? `Undid last change in ${label}` : 'Undid last change'),
      export: 'Download',
      exporting: (p) => `Preparing ${p}…`,
      exported: (name) => `Downloaded ${name}`,
      exportNoDownload: (p) => `Saved in folder: ${p}`,
      rangePlaceholder: 'A1:J20',
      rangeGo: 'Go',
      rangeNavLeft: 'Previous columns',
      rangeNavRight: 'Next columns',
      rangeNavUp: 'Previous rows',
      rangeNavDown: 'Next rows',
      rangeInvalid: 'Invalid range. Use A1:J20 (at most 12 columns × 30 rows).',
      formulaPlaceholder: 'Cell value or =FORMULA…',
      locked: 'Locked',
      lockedCell: 'This cell is protected, merged, or uses special formatting and stays unchanged.',
      lockedPara: 'This paragraph contains special formatting or objects and stays unchanged.',
      emptyPara: '(empty paragraph)',
      emptyWord: 'No paragraphs in this section.',
      emptySheet: 'No cells in this range.',
      wordPlainHint: 'Word paragraphs are single-line plain text; line breaks were replaced with spaces.',
      emptyFormula: 'Formula cannot be empty ("=" alone).',
      tooLong: 'Value exceeds the maximum length (32,767 characters).',
      noSelection: (scope) => `Scope: ${scope}`,
      targetLabel: (id) => `Target: ${id}`,
      clearTarget: 'Clear target',
      askAi: 'Ask AI',
      askPara: 'Ask AI about this paragraph',
      revertPara: 'Revert this paragraph',
      askTitle: (scope) => `Ask AI · ${scope}`,
      askPlaceholder: 'Describe what to change here…',
      send: 'Send',
      sending: 'Sending…',
      cancel: 'Cancel',
      close: 'Close',
      dataInfo: 'Data sent to AI',
      sendNote: 'Sending shares the current section or cell range, file path, and instruction with this task’s AI. With a cloud model, this may leave your device.',
      draftHint: (n) => `You have ${n} unsaved edit${n === 1 ? '' : 's'}. Save first so AI reads your latest text.`,
      saveFirst: 'Save first',
      waitingNote: 'Waiting for AI proposal…',
      waitingStale: 'File changed since sending; proposal will show as a conflict.',
      manualNote: 'Could not send automatically. Copied — paste in chat to send.',
      copyAgain: 'Copy',
      copied: 'Copied.',
      copyFailed: 'Copy from the box below.',
      stopWaiting: 'Cancel',
      askAgain: 'Ask again',
      proposalFor: (scope) => `Proposal · ${scope}`,
      badgeProposal: 'Proposal',
      badgeWaiting: 'Waiting',
      badgeConflict: 'Conflict',
      otherProposal: (where) => `Proposal ready in ${where}`,
      otherWaiting: (where) => `AI working on ${where}`,
      view: 'View',
      apply: 'Apply',
      applying: 'Applying…',
      applied: (where) => `Applied to ${where}`,
      discard: 'Discard',
      discarded: 'Discarded.',
      conflict: 'Document changed since AI started. Applying is blocked to avoid overwriting newer edits.',
      regenerate: 'Regenerate on latest',
      emptyVal: '(empty)',
      clearedVal: '(cleared)',
      changesCount: (n) => `${n} change${n === 1 ? '' : 's'}`,
      changedOutside: 'Updated to latest version.',
      externalDirty: 'The file was updated externally. Your unsaved edits are still preserved.',
      reloadLatest: 'Reload latest',
      keepEditing: 'Keep editing',
      unsavedTitle: 'Unsaved changes',
      unsavedBody: (n) => `You have ${n} unsaved edit${n === 1 ? '' : 's'}. Save before continuing, or discard them?`,
      saveAndContinue: 'Save & continue',
      discardChanges: 'Discard',
      stay: 'Stay',
      conflictSaveTitle: 'File changed elsewhere',
      conflictSaveBody: 'This document was updated after you loaded it. Your edits were not overwritten.',
      rebaseLatest: 'Keep my edits on latest',
      discardAndReload: 'Reload latest',
      applyDirtyTitle: 'Apply AI proposal?',
      applyDirtyBody: (n) => `You have ${n} unsaved edit${n === 1 ? '' : 's'}. Applying this proposal will discard your unsaved edits.`,
      applyAnyway: 'Discard edits & apply',
      prog: {
        sending: () => 'Sending…',
        sent: (t) => `Waiting for AI · ${t}`,
        queued: (t) => `Queued · ${t}`,
        working: (t) => `AI working · ${t}`,
        read: (t) => `Section read, working · ${t}`,
        approval: () => 'Waiting for your approval in chat',
        question: () => 'Waiting for your reply in chat',
        ended: () => 'Turn ended without a proposal',
        failed: () => 'Turn failed without a proposal',
        interrupted: () => 'Turn interrupted',
        withdrawn: () => 'Withdrawn from queue',
        manual: () => 'Paste in chat to send',
      },
      progLong: '· check chat',
      elapsed: (s) => (s < 60 ? `${s}s` : s < 3600 ? `${Math.floor(s / 60)}m ${s % 60}s` : `${Math.floor(s / 3600)}h ${Math.floor((s % 3600) / 60)}m`),
    },
    zh: {
      word: 'Word',
      excel: 'Excel',
      editedCopy: '已保存副本',
      editedCopyTip: (p) => `编辑副本：${p}（原文件保持不变）`,
      readOnly: '只读（计划模式）',
      disconnected: '编辑已暂停，请重新点击文件卡片或从标题栏打开 Office。',
      unsaved: (n) => `${n} 处未保存`,
      save: '保存',
      saving: '正在保存…',
      saved: (p) => (p ? `已保存到 ${p}` : '已保存。'),
      revert: '还原',
      reverted: '已还原未保存的修改。',
      undo: '撤销',
      undone: (label) => (label ? `已撤销「${label}」中的上次修改` : '已撤销上次修改'),
      export: '下载',
      exporting: (p) => `正在准备 ${p}…`,
      exported: (name) => `已下载 ${name}`,
      exportNoDownload: (p) => `已保存到文件夹：${p}`,
      rangePlaceholder: 'A1:J20',
      rangeGo: '跳转',
      rangeNavLeft: '向左翻列',
      rangeNavRight: '向右翻列',
      rangeNavUp: '向上翻行',
      rangeNavDown: '向下翻行',
      rangeInvalid: '区域格式无效，请输入如 A1:J20（单窗最多 12 列 × 30 行）。',
      formulaPlaceholder: '输入单元格内容或 =公式…',
      locked: '只读项',
      lockedCell: '该单元格受保护、为合并从属格或含特殊格式，保持原样。',
      lockedPara: '该段落含特殊对象或格式，保持原样。',
      emptyPara: '（空段落）',
      emptyWord: '当前分区没有段落。',
      emptySheet: '当前区域没有单元格。',
      wordPlainHint: 'Word 段落为单行纯文本，换行和制表符已替换为空格。',
      emptyFormula: '公式不能为空（不能只有 “=”）。',
      tooLong: '内容超出最大长度限制（32,767 字符）。',
      noSelection: (scope) => `范围：${scope}`,
      targetLabel: (id) => `已选：${id}`,
      clearTarget: '清除选中',
      askAi: '让 AI 修改',
      askPara: '让 AI 修改此段',
      revertPara: '还原此段',
      askTitle: (scope) => `让 AI 修改 · ${scope}`,
      askPlaceholder: '描述希望 AI 如何修改此处内容…',
      send: '发送',
      sending: '正在发送…',
      cancel: '取消',
      close: '关闭',
      dataInfo: '发送数据说明',
      sendNote: '发送后，当前分区或表格区域的内容、文件路径及指令会交给当前任务的 AI。使用云端模型时，内容可能离开设备。',
      draftHint: (n) => `当前有 ${n} 处未保存修改，建议先保存以便 AI 基于最新内容修改。`,
      saveFirst: '先保存',
      waitingNote: '等待 AI 返回建议…',
      waitingStale: '发送后文档已有新改动，建议返回时会提示冲突。',
      manualNote: '无法自动发送，已复制指令，请粘贴到对话中发送。',
      copyAgain: '复制',
      copied: '已复制。',
      copyFailed: '请从下方文本框手动复制。',
      stopWaiting: '取消等待',
      askAgain: '再问一次',
      proposalFor: (scope) => `修改建议 · ${scope}`,
      badgeProposal: '有建议',
      badgeWaiting: '处理中',
      badgeConflict: '有冲突',
      otherProposal: (where) => `${where} 有新的修改建议`,
      otherWaiting: (where) => `${where} 等待 AI 处理中`,
      view: '查看',
      apply: '接受并应用',
      applying: '正在应用…',
      applied: (where) => `已应用到 ${where}`,
      discard: '丢弃',
      discarded: '已丢弃。',
      conflict: 'AI 处理期间文档已有新改动，已阻止直接应用以免覆盖。',
      regenerate: '基于最新版重生成',
      emptyVal: '（空）',
      clearedVal: '（已清空）',
      changesCount: (n) => `${n} 处修改`,
      changedOutside: '已刷新为最新版本。',
      externalDirty: '文件已在外部更新，你的未保存草稿已保留。',
      reloadLatest: '加载最新版',
      keepEditing: '继续编辑',
      unsavedTitle: '有未保存的修改',
      unsavedBody: (n) => `当前有 ${n} 处未保存的修改。是否先保存再继续，或放弃这些修改？`,
      saveAndContinue: '保存并继续',
      discardChanges: '放弃修改',
      stay: '留在当前',
      conflictSaveTitle: '文档已被外部更新',
      conflictSaveBody: '加载之后文件发生了变化，你的修改尚未写入且未被覆盖。',
      rebaseLatest: '在新版上保留我的草稿',
      discardAndReload: '放弃草稿并刷新',
      applyDirtyTitle: '应用 AI 建议？',
      applyDirtyBody: (n) => `当前有 ${n} 处未保存的手动修改，应用 AI 建议会丢弃这些草稿。`,
      applyAnyway: '丢弃草稿并应用',
      prog: {
        sending: () => '正在发送…',
        sent: (t) => `等待 AI · ${t}`,
        queued: (t) => `排队中 · ${t}`,
        working: (t) => `AI 处理中 · ${t}`,
        read: (t) => `已读取内容，处理中 · ${t}`,
        approval: () => '请在对话中确认操作',
        question: () => '请在对话中回答 AI 问题',
        ended: () => '本轮未返回修改建议',
        failed: () => '本轮出错，未返回建议',
        interrupted: () => '本轮已中断',
        withdrawn: () => '已从队列撤回',
        manual: () => '请粘贴到对话发送',
      },
      progLong: '· 可前往对话查看',
      elapsed: (s) => (s < 60 ? `${s} 秒` : s < 3600 ? `${Math.floor(s / 60)} 分 ${s % 60} 秒` : `${Math.floor(s / 3600)} 小时 ${Math.floor((s % 3600) / 60)} 分`),
    },
  };

  let T = TEXT.en;
  const syncLang = () => { T = TEXT[P.lang] || TEXT.en; };

  const ICONS = {
    spark: '<svg class="de-spark" viewBox="0 0 24 24" aria-hidden="true"><path d="M12 3l1.9 5.1L19 10l-5.1 1.9L12 17l-1.9-5.1L5 10l5.1-1.9L12 3z"/></svg>',
    info: '<svg viewBox="0 0 24 24" aria-hidden="true"><circle cx="12" cy="12" r="9"/><path d="M12 16v-4M12 8h.01"/></svg>',
    left: '<svg viewBox="0 0 24 24" aria-hidden="true"><path d="M15 6l-6 6 6 6"/></svg>',
    right: '<svg viewBox="0 0 24 24" aria-hidden="true"><path d="M9 6l6 6-6 6"/></svg>',
    up: '<svg viewBox="0 0 24 24" aria-hidden="true"><path d="M6 15l6-6 6 6"/></svg>',
    down: '<svg viewBox="0 0 24 24" aria-hidden="true"><path d="M6 9l6 6 6-6"/></svg>',
    undo: '<svg viewBox="0 0 24 24" aria-hidden="true"><path d="M9 14L4 9l5-5"/><path d="M4 9h10.5a5.5 5.5 0 0 1 0 11H11"/></svg>',
    lock: '<svg viewBox="0 0 24 24" aria-hidden="true"><rect x="5" y="11" width="14" height="10" rx="2"/><path d="M8 11V7a4 4 0 0 1 8 0v4"/></svg>',
    save: '<svg viewBox="0 0 24 24" aria-hidden="true"><path d="M19 21H5a2 2 0 0 1-2-2V5a2 2 0 0 1 2-2h11l5 5v11a2 2 0 0 1-2 2z"/><polyline points="17 21 17 13 7 13 7 21"/><polyline points="7 3 7 8 15 8"/></svg>',
  };

  // ------------------------------------------------------------------ DOM helpers
  const undoBtn = document.getElementById('undo');
  const exportBtn = document.getElementById('export');
  const editorPane = document.getElementById('editor');
  const modal = document.getElementById('modal');
  const dialog = document.getElementById('dialog');

  const h = (tag, attrs, ...children) => {
    const el = document.createElement(tag);
    for (const [k, v] of Object.entries(attrs || {})) {
      if (v === undefined || v === null || v === false) continue;
      if (k === 'class') el.className = v;
      else if (k === 'text') el.textContent = v;
      else if (k.startsWith('on')) el.addEventListener(k.slice(2), v);
      else el.setAttribute(k, v === true ? '' : v);
    }
    for (const c of children.flat()) {
      if (c !== null && c !== undefined && c !== false) {
        el.append(c.nodeType ? c : document.createTextNode(String(c)));
      }
    }
    return el;
  };

  const iconEl = (name) => {
    const span = document.createElement('span');
    span.innerHTML = ICONS[name] || '';
    return span.firstElementChild;
  };

  const autoGrow = (area, maxH) => {
    if (!area) return;
    area.style.height = 'auto';
    const next = Math.max(area.scrollHeight, 26);
    area.style.height = `${maxH ? Math.min(next, maxH) : next}px`;
  };

  // Root container inside #viewer (all CSS is scoped to #docEditor).
  const root = h('div', { id: 'docEditor', hidden: true });
  const toolbarEl = h('div', { class: 'de-toolbar' });
  const excelBarEl = h('div', { class: 'de-excel-bar', hidden: true });
  const bannersEl = h('div', { class: 'de-banners' });
  const workspaceEl = h('div', { class: 'de-workspace' });
  const aiEl = h('div', { class: 'de-ai' });
  root.append(toolbarEl, excelBarEl, bannersEl, workspaceEl, aiEl);
  els.viewer.append(root);

  // ------------------------------------------------------------------ state
  let active = false;
  let docState = null;       // latest doc-state response
  let currentUnit = null;    // latest doc-unit response
  let currentUnitId = null;
  let currentRange = DEFAULT_RANGE;
  const sheetRanges = new Map(); // unitId -> last range string
  const drafts = new Map();      // itemId -> draft string value
  let selectedId = null;         // currently focused/selected paragraph or cell id
  let editingCellId = null;      // Excel inline editing cell id
  let cellPreEditVal = '';
  let composer = null;           // { text, targetId, infoOpen }
  const fallbacks = new Map();   // requestId -> { text, reason }
  let focusRequestId = null;
  let externalChanged = false;
  let loadError = null;
  let loadingUnit = false;
  let saving = false;
  let undoing = false;
  let exporting = false;
  let asking = false;
  const resolvingIds = new Set();
  let pollTimer = 0;
  let tickTimer = 0;
  let openSeq = 0;
  let unitSeq = 0;
  let modalOpenByUs = false;

  // Saved original visibility of host elements we temporarily hide while open.
  let savedStageHidden = false;
  let savedZoomHidden = [false, false, false];

  // References to live Excel formula bar elements to avoid clobbering focus on updates.
  let rangeInputEl = null;
  let cellAddrEl = null;
  let formulaInputEl = null;
  let lockTagEl = null;
  let navButtons = {};

  // ------------------------------------------------------------------ Excel address / range helpers
  function parseCellAddr(raw) {
    const m = /^([A-Z]{1,3})([1-9]\d{0,6})$/.exec(String(raw || '').trim().toUpperCase());
    if (!m) return null;
    let col = 0;
    for (const ch of m[1]) col = col * 26 + ch.charCodeAt(0) - 64;
    const row = Number(m[2]);
    if (col < 1 || col > MAX_EXCEL_COL || row < 1 || row > MAX_EXCEL_ROW) return null;
    return { col, row };
  }

  function colToLetters(n) {
    let out = '';
    let x = n;
    while (x > 0) {
      x--;
      out = String.fromCharCode((x % 26) + 65) + out;
      x = Math.floor(x / 26);
    }
    return out;
  }

  function formatRange(startCol, startRow, endCol, endRow) {
    const c1 = Math.max(1, Math.min(MAX_EXCEL_COL, startCol));
    const r1 = Math.max(1, Math.min(MAX_EXCEL_ROW, startRow));
    const c2 = Math.max(c1, Math.min(MAX_EXCEL_COL, endCol));
    const r2 = Math.max(r1, Math.min(MAX_EXCEL_ROW, endRow));
    return `${colToLetters(c1)}${r1}:${colToLetters(c2)}${r2}`;
  }

  function parseRangeInput(raw) {
    const cleaned = String(raw || '').trim().toUpperCase().replace(/\s+/g, '');
    if (!cleaned) return { range: DEFAULT_RANGE, focusId: null };
    const parts = cleaned.split(':');
    if (parts.length > 2) return null;
    const start = parseCellAddr(parts[0]);
    if (!start) return null;
    if (parts.length === 1) {
      // Single cell address: open a comfortable 10x20 window anchored at that cell and focus it.
      const endCol = Math.min(MAX_EXCEL_COL, start.col + 9);
      const endRow = Math.min(MAX_EXCEL_ROW, start.row + 19);
      return { range: formatRange(start.col, start.row, endCol, endRow), focusId: parts[0] };
    }
    const end = parseCellAddr(parts[1]);
    if (!end || end.col < start.col || end.row < start.row) return null;
    if (end.col - start.col + 1 > MAX_COLS || end.row - start.row + 1 > MAX_ROWS) return null;
    return { range: `${parts[0]}:${parts[1]}`, focusId: null };
  }

  function parseExactRange(range) {
    const parts = String(range || DEFAULT_RANGE).trim().toUpperCase().split(':');
    const start = parseCellAddr(parts[0]);
    const end = parseCellAddr(parts[1] || parts[0]);
    if (!start || !end) return { start: { col: 1, row: 1 }, end: { col: 10, row: 20 } };
    return { start, end };
  }

  function isNumericString(v) {
    return typeof v === 'string' && v !== '' && /^-?(?:0|[1-9]\d*)(?:\.\d+)?(?:[eE][+-]?\d+)?$/.test(v.trim());
  }

  // ------------------------------------------------------------------ Diff helpers (aligned with deck.js)
  function tokenize(text) {
    return String(text || '').match(/[\u3000-\u9fff\uac00-\ud7af\uff00-\uffef]|[A-Za-z0-9_\u00c0-\u024f'’-]+|\s+|[^\sA-Za-z0-9_\u3000-\u9fff]/g) || [];
  }

  function diffTokens(a, b) {
    const x = tokenize(a);
    const y = tokenize(b);
    if (x.length * y.length > 360000) return [['del', a], ['ins', b]];
    const n = x.length;
    const m = y.length;
    const dp = Array.from({ length: n + 1 }, () => new Uint16Array(m + 1));
    for (let i = n - 1; i >= 0; i--) {
      for (let j = m - 1; j >= 0; j--) {
        dp[i][j] = x[i] === y[j] ? dp[i + 1][j + 1] + 1 : Math.max(dp[i + 1][j], dp[i][j + 1]);
      }
    }
    const out = [];
    const push = (kind, text) => {
      const last = out[out.length - 1];
      if (last && last[0] === kind) last[1] += text;
      else out.push([kind, text]);
    };
    let i = 0;
    let j = 0;
    while (i < n && j < m) {
      if (x[i] === y[j]) { push('eq', x[i]); i++; j++; }
      else if (dp[i + 1][j] >= dp[i][j + 1]) { push('del', x[i]); i++; }
      else { push('ins', y[j]); j++; }
    }
    while (i < n) push('del', x[i++]);
    while (j < m) push('ins', y[j++]);
    return out;
  }

  function renderDiffContent(before, after) {
    const wrap = h('div', { class: 'de-diff-body' });
    if (!before && after) {
      wrap.append(
        h('div', { class: 'de-diff-line' }, h('span', { class: 'de-diff-empty', text: T.emptyVal }), ' → ', h('ins', { text: after })),
      );
      return wrap;
    }
    if (before && !after) {
      wrap.append(
        h('div', { class: 'de-diff-line is-gone' }, h('del', { text: before }), ' ', h('span', { class: 'de-diff-empty', text: T.clearedVal })),
      );
      return wrap;
    }
    // For formulas or heavy rewrites, stacked before/after is far easier to read than fragmented tokens.
    const isFormula = before.startsWith('=') || after.startsWith('=');
    const parts = isFormula ? null : diffTokens(before, after);
    const kept = parts ? parts.filter(([k]) => k === 'eq').reduce((sum, [, s]) => sum + s.trim().length, 0) : 0;
    if (isFormula || kept < 0.4 * Math.max(before.trim().length, after.trim().length)) {
      wrap.append(
        h('div', { class: 'de-diff-line is-gone' }, h('del', { text: before })),
        h('div', { class: 'de-diff-line' }, h('ins', { text: after })),
      );
      return wrap;
    }
    const line = h('div', { class: 'de-diff-line' });
    for (const [kind, text] of parts) {
      line.append(kind === 'eq' ? text : h(kind, { text }));
    }
    wrap.append(line);
    return wrap;
  }

  // ------------------------------------------------------------------ Status & Dialog helpers
  function status(text, error, action, ttlMs) {
    const ttl = ttlMs !== undefined ? ttlMs : (!error && text ? (action ? 8000 : 4000) : 0);
    P.setStatus(text, error, ttl);
    if (action && els.status) {
      els.status.append(h('button', { type: 'button', onclick: action.run, text: action.label }));
    }
  }

  function closeModal() {
    modalOpenByUs = false;
    modal.hidden = true;
    dialog.classList.remove('wide');
    dialog.replaceChildren();
  }

  function dialogAsk(title, body, buttons) {
    return new Promise((resolve) => {
      modalOpenByUs = true;
      dialog.classList.remove('wide');
      dialog.replaceChildren(
        h('p', { class: 't', text: title }),
        h('p', { text: body }),
        h('div', { class: 'actions' }, buttons.map((b) => h('button', {
          type: 'button',
          class: b.primary ? 'primary' : '',
          'data-cancel': b.cancel ? '' : undefined,
          text: b.label,
          onclick: () => { closeModal(); resolve(b.value); },
        }))),
      );
      modal.hidden = false;
      const focusTarget = dialog.querySelector('button.primary') || dialog.querySelector('button');
      if (focusTarget) focusTarget.focus();
    });
  }

  async function copyText(text) {
    try {
      await navigator.clipboard.writeText(text);
      status(T.copied);
      return true;
    } catch {
      status(T.copyFailed);
      return false;
    }
  }

  // ------------------------------------------------------------------ Model & Draft helpers
  const docIdOf = () => (docState && docState.docId) || (P.doc && P.doc.docId);
  const isWord = () => (docState && docState.kind === 'word') || (currentUnit && currentUnit.kind === 'word');
  const isExcel = () => (docState && docState.kind === 'excel') || (currentUnit && currentUnit.kind === 'excel');
  const isWritable = () => Boolean(docState && !docState.readOnly && !docState.disconnected);

  function unitById(id) {
    return docState && docState.units ? docState.units.find((u) => u.id === id) || null : null;
  }

  function itemById(id) {
    return currentUnit && currentUnit.items ? currentUnit.items.find((it) => it.id === id) || null : null;
  }

  function valueOf(id) {
    if (drafts.has(id)) return drafts.get(id);
    const it = itemById(id);
    return it ? it.value : '';
  }

  function setDraft(id, nextValue) {
    const it = itemById(id);
    if (!it || !it.editable) return;
    const normalized = String(nextValue ?? '');
    if (normalized === it.value) drafts.delete(id);
    else drafts.set(id, normalized);
    renderToolbar();
    syncWorkspaceMarks();
    syncAiDraftHint();
  }

  function scopeText(unitId, range) {
    const u = unitById(unitId || currentUnitId);
    const label = (u && u.label) || (currentUnit && currentUnit.label) || unitId || '';
    if (isExcel() && (range || (currentUnit && currentUnit.range))) {
      return `${label} · ${range || currentUnit.range}`;
    }
    return label;
  }

  function activeTargetId() {
    if (!selectedId) return null;
    const it = itemById(selectedId);
    return it && it.editable ? it.id : null;
  }

  function proposedItemIds() {
    const set = new Set();
    if (!docState || !currentUnit) return set;
    for (const r of docState.requests || []) {
      if (r.status !== 'proposed' || !r.proposal) continue;
      if (r.unitId !== currentUnit.id) continue;
      if (isExcel() && r.range && currentUnit.range && r.range.toUpperCase() !== currentUnit.range.toUpperCase()) continue;
      for (const ch of r.proposal.changes || []) set.add(ch.id);
    }
    return set;
  }

  function requestMatchesCurrent(r) {
    if (!currentUnit) return false;
    if (r.unitId !== currentUnit.id) return false;
    if (isExcel() && r.range && currentUnit.range) {
      return r.range.toUpperCase() === currentUnit.range.toUpperCase();
    }
    return true;
  }

  // ------------------------------------------------------------------ Progress helpers (aligned with deck.js)
  function phaseOf(r) {
    const p = r.progress;
    if (!p) return null;
    if (p.phase === 'ended') {
      if (p.outcome === 'failed') return 'failed';
      if (p.outcome === 'interrupted' || p.outcome === 'cancelled') return 'interrupted';
      return 'ended';
    }
    return p.phase;
  }

  const isStuckPhase = (phase) => ['ended', 'failed', 'interrupted', 'withdrawn'].includes(phase);

  function progressText(r) {
    const phase = phaseOf(r);
    if (!phase || !T.prog[phase]) return T.waitingNote;
    const key = phase === 'working' && r.progress && r.progress.read ? 'read' : phase;
    const seconds = r.progress && r.progress.since ? Math.max(0, Math.round((Date.now() - r.progress.since) / 1000)) : 0;
    const text = T.prog[key](T.elapsed(seconds));
    return ['sent', 'queued', 'working'].includes(phase) && seconds > 600 ? `${text} ${T.progLong}` : text;
  }

  function startTickTimer() {
    clearInterval(tickTimer);
    tickTimer = setInterval(() => {
      if (!active || !docState) return;
      for (const el of root.querySelectorAll('[data-doc-progress]')) {
        const req = (docState.requests || []).find((r) => r.requestId === el.dataset.docProgress);
        if (req) el.textContent = progressText(req);
      }
    }, 1000);
  }

  // ------------------------------------------------------------------ Draft protection
  async function confirmDiscardDrafts(options) {
    const opts = options || {};
    if (drafts.size === 0) return true;
    const buttons = [];
    if (opts.allowSave !== false && isWritable()) {
      buttons.push({ label: T.saveAndContinue, value: 'save', primary: true });
    }
    buttons.push({ label: opts.discardLabel || T.discardChanges, value: 'discard', primary: buttons.length === 0 });
    buttons.push({ label: T.stay, value: 'stay', cancel: true });

    const choice = await dialogAsk(
      opts.title || T.unsavedTitle,
      opts.body || T.unsavedBody(drafts.size),
      buttons,
    );
    if (choice === 'stay') return false;
    if (choice === 'save') {
      return await saveEdits();
    }
    drafts.clear();
    externalChanged = false;
    renderToolbar();
    return true;
  }

  window.addEventListener('beforeunload', (e) => {
    if (active && drafts.size > 0) {
      e.preventDefault();
      e.returnValue = '';
    }
  });

  // ------------------------------------------------------------------ Backend API calls
  async function loadState(docId) {
    const id = docId || docIdOf();
    const next = await P.ask('doc-state', { docId: id });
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
    const targetRange = isExcel() ? (range || sheetRanges.get(targetUnit) || DEFAULT_RANGE) : undefined;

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
      currentUnit = model;
      currentUnitId = model.id;
      if (model.kind === 'excel') {
        currentRange = model.range || targetRange || DEFAULT_RANGE;
        sheetRanges.set(model.id, currentRange);
      }
      if (!options.keepDrafts) drafts.clear();
      externalChanged = false;
      loadError = null;

      // Pick selection: explicit focusId, keep existing if still present, else first item.
      if (options.focusId && model.items.some((it) => it.id === options.focusId)) {
        selectedId = options.focusId;
      } else if (!selectedId || !model.items.some((it) => it.id === selectedId)) {
        const firstEditable = model.items.find((it) => it.editable);
        selectedId = (firstEditable || model.items[0] || {}).id || null;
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

  async function saveEdits() {
    if (!active || !docState || !currentUnit || saving) return false;
    if (!isWritable()) {
      status(docState.disconnected ? T.disconnected : T.readOnly, true);
      return false;
    }
    commitActiveCellEdit(false);
    const edits = [];
    for (const [id, val] of drafts.entries()) {
      const orig = itemById(id);
      if (!orig || !orig.editable || orig.value === val) continue;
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
      edits.push({ id, value: isWord() ? val.replace(/[\r\n\t]+/g, ' ') : val });
    }
    if (!edits.length) {
      drafts.clear();
      renderToolbar();
      syncWorkspaceMarks();
      return true;
    }

    saving = true;
    renderToolbar();
    status(T.saving, false, null, 0);
    try {
      const r = await P.ask('doc-save', {
        docId: docIdOf(),
        unitId: currentUnit.id,
        ...(isExcel() ? { range: currentUnit.range } : {}),
        baseVersion: currentUnit.version,
        edits,
      });
      drafts.clear();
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
      if (active) renderToolbar();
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
      drafts.clear();
      await loadState().catch(() => {});
      await loadUnit(currentUnitId, isExcel() ? currentRange : undefined, { remember: false });
      status(T.changedOutside);
      return;
    }
    // Rebase: keep user's modified drafts on top of the freshly loaded latest version.
    const savedDrafts = new Map(drafts);
    await loadState().catch(() => {});
    const ok = await loadUnit(currentUnitId, isExcel() ? currentRange : undefined, { remember: false, keepDrafts: true });
    if (!ok || !currentUnit) return;
    drafts.clear();
    for (const [id, val] of savedDrafts.entries()) {
      const latestItem = itemById(id);
      if (latestItem && latestItem.editable && latestItem.value !== val) {
        drafts.set(id, val);
      }
    }
    renderAll({ rebuildWorkspace: true });
    status(drafts.size ? T.unsaved(drafts.size) : T.changedOutside);
  }

  async function revertAllDrafts() {
    if (!drafts.size) return;
    commitActiveCellEdit(false);
    drafts.clear();
    renderAll({ rebuildWorkspace: true });
    status(T.reverted);
  }

  async function undo() {
    if (!active || !docState || !isWritable() || !docState.undo || undoing) return;
    if (!await confirmDiscardDrafts({ allowSave: false })) return;
    undoing = true;
    P.renderChrome();
    try {
      const r = await P.ask('doc-undo', { docId: docIdOf() });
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

  // ------------------------------------------------------------------ AI requests
  function openComposer(overrideTargetId) {
    if (!isWritable() || !currentUnit) return;
    let targetId = overrideTargetId !== undefined ? overrideTargetId : activeTargetId();
    if (targetId) {
      const it = itemById(targetId);
      if (!it || !it.editable) targetId = null;
    }
    composer = {
      text: (composer && composer.text) || '',
      targetId: targetId || null,
      infoOpen: false,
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
    const targetId = custom ? (custom.targetId || null) : (composer && composer.targetId) || null;
    const validTarget = targetId && itemById(targetId) && itemById(targetId).editable ? targetId : null;

    asking = true;
    renderAiDock();
    status(T.sending, false, null, 0);
    try {
      const r = await P.ask('doc-ask', {
        docId: docIdOf(),
        unitId: currentUnit.id,
        ...(isExcel() ? { range: currentUnit.range } : {}),
        baseVersion: currentUnit.version,
        instruction,
        ...(validTarget ? { targetId: validTarget } : {}),
      });
      if (!custom) composer = null;
      status('');
      if (!r.sent && r.fallback) {
        fallbacks.set(r.request.requestId, { text: r.fallback.text, reason: r.fallback.reason });
        copyText(r.fallback.text);
      }
      focusRequestId = r.request.requestId;
      await loadState();
      renderAll();
      schedulePoll();
    } catch (error) {
      if (error && error.code === 'VERSION_CONFLICT') {
        status(error.message, true);
        if (!drafts.size) {
          await loadState().catch(() => {});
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
    if (resolvingIds.has(r.requestId)) return;
    if (action === 'apply') {
      if (!isWritable()) {
        status(docState.disconnected ? T.disconnected : T.readOnly, true);
        return;
      }
      if (drafts.size > 0) {
        const ok = await confirmDiscardDrafts({
          allowSave: false,
          title: T.applyDirtyTitle,
          body: T.applyDirtyBody(drafts.size),
          discardLabel: T.applyAnyway,
        });
        if (!ok) return;
      }
    }
    resolvingIds.add(r.requestId);
    renderAiDock();
    if (action === 'apply') status(T.applying, false, null, 0);
    try {
      await P.ask('doc-resolve', { docId: docIdOf(), requestId: r.requestId, action });
      fallbacks.delete(r.requestId);
      await loadState();
      if (action === 'apply') {
        drafts.clear();
        const targetRange = isExcel() ? (r.range || currentRange) : undefined;
        await loadUnit(r.unitId, targetRange, { remember: true });
        status(T.applied(scopeText(r.unitId, r.range)), false, docState && docState.undo ? { label: T.undo, run: undo } : null);
      } else {
        renderAll();
        status(T.discarded);
      }
    } catch (error) {
      await loadState().catch(() => {});
      renderAll();
      status((error && error.message) || P.t.failed, true);
    } finally {
      resolvingIds.delete(r.requestId);
      if (active) renderAiDock();
    }
  }

  async function regenerateRequest(r) {
    if (!isWritable()) return;
    if (!await confirmDiscardDrafts()) return;
    const targetRange = isExcel() ? (r.range || DEFAULT_RANGE) : undefined;
    if (currentUnitId !== r.unitId || (isExcel() && targetRange && currentRange !== targetRange)) {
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
    const sameUnit = currentUnit && currentUnit.id === r.unitId;
    const sameRange = !isExcel() || !r.range || (currentUnit && currentUnit.range && currentUnit.range.toUpperCase() === r.range.toUpperCase());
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
      s.disconnected,
      s.editing,
      s.undo && s.undo.unitId,
      (s.units || []).map((u) => [u.id, u.label]),
      (s.requests || []).map((r) => [
        r.requestId, r.status, r.conflict, r.unitId, r.range,
        phaseOf(r), r.progress && r.progress.since, r.progress && r.progress.read,
      ]),
    ]);
  }

  function schedulePoll() {
    clearTimeout(pollTimer);
    if (!active || !docState) return;
    pollTimer = setTimeout(pollNow, 4000);
  }

  async function pollNow() {
    clearTimeout(pollTimer);
    if (!active || !docState) return;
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
      // If readOnly / disconnected flipped, rebuild workspace inputs to enable/disable cleanly.
      if (isWritable() !== prevWritable && !drafts.size) {
        renderWorkspace();
        renderExcelBar();
      }
    }
    schedulePoll();
  }

  document.addEventListener('visibilitychange', () => {
    if (active && document.visibilityState === 'visible') pollNow();
  });

  // ------------------------------------------------------------------ Navigation (units & Excel ranges)
  async function navigateUnit(unitId, range, opts) {
    if (!active || !docState) return false;
    const options = opts || {};
    const sameUnit = unitId === currentUnitId;
    const sameRange = !isExcel() || !range || range.toUpperCase() === String(currentRange || '').toUpperCase();
    if (sameUnit && sameRange && !options.force) return true;
    if (!await confirmDiscardDrafts()) {
      P.renderChrome();
      return false;
    }
    return await loadUnit(unitId, range, { remember: options.remember !== false, focusId: options.focusId });
  }

  async function shiftExcelRange(dCol, dRow) {
    if (!isExcel() || !currentUnit) return;
    const { start, end } = parseExactRange(currentUnit.range);
    const cols = end.col - start.col + 1;
    const rows = end.row - start.row + 1;
    let nextStartCol = start.col + dCol * cols;
    let nextStartRow = start.row + dRow * rows;
    nextStartCol = Math.max(1, Math.min(MAX_EXCEL_COL - cols + 1, nextStartCol));
    nextStartRow = Math.max(1, Math.min(MAX_EXCEL_ROW - rows + 1, nextStartRow));
    const nextRange = formatRange(nextStartCol, nextStartRow, nextStartCol + cols - 1, nextStartRow + rows - 1);
    if (nextRange === currentUnit.range) return;
    await navigateUnit(currentUnit.id, nextRange, { remember: false });
  }

  // ------------------------------------------------------------------ Focus & Selection helpers
  function selectItem(id, opts) {
    const options = opts || {};
    if (editingCellId && editingCellId !== id) commitActiveCellEdit(false);
    selectedId = id;
    syncWorkspaceMarks();
    syncExcelFormulaBar();
    syncAiScope();
    if (options.scroll) {
      const target = root.querySelector(`[data-item-id="${CSS.escape(id)}"]`);
      if (target) target.scrollIntoView({ block: 'nearest', inline: 'nearest' });
    }
  }

  function focusItem(id) {
    selectItem(id, { scroll: true });
    if (isWord()) {
      const area = root.querySelector(`.de-para[data-item-id="${CSS.escape(id)}"] .de-para-input`);
      if (area) area.focus();
    } else if (isExcel()) {
      const cell = root.querySelector(`.de-cell[data-item-id="${CSS.escape(id)}"]`);
      if (cell) cell.focus();
    }
  }

  function stepWordFocus(fromId, delta) {
    if (!currentUnit) return;
    const editableItems = currentUnit.items.filter((it) => it.editable);
    const idx = editableItems.findIndex((it) => it.id === fromId);
    const next = editableItems[idx + delta];
    if (next) focusItem(next.id);
  }

  // ------------------------------------------------------------------ Excel inline cell editing
  function startCellEdit(cellId, initialChar) {
    if (!isExcel() || !isWritable() || !currentUnit) return;
    const item = itemById(cellId);
    if (!item || !item.editable) return;
    if (editingCellId && editingCellId !== cellId) commitActiveCellEdit(false);
    selectedId = cellId;
    editingCellId = cellId;
    cellPreEditVal = valueOf(cellId);
    const td = root.querySelector(`.de-cell[data-item-id="${CSS.escape(cellId)}"]`);
    if (!td) return;

    td.classList.add('is-editing');
    const input = h('input', {
      type: 'text',
      class: 'de-cell-editor',
      'aria-label': cellId,
    });
    input.value = initialChar !== undefined ? initialChar : cellPreEditVal;
    if (initialChar !== undefined) setDraft(cellId, input.value);

    input.addEventListener('input', () => {
      setDraft(cellId, input.value);
      if (formulaInputEl && document.activeElement !== formulaInputEl) {
        formulaInputEl.value = input.value;
      }
      updateCellAddrStyle(input.value);
    });

    input.addEventListener('keydown', (e) => {
      if (e.isComposing) return;
      if ((e.metaKey || e.ctrlKey) && e.key.toLowerCase() === 's') {
        e.preventDefault();
        e.stopPropagation();
        commitActiveCellEdit(false);
        saveEdits();
        return;
      }
      if (e.key === 'Enter') {
        e.preventDefault();
        e.stopPropagation();
        commitActiveCellEdit(false);
        moveGridSelection(cellId, 0, e.shiftKey ? -1 : 1);
        return;
      }
      if (e.key === 'Tab') {
        e.preventDefault();
        e.stopPropagation();
        commitActiveCellEdit(false);
        moveGridSelection(cellId, e.shiftKey ? -1 : 1, 0, true);
        return;
      }
      if (e.key === 'Escape') {
        e.preventDefault();
        e.stopPropagation();
        setDraft(cellId, cellPreEditVal);
        commitActiveCellEdit(true);
      }
    });

    input.addEventListener('blur', (e) => {
      if (editingCellId !== cellId) return;
      const keepFormulaFocus = e.relatedTarget === formulaInputEl;
      commitActiveCellEdit(false, !keepFormulaFocus);
    });

    td.replaceChildren(input);
    syncWorkspaceMarks();
    syncExcelFormulaBar();
    input.focus();
    if (initialChar === undefined) {
      input.setSelectionRange(input.value.length, input.value.length);
    }
  }

  function commitActiveCellEdit(refocusCell, allowBlur) {
    if (!editingCellId) return;
    const cellId = editingCellId;
    editingCellId = null;
    const td = root.querySelector(`.de-cell[data-item-id="${CSS.escape(cellId)}"]`);
    if (td) {
      td.classList.remove('is-editing');
      const val = valueOf(cellId);
      td.replaceChildren(h('span', { class: 'de-cell-text', text: val }));
      td.title = cellTooltip(itemById(cellId), val);
      td.classList.toggle('is-formula', val.startsWith('='));
      td.classList.toggle('is-num', isNumericString(val));
      if (refocusCell && !allowBlur) td.focus();
    }
    syncWorkspaceMarks();
    syncExcelFormulaBar();
  }

  function moveGridSelection(fromId, dCol, dRow, wrapCols) {
    if (!currentUnit || !currentUnit.columns || !currentUnit.rows) return;
    const addr = parseCellAddr(fromId);
    if (!addr) return;
    const colLetters = colToLetters(addr.col);
    let ci = currentUnit.columns.indexOf(colLetters);
    let ri = currentUnit.rows.indexOf(addr.row);
    if (ci < 0 || ri < 0) return;

    ci += dCol;
    ri += dRow;
    if (wrapCols) {
      if (ci >= currentUnit.columns.length) { ci = 0; ri++; }
      else if (ci < 0) { ci = currentUnit.columns.length - 1; ri--; }
    }
    ci = Math.max(0, Math.min(currentUnit.columns.length - 1, ci));
    ri = Math.max(0, Math.min(currentUnit.rows.length - 1, ri));
    const nextId = `${currentUnit.columns[ci]}${currentUnit.rows[ri]}`;
    focusItem(nextId);
  }

  function cellTooltip(item, val) {
    if (!item) return '';
    if (!item.editable) return `${item.id}: ${T.lockedCell}`;
    return val ? `${item.id}: ${val}` : item.id;
  }

  function updateCellAddrStyle(val) {
    if (cellAddrEl) cellAddrEl.classList.toggle('is-formula', String(val || '').startsWith('='));
  }

  // ------------------------------------------------------------------ Rendering
  function renderAll(opts) {
    if (!active) return;
    const options = opts || {};
    syncLang();
    root.classList.toggle('de-word', isWord());
    root.classList.toggle('de-excel', isExcel());
    root.classList.toggle('de-readonly', !isWritable());
    P.renderChrome();
    renderToolbar();
    renderExcelBar();
    renderBanners();
    if (options.rebuildWorkspace) renderWorkspace();
    else syncWorkspaceMarks();
    renderAiDock();
  }

  function renderToolbar() {
    if (!active) return;
    const u = unitById(currentUnitId);
    const label = (currentUnit && currentUnit.label) || (u && u.label) || '';
    const dirtyCount = drafts.size;

    const info = h('div', { class: 'de-toolbar-info' },
      h('span', { class: 'de-kind-badge', text: isExcel() ? T.excel : T.word }),
      h('span', { class: 'de-unit-title', text: label, title: label }),
      docState && docState.editing
        ? h('span', { class: 'de-copy-pill', text: T.editedCopy, title: T.editedCopyTip(docState.editing) })
        : null,
    );

    const actions = h('div', { class: 'de-toolbar-actions' });
    if (dirtyCount > 0) {
      actions.append(
        h('span', { class: 'de-dirty-pill', text: T.unsaved(dirtyCount) }),
        h('button', {
          type: 'button',
          class: 'de-btn de-ghost',
          disabled: saving,
          text: T.revert,
          onclick: revertAllDrafts,
        }),
      );
    }
    if (isWritable()) {
      actions.append(h('button', {
        type: 'button',
        class: 'de-btn de-primary',
        disabled: saving || loadingUnit || dirtyCount === 0,
        title: `${T.save} (⌘/Ctrl+S)`,
        onclick: saveEdits,
      }, iconEl('save'), saving ? T.saving : T.save));
    }
    toolbarEl.replaceChildren(info, actions);
  }

  function renderExcelBar() {
    if (!isExcel()) {
      excelBarEl.hidden = true;
      return;
    }
    excelBarEl.hidden = false;

    // Build Excel bar once (or rebuild on locale change), then sync values in-place.
    const langKey = P.lang;
    if (excelBarEl.dataset.lang !== langKey || !rangeInputEl) {
      excelBarEl.dataset.lang = langKey;
      navButtons = {
        left: h('button', { type: 'button', class: 'de-btn de-icon', title: T.rangeNavLeft, 'aria-label': T.rangeNavLeft, onclick: () => shiftExcelRange(-1, 0) }, iconEl('left')),
        up: h('button', { type: 'button', class: 'de-btn de-icon', title: T.rangeNavUp, 'aria-label': T.rangeNavUp, onclick: () => shiftExcelRange(0, -1) }, iconEl('up')),
        down: h('button', { type: 'button', class: 'de-btn de-icon', title: T.rangeNavDown, 'aria-label': T.rangeNavDown, onclick: () => shiftExcelRange(0, 1) }, iconEl('down')),
        right: h('button', { type: 'button', class: 'de-btn de-icon', title: T.rangeNavRight, 'aria-label': T.rangeNavRight, onclick: () => shiftExcelRange(1, 0) }, iconEl('right')),
      };
      rangeInputEl = h('input', {
        type: 'text',
        class: 'de-range-input',
        placeholder: T.rangePlaceholder,
        'aria-label': T.rangePlaceholder,
      });
      const goBtn = h('button', { type: 'submit', class: 'de-btn', text: T.rangeGo });
      const rangeForm = h('form', {
        class: 'de-range-form',
        onsubmit: async (e) => {
          e.preventDefault();
          const parsed = parseRangeInput(rangeInputEl.value);
          if (!parsed) {
            status(T.rangeInvalid, true);
            rangeInputEl.focus();
            rangeInputEl.select();
            return;
          }
          status('');
          await navigateUnit(currentUnitId, parsed.range, { remember: false, focusId: parsed.focusId });
        },
      }, rangeInputEl, goBtn);

      cellAddrEl = h('span', { class: 'de-cell-addr', text: '—' });
      formulaInputEl = h('input', {
        type: 'text',
        class: 'de-formula-input',
        placeholder: T.formulaPlaceholder,
        'aria-label': T.formulaPlaceholder,
      });
      lockTagEl = h('span', { class: 'de-lock-tag', hidden: true }, iconEl('lock'), h('span', { text: T.locked }));

      formulaInputEl.addEventListener('focus', () => {
        if (editingCellId) commitActiveCellEdit(false, true);
        if (selectedId) cellPreEditVal = valueOf(selectedId);
      });
      formulaInputEl.addEventListener('input', () => {
        if (!selectedId || !isWritable()) return;
        const item = itemById(selectedId);
        if (!item || !item.editable) return;
        const val = formulaInputEl.value;
        setDraft(selectedId, val);
        const td = root.querySelector(`.de-cell[data-item-id="${CSS.escape(selectedId)}"]`);
        if (td && editingCellId !== selectedId) {
          const span = td.querySelector('.de-cell-text');
          if (span) span.textContent = val;
          td.title = cellTooltip(item, val);
          td.classList.toggle('is-formula', val.startsWith('='));
          td.classList.toggle('is-num', isNumericString(val));
        }
        updateCellAddrStyle(val);
      });
      formulaInputEl.addEventListener('keydown', (e) => {
        if (e.isComposing) return;
        if ((e.metaKey || e.ctrlKey) && e.key.toLowerCase() === 's') {
          e.preventDefault();
          e.stopPropagation();
          saveEdits();
          return;
        }
        if (e.key === 'Enter' && selectedId) {
          e.preventDefault();
          e.stopPropagation();
          moveGridSelection(selectedId, 0, e.shiftKey ? -1 : 1);
          return;
        }
        if (e.key === 'Escape' && selectedId) {
          e.preventDefault();
          e.stopPropagation();
          setDraft(selectedId, cellPreEditVal);
          const td = root.querySelector(`.de-cell[data-item-id="${CSS.escape(selectedId)}"]`);
          if (td) {
            const span = td.querySelector('.de-cell-text');
            if (span) span.textContent = cellPreEditVal;
            td.classList.toggle('is-formula', cellPreEditVal.startsWith('='));
            td.classList.toggle('is-num', isNumericString(cellPreEditVal));
          }
          formulaInputEl.value = cellPreEditVal;
          focusItem(selectedId);
        }
      });

      excelBarEl.replaceChildren(
        h('div', { class: 'de-range-row' },
          h('div', { class: 'de-nav-group' }, navButtons.left, navButtons.up, navButtons.down, navButtons.right),
          rangeForm,
        ),
        h('div', { class: 'de-formula-row' }, cellAddrEl, formulaInputEl, lockTagEl),
      );
    }

    syncExcelFormulaBar();
  }

  function syncExcelFormulaBar() {
    if (!isExcel() || !rangeInputEl) return;
    if (document.activeElement !== rangeInputEl) {
      rangeInputEl.value = (currentUnit && currentUnit.range) || currentRange || DEFAULT_RANGE;
    }
    const { start, end } = parseExactRange((currentUnit && currentUnit.range) || currentRange);
    navButtons.left.disabled = loadingUnit || start.col <= 1;
    navButtons.right.disabled = loadingUnit || end.col >= MAX_EXCEL_COL;
    navButtons.up.disabled = loadingUnit || start.row <= 1;
    navButtons.down.disabled = loadingUnit || end.row >= MAX_EXCEL_ROW;

    const item = selectedId ? itemById(selectedId) : null;
    const val = item ? valueOf(item.id) : '';
    cellAddrEl.textContent = item ? item.id : '—';
    updateCellAddrStyle(val);
    const canEdit = Boolean(item && item.editable && isWritable());
    formulaInputEl.disabled = !canEdit;
    if (document.activeElement !== formulaInputEl) {
      formulaInputEl.value = val;
    }
    lockTagEl.hidden = !(item && !item.editable);
    lockTagEl.title = item && !item.editable ? T.lockedCell : '';
  }

  function renderBanners() {
    const nodes = [];
    if (loadError) {
      nodes.push(h('div', { class: 'de-banner de-banner-error' },
        h('span', { class: 'de-banner-msg', text: loadError }),
        h('div', { class: 'de-banner-actions' },
          h('button', { type: 'button', class: 'de-btn', text: P.t.refresh, onclick: () => reload() }),
        ),
      ));
    }
    if (externalChanged) {
      nodes.push(h('div', { class: 'de-banner' },
        h('span', { class: 'de-banner-msg', text: T.externalDirty }),
        h('div', { class: 'de-banner-actions' },
          h('button', {
            type: 'button',
            class: 'de-btn de-ghost',
            text: T.keepEditing,
            onclick: () => { externalChanged = false; renderBanners(); },
          }),
          h('button', {
            type: 'button',
            class: 'de-btn de-primary',
            text: T.reloadLatest,
            onclick: async () => {
              if (!await confirmDiscardDrafts({ allowSave: false })) return;
              await loadState().catch(() => {});
              await loadUnit(currentUnitId, isExcel() ? currentRange : undefined, { remember: false });
              status(T.changedOutside);
            },
          }),
        ),
      ));
    }
    const others = (docState && docState.requests ? docState.requests : []).filter((r) => !requestMatchesCurrent(r));
    if (others.length) {
      for (const r of others.slice(0, 3)) {
        const where = scopeText(r.unitId, r.range);
        nodes.push(h('div', { class: 'de-banner de-banner-info' },
          h('span', { class: 'de-banner-msg', text: r.proposal ? T.otherProposal(where) : T.otherWaiting(where) }),
          h('div', { class: 'de-banner-actions' },
            r.conflict ? h('span', { class: 'de-pill bad', text: T.badgeConflict }) : null,
            h('button', { type: 'button', class: 'de-btn', text: T.view, onclick: () => jumpToRequest(r) }),
          ),
        ));
      }
    }
    bannersEl.replaceChildren(...nodes);
  }

  function renderWorkspaceLoading() {
    workspaceEl.replaceChildren(
      h('div', { class: 'de-loading', 'aria-busy': 'true' },
        h('div', { class: 'de-skel' }),
        h('div', { class: 'de-skel' }),
        h('div', { class: 'de-skel' }),
      ),
    );
  }

  function renderWorkspace() {
    if (!currentUnit) {
      workspaceEl.replaceChildren();
      return;
    }
    if (currentUnit.kind === 'word') renderWordWorkspace();
    else renderExcelWorkspace();
    syncWorkspaceMarks();
  }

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
        tools.append(revertBtn, askBtn);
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

  function renderExcelWorkspace() {
    const rows = currentUnit.rows || [];
    const cols = currentUnit.columns || [];
    if (!rows.length || !cols.length) {
      workspaceEl.replaceChildren(h('div', { class: 'de-empty-state', text: T.emptySheet }));
      return;
    }
    const byId = new Map((currentUnit.items || []).map((it) => [it.id, it]));
    const proposed = proposedItemIds();

    const headRow = h('tr', {}, h('th', { class: 'de-corner', text: '' }));
    for (const col of cols) {
      headRow.append(h('th', { 'data-col-hdr': col, text: col }));
    }

    const tbody = h('tbody');
    for (const rNum of rows) {
      const tr = h('tr', {}, h('th', { class: 'de-row-hdr', 'data-row-hdr': String(rNum), text: String(rNum) }));
      for (const col of cols) {
        const id = `${col}${rNum}`;
        const item = byId.get(id) || { id, value: '', editable: false };
        const val = valueOf(id);
        const td = h('td', {
          class: `de-cell${item.editable ? '' : ' is-locked'}${selectedId === id ? ' is-selected' : ''}${drafts.has(id) ? ' is-dirty' : ''}${proposed.has(id) ? ' is-proposed' : ''}${val.startsWith('=') ? ' is-formula' : ''}${isNumericString(val) ? ' is-num' : ''}`,
          'data-item-id': id,
          'data-col': col,
          'data-row': String(rNum),
          tabindex: selectedId === id ? '0' : '-1',
          title: cellTooltip(item, val),
        }, h('span', { class: 'de-cell-text', text: val }));

        td.addEventListener('mousedown', () => {
          if (editingCellId === id) return;
          selectItem(id);
        });
        td.addEventListener('dblclick', () => {
          if (item.editable && isWritable()) startCellEdit(id);
        });
        td.addEventListener('keydown', (e) => {
          if (editingCellId === id || e.isComposing) return;
          if ((e.metaKey || e.ctrlKey) && e.key.toLowerCase() === 's') {
            e.preventDefault();
            e.stopPropagation();
            saveEdits();
            return;
          }
          if (e.key === 'ArrowUp') { e.preventDefault(); e.stopPropagation(); moveGridSelection(id, 0, -1); return; }
          if (e.key === 'ArrowDown') { e.preventDefault(); e.stopPropagation(); moveGridSelection(id, 0, 1); return; }
          if (e.key === 'ArrowLeft') { e.preventDefault(); e.stopPropagation(); moveGridSelection(id, -1, 0); return; }
          if (e.key === 'ArrowRight') { e.preventDefault(); e.stopPropagation(); moveGridSelection(id, 1, 0); return; }
          if (e.key === 'Enter' || e.key === 'F2') {
            e.preventDefault();
            e.stopPropagation();
            if (item.editable && isWritable()) startCellEdit(id);
            return;
          }
          if ((e.key === 'Backspace' || e.key === 'Delete') && item.editable && isWritable()) {
            e.preventDefault();
            e.stopPropagation();
            setDraft(id, '');
            const span = td.querySelector('.de-cell-text');
            if (span) span.textContent = '';
            td.title = cellTooltip(item, '');
            td.classList.remove('is-formula', 'is-num');
            syncExcelFormulaBar();
            return;
          }
          // Printable character starts editing directly (like native spreadsheets).
          if (!e.ctrlKey && !e.metaKey && !e.altKey && e.key.length === 1 && item.editable && isWritable()) {
            e.preventDefault();
            e.stopPropagation();
            startCellEdit(id, e.key);
          }
        });

        tr.append(td);
      }
      tbody.append(tr);
    }

    const table = h('table', { class: 'de-grid', role: 'grid' }, h('thead', {}, headRow), tbody);
    workspaceEl.replaceChildren(h('div', { class: 'de-sheet-wrap' }, table));
  }

  /** Lightweight class & badge sync without destroying active inputs or scroll positions. */
  function syncWorkspaceMarks() {
    if (!active || !currentUnit) return;
    const proposed = proposedItemIds();

    if (isWord()) {
      for (const row of workspaceEl.querySelectorAll('.de-para')) {
        const id = row.dataset.itemId;
        const dirty = drafts.has(id);
        const prop = proposed.has(id);
        row.classList.toggle('is-selected', id === selectedId);
        row.classList.toggle('is-dirty', dirty);
        row.classList.toggle('is-proposed', prop);
        const revertBtn = row.querySelector('[data-role="revert-item"]');
        if (revertBtn) revertBtn.hidden = !dirty;
        const flags = row.querySelector('.de-para-flags');
        if (flags) {
          let dirtyEl = flags.querySelector('[data-flag="dirty"]');
          if (dirty && !dirtyEl) {
            dirtyEl = h('span', { class: 'de-flag dirty', 'data-flag': 'dirty', text: '*' });
            flags.append(dirtyEl);
          } else if (!dirty && dirtyEl) dirtyEl.remove();

          let propEl = flags.querySelector('[data-flag="proposed"]');
          if (prop && !propEl) {
            propEl = h('span', { class: 'de-flag proposed', 'data-flag': 'proposed', text: T.badgeProposal });
            flags.append(propEl);
          } else if (!prop && propEl) propEl.remove();
        }
      }
      return;
    }

    if (isExcel()) {
      const selAddr = selectedId ? parseCellAddr(selectedId) : null;
      const selCol = selAddr ? colToLetters(selAddr.col) : '';
      const selRow = selAddr ? String(selAddr.row) : '';
      for (const th of workspaceEl.querySelectorAll('[data-col-hdr]')) {
        th.classList.toggle('is-active-hdr', th.dataset.colHdr === selCol);
      }
      for (const th of workspaceEl.querySelectorAll('[data-row-hdr]')) {
        th.classList.toggle('is-active-hdr', th.dataset.rowHdr === selRow);
      }
      for (const td of workspaceEl.querySelectorAll('.de-cell')) {
        const id = td.dataset.itemId;
        const isSel = id === selectedId;
        td.classList.toggle('is-selected', isSel);
        td.classList.toggle('is-dirty', drafts.has(id));
        td.classList.toggle('is-proposed', proposed.has(id));
        td.setAttribute('tabindex', isSel ? '0' : '-1');
      }
    }
  }

  // ------------------------------------------------------------------ AI collaboration dock
  function renderAiDock() {
    if (!active || !docState) {
      aiEl.replaceChildren();
      return;
    }
    const keepScroll = aiEl.scrollTop;
    // Preserve composer focus/selection if the user is actively typing in the ask textarea.
    const prevAsk = aiEl.querySelector('.de-ask-area');
    const wasAskFocused = prevAsk && document.activeElement === prevAsk;
    const prevSelStart = wasAskFocused ? prevAsk.selectionStart : null;
    const prevSelEnd = wasAskFocused ? prevAsk.selectionEnd : null;

    const nodes = [];
    const scopeEl = h('div', { class: 'de-ai-scope', 'data-role': 'ai-scope' });
    fillAiScope(scopeEl);

    const askBtn = !composer && isWritable() && currentUnit
      ? h('button', {
        type: 'button',
        class: 'de-btn de-primary',
        disabled: loadingUnit,
        onclick: () => openComposer(),
      }, iconEl('spark'), T.askAi)
      : null;

    nodes.push(h('div', { class: 'de-ai-head' }, scopeEl, askBtn));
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
    const tid = activeTargetId();
    if (tid) {
      container.replaceChildren(
        h('span', { class: 'de-scope-chip' },
          h('span', { text: T.targetLabel(tid) }),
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
      container.replaceChildren(h('span', { text: T.noSelection(scopeText(currentUnitId, currentRange)) }));
    }
  }

  function syncAiScope() {
    const scopeEl = aiEl.querySelector('[data-role="ai-scope"]');
    if (scopeEl) fillAiScope(scopeEl);
  }

  function syncAiDraftHint() {
    const hint = aiEl.querySelector('[data-role="draft-hint"]');
    if (!hint) return;
    hint.hidden = drafts.size === 0;
    const msg = hint.querySelector('.de-banner-msg');
    if (msg) msg.textContent = T.draftHint(drafts.size);
  }

  function renderComposer() {
    const scope = scopeText(currentUnitId, currentRange);
    const infoPanel = h('div', { class: 'de-info-panel', text: T.sendNote, hidden: !composer.infoOpen });
    const infoBtn = h('button', {
      type: 'button',
      class: 'de-btn de-icon',
      title: T.dataInfo,
      'aria-label': T.dataInfo,
      'aria-expanded': String(Boolean(composer.infoOpen)),
      onclick: () => {
        composer.infoOpen = !composer.infoOpen;
        infoPanel.hidden = !composer.infoOpen;
        infoBtn.setAttribute('aria-expanded', String(composer.infoOpen));
      },
    }, iconEl('info'));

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
        h('span', { text: T.targetLabel(composer.targetId) }),
        h('button', {
          type: 'button',
          title: T.clearTarget,
          'aria-label': T.clearTarget,
          text: '×',
          onclick: () => { composer.targetId = null; renderAiDock(); },
        }),
      )
      : null;

    const draftHint = h('div', { class: 'de-banner', 'data-role': 'draft-hint', hidden: drafts.size === 0 },
      h('span', { class: 'de-banner-msg', text: T.draftHint(drafts.size) }),
      h('div', { class: 'de-banner-actions' },
        h('button', { type: 'button', class: 'de-btn', text: T.saveFirst, onclick: () => saveEdits() }),
      ),
    );

    requestAnimationFrame(() => autoGrow(area, 140));

    return h('div', { class: 'de-card is-focus' },
      h('div', { class: 'de-card-head' }, iconEl('spark'), h('b', { text: T.askTitle(scope) }), h('span', { class: 'de-spacer' }), infoBtn),
      infoPanel,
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
      card.append(h('span', { class: 'de-scope-chip' }, h('span', { text: T.targetLabel(r.targetId) })));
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
        r.conflict ? h('span', { class: 'de-pill bad', text: T.badgeConflict }) : h('span', { class: 'de-pill ok', text: T.badgeProposal }),
      ),
    );

    if (p && p.summary) card.append(h('div', { class: 'de-summary', text: p.summary }));

    const diffList = h('div', { class: 'de-diff' });
    for (const ch of changes) {
      diffList.append(h('div', { class: 'de-diff-item' },
        h('button', {
          type: 'button',
          class: 'de-diff-id',
          text: ch.id,
          onclick: () => focusItem(ch.id),
        }),
        renderDiffContent(ch.before || '', ch.after || ''),
      ));
    }
    card.append(diffList);

    const discardDisabled = busyReq || Boolean(docState && docState.disconnected);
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

  // ------------------------------------------------------------------ Host event wiring
  // Intercept top-bar Undo and Export clicks in capture phase while active so deck.js's bubble listeners never fire.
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

  // Prevent #viewer's preview keyboard shortcuts (=, +, -, 0, arrows) from hijacking editor typing / grid navigation.
  root.addEventListener('keydown', (e) => {
    if (!active) return;
    if ((e.metaKey || e.ctrlKey) && e.key.toLowerCase() === 's') {
      e.preventDefault();
      e.stopPropagation();
      if (drafts.size > 0) saveEdits();
      return;
    }
    const inText = e.target && (e.target.tagName === 'INPUT' || e.target.tagName === 'TEXTAREA' || e.target.isContentEditable);
    if ((e.metaKey || e.ctrlKey) && !e.shiftKey && e.key.toLowerCase() === 'z' && !inText && drafts.size === 0 && isWritable() && docState && docState.undo) {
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

    if (!switching && opts.slideId && opts.slideId !== currentUnitId) {
      if (!await confirmDiscardDrafts()) return;
    }

    if (!active) {
      savedStageHidden = els.stage.hidden;
      savedZoomHidden = [els.zoomOut.hidden, els.zoomFit.hidden, els.zoomIn.hidden];
    }

    active = true;
    els.stage.hidden = true;
    els.empty.hidden = true;
    els.zoomOut.hidden = true;
    els.zoomFit.hidden = true;
    els.zoomIn.hidden = true;
    if (editorPane) editorPane.hidden = true;
    undoBtn.hidden = false;
    exportBtn.hidden = false;
    root.hidden = false;

    if (switching) {
      docState = { docId: record.docId, name: record.name, path: record.path, kind: record.editor || record.kind, units: [], requests: [], readOnly: true, undo: null };
      currentUnit = null;
      currentUnitId = null;
      currentRange = DEFAULT_RANGE;
      sheetRanges.clear();
      drafts.clear();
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
      await loadState(record.docId);
    } catch (error) {
      if (!active || mine !== openSeq) return;
      loadError = (error && error.message) || P.t.failed;
      status(loadError, true);
      renderAll();
      return;
    }
    if (!active || mine !== openSeq) return;

    const targetUnit = opts.slideId
      || (!switching && currentUnitId && unitById(currentUnitId) ? currentUnitId : null)
      || (docState.lastUnitId && unitById(docState.lastUnitId) ? docState.lastUnitId : null)
      || (docState.units[0] && docState.units[0].id);

    const sameAlreadyLoaded = !switching && currentUnit && currentUnit.id === targetUnit && drafts.size > 0;
    if (sameAlreadyLoaded) {
      renderAll();
    } else if (targetUnit) {
      await loadUnit(targetUnit, isExcel() ? (sheetRanges.get(targetUnit) || DEFAULT_RANGE) : undefined, { remember: Boolean(opts.slideId) });
    } else {
      renderAll({ rebuildWorkspace: true });
    }

    startTickTimer();
    schedulePoll();
  }

  function close() {
    if (!active) return;
    active = false;
    clearTimeout(pollTimer);
    clearInterval(tickTimer);
    if (modalOpenByUs) closeModal();

    docState = null;
    currentUnit = null;
    currentUnitId = null;
    currentRange = DEFAULT_RANGE;
    sheetRanges.clear();
    drafts.clear();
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
    toolbarEl.replaceChildren();
    excelBarEl.hidden = true;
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
    els.meta.textContent = docState && (docState.disconnected || docState.readOnly)
      ? (docState.disconnected ? T.disconnected : T.readOnly)
      : '';
    els.meta.title = els.meta.textContent;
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
    els.empty.hidden = true;
  }

  async function step(delta) {
    if (!active || !docState || !docState.units || !docState.units.length) return;
    const idx = docState.units.findIndex((u) => u.id === currentUnitId);
    const next = docState.units[idx + delta];
    if (next) await navigateUnit(next.id, isExcel() ? (sheetRanges.get(next.id) || DEFAULT_RANGE) : undefined, { remember: true });
  }

  async function select(unitId) {
    if (!active || !docState || !unitById(unitId)) return;
    await navigateUnit(unitId, isExcel() ? (sheetRanges.get(unitId) || DEFAULT_RANGE) : undefined, { remember: true });
  }

  async function reload() {
    if (!active || !docState) return;
    if (!await confirmDiscardDrafts()) return;
    await loadState().catch((e) => status((e && e.message) || P.t.failed, true));
    if (!active) return;
    const validUnit = (currentUnitId && unitById(currentUnitId)) ? currentUnitId : (docState.units[0] && docState.units[0].id);
    await loadUnit(validUnit, isExcel() ? currentRange : undefined, { remember: false });
    status(P.t.updated || T.changedOutside);
  }

  async function fileChanged() {
    if (!active || !docState) return;
    const prevVersion = currentUnit && currentUnit.version;
    await loadState().catch(() => {});
    if (!active || !currentUnitId) return;
    const id = docIdOf();
    const targetUnit = unitById(currentUnitId) ? currentUnitId : (docState.units[0] && docState.units[0].id);
    if (!targetUnit) return;

    if (drafts.size === 0) {
      await loadUnit(targetUnit, isExcel() ? currentRange : undefined, { remember: false });
      if (currentUnit && currentUnit.version !== prevVersion) {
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
      if (active && probe && probe.version !== prevVersion) {
        externalChanged = true;
        renderBanners();
      }
    } catch {
      if (active) {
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
    if (req && !requestMatchesCurrent(req) && drafts.size === 0) {
      await loadUnit(req.unitId, isExcel() ? (req.range || DEFAULT_RANGE) : undefined, { remember: true, focusId: req.targetId });
    } else {
      renderAll();
    }
    schedulePoll();
  }

  function requestsChanged() {
    if (active && docState && (docState.requests || []).some((r) => r.status === 'waiting')) {
      pollNow();
    }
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
    if (active) autoGrowAllWordInputs();
  }

  window.OfficeDocumentEditor = {
    active: () => active,
    open,
    close,
    chrome,
    step,
    select,
    reload,
    fileChanged,
    leave,
    proposal,
    requestsChanged,
    locale,
    relayout,
  };
  syncLang();
})();
