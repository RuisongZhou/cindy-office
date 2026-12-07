'use strict';
// Presentation editor for .pptx, shared by the Office sidebar tab and the editor card. It plugs
// into task.js through OfficePreview.hooks and talks to main.js with the same ask() channel.
//
// - All slides in one scrolling column; images load as they come into view. The slide in the
//   middle of the view is the current slide (outlined), the one "Ask AI" works on.
// - Text boxes of the current slide are outlined on it; clicking one opens a small editor
//   for its text. Saving writes <name>.edited.pptx (the original is never changed).
// - "Ask AI to change this slide" pins the slide id and its version and adds the request to the
//   conversation; the panel below shows only requests and the AI's proposals (before / after,
//   apply, discard, conflicts). Applied changes can be undone.

(() => {
  const P = window.OfficePreview;
  if (!P) return;
  const { els, hooks } = P;

  const TEXT = {
    en: {
      slideLabel: (n, title) => `${n}${title ? ` · ${title}` : ''}`,
      slides: (n) => `${n} slide${n === 1 ? '' : 's'}`,
      editingCopy: (p) => `editing copy ${p}`,
      originalKept: 'changes are saved to a copy',
      readOnly: 'read-only (plan mode)',
      hidden: 'Hidden slide — not shown in the slide show and not rendered. Click a text box below to edit it.',
      roles: { title: 'Title', subtitle: 'Subtitle', body: 'Body', text: 'Text box', footer: 'Footer' },
      locked: { footer: 'Footers, dates and slide numbers are kept as they are.', special: 'This is special content (for example an equation); it is kept as it is.' },
      fixedParas: 'Animated paragraph by paragraph: change the text, keep the number of paragraphs.',
      editTitle: (n, name) => `Slide ${n} · ${name}`,
      editHint: 'Enter starts a new paragraph, Shift+Enter a line break.',
      save: 'Save', saving: 'Saving…', saved: (p) => `Saved to ${p}.`,
      clickToEdit: 'Click a dashed box on the slide to edit its text.',
      current: 'Current slide',
      askAi: 'Ask AI to change this slide', askTitle: (n) => `Ask AI · slide ${n}`,
      askPlaceholder: 'What should change? For example: make the title shorter and rewrite the three points for a status report.',
      send: 'Send', cancel: 'Cancel', sending: 'Adding the request to the conversation…',
      selected: 'Selected', clearSel: 'Clear selection',
      boxSel: (name) => `text box ${name}`,
      noRequests: (n) => `Slide ${n}. Proposals from the AI appear here.`,
      waiting: (n) => `Waiting for the AI · slide ${n}`, requestFor: (n) => `Change request · slide ${n}`,
      waitingNote: 'The request is in the conversation. The proposal appears here; you decide whether to apply it.',
      waitingStale: 'You changed this slide after sending; the proposal will be marked as a conflict.',
      manualNote: 'The request could not be added to the conversation, so it was copied. Paste it into the message box and send it.',
      copyAgain: 'Copy again', copied: 'Copied.', copyFailed: 'Copy it from the box below.',
      stopWaiting: 'Stop waiting',
      proposalFor: (n) => `Proposal · slide ${n}`,
      goSlide: (n) => `Go to slide ${n}`,
      badgeProposal: 'proposal', badgeWaiting: 'waiting for AI', badgeConflict: 'conflict',
      prog: {
        sending: () => 'Adding the request to the conversation…',
        sent: (t) => `In the conversation, waiting for the AI to start (${t}).`,
        queued: (t) => `Queued: the AI is still working on earlier messages and will take this one next (${t}).`,
        working: (t) => `The AI is working on this request (${t}).`,
        read: (t) => `The AI is working on this request and has read this slide (${t}).`,
        approval: () => 'The AI is waiting for you to approve an action in the conversation; it continues after you allow or deny it.',
        question: () => 'The AI asked you a question in the conversation; it continues after you answer.',
        ended: () => 'The AI finished its turn without sending a proposal. Its reply may be in the conversation.',
        failed: () => 'The AI\'s turn ended with an error; no proposal came back.',
        interrupted: () => 'The AI\'s turn was interrupted; no proposal came back.',
        withdrawn: () => 'The message was withdrawn from the conversation queue.',
        manual: () => 'The request could not be added to the conversation; it has to be pasted and sent there.',
      },
      progLong: ' It has been a while; check the conversation.',
      short: { sending: 'sending', sent: 'waiting for AI', queued: 'queued', working: 'AI working', approval: 'needs you', question: 'needs you', ended: 'no proposal', withdrawn: 'withdrawn', manual: 'to paste' },
      askAgain: 'Ask again',
      elapsed: (s) => (s < 60 ? `${s}s` : s < 3600 ? `${Math.floor(s / 60)}m ${s % 60}s` : `${Math.floor(s / 3600)}h ${Math.floor((s % 3600) / 60)}m`),
      apply: 'Apply', discard: 'Discard', applying: 'Applying…',
      applied: (n) => `Applied to slide ${n}.`, discarded: 'Proposal discarded.',
      conflict: 'This slide changed after the AI started (by you or another edit). Applying now could overwrite those changes.',
      regenerate: 'Ask again from the latest version',
      afterLoading: 'Rendering the result…', afterFailed: 'The result could not be rendered; compare the text instead.',
      afterLabel: 'After applying',
      undo: 'Undo the last change', undone: (n) => `Undid the last change on slide ${n}.`,
      export: 'Download the presentation', exporting: (p) => `Preparing ${p}…`,
      exported: (name, p) => `Downloaded ${name}. It is also in the task's folder: ${p}.`,
      exportNoDownload: (p) => `The presentation is in the task's folder: ${p}.`,
      conflictTitle: 'The slide changed',
      conflictBody: 'This slide was changed elsewhere since it was loaded. Your edit was not saved; the latest version is shown now.',
      ok: 'OK',
      changedOutside: 'The presentation changed — showing the latest version.',
      unsupportedHere: (list) => `Kept as is on this slide: ${list}.`,
      kinds: { chart: 'chart', table: 'table', smartart: 'SmartArt', picture: 'picture', media: 'video/audio', ink: 'ink', object: 'embedded object' },
      loadingSlide: 'Loading…', slideFailed: 'This slide could not be rendered.',
      stripHidden: 'Hidden', stripBack: 'Earlier slides', stripMore: 'Later slides', stripFailed: 'Not available', stripOpen: (n) => `Open slide ${n}`,
      menuAsk: 'Ask for a change', menuEdit: 'Edit text', close: 'Close', view: 'Open',
      chatPlaceholder: 'How should this change? For example: make it shorter and more formal.',
      followPlaceholder: 'Keep going, for example: shorter still.',
      chatEmpty: 'Describe the change; the request goes into the conversation and the proposal comes back here.',
      states: { applied: 'applied', discarded: 'discarded', superseded: 'followed up', undone: 'undone', cancelled: 'stopped' },
    },
    zh: {
      slideLabel: (n, title) => `${n}${title ? ` · ${title}` : ''}`,
      slides: (n) => `${n} 页`,
      editingCopy: (p) => `正在编辑副本 ${p}`,
      originalKept: '修改会另存为副本',
      readOnly: '只读（计划模式）',
      hidden: '隐藏页：放映时不显示，也不渲染。点下面的文本框可以编辑文字。',
      roles: { title: '标题', subtitle: '副标题', body: '正文', text: '文本框', footer: '页脚' },
      locked: { footer: '页脚、日期和页码保持原样。', special: '这是特殊内容（如公式），保持原样。' },
      fixedParas: '按段落设置了动画：只改文字，段落数不变。',
      editTitle: (n, name) => `第 ${n} 页 · ${name}`,
      editHint: '回车另起一段，Shift+回车段内换行。',
      save: '保存', saving: '正在保存…', saved: (p) => `已保存到 ${p}。`,
      clickToEdit: '点幻灯片上的虚线框，就能直接改文字。',
      current: '当前页',
      askAi: '让 AI 修改此页', askTitle: (n) => `让 AI 修改 · 第 ${n} 页`,
      askPlaceholder: '想怎么改？例如：把标题改短，下面三条改成更适合汇报的表达。',
      send: '发送', cancel: '取消', sending: '正在把请求加入对话…',
      selected: '已选', clearSel: '清除选择',
      boxSel: (name) => `文本框 ${name}`,
      noRequests: (n) => `第 ${n} 页。AI 的修改建议会显示在这里。`,
      waiting: (n) => `等待 AI · 第 ${n} 页`, requestFor: (n) => `修改请求 · 第 ${n} 页`,
      waitingNote: '请求已加入对话。建议会显示在这里，由你决定是否应用。',
      waitingStale: '发出请求后你又改了这一页，建议回来时会标为版本冲突。',
      manualNote: '没能把请求直接加入对话，已复制修改指令。粘贴到输入框发送即可。',
      copyAgain: '再次复制', copied: '已复制。', copyFailed: '请从下面的框里复制。',
      stopWaiting: '不再等待',
      proposalFor: (n) => `修改建议 · 第 ${n} 页`,
      goSlide: (n) => `转到第 ${n} 页`,
      badgeProposal: '有修改建议', badgeWaiting: '等待 AI', badgeConflict: '版本冲突',
      prog: {
        sending: () => '正在把请求加入对话…',
        sent: (t) => `已加入对话，等 AI 开始处理（已等 ${t}）。`,
        queued: (t) => `排队中：AI 还在处理前面的消息，轮到后会处理这条（已等 ${t}）。`,
        working: (t) => `AI 正在处理这条请求（${t}）。`,
        read: (t) => `AI 正在处理这条请求，已读取这一页（${t}）。`,
        approval: () => 'AI 在对话里等你批准一个操作，批准或拒绝后才会继续。',
        question: () => 'AI 在对话里问了你一个问题，回答后才会继续。',
        ended: () => 'AI 这一轮已经结束，但没有交回修改建议，回复可能在对话里。',
        failed: () => 'AI 这一轮出错了，没有交回修改建议。',
        interrupted: () => '这一轮被中断了，没有交回修改建议。',
        withdrawn: () => '这条消息已从对话队列撤回。',
        manual: () => '没能自动加入对话，需要把修改指令粘贴到对话里发送。',
      },
      progLong: '已经很久了，可以到对话里看看。',
      short: { sending: '发送中', sent: '等待 AI', queued: '排队中', working: 'AI 处理中', approval: '等你批准', question: '等你回答', ended: '没有交回建议', withdrawn: '已撤回', manual: '待粘贴' },
      askAgain: '再问一次',
      elapsed: (s) => (s < 60 ? `${s} 秒` : s < 3600 ? `${Math.floor(s / 60)} 分 ${s % 60} 秒` : `${Math.floor(s / 3600)} 小时 ${Math.floor((s % 3600) / 60)} 分`),
      apply: '应用', discard: '放弃', applying: '正在应用…',
      applied: (n) => `已应用到第 ${n} 页。`, discarded: '已放弃这条建议。',
      conflict: 'AI 处理期间，这一页又被改过（你或其他修改）。现在应用可能覆盖这些改动。',
      regenerate: '基于最新版重新生成',
      afterLoading: '正在生成效果图…', afterFailed: '效果图没能生成，请对照文字改动。',
      afterLabel: '应用后的效果',
      undo: '撤销上一次修改', undone: (n) => `已撤销第 ${n} 页的上一次修改。`,
      export: '下载演示文稿', exporting: (p) => `正在准备 ${p}…`,
      exported: (name, p) => `已下载 ${name}。它也保存在任务文件夹：${p}。`,
      exportNoDownload: (p) => `演示文稿保存在任务文件夹：${p}。`,
      conflictTitle: '这一页已被改过',
      conflictBody: '这一页在载入后被别处改过，你这次的修改没有保存；现在显示的是最新版本。',
      ok: '知道了',
      changedOutside: '演示文稿有改动，已显示最新版本。',
      unsupportedHere: (list) => `本页保持原样的对象：${list}。`,
      kinds: { chart: '图表', table: '表格', smartart: 'SmartArt', picture: '图片', media: '音视频', ink: '墨迹', object: '嵌入对象' },
      loadingSlide: '正在载入…', slideFailed: '这一页没能渲染出来。',
      stripHidden: '隐藏页', stripBack: '前面的页', stripMore: '后面的页', stripFailed: '无法显示', stripOpen: (n) => `打开第 ${n} 页`,
      menuAsk: '提出修改要求', menuEdit: '编辑文字', close: '关闭', view: '查看',
      chatPlaceholder: '这一处想怎么改？例如：改短一点，语气更正式。',
      followPlaceholder: '继续说，例如：再短一点。',
      chatEmpty: '说说想怎么改；请求会加入对话，AI 的修改建议会回到这里。',
      states: { applied: '已应用', discarded: '已放弃', superseded: '已追加要求', undone: '已撤销', cancelled: '已停止' },
    },
  };
  let T = TEXT.en;
  const syncLang = () => { T = TEXT[P.lang] || TEXT.en; };

  // ------------------------------------------------------------------ state
  let active = false;
  let deck = null;          // deck-state result
  let currentId = null;     // slide in the middle of the view
  const models = new Map(); // slideId -> deck-slide result (text boxes), for the current version
  const images = new Map(); // slideId -> { version, src } | { version, failed }
  const loading = new Set();
  let selectedShape = null;
  let selection = null;     // { shapeId, text } text the user selected while editing a box
  let composer = null;      // { slideId, slideNumber, baseVersion, text, selection, replaces }
  let fallback = null;      // { requestId, text, reason }
  const afterImages = new Map(); // requestId -> { state, src }
  let focusRequest = null;
  let pollTimer = 0;
  let observer = null;
  let scrollRaf = 0;

  const editor = document.getElementById('editor');
  const thumbsEl = document.getElementById('thumbs');
  const undoBtn = document.getElementById('undo');
  const exportBtn = document.getElementById('export');
  const modal = document.getElementById('modal');
  const dialog = document.getElementById('dialog');
  const list = document.createElement('div');
  list.id = 'slides';
  els.viewer.append(list);

  const h = (tag, attrs, ...children) => {
    const el = document.createElement(tag);
    for (const [k, v] of Object.entries(attrs || {})) {
      if (v === undefined || v === null || v === false) continue;
      if (k === 'class') el.className = v;
      else if (k === 'text') el.textContent = v;
      else if (k.startsWith('on')) el.addEventListener(k.slice(2), v);
      else el.setAttribute(k, v === true ? '' : v);
    }
    for (const c of children.flat()) if (c !== null && c !== undefined && c !== false) el.append(c.nodeType ? c : document.createTextNode(String(c)));
    return el;
  };

  function status(text, error, action) {
    P.setStatus(text, error);
    if (action) els.status.append(h('button', { type: 'button', onclick: action.run, text: action.label }));
  }

  function showDialog(nodes) {
    dialog.replaceChildren(...nodes);
    modal.hidden = false;
  }
  function closeDialog() { modal.hidden = true; dialog.replaceChildren(); }
  function dialogAsk(title, body, buttons) {
    return new Promise((resolve) => {
      showDialog([
        h('p', { class: 't', text: title }),
        h('p', { text: body }),
        h('div', { class: 'actions' }, buttons.map((b) => h('button', {
          type: 'button', class: b.primary ? 'primary' : '', text: b.label,
          onclick: () => { closeDialog(); resolve(b.value); },
        }))),
      ]);
      const primary = dialog.querySelector('button.primary');
      if (primary) primary.focus();
    });
  }
  modal.addEventListener('keydown', (e) => { if (e.key === 'Escape') { const cancel = dialog.querySelector('[data-cancel]') || dialog.querySelector('.actions button:last-child'); if (cancel) cancel.click(); } });

  // ------------------------------------------------------------------ text model helpers

  const original = (shape) => shape.paragraphs.map((p) => p.text);
  const same = (a, b) => a.length === b.length && a.every((x, i) => x === b[i]);

  /** Paragraphs from a contenteditable body: block children are paragraphs, <br> inside is a line break. */
  function readBody(body) {
    const paras = [];
    let currentText = null;
    const flushInline = () => { if (currentText !== null) { paras.push(currentText); currentText = null; } };
    const inlineText = (node) => {
      if (node.nodeType === 3) return node.nodeValue;
      if (node.nodeName === 'BR') return '\n';
      return Array.from(node.childNodes).map(inlineText).join('');
    };
    for (const node of Array.from(body.childNodes)) {
      if (node.nodeType === 1 && (node.nodeName === 'DIV' || node.nodeName === 'P')) {
        flushInline();
        let text = inlineText(node);
        if (text.endsWith('\n')) text = text.slice(0, -1); // trailing <br> placeholder
        paras.push(text);
      } else {
        currentText = (currentText || '') + inlineText(node);
      }
    }
    flushInline();
    return paras.length ? paras : [''];
  }

  function fillBody(body, paragraphs, levels) {
    body.replaceChildren(...paragraphs.map((text, i) => {
      const div = document.createElement('div');
      const lines = text.split('\n');
      lines.forEach((line, k) => { if (k) div.append(document.createElement('br')); if (line) div.append(document.createTextNode(line)); });
      if (!text || text.endsWith('\n')) div.append(document.createElement('br'));
      const level = levels && levels[i];
      if (level) div.style.paddingLeft = `${Math.min(level, 8) * 14}px`;
      return div;
    }));
  }

  // ------------------------------------------------------------------ token diff
  function tokens(text) {
    return text.match(/[　-鿿가-힯＀-￯]|[A-Za-z0-9_À-ɏ'’-]+|\s+|[^\sA-Za-z0-9_　-鿿]/g) || [];
  }
  function diffTokens(a, b) {
    const x = tokens(a); const y = tokens(b);
    if (x.length * y.length > 400000) return [['del', a], ['ins', b]];
    const n = x.length; const m = y.length;
    const dp = Array.from({ length: n + 1 }, () => new Uint16Array(m + 1));
    for (let i = n - 1; i >= 0; i--) for (let j = m - 1; j >= 0; j--) dp[i][j] = x[i] === y[j] ? dp[i + 1][j + 1] + 1 : Math.max(dp[i + 1][j], dp[i][j + 1]);
    const out = [];
    const push = (kind, text) => { const last = out[out.length - 1]; if (last && last[0] === kind) last[1] += text; else out.push([kind, text]); };
    let i = 0; let j = 0;
    while (i < n && j < m) {
      if (x[i] === y[j]) { push('eq', x[i]); i++; j++; }
      else if (dp[i + 1][j] >= dp[i][j + 1]) { push('del', x[i]); i++; }
      else { push('ins', y[j]); j++; }
    }
    while (i < n) push('del', x[i++]);
    while (j < m) push('ins', y[j++]);
    return out;
  }
  /** Pair before/after paragraphs like the writer does: equal ones anchor, the rest pair in order. */
  function pairParagraphs(before, after) {
    const n = before.length; const m = after.length;
    const dp = Array.from({ length: n + 1 }, () => new Array(m + 1).fill(0));
    for (let i = n - 1; i >= 0; i--) for (let j = m - 1; j >= 0; j--) dp[i][j] = before[i] === after[j] ? dp[i + 1][j + 1] + 1 : Math.max(dp[i + 1][j], dp[i][j + 1]);
    const anchors = []; let i = 0; let j = 0;
    while (i < n && j < m) { if (before[i] === after[j]) { anchors.push([i, j]); i++; j++; } else if (dp[i + 1][j] >= dp[i][j + 1]) i++; else j++; }
    anchors.push([n, m]);
    const rows = []; let oi = 0; let nj = 0;
    for (const [ai, aj] of anchors) {
      const olds = before.slice(oi, ai); const news = after.slice(nj, aj);
      for (let q = 0; q < Math.max(olds.length, news.length); q++) {
        if (q < olds.length && q < news.length) rows.push({ kind: 'mod', a: olds[q], b: news[q] });
        else if (q < olds.length) rows.push({ kind: 'del', a: olds[q] });
        else rows.push({ kind: 'add', b: news[q] });
      }
      if (ai < n) rows.push({ kind: 'eq', a: before[ai] });
      oi = ai + 1; nj = aj + 1;
    }
    return rows;
  }
  function diffLine(row) {
    const line = h('div', { class: `dline${row.kind === 'del' ? ' gone' : ''}` });
    if (row.kind === 'eq') line.append(row.a);
    else if (row.kind === 'del') line.append(h('del', { text: row.a || ' ' }));
    else if (row.kind === 'add') line.append(h('ins', { text: row.b || ' ' }));
    else {
      const parts = diffTokens(row.a, row.b);
      const kept = parts.filter(([kind]) => kind === 'eq').reduce((n, [, text]) => n + text.trim().length, 0);
      // Mostly rewritten: old line, then new line, reads better than interleaved fragments.
      if (kept < 0.4 * Math.max(row.a.trim().length, row.b.trim().length)) {
        const box = h('div', {});
        box.append(h('div', { class: 'dline gone' }, h('del', { text: row.a })), h('div', { class: 'dline' }, h('ins', { text: row.b })));
        return box;
      }
      for (const [kind, text] of parts) line.append(kind === 'eq' ? text : h(kind, { text }));
    }
    return line;
  }

  // ------------------------------------------------------------------ loading

  const deckId = () => (deck && deck.docId) || (P.doc && P.doc.docId);
  const slideMeta = (id) => (deck ? deck.slides.find((s) => s.slideId === id) : null);
  const current = () => slideMeta(currentId);

  async function loadState() {
    deck = await P.ask('deck-state', { docId: deckId() });
    // Text models and images of slides whose version changed are stale.
    for (const [id, model] of models) { const meta = slideMeta(id); if (!meta || meta.version !== model.version) models.delete(id); }
    window.dispatchEvent(new Event('office-deck-changed'));
    return deck;
  }

  async function openDeck(summary, opts) {
    syncLang();
    const switching = !deck || deck.docId !== summary.docId;
    active = true;
    document.body.classList.add('deck');
    editor.hidden = false;
    thumbsEl.hidden = true;
    undoBtn.hidden = false;
    exportBtn.hidden = false;
    if (switching) {
      deck = { docId: summary.docId, slides: [], requests: [] };
      currentId = null; models.clear(); images.clear(); loading.clear();
      selection = null; selectedShape = null; composer = null; fallback = null;
      list.replaceChildren();
      clearStrip();
    }
    try {
      await loadState();
    } catch (error) {
      status(error.message || P.t.failed, true);
      return;
    }
    renderList();
    const target = (opts && opts.slideId) || (!switching && currentId) || deck.lastSlideId || (deck.slides[0] && deck.slides[0].slideId);
    // Sent here from the card's strip while this deck is open: glide to the slide.
    setCurrent(target, { scroll: true, smooth: !switching && Boolean(opts && opts.slideId) });
    revealInStrip(target);
    schedulePoll();
  }

  function closeDeck() {
    if (!active) return;
    active = false;
    deck = null; currentId = null; composer = null; fallback = null;
    models.clear(); images.clear(); loading.clear();
    document.body.classList.remove('deck');
    editor.hidden = true;
    undoBtn.hidden = true;
    exportBtn.hidden = true;
    list.replaceChildren();
    clearStrip();
    if (observer) observer.disconnect();
    clearTimeout(pollTimer);
  }

  /** The text boxes of one slide (cached per version). */
  async function modelOf(slideId, remember) {
    const meta = slideMeta(slideId);
    const cached = models.get(slideId);
    if (cached && meta && cached.version === meta.version && !remember) return cached;
    const model = await P.ask('deck-slide', { docId: deckId(), slideId, remember: Boolean(remember) });
    models.set(slideId, model);
    if (meta) Object.assign(meta, { version: model.version, title: model.title });
    return model;
  }

  /** The picture of one slide, loaded once per version, when it scrolls into view. */
  async function loadImage(slideId) {
    const meta = slideMeta(slideId);
    if (!meta || !meta.page || loading.has(slideId)) return;
    const have = images.get(slideId);
    if (have && have.version === meta.version) return;
    loading.add(slideId);
    const docId = deckId();
    try {
      const data = await P.ask('page', { docId, page: meta.page });
      if (!active || deckId() !== docId) return;
      images.set(slideId, { version: meta.version, src: `data:${data.image.mimeType};base64,${data.image.data}` });
      P.setDoc({ docId: data.docId, name: data.name, path: data.path, kind: data.kind, family: data.family, pageCount: data.pageCount, page: data.page, labels: null, modifiedAt: data.modifiedAt, renderer: data.renderer || null });
    } catch {
      images.set(slideId, { version: meta.version, failed: true });
    } finally {
      loading.delete(slideId);
    }
    renderSlide(slideId);
  }

  async function reload() {
    if (!active) return;
    await loadState().catch(() => {});
    if (currentId && !slideMeta(currentId)) currentId = null;
    renderList();
    setCurrent(currentId || deck.lastSlideId || (deck.slides[0] && deck.slides[0].slideId), {});
  }

  // ------------------------------------------------------------------ the slide column

  function renderList() {
    if (!active || !deck) return;
    const ids = deck.slides.map((s) => s.slideId).join(',');
    if (list.dataset.ids !== ids) {
      list.dataset.ids = ids;
      pop = null;
      const ratio = deck.size && deck.size.width && deck.size.height ? `${deck.size.width} / ${deck.size.height}` : '16 / 9';
      list.style.setProperty('--slide-ratio', ratio);
      list.replaceChildren(...deck.slides.map((s) => h('section', { class: 'slide', 'data-id': s.slideId, onclick: (e) => { if (!e.target.closest('.box,button')) setCurrent(s.slideId, {}); } },
        h('div', { class: 'sframe' }, h('img', { alt: '', hidden: true }), h('div', { class: 'sboxes' }), h('div', { class: 'snote' }), h('div', { class: 'sbadge' }), h('div', { class: 'spop' })))));
      if (observer) observer.disconnect();
      observer = new IntersectionObserver((entries) => {
        for (const entry of entries) if (entry.isIntersecting) loadImage(entry.target.dataset.id);
      }, { root: document.body.classList.contains('inline') ? null : els.viewer, rootMargin: '400px 0px' });
      for (const el of list.children) observer.observe(el);
    }
    for (const s of deck.slides) renderSlide(s.slideId);
    renderStrip();
  }

  // ------------------------------------------------------------------ the card's slide strip
  // In the card's compact view the deck is a sideways row of small slides, each about a quarter
  // of the card's width. With more slides than fit, the row scrolls, and the slides near an edge
  // with more beyond it recede: smaller, fainter and tucked under their neighbours, so the deck
  // trails off instead of being cut. Clicking a slide shows it in the right sidebar.
  const smalls = new Map(); // slideId -> { version, src } | { version, failed }
  const wanted = new Set(); // slides that came near the visible part of the row
  let smallsLoading = false;
  let stripObserver = null;
  let stripRaf = 0;
  const row = h('div', { class: 'srow' });
  const navButton = (dir) => {
    const b = h('button', { type: 'button', class: `snav ${dir < 0 ? 'prev' : 'next'}`, tabindex: '-1',
      onclick: () => row.scrollBy({ left: dir * Math.max(row.clientWidth * 0.75, 120), behavior: 'smooth' }) });
    b.innerHTML = `<svg class="ico" viewBox="0 0 24 24" aria-hidden="true"><path d="${dir < 0 ? 'M15 6l-6 6 6 6' : 'M9 6l6 6-6 6'}"/></svg>`;
    return b;
  };
  const navPrev = navButton(-1);
  const navNext = navButton(1);
  const strip = P.embed ? h('div', { id: 'strip' }, row, navPrev, navNext) : null;
  if (strip) {
    els.viewer.prepend(strip);
    row.addEventListener('scroll', () => { if (!stripRaf) stripRaf = requestAnimationFrame(() => { stripRaf = 0; shapeStrip(); }); }, { passive: true });
    new ResizeObserver(() => shapeStrip()).observe(row);
  }

  function renderStrip() {
    if (!strip || !active || !deck) return;
    syncLang();
    navPrev.setAttribute('aria-label', T.stripBack);
    navNext.setAttribute('aria-label', T.stripMore);
    const ids = deck.slides.map((s) => s.slideId).join(',');
    if (row.dataset.ids !== ids) {
      row.dataset.ids = ids;
      row.replaceChildren(...deck.slides.map((s) => h('button', { type: 'button', class: 'sslot', 'data-id': s.slideId, onclick: () => openFromStrip(s.slideId) },
        h('span', { class: 'st' }, h('img', { alt: '', hidden: true, draggable: 'false' }), h('span', { class: 'stnote' }), h('span', { class: 'stdot' })))));
      if (stripObserver) stripObserver.disconnect();
      stripObserver = new IntersectionObserver((entries) => {
        let added = false;
        for (const e of entries) if (e.isIntersecting && !wanted.has(e.target.dataset.id)) { wanted.add(e.target.dataset.id); added = true; }
        if (added) loadSmalls();
      }, { root: row, rootMargin: '0px 60%' });
      for (const el of row.children) stripObserver.observe(el);
    }
    strip.style.setProperty('--slide-ratio', deck.size && deck.size.width && deck.size.height ? `${deck.size.width} / ${deck.size.height}` : '16 / 9');
    for (const slot of row.children) {
      const meta = slideMeta(slot.dataset.id);
      if (!meta) continue;
      const small = smalls.get(meta.slideId);
      const st = slot.firstChild;
      const img = st.querySelector('img');
      const note = st.querySelector('.stnote');
      slot.classList.toggle('current', meta.slideId === currentId);
      slot.title = T.slideLabel(meta.number, meta.title);
      slot.setAttribute('aria-label', T.stripOpen(meta.number));
      st.classList.toggle('off', !meta.page);
      st.classList.toggle('loading', Boolean(meta.page && !(small && (small.src || small.failed))));
      if (!meta.page) { img.hidden = true; note.textContent = T.stripHidden; }
      else if (small && small.src) { if (img.getAttribute('src') !== small.src) img.src = small.src; img.hidden = false; note.textContent = ''; }
      else { img.hidden = true; note.textContent = small && small.failed ? T.stripFailed : ''; }
      const reqs = deck.requests.filter((r) => r.slideId === meta.slideId);
      const state = !reqs.length ? '' : reqs.some((r) => r.conflict || (!r.proposal && stuck(phaseOf(r)))) ? 'bad' : reqs.some((r) => r.proposal) ? 'ok' : 'wait';
      st.querySelector('.stdot').className = `stdot ${state}`.trim();
    }
    shapeStrip();
    loadSmalls();
  }

  /** Small pictures for the slides near the visible part of the row, a few at a time. */
  async function loadSmalls() {
    if (!strip || smallsLoading || !active || !deck) return;
    const fresh = (s) => { const x = smalls.get(s.slideId); return x && x.version === s.version; };
    const need = deck.slides.filter((s) => s.page && wanted.has(s.slideId) && !fresh(s));
    if (!need.length) return;
    const run = [need[0]];
    for (const s of need.slice(1)) { if (s.page !== run[run.length - 1].page + 1 || run.length >= 8) break; run.push(s); }
    const byPage = new Map(run.map((s) => [s.page, { slideId: s.slideId, version: s.version }]));
    const docId = deckId();
    let got = 0;
    smallsLoading = true;
    try {
      const out = await P.ask('deck-thumbs', { docId, from: run[0].page, count: run.length });
      if (!active || deckId() !== docId) return;
      for (const image of out.images || []) {
        const at = byPage.get(image.page);
        if (at) { smalls.set(at.slideId, { version: at.version, src: `data:${image.mimeType};base64,${image.data}` }); got++; }
      }
    } catch { /* marked below */ } finally {
      smallsLoading = false;
    }
    if (!active || deckId() !== docId) return;
    if (!got) for (const s of run) smalls.set(s.slideId, { version: s.version, failed: true });
    renderStrip();
  }

  /** Slides near an edge with more beyond it shrink, fade and slip under their neighbours. */
  function shapeStrip() {
    if (!strip || !row.children.length) return;
    const W = row.clientWidth;
    const tw = row.firstChild.offsetWidth;
    if (!W || !tw) return;
    const left = row.scrollLeft;
    const max = row.scrollWidth - W;
    const zone = Math.min(tw, W * 0.25);
    // The effect fades out as the row reaches its end, so the first and last slides show whole.
    const onRight = Math.min(Math.max((max - left) / (tw * 0.75), 0), 1);
    const onLeft = Math.min(Math.max(left / (tw * 0.75), 0), 1);
    const n = row.children.length;
    let i = 0;
    for (const slot of row.children) {
      const c = slot.offsetLeft - left + tw / 2;
      let p = 0;
      let dir = 0;
      if (c > W - zone) { p = Math.min((c - (W - zone)) / zone, 2.2) * onRight; dir = -1; }
      else if (c < zone) { p = Math.min((zone - c) / zone, 2.2) * onLeft; dir = 1; }
      const st = slot.firstChild;
      if (p < 0.01) {
        st.style.transform = ''; st.style.opacity = ''; st.style.visibility = ''; slot.style.zIndex = String(n + 1);
      } else {
        st.style.transformOrigin = dir < 0 ? 'left center' : 'right center';
        st.style.transform = `translateX(${(dir * tw * 0.55 * p).toFixed(1)}px) scale(${(1 - 0.22 * p).toFixed(3)})`;
        const opacity = Math.max(1 - 0.45 * p, 0);
        st.style.opacity = opacity.toFixed(2);
        st.style.visibility = opacity < 0.15 ? 'hidden' : ''; // about two per edge, then gone (and not clickable)
        slot.style.zIndex = String(dir < 0 ? n - i : i + 1);
      }
      i++;
    }
    strip.classList.toggle('more-left', left > 2);
    strip.classList.toggle('more-right', max - left > 2);
  }

  /** Scroll the row so a slide sits in its middle. */
  function revealInStrip(slideId) {
    if (!strip || !slideId) return;
    const slot = row.querySelector(`.sslot[data-id="${CSS.escape(slideId)}"]`);
    if (!slot || !row.clientWidth) return;
    row.scrollLeft = slot.offsetLeft + slot.offsetWidth / 2 - row.clientWidth / 2;
    shapeStrip();
  }

  function clearStrip() {
    if (!strip) return;
    smalls.clear(); wanted.clear();
    row.replaceChildren(); row.dataset.ids = '';
  }

  /** A slide clicked in the strip: the right sidebar opens the deck there (an open one scrolls to it). */
  function openFromStrip(slideId) {
    setCurrent(slideId, {});
    if (P.embed && P.embed.openAt) P.embed.openAt(slideId);
  }

  function badgeFor(slideId) {
    const reqs = deck.requests.filter((r) => r.slideId === slideId);
    if (!reqs.length) return null;
    if (reqs.some((r) => r.conflict)) return h('span', { class: 'pill bad', text: T.badgeConflict });
    if (reqs.some((r) => r.proposal)) return h('span', { class: 'pill ok', text: T.badgeProposal });
    return statusPill(reqs[reqs.length - 1]);
  }

  // ------------------------------------------------------------------ where a waiting request is

  const phaseOf = (r) => {
    const p = r.progress;
    if (!p) return null;
    if (p.phase === 'ended') return p.outcome === 'failed' ? 'failed' : (p.outcome === 'interrupted' || p.outcome === 'cancelled') ? 'interrupted' : 'ended';
    return p.phase;
  };
  const stuck = (phase) => ['ended', 'failed', 'interrupted', 'withdrawn'].includes(phase);

  /** One line saying where the request is, with the time it has been waiting or worked on. */
  function progressText(r) {
    const phase = phaseOf(r);
    if (!phase || !T.prog[phase]) return T.waitingNote;
    const key = phase === 'working' && r.progress.read ? 'read' : phase;
    const seconds = r.progress.since ? Math.max(0, Math.round((Date.now() - r.progress.since) / 1000)) : 0;
    const text = T.prog[key](T.elapsed(seconds));
    return ['sent', 'queued', 'working'].includes(phase) && seconds > 600 ? `${text} ${T.progLong}` : text;
  }

  function statusPill(r) {
    const phase = phaseOf(r);
    const text = (phase && T.short[phase === 'failed' || phase === 'interrupted' ? 'ended' : phase]) || T.badgeWaiting;
    return h('span', { class: `pill ${stuck(phase) ? 'bad' : 'wait'}`, text });
  }

  // The waiting time counts up on screen between refreshes.
  setInterval(() => {
    if (!active || !deck) return;
    for (const el of document.querySelectorAll('[data-progress]')) {
      const r = deck.requests.find((x) => x.requestId === el.dataset.progress);
      if (r) el.textContent = progressText(r);
    }
  }, 1000);

  function renderSlide(slideId) {
    const el = list.querySelector(`.slide[data-id="${CSS.escape(slideId)}"]`);
    const meta = slideMeta(slideId);
    if (!el || !meta) return;
    const isCurrent = slideId === currentId;
    el.classList.toggle('current', isCurrent);
    // No number or title above the slide; only a request on it shows, as a tag in its corner.
    const badge = badgeFor(slideId);
    el.querySelector('.sbadge').replaceChildren(...(badge ? [badge] : []));
    el.setAttribute('aria-label', T.slideLabel(meta.number, meta.title));
    const img = el.querySelector('img');
    const note = el.querySelector('.snote');
    const image = images.get(slideId);
    const frame = el.querySelector('.sframe');
    frame.classList.toggle('hiddenSlide', !meta.page);
    if (!meta.page) {
      img.hidden = true;
      note.textContent = T.hidden;
    } else if (image && image.src) {
      if (img.getAttribute('src') !== image.src) img.src = image.src;
      img.hidden = false;
      img.alt = T.slideLabel(meta.number, meta.title);
      note.textContent = image.version === meta.version ? '' : T.loadingSlide;
    } else {
      img.hidden = true;
      note.textContent = image && image.failed ? T.slideFailed : T.loadingSlide;
    }
    if (image && image.version !== meta.version) loadImage(slideId);
    renderBoxes(el, slideId);
  }

  function renderBoxes(el, slideId) {
    const layer = el.querySelector('.sboxes');
    const meta = slideMeta(slideId);
    const model = models.get(slideId);
    layer.replaceChildren();
    if (slideId !== currentId || !model) return;
    const proposed = new Set();
    for (const r of deck.requests) if (r.slideId === slideId && r.proposal) for (const c of r.proposal.changes) proposed.add(c.shapeId);
    if (!meta.page) {
      // Hidden slides have no picture: offer their text boxes as buttons.
      layer.classList.add('chips');
      for (const shape of model.shapes) {
        if (!hasText(shape)) continue;
        layer.append(h('button', { type: 'button', class: 'small', text: shapeText(shape, 24) || shape.name, onclick: () => openPop(slideId, shape.id, 'menu') }));
      }
      return;
    }
    layer.classList.remove('chips');
    // Empty decorative shapes are not offered; smaller boxes sit on top so labels inside panels stay reachable.
    const shapes = model.shapes.filter((x) => x.box && hasText(x)).sort((a, b) => b.box.w * b.box.h - a.box.w * a.box.h);
    for (const shape of shapes) {
      const b = shape.box;
      const label = `${T.roles[shape.role] || T.roles.text}${shape.name ? ` · ${shape.name}` : ''}`;
      const box = h('button', {
        type: 'button', class: `box${shape.editable ? '' : ' locked'}${selectedShape === shape.id ? ' selected' : ''}${proposed.has(shape.id) ? ' changed' : ''}`,
        title: shapeText(shape, 80) || label, 'aria-label': label, onclick: (e) => { e.stopPropagation(); openPop(slideId, shape.id, 'menu'); },
      });
      box.style.left = `${b.x * 100}%`; box.style.top = `${b.y * 100}%`; box.style.width = `${b.w * 100}%`; box.style.height = `${b.h * 100}%`;
      layer.append(box);
    }
  }

  // ------------------------------------------------------------------ element menu and chat
  // Click an element on the slide: a small menu offers "Ask for a change" and "Edit text".
  // "Ask for a change" opens a chat anchored to the element: what was asked about it, the AI's
  // proposals (apply / discard), and a box for the next request. Follow-ups continue the thread.

  const hasText = (shape) => shape.paragraphs.some((p) => p.text.trim());
  const shapeText = (shape, n) => {
    const text = shape.paragraphs.map((p) => p.text).join(' ').replace(/\s+/g, ' ').trim();
    return text.length > n ? `${text.slice(0, n)}…` : text;
  };
  let pop = null; // { slideId, shapeId, mode: 'menu' | 'chat', draft }

  function closePop() {
    if (!pop) return;
    const el = list.querySelector(`.slide[data-id="${CSS.escape(pop.slideId)}"] .spop`);
    if (el) el.replaceChildren();
    pop = null;
    selectedShape = null;
    if (currentId) renderSlide(currentId);
  }

  async function openPop(slideId, shapeId, mode) {
    if (slideId !== currentId) await setCurrent(slideId, {});
    if (pop && (pop.slideId !== slideId)) closePop();
    pop = { slideId, shapeId, mode, draft: pop && pop.shapeId === shapeId ? pop.draft : '' };
    selectedShape = shapeId;
    selection = null;
    renderSlide(slideId);
    renderPop();
    if (mode === 'chat') {
      const area = list.querySelector('.elchat textarea');
      if (area) area.focus();
    }
  }

  /** Requests about one element, oldest first: closed ones as history, open ones as cards. */
  function elementThread(slideId, shapeId) {
    const mine = (r) => r.slideId === slideId && r.selection && r.selection.shapeId === shapeId;
    const closed = (deck.history || []).filter(mine).map((r) => ({ closed: true, r }));
    const open = deck.requests.filter(mine).map((r) => ({ closed: false, r }));
    return [...closed, ...open].sort((a, b) => a.r.createdAt - b.r.createdAt);
  }

  function renderThread(box, slideId, shapeId) {
    const items = elementThread(slideId, shapeId);
    const nodes = [];
    for (const { closed, r } of items) {
      if (closed) {
        nodes.push(h('div', { class: 'bubble user' }, h('span', { text: r.instruction || '' }), h('span', { class: 'pill', text: T.states[r.status] || r.status })));
        if (r.summary) nodes.push(h('div', { class: 'bubble ai', text: r.summary }));
      } else {
        nodes.push(h('div', { class: 'bubble user', text: r.instruction || '' }));
        nodes.push(r.proposal ? renderProposal(r, true) : renderWaiting(r, true));
      }
    }
    if (!items.length) nodes.push(h('div', { class: 'scope', text: T.chatEmpty }));
    box.replaceChildren(...nodes);
  }

  function renderPop() {
    if (!pop || !active) return;
    const slideEl = list.querySelector(`.slide[data-id="${CSS.escape(pop.slideId)}"]`);
    const model = models.get(pop.slideId);
    const shape = model && model.shapes.find((x) => x.id === pop.shapeId);
    const layer = slideEl && slideEl.querySelector('.spop');
    if (!layer) { closePop(); return; }
    if (!model) {
      // The slide changed (for example a proposal was applied): keep the chat, reload its text.
      const want = pop;
      modelOf(pop.slideId, false).then(() => { if (pop === want) renderPop(); }).catch(() => {});
      return;
    }
    if (!shape) { closePop(); return; }
    // Anchor under the element, or above it when it sits low on the slide.
    const b = shape.box || { x: 0, y: 0, w: 1, h: 0 };
    // The chat always opens below; on the last slide it extends the scroll area while it is open.
    const below = pop.mode === 'chat' || b.y + b.h < 0.62;
    const place = (el) => {
      el.style.left = `${Math.min(Math.max(b.x, 0), 0.98) * 100}%`;
      if (below) { el.style.top = `calc(${(b.y + b.h) * 100}% + 6px)`; el.style.bottom = ''; }
      else { el.style.bottom = `calc(${(1 - b.y) * 100}% + 6px)`; el.style.top = ''; }
    };
    if (pop.mode === 'menu') {
      const items = [];
      if (!deck.readOnly) items.push(h('button', { type: 'button', class: 'mi', onclick: () => openPop(pop.slideId, pop.shapeId, 'chat') }, h('span', { class: 'spark', text: '✦' }), T.menuAsk));
      if (shape.editable && !deck.readOnly) items.push(h('button', { type: 'button', class: 'mi', onclick: () => { const id = pop.shapeId; closePop(); editShape(id); } }, h('span', { class: 'spark', text: '✎' }), T.menuEdit));
      if (!shape.editable) items.push(h('div', { class: 'scope', text: T.locked[shape.reason] || T.locked.special }));
      const menu = h('div', { class: 'elmenu', role: 'menu' }, ...items);
      place(menu);
      layer.replaceChildren(menu);
      // keep the menu inside the slide horizontally
      requestAnimationFrame(() => { const over = menu.getBoundingClientRect().right - slideEl.getBoundingClientRect().right; if (over > 0) menu.style.left = `calc(${menu.style.left} - ${over + 4}px)`; });
      return;
    }
    const existing = layer.querySelector('.elchat');
    if (existing && existing.dataset.shape === pop.shapeId) {
      renderThread(existing.querySelector('.elthread'), pop.slideId, pop.shapeId);
      existing.querySelector('.elquote').textContent = shapeText(shape, 140);
      return;
    }
    const thread = h('div', { class: 'elthread' });
    renderThread(thread, pop.slideId, pop.shapeId);
    const area = h('textarea', { rows: '2', placeholder: elementThread(pop.slideId, pop.shapeId).length ? T.followPlaceholder : T.chatPlaceholder });
    area.value = pop.draft || '';
    const send = h('button', { type: 'button', class: 'primary small', text: T.send, disabled: !area.value.trim() });
    area.addEventListener('input', () => { pop.draft = area.value; send.disabled = !area.value.trim(); });
    area.addEventListener('keydown', (e) => {
      if (e.key === 'Enter' && !e.shiftKey && !e.isComposing) { e.preventDefault(); if (!send.disabled) send.click(); }
      if (e.key === 'Escape') { e.preventDefault(); closePop(); }
    });
    send.addEventListener('click', () => sendElement(area, send));
    const name = `${T.roles[shape.role] || T.roles.text}${shape.name ? ` · ${shape.name}` : ''}`;
    const chat = h('div', { class: 'elchat', 'data-shape': pop.shapeId, role: 'dialog', 'aria-label': name },
      h('div', { class: 'elhead' }, h('span', { class: 'spark', text: '✦' }), h('b', { text: name }), h('span', { class: 'spacer' }),
        h('button', { type: 'button', class: 'icon ghost', title: T.close, 'aria-label': T.close, text: '×', onclick: closePop })),
      h('div', { class: 'elquote', text: shapeText(shape, 140) }),
      thread,
      h('div', { class: 'elinput' }, area, send));
    place(chat);
    layer.replaceChildren(chat);
    requestAnimationFrame(() => {
      const over = chat.getBoundingClientRect().right - slideEl.getBoundingClientRect().right;
      if (over > 0) chat.style.left = `calc(${chat.style.left} - ${over + 4}px)`;
      if (!document.body.classList.contains('inline')) {
        quietUntil = Date.now() + 400; // revealing the chat is not the user scrolling to another slide
        chat.scrollIntoView({ block: 'nearest' });
      }
    });
  }

  async function sendElement(area, button) {
    const text = area.value.trim();
    if (!text || !pop) return;
    const { slideId, shapeId } = pop;
    button.disabled = true;
    status(T.sending);
    try {
      const model = await modelOf(slideId, false);
      const meta = slideMeta(slideId);
      const thread = elementThread(slideId, shapeId);
      const last = thread.length ? thread[thread.length - 1].r : null;
      const r = await P.ask('deck-ask', {
        docId: deckId(), slideId, baseVersion: model.version, instruction: text,
        selection: { shapeId }, ...(last ? { replaces: last.requestId } : {}),
      });
      status('');
      if (!r.sent && r.fallback) {
        fallback = { requestId: r.request.requestId, text: r.fallback.text, reason: r.fallback.reason };
        copyText(fallback.text);
      }
      if (pop) pop.draft = '';
      area.value = '';
      area.placeholder = T.followPlaceholder;
      await loadState();
      renderAll();
      schedulePoll();
      if (meta) status('');
    } catch (error) {
      button.disabled = false;
      if (error.code === 'VERSION_CONFLICT') { status(error.message, true); await reload(); }
      else status(error.message || P.t.failed, true);
    }
  }

  // Clicking elsewhere closes the menu, and the chat too when nothing is typed in it.
  document.addEventListener('pointerdown', (e) => {
    if (!pop || !active || !modal.hidden) return;
    if (e.target.closest('.elmenu,.elchat,.box')) return;
    if (pop.mode === 'chat' && (pop.draft || '').trim()) return;
    closePop();
  }, true);

  /** Make a slide current: outline it, show its text boxes and its AI requests. */
  async function setCurrent(slideId, opts) {
    if (!slideId || !active) return;
    const changed = slideId !== currentId;
    const previous = currentId;
    currentId = slideId;
    if (changed) { selectedShape = null; selection = null; }
    if (previous) renderSlide(previous);
    renderSlide(slideId);
    renderStrip();
    if (opts && opts.scroll && !document.body.classList.contains('inline')) {
      const el = list.querySelector(`.slide[data-id="${CSS.escape(slideId)}"]`);
      if (el) {
        // A sidebar that is not on screen yet (closed, hidden) cannot scroll: do it when it shows.
        const shown = els.viewer.clientHeight > 0 && document.visibilityState === 'visible';
        pendingReveal = shown ? null : slideId;
        // Our own scrolling must not hand "current" to a neighbouring slide.
        quietUntil = Date.now() + (opts.smooth && shown ? 900 : 250);
        el.scrollIntoView({ block: 'start', behavior: opts.smooth && shown ? 'smooth' : 'auto' });
      }
    }
    renderPanel();
    P.renderChrome();
    try {
      await modelOf(slideId, changed);
    } catch (error) {
      status(error.message || P.t.failed, true);
      return;
    }
    if (currentId === slideId) { renderSlide(slideId); renderPanel(); }
  }

  let pendingReveal = null;
  function revealPending() {
    if (!pendingReveal || !active || !els.viewer.clientHeight || document.visibilityState !== 'visible') return;
    const id = pendingReveal;
    pendingReveal = null;
    const el = list.querySelector(`.slide[data-id="${CSS.escape(id)}"]`);
    if (el && id === currentId && !document.body.classList.contains('inline')) {
      quietUntil = Date.now() + 250;
      el.scrollIntoView({ block: 'start' });
    }
  }
  new ResizeObserver(revealPending).observe(els.viewer);
  document.addEventListener('visibilitychange', revealPending);

  /** The slide whose middle is nearest the middle of the view becomes current. */
  let quietUntil = 0;
  function trackScroll() {
    if (scrollRaf || !active || document.body.classList.contains('inline') || Date.now() < quietUntil) return;
    scrollRaf = requestAnimationFrame(() => {
      scrollRaf = 0;
      const v = els.viewer;
      const slides = list.children;
      if (!slides.length) return;
      // At the top the first slide is current; elsewhere the slide crossing a line a third of the
      // way down the view. The column ends right after the last slide, so near the end the line
      // slides down to the bottom edge: every slide still gets its turn, and fully scrolled the
      // last slide is current.
      const s = v.scrollTop;
      const H = v.clientHeight;
      const max = v.scrollHeight - H;
      if (max <= 0) return; // everything fits: the slide the user clicks is current
      if (s <= 16) { if (slides[0].dataset.id !== currentId) setCurrent(slides[0].dataset.id, {}); return; }
      const f = Math.min(max < H ? s / max : Math.max(Math.min(s / H, 0.33), 1 - (max - s) / H), 1);
      const mid = v.getBoundingClientRect().top + v.clientTop + f * H - (f >= 1 ? 2 : 0);
      let best = null; let bestDist = Infinity;
      for (const el of list.children) {
        const r = el.getBoundingClientRect();
        const dist = r.top <= mid && r.bottom >= mid ? 0 : Math.min(Math.abs(r.top - mid), Math.abs(r.bottom - mid));
        if (dist < bestDist) { bestDist = dist; best = el; }
      }
      if (best && best.dataset.id !== currentId) setCurrent(best.dataset.id, {});
    });
  }
  els.viewer.addEventListener('scroll', trackScroll, { passive: true });

  const goTo = (slideId) => setCurrent(slideId, { scroll: true, smooth: true });
  const step = (delta) => {
    const i = deck ? deck.slides.findIndex((s) => s.slideId === currentId) : -1;
    const next = deck && deck.slides[i + delta];
    if (next) goTo(next.slideId);
  };

  // ------------------------------------------------------------------ editing a text box

  async function editShape(shapeId) {
    const meta = current();
    const model = meta && models.get(meta.slideId);
    const shape = model && model.shapes.find((s) => s.id === shapeId);
    if (!shape) return;
    selectedShape = shapeId;
    renderSlide(meta.slideId);
    const name = `${T.roles[shape.role] || T.roles.text}${shape.name ? ` · ${shape.name}` : ''}`;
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
    const saveBtn = h('button', { type: 'button', class: 'primary', text: T.save });
    const cancelBtn = h('button', { type: 'button', text: T.cancel, 'data-cancel': '', onclick: closeDialog });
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
      h('p', { class: 'scope', text: shape.fixedParagraphs ? `${T.fixedParas} ${T.editHint}` : T.editHint }),
      h('div', { class: 'actions' }, cancelBtn, saveBtn),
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
    status(T.saving);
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
    if (!deck || !deck.undo) return;
    try {
      const r = await P.ask('deck-undo', { docId: deckId() });
      await loadState();
      renderList();
      await setCurrent(r.slideId, { scroll: r.slideId !== currentId });
      status(T.undone(r.slideNumber));
    } catch (error) { status(error.message || P.t.failed, true); }
  }

  async function exportDeck() {
    try {
      let offset = 0; const parts = []; let info = null;
      status(T.exporting((deck && deck.editing) || (deck && deck.path) || ''));
      do {
        const r = await P.ask('deck-export', { docId: deckId(), offset });
        info = info || r;
        const bin = atob(r.data); const bytes = new Uint8Array(bin.length);
        for (let i = 0; i < bin.length; i++) bytes[i] = bin.charCodeAt(i);
        parts.push(bytes);
        offset = r.next;
      } while (offset);
      const blob = new Blob(parts, { type: 'application/vnd.openxmlformats-officedocument.presentationml.presentation' });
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
    status(T.sending);
    try {
      const r = await P.ask('deck-ask', {
        docId: deckId(), slideId: composer.slideId, baseVersion: composer.baseVersion, instruction: text,
        selection: composer.selection, replaces: composer.replaces,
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
    if (action === 'apply') status(T.applying);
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

  function schedulePoll() {
    clearTimeout(pollTimer);
    // The card has no push channel from the plugin, so it also looks for proposals made from chat.
    // The sidebar also checks while read-only, to notice the task leaving plan mode.
    if (!active || !deck || (!P.embed && !deck.readOnly && !deck.requests.some((r) => r.status === 'waiting'))) return;
    pollTimer = setTimeout(pollNow, 4000);
  }

  async function pollNow() {
    clearTimeout(pollTimer);
    if (!active || !deck) return;
    if (document.visibilityState !== 'visible') { schedulePoll(); return; }
    const seen = () => JSON.stringify([deck.readOnly, deck.requests.map((r) => [r.requestId, r.status, phaseOf(r), r.progress && r.progress.since])]);
    const before = seen();
    await loadState().catch(() => {});
    if (seen() !== before) renderAll();
    schedulePoll();
  }

  // ------------------------------------------------------------------ rendering

  function renderAll() {
    P.renderChrome();
    renderList();
    renderPanel();
    renderPop();
  }

  function chrome() {
    syncLang();
    const slides = deck ? deck.slides : [];
    const parts = [(deck && deck.path) || (P.doc && P.doc.path) || '', T.slides(slides.length)];
    if (deck && deck.readOnly) parts.push(T.readOnly);
    else parts.push(deck && deck.editing ? T.editingCopy(deck.editing) : T.originalKept);
    els.meta.textContent = parts.filter(Boolean).join(' · ');
    els.meta.title = els.meta.textContent;
    undoBtn.disabled = !deck || !deck.undo;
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
    return shape ? T.boxSel(shape.name || shape.id) : '';
  }

  /** The panel below the slides: AI requests and proposals only. */
  function renderPanel() {
    if (!active) return;
    syncLang();
    const keepScroll = editor.scrollTop;
    const meta = current();
    if (!deck || !meta) { editor.replaceChildren(); return; }
    const nodes = [];
    const mine = deck.requests.filter((r) => r.slideId === meta.slideId);
    const others = deck.requests.filter((r) => r.slideId !== meta.slideId);
    nodes.push(h('div', { class: 'phead' },
      h('span', { class: 'pmsg', text: mine.length || composer ? '' : `${T.noRequests(meta.number)} ${T.clickToEdit}` }),
      !composer && !deck.readOnly ? h('button', { type: 'button', class: 'small primary', text: T.askAi, disabled: !models.get(meta.slideId), onclick: startAsk }) : null));
    if (others.length) {
      nodes.push(h('div', { class: 'banner' }, ...others.slice(0, 3).map((r) => h('span', { class: 'msg' },
        r.proposal ? T.proposalFor(r.slideNumber) : T.waiting(r.slideNumber), ' ',
        h('button', { type: 'button', class: 'small', text: T.goSlide(r.slideNumber), onclick: () => goTo(r.slideId) })))));
    }
    if (composer) nodes.push(renderComposer());
    for (const r of mine) {
      const shapeId = r.selection && r.selection.shapeId && !r.selection.text ? r.selection.shapeId : null;
      if (!shapeId) { nodes.push(r.proposal ? renderProposal(r) : renderWaiting(r)); continue; }
      const model = models.get(r.slideId);
      const shape = model && model.shapes.find((x) => x.id === shapeId);
      const label = shape ? shapeText(shape, 28) || shape.name : (r.selection.shapeName || shapeId);
      const state = r.conflict ? h('span', { class: 'pill bad', text: T.badgeConflict }) : r.proposal ? h('span', { class: 'pill ok', text: T.badgeProposal }) : statusPill(r);
      nodes.push(h('div', { class: 'elrow' }, h('span', { class: 'spark', text: '✦' }), h('span', { class: 'elname', text: label }), state,
        h('button', { type: 'button', class: 'small', text: T.view, onclick: () => openPop(r.slideId, shapeId, 'chat') })));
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
    const area = h('textarea', { 'data-role': 'ask', placeholder: T.askPlaceholder, rows: '3' });
    area.value = composer.text || '';
    const send = h('button', { type: 'button', class: 'primary', text: T.send, disabled: !area.value.trim(), onclick: () => sendAsk(send) });
    area.addEventListener('input', () => { composer.text = area.value; send.disabled = !area.value.trim(); });
    area.addEventListener('keydown', (e) => { if (e.key === 'Enter' && (e.metaKey || e.ctrlKey)) { e.preventDefault(); if (!send.disabled) sendAsk(send); } });
    const chip = composer.selection ? h('span', { class: 'chip' },
      h('span', { text: `${T.selected}: ${selectionLabel(composer.selection)}` }),
      h('button', { type: 'button', title: T.clearSel, 'aria-label': T.clearSel, text: '×', onclick: () => { composer.selection = null; renderPanel(); } })) : null;
    const unsupported = (models.get(composer.slideId) || { unsupported: [] }).unsupported;
    let scope = null;
    if (unsupported.length) {
      const counts = {};
      for (const u of unsupported) counts[u.kind] = (counts[u.kind] || 0) + 1;
      scope = h('div', { class: 'scope', text: T.unsupportedHere(Object.entries(counts).map(([k, n]) => `${T.kinds[k] || k}${n > 1 ? ` × ${n}` : ''}`).join(P.lang === 'zh' ? '、' : ', ')) });
    }
    return h('div', { class: 'card focus' },
      h('div', { class: 'head' }, h('b', { text: T.askTitle(composer.slideNumber) })),
      chip, area, scope,
      h('div', { class: 'actions' }, h('button', { type: 'button', text: T.cancel, onclick: () => { composer = null; renderPanel(); } }), send));
  }

  function renderWaiting(r, compact) {
    const card = h('div', { class: 'card', 'data-request': r.requestId },
      h('div', { class: 'head' }, h('b', { text: T.requestFor(r.slideNumber) }), h('span', { class: 'spacer' }), statusPill(r)));
    if (!compact) card.append(h('div', { class: 'summary', text: r.instruction }));
    if (r.selection && !compact) card.append(h('span', { class: 'chip' }, h('span', { text: `${T.selected}: ${selectionLabel(r.selection)}` })));
    if (fallback && fallback.requestId === r.requestId) {
      const box = h('textarea', { readonly: true, rows: '5' });
      box.value = fallback.text;
      card.append(h('div', { class: 'banner fallback' }, h('span', { class: 'msg', text: `${T.manualNote}${fallback.reason ? ` (${fallback.reason})` : ''}` }),
        h('button', { type: 'button', class: 'small', text: T.copyAgain, onclick: () => copyText(fallback.text) })), box);
    } else {
      const phase = phaseOf(r);
      card.append(h('div', { class: `scope progress${stuck(phase) ? ' bad' : ''}`, 'data-progress': r.requestId, text: progressText(r) }));
    }
    if (r.stale) card.append(h('div', { class: 'banner' }, h('span', { class: 'msg', text: T.waitingStale })));
    const again = stuck(phaseOf(r)) && !deck.readOnly && r.instruction
      ? h('button', { type: 'button', class: 'small primary', text: T.askAgain, onclick: () => regenerate(r) }) : null;
    card.append(h('div', { class: 'actions' }, h('button', { type: 'button', class: 'small', text: T.stopWaiting, onclick: () => cancelRequest(r) }), again));
    return card;
  }

  function renderProposal(r, compact) {
    const p = r.proposal;
    const model = models.get(r.slideId);
    const card = h('div', { class: `card${r.conflict ? '' : ' focus'}`, 'data-request': r.requestId },
      h('div', { class: 'head' }, h('b', { text: T.proposalFor(r.slideNumber) }), h('span', { class: 'spacer' }),
        r.conflict ? h('span', { class: 'pill bad', text: T.conflictTitle }) : null));
    if (r.instruction && !compact) card.append(h('div', { class: 'scope', text: r.instruction }));
    if (p.summary) card.append(h('div', { class: 'summary', text: p.summary }));
    const diff = h('div', { class: 'diff' });
    for (const c of p.changes) {
      const shape = model && model.shapes.find((s) => s.id === c.shapeId);
      const name = shape ? `${T.roles[shape.role] || T.roles.text}${shape.name ? ` · ${shape.name}` : ''}` : c.name || c.shapeId;
      diff.append(h('div', { class: 'dshape' }, h('div', { class: 'dn', text: name, onclick: () => { selectedShape = c.shapeId; renderSlide(r.slideId); } }),
        ...pairParagraphs(c.before, c.after).map(diffLine)));
    }
    card.append(diff);
    const meta = slideMeta(r.slideId);
    if (meta && meta.page && !r.conflict && !compact) {
      const after = afterImages.get(r.requestId);
      const wrap = h('div', { class: 'afterWrap' });
      if (!after || after.state === 'loading') { wrap.append(h('div', { class: 'wait', text: T.afterLoading })); loadAfter(r); }
      else if (after.state === 'done') wrap.append(h('div', { class: 'scope', text: T.afterLabel }), h('img', { class: 'after', src: after.src, alt: T.afterLabel }));
      else wrap.append(h('div', { class: 'wait', text: T.afterFailed }));
      card.append(wrap);
    }
    if (r.conflict) {
      card.append(h('div', { class: 'banner' }, h('span', { class: 'msg', text: T.conflict })));
      card.append(h('div', { class: 'actions' },
        h('button', { type: 'button', class: 'small', text: T.discard, onclick: (e) => resolve(r, 'discard', e.currentTarget) }),
        h('button', { type: 'button', class: 'small primary', text: T.regenerate, onclick: () => regenerate(r) })));
    } else {
      card.append(h('div', { class: 'actions' },
        h('button', { type: 'button', text: T.discard, onclick: (e) => resolve(r, 'discard', e.currentTarget) }),
        h('button', { type: 'button', class: 'primary', text: T.apply, disabled: deck.readOnly, onclick: (e) => resolve(r, 'apply', e.currentTarget) })));
    }
    return card;
  }

  P.embedDeck = () => (active ? deck : null);
  P.currentSlide = () => (active ? currentId : null);
  undoBtn.addEventListener('click', undo);
  exportBtn.addEventListener('click', exportDeck);

  // ------------------------------------------------------------------ hooks for task.js
  Object.assign(hooks, {
    active: () => active,
    open: (summary, opts) => openDeck(summary, opts),
    close: closeDeck,
    chrome,
    step,
    select: (value) => goTo(value),
    reload: () => reload(),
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
    // The task started or ended a turn, or began or stopped waiting for the user.
    requestsChanged() {
      if (active && deck && deck.requests.some((r) => r.status === 'waiting')) pollNow();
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
})();
