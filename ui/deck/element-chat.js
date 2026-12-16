// The menu and conversation of one text box, the current slide and scrolling.
// Part of the presentation editor: scripts/build.cjs joins ui/deck/*.js into one function, so
// these files share their variables.

// ------------------------------------------------------------------ element menu and chat
// A point can hit several text boxes. The picker lists them in front-to-back order.
// "Ask for a change" opens a chat anchored to the element: what was asked about it, the AI's
// proposals (apply / discard), and a box for the next request. Follow-ups continue the thread.

const hasText = (shape) => shape.paragraphs.some((p) => p.text.trim());
const shapeText = (shape, n) => {
  const text = shape.paragraphs.map((p) => p.text).join(' ').replace(/\s+/g, ' ').trim();
  return text.length > n ? `${text.slice(0, n)}…` : text;
};
let pop = null; // { slideId, mode, shapeId?, draft?, shapeIds?, point? }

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

function openTextBox(slideId, shape) {
  if (deck.readOnly) { closePop(); status(T.readOnly); return; }
  if (!shape.editable) { openPop(slideId, shape.id, 'menu'); return; }
  closePop();
  editShape(shape.id);
}

function pickTextBox(slideId, shapes, point) {
  closePop();
  pop = { slideId, mode: 'pick', shapeIds: shapes.map((shape) => shape.id), point };
  renderPop();
}

function renderPicker(layer, model) {
  const { slideId, shapeIds, point } = pop;
  const shapes = shapeIds.map((id) => model.shapes.find((shape) => shape.id === id)).filter((shape) => shape?.editable);
  if (shapes.length < 2) { closePop(); return; }
  const menu = h('div', { class: 'elmenu box-picker', role: 'group', 'aria-label': T.chooseBox },
    h('b', { class: 'pick-title', text: T.chooseBox }),
    shapes.map((shape) => {
      const name = shapeLabel(shape);
      const text = shapeText(shape, 60);
      return h('button', { type: 'button', class: 'mi', title: `${name} · ${text}`, 'data-shape-id': shape.id,
        onclick: () => openTextBox(slideId, shape),
      }, h('span', {}, h('b', { text: name }), h('small', { text })));
    }));
  menu.addEventListener('keydown', (e) => {
    if (e.key !== 'Escape') return;
    e.preventDefault();
    closePop();
    list.querySelector(`.slide.current .box[data-shape-id="${CSS.escape(shapeIds[0])}"]`)?.focus();
  });
  layer.replaceChildren(menu);
  const view = els.viewer.getBoundingClientRect();
  const frame = layer.getBoundingClientRect();
  menu.style.maxWidth = `${Math.max(0, view.width - 8)}px`;
  menu.style.maxHeight = `${Math.max(0, Math.min(240, view.height - 8))}px`;
  const x = frame.left + frame.width * point.x;
  const y = frame.top + frame.height * point.y;
  const left = Math.max(view.left + 4, Math.min(x, view.right - menu.offsetWidth - 4));
  const top = y + 6 + menu.offsetHeight <= view.bottom - 4 ? y + 6 : y - 6 - menu.offsetHeight;
  menu.style.left = `${left - frame.left}px`;
  menu.style.top = `${Math.max(view.top + 4, top) - frame.top}px`;
  menu.querySelector('button')?.focus({ preventScroll: true });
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
  box.replaceChildren(...nodes);
}

function clampPop(el, slideEl) {
  requestAnimationFrame(() => {
    const sr = slideEl.getBoundingClientRect();
    const er = el.getBoundingClientRect();
    let dx = 0;
    if (er.right > sr.right - 4) dx -= er.right - (sr.right - 4);
    if (er.left + dx < sr.left + 4) dx += (sr.left + 4) - (er.left + dx);
    if (dx) el.style.left = dx < 0 ? `calc(${el.style.left} - ${Math.round(-dx)}px)` : `calc(${el.style.left} + ${Math.round(dx)}px)`;
    if (!document.body.classList.contains('inline')) {
      const vr = els.viewer.getBoundingClientRect();
      if (er.bottom > vr.bottom - 4 && er.top - er.height > vr.top + 4 && el.style.top) {
        const overflow = Math.round(er.bottom - (vr.bottom - 4));
        el.style.top = `calc(${el.style.top} - ${overflow}px)`;
      }
    }
  });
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
  if (pop.mode === 'pick') { renderPicker(layer, model); return; }
  if (!shape) { closePop(); return; }
  const b = shape.box || { x: 0, y: 0, w: 1, h: 0 };
  const below = pop.mode === 'chat' || b.y + b.h < 0.62;
  const place = (el) => {
    el.style.left = `${Math.min(Math.max(b.x, 0), 0.96) * 100}%`;
    if (below) { el.style.top = `calc(${(b.y + b.h) * 100}% + 6px)`; el.style.bottom = ''; }
    else { el.style.bottom = `calc(${(1 - b.y) * 100}% + 6px)`; el.style.top = ''; }
  };
  if (pop.mode === 'menu') {
    const items = [];
    if (!deck.readOnly && !deckAiOff()) items.push(h('button', { type: 'button', class: 'mi', onclick: () => openPop(pop.slideId, pop.shapeId, 'chat') }, iconEl('spark'), T.menuAsk));
    if (shape.editable && !deck.readOnly) items.push(h('button', { type: 'button', class: 'mi secondary', onclick: () => { const id = pop.shapeId; closePop(); editShape(id); } }, iconEl('edit'), T.menuEdit));
    if (!shape.editable) items.push(h('div', { class: 'scope', text: T.locked[shape.reason] || T.locked.special }));
    const menu = h('div', { class: 'elmenu', role: 'menu' }, ...items);
    place(menu);
    layer.replaceChildren(menu);
    clampPop(menu, slideEl);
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
  const area = h('textarea', { rows: '1', placeholder: elementThread(pop.slideId, pop.shapeId).length ? T.followPlaceholder : T.chatPlaceholder });
  area.value = pop.draft || '';
  const send = h('button', { type: 'button', class: 'primary send-btn', title: T.send, 'aria-label': T.send, disabled: !area.value.trim() }, iconEl('up'));
  area.addEventListener('input', () => { pop.draft = area.value; send.disabled = !area.value.trim(); autoGrow(area, 120); });
  area.addEventListener('keydown', (e) => {
    if (e.key === 'Enter' && !e.shiftKey && !e.isComposing) { e.preventDefault(); if (!send.disabled) send.click(); }
    if (e.key === 'Escape') { e.preventDefault(); closePop(); }
  });
  send.addEventListener('click', () => sendElement(area, send));
  const name = shapeLabel(shape);
  const chat = h('div', { class: 'elchat', 'data-shape': pop.shapeId, role: 'dialog', 'aria-label': name },
    h('div', { class: 'elhead' }, iconEl('spark'), h('b', { text: name }), h('span', { class: 'spacer' }),
      h('button', { type: 'button', class: 'icon ghost', title: T.close, 'aria-label': T.close, onclick: closePop }, iconEl('close'))),
    h('div', { class: 'elquote', text: shapeText(shape, 140) }),
    thread,
    h('div', { class: 'elinput-wrap' }, h('div', { class: 'elinput' }, area, send)));
  place(chat);
  layer.replaceChildren(chat);
  requestAnimationFrame(() => {
    autoGrow(area, 120);
    clampPop(chat, slideEl);
    if (!document.body.classList.contains('inline')) {
      quietUntil = Date.now() + 400; // revealing the chat is not the user scrolling to another slide
      chat.scrollIntoView({ block: 'nearest' });
    }
  });
}

async function sendElement(area, button) {
  const valid = P.guardEdit();
  const text = area.value.trim();
  if (!text || !pop) return;
  const { slideId, shapeId } = pop;
  button.disabled = true;
  status(T.sending, false, null, 0);
  try {
    const model = await modelOf(slideId, false);
    if (!valid() || !model) return;
    const meta = slideMeta(slideId);
    const thread = elementThread(slideId, shapeId);
    const last = thread.length ? thread[thread.length - 1].r : null;
    const r = await P.ask('deck-ask', {
      docId: deckId(), slideId, baseVersion: model.version, instruction: text,
      selection: { shapeId }, ...(last ? { replaces: last.requestId } : {}),
    });
    if (!valid()) return;
    status('');
    if (!r.sent && r.fallback) {
      fallback = { requestId: r.request.requestId, text: r.fallback.text, reason: r.fallback.reason };
      copyText(fallback.text);
    }
    if (pop) pop.draft = '';
    area.value = '';
    autoGrow(area, 120);
    area.placeholder = T.followPlaceholder;
    await loadState();
    if (!valid()) return;
    renderAll();
    schedulePoll();
    if (meta) status('');
  } catch (error) {
    if (!valid()) return;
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
  const valid = P.guardEdit();
  const changed = slideId !== currentId;
  const previous = currentId;
  if (changed && pop?.mode === 'pick') closePop();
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
      // Keep explicit navigation selected until the user scrolls.
      userScrolling = false;
      quietUntil = Date.now() + (opts.smooth && shown ? 900 : 250);
      el.scrollIntoView({ block: 'start', behavior: opts.smooth && shown ? 'smooth' : 'auto' });
    }
  }
  renderPanel();
  P.renderChrome();
  try {
    await modelOf(slideId, changed && !document.body.classList.contains('inline'));
  } catch (error) {
    status(error.message || P.t.failed, true);
    return;
  }
  if (valid() && currentId === slideId) { renderSlide(slideId); renderPanel(); }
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
let userScrolling = false;
for (const event of ['wheel', 'touchmove', 'keydown', 'pointerdown']) {
  els.viewer.addEventListener(event, () => { userScrolling = true; }, { passive: true });
}
function trackScroll() {
  if (!userScrolling || scrollRaf || !active || document.body.classList.contains('inline') || Date.now() < quietUntil) return;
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
