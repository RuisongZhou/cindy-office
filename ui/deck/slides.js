// Loading the deck, the column of slides, the card's slide strip, request progress labels and the
// text boxes drawn on a slide. Part of the presentation editor: scripts/build.cjs joins ui/deck/*.js into one function, so
// these files share their variables.

// ------------------------------------------------------------------ loading

const deckId = () => (deck && deck.docId) || (P.doc && P.doc.docId);
const slideMeta = (id) => (deck ? deck.slides.find((s) => s.slideId === id) : null);
const current = () => slideMeta(currentId);

async function loadState() {
  const valid = P.guardEdit();
  const next = await P.ask('deck-state', { docId: deckId() });
  if (!valid() || (!active && P.embed?.standalone)) return null;
  deck = next;
  // Text models and images of slides whose version changed are stale.
  for (const [id, model] of models) { const meta = slideMeta(id); if (!meta || meta.version !== model.version) models.delete(id); }
  window.dispatchEvent(new Event('office-deck-changed'));
  if (active) chrome();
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
  exportBtn.hidden = Boolean(deck?.remote) || Boolean(P.embed?.hideExport);
  if (switching) {
    deck = { docId: summary.docId, slides: [], requests: [] };
    currentId = null; models.clear(); images.clear(); loading.clear();
    selection = null; selectedShape = null; composer = null; fallback = null;
    list.replaceChildren();
    delete list.dataset.ids; // the same deck opened again must rebuild its slides
    clearStrip();
    // Name the deck in the header now; the first slide picture can take a while to render.
    if (!P.embed || P.embed.kind !== 'card-preview') {
      P.setDoc({ docId: summary.docId, name: summary.name, path: summary.path, kind: summary.kind, pageCount: summary.pageCount || 0, page: 1, labels: null });
    }
  }
  try {
    if (!await loadState()) return;
  } catch (error) {
    status(error.message || P.t.failed, true);
    return;
  }
  exportBtn.hidden = Boolean(deck.remote) || Boolean(P.embed?.hideExport);
  renderList();
  const target = (P.embed?.standalone && !slideMeta(opts?.slideId) ? null : opts?.slideId) || (!switching && currentId) || deck.lastSlideId || (deck.slides[0] && deck.slides[0].slideId);
  // Sent here from the card's strip while this deck is open: glide to the slide.
  setCurrent(target, { scroll: true, smooth: !switching && Boolean(opts && opts.slideId) });
  revealInStrip(target);
  schedulePoll();
}

function closeDeck() {
  if (!active) return;
  active = false;
  if (P.embed?.standalone) { els.viewer.inert = editor.inert = false; closeDialog(); afterImages.clear(); }
  deck = null; currentId = null; composer = null; fallback = null;
  models.clear(); images.clear(); loading.clear();
  P.setSaveLine(null);
  document.body.classList.remove('deck');
  if (slideIndEl) { slideIndEl.hidden = true; slideIndEl.textContent = ''; }
  if (deckAskBtn) deckAskBtn.hidden = true;
  editor.replaceChildren();
  editor.hidden = true;
  undoBtn.hidden = true;
  exportBtn.hidden = true;
  list.replaceChildren();
  delete list.dataset.ids;
  clearStrip();
  if (observer) observer.disconnect();
  clearTimeout(pollTimer);
}

/** The text boxes of one slide (cached per version). */
async function modelOf(slideId, remember) {
  const meta = slideMeta(slideId);
  const cached = models.get(slideId);
  if (cached && meta && cached.version === meta.version && !remember) return cached;
  const valid = P.guardEdit();
  const model = await P.ask('deck-slide', { docId: deckId(), slideId, remember: Boolean(remember) });
  if (!valid()) return null;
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
  const valid = P.guardEdit();
  loading.set(slideId, valid);
  const docId = deckId();
  try {
    const { data, src } = await P.retryPreview(async () => {
      const data = await P.ask('page', { docId, page: meta.page });
      return { data, src: active && deckId() === docId ? await P.imageSrc(data.image) : null };
    });
    if (!active || !valid() || deckId() !== docId) return;
    images.set(slideId, { version: meta.version, src });
    P.setDoc({ docId: data.docId, name: data.name, path: data.path, kind: data.kind, family: data.family, pageCount: data.pageCount, page: data.page, labels: null, modifiedAt: data.modifiedAt, renderer: data.renderer || null });
  } catch (error) {
    if (!active || !valid() || deckId() !== docId) return;
    images.set(slideId, { version: meta.version, failed: true, message: (error && error.message) || '' });
  } finally {
    if (loading.get(slideId) === valid) {
      loading.delete(slideId);
      if (!valid() && P.embed?.editing && active) loadImage(slideId);
    }
  }
  renderSlide(slideId);
}

async function reload() {
  if (!active) return;
  if (P.embed?.standalone && els.viewer.inert) return reloadSavedSlide();
  const valid = P.guardEdit(true);
  await loadState().catch(() => {});
  if (!valid()) return;
  // A failed preview is not a cache hit after reconnecting. Re-observe just
  // these slides so a refresh retries visible pages without fetching the whole deck.
  for (const [id, image] of images) {
    if (!image.failed) continue;
    images.delete(id);
    const row = list.querySelector(`.slide[data-id="${CSS.escape(id)}"]`);
    if (row && observer) {
      observer.unobserve(row);
      observer.observe(row);
    }
  }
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
let thumbnailGeneration = 0;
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
const strip = P.embed && P.embed.kind === 'card' ? h('div', { id: 'strip', class: 'slide-strip' }, row, navPrev, navNext) : null;
if (strip) {
  els.viewer.prepend(strip);
  row.addEventListener('scroll', () => { if (!stripRaf) stripRaf = requestAnimationFrame(() => { stripRaf = 0; shapeStrip(); }); }, { passive: true });
  new ResizeObserver(() => shapeStrip()).observe(row);
}

function renderStrip() {
  if (!strip || P.embed?.standalone || !active || !deck || !document.body.classList.contains('inline')) return;
  syncLang();
  navPrev.setAttribute('aria-label', T.stripBack);
  navNext.setAttribute('aria-label', T.stripMore);
  const ids = deck.slides.map((s) => s.slideId).join(',');
  if (row.dataset.ids !== ids) {
    row.dataset.ids = ids;
    row.replaceChildren(...deck.slides.map((s) => h('button', { type: 'button', class: 'sslot', 'data-id': s.slideId, onclick: () => openFromStrip(s.slideId) },
      h('span', { class: 'st' },
        h('img', { alt: '', hidden: true, draggable: 'false' }),
        h('span', { class: 'stnote' }),
        h('span', { class: 'stnum', text: String(s.number) }),
        h('span', { class: 'stdot' })))));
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
    st.querySelector('.stnum').textContent = String(meta.number);
    const reqs = deck.requests.filter((r) => r.slideId === meta.slideId);
    const state = !reqs.length ? '' : reqs.some((r) => r.conflict || (!r.proposal && stuck(phaseOf(r)))) ? 'bad' : reqs.some((r) => r.proposal) ? 'ok' : 'wait';
    st.querySelector('.stdot').className = `stdot ${state}`.trim();
  }
  shapeStrip();
  loadSmalls();
}

/** Small pictures for the slides near the visible part of the row, a few at a time. */
async function loadSmalls() {
  if (!strip || smallsLoading || !active || !deck || !document.body.classList.contains('inline')) return;
  const fresh = (s) => { const x = smalls.get(s.slideId); return x && x.version === s.version; };
  const need = deck.slides.filter((s) => s.page && wanted.has(s.slideId) && !fresh(s));
  if (!need.length) return;
  const run = [need[0]];
  for (const s of need.slice(1)) { if (s.page !== run[run.length - 1].page + 1 || run.length >= 8) break; run.push(s); }
  const byPage = new Map(run.map((s) => [s.page, { slideId: s.slideId, version: s.version }]));
  const docId = deckId();
  const generation = thumbnailGeneration;
  let got = 0;
  smallsLoading = true;
  try {
    const out = await P.ask('deck-thumbs', { docId, from: run[0].page, count: run.length });
    for (const image of generation === thumbnailGeneration && deckId() === docId ? out.images || [] : []) {
      const at = byPage.get(image.page);
      if (!at) continue;
      let next = image;
      const src = await P.retryPreview(async () => {
        const current = next || (await P.ask('deck-thumbs', { docId, from: image.page, count: 1 })).images?.[0];
        next = null;
        return current ? P.imageSrc(current) : null;
      }).catch(() => null);
      if (generation !== thumbnailGeneration || deckId() !== docId) break;
      if (src) { smalls.set(at.slideId, { version: at.version, src }); got++; }
    }
  } catch { /* marked below */ } finally {
    smallsLoading = false;
  }
  if (!active || deckId() !== docId) return;
  if (!got && generation === thumbnailGeneration) for (const s of run) smalls.set(s.slideId, { version: s.version, failed: true });
  renderStrip();
}

/** Slides near an edge with more beyond it shrink, fade and slip under their neighbours. */
function shapeStrip() {
  if (strip) window.OfficeEditorKit.shapeStrip(strip, row);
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

function refreshProgressLabels() {
  for (const el of document.querySelectorAll('[data-progress]')) {
    const request = deck.requests.find((item) => item.requestId === el.dataset.progress);
    if (request) el.textContent = progressText(request);
  }
}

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
  const isLoading = Boolean(meta.page && (!image || (!image.src && !image.failed)));
  frame.classList.toggle('loading', isLoading);
  if (!meta.page) {
    img.hidden = true;
    note.textContent = T.hidden;
  } else if (image && image.src) {
    if (img.getAttribute('src') !== image.src) img.src = image.src;
    img.hidden = false;
    img.alt = T.slideLabel(meta.number, meta.title);
    note.textContent = '';
  } else {
    img.hidden = true;
    note.textContent = image && image.failed ? (image.message || T.slideFailed) : '';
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
  const shapes = model.shapes.filter((x) => x.box && hasText(x));
  for (const shape of shapes) {
    const b = shape.box;
    const label = shapeLabel(shape);
    const box = h('button', {
      type: 'button', class: `box${shape.editable ? '' : ' locked'}${selectedShape === shape.id ? ' selected' : ''}${proposed.has(shape.id) ? ' changed' : ''}`,
      title: shapeText(shape, 80) || label, 'aria-label': label, 'data-shape-id': shape.id,
      onclick: (event) => {
        event.stopPropagation();
        if (event.detail > 0) {
          const frame = layer.getBoundingClientRect();
          const point = { x: (event.clientX - frame.left) / frame.width, y: (event.clientY - frame.top) / frame.height };
          const hits = shapes.filter((candidate) => candidate.editable && hitsTextBox(candidate, point)).reverse();
          if (hits.length > 1) { pickTextBox(slideId, hits, point); return; }
          if (hits.length === 1) { openTextBox(slideId, hits[0]); return; }
        }
        openTextBox(slideId, shape);
      },
      oncontextmenu: (event) => { event.preventDefault(); if (!deck.readOnly) openPop(slideId, shape.id, 'menu'); },
    });
    box.style.left = `${b.x * 100}%`; box.style.top = `${b.y * 100}%`; box.style.width = `${b.w * 100}%`; box.style.height = `${b.h * 100}%`;
    if (shape.quad) drawTransformedBox(box, shape);
    layer.append(box);
  }
}

function hitsTextBox({ box, quad }, { x, y }) {
  const epsilon = 1e-6;
  if (x < box.x - epsilon || x > box.x + box.w + epsilon || y < box.y - epsilon || y > box.y + box.h + epsilon) return false;
  if (!quad) return true;
  const sides = quad.map(([ax, ay], i) => {
    const [bx, by] = quad[(i + 1) % quad.length];
    return (bx - ax) * (y - ay) - (by - ay) * (x - ax);
  });
  return sides.every((side) => side >= -epsilon) || sides.every((side) => side <= epsilon);
}

function drawTransformedBox(button, { box, quad }) {
  const points = quad.map(([x, y]) => [(x - box.x) / box.w * 100, (y - box.y) / box.h * 100]);
  button.classList.add('box-transformed');
  button.style.clipPath = `polygon(${points.map(([x, y]) => `${x}% ${y}%`).join(',')})`;
  const ns = 'http://www.w3.org/2000/svg';
  const svg = document.createElementNS(ns, 'svg');
  svg.setAttribute('viewBox', '0 0 100 100');
  svg.setAttribute('preserveAspectRatio', 'none');
  svg.setAttribute('aria-hidden', 'true');
  const polygon = document.createElementNS(ns, 'polygon');
  polygon.setAttribute('points', points.map((point) => point.join(',')).join(' '));
  polygon.setAttribute('vector-effect', 'non-scaling-stroke');
  svg.append(polygon);
  button.append(svg);
}
