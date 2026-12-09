'use strict';
// Helpers shared by the presentation editor (ui/deck/) and the Word / Excel editor (ui/doc/):
// building DOM nodes, and a word-level diff of two texts. scripts/build.cjs loads this before both.

window.OfficeEditorKit = (() => {
  /** h('div', { class, text, onclick, ...attributes }, ...children): a DOM element. */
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

  /** Words, single CJK characters, spaces and punctuation, as the diff compares them. */
  function tokenize(text) {
    return String(text || '').match(/[\u3000-\u9fff\uac00-\ud7af\uff00-\uffef]|[A-Za-z0-9_\u00c0-\u024f'’-]+|\s+|[^\sA-Za-z0-9_\u3000-\u9fff]/g) || [];
  }

  /**
   * [kind, text] runs with kind 'eq', 'del' or 'ins'. When the two token counts multiplied exceed
   * maxCells the texts are too long to compare and come back as one deletion and one insertion.
   */
  function diffTokens(a, b, maxCells) {
    const x = tokenize(a);
    const y = tokenize(b);
    if (x.length * y.length > maxCells) return [['del', a], ['ins', b]];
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

  /**
   * The card's sideways row of slides: slides near an edge with more beyond it shrink, fade and
   * slip under their neighbours, so the deck trails off instead of being cut. The effect fades
   * out as the row reaches its end, so the first and last slides show whole.
   */
  function shapeStrip(strip, row) {
    if (!strip || !row.children.length || !document.body.classList.contains('inline')) return;
    const W = row.clientWidth;
    const tw = row.firstChild.offsetWidth;
    if (!W || !tw) return;
    const left = row.scrollLeft;
    const max = row.scrollWidth - W;
    const zone = Math.min(tw, W * 0.25);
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

  return Object.freeze({ h, tokenize, diffTokens, shapeStrip });
})();
