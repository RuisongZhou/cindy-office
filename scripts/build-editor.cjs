#!/usr/bin/env node
'use strict';
// Builds ui/editor.html, the presentation editor card and sidebar view (MCP App), from:
// ui/task.html (styles and markup), ui/task.js, ui/deck.js, ui/document-editor.* and ui/embed-shell.js.
// MCP App resources must be one self-contained HTML file (they are also sent to the
// account's other computers), so the scripts are inlined. Run after changing any of them:
//   node scripts/build-editor.cjs
const fs = require('node:fs');
const path = require('node:path');

const ui = path.join(__dirname, '..', 'ui');
const read = (name) => fs.readFileSync(path.join(ui, name), 'utf8');
const html = read('task.html');
const style = html.match(/<style>([\s\S]*?)<\/style>/)[1];
const body = html.match(/<body>([\s\S]*?)<script/)[1];
const safe = (js, name) => {
  if (/<\/script/i.test(js)) throw new Error(`${name} contains </script>`);
  return js;
};

const embedCss = `
/* ---- MCP App host theme tokens ---- */
:root{
  color-scheme:light dark;
  --bg:var(--color-background-primary,var(--panel-bg,var(--surface,Canvas)));
  --fg:var(--color-text-primary,var(--text-primary,CanvasText));
  --muted:var(--color-text-secondary,var(--text-secondary,color-mix(in srgb,var(--fg) 56%,transparent)));
  --line:var(--color-border-primary,var(--border-default,color-mix(in srgb,var(--fg) 12%,transparent)));
  --elevated:var(--color-background-secondary,var(--surface,var(--bg)));
  --danger:var(--color-text-danger,var(--error-fg,#c4321f));
  --accent:var(--color-text-info,var(--accent-color,#2f6fde));
}
body{font-family:var(--font-sans,var(--font-ui,Inter,system-ui,-apple-system,BlinkMacSystemFont,"Segoe UI",sans-serif))}

/* ---- inline presentation card header ---- */
.embedbar{
  display:flex;align-items:center;gap:10px;
  padding:10px 12px;min-width:0;
  border-bottom:1px solid var(--line-subtle);
  background:var(--bg);
}
.eb-glyph{
  flex:none;width:34px;height:34px;border-radius:9px;
  background:color-mix(in srgb,#d24726 14%,var(--bg));
  color:#d24726;
  display:grid;place-items:center;
}
.eb-glyph svg{width:18px;height:18px;stroke:currentColor;fill:none;stroke-width:1.75;stroke-linecap:round;stroke-linejoin:round}
.eb-body{flex:1;min-width:0;display:flex;flex-direction:column;gap:1px}
.eb-name{font-weight:600;font-size:13.5px;line-height:1.35;white-space:nowrap;overflow:hidden;text-overflow:ellipsis}
.eb-meta{color:var(--muted);font-size:12px;line-height:1.35;white-space:nowrap;overflow:hidden;text-overflow:ellipsis;font-variant-numeric:tabular-nums}
.eb-actions{display:flex;gap:6px;flex-wrap:wrap;justify-content:flex-end;flex-shrink:0}
.eb-glyph.word{color:var(--accent);background:color-mix(in srgb,var(--accent) 14%,var(--bg))}
.eb-glyph.excel{color:var(--ok-color);background:color-mix(in srgb,var(--ok-color) 14%,var(--bg))}
.doc-strip{display:flex;gap:6px;overflow:auto;padding:9px 12px;scrollbar-width:thin}
.doc-strip button{flex:none;max-width:215px;white-space:nowrap;overflow:hidden;text-overflow:ellipsis}
body.document-card #viewer{display:none}
body.document-card #status{padding-inline:12px}
@media(max-width:420px){.eb-actions button .btn-ico{display:none}}

/* inline card grows with content and shows only the horizontal slide strip */
html:has(body.inline),body.inline{height:auto}
body.inline{display:block;overflow:visible}
body.inline .bar.top,body.inline .meta,body.inline #zoomOut,body.inline #zoomIn,body.inline #zoomFit{display:none}
body.inline #viewer{max-height:none;min-height:112px;overflow:visible;border-top:0;border-bottom:0}
body.inline #stage{padding:10px}
body.inline #editor,body.inline.deck #editor,body.inline.deck #slides{display:none}

/* sideways strip of slide thumbnails */
#strip{display:none}
body.inline.deck #strip{display:block;position:relative}
body.inline.deck #viewer{min-height:0}
.srow{
  position:relative;isolation:isolate;
  display:flex;gap:10px;
  overflow-x:auto;overflow-y:hidden;
  padding:12px 12px 14px;
  scrollbar-width:none;overscroll-behavior-x:contain;
}
.srow::-webkit-scrollbar{display:none}
.sslot{
  position:relative;
  flex:0 0 clamp(104px,calc((100% - 30px) / 4),220px);
  height:auto;padding:0;border:0;border-radius:7px;
  background:none;pointer-events:none;
}
.sslot:hover:enabled{background:none}
.sslot:active:enabled{transform:none}
.sslot:focus-visible{outline:none}
.sslot:focus-visible .st{outline:2px solid var(--accent);outline-offset:2px}
.st{
  position:relative;display:block;
  aspect-ratio:var(--slide-ratio,16 / 9);
  background:var(--elevated);
  border-radius:7px;overflow:hidden;
  pointer-events:auto;cursor:pointer;
  box-shadow:var(--shadow-sm);
  transition:box-shadow .18s var(--ease),transform .18s var(--ease),opacity .18s var(--ease);
}
.st img{display:block;width:100%;height:100%;object-fit:contain;animation:fadeIn .2s var(--ease)}
.sslot:hover .st{
  box-shadow:0 0 0 1.5px color-mix(in srgb,var(--accent) 75%,transparent),0 6px 16px rgb(0 0 0 / .14);
}
.sslot.current .st{
  box-shadow:0 0 0 2px var(--accent),0 3px 10px rgb(0 0 0 / .12);
}
.st.loading{
  background:linear-gradient(100deg,color-mix(in srgb,var(--fg) 5%,var(--bg)) 30%,color-mix(in srgb,var(--fg) 10%,var(--bg)) 50%,color-mix(in srgb,var(--fg) 5%,var(--bg)) 70%) 100% 0/300% 100%;
  animation:stshine 1.35s ease-in-out infinite;
}
@keyframes stshine{to{background-position:0 0}}
.st.off{background:var(--soft);box-shadow:inset 0 0 0 1px var(--line)}
.stnote{
  position:absolute;inset:0;display:grid;place-items:center;
  padding:6px;text-align:center;font-size:12px;color:var(--muted);pointer-events:none;
}
.stnote:empty{display:none}
.stdot{
  position:absolute;top:5px;right:5px;
  width:8px;height:8px;border-radius:50%;
  box-shadow:0 0 0 2px var(--bg);display:none;
}
.stdot.ok{display:block;background:var(--ok-color)}
.stdot.wait{display:block;background:var(--warn-color)}
.stdot.bad{display:block;background:var(--danger)}

#strip.more-right .srow{-webkit-mask-image:linear-gradient(to right,#000 calc(100% - 38px),transparent);mask-image:linear-gradient(to right,#000 calc(100% - 38px),transparent)}
#strip.more-left .srow{-webkit-mask-image:linear-gradient(to right,transparent,#000 38px);mask-image:linear-gradient(to right,transparent,#000 38px)}
#strip.more-left.more-right .srow{-webkit-mask-image:linear-gradient(to right,transparent,#000 38px,#000 calc(100% - 38px),transparent);mask-image:linear-gradient(to right,transparent,#000 38px,#000 calc(100% - 38px),transparent)}

.snav{
  position:absolute;top:50%;transform:translateY(-50%);z-index:10;
  width:28px;height:28px;padding:0;border-radius:50%;
  display:none;place-items:center;
  background:color-mix(in srgb,var(--bg) 88%,transparent);
  backdrop-filter:blur(8px);-webkit-backdrop-filter:blur(8px);
  border:1px solid var(--line);color:var(--fg);
  box-shadow:var(--shadow-md);
  transition:opacity .16s var(--ease),transform .15s var(--ease),background-color .15s var(--ease);
}
.snav:hover:enabled{background:var(--bg);transform:translateY(-50%) scale(1.06)}
.snav:active:enabled{transform:translateY(-50%) scale(.96)}
.snav.prev{left:8px}.snav.next{right:8px}
#strip.more-left .snav.prev,#strip.more-right .snav.next{display:grid}
@media (hover:hover){#strip:not(:hover) .snav{opacity:0}}
`;

const out = `<!doctype html>
<html lang="en">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width,initial-scale=1">
<title>Office</title>
<!-- Generated by scripts/build-editor.cjs from ui/task.html, task.js, deck.js, document-editor.* and embed-shell.js. Do not edit. -->
<style>${style}${embedCss}
${read('document-editor.css')}</style>
</head>
<body class="inline">
<div class="embedbar" id="embedBar"></div>
${body.trim()}
<script>
window.OfficeEmbed = (() => { let resolve; const ready = new Promise((r) => { resolve = r; }); return { kind: 'card', ready, resolve: () => resolve(), transport: null }; })();
</script>
<script>
${safe(read('task.js'), 'task.js')}
</script>
<script>
${safe(read('deck.js'), 'deck.js')}
</script>
<script>
${safe(read('document-editor.js'), 'document-editor.js')}
</script>
<script type="module">
${safe(read('embed-shell.js'), 'embed-shell.js')}
</script>
</body>
</html>
`;
fs.writeFileSync(path.join(ui, 'editor.html'), out);
console.log(`ui/editor.html ${(Buffer.byteLength(out) / 1024).toFixed(1)} KB`);
