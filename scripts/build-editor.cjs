#!/usr/bin/env node
'use strict';
// Builds ui/editor.html, the presentation editor card (MCP App), from the sidebar page:
// ui/task.html (styles and markup), ui/task.js, ui/deck.js and ui/embed-shell.js.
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
/* ---- editor card (MCP App): host theme variables first ---- */
:root{
  --bg:var(--color-background-primary,Canvas);
  --fg:var(--color-text-primary,CanvasText);
  --muted:var(--color-text-secondary,color-mix(in srgb,var(--fg) 58%,transparent));
  --line:var(--color-border-primary,color-mix(in srgb,var(--fg) 14%,transparent));
  --danger:var(--color-text-danger,#c4321f);
  --accent:var(--color-text-info,#2f6fde);
}
body{font-family:var(--font-sans,system-ui,-apple-system,"Segoe UI",sans-serif)}
#docs,.meta{display:none}
.embedbar{display:flex;align-items:center;gap:10px;padding:10px 12px;min-width:0;border-bottom:1px solid var(--line)}
.eb-glyph{flex:none;width:34px;height:26px;border-radius:5px;background:#d24726;position:relative}
.eb-glyph span{position:absolute;left:6px;right:6px;height:3px;border-radius:2px;background:rgba(255,255,255,.9)}
.eb-glyph span:nth-child(1){top:7px}.eb-glyph span:nth-child(2){top:12px;right:12px}.eb-glyph span:nth-child(3){top:17px;right:16px}
.eb-body{flex:1;min-width:0}
.eb-name{font-weight:600;white-space:nowrap;overflow:hidden;text-overflow:ellipsis}
.eb-meta{color:var(--muted);font-size:12px;white-space:nowrap;overflow:hidden;text-overflow:ellipsis}
.eb-actions{display:flex;gap:6px;flex-wrap:wrap;justify-content:flex-end}
/* the card grows with its content (no viewport units here) and shows only the slide strip:
   editing happens in the right sidebar */
html:has(body.inline),body.inline{height:auto}
body.inline{display:block;overflow:visible}
body.inline .bar.top,body.inline .meta,body.inline #zoomOut,body.inline #zoomIn,body.inline #zoomFit{display:none}
body.inline #viewer{max-height:none;min-height:120px;overflow:visible}
body.inline #stage{padding:10px}
body.inline #editor,body.inline.deck #editor,body.inline.deck #slides{display:none}
/* a sideways strip of small slides (about a quarter of the card's width each) */
#strip{display:none}
body.inline.deck #strip{display:block;position:relative}
body.inline.deck #viewer{min-height:0}
.srow{position:relative;isolation:isolate;display:flex;gap:8px;overflow-x:auto;overflow-y:hidden;padding:12px;scrollbar-width:none;overscroll-behavior-x:contain}
.srow::-webkit-scrollbar{display:none}
.sslot{position:relative;flex:0 0 clamp(96px,calc((100% - 24px) / 4),220px);height:auto;padding:0;border:0;border-radius:4px;background:none;pointer-events:none}
.sslot:hover:enabled{background:none}
.sslot:focus-visible{outline:none}
.sslot:focus-visible .st{outline:2px solid var(--accent);outline-offset:2px}
.st{position:relative;display:block;aspect-ratio:var(--slide-ratio,16 / 9);background:#fff;border-radius:3px;overflow:hidden;pointer-events:auto;cursor:pointer;box-shadow:0 1px 3px rgb(0 0 0 / .18),0 0 0 1px rgb(0 0 0 / .06)}
.st img{display:block;width:100%;height:100%;object-fit:contain}
.sslot:hover .st{box-shadow:0 0 0 1.5px color-mix(in srgb,var(--accent) 75%,transparent),0 2px 8px rgb(0 0 0 / .22)}
.sslot.current .st{box-shadow:0 0 0 2px var(--accent),0 1px 3px rgb(0 0 0 / .18)}
.st.loading{background:linear-gradient(100deg,#eee 35%,#f8f8f8 50%,#eee 65%) 100% 0/300% 100%;animation:stshine 1.3s linear infinite}
@keyframes stshine{to{background-position:0 0}}
.st.off{background:var(--soft);box-shadow:inset 0 0 0 1px var(--line)}
.stnote{position:absolute;inset:0;display:grid;place-items:center;padding:4px;text-align:center;font-size:11px;color:#8a8a8a;pointer-events:none}
.st.off .stnote{color:var(--muted)}
.stnote:empty{display:none}
.stdot{position:absolute;top:4px;right:4px;width:8px;height:8px;border-radius:50%;box-shadow:0 0 0 2px #fff;display:none}
.stdot.ok{display:block;background:#1f9d55}.stdot.wait{display:block;background:#d99a1e}.stdot.bad{display:block;background:#d64545}
#strip.more-right .srow{-webkit-mask-image:linear-gradient(to right,#000 calc(100% - 36px),transparent);mask-image:linear-gradient(to right,#000 calc(100% - 36px),transparent)}
#strip.more-left .srow{-webkit-mask-image:linear-gradient(to right,transparent,#000 36px);mask-image:linear-gradient(to right,transparent,#000 36px)}
#strip.more-left.more-right .srow{-webkit-mask-image:linear-gradient(to right,transparent,#000 36px,#000 calc(100% - 36px),transparent);mask-image:linear-gradient(to right,transparent,#000 36px,#000 calc(100% - 36px),transparent)}
.snav{position:absolute;top:50%;transform:translateY(-50%);z-index:1;width:26px;height:26px;padding:0;border-radius:50%;display:none;place-items:center;background:var(--bg);border:1px solid var(--line);box-shadow:0 1px 4px rgb(0 0 0 / .22);transition:opacity .15s}
.snav:hover:enabled{background:var(--bg)}
.snav.prev{left:6px}.snav.next{right:6px}
#strip.more-left .snav.prev,#strip.more-right .snav.next{display:grid}
@media (hover:hover){#strip:not(:hover) .snav{opacity:0}}
`;

const out = `<!doctype html>
<html lang="en">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width,initial-scale=1">
<title>Office</title>
<!-- Generated by scripts/build-editor.cjs from ui/task.html, task.js, deck.js and embed-shell.js. Do not edit. -->
<style>${style}${embedCss}</style>
</head>
<body class="inline">
<div class="embedbar" id="embedBar"></div>
${body.trim()}
<script>
window.OfficeEmbed = (() => { let resolve; const ready = new Promise((r) => { resolve = r; }); return { ready, resolve: () => resolve(), transport: null }; })();
</script>
<script>
${safe(read('task.js'), 'task.js')}
</script>
<script>
${safe(read('deck.js'), 'deck.js')}
</script>
<script type="module">
${safe(read('embed-shell.js'), 'embed-shell.js')}
</script>
</body>
</html>
`;
fs.writeFileSync(path.join(ui, 'editor.html'), out);
console.log(`ui/editor.html ${(Buffer.byteLength(out) / 1024).toFixed(1)} KB`);
