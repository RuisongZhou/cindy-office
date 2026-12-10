# Code layout

The plugin has three layers. Cindy loads the logic page and the pages; the logic page starts the
Node worker and talks to it over JSON-RPC (one message per line).

```
pages (ui/)  ──presentation_ui / BroadcastChannel──▶  logic page (main.js)  ──JSON-RPC──▶  worker (node/)
```

## Logic page: `logic/` → `main.js`

Cindy loads the logic page with a single `<script>`, so `main.js` is generated: `scripts/build.cjs`
joins the files below in this order. They share one script scope; only `core.js` (first) and
`host.js` (last) depend on their position.

| File | What it holds |
|---|---|
| `core.js` | worker calls, `ToolError`, argument checks, small helpers |
| `i18n.js` | the logic page's text in English and Simplified Chinese |
| `office-tools.js` | `document_*` tools: render, convert, recalculate, preview, OfficeCLI tools |
| `editor-tools.js` | the AI's tools for the sidebar editors (open, read, propose) |
| `requests.js` | sidebar requests added to the conversation, and their progress |
| `device-sync.js` | experimental device sync and the remote PowerPoint sidebar |
| `pages.js` | the sidebar, Office page / slide card (`presentation_ui`) and settings page |
| `host.js` | the message handler for everything Cindy sends |

## Worker: `node/`

`node/worker.cjs` maps JSON-RPC methods to modules in `node/lib/`:

| Folder / file | What it holds |
|---|---|
| `ops/shared.cjs` | cache housekeeping, the cached PDF of a document (one Office export shared by every page asked for meanwhile: `util.shared`), page helpers |
| `ops/tools.cjs` | status, render, convert, recalculate |
| `ops/preview.cjs` | the sidebar preview, pages drawn ahead in the background (`warmAhead`), and the per-task file index the editors share |
| `deck/` | the presentation editor: `store.cjs` (saved state, edited copy), `slides.cjs`, `requests.cjs`; `render-copy.cjs` prepares the copy OfficeCLI draws slides from (always a private copy, so OfficeCLI may keep it in memory: see the resident helpers in `officecli.cjs`) |
| `document/` | the Word / Excel editor (`editor.cjs`), reading / writing the package (`content.cjs`), and formatting (`word-look.cjs`, `excel-look.cjs`) |
| `i18n.cjs`, `i18n/` | the worker's text; `en.cjs` and `zh.cjs` have the same keys |
| `pptx.cjs`, `ooxml.cjs`, `xml.cjs`, `zip.cjs`, `pdf.cjs` | file formats |
| `engines.cjs`, `msoffice.cjs`, `officecli.cjs` | the programs that do the work (Microsoft Office on macOS/Windows, and OfficeCLI: bundled for Linux x64, macOS arm64 and Windows x64, or one the user chose and the settings checked, kept in the plugin's data folder) |

`node/vendor/` holds third-party code (pdf-lib) and is kept exactly as published.

## Pages: `ui/`

- `task.html` and `task.js`: the Office sidebar tab.
- `editor.html`: the editor card and sidebar view (MCP App). It must be one self-contained file,
  so `scripts/build.cjs` generates it from `task.html`, `task.js`, `embed.css`, `embed-shell.js`,
  `shared/editor-kit.js` and the two editors.
- `deck/`: the presentation editor. `doc/`: the Word / Excel editor (scripts and styles). The
  build joins each editor's scripts, in the order listed in `scripts/build.cjs`, into one function,
  so the files of one editor share their variables.
- `shared/editor-kit.js`: helpers both editors use (`h` for DOM nodes, the word-level diff).

## Building and checking

```sh
node scripts/build.cjs   # regenerate main.js and ui/editor.html
node test/smoke.cjs      # core flows end to end (add --no-render to skip rendering checks)
```

The smoke test loads the built `main.js` in a stand-in host whose worker calls reach the real
worker, and opens, saves, undoes, asks the AI, proposes and applies on a deck, a Word document
and a workbook.
