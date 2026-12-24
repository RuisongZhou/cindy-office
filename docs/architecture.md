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
| `device-sync.js` | same-account handoff, partner inbox, selected-content review, drafts and write receipts |
| `pages.js` | the sidebar, Office page / slide card (`presentation_ui`) and settings page |
| `host.js` | the message handler for everything Cindy sends |

## Worker: `node/`

`node/worker.cjs` maps JSON-RPC methods to modules in `node/lib/`:

| Folder / file | What it holds |
|---|---|
| `ops/shared.cjs` | cache housekeeping, the cached PDF of a document (one Office export shared by every page asked for meanwhile: `util.shared`), page helpers |
| `ops/collaboration.cjs` | per-installation journal of atomic changes and periodic checkpoints |
| `ops/tools.cjs` | status, render, convert, recalculate |
| `partner-copy.cjs` | private Office documents on the source computer, conflict checks and automatic sync beside the original |
| `ops/preview.cjs` | the sidebar preview, pages drawn ahead in the background (`warmAhead`), and the per-task file index the editors share |
| `deck/` | the presentation editor: `store.cjs` (saved state, edited copy), `slides.cjs`, `requests.cjs`; `render-copy.cjs` prepares the copy OfficeCLI draws slides from (always a private copy, so OfficeCLI may keep it in memory: see the resident helpers in `officecli.cjs`) |
| `document/` | the Word / Excel editor (`editor.cjs`), reading / writing the package (`content.cjs`), and formatting (`word-look.cjs`, `excel-look.cjs`) |
| `i18n.cjs`, `i18n/` | the worker's text; `en.cjs` and `zh.cjs` have the same keys |
| `pptx.cjs`, `ooxml.cjs`, `xml.cjs`, `zip.cjs`, `pdf.cjs` | file formats |
| `engines.cjs`, `msoffice.cjs`, `officecli.cjs` | the programs that do the work (Microsoft Office on macOS/Windows, and OfficeCLI: bundled for Linux x64, macOS arm64 and Windows x64, or one the user chose and the settings checked, kept in the plugin's data folder) |

`node/vendor/` holds third-party code (pdf-lib) and is kept exactly as published.

Indexed previews, editors and exports reject stale or substituted symlinks and paths outside
the recorded root or the document’s dedicated Office storage folder. Package reads, exports and checksum validation compare the opened descriptor
to the checked file identity, then read from that descriptor. Preview engines and document
rendering receive a private snapshot. The worker trims old snapshots on startup and after
new snapshots are written, at most once per minute. Recent snapshots are protected while
renderers may still be using them. SVG chunks require a short-lived worker grant for the
session and document. The UI requests one fresh image when a ticket expires. The source checks the delivery again for each remote image chunk. Task writes require
explicit permission. Plan-mode conversion and recalculation publish only to plugin temporary storage.

### Cross-device editing on Cindy Desktop 0.1.204+

The resident logic page uses `host_devices` and `deviceSync.status` together. Only an online,
remote-enabled peer of the same account with the same plugin namespace and ID can use
`office-edit/2`. A sessionless `office_receive` consumes an announced offer using the sender
identified by the host. An offer lasts two minutes. A claimed document remains linked until
stopped or invalidated. No list of other documents, task IDs or absolute paths is sent for
discovery. The panel refreshes on receipt and when the list is visible. The two packet slots prioritize saves over previews. The sender splits escaped UTF-8
payloads to fit both the host limit and the 48 KiB plugin budget. Image responses can
fetch two pieces in parallel. Each piece checks the host-authenticated peer and the live
delivery. The same immutable response can share directory and file checks for up to 500 ms.

The source stores the original session, resolved task or bot, document ID and source
identity. Requests use the same source worker and queue as the card. The conversation is
resolved again before sending with a stable request key. An uncertain send is checked by that
key. A new request is never sent automatically to compensate for a lost acknowledgement.
For a user-picked file in the independent panel, the partner can read the selected snapshot and
suggest changes. The review and publication both stay on the computer that opened the file.

The host's `/kv` stores an opaque per-instance identifier. A serialized worker queue
writes only changed entries under `~/.cindy-office-kit/collaboration/`. The worker compacts
64 changes into a checkpoint and streams each restored snapshot from one read. Selection
claims replay the same request ID for the original peer, offer and reference within the
offer window. New claims prune routes older than 30 days. An offline draft can be retried
or explicitly discarded after peer verification. The next edit cannot silently replace it.

The durable document index under `~/.cindy-office-kit/documents/` has separate active
and recent sections. The 12-per-session and 300-total limits apply to recent previews.
An active delivery or an unpublished copy retains its entry. Stop rejects queued writes
and drains accepted writes and their receipts before acknowledging completion.
The source records the operation ID and payload digest. After 900 ms of inactivity the panel
saves edits without rebuilding the focused input. Apply and undo save immediately. Each
accepted write creates or updates a real Office package under `~/.cindy-office-kit/documents/`,
keyed by session and canonical source. The editor index, reads, preview, undo and downloads
follow this version. Only an explicitly writable source card, open or delivery status call
can mirror the saved bytes beside the original. The same editor queue checks source and
previous sibling identity before publication. A changed sibling blocks replacement.
A restart drops writable observations. The receiver checks receipts after a lost reply.
A crash during publication with no final receipt requires inspection.
The 256-entry receipt cache is bounded. There is no cross-process transaction with Office.

See [the design](agentnet-office.md) and [two-computer test scope](agentnet-office-test.md).

PPT saves serialize by canonical source within one plugin worker process. First saves use an
exclusive link or an exclusive copy where links are unsupported, and recheck the parent and
source fingerprint before retrying a name collision. The link is the preferred publication path.
The exclusive copy fallback is not atomic. Interruption can leave an incomplete `.edited` copy.
The plugin does not remove a destination it cannot establish it created. These checks cover stale paths and ordinary
first-save collisions. Concurrent updates to the same existing `.edited` file from different
processes or external editors can still lose updates. A process actively racing the plugin under
the same OS account is outside this boundary.

## Pages: `ui/`

- `task.html` and `task.js`: the Office sidebar tab.
- `editor.html`: the editor card and sidebar view (MCP App). It must be one self-contained file,
  so `scripts/build.cjs` generates it from `task.html`, `task.js`, `embed.css`, `embed-shell.js`,
  `shared/editor-kit.js` and the two editors.
- `deck/`: the presentation editor. `doc/`: the Word / Excel editor (scripts and styles). The
  build joins each editor's scripts, in the order listed in `scripts/build.cjs`, into one function,
  so the files of one editor share their variables.
- `doc/word-pages.js`: the paper of the Word page view. The worker sends each section's paper size,
  margins, line grid and columns (`look.sections`), and the page loads the whole document. A run of
  pages with the same paper is a multi-column box: a column is one page's text area high and columns
  wrap downwards (`column-wrap`), so the browser breaks lines, table rows and pictures into pages.
  Pages are laid out at the paper's real size and scaled with a transform, so breaks do not depend
  on the sidebar's width. Line heights and the spacing rules at page ends were measured in
  Microsoft Word. Without `column-wrap`, a run of pages shows as one long sheet.
- `shared/editor-kit.js`: helpers both editors use (`h` for DOM nodes, the word-level diff).

Standalone tool-result cards use `presentation_ui` on the task computer. Clicking the card
opens a full-screen editor for that file on the viewing desktop. A paragraph group, sheet or
thumbnail selects the starting location. A `slide-card` opens the Office sidebar via
`cindy.ui.open` where that entry is available. Inline-only clients retain the summary or
slide preview. Include the exact input path once in the reply.

`embed-shell.js` serializes display changes independently of writes. It stops SDK sizing
in full screen and saves drafts on blur, when the page becomes hidden and on exit. The
editor stays mounted until the write succeeds. A timeout leaves delivery uncertain, so
manual retry checks the saved unit or slide before writing. Remote viewers can lose
the page immediately when the host window disappears. Only a confirmed save survives
page destruction. File downloads require the host's downloadFile capability.

### Files opened from a conversation

`fileOpener` in `ghost.json` puts the plugin in the right-click menu of .docx, .xlsx and .pptx links
and, because Cindy has one declaration for both, in front of the system default app for those types.
Only types the editors can edit are listed. Cindy sends `open-file` (`onOpenFile` in
`logic/pages.js`) with a path and a deadline, and no task: the file goes to the task in front.

The logic page can only open the `taskView` tab, not an MCP App view, so that tab has two pages:
`ui/task.html` (preview) and `ui/remote-panel.html?session=` (editor). Records opened this way carry
`opened` (the tab's editor may reach them, for that task only) and `showEditor` (which page to show;
`document_preview` clears it). The answer is `false` on any failure or shortly before the deadline,
and no tab opens after that, so Cindy's fallback never opens the file a second time.

## Building and checking

```sh
node scripts/build.cjs   # regenerate main.js and ui/editor.html
node test/smoke.cjs      # core flows end to end (add --no-render to skip rendering checks)
node test/safety.cjs     # indexed paths, task write checks, PPT copy publishing and panel adoption
node test/sync.cjs --cards  # Chrome card tests with playwright-core on NODE_PATH
node test/open-file.cjs  # Chrome test of files opened from a conversation (playwright-core on NODE_PATH)
node test/word-pages.cjs # Chrome test of Word pages: paper sizes, breaks, zoom, saving (playwright-core on NODE_PATH)
node test/sync.cjs       # device sync, including observed changes to source-task permissions
```

The smoke test loads the built `main.js` in a stand-in host whose worker calls reach the real
worker, and opens, saves, undoes, asks the AI, proposes and applies on a deck, a Word document
and a workbook.
