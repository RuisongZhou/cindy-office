# Office

Lets the AI in Cindy see and work on Word, Excel, PowerPoint and PDF files the way a person would: render pages to images, convert between formats, recalculate formulas, read and edit documents precisely, and show you the document page by page in the task's right sidebar.

GitHub: [RuisongZhou/cindy-office](https://github.com/RuisongZhou/cindy-office). Found a problem or have a suggestion? [Open an issue](https://github.com/RuisongZhou/cindy-office/issues).

## What it adds

| Tool | What it does |
| --- | --- |
| `document_render` | Renders pages, slides or sheets to PNG so the AI can check layout, overflow, overlap and fonts. |
| `document_convert` | Converts legacy `.doc/.xls/.ppt` to `.docx/.xlsx/.pptx`, or documents to PDF, CSV, ODF, RTF, TXT or HTML. |
| `document_recalculate` | Recalculates every formula, saves the results and lists error cells such as `#REF!` or `#DIV/0!`. |
| `document_preview` | Requests the **Office Preview** sidebar tab on the computer running the task. Where visible, you can page, zoom and switch between files previewed in the task. It refreshes after file changes. The preview may be unavailable from another computer. Include the exact input path once in the reply. If the client offers a file action, the user can try opening or downloading from there. |
| `document_inspect` | Reads the structure of a docx / xlsx / pptx (outline, text, any element by path or search). |
| `document_edit` | Edits a docx / xlsx / pptx in place while keeping its formatting: text, find & replace, tables, cells and formulas, slides, shapes, pictures, charts. All changes apply together or not at all; the previous version is kept for a day. |
| `document_check` | Finds problems: structure errors that make Office ask to repair the file, stale or failing formulas, numbers too wide for their column, broken references. |
| `document_fill` | Fills `{{key}}` placeholders of a template into a new file. |
| `document_reference` | Looks up exact element and property names for editing. |
| `document_status` | Shows which engines are installed and how to install missing ones. |
| `document_open` | Prepares a Word or Excel card with paragraph groups or worksheets. Click to edit in full screen or in the Office sidebar where offered. Include the exact input path once in the reply. If the client offers a file action, the user can try opening or downloading from there. |
| `document_read_section` | Reads paragraph text or cell values for one section, including the version and editable items. |
| `document_propose_edit` | Prepares proposed paragraph or cell edits without writing to the file. Review and apply them in the editor. |
| `presentation_open` | Prepares a `.pptx` card with the file name, slide count and thumbnails. Click a thumbnail to open that slide in full screen or in the Office sidebar where offered. Include the exact input path once in the reply. If the client offers a file action, the user can try opening or downloading from there. |
| `presentation_read_slide` | Gives the AI the text boxes of one slide, with ids, roles and the slide's version. |
| `presentation_propose_slide_edit` | Prepares a text proposal for one slide without writing to the file. Review the changes in the editor and decide whether to apply them. |

### Opening files from a conversation

In Cindy 0.1.200 or later on the desktop, right-click a `.docx`, `.xlsx` or `.pptx` link in a conversation and choose **Open with Office**. The file opens for editing in the current task's right sidebar, wherever it is on this computer. Requests to the AI go to that same task, and saving still writes `<name>.edited.<ext>` next to the original. Files on other computers do not show this item.

While this is on, opening these three types with your default app goes to the Office plugin first as well. To keep using Word, Excel or PowerPoint for that, turn off **Open Files with This Plugin** in the plugin's details; the right-click item then disappears too.

### Editing Word and Excel together with the AI

On desktop, click the file name to resume editing in full screen or select a paragraph group or worksheet to jump to it. Cards with a sidebar entry open the Office sidebar. Word opens on pages of the file's own paper: A4, Letter or any other size, portrait or landscape, with the margins of each section. It shows the document's styles, headings, lists, tables and pictures, and you edit text directly on the page while keeping existing formatting. The bottom bar moves between pages and zooms. Page breaks follow Microsoft Word's line heights and rules closely, but can differ by a line or two, mostly around tables and missing fonts; headers, footers and footnotes are not shown. Excel opens as a formatted spreadsheet with column widths, row heights, merged cells, colors, borders, number/date formats, frozen panes, cached formula results, a formula bar with a jumpable Name Box, and bottom worksheet tabs; you can edit values and enter ordinary formulas beginning with `=`. Use an apostrophe to enter literal text such as `'=1+1`. Signed files, protected content and specialized elements such as Word fields and Excel array formulas are read-only in this editor.

Select a paragraph or a cell and describe what to change. The current task or its Cindy companion receives the request. Review the original and proposed text in the editor and choose **Apply** or **Discard**. If the file changes while a request is pending, reload it and ask again. Manual saves and applied proposals go to a sibling `<name>.edited.docx` or `<name>.edited.xlsx` and can be undone or downloaded. Plan mode permits viewing only. Excel recalculates on opening the saved workbook. Use `document_recalculate` if you need stored results beforehand.

### Editing slides together with the AI

Click the file name to open the full-screen editor or the Office sidebar where offered. Click a thumbnail to jump to that slide. The editor shows the deck as one vertically scrolling column. Editing, asking the AI and downloading happen there. When you exit full screen, Office saves pending edits to a separate copy on the computer running the task. If saving fails, reopen the card before scrolling away to recover your draft.

To reopen it when the card is out of view, right-click the task on the computer running it and choose **Office 文件**. Opened this way, without a file, the tab shows a file list. Browse folders in your home folder (or the task's working folder) and pick a PowerPoint, Word or Excel file to edit it by hand or ask the AI. The list opens in the task's working folder. Saving writes `<name>.edited.<ext>` next to the file you picked; the line under the file name says where ("Saved to: …") and **Show in Finder** (Explorer on Windows) selects that copy; the AI's own Office tools still only reach the task's working folder. The folder button at the top left brings the list back, and **Back** returns to the open file. Hover a file and choose **Show in folder** to reveal it in Finder or Explorer; the button in the path bar opens the current folder. Files that other computers shared with this one are listed first.

- **All slides in one scrolling column.** The slide in the upper part of the view is the current slide (outlined); "Ask AI" works on it. Scrolled to the end, the last slide fills the view and is current. Below the slides there is only the AI panel: requests and proposals.
- **Click any text on the slide** for a menu: **Ask for a change** opens a chat anchored to that element: describe the change, the request goes into the conversation, and the AI's proposal comes back in the chat with Apply / Discard. Follow-ups (“shorter still”) continue the same thread, and the AI sees the earlier requests and its last proposal. **Edit text** edits it yourself in a small editor. Enter starts a new paragraph, Shift+Enter a line break; changed text keeps the format of the text it replaces. Empty decorative shapes are not offered.
- **Ask AI to change this slide**: describe the change, optionally with selected text. The request is pinned to that slide and its current version, so you can keep working on other slides. Unsaved changes are saved or discarded before the request goes out.
- **Proposals** show what changes (word-level comparison) and a rendering of the result. **Apply** saves it, **Discard** drops it, and applied changes can be undone. If the slide changed while the AI was working, the proposal is marked as a conflict and you can ask again from the latest version.
- **Download** the updated deck; it opens in PowerPoint and WPS.

Changes are saved to a copy, `<name>.edited.pptx`, next to the original; the original is never changed. Parts the editor does not touch (other slides, charts, tables, SmartArt, pictures, media, animations, masters) are copied byte for byte. This version edits text only: charts, tables, SmartArt, pictures, media, ink, footers and slide numbers stay as they are, and text boxes animated paragraph by paragraph keep their number of paragraphs.

Requests from the editor are added to the conversation as messages sent by the plugin (Cindy asks you to allow this when the plugin is installed, updated or first used); if that is not possible, the editor copies the instruction, with the slide and request id, for you to paste and send.

It also installs an **office** skill that tells the AI how to edit Office files without silently losing formatting (run formatting in Word, East Asian fonts, text overflow in slides, formula results in Excel).

### Device sync prototype

1. **Set up both computers.** Install Office from the same source, enable device sync, and approve the receiving device in Cindy. Keep both computers online.
2. **Ask the AI in the source task to share.** Name the PPTX, DOCX or XLSX and the receiving computer. Shares start read-only. Say explicitly if you want to edit. For example, “Share `report.docx` with my MacBook so I can edit it.”
3. **Open the file on the receiving computer.** Choose **Office Files (Office 文件)** from the right sidebar's **+** menu, or from the context menu on a local task where the entry is available. Use the **+** menu for remote-device tasks, guests, archived tasks or restricted tasks. Shared files appear at the top with their source computer, access mode and time remaining. Presentations use the slide editor, and Word and Excel use the document editor.
4. **Save on the source computer.** Save and Undo affect an edited copy beside the original on the source computer. The share lasts 15 minutes. The panel marks recently expired shares for about 10 minutes.

- **The file is missing.** Check the plugin source, sync settings, device approval and connection on both computers. Open the panel and allow it to refresh, or click Refresh.
- **The share expired.** Ask the AI in the source task to share it again.
- **The share is read-only.** Ask for editable access in the source task. Write access follows the task state at sharing and any later state Office observes. If the share becomes read-only, including after a source plugin restart, share it again to restore editing.

The **+** menu panel belongs to no task and shows files in your home folder. It opens in the working folder of the task in front, and moves to the new one when you come back to it after switching tasks; **Task** in the shortcuts goes there at any time. When no task is in front, or its folder is outside your home folder or on another computer, it opens in the folder you were last in. Asking the AI about a home-folder file starts an “Office · <file name>” task whose proposals return to the panel. To ask the AI about a shared file, use the task on the source computer.

For Word and Excel, `office_sync_edit` can read a section and save edits to a copy with the returned version. Use `peer: "loopback"` in the same task to test on one computer. The issuing task can revoke a share with `office_sync_revoke`.

## Requirements

- **OfficeCLI**: handles modern `.docx`, `.xlsx`, and `.pptx` reading, editing, checking, template filling, HTML/SVG export, Excel `.xlsx` formula recalculation, and fallback rendering/previews when Microsoft Office is not installed. It comes with the plugin on Linux x64, macOS on Apple silicon and Windows x64 (Windows on Arm runs the x64 build). On other systems (for example Intel Macs or Linux on Arm), download the file for your system (`officecli-mac-x64`, `officecli-linux-arm64`, …) from the [OfficeCLI release page](https://github.com/iOfficeAI/OfficeCLI/releases). Then choose it in the plugin's settings under **Use an OfficeCLI you installed** and click **Check and use**. The plugin checks it first: it must be an executable OfficeCLI 1.0.164 or later that can create, edit, read and draw a test slide. The same setting lets you use your own OfficeCLI instead of the bundled one anywhere. The plugin never downloads OfficeCLI itself.
- **Microsoft Office** (optional, macOS & Windows): preferred when installed for native rendering, previews, PDF/format conversion, legacy `.doc/.xls/.ppt` conversion, and Excel recalculation. On macOS, the first time each app is used macOS asks whether Cindy may control it.
- **Poppler** (optional): faster, sharper PDF page rendering (`brew install poppler` on macOS). On macOS, QuickLook is used automatically when Poppler is absent.

The plugin never downloads or installs external tools at runtime. The settings page and `document_status` show detected engines.

## Files and privacy

- File conversion, rendering, previewing and manual edits run on the device that hosts the task. These operations do not send documents to an AI model.
- When you send a Word or Excel change request, the current task or companion receives your instruction. Its AI can read the pinned paragraph group or cell range, including text outside the selection. If you use a cloud model, that content may leave the device for processing.
- When you send a slide change request or follow-up, the current task's AI receives your instructions, text from that slide (including text outside the selection), the file path, and relevant earlier requests and suggestions. If the task uses a cloud model, this information may leave the device for processing.
- The tools only read files inside the task's working folder. Converted files are written next to the source and never replace an existing file unless you ask. In plan mode, outputs go to a temporary folder.
- Microsoft Office works on a copy of the file in the background, with alerts suppressed and macros disabled; apps the plugin opened on macOS quit after two idle minutes when no document is open, and Windows COM instances are released in `finally`. OfficeCLI runs offline and never updates itself, with its settings kept in the plugin's folder; while slides are drawn it may stay running for a moment (closed after 45 seconds without use, and when the plugin stops).
- Slide edits and AI requests are kept per task and per presentation; another task cannot see or apply them. Undo snapshots of the last 30 changes are kept in the user cache folder.
- Rendered pages are kept in a temporary folder for a day; converted PDFs and preview pages are cached in the user cache folder (`cindy-office-kit`) with size limits.

## Good to know

- Results name the program that made them (`converter`, `convertedWith`, `recalculatedWith`), and the sidebar shows it under the file name. When the Microsoft Office app for a file is not installed, modern `.docx/.xlsx/.pptx` files use bundled OfficeCLI. When it is installed, page pictures come only from it: if it fails (for example a sign-in or recovery window is open), the sidebar shows what went wrong and what to do; fix it and click Reload (for 30 seconds after a failure, requests return the same error at once).
- OfficeCLI's HTML/screenshot layout can differ slightly from Microsoft Office (line breaks, page breaks).
- Previews are drawn ahead. Opening a file starts Microsoft Office's PDF export at once, and every page waits for that one export (Office exports a file only once, however many pages are asked for). While you look at a page, the next ones are drawn in the background, so paging and scrolling usually find them ready. Without Office, OfficeCLI keeps the plugin's temporary copy of a deck in memory while its slides are drawn (never your own file). It is closed after 45 seconds without use and when the plugin stops. Slides too large for one reply are sent in pieces instead of being drawn again as an image.
- Without Microsoft Office, slides are drawn as SVG by Cindy itself, including large slides with pictures. OfficeCLI draws them from a temporary copy that matches PowerPoint more closely: the layout's prompt text ("Click to edit Master title style") is left out, logos placed on the layout or master are shown, Wingdings/Symbol bullets become ordinary characters, and shapes coloured by the theme keep their colour. Your file is not changed. OfficeCLI uses an installed Chrome, Edge or Chromium only for Word/Excel page images and the AI's `document_render`; on macOS it starts that browser in the background with a temporary profile of its own and without the keychain, so your browser profile and keychain are untouched.
- `document_recalculate` re-saves the workbook; check charts, pivot tables and macros before replacing the original.
- `main.js` and the editor card (`ui/editor.html`) are generated. Edit the sources in `logic/` and `ui/` and run `node scripts/build.cjs`; `docs/architecture.md` describes the layout. `node scripts/prepare-officecli.cjs` verifies/prepares the bundled OfficeCLI binaries from `node/vendor/officecli.lock.json`. `node test/smoke.cjs` runs the core editing flows against the sample files in `test/fixtures/`.
