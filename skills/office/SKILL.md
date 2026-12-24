---
name: office
description: Create, read, edit and check Word, Excel, PowerPoint and PDF files (docx, xlsx, pptx, pdf). Load before working on such files; it explains how to render pages to check layout, convert formats, recalculate formulas and avoid silent formatting loss.
---

# Office files

The Office plugin (`office-kit`) uses Microsoft Office when installed on macOS or Windows, and ships with bundled OfficeCLI for modern `.docx`, `.xlsx`, and `.pptx` files on all platforms. Call its tools with
`ghost_call({ ghost_id: "office-kit", tool, args })`. Paths are relative to the task's working folder;
copy a file there first if it lives elsewhere.

Look, convert, and recalculate (Microsoft Office when installed on macOS/Windows, otherwise bundled OfficeCLI for modern formats):

- `document_render` — pages, slides or sheets as images: the first two come back for you to see, every page is saved as a PNG path.
- `document_convert` — convert modern `.docx/.xlsx/.pptx` to HTML (or `.pptx` to SVG) via OfficeCLI, or between native Office formats / PDF when Microsoft Office is installed; never overwrites unless asked.
- `document_recalculate` — recompute every formula, store the results, and list error cells (Microsoft Excel when installed, otherwise bundled OfficeCLI for `.xlsx`).
- `document_preview` — request a sidebar preview on the computer running the task. It refreshes after edits where the sidebar is visible. Include the known valid input path once when you reply.

Read and edit `.docx/.xlsx/.pptx` (bundled OfficeCLI, ready out of the box):

- `document_inspect` — outline, text, or one element by path / selector, with the paths `document_edit` uses.
- `document_edit` — set, add, remove, move or swap elements, find and replace; all operations apply together or not at all.
- `document_check` — schema errors and content problems (stale formulas, overflowing numbers, broken references…).
- `document_fill` — fill `{{key}}` placeholders of a template into a new file.
- `document_reference` — exact element and property names; look them up instead of guessing.

Edit Word and Excel together with the user (`.docx`, `.xlsx`):

- `document_open` prepares an Office file card. Click the card to open the full-screen editor or the Office sidebar where offered. Click a paragraph group or worksheet to jump to it.
- `document_read_section` reads an editable section and its version. For a request from the editor, pass its `request_id` to read the exact saved snapshot and instruction.
- `document_propose_edit` returns edits for the user to review. For an editor request, use the same `request_id`. For an edit requested in chat, first read the section, then pass `input`, `unit_id`, the Excel `range` if any, and the exact `base_version`. Include only changed items as `{id, value}`; Word takes complete plain paragraph text and Excel takes a cell value or an ordinary formula beginning with `=`. Let the user apply the proposal in the editor. Applied changes go to the edited copy alongside the original.

Edit slides together with the user (`.pptx`):

- `presentation_open` — prepare a deck card with slide thumbnails. Click the card to open the full-screen editor or the **Office** sidebar where offered. Click a thumbnail to jump to that slide.
- `presentation_read_slide` — the text boxes of one slide (shape_id, role, paragraphs, version).
- `presentation_propose_slide_edit` — propose new text for one slide. Nothing is written until the user applies it in the editor.

When a message says it is a change request from the Office editor, read the slide with `presentation_read_slide` and its `request_id` if the message does not list the text boxes, then answer only with `presentation_propose_slide_edit` and its `request_id`: change only that slide, give each changed text box's complete paragraph list, keep untouched paragraphs word for word, and do not edit the file yourself. While the user is editing a deck in the editor, use `presentation_propose_slide_edit` (with `input` and `slide`) for text changes they ask for in chat, too. Applied changes go to `<name>.edited.pptx`; read and render that copy, not the original, when you need the current state.

`document_status` shows which engines are available on this computer.

## Show the finished file to the user

When a `.pptx`, `.docx` or `.xlsx` is ready for the user, call `presentation_open` for PowerPoint or `document_open` for Word and Excel, regardless of how you created it. Do this once for the finished file and skip scratch files. Use `document_preview` when the user explicitly asks for a sidebar preview. Use `document_render` to inspect pages yourself. Do not substitute a list of rendered page images for the open tool call or the file path.

Include the exact, known valid task-relative input path once in your reply, even if the card or preview tool call fails. If an edited copy exists, you may include its path too. The user can edit where the card or sidebar offers an edit action. If the client offers a file action, the user can try opening or downloading the file there. When the user says they are viewing from another computer, give the path first. Desktop users can edit a task file in full screen from another computer through the card.

## Editing on another computer

For a same-account interactive conversation on Cindy Desktop 0.1.204+, keep the original conversation and file on their source computer. Only deliver finished files. Do not ask again about sharing, read/write mode or renewal.

1. If the user is viewing from another computer, use the exact viewing device ID from the client or the user's specified computer. Verify the target with `ghost_list` and `ghost_info(device)`, preserving the returned namespace (including null). Never guess a device from a document, the first online device or a partial list. If ambiguous, deliver the conversation card first. Ask which computer only if needed for panel delivery.
2. Open the finished file once with the source task's Office plugin. For an eligible, same-namespace receiver include `delivery_device` in that open call. When it returns `offerId`, use `ghost_call` on the receiving device with its Office instance, tool `office_receive` and args `{action:"claim",offerId}`. Report panel delivery only after the receiving computer confirms it. Otherwise keep the card and actual path. No remote attachments or directories. Never pass session_context. A remote status query cannot verify rendering of an inaccessible file.
3. On the viewing computer, open Office Files → Partner documents or the original conversation card. Proposals go to the originating partner. The partner panel automatically saves edits and individually approved proposals in a full Office copy on the source computer. The source task mirrors that file beside the original when a fresh writable card, open or delivery status call is available. Do not claim the sibling is up to date until confirmed. Read the current version through the editor tools. Never auto-retry an uncertain operation. Query `office_delivery_status` in the original conversation to reconcile. Use `office_delivery_stop` only to stop the requested delivery.
4. When the user asks you to change a selection prepared on another computer, use `office_attach_selection({action:"prepare",ownerDevice})` here, then `office_receive({action:"selected",offerId})` there. Complete `office_attach_selection({action:"claim",offerId,selectionRef})` here. Use the returned request_id for the read and proposal tools (ppt=true for slides). Never add input paths. Suggest only edits in the selection. The user applies them on the owner computer.

## Choosing how to work

- New document from content: Cindy's built-in `make_docx`, `make_pptx`, `make_xlsx` and `render_pdf` are the quickest.
- Editing an existing `.docx/.xlsx/.pptx`: `document_inspect` to find paths, `document_edit` to change them. It keeps the rest of the formatting and needs no Python.
- For legacy `.doc`, `.ppt` or `.xls`: Microsoft Office must be installed to convert them with `document_convert` first.

## Pitfalls that lose content silently

- Word: change text inside runs; assigning `paragraph.text` in python-docx drops the paragraph's run formatting (`document_edit` find/replace keeps it). Chinese, Japanese and Korean text needs a `w:eastAsia` font as well as `run.font.name`.
- PowerPoint: neither python-pptx nor OfficeCLI tells reliably whether text fits its box; render changed slides and look for overflow and overlap.
- Excel: openpyxl writes formulas without results, so viewers and `data_only` reads see blanks until you run `document_recalculate`; fix every error cell it reports. Formulas set with `document_edit` get their value computed. Saving a workbook loaded with `data_only=True` replaces formulas with values. Writing a pandas DataFrame over an existing workbook drops its other sheets, formulas and formatting.
- Results name the program that rendered or converted the file. Renders by Microsoft Office match what the user sees in Office; renders by bundled OfficeCLI may differ slightly in line breaks or page breaks.

Render the pages you changed when layout matters; text, data or speaker-note edits do not need a render.
Keep the original file unless the user asks to replace it.
