---
name: office
description: Create, read, edit and check Word, Excel, PowerPoint and PDF files (docx, xlsx, pptx, pdf and legacy doc, xls, ppt). Load before working on such files; it explains how to render pages to check layout, convert formats, recalculate formulas and avoid silent formatting loss.
---

# Office files

The Office plugin (`office-kit`) runs Microsoft Office (LibreOffice when Office is not installed) and OfficeCLI on this computer. Call its tools with
`ghost_call({ ghost_id: "office-kit", tool, args })`. Paths are relative to the task's working folder;
copy a file there first if it lives elsewhere.

Look and convert (Microsoft Word, Excel and PowerPoint when installed, otherwise LibreOffice):

- `document_render` — pages, slides or sheets as images: the first two come back for you to see, every page is saved as a PNG path.
- `document_convert` — legacy `.doc/.xls/.ppt` to `.docx/.xlsx/.pptx`, or to pdf, csv, odt and more; never overwrites unless asked.
- `document_recalculate` — recompute every formula, store the results, and list error cells.
- `document_preview` — open the file for the user in the task's right sidebar; it reloads by itself after you edit the file.

Read and edit `.docx/.xlsx/.pptx` (OfficeCLI):

- `document_inspect` — outline, text, or one element by path / selector, with the paths `document_edit` uses.
- `document_edit` — set, add, remove, move or swap elements, find and replace; all operations apply together or not at all.
- `document_check` — schema errors and content problems (stale formulas, overflowing numbers, broken references…).
- `document_fill` — fill `{{key}}` placeholders of a template into a new file.
- `document_reference` — exact element and property names; look them up instead of guessing.

Edit Word and Excel together with the user (`.docx`, `.xlsx`, no OfficeCLI needed):

- `document_open` shows an Office file card. The user can click the file name to open the sidebar editor or click a paragraph group or worksheet to go straight to it.
- `document_read_section` reads an editable section and its version. For a request from the sidebar, pass its `request_id` to read the exact saved snapshot and instruction.
- `document_propose_edit` returns edits for the user to review. For a sidebar request, use the same `request_id`. For an edit requested in chat, first read the section, then pass `input`, `unit_id`, the Excel `range` if any, and the exact `base_version`. Include only changed items as `{id, value}`; Word takes complete plain paragraph text and Excel takes a cell value or an ordinary formula beginning with `=`. Let the user apply the proposal in the sidebar. Applied changes go to the edited copy alongside the original.

Edit slides together with the user (`.pptx`, no OfficeCLI needed):

- `presentation_open` — show a deck as a card with slide thumbnails. Clicking the file name opens the **Office** sidebar editor, and clicking a thumbnail goes to that slide. Right-click the task and choose **Office** to reopen the editor when the card is out of view.
- `presentation_read_slide` — the text boxes of one slide (shape_id, role, paragraphs, version).
- `presentation_propose_slide_edit` — propose new text for one slide. Nothing is written until the user applies it in the editor.

When a message says it is a change request from the Office editor in the sidebar, read the slide with `presentation_read_slide` and its `request_id` if the message does not list the text boxes, then answer only with `presentation_propose_slide_edit` and its `request_id`: change only that slide, give each changed text box's complete paragraph list, keep untouched paragraphs word for word, and do not edit the file yourself. While the user is editing a deck in the editor, use `presentation_propose_slide_edit` (with `input` and `slide`) for text changes they ask for in chat, too. Applied changes go to `<name>.edited.pptx`; read and render that copy, not the original, when you need the current state.

`document_status` shows which engines are installed. When a tool reports Office, LibreOffice or OfficeCLI missing or not responding, pass its hint on
to the user (the plugin does not install OfficeCLI; the user installs it themselves, e.g. `brew install officecli`, guide: https://github.com/RuisongZhou/cindy-office/blob/main/docs/officecli-install.md) instead of working around it.

## Choosing how to work

- New document from content: Cindy's built-in `make_docx`, `make_pptx`, `make_xlsx` and `render_pdf` are the quickest.
- Editing an existing `.docx/.xlsx/.pptx`: `document_inspect` to find paths, `document_edit` to change them. It keeps the rest of the formatting and needs no Python.
- Without OfficeCLI: python-docx, python-pptx, openpyxl (and pypdf for PDFs). Check with `python3 -c "import docx, pptx, openpyxl"`; if they are missing, ask before installing them into a virtual environment, never system-wide.
- OfficeCLI, python-docx, python-pptx and openpyxl cannot open `.doc`, `.ppt` or `.xls`; convert them with `document_convert` first.

## Pitfalls that lose content silently

- Word: change text inside runs; assigning `paragraph.text` in python-docx drops the paragraph's run formatting (`document_edit` find/replace keeps it). Chinese, Japanese and Korean text needs a `w:eastAsia` font as well as `run.font.name`.
- PowerPoint: neither python-pptx nor OfficeCLI tells reliably whether text fits its box; render changed slides and look for overflow and overlap.
- Excel: openpyxl writes formulas without results, so viewers and `data_only` reads see blanks until you run `document_recalculate`; fix every error cell it reports. Formulas set with `document_edit` get their value computed. Saving a workbook loaded with `data_only=True` replaces formulas with values. Writing a pandas DataFrame over an existing workbook drops its other sheets, formulas and formatting.
- Results name the program that rendered or converted the file. Renders by Microsoft Office match what the user sees in Office; renders by LibreOffice can differ in line breaks, row heights and page breaks, and the result lists fonts that were substituted.

Render the pages you changed when layout matters; text, data or speaker-note edits do not need a render.
Keep the original file unless the user asks to replace it.
