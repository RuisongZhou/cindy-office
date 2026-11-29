# Office

Lets the AI in Cindy see and work on Word, Excel, PowerPoint and PDF files the way a person would: render pages to images, convert between formats, recalculate formulas, read and edit documents precisely, and show you the document page by page in the task's right sidebar.

GitHub: [RuisongZhou/cindy-office](https://github.com/RuisongZhou/cindy-office). Found a problem or have a suggestion? [Open an issue](https://github.com/RuisongZhou/cindy-office/issues).

## What it adds

| Tool | What it does |
| --- | --- |
| `document_render` | Renders pages, slides or sheets to PNG so the AI can check layout, overflow, overlap and fonts. |
| `document_convert` | Converts legacy `.doc/.xls/.ppt` to `.docx/.xlsx/.pptx`, or documents to PDF, CSV, ODF, RTF, TXT or HTML. |
| `document_recalculate` | Recalculates every formula, saves the results and lists error cells such as `#REF!` or `#DIV/0!`. |
| `document_preview` | Opens the file in the **Office** tab of the task's right sidebar: page through, zoom, switch between files previewed in the task. It reloads by itself when the file changes, so you can watch the AI's edits. |
| `document_inspect` | Reads the structure of a docx / xlsx / pptx (outline, text, any element by path or search). |
| `document_edit` | Edits a docx / xlsx / pptx in place while keeping its formatting: text, find & replace, tables, cells and formulas, slides, shapes, pictures, charts. All changes apply together or not at all; the previous version is kept for a day. |
| `document_check` | Finds problems: structure errors that make Office ask to repair the file, stale or failing formulas, numbers too wide for their column, broken references. |
| `document_fill` | Fills `{{key}}` placeholders of a template into a new file. |
| `document_reference` | Looks up exact element and property names for editing. |
| `document_status` | Shows which engines are installed and how to install missing ones. |

It also installs an **office** skill that tells the AI how to edit Office files without silently losing formatting (run formatting in Word, East Asian fonts, text overflow in slides, formula results in Excel).

## Requirements

- **Microsoft Office** (macOS) or **LibreOffice**, for Office files.
  - With Microsoft Word, Excel and PowerPoint installed on a Mac, they render pages, previews and PDFs, convert doc/xls/ppt and recalculate formulas, so what the AI and you see is what Office shows. The first time each app is used, macOS asks whether Cindy may control it.
  - LibreOffice is used without Microsoft Office (and on Windows and Linux), for OpenDocument and CSV files, and whenever an Office app does not respond. macOS: `brew install --cask libreoffice` or <https://www.libreoffice.org/download/>. Windows: `winget install TheDocumentFoundation.LibreOffice`. Linux: your distribution's `libreoffice` packages.
  - WPS Office cannot be used: on macOS it offers no automation interface.
- **Poppler** (optional) for faster, sharper PDF pages. Without it the plugin uses macOS QuickLook or LibreOffice.
- **OfficeCLI** (optional) for reading, editing, checking and filling documents. Install it yourself: `brew install officecli` (macOS / Linux), `scoop install officecli` (Windows) or `npm install -g @officecli/officecli`. See the [install guide](https://github.com/RuisongZhou/cindy-office/blob/main/docs/officecli-install.md). Without it, only the OfficeCLI-based tools are unavailable.

The plugin does not download or install anything. The settings page and `document_status` show what was found.

## Files and privacy

- Everything runs locally; no file leaves your computer.
- The tools only read files inside the task's working folder. Converted files are written next to the source and never replace an existing file unless you ask. In plan mode, outputs go to a temporary folder.
- Microsoft Office works on a copy of the file inside Office's own container folder, in the background, with alerts suppressed and macros disabled; your Office settings are restored afterwards, and apps the plugin opened quit after two idle minutes when no document is open in them. LibreOffice runs with its own private profile with macros disabled, so your LibreOffice settings are untouched. OfficeCLI runs without background processes or self-updates, with its settings kept in the plugin's folder.
- Rendered pages are kept in a temporary folder for a day; converted PDFs and preview pages are cached in the user cache folder (`cindy-office-kit`) with size limits.

## Good to know

- Results name the program that made them (`converter`, `convertedWith`, `recalculatedWith`), and the sidebar shows it under the file name. When an Office app was not usable, the result says why and that LibreOffice stood in.
- LibreOffice's layout can differ from Microsoft Office (line breaks, row heights, page breaks), especially when a document uses fonts that are not installed. On macOS the plugin then also uses fonts that Microsoft Office installed, and maps common Chinese, Japanese and Korean Windows fonts to their macOS counterparts.
- Workbooks rendered by Excel follow each sheet's print layout; with LibreOffice each visible sheet renders as one page.
- `document_recalculate` re-saves the workbook; check charts, pivot tables and macros before replacing the original.
- Macro-enabled presentations (`.pptm`) always go to LibreOffice, because PowerPoint for Mac cannot be told by script to keep macros off.
