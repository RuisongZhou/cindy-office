# Office

Lets the AI in Cindy see and work on Word, Excel, PowerPoint and PDF files the way a person would: render pages to images, convert between formats, recalculate formulas, read and edit documents precisely, and show you the document page by page in the task's right sidebar.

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

- **LibreOffice** on this computer, for Office files. macOS: `brew install --cask libreoffice` or <https://www.libreoffice.org/download/>. Windows: `winget install TheDocumentFoundation.LibreOffice`. Linux: your distribution's `libreoffice` packages.
- **Poppler** (optional) for faster, sharper PDF pages. Without it the plugin uses macOS QuickLook or LibreOffice.
- **OfficeCLI** for reading, editing, checking and filling documents. Click **Install OfficeCLI** in this plugin's settings. The plugin downloads the official release of [OfficeCLI](https://github.com/iOfficeAI/OfficeCLI) (Apache-2.0, about 35 MB) from GitHub, falling back to OfficeCLI's own mirror, and checks its SHA-256 (on macOS also the developer signature of AionUi Inc.). It goes into the plugin's own folder: your PATH, other AI tools and OfficeCLI's self-update stay untouched. An OfficeCLI you installed yourself is used too.

The plugin downloads nothing unless you click Install in its settings. The settings page and `document_status` show what was found.

## Files and privacy

- Everything runs locally; no file leaves your computer.
- The tools only read files inside the task's working folder. Converted files are written next to the source and never replace an existing file unless you ask. In plan mode, outputs go to a temporary folder.
- LibreOffice runs with its own private profile with macros disabled, so your LibreOffice settings are untouched. OfficeCLI runs without background processes or self-updates, with its settings kept in the plugin's folder.
- Rendered pages are kept in a temporary folder for a day; converted PDFs and preview pages are cached in the user cache folder (`cindy-office-kit`) with size limits.

## Good to know

- Pages are rendered by LibreOffice, so they can differ slightly from Microsoft Office, especially when a document uses fonts that are not installed. On macOS the plugin also uses fonts that Microsoft Office installed, and maps common Chinese, Japanese and Korean Windows fonts to their macOS counterparts.
- Each visible sheet of a workbook renders as one page.
- `document_recalculate` saves the workbook through LibreOffice; check charts, pivot tables and macros before replacing the original.
