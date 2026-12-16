# Word Native Viewer

Open Word documents (`.docx`, `.docm`, `.dotx`, `.dotm`) right inside VS Code, laid out like Word: real pages, headers and footers, styles, lists, tables, pictures, shapes, footnotes, comments and equations. The view updates live while the file changes. No Office required.

[Português (Portugal)](README.pt-PT.md)

![Word Native Viewer](docs/screenshot.png)

## Features

- **Pages like Word**: page size and margins per section, portrait and landscape, columns, page and column breaks, widow and orphan control, keep with next, keep lines together, table rows split across pages with repeated header rows.
- **Formatting**: paragraph and character styles (with `basedOn` inheritance and theme fonts and colours), line and paragraph spacing, indents, borders and shading, tab stops with leaders, highlight, sub/superscript, small caps.
- **Lists**: numbered, bulleted and multi-level lists, with restarts and legal numbering.
- **Tables**: table styles with banded rows and columns, first/last row and column formats, merged cells, borders, cell margins and vertical alignment.
- **Headers and footers**: first page, even and odd pages, with live `PAGE`, `NUMPAGES` and `SECTIONPAGES` fields. Table of contents page numbers (`PAGEREF`) are filled in from the layout.
- **Pictures, shapes and text boxes**: inline and floating, including charts and legacy VML pictures and watermarks.
- **Footnotes and endnotes**, **comments** (hover to read them), **tracked changes** (simple markup, all markup or no markup) and **equations** (shown as MathML).
- **Navigation**: headings pane, page selector, zoom (page width, whole page, 50–200 %), find with `Ctrl+F`, links that open in the browser or jump to bookmarks.
- **Live reload**: when Word, a script or an AI agent saves the file, the view updates in place, keeps your position and briefly highlights what changed.
- **Git diffs**: both sides of a diff of a `.docx` file are shown correctly.
- **Fast and private**: rendering runs locally in a background thread; nothing is uploaded.
- Interface in 10 languages: English, 中文, Español, Português, Français, Deutsch, 日本語, 한국어, Русский, Italiano.

## Usage

Open any `.docx` file in VS Code. To use the text editor instead, right-click the file → **Open With…**.

| Action | Shortcut |
| --- | --- |
| Zoom in / out / 100 % | `Ctrl +` / `Ctrl −` / `Ctrl 0` (or `Ctrl` + mouse wheel) |
| Previous / next page | `Shift+PageUp` / `Shift+PageDown` |
| Start / end of the document | `Ctrl+Home` / `Ctrl+End` |
| Find | `Ctrl+F` |

The **Word** button (and the **Open Document in Word** command) opens the file in Microsoft Word or your default app.

## Settings

| Setting | Default | Description |
| --- | --- | --- |
| `docxNativeViewer.autoReload` | `true` | Re-render when the file changes on disk. |
| `docxNativeViewer.highlightChanges` | `true` | Briefly highlight paragraphs and tables that changed during a live reload. |
| `docxNativeViewer.language` | `auto` | Interface language (`auto` follows VS Code). |

## Limitations

The layout is computed by the browser engine, so line breaks can occasionally differ from Word by a word, which can move a page break. Old binary `.doc` files and password-protected documents are not supported. Embedded OLE objects, SmartArt (unless it has a fallback picture) and form fields other than check boxes are shown in a simplified way.

## License

MIT
