# Word Native Viewer — work in progress (local only, not published)

Done:
- Scaffold copied from xlsx-native-viewer (zip/xml, fonts with Office cloud fonts e.g. Aptos, drawingml, charts, build scripts).
- `lib/docx_styles.js`: styles (docDefaults, basedOn chains, table styles + conditional formats), numbering/lists, borders, shading, colours.
- `lib/docx_math.js`: OMML equations -> MathML.
- Test fixture made by Word: `test/fixtures/report.docx` + reference `report.pdf` (scripts/make_fixture_word.ps1).

Next:
- `lib/docx_renderer.js` (document -> blocks/sections/headers/footnotes/anchors model), `render_core.js`, `render_worker.js`.
- `extension.js`, `media/viewer.js` (pagination in the webview), `viewer.css`, `i18n.js`, `package.json` + nls, icon.
- Tests, README (EN + pt-PT), CHANGELOG, screenshot.

Findings: Chrome's `line-height: normal` matches Word's single line height for Aptos/Calibri/Times/Arial,
so line spacing = normal * (line/240). Word sums space after + space before (no collapsing).
Do NOT push or publish: no GitHub repo yet (.github/workflows/release.yml would publish on push to main).
