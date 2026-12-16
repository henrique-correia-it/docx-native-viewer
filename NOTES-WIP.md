# Word Native Viewer — local only, not published

Status (2026-12-16): feature complete for a first version; `npm test` passes (11 tests). Layout checked against
Word's own PDF of `test/fixtures/report.docx` (same 4 pages, page breaks, columns, table, footnote, shapes).

Do NOT push or publish: there is no GitHub repo, and `.github/workflows/release.yml` would publish to the
Marketplace on a push to main.

Architecture:
- `lib/docx_renderer.js`: document -> model (sections, flow blocks as HTML, header/footer parts, footnotes,
  endnotes, comments, floating anchors, fonts, CSS classes, outline). `docx_styles.js` resolves styles and
  numbering, `docx_math.js` turns OMML into MathML, `drawingml.js` draws pictures/shapes/charts as SVG.
- `media/viewer.js`: measures blocks with the real fonts (normal line height per font = Word's single
  spacing), lays out tab stops, paginates (summed spacing, widow/orphan, keep-with-next chains, table rows
  with repeated headers, footnotes, sections/columns), then renders absolutely positioned page fragments.

Known gaps / ideas:
- Column balancing at continuous section breaks; text wrapping around floats placed by the page layer.
- Vertical alignment of pages (`vAlign`), line numbering, page borders "art".
- Right-to-left documents are only partly handled.
