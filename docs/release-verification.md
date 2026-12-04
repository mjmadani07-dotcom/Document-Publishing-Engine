# Candidate verification and migration

Word is the sole published artifact. PDF render is QA only. This is not a stable-release declaration.

## Reproduce the portable checks

Keep converter.py, markdown_preflight.py, document_settings.py, content_gate.py, graphviz_backend.py, svg_diagram_backend.py, diagram_gate.py, diagram_fonts.py and document_config.json together in the same directory. Existing CLI and Spyder settings remain in converter.py; do not copy only that file when migrating. Preserve local fonts/logo paths via configuration. Existing strict flags remain opt-in. Do not overwrite existing project sources or install dependencies without review. The normalized-math cache fingerprint changed; old entries can remain but are not used by the new fingerprint.

From repository root, with the documented runtime dependencies, Pandoc, Graphviz and Inkscape installed for the complete QA suite (Inkscape remains optional for default conversion):

    python tests/run_regression.py --report output/regression.json

For a time-limited environment use --group math, --group graph, --group content-layout and --group settings, each with a separate --report path. A skipped or missing expected test is not a pass. Future tests discovered by all are included automatically; keep the explicit group membership current. The historical baseline runner is observation-only, not the current release gate.

Optional internal PDF QA (LibreOffice plus PyMuPDF and NumPy; not runtime requirements):

    python tests/long_document_qa.py output/long-qa

Compare the generated visual pages, not only the count. Use the actual Word font and page settings for final acceptance.

## Windows / Microsoft Word manual gate (not performed yet)

- Use a separate candidate directory and backup; record the exact Git revision, Python, dependencies, Pandoc, Graphviz, Windows and Word versions and installed fonts. Check the same CLI and direct Spyder invocation.
- Generate the real authorized E-1231 review sample with strict math/content and the synthetic long fixture; test tender and technical plus metadata/branding variants. Include mixed portrait/landscape tables, 0/1/2 logos, long text and equations.
- Run requested Word postprocessing, refresh all fields including TOC and page fields, save, reopen, change content to force page reflow, refresh again. Confirm native editable equations/tables, exact source values/units, continuous dynamic Persian U+06F0–U+06F9 page/total numbers and TOC in Persian documents. Do not flatten fields or globally replace scientific digits to pass the test.
- Export a QA PDF from Word, review every page at readable resolution: no unintended blanks, clipped/split diagrams, overlap, broken glyphs, tiny type, missing labels, wrong direction, or excess whitespace. Review table headers/forms and caption placement. Legitimate cover/appendix/last-page space is not a defect by itself. Compare graphs against source edges and labels.
- Record actual pass/fail/blocked evidence, not Linux substitutes. Any unresolved critical or visual acceptance failure blocks a stable release. The optional SVG backend is integrated; verify it in Word with strict diagram mode. Keep Graphviz as the default until visual acceptance is documented. No software installation or global Word setting change performed by the converter.

See reports/integration-qa-initial.md and ROADMAP.md for current status.

Technical data check: preserve literal date-like identifiers and ambiguous unqualified numeric tokens. Only explicit date fields or date cues are normalized. Include mixed-script digits and known unit examples in the Word postprocess verification. Inspect compact bypass departure and target direction against the actual DSL; check general-layout edges manually.

Before changing production page fields, use the synthetic mixed-orientation diagnostic and manual Word procedure in docs/word-numbering-qa.md. A 6-to-7 page edit and refresh must preserve native fields and technical controls, with exact Persian page/total numbers and TOC after Word export. LibreOffice numeric continuity passed but Persian digit extraction failed; do not treat this as Word acceptance.

For diagram typography acceptance, install Vazirmatn on the generation system from its official project and use explicit `--diagram-font "Vazirmatn" --strict-diagrams`. Inspect `font_requested`, `font_selected`, `font_selection` in the separate report, check all labels and mixed Persian/Latin text, and review the Word-exported PDF at print size. A successful automatic fallback is not Vazirmatn acceptance. No font files are bundled. See docs/svg-diagrams.md.

## Windows QA package checkpoint

The local curated Windows QA bundle at code checkpoint ccfff8b4b9bf91526741e29bf5649889b44933bc includes runtime modules, configuration, guideline v3.1, templates, test fixtures and QA results, START_HERE.md, a synthetic numbering-probe.docx and long.md, and a SHA256 manifest. It is not a released installer. Extract to a new directory; use the existing Python/Spyder environment and installed Word, Pandoc, Graphviz, Inkscape and Vazirmatn (optional tools needed for their respective tests). Run the E-1231 reviewed fixture with strict math/content/diagrams and explicit Word postprocessing, then use the native numbering probe instructions and export QA PDF in Word. Do not copy only converter.py or overwrite existing documents. See reports/general-direction-windows-qa.md. Exact Word execution and native Persian numbering are still pending.
