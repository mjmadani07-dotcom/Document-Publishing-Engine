# P1 compact dynamic headers — initial candidate

Issues #5 and #8. Built on the previously tested P0 content + P1 layout branches. Sole output remains editable Word; PDF rendering is internal visual QA.

## Changes
- Header columns exist only for successfully validated image files (Pillow + python-docx image parser). Invalid assets warn and occupy no columns. Zero/one/two valid images yield one/two/three columns. Header content is rebuilt idempotently; leading/trailing empty paragraphs are compact.
- Full title is default; optional profile setting `header.short_title` overrides only the header, never H1 or body. Project title is omitted if empty. Date, code and revision shown only if available, without an empty branding row. Initial metadata extracted for standard profiles without removing source lines. Tender retains native page fields in its footer. Compact title+metadata design replaces the old fixed two-row, three-column bordered header grid in this candidate.
- Native PAGE/NUMPAGES remain unlocked and dynamic; body values untouched. No global Word or OS numeral options changed.

## Verification
5/5 header structural tests (valid asset counts, corrupt/missing asset, explicit title override/idempotence, mixed orientation, tender header/footer), plus 5/5 layout and 9/9 content rerun successfully (19 total this increment). Full earlier graph/math suite not rerun in this increment; real strict equation comparison passed separately. Synthetic one- and two-logo previews showed cropped right logo border on first render; width allowance increased, two-logo rerender confirmed complete borders. Use synthetic logos, not corporate logos. Default B Nazanin unavailable in Linux; synthetic header tests used Noto Sans Arabic for visual proof only.

Real E-1231 editorial regression, technical profile with header.enabled=true, --strict-content --strict-math --no-word-postprocess --no-math-cache. Conversion 4.53 s. Native equations 58/58 (pre-save, serialized and postprocess), 7 body tables, 1 graphviz PNG diagram; no content screen findings. Same body extent as last layout candidate; seven portrait pages, no blank/sparse body under 55% threshold. All seven headers show full title and PKX-E1231-TP-001 with dynamic page index 1..7 and total 7 in LibreOffice render. Diagram remains previous Graphviz production candidate, not the experimental SVG design. Header/footer fonts, very long titles and real mixed-section pagination need Windows/Word acceptance.

## Page numeral probe (Issue #5, NOT accepted)
`python tests/probe_page_numbers.py output/number-probe` generates three small documents containing dynamic fields with RTL, fa-IR language and Persian cached result, using decimal, hindiNumbers and experimental custom digit format. LibreOffice updated all three to ASCII 1..3 and total 3. Native field continuity verified; exact Persian U+06F0–U+06F9 post-update is unresolved. A cached Persian digit or globally reshaping all digits is not sufficient. Do not flatten fields, change application-wide numeral settings automatically or modify scientific numerals. Validate with Microsoft Word in Windows, PAGE/NUMPAGES + TOC + mixed orientations, reopen/update fields and export PDF; inspect actual displayed glyphs and extracted codepoints separately. Keep #5 open. This probe documents a negative result, not a new production format.

## Remaining
No CI result or Word COM execution verified. Keep #8 open pending longer titles, intended fonts, valid real logos, full tender layout, and BiDi acceptance. Keep #6/#7 open for dense wide tables, multi-page and long document regressions. All PRs remain drafts, no main merge or release approval.
