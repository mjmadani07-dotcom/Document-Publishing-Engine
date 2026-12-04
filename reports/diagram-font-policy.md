# Diagram font policy and long-document rerun — 2026-12-04

Issues #3, #8, #12. Based on draft PR #24. Owner requested Vazirmatn for rasterized diagrams, independently of editable Word typography.

## Policy and implementation

- diagram_fonts.py chooses Vazirmatn automatically for generated diagram images in both Graphviz and SVG/Inkscape paths. The original configured document fonts are unchanged.
- Auto fallback: installed Noto Sans Arabic, configured document font, DejaVu Sans, Arial, in that order. Deduplicate names. Exact family availability checked via fontconfig where available; if unavailable or invocation fails, use existing matplotlib font manager with default substitution disabled. The Windows path and renderer-specific glyph fallback still need actual visual verification.
- Explicit --diagram-font (or SPYDER_DIAGRAM_FONT on direct invocation) is binding; if missing, image rendering fails rather than silently pretending to use it. Existing non-strict legacy layout fallback remains reported; strict-diagrams blocks publication and preserves the previous file.
- Reports and console explicitly distinguish font_requested, font_selected, font_selection, font_warning. Family availability does not prove which font draws every glyph. No global setting changes, new required dependencies, bundled fonts or automatic installation/download.
- Official project: https://github.com/rastikerdar/vazirmatn . Use an installed regular font family. Local font search found no Vazirmatn. Direct download of the official static TTF failed (network DNS / inaccessible URL). No actual Vazirmatn rendering or font-specific visual acceptance performed. Mocked installed-font selection is not evidence of real rendering.

## Evidence

Local exact Git blobs: converter.py 0587e2b482a0f7125c014b78f3b2f61a1b7b19ae, diagram_fonts.py 04a3a66658e295216be08ff256e40b9a2e41a8c8, tests/test_diagram_fonts.py e6a4bd3f26200a02097b1d055d274b1a1de53530, tests/run_regression.py 494dbe29afe9079f956eab1f53b4057bc083fc68. All synchronized bytes match local.

Four new tests: preferred family independent of body font; automatic disclosed fallback and explicit missing failure; reject fontconfig's default substitute as exact family match; real SVG DOCX with forced fallback choice to installed Noto and strict missing-explicit rejection preserving existing output. All passed.

Final regression four groups:
| Group | Tests | Seconds |
|---|---:|---:|
| math | 13 | 27.722 |
| graph | 19 | 27.334 |
| content-layout | 29 | 16.725 |
| settings | 18 | 21.774 |
Total 79/79 passed, no failures/errors/skips. Prior PR #24 both CI runs verified completed/success: 47390406519 (Math), 47390406586 (Portable document). New branch CI is a separate check.

## Real E-1231 (authorized editorial fixture)

Automatic font selection, SVG, strict math/content/diagrams, same technical profile, no Word COM, no math cache. Actual resolver returns Noto Sans Arabic, reports requested Vazirmatn and automatic_fallback. Converter reported 5.53 s. Identical embedded PNG SHA-256 c0f585c76063fb80d84760fe18e2c95f53c475223e65013e8009331dad27789a to previous Noto-rendered candidate. All non-math text fragments and 58 serialized OMML equation elements exactly match previous; 7 tables / 63 rows unchanged. LibreOffice 7 portrait pages, 7/7 PNGs match exactly at the existing render resolution, no blank/sparse body flags. Reviewed page 5 visually; since font was unavailable, this is compatibility evidence, not a Vazirmatn preview. Graphviz path covered by regression tests, no separate visual rerender of changed auto-font Graphviz in this increment.

## 90-page QA

Repeat tests/long_document_qa.py with 120 sections: 90 pages, 120 native tables with 5 rows each, 12 equations, all 480 identifiers in DOCX and PDF, conversion elapsed 12.21 s (runner), minimum body extent 90.1%, zero blank/sparse flags. Compared with prior integrated candidate using PyMuPDF half-scale raster, all 90/90 page samples identical. Synthetic document has no diagrams. Not full visual or actual Word acceptance.

## Remaining

Install/verify real Vazirmatn on the target machine and render all supported diagram families using it; compare label fit, mixed-language shaping, size and direction. No need for readers of the final Word to have the diagram font because the diagram is embedded as a PNG. Actual production-machine font availability, Word/Windows, Persian dynamic numbering/TOC and general diagram route geometry remain open. No merge or stable release.
