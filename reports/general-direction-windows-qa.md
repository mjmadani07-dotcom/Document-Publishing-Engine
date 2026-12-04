# General SVG direction audit and Windows QA checkpoint — 2026-12-04

Issues #3, #8, #12. Based on draft PR #25 (head d4b5f185c7ba3c3f67c2336cbab7bd6f61b42f5c). Both workflows on that previous head verified completed/success: Math regression 47394190953, Portable document regression 47394191084.

## Changes and independent regressions

The general SVG layout previously checked presence of a path and arrow geometry, but did not check actual path endpoints and arrowhead direction. Added audit_general_directions in svg_diagram_backend.py. Parse the actual emitted M/L/C path; check source and destination shape boundary proximity, triangle tip/base orientation and continuity with the final path tangent, and sampled path points inside unrelated nodes. Rectangles, ellipses and diamonds in the existing supported ungrouped directed layout are covered. Check finite coordinates and unsupported path/arrow counts. This audit applies to general SVG only; compact SVG retains its previous separate direction audit.

Three independent negative tests reflect the arrowhead around its tip, disconnect a path from the source, and reroute through another node, without changing source edge metadata. All three tests failed on the old backend (corruption undetected) and passed on the candidate. Existing graph families (including TB/LR branch/cycle, organization/hierarchy and conceptual) remain covered by earlier regression. Geometry tolerances are 2 SVG points in the bounded checks and cubic/line segments are sampled at 16 subdivisions; a sampled check is not an exhaustive curve intersection or edge-edge/label collision proof. No source graph or diagram design change is intended. Unsupported geometries may be rejected rather than silently accepted; visual and Word acceptance remain separate.

Tested/synced code:
- svg_diagram_backend.py: 88fbbcc58bdf11aff0acd515c587144e83656a63
- tests/test_general_directions.py: b23a6a108e76e590e30a6fd7db7e4d85e3e878a2
- tests/run_regression.py: 02e5eadd6bd2f06b9d2babde98ada824833977ca
- converter.py unchanged: 0587e2b482a0f7125c014b78f3b2f61a1b7b19ae

## Final local regression
Four independently completed group runs, no skips/errors/failures/expected failures.
| Group | Tests | Seconds |
|---|---:|---:|
| math | 13 | 28.910 |
| graph | 22 | 27.099 |
| content-layout | 29 | 18.146 |
| settings | 18 | 22.786 |
| Total | 82 | |

Actual strict E-1231 conversion on current candidate (technical, SVG, automatic font, no COM or math cache): 5.19 s converter time, 58 native OMML equations, seven tables, one diagram, 10 nodes/10 edges/2 labels. Word visible text sequence and serialized equation elements exactly match prior output. All seven LibreOffice raster page images exactly match the previous render; no blank/sparse body flags. The report correctly discloses Noto Sans Arabic fallback because Vazirmatn remains unavailable. The 90-page QA fixture passed on PR #25; not rerun here.

## Windows QA package
A local curated ZIP was built from the tested code checkpoint ccfff8b4b9bf91526741e29bf5649889b44933bc: runtime modules, config, requirements, generation guideline v3.1, publication policy, templates, portable tests and fixtures, prior synthetic native-field probe DOCX and long Markdown, previous long-document QA and current regression JSON reports, Persian START_HERE.md, SHA256SUMS.txt. 59 files; ZIP CRC and each manifest digest verified. No font files, personal paths, software installers or private project documents included. Authorized E-1231 Markdown fixtures retained. This is a local QA subset, not an archive of the entire GitHub repo or a stable release. Existing internal version strings still require reconciliation (#1). Windows/Word and font acceptance must be performed on the target machine. No claim that package execution was verified on Windows.

## Remaining
Actual Vazirmatn generation, native Persian PAGE/NUMPAGES and TOC after Word field refresh, font and COM verification, more general graph geometry and complex/grouped DSL, scientific/data checks and final release gates. Prior successful local/CI tests are not proof of those criteria. Keep all existing incomplete issues open.
