# Direction cues and technical text integrity — 2026-12-04

Based on draft PR #22. User pointed out the apparent direction of the E-1231 No branch. Checked the actual original DSL and prior embedded/raster output. Its source explicitly says decision_cat -> step3 [label="خیر"]; the previous raster had a single left-pointing arrival arrow at step3, but no departure arrow. Do not reverse the declared flow or alter industrial source. The visual correction uses explicit triangular end arrowheads, plus an outward departure cue on a compact bypass path. The destination remains step3; the visible departure points right, arrival points left. The two arrowheads belong to the same continuous directed edge, not two independent relations.

## Changes and independent evidence
- svg_diagram_backend.py: compact M/H/V routes are parsed from actual emitted SVG path data. Audit checks start/end against source/target shape anchors, forward bypass routing and exact tip placement and orientation of polygon relative to final segment. Reject missing, extra or reversed arrows and reversed paths independently of edge metadata. The previous regression only checked marker presence. General Graphviz-based SVG layout still uses its existing checks and is NOT fully direction/route-collision audited.
- New shortcut regression reproduced failure before the fix (missing visible departure cue). New reversed-tip test reflects the polygon without changing the route or node IDs; rejected. Existing mutation test now removes explicit end polygon instead of marker attribute.
- converter.py: previous generic date normalization changed technical identifiers P-01-02-2024 to P-2024-02-01, and unlabeled 1/2/2024 to 2024/2/1. This was reproduced in actual DOCX. Tightened date token boundaries and day/month plausibility; ordinary text reorder only with explicit date cue in the same text fragment (date or تاریخ, optional colon); explicit metadata date normalization remains. Unqualified date-like strings are preserved intentionally rather than guessed. Mixed Persian/Latin digit groups such as 12۳۴ no longer acquire internal spaces, and stay in one directional run. Also guard the Word COM boundary-insertion routine against splitting two digits; actual COM not exercised.
- New three tests include exact expected values in ordinary text and Word table cells: identifier, date-like token, mixed digits, 12,345 kg/h, 5.6 bar(g), 70 °C, H₂O, E-1231, SAIEXWA0010. Reproduced 10 failures/subcase failures in prior implementation, then all three tests pass. This is bounded technical-data fidelity, not validation of all units or engineering facts. Dates split across Markdown formatting tokens may be preserved instead of reordered; metadata date is preferred for explicit date conversion.
- Local candidate Git blobs: converter.py 7b119b7455bc23d3d7fa2d4c389847c1d6952f14; svg_diagram_backend.py 3ba99a1a0669367aedeb539badd3e3aeb463b420; tests/test_svg_diagrams.py d4d646852e858da0375660aa114c3800f5ed025d; tests/test_text_integrity.py b17eff21bdc9da1467d097bd6cf5499728b24cf3; tests/run_regression.py 9e1ab90c4dc4d01c73417bffac305216887556b7. All synced blobs match local tested bytes.

## Regression
Final candidate: four independent group processes in parallel, all 70 tests pass, zero failures/errors/skips/expected failures.
| Group | Tests | elapsed seconds |
|---|---:|---:|
| math | 13 | 24.028 |
| graph | 15 | 20.785 |
| content-layout | 24 | 14.773 |
| settings | 18 | 18.540 |

Prior PR #22 head 0d121ad10c6c0596e233e36d094574cf44c9bf24 workflows verified completed/success: Math regression 47380731495, Portable document regression 47380731617. This is prior-head CI evidence only.

## Real E-1231
Original DSL unchanged, separate editorial fixture remains blob f04b7a5cadbf04d9534501523ca20b5ed39a00d1. Final strict math/content/diagrams SVG Word conversion with Noto Sans Arabic, technical profile, no Word COM, no math cache: 5.20 s converter total, 58 native equations, seven native tables, 63 rows, one diagram, 10 nodes/10 edges/2 labels, 395 effective DPI. Compared prior SVG candidate: all visible w:t fragment sequences identical, all serialized OMML equation elements identical, all table row counts equal. Seven portrait pages in LibreOffice PDF, body-extent percentages 97.2, 87.5, 97.8, 96.5, 95.4, 83.1, 68.1; no blank/sparse flags. Pages 1-4 and 6-7 pixel identical at the existing render resolution; page 5 changed only by diagram design (reviewed direction and layout). No independent PDF publication feature. Long 90-page test not rerun this increment.

## Remaining acceptance
Native Persian dynamic fields and TOC after Word refresh, actual Windows/Word and intended font, broader diagrams/groups/lanes and general SVG route geometry, further scientific values/units and contextual typography, final release and migration. No global setting changes, new dependency or merge. This is a draft increment, not a stable release.
