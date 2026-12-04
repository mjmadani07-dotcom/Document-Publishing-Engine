# First general process graph renderer — 2026-12-04

Issue #3, based on the math protection branch/PR #13. Converter blob a5389d55e51be743fde28ee1058f02a5330668ec; backend blob 375d5c101acc20f9e783f16b576888408a5c50e0; graph test blob 360ae8aca272f3048e36b1183798227a81bc1f6b. These match the locally tested files.

## Implementation
- Reuse the validated DSL IR without inferring any nodes/edges. Optional local Graphviz dot backend for explicit process_flow TB/LR; generates JSON layout for auditing and Cairo PNG (220 dpi nominal), inserted as a single centered inline picture. Caption is kept with the picture.
- Supports branching, intermediate merges, cycles and basic shape/style mapping. Preserve parenthesized phrases and identifiers when wrapping, with RTL markers on mixed-script lines. Fit the image within current section dimensions; refuse visual rendering if effective nominal font size would fall below 8 pt. Legacy fallback remains available and is reported explicitly.
- Audit Graphviz JSON for node IDs, shapes, wrapped labels, positions, edge IDs/endpoints/styles/labels, arrow geometry and node-bound overlap. This is a layout-data audit, not complete image or Word visual validation.

## Tests
Linux, Python 3.13.5, Graphviz 2.42.4, Pandoc 3.1.11.1. No local dependency installation. 
Command: python -m unittest discover -s tests -p 'test_*.py' -v
Result: 15/15 passed in 30.589 s (10 math, 5 graph including four merge/cycle × TB/LR subcases).

| Real E-1231 | Baseline | Candidate |
|---|---|---|
| OMML | 57/58 | 58/58; strict pre-save, serialized and postprocess checks pass |
| Process graph | explicit_matrix | graphviz_png |
| Node/edge/label audit | 10/10/2 emitted as node/edge ledger | 10/10/2 positioned with arrow geometry |
| Image dimensions | none | 1046 × 1754 px; 4.755 × 7.973 in; nominal 11 pt |
| Word tables in technical profile | includes matrix/card tables | 7 source tables; one inline diagram |

Rendered the preview through LibreOffice. Visually inspected the diagram page (page 6): decision diamond, both labeled branches, arrows, merge and remaining chain are visible on one page. No obvious clipping or node overlap on that page. B Nazanin requested but unavailable locally (font fallback); actual Word and intended fonts not verified. The LibreOffice preview has 10 pages, last page blank; pagination and other known layout defects remain. Preview is a development sample, not release approval or technical field-procedure certification.

## Open work
- Windows Graphviz/Cairo and B Nazanin validation; font fallback reporting; exact text/label and edge crossing/overlap audits; vector/editable rendering tradeoffs; broader shapes, ranks, groups, lanes, notes and large/multi-page graphs; full regression across profiles and other diagram types.
- JSON and PNG are produced by separate Graphviz invocations from the same DOT. A successful JSON audit is not proof of the complete image's semantic/visual fidelity. Current renderer uses raster, not editable Word shapes. If Graphviz is missing, unsupported or graph does not fit, legacy layout is used with explicit warning, not full visual acceptance.
- Leakage, numbering, layout and non-math source fidelity are out of scope. Keep #3 open.
