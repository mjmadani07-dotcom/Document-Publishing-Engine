# Diagram design evaluation — Word-only scope

Date: 2026-12-04. Issue #3 / PR #14. The owner clarified: professional editable DOCX is the sole final deliverable. Diagrams may be high-quality images; PDF/HTML are QA only. Do not rewrite the converter or add separate publishing engines. ROADMAP.md and AGENTS.md on main were updated.

## Actual evaluation
All variants use the original E-1231 graph DSL, unchanged.
- Existing Graphviz Cairo: 1046 × 1754 px, 220 dpi nominal. Preserved structure but visual design insufficient (unequal widths, oversized decision/terminal, irregular branch path).
- Styled Graphviz trial: 1529 × 2720 px, 350 dpi nominal. Minimum common process-node width, rounded cards, increased weight on consecutive graph edges, smaller rank spacing and consistent palette. More aligned main chain; decision and diagonal bypass still visually less satisfactory. This styling trial is not adopted; its terminal shape was changed to a rounded box for evaluation only.
- Custom SVG + external Inkscape 1.4: 2246 × 3063 px, 350 dpi export. Consistent process widths, separate terminator and decision geometry, centered path, orthogonal shortcut, mixed Persian/Latin labels. Existing Python parser provides validated graph data. Preferred visual candidate for this topology, not a general backend decision.
- Mermaid: an installed bundle was found, but Chromium blocked both local file navigation and ordinary loopback HTTP navigation with ERR_BLOCKED_BY_ADMINISTRATOR. No Mermaid image was produced. ELK was not available locally. No new dependencies installed.

## Reproducible SVG experiment
`python experiments/diagram_design.py tests/fixtures/real/e1231-technical-proposal.md output/diagram-eval`

Requires local Inkscape and a Persian-capable installed font (Noto Sans Arabic used in Linux; no fonts distributed). Prototype blob c204c158995e6f0a813662b2538b8296741fd488 matches the tested local source. Generates SVG, PNG and audit JSON. Explicitly restricted to uniquely ordered TB chains with non-overlapping forward shortcuts, short edge labels and supported basic shapes. No project-specific node IDs. Not a production renderer; other topologies deliberately rejected.

Observed SVG audit: E-1231 10/10 nodes, 10/10 edges, 2/2 labels, 16 text-line bounds checked by Inkscape. Synthetic five-node decision/merge graph: 5 nodes, 5 edges, 2 labels, 5 text lines; a cyclic variant was rejected as unsupported. Audit checks text ignoring whitespace and inserted RLM, shapes, edge data, arrow markers and text bounds, not all route collisions or glyph semantics.

## Word integration experiment (local-only adapter)
Temporarily substitute the existing graph renderer callback to insert the SVG raster without changing the production converter. Same technical profile and strict math gate; all 58 equations matched before save, after serialization and postprocess; seven native tables, one image. Initial image 6.417 × 8.75 in moved to page 7 leaving its caption on page 6. Reserving 1.5 in of available diagram height in the experiment gave 5.764 × 7.86 in, approx. 390 effective DPI and 12.8 pt nominal diagram text. LibreOffice render page 6 visually checked: caption and complete graph together, readable, no obvious clipping. This is a fixed reserve experiment, not a general pagination fix. The render still has 10 pages; other layout defects remain. The unchanged converter reports graphviz_png because the callback was substituted; that field does not identify this experimental renderer correctly.

## Decision and next acceptance work
Keep the existing converter and approved roadmap. Continue developing a compact SVG visual design for arbitrary supported flow graphs using an established layout backend where appropriate; avoid maintaining multiple production renderers unnecessarily. Complete Mermaid/ELK comparison where available, test multi-branch, cycle, LR, hierarchy and long text. Choose the simplest offline solution that achieves professional visual and structural quality; Inkscape is an experiment, not a mandatory dependency. Verify image placement and font on actual Word/Windows. Do not merge this experimental candidate or close issue #3 based on the single successful case. No independent PDF/HTML publishing engines.
