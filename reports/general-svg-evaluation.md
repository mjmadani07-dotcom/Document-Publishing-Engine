# General SVG diagram experiment — increment 2

Scope: professional editable DOCX only; diagrams as raster images. Issue #3 / draft PR #14. No production converter changes or dependency installation.

## Implementation
experiments/general_svg.py combines the prior compact chain/shortcut prototype with Graphviz layout geometry for general ungrouped directed graphs. It renders a shared visual vocabulary in SVG (rounded cards, decision diamond, terminator ellipse, restrained colors), using Graphviz's positions, splines and arrow polygons, then Inkscape CLI for 350 dpi PNG. Node sizing uses a first measurement layout and a common minimum width; LR gets narrower cards and closer ranks. Orthogonal routing is used for unlabeled edges; labeled edges use polyline routing. Supported trial types: process_flow, organization_chart, hierarchy, conceptual_model; no groups, lanes, notes, ranks or arbitrary attrs. Hierarchy alias is supported by code but not separately tested. Unsupported semantics fail explicitly.

## Reproduction
From branch root (Graphviz, Inkscape, Noto Sans Arabic font available locally):
`python experiments/evaluate.py`
Produces output/<fixture>/flow.svg, flow.png, audit.json, diagram-gallery-preview.docx and gallery-fit.json. Gallery is a separate QA document, not production output or an alternate publishing product. Source code blob 572a225944036bedfa8802067711a63725f547b9; evaluation runner blob 0970adca00db663caf265c8047aa0171e8667f67. Both verified against locally executed source.

## Observed results
| Fixture | Nodes | Edges | Labels | Text bounds checked | Mode | Minimum nominal font in A4 gallery |
|---|---:|---:|---:|---:|---|---:|
| Original E-1231 | 10 | 10 | 2 | 16 | compact_svg | 10.28 pt |
| Branch TB | 6 | 6 | 2 | 8 | general_svg | 10.00 pt |
| Branch LR | 6 | 6 | 2 | 9 | general_svg | 8.23 pt |
| Feedback loop TB | 6 | 6 | 3 | 9 | general_svg | 10.00 pt |
| Organization chart | 6 | 5 | 0 | 6 | general_svg | 10.00 pt |
| Conceptual model LR | 4 | 4 | 1 | 6 | general_svg | 10.00 pt |

6/6 cases passed structural and text-bound checks; 38 nodes, 37 edges, 10 edge labels; 54 text lines checked across all samples. Width of branch LR raster reduced from 4049 to 2795 pixels (~31%) with the tighter layout. All six images inserted at print size into separate A4 QA pages with minimum nominal font >=8 pt and 350–425 effective DPI. LibreOffice render produced six pages, no split images; regenerated gallery raster pages matched earlier reviewed pages pixel-for-pixel. Preview retains editable captions. Return arrows still too close together and the LR example is wide; visual acceptance is not complete. Actual Word/Windows and intended B Nazanin fonts remain untested.

Regression suite rerun: first 14 existing tests passed before command timeout; remaining real E-1231 graph+math test passed in a separate run (7.385 s). Thus 15/15 existing tests passed across two invocations. New design is an experiment; not wired into default converter and not verified by those existing tests. The E-1231 prior compact SVG integration is documented separately; this new gallery is not a full conversion of the actual source document.

## Remaining
Improve label/return-route spacing and chart symmetry, large diagrams and print fitting (including orientation), broader types and styles, grouping, font availability, actual Word visual tests and strict fallback. Add negative topology/geometry mutation tests and CI for the selected renderer before making it the default. Do not equate SVG metadata/JSON equality with proof of all visible arrow paths; inspect image output. No license/font distribution changes and no production dependencies added. Keep #3 open.
