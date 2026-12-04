# Optional SVG diagram rendering

Keep the original Markdown diagram DSL. Word remains the only final output. No separate PDF publishing product. The SVG is generated internally and rasterized to PNG for Word insertion.

For this optional renderer install Graphviz and Inkscape yourself from their official distributions, with dot and inkscape executable on PATH. Use a locally installed Persian/Latin-capable font. The converter does not install software or fonts. The default Graphviz path remains compatible without Inkscape. Keep all engine modules together; the optional renderer uses svg_diagram_backend.py and strict image verification uses diagram_gate.py.

CLI example (use an installed font name appropriate for the destination):

    python converter.py input.md --diagram-renderer svg --diagram-font "Noto Sans Arabic" --strict-diagrams --strict-math --strict-content --no-word-postprocess --output output.docx

For direct Spyder invocation, set SPYDER_DIAGRAM_RENDERER = "svg", SPYDER_DIAGRAM_FONT to the installed font name (None means the configured document font), SPYDER_STRICT_DIAGRAMS = True. Leave defaults unchanged for legacy use. CLI explicit renderer takes precedence.

Currently supported: ungrouped directed process_flow, organization_chart, hierarchy and conceptual_model, TB/LR; basic process, decision and terminator shapes; solid/dashed/dotted/bold edges in general layout. Compact vertical chain with forward shortcuts where supported, otherwise general layout. Group/lane/note/rank/other unsupported semantics are rejected for the SVG backend. Without --strict-diagrams the converter may fall back to a legacy layout and reports the reason. With --strict-diagrams any recorded non-audited fallback blocks publication, including legacy ASCII if it is not audited as an image. Explicit word:plain content remains literal by design. Strict checks verify the actual embedded image after postprocess; a legitimately re-encoded image in Word may fail and requires investigation. Rendering checks do not replace manual visual review; routes, fonts, mixed-direction text and page fit require real Word verification. No global settings are changed.

Compact chain/bypass diagrams now use explicit arrowhead polygons with an additional departure cue on bent bypass routes. Audit actual M/H/V route endpoints and arrowhead orientation against shape geometry; it does not reverse or reinterpret the source DSL. General-layout route validation remains more limited and still needs visual review.
