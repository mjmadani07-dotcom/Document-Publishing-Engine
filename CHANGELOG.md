# Changelog

## Unreleased — baseline initialization

- Established public repository and issue-based roadmap targeting 12.2.4, 12.2.5 and 12.3.0.
- Imported v12.2.3 converter with two personal default logo paths set to None; no other converter changes.
- Imported unchanged guideline v3.0, configuration schema v1 and SOP/technical report templates.
- Known math, graph, leakage, numbering and layout issues remain open; no stable release asserted.
- See docs/baseline.md for provenance and docs/quality-gates.md for acceptance rules.

## Unreleased — draft candidates (not a stable release)

- #13: inline math protection, strict structural and serialized OMML verification.
- #14: audited Graphviz process flow and experimental SVG designs; visual selection pending.
- #15: Markdown guideline 3.1 and separate heuristic content screening.
- #16–#17: adaptive tables, page transitions, compact branding; Persian dynamic digits remain unresolved.
- #18: populated wide table fit estimates, leading blank page prevention, repeatable 90-page QA.
- #19: built-in profile parity, partial JSON overrides and envelope validation.
- #20: nested configuration validation, optional flat YAML metadata, separate document type, CLI/Spyder precedence and four authoring templates with separate acceptance guidance. Legacy E-1231 output unchanged under identical configuration.
- Integration candidate: pure Markdown preflight extraction, preserve native text/operatorname commands, cache fingerprint v3, 57 portable tests and repeated 90-page QA. See reports/integration-qa-initial.md.
- Optional SVG diagram rendering integrated with the Word converter, explicit strict fallback rejection and embedded-image verification. 65 local portable tests passed; E-1231 still seven pages with improved diagram. See reports/svg-integration.md. Graphviz remains default.
- Compact SVG bypass departure and destination arrows, path/tip direction checks, preserve date-like technical tokens and mixed-digit values. 70 portable tests passed; E-1231 seven pages and identical body/math. See reports/direction-text-integrity.md.
- Protect numeric separators and native fields in typography postprocess, require actual RTL letters for Persian sentence-final punctuation, and add mixed-orientation native numbering/TOC Word probe. 75 portable tests passed; all 7 E-1231 pages match previous raster at 0.5x. Persian dynamic numbering remains unaccepted. See reports/typography-numbering-probe.md.
- Diagram image font policy: prefer locally installed Vazirmatn independently of editable text, disclose automatic fallback, reject unavailable explicit font in strict mode. 79 portable tests and repeated 90-page QA passed. Actual Vazirmatn render not yet tested. See reports/diagram-font-policy.md.
- General SVG direction audit checks actual M/L/C route endpoints, arrow orientation and sampled unrelated-node intersections. 82 portable tests passed, E-1231 seven exact matching pages. Curated Windows QA package prepared; actual Word and font verification pending. See reports/general-direction-windows-qa.md.
- All remain draft; earlier portable tests, complete visual review, Word/Windows and release gates required. See ROADMAP and reports.
