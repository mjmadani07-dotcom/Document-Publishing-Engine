# Integration and regression checkpoint — 2026-12-04

Issues #2, #11 and #12. Based on draft PR #20, converter blob a24c41a0eee6ee18f44955221111fbaee2c0330b. Candidate converter blob 2ae1224831028b1ef9124f1ea3513503609ed09f. New markdown_preflight.py blob 8241c68ecfc8d325a4ba71b06d648d134b78e492. All changes remain unreleased.

## Changes
- Extract 415 lines of pure source/XML legality, Markdown code masks, math delimiter scanning, math table pipe protection, source location, explicit control repair and file preflight into markdown_preflight.py. Re-export existing function names and exception from converter.py; preserve existing Spyder/CLI interface. Keep mutable XML replacement counters and math rendering/verification orchestration in converter.py. No blanket architecture rewrite.
- Fix semantic loss in normalize_math: preserve original LaTeX text and operatorname commands instead of rewriting to mathrm. Direct Pandoc comparisons showed the old renderer split Pressure Shell, Combined Feed, and Effluent Side into individual letters without spaces. New renderer retains literal text groups, including Persian text and the real formula's two subscripts. Version the cache fingerprint to omml-v3; require exactly one OMML node and reject Pandoc math-conversion warning. Same-backend integrity checks are complemented by three independent expected-text/structure tests. Nested text commands unsupported by the installed Pandoc may now fail instead of being silently rewritten; review source rather than substituting commands.
- Restore the four earlier math/graph regression modules and math fixture to the local workspace, verified against repository Git blob SHA, before comprehensive testing. Add four preflight tests and three math-text tests. Existing tests unchanged.
- Single runner tests/run_regression.py requires expected test modules and Pandoc (plus dot for all/graph). Fails on skips, expected failures, unexpected success, errors or failures. Optional report JSON. Update existing process graph workflow to trigger on relevant Python/config/template/guideline changes and run all tests; CI not yet verified.

## Local execution evidence
Linux Python 3.13.5, python-docx 1.2.0, markdown-it-py 4.2.0, Pillow 12.3.0, lxml 6.1.1, matplotlib 3.10.8, Pandoc 3.1.11.1, Graphviz 2.42.4, LibreOffice 25.2.3.2. Optional mdit-py-plugins absent; PyMuPDF 1.26.7 and NumPy 2.3.5 used for QA only. No dependency installation or system configuration changes.

Ran tests/run_regression.py in four groups due to local invocation time limit. All final groups:
| Group | Tests | Seconds | Failures/errors/skipped |
|---|---:|---:|---:|
| math | 13 | 20.602 | 0/0/0 |
| graph | 5 | 5.999 | 0/0/0 |
| content-layout | 21 | 9.899 | 0/0/0 |
| settings (including preflight and templates) | 18 | 15.336 | 0/0/0 |
| total | 57 | 51.836 | 0/0/0 |

An initial pre-refactor all-in-one invocation was stopped by the local time limit; it is not counted as a pass. Four group runs on the final candidate completed with no expected failures or skips. Default all-group CI command is defined but not executed to completion in this environment.

## Actual E-1231 editorial fixture
Same technical profile, strict math/content, no Word postprocess/no math cache. Conversion 4.46 s (converter-reported total). Native OMML 58, body tables 7, table rows 63, diagram images 1. Strict pre-save/serialized/postprocess math verification passes. Visible non-math w:t text list exactly matches previous candidate (694 text fragments), row count unchanged; intentional changes to OMML text groups. Actual formula now contains Pressure, Shell + Combined Feed, >, Pressure, Effluent Side as five text values. LibreOffice seven portrait pages, no blank/sparse body flags; extent 97.2, 87.5, 97.8, 96.5, 98.6, 85.8, 68.1 percent. Contact-sheet review confirms no obvious new large pagination defect; not a full-size every-page acceptance or Microsoft Word certification. Graphviz remains default; experimental SVG not integrated or approved.

## Long document rerun
tests/long_document_qa.py with 120 sections: 90 pages, 120 native tables, 5 rows/table, 12 equations, all 480 identifiers in source order in DOCX and multiset in PDF; 10.5 seconds conversion measured by runner, minimum body extent 90.1%, zero flags. Compared previous approved stress *preview* at 0.5x raster scale: 90/90 page images equal. This is a regression fixture, not evidence that all long layouts are accepted. Actual Word verification remains required.

## Release blockers
- Exact Persian dynamic PAGE/NUMPAGES and TOC after Word field refresh (#5), intended B Nazanin typography, Windows/Word validation.
- SVG/diagram visual design, route collisions, complex/grouped DSL, strict visual fallback and real Word print fit (#3); still Graphviz default. Structural tests do not establish visual acceptance.
- Scientific content verification, independent broader units/value and source completeness checks, long mixed sections and narrow equation headers, full template/type coverage and remaining safe modular extraction.
- Confirm GitHub Actions, dependency compatibility, migration, and acceptance on current stacked candidate before merging or releasing. Do not mark any open issue done on these tests alone.
