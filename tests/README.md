# Regression suite

Status: baseline setup, not complete. Public fixture set must include math stress, graph stress, RTL/BiDi, adaptive/wide/long tables, pagination, branding (0/1/2 logos), forms and checklists, leakage (positive and negative controls), SOP/report, a synthetic composite proposal and 80–100-page test. Add expected semantic values and visual review criteria. Keep actual customer documents in private local paths.

Run portable tests first; separately document Windows/Word COM and PDF visual gates. See #1 and #12. Do not confuse passing smoke tests with semantic fidelity.

## Current portable regression candidate

Run `python tests/run_regression.py --report output/regression.json` from repository root. Four group runs are available for short invocations; all expected test modules and required executables must be present. Skips are not accepted. The authorized E-1231 fixture is the explicit exception to private-document exclusion. See docs/release-verification.md and reports/integration-qa-initial.md. Long PDF QA and actual Windows/Word checks remain separate.

The full graph group now includes optional SVG renderer integration regressions; install Inkscape and a compatible font such as Noto Sans Arabic for QA. The default converter does not require Inkscape. See docs/svg-diagrams.md.

Typography regressions include a mocked COM Range and real OOXML fixtures; the mock does not certify Word behavior. tests/word_numbering_qa.py generates a manual Word diagnostic, and optionally checks exported PDF header/footer digits (PyMuPDF). See docs/word-numbering-qa.md. A correct number using Latin or Arabic-Indic codepoints does not pass exact Persian extraction.
