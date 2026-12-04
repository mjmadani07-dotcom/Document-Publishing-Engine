# Strict math gate — increment 2

Date: 2026-12-04. Issue #2, draft PR #13.
Verified converter blob: e12dd210d0abac777586ba676674311b4fe8cbe6.

## Implemented
- Strict preflight independently scans the documented dollar delimiters outside the existing source code mask; reports malformed/unclosed/mixed delimiters with line/column.
- The inline parser preserves escaped literal dollars until rendering and bounds inline math to one line.
- Strict conversion compares the ordered math tree (operators, operands, math attributes) against direct conversion of source LaTeX before saving. Counts alone are insufficient. Missing, extra or altered equations block new output. Zero equations are reported accurately.
- No changes to the immutable real fixture.

## Local verification
Linux, Python 3.13.5, markdown-it-py 4.2.0, python-docx 1.2.0, Pandoc available. No Word COM or dependency installation.

```sh
python -m py_compile converter.py
python -m unittest discover -s tests -p 'test_math*.py' -v
```

8 tests passed (24.127 s):
- Real E-1231 58/58 ordered mathematical signatures; synthetic 9/9.
- Literal escaped dollars and inline/fenced code remain literal, and single-line display math renders.
- Six malformed delimiter subcases fail preflight.
- A deliberately changed inequality operator fails structural integrity.
- A raw table pipe splitting a formula fails closed before saving.
- A document with no equations reports 0.
- A simple tender-profile fixture succeeds.

## Remaining
The scanner uses the legacy approximate code mask. Nested/indented lists, complex display syntax, HTML/link contexts, escaped pipes and other parser boundary cases require broader coverage. Raw table pipes are rejected by integrity checking, not correctly rendered. Unescaped currency is ambiguous; use USD or an escaped dollar as stated in the input contract. Strict checking is opt-in. The comparison uses the same Pandoc conversion backend and normalization and does not independently establish mathematical correctness. It compares document body before saving, not final Word/PDF or header/footer equations. Test cache behavior, strengthen source coverage and verify serialized output after optional Word COM before closing #2. No graph/layout/leakage changes. No release approval.
