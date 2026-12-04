# P0 math protection: first increment — 2026-12-04

Issue #2. Base converter blob db49ce70f190d66966b1be9a36dc7d39aa1bfdef; candidate blob 9150979927d025d1ce694dc0a25d4a1dea3e343b.

## Change
Register an inline Markdown parser rule before escape processing. Consume the full single-dollar expression into pending text so emphasis/escape rules cannot modify its internal LaTeX. Preserve the existing OMML and bracket/BiDi rendering path. No changes to the real source.

## Controlled comparison
Linux, Python 3.13.5, markdown-it-py 4.2.0, Pandoc 3.1.11.1. Same technical profile, strict-math, no Word postprocessing, no escape repair, no math cache.

| Fixture | Source equations | Baseline OMML | Candidate OMML | Candidate ordered math-tree match against direct LaTeX-to-OMML |
|---|---:|---:|---:|---|
| Real E-1231 | 58 | 57 | 58 | 58/58 |
| Synthetic expanded math | 9 | 8 | 9 | 9/9 |

Baseline real math-tree comparison missed 26 expected signatures and had 25 unexpected signatures (multiset comparison). Candidate has no mismatches. Example: 115,842,kg/h -> 115,842 [thin space] kg/h. P_Feed > P_Effluent is now present as native OMML. Inline code literal remains text.

Local command: python tests/test_math_fidelity.py -v — 2 tests passed (9.686s). Checks compare ordered structural math tree including operands and operators, not font/style or Word visual output. Reference is direct conversion by the same Pandoc backend, not an independent scientific validation.

## Remaining
Draft change only: expand delimiter, escaped-dollar/currency, raw table pipes, complex syntax, legacy profile, cache and malformed-expression cases; production semantic pre/postflight gating is not yet implemented. Windows/Word and PDF visual validation pending. Graph still falls back to explicit_matrix (10 nodes, 10 edges, 2 labels), and leakage, pagination and layout are unchanged. Keep #2 open.
