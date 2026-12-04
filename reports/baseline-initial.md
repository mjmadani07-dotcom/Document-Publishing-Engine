# Initial baseline observation — 2026-12-04

Scope: sanitized converter v12.2.3 (Git blob db49ce70f190d66966b1be9a36dc7d39aa1bfdef) and unchanged technical profile. Three synthetic fixtures were converted locally in Linux, using strict-math, no Word postprocess, no escape repair and no math cache. Python compilation passed. Each converter process exited 0 and produced DOCX. These are structural observations, not visual or Windows acceptance.

Environment observed: Python 3.13.5; python-docx 1.2.0; markdown-it-py 4.2.0; Pillow 12.3.0; lxml 6.1.1; matplotlib 3.10.8; Pandoc 3.1.11.1. mdit-py-plugins not installed in this environment. No dependency installation was performed.

| Probe | Expected | Observed | Result |
|---|---|---|---|
| Math comparison (#2) | 5 native equations including pressure comparison | 4 native OMML; comparison remained damaged plain LaTeX in table | FAIL |
| Math thin space (#2) | 12,345 kg/h, no extra comma | OMML text 12,345,kg/h | FAIL |
| Graph branch/merge (#3) | visual flowchart with decision and merge | explicit_matrix fallback, 6 nodes, 6 edges, 2 labels; audit reports PASS despite fallback | FAIL |
| Leakage gate (#4) | reject unresolved internal instruction and placeholder | DOCX produced; both remained visible; exit 0 | FAIL |

These four failures are known baseline defects, not successful publication. The synthetic negative input is intentionally invalid. A proposed portable probe runner is in tests/run_baseline.py; it was authored from these observations. Further unit/integration coverage and actual Word/PDF verification remain open. No original customer files were uploaded.
