# P1 adaptive tables and pagination — synchronized tested increment

Issues #6 and #7. Code blob e6eaa1a1f8d8470a18f23eb6ae3a2f7276994ddc, test_layout.py a99f2360e27224b1e513edbdb91deb80445d1504, layout_qa.py b0f75a66f8c18743796ffce196729aa3d30c18ad.
The converter, test file and QA utility were synchronized byte-for-byte from the locally tested previous increment. The original source fixture remains immutable; the separate content-reviewed E-1231 is used.

- Avoid unconditional empty portrait section after a terminal landscape table.
- Restrict keep-with-next chains to adjacent headings/captions and bounded short introductions, not arbitrary prose/list items.
- Estimate content-demand widths for narrower tables and blank wide forms; keep feasible blank forms in portrait and preserve writing space. Dense wide tables still use landscape.
- Keep short checklists together when the estimated height is safe; do not make long checklists atomic.
- Use optional layout_qa.py to flag empty body and sparse vertical extent in a rendered PDF (PyMuPDF and NumPy for QA only). A flagged page requires review, not automatic deletion. Intended blank cover/appendix pages need context-aware review.

Previous local render of the real candidate in LibreOffice: 10 -> 8 -> 7 pages; last blank page removed, all seven final pages portrait, checklist and logsheet on final page. 58 equations, 7 body tables, 1 diagram, unchanged visible body text and row counts. Body extent estimates: 97.2, 88.9, 97.8, 96.5, 98.6, 85.8, 68.1 percent. No page below heuristic threshold 55%. Five structural layout tests and nine content tests passed. This is not a general fit guarantee or actual Microsoft Word acceptance. Remaining: dense equations/units in narrow header cells, long multi-section documents, richer content-based table fit and intended blank-page handling. Keep both issues open.

This branch is stacked on the content gate branch; do not merge independently ahead of earlier P0 work. PDF is a QA artifact only.
