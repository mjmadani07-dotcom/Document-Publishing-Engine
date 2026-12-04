# Typography regression and native numbering probe — 2026-12-04

Issues #5, #8, #12. Based on draft PR #23, converter blob 7b119b7455bc23d3d7fa2d4c389847c1d6952f14. New converter blob b6385b519667bec26621040f243929787fd9240f. No production numbering policy changed.

## Targeted fixes
- COM comma conversion now excludes numeric separators using the existing `_is_numeric_separator_at` predicate. Prior reproduction with Persian digits `۱۲,۳۴۵` and `۱۲, ۳۴۵` produced 3 replacement operations instead of the single prose comma. New test uses a recording Range with UTF-16 offsets and a leading supplementary-plane character. This is a mock of the Word range operations, not execution on Microsoft Word.
- Require an RTL alphabetic character before treating a paragraph's last ASCII period as a Persian sentence-final period. Pure English text with Persian/Arabic digits is not a Persian sentence. XML postprocess now uses the same selector as COM, excluding ellipses, decimal separators, and paragraphs containing simple or complex native field elements. Before patch the XML probe changed 4 paragraphs; now only the intended sentence is changed. XML tests check untouched paragraphs byte-for-byte, preserve text, and include both simple and complex fields. Three new typography tests pass. Changes are deliberately bounded, not full Unicode BiDi acceptance.

## Numbering probe and evidence
`tests/word_numbering_qa.py generate <fresh-path.docx>` creates a synthetic QA document, intentionally sparse, with six pages in portrait / landscape / portrait sections. Header uses native PAGE and NUMPAGES fields with LTR/English cached results, approximating the existing converter. Footer uses identical unlocked fields with RTL/Persian result runs and Persian cache. Includes a native TOC field, five Heading 1 entries and scientific/identifier controls. The TOC is intentionally not populated until refreshed in Word. Existing production fields remain unchanged.

`tests/word_numbering_qa.py check <pdf> --report <fresh-json>` optionally uses PyMuPDF to inspect extracted digit tokens in the header/footer regions. It checks numeric values across all pages and distinguishes Persian U+06F0–06F9, Arabic-Indic U+0660–0669 and Latin digits. It does not certify glyph appearance, page-vs-total positioning, TOC or Word acceptance. Both a visual review and an actual Word edit/save/reopen/refresh test are required. No global Word or system setting change, installation, or field flattening. See Microsoft Learn documentation for Options.ArabicNumeral and WdArabicNumeral: https://learn.microsoft.com/en-us/office/vba/api/word.options.arabicnumeral and https://learn.microsoft.com/en-us/office/vba/api/word.wdarabicnumeral . The setting belongs to the Word application; avoid changing it automatically.

Observed local LibreOffice render: 6 pages, orientations P/P/L/L/P/P, correct page indices and total in both header and footer, all Latin digits. An additional page and heading appended with python-docx, then rerendered: 7 pages, correct page indices and total on all 7, all Latin digits. Both extraction checks correctly fail the Persian digit criterion. This does not resolve #5, nor is the RTL candidate established to work in Microsoft Word. Two new structural/diagnostic tests pass. Synthetic probe sparsity is intentional. Probe and edited variant are diagnostic outputs only.

## Comprehensive regression (local)
Final candidate, four independent group runs: 75/75 portable tests passed; 0 errors, failures, skips, expected failures or unexpected successes.
| Group | Tests | Seconds |
|---|---:|---:|
| math | 13 | 23.786 |
| graph | 15 | 20.897 |
| content-layout | 29 | 14.270 |
| settings | 18 | 18.385 |
All existing runtime dependencies unchanged. No new required dependency; optional PDF diagnostic uses existing PyMuPDF QA dependency. GitHub CI of previous PR #23 confirmed successful, both Math regression 47385261284 and Portable document regression 47385261301. New candidate CI and actual Word remain separate.

## Real E-1231 non-regression
Actual editorial fixture, same technical profile and configuration; strict math/content/diagrams, SVG and Noto Sans Arabic, no Word COM, no math cache. Conversion 5.23 s. 58 OMML equations, 7 native tables, 63 body table rows, 1 audited diagram. Exact w:t fragment sequence, serialized OMML equation elements and table row counts match previous candidate. LibreOffice render: 7 pages, no blank/sparse body flags, all 7 pages pixel-identical to prior render at 0.5x raster scale. Long 90-page fixture not rerun this increment. Windows/Word, actual B Nazanin, exact Persian dynamic field and TOC, general diagram geometry, broader scientific content and complete visual acceptance remain open. No merge or stable release.
