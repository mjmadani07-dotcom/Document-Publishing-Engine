# Word numbering manual verification (Issue #5)

Purpose: separate Word display behavior from cached DOCX field results. The probe is synthetic and intentionally sparse, not a publication sample. Its native PAGE/NUMPAGES and TOC fields remain editable and unlocked. No change to production numbering yet.

## Generate (optional)

    python tests/word_numbering_qa.py generate output/numbering-probe.docx

Alternatively open the prepared probe in the testing package. Use a copy so the original is preserved. No additional application settings, dependencies or fonts are installed by this generator.

## Actual Microsoft Word on Windows

1. Record Word version, Windows version, whether B Nazanin is installed, and current numeral display option (File > Options > Advanced > Show document content > Numeral, if available). Start with your existing settings. Do not globally replace digits or turn fields into fixed text.
2. Open the probe. In the first page update the entire TOC. Repaginate, refresh header and footer fields (select fields in their respective story and press F9), save as a new DOCX, reopen, and check the page and total fields in all sections. Header is the LTR baseline, footer the experimental RTL Persian-format result run. Expected initial result: pages 1–6, total 6, five TOC entries. Visually record Persian vs Arabic-Indic vs Latin digit shapes, and page/total order. Check that the technical controls E-1231, 5.6 bar(g), 12,345 kg/h and P-01-02-2024 retain their values and expected formatting. Export QA PDF A using Word.
3. Go to the end of the document (Ctrl+End), insert one page break (Ctrl+Enter), add a new Heading 1 with a short title, and one body paragraph. Update the entire TOC, repaginate, refresh PAGE/NUMPAGES, save as another new copy and reopen. Expected: seven pages, total 7, six TOC entries, no number restart at orientation changes. If pagination differs, record actual page count and inspect. Export QA PDF B. Repeat manual checks of digit shapes and technical controls.
4. If needed and only with the user's explicit agreement, try Word's context-dependent Numeral option, record its previous value, test on a separate copy and restore it afterwards. This is an application-level preference, not a guaranteed per-document solution. See https://learn.microsoft.com/en-us/office/vba/api/word.options.arabicnumeral and https://learn.microsoft.com/en-us/office/vba/api/word.wdarabicnumeral . Do not use global Hindi numeral mode as a substitute for preservation of scientific numbers. Do not assume a Persian-looking glyph implies U+06F0–U+06F9.

## Optional extraction diagnostics

    python tests/word_numbering_qa.py check output/word-export-A.pdf --report output/word-A.json
    python tests/word_numbering_qa.py check output/word-export-B.pdf --report output/word-B.json

PyMuPDF is optional for this check only. Reports require exact Persian codepoints and expected numeric values in both extracted regions; return code is 0 only for the footer's exact Persian check (not overall acceptance). Extraction may differ from visible glyph shaping; inspect the PDF and native Word fields. The diagnostic does not test TOC formatting or determine which token was page vs total; check those manually. Keep all QA documents and reports separate from the published DOCX.

Record the two Word-exported PDFs, Word version, numeral setting, visual observations and optional JSON reports. A failed or inconclusive result leaves #5 open. This procedure is unexecuted in actual Microsoft Word as of this checkpoint. The separate release-verification guide covers the full production converter and the long-document and diagram gates.
