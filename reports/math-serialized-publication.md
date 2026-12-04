# Strict math gate — increment 3

Date: 2026-12-04. Issue #2, PR #13. Tested converter Git blob: 8f58512b4d44bfcec6b9a75696744f15f83489ad.

- Protect raw and escaped pipes inside inline math from Markdown table splitting, restoring exact LaTeX before inline parsing.
- Version the persistent cache fingerprint (omml-v2); strict reference conversion explicitly bypasses persistent cache and uses a separate fresh temporary work directory.
- Verify body OMML again from the serialized DOCX after save and grayscale processing. In strict CLI mode, stage output in the destination directory and recheck after OOXML patches and requested Word processing. Replace the destination only on success; preserve previous output on failure. Requested Word processing failure blocks strict publication.
- Updated table test: absolute value and norm now render correctly instead of being rejected. Added deliberate cache poisoning and postprocess mutation tests.

Local command: python -m unittest discover -s tests -p 'test_math*.py' -v
Result: 10 tests passed in 24.115 s, including E-1231 58/58, synthetic 9/9, six malformed-delimiter subcases, literal dollars and code, tender profile, zero equations, deliberate changed operator, both table pipe cases, cache corruption and preserving an existing destination when postprocess deletes an equation.

No Windows/Word COM or final PDF rendering was performed. The postprocessing mutation test is a simulated failure of an OOXML patch, not a Word COM test. Reference uses the same Pandoc conversion backend/normalization, not independent scientific correctness. Header/footer math and non-math values/units, complex nested markup contexts, and a broader corpus remain open. No automatic release approval or full publication QA. Strict mode is opt-in.
