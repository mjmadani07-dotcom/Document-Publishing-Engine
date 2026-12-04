# Baseline provenance and known limitations

| Component | Original Git blob SHA | Public Git blob SHA |
|---|---|---|
| Markdown_to_Word_v12_2_3.py | 6cc3f0bf41eb3cb47558478299392b94b2d396c2 | db49ce70f190d66966b1be9a36dc7d39aa1bfdef |
| Markdown_Generation_Guideline.md | ed670154590fda6694f95153bfe6ff1704c29407 | ed670154590fda6694f95153bfe6ff1704c29407 |
| document_config.json | 4c044bb39cb29b65f23f99157a2c29f19bb82dd7 | 4c044bb39cb29b65f23f99157a2c29f19bb82dd7 |
| sop.md | 5d6c01531671d5d57101442b2f1cc057524afd6b | 5d6c01531671d5d57101442b2f1cc057524afd6b |
| technical-report.md | 99ca5e1f0f98a3c7a285d72c13b119a8dfd74b1b | 99ca5e1f0f98a3c7a285d72c13b119a8dfd74b1b |

The two changed lines set DEFAULT_LOGO_EMPLOYER and DEFAULT_LOGO_CONTRACTOR to None. This intentionally affects branding defaults; the rest of the converter is unchanged. The converter and JSON stay at repository root for legacy default config lookup and Spyder use.

The prior DocForge 0.9.4 candidate contract identified a different converter blob (7a29a478d2a88c286d3da984c2141099200de5f3), not the supplied 12.2.3 baseline. Do not silently substitute it. The CLI help still identifies itself as 12.2.1; reconcile version strings in #1. See docs/conversion-tool.md for this repo's contract.

## Known issues from review (not fixed)

- Inline math with paired underscores may be parsed as emphasis before LaTeX processing; strict-math alone cannot catch equations never recognized.
- Thin-space command may render as a comma. Native OMML count does not establish semantic fidelity.
- Conditional graph branching to an intermediate merge may degrade to node list and edge table.
- Generation instructions and unresolved placeholders may leak into output.
- Dynamic PAGE/NUMPAGES may display Latin rather than Persian digits.
- Uniform column widths, column-count-driven landscape, trailing empty portrait section and empty logo rows need improvement.
- Header/footer spacing, mixed RTL/LTR typography, document metadata and profile behavior require tests.

The owner-authorized E-1231 source is now in tests/fixtures/real/; original binary references are pending upload. Other industrial sources and outputs remain excluded unless individually cleared. Use private fixtures locally only with permission. The reviewed sample is evidence of defects, not a golden output. Dependencies and Windows/Word render verification are pending #1/#12.
