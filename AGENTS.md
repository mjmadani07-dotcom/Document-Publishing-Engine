# Development instructions

- Read ROADMAP.md, CHANGELOG.md, docs/baseline.md, docs/quality-gates.md and the relevant open issues before changing code.
- Work on one issue or coherent increment at a time; create a feature branch and link PR/commits to issue. Keep existing main behavior unless an approved change or bug fix is intended. Do not mark a task done until its evidence is recorded.
- P0: preserve scientific meaning, render graph edges faithfully, and prevent generation leakage. Never modify technical facts merely to make rendering easier.
- Deliver a professional editable DOCX as the sole final product. No independent PDF/HTML publishing engines or whole-language rewrite; PDF/HTML previews are QA only. Keep the existing Python converter for native editable text, tables and OMML; use a specialized offline renderer for diagram images when justified. Select the simplest visually acceptable technology using real E-1231 and synthetic fixtures. Image internals need not be editable.
- Preserve offline usage, direct Spyder execution, CLI and legacy Markdown/DSL. Keep document type and appearance independent. No project-specific rendering hacks.
- Add a failing reproduction test for each bug, then fix and rerun regression tests. Distinguish structural DOCX tests from actual Word/PDF visual tests. Do not claim Windows/Word verification from Linux.
- Strict publication must report and reject semantic loss, unsupported critical graphs or unresolved content problems. QA output must remain separate from the published document.
- Do not expose private industrial documents, personal paths, credentials, fonts or source data. Use synthetic fixtures or specific owner-authorized fixtures listed in tests/fixtures/real/README.md; other private regression inputs stay outside tracked paths. Do not install dependencies or alter system/user settings without authorization.
- Update ROADMAP/issue checklist, CHANGELOG and reports with changed files, tests, results, limitations and next action. Do not close unfinished issues.
