# Development instructions

- Read ROADMAP.md, CHANGELOG.md, docs/baseline.md, docs/quality-gates.md and the relevant open issues before changing code.
- Work on one issue or coherent increment at a time; create a feature branch and link PR/commits to issue. Keep existing main behavior unless an approved change or bug fix is intended. Do not mark a task done until its evidence is recorded.
- P0: preserve scientific meaning, render graph edges faithfully, and prevent generation leakage. Never modify technical facts merely to make rendering easier.
- Preserve offline usage, direct Spyder execution, CLI and legacy Markdown/DSL. Keep document type and appearance independent. No project-specific rendering hacks.
- Add a failing reproduction test for each bug, then fix and rerun regression tests. Distinguish structural DOCX tests from actual Word/PDF visual tests. Do not claim Windows/Word verification from Linux.
- Strict publication must report and reject semantic loss, unsupported critical graphs or unresolved content problems. QA output must remain separate from the published document.
- Do not expose private industrial documents, personal paths, credentials, fonts or source data. Use synthetic fixtures or specific owner-authorized fixtures listed in tests/fixtures/real/README.md; other private regression inputs stay outside tracked paths. Do not install dependencies or alter system/user settings without authorization.
- Update ROADMAP/issue checklist, CHANGELOG and reports with changed files, tests, results, limitations and next action. Do not close unfinished issues.
