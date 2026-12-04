# Issue #4 — Initial content quality gate and guideline 3.1

Target: v12.2.4. Local increment based on the previously verified PR #14 converter blob `a5389d55e51be743fde28ee1058f02a5330668ec`. GitHub read/write connection returned internal errors; this increment is not committed, merged, or released. Do not close #4. Apply only after checking remote branch and reviewing conflicts.

## Changes
- New `content_gate.py`: offline contextual rules, source locations, separate JSON QA, two document contexts, source/serialized DOCX inspection. Distinguishes known production-reference patterns and unresolved placeholders from ordinary technical references, checkboxes and empty table fields.
- `converter.py`: optional `--strict-content`, `--content-context`, `SPYDER_STRICT_CONTENT`; checks preflight and postprocess, stages output and blocks on high-confidence findings while preserving previous file. Review findings require human decision; they are not auto-blocked. No automatic edits.
- Guideline 3.1 draft: retained prior DSL and fenced examples except updated CLI filename, structured 58 headings, separate publication-policy.md covering C01–C13. Both files required as generation inputs. Bounded review/revision procedure documented, not an implemented autonomous content generation system.
- Separate E-1231 editorial fixture: only four lines changed (one internal reference and three English template suffixes); original fixture untouched. No engineering claims validated or changed.

## Evidence
- Original E-1231: one blocking reference at line 199, three review findings at 197, 201, 212; exit 2. Corrected source and DOCX: zero recognized findings; all 58 OMML structures pass strict math gate; 7 native tables, 1 graphviz_png image (10 nodes, 10 edges, 2 labels). Current graph implementation is previous PR #14 Graphviz backend, not general SVG experiment.
- 9 new content tests passed in 3.045s. Combined regression run: 23 completed successfully before execution timeout; remaining real graph/math test passed independently in 7.194s. 24 total successful across invocations. Linux, no Word COM. No new dependency installation.
- Actual source/output content in reports/*.content-qa.json. No final Word visual acceptance.

## Remaining and caveats
Heuristic screening does not guarantee zero leakage or correctness. Only selected Persian/English phrasing and bracketed placeholders are recognized. Technical documentation context downgrades production-reference matches to review, but deliberately quoted code examples can still be falsely blocked by the DOCX text scan; source-to-output example provenance needs follow-up. Images, hidden revisions/comments and all other OOXML parts are not fully checked. The gate is opt-in. Warnings are not release approval. Numeric/units checks across prose, internal calculation consistency, source citations, style/meaning verification and actual Word QA remain incomplete. C08/C09/C10/C12 currently documented procedures, not automated checks. Keep previous math and graph PRs open; next P1 tasks Persian dynamic page numbers, adaptive tables, pagination, branding/BiDi remain in roadmap.
