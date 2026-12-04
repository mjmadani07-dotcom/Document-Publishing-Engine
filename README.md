# Document Publishing Engine (DPE)

A general-purpose, offline-first Markdown-to-Word publishing engine for Persian and English professional documents. The project separates semantic source content, generation guidelines, document profiles and rendering. Windows, Spyder and CLI compatibility are required.

**Status:** planning and baseline stabilization; not a production release. The reference converter is v12.2.3 and the generation guideline is v3.0. Target stable release: v12.3.0.

## Development priorities
1. P0 — scientific and mathematical fidelity.
2. P0 — correct process graph rendering, including branches and merges.
3. P0 — no generation-instruction leakage into final documents.
4. P1 — dynamic Persian page numbers, tables, pagination, branding and bidirectional typography.
5. P2 — profiles, templates, metadata and modular architecture.

See [ROADMAP.md](ROADMAP.md), [AGENTS.md](AGENTS.md), [CHANGELOG.md](CHANGELOG.md) and [quality gates](docs/quality-gates.md). Track work through [Issues](../../issues). The repository is public; use only synthetic or cleared examples. Never commit customer documents, proprietary engineering data, personal paths, credentials, or fonts without authorization.

The project is independent from DocForge; integration may be considered later. A public repository does not by itself grant an open-source license; licensing remains to be decided by the owner.
