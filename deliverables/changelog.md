# Changelog

## [0.5.0] - 2026-12-06

### Security
- Added `eval_harness/security.py` (stdlib-only) and `scripts/security.py` for path traversal, symlink, manifest, safe deletion (`safe_rmtree`), sandbox mode, and prompt-injection guards.
- Hardened `eval_harness/runner.py`, `eval_harness/curator.py`, and `eval_harness/grader.py` to enforce `corpus_dir` and `workspace_root` containment and removed `danger-full-access`.
- Enforced `resolve_entities=False, no_network=True` in `scripts/ooxml_order.py`.
- Integrated `untrusted_instruction_warnings` into `scripts/inspect_docx.py`.
- Remediated Snyk W011 and W012 across `README.md`, `llms.txt`, `SKILL.md`, `AGENTS.md`, `references/template-sources.md`, and `references/template-selection.md`.

### Added
- **Design Profiles (`scripts/design_profiles.py`, `assets/styles/*.json`):** Added Profile C (`professional` — Modern Editorial / Consulting Report with `consulting-navy`, `emerald-exec`, and `slate-minimal` palettes) alongside Profile A (`academic`) and Profile B (`administrative`).
- **Centralized Document Design Engine (`scripts/build_docx.py`):** Added 11 centralized Word Styles (`Normal`, `Title`, `Subtitle`, `Heading 1/2/3`, `Caption`, `Quote`, `Table Text`, `Bibliography`, `Equation`), multi-level heading numbering, real Word `TOC`/LOT/LOF fields, `SEQ` captions, aspect-preserving figures, callout boxes, KPI grids, multi-column blocks, IEEE/APA bibliography, and running headers/footers.
- **Vector Charts & Diagrams (`scripts/visual_charts.py`):** Pure-PyMuPDF Vietnamese-Unicode bar charts, line charts, and layered architecture diagrams.
- **Reformatter (`scripts/format_docx.py`, `vndocs format`):** Reformats existing `.docx` files into Design Profiles with 100% content-preservation verification.
- **Visual QA (`scripts/visual_qa.py`, `vndocs qa`):** Automated 11-defect-category layout QA over rendered PDF/PNG pages with `renderer='auto'` (LibreOffice or Windows Word COM).
- **Antigravity Documentation:** Added `references/professional-report.md`, `references/typography.md`, `references/tables.md`, `references/visual-qa.md`, and `deliverables/`.

### Changed
- Upgraded `scripts/generate_docx.py` and `assets/schemas/document-input.schema.json` to support `professional` profile, cover pages, TOC/LOT/LOF, callouts, KPI grids, columns, figures, charts, diagrams, and bibliographies.
- Upgraded `scripts/render_docx.py` with `renderer='auto'` and in-memory Word COM field/TOC updates before PDF export.
- Updated `scripts/package_skill.py` to include `assets/styles/*.json`.
