# Architecture & Module Evaluation (`vietnamese-docs-style` v0.5.0)

## 1. System Architecture

```mermaid
flowchart TD
    User["User / AI Agent (Antigravity, Codex, Claude)"] --> Skill["SKILL.md & AGENTS.md + references/"]
    Skill --> CLI["scripts/cli.py (vndocs)"]

    subgraph Security["Security & Validation Layer"]
        SecS["scripts/security.py"]
        SecE["eval_harness/security.py"]
    end

    CLI --> Create["create_docx.py / generate_docx.py"]
    CLI --> Format["format_docx.py"]
    CLI --> Layout["map_docx.py / layout_edit.py / auto_paginate.py"]
    CLI --> QA["visual_qa.py"]

    Create --> Engine["Document Design Engine (build_docx.py)"]
    Format --> Engine
    Engine --> Profiles["design_profiles.py + document_rules.py + assets/styles/"]
    Engine --> Math["math_omml.py (KaTeX/LaTeX -> Word OMML)"]
    Engine --> Charts["visual_charts.py (PyMuPDF Vector Charts & Diagrams)"]
    Engine --> Order["ooxml_order.py (ECMA-376 Ordering)"]

    QA --> Validate["validate_docx.py + inspect_docx.py"]
    QA --> Render["render_docx.py (LibreOffice / Windows Word COM)"]
    Render --> PDF["PDF + Page PNGs"]
    PDF --> QA
```

---

## 2. Module Evaluation Table

| Module | Status | Assessment & Role |
| --- | --- | --- |
| `scripts/build_docx.py` | **Upgraded** | Centralized 11 Word Styles (`Normal`, `Title`, `Subtitle`, `Heading 1/2/3`, `Caption`, `Quote`, `Table Text`, `Bibliography`, `Equation`), multi-level heading numbering, real `TOC`/LOT/LOF fields, `SEQ` captions, figures, callouts, KPI cards, columns, IEEE/APA bibliography, and running headers/footers. |
| `scripts/design_profiles.py` | **Added** | Separates Profile A (`academic`), Profile B (`administrative` / NĐ 30), Profile C (`professional` / Modern Editorial with palettes `consulting-navy`, `emerald-exec`, `slate-minimal`), plus `party`, `office`, `proposal`, `minutes-*`, `custom`. |
| `scripts/visual_charts.py` | **Added** | Pure-PyMuPDF vector bar chart, line chart, and layered architecture diagram renderer with system Vietnamese TrueType font detection. |
| `scripts/format_docx.py` | **Added** | Reformats pre-existing `.docx` files into any Design Profile with pre/post content-preservation verification (text, tables, images, OMML math) and `_xmlsignatures/` refusal. |
| `scripts/create_docx.py` | **Added** | Clean `vndocs create` alias entrypoint to `generate_docx`. |
| `scripts/visual_qa.py` | **Added** | End-to-end `vndocs qa` pipeline checking 11 defect classes across OOXML, PDF geometry, and PNG pixel stats, with honest `not_checked` fallback when no renderer is available. |
| `scripts/render_docx.py` | **Upgraded** | Added `renderer='auto'` (LibreOffice → Windows Word COM fallback) and in-memory Word COM `Fields.Update()` / `TablesOfContents.Update()` before PDF export. |
| `scripts/generate_docx.py` | **Upgraded** | Extended declarative JSON builder with `professional` profile, cover page, TOC/LOT/LOF, callouts, KPI grids, columns, figures, charts, diagrams, and bibliography. |
| `scripts/document_rules.py` | **Upgraded** | Registered `'professional'` profile while preserving all 8 existing profiles' rules and defaults. |
| `scripts/inspect_docx.py` | **Upgraded** | Integrated `untrusted_instruction_warnings` via `scripts/security.py`. |
| `scripts/ooxml_order.py` | **Hardened** | Enforced `etree.XMLParser(resolve_entities=False, no_network=True)`. |
| `scripts/security.py` | **Added** | Workspace path validation, symlink guards, and prompt-injection pattern scanning for `scripts/`. |
| `scripts/package_skill.py` | **Upgraded** | Includes `assets/styles/*.json` in distributable `vietnamese-docx.zip`. |
| `scripts/math_omml.py`, `layout_edit.py`, `map_docx.py`, `diff_layout.py`, `auto_paginate.py`, `fill_template.py`, `edit_docx.py`, `validate_docx.py`, `docx_package.py` | **Kept** | Well-tested, high-precision OOXML modules (`xml_ntpr = 1.0`) preserved intact without regression. |
| `eval_harness/security.py` | **Added** | Stdlib-only path traversal, symlink, safe `rmtree`, manifest, sandbox mode, and prompt-injection guards. |
| `eval_harness/runner.py`, `curator.py`, `grader.py` | **Hardened** | Removed `danger-full-access`, enforced `workspace_root` & `corpus_dir` containment, locked subprocess `cwd` and env. |
