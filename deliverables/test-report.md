# Test & Visual QA Report (`vietnamese-docs-style` v0.5.0)

**Date:** 2026-12-06  
**Environment:** Windows, Python 3.12.16 (`.venv`), Microsoft Word COM (`word-win`) available; LibreOffice (`soffice`) not installed.

---

## 1. Automated Checks Summary

| Check Command | Result | Notes |
| --- | --- | --- |
| `.venv\Scripts\python.exe -m ruff check scripts tests evals eval_harness` | **PASS** (0 errors) | Static lint across all Python modules and tests |
| `.venv\Scripts\python.exe -m compileall -q scripts tests evals eval_harness` | **PASS** (exit 0) | Bytecode compilation clean |
| `.venv\Scripts\python.exe -m pytest -q` | **124 passed, 10 skipped** (46.37s) | 10 skipped tests require `soffice` (LibreOffice) binary |
| `.venv\Scripts\python.exe evals/run_validation_benchmark.py` | **PASS** (`0/8` baseline vs `8/8` skill) | All 8 skill-guided profiles pass |
| `.venv\Scripts\python.exe scripts/cli.py package --output artifacts/vietnamese-docx.zip` | **PASS** (80 files, CRC ok) | Includes `assets/styles/*.json` |

---

## 2. New Test Suites Added

- **`tests/test_security.py` (6 tests, all passed):**
  - `test_path_traversal_blocked_in_prepare_and_evaluate`
  - `test_symlink_escape_blocked` (uses `os.symlink` when OS privilege permits, with `Path.is_symlink` mock fallback)
  - `test_malicious_manifest_rejected`
  - `test_safe_rmtree_protects_outside_and_root_directories`
  - `test_danger_full_access_rejected_everywhere`
  - `test_prompt_injection_detection_and_untrusted_boundary`
- **`tests/test_design_engine.py` (3 tests, all passed):**
  - `test_three_design_profiles_and_eleven_centralized_styles`
  - `test_toc_captions_heading_numbering_bibliography_and_charts`
  - `test_format_docx_preserves_content_and_refuses_signed`
- **`tests/test_visual_qa.py` (4 tests, all passed):**
  - `test_visual_qa_honest_not_checked_when_renderer_unavailable`
  - `test_visual_qa_detects_static_math_font_and_detached_caption`
  - `test_visual_qa_pdf_analysis_detects_blank_overflow_and_stale_toc`
  - `test_visual_qa_markdown_render`

---

## 3. Sample Reports Visual QA (`vndocs qa --renderer word-win`)

All 7 sample documents in `deliverables/sample-reports/` were generated, rendered to PDF and per-page PNGs via Windows Word COM + PyMuPDF, and inspected visually.

| # | Sample File | Profile | Pages | QA Status | Errors | Warnings |
| :-: | --- | --- | :-: | --- | :-: | :-: |
| 1 | `01-bao-cao-hoc-thuat.docx` | `academic` | 4 | `pass` | 0 | 0 |
| 2 | `02-bao-cao-ky-thuat-cntt.docx` | `professional` (`consulting-navy`) | 2 | `pass` | 0 | 0 |
| 3 | `03-bao-cao-nhieu-bang.docx` | `professional` (`emerald-exec`) | 3 | `pass` | 0 | 0 |
| 4 | `04-bao-cao-cong-thuc-toan-hoc.docx` | `academic` | 1 | `pass` | 0 | 0 |
| 5 | `05-bao-cao-hinh-anh-so-do.docx` | `professional` (`slate-minimal`) | 1 | `pass` | 0 | 0 |
| 6 | `06-tai-lieu-dinh-dang-lai.docx` | `academic` (`vndocs format`) | 1 | `pass` | 0 | 0 |
| 7 | `07-van-ban-hanh-chinh-nd30.docx` | `administrative` (NĐ 30/2020) | 3 | `pass` | 0 | 0 |
