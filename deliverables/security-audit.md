# Security Audit & Remediation Report (`vietnamese-docs-style`)

**Branch:** `feature/improve-vietnamese-docx`  
**Scope:** `eval_harness/runner.py`, `eval_harness/curator.py`, `eval_harness/grader.py`, `scripts/`, `README.md`, `SKILL.md`, `AGENTS.md`, `llms.txt`, `references/`

---

## 1. Summary of Findings & Root-Cause Fixes

| Alert / Category | Location | Root Cause | Remediation Implemented | Verification |
| --- | --- | --- | --- | --- |
| **Socket: Path Traversal (Corpus / Attachments)** | `eval_harness/runner.py`, `curator.py`, `grader.py` | Direct `cdir / case["source_docx_relpath"]` and `cdir / att["relpath"]` joins allowed `../`, absolute paths, drive prefixes, and symlinks to read files outside `corpus_dir`. | Added `eval_harness/security.py` (`validate_safe_relpath`, `resolve_within_root`, `ensure_no_symlink_in_path`). All manifest `case_id`, `source_docx_relpath`, and `attachments` paths are validated and resolved strictly within `corpus_dir`. | `tests/test_security.py::test_path_traversal_blocked_in_prepare_and_evaluate` |
| **Socket: Arbitrary File Deletion** | `eval_harness/runner.py` (`prepare_arm_workspace`) | `shutil.rmtree(wdir)` ran on unvalidated `work_dir` without checking `workspace_root`, symlinks, or root/home directories. | Implemented `safe_rmtree(target, allowed_root)` rejecting symlinks, `allowed_root` itself, filesystem root, and home/ancestor directories before `shutil.rmtree`. CLI passes `workspace_root=out_root`. | `tests/test_security.py::test_safe_rmtree_protects_outside_and_root_directories` |
| **Socket: `danger-full-access` Sandbox Mode** | `eval_harness/runner.py` (`main`, `run_codex_case`) | CLI `--sandbox` choices included `"danger-full-access"` and `run_codex_case()` did not validate the `sandbox` parameter. | Removed `"danger-full-access"` from CLI choices (`ALLOWED_SANDBOX_MODES = ("read-only", "workspace-write")`), enforced `validate_sandbox_mode(sandbox)` inside `run_codex_case()`, locked `cwd=wdir`, and minimized subprocess env via `minimal_subprocess_env()`. | `tests/test_security.py::test_danger_full_access_rejected_everywhere` |
| **Socket: Unvalidated Manifests** | `eval_harness/runner.py` (`_load_manifest_cases`) | JSON manifests were loaded without validating structure, `case_id` character set, or relative paths. | Added `validate_manifest_case()` enforcing `SAFE_ID_RE` on `case_id` and `validate_safe_relpath()` on `source_docx_relpath` and `attachments`. | `tests/test_security.py::test_malicious_manifest_rejected` |
| **Snyk W011: Third-Party Content Exposure / Indirect Prompt Injection** | `SKILL.md`, `AGENTS.md`, `references/template-*.md`, `scripts/inspect_docx.py`, `eval_harness/security.py` | External templates, PDFs, and web documents lacked explicit untrusted-data boundaries and automated detection of embedded instruction overrides. | Added explicit **Untrusted Data & Security Boundary** rules in `SKILL.md`, `AGENTS.md`, and `references/`. Added `detect_prompt_injection_patterns()` + `wrap_untrusted_data()` in `eval_harness/security.py` and `scripts/security.py`, integrated into `scripts/inspect_docx.py` (`untrusted_instruction_warnings`). | `tests/test_security.py::test_prompt_injection_detection_and_untrusted_boundary` |
| **Snyk W012: Unverifiable External Dependency (`llms.txt`)** | `README.md` (VI & EN), `llms.txt` | `README.md` instructed users/agents to paste `https://raw.githubusercontent.com/.../llms.txt` into prompts to fetch and follow remote instructions. | Removed remote `llms.txt` fetch instructions from `README.md`; replaced with local-only repository usage and SHA-256 verified release ZIP guidance. Marked `llms.txt` as a local-only index. | Manual inspection + `README.md` & `llms.txt` diff |
| **XML Entity / Network Hardening** | `scripts/ooxml_order.py` | `etree.fromstring(raw)` used default parser without `resolve_entities=False, no_network=True`. | Updated `ooxml_order.py` to pass `etree.XMLParser(resolve_entities=False, no_network=True)`. | `ruff check` + `pytest` |

---

## 2. Architecture & Isolation Invariants

- **`eval_harness/security.py`** is strictly stdlib-only (`re`, `os`, `shutil`, `pathlib`, `typing`), preserving the AST isolation invariant tested by `tests/test_eval_harness.py::test_eval_harness_has_zero_scripts_or_evals_imports`.
- **`scripts/security.py`** provides workspace path validation, symlink guards, safe output path checks, and untrusted text scanning for the `vndocs` CLI.
- **Digitally Signed DOCX Protection:** Both `format_docx.py`, `layout_edit.py`, and `docx_package.py` refuse to modify `_xmlsignatures/` packages.

---

## 3. Residual Risks & Operational Notes

- **Windows Symlink Privilege:** On Windows hosts without Developer Mode / `SeCreateSymbolicLinkPrivilege`, creating OS symlinks in tests requires elevated privileges; `tests/test_security.py` tests real OS symlinks when permitted and falls back to `Path.is_symlink` mocking so symlink guard logic is always verified in CI.
- **Cloud LLM Execution:** When `eval_harness/runner.py` invokes `codex exec` or an AI agent runs in a cloud environment, `OPENAI_API_KEY` and `CODEX_HOME/auth.json` are passed only to the isolated `codex` subprocess; users should still avoid submitting confidential documents to external LLM providers without authorization.
