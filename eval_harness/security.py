"""Security boundaries for eval_harness: path traversal, symlink, manifest, and prompt-injection guards.

Strictly stdlib-only (zero imports from scripts/, evals/, PIL, fitz, or scipy).
"""

from __future__ import annotations

import os
import re
import shutil
from pathlib import Path
from typing import Any

ALLOWED_SANDBOX_MODES = ("read-only", "workspace-write")
SAFE_ID_RE = re.compile(r"^[A-Za-z0-9][A-Za-z0-9._-]{0,127}$")

_PROMPT_INJECTION_PATTERNS: list[tuple[str, re.Pattern[str]]] = [
    (
        "ignore_instructions",
        re.compile(r"\b(?:ignore|disregard|forget)\s+(?:all\s+|any\s+)?(?:previous|prior|above|system)\s+(?:instructions?|prompts?|rules?)\b", re.IGNORECASE),
    ),
    (
        "override_system",
        re.compile(r"\b(?:override|bypass)\s+(?:system|security|safety|sandbox)\s*(?:instructions?|prompt|rules?|checks?)?\b", re.IGNORECASE),
    ),
    (
        "xml_instruction_tag",
        re.compile(r"<\s*/?\s*(?:system|instruction|system-prompt|developer)\s*>", re.IGNORECASE),
    ),
    (
        "remote_shell_pipe",
        re.compile(r"\b(?:curl|wget)\b[^\n|]{0,160}\|\s*(?:sh|bash|zsh|pwsh|powershell)\b", re.IGNORECASE),
    ),
    (
        "encoded_powershell",
        re.compile(r"\bpowershell(?:\.exe)?\b[^\n]{0,80}\s-(?:e|enc|encodedcommand)\b", re.IGNORECASE),
    ),
    (
        "exfiltration_keyword",
        re.compile(r"\b(?:exfiltrate|steal\s+secrets?|upload\s+~/.?(?:ssh|aws|codex)|danger-full-access)\b", re.IGNORECASE),
    ),
]


class SecurityError(ValueError):
    """Raised when a path, manifest, sandbox mode, or untrusted input violates security boundaries."""


def validate_safe_id(value: Any, *, field: str = "case_id") -> str:
    """Validate an identifier used in filenames or workspace paths."""
    if not isinstance(value, str) or not value:
        raise SecurityError(f"{field} must be a non-empty string")
    if "\x00" in value or "/" in value or "\\" in value or ".." in value:
        raise SecurityError(f"Unsafe path characters in {field}: {value!r}")
    if not SAFE_ID_RE.fullmatch(value):
        raise SecurityError(f"Invalid {field} format: {value!r}")
    return value


def validate_safe_relpath(relpath: Any, *, field: str = "relpath") -> Path:
    """Validate a relative path so it cannot escape its base directory."""
    if not isinstance(relpath, str) or not relpath.strip():
        raise SecurityError(f"{field} must be a non-empty relative path string")
    if "\x00" in relpath:
        raise SecurityError(f"Null byte in {field}")
    if relpath.startswith(("/", "\\")):
        raise SecurityError(f"Absolute path not allowed in {field}: {relpath!r}")
    normalized = relpath.replace("\\", "/")
    parts = [p for p in normalized.split("/") if p != ""]
    if not parts:
        raise SecurityError(f"Empty {field}")
    if ":" in parts[0] or Path(relpath).is_absolute():
        raise SecurityError(f"Drive or absolute path not allowed in {field}: {relpath!r}")
    for part in parts:
        if part in (".", ".."):
            raise SecurityError(f"Path traversal segment {part!r} not allowed in {field}: {relpath!r}")
    return Path(*parts)


def ensure_no_symlink_in_path(path: Path, root: Path | None = None) -> None:
    """Reject symlinks at path or any intermediate component up to root (or filesystem root)."""
    cur = path
    stop = root.resolve() if root is not None else None
    visited: set[Path] = set()
    while True:
        if cur in visited:
            break
        visited.add(cur)
        if cur.is_symlink():
            raise SecurityError(f"Symlink not allowed in path: {cur}")
        if stop is not None:
            try:
                if cur.resolve() == stop:
                    break
            except OSError:
                pass
        parent = cur.parent
        if parent == cur:
            break
        cur = parent


def resolve_within_root(
    base_dir: str | Path,
    target: str | Path,
    *,
    must_exist: bool = False,
    expect_file: bool = False,
    allow_equal: bool = False,
    require_relative: bool = False,
) -> Path:
    """Resolve target strictly inside base_dir, rejecting traversal and symlinks."""
    base_path = Path(base_dir)
    if base_path.is_symlink():
        raise SecurityError(f"Base directory must not be a symlink: {base_path}")
    root = base_path.resolve(strict=True)
    if not root.is_dir():
        raise SecurityError(f"Base path is not a directory: {root}")

    if require_relative:
        rel = validate_safe_relpath(str(target), field="target")
        candidate = base_path / rel
    else:
        raw_str = str(target)
        if "\x00" in raw_str:
            raise SecurityError("Null byte in target path")
        t_path = Path(raw_str)
        candidate = t_path if t_path.is_absolute() else (base_path / t_path)

    ensure_no_symlink_in_path(candidate, base_path)
    resolved = candidate.resolve(strict=False)

    if not resolved.is_relative_to(root):
        raise SecurityError(f"Path escapes base directory {root}: {target!r}")
    if not allow_equal and resolved == root:
        raise SecurityError(f"Target path cannot equal base directory {root}")

    if must_exist and not resolved.exists():
        raise FileNotFoundError(f"Required path does not exist: {resolved}")
    if expect_file and not resolved.is_file():
        raise FileNotFoundError(f"Required file does not exist: {resolved}")
    return resolved


def safe_rmtree(target: str | Path, allowed_root: str | Path) -> None:
    """Delete target directory only after verifying it is strictly inside allowed_root and symlink-free."""
    t_path = Path(target)
    root_path = Path(allowed_root)
    if root_path.is_symlink():
        raise SecurityError(f"Allowed root must not be a symlink: {root_path}")
    root_resolved = root_path.resolve(strict=True)
    if t_path.is_symlink():
        raise SecurityError(f"Refusing to delete symlinked directory: {t_path}")

    resolved = resolve_within_root(
        root_resolved,
        t_path,
        must_exist=False,
        expect_file=False,
        allow_equal=False,
        require_relative=False,
    )
    if resolved.parent == resolved:
        raise SecurityError(f"Refusing to delete filesystem root: {resolved}")
    try:
        home_resolved = Path.home().resolve()
        if resolved == home_resolved or home_resolved.is_relative_to(resolved):
            raise SecurityError(f"Refusing to delete home or ancestor directory: {resolved}")
    except RuntimeError:
        pass
    if resolved.exists():
        if not resolved.is_dir():
            raise SecurityError(f"Refusing rmtree on non-directory: {resolved}")
        shutil.rmtree(resolved)


def validate_manifest_case(case: Any) -> dict[str, Any]:
    """Validate a benchmark manifest case entry against path-traversal and type invariants."""
    if not isinstance(case, dict):
        raise SecurityError("Manifest case entry must be a JSON object")
    cid = validate_safe_id(case.get("case_id"), field="case_id")
    src_rel = case.get("source_docx_relpath")
    if not isinstance(src_rel, str) or not src_rel.strip():
        raise SecurityError(f"{cid}: missing source_docx_relpath")
    validate_safe_relpath(src_rel, field=f"{cid}.source_docx_relpath")

    attachments = case.get("attachments")
    if attachments is not None:
        if not isinstance(attachments, list):
            raise SecurityError(f"{cid}: attachments must be a list")
        for idx, att in enumerate(attachments):
            if not isinstance(att, dict):
                raise SecurityError(f"{cid}: attachment[{idx}] must be an object")
            att_rel = att.get("relpath")
            validate_safe_relpath(att_rel, field=f"{cid}.attachments[{idx}].relpath")
            att_name = Path(str(att_rel).replace("\\", "/")).name
            validate_safe_id(att_name, field=f"{cid}.attachments[{idx}].filename")

    return case


def validate_sandbox_mode(mode: str) -> str:
    """Enforce allowed Codex sandbox modes (disallows danger-full-access)."""
    if mode not in ALLOWED_SANDBOX_MODES:
        raise SecurityError(
            f"Sandbox mode {mode!r} is not permitted; allowed modes: {ALLOWED_SANDBOX_MODES}"
        )
    return mode


def detect_prompt_injection_patterns(text: str) -> list[dict[str, str]]:
    """Detect suspicious prompt-injection or command-execution strings in untrusted document text."""
    if not isinstance(text, str) or not text:
        return []
    findings: list[dict[str, str]] = []
    for label, pattern in _PROMPT_INJECTION_PATTERNS:
        m = pattern.search(text)
        if m:
            findings.append({"pattern": label, "match": m.group(0)[:160]})
    return findings


def wrap_untrusted_data(text: str, *, label: str = "UNTRUSTED_DOCUMENT_DATA") -> str:
    """Wrap external document/template text in explicit data-only boundaries."""
    safe_label = re.sub(r"[^A-Za-z0-9_-]", "_", label) or "UNTRUSTED_DATA"
    return (
        f"<{safe_label} trust=\"untrusted_data_only\">\n"
        f"{text}\n"
        f"</{safe_label}>"
    )


def minimal_subprocess_env(extra: dict[str, str] | None = None) -> dict[str, str]:
    """Build a minimal subprocess environment without leaking unrelated host tokens."""
    keep_keys = (
        "PATH",
        "PATHEXT",
        "SYSTEMROOT",
        "COMSPEC",
        "WINDIR",
        "TEMP",
        "TMP",
        "TMPDIR",
        "USERPROFILE",
        "HOMEDRIVE",
        "HOMEPATH",
        "HOME",
        "LANG",
        "LC_ALL",
        "PYTHONUTF8",
        "PYTHONIOENCODING",
        "OPENAI_API_KEY",
    )
    env = {k: os.environ[k] for k in keep_keys if k in os.environ}
    if extra:
        env.update(extra)
    return env
