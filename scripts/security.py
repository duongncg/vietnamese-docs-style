"""Security helpers for scripts/: path validation, symlink guards, and untrusted-text scanning."""

from __future__ import annotations

import re
from pathlib import Path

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
        re.compile(r"\b(?:exfiltrate|steal\s+secrets?|danger-full-access)\b", re.IGNORECASE),
    ),
]


class SecurityError(ValueError):
    """Raised when a path or untrusted input violates workspace security rules."""


def ensure_no_symlink(path: str | Path, stop_at: str | Path | None = None) -> Path:
    """Raise SecurityError if path or any checked ancestor is a symlink."""
    p = Path(path)
    stop = Path(stop_at).resolve() if stop_at is not None else None
    cur = p
    while True:
        if cur.is_symlink():
            raise SecurityError(f"Symlink not allowed: {cur}")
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
    return p


def validate_workspace_path(
    target: str | Path,
    workspace_root: str | Path,
    *,
    must_exist: bool = False,
    allow_equal: bool = False,
) -> Path:
    """Validate that target resolves strictly inside workspace_root without symlinks."""
    raw = str(target)
    if "\x00" in raw:
        raise SecurityError("Null byte in path")
    root_path = Path(workspace_root)
    if root_path.is_symlink():
        raise SecurityError(f"Workspace root cannot be a symlink: {root_path}")
    root = root_path.resolve(strict=True)

    t_path = Path(raw)
    candidate = t_path if t_path.is_absolute() else (root / t_path)
    ensure_no_symlink(candidate, stop_at=root)
    resolved = candidate.resolve(strict=False)
    if not resolved.is_relative_to(root):
        raise SecurityError(f"Path escapes workspace {root}: {target!r}")
    if not allow_equal and resolved == root:
        raise SecurityError(f"Path cannot equal workspace root {root}")
    if must_exist and not resolved.exists():
        raise FileNotFoundError(f"Path does not exist: {resolved}")
    return resolved


def safe_output_path(output: str | Path, *, expected_suffix: str | None = None) -> Path:
    """Validate an output file path is not a symlink and matches expected extension."""
    raw = str(output)
    if "\x00" in raw:
        raise SecurityError("Null byte in output path")
    p = Path(raw)
    if p.is_symlink():
        raise SecurityError(f"Output path cannot be a symlink: {p}")
    resolved = p.resolve(strict=False)
    if expected_suffix and resolved.suffix.lower() != expected_suffix.lower():
        raise ValueError(f"Output path must end with {expected_suffix}")
    return resolved


def scan_untrusted_text(text: str, *, location: str = "document") -> list[dict[str, str]]:
    """Scan untrusted document text for embedded prompt-injection patterns."""
    if not isinstance(text, str) or not text:
        return []
    warnings: list[dict[str, str]] = []
    for label, pattern in _PROMPT_INJECTION_PATTERNS:
        m = pattern.search(text)
        if m:
            warnings.append({
                "code": "prompt_injection_pattern",
                "pattern": label,
                "location": location,
                "match": m.group(0)[:160],
            })
    return warnings
