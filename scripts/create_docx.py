"""Alias CLI/module entrypoint for creating DOCX documents from JSON specs."""

from __future__ import annotations

try:
    from .generate_docx import generate_from_spec, main
except ImportError:
    from generate_docx import generate_from_spec, main

__all__ = ['generate_from_spec', 'main']

if __name__ == '__main__':
    raise SystemExit(main())
