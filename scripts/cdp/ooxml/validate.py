"""OOXML archive & relationship integrity validator backed by ``DocxContext``."""
from __future__ import annotations

from pathlib import Path

from cdp.context import DocxContext, ensure_context


def validate_ooxml(src_or_bytes: Path | str | bytes | bytearray | DocxContext, *, ctx: DocxContext | None = None) -> list[str]:
    """Lightweight structural OOXML validation (XML well-formedness, rels targets, bookmarks, comments, redlines)."""
    context = ensure_context(src_or_bytes, ctx)
    scan = context.archive_scan
    issues = list(scan['ooxml_issues'])
    if scan['oversized']:
        return issues
    try:
        _ = context.document
    except Exception as exc:
        issues.append(f'python-docx 无法打开文档: {exc}')
    return sorted(set(issues))


__all__ = ['validate_ooxml']
