"""Independent read-only manuscript check for any .docx or .md/.txt paper.

Thin CLI entrypoint and backward-compatible re-export for ``cdp.audit.manuscript``.
"""
from __future__ import annotations

import argparse
import json
from pathlib import Path

from cdp.audit.manuscript import (  # noqa: F401
    AI_TRANSITIONS,
    BOLD_LEAD_LIST_RE,
    EN_STOPWORDS,
    MAX_ARCHIVE_BYTES,
    MD_LEAK_RE,
    META_LEAK_RE,
    PLACEHOLDER_RE,
    PROSE_RULES,
    REF_HEAD_RE,
    STAT_CONTEXT_RE,
    STRUCTURAL_EN_HEADS,
    VARIANT_PAIRS,
    _is_toc_style,
    _load_doc,
    _load_lint_config,
    _match_caption,
    _strip_urls_and_code,
    check_manuscript,
)


def main(argv: list[str] | None = None) -> int:
    ap = argparse.ArgumentParser()
    ap.add_argument('file', type=Path)
    ap.add_argument('--terms', type=Path, help='Optional JSON {"locked":[...],"forbidden":[...]}')
    ap.add_argument('--summary', action='store_true', help='Show compact counts and top issues only')
    a = ap.parse_args(argv)
    terms_data = json.loads(a.terms.read_text('utf-8-sig')) if a.terms else None
    res = check_manuscript(a.file, terms_data)
    if a.summary:
        for k in ('prose_flags', 'typography_issues', 'consistency_flags', 'exhibit_issues', 'hygiene_issues'):
            res[k] = res[k][:5]
    print(json.dumps(res, ensure_ascii=False, indent=None if a.summary else 2))
    return 0


if __name__ == '__main__':
    raise SystemExit(main())
