"""Build editable Word reports from a local, evidence-backed JSON draft. Python 3.10+.

Thin CLI entrypoint and backward-compatible re-export for ``cdp.builder``.
"""
from __future__ import annotations

import argparse
import json
import tempfile
from io import BytesIO
from pathlib import Path

from _version import VERSION  # noqa: F401
from cdp.builder import (
    DEFAULT_MARGINS,
    LONG_TABLE_THRESHOLD,
    Report,
    VALID_PROFILES,
    border,
    field,
    fmt,
    font,
    grid,
    outline,
    safe_pic,
    tag,
    text,
)

__all__ = [
    'DEFAULT_MARGINS',
    'LONG_TABLE_THRESHOLD',
    'Report',
    'VALID_PROFILES',
    'border',
    'field',
    'fmt',
    'font',
    'grid',
    'main',
    'outline',
    'safe_pic',
    'tag',
    'text',
]


def main(argv: list[str] | None = None) -> int:
    ap = argparse.ArgumentParser()
    ap.add_argument('draft', type=Path)
    ap.add_argument('output', type=Path)
    ap.add_argument('--draft-only', action='store_true', help='Allow uncached fields for a draft only')
    a = ap.parse_args(argv)
    if a.output.suffix.lower() != '.docx':
        ap.error('Expected .docx')
    draft = json.loads(a.draft.read_text('utf-8-sig'))
    if a.output.exists():
        ap.error('Output exists')
    if a.draft_only:
        draft.pop('pages', None)
        draft.pop('body_pages', None)
        buf = BytesIO()
        doc = Report(draft, a.draft.resolve().parent).build()
        if draft.get('stage') == 'complete':
            print('待分页复核稿（Tier 2 无 LibreOffice）：目录页码与分页缓存尚未自动回填，请在 Word / WPS 中更新整个目录并复核。')
            doc.core_properties.content_status = 'DraftNoPagination'
        else:
            print('草稿：stage 未完成，须补证并审阅后再定稿。')
            doc.core_properties.content_status = 'Draft'
        doc.save(buf)
        with a.output.open('xb') as fp:
            fp.write(buf.getvalue())
    else:
        from preview import preview
        with tempfile.TemporaryDirectory() as tmp:
            check_dir = Path(tmp) / 'check'
            stats = preview(a.draft, check_dir, images=False)
            if stats['errors']:
                raise SystemExit('未生成正式文件。请修正上述问题，或使用 preview.py 获取待修稿及检查记录。')
            with a.output.open('xb') as fp:
                fp.write((check_dir / 'report.docx').read_bytes())
    return 0


if __name__ == '__main__':
    raise SystemExit(main())
