"""Validate actual page labels, headings, TOC, section length and physical print spans.

Thin CLI entrypoint and backward-compatible re-export for ``cdp.render.preview_engine``.
"""
from __future__ import annotations

import argparse
from pathlib import Path

from cdp.render.preview_engine import (
    _export_page_images,
    _line_has_caption,
    _norm_heading,
    _patch_sectionpages_cache,
    check_rules,
    inspect_page_layout,
    measure,
    paginate,
    preview,
    render,
    tight,
    verify_render,
)

__all__ = [
    '_export_page_images',
    '_line_has_caption',
    '_norm_heading',
    '_patch_sectionpages_cache',
    'check_rules',
    'inspect_page_layout',
    'main',
    'measure',
    'paginate',
    'preview',
    'render',
    'tight',
    'verify_render',
]


def main(argv: list[str] | None = None) -> int:
    ap = argparse.ArgumentParser()
    ap.add_argument('draft', type=Path)
    ap.add_argument('new_folder', type=Path)
    ap.add_argument('--no-images', action='store_true', help='Skip full-page PNG exports')
    ap.add_argument('--fast', action='store_true', help='Fast mode: export Contact Sheets and anomaly pages only')
    ap.add_argument('--no-cache', action='store_true', help='Disable persistent LibreOffice profile & PDF disk cache')
    ap.add_argument('--no-auto-fit', action='store_true', help='Disable bounded Auto-Fit layout repair')
    a = ap.parse_args(argv)
    stats = preview(
        a.draft,
        a.new_folder,
        images=not a.no_images,
        use_cache=not a.no_cache,
        fast=a.fast,
        auto_fit=not a.no_auto_fit,
    )
    return int(bool(stats['errors']))


if __name__ == '__main__':
    raise SystemExit(main())
