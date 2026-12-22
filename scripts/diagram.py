"""Create editable layered architecture diagrams, E-R diagrams, flow/state/call graphs,
Mermaid/SVG 300 DPI diagrams, and print-safe academic charts.

Thin CLI entrypoint and backward-compatible re-export for ``cdp.visual.diagram``.
Supports both v2.0 ``diagram.py <spec.json|spec.mmd|spec.svg> --out <out_dir>``
and legacy positional ``diagram.py <spec.json> <out_dir> [font]``.
"""
from __future__ import annotations

import argparse
import json
import sys
from pathlib import Path

from cdp.visual.diagram import (
    CJK_FONT_CANDIDATES,
    HATCHES,
    PALETTE,
    build,
    build_chart,
    build_from_file,
    build_layers,
    find_cjk_font,
)

__all__ = [
    'CJK_FONT_CANDIDATES',
    'HATCHES',
    'PALETTE',
    'build',
    'build_chart',
    'build_from_file',
    'build_layers',
    'find_cjk_font',
    'main',
]


def main(argv: list[str] | None = None) -> int:
    for stream in (sys.stdout, sys.stderr):
        if hasattr(stream, 'reconfigure'):
            try:
                stream.reconfigure(encoding='utf-8', errors='replace')
            except Exception:
                pass
    ap = argparse.ArgumentParser(description='4-tier academic diagram & publication chart generator.')
    ap.add_argument('input', type=Path, help='Spec file (.json, .mmd, or .svg)')
    ap.add_argument('output', type=Path, nargs='?', default=None, help='Output directory (legacy positional form)')
    ap.add_argument('font', type=Path, nargs='?', default=None, help='Optional CJK .ttf/.ttc path')
    ap.add_argument('--out', dest='out_flag', type=Path, default=None, help='Output directory')
    ap.add_argument('--font', dest='font_flag', type=Path, default=None, help='Optional CJK .ttf/.ttc path')
    a = ap.parse_args(argv)
    out_dir = a.out_flag or a.output
    if out_dir is None:
        ap.error('请通过 --out <dir> 或位置参数指定输出目录')
    font_path = a.font_flag or a.font
    res = build_from_file(a.input, out_dir, font_path)
    print(json.dumps(res, ensure_ascii=False))
    return 0


if __name__ == '__main__':
    raise SystemExit(main())
