"""Zero-dependency pure-Python Chrome/Edge CDP loopback screenshot CLI (replaces Node.js/Playwright prerequisite).

Thin CLI entrypoint for ``cdp.visual.capture``, with optional fallback to ``capture.cjs`` when requested.
"""
from __future__ import annotations

import argparse
import json
import subprocess
import sys
from pathlib import Path

from cdp.visual.capture import (
    CDPClient,
    find_browser,
    render_html_to_png,
    run_capture_plan,
    validate_plan,
)

__all__ = ['CDPClient', 'find_browser', 'main', 'render_html_to_png', 'run_capture_plan', 'validate_plan']


def main(argv: list[str] | None = None) -> int:
    for stream in (sys.stdout, sys.stderr):
        if hasattr(stream, 'reconfigure'):
            try:
                stream.reconfigure(encoding='utf-8', errors='replace')
            except Exception:
                pass
    ap = argparse.ArgumentParser(description='Zero-dependency Chrome/Edge CDP local loopback screenshot capture.')
    ap.add_argument('plan', type=Path, help='Path to plan.json')
    ap.add_argument('out', type=Path, nargs='?', help='Output directory for screenshots and figures.json')
    ap.add_argument('--validate-only', action='store_true', help='Validate plan.json schema & loopback URL only')
    ap.add_argument('--serve-cmd', help='Optional command to launch local test server (terminated automatically on exit)')
    ap.add_argument('--cwd', type=Path, help='Working directory for --serve-cmd')
    ap.add_argument('--copy-work', action='store_true', help='Run --serve-cmd inside an isolated temporary copy of --cwd')
    ap.add_argument('--serve-timeout', type=int, default=15000, help='Max wait (ms) for --serve-cmd URL readiness')
    ap.add_argument('--backend', choices=['auto', 'cdp', 'playwright'], default='auto', help='Capture backend (default: auto -> Python CDP)')
    args = ap.parse_args(argv)

    plan = json.loads(args.plan.read_text('utf-8-sig'))
    if args.validate_only:
        validate_plan(plan)
        print(json.dumps({'ok': True, 'validated': True, 'steps': len(plan['steps'])}, ensure_ascii=False))
        return 0

    if not args.out:
        ap.error('请指定截图输出目录 out')

    if args.backend == 'playwright':
        cjs = Path(__file__).resolve().parent / 'capture.cjs'
        res = subprocess.run(['node', str(cjs), str(args.plan), str(args.out)])
        return res.returncode

    browser = find_browser()
    if not browser:
        print(json.dumps({
            'ok': False,
            'code': 'NO_BROWSER',
            'message': '未探测到本机 Chrome / Edge / Chromium 浏览器，无法执行自动界面截图',
            'fix_hint': '请安装 Google Chrome 或 Microsoft Edge（或设置 CDP_BROWSER 环境变量），或使用 --backend playwright',
        }, ensure_ascii=False, indent=2))
        return 2

    try:
        result = run_capture_plan(
            plan,
            args.out,
            serve_cmd=args.serve_cmd,
            cwd=args.cwd,
            copy_work=args.copy_work,
            serve_timeout_ms=args.serve_timeout,
            browser_exe=browser,
        )
        print(json.dumps(result, ensure_ascii=False, indent=2))
        return 0
    except Exception as exc:
        print(json.dumps({'ok': False, 'code': 'CAPTURE_ERROR', 'message': str(exc)}, ensure_ascii=False), file=sys.stderr)
        return 1


if __name__ == '__main__':
    raise SystemExit(main())
