"""Itemized Requirement-vs-Actual Formatting & Structural Compliance Report.

Thin CLI entrypoint and backward-compatible re-export for ``cdp.audit.compliance``.
"""
from __future__ import annotations

import argparse
import json
import sys
from pathlib import Path

import presets
from cdp.audit.compliance import (  # noqa: F401
    _attr,
    _compare_style_dict,
    _fmt_style_spec,
    _load_rules_bundle,
    build_compliance_report,
    compose_report,
    render_markdown,
)


def main(argv: list[str] | None = None) -> int:
    if hasattr(sys.stdout, 'reconfigure'):
        try:
            sys.stdout.reconfigure(encoding='utf-8', errors='replace')
        except Exception:
            pass
    ap = argparse.ArgumentParser(description='Generate itemized Requirement-vs-Actual formatting compliance report.')
    ap.add_argument('docx', type=Path)
    ap.add_argument('--draft', type=Path, help='Draft JSON containing teacher.rules & evidence')
    ap.add_argument('--preset', choices=sorted(presets.PRESETS), help='Compare directly against a built-in university rule preset')
    ap.add_argument('--rules', type=Path, help='Rules JSON (e.g. from template.py --extract-rules)')
    ap.add_argument('--layout', type=Path, help='layout.json from preview.py')
    ap.add_argument('--format', choices=['json', 'md'], default='json')
    ap.add_argument('--output', type=Path, help='Write report to a new file')
    args = ap.parse_args(argv)

    rep = build_compliance_report(args.docx, args.draft, args.preset, args.rules, args.layout)
    out_text = render_markdown(rep) if args.format == 'md' else json.dumps(rep, ensure_ascii=False, indent=2) + '\n'
    if args.output:
        with args.output.open('x', encoding='utf-8') as fp:
            fp.write(out_text)
        print(json.dumps(dict(written=str(args.output), passed=rep['passed'], summary_counts=rep['summary_counts']), ensure_ascii=False))
    else:
        print(out_text, end='')
    return 0 if rep['passed'] else 1


if __name__ == '__main__':
    raise SystemExit(main())
