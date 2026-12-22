"""One-shot unified quality gate for any .docx or .md paper.

Thin CLI entrypoint and backward-compatible re-export for ``cdp.audit.gate``.
"""
from __future__ import annotations

import argparse
import json
import sys
from pathlib import Path

from cdp.audit.gate import run_all
from cite import AUDIT_STANDARDS

__all__ = ['main', 'run_all']


def main(argv: list[str] | None = None) -> int:
    if hasattr(sys.stdout, 'reconfigure'):
        try:
            sys.stdout.reconfigure(encoding='utf-8', errors='replace')
        except Exception:
            pass
    ap = argparse.ArgumentParser(description='Unified one-shot quality gate for academic papers.')
    ap.add_argument('file', type=Path)
    ap.add_argument('--draft', type=Path)
    ap.add_argument('--layout', type=Path)
    ap.add_argument('--profile', choices=['generic', 'teacher'])
    ap.add_argument('--style', choices=['auto', 'numeric', 'author-year'], default='auto')
    ap.add_argument('--standard', choices=AUDIT_STANDARDS)
    ap.add_argument('--genre', choices=['auto', 'survey', 'empirical', 'review', 'interview', 'qualitative', 'engineering'])
    ap.add_argument('--transcript', action='append', type=Path)
    ap.add_argument('--terms', type=Path)
    ap.add_argument('--preset', help='Compare docx formatting against a built-in university rule preset')
    ap.add_argument('--rules', type=Path, help='Compare docx formatting against extracted/custom rules JSON')
    ap.add_argument('--compliance-md', type=Path, help='Write itemized Markdown compliance report to a new file')
    ap.add_argument('--summary', action='store_true', help='Compact output with top errors/warnings and next_actions')
    ap.add_argument('--compact', action='store_true', help='Ultra-compact token-saving output (failures + locatable diagnostics only)')
    a = ap.parse_args(argv)

    if a.transcript and a.genre not in ('auto', 'interview', 'qualitative'):
        ap.error('--transcript 需配合 --genre interview、qualitative 或 auto')
    terms_data = json.loads(a.terms.read_text('utf-8-sig')) if a.terms else None
    res = run_all(
        a.file, a.draft, a.layout, a.profile, a.style, a.standard,
        terms_data, a.genre, a.transcript,
        preset=a.preset, rules=a.rules, compliance_md=a.compliance_md,
    )
    if a.compact:
        res = dict(
            passed=res['passed'],
            counts=res['summary_counts'],
            errors=res['blocking_errors'][:12],
            diagnostics=[d for d in res.get('diagnostics', []) if d.get('severity') == 'error'][:10],
            next_actions=res['next_actions'][:5],
        )
    elif a.summary:
        res = dict(
            file=res['file'],
            scope=res['scope'],
            passed=res['passed'],
            summary_counts=res['summary_counts'],
            compliance_summary=res['compliance']['summary_counts'] if res.get('compliance') else None,
            blocking_errors=res['blocking_errors'][:15],
            warnings=res['warnings'][:15],
            diagnostics=res.get('diagnostics', [])[:15],
            next_actions=res['next_actions'],
        )
    print(json.dumps(res, ensure_ascii=False, indent=None if (a.summary or a.compact) else 2))
    return 0 if res['passed'] else 1


if __name__ == '__main__':
    raise SystemExit(main())
