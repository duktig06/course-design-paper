"""Unified DOCX auditing, manuscript prose lint, compliance reporting, and quality gate.

Uses lazy exports so Tier 1 pure-stdlib ``cdp.audit.manuscript`` does not eagerly import ``docx``/``lxml``.
"""
from cdp.audit.manuscript import check_manuscript

__all__ = [
    'build_compliance_report',
    'check',
    'check_manuscript',
    'compose_report',
    'draft_digest',
    'render_markdown',
    'run_all',
]

_LAZY = {
    'build_compliance_report': 'cdp.audit.compliance',
    'compose_report': 'cdp.audit.compliance',
    'render_markdown': 'cdp.audit.compliance',
    'check': 'cdp.audit.docx_audit',
    'draft_digest': 'cdp.audit.docx_audit',
    'run_all': 'cdp.audit.gate',
}


def __getattr__(name: str):
    mod_name = _LAZY.get(name)
    if mod_name:
        import importlib
        mod = importlib.import_module(mod_name)
        return getattr(mod, name)
    raise AttributeError(f'module {__name__!r} has no attribute {name!r}')
