"""Modular internal package for course-design-paper (v2.0.0+).

Uses lazy exports (PEP 562) so Tier 1 pure-stdlib submodules (e.g. ``cdp.visual.capture``,
``cdp.audit.manuscript``) can be imported without requiring ``python-docx`` or ``lxml``.
"""
from _version import VERSION

__all__ = ['DocxContext', 'VERSION', 'ensure_context']


def __getattr__(name: str):
    if name in ('DocxContext', 'ensure_context'):
        from cdp import context as _ctx
        return getattr(_ctx, name)
    raise AttributeError(f'module {__name__!r} has no attribute {name!r}')
