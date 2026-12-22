"""Academic diagram generation and native browser capture engines.

Uses lazy exports for ``diagram`` so Tier 1 pure-stdlib ``cdp.visual.capture`` never requires Pillow.
"""
from cdp.visual.capture import CDPClient, find_browser, render_html_to_png, run_capture_plan, validate_plan

__all__ = [
    'CDPClient',
    'CJK_FONT_CANDIDATES',
    'HATCHES',
    'PALETTE',
    'build',
    'build_chart',
    'build_from_file',
    'build_layers',
    'find_browser',
    'find_cjk_font',
    'render_html_to_png',
    'run_capture_plan',
    'validate_plan',
]

_DIAGRAM_EXPORTS = frozenset({
    'CJK_FONT_CANDIDATES',
    'HATCHES',
    'PALETTE',
    'build',
    'build_chart',
    'build_from_file',
    'build_layers',
    'find_cjk_font',
})


def __getattr__(name: str):
    if name in _DIAGRAM_EXPORTS:
        from cdp.visual import diagram as _diagram
        return getattr(_diagram, name)
    raise AttributeError(f'module {__name__!r} has no attribute {name!r}')
