"""DOCX pagination preview, rendering backends, and caching."""
from cdp.builder import Report
from cdp.render.cache import (
    BuildCache,
    DEFAULT_MAX_CACHE_BYTES,
    canonical_docx_hash,
    get_cache_root,
    pagination_hint_key,
)
from cdp.render.contact_sheet import PAGES_PER_SHEET, generate_contact_sheets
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
from cdp.render.visual_qc import (
    MAX_AUTOFIT_ROUNDS,
    WHITESPACE_THRESHOLD,
    detect_visual_anomalies,
    plan_auto_fit_patch,
)
from cdp.render.win_com import WinOfficeSession, convert_doc_com, export_pdf_com, find_win_office_com
from cdp.visual.diagram import build_chart

__all__ = [
    'BuildCache',
    'DEFAULT_MAX_CACHE_BYTES',
    'MAX_AUTOFIT_ROUNDS',
    'PAGES_PER_SHEET',
    'Report',
    'WHITESPACE_THRESHOLD',
    'WinOfficeSession',
    '_export_page_images',
    '_line_has_caption',
    '_norm_heading',
    '_patch_sectionpages_cache',
    'build_chart',
    'canonical_docx_hash',
    'check_rules',
    'convert_doc_com',
    'detect_visual_anomalies',
    'export_pdf_com',
    'find_win_office_com',
    'generate_contact_sheets',
    'get_cache_root',
    'inspect_page_layout',
    'measure',
    'paginate',
    'pagination_hint_key',
    'plan_auto_fit_patch',
    'preview',
    'render',
    'tight',
    'verify_render',
]
