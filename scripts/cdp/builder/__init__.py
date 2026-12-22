"""Modular Word document builder package."""
from cdp.builder.images import clear_image_cache, safe_pic
from cdp.builder.report_builder import (
    DEFAULT_COVER_FIELDS,
    DEFAULT_MARGINS,
    LONG_TABLE_THRESHOLD,
    Report,
    VALID_PROFILES,
    format_note_text,
)
from cdp.builder.xml_helpers import border, field, fmt, font, grid, outline, tag, text

__all__ = [
    'DEFAULT_COVER_FIELDS',
    'DEFAULT_MARGINS',
    'LONG_TABLE_THRESHOLD',
    'Report',
    'VALID_PROFILES',
    'border',
    'clear_image_cache',
    'field',
    'fmt',
    'font',
    'format_note_text',
    'grid',
    'outline',
    'safe_pic',
    'tag',
    'text',
]
