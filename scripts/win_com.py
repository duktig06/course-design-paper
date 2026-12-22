"""Optional Windows Word / WPS COM PDF export backend (backward-compatible re-export)."""
from cdp.render.win_com import (
    WinOfficeSession,
    _export_via_powershell,
    _export_via_pywin32,
    convert_doc_com,
    export_pdf_com,
    find_win_office_com,
)

__all__ = [
    'WinOfficeSession',
    '_export_via_powershell',
    '_export_via_pywin32',
    'convert_doc_com',
    'export_pdf_com',
    'find_win_office_com',
]
