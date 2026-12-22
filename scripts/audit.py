"""Read-only structural, typography, navigation, and evidence checks for generated DOCX files.

Thin CLI entrypoint and backward-compatible re-export for ``cdp.audit.docx_audit``.
"""
from cdp.audit.docx_audit import (  # noqa: F401
    MAX_DOCX_UNCOMPRESSED_BYTES,
    PLACEHOLDER_PATTERN,
    _build_diagnostics,
    _check_archive_security,
    _check_exhibits_and_equations,
    _check_layout_safeguards,
    _check_toc_entry_styles,
    _compact,
    _field_instr,
    attr,
    check,
    draft_digest,
    main,
    navigation,
)

if __name__ == '__main__':
    main()
