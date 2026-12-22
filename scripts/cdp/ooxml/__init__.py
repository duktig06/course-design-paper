"""OOXML validation, extraction, legacy .doc conversion, Track Changes revision, and template merge modules."""
from cdp.ooxml.doc_convert import convert_doc_to_docx, is_legacy_doc, resolve_docx_input
from cdp.ooxml.extract import extract_rules, scan
from cdp.ooxml.merge import merge_back, merge_front
from cdp.ooxml.revise import change
from cdp.ooxml.validate import validate_ooxml

__all__ = [
    'change',
    'convert_doc_to_docx',
    'extract_rules',
    'is_legacy_doc',
    'merge_back',
    'merge_front',
    'resolve_docx_input',
    'scan',
    'validate_ooxml',
]
