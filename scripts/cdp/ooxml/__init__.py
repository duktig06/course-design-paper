"""OOXML validation, extraction, Track Changes revision, and template merge modules."""
from cdp.ooxml.validate import validate_ooxml
from cdp.ooxml.extract import extract_rules, scan
from cdp.ooxml.revise import change
from cdp.ooxml.merge import merge_front, merge_back

__all__ = ["validate_ooxml", "extract_rules", "scan", "change", "merge_front", "merge_back"]
