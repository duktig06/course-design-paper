"""Unified DOCX auditing, manuscript prose lint, and compliance reporting."""
from audit import check, draft_digest
from check_all import run_all
from compliance_report import build_compliance_report, render_markdown
from manuscript import check_manuscript

__all__ = ["build_compliance_report", "check", "check_manuscript", "draft_digest", "render_markdown", "run_all"]
