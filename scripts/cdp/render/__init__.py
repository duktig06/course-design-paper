"""DOCX generation, LibreOffice/WinCOM pagination preview, and academic diagrams."""
from diagram import build_chart
from preview import paginate, preview, render
from report import Report
from win_com import export_pdf_com, find_win_office_com

__all__ = ["Report", "build_chart", "export_pdf_com", "find_win_office_com", "paginate", "preview", "render"]
