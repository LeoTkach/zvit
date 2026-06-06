"""Бібліотека для звітів DOCX/PDF."""

from .builder import ZvitBuilder
from .layout import PageLayout, fit_image_width
from .pdf import convert_docx_to_pdf
from .style import ReportStyle
from .title import ReviewerInfo, StudentInfo, TitlePageConfig, add_title_page

__all__ = [
    "PageLayout",
    "ReportStyle",
    "ReviewerInfo",
    "StudentInfo",
    "TitlePageConfig",
    "ZvitBuilder",
    "add_title_page",
    "convert_docx_to_pdf",
    "fit_image_width",
]

__version__ = "0.1.0"
