"""Побудова звіту DOCX."""

from pathlib import Path

from docx import Document
from docx.shared import Inches, Pt

from .formatting import apply_para_format, set_run_font
from .layout import PageLayout, fit_image_width, image_block_height_pt
from .style import ReportStyle


class ZvitBuilder:
    """API для формування звітів DOCX/PDF."""

    def __init__(self, style: ReportStyle | None = None):
        self.style = style or ReportStyle()
        self.doc = self._create_document()
        self._layout: PageLayout | None = None

    def _create_document(self) -> Document:
        doc = Document()
        section = doc.sections[0]
        section.page_width = Inches(self.style.page_width_in)
        section.page_height = Inches(self.style.page_height_in)
        section.top_margin = Inches(self.style.margin_in)
        section.bottom_margin = Inches(self.style.margin_in)
        section.left_margin = Inches(self.style.margin_in)
        section.right_margin = Inches(self.style.margin_in)
        return doc

    def start_body(self) -> None:
        """Увімкнути лічильник верстки для основної частини (після титулки)."""
        self._layout = PageLayout(self.doc, self.style)

    def add_paragraph(
        self,
        text: str = "",
        *,
        kind: str = "body",
        font: str | None = None,
        size=None,
        bold: bool = False,
        page_break_before: bool = False,
        keep_with_next: bool = False,
    ):
        paragraph = self.doc.add_paragraph()
        apply_para_format(paragraph, self.style, kind)
        if text:
            run = paragraph.add_run(text)
            set_run_font(
                run,
                self.style,
                name=font,
                size=size or self.style.font_size_main,
                bold=bold,
            )
        if page_break_before:
            paragraph.paragraph_format.page_break_before = True
        if keep_with_next:
            paragraph.paragraph_format.keep_with_next = True
        if self._layout:
            if text:
                chars = 55 if kind == "center" else self.style.chars_per_line
                self._layout.note_text(text, chars)
            else:
                self._layout.note_lines(1)
        return paragraph

    def add_blank(self, count: int = 1) -> None:
        for _ in range(count):
            paragraph = self.doc.add_paragraph()
            apply_para_format(paragraph, self.style, "blank")
            run = paragraph.add_run("\u00a0")
            set_run_font(run, self.style)

    def add_gap(self, count: int = 1) -> None:
        """Порожній рядок між блоками звіту."""
        self.add_blank(count)
        if self._layout:
            self._layout.note_lines(count)

    def add_code(self, code: str) -> None:
        if self._layout:
            self._layout.note_code_block(code)
        self.add_blank()
        for line in code.strip("\n").split("\n"):
            paragraph = self.doc.add_paragraph()
            apply_para_format(paragraph, self.style, "code")
            run = paragraph.add_run(line)
            set_run_font(
                run,
                self.style,
                name=self.style.font_code,
                size=self.style.font_size_code,
                bold=True,
            )
        self.add_blank()

    def add_figure(self, image_path: Path | str, caption: str) -> None:
        path = Path(image_path)
        width = self.style.image_width
        if self._layout:
            width = fit_image_width(path, self._layout)
            self._layout.advance_exact(image_block_height_pt(path, width, self.style))

        paragraph = self.doc.add_paragraph()
        apply_para_format(paragraph, self.style, "image")
        paragraph.paragraph_format.keep_with_next = True
        paragraph.add_run().add_picture(str(path), width=width)

        cap = self.doc.add_paragraph()
        apply_para_format(cap, self.style, "caption")
        run = cap.add_run(caption)
        set_run_font(run, self.style)

    def save(self, path: Path | str) -> Path:
        path = Path(path)
        self.doc.save(path)
        return path
