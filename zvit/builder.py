"""Побудова звіту DOCX."""

from pathlib import Path

from docx import Document
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Inches, Pt

from .formatting import apply_para_format, set_run_font, set_table_width
from .layout import PageLayout, fit_image_width, image_block_height_pt
from .style import ReportStyle


class ZvitBuilder:
    """API для формування звітів DOCX/PDF."""

    def __init__(self, style: ReportStyle | None = None):
        self.style = style or ReportStyle()
        self.doc = self._create_document()
        self._layout: PageLayout | None = None
        self._last = "gap"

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

    def _space_after_block(self) -> None:
        """Порожній рядок після рисунка чи таблиці перед наступним блоком."""
        if self.style.auto_spacing and self._last in ("figure", "table"):
            self.add_gap()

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
        if text:
            self._space_after_block()
        paragraph = self.doc.add_paragraph()
        apply_para_format(paragraph, self.style, kind)
        if text:
            self._last = "text"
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

    def add_heading(self, text: str, level: int = 1, *, page_break: bool | None = None):
        """Жирний заголовок. level=1: розділ по центру, з нової сторінки;
        level=2: підрозділ з абзацного відступу. Порожні рядки ставляться самі."""
        if page_break is None:
            page_break = level == 1
        if not page_break and self._last != "gap":
            self.add_gap()
        paragraph = self.add_paragraph(
            text,
            kind="center" if level == 1 else "body",
            bold=True,
            page_break_before=page_break,
            keep_with_next=True,
        )
        if level == 1:
            self.add_gap()
        return paragraph

    def add_blank(self, count: int = 1) -> None:
        for _ in range(count):
            paragraph = self.doc.add_paragraph()
            apply_para_format(paragraph, self.style, "blank")
            run = paragraph.add_run("\u00a0")
            set_run_font(run, self.style)
            self._last = "gap"

    def add_gap(self, count: int = 1) -> None:
        """Порожній рядок між блоками звіту."""
        self.add_blank(count)
        if self._layout:
            self._layout.note_lines(count)

    def add_code(self, code: str) -> None:
        self._space_after_block()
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
        self._space_after_block()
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
        self._last = "figure"

    def add_table(
        self,
        rows: list[list],
        caption: str = "",
        *,
        widths_cm: list[float] | None = None,
        header: bool = True,
    ):
        """Таблиця з підписом. Шапка повторюється на кожній сторінці при переносі."""
        if self.style.auto_spacing and self._last != "gap":
            self.add_gap()
        if caption:
            cap = self.doc.add_paragraph()
            apply_para_format(cap, self.style, "title_left")
            cap.paragraph_format.keep_with_next = True
            set_run_font(cap.add_run(caption), self.style)

        table = self.doc.add_table(rows=len(rows), cols=len(rows[0]))
        table.style = "Table Grid"
        table.alignment = WD_TABLE_ALIGNMENT.CENTER
        for r, row in enumerate(rows):
            is_head = header and r == 0
            for c, value in enumerate(row):
                para = table.cell(r, c).paragraphs[0]
                para.paragraph_format.space_after = Pt(0)
                para.paragraph_format.first_line_indent = Pt(0)
                if is_head:
                    para.alignment = WD_ALIGN_PARAGRAPH.CENTER
                run = para.add_run(str(value))
                set_run_font(run, self.style, size=self.style.font_size_table, bold=is_head)
            _set_row_flag(table.rows[r], "w:cantSplit")
        if header:
            _set_row_flag(table.rows[0], "w:tblHeader")

        if widths_cm:
            table.autofit = False
            set_table_width(table, Cm(sum(widths_cm)))
            for c, w in enumerate(widths_cm):
                table.columns[c].width = Cm(w)
                for cell in table.columns[c].cells:
                    cell.width = Cm(w)

        if self._layout:
            self._layout.note_lines(len(rows) * 2 + 1)
        self._last = "table"
        if self.style.auto_spacing:
            self.add_gap()
        return table

    def save(self, path: Path | str) -> Path:
        path = Path(path)
        self.doc.save(path)
        return path


def _set_row_flag(row, tag: str) -> None:
    el = OxmlElement(tag)
    el.set(qn("w:val"), "true")
    row._tr.get_or_add_trPr().append(el)
