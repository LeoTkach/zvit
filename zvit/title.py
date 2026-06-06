"""Титульна сторінка звіту."""

from dataclasses import dataclass, field

from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.shared import Cm, Pt

from .formatting import (
    content_width,
    remove_table_borders,
    set_cell_lines,
    set_cell_valign_top,
    set_table_width,
)
from .style import ReportStyle


@dataclass
class StudentInfo:
    group: str
    name: str


@dataclass
class ReviewerInfo:
    name: str
    label: str = "Прийняв:"


@dataclass
class TitlePageConfig:
    ministry: str = "МІНІСТЕРСТВО ОСВІТИ І НАУКИ УКРАЇНИ"
    university: str = "ХАРКІВСЬКИЙ НАЦІОНАЛЬНИЙ УНІВЕРСИТЕТ РАДІОЕЛЕКТРОНІКИ"
    department: str = "Кафедра «Програмна інженерія»"
    report_kind: str = "з лабораторної роботи №1"
    discipline: str = "з дисципліни «Високорівневі мови програмування та фреймворки»"
    student: StudentInfo = field(
        default_factory=lambda: StudentInfo("ПЗПІ-23-5", "Ткач Л. Я.")
    )
    reviewer: ReviewerInfo = field(
        default_factory=lambda: ReviewerInfo("Саманцов О. О.")
    )
    city_year: str = "Харків 2026"
    blanks_before_title: int = 8
    blanks_before_signatures: int = 4


def title_city_space_before(doc, style: ReportStyle):
    """Відступ перед «Харків 2026», щоб рядок був внизу 1-ї сторінки."""
    section = doc.sections[0]
    usable = section.page_height - section.top_margin - section.bottom_margin
    line = style.font_size_main
    used = line * 24 + Pt(24)
    remaining = usable - used - style.title_city_safety - line
    if remaining < Cm(1.5):
        return Cm(1.5)
    return remaining


def add_title_page(builder, config: TitlePageConfig) -> None:
    """Додає титульну сторінку до документа через builder."""
    doc = builder.doc
    style = builder.style

    builder.add_paragraph(config.ministry, kind="center")
    builder.add_blank()
    builder.add_paragraph(config.university, kind="center")
    builder.add_blank()
    builder.add_paragraph(config.department, kind="center")
    builder.add_blank(config.blanks_before_title)

    builder.add_paragraph("ЗВІТ", kind="center")
    builder.add_paragraph(config.report_kind, kind="center")
    builder.add_paragraph(config.discipline, kind="center")
    builder.add_blank(config.blanks_before_signatures)

    width = content_width(doc)
    left_col = style.sig_left_col
    right_col = style.sig_right_col
    mid_col = width - left_col - right_col
    sig_table = doc.add_table(rows=1, cols=3)
    sig_table.autofit = False
    set_table_width(sig_table, width)
    sig_table.columns[0].width = left_col
    sig_table.columns[1].width = mid_col
    sig_table.columns[2].width = right_col
    remove_table_borders(sig_table)

    row = sig_table.rows[0]
    for cell in row.cells:
        set_cell_valign_top(cell)
    set_cell_lines(
        row.cells[0],
        ["Виконав:", f"ст. гр. {config.student.group}", config.student.name],
        style,
    )
    set_cell_lines(
        row.cells[2],
        [config.reviewer.label, config.reviewer.name],
        style,
    )

    city_para = builder.add_paragraph(config.city_year, kind="center")
    city_para.paragraph_format.space_before = title_city_space_before(doc, style)
    city_para.paragraph_format.space_after = Pt(0)
