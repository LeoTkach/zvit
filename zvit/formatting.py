"""Низькорівневе форматування DOCX (шрифти, таблиці, абзаци)."""

from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_LINE_SPACING
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Pt

from .style import ReportStyle


def set_run_font(run, style: ReportStyle, *, name=None, size=None, bold=False):
    name = name or style.font_main
    size = size or style.font_size_main
    run.font.name = name
    run.font.size = size
    run.font.bold = bold
    r_pr = run._element.get_or_add_rPr()
    r_fonts = r_pr.get_or_add_rFonts()
    for attr in ("ascii", "hAnsi", "cs", "eastAsia"):
        r_fonts.set(qn(f"w:{attr}"), name)
    sz = r_pr.find(qn("w:sz"))
    if sz is None:
        sz = r_pr.makeelement(qn("w:sz"), {})
        r_pr.append(sz)
    sz.set(qn("w:val"), str(int(size.pt * 2)))
    sz_cs = r_pr.find(qn("w:szCs"))
    if sz_cs is None:
        sz_cs = r_pr.makeelement(qn("w:szCs"), {})
        r_pr.append(sz_cs)
    sz_cs.set(qn("w:val"), str(int(size.pt * 2)))


def apply_para_format(paragraph, style: ReportStyle, kind: str = "body"):
    pf = paragraph.paragraph_format
    pf.space_before = Pt(0)
    pf.space_after = Pt(0)
    pf.line_spacing_rule = WD_LINE_SPACING.MULTIPLE
    pf.line_spacing = style.line_spacing
    pf.left_indent = style.left_indent
    pf.right_indent = style.right_indent

    if kind == "body":
        paragraph.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        pf.first_line_indent = style.first_line_indent
    elif kind == "center":
        paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
        pf.first_line_indent = Pt(0)
    elif kind == "title_left":
        paragraph.alignment = WD_ALIGN_PARAGRAPH.LEFT
        pf.first_line_indent = Pt(0)
    elif kind == "caption":
        paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
        pf.first_line_indent = Pt(0)
        pf.left_indent = style.left_indent
        pf.right_indent = style.right_indent
    elif kind == "blank":
        pf.first_line_indent = Pt(0)
        pf.space_after = Pt(0)
    elif kind == "code":
        paragraph.alignment = WD_ALIGN_PARAGRAPH.LEFT
        pf.first_line_indent = style.first_line_indent
    elif kind == "image":
        paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
        pf.first_line_indent = Pt(0)
        pf.space_before = Pt(0)
        pf.space_after = Pt(0)


def as_twips(width) -> int:
    if hasattr(width, "twips"):
        return int(width.twips)
    return int(width) // 635


def set_table_width(table, width) -> None:
    tbl_pr = table._tbl.tblPr
    if tbl_pr is None:
        tbl_pr = OxmlElement("w:tblPr")
        table._tbl.insert(0, tbl_pr)
    tbl_w = tbl_pr.find(qn("w:tblW"))
    if tbl_w is None:
        tbl_w = OxmlElement("w:tblW")
        tbl_pr.append(tbl_w)
    tbl_w.set(qn("w:w"), str(as_twips(width)))
    tbl_w.set(qn("w:type"), "dxa")


def remove_table_borders(table) -> None:
    tbl = table._tbl
    tbl_pr = tbl.tblPr
    if tbl_pr is None:
        tbl_pr = OxmlElement("w:tblPr")
        tbl.insert(0, tbl_pr)
    borders = OxmlElement("w:tblBorders")
    for edge in ("top", "left", "bottom", "right", "insideH", "insideV"):
        elem = OxmlElement(f"w:{edge}")
        elem.set(qn("w:val"), "nil")
        borders.append(elem)
    tbl_pr.append(borders)


def set_cell_valign_top(cell) -> None:
    tc_pr = cell._tc.get_or_add_tcPr()
    valign = OxmlElement("w:vAlign")
    valign.set(qn("w:val"), "top")
    tc_pr.append(valign)


def set_cell_para(cell, text, style: ReportStyle, align=WD_ALIGN_PARAGRAPH.LEFT) -> None:
    cell.text = ""
    paragraph = cell.paragraphs[0]
    paragraph.alignment = align
    pf = paragraph.paragraph_format
    pf.space_before = Pt(0)
    pf.space_after = Pt(0)
    pf.line_spacing_rule = WD_LINE_SPACING.MULTIPLE
    pf.line_spacing = style.line_spacing
    if text:
        run = paragraph.add_run(text)
        set_run_font(run, style)


def set_cell_lines(cell, lines, style: ReportStyle, align=WD_ALIGN_PARAGRAPH.LEFT) -> None:
    cell.text = ""
    for i, line in enumerate(lines):
        paragraph = cell.paragraphs[0] if i == 0 else cell.add_paragraph()
        paragraph.alignment = align
        pf = paragraph.paragraph_format
        pf.space_before = Pt(0)
        pf.space_after = Pt(0)
        pf.line_spacing_rule = WD_LINE_SPACING.MULTIPLE
        pf.line_spacing = style.line_spacing
        run = paragraph.add_run(line)
        set_run_font(run, style)


def content_width(doc):
    section = doc.sections[0]
    return section.page_width - section.left_margin - section.right_margin
