"""Оцінка верстки сторінки та підбір розміру рисунків."""

from pathlib import Path

from PIL import Image
from docx.shared import Pt

from .style import ReportStyle


def length_pt(length) -> float:
    if hasattr(length, "pt"):
        return float(length.pt)
    return float(length) / 12700


def estimate_text_lines(text: str, chars_per_line: int) -> int:
    lines = 0
    for part in text.split("\n"):
        part = part.strip()
        if not part:
            lines += 1
            continue
        lines += max(1, (len(part) + chars_per_line - 1) // chars_per_line)
    return lines


def image_height_pt(image_path: Path, width, style: ReportStyle) -> float:
    with Image.open(image_path) as img:
        px_w, px_h = img.size
    width_pt = length_pt(width)
    return width_pt * px_h / px_w


def image_block_height_pt(image_path: Path, width, style: ReportStyle) -> float:
    return image_height_pt(image_path, width, style) + style.font_size_main.pt


class PageLayout:
    """Оцінка вертикального положення на сторінці для підбору розміру рисунків."""

    def __init__(self, doc, style: ReportStyle):
        section = doc.sections[0]
        self.style = style
        self.page_height = length_pt(
            section.page_height - section.top_margin - section.bottom_margin
        )
        self.y = 0.0

    def page_break(self) -> None:
        self.y = 0.0

    def remaining(self) -> float:
        return self.page_height - self.y

    def advance(self, height_pt: float) -> None:
        self.y += height_pt * self.style.layout_calibration
        while self.y >= self.page_height:
            self.y -= self.page_height

    def advance_exact(self, height_pt: float) -> None:
        self.y += height_pt
        while self.y >= self.page_height:
            self.y -= self.page_height

    def note_lines(self, count: int, line_height_pt: float | None = None) -> None:
        lh = line_height_pt or self.style.font_size_main.pt * self.style.line_spacing
        self.advance(count * lh)

    def note_text(self, text: str, chars_per_line: int | None = None) -> None:
        chars = chars_per_line or self.style.chars_per_line
        self.note_lines(estimate_text_lines(text, chars))

    def note_code_block(self, code: str) -> None:
        self.note_lines(1)
        self.note_lines(
            len(code.strip("\n").split("\n")),
            self.style.font_size_main.pt * self.style.line_spacing,
        )
        self.note_lines(1)


def shrink_image_width(image_path: Path, target_height_pt: float, style: ReportStyle):
    lo, hi = style.image_width_min.pt, style.image_width.pt
    best = style.image_width_min.pt
    while lo <= hi:
        mid = (lo + hi) / 2
        if image_block_height_pt(image_path, Pt(mid), style) <= target_height_pt:
            best = mid
            lo = mid + 0.25
        else:
            hi = mid - 0.25
    return Pt(best)


def fit_image_width(image_path: Path, layout: PageLayout) -> Pt:
    """Підбирає ширину рисунка без великих дір (>4 рядків) перед переносом."""
    style = layout.style
    max_orphan_pt = style.max_orphan_lines * style.font_size_main.pt
    remaining_raw = layout.remaining()
    remaining_safe = remaining_raw * style.remaining_fit_factor
    full_height = image_block_height_pt(image_path, style.image_width, style)

    if full_height * style.image_fit_safety <= remaining_safe:
        return style.image_width

    if remaining_raw <= max_orphan_pt:
        layout.page_break()
        return style.image_width

    target_height = remaining_raw - style.font_size_main.pt
    return shrink_image_width(
        image_path,
        max(target_height, style.font_size_main.pt * 3),
        style,
    )
