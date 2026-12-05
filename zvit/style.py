"""Стилі та параметри форматування звіту."""

from dataclasses import dataclass, field

from docx.shared import Cm, Pt


@dataclass
class ReportStyle:
    """Параметри оформлення звіту (за зразком ВМПтФ)."""

    font_main: str = "Times New Roman"
    font_code: str = "Courier New"
    font_size_main: Pt = field(default_factory=lambda: Pt(14))
    font_size_code: Pt = field(default_factory=lambda: Pt(11))
    font_size_table: Pt = field(default_factory=lambda: Pt(12))

    first_line_indent: Cm = field(default_factory=lambda: Cm(1.25))
    left_indent: Cm = field(default_factory=lambda: Cm(-0.64))
    right_indent: Cm = field(default_factory=lambda: Cm(-1.27))
    line_spacing: float = 1.0

    image_width: Cm = field(default_factory=lambda: Cm(15.9))
    image_width_min: Cm = field(default_factory=lambda: Cm(8.0))

    auto_spacing: bool = True

    max_orphan_lines: int = 4
    chars_per_line: int = 76
    layout_calibration: float = 1.15
    remaining_fit_factor: float = 0.48
    image_fit_safety: float = 1.0

    page_width_in: float = 8.5
    page_height_in: float = 11.0
    margin_in: float = 1.0

    sig_left_col: Cm = field(default_factory=lambda: Cm(7.0))
    sig_right_col: Cm = field(default_factory=lambda: Cm(3.8))
    title_city_safety: Cm = field(default_factory=lambda: Cm(2.0))
