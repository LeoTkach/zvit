#!/usr/bin/env python3
"""Мінімальний приклад звіту."""

from pathlib import Path

from zvit import TitlePageConfig, ZvitBuilder, add_title_page, convert_docx_to_pdf

OUTPUT = Path(__file__).resolve().parent / "example.docx"


def main() -> None:
    builder = ZvitBuilder()
    add_title_page(builder, TitlePageConfig())

    builder.start_body()
    builder.add_paragraph(
        "1 ПРИКЛАД ЗВІТУ",
        kind="center",
        page_break_before=True,
    )
    builder.add_gap()
    builder.add_paragraph("1.1 Мета роботи")
    builder.add_paragraph(
        "Ознайомитися з формуванням звітів за допомогою бібліотеки zvit.",
    )
    builder.add_gap()
    builder.add_paragraph("Висновки", keep_with_next=True)
    builder.add_paragraph("Бібліотека дозволяє швидко збирати звіти DOCX/PDF.")

    builder.save(OUTPUT)
    print(f"Saved: {OUTPUT}")

    try:
        pdf = convert_docx_to_pdf(OUTPUT)
        print(f"Saved: {pdf}")
    except Exception as exc:
        print(f"PDF skipped (need LibreOffice): {exc}")


if __name__ == "__main__":
    main()
