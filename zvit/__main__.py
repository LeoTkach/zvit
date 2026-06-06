"""python -m zvit — конвертація DOCX у PDF."""

import argparse
from pathlib import Path

from .pdf import convert_docx_to_pdf


def main() -> None:
    parser = argparse.ArgumentParser(description="Конвертувати звіт DOCX у PDF")
    parser.add_argument("docx", type=Path, help="Шлях до DOCX")
    parser.add_argument("-o", "--outdir", type=Path, default=None, help="Каталог для PDF")
    args = parser.parse_args()
    pdf = convert_docx_to_pdf(args.docx, args.outdir)
    print(f"Saved: {pdf}")


if __name__ == "__main__":
    main()
