# zvit

Бібліотека для звітів DOCX/PDF.

## Встановлення

```bash
pip install git+https://github.com/LeoTkach/zvit.git
```

Або для розробки:

```bash
git clone https://github.com/LeoTkach/zvit.git
cd zvit
pip install -e .
```

**Залежності для PDF:** LibreOffice (`soffice`) або Docker з образом `linuxserver/libreoffice`.

## Швидкий старт

```python
from pathlib import Path
from zvit import ZvitBuilder, TitlePageConfig, add_title_page, convert_docx_to_pdf

builder = ZvitBuilder()
add_title_page(builder, TitlePageConfig())

builder.start_body()
builder.add_paragraph("1.1 Мета роботи")
builder.add_paragraph("Текст звіту...")
builder.add_code("print('hello')")
builder.add_figure(Path("screenshot.png"), "Рис. 1 - Приклад")

out = builder.save("звіт.docx")
convert_docx_to_pdf(out)
```

## CLI

```bash
python -m zvit "звіт.docx"          # DOCX → PDF
zvit-pdf "звіт.docx" -o ./output    # те саме
```

## API

| Клас / функція | Призначення |
|---|---|
| `ZvitBuilder` | Побудова документа |
| `ReportStyle` | Шрифти, відступи, розміри рисунків |
| `TitlePageConfig` | Дані титульної сторінки |
| `add_title_page()` | Додати титулку |
| `convert_docx_to_pdf()` | Конвертація через LibreOffice |

### ZvitBuilder

```python
builder.add_paragraph(text, kind="body"|"center")
builder.add_gap()           # порожній рядок
builder.add_code("...")     # блок коду (Courier New)
builder.add_figure(path, "Рис. N - ...")
builder.start_body()        # увімкнути підбір розміру рисунків
builder.save("out.docx")
```

Рисунки автоматично зменшуються, якщо не вміщаються на сторінці разом із підписом (без великих пустот).

## Приклад

Див. [`examples/minimal.py`](examples/minimal.py).

## Ліцензія

MIT
