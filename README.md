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
builder.add_heading("1 ПРИКЛАД ЗВІТУ")
builder.add_heading("1.1 Мета роботи", level=2)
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
builder.add_heading("1 НАЗВА РОЗДІЛУ")         # жирний, по центру, з нової сторінки
builder.add_heading("1.1 Мета роботи", level=2) # жирний, з абзацу
builder.add_paragraph(text, kind="body"|"center")
builder.add_gap()           # порожній рядок
builder.add_code("...")     # блок коду (Courier New)
builder.add_figure(path, "Рис. N - ...")
builder.add_table(rows, "Таблиця N - ...", widths_cm=[2, 6, 8])
builder.start_body()        # увімкнути підбір розміру рисунків
builder.save("out.docx")
```

`add_table`: перший рядок - шапка (жирна, по центру), повторюється на кожній сторінці, якщо таблиця переноситься. Рядки не розриваються між сторінками.

### Відступи

При `ReportStyle(auto_spacing=True)` (за замовчуванням) порожній рядок ставиться автоматично:
- між двома рисунками підряд;
- між рисунком і таблицею;
- перед таблицею і після неї;
- між рисунком/таблицею і наступним текстом.

Рисунки автоматично зменшуються, якщо не вміщаються на сторінці разом із підписом (без великих пустот).

## Приклад

Див. [`examples/minimal.py`](examples/minimal.py).

## Ліцензія

MIT
