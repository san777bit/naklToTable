"""
excel_exporter.py — Экспорт накладной в красиво отформатированный Excel.

Создаёт два листа:
  1. "Накладная" — полный документ с шапкой и таблицей товаров
  2. "Данные"    — плоская таблица для последующей обработки
"""

from openpyxl import Workbook
from openpyxl.styles import (
    Font, Alignment, Border, Side, PatternFill, numbers
)
from openpyxl.utils import get_column_letter
from datetime import datetime


# ──────────────────────────────────────────────────────────────────────────────
# Стили
# ──────────────────────────────────────────────────────────────────────────────

THIN  = Side(style="thin")
MED   = Side(style="medium")

def border(left=None, right=None, top=None, bottom=None):
    return Border(left=left or Side(), right=right or Side(),
                  top=top or Side(),   bottom=bottom or Side())

STYLE_HEADER_TITLE = {
    "font":      Font(name="Arial", bold=True, size=12),
    "alignment": Alignment(horizontal="center", vertical="center"),
}
STYLE_HEADER_KEY = {
    "font":      Font(name="Arial", bold=True, size=10),
    "alignment": Alignment(horizontal="left", vertical="center"),
}
STYLE_HEADER_VAL = {
    "font":      Font(name="Arial", size=10),
    "alignment": Alignment(horizontal="left", vertical="center"),
    "border":    border(bottom=THIN),
}
STYLE_COL_HEAD = {
    "font":      Font(name="Arial", bold=True, size=9),
    "alignment": Alignment(horizontal="center", vertical="center", wrap_text=True),
    "fill":      PatternFill("solid", fgColor="D9E1F2"),
    "border":    border(left=MED, right=MED, top=MED, bottom=MED),
}
STYLE_CELL = {
    "font":      Font(name="Arial", size=9),
    "alignment": Alignment(horizontal="center", vertical="center"),
    "border":    border(left=THIN, right=THIN, top=THIN, bottom=THIN),
}
STYLE_CELL_LEFT = {
    "font":      Font(name="Arial", size=9),
    "alignment": Alignment(horizontal="left", vertical="center", wrap_text=True),
    "border":    border(left=THIN, right=THIN, top=THIN, bottom=THIN),
}
STYLE_NUM = {
    "font":      Font(name="Arial", size=9),
    "alignment": Alignment(horizontal="right", vertical="center"),
    "border":    border(left=THIN, right=THIN, top=THIN, bottom=THIN),
}
STYLE_TOTAL = {
    "font":      Font(name="Arial", bold=True, size=9),
    "alignment": Alignment(horizontal="right", vertical="center"),
    "fill":      PatternFill("solid", fgColor="FFF2CC"),
    "border":    border(left=MED, right=MED, top=MED, bottom=MED),
}


def apply_style(cell, style: dict):
    """Применяет словарь стилей к ячейке."""
    for attr, val in style.items():
        setattr(cell, attr, val)


def to_num(val) -> float:
    """Безопасное преобразование в float."""
    try:
        return float(val) if val else 0.0
    except (TypeError, ValueError):
        return 0.0


# ──────────────────────────────────────────────────────────────────────────────
# Лист 1: Оформленная накладная
# ──────────────────────────────────────────────────────────────────────────────

COLUMNS = [
    ("№\nп/п",          5),
    ("Наименование\nтовара/услуги", 30),
    ("Ед.\nизм.",        8),
    ("Количество",      12),
    ("Цена,\nруб.",     12),
    ("Сумма,\nруб.",    14),
]

def build_nakладная_sheet(ws, data: dict):
    """Заполняет лист 'Накладная'."""
    header = data["header"]
    items  = data["items"]

    ws.sheet_view.showGridLines = False

    # ── Заголовок ──────────────────────────────────────────────────────────
    ws.merge_cells("A1:F1")
    title_cell = ws["A1"]
    title_cell.value = "НАКЛАДНАЯ"
    apply_style(title_cell, STYLE_HEADER_TITLE)
    title_cell.font = Font(name="Arial", bold=True, size=14)
    ws.row_dimensions[1].height = 24

    # Номер и дата
    ws.merge_cells("A2:F2")
    num  = header.get("number") or "___"
    date = header.get("date")   or "___________"
    ws["A2"].value = f'№ {num}   от  "{date}" г.'
    apply_style(ws["A2"], STYLE_HEADER_TITLE)
    ws["A2"].font = Font(name="Arial", size=10)
    ws.row_dimensions[2].height = 16

    # ── Шапка ──────────────────────────────────────────────────────────────
    def header_row(row_num, key, val):
        ws.row_dimensions[row_num].height = 18
        ws.merge_cells(f"A{row_num}:B{row_num}")
        ws[f"A{row_num}"].value = key
        apply_style(ws[f"A{row_num}"], STYLE_HEADER_KEY)
        ws.merge_cells(f"C{row_num}:F{row_num}")
        ws[f"C{row_num}"].value = val or ""
        apply_style(ws[f"C{row_num}"], STYLE_HEADER_VAL)

    header_row(3, "Грузоотправитель:", header.get("supplier", ""))
    header_row(4, "Грузополучатель:",  header.get("recipient", ""))
    header_row(5, "Договор №:",        header.get("contract_num", ""))

    # ── Заголовок таблицы ──────────────────────────────────────────────────
    ws.row_dimensions[7].height = 36
    for col_i, (col_name, col_w) in enumerate(COLUMNS, start=1):
        col_letter = get_column_letter(col_i)
        ws.column_dimensions[col_letter].width = col_w
        cell = ws.cell(row=7, column=col_i, value=col_name)
        apply_style(cell, STYLE_COL_HEAD)

    # ── Строки товаров ─────────────────────────────────────────────────────
    row_start = 8
    total_sum = 0.0

    for i, item in enumerate(items):
        row_num = row_start + i
        ws.row_dimensions[row_num].height = 15

        qty   = to_num(item.get("qty"))
        price = to_num(item.get("price"))
        total = to_num(item.get("total"))

        # Если суммы нет — считаем из qty * price
        if not total and qty and price:
            total = round(qty * price, 2)
        total_sum += total

        cells_data = [
            (item["num"],          STYLE_CELL),
            (item.get("name", ""), STYLE_CELL_LEFT),
            (item.get("unit", ""), STYLE_CELL),
            (qty   if qty   else "", STYLE_NUM),
            (price if price else "", STYLE_NUM),
            (total if total else "", STYLE_NUM),
        ]
        for col_i, (val, style) in enumerate(cells_data, start=1):
            cell = ws.cell(row=row_num, column=col_i, value=val)
            apply_style(cell, style)
            # Числовой формат для денежных значений
            if col_i in (5, 6) and isinstance(val, float):
                cell.number_format = '#,##0.00'

    # ── Итоговая строка ────────────────────────────────────────────────────
    total_row = row_start + len(items)
    ws.row_dimensions[total_row].height = 18
    ws.merge_cells(f"A{total_row}:E{total_row}")
    total_label = ws[f"A{total_row}"]
    total_label.value = "ИТОГО:"
    apply_style(total_label, STYLE_TOTAL)
    total_label.alignment = Alignment(horizontal="right", vertical="center")

    total_cell = ws.cell(row=total_row, column=6, value=round(total_sum, 2))
    apply_style(total_cell, STYLE_TOTAL)
    total_cell.number_format = '#,##0.00'

    # ── Подписи ────────────────────────────────────────────────────────────
    sign_row = total_row + 2
    ws.row_dimensions[sign_row].height = 22
    ws.merge_cells(f"A{sign_row}:C{sign_row}")
    ws[f"A{sign_row}"].value = "Отпуск разрешил: _______________"
    apply_style(ws[f"A{sign_row}"], {"font": Font(name="Arial", size=9),
                                      "alignment": Alignment(horizontal="left")})
    ws.merge_cells(f"D{sign_row}:F{sign_row}")
    ws[f"D{sign_row}"].value = "Получил: _______________"
    apply_style(ws[f"D{sign_row}"], {"font": Font(name="Arial", size=9),
                                      "alignment": Alignment(horizontal="left")})


# ──────────────────────────────────────────────────────────────────────────────
# Лист 2: Плоские данные
# ──────────────────────────────────────────────────────────────────────────────

FLAT_COLS = [
    ("№", "num"),
    ("Наименование", "name"),
    ("Ед. изм.", "unit"),
    ("Количество", "qty"),
    ("Цена, руб.", "price"),
    ("Сумма, руб.", "total"),
]

def build_data_sheet(ws, data: dict):
    """Плоский лист для машинной обработки."""
    ws.sheet_view.showGridLines = True

    # Заголовки
    for col_i, (col_name, _) in enumerate(FLAT_COLS, start=1):
        cell = ws.cell(row=1, column=col_i, value=col_name)
        apply_style(cell, {
            "font":      Font(name="Arial", bold=True, size=10),
            "alignment": Alignment(horizontal="center"),
            "fill":      PatternFill("solid", fgColor="D9E1F2"),
            "border":    border(left=THIN, right=THIN, top=THIN, bottom=THIN),
        })
        ws.column_dimensions[get_column_letter(col_i)].width = 20

    # Данные
    for row_i, item in enumerate(data["items"], start=2):
        for col_i, (_, key) in enumerate(FLAT_COLS, start=1):
            val = item.get(key, "")
            if key in ("qty", "price", "total"):
                val = to_num(val) or ""
            cell = ws.cell(row=row_i, column=col_i, value=val)
            if isinstance(val, float) and key in ("price", "total"):
                cell.number_format = '#,##0.00'


# ──────────────────────────────────────────────────────────────────────────────
# Главная функция экспорта
# ──────────────────────────────────────────────────────────────────────────────

def export_to_excel(data: dict, output_path: str) -> str:
    """
    Создаёт Excel файл с двумя листами.

    Аргументы:
      data        — {"header": {...}, "items": [...]}
      output_path — путь для сохранения .xlsx файла

    Возвращает: абсолютный путь к созданному файлу.
    """
    wb = Workbook()

    # Лист 1: оформленная накладная
    ws1 = wb.active
    ws1.title = "Накладная"
    build_nakладная_sheet(ws1, data)

    # Лист 2: плоские данные
    ws2 = wb.create_sheet("Данные")
    build_data_sheet(ws2, data)

    wb.save(output_path)
    print(f"\n  Excel сохранён: {output_path}")
    return output_path


if __name__ == "__main__":
    import sys
    sys.path.insert(0, ".")
    from pdf_processor import process_pdf
    from table_parser import parse_nakладная

    pdf = sys.argv[1] if len(sys.argv) > 1 else "document.pdf"
    out = sys.argv[2] if len(sys.argv) > 2 else "nakладная.xlsx"

    proc = process_pdf(pdf)
    data = parse_nakладная(proc["pages"], pdf_path=pdf)
    export_to_excel(data, out)
    print("Готово!")
