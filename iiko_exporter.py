"""
iiko_exporter.py — Экспорт накладной в форматы совместимые с iiko.

Поддерживаемые форматы:
  1. Excel-шаблон iiko (для ручного импорта через iiko BackOffice)
  2. XML-формат InvoiceDocument (для автоматического импорта через iiko API)

iiko Excel-импорт накладных:
  Путь: iiko BackOffice → Склад → Накладные → Импорт из файла Excel
  Требуемые колонки:
    - Наименование         (обязательно)
    - Единица измерения    (обязательно)
    - Количество           (обязательно)
    - Цена без НДС         (обязательно)
    - Ставка НДС %         (для расчёта суммы с НДС)
    - Сумма без НДС        (расчётная)

iiko XML-импорт:
  Путь: iiko BackOffice → Файл → Импорт → Накладная XML
  Формат: InvoiceDocument (стандартный XML iiko)
"""

from openpyxl import Workbook
from openpyxl.styles import Font, Alignment, Border, Side, PatternFill
from openpyxl.utils import get_column_letter
from datetime import datetime
import xml.etree.ElementTree as ET
from xml.dom import minidom


# ──────────────────────────────────────────────────────────────────────────────
# Утилиты
# ──────────────────────────────────────────────────────────────────────────────

THIN = Side(style="thin")
MED  = Side(style="medium")

def border(*args):
    sides = {"left": THIN, "right": THIN, "top": THIN, "bottom": THIN}
    return Border(**sides)

def apply(cell, font=None, alignment=None, fill=None, border=None, fmt=None):
    if font:      cell.font      = font
    if alignment: cell.alignment = alignment
    if fill:      cell.fill      = fill
    if border:    cell.border    = border
    if fmt:       cell.number_format = fmt

def to_float(val) -> float:
    try:    return float(val) if val else 0.0
    except: return 0.0


# ──────────────────────────────────────────────────────────────────────────────
# Формат 1: Excel-шаблон для iiko BackOffice
# ──────────────────────────────────────────────────────────────────────────────

# Колонки iiko Excel-импорта накладных
IIKO_COLUMNS = [
    ("Наименование",        "name",    30, "left"),   # Название товара в iiko
    ("Единица\nизмерения",  "unit",    10, "center"), # Ед.изм. как в iiko
    ("Количество",          "qty",     12, "right"),  # Кол-во прихода
    ("Цена без НДС",        "price",   14, "right"),  # Цена за единицу
    ("Ставка НДС, %",       "vat_rate", 12, "center"),# Ставка НДС (0/10/20)
    ("Сумма без НДС",       "sum_no_vat", 14, "right"),# Сумма без НДС
    ("Сумма НДС",           "vat_sum",  12, "right"), # Сумма НДС
    ("Сумма с НДС",         "total",    14, "right"), # Итоговая сумма
]

def export_iiko_excel(data: dict, output_path: str,
                      supplier: str = "",
                      warehouse: str = "Основной склад",
                      vat_rate: float = 20.0) -> str:
    """
    Создаёт Excel файл в формате iiko-импорта накладных.

    Аргументы:
      data         — результат parse_nakладная()
      output_path  — путь для сохранения файла
      supplier     — наименование поставщика (если не заполнено в шапке)
      warehouse    — склад назначения в iiko
      vat_rate     — ставка НДС по умолчанию (%)

    Возвращает путь к файлу.
    """
    wb = Workbook()
    ws = wb.active
    ws.title = "iiko_import"
    ws.sheet_view.showGridLines = False

    header  = data["header"]
    items   = data["items"]

    sup  = supplier or header.get("supplier") or "Поставщик"
    date = header.get("date") or datetime.now().strftime("%d.%m.%Y")
    num  = header.get("number") or ""

    # ── Шапка документа ───────────────────────────────────────────────────
    BOLD14 = Font(name="Arial", bold=True, size=14)
    BOLD10 = Font(name="Arial", bold=True, size=10)
    REG9   = Font(name="Arial", size=9)
    HEAD_FILL = PatternFill("solid", fgColor="1F497D")
    HEAD_FONT = Font(name="Arial", bold=True, size=9, color="FFFFFF")
    CENTER = Alignment(horizontal="center", vertical="center")
    LEFT   = Alignment(horizontal="left",   vertical="center")
    RIGHT  = Alignment(horizontal="right",  vertical="center")

    ws.merge_cells("A1:H1")
    ws["A1"].value = "ИМПОРТ НАКЛАДНОЙ — iiko BackOffice"
    ws["A1"].font  = BOLD14
    ws["A1"].alignment = CENTER
    ws.row_dimensions[1].height = 28

    # Мета-поля для iiko
    meta = [
        ("Поставщик:",     sup),
        ("Склад:",         warehouse),
        ("№ накладной:",   num),
        ("Дата накладной:", date),
        ("Договор №:",     header.get("contract_num", "")),
        ("НДС по умолч.:", f"{int(vat_rate)}%"),
    ]
    for row_i, (key, val) in enumerate(meta, start=2):
        ws.row_dimensions[row_i].height = 16
        ws[f"A{row_i}"].value = key
        ws[f"A{row_i}"].font  = BOLD10
        ws[f"A{row_i}"].alignment = LEFT
        ws.merge_cells(f"B{row_i}:D{row_i}")
        ws[f"B{row_i}"].value = val
        ws[f"B{row_i}"].font  = REG9
        ws[f"B{row_i}"].alignment = LEFT

    # Пустая строка-разделитель
    sep_row = len(meta) + 2
    ws.row_dimensions[sep_row].height = 8

    # ── Заголовок таблицы ─────────────────────────────────────────────────
    head_row = sep_row + 1
    ws.row_dimensions[head_row].height = 36

    for col_i, (col_name, _, col_w, _) in enumerate(IIKO_COLUMNS, start=1):
        col_letter = get_column_letter(col_i)
        ws.column_dimensions[col_letter].width = col_w
        cell = ws.cell(row=head_row, column=col_i, value=col_name)
        cell.font      = HEAD_FONT
        cell.fill      = HEAD_FILL
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border    = border()

    # ── Строки товаров ────────────────────────────────────────────────────
    data_start = head_row + 1
    total_no_vat = 0.0
    total_vat    = 0.0
    total_with   = 0.0

    ZEBRA = PatternFill("solid", fgColor="F5F5F5")

    for row_i, item in enumerate(items, start=data_start):
        ws.row_dimensions[row_i].height = 15

        qty   = to_float(item.get("qty"))
        price = to_float(item.get("price"))
        total = to_float(item.get("total"))

        # Если сумма есть — считаем цену из неё (или наоборот)
        if not total and qty and price:
            total = round(qty * price, 2)
        elif not price and qty and total:
            price = round(total / qty, 4) if qty else 0.0

        # НДС
        sum_no_vat = round(total / (1 + vat_rate / 100), 2) if total else 0.0
        vat_sum    = round(total - sum_no_vat, 2)

        total_no_vat += sum_no_vat
        total_vat    += vat_sum
        total_with   += total

        row_vals = [
            item.get("name", ""),
            item.get("unit", ""),
            qty   if qty   else "",
            price if price else "",
            int(vat_rate),
            sum_no_vat if sum_no_vat else "",
            vat_sum    if vat_sum    else "",
            total      if total      else "",
        ]
        aligns = [LEFT, CENTER, RIGHT, RIGHT, CENTER, RIGHT, RIGHT, RIGHT]
        zebra = ZEBRA if row_i % 2 == 0 else None

        for col_i, (val, align) in enumerate(zip(row_vals, aligns), start=1):
            cell = ws.cell(row=row_i, column=col_i, value=val)
            cell.font      = REG9
            cell.alignment = align
            cell.border    = border()
            if zebra: cell.fill = zebra
            if col_i in (3, 4, 6, 7, 8) and isinstance(val, float):
                cell.number_format = '#,##0.00'

    # ── Итого ──────────────────────────────────────────────────────────────
    total_row = data_start + len(items)
    ws.row_dimensions[total_row].height = 18
    TOTAL_FONT = Font(name="Arial", bold=True, size=10)
    TOTAL_FILL = PatternFill("solid", fgColor="FFF2CC")

    ws.merge_cells(f"A{total_row}:E{total_row}")
    ws[f"A{total_row}"].value = "ИТОГО:"
    ws[f"A{total_row}"].font  = TOTAL_FONT
    ws[f"A{total_row}"].alignment = RIGHT

    for col_i, val in enumerate([total_no_vat, total_vat, total_with], start=6):
        cell = ws.cell(row=total_row, column=col_i, value=round(val, 2))
        cell.font          = TOTAL_FONT
        cell.fill          = TOTAL_FILL
        cell.alignment     = RIGHT
        cell.border        = border()
        cell.number_format = '#,##0.00'

    wb.save(output_path)
    print(f"  iiko Excel сохранён: {output_path}")
    return output_path


# ──────────────────────────────────────────────────────────────────────────────
# Формат 2: XML для iiko API / импорта
# ──────────────────────────────────────────────────────────────────────────────

def export_iiko_xml(data: dict, output_path: str,
                    supplier_id: str = "supplier-001",
                    store_id:    str = "store-001",
                    vat_rate:    float = 20.0) -> str:
    """
    Создаёт XML файл в формате InvoiceDocument для iiko.

    Структура:
      <document>
        <documentNumber>...</documentNumber>
        <dateIncoming>...</dateIncoming>
        <supplier>...</supplier>
        <defaultStore>...</defaultStore>
        <items>
          <item>
            <product>...</product>
            <unit>...</unit>
            <amount>...</amount>
            <price>...</price>
            <priceWithoutVat>...</priceWithoutVat>
            <vatPercent>...</vatPercent>
            <sum>...</sum>
            <vatSum>...</vatSum>
          </item>
        </items>
      </document>
    """
    header = data["header"]
    items  = data["items"]

    root = ET.Element("document")
    root.set("xmlns:xsi", "http://www.w3.org/2001/XMLSchema-instance")

    def sub(parent, tag, text=""):
        el = ET.SubElement(parent, tag)
        el.text = str(text) if text is not None else ""
        return el

    sub(root, "documentNumber", header.get("number") or "")
    sub(root, "dateIncoming",   header.get("date")   or datetime.now().strftime("%d.%m.%Y"))
    sub(root, "supplier",       header.get("supplier") or supplier_id)
    sub(root, "defaultStore",   store_id)
    sub(root, "comment",        f"Импорт из PDF. Договор №{header.get('contract_num','')}")

    items_el = ET.SubElement(root, "items")

    for item in items:
        qty   = to_float(item.get("qty"))
        price = to_float(item.get("price"))
        total = to_float(item.get("total"))

        if not total and qty and price:
            total = round(qty * price, 2)

        price_no_vat = round(price / (1 + vat_rate / 100), 4) if price else 0.0
        sum_no_vat   = round(total / (1 + vat_rate / 100), 2)  if total else 0.0
        vat_sum      = round(total - sum_no_vat, 2)

        item_el = ET.SubElement(items_el, "item")
        sub(item_el, "product",        item.get("name", "").strip())
        sub(item_el, "unit",           item.get("unit", "").strip())
        sub(item_el, "amount",         f"{qty:.4f}"          if qty   else "0.0000")
        sub(item_el, "price",          f"{price:.4f}"        if price else "0.0000")
        sub(item_el, "priceWithoutVat",f"{price_no_vat:.4f}")
        sub(item_el, "vatPercent",     f"{int(vat_rate)}")
        sub(item_el, "sum",            f"{total:.2f}"        if total else "0.00")
        sub(item_el, "vatSum",         f"{vat_sum:.2f}")
        sub(item_el, "sumWithoutVat",  f"{sum_no_vat:.2f}")

    # Красивое форматирование XML
    raw_xml  = ET.tostring(root, encoding="unicode")
    pretty   = minidom.parseString(raw_xml).toprettyxml(indent="  ", encoding="utf-8")

    with open(output_path, "wb") as f:
        f.write(pretty)

    print(f"  iiko XML сохранён: {output_path}")
    return output_path


# ──────────────────────────────────────────────────────────────────────────────
# Тест
# ──────────────────────────────────────────────────────────────────────────────

if __name__ == "__main__":
    import sys
    sys.path.insert(0, ".")
    from pdf_processor import process_pdf
    from table_parser import parse_nakладная

    pdf = sys.argv[1] if len(sys.argv) > 1 else "document.pdf"

    proc = process_pdf(pdf)
    data = parse_nakладная(proc["pages"], pdf_path=pdf)

    export_iiko_excel(data, "iiko_import.xlsx",
                      warehouse="Основной склад", vat_rate=20.0)
    export_iiko_xml(data, "iiko_import.xml",
                    store_id="store-001", vat_rate=20.0)
    print("\nГотово!")
