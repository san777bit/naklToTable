"""
table_parser.py — Парсинг структуры накладной ТОРГ-12 из текста/PDF.

Накладная имеет 2-страничную структуру:
  Страница 1: шапка + таблица [№, Наименование, Ед.изм., Количество]
  Страница 2: продолжение [Цена (руб, коп), Сумма (руб, коп)]

Алгоритм:
  1. Шапка — regex по ключевым словам
  2. Стр.1 — парсинг позиций в layout-тексте
  3. Стр.2 — парсинг через pdfminer с точными x-координатами
  4. Объединение по индексу строки
"""

import re
from pathlib import Path


# ──────────────────────────────────────────────────────────────────────────────
# Парсинг шапки накладной
# ──────────────────────────────────────────────────────────────────────────────

def parse_header(page1_text: str) -> dict:
    """Извлекает метаданные из шапки накладной."""
    header = {
        "doc_type":      "НАКЛАДНАЯ",
        "number":        "",
        "date":          "",
        "supplier":      "",
        "recipient":     "",
        "contract_num":  "",
        "contract_date": "",
        "proxy_num":     "",
    }
    lines = page1_text.splitlines()
    for i, line in enumerate(lines):
        s = line.strip()
        # Номер накладной
        m = re.search(r'НАКЛАДНАЯ\s+№\s*([^\s_"]+)', s, re.IGNORECASE)
        if m and m.group(1) not in ('____', '__'):
            header["number"] = m.group(1)
        # Дата накладной
        m = re.search(r'от\s+"?(\d+)"?\s+([\w]+)\s+(\d{4})', s)
        if m:
            header["date"] = f'{m.group(1)} {m.group(2)} {m.group(3)}'
        # Грузоотправитель
        if "Грузоотправитель" in s:
            val = s.split(":", 1)[-1].strip()
            if not val and i + 1 < len(lines):
                val = lines[i + 1].strip()
            if val:
                header["supplier"] = val
        # Грузополучатель
        if "Грузополучатель" in s:
            val = s.split(":", 1)[-1].strip()
            if not val and i + 1 < len(lines):
                val = lines[i + 1].strip()
            if val:
                header["recipient"] = val
        # Договор
        m = re.search(r'Договор\s+№\s*([^\s_"]+)', s)
        if m and '_' not in m.group(1):
            header["contract_num"] = m.group(1)

    return header


# ──────────────────────────────────────────────────────────────────────────────
# Парсинг строк таблицы — страница 1
# ──────────────────────────────────────────────────────────────────────────────

SKIP_RE = re.compile(
    r"(Наименование|товарно.материальных|ценностей|Ед\.\s*изм|Количество|"
    r"№\s*п|п/п|НАКЛАДНАЯ|Грузо|Договор|Доверенность|Всего|На сумму|"
    r"НДС|Отпуск|Отпустил|Получил|должность|подпись|прописью|М\.П|расшифровка)",
    re.IGNORECASE
)

def parse_page1_rows(page1_text: str) -> list:
    """
    Парсит позиции товаров со страницы 1 из layout-текста.
    Колонки: Наименование | Ед.изм. | Количество
    Boundary ~position 55 (ед.изм.) и ~72 (кол-во).
    """
    lines = page1_text.splitlines()
    rows = []
    in_table = False

    # Динамически определяем позиции колонок из заголовка
    unit_pos  = 55
    qty_pos   = 72

    for line in lines:
        s = line.strip()
        # Начало таблицы
        if "Наименование" in line and ("Ед" in line or "изм" in line):
            in_table = True
            idx_u = line.find("Ед")
            idx_q = line.find("Количество")
            if idx_u > 0: unit_pos = idx_u
            if idx_q > 0: qty_pos  = idx_q
            continue
        # Конец таблицы
        if in_table and re.search(r'(Всего отпущено|На сумму|Отпуск разрешил)', line):
            break
        if not in_table:
            continue
        if not s or SKIP_RE.search(s) or re.match(r'^[\s_\-=]+$', s):
            continue

        name_part = line[:unit_pos].strip()
        rest      = line[unit_pos:]
        unit_part = rest[:qty_pos - unit_pos].strip() if rest else ""
        qty_part  = rest[qty_pos - unit_pos:].strip()  if len(rest) > qty_pos - unit_pos else ""

        unit_clean = re.sub(r'\s+', '', unit_part)
        qty_nums   = re.findall(r'\d+', qty_part)
        qty_clean  = qty_nums[0] if qty_nums else ""

        if name_part:
            rows.append({"name": name_part, "unit": unit_clean, "qty": qty_clean})

    return rows


# ──────────────────────────────────────────────────────────────────────────────
# Парсинг стр.2 через pdfminer с координатами (Цена/Сумма)
# ──────────────────────────────────────────────────────────────────────────────

def parse_page2_pdfminer(pdf_path: str) -> list:
    """
    Использует pdfminer для извлечения данных стр.2 с точными координатами.
    Разделяет Цену (левая колонка) и Сумму (правая колонка) по x-координатам.
    Возвращает: [{"price_rub", "price_kop", "sum_rub", "sum_kop"}, ...]
    """
    try:
        from pdfminer.high_level import extract_pages
        from pdfminer.layout import LTTextBox, LTTextLine
    except ImportError:
        print("  [предупреждение] pdfminer не найден, используем текстовый парсер")
        return []

    # Находим заголовки колонок чтобы определить границу Цена/Сумма
    page_elements = []  # [(y, x, text), ...]
    цена_x   = None
    сумма_x  = None

    page_num = 0
    for page_layout in extract_pages(str(pdf_path)):
        page_num += 1
        if page_num != 2:
            continue
        page_h = page_layout.height

        for element in page_layout:
            if not hasattr(element, '__iter__'):
                continue
            for line in element:
                if not hasattr(line, 'get_text'):
                    continue
                text = line.get_text().strip()
                if not text:
                    continue
                x0, y0 = line.x0, line.y0
                # Определяем позицию заголовков колонок
                if "Цена" in text and цена_x is None:
                    цена_x = x0
                if "Сумма" in text and сумма_x is None:
                    сумма_x = x0
                page_elements.append((round(y0), round(x0), text))
        break  # обрабатываем только стр.2

    if цена_x is None or сумма_x is None:
        # Fallback: используем эвристику
        цена_x  = 75
        сумма_x = 146

    # Граница между Цена и Сумма (середина заголовков)
    split_x = (цена_x + сумма_x) / 2 + 30  # +30 т.к. данные правее заголовков

    # Группируем элементы по строкам (близкий y = одна строка)
    # Исключаем служебные строки (шапка таблицы, итоги, подписи)
    service_re = re.compile(
        r'(Цена|Сумма|руб\.|коп\.|рублей|расшифровка|подпись|_{3,}|\()',
        re.IGNORECASE
    )

    rows_by_y = {}
    for y, x, text in page_elements:
        if service_re.search(text):
            continue
        if not any(c.isdigit() for c in text):
            continue
        # Округляем y до ближайших 8px (допуск между строками)
        y_key = round(y / 8) * 8
        if y_key not in rows_by_y:
            rows_by_y[y_key] = []
        rows_by_y[y_key].append((x, text))

    # Сортируем строки по убыванию y (сверху вниз)
    sorted_rows = sorted(rows_by_y.items(), key=lambda kv: kv[0], reverse=True)

    result = []
    for y_key, cells in sorted_rows:
        price_nums = []
        sum_nums   = []
        for x, text in cells:
            nums = re.findall(r'\d+', text)
            if x < split_x:
                price_nums.extend(nums)
            else:
                sum_nums.extend(nums)

        price_rub = price_nums[0] if len(price_nums) > 0 else ""
        price_kop = price_nums[1] if len(price_nums) > 1 else ""
        sum_rub   = sum_nums[0]   if len(sum_nums)   > 0 else ""
        sum_kop   = sum_nums[1]   if len(sum_nums)   > 1 else ""

        result.append({
            "price_rub": price_rub,
            "price_kop": price_kop,
            "sum_rub":   sum_rub,
            "sum_kop":   sum_kop,
        })

    return result


def parse_page2_text_fallback(page2_text: str) -> list:
    """
    Запасной текстовый парсер стр.2 (если pdfminer недоступен).
    Извлекает числа из каждой строки и назначает их в цена/сумма по порядку.
    """
    lines = page2_text.splitlines()
    result = []
    in_table = False

    for line in lines:
        if re.search(r'(Цена|руб\.?\s*коп)', line, re.IGNORECASE):
            in_table = True
            continue
        if not in_table:
            continue
        s = line.strip()
        if not s or re.match(r'^[\s_\-=]+$', s):
            continue
        if re.search(r'(рублей|расшифровка|подпись)', s):
            break
        # Собираем все числа строки и их позиции
        matches = [(m.start(), m.group()) for m in re.finditer(r'\d+', line)]
        if not matches:
            continue
        # Середина строки — разделитель Цена/Сумма
        mid = len(line) // 2
        price_nums = [v for pos, v in matches if pos < mid]
        sum_nums   = [v for pos, v in matches if pos >= mid]
        result.append({
            "price_rub": price_nums[0] if len(price_nums) > 0 else "",
            "price_kop": price_nums[1] if len(price_nums) > 1 else "",
            "sum_rub":   sum_nums[0]   if len(sum_nums)   > 0 else "",
            "sum_kop":   sum_nums[1]   if len(sum_nums)   > 1 else "",
        })
    return result


# ──────────────────────────────────────────────────────────────────────────────
# Объединение данных страниц
# ──────────────────────────────────────────────────────────────────────────────

def safe_float(rub_str: str, kop_str: str) -> str:
    """Преобразует рубли+копейки в десятичное число."""
    try:
        r = float(rub_str) if rub_str else 0.0
        k = float(kop_str) if kop_str else 0.0
        val = round(r + k / 100, 2)
        return str(val) if (r or k) else ""
    except ValueError:
        return ""


def merge_rows(page1_rows: list, page2_values: list) -> list:
    """Объединяет строки стр.1 и числа стр.2 по индексу."""
    max_len = max(len(page1_rows), len(page2_values))
    merged  = []
    for i in range(max_len):
        row = {"num": i + 1}
        row.update(page1_rows[i]   if i < len(page1_rows)   else {"name": "", "unit": "", "qty": ""})
        row.update(page2_values[i] if i < len(page2_values) else {"price_rub": "", "price_kop": "", "sum_rub": "", "sum_kop": ""})
        row["price"] = safe_float(row.get("price_rub", ""), row.get("price_kop", ""))
        row["total"] = safe_float(row.get("sum_rub",   ""), row.get("sum_kop",   ""))
        merged.append(row)
    return merged


# ──────────────────────────────────────────────────────────────────────────────
# Главная функция
# ──────────────────────────────────────────────────────────────────────────────

def parse_nakладная(pages: list, pdf_path: str = None) -> dict:
    """
    Парсит накладную из текстовых страниц.
    pdf_path используется для точного парсинга стр.2 через pdfminer.
    """
    page1 = pages[0] if len(pages) > 0 else ""
    page2 = pages[1] if len(pages) > 1 else ""

    print("\n  Парсинг шапки накладной...")
    header = parse_header(page1)

    print("  Парсинг строк таблицы (стр.1: наименование/ед.изм./кол-во)...")
    page1_rows = parse_page1_rows(page1)
    print(f"    Найдено позиций: {len(page1_rows)}")

    print("  Парсинг числовых данных (стр.2: цена/сумма)...")
    if pdf_path:
        page2_values = parse_page2_pdfminer(pdf_path)
    else:
        page2_values = parse_page2_text_fallback(page2)
    print(f"    Найдено строк с ценами: {len(page2_values)}")

    print("  Объединение данных страниц...")
    items = merge_rows(page1_rows, page2_values)
    print(f"    Итого позиций: {len(items)}")

    return {"header": header, "items": items}


# ──────────────────────────────────────────────────────────────────────────────
# CLI тест
# ──────────────────────────────────────────────────────────────────────────────

if __name__ == "__main__":
    import sys
    sys.path.insert(0, ".")
    from pdf_processor import process_pdf

    pdf_path = sys.argv[1] if len(sys.argv) > 1 else "document.pdf"
    proc = process_pdf(pdf_path)
    data = parse_nakладная(proc["pages"], pdf_path=pdf_path)

    print("\n=== ШАПКА ===")
    for k, v in data["header"].items():
        if v: print(f"  {k}: {v}")

    print(f"\n=== ПОЗИЦИИ ({len(data['items'])}) ===")
    print(f"  {'№':>3}  {'Наименование':<22} {'Ед':>4} {'Кол-во':>7} {'Цена':>10} {'Сумма':>10}")
    print("  " + "─" * 62)
    for it in data["items"]:
        print(f"  {it['num']:>3}  {it.get('name','')[:22]:<22} "
              f"{it.get('unit',''):>4} {it.get('qty',''):>7} "
              f"{it.get('price',''):>10} {it.get('total',''):>10}")
