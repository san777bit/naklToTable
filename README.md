# naklToTable — PDF-накладная → Excel / iiko

Конвертирует PDF-накладные (ТОРГ-12 и аналоги) в Excel и форматы импорта **iiko BackOffice**.

Поддерживает:
- Цифровые PDF (текст извлекается напрямую, без OCR)
- Сканированные PDF (OCR через Tesseract, EasyOCR или PaddleOCR)

---

## Что получаете на выходе

| Файл | Описание |
|------|----------|
| `*_накладная.xlsx` | Оформленная накладная с шапкой и таблицей товаров |
| `*_iiko.xlsx` | Excel-шаблон для импорта в iiko BackOffice |
| `*_iiko.xml` | XML InvoiceDocument для iiko API |

---

## Установка

### 1. Клонировать репозиторий

```bash
git clone https://github.com/san777bit/naklToTable.git
cd naklToTable
```

### 2. Установить Python-зависимости

```bash
pip install -r requirements.txt
```

### 3. Установить системные зависимости

#### Poppler (нужен для конвертации PDF→изображение при OCR)

| ОС | Команда |
|----|---------|
| Ubuntu/Debian | `sudo apt install poppler-utils` |
| macOS | `brew install poppler` |
| Windows | Скачать [poppler-windows](https://github.com/oschwartz10612/poppler-windows/releases), добавить `bin/` в `PATH` |

#### Tesseract OCR (нужен только для сканированных PDF)

| ОС | Команда |
|----|---------|
| Ubuntu/Debian | `sudo apt install tesseract-ocr tesseract-ocr-rus` |
| macOS | `brew install tesseract tesseract-lang` |
| Windows | Установщик: [UB-Mannheim/tesseract](https://github.com/UB-Mannheim/tesseract/wiki) — в установщике выбрать **Russian** |

---

## Использование

### Базовый запуск

```bash
python main.py накладная.pdf
```

Результаты сохраняются в папку `iiko_output/` рядом с PDF.

### Все опции

```
python main.py <путь_к_PDF> [опции]

Опции:
  --out DIR           Папка для сохранения результатов
  --vat RATE          Ставка НДС в % (по умолчанию: 20)
  --warehouse NAME    Склад в iiko (по умолчанию: "Основной склад")
  --supplier NAME     Поставщик (если не указан в документе)
  --force-ocr         Принудительный OCR (даже для цифровых PDF)
  --ocr-engine ENG    Движок OCR: tesseract | easyocr | paddleocr
  --no-xml            Не создавать XML файл
  --no-excel          Не создавать Excel накладную
```

### Примеры

```bash
# С указанием НДС и склада
python main.py накладная.pdf --vat 20 --warehouse "Основной склад"

# Для скана с принудительным OCR через EasyOCR
python main.py скан.pdf --force-ocr --ocr-engine easyocr

# Только Excel без XML, результат в отдельную папку
python main.py накладная.pdf --out ./результаты --no-xml
```

---

## Структура проекта

```
naklToTable/
├── main.py             — точка входа, CLI
├── pdf_processor.py    — определение типа PDF, извлечение текста / конвертация в изображения
├── ocr_engine.py       — OCR через Tesseract / EasyOCR / PaddleOCR
├── table_parser.py     — парсинг шапки и таблицы накладной
├── excel_exporter.py   — экспорт в оформленный Excel
├── iiko_exporter.py    — экспорт в iiko Excel и iiko XML
└── requirements.txt    — Python-зависимости
```

---

## Импорт в iiko BackOffice

**Excel:**
`iiko BackOffice → Склад → Накладные → Импорт из файла Excel`

**XML:**
`iiko BackOffice → Файл → Импорт → Документ XML`

---

## Требования

- Python 3.9+
- pdftotext (из пакета poppler-utils) — для цифровых PDF
- Tesseract OCR с русским языком — для сканов (опционально)

## Лицензия

MIT
