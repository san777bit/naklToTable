#!/usr/bin/env python3
"""
╔══════════════════════════════════════════════════════════════════════╗
║          PDF-накладная → Excel + iiko (ТОРГ-12 / аналоги)          ║
╚══════════════════════════════════════════════════════════════════════╝

Использование:
  python main.py <путь_к_PDF> [опции]

Примеры:
  python main.py накладная.pdf
  python main.py накладная.pdf --out output/ --vat 20 --warehouse "Бар"
  python main.py накладная.pdf --force-ocr --ocr-engine easyocr

Опции:
  --out DIR          Папка для сохранения результатов (по умолчанию: рядом с PDF)
  --vat RATE         Ставка НДС в % (по умолчанию: 20)
  --warehouse NAME   Склад в iiko (по умолчанию: "Основной склад")
  --supplier NAME    Поставщик (если не заполнен в документе)
  --force-ocr        Принудительный OCR (даже для цифровых PDF)
  --ocr-engine ENG   Движок OCR: tesseract | easyocr | paddleocr
  --no-xml           Не создавать XML файл
  --no-excel         Не создавать Excel файл (только iiko-формат)
"""

import sys
import argparse
from pathlib import Path
from datetime import datetime


def main():
    parser = argparse.ArgumentParser(
        description="Конвертация PDF-накладной в Excel и iiko",
        formatter_class=argparse.RawDescriptionHelpFormatter,
        epilog=__doc__
    )
    parser.add_argument("pdf",             help="Путь к PDF файлу накладной")
    parser.add_argument("--out",           default=None,   help="Папка для результатов")
    parser.add_argument("--vat",           type=float, default=20.0, help="Ставка НДС %%")
    parser.add_argument("--warehouse",     default="Основной склад", help="Склад в iiko")
    parser.add_argument("--supplier",      default="",     help="Поставщик")
    parser.add_argument("--force-ocr",     action="store_true")
    parser.add_argument("--ocr-engine",    default="tesseract", choices=["tesseract", "easyocr", "paddleocr"])
    parser.add_argument("--no-xml",        action="store_true",  help="Не создавать XML")
    parser.add_argument("--no-excel",      action="store_true",  help="Не создавать Excel")
    parser.add_argument("--store-id",      default="",     help="ID склада в iiko (для XML)")

    args = parser.parse_args()

    pdf_path = Path(args.pdf).resolve()
    if not pdf_path.exists():
        print(f"Ошибка: файл не найден: {pdf_path}")
        sys.exit(1)

    # Папка для результатов
    if args.out:
        out_dir = Path(args.out)
    else:
        out_dir = pdf_path.parent / "iiko_output"
    out_dir.mkdir(parents=True, exist_ok=True)

    # Базовое имя файлов
    stem = pdf_path.stem
    ts   = datetime.now().strftime("%Y%m%d_%H%M")

    print("=" * 60)
    print("  PDF → iiko конвертер")
    print("=" * 60)
    print(f"  Файл:      {pdf_path.name}")
    print(f"  НДС:       {args.vat}%")
    print(f"  Склад:     {args.warehouse}")
    print(f"  Результаты: {out_dir}")
    print("=" * 60)

    # ── Шаг 1: Обработка PDF ──────────────────────────────────────────────
    from pdf_processor import process_pdf
    pdf_result = process_pdf(str(pdf_path), force_ocr=args.force_ocr)

    # ── Шаг 2: OCR (если нужен) ───────────────────────────────────────────
    if pdf_result["mode"] == "ocr":
        from ocr_engine import run_ocr
        pages = run_ocr(pdf_result["image_paths"],
                        preferred_engine=args.ocr_engine)
        pdf_result["pages"] = pages

    # ── Шаг 3: Парсинг накладной ──────────────────────────────────────────
    from table_parser import parse_nakладная
    data = parse_nakладная(
        pdf_result["pages"],
        pdf_path=str(pdf_path) if pdf_result["mode"] == "digital" else None
    )

    if not data["items"]:
        print("\n⚠ Позиции товаров не обнаружены. Проверьте формат документа.")
        sys.exit(1)

    print(f"\n  Обнаружено позиций: {len(data['items'])}")

    created_files = []

    # ── Шаг 4: Excel накладная ────────────────────────────────────────────
    if not args.no_excel:
        from excel_exporter import export_to_excel
        excel_path = str(out_dir / f"{stem}_накладная_{ts}.xlsx")
        export_to_excel(data, excel_path)
        created_files.append(("Накладная Excel", excel_path))

    # ── Шаг 5: iiko Excel ─────────────────────────────────────────────────
    from iiko_exporter import export_iiko_excel, export_iiko_xml

    iiko_excel_path = str(out_dir / f"{stem}_iiko_{ts}.xlsx")
    export_iiko_excel(
        data, iiko_excel_path,
        supplier=args.supplier or data["header"].get("supplier", ""),
        warehouse=args.warehouse,
        vat_rate=args.vat
    )
    created_files.append(("iiko Excel (для импорта)", iiko_excel_path))

    # ── Шаг 6: iiko XML ───────────────────────────────────────────────────
    if not args.no_xml:
        iiko_xml_path = str(out_dir / f"{stem}_iiko_{ts}.xml")
        export_iiko_xml(
            data, iiko_xml_path,
            store_id=args.store_id or "store-001",
            vat_rate=args.vat
        )
        created_files.append(("iiko XML (для API)", iiko_xml_path))

    # ── Итог ──────────────────────────────────────────────────────────────
    print("\n" + "=" * 60)
    print("  ГОТОВО! Созданные файлы:")
    print("=" * 60)
    for label, path in created_files:
        print(f"  [{label}]")
        print(f"    {path}")
    print()
    print("  Инструкция по импорту в iiko:")
    print("  1. Excel: iiko BackOffice → Склад → Накладные → Импорт Excel")
    print("  2. XML:   iiko BackOffice → Файл → Импорт → Документ XML")
    print("=" * 60)


if __name__ == "__main__":
    main()
