"""
ocr_engine.py — OCR через Tesseract с поддержкой русского языка.

Стратегия:
  1. Tesseract с языком rus+eng (если доступен)
  2. Tesseract с eng (если rus не установлен)
  3. EasyOCR как запасной вариант
  4. PaddleOCR как финальный запасной вариант

Для установки русского языка Tesseract:
  Ubuntu/Debian: sudo apt install tesseract-ocr-rus
  Windows:       скачать rus.traineddata -> C:\Program Files\Tesseract-OCR\tessdata\
  macOS:         brew install tesseract-lang
"""

import os
import sys
import subprocess
from pathlib import Path


# ──────────────────────────────────────────────────────────────────────────────
# Определение доступных OCR движков
# ──────────────────────────────────────────────────────────────────────────────

def get_tesseract_langs() -> list:
    """Возвращает список установленных языков Tesseract."""
    try:
        result = subprocess.run(
            ["tesseract", "--list-langs"],
            capture_output=True, text=True, timeout=10
        )
        lines = result.stderr.splitlines() + result.stdout.splitlines()
        return [l.strip() for l in lines if l.strip() and not l.startswith("List")]
    except Exception:
        return []


def choose_ocr_lang() -> str:
    """Выбирает лучший доступный язык для OCR накладных."""
    langs = get_tesseract_langs()
    if "rus" in langs and "eng" in langs:
        return "rus+eng"
    elif "rus" in langs:
        return "rus"
    elif "eng" in langs:
        print("  [!] Русский язык Tesseract не найден, используем eng.")
        print("      Для лучшего качества: sudo apt install tesseract-ocr-rus")
        return "eng"
    else:
        return "eng"


def is_easyocr_available() -> bool:
    try:
        import easyocr
        return True
    except ImportError:
        return False


def is_paddleocr_available() -> bool:
    try:
        from paddleocr import PaddleOCR
        return True
    except ImportError:
        return False


# ──────────────────────────────────────────────────────────────────────────────
# OCR через Tesseract
# ──────────────────────────────────────────────────────────────────────────────

def ocr_with_tesseract(image_path: str, lang: str = None, tessdata_dir: str = None) -> str:
    """
    OCR изображения через pytesseract.
    Возвращает распознанный текст с сохранением табличной структуры (-psm 6).
    """
    try:
        import pytesseract
        from PIL import Image
    except ImportError:
        sys.exit("Установите: pip install pytesseract pillow")

    if lang is None:
        lang = choose_ocr_lang()

    custom_config = r"--oem 3 --psm 6"  # psm 6 = блок однородного текста (таблицы)

    env = {}
    if tessdata_dir:
        env["TESSDATA_PREFIX"] = tessdata_dir
    elif os.environ.get("TESSDATA_PREFIX"):
        env["TESSDATA_PREFIX"] = os.environ["TESSDATA_PREFIX"]

    if env:
        pytesseract.pytesseract.tesseract_cmd = "tesseract"
        os.environ.update(env)

    img = Image.open(image_path)
    text = pytesseract.image_to_string(img, lang=lang, config=custom_config)
    return text


def ocr_with_tesseract_tsv(image_path: str, lang: str = None) -> list:
    """
    OCR с возвратом данных в формате TSV (включает координаты каждого слова).
    Полезно для точного определения колонок таблицы.
    Возвращает список словарей с полями: text, left, top, width, height, conf.
    """
    try:
        import pytesseract
        from PIL import Image
        import pandas as pd
    except ImportError:
        return []

    if lang is None:
        lang = choose_ocr_lang()

    img = Image.open(image_path)
    custom_config = r"--oem 3 --psm 6"
    df = pytesseract.image_to_data(img, lang=lang, config=custom_config,
                                    output_type=pytesseract.Output.DATAFRAME)
    # Оставляем только значимые слова (conf > 0, текст не пустой)
    df = df[(df["conf"] > 0) & (df["text"].str.strip() != "")]
    return df.to_dict("records")


# ──────────────────────────────────────────────────────────────────────────────
# OCR через EasyOCR (запасной вариант)
# ──────────────────────────────────────────────────────────────────────────────

def ocr_with_easyocr(image_path: str) -> str:
    """OCR через EasyOCR (поддерживает русский без дополнительных установок)."""
    import easyocr
    reader = easyocr.Reader(["ru", "en"], gpu=False)
    results = reader.readtext(image_path, detail=0, paragraph=True)
    return "\n".join(results)


# ──────────────────────────────────────────────────────────────────────────────
# OCR через PaddleOCR (финальный запасной вариант)
# ──────────────────────────────────────────────────────────────────────────────

def ocr_with_paddleocr(image_path: str) -> str:
    """OCR через PaddleOCR (поддерживает русский, хорошо работает с таблицами)."""
    from paddleocr import PaddleOCR
    ocr = PaddleOCR(use_angle_cls=True, lang="ru", show_log=False)
    results = ocr.ocr(image_path, cls=True)
    lines = []
    if results and results[0]:
        for line in results[0]:
            if line and len(line) >= 2:
                lines.append(line[1][0])
    return "\n".join(lines)


# ──────────────────────────────────────────────────────────────────────────────
# Универсальная функция OCR
# ──────────────────────────────────────────────────────────────────────────────

def run_ocr(image_paths: list, preferred_engine: str = "tesseract",
            tessdata_dir: str = None) -> list:
    """
    Запускает OCR для списка изображений.

    Аргументы:
      image_paths     — список путей к изображениям
      preferred_engine — "tesseract" | "easyocr" | "paddleocr"
      tessdata_dir    — путь к папке tessdata (если нестандартный)

    Возвращает: список текстов по страницам.
    """
    results = []
    lang = choose_ocr_lang()

    print(f"\n  OCR движок: {preferred_engine.upper()}, язык: {lang}")

    for i, img_path in enumerate(image_paths, 1):
        print(f"  Распознаём страницу {i}/{len(image_paths)}: {img_path}")
        text = ""

        try:
            if preferred_engine == "tesseract":
                text = ocr_with_tesseract(img_path, lang=lang,
                                          tessdata_dir=tessdata_dir)
            elif preferred_engine == "easyocr" and is_easyocr_available():
                text = ocr_with_easyocr(img_path)
            elif preferred_engine == "paddleocr" and is_paddleocr_available():
                text = ocr_with_paddleocr(img_path)
            else:
                text = ocr_with_tesseract(img_path, lang=lang,
                                          tessdata_dir=tessdata_dir)
        except Exception as e:
            print(f"  [ошибка] {e}")
            # Авто-fallback
            if preferred_engine != "easyocr" and is_easyocr_available():
                print("  Пробуем EasyOCR...")
                try:
                    text = ocr_with_easyocr(img_path)
                except Exception as e2:
                    print(f"  [ошибка EasyOCR] {e2}")

        results.append(text)
        chars = len(text.strip())
        print(f"  OK  Извлечено символов: {chars}")

    return results


if __name__ == "__main__":
    # Быстрый тест
    test_image = sys.argv[1] if len(sys.argv) > 1 else "page_001.png"
    langs = get_tesseract_langs()
    print(f"Доступные языки Tesseract: {langs}")
    print(f"Выбранный язык: {choose_ocr_lang()}")
    if Path(test_image).exists():
        text = ocr_with_tesseract(test_image)
        print(f"\nРезультат OCR ({len(text)} символов):\n{text[:500]}")
