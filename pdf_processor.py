"""
pdf_processor.py — Модуль конвертации PDF -> текст/изображения.

Автоматически определяет тип PDF:
  * Цифровой (текстовый) -> извлекает текст напрямую (быстро, точно)
  * Скан (только изображение) -> конвертирует страницы в изображения для OCR
"""

import subprocess
import sys
from pathlib import Path
from typing import Optional


def is_digital_pdf(pdf_path: str, min_chars: int = 50) -> bool:
    """True если PDF содержит встроенный текст (не скан)."""
    try:
        result = subprocess.run(
            ["pdftotext", "-l", "3", pdf_path, "-"],
            capture_output=True, encoding='utf-8', errors='replace', timeout=30
        )
        if len(result.stdout.strip()) >= min_chars:
            return True
    except (FileNotFoundError, subprocess.TimeoutExpired):
        pass
    # Запасной вариант через pdfminer
    try:
        from pdfminer.high_level import extract_text
        text = extract_text(pdf_path, maxpages=3)
        return len(text.strip()) >= min_chars
    except Exception:
        return False


def extract_text_digital(pdf_path: str) -> list:
    """Извлекает текст постранично из цифрового PDF (сохраняет -layout)."""
    pages = []
    # Узнаём кол-во страниц
    n_pages = 10
    try:
        info = subprocess.run(
            ["pdfinfo", pdf_path], capture_output=True, encoding='utf-8', errors='replace', timeout=10
        )
        for line in info.stdout.splitlines():
            if line.startswith("Pages:"):
                n_pages = int(line.split(":")[1].strip())
                break
    except Exception:
        pass

    for page_num in range(1, n_pages + 1):
        try:
            result = subprocess.run(
                ["pdftotext", "-layout", "-f", str(page_num), "-l", str(page_num),
                 pdf_path, "-"],
                capture_output=True, encoding='utf-8', errors='replace', timeout=30
            )
            text = result.stdout
            if text.strip():
                pages.append(text)
        except Exception as e:
            print(f"  [предупреждение] Стр. {page_num}: {e}")
    return pages


def pdf_to_images(pdf_path: str, dpi: int = 300, output_dir: Optional[str] = None) -> list:
    """Конвертирует PDF-страницы в PNG (DPI=300 для качественного OCR)."""
    try:
        from pdf2image import convert_from_path
    except ImportError:
        sys.exit("Установите pdf2image: pip install pdf2image")

    import tempfile
    out_dir = Path(output_dir) if output_dir else Path(tempfile.mkdtemp())
    out_dir.mkdir(parents=True, exist_ok=True)

    print(f"  Конвертация PDF в изображения (DPI={dpi})...")
    images = convert_from_path(pdf_path, dpi=dpi, fmt="png", thread_count=2)
    image_paths = []
    for i, img in enumerate(images, start=1):
        img_path = str(out_dir / f"page_{i:03d}.png")
        img.save(img_path, "PNG")
        image_paths.append(img_path)
        print(f"  OK  Страница {i} -> {img_path}")
    return image_paths


def preprocess_image(image_path: str) -> str:
    """
    Предобработка изображения для улучшения OCR:
    grayscale -> denoise -> adaptive threshold -> deskew
    """
    try:
        import cv2
        import numpy as np
    except ImportError:
        return image_path

    img = cv2.imread(image_path)
    if img is None:
        return image_path

    gray = cv2.cvtColor(img, cv2.COLOR_BGR2GRAY)
    denoised = cv2.fastNlMeansDenoising(gray, h=10)
    binary = cv2.adaptiveThreshold(
        denoised, 255,
        cv2.ADAPTIVE_THRESH_GAUSSIAN_C,
        cv2.THRESH_BINARY,
        blockSize=31, C=10
    )
    # Deskew
    coords = np.column_stack(np.where(binary < 255))
    if len(coords) > 0:
        angle = cv2.minAreaRect(coords)[-1]
        if angle < -45:
            angle = 90 + angle
        if abs(angle) > 0.5:
            (h, w) = binary.shape
            M = cv2.getRotationMatrix2D((w//2, h//2), angle, 1.0)
            binary = cv2.warpAffine(binary, M, (w, h),
                                    flags=cv2.INTER_CUBIC,
                                    borderMode=cv2.BORDER_REPLICATE)
    out_path = image_path.replace(".png", "_proc.png")
    cv2.imwrite(out_path, binary)
    return out_path


def process_pdf(pdf_path: str, force_ocr: bool = False, ocr_dpi: int = 300) -> dict:
    """
    Главная функция модуля.
    Возвращает: {"mode": "digital"|"ocr", "pages": [...], "image_paths": [...]}
    """
    pdf_path = str(Path(pdf_path).resolve())
    print(f"\nОбработка файла: {pdf_path}")

    if not force_ocr and is_digital_pdf(pdf_path):
        print("  OK  PDF содержит текст — прямое извлечение (без OCR)")
        pages = extract_text_digital(pdf_path)
        return {"mode": "digital", "pages": pages, "image_paths": []}
    else:
        print("  PDF является сканом — запускаем OCR...")
        image_paths = pdf_to_images(pdf_path, dpi=ocr_dpi)
        processed = [preprocess_image(p) for p in image_paths]
        return {"mode": "ocr", "pages": [], "image_paths": processed}


if __name__ == "__main__":
    test_pdf = sys.argv[1] if len(sys.argv) > 1 else "document.pdf"
    result = process_pdf(test_pdf)
    print(f"\nРежим: {result['mode']}, страниц: {len(result['pages'])}")
    for i, page in enumerate(result['pages'], 1):
        print(f"\n--- Страница {i} ---\n{page[:400]}")
