"""
OCR-движок: извлекает изображения из Excel-файлов (сканы) и распознаёт текст.

Поддерживает:
  - .xlsx openpyxl (встроенные изображения)
  - .xls  конвертация через PIL если возможно
"""

import os
import io
import re
import tempfile
from pathlib import Path
from typing import Optional

from PIL import Image
import pytesseract

from config import TESSERACT_CMD, TESSERACT_LANG

if TESSERACT_CMD:
    pytesseract.pytesseract.tesseract_cmd = TESSERACT_CMD

def extract_images_from_xlsx(filepath: str) -> list[Image.Image]:
    """Извлекает все изображения из .xlsx файла."""
    from openpyxl import load_workbook

    images = []
    wb = load_workbook(filepath)

    for sheet_name in wb.sheetnames:
        ws = wb[sheet_name]
        for img in ws._images:
            try:
                img_data = img._data()
                pil_img = Image.open(io.BytesIO(img_data))
                images.append(pil_img)
            except Exception as e:
                print(f"      Ошибка извлечения изображения: {e}")

    wb.close()
    return images

def extract_images_from_xls(filepath: str) -> list[Image.Image]:
    """
    Извлекает изображения из .xls файла.
    .xls хранит OLE-объекты — используем zipfile/olefile подход.
    """
    images = []

    try:
        import olefile
        if olefile.isOleFile(filepath):
            ole = olefile.OleFileIO(filepath)
            for stream in ole.listdir():
                stream_path = "/".join(stream)
                if any(ext in stream_path.lower() for ext in ["picture", "image", "pict"]):
                    try:
                        data = ole.openstream(stream).read()
                        img = Image.open(io.BytesIO(data))
                        images.append(img)
                    except Exception:
                        pass
            ole.close()
    except ImportError:
        pass

    if not images:
        try:
            import xlrd
            wb = xlrd.open_workbook(filepath, formatting_info=True)

            images = _extract_images_binary(filepath)
        except Exception:
            pass

    return images

def _extract_images_binary(filepath: str) -> list[Image.Image]:
    """
    Извлечение изображений из бинарного файла по сигнатурам.
    Ищем JPEG (FF D8 FF) и PNG (89 50 4E 47) маркеры.
    """
    images = []

    with open(filepath, "rb") as f:
        data = f.read()

    jpeg_start = b'\xff\xd8\xff'
    jpeg_end = b'\xff\xd9'
    pos = 0
    while True:
        start = data.find(jpeg_start, pos)
        if start == -1:
            break
        end = data.find(jpeg_end, start + 3)
        if end == -1:
            break
        end += 2
        img_data = data[start:end]
        if len(img_data) > 5000:
            try:
                img = Image.open(io.BytesIO(img_data))
                images.append(img)
            except Exception:
                pass
        pos = end

    png_start = b'\x89PNG\r\n\x1a\n'
    png_end = b'IEND\xaeB`\x82'
    pos = 0
    while True:
        start = data.find(png_start, pos)
        if start == -1:
            break
        end = data.find(png_end, start + 8)
        if end == -1:
            break
        end += len(png_end)
        img_data = data[start:end]
        if len(img_data) > 5000:
            try:
                img = Image.open(io.BytesIO(img_data))
                images.append(img)
            except Exception:
                pass
        pos = end

    return images

def extract_images(filepath: str) -> list[Image.Image]:
    """Универсальное извлечение изображений из Excel."""
    ext = os.path.splitext(filepath)[1].lower()
    if ext == ".xlsx":
        return extract_images_from_xlsx(filepath)
    elif ext == ".xls":
        return extract_images_from_xls(filepath)
    return []

def ocr_image(img: Image.Image, preprocess: bool = True) -> str:
    """
    Распознаёт текст на изображении.
    Предобработка: серый, контраст, бинаризация.
    """
    if preprocess:
        img = _preprocess_image(img)

    custom_config = f'--oem 3 --psm 6 -l {TESSERACT_LANG}'

    try:
        text = pytesseract.image_to_string(img, config=custom_config)
        return text.strip()
    except Exception as e:
        print(f"      OCR ошибка: {e}")
        return ""

def ocr_image_to_table(img: Image.Image) -> list[list[str]]:
    """
    Распознаёт изображение как таблицу.
    Возвращает список строк, каждая строка — список ячеек.
    """
    img = _preprocess_image(img)

    custom_config = f'--oem 3 --psm 6 -l {TESSERACT_LANG}'

    try:

        tsv_data = pytesseract.image_to_data(img, config=custom_config, output_type=pytesseract.Output.DATAFRAME)

        lines = []
        if tsv_data is not None and len(tsv_data) > 0:
            for (block, par, line), group in tsv_data.groupby(['block_num', 'par_num', 'line_num']):
                words = group[group['conf'] > 30]
                if len(words) > 0:
                    line_text = ' '.join(str(w) for w in words['text'].tolist() if str(w).strip())
                    if line_text.strip():
                        lines.append(line_text.strip())

        return lines
    except Exception as e:
        print(f"      OCR table ошибка: {e}")

        text = ocr_image(img, preprocess=False)
        return [line.strip() for line in text.split('\n') if line.strip()]

def _preprocess_image(img: Image.Image) -> Image.Image:
    """Предобработка изображения для лучшего OCR."""

    if img.mode != 'L':
        img = img.convert('L')

    width, height = img.size
    if width < 2000:
        scale = 2000 / width
        img = img.resize((int(width * scale), int(height * scale)), Image.LANCZOS)

    threshold = 140
    img = img.point(lambda x: 255 if x > threshold else 0)

    return img

def ocr_all_pages(filepath: str) -> list[str]:
    """
    Извлекает и распознаёт все страницы из файла.
    Возвращает список текстов (по одному на страницу).
    """
    print(f"   Извлечение изображений из {os.path.basename(filepath)}...")
    images = extract_images(filepath)
    print(f"   Найдено изображений: {len(images)}")

    if not images:
        print("    Изображения не найдены. Попробуем прочитать текст из ячеек...")
        return []

    texts = []
    for i, img in enumerate(images):
        print(f"      OCR страница {i+1}/{len(images)}...", end=" ", flush=True)
        text = ocr_image(img)
        print(f"({len(text)} символов)")
        texts.append(text)

    return texts
