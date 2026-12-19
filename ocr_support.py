import io
import os
from typing import Optional

from PIL import Image

try:
    import pytesseract
except ImportError:
    pytesseract = None

try:
    import pypdfium2
except ImportError:
    pypdfium2 = None


_TESSERACT_CMD = os.getenv("TESSERACT_CMD", "").strip()
if pytesseract is not None and _TESSERACT_CMD:
    pytesseract.pytesseract.tesseract_cmd = _TESSERACT_CMD


def ocr_available() -> bool:
    return pytesseract is not None


def extract_text_from_image(image: Image.Image) -> str:
    if pytesseract is None:
        return ""
    try:
        working = image.convert("L")
        text = pytesseract.image_to_string(working, config="--psm 6")
        return (text or "").strip()
    except Exception:
        return ""


def extract_text_from_image_path(file_path: str) -> str:
    try:
        image = Image.open(file_path)
        return extract_text_from_image(image)
    except Exception:
        return ""


def extract_text_from_pdf_path(file_path: str, max_pages: int = 12) -> str:
    if pytesseract is None or pypdfium2 is None:
        return ""
    try:
        document = pypdfium2.PdfDocument(file_path)
        page_count = min(len(document), max_pages)
        parts = []
        for page_index in range(page_count):
            page = document[page_index]
            bitmap = page.render(scale=1.5)
            pil_image = bitmap.to_pil()
            text = extract_text_from_image(pil_image)
            if text:
                parts.append(f"--- OCR Page {page_index + 1} ---\n{text}")
        return "\n\n".join(parts).strip()
    except Exception:
        return ""


def extract_text_from_pdf_bytes(file_bytes: bytes, max_pages: int = 12) -> str:
    if pytesseract is None or pypdfium2 is None:
        return ""
    try:
        document = pypdfium2.PdfDocument(io.BytesIO(file_bytes))
        page_count = min(len(document), max_pages)
        parts = []
        for page_index in range(page_count):
            page = document[page_index]
            bitmap = page.render(scale=1.5)
            pil_image = bitmap.to_pil()
            text = extract_text_from_image(pil_image)
            if text:
                parts.append(f"--- OCR Page {page_index + 1} ---\n{text}")
        return "\n\n".join(parts).strip()
    except Exception:
        return ""


def render_pdf_pages_from_path(file_path: str, max_pages: int = 6, scale: float = 1.5) -> list[Image.Image]:
    if pypdfium2 is None:
        return []
    try:
        document = pypdfium2.PdfDocument(file_path)
        pages = []
        for page_index in range(min(len(document), max_pages)):
            page = document[page_index]
            bitmap = page.render(scale=scale)
            pages.append(bitmap.to_pil())
        return pages
    except Exception:
        return []


def render_pdf_pages_from_bytes(file_bytes: bytes, max_pages: int = 6, scale: float = 1.5) -> list[Image.Image]:
    if pypdfium2 is None:
        return []
    try:
        document = pypdfium2.PdfDocument(io.BytesIO(file_bytes))
        pages = []
        for page_index in range(min(len(document), max_pages)):
            page = document[page_index]
            bitmap = page.render(scale=scale)
            pages.append(bitmap.to_pil())
        return pages
    except Exception:
        return []


def tile_image_into_quadrants(img: Image.Image) -> list[tuple[str, Image.Image]]:
    """Split a PIL image into 4 quadrant tiles for high-detail AI scanning."""
    w, h = img.size
    mx, my = w // 2, h // 2
    return [
        ("top-left",     img.crop((0,  0,  mx, my))),
        ("top-right",    img.crop((mx, 0,  w,  my))),
        ("bottom-left",  img.crop((0,  my, mx, h ))),
        ("bottom-right", img.crop((mx, my, w,  h ))),
    ]
