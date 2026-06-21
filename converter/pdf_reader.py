"""
pdf_reader.py — converts a PDF to Markdown, page by page.

Uses PyMuPDF (imported as fitz).  Each non-blank page becomes a
## Page N section.  Pages are processed one at a time to avoid
loading the entire document into RAM for large files.

OCR fallback: if a page yields fewer than 50 characters of text
(i.e. it is a scanned/image page), pytesseract is used to extract
text from a rasterised image of that page.  pytesseract and Tesseract
must be installed separately for this path to work; the rest of the
app functions normally without them.
"""
import fitz  # PyMuPDF
from pathlib import Path

# Minimum character threshold below which a page is considered scanned
_OCR_THRESHOLD = 50


def _ocr_page(page, page_num: int) -> str:
    """
    Rasterise *page* and run Tesseract OCR on it.
    Returns the extracted text, or raises a clear error if the OCR
    toolchain is not available.
    """
    try:
        import shutil
        import pytesseract
        from PIL import Image
        if not shutil.which("tesseract"):
            fallback = r"C:\Program Files\Tesseract-OCR\tesseract.exe"
            if Path(fallback).exists():
                pytesseract.pytesseract.tesseract_cmd = fallback
    except ImportError:
        raise RuntimeError(
            "OCR required for this PDF but Tesseract is not installed. "
            "Install Tesseract from https://github.com/UB-Mannheim/tesseract/wiki "
            "and run: pip install pytesseract pillow"
        )

    try:
        # Render at 2× scale for better OCR accuracy
        mat  = fitz.Matrix(2, 2)
        pix  = page.get_pixmap(matrix=mat, colorspace=fitz.csRGB)
        img  = Image.frombytes("RGB", [pix.width, pix.height], pix.samples)
        text = pytesseract.image_to_string(img, lang="eng")
        return text.strip()
    except pytesseract.pytesseract.TesseractNotFoundError:
        raise RuntimeError(
            "OCR required for this PDF but Tesseract is not installed. "
            "Install Tesseract from https://github.com/UB-Mannheim/tesseract/wiki "
            "and run: pip install pytesseract pillow"
        )


def _iter_pages(file_path: str):
    """
    Generator: yield (page_num, text, ocr_used) for each page that
    produces extractable content.  Blank pages (no text via either
    path) are silently skipped.
    """
    with fitz.open(file_path) as doc:
        for page_num, page in enumerate(doc, start=1):
            text = page.get_text("text").strip()

            if len(text) >= _OCR_THRESHOLD:
                # Normal text page — PyMuPDF path
                yield page_num, text, False
            else:
                # Likely a scanned/image page — attempt OCR
                ocr_text = _ocr_page(page, page_num)
                if ocr_text:
                    yield page_num, ocr_text, True
                # If OCR also returns nothing, skip the page silently


def pdf_to_md(file_path: str) -> str:
    """Return a Markdown string for the given PDF file."""
    parts: list[str] = []

    for page_num, text, ocr_used in _iter_pages(file_path):
        if ocr_used:
            header = f"<!-- OCR extracted: page {page_num} -->\n## Page {page_num}"
        else:
            header = f"## Page {page_num}"
        parts.append(f"{header}\n\n{text}")

    if not parts:
        return "_This PDF appears to contain no extractable text._\n"

    return "\n\n---\n\n".join(parts) + "\n"
