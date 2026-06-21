"""
converter package — routes files to the appropriate reader.
"""
from pathlib import Path

from .pdf_reader import pdf_to_md
from .docx_reader import docx_to_md
from .excel_reader import excel_to_md
from .pptx_reader import pptx_to_md
from .text_reader import text_to_md

_DISPATCH = {
    ".pdf":  pdf_to_md,
    ".docx": docx_to_md,
    ".xlsx": excel_to_md,
    ".xls":  excel_to_md,
    ".pptx": pptx_to_md,
    ".txt":  text_to_md,
    ".csv":  text_to_md,
}

SUPPORTED_EXTENSIONS = list(_DISPATCH.keys())


def convert(file_path: str) -> str:
    """Convert *file_path* to Markdown and return the Markdown string."""
    ext = Path(file_path).suffix.lower()
    if ext not in _DISPATCH:
        raise ValueError(f"Unsupported file type: '{ext}'")
    return _DISPATCH[ext](file_path)
