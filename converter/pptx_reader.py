"""
pptx_reader.py — converts a PowerPoint presentation to Markdown.

Each slide becomes a ## Slide N section.
The slide title (if present) is rendered in bold.
Text frame content becomes a Markdown bullet list.
"""
from pptx import Presentation
from pptx.util import Pt


def _is_title_placeholder(shape) -> bool:
    """Return True if the shape is a title placeholder."""
    from pptx.enum.shapes import PP_PLACEHOLDER
    try:
        return shape.is_placeholder and shape.placeholder_format.idx in (0, 1)
    except Exception:
        return False


def pptx_to_md(file_path: str) -> str:
    """Return a Markdown string for the given .pptx file."""
    prs = Presentation(file_path)
    parts: list[str] = []

    for slide_num, slide in enumerate(prs.slides, start=1):
        slide_lines: list[str] = [f"## Slide {slide_num}"]

        title_text = ""
        body_bullets: list[str] = []

        for shape in slide.shapes:
            if not shape.has_text_frame:
                continue

            if _is_title_placeholder(shape):
                title_text = shape.text_frame.text.strip()
            else:
                for para in shape.text_frame.paragraphs:
                    text = para.text.strip()
                    if not text:
                        continue
                    # Determine indent level from paragraph level
                    level = para.level  # 0-based
                    indent = "  " * level
                    body_bullets.append(f"{indent}- {text}")

        if title_text:
            slide_lines.append(f"\n**{title_text}**")

        if body_bullets:
            slide_lines.append("\n" + "\n".join(body_bullets))

        parts.append("\n".join(slide_lines))

    if not parts:
        return "_This presentation contains no slides._\n"

    return "\n\n---\n\n".join(parts) + "\n"
