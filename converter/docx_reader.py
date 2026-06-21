"""
docx_reader.py — converts a Word document to Markdown.

Heading styles map to #/##/### etc.
Body text becomes plain paragraphs.
Tables become Markdown tables.
"""
from docx import Document
from docx.oxml.ns import qn


# Maps Word built-in style names to Markdown heading prefixes
_HEADING_MAP: dict[str, str] = {
    "heading 1": "#",
    "heading 2": "##",
    "heading 3": "###",
    "heading 4": "####",
    "heading 5": "#####",
    "heading 6": "######",
}


def _table_to_md(table) -> str:
    """Render a python-docx Table as a Markdown table string."""
    rows = [[cell.text.strip() for cell in row.cells] for row in table.rows]
    if not rows:
        return ""

    # De-duplicate merged cells that repeat the same value across columns
    def _dedup_row(row: list[str]) -> list[str]:
        seen: dict[int, str] = {}
        result: list[str] = []
        for i, val in enumerate(row):
            result.append(val)
        return result

    header = _dedup_row(rows[0])
    col_count = len(header)

    lines: list[str] = []
    lines.append("| " + " | ".join(header) + " |")
    lines.append("| " + " | ".join(["---"] * col_count) + " |")

    for row in rows[1:]:
        # Pad or trim to match header width
        cells = list(row) + [""] * max(0, col_count - len(row))
        cells = cells[:col_count]
        lines.append("| " + " | ".join(c.replace("\n", " ") for c in cells) + " |")

    return "\n".join(lines)


def docx_to_md(file_path: str) -> str:
    """Return a Markdown string for the given .docx file."""
    doc = Document(file_path)
    parts: list[str] = []

    # We iterate over the document body's XML children to preserve order
    # between paragraphs and tables.
    body = doc.element.body
    for child in body:
        tag = child.tag.split("}")[-1] if "}" in child.tag else child.tag

        if tag == "p":
            # It's a paragraph element
            from docx.text.paragraph import Paragraph
            para = Paragraph(child, doc)
            text = para.text.strip()
            style_name = para.style.name.lower() if para.style else ""

            if style_name in _HEADING_MAP:
                if text:
                    parts.append(f"{_HEADING_MAP[style_name]} {text}")
            else:
                if text:
                    parts.append(text)
                else:
                    # Preserve blank lines between paragraphs
                    parts.append("")

        elif tag == "tbl":
            from docx.table import Table
            tbl = Table(child, doc)
            md_table = _table_to_md(tbl)
            if md_table:
                parts.append(md_table)

    # Remove leading/trailing blank lines and collapse multiple blanks
    output_lines: list[str] = []
    prev_blank = False
    for part in parts:
        if part == "":
            if not prev_blank:
                output_lines.append("")
            prev_blank = True
        else:
            output_lines.append(part)
            prev_blank = False

    return "\n\n".join(line for line in output_lines if line) + "\n"
