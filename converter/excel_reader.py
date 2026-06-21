"""
excel_reader.py — converts an Excel workbook to Markdown.

Each sheet becomes a ## Section.  Sheet data is rendered as a
Markdown table via pandas + tabulate.
"""
import pandas as pd


def excel_to_md(file_path: str) -> str:
    """Return a Markdown string for the given .xlsx / .xls file."""
    # Read all sheets; keep NaN as empty string
    sheets: dict[str, pd.DataFrame] = pd.read_excel(
        file_path, sheet_name=None, dtype=str
    )

    parts: list[str] = []

    for sheet_name, df in sheets.items():
        # Replace NaN with empty string
        df = df.fillna("")

        section_header = f"## {sheet_name}"

        if df.empty:
            parts.append(f"{section_header}\n\n_Sheet is empty._")
            continue

        md_table = df.to_markdown(index=False, tablefmt="pipe")
        parts.append(f"{section_header}\n\n{md_table}")

    if not parts:
        return "_This workbook contains no data._\n"

    return "\n\n---\n\n".join(parts) + "\n"
