"""
text_reader.py — handles plain text (.txt) and CSV (.csv) files.

.txt  → wrapped as a fenced code block (or plain text if it looks like prose)
.csv  → converted to a Markdown table via pandas
"""
from pathlib import Path
import pandas as pd


def text_to_md(file_path: str) -> str:
    """Return a Markdown string for the given .txt or .csv file."""
    ext = Path(file_path).suffix.lower()

    if ext == ".csv":
        return _csv_to_md(file_path)
    else:
        return _txt_to_md(file_path)


def _txt_to_md(file_path: str) -> str:
    """Wrap plain-text file content as-is in Markdown."""
    with open(file_path, encoding="utf-8", errors="replace") as f:
        content = f.read()

    if not content.strip():
        return "_File is empty._\n"

    # Preserve content verbatim; wrap in a code block so special characters
    # (like #, *, _) don't get misinterpreted as Markdown syntax.
    return f"```\n{content}\n```\n"


def _csv_to_md(file_path: str) -> str:
    """Convert a CSV file to a Markdown table."""
    try:
        df = pd.read_csv(file_path, dtype=str, encoding="utf-8", encoding_errors="replace")
    except Exception as exc:
        return f"_Could not parse CSV: {exc}_\n"

    if df.empty:
        return "_CSV file is empty or has no rows._\n"

    df = df.fillna("")
    return df.to_markdown(index=False, tablefmt="pipe") + "\n"
