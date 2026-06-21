"""
md_writer.py — writes a Markdown string to the output folder.
"""
from pathlib import Path


OUTPUT_DIR = Path(__file__).parent / "output"


def save(md_content: str, source_path: str, output_dir: Path | None = None) -> Path:
    """
    Write *md_content* to ``<output_dir>/<source_stem>.md``.

    *output_dir* defaults to the project's ``output/`` folder so that
    existing callers (the GUI) are unaffected.  Pass a different Path
    to redirect output (e.g. ``watched_output/`` from watcher.py).

    Returns the Path of the written file.
    """
    dest = output_dir if output_dir is not None else OUTPUT_DIR
    dest.mkdir(parents=True, exist_ok=True)

    stem     = Path(source_path).stem
    out_path = dest / f"{stem}.md"

    out_path.write_text(md_content, encoding="utf-8")

    size_bytes = out_path.stat().st_size
    if size_bytes > 1_048_576:  # 1 MB
        size_mb = size_bytes / 1_048_576
        print(
            f"[WARNING] output file is {size_mb:.1f}MB "
            "— may be too large for some LLM context windows."
        )

    return out_path
