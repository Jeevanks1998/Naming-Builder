"""Loads the dictionary read-only and returns its headers and rows."""
from pathlib import Path
from .excel_reader import read_table
from .settings import DICTIONARY_PATH


def load_dictionary(path: Path = DICTIONARY_PATH) -> dict:
    """Return {'headers': [...], 'rows': [...], 'missing': bool}. The layout is confirmed once the original file is inspected."""
    if not path.exists():
        return {"headers": [], "rows": [], "missing": True}
    headers, rows = read_table(path)
    return {"headers": headers, "rows": rows, "missing": False}
