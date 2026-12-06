"""Read-only access to the original workbooks. Nothing here saves or changes a file."""
from pathlib import Path
from openpyxl import load_workbook


def read_table(path: Path, sheet: str | None = None) -> tuple[list[str], list[dict]]:
    """Return (headers, rows) from one sheet. Each row is a dict keyed by header text."""
    wb = load_workbook(path, read_only=True, data_only=True)
    try:
        ws = wb[sheet] if sheet else wb.worksheets[0]
        rows_iter = ws.iter_rows(values_only=True)
        headers = [str(h).strip() if h is not None else "" for h in next(rows_iter, [])]
        rows = []
        for raw in rows_iter:
            if all(v is None or str(v).strip() == "" for v in raw):
                continue  # skip blank rows
            rows.append({h: raw[i] if i < len(raw) else None for i, h in enumerate(headers) if h})
        return [h for h in headers if h], rows
    finally:
        wb.close()


def sheet_names(path: Path) -> list[str]:
    wb = load_workbook(path, read_only=True)
    try:
        return list(wb.sheetnames)
    finally:
        wb.close()
