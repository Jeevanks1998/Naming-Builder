"""Append one generated row to the output workbook. Creates it with headers if missing.
The input workbooks are never opened for writing."""
from pathlib import Path
from openpyxl import Workbook, load_workbook

from .settings import OUTPUT_SHEET as SHEET


def append_row(output_path: Path, headers: list[str], values: dict) -> int:
    """Append values (keyed by header) and return the new row number."""
    output_path.parent.mkdir(parents=True, exist_ok=True)
    if output_path.exists():
        wb = load_workbook(output_path)
        ws = wb[SHEET] if SHEET in wb.sheetnames else wb.create_sheet(SHEET)
    else:
        wb = Workbook()
        ws = wb.active
        ws.title = SHEET
    if ws.max_row == 1 and ws["A1"].value is None:
        for i, h in enumerate(headers, start=1):  # first save writes the header row in row 1
            ws.cell(row=1, column=i, value=h)
    ws.append([values.get(h, "") for h in headers])
    row_number = ws.max_row
    wb.save(output_path)
    wb.close()
    return row_number
