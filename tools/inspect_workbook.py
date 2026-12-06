"""
Inspect an Excel workbook WITHOUT changing it and WITHOUT writing cell values to the report.

For every worksheet (visible, hidden and very hidden) it reports:
  - sheet state, used size, merged ranges
  - hidden columns and hidden rows (counts and ranges)
  - Excel tables: name, range and the table's own column headers
  - filled-cell counts per column (counts only), and each formula row with its column-A label
  - each column: letter, header (row 1), hidden flag, number of formulas,
    the distinct formula patterns (row numbers replaced by #) with counts, one full example,
    other sheets the formulas refer to, and dropdown (data validation) sources
  - named ranges (workbook-level and sheet-level) with what they refer to

Cell values are NOT written. Formula text IS written, so review the report before sharing it.

Usage (on your company computer, from the folder that holds the workbooks):
    python inspect_workbook.py "naming_builder.xlsx" "dictionary.xlsx"

Writes inspection_<workbook name>.txt next to this script. The workbook is opened read-only and never saved.
"""
import re
import sys
from collections import Counter
from pathlib import Path

from openpyxl import load_workbook
from openpyxl.utils import get_column_letter

# A reference to another sheet: 'Sheet name'!A1 or Sheet1!A1 (also inside ranges)
CROSS_SHEET = re.compile(r"(?:'((?:[^']|'')+)'|([A-Za-z_][\w.]*))!")
CELL_REF = re.compile(r"(\$?)([A-Z]{1,3})(\$?)(\d+)")


def pattern_of(formula: str) -> str:
    """Replace row numbers with # so 'C5+D5' and 'C6+D6' count as the same pattern."""
    return CELL_REF.sub(lambda m: f"{m.group(1)}{m.group(2)}{m.group(3)}#", formula)


def ranges_of(ranges: list[int]) -> str:
    """Turn a list of row numbers into compact ranges, e.g. [2,3,4,9] -> '2-4, 9'."""
    if not ranges:
        return "none"
    out, start, prev = [], ranges[0], ranges[0]
    for r in ranges[1:]:
        if r == prev + 1:
            prev = r
            continue
        out.append(f"{start}-{prev}" if start != prev else str(start))
        start = prev = r
    out.append(f"{start}-{prev}" if start != prev else str(start))
    return ", ".join(out)


def describe_workbook(path: Path) -> list[str]:
    lines = [f"WORKBOOK: {path.name}", "=" * 78]
    wb = load_workbook(path, data_only=False)  # read-only use: this script never calls save()

    lines.append("Worksheets:")
    for ws in wb.worksheets:
        lines.append(f"  '{ws.title}'  state={ws.sheet_state}  used rows={ws.max_row}  used columns={ws.max_column}")
    lines.append("")

    lines.append("Named ranges (workbook level):")
    wb_names = list(wb.defined_names.values()) if hasattr(wb.defined_names, "values") else []
    if not wb_names:
        lines.append("  none")
    for dn in wb_names:
        lines.append(f"  {dn.name} -> {dn.attr_text}")
    lines.append("")

    for ws in wb.worksheets:
        lines.append("=" * 78)
        lines.append(f"SHEET '{ws.title}'  state={ws.sheet_state}")
        local_names = list(ws.defined_names.values()) if hasattr(ws, "defined_names") else []
        for dn in local_names:
            lines.append(f"  sheet-level name {dn.name} -> {dn.attr_text}")

        hidden_cols = sorted(
            [k for k, d in ws.column_dimensions.items() if d.hidden],
            key=lambda k: (len(k), k),
        )
        hidden_rows = [r for r, d in ws.row_dimensions.items() if d.hidden]
        lines.append(f"  Hidden columns: {', '.join(hidden_cols) if hidden_cols else 'none'}")
        lines.append(f"  Hidden rows: {ranges_of(sorted(hidden_rows))}")
        merged = [str(r) for r in ws.merged_cells.ranges]
        lines.append(f"  Merged ranges: {', '.join(merged[:25]) + (' ...' if len(merged) > 25 else '') if merged else 'none'}")

        lines.append("  Excel tables:")
        if not ws.tables:
            lines.append("    none")
        for name, tbl in ws.tables.items():
            ref = tbl.ref if hasattr(tbl, "ref") else tbl
            cols = [c.name for c in tbl.tableColumns] if getattr(tbl, "tableColumns", None) else []
            if not cols:  # fall back to the first row of the table range
                first_row = ws[ref.split(":")[0]:ref.split(":")[1]][0]
                cols = [str(c.value).strip() if c.value is not None else "" for c in first_row]
            lines.append(f"    {name}  range={ref}")
            lines.append(f"      headers: {' | '.join(cols) if cols else 'none'}")

        # Dropdown sources, keyed by column letter
        dv_by_col: dict[str, set[str]] = {}
        for dv in ws.data_validations.dataValidation:
            src = (dv.formula1 or "").strip()
            label = f"{src} [{dv.type}]"
            for rng in str(dv.sqref).split():
                col = "".join(ch for ch in rng.split(":")[0] if ch.isalpha())
                dv_by_col.setdefault(col, set()).add(label)

        headers = {c.column: str(c.value).strip() for c in ws[1] if c.value is not None}
        formula_cells: dict[int, list[tuple[int, str]]] = {}
        for row in ws.iter_rows(min_row=2, max_row=ws.max_row):
            for cell in row:
                v = cell.value
                if isinstance(v, str) and v.startswith("="):
                    formula_cells.setdefault(cell.column, []).append((cell.row, v))

        lines.append("")
        lines.append(f"  {'Col':<5}{'Header (row 1)':<34}{'Hidden':<8}{'Formulas':>9}")
        for col in range(1, ws.max_column + 1):
            letter = get_column_letter(col)
            header = headers.get(col, "")
            hidden = letter in hidden_cols or (ws.column_dimensions[letter].hidden if letter in ws.column_dimensions else False)
            fcells = formula_cells.get(col, [])
            if not header and not fcells and letter not in dv_by_col and not hidden:
                continue
            lines.append(f"  {letter:<5}{header[:33]:<34}{'yes' if hidden else 'no':<8}{len(fcells):>9}")
            if fcells:
                pats = Counter(pattern_of(f) for _, f in fcells)
                for pat, n in pats.most_common(5):
                    lines.append(f"      pattern x{n}: {pat[:220]}")
                first_row, first = fcells[0]
                lines.append(f"      example (row {first_row}): {first[:220]}")
                sheets_used = set()
                for _, f in fcells:
                    for m in CROSS_SHEET.finditer(f):
                        sheets_used.add(m.group(1).replace("''", "'") if m.group(1) else m.group(2))
                if sheets_used:
                    lines.append(f"      refers to other sheets: {', '.join(sorted(sheets_used))}")
            for label in sorted(dv_by_col.get(letter, [])):
                lines.append(f"      dropdown: {label[:220]}")
        # Filled-cell counts per column (counts only, no values): shows where inputs sit
        filled: dict[int, int] = {}
        for row in ws.iter_rows(min_row=2, max_row=ws.max_row):
            for cell in row:
                if cell.value not in (None, ""):
                    filled[cell.column] = filled.get(cell.column, 0) + 1
        filled_txt = ", ".join(f"{get_column_letter(c)}={n}" for c, n in sorted(filled.items()))
        lines.append(f"  Filled cells per column (rows 2+, counts only): {filled_txt or 'none'}")

        # Formula rows: which row each formula is on, and the text label in column A of that row
        formula_rows = sorted(
            {(r, c) for c, cells in formula_cells.items() for r, _ in cells}
        )
        if formula_rows:
            lines.append("  Formula rows (row label = column A text on that row):")
            for r, c in formula_rows[:200]:
                label = ws.cell(row=r, column=1).value
                label = str(label).strip() if isinstance(label, str) and not label.startswith("=") else ""
                cell_value = ws.cell(row=r, column=c).value
                lines.append(f"    row {r} {get_column_letter(c)}{r} label='{label[:60]}' -> {str(cell_value)[:220]}")
        # Row map, only on sheets that contain formulas (configuration sheets).
        # Shows column-A labels (field names) and which columns are filled on each row. No cell values.
        if formula_cells:
            lines.append("  Row map (column A label, filled columns; configuration sheets only):")
            for r in range(1, min(ws.max_row, 120) + 1):
                label = ws.cell(row=r, column=1).value
                label = str(label).strip() if isinstance(label, str) and not label.startswith("=") else ""
                cols = [get_column_letter(c) for c in range(2, ws.max_column + 1) if ws.cell(row=r, column=c).value not in (None, "")]
                if label or cols:
                    lines.append(f"    row {r}: '{label[:70]}'  filled: {', '.join(cols) if cols else 'none'}")
        lines.append("")
    return lines


def main(argv: list[str]) -> int:
    if not argv:
        print(__doc__)
        return 1
    here = Path(__file__).resolve().parent
    for arg in argv:
        path = Path(arg)
        if not path.exists():
            print(f"Not found: {path}")
            continue
        try:
            report = describe_workbook(path)
        except Exception as exc:
            report = [f"WORKBOOK: {path.name}", f"Could not read: {exc}"]
        out = here / f"inspection_{path.stem}.txt"
        out.write_text("\n".join(report), encoding="utf-8")
        print(f"Wrote {out}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main(sys.argv[1:]))
