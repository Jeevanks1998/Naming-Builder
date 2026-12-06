"""Reads the category configuration from the MAIN workbook (naming builder). Read-only.

A category sheet is any sheet with a 'Field Order' row in column A.
From it we read:
  - the field grid below that row (field name, display label, required, dictionary source, level)
  - the level formulas (rows whose column-A label contains 'Level <n>') and their argument tokens
Nothing is hard-coded to sheet names or column letters: headers are matched by text.
"""
import re
from pathlib import Path

from openpyxl import load_workbook

LEVEL_LABEL = re.compile(r"level\s*(\d)", re.IGNORECASE)
TOKEN = re.compile(r'"([^"]*)"|([A-Z]{1,3}\d+)')  # quoted literal or a cell reference


def _norm(v) -> str:
    return re.sub(r"\s+", " ", str(v or "")).strip().lower()


def _grid(ws, start_row: int) -> list[dict]:
    """Read the field grid: header row at start_row, field rows until the first blank row."""
    headers = {}
    for c in range(1, ws.max_column + 1):
        h = _norm(ws.cell(row=start_row, column=c).value)
        if h:
            headers[c] = h
    def key_for(h):
        if h.startswith("field name"): return "name"
        if h.startswith("display label"): return "label"
        if h.startswith("required"): return "required"       # e.g. "Required (Sample)"
        if h.startswith("dictionary source"): return "dictionary"
        if h.startswith("applies to level"): return "levels"
        if h.startswith("field order"): return "order"
        return None
    cols = {}
    for c, h in headers.items():
        k = key_for(h)
        if k and k not in cols:
            cols[k] = c
    fields = []
    r = start_row + 1
    while r <= ws.max_row:
        name = ws.cell(row=r, column=cols.get("name", 2)).value if "name" in cols else None
        if name in (None, ""):
            break
        req = _norm(ws.cell(row=r, column=cols["required"]).value) if "required" in cols else ""
        fields.append({
            "order": ws.cell(row=r, column=cols["order"]).value if "order" in cols else len(fields) + 1,
            "name": str(name).strip(),
            "label": str(ws.cell(row=r, column=cols["label"]).value or "").strip() if "label" in cols else "",
            "required": req in ("yes", "y", "true", "1"),
            "dictionary": str(ws.cell(row=r, column=cols["dictionary"]).value or "").strip() if "dictionary" in cols else "",
            "levels": [int(d) for d in re.findall(r"\d", str(ws.cell(row=r, column=cols["levels"]).value or ""))] if "levels" in cols else [],
        })
        r += 1
    return fields


def _levels(ws) -> dict[int, dict]:
    out = {}
    for r in range(1, ws.max_row + 1):
        label = ws.cell(row=r, column=1).value
        m = LEVEL_LABEL.search(str(label or ""))
        formula = ws.cell(row=r, column=2).value
        if not m or not isinstance(formula, str) or not formula.startswith("="):
            continue
        args = []
        for lit, ref in TOKEN.findall(formula):
            if lit:
                args.append({"kind": "literal", "value": lit})
            elif ref:
                args.append({"kind": "cell", "ref": ref})
        # TEXTJOIN(separator, ignore_empty, ...): the first quoted argument is the separator, not a value
        separator = args[0]["value"] if args and args[0]["kind"] == "literal" else "_"
        tokens = args[1:] if args and args[0]["kind"] == "literal" else args
        out[int(m.group(1))] = {"row": r, "label": str(label).strip(), "formula": formula,
                                "separator": separator, "tokens": tokens}
    return out


def read_categories(path: Path) -> list[dict]:
    wb = load_workbook(path, data_only=False)  # read-only use; never saved
    categories = []
    for ws in wb.worksheets:
        grid_row = None
        for r in range(1, ws.max_row + 1):
            if _norm(ws.cell(row=r, column=1).value) == "field order":
                grid_row = r
                break
        if grid_row is None:
            continue
        categories.append({
            "sheet": ws.title,
            "title": str(ws.cell(row=1, column=1).value or "").strip(),
            "fields": _grid(ws, grid_row),
            "levels": _levels(ws),
        })
    return categories
