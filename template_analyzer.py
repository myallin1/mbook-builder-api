"""Read-only Excel template profiler for government working sheets."""
from __future__ import annotations

import json
from io import BytesIO
from pathlib import Path
from openpyxl import load_workbook


def _cell_style(cell):
    return {
        "number_format": cell.number_format,
        "font": {"name": cell.font.name, "size": cell.font.sz, "bold": cell.font.bold},
        "fill": str(cell.fill.fgColor.rgb) if cell.fill.fill_type and cell.fill.fgColor.rgb else None,
        "alignment": {"horizontal": cell.alignment.horizontal, "vertical": cell.alignment.vertical, "wrap": cell.alignment.wrap_text},
    }


def analyze_workbook(path: str | Path) -> dict:
    path = Path(path)
    wb = load_workbook(path, data_only=False, read_only=False)
    profile = {"file": path.name, "sheets": []}
    for ws in wb.worksheets:
        formulas = []
        headers = []
        for row in ws.iter_rows():
            for cell in row:
                if isinstance(cell.value, str) and cell.value.startswith("="):
                    formulas.append({"cell": cell.coordinate, "formula": cell.value})
                if cell.row <= 10 and cell.value not in (None, ""):
                    headers.append({"cell": cell.coordinate, "value": str(cell.value), "style": _cell_style(cell)})
        widths = {letter: dim.width for letter, dim in ws.column_dimensions.items() if dim.width}
        profile["sheets"].append({
            "name": ws.title,
            "dimensions": ws.calculate_dimension(),
            "freeze_panes": str(ws.freeze_panes) if ws.freeze_panes else None,
            "merged_ranges": [str(rng) for rng in ws.merged_cells.ranges],
            "column_widths": widths,
            "top_headers": headers,
            "formulas": formulas,
        })
    return profile


def analyze_workbook_bytes(raw: bytes, filename: str = "Uploaded workbook.xlsx") -> dict:
    """Return a compact, read-only layout and formula summary for an uploaded workbook."""
    wb = load_workbook(BytesIO(raw), data_only=False, read_only=False)
    sheets = []
    for ws in wb.worksheets:
        formulas = []
        headings = []
        formula_count = 0
        for row in ws.iter_rows():
            for cell in row:
                if isinstance(cell.value, str) and cell.value.startswith("="):
                    formula_count += 1
                    if len(formulas) < 12:
                        formulas.append({"cell": cell.coordinate, "formula": cell.value})
                if cell.row <= 12 and cell.value not in (None, "") and len(headings) < 80:
                    headings.append({"cell": cell.coordinate, "value": str(cell.value)[:250]})
        sheets.append({
            "name": ws.title,
            "dimensions": ws.calculate_dimension(),
            "rows": ws.max_row,
            "columns": ws.max_column,
            "freeze_panes": str(ws.freeze_panes) if ws.freeze_panes else None,
            "merged_ranges": [str(rng) for rng in list(ws.merged_cells.ranges)[:40]],
            "formula_count": formula_count,
            "formulas": formulas,
            "headings": headings,
            "column_widths": {letter: dim.width for letter, dim in ws.column_dimensions.items() if dim.width},
        })
    return {"file": filename, "sheets": sheets, "read_only_analysis": True}


if __name__ == "__main__":
    import sys
    if len(sys.argv) < 2:
        raise SystemExit("Usage: python template_analyzer.py workbook.xlsx [output.json]")
    result = analyze_workbook(sys.argv[1])
    output = Path(sys.argv[2]) if len(sys.argv) > 2 else Path(sys.argv[1]).with_suffix(".template-profile.json")
    output.write_text(json.dumps(result, indent=2, ensure_ascii=False), encoding="utf-8")
    print(output)
