"""Multi-file / multi-project Simple Mode workbook builder.

Combines multiple uploaded Excel workbooks and AI-extracted PDF/image tables into
one downloadable .xlsx workbook. The original uploads are never modified.
"""
from __future__ import annotations

import io
import math
import re
from copy import copy
from datetime import date, datetime, time, timedelta
from io import BytesIO
from pathlib import Path
from typing import Any

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.utils.exceptions import IllegalCharacterError

from pdf_excel_editor import _ensure_xlsx_bytes, _sanitize_formula

MAX_BATCH_FILES = 20
MAX_BATCH_PDF_PAGES = 300
MAX_PLAN_ROWS = 20000
MAX_PLAN_COLS = 100
MAX_COPY_ROWS = 20000
MAX_COPY_COLS = 100
MAX_CELL_CHARS = 32000
MAX_CELL_STYLE_COPIES = 20000

_ILLEGAL_XML = re.compile(r"[\x00-\x08\x0b\x0c\x0e-\x1f]")
_INVALID_SHEET_CHARS = re.compile(r"[\[\]\*\?:/\\]")

_THIN = Side(style="thin", color="B0B0B0")
_BORDER = Border(left=_THIN, right=_THIN, top=_THIN, bottom=_THIN)
_HEADER_FONT = Font(bold=True, size=11)
_TITLE_FONT = Font(bold=True, size=13)
_HEADER_FILL = PatternFill("solid", fgColor="DCE6F1")
_SUMMARY_HEADER_FILL = PatternFill("solid", fgColor="1E3A8A")


def _clean_text(value: Any) -> str:
    text = str(value if value is not None else "")
    text = _ILLEGAL_XML.sub("", text)
    return text[:MAX_CELL_CHARS]


def sanitize_sheet_name(name: Any, used: set[str]) -> str:
    base = _clean_text(name).strip().strip("'")
    base = _INVALID_SHEET_CHARS.sub(" ", base)
    base = re.sub(r"\s+", " ", base).strip() or "Sheet"
    base = base[:31]
    candidate = base
    suffix_no = 2
    while candidate.lower() in used:
        suffix = f" ({suffix_no})"
        candidate = base[: 31 - len(suffix)] + suffix
        suffix_no += 1
    used.add(candidate.lower())
    return candidate


def _plan_value(value: Any) -> Any:
    if value is None:
        return None
    if isinstance(value, bool):
        return value
    if isinstance(value, (int, float)):
        if isinstance(value, float) and (math.isnan(value) or math.isinf(value)):
            return None
        return value
    if isinstance(value, (datetime, date, time)):
        return value.isoformat()
    if isinstance(value, timedelta):
        return str(value)
    return _clean_text(value)


def _write_plan_cell(cell, value: Any) -> None:
    value = _plan_value(value)
    if value is None or value == "":
        return
    if isinstance(value, str) and value.startswith("="):
        ok, _ = _sanitize_formula(value)
        if ok and len(value) <= 8192:
            cell.value = value
            return
        cell.value = value
        cell.data_type = "s"
        return
    try:
        cell.value = value
    except IllegalCharacterError:
        cell.value = _clean_text(value)


def normalize_batch_plan(parsed: Any, default_name: str = "Extracted Data") -> dict[str, Any]:
    """Validate and normalize one AI JSON plan chunk into sheet plans."""
    if isinstance(parsed, list):
        parsed = {"sheets": parsed}
    if not isinstance(parsed, dict):
        raise ValueError("AI plan must be a JSON object")

    raw_sheets = parsed.get("sheets")
    if not isinstance(raw_sheets, list):
        raw_sheets = parsed.get("projects")
    if not isinstance(raw_sheets, list):
        raw_sheets = parsed.get("tables")
    if not isinstance(raw_sheets, list):
        raw_sheets = []

    sheets: list[dict[str, Any]] = []
    for raw in raw_sheets[:60]:
        if not isinstance(raw, dict):
            continue
        rows_raw = raw.get("rows", raw.get("data", []))
        if not isinstance(rows_raw, list):
            rows_raw = []
        headers_raw = raw.get("headers", raw.get("columns", []))
        if isinstance(headers_raw, dict):
            headers = [str(v) for v in headers_raw.values()]
        elif isinstance(headers_raw, list):
            headers = [_clean_text(v) for v in headers_raw if v not in (None, "")]
        else:
            headers = []

        if rows_raw and all(isinstance(r, dict) for r in rows_raw):
            if not headers:
                for row_obj in rows_raw:
                    for key in row_obj.keys():
                        key_text = _clean_text(key)
                        if key_text and key_text not in headers:
                            headers.append(key_text)
            rows = [[row_obj.get(h, row_obj.get(str(h), "")) for h in headers] for row_obj in rows_raw]
        else:
            rows = []
            width = 0
            for row_raw in rows_raw:
                if isinstance(row_raw, (list, tuple)):
                    row_vals = [_plan_value(v) for v in row_raw]
                else:
                    row_vals = [_plan_value(row_raw)]
                row_vals = row_vals[:MAX_PLAN_COLS]
                width = max(width, len(row_vals))
                rows.append(row_vals)
            if not headers and width:
                headers = [f"Column {i + 1}" for i in range(width)]
            if headers:
                width = max(width, len(headers))
                rows = [r + [None] * (width - len(r)) for r in rows]

        headers = headers[:MAX_PLAN_COLS]
        rows = rows[:MAX_PLAN_ROWS]
        if not headers and not rows:
            continue
        sheets.append({
            "name": _clean_text(raw.get("name") or raw.get("sheet") or raw.get("title") or default_name).strip() or default_name,
            "title": _clean_text(raw.get("title") or raw.get("name") or "").strip(),
            "headers": headers,
            "rows": rows,
            "notes": _clean_text(raw.get("notes") or ""),
        })

    unresolved: list[dict[str, Any]] = []
    raw_unresolved = parsed.get("unresolved")
    if isinstance(raw_unresolved, list):
        for item in raw_unresolved:
            if isinstance(item, dict):
                unresolved.append({
                    "source_file": _clean_text(item.get("source_file") or ""),
                    "source_page": item.get("source_page"),
                    "reason": _clean_text(item.get("reason") or item.get("description") or item),
                })
            elif item:
                unresolved.append({"source_file": "", "source_page": None, "reason": _clean_text(item)})

    return {
        "sheets": sheets,
        "summary_en": _clean_text(parsed.get("summary_en") or ""),
        "summary_ta": _clean_text(parsed.get("summary_ta") or ""),
        "unresolved": unresolved,
    }


def _write_plan_sheet(wb, plan: dict[str, Any], used_names: set[str]) -> dict[str, Any]:
    sheet_name = sanitize_sheet_name(plan.get("name") or "Sheet", used_names)
    ws = wb.create_sheet(sheet_name)
    headers = list(plan.get("headers") or [])
    rows = list(plan.get("rows") or [])
    width = max([len(headers)] + [len(r) for r in rows]) if rows or headers else 0
    width = max(1, min(width, MAX_PLAN_COLS))
    title = _clean_text(plan.get("title") or "").strip()
    current_row = 1
    if title:
        title_cell = ws.cell(1, 1, title)
        title_cell.font = _TITLE_FONT
        title_cell.alignment = Alignment(vertical="center")
        if width > 1:
            ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=width)
        ws.row_dimensions[1].height = 24
        current_row = 2
    header_row = None
    if headers:
        header_row = current_row
        for col_idx in range(1, width + 1):
            cell = ws.cell(current_row, col_idx, headers[col_idx - 1] if col_idx <= len(headers) else "")
            cell.font = _HEADER_FONT
            cell.fill = _HEADER_FILL
            cell.border = _BORDER
            cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        current_row += 1

    data_rows_written = 0
    for row_vals in rows:
        for col_idx in range(1, width + 1):
            cell = ws.cell(current_row, col_idx)
            _write_plan_cell(cell, row_vals[col_idx - 1] if col_idx <= len(row_vals) else None)
            cell.border = _BORDER
            if col_idx == 1:
                cell.alignment = Alignment(vertical="top")
        current_row += 1
        data_rows_written += 1

    for col_idx in range(1, width + 1):
        longest = 10
        for row_idx in range(1, current_row):
            value = ws.cell(row_idx, col_idx).value
            if value is None:
                continue
            text = str(value)
            if text.startswith("="):
                continue
            longest = max(longest, min(55, len(text) + 2))
        ws.column_dimensions[get_column_letter(col_idx)].width = min(55, max(11, longest))
    if header_row:
        ws.freeze_panes = f"A{header_row + 1}"
        if data_rows_written:
            ws.auto_filter.ref = f"A{header_row}:{get_column_letter(width)}{current_row - 1}"
    ws.sheet_view.showGridLines = False
    ws.page_setup.orientation = "landscape"
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True

    note = _clean_text(plan.get("notes") or "").strip()
    if note:
        note_row = current_row + 1
        note_cell = ws.cell(note_row, 1, f"Note: {note}")
        note_cell.alignment = Alignment(wrap_text=True, vertical="top")
        if width > 1:
            ws.merge_cells(start_row=note_row, start_column=1, end_row=note_row, end_column=width)
        ws.row_dimensions[note_row].height = min(120, max(24, 15 * math.ceil(len(note) / 120) + 8))

    return {
        "sheet": sheet_name,
        "source": plan.get("source_file") or "",
        "rows": data_rows_written,
        "columns": width,
        "notes": note,
    }


def _copy_excel_workbook(wb, raw: bytes, filename: str, used_names: set[str], warnings: list[str]) -> list[dict[str, Any]]:
    results: list[dict[str, Any]] = []
    try:
        xlsx_bytes = _ensure_xlsx_bytes(raw, filename)
        src_wb = openpyxl.load_workbook(BytesIO(xlsx_bytes), data_only=False)
    except Exception as exc:
        warnings.append(f"{filename}: could not be read as Excel ({type(exc).__name__}: {exc})")
        return results
    stem = Path(filename or "Workbook").stem or "Workbook"
    try:
        for src_ws in src_wb.worksheets:
            base_name = f"{stem} - {src_ws.title}"
            target_name = sanitize_sheet_name(base_name, used_names)
            ws = wb.create_sheet(target_name)
            max_row = min(src_ws.max_row or 1, MAX_COPY_ROWS)
            max_col = min(src_ws.max_column or 1, MAX_COPY_COLS)
            truncated = (src_ws.max_row or 0) > MAX_COPY_ROWS or (src_ws.max_column or 0) > MAX_COPY_COLS
            if truncated:
                warnings.append(
                    f"{filename} → '{src_ws.title}': copied first {max_row} rows × {max_col} columns; "
                    "remaining cells were not included."
                )
            styled = 0
            for r_idx in range(1, max_row + 1):
                for c_idx in range(1, max_col + 1):
                    src_cell = src_ws.cell(r_idx, c_idx)
                    value = src_cell.value
                    if value is None:
                        continue
                    target = ws.cell(r_idx, c_idx)
                    target.value = value
                    if isinstance(value, str) and value.startswith("="):
                        target.value = value
                    if styled < MAX_CELL_STYLE_COPIES:
                        try:
                            target.font = copy(src_cell.font)
                            target.fill = copy(src_cell.fill)
                            target.border = copy(src_cell.border)
                            target.alignment = copy(src_cell.alignment)
                            target.number_format = src_cell.number_format
                            styled += 1
                        except Exception:
                            pass
            for rng in list(src_ws.merged_cells.ranges)[:5000]:
                if rng.max_row <= max_row and rng.max_column <= max_col:
                    try:
                        ws.merge_cells(str(rng))
                    except Exception:
                        pass
            for col_letter, dim in src_ws.column_dimensions.items():
                if dim.width and ws.column_dimensions[col_letter]:
                    ws.column_dimensions[col_letter].width = min(max(dim.width, 8), 80)
            if src_ws.freeze_panes and max_row > 1:
                try:
                    ws.freeze_panes = src_ws.freeze_panes
                except Exception:
                    pass
            try:
                ws.page_setup.orientation = src_ws.page_setup.orientation or "landscape"
                ws.page_setup.fitToWidth = src_ws.page_setup.fitToWidth or 1
                ws.page_setup.fitToHeight = src_ws.page_setup.fitToHeight or 0
                ws.sheet_properties.pageSetUpPr.fitToPage = True
                if src_ws.print_area:
                    ws.print_area = src_ws.print_area
            except Exception:
                pass
            results.append({
                "source": filename,
                "source_sheet": src_ws.title,
                "sheet": target_name,
                "rows": max(0, (src_ws.max_row or 0)),
                "columns": max(0, (src_ws.max_column or 0)),
                "notes": "Copied from uploaded Excel; original workbook unchanged." + (" Truncated copy." if truncated else ""),
                "truncated": truncated,
            })
    finally:
        try:
            src_wb.close()
        except Exception:
            pass
    return results


def build_batch_workbook(
    *,
    excel_files: list[dict[str, Any]],
    plan_sheets: list[dict[str, Any]],
    media_manifest: list[dict[str, Any]],
    summary_en: str = "",
    summary_ta: str = "",
    warnings: list[str] | None = None,
    unresolved: list[dict[str, Any]] | None = None,
    provider_label: str = "Multi-file Batch",
    instruction: str = "",
) -> tuple[bytes, str, dict[str, Any]]:
    """Build and verify a combined workbook for multi-file Simple Mode."""
    warnings = list(warnings or [])
    unresolved = list(unresolved or [])
    wb = openpyxl.Workbook()
    summary_ws = wb.active
    summary_ws.title = "Summary"
    used_names = {"summary"}

    excel_stats: list[dict[str, Any]] = []
    for item in excel_files:
        excel_stats.extend(_copy_excel_workbook(wb, item["raw"], item["name"], used_names, warnings))

    sheet_stats: list[dict[str, Any]] = []
    for plan in plan_sheets:
        if not isinstance(plan, dict):
            continue
        stats = _write_plan_sheet(wb, plan, used_names)
        stats["source"] = plan.get("source_file") or stats.get("source") or ""
        sheet_stats.append(stats)

    if len(wb.sheetnames) == 1:
        _write_plan_sheet(wb, {
            "name": "Data",
            "title": "No extractable rows were returned; review notes in Summary",
            "headers": ["Source File", "Note"],
            "rows": [["", "No data rows available. Check attachments and instruction."]],
            "notes": "",
        }, used_names)

    # Summary sheet content
    summary_ws["A1"] = "M-Book Multi-Project Batch Output"
    summary_ws["A1"].font = Font(bold=True, size=14, color="FFFFFF")
    summary_ws["A1"].fill = _SUMMARY_HEADER_FILL
    summary_ws["A1"].alignment = Alignment(vertical="center")
    summary_ws.merge_cells("A1:G1")
    summary_ws.row_dimensions[1].height = 26
    summary_ws["A2"] = f"Generated: {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}"
    summary_ws["A3"] = f"Provider / Engine: {provider_label}"
    summary_ws["A4"] = f"Instruction: {_clean_text(instruction or '(none)')[:500]}"
    summary_ws["A4"].alignment = Alignment(wrap_text=True, vertical="top")
    summary_ws.merge_cells("A4:G4")
    summary_ws.row_dimensions[4].height = 30

    row_idx = 6
    summary_ws.cell(row_idx, 1, "INPUT FILES").font = Font(bold=True, size=12)
    row_idx += 1
    for col_idx, title in enumerate(("File", "Type", "Details", "Output Sheet(s)"), 1):
        cell = summary_ws.cell(row_idx, col_idx, title)
        cell.font = _HEADER_FONT
        cell.fill = _HEADER_FILL
        cell.border = _BORDER
    row_idx += 1
    excel_by_file: dict[str, list[dict[str, Any]]] = {}
    for st in excel_stats:
        excel_by_file.setdefault(st["source"], []).append(st)
    for item in excel_files:
        stats = excel_by_file.get(item["name"], [])
        sheets_text = ", ".join(s["sheet"] for s in stats) or "(not readable)"
        summary_ws.cell(row_idx, 1, _clean_text(item["name"])).border = _BORDER
        summary_ws.cell(row_idx, 2, "Excel").border = _BORDER
        summary_ws.cell(row_idx, 3, f"{len(stats)} sheet(s) copied with values/formulas").border = _BORDER
        summary_ws.cell(row_idx, 4, _clean_text(sheets_text)).border = _BORDER
        row_idx += 1
    for item in media_manifest:
        sheets_for_file = [s["sheet"] for s in sheet_stats if s.get("source") == item.get("name")]
        summary_ws.cell(row_idx, 1, _clean_text(item.get("name", ""))).border = _BORDER
        summary_ws.cell(row_idx, 2, _clean_text(item.get("type", "Media"))).border = _BORDER
        summary_ws.cell(row_idx, 3, _clean_text(item.get("details", ""))).border = _BORDER
        summary_ws.cell(row_idx, 4, _clean_text(", ".join(sheets_for_file) or item.get("status", ""))).border = _BORDER
        row_idx += 1

    row_idx += 1
    summary_ws.cell(row_idx, 1, "OUTPUT SHEETS").font = Font(bold=True, size=12)
    row_idx += 1
    for col_idx, title in enumerate(("Sheet", "Source", "Data Rows", "Columns", "Notes"), 1):
        cell = summary_ws.cell(row_idx, col_idx, title)
        cell.font = _HEADER_FONT
        cell.fill = _HEADER_FILL
        cell.border = _BORDER
    row_idx += 1
    all_output_stats = excel_stats + sheet_stats
    for st in all_output_stats:
        summary_ws.cell(row_idx, 1, st["sheet"]).border = _BORDER
        summary_ws.cell(row_idx, 2, _clean_text(st.get("source", ""))).border = _BORDER
        summary_ws.cell(row_idx, 3, st.get("rows", 0)).border = _BORDER
        summary_ws.cell(row_idx, 4, st.get("columns", 0)).border = _BORDER
        summary_ws.cell(row_idx, 5, _clean_text(st.get("notes", ""))).border = _BORDER
        row_idx += 1

    row_idx += 1
    if summary_en or summary_ta:
        summary_ws.cell(row_idx, 1, "SUMMARY (ENGLISH)").font = Font(bold=True, size=12)
        row_idx += 1
        cell = summary_ws.cell(row_idx, 1, _clean_text(summary_en))
        cell.alignment = Alignment(wrap_text=True, vertical="top")
        summary_ws.merge_cells(start_row=row_idx, start_column=1, end_row=row_idx, end_column=5)
        summary_ws.row_dimensions[row_idx].height = min(180, max(24, 15 * math.ceil(len(summary_en) / 120) + 8))
        row_idx += 2
        summary_ws.cell(row_idx, 1, "SUMMARY (TAMIL)").font = Font(bold=True, size=12)
        row_idx += 1
        cell = summary_ws.cell(row_idx, 1, _clean_text(summary_ta))
        cell.alignment = Alignment(wrap_text=True, vertical="top")
        summary_ws.merge_cells(start_row=row_idx, start_column=1, end_row=row_idx, end_column=5)
        summary_ws.row_dimensions[row_idx].height = min(180, max(24, 15 * math.ceil(len(summary_ta) / 120) + 8))
        row_idx += 2

    if warnings:
        summary_ws.cell(row_idx, 1, "WARNINGS / FALLBACKS").font = Font(bold=True, size=12)
        row_idx += 1
        for warning in warnings[:200]:
            cell = summary_ws.cell(row_idx, 1, f"• {_clean_text(warning)}")
            cell.alignment = Alignment(wrap_text=True, vertical="top")
            summary_ws.merge_cells(start_row=row_idx, start_column=1, end_row=row_idx, end_column=5)
            summary_ws.row_dimensions[row_idx].height = min(80, max(22, 15 * math.ceil(len(str(warning)) / 120) + 8))
            row_idx += 1
        row_idx += 1

    if unresolved:
        summary_ws.cell(row_idx, 1, "NEEDS REVIEW / UNRESOLVED").font = Font(bold=True, size=12)
        row_idx += 1
        summary_ws.cell(row_idx, 1, "Source File").font = _HEADER_FONT
        summary_ws.cell(row_idx, 2, "Page").font = _HEADER_FONT
        summary_ws.cell(row_idx, 3, "Reason").font = _HEADER_FONT
        row_idx += 1
        for item in unresolved[:500]:
            summary_ws.cell(row_idx, 1, _clean_text(item.get("source_file", ""))).border = _BORDER
            summary_ws.cell(row_idx, 2, _clean_text(item.get("source_page", ""))).border = _BORDER
            reason_cell = summary_ws.cell(row_idx, 3, _clean_text(item.get("reason", "")))
            reason_cell.border = _BORDER
            reason_cell.alignment = Alignment(wrap_text=True, vertical="top")
            summary_ws.merge_cells(start_row=row_idx, start_column=3, end_row=row_idx, end_column=5)
            row_idx += 1

    for col, width in {"A": 30, "B": 18, "C": 30, "D": 28, "E": 36, "F": 16, "G": 16}.items():
        summary_ws.column_dimensions[col].width = width
    summary_ws.sheet_view.showGridLines = False
    summary_ws.page_setup.orientation = "landscape"
    summary_ws.page_setup.fitToWidth = 1

    buf = BytesIO()
    wb.save(buf)
    out_bytes = buf.getvalue()
    verify_wb = openpyxl.load_workbook(BytesIO(out_bytes), data_only=False)
    try:
        if len(verify_wb.sheetnames) < 2:
            raise ValueError("Combined workbook has no data sheets")
        for st in all_output_stats:
            if st["sheet"] not in verify_wb.sheetnames:
                raise ValueError(f"Missing output sheet: {st['sheet']}")
    finally:
        verify_wb.close()

    filename = f"DRAFT_MultiProject_{datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx"
    stats = {
        "sheets": [st["sheet"] for st in all_output_stats],
        "sheet_details": all_output_stats,
        "total_data_rows": sum(int(st.get("rows", 0) or 0) for st in sheet_stats),
        "excel_files": len(excel_files),
        "media_files": len(media_manifest),
        "warnings": warnings,
        "unresolved_count": len(unresolved),
    }
    return out_bytes, filename, stats


def text_sheet_plan(filename: str, text_pages: list[tuple[int, str]], reason_prefix: str = "") -> dict[str, Any]:
    stem = Path(filename or "Document").stem or "Document"
    rows = [[page_no, _clean_text(text)] for page_no, text in text_pages]
    if not rows:
        rows = [[filename, reason_prefix or "No selectable text in this PDF (scanned pages require vision AI)."]]
        return {
            "name": f"{stem} (PDF)",
            "title": f"PDF: {filename}",
            "headers": ["Source File", "Note"],
            "rows": rows,
            "source_file": filename,
        }
    return {
        "name": f"{stem} (PDF Text)",
        "title": f"PDF Text: {filename}",
        "headers": ["Page", "Extracted Text"],
        "rows": rows,
        "source_file": filename,
    }


def note_sheet_plan(filename: str, kind: str, note: str) -> dict[str, Any]:
    stem = Path(filename or "Attachment").stem or "Attachment"
    return {
        "name": f"{stem} ({kind})",
        "title": f"{kind}: {filename}",
        "headers": ["Source File", "Status / Note"],
        "rows": [[filename, note]],
        "source_file": filename,
    }
