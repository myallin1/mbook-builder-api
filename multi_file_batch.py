"""Multi-file / multi-project Simple Mode workbook builder.

Combines multiple uploaded Excel workbooks and AI-extracted PDF/image tables into
one downloadable .xlsx workbook. The original uploads are never modified.
"""
from __future__ import annotations

import json
import math
import os
import re
import tempfile
from copy import copy
from datetime import date, datetime, time, timedelta
from io import BytesIO
from pathlib import Path
from typing import Any

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import coordinate_to_tuple, get_column_letter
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
MAX_SOURCE_INDEX_MERGED = 30
MAX_PREVIEW_ROWS = 3
MAX_PREVIEW_COLS = 20
MAX_PREVIEW_CHARS = 160
MAX_BATCH_EDITS = 2000
MAX_BATCH_CONFLICTS = 500

_CELL_REF_RE = re.compile(r"^\$?([A-Za-z]{1,3})\$?([1-9][0-9]{0,6})$")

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


def _preview_text(value: Any) -> str:
    text = _clean_text(value).replace("\n", " ").replace("\r", " ").strip()
    return text[:MAX_PREVIEW_CHARS]


def inspect_excel_index(
    raw: bytes,
    filename: str,
    file_id: str = "",
    project_id: str = "default",
) -> dict[str, Any]:
    """Build a lightweight, read-only source index entry for one Excel workbook.

    The original file is never modified; .xls is normalized through the existing
    conversion layer before inspection.
    """
    entry: dict[str, Any] = {
        "file_id": file_id,
        "project_id": project_id,
        "name": filename,
        "type": "Excel",
        "size": len(raw or b""),
        "normalization": ".xls -> .xlsx" if (filename or "").lower().endswith(".xls") else None,
        "readable": False,
        "sheets": [],
        "notes": "",
    }
    try:
        xlsx_bytes = _ensure_xlsx_bytes(raw, filename)
        wb = openpyxl.load_workbook(BytesIO(xlsx_bytes), data_only=False)
    except Exception as exc:
        entry["notes"] = f"Could not read Excel ({type(exc).__name__}: {exc})"
        return entry
    try:
        sheets: list[dict[str, Any]] = []
        for ws in wb.worksheets:
            max_row = min(ws.max_row or 0, MAX_COPY_ROWS)
            max_col = min(ws.max_column or 0, MAX_COPY_COLS)
            formulas = 0
            headers: list[str] = []
            preview: list[list[str]] = []
            header_found = False
            for row in ws.iter_rows(min_row=1, max_row=max_row, max_col=max_col, values_only=True):
                row_values = list(row)
                for val in row_values:
                    if isinstance(val, str) and val.startswith("="):
                        formulas += 1
                non_empty = any(v not in (None, "") for v in row_values)
                if not non_empty:
                    continue
                if not header_found:
                    headers = [
                        _preview_text(v) for v in row_values[:MAX_PREVIEW_COLS] if v not in (None, "")
                    ]
                    header_found = True
                elif len(preview) < MAX_PREVIEW_ROWS:
                    preview.append([_preview_text(v) if v is not None else "" for v in row_values[:MAX_PREVIEW_COLS]])
            merged_list = list(ws.merged_cells.ranges)
            sheets.append({
                "sheet": ws.title,
                "rows": max_row,
                "columns": max_col,
                "formulas": formulas,
                "merged_range_count": len(merged_list),
                "merged_ranges": [str(rng) for rng in merged_list[:MAX_SOURCE_INDEX_MERGED]],
                "print_area": str(ws.print_area or ""),
                "headers": headers,
                "preview_rows": preview,
            })
        entry["readable"] = True
        entry["sheets"] = sheets
        entry["sheet_count"] = len(sheets)
    except Exception as exc:
        entry["notes"] = f"Could not inspect Excel ({type(exc).__name__}: {exc})"
    finally:
        try:
            wb.close()
        except Exception:
            pass
    return entry


def build_batch_source_index(
    excel_items: list[dict[str, Any]],
    media_items: list[dict[str, Any]],
    project_id: str = "default",
) -> list[dict[str, Any]]:
    """Assign stable file IDs and metadata for every attachment in the batch."""
    index: list[dict[str, Any]] = []
    counter = 1
    for item in excel_items:
        file_id = f"F{counter:02d}"
        counter += 1
        item["file_id"] = file_id
        entry = inspect_excel_index(item.get("raw") or b"", item.get("name") or "Workbook.xlsx", file_id, project_id)
        index.append(entry)
    for item in media_items:
        file_id = f"F{counter:02d}"
        counter += 1
        item["file_id"] = file_id
        kind = item.get("kind", "image")
        type_label = "PDF" if kind == "pdf" else ("PDF (unreadable)" if kind == "unreadable" else "Image")
        entry: dict[str, Any] = {
            "file_id": file_id,
            "project_id": project_id,
            "name": item.get("name") or "Attachment",
            "type": type_label,
            "size": len(item.get("raw") or b""),
            "readable": kind != "unreadable",
            "notes": item.get("reason", ""),
            "pages_reviewed": [],
            "sources_used": [],
        }
        if kind == "pdf":
            entry["pages"] = int(item.get("total_pages") or 0)
            entry["text_pages"] = len(item.get("text_pages") or [])
            entry["scanned_pages"] = len(item.get("blank_pages") or [])
            entry["text_page_numbers"] = [p for p, _ in (item.get("text_pages") or [])]
            entry["scanned_page_numbers"] = list(item.get("blank_pages") or [])
        elif kind == "image":
            entry["pages"] = 1
            entry["mime"] = item.get("mime", "")
        else:
            entry["pages"] = 0
        index.append(entry)
    return index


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


def _normalize_evidence(item: Any) -> dict[str, Any]:
    if isinstance(item, dict):
        page = item.get("source_page", item.get("page"))
        return {"source_file": _clean_text(item.get("source_file") or ""), "source_page": page}
    if isinstance(item, (int, float)) and not isinstance(item, bool):
        return {"source_file": "", "source_page": item}
    return {"source_file": "", "source_page": None}


def _normalize_int_list(values: Any) -> list[int]:
    out: list[int] = []
    if isinstance(values, list):
        for value in values[:5000]:
            if isinstance(value, bool):
                continue
            if isinstance(value, int):
                out.append(value)
            elif isinstance(value, str) and value.strip().isdigit():
                out.append(int(value.strip()))
    return sorted(set(out))


def normalize_batch_plan(parsed: Any, default_name: str = "Extracted Data") -> dict[str, Any]:
    """Validate and normalize one AI JSON plan chunk into sheet/edits/conflicts."""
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
                        if str(key).strip().lower() in ("evidence", "row_evidence", "source_file", "source_page"):
                            continue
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

        row_evidence_raw = raw.get("row_evidence")
        if not isinstance(row_evidence_raw, list) and isinstance(raw.get("evidence"), list):
            row_evidence_raw = raw.get("evidence")
        row_evidence: list[dict[str, Any]] = []
        if isinstance(row_evidence_raw, list):
            row_evidence = [_normalize_evidence(e) for e in row_evidence_raw[:MAX_PLAN_ROWS]]
        sheet_evidence = raw.get("evidence") if isinstance(raw.get("evidence"), str) else raw.get("evidence_note")
        if not headers and not rows:
            continue
        sheets.append({
            "name": _clean_text(raw.get("name") or raw.get("sheet") or raw.get("title") or default_name).strip() or default_name,
            "title": _clean_text(raw.get("title") or raw.get("name") or "").strip(),
            "headers": headers,
            "rows": rows,
            "notes": _clean_text(raw.get("notes") or ""),
            "provenance": True,
            "row_evidence": row_evidence,
            "evidence": _clean_text(sheet_evidence or ""),
            "page_label": _clean_text(raw.get("page_label") or raw.get("pages") or ""),
        })

    unresolved: list[dict[str, Any]] = []
    raw_unresolved = parsed.get("unresolved")
    if isinstance(raw_unresolved, list):
        for item in raw_unresolved:
            if isinstance(item, dict):
                unresolved.append({
                    "source_file": _clean_text(item.get("source_file") or ""),
                    "source_page": item.get("source_page", item.get("page")),
                    "reason": _clean_text(item.get("reason") or item.get("description") or item),
                })
            elif item:
                unresolved.append({"source_file": "", "source_page": None, "reason": _clean_text(item)})

    conflicts: list[dict[str, Any]] = []
    raw_conflicts = parsed.get("conflicts")
    if isinstance(raw_conflicts, list):
        for item in raw_conflicts[:MAX_BATCH_CONFLICTS]:
            if isinstance(item, dict):
                values = item.get("values", item.get("value"))
                if isinstance(values, (list, dict)):
                    values = json.dumps(values, ensure_ascii=False, default=str)
                conflicts.append({
                    "source_file": _clean_text(item.get("source_file") or item.get("file") or ""),
                    "source_page": item.get("source_page", item.get("page")),
                    "sheet": _clean_text(item.get("sheet") or ""),
                    "cell": _clean_text(item.get("cell") or ""),
                    "description": _clean_text(
                        item.get("description") or item.get("reason") or item.get("conflict")
                        or item.get("message") or "Conflicting values reported by extraction engine"
                    ),
                    "values": _clean_text(values or ""),
                    "origin": "ai",
                })
            elif item:
                conflicts.append({
                    "source_file": "", "source_page": None, "sheet": "", "cell": "",
                    "description": _clean_text(item), "values": "", "origin": "ai",
                })

    edits: list[dict[str, Any]] = []
    raw_edits = parsed.get("edits")
    if isinstance(raw_edits, list):
        for item in raw_edits[:MAX_BATCH_EDITS]:
            if not isinstance(item, dict):
                continue
            edits.append({
                "source_file": _clean_text(item.get("source_file") or ""),
                "source_page": item.get("source_page", item.get("page")),
                "target_file": _clean_text(item.get("target_file") or item.get("workbook") or ""),
                "sheet": _clean_text(item.get("sheet") or ""),
                "cell": _clean_text(item.get("cell") or "").strip().upper().replace("$", ""),
                "value": item.get("value"),
                "reason": _clean_text(item.get("reason") or ""),
                "evidence": _clean_text(item.get("evidence") or ""),
                "has_value": "value" in item,
                "requires_page": False,
            })

    return {
        "sheets": sheets,
        "summary_en": _clean_text(parsed.get("summary_en") or ""),
        "summary_ta": _clean_text(parsed.get("summary_ta") or ""),
        "unresolved": unresolved,
        "conflicts": conflicts,
        "edits": edits,
        "pages_reviewed": _normalize_int_list(parsed.get("pages_reviewed")),
        "sources_used": [
            _clean_text(s) for s in parsed.get("sources_used", [])[:200] if s not in (None, "")
        ] if isinstance(parsed.get("sources_used"), list) else [],
    }


def _write_plan_sheet(wb, plan: dict[str, Any], used_names: set[str]) -> dict[str, Any]:
    sheet_name = sanitize_sheet_name(plan.get("name") or "Sheet", used_names)
    ws = wb.create_sheet(sheet_name)
    headers = [h if h is not None else "" for h in (plan.get("headers") or [])]
    rows = [list(r) for r in (plan.get("rows") or [])]

    provenance = bool(plan.get("provenance") or plan.get("row_evidence"))
    if provenance:
        lower = {str(h).strip().lower() for h in headers}
        src_col = page_col = None
        if "source file" not in lower:
            headers.append("Source File")
            src_col = len(headers)
        else:
            src_col = next((i + 1 for i, h in enumerate(headers) if str(h).strip().lower() == "source file"), None)
        if "source page" not in lower:
            headers.append("Source Page")
            page_col = len(headers)
        else:
            page_col = next((i + 1 for i, h in enumerate(headers) if str(h).strip().lower() == "source page"), None)
        evidence_rows = plan.get("row_evidence") or []
        default_src = plan.get("source_file") or ""
        default_page = plan.get("page_label") or ""
        for idx, row_vals in enumerate(rows):
            while len(row_vals) < len(headers):
                row_vals.append(None)
            ev = evidence_rows[idx] if idx < len(evidence_rows) and isinstance(evidence_rows[idx], dict) else {}
            src_val = ev.get("source_file") or default_src
            page_val = ev.get("source_page")
            if page_val in (None, ""):
                page_val = default_page
            if src_col:
                row_vals[src_col - 1] = src_val
            if page_col:
                row_vals[page_col - 1] = page_val
        rows = rows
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


def _copy_excel_workbook(wb, raw: bytes, filename: str, used_names: set[str], warnings: list[str], file_id: str = "") -> list[dict[str, Any]]:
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
            formula_count = 0
            for r_idx in range(1, max_row + 1):
                for c_idx in range(1, max_col + 1):
                    src_cell = src_ws.cell(r_idx, c_idx)
                    value = src_cell.value
                    if value is None and not src_cell.has_style:
                        continue
                    target = ws.cell(r_idx, c_idx)
                    target.value = value
                    if isinstance(value, str) and value.startswith("="):
                        target.value = value
                        formula_count += 1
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
                if rng.max_row <= max_row and rng.max_col <= max_col:
                    try:
                        ws.merge_cells(str(rng))
                    except Exception:
                        pass
            for col_letter, dim in src_ws.column_dimensions.items():
                dest = ws.column_dimensions[col_letter]
                dest.width, dest.hidden = dim.width, dim.hidden
                dest.min, dest.max = dim.min, dim.max
            for number, dim in src_ws.row_dimensions.items():
                if number <= max_row:
                    dest = ws.row_dimensions[number]
                    dest.height, dest.hidden = dim.height, dim.hidden
            if src_ws.freeze_panes and max_row > 1:
                try:
                    ws.freeze_panes = src_ws.freeze_panes
                except Exception:
                    pass
            try:
                ws.page_setup = copy(src_ws.page_setup)
                ws.page_setup.id = None
                ws.page_margins = copy(src_ws.page_margins)
                ws.print_options = copy(src_ws.print_options)
                ws.sheet_properties.pageSetUpPr = copy(src_ws.sheet_properties.pageSetUpPr)
                ws.row_breaks = copy(src_ws.row_breaks)
                ws.col_breaks = copy(src_ws.col_breaks)
                ws.HeaderFooter = copy(src_ws.HeaderFooter)
                if src_ws.print_title_rows:
                    ws.print_title_rows = src_ws.print_title_rows
                if src_ws.print_title_cols:
                    ws.print_title_cols = src_ws.print_title_cols
                if src_ws.print_area:
                    ws.print_area = [r.coord for r in src_ws._print_area.ranges]
            except Exception:
                warnings.append(f"{filename}: verify print layout for {target_name}")
            results.append({
                "file_id": file_id,
                "source": filename,
                "source_sheet": src_ws.title,
                "sheet": target_name,
                "rows": max(0, (src_ws.max_row or 0)),
                "columns": max(0, (src_ws.max_column or 0)),
                "formulas": formula_count,
                "merged_ranges": len(src_ws.merged_cells.ranges),
                "print_area": str(src_ws.print_area or ""),
                "notes": "Copied from uploaded Excel; original workbook unchanged." + (" Truncated copy." if truncated else ""),
                "truncated": truncated,
            })
    finally:
        try:
            src_wb.close()
        except Exception:
            pass
    return results


def _merged_non_anchor_map(ws) -> dict[str, str]:
    mapping: dict[str, str] = {}
    for rng in ws.merged_cells.ranges:
        anchor = rng.start_cell.coordinate
        for r in range(rng.min_row, rng.max_row + 1):
            for c in range(rng.min_col, rng.max_col + 1):
                coord = ws.cell(row=r, column=c).coordinate
                if coord != anchor:
                    mapping[coord] = anchor
    return mapping


def _apply_batch_edits(
    wb,
    excel_stats: list[dict[str, Any]],
    edits: list[dict[str, Any]],
) -> tuple[list[dict[str, Any]], list[dict[str, Any]], list[dict[str, Any]]]:
    """Validate and apply AI-proposed cell edits to copied Excel sheets only.

    Ambiguous targets, conflicting values, missing source-page evidence, merged
    non-anchor cells, unsafe formulas and existing-formula overwrites are rejected
    rather than guessed. Never modifies the original uploads.
    """
    applied: list[dict[str, Any]] = []
    rejected: list[dict[str, Any]] = []
    conflicts: list[dict[str, Any]] = []

    by_target: dict[str, list[dict[str, Any]]] = {}
    by_file_sheet: dict[tuple[str, str], dict[str, Any]] = {}
    by_file: dict[str, list[dict[str, Any]]] = {}
    for st in excel_stats:
        by_target.setdefault(str(st["sheet"]).strip().lower(), []).append(st)
        by_file_sheet[(str(st.get("source", "")).strip().lower(), str(st.get("source_sheet", "")).strip().lower())] = st
        by_file.setdefault(str(st.get("source", "")).strip().lower(), []).append(st)

    def reject(idx: int, edit: dict[str, Any], sheet_name: str, cell_ref: str, reason: str, target_file: str = "") -> None:
        rejected.append({
            "index": idx,
            "source_file": str(edit.get("source_file") or ""),
            "target_file": target_file or str(edit.get("target_file") or ""),
            "sheet": sheet_name,
            "cell": cell_ref,
            "reason": reason,
        })

    candidates: list[dict[str, Any]] = []
    for idx, edit in enumerate(edits or [], start=1):
        if not isinstance(edit, dict):
            reject(idx, {}, "", "", "Edit entry is not an object")
            continue
        sheet_in = str(edit.get("sheet") or "").strip()
        cell_ref = str(edit.get("cell") or "").strip().upper().replace("$", "")
        target_file = str(edit.get("target_file") or "").strip()
        if not edit.get("has_value", "value" in edit):
            reject(idx, edit, sheet_in, cell_ref, "Missing edit value")
            continue
        if not sheet_in or not cell_ref:
            reject(idx, edit, sheet_in, cell_ref, "Edit requires both sheet and cell")
            continue
        if not _CELL_REF_RE.match(cell_ref):
            reject(idx, edit, sheet_in, cell_ref, f"Invalid cell coordinate '{cell_ref}'")
            continue

        target_st: dict[str, Any] | None = None
        ambiguity: list[dict[str, Any]] = []
        if target_file:
            target_st = by_file_sheet.get((target_file.lower(), sheet_in.lower()))
            if target_st is None:
                matches = [st for st in by_file.get(target_file.lower(), []) if str(st["sheet"]).lower() == sheet_in.lower()]
                target_st = matches[0] if len(matches) == 1 else None
            if target_st is None:
                reject(idx, edit, sheet_in, cell_ref, "Target sheet not found in copied Excel workbooks")
                continue
        else:
            matches = by_target.get(sheet_in.lower(), [])
            if not matches:
                matches = [st for st in excel_stats if str(st.get("source_sheet", "")).strip().lower() == sheet_in.lower()]
            if len(matches) == 1:
                reject(idx, edit, sheet_in, cell_ref, "Missing required target_file for Excel edit")
                continue
            elif len(matches) > 1:
                ambiguity = matches
        if target_st is None:
            if ambiguity:
                options = ", ".join(str(st["sheet"]) for st in ambiguity[:6])
                reject(idx, edit, sheet_in, cell_ref, f"Ambiguous Excel edit target '{sheet_in}' (matches: {options}); set target_file to choose one")
            else:
                reject(idx, edit, sheet_in, cell_ref, "Target sheet not found in copied Excel workbooks")
            continue

        page = edit.get("source_page")
        if isinstance(page, str) and page.strip().isdigit():
            page = int(page.strip())
        if page is None:
            if edit.get("requires_page"):
                reject(idx, edit, target_st["sheet"], cell_ref, "Missing required source_page evidence for PDF/image-derived edit", str(target_st["source"]))
                continue
        else:
            if isinstance(page, bool) or not isinstance(page, int) or page < 1:
                reject(idx, edit, target_st["sheet"], cell_ref, f"Invalid source_page '{page}'", str(target_st["source"]))
                continue
            page_min = edit.get("_page_min")
            page_max = edit.get("_page_max")
            if edit.get("requires_page") and isinstance(page_min, int) and isinstance(page_max, int) and not (page_min <= page <= page_max):
                reject(idx, edit, target_st["sheet"], cell_ref, f"source_page {page} is outside the reviewed page range {page_min}-{page_max}", str(target_st["source"]))
                continue

        if not str(edit.get("evidence") or "").strip():
            reject(idx, edit, target_st["sheet"], cell_ref, "Missing required evidence for edit", str(target_st["source"]))
            continue

        value = edit.get("value")
        if isinstance(value, float) and not math.isfinite(value):
            reject(idx, edit, target_st["sheet"], cell_ref, f"Non-finite numeric value rejected: {value}", str(target_st["source"]))
            continue
        if isinstance(value, str):
            stripped = value.strip()
            if stripped.startswith("="):
                ok_f, f_err = _sanitize_formula(stripped)
                if not ok_f:
                    reject(idx, edit, target_st["sheet"], cell_ref, f_err, str(target_st["source"]))
                    continue
                value = stripped
            elif any(tok in stripped.lower() for tok in ("import os", "subprocess", "eval(", "exec(")):
                reject(idx, edit, target_st["sheet"], cell_ref, "Code-like value rejected; only cell values or safe Excel formulas are allowed", str(target_st["source"]))
                continue
        elif value is not None and not isinstance(value, (int, float, bool)):
            reject(idx, edit, target_st["sheet"], cell_ref, f"Unsupported value type: {type(value).__name__}", str(target_st["source"]))
            continue

        candidates.append({
            "index": idx, "edit": edit, "st": target_st, "cell_ref": cell_ref,
            "value": value, "source_page": page,
        })

    grouped: dict[tuple[str, str], list[dict[str, Any]]] = {}
    for cand in candidates:
        grouped.setdefault((cand["st"]["sheet"], cand["cell_ref"]), []).append(cand)

    non_anchor_cache: dict[str, dict[str, str]] = {}
    for (sheet_name, cell_ref), group in grouped.items():
        distinct: dict[str, Any] = {}
        for cand in group:
            key = json.dumps(cand["value"], ensure_ascii=False, sort_keys=True, default=str)
            distinct.setdefault(key, cand)
        if len(distinct) > 1:
            conflict_values = [
                {
                    "source_file": c["edit"].get("source_file", ""),
                    "source_page": c["source_page"],
                    "value": c["value"],
                }
                for c in group
            ]
            source_files = "; ".join(sorted({str(c["edit"].get("source_file") or "") for c in group if c["edit"].get("source_file")}) or {""})
            pages = [c["source_page"] for c in group if c["source_page"] is not None]
            conflicts.append({
                "source_file": source_files,
                "source_page": ", ".join(str(p) for p in pages),
                "sheet": sheet_name,
                "cell": cell_ref,
                "description": "Conflicting edits from multiple sources target the same cell; none applied",
                "values": json.dumps(conflict_values, ensure_ascii=False, default=str),
                "origin": "edit_conflict",
            })
            for cand in group:
                reject(cand["index"], cand["edit"], sheet_name, cell_ref, "Conflicting values for target cell; none applied", str(cand["st"]["source"]))
            continue
        cand = group[0]
        edit = cand["edit"]
        st = cand["st"]
        value = cand["value"]
        ws = wb[sheet_name]
        if sheet_name not in non_anchor_cache:
            non_anchor_cache[sheet_name] = _merged_non_anchor_map(ws)
        if cell_ref in non_anchor_cache[sheet_name]:
            anchor = non_anchor_cache[sheet_name][cell_ref]
            reject(cand["index"], edit, sheet_name, cell_ref, f"Cell '{cell_ref}' is inside a merged range (anchor is '{anchor}')", str(st["source"]))
            continue
        try:
            row_idx, col_idx = coordinate_to_tuple(cell_ref)
            cell = ws.cell(row=row_idx, column=col_idx)
            old_val = cell.value
            if cell.data_type == "f" and not (isinstance(value, str) and value.startswith("=")):
                reject(cand["index"], edit, sheet_name, cell_ref, "Existing formula protected; replacement must be a formula", str(st["source"]))
                continue
            if value is None or value == "":
                cell.value = None
            else:
                _write_plan_cell(cell, value)
            applied.append({
                "sheet": sheet_name,
                "source_sheet": st.get("source_sheet", ""),
                "target_file": st.get("source", ""),
                "cell": cell_ref,
                "old_value": None if old_val is None else _clean_text(old_val)[:120],
                "new_value": value if not isinstance(value, str) else _clean_text(value)[:200],
                "source_file": str(edit.get("source_file") or ""),
                "source_page": cand["source_page"],
                "evidence": _clean_text(edit.get("evidence") or ""),
                "reason": _clean_text(edit.get("reason") or ""),
            })
        except (IllegalCharacterError, ValueError, TypeError) as exc:
            reject(cand["index"], edit, sheet_name, cell_ref, f"Failed to write cell: {exc}", str(st["source"]))

    return applied, rejected, conflicts


def _style_title_row(ws, title: str, width: int = 8) -> None:
    cell = ws.cell(1, 1, title)
    cell.font = Font(bold=True, size=14, color="FFFFFF")
    cell.fill = _SUMMARY_HEADER_FILL
    cell.alignment = Alignment(vertical="center")
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=max(1, width))
    ws.row_dimensions[1].height = 26


def _write_section_title(ws, row: int, title: str, width: int = 8) -> int:
    cell = ws.cell(row, 1, title)
    cell.font = Font(bold=True, size=12)
    return row + 1


def _write_table_header(ws, row: int, titles: list[str]) -> int:
    for col, title in enumerate(titles, 1):
        cell = ws.cell(row, col, title)
        cell.font = _HEADER_FONT
        cell.fill = _HEADER_FILL
        cell.border = _BORDER
        cell.alignment = Alignment(wrap_text=True, vertical="center")
    return row + 1


def _write_grid_row(ws, row: int, values: list[Any], merge_last_to: int = 0) -> int:
    for col, value in enumerate(values, 1):
        cell_value = _clean_text(value) if isinstance(value, str) else value
        cell = ws.cell(row, col, cell_value)
        cell.border = _BORDER
        if isinstance(cell_value, str) and (len(cell_value) > 30 or "\n" in cell_value):
            cell.alignment = Alignment(wrap_text=True, vertical="top")
        elif isinstance(cell_value, str) and cell_value:
            cell.alignment = Alignment(vertical="top")
    if merge_last_to and merge_last_to > len(values):
        try:
            ws.merge_cells(start_row=row, start_column=len(values), end_row=row, end_column=merge_last_to)
        except Exception:
            pass
    return row + 1


def _write_note_row(ws, row: int, text: str, width: int = 8) -> int:
    cell = ws.cell(row, 1, _clean_text(text))
    cell.alignment = Alignment(wrap_text=True, vertical="top")
    try:
        ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=max(1, width))
    except Exception:
        pass
    ws.row_dimensions[row].height = min(120, max(22, 15 * math.ceil(max(1, len(str(text))) / 120) + 8))
    return row + 1


def _finish_grid_sheet(ws, widths: dict[str, float]) -> None:
    for col, width in widths.items():
        ws.column_dimensions[col].width = width
    ws.sheet_view.showGridLines = False
    ws.page_setup.orientation = "landscape"
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    try:
        ws.sheet_properties.pageSetUpPr.fitToPage = True
    except Exception:
        pass


def _compact_numbers(values: Any) -> str:
    nums = sorted({int(v) for v in (values or []) if isinstance(v, (int, float)) and not isinstance(v, bool)})
    if not nums:
        return ""
    parts: list[str] = []
    start = prev = nums[0]
    for n in nums[1:]:
        if n == prev + 1:
            prev = n
            continue
        parts.append(str(start) if start == prev else f"{start}-{prev}")
        start = prev = n
    parts.append(str(start) if start == prev else f"{start}-{prev}")
    return ", ".join(parts)


def _batch_formula_snapshot(wb) -> tuple[tuple, list[tuple[str, str]]]:
    """Snapshot sheets/formulas/layout so recalculation cannot silently alter them."""
    signature: list[tuple] = []
    formula_coords: list[tuple[str, str]] = []
    for ws in wb.worksheets:
        formulas: dict[str, Any] = {}
        for row in ws.iter_rows():
            for cell in row:
                if cell.data_type == "f":
                    formulas[cell.coordinate] = cell.value
                    formula_coords.append((ws.title, cell.coordinate))
        signature.append((
            ws.title,
            tuple(sorted(str(rng) for rng in ws.merged_cells.ranges)),
            str(ws.print_area or ""),
            str(ws.page_setup.paperSize or ""), str(ws.print_title_rows or ""),
            tuple(b.id for b in ws.row_breaks.brk), tuple(b.id for b in ws.col_breaks.brk),
            tuple((i, d.height) for i, d in ws.row_dimensions.items() if d.height is not None),
            tuple(sorted(formulas.items())),
        ))
    return tuple(signature), formula_coords


def _recalculate_batch_bytes(out_bytes: bytes, warnings: list[str]) -> tuple[bytes, bool, str]:
    """Optional safe LibreOffice/Excel recalculation before returning the batch workbook.

    The recalculated workbook is accepted only when sheets, formulas, merged ranges and
    print areas are unchanged and cached formula results exist. Any failure keeps the
    original formula-preserved workbook bytes untouched.
    """
    flag = os.getenv("MBOOK_BATCH_RECALC", "1").strip().lower()
    if flag in ("0", "false", "no", "off"):
        return out_bytes, False, "disabled by MBOOK_BATCH_RECALC"
    try:
        snapshot_wb = openpyxl.load_workbook(BytesIO(out_bytes), data_only=False)
        try:
            signature, formula_coords = _batch_formula_snapshot(snapshot_wb)
        finally:
            snapshot_wb.close()
    except Exception as exc:
        return out_bytes, False, f"snapshot failed: {type(exc).__name__}: {exc}"
    if not formula_coords:
        return out_bytes, False, "no formulas to recalculate"

    tmp_path: Path | None = None
    try:
        from bill_reconciler import recalculate_xlsx_com

        with tempfile.NamedTemporaryFile(suffix=".xlsx", delete=False) as tf:
            tf.write(out_bytes)
            tmp_path = Path(tf.name)
        if not recalculate_xlsx_com(str(tmp_path)):
            return out_bytes, False, "recalculation engine unavailable or failed"
        calc_bytes = tmp_path.read_bytes()

        verify_wb = openpyxl.load_workbook(BytesIO(calc_bytes), data_only=False)
        try:
            new_signature, _ = _batch_formula_snapshot(verify_wb)
        finally:
            verify_wb.close()
        if new_signature != signature:
            raise ValueError("recalculation changed sheets, formulas, merged ranges or print areas")

        cached_wb = openpyxl.load_workbook(BytesIO(calc_bytes), data_only=True)
        try:
            cached_any = any(
                cached_wb[sheet][coord].value is not None
                for sheet, coord in formula_coords
                if sheet in cached_wb.sheetnames
            )
        finally:
            cached_wb.close()
        if not cached_any:
            raise ValueError("recalculated workbook has no cached formula values")
        return calc_bytes, True, ""
    except Exception as exc:
        note = f"Formula recalculation skipped; original formula-preserved workbook kept ({type(exc).__name__}: {exc})"
        warnings.append(note)
        return out_bytes, False, note
    finally:
        if tmp_path and tmp_path.exists():
            try:
                tmp_path.unlink()
            except OSError:
                pass


def build_batch_workbook(
    *,
    excel_files: list[dict[str, Any]],
    plan_sheets: list[dict[str, Any]],
    media_manifest: list[dict[str, Any]],
    source_index: list[dict[str, Any]] | None = None,
    edits: list[dict[str, Any]] | None = None,
    conflicts: list[dict[str, Any]] | None = None,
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
    conflicts = list(conflicts or [])
    source_index = list(source_index or [])
    sources_name = "Sources"
    audit_name = "Audit & Review"
    wb = openpyxl.Workbook()
    summary_ws = wb.active
    summary_ws.title = "Summary"
    used_names = {"summary", sources_name.lower(), audit_name.lower()}

    excel_stats: list[dict[str, Any]] = []
    for item in excel_files:
        excel_stats.extend(_copy_excel_workbook(
            wb, item["raw"], item["name"], used_names, warnings, item.get("file_id", "")
        ))

    applied_edits, rejected_edits, edit_conflicts = _apply_batch_edits(wb, excel_stats, edits or [])
    conflicts.extend(edit_conflicts)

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

    verification_label = (
        "DRAFT / REVIEW REQUIRED" if (warnings or unresolved or conflicts or rejected_edits) else "DRAFT"
    )
    outputs_by_file: dict[str, list[str]] = {}
    for st in excel_stats + sheet_stats:
        outputs_by_file.setdefault(str(st.get("source", "")), []).append(st["sheet"])

    # ---------------- Sources & Provenance sheet ----------------
    sources_ws = wb.create_sheet(sources_name)
    _style_title_row(sources_ws, "Sources & Provenance", 8)
    s_row = 3
    s_row = _write_section_title(sources_ws, s_row, "SOURCE FILES")
    s_row = _write_table_header(sources_ws, s_row, [
        "File ID", "Project ID", "File Name", "Type", "Size (bytes)", "Pages / Sheets", "Details", "Output Sheet(s)",
    ])
    if source_index:
        for entry in source_index:
            name = entry.get("name", "")
            etype = entry.get("type", "")
            details_parts: list[str] = []
            if etype == "Excel":
                sheets_meta = entry.get("sheets") or []
                pages_sheets = len(sheets_meta)
                details_parts.append(
                    f"{pages_sheets} sheet(s): "
                    + ", ".join(
                        f"{sh.get('sheet', '')} ({sh.get('rows', 0)}x{sh.get('columns', 0)}, "
                        f"{sh.get('formulas', 0)} formula(s), {sh.get('merged_range_count', 0)} merged)"
                        for sh in sheets_meta[:8]
                    )
                )
                if entry.get("normalization"):
                    details_parts.append(entry["normalization"])
            elif etype.startswith("PDF"):
                pages_sheets = entry.get("pages", 0)
                details_parts.append(
                    f"{pages_sheets} page(s); {entry.get('text_pages', 0)} text, {entry.get('scanned_pages', 0)} scanned"
                )
            else:
                pages_sheets = entry.get("pages", 0)
                details_parts.append(f"Image ({entry.get('mime', '') or 'unknown type'})")
            if not entry.get("readable", True):
                details_parts.append("UNREADABLE / SKIPPED")
            if entry.get("notes"):
                details_parts.append(str(entry["notes"]))
            s_row = _write_grid_row(sources_ws, s_row, [
                entry.get("file_id", ""),
                entry.get("project_id", "default"),
                name,
                etype,
                entry.get("size", 0),
                pages_sheets,
                " | ".join(p for p in details_parts if p),
                ", ".join(outputs_by_file.get(name, [])),
            ])
    else:
        for item in excel_files:
            s_row = _write_grid_row(sources_ws, s_row, [
                item.get("file_id", ""), "default", item.get("name", ""), "Excel", len(item.get("raw") or b""),
                len(outputs_by_file.get(item.get("name", ""), [])), "Excel workbook copied intact",
                ", ".join(outputs_by_file.get(item.get("name", ""), [])),
            ])
        for item in media_manifest:
            s_row = _write_grid_row(sources_ws, s_row, [
                "", "default", item.get("name", ""), item.get("type", "Media"), "",
                "", item.get("details", ""), ", ".join(outputs_by_file.get(item.get("name", ""), [])),
            ])

    excel_entries = [e for e in source_index if e.get("type") == "Excel" and (e.get("sheets") or [])]
    if excel_entries:
        s_row += 1
        s_row = _write_section_title(sources_ws, s_row, "EXCEL WORKBOOK INDEX")
        s_row = _write_table_header(sources_ws, s_row, [
            "File ID", "File Name", "Sheet", "Rows", "Columns", "Formulas",
            "Merged Ranges", "Print Area", "Headers", "Preview Rows",
        ])
        for entry in excel_entries:
            for sh in entry.get("sheets") or []:
                merged_text = f"{sh.get('merged_range_count', 0)}"
                if sh.get("merged_ranges"):
                    merged_text += ": " + ", ".join(sh["merged_ranges"][:10])
                preview_text = " | ".join(
                    "; ".join(str(cell) for cell in row if cell not in ("", None))
                    for row in (sh.get("preview_rows") or [])[:2]
                )
                s_row = _write_grid_row(sources_ws, s_row, [
                    entry.get("file_id", ""), entry.get("name", ""), sh.get("sheet", ""),
                    sh.get("rows", 0), sh.get("columns", 0), sh.get("formulas", 0),
                    merged_text, sh.get("print_area", ""),
                    " | ".join(sh.get("headers") or []), preview_text,
                ])

    media_entries = [e for e in source_index if not str(e.get("type", "")).startswith("Excel")]
    if media_entries:
        s_row += 1
        s_row = _write_section_title(sources_ws, s_row, "PDF / IMAGE INDEX")
        s_row = _write_table_header(sources_ws, s_row, [
            "File ID", "File Name", "Type", "Pages", "Text Pages", "Scanned Pages",
            "Reviewed Pages", "Sources Used", "Notes",
        ])
        for entry in media_entries:
            s_row = _write_grid_row(sources_ws, s_row, [
                entry.get("file_id", ""), entry.get("name", ""), entry.get("type", ""),
                entry.get("pages", 0), entry.get("text_pages", 0), entry.get("scanned_pages", 0),
                _compact_numbers(entry.get("pages_reviewed")),
                ", ".join(str(s) for s in (entry.get("sources_used") or [])[:10]),
                entry.get("notes", ""),
            ])
    _finish_grid_sheet(sources_ws, {
        "A": 10, "B": 28, "C": 26, "D": 16, "E": 14, "F": 16,
        "G": 44, "H": 30, "I": 32, "J": 28,
    })

    # ---------------- Audit & Review sheet ----------------
    audit_ws = wb.create_sheet(audit_name)
    _style_title_row(audit_ws, "Audit & Review", 7)
    audit_ws.cell(2, 1, f"Verification: {verification_label}").font = Font(bold=True, size=12)
    audit_ws.cell(3, 1, (
        "Independent audit engine is not applied to multi-file extraction output. "
        "Review all conflicts, unresolved items and warnings before final use. "
        "Original uploads are never modified; all results are written to new sheets."
    ))
    audit_ws.cell(3, 1).alignment = Alignment(wrap_text=True, vertical="top")
    audit_ws.merge_cells("A3:G3")
    audit_ws.row_dimensions[3].height = 32
    a_row = 5
    a_row = _write_section_title(audit_ws, a_row, "AUDIT SUMMARY")
    summary_pairs = [
        ("Input files", len(excel_files) + len(media_manifest)),
        ("Excel files", len(excel_files)),
        ("PDF / image files", len(media_manifest)),
        ("Output data sheets", len(excel_stats) + len(sheet_stats)),
        ("Extracted data rows", sum(int(st.get("rows", 0) or 0) for st in sheet_stats)),
        ("Warnings / fallbacks", len(warnings)),
        ("Unresolved items", len(unresolved)),
        ("Conflicts / ambiguous items", len(conflicts)),
        ("Applied Excel edits", len(applied_edits)),
        ("Rejected Excel edits", len(rejected_edits)),
        ("Provider / engine", provider_label),
    ]
    for label, value in summary_pairs:
        audit_ws.cell(a_row, 1, label).border = _BORDER
        audit_ws.cell(a_row, 2, value).border = _BORDER
        a_row += 1
    a_row += 1

    a_row = _write_section_title(audit_ws, a_row, "AUDIT CHECKS")
    checks = [
        ("Original uploaded files modified", "No — output is a new workbook"),
        ("Excel formulas / merged ranges / print areas", "Copied from uploaded workbooks; protected from accidental overwrite"),
        ("PDF-derived values provenance", "Source File + Source Page/range columns and Sources sheet"),
        ("Conflicting values selected automatically", "No — conflicting edits rejected and conflicts listed below"),
        ("Partial-failure recovery", "Failed/unreadable sources become note/text sheets with warnings"),
        ("Formula recalculation", "Optional safe recalc after save when engine is available; falls back to original formula-preserved workbook on any failure"),
    ]
    a_row = _write_table_header(audit_ws, a_row, ["Check", "Result"])
    for check, result in checks:
        audit_ws.cell(a_row, 1, check).border = _BORDER
        cell = audit_ws.cell(a_row, 2, result)
        cell.border = _BORDER
        cell.alignment = Alignment(wrap_text=True, vertical="top")
        audit_ws.merge_cells(start_row=a_row, start_column=2, end_row=a_row, end_column=7)
        a_row += 1
    a_row += 1

    a_row = _write_section_title(audit_ws, a_row, "APPLIED EXCEL EDITS (sheet + cell + source evidence)")
    if applied_edits:
        a_row = _write_table_header(audit_ws, a_row, [
            "Target File", "Target Sheet", "Cell", "Old Value", "New Value",
            "Source File", "Source Page", "Evidence", "Reason",
        ])
        for edit in applied_edits[:500]:
            a_row = _write_grid_row(audit_ws, a_row, [
                edit.get("target_file", ""), edit.get("sheet", ""), edit.get("cell", ""),
                edit.get("old_value", ""), edit.get("new_value", ""),
                edit.get("source_file", ""), edit.get("source_page", ""),
                edit.get("evidence", ""), edit.get("reason", ""),
            ])
    else:
        a_row = _write_note_row(audit_ws, a_row, "No Excel cell edits were applied in this batch.", 7)
    a_row += 1

    if rejected_edits:
        a_row = _write_section_title(audit_ws, a_row, "REJECTED EDITS")
        a_row = _write_table_header(audit_ws, a_row, ["Source File", "Target File", "Sheet", "Cell", "Reason"])
        for item in rejected_edits[:1000]:
            a_row = _write_grid_row(audit_ws, a_row, [
                item.get("source_file", ""), item.get("target_file", ""),
                item.get("sheet", ""), item.get("cell", ""), item.get("reason", ""),
            ])
        a_row += 1

    a_row = _write_section_title(audit_ws, a_row, "CONFLICTS / AMBIGUOUS ITEMS (not silently selected)")
    if conflicts:
        a_row = _write_table_header(audit_ws, a_row, [
            "Source File(s)", "Source Page(s)", "Sheet", "Cell", "Conflict Description", "Values / Resolution",
        ])
        for item in conflicts[:500]:
            a_row = _write_grid_row(audit_ws, a_row, [
                item.get("source_file", ""), item.get("source_page", ""),
                item.get("sheet", ""), item.get("cell", ""),
                item.get("description", ""), item.get("values", ""),
            ])
    else:
        a_row = _write_note_row(audit_ws, a_row, "No conflicts reported and no conflicting edit targets detected.", 7)
    a_row += 1

    a_row = _write_section_title(audit_ws, a_row, "UNRESOLVED / NEEDS REVIEW")
    if unresolved:
        a_row = _write_table_header(audit_ws, a_row, ["Source File", "Page", "Reason"])
        for item in unresolved[:500]:
            a_row = _write_grid_row(audit_ws, a_row, [
                item.get("source_file", ""), item.get("source_page", ""), item.get("reason", ""),
            ])
    else:
        a_row = _write_note_row(audit_ws, a_row, "No unresolved items reported.", 7)
    a_row += 1

    a_row = _write_section_title(audit_ws, a_row, "WARNINGS / FALLBACKS")
    if warnings:
        a_row = _write_table_header(audit_ws, a_row, ["Warning / Fallback"])
        for warning in warnings[:300]:
            a_row = _write_grid_row(audit_ws, a_row, [warning], merge_last_to=7)
    else:
        a_row = _write_note_row(audit_ws, a_row, "No warnings or fallbacks recorded.", 7)
    a_row += 1

    review_entries = [
        e for e in source_index
        if e.get("pages_reviewed") or e.get("sources_used") or str(e.get("type", "")).startswith("PDF") or e.get("type") == "Image"
    ]
    if review_entries:
        a_row = _write_section_title(audit_ws, a_row, "PAGES REVIEWED / SOURCES USED")
        a_row = _write_table_header(audit_ws, a_row, ["File ID", "File Name", "Type", "Pages Reviewed", "Sources Used"])
        for entry in review_entries:
            a_row = _write_grid_row(audit_ws, a_row, [
                entry.get("file_id", ""), entry.get("name", ""), entry.get("type", ""),
                _compact_numbers(entry.get("pages_reviewed")),
                ", ".join(str(s) for s in (entry.get("sources_used") or [])[:10]),
            ])
    _finish_grid_sheet(audit_ws, {
        "A": 30, "B": 28, "C": 24, "D": 18, "E": 44, "F": 30, "G": 24, "H": 30, "I": 30,
    })

    support_stats = [
        {
            "sheet": sources_name, "source": "(all input files)", "rows": len(source_index),
            "columns": 8, "notes": "Provenance: file IDs, source metadata, workbook/PDF index",
        },
        {
            "sheet": audit_name, "source": "(batch audit)",
            "rows": len(conflicts) + len(unresolved) + len(warnings) + len(applied_edits) + len(rejected_edits),
            "columns": 7, "notes": f"Audit / review sheet ({verification_label})",
        },
    ]
    all_output_stats = excel_stats + sheet_stats + support_stats

    # ---------------- Summary sheet content ----------------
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
    summary_ws["A5"] = (
        f"Verification: {verification_label} · Excel edits applied: {len(applied_edits)} · "
        f"Rejected: {len(rejected_edits)} · Conflicts: {len(conflicts)}"
    )
    summary_ws["A5"].font = Font(bold=True, size=11)
    summary_ws.merge_cells("A5:G5")

    row_idx = 7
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
            summary_ws.cell(row_idx, 2, _clean_text(str(item.get("source_page", "")))).border = _BORDER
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
    out_bytes, recalculated, recalc_note = _recalculate_batch_bytes(out_bytes, warnings)
    verify_wb = openpyxl.load_workbook(BytesIO(out_bytes), data_only=False)
    try:
        if len(verify_wb.sheetnames) < 2:
            raise ValueError("Combined workbook has no data sheets")
        for st in all_output_stats:
            if st["sheet"] not in verify_wb.sheetnames:
                raise ValueError(f"Missing output sheet: {st['sheet']}")
        for required in (sources_name, audit_name):
            if required not in verify_wb.sheetnames:
                raise ValueError(f"Missing required audit sheet: {required}")
    finally:
        verify_wb.close()

    filename = f"DRAFT_MultiProject_{datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx"
    stats = {
        "sheets": [st["sheet"] for st in all_output_stats],
        "sheet_details": all_output_stats,
        "support_sheets": [sources_name, audit_name],
        "source_index": source_index,
        "manifest": [
            {
                "file_id": e.get("file_id", ""),
                "project_id": e.get("project_id", "default"),
                "name": e.get("name", ""),
                "type": e.get("type", ""),
                "size": e.get("size", 0),
                "readable": e.get("readable", True),
            }
            for e in source_index
        ],
        "total_data_rows": sum(int(st.get("rows", 0) or 0) for st in sheet_stats),
        "excel_files": len(excel_files),
        "media_files": len(media_manifest),
        "warnings": warnings,
        "unresolved_count": len(unresolved),
        "conflicts_count": len(conflicts),
        "conflicts": conflicts,
        "applied_edits": applied_edits,
        "rejected_edits": rejected_edits,
        "verification_label": verification_label,
        "recalculated": recalculated,
        "recalc_note": recalc_note,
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
        "headers": ["Page", "Extracted Text", "Source File"],
        "rows": [[page_no, text, filename] for page_no, text in text_pages],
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
