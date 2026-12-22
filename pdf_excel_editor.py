"""Safe reference-workbook inspection and structured edit-plan execution.

Applies validated AI-generated cell edits to a fresh COPY of a reference Excel
workbook (.xlsx or converted .xls) while preserving unaffected sheets, merged
ranges, formulas, and styles. Never executes model-generated Python or arbitrary code.
"""
from __future__ import annotations

import math
import re
import tempfile
from datetime import datetime
from io import BytesIO
from pathlib import Path
from typing import Any

import openpyxl
from openpyxl.utils import coordinate_to_tuple
from openpyxl.utils.exceptions import IllegalCharacterError

from audit_engine import audit_reference_workbook as audit_workbook
from bill_reconciler import convert_xls_to_xlsx, recalculate_xlsx_com

_CELL_REF_RE = re.compile(r"^\$?([A-Za-z]{1,3})\$?([1-9][0-9]{0,6})$")
_ALLOWED_FORMULA_PREFIXES = ("=SUM(", "=ROUND(", "=ROUNDUP(", "=ROUNDDOWN(", "=IF(", "=AVERAGE(", "=MIN(", "=MAX(", "=COUNT(", "=COUNTA(")
_DANGEROUS_FORMULA_TOKENS = ("WEBSERVICE", "HYPERLINK", "CALL(", "REGISTER(", "EXEC(", "SHELL(", "CMD|", "DDE")


def _print_layout(ws) -> tuple:
    return (
        str(ws.print_area or ""), str(ws.print_title_rows or ""), str(ws.print_title_cols or ""),
        ws.page_setup.orientation, ws.page_setup.paperSize, ws.page_setup.fitToWidth,
        ws.page_setup.fitToHeight, ws.page_setup.scale,
        tuple(b.id for b in ws.row_breaks.brk), tuple(b.id for b in ws.col_breaks.brk),
    )


def _ensure_xlsx_bytes(raw_bytes: bytes, filename: str) -> bytes:
    """Convert legacy .xls reference workbooks to .xlsx before openpyxl loads them."""
    if not (filename or "").lower().endswith(".xls"):
        return raw_bytes
    with tempfile.TemporaryDirectory() as tmpdir:
        src = Path(tmpdir) / (Path(filename).name or "reference.xls")
        src.write_bytes(raw_bytes)
        dst = Path(tmpdir) / "converted.xlsx"
        convert_xls_to_xlsx(str(src), str(dst))
        return dst.read_bytes()


def inspect_reference_workbook(
    raw_bytes: bytes,
    filename: str = "reference.xlsx",
    max_cells_per_sheet: int = 5000,
) -> dict[str, Any]:
    """Inspect all sheets, non-empty cells, merged ranges, formulas and formats."""
    xlsx_bytes = _ensure_xlsx_bytes(raw_bytes, filename)
    wb = openpyxl.load_workbook(BytesIO(xlsx_bytes), data_only=False)
    sheets_out: list[dict[str, Any]] = []
    any_truncated = False
    for name in wb.sheetnames:
        ws = wb[name]
        merged = [str(rng) for rng in ws.merged_cells.ranges]
        cells: list[dict[str, Any]] = []
        total_non_empty = 0
        for row in ws.iter_rows(values_only=False):
            for cell in row:
                if cell.value is None:
                    continue
                total_non_empty += 1
                if len(cells) < max_cells_per_sheet:
                    val = cell.value
                    is_formula = isinstance(val, str) and val.startswith("=")
                    cells.append({
                        "cell": cell.coordinate,
                        "value": str(val),
                        "is_formula": is_formula,
                        "number_format": cell.number_format or "General",
                    })
        omitted = max(0, total_non_empty - len(cells))
        if omitted > 0:
            any_truncated = True
        sheets_out.append({
            "sheet": name,
            "print_layout": {
                "area": str(ws.print_area or ""),
                "title_rows": str(ws.print_title_rows or ""),
                "title_columns": str(ws.print_title_cols or ""),
                "orientation": ws.page_setup.orientation,
                "paper_size": ws.page_setup.paperSize,
                "fit_width": ws.page_setup.fitToWidth,
                "fit_height": ws.page_setup.fitToHeight,
                "scale": ws.page_setup.scale,
                "row_breaks": [b.id for b in ws.row_breaks.brk],
                "column_breaks": [b.id for b in ws.col_breaks.brk],
            },
            "max_row": ws.max_row,
            "max_col": ws.max_column,
            "merged_ranges": merged,
            "non_empty_cell_count": total_non_empty,
            "truncated": omitted > 0,
            "omitted_cell_count": omitted,
            "cells": cells,
        })
    return {
        "filename": filename,
        "sheet_count": len(wb.sheetnames),
        "has_truncated_sheets": any_truncated,
        "sheets": sheets_out,
    }


def _merged_non_anchor_map(ws) -> dict[str, str]:
    """Map every non-anchor cell coordinate in merged ranges to its top-left anchor."""
    mapping: dict[str, str] = {}
    for rng in ws.merged_cells.ranges:
        anchor = rng.start_cell.coordinate
        for r in range(rng.min_row, rng.max_row + 1):
            for c in range(rng.min_col, rng.max_col + 1):
                coord = ws.cell(row=r, column=c).coordinate
                if coord != anchor:
                    mapping[coord] = anchor
    return mapping


def _sanitize_formula(val: str) -> tuple[bool, str]:
    upper = val.upper().strip()
    for tok in _DANGEROUS_FORMULA_TOKENS:
        if tok in upper:
            return False, f"Blocked unsafe formula token: {tok}"
    if re.fullmatch(r"=[0-9A-Za-z_$.:!+\-*/(), \t\"']+", val.strip()):
        return True, ""
    if any(upper.startswith(p) for p in _ALLOWED_FORMULA_PREFIXES):
        return True, ""
    return False, "Formula syntax not allowed by safety validator"


def apply_edit_plan_to_copy(
    raw_bytes: bytes,
    reference_filename: str,
    edit_plan: dict[str, Any],
    total_pdf_pages: int | None = None,
    recalculate: bool = True,
    force_draft: bool = False,
) -> tuple[bytes, str, dict[str, Any]]:
    """Validate and apply a structured edit plan to a COPY of the reference workbook.

    Returns (output_xlsx_bytes, output_filename, report_dict).
    """
    xlsx_bytes = _ensure_xlsx_bytes(raw_bytes, reference_filename)
    wb = openpyxl.load_workbook(BytesIO(xlsx_bytes), data_only=False)
    original_layouts = {ws.title: _print_layout(ws) for ws in wb}
    original_formulas = {
        (ws.title, cell.coordinate): cell.value
        for ws in wb for row in ws.iter_rows() for cell in row if cell.data_type == "f"
    }
    edits = edit_plan.get("edits") if isinstance(edit_plan, dict) else None
    unresolved_raw = edit_plan.get("unresolved") if isinstance(edit_plan, dict) else None
    if not isinstance(edits, list):
        edits = []
    unresolved: list[dict[str, Any]] = []
    if isinstance(unresolved_raw, list):
        for item in unresolved_raw:
            if isinstance(item, dict):
                unresolved.append(item)
            elif item:
                unresolved.append({"description": str(item), "reason": "Needs clarification"})

    applied: list[dict[str, Any]] = []
    rejected: list[dict[str, Any]] = []
    seen_targets: set[tuple[str, str]] = set()
    non_anchor_cache: dict[str, dict[str, str]] = {}

    for idx, edit in enumerate(edits, start=1):
        if not isinstance(edit, dict):
            rejected.append({"index": idx, "reason": "Edit entry is not an object"})
            continue
        sheet_name = str(edit.get("sheet") or "").strip()
        cell_ref = str(edit.get("cell") or "").strip().upper().replace("$", "")
        reason = str(edit.get("reason") or "").strip()
        source_page = edit.get("source_page")
        if "value" not in edit:
            rejected.append({"index": idx, "sheet": sheet_name, "cell": cell_ref, "reason": "Missing edit value"})
            continue
        value = edit["value"]

        if sheet_name not in wb.sheetnames:
            rejected.append({"index": idx, "sheet": sheet_name, "cell": cell_ref, "reason": f"Sheet '{sheet_name}' does not exist in reference workbook"})
            continue
        if not _CELL_REF_RE.match(cell_ref):
            rejected.append({"index": idx, "sheet": sheet_name, "cell": cell_ref, "reason": f"Invalid cell coordinate '{cell_ref}'"})
            continue

        # Validate source_page (mandatory when total_pdf_pages is known)
        if source_page is None:
            if total_pdf_pages is not None:
                rejected.append({"index": idx, "sheet": sheet_name, "cell": cell_ref, "reason": "Missing required source_page evidence for PDF-derived edit"})
                continue
        else:
            if isinstance(source_page, bool) or not isinstance(source_page, int) or source_page < 1:
                rejected.append({"index": idx, "sheet": sheet_name, "cell": cell_ref, "reason": f"Invalid source_page '{source_page}'"})
                continue
            if total_pdf_pages is not None and source_page > total_pdf_pages:
                rejected.append({"index": idx, "sheet": sheet_name, "cell": cell_ref, "reason": f"source_page {source_page} exceeds PDF page count ({total_pdf_pages})"})
                continue

        # Prevent duplicate conflicting edits to the same (sheet, cell)
        target_key = (sheet_name, cell_ref)
        if target_key in seen_targets:
            rejected.append({"index": idx, "sheet": sheet_name, "cell": cell_ref, "reason": f"Duplicate edit targeting {sheet_name}!{cell_ref}"})
            continue

        ws = wb[sheet_name]
        if sheet_name not in non_anchor_cache:
            non_anchor_cache[sheet_name] = _merged_non_anchor_map(ws)
        if cell_ref in non_anchor_cache[sheet_name]:
            anchor = non_anchor_cache[sheet_name][cell_ref]
            rejected.append({
                "index": idx,
                "sheet": sheet_name,
                "cell": cell_ref,
                "reason": f"Cell '{cell_ref}' is inside a merged range (anchor is '{anchor}')",
            })
            continue

        if isinstance(value, float) and not math.isfinite(value):
            rejected.append({"index": idx, "sheet": sheet_name, "cell": cell_ref, "reason": f"Non-finite numeric value rejected: {value}"})
            continue
        if isinstance(value, str):
            stripped = value.strip()
            if stripped.startswith("="):
                ok_f, f_err = _sanitize_formula(stripped)
                if not ok_f:
                    rejected.append({"index": idx, "sheet": sheet_name, "cell": cell_ref, "reason": f_err})
                    continue
                value = stripped
            elif any(tok in stripped.lower() for tok in ("import os", "subprocess", "eval(", "exec(")):
                rejected.append({"index": idx, "sheet": sheet_name, "cell": cell_ref, "reason": "Code-like value rejected; only cell values or safe Excel formulas are allowed"})
                continue
        elif value is not None and not isinstance(value, (int, float, bool)):
            rejected.append({"index": idx, "sheet": sheet_name, "cell": cell_ref, "reason": f"Unsupported value type: {type(value).__name__}"})
            continue

        try:
            row_idx, col_idx = coordinate_to_tuple(cell_ref)
            cell = ws.cell(row=row_idx, column=col_idx)
            old_val = cell.value
            if cell.data_type == "f" and not (isinstance(value, str) and value.startswith("=")):
                rejected.append({"index": idx, "sheet": sheet_name, "cell": cell_ref, "reason": "Existing formula requires a replacement formula"})
                continue
            cell.value = value
            seen_targets.add(target_key)
            applied.append({
                "sheet": sheet_name,
                "cell": cell_ref,
                "old_value": None if old_val is None else str(old_val)[:120],
                "new_value": value,
                "source_page": source_page,
                "reason": reason,
            })
        except (IllegalCharacterError, ValueError, TypeError) as exc:
            rejected.append({"index": idx, "sheet": sheet_name, "cell": cell_ref, "reason": f"Failed to write cell: {exc}"})

    out_buf = BytesIO()
    wb.save(out_buf)
    out_bytes = out_buf.getvalue()

    recalculated = False
    workbook_opened = False
    layout_preserved = False
    formulas_preserved = False
    recalc_note = ""
    audit_report: dict[str, Any] = {}
    tmp_path: Path | None = None
    try:
        with tempfile.NamedTemporaryFile(suffix=".xlsx", delete=False) as tf:
            tf.write(out_bytes)
            tmp_path = Path(tf.name)
        if recalculate:
            try:
                if recalculate_xlsx_com(str(tmp_path)):
                    out_bytes = tmp_path.read_bytes()
                    recalculated = True
                else:
                    recalc_note = "Recalculation unavailable: no working spreadsheet engine"
            except Exception as rec_exc:
                recalc_note = f"Recalculation unavailable: {type(rec_exc).__name__}"
        audit_report = audit_workbook(str(tmp_path))
        # A successful audit implementation may still be mocked or incomplete.
        # Independently prove the final bytes are a readable XLSX before VERIFIED.
        final_wb = openpyxl.load_workbook(BytesIO(out_bytes), data_only=False)
        try:
            layout_preserved = list(final_wb.sheetnames) == list(original_layouts) and all(
                _print_layout(final_wb[name]) == layout for name, layout in original_layouts.items()
            )
            formulas_preserved = all(
                (sheet, cell) in seen_targets or
                (sheet in final_wb.sheetnames and final_wb[sheet][cell].value == formula)
                for (sheet, cell), formula in original_formulas.items()
            )
        finally:
            final_wb.close()
        workbook_opened = True
    except Exception as exc:
        audit_report = {"status": "INVALID", "finding_count": 1, "findings": [{"severity": "ERROR", "message": f"Audit error: {exc}"}]}
    finally:
        if tmp_path and tmp_path.exists():
            try:
                tmp_path.unlink()
            except OSError:
                pass

    is_clean = (
        not force_draft
        and len(applied) > 0
        and len(rejected) == 0
        and len(unresolved) == 0
        and recalculated
        and workbook_opened
        and layout_preserved
        and formulas_preserved
        and str(audit_report.get("status", "")).upper() == "PASS"
    )
    status_label = "VERIFIED" if is_clean else "DRAFT"
    stem = Path(reference_filename or "Reference").stem
    stamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    out_filename = f"{status_label}_{stem}_{stamp}.xlsx"

    report = {
        "verification_status": status_label,
        "recalculated": recalculated,
        "workbook_opened": workbook_opened,
        "print_layout_preserved": layout_preserved,
        "untouched_formulas_preserved": formulas_preserved,
        "recalc_note": recalc_note,
        "applied_count": len(applied),
        "rejected_count": len(rejected),
        "unresolved_count": len(unresolved),
        "applied_edits": applied,
        "rejected_edits": rejected,
        "unresolved_items": unresolved,
        "audit": audit_report,
    }
    return out_bytes, out_filename, report
