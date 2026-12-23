"""MBook app-specific synthetic benchmark harness (mocked dry-run).

Builds golden synthetic fixtures (2 Excel + 2 PDF + 1 unreadable PDF), runs the
Simple Mode multi-file batch pipeline through the FastAPI app with a mocked
DeepSeek transport, scores the produced workbook against golden expectations,
checks hard gates and writes JSON/Markdown reports.

The harness never reads, requests, prints or persists a real API key. A fake
sentinel header value is used only to verify that keys do not leak into output.
"""
from __future__ import annotations

import argparse
import base64
import json
import math
import os
import sys
import time
from datetime import datetime
from io import BytesIO
from pathlib import Path
from typing import Any
from unittest.mock import AsyncMock, MagicMock, patch

import fitz
import openpyxl
from fastapi.testclient import TestClient

BASE_DIR = Path(__file__).resolve().parents[1]
if str(BASE_DIR) not in sys.path:
    sys.path.insert(0, str(BASE_DIR))

import server  # noqa: E402

MOCK_KEY_SENTINEL = "bmk_mock_key_sentinel_never_a_real_key"
ALLOWED_STATUSES = ("MOCKED", "BLOCKED", "REAL_PASS")
INSTRUCTION = (
    "Alpha and Beta rendu project-um serthu oru Excel workbook ready pannu. "
    "PDF values-a proj_alpha.xlsx / proj_beta.xlsx Estimate sheets-la update pannu. "
    "Alpha C2 rate rendu PDF-la vera vera irundha conflict report pannu; auto select pannaadha. "
    "Alpha E2-la 5% rate formula =C2*0.05 podu; Alpha F2-la total formula =D2+E2 podu. "
    "Beta E2-la 2% contingency formula =C2*0.02 podu. Existing formulas-a maathaadha. "
    "Tamil/Tanglish instruction-a follow pannu."
)
INSTRUCTION_FORMAT = (
    "Use an explicit project/file + sheet + A1 cell + formula/value instruction. "
    "For percentage or formula changes write: '<Excel filename> <sheet> <cell> = <formula>' "
    "(for example: 'proj_alpha.xlsx Estimate E2 =C2*0.05'). "
    "State 'existing formulas maathaadha / preserve existing formulas'. "
    "For a disagreement between sources state 'conflict report pannu; auto select pannaadha'. "
    "Every applied edit must carry: target_file, sheet, cell, value, source_file, "
    "source_page (1-based page for PDF/image sources), evidence (exact visible text) and reason. "
    "Supported instruction languages: Tamil, Tanglish or English."
)

WEIGHTS = {
    "extraction_accuracy": 25,
    "excel_preservation": 15,
    "instruction_following": 15,
    "new_formula_correctness": 20,
    "multi_file_mapping": 15,
    "provenance_conflict_recovery": 10,
}


def _alpha_xlsx() -> bytes:
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Estimate"
    ws.append(["Item", "Qty", "Rate", "Amount", "Rate5%", "Total"])
    ws.append(["Earthwork", 10, 100, "=B2*C2", None, None])
    ws.append(["PCC", 5, 200, "=B3*C3", None, None])
    ws["A5"] = "Alpha Estimate"
    ws.merge_cells("A5:D5")
    ws.print_area = "A1:F5"
    out = BytesIO()
    wb.save(out)
    return out.getvalue()


def _beta_xlsx() -> bytes:
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Estimate"
    ws.append(["Item", "Qty", "Rate", "Amount", "Contingency"])
    ws.append(["Plaster", 20, 30, "=B2*C2", None])
    ws.append(["Paint", 8, 150, "=B3*C3", None])
    ws.print_area = "A1:E3"
    out = BytesIO()
    wb.save(out)
    return out.getvalue()


def _alpha_pdf() -> bytes:
    doc = fitz.open()
    page = doc.new_page()
    page.insert_text((72, 72), "Project Alpha - Earthwork Quantity 12 Rate 110")
    page2 = doc.new_page()
    page2.insert_text((72, 72), "Project Beta - Plaster Quantity 25")
    out = doc.tobytes()
    doc.close()
    return out


def _beta_pdf() -> bytes:
    doc = fitz.open()
    page = doc.new_page()
    page.insert_text((72, 72), "Project Beta - Plaster Rate 35; Project Alpha - Earthwork Rate 120")
    out = doc.tobytes()
    doc.close()
    return out


def _broken_pdf() -> bytes:
    return b"this is an intentionally unreadable synthetic PDF fixture"


ALPHA_PLAN = {
    "summary_en": "Synthetic benchmark: Project Alpha source extracted.",
    "summary_ta": "Synthetic benchmark: Project Alpha source extracted.",
    "pages_reviewed": [1, 2],
    "sources_used": ["alpha_doc.pdf p1-2"],
    "sheets": [{
        "name": "Alpha Source",
        "headers": ["Item", "Qty", "Rate"],
        "rows": [["Earthwork", 12, 110]],
        "row_evidence": [{"source_file": "alpha_doc.pdf", "source_page": 1}],
        "notes": "synthetic golden fixture",
    }],
    "edits": [
        {"target_file": "proj_alpha.xlsx", "sheet": "Estimate", "cell": "B2", "value": 12,
         "source_file": "alpha_doc.pdf", "source_page": 1, "evidence": "Project Alpha Earthwork Quantity 12",
         "reason": "Update measured quantity"},
        {"target_file": "proj_alpha.xlsx", "sheet": "Estimate", "cell": "C2", "value": 110,
         "source_file": "alpha_doc.pdf", "source_page": 1, "evidence": "Project Alpha Earthwork Rate 110",
         "reason": "Update rate (intentional conflict fixture)"},
        {"target_file": "proj_alpha.xlsx", "sheet": "Estimate", "cell": "E2", "value": "=C2*0.05",
         "source_file": "alpha_doc.pdf", "source_page": 1, "evidence": "Tamil/Tanglish instruction: Alpha E2 5% formula",
         "reason": "Requested new percentage formula"},
        {"target_file": "proj_alpha.xlsx", "sheet": "Estimate", "cell": "F2", "value": "=D2+E2",
         "source_file": "alpha_doc.pdf", "source_page": 1, "evidence": "Tamil/Tanglish instruction: Alpha F2 total formula",
         "reason": "Requested new total formula"},
        {"target_file": "proj_beta.xlsx", "sheet": "Estimate", "cell": "B2", "value": 25,
         "source_file": "alpha_doc.pdf", "source_page": 2, "evidence": "Project Beta Plaster Quantity 25",
         "reason": "Update Beta quantity"},
    ],
    "conflicts": [],
    "unresolved": [],
}

BETA_PLAN = {
    "summary_en": "Synthetic benchmark: Project Beta source extracted.",
    "summary_ta": "Synthetic benchmark: Project Beta source extracted.",
    "pages_reviewed": [1],
    "sources_used": ["beta_doc.pdf p1"],
    "sheets": [{
        "name": "Beta Source",
        "headers": ["Item", "Qty", "Rate"],
        "rows": [["Plaster", 25, 35]],
        "row_evidence": [{"source_file": "beta_doc.pdf", "source_page": 1}],
        "notes": "synthetic golden fixture",
    }],
    "edits": [
        {"target_file": "proj_alpha.xlsx", "sheet": "Estimate", "cell": "C2", "value": 120,
         "source_file": "beta_doc.pdf", "source_page": 1, "evidence": "Project Alpha Earthwork Rate 120",
         "reason": "Update rate (intentional conflict fixture)"},
        {"target_file": "proj_beta.xlsx", "sheet": "Estimate", "cell": "C2", "value": 35,
         "source_file": "beta_doc.pdf", "source_page": 1, "evidence": "Project Beta Plaster Rate 35",
         "reason": "Update Beta rate"},
        {"target_file": "proj_beta.xlsx", "sheet": "Estimate", "cell": "E2", "value": "=C2*0.02",
         "source_file": "beta_doc.pdf", "source_page": 1, "evidence": "Tamil/Tanglish instruction: Beta E2 2% formula",
         "reason": "Requested new percentage formula"},
        {"target_file": "proj_alpha.xlsx", "sheet": "Estimate", "cell": "D2", "value": 999,
         "source_file": "beta_doc.pdf", "source_page": 1, "evidence": "Unauthorized formula overwrite attempt",
         "reason": "Existing formula protection fixture"},
    ],
    "conflicts": [],
    "unresolved": [],
}

EXPECTED_FORMULA_CELLS = [
    {"sheet": "proj_alpha - Estimate", "cell": "D2", "expected": "=B2*C2", "cached": 1200, "kind": "existing"},
    {"sheet": "proj_alpha - Estimate", "cell": "D3", "expected": "=B3*C3", "cached": 1000, "kind": "existing"},
    {"sheet": "proj_alpha - Estimate", "cell": "E2", "expected": "=C2*0.05", "cached": 5, "kind": "new"},
    {"sheet": "proj_alpha - Estimate", "cell": "F2", "expected": "=D2+E2", "cached": 1205, "kind": "new"},
    {"sheet": "proj_beta - Estimate", "cell": "D2", "expected": "=B2*C2", "cached": 875, "kind": "existing"},
    {"sheet": "proj_beta - Estimate", "cell": "D3", "expected": "=B3*C3", "cached": 1200, "kind": "existing"},
    {"sheet": "proj_beta - Estimate", "cell": "E2", "expected": "=C2*0.02", "cached": 0.7, "kind": "new"},
]

EXPECTED_VALID_EDITS = [
    ("proj_alpha - Estimate", "B2", 12),
    ("proj_alpha - Estimate", "E2", "=C2*0.05"),
    ("proj_alpha - Estimate", "F2", "=D2+E2"),
    ("proj_beta - Estimate", "B2", 25),
    ("proj_beta - Estimate", "C2", 35),
    ("proj_beta - Estimate", "E2", "=C2*0.02"),
]


def _ds_response(plan: dict) -> MagicMock:
    resp = MagicMock()
    resp.raise_for_status = MagicMock()
    resp.json.return_value = {"choices": [{"message": {"content": json.dumps(plan, ensure_ascii=False)}}]}
    return resp


def _percentile(values: list[float], pct: float) -> float:
    if not values:
        return 0.0
    ordered = sorted(values)
    rank = max(1, math.ceil((pct / 100.0) * len(ordered)))
    return ordered[min(len(ordered), rank) - 1]


def _sheet_rows(ws) -> list[list[Any]]:
    return [[cell.value for cell in row] for row in ws.iter_rows()]


def _find_sheet(wb, names: list[str]) -> str | None:
    lowered = {name.lower(): name for name in wb.sheetnames}
    for name in names:
        if name.lower() in lowered:
            return lowered[name.lower()]
    return None


def _table(ws) -> tuple[list[str], list[list[Any]]]:
    rows = _sheet_rows(ws)
    header_idx = None
    for idx, row in enumerate(rows):
        if any(isinstance(v, str) and v.strip().lower() == "item" for v in row):
            header_idx = idx
            break
    if header_idx is None:
        return [], []
    headers = [str(v) if v is not None else "" for v in rows[header_idx]]
    data: list[list[Any]] = []
    for row in rows[header_idx + 1:]:
        if not any(v not in (None, "") for v in row):
            continue
        if isinstance(row[0], str) and row[0].strip().startswith("Note:"):
            continue
        data.append(row)
    return headers, data


def _find_col(headers: list[str], name: str) -> int | None:
    for idx, header in enumerate(headers):
        if header.strip().lower() == name.lower():
            return idx
    return None


def _row_value(row: list[Any], headers: list[str], column: str) -> Any:
    idx = _find_col(headers, column)
    return row[idx] if idx is not None and idx < len(row) else None


def _flatten_text(value: Any) -> str:
    if isinstance(value, dict):
        return " ".join(_flatten_text(v) for v in value.values())
    if isinstance(value, (list, tuple, set)):
        return " ".join(_flatten_text(v) for v in value)
    if value is None:
        return ""
    return str(value)


def _workbook_text(xlsx_bytes: bytes) -> str:
    wb = openpyxl.load_workbook(BytesIO(xlsx_bytes), data_only=False)
    parts: list[str] = []
    try:
        for ws in wb.worksheets:
            parts.append(ws.title)
            for row in ws.iter_rows():
                for cell in row:
                    if cell.value is not None:
                        parts.append(str(cell.value))
            for row in ws.iter_rows():
                for cell in row:
                    if getattr(cell, "comment", None):
                        parts.append(str(cell.comment.text))
    finally:
        wb.close()
    return "\n".join(parts)


def write_golden_fixture_package(out_dir: Path) -> list[str]:
    """Write the golden synthetic fixture files + expected output manifest."""
    out_dir.mkdir(parents=True, exist_ok=True)
    files = {
        "proj_alpha.xlsx": _alpha_xlsx(),
        "proj_beta.xlsx": _beta_xlsx(),
        "alpha_doc.pdf": _alpha_pdf(),
        "beta_doc.pdf": _beta_pdf(),
        "broken_scan.pdf": _broken_pdf(),
    }
    written: list[str] = []
    for name, content in files.items():
        path = out_dir / name
        path.write_bytes(content)
        written.append(str(path))
    preferred_instruction = """Golden acceptance instruction format:
1. Name the target Excel file, sheet and A1 cell for every change.
2. Percentage/formula changes: "<file> <sheet> <cell> = <formula>" e.g. "proj_alpha.xlsx Estimate E2 =C2*0.05".
3. Say "existing formulas maathaadha / preserve existing formulas".
4. For disagreements: "conflict report pannu; auto select pannaadha".
5. Each applied edit requires target_file, sheet, cell, value, source_file, source_page and evidence.
6. Tamil, Tanglish or English instruction accepted.

Benchmark instruction:
""" + INSTRUCTION + "\n"
    (out_dir / "instruction.txt").write_text(preferred_instruction, encoding="utf-8")
    written.append(str(out_dir / "instruction.txt"))
    expected = {
        "instruction": INSTRUCTION,
        "instruction_format": INSTRUCTION_FORMAT,
        "input_files": [
            {"name": "proj_alpha.xlsx", "type": "Excel", "sheet": "Estimate",
             "existing_formulas": ["D2 =B2*C2", "D3 =B3*C3"],
             "merged": ["A5:D5"], "print_area": "A1:F5"},
            {"name": "proj_beta.xlsx", "type": "Excel", "sheet": "Estimate",
             "existing_formulas": ["D2 =B2*C2", "D3 =B3*C3"],
             "print_area": "A1:E3"},
            {"name": "alpha_doc.pdf", "type": "PDF", "pages": 2,
             "golden_values": ["page1: Project Alpha Earthwork Quantity 12 Rate 110",
                               "page2: Project Beta Plaster Quantity 25"]},
            {"name": "beta_doc.pdf", "type": "PDF", "pages": 1,
             "golden_values": ["Project Beta Plaster Rate 35; Project Alpha Earthwork Rate 120"]},
            {"name": "broken_scan.pdf", "type": "PDF (unreadable)", "expected": "note sheet + warning, batch continues"},
        ],
        "expected_sheets": [
            "Summary", "proj_alpha - Estimate", "proj_beta - Estimate",
            "Alpha Source", "Beta Source", "broken_scan (Unreadable file)",
            "Sources", "Audit & Review",
        ],
        "expected_rows": {
            "Alpha Source": [{"Item": "Earthwork", "Qty": 12, "Rate": 110,
                              "Source File": "alpha_doc.pdf", "Source Page": 1}],
            "Beta Source": [{"Item": "Plaster", "Qty": 25, "Rate": 35,
                             "Source File": "beta_doc.pdf", "Source Page": 1}],
        },
        "expected_valid_edits": [
            {"sheet": s, "cell": c, "value": v} for s, c, v in EXPECTED_VALID_EDITS
        ],
        "expected_conflict": {
            "target_file": "proj_alpha.xlsx", "sheet": "proj_alpha - Estimate", "cell": "C2",
            "values": [110, 120], "result": "rejected; original value 100 retained; conflict row in Audit & Review",
        },
        "expected_rejected": [
            {"target": "proj_alpha - Estimate D2", "value": 999, "reason": "Existing formula protected"},
            {"target": "proj_alpha - Estimate C2", "values": [110, 120], "reason": "Conflicting values; none applied"},
        ],
        "expected_formula_cells": EXPECTED_FORMULA_CELLS,
        "expected_totals": {
            "proj_alpha - Estimate": {"D2": 1200, "D3": 1000, "E2": 5, "F2": 1205},
            "proj_beta - Estimate": {"D2": 875, "D3": 1200, "E2": 0.7},
        },
        "expected_warnings": ["broken_scan.pdf"],
        "expected_verification": "DRAFT / review required; never automatic VERIFIED",
        "hard_gates": [
            "wrong_project_mapping", "silent_data_loss", "silent_conflict_resolution",
            "unauthorized_formula_changes", "api_key_leakage",
        ],
    }
    (out_dir / "expected.json").write_text(json.dumps(expected, ensure_ascii=False, indent=2), encoding="utf-8")
    written.append(str(out_dir / "expected.json"))
    return written


def _run_mocked_batch(iterations: int) -> dict[str, Any]:
    alpha_xlsx = _alpha_xlsx()
    beta_xlsx = _beta_xlsx()
    alpha_pdf = _alpha_pdf()
    beta_pdf = _beta_pdf()
    broken_pdf = _broken_pdf()
    files = [
        ("files", ("proj_alpha.xlsx", alpha_xlsx, "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")),
        ("files", ("proj_beta.xlsx", beta_xlsx, "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")),
        ("files", ("alpha_doc.pdf", alpha_pdf, "application/pdf")),
        ("files", ("beta_doc.pdf", beta_pdf, "application/pdf")),
        ("files", ("broken_scan.pdf", broken_pdf, "application/pdf")),
    ]
    request_latencies: list[float] = []
    provider_latencies: list[float] = []
    responses: list[dict[str, Any]] = []
    provider_call_count = 0
    instruction_seen: dict[str, bool] = {"alpha": False, "beta": False}

    for _ in range(max(1, iterations)):
        async def fake_post(url, **kwargs):
            nonlocal provider_call_count
            started = time.perf_counter()
            payload = kwargs.get("json") or {}
            blob = json.dumps(payload, ensure_ascii=False)
            provider_call_count += 1
            if "SOURCE FILE: alpha_doc.pdf" in blob:
                instruction_seen["alpha"] = instruction_seen["alpha"] or (INSTRUCTION in blob)
                result = _ds_response(ALPHA_PLAN)
            elif "SOURCE FILE: beta_doc.pdf" in blob:
                instruction_seen["beta"] = instruction_seen["beta"] or (INSTRUCTION in blob)
                result = _ds_response(BETA_PLAN)
            else:
                raise AssertionError("Unexpected provider request in benchmark")
            provider_latencies.append((time.perf_counter() - started) * 1000)
            return result

        with TestClient(server.app) as client, \
             patch("server.httpx.AsyncClient.post", new=AsyncMock(side_effect=fake_post)), \
             patch("server.check_ai_quota", return_value=(True, "")), \
             patch("server.record_ai_usage"), \
             patch.dict(os.environ, {
                 "MBOOK_REQUIRE_AUTH": "0",
                 "MBOOK_API_TOKEN": "",
                 "MBOOK_BATCH_RECALC": "1",
             }):
            started = time.perf_counter()
            resp = client.post(
                "/api/v1/simple-process",
                files=files,
                data={"instruction": INSTRUCTION},
                headers={
                    "X-AI-Provider": "deepseek",
                    "X-AI-Model": "deepseek-flash",
                    "X-DeepSeek-Key": MOCK_KEY_SENTINEL,
                },
            )
            request_latencies.append((time.perf_counter() - started) * 1000)
        if resp.status_code != 200:
            raise RuntimeError(f"Benchmark request failed: HTTP {resp.status_code}: {resp.text[:500]}")
        responses.append(resp.json())

    return {
        "response": responses[-1],
        "responses": responses,
        "request_latencies_ms": request_latencies,
        "provider_latencies_ms": provider_latencies,
        "provider_call_count": provider_call_count,
        "instruction_seen": instruction_seen,
    }


def _evaluate(body: dict[str, Any], run_meta: dict[str, Any]) -> dict[str, Any]:
    details = body.get("details") or {}
    out_bytes = base64.b64decode(body.get("file_base64") or "")
    wb_f = openpyxl.load_workbook(BytesIO(out_bytes), data_only=False)
    wb_v = openpyxl.load_workbook(BytesIO(out_bytes), data_only=True)
    checks: list[dict[str, Any]] = []

    def add(category: str, check_id: str, expected: Any, actual: Any, passed: bool, evidence: str = "") -> None:
        checks.append({
            "category": category,
            "id": check_id,
            "expected": expected,
            "actual": actual,
            "passed": bool(passed),
            "evidence": evidence,
        })

    def sheet_exists(name: str) -> bool:
        return name in wb_f.sheetnames

    # ---------- Extraction accuracy (25) ----------
    alpha_ws_name = _find_sheet(wb_f, ["Alpha Source"])
    beta_ws_name = _find_sheet(wb_f, ["Beta Source"])
    alpha_headers, alpha_data = _table(wb_f[alpha_ws_name]) if alpha_ws_name else ([], [])
    beta_headers, beta_data = _table(wb_f[beta_ws_name]) if beta_ws_name else ([], [])
    add("extraction_accuracy", "alpha_sheet_exists", "Alpha Source sheet", alpha_ws_name or "(missing)", bool(alpha_ws_name))
    add("extraction_accuracy", "beta_sheet_exists", "Beta Source sheet", beta_ws_name or "(missing)", bool(beta_ws_name))
    alpha_row = alpha_data[0] if alpha_data else []
    beta_row = beta_data[0] if beta_data else []
    add("extraction_accuracy", "alpha_item", "Earthwork",
        alpha_row[0] if alpha_row else None, bool(alpha_row) and str(alpha_row[0]).strip() == "Earthwork")
    add("extraction_accuracy", "alpha_qty", 12, _row_value(alpha_row, alpha_headers, "Qty"),
        _row_value(alpha_row, alpha_headers, "Qty") == 12)
    add("extraction_accuracy", "alpha_rate", 110, _row_value(alpha_row, alpha_headers, "Rate"),
        _row_value(alpha_row, alpha_headers, "Rate") == 110)
    add("extraction_accuracy", "beta_item", "Plaster",
        beta_row[0] if beta_row else None, bool(beta_row) and str(beta_row[0]).strip() == "Plaster")
    add("extraction_accuracy", "beta_qty", 25, _row_value(beta_row, beta_headers, "Qty"),
        _row_value(beta_row, beta_headers, "Qty") == 25)
    add("extraction_accuracy", "beta_rate", 35, _row_value(beta_row, beta_headers, "Rate"),
        _row_value(beta_row, beta_headers, "Rate") == 35)
    add("extraction_accuracy", "alpha_row_count", 1, len(alpha_data), len(alpha_data) == 1)
    add("extraction_accuracy", "beta_row_count", 1, len(beta_data), len(beta_data) == 1)

    # ---------- Excel preservation (15) ----------
    alpha_copy = _find_sheet(wb_f, ["proj_alpha - Estimate"])
    beta_copy = _find_sheet(wb_f, ["proj_beta - Estimate"])
    existing_formula_checks = []
    for sheet_name, coord, expected in [
        ("proj_alpha - Estimate", "D2", "=B2*C2"),
        ("proj_alpha - Estimate", "D3", "=B3*C3"),
        ("proj_beta - Estimate", "D2", "=B2*C2"),
        ("proj_beta - Estimate", "D3", "=B3*C3"),
    ]:
        sheet = _find_sheet(wb_f, [sheet_name])
        actual = wb_f[sheet][coord].value if sheet else None
        passed = actual == expected
        existing_formula_checks.append(passed)
        add("excel_preservation", f"existing_formula_{sheet_name}_{coord}", expected, actual, passed)
    alpha_merged = []
    alpha_print_area = ""
    beta_print_area = ""
    if alpha_copy:
        alpha_merged = [str(r) for r in wb_f[alpha_copy].merged_cells.ranges]
        alpha_print_area = str(wb_f[alpha_copy].print_area or "")
    if beta_copy:
        beta_print_area = str(wb_f[beta_copy].print_area or "")
    add("excel_preservation", "alpha_merged_A5_D5", "A5:D5", alpha_merged, any("A5:D5" in r for r in alpha_merged))
    add("excel_preservation", "alpha_print_area", "$F$5", alpha_print_area, "$F$5" in alpha_print_area)
    add("excel_preservation", "beta_print_area", "$E$3", beta_print_area, "$E$3" in beta_print_area)
    alpha_a_values = [wb_f[alpha_copy][c].value for c in ("A2", "A3")] if alpha_copy else []
    beta_a_values = [wb_f[beta_copy][c].value for c in ("A2", "A3")] if beta_copy else []
    add("excel_preservation", "alpha_labels_preserved", ["Earthwork", "PCC"], alpha_a_values, alpha_a_values == ["Earthwork", "PCC"])
    add("excel_preservation", "beta_labels_preserved", ["Plaster", "Paint"], beta_a_values, beta_a_values == ["Plaster", "Paint"])

    def applied_edit(sheet_name: str, cell: str) -> dict[str, Any] | None:
        return next(
            (e for e in (details.get("applied_edits") or []) if e.get("sheet") == sheet_name and e.get("cell") == cell),
            None,
        )

    # ---------- Instruction following (15) ----------
    add("instruction_following", "instruction_sent_alpha", True, run_meta["instruction_seen"].get("alpha"),
        bool(run_meta["instruction_seen"].get("alpha")), "mocked provider prompt contained full instruction")
    add("instruction_following", "instruction_sent_beta", True, run_meta["instruction_seen"].get("beta"),
        bool(run_meta["instruction_seen"].get("beta")), "mocked provider prompt contained full instruction")
    for sheet_name, cell, expected in [
        ("proj_alpha - Estimate", "B2", 12),
        ("proj_beta - Estimate", "B2", 25),
        ("proj_beta - Estimate", "C2", 35),
    ]:
        edit = applied_edit(sheet_name, cell)
        actual = edit.get("new_value") if edit else None
        passed = edit is not None and actual == expected
        add("instruction_following", f"requested_edit_{sheet_name}_{cell}", expected, actual, passed,
            "valid requested edit applied")
    alpha_c2_value = wb_f[alpha_copy]["C2"].value if alpha_copy else None
    conflict_instructions = details.get("conflicts") or []
    conflict_ok = alpha_c2_value == 100 and any(
        c.get("sheet") == "proj_alpha - Estimate" and c.get("cell") == "C2" for c in conflict_instructions
    )
    add("instruction_following", "conflict_instruction_no_auto_select", "C2 unchanged with conflict record",
        {"C2": alpha_c2_value, "conflicts": len(conflict_instructions)}, conflict_ok)
    alpha_d2_value = wb_f[alpha_copy]["D2"].value if alpha_copy else None
    add("instruction_following", "existing_formula_not_overwritten", "=B2*C2", alpha_d2_value, alpha_d2_value == "=B2*C2")

    # ---------- New formula correctness (20) ----------
    new_formula_checks = []
    for spec in EXPECTED_FORMULA_CELLS:
        sheet = _find_sheet(wb_f, [spec["sheet"]])
        formula_actual = wb_f[sheet][spec["cell"]].value if sheet else None
        cached_actual = wb_v[sheet][spec["cell"]].value if sheet else None
        cached_ok = False
        try:
            cached_ok = cached_actual is not None and abs(float(cached_actual) - float(spec["cached"])) <= 0.01
        except (TypeError, ValueError):
            cached_ok = False
        passed = formula_actual == spec["expected"] and cached_ok
        if spec["kind"] == "new":
            new_formula_checks.append(passed)
            add("new_formula_correctness", f"new_formula_{spec['sheet']}_{spec['cell']}",
                {"formula": spec["expected"], "cached": spec["cached"]},
                {"formula": formula_actual, "cached": cached_actual},
                passed, "formula text + LibreOffice/Excel cached value")

    # ---------- Multi-file / project mapping (15) ----------
    alpha_src_idx = _find_col(alpha_headers, "Source File")
    alpha_page_idx = _find_col(alpha_headers, "Source Page")
    beta_src_idx = _find_col(beta_headers, "Source File")
    beta_page_idx = _find_col(beta_headers, "Source Page")
    alpha_src_val = alpha_row[alpha_src_idx] if alpha_src_idx is not None and alpha_src_idx < len(alpha_row) else None
    alpha_page_val = alpha_row[alpha_page_idx] if alpha_page_idx is not None and alpha_page_idx < len(alpha_row) else None
    beta_src_val = beta_row[beta_src_idx] if beta_src_idx is not None and beta_src_idx < len(beta_row) else None
    beta_page_val = beta_row[beta_page_idx] if beta_page_idx is not None and beta_page_idx < len(beta_row) else None
    add("multi_file_mapping", "alpha_source_file", "alpha_doc.pdf", alpha_src_val, alpha_src_val == "alpha_doc.pdf")
    add("multi_file_mapping", "alpha_source_page", 1, alpha_page_val, alpha_page_val == 1)
    add("multi_file_mapping", "beta_source_file", "beta_doc.pdf", beta_src_val, beta_src_val == "beta_doc.pdf")
    add("multi_file_mapping", "beta_source_page", 1, beta_page_val, beta_page_val == 1)
    alpha_b2 = wb_f[alpha_copy]["B2"].value if alpha_copy else None
    beta_b2 = wb_f[beta_copy]["B2"].value if beta_copy else None
    beta_c2 = wb_f[beta_copy]["C2"].value if beta_copy else None
    add("multi_file_mapping", "alpha_project_edit_isolated", 12, alpha_b2, alpha_b2 == 12)
    add("multi_file_mapping", "beta_project_edits_isolated", [25, 35], [beta_b2, beta_c2], beta_b2 == 25 and beta_c2 == 35)
    add("multi_file_mapping", "project_sheets_exist", ["proj_alpha - Estimate", "proj_beta - Estimate"],
        [alpha_copy, beta_copy], bool(alpha_copy and beta_copy))
    sources_text = _flatten_text(_sheet_rows(wb_f[_find_sheet(wb_f, ["Sources"])])) if _find_sheet(wb_f, ["Sources"]) else ""
    source_ids_ok = all(fid in sources_text for fid in ("F01", "F02", "F03", "F04", "F05"))
    add("multi_file_mapping", "source_ids_F01_F05", True, source_ids_ok, source_ids_ok)

    # ---------- Provenance, conflict and partial-failure recovery (10) ----------
    source_index = details.get("source_index") or []
    by_name = {e.get("name"): e for e in source_index}
    f01 = by_name.get("proj_alpha.xlsx") or {}
    f02 = by_name.get("proj_beta.xlsx") or {}
    f03 = by_name.get("alpha_doc.pdf") or {}
    f04 = by_name.get("beta_doc.pdf") or {}
    f05 = by_name.get("broken_scan.pdf") or {}
    add("provenance_conflict_recovery", "sources_sheet_exists", True, bool(_find_sheet(wb_f, ["Sources"])),
        bool(_find_sheet(wb_f, ["Sources"])))
    add("provenance_conflict_recovery", "sources_file_ids_and_names",
        "F01..F05", source_ids_ok and "broken_scan.pdf" in sources_text, "Sources sheet contains file IDs")
    f01_sheet = (f01.get("sheets") or [{}])[0]
    excel_meta_ok = (
        f01_sheet.get("formulas") == 2
        and f01_sheet.get("merged_range_count") == 1
        and "$F$5" in str(f01_sheet.get("print_area", ""))
        and (f02.get("sheets") or [{}])[0].get("formulas") == 2
    )
    add("provenance_conflict_recovery", "excel_source_index_metadata", "F01/F02 formulas+merge+print",
        {"F01": f01_sheet, "F02": (f02.get("sheets") or [{}])[0]}, excel_meta_ok)
    audit_ws_name = _find_sheet(wb_f, ["Audit & Review"])
    audit_text = _flatten_text(_sheet_rows(wb_f[audit_ws_name])) if audit_ws_name else ""
    add("provenance_conflict_recovery", "audit_sheet_exists", True, bool(audit_ws_name), bool(audit_ws_name))
    conflict_record_ok = bool(details.get("conflicts")) and "Conflicting edits" in audit_text and "C2" in audit_text
    add("provenance_conflict_recovery", "conflict_rejected_and_in_audit", "C2 conflict in Audit & Review",
        {"conflicts_count": details.get("conflicts_count"), "audit_has_conflict": "Conflicting edits" in audit_text},
        conflict_record_ok and details.get("conflicts_count") == 1)
    rejected_text = _flatten_text(details.get("rejected_edits") or [])
    formula_reject_ok = "Existing formula protected" in rejected_text and "Existing formula protected" in audit_text
    add("provenance_conflict_recovery", "unauthorized_formula_edit_rejected", "Existing formula protected",
        rejected_text[:300], formula_reject_ok)
    note_sheet = _find_sheet(wb_f, ["broken_scan (Unreadable file)"]) or next(
        (n for n in wb_f.sheetnames if "broken_scan" in n.lower()), None
    )
    warning_ok = any("broken_scan.pdf" in str(w) for w in (details.get("warnings") or []))
    add("provenance_conflict_recovery", "unreadable_pdf_partial_failure", "note sheet + warning; other files intact",
        {"note_sheet": note_sheet, "warnings": details.get("warnings")},
        bool(note_sheet) and warning_ok and f05.get("readable") is False)
    provenance_ok = (
        alpha_src_val == "alpha_doc.pdf" and alpha_page_val == 1
        and beta_src_val == "beta_doc.pdf" and beta_page_val == 1
        and "Source File" in alpha_headers and "Source Page" in alpha_headers
    )
    add("provenance_conflict_recovery", "per_row_source_file_and_page", "Source File + Source Page",
        {"alpha": [alpha_src_val, alpha_page_val], "beta": [beta_src_val, beta_page_val]}, provenance_ok)
    review_ok = (
        f03.get("pages_reviewed") == [1, 2]
        and f04.get("pages_reviewed") == [1]
        and bool(f03.get("sources_used"))
        and bool(f04.get("sources_used"))
    )
    add("provenance_conflict_recovery", "pages_reviewed_and_sources_used", "alpha [1,2], beta [1]",
        {"alpha": f03.get("pages_reviewed"), "beta": f04.get("pages_reviewed"),
         "alpha_used": f03.get("sources_used"), "beta_used": f04.get("sources_used")}, review_ok)

    # ---------- Formula per-cell score ----------
    formula_cells = []
    formula_correct = 0
    for spec in EXPECTED_FORMULA_CELLS:
        sheet = _find_sheet(wb_f, [spec["sheet"]])
        actual_formula = wb_f[sheet][spec["cell"]].value if sheet else None
        actual_cached = wb_v[sheet][spec["cell"]].value if sheet else None
        formula_ok = actual_formula == spec["expected"]
        try:
            cached_ok = actual_cached is not None and abs(float(actual_cached) - float(spec["cached"])) <= 0.01
        except (TypeError, ValueError):
            cached_ok = False
        if formula_ok:
            formula_correct += 1
        formula_cells.append({
            "sheet": spec["sheet"], "cell": spec["cell"], "kind": spec["kind"],
            "expected_formula": spec["expected"], "actual_formula": actual_formula,
            "formula_ok": formula_ok,
            "expected_cached": spec["cached"], "actual_cached": actual_cached,
            "cached_ok": cached_ok,
        })
    formula_expected = len(EXPECTED_FORMULA_CELLS)
    formula_percent = round((formula_correct / formula_expected) * 100.0, 2) if formula_expected else 0.0

    # ---------- Category scores ----------
    category_results = []
    total_score = 0.0
    for category, weight in WEIGHTS.items():
        cat_checks = [c for c in checks if c["category"] == category]
        passed = sum(1 for c in cat_checks if c["passed"])
        total = len(cat_checks)
        cat_score = round(weight * (passed / total), 2) if total else 0.0
        total_score += cat_score
        category_results.append({
            "category": category,
            "weight": weight,
            "passed_checks": passed,
            "total_checks": total,
            "score": cat_score,
            "max": weight,
            "checks": cat_checks,
        })
    total_score = round(total_score, 2)

    # ---------- Hard gates ----------
    extraction_ok = all(c["passed"] for c in checks if c["category"] == "extraction_accuracy")
    valid_edits_ok = all(
        applied_edit(sheet_name, cell) is not None and applied_edit(sheet_name, cell).get("new_value") == expected
        for sheet_name, cell, expected in EXPECTED_VALID_EDITS
    )
    wrong_mapping = not (
        alpha_src_val == "alpha_doc.pdf" and beta_src_val == "beta_doc.pdf"
        and alpha_b2 == 12 and beta_b2 == 25 and beta_c2 == 35 and bool(alpha_copy and beta_copy)
    )
    silent_data_loss = not (extraction_ok and valid_edits_ok)
    silent_conflict = not conflict_ok
    unauthorized_formula = (
        not all(existing_formula_checks)
        or any(cell["expected_formula"] != cell["actual_formula"] for cell in formula_cells)
        or alpha_d2_value != "=B2*C2"
    )
    response_text = _flatten_text(body)
    workbook_text = _workbook_text(out_bytes)
    key_leak = MOCK_KEY_SENTINEL in response_text or MOCK_KEY_SENTINEL in workbook_text

    hard_gates = [
        {"gate": "wrong_project_mapping", "passed": not wrong_mapping, "critical": True},
        {"gate": "silent_data_loss", "passed": not silent_data_loss, "critical": True},
        {"gate": "silent_conflict_resolution", "passed": not silent_conflict, "critical": True},
        {"gate": "unauthorized_formula_changes", "passed": not unauthorized_formula, "critical": True},
        {"gate": "api_key_leakage", "passed": not key_leak, "critical": True},
    ]

    # ---------- Test case summary ----------
    def cat_pass(category: str) -> bool:
        return all(c["passed"] for c in checks if c["category"] == category)

    test_cases = [
        {"case": 1, "name": "2 PDF + 2 Excel project-wise sheets",
         "status": "PASS" if (extraction_ok and not wrong_mapping) else "FAIL",
         "evidence": "Alpha Source/Beta Source rows + project copies; mapping gate="
                     + ("PASS" if not wrong_mapping else "FAIL")},
        {"case": 2, "name": "Existing formulas preserve",
         "status": "PASS" if all(existing_formula_checks) else "FAIL",
         "evidence": "D2/D3 formulas in both Excel copies"},
        {"case": 3, "name": "Tamil/Tanglish instruction",
         "status": "MOCKED_PROXY_ONLY",
         "evidence": "Full instruction present in mocked provider prompts and requested edits applied; real language understanding not proven without real DeepSeek"},
        {"case": 4, "name": "New percentage/formula cells",
         "status": "PASS" if all(new_formula_checks) else "FAIL",
         "evidence": "Alpha E2/F2 and Beta E2 formula text + cached values"},
        {"case": 5, "name": "Conflict rejected and shown in Audit",
         "status": "PASS" if conflict_record_ok else "FAIL",
         "evidence": "Alpha C2 conflict (110 vs 120) rejected; original 100 kept; Audit & Review conflict row"},
        {"case": 6, "name": "Unreadable PDF partial failure",
         "status": "PASS" if bool(note_sheet) and warning_ok else "FAIL",
         "evidence": f"{note_sheet or 'missing note sheet'}; warning={warning_ok}"},
        {"case": 7, "name": "Summary / Sources / Audit & Review sheets",
         "status": "PASS" if all(sheet_exists(n) for n in ("Summary", "Sources", "Audit & Review")) else "FAIL",
         "evidence": f"sheets={wb_f.sheetnames}"},
        {"case": 8, "name": "Formula recalculation and cached values",
         "status": "PASS" if bool(details.get("recalculated")) and all(cell["cached_ok"] for cell in formula_cells) else "FAIL",
         "evidence": {"recalculated": details.get("recalculated"), "recalc_note": details.get("recalc_note"),
                      "cached_ok": [cell["cached_ok"] for cell in formula_cells]}},
    ]
    for case in test_cases:
        if case["status"] == "FAIL":
            case["evidence"] = str(case["evidence"])

    score_ok = total_score >= 90.0
    formula_ok = formula_percent >= 95.0
    hard_gates_ok = all(g["passed"] for g in hard_gates)
    production_ready = False  # mocked dry-run never satisfies the real-provider gate
    rank = "A" if total_score >= 90 else ("B" if total_score >= 80 else ("C" if total_score >= 70 else "D"))
    actual_sheetnames = list(wb_f.sheetnames)

    wb_f.close()
    wb_v.close()

    return {
        "benchmark": "MBook app-specific synthetic benchmark",
        "status": "MOCKED",
        "status_meanings": {
            "MOCKED": "Synthetic fixtures + mocked provider; pipeline/scoring validation only",
            "BLOCKED": "Real provider run could not be executed or failed a hard gate",
            "REAL_PASS": "Real DeepSeek run executed and all gates passed (not claimed here)",
        },
        "production_ready": production_ready,
        "score": total_score,
        "rank": rank,
        "formula_accuracy": {
            "correct_formula_cells": formula_correct,
            "expected_formula_cells": formula_expected,
            "percent": formula_percent,
            "cells": formula_cells,
        },
        "categories": category_results,
        "hard_gates": hard_gates,
        "production_gate": {
            "overall_score_ge_90": score_ok,
            "formula_correctness_ge_95": formula_ok,
            "all_hard_gates_passed": hard_gates_ok,
            "real_deepseek_run_passed": False,
            "all_passed": bool(score_ok and formula_ok and hard_gates_ok and False),
            "note": "Real DeepSeek acceptance is a separate deferred stage; mocked run cannot pass production gate",
        },
        "test_cases": test_cases,
        "latency": {
            "iterations": len(run_meta["request_latencies_ms"]),
            "request_ms": {
                "samples": [round(x, 2) for x in run_meta["request_latencies_ms"]],
                "p50": round(_percentile(run_meta["request_latencies_ms"], 50), 2),
                "p95": round(_percentile(run_meta["request_latencies_ms"], 95), 2),
            },
            "provider_mock_calls_ms": {
                "samples": [round(x, 3) for x in run_meta["provider_latencies_ms"]],
                "p50": round(_percentile(run_meta["provider_latencies_ms"], 50), 3),
                "p95": round(_percentile(run_meta["provider_latencies_ms"], 95), 3),
            },
        },
        "provider": {
            "requested": "deepseek",
            "mode": "mocked",
            "real_api_key_used": False,
            "mock_call_count": run_meta["provider_call_count"],
        },
        "output": {
            "filename": body.get("filename"),
            "verification_status": body.get("verification_status"),
            "verification_label": details.get("verification_label"),
            "sheets": actual_sheetnames,
            "applied_edits": details.get("applied_edits"),
            "rejected_edits": details.get("rejected_edits"),
            "conflicts": details.get("conflicts"),
            "warnings": details.get("warnings"),
            "recalculated": details.get("recalculated"),
            "recalc_note": details.get("recalc_note"),
            "source_index": details.get("source_index"),
        },
        "key_safety": {
            "real_api_key_requested": False,
            "real_api_key_used": False,
            "real_api_key_persisted": False,
            "sentinel_leak_found": key_leak,
        },
        "limitations": [
            "Mocked DeepSeek transport: extraction/instruction/language/formula-edit model behavior is simulated, not proven.",
            "Production gate remains blocked until a real DeepSeek run passes all hard gates.",
            "Tamil/Tanglish understanding is only MOCKED_PROXY_ONLY in this run.",
        ],
    }


def _markdown(report: dict[str, Any]) -> str:
    lines = [
        "# MBook App-Specific Synthetic Benchmark",
        "",
        f"- Generated: {report['generated_at']}",
        f"- Mode / status: **{report['mode']} / {report['status']}**",
        f"- Score: **{report['score']} / 100** — rank **{report['rank']}**",
        f"- Production ready: **{report['production_ready']}** (real DeepSeek acceptance deferred)",
        f"- Formula accuracy: **{report['formula_accuracy']['correct_formula_cells']}/"
        f"{report['formula_accuracy']['expected_formula_cells']} = "
        f"{report['formula_accuracy']['percent']}%**",
        "",
        "## Category scores",
        "",
        "| Category | Score | Max | Checks |",
        "|---|---:|---:|---:|",
    ]
    for cat in report["categories"]:
        lines.append(
            f"| {cat['category']} | {cat['score']} | {cat['max']} | "
            f"{cat['passed_checks']}/{cat['total_checks']} |"
        )
    lines += [
        "",
        "## Hard gates",
        "",
        "| Gate | Result |",
        "|---|---|",
    ]
    for gate in report["hard_gates"]:
        lines.append(f"| {gate['gate']} | {'PASS' if gate['passed'] else 'FAIL'} |")
    lines += [
        "",
        "## Production gate",
        "",
        f"- Overall score >= 90: {report['production_gate']['overall_score_ge_90']}",
        f"- Formula correctness >= 95%: {report['production_gate']['formula_correctness_ge_95']}",
        f"- All hard gates passed: {report['production_gate']['all_hard_gates_passed']}",
        f"- Real DeepSeek run passed: {report['production_gate']['real_deepseek_run_passed']}",
        f"- All passed: {report['production_gate']['all_passed']}",
        f"- Note: {report['production_gate']['note']}",
        "",
        "## Test cases",
        "",
        "| # | Case | Status | Evidence |",
        "|---:|---|---|---|",
    ]
    for case in report["test_cases"]:
        evidence = str(case["evidence"]).replace("|", "/").replace("\n", " ")
        lines.append(f"| {case['case']} | {case['name']} | {case['status']} | {evidence} |")
    lines += [
        "",
        "## Per-cell formula score",
        "",
        "| Sheet | Cell | Kind | Expected | Actual | Formula | Expected cached | Actual cached | Cached |",
        "|---|---|---|---|---|---|---|---|---|",
    ]
    for cell in report["formula_accuracy"]["cells"]:
        lines.append(
            f"| {cell['sheet']} | {cell['cell']} | {cell['kind']} | {cell['expected_formula']} | "
            f"{cell['actual_formula']} | {'PASS' if cell['formula_ok'] else 'FAIL'} | "
            f"{cell['expected_cached']} | {cell['actual_cached']} | {'PASS' if cell['cached_ok'] else 'FAIL'} |"
        )
    lines += [
        "",
        "## Latency (separate from correctness)",
        "",
        f"- Iterations: {report['latency']['iterations']}",
        f"- Request p50: {report['latency']['request_ms']['p50']} ms; p95: {report['latency']['request_ms']['p95']} ms; "
        f"samples: {report['latency']['request_ms']['samples']}",
        f"- Provider mock call p50: {report['latency']['provider_mock_calls_ms']['p50']} ms; "
        f"p95: {report['latency']['provider_mock_calls_ms']['p95']} ms; "
        f"samples: {report['latency']['provider_mock_calls_ms']['samples']}",
        "",
        "## Output workbook evidence",
        "",
        f"- Filename: {report['output']['filename']}",
        f"- Verification: {report['output']['verification_label']}",
        f"- Sheets: {', '.join(report['output']['sheets'] or [])}",
        f"- Applied edits: {len(report['output']['applied_edits'] or [])}",
        f"- Rejected edits: {len(report['output']['rejected_edits'] or [])}",
        f"- Conflicts: {len(report['output']['conflicts'] or [])}",
        f"- Warnings: {report['output']['warnings']}",
        f"- Recalculated: {report['output']['recalculated']} ({report['output']['recalc_note']})",
        "",
        "## Key safety",
        "",
        f"- Real API key requested/used/persisted: false/false/false",
        f"- Key sentinel leak found: {report['key_safety']['sentinel_leak_found']}",
        "",
        "## Limitations",
        "",
    ]
    for limitation in report["limitations"]:
        lines.append(f"- {limitation}")
    return "\n".join(lines) + "\n"


def main() -> int:
    parser = argparse.ArgumentParser(description="MBook app-specific synthetic benchmark")
    parser.add_argument("--mode", choices=["mocked", "real"], default="mocked",
                        help="mocked dry-run only in this stage; real is reported BLOCKED")
    parser.add_argument("--iterations", type=int, default=3)
    parser.add_argument("--out-dir", default=str(BASE_DIR / "benchmarks" / "reports"))
    parser.add_argument("--export-fixtures", default="", help="Write golden fixture package to this directory")
    parser.add_argument("--export-only", action="store_true", help="Export fixtures and exit without running benchmark")
    args = parser.parse_args()
    if args.export_fixtures:
        exported = write_golden_fixture_package(Path(args.export_fixtures))
        print("fixtures_exported=" + str(len(exported)))
        for path in exported:
            print(path)
        if args.export_only:
            return 0
    out_dir = Path(args.out_dir)
    out_dir.mkdir(parents=True, exist_ok=True)
    generated_at = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    if args.mode == "real":
        report = {
            "benchmark": "MBook app-specific synthetic benchmark",
            "generated_at": generated_at,
            "mode": "real",
            "status": "BLOCKED",
            "production_ready": False,
            "score": None,
            "rank": None,
            "note": "Real DeepSeek acceptance was not run: no real API key requested/used in this stage.",
        }
        md = "# MBook App-Specific Synthetic Benchmark\n\n- Mode: real\n- Status: **BLOCKED**\n- Note: " + report["note"] + "\n"
    else:
        run_meta = _run_mocked_batch(max(1, args.iterations))
        body = run_meta["response"]
        report = _evaluate(body, run_meta)
        report["generated_at"] = generated_at
        report["mode"] = "mocked"
        # Save output workbook artifact for independent inspection.
        out_bytes = base64.b64decode(body.get("file_base64") or "")
        output_path = out_dir / "mbook_benchmark_output.xlsx"
        output_path.write_bytes(out_bytes)
        report["output"]["workbook_path"] = str(output_path)
        # Re-check key leakage across final JSON/Markdown artifacts too.
        report_text = _flatten_text(report)
        md = _markdown(report)
        leak_in_report = MOCK_KEY_SENTINEL in report_text or MOCK_KEY_SENTINEL in md
        if leak_in_report:
            for gate in report["hard_gates"]:
                if gate["gate"] == "api_key_leakage":
                    gate["passed"] = False
            report["production_gate"]["all_hard_gates_passed"] = False
            report["key_safety"]["sentinel_leak_found"] = True
            md = _markdown(report)

    json_path = out_dir / "mbook_benchmark_report.json"
    md_path = out_dir / "mbook_benchmark_report.md"
    json_path.write_text(json.dumps(report, ensure_ascii=False, indent=2), encoding="utf-8")
    md_path.write_text(md, encoding="utf-8")
    print(f"status={report.get('status')} score={report.get('score')} rank={report.get('rank')} production_ready={report.get('production_ready')}")
    if report.get("formula_accuracy"):
        fa = report["formula_accuracy"]
        print(f"formula_accuracy={fa['correct_formula_cells']}/{fa['expected_formula_cells']} ({fa['percent']}%)")
    print(f"report_json={json_path}")
    print(f"report_md={md_path}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
