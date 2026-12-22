"""Synthetic unit & regression tests for PDF Source + Excel Reference workflow (no paid API calls)."""
from __future__ import annotations

import base64
import json
import unittest
from io import BytesIO
from pathlib import Path
from unittest.mock import AsyncMock, MagicMock, patch

import fitz
import openpyxl
from fastapi.testclient import TestClient

import server
from pdf_excel_editor import apply_edit_plan_to_copy, inspect_reference_workbook


def _make_reference_xlsx() -> bytes:
    wb = openpyxl.Workbook()
    ws1 = wb.active
    ws1.title = "Estimate"
    ws1.merge_cells("A1:C1")
    ws1["A1"] = "Sample Reference Estimate"
    ws1["A2"] = "Item"
    ws1["B2"] = "Qty"
    ws1["C2"] = "Rate"
    ws1["D2"] = "Amount"
    ws1["A3"] = "Earthwork"
    ws1["B3"] = 10
    ws1["C3"] = 100
    ws1["D3"] = "=B3*C3"

    ws2 = wb.create_sheet("Notes")
    ws2["A1"] = "Keep this sheet intact"
    buf = BytesIO()
    wb.save(buf)
    return buf.getvalue()


def _make_text_pdf(text: str = "Page 1: Earthwork Qty 25 Rate 120") -> bytes:
    doc = fitz.open()
    page = doc.new_page()
    page.insert_text((72, 72), text)
    out = doc.tobytes()
    doc.close()
    return out


def _make_mixed_text_and_blank_pdf() -> bytes:
    doc = fitz.open()
    p1 = doc.new_page()
    p1.insert_text((72, 72), "Page 1 text content")
    doc.new_page()  # blank / scanned-like page 2
    out = doc.tobytes()
    doc.close()
    return out


def _make_blank_pdf() -> bytes:
    doc = fitz.open()
    doc.new_page()
    out = doc.tobytes()
    doc.close()
    return out


class PdfExcelEditTests(unittest.TestCase):
    def test_flash_scanned_reference_uses_image_and_writes_copy(self):
        response = MagicMock()
        response.json.return_value = {"choices": [{"message": {"content": json.dumps({
            "pages_reviewed": [1], "edits": [{"sheet": "Estimate", "cell": "B3", "value": 25, "source_page": 1}], "unresolved": []
        })}}]}
        with TestClient(server.app) as client, patch("server.httpx.AsyncClient.post", new=AsyncMock(return_value=response)) as call, patch("pdf_excel_editor.recalculate_xlsx_com", return_value=True):
            result = client.post("/api/v1/simple-process", files=[
                ("files", ("ref.xlsx", _make_reference_xlsx(), "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")),
                ("files", ("scan.pdf", _make_blank_pdf(), "application/pdf")),
            ], headers={"X-AI-Provider": "deepseek", "X-AI-Model": "deepseek-flash", "X-DeepSeek-Key": "sk-test"})
        self.assertEqual(result.status_code, 200, result.text)
        parts = call.await_args.kwargs["json"]["messages"][0]["content"]
        self.assertTrue(any(p["type"] == "image_url" for p in parts))
        workbook = openpyxl.load_workbook(BytesIO(base64.b64decode(result.json()["file_base64"])))
        self.assertEqual(workbook["Estimate"]["B3"].value, 25)
    def test_audit_workbook_called_with_path_no_audit_error(self):
        orig = _make_reference_xlsx()
        plan = {
            "edits": [{"sheet": "Estimate", "cell": "B3", "value": 25, "source_page": 1, "reason": "Qty update"}],
            "unresolved": [],
        }
        with patch("pdf_excel_editor.recalculate_xlsx_com", return_value=True):
            _, _, report = apply_edit_plan_to_copy(orig, "ref.xlsx", plan, total_pdf_pages=1, recalculate=True)
        self.assertNotIn("Audit error:", json.dumps(report.get("audit", {})))
        self.assertTrue(report["recalculated"])
        self.assertTrue(report["workbook_opened"])

    def test_recalculate_failure_marks_output_draft(self):
        orig = _make_reference_xlsx()
        plan = {
            "edits": [{"sheet": "Estimate", "cell": "B3", "value": 25, "source_page": 1, "reason": "Qty update"}],
            "unresolved": [],
        }
        with patch("pdf_excel_editor.recalculate_xlsx_com", side_effect=RuntimeError("No Excel/LibreOffice")):
            _, out_name, report = apply_edit_plan_to_copy(orig, "ref.xlsx", plan, total_pdf_pages=1, recalculate=True)
        self.assertFalse(report["recalculated"])
        self.assertEqual(report["verification_status"], "DRAFT")
        self.assertTrue(out_name.startswith("DRAFT_ref_"))

    def test_recalculation_false_marks_output_draft(self):
        plan = {
            "edits": [{"sheet": "Estimate", "cell": "B3", "value": 25, "source_page": 1}],
            "unresolved": [],
        }
        with patch("pdf_excel_editor.recalculate_xlsx_com", return_value=False):
            _, name, report = apply_edit_plan_to_copy(
                _make_reference_xlsx(), "ref.xlsx", plan, total_pdf_pages=1
            )
        self.assertFalse(report["recalculated"])
        self.assertEqual(report["verification_status"], "DRAFT")
        self.assertTrue(name.startswith("DRAFT_ref_"))

    def test_inspect_reference_workbook_truncation_flagged(self):
        orig = _make_reference_xlsx()
        spec = inspect_reference_workbook(orig, "ref.xlsx", max_cells_per_sheet=2)
        self.assertTrue(spec["has_truncated_sheets"])
        self.assertTrue(spec["sheets"][0]["truncated"])
        self.assertGreater(spec["sheets"][0]["omitted_cell_count"], 0)

    def test_xls_reference_converted_before_inspect_and_edit(self):
        xlsx_bytes = _make_reference_xlsx()

        def _fake_convert(src_path: str, dst_path: str) -> None:
            Path(dst_path).write_bytes(xlsx_bytes)

        with patch("pdf_excel_editor.convert_xls_to_xlsx", side_effect=_fake_convert) as m_conv, \
             patch("pdf_excel_editor.recalculate_xlsx_com", return_value=True):
            spec = inspect_reference_workbook(b"fake-xls-bytes", "legacy_ref.xls")
            self.assertEqual(spec["sheet_count"], 2)
            out_bytes, _, report = apply_edit_plan_to_copy(
                b"fake-xls-bytes",
                "legacy_ref.xls",
                {"edits": [{"sheet": "Estimate", "cell": "B3", "value": 30, "source_page": 1, "reason": "From PDF"}]},
                total_pdf_pages=1,
            )
            self.assertEqual(m_conv.call_count, 2)
            self.assertEqual(report["applied_count"], 1)
            wb_out = openpyxl.load_workbook(BytesIO(out_bytes), data_only=False)
            self.assertEqual(wb_out["Estimate"]["B3"].value, 30)

    def test_rejects_nan_infinity_duplicate_and_invalid_source_page(self):
        orig = _make_reference_xlsx()
        plan = {
            "edits": [
                {"sheet": "Estimate", "cell": "B3", "value": 25, "source_page": 1, "reason": "Valid"},
                {"sheet": "Estimate", "cell": "B3", "value": 99, "source_page": 1, "reason": "Duplicate target"},
                {"sheet": "Estimate", "cell": "C3", "value": float("nan"), "source_page": 1, "reason": "NaN"},
                {"sheet": "Estimate", "cell": "C4", "value": float("inf"), "source_page": 1, "reason": "Inf"},
                {"sheet": "Estimate", "cell": "A4", "value": "X", "source_page": 5, "reason": "Page out of range"},
                {"sheet": "Estimate", "cell": "A5", "value": "Y", "source_page": 0, "reason": "Zero page"},
                {"sheet": "Estimate", "cell": "A7", "value": "Z", "reason": "Missing source_page"},
                {"sheet": "Estimate", "cell": "B1", "value": "Oops", "source_page": 1, "reason": "Non-anchor merged cell"},
                {"sheet": "Estimate", "cell": "A6", "value": "import os; os.system('id')", "source_page": 1, "reason": "Code"},
                {"sheet": "Estimate", "cell": "D4", "value": '=HYPERLINK("http://evil")', "source_page": 1, "reason": "Unsafe formula"},
            ],
            "unresolved": [{"description": "Cement grade missing", "source_page": 1, "reason": "Ambiguous"}],
        }
        with patch("pdf_excel_editor.recalculate_xlsx_com", return_value=True):
            out_bytes, out_name, report = apply_edit_plan_to_copy(orig, "ref.xlsx", plan, total_pdf_pages=2)
        self.assertTrue(out_name.startswith("DRAFT_ref_"))
        self.assertEqual(report["applied_count"], 1)
        self.assertEqual(report["rejected_count"], 9)
        self.assertEqual(report["unresolved_count"], 1)

        wb_out = openpyxl.load_workbook(BytesIO(out_bytes), data_only=False)
        self.assertEqual(wb_out["Estimate"]["B3"].value, 25)
        self.assertEqual(wb_out["Estimate"]["D3"].value, "=B3*C3")
        self.assertEqual(wb_out["Notes"]["A1"].value, "Keep this sheet intact")

    def test_mixed_text_and_scanned_pdf_rejected_for_deepseek_pro(self):
        xlsx_bytes = _make_reference_xlsx()
        mixed_pdf = _make_mixed_text_and_blank_pdf()
        with TestClient(server.app) as client:
            r = client.post(
                "/api/v1/simple-process",
                files=[
                    ("files", ("ref.xlsx", xlsx_bytes, "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")),
                    ("files", ("mixed.pdf", mixed_pdf, "application/pdf")),
                ],
                data={"instruction": "Update qty"},
                headers={"X-Model-Preference": "deepseek-v4-pro", "X-DeepSeek-Key": "sk-test"},
            )
            self.assertEqual(r.status_code, 422)
            self.assertIn("2", r.json()["detail"])
            self.assertIn("Google Gemini", r.json()["detail"])

    def test_simple_process_pdf_plus_excel_strict_provider_and_mocked_deepseek(self):
        xlsx_bytes = _make_reference_xlsx()
        text_pdf = _make_text_pdf()
        blank_pdf = _make_blank_pdf()

        with TestClient(server.app) as client:
            r_bi = client.post(
                "/api/v1/simple-process",
                files=[
                    ("files", ("ref.xlsx", xlsx_bytes, "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")),
                    ("files", ("src.pdf", text_pdf, "application/pdf")),
                ],
                data={"instruction": "Update qty"},
                headers={"X-Model-Preference": "builtin"},
            )
            self.assertEqual(r_bi.status_code, 422)
            self.assertIn("DeepSeek", r_bi.json()["detail"])
            self.assertIn("Gemini", r_bi.json()["detail"])

            r_scan = client.post(
                "/api/v1/simple-process",
                files=[
                    ("files", ("ref.xlsx", xlsx_bytes, "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")),
                    ("files", ("scan.pdf", blank_pdf, "application/pdf")),
                ],
                data={"instruction": "Update qty"},
                headers={"X-Model-Preference": "deepseek-v4-pro", "X-DeepSeek-Key": "sk-test"},
            )
            self.assertEqual(r_scan.status_code, 422)
            self.assertIn("Google Gemini", r_scan.json()["detail"])

            mock_resp = MagicMock()
            mock_resp.raise_for_status = MagicMock()
            mock_resp.json.return_value = {
                "choices": [{
                    "message": {
                        "content": json.dumps({
                            "summary_en": "Updated B3 from PDF page 1.",
                            "summary_ta": "PDF பக்கம் 1 அடிப்படையில் B3 புதுப்பிக்கப்பட்டது.",
                            "pages_reviewed": [1],
                            "edits": [{"sheet": "Estimate", "cell": "B3", "value": 25, "source_page": 1, "reason": "From PDF"}],
                            "unresolved": [],
                        })
                    }
                }]
            }
            with patch("server.httpx.AsyncClient.post", new=AsyncMock(return_value=mock_resp)), \
                 patch("pdf_excel_editor.recalculate_xlsx_com", return_value=True):
                r_ok = client.post(
                    "/api/v1/simple-process",
                    files=[
                        ("files", ("ref.xlsx", xlsx_bytes, "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")),
                        ("files", ("src.pdf", text_pdf, "application/pdf")),
                    ],
                    data={"instruction": "Update qty in Estimate sheet"},
                    headers={"X-Model-Preference": "deepseek-flash", "X-DeepSeek-Key": "sk-test"},
                )
            self.assertEqual(r_ok.status_code, 200)
            body = r_ok.json()
            self.assertEqual(body["mode"], "pdf_excel_edit")
            self.assertEqual(body["details"]["applied_count"], 1)
            self.assertTrue(body["details"]["recalculated"])
            self.assertTrue(body["details"]["workbook_opened"])
            self.assertTrue(body["details"]["pdf_page_coverage_complete"])
            self.assertTrue(body["filename"].startswith(f"{body['verification_status']}_ref_"), body["filename"])
            out_bytes = base64.b64decode(body["file_base64"])
            self.assertTrue(out_bytes.startswith(b"PK"))

    def test_incomplete_pdf_page_coverage_forces_draft(self):
        xlsx_bytes = _make_reference_xlsx()
        two_page_pdf = _make_mixed_text_and_blank_pdf()
        # Gemini can inspect image-only pages, so mock its structured response but
        # deliberately omit page 2 from pages_reviewed.
        mock_resp = MagicMock()
        mock_resp.raise_for_status = MagicMock()
        mock_resp.json.return_value = {"candidates": [{"content": {"parts": [{"text": json.dumps({
            "summary_en": "Partial coverage",
            "summary_ta": "Partial coverage",
            "pages_reviewed": [1],
            "edits": [{"sheet": "Estimate", "cell": "B3", "value": 25, "source_page": 1, "reason": "PDF"}],
            "unresolved": [],
        })}]}}]}
        with TestClient(server.app) as client, \
             patch("server.httpx.AsyncClient.post", new=AsyncMock(return_value=mock_resp)), \
             patch("pdf_excel_editor.recalculate_xlsx_com", return_value=True), \
             patch("pdf_excel_editor.audit_workbook", return_value={"status": "PASS", "finding_count": 0, "findings": []}):
            response = client.post(
                "/api/v1/simple-process",
                files=[
                    ("files", ("ref.xlsx", xlsx_bytes, "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")),
                    ("files", ("src.pdf", two_page_pdf, "application/pdf")),
                ],
                data={"instruction": "Update qty"},
                headers={"X-AI-Provider": "gemini", "X-AI-Model": "gemini-2.5-flash", "X-Gemini-Key": "test"},
            )
        self.assertEqual(response.status_code, 200)
        body = response.json()
        self.assertEqual(body["verification_status"], "DRAFT")
        self.assertTrue(body["filename"].startswith("DRAFT_ref_"))
        self.assertFalse(body["details"]["pdf_page_coverage_complete"])


if __name__ == "__main__":
    unittest.main()
