"""Synthetic tests for Simple Mode multi-project / multi-file batch pipeline."""
from __future__ import annotations

import base64
import json
import unittest
from io import BytesIO
from unittest.mock import AsyncMock, MagicMock, patch

import fitz
import httpx
import openpyxl
from fastapi.testclient import TestClient

import server


def _xref(title: str, tag: str) -> bytes:
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Estimate"
    ws["A1"] = "Item"
    ws["B1"] = "Qty"
    ws["C1"] = "Rate"
    ws["A2"] = tag
    ws["B2"] = 10
    ws["C2"] = 100
    ws["D2"] = "=B2*C2"
    ws["E2"] = title
    out = BytesIO()
    wb.save(out)
    return out.getvalue()


def _text_pdf(text: str, pages: int = 1) -> bytes:
    doc = fitz.open()
    for i in range(pages):
        page = doc.new_page()
        page.insert_text((72, 72), text if pages == 1 else f"{text} page {i + 1}")
    out = doc.tobytes()
    doc.close()
    return out


def _blank_pdf(pages: int = 1) -> bytes:
    doc = fitz.open()
    for _ in range(pages):
        doc.new_page()
    out = doc.tobytes()
    doc.close()
    return out


def _ds_response(plan: dict) -> MagicMock:
    resp = MagicMock()
    resp.raise_for_status = MagicMock()
    resp.json.return_value = {"choices": [{"message": {"content": json.dumps(plan, ensure_ascii=False)}}]}
    return resp


def _gem_response(plan: dict) -> MagicMock:
    resp = MagicMock()
    resp.raise_for_status = MagicMock()
    resp.json.return_value = {"candidates": [{"content": {"parts": [{"text": json.dumps(plan, ensure_ascii=False)}]}}]}
    return resp


class MultiFileBatchTests(unittest.TestCase):
    def test_two_pdfs_two_excels_deepseek_combines_workbook(self):
        files = [
            ("files", ("proj_a.xlsx", _xref("Project A", "Earthwork"), "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")),
            ("files", ("proj_b.xlsx", _xref("Project B", "Brickwork"), "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")),
            ("files", ("pdf_a.pdf", _text_pdf("Project A Earthwork Qty 25 Rate 120"), "application/pdf")),
            ("files", ("pdf_b.pdf", _text_pdf("Project B Brickwork Qty 10 Rate 50"), "application/pdf")),
        ]

        async def fake_post(url, **kwargs):
            blob = json.dumps(kwargs.get("json") or {}, ensure_ascii=False)
            if "pdf_a.pdf" in blob:
                return _ds_response({
                    "summary_en": "Extracted Project A from PDF.",
                    "summary_ta": "PDF-ல் இருந்து Project A எடுக்கப்பட்டது.",
                    "sheets": [{"name": "Project A", "headers": ["Item", "Qty", "Rate"], "rows": [["Earthwork", 25, 120]]}],
                    "unresolved": [],
                })
            if "pdf_b.pdf" in blob:
                return _ds_response({
                    "summary_en": "Extracted Project B from PDF.",
                    "summary_ta": "PDF-ல் இருந்து Project B எடுக்கப்பட்டது.",
                    "sheets": [{"name": "Project B", "headers": ["Item", "Qty", "Rate"], "rows": [["Brickwork", 10, 50]]}],
                    "unresolved": [],
                })
            raise AssertionError(f"Unexpected DeepSeek payload: {blob[:300]}")

        post_mock = AsyncMock(side_effect=fake_post)
        with TestClient(server.app) as client, \
             patch("server.httpx.AsyncClient.post", new=post_mock), \
             patch("server.check_ai_quota", return_value=(True, "")), \
             patch("server.record_ai_usage"):
            resp = client.post(
                "/api/v1/simple-process",
                files=files,
                data={"instruction": "Extract project-wise tables into separate sheets"},
                headers={"X-AI-Provider": "deepseek", "X-AI-Model": "deepseek-flash", "X-DeepSeek-Key": "sk-multi-test"},
            )
        self.assertEqual(resp.status_code, 200, resp.text)
        body = resp.json()
        self.assertEqual(body["mode"], "multi_batch")
        self.assertEqual(body["verification_status"], "DRAFT")
        self.assertTrue(body["filename"].startswith("DRAFT_MultiProject_"), body["filename"])
        self.assertIn("DeepSeek", body["provider"])
        self.assertEqual(post_mock.await_count, 2, "Excel copies must not trigger AI calls")

        wb = openpyxl.load_workbook(BytesIO(base64.b64decode(body["file_base64"])), data_only=False)
        self.assertIn("Summary", wb.sheetnames)
        self.assertIn("Project A", wb.sheetnames)
        self.assertIn("Project B", wb.sheetnames)
        copy_a = next(n for n in wb.sheetnames if "proj_a" in n.lower() and "Estimate" in n)
        self.assertEqual(wb[copy_a]["A2"].value, "Earthwork")
        self.assertEqual(wb[copy_a]["D2"].value, "=B2*C2")
        self.assertEqual(wb[copy_a]["E2"].value, "Project A")
        copy_b = next(n for n in wb.sheetnames if "proj_b" in n.lower() and "Estimate" in n)
        self.assertEqual(wb[copy_b]["E2"].value, "Project B")
        rows_a = [[c.value for c in row] for row in wb["Project A"].iter_rows(min_row=1, max_row=4)]
        flat_a = [v for row in rows_a for v in row if v is not None]
        self.assertIn("Earthwork", flat_a)
        self.assertIn(25, flat_a)
        self.assertIn(120, flat_a)
        summary_text = " ".join(str(c.value) for row in wb["Summary"].iter_rows() for c in row if c.value)
        for filename in ("proj_a.xlsx", "proj_b.xlsx", "pdf_a.pdf", "pdf_b.pdf"):
            self.assertIn(filename, summary_text)

    def test_multi_file_local_backend_makes_zero_external_calls(self):
        files = [
            ("files", ("local_a.xlsx", _xref("Local A", "Excavation"), "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")),
            ("files", ("text.pdf", _text_pdf("Offline PDF page content"), "application/pdf")),
            ("files", ("scan.pdf", _blank_pdf(), "application/pdf")),
        ]
        no_ai = AsyncMock(side_effect=AssertionError("Local Backend must not call external AI"))
        with TestClient(server.app) as client, patch("server.httpx.AsyncClient.post", new=no_ai):
            resp = client.post(
                "/api/v1/simple-process",
                files=files,
                data={"instruction": "Combine all data"},
                headers={"X-AI-Provider": "builtin", "X-AI-Model": "builtin"},
            )
        self.assertEqual(resp.status_code, 200, resp.text)
        body = resp.json()
        self.assertEqual(body["mode"], "multi_batch_local")
        self.assertEqual(body["provider"], "Built-in Multi-file Engine")
        self.assertEqual(no_ai.await_count, 0)
        self.assertTrue(any("scanned" in w.lower() for w in body["details"]["warnings"]))
        wb = openpyxl.load_workbook(BytesIO(base64.b64decode(body["file_base64"])), data_only=False)
        self.assertIn("Summary", wb.sheetnames)
        self.assertTrue(any("local_a" in n and "Estimate" in n for n in wb.sheetnames))
        text_sheet = next(n for n in wb.sheetnames if "text" in n.lower() and "PDF" in n)
        values = [c.value for row in wb[text_sheet].iter_rows() for c in row if c.value is not None]
        self.assertTrue(any("Offline PDF page content" in str(v) for v in values))
        self.assertTrue(any("scan" in n.lower() for n in wb.sheetnames))

    def test_two_pdfs_two_excels_gemini_uses_inline_pdf_parts(self):
        files = [
            ("files", ("g_a.xlsx", _xref("G A", "Earthwork"), "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")),
            ("files", ("g_b.xlsx", _xref("G B", "Plaster"), "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")),
            ("files", ("g1.pdf", _text_pdf("Gemini project one"), "application/pdf")),
            ("files", ("g2.pdf", _text_pdf("Gemini project two"), "application/pdf")),
        ]
        seen_inline = []

        async def fake_post(url, **kwargs):
            payload = kwargs.get("json") or {}
            blob = json.dumps(payload, ensure_ascii=False)
            parts = payload.get("contents", [{}])[0].get("parts", [])
            seen_inline.extend(p for p in parts if "inline_data" in p)
            name = "Gemini One" if "g1.pdf" in blob else "Gemini Two"
            return _gem_response({
                "summary_en": f"{name} summary",
                "summary_ta": f"{name} சுருக்கம்",
                "sheets": [{"name": name, "headers": ["Item", "Qty"], "rows": [["Work", 5]]}],
                "unresolved": [],
            })

        with TestClient(server.app) as client, \
             patch("server.httpx.AsyncClient.post", new=AsyncMock(side_effect=fake_post)) as mock_call, \
             patch("server.check_ai_quota", return_value=(True, "")), \
             patch("server.record_ai_usage"):
            resp = client.post(
                "/api/v1/simple-process",
                files=files,
                data={"instruction": "Extract all projects"},
                headers={"X-AI-Provider": "gemini", "X-AI-Model": "gemini-2.5-flash", "X-Gemini-Key": "AIza-multi-test"},
            )
        self.assertEqual(resp.status_code, 200, resp.text)
        body = resp.json()
        self.assertEqual(body["mode"], "multi_batch")
        self.assertIn("Gemini", body["provider"])
        self.assertEqual(mock_call.await_count, 2)
        self.assertTrue(any(p["inline_data"]["mime_type"] == "application/pdf" for p in seen_inline))
        wb = openpyxl.load_workbook(BytesIO(base64.b64decode(body["file_base64"])))
        self.assertIn("Gemini One", wb.sheetnames)
        self.assertIn("Gemini Two", wb.sheetnames)

    def test_over_20_files_rejected_cleanly(self):
        files = [
            ("files", (f"f{i}.xlsx", _xref(f"P{i}", f"T{i}"), "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"))
            for i in range(21)
        ]
        with TestClient(server.app) as client:
            resp = client.post(
                "/api/v1/simple-process",
                files=files,
                data={"instruction": "Combine"},
                headers={"X-AI-Provider": "builtin"},
            )
        self.assertEqual(resp.status_code, 422)
        self.assertIn("20", resp.json()["detail"])

    def test_long_pdf_over_30_pages_is_chunked_not_collapsed(self):
        long_pdf = _text_pdf("Long project", pages=31)
        extra_pdf = _text_pdf("Extra project page")
        calls = []

        async def fake_post(url, **kwargs):
            blob = json.dumps(kwargs.get("json") or {}, ensure_ascii=False)
            calls.append(blob)
            sheet_name = "Long Project" if "long.pdf" in blob else "Extra Project"
            return _ds_response({
                "summary_en": "Chunk extracted",
                "summary_ta": "Chunk extracted",
                "sheets": [{"name": sheet_name, "headers": ["Item", "Qty"], "rows": [["Work", len(calls)]]}],
                "unresolved": [],
            })

        with TestClient(server.app) as client, \
             patch("server.httpx.AsyncClient.post", new=AsyncMock(side_effect=fake_post)), \
             patch("server.check_ai_quota", return_value=(True, "")), \
             patch("server.record_ai_usage"):
            resp = client.post(
                "/api/v1/simple-process",
                files=[
                    ("files", ("long.pdf", long_pdf, "application/pdf")),
                    ("files", ("extra.pdf", extra_pdf, "application/pdf")),
                ],
                data={"instruction": "Extract all pages"},
                headers={"X-AI-Provider": "deepseek", "X-AI-Model": "deepseek-flash", "X-DeepSeek-Key": "sk-test"},
            )
        self.assertEqual(resp.status_code, 200, resp.text)
        body = resp.json()
        self.assertEqual(body["mode"], "multi_batch")
        self.assertEqual(len(calls), 3, "31-page PDF must use 2 AI chunks + 1 chunk for extra PDF")
        self.assertIn("1-30", calls[0])
        self.assertIn("31-31", calls[1])
        self.assertIn("extra.pdf", calls[2])
        wb = openpyxl.load_workbook(BytesIO(base64.b64decode(body["file_base64"])))
        long_sheets = [n for n in wb.sheetnames if n.startswith("Long Project")]
        self.assertEqual(len(long_sheets), 1, "Chunks for the same source sheet must merge into one sheet")
        long_values = [c.value for row in wb[long_sheets[0]].iter_rows() for c in row if c.value is not None]
        self.assertIn(1, long_values)
        self.assertIn(2, long_values)
        self.assertIn("Extra Project", wb.sheetnames)

    def test_ai_failure_falls_back_without_disturbing_user(self):
        files = [
            ("files", ("note.xlsx", _xref("Note", "Item"), "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")),
            ("files", ("fallback.pdf", _text_pdf("Fallback PDF text line"), "application/pdf")),
            ("files", ("fallback2.pdf", _text_pdf("Second fallback PDF"), "application/pdf")),
        ]
        with TestClient(server.app) as client, \
             patch("server.httpx.AsyncClient.post", new=AsyncMock(side_effect=httpx.ConnectError("offline"))), \
             patch("server.check_ai_quota", return_value=(True, "")), \
             patch("server.record_ai_usage"):
            resp = client.post(
                "/api/v1/simple-process",
                files=files,
                data={"instruction": "Extract"},
                headers={"X-AI-Provider": "deepseek", "X-AI-Model": "deepseek-flash", "X-DeepSeek-Key": "sk-test"},
            )
        self.assertEqual(resp.status_code, 200, resp.text)
        body = resp.json()
        self.assertEqual(body["mode"], "multi_batch")
        self.assertTrue(any("Could not reach DeepSeek" in w for w in body["details"]["warnings"]))
        wb = openpyxl.load_workbook(BytesIO(base64.b64decode(body["file_base64"])))
        self.assertIn("Summary", wb.sheetnames)
        pdf_sheet = next(n for n in wb.sheetnames if "fallback" in n.lower() and "PDF" in n)
        text_values = " ".join(str(c.value) for row in wb[pdf_sheet].iter_rows() for c in row if c.value)
        self.assertIn("Fallback PDF text line", text_values)


if __name__ == "__main__":
    unittest.main()
