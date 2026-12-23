"""Synthetic tests for Simple Mode multi-project / multi-file batch pipeline."""
from __future__ import annotations

import base64
import json
import os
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


class _BatchTestBase(unittest.TestCase):
    def setUp(self):
        self._recalc_env = patch.dict(os.environ, {"MBOOK_BATCH_RECALC": "0"})
        self._recalc_env.start()
        self.addCleanup(self._recalc_env.stop)


class MultiFileBatchTests(_BatchTestBase):
    def test_two_pdfs_two_excels_deepseek_combines_workbook(self):
        files = [
            ("files", ("proj_a.xlsx", _xref("Project A", "Earthwork"), "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")),
            ("files", ("proj_b.xlsx", _xref("Project B", "Brickwork"), "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")),
            ("files", ("pdf_a.pdf", _text_pdf("Project A Earthwork Qty 25 Rate 120"), "application/pdf")),
            ("files", ("pdf_b.pdf", _text_pdf("Project B Brickwork Qty 10 Rate 50"), "application/pdf")),
        ]

        async def fake_post(url, **kwargs):
            blob = json.dumps(kwargs.get("json") or {}, ensure_ascii=False)
            if "SOURCE FILE: pdf_a.pdf" in blob:
                return _ds_response({
                    "summary_en": "Extracted Project A from PDF.",
                    "summary_ta": "PDF-ல் இருந்து Project A எடுக்கப்பட்டது.",
                    "sheets": [{"name": "Project A", "headers": ["Item", "Qty", "Rate"], "rows": [["Earthwork", 25, 120]]}],
                    "unresolved": [],
                })
            if "SOURCE FILE: pdf_b.pdf" in blob:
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
            name = "Gemini One" if "SOURCE FILE: g1.pdf" in blob else "Gemini Two"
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
            sheet_name = "Long Project" if "SOURCE FILE: long.pdf" in blob else "Extra Project"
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


def _rich_xlsx(title: str, tag: str) -> bytes:
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Estimate"
    ws["A1"] = "Item"
    ws["B1"] = "Qty"
    ws["C1"] = "Rate"
    ws["D1"] = "Amount"
    ws["A2"] = tag
    ws["B2"] = 10
    ws["C2"] = 100
    ws["D2"] = "=B2*C2"
    ws.merge_cells("A4:D4")
    ws["A4"] = title
    ws.print_area = "A1:D4"
    out = BytesIO()
    wb.save(out)
    return out.getvalue()


class MultiFileBatchAuditTests(_BatchTestBase):
    def test_sources_audit_sheets_provenance_and_conflicts(self):
        files = [
            ("files", ("plan_a.xlsx", _rich_xlsx("Plan A title", "Earthwork"), "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")),
            ("files", ("plan_b.xlsx", _xref("Plan B", "Brickwork"), "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")),
            ("files", ("pdf_a.pdf", _text_pdf("Project Alpha Earthwork Qty 25 Rate 120"), "application/pdf")),
        ]

        async def fake_post(url, **kwargs):
            blob = json.dumps(kwargs.get("json") or {}, ensure_ascii=False)
            self.assertIn("BATCH SOURCE INDEX", blob)
            self.assertIn("plan_a.xlsx", blob)
            return _ds_response({
                "summary_en": "Extracted Project Alpha.",
                "summary_ta": "Project Alpha எடுக்கப்பட்டது.",
                "pages_reviewed": [1],
                "sources_used": ["pdf_a.pdf p1"],
                "sheets": [{
                    "name": "Project Alpha",
                    "headers": ["Item", "Qty", "Rate"],
                    "rows": [["Earthwork", 25, 120], ["PCC", 6, 5850]],
                    "row_evidence": [
                        {"source_file": "pdf_a.pdf", "source_page": 1},
                        {"source_file": "pdf_a.pdf", "source_page": 1},
                    ],
                    "notes": "Page 1 verified",
                }],
                "conflicts": [{
                    "source_file": "pdf_a.pdf", "source_page": 1,
                    "sheet": "Project Alpha", "cell": "",
                    "description": "Duplicate rate found", "values": ["120", "130"],
                }],
                "unresolved": [{"source_file": "pdf_a.pdf", "source_page": 1, "reason": "Unclear unit"}],
                "edits": [],
            })

        with TestClient(server.app) as client, \
             patch("server.httpx.AsyncClient.post", new=AsyncMock(side_effect=fake_post)), \
             patch("server.check_ai_quota", return_value=(True, "")), \
             patch("server.record_ai_usage"):
            resp = client.post(
                "/api/v1/simple-process",
                files=files,
                data={"instruction": "Extract all projects with provenance"},
                headers={"X-AI-Provider": "deepseek", "X-AI-Model": "deepseek-flash", "X-DeepSeek-Key": "sk-test"},
            )
        self.assertEqual(resp.status_code, 200, resp.text)
        body = resp.json()
        details = body["details"]
        self.assertEqual(details["support_sheets"], ["Sources", "Audit & Review"])
        self.assertEqual(details["verification_label"], "DRAFT / REVIEW REQUIRED")
        self.assertEqual(details["conflicts_count"], 1)
        self.assertEqual(details["unresolved_count"], 1)
        self.assertEqual(len(details["manifest"]), 3)
        index = details["source_index"]
        excel_entry = next(e for e in index if e["name"] == "plan_a.xlsx")
        self.assertEqual(excel_entry["file_id"], "F01")
        self.assertTrue(excel_entry["readable"])
        sheet_meta = excel_entry["sheets"][0]
        self.assertEqual(sheet_meta["headers"][:4], ["Item", "Qty", "Rate", "Amount"])
        self.assertEqual(sheet_meta["formulas"], 1)
        self.assertEqual(sheet_meta["merged_range_count"], 1)
        self.assertIn("$D$4", sheet_meta["print_area"])
        pdf_entry = next(e for e in index if e["name"] == "pdf_a.pdf")
        self.assertEqual(pdf_entry["pages"], 1)
        self.assertEqual(pdf_entry["pages_reviewed"], [1])
        self.assertIn("pdf_a.pdf p1", pdf_entry["sources_used"])

        wb = openpyxl.load_workbook(BytesIO(base64.b64decode(body["file_base64"])), data_only=False)
        self.assertIn("Sources", wb.sheetnames)
        self.assertIn("Audit & Review", wb.sheetnames)
        self.assertIn("Project Alpha", wb.sheetnames)
        copy_a = next(n for n in wb.sheetnames if "plan_a" in n.lower() and "Estimate" in n)
        self.assertEqual(wb[copy_a]["D2"].value, "=B2*C2")
        self.assertEqual(wb[copy_a]["A4"].value, "Plan A title")

        alpha_ws = wb["Project Alpha"]
        alpha_rows = [[c.value for c in row] for row in alpha_ws.iter_rows()]
        header_row = next(r for r in alpha_rows if "Item" in [str(v) for v in r if v is not None])
        self.assertIn("Source File", header_row)
        self.assertIn("Source Page", header_row)
        data_row = next(r for r in alpha_rows if "Earthwork" in [str(v) for v in r if v is not None])
        self.assertIn("pdf_a.pdf", [str(v) for v in data_row if v is not None])
        self.assertIn(1, data_row)

        sources_text = " ".join(str(c.value) for row in wb["Sources"].iter_rows() for c in row if c.value)
        for expected in ("F01", "F02", "F03", "plan_a.xlsx", "plan_b.xlsx", "pdf_a.pdf", "formula", "$D$4"):
            self.assertIn(expected, sources_text)
        audit_text = " ".join(str(c.value) for row in wb["Audit & Review"].iter_rows() for c in row if c.value)
        for expected in ("DRAFT / REVIEW REQUIRED", "Duplicate rate found", "Unclear unit", "pdf_a.pdf", "PAGES REVIEWED"):
            self.assertIn(expected, audit_text)

    def test_batch_excel_edits_with_evidence_and_conflict_rejection(self):
        files = [
            ("files", ("plan_a.xlsx", _rich_xlsx("Plan A", "Earthwork"), "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")),
            ("files", ("plan_b.xlsx", _xref("Plan B", "Brickwork"), "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")),
            ("files", ("a.pdf", _text_pdf("Page one Qty 99"), "application/pdf")),
            ("files", ("b.pdf", _text_pdf("Page one Qty 77"), "application/pdf")),
        ]

        def plan_for(name: str, edits: list[dict]) -> dict:
            return {
                "summary_en": f"{name} processed",
                "summary_ta": f"{name} processed",
                "pages_reviewed": [1],
                "sources_used": [name],
                "sheets": [{
                    "name": f"{name} Notes",
                    "headers": ["Item"],
                    "rows": [["Observed"]],
                    "row_evidence": [{"source_file": name, "source_page": 1}],
                }],
                "conflicts": [],
                "unresolved": [],
                "edits": edits,
            }

        async def fake_post(url, **kwargs):
            blob = json.dumps(kwargs.get("json") or {}, ensure_ascii=False)
            if "SOURCE FILE: a.pdf" in blob:
                return _ds_response(plan_for("a.pdf", [
                    {"target_file": "plan_a.xlsx", "sheet": "Estimate", "cell": "B2", "value": 99,
                     "source_file": "a.pdf", "source_page": 1, "evidence": "Qty 99", "reason": "measured quantity"},
                    {"target_file": "plan_a.xlsx", "sheet": "Estimate", "cell": "C2", "value": 200,
                     "source_file": "a.pdf", "source_page": 1, "evidence": "Rate 200"},
                    {"target_file": "plan_a.xlsx", "sheet": "Estimate", "cell": "A2", "value": "CHANGED",
                     "source_file": "a.pdf", "reason": "missing page evidence"},
                    {"sheet": "Estimate", "cell": "B2", "value": 5,
                     "source_file": "a.pdf", "source_page": 1, "evidence": "ambiguous target"},
                ]))
            if "SOURCE FILE: b.pdf" in blob:
                return _ds_response(plan_for("b.pdf", [
                    {"target_file": "plan_a.xlsx", "sheet": "Estimate", "cell": "C2", "value": 250,
                     "source_file": "b.pdf", "source_page": 1, "evidence": "Rate 250"},
                    {"target_file": "plan_a.xlsx", "sheet": "Estimate", "cell": "D2", "value": 5,
                     "source_file": "b.pdf", "source_page": 1, "evidence": "Amount 5"},
                ]))
            raise AssertionError(f"Unexpected DeepSeek payload: {blob[:300]}")

        with TestClient(server.app) as client, \
             patch("server.httpx.AsyncClient.post", new=AsyncMock(side_effect=fake_post)), \
             patch("server.check_ai_quota", return_value=(True, "")), \
             patch("server.record_ai_usage"):
            resp = client.post(
                "/api/v1/simple-process",
                files=files,
                data={"instruction": "Update Estimate sheet cells from PDF values"},
                headers={"X-AI-Provider": "deepseek", "X-AI-Model": "deepseek-flash", "X-DeepSeek-Key": "sk-test"},
            )
        self.assertEqual(resp.status_code, 200, resp.text)
        body = resp.json()
        details = body["details"]
        self.assertEqual(len(details["applied_edits"]), 1, details["applied_edits"])
        applied = details["applied_edits"][0]
        self.assertEqual(applied["cell"], "B2")
        self.assertEqual(applied["source_file"], "a.pdf")
        self.assertEqual(applied["source_page"], 1)
        self.assertEqual(applied["evidence"], "Qty 99")
        self.assertGreaterEqual(details["conflicts_count"], 1)
        conflict = next(c for c in details["conflicts"] if c["cell"] == "C2")
        self.assertIn("Conflicting edits", conflict["description"])
        rejected_reasons = " | ".join(r["reason"] for r in details["rejected_edits"])
        self.assertIn("Missing required source_page", rejected_reasons)
        self.assertIn("Existing formula protected", rejected_reasons)
        self.assertIn("Ambiguous Excel edit target", rejected_reasons)
        self.assertIn("Conflicting values", rejected_reasons)

        wb = openpyxl.load_workbook(BytesIO(base64.b64decode(body["file_base64"])), data_only=False)
        copy_a = next(n for n in wb.sheetnames if "plan_a" in n.lower() and "Estimate" in n)
        self.assertEqual(wb[copy_a]["B2"].value, 99)
        self.assertEqual(wb[copy_a]["C2"].value, 100)
        self.assertEqual(wb[copy_a]["A2"].value, "Earthwork")
        self.assertEqual(wb[copy_a]["D2"].value, "=B2*C2")
        audit_text = " ".join(str(c.value) for row in wb["Audit & Review"].iter_rows() for c in row if c.value)
        self.assertIn("APPLIED EXCEL EDITS", audit_text)
        self.assertIn("Qty 99", audit_text)
        self.assertIn("Conflicting edits", audit_text)
        self.assertIn("Existing formula protected", audit_text)

    def test_partial_failure_unreadable_pdf_and_bad_image_do_not_fail_batch(self):
        files = [
            ("files", ("good.xlsx", _xref("Good Project", "Earthwork"), "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")),
            ("files", ("broken.pdf", b"this is not a pdf file", "application/pdf")),
            ("files", ("bad.jpg", b"not an image", "image/bmp")),
        ]
        no_ai = AsyncMock(side_effect=AssertionError("Bad sources must be skipped before AI calls"))
        with TestClient(server.app) as client, \
             patch("server.httpx.AsyncClient.post", new=no_ai), \
             patch("server.check_ai_quota", return_value=(True, "")), \
             patch("server.record_ai_usage"):
            resp = client.post(
                "/api/v1/simple-process",
                files=files,
                data={"instruction": "Extract all"},
                headers={"X-AI-Provider": "deepseek", "X-AI-Model": "deepseek-flash", "X-DeepSeek-Key": "sk-test"},
            )
        self.assertEqual(resp.status_code, 200, resp.text)
        body = resp.json()
        self.assertEqual(body["mode"], "multi_batch")
        warnings_text = " ".join(body["details"]["warnings"])
        self.assertIn("broken.pdf", warnings_text)
        self.assertIn("bad.jpg", warnings_text)
        self.assertEqual(no_ai.await_count, 0)
        wb = openpyxl.load_workbook(BytesIO(base64.b64decode(body["file_base64"])), data_only=False)
        self.assertTrue(any("good" in n.lower() and "Estimate" in n for n in wb.sheetnames))
        self.assertTrue(any("broken" in n.lower() for n in wb.sheetnames))
        self.assertTrue(any("bad" in n.lower() for n in wb.sheetnames))
        self.assertIn("Sources", wb.sheetnames)
        self.assertIn("Audit & Review", wb.sheetnames)
        good_sheet = next(n for n in wb.sheetnames if "good" in n.lower() and "Estimate" in n)
        self.assertEqual(wb[good_sheet]["D2"].value, "=B2*C2")
        bad_entries = [e for e in body["details"]["source_index"] if not e.get("readable", True)]
        self.assertTrue(any(e["name"] == "broken.pdf" for e in bad_entries))


    def test_batch_with_excel_pdf_and_image_deepseek(self):
        from PIL import Image

        img_bytes = BytesIO()
        Image.new("RGB", (16, 16), (200, 210, 220)).save(img_bytes, format="JPEG")
        files = [
            ("files", ("e1.xlsx", _xref("Excel One", "Earthwork"), "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")),
            ("files", ("e2.xlsx", _xref("Excel Two", "Plaster"), "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")),
            ("files", ("p1.pdf", _text_pdf("PDF project data Qty 8"), "application/pdf")),
            ("files", ("img1.jpg", img_bytes.getvalue(), "image/jpeg")),
        ]
        seen_image_parts = []

        async def fake_post(url, **kwargs):
            payload = kwargs.get("json") or {}
            blob = json.dumps(payload, ensure_ascii=False)
            content = payload.get("messages", [{}])[0].get("content", "")
            if isinstance(content, list):
                seen_image_parts.extend(p for p in content if isinstance(p, dict) and p.get("type") == "image_url")
            if "SOURCE FILE: img1.jpg" in blob:
                return _ds_response({
                    "summary_en": "Image extracted", "summary_ta": "Image extracted",
                    "pages_reviewed": [1], "sources_used": ["img1.jpg"],
                    "sheets": [{
                        "name": "Image Scan",
                        "headers": ["Item", "Qty"],
                        "rows": [["Steel", 12]],
                        "row_evidence": [{"source_file": "img1.jpg", "source_page": 1}],
                    }],
                    "unresolved": [],
                })
            if "SOURCE FILE: p1.pdf" in blob:
                return _ds_response({
                    "summary_en": "PDF extracted", "summary_ta": "PDF extracted",
                    "pages_reviewed": [1], "sources_used": ["p1.pdf"],
                    "sheets": [{
                        "name": "PDF Project",
                        "headers": ["Item", "Qty"],
                        "rows": [["Earthwork", 8]],
                        "row_evidence": [{"source_file": "p1.pdf", "source_page": 1}],
                    }],
                    "unresolved": [],
                })
            raise AssertionError(f"Unexpected DeepSeek payload: {blob[:300]}")

        with TestClient(server.app) as client, \
             patch("server.httpx.AsyncClient.post", new=AsyncMock(side_effect=fake_post)), \
             patch("server.check_ai_quota", return_value=(True, "")), \
             patch("server.record_ai_usage"):
            resp = client.post(
                "/api/v1/simple-process",
                files=files,
                data={"instruction": "Extract every attachment"},
                headers={"X-AI-Provider": "deepseek", "X-AI-Model": "deepseek-flash", "X-DeepSeek-Key": "sk-test"},
            )
        self.assertEqual(resp.status_code, 200, resp.text)
        body = resp.json()
        self.assertEqual(body["mode"], "multi_batch")
        self.assertTrue(seen_image_parts, "Image attachment must be sent as vision image_url part")
        self.assertTrue(str(seen_image_parts[0].get("image_url", {}).get("url", "")).startswith("data:image/jpeg;base64,"))
        wb = openpyxl.load_workbook(BytesIO(base64.b64decode(body["file_base64"])), data_only=False)
        self.assertIn("Image Scan", wb.sheetnames)
        self.assertIn("PDF Project", wb.sheetnames)
        self.assertTrue(any("e1" in n.lower() and "Estimate" in n for n in wb.sheetnames))
        self.assertTrue(any("e2" in n.lower() and "Estimate" in n for n in wb.sheetnames))
        img_meta = next(e for e in body["details"]["source_index"] if e["name"] == "img1.jpg")
        self.assertEqual(img_meta["type"], "Image")
        self.assertEqual(img_meta["mime"], "image/jpeg")
        self.assertEqual(body["details"]["conflicts_count"], 0)


    def test_batch_recalculation_failure_keeps_formula_preserved_workbook(self):
        files = [
            ("files", ("r1.xlsx", _rich_xlsx("Recalc One", "Earthwork"), "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")),
            ("files", ("r2.xlsx", _xref("Recalc Two", "Brickwork"), "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")),
            ("files", ("r.pdf", _text_pdf("Recalc PDF text"), "application/pdf")),
        ]
        no_ai = AsyncMock(side_effect=AssertionError("Built-in batch must not call AI"))
        with TestClient(server.app) as client, \
             patch.dict(os.environ, {"MBOOK_BATCH_RECALC": "1"}), \
             patch("bill_reconciler.recalculate_xlsx_com", return_value=False) as recalc_mock, \
             patch("server.httpx.AsyncClient.post", new=no_ai):
            resp = client.post(
                "/api/v1/simple-process",
                files=files,
                data={"instruction": "Combine and keep formulas"},
                headers={"X-AI-Provider": "builtin", "X-AI-Model": "local"},
            )
        self.assertEqual(resp.status_code, 200, resp.text)
        details = resp.json()["details"]
        self.assertFalse(details["recalculated"])
        self.assertIn("recalculation engine unavailable", details["recalc_note"])
        self.assertTrue(recalc_mock.called)
        wb = openpyxl.load_workbook(BytesIO(base64.b64decode(resp.json()["file_base64"])), data_only=False)
        copy = next(n for n in wb.sheetnames if "r1" in n.lower() and "Estimate" in n)
        self.assertEqual(wb[copy]["D2"].value, "=B2*C2")
        self.assertIn("Sources", wb.sheetnames)
        self.assertIn("Audit & Review", wb.sheetnames)


    def test_batch_edits_require_target_file_sheet_cell_page_and_evidence(self):
        from multi_file_batch import _apply_batch_edits

        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "Estimate"
        ws["A1"] = "Original"
        stats = [{"source": "one.xlsx", "source_sheet": "Estimate", "sheet": "Estimate"}]
        applied, rejected, _ = _apply_batch_edits(wb, stats, [
            {"target_file": "", "sheet": "Estimate", "cell": "A1", "value": "x",
             "source_file": "s.pdf", "source_page": 1, "evidence": "visible text",
             "has_value": True, "requires_page": True},
            {"target_file": "one.xlsx", "sheet": "Estimate", "cell": "A1", "value": "y",
             "source_file": "s.pdf", "source_page": 1, "evidence": "",
             "has_value": True, "requires_page": True},
            {"target_file": "one.xlsx", "sheet": "Estimate", "cell": "A1", "value": "z",
             "source_file": "s.pdf", "evidence": "visible text",
             "has_value": True, "requires_page": True},
        ])
        self.assertEqual(applied, [])
        reasons = " | ".join(item["reason"] for item in rejected)
        self.assertIn("Missing required target_file", reasons)
        self.assertIn("Missing required evidence", reasons)
        self.assertIn("Missing required source_page", reasons)
        self.assertEqual(wb["Estimate"]["A1"].value, "Original")


if __name__ == "__main__":
    unittest.main()
