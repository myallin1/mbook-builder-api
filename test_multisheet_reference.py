import base64
import json
import unittest
from io import BytesIO
from unittest.mock import AsyncMock, MagicMock, patch

import openpyxl
from fastapi.testclient import TestClient
import server
from pdf_excel_editor import inspect_reference_workbook, apply_edit_plan_to_copy


def workbook_bytes():
    wb = openpyxl.Workbook()
    wb.active.title = "Cover"
    wb.active["A1"] = "Project"
    for name in ("Measurements", "Abstract", "Summary"):
        wb.create_sheet(name)
    ws = wb["Measurements"]
    ws["A1"], ws["B2"], ws["C2"], ws["D2"] = "Qty", 10, 100, "=B2*C2"
    ws.print_area = "A1:D20"
    ws.page_setup.orientation = "landscape"
    ws.page_setup.fitToWidth = 1
    wb["Summary"]["A1"] = "=Measurements!D2"
    out = BytesIO()
    wb.save(out)
    return out.getvalue()


class MultiSheetReferenceTests(unittest.TestCase):
    def test_single_excel_keeps_all_sheets_and_print_settings(self):
        source = workbook_bytes()
        spec = inspect_reference_workbook(source)
        self.assertEqual(spec["sheet_count"], 4)
        self.assertEqual(spec["sheets"][1]["print_layout"]["orientation"], "landscape")
        response = MagicMock()
        response.json.return_value = {"choices": [{"message": {"content": json.dumps({
            "edits": [{"sheet": "Measurements", "cell": "B2", "value": 25}],
            "unresolved": [],
        })}}]}
        with TestClient(server.app) as client, \
             patch("server.httpx.AsyncClient.post", new=AsyncMock(return_value=response)), \
             patch("pdf_excel_editor.recalculate_xlsx_com", return_value=False):
            result = client.post("/api/v1/simple-process",
                files=[("files", ("source.xlsx", source, "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"))],
                data={"instruction": "Set Measurements B2 to 25"},
                headers={"X-AI-Provider": "deepseek", "X-AI-Model": "deepseek-flash", "X-DeepSeek-Key": "test"})
        self.assertEqual(result.status_code, 200, result.text)
        body = result.json()
        wb = openpyxl.load_workbook(BytesIO(base64.b64decode(body["file_base64"])))
        self.assertEqual(wb.sheetnames, ["Cover", "Measurements", "Abstract", "Summary"])
        self.assertEqual(wb["Measurements"]["B2"].value, 25)
        self.assertEqual(wb["Measurements"]["D2"].value, "=B2*C2")
        self.assertEqual(wb["Summary"]["A1"].value, "=Measurements!D2")
        self.assertEqual(wb["Measurements"].page_setup.orientation, "landscape")
        self.assertEqual(wb["Measurements"].page_setup.fitToWidth, 1)
        self.assertIn("$A$1:$D$20", str(wb["Measurements"].print_area))
        self.assertEqual(body["verification_status"], "DRAFT")
        original = openpyxl.load_workbook(BytesIO(source))
        self.assertEqual(original["Measurements"]["B2"].value, 10)

    def test_generic_reference_without_bill_sheets_can_pass(self):
        wb = openpyxl.Workbook()
        wb.active["A1"] = 1
        out = BytesIO()
        wb.save(out)
        with patch("pdf_excel_editor.recalculate_xlsx_com", return_value=True):
            _, _, report = apply_edit_plan_to_copy(out.getvalue(), "generic.xlsx", {
                "edits": [{"sheet": "Sheet", "cell": "A1", "value": 2}], "unresolved": [],
            })
        self.assertEqual(report["verification_status"], "VERIFIED")
        self.assertEqual(report["audit"]["audit_scope"], "reference_formula_and_structure")
