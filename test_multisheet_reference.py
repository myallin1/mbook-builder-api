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

class SimpleModeProductionTests(unittest.TestCase):
    def test_cors_auth_failure_visible(self):
        origin = "https://m-book-builder.web.app"
        with patch.dict("os.environ", {"MBOOK_API_TOKEN":"synthetic", "MBOOK_REQUIRE_AUTH":"1"}), TestClient(server.app) as client:
            for route, method in [("provider-models","GET"), ("simple-process","POST")]:
                path = "/api/v1/" + route
                headers = {"Origin": origin, "Access-Control-Request-Method": method,
                           "Access-Control-Request-Headers":"x-api-key,x-deepseek-key,x-ai-provider,x-ai-model,x-model-preference"}
                self.assertEqual(client.options(path, headers=headers).status_code, 200)
                self.assertEqual(client.options(path, headers={**headers,"Origin":"https://untrusted.example"}).status_code, 400)
                result = client.request(method,path,headers={"Origin":origin})
                self.assertEqual(result.status_code,401)
                self.assertEqual(result.headers.get("access-control-allow-origin"),origin)

    def test_pdf_and_four_sheets(self):
        from test_pdf_excel_edit import _make_text_pdf
        edits = [{"sheet":"Measurements","cell":cell,"value":val,"source_page":1}
                 for cell,val in [("B2",25),("C2",120),("E2","=ROUND(B2*C2,2)"),("D2",3000)]]
        edits.append({"sheet":"Cover","cell":"A1","source_page":1})
        response=MagicMock()
        response.json.return_value={"choices":[{"message":{"content":json.dumps({"pages_reviewed":[1],"edits":edits,"unresolved":[]})}}]}
        with TestClient(server.app) as client, patch("server.httpx.AsyncClient.post",new=AsyncMock(return_value=response)) as call, patch("pdf_excel_editor.recalculate_xlsx_com",return_value=False):
            result=client.post("/api/v1/simple-process",files=[("files",("source.pdf",_make_text_pdf(),"application/pdf")),("files",("ref.xlsx",workbook_bytes(),"application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"))],data={"instruction":"E2ல் ROUND formula போடு"},headers={"X-AI-Provider":"deepseek","X-AI-Model":"deepseek-flash","X-DeepSeek-Key":"synthetic"})
        self.assertEqual(result.status_code,200,result.text[:150])
        self.assertIn("E2ல் ROUND",str(call.await_args.kwargs["json"]))
        body=result.json()
        self.assertEqual(body["verification_status"],"DRAFT")
        self.assertEqual(body["details"]["rejected_count"],2)
        wb=openpyxl.load_workbook(BytesIO(base64.b64decode(body["file_base64"])))
        self.assertEqual(wb.sheetnames,["Cover","Measurements","Abstract","Summary"])
        self.assertEqual([c.value for c in wb["Measurements"]["B2:E2"][0]],[25,120,"=B2*C2","=ROUND(B2*C2,2)"])
        self.assertEqual(wb["Cover"]["A1"].value,"Project")
        self.assertEqual(wb["Summary"]["A1"].value,"=Measurements!D2")
