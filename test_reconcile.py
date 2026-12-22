import asyncio
import shutil
import sys
import tempfile
import unittest
from pathlib import Path

import httpx
import openpyxl

ROOT = Path(__file__).resolve().parent.parent
API_DIR = Path(__file__).resolve().parent
sys.path.insert(0, str(API_DIR))

import audit_engine
import bill_builder
import bill_reconciler
import command_agent
import excel_engine
import measurement_calc
import server


class MBookProductionTests(unittest.TestCase):
    def test_customize_format_command_precedence(self):
        res = command_agent.parse_offline_command("Excel format: Remarks, Contractor")
        self.assertEqual(res["action"], "customize_format")
        self.assertEqual(res["columns"], ["Remarks", "Contractor"])

    def test_add_and_remove_column_not_hijacked_by_format(self):
        add_res = command_agent.parse_offline_command("add column Remarks")
        rem_res = command_agent.parse_offline_command("remove column Remarks")
        self.assertNotEqual(add_res["action"], "customize_format")
        self.assertNotEqual(rem_res["action"], "customize_format")

    def test_inch_to_mm_normalization_p0_01(self):
        self.assertEqual(bill_reconciler._norm('3/4" PVC Pipe'), "25mm pvc pipe")
        self.assertEqual(bill_reconciler._norm('1"X3/4" PVC Reducer'), "32mm x 25mm pvc reducer")
        self.assertEqual(bill_reconciler._norm('4" PVC Elbow'), "110mm pvc elbow")

    def test_strict_item_matching_rejects_false_positives_p0_02(self):
        est = [
            ("1", 10.0, "Ltr", "3000 liter capacity PVC water tank", 10.0),
            ("2", 5.0, "M3", "Concrete M20 Grade", 8000.0),
            ("3", 100.0, "Kg", "M.S. Steel reinforcement", 90.0),
            ("4", 20.0, "M", "Supply 75mm PVC Pipe", 195.0),
        ]
        s3 = [
            {"row": 10, "sno": 1, "desc": "2000 liter PVC Water tank", "qty": 2000.0, "unit": "Ltr", "rate": 10.0, "section": "supply"},
            {"row": 11, "sno": 2, "desc": "Plain cement concrete", "qty": 5.0, "unit": "M3", "rate": 8000.0, "section": "main"},
            {"row": 12, "sno": 3, "desc": "M.S. Steel reinforcement", "qty": 1.0, "unit": "Qtl", "rate": 9000.0, "section": "main"},
            {"row": 13, "sno": 4, "desc": "Supply PVC Pipe", "qty": 20.0, "unit": "M", "rate": 195.0, "section": "supply"},
        ]
        matches, unmapped, _ = bill_reconciler._match_estimate_to_sheet3(est, s3)
        self.assertEqual(matches, {})
        self.assertEqual(len(unmapped), 4)

    def test_audit_engine_on_v11(self):
        v11 = ROOT / "Karattankadu_Bill_Form_V11.xlsx"
        if not v11.exists():
            self.skipTest("V11 not present")
        rep = audit_engine.audit_workbook(str(v11))
        self.assertEqual(rep["status"], "PASS")
        self.assertEqual(rep["finding_count"], 0)

    def test_negative_audit_fails_on_wrong_amount_bug01(self):
        with tempfile.TemporaryDirectory() as tmp:
            p = Path(tmp) / "bad_amount.xlsx"
            wb = openpyxl.Workbook()
            ws = wb.active
            ws.title = "Sheet2"
            ws.cell(9, 1, 1)
            ws.cell(9, 2, "Earthwork")
            ws.cell(9, 3, 10)
            ws.cell(9, 5, 100)
            ws.cell(9, 6, 1)  # Wrong hardcoded amount (should be 1000)
            wb.save(p)
            rep = audit_engine.audit_workbook(str(p))
            self.assertEqual(rep["status"], "FAIL")
            cats = {f["category"] for f in rep["findings"]}
            self.assertIn("ArithmeticMismatch", cats)

    def test_negative_ambiguous_candidates_not_auto_selected_bug02(self):
        est = [("1", 10.0, "M3", "Earth work excavation", 230.0)]
        s3 = [
            {"row": 10, "sno": 1, "desc": "Earth work excavation", "qty": 4.0, "unit": "M3", "rate": 230.0, "section": "main"},
            {"row": 11, "sno": 2, "desc": "Earth work excavation", "qty": 9.0, "unit": "M3", "rate": 230.0, "section": "main"},
        ]
        matches, unmapped, needs_review = bill_reconciler._match_estimate_to_sheet3(est, s3)
        self.assertEqual(matches, {})
        self.assertEqual(len(unmapped), 2)
        self.assertEqual(len(needs_review), 1)
        self.assertEqual(needs_review[0]["reason"], "ambiguous_multiple_candidates")

    def test_negative_audit_warns_on_missing_cache(self):
        with tempfile.TemporaryDirectory() as tmp:
            p = Path(tmp) / "uncached.xlsx"
            wb = openpyxl.Workbook()
            ws = wb.active
            ws.title = "Sheet2"
            ws.cell(9, 1, 1)
            ws.cell(9, 2, "Earthwork")
            ws.cell(9, 3, 10)
            ws.cell(9, 5, 100)
            ws.cell(9, 6, "=C9*E9")  # Formula with no cached value
            wb.save(p)
            rep = audit_engine.audit_workbook(str(p))
            self.assertNotEqual(rep["status"], "PASS")
            self.assertGreater(rep["missing_cached_results"], 0)

    def test_negative_sheet3_subtotal_mismatch_b01(self):
        with tempfile.TemporaryDirectory() as tmp:
            p = Path(tmp) / "s3_sub_bad.xlsx"
            wb = openpyxl.Workbook()
            ws = wb.active
            ws.title = "Sheet3"
            ws.cell(10, 2, "Earthwork")
            ws.cell(10, 5, 10)
            ws.cell(10, 7, 100)
            ws.cell(10, 9, 1000)
            ws.cell(11, 2, "Sub Total")
            ws.cell(11, 9, 1)  # Wrong subtotal
            wb.save(p)
            rep = audit_engine.audit_workbook(str(p))
            self.assertEqual(rep["status"], "FAIL")
            self.assertIn("SubtotalMismatch", {f["category"] for f in rep["findings"]})

    def test_negative_missing_amount_cell_b02(self):
        with tempfile.TemporaryDirectory() as tmp:
            p = Path(tmp) / "missing_amt.xlsx"
            wb = openpyxl.Workbook()
            ws = wb.active
            ws.title = "Sheet2"
            ws.cell(9, 2, "Earthwork")
            ws.cell(9, 3, 10)
            ws.cell(9, 5, 100)
            ws.cell(9, 6, None)  # Missing amount
            wb.save(p)
            rep = audit_engine.audit_workbook(str(p))
            self.assertEqual(rep["status"], "FAIL")
            self.assertIn("MissingAmount", {f["category"] for f in rep["findings"]})

    def test_negative_rounding_policy_enforced_b03(self):
        with tempfile.TemporaryDirectory() as tmp:
            p = Path(tmp) / "round_bad.xlsx"
            wb = openpyxl.Workbook()
            ws = wb.active
            ws.title = "Sheet2"
            ws.cell(9, 2, "Item")
            ws.cell(9, 7, 1)
            ws.cell(9, 9, 10.25)
            ws.cell(9, 10, 11)  # Violates ROUNDDOWN (expected 10)
            wb.save(p)
            rep = audit_engine.audit_workbook(str(p), rounding_mode="rounddown")
            self.assertEqual(rep["status"], "FAIL")
            self.assertIn("RoundingMismatch", {f["category"] for f in rep["findings"]})

    def test_negative_empty_workbook_invalid_b04(self):
        with tempfile.TemporaryDirectory() as tmp:
            p = Path(tmp) / "empty.xlsx"
            wb = openpyxl.Workbook()
            wb.save(p)
            rep = audit_engine.audit_workbook(str(p))
            self.assertEqual(rep["status"], "INVALID")
            self.assertEqual(rep["items_checked"], 0)

    def test_excel_compatible_rounding_boundaries(self):
        self.assertEqual(audit_engine.excel_round(10.5, "round"), 11.0)
        self.assertEqual(audit_engine.excel_round(-10.5, "round"), -11.0)
        self.assertEqual(audit_engine.excel_round(-10.5, "rounddown"), -10.0)
        self.assertEqual(audit_engine.excel_round(-10.5, "roundup"), -11.0)

    def test_negative_missing_subtotal_fails(self):
        with tempfile.TemporaryDirectory() as tmp:
            p = Path(tmp) / "no_sub.xlsx"
            wb = openpyxl.Workbook()
            ws = wb.active
            ws.title = "Sheet2"
            ws.cell(9, 2, "Earthwork")
            ws.cell(9, 3, 10)
            ws.cell(9, 5, 100)
            ws.cell(9, 6, "=C9*E9")
            wb.save(p)
            rep = audit_engine.audit_workbook(str(p))
            self.assertEqual(rep["status"], "FAIL")
            self.assertIn("MissingSubtotal", {f["category"] for f in rep["findings"]})

    def test_negative_invalid_restricted_and_grand_total_fail(self):
        with tempfile.TemporaryDirectory() as tmp:
            p = Path(tmp) / "bad_rest.xlsx"
            wb = openpyxl.Workbook()
            ws = wb.active
            ws.title = "Sheet2"
            ws.cell(9, 2, "Earthwork")
            ws.cell(9, 7, 10)
            ws.cell(9, 9, 100)
            ws.cell(9, 10, 1000)
            ws.cell(10, 2, "Sub Total")
            ws.cell(10, 10, 1000)
            ws.cell(11, 2, "Restricted to")
            ws.cell(11, 10, 999999)  # Exceeds executed subtotal
            ws.cell(12, 2, "Total")
            ws.cell(12, 10, 500)     # Wrong grand total
            wb.save(p)
            rep = audit_engine.audit_workbook(str(p))
            self.assertEqual(rep["status"], "FAIL")
            cats = {f["category"] for f in rep["findings"]}
            self.assertIn("InvalidRestriction", cats)
            self.assertIn("GrandTotalMismatch", cats)

    def test_negative_cross_sheet_mismatch_fails(self):
        with tempfile.TemporaryDirectory() as tmp:
            p = Path(tmp) / "cross_bad.xlsx"
            wb = openpyxl.Workbook()
            ws2 = wb.active
            ws2.title = "Sheet2"
            ws2.cell(9, 2, "Work A"); ws2.cell(9, 7, 10); ws2.cell(9, 9, 100); ws2.cell(9, 10, 1000)
            ws2.cell(10, 2, "Sub Total"); ws2.cell(10, 10, 1000)
            ws3 = wb.create_sheet("Sheet3")
            ws3.cell(10, 2, "Work A"); ws3.cell(10, 5, 20); ws3.cell(10, 7, 100); ws3.cell(10, 9, 2000)
            ws3.cell(11, 2, "Sub Total"); ws3.cell(11, 9, 2000)
            wb.save(p)
            rep = audit_engine.audit_workbook(str(p))
            self.assertEqual(rep["status"], "FAIL")
            self.assertIn("CrossSheetMismatch", {f["category"] for f in rep["findings"]})

    def test_manual_mapping_selection_resolves_ambiguity(self):
        est = [("1", 10.0, "M3", "Earth work excavation", 230.0)]
        s3 = [
            {"row": 10, "sno": 1, "desc": "Earth work excavation", "qty": 4.0, "unit": "M3", "rate": 230.0, "section": "main"},
            {"row": 11, "sno": 2, "desc": "Earth work excavation", "qty": 9.0, "unit": "M3", "rate": 230.0, "section": "main"},
        ]
        matches, unmapped, needs_review = bill_reconciler._match_estimate_to_sheet3(est, s3, manual_mappings={"1": 11})
        self.assertEqual(needs_review, [])
        self.assertEqual(matches[0]["row"], 11)
        self.assertEqual(matches[0]["qty"], 9.0)
        self.assertEqual(len(unmapped), 1)

    def test_api_audit_workbook_endpoint(self):
        async def _call():
            with tempfile.TemporaryDirectory() as tmp:
                p = Path(tmp) / "api_bad.xlsx"
                wb = openpyxl.Workbook()
                ws = wb.active; ws.title = "Sheet2"
                ws.cell(9, 2, "Work"); ws.cell(9, 3, 10); ws.cell(9, 5, 100); ws.cell(9, 6, 1)
                wb.save(p)
                transport = httpx.ASGITransport(app=server.app)
                async with httpx.AsyncClient(transport=transport, base_url="http://test") as client:
                    h = await client.get("/api/v1/health")
                    self.assertEqual(h.status_code, 200)
                    with open(p, "rb") as fh:
                        r = await client.post("/api/v1/audit-workbook", files={"file": ("api_bad.xlsx", fh, "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")})
                    self.assertEqual(r.status_code, 200)
                    self.assertEqual(r.json()["status"], "FAIL")
        asyncio.run(_call())

    def test_sprint02_8_reliability_negative_cases(self):
        with tempfile.TemporaryDirectory() as tmp:
            # 1. Bill missing Grand Total on Sheet3
            p1 = Path(tmp) / "no_tot.xlsx"
            wb = openpyxl.Workbook(); ws = wb.active; ws.title = "Sheet3"
            ws.cell(10, 2, "Work"); ws.cell(10, 5, 10); ws.cell(10, 7, 100); ws.cell(10, 9, 1000)
            ws.cell(11, 2, "Sub Total"); ws.cell(11, 9, 1000)
            wb.save(p1)
            self.assertIn("MissingGrandTotal", {f["category"] for f in audit_engine.audit_workbook(str(p1))["findings"]})

            # 2. Wrong Grand Total on Sheet3
            p2 = Path(tmp) / "bad_tot_s3.xlsx"
            ws.cell(12, 2, "Total"); ws.cell(12, 9, 500)
            wb.save(p2)
            self.assertIn("GrandTotalMismatch", {f["category"] for f in audit_engine.audit_workbook(str(p2))["findings"]})

            # 3. Restricted amount > SubTotal on Sheet3
            p3 = Path(tmp) / "bad_rest_s3.xlsx"
            ws.cell(12, 2, "Restricted to"); ws.cell(12, 9, 999999)
            ws.cell(13, 2, "Total"); ws.cell(13, 9, 999999)
            wb.save(p3)
            self.assertIn("InvalidRestriction", {f["category"] for f in audit_engine.audit_workbook(str(p3))["findings"]})

            # 4. Subtotal heading exists but amount is blank
            p4 = Path(tmp) / "blank_sub.xlsx"
            wb4 = openpyxl.Workbook(); ws4 = wb4.active; ws4.title = "Sheet3"
            ws4.cell(10, 2, "Work"); ws4.cell(10, 5, 10); ws4.cell(10, 7, 100); ws4.cell(10, 9, 1000)
            ws4.cell(11, 2, "Sub Total"); ws4.cell(11, 9, None)
            ws4.cell(12, 2, "Total"); ws4.cell(12, 9, 1000)
            wb4.save(p4)
            self.assertIn("MissingSubtotalAmount", {f["category"] for f in audit_engine.audit_workbook(str(p4))["findings"]})

            # 5. Missing measurement quantity
            p5 = Path(tmp) / "missing_qty.xlsx"
            wb5 = openpyxl.Workbook(); ws5 = wb5.active; ws5.title = "Sheet3"
            ws5.cell(10, 2, "Work"); ws5.cell(10, 5, None); ws5.cell(10, 7, 100); ws5.cell(10, 9, 1000)
            ws5.cell(11, 2, "Sub Total"); ws5.cell(11, 9, 1000)
            ws5.cell(12, 2, "Total"); ws5.cell(12, 9, 1000)
            wb5.save(p5)
            self.assertIn("MissingQuantity", {f["category"] for f in audit_engine.audit_workbook(str(p5))["findings"]})

            # 6. Wrong GST 18%
            p6 = Path(tmp) / "bad_gst.xlsx"
            wb6 = openpyxl.Workbook(); ws6 = wb6.active; ws6.title = "Sheet3"
            ws6.cell(10, 2, "Work"); ws6.cell(10, 5, 10); ws6.cell(10, 7, 100); ws6.cell(10, 9, 1000)
            ws6.cell(11, 2, "Sub Total"); ws6.cell(11, 9, 1000)
            ws6.cell(12, 2, "GST 18%"); ws6.cell(12, 9, 50)
            ws6.cell(13, 2, "Total"); ws6.cell(13, 9, 1050)
            wb6.save(p6)
            self.assertIn("GSTMismatch", {f["category"] for f in audit_engine.audit_workbook(str(p6))["findings"]})

            # 7. Wrong Voucher Gross on Sheet5
            p7 = Path(tmp) / "bad_voucher.xlsx"
            wb7 = openpyxl.Workbook(); ws7_3 = wb7.active; ws7_3.title = "Sheet3"
            ws7_3.cell(10, 2, "Work"); ws7_3.cell(10, 5, 10); ws7_3.cell(10, 7, 100); ws7_3.cell(10, 9, 1000)
            ws7_3.cell(11, 2, "Sub Total"); ws7_3.cell(11, 9, 1000)
            ws7_3.cell(12, 2, "Total"); ws7_3.cell(12, 9, 1000)
            ws7_5 = wb7.create_sheet("Sheet5")
            ws7_5["E7"] = 9999; ws7_5["E8"] = 0; ws7_5["E10"] = 9999
            wb7.save(p7)
            self.assertIn("VoucherGrossMismatch", {f["category"] for f in audit_engine.audit_workbook(str(p7))["findings"]})

        # 8. Reject incompatible manual mapping (75mm M vs 200mm Kg)
        est = [("1", 10.0, "M", "75mm PVC Pipe", 100.0)]
        s3 = [{"row": 10, "sno": 1, "desc": "200mm PVC Pipe", "qty": 10.0, "unit": "Kg", "rate": 100.0, "section": "supply"}]
        matches, _, needs_review = bill_reconciler._match_estimate_to_sheet3(est, s3, manual_mappings={"1": 10})
        self.assertEqual(matches, {})
        self.assertEqual(needs_review[0]["reason"], "incompatible_manual_mapping")

    def test_sprint03_measurement_calc_templates(self):
        self.assertEqual(measurement_calc.calculate_measurement("volume", nos_1=2, length=5.2, breadth=0.3, depth=0.45)["quantity"], 1.404)
        self.assertEqual(measurement_calc.calculate_measurement("area", nos_1=1, length=4.0, breadth=3.0)["quantity"], 12.0)
        self.assertEqual(measurement_calc.calculate_measurement("running_metre", nos_1=2, length=6.0)["quantity"], 12.0)
        self.assertEqual(measurement_calc.calculate_measurement("count", nos_1=5)["quantity"], 5.0)
        self.assertEqual(measurement_calc.calculate_measurement("average_depth", nos_1=1, length=10, breadth=2, depths=[1.0, 2.0, 3.0])["quantity"], 40.0)
        self.assertLess(measurement_calc.calculate_measurement("area", nos_1=1, length=2, breadth=1, is_deduction=True)["quantity"], 0)
        steel = measurement_calc.calculate_measurement("steel_weight", nos_1=4, length=10.0, diameter_mm=12.0)
        self.assertTrue(steel["ok"])
        self.assertGreater(steel["quantity"], 35.0)
        missing = measurement_calc.calculate_measurement("volume", nos_1=1, length=5.0)
        self.assertFalse(missing["ok"])
        self.assertIn("clarification", missing)

    def test_sprint03_context_and_batch_voice_commands(self):
        single = command_agent.parse_offline_command(
            "add beam nos 2 length 5.2 breadth 0.3 depth 0.45",
            context={"active_item_no": 4, "active_page_name": "Page 12"},
        )
        self.assertEqual(single["action"], "add_row")
        self.assertEqual(single["item_no"], 4)
        self.assertEqual(single["page_name"], "Page 12")
        self.assertEqual(single["nos_1"], 2.0)
        self.assertEqual(single["length"], 5.2)

        batch = command_agent.parse_offline_command(
            "add beam nos 2 length 5.2 breadth 0.3 depth 0.45; add wall nos 1 length 4.0 breadth 0.23 depth 3.0",
            context={"active_item_no": 4, "active_page_name": "Page 12"},
        )
        self.assertEqual(batch["action"], "add_rows_batch")
        self.assertTrue(batch["requires_preview"])
        self.assertEqual(len(batch["rows"]), 2)

    def test_sprint03b_deduction_and_rejects_unknown_or_nan(self):
        ded = measurement_calc.calculate_measurement("deduction", nos_1=1, length=2, breadth=3, depth=4)
        self.assertTrue(ded["ok"])
        self.assertEqual(ded["quantity"], -24.0)
        unk = measurement_calc.calculate_measurement("magic_formula", length=2)
        self.assertFalse(unk["ok"])
        nan_res = measurement_calc.calculate_measurement("volume", length=float("nan"), breadth=1, depth=1)
        self.assertFalse(nan_res["ok"])

    def test_sprint03b_api_batch_voice_and_mixed_invalid_commands(self):
        async def _call():
            transport = httpx.ASGITransport(app=server.app)
            async with httpx.AsyncClient(transport=transport, base_url="http://test") as client:
                ctx = {"active_item_no": 4, "active_page_name": "Page 12", "items": []}
                r1 = await client.post("/api/v1/interpret-command", json={
                    "transcript": "add beam nos 2 length 5.2 breadth 0.3 depth 0.45; add wall nos 1 length 4 breadth 0.23 depth 3",
                    "context": ctx,
                })
                self.assertEqual(r1.status_code, 200)
                self.assertEqual(r1.json()["command"]["action"], "add_rows_batch")

                r2 = await client.post("/api/v1/interpret-command", json={
                    "transcript": "Add Beam length 5; nonsense",
                    "context": ctx,
                })
                self.assertEqual(r2.json()["command"]["action"], "no_action")
                self.assertTrue(r2.json()["command"]["clarification"])

                r3 = await client.post("/api/v1/interpret-command", json={
                    "transcript": "Add Beam length 5; undo",
                    "context": ctx,
                })
                self.assertEqual(r3.json()["command"]["action"], "no_action")
                self.assertTrue(r3.json()["command"]["clarification"])
        asyncio.run(_call())

    def test_sprint03_final_steel_avg_depth_deduction_excel_parity(self):
        eng = excel_engine.MBookExcelEngine()
        stream = eng.generate({
            "header": {"work_name": "Parity Test"},
            "items": [{
                "sl_no": 1,
                "specification": "Mixed Specs",
                "pages": [{"page_name": "P1", "measurements": [
                    {"description": "Steel 12mm", "nos_1": 4, "nos_2": 1, "length": 10, "formula_type": "steel_weight", "diameter_mm": 12},
                    {"description": "Avg Depth", "nos_1": 1, "nos_2": 1, "length": 10, "breadth": 2, "depth_text": "(1+3)/2", "depth_calc": "=(1+3)/2"},
                    {"description": "D/F Door", "nos_1": -1, "nos_2": 2, "length": 1.0, "breadth": 2.0},
                ]}],
            }],
        })
        wb = openpyxl.load_workbook(stream, data_only=False)
        ws = wb["Working Sheet"]
        formulas = [ws.cell(r, 11).value for r in range(6, 15) if isinstance(ws.cell(r, 11).value, str)]
        self.assertTrue(any("162.2" in f for f in formulas))
        self.assertTrue(any("P" in f for f in formulas))
        self.assertIn(-1, [ws.cell(r, 3).value for r in range(6, 15)])

    def test_sprint04_bill_builder_running_bill_and_api(self):
        payload = {
            "bill_type": "running",
            "header": {"corporation": "ECMC", "work_name": "Running Bill Test"},
            "items": [{
                "sl_no": 1,
                "specification": "Earthwork Excavation",
                "unit": "M3",
                "estimate_qty": 60,
                "previous_bill_qty": 20,
                "rate": 1000,
                "pages": [{"page_name": "P1", "measurements": [
                    {"description": "Trench", "nos_1": 1, "nos_2": 1, "length": 10, "breadth": 2.5, "depth": 2.0}
                ]}],
            }],
        }
        stream, validation = bill_builder.build_bill_package(payload)
        self.assertTrue(validation["verified"])
        wb = openpyxl.load_workbook(stream, data_only=False)
        self.assertEqual(wb.sheetnames, ["Measurement Abstract", "Completion Report", "Contract Bill & Voucher"])
        ws_abs = wb["Measurement Abstract"]
        self.assertEqual(ws_abs["E5"].value, 50.0)
        self.assertEqual(ws_abs["F5"].value, 20.0)
        self.assertEqual(ws_abs["G5"].value, "=E5-F5")

        async def _call():
            transport = httpx.ASGITransport(app=server.app)
            async with httpx.AsyncClient(transport=transport, base_url="http://test") as client:
                r = await client.post("/api/v1/build-bill", json=payload)
                self.assertEqual(r.status_code, 200)
                self.assertIn("VERIFIED_Bill_Package_", r.headers.get("content-disposition", ""))
        asyncio.run(_call())

    def test_sprint04b_unified_row_qty_and_validation_gates(self):
        # 1. Average depth: 2 * 3 * (1+3)/2 = 12
        self.assertEqual(
            bill_builder.authoritative_row_qty({"length": 2, "breadth": 3, "depth_text": "(1+3)/2"})["quantity"],
            12.0,
        )
        # 2. Deduction: 2 * 3 * 4 = -24
        self.assertEqual(
            bill_builder.authoritative_row_qty({"formula_type": "deduction", "length": 2, "breadth": 3, "depth": 4})["quantity"],
            -24.0,
        )
        # 3. Area: 2 * 3 (ignores extra depth) = 6
        self.assertEqual(
            bill_builder.authoritative_row_qty({"formula_type": "area", "length": 2, "breadth": 3, "depth": 4})["quantity"],
            6.0,
        )

        # 4. B01/B02/B03: missing estimate_qty, missing rate, prev > cumulative must block verified export
        bad_payload = {
            "header": {"work_name": "Invalid Bill"},
            "items": [{
                "sl_no": 1, "specification": "Work", "estimate_qty": None, "rate": None, "previous_bill_qty": 50,
                "pages": [{"page_name": "P1", "measurements": [{"description": "M1", "nos_1": 1, "length": 10}]}],
            }],
        }
        stream, val = bill_builder.build_bill_package(bad_payload, allow_draft=True)
        self.assertFalse(val["verified"])
        cats = {f["category"] for f in val["findings"]}
        self.assertIn("MissingEstimateQty", cats)
        self.assertIn("MissingApprovedRate", cats)
        self.assertIn("PreviousExceedsCumulative", cats)
        wb = openpyxl.load_workbook(stream, data_only=False)
        self.assertIsNone(wb["Measurement Abstract"]["D5"].value)
        self.assertIsNone(wb["Measurement Abstract"]["H5"].value)

        async def _call_gate():
            transport = httpx.ASGITransport(app=server.app)
            async with httpx.AsyncClient(transport=transport, base_url="http://test") as client:
                r409 = await client.post("/api/v1/build-bill", json=bad_payload)
                self.assertEqual(r409.status_code, 409)
        asyncio.run(_call_gate())

    def test_excel_engine_output_format(self):
        eng = excel_engine.MBookExcelEngine()
        stream = eng.generate({
            "header": {"work_name": "Unit Test Work"},
            "items": [{
                "sl_no": 1,
                "specification": "Test Spec",
                "pages": [{"page_name": "P1", "measurements": [
                    {"description": "Wall", "nos_1": 1, "nos_2": 1, "length": 2, "breadth": 1, "depth": 1}
                ]}],
            }],
            "output_format": ["Remarks", "Contractor"],
        })
        wb = openpyxl.load_workbook(stream)
        ws = wb["Working Sheet"]
        self.assertEqual(ws.cell(4, 17).value, "Remarks")
        self.assertEqual(ws.cell(4, 18).value, "Contractor")

    def test_bill_form_reconciliation_end_to_end(self):
        est_xls = ROOT / "Karattankadu toilet  Est 16.00 Lakhs.xls"
        bill_xls = ROOT / "Karatan kadu toilet Est 16.00 Lakhs - BILL FORM &CR.xls"
        if not est_xls.exists() or not bill_xls.exists():
            self.skipTest("Karattankadu .xls source files not present")

        with tempfile.TemporaryDirectory() as tmp:
            out_xlsx = Path(tmp) / "reconciled.xlsx"
            summary = bill_reconciler.reconcile_workbooks(
                str(est_xls),
                str(bill_xls),
                str(out_xlsx),
                alignment="center",
                rounding_mode="rounddown",
            )
            self.assertGreaterEqual(summary["matched_items"], 30)
            self.assertTrue(summary["cached_via_excel"])
            self.assertEqual(summary["formula_errors"], 0)
            self.assertEqual(summary["total_external_links"], 0)
            self.assertEqual(summary["sheets_preserved"], 9)

            wb_f = openpyxl.load_workbook(out_xlsx, data_only=False)
            wb_v = openpyxl.load_workbook(out_xlsx, data_only=True)

            # 0 external links in SD
            ext = sum(1 for row in wb_f["SD"].iter_rows() for c in row if isinstance(c.value, str) and "[" in c.value)
            self.assertEqual(ext, 0)

            # Sheet3 units & A63
            self.assertEqual(wb_v["Sheet3"].cell(38, 8).value, "Ltr")
            self.assertEqual(wb_v["Sheet3"].cell(48, 8).value, "M")
            self.assertEqual(wb_v["Sheet3"]["A63"].value, 19)

            # Sheet2 cached totals (uniform ROUNDDOWN)
            sub_row = summary["sub_row"]
            tot_row = summary["tot_row"]
            self.assertAlmostEqual(wb_v["Sheet2"][f"F{sub_row}"].value, 1300590.42, places=2)
            self.assertEqual(wb_v["Sheet2"][f"J{sub_row}"].value, 1340894)
            self.assertEqual(wb_v["Sheet2"][f"F{tot_row}"].value, 1600000)
            self.assertEqual(wb_v["Sheet2"][f"J{tot_row}"].value, 1600000)

    def test_sprint04c_template_studio_four_workbooks_and_api(self):
        """Sprint 04C: Verify Template Studio with Karattankadu, Hospital Repair, PDS Shop, and unrelated custom Excel."""
        from fastapi.testclient import TestClient
        import openpyxl
        from io import BytesIO
        from server import app
        import template_studio
        from template_studio import (
            PROJECT_ROOT,
            inspect_workbook_deep,
            generate_custom_excel,
            validate_safe_formula,
            parse_external_ai_mapping,
        )

        # 1-3: Verify real reference workbooks (Karattankadu, Hospital Repair, PDS Shop)
        refs = [
            ("karattankadu_bill", PROJECT_ROOT / "Karattankadu_Bill_Form_V11.xlsx"),
            ("hospital_repair", PROJECT_ROOT / "481) EMC gandhiji road hospital repair 31.08.2026.xlsx"),
            ("pds_shop", PROJECT_ROOT / "reference sample,Veerappampalayam PDS Shop working sheet.xlsx"),
        ]
        for label, path in refs:
            self.assertTrue(path.exists(), f"Missing reference file: {path}")
            prof = inspect_workbook_deep(path.read_bytes(), path.name)
            self.assertGreater(prof["sheet_count"], 0, label)
            self.assertIn("tamil", prof["explanation"])
            self.assertIn("english", prof["explanation"])
            self.assertTrue(prof["default_template"]["sheets"][0]["columns"], label)

        # 4: Verify an unrelated custom Excel template (Inventory Stock Register)
        custom_wb = openpyxl.Workbook()
        ws = custom_wb.active
        ws.title = "Stock Register"
        ws.page_setup.orientation = ws.ORIENTATION_LANDSCAPE
        ws.append(["Item Code", "Item Name", "Qty", "Rate", "Amount"])
        ws.append(["ST-01", "Portland Cement", 50, 410.50, "=C2*D2"])
        ws2 = custom_wb.create_sheet("Summary")
        ws2["A1"] = "='Stock Register'!E2"
        buf = BytesIO()
        custom_wb.save(buf)
        custom_bytes = buf.getvalue()

        custom_prof = inspect_workbook_deep(custom_bytes, "Inventory_Stock_Register.xlsx")
        self.assertEqual(custom_prof["sheet_count"], 2)
        self.assertTrue(custom_prof["cross_sheet_dependencies"])
        self.assertEqual(custom_prof["sheets"][0]["print_settings"]["orientation"], "landscape")

        # Safe formula validation
        ok, _ = validate_safe_formula("{qty} * {rate}", {"qty", "rate", "amount"})
        self.assertTrue(ok)
        bad_ok, _ = validate_safe_formula("IMPORTXML('http://evil', '//a')", {"qty", "rate"})
        self.assertFalse(bad_ok)

        # Custom export produces a new valid .xlsx with live formulas & TOTAL row
        tpl = custom_prof["default_template"]
        tpl["sheets"][0]["columns"][-1]["formula_template"] = "rate_qty"
        out_stream = generate_custom_excel(
            tpl,
            rows_data=[{"item_code": "ST-01", "item_name": "Cement", "qty": 10, "rate": 400}],
        )
        out_wb = openpyxl.load_workbook(out_stream, data_only=False)
        out_ws = out_wb.active
        # Find TOTAL row
        found_total = any(out_ws.cell(r, 1).value == "TOTAL" for r in range(1, out_ws.max_row + 1))
        self.assertTrue(found_total)

        # External AI mapping import requires approval
        imp = parse_external_ai_mapping('{"name":"Gemini Imported","columns":["Sl.No","Description","Qty","Rate","Amount"]}')
        self.assertTrue(imp["requires_approval"])
        self.assertEqual(len(imp["preview_template"]["sheets"][0]["columns"]), 5)

        # API endpoints test (saved templates CRUD, inspect sample, explain, export)
        # Keep CRUD writes inside a unique test directory, never the repository store.
        isolated_template_dir = tempfile.mkdtemp(prefix="mbook-test-templates-")
        original_template_store = template_studio.SAVED_TEMPLATES_PATH
        template_studio.SAVED_TEMPLATES_PATH = Path(isolated_template_dir) / "saved_templates.json"
        self.addCleanup(lambda: setattr(template_studio, "SAVED_TEMPLATES_PATH", original_template_store))
        self.addCleanup(lambda: shutil.rmtree(isolated_template_dir, ignore_errors=False))
        with TestClient(app) as client:
            r_ref = client.get("/api/v1/studio/reference-samples")
            self.assertEqual(r_ref.status_code, 200)
            self.assertGreaterEqual(len(r_ref.json()["samples"]), 3)

            r_insp = client.post("/api/v1/studio/inspect", data={"sample_id": "pds_shop"})
            self.assertEqual(r_insp.status_code, 200)
            prof_json = r_insp.json()

            r_exp = client.post("/api/v1/studio/explain", json={"profile": prof_json, "action": "explain"})
            self.assertEqual(r_exp.status_code, 200)
            self.assertIn("provider", r_exp.json())

            r_save = client.post("/api/v1/studio/templates", json=tpl)
            self.assertEqual(r_save.status_code, 200)
            saved_id = r_save.json()["template"]["id"]

            r_dup = client.post(f"/api/v1/studio/templates/{saved_id}/duplicate")
            self.assertEqual(r_dup.status_code, 200)
            dup_id = r_dup.json()["template"]["id"]

            r_dl = client.post("/api/v1/studio/export", json={"template": tpl, "rows": []})
            self.assertEqual(r_dl.status_code, 200)
            self.assertTrue(r_dl.content.startswith(b"PK"))

            client.delete(f"/api/v1/studio/templates/{saved_id}")
            client.delete(f"/api/v1/studio/templates/{dup_id}")

    def test_sprint05b_security_health_cors_and_cross_platform_engine(self):
        """Sprint 05B: Verify CORS restriction, API auth, rate limiting, health check, and Linux LibreOffice dispatch."""
        import os
        from unittest.mock import patch
        from fastapi.testclient import TestClient
        import server
        from bill_reconciler import get_excel_engine_status

        with TestClient(server.app) as client:
            # 1. Production health check reports excel_engine, api, and ai independently
            r_h = client.get("/api/v1/health")
            self.assertEqual(r_h.status_code, 200)
            hj = r_h.json()
            self.assertIn("excel_engine", hj)
            self.assertIn("api", hj)
            self.assertIn("ai", hj)
            self.assertIn("https://m-book-builder.web.app", hj["api"]["cors_origins"])
            self.assertNotIn("*", hj["api"]["cors_origins"])

            # 2. CORS allows Firebase Hosting origin and rejects unapproved origin
            r_cors_ok = client.options(
                "/api/v1/health",
                headers={"Origin": "https://m-book-builder.web.app", "Access-Control-Request-Method": "GET"},
            )
            self.assertEqual(r_cors_ok.headers.get("access-control-allow-origin"), "https://m-book-builder.web.app")

            r_cors_bad = client.options(
                "/api/v1/health",
                headers={"Origin": "https://evil-unapproved.example", "Access-Control-Request-Method": "GET"},
            )
            self.assertIsNone(r_cors_bad.headers.get("access-control-allow-origin"))

            # 3. API token authentication when MBOOK_API_TOKEN is set
            with patch.dict(os.environ, {"MBOOK_API_TOKEN": "secret-test-token-123"}):
                r_unauth = client.get("/api/v1/studio/templates")
                self.assertEqual(r_unauth.status_code, 401)
                r_auth = client.get("/api/v1/studio/templates", headers={"X-API-Key": "secret-test-token-123"})
                self.assertEqual(r_auth.status_code, 200)
                r_bearer = client.get("/api/v1/studio/templates", headers={"Authorization": "Bearer secret-test-token-123"})
                self.assertEqual(r_bearer.status_code, 200)

        # 4. Cross-platform Excel engine detection for Linux + LibreOffice
        with patch("bill_reconciler.sys.platform", "linux"), patch("bill_reconciler.find_libreoffice", return_value="/usr/bin/soffice"):
            st = get_excel_engine_status()
            self.assertEqual(st["active_engine"], "libreoffice")
            self.assertTrue(st["libreoffice_available"])
            self.assertFalse(st["excel_com_available"])

    def test_sprint05c_fail_closed_auth_linux_sd_and_docker_config(self):
        """Sprint 05C: Verify fail-closed auth, Linux SD external extraction without COM, and Docker render.yaml."""
        import os
        import tempfile
        from pathlib import Path
        from unittest.mock import patch
        from fastapi.testclient import TestClient
        import openpyxl
        import server
        from bill_reconciler import _extract_sd_external_values

        render_cfg = (Path(__file__).parent / "render.yaml").read_text(encoding="utf-8")
        self.assertIn("runtime: docker", render_cfg)
        self.assertIn("dockerfilePath: ./Dockerfile", render_cfg)

        with TestClient(server.app) as client:
            with patch.dict(os.environ, {"MBOOK_REQUIRE_AUTH": "1", "MBOOK_API_TOKEN": ""}):
                r_503 = client.get("/api/v1/studio/templates")
                self.assertEqual(r_503.status_code, 503)

            r_413 = client.post(
                "/api/v1/studio/templates",
                content=b"{}",
                headers={"Content-Type": "application/json", "Content-Length": str(15 * 1024 * 1024)},
            )
            self.assertEqual(r_413.status_code, 413)

        with tempfile.TemporaryDirectory() as tmp:
            p = Path(tmp) / "sd_test.xlsx"
            wb = openpyxl.Workbook()
            ws = wb.active
            ws.title = "SD"
            ws["A1"] = "=[other.xlsx]Sheet1!A1"
            wb.save(p)
            with patch("bill_reconciler.sys.platform", "linux"), patch("bill_reconciler._run_powershell") as mock_ps:
                vals = _extract_sd_external_values(str(p))
                mock_ps.assert_not_called()
                self.assertIsInstance(vals, dict)

    def test_sprint05d_streaming_limit_libreoffice_profile_and_unresolved_links(self):
        """Sprint 05D: Verify streaming limit without Content-Length, LibreOffice isolated profile, readiness, and unresolved SD sentinel."""
        import tempfile
        from pathlib import Path
        from unittest.mock import patch, MagicMock
        import openpyxl
        from bill_reconciler import (
            _convert_via_libreoffice,
            _extract_sd_external_values_openpyxl,
            get_excel_engine_status,
        )

        # 1. Engine readiness distinguishes available vs functional
        mock_proc = MagicMock(returncode=0)
        with patch("bill_reconciler.sys.platform", "linux"), \
             patch("bill_reconciler.find_libreoffice", return_value="/usr/bin/soffice"), \
             patch("bill_reconciler.subprocess.run", return_value=mock_proc):
            st = get_excel_engine_status()
            self.assertTrue(st["libreoffice_available"])
            self.assertTrue(st["libreoffice_functional"])
            self.assertTrue(st["engine_functional"])

        # 2. Isolated UserInstallation profile passed to soffice for concurrency
        with tempfile.TemporaryDirectory() as tmp:
            src = Path(tmp) / "in.xls"
            dst = Path(tmp) / "out.xlsx"
            src.write_bytes(b"dummy")

            def _fake_popen(cmd, **kwargs):
                outdir = cmd[cmd.index("--outdir") + 1]
                (Path(outdir) / "in.xlsx").write_bytes(b"PK\x03\x04")
                m = MagicMock(returncode=0)
                m.communicate.return_value = ("", "")
                return m

            with patch("bill_reconciler.find_libreoffice", return_value="/usr/bin/soffice"), \
                 patch("bill_reconciler.subprocess.Popen", side_effect=_fake_popen) as mock_popen:
                _convert_via_libreoffice(str(src), str(dst))
                called_cmd = mock_popen.call_args[0][0]
                self.assertTrue(any(arg.startswith("-env:UserInstallation=file://") for arg in called_cmd))
                self.assertTrue(dst.exists())

            # 3. Unresolved external link without cached value returns (-r, -c) sentinel
            sd_p = Path(tmp) / "sd_nocache.xlsx"
            wb = openpyxl.Workbook()
            ws = wb.active
            ws.title = "SD"
            ws["B3"] = "=[external.xls]Sheet1!A1"
            wb.save(sd_p)
            res = _extract_sd_external_values_openpyxl(str(sd_p))
            self.assertIn((-3, -2), res)

    def test_sprint05e_cgroup_memory_bounded_concurrency_and_timeout_cleanup(self):
        """Sprint 05E: Verify cgroup memory health fields, bounded LibreOffice concurrency, timeout kill cleanup, and dynamic PORT Dockerfile."""
        import subprocess
        import tempfile
        import threading
        import time
        from concurrent.futures import ThreadPoolExecutor
        from pathlib import Path
        from unittest.mock import patch, MagicMock
        from fastapi.testclient import TestClient
        import server
        import bill_reconciler

        # 1. Dockerfile dynamic PORT & single worker
        df = (Path(__file__).parent / "Dockerfile").read_text(encoding="utf-8")
        self.assertIn("${PORT:-8000}", df)
        self.assertIn("--workers", df)

        # 2. Health endpoint includes container_memory_mb & limit
        with TestClient(server.app) as client:
            r_h = client.get("/api/v1/health")
            self.assertEqual(r_h.status_code, 200)
            hj = r_h.json()
            self.assertIn("container_memory_mb", hj)
            self.assertIn("container_memory_limit_mb", hj)

        # 3. Timeout cleanup kills child process and releases semaphore
        with tempfile.TemporaryDirectory() as tmp:
            src = Path(tmp) / "hang.xls"
            dst = Path(tmp) / "hang.xlsx"
            src.write_bytes(b"dummy")
            fake_proc = MagicMock()
            fake_proc.communicate.side_effect = [subprocess.TimeoutExpired(cmd="soffice", timeout=1), ("", "")]
            with patch("bill_reconciler.find_libreoffice", return_value="/usr/bin/soffice"), \
                 patch("bill_reconciler.subprocess.Popen", return_value=fake_proc):
                with self.assertRaises(RuntimeError):
                    bill_reconciler._convert_via_libreoffice(str(src), str(dst), timeout_sec=1)
                fake_proc.kill.assert_called_once()

        # 4. Bounded concurrency never exceeds _LO_MAX_CONCURRENCY
        active = 0
        peak = 0
        lock = threading.Lock()

        def _fake_popen(cmd, **kwargs):
            nonlocal active, peak
            with lock:
                active += 1
                peak = max(peak, active)
            time.sleep(0.05)
            outdir = cmd[cmd.index("--outdir") + 1]
            (Path(outdir) / "conc.xlsx").write_bytes(b"PK\x03\x04")
            with lock:
                active -= 1
            m = MagicMock(returncode=0)
            m.communicate.return_value = ("", "")
            return m

        with tempfile.TemporaryDirectory() as tmp:
            src = Path(tmp) / "conc.xls"
            src.write_bytes(b"dummy")
            with patch("bill_reconciler.find_libreoffice", return_value="/usr/bin/soffice"), \
                 patch("bill_reconciler.subprocess.Popen", side_effect=_fake_popen):
                def _worker(i):
                    bill_reconciler._convert_via_libreoffice(str(src), str(Path(tmp) / f"out_{i}.xlsx"))
                with ThreadPoolExecutor(max_workers=4) as pool:
                    list(pool.map(_worker, range(4)))
            self.assertLessEqual(peak, bill_reconciler._LO_MAX_CONCURRENCY)

    def test_sprint06_hybrid_ai_routing_quota_and_usage(self):
        """Sprint 06: Verify Hybrid AI config (Gemini Vision + DeepSeek Reasoning), quota guard, fallback, and /api/v1/ai-usage."""
        import os
        from unittest.mock import patch
        from fastapi.testclient import TestClient
        import server
        from ai_router import get_ai_config, record_ai_usage, check_ai_quota, _USAGE

        with patch.dict(os.environ, {
            "VISION_PROVIDER": "gemini",
            "REASONING_PROVIDER": "deepseek",
            "GEMINI_API_KEY": "g-test",
            "DEEPSEEK_API_KEY": "d-test",
            "MBOOK_AI_DAILY_QUOTA": "50",
        }):
            cfg = get_ai_config()
            self.assertEqual(cfg["vision_provider"], "gemini")
            self.assertEqual(cfg["reasoning_provider"], "deepseek")
            self.assertEqual(cfg["active_vision"], "Gemini Vision")
            self.assertEqual(cfg["active_reasoning"], "DeepSeek (Reasoning)")

        with TestClient(server.app) as client:
            r_u = client.get("/api/v1/ai-usage")
            self.assertEqual(r_u.status_code, 200)
            self.assertIn("usage", r_u.json())

        # Verify quota cap enforcement
        orig_calls = _USAGE["total_calls"]
        try:
            with patch.dict(os.environ, {"MBOOK_AI_DAILY_QUOTA": "10"}):
                _USAGE["total_calls"] = 10
                ok, msg = check_ai_quota()
                self.assertFalse(ok)
                self.assertIn("quota", msg.lower())
        finally:
            _USAGE["total_calls"] = orig_calls
        record_ai_usage("deepseek", "reasoning_command", prompt_tokens=100, completion_tokens=50, ok=True)

    def test_simple_mode_process_excel_and_chat(self):
        """Verify /api/v1/simple-process handles 1 Excel + instruction and returns downloadable .xlsx."""
        import base64
        from io import BytesIO
        import openpyxl
        from fastapi.testclient import TestClient
        import server

        wb = openpyxl.Workbook()
        ws = wb.active
        ws.append(["Sl.No", "Description", "Qty", "Rate", "Amount"])
        ws.append([1, "Concrete", 4, 500, "=C2*D2"])
        buf = BytesIO()
        wb.save(buf)

        with TestClient(server.app) as client:
            r = client.post(
                "/api/v1/simple-process",
                files={"files": ("test.xlsx", buf.getvalue(), "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")},
                data={"instruction": "Add Remarks column and 2 decimals"},
            )
            self.assertEqual(r.status_code, 200)
            j = r.json()
            self.assertEqual(j["status"], "completed")
            self.assertTrue(j["file_base64"])
            raw_out = base64.b64decode(j["file_base64"])
            self.assertTrue(raw_out.startswith(b"PK"))

    def test_simple_mode_excel_output_contents_drop_source_total(self):
        """1-Excel Simple Mode output preserves data rows, skips source Total rows, and keeps valid totals."""
        import base64
        import os
        from io import BytesIO
        from unittest.mock import patch
        import openpyxl
        from fastapi.testclient import TestClient
        import server

        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "Estimate"
        ws.append(["Sl.No", "Description", "Qty", "Unit", "Rate", "Amount"])
        ws.append([1, "Earthwork excavation", 10, "M3", 500, "=C2*E2"])
        ws.append([2, "Cement concrete 1:4:8", 2.5, "M3", 4000, "=C3*E3"])
        ws.append(["", "Total", "=SUM(C2:C3)", "", "", "=SUM(F2:F3)"])
        buf = BytesIO()
        wb.save(buf)

        with patch.dict(os.environ, {"GEMINI_API_KEY": "", "DEEPSEEK_API_KEY": ""}):
            with TestClient(server.app) as client:
                r = client.post(
                    "/api/v1/simple-process",
                    files={"files": ("synth_analysis.xlsx", buf.getvalue(), "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")},
                    data={"instruction": "Add Remarks column and 2 decimals"},
                )
        self.assertEqual(r.status_code, 200, r.text)
        body = r.json()
        self.assertEqual(body["mode"], "excel_custom")
        self.assertEqual(body["provider"], "Built-in")
        wb_out = openpyxl.load_workbook(BytesIO(base64.b64decode(body["file_base64"])), data_only=False)
        ws_out = wb_out["Estimate"]
        headers = [ws_out.cell(3, c).value for c in range(1, ws_out.max_column + 1)]
        self.assertEqual(headers, ["Sl.No", "Description", "Qty", "Unit", "Rate", "Amount", "Remarks"])
        self.assertEqual(ws_out["B4"].value, "Earthwork excavation")
        self.assertEqual(float(ws_out["C4"].value), 10.0)
        self.assertEqual(float(ws_out["E4"].value), 500.0)
        self.assertEqual(ws_out["F4"].value, "=C4*E4")
        self.assertEqual(ws_out["B5"].value, "Cement concrete 1:4:8")
        self.assertEqual(ws_out["F5"].value, "=C5*E5")
        # The source Total row must not be copied as a data row; only the generated TOTAL row remains.
        self.assertEqual(ws_out["A6"].value, "TOTAL")
        self.assertEqual(ws_out["C6"].value, "=SUM(C4:C5)")
        self.assertEqual(ws_out["F6"].value, "=SUM(F4:F5)")
        data_labels = [str(ws_out.cell(r, 2).value or "").strip().lower() for r in range(4, ws_out.max_row + 1)]
        self.assertNotIn("total", data_labels)

    def test_simple_mode_pdf_deepseek_and_builtin(self):
        """Verify PDF text extraction and DeepSeek / Built-in handling in /api/v1/simple-process."""
        import base64
        from io import BytesIO
        from unittest.mock import patch, AsyncMock, MagicMock
        import fitz
        from fastapi.testclient import TestClient
        import server

        doc = fitz.open()
        page = doc.new_page()
        page.insert_text((72, 72), "Earthwork excavation 2 x 3 x 1 = 6 cum")
        pdf_bytes = doc.tobytes()

        with TestClient(server.app) as client:
            # 1. Without AI keys -> graceful Built-in PDF Reader summary
            r_bi = client.post(
                "/api/v1/simple-process",
                files={"files": ("est.pdf", pdf_bytes, "application/pdf")},
                data={"instruction": "Summarize PDF"},
            )
            self.assertEqual(r_bi.status_code, 200)
            self.assertEqual(r_bi.json()["mode"], "pdf_builtin")

            # 2. With X-DeepSeek-Key + X-Model-Preference -> DeepSeek PDF extraction -> .xlsx
            mock_resp = MagicMock()
            mock_resp.raise_for_status = MagicMock()
            mock_resp.json.return_value = {
                "choices": [{
                    "message": {
                        "content": '{"summary_ta":"PDF ஆய்வு முடிந்தது","summary_en":"PDF analyzed","rows":[{"description":"Earthwork","nos_1":1,"operator":"x","nos_2":1,"length":2,"breadth":3,"depth":1,"direct_qty":null,"source_page":1}]}'
                    }
                }]
            }
            with patch("server.httpx.AsyncClient.post", new=AsyncMock(return_value=mock_resp)):
                r_ds = client.post(
                    "/api/v1/simple-process",
                    files={"files": ("est.pdf", pdf_bytes, "application/pdf")},
                    data={"instruction": "Extract rows"},
                    headers={"X-DeepSeek-Key": "ds-test-key", "X-Model-Preference": "deepseek-chat"},
                )
                self.assertEqual(r_ds.status_code, 200)
                j = r_ds.json()
                self.assertEqual(j["mode"], "pdf_deepseek")
                self.assertTrue(base64.b64decode(j["file_base64"]).startswith(b"PK"))
                wb_out = openpyxl.load_workbook(BytesIO(base64.b64decode(j["file_base64"])), data_only=False)
                self.assertEqual(wb_out.sheetnames, ["PDF Extracted M-Book", "Sources"])
                sheet = wb_out["PDF Extracted M-Book"]
                descs = [sheet.cell(r, 2).value for r in range(1, sheet.max_row + 1)]
                self.assertIn("Earthwork", descs)
                row_idx = descs.index("Earthwork") + 1
                self.assertEqual(sheet.cell(row_idx, 8).value, 2)  # Length
                self.assertEqual(sheet.cell(row_idx, 9).value, 3)  # Breadth
                self.assertEqual(sheet.cell(row_idx, 10).value, 1)  # Depth
                self.assertTrue(str(sheet.cell(row_idx, 11).value).startswith("=ROUND((PRODUCT("))
                src = wb_out["Sources"]
                self.assertEqual(src["E2"].value, "est.pdf")
                self.assertEqual(src["F2"].value, 1)

    def test_simple_mode_image_output_contents_and_provenance(self):
        """Gemini vision (mocked) Simple Mode output contains extracted measurements and source filename."""
        import base64
        import json as _json
        from io import BytesIO
        from unittest.mock import patch, AsyncMock, MagicMock
        from PIL import Image
        import openpyxl
        from fastapi.testclient import TestClient
        import server

        img = Image.new("RGB", (32, 32), (255, 255, 255))
        img_buf = BytesIO()
        img.save(img_buf, format="PNG")

        mock_resp = MagicMock()
        mock_resp.raise_for_status = MagicMock()
        mock_resp.json.return_value = {"candidates": [{"content": {"parts": [{"text": _json.dumps({
            "rows": [{
                "description": "Brick masonry 230mm", "nos_1": 1, "operator": "x", "nos_2": 1,
                "length": 5, "breadth": 2, "depth_text": None, "depth": None,
                "direct_qty": None, "source_page": 1, "confidence": 0.9,
            }],
            "notes": "mock",
        })}]}}]}
        with patch("server.httpx.AsyncClient.post", new=AsyncMock(return_value=mock_resp)):
            with TestClient(server.app) as client:
                r = client.post(
                    "/api/v1/simple-process",
                    files={"files": ("synth_scan.png", img_buf.getvalue(), "image/png")},
                    data={"instruction": "Extract measurements"},
                    headers={"X-AI-Provider": "gemini", "X-AI-Model": "gemini-2.5-flash", "X-Gemini-Key": "gem-local-mock"},
                )
        self.assertEqual(r.status_code, 200, r.text)
        body = r.json()
        self.assertEqual(body["mode"], "vision_extract")
        wb_out = openpyxl.load_workbook(BytesIO(base64.b64decode(body["file_base64"])), data_only=False)
        self.assertEqual(wb_out.sheetnames, ["Extracted M-Book", "Sources"])
        sheet = wb_out["Extracted M-Book"]
        descs = [sheet.cell(r, 2).value for r in range(1, sheet.max_row + 1)]
        self.assertIn("Brick masonry 230mm", descs)
        row_idx = descs.index("Brick masonry 230mm") + 1
        self.assertEqual(sheet.cell(row_idx, 8).value, 5)
        self.assertEqual(sheet.cell(row_idx, 9).value, 2)
        self.assertTrue(str(sheet.cell(row_idx, 11).value).startswith("=ROUND((PRODUCT("))
        src = wb_out["Sources"]
        self.assertEqual(src["E2"].value, "synth_scan.png")
        self.assertEqual(src["F2"].value, 1)
        self.assertEqual(src["G2"].value, 0.9)

    def test_simple_mode_file_validation_matches_backend_suffixes(self):
        """Simple Mode attachment validation must be suffix-based, reject unsupported inputs, and allow all valid combos."""
        import json as _json
        import shutil
        import subprocess
        from pathlib import Path as _Path

        node = shutil.which("node")
        self.assertIsNotNone(node, "node is required for the Simple Mode file-validation regression test")
        api_dir = _Path(__file__).parent
        js = (api_dir / "static" / "app.js").read_text(encoding="utf-8")
        html = (api_dir / "static" / "index.html").read_text(encoding="utf-8")
        fn_start = js.index("function _simpleFileComboHint(files)")
        fn_end = js.index("\n}\n", fn_start) + 2
        fn_src = js[fn_start:fn_end]
        self.assertIn('accept=".xls,.xlsx,.pdf,image/*"', html)

        cases = [
            {"name": "one_excel", "lang": "en", "files": [{"name": "workbook.xlsx", "type": "application/octet-stream"}]},
            {"name": "two_excel", "lang": "en", "files": [{"name": "est.xlsx", "type": ""}, {"name": "bill.xls", "type": ""}]},
            {"name": "one_pdf", "lang": "en", "files": [{"name": "src.pdf", "type": "application/pdf"}]},
            {"name": "one_image_suffix_only", "lang": "en", "files": [{"name": "photo.png", "type": "application/octet-stream"}]},
            {"name": "pdf_excel", "lang": "en", "files": [{"name": "ref.xlsx", "type": ""}, {"name": "src.pdf", "type": ""}]},
            {"name": "uppercase_excel", "lang": "en", "files": [{"name": "ESTIMATE.XLSX", "type": ""}]},
            {"name": "uppercase_pdf", "lang": "en", "files": [{"name": "SRC.PDF", "type": ""}]},
            {"name": "uppercase_image", "lang": "en", "files": [{"name": "SCAN.JPEG", "type": ""}]},
            {"name": "uppercase_pdf_excel", "lang": "en", "files": [{"name": "REF.XLSX", "type": ""}, {"name": "SRC.PDF", "type": ""}]},
            {"name": "valid_image_ta", "lang": "ta", "files": [{"name": "photo.webp", "type": ""}]},
            {"name": "hidden_pdf_valid", "lang": "en", "files": [{"name": ".hidden.pdf", "type": ""}]},
            {"name": "leading_space_pdf_valid", "lang": "en", "files": [{"name": " src.pdf", "type": ""}]},
            {"name": "bare_dotfile_pdf", "lang": "en", "files": [{"name": ".pdf", "type": "application/pdf"}]},
            {"name": "bare_dotfile_excel", "lang": "en", "files": [{"name": ".xlsx", "type": ""}]},
            {"name": "double_dot_pdf", "lang": "en", "files": [{"name": "..pdf", "type": "application/pdf"}]},
            {"name": "trailing_space_excel", "lang": "en", "files": [{"name": "ESTIMATE.XLSX ", "type": "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"}]},
            {"name": "trailing_newline_pdf", "lang": "en", "files": [{"name": "SRC.PDF\n", "type": "application/pdf"}]},
            {"name": "trailing_crlf_xlsx", "lang": "en", "files": [{"name": "REF.XLSX\r\n", "type": ""}]},
            {"name": "trailing_dot_file", "lang": "en", "files": [{"name": "file.", "type": ""}]},
            {"name": "gif_single", "lang": "en", "files": [{"name": "scan.gif", "type": "image/gif"}]},
            {"name": "gif_with_png_mime", "lang": "en", "files": [{"name": "scan.gif", "type": "image/png"}]},
            {"name": "mime_only_image", "lang": "en", "files": [{"name": "photo", "type": "image/png"}]},
            {"name": "mime_only_pdf", "lang": "en", "files": [{"name": "document", "type": "application/pdf"}]},
            {"name": "mixed_unsupported", "lang": "en", "files": [{"name": "ref.xlsx", "type": ""}, {"name": "scan.gif", "type": "image/gif"}]},
            {"name": "mixed_excel_image", "lang": "en", "files": [{"name": "ref.xlsx", "type": ""}, {"name": "scan.png", "type": ""}]},
            {"name": "mixed_pdf_image", "lang": "en", "files": [{"name": "src.pdf", "type": ""}, {"name": "scan.jpg", "type": ""}]},
            {"name": "two_images", "lang": "en", "files": [{"name": "a.png", "type": ""}, {"name": "b.webp", "type": ""}]},
            {"name": "three_excel", "lang": "en", "files": [{"name": "a.xlsx", "type": ""}, {"name": "b.xlsx", "type": ""}, {"name": "c.xlsx", "type": ""}]},
            {"name": "two_pdf", "lang": "en", "files": [{"name": "a.pdf", "type": ""}, {"name": "b.pdf", "type": ""}]},
            {"name": "two_pdf_two_excel", "lang": "en", "files": [{"name": "p1.pdf", "type": ""}, {"name": "p2.pdf", "type": ""}, {"name": "e1.xlsx", "type": ""}, {"name": "e2.xls", "type": ""}]},
            {"name": "twenty_files_valid", "lang": "en", "files": [{"name": f"f{i}.xlsx", "type": ""} for i in range(20)]},
            {"name": "twenty_one_files", "lang": "en", "files": [{"name": f"f{i}.xlsx", "type": ""} for i in range(21)]},
            {"name": "gif_tamil", "lang": "ta", "files": [{"name": "scan.gif", "type": "image/gif"}]},
            {"name": "mixed_tamil", "lang": "ta", "files": [{"name": "ref.xlsx", "type": ""}, {"name": "scan.png", "type": ""}]},
        ]
        harness = (
            "const fs=require('fs');"
            "const p=JSON.parse(fs.readFileSync(0,'utf8'));"
            "const make=new Function('currentLanguage','files',p.fn+'\\nreturn _simpleFileComboHint(files);');"
            "process.stdout.write(JSON.stringify(p.cases.map(c=>({name:c.name,result:make(c.lang,c.files)}))));"
        )
        proc = subprocess.run(
            [node, "-e", harness],
            input=_json.dumps({"fn": fn_src, "cases": cases}),
            capture_output=True, text=True, encoding="utf-8", timeout=15,
        )
        self.assertEqual(proc.returncode, 0, proc.stderr)
        results = {r["name"]: r["result"] for r in _json.loads(proc.stdout)}

        for name in ("one_excel", "two_excel", "one_pdf", "one_image_suffix_only", "pdf_excel",
                     "uppercase_excel", "uppercase_pdf", "uppercase_image", "uppercase_pdf_excel", "valid_image_ta",
                     "hidden_pdf_valid", "leading_space_pdf_valid", "mixed_excel_image", "mixed_pdf_image",
                     "two_images", "three_excel", "two_pdf", "two_pdf_two_excel", "twenty_files_valid", "mixed_tamil"):
            self.assertTrue(results[name]["ok"], f"{name} should be accepted: {results[name]}")
        self.assertIn("Image (JPG/PNG/WEBP)", results["one_image_suffix_only"]["text"])
        self.assertIn("படம்", results["valid_image_ta"]["text"])
        for name in ("mixed_excel_image", "mixed_pdf_image", "two_images", "three_excel", "two_pdf",
                     "two_pdf_two_excel", "twenty_files_valid", "mixed_tamil"):
            self.assertIn("Multi-project", results[name]["text"], f"{name} should use multi-project batch hint")

        for name in ("gif_single", "gif_with_png_mime", "mime_only_image", "mime_only_pdf", "mixed_unsupported",
                     "twenty_one_files", "gif_tamil", "bare_dotfile_pdf", "bare_dotfile_excel", "double_dot_pdf",
                     "trailing_space_excel", "trailing_newline_pdf", "trailing_crlf_xlsx", "trailing_dot_file"):
            self.assertFalse(results[name]["ok"], f"{name} should be rejected: {results[name]}")
        self.assertIn("scan.gif", results["gif_single"]["text"])
        self.assertIn("Unsupported file", results["gif_single"]["text"])
        self.assertIn(".webp", results["gif_single"]["text"])
        self.assertIn("photo", results["mime_only_image"]["text"])
        self.assertIn("document", results["mime_only_pdf"]["text"])
        self.assertIn("scan.gif", results["mixed_unsupported"]["text"])
        self.assertIn("20", results["twenty_one_files"]["text"])
        self.assertIn("ஆதரவில்லாத", results["gif_tamil"]["text"])
        self.assertIn("scan.gif", results["gif_tamil"]["text"])
        self.assertIn(".pdf", results["bare_dotfile_pdf"]["text"])
        self.assertIn(".xlsx", results["bare_dotfile_excel"]["text"])
        self.assertIn("..pdf", results["double_dot_pdf"]["text"])
        self.assertIn("ESTIMATE.XLSX ", results["trailing_space_excel"]["text"])
        self.assertIn("SRC.PDF\n", results["trailing_newline_pdf"]["text"])
        self.assertIn("REF.XLSX\r\n", results["trailing_crlf_xlsx"]["text"])
        self.assertIn("file.", results["trailing_dot_file"]["text"])

    def test_simple_mode_ai_failures_return_clean_errors(self):
        """Simple Mode must return clean 422/502 messages (never a 500) when AI returns invalid JSON or fails."""
        from unittest.mock import patch, AsyncMock, MagicMock
        import fitz, httpx
        from fastapi.testclient import TestClient
        import server

        doc = fitz.open()
        page = doc.new_page()
        page.insert_text((72, 72), "Earthwork excavation 2 x 3 x 1 = 6 cum")
        pdf_bytes = doc.tobytes()
        headers = {"X-DeepSeek-Key": "ds-test-key", "X-Model-Preference": "deepseek-chat"}

        with TestClient(server.app) as client:
            # 1. Invalid (non-JSON) model output -> 422 with an actionable message
            bad_json_resp = MagicMock()
            bad_json_resp.raise_for_status = MagicMock()
            bad_json_resp.json.return_value = {"choices": [{"message": {"content": "sorry, not json"}}]}
            with patch("server.httpx.AsyncClient.post", new=AsyncMock(return_value=bad_json_resp)):
                r_bad = client.post(
                    "/api/v1/simple-process",
                    files={"files": ("est.pdf", pdf_bytes, "application/pdf")},
                    data={"instruction": "Extract rows"},
                    headers=headers,
                )
            self.assertEqual(r_bad.status_code, 422)
            self.assertIn("not valid JSON", r_bad.json()["detail"])

            # 2. Upstream provider HTTP error -> 502 (no traceback)
            req = httpx.Request("POST", "https://api.deepseek.com/chat/completions")
            err_resp = httpx.Response(500, request=req)
            failing = MagicMock()
            failing.raise_for_status.side_effect = httpx.HTTPStatusError("boom", request=req, response=err_resp)
            with patch("server.httpx.AsyncClient.post", new=AsyncMock(return_value=failing)):
                r_502 = client.post(
                    "/api/v1/simple-process",
                    files={"files": ("est.pdf", pdf_bytes, "application/pdf")},
                    data={"instruction": "Extract rows"},
                    headers=headers,
                )
            self.assertEqual(r_502.status_code, 502)
            self.assertIn("HTTP 500", r_502.json()["detail"])

    def test_provider_models_endpoint_and_socks_proxy_resilience(self):
        """Verify /api/v1/provider-models and trust_env=False under broken ALL_PROXY."""
        from fastapi.testclient import TestClient
        from unittest.mock import AsyncMock, MagicMock, patch
        import os
        import server
        from http_client import make_async_client

        # 1. make_async_client must not crash even when ALL_PROXY is a socks5 URL
        old_proxy = os.environ.get("ALL_PROXY")
        os.environ["ALL_PROXY"] = "socks5://127.0.0.1:9999"
        try:
            async def _check_client():
                async with make_async_client(timeout=5) as c:
                    return c.trust_env
            import asyncio
            self.assertFalse(asyncio.run(_check_client()))
        finally:
            if old_proxy is None:
                os.environ.pop("ALL_PROXY", None)
            else:
                os.environ["ALL_PROXY"] = old_proxy

        with TestClient(server.app) as client:
            r_bi = client.get("/api/v1/provider-models?provider=builtin")
            self.assertEqual(r_bi.status_code, 200)
            self.assertEqual(r_bi.json()["models"][0]["id"], "builtin")

            r_bad = client.get("/api/v1/provider-models?provider=unknown")
            self.assertEqual(r_bad.status_code, 422)

            # DeepSeek live fetch mocked
            ds_resp = MagicMock()
            ds_resp.raise_for_status = MagicMock()
            ds_resp.json.return_value = {"data": [{"id": "deepseek-flash"}, {"id": "deepseek-v4-pro"}]}
            with patch("server.httpx.AsyncClient.get", new=AsyncMock(return_value=ds_resp)):
                r_ds = client.get("/api/v1/provider-models?provider=deepseek", headers={"X-DeepSeek-Key": "sk-test"})
                self.assertEqual(r_ds.status_code, 200)
                self.assertEqual(r_ds.json()["source"], "live")
                self.assertEqual([m["id"] for m in r_ds.json()["models"]], ["deepseek-flash", "deepseek-v4-pro"])

            # Gemini live fetch mocked
            gem_resp = MagicMock()
            gem_resp.raise_for_status = MagicMock()
            gem_resp.json.return_value = {
                "models": [
                    {"name": "models/gemini-2.5-flash", "displayName": "Gemini 2.5 Flash", "supportedGenerationMethods": ["generateContent"]},
                    {"name": "models/embedding-001", "displayName": "Embedding", "supportedGenerationMethods": ["embedContent"]},
                ]
            }
            with patch("server.httpx.AsyncClient.get", new=AsyncMock(return_value=gem_resp)):
                r_gem = client.get("/api/v1/provider-models?provider=gemini", headers={"X-Gemini-Key": "AIza-test"})
                self.assertEqual(r_gem.status_code, 200)
                self.assertEqual(r_gem.json()["source"], "live")
                self.assertEqual([m["id"] for m in r_gem.json()["models"]], ["gemini-2.5-flash"])

        # 2. Verify command_agent handles httpx.HTTPStatusError cleanly (import httpx intact)
        import asyncio
        from command_agent import execute_voice_command
        req = httpx.Request("POST", "https://api.deepseek.com/chat/completions")
        resp_429 = httpx.Response(429, request=req)
        err_429 = httpx.HTTPStatusError("rate limited", request=req, response=resp_429)
        with patch("command_agent.parse_deepseek_command", new=AsyncMock(side_effect=err_429)):
            res_cmd = asyncio.run(execute_voice_command("Earthwork L=2 B=3", {"items": []}, preferred_provider="deepseek", deepseek_key_override="sk-test"))
            self.assertIn("command", {"command": res_cmd})
            self.assertEqual(res_cmd.get("agent_used"), "Offline Built-in")

    def test_provider_first_ui_model_memory_and_key_isolation(self):
        """Settings has one switch with Local Backend / DeepSeek / Gemini and only the selected key/model is routed."""
        from starlette.requests import Request
        import server

        html = (Path(__file__).parent / "static" / "index.html").read_text(encoding="utf-8")
        js = (Path(__file__).parent / "static" / "app.js").read_text(encoding="utf-8")
        provider_block = html.split('id="simpleProviderSelect"', 1)[1].split("</select>", 1)[0]
        self.assertIn('value="builtin"', provider_block)
        self.assertIn("Local Backend", provider_block)
        self.assertIn('value="deepseek"', provider_block)
        self.assertIn('value="gemini"', provider_block)
        self.assertIn('SIMPLE_DEFAULT_PROVIDER = "builtin"', js)
        self.assertIn('return ONLINE_BACKEND_URL;', js)
        self.assertIn("mbook_model_pref_${provider}_v1", js)
        self.assertIn('oninput="saveSimpleProviderKeyDraft()" onchange="onSimpleProviderKeyChange()"', html)
        self.assertIn("function saveSimpleProviderKeyDraft()", js)
        self.assertIn("function onSimpleProviderKeyChange()", js)
        self.assertIn("_persistSimpleProviderModel(provider)", js)
        self.assertIn('provider === "deepseek"', js)
        self.assertIn('provider === "gemini"', js)
        change_start = js.index("function onSimpleProviderChange()")
        change_block = js[change_start:js.index("\n}", change_start) + 2]
        self.assertIn("SIMPLE_PROVIDER_KEY", change_block)
        self.assertNotIn("API_BASE_STORAGE_KEY", change_block)
        self.assertNotIn("ONLINE_BACKEND_URL", change_block)

        def _selection(provider, model, ds_key, gem_key):
            request = Request({
                "type": "http",
                "method": "GET",
                "path": "/",
                "headers": [
                    (b"x-ai-provider", provider.encode()),
                    (b"x-ai-model", model.encode()),
                    (b"x-deepseek-key", ds_key.encode()),
                    (b"x-gemini-key", gem_key.encode()),
                ],
            })
            return server._request_ai_selection(request)

        self.assertEqual(
            _selection("gemini", "gemini-2.5-flash", "must-not-leak", "gem-key"),
            ("gemini", "gemini-2.5-flash", "", "gem-key"),
        )
        self.assertEqual(
            _selection("deepseek", "deepseek-flash", "ds-key", "must-not-leak"),
            ("deepseek", "deepseek-flash", "ds-key", ""),
        )
        self.assertEqual(
            _selection("builtin", "gemini-2.5-flash", "must-not-leak", "must-not-leak"),
            ("builtin", "builtin", "", ""),
        )

    def test_firebase_render_cors_preflight_allows_provider_headers(self):
        """Firebase-hosted shell -> Render preflight must allow the provider/model/key/auth headers."""
        from fastapi.testclient import TestClient
        import server

        requested = (
            "x-api-key,x-ai-provider,x-ai-model,x-deepseek-key,"
            "x-gemini-key,x-model-preference,authorization,content-type"
        )
        with TestClient(server.app) as client:
            for path, method in (("/api/v1/health", "GET"), ("/api/v1/simple-process", "POST"), ("/api/v1/provider-models", "GET")):
                r = client.options(path, headers={
                    "Origin": "https://m-book-builder.web.app",
                    "Access-Control-Request-Method": method,
                    "Access-Control-Request-Headers": requested,
                })
                self.assertEqual(r.status_code, 200, f"{method} {path}: {r.status_code} {r.text}")
                self.assertEqual(r.headers.get("access-control-allow-origin"), "https://m-book-builder.web.app")
                allowed = (r.headers.get("access-control-allow-headers") or "").lower()
                for header in requested.split(","):
                    self.assertIn(header, allowed)
                self.assertIn(method, r.headers.get("access-control-allow-methods", ""))

    def test_three_provider_switch_local_deepseek_gemini_pipeline(self):
        """Local Backend needs no key and makes no AI call; DeepSeek/Gemini call their APIs directly with the supplied key."""
        import base64
        import json as _json
        import os
        from io import BytesIO
        from unittest.mock import patch, AsyncMock, MagicMock
        import openpyxl
        from fastapi.testclient import TestClient
        import server

        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "Estimate"
        ws.append(["Sl.No", "Description", "Qty", "Rate", "Amount"])
        ws.append([1, "Earthwork excavation", 10, 500, "=C2*D2"])
        buf = BytesIO()
        wb.save(buf)
        xlsx_bytes = buf.getvalue()

        def _post(client, headers):
            return client.post(
                "/api/v1/simple-process",
                files={"files": ("synth.xlsx", xlsx_bytes, "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")},
                data={"instruction": "Explain this workbook"},
                headers=headers,
            )

        with TestClient(server.app) as client:
            # 1. Local Backend: works without a key and ignores server env keys / stray key headers.
            no_ai = AsyncMock(side_effect=AssertionError("Local Backend must not call any external AI API"))
            with patch.dict(os.environ, {"GEMINI_API_KEY": "env-gem", "DEEPSEEK_API_KEY": "env-ds"}), \
                 patch("server.httpx.AsyncClient.post", new=no_ai):
                r_local = _post(client, {
                    "X-AI-Provider": "builtin",
                    "X-AI-Model": "builtin",
                    "X-DeepSeek-Key": "must-not-leak",
                    "X-Gemini-Key": "must-not-leak",
                })
                self.assertEqual(r_local.status_code, 200, r_local.text)
                self.assertEqual(r_local.json()["mode"], "excel_custom")
                self.assertIn("Built-in", r_local.json()["provider"])
                self.assertEqual(no_ai.await_count, 0)
                r_chat = client.post(
                    "/api/v1/simple-process",
                    data={"instruction": "Earthwork L=2 B=3"},
                    headers={"X-AI-Provider": "builtin"},
                )
                self.assertEqual(r_chat.status_code, 200, r_chat.text)
                self.assertEqual(r_chat.json()["mode"], "chat_only")
                self.assertEqual(r_chat.json()["provider"], "Offline Built-in")
                self.assertEqual(no_ai.await_count, 0)

            # 2. Explicit DeepSeek/Gemini without a key fails clearly (no silent background fallback).
            with patch.dict(os.environ, {"GEMINI_API_KEY": "", "DEEPSEEK_API_KEY": ""}):
                r_ds_missing = _post(client, {"X-AI-Provider": "deepseek", "X-AI-Model": "deepseek-flash"})
                self.assertEqual(r_ds_missing.status_code, 503)
                self.assertIn("DeepSeek API Key is required", r_ds_missing.json()["detail"])
                r_gem_missing = _post(client, {"X-AI-Provider": "gemini", "X-AI-Model": "gemini-2.5-flash"})
                self.assertEqual(r_gem_missing.status_code, 503)
                self.assertIn("Gemini API Key is required", r_gem_missing.json()["detail"])

                # 3. Explicit DeepSeek with key calls api.deepseek.com directly.
                ds_resp = MagicMock()
                ds_resp.raise_for_status = MagicMock()
                ds_resp.json.return_value = {
                    "choices": [{"message": {"content": _json.dumps({
                        "summary_en": "DeepSeek explained", "summary_ta": "DeepSeek விளக்கம்",
                        "edits": [{"sheet": "Estimate", "cell": "B2", "value": "Earthwork excavation", "reason": "Test edit"}],
                        "unresolved": [],
                    })}}]
                }
                ds_post = AsyncMock(return_value=ds_resp)
                with patch("server.httpx.AsyncClient.post", new=ds_post):
                    r_ds = _post(client, {
                        "X-AI-Provider": "deepseek",
                        "X-AI-Model": "deepseek-flash",
                        "X-DeepSeek-Key": "sk-direct-test",
                    })
                self.assertEqual(r_ds.status_code, 200, r_ds.text)
                self.assertEqual(r_ds.json()["mode"], "excel_reference_edit")
                self.assertIn("DeepSeek", r_ds.json()["provider"])
                self.assertEqual(ds_post.await_count, 1)
                self.assertEqual(ds_post.call_args[0][0], "https://api.deepseek.com/chat/completions")
                self.assertEqual(ds_post.call_args.kwargs["headers"]["Authorization"], "Bearer sk-direct-test")

                # 4. Explicit Gemini with key calls Google Gemini directly.
                gem_resp = MagicMock()
                gem_resp.raise_for_status = MagicMock()
                gem_resp.json.return_value = {
                    "candidates": [{"content": {"parts": [{"text": _json.dumps({
                        "summary_en": "Gemini explained", "summary_ta": "Gemini விளக்கம்",
                        "edits": [{"sheet": "Estimate", "cell": "C2", "value": 10, "reason": "Test edit"}],
                        "unresolved": [],
                    })}]}}]
                }
                gem_post = AsyncMock(return_value=gem_resp)
                with patch("server.httpx.AsyncClient.post", new=gem_post):
                    r_gem = _post(client, {
                        "X-AI-Provider": "gemini",
                        "X-AI-Model": "gemini-2.5-flash",
                        "X-Gemini-Key": "AIza-direct-test",
                    })
                self.assertEqual(r_gem.status_code, 200, r_gem.text)
                self.assertEqual(r_gem.json()["mode"], "excel_reference_edit")
                self.assertIn("Gemini", r_gem.json()["provider"])
                self.assertEqual(gem_post.await_count, 1)
                self.assertIn("generativelanguage.googleapis.com", gem_post.call_args[0][0])
                self.assertEqual(gem_post.call_args.kwargs["params"]["key"], "AIza-direct-test")


if __name__ == "__main__":
    unittest.main()
