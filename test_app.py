import json
import shutil
import tempfile
import unittest
from pathlib import Path

from openpyxl import load_workbook
from openpyxl.cell.cell import MergedCell

from excel_engine import MBookExcelEngine


ROOT = Path(__file__).parent
SAMPLE = ROOT / "sample_project.json"
class MBookAuditTests(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.data = json.loads(SAMPLE.read_text(encoding="utf-8"))
        cls._isolated_dir = Path(tempfile.mkdtemp(prefix="mbook-test-app-"))
        cls.addClassCleanup(shutil.rmtree, cls._isolated_dir, ignore_errors=False)
        cls.output = cls._isolated_dir / "output_test_generated.xlsx"
        stream = MBookExcelEngine().generate(cls.data)
        cls.output.write_bytes(stream.getvalue())
        cls.ws = load_workbook(cls.output, data_only=False).active

    def test_complete_sample_counts(self):
        self.assertEqual(len(self.data["items"]), 15)
        self.assertEqual(sum(bool(p.get("page_name")) for i in self.data["items"] for p in i["pages"]), 24)
        self.assertEqual(sum(len(p["measurements"]) for i in self.data["items"] for p in i["pages"]), 184)

    def test_headers_and_specifications_are_merged(self):
        merges = {str(rng) for rng in self.ws.merged_cells.ranges}
        self.assertTrue({"A1:K1", "A2:K2", "A3:K3", "B6:K6", "B105:K105", "B217:K217"}.issubset(merges))

    def test_upvc_window_is_not_door_specification(self):
        text = str(self.ws["B217"].value)
        self.assertIn("window", text.lower())
        self.assertNotEqual(text, str(self.ws["B212"].value))

    def test_item_one_rate_and_totals(self):
        self.assertEqual(self.ws["L103"].value, 282.15)
        total_rows = [103, 114, 123, 129, 133, 210, 215, 220, 226, 236, 241, 245, 249, 253, 257]
        for row in total_rows:
            self.assertIsInstance(self.ws.cell(row, 11).value, str)
            self.assertTrue(self.ws.cell(row, 11).value.startswith("=SUM("))

    def test_all_borders_and_print_setup(self):
        for row in range(1, self.ws.max_row + 1):
            for col in range(1, 17):
                cell = self.ws.cell(row, col)
                if isinstance(cell, MergedCell):
                    continue
                self.assertIsNotNone(cell.border.left.style, cell.coordinate)
                self.assertIsNotNone(cell.border.right.style, cell.coordinate)
                self.assertIsNotNone(cell.border.top.style, cell.coordinate)
                self.assertIsNotNone(cell.border.bottom.style, cell.coordinate)
        self.assertEqual(self.ws.freeze_panes, "A6")
        self.assertEqual(self.ws.sheet_properties.pageSetUpPr.fitToPage, True)
        self.assertEqual(self.ws.page_setup.fitToWidth, 1)

    def test_voice_agent_offline_commands(self):
        from command_agent import parse_offline_command
        
        # Test 1: Add row
        cmd1 = parse_offline_command("Item 1 Page 3 Beam side 4 into 6 into 0.58 add pannu")
        self.assertEqual(cmd1["action"], "add_row")
        self.assertEqual(cmd1["item_no"], 1)
        self.assertEqual(cmd1["page_name"], "Page 3")
        
        # Test 2: Update field
        cmd2 = parse_offline_command("Item 1 row 2 length 15.5")
        self.assertEqual(cmd2["action"], "update_field")
        self.assertEqual(cmd2["field"], "length")
        self.assertEqual(cmd2["value"], "15.5")
        
        # Test 3: Export Excel
        cmd3 = parse_offline_command("Excel download pannu")
        self.assertEqual(cmd3["action"], "export_excel")
        
        # Test 4: Undo
        cmd4 = parse_offline_command("Undo pannu")
        self.assertEqual(cmd4["action"], "undo")

    def test_interpret_command_endpoint(self):
        from fastapi.testclient import TestClient
        from server import app
        
        client = TestClient(app)
        res = client.post("/api/v1/interpret-command", json={"transcript": "Item 1 row 2 length 18.5", "context": {}})
        self.assertEqual(res.status_code, 200)
        body = res.json()
        self.assertIn("command", body)
        self.assertEqual(body["command"]["action"], "update_field")
        self.assertEqual(body["command"]["value"], "18.5")


if __name__ == "__main__":
    unittest.main(verbosity=2)
