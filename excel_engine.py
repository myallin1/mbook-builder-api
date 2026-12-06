import io
import math
from pathlib import Path
import openpyxl
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
from openpyxl.utils import get_column_letter


class MBookExcelEngine:
    def __init__(self):
        # Fonts
        self.font_header_corp = Font(name="Book Antiqua", size=13, bold=True)
        self.font_header_sub = Font(name="Book Antiqua", size=11, bold=True)
        self.font_table_head = Font(name="Book Antiqua", size=11, bold=True)
        self.font_item_spec = Font(name="Book Antiqua", size=11, bold=True)
        self.font_page = Font(name="Book Antiqua", size=11, bold=True, color="000080")
        self.font_row = Font(name="Book Antiqua", size=11, bold=False)
        self.font_total = Font(name="Book Antiqua", size=11, bold=True)

        # Alignments
        self.align_center = Alignment(horizontal="center", vertical="center")
        self.align_left = Alignment(horizontal="left", vertical="center")
        self.align_right = Alignment(horizontal="right", vertical="center")
        self.align_wrap_left = Alignment(horizontal="left", vertical="center", wrap_text=True)

        # Borders
        thin = Side(style="thin", color="000000")
        self.all_border = Border(left=thin, right=thin, top=thin, bottom=thin)

    def generate(self, data: dict, output_path: str = None) -> io.BytesIO:
        wb = openpyxl.Workbook()
        ws = wb.active

        header = data.get("header", {})
        ws.title = header.get("sheet_title", "Working Sheet")

        # Column widths
        widths = {
            "A": 7,    # Sl.No
            "B": 48,   # Description
            "C": 6,    # Nos 1
            "D": 4,    # x
            "E": 6,    # Nos 2
            "F": 3,
            "G": 3,
            "H": 10,   # Length
            "I": 10,   # Breadth
            "J": 16,   # Depth / Height
            "K": 16,   # Contents / Quantity
            "P": 16    # Outer formula helper column
        }
        for col, w in widths.items():
            ws.column_dimensions[col].width = w

        # Row 1: Corporation
        ws.cell(1, 1, header.get("corporation", "ERODE CITY MUNICIPAL CORPORATION"))
        ws.cell(1, 1).font = self.font_header_corp
        ws.cell(1, 1).alignment = self.align_center
        ws.merge_cells("A1:K1")

        # Row 2: Zone
        ws.cell(2, 1, header.get("zone", "ZONE-III"))
        ws.cell(2, 1).font = self.font_header_sub
        ws.cell(2, 1).alignment = self.align_center
        ws.merge_cells("A2:K2")

        # Row 3: Name of Work
        ws.cell(3, 1, f"Name of work- {header.get('work_name', '')}")
        ws.cell(3, 1).font = self.font_header_sub
        ws.cell(3, 1).alignment = self.align_center
        ws.merge_cells("A3:K3")

        # Row 4 & 5: Table Column Headers
        ws.cell(4, 1, "sl.no").font = self.font_table_head
        ws.cell(4, 1).alignment = self.align_center
        ws.merge_cells("A4:A5")

        ws.cell(4, 2, "Description of work").font = self.font_table_head
        ws.cell(4, 2).alignment = self.align_center
        ws.merge_cells("B4:B5")

        ws.cell(4, 3, "Nos").font = self.font_table_head
        ws.cell(4, 3).alignment = self.align_center
        ws.merge_cells("C4:E5")

        ws.cell(4, 8, "Measurement").font = self.font_table_head
        ws.cell(4, 8).alignment = self.align_center
        ws.merge_cells("H4:J4")

        ws.cell(5, 8, "Length").font = self.font_table_head
        ws.cell(5, 8).alignment = self.align_center

        ws.cell(5, 9, "Breath").font = self.font_table_head
        ws.cell(5, 9).alignment = self.align_center

        ws.cell(5, 10, "Depth").font = self.font_table_head
        ws.cell(5, 10).alignment = self.align_center

        ws.cell(4, 11, "Contents").font = self.font_table_head
        ws.cell(4, 11).alignment = self.align_center
        ws.merge_cells("K4:K5")

        # Optional user-defined columns are kept outside the official A:P
        # working area so the standard M-Book calculation layout remains intact.
        custom_columns = list(data.get("custom_columns") or [])
        existing_names = {str(c.get("name", "")).strip().lower() for c in custom_columns}
        for idx, fmt_name in enumerate(data.get("output_format") or []):
            clean_name = str(fmt_name).strip()
            if clean_name and clean_name.lower() not in existing_names:
                custom_columns.append({"id": f"format_{idx}_{clean_name.lower()}", "name": clean_name, "type": "text"})
                existing_names.add(clean_name.lower())
        custom_start_col = 17
        for offset, column in enumerate(custom_columns):
            col = custom_start_col + offset
            ws.cell(4, col, column.get("name", "Custom"))
            ws.cell(4, col).font = self.font_table_head
            ws.cell(4, col).alignment = self.align_center
            ws.merge_cells(start_row=4, start_column=col, end_row=5, end_column=col)
            ws.column_dimensions[get_column_letter(col)].width = 16

        curr_r = 6
        item_total_rows = []
        source_rows = []

        # Process each Item
        for item in data.get("items", []):
            sl = item.get("sl_no", "")
            spec = item.get("specification") or item.get("title", "")

            # Item Header
            ws.cell(curr_r, 1, sl).font = self.font_item_spec
            ws.cell(curr_r, 1).alignment = self.align_center

            spec_cell = ws.cell(curr_r, 2, spec)
            spec_cell.data_type = "s"
            spec_cell.font = self.font_item_spec
            spec_cell.alignment = self.align_wrap_left
            ws.merge_cells(start_row=curr_r, start_column=2, end_row=curr_r, end_column=11)
            # Long specifications remain readable without manual row resizing.
            estimated_lines = max(1, math.ceil(len(str(spec)) / 115))
            ws.row_dimensions[curr_r].height = min(210, max(30, 15 * estimated_lines + 12))
            curr_r += 1

            item_start_row = curr_r

            for page in item.get("pages", []):
                page_name = page.get("page_name")
                if page_name:
                    p_cell = ws.cell(curr_r, 2, page_name)
                    p_cell.font = self.font_page
                    p_cell.alignment = self.align_left
                    curr_r += 1

                for row in page.get("measurements", []):
                    if row.get("source_file") or row.get("source_page"):
                        source_rows.append((sl, page_name or "", curr_r, row.get("description", ""), row.get("source_file", ""), row.get("source_page", ""), row.get("confidence", "")))
                    # Description
                    d_cell = ws.cell(curr_r, 2, row.get("description", ""))
                    d_cell.data_type = "s"
                    d_cell.font = self.font_row
                    d_cell.alignment = self.align_left

                    # Numbers
                    n1 = row.get("nos_1")
                    if n1 is not None:
                        c_n1 = ws.cell(curr_r, 3, n1)
                        c_n1.font = self.font_row
                        c_n1.alignment = self.align_center

                    op = row.get("operator")
                    if op is not None:
                        c_op = ws.cell(curr_r, 4, op)
                        c_op.font = self.font_row
                        c_op.alignment = self.align_center

                    n2 = row.get("nos_2")
                    if n2 is not None:
                        c_n2 = ws.cell(curr_r, 5, n2)
                        c_n2.font = self.font_row
                        c_n2.alignment = self.align_center

                    # Length & Breadth
                    l_val = row.get("length")
                    if l_val is not None:
                        c_l = ws.cell(curr_r, 8, l_val)
                        c_l.font = self.font_row
                        c_l.alignment = self.align_right

                    b_val = row.get("breadth")
                    if b_val is not None:
                        c_b = ws.cell(curr_r, 9, b_val)
                        c_b.font = self.font_row
                        c_b.alignment = self.align_right

                    # Depth handling (supporting formula strings like (3.65+5.50)/2)
                    is_avg = False
                    d_text = row.get("depth_text")
                    d_calc = row.get("depth_calc")
                    d_num = row.get("depth")

                    if d_text is not None and d_calc is not None:
                        is_avg = True
                        c_d = ws.cell(curr_r, 10, d_text)
                        c_d.font = self.font_row
                        c_d.alignment = self.align_right
                        
                        # Outer calculation column P
                        c_p = ws.cell(curr_r, 16, d_calc)
                        c_p.font = self.font_row
                        c_p.alignment = self.align_right
                    elif d_num is not None:
                        c_d = ws.cell(curr_r, 10, d_num)
                        c_d.font = self.font_row
                        c_d.alignment = self.align_right

                    # Contents (Quantity) Formula
                    direct_qty = row.get("direct_qty")
                    c_qty = ws.cell(curr_r, 11)
                    c_qty.font = self.font_row
                    c_qty.alignment = self.align_right

                    if direct_qty is not None:
                        c_qty.value = direct_qty
                    elif row.get("formula_type") in ("steel", "steel_weight") and row.get("diameter_mm"):
                        diam = float(row["diameter_mm"])
                        c_qty.value = f"=ROUND(C{curr_r}*E{curr_r}*H{curr_r}*(({diam}^2)/162.2), 4)"
                    elif is_avg:
                        if b_val is not None:
                            c_qty.value = f"=ROUND(C{curr_r}*E{curr_r}*H{curr_r}*I{curr_r}*P{curr_r}, 2)"
                        else:
                            c_qty.value = f"=ROUND(C{curr_r}*E{curr_r}*H{curr_r}*P{curr_r}, 2)"
                    else:
                        c_qty.value = f"=ROUND((PRODUCT(C{curr_r}:J{curr_r})),2)"

                    for offset, column in enumerate(custom_columns):
                        value = row.get("custom", {}).get(column.get("id"))
                        if value not in (None, ""):
                            custom_cell = ws.cell(curr_r, custom_start_col + offset, value)
                            custom_cell.font = self.font_row
                            custom_cell.alignment = self.align_left

                    curr_r += 1

            item_end_row = curr_r - 1

            # Total Row
            total_lbl = ws.cell(curr_r, 10, "Total")
            total_lbl.font = self.font_total
            total_lbl.alignment = self.align_right

            total_val = ws.cell(curr_r, 11, f"=SUM(K{item_start_row}:K{item_end_row})")
            total_val.font = self.font_total
            total_val.alignment = self.align_right
            total_val.number_format = "0.00"
            item_total_rows.append(curr_r)

            rate = item.get("rate")
            if rate not in (None, ""):
                rate_cell = ws.cell(curr_r, 12, float(rate))
                rate_cell.font = self.font_total
                rate_cell.alignment = self.align_right
                rate_cell.number_format = "0.00"

            # Spacer rows before next item
            curr_r += 2

        # Apply All Borders across the official working range, including
        # optional Rate (L) and outer formula helper (P) columns.
        max_row = curr_r - 2
        for r in range(1, max_row + 1):
            for c in range(1, 17 + len(custom_columns)):
                ws.cell(r, c).border = self.all_border

        ws.freeze_panes = "A6"
        ws.sheet_view.showGridLines = False
        ws.page_setup.orientation = "landscape"
        ws.page_setup.fitToWidth = 1
        ws.page_setup.fitToHeight = 0
        ws.sheet_properties.pageSetUpPr.fitToPage = True
        ws.print_title_rows = "1:5"

        # Calculation settings
        wb.calculation.fullCalcOnLoad = True
        wb.calculation.forceFullCalc = True

        if data.get("export_layout") == "hospital_abstract":
            self._add_hospital_abstract(wb, header, data.get("items", []), item_total_rows, data.get("abstract_adjustments", {}))
        if source_rows:
            source_sheet=wb.create_sheet("Sources")
            for col,title in enumerate(("Item", "M-Book Page", "Working Row", "Description", "Source File", "Source Page", "AI Confidence"),1):
                source_sheet.cell(1,col,title).font=self.font_table_head
            for row_no,record in enumerate(source_rows,2):
                for col,value in enumerate(record,1):
                    cell=source_sheet.cell(row_no,col,value)
                    if col in (2,4,5) and isinstance(value,str):
                        cell.data_type="s"
                source_sheet.cell(row_no,3).hyperlink=f"#'{ws.title.replace(chr(39), chr(39)*2)}'!B{record[2]}"
                source_sheet.cell(row_no,7).number_format="0%"
            for col,width in {"A":10,"B":18,"C":16,"D":45,"E":35,"F":16,"G":16}.items():
                source_sheet.column_dimensions[col].width=width
            for row in source_sheet:
                for cell in row:
                    cell.border=self.all_border
            source_sheet.freeze_panes="A2"

        if output_path:
            wb.save(output_path)
            return output_path
        else:
            stream = io.BytesIO()
            wb.save(stream)
            stream.seek(0)
            return stream

    def _add_hospital_abstract(self, wb, header, items, total_rows, adjustments):
        """Apply the Hospital Detail -> Abstract quantity, rate and amount relationships."""
        detail = wb.active
        ws = wb.create_sheet("Abstract")
        sheet_ref = "'" + detail.title.replace("'", "''") + "'"
        ws["A1"] = header.get("corporation", "")
        ws["A3"] = f"={sheet_ref}!A3"
        ws["D4"] = "ABSTRACT"
        for col, width in {"A":9,"B":15,"C":12,"D":68,"E":14,"F":12,"G":18}.items():
            ws.column_dimensions[col].width = width
        for col, title in enumerate(("SL No", "Qty", "Unit", "Description of Work", "Rate", "Per", "Amount"), 1):
            cell=ws.cell(6,col,title)
            cell.font=self.font_table_head
            cell.alignment=self.align_center
        for index, (item, total_row) in enumerate(zip(items, total_rows), start=7):
            ws.cell(index,1,item.get("sl_no", index-6))
            ws.cell(index,2,f"={sheet_ref}!K{total_row}").number_format="0.00"
            ws.cell(index,3,item.get("unit", ""))
            ws.cell(index,4,item.get("specification") or item.get("title", ""))
            ws.cell(index,4).alignment=self.align_wrap_left
            rate=item.get("rate")
            if rate not in (None, ""):
                ws.cell(index,5,float(rate))
            ws.cell(index,6,item.get("unit", ""))
            ws.cell(index,7,f"=ROUND(E{index}*B{index},0)").number_format="0"
            ws.row_dimensions[index].height=min(120,max(30,15*math.ceil(len(str(ws.cell(index,4).value))/85)+12))
        subtotal=7+len(total_rows)
        ws.cell(subtotal,4,"Subtotal")
        ws.cell(subtotal,7,f"=SUM(G7:G{subtotal-1})")
        percent=subtotal+1
        ws.cell(percent,4,"Percentage adjustment (%)")
        ws.cell(percent,5,float(adjustments.get("percentage") or 0))
        ws.cell(percent,7,f"=ROUND(G{subtotal}*E{percent}/100,0)")
        allowance=percent+1
        ws.cell(allowance,4,"Other allowance")
        ws.cell(allowance,7,float(adjustments.get("allowance") or 0))
        grand=allowance+1
        ws.cell(grand,4,"Total Amount")
        ws.cell(grand,7,f"=SUM(G{subtotal},G{percent},G{allowance})")
        for row in ws.iter_rows(min_row=1,max_row=grand,min_col=1,max_col=7):
            for cell in row:
                cell.border=self.all_border
                if cell.font == Font(): cell.font=self.font_row
        ws.freeze_panes="A7"
        ws.sheet_view.showGridLines=False
        ws.page_setup.orientation="landscape"
        ws.page_setup.fitToWidth=1
        ws.sheet_properties.pageSetUpPr.fitToPage=True


if __name__ == "__main__":
    import json
    with open("mbook_api/sample_project.json", "r", encoding="utf-8") as f:
        data = json.load(f)

    engine = MBookExcelEngine()
    test_out = "mbook_api/output_test_generated.xlsx"
    engine.generate(data, output_path=test_out)
    print(f"Generated test Excel file successfully: {test_out}")

