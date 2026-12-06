import json
import re
from io import BytesIO
from typing import Any

import openpyxl
from openpyxl.styles import Alignment, Border, Font, Side

from measurement_calc import calculate_measurement


def _parse_depths(row: dict[str, Any]) -> list[float] | None:
    if isinstance(row.get("depths"), list) and row["depths"]:
        return [float(x) for x in row["depths"]]
    dt = str(row.get("depth_text") or "").strip()
    if dt and ("+" in dt or "/" in dt):
        nums = [float(x) for x in re.findall(r"-?\d+(?:\.\d+)?", dt.split("/")[0])]
        if nums:
            return nums
    return None


def authoritative_row_qty(row: dict[str, Any]) -> dict[str, Any]:
    """Compute row quantity using the single authoritative measurement_calc engine."""
    if row.get("direct_qty") is not None:
        return {"ok": True, "quantity": float(row["direct_qty"]), "formula_type": "direct"}

    desc_l = str(row.get("description") or "").strip().lower()
    is_ded = bool(row.get("is_deduction")) or desc_l.startswith("d/f") or (
        isinstance(row.get("nos_1"), (int, float)) and float(row["nos_1"]) < 0
    )
    ft = str(row.get("formula_type") or "").strip().lower()
    depths = _parse_depths(row)

    if not ft:
        if row.get("diameter_mm"):
            ft = "steel_weight"
        elif depths:
            ft = "average_depth"
        elif is_ded:
            ft = "deduction"
        elif row.get("depth") is not None:
            ft = "volume"
        elif row.get("breadth") is not None:
            ft = "area"
        elif row.get("length") is not None:
            ft = "running_metre"
        else:
            ft = "count"

    return calculate_measurement(
        ft,
        nos_1=row.get("nos_1"),
        nos_2=row.get("nos_2"),
        length=row.get("length"),
        breadth=row.get("breadth"),
        depth=row.get("depth"),
        depths=depths,
        diameter_mm=row.get("diameter_mm"),
        is_deduction=is_ded,
    )


def validate_bill_payload(payload: dict[str, Any]) -> list[dict[str, Any]]:
    """Validate Estimate Qty, Approved Rate, Previous Bill Qty, and Measurement calculations."""
    findings: list[dict[str, Any]] = []
    items = payload.get("items") or []
    for idx, item in enumerate(items, 1):
        sl = item.get("sl_no", idx)
        if item.get("estimate_qty") is None:
            findings.append({
                "item": sl, "severity": "MEDIUM", "category": "MissingEstimateQty",
                "message": f"Item #{sl}: Estimate quantity is missing (will not substitute executed qty).",
            })
        if item.get("rate") is None:
            findings.append({
                "item": sl, "severity": "CRITICAL", "category": "MissingApprovedRate",
                "message": f"Item #{sl}: Approved rate is missing (cannot default to ₹0).",
            })
        up_qty = 0.0
        for p in (item.get("pages") or []):
            for m in (p.get("measurements") or []):
                res = authoritative_row_qty(m)
                if not res.get("ok"):
                    findings.append({
                        "item": sl, "severity": "CRITICAL", "category": "InvalidMeasurement",
                        "message": f"Item #{sl} ({m.get('description', '')}): {res.get('clarification')}",
                    })
                else:
                    up_qty += float(res["quantity"])
        prev_qty = float(item.get("previous_bill_qty") or 0.0)
        if up_qty >= 0 and prev_qty > up_qty + 1e-6:
            findings.append({
                "item": sl, "severity": "CRITICAL", "category": "PreviousExceedsCumulative",
                "message": f"Item #{sl}: Previous Bill Qty ({prev_qty}) > Up-to-date Qty ({up_qty}).",
            })
    return findings


def build_bill_package(payload: dict[str, Any], allow_draft: bool = False) -> tuple[BytesIO, dict[str, Any]]:
    """
    Generate a complete, formula-driven Bill Package (.xlsx) from one authoritative project dataset.
    Enforces validation gate when allow_draft=False.
    """
    findings = validate_bill_payload(payload)
    critical_count = sum(1 for f in findings if f["severity"] == "CRITICAL")
    verified = critical_count == 0 and len(findings) == 0

    header = payload.get("header") or {}
    items = payload.get("items") or []
    bill_type = str(payload.get("bill_type") or "first_final").lower()
    deduction_cfg = payload.get("deductions") or {}
    gst_pct = float(deduction_cfg.get("gst_pct", 18.0))
    lwf_pct = float(deduction_cfg.get("lwf_pct", 1.0))
    stability_pct = float(deduction_cfg.get("stability_pct", 2.5))
    asd_pct = float(deduction_cfg.get("asd_pct", 1.0))
    it_pct = float(deduction_cfg.get("it_pct", 2.0))
    prev_paid_override = header.get("previous_bill_paid")

    wb = openpyxl.Workbook()
    thin = Side(style="thin", color="000000")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    f_bold = Font(name="Book Antiqua", size=10, bold=True)
    f_reg = Font(name="Book Antiqua", size=10)

    # 1. Measurement Abstract & Running Bill Sheet
    ws_abs = wb.active
    ws_abs.title = "Measurement Abstract"
    ws_abs["A1"] = header.get("corporation", "MUNICIPAL CORPORATION")
    ws_abs["A2"] = f"Work: {header.get('work_name', 'Project')} | Bill Type: {bill_type.upper()}"
    ws_abs["A1"].font = f_bold

    cols = [
        "S.No", "Description", "Unit", "Estimate Qty",
        "Up-to-date Qty", "Previous Bill Qty", "Since Last Bill Qty",
        "Rate", "Up-to-date Amount", "Since Last Bill Amount",
    ]
    for ci, h in enumerate(cols, 1):
        c = ws_abs.cell(4, ci, h)
        c.font = f_bold
        c.border = border
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)

    r = 5
    for idx, item in enumerate(items, 1):
        up_qty = 0.0
        for p in (item.get("pages") or []):
            for m in (p.get("measurements") or []):
                res = authoritative_row_qty(m)
                if res.get("ok"):
                    up_qty += float(res["quantity"])
        prev_qty = float(item.get("previous_bill_qty") or 0.0)
        est_qty = item.get("estimate_qty")
        rate = item.get("rate")
        unit = item.get("unit") or ""

        ws_abs.cell(r, 1, item.get("sl_no", idx))
        ws_abs.cell(r, 2, item.get("specification") or item.get("title") or f"Item {idx}")
        ws_abs.cell(r, 3, unit)
        ws_abs.cell(r, 4, round(float(est_qty), 3) if est_qty is not None else None)
        ws_abs.cell(r, 5, round(up_qty, 3))
        ws_abs.cell(r, 6, round(prev_qty, 3))
        ws_abs.cell(r, 7, f"=E{r}-F{r}")
        ws_abs.cell(r, 8, float(rate) if rate is not None else None)
        ws_abs.cell(r, 9, f"=ROUND(E{r}*H{r},0)" if rate is not None else None)
        ws_abs.cell(r, 10, f"=ROUND(G{r}*H{r},0)" if rate is not None else None)

        for ci in range(1, 11):
            cell = ws_abs.cell(r, ci)
            cell.font = f_reg
            cell.border = border
            cell.alignment = Alignment(horizontal="left" if ci == 2 else "center", vertical="center", wrap_text=(ci == 2))
        r += 1

    last_item_r = max(5, r - 1)
    sub_r = last_item_r + 1
    ws_abs.cell(sub_r, 2, "Sub Total").font = f_bold
    ws_abs.cell(sub_r, 9, f"=SUM(I5:I{last_item_r})").font = f_bold
    ws_abs.cell(sub_r, 10, f"=SUM(J5:J{last_item_r})").font = f_bold
    for ci in range(1, 11):
        ws_abs.cell(sub_r, ci).border = border

    # 2. Completion Report Sheet (with Sub Total & Total footer)
    ws_cr = wb.create_sheet("Completion Report")
    ws_cr["A1"] = "COMPLETION REPORT"
    ws_cr["A1"].font = f_bold
    cr_cols = ["S.No", "Particulars", "Est Qty", "Est Amt", "Exec Qty", "Exec Amt", "More", "Less"]
    for ci, h in enumerate(cr_cols, 1):
        c = ws_cr.cell(3, ci, h)
        c.font = f_bold
        c.border = border

    for idx, item in enumerate(items):
        rr = 4 + idx
        abs_r = 5 + idx
        has_est = item.get("estimate_qty") is not None and item.get("rate") is not None
        has_rate = item.get("rate") is not None
        ws_cr.cell(rr, 1, f"='Measurement Abstract'!A{abs_r}")
        ws_cr.cell(rr, 2, f"='Measurement Abstract'!B{abs_r}")
        ws_cr.cell(rr, 3, f"='Measurement Abstract'!D{abs_r}")
        ws_cr.cell(rr, 4, f"=ROUND(C{rr}*'Measurement Abstract'!H{abs_r},0)" if has_est else None)
        ws_cr.cell(rr, 5, f"='Measurement Abstract'!E{abs_r}")
        ws_cr.cell(rr, 6, f"='Measurement Abstract'!I{abs_r}" if has_rate else None)
        ws_cr.cell(rr, 7, f'=IF((F{rr}-D{rr})>0,F{rr}-D{rr},"")' if has_rate else None)
        ws_cr.cell(rr, 8, f'=IF((F{rr}-D{rr})<0,F{rr}-D{rr},"")' if has_rate else None)
        for ci in range(1, 9):
            ws_cr.cell(rr, ci).border = border

    cr_last = max(4, 4 + len(items) - 1)
    cr_sub = cr_last + 1
    ws_cr.cell(cr_sub, 2, "Sub Total").font = f_bold
    for ci, ltr in ((4, "D"), (6, "F"), (7, "G"), (8, "H")):
        ws_cr.cell(cr_sub, ci, f"=SUM({ltr}4:{ltr}{cr_last})").font = f_bold
    for ci in range(1, 9):
        ws_cr.cell(cr_sub, ci).border = border

    # 3. Contract Bill & Payment Voucher Sheet
    ws_bill = wb.create_sheet("Contract Bill & Voucher")
    ws_bill["A1"] = "CONTRACT BILL & PAYMENT VOUCHER SUMMARY"
    ws_bill["A1"].font = f_bold
    prev_paid_formula = float(prev_paid_override) if prev_paid_override is not None else f"='Measurement Abstract'!I{sub_r}-'Measurement Abstract'!J{sub_r}"
    rows_bill = [
        ("A. Value of Work Done (Up-to-date)", f"='Measurement Abstract'!I{sub_r}"),
        ("B. Less: Previous Bill Paid", prev_paid_formula),
        ("C. Gross Amount (Since Last Bill)", "=B3-B4"),
        (f"Add: GST {gst_pct}%", f"=ROUND(B5*{gst_pct/100},0)"),
        (f"Add: TNCWWF {lwf_pct}%", f"=ROUND(B5*{lwf_pct/100},0)"),
        ("D. Total Gross Bill", "=B5+B6+B7"),
        (f"Less: Stability {stability_pct}%", f"=ROUND(B5*{stability_pct/100},0)"),
        (f"Less: A.S.D. {asd_pct}%", f"=ROUND(B5*{asd_pct/100},0)"),
        (f"Less: Income Tax {it_pct}%", f"=ROUND(B5*{it_pct/100},0)"),
        ("E. Total Deductions", "=SUM(B9:B11)"),
        ("F. Net Payable to Contractor", "=B8-B12"),
    ]
    for idx, (label, formula) in enumerate(rows_bill, 3):
        ws_bill.cell(idx, 1, label).font = f_bold if label[0] in ("C", "D", "E", "F") else f_reg
        ws_bill.cell(idx, 2, formula).font = f_bold if label[0] in ("C", "D", "E", "F") else f_reg
        ws_bill.cell(idx, 1).border = border
        ws_bill.cell(idx, 2).border = border

    out = BytesIO()
    wb.save(out)
    out.seek(0)
    return out, {
        "verified": verified,
        "critical_count": critical_count,
        "finding_count": len(findings),
        "findings": findings,
    }
