from decimal import Decimal, ROUND_DOWN, ROUND_HALF_UP, ROUND_UP
from typing import Any
import openpyxl

ERROR_TOKENS = {"#REF!", "#VALUE!", "#NAME?", "#DIV/0!", "#N/A"}


def audit_reference_workbook(xlsx_path: str) -> dict[str, Any]:
    """Audit a reference workbook, including layouts outside the bill template."""
    report = audit_workbook(xlsx_path)
    if report.get("items_checked", 0) or not any(
        f.get("category") == "InsufficientCoverage" for f in report.get("findings", [])
    ):
        return report
    findings = [f for f in report["findings"] if f.get("category") != "InsufficientCoverage"]
    formulas = openpyxl.load_workbook(xlsx_path, data_only=False)
    values = openpyxl.load_workbook(xlsx_path, data_only=True)
    try:
        for sheet in formulas:
            for row in sheet.iter_rows():
                for cell in row:
                    if cell.data_type == "f" and values[sheet.title][cell.coordinate].value is None:
                        findings.append({
                            "sheet": sheet.title, "cell": cell.coordinate, "severity": "HIGH",
                            "category": "MissingFormulaResult", "message": "Formula has no cached result",
                        })
    finally:
        formulas.close()
        values.close()
    report.update({
        "status": "PASS" if not any(f.get("severity") in ("HIGH", "CRITICAL") for f in findings) else "INVALID",
        "audit_scope": "reference_formula_and_structure",
        "finding_count": len(findings), "findings": findings[:100],
    })
    return report


def _num(val: Any) -> float | None:
    return float(val) if isinstance(val, (int, float)) and not isinstance(val, bool) else None


def excel_round(val: float, rounding_mode: str = "rounddown", digits: int = 0) -> float:
    """Excel-compatible rounding for positive, negative, and half values."""
    d = Decimal(str(val))
    q = Decimal("1") if digits == 0 else Decimal(f"1e-{digits}")
    mode = str(rounding_mode or "rounddown").lower()
    if mode == "roundup":
        return float(d.quantize(q, rounding=ROUND_UP))
    if mode == "round":
        return float(d.quantize(q, rounding=ROUND_HALF_UP))
    return float(d.quantize(q, rounding=ROUND_DOWN))


def _audit_footer_and_totals(
    sname: str,
    rows: list[tuple[int, str, float | None, float | None]],
    calc_sum: float,
    has_items: bool,
    has_subtotal: bool,
    findings: list[dict[str, Any]],
    amt_col_letter: str,
    is_sheet2: bool,
) -> tuple[float | None, float | None]:
    """Validate mandatory Sub Total, Restricted, GST 18%, and Grand Total on Sheet2 or Sheet3."""
    if has_items and not has_subtotal:
        findings.append({
            "sheet": sname, "cell": "B9", "severity": "CRITICAL",
            "category": "MissingSubtotal", "actual": None,
            "expected": "Sub Total row", "message": f"{sname} missing mandatory Sub Total row",
        })
        return None, None

    sub_val: float | None = None
    rest_val: float | None = None
    has_total = False
    tot_exec: float | None = None
    est_extra = 0.0
    exec_extra = 0.0

    for r, desc, f_v, j_v in rows:
        if desc == "sub total":
            sub_val = j_v
            if j_v is None:
                findings.append({
                    "sheet": sname, "cell": f"{amt_col_letter}{r}", "severity": "CRITICAL",
                    "category": "MissingSubtotalAmount", "actual": None,
                    "expected": round(calc_sum, 2), "message": f"{sname} Sub Total amount is blank",
                })
            elif abs(j_v - calc_sum) > 1.0:
                findings.append({
                    "sheet": sname, "cell": f"{amt_col_letter}{r}", "severity": "CRITICAL",
                    "category": "SubtotalMismatch", "actual": j_v,
                    "expected": round(calc_sum, 2), "message": f"{sname} Sub Total {j_v} != sum ({calc_sum:.2f})",
                })
        elif "restricted" in desc:
            rest_val = j_v
            if j_v is not None and sub_val is not None and j_v > sub_val + 1.0:
                findings.append({
                    "sheet": sname, "cell": f"{amt_col_letter}{r}", "severity": "CRITICAL",
                    "category": "InvalidRestriction", "actual": j_v,
                    "expected": f"<= {sub_val}", "message": f"Restricted {j_v} exceeds Sub Total {sub_val}",
                })
        elif "gst" in desc:
            if j_v is not None:
                exec_extra += j_v
                base = rest_val if rest_val is not None else (sub_val if sub_val is not None else calc_sum)
                exp_gst = round(base * 0.18, 2)
                if abs(j_v - exp_gst) > 2.0:
                    findings.append({
                        "sheet": sname, "cell": f"{amt_col_letter}{r}", "severity": "CRITICAL",
                        "category": "GSTMismatch", "actual": j_v,
                        "expected": exp_gst, "message": f"{sname} GST 18% {j_v} != 18% of {base} ({exp_gst})",
                    })
            if is_sheet2 and f_v is not None:
                est_extra += f_v
        elif desc == "total":
            has_total = True
            tot_exec = j_v
            if j_v is None:
                findings.append({
                    "sheet": sname, "cell": f"{amt_col_letter}{r}", "severity": "CRITICAL",
                    "category": "MissingGrandTotal", "actual": None,
                    "expected": "Rounded Grand Total", "message": f"{sname} Total amount is blank",
                })
            else:
                base_exec = rest_val if rest_val is not None else (sub_val if sub_val is not None else calc_sum)
                exp_tot = excel_round(base_exec + exec_extra, "round")
                if abs(j_v - exp_tot) > 1.0:
                    findings.append({
                        "sheet": sname, "cell": f"{amt_col_letter}{r}", "severity": "CRITICAL",
                        "category": "GrandTotalMismatch", "actual": j_v,
                        "expected": exp_tot, "message": f"{sname} Grand Total {j_v} != {exp_tot}",
                    })
        else:
            if is_sheet2 and f_v is not None:
                est_extra += f_v
            if j_v is not None:
                exec_extra += j_v

    if has_subtotal and not has_total:
        findings.append({
            "sheet": sname, "cell": amt_col_letter, "severity": "CRITICAL",
            "category": "MissingGrandTotal", "actual": None,
            "expected": "Total row", "message": f"{sname} has Sub Total but is missing mandatory Total row",
        })

    return sub_val, tot_exec


def audit_workbook(xlsx_path: str, rounding_mode: str = "rounddown") -> dict[str, Any]:
    """Run an independent cell-level formula, arithmetic, rounding, cross-sheet, and voucher audit."""
    wb_f = openpyxl.load_workbook(xlsx_path, data_only=False)
    wb_v = openpyxl.load_workbook(xlsx_path, data_only=True)

    findings: list[dict[str, Any]] = []
    formula_count = 0
    missing_cache_count = 0
    items_checked = 0

    for sname in wb_f.sheetnames:
        ws_f = wb_f[sname]
        ws_v = wb_v[sname]
        for row in ws_f.iter_rows():
            for cell in row:
                val_f = cell.value
                val_v = ws_v.cell(cell.row, cell.column).value
                if isinstance(val_f, str) and val_f.startswith("="):
                    formula_count += 1
                    if "[" in val_f:
                        findings.append({
                            "sheet": sname, "cell": cell.coordinate, "severity": "HIGH",
                            "category": "ExternalLink", "actual": val_f,
                            "expected": "Direct value or internal reference",
                            "message": "External workbook link detected",
                        })
                    if val_v is None and '""' not in val_f:
                        missing_cache_count += 1
                if isinstance(val_v, str) and val_v in ERROR_TOKENS:
                    findings.append({
                        "sheet": sname, "cell": cell.coordinate, "severity": "CRITICAL",
                        "category": "FormulaError", "actual": val_v,
                        "expected": "Valid numeric/text result",
                        "message": f"Excel formula error {val_v}",
                    })

    s2_exec_sub: float | None = None
    s3_exec_sub: float | None = None
    s2_grand_tot: float | None = None
    s3_grand_tot: float | None = None

    # 1. Sheet2 audit
    if "Sheet2" in wb_f.sheetnames:
        ws2_f, ws2_v = wb_f["Sheet2"], wb_v["Sheet2"]
        est_calc_sum, exec_calc_sum = 0.0, 0.0
        s2_has_items, s2_has_subtotal = False, False
        s2_footer_rows: list[tuple[int, str, float | None, float | None]] = []

        for r in range(9, ws2_f.max_row + 1):
            desc = str(ws2_f.cell(r, 2).value or "").strip().lower()
            if desc.startswith("assistant"):
                break
            if desc == "sub total":
                s2_has_subtotal = True
            if s2_has_subtotal:
                fv = _num(ws2_v.cell(r, 6).value)
                if fv is None:
                    fv = _num(ws2_f.cell(r, 6).value)
                jv = _num(ws2_v.cell(r, 10).value)
                if jv is None:
                    jv = _num(ws2_f.cell(r, 10).value)
                if desc == "sub total" and fv is not None and abs(fv - est_calc_sum) > 1.0:
                    findings.append({
                        "sheet": "Sheet2", "cell": f"F{r}", "severity": "CRITICAL",
                        "category": "SubtotalMismatch", "actual": fv,
                        "expected": round(est_calc_sum, 2), "message": "Sheet2 Estimate Sub Total mismatch",
                    })
                if desc == "sub total" and fv is None and est_calc_sum > 0:
                    findings.append({
                        "sheet": "Sheet2", "cell": f"F{r}", "severity": "CRITICAL",
                        "category": "MissingSubtotalAmount", "actual": None,
                        "expected": round(est_calc_sum, 2), "message": "Sheet2 Estimate Sub Total amount is blank",
                    })
                if desc:
                    s2_footer_rows.append((r, desc, fv, jv))
                continue

            qe, re_ = _num(ws2_v.cell(r, 3).value), _num(ws2_v.cell(r, 5).value)
            fe_f, fe_v = ws2_f.cell(r, 6).value, _num(ws2_v.cell(r, 6).value)
            actual_e = fe_v if fe_v is not None else _num(fe_f)
            if re_ is not None and actual_e is not None and qe is None:
                s2_has_items = True
                items_checked += 1
                findings.append({
                    "sheet": "Sheet2", "cell": f"C{r}", "severity": "CRITICAL",
                    "category": "MissingQuantity", "actual": None,
                    "expected": "Numeric quantity", "message": "Estimate quantity missing where Rate and Amount exist",
                })
            elif qe is not None and re_ is not None:
                s2_has_items = True
                items_checked += 1
                exp_e = qe * re_
                est_calc_sum += exp_e
                if not (isinstance(fe_f, str) and fe_f.startswith("=")):
                    findings.append({
                        "sheet": "Sheet2", "cell": f"F{r}", "severity": "MEDIUM",
                        "category": "HardcodedAmount", "actual": fe_f,
                        "expected": f"=C{r}*E{r}", "message": "Estimate amount is hardcoded",
                    })
                if actual_e is None:
                    findings.append({
                        "sheet": "Sheet2", "cell": f"F{r}", "severity": "CRITICAL",
                        "category": "MissingAmount", "actual": None,
                        "expected": round(exp_e, 2), "message": "Estimate amount is missing",
                    })
                elif abs(actual_e - exp_e) > 1.0:
                    findings.append({
                        "sheet": "Sheet2", "cell": f"F{r}", "severity": "CRITICAL",
                        "category": "ArithmeticMismatch", "actual": actual_e,
                        "expected": round(exp_e, 2), "message": f"Estimate amount {actual_e} != {exp_e:.2f}",
                    })

            qx, rx = _num(ws2_v.cell(r, 7).value), _num(ws2_v.cell(r, 9).value)
            fx_f, fx_v = ws2_f.cell(r, 10).value, _num(ws2_v.cell(r, 10).value)
            actual_x = fx_v if fx_v is not None else _num(fx_f)
            if rx is not None and actual_x is not None and qx is None:
                s2_has_items = True
                items_checked += 1
                findings.append({
                    "sheet": "Sheet2", "cell": f"G{r}", "severity": "CRITICAL",
                    "category": "MissingQuantity", "actual": None,
                    "expected": "Numeric quantity", "message": "Execution quantity missing where Rate and Amount exist",
                })
            elif qx is not None and rx is not None:
                s2_has_items = True
                items_checked += 1
                raw_x = qx * rx
                row_mode = "roundup" if (isinstance(fx_f, str) and "ROUNDUP" in fx_f.upper()) else rounding_mode
                exp_x = excel_round(raw_x, row_mode)
                if not (isinstance(fx_f, str) and fx_f.startswith("=")):
                    findings.append({
                        "sheet": "Sheet2", "cell": f"J{r}", "severity": "MEDIUM",
                        "category": "HardcodedAmount", "actual": fx_f,
                        "expected": f"={rounding_mode.upper()}(G{r}*I{r},0)", "message": "Execution amount is hardcoded",
                    })
                if actual_x is None:
                    findings.append({
                        "sheet": "Sheet2", "cell": f"J{r}", "severity": "CRITICAL",
                        "category": "MissingAmount", "actual": None,
                        "expected": exp_x, "message": "Execution amount is missing",
                    })
                else:
                    exec_calc_sum += actual_x
                    if abs(actual_x - exp_x) > 1e-6:
                        findings.append({
                            "sheet": "Sheet2", "cell": f"J{r}", "severity": "CRITICAL",
                            "category": "RoundingMismatch", "actual": actual_x,
                            "expected": exp_x, "message": f"Execution amount {actual_x} != {row_mode.upper()}({raw_x:.2f})={exp_x}",
                        })

        s2_exec_sub, s2_grand_tot = _audit_footer_and_totals(
            "Sheet2", s2_footer_rows, exec_calc_sum, s2_has_items, s2_has_subtotal, findings, "J", True
        )

    # 2. Sheet3 audit
    if "Sheet3" in wb_f.sheetnames:
        ws3_f, ws3_v = wb_f["Sheet3"], wb_v["Sheet3"]
        s3_calc_sum = 0.0
        s3_has_items, s3_has_subtotal = False, False
        s3_footer_rows: list[tuple[int, str, float | None, float | None]] = []

        for r in range(10, ws3_f.max_row + 1):
            desc = str(ws3_f.cell(r, 2).value or "").strip().lower()
            if desc.startswith("prepared by"):
                break
            if desc == "sub total":
                s3_has_subtotal = True
            if s3_has_subtotal:
                iv = _num(ws3_v.cell(r, 9).value)
                if iv is None:
                    iv = _num(ws3_f.cell(r, 9).value)
                if desc:
                    s3_footer_rows.append((r, desc, None, iv))
                if desc == "total":
                    break
                continue

            qx, rx = _num(ws3_v.cell(r, 5).value), _num(ws3_v.cell(r, 7).value)
            fi_f, fi_v = ws3_f.cell(r, 9).value, _num(ws3_v.cell(r, 9).value)
            actual_i = fi_v if fi_v is not None else _num(fi_f)
            if rx is not None and actual_i is not None and qx is None:
                s3_has_items = True
                items_checked += 1
                findings.append({
                    "sheet": "Sheet3", "cell": f"E{r}", "severity": "CRITICAL",
                    "category": "MissingQuantity", "actual": None,
                    "expected": "Numeric quantity", "message": "Sheet3 quantity missing where Rate and Amount exist",
                })
            elif qx is not None and rx is not None:
                s3_has_items = True
                items_checked += 1
                raw_x = qx * rx
                row_mode = "roundup" if (isinstance(fi_f, str) and "ROUNDUP" in fi_f.upper()) else rounding_mode
                exp_i = excel_round(raw_x, row_mode)
                if actual_i is None:
                    findings.append({
                        "sheet": "Sheet3", "cell": f"I{r}", "severity": "CRITICAL",
                        "category": "MissingAmount", "actual": None,
                        "expected": exp_i, "message": "Sheet3 amount is missing",
                    })
                else:
                    s3_calc_sum += actual_i
                    if abs(actual_i - exp_i) > 1e-6:
                        findings.append({
                            "sheet": "Sheet3", "cell": f"I{r}", "severity": "CRITICAL",
                            "category": "RoundingMismatch", "actual": actual_i,
                            "expected": exp_i, "message": f"Sheet3 amount {actual_i} != {row_mode.upper()}({raw_x:.2f})={exp_i}",
                        })

        s3_exec_sub, s3_grand_tot = _audit_footer_and_totals(
            "Sheet3", s3_footer_rows, s3_calc_sum, s3_has_items, s3_has_subtotal, findings, "I", False
        )

    # 3. Cross-sheet reconciliation
    if s2_exec_sub is not None and s3_exec_sub is not None and abs(s2_exec_sub - s3_exec_sub) > 5.0:
        findings.append({
            "sheet": "Sheet2/Sheet3", "cell": "SubTotal", "severity": "CRITICAL",
            "category": "CrossSheetMismatch", "actual": s2_exec_sub,
            "expected": s3_exec_sub, "message": f"Sheet2 Execution Sub Total ({s2_exec_sub}) != Sheet3 ({s3_exec_sub})",
        })

    # 4. Voucher check on Sheet5 (Net = Gross - Deductions AND Gross == Bill Grand Total)
    if "Sheet5" in wb_v.sheetnames:
        ws5_v, ws5_f = wb_v["Sheet5"], wb_f["Sheet5"]
        g = _num(ws5_v["E7"].value) if _num(ws5_v["E7"].value) is not None else _num(ws5_f["E7"].value)
        d = _num(ws5_v["E8"].value) if _num(ws5_v["E8"].value) is not None else _num(ws5_f["E8"].value)
        n = _num(ws5_v["E10"].value) if _num(ws5_v["E10"].value) is not None else _num(ws5_f["E10"].value)
        if g is not None and d is not None and n is not None and abs((g - d) - n) > 1.0:
            findings.append({
                "sheet": "Sheet5", "cell": "E10", "severity": "CRITICAL",
                "category": "VoucherMismatch", "actual": n,
                "expected": round(g - d, 2), "message": "Voucher Net Amount != Gross - Deductions",
            })
        bill_tot = s2_grand_tot if s2_grand_tot is not None else s3_grand_tot
        if g is not None and bill_tot is not None and abs(g - bill_tot) > 1.0:
            findings.append({
                "sheet": "Sheet5", "cell": "E7", "severity": "CRITICAL",
                "category": "VoucherGrossMismatch", "actual": g,
                "expected": bill_tot, "message": f"Voucher Gross {g} != Bill Grand Total {bill_tot}",
            })

    if items_checked == 0:
        findings.append({
            "sheet": "Workbook", "cell": "A1", "severity": "HIGH",
            "category": "InsufficientCoverage", "actual": 0,
            "expected": ">= 1 measurement/bill item",
            "message": "No Sheet2 or Sheet3 measurement items found to audit",
        })
        return {
            "status": "INVALID", "sheets": len(wb_f.sheetnames), "items_checked": 0,
            "formula_count": formula_count, "missing_cached_results": missing_cache_count,
            "finding_count": len(findings), "findings": findings[:100],
        }

    critical = sum(1 for f in findings if f["severity"] == "CRITICAL")
    high = sum(1 for f in findings if f["severity"] == "HIGH")
    if critical > 0:
        status = "FAIL"
    elif high > 0 or missing_cache_count > 0 or len(findings) > 0:
        status = "WARN"
    else:
        status = "PASS"

    return {
        "status": status, "sheets": len(wb_f.sheetnames), "items_checked": items_checked,
        "formula_count": formula_count, "missing_cached_results": missing_cache_count,
        "finding_count": len(findings), "findings": findings[:100],
    }
