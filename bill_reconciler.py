import json
import math
import os
import re
import shutil
import subprocess
import sys
import tempfile
import threading
from difflib import SequenceMatcher
from pathlib import Path
from typing import Any

import openpyxl
from openpyxl.styles import Alignment, Border, Font, Side


def _run_powershell(script: str) -> tuple[int, str, str]:
    try:
        proc = subprocess.run(
            ["powershell", "-NoProfile", "-Command", script],
            capture_output=True,
            text=True,
            timeout=60,
        )
        return proc.returncode, proc.stdout, proc.stderr
    except subprocess.TimeoutExpired:
        return -1, "", "PowerShell Excel COM timed out"


def find_libreoffice() -> str | None:
    """Locate LibreOffice / soffice binary for cross-platform .xls conversion and recalculation."""
    for name in ("soffice", "libreoffice"):
        found = shutil.which(name)
        if found:
            return found
    return None


def get_excel_engine_status() -> dict[str, Any]:
    """Report active Excel conversion/recalculation engine availability and functional readiness."""
    is_win = sys.platform == "win32"
    lo_bin = find_libreoffice()
    lo_functional = False
    if lo_bin:
        try:
            proc = subprocess.run([lo_bin, "--version"], capture_output=True, text=True, timeout=5)
            lo_functional = proc.returncode == 0
        except Exception:
            lo_functional = False
    active = "excel_com" if is_win else ("libreoffice" if lo_bin else "openpyxl_only")
    return {
        "platform": sys.platform,
        "excel_com_available": is_win,
        "libreoffice_available": bool(lo_bin),
        "libreoffice_functional": lo_functional,
        "engine_functional": is_win or lo_functional,
        "active_engine": active,
    }


_LO_MAX_CONCURRENCY = max(1, int(os.getenv("MBOOK_MAX_LO_CONCURRENCY", "2")))
_LO_SEMAPHORE = threading.BoundedSemaphore(_LO_MAX_CONCURRENCY)


def _convert_via_libreoffice(src_path: str, dst_path: str, timeout_sec: int = 90) -> None:
    lo_bin = find_libreoffice()
    if not lo_bin:
        raise RuntimeError("LibreOffice (soffice) is not installed on this server.")
    src = Path(src_path).resolve()
    dst = Path(dst_path).resolve()
    acquired = _LO_SEMAPHORE.acquire(timeout=timeout_sec)
    if not acquired:
        raise RuntimeError("Excel conversion queue is busy; please retry shortly.")
    try:
        with tempfile.TemporaryDirectory() as out_dir, tempfile.TemporaryDirectory() as profile_dir:
            profile_uri = Path(profile_dir).resolve().as_uri()
            proc = subprocess.Popen(
                [
                    lo_bin,
                    "--headless",
                    "--norestore",
                    "--nolockcheck",
                    "--nodefault",
                    "--nofirststartwizard",
                    f"-env:UserInstallation={profile_uri}",
                    "--convert-to",
                    "xlsx",
                    "--outdir",
                    out_dir,
                    str(src),
                ],
                stdout=subprocess.PIPE,
                stderr=subprocess.PIPE,
                text=True,
                env={**os.environ, "HOME": out_dir, "SAL_DISABLE_OPENCL": "1"},
            )
            try:
                stdout, stderr = proc.communicate(timeout=timeout_sec)
            except subprocess.TimeoutExpired:
                proc.kill()
                proc.communicate()
                raise RuntimeError(f"LibreOffice conversion timed out after {timeout_sec}s and process was terminated.")
            produced = Path(out_dir) / f"{src.stem}.xlsx"
            if proc.returncode != 0 or not produced.exists():
                raise RuntimeError(f"LibreOffice conversion failed: {(stderr or stdout or '').strip()}")
            shutil.copyfile(produced, dst)
    finally:
        _LO_SEMAPHORE.release()


def convert_xls_to_xlsx(src_path: str, dst_path: str) -> None:
    """Convert .xls to .xlsx via Excel COM on Windows or LibreOffice on Linux."""
    if sys.platform != "win32":
        _convert_via_libreoffice(src_path, dst_path)
        return

    s = str(Path(src_path).resolve()).replace("'", "''")
    d = str(Path(dst_path).resolve()).replace("'", "''")
    ps = (
        f"$e = New-Object -ComObject Excel.Application; $e.Visible = $false; $e.DisplayAlerts = $false; "
        f"$wb = $e.Workbooks.Open('{s}', 0, $true); "
        f"$wb.SaveAs('{d}', 51); $wb.Close($false); $e.Quit()"
    )
    code, _, err = _run_powershell(ps)
    if code != 0:
        if find_libreoffice():
            _convert_via_libreoffice(src_path, dst_path)
            return
        raise RuntimeError(f"Excel .xls conversion failed: {err.strip()}")


def recalculate_xlsx_com(xlsx_path: str) -> bool:
    """Recalculate and save workbook via Excel COM (Windows) or LibreOffice (Linux)."""
    p = Path(xlsx_path).resolve()
    if sys.platform != "win32":
        if not find_libreoffice():
            return False
        p_tmp = p.with_name(p.stem + "_lo_calc" + p.suffix)
        try:
            _convert_via_libreoffice(str(p), str(p_tmp))
            if p_tmp.exists():
                os.replace(p_tmp, p)
                return True
        except Exception as exc:
            print("recalculate_xlsx (LibreOffice) failed:", exc)
        return False

    p_tmp = p.with_name(p.stem + "_calc" + p.suffix)
    if p_tmp.exists():
        p_tmp.unlink()
    p_str = str(p).replace("'", "''")
    p_tmp_str = str(p_tmp).replace("'", "''")
    ps = (
        f"Start-Sleep -Milliseconds 300; "
        f"$e = New-Object -ComObject Excel.Application; $e.Visible = $false; $e.DisplayAlerts = $false; "
        f"$wb = $null; "
        f"try {{ $wb = $e.Workbooks.Open('{p_str}') }} catch {{ "
        f"$wb = $e.Workbooks.Open('{p_str}', 0, $false, 5, '', '', $true, 2, '', $false, $false, 0, $false, 1, 1) }}; "
        f"$e.CalculateFullRebuild(); $wb.SaveAs('{p_tmp_str}', 51); $wb.Close($false); $e.Quit()"
    )
    code, _, err = _run_powershell(ps)
    if code == 0 and p_tmp.exists():
        os.replace(p_tmp, p)
        return True
    print("recalculate_xlsx_com failed:", code, err)
    return False


def _extract_sd_external_values_openpyxl(xlsx_path: str) -> dict[tuple[int, int], Any]:
    """Cross-platform fallback: read cached evaluated values of external-link cells in SD sheet."""
    wb_f = openpyxl.load_workbook(xlsx_path, data_only=False, read_only=True)
    wb_v = openpyxl.load_workbook(xlsx_path, data_only=True, read_only=True)
    result: dict[tuple[int, int], Any] = {}
    try:
        if "SD" not in wb_f.sheetnames:
            return result
        ws_f = wb_f["SD"]
        ws_v = wb_v["SD"]
        for r_idx, row in enumerate(ws_f.iter_rows(values_only=True), start=1):
            for c_idx, val in enumerate(row, start=1):
                if isinstance(val, str) and val.startswith("=") and "[" in val:
                    cached = ws_v.cell(r_idx, c_idx).value
                    if cached is not None:
                        try:
                            result[(r_idx, c_idx)] = float(cached)
                        except (ValueError, TypeError):
                            result[(r_idx, c_idx)] = cached
                    else:
                        result[(-r_idx, -c_idx)] = val  # sentinel for missing cached external value
    finally:
        wb_f.close()
        wb_v.close()
    return result


def _extract_sd_external_values(xlsx_path: str) -> dict[tuple[int, int], Any]:
    """Read evaluated values of any external-link cells in the SD sheet (COM on Windows, cached openpyxl on Linux)."""
    if sys.platform != "win32":
        return _extract_sd_external_values_openpyxl(xlsx_path)
    p = str(Path(xlsx_path).resolve()).replace("'", "''")
    ps = (
        f"$e = New-Object -ComObject Excel.Application; $e.Visible = $false; $e.DisplayAlerts = $false; "
        f"$e.AskToUpdateLinks = $false; "
        f"$wb = $e.Workbooks.Open('{p}', 0, $true); "
        f"if ($wb.Sheets | Where-Object {{ $_.Name -eq 'SD' }}) {{ "
        f"$sd = $wb.Sheets.Item('SD'); $out = @{{}}; "
        f"for ($r=1; $r -le $sd.UsedRange.Rows.Count; $r++) {{ "
        f"for ($c=1; $c -le $sd.UsedRange.Columns.Count; $c++) {{ "
        f"$f = $sd.Cells.Item($r,$c).Formula; "
        f"if ($f -is [string] -and $f.Contains('[')) {{ $out[\"$r,$c\"] = $sd.Cells.Item($r,$c).Text }} "
        f"}} }}; $out | ConvertTo-Json }} "
        f"$wb.Close($false); $e.Quit()"
    )
    code, stdout, _ = _run_powershell(ps)
    if code != 0 or not stdout.strip():
        return _extract_sd_external_values_openpyxl(xlsx_path)
    try:
        raw = json.loads(stdout)
    except json.JSONDecodeError:
        return {}
    result: dict[tuple[int, int], Any] = {}
    for k, v in raw.items():
        r_s, c_s = k.split(",")
        try:
            result[(int(r_s), int(c_s))] = float(v)
        except (ValueError, TypeError):
            result[(int(r_s), int(c_s))] = v
    return result


def _norm(text: str) -> str:
    s = str(text or "").lower()
    # Replace fractional inches BEFORE whole-inch patterns to prevent "3/4\"" -> "3 110mm"
    s = re.sub(r'(?<![\d/])3/4\s*"', " 25mm ", s)
    s = re.sub(r'(?<![\d/])1/2\s*"', " 15mm ", s)
    s = re.sub(r'(?<![\d/])4\s*"', " 110mm ", s)
    s = re.sub(r'(?<![\d/])8\s*"', " 200mm ", s)
    s = re.sub(r'(?<![\d/])1\s*"', " 32mm ", s)
    s = s.replace("liter", "ltr").replace("litre", "ltr").replace("aircowl", "air cowl")
    s = re.sub(r"[^a-z0-9\s]", " ", s)
    return re.sub(r"\s+", " ", s).strip()


def _unit_group(unit: str) -> str:
    u = str(unit or "").strip().lower()
    if u in ("m", "rm", "mtr", "metre", "meter"):
        return "len"
    if u in ("m2", "sqm", "sq.m"):
        return "area"
    if u in ("m3", "cum", "cu.m"):
        return "vol"
    if u in ("no", "nos", "each"):
        return "count"
    if u == "kg":
        return "kg"
    if u in ("qtl", "quintal"):
        return "qtl"
    if u in ("ltr", "l", "liter", "litre"):
        return "ltr"
    return u


def _extract_specs(text: str) -> tuple[set[str], set[str], set[str]]:
    n = _norm(text)
    diams = set(re.findall(r"\b\d+mm\b", n))
    grades = set(re.findall(r"\b(?:m\d+|1\s+\d+\s+\d+)\b", n))
    caps = set(re.findall(r"\b\d+\s*ltr\b", n))
    return diams, grades, caps


def _extract_abstract_items(est_wb: openpyxl.Workbook) -> tuple[list[tuple], dict[str, float]]:
    """Extract main items and footer values (GST, LWF, Contingencies) from Estimate ABSTRACT."""
    ws = None
    for name in est_wb.sheetnames:
        nl = name.strip().lower()
        if "abstract" in nl or nl in ("abs", "abs."):
            ws = est_wb[name]
            break
    if ws is None:
        for name in est_wb.sheetnames:
            cand = est_wb[name]
            top_text = " ".join(str(cand.cell(r, c).value or "").lower() for r in range(1, 8) for c in range(1, 6))
            if "abstract" in top_text:
                ws = cand
                break
    if ws is None:
        raise ValueError("Estimate workbook must contain an ABSTRACT / Abs sheet")

    header_row = 6
    for r in range(1, 15):
        row_text = " ".join(str(ws.cell(r, c).value or "").lower() for c in range(1, 8))
        if "qty" in row_text and "rate" in row_text:
            header_row = r
            break

    items: list[tuple] = []
    footer: dict[str, float] = {}
    for r in range(header_row + 1, ws.max_row + 1):
        sno = ws.cell(r, 1).value
        qty = ws.cell(r, 2).value
        unit = str(ws.cell(r, 3).value or "").strip()
        desc = ws.cell(r, 4).value
        rate = ws.cell(r, 5).value
        amt = ws.cell(r, 7).value
        desc_l = str(desc or "").lower()

        if "gst" in desc_l and isinstance(amt, (int, float)):
            footer["gst"] = float(amt)
            continue
        if ("welfare" in desc_l or "tncwwf" in desc_l or "lwf" in desc_l) and isinstance(amt, (int, float)):
            footer["lwf"] = float(amt)
            continue
        if "contingenc" in desc_l and isinstance(amt, (int, float)):
            footer["contingencies"] = float(amt)
            continue
        if desc_l.strip() in ("total", "sub total") or sno is None and desc is None:
            continue
        if str(unit).upper() == "LS":
            continue
        if desc:
            items.append((
                str(sno).strip() if sno is not None else "",
                float(qty) if isinstance(qty, (int, float)) else None,
                unit,
                str(desc),
                float(rate) if isinstance(rate, (int, float)) else None,
            ))
    return items, footer


def _extract_sheet3_items(ws3) -> tuple[list[dict[str, Any]], dict[str, tuple[int, Any]]]:
    """Extract executed items and footer cell references from Sheet3 (Continuation Sheet)."""
    items: list[dict[str, Any]] = []
    footer_refs: dict[str, tuple[int, Any]] = {}
    section = "main"
    for r in range(10, ws3.max_row + 1):
        sno = ws3.cell(r, 1).value
        desc = ws3.cell(r, 2).value
        qty = ws3.cell(r, 5).value
        rate = ws3.cell(r, 7).value
        unit = str(ws3.cell(r, 8).value or "").strip()
        amt = ws3.cell(r, 9).value
        desc_l = str(desc or "").lower().strip()

        if desc_l == "sub total":
            footer_refs["subtotal"] = (r, amt)
            continue
        if "restricted" in desc_l:
            footer_refs["restricted"] = (r, amt)
            continue
        if "gst" in desc_l:
            footer_refs["gst"] = (r, amt)
            continue
        if "tncwwf" in desc_l or "welfare" in desc_l:
            footer_refs["lwf"] = (r, amt)
            continue
        if "remittance" in desc_l or "tneb" in desc_l:
            footer_refs["tneb"] = (r, amt)
            continue
        if desc_l == "total":
            footer_refs["total"] = (r, amt)
            continue

        if "supply and delivery of pvc" in desc_l:
            section = "supply"
        elif "laying and jointing" in desc_l:
            section = "laying"
        elif qty is not None and rate is not None and "pvc" not in desc_l and "water tank" not in desc_l and "tap" not in desc_l:
            section = "main"

        if desc and isinstance(qty, (int, float)) and isinstance(rate, (int, float)):
            items.append({
                "row": r,
                "sno": sno,
                "desc": str(desc),
                "qty": float(qty),
                "unit": unit,
                "rate": float(rate),
                "section": section,
            })
    return items, footer_refs


def _match_estimate_to_sheet3(
    est_items: list[tuple],
    s3_items: list[dict[str, Any]],
    manual_mappings: dict[str, Any] | None = None,
) -> tuple[dict[int, dict], list[dict], list[dict]]:
    """Match Estimate items to Sheet3 items strictly (enforcing diameter, grade, capacity & unit compatibility)."""
    manual = {str(k): v for k, v in (manual_mappings or {}).items()}
    s3_by_row = {s3["row"]: s3 for s3 in s3_items}
    used_s3: set[int] = set()
    matches: dict[int, dict] = {}
    needs_review: list[dict] = []
    est_section = "main"

    # First pass: apply explicit user-approved manual mappings ONLY if specs & unit groups are compatible
    for idx, (sno, qty, unit, desc, rate) in enumerate(est_items):
        key = str(sno)
        if key in manual:
            choice = manual[key]
            if str(choice).lower() == "reject":
                continue
            try:
                chosen_row = int(choice)
                if chosen_row in s3_by_row and chosen_row not in used_s3:
                    cand = s3_by_row[chosen_row]
                    est_d, est_g, est_c = _extract_specs(desc)
                    s3_d, s3_g, s3_c = _extract_specs(cand["desc"])
                    est_ug, s3_ug = _unit_group(unit), _unit_group(cand["unit"])
                    incompatible = (
                        (est_d != s3_d)
                        or (est_g != s3_g)
                        or (est_c != s3_c)
                        or (est_ug and s3_ug and est_ug != s3_ug)
                    )
                    if incompatible:
                        needs_review.append({
                            "estimate_sno": sno,
                            "estimate_desc": desc[:80],
                            "reason": "incompatible_manual_mapping",
                            "candidate_row": chosen_row,
                            "candidate_desc": cand["desc"][:80],
                        })
                    else:
                        used_s3.add(chosen_row)
                        matches[idx] = cand
            except (ValueError, TypeError):
                pass

    for idx, (sno, qty, unit, desc, rate) in enumerate(est_items):
        if idx in matches or str(sno) in manual:
            continue
        dl = desc.lower()
        if "supply and delivery of pvc" in dl:
            est_section = "supply"
        elif "laying and jointing" in dl:
            est_section = "laying"
        elif qty is not None and "pvc" not in dl and "water tank" not in dl and "tap" not in dl:
            est_section = "main"

        if qty is None or rate is None:
            continue

        n_est = _norm(desc)
        est_diams, est_grades, est_caps = _extract_specs(desc)
        est_ug = _unit_group(unit)
        candidates: list[tuple[float, dict]] = []
        for s3 in s3_items:
            if s3["row"] in used_s3:
                continue
            if est_section in ("supply", "laying") and s3["section"] != est_section:
                continue
            s3_diams, s3_grades, s3_caps = _extract_specs(s3["desc"])
            if est_diams != s3_diams:
                continue
            if est_grades != s3_grades:
                continue
            if est_caps != s3_caps:
                continue
            s3_ug = _unit_group(s3["unit"])
            if est_ug and s3_ug and est_ug != s3_ug:
                continue

            n_s3 = _norm(s3["desc"])
            score = SequenceMatcher(None, n_est, n_s3).ratio()
            if rate and abs(s3["rate"] - rate) / max(rate, 1.0) < 0.05:
                score += 0.15
            if n_est[:25] == n_s3[:25]:
                score += 0.2
            if score >= 0.55:
                candidates.append((score, s3))

        candidates.sort(key=lambda x: x[0], reverse=True)
        if not candidates:
            continue
        best_score, best_item = candidates[0]
        # Ambiguity check: multiple strong candidates or close tie -> require user approval
        close_ties = [c for c in candidates if c[0] >= 0.72 and (best_score - c[0]) <= 0.05]
        if len(close_ties) > 1:
            needs_review.append({
                "estimate_sno": sno,
                "estimate_desc": desc[:80],
                "reason": "ambiguous_multiple_candidates",
                "candidates": [
                    {"row": c[1]["row"], "qty": c[1]["qty"], "rate": c[1]["rate"], "desc": c[1]["desc"][:60], "score": round(c[0], 3)}
                    for c in close_ties
                ],
            })
        elif best_score >= 0.72:
            used_s3.add(best_item["row"])
            matches[idx] = best_item
        else:
            needs_review.append({
                "estimate_sno": sno,
                "estimate_desc": desc[:80],
                "reason": "low_confidence_match",
                "candidate_desc": best_item["desc"][:80],
                "score": round(best_score, 3),
            })

    unmapped = [s3 for s3 in s3_items if s3["row"] not in used_s3]
    return matches, unmapped, needs_review


def reconcile_workbooks(
    estimate_path: str,
    bill_form_path: str,
    output_path: str,
    alignment: str = "center",
    rounding_mode: str = "rounddown",
    manual_mappings: dict[str, Any] | None = None,
) -> dict[str, Any]:
    """Reconcile Estimate ABSTRACT + Bill Form Sheet3 into Sheet2 Completion Report."""
    align_h = alignment if alignment in ("center", "left", "right") else "center"
    round_fn = {"rounddown": "ROUNDDOWN", "round": "ROUND", "roundup": "ROUNDUP"}.get(
        str(rounding_mode).lower(), "ROUNDDOWN"
    )
    with tempfile.TemporaryDirectory() as tmp:
        est_xlsx = estimate_path
        if Path(estimate_path).suffix.lower() == ".xls":
            est_xlsx = str(Path(tmp) / "est.xlsx")
            convert_xls_to_xlsx(estimate_path, est_xlsx)

        bill_xlsx = bill_form_path
        if Path(bill_form_path).suffix.lower() == ".xls":
            bill_xlsx = str(Path(tmp) / "bill.xlsx")
            convert_xls_to_xlsx(bill_form_path, bill_xlsx)

        sd_values = _extract_sd_external_values(bill_xlsx)
        est_wb = openpyxl.load_workbook(est_xlsx, data_only=True)
        est_items, est_footer = _extract_abstract_items(est_wb)

        wb = openpyxl.load_workbook(bill_xlsx, data_only=False)
        ws2 = wb["Sheet2"]
        ws3 = wb["Sheet3"]

        # Strip external links in SD sheet
        sd_links_removed = 0
        unresolved_external_links = 0
        if "SD" in wb.sheetnames:
            sd_ws = wb["SD"]
            for row in sd_ws.iter_rows():
                for cell in row:
                    if isinstance(cell.value, str) and "[" in cell.value:
                        if (-cell.row, -cell.column) in sd_values:
                            unresolved_external_links += 1
                        else:
                            cell.value = sd_values.get((cell.row, cell.column), cell.value)
                            sd_links_removed += 1

        # Normalize generic unit & S.No formula issues in Sheet3
        last_main_sno_row = None
        for r in range(10, ws3.max_row + 1):
            d_l = str(ws3.cell(r, 2).value or "").lower()
            u_l = str(ws3.cell(r, 8).value or "").strip().lower()
            if "water tank" in d_l and u_l == "no":
                ws3.cell(r, 8, "Ltr")
            if "pvc pipe" in d_l and u_l == "no" and ws3.cell(r, 5).value is not None:
                ws3.cell(r, 8, "M")
            sno_cell_val = ws3.cell(r, 1).value
            if isinstance(sno_cell_val, (int, float)) and float(sno_cell_val).is_integer():
                last_main_sno_row = r
            elif isinstance(sno_cell_val, str) and sno_cell_val.startswith("=") and "+1" in sno_cell_val and last_main_sno_row:
                m_ref = re.match(r"^=A(\d+)\+1$", sno_cell_val.replace(" ", ""))
                if m_ref and int(m_ref.group(1)) > last_main_sno_row:
                    ws3.cell(r, 1, f"=A{last_main_sno_row}+1")
                last_main_sno_row = r

        s3_items, s3_footer = _extract_sheet3_items(ws3)
        # Apply uniform rounding_mode to Sheet3 item amount formulas for consistency with Sheet2
        for s3_it in s3_items:
            r3 = s3_it["row"]
            cur_i = ws3.cell(r3, 9).value
            if isinstance(cur_i, str) and cur_i.startswith("="):
                ws3.cell(r3, 9, f"={round_fn}(E{r3}*G{r3},0)")

        matches, unmapped, needs_review = _match_estimate_to_sheet3(est_items, s3_items, manual_mappings=manual_mappings)

        # Unmerge stale data-area ranges in Sheet2 (rows >= 9) and clear MergedCell placeholders
        from openpyxl.cell.cell import MergedCell
        ws2.merged_cells.ranges = [rng for rng in ws2.merged_cells.ranges if rng.min_row < 9]
        for r_idx in range(9, ws2.max_row + 1):
            for c_idx in range(1, 15):
                if isinstance(ws2._cells.get((r_idx, c_idx)), MergedCell):
                    del ws2._cells[(r_idx, c_idx)]

        # Find where signature block starts in Sheet2 so we preserve it
        sig_row = None
        for r in range(60, ws2.max_row + 1):
            if "assistant engineer" in str(ws2.cell(r, 1).value or "").lower():
                sig_row = r
                break

        # Build unified row list: Estimate items + Unmapped Sheet3 items (with section headings)
        rows_to_write: list[dict[str, Any]] = []
        for idx, (sno, qty, unit, desc, rate) in enumerate(est_items):
            m = matches.get(idx)
            rows_to_write.append({
                "sno": sno,
                "desc": desc,
                "est_qty": qty,
                "est_unit": unit,
                "est_rate": rate,
                "exec_qty": m["qty"] if m else (0 if (qty is not None and rate is not None) else None),
                "exec_unit": m["unit"] if m else None,
                "exec_rate": m["rate"] if m else (0 if (qty is not None and rate is not None) else None),
            })

        supply_heading_added = False
        laying_heading_added = False
        extra_no = max(
            (int(float(s)) for s, *_ in est_items if re.match(r"^\d+(\.\d+)?$", str(s))),
            default=0,
        )
        sup_sub = 0
        lay_sub = 0
        sup_main = None
        lay_main = None

        for u in unmapped:
            if u["section"] == "supply" and not supply_heading_added:
                extra_no += 1
                sup_main = extra_no
                rows_to_write.append({
                    "sno": sup_main,
                    "desc": "Supply and delivery of PVC Pipe and G.I Pipes Specials approuved quality of departmental officers loading, unloading Cost and conveyance of all materials to Site etc., Complete.",
                    "est_qty": None, "est_unit": None, "est_rate": None,
                    "exec_qty": None, "exec_unit": None, "exec_rate": None,
                })
                supply_heading_added = True
            if u["section"] == "laying" and not laying_heading_added:
                extra_no += 1
                lay_main = extra_no
                rows_to_write.append({
                    "sno": lay_main,
                    "desc": "Laying and Jointing the following PVC Pipes and GI pipes and  Specials with proper gradient and test for all labour charges etc., Complete.",
                    "est_qty": None, "est_unit": None, "est_rate": None,
                    "exec_qty": None, "exec_unit": None, "exec_rate": None,
                })
                laying_heading_added = True

            if u["section"] == "supply":
                sup_sub += 1
                s_label = f"{sup_main}.{sup_sub:02d}"
            elif u["section"] == "laying":
                lay_sub += 1
                s_label = f"{lay_main}.{lay_sub:02d}"
            else:
                extra_no += 1
                s_label = extra_no

            desc_txt = u["desc"]
            if u["section"] == "laying" and "laying" not in desc_txt.lower():
                desc_txt = f"Laying and Jointing - {desc_txt}"

            rows_to_write.append({
                "sno": s_label,
                "desc": desc_txt,
                "est_qty": None, "est_unit": None, "est_rate": None,
                "exec_qty": u["qty"], "exec_unit": u["unit"], "exec_rate": u["rate"],
            })

        start_row = 9
        needed_total_rows = len(rows_to_write) + 7  # + SubTotal, Restricted, GST, LWF, Cont, TNEB, Total
        available = (sig_row - start_row - 1) if sig_row else needed_total_rows
        if sig_row and needed_total_rows > available:
            ws2.insert_rows(sig_row, amount=(needed_total_rows - available))

        thin = Side(style="thin", color="000000")
        border = Border(left=thin, right=thin, top=thin, bottom=thin)
        font_reg = Font(name="Book Antiqua", size=10)
        font_bold = Font(name="Book Antiqua", size=10, bold=True)

        for i, item in enumerate(rows_to_write):
            r = start_row + i
            sno_val = item["sno"]
            if isinstance(sno_val, str) and sno_val.endswith(".0"):
                sno_val = int(float(sno_val))
            ws2.cell(r, 1).value = sno_val
            ws2.cell(r, 2).value = item["desc"]
            ws2.cell(r, 3).value = item["est_qty"]
            ws2.cell(r, 4).value = item["est_unit"]
            ws2.cell(r, 5).value = item["est_rate"]
            ws2.cell(r, 6).value = f"=C{r}*E{r}" if (item["est_qty"] is not None and item["est_rate"] is not None) else None
            ws2.cell(r, 7).value = item["exec_qty"]
            ws2.cell(r, 8).value = item["exec_unit"]
            ws2.cell(r, 9).value = item["exec_rate"]
            ws2.cell(r, 10).value = f"={round_fn}(G{r}*I{r},0)" if (item["exec_qty"] is not None and item["exec_rate"] is not None) else None

            has_val = (item["est_qty"] is not None) or (item["exec_qty"] is not None)
            ws2.cell(r, 11).value = f'=IF((J{r}-F{r})>0,J{r}-F{r},"")' if has_val else None
            ws2.cell(r, 12).value = f'=IF((J{r}-F{r})<0,J{r}-F{r},"")' if has_val else None

            for c in range(1, 13):
                cell = ws2.cell(r, c)
                cell.font = font_reg
                cell.border = border
                if c == 2:
                    cell.alignment = Alignment(horizontal="left", vertical="top", wrap_text=True)
                else:
                    cell.alignment = Alignment(horizontal=align_h, vertical="center")
                if c in (3, 5, 6, 7, 9, 10, 11, 12) and cell.value is not None:
                    cell.number_format = "0.00"

            col_w = ws2.column_dimensions["B"].width or 60
            lines = sum(max(1, math.ceil(len(line) / max(int(col_w * 0.85), 40))) for line in str(item["desc"]).split("\n"))
            ws2.row_dimensions[r].height = max(18, lines * 14 + 4)

        last_item_row = start_row + len(rows_to_write) - 1
        sub_row = last_item_row + 1
        rest_row = sub_row + 1
        gst_row = sub_row + 2
        lwf_row = sub_row + 3
        cont_row = sub_row + 4
        tneb_row = sub_row + 5
        tot_row = sub_row + 6

        for r in range(sub_row, tot_row + 1):
            for c in range(1, 13):
                ws2.cell(r, c).value = None
                ws2.cell(r, c).font = font_reg
                ws2.cell(r, c).border = border
                ws2.cell(r, c).alignment = Alignment(horizontal="left" if c == 2 else "center", vertical="center")
            ws2.row_dimensions[r].height = 24

        ws2.cell(sub_row, 2, "Sub Total")
        for col, ltr in ((6, "F"), (10, "J"), (11, "K"), (12, "L")):
            ws2.cell(sub_row, col, f"=SUM({ltr}{start_row}:{ltr}{last_item_row})")

        ws2.cell(rest_row, 2, "Restricted to")
        if "restricted" in s3_footer:
            ws2.cell(rest_row, 10, f"=Sheet3!I{s3_footer['restricted'][0]}")
            ws2.cell(rest_row, 11, f"=K{sub_row}-(J{sub_row}-J{rest_row})")
            ws2.cell(rest_row, 12, f"=L{sub_row}")

        ws2.cell(gst_row, 1, extra_no + 1)
        ws2.cell(gst_row, 2, "GST 18%")
        ws2.cell(gst_row, 6, f"=F{sub_row}*18%")
        if "gst" in s3_footer:
            ws2.cell(gst_row, 10, f"=Sheet3!I{s3_footer['gst'][0]}")

        ws2.cell(lwf_row, 1, extra_no + 2)
        ws2.cell(lwf_row, 2, "TNCWWF 1%")
        ws2.cell(lwf_row, 6, est_footer.get("lwf", 0.0))
        if "lwf" in s3_footer:
            ws2.cell(lwf_row, 10, f"=Sheet3!I{s3_footer['lwf'][0]}")

        ws2.cell(cont_row, 1, extra_no + 3)
        ws2.cell(cont_row, 2, "Provision for contingencies and other unforseen charges")
        ws2.cell(cont_row, 6, est_footer.get("contingencies", 0.0))

        ws2.cell(tneb_row, 1, extra_no + 4)
        ws2.cell(tneb_row, 2, "Remittance charges for TNEB")
        if "tneb" in s3_footer:
            ws2.cell(tneb_row, 10, f"=Sheet3!I{s3_footer['tneb'][0]}")

        for r in (gst_row, lwf_row, cont_row, tneb_row):
            ws2.cell(r, 11, f'=IF((J{r}-F{r})>0,J{r}-F{r},"")')
            ws2.cell(r, 12, f'=IF((J{r}-F{r})<0,J{r}-F{r},"")')

        ws2.cell(tot_row, 2, "Total")
        ws2.cell(tot_row, 6, f"=ROUND(F{sub_row}+SUM(F{gst_row}:F{tneb_row}),0)")
        exec_base = rest_row if "restricted" in s3_footer else sub_row
        ws2.cell(tot_row, 10, f"=ROUND(J{exec_base}+SUM(J{gst_row}:J{tneb_row}),0)")
        more_start = rest_row if "restricted" in s3_footer else sub_row
        ws2.cell(tot_row, 11, f"=SUM(K{more_start}:K{tneb_row})")
        ws2.cell(tot_row, 12, f"=SUM(L{more_start}:L{tneb_row})")

        for r in (sub_row, tot_row):
            for c in range(1, 13):
                ws2.cell(r, c).font = font_bold
        for r in range(sub_row, tot_row + 1):
            for c in (6, 10, 11, 12):
                if ws2.cell(r, c).value is not None:
                    ws2.cell(r, c).number_format = "0.00"

        # Normalize percentage labels dynamically across voucher/bill sheets without changing rupee amounts
        for sh_name in ("Sheet5", "Sheet6", "Sheet7", "Sheet8"):
            if sh_name not in wb.sheetnames:
                continue
            sh = wb[sh_name]
            for row in sh.iter_rows():
                for cell in row:
                    if isinstance(cell.value, str):
                        v = cell.value
                        if "stability" in v.lower() and "5%" in v and "2.5" not in v:
                            v = v.replace("5%", "2.5%")
                        if ("income tax" in v.lower() or re.search(r"\bit\b", v.lower())) and "1%" in v:
                            v = re.sub(r"(@?\s*)1%", r"\g<1>2%", v)
                        cell.value = v

        ws2.row_breaks.brk = []
        ws2.print_area = f"A1:M{ws2.max_row}"

        expected_sheets = list(wb.sheetnames)
        wb.save(output_path)
        cached_ok = recalculate_xlsx_com(output_path)

        # Post-save validation: verify sheets preserved, 0 external links across ALL sheets, and 0 formula errors
        wb_check_f = openpyxl.load_workbook(output_path, data_only=False)
        wb_check = openpyxl.load_workbook(output_path, data_only=True)
        if set(expected_sheets) - set(wb_check.sheetnames):
            raise RuntimeError("Workbook lost worksheets during recalculation/repair")
        total_external_links = sum(
            1
            for sname in wb_check_f.sheetnames
            for row in wb_check_f[sname].iter_rows(values_only=True)
            for val in row
            if isinstance(val, str) and val.startswith("=") and "[" in val
        )
        from audit_engine import audit_workbook
        audit_rep = audit_workbook(output_path, rounding_mode=rounding_mode)
        formula_errors = sum(1 for f in audit_rep["findings"] if f["category"] == "FormulaError")
        export_verified = bool(
            cached_ok
            and formula_errors == 0
            and total_external_links == 0
            and unresolved_external_links == 0
            and len(needs_review) == 0
            and audit_rep["status"] == "PASS"
        )

        return {
            "matched_items": len(matches),
            "unmapped_supplemental_items": len(unmapped),
            "needs_review": needs_review,
            "sd_links_removed": sd_links_removed,
            "unresolved_external_links": unresolved_external_links,
            "total_external_links": total_external_links,
            "cached_via_excel": cached_ok,
            "formula_errors": formula_errors,
            "audit_status": audit_rep["status"],
            "audit_findings": audit_rep["finding_count"],
            "export_verified": export_verified,
            "sheets_preserved": len(wb_check.sheetnames),
            "sub_row": sub_row,
            "tot_row": tot_row,
        }
