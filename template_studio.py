"""AI Excel Template Studio backend: deep inspection, plain-language explanation,
safe formula & column mapping, reusable template storage, and custom .xlsx export.
"""
from __future__ import annotations

import json
import os
import re
import tempfile
import uuid
from datetime import datetime
from io import BytesIO
from pathlib import Path
from typing import Any

import openpyxl
from http_client import make_async_client
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

from bill_reconciler import convert_xls_to_xlsx
from ai_router import check_ai_quota, get_ai_config, record_ai_usage

BASE_DIR = Path(__file__).parent
PROJECT_ROOT = BASE_DIR.parent
SAVED_TEMPLATES_PATH = BASE_DIR / "saved_templates.json"

THIN_SIDE = Side(style="thin", color="CBD5E1")
CELL_BORDER = Border(left=THIN_SIDE, right=THIN_SIDE, top=THIN_SIDE, bottom=THIN_SIDE)

SAFE_FORMULA_TEMPLATES = {
    "none": {"label": "None (Data / Manual)", "expr": ""},
    "lbd": {"label": "Volume (=Nos × L × B × D)", "expr": "{nos}*{length}*{breadth}*{depth}"},
    "area": {"label": "Area (=Nos × L × B)", "expr": "{nos}*{length}*{breadth}"},
    "rate_qty": {"label": "Amount (=Qty × Rate)", "expr": "{qty}*{rate}"},
    "diff_est_exec": {"label": "More / Less (=Exec - Est)", "expr": "{exec_qty}-{est_qty}"},
    "percent_var": {"label": "Variance % (=(Exec-Est)/Est)", "expr": "({exec_qty}-{est_qty})/{est_qty}"},
    "custom_expr": {"label": "Custom Safe Formula", "expr": ""},
}

_CROSS_SHEET_RE = re.compile(r"(?:'([^']+)'|([A-Za-z0-9_ ]+))!\$?[A-Z]{1,3}\$?[0-9]+")
_PLACEHOLDER_RE = re.compile(r"\{([a-zA-Z0-9_]+)\}")
_SAFE_EXPR_RE = re.compile(r"^[0-9+\-*/().,\sA-Za-z_{}]+$")
_ALLOWED_FUNCS = {"ROUND", "SUM", "ABS", "MIN", "MAX"}


def _load_workbook_any(raw: bytes, filename: str) -> openpyxl.Workbook:
    """Load .xlsx directly or convert .xls to .xlsx in a temp directory (read-only)."""
    ext = Path(filename or "workbook.xlsx").suffix.lower()
    if ext == ".xlsx":
        return openpyxl.load_workbook(BytesIO(raw), data_only=False, read_only=False)
    if ext == ".xls":
        with tempfile.TemporaryDirectory() as tmp:
            src = Path(tmp) / "input.xls"
            dst = Path(tmp) / "converted.xlsx"
            src.write_bytes(raw)
            convert_xls_to_xlsx(str(src), str(dst))
            return openpyxl.load_workbook(dst, data_only=False, read_only=False)
    raise ValueError(f"Unsupported file type '{ext}'. Upload .xls or .xlsx.")


def _normalize_key(label: str, fallback_idx: int) -> str:
    cleaned = re.sub(r"[^a-zA-Z0-9]+", "_", str(label or "").strip().lower()).strip("_")
    return cleaned or f"col_{fallback_idx}"


def _infer_decimals(num_fmt: str | None) -> int:
    if not num_fmt or num_fmt in ("General", "@"):
        return 2
    if "." in num_fmt:
        after = num_fmt.split(".", 1)[1]
        zeros = sum(1 for ch in after if ch in ("0", "#"))
        return max(0, min(4, zeros))
    return 0 if num_fmt == "0" else 2


def _classify_workbook(sheet_names: list[str], heading_texts: list[str]) -> str:
    joined = " ".join(sheet_names + heading_texts).lower()
    if "completion" in joined or "more/less" in joined or "excess" in joined:
        return "Completion Report"
    if "voucher" in joined or "net payable" in joined or "deduction" in joined:
        return "Payment Voucher"
    if "bill form" in joined or "previous bill" in joined or "up to date" in joined:
        return "Bill Form"
    if "abstract" in joined and ("rate" in joined or "amount" in joined):
        return "Abstract"
    if "estimate" in joined or "specification" in joined:
        return "Estimate"
    if any(k in joined for k in ("m-book", "mbook", "measurement", "length", "breadth", "depth", "working")):
        return "M-Book Working Sheet"
    return "Custom Excel"


def _detect_header_row(ws: openpyxl.worksheet.worksheet.Worksheet) -> int:
    best_row = 1
    best_score = -1
    for r in range(1, min(ws.max_row, 18) + 1):
        vals = [ws.cell(r, c).value for c in range(1, min(ws.max_column, 20) + 1)]
        non_empty = [str(v).strip() for v in vals if v not in (None, "") and not str(v).startswith("=")]
        score = len(non_empty)
        if any(k in " ".join(non_empty).lower() for k in ("sl", "desc", "item", "qty", "quantity", "rate", "amount", "unit", "remarks", "particular")):
            score += 4
        if score > best_score and len(non_empty) >= 2:
            best_score = score
            best_row = r
    return best_row


def inspect_workbook_deep(raw: bytes, filename: str = "workbook.xlsx") -> dict[str, Any]:
    """Deeply inspect an .xls/.xlsx workbook without modifying the original."""
    wb = _load_workbook_any(raw, filename)
    named_ranges = []
    for name, defn in getattr(wb, "defined_names", {}).items():
        named_ranges.append({"name": str(name), "attr_text": getattr(defn, "attr_text", str(defn))})

    sheets_out = []
    all_heading_texts: list[str] = []
    cross_links: list[dict[str, str]] = []

    for ws in wb.worksheets:
        header_row_idx = _detect_header_row(ws)
        formulas = []
        formula_count = 0
        headings = []
        detected_columns = []

        for r in range(1, min(ws.max_row, 15) + 1):
            for c in range(1, min(ws.max_column, 24) + 1):
                cell = ws.cell(r, c)
                if cell.value not in (None, "") and not (isinstance(cell.value, str) and cell.value.startswith("=")):
                    text = str(cell.value).strip()
                    if text:
                        headings.append({"cell": cell.coordinate, "row": r, "col": c, "value": text[:200]})
                        all_heading_texts.append(text)

        for r in range(1, min(ws.max_row, 200) + 1):
            for c in range(1, min(ws.max_column, 24) + 1):
                cell = ws.cell(r, c)
                val = cell.value
                if isinstance(val, str) and val.startswith("="):
                    formula_count += 1
                    if len(formulas) < 30:
                        formulas.append({"cell": cell.coordinate, "formula": val})
                    for m in _CROSS_SHEET_RE.finditer(val):
                        target = (m.group(1) or m.group(2) or "").strip()
                        if target and target != ws.title:
                            cross_links.append({
                                "from_sheet": ws.title,
                                "cell": cell.coordinate,
                                "target_sheet": target,
                                "formula": val,
                            })

        used_keys: set[str] = set()
        for c in range(1, min(ws.max_column, 20) + 1):
            hcell = ws.cell(header_row_idx, c)
            label = str(hcell.value or "").strip()
            if not label:
                continue
            key = _normalize_key(label, c)
            while key in used_keys:
                key = f"{key}_{c}"
            used_keys.add(key)

            sample_cell = ws.cell(min(ws.max_row, header_row_idx + 1), c)
            align = (sample_cell.alignment.horizontal if sample_cell.alignment else None) or (hcell.alignment.horizontal if hcell.alignment else None) or "left"
            if align not in ("left", "center", "right"):
                align = "right" if any(k in key for k in ("qty", "quantity", "rate", "amount", "total", "length", "breadth", "depth", "nos")) else "left"
            num_fmt = sample_cell.number_format if sample_cell.number_format and sample_cell.number_format != "General" else "0.00"
            decimals = _infer_decimals(num_fmt)
            formula_tpl = "none"
            if isinstance(sample_cell.value, str) and sample_cell.value.startswith("="):
                f_up = sample_cell.value.upper()
                if "*" in f_up and ("rate" in key or "amount" in key):
                    formula_tpl = "rate_qty"
                elif "*" in f_up:
                    formula_tpl = "lbd"
                elif "SUM(" in f_up:
                    formula_tpl = "amount_sum"

            detected_columns.append({
                "col_letter": get_column_letter(c),
                "key": key,
                "label": label,
                "align": align,
                "width": round(float(ws.column_dimensions[get_column_letter(c)].width or 14), 1),
                "number_format": num_fmt,
                "decimals": decimals,
                "formula_template": formula_tpl,
                "custom_formula": "",
                "font_bold": bool(hcell.font and hcell.font.bold),
                "bg_color": "",
            })

        sample_rows = []
        for r in range(header_row_idx + 1, min(ws.max_row, header_row_idx + 8) + 1):
            row_obj: dict[str, Any] = {}
            has_val = False
            for idx, col in enumerate(detected_columns, start=1):
                c_idx = openpyxl.utils.column_index_from_string(col["col_letter"])
                val = ws.cell(r, c_idx).value
                if val not in (None, ""):
                    has_val = True
                row_obj[col["key"]] = "" if val is None else str(val)
            if has_val:
                sample_rows.append(row_obj)

        paper_code = getattr(ws.page_setup, "paperSize", None)
        paper_name = "A4" if str(paper_code) in ("9", "None") else str(paper_code)
        orientation = getattr(ws.page_setup, "orientation", None) or "portrait"
        print_area = str(ws.print_area) if ws.print_area else ""
        header_txt = str(getattr(ws.oddHeader.center, "text", "") or "")
        footer_txt = str(getattr(ws.oddFooter.center, "text", "") or "")

        sheets_out.append({
            "name": ws.title,
            "dimensions": ws.calculate_dimension(),
            "rows": ws.max_row,
            "columns": ws.max_column,
            "header_row": header_row_idx,
            "freeze_panes": str(ws.freeze_panes) if ws.freeze_panes else None,
            "merged_ranges": [str(rng) for rng in list(ws.merged_cells.ranges)[:50]],
            "formula_count": formula_count,
            "formulas": formulas,
            "headings": headings[:80],
            "detected_columns": detected_columns,
            "sample_rows": sample_rows,
            "print_settings": {
                "paper": paper_name,
                "orientation": orientation,
                "print_area": print_area,
                "header": header_txt,
                "footer": footer_txt,
            },
            "column_widths": {letter: dim.width for letter, dim in ws.column_dimensions.items() if dim.width},
        })

    workbook_type = _classify_workbook([s["name"] for s in sheets_out], all_heading_texts)
    primary_sheet = sheets_out[0] if sheets_out else {"name": "Sheet1", "detected_columns": [], "print_settings": {"paper": "A4", "orientation": "portrait"}}

    default_template = {
        "id": f"tpl_{uuid.uuid4().hex[:8]}",
        "name": f"{Path(filename).stem} Template",
        "source_file": filename,
        "workbook_type": workbook_type,
        "header_title": f"{Path(filename).stem} — Customized Output",
        "footer_text": primary_sheet.get("print_settings", {}).get("footer") or "Generated by M-Book AI Excel Template Studio",
        "rounding": {"decimals": 2, "mode": "round"},
        "print_settings": primary_sheet.get("print_settings", {"paper": "A4", "orientation": "portrait", "print_area": ""}),
        "sheets": [
            {
                "name": primary_sheet.get("name", "Output"),
                "columns": primary_sheet.get("detected_columns", []),
                "linked_to": sheets_out[1]["name"] if len(sheets_out) > 1 else "",
            }
        ],
    }

    profile = {
        "file": filename,
        "workbook_type": workbook_type,
        "sheet_count": len(sheets_out),
        "sheets": sheets_out,
        "named_ranges": named_ranges,
        "cross_sheet_dependencies": cross_links[:40],
        "default_template": default_template,
        "read_only_analysis": True,
    }
    profile["explanation"] = build_plain_explanation(profile)
    return profile


def extract_all_sheet_rows(raw: bytes, filename: str = "workbook.xlsx", sheet_index: int = 0, max_rows: int = 2000) -> list[dict[str, Any]]:
    """Extract all data rows from the target sheet using its detected columns (for full Simple Mode export)."""
    wb = _load_workbook_any(raw, filename)
    if sheet_index >= len(wb.worksheets):
        return []
    ws = wb.worksheets[sheet_index]
    header_row_idx = _detect_header_row(ws)
    used_keys: set[str] = set()
    cols: list[tuple[int, str]] = []
    for c in range(1, min(ws.max_column, 20) + 1):
        label = str(ws.cell(header_row_idx, c).value or "").strip()
        if not label:
            continue
        key = _normalize_key(label, c)
        while key in used_keys:
            key = f"{key}_{c}"
        used_keys.add(key)
        cols.append((c, key))

    out: list[dict[str, Any]] = []
    for r in range(header_row_idx + 1, min(ws.max_row, header_row_idx + max_rows) + 1):
        row_obj: dict[str, Any] = {}
        has_val = False
        for c_idx, key in cols:
            val = ws.cell(r, c_idx).value
            if val not in (None, ""):
                has_val = True
            row_obj[key] = "" if val is None else str(val)
        if has_val:
            out.append(row_obj)
    return out


def build_plain_explanation(profile: dict[str, Any]) -> dict[str, Any]:
    """Generate a plain-language Tamil & English explanation of a workbook profile."""
    wb_type = profile.get("workbook_type", "Custom Excel")
    sheets = profile.get("sheets", [])
    cross_links = profile.get("cross_sheet_dependencies", [])
    total_formulas = sum(s.get("formula_count", 0) for s in sheets)

    purpose_ta = {
        "M-Book Working Sheet": "இது அளவீட்டுப் புத்தக (M-Book) பணித்தாள். L × B × D அளவுகள் மற்றும் பக்கக் கூட்டுத்தொகைகளைக் கணக்கிடுகிறது.",
        "Estimate": "இது மதிப்பீட்டு (Estimate) Excel. பணிகளின் விவரம், அளவு, விகிதம் (Rate) மற்றும் தொகை ஆகியவற்றைக் கொண்டுள்ளது.",
        "Abstract": "இது Abstract Excel. ஒவ்வொரு item-ன் மொத்த அளவு, SOR விகிதம் மற்றும் மொத்த மதிப்பைச் சுருக்கமாகக் காட்டுகிறது.",
        "Bill Form": "இது Bill Form Excel. முந்தைய பில் (Previous Bill), தற்போதைய பில் (Current Bill) மற்றும் மொத்த அளவுகளைக் கணக்கிடுகிறது.",
        "Completion Report": "இது Completion Report Excel. Estimate அளவுக்கும் உண்மையான Execution அளவுக்கும் உள்ள வேறுபாட்டை (More/Less) காட்டுகிறது.",
        "Payment Voucher": "இது Payment Voucher Excel. மொத்த பில் தொகை, பிடித்தங்கள் (GST, LWF, IT) மற்றும் நிகரத் தொகையைக் (Net Payable) கணக்கிடுகிறது.",
        "Custom Excel": "இது பயனர் பதிவேற்றிய தனிப்பட்ட Excel format.",
    }.get(wb_type, "இது ஒரு Excel பணித்தாள்.")

    sheet_lines_en = []
    sheet_lines_ta = []
    issues = []
    for s in sheets:
        cols = [c["label"] for c in s.get("detected_columns", [])[:8]]
        col_str = ", ".join(cols) if cols else "No clear table header"
        sheet_lines_en.append(f"- {s['name']} ({s['rows']} rows, {s['formula_count']} formulas): Columns [{col_str}]")
        sheet_lines_ta.append(f"- {s['name']} ({s['rows']} வரிசைகள், {s['formula_count']} formulas): நெடுவரிசைகள் [{col_str}]")
        if s["formula_count"] == 0 and s["rows"] > 3:
            issues.append(f"Sheet '{s['name']}' has 0 Excel formulas (values may be hardcoded).")

    flow_en = (
        f"Cross-sheet links detected: {len(cross_links)} reference(s)."
        if cross_links
        else "Single/independent sheet calculation flow (no cross-sheet formula links detected)."
    )
    flow_ta = (
        f"Sheet-களுக்கு இடையேயான இணைப்புகள்: {len(cross_links)} formula இணைப்புகள் உள்ளன."
        if cross_links
        else "ஒரே sheet-க்குள்ளேயே கணக்கீடுகள் உள்ளன (வேறு sheet-களுடன் formula இணைப்பு இல்லை)."
    )

    en_text = (
        f"Workbook '{profile.get('file')}' is classified as **{wb_type}** with {len(sheets)} sheet(s) and {total_formulas} formula(s).\n"
        f"{flow_en}\n" + "\n".join(sheet_lines_en)
    )
    ta_text = (
        f"'{profile.get('file')}' கோப்பு **{wb_type}** வகையாகக் கண்டறியப்பட்டுள்ளது ({len(sheets)} sheet-கள், {total_formulas} formulas).\n"
        f"{purpose_ta}\n{flow_ta}\n" + "\n".join(sheet_lines_ta)
    )
    return {
        "workbook_type": wb_type,
        "english": en_text,
        "tamil": ta_text,
        "potential_issues": issues,
        "total_formulas": total_formulas,
    }


async def explain_workbook_with_ai(
    profile: dict[str, Any],
    action: str = "explain",
    user_prompt: str = "",
    deepseek_key_override: str = "",
    gemini_key_override: str = "",
    model_preference: str = "",
) -> dict[str, Any]:
    """Use DeepSeek / Gemini when configured, otherwise Built-in analyzer, and clearly report active provider."""
    cfg = get_ai_config()
    gemini_key = (gemini_key_override or os.getenv("GEMINI_API_KEY") or "").strip()
    deepseek_key = (deepseek_key_override or os.getenv("DEEPSEEK_API_KEY") or "").strip()
    base_exp = build_plain_explanation(profile)
    quota_ok, _ = check_ai_quota()

    if not quota_ok or (not gemini_key and not deepseek_key):
        extra = ""
        if action == "find_mistakes":
            extra = "\nMistake Check: " + ("; ".join(base_exp["potential_issues"]) or "No structural formula errors detected.")
        elif action == "explain_formulas":
            sample_f = [
                f"{s['name']}!{f['cell']}: {f['formula']}"
                for s in profile.get("sheets", [])
                for f in s.get("formulas", [])[:5]
            ]
            extra = "\nSample Formulas:\n" + ("\n".join(sample_f) if sample_f else "No formulas found in workbook.")
        return {
            "provider": "Built-in",
            "action": action,
            "english": base_exp["english"] + extra,
            "tamil": base_exp["tamil"] + extra,
            "potential_issues": base_exp["potential_issues"],
        }

    compact = {
        "file": profile.get("file"),
        "workbook_type": profile.get("workbook_type"),
        "sheets": [
            {
                "name": s["name"],
                "rows": s.get("rows"),
                "columns": [c["label"] for c in s.get("detected_columns", [])],
                "formulas": s.get("formulas", [])[:15],
                "sample_rows": s.get("sample_rows", [])[:5],
            }
            for s in profile.get("sheets", [])[:6]
        ],
        "cross_sheet_dependencies": profile.get("cross_sheet_dependencies", [])[:15],
    }
    prompt = (
        f"You are an expert Civil Engineering M-Book & Excel analyst. Action: {action}. "
        f"User question: {user_prompt or 'Explain this workbook thoroughly in plain Tamil and English.'}\n"
        f"Return JSON with keys: english, tamil, potential_issues (list of strings).\n"
        f"Workbook summary: {json.dumps(compact, ensure_ascii=False)}"
    )

    pref = (model_preference or "").strip().lower()
    if pref == "builtin":
        return {
            "provider": "Built-in (Offline)",
            "action": action,
            "english": base_exp["english"],
            "tamil": base_exp["tamil"],
            "potential_issues": base_exp["potential_issues"],
        }
    if pref == "deepseek-reasoner":
        ds_model = "deepseek-v4-pro"
    elif pref == "deepseek-chat":
        ds_model = "deepseek-flash"
    elif pref.startswith("deepseek-"):
        ds_model = pref
    else:
        ds_model = "deepseek-flash"
    gem_model = pref if pref.startswith("gemini-") else "gemini-2.5-flash"
    # The provider chosen in Settings is strict; workbook data must not be sent
    # to another provider merely because a second server-side key exists.
    provider_order = ["gemini"] if pref.startswith("gemini") else ["deepseek"]

    async with make_async_client(timeout=90) as client:
        for prov in provider_order:
            if prov == "deepseek" and deepseek_key:
                try:
                    payload_ds: dict[str, Any] = {
                        "model": ds_model,
                        "messages": [{"role": "user", "content": prompt}],
                        "thinking": {"type": "enabled" if ds_model == "deepseek-v4-pro" else "disabled"},
                        "reasoning_effort": "high" if ds_model == "deepseek-v4-pro" else "none",
                    }
                    if ds_model == "deepseek-flash":
                        payload_ds["response_format"] = {"type": "json_object"}
                        payload_ds["temperature"] = 0
                    resp = await client.post(
                        "https://api.deepseek.com/chat/completions",
                        headers={"Authorization": f"Bearer {deepseek_key}"},
                        json=payload_ds,
                    )
                    resp.raise_for_status()
                    raw_content = resp.json()["choices"][0]["message"]["content"]
                    fence = re.search(r"```(?:json)?\s*([\s\S]*?)```", raw_content)
                    parsed = json.loads(fence.group(1) if fence else raw_content)
                    record_ai_usage("deepseek", "template_reasoning", ok=True)
                    return {
                        "provider": f"DeepSeek ({ds_model})",
                        "action": action,
                        "english": parsed.get("english", base_exp["english"]),
                        "tamil": parsed.get("tamil", base_exp["tamil"]),
                        "potential_issues": parsed.get("potential_issues", base_exp["potential_issues"]),
                    }
                except Exception:
                    record_ai_usage("deepseek", "template_reasoning", ok=False)
            elif prov == "gemini" and gemini_key:
                try:
                    resp = await client.post(
                        f"https://generativelanguage.googleapis.com/v1beta/models/{gem_model}:generateContent",
                        params={"key": gemini_key},
                        json={
                            "contents": [{"parts": [{"text": prompt}]}],
                            "generationConfig": {"responseMimeType": "application/json"},
                        },
                    )
                    resp.raise_for_status()
                    text = resp.json()["candidates"][0]["content"]["parts"][0]["text"]
                    parsed = json.loads(text)
                    record_ai_usage("gemini", "template_reasoning", ok=True)
                    return {
                        "provider": f"Gemini ({gem_model})",
                        "action": action,
                        "english": parsed.get("english", base_exp["english"]),
                        "tamil": parsed.get("tamil", base_exp["tamil"]),
                        "potential_issues": parsed.get("potential_issues", base_exp["potential_issues"]),
                    }
                except Exception:
                    record_ai_usage("gemini", "template_reasoning", ok=False)

    return {
        "provider": "Built-in (Fallback)",
        "action": action,
        "english": base_exp["english"],
        "tamil": base_exp["tamil"],
        "potential_issues": base_exp["potential_issues"],
    }


def validate_safe_formula(expr: str, valid_keys: set[str]) -> tuple[bool, str]:
    """Validate a user/AI formula expression before converting to Excel formula."""
    text = str(expr or "").strip()
    if not text:
        return True, ""
    if not _SAFE_EXPR_RE.match(text):
        return False, "Formula contains unsupported characters."
    for key in _PLACEHOLDER_RE.findall(text):
        if key not in valid_keys:
            return False, f"Unknown column reference '{{{key}}}'."
    stripped = _PLACEHOLDER_RE.sub("", text)
    for ident in re.findall(r"[A-Za-z_]+", stripped):
        if ident.upper() not in _ALLOWED_FUNCS:
            return False, f"Unsupported function or identifier '{ident}'."
    return True, ""


def _resolve_row_formula(
    col: dict[str, Any],
    row_idx: int,
    col_letter_by_key: dict[str, str],
) -> str | None:
    tpl = col.get("formula_template") or "none"
    if tpl == "none":
        return None
    expr = col.get("custom_formula") or SAFE_FORMULA_TEMPLATES.get(tpl, {}).get("expr", "")
    if not expr or tpl == "amount_sum":
        return None

    def _repl(match: re.Match) -> str:
        key = match.group(1)
        letter = col_letter_by_key.get(key)
        return f"{letter}{row_idx}" if letter else "0"

    resolved = _PLACEHOLDER_RE.sub(_repl, expr)
    return f"={resolved}" if not resolved.startswith("=") else resolved


def generate_custom_excel(
    template_spec: dict[str, Any],
    rows_data: list[dict[str, Any]] | None = None,
    project_header: dict[str, Any] | None = None,
) -> BytesIO:
    """Generate a brand-new .xlsx file from template_spec without modifying any reference file."""
    wb = openpyxl.Workbook()
    sheets_cfg = template_spec.get("sheets") or [{"name": "Custom Output", "columns": []}]
    rounding = template_spec.get("rounding") or {}
    default_decimals = int(rounding.get("decimals", 2))
    print_cfg = template_spec.get("print_settings") or {}
    header_title = str(template_spec.get("header_title") or template_spec.get("name") or "Custom Excel Output")
    footer_text = str(template_spec.get("footer_text") or "")

    rows_input = rows_data or []

    for s_idx, sheet_cfg in enumerate(sheets_cfg):
        ws = wb.active if s_idx == 0 else wb.create_sheet()
        ws.title = str(sheet_cfg.get("name") or f"Sheet{s_idx + 1}")[:31]
        columns = sheet_cfg.get("columns") or []
        col_count = max(1, len(columns))
        last_col_letter = get_column_letter(col_count)

        # Page setup
        ws.page_setup.paperSize = ws.PAPERSIZE_A4 if str(print_cfg.get("paper", "A4")).upper() == "A4" else ws.PAPERSIZE_LETTER
        ws.page_setup.orientation = ws.ORIENTATION_LANDSCAPE if str(print_cfg.get("orientation", "")).lower() == "landscape" else ws.ORIENTATION_PORTRAIT
        ws.sheet_properties.pageSetUpPr.fitToPage = True
        ws.page_setup.fitToWidth = 1
        ws.page_setup.fitToHeight = 0

        # Title Row
        ws.merge_cells(f"A1:{last_col_letter}1")
        ws["A1"] = header_title
        ws["A1"].font = Font(name="Calibri", size=13, bold=True, color="0F172A")
        ws["A1"].alignment = Alignment(horizontal="center", vertical="center")
        ws.row_dimensions[1].height = 24

        work_sub = (project_header or {}).get("work_name") or ""
        if work_sub:
            ws.merge_cells(f"A2:{last_col_letter}2")
            ws["A2"] = f"Work: {work_sub}"
            ws["A2"].font = Font(name="Calibri", size=10, italic=True, color="334155")
            ws["A2"].alignment = Alignment(horizontal="center", vertical="center")
            header_row_num = 4
        else:
            header_row_num = 3

        col_letter_by_key = {col.get("key", f"col_{i}"): get_column_letter(i) for i, col in enumerate(columns, start=1)}

        # Column headers
        for idx, col in enumerate(columns, start=1):
            cell = ws.cell(header_row_num, idx, col.get("label") or col.get("key") or f"Col {idx}")
            cell.font = Font(name="Calibri", size=10, bold=True, color="FFFFFF")
            cell.fill = PatternFill("solid", fgColor=col.get("bg_color") or "1E3A8A")
            cell.alignment = Alignment(horizontal=col.get("align") or "center", vertical="center", wrap_text=True)
            cell.border = CELL_BORDER
            ws.column_dimensions[get_column_letter(idx)].width = float(col.get("width") or 16)
        ws.row_dimensions[header_row_num].height = 24

        data_start = header_row_num + 1
        effective_rows = rows_input if rows_input else [{}]

        for r_offset, row_dict in enumerate(effective_rows):
            r_num = data_start + r_offset
            for idx, col in enumerate(columns, start=1):
                key = col.get("key", f"col_{idx}")
                formula_val = _resolve_row_formula(col, r_num, col_letter_by_key)
                raw_val = row_dict.get(key, "")
                if formula_val is not None:
                    val: Any = formula_val
                else:
                    try:
                        if raw_val not in ("", None) and any(k in key for k in ("qty", "quantity", "rate", "amount", "nos", "length", "breadth", "depth", "total", "est", "exec")):
                            dec = int(col.get("decimals", default_decimals))
                            val = round(float(raw_val), dec)
                        else:
                            val = raw_val
                    except (TypeError, ValueError):
                        val = raw_val

                cell = ws.cell(r_num, idx, val)
                cell.font = Font(name="Calibri", size=10, bold=bool(col.get("font_bold")))
                cell.alignment = Alignment(horizontal=col.get("align") or "left", vertical="center", wrap_text=True)
                cell.border = CELL_BORDER
                if col.get("number_format"):
                    cell.number_format = col["number_format"]
                elif formula_val is not None:
                    dec = int(col.get("decimals", default_decimals))
                    cell.number_format = "0" if dec == 0 else ("0." + "0" * dec)

        data_end = data_start + len(effective_rows) - 1
        total_row = data_end + 1
        for idx, col in enumerate(columns, start=1):
            letter = get_column_letter(idx)
            key = col.get("key", "")
            is_sum = col.get("formula_template") in ("rate_qty", "amount_sum", "lbd", "area") or any(k in key for k in ("amount", "total", "qty", "quantity"))
            if idx == 1:
                c = ws.cell(total_row, idx, "TOTAL")
            elif is_sum:
                c = ws.cell(total_row, idx, f"=SUM({letter}{data_start}:{letter}{data_end})")
                dec = int(col.get("decimals", default_decimals))
                c.number_format = "0" if dec == 0 else ("0." + "0" * dec)
            else:
                c = ws.cell(total_row, idx, "")
            c.font = Font(name="Calibri", size=10, bold=True)
            c.fill = PatternFill("solid", fgColor="F1F5F9")
            c.border = CELL_BORDER
            c.alignment = Alignment(horizontal=col.get("align") or "right", vertical="center")

        if footer_text:
            f_row = total_row + 2
            ws.merge_cells(f"A{f_row}:{last_col_letter}{f_row}")
            ws[f"A{f_row}"] = footer_text
            ws[f"A{f_row}"].font = Font(name="Calibri", size=9, italic=True, color="475569")

        if print_cfg.get("print_area"):
            ws.print_area = str(print_cfg["print_area"])

    stream = BytesIO()
    wb.save(stream)
    stream.seek(0)
    return stream


def compare_workbooks(raw_a: bytes, name_a: str, raw_b: bytes, name_b: str) -> dict[str, Any]:
    """Compare two uploaded .xls/.xlsx workbooks on sheets, columns, formulas, and row counts."""
    prof_a = inspect_workbook_deep(raw_a, name_a)
    prof_b = inspect_workbook_deep(raw_b, name_b)

    sheets_a = {s["name"]: s for s in prof_a["sheets"]}
    sheets_b = {s["name"]: s for s in prof_b["sheets"]}
    only_a = [k for k in sheets_a if k not in sheets_b]
    only_b = [k for k in sheets_b if k not in sheets_a]
    common = [k for k in sheets_a if k in sheets_b]

    sheet_diffs = []
    for name in common:
        sa, sb = sheets_a[name], sheets_b[name]
        cols_a = [c["label"] for c in sa.get("detected_columns", [])]
        cols_b = [c["label"] for c in sb.get("detected_columns", [])]
        sheet_diffs.append({
            "sheet": name,
            "rows_a": sa["rows"],
            "rows_b": sb["rows"],
            "formulas_a": sa["formula_count"],
            "formulas_b": sb["formula_count"],
            "columns_added_in_b": [c for c in cols_b if c not in cols_a],
            "columns_missing_in_b": [c for c in cols_a if c not in cols_b],
        })

    return {
        "file_a": name_a,
        "file_b": name_b,
        "only_in_a": only_a,
        "only_in_b": only_b,
        "common_sheets": sheet_diffs,
        "summary": (
            f"Compared '{name_a}' ({len(sheets_a)} sheets) vs '{name_b}' ({len(sheets_b)} sheets). "
            f"Only in A: {only_a or 'None'}. Only in B: {only_b or 'None'}."
        ),
    }


def parse_external_ai_mapping(raw_text: str, current_template: dict[str, Any] | None = None) -> dict[str, Any]:
    """Parse user-approved JSON or structured text from an external AI session (e.g. Gemini website)."""
    text = (raw_text or "").strip()
    if not text:
        raise ValueError("Paste JSON or structured explanation from Gemini first.")

    # Extract fenced JSON block if present
    fence = re.search(r"```(?:json)?\s*([\s\S]*?)```", text)
    candidate = fence.group(1).strip() if fence else text

    parsed: dict[str, Any] | None = None
    try:
        obj = json.loads(candidate)
        if isinstance(obj, dict):
            parsed = obj
    except ValueError:
        parsed = None

    base = json.loads(json.dumps(current_template)) if current_template else {
        "id": f"tpl_{uuid.uuid4().hex[:8]}",
        "name": "Imported AI Template",
        "workbook_type": "Custom Excel",
        "header_title": "Imported AI Excel Output",
        "footer_text": "",
        "rounding": {"decimals": 2, "mode": "round"},
        "print_settings": {"paper": "A4", "orientation": "portrait", "print_area": ""},
        "sheets": [{"name": "Output", "columns": []}],
    }

    changes: list[str] = []
    if parsed:
        if parsed.get("name"):
            base["name"] = str(parsed["name"])
            changes.append(f"Template name -> {base['name']}")
        if parsed.get("header_title"):
            base["header_title"] = str(parsed["header_title"])
            changes.append(f"Header title -> {base['header_title']}")
        if isinstance(parsed.get("columns"), list) and parsed["columns"]:
            new_cols = []
            for idx, c in enumerate(parsed["columns"], start=1):
                if isinstance(c, str):
                    new_cols.append({
                        "key": _normalize_key(c, idx), "label": c, "align": "left",
                        "width": 16, "number_format": "0.00", "decimals": 2,
                        "formula_template": "none", "custom_formula": "", "font_bold": False,
                    })
                elif isinstance(c, dict):
                    label = str(c.get("label") or c.get("name") or f"Col {idx}")
                    key = str(c.get("key") or _normalize_key(label, idx))
                    tpl = str(c.get("formula_template") or "none")
                    if tpl not in SAFE_FORMULA_TEMPLATES:
                        tpl = "none"
                    new_cols.append({
                        "key": key,
                        "label": label,
                        "align": c.get("align") if c.get("align") in ("left", "center", "right") else "left",
                        "width": float(c.get("width", 16)),
                        "number_format": str(c.get("number_format") or "0.00"),
                        "decimals": int(c.get("decimals", 2)),
                        "formula_template": tpl,
                        "custom_formula": str(c.get("custom_formula") or ""),
                        "font_bold": bool(c.get("font_bold", False)),
                    })
            base["sheets"][0]["columns"] = new_cols
            changes.append(f"Replaced columns with {len(new_cols)} AI-mapped column(s)")
    else:
        # Plain text fallback: extract comma/pipe/bullet column names if mentioned
        lines = [ln.strip("-*• \t") for ln in text.splitlines() if ln.strip()]
        if not lines:
            raise ValueError("Could not parse structured mapping from text.")
        cols = []
        for idx, ln in enumerate(lines[:15], start=1):
            label = ln.split(":", 1)[0].strip()[:60]
            if label:
                cols.append({
                    "key": _normalize_key(label, idx), "label": label, "align": "left",
                    "width": 16, "number_format": "0.00", "decimals": 2,
                    "formula_template": "none", "custom_formula": "", "font_bold": False,
                })
        if cols:
            base["sheets"][0]["columns"] = cols
            changes.append(f"Parsed {len(cols)} column(s) from structured text")

    return {"preview_template": base, "changes": changes, "requires_approval": True}


# --- Saved Templates Store ---
def _read_saved_templates() -> list[dict[str, Any]]:
    if not SAVED_TEMPLATES_PATH.exists():
        return []
    try:
        data = json.loads(SAVED_TEMPLATES_PATH.read_text(encoding="utf-8"))
        return data if isinstance(data, list) else []
    except (OSError, ValueError):
        return []


def _write_saved_templates(items: list[dict[str, Any]]) -> None:
    SAVED_TEMPLATES_PATH.write_text(json.dumps(items, indent=2, ensure_ascii=False), encoding="utf-8")


def list_saved_templates() -> list[dict[str, Any]]:
    return _read_saved_templates()


def save_user_template(tpl: dict[str, Any]) -> dict[str, Any]:
    items = _read_saved_templates()
    tpl_id = str(tpl.get("id") or f"tpl_{uuid.uuid4().hex[:8]}")
    record = {**tpl, "id": tpl_id, "updated_at": datetime.now().isoformat(timespec="seconds")}
    idx = next((i for i, x in enumerate(items) if x.get("id") == tpl_id), -1)
    if idx >= 0:
        items[idx] = record
    else:
        items.insert(0, record)
    _write_saved_templates(items)
    return record


def duplicate_user_template(tpl_id: str) -> dict[str, Any] | None:
    items = _read_saved_templates()
    orig = next((x for x in items if x.get("id") == tpl_id), None)
    if not orig:
        return None
    copy = json.loads(json.dumps(orig))
    copy["id"] = f"tpl_{uuid.uuid4().hex[:8]}"
    copy["name"] = f"{orig.get('name', 'Template')} (Copy)"
    copy["updated_at"] = datetime.now().isoformat(timespec="seconds")
    items.insert(0, copy)
    _write_saved_templates(items)
    return copy


def delete_user_template(tpl_id: str) -> bool:
    items = _read_saved_templates()
    new_items = [x for x in items if x.get("id") != tpl_id]
    if len(new_items) == len(items):
        return False
    _write_saved_templates(new_items)
    return True


def get_reference_samples() -> list[dict[str, Any]]:
    """Return known reference workbooks in the workspace for one-click Studio inspection."""
    candidates = [
        ("karattankadu_bill", "Karattankadu Bill Form", PROJECT_ROOT / "Karattankadu_Bill_Form_V11.xlsx"),
        ("hospital_repair", "Hospital Repair (EMC)", PROJECT_ROOT / "481) EMC gandhiji road hospital repair 31.08.2026.xlsx"),
        ("pds_shop", "Veerappampalayam PDS Shop", PROJECT_ROOT / "reference sample,Veerappampalayam PDS Shop working sheet.xlsx"),
    ]
    out = []
    for sid, label, path in candidates:
        if path.exists():
            out.append({"id": sid, "label": label, "filename": path.name, "path": str(path)})
    return out
