"""Multi-provider Civil M-Book Voice and Text Command Agent.
 Supports DeepSeek API (deepseek-flash), Gemini API (gemini-2.5-flash),
and an intelligent offline rule-based parser for zero-connectivity site use.
"""
from __future__ import annotations

import json
import os
import re
from typing import Any
import httpx
from http_client import make_async_client
from measurement_calc import calculate_measurement
from ai_router import check_ai_quota, get_ai_config, record_ai_usage


SYSTEM_PROMPT = """You are Chitti, the user's friendly Tamil/English M-Book companion. Map a spoken or typed civil M-Book instruction into a JSON action for a user interface. For a general question about the current project, respond with action=reply and a short message grounded in the supplied context.
Never invent measurements, item/page/row targets, or infer unclear digits. Do not return prose.
Return JSON with keys:
  action: string (one of update_field, add_row, add_rows_batch, set_specification, set_rate, set_note_total, delete_row, toggle_df, search, undo, redo, export_excel, customize_format, add_custom_column, remove_custom_column, set_custom_value, reply, no_action)
  message: string or null (for reply)
  item_no: integer or null
  page_name: string or null (e.g. "Page 1")
  row_index: integer or null (1-based row number within the page)
  target_description: string or null
  field: string or null (one of description, nos_1, nos_2, length, breadth, depth, depth_text)
  value: string or number or null
  description: string or null
  nos_1: number or null
  nos_2: number or null
  length: number or null
  breadth: number or null
  depth_text: string or null
  confidence: float between 0.0 and 1.0
  clarification: string or null

Rules:
- For edits to an existing row, match spoken description if it uniquely identifies a row in context.
- For numeric values preserve decimal points exactly.
- Use Tamil text unchanged for descriptions or specifications.
- If unclear or target not found, set action="no_action", confidence=0.0 and provide clarification in Tamil."""


def parse_offline_command(transcript: str, context: dict | None = None) -> dict[str, Any]:
    """Resilient offline heuristic parser for common Tamil and English voice commands."""
    text = transcript.strip().lower()
    
    # 0. Multi-measurement batch detection (separated by ';' or newline or 'மற்றும்')
    if ";" in transcript or "\n" in transcript or " மற்றும் " in transcript:
        parts = [p.strip() for p in re.split(r"[;\n]+|\s+மற்றும்\s+", transcript) if p.strip()]
        if len(parts) >= 2:
            batch_rows = []
            invalid_parts = []
            for part in parts:
                sub = parse_offline_command(part, context=context)
                if sub.get("action") == "add_row" and (
                    sub.get("length") is not None or sub.get("breadth") is not None or sub.get("depth") is not None
                ):
                    batch_rows.append(sub)
                else:
                    invalid_parts.append(part)
            if invalid_parts:
                return {
                    "action": "no_action",
                    "confidence": 0.4,
                    "clarification": f"Cannot mix or import invalid command(s): {', '.join(invalid_parts)}. Please confirm each measurement clearly.",
                }
            if len(batch_rows) >= 2:
                return {
                    "action": "add_rows_batch",
                    "rows": batch_rows,
                    "requires_preview": True,
                    "confidence": 0.91,
                    "clarification": None,
                    "voice_feedback": f"{len(batch_rows)} அளவீட்டு வரிகள் முன்மொழியப்பட்டுள்ளன. சரிபார்த்து Approve செய்யவும்.",
                }

    # 1. System Actions
    # Check Output Format Customization BEFORE export_excel, but do NOT hijack add/remove single column
    is_single_col_cmd = any(w in text for w in ["add column", "new column", "remove column", "delete column", "காலம் சேர்", "காலம் நீக்கு"])
    fmt_match = re.search(r"(?:output\s*format|format|columns?|ஃபார்மட்)\s*[:\-]\s*(.+)", transcript, flags=re.IGNORECASE)
    if not is_single_col_cmd and fmt_match and any(k in text for k in ["format", "columns", "ஃபார்மட்", "customize"]):
        raw_cols = fmt_match.group(1).strip()
        cols = [c.strip() for c in re.split(r"[,|\n]+", raw_cols) if c.strip()]
        if cols:
            return {
                "action": "customize_format",
                "columns": cols,
                "confidence": 0.95,
                "clarification": None,
                "voice_feedback": f"அவுட்புட் ஃபார்மட் மாற்றப்பட்டது: {', '.join(cols)}"
            }

    if any(w in text for w in ["undo", "மீட்டமை", "முந்தைய", "பின் செல்"]):
        return {"action": "undo", "confidence": 0.99, "clarification": None}
    if any(w in text for w in ["redo", "மீண்டும் செய்", "அடுத்த"]):
        return {"action": "redo", "confidence": 0.99, "clarification": None}
    if any(w in text for w in ["export", "excel", "எக்ஸெல்", "பதிவிறக்கு", "டவுன்லோட்", "download"]):
        return {"action": "export_excel", "confidence": 0.99, "clarification": None}
    if any(w in text for w in ["whatsapp", "வாட்ஸ்அப்", "வாட்ஸப்", "share", "ஷேர்"]):
        m = re.search(r"(?:to|க்கு|அனுப்பு)\s*([a-zA-Z0-9_\u0B80-\u0BFF\s]+)", text)
        recip = m.group(1).strip() if m else ""
        recip = re.sub(r"(?:whatsapp|வாட்ஸ்அப்|ஷேர்|share|send|அனுப்பு)", "", recip, flags=re.IGNORECASE).strip()
        return {
            "action": "share_whatsapp",
            "recipient": recip or None,
            "confidence": 0.96,
            "clarification": None,
            "voice_feedback": f"{recip + ' அவர்களுக்கு ' if recip else ''}WhatsApp பகிர்வு தயாராகிறது."
        }

    # 2. Search & SOR Rate Lookup
    rate_lookup_match = re.search(r"(.+?)\s*(?:விலை\s*என்ன|ரேட்\s*என்ன|ரேட்\s*எவ்வளவு|rate\s*என்ன)", text)
    if not rate_lookup_match:
        rate_lookup_match = re.search(r"(?:rate\s+of|rate\s+for|what\s+is\s+the\s+rate\s+of)\s*(.+)", text)
    if rate_lookup_match or any(w in text for w in ["sor rate", "schedule rate"]):
        q = rate_lookup_match.group(1).strip() if rate_lookup_match else text
        q = re.sub(r"(?:rate\s+of|rate\s+for|விலை\s*என்ன|ரேட்\s*என்ன|ரேட்\s*எவ்வளவு|rate|ரேட்|[?])", "", q).strip()
        return {
            "action": "lookup_rate",
            "query": q,
            "confidence": 0.95,
            "clarification": None,
            "voice_feedback": f"அரசு SOR விலைப்பட்டியலில் '{q}' சரிபார்க்கப்படுகிறது."
        }

    search_match = re.search(r"(?:search|find|தேடு|கண்டுபிடி)\s+(.+)", text)
    if search_match:
        query = search_match.group(1).strip()
        return {"action": "search", "value": query, "description": query, "confidence": 0.95, "clarification": None}

    # 3. Custom Columns
    add_col = re.search(r"(?:add\s+column|புது\s+காலம்|சேர்\s+காலம்)\s+([a-zA-Z0-9_\u0B80-\u0BFF\s]+)", text)
    if add_col:
        col_name = add_col.group(1).strip()
        return {"action": "add_custom_column", "value": col_name, "description": col_name, "confidence": 0.95, "clarification": None}

    rem_col = re.search(r"(?:remove\s+column|delete\s+column|நீக்கு\s+காலம்)\s+([a-zA-Z0-9_\u0B80-\u0BFF\s]+)", text)
    if rem_col:
        col_name = rem_col.group(1).strip()
        return {"action": "remove_custom_column", "value": col_name, "description": col_name, "confidence": 0.95, "clarification": None}

    # 4. Item / Page / Row Target Extraction (context-aware fallback)
    ctx = context or {}
    item_m = re.search(r"(?:item|ஐட்டம்|பொருள்)\s*(\d+)", text)
    item_no = int(item_m.group(1)) if item_m else (ctx.get("active_item_no") if "item" not in text else None)

    page_m = re.search(r"(?:page|பக்கம்)\s*(\d+)", text)
    page_name = f"Page {page_m.group(1)}" if page_m else ctx.get("active_page_name")

    row_m = re.search(r"(?:row|வரி)\s*(\d+)", text)
    row_index = int(row_m.group(1)) if row_m else None

    # 5. Rate Update
    rate_m = re.search(r"(?:rate|ரேட்|விலை)\s*(?:=|is|to|ஆக)?\s*(\d+(?:\.\d+)?)", text)
    if rate_m and item_no:
        return {"action": "set_rate", "item_no": item_no, "value": float(rate_m.group(1)), "confidence": 0.95, "clarification": None}

    # 6. Note Total Update
    total_m = re.search(r"(?:note\s*total|நோட்\s*டோட்டல்|மொத்தம்)\s*(?:=|is|to|ஆக)?\s*(\d+(?:\.\d+)?)", text)
    if total_m:
        return {"action": "set_note_total", "item_no": item_no or 1, "page_name": page_name or "Page 1", "value": float(total_m.group(1)), "confidence": 0.95, "clarification": None}

    # 7. Deduction / Toggle D/F
    if any(w in text for w in ["d/f", "deduction", "கழிவு", "மைனஸ்"]):
        if row_index:
            return {"action": "toggle_df", "item_no": item_no, "page_name": page_name, "row_index": row_index, "confidence": 0.92, "clarification": None}

    # 8. Delete Row
    if any(w in text for w in ["delete row", "வரி நீக்கு", "remove row", "டெலீட்"]):
        if row_index:
            return {"action": "delete_row", "item_no": item_no, "page_name": page_name, "row_index": row_index, "confidence": 0.92, "clarification": None}

    # 9. Update Specific Field (Length, Breadth, Depth, Nos)
    field_match = None
    for f_name in ["length", "breadth", "depth", "நீளம்", "அகலம்", "உயரம்", "ஆழம்", "nos", "எண்ணிக்கை"]:
        if f_name in text:
            field_match = f_name
            break

    if field_match and row_index:
        val_m = re.search(r"(\d+(?:\.\d+)?|\([0-9.+/*()-]+\))", text[text.find(field_match):])
        val = val_m.group(1) if val_m else None
        
        target_f = "length"
        if field_match in ["breadth", "அகலம்"]: target_f = "breadth"
        elif field_match in ["depth", "உயரம்", "ஆழம்"]: target_f = "depth"
        elif field_match in ["nos", "எண்ணிக்கை"]: target_f = "nos_1"
        
        return {
            "action": "update_field",
            "item_no": item_no,
            "page_name": page_name,
            "row_index": row_index,
            "field": target_f,
            "value": val,
            "confidence": 0.90,
            "clarification": None
        }

    # 10. Add New Measurement Row (supports named L/B/D/Nos and positional numbers)
    if any(w in text for w in ["add", "சேர்", "போடு", "புதிய வரி", "into", "x", "பெருக்கல்", "length", "breadth", "depth"]):
        l_m = re.search(r"(?:length|நீளம்|l)\s*[:=]?\s*(\d+(?:\.\d+)?)", text)
        b_m = re.search(r"(?:breadth|width|அகலம்|b)\s*[:=]?\s*(\d+(?:\.\d+)?)", text)
        d_m = re.search(r"(?:depth|height|ஆழம்|உயரம்|d)\s*[:=]?\s*(\d+(?:\.\d+)?)", text)
        n_m = re.search(r"(?:nos|no|எண்ணிக்கை)\s*[:=]?\s*(\d+(?:\.\d+)?)", text)

        n1, n2, l, b, d = 1, 1, None, None, None
        if l_m or b_m or d_m or n_m:
            n1 = float(n_m.group(1)) if n_m else 1
            l = float(l_m.group(1)) if l_m else None
            b = float(b_m.group(1)) if b_m else None
            d = float(d_m.group(1)) if d_m else None
        else:
            nums = re.findall(r"(\d+(?:\.\d+)?|\([0-9.+/*()-]+\))", text)
            num_floats = []
            for x in nums:
                if x.isdigit() or "." in x:
                    num_floats.append(float(x) if "." in x else int(x))
                else:
                    num_floats.append(x)
            if len(num_floats) == 1:
                l = num_floats[0]
            elif len(num_floats) == 2:
                l, b = num_floats[0], num_floats[1]
            elif len(num_floats) == 3:
                n1, l, d = num_floats[0], num_floats[1], num_floats[2]
            elif len(num_floats) >= 4:
                n1, n2, l = num_floats[0], num_floats[1], num_floats[2]
                if len(num_floats) == 4:
                    b = num_floats[3]
                else:
                    b, d = num_floats[3], num_floats[4]

        if any(w in text for w in ["d/f", "deduction", "கழிவு"]) and isinstance(n1, (int, float)) and n1 > 0:
            n1 = -n1

        clean_desc = re.sub(
            r"(?:item|ஐட்டம்|பொருள்|page|பக்கம்|add|சேர்|போடு|length|breadth|width|depth|height|nos|no|நீளம்|அகலம்|ஆழம்|உயரம்|into|x|in|for|-ல்|\d+(?:\.\d+)?|\([0-9.+/*()-]+\))",
            "",
            transcript,
            flags=re.IGNORECASE,
        ).strip(" ,:-")
        if not clean_desc:
            clean_desc = "Measurement Row"

        return {
            "action": "add_row",
            "item_no": item_no or 1,
            "page_name": page_name or "Page 1",
            "description": clean_desc,
            "nos_1": n1,
            "nos_2": n2,
            "length": l,
            "breadth": b,
            "depth": d,
            "depth_text": str(d) if d is not None else None,
            "confidence": 0.92,
            "clarification": None,
        }

    return {
        "action": "no_action",
        "confidence": 0.0,
        "clarification": "தயவுசெய்து கட்டளையை தெளிவாகக் கூறவும் (எ.கா: 'Item 1 Page 3 Beam side நீளம் 15')."
    }


async def parse_deepseek_command(transcript: str, context: dict, api_key: str, model: str = "deepseek-flash") -> dict[str, Any]:
    """Call DeepSeek Flash for reasoning and JSON action generation."""
    context_json = json.dumps(context, ensure_ascii=False)[:30000]
    user_prompt = f"Spoken instruction: {transcript}\nCurrent visible project context (JSON): {context_json}"
    
    payload = {
        "model": model,
        "messages": [
            {"role": "system", "content": SYSTEM_PROMPT},
            {"role": "user", "content": user_prompt}
        ],
        "response_format": {"type": "json_object"},
        "temperature": 0.0,
        "max_tokens": 800
    }
    
    async with make_async_client(timeout=30) as client:
        resp = await client.post(
            "https://api.deepseek.com/chat/completions",
            headers={"Authorization": f"Bearer {api_key}", "Content-Type": "application/json"},
            json=payload
        )
        resp.raise_for_status()
        body = resp.json()
        content = body["choices"][0]["message"]["content"]
        return json.loads(content)


async def parse_gemini_command(transcript: str, context: dict, api_key: str, model: str = "gemini-2.5-flash") -> dict[str, Any]:
    """Call Gemini 2.5 Flash API with response schema for structured action generation."""
    context_json = json.dumps(context, ensure_ascii=False)[:30000]
    prompt = f"{SYSTEM_PROMPT}\n\nSpoken instruction: {transcript}\nCurrent project context: {context_json}"
    
    schema = {
        "type": "object",
        "properties": {
            "action": {
                "type": "string",
                "enum": ["update_field", "add_row", "add_rows_batch", "set_specification", "set_rate", "set_note_total",
                         "delete_row", "toggle_df", "search", "undo", "redo", "export_excel", "customize_format",
                         "add_custom_column", "remove_custom_column", "set_custom_value", "reply", "no_action"]
            },
            "item_no": {"type": ["integer", "null"]},
            "page_name": {"type": ["string", "null"]},
            "row_index": {"type": ["integer", "null"]},
            "target_description": {"type": ["string", "null"]},
            "field": {"type": ["string", "null"]},
            "value": {"type": ["string", "number", "null"]},
            "description": {"type": ["string", "null"]},
            "nos_1": {"type": ["number", "null"]},
            "nos_2": {"type": ["number", "null"]},
            "length": {"type": ["number", "null"]},
            "breadth": {"type": ["number", "null"]},
            "depth_text": {"type": ["string", "null"]},
            "columns": {"type": "array", "items": {"type": "string"}},
            "confidence": {"type": "number"},
            "clarification": {"type": ["string", "null"]},
            "message": {"type": ["string", "null"]}
        },
        "required": ["action", "confidence"]
    }
    
    payload = {
        "contents": [{"parts": [{"text": prompt}]}],
        "generationConfig": {
            "response_mime_type": "application/json",
            "response_schema": schema,
            "temperature": 0.0
        }
    }
    
    url = f"https://generativelanguage.googleapis.com/v1beta/models/{model}:generateContent"
    async with make_async_client(timeout=30) as client:
        resp = await client.post(url, params={"key": api_key}, json=payload)
        resp.raise_for_status()
        body = resp.json()
        content = body["candidates"][0]["content"]["parts"][0]["text"]
        return json.loads(content)


async def execute_voice_command(
    transcript: str,
    context: dict,
    preferred_provider: str | None = None,
    preferred_model: str | None = None,
    deepseek_key_override: str = "",
    gemini_key_override: str = "",
) -> dict[str, Any]:
    """Execute voice command with automatic fallback cascade: DeepSeek -> Gemini -> Offline."""
    cfg = get_ai_config()
    deepseek_key = (deepseek_key_override or os.getenv("DEEPSEEK_API_KEY") or "").strip()
    gemini_key = (gemini_key_override or os.getenv("GEMINI_API_KEY") or "").strip()
    reasoning_pref = (preferred_provider or cfg["reasoning_provider"] or "deepseek").lower()

    agent_used = "offline"
    command = None
    quota_ok, _ = check_ai_quota()

    if reasoning_pref in ("builtin", "local", "offline", "local_backend"):
        # Local Backend: explicitly no external AI call, even if server env keys exist.
        provider_order = []
    else:
        provider_order = [reasoning_pref] if reasoning_pref in ("deepseek", "gemini") else ["deepseek", "gemini"]
    if quota_ok:
        for prov in provider_order:
            if prov == "deepseek" and deepseek_key:
                try:
                    model = preferred_model if (preferred_model or "").startswith("deepseek") else "deepseek-flash"
                    command = await parse_deepseek_command(transcript, context, deepseek_key, model=model)
                    agent_used = "DeepSeek (Reasoning)"
                    record_ai_usage("deepseek", "reasoning_command", ok=True)
                    break
                except httpx.HTTPStatusError as exc:
                    record_ai_usage("deepseek", "reasoning_command", ok=False, quota_exceeded=(exc.response.status_code == 429))
                    command = None
                except Exception:
                    record_ai_usage("deepseek", "reasoning_command", ok=False)
                    command = None
            elif prov == "gemini" and gemini_key:
                try:
                    model = preferred_model if (preferred_model or "").startswith("gemini-") else "gemini-2.5-flash"
                    command = await parse_gemini_command(transcript, context, gemini_key, model=model)
                    agent_used = "Gemini (2.5 Flash)"
                    record_ai_usage("gemini", "reasoning_command", ok=True)
                    break
                except httpx.HTTPStatusError as exc:
                    record_ai_usage("gemini", "reasoning_command", ok=False, quota_exceeded=(exc.response.status_code == 429))
                    command = None
                except Exception:
                    record_ai_usage("gemini", "reasoning_command", ok=False)
                    command = None

    # 3. Resilient Offline Heuristic Engine (Always guaranteed to work!)
    if not command:
        command = parse_offline_command(transcript, context)
        agent_used = "Offline Built-in"
        record_ai_usage("built_in", "reasoning_command", ok=True)

    allowed_actions = {
        "update_field", "add_row", "add_rows_batch", "set_specification", "set_rate", "set_note_total",
        "delete_row", "toggle_df", "search", "undo", "redo", "export_excel", "customize_format", "share_whatsapp",
        "add_custom_column", "remove_custom_column", "set_custom_value", "reply", "no_action"
    }
    if command.get("action") not in allowed_actions:
        command["action"] = "no_action"
        
    command["confidence"] = max(0.0, min(1.0, float(command.get("confidence", 0.85))))
    command["agent_used"] = agent_used
    
    # Generate natural voice reply in Tamil
    action = command.get("action")
    if action == "add_row":
        ft = "deduction" if (isinstance(command.get("nos_1"), (int, float)) and command["nos_1"] < 0) else (
            "volume" if command.get("depth") is not None else ("area" if command.get("breadth") is not None else "running_metre")
        )
        calc = calculate_measurement(
            ft,
            nos_1=command.get("nos_1"),
            nos_2=command.get("nos_2"),
            length=command.get("length"),
            breadth=command.get("breadth"),
            depth=command.get("depth"),
        )
        if calc.get("ok"):
            command["calculated_qty"] = calc["quantity"]
            command["formula_type"] = calc["formula_type"]
            command["unit_hint"] = calc["unit_hint"]
        command["voice_feedback"] = f"அளவீடு {command.get('description', '')} சேர்க்கப்பட்டது."
    elif action == "add_rows_batch":
        command["voice_feedback"] = f"{len(command.get('rows') or [])} அளவீட்டு வரிகள் முன்மொழியப்பட்டுள்ளன."
    elif action == "update_field":
        command["voice_feedback"] = f"{command.get('field', '')} {command.get('value', '')} ஆக மாற்றப்பட்டது."
    elif action == "toggle_df":
        command["voice_feedback"] = "கழிவு வரிசை மாற்றப்பட்டது."
    elif action == "export_excel":
        command["voice_feedback"] = "அரசு எக்ஸெல் கோப்பு தயாராகிறது."
    elif action == "undo":
        command["voice_feedback"] = "முந்தைய நிலை மீட்டமைக்கப்பட்டது."
    elif action == "search":
        command["voice_feedback"] = f"{command.get('value', '')} தேடப்படுகிறது."
    else:
        command["voice_feedback"] = command.get("clarification") or "வேலை முடிந்தது."
        
    return command
