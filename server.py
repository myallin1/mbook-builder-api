import json
import base64
import hmac
import os
import tempfile
import time
from collections import defaultdict, deque
from pathlib import Path
from datetime import datetime
from fastapi import FastAPI, HTTPException, Body, UploadFile, File, Form, Request
from fastapi.responses import StreamingResponse, FileResponse, JSONResponse
from fastapi.staticfiles import StaticFiles
from fastapi.middleware.cors import CORSMiddleware
import httpx
from PIL import Image, ImageOps, ImageEnhance, ImageFilter
from io import BytesIO
from zipfile import BadZipFile

from excel_engine import MBookExcelEngine
from template_analyzer import analyze_workbook_bytes
from command_agent import execute_voice_command
from bill_reconciler import reconcile_workbooks, recalculate_xlsx_com, get_excel_engine_status
from audit_engine import audit_workbook
from bill_builder import build_bill_package
from template_studio import (
    SAFE_FORMULA_TEMPLATES,
    compare_workbooks,
    delete_user_template,
    duplicate_user_template,
    explain_workbook_with_ai,
    generate_custom_excel,
    get_reference_samples,
    inspect_workbook_deep,
    list_saved_templates,
    parse_external_ai_mapping,
    save_user_template,
    validate_safe_formula,
)

app = FastAPI(
    title="Civil M-Book & Working Sheet Generator API",
    description="Backend API for Mobile/Web apps to generate official Erode Municipal Corporation / PWD measurement sheets.",
    version="1.0.0"
)

_DEFAULT_ORIGINS = "https://m-book-builder.web.app,https://m-book-builder.firebaseapp.com,http://127.0.0.1:8000,http://localhost:8000"
ALLOWED_ORIGINS = [
    o.strip() for o in os.getenv("MBOOK_ALLOWED_ORIGINS", _DEFAULT_ORIGINS).split(",") if o.strip()
]
RATE_LIMIT_PER_MIN = max(10, int(os.getenv("MBOOK_RATE_LIMIT_PER_MIN", "60")))
MAX_UPLOAD_BYTES = 40 * 1024 * 1024
MAX_JSON_BODY_BYTES = 10 * 1024 * 1024
_RATE_BUCKETS: dict[str, deque[float]] = defaultdict(deque)


async def _read_upload_limited(upload: UploadFile, max_bytes: int = MAX_UPLOAD_BYTES, label: str = "File") -> bytes:
    """Read an uploaded file in chunks and reject payloads exceeding max_bytes with HTTP 413."""
    chunks: list[bytes] = []
    total = 0
    while True:
        chunk = await upload.read(1024 * 1024)
        if not chunk:
            break
        total += len(chunk)
        if total > max_bytes:
            raise HTTPException(status_code=413, detail=f"{label} must be smaller than {max_bytes // (1024 * 1024)} MB")
        chunks.append(chunk)
    return b"".join(chunks)

app.add_middleware(
    CORSMiddleware,
    allow_origins=ALLOWED_ORIGINS,
    allow_credentials=False,
    allow_methods=["GET", "POST", "DELETE", "OPTIONS"],
    allow_headers=["Content-Type", "Authorization", "X-API-Key"],
    expose_headers=["Content-Disposition", "X-Reconcile-Summary", "X-Bill-Validation"],
)


@app.middleware("http")
async def security_and_rate_limit_middleware(request: Request, call_next):
    path = request.url.path
    if request.method != "OPTIONS" and path.startswith("/api/v1/") and path != "/api/v1/health":
        require_auth = os.getenv("MBOOK_REQUIRE_AUTH", "").strip().lower() in ("1", "true", "yes")
        expected_token = os.getenv("MBOOK_API_TOKEN", "").strip()
        if require_auth and not expected_token:
            return JSONResponse(status_code=503, content={"detail": "Server authentication is required but MBOOK_API_TOKEN is not configured"})
        if expected_token:
            auth_hdr = request.headers.get("Authorization", "")
            bearer = auth_hdr[7:].strip() if auth_hdr.lower().startswith("bearer ") else ""
            api_key = request.headers.get("X-API-Key", "").strip()
            provided = bearer or api_key
            if not provided or not hmac.compare_digest(provided, expected_token):
                return JSONResponse(status_code=401, content={"detail": "Valid API authentication token required"})

        content_type = (request.headers.get("content-type") or "").lower()
        content_len = request.headers.get("content-length")
        max_allowed = (50 * 1024 * 1024) if "multipart/form-data" in content_type else MAX_JSON_BODY_BYTES
        if content_len and content_len.isdigit():
            if int(content_len) > max_allowed:
                return JSONResponse(status_code=413, content={"detail": "Request payload exceeds size limit"})
        elif request.method in ("POST", "PUT", "PATCH") and "multipart/form-data" not in content_type:
            # Streaming size protection when Content-Length header is omitted
            body_chunks: list[bytes] = []
            body_total = 0
            async for chunk in request.stream():
                body_total += len(chunk)
                if body_total > MAX_JSON_BODY_BYTES:
                    return JSONResponse(status_code=413, content={"detail": "Streaming request body exceeds 10 MB limit"})
                body_chunks.append(chunk)
            request._body = b"".join(body_chunks)

        client_ip = (request.client.host if request.client else None) or "unknown"
        now = time.monotonic()
        bucket = _RATE_BUCKETS[client_ip]
        while bucket and (now - bucket[0]) > 60.0:
            bucket.popleft()
        if len(bucket) >= RATE_LIMIT_PER_MIN:
            return JSONResponse(
                status_code=429,
                headers={"Retry-After": "60"},
                content={"detail": "Rate limit exceeded. Try again in a minute."},
            )
        bucket.append(now)

    return await call_next(request)

engine = MBookExcelEngine()
BASE_DIR = Path(__file__).parent
SAMPLE_PATH = BASE_DIR / "sample_project.json"
STATIC_DIR = BASE_DIR / "static"

app.mount("/static", StaticFiles(directory=str(STATIC_DIR)), name="static")


@app.get("/", response_class=FileResponse)
def index():
    """Serves the interactive Web Application Demo."""
    html_file = STATIC_DIR / "index.html"
    return FileResponse(str(html_file))


@app.get("/api/v1/sample-project")
def get_sample_project():
    """Returns the full 15-item JSON template matching Veerappampalayam PDS Shop."""
    if not SAMPLE_PATH.exists():
        raise HTTPException(status_code=404, detail="Sample JSON not found")
    with open(SAMPLE_PATH, "r", encoding="utf-8") as f:
        return json.load(f)


@app.get("/api/v1/health")
def health():
    gemini_ok = bool(os.getenv("GEMINI_API_KEY"))
    deepseek_ok = bool(os.getenv("DEEPSEEK_API_KEY"))
    active_agent = "DeepSeek Flash" if deepseek_ok else ("Gemini (2.5 Flash)" if gemini_ok else "Built-in")
    excel_status = get_excel_engine_status()
    return {
        "status": "ok",
        "service": "mbook",
        "gemini_configured": gemini_ok,
        "deepseek_configured": deepseek_ok,
        "active_agent": active_agent,
        "excel_engine": excel_status,
        "api": {
            "status": "ok",
            "auth_required": bool(os.getenv("MBOOK_API_TOKEN", "").strip()),
            "rate_limit_per_min": RATE_LIMIT_PER_MIN,
            "cors_origins": ALLOWED_ORIGINS,
        },
        "ai": {
            "gemini_configured": gemini_ok,
            "deepseek_configured": deepseek_ok,
            "active_agent": active_agent,
        },
    }


@app.get("/api/v1/sor-rates")
def get_sor_rates(query: str = ""):
    """Returns official Erode PWD Schedule of Rates (SOR) civil items filtered by query."""
    sor_path = BASE_DIR / "erode_sor_rates.json"
    if not sor_path.exists():
        return {"items": []}
    try:
        with open(sor_path, "r", encoding="utf-8") as f:
            items = json.load(f)
        if query.strip():
            q = query.strip().lower()
            items = [it for it in items if q in it.get("description", "").lower() or q in it.get("code", "").lower()]
        return {"items": items[:50], "total": len(items)}
    except Exception as exc:
        raise HTTPException(status_code=500, detail=str(exc))


@app.get("/api/v1/templates")
def get_template_catalog():
    """Return concise summaries for the workbook profiles already in this project."""
    catalog = [
        ("hospital", "Hospital Repair", "profiles_hospital.json"),
        ("pds", "PDS Shop", "profiles_pds.json"),
        ("sor", "Schedule of Rates", "profiles_sor.json"),
    ]
    results = []
    for template_id, label, filename in catalog:
        path = BASE_DIR / filename
        if not path.exists():
            continue
        try:
            profile = json.loads(path.read_text(encoding="utf-8"))
            sheets = []
            for sheet in profile.get("sheets", []):
                formulas = sheet.get("formulas", [])
                sheets.append({
                    "name": sheet.get("name", ""),
                    "dimensions": sheet.get("dimensions", ""),
                    "formula_count": len(formulas),
                    "formulas": formulas[:5],
                    "merged_ranges": sheet.get("merged_ranges", [])[:20],
                    "headings": sheet.get("top_headers", [])[:35],
                })
            results.append({"id": template_id, "label": label, "file": profile.get("file", filename), "sheets": sheets})
        except (OSError, ValueError):
            continue
    return {"templates": results}


@app.post("/api/v1/analyze-template")
async def analyze_uploaded_template(file: UploadFile = File(...)):
    """Inspect an uploaded workbook's layout and formulas without changing it."""
    name = file.filename or "workbook.xlsx"
    if Path(name).suffix.lower() != ".xlsx":
        raise HTTPException(status_code=415, detail="Choose an .xlsx workbook")
    raw = await _read_upload_limited(file, MAX_UPLOAD_BYTES, "Workbook")
    if not raw:
        raise HTTPException(status_code=422, detail="Uploaded workbook is empty")
    try:
        return analyze_workbook_bytes(raw, name)
    except (BadZipFile, OSError, ValueError, KeyError) as exc:
        raise HTTPException(status_code=422, detail="This workbook could not be read. Check that it is a valid .xlsx file.") from exc


@app.post("/api/v1/interpret-command")
async def interpret_command(payload: dict = Body(...)):
    """Translate one spoken instruction into a constrained app action with multi-provider cascade."""
    transcript = str(payload.get("transcript", "")).strip()
    if not transcript or len(transcript) > 2000:
        raise HTTPException(status_code=422, detail="A short spoken instruction is required")
    context = payload.get("context", {})
    if not isinstance(context, dict):
        context = {}
    provider = payload.get("provider")  # 'deepseek', 'gemini', or None
    try:
        command = await execute_voice_command(transcript, context, preferred_provider=provider)
        return {"command": command}
    except Exception as exc:
        raise HTTPException(status_code=502, detail=f"Could not understand this instruction. ({type(exc).__name__})") from exc


@app.post("/api/v1/extract-measurement")
async def extract_measurement(file: UploadFile = File(...), instruction: str = Form("Extract civil measurement rows")):
    """Extracts a photo/PDF into preview JSON. It never edits Excel directly."""
    api_key = os.getenv("GEMINI_API_KEY")
    if not api_key:
        raise HTTPException(status_code=503, detail="GEMINI_API_KEY is not configured")
    allowed = {"image/jpeg", "image/png", "image/webp", "application/pdf"}
    if file.content_type not in allowed:
        raise HTTPException(status_code=415, detail="Upload JPG, PNG, WEBP or PDF")
    raw = await _read_upload_limited(file, MAX_UPLOAD_BYTES, "Scan file")
    schema = {
        "type": "object", "properties": {"rows": {"type": "array", "items": {"type": "object", "properties": {
            "description": {"type": "string"}, "nos_1": {"type": ["number", "null"]},
            "operator": {"type": "string"}, "nos_2": {"type": ["number", "null"]},
            "length": {"type": ["number", "null"]}, "breadth": {"type": ["number", "null"]},
            "depth_text": {"type": ["string", "null"]}, "depth": {"type": ["number", "null"]},
            "direct_qty": {"type": ["number", "null"]}, "source_page": {"type": "integer"}, "confidence": {"type": "number"}
        }, "required": ["description", "nos_1", "operator", "nos_2", "length", "breadth", "depth_text", "depth", "direct_qty", "source_page", "confidence"]}}},
        "notes": {"type": "string"}
    }
    page_instruction = "Use the actual 1-based PDF page number for source_page." if file.content_type == "application/pdf" else "Set source_page to 1 for this image."
    prompt = f"""You extract civil M-Book measurements. Read the uploaded site note exactly; do not average values. Preserve deductions as negative nos_1. Return only JSON matching the schema. {page_instruction} If unclear, use null and lower confidence. User instruction: {instruction}"""
    payload = {"contents": [{"parts": [{"text": prompt}, {"inline_data": {"mime_type": file.content_type, "data": base64.b64encode(raw).decode("ascii")}}]}], "generationConfig": {"response_mime_type": "application/json", "response_schema": schema}}
    url = "https://generativelanguage.googleapis.com/v1beta/models/gemini-2.5-flash:generateContent"
    try:
        async with httpx.AsyncClient(timeout=120) as client:
            response = await client.post(url, params={"key": api_key}, json=payload)
        response.raise_for_status()
        body = response.json()
        text = body["candidates"][0]["content"]["parts"][0]["text"]
        return {"filename": file.filename, "files": [file.filename], "preview": json.loads(text), "requires_approval": True}
    except Exception as exc:
        raise HTTPException(status_code=502, detail=f"AI extraction failed: {exc}")


def _clean_scan(raw: bytes) -> bytes:
    """Improve photographed notes without altering the source file."""
    # Apply EXIF orientation before resizing.  Many phone cameras store the
    # rotation only in metadata; resizing first can produce a sideways scan.
    image = Image.open(BytesIO(raw))
    image = ImageOps.exif_transpose(image).convert("L")
    image.thumbnail((2400, 2400))
    image = ImageOps.autocontrast(image, cutoff=1)
    image = ImageEnhance.Contrast(image).enhance(1.35)
    image = image.filter(ImageFilter.SHARPEN)
    out = BytesIO()
    image.save(out, format="JPEG", quality=90, optimize=True)
    return out.getvalue()


@app.post("/api/v1/extract-measurements-batch")
async def extract_measurements_batch(files: list[UploadFile] = File(...), instruction: str = Form("Extract civil measurement rows in page order")):
    """Batch scanner endpoint for up to 25 image pages; returns preview JSON only."""
    api_key = os.getenv("GEMINI_API_KEY")
    if not api_key:
        raise HTTPException(status_code=503, detail="GEMINI_API_KEY is not configured")
    if not 1 <= len(files) <= 25:
        raise HTTPException(status_code=422, detail="Upload between 1 and 25 image pages")
    parts = [{"text": f"{instruction}. There are {len(files)} pages. Preserve upload order and do not average values."}]
    total_bytes = 0
    for index, upload in enumerate(files, start=1):
        if upload.content_type not in {"image/jpeg", "image/png", "image/webp"}:
            raise HTTPException(status_code=415, detail=f"Page {index}: upload JPG, PNG or WEBP images only")
        raw = await _read_upload_limited(upload, MAX_UPLOAD_BYTES - total_bytes, f"Page {index}")
        total_bytes += len(raw)
        cleaned = _clean_scan(raw)
        parts.append({"text": f"PAGE {index} - {upload.filename}. Every row from this image must have source_page={index}."})
        parts.append({"inline_data": {"mime_type": "image/jpeg", "data": base64.b64encode(cleaned).decode("ascii")}})
    # Reuse the same strict row schema as the single-page endpoint.
    schema = {"type":"object","properties":{"rows":{"type":"array","items":{"type":"object","properties":{"description":{"type":"string"},"nos_1":{"type":["number","null"]},"operator":{"type":"string"},"nos_2":{"type":["number","null"]},"length":{"type":["number","null"]},"breadth":{"type":["number","null"]},"depth_text":{"type":["string","null"]},"depth":{"type":["number","null"]},"direct_qty":{"type":["number","null"]},"source_page":{"type":"integer"},"confidence":{"type":"number"}},"required":["description","nos_1","operator","nos_2","length","breadth","depth_text","depth","direct_qty","source_page","confidence"]}},"notes":{"type":"string"}}}
    payload = {"contents": [{"parts": parts}], "generationConfig": {"response_mime_type":"application/json", "response_schema":schema}}
    try:
        async with httpx.AsyncClient(timeout=180) as client:
            response = await client.post("https://generativelanguage.googleapis.com/v1beta/models/gemini-2.5-flash:generateContent", params={"key":api_key}, json=payload)
        response.raise_for_status()
        text = response.json()["candidates"][0]["content"]["parts"][0]["text"]
        return {"filename":"batch-scan", "files":[file.filename for file in files], "page_count":len(files), "preview":json.loads(text), "requires_approval":True}
    except Exception as exc:
        raise HTTPException(status_code=502, detail=f"Batch AI extraction failed: {exc}")


@app.post("/api/v1/assistant-scan")
async def assistant_scan(files: list[UploadFile] = File(...), instruction: str = Form("Read the measurements exactly")):
    """Use image context and a spoken instruction together to prepare a measurement preview."""
    api_key = os.getenv("DEEPSEEK_API_KEY")
    if not api_key:
        raise HTTPException(status_code=503, detail="Image instruction assistant is not configured")
    if not 1 <= len(files) <= 25:
        raise HTTPException(status_code=422, detail="Choose between 1 and 25 image pages")
    content = [{"type": "text", "text": f"Read these civil measurement note images in upload order. Return JSON only with rows and notes. Preserve each written measurement exactly; do not average or infer unclear digits. Keep deductions as negative Nos. Set source_page to the image position (1-based). confidence must be 0 to 1. Spoken instruction: {instruction}"}]
    total_bytes = 0
    for page_no, upload in enumerate(files, start=1):
        if upload.content_type not in {"image/jpeg", "image/png", "image/webp", "image/gif"}:
            raise HTTPException(status_code=415, detail=f"Page {page_no}: choose an image file")
        raw = await _read_upload_limited(upload, MAX_UPLOAD_BYTES - total_bytes, f"Page {page_no}")
        total_bytes += len(raw)
        mime = upload.content_type
        if mime != "image/gif":
            raw = _clean_scan(raw)
            mime = "image/jpeg"
        content.append({"type": "text", "text": f"IMAGE PAGE {page_no}: {upload.filename}"})
        content.append({"type": "image_url", "image_url": {"url": f"data:{mime};base64,{base64.b64encode(raw).decode('ascii')}", "detail": "high"}})
    try:
        async with httpx.AsyncClient(timeout=180) as client:
            response = await client.post(
                "https://api.deepseek.com/chat/completions",
                headers={"Authorization": f"Bearer {api_key}"},
                json={"model": "deepseek-chat", "messages": [{"role": "user", "content": content}], "response_format": {"type": "json_object"}, "temperature": 0, "max_tokens": 12000},
            )
        response.raise_for_status()
        result = json.loads(response.json()["choices"][0]["message"]["content"])
        rows = result.get("rows")
        if not isinstance(rows, list):
            raise ValueError("Rows missing")
        for index, row in enumerate(rows):
            row["source_page"] = max(1, min(len(files), int(row.get("source_page") or 1)))
            row["confidence"] = max(0, min(1, float(row.get("confidence", 0))))
        return {"filename": "spoken-scan", "files": [file.filename for file in files], "page_count": len(files), "preview": {"rows": rows, "notes": result.get("notes", "")}, "requires_approval": True}
    except Exception as exc:
        raise HTTPException(status_code=502, detail=f"Scan could not be read. Review the images and try again. ({type(exc).__name__})") from exc


@app.get("/api/v1/download-sample")
def download_sample_excel():
    """Generates and downloads the sample Excel file live."""
    with open(SAMPLE_PATH, "r", encoding="utf-8") as f:
        data = json.load(f)
    
    stream = engine.generate(data)
    filename = "Veerappampalayam_PDS_Shop_Audited.xlsx"
    return StreamingResponse(
        stream,
        media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        headers={"Content-Disposition": f'attachment; filename="{filename}"'}
    )


@app.post("/api/v1/export-excel")
def export_excel(payload: dict = Body(...)):
    """
    Receives JSON from Mobile App (Flutter / React Native)
    and returns a downloadable official Excel sheet with all formulas.
    """
    try:
        header = payload.get("header")
        items = payload.get("items")
        if not isinstance(header, dict) or not str(header.get("work_name", "")).strip():
            raise HTTPException(status_code=422, detail="Work name is required")
        if not isinstance(items, list) or not items:
            raise HTTPException(status_code=422, detail="At least one item is required")

        work_name = header["work_name"]
        clean_name = "".join(c for c in work_name if c.isalnum() or c in (" ", "_", "-")).rstrip()
        clean_name = clean_name.replace(" ", "_") or "Working_Sheet"
        
        timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
        filename = f"{clean_name}_{timestamp}.xlsx"

        stream = engine.generate(payload)
        with tempfile.TemporaryDirectory() as tmp:
            tmp_xlsx = Path(tmp) / filename
            tmp_xlsx.write_bytes(stream.getvalue())
            recalculate_xlsx_com(str(tmp_xlsx))
            final_bytes = BytesIO(tmp_xlsx.read_bytes())

        return StreamingResponse(
            final_bytes,
            media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            headers={"Content-Disposition": f'attachment; filename="{filename}"'}
        )
    except HTTPException:
        raise
    except Exception as e:
        raise HTTPException(status_code=500, detail=f"Generation failed: {str(e)}")


@app.post("/api/v1/reconcile-bill-form")
async def reconcile_bill_form_endpoint(
    estimate_file: UploadFile = File(...),
    bill_form_file: UploadFile = File(...),
    alignment: str = Form("center"),
    rounding_mode: str = Form("rounddown"),
    allow_draft: bool = Form(False),
    manual_mappings: str = Form(""),
):
    """Reconcile an Estimate (.xls/.xlsx) and Bill Form & CR (.xls/.xlsx) into a completed .xlsx."""
    allowed_ext = {".xls", ".xlsx"}
    est_ext = Path(estimate_file.filename or "").suffix.lower()
    bill_ext = Path(bill_form_file.filename or "").suffix.lower()
    if est_ext not in allowed_ext or bill_ext not in allowed_ext:
        raise HTTPException(status_code=415, detail="Upload .xls or .xlsx files for both Estimate and Bill Form")

    try:
        with tempfile.TemporaryDirectory() as tmp:
            tmp_dir = Path(tmp)
            est_path = tmp_dir / f"estimate{est_ext}"
            bill_path = tmp_dir / f"bill_form{bill_ext}"
            out_path = tmp_dir / "Reconciled_Bill_Form.xlsx"
            est_path.write_bytes(await _read_upload_limited(estimate_file, MAX_UPLOAD_BYTES, "Estimate file"))
            bill_path.write_bytes(await _read_upload_limited(bill_form_file, MAX_UPLOAD_BYTES, "Bill Form file"))

            parsed_mappings = json.loads(manual_mappings) if manual_mappings.strip() else None
            summary = reconcile_workbooks(
                str(est_path),
                str(bill_path),
                str(out_path),
                alignment=alignment,
                rounding_mode=rounding_mode,
                manual_mappings=parsed_mappings,
            )
            if not summary.get("export_verified") and not allow_draft:
                raise HTTPException(
                    status_code=409,
                    detail={"message": "Export failed verification gate", "summary": summary},
                )
            out_bytes = BytesIO(out_path.read_bytes())

        timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
        prefix = "VERIFIED" if summary.get("export_verified") else "DRAFT"
        out_name = f"{prefix}_Reconciled_Bill_Form_{timestamp}.xlsx"
        return StreamingResponse(
            out_bytes,
            media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            headers={
                "Content-Disposition": f'attachment; filename="{out_name}"',
                "X-Reconcile-Summary": json.dumps(summary),
            },
        )
    except HTTPException:
        raise
    except Exception as exc:
        raise HTTPException(status_code=500, detail=f"Bill form reconciliation failed: {exc}")


@app.post("/api/v1/audit-workbook")
async def audit_workbook_endpoint(file: UploadFile = File(...)):
    """Run an independent cell-level audit on an uploaded .xlsx workbook."""
    if Path(file.filename or "").suffix.lower() != ".xlsx":
        raise HTTPException(status_code=415, detail="Upload an .xlsx workbook for audit")
    try:
        with tempfile.TemporaryDirectory() as tmp:
            p = Path(tmp) / "audit_target.xlsx"
            p.write_bytes(await _read_upload_limited(file, MAX_UPLOAD_BYTES, "Audit workbook"))
            return audit_workbook(str(p))
    except Exception as exc:
        raise HTTPException(status_code=500, detail=f"Audit failed: {exc}")


@app.post("/api/v1/build-bill")
def build_bill_endpoint(payload: dict = Body(...)):
    """Generate a complete multi-sheet Bill Package (Abstract, Completion Report, Voucher) from one project dataset."""
    try:
        items = payload.get("items")
        if not isinstance(items, list) or not items:
            raise HTTPException(status_code=422, detail="At least one item is required to build a bill")
        allow_draft = bool(payload.get("allow_draft", False))
        stream, validation = build_bill_package(payload, allow_draft=allow_draft)
        if not validation["verified"] and not allow_draft:
            raise HTTPException(status_code=409, detail={"message": "Bill validation failed", "validation": validation})
        timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
        prefix = "VERIFIED" if validation["verified"] else "DRAFT"
        return StreamingResponse(
            stream,
            media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            headers={
                "Content-Disposition": f'attachment; filename="{prefix}_Bill_Package_{timestamp}.xlsx"',
                "X-Bill-Validation": json.dumps(validation),
            },
        )
    except HTTPException:
        raise
    except Exception as exc:
        raise HTTPException(status_code=500, detail=f"Bill generation failed: {exc}")


@app.post("/api/v1/explain-excel")
async def explain_excel_endpoint(file: UploadFile = File(...), question: str = Form("Summarize sheets, totals, and any issues")):
    """Inspect an uploaded Excel (.xlsx) and explain its structure/totals using Gemini (or local summary fallback)."""
    if Path(file.filename or "").suffix.lower() != ".xlsx":
        raise HTTPException(status_code=415, detail="Upload an .xlsx file")
    with tempfile.TemporaryDirectory() as tmp:
        p = Path(tmp) / "explain.xlsx"
        p.write_bytes(await _read_upload_limited(file, MAX_UPLOAD_BYTES, "Workbook"))
        audit = audit_workbook(str(p))
        import openpyxl
        wb = openpyxl.load_workbook(p, data_only=True)
        sheets_info = {s: {"rows": wb[s].max_row, "cols": wb[s].max_column} for s in wb.sheetnames}

    local_summary = (
        f"Workbook '{file.filename}' has {len(sheets_info)} sheet(s): {', '.join(sheets_info.keys())}. "
        f"Audit status: {audit['status']} (items checked: {audit['items_checked']}, findings: {audit['finding_count']})."
    )
    api_key = os.getenv("GEMINI_API_KEY")
    if not api_key:
        return {"source": "local_analyzer", "explanation": local_summary, "sheets": sheets_info, "audit": audit}
    try:
        prompt = f"Explain this civil engineering Excel workbook concisely for the user. Question: {question}\nSummary: {local_summary}\nTop findings: {json.dumps(audit['findings'][:5])}"
        async with httpx.AsyncClient(timeout=30) as client:
            resp = await client.post(
                "https://generativelanguage.googleapis.com/v1beta/models/gemini-2.5-flash:generateContent",
                params={"key": api_key},
                json={"contents": [{"parts": [{"text": prompt}]}]},
            )
        resp.raise_for_status()
        text = resp.json()["candidates"][0]["content"]["parts"][0]["text"]
        return {"source": "gemini", "explanation": text, "sheets": sheets_info, "audit": audit}
    except Exception:
        return {"source": "local_analyzer", "explanation": local_summary, "sheets": sheets_info, "audit": audit}


# ==========================================================================
# Sprint 04C: AI Excel Template Studio Endpoints
# ==========================================================================
@app.get("/api/v1/studio/reference-samples")
def studio_reference_samples():
    """List server-side reference workbooks + safe formula templates."""
    return {
        "samples": get_reference_samples(),
        "formula_templates": SAFE_FORMULA_TEMPLATES,
    }


@app.post("/api/v1/studio/inspect")
async def studio_inspect_workbook(
    file: UploadFile | None = File(None),
    sample_id: str = Form(""),
):
    """Deeply inspect an uploaded .xls/.xlsx or a known reference sample without modifying it."""
    try:
        if file is not None and file.filename:
            ext = Path(file.filename).suffix.lower()
            if ext not in (".xls", ".xlsx"):
                raise HTTPException(status_code=415, detail="Upload an .xls or .xlsx workbook")
            raw = await _read_upload_limited(file, MAX_UPLOAD_BYTES, "Workbook")
            if not raw:
                raise HTTPException(status_code=422, detail="Uploaded workbook is empty")
            return inspect_workbook_deep(raw, file.filename)

        if sample_id.strip():
            sample = next((s for s in get_reference_samples() if s["id"] == sample_id.strip()), None)
            if not sample:
                raise HTTPException(status_code=404, detail=f"Reference sample '{sample_id}' not found")
            p = Path(sample["path"])
            return inspect_workbook_deep(p.read_bytes(), p.name)

        raise HTTPException(status_code=422, detail="Provide a workbook file or sample_id")
    except HTTPException:
        raise
    except (BadZipFile, OSError, ValueError, KeyError, RuntimeError) as exc:
        raise HTTPException(status_code=422, detail=f"Workbook inspection failed: {exc}") from exc


@app.post("/api/v1/studio/explain")
async def studio_explain_workbook(payload: dict = Body(...)):
    """Explain an inspected workbook in Tamil/English using active AI provider or Built-in analyzer."""
    profile = payload.get("profile")
    if not isinstance(profile, dict):
        raise HTTPException(status_code=422, detail="Inspected workbook profile is required")
    action = str(payload.get("action") or "explain")
    question = str(payload.get("question") or "")
    return await explain_workbook_with_ai(profile, action=action, user_prompt=question)


@app.post("/api/v1/studio/compare")
async def studio_compare_workbooks(
    file_a: UploadFile = File(...),
    file_b: UploadFile = File(...),
):
    """Compare two uploaded .xls/.xlsx workbooks."""
    for f in (file_a, file_b):
        if Path(f.filename or "").suffix.lower() not in (".xls", ".xlsx"):
            raise HTTPException(status_code=415, detail="Both files must be .xls or .xlsx")
    try:
        return compare_workbooks(
            await _read_upload_limited(file_a, MAX_UPLOAD_BYTES, "Workbook A"), file_a.filename or "Workbook_A.xlsx",
            await _read_upload_limited(file_b, MAX_UPLOAD_BYTES, "Workbook B"), file_b.filename or "Workbook_B.xlsx",
        )
    except Exception as exc:
        raise HTTPException(status_code=422, detail=f"Comparison failed: {exc}") from exc


@app.post("/api/v1/studio/validate-formula")
def studio_validate_formula(payload: dict = Body(...)):
    """Validate a custom safe formula expression against known column keys."""
    expr = str(payload.get("expression") or "")
    valid_keys = {str(k) for k in (payload.get("valid_keys") or [])}
    ok, reason = validate_safe_formula(expr, valid_keys)
    return {"valid": ok, "reason": reason}


@app.post("/api/v1/studio/import-ai-mapping")
def studio_import_ai_mapping(payload: dict = Body(...)):
    """Parse external AI (e.g. Gemini website) structured JSON/text into a preview template."""
    raw_text = str(payload.get("raw_text") or "")
    current_template = payload.get("current_template")
    try:
        return parse_external_ai_mapping(raw_text, current_template if isinstance(current_template, dict) else None)
    except ValueError as exc:
        raise HTTPException(status_code=422, detail=str(exc)) from exc


@app.post("/api/v1/studio/export")
def studio_export_excel(payload: dict = Body(...)):
    """Generate a brand-new customized .xlsx file from template_spec (preserving any original reference)."""
    template_spec = payload.get("template")
    if not isinstance(template_spec, dict):
        raise HTTPException(status_code=422, detail="template object is required")
    rows = payload.get("rows") if isinstance(payload.get("rows"), list) else []
    header = payload.get("header") if isinstance(payload.get("header"), dict) else {}
    try:
        stream = generate_custom_excel(template_spec, rows_data=rows, project_header=header)
        clean_name = "".join(c for c in str(template_spec.get("name") or "Custom_Template") if c.isalnum() or c in (" ", "_", "-")).strip().replace(" ", "_") or "Custom_Template"
        ts = datetime.now().strftime("%Y%m%d_%H%M%S")
        out_name = f"{clean_name}_{ts}.xlsx"
        return StreamingResponse(
            stream,
            media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            headers={"Content-Disposition": f'attachment; filename="{out_name}"'},
        )
    except Exception as exc:
        raise HTTPException(status_code=500, detail=f"Custom Excel generation failed: {exc}") from exc


@app.get("/api/v1/studio/templates")
def studio_list_templates():
    return {"templates": list_saved_templates()}


@app.post("/api/v1/studio/templates")
def studio_save_template(payload: dict = Body(...)):
    if not isinstance(payload, dict) or not str(payload.get("name") or "").strip():
        raise HTTPException(status_code=422, detail="Template name is required")
    return {"template": save_user_template(payload)}


@app.post("/api/v1/studio/templates/{tpl_id}/duplicate")
def studio_duplicate_template(tpl_id: str):
    copy = duplicate_user_template(tpl_id)
    if not copy:
        raise HTTPException(status_code=404, detail="Template not found")
    return {"template": copy}


@app.delete("/api/v1/studio/templates/{tpl_id}")
def studio_delete_template(tpl_id: str):
    if not delete_user_template(tpl_id):
        raise HTTPException(status_code=404, detail="Template not found")
    return {"deleted": True, "id": tpl_id}


if __name__ == "__main__":
    import uvicorn
    import sys
    port = int(os.getenv("PORT", "8000"))
    host = "0.0.0.0" if os.getenv("PORT") or "--lan" in sys.argv or os.getenv("MBOOK_LAN") == "1" else "127.0.0.1"
    uvicorn.run(app, host=host, port=port)

