import json
import base64
import hmac
import os
import re
import tempfile
import time
from collections import defaultdict, deque
from pathlib import Path
from datetime import datetime
from typing import Any
from fastapi import FastAPI, HTTPException, Body, UploadFile, File, Form, Request
from fastapi.responses import StreamingResponse, FileResponse, JSONResponse, Response
from fastapi.staticfiles import StaticFiles
from fastapi.middleware.cors import CORSMiddleware
import httpx
from http_client import make_async_client
from PIL import Image, ImageOps, ImageEnhance, ImageFilter
from io import BytesIO
from zipfile import BadZipFile

from excel_engine import MBookExcelEngine
from template_analyzer import analyze_workbook_bytes
from command_agent import execute_voice_command
from bill_reconciler import reconcile_workbooks, recalculate_xlsx_com, get_excel_engine_status
from ai_router import check_ai_quota, get_ai_config, get_ai_usage_summary, record_ai_usage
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


# Include CORS headers on authentication and rate limit errors.
app.add_middleware(
    CORSMiddleware,
    allow_origins=ALLOWED_ORIGINS,
    allow_credentials=False,
    allow_methods=["GET", "POST", "DELETE", "OPTIONS"],
    # WebView sends provider/model/key headers during the preflight. Keep the
    # explicit auth headers documented while accepting future client headers so
    # production Firebase -> Render preflight cannot fail with 400.
    allow_headers=["*"],
    expose_headers=["Content-Disposition", "X-Reconcile-Summary", "X-Bill-Validation"],
)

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


@app.get("/favicon.ico", include_in_schema=False)
def favicon():
    return Response(status_code=204)


@app.get("/api/v1/sample-project")
def get_sample_project():
    """Returns the full 15-item JSON template matching Veerappampalayam PDS Shop."""
    if not SAMPLE_PATH.exists():
        raise HTTPException(status_code=404, detail="Sample JSON not found")
    with open(SAMPLE_PATH, "r", encoding="utf-8") as f:
        return json.load(f)


def _read_cgroup_memory_mb() -> tuple[float | None, float | None]:
    """Read total container memory usage & limit (including subprocesses) from Linux cgroup v2/v1."""
    for cur_p, max_p in (
        (Path("/sys/fs/cgroup/memory.current"), Path("/sys/fs/cgroup/memory.max")),
        (Path("/sys/fs/cgroup/memory/memory.usage_in_bytes"), Path("/sys/fs/cgroup/memory/memory.limit_in_bytes")),
    ):
        try:
            if cur_p.exists():
                cur_val = int(cur_p.read_text(encoding="utf-8").strip())
                cur_mb = round(cur_val / (1024.0 * 1024.0), 1)
                lim_mb = None
                if max_p.exists():
                    raw_max = max_p.read_text(encoding="utf-8").strip()
                    if raw_max.isdigit():
                        val = int(raw_max)
                        if val < 10**14:
                            lim_mb = round(val / (1024.0 * 1024.0), 1)
                return cur_mb, lim_mb
        except Exception:
            continue
    return None, None


@app.get("/api/v1/health")
def health():
    ai_cfg = get_ai_config()
    gemini_ok = ai_cfg["gemini_configured"]
    deepseek_ok = ai_cfg["deepseek_configured"]
    active_agent = ai_cfg["active_agent"]
    excel_status = get_excel_engine_status()
    rss_mb = None
    try:
        status_p = Path("/proc/self/status")
        if status_p.exists():
            for line in status_p.read_text(encoding="utf-8", errors="ignore").splitlines():
                if line.startswith("VmRSS:"):
                    rss_mb = round(int(line.split()[1]) / 1024.0, 1)
                    break
    except Exception:
        pass
    container_mem_mb, container_limit_mb = _read_cgroup_memory_mb()
    return {
        "status": "ok",
        "service": "mbook",
        "gemini_configured": gemini_ok,
        "deepseek_configured": deepseek_ok,
        "active_agent": active_agent,
        "excel_engine": excel_status,
        "memory_rss_mb": rss_mb,
        "container_memory_mb": container_mem_mb,
        "container_memory_limit_mb": container_limit_mb,
        "api": {
            "status": "ok",
            "auth_required": bool(os.getenv("MBOOK_API_TOKEN", "").strip()),
            "rate_limit_per_min": RATE_LIMIT_PER_MIN,
            "cors_origins": ALLOWED_ORIGINS,
        },
        "ai": {
            **ai_cfg,
            "usage": get_ai_usage_summary(),
        },
    }


@app.get("/api/v1/ai-usage")
def ai_usage():
    """Return server-side AI provider configuration and quota/cost monitoring summary (no secrets)."""
    return {"config": get_ai_config(), "usage": get_ai_usage_summary()}


def _inspect_pdf_pages_strict(raw: bytes) -> tuple[list[tuple[int, str]], list[int], int]:
    """Inspect ALL PDF pages without silent truncation; return (text_pages, blank_page_numbers, total_pages)."""
    from pypdf import PdfReader
    reader = PdfReader(BytesIO(raw))
    total = len(reader.pages)
    text_pages: list[tuple[int, str]] = []
    blank_pages: list[int] = []
    for idx, page in enumerate(reader.pages, start=1):
        txt = (page.extract_text() or "").strip()
        if txt:
            text_pages.append((idx, txt))
        else:
            blank_pages.append(idx)
    return text_pages, blank_pages, total


def _deepseek_pdf_image_parts(raw: bytes, page_numbers: list[int]) -> list[dict[str, Any]]:
    """Render image-only pages for Flash vision, rejecting oversized documents."""
    import pymupdf
    if len(page_numbers) > 30:
        raise HTTPException(status_code=422, detail="DeepSeek Flash vision supports up to 30 scanned pages per request. Split the PDF.")
    parts: list[dict[str, Any]] = []
    total_bytes = 0
    with pymupdf.open(stream=raw, filetype="pdf") as doc:
        for page_no in page_numbers:
            pix = doc[page_no - 1].get_pixmap(matrix=pymupdf.Matrix(1.5, 1.5), alpha=False)
            image_bytes = pix.tobytes("jpeg", jpg_quality=80)
            total_bytes += len(image_bytes)
            if total_bytes > 24 * 1024 * 1024:
                raise HTTPException(status_code=413, detail="Rendered PDF pages exceed DeepSeek vision request size. Split or compress the PDF.")
            parts.append({"type": "text", "text": f"SOURCE PDF PAGE {page_no} IMAGE"})
            parts.append({"type": "image_url", "image_url": {"url": "data:image/jpeg;base64," + base64.b64encode(image_bytes).decode("ascii")}})
    return parts


def _extract_pdf_text(raw: bytes, max_pages: int = 30) -> list[tuple[int, str]]:
    """Extract text page-by-page from a PDF using pypdf."""
    from pypdf import PdfReader
    reader = PdfReader(BytesIO(raw))
    pages: list[tuple[int, str]] = []
    for idx, page in enumerate(reader.pages[:max_pages], start=1):
        txt = (page.extract_text() or "").strip()
        if txt:
            pages.append((idx, txt))
    return pages


_FALLBACK_PROVIDER_MODELS = {
    "builtin": [{"id": "builtin", "label": "Built-in (Offline Rule Engine)"}],
    "deepseek": [
        {"id": "deepseek-flash", "label": "DeepSeek Flash (Fast + Vision)"},
        {"id": "deepseek-v4-pro", "label": "DeepSeek V4 Pro (Deep Reasoning)"},
    ],
    "gemini": [
        {"id": "gemini-2.5-flash", "label": "Gemini 2.5 Flash"},
        {"id": "gemini-2.5-pro", "label": "Gemini 2.5 Pro"},
    ],
}


def _parse_json_block(raw_text: str) -> Any:
    """Parse JSON from an AI response, tolerating a fenced code block; raises ValueError when invalid."""
    text = (raw_text or "").strip()
    fence = re.search(r"```(?:json)?\s*([\s\S]*?)```", text)
    candidate = fence.group(1) if fence else text
    return json.loads(candidate)


def _request_ai_selection(request: Request) -> tuple[str, str, str, str]:
    """Resolve one provider/model and expose only that provider's manually supplied key.

    Providers: builtin (Local Backend offline engine), deepseek, gemini.
    Local/builtin never receives or forwards an API key.
    """
    legacy_model = (request.headers.get("X-Model-Preference") or "").strip()
    legacy_lower = legacy_model.lower()
    requested = (request.headers.get("X-AI-Provider") or "").strip().lower()
    if requested in ("builtin", "local", "offline", "local_backend"):
        provider = "builtin"
    elif requested in ("deepseek", "gemini"):
        provider = requested
    elif legacy_lower in ("builtin", "local", "offline", "local_backend"):
        provider = "builtin"
    elif legacy_lower.startswith("gemini-"):
        provider = "gemini"
    elif not legacy_lower and not request.headers.get("X-DeepSeek-Key"):
        provider = "builtin"
    else:
        provider = "deepseek"
    if provider == "builtin":
        return "builtin", "builtin", "", ""
    model = (request.headers.get("X-AI-Model") or legacy_model).strip()
    if not re.fullmatch(r"[A-Za-z0-9][A-Za-z0-9._:-]{0,127}", model or ""):
        model = ""
    if provider == "deepseek" and not model.startswith("deepseek"):
        model = _FALLBACK_PROVIDER_MODELS["deepseek"][0]["id"]
    if provider == "gemini" and not model.startswith("gemini-"):
        model = _FALLBACK_PROVIDER_MODELS["gemini"][0]["id"]
    deepseek_key = (request.headers.get("X-DeepSeek-Key") or "").strip() if provider == "deepseek" else ""
    gemini_key = (request.headers.get("X-Gemini-Key") or "").strip() if provider == "gemini" else ""
    return provider, model, deepseek_key, gemini_key


@app.get("/api/v1/provider-models")
async def list_provider_models(request: Request, provider: str = "deepseek"):
    """Fetch live model list for the selected AI provider, with safe fallback."""
    prov = (provider or "deepseek").strip().lower()
    if prov not in _FALLBACK_PROVIDER_MODELS:
        raise HTTPException(status_code=422, detail="Unsupported provider. Use deepseek, gemini, or builtin.")
    if prov == "builtin":
        return {"provider": "builtin", "source": "builtin", "models": _FALLBACK_PROVIDER_MODELS["builtin"]}

    ds_key = (request.headers.get("X-DeepSeek-Key") or os.getenv("DEEPSEEK_API_KEY", "")).strip()
    gem_key = (request.headers.get("X-Gemini-Key") or os.getenv("GEMINI_API_KEY", "")).strip()
    key = ds_key if prov == "deepseek" else gem_key
    if not key:
        return {
            "provider": prov,
            "source": "fallback",
            "models": _FALLBACK_PROVIDER_MODELS[prov],
            "warning": "No API key provided; showing default models.",
        }

    try:
        async with make_async_client(timeout=12) as client:
            if prov == "deepseek":
                resp = await client.get(
                    "https://api.deepseek.com/models",
                    headers={"Authorization": f"Bearer {key}"},
                )
                resp.raise_for_status()
                raw_models = resp.json().get("data") or []
                models = [
                    {"id": str(m["id"]), "label": str(m.get("name") or m["id"]),
                     "input_modalities": m.get("input_modalities") if isinstance(m.get("input_modalities"), list) else []}
                    for m in raw_models
                    if isinstance(m, dict) and m.get("id") and re.fullmatch(r"[A-Za-z0-9][A-Za-z0-9._:-]{0,127}", str(m["id"]))
                ]
                return {
                    "provider": "deepseek",
                    "source": "live" if models else "fallback",
                    "models": models or _FALLBACK_PROVIDER_MODELS["deepseek"],
                }

            resp = await client.get(
                "https://generativelanguage.googleapis.com/v1beta/models",
                params={"key": key},
            )
            resp.raise_for_status()
            raw_models = resp.json().get("models") or []
            models = []
            for m in raw_models:
                if not isinstance(m, dict):
                    continue
                methods = m.get("supportedGenerationMethods") or []
                if "generateContent" not in methods:
                    continue
                mid = str(m.get("name") or "").replace("models/", "").strip()
                if not mid or not mid.startswith("gemini-") or not re.fullmatch(r"[A-Za-z0-9][A-Za-z0-9._:-]{0,127}", mid):
                    continue
                label = str(m.get("displayName") or mid).strip()
                models.append({"id": mid, "label": f"{label} ({mid})" if label != mid else mid})
            models.sort(key=lambda item: (0 if "2.5" in item["id"] else 1, 0 if "flash" in item["id"] else 1, item["id"]))
            return {
                "provider": "gemini",
                "source": "live" if models else "fallback",
                "models": models or _FALLBACK_PROVIDER_MODELS["gemini"],
            }
    except httpx.HTTPStatusError as exc:
        status = exc.response.status_code
        return {
            "provider": prov,
            "source": "fallback",
            "models": _FALLBACK_PROVIDER_MODELS[prov],
            "warning": f"Model fetch rejected by provider (HTTP {status}). Check the API key and provider access.",
        }
    except Exception as exc:
        return {
            "provider": prov,
            "source": "fallback",
            "models": _FALLBACK_PROVIDER_MODELS[prov],
            "warning": f"Live model fetch failed ({type(exc).__name__}); showing default models.",
        }


_SUMMARY_TOTAL_LABELS = {
    "total", "sub total", "subtotal", "grand total", "g total", "g. total", "g.total", "total amount",
}


def _is_summary_total_row(row: dict[str, Any]) -> bool:
    """Detect source-workbook total/subtotal rows so Simple Mode's generated TOTAL row is not corrupted."""
    desc_keys = [
        k for k in row
        if any(tok in str(k).lower() for tok in ("desc", "particular", "item", "work", "spec", "name"))
    ]
    values = [row.get(k) for k in (desc_keys or list(row.keys()))]
    for val in values:
        label = re.sub(r"\s+", " ", str(val or "").strip().lower().rstrip(":"))
        if label in _SUMMARY_TOTAL_LABELS:
            return True
    return False


def _rows_with_source_file(rows: Any, filename: str) -> list[dict[str, Any]]:
    """Keep provider rows as dicts and attach the uploaded source filename for the Sources sheet."""
    out: list[dict[str, Any]] = []
    for row in rows if isinstance(rows, list) else []:
        if not isinstance(row, dict):
            continue
        merged = dict(row)
        if not str(merged.get("source_file") or "").strip():
            merged["source_file"] = filename
        out.append(merged)
    return out


async def _edit_excel_reference_only(upload: UploadFile, instruction: str, provider: str,
                                     model: str, key: str) -> dict[str, Any]:
    """Edit the uploaded workbook in place on a new copy, retaining every sheet."""
    from pdf_excel_editor import inspect_reference_workbook, apply_edit_plan_to_copy

    raw = await _read_upload_limited(upload, MAX_UPLOAD_BYTES, upload.filename or "reference.xlsx")
    spec = inspect_reference_workbook(raw, upload.filename or "reference.xlsx")
    if spec["has_truncated_sheets"]:
        raise HTTPException(status_code=422, detail="Workbook exceeds complete inspection coverage. Split the workbook before editing.")
    prompt = (
        "Edit this Excel workbook according to the user's instruction. Return JSON only with "
        "summary_en, summary_ta, edits [{sheet, cell, value, reason}], unresolved [{description, reason}]. "
        "Inspect every sheet, existing formulas and print_layout. Preserve all unrelated cells, "
        "formulas, styles, sheet order and print settings. Use exact existing sheet names. "
        "Only edit cells explicitly needed. Do not invent values. Put ambiguities in unresolved. "
        "Excel formulas must be strings beginning with =. Never output executable code. "
        f"Instruction: {instruction or 'Inspect the workbook; make no changes unless requested.'}\n"
        f"Workbook: {json.dumps(spec, ensure_ascii=False)}"
    )
    quota_ok, quota_msg = check_ai_quota()
    if not quota_ok:
        raise HTTPException(status_code=429, detail=quota_msg)
    try:
        async with make_async_client(timeout=120) as client:
            if provider == "deepseek":
                ds_model = {"deepseek-chat": "deepseek-flash", "deepseek-reasoner": "deepseek-v4-pro"}.get(model, model)
                response = await client.post(
                    "https://api.deepseek.com/chat/completions",
                    headers={"Authorization": f"Bearer {key}"},
                    json={"model": ds_model, "messages": [{"role": "user", "content": prompt}],
                          "response_format": {"type": "json_object"}},
                )
                response.raise_for_status()
                text = response.json()["choices"][0]["message"]["content"]
            else:
                response = await client.post(
                    f"https://generativelanguage.googleapis.com/v1beta/models/{model}:generateContent",
                    params={"key": key},
                    json={"contents": [{"parts": [{"text": prompt}]}],
                          "generationConfig": {"response_mime_type": "application/json"}},
                )
                response.raise_for_status()
                text = response.json()["candidates"][0]["content"]["parts"][0]["text"]
        plan = _parse_json_block(text)
        if not isinstance(plan, dict) or not isinstance(plan.get("edits"), list):
            raise ValueError("Invalid edit plan")
    except httpx.HTTPStatusError as exc:
        record_ai_usage(provider, "excel_reference_edit", ok=False)
        raise HTTPException(status_code=502, detail=f"{provider} request failed: HTTP {exc.response.status_code}") from exc
    except (httpx.HTTPError, ValueError, KeyError, IndexError, TypeError) as exc:
        record_ai_usage(provider, "excel_reference_edit", ok=False)
        raise HTTPException(status_code=502, detail="Provider request or edit plan failed.") from exc
    record_ai_usage(provider, "excel_reference_edit", ok=True)
    output, name, report = apply_edit_plan_to_copy(raw, upload.filename or "reference.xlsx", plan)
    return {
        "status": "completed", "mode": "excel_reference_edit", "filename": name,
        "file_base64": base64.b64encode(output).decode("ascii"),
        "provider": f"{'DeepSeek' if provider == 'deepseek' else 'Gemini'} ({model})", "verification_status": report["verification_status"],
        "summary_ta": plan.get("summary_ta") or f"Excel நிலை {report['verification_status']}",
        "summary_en": plan.get("summary_en") or f"Excel status {report['verification_status']}",
        "details": report,
    }


def _pdf_page_subset_bytes(raw: bytes, start_page: int, end_page: int) -> bytes:
    """Extract an inclusive 1-based page window from a PDF for chunked vision calls."""
    from pypdf import PdfReader, PdfWriter
    reader = PdfReader(BytesIO(raw))
    writer = PdfWriter()
    for idx in range(max(1, start_page), min(len(reader.pages), end_page) + 1):
        writer.add_page(reader.pages[idx - 1])
    out = BytesIO()
    writer.write(out)
    return out.getvalue()


async def _run_multi_file_batch(
    excel_files: list[UploadFile],
    media_files: list[UploadFile],
    instruction: str,
    ai_provider: str,
    model_pref: str,
    ds_key: str,
    gem_key: str,
) -> dict[str, Any]:
    """Combine multiple Excel/PDF/image attachments into one downloadable workbook.

    Excel sheets are copied intact (values/formulas/layout) and PDF/image source
    tables are extracted into separate project/source sheets. Existing single-file
    and single-PDF+Excel flows keep their own reference-preserving pipelines.
    """
    from multi_file_batch import (
        MAX_BATCH_FILES,
        MAX_BATCH_PDF_PAGES,
        build_batch_source_index,
        build_batch_workbook,
        normalize_batch_plan,
        note_sheet_plan,
        text_sheet_plan,
    )

    total_files = len(excel_files) + len(media_files)
    if total_files > MAX_BATCH_FILES:
        raise HTTPException(
            status_code=422,
            detail=f"Attach up to {MAX_BATCH_FILES} files at a time for multi-project extraction.",
        )

    instruction_text = (instruction or "").strip() or (
        "Extract all structured data from every attached file into a clear Excel workbook. "
        "Create one sheet per project or work name and keep all rows, quantities, rates and totals."
    )

    excel_items: list[dict[str, Any]] = []
    for f in excel_files:
        name = f.filename or "Workbook.xlsx"
        raw = await _read_upload_limited(f, MAX_UPLOAD_BYTES, name)
        excel_items.append({"name": name, "raw": raw})

    media_items: list[dict[str, Any]] = []
    total_pdf_pages = 0
    for f in media_files:
        name = f.filename or "Attachment"
        suffix = Path(name).suffix.lower()
        raw = await _read_upload_limited(f, 40 * 1024 * 1024, name)
        if suffix == ".pdf" or (f.content_type or "").lower() == "application/pdf":
            try:
                text_pages, blank_pages, total_pages = _inspect_pdf_pages_strict(raw)
            except Exception as exc:
                media_items.append({
                    "name": name, "kind": "unreadable", "raw": raw,
                    "reason": f"Could not read PDF: {type(exc).__name__}: {exc}",
                })
                continue
            total_pdf_pages += total_pages
            if total_pdf_pages > MAX_BATCH_PDF_PAGES:
                raise HTTPException(
                    status_code=422,
                    detail=f"Attached PDFs exceed {MAX_BATCH_PDF_PAGES} pages in one batch. Split them into smaller groups.",
                )
            media_items.append({
                "name": name, "kind": "pdf", "raw": raw,
                "text_pages": text_pages, "blank_pages": blank_pages, "total_pages": total_pages,
            })
        else:
            media_items.append({"name": name, "kind": "image", "raw": raw, "mime": (f.content_type or "").strip()})

    source_index = build_batch_source_index(excel_items, media_items)

    plan_sheets: list[dict[str, Any]] = []
    manifest_media: list[dict[str, Any]] = []
    warnings: list[str] = []
    unresolved_all: list[dict[str, Any]] = []
    conflicts_all: list[dict[str, Any]] = []
    edits_all: list[dict[str, Any]] = []
    review_map: dict[str, dict[str, set]] = {}
    summaries_en: list[str] = []
    summaries_ta: list[str] = []
    provider_label = "Built-in Multi-file Engine"

    if ai_provider == "builtin":
        for entry in source_index:
            if entry.get("type") == "PDF" and entry.get("text_page_numbers"):
                entry["pages_reviewed"] = list(entry["text_page_numbers"])
                entry["sources_used"] = [entry.get("name", "")]
        for item in media_items:
            if item["kind"] == "unreadable":
                plan_sheets.append(note_sheet_plan(item["name"], "Unreadable file", item.get("reason", "Could not read file.")))
                warnings.append(f"{item['name']}: {item.get('reason', 'Could not read file.')}")
                manifest_media.append({
                    "name": item["name"], "type": "PDF (unreadable)",
                    "details": item.get("reason", "Could not read file."),
                    "status": "Skipped with note",
                })
                continue
            if item["kind"] == "pdf":
                if item["text_pages"]:
                    plan_sheets.append(text_sheet_plan(item["name"], item["text_pages"]))
                    manifest_media.append({
                        "name": item["name"], "type": "PDF",
                        "details": f"{item['total_pages']} page(s); offline text extraction",
                        "status": "Text sheet created",
                    })
                else:
                    plan_sheets.append(note_sheet_plan(
                        item["name"], "Scanned PDF",
                        "No selectable text found. Select DeepSeek Flash or Google Gemini for OCR/data extraction.",
                    ))
                    warnings.append(f"{item['name']}: scanned/image-only PDF needs DeepSeek Flash or Gemini for extraction.")
                    manifest_media.append({
                        "name": item["name"], "type": "PDF (scanned)",
                        "details": f"{item['total_pages']} page(s); no text layer",
                        "status": "Vision AI required",
                    })
            else:
                plan_sheets.append(note_sheet_plan(
                    item["name"], "Image",
                    "Image OCR needs DeepSeek Flash or Google Gemini. The image was not transcribed offline.",
                ))
                warnings.append(f"{item['name']}: image OCR needs DeepSeek Flash or Gemini.")
                manifest_media.append({
                    "name": item["name"], "type": "Image",
                    "details": "Offline runtime cannot OCR images",
                    "status": "Vision AI required",
                })
        summary_en = (
            f"Combined {len(excel_items)} Excel file(s) and {len(media_items)} PDF/image file(s) using Local Backend. "
            "Excel sheets were copied intact; PDF text was saved into per-file sheets."
        )
        summary_ta = (
            f"{len(excel_items)} Excel மற்றும் {len(media_items)} PDF/படம் கோப்புகள் Local Backend மூலம் ஒரே Excel ஆக இணைக்கப்பட்டன. "
            "Excel தாள்கள் அப்படியே நகலெடுக்கப்பட்டன; PDF உரை தனித்தனி தாள்களில் சேமிக்கப்பட்டது."
        )
        if warnings or unresolved_all or conflicts_all:
            summary_en += (
                f"\nReview required: {len(warnings)} warning(s), {len(unresolved_all)} unresolved, "
                f"{len(conflicts_all)} conflict(s). Open the 'Audit & Review' sheet."
            )
            summary_ta += "\nசரிபார்ப்பு தேவை: விவரங்களை 'Audit & Review' தாளில் பார்க்கவும்."
        out_bytes, out_name, stats = build_batch_workbook(
            excel_files=excel_items,
            plan_sheets=plan_sheets,
            media_manifest=manifest_media,
            source_index=source_index,
            edits=edits_all,
            conflicts=conflicts_all,
            summary_en=summary_en,
            summary_ta=summary_ta,
            warnings=warnings,
            unresolved=unresolved_all,
            provider_label="Local Backend (offline multi-file)",
            instruction=instruction_text,
        )
        return {
            "status": "completed",
            "mode": "multi_batch_local",
            "verification_status": "DRAFT",
            "filename": out_name,
            "file_base64": base64.b64encode(out_bytes).decode("ascii"),
            "provider": "Built-in Multi-file Engine",
            "summary_ta": f"'{out_name}' output உருவானது — சரிபார்ப்பு தேவை (review required). {summary_ta}",
            "summary_en": f"'{out_name}' output generated — review required. {summary_en}",
            "details": stats,
        }

    if ai_provider == "deepseek":
        if not ds_key:
            raise HTTPException(status_code=503, detail="DeepSeek API Key is required for the selected DeepSeek provider.")
        if model_pref == "deepseek-reasoner":
            ds_model = "deepseek-v4-pro"
        elif model_pref == "deepseek-chat":
            ds_model = "deepseek-flash"
        elif model_pref.startswith("deepseek-"):
            ds_model = model_pref
        else:
            ds_model = "deepseek-flash"
        provider_label = f"DeepSeek ({ds_model})"
        needs_vision = any(
            (i["kind"] == "image") or (i["kind"] == "pdf" and i["blank_pages"]) for i in media_items
        )
        if needs_vision and ds_model != "deepseek-flash":
            raise HTTPException(
                status_code=422,
                detail="Scanned PDF pages or images in a multi-file batch require DeepSeek Flash. Select DeepSeek Flash in Settings.",
            )
    else:
        if not gem_key:
            raise HTTPException(status_code=503, detail="Gemini API Key is required for the selected Google Gemini provider.")
        gem_model = model_pref if model_pref.startswith("gemini-") else "gemini-2.5-flash"
        provider_label = f"Gemini ({gem_model})"

    if media_items:
        quota_ok, quota_msg = check_ai_quota()
        if not quota_ok:
            raise HTTPException(status_code=429, detail=quota_msg)

    source_index_for_prompt = json.dumps(source_index, ensure_ascii=False, default=str)
    if len(source_index_for_prompt) > 20000:
        source_index_for_prompt = source_index_for_prompt[:20000] + "… (truncated index)"

    def _batch_prompt(file_label: str, page_label: str, text_block: str) -> str:
        return (
            "You are a civil engineering data extraction assistant. Extract structured data from the attached source "
            "according to the user's instruction.\n"
            "Return STRICT JSON ONLY with keys:\n"
            "- summary_en (string)\n"
            "- summary_ta (string)\n"
            "- pages_reviewed (array of 1-based page numbers actually reviewed for THIS source)\n"
            "- sources_used (array of source file names/pages used)\n"
            "- sheets (array of {name, headers, rows, notes, row_evidence, evidence})\n"
            "  row_evidence must align with rows: [{source_file, source_page}] using the 1-based page for every row.\n"
            "- edits (array of {target_file, sheet, cell, value, source_file, source_page, evidence, reason})\n"
            "  Include edits ONLY when the user explicitly asks to change an uploaded Excel cell. "
            "target_file is the uploaded Excel filename, sheet is its original sheet name, cell is A1. "
            "source_file/source_page/evidence identify where the value came from; source_page is mandatory and must be "
            "within the pages reviewed in this call for PDF/image sources.\n"
            "- conflicts (array of {source_file, source_page, sheet, cell, description, values})\n"
            "- unresolved (array of {source_file, source_page, reason})\n"
            "Rules:\n"
            "- Use only data visible in the source; never invent or guess missing numbers.\n"
            "- If sources disagree, never silently choose a value; list the conflict in conflicts.\n"
            "- Keep all rows and projects from the source; do not drop or merge unrelated rows.\n"
            "- If the source contains multiple projects or work names, create a separate sheet for each project.\n"
            "- headers is an array of column names; rows is an array of arrays with scalar values (numbers as numbers).\n"
            "- Excel formulas are allowed only when explicitly requested and must start with = and use real cell references.\n"
            "- Existing Excel formulas must never be overwritten by plain values.\n"
            "- Never output executable code, Python or macros.\n"
            "- Put unreadable or ambiguous data in unresolved with file and page.\n"
            f"User instruction: {instruction_text}\n"
            f"BATCH SOURCE INDEX (all attached files; read-only context): {source_index_for_prompt}\n"
            f"SOURCE FILE: {file_label}\n"
            f"PAGES: {page_label}\n"
            f"SOURCE TEXT:\n{text_block or '(no selectable text; use the attached page images)'}"
        )

    async def _call_deepseek_json(prompt: str, vision_parts: list[dict[str, Any]]) -> tuple[dict[str, Any] | None, str]:
        content: Any = (
            [{"type": "text", "text": prompt}] + vision_parts if vision_parts else prompt
        )
        payload: dict[str, Any] = {
            "model": ds_model,
            "messages": [{"role": "user", "content": content}],
            "thinking": {"type": "enabled" if ds_model == "deepseek-v4-pro" else "disabled"},
            "reasoning_effort": "high" if ds_model == "deepseek-v4-pro" else "none",
        }
        if ds_model == "deepseek-flash":
            payload["response_format"] = {"type": "json_object"}
            payload["temperature"] = 0
        try:
            async with make_async_client(timeout=120) as client:
                resp = await client.post(
                    "https://api.deepseek.com/chat/completions",
                    headers={"Authorization": f"Bearer {ds_key}"},
                    json=payload,
                )
            resp.raise_for_status()
            raw_txt = resp.json()["choices"][0]["message"]["content"]
            parsed = _parse_json_block(raw_txt)
            record_ai_usage("deepseek", "multi_batch", ok=True)
            return (parsed if isinstance(parsed, dict) else None), ("" if isinstance(parsed, dict) else "DeepSeek returned an invalid plan")
        except httpx.HTTPStatusError as exc:
            record_ai_usage("deepseek", "multi_batch", ok=False, quota_exceeded=(exc.response.status_code == 429))
            return None, f"DeepSeek HTTP {exc.response.status_code}"
        except httpx.HTTPError:
            record_ai_usage("deepseek", "multi_batch", ok=False)
            return None, "Could not reach DeepSeek"
        except (ValueError, KeyError, IndexError, TypeError):
            record_ai_usage("deepseek", "multi_batch", ok=False)
            return None, "DeepSeek returned an unexpected response format"

    async def _call_gemini_json(prompt: str, inline_parts: list[dict[str, Any]]) -> tuple[dict[str, Any] | None, str]:
        parts: list[dict[str, Any]] = [{"text": prompt}] + inline_parts
        payload = {
            "contents": [{"parts": parts}],
            "generationConfig": {"response_mime_type": "application/json", "temperature": 0},
        }
        try:
            async with make_async_client(timeout=120) as client:
                resp = await client.post(
                    f"https://generativelanguage.googleapis.com/v1beta/models/{gem_model}:generateContent",
                    params={"key": gem_key},
                    json=payload,
                )
            resp.raise_for_status()
            raw_txt = resp.json()["candidates"][0]["content"]["parts"][0]["text"]
            parsed = _parse_json_block(raw_txt)
            record_ai_usage("gemini", "multi_batch", ok=True)
            return (parsed if isinstance(parsed, dict) else None), ("" if isinstance(parsed, dict) else "Gemini returned an invalid plan")
        except httpx.HTTPStatusError as exc:
            record_ai_usage("gemini", "multi_batch", ok=False, quota_exceeded=(exc.response.status_code == 429))
            return None, f"Gemini HTTP {exc.response.status_code}"
        except httpx.HTTPError:
            record_ai_usage("gemini", "multi_batch", ok=False)
            return None, "Could not reach Gemini"
        except (ValueError, KeyError, IndexError, TypeError):
            record_ai_usage("gemini", "multi_batch", ok=False)
            return None, "Gemini returned an unexpected response format"

    def _collect_plan(
        parsed: dict[str, Any] | None,
        default_name: str,
        file_name: str,
        label: str,
        *,
        page_label: str = "",
        page_min: int | None = None,
        page_max: int | None = None,
        expected_pages: list[int] | None = None,
    ) -> bool:
        if not parsed:
            return False
        try:
            normalized = normalize_batch_plan(parsed, default_name=default_name)
        except ValueError as exc:
            warnings.append(f"{label}: AI plan could not be used ({exc}); deterministic fallback applied.")
            return False
        if normalized["summary_en"]:
            summaries_en.append(normalized["summary_en"])
        if normalized["summary_ta"]:
            summaries_ta.append(normalized["summary_ta"])
        unresolved_all.extend(normalized["unresolved"])
        for conflict in normalized["conflicts"]:
            if not conflict.get("source_file"):
                conflict["source_file"] = file_name
            if conflict.get("source_page") in (None, "") and page_label:
                conflict["source_page"] = page_label
            conflicts_all.append(conflict)
        for edit in normalized["edits"]:
            if not edit.get("source_file"):
                edit["source_file"] = file_name
            edit["requires_page"] = True
            edit["_page_min"] = page_min if page_min is not None else 1
            edit["_page_max"] = page_max if page_max is not None else (max(expected_pages) if expected_pages else 1)
            edits_all.append(edit)
        review_pages = normalized["pages_reviewed"] or list(expected_pages or [])
        review_sources = normalized["sources_used"] or [file_name]
        meta = review_map.setdefault(file_name, {"pages": set(), "sources": set()})
        meta["pages"].update(p for p in review_pages if isinstance(p, int) and not isinstance(p, bool))
        meta["sources"].update(str(s) for s in review_sources if s)
        for sheet in normalized["sheets"]:
            rows = sheet.get("rows") or []
            evidence = list(sheet.get("row_evidence") or [])
            default_evidence = {"source_file": file_name, "source_page": page_label or ""}
            while len(evidence) < len(rows):
                evidence.append(dict(default_evidence))
            evidence = evidence[: len(rows)]
            for item in evidence:
                if isinstance(item, dict):
                    if not item.get("source_file"):
                        item["source_file"] = file_name
                    if item.get("source_page") in (None, ""):
                        item["source_page"] = page_label or ""
            sheet["source_file"] = file_name
            sheet["page_label"] = page_label or ""
            sheet["row_evidence"] = evidence
            sheet["provenance"] = True
            existing = next((
                s for s in plan_sheets
                if s.get("source_file") == file_name
                and str(s.get("name", "")).strip().lower() == str(sheet.get("name", "")).strip().lower()
                and list(s.get("headers") or []) == list(sheet.get("headers") or [])
            ), None)
            if existing:
                existing["rows"].extend(rows)
                existing.setdefault("row_evidence", []).extend(evidence)
                if page_label and page_label not in str(existing.get("page_label") or ""):
                    existing["page_label"] = (str(existing.get("page_label") or "") + ", " + page_label).strip(", ")
                if sheet.get("notes"):
                    existing["notes"] = (existing.get("notes") or "") + "\n" + sheet["notes"]
            else:
                plan_sheets.append(sheet)
        if not normalized["sheets"]:
            warnings.append(f"{label}: AI returned no table rows; deterministic fallback applied.")
            return False
        return True

    def _fallback_media(item: dict[str, Any], label: str, error: str) -> None:
        warnings.append(f"{label}: AI extraction failed ({error or 'invalid response'}); deterministic fallback applied.")
        if item["kind"] == "pdf":
            if item["text_pages"]:
                plan_sheets.append(text_sheet_plan(item["name"], item["text_pages"]))
            else:
                plan_sheets.append(note_sheet_plan(
                    item["name"], "Scanned PDF",
                    f"AI extraction unavailable ({error or 'unknown error'}). Select DeepSeek Flash/Gemini and retry.",
                ))
        else:
            plan_sheets.append(note_sheet_plan(
                item["name"], "Image",
                f"AI extraction unavailable ({error or 'unknown error'}). Select DeepSeek Flash/Gemini and retry.",
            ))

    for item in media_items:
        name = item["name"]
        stem = Path(name).stem or "Source"
        if item["kind"] == "unreadable":
            plan_sheets.append(note_sheet_plan(name, "Unreadable file", item.get("reason", "Could not read file.")))
            warnings.append(f"{name}: {item.get('reason', 'Could not read file.')}")
            manifest_media.append({
                "name": name, "type": "PDF (unreadable)",
                "details": item.get("reason", "Could not read file."),
                "status": "Skipped with note",
            })
            continue
        if item["kind"] == "image":
            try:
                image_mime = Image.open(BytesIO(item["raw"])).get_format_mimetype()
            except Exception:
                image_mime = (item["mime"] or "image/jpeg").split(";")[0]
            if image_mime not in ("image/jpeg", "image/png", "image/webp", "image/gif"):
                reason = f"Unsupported image format ({image_mime or 'unknown'}). Use JPEG, PNG, WEBP or GIF."
                plan_sheets.append(note_sheet_plan(name, "Unsupported image", reason))
                warnings.append(f"{name}: {reason} Skipped without affecting other files.")
                manifest_media.append({
                    "name": name, "type": "Image", "details": reason, "status": "Skipped (unsupported image)",
                })
                continue
            if ai_provider == "deepseek" and len(item["raw"]) > 24 * 1024 * 1024:
                reason = "Image exceeds the 24 MB vision request limit."
                plan_sheets.append(note_sheet_plan(name, "Image too large", reason))
                warnings.append(f"{name}: {reason} Skipped without affecting other files.")
                manifest_media.append({
                    "name": name, "type": "Image", "details": reason, "status": "Skipped (too large)",
                })
                continue
            if ai_provider != "deepseek":
                inline_b64 = base64.b64encode(item["raw"]).decode("ascii")
                if len(inline_b64) > 18 * 1024 * 1024:
                    reason = "Image is too large for a single Gemini batch request."
                    plan_sheets.append(note_sheet_plan(name, "Image too large", reason))
                    warnings.append(f"{name}: {reason} Skipped without affecting other files.")
                    manifest_media.append({
                        "name": name, "type": "Image", "details": reason, "status": "Skipped (too large)",
                    })
                    continue
            try:
                prompt = _batch_prompt(name, "1 (single image)", "")
                if ai_provider == "deepseek":
                    vision_parts = [{
                        "type": "image_url",
                        "image_url": {"url": f"data:{image_mime};base64," + base64.b64encode(item["raw"]).decode("ascii")},
                    }]
                    parsed, err = await _call_deepseek_json(prompt, vision_parts)
                else:
                    parsed, err = await _call_gemini_json(prompt, [{
                        "inline_data": {"mime_type": image_mime, "data": inline_b64},
                    }])
            except Exception as exc:
                parsed, err = None, f"{type(exc).__name__}: {exc}"
            ok = _collect_plan(
                parsed, f"{stem} Extracted", name, name,
                page_label="1", page_min=1, page_max=1, expected_pages=[1],
            )
            if not ok:
                _fallback_media(item, name, err)
            manifest_media.append({
                "name": name, "type": "Image",
                "details": "AI table extraction" if ok else "Fallback sheet",
                "status": "Extracted" if ok else "AI unavailable",
            })
            continue

        # PDF: process in <=30-page windows so long scanned documents never collapse.
        text_by_page = {p: t for p, t in item["text_pages"]}
        blank_set = set(item["blank_pages"])
        total_pages = max(1, int(item["total_pages"]))
        window_size = 30
        page_start = 1
        any_ok = False
        any_failed = False
        while page_start <= total_pages:
            page_end = min(total_pages, page_start + window_size - 1)
            page_label = f"{page_start}-{page_end} of {total_pages}"
            subset_text = "\n\n".join(
                f"--- PAGE {p} ---\n{text_by_page[p]}"
                for p in range(page_start, page_end + 1) if p in text_by_page
            )
            blank_subset = [p for p in range(page_start, page_end + 1) if p in blank_set]
            default_name = f"{stem} p{page_start}-{page_end}" if total_pages > window_size else f"{stem} Extracted"
            parsed: dict[str, Any] | None = None
            err = ""
            try:
                if ai_provider == "deepseek":
                    prompt = _batch_prompt(name, page_label, subset_text)
                    vision_parts: list[dict[str, Any]] = []
                    if blank_subset:
                        vision_parts = _deepseek_pdf_image_parts(item["raw"], blank_subset)
                    parsed, err = await _call_deepseek_json(prompt, vision_parts)
                else:
                    subset_bytes = item["raw"]
                    if total_pages > window_size or page_start > 1 or page_end < total_pages:
                        try:
                            subset_bytes = _pdf_page_subset_bytes(item["raw"], page_start, page_end)
                        except Exception as exc:
                            raise ValueError(f"Could not split PDF pages {page_label}: {exc}") from exc
                    encoded = base64.b64encode(subset_bytes).decode("ascii")
                    if len(encoded) > 18 * 1024 * 1024:
                        raise ValueError(
                            f"PDF pages {page_label} exceed the Gemini batch size limit; split the PDF or compress it."
                        )
                    prompt = _batch_prompt(name, page_label, subset_text)
                    parsed, err = await _call_gemini_json(prompt, [{
                        "inline_data": {"mime_type": "application/pdf", "data": encoded},
                    }])
            except Exception as exc:
                parsed, err = None, str(exc) or f"{type(exc).__name__}: extraction failed"
            ok = _collect_plan(
                parsed, default_name, name, f"{name} ({page_label})",
                page_label=page_label,
                page_min=page_start,
                page_max=page_end,
                expected_pages=list(range(page_start, page_end + 1)),
            )
            if ok:
                any_ok = True
            else:
                any_failed = True
                _fallback_media({
                    **item,
                    "text_pages": [
                        (p, text_by_page[p]) for p in range(page_start, page_end + 1) if p in text_by_page
                    ],
                }, f"{name} ({page_label})", err)
            page_start = page_end + 1
        manifest_media.append({
            "name": name, "type": "PDF",
            "details": f"{total_pages} page(s); {len(item['blank_pages'])} scanned page(s)",
            "status": "Extracted" if any_ok and not any_failed else ("Partial/fallback" if any_ok else "Fallback sheet"),
        })

    if summaries_en:
        summary_en = (
            f"Processed {len(excel_items)} Excel and {len(media_items)} PDF/image file(s). "
            "Excel sheets were copied intact; source tables were extracted into project-wise sheets.\n\n"
            + "\n\n".join(summaries_en)
        )
    else:
        summary_en = (
            f"Combined {len(excel_items)} Excel and {len(media_items)} PDF/image file(s) into one workbook. "
            "Excel sheets were copied intact."
        )
    if summaries_ta:
        summary_ta = (
            f"{len(excel_items)} Excel மற்றும் {len(media_items)} PDF/படம் கோப்புகள் ஒரே workbook ஆக இணைக்கப்பட்டன. "
            "Excel தாள்கள் அப்படியே நகலெடுக்கப்பட்டன; PDF/படம் தரவுகள் தனித்தனி தாள்களாக எடுக்கப்பட்டன.\n\n"
            + "\n\n".join(summaries_ta)
        )
    else:
        summary_ta = (
            f"{len(excel_items)} Excel மற்றும் {len(media_items)} PDF/படம் கோப்புகள் ஒரே workbook ஆக இணைக்கப்பட்டன. "
            "Excel தாள்கள் அப்படியே நகலெடுக்கப்பட்டன."
        )
    if warnings or unresolved_all or conflicts_all:
        summary_en += (
            f"\nReview required: {len(warnings)} warning(s), {len(unresolved_all)} unresolved, "
            f"{len(conflicts_all)} conflict(s). Open the 'Audit & Review' sheet."
        )
        summary_ta += "\nசரிபார்ப்பு தேவை: விவரங்களை 'Audit & Review' தாளில் பார்க்கவும்."

    for entry in source_index:
        meta = review_map.get(str(entry.get("name", "")))
        if meta:
            entry["pages_reviewed"] = sorted(meta.get("pages") or [])
            entry["sources_used"] = sorted(meta.get("sources") or [])

    out_bytes, out_name, stats = build_batch_workbook(
        excel_files=excel_items,
        plan_sheets=plan_sheets,
        media_manifest=manifest_media,
        source_index=source_index,
        edits=edits_all,
        conflicts=conflicts_all,
        summary_en=summary_en,
        summary_ta=summary_ta,
        warnings=warnings,
        unresolved=unresolved_all,
        provider_label=provider_label,
        instruction=instruction_text,
    )
    return {
        "status": "completed",
        "mode": "multi_batch",
        "verification_status": "DRAFT",
        "filename": out_name,
        "file_base64": base64.b64encode(out_bytes).decode("ascii"),
        "provider": provider_label,
        "summary_ta": f"'{out_name}' AI output உருவானது — சரிபார்ப்பு தேவை (review required). {summary_ta}",
        "summary_en": f"'{out_name}' AI output generated — review required. {summary_en}",
        "details": stats,
    }


@app.post("/api/v1/simple-process")
async def simple_process_endpoint(
    request: Request,
    files: list[UploadFile] = File(default=[]),
    instruction: str = Form(""),
):
    """One-click Simple Mode pipeline: accepts Excel/PDF/Image + plain instruction and returns completed .xlsx + summary."""
    from template_studio import (
        explain_workbook_with_ai,
        extract_all_sheet_rows,
        generate_custom_excel,
        inspect_workbook_deep,
    )

    ai_provider, model_pref, session_deepseek, session_gemini = _request_ai_selection(request)
    ds_key = (session_deepseek or os.getenv("DEEPSEEK_API_KEY", "").strip()) if ai_provider == "deepseek" else ""
    gem_key = (session_gemini or os.getenv("GEMINI_API_KEY", "").strip()) if ai_provider == "gemini" else ""

    # Explicit provider selection is the master switch: no silent background fallback
    # to another provider when the selected one has no key.
    explicit_provider = (request.headers.get("X-AI-Provider") or "").strip().lower()
    explicit_model_pref = (request.headers.get("X-Model-Preference") or "").strip().lower()
    if explicit_provider or explicit_model_pref:
        if ai_provider == "deepseek" and not ds_key:
            raise HTTPException(
                status_code=503,
                detail="DeepSeek API Key is required for the selected DeepSeek provider. Add it in Settings or select Local Backend.",
            )
        if ai_provider == "gemini" and not gem_key:
            raise HTTPException(
                status_code=503,
                detail="Gemini API Key is required for the selected Google Gemini provider. Add it in Settings or select Local Backend.",
            )

    uploaded = [f for f in files if f and f.filename]
    excel_files = [f for f in uploaded if Path(f.filename or "").suffix.lower() in (".xls", ".xlsx")]
    media_files = [f for f in uploaded if Path(f.filename or "").suffix.lower() in (".jpg", ".jpeg", ".png", ".webp", ".pdf")]
    unsupported = [f.filename for f in uploaded if f not in excel_files and f not in media_files]
    if unsupported:
        raise HTTPException(status_code=415, detail=f"Unsupported file type(s): {', '.join(unsupported)}")
    total_files = len(uploaded)
    is_single_pdf_and_excel = (
        len(excel_files) == 1
        and len(media_files) == 1
        and ((media_files[0].filename or "").lower().endswith(".pdf") or (media_files[0].content_type or "").lower() == "application/pdf")
    )
    is_two_excel_reconcile = len(excel_files) == 2 and len(media_files) == 0 and total_files == 2
    if total_files >= 2 and not (is_single_pdf_and_excel or is_two_excel_reconcile):
        return await _run_multi_file_batch(
            excel_files, media_files, instruction, ai_provider, model_pref, ds_key, gem_key
        )
    if excel_files and media_files:
        from pdf_excel_editor import apply_edit_plan_to_copy, inspect_reference_workbook

        excel_f = excel_files[0]
        pdf_f = media_files[0]
        excel_raw = await _read_upload_limited(excel_f, MAX_UPLOAD_BYTES, excel_f.filename or "Reference Excel")
        pdf_raw = await _read_upload_limited(pdf_f, 40 * 1024 * 1024, pdf_f.filename or "Source PDF")
        pdf_pages, blank_pages, total_pdf_pages = _inspect_pdf_pages_strict(pdf_raw)

        if ai_provider == "builtin":
            raise HTTPException(
                status_code=422,
                detail="PDF Source + Excel Reference editing requires selecting DeepSeek or Google Gemini in Settings.",
            )
        if ai_provider == "deepseek":
            if blank_pages and model_pref != "deepseek-flash":
                sample_blanks = ", ".join(str(p) for p in blank_pages[:10])
                raise HTTPException(
                    status_code=422,
                    detail=(
                        f"This PDF contains scanned/image-only page(s) ({sample_blanks or 'all pages'}) with no selectable text. "
                        "Select DeepSeek Flash or Google Gemini for vision PDF extraction."
                    ),
                )
            if not ds_key:
                raise HTTPException(
                    status_code=503,
                    detail="DeepSeek API Key is required for the selected DeepSeek provider.",
                )
        elif ai_provider == "gemini":
            if not gem_key:
                raise HTTPException(
                    status_code=503,
                    detail="Gemini API Key is required for the selected Google Gemini provider.",
                )
        else:
            raise HTTPException(
                status_code=422,
                detail="Select DeepSeek or Google Gemini in Settings for PDF Source + Excel Reference editing.",
            )

        wb_spec = inspect_reference_workbook(excel_raw, excel_f.filename or "reference.xlsx")
        if wb_spec.get("has_truncated_sheets"):
            trunc_info = ", ".join(
                f"{s['sheet']} ({s['omitted_cell_count']} cells omitted)"
                for s in wb_spec["sheets"]
                if s.get("truncated")
            )
            raise HTTPException(
                status_code=422,
                detail=f"Reference workbook exceeds complete inspection coverage: {trunc_info}. Split into smaller sheets/workbooks so no cells are silently omitted.",
            )
        edit_prompt = (
            "You are a Civil Engineering Excel editor. Read the SOURCE PDF and the REFERENCE EXCEL workbook structure.\n"
            "Return STRICT JSON ONLY with keys:\n"
            "- summary_en (string)\n"
            "- summary_ta (string)\n"
            "- pages_reviewed (array containing every inspected 1-based PDF page number)\n"
            "- edits (array of {sheet, cell, value, source_page, reason})\n"
            "- unresolved (array of {description, source_page, reason})\n"
            "Rules:\n"
            "- NEVER invent missing or ambiguous numbers; put them in 'unresolved'.\n"
            f"- Inspect every PDF page 1 through {total_pdf_pages}; pages_reviewed must contain each exactly once.\n"
            "- NEVER write into non-anchor merged cells.\n"
            "- Only reference sheets and valid A1 cell coordinates.\n"
            "- Preserve existing formulas. Change inputs instead of replacing formulas with totals.\n"
            "- For requested formulas use Excel strings starting with = and actual sheet/cell references. Put uncertain targets in unresolved.\n"
            "- Never output Python or executable code.\n"
            f"User instruction: {instruction or 'Update the reference Excel workbook using exact values from the source PDF.'}\n"
            f"Reference workbook: {json.dumps(wb_spec, ensure_ascii=False)}"
        )

        quota_ok, quota_msg = check_ai_quota()
        if not quota_ok:
            raise HTTPException(status_code=429, detail=quota_msg)
        if ai_provider == "deepseek":
            if model_pref == "deepseek-reasoner":
                ds_model = "deepseek-v4-pro"
            elif model_pref == "deepseek-chat":
                ds_model = "deepseek-flash"
            elif model_pref.startswith("deepseek-"):
                ds_model = model_pref
            else:
                ds_model = "deepseek-flash"
            joined_pdf = "\n\n".join(f"--- PAGE {pno} ---\n{txt}" for pno, txt in pdf_pages)
            user_parts: list[dict[str, Any]] = [{"type": "text", "text": f"{edit_prompt}\n\nSOURCE PDF TEXT ({len(pdf_pages)} pages):\n{joined_pdf}"}]
            if blank_pages:
                user_parts.extend(_deepseek_pdf_image_parts(pdf_raw, blank_pages))
            payload_ds: dict[str, Any] = {
                "model": ds_model,
                "messages": [{"role": "user", "content": user_parts}],
                "thinking": {"type": "enabled" if ds_model == "deepseek-v4-pro" else "disabled"},
                "reasoning_effort": "high" if ds_model == "deepseek-v4-pro" else "none",
            }
            if ds_model == "deepseek-flash":
                payload_ds["response_format"] = {"type": "json_object"}
                payload_ds["temperature"] = 0
            try:
                async with make_async_client(timeout=120) as client:
                    resp = await client.post(
                        "https://api.deepseek.com/chat/completions",
                        headers={"Authorization": f"Bearer {ds_key}"},
                        json=payload_ds,
                    )
                resp.raise_for_status()
                raw_txt = resp.json()["choices"][0]["message"]["content"]
            except httpx.HTTPStatusError as exc:
                record_ai_usage("deepseek", "pdf_excel_edit", ok=False, quota_exceeded=(exc.response.status_code == 429))
                raise HTTPException(status_code=502, detail=f"DeepSeek request failed: HTTP {exc.response.status_code}") from exc
            except httpx.HTTPError as exc:
                record_ai_usage("deepseek", "pdf_excel_edit", ok=False)
                raise HTTPException(status_code=502, detail="Could not reach DeepSeek. Check connectivity and retry.") from exc
            except (ValueError, KeyError, IndexError, TypeError) as exc:
                record_ai_usage("deepseek", "pdf_excel_edit", ok=False)
                raise HTTPException(status_code=502, detail="DeepSeek returned an unexpected response format.") from exc
            try:
                edit_plan = _parse_json_block(raw_txt)
            except (ValueError, TypeError) as exc:
                record_ai_usage("deepseek", "pdf_excel_edit", ok=False)
                raise HTTPException(status_code=422, detail="DeepSeek returned an invalid edit plan (not valid JSON).") from exc
            provider_used = f"DeepSeek ({ds_model})"
            record_ai_usage("deepseek", "pdf_excel_edit", ok=True)
        else:
            gem_model = model_pref if model_pref.startswith("gemini-") else "gemini-2.5-flash"
            parts: list[dict[str, Any]] = [
                {"text": edit_prompt},
                {"inline_data": {"mime_type": "application/pdf", "data": base64.b64encode(pdf_raw).decode("ascii")}},
            ]
            payload_gem = {
                "contents": [{"parts": parts}],
                "generationConfig": {"response_mime_type": "application/json", "temperature": 0},
            }
            try:
                async with make_async_client(timeout=120) as client:
                    resp = await client.post(
                        f"https://generativelanguage.googleapis.com/v1beta/models/{gem_model}:generateContent",
                        params={"key": gem_key},
                        json=payload_gem,
                    )
                resp.raise_for_status()
                raw_txt = resp.json()["candidates"][0]["content"]["parts"][0]["text"]
            except httpx.HTTPStatusError as exc:
                record_ai_usage("gemini", "pdf_excel_edit", ok=False, quota_exceeded=(exc.response.status_code == 429))
                raise HTTPException(status_code=502, detail=f"Gemini request failed: HTTP {exc.response.status_code}") from exc
            except httpx.HTTPError as exc:
                record_ai_usage("gemini", "pdf_excel_edit", ok=False)
                raise HTTPException(status_code=502, detail="Could not reach Gemini. Check connectivity and retry.") from exc
            except (ValueError, KeyError, IndexError, TypeError) as exc:
                record_ai_usage("gemini", "pdf_excel_edit", ok=False)
                raise HTTPException(status_code=502, detail="Gemini returned an unexpected response format.") from exc
            try:
                edit_plan = _parse_json_block(raw_txt)
            except (ValueError, TypeError) as exc:
                record_ai_usage("gemini", "pdf_excel_edit", ok=False)
                raise HTTPException(status_code=422, detail="Gemini returned an invalid edit plan (not valid JSON).") from exc
            provider_used = f"Gemini ({gem_model})"
            record_ai_usage("gemini", "pdf_excel_edit", ok=True)

        if not isinstance(edit_plan, dict) or not isinstance(edit_plan.get("edits"), list):
            raise HTTPException(status_code=422, detail="AI edit plan must be a JSON object with an edits array.")
        pages_reviewed = edit_plan.get("pages_reviewed")
        expected_pages = list(range(1, total_pdf_pages + 1))
        coverage_complete = (
            isinstance(pages_reviewed, list)
            and not any(isinstance(page, bool) or not isinstance(page, int) for page in pages_reviewed)
            and sorted(set(pages_reviewed)) == expected_pages
            and len(pages_reviewed) == len(expected_pages)
        )
        out_bytes, out_name, report = apply_edit_plan_to_copy(
            excel_raw,
            excel_f.filename or "reference.xlsx",
            edit_plan,
            total_pdf_pages=total_pdf_pages,
            force_draft=not coverage_complete,
        )
        report["pdf_pages_reviewed"] = pages_reviewed if isinstance(pages_reviewed, list) else []
        report["pdf_page_coverage_complete"] = coverage_complete
        status_tag = report["verification_status"]
        base_en = edit_plan.get("summary_en") or f"Updated copy of {excel_f.filename} from {pdf_f.filename}."
        base_ta = edit_plan.get("summary_ta") or f"{pdf_f.filename} அடிப்படையில் {excel_f.filename} நகல் புதுப்பிக்கப்பட்டது."
        stats_en = f"\nStatus: {status_tag} | Applied: {report['applied_count']} | Rejected: {report['rejected_count']} | Unresolved: {report['unresolved_count']}"
        stats_ta = f"\nநிலை: {status_tag} | Applied: {report['applied_count']} | Rejected: {report['rejected_count']} | Unresolved: {report['unresolved_count']}"
        return {
            "status": "completed",
            "mode": "pdf_excel_edit",
            "verification_status": status_tag,
            "filename": out_name,
            "file_base64": base64.b64encode(out_bytes).decode("ascii"),
            "provider": provider_used,
            "summary_en": base_en + stats_en,
            "summary_ta": base_ta + stats_ta,
            "details": report,
        }
    # Case 1: 2 Excel files -> Bill Form & Estimate Reconciliation (auto-detect order)
    if len(excel_files) == 2:
        f1, f2 = excel_files[0], excel_files[1]
        b1 = await _read_upload_limited(f1, MAX_UPLOAD_BYTES, f1.filename or "Excel 1")
        b2 = await _read_upload_limited(f2, MAX_UPLOAD_BYTES, f2.filename or "Excel 2")
        p1 = inspect_workbook_deep(b1, f1.filename or "file1.xlsx")
        p2 = inspect_workbook_deep(b2, f2.filename or "file2.xlsx")
        t1 = (p1.get("workbook_type") or "").lower()
        t2 = (p2.get("workbook_type") or "").lower()
        n1 = (f1.filename or "").lower()
        n2 = (f2.filename or "").lower()
        if not any(word in instruction.lower() for word in ("reconcile", "reconciliation", "ஒப்பிட்டு சரிபார்")) and not (
            any(k in t1 + n1 + t2 + n2 for k in ("bill", "completion"))
            and any(k in t1 + n1 + t2 + n2 for k in ("estimate", "abstract"))
        ):
            await f1.seek(0)
            await f2.seek(0)
            return await _run_multi_file_batch(excel_files, [], instruction, ai_provider, model_pref, ds_key, gem_key)
        f1_is_bill = any(k in t1 or k in n1 for k in ("bill", "completion")) and "est" not in n1
        f2_is_est = any(k in t2 or k in n2 for k in ("estimate", "abstract", "est")) and "bill" not in n2
        if f1_is_bill or f2_is_est:
            est_f, est_bytes, bill_f, bill_bytes = f2, b2, f1, b1
        else:
            est_f, est_bytes, bill_f, bill_bytes = f1, b1, f2, b2
        est_ext = Path(est_f.filename or ".xlsx").suffix.lower()
        bill_ext = Path(bill_f.filename or ".xlsx").suffix.lower()
        with tempfile.TemporaryDirectory() as tmp:
            est_p = Path(tmp) / f"est{est_ext}"
            bill_p = Path(tmp) / f"bill{bill_ext}"
            out_p = Path(tmp) / "Simple_Reconciled_Output.xlsx"
            est_p.write_bytes(est_bytes)
            bill_p.write_bytes(bill_bytes)
            try:
                summary = reconcile_workbooks(str(est_p), str(bill_p), str(out_p))
            except ValueError as exc:
                raise HTTPException(status_code=422, detail=str(exc)) from exc
            out_bytes = out_p.read_bytes()
        prefix = "VERIFIED" if summary.get("export_verified") else "DRAFT"
        out_name = f"{prefix}_Simple_Reconciled_{datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx"
        return {
            "status": "completed",
            "mode": "reconcile",
            "filename": out_name,
            "file_base64": base64.b64encode(out_bytes).decode("ascii"),
            "provider": "Python + Audit Engine",
            "summary_ta": f"இரண்டு Excel கோப்புகளும் இணைக்கப்பட்டு '{out_name}' தயாராகிவிட்டது (Matched: {summary.get('matched_items', 0)}, Verified: {summary.get('export_verified')}).",
            "summary_en": f"Reconciled {est_f.filename} + {bill_f.filename} -> {out_name} (Matched: {summary.get('matched_items', 0)}, Verified: {summary.get('export_verified')}).",
            "details": summary,
        }

    if len(excel_files) == 1 and not media_files and ai_provider in ("deepseek", "gemini"):
        return await _edit_excel_reference_only(
            excel_files[0], instruction, ai_provider, model_pref, ds_key if ai_provider == "deepseek" else gem_key
        )

    # Case 2: 1 Excel file -> Deep Inspect + AI Explain + Customize + Generate Separate .xlsx
    if len(excel_files) == 1:
        f = excel_files[0]
        raw = await _read_upload_limited(f, MAX_UPLOAD_BYTES, "Excel file")
        prof = inspect_workbook_deep(raw, f.filename or "workbook.xlsx")
        tpl = prof["default_template"]
        low_inst = (instruction or "").lower()
        applied_notes = []
        if "remark" in low_inst:
            tpl["sheets"][0]["columns"].append({
                "key": "remarks", "label": "Remarks", "align": "left", "width": 20,
                "number_format": "@", "decimals": 0, "formula_template": "none", "custom_formula": "", "font_bold": False,
            })
            applied_notes.append("Added Remarks column")
        if "2 decimal" in low_inst or "இரண்டு" in low_inst:
            tpl["rounding"] = {"decimals": 2, "mode": "round"}
            applied_notes.append("Set 2-decimal precision")
        if "landscape" in low_inst:
            tpl["print_settings"]["orientation"] = "landscape"
            applied_notes.append("Set Landscape print layout")

        ai_exp = await explain_workbook_with_ai(
            prof,
            action="explain",
            user_prompt=instruction,
            deepseek_key_override=session_deepseek,
            gemini_key_override=session_gemini,
            model_preference=model_pref,
        )

        rows_data = extract_all_sheet_rows(raw, f.filename or "workbook.xlsx", sheet_index=0)
        rows_data = [row for row in rows_data if not _is_summary_total_row(row)]
        out_stream = generate_custom_excel(tpl, rows_data=rows_data)
        out_name = f"{Path(f.filename or 'Custom').stem}_Output_{datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx"
        note_str = f" ({', '.join(applied_notes)})" if applied_notes else ""
        return {
            "status": "completed",
            "mode": "excel_custom",
            "filename": out_name,
            "file_base64": base64.b64encode(out_stream.getvalue()).decode("ascii"),
            "provider": ai_exp.get("provider", "Built-in"),
            "summary_ta": f"'{f.filename}' ஆய்வு செய்யப்பட்டு '{out_name}' உருவாக்கப்பட்டது{note_str}.\n\n{ai_exp.get('tamil', '')}",
            "summary_en": f"Processed '{f.filename}' -> '{out_name}'{note_str}.\n\n{ai_exp.get('english', '')}",
        }

    # Case 3: PDF / Image -> DeepSeek PDF Text Analysis (when text PDF + DeepSeek key) OR Gemini Vision
    if media_files:
        f0 = media_files[0]
        raw = await _read_upload_limited(f0, 40 * 1024 * 1024, "Media file")
        is_pdf = (f0.filename or "").lower().endswith(".pdf") or f0.content_type == "application/pdf"
        if is_pdf:
            pdf_pages, blank_pages, total_pages = _inspect_pdf_pages_strict(raw)
            if pdf_pages and not blank_pages and ds_key and ai_provider == "deepseek":
                if model_pref == "deepseek-reasoner":
                    ds_model = "deepseek-v4-pro"
                elif model_pref == "deepseek-chat":
                    ds_model = "deepseek-flash"
                elif model_pref.startswith("deepseek-"):
                    ds_model = model_pref
                else:
                    ds_model = "deepseek-flash"
                joined_pdf = "\n\n".join(f"--- PAGE {pno} ---\n{txt}" for pno, txt in pdf_pages)
                ds_prompt = (
                    f"Extract civil engineering M-Book / Estimate / Bill items from this PDF text. "
                    f"Return JSON with keys: summary_ta (Tamil explanation), summary_en (English explanation), "
                    f"rows (list of {{description, nos_1, operator, nos_2, length, breadth, depth, direct_qty, source_page}}).\n"
                    f"User instruction: {instruction or 'Analyze PDF and extract measurements'}\n\n{joined_pdf}"
                )
                payload_ds: dict[str, Any] = {
                    "model": ds_model,
                    "messages": [{"role": "user", "content": ds_prompt}],
                    "thinking": {"type": "enabled" if ds_model == "deepseek-v4-pro" else "disabled"},
                    "reasoning_effort": "high" if ds_model == "deepseek-v4-pro" else "none",
                }
                if ds_model == "deepseek-flash":
                    payload_ds["response_format"] = {"type": "json_object"}
                    payload_ds["temperature"] = 0
                quota_ok, quota_msg = check_ai_quota()
                if not quota_ok:
                    raise HTTPException(status_code=429, detail=quota_msg)
                try:
                    async with make_async_client(timeout=90) as client:
                        resp = await client.post(
                            "https://api.deepseek.com/chat/completions",
                            headers={"Authorization": f"Bearer {ds_key}"},
                            json=payload_ds,
                        )
                    resp.raise_for_status()
                    raw_txt = resp.json()["choices"][0]["message"]["content"]
                except httpx.HTTPStatusError as exc:
                    record_ai_usage("deepseek", "pdf_deep_analysis", ok=False, quota_exceeded=(exc.response.status_code == 429))
                    raise HTTPException(status_code=502, detail=f"DeepSeek request failed: HTTP {exc.response.status_code}") from exc
                except httpx.HTTPError as exc:
                    record_ai_usage("deepseek", "pdf_deep_analysis", ok=False)
                    raise HTTPException(status_code=502, detail="Could not reach DeepSeek. Check connectivity and retry.") from exc
                except (ValueError, KeyError, IndexError, TypeError) as exc:
                    record_ai_usage("deepseek", "pdf_deep_analysis", ok=False)
                    raise HTTPException(status_code=502, detail="DeepSeek returned an unexpected response format.") from exc
                try:
                    parsed = _parse_json_block(raw_txt)
                except (ValueError, TypeError) as exc:
                    record_ai_usage("deepseek", "pdf_deep_analysis", ok=False)
                    raise HTTPException(status_code=422, detail="DeepSeek returned an invalid analysis result (not valid JSON).") from exc
                rows = parsed.get("rows") or []
                rows = _rows_with_source_file(rows, f0.filename or "source.pdf")
                out_name = None
                file_b64 = None
                if rows:
                    mbook_payload = {
                        "header": {"corporation": "ERODE CITY MUNICIPAL CORPORATION", "zone": "ZONE-III", "work_name": Path(f0.filename or "PDF").stem, "sheet_title": "PDF Extracted M-Book"},
                        "items": [{"sl_no": 1, "specification": instruction or f"Extracted from {f0.filename}", "pages": [{"page_name": "Page 1", "measurements": rows}]}],
                    }
                    out_stream = engine.generate(mbook_payload)
                    out_name = f"{Path(f0.filename or 'PDF').stem}_Output_{datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx"
                    file_b64 = base64.b64encode(out_stream.getvalue()).decode("ascii")
                record_ai_usage("deepseek", "pdf_deep_analysis", ok=True)
                return {
                    "status": "completed",
                    "mode": "pdf_deepseek",
                    "filename": out_name,
                    "file_base64": file_b64,
                    "provider": f"DeepSeek ({ds_model})",
                    "summary_ta": parsed.get("summary_ta") or f"'{f0.filename}' PDF ({len(pdf_pages)} பக்கங்கள்) DeepSeek மூலம் ஆய்வு செய்யப்பட்டது.",
                    "summary_en": parsed.get("summary_en") or f"Analyzed '{f0.filename}' PDF ({len(pdf_pages)} page(s)) via DeepSeek.",
                }
            if pdf_pages and not gem_key and ai_provider != "deepseek":
                preview_txt = "\n".join(f"Page {p}: {t[:300]}" for p, t in pdf_pages[:4])
                return {
                    "status": "completed",
                    "mode": "pdf_builtin",
                    "filename": None,
                    "file_base64": None,
                    "provider": "Built-in PDF Reader",
                    "summary_ta": f"'{f0.filename}' PDF-ல் {len(pdf_pages)} பக்கங்கள் உள்ளன. AI பகுப்பாய்வுக்கு Settings-ல் DeepSeek API Key சேர்க்கவும்.\n\n{preview_txt}",
                    "summary_en": f"'{f0.filename}' has {len(pdf_pages)} text page(s). Add DeepSeek API Key in Settings for deep AI extraction.\n\n{preview_txt}",
                }

        if ai_provider == "deepseek":
            if model_pref != "deepseek-flash":
                raise HTTPException(status_code=422, detail="Select DeepSeek Flash for scanned PDF or image vision.")
            if not ds_key:
                raise HTTPException(status_code=503, detail="DeepSeek API Key is required for vision extraction.")
            quota_ok, quota_msg = check_ai_quota()
            if not quota_ok:
                raise HTTPException(status_code=429, detail=quota_msg)
            prompt_ds = ("Extract all civil M-Book measurement rows from every supplied image. "
                         "Return JSON with rows containing description, nos_1, operator, nos_2, length, breadth, depth, direct_qty, source_page, confidence. "
                         "Do not invent unclear digits. User instruction: " + (instruction or "Extract all rows"))
            parts_ds: list[dict[str, Any]] = [{"type": "text", "text": prompt_ds}]
            if is_pdf:
                from pypdf import PdfReader
                page_count = len(PdfReader(BytesIO(raw)).pages)
                parts_ds.extend(_deepseek_pdf_image_parts(raw, list(range(1, page_count + 1))))
            else:
                image_mime = Image.open(BytesIO(raw)).get_format_mimetype()
                if image_mime not in ("image/jpeg", "image/png", "image/webp", "image/gif"):
                    raise HTTPException(status_code=415, detail="DeepSeek Flash supports JPEG, PNG, WEBP or GIF images.")
                if len(raw) > 24 * 1024 * 1024:
                    raise HTTPException(status_code=413, detail="Image exceeds DeepSeek vision request size.")
                parts_ds.append({"type": "image_url", "image_url": {"url": f"data:{image_mime};base64," + base64.b64encode(raw).decode("ascii")}})
            try:
                async with make_async_client(timeout=120) as client:
                    resp = await client.post("https://api.deepseek.com/chat/completions",
                        headers={"Authorization": f"Bearer {ds_key}"},
                        json={"model": "deepseek-flash", "messages": [{"role": "user", "content": parts_ds}], "response_format": {"type": "json_object"}, "temperature": 0})
                resp.raise_for_status()
                extracted = _parse_json_block(resp.json()["choices"][0]["message"]["content"])
            except httpx.HTTPStatusError as exc:
                record_ai_usage("deepseek", "vision_extract", ok=False, quota_exceeded=exc.response.status_code == 429)
                raise HTTPException(status_code=502, detail=f"DeepSeek vision request failed: HTTP {exc.response.status_code}") from exc
            except (httpx.HTTPError, ValueError, KeyError, IndexError, TypeError) as exc:
                record_ai_usage("deepseek", "vision_extract", ok=False)
                raise HTTPException(status_code=502, detail="DeepSeek vision response failed.") from exc
            rows = _rows_with_source_file(extracted.get("rows") or [], f0.filename or "scan")
            mbook_payload = {"header": {"corporation": "ERODE CITY MUNICIPAL CORPORATION", "zone": "ZONE-III", "work_name": Path(f0.filename or "Scan").stem, "sheet_title": "Extracted M-Book"},
                "items": [{"sl_no": 1, "specification": instruction or f"Extracted from {f0.filename}", "pages": [{"page_name": "Page 1", "measurements": rows}]}]}
            out_stream = engine.generate(mbook_payload)
            out_name = f"MBook_Extracted_{datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx"
            record_ai_usage("deepseek", "vision_extract", ok=True)
            return {"status": "completed", "mode": "vision_extract", "filename": out_name,
                "file_base64": base64.b64encode(out_stream.getvalue()).decode("ascii"), "provider": "DeepSeek (deepseek-flash)",
                "summary_ta": f"'{f0.filename}' இலிருந்து {len(rows)} வரிகள் எடுக்கப்பட்டன.",
                "summary_en": f"Extracted {len(rows)} row(s) from '{f0.filename}'."}
        if not gem_key:
            raise HTTPException(status_code=503, detail="Scanned PDF/Image extraction requires GEMINI_API_KEY (or DeepSeek API Key for text PDFs).")
        quota_ok, quota_msg = check_ai_quota()
        if not quota_ok:
            raise HTTPException(status_code=429, detail=quota_msg)
        mime = f0.content_type or ("application/pdf" if is_pdf else "image/jpeg")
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
        prompt = f"Extract civil M-Book measurements accurately. Never invent missing digits. User note: {instruction or 'Extract all rows'}"
        payload = {"contents": [{"parts": [{"text": prompt}, {"inline_data": {"mime_type": mime, "data": base64.b64encode(raw).decode("ascii")}}]}], "generationConfig": {"response_mime_type": "application/json", "response_schema": schema}}
        gem_model = model_pref if model_pref.startswith("gemini-") else "gemini-2.5-flash"
        try:
            async with make_async_client(timeout=120) as client:
                resp = await client.post(f"https://generativelanguage.googleapis.com/v1beta/models/{gem_model}:generateContent", params={"key": gem_key}, json=payload)
            resp.raise_for_status()
            raw_gem_text = resp.json()["candidates"][0]["content"]["parts"][0]["text"]
        except httpx.HTTPStatusError as exc:
            record_ai_usage("gemini", "vision_extract", ok=False, quota_exceeded=(exc.response.status_code == 429))
            raise HTTPException(status_code=502, detail=f"Gemini request failed: HTTP {exc.response.status_code}") from exc
        except httpx.HTTPError as exc:
            record_ai_usage("gemini", "vision_extract", ok=False)
            raise HTTPException(status_code=502, detail="Could not reach Gemini. Check connectivity and retry.") from exc
        except (ValueError, KeyError, IndexError, TypeError) as exc:
            record_ai_usage("gemini", "vision_extract", ok=False)
            raise HTTPException(status_code=502, detail="Gemini returned an unexpected response format.") from exc
        try:
            extracted = _parse_json_block(raw_gem_text)
        except (ValueError, TypeError) as exc:
            record_ai_usage("gemini", "vision_extract", ok=False)
            raise HTTPException(status_code=422, detail="Gemini returned invalid extraction data (not valid JSON).") from exc
        record_ai_usage("gemini", "vision_extract", ok=True)
        rows = extracted.get("rows") or []
        rows = _rows_with_source_file(rows, f0.filename or "scan")
        mbook_payload = {
            "header": {"corporation": "ERODE CITY MUNICIPAL CORPORATION", "zone": "ZONE-III", "work_name": Path(f0.filename or "Scan").stem, "sheet_title": "Extracted M-Book"},
            "items": [{"sl_no": 1, "specification": instruction or f"Extracted from {f0.filename}", "pages": [{"page_name": "Page 1", "measurements": rows}]}],
        }
        out_stream = engine.generate(mbook_payload)
        out_name = f"MBook_Extracted_{datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx"
        return {
            "status": "completed",
            "mode": "vision_extract",
            "filename": out_name,
            "file_base64": base64.b64encode(out_stream.getvalue()).decode("ascii"),
            "provider": f"Gemini ({gem_model})",
            "summary_ta": f"'{f0.filename}' படத்திலிருந்து {len(rows)} அளவீட்டு வரிகள் எடுக்கப்பட்டு '{out_name}' தயாராகிவிட்டது.",
            "summary_en": f"Extracted {len(rows)} row(s) from '{f0.filename}' -> '{out_name}'.",
        }

    # Case 4: Instruction only (no file) -> DeepSeek / Gemini / Offline Reasoning
    if not instruction.strip():
        raise HTTPException(status_code=422, detail="Attach an Excel/Image/PDF file or enter an instruction.")
    cmd = await execute_voice_command(
        instruction.strip(),
        {},
        preferred_provider=ai_provider,
        preferred_model=model_pref,
        deepseek_key_override=ds_key,
        gemini_key_override=gem_key,
    )
    return {
        "status": "completed",
        "mode": "chat_only",
        "filename": None,
        "file_base64": None,
        "provider": cmd.get("agent_used", "Built-in"),
        "summary_ta": cmd.get("voice_feedback") or cmd.get("message") or cmd.get("clarification") or "முடிந்தது.",
        "summary_en": cmd.get("message") or cmd.get("clarification") or f"Action: {cmd.get('action')}",
        "command": cmd,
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
async def interpret_command(request: Request, payload: dict = Body(...)):
    """Translate one spoken instruction into a constrained app action with multi-provider cascade."""
    transcript = str(payload.get("transcript", "")).strip()
    if not transcript or len(transcript) > 2000:
        raise HTTPException(status_code=422, detail="A short spoken instruction is required")
    context = payload.get("context", {})
    if not isinstance(context, dict):
        context = {}
    selected_provider, selected_model, s_ds, s_gem = _request_ai_selection(request)
    provider = payload.get("provider") or selected_provider
    try:
        command = await execute_voice_command(
            transcript,
            context,
            preferred_provider=provider,
            preferred_model=selected_model,
            deepseek_key_override=s_ds,
            gemini_key_override=s_gem,
        )
        return {"command": command}
    except Exception as exc:
        raise HTTPException(status_code=502, detail=f"Could not understand this instruction. ({type(exc).__name__})") from exc


@app.post("/api/v1/extract-measurement")
async def extract_measurement(request: Request, file: UploadFile = File(...), instruction: str = Form("Extract civil measurement rows")):
    """Extracts a photo/PDF into preview JSON. It never edits Excel directly."""
    provider, model, _ds_key, selected_gemini_key = _request_ai_selection(request)
    if provider != "gemini":
        raise HTTPException(status_code=422, detail="Image/PDF vision extraction requires Google Gemini. Select Gemini in Settings.")
    api_key = selected_gemini_key or os.getenv("GEMINI_API_KEY")
    if not api_key:
        raise HTTPException(status_code=503, detail="GEMINI_API_KEY is not configured")
    quota_ok, quota_msg = check_ai_quota()
    if not quota_ok:
        raise HTTPException(status_code=429, detail=quota_msg)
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
    url = f"https://generativelanguage.googleapis.com/v1beta/models/{model}:generateContent"
    try:
        async with make_async_client(timeout=120) as client:
            response = await client.post(url, params={"key": api_key}, json=payload)
        response.raise_for_status()
        body = response.json()
        usage_meta = body.get("usageMetadata") or {}
        record_ai_usage(
            "gemini", "vision_extract",
            prompt_tokens=usage_meta.get("promptTokenCount", 0),
            completion_tokens=usage_meta.get("candidatesTokenCount", 0),
            ok=True,
        )
        text = body["candidates"][0]["content"]["parts"][0]["text"]
        return {"filename": file.filename, "files": [file.filename], "preview": json.loads(text), "requires_approval": True}
    except httpx.HTTPStatusError as exc:
        record_ai_usage("gemini", "vision_extract", ok=False, quota_exceeded=(exc.response.status_code == 429))
        raise HTTPException(status_code=502, detail=f"AI extraction failed: HTTP {exc.response.status_code}")
    except Exception as exc:
        record_ai_usage("gemini", "vision_extract", ok=False)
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
async def extract_measurements_batch(request: Request, files: list[UploadFile] = File(...), instruction: str = Form("Extract civil measurement rows in page order")):
    """Batch scanner endpoint for up to 25 image pages; returns preview JSON only."""
    provider, model, _ds_key, selected_gemini_key = _request_ai_selection(request)
    if provider != "gemini":
        raise HTTPException(status_code=422, detail="Batch image extraction requires Google Gemini. Select Gemini in Settings.")
    api_key = selected_gemini_key or os.getenv("GEMINI_API_KEY")
    if not api_key:
        raise HTTPException(status_code=503, detail="GEMINI_API_KEY is not configured")
    quota_ok, quota_msg = check_ai_quota()
    if not quota_ok:
        raise HTTPException(status_code=429, detail=quota_msg)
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
        async with make_async_client(timeout=180) as client:
            response = await client.post(f"https://generativelanguage.googleapis.com/v1beta/models/{model}:generateContent", params={"key":api_key}, json=payload)
        response.raise_for_status()
        text = response.json()["candidates"][0]["content"]["parts"][0]["text"]
        return {"filename":"batch-scan", "files":[file.filename for file in files], "page_count":len(files), "preview":json.loads(text), "requires_approval":True}
    except Exception as exc:
        raise HTTPException(status_code=502, detail=f"Batch AI extraction failed: {exc}")


@app.post("/api/v1/assistant-scan")
async def assistant_scan(request: Request, files: list[UploadFile] = File(...), instruction: str = Form("Read the measurements exactly")):
    """Use image context and a spoken instruction together to prepare a measurement preview."""
    provider, model, selected_deepseek_key, _gemini_key = _request_ai_selection(request)
    if provider != "deepseek":
        raise HTTPException(status_code=422, detail="DeepSeek scan assistant requires DeepSeek to be selected in Settings.")
    if model != "deepseek-flash":
        raise HTTPException(status_code=422, detail="Image scanning requires DeepSeek Flash. Select it in Settings; Pro does not accept images.")
    api_key = selected_deepseek_key or os.getenv("DEEPSEEK_API_KEY")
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
        async with make_async_client(timeout=180) as client:
            response = await client.post(
                "https://api.deepseek.com/chat/completions",
                headers={"Authorization": f"Bearer {api_key}"},
                json={"model": model, "messages": [{"role": "user", "content": content}], "response_format": {"type": "json_object"}, "temperature": 0, "max_tokens": 12000},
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
async def explain_excel_endpoint(request: Request, file: UploadFile = File(...), question: str = Form("Summarize sheets, totals, and any issues")):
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
    provider, model, selected_deepseek_key, selected_gemini_key = _request_ai_selection(request)
    if provider == "builtin":
        return {"source": "local_analyzer", "explanation": local_summary, "sheets": sheets_info, "audit": audit}
    api_key = (selected_deepseek_key or os.getenv("DEEPSEEK_API_KEY")) if provider == "deepseek" else (selected_gemini_key or os.getenv("GEMINI_API_KEY"))
    if not api_key:
        return {"source": "local_analyzer", "explanation": local_summary, "sheets": sheets_info, "audit": audit}
    try:
        prompt = f"Explain this civil engineering Excel workbook concisely for the user. Question: {question}\nSummary: {local_summary}\nTop findings: {json.dumps(audit['findings'][:5])}"
        async with make_async_client(timeout=30) as client:
            if provider == "deepseek":
                resp = await client.post(
                    "https://api.deepseek.com/chat/completions",
                    headers={"Authorization": f"Bearer {api_key}"},
                    json={"model": model, "messages": [{"role": "user", "content": prompt}]},
                )
            else:
                resp = await client.post(
                    f"https://generativelanguage.googleapis.com/v1beta/models/{model}:generateContent",
                    params={"key": api_key},
                    json={"contents": [{"parts": [{"text": prompt}]}]},
                )
        resp.raise_for_status()
        text = resp.json()["choices"][0]["message"]["content"] if provider == "deepseek" else resp.json()["candidates"][0]["content"]["parts"][0]["text"]
        return {"source": f"{provider}:{model}", "explanation": text, "sheets": sheets_info, "audit": audit}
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
async def studio_explain_workbook(request: Request, payload: dict = Body(...)):
    """Explain an inspected workbook in Tamil/English using active AI provider or Built-in analyzer."""
    profile = payload.get("profile")
    if not isinstance(profile, dict):
        raise HTTPException(status_code=422, detail="Inspected workbook profile is required")
    action = str(payload.get("action") or "explain")
    question = str(payload.get("question") or "")
    _provider, selected_model, selected_ds_key, selected_gemini_key = _request_ai_selection(request)
    return await explain_workbook_with_ai(
        profile,
        action=action,
        user_prompt=question,
        deepseek_key_override=selected_ds_key,
        gemini_key_override=selected_gemini_key,
        model_preference=selected_model,
    )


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

