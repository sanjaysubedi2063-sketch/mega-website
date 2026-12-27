import asyncio
import hashlib
import json
import os
import re
import time
from collections import OrderedDict
from pathlib import Path

from fastapi import FastAPI, File, Form, HTTPException, Request, UploadFile
from fastapi.middleware.cors import CORSMiddleware
from fastapi.responses import Response

from engine_router import ALLOWED_PAGE_SIZES, convert_office_to_pdf, find_soffice_binary
from job_sandbox import validate_file_magic, validate_pdf_bytes

DEFAULT_ALLOWED_ORIGINS = [
    "https://sanjaysubedi.com.np",
    "https://www.sanjaysubedi.com.np",
    "http://localhost:3000",
    "http://127.0.0.1:3000",
]


def parse_allowed_origins(raw: str | None) -> list[str]:
    """Parse explicit CORS origins from env, rejecting wildcard '*' defaults."""
    if not raw or not raw.strip():
        return list(DEFAULT_ALLOWED_ORIGINS)
    parsed = [
        origin.strip().rstrip("/")
        for origin in raw.split(",")
        if origin.strip() and origin.strip() != "*"
    ]
    return parsed if parsed else list(DEFAULT_ALLOWED_ORIGINS)


def _env_int(name: str, default: int, minimum: int, maximum: int) -> int:
    try:
        val = int(os.getenv(name, str(default)))
    except ValueError:
        val = default
    return max(minimum, min(maximum, val))


MAX_UPLOAD_MB = _env_int("MAX_UPLOAD_MB", 30, 1, 100)
MAX_UPLOAD_BYTES = MAX_UPLOAD_MB * 1024 * 1024
MAX_CONCURRENT_CONVERSIONS = _env_int("MAX_CONCURRENT_CONVERSIONS", 2, 1, 8)
CONVERSION_QUEUE_TIMEOUT_SEC = float(os.getenv("CONVERSION_QUEUE_TIMEOUT_SEC", "30"))
ALLOWED_ORIGINS = parse_allowed_origins(os.getenv("ALLOWED_ORIGINS"))

WORD_EXTS = {".docx", ".doc"}
_CACHE: OrderedDict[str, tuple[float, bytes, dict[str, str]]] = OrderedDict()
_CACHE_TTL_SEC = 1800
_CACHE_MAX_ITEMS = 50
_CONVERSION_SEMAPHORE = asyncio.Semaphore(MAX_CONCURRENT_CONVERSIONS)

app = FastAPI(title="FormaKit Word to PDF API")

app.add_middleware(
    CORSMiddleware,
    allow_origins=ALLOWED_ORIGINS,
    allow_credentials=False,
    allow_methods=["GET", "POST", "OPTIONS"],
    allow_headers=["Content-Type", "Accept"],
    expose_headers=["X-Page-Count", "X-Conversion-Engine", "X-Cache", "X-Elapsed-Ms"],
)


def build_cache_key(raw_bytes: bytes, ext: str, page_size: str) -> str:
    norm_ext = ext.lower().lstrip(".")
    norm_size = (page_size or "NATIVE").strip().upper()
    digest = hashlib.sha256()
    digest.update(raw_bytes)
    digest.update(f"|word-to-pdf|.{norm_ext}|ps={norm_size}".encode("utf-8"))
    return digest.hexdigest()


async def read_upload_limited(upload: UploadFile, max_bytes: int) -> bytes:
    """Stream upload in chunks and abort immediately with HTTP 413 if limit is exceeded."""
    chunk_size = 1024 * 1024
    chunks: list[bytes] = []
    total = 0
    while True:
        chunk = await upload.read(chunk_size)
        if not chunk:
            break
        total += len(chunk)
        if total > max_bytes:
            limit_mb = max(1, round(max_bytes / (1024 * 1024)))
            raise HTTPException(
                status_code=413,
                detail=f"Uploaded file exceeds the {limit_mb} MB server limit.",
            )
        chunks.append(chunk)
    return b"".join(chunks)


def _cache_get(key: str) -> tuple[bytes, dict[str, str]] | None:
    item = _CACHE.get(key)
    if not item:
        return None
    ts, data, headers = item
    if time.time() - ts > _CACHE_TTL_SEC:
        _CACHE.pop(key, None)
        return None
    _CACHE.move_to_end(key)
    return data, {**headers, "X-Cache": "HIT", "X-Elapsed-Ms": "1"}


def _cache_put(key: str, data: bytes, headers: dict[str, str]) -> None:
    _CACHE[key] = (time.time(), data, headers)
    _CACHE.move_to_end(key)
    while len(_CACHE) > _CACHE_MAX_ITEMS:
        _CACHE.popitem(last=False)


def _log_telemetry(engine: str, pages: int, elapsed_ms: int, cache: str) -> None:
    print(
        json.dumps(
            {
                "event": "conversion_complete",
                "endpoint": "/api/convert/office-to-pdf",
                "engine": engine,
                "pages": pages,
                "elapsed_ms": elapsed_ms,
                "cache": cache,
            }
        ),
        flush=True,
    )


@app.get("/health")
def health():
    soffice = find_soffice_binary()
    return {
        "status": "ok",
        "service": "formakit-backend",
        "libreoffice_configured": bool(soffice),
        "libreoffice_path": soffice,
        "max_upload_mb": MAX_UPLOAD_MB,
        "max_concurrent_conversions": MAX_CONCURRENT_CONVERSIONS,
        "allowed_origins": ALLOWED_ORIGINS,
        "cache_entries": len(_CACHE),
    }


@app.post("/api/convert/office-to-pdf")
async def office_to_pdf(
    request: Request,
    file: UploadFile = File(...),
    page_size: str = Form("NATIVE"),
):
    t0 = time.perf_counter()

    # Fast-fail before reading body if Content-Length clearly exceeds cap (+2 MB multipart overhead)
    raw_content_length = request.headers.get("content-length")
    if raw_content_length and raw_content_length.isdigit():
        if int(raw_content_length) > MAX_UPLOAD_BYTES + (2 * 1024 * 1024):
            raise HTTPException(
                status_code=413,
                detail=f"Uploaded file exceeds the {MAX_UPLOAD_MB} MB server limit.",
            )

    ext = Path(file.filename or "document.docx").suffix.lower()
    if ext not in WORD_EXTS:
        raise HTTPException(
            status_code=400,
            detail=f"Only Word documents (.docx/.doc) are supported. Got: {ext or 'none'}",
        )

    norm_size = (page_size or "NATIVE").strip().upper()
    if norm_size not in ALLOWED_PAGE_SIZES:
        raise HTTPException(
            status_code=400,
            detail="Invalid page_size. Expected one of: NATIVE, A4, LETTER.",
        )

    raw_bytes = await read_upload_limited(file, MAX_UPLOAD_BYTES)
    ok, reason = validate_file_magic(raw_bytes, ext.lstrip("."))
    if not ok:
        raise HTTPException(status_code=400, detail=reason)

    cache_key = build_cache_key(raw_bytes, ext, norm_size)
    cached = _cache_get(cache_key)
    if cached:
        pdf_bytes, resp_headers = cached
        _log_telemetry("libreoffice-isolated", int(resp_headers["X-Page-Count"]), 1, "HIT")
        return Response(content=pdf_bytes, media_type="application/pdf", headers=resp_headers)

    try:
        await asyncio.wait_for(_CONVERSION_SEMAPHORE.acquire(), timeout=CONVERSION_QUEUE_TIMEOUT_SEC)
    except asyncio.TimeoutError as exc:
        raise HTTPException(
            status_code=503,
            detail="Conversion server is busy. Please retry in a few seconds.",
        ) from exc

    try:
        pdf_bytes, meta = await asyncio.to_thread(
            convert_office_to_pdf, raw_bytes, ext.lstrip("."), norm_size
        )
    except RuntimeError as exc:
        raise HTTPException(status_code=500, detail=str(exc)) from exc
    finally:
        _CONVERSION_SEMAPHORE.release()

    try:
        page_count = validate_pdf_bytes(pdf_bytes)
    except ValueError as exc:
        raise HTTPException(status_code=502, detail=str(exc)) from exc

    elapsed_ms = round((time.perf_counter() - t0) * 1000)
    stem = Path(file.filename or "converted").stem
    safe_name = re.sub(r"[^\w\s\-.()]", "_", stem).strip() or "converted"
    engine_name = meta.get("engine", "libreoffice-isolated") if isinstance(meta, dict) else "libreoffice-isolated"

    resp_headers = {
        "Content-Disposition": f'attachment; filename="{safe_name}.pdf"',
        "X-Page-Count": str(page_count),
        "X-Conversion-Engine": engine_name,
        "X-Elapsed-Ms": str(elapsed_ms),
        "X-Cache": "MISS",
    }
    _cache_put(cache_key, pdf_bytes, resp_headers)
    _log_telemetry(engine_name, page_count, elapsed_ms, "MISS")

    return Response(content=pdf_bytes, media_type="application/pdf", headers=resp_headers)