import hashlib
import json
import os
import re
import time
from collections import OrderedDict
from pathlib import Path

import pymupdf
from fastapi import FastAPI, File, Form, HTTPException, UploadFile
from fastapi.middleware.cors import CORSMiddleware
from fastapi.responses import Response

from engine_router import convert_office_to_pdf, find_soffice_binary
from job_sandbox import validate_file_magic

app = FastAPI(title="Word to PDF Converter API")

allowed_origins = os.getenv("ALLOWED_ORIGINS", "*").split(",")
app.add_middleware(
    CORSMiddleware,
    allow_origins=allowed_origins,
    allow_credentials=False,
    allow_methods=["*"],
    allow_headers=["*"],
    expose_headers=["X-Page-Count", "X-Conversion-Engine", "X-Cache", "X-Elapsed-Ms"],
)

WORD_EXTS = {".docx", ".doc"}
_CACHE: OrderedDict[str, tuple[float, bytes, dict[str, str]]] = OrderedDict()
_CACHE_TTL_SEC = 1800
_CACHE_MAX_ITEMS = 50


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
        json.dumps({
            "event": "conversion_complete",
            "endpoint": "/api/convert/office-to-pdf",
            "engine": engine,
            "pages": pages,
            "elapsed_ms": elapsed_ms,
            "cache": cache,
        }),
        flush=True,
    )


@app.get("/health")
def health():
    soffice = find_soffice_binary()
    return {
        "status": "ok",
        "libreoffice_configured": bool(soffice),
        "libreoffice_path": soffice,
        "cache_entries": len(_CACHE),
    }


@app.post("/api/convert/office-to-pdf")
def office_to_pdf(
    file: UploadFile = File(...),
    page_size: str = Form("NATIVE"),
):
    t0 = time.perf_counter()
    ext = Path(file.filename or "document.docx").suffix.lower()
    if ext not in WORD_EXTS:
        raise HTTPException(status_code=400, detail=f"Only Word documents (.docx/.doc) are supported. Got: {ext}")

    raw_bytes = file.file.read()
    ok, reason = validate_file_magic(raw_bytes, ext.lstrip("."))
    if not ok:
        raise HTTPException(status_code=400, detail=reason)

    norm_size = (page_size or "NATIVE").strip().upper()
    cache_key = hashlib.sha256(raw_bytes + f"|word-to-pdf|{ext}|ps={norm_size}".encode()).hexdigest()
    cached = _cache_get(cache_key)
    if cached:
        pdf_bytes, resp_headers = cached
        _log_telemetry("libreoffice-isolated", int(resp_headers["X-Page-Count"]), 1, "HIT")
        return Response(content=pdf_bytes, media_type="application/pdf", headers=resp_headers)

    try:
        pdf_bytes, meta = convert_office_to_pdf(raw_bytes, ext.lstrip("."), page_size=norm_size)
    except RuntimeError as exc:
        raise HTTPException(status_code=500, detail=str(exc)) from exc

    doc = pymupdf.open(stream=pdf_bytes, filetype="pdf")
    page_count = len(doc)
    doc.close()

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
