import hashlib
import io
import json
import os
import re
import threading
import time
import traceback
from collections import OrderedDict
from contextlib import asynccontextmanager
from pathlib import Path

import pymupdf
from docx import Document as DocxDocument
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.shared import Inches
from fastapi import FastAPI, File, Form, HTTPException, UploadFile
from fastapi.middleware.cors import CORSMiddleware
from fastapi.responses import Response
from pypdf import PdfReader

from ai_pdf_pipeline import convert_pdf_to_docx_hybrid as convert_pdf_to_docx_ai_vision
from engine_router import convert_office_to_pdf, convert_pdf_to_pptx, find_soffice_binary
from hybrid_pdf_to_word import convert_pdf_to_docx_hybrid
from job_sandbox import validate_file_magic
from native_pdf_engine import convert_pdf_to_docx_native, warm_worker_pool
from v2_api_router import router as v2_router


@asynccontextmanager
async def lifespan(_app: FastAPI):
    threading.Thread(target=warm_worker_pool, daemon=True).start()
    yield


app = FastAPI(title="Production Document Converter API", lifespan=lifespan)

allowed_origins = os.getenv("ALLOWED_ORIGINS", "*").split(",")
app.add_middleware(
    CORSMiddleware,
    allow_origins=allowed_origins,
    allow_credentials=False,
    allow_methods=["*"],
    allow_headers=["*"],
    expose_headers=[
        "X-Page-Count",
        "X-Slide-Count",
        "X-Aspect-Label",
        "X-Paragraph-Count",
        "X-Quality-Status",
        "X-Conversion-Engine",
        "X-Pages-Processed",
        "X-Block-Count",
        "X-Quality-Report",
        "X-Cache",
        "X-Elapsed-Ms",
    ],
)

OFFICE_EXTS = {".docx", ".doc", ".pptx", ".ppt", ".xlsx", ".xls", ".odt", ".odp", ".ods", ".rtf"}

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


def _log_telemetry(endpoint: str, src_ext: str, tgt_ext: str, engine: str, pages: int, elapsed_ms: int, cache: str) -> None:
    print(
        json.dumps({
            "event": "conversion_complete",
            "endpoint": endpoint,
            "route": f"{src_ext}->{tgt_ext}",
            "engine": engine,
            "pages": pages,
            "elapsed_ms": elapsed_ms,
            "cache": cache,
        }),
        flush=True,
    )


def _parse_page_range(page_range: str, total_pages: int) -> list[int]:
    if not page_range or not page_range.strip():
        return list(range(total_pages))
    indices: set[int] = set()
    for part in page_range.split(","):
        part = part.strip()
        if not part:
            continue
        if "-" in part:
            a, b = part.split("-", 1)
            start = max(1, int(a.strip()))
            end = min(total_pages, int(b.strip()))
            for p in range(start, end + 1):
                indices.add(p - 1)
        else:
            p = int(part)
            if 1 <= p <= total_pages:
                indices.add(p - 1)
    return sorted(indices) if indices else list(range(total_pages))


def _append_page_snapshots(docx_bytes: bytes, pdf_bytes: bytes, page_indices_0based: list[int]) -> bytes:
    word_doc = DocxDocument(io.BytesIO(docx_bytes))
    pdf_doc = pymupdf.open(stream=pdf_bytes, filetype="pdf")
    try:
        for idx in page_indices_0based:
            if 0 <= idx < len(pdf_doc):
                word_doc.add_page_break()
                pix = pdf_doc[idx].get_pixmap(dpi=150, alpha=False)
                p = word_doc.add_paragraph()
                p.alignment = WD_ALIGN_PARAGRAPH.CENTER
                p.add_run().add_picture(io.BytesIO(pix.tobytes("jpg")), width=Inches(6.0))
        out = io.BytesIO()
        word_doc.save(out)
        return out.getvalue()
    finally:
        pdf_doc.close()


@app.get("/health")
def health():
    return {
        "status": "ok",
        "default_pdf_engine": "adobe-hybrid-with-postprocessor",
        "gemini_configured": bool(os.getenv("GEMINI_API_KEY")),
        "groq_configured": bool(os.getenv("GROQ_API_KEY")),
        "libreoffice_configured": bool(find_soffice_binary()),
        "cache_entries": len(_CACHE),
    }


@app.post("/api/convert/office-to-pdf")
def office_to_pdf(
    file: UploadFile = File(...),
    page_size: str = Form("NATIVE"),
):
    t0 = time.perf_counter()
    ext = Path(file.filename or "document.docx").suffix.lower()
    if ext not in OFFICE_EXTS:
        raise HTTPException(status_code=400, detail=f"Unsupported Office format: {ext}")

    raw_bytes = file.file.read()
    ok, reason = validate_file_magic(raw_bytes, ext.lstrip("."))
    if not ok:
        raise HTTPException(status_code=400, detail=reason)

    norm_size = (page_size or "NATIVE").strip().upper()
    cache_key = hashlib.sha256(raw_bytes + f"|office-to-pdf|{ext}|ps={norm_size}".encode()).hexdigest()
    cached = _cache_get(cache_key)
    if cached:
        pdf_bytes, resp_headers = cached
        _log_telemetry("/api/convert/office-to-pdf", ext.lstrip("."), "pdf", "libreoffice-isolated", int(resp_headers["X-Page-Count"]), 1, "HIT")
        return Response(content=pdf_bytes, media_type="application/pdf", headers=resp_headers)

    try:
        pdf_bytes, meta = convert_office_to_pdf(raw_bytes, ext.lstrip("."), page_size=norm_size)
    except RuntimeError as exc:
        raise HTTPException(status_code=500, detail=str(exc)) from exc

    page_count = len(PdfReader(io.BytesIO(pdf_bytes)).pages)
    elapsed_ms = round((time.perf_counter() - t0) * 1000)
    out_name = f"{Path(file.filename or 'converted').stem}.pdf"
    engine_name = meta.get("engine", "libreoffice-isolated") if isinstance(meta, dict) else "libreoffice-isolated"

    resp_headers = {
        "Content-Disposition": f'attachment; filename="{out_name}"',
        "X-Page-Count": str(page_count),
        "X-Conversion-Engine": engine_name,
        "X-Elapsed-Ms": str(elapsed_ms),
        "X-Cache": "MISS",
    }
    _cache_put(cache_key, pdf_bytes, resp_headers)
    _log_telemetry("/api/convert/office-to-pdf", ext.lstrip("."), "pdf", engine_name, page_count, elapsed_ms, "MISS")

    return Response(content=pdf_bytes, media_type="application/pdf", headers=resp_headers)


@app.post("/api/convert/pdf-to-pptx")
def pdf_to_pptx(
    file: UploadFile = File(...),
    page_range: str = Form(""),
    mode: str = Form("editable"),
    dpi: int = Form(180),
    quality: int = Form(88),
):
    t0 = time.perf_counter()
    pdf_bytes = file.file.read()
    ok, reason = validate_file_magic(pdf_bytes, "pdf")
    if not ok:
        raise HTTPException(status_code=400, detail=reason)

    doc = pymupdf.open(stream=pdf_bytes, filetype="pdf")
    if doc.is_encrypted:
        doc.close()
        raise HTTPException(status_code=400, detail="PDF is password-protected. Please unlock it first.")
    total_pages = len(doc)
    doc.close()

    selected_pages = _parse_page_range(page_range, total_pages)
    clean_mode = (mode or "editable").strip().lower()
    cache_key = hashlib.sha256(
        pdf_bytes + f"|pdf-to-pptx|r={page_range}|m={clean_mode}|dpi={dpi}|q={quality}".encode()
    ).hexdigest()
    cached = _cache_get(cache_key)
    if cached:
        pptx_bytes, resp_headers = cached
        return Response(
            content=pptx_bytes,
            media_type="application/vnd.openxmlformats-officedocument.presentationml.presentation",
            headers=resp_headers,
        )

    try:
        pptx_bytes, meta = convert_pdf_to_pptx(
            pdf_bytes, mode=clean_mode, dpi=dpi, quality=quality, page_indices=selected_pages
        )
    except Exception as exc:
        traceback.print_exc()
        raise HTTPException(status_code=500, detail=str(exc)) from exc

    elapsed_ms = round((time.perf_counter() - t0) * 1000)
    stem = Path(file.filename or "presentation.pdf").stem
    safe_name = re.sub(r'[^\w\s\-.()]', "_", stem).strip() or "presentation"
    resp_headers = {
        "Content-Disposition": f'attachment; filename="{safe_name}.pptx"',
        "X-Slide-Count": str(meta["slides"]),
        "X-Aspect-Label": str(meta["aspect"]),
        "X-Conversion-Engine": str(meta["engine"]),
        "X-Elapsed-Ms": str(elapsed_ms),
        "X-Cache": "MISS",
    }
    _cache_put(cache_key, pptx_bytes, resp_headers)
    _log_telemetry("/api/convert/pdf-to-pptx", "pdf", "pptx", meta["engine"], meta["slides"], elapsed_ms, "MISS")

    return Response(
        content=pptx_bytes,
        media_type="application/vnd.openxmlformats-officedocument.presentationml.presentation",
        headers=resp_headers,
    )


@app.post("/api/convert/pdf-to-word")
def pdf_to_word(
    file: UploadFile = File(...),
    page_range: str = Form(""),
    mode: str = Form("flow"),
    ai_mode: str = Form("false"),
    include_page_snapshots: str = Form("false"),
    embed_snapshots: str = Form("false"),
    gemini_api_key: str = Form(""),
    groq_api_key: str = Form(""),
):
    t0 = time.perf_counter()
    pdf_bytes = file.file.read()
    ok, reason = validate_file_magic(pdf_bytes, "pdf")
    if not ok:
        raise HTTPException(status_code=400, detail=reason)

    use_ai = ai_mode.strip().lower() in ("1", "true", "yes", "on")
    clean_mode = "exact" if (mode or "").strip().lower() == "exact" else "flow"
    want_snapshots = (
        include_page_snapshots.strip().lower() in ("1", "true", "yes", "on")
        or embed_snapshots.strip().lower() in ("1", "true", "yes", "on")
    )

    cache_key = hashlib.sha256(
        pdf_bytes + f"|pdf-to-word|r={page_range}|m={clean_mode}|ai={use_ai}|snap={want_snapshots}".encode()
    ).hexdigest()
    cached = _cache_get(cache_key)
    if cached:
        docx_bytes, resp_headers = cached
        _log_telemetry("/api/convert/pdf-to-word", "pdf", "docx", resp_headers["X-Conversion-Engine"], int(resp_headers["X-Page-Count"]), 1, "HIT")
        return Response(
            content=docx_bytes,
            media_type="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
            headers=resp_headers,
        )

    try:
        doc = pymupdf.open(stream=pdf_bytes, filetype="pdf")
        if doc.is_encrypted:
            doc.close()
            raise HTTPException(status_code=400, detail="PDF is password-protected. Please unlock it first.")
        total_pages = len(doc)
        doc.close()
    except HTTPException:
        raise
    except Exception as exc:
        raise HTTPException(status_code=400, detail=f"Unable to read PDF structure: {exc}") from exc

    selected_pages = _parse_page_range(page_range, total_pages)
    has_ai_keys = bool(
        gemini_api_key.strip()
        or groq_api_key.strip()
        or os.getenv("GEMINI_API_KEY")
        or os.getenv("GROQ_API_KEY")
    )

    try:
        if use_ai:
            docx_bytes, meta = convert_pdf_to_docx_ai_vision(
                pdf_bytes=pdf_bytes,
                page_indices_0based=selected_pages,
                gemini_key=gemini_api_key,
                groq_key=groq_api_key,
            )
        elif clean_mode == "exact":
            docx_bytes, engine_tag = convert_pdf_to_docx_hybrid(
                pdf_bytes=pdf_bytes,
                page_indices_0based=selected_pages,
                mode="exact",
            )
            d_tmp = DocxDocument(io.BytesIO(docx_bytes))
            meta = {
                "pages": len(selected_pages),
                "blocks": len(d_tmp.paragraphs) + len(d_tmp.tables),
                "quality": "exact-layout",
                "engine": engine_tag,
            }
        else:
            docx_bytes, meta = convert_pdf_to_docx_native(
                pdf_bytes=pdf_bytes,
                page_indices_0based=selected_pages,
                protect_diagrams=True,
            )
            if (meta if isinstance(meta, dict) else {}).get("is_scanned") and has_ai_keys:
                docx_bytes, meta = convert_pdf_to_docx_ai_vision(
                    pdf_bytes=pdf_bytes,
                    page_indices_0based=selected_pages,
                    gemini_key=gemini_api_key,
                    groq_key=groq_api_key,
                )
                meta["quality"] = f"auto-ai-scanned ({meta['quality']})"

        if want_snapshots:
            docx_bytes = _append_page_snapshots(docx_bytes, pdf_bytes, selected_pages)
    except Exception as exc:
        traceback.print_exc()
        raise HTTPException(status_code=500, detail=str(exc)) from exc

    elapsed_ms = round((time.perf_counter() - t0) * 1000)
    stem = Path(file.filename or "document.pdf").stem
    safe_name = re.sub(r'[^\w\s\-.()]', "_", stem).strip() or "converted"
    resp_headers = {
        "Content-Disposition": f'attachment; filename="{safe_name}.docx"',
        "X-Page-Count": str(meta.get("pages", len(selected_pages))),
        "X-Paragraph-Count": str(meta.get("blocks", 0)),
        "X-Quality-Status": f"{meta.get('quality', 'ok')} ({meta.get('engine', 'hybrid')})",
        "X-Conversion-Engine": str(meta.get("engine", "hybrid")),
        "X-Pages-Processed": str(meta.get("pages", len(selected_pages))),
        "X-Block-Count": str(meta.get("blocks", 0)),
        "X-Quality-Report": str(meta.get("quality", "ok")),
        "X-Elapsed-Ms": str(elapsed_ms),
        "X-Cache": "MISS",
    }
    _cache_put(cache_key, docx_bytes, resp_headers)
    _log_telemetry("/api/convert/pdf-to-word", "pdf", "docx", resp_headers["X-Conversion-Engine"], int(resp_headers["X-Page-Count"]), elapsed_ms, "MISS")

    return Response(
        content=docx_bytes,
        media_type="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
        headers=resp_headers,
    )


app.include_router(v2_router)