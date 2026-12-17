import hashlib
import io
import json
import os
import time
import zipfile
from collections import OrderedDict
from pathlib import Path

import pymupdf
from fastapi import APIRouter, File, Form, HTTPException, UploadFile
from fastapi.responses import Response

from engine_router import find_soffice_binary, route_conversion
from hybrid_pdf_to_word import convert_pdf_to_docx_hybrid
from quality_gate import verify_docx_visual_fidelity

router = APIRouter(prefix="/api/v2", tags=["v2-high-fidelity-converter"])

MIME_TYPES = {
    "pdf": "application/pdf",
    "docx": "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
    "pptx": "application/vnd.openxmlformats-officedocument.presentationml.presentation",
    "png": "image/png",
    "jpg": "image/jpeg",
    "jpeg": "image/jpeg",
    "webp": "image/webp",
    "zip": "application/zip",
}

_RESULT_CACHE: OrderedDict[str, tuple[float, bytes, str, str, dict]] = OrderedDict()
_CACHE_TTL_SEC = 1800
_CACHE_MAX_ITEMS = 40


def _parse_page_range(pages_str: str | None) -> list[int] | None:
    if not pages_str or not pages_str.strip():
        return None
    indices: list[int] = []
    for part in pages_str.split(","):
        part = part.strip()
        if not part:
            continue
        if "-" in part:
            a, b = part.split("-", 1)
            start, end = int(a.strip()), int(b.strip())
            indices.extend(range(min(start, end) - 1, max(start, end)))
        else:
            indices.append(int(part) - 1)
    return sorted(set(i for i in indices if i >= 0))


def _cache_get(key: str):
    item = _RESULT_CACHE.get(key)
    if not item:
        return None
    ts, payload, media_type, out_name, meta = item
    if time.time() - ts > _CACHE_TTL_SEC:
        _RESULT_CACHE.pop(key, None)
        return None
    _RESULT_CACHE.move_to_end(key)
    return payload, media_type, out_name, meta


def _cache_put(key: str, payload: bytes, media_type: str, out_name: str, meta: dict) -> None:
    _RESULT_CACHE[key] = (time.time(), payload, media_type, out_name, meta)
    _RESULT_CACHE.move_to_end(key)
    while len(_RESULT_CACHE) > _CACHE_MAX_ITEMS:
        _RESULT_CACHE.popitem(last=False)


@router.get("/health")
def v2_health():
    return {
        "status": "ok",
        "engines": {
            "pymupdf_semantic_v3": True,
            "libreoffice_isolated": bool(find_soffice_binary()),
            "ssim_self_healing_gate": bool(find_soffice_binary()),
        },
        "cache_entries": len(_RESULT_CACHE),
    }


@router.post("/convert")
def v2_convert(
    file: UploadFile = File(...),
    target_format: str = Form(...),
    pages: str | None = Form(None),
    protect_diagrams: bool = Form(True),
    verify_quality: bool = Form(False),
    dpi: int = Form(300),
    quality: int = Form(92),
    mode: str = Form("editable"),
):
    raw_bytes = file.file.read()
    orig_name = file.filename or "document.bin"
    src_ext = Path(orig_name).suffix.lower().lstrip(".")
    tgt_ext = target_format.lower().lstrip(".")
    stem = Path(orig_name).stem or "converted"

    if not src_ext:
        raise HTTPException(status_code=400, detail="Uploaded file has no extension.")

    cache_key = hashlib.sha256(
        raw_bytes + f"|{src_ext}->{tgt_ext}|p={pages}|diag={protect_diagrams}|vq={verify_quality}|dpi={dpi}|q={quality}|m={mode}".encode()
    ).hexdigest()

    cached = _cache_get(cache_key)
    if cached:
        payload, media_type, out_name, meta = cached
        cached_meta = {**meta, "cache": "HIT"}
        return Response(
            content=payload,
            media_type=media_type,
            headers={
                "Content-Disposition": f'attachment; filename="{out_name}"',
                "X-Cache": "HIT",
                "X-Conversion-Meta": json.dumps(cached_meta),
            },
        )

    try:
        page_indices = _parse_page_range(pages)
        result, meta = route_conversion(
            raw_bytes,
            src_ext=src_ext,
            target_ext=tgt_ext,
            page_indices=page_indices,
            protect_diagrams=protect_diagrams,
            dpi=dpi,
            quality=quality,
            mode=mode,
        )
    except ValueError as exc:
        raise HTTPException(status_code=400, detail=str(exc)) from exc
    except NotImplementedError as exc:
        raise HTTPException(status_code=422, detail=str(exc)) from exc
    except Exception as exc:
        raise HTTPException(status_code=500, detail=f"Conversion error: {exc}") from exc

    if isinstance(result, list):
        zip_buf = io.BytesIO()
        with zipfile.ZipFile(zip_buf, "w", compression=zipfile.ZIP_DEFLATED) as zf:
            for item_name, item_bytes in result:
                zf.writestr(item_name, item_bytes)
        payload = zip_buf.getvalue()
        out_name = f"{stem}_{tgt_ext}.zip"
        media_type = MIME_TYPES["zip"]
    else:
        payload = result
        out_name = f"{stem}.{tgt_ext}"
        media_type = MIME_TYPES.get(tgt_ext, "application/octet-stream")

    if src_ext == "pdf" and tgt_ext == "docx" and (verify_quality or meta.get("pages", 99) <= 5):
        gate = verify_docx_visual_fidelity(raw_bytes, payload, sample_pages_0based=[0])
        meta["visual_gate"] = gate

        has_ai_keys = bool(os.getenv("GEMINI_API_KEY") or os.getenv("GROQ_API_KEY"))
        if verify_quality and gate.get("verified") is False and has_ai_keys:
            doc = pymupdf.open(stream=raw_bytes, filetype="pdf")
            target_pages = page_indices if page_indices is not None else list(range(len(doc)))
            doc.close()
            try:
                ai_docx, ai_tag = convert_pdf_to_docx_hybrid(raw_bytes, target_pages)
                ai_gate = verify_docx_visual_fidelity(raw_bytes, ai_docx, sample_pages_0based=[0])
                if (ai_gate.get("ssim_score") or 0.0) > (gate.get("ssim_score") or 0.0):
                    payload = ai_docx
                    meta = {
                        "engine": ai_tag,
                        "self_healed": True,
                        "initial_ssim": gate.get("ssim_score"),
                        "visual_gate": ai_gate,
                    }
            except Exception:
                meta["self_heal_attempted"] = "fallback-skipped"

    meta["cache"] = "MISS"
    _cache_put(cache_key, payload, media_type, out_name, meta)

    return Response(
        content=payload,
        media_type=media_type,
        headers={
            "Content-Disposition": f'attachment; filename="{out_name}"',
            "X-Cache": "MISS",
            "X-Conversion-Meta": json.dumps(meta),
        },
    )