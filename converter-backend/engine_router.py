import io
import os
import shutil
import time
from concurrent.futures import ThreadPoolExecutor

import pymupdf
from PIL import Image

from job_sandbox import job_workspace, run_sandboxed_cmd, validate_file_magic
from native_pdf_engine import convert_pdf_to_docx_native

OFFICE_TO_PDF_EXTS = {"doc", "docx", "xls", "xlsx", "ppt", "pptx", "odt", "ods", "odp", "rtf"}
RASTER_IMAGE_EXTS = {"png", "jpg", "jpeg", "webp"}


def find_soffice_binary() -> str | None:
    env_bin = os.getenv("SOFFICE_PATH")
    if env_bin and os.path.isfile(env_bin):
        return env_bin
    found = shutil.which("soffice") or shutil.which("libreoffice")
    if found:
        return found
    for path in (
        r"C:\Program Files\LibreOffice\program\soffice.exe",
        r"C:\Program Files (x86)\LibreOffice\program\soffice.exe",
        "/Applications/LibreOffice.app/Contents/MacOS/soffice",
        "/usr/bin/soffice",
    ):
        if os.path.isfile(path):
            return path
    return None


def convert_office_to_pdf(file_bytes: bytes, src_ext: str) -> tuple[bytes, dict]:
    """Convert Word/Excel/PPTX to PDF via isolated LibreOffice profile (concurrency-safe)."""
    t0 = time.perf_counter()
    soffice = find_soffice_binary()
    if not soffice:
        raise RuntimeError("LibreOffice (soffice) is not installed on this server.")

    with job_workspace("office_pdf_") as work_dir:
        in_file = work_dir / f"input.{src_ext}"
        profile_dir = work_dir / "lo_profile"
        profile_dir.mkdir(exist_ok=True)
        in_file.write_bytes(file_bytes)

        cmd = [
            soffice,
            f"-env:UserInstallation={profile_dir.as_uri()}",
            "--headless",
            "--nologo",
            "--nofirststartwizard",
            "--norestore",
            "--nolockcheck",
            "--convert-to",
            "pdf",
            "--outdir",
            str(work_dir),
            str(in_file),
        ]
        proc = run_sandboxed_cmd(cmd, cwd=work_dir, timeout_sec=60)
        out_pdf = work_dir / "input.pdf"
        if proc.returncode != 0 or not out_pdf.exists():
            err_msg = proc.stderr.decode("utf-8", errors="ignore").strip()
            raise RuntimeError(f"LibreOffice conversion failed: {err_msg or 'No PDF produced'}")

        elapsed_ms = round((time.perf_counter() - t0) * 1000)
        return out_pdf.read_bytes(), {
            "engine": "libreoffice-isolated",
            "elapsed_ms": elapsed_ms,
        }


def _render_single_page_worker(args: tuple[bytes, int, str, int]) -> tuple[int, str, bytes]:
    pdf_bytes, idx, target_ext, dpi = args
    fmt = "JPEG" if target_ext in {"jpg", "jpeg"} else target_ext.upper()
    doc = pymupdf.open(stream=pdf_bytes, filetype="pdf")
    try:
        pix = doc[idx].get_pixmap(dpi=dpi, alpha=(fmt == "PNG"))
        img = Image.frombytes("RGBA" if pix.alpha else "RGB", [pix.width, pix.height], pix.samples)
        if fmt == "JPEG" and img.mode == "RGBA":
            img = img.convert("RGB")
        buf = io.BytesIO()
        save_kwargs = {"quality": 92, "optimize": True} if fmt in {"JPEG", "WEBP"} else {"optimize": True}
        img.save(buf, format=fmt, **save_kwargs)
        return idx, f"page_{idx + 1}.{target_ext}", buf.getvalue()
    finally:
        doc.close()


def convert_pdf_to_images(
    pdf_bytes: bytes,
    target_ext: str = "png",
    dpi: int = 300,
    page_indices: list[int] | None = None,
) -> tuple[list[tuple[str, bytes]], dict]:
    """Parallel multi-core PDF page rasterizer via MuPDF C engine."""
    t0 = time.perf_counter()
    safe_dpi = max(72, min(300, int(dpi)))
    doc = pymupdf.open(stream=pdf_bytes, filetype="pdf")
    total_pages = len(doc)
    doc.close()

    valid_pages = (
        [p for p in page_indices if 0 <= p < total_pages]
        if page_indices is not None
        else list(range(total_pages))
    )
    if not valid_pages:
        valid_pages = list(range(total_pages))

    workers = min(os.cpu_count() or 4, max(1, len(valid_pages)))
    tasks = [(pdf_bytes, idx, target_ext, safe_dpi) for idx in valid_pages]

    if len(valid_pages) <= 2 or workers <= 1:
        rendered = [_render_single_page_worker(t) for t in tasks]
    else:
        with ThreadPoolExecutor(max_workers=workers) as pool:
            rendered = list(pool.map(_render_single_page_worker, tasks))

    rendered.sort(key=lambda x: x[0])
    outputs = [(name, data) for _, name, data in rendered]
    elapsed_ms = round((time.perf_counter() - t0) * 1000)
    return outputs, {
        "engine": f"pymupdf-parallel-{workers}t",
        "pages": len(outputs),
        "dpi": safe_dpi,
        "elapsed_ms": elapsed_ms,
    }


def convert_images_to_pdf(image_items: list[tuple[str, bytes]]) -> tuple[bytes, dict]:
    """Losslessly embed one or more images into a properly sized PDF document."""
    t0 = time.perf_counter()
    out_pdf = pymupdf.open()
    try:
        for _, img_bytes in image_items:
            img_doc = pymupdf.open(stream=img_bytes, filetype="png")
            rect = img_doc[0].rect
            pdf_bytes_single = img_doc.convert_to_pdf()
            img_doc.close()
            single_doc = pymupdf.open("pdf", pdf_bytes_single)
            page = out_pdf.new_page(width=rect.width, height=rect.height)
            page.show_pdf_page(rect, single_doc, 0)
            single_doc.close()
        result_bytes = out_pdf.tobytes(deflate=True)
    finally:
        out_pdf.close()

    elapsed_ms = round((time.perf_counter() - t0) * 1000)
    return result_bytes, {
        "engine": "pymupdf-lossless-embed",
        "pages": len(image_items),
        "elapsed_ms": elapsed_ms,
    }


def route_conversion(
    file_bytes: bytes,
    src_ext: str,
    target_ext: str,
    page_indices: list[int] | None = None,
    protect_diagrams: bool = True,
    dpi: int = 300,
) -> tuple[bytes | list[tuple[str, bytes]], dict]:
    s_ext = src_ext.lower().lstrip(".")
    t_ext = target_ext.lower().lstrip(".")

    ok, reason = validate_file_magic(file_bytes, s_ext)
    if not ok:
        raise ValueError(reason)

    if s_ext == "pdf" and t_ext == "docx":
        doc = pymupdf.open(stream=file_bytes, filetype="pdf")
        pages = page_indices if page_indices is not None else list(range(len(doc)))
        doc.close()
        return convert_pdf_to_docx_native(file_bytes, pages, protect_diagrams=protect_diagrams)

    if s_ext in OFFICE_TO_PDF_EXTS and t_ext == "pdf":
        return convert_office_to_pdf(file_bytes, s_ext)

    if s_ext == "pdf" and t_ext in RASTER_IMAGE_EXTS:
        return convert_pdf_to_images(file_bytes, target_ext=t_ext, dpi=dpi, page_indices=page_indices)

    if s_ext in RASTER_IMAGE_EXTS and t_ext == "pdf":
        return convert_images_to_pdf([(f"image.{s_ext}", file_bytes)])

    raise NotImplementedError(f"No dedicated high-fidelity route configured yet for {s_ext} -> {t_ext}")
