import io
import os
import shutil
import time
from concurrent.futures import ThreadPoolExecutor

import pymupdf
from PIL import Image
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.util import Inches, Pt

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


def _normalize_pdf_page_size(pdf_bytes: bytes, page_size: str) -> bytes:
    target = (page_size or "NATIVE").strip().upper()
    if target not in {"A4", "LETTER"}:
        return pdf_bytes
    w_pt, h_pt = (595.28, 841.89) if target == "A4" else (612.0, 792.0)
    src = pymupdf.open(stream=pdf_bytes, filetype="pdf")
    out = pymupdf.open()
    try:
        for page in src:
            r = page.rect
            landscape = r.width > r.height
            pw, ph = (h_pt, w_pt) if landscape else (w_pt, h_pt)
            new_p = out.new_page(width=pw, height=ph)
            scale = min(pw / max(1.0, r.width), ph / max(1.0, r.height))
            dw, dh = r.width * scale, r.height * scale
            ox, oy = (pw - dw) / 2.0, (ph - dh) / 2.0
            new_p.show_pdf_page(pymupdf.Rect(ox, oy, ox + dw, oy + dh), src, page.number)
        return out.tobytes(deflate=True)
    finally:
        out.close()
        src.close()


def convert_office_to_pdf(file_bytes: bytes, src_ext: str, page_size: str = "NATIVE") -> tuple[bytes, dict]:
    """Convert Word/Excel/PPTX to PDF via isolated LibreOffice profile."""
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

        pdf_data = _normalize_pdf_page_size(out_pdf.read_bytes(), page_size)
        elapsed_ms = round((time.perf_counter() - t0) * 1000)
        return pdf_data, {
            "engine": "libreoffice-isolated",
            "page_size": page_size.upper(),
            "elapsed_ms": elapsed_ms,
        }


def _render_single_page_worker(args: tuple[bytes, int, str, int, int]) -> tuple[int, str, bytes]:
    pdf_bytes, idx, target_ext, dpi, quality = args
    fmt = "JPEG" if target_ext in {"jpg", "jpeg"} else target_ext.upper()
    doc = pymupdf.open(stream=pdf_bytes, filetype="pdf")
    try:
        pix = doc[idx].get_pixmap(dpi=dpi, alpha=(fmt == "PNG"))
        img = Image.frombytes("RGBA" if pix.alpha else "RGB", [pix.width, pix.height], pix.samples)
        if fmt == "JPEG" and img.mode == "RGBA":
            img = img.convert("RGB")
        buf = io.BytesIO()
        safe_q = max(40, min(100, int(quality)))
        save_kwargs = {"quality": safe_q, "optimize": True} if fmt in {"JPEG", "WEBP"} else {"optimize": True}
        img.save(buf, format=fmt, **save_kwargs)
        return idx, f"page_{idx + 1}.{target_ext}", buf.getvalue()
    finally:
        doc.close()


def convert_pdf_to_images(
    pdf_bytes: bytes,
    target_ext: str = "png",
    dpi: int = 300,
    page_indices: list[int] | None = None,
    quality: int = 92,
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
    tasks = [(pdf_bytes, idx, target_ext, safe_dpi, quality) for idx in valid_pages]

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
        "quality": quality,
        "elapsed_ms": elapsed_ms,
    }


def convert_pdf_to_pptx(
    pdf_bytes: bytes,
    mode: str = "editable",
    dpi: int = 180,
    quality: int = 88,
    page_indices: list[int] | None = None,
) -> tuple[bytes, dict]:
    """Convert PDF pages to PowerPoint (.pptx) in editable (text + figures) or visual slide mode."""
    t0 = time.perf_counter()
    doc = pymupdf.open(stream=pdf_bytes, filetype="pdf")
    try:
        total_pages = len(doc)
        valid_pages = (
            [p for p in page_indices if 0 <= p < total_pages]
            if page_indices is not None
            else list(range(total_pages))
        )
        if not valid_pages:
            valid_pages = list(range(total_pages))

        first_rect = doc[valid_pages[0]].rect
        slide_w_in = 10.0
        slide_h_in = max(4.0, min(16.0, round((first_rect.height / max(1.0, first_rect.width)) * slide_w_in, 3)))

        prs = Presentation()
        prs.slide_width = Inches(slide_w_in)
        prs.slide_height = Inches(slide_h_in)
        blank_layout = prs.slide_layouts[6]
        clean_mode = (mode or "editable").strip().lower()

        for p_idx in valid_pages:
            page = doc[p_idx]
            rect = page.rect
            fit_scale = min(slide_w_in / max(1.0, rect.width), slide_h_in / max(1.0, rect.height))
            off_x = (slide_w_in - rect.width * fit_scale) / 2.0
            off_y = (slide_h_in - rect.height * fit_scale) / 2.0
            slide = prs.slides.add_slide(blank_layout)

            if clean_mode == "visual":
                pix = page.get_pixmap(dpi=max(100, min(300, int(dpi))), alpha=False)
                img = Image.frombytes("RGB", [pix.width, pix.height], pix.samples)
                buf = io.BytesIO()
                img.save(buf, format="JPEG", quality=max(50, min(98, int(quality))), optimize=True)
                buf.seek(0)
                slide.shapes.add_picture(
                    buf,
                    Inches(off_x),
                    Inches(off_y),
                    width=Inches(rect.width * fit_scale),
                    height=Inches(rect.height * fit_scale),
                )
            else:
                for img_info in page.get_images(full=True):
                    xref = img_info[0]
                    for bbox in page.get_image_rects(xref):
                        if bbox.width < 14 or bbox.height < 14:
                            continue
                        clip_pix = page.get_pixmap(dpi=180, clip=bbox, alpha=False)
                        ibuf = io.BytesIO(clip_pix.tobytes("png"))
                        slide.shapes.add_picture(
                            ibuf,
                            Inches(max(0.05, off_x + bbox.x0 * fit_scale)),
                            Inches(max(0.05, off_y + bbox.y0 * fit_scale)),
                            width=Inches(max(0.15, bbox.width * fit_scale)),
                            height=Inches(max(0.15, bbox.height * fit_scale)),
                        )

                text_dict = page.get_text("dict")
                for block in text_dict.get("blocks", []):
                    if block.get("type") != 0:
                        continue
                    bx0, by0, bx1, by1 = block.get("bbox", (0, 0, 0, 0))
                    bw, bh = bx1 - bx0, by1 - by0
                    if bw < 4 or bh < 4:
                        continue
                    lines_data = block.get("lines", [])
                    if not lines_data:
                        continue
                    tx_box = slide.shapes.add_textbox(
                        Inches(max(0.05, off_x + bx0 * fit_scale)),
                        Inches(max(0.05, off_y + by0 * fit_scale)),
                        Inches(min(slide_w_in - 0.1, max(0.4, bw * fit_scale + 0.2))),
                        Inches(max(0.22, bh * fit_scale + 0.1)),
                    )
                    tf = tx_box.text_frame
                    tf.word_wrap = True
                    tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = 0

                    for l_idx, line in enumerate(lines_data):
                        para = tf.paragraphs[0] if l_idx == 0 else tf.add_paragraph()
                        for span in line.get("spans", []):
                            txt = span.get("text", "")
                            if not txt:
                                continue
                            run = para.add_run()
                            run.text = txt
                            sz_pt = max(7, min(48, round(span.get("size", 11) * (fit_scale * 72))))
                            run.font.size = Pt(sz_pt)
                            flags = int(span.get("flags", 0))
                            font_name = span.get("font", "")
                            run.font.bold = bool(flags & 16) or ("bold" in font_name.lower())
                            run.font.italic = bool(flags & 2) or ("italic" in font_name.lower())
                            c_int = int(span.get("color", 0))
                            r_c, g_c, b_c = (c_int >> 16) & 255, (c_int >> 8) & 255, c_int & 255
                            run.font.color.rgb = RGBColor(r_c, g_c, b_c)

        out_buf = io.BytesIO()
        prs.save(out_buf)
        elapsed_ms = round((time.perf_counter() - t0) * 1000)
        return out_buf.getvalue(), {
            "engine": f"pymupdf-pptx-{clean_mode}",
            "slides": len(valid_pages),
            "aspect": f'{slide_w_in}" x {slide_h_in}"',
            "elapsed_ms": elapsed_ms,
        }
    finally:
        doc.close()


def convert_images_to_pdf(image_items: list[tuple[str, bytes]]) -> tuple[bytes, dict]:
    """Losslessly embed one or more images into a properly sized PDF document."""
    t0 = time.perf_counter()
    out_pdf = pymupdf.open()
    try:
        for _, img_bytes in image_items:
            img_doc = pymupdf.open(stream=img_bytes)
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
    quality: int = 92,
    mode: str = "editable",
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

    if s_ext == "pdf" and t_ext == "pptx":
        return convert_pdf_to_pptx(file_bytes, mode=mode, dpi=dpi, quality=quality, page_indices=page_indices)

    if s_ext == "pdf" and t_ext in RASTER_IMAGE_EXTS:
        return convert_pdf_to_images(
            file_bytes, target_ext=t_ext, dpi=dpi, page_indices=page_indices, quality=quality
        )

    if s_ext in OFFICE_TO_PDF_EXTS and t_ext == "pdf":
        return convert_office_to_pdf(file_bytes, src_ext=s_ext)

    if s_ext in RASTER_IMAGE_EXTS and t_ext == "pdf":
        return convert_images_to_pdf([(f"image.{s_ext}", file_bytes)])

    raise NotImplementedError(f"Conversion route {s_ext} -> {t_ext} is not supported.")