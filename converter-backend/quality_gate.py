import time

import pymupdf
from PIL import Image, ImageStat

from engine_router import convert_office_to_pdf, find_soffice_binary


def _compute_image_ssim(img_a: Image.Image, img_b: Image.Image) -> float:
    """Compute block-based Structural Similarity (SSIM) in [0.0, 1.0] using Pillow."""
    gray_a = img_a.convert("L")
    gray_b = img_b.convert("L").resize(gray_a.size, Image.Resampling.BILINEAR)

    w, h = gray_a.size
    block = 32
    c1 = (0.01 * 255) ** 2
    c2 = (0.03 * 255) ** 2

    scores: list[float] = []
    for y in range(0, h - block + 1, block):
        for x in range(0, w - block + 1, block):
            box = (x, y, x + block, y + block)
            crop_a = gray_a.crop(box)
            crop_b = gray_b.crop(box)

            stat_a = ImageStat.Stat(crop_a)
            stat_b = ImageStat.Stat(crop_b)
            mu_a = stat_a.mean[0]
            mu_b = stat_b.mean[0]
            var_a = stat_a.var[0]
            var_b = stat_b.var[0]

            px_a = list(crop_a.get_flattened_data() if hasattr(crop_a, "get_flattened_data") else crop_a.getdata())
            px_b = list(crop_b.get_flattened_data() if hasattr(crop_b, "get_flattened_data") else crop_b.getdata())
            n = len(px_a)
            cov = sum((pa - mu_a) * (pb - mu_b) for pa, pb in zip(px_a, px_b)) / max(1, n)

            num = (2 * mu_a * mu_b + c1) * (2 * cov + c2)
            den = (mu_a**2 + mu_b**2 + c1) * (var_a + var_b + c2)
            scores.append(num / den if den > 0 else 1.0)

    if not scores:
        return 1.0
    return max(0.0, min(1.0, sum(scores) / len(scores)))


def verify_docx_visual_fidelity(
    source_pdf_bytes: bytes,
    docx_bytes: bytes,
    sample_pages_0based: list[int] | None = None,
    dpi: int = 110,
) -> dict:
    """Render converted DOCX via LibreOffice and measure SSIM similarity against source PDF."""
    t0 = time.perf_counter()
    if not find_soffice_binary():
        return {"verified": None, "reason": "libreoffice-unavailable", "check_ms": 0}

    rendered_pdf_bytes, _ = convert_office_to_pdf(docx_bytes, "docx")

    src_doc = pymupdf.open(stream=source_pdf_bytes, filetype="pdf")
    ren_doc = pymupdf.open(stream=rendered_pdf_bytes, filetype="pdf")
    try:
        max_common = min(len(src_doc), len(ren_doc))
        if max_common == 0:
            return {"verified": False, "ssim_score": 0.0, "check_ms": round((time.perf_counter() - t0) * 1000)}

        pages = sample_pages_0based if sample_pages_0based else [0]
        valid_pages = [p for p in pages if 0 <= p < max_common] or [0]

        page_scores: dict[int, float] = {}
        for p_idx in valid_pages:
            pix_a = src_doc[p_idx].get_pixmap(dpi=dpi, alpha=False)
            pix_b = ren_doc[p_idx].get_pixmap(dpi=dpi, alpha=False)
            img_a = Image.frombytes("RGB", [pix_a.width, pix_a.height], pix_a.samples)
            img_b = Image.frombytes("RGB", [pix_b.width, pix_b.height], pix_b.samples)
            page_scores[p_idx + 1] = round(_compute_image_ssim(img_a, img_b), 4)

        avg_ssim = round(sum(page_scores.values()) / len(page_scores), 4)
        check_ms = round((time.perf_counter() - t0) * 1000)
        return {
            "verified": avg_ssim >= 0.85,
            "ssim_score": avg_ssim,
            "page_scores": page_scores,
            "rendered_pages": len(ren_doc),
            "check_ms": check_ms,
        }
    finally:
        src_doc.close()
        ren_doc.close()
