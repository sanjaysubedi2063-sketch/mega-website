import os
import shutil
import time

import pymupdf

from job_sandbox import _rmtree_with_retry, job_workspace, run_sandboxed_cmd, validate_pdf_bytes

ALLOWED_PAGE_SIZES = {"NATIVE", "A4", "LETTER"}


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
    """Convert Word (.docx/.doc) to validated PDF via an isolated LibreOffice profile."""
    t0 = time.perf_counter()
    soffice = find_soffice_binary()
    if not soffice:
        raise RuntimeError("LibreOffice (soffice) is not installed on this server.")

    norm_size = (page_size or "NATIVE").strip().upper()
    if norm_size not in ALLOWED_PAGE_SIZES:
        norm_size = "NATIVE"

    with job_workspace("word_pdf_") as work_dir:
        in_file = work_dir / f"input.{src_ext}"
        profile_dir = work_dir / "lo_profile"
        profile_dir.mkdir(exist_ok=True)
        try:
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

            raw_pdf = out_pdf.read_bytes()
            validate_pdf_bytes(raw_pdf)
            pdf_data = _normalize_pdf_page_size(raw_pdf, norm_size)
            page_count = validate_pdf_bytes(pdf_data)
            elapsed_ms = round((time.perf_counter() - t0) * 1000)
            return pdf_data, {
                "engine": "libreoffice-isolated",
                "page_size": norm_size,
                "page_count": page_count,
                "elapsed_ms": elapsed_ms,
            }
        finally:
            _rmtree_with_retry(profile_dir)