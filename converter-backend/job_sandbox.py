import contextlib
import io
import os
import shutil
import subprocess
import tempfile
import time
import uuid
import zipfile
from pathlib import Path

import pymupdf

OLE2_MAGIC = b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1"

MAGIC_SIGNATURES: dict[str, tuple[bytes, ...]] = {
    "pdf": (b"%PDF-",),
    "png": (b"\x89PNG\r\n\x1a\n",),
    "jpg": (b"\xff\xd8\xff",),
    "jpeg": (b"\xff\xd8\xff",),
    "webp": (b"RIFF",),
    "gif": (b"GIF87a", b"GIF89a"),
    "zip": (b"PK\x03\x04", b"PK\x05\x06"),
    "docx": (b"PK\x03\x04",),
    "doc": (OLE2_MAGIC,),
    "xlsx": (b"PK\x03\x04",),
    "pptx": (b"PK\x03\x04",),
    "odt": (b"PK\x03\x04",),
    "ods": (b"PK\x03\x04",),
    "odp": (b"PK\x03\x04",),
}

TEXT_EXTS = {"txt", "md", "markdown", "html", "htm", "csv", "json", "xml", "svg"}


def validate_file_magic(file_bytes: bytes, declared_ext: str) -> tuple[bool, str]:
    """Verify file magic bytes (and OOXML zip layout for .docx) before processing."""
    if not file_bytes:
        return False, "Uploaded file is empty (0 bytes)."

    ext = declared_ext.lower().lstrip(".")
    head = file_bytes[:32]

    if ext in MAGIC_SIGNATURES:
        sigs = MAGIC_SIGNATURES[ext]
        if not any(head.startswith(sig) for sig in sigs):
            return False, f"Invalid or corrupted .{ext.upper()} header signature."
        if ext == "webp" and file_bytes[8:12] != b"WEBP":
            return False, "Invalid WEBP container signature."
        if ext == "docx":
            try:
                with zipfile.ZipFile(io.BytesIO(file_bytes)) as zf:
                    names = set(zf.namelist())
                    if "[Content_Types].xml" not in names or "word/document.xml" not in names:
                        return False, "Archive is not a valid Word (.docx) OOXML package."
            except zipfile.BadZipFile:
                return False, "Corrupted .DOCX zip archive."
        return True, "ok"

    if ext in TEXT_EXTS:
        if b"\x00" in file_bytes[:2048]:
            return False, f"Binary null bytes detected in .{ext} text file."
        return True, "ok"

    return True, "ok"


def validate_pdf_bytes(pdf_bytes: bytes) -> int:
    """Validate %PDF- header and non-empty page count using PyMuPDF. Returns page count."""
    if not pdf_bytes or not pdf_bytes.startswith(b"%PDF-"):
        raise ValueError("Output file is not a valid PDF (missing %PDF- header).")

    doc = None
    try:
        doc = pymupdf.open(stream=pdf_bytes, filetype="pdf")
        page_count = len(doc)
    except Exception as exc:
        raise ValueError(f"Output PDF failed validation: {exc}") from exc
    finally:
        if doc is not None:
            doc.close()

    if page_count < 1:
        raise ValueError("Generated PDF contains 0 pages.")
    return page_count


def _rmtree_with_retry(target: Path, attempts: int = 3, delay_sec: float = 0.15) -> None:
    for idx in range(attempts):
        if not target.exists():
            return
        try:
            shutil.rmtree(target)
            return
        except OSError:
            if idx + 1 == attempts:
                shutil.rmtree(target, ignore_errors=True)
            else:
                time.sleep(delay_sec)


@contextlib.contextmanager
def job_workspace(prefix: str = "conv_job_"):
    """Create an isolated per-request directory that is always cleaned up in finally."""
    job_id = uuid.uuid4().hex[:12]
    work_dir = Path(tempfile.mkdtemp(prefix=f"{prefix}{job_id}_"))
    try:
        yield work_dir
    finally:
        _rmtree_with_retry(work_dir)


def run_sandboxed_cmd(cmd: list[str], cwd: Path, timeout_sec: int = 45) -> subprocess.CompletedProcess:
    """Run external conversion binaries with strict timeout, process cleanup, and captured stderr."""
    env = os.environ.copy()
    env["HOME"] = str(cwd)
    proc = subprocess.Popen(
        cmd,
        cwd=str(cwd),
        env=env,
        stdout=subprocess.PIPE,
        stderr=subprocess.PIPE,
    )
    try:
        stdout, stderr = proc.communicate(timeout=timeout_sec)
        return subprocess.CompletedProcess(cmd, proc.returncode, stdout, stderr)
    except subprocess.TimeoutExpired as exc:
        proc.kill()
        try:
            proc.communicate(timeout=5)
        except Exception:
            pass
        raise RuntimeError(f"Conversion timed out after {timeout_sec}s.") from exc