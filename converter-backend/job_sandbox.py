import contextlib
import os
import shutil
import subprocess
import tempfile
import uuid
from pathlib import Path

MAGIC_SIGNATURES: dict[str, tuple[bytes, ...]] = {
    "pdf": (b"%PDF-",),
    "png": (b"\x89PNG\r\n\x1a\n",),
    "jpg": (b"\xff\xd8\xff",),
    "jpeg": (b"\xff\xd8\xff",),
    "webp": (b"RIFF",),
    "gif": (b"GIF87a", b"GIF89a"),
    "zip": (b"PK\x03\x04", b"PK\x05\x06"),
    "docx": (b"PK\x03\x04",),
    "xlsx": (b"PK\x03\x04",),
    "pptx": (b"PK\x03\x04",),
    "odt": (b"PK\x03\x04",),
    "ods": (b"PK\x03\x04",),
    "odp": (b"PK\x03\x04",),
}

TEXT_EXTS = {"txt", "md", "markdown", "html", "htm", "csv", "json", "xml", "svg"}


def validate_file_magic(file_bytes: bytes, declared_ext: str) -> tuple[bool, str]:
    """Verify file header magic bytes match the declared extension before processing."""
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
        return True, "ok"

    if ext in TEXT_EXTS:
        if b"\x00" in file_bytes[:2048]:
            return False, f"Binary null bytes detected in .{ext} text file."
        return True, "ok"

    return True, "ok"


@contextlib.contextmanager
def job_workspace(prefix: str = "conv_job_"):
    """Create an isolated per-request directory that is guaranteed to clean up on exit."""
    job_id = uuid.uuid4().hex[:12]
    work_dir = Path(tempfile.mkdtemp(prefix=f"{prefix}{job_id}_"))
    try:
        yield work_dir
    finally:
        shutil.rmtree(work_dir, ignore_errors=True)


def run_sandboxed_cmd(cmd: list[str], cwd: Path, timeout_sec: int = 45) -> subprocess.CompletedProcess:
    """Run external conversion binaries with strict timeouts and captured stderr."""
    env = os.environ.copy()
    env["HOME"] = str(cwd)
    return subprocess.run(
        cmd,
        cwd=str(cwd),
        env=env,
        stdout=subprocess.PIPE,
        stderr=subprocess.PIPE,
        timeout=timeout_sec,
        check=False,
    )
