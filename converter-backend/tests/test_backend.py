import asyncio
import io
import sys
import unittest
import zipfile
from pathlib import Path

import pymupdf
from fastapi.testclient import TestClient

BACKEND_DIR = Path(__file__).resolve().parents[1]
if str(BACKEND_DIR) not in sys.path:
    sys.path.insert(0, str(BACKEND_DIR))

import main as api  # noqa: E402
from job_sandbox import OLE2_MAGIC, job_workspace, validate_file_magic, validate_pdf_bytes  # noqa: E402


def make_valid_docx_bytes() -> bytes:
    buf = io.BytesIO()
    with zipfile.ZipFile(buf, "w") as zf:
        zf.writestr("[Content_Types].xml", "<Types/>")
        zf.writestr("word/document.xml", "<w:document><w:body><w:p><w:r><w:t>Hi</w:t></w:r></w:p></w:body></w:document>")
    return buf.getvalue()


def make_valid_pdf_bytes() -> bytes:
    doc = pymupdf.open()
    page = doc.new_page(width=595, height=842)
    page.insert_text((72, 72), "FormaKit Test PDF")
    data = doc.tobytes()
    doc.close()
    return data


class BackendHardeningTests(unittest.TestCase):
    def setUp(self) -> None:
        self.client = TestClient(api.app)

    def test_magic_byte_ooxml_and_legacy_doc_validation(self) -> None:
        ok, _ = validate_file_magic(make_valid_docx_bytes(), "docx")
        self.assertTrue(ok)

        ok_txt, _ = validate_file_magic(b"not a zip file", "docx")
        self.assertFalse(ok_txt)

        fake_zip = io.BytesIO()
        with zipfile.ZipFile(fake_zip, "w") as zf:
            zf.writestr("notes.txt", "hello")
        ok_fake, reason = validate_file_magic(fake_zip.getvalue(), "docx")
        self.assertFalse(ok_fake)
        self.assertIn("OOXML", reason)

        ok_empty, _ = validate_file_magic(b"", "docx")
        self.assertFalse(ok_empty)

        ok_doc, _ = validate_file_magic(OLE2_MAGIC + b"\x00" * 64, "doc")
        self.assertTrue(ok_doc)
        bad_doc, _ = validate_file_magic(b"PK\x03\x04not_ole", "doc")
        self.assertFalse(bad_doc)

    def test_upload_size_limit_returns_413(self) -> None:
        orig_limit = api.MAX_UPLOAD_BYTES
        api.MAX_UPLOAD_BYTES = 1024
        try:
            oversized = make_valid_docx_bytes() + (b"A" * 2048)
            resp = self.client.post(
                "/api/convert/office-to-pdf",
                files={
                    "file": (
                        "large.docx",
                        oversized,
                        "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                    )
                },
                data={"page_size": "NATIVE"},
            )
            self.assertEqual(resp.status_code, 413)
            self.assertIn("limit", resp.json()["detail"].lower())
        finally:
            api.MAX_UPLOAD_BYTES = orig_limit

    def test_cache_key_stability(self) -> None:
        payload = make_valid_docx_bytes()
        k1 = api.build_cache_key(payload, ".docx", "native")
        k2 = api.build_cache_key(payload, "DOCX", "NATIVE")
        k3 = api.build_cache_key(payload, ".docx", "A4")
        k4 = api.build_cache_key(payload + b"1", ".docx", "NATIVE")

        self.assertEqual(k1, k2)
        self.assertNotEqual(k1, k3)
        self.assertNotEqual(k1, k4)

    def test_cors_explicit_allowlist(self) -> None:
        self.assertNotIn("*", api.parse_allowed_origins("*"))
        self.assertIn("https://sanjaysubedi.com.np", api.parse_allowed_origins(None))

        ok_resp = self.client.get("/health", headers={"Origin": "https://sanjaysubedi.com.np"})
        self.assertEqual(ok_resp.status_code, 200)
        self.assertEqual(ok_resp.headers.get("access-control-allow-origin"), "https://sanjaysubedi.com.np")

        local_resp = self.client.get("/health", headers={"Origin": "http://localhost:3000"})
        self.assertEqual(local_resp.headers.get("access-control-allow-origin"), "http://localhost:3000")

        blocked_resp = self.client.get("/health", headers={"Origin": "https://untrusted.example.com"})
        self.assertNotIn("access-control-allow-origin", blocked_resp.headers)

    def test_pdf_validation_header_and_page_count(self) -> None:
        valid_pdf = make_valid_pdf_bytes()
        self.assertEqual(validate_pdf_bytes(valid_pdf), 1)

        with self.assertRaises(ValueError):
            validate_pdf_bytes(b"NOT_A_PDF")

        with self.assertRaises(ValueError):
            validate_pdf_bytes(b"%PDF-1.7\ncorrupted_body")

    def test_job_workspace_cleans_up_even_on_exception(self) -> None:
        captured_path: Path | None = None
        with self.assertRaises(RuntimeError):
            with job_workspace("test_cleanup_") as work_dir:
                captured_path = work_dir
                (work_dir / "lo_profile").mkdir()
                (work_dir / "lo_profile" / "lock").write_text("x", encoding="utf-8")
                raise RuntimeError("boom")

        self.assertIsNotNone(captured_path)
        self.assertFalse(captured_path.exists())

    def test_concurrency_semaphore_returns_503_when_saturated(self) -> None:
        orig_sem = api._CONVERSION_SEMAPHORE
        orig_timeout = api.CONVERSION_QUEUE_TIMEOUT_SEC
        api._CONVERSION_SEMAPHORE = asyncio.Semaphore(0)
        api.CONVERSION_QUEUE_TIMEOUT_SEC = 0.05
        api._CACHE.clear()
        try:
            resp = self.client.post(
                "/api/convert/office-to-pdf",
                files={
                    "file": (
                        "busy.docx",
                        make_valid_docx_bytes(),
                        "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                    )
                },
                data={"page_size": "NATIVE"},
            )
            self.assertEqual(resp.status_code, 503)
            self.assertIn("busy", resp.json()["detail"].lower())
        finally:
            api._CONVERSION_SEMAPHORE = orig_sem
            api.CONVERSION_QUEUE_TIMEOUT_SEC = orig_timeout


if __name__ == "__main__":
    unittest.main()