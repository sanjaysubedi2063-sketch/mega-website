import io
import sys
import unittest
from pathlib import Path

import pymupdf
from docx import Document as DocxDocument
from fastapi.testclient import TestClient

BACKEND_DIR = Path(__file__).resolve().parents[1]
if str(BACKEND_DIR) not in sys.path:
    sys.path.insert(0, str(BACKEND_DIR))

from engine_router import find_soffice_binary, route_conversion
from job_sandbox import job_workspace, validate_file_magic
from main import app
from quality_gate import verify_docx_visual_fidelity


def _build_sample_pdf(num_pages: int = 8) -> bytes:
    doc = pymupdf.open()
    for i in range(num_pages):
        p = doc.new_page(width=595, height=842)
        p.insert_text((72, 85), f"Section {i + 1}: Architecture & Evaluation", fontsize=15, fontname="helv")
        p.insert_text(
            (72, 115),
            f"Page {i + 1} benchmark: Minimax visits 1,378,318 nodes vs 21,122 with Alpha-Beta.",
            fontsize=11,
            fontname="helv",
        )
        p.draw_rect(pymupdf.Rect(72, 145, 500, 200), color=(0.2, 0.3, 0.5), width=1.0)
        p.insert_text((85, 175), f"Table Row {i + 1} | Depth 5 | 98.5% Reduction", fontsize=10, fontname="helv")
    data = doc.tobytes()
    doc.close()
    return data


class ConversionPipelineTestSuite(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.client = TestClient(app)
        cls.sample_pdf = _build_sample_pdf(8)

    def test_01_magic_byte_validation(self):
        self.assertFalse(validate_file_magic(b"FAKE_PDF_DATA", "pdf")[0])
        self.assertTrue(validate_file_magic(b"%PDF-1.7\n", "pdf")[0])
        self.assertFalse(validate_file_magic(b"NOT_A_ZIP", "docx")[0])
        self.assertTrue(validate_file_magic(b"PK\x03\x04\x14\x00", "docx")[0])

    def test_02_sandbox_cleanup_on_exception(self):
        leaked_path = None
        with self.assertRaises(RuntimeError):
            with job_workspace("test_err_") as wd:
                leaked_path = wd
                (wd / "temp.txt").write_text("cleanup check", encoding="utf-8")
                raise RuntimeError("Simulated crash")
        self.assertIsNotNone(leaked_path)
        self.assertFalse(leaked_path.exists())

    def test_03_parallel_pdf_to_docx_fidelity(self):
        docx_bytes, meta = route_conversion(self.sample_pdf, "pdf", "docx")
        self.assertTrue(meta["engine"].startswith(("hifi-layout-", "pdf2docx-")))
        self.assertEqual(meta["pages"], 8)

        doc = DocxDocument(io.BytesIO(docx_bytes))
        combined = "\n".join(p.text for p in doc.paragraphs) + "\n" + "\n".join(
            cell.text for tbl in doc.tables for row in tbl.rows for cell in row.cells
        )
        self.assertIn("Section 1: Architecture", combined)
        self.assertIn("Section 8: Architecture", combined)
        self.assertIn("1,378,318", combined)

    @unittest.skipUnless(find_soffice_binary(), "LibreOffice not installed")
    def test_04_ssim_visual_gate_and_office_roundtrip(self):
        docx_bytes, _ = route_conversion(self.sample_pdf, "pdf", "docx")
        gate = verify_docx_visual_fidelity(self.sample_pdf, docx_bytes, sample_pages_0based=[0])
        self.assertTrue(gate["verified"])
        self.assertGreaterEqual(gate["ssim_score"], 0.85)

    def test_05_parallel_pdf_image_roundtrip(self):
        imgs, meta_img = route_conversion(self.sample_pdf, "pdf", "png")
        self.assertEqual(len(imgs), 8)
        self.assertEqual(meta_img["dpi"], 300)

    def test_06_api_endpoints_and_cache(self):
        r1 = self.client.post(
            "/api/convert/pdf-to-word",
            files={"file": ("sample.pdf", self.sample_pdf, "application/pdf")},
        )
        self.assertEqual(r1.status_code, 200)
        self.assertEqual(r1.headers.get("X-Cache"), "MISS")

        r2 = self.client.post(
            "/api/convert/pdf-to-word",
            files={"file": ("sample.pdf", self.sample_pdf, "application/pdf")},
        )
        self.assertEqual(r2.status_code, 200)
        self.assertEqual(r2.headers.get("X-Cache"), "HIT")


if __name__ == "__main__":
    unittest.main(verbosity=2)

