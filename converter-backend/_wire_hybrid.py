import glob
import io
import re
import sys
import time
from pathlib import Path
from docx import Document as DocxDocument

npe_path = Path("converter-backend/native_pdf_engine.py")
npe_txt = npe_path.read_text(encoding="utf-8")

if "hybrid_pdf_to_word" not in npe_txt:
    npe_txt = npe_txt.replace(
        "from high_fidelity_pdf_engine import convert_pdf_to_docx_high_fidelity",
        "from hybrid_pdf_to_word import convert_pdf_to_docx_hybrid",
    )
    npe_txt = re.sub(
        r"docx_bytes\s*,\s*\w+\s*=\s*convert_pdf_to_docx_high_fidelity\(([^)]+)\)",
        r"docx_bytes, engine_tag = convert_pdf_to_docx_hybrid(\1)",
        npe_txt,
    )
    npe_txt = npe_txt.replace("diagrams={diag_count}", "engine={engine_tag}")
    npe_path.write_text(npe_txt, encoding="utf-8")
    print("Wired convert_pdf_to_docx_hybrid into native_pdf_engine.py", flush=True)

sys.path.insert(0, str(Path("converter-backend").resolve()))
from fastapi.testclient import TestClient
from main import app, _CACHE

candidates = glob.glob("**/BaghChal_Project_Report_v15*.pdf", recursive=True) or [
    str(p) for p in Path.home().rglob("BaghChal_Project_Report_v15*.pdf")
]
if candidates:
    raw = Path(candidates[0]).read_bytes()
    client = TestClient(app)
    _CACHE.clear()

    t1 = time.perf_counter()
    res = client.post("/api/convert/pdf-to-word", files={"file": ("BaghChal_Project_Report_v15.pdf", raw, "application/pdf")})
    ms = round((time.perf_counter() - t1) * 1000)
    assert res.status_code == 200, res.text

    out_path = Path("converter-backend/BaghChal_WordNative.docx")
    out_path.write_bytes(res.content)

    d = DocxDocument(io.BytesIO(res.content))
    headings = [p.text for p in d.paragraphs if p.style.name.startswith("Heading")]
    print(f"CONVERTED in {ms}ms | Quality-Status: {res.headers.get('X-Quality-Status')}", flush=True)
    print(f"NATIVE WORD HEADINGS ({len(headings)}): {headings[:8]}", flush=True)
    print(f"SECTIONS: {len(d.sections)} | TABLES: {len(d.tables)} | SAVED: {out_path}", flush=True)
