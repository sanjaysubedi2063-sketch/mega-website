import glob, io, sys, time
from pathlib import Path
from docx import Document as DocxDocument

sys.path.insert(0, str(Path("converter-backend").resolve()))
from fastapi.testclient import TestClient
from main import app, _CACHE

candidates = glob.glob("**/BaghChal_Project_Report_v15*.pdf", recursive=True) or [
    str(p) for p in Path.home().rglob("BaghChal_Project_Report_v15*.pdf")
]
assert candidates, "Could not locate BaghChal_Project_Report_v15.pdf"
raw = Path(candidates[0]).read_bytes()

client = TestClient(app)
_CACHE.clear()

t1 = time.perf_counter()
res = client.post("/api/convert/pdf-to-word", files={"file": ("BaghChal_Project_Report_v15.pdf", raw, "application/pdf")})
ms = round((time.perf_counter() - t1) * 1000)
assert res.status_code == 200, res.text

out_path = Path("converter-backend/BaghChal_Adobe_Verified.docx")
out_path.write_bytes(res.content)

d = DocxDocument(io.BytesIO(res.content))
headings = [p.text.strip() for p in d.paragraphs if p.style.name.startswith("Heading") and p.text.strip()]
print(f"DONE in {ms}ms | Engine: {res.headers.get('X-Quality-Status')}", flush=True)
print(f"NATIVE HEADINGS ({len(headings)}): {headings[:8]}", flush=True)
print(f"TABLES: {len(d.tables)} | SAVED: {out_path}", flush=True)
