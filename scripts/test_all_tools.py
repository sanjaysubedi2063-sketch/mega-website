import tempfile
import urllib.error
import urllib.request
import zipfile
from pathlib import Path

BACKEND_URL = "http://127.0.0.1:8000"
FRONTEND_URL = "http://127.0.0.1:3000"


def _make_sample_docx(tmp: Path) -> Path:
    docx_path = tmp / "sample.docx"
    try:
        import docx
        d = docx.Document()
        d.add_heading("Word to PDF Automated Check", level=1)
        d.add_paragraph("Sample paragraph confirming LibreOffice DOCX to PDF conversion.")
        d.save(str(docx_path))
    except Exception:
        with zipfile.ZipFile(docx_path, "w") as zf:
            zf.writestr(
                "[Content_Types].xml",
                '<?xml version="1.0" encoding="UTF-8"?>'
                '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
                '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
                '<Default Extension="xml" ContentType="application/xml"/>'
                '<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>'
                '</Types>',
            )
    return docx_path


def _post_multipart(url: str, file_path: Path, fields: dict[str, str]):
    boundary = "----Boundary7MA4YWxkTrZu0gW"
    parts = []
    for k, v in fields.items():
        parts.append(f"--{boundary}\r\nContent-Disposition: form-data; name=\"{k}\"\r\n\r\n{v}\r\n".encode())
    parts.append(
        f"--{boundary}\r\nContent-Disposition: form-data; name=\"file\"; filename=\"{file_path.name}\"\r\n"
        f"Content-Type: application/vnd.openxmlformats-officedocument.wordprocessingml.document\r\n\r\n".encode()
        + file_path.read_bytes()
        + b"\r\n"
    )
    parts.append(f"--{boundary}--\r\n".encode())
    req = urllib.request.Request(
        url,
        data=b"".join(parts),
        headers={"Content-Type": f"multipart/form-data; boundary={boundary}"},
        method="POST",
    )
    with urllib.request.urlopen(req, timeout=60) as resp:
        return resp.status, resp.read(), dict(resp.headers)


def _get_status(url: str) -> int:
    try:
        with urllib.request.urlopen(url, timeout=10) as resp:
            return resp.status
    except urllib.error.HTTPError as e:
        return e.code


def main() -> int:
    results: list[tuple[str, str, bool, str]] = []

    st = _get_status(f"{BACKEND_URL}/health")
    results.append(("BACKEND", "GET /health", st == 200, f"HTTP {st}"))

    with tempfile.TemporaryDirectory() as td:
        sample_docx = _make_sample_docx(Path(td))
        try:
            st, body, hdrs = _post_multipart(f"{BACKEND_URL}/api/convert/office-to-pdf", sample_docx, {"page_size": "NATIVE"})
            ok = st == 200 and body.startswith(b"%PDF-")
            results.append(("BACKEND", "POST /api/convert/office-to-pdf [DOCX->PDF]", ok, f"HTTP {st}, {len(body)} bytes, pages={hdrs.get('X-Page-Count', '?')}"))
        except Exception as exc:
            results.append(("BACKEND", "POST /api/convert/office-to-pdf [DOCX->PDF]", False, str(exc)))

    for route in ("/", "/settings", "/tools/word-to-pdf", "/tools/image-merge", "/tools/image-resizer"):
        st = _get_status(f"{FRONTEND_URL}{route}")
        results.append(("FRONTEND", f"GET {route}", st == 200, f"HTTP {st}"))

    for dead in ("/tools/pdf-to-word", "/tools/powerpoint-to-pdf", "/tools/pdf-to-powerpoint", "/tools/pdf-to-images", "/tools/images-to-pdf"):
        st = _get_status(f"{FRONTEND_URL}{dead}")
        results.append(("REMOVED", f"GET {dead} (expect 404)", st == 404, f"HTTP {st}"))

    print("=" * 86)
    print(f"{'LAYER':<10} {'ENDPOINT / ROUTE':<48} {'RESULT'}")
    print("-" * 86)
    passed = 0
    for layer, name, ok, detail in results:
        tag = "PASS" if ok else "FAIL"
        if ok:
            passed += 1
        print(f"{layer:<10} {name:<48} {tag} ({detail})")
    print("=" * 86)
    print(f"Summary: {passed}/{len(results)} passed, {len(results) - passed} failed.")
    return 0 if passed == len(results) else 1


if __name__ == "__main__":
    raise SystemExit(main())
