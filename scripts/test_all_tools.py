import io
import json
import os
import subprocess
import sys
import tempfile
import time
import urllib.error
import urllib.request
import zipfile
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
BACKEND_DIR = ROOT / "converter-backend"
BACKEND_URL = "http://127.0.0.1:8000"
FRONTEND_URL = "http://127.0.0.1:3000"


def _make_sample_files(tmp: Path) -> dict[str, Path]:
    files: dict[str, Path] = {}

    # 1. Sample PDF
    pdf_path = tmp / "sample.pdf"
    try:
        import pymupdf
        doc = pymupdf.open()
        page = doc.new_page()
        page.insert_text((72, 72), "Automated All-Tools Test Document", fontsize=14)
        page.draw_rect(pymupdf.Rect(72, 100, 260, 180), color=(0, 0.3, 0.8), width=1.5)
        doc.save(str(pdf_path))
        doc.close()
    except Exception:
        pdf_path.write_bytes(
            b"%PDF-1.4\n1 0 obj<<>>endobj\n2 0 obj<< /Type /Catalog /Pages 3 0 R >>endobj\n"
            b"3 0 obj<< /Type /Pages /Kids [4 0 R] /Count 1 >>endobj\n"
            b"4 0 obj<< /Type /Page /Parent 3 0 R /MediaBox [0 0 300 300] >>endobj\n"
            b"xref\n0 5\n0000000000 65535 f \n0000000009 00000 n \n0000000028 00000 n \n"
            b"0000000077 00000 n \n0000000134 00000 n \ntrailer<< /Size 5 /Root 2 0 R >>\nstartxref\n204\n%%EOF"
        )
    files["pdf"] = pdf_path

    # 2. Sample DOCX
    docx_path = tmp / "sample.docx"
    try:
        import docx
        d = docx.Document()
        d.add_heading("Automated Test Heading", level=1)
        d.add_paragraph("Sample paragraph for Word-to-PDF verification.")
        d.save(str(docx_path))
    except Exception:
        with zipfile.ZipFile(docx_path, "w") as zf:
            zf.writestr("[Content_Types].xml", '<?xml version="1.0"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="xml" ContentType="application/xml"/></Types>')
    files["docx"] = docx_path

    # 3. Sample PPTX
    pptx_path = tmp / "sample.pptx"
    try:
        from pptx import Presentation
        prs = Presentation()
        slide = prs.slides.add_slide(prs.slide_layouts[0])
        slide.shapes.title.text = "Automated Slide Test"
        prs.save(str(pptx_path))
    except Exception:
        with zipfile.ZipFile(pptx_path, "w") as zf:
            zf.writestr(
                "[Content_Types].xml",
                '<?xml version="1.0" encoding="UTF-8"?>'
                '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
                '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
                '<Default Extension="xml" ContentType="application/xml"/>'
                '<Override PartName="/ppt/presentation.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"/>'
                '<Override PartName="/ppt/slides/slide1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/>'
                "</Types>",
            )
            zf.writestr(
                "_rels/.rels",
                '<?xml version="1.0" encoding="UTF-8"?>'
                '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
                '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="ppt/presentation.xml"/>'
                "</Relationships>",
            )
            zf.writestr(
                "ppt/presentation.xml",
                '<?xml version="1.0" encoding="UTF-8"?>'
                '<p:presentation xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" '
                'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">'
                '<p:sldIdLst><p:sldId id="256" r:id="rId1"/></p:sldIdLst></p:presentation>',
            )
            zf.writestr(
                "ppt/_rels/presentation.xml.rels",
                '<?xml version="1.0" encoding="UTF-8"?>'
                '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
                '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="slides/slide1.xml"/>'
                "</Relationships>",
            )
            zf.writestr(
                "ppt/slides/slide1.xml",
                '<?xml version="1.0" encoding="UTF-8"?>'
                '<p:sld xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"><p:cSld><p:spTree/></p:cSld></p:sld>',
            )
    files["pptx"] = pptx_path

    # 4. Sample PNG & JPG
    png_path = tmp / "sample1.png"
    jpg_path = tmp / "sample2.jpg"
    try:
        from PIL import Image
        Image.new("RGB", (120, 80), color=(30, 120, 220)).save(png_path, "PNG")
        Image.new("RGB", (120, 80), color=(220, 90, 40)).save(jpg_path, "JPEG")
    except Exception:
        tiny_png = (
            b"\x89PNG\r\n\x1a\n\x00\x00\x00\rIHDR\x00\x00\x00\x01\x00\x00\x00\x01"
            b"\x08\x02\x00\x00\x00\x90wS\xde\x00\x00\x00\x0cIDATx\x9cc\xf8\xcf\xc0"
            b"\x00\x00\x03\x01\x01\x00\x18\xdd\x8d\xb0\x00\x00\x00\x00IEND\xaeB`\x82"
        )
        png_path.write_bytes(tiny_png)
        jpg_path.write_bytes(tiny_png)
    files["png"] = png_path
    files["jpg"] = jpg_path
    return files


def _is_up(url: str) -> bool:
    try:
        with urllib.request.urlopen(url, timeout=2) as r:
            return r.status < 500
    except Exception:
        return False


def _stop_proc(proc: subprocess.Popen | None) -> None:
    if proc is None:
        return
    if os.name == "nt":
        subprocess.run(["taskkill", "/F", "/T", "/PID", str(proc.pid)], stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)
    else:
        proc.terminate()


def _ensure_backend() -> subprocess.Popen | None:
    if _is_up(f"{BACKEND_URL}/openapi.json"):
        return None
    proc = subprocess.Popen(
        [sys.executable, "-m", "uvicorn", "main:app", "--host", "127.0.0.1", "--port", "8000"],
        cwd=str(BACKEND_DIR),
        stdout=subprocess.DEVNULL,
        stderr=subprocess.DEVNULL,
    )
    for _ in range(30):
        if _is_up(f"{BACKEND_URL}/openapi.json"):
            return proc
        time.sleep(0.5)
    return proc


def _ensure_frontend() -> subprocess.Popen | None:
    if _is_up(FRONTEND_URL):
        return None
    if not (ROOT / "package.json").exists():
        return None
    npm_bin = "npm.cmd" if os.name == "nt" else "npm"
    proc = subprocess.Popen(
        [npm_bin, "run", "dev", "--", "--port", "3000"],
        cwd=str(ROOT),
        stdout=subprocess.DEVNULL,
        stderr=subprocess.DEVNULL,
    )
    for _ in range(50):
        if _is_up(FRONTEND_URL):
            return proc
        time.sleep(0.5)
    return proc


def _encode_multipart(fields: dict[str, str], file_items: list[tuple[str, str, str, bytes]]) -> tuple[bytes, str]:
    boundary = "----VSCodeAllToolsBoundary7MA4YWxkTrZu0gW"
    buf = io.BytesIO()
    for k, v in fields.items():
        buf.write(f"--{boundary}\r\nContent-Disposition: form-data; name=\"{k}\"\r\n\r\n{v}\r\n".encode())
    for field_name, filename, ctype, data in file_items:
        buf.write(
            f"--{boundary}\r\nContent-Disposition: form-data; name=\"{field_name}\"; filename=\"{filename}\"\r\n"
            f"Content-Type: {ctype}\r\n\r\n".encode()
        )
        buf.write(data)
        buf.write(b"\r\n")
    buf.write(f"--{boundary}--\r\n".encode())
    return buf.getvalue(), f"multipart/form-data; boundary={boundary}"


def _unwrap_schema(schema: dict) -> dict:
    for branch_key in ("anyOf", "oneOf"):
        if branch_key in schema:
            for item in schema[branch_key]:
                if item.get("type") != "null":
                    merged = dict(item)
                    if "default" in schema and "default" not in merged:
                        merged["default"] = schema["default"]
                    return merged
    return schema


def _build_cases_for_route(path: str, props: dict, samples: dict[str, Path]) -> list[tuple[str, dict[str, str], list[tuple[str, str, str, bytes]]]]:
    p_low = path.lower()
    if "office-to-pdf" in p_low:
        test_files = [
            ("DOCX -> PDF", [("sample.docx", "application/vnd.openxmlformats-officedocument.wordprocessingml.document", samples["docx"].read_bytes())]),
            ("PPTX -> PDF", [("sample.pptx", "application/vnd.openxmlformats-officedocument.presentationml.presentation", samples["pptx"].read_bytes())]),
        ]
    elif "word-to-pdf" in p_low or "docx" in p_low:
        test_files = [("DOCX -> PDF", [("sample.docx", "application/vnd.openxmlformats-officedocument.wordprocessingml.document", samples["docx"].read_bytes())])]
    elif "powerpoint" in p_low or "ppt" in p_low:
        test_files = [("PPTX -> PDF", [("sample.pptx", "application/vnd.openxmlformats-officedocument.presentationml.presentation", samples["pptx"].read_bytes())])]
    elif "images-to-pdf" in p_low or "merge" in p_low:
        test_files = [(
            "Images -> PDF",
            [
                ("sample1.png", "image/png", samples["png"].read_bytes()),
                ("sample2.jpg", "image/jpeg", samples["jpg"].read_bytes()),
            ],
        )]
    elif "image" in p_low or "resize" in p_low or "compress" in p_low:
        test_files = [("Image", [("sample1.png", "image/png", samples["png"].read_bytes())])]
    elif "/v2/convert" in p_low:
        test_files = [
            ("PDF -> DOCX", [("sample.pdf", "application/pdf", samples["pdf"].read_bytes())]),
            ("DOCX -> PDF", [("sample.docx", "application/vnd.openxmlformats-officedocument.wordprocessingml.document", samples["docx"].read_bytes())]),
            ("PPTX -> PDF", [("sample.pptx", "application/vnd.openxmlformats-officedocument.presentationml.presentation", samples["pptx"].read_bytes())]),
        ]
    else:
        test_files = [("PDF -> DOCX", [("sample.pdf", "application/pdf", samples["pdf"].read_bytes())])]

    cases = []
    for label, chosen in test_files:
        fields: dict[str, str] = {}
        file_items: list[tuple[str, str, str, bytes]] = []
        in_ext = chosen[0][0].rsplit(".", 1)[-1].lower()
        target_fmt = "docx" if in_ext == "pdf" else "pdf"

        for fname, raw_schema in props.items():
            schema = _unwrap_schema(raw_schema)
            ftype = schema.get("type")
            ffmt = schema.get("format")
            is_array = ftype == "array"
            is_binary = ffmt == "binary" or (is_array and _unwrap_schema(schema.get("items", {})).get("format") == "binary")

            if is_binary:
                use_list = (chosen if len(chosen) > 1 else chosen * 2) if is_array else [chosen[0]]
                for fn, ct, raw in use_list:
                    file_items.append((fname, fn, ct, raw))
            elif ftype == "boolean":
                fields[fname] = "false"
            elif ftype in ("integer", "number"):
                if "width" in fname or "height" in fname:
                    fields[fname] = "64"
                elif "quality" in fname:
                    fields[fname] = "80"
                elif schema.get("default") is not None:
                    fields[fname] = str(schema["default"])
            else:
                if any(k in fname for k in ("target", "output", "format", "to_")):
                    fields[fname] = target_fmt
                elif "enum" in schema and schema["enum"]:
                    fields[fname] = str(schema["enum"][0])
                elif schema.get("default") is not None:
                    fields[fname] = str(schema["default"])

        cases.append((label, fields, file_items))
    return cases


def _discover_frontend_routes() -> list[str]:
    routes = ["/"]
    app_dir = ROOT / "app"
    if app_dir.exists():
        for page_file in app_dir.rglob("page.*"):
            if page_file.suffix not in {".tsx", ".jsx", ".js", ".ts"}:
                continue
            rel = page_file.parent.relative_to(app_dir)
            parts = [p for p in rel.parts if not (p.startswith("(") and p.endswith(")")) and not p.startswith("[")]
            route = "/" + "/".join(parts)
            if route not in routes:
                routes.append(route)
    return sorted(routes)


def main() -> int:
    results: list[tuple[str, str, str]] = []
    backend_proc = _ensure_backend()
    frontend_proc = _ensure_frontend()

    try:
        with tempfile.TemporaryDirectory() as tmp_str:
            samples = _make_sample_files(Path(tmp_str))

            # 1. Test all Backend OpenAPI endpoints
            if not _is_up(f"{BACKEND_URL}/openapi.json"):
                results.append(("BACKEND", "Startup", "FAIL (uvicorn did not start on :8000)"))
            else:
                with urllib.request.urlopen(f"{BACKEND_URL}/openapi.json", timeout=5) as r:
                    spec = json.loads(r.read().decode("utf-8"))

                schemas = spec.get("components", {}).get("schemas", {})
                for route, methods in sorted(spec.get("paths", {}).items()):
                    for method, meta in methods.items():
                        m_up = method.upper()
                        if m_up == "GET":
                            try:
                                with urllib.request.urlopen(f"{BACKEND_URL}{route}", timeout=10) as resp:
                                    results.append(("BACKEND", f"GET {route}", f"PASS ({resp.status})"))
                            except Exception as exc:
                                results.append(("BACKEND", f"GET {route}", f"FAIL ({exc})"))
                        elif m_up == "POST":
                            rb = meta.get("requestBody", {}).get("content", {})
                            mp = rb.get("multipart/form-data", {}).get("schema", {})
                            if "$ref" in mp:
                                ref_name = mp["$ref"].split("/")[-1]
                                mp = schemas.get(ref_name, {})
                            props = mp.get("properties", {})
                            for case_label, fields, file_items in _build_cases_for_route(route, props, samples):
                                body, ctype = _encode_multipart(fields, file_items)
                                req = urllib.request.Request(
                                    f"{BACKEND_URL}{route}",
                                    data=body,
                                    headers={"Content-Type": ctype},
                                    method="POST",
                                )
                                target_name = f"POST {route} [{case_label}]"
                                try:
                                    with urllib.request.urlopen(req, timeout=60) as resp:
                                        out = resp.read()
                                        ok = resp.status == 200 and len(out) > 20
                                        tag = "PASS" if ok else "FAIL"
                                        results.append(("BACKEND", target_name, f"{tag} ({resp.status}, {len(out)} bytes)"))
                                except urllib.error.HTTPError as he:
                                    err_body = he.read().decode("utf-8", errors="ignore")[:120]
                                    results.append(("BACKEND", target_name, f"FAIL (HTTP {he.code}: {err_body})"))
                                except Exception as exc:
                                    results.append(("BACKEND", target_name, f"FAIL ({exc})"))

        # 2. Test all Frontend tool routes
        if _is_up(FRONTEND_URL):
            for f_route in _discover_frontend_routes():
                try:
                    with urllib.request.urlopen(f"{FRONTEND_URL}{f_route}", timeout=15) as resp:
                        html = resp.read().decode("utf-8", errors="ignore")
                        has_err = any(marker in html for marker in ("__next_error__", "Application error:", "Build Error"))
                        tag = "FAIL (Next.js runtime/build error)" if has_err else f"PASS ({resp.status})"
                        results.append(("FRONTEND", f"GET {f_route}", tag))
                except Exception as exc:
                    results.append(("FRONTEND", f"GET {f_route}", f"FAIL ({exc})"))
        else:
            results.append(("FRONTEND", "All pages (:3000)", "FAIL (Next.js dev server did not start on :3000)"))

    finally:
        _stop_proc(frontend_proc)
        _stop_proc(backend_proc)

    print("\n" + "=" * 86)
    print(f"{'LAYER':<10} {'ENDPOINT / ROUTE':<42} {'RESULT'}")
    print("-" * 86)
    failures = 0
    for layer, target, status in results:
        print(f"{layer:<10} {target:<42} {status}")
        if status.startswith("FAIL"):
            failures += 1
    print("=" * 86)
    print(f"Summary: {len(results) - failures}/{len(results)} passed, {failures} failed.\n")
    return 1 if failures else 0


if __name__ == "__main__":
    raise SystemExit(main())
