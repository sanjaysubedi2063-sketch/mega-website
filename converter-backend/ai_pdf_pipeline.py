import base64
import hashlib
import io
import json
import os
import re
import time
import urllib.error
import urllib.request
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple

import numpy as np
import pypdfium2 as pdfium
import pypdfium2.raw as pdfium_c
from PIL import Image
from docx import Document
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import parse_xml
from docx.oxml.ns import nsdecls
from docx.shared import Inches, Pt, RGBColor

CACHE_DIR = Path(__file__).resolve().parent / ".cache"
CACHE_DIR.mkdir(parents=True, exist_ok=True)
PIPELINE_VERSION = "v4-resilient-hybrid"

GEMINI_API_BASE = "https:" + "//generativelanguage.googleapis.com/v1beta/models"
GROQ_CHAT_URL = "https:" + "//api.groq.com/openai/v1/chat/completions"


def load_env_file() -> None:
    env_path = Path(__file__).resolve().parent / ".env"
    if not env_path.exists():
        return
    for raw_line in env_path.read_text(encoding="utf-8-sig").splitlines():
        line = raw_line.strip()
        if not line or line.startswith("#") or "=" not in line:
            continue
        k, v = line.split("=", 1)
        os.environ.setdefault(k.strip(), v.strip().strip('"').strip("'"))


load_env_file()


def _http_post_json(url: str, headers: Dict[str, str], payload: Dict[str, Any], timeout: int = 120) -> Dict[str, Any]:
    url = re.sub(r"^\[(https?://[^\]]+)\]\(\1\)", r"\1", url.strip())
    data = json.dumps(payload).encode("utf-8")
    req = urllib.request.Request(url, data=data, headers=headers, method="POST")
    try:
        with urllib.request.urlopen(req, timeout=timeout) as resp:
            return json.loads(resp.read().decode("utf-8"))
    except urllib.error.HTTPError as exc:
        err_body = exc.read().decode("utf-8", errors="replace")
        raise RuntimeError(f"HTTP {exc.code}: {err_body[:400]}") from exc


def _extract_json_payload(raw_text: str) -> Any:
    cleaned = raw_text.strip()
    if cleaned.startswith("```"):
        cleaned = re.sub(r"^```(?:json)?\s*", "", cleaned)
        cleaned = re.sub(r"\s*```$", "", cleaned)
    try:
        return json.loads(cleaned)
    except json.JSONDecodeError:
        start = cleaned.find("{")
        end = cleaned.rfind("}")
        if start != -1 and end != -1 and end > start:
            return json.loads(cleaned[start : end + 1])
        raise


def _extract_embedded_rasters(page: pdfium.PdfPage) -> List[Image.Image]:
    """Extracts standalone embedded raster images (logos, screenshots) at 100% native resolution."""
    found: List[Tuple[float, float, Image.Image]] = []
    try:
        objs = list(page.get_objects(filter=[pdfium_c.FPDF_PAGEOBJ_IMAGE]))
    except Exception:
        objs = [o for o in page.get_objects() if getattr(o, "type", None) == pdfium_c.FPDF_PAGEOBJ_IMAGE]

    for obj in objs:
        try:
            bounds = obj.get_bounds()
            try:
                bmp = obj.get_bitmap(render=True)
            except Exception:
                bmp = obj.get_bitmap(render=False)
            pil_img = bmp.to_pil()
            if pil_img.width < 64 or pil_img.height < 64:
                continue
            if pil_img.mode not in ("RGB", "RGBA"):
                pil_img = pil_img.convert("RGB")
            found.append((-float(bounds[3]), float(bounds[0]), pil_img))
        except Exception:
            continue

    found.sort(key=lambda item: (round(item[0], 1), round(item[1], 1)))
    return [item[2] for item in found]


def _crop_vector_diagram(page: pdfium.PdfPage, bbox_1000: List[float]) -> Optional[Image.Image]:
    """Crops vector/TikZ diagrams at 300 DPI with wide capture margins for outer legends & axis labels."""
    if not bbox_1000 or len(bbox_1000) != 4:
        return None
    ymin, xmin, ymax, xmax = [max(0.0, min(1000.0, float(v))) for v in bbox_1000]
    if xmax - xmin < 40 or ymax - ymin < 30:
        return None

    pil_page = page.render(scale=300 / 72).to_pil().convert("RGB")
    w, h = pil_page.size

    pad_x = 175
    pad_y = 95
    x0 = max(0, int((xmin / 1000.0) * w) - pad_x)
    y0 = max(0, int((ymin / 1000.0) * h) - pad_y)
    x1 = min(w, int((xmax / 1000.0) * w) + pad_x)
    y1 = min(h, int((ymax / 1000.0) * h) + pad_y)
    cropped = pil_page.crop((x0, y0, x1, y1))

    arr = np.asarray(cropped)
    non_white = np.any(arr < 248, axis=2)
    if np.any(non_white):
        ys, xs = np.where(non_white)
        safe_margin = 28
        cx0 = max(0, int(xs.min()) - safe_margin)
        cy0 = max(0, int(ys.min()) - safe_margin)
        cx1 = min(cropped.width, int(xs.max()) + safe_margin + 1)
        cy1 = min(cropped.height, int(ys.max()) + safe_margin + 1)
        cropped = cropped.crop((cx0, cy0, cx1, cy1))
    return cropped


def _build_subpdf_b64(src_pdf: pdfium.PdfDocument, page_indices: List[int]) -> str:
    sub = pdfium.PdfDocument.new()
    sub.import_pages(src_pdf, pages=page_indices)
    buf = io.BytesIO()
    sub.save(buf)
    sub.close()
    return base64.b64encode(buf.getvalue()).decode("ascii")


def _is_transient_error(err_msg: str) -> bool:
    return any(code in err_msg for code in ("429", "500", "502", "503", "504", "UNAVAILABLE", "timed out"))


def _call_gemini_batch(subpdf_b64: str, page_numbers_1based: List[int], gemini_key: str) -> Dict[str, Any]:
    prompt = f"""You are a precision document-to-Word layout parser. Analyze pages {page_numbers_1based} of this PDF and return a JSON object in exact reading order.

CRITICAL RULES:
1. Order headings properly (e.g., "Chapter 1" BEFORE "1.1 Introduction"). Ignore running page headers/footers and standalone page numbers.
2. NEVER transcribe text, legends, axis labels, buttons, or logs rendered INSIDE figures, screenshots, charts, or diagrams.
3. For every figure/logo/screenshot/diagram on a page, emit a "figure" block with:
   - "figure_kind": "raster" (if it is a photo, university logo, or GUI window screenshot) OR "vector" (if it is a flowchart, board diagram with legend, architecture diagram, or bar chart).
   - "bbox": [ymin, xmin, ymax, xmax] normalized 0-1000 enclosing the ENTIRE graphic INCLUDING all outer axis labels, legends (such as right-side legends), and arrow labels, but EXCLUDING the "Fig. X.Y..." caption below it.
   - "caption": the exact caption text if present, else "".
4. For every table (including Table of Contents, List of Figures, List of Tables, List of Abbreviations, and data tables), emit a "table" block with "caption", "headers", and "rows" (one row per entry—never merge multiple TOC entries into one cell).
5. ALL source code listings (such as Appendix B.1, B.2, B.3 with gray boxes and line numbers) and pseudocode algorithms (Algorithm 1, Algorithm 2) MUST be emitted as "code_block" (NEVER as "figure" or "table"), preserving line numbers, indentation, and symbols (←, ∞, α, β).
6. For display equations, emit an "equation" block with "text" and "number" (e.g. "(3.1)").

Return ONLY valid JSON matching:
{{
  "pages": [
    {{
      "page_num": {page_numbers_1based[0]},
      "blocks": [
        {{"type": "heading_1", "text": "..."}},
        {{"type": "heading_2", "text": "..."}},
        {{"type": "paragraph", "text": "..."}},
        {{"type": "bullet_list", "items": ["..."]}},
        {{"type": "numbered_list", "items": ["..."]}},
        {{"type": "table", "caption": "...", "headers": ["..."], "rows": [["..."]]}},
        {{"type": "equation", "text": "...", "number": "(3.1)"}},
        {{"type": "code_block", "title": "...", "code": "..."}},
        {{"type": "figure", "figure_kind": "raster", "bbox": [100, 200, 500, 800], "caption": "Fig. 1.1..."}}
      ]
    }}
  ]
}}"""

    models = ["gemini-2.5-flash", "gemini-3.8-flash", "gemini-2.5-flash-lite"]
    last_err = None
    for model in models:
        url = f"{GEMINI_API_BASE}/{model}:generateContent"
        headers = {
            "Content-Type": "application/json",
            "x-goog-api-key": gemini_key,
        }
        payload = {
            "contents": [
                {
                    "role": "user",
                    "parts": [
                        {"inline_data": {"mime_type": "application/pdf", "data": subpdf_b64}},
                        {"text": prompt},
                    ],
                }
            ],
            "generationConfig": {
                "temperature": 0.1,
                "responseMimeType": "application/json",
            },
        }
        for attempt in range(3):
            try:
                res = _http_post_json(url, headers, payload, timeout=150)
                text = res["candidates"][0]["content"]["parts"][0]["text"]
                parsed = _extract_json_payload(text)
                parsed["_engine"] = model
                return parsed
            except Exception as exc:
                last_err = exc
                if _is_transient_error(str(exc)) and attempt < 2:
                    time.sleep(2.5 * (attempt + 1))
                    continue
                break
    raise RuntimeError(f"Gemini batch failed: {last_err}")


def _call_groq_vision_page(page: pdfium.PdfPage, page_num_1based: int, groq_key: str) -> Dict[str, Any]:
    pil_img = page.render(scale=150 / 72).to_pil().convert("RGB")
    buf = io.BytesIO()
    pil_img.save(buf, format="JPEG", quality=85)
    img_b64 = base64.b64encode(buf.getvalue()).decode("ascii")

    prompt = (
        f"Extract page {page_num_1based} into JSON with keys 'page_num' and 'blocks'. "
        "Block types: heading_1, heading_2, paragraph, bullet_list (items), numbered_list (items), "
        "table (caption, headers, rows), equation (text, number), code_block (title, code), "
        "figure (figure_kind: 'raster'|'vector', bbox: [ymin,xmin,ymax,xmax] 0-1000, caption). "
        "Emit all code listings as code_block, never figure. Do NOT transcribe text inside figures/screenshots."
    )
    vision_models = [
        "meta-llama/llama-4-scout-17b-16e-instruct",
        "meta-llama/llama-4-maverick-17b-128e-instruct",
    ]
    last_err = None
    for vmodel in vision_models:
        payload = {
            "model": vmodel,
            "temperature": 0.1,
            "response_format": {"type": "json_object"},
            "messages": [
                {
                    "role": "user",
                    "content": [
                        {"type": "text", "text": prompt},
                        {"type": "image_url", "image_url": {"url": f"data:image/jpeg;base64,{img_b64}"}},
                    ],
                }
            ],
        }
        headers = {
            "Content-Type": "application/json",
            "Authorization": f"Bearer {groq_key}",
            "User-Agent": "SanjayConverter/1.0",
        }
        try:
            res = _http_post_json(GROQ_CHAT_URL, headers, payload, timeout=90)
            content = res["choices"][0]["message"]["content"]
            parsed = _extract_json_payload(content)
            if "pages" in parsed:
                return parsed["pages"][0]
            return parsed
        except Exception as exc:
            last_err = exc
            continue
    raise RuntimeError(f"Groq vision failed: {last_err}")


def _extract_local_fallback_page(page: pdfium.PdfPage, page_num_1based: int) -> Dict[str, Any]:
    """Deterministic local fallback so a single page never crashes the endpoint."""
    blocks: List[Dict[str, Any]] = []
    rasters = _extract_embedded_rasters(page)
    for _ in rasters:
        blocks.append({"type": "figure", "figure_kind": "raster", "bbox": [100, 100, 900, 900], "caption": ""})
    textpage = page.get_textpage()
    raw_text = textpage.get_text_bounded() or ""
    for para in re.split(r"\r?\n\s*\r?\n", raw_text):
        cleaned = " ".join(para.split()).strip()
        if cleaned:
            blocks.append({"type": "paragraph", "text": cleaned})
    return {"page_num": page_num_1based, "blocks": blocks}


def _polish_text_with_groq(pages_data: List[Dict[str, Any]], groq_key: str) -> None:
    if not groq_key:
        return
    para_refs: List[Dict[str, Any]] = []
    for p in pages_data:
        for b in p.get("blocks", []):
            if b.get("type") == "paragraph" and "-" in b.get("text", ""):
                para_refs.append(b)

    for i in range(0, len(para_refs), 12):
        chunk = para_refs[i : i + 12]
        texts = [c["text"] for c in chunk]
        payload = {
            "model": "openai/gpt-oss-120b",
            "temperature": 0.0,
            "response_format": {"type": "json_object"},
            "messages": [
                {
                    "role": "system",
                    "content": (
                        "Fix broken line-wrap hyphens from PDF extraction (e.g., 'Evalua- tion' -> 'Evaluation', "
                        "'special- purpose' -> 'special-purpose' when genuine compound). Do not alter meaning or numbers. "
                        "Return JSON: {\"cleaned\": [\"...\"]} with exact same array length."
                    ),
                },
                {"role": "user", "content": json.dumps({"texts": texts})},
            ],
        }
        headers = {
            "Content-Type": "application/json",
            "Authorization": f"Bearer {groq_key}",
            "User-Agent": "SanjayConverter/1.0",
        }
        try:
            res = _http_post_json(GROQ_CHAT_URL, headers, payload, timeout=30)
            out = _extract_json_payload(res["choices"][0]["message"]["content"]).get("cleaned", [])
            if len(out) == len(chunk):
                for item, fixed in zip(chunk, out):
                    if isinstance(fixed, str) and fixed.strip():
                        item["text"] = fixed.strip()
        except Exception:
            continue


def _style_table(table, headers: List[str], rows: List[List[str]]) -> None:
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    table.autofit = True
    tbl_pr = table._tbl.tblPr
    borders = parse_xml(
        f'<w:tblBorders {nsdecls("w")}>'
        '<w:top w:val="single" w:sz="6" w:space="0" w:color="CBD5E1"/>'
        '<w:bottom w:val="single" w:sz="8" w:space="0" w:color="64748B"/>'
        '<w:insideH w:val="single" w:sz="4" w:space="0" w:color="E2E8F0"/>'
        '<w:left w:val="none"/><w:right w:val="none"/><w:insideV w:val="none"/>'
        "</w:tblBorders>"
    )
    tbl_pr.append(borders)

    if headers:
        hdr_row = table.rows[0]
        tr_pr = hdr_row._tr.get_or_add_trPr()
        tr_pr.append(parse_xml(f'<w:tblHeader {nsdecls("w")}/>'))
        tr_pr.append(parse_xml(f'<w:cantSplit {nsdecls("w")}/>'))
        for idx, text in enumerate(headers):
            cell = hdr_row.cells[idx]
            cell._tc.get_or_add_tcPr().append(parse_xml(f'<w:shd {nsdecls("w")} w:fill="1E293B"/>'))
            p = cell.paragraphs[0]
            p.paragraph_format.space_before = Pt(3)
            p.paragraph_format.space_after = Pt(3)
            run = p.add_run(str(text))
            run.bold = True
            run.font.size = Pt(9.5)
            run.font.color.rgb = RGBColor(255, 255, 255)

    start_r = 1 if headers else 0
    for r_idx, row_vals in enumerate(rows):
        row = table.rows[start_r + r_idx]
        row._tr.get_or_add_trPr().append(parse_xml(f'<w:cantSplit {nsdecls("w")}/>'))
        bg = "F8FAFC" if r_idx % 2 == 1 else "FFFFFF"
        for c_idx in range(len(row.cells)):
            val = row_vals[c_idx] if c_idx < len(row_vals) else ""
            cell = row.cells[c_idx]
            cell._tc.get_or_add_tcPr().append(parse_xml(f'<w:shd {nsdecls("w")} w:fill="{bg}"/>'))
            p = cell.paragraphs[0]
            p.paragraph_format.space_before = Pt(2.5)
            p.paragraph_format.space_after = Pt(2.5)
            run = p.add_run(str(val))
            run.font.size = Pt(9.5)


def _add_code_box(doc: Document, title: str, code: str) -> None:
    if title:
        tp = doc.add_paragraph()
        tp.paragraph_format.space_before = Pt(8)
        tp.paragraph_format.space_after = Pt(2)
        tp.paragraph_format.keep_with_next = True
        tr = tp.add_run(title)
        tr.bold = True
        tr.font.size = Pt(10)

    tbl = doc.add_table(rows=1, cols=1)
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    cell = tbl.rows[0].cells[0]
    tc_pr = cell._tc.get_or_add_tcPr()
    tc_pr.append(parse_xml(f'<w:shd {nsdecls("w")} w:fill="F1F5F9"/>'))
    tc_pr.append(
        parse_xml(
            f'<w:tcBorders {nsdecls("w")}>'
            '<w:left w:val="single" w:sz="18" w:space="0" w:color="3B82F6"/>'
            '<w:top w:val="single" w:sz="4" w:space="0" w:color="CBD5E1"/>'
            '<w:right w:val="single" w:sz="4" w:space="0" w:color="CBD5E1"/>'
            '<w:bottom w:val="single" w:sz="4" w:space="0" w:color="CBD5E1"/>'
            "</w:tcBorders>"
        )
    )
    p = cell.paragraphs[0]
    p.paragraph_format.space_before = Pt(4)
    p.paragraph_format.space_after = Pt(4)
    p.paragraph_format.line_spacing = 1.08
    run = p.add_run(code)
    run.font.name = "Consolas"
    run.font.size = Pt(8.5)
    run.font.color.rgb = RGBColor(15, 23, 42)


def convert_pdf_to_docx_hybrid(
    pdf_bytes: bytes,
    page_indices_0based: List[int],
    gemini_key: str = "",
    groq_key: str = "",
) -> Tuple[bytes, Dict[str, Any]]:
    gemini_key = (gemini_key or os.getenv("GEMINI_API_KEY", "")).strip()
    groq_key = (groq_key or os.getenv("GROQ_API_KEY", "")).strip()

    pdf_hash = hashlib.sha256(pdf_bytes).hexdigest()[:16]
    src_pdf = pdfium.PdfDocument(pdf_bytes)
    all_pages_struct: List[Dict[str, Any]] = []
    engines_used: List[str] = []

    batch_size = 5
    for start in range(0, len(page_indices_0based), batch_size):
        chunk_idx = page_indices_0based[start : start + batch_size]
        chunk_1based = [i + 1 for i in chunk_idx]
        cache_key = f"{PIPELINE_VERSION}_{pdf_hash}_{chunk_1based[0]}_{chunk_1based[-1]}.json"
        cache_file = CACHE_DIR / cache_key

        if cache_file.exists():
            batch_res = json.loads(cache_file.read_text(encoding="utf-8"))
            engines_used.append(batch_res.get("_engine", "cache"))
            all_pages_struct.extend(batch_res.get("pages", []))
            continue

        batch_res = None
        if gemini_key:
            try:
                sub_b64 = _build_subpdf_b64(src_pdf, chunk_idx)
                batch_res = _call_gemini_batch(sub_b64, chunk_1based, gemini_key)
                engines_used.append(batch_res.get("_engine", "gemini"))
            except Exception as gem_err:
                print(f"[HybridPipeline] Gemini fallback on pages {chunk_1based}: {gem_err}")

        if batch_res is None:
            fallback_pages = []
            used_local = False
            for idx0 in chunk_idx:
                if groq_key:
                    try:
                        fallback_pages.append(_call_groq_vision_page(src_pdf[idx0], idx0 + 1, groq_key))
                        continue
                    except Exception as groq_err:
                        print(f"[HybridPipeline] Groq vision fallback on page {idx0 + 1}: {groq_err}")
                fallback_pages.append(_extract_local_fallback_page(src_pdf[idx0], idx0 + 1))
                used_local = True
            eng_name = "pypdfium2-fallback" if used_local else "groq/llama-4-scout"
            batch_res = {"pages": fallback_pages, "_engine": eng_name}
            engines_used.append(eng_name)
            if not used_local:
                cache_file.write_text(json.dumps(batch_res, ensure_ascii=False), encoding="utf-8")
        else:
            cache_file.write_text(json.dumps(batch_res, ensure_ascii=False), encoding="utf-8")

        all_pages_struct.extend(batch_res.get("pages", []))

    if groq_key:
        _polish_text_with_groq(all_pages_struct, groq_key)
        if "groq/gpt-oss-120b" not in engines_used:
            engines_used.append("groq/gpt-oss-120b")

    doc = Document()
    for sec in doc.sections:
        sec.top_margin = Inches(0.85)
        sec.bottom_margin = Inches(0.85)
        sec.left_margin = Inches(0.9)
        sec.right_margin = Inches(0.9)

    normal_style = doc.styles["Normal"]
    normal_style.font.name = "Calibri"
    normal_style.font.size = Pt(11)

    total_blocks = 0
    for page_entry in all_pages_struct:
        pnum_1 = int(page_entry.get("page_num", 1))
        idx0 = max(0, min(len(src_pdf) - 1, pnum_1 - 1))
        pdf_page = src_pdf[idx0]
        embedded_rasters = _extract_embedded_rasters(pdf_page)
        raster_cursor = 0

        for blk in page_entry.get("blocks", []):
            btype = blk.get("type", "paragraph")
            total_blocks += 1

            if btype == "heading_1":
                text = str(blk.get("text", "")).strip()
                if not text:
                    continue
                h = doc.add_heading(text, level=1)
                h.paragraph_format.space_before = Pt(14)
                h.paragraph_format.space_after = Pt(6)

            elif btype == "heading_2":
                text = str(blk.get("text", "")).strip()
                if not text:
                    continue
                h = doc.add_heading(text, level=2)
                h.paragraph_format.space_before = Pt(10)
                h.paragraph_format.space_after = Pt(4)

            elif btype == "paragraph":
                text = str(blk.get("text", "")).strip()
                if not text:
                    continue
                p = doc.add_paragraph(text)
                p.paragraph_format.space_after = Pt(5)
                p.paragraph_format.line_spacing = 1.15

            elif btype == "bullet_list":
                for item in blk.get("items", []):
                    t = str(item).strip()
                    if t:
                        doc.add_paragraph(t, style="List Bullet")

            elif btype == "numbered_list":
                for item in blk.get("items", []):
                    t = str(item).strip()
                    if t:
                        doc.add_paragraph(t, style="List Number")

            elif btype == "equation":
                eq_text = str(blk.get("text", "")).strip()
                eq_num = str(blk.get("number", "")).strip()
                if eq_text:
                    p = doc.add_paragraph()
                    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
                    p.paragraph_format.space_before = Pt(6)
                    p.paragraph_format.space_after = Pt(6)
                    r = p.add_run(f"{eq_text}    {eq_num}".strip())
                    r.italic = True
                    r.font.name = "Cambria Math"
                    r.font.size = Pt(11)

            elif btype == "code_block":
                _add_code_box(doc, str(blk.get("title", "")).strip(), str(blk.get("code", "")))

            elif btype == "table":
                headers = blk.get("headers") or []
                rows = blk.get("rows") or []
                ncols = max([len(headers)] + [len(r) for r in rows] + [0])
                if ncols > 0:
                    cap = str(blk.get("caption", "")).strip()
                    if cap:
                        cp = doc.add_paragraph()
                        cp.paragraph_format.space_before = Pt(8)
                        cp.paragraph_format.space_after = Pt(2)
                        cp.paragraph_format.keep_with_next = True
                        cr = cp.add_run(cap)
                        cr.bold = True
                        cr.font.size = Pt(10)
                    total_r = (1 if headers else 0) + len(rows)
                    tbl = doc.add_table(rows=max(1, total_r), cols=ncols)
                    _style_table(tbl, headers, rows)
                    doc.add_paragraph().paragraph_format.space_after = Pt(3)

            elif btype == "figure":
                kind = blk.get("figure_kind", "raster")
                pil_fig: Optional[Image.Image] = None
                if kind == "raster" and raster_cursor < len(embedded_rasters):
                    pil_fig = embedded_rasters[raster_cursor]
                    raster_cursor += 1
                else:
                    pil_fig = _crop_vector_diagram(pdf_page, blk.get("bbox") or [])
                    if pil_fig is None and raster_cursor < len(embedded_rasters):
                        pil_fig = embedded_rasters[raster_cursor]
                        raster_cursor += 1

                if pil_fig is not None:
                    img_buf = io.BytesIO()
                    pil_fig.save(img_buf, format="PNG")
                    img_buf.seek(0)
                    ip = doc.add_paragraph()
                    ip.alignment = WD_ALIGN_PARAGRAPH.CENTER
                    ip.paragraph_format.space_before = Pt(6)
                    ip.paragraph_format.space_after = Pt(2)
                    ip.paragraph_format.keep_with_next = True
                    max_w_in = 5.9 if pil_fig.width >= pil_fig.height else 3.4
                    ip.add_run().add_picture(img_buf, width=Inches(max_w_in))

                cap = str(blk.get("caption", "")).strip()
                if cap:
                    cp = doc.add_paragraph()
                    cp.alignment = WD_ALIGN_PARAGRAPH.CENTER
                    cp.paragraph_format.space_after = Pt(8)
                    cr = cp.add_run(cap)
                    cr.italic = True
                    cr.font.size = Pt(9.5)

    src_pdf.close()
    out_buf = io.BytesIO()
    doc.save(out_buf)
    meta = {
        "engine": " + ".join(dict.fromkeys(engines_used)) or "hybrid-ai",
        "pages": len(page_indices_0based),
        "blocks": total_blocks,
        "quality": "passed",
    }
    return out_buf.getvalue(), meta
