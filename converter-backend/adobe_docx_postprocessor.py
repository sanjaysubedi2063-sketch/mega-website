import io
import re
import zipfile
import pymupdf
from docx import Document as DocxDocument
from docx.shared import Inches, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn


W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
A_NS = "http://schemas.openxmlformats.org/drawingml/2006/main"
V_NS = "urn:schemas-microsoft-com:vml"
MONO_HINTS = ("mono", "courier", "consolas", "menlo", "monaco", "code", "cmtt", "sftt", "fixed", "typewriter")

COMPOUND_PREFIXES = {
    "self", "well", "non", "multi", "two", "three", "four", "five", "six", "twenty", "forty",
    "ai", "score", "per", "stand", "half", "open", "real", "end", "mid", "sub", "pre", "post",
    "co", "re", "ex", "anti", "cross", "over", "under", "full", "time", "step", "one", "nepali",
    "hand", "game", "search", "best", "worst", "move", "turn", "board", "tiger", "goat", "depth",
    "odd", "even", "out", "special", "tree", "square", "killer", "alpha", "beta", "zero", "high",
}


def _remove_paragraph(p) -> None:
    el = p._element
    parent = el.getparent()
    if parent is not None:
        parent.remove(el)


def _has_raster_image(p) -> bool:
    el = p._element
    return bool(el.findall(f".//{{{A_NS}}}blip") or el.findall(f".//{{{V_NS}}}imagedata"))


def _is_mono_span(span: dict) -> bool:
    if (span.get("flags", 0) & 8) != 0:
        return True
    fl = (span.get("font") or "").lower()
    return any(h in fl for h in MONO_HINTS)


# ---------------------------------------------------------------------------
# 1. Embedded Raster Images (Cover/Header Logos + Captioned Screenshots)
# ---------------------------------------------------------------------------
def _repair_embedded_raster_images(doc: DocxDocument, pdf_doc: pymupdf.Document) -> set[str]:
    """Extract embedded raster images (top-of-page logos + figure screenshots) from any PDF."""
    repaired_captions: set[str] = set()
    cap_re = re.compile(r"^(Fig\.|Figure|Chart|Diagram)\s*([A-Z0-9]+(?:[.\-]\d+)*)", re.IGNORECASE)
    stop_re = re.compile(r"^(Fig\.|Figure|Chart|Diagram|Table|Algorithm|Chapter|Appendix)\b", re.IGNORECASE)

    for page in pdf_doc:
        img_infos = page.get_images(full=True)
        if not img_infos:
            continue

        placed_imgs: list[tuple[pymupdf.Rect, bytes, float]] = []
        seen_xrefs: set[int] = set()
        for info in img_infos:
            xref = info[0]
            if xref in seen_xrefs:
                continue
            seen_xrefs.add(xref)
            rects = page.get_image_rects(xref)
            if not rects:
                continue
            extracted = pdf_doc.extract_image(xref)
            img_bytes = extracted.get("image")
            if not img_bytes:
                continue
            for r in rects:
                if r.width < 24 or r.height < 24:
                    continue
                max_w = 2.0 if r.width < 220 else 6.2
                placed_imgs.append((r, img_bytes, min(max_w, max(1.0, r.width / 72.0))))

        if not placed_imgs:
            continue
        placed_imgs.sort(key=lambda item: item[0].y0)

        lines: list[tuple[pymupdf.Rect, str]] = []
        for b in page.get_text("dict").get("blocks", []):
            for ln in b.get("lines", []):
                txt = "".join(s.get("text", "") for s in ln.get("spans", [])).strip()
                if txt:
                    lines.append((pymupdf.Rect(ln["bbox"]), txt))
        lines.sort(key=lambda item: item[0].y0)

        caps = [(lr, ltxt, cap_re.match(ltxt)) for lr, ltxt in lines if cap_re.match(ltxt)]
        used_img_indices: set[int] = set()

        # 1a. Captioned raster figures (single or multi-panel screenshots above Fig. X.Y)
        for c_idx, (cap_rect, _, m) in enumerate(caps):
            prefix = "Fig." if m.group(1).lower().startswith("fig") else m.group(1).title()
            fig_key = f"{prefix} {m.group(2)}"
            min_y = caps[c_idx - 1][0].y1 if c_idx > 0 else 36.0
            for lr, ltxt in lines:
                if min_y < lr.y1 < cap_rect.y0 - 15.0 and lr.width > page.rect.width * 0.62 and len(ltxt) > 65:
                    min_y = max(min_y, lr.y1)

            matched = [
                (i, item) for i, item in enumerate(placed_imgs)
                if i not in used_img_indices and item[0].y0 >= min_y - 4.0 and item[0].y1 <= cap_rect.y0 + 4.0
            ]
            if not matched:
                continue
            for i, _ in matched:
                used_img_indices.add(i)
            repaired_captions.add(fig_key)

            idx = 0
            while idx < len(doc.paragraphs):
                dm = cap_re.match(doc.paragraphs[idx].text.strip())
                if dm:
                    dp = "Fig." if dm.group(1).lower().startswith("fig") else dm.group(1).title()
                    if f"{dp} {dm.group(2)}" == fig_key:
                        back = idx - 1
                        removed = 0
                        while back >= max(0, idx - 90):
                            prev_p = doc.paragraphs[back]
                            ptxt = prev_p.text.strip()
                            if stop_re.match(ptxt) or (prev_p.style and prev_p.style.name.startswith("Heading")):
                                break
                            if len(ptxt) > 95 and not _has_raster_image(prev_p):
                                break
                            _remove_paragraph(prev_p)
                            removed += 1
                            back -= 1
                        idx -= removed
                        cap_p = doc.paragraphs[idx]
                        for _, (_, ibytes, win) in matched:
                            ip = cap_p.insert_paragraph_before("")
                            ip.alignment = WD_ALIGN_PARAGRAPH.CENTER
                            ip.paragraph_format.space_before = Pt(4)
                            ip.paragraph_format.space_after = Pt(2)
                            ip.paragraph_format.keep_with_next = True
                            ip.add_run().add_picture(io.BytesIO(ibytes), width=Inches(win))
                        break
                idx += 1

        # 1b. Uncaptioned raster images (including top-of-page cover logos with no lines above)
        for i, (irect, ibytes, win) in enumerate(placed_imgs):
            if i in used_img_indices:
                continue
            above_lines = [ltxt for lr, ltxt in lines if lr.y1 <= irect.y0 + 6.0 and len(ltxt) >= 5]
            below_lines = [ltxt for lr, ltxt in lines if lr.y0 >= irect.y1 - 6.0 and len(ltxt) >= 5]

            if above_lines:
                anchor_txt = above_lines[-1][:36]
                for idx, p in enumerate(doc.paragraphs):
                    if anchor_txt in p.text:
                        has_next_img = idx + 1 < len(doc.paragraphs) and _has_raster_image(doc.paragraphs[idx + 1])
                        if not has_next_img:
                            nxt_p = doc.paragraphs[idx + 1] if idx + 1 < len(doc.paragraphs) else None
                            ip = nxt_p.insert_paragraph_before("") if nxt_p is not None else doc.add_paragraph("")
                            ip.alignment = WD_ALIGN_PARAGRAPH.CENTER
                            ip.paragraph_format.space_before = Pt(6)
                            ip.paragraph_format.space_after = Pt(6)
                            ip.add_run().add_picture(io.BytesIO(ibytes), width=Inches(win))
                        break
            elif below_lines:
                anchor_txt = below_lines[0][:36]
                for idx, p in enumerate(doc.paragraphs):
                    if anchor_txt in p.text:
                        has_prev_img = idx > 0 and _has_raster_image(doc.paragraphs[idx - 1])
                        if not has_prev_img:
                            ip = p.insert_paragraph_before("")
                            ip.alignment = WD_ALIGN_PARAGRAPH.CENTER
                            ip.paragraph_format.space_before = Pt(0)
                            ip.paragraph_format.space_after = Pt(8)
                            ip.add_run().add_picture(io.BytesIO(ibytes), width=Inches(win))
                        break

    return repaired_captions


# ---------------------------------------------------------------------------
# 2. Vector Diagrams & Charts (Fig. 1.1, 2.1, 3.1, 4.4)
# ---------------------------------------------------------------------------
def _repair_vector_figures(doc: DocxDocument, pdf_doc: pymupdf.Document, skip_captions: set[str]) -> None:
    renders: dict[str, tuple[bytes, float]] = {}
    cap_re = re.compile(r"^(Fig\.|Figure|Chart|Diagram)\s*([A-Z0-9]+(?:[.\-]\d+)*)", re.IGNORECASE)
    tbl_re = re.compile(r"^Table\s+[A-Z0-9]+", re.IGNORECASE)
    stop_re = re.compile(r"^(Fig\.|Figure|Chart|Diagram|Table|Algorithm|Chapter|Appendix)\b", re.IGNORECASE)

    for page in pdf_doc:
        lines: list[tuple[pymupdf.Rect, str]] = []
        for b in page.get_text("dict").get("blocks", []):
            for ln in b.get("lines", []):
                txt = "".join(s.get("text", "") for s in ln.get("spans", [])).strip()
                if txt:
                    lines.append((pymupdf.Rect(ln["bbox"]), txt))
        lines.sort(key=lambda item: item[0].y0)

        h_rules = [
            pymupdf.Rect(d["rect"]) for d in page.get_drawings()
            if pymupdf.Rect(d["rect"]).width > page.rect.width * 0.45 and pymupdf.Rect(d["rect"]).height <= 3.0
        ]
        h_rules.sort(key=lambda r: r.y0)

        for cap_rect, cap_txt in lines:
            m = cap_re.match(cap_txt)
            if not m:
                continue
            prefix = "Fig." if m.group(1).lower().startswith("fig") else m.group(1).title()
            fig_key = f"{prefix} {m.group(2)}"
            if fig_key in skip_captions:
                continue

            y_top = max(54.0, cap_rect.y0 - 340.0)
            for lr, ltxt in lines:
                if lr.y1 < cap_rect.y0 - 15.0 and lr.y0 >= y_top:
                    if cap_re.match(ltxt) or (lr.width > page.rect.width * 0.62 and len(ltxt) > 55):
                        y_top = max(y_top, lr.y1 + 3.0)
                    elif tbl_re.match(ltxt):
                        tbl_rules = [r.y1 for r in h_rules if lr.y1 < r.y0 < cap_rect.y0 - 80.0]
                        if tbl_rules:
                            y_top = max(y_top, max(tbl_rules) + 8.0)

            clip = pymupdf.Rect(54.0, y_top, page.rect.width - 54.0, cap_rect.y0 - 2.0)
            if clip.height < 40.0 or clip.width < 100.0:
                continue
            pix = page.get_pixmap(clip=clip, matrix=pymupdf.Matrix(300 / 72, 300 / 72), alpha=False)
            renders[fig_key] = (pix.tobytes("png"), min(6.2, clip.width / 72.0))

    idx = 0
    while idx < len(doc.paragraphs):
        m = cap_re.match(doc.paragraphs[idx].text.strip())
        if not m:
            idx += 1
            continue
        prefix = "Fig." if m.group(1).lower().startswith("fig") else m.group(1).title()
        fig_key = f"{prefix} {m.group(2)}"
        if fig_key not in renders:
            idx += 1
            continue

        png_bytes, width_in = renders[fig_key]
        back = idx - 1
        removed = 0
        while back >= max(0, idx - 35):
            prev_p = doc.paragraphs[back]
            ptxt = prev_p.text.strip()
            if stop_re.match(ptxt) or (prev_p.style and prev_p.style.name.startswith("Heading")):
                break
            if len(ptxt) > 85 and not _has_raster_image(prev_p):
                break
            _remove_paragraph(prev_p)
            removed += 1
            back -= 1

        idx -= removed
        cap_p = doc.paragraphs[idx]
        ip = cap_p.insert_paragraph_before("")
        ip.alignment = WD_ALIGN_PARAGRAPH.CENTER
        ip.paragraph_format.space_before = Pt(4)
        ip.paragraph_format.space_after = Pt(2)
        ip.paragraph_format.keep_with_next = True
        ip.add_run().add_picture(io.BytesIO(png_bytes), width=Inches(width_in))
        idx += 2


# ---------------------------------------------------------------------------
# 3. Displayed Equations & Algorithms (3.1, 3.2, 3.3, Algorithm 1 & 2)
# ---------------------------------------------------------------------------
def _repair_equations_and_algorithms(doc: DocxDocument, pdf_doc: pymupdf.Document) -> None:
    eq_tag_re = re.compile(r"^\(\d+(?:\.\d+)?\)$")
    alg_re = re.compile(r"^Algorithm\s+(\d+)\b", re.IGNORECASE)
    alg_clips: dict[str, tuple[bytes, float]] = {}
    eq_clips: list[tuple[str, str, bytes, float]] = []

    for page in pdf_doc:
        lines: list[tuple[pymupdf.Rect, str]] = []
        tag_rects: list[tuple[pymupdf.Rect, str]] = []
        for b in page.get_text("dict").get("blocks", []):
            for ln in b.get("lines", []):
                txt = "".join(s.get("text", "") for s in ln.get("spans", [])).strip()
                if txt:
                    lines.append((pymupdf.Rect(ln["bbox"]), txt))
                for s in ln.get("spans", []):
                    stxt = s.get("text", "").strip()
                    sr = pymupdf.Rect(s["bbox"])
                    if eq_tag_re.match(stxt) and sr.x0 > page.rect.width * 0.72:
                        tag_rects.append((sr, stxt))
        lines.sort(key=lambda item: item[0].y0)

        h_rules = [
            pymupdf.Rect(d["rect"]) for d in page.get_drawings()
            if pymupdf.Rect(d["rect"]).width > page.rect.width * 0.55 and pymupdf.Rect(d["rect"]).height <= 3.0
        ]
        h_rules.sort(key=lambda r: r.y0)

        for lr, ltxt in lines:
            am = alg_re.match(ltxt)
            if not am:
                continue
            alg_key = f"Algorithm {am.group(1)}"
            above = [r for r in h_rules if r.y1 <= lr.y0 + 3.0 and (lr.y0 - r.y1) < 25.0]
            below = [r for r in h_rules if r.y0 >= lr.y1 + 20.0]
            if above and below:
                top_r = above[-1]
                bot_r = below[-1] if len(below) == 1 else below[1]
                clip = pymupdf.Rect(top_r.x0 - 3.0, top_r.y0 - 3.0, top_r.x1 + 3.0, bot_r.y1 + 3.0)
                pix = page.get_pixmap(clip=clip, matrix=pymupdf.Matrix(300 / 72, 300 / 72), alpha=False)
                alg_clips[alg_key] = (pix.tobytes("png"), min(6.2, clip.width / 72.0))

        for tr, _ in tag_rects:
            prev_prose = [(r, t) for r, t in lines if r.y1 <= tr.y0 - 4.0 and r.width > page.rect.width * 0.55 and len(t) > 35]
            next_prose = [(r, t) for r, t in lines if r.y0 >= tr.y1 + 4.0 and r.width > page.rect.width * 0.55 and len(t) > 35]
            if not prev_prose or not next_prose:
                continue
            y_top = prev_prose[-1][0].y1 + 2.0
            y_bot = next_prose[0][0].y0 - 2.0
            if y_bot - y_top < 14.0:
                continue
            clip = pymupdf.Rect(68.0, y_top, page.rect.width - 68.0, y_bot)
            pix = page.get_pixmap(clip=clip, matrix=pymupdf.Matrix(300 / 72, 300 / 72), alpha=False)
            eq_clips.append((prev_prose[-1][1][-28:], next_prose[0][1][:28], pix.tobytes("png"), min(6.2, clip.width / 72.0)))

    for alg_key, (png_bytes, width_in) in alg_clips.items():
        start_idx = next((i for i, p in enumerate(doc.paragraphs) if p.text.strip().startswith(alg_key)), None)
        if start_idx is None:
            continue
        end_idx = start_idx
        while end_idx + 1 < len(doc.paragraphs):
            nxt_t = doc.paragraphs[end_idx + 1].text.strip()
            if len(nxt_t) > 85 or nxt_t.startswith(("Whenever ", "where ", "Where ", "The amount")):
                break
            end_idx += 1
        anchor = doc.paragraphs[end_idx + 1] if end_idx + 1 < len(doc.paragraphs) else None
        for k in range(end_idx, start_idx - 1, -1):
            _remove_paragraph(doc.paragraphs[k])
        ap = anchor.insert_paragraph_before("") if anchor is not None else doc.add_paragraph("")
        ap.alignment = WD_ALIGN_PARAGRAPH.CENTER
        ap.paragraph_format.space_before = Pt(6)
        ap.paragraph_format.space_after = Pt(6)
        ap.add_run().add_picture(io.BytesIO(png_bytes), width=Inches(width_in))

    for prev_anc, next_anc, png_bytes, width_in in eq_clips:
        s_idx = next((i for i, p in enumerate(doc.paragraphs) if prev_anc in p.text), None)
        if s_idx is None:
            continue
        e_idx = next((j for j in range(s_idx + 1, min(len(doc.paragraphs), s_idx + 16)) if next_anc in doc.paragraphs[j].text), None)
        if e_idx is not None:
            for k in range(e_idx - 1, s_idx, -1):
                _remove_paragraph(doc.paragraphs[k])
            anchor = doc.paragraphs[s_idx + 1]
        else:
            anchor = doc.paragraphs[s_idx + 1] if s_idx + 1 < len(doc.paragraphs) else None
        ep = anchor.insert_paragraph_before("") if anchor is not None else doc.add_paragraph("")
        ep.alignment = WD_ALIGN_PARAGRAPH.CENTER
        ep.paragraph_format.space_before = Pt(4)
        ep.paragraph_format.space_after = Pt(4)
        ep.add_run().add_picture(io.BytesIO(png_bytes), width=Inches(width_in))


# ---------------------------------------------------------------------------
# 4. Monospace Source Code Listings (Appendix B.1, B.2, B.3)
# ---------------------------------------------------------------------------
def _normalize_code_text(s: str) -> str:
    return (
        s.replace("\u2212", "-").replace("\u2013", "-")
        .replace("\u2018", "'").replace("\u2019", "'")
        .replace("\u201c", '"').replace("\u201d", '"')
    )


def _extract_monospace_code_blocks(pdf_doc: pymupdf.Document) -> list[dict]:
    blocks_out: list[dict] = []
    current_rows: list[tuple[str, list[dict]]] = []
    current_heading = ""
    last_heading = ""

    for page in pdf_doc:
        raw_lines: list[tuple[float, list[dict]]] = []
        for b in page.get_text("dict").get("blocks", []):
            for ln in b.get("lines", []):
                y0 = ln["bbox"][1]
                if y0 < 50.0 or y0 > page.rect.height - 68.0:
                    continue
                spans = [s for s in ln.get("spans", []) if s.get("text", "").strip()]
                if spans:
                    raw_lines.append((y0, spans))
        raw_lines.sort(key=lambda item: item[0])

        merged_rows: list[list[dict]] = []
        for y0, spans in raw_lines:
            if not merged_rows or abs(y0 - merged_rows[-1][0]["bbox"][1]) > 3.2:
                merged_rows.append(list(spans))
            else:
                merged_rows[-1].extend(spans)

        for row in merged_rows:
            row.sort(key=lambda s: s["bbox"][0])
            mono_chars = sum(len(s["text"].strip()) for s in row if _is_mono_span(s))
            total_chars = sum(len(s["text"].strip()) for s in row)
            full_txt = " ".join(s["text"].strip() for s in row).strip()

            if total_chars > 0 and (mono_chars / total_chars) >= 0.50:
                if not current_rows:
                    current_heading = last_heading
                line_num = ""
                code_spans = []
                for s in row:
                    if s["bbox"][0] < 92.0 and s["text"].strip().isdigit() and not line_num:
                        line_num = s["text"].strip()
                    else:
                        code_spans.append(s)
                if line_num or code_spans:
                    current_rows.append((line_num, code_spans))
            else:
                if len(current_rows) >= 5:
                    blocks_out.append({"heading": current_heading, "rows": current_rows})
                current_rows = []
                if 4 <= len(full_txt) <= 105:
                    last_heading = full_txt

    if len(current_rows) >= 5:
        blocks_out.append({"heading": current_heading, "rows": current_rows})

    for blk in blocks_out:
        code_x0s = [spans[0]["bbox"][0] for _, spans in blk["rows"] if spans]
        base_x0 = min(code_x0s) if code_x0s else 95.0
        formatted: list[str] = []
        for line_num, spans in blk["rows"]:
            prefix = f"{line_num:>2}  " if line_num else ""
            if not spans:
                formatted.append(prefix.rstrip())
                continue
            indent = max(0, round((spans[0]["bbox"][0] - base_x0) / 3.5))
            parts = [" " * indent + _normalize_code_text(spans[0]["text"].strip())]
            prev_x1 = spans[0]["bbox"][2]
            for s in spans[1:]:
                gap = s["bbox"][0] - prev_x1
                sep = "  " if gap > 14.0 else " "
                parts.append(sep + _normalize_code_text(s["text"].strip()))
                prev_x1 = s["bbox"][2]
            formatted.append(prefix + "".join(parts))
        blk["lines"] = formatted

    return blocks_out


def _style_code_paragraph(p, text: str) -> None:
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(0)
    p.paragraph_format.line_spacing = 1.08
    p.paragraph_format.left_indent = Inches(0.15)
    p.paragraph_format.right_indent = Inches(0.15)

    pPr = p._element.get_or_add_pPr()
    shd = OxmlElement("w:shd")
    shd.set(qn("w:val"), "clear")
    shd.set(qn("w:color"), "auto")
    shd.set(qn("w:fill"), "F6F6F6")
    pPr.append(shd)

    run = p.add_run(text if text else " ")
    run.font.name = "Consolas"
    run.font.size = Pt(8.5)
    run.font.color.rgb = RGBColor(0x1E, 0x1E, 0x1E)


def _repair_code_listings(doc: DocxDocument, pdf_doc: pymupdf.Document) -> None:
    code_blocks = _extract_monospace_code_blocks(pdf_doc)
    if not code_blocks:
        return

    body = doc.element.body
    next_headings = {re.sub(r"^[A-Z0-9.]+\s+", "", blk["heading"]).strip()[:24] for blk in code_blocks if blk["heading"]}
    min_body_idx = len(doc.paragraphs) // 2

    for blk in code_blocks:
        heading = blk["heading"]
        if not heading:
            continue
        clean_h = re.sub(r"^[A-Z0-9.]+\s+", "", heading).strip()
        h_key = clean_h[:24]

        h_idx = None
        for i in range(min_body_idx, len(doc.paragraphs)):
            p = doc.paragraphs[i]
            if h_key and h_key in p.text and len(p.text.strip()) <= 110:
                h_idx = i
                if heading not in p.text:
                    for r in p.runs:
                        r.text = ""
                    if p.runs:
                        p.runs[0].text = heading
                    else:
                        p.add_run(heading)
                break

        if h_idx is None:
            continue

        h_el = doc.paragraphs[h_idx]._element
        cur = h_el.getnext()
        while cur is not None:
            nxt = cur.getnext()
            if cur.tag == f"{{{W_NS}}}tbl":
                body.remove(cur)
            elif cur.tag == f"{{{W_NS}}}p":
                txt = "".join(cur.itertext()).strip()
                if any(nh and nh in txt for nh in next_headings if nh != h_key) or txt.startswith(("Appendix ", "Chapter ", "References")):
                    break
                body.remove(cur)
            cur = nxt

        insert_before_el = h_el.getnext()
        for code_line in blk["lines"]:
            p_el = OxmlElement("w:p")
            if insert_before_el is not None:
                insert_before_el.addprevious(p_el)
            else:
                body.append(p_el)
            for p_cand in doc.paragraphs:
                if p_cand._element is p_el:
                    _style_code_paragraph(p_cand, code_line)
                    break


# ---------------------------------------------------------------------------
# 5. Ruled Table Reconstruction (with multi-row headers & wrapped cells)
# ---------------------------------------------------------------------------
def _set_table_grid_borders(tbl, color: str = "666666", sz: str = "4") -> None:
    tblPr = tbl._tbl.tblPr
    existing = tblPr.find(qn("w:tblBorders"))
    if existing is not None:
        tblPr.remove(existing)
    borders = OxmlElement("w:tblBorders")
    for side in ("top", "left", "bottom", "right", "insideH", "insideV"):
        el = OxmlElement(f"w:{side}")
        el.set(qn("w:val"), "single")
        el.set(qn("w:sz"), sz)
        el.set(qn("w:space"), "0")
        el.set(qn("w:color"), color)
        borders.append(el)
    tblPr.append(borders)


def _extract_pdf_ruled_tables(pdf_doc: pymupdf.Document) -> list[dict]:
    tables_out: list[dict] = []
    cap_re = re.compile(r"^Table\s+([A-Z0-9]+(?:[.\-]\d+)*)\s*[:.]?\s*(.*)", re.IGNORECASE)

    for page in pdf_doc:
        h_rules = [
            pymupdf.Rect(d["rect"]) for d in page.get_drawings()
            if pymupdf.Rect(d["rect"]).width > page.rect.width * 0.45 and pymupdf.Rect(d["rect"]).height <= 3.0
        ]
        h_rules.sort(key=lambda r: r.y0)
        if len(h_rules) < 3:
            continue

        lines_info: list[tuple[pymupdf.Rect, str, list[dict]]] = []
        for b in page.get_text("dict").get("blocks", []):
            for ln in b.get("lines", []):
                spans = [s for s in ln.get("spans", []) if s.get("text", "").strip()]
                txt = " ".join(s["text"].strip() for s in spans).strip()
                if txt:
                    lines_info.append((pymupdf.Rect(ln["bbox"]), txt, spans))

        i = 0
        while i + 2 < len(h_rules):
            top_r = h_rules[i]
            j = i + 2
            while j + 1 < len(h_rules) and (h_rules[j + 1].y0 - top_r.y0) < 420.0:
                has_prose = any(
                    lr.y0 > h_rules[j].y1 and lr.y1 < h_rules[j + 1].y0 and len(t) > 55 and not cap_re.match(t)
                    for lr, t, _ in lines_info
                )
                if has_prose:
                    break
                j += 1
            bot_r = h_rules[j]
            mid_rules = [h_rules[k] for k in range(i + 1, j)]
            i = j + 1

            caption = ""
            cap_id = ""
            for lr, t, _ in lines_info:
                cm = cap_re.match(t)
                if cm and ((0 <= top_r.y0 - lr.y1 <= 28.0) or (0 <= lr.y0 - bot_r.y1 <= 28.0)):
                    caption = t
                    cap_id = cm.group(1)
                    break
            if not caption:
                continue

            hdr_end_y = mid_rules[-1].y0 if mid_rules else (top_r.y1 + 22.0)
            hdr_spans, body_spans = [], []
            for lr, _, spans in lines_info:
                if lr.y0 >= top_r.y0 - 2.0 and lr.y1 <= bot_r.y1 + 2.0:
                    for s in spans:
                        (hdr_spans if s["bbox"][1] < hdr_end_y else body_spans).append(s)

            if not hdr_spans or not body_spans:
                continue

            max_hdr_y = max(s["bbox"][1] for s in hdr_spans)
            col_hdrs = sorted([s for s in hdr_spans if abs(s["bbox"][1] - max_hdr_y) < 4.5], key=lambda s: s["bbox"][0])
            if len(col_hdrs) < 2:
                continue

            col_bounds: list[tuple[float, float]] = []
            for idx_c, cs in enumerate(col_hdrs):
                lx = 0.0 if idx_c == 0 else (col_hdrs[idx_c - 1]["bbox"][2] + cs["bbox"][0]) / 2.0
                rx = page.rect.width if idx_c == len(col_hdrs) - 1 else (cs["bbox"][2] + col_hdrs[idx_c + 1]["bbox"][0]) / 2.0
                col_bounds.append((lx, rx))

            # Build all header rows (including group headers above the column names)
            hdr_ys = sorted({round(s["bbox"][1], 1) for s in hdr_spans})
            merged_hdr_ys: list[float] = []
            for y in hdr_ys:
                if not merged_hdr_ys or abs(y - merged_hdr_ys[-1]) > 4.5:
                    merged_hdr_ys.append(y)

            rows_grid: list[list[str]] = []
            for hy in merged_hdr_ys:
                h_cells = [""] * len(col_bounds)
                for s in sorted([sp for sp in hdr_spans if abs(sp["bbox"][1] - hy) <= 4.5], key=lambda sp: sp["bbox"][0]):
                    cx = (s["bbox"][0] + s["bbox"][2]) / 2.0
                    for c_i, (lx, rx) in enumerate(col_bounds):
                        if lx <= cx <= rx:
                            h_cells[c_i] = (h_cells[c_i] + " " + s["text"].strip()).strip()
                            break
                rows_grid.append(h_cells)

            hdr_count = len(rows_grid)
            body_ys = sorted({round(s["bbox"][1], 1) for s in body_spans})
            merged_ys: list[float] = []
            for y in body_ys:
                if not merged_ys or abs(y - merged_ys[-1]) > 4.5:
                    merged_ys.append(y)

            for by in merged_ys:
                line_cells = [""] * len(col_bounds)
                for s in sorted([sp for sp in body_spans if abs(sp["bbox"][1] - by) <= 4.5], key=lambda sp: sp["bbox"][0]):
                    cx = (s["bbox"][0] + s["bbox"][2]) / 2.0
                    for c_i, (lx, rx) in enumerate(col_bounds):
                        if lx <= cx <= rx:
                            line_cells[c_i] = (line_cells[c_i] + " " + s["text"].strip()).strip()
                            break
                is_continuation = (not line_cells[0] or line_cells[0].startswith("(")) and len(rows_grid) > hdr_count
                if is_continuation:
                    for c_i in range(len(col_bounds)):
                        if line_cells[c_i]:
                            sep = "\n" if c_i == 0 else " "
                            rows_grid[-1][c_i] = (rows_grid[-1][c_i] + sep + line_cells[c_i]).strip()
                else:
                    rows_grid.append(line_cells)

            tables_out.append({"cap_id": cap_id, "caption": caption, "hdr_count": hdr_count, "rows": rows_grid})

    return tables_out


def _repair_tables(doc: DocxDocument, pdf_doc: pymupdf.Document) -> None:
    pdf_tables = _extract_pdf_ruled_tables(pdf_doc)
    body = doc.element.body

    for ptbl in pdf_tables:
        rows_data = ptbl["rows"]
        if len(rows_data) < 2 or len(rows_data[0]) < 2:
            continue

        cap_tag = f"Table {ptbl['cap_id']}"
        cap_idx = next((i for i, p in enumerate(doc.paragraphs) if p.text.strip().startswith(cap_tag)), None)
        if cap_idx is None:
            continue

        p_el = doc.paragraphs[cap_idx]._element
        nxt = p_el.getnext()
        prv = p_el.getprevious()
        target_tbl_el = None
        if nxt is not None and nxt.tag == f"{{{W_NS}}}tbl":
            target_tbl_el = nxt
        elif prv is not None and prv.tag == f"{{{W_NS}}}tbl":
            target_tbl_el = prv

        new_tbl = doc.add_table(rows=len(rows_data), cols=len(rows_data[0]))
        _set_table_grid_borders(new_tbl)
        for r_i, row_vals in enumerate(rows_data):
            is_hdr = r_i < ptbl["hdr_count"]
            for c_i, val in enumerate(row_vals):
                cell = new_tbl.cell(r_i, c_i)
                if is_hdr:
                    tcPr = cell._tc.get_or_add_tcPr()
                    shd = OxmlElement("w:shd")
                    shd.set(qn("w:val"), "clear")
                    shd.set(qn("w:color"), "auto")
                    shd.set(qn("w:fill"), "EDEDED")
                    tcPr.append(shd)
                p = cell.paragraphs[0]
                p.paragraph_format.space_before = Pt(3)
                p.paragraph_format.space_after = Pt(3)
                run = p.add_run(val)
                run.font.name = "Times New Roman"
                run.font.size = Pt(9.5)
                if is_hdr:
                    run.bold = True

        if target_tbl_el is not None:
            target_tbl_el.addprevious(new_tbl._tbl)
            body.remove(target_tbl_el)
        else:
            cur = p_el.getnext()
            while cur is not None:
                after = cur.getnext()
                if cur.tag == f"{{{W_NS}}}p":
                    txt = "".join(cur.itertext()).strip()
                    if txt.startswith(("Fig.", "Figure", "Table ", "Chapter ", "Appendix ")) or len(txt) > 85:
                        break
                    body.remove(cur)
                else:
                    break
                cur = after
            p_el.addnext(new_tbl._tbl)


# ---------------------------------------------------------------------------
# 6. Section/Table Numbering, Page Breaks, Hyphens & Footers
# ---------------------------------------------------------------------------
def _restore_pdf_prefixes_and_layout(doc: DocxDocument, pdf_doc: pymupdf.Document) -> None:
    prefix_map: dict[str, str] = {}
    num_context_pairs: list[tuple[str, str, str]] = []
    new_page_prefixes: set[str] = set()

    sec_re = re.compile(r"^(\d+(?:\.\d+)+)\s+([A-Za-z].{3,65})$")
    tbl_cap_re = re.compile(r"^(Table\s+\d+(?:\.\d+)?\s*[:.])\s*(.{6,80})$", re.IGNORECASE)
    major_re = re.compile(
        r"^(Supervisor|Letter of Approval|Acknowledgement|Abstract|Table of Contents|"
        r"List of Figures|List of Tables|List of Abbreviations|Chapter\s+\d+|References|Appendix\s+[A-Z])\b",
        re.IGNORECASE,
    )

    for p_idx, page in enumerate(pdf_doc):
        full_page_txt = " ".join(page.get_text("text").split())
        for m in re.finditer(r"\b([A-Za-z]{4,})\s+(\d+\.\d+)\s+([A-Za-z]{4,})\b", full_page_txt):
            num_context_pairs.append((m.group(1), m.group(2), m.group(3)))

        for b in page.get_text("dict").get("blocks", []):
            for ln in b.get("lines", []):
                txt = "".join(s.get("text", "") for s in ln.get("spans", [])).strip()
                if p_idx > 0 and ln["bbox"][1] < 165.0 and major_re.match(txt):
                    new_page_prefixes.add(txt[:22])
                sm = sec_re.match(txt)
                if sm:
                    prefix_map[sm.group(2).strip()] = f"{sm.group(1)} {sm.group(2).strip()}"
                tm = tbl_cap_re.match(txt)
                if tm:
                    prefix_map[tm.group(2).strip()] = f"{tm.group(1)} {tm.group(2).strip()}"

    # Normalize margins to standard 1-inch document margins
    for sec in doc.sections:
        sec.top_margin = Inches(1.0)
        sec.bottom_margin = Inches(1.0)
        sec.left_margin = Inches(1.0)
        sec.right_margin = Inches(1.0)

    for p in doc.paragraphs:
        t = p.text.strip()
        if any(t.startswith(np_pref) for np_pref in new_page_prefixes):
            p.paragraph_format.page_break_before = True

        if t in prefix_map:
            pPr = p._element.find(qn("w:pPr"))
            if pPr is not None and pPr.find(qn("w:numPr")) is not None:
                pPr.remove(pPr.find(qn("w:numPr")))
            if p.runs:
                p.runs[0].text = prefix_map[t]
                for r in p.runs[1:]:
                    r.text = ""
            else:
                p.text = prefix_map[t]

        if "External Examiner Date:" in t:
            for r in p.runs:
                if "External Examiner Date:" in r.text:
                    r.text = r.text.replace("External Examiner Date:", "External Examiner\nDate:")

        for w1, num_tok, w2 in num_context_pairs:
            for gap in (f"{w1}  {w2}", f"{w1} {w2}"):
                if gap in p.text:
                    for r in p.runs:
                        if gap in r.text:
                            r.text = r.text.replace(gap, f"{w1} {num_tok} {w2}")


def _repair_line_break_hyphens(doc: DocxDocument, pdf_doc: pymupdf.Document) -> None:
    join_pairs: set[tuple[str, str]] = set()
    for page in pdf_doc:
        lines: list[str] = []
        for b in page.get_text("dict").get("blocks", []):
            for ln in b.get("lines", []):
                txt = "".join(s.get("text", "") for s in ln.get("spans", [])).strip()
                if txt:
                    lines.append(txt)
        for i in range(len(lines) - 1):
            m1 = re.search(r"([A-Za-z]{2,})-$", lines[i])
            m2 = re.match(r"^([a-z]{2,})\b", lines[i + 1])
            if m1 and m2 and m1.group(1).lower() not in COMPOUND_PREFIXES:
                join_pairs.add((f"{m1.group(1)}-{m2.group(1)}", f"{m1.group(1)}{m2.group(1)}"))

    for p in doc.paragraphs:
        if any(r.font.name == "Consolas" for r in p.runs):
            continue
        for r in p.runs:
            t = r.text
            for broken, joined in join_pairs:
                if broken in t:
                    t = t.replace(broken, joined)
            r.text = t


def _normalize_footers_xml(docx_bytes: bytes) -> bytes:
    in_buf = io.BytesIO(docx_bytes)
    out_buf = io.BytesIO()
    with zipfile.ZipFile(in_buf, "r") as zin, zipfile.ZipFile(out_buf, "w", zipfile.ZIP_DEFLATED) as zout:
        for item in zin.infolist():
            data = zin.read(item.filename)
            if item.filename.startswith("word/footer") and item.filename.endswith(".xml"):
                xml_txt = data.decode("utf-8", errors="ignore")
                instr = "PAGE \\* roman" if "roman" in xml_txt.lower() else "PAGE"
                data = (
                    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                    '<w:ftr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">'
                    '<w:p><w:pPr><w:jc w:val="center"/></w:pPr>'
                    f'<w:fldSimple w:instr=" {instr} ">'
                    '<w:r><w:rPr><w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman"/>'
                    '<w:sz w:val="20"/></w:rPr><w:t>1</w:t></w:r>'
                    "</w:fldSimple></w:p></w:ftr>"
                ).encode("utf-8")
            zout.writestr(item, data)
    return out_buf.getvalue()


def postprocess_adobe_docx(docx_bytes: bytes, pdf_bytes: bytes) -> bytes:
    """General-purpose post-processor for Adobe PDF-to-DOCX conversions across any document."""
    pdf_doc = pymupdf.open(stream=pdf_bytes, filetype="pdf")
    try:
        doc = DocxDocument(io.BytesIO(docx_bytes))
        _restore_pdf_prefixes_and_layout(doc, pdf_doc)
        repaired_raster_caps = _repair_embedded_raster_images(doc, pdf_doc)
        _repair_vector_figures(doc, pdf_doc, repaired_raster_caps)
        _repair_equations_and_algorithms(doc, pdf_doc)
        _repair_code_listings(doc, pdf_doc)
        _repair_tables(doc, pdf_doc)
        _repair_line_break_hyphens(doc, pdf_doc)
        buf = io.BytesIO()
        doc.save(buf)
        return _normalize_footers_xml(buf.getvalue())
    finally:
        pdf_doc.close()
