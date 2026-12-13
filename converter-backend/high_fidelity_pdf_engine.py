import io
import re

import pymupdf
from docx import Document as DocxDocument
from docx.enum.section import WD_SECTION
from docx.enum.table import WD_ALIGN_VERTICAL, WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_TAB_ALIGNMENT, WD_TAB_LEADER
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn
from docx.shared import Inches, Pt, RGBColor


def _rect_area(r: pymupdf.Rect) -> float:
    return max(0.0, r.width) * max(0.0, r.height)


def _overlap_ratio(inner: pymupdf.Rect, outer: pymupdf.Rect) -> float:
    inter = inner & outer
    a = _rect_area(inner)
    return (_rect_area(inter) / a) if a > 0 else 0.0


def _center_inside(inner: pymupdf.Rect, outer: pymupdf.Rect, pad: float = 2.0) -> bool:
    cx = (inner.x0 + inner.x1) / 2.0
    cy = (inner.y0 + inner.y1) / 2.0
    return (outer.x0 - pad <= cx <= outer.x1 + pad) and (outer.y0 - pad <= cy <= outer.y1 + pad)


def _rgb_from_int(color_int: int) -> RGBColor:
    return RGBColor((color_int >> 16) & 0xFF, (color_int >> 8) & 0xFF, color_int & 0xFF)


def _set_cell_borders(cell, top=None, bottom=None, left=None, right=None) -> None:
    tcPr = cell._tc.get_or_add_tcPr()
    tcBorders = tcPr.first_child_found_in("w:tcBorders")
    if tcBorders is None:
        tcBorders = OxmlElement("w:tcBorders")
        tcPr.append(tcBorders)
    for side, spec in (("top", top), ("bottom", bottom), ("left", left), ("right", right)):
        existing = tcBorders.find(qn(f"w:{side}"))
        if existing is not None:
            tcBorders.remove(existing)
        el = OxmlElement(f"w:{side}")
        if spec is None:
            el.set(qn("w:val"), "none")
        else:
            val, sz, color = spec
            el.set(qn("w:val"), val)
            el.set(qn("w:sz"), str(sz))
            el.set(qn("w:space"), "0")
            el.set(qn("w:color"), color)
        tcBorders.append(el)


def _set_table_borders_none(table) -> None:
    tblPr = table._tbl.tblPr
    existing = tblPr.first_child_found_in("w:tblBorders")
    if existing is not None:
        tblPr.remove(existing)
    tblBorders = OxmlElement("w:tblBorders")
    for side in ("top", "left", "bottom", "right", "insideH", "insideV"):
        el = OxmlElement(f"w:{side}")
        el.set(qn("w:val"), "none")
        tblBorders.append(el)
    tblPr.append(tblBorders)


def _set_cell_shading(cell, fill_hex: str) -> None:
    shading = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{fill_hex}"/>')
    cell._tc.get_or_add_tcPr().append(shading)


def _set_cell_margins(cell, top=24, bottom=24, left=50, right=50) -> None:
    tcPr = cell._tc.get_or_add_tcPr()
    tcMar = OxmlElement("w:tcMar")
    for side, val in (("top", top), ("bottom", bottom), ("left", left), ("right", right)):
        node = OxmlElement(f"w:{side}")
        node.set(qn("w:w"), str(val))
        node.set(qn("w:type"), "dxa")
        tcMar.append(node)
    tcPr.append(tcMar)


def _set_table_col_widths(table, col_widths_in: list[float]) -> None:
    table.autofit = True
    tblGrid = table._tbl.tblGrid
    for child in list(tblGrid):
        tblGrid.remove(child)
    for w in col_widths_in:
        gridCol = OxmlElement("w:gridCol")
        gridCol.set(qn("w:w"), str(int(round(w * 1440))))
        tblGrid.append(gridCol)
    for row in table.rows:
        for cell, w in zip(row.cells, col_widths_in):
            cell.width = Inches(w)


def _add_paragraph_top_border(p, sz: int = 6, color: str = "111111") -> None:
    pPr = p._p.get_or_add_pPr()
    pBdr = OxmlElement("w:pBdr")
    top = OxmlElement("w:top")
    top.set(qn("w:val"), "single")
    top.set(qn("w:sz"), str(sz))
    top.set(qn("w:space"), "2")
    top.set(qn("w:color"), color)
    pBdr.append(top)
    pPr.append(pBdr)


def _configure_dynamic_page_footer(sec, num_fmt: str | None, start_at: int | None = None) -> None:
    sec.footer.is_linked_to_previous = False
    fp = sec.footer.paragraphs[0]
    fp.text = ""
    fp.alignment = WD_ALIGN_PARAGRAPH.CENTER
    fp.paragraph_format.space_before = Pt(0)
    fp.paragraph_format.space_after = Pt(0)

    sectPr = sec._sectPr
    existing_pg = sectPr.find(qn("w:pgNumType"))
    if existing_pg is not None:
        sectPr.remove(existing_pg)

    if num_fmt is None:
        return

    pg_num = OxmlElement("w:pgNumType")
    pg_num.set(qn("w:fmt"), num_fmt)
    if start_at is not None:
        pg_num.set(qn("w:start"), str(start_at))
    sectPr.append(pg_num)

    fld = OxmlElement("w:fldSimple")
    fld.set(qn("w:instr"), "PAGE")
    run = OxmlElement("w:r")
    rPr = OxmlElement("w:rPr")
    rFonts = OxmlElement("w:rFonts")
    rFonts.set(qn("w:ascii"), "Times New Roman")
    rFonts.set(qn("w:hAnsi"), "Times New Roman")
    sz = OxmlElement("w:sz")
    sz.set(qn("w:val"), "20")
    rPr.append(rFonts)
    rPr.append(sz)
    run.append(rPr)
    fld.append(run)
    fp._p.append(fld)


def _map_font_name(pdf_font: str, is_mono: bool) -> str:
    low = (pdf_font or "").lower()
    if is_mono or any(k in low for k in ("courier", "mono", "cmtt", "consolas", "menlo")):
        return "Consolas"
    if any(k in low for k in ("arial", "helvetica", "calibri", "sans", "cmss")):
        return "Calibri"
    return "Times New Roman"


def _extract_line_runs(line_dict: dict) -> list[dict]:
    runs: list[dict] = []
    prev_x1: float | None = None
    prev_size: float = 10.0
    last_was_space = False

    for span in line_dict.get("spans", []):
        font_name = span.get("font", "")
        size = float(span.get("size", 10.0))
        flags = int(span.get("flags", 0))
        color = int(span.get("color", 0))
        low_font = font_name.lower()

        is_bold = bool(flags & 16) or ("bold" in low_font) or ("bx" in low_font)
        is_italic = bool(flags & 2) or ("italic" in low_font) or ("oblique" in low_font) or ("ti" in low_font)
        is_mono = bool(flags & 8) or any(k in low_font for k in ("mono", "courier", "cmtt", "consolas"))
        mapped_font = _map_font_name(font_name, is_mono)

        chars = span.get("chars")
        buf: list[str] = []

        if chars:
            for ch in chars:
                c = ch.get("c", "")
                cb = ch.get("bbox")
                if not c or not cb:
                    continue
                if c == " ":
                    if not last_was_space:
                        buf.append(" ")
                        last_was_space = True
                    prev_x1 = cb[2]
                    prev_size = size
                    continue
                if prev_x1 is not None and not last_was_space:
                    if (cb[0] - prev_x1) > 0.14 * max(size, prev_size):
                        buf.append(" ")
                buf.append(c)
                last_was_space = False
                prev_x1 = cb[2]
                prev_size = size
        else:
            txt = span.get("text", "")
            sb = span.get("bbox", (0, 0, 0, 0))
            if txt:
                if prev_x1 is not None and not last_was_space and not txt.startswith(" "):
                    if (sb[0] - prev_x1) > 0.14 * max(size, prev_size):
                        buf.append(" ")
                buf.append(txt)
                last_was_space = txt.endswith(" ")
                prev_x1 = sb[2]
                prev_size = size

        text_out = "".join(buf)
        if not text_out:
            continue

        if (
            runs
            and runs[-1]["font"] == mapped_font
            and abs(runs[-1]["size"] - size) < 0.3
            and runs[-1]["bold"] == is_bold
            and runs[-1]["italic"] == is_italic
            and runs[-1]["color"] == color
        ):
            runs[-1]["text"] += text_out
        else:
            runs.append({
                "text": text_out,
                "font": mapped_font,
                "size": size,
                "bold": is_bold,
                "italic": is_italic,
                "mono": is_mono,
                "color": color,
            })
    return runs


def _runs_plain_text(runs: list[dict]) -> str:
    return "".join(r["text"] for r in runs)


def _deduplicate_overlapping_lines(lines: list[dict]) -> list[dict]:
    kept: list[dict] = []
    for ln in lines:
        norm = re.sub(r"\s+", " ", ln["text"]).strip()
        if not norm:
            continue
        is_dup = False
        for prev in kept:
            if abs(ln["rect"].y0 - prev["rect"].y0) <= 3.5 and abs(ln["rect"].x0 - prev["rect"].x0) <= 6.0:
                prev_norm = re.sub(r"\s+", " ", prev["text"]).strip()
                if norm == prev_norm and _overlap_ratio(ln["rect"], prev["rect"]) >= 0.55:
                    if any(r["bold"] for r in ln["runs"]):
                        for r in prev["runs"]:
                            r["bold"] = True
                    is_dup = True
                    break
        if not is_dup:
            kept.append(ln)
    return kept


def _cluster_rects(rects: list[pymupdf.Rect], pad_x: float = 12.0, pad_y: float = 10.0) -> list[pymupdf.Rect]:
    clusters = [pymupdf.Rect(r) for r in rects]
    merged = True
    while merged:
        merged = False
        next_c: list[pymupdf.Rect] = []
        used = [False] * len(clusters)
        for i, a in enumerate(clusters):
            if used[i]:
                continue
            cur = pymupdf.Rect(a)
            exp = pymupdf.Rect(cur.x0 - pad_x, cur.y0 - pad_y, cur.x1 + pad_x, cur.y1 + pad_y)
            for j in range(i + 1, len(clusters)):
                if used[j]:
                    continue
                if exp.intersects(clusters[j]):
                    cur |= clusters[j]
                    exp = pymupdf.Rect(cur.x0 - pad_x, cur.y0 - pad_y, cur.x1 + pad_x, cur.y1 + pad_y)
                    used[j] = True
                    merged = True
            used[i] = True
            next_c.append(cur)
        clusters = next_c
    return clusters


def _collect_page_geometry(page: pymupdf.Page) -> dict:
    page_rect = page.rect
    page_area = max(1.0, _rect_area(page_rect))

    h_rules: list[pymupdf.Rect] = []
    v_rules: list[pymupdf.Rect] = []
    diagram_entries: list[tuple[pymupdf.Rect, int, int, bool, bool]] = []

    for d in page.get_drawings():
        r = pymupdf.Rect(d["rect"])
        if r.width < 0.8 and r.height < 0.8:
            continue
        if r.width > page_rect.width * 0.92 and r.height > page_rect.height * 0.92:
            continue

        items = d.get("items", [])
        has_fill = d.get("fill") is not None
        has_stroke = d.get("color") is not None

        if r.height <= 2.8 and r.width >= 26.0:
            h_rules.append(r)
            continue
        if r.width <= 2.8 and r.height >= 12.0:
            v_rules.append(r)
            continue

        seg_count = max(1, len(items))
        complex_count = 0
        for item in items:
            op = item[0]
            if op in ("c", "qu"):
                complex_count += 1
            elif op == "l":
                p1, p2 = item[1], item[2]
                if abs(p2.x - p1.x) > 2.0 and abs(p2.y - p1.y) > 2.0:
                    complex_count += 1

        diagram_entries.append((r, seg_count, complex_count, has_fill, has_stroke))

    code_boxes: list[pymupdf.Rect] = []
    remaining_diagram_entries = []
    for r, seg_c, comp_c, has_fill, has_stroke in diagram_entries:
        if (
            r.width >= page_rect.width * 0.58
            and r.height >= 85.0
            and comp_c == 0
            and seg_c <= 8
            and (has_fill or has_stroke)
        ):
            inner_h = [hr for hr in h_rules if hr.y0 > r.y0 + 8 and hr.y1 < r.y1 - 8 and _overlap_ratio(hr, r) > 0.5]
            if len(inner_h) == 0:
                code_boxes.append(r)
                continue
        remaining_diagram_entries.append((r, seg_c, comp_c, has_fill, has_stroke))

    figure_clips: list[pymupdf.Rect] = []
    if remaining_diagram_entries:
        cand_rects = [e[0] for e in remaining_diagram_entries]
        for cl in _cluster_rects(cand_rects, pad_x=18.0, pad_y=12.0):
            if cl.width < 45.0 or cl.height < 35.0:
                continue
            if _rect_area(cl) / page_area > 0.88:
                continue
            segs_in = sum(sc for r, sc, _, _, _ in remaining_diagram_entries if _overlap_ratio(r, cl) >= 0.5)
            comp_in = sum(cc for r, _, cc, _, _ in remaining_diagram_entries if _overlap_ratio(r, cl) >= 0.5)
            if comp_in >= 2 or segs_in >= 8:
                figure_clips.append(cl)

    raster_rects: list[pymupdf.Rect] = []
    for img_info in page.get_images(full=True):
        xref = img_info[0]
        try:
            for r in page.get_image_rects(xref):
                if r.width > 12 and r.height > 12 and (_rect_area(r) / page_area) < 0.75:
                    raster_rects.append(r)
        except Exception:
            pass

    return {
        "h_rules": h_rules,
        "v_rules": v_rules,
        "code_boxes": code_boxes,
        "figure_clips": figure_clips,
        "raster_rects": raster_rects,
    }


def _expand_figure_clips_with_labels(
    page: pymupdf.Page,
    figure_clips: list[pymupdf.Rect],
    lines: list[dict],
    left_margin_pt: float,
) -> list[pymupdf.Rect]:
    """Expand diagram clip boxes to full text width so legends and axis labels are never clipped."""
    if not figure_clips:
        return []

    expanded: list[pymupdf.Rect] = []
    caption_re = re.compile(r"^(Fig\.|Figure|Table|Algorithm)\s*\d", re.IGNORECASE)
    right_limit = page.rect.width - left_margin_pt + 6.0
    left_limit = max(6.0, left_margin_pt - 6.0)

    for cl in figure_clips:
        box = pymupdf.Rect(
            min(left_limit, cl.x0 - 8),
            max(page.rect.y0 + 4, cl.y0 - 10),
            max(right_limit, cl.x1 + 8),
            min(page.rect.y1 - 4, cl.y1 + 10),
        )
        changed = True
        while changed:
            changed = False
            for ln in lines:
                if ln.get("is_footer"):
                    continue
                txt = ln["text"].strip()
                if not txt or caption_re.match(txt):
                    continue
                lr = ln["rect"]
                if lr.width > page.rect.width * 0.62 and (lr.y1 < cl.y0 - 2 or lr.y0 > cl.y1 + 2):
                    continue
                probe = pymupdf.Rect(box.x0 - 12, box.y0 - 10, box.x1 + 12, box.y1 + 12)
                if probe.intersects(lr):
                    new_box = box | pymupdf.Rect(box.x0, lr.y0 - 3, box.x1, lr.y1 + 3)
                    if new_box != box and (new_box.height - cl.height) < 70:
                        box = new_box
                        changed = True
        expanded.append(box)

    return _cluster_rects(expanded, pad_x=4.0, pad_y=4.0)


def _detect_tables_and_signatures(
    page_rect: pymupdf.Rect,
    h_rules: list[pymupdf.Rect],
    v_rules: list[pymupdf.Rect],
    lines: list[dict],
) -> tuple[list[dict], list[dict]]:
    tables: list[dict] = []
    sig_rules: list[pymupdf.Rect] = []

    wide_h = sorted([r for r in h_rules if r.width >= page_rect.width * 0.42], key=lambda r: r.y0)
    short_h = sorted([r for r in h_rules if 30.0 <= r.width < page_rect.width * 0.42], key=lambda r: (r.y0, r.x0))

    table_bands: list[list[pymupdf.Rect]] = []
    for hr in wide_h:
        if not table_bands:
            table_bands.append([hr])
        else:
            prev_band = table_bands[-1]
            gap_y = hr.y0 - prev_band[-1].y1
            between_headings = [
                ln for ln in lines
                if prev_band[-1].y1 + 2 < ln["rect"].y0 < hr.y0 - 2
                and (
                    re.match(r"^(Chapter\s+\d|\d+\.\d+\s+[A-Z]|Table\s+\d|Appendix\s+[A-Z]|Algorithm\s+\d)", ln["text"].strip())
                    or ln["rect"].width > page_rect.width * 0.65
                )
            ]
            if gap_y < 290.0 and not between_headings:
                prev_band.append(hr)
            else:
                table_bands.append([hr])

    for band in table_bands:
        if len(band) < 2:
            continue
        top_y = min(r.y0 for r in band)
        bot_y = max(r.y1 for r in band)
        left_x = min(r.x0 for r in band)
        right_x = max(r.x1 for r in band)

        band_v = [vr for vr in v_rules if vr.y0 >= top_y - 6 and vr.y1 <= bot_y + 6]
        is_grid = len(band_v) >= 2
        tables.append({
            "rect": pymupdf.Rect(left_x, top_y, right_x, bot_y),
            "h_rules": band,
            "v_rules": band_v,
            "is_grid": is_grid,
        })

    for sr in short_h:
        if any(_overlap_ratio(sr, t["rect"]) > 0.5 for t in tables):
            continue
        sig_rules.append(sr)

    return tables, sig_rules


def _build_grid_table(doc: DocxDocument, tbl_spec: dict, page_lines: list[dict], content_w_in: float) -> bool:
    ys_raw = sorted(r.y0 for r in tbl_spec["h_rules"])
    xs_raw = sorted(r.x0 for r in tbl_spec["v_rules"])

    ys: list[float] = []
    for y in ys_raw:
        if not ys or abs(y - ys[-1]) > 4.0:
            ys.append(y)
    xs: list[float] = []
    for x in xs_raw:
        if not xs or abs(x - xs[-1]) > 4.0:
            xs.append(x)

    if len(ys) < 2 or len(xs) < 2:
        return False

    n_rows = len(ys) - 1
    n_cols = len(xs) - 1
    total_w_pt = max(1.0, xs[-1] - xs[0])
    col_widths_in = [max(0.35, ((xs[c + 1] - xs[c]) / total_w_pt) * content_w_in) for c in range(n_cols)]

    word_tbl = doc.add_table(rows=n_rows, cols=n_cols)
    word_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    _set_table_col_widths(word_tbl, col_widths_in)

    border_spec = ("single", 4, "333333")
    for r_idx in range(n_rows):
        for c_idx in range(n_cols):
            cell = word_tbl.cell(r_idx, c_idx)
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            _set_cell_borders(cell, top=border_spec, bottom=border_spec, left=border_spec, right=border_spec)
            _set_cell_margins(cell, top=28, bottom=28, left=50, right=50)

            cell_rect = pymupdf.Rect(xs[c_idx], ys[r_idx], xs[c_idx + 1], ys[r_idx + 1])
            cell_lines = [
                ln for ln in page_lines
                if not ln["consumed"] and _center_inside(ln["rect"], cell_rect, pad=2.5)
            ]
            cell_lines.sort(key=lambda l: (l["rect"].y0, l["rect"].x0))
            p = cell.paragraphs[0]
            p.paragraph_format.space_before = Pt(0)
            p.paragraph_format.space_after = Pt(0)
            p.paragraph_format.line_spacing = 1.06
            seen_cell_texts: set[str] = set()
            emitted = 0
            for ln in cell_lines:
                ln["consumed"] = True
                norm_c = re.sub(r"\s+", " ", ln["text"]).strip()
                if not norm_c or norm_c in seen_cell_texts:
                    continue
                seen_cell_texts.add(norm_c)
                if emitted > 0:
                    p = cell.add_paragraph()
                    p.paragraph_format.space_before = Pt(0)
                    p.paragraph_format.space_after = Pt(0)
                emitted += 1
                for r in ln["runs"]:
                    run = p.add_run(r["text"])
                    run.font.name = r["font"]
                    run.font.size = Pt(max(8.5, min(11.0, r["size"] * 0.95)))
                    run.bold = r["bold"] or (r_idx == 0)
                    run.italic = r["italic"]
    return True


def _build_booktabs_table(doc: DocxDocument, tbl_spec: dict, page_lines: list[dict], content_w_in: float) -> bool:
    trect = tbl_spec["rect"]
    band = tbl_spec["h_rules"]

    t_lines = [
        ln for ln in page_lines
        if not ln["consumed"]
        and ln["rect"].y0 >= trect.y0 - 2.0
        and ln["rect"].y1 <= trect.y1 + 3.0
        and not re.match(r"^Table\s+\d", ln["text"].strip(), re.IGNORECASE)
    ]
    if not t_lines:
        return False
    t_lines.sort(key=lambda l: (l["rect"].y0, l["rect"].x0))

    # Do not treat Algorithm blocks as booktabs tables
    if any(re.match(r"^Algorithm\s+\d", ln["text"].strip()) for ln in t_lines):
        return False

    mid_rules = [hr for hr in band if trect.y0 + 6 < hr.y0 < trect.y1 - 6]
    mid_y = mid_rules[-1].y0 if mid_rules else None

    probe_lines = [ln for ln in t_lines if mid_y is None or ln["rect"].y0 > mid_y]
    if not probe_lines:
        probe_lines = t_lines

    span_intervals: list[tuple[float, float]] = []
    for ln in probe_lines:
        spans = ln.get("raw_spans", [])
        if spans:
            seg_x0 = spans[0]["bbox"][0]
            seg_x1 = spans[0]["bbox"][2]
            for sp in spans[1:]:
                if sp["bbox"][0] - seg_x1 > 10.0:
                    span_intervals.append((seg_x0, seg_x1))
                    seg_x0, seg_x1 = sp["bbox"][0], sp["bbox"][2]
                else:
                    seg_x1 = max(seg_x1, sp["bbox"][2])
            span_intervals.append((seg_x0, seg_x1))
        else:
            span_intervals.append((ln["rect"].x0, ln["rect"].x1))

    span_intervals.sort()
    cols: list[tuple[float, float]] = []
    for x0, x1 in span_intervals:
        if not cols or x0 > cols[-1][1] + 6.0:
            cols.append((x0, x1))
        else:
            cols[-1] = (min(cols[-1][0], x0), max(cols[-1][1], x1))

    if len(cols) < 2:
        return False

    rows_lines: list[list[dict]] = []
    for ln in t_lines:
        if not rows_lines:
            rows_lines.append([ln])
            continue
        prev_row = rows_lines[-1]
        prev_bottom = max(x["rect"].y1 for x in prev_row)
        crossed_mid = any((prev_bottom <= mr.y0 <= ln["rect"].y0) for mr in mid_rules)
        starts_col0 = ln["rect"].x0 <= cols[0][1] + 6.0
        gap_y = ln["rect"].y0 - prev_bottom

        if crossed_mid or gap_y > 5.5 or (starts_col0 and gap_y > 1.8):
            rows_lines.append([ln])
        else:
            prev_row.append(ln)

    rows_lines = [r for r in rows_lines if any(ln["text"].strip() for ln in r)]
    if not rows_lines:
        return False

    n_rows = len(rows_lines)
    n_cols = len(cols)
    span_w_pt = max(1.0, cols[-1][1] - cols[0][0])
    col_widths_in = []
    for c_idx in range(n_cols):
        left_b = cols[c_idx][0] if c_idx == 0 else (cols[c_idx - 1][1] + cols[c_idx][0]) / 2.0
        right_b = cols[c_idx][1] if c_idx == n_cols - 1 else (cols[c_idx][1] + cols[c_idx + 1][0]) / 2.0
        col_widths_in.append(max(0.42, ((right_b - left_b) / span_w_pt) * content_w_in))
    scale_w = content_w_in / sum(col_widths_in)
    col_widths_in = [w * scale_w for w in col_widths_in]

    word_tbl = doc.add_table(rows=n_rows, cols=n_cols)
    word_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    _set_table_borders_none(word_tbl)
    _set_table_col_widths(word_tbl, col_widths_in)

    heavy_rule = ("single", 8, "111111")
    mid_rule = ("single", 4, "222222")

    header_row_idx = 0
    if mid_y is not None:
        for idx, r_lns in enumerate(rows_lines):
            if max(x["rect"].y1 for x in r_lns) <= mid_y + 2:
                header_row_idx = idx

    for r_idx, r_lns in enumerate(rows_lines):
        top_b = heavy_rule if r_idx == 0 else None
        bot_b = heavy_rule if r_idx == n_rows - 1 else (mid_rule if r_idx == header_row_idx else None)

        col_buckets: list[list[tuple[float, list[dict]]]] = [[] for _ in range(n_cols)]
        for ln in r_lns:
            ln["consumed"] = True
            spans = ln.get("raw_spans", [])
            if not spans:
                cx = (ln["rect"].x0 + ln["rect"].x1) / 2.0
                best_c = min(range(n_cols), key=lambda i: abs(cx - (cols[i][0] + cols[i][1]) / 2.0))
                col_buckets[best_c].append((ln["rect"].y0, ln["runs"]))
                continue

            cur_col = None
            cur_spans: list[dict] = []
            for sp in spans:
                sx = (sp["bbox"][0] + sp["bbox"][2]) / 2.0
                best_c = min(
                    range(n_cols),
                    key=lambda i: 0.0 if cols[i][0] - 8 <= sx <= cols[i][1] + 8 else min(abs(sx - cols[i][0]), abs(sx - cols[i][1])),
                )
                if cur_col is None or best_c == cur_col:
                    cur_col = best_c
                    cur_spans.append(sp)
                else:
                    col_buckets[cur_col].append((ln["rect"].y0, _extract_line_runs({"spans": cur_spans})))
                    cur_col = best_c
                    cur_spans = [sp]
            if cur_col is not None and cur_spans:
                col_buckets[cur_col].append((ln["rect"].y0, _extract_line_runs({"spans": cur_spans})))

        for c_idx in range(n_cols):
            cell = word_tbl.cell(r_idx, c_idx)
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            _set_cell_borders(cell, top=top_b, bottom=bot_b, left=None, right=None)
            _set_cell_margins(cell, top=24, bottom=24, left=42, right=42)

            p = cell.paragraphs[0]
            p.paragraph_format.space_before = Pt(0)
            p.paragraph_format.space_after = Pt(0)
            p.paragraph_format.line_spacing = 1.05

            items = sorted(col_buckets[c_idx], key=lambda t: t[0])
            seen_texts: set[str] = set()
            emitted = 0
            for _, runs in items:
                norm_txt = re.sub(r"\s+", " ", _runs_plain_text(runs)).strip()
                if not norm_txt or norm_txt in seen_texts:
                    continue
                seen_texts.add(norm_txt)
                if emitted > 0:
                    p = cell.add_paragraph()
                    p.paragraph_format.space_before = Pt(0)
                    p.paragraph_format.space_after = Pt(0)
                    p.paragraph_format.line_spacing = 1.05
                emitted += 1
                if c_idx > 0 and re.match(r"^[\d.,+\-\u00d7x%<>\u2014\u2013]+(\s*[\d.,+\-\u00d7x%<>\u2014\u2013]+)?$", norm_txt):
                    p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
                for r in runs:
                    run = p.add_run(r["text"])
                    run.font.name = r["font"]
                    run.font.size = Pt(max(8.0, min(10.5, r["size"] * 0.95)))
                    run.bold = r["bold"] or (r_idx <= header_row_idx)
                    run.italic = r["italic"]
    return True


def _merge_same_baseline_lines(lines: list[dict]) -> list[dict]:
    free = [ln for ln in lines if not ln["consumed"]]
    free.sort(key=lambda l: (round(l["rect"].y0, 1), l["rect"].x0))
    merged: list[dict] = []

    for ln in free:
        if not merged:
            merged.append(ln)
            continue
        prev = merged[-1]
        same_y = abs(ln["rect"].y0 - prev["rect"].y0) <= 1.6 and abs(ln["rect"].y1 - prev["rect"].y1) <= 1.8
        non_overlapping_x = ln["rect"].x0 >= prev["rect"].x1 - 2.0
        if same_y and non_overlapping_x:
            combined_spans = sorted(
                prev.get("raw_spans", []) + ln.get("raw_spans", []),
                key=lambda s: s["bbox"][0],
            )
            combined_runs = _extract_line_runs({"spans": combined_spans})
            prev["rect"] = prev["rect"] | ln["rect"]
            prev["raw_spans"] = combined_spans
            prev["runs"] = combined_runs
            prev["text"] = _runs_plain_text(combined_runs)
        else:
            merged.append(ln)
    return merged


def _is_toc_leader_line(
    text: str,
    line_rect: pymupdf.Rect,
    page_width: float,
    spans: list[dict] | None = None,
) -> tuple[bool, str, str]:
    s = text.strip()
    m = re.match(r"^(.+?)\s*(?:\.{3,}|(?:\.\s*){3,})\s*([ivxlcdmIVXLCDM]{1,8}|\d{1,4})\s*$", s)
    if m and len(m.group(1).strip()) >= 2:
        return True, m.group(1).strip(), m.group(2).strip()

    if spans and len(spans) >= 2 and line_rect.x1 >= page_width * 0.74:
        for si in range(len(spans) - 1, 0, -1):
            gap = spans[si]["bbox"][0] - spans[si - 1]["bbox"][2]
            if gap >= 26.0:
                left_txt = _runs_plain_text(_extract_line_runs({"spans": spans[:si]})).strip()
                left_txt = re.sub(r"[\s.\u00b7\u2026]+$", "", left_txt).strip()
                right_txt = _runs_plain_text(_extract_line_runs({"spans": spans[si:]})).strip()
                if len(left_txt) >= 2 and re.match(r"^(?:[ivxlcdmIVXLCDM]{1,8}|\d{1,4})$", right_txt):
                    return True, left_txt, right_txt
                break
    return False, "", ""


def _append_runs_with_hyphen_join(
    p,
    runs: list[dict],
    font_scale: float = 0.96,
    strip_leading_bullet: bool = False,
) -> bool:
    clean_runs = [dict(r) for r in runs]
    if strip_leading_bullet and clean_runs:
        clean_runs[0]["text"] = re.sub(r"^[\u2022\u25cf\u25aa]\s*", "", clean_runs[0]["text"])

    full_txt = "".join(r["text"] for r in clean_runs)
    ends_with_hyphen = bool(re.search(r"[a-zA-Z]{2,}-$", full_txt.rstrip()))

    if ends_with_hyphen:
        for idx in range(len(clean_runs) - 1, -1, -1):
            if clean_runs[idx]["text"].rstrip():
                clean_runs[idx]["text"] = re.sub(r"-$", "", clean_runs[idx]["text"].rstrip())
                break

    for r in clean_runs:
        if not r["text"]:
            continue
        run = p.add_run(r["text"])
        run.font.name = r["font"]
        run.font.size = Pt(max(8.5, min(20.0, r["size"] * font_scale)))
        run.bold = r["bold"]
        run.italic = r["italic"]
        if r["color"] != 0:
            run.font.color.rgb = _rgb_from_int(r["color"])

    return ends_with_hyphen


def _classify_heading_level(txt: str, max_size: float) -> int:
    if re.match(r"^(Chapter\s+\d+|Appendix\s+[A-Z]|References|Supervisor[\u2019']s\s+Recommendation|Letter\s+of\s+Approval|Acknowledgement|Abstract|Table\s+of\s+Contents|List\s+of\s+(?:Figures|Tables|Abbreviations))$", txt, re.IGNORECASE):
        return 1
    if re.match(r"^(\d+\.\d+\s+[A-Z]|B\.\d+\s+[A-Z]|Scope|Limitation|Limitations|Future\s+Work|Conclusion)$", txt):
        return 2
    if re.match(r"^\d+\.\d+\.\d+\s+[A-Z]", txt):
        return 3
    if max_size >= 15.5 and len(txt) <= 80 and not txt.endswith("."):
        return 1
    return 0


def convert_pdf_to_docx_high_fidelity(
    pdf_bytes: bytes,
    page_indices_0based: list[int],
    flow_mode: bool = True,
) -> tuple[bytes, int]:
    src = pymupdf.open(stream=pdf_bytes, filetype="pdf")
    doc = DocxDocument()

    normal_style = doc.styles["Normal"]
    normal_style.font.name = "Times New Roman"
    normal_style.font.size = Pt(11)
    normal_style.paragraph_format.space_before = Pt(0)
    normal_style.paragraph_format.space_after = Pt(4)
    normal_style.paragraph_format.line_spacing = 1.12

    for h_lvl, h_pt in ((1, 15), (2, 12.5), (3, 11.5)):
        st = doc.styles[f"Heading {h_lvl}"]
        st.font.name = "Times New Roman"
        st.font.size = Pt(h_pt)
        st.font.bold = True
        st.font.color.rgb = RGBColor(15, 23, 42)
        st.paragraph_format.keep_with_next = True

    diagrams_rendered = 0
    in_main_body = False
    roman_started = False

    try:
        for out_idx, p_idx in enumerate(page_indices_0based):
            if not (0 <= p_idx < len(src)):
                continue
            page = src[p_idx]
            pw, ph = page.rect.width, page.rect.height

            margin_lr_in = max(0.75, min(1.0, (pw * 0.12) / 72.0))
            margin_tb_in = max(0.65, min(0.9, (ph * 0.09) / 72.0))
            content_w_in = (pw / 72.0) - 2.0 * margin_lr_in
            left_margin_pt = margin_lr_in * 72.0

            geom = _collect_page_geometry(page)
            raw = page.get_text("rawdict", flags=pymupdf.TEXT_PRESERVE_WHITESPACE)

            lines: list[dict] = []
            for blk in raw.get("blocks", []):
                if blk.get("type") != 0:
                    continue
                for ln in blk.get("lines", []):
                    runs = _extract_line_runs(ln)
                    txt = _runs_plain_text(runs)
                    if not txt.strip():
                        continue
                    lrect = pymupdf.Rect(ln["bbox"])
                    is_footer = (
                        lrect.y0 > ph * 0.87
                        and abs((lrect.x0 + lrect.x1) / 2.0 - pw / 2.0) < 75.0
                        and bool(re.match(r"^(?:\d{1,4}|[ivxlcdmIVXLCDM]{1,8})$", txt.strip()))
                    )
                    lines.append({
                        "rect": lrect,
                        "runs": runs,
                        "text": txt,
                        "raw_spans": ln.get("spans", []),
                        "consumed": False,
                        "is_footer": is_footer,
                    })

            lines.sort(key=lambda l: (int(round(l["rect"].y0 / 3.0)), l["rect"].x0))
            lines = _deduplicate_overlapping_lines(lines)

            footer_text = ""
            for ln in lines:
                if ln["is_footer"]:
                    footer_text = ln["text"].strip()
                    ln["consumed"] = True

            page_starts_chapter = any(
                re.match(r"^(Chapter\s+\d+|Appendix\s+[A-Z]|References)$", ln["text"].strip(), re.IGNORECASE)
                for ln in lines[:6]
            )
            is_roman_footer = bool(footer_text and re.match(r"^[ivxlcdmIVXLCDM]+$", footer_text))
            is_arabic_footer = bool(footer_text and re.match(r"^\d+$", footer_text))

            if out_idx == 0:
                sec = doc.sections[0]
                sec.page_width = Inches(pw / 72.0)
                sec.page_height = Inches(ph / 72.0)
                sec.left_margin = Inches(margin_lr_in)
                sec.right_margin = Inches(margin_lr_in)
                sec.top_margin = Inches(margin_tb_in)
                sec.bottom_margin = Inches(margin_tb_in)
                sec.footer_distance = Inches(0.35)
                if is_roman_footer:
                    roman_started = True
                    _configure_dynamic_page_footer(sec, "lowerRoman", start_at=1)
                elif is_arabic_footer:
                    in_main_body = True
                    _configure_dynamic_page_footer(sec, "decimal", start_at=1)
                else:
                    _configure_dynamic_page_footer(sec, None)
            elif not flow_mode:
                sec = doc.add_section(WD_SECTION.NEW_PAGE)
                _configure_dynamic_page_footer(
                    sec,
                    "lowerRoman" if is_roman_footer else ("decimal" if is_arabic_footer else None),
                )
            else:
                if not in_main_body and not page_starts_chapter:
                    sec = doc.add_section(WD_SECTION.NEW_PAGE)
                    if is_roman_footer and not roman_started:
                        roman_started = True
                        _configure_dynamic_page_footer(sec, "lowerRoman", start_at=1)
                elif page_starts_chapter:
                    sec = doc.add_section(WD_SECTION.NEW_PAGE)
                    if not in_main_body:
                        in_main_body = True
                        _configure_dynamic_page_footer(sec, "decimal", start_at=1)

            math_clips: list[pymupdf.Rect] = []
            math_glyph_re = re.compile(r"[\u23a7\u23a8\u23a9\u23aa\u2211\u220f\u222b]|\u2208\s*Succ")
            math_lines = [ln for ln in lines if not ln["consumed"] and math_glyph_re.search(ln["text"])]
            if math_lines:
                m_rects = [ln["rect"] for ln in math_lines]
                for mcl in _cluster_rects(m_rects, pad_x=60.0, pad_y=18.0):
                    full_m = pymupdf.Rect(left_margin_pt, max(20.0, mcl.y0 - 4.0), pw - left_margin_pt, min(ph - 20.0, mcl.y1 + 4.0))
                    math_clips.append(full_m)

            figure_clips = _expand_figure_clips_with_labels(page, geom["figure_clips"], lines, left_margin_pt)
            diagrams_rendered += len(figure_clips)

            tables, sig_rules = _detect_tables_and_signatures(page.rect, geom["h_rules"], geom["v_rules"], lines)

            flow_items: list[tuple[float, str, object]] = []

            for mc in math_clips:
                flow_items.append((mc.y0, "math", mc))
                for ln in lines:
                    if not ln["consumed"] and _center_inside(ln["rect"], mc, pad=3.0):
                        ln["consumed"] = True

            for fc in figure_clips:
                flow_items.append((fc.y0, "figure", fc))
                for ln in lines:
                    if not ln["consumed"] and _overlap_ratio(ln["rect"], fc) >= 0.45:
                        ln["consumed"] = True

            for rr in geom["raster_rects"]:
                if any(_overlap_ratio(rr, fc) >= 0.5 for fc in figure_clips):
                    continue
                flow_items.append((rr.y0, "raster", rr))
                for ln in lines:
                    if not ln["consumed"] and _overlap_ratio(ln["rect"], rr) >= 0.45:
                        ln["consumed"] = True

            for cb in geom["code_boxes"]:
                flow_items.append((cb.y0, "codebox", cb))

            for tbl in tables:
                flow_items.append((tbl["rect"].y0, "table", tbl))

            sig_rows: list[list[pymupdf.Rect]] = []
            for sr in sig_rules:
                if not sig_rows or abs(sr.y0 - sig_rows[-1][0].y0) > 6.0:
                    sig_rows.append([sr])
                else:
                    sig_rows[-1].append(sr)
            for srow in sig_rows:
                flow_items.append((srow[0].y0, "sigrow", sorted(srow, key=lambda r: r.x0)))

            for ln in lines:
                if ln["consumed"]:
                    continue
                if any(_overlap_ratio(ln["rect"], cb) >= 0.45 for cb in geom["code_boxes"]):
                    ln["consumed"] = True

            flow_items.sort(key=lambda item: item[0])

            built_blocks: list[tuple[float, str, object]] = []
            for y0, kind, payload in flow_items:
                if kind == "table":
                    built_blocks.append((y0, "table_spec", payload))
                else:
                    built_blocks.append((y0, kind, payload))

            sig_claims: dict[int, list[list[dict]]] = {}
            for idx_b, (y0, kind, payload) in enumerate(built_blocks):
                if kind != "sigrow":
                    continue
                srow: list[pymupdf.Rect] = payload
                max_y_scan = srow[0].y1 + 78.0
                for other_sr in sig_rows:
                    if other_sr[0].y0 > srow[0].y1 + 4:
                        max_y_scan = min(max_y_scan, other_sr[0].y0 - 2)

                cols_n = len(srow)
                col_buckets: list[list[dict]] = [[] for _ in range(cols_n)]
                cand_sig = [
                    ln for ln in lines
                    if not ln["consumed"] and srow[0].y1 - 3 <= ln["rect"].y0 <= max_y_scan
                ]
                for ln in cand_sig:
                    lx = ln["rect"].x0
                    best_ci = min(range(cols_n), key=lambda ci: abs(lx - srow[ci].x0))
                    ln["consumed"] = True
                    col_buckets[best_ci].append(ln)
                sig_claims[idx_b] = col_buckets

            valid_table_indices: set[int] = set()
            for idx_b, (y0, kind, payload) in enumerate(built_blocks):
                if kind == "table_spec":
                    valid_table_indices.add(idx_b)

            merged_lines = _merge_same_baseline_lines(lines)
            para_lines = [
                ln for ln in merged_lines
                if not any(
                    _center_inside(ln["rect"], built_blocks[idx_b][2]["rect"], pad=2.0)
                    for idx_b in valid_table_indices
                )
            ]

            for ln in para_lines:
                built_blocks.append((ln["rect"].y0, "line", ln))

            built_blocks.sort(key=lambda item: item[0])

            prev_y1 = margin_tb_in * 72.0
            active_p = None
            active_prev_line: dict | None = None
            active_ended_hyphen = False

            def _flush_active_para() -> None:
                nonlocal active_p, active_prev_line, active_ended_hyphen
                active_p = None
                active_prev_line = None
                active_ended_hyphen = False

            for idx_b, (y0, kind, payload) in enumerate(built_blocks):
                if kind in ("figure", "raster", "math"):
                    _flush_active_para()
                    clip: pymupdf.Rect = payload
                    dpi = 300 if kind in ("figure", "math") else 240
                    pix = page.get_pixmap(clip=clip, dpi=dpi, alpha=False)
                    p = doc.add_paragraph()
                    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
                    p.paragraph_format.space_before = Pt(6)
                    p.paragraph_format.space_after = Pt(4)
                    p.paragraph_format.keep_with_next = True
                    w_in = min(content_w_in, max(0.8, clip.width / 72.0))
                    p.add_run().add_picture(io.BytesIO(pix.tobytes("png")), width=Inches(w_in))
                    prev_y1 = clip.y1

                elif kind == "codebox":
                    _flush_active_para()
                    cb: pymupdf.Rect = payload
                    cb_lines = [
                        ln for ln in lines
                        if _overlap_ratio(ln["rect"], cb) >= 0.45
                    ]
                    cb_lines.sort(key=lambda l: (l["rect"].y0, l["rect"].x0))
                    tbl = doc.add_table(rows=1, cols=1)
                    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
                    _set_table_col_widths(tbl, [content_w_in])
                    cell = tbl.cell(0, 0)
                    b_spec = ("single", 4, "BBBBBB")
                    _set_cell_borders(cell, top=b_spec, bottom=b_spec, left=b_spec, right=b_spec)
                    _set_cell_shading(cell, "F5F5F5")
                    _set_cell_margins(cell, top=32, bottom=32, left=60, right=60)
                    p = cell.paragraphs[0]
                    p.paragraph_format.space_before = Pt(0)
                    p.paragraph_format.space_after = Pt(0)
                    p.paragraph_format.line_spacing = 1.02

                    code_rows: list[list[dict]] = []
                    for ln in cb_lines:
                        if not code_rows or abs(ln["rect"].y0 - code_rows[-1][0]["rect"].y0) > 3.5:
                            code_rows.append([ln])
                        else:
                            code_rows[-1].append(ln)

                    for ri, r_items in enumerate(code_rows):
                        if ri > 0:
                            p = cell.add_paragraph()
                            p.paragraph_format.space_before = Pt(0)
                            p.paragraph_format.space_after = Pt(0)
                            p.paragraph_format.line_spacing = 1.02
                        r_items.sort(key=lambda l: l["rect"].x0)
                        for idx_item, item_ln in enumerate(r_items):
                            if idx_item == 0 and re.match(r"^\d{1,3}$", item_ln["text"].strip()):
                                lnum = p.add_run(f"{item_ln['text'].strip():>2}  ")
                                lnum.font.name = "Consolas"
                                lnum.font.size = Pt(7.5)
                                lnum.font.color.rgb = RGBColor(120, 120, 120)
                                continue
                            indent_spaces = max(0, int(round((item_ln["rect"].x0 - (cb.x0 + 24.0)) / 4.8)))
                            if indent_spaces > 0:
                                sp_run = p.add_run(" " * indent_spaces)
                                sp_run.font.name = "Consolas"
                                sp_run.font.size = Pt(8.5)
                            for r in item_ln["runs"]:
                                run = p.add_run(r["text"])
                                run.font.name = "Consolas"
                                run.font.size = Pt(8.5)
                                run.bold = r["bold"]
                                run.italic = r["italic"]
                                run.font.color.rgb = _rgb_from_int(r["color"])
                    prev_y1 = cb.y1

                elif kind == "table_spec":
                    _flush_active_para()
                    tbl_spec: dict = payload
                    ok = (
                        _build_grid_table(doc, tbl_spec, lines, content_w_in)
                        if tbl_spec["is_grid"]
                        else _build_booktabs_table(doc, tbl_spec, lines, content_w_in)
                    )
                    if not ok:
                        fallback_lns = [
                            ln for ln in merged_lines
                            if not ln["consumed"] and _center_inside(ln["rect"], tbl_spec["rect"], pad=3.0)
                        ]
                        for fln in fallback_lns:
                            fln["consumed"] = True
                            fp = doc.add_paragraph()
                            fp.paragraph_format.space_before = Pt(1.5)
                            fp.paragraph_format.space_after = Pt(1.5)
                            indent_in = max(0.0, min(2.2, (fln["rect"].x0 - left_margin_pt) / 72.0))
                            if indent_in > 0.08:
                                fp.paragraph_format.left_indent = Inches(indent_in)
                            _append_runs_with_hyphen_join(fp, fln["runs"], font_scale=0.95)
                    prev_y1 = tbl_spec["rect"].y1

                elif kind == "sigrow":
                    _flush_active_para()
                    srow: list[pymupdf.Rect] = payload
                    col_buckets = sig_claims.get(idx_b, [[] for _ in srow])
                    cols_n = len(srow)
                    col_w = content_w_in / cols_n
                    tbl = doc.add_table(rows=1, cols=cols_n)
                    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
                    _set_table_borders_none(tbl)
                    _set_table_col_widths(tbl, [col_w] * cols_n)

                    for ci in range(cols_n):
                        cell = tbl.cell(0, ci)
                        _set_cell_borders(cell, top=None, bottom=None, left=None, right=None)
                        _set_cell_margins(cell, top=32, bottom=12, left=16, right=36)
                        sig_lines = sorted(col_buckets[ci], key=lambda l: l["rect"].y0)
                        p = cell.paragraphs[0]
                        p.paragraph_format.space_before = Pt(6)
                        p.paragraph_format.space_after = Pt(0)
                        p.paragraph_format.line_spacing = 1.05
                        _add_paragraph_top_border(p, sz=6, color="111111")
                        for li, sln in enumerate(sig_lines):
                            if li > 0:
                                p = cell.add_paragraph()
                                p.paragraph_format.space_before = Pt(0)
                                p.paragraph_format.space_after = Pt(0)
                                p.paragraph_format.line_spacing = 1.05
                            _append_runs_with_hyphen_join(p, sln["runs"], font_scale=0.95)
                    prev_y1 = srow[0].y1 + 65.0

                elif kind == "line":
                    ln: dict = payload
                    if ln["consumed"]:
                        continue
                    ln["consumed"] = True
                    txt_strip = ln["text"].strip()

                    if txt_strip in ("\u2022", "\u25cf", "\u25aa"):
                        _flush_active_para()
                        ln["pending_bullet"] = True
                        active_prev_line = ln
                        continue

                    is_toc, left_title, page_num = _is_toc_leader_line(ln["text"], ln["rect"], pw, ln.get("raw_spans"))
                    if is_toc:
                        _flush_active_para()
                        p = doc.add_paragraph()
                        p.alignment = WD_ALIGN_PARAGRAPH.LEFT
                        p.paragraph_format.space_before = Pt(1)
                        p.paragraph_format.space_after = Pt(1)
                        p.paragraph_format.line_spacing = 1.05
                        p.paragraph_format.left_indent = Inches(max(0.0, (ln["rect"].x0 - left_margin_pt) / 72.0))
                        p.paragraph_format.tab_stops.add_tab_stop(
                            Inches(content_w_in),
                            WD_TAB_ALIGNMENT.RIGHT,
                            WD_TAB_LEADER.DOTS,
                        )
                        is_chap = bool(re.match(r"^(?:\d+\s+[A-Z]|Appendix\s+[A-Z]|References|Supervisor|Letter|Acknowledgement|Abstract|List of)", left_title))
                        r_left = p.add_run(left_title)
                        r_left.font.name = "Times New Roman"
                        r_left.font.size = Pt(10.5)
                        r_left.bold = is_chap
                        p.add_run("\t")
                        r_pg = p.add_run(page_num)
                        r_pg.font.name = "Times New Roman"
                        r_pg.font.size = Pt(10.5)
                        r_pg.bold = is_chap
                        prev_y1 = ln["rect"].y1
                        continue

                    spans = ln.get("raw_spans", [])
                    split_idx = None
                    for si in range(1, len(spans)):
                        if spans[si]["bbox"][0] - spans[si - 1]["bbox"][2] > 42.0:
                            split_idx = si
                            break

                    if split_idx is not None:
                        _flush_active_para()
                        p = doc.add_paragraph()
                        p.alignment = WD_ALIGN_PARAGRAPH.LEFT
                        p.paragraph_format.space_before = Pt(2)
                        p.paragraph_format.space_after = Pt(2)
                        p.paragraph_format.left_indent = Inches(max(0.0, (ln["rect"].x0 - left_margin_pt) / 72.0))
                        right_x1 = spans[-1]["bbox"][2]
                        if right_x1 >= pw - left_margin_pt - 18.0:
                            p.paragraph_format.tab_stops.add_tab_stop(Inches(content_w_in), WD_TAB_ALIGNMENT.RIGHT)
                        else:
                            tab_pos_in = max(1.5, min(content_w_in - 0.3, (spans[split_idx]["bbox"][0] - left_margin_pt) / 72.0))
                            p.paragraph_format.tab_stops.add_tab_stop(Inches(tab_pos_in), WD_TAB_ALIGNMENT.LEFT)
                        _append_runs_with_hyphen_join(p, _extract_line_runs({"spans": spans[:split_idx]}), font_scale=0.95)
                        p.add_run("\t")
                        _append_runs_with_hyphen_join(p, _extract_line_runs({"spans": spans[split_idx:]}), font_scale=0.95)
                        prev_y1 = ln["rect"].y1
                        continue

                    max_sz = max((r["size"] for r in ln["runs"]), default=11.0)
                    h_level = _classify_heading_level(txt_strip, max_sz)
                    is_caption = bool(re.match(r"^(Fig\.|Figure|Table|Algorithm)\s*\d", txt_strip, re.IGNORECASE))
                    is_algo_step = bool(re.match(r"^\d{1,2}:\s+", txt_strip))
                    is_list_start = bool(re.match(r"^([\u2022\u25cf\u25aa]|\d+\.|\[[0-9]+\])\s+", txt_strip))
                    has_pending_bullet = bool(active_prev_line and active_prev_line.get("pending_bullet"))

                    if h_level > 0:
                        _flush_active_para()
                        hp = doc.add_heading(txt_strip, level=h_level)
                        hp.paragraph_format.space_before = Pt(12 if h_level == 1 else 9)
                        hp.paragraph_format.space_after = Pt(4)
                        hp.paragraph_format.keep_with_next = True
                        center_diff = abs((ln["rect"].x0 + ln["rect"].x1) / 2.0 - pw / 2.0)
                        if center_diff < 16.0:
                            hp.alignment = WD_ALIGN_PARAGRAPH.CENTER
                        prev_y1 = ln["rect"].y1
                        continue

                    can_merge = False
                    if (
                        active_p is not None
                        and active_prev_line is not None
                        and not is_caption
                        and not is_list_start
                        and not is_algo_step
                    ):
                        gap_y = ln["rect"].y0 - active_prev_line["rect"].y1
                        prev_full_width = active_prev_line["rect"].x1 >= pw * 0.74
                        same_align = active_p.alignment in (WD_ALIGN_PARAGRAPH.JUSTIFY, WD_ALIGN_PARAGRAPH.LEFT)
                        if same_align and prev_full_width and -1.5 <= gap_y <= 6.5:
                            can_merge = True

                    if can_merge and active_p is not None:
                        if not active_ended_hyphen:
                            sp = active_p.add_run(" ")
                            sp.font.name = "Times New Roman"
                            sp.font.size = Pt(10.5)
                        active_ended_hyphen = _append_runs_with_hyphen_join(active_p, ln["runs"], font_scale=0.95)
                        active_prev_line = ln
                        prev_y1 = ln["rect"].y1
                        continue

                    _flush_active_para()
                    p = doc.add_paragraph()
                    gap_pt = max(1.5, min(12.0, (ln["rect"].y0 - prev_y1) * 0.45))
                    p.paragraph_format.space_before = Pt(1.5 if is_algo_step else gap_pt)
                    p.paragraph_format.space_after = Pt(1.5 if is_algo_step else 4)
                    p.paragraph_format.line_spacing = 1.04 if is_algo_step else 1.12
                    if is_caption:
                        p.paragraph_format.keep_with_next = True

                    center_diff = abs((ln["rect"].x0 + ln["rect"].x1) / 2.0 - pw / 2.0)
                    if has_pending_bullet or re.match(r"^[\u2022\u25cf\u25aa]\s+", txt_strip):
                        p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
                        p.paragraph_format.left_indent = Inches(0.28)
                        p.paragraph_format.first_line_indent = Inches(-0.14)
                        b_run = p.add_run("\u2022 ")
                        b_run.font.name = "Times New Roman"
                        b_run.font.size = Pt(10.5)
                        active_ended_hyphen = _append_runs_with_hyphen_join(
                            p, ln["runs"], font_scale=0.95, strip_leading_bullet=True
                        )
                    elif center_diff < 14.0 and ln["rect"].width < pw * 0.72 and not is_algo_step:
                        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
                        active_ended_hyphen = _append_runs_with_hyphen_join(p, ln["runs"], font_scale=0.95)
                    elif ln["rect"].width >= pw * 0.72 and not is_algo_step:
                        p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
                        active_ended_hyphen = _append_runs_with_hyphen_join(p, ln["runs"], font_scale=0.95)
                    else:
                        p.alignment = WD_ALIGN_PARAGRAPH.LEFT
                        indent_in = max(0.0, min(2.4, (ln["rect"].x0 - left_margin_pt) / 72.0))
                        if indent_in > 0.08:
                            p.paragraph_format.left_indent = Inches(indent_in)
                        active_ended_hyphen = _append_runs_with_hyphen_join(p, ln["runs"], font_scale=0.95)

                    active_p = p
                    active_prev_line = ln
                    prev_y1 = ln["rect"].y1

        out = io.BytesIO()
        doc.save(out)
        return out.getvalue(), diagrams_rendered
    finally:
        src.close()
