import pymupdf


def _rect_area(r: pymupdf.Rect) -> float:
    return max(0.0, r.width) * max(0.0, r.height)


def _overlap_ratio(inner: pymupdf.Rect, outer: pymupdf.Rect) -> float:
    inter = inner & outer
    area_in = _rect_area(inner)
    if area_in <= 0:
        return 0.0
    return _rect_area(inter) / area_in


def _cluster_rects(rects: list[pymupdf.Rect], pad: float = 12.0) -> list[pymupdf.Rect]:
    clusters = [pymupdf.Rect(r) for r in rects]
    merged = True
    while merged:
        merged = False
        next_clusters: list[pymupdf.Rect] = []
        used = [False] * len(clusters)
        for i, a in enumerate(clusters):
            if used[i]:
                continue
            cur = pymupdf.Rect(a)
            expanded = pymupdf.Rect(cur.x0 - pad, cur.y0 - pad, cur.x1 + pad, cur.y1 + pad)
            for j in range(i + 1, len(clusters)):
                if used[j]:
                    continue
                if expanded.intersects(clusters[j]):
                    cur |= clusters[j]
                    expanded = pymupdf.Rect(cur.x0 - pad, cur.y0 - pad, cur.x1 + pad, cur.y1 + pad)
                    used[j] = True
                    merged = True
            used[i] = True
            next_clusters.append(cur)
        clusters = next_clusters
    return clusters


def preprocess_pdf_for_docx(
    pdf_bytes: bytes,
    page_indices: list[int],
    protect_diagrams: bool = True,
) -> tuple[bytes, int]:
    """
    General-purpose PDF cleanup prior to layout reconstruction:
    1. Strips invisible OCR text (PDF render mode 3) overlapping embedded raster images
       (< 70% page area) so hybrid PDFs do not emit duplicate text under screenshots/logos,
       while preserving full-page searchable OCR scans.
    2. Protects dense or curved vector figures (charts, plots, flowcharts, UML diagrams)
       as crisp 300 DPI images while keeping regular bordered/borderless tables editable.
    """
    doc = pymupdf.open(stream=pdf_bytes, filetype="pdf")
    diagrams_protected = 0
    modified = False

    try:
        for idx in page_indices:
            if not (0 <= idx < len(doc)):
                continue
            page = doc[idx]
            page_rect = page.rect
            page_area = max(1.0, _rect_area(page_rect))

            # 1. Collect embedded raster image bounding boxes (exclude full-page scans)
            embedded_img_rects: list[pymupdf.Rect] = []
            for img_info in page.get_images(full=True):
                xref = img_info[0]
                try:
                    for r in page.get_image_rects(xref):
                        if r.width > 8 and r.height > 8 and (_rect_area(r) / page_area) < 0.70:
                            embedded_img_rects.append(r)
                except Exception:
                    pass

            # 2. Strip invisible OCR text (render mode == 3) overlapping embedded images
            invisible_redacted = False
            if embedded_img_rects:
                try:
                    for trace in page.get_texttrace():
                        if trace.get("type") == 3:
                            t_rect = pymupdf.Rect(trace["bbox"])
                            if any(_overlap_ratio(t_rect, ir) >= 0.4 for ir in embedded_img_rects):
                                page.add_redact_annot(t_rect, fill=None)
                                invisible_redacted = True
                except Exception:
                    pass

            if invisible_redacted:
                page.apply_redactions(
                    images=pymupdf.PDF_REDACT_IMAGE_NONE,
                    graphics=pymupdf.PDF_REDACT_LINE_ART_NONE,
                )
                modified = True

            # 3. Detect vector diagram clusters by segment complexity & non-orthogonal geometry
            if not protect_diagrams:
                continue

            drawing_entries: list[tuple[pymupdf.Rect, int, int]] = []
            total_page_segs = 0
            for d in page.get_drawings():
                r = pymupdf.Rect(d["rect"])
                if r.width < 1.5 and r.height < 1.5:
                    continue
                if _rect_area(r) / page_area > 0.85:
                    continue
                items = d.get("items", [])
                seg_count = max(1, len(items))
                total_page_segs += seg_count
                complex_count = 0
                for item in items:
                    op = item[0]
                    if op in ("c", "qu"):
                        complex_count += 1
                    elif op == "l":
                        p1, p2 = item[1], item[2]
                        if abs(p2.x - p1.x) > 2.0 and abs(p2.y - p1.y) > 2.0:
                            complex_count += 1
                drawing_entries.append((r, seg_count, complex_count))

            if total_page_segs < 12:
                continue

            candidate_rects = [entry[0] for entry in drawing_entries]
            for cluster in _cluster_rects(candidate_rects, pad=12.0):
                if cluster.width < 55 or cluster.height < 40:
                    continue
                if _rect_area(cluster) / page_area > 0.88:
                    continue

                clip = pymupdf.Rect(
                    max(page_rect.x0, cluster.x0 - 10),
                    max(page_rect.y0, cluster.y0 - 8),
                    min(page_rect.x1, cluster.x1 + 10),
                    min(page_rect.y1, cluster.y1 + 8),
                )
                segs_in = 0
                complex_in = 0
                for r, seg_c, comp_c in drawing_entries:
                    if _overlap_ratio(r, clip) >= 0.5:
                        segs_in += seg_c
                        complex_in += comp_c

                # Regular bordered tables have low segment counts and 0 curves/diagonals -> stay editable.
                # Curved charts (>=12 complex segments) or dense diagrams (>=45 segments) -> 300 DPI image.
                if complex_in < 12 and segs_in < 45:
                    continue

                pix = page.get_pixmap(clip=clip, dpi=300, alpha=False)
                png_bytes = pix.tobytes("png")

                page.add_redact_annot(clip, fill=(1, 1, 1))
                page.apply_redactions(
                    images=pymupdf.PDF_REDACT_IMAGE_NONE,
                    graphics=pymupdf.PDF_REDACT_LINE_ART_REMOVE_IF_TOUCHED,
                )
                page.insert_image(clip, stream=png_bytes)
                diagrams_protected += 1
                modified = True

        if not modified:
            return pdf_bytes, 0
        return doc.tobytes(deflate=False), diagrams_protected
    finally:
        doc.close()
