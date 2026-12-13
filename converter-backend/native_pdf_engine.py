from high_fidelity_pdf_engine import convert_pdf_to_docx_high_fidelity
from hybrid_pdf_to_word import convert_pdf_to_docx_hybrid
import atexit
import copy
import io
import os
import sys
import tempfile
import threading
import time
from concurrent.futures import ProcessPoolExecutor
from concurrent.futures.process import BrokenProcessPool
from pathlib import Path

import pymupdf
from docx import Document as DocxDocument
from docx.opc.constants import RELATIONSHIP_TYPE as RT
from docx.opc.packuri import PackURI
from docx.opc.part import Part
from docx.shared import Pt

from pdf_preprocessor import preprocess_pdf_for_docx

_POOL: ProcessPoolExecutor | None = None
_POOL_LOCK = threading.Lock()
_MAX_WORKERS = min(8, os.cpu_count() or 4)


def _can_spawn_workers() -> bool:
    main_mod = sys.modules.get("__main__")
    main_file = getattr(main_mod, "__file__", None)
    return bool(main_file and os.path.isfile(main_file))


def _warmup_noop(x: int) -> int:
    return x


def warm_worker_pool() -> None:
    """Pre-spawn worker processes at server startup so the first user request is fast."""
    pool = _get_worker_pool()
    if pool is not None:
        try:
            list(pool.map(_warmup_noop, range(_MAX_WORKERS)))
        except Exception:
            pass


def _shutdown_pool() -> None:
    global _POOL
    if _POOL is not None:
        _POOL.shutdown(wait=False, cancel_futures=True)
        _POOL = None


atexit.register(_shutdown_pool)


def _get_worker_pool() -> ProcessPoolExecutor | None:
    global _POOL
    if not _can_spawn_workers() or _MAX_WORKERS <= 1:
        return None
    with _POOL_LOCK:
        if _POOL is None:
            _POOL = ProcessPoolExecutor(max_workers=_MAX_WORKERS)
        return _POOL


def _convert_slice_worker(args: tuple[str, str]) -> tuple[str, int]:
    """Convert an already-sliced sub-PDF into a high-fidelity .docx chunk."""
    in_pdf_path, out_docx_path = args
    pdf_bytes = Path(in_pdf_path).read_bytes()
    doc = pymupdf.open(stream=pdf_bytes, filetype="pdf")
    n_pages = len(doc)
    doc.close()
    docx_bytes, diag_count = convert_pdf_to_docx_high_fidelity(pdf_bytes, list(range(n_pages)))
    Path(out_docx_path).write_bytes(docx_bytes)
    return out_docx_path, diag_count


def _append_compact_page_break(doc: DocxDocument) -> None:
    p = doc.add_paragraph()
    pf = p.paragraph_format
    pf.space_before = Pt(0)
    pf.space_after = Pt(0)
    pf.line_spacing = 1.0
    run = p.add_run()
    run.font.size = Pt(1)
    run.add_break()


def _partition_pages_contiguous(
    src_doc: pymupdf.Document,
    pages: list[int],
    num_bins: int,
) -> list[list[int]]:
    """
    Split sorted `pages` into up to `num_bins` contiguous slices that minimize
    the maximum per-worker complexity weight (exact DP) while guaranteeing 1..N order.
    """
    n = len(pages)
    k = min(num_bins, n)
    if k <= 1:
        return [pages]

    weights: list[int] = []
    for p_idx in pages:
        page = src_doc[p_idx]
        seg_total = sum(max(1, len(d.get("items", []))) for d in page.get_drawings())
        img_total = len(page.get_images(full=False))
        weights.append(10 + seg_total + img_total * 15)

    prefix = [0] * (n + 1)
    for i, w in enumerate(weights):
        prefix[i + 1] = prefix[i] + w

    INF = 10**18
    dp = [[INF] * (n + 1) for _ in range(k + 1)]
    split_at = [[0] * (n + 1) for _ in range(k + 1)]
    dp[0][0] = 0

    for bins_used in range(1, k + 1):
        for end in range(bins_used, n + 1):
            for mid in range(bins_used - 1, end):
                cost = max(dp[bins_used - 1][mid], prefix[end] - prefix[mid])
                if cost < dp[bins_used][end]:
                    dp[bins_used][end] = cost
                    split_at[bins_used][end] = mid

    chunks: list[list[int]] = []
    cur_end = n
    for bins_used in range(k, 0, -1):
        start = split_at[bins_used][cur_end]
        chunks.append(pages[start:cur_end])
        cur_end = start
    chunks.reverse()
    return [c for c in chunks if c]


def _merge_docx_chunks(chunk_paths: list[str]) -> bytes:
    """Merge contiguous .docx chunks in exact order while remapping media relationship IDs."""
    if len(chunk_paths) == 1:
        return Path(chunk_paths[0]).read_bytes()

    master = DocxDocument(chunk_paths[0])
    master_body = master.element.body
    master_sect_pr = master_body.sectPr
    img_counter = 1

    for chunk_idx, path in enumerate(chunk_paths[1:], start=1):
        _append_compact_page_break(master)
        sub = DocxDocument(path)
        rid_map: dict[str, str] = {}

        for old_rid, rel in sub.part.rels.items():
            if rel.is_external:
                rid_map[old_rid] = master.part.relate_to(
                    rel.target_ref, rel.reltype, is_external=True
                )
            elif rel.reltype == RT.IMAGE:
                ext = Path(str(rel.target_part.partname)).suffix or ".png"
                partname = PackURI(f"/word/media/chunk_{chunk_idx}_img_{img_counter}{ext}")
                img_counter += 1
                new_part = Part(
                    partname,
                    rel.target_part.content_type,
                    rel.target_part.blob,
                    master.part.package,
                )
                rid_map[old_rid] = master.part.relate_to(new_part, RT.IMAGE)

        for child in sub.element.body:
            if child.tag.endswith("}sectPr"):
                continue
            cloned = copy.deepcopy(child)
            if rid_map:
                for el in cloned.iter():
                    for attr_name, attr_val in list(el.attrib.items()):
                        if attr_val in rid_map:
                            el.set(attr_name, rid_map[attr_val])
            if master_sect_pr is not None:
                master_sect_pr.addprevious(cloned)
            else:
                master_body.append(cloned)

    buf = io.BytesIO()
    master.save(buf)
    return buf.getvalue()


def convert_pdf_to_docx_native(
    pdf_bytes: bytes,
    page_indices_0based: list[int],
    protect_diagrams: bool = True,
) -> tuple[bytes, dict]:
    """
    High-fidelity, parallel PDF -> DOCX reconstruction engine:
    - Strips invisible OCR Tr-3 layers over embedded images.
    - Reconstructs exact glyph spacing, tables, signature lines, dot-leader TOCs,
      and 300 DPI grouped vector diagrams across a warm multi-core worker pool.
    """
    # adobe_one_shot_done: 1 single API call for full document fidelity
    import time as _t_ad
    _t0_ad = _t_ad.perf_counter()
    try:
        _ad_bytes, _ad_tag = convert_pdf_to_docx_hybrid(pdf_bytes, page_indices_0based)
        if _ad_bytes and _ad_tag.startswith('adobe-'):
            _ad_ms = round((_t_ad.perf_counter() - _t0_ad) * 1000)
            _pdf_tmp = pymupdf.open(stream=pdf_bytes, filetype="pdf")
            _valid_cnt = len([p for p in page_indices_0based if 0 <= p < len(_pdf_tmp)]) or len(_pdf_tmp)
            _pdf_tmp.close()
            _doc_tmp = DocxDocument(io.BytesIO(_ad_bytes))
            _blk_cnt = len(_doc_tmp.paragraphs) + len(_doc_tmp.tables)
            return _ad_bytes, {
                "pages": _valid_cnt,
                "blocks": _blk_cnt,
                "quality": f"{_ad_tag} ({_ad_ms}ms, 1-shot)",
                "engine": _ad_tag,
                "is_scanned": False,
            }
    except Exception as _ad_err:
        print(f'[NativeEngine] Adobe 1-shot fallback to local: {_ad_err}', flush=True)

    t0 = time.perf_counter()
    pdf_doc = pymupdf.open(stream=pdf_bytes, filetype="pdf")
    total_pages = len(pdf_doc)
    valid_pages = sorted({p for p in page_indices_0based if 0 <= p < total_pages})
    if not valid_pages:
        valid_pages = list(range(total_pages))

    alnum_count = 0
    for idx in valid_pages:
        txt = pdf_doc[idx].get_text("text")
        alnum_count += sum(1 for c in txt if c.isalnum())
    is_scanned = (alnum_count / max(1, len(valid_pages))) < 35
    pdf_doc.close()

    t_pre0 = time.perf_counter()
    # Clean invisible Tr-3 OCR layers over embedded raster images while leaving vectors intact for layout engine
    clean_pdf_bytes, _ = preprocess_pdf_for_docx(
        pdf_bytes, valid_pages, protect_diagrams=False
    )
    pre_ms = round((time.perf_counter() - t_pre0) * 1000)

    pool = _get_worker_pool() if len(valid_pages) >= 4 else None
    workers = min(_MAX_WORKERS, max(1, len(valid_pages) // 2)) if pool is not None else 1
    diagrams_protected = 0

    tmp_dir = Path(tempfile.mkdtemp(prefix="pdf_hifi_"))
    created_files: list[Path] = []
    try:
        src_doc = pymupdf.open(stream=clean_pdf_bytes, filetype="pdf")
        try:
            if workers > 1 and pool is not None:
                chunks = _partition_pages_contiguous(src_doc, valid_pages, workers)
                tasks: list[tuple[str, str]] = []
                for idx, page_chunk in enumerate(chunks):
                    sub_doc = pymupdf.open()
                    for p_idx in page_chunk:
                        sub_doc.insert_pdf(src_doc, from_page=p_idx, to_page=p_idx)
                    sub_pdf_path = tmp_dir / f"slice_{idx}.pdf"
                    sub_docx_path = tmp_dir / f"chunk_{idx}.docx"
                    sub_doc.save(str(sub_pdf_path), deflate=False)
                    sub_doc.close()
                    created_files.extend([sub_pdf_path, sub_docx_path])
                    tasks.append((str(sub_pdf_path), str(sub_docx_path)))

                try:
                    results = list(pool.map(_convert_slice_worker, tasks))
                    chunk_paths = [r[0] for r in results]
                    diagrams_protected = sum(r[1] for r in results)
                    docx_bytes = _merge_docx_chunks(chunk_paths)
                    workers = len(tasks)
                except BrokenProcessPool:
                    _shutdown_pool()
                    workers = 1

            if workers <= 1:
                docx_bytes, diag_count = convert_pdf_to_docx_high_fidelity(
                    clean_pdf_bytes, valid_pages
                )
        finally:
            src_doc.close()
    finally:
        for f in created_files:
            try:
                if f.exists():
                    f.unlink()
            except OSError:
                pass
        try:
            tmp_dir.rmdir()
        except OSError:
            pass

    elapsed_ms = round((time.perf_counter() - t0) * 1000)
    engine_label = f"hifi-layout-{workers}w" if workers > 1 else "hifi-layout-1w"
    meta = {
        "engine": engine_label,
        "pages": len(valid_pages),
        "blocks": len(valid_pages),
        "diagrams_protected": diagrams_protected,
        "preprocess_ms": pre_ms,
        "is_scanned": is_scanned,
        "elapsed_ms": elapsed_ms,
        "quality": (
            f"scanned-warning ({elapsed_ms}ms)"
            if is_scanned
            else f"{engine_label} ({elapsed_ms}ms, diagrams={diagrams_protected})"
        ),
    }
    return docx_bytes, meta
