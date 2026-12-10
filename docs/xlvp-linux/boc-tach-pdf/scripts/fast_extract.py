"""
fast_extract.py — Bóc tách nhanh text layer từ PDF sang Markdown bằng PyMuPDF (hoặc PyMuPDF4LLM).
Hỗ trợ:
- Bóc tách trực tiếp không render ảnh
- Nhận diện heading, đoạn văn, danh sách, bảng biểu (find_tables)
- Giữ page separator <!-- page: N -->
- Cache theo hash từng trang để bỏ qua khi chạy lại
- Xử lý song song các trang cho tài liệu dài
- Làm sạch Markdown qua cleanup_markdown.py

Usage:
    python fast_extract.py <input.pdf> [-o output.md] [--pages 1,3,5-8] [--keep-page-numbers] [--no-cache]
"""
import argparse
import hashlib
import json
import os
import re
import shutil
import statistics
import subprocess
import sys
import time
import unicodedata
from concurrent.futures import ProcessPoolExecutor
from pathlib import Path

try:
    import fitz  # PyMuPDF
except ImportError:
    fitz = None

SCRIPT_DIR = Path(__file__).resolve().parent
if str(SCRIPT_DIR) not in sys.path:
    sys.path.insert(0, str(SCRIPT_DIR))

from assess_quality import parse_pages_arg
from cleanup_markdown import clean_pages

_BULLET_RE = re.compile(r"^\s*[•●◦▪▫‣⁃–—]\s+")
_ORDERED_RE = re.compile(r"^\s*(\d+[.)]|[a-zA-Z]\))\s+")


def _estimate_body_font_size(doc, sample_pages: list[int]) -> float:
    """Ước lượng cỡ chữ body phổ biến nhất trong tài liệu."""
    sizes = []
    for pnum in sample_pages[:5]:
        page = doc.load_page(pnum - 1)
        data = page.get_text("dict", flags=fitz.TEXT_PRESERVE_WHITESPACE)
        for block in data.get("blocks", []):
            if block.get("type") != 0:
                continue
            for line in block.get("lines", []):
                for span in line.get("spans", []):
                    txt = span.get("text", "").strip()
                    if len(txt) >= 3:
                        sizes.append(round(span.get("size", 12.0), 1))
    if not sizes:
        return 12.0
    try:
        return statistics.mode(sizes)
    except statistics.StatisticsError:
        return statistics.median(sizes)


def _rect_overlaps(r1: tuple[float, float, float, float], r2: tuple[float, float, float, float]) -> bool:
    """Kiểm tra 2 bbox có giao nhau đáng kể không."""
    x0 = max(r1[0], r2[0])
    y0 = max(r1[1], r2[1])
    x1 = min(r1[2], r2[2])
    y1 = min(r1[3], r2[3])
    if x1 <= x0 or y1 <= y0:
        return False
    inter = (x1 - x0) * (y1 - y0)
    area1 = max(1.0, (r1[2] - r1[0]) * (r1[3] - r1[1]))
    return (inter / area1) > 0.35


def _format_table_md(table_data: list[list]) -> str:
    """Chuyển dữ liệu bảng 2D thành Markdown table."""
    if not table_data or len(table_data) < 1:
        return ""
    cleaned_rows = []
    max_cols = max(len(r) for r in table_data)
    if max_cols == 0:
        return ""
    for row in table_data:
        cells = []
        for idx in range(max_cols):
            val = row[idx] if idx < len(row) and row[idx] is not None else ""
            cell_str = re.sub(r"\s+", " ", str(val)).strip().replace("|", "\\|")
            cells.append(cell_str)
        cleaned_rows.append(cells)

    lines = [
        "| " + " | ".join(cleaned_rows[0]) + " |",
        "| " + " | ".join(["---"] * max_cols) + " |",
    ]
    for row in cleaned_rows[1:]:
        lines.append("| " + " | ".join(row) + " |")
    return "\n".join(lines)


def _page_content_hash(page) -> str:
    """Tính hash nội dung trang để cache."""
    raw = page.get_text("rawdict", flags=0)
    h = hashlib.sha256()
    # Chỉ hash các trường ổn định (text, bbox, images count)
    h.update(page.get_text("text").encode("utf-8", errors="ignore"))
    h.update(str(len(page.get_images(full=False))).encode("ascii"))
    h.update(f"{page.rect.width:.1f}x{page.rect.height:.1f}".encode("ascii"))
    del raw
    return h.hexdigest()[:16]


def extract_single_page_md(page, body_size: float = 12.0) -> str:
    """Trích xuất một trang PyMuPDF thành Markdown (heading, list, table, paragraph)."""
    items: list[tuple[float, str]] = []  # (y0, markdown_block)
    table_bboxes: list[tuple[float, float, float, float]] = []

    # 1. Phát hiện bảng biểu
    try:
        tables = page.find_tables()
        for tbl in tables.tables:
            data = tbl.extract()
            md_tbl = _format_table_md(data)
            if md_tbl:
                bbox = tuple(tbl.bbox)
                table_bboxes.append(bbox)
                items.append((bbox[1], md_tbl))
    except Exception:
        pass

    # 2. Trích xuất text blocks (bỏ qua phần nằm trong bảng)
    text_dict = page.get_text("dict", flags=fitz.TEXT_PRESERVE_WHITESPACE)
    for block in text_dict.get("blocks", []):
        if block.get("type") != 0:
            continue
        bbox = tuple(block.get("bbox", (0, 0, 0, 0)))
        if any(_rect_overlaps(bbox, tb) for tb in table_bboxes):
            continue

        block_lines = []
        max_size = 0.0
        bold_chars = 0
        total_chars = 0

        for line in block.get("lines", []):
            line_parts = []
            for span in line.get("spans", []):
                txt = span.get("text", "")
                if not txt:
                    continue
                sz = span.get("size", body_size)
                max_size = max(max_size, sz)
                flags = span.get("flags", 0)
                is_bold = bool(flags & 16)
                stripped_len = len(txt.strip())
                total_chars += stripped_len
                if is_bold:
                    bold_chars += stripped_len
                line_parts.append(txt)
            joined_line = unicodedata.normalize("NFC", "".join(line_parts)).rstrip()
            if joined_line.strip():
                block_lines.append(joined_line)

        if not block_lines:
            continue

        block_text = "\n".join(block_lines).strip()
        is_mostly_bold = total_chars > 0 and (bold_chars / total_chars) >= 0.75

        # Chuẩn hóa bullet / list
        norm_lines = []
        for ln in block_lines:
            if _BULLET_RE.match(ln):
                ln = _BULLET_RE.sub("- ", ln, count=1)
            norm_lines.append(ln)
        block_text = "\n".join(norm_lines).strip()

        # Nhận diện heading (chỉ áp dụng cho block ngắn, không phải list)
        is_list_block = bool(_BULLET_RE.match(block_lines[0]) or _ORDERED_RE.match(block_lines[0]))
        if not is_list_block and len(block_text) <= 160 and len(block_lines) <= 3:
            single_line = " ".join(ln.strip() for ln in block_lines)
            if max_size >= body_size * 1.35:
                block_text = f"## {single_line}"
            elif max_size >= body_size * 1.15 and is_mostly_bold:
                block_text = f"### {single_line}"
            elif is_mostly_bold and single_line.isupper() and len(single_line) >= 4:
                block_text = f"### {single_line}"

        items.append((bbox[1], block_text))

    items.sort(key=lambda x: x[0])
    return "\n\n".join(content for _, content in items if content.strip())


def _worker_extract_chunk(args: tuple) -> list[dict]:
    """Worker xử lý một nhóm trang song song."""
    pdf_path, page_nums, body_size, cache_dir_str, use_cache = args
    doc = fitz.open(pdf_path)
    cache_dir = Path(cache_dir_str) if cache_dir_str else None
    results = []

    for pnum in page_nums:
        page = doc.load_page(pnum - 1)
        page_hash = _page_content_hash(page)
        cache_file = (cache_dir / f"page_{pnum:04d}_{page_hash}.json") if cache_dir else None

        if use_cache and cache_file and cache_file.exists():
            try:
                cached = json.loads(cache_file.read_text(encoding="utf-8"))
                results.append(cached)
                continue
            except Exception:
                pass

        md_text = extract_single_page_md(page, body_size=body_size)
        raw_text = page.get_text("text")

        rect = page.rect
        page_area = max(1.0, rect.width * rect.height)
        has_full_image = False
        for img in page.get_images(full=True):
            try:
                ib = page.get_image_bbox(img)
                if (ib.width * ib.height) / page_area > 0.5:
                    has_full_image = True
                    break
            except Exception:
                continue

        entry = {
            "page": pnum,
            "hash": page_hash,
            "md": md_text,
            "raw_text": raw_text,
            "has_full_image": has_full_image,
            "from_cache": False,
        }
        if cache_dir:
            cache_dir.mkdir(parents=True, exist_ok=True)
            cache_file.write_text(
                json.dumps({**entry, "from_cache": True}, ensure_ascii=False),
                encoding="utf-8",
            )
        results.append(entry)

    doc.close()
    return results


def _fallback_pdftotext(
    pdf_path: Path,
    pages_str: str | None,
    keep_page_numbers: bool,
    t0: float,
) -> dict:
    """Fallback khi thiếu PyMuPDF: dùng CLI `pdftotext` (Poppler) tách theo trang (\\f)."""
    pdftotext_bin = shutil.which("pdftotext")
    if not pdftotext_bin:
        raise RuntimeError(
            "Thiếu cả PyMuPDF (fitz) lẫn CLI `pdftotext`. "
            "Cài `pip install PyMuPDF` hoặc Poppler (`pdftotext`)."
        )
    res = subprocess.run(
        [pdftotext_bin, "-layout", str(pdf_path), "-"],
        capture_output=True,
        text=True,
        encoding="utf-8",
        errors="replace",
    )
    if res.returncode != 0:
        raise RuntimeError(f"pdftotext lỗi: {res.stderr.strip()}")

    raw_pages = res.stdout.split("\f")
    if raw_pages and not raw_pages[-1].strip():
        raw_pages.pop()
    total_pages = len(raw_pages)
    selected_pages = parse_pages_arg(pages_str, total_pages)

    page_entries = []
    for pnum in selected_pages:
        raw_txt = unicodedata.normalize("NFC", raw_pages[pnum - 1])
        page_entries.append({
            "page": pnum,
            "hash": hashlib.sha256(raw_txt.encode("utf-8", errors="ignore")).hexdigest()[:16],
            "md": raw_txt.strip(),
            "raw_text": raw_txt,
            "has_full_image": False,
            "from_cache": False,
        })

    cleaned_bodies = clean_pages(
        [e["md"] for e in page_entries],
        keep_page_numbers=keep_page_numbers,
        unwrap_lines=True,
        remove_headers_footers=True,
    )
    merged_blocks = []
    for entry, cleaned_md in zip(page_entries, cleaned_bodies):
        entry["cleaned_md"] = cleaned_md
        merged_blocks.append(f"<!-- page: {entry['page']} -->\n\n{cleaned_md}".strip())

    return {
        "pages": page_entries,
        "cleaned_pages": cleaned_bodies,
        "merged_md": "\n\n".join(merged_blocks).strip() + "\n",
        "total_pages": total_pages,
        "processed_pages": len(page_entries),
        "cache_hits": 0,
        "elapsed": round(time.perf_counter() - t0, 2),
        "engine_used": "pdftotext",
    }


def fast_extract_pdf(
    pdf_path: str | Path,
    pages_str: str | None = None,
    keep_page_numbers: bool = False,
    use_cache: bool = True,
    cache_dir: str | Path | None = None,
    workers: int = 0,
    engine: str = "auto",
) -> dict:
    """Bóc tách nhanh PDF sang Markdown theo từng trang.

    Returns:
        dict: {
            "pages": [{"page": int, "md": str, "raw_text": str, "has_full_image": bool, ...}],
            "cleaned_pages": list[str],
            "merged_md": str,
            "total_pages": int,
            "cache_hits": int,
            "elapsed": float,
            "engine_used": str,
        }
    """
    t0 = time.perf_counter()
    pdf_path = Path(pdf_path).resolve()

    if fitz is None or engine == "pdftotext":
        return _fallback_pdftotext(pdf_path, pages_str, keep_page_numbers, t0)

    if engine == "pymupdf4llm":
        try:
            import pymupdf4llm  # noqa: F401
            engine_used = "pymupdf4llm"
        except ImportError:
            engine_used = "pymupdf"
    else:
        engine_used = "pymupdf"

    doc = fitz.open(str(pdf_path))
    total_pages = len(doc)
    selected_pages = parse_pages_arg(pages_str, total_pages)
    body_size = _estimate_body_font_size(doc, selected_pages)
    doc.close()

    if cache_dir is None:
        stat = pdf_path.stat()
        key = hashlib.sha256(f"{pdf_path}|{stat.st_size}".encode("utf-8")).hexdigest()[:10]
        cache_dir = pdf_path.parent / ".boc_tach_cache" / f"{pdf_path.stem}_{key}"

    cache_dir_str = str(cache_dir) if use_cache else ""

    if engine_used == "pymupdf4llm":
        import pymupdf4llm

        chunks_raw = pymupdf4llm.to_markdown(
            str(pdf_path),
            pages=[p - 1 for p in selected_pages],
            page_chunks=True,
        )
        page_entries = []
        doc = fitz.open(str(pdf_path))
        for pnum, chunk in zip(selected_pages, chunks_raw):
            page = doc.load_page(pnum - 1)
            page_entries.append({
                "page": pnum,
                "hash": _page_content_hash(page),
                "md": unicodedata.normalize("NFC", chunk.get("text", "")),
                "raw_text": page.get_text("text"),
                "has_full_image": False,
                "from_cache": False,
            })
        doc.close()
    else:
        if workers <= 0:
            workers = min(os.cpu_count() or 2, 4) if len(selected_pages) >= 12 else 1

        if workers <= 1 or len(selected_pages) < 12:
            page_entries = _worker_extract_chunk(
                (str(pdf_path), selected_pages, body_size, cache_dir_str, use_cache)
            )
        else:
            chunk_size = max(1, (len(selected_pages) + workers - 1) // workers)
            chunks = [
                (
                    str(pdf_path),
                    selected_pages[i : i + chunk_size],
                    body_size,
                    cache_dir_str,
                    use_cache,
                )
                for i in range(0, len(selected_pages), chunk_size)
            ]
            page_entries = []
            with ProcessPoolExecutor(max_workers=workers) as pool:
                for res in pool.map(_worker_extract_chunk, chunks):
                    page_entries.extend(res)

    page_entries.sort(key=lambda x: x["page"])
    cleaned_bodies = clean_pages(
        [e["md"] for e in page_entries],
        keep_page_numbers=keep_page_numbers,
        unwrap_lines=True,
        remove_headers_footers=True,
    )

    merged_blocks = []
    for entry, cleaned_md in zip(page_entries, cleaned_bodies):
        entry["cleaned_md"] = cleaned_md
        block = f"<!-- page: {entry['page']} -->\n\n{cleaned_md}".strip()
        merged_blocks.append(block)

    merged_md = "\n\n".join(merged_blocks).strip() + "\n"
    cache_hits = sum(1 for e in page_entries if e.get("from_cache"))
    elapsed = round(time.perf_counter() - t0, 2)

    return {
        "pages": page_entries,
        "cleaned_pages": cleaned_bodies,
        "merged_md": merged_md,
        "total_pages": total_pages,
        "processed_pages": len(page_entries),
        "cache_hits": cache_hits,
        "elapsed": elapsed,
        "engine_used": engine_used,
    }


def main():
    parser = argparse.ArgumentParser(description="Bóc tách nhanh PDF sang Markdown bằng PyMuPDF")
    parser.add_argument("pdf_path", help="Đường dẫn file PDF")
    parser.add_argument("-o", "--output", default=None, help="Đường dẫn file Markdown đầu ra")
    parser.add_argument("--pages", default=None, help="Danh sách trang cần bóc tách (vd: 1,3,5-8)")
    parser.add_argument("--keep-page-numbers", action="store_true", help="Giữ lại số trang đơn độc")
    parser.add_argument("--no-cache", action="store_true", help="Bỏ qua cache theo hash trang")
    parser.add_argument("--workers", type=int, default=0, help="Số tiến trình song song (0=tự động)")
    parser.add_argument(
        "--engine",
        choices=["auto", "pymupdf", "pymupdf4llm"],
        default="auto",
        help="Engine bóc tách text layer",
    )
    args = parser.parse_args()

    pdf_path = Path(args.pdf_path)
    if not pdf_path.exists():
        print(f"[FAIL] Không tìm thấy file: {pdf_path}", file=sys.stderr)
        sys.exit(1)

    res = fast_extract_pdf(
        pdf_path,
        pages_str=args.pages,
        keep_page_numbers=args.keep_page_numbers,
        use_cache=not args.no_cache,
        workers=args.workers,
        engine=args.engine,
    )

    out_path = Path(args.output) if args.output else pdf_path.with_suffix(".md")
    out_path.parent.mkdir(parents=True, exist_ok=True)
    out_path.write_text(res["merged_md"], encoding="utf-8")

    print(
        f"[OK] Fast extraction ({res['engine_used']}): "
        f"{res['processed_pages']}/{res['total_pages']} trang "
        f"(cache hit: {res['cache_hits']}) trong {res['elapsed']}s"
    )
    print(f"[OK] Output: {out_path}")


if __name__ == "__main__":
    main()
