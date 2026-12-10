"""
extract.py — CLI thống nhất cho skill boc-tach-pdf với 3 chế độ phân tầng:
  - fast:     PyMuPDF bóc text layer trực tiếp -> Markdown (nhanh nhất, không render ảnh)
  - smart:    Thử fast, tự đánh giá chất lượng từng trang; chỉ OCR trang lỗi (mặc định)
  - faithful: Render ảnh HD -> tiền xử lý -> Vision OCR -> merge MD -> dựng DOCX

Hỗ trợ đầu ra: md, docx, xlsx.

Usage:
    python extract.py input.pdf -o output.md --mode fast
    python extract.py input.pdf -o output.md --mode smart
    python extract.py input.pdf -o output.md --mode faithful
    python extract.py input.pdf -o output.md --mode faithful --pages 3,7,12
"""
import argparse
import json
import shutil
import subprocess
import sys
import time
from pathlib import Path

SCRIPT_DIR = Path(__file__).resolve().parent
if str(SCRIPT_DIR) not in sys.path:
    sys.path.insert(0, str(SCRIPT_DIR))

from assess_quality import assess_document, assess_page_text, parse_pages_arg
from core_merge_md import merge_md
from core_pdf_to_images import setup_and_render
from fast_extract import fast_extract_pdf


def _run_script(script_name: str, *args: str) -> bool:
    script_path = SCRIPT_DIR / script_name
    cmd = [sys.executable, str(script_path), *args]
    res = subprocess.run(cmd, capture_output=True, text=True, encoding="utf-8")
    if res.stdout:
        print(res.stdout.rstrip())
    if res.stderr:
        print(res.stderr.rstrip(), file=sys.stderr)
    return res.returncode == 0


def _try_local_tesseract(image_path: Path) -> str | None:
    """Thử OCR cục bộ bằng Tesseract CLI nếu có cài sẵn trên máy."""
    tesseract_bin = shutil.which("tesseract")
    if not tesseract_bin:
        return None
    try:
        # Ưu tiên vie+eng nếu có, fallback eng
        for lang in ("vie+eng", "eng"):
            res = subprocess.run(
                [tesseract_bin, str(image_path), "stdout", "-l", lang],
                capture_output=True,
                text=True,
                encoding="utf-8",
                timeout=60,
            )
            if res.returncode == 0 and res.stdout.strip():
                return res.stdout.strip()
    except Exception:
        return None
    return None


def _infer_format(output_path: Path | None, fmt_arg: str | None) -> str:
    if fmt_arg:
        return fmt_arg.lower()
    if output_path:
        ext = output_path.suffix.lower().lstrip(".")
        if ext in ("md", "docx", "xlsx"):
            return ext
    return "md"


def _export_final(
    merged_md_text: str,
    pdf_path: Path,
    output_path: Path,
    out_format: str,
    processing_dir: Path | None = None,
) -> bool:
    """Xuất kết quả cuối cùng ra định dạng md / docx / xlsx."""
    output_path.parent.mkdir(parents=True, exist_ok=True)

    if out_format == "md":
        output_path.write_text(merged_md_text, encoding="utf-8")
        return True

    # Chuẩn bị thư mục _processing để tái sử dụng pipeline formatters hiện có
    if processing_dir is None:
        processing_dir = pdf_path.parent / f"{pdf_path.stem}_processing"
    process_dir = processing_dir / "02.process"
    out_dir = processing_dir / "03.output"
    process_dir.mkdir(parents=True, exist_ok=True)
    out_dir.mkdir(parents=True, exist_ok=True)

    source_txt = process_dir / "source.txt"
    if not source_txt.exists():
        source_txt.write_text(str(pdf_path.resolve()), encoding="utf-8")

    merged_md_file = process_dir / "MERGED.md"
    merged_md_file.write_text(merged_md_text, encoding="utf-8")

    if out_format == "xlsx":
        if not _run_script("optional_export_xlsx.py", str(merged_md_file)):
            return False
        generated_xlsx = process_dir / "MERGED.xlsx"
        if generated_xlsx.exists():
            shutil.copy2(generated_xlsx, output_path)
            return True
        return False

    if out_format == "docx":
        if not _run_script("analyze_format.py", str(processing_dir)):
            return False
        if not _run_script("generate_reference.py", str(processing_dir)):
            return False
        if not _run_script("export_docx.py", str(processing_dir)):
            return False
        generated_docx = out_dir / f"{pdf_path.stem}.docx"
        if generated_docx.exists():
            if generated_docx.resolve() != output_path.resolve():
                shutil.copy2(generated_docx, output_path)
            return True
        return False

    return False


def _print_report(
    mode: str,
    total_pages: int,
    fast_count: int,
    ocr_count: int,
    failed_count: int,
    elapsed: float,
    output_path: Path,
    pending_vision_pages: list[int] | None = None,
):
    print("\n" + "=" * 50)
    print(f"Mode: {mode}")
    print(f"Total pages: {total_pages}")
    print(f"Fast extraction: {fast_count} pages")
    print(f"OCR fallback: {ocr_count} pages")
    print(f"Failed pages: {failed_count}")
    print(f"Elapsed: {elapsed:.2f}s")
    print(f"Output: {output_path}")
    if pending_vision_pages:
        print(f"Pending Vision OCR pages: {pending_vision_pages}")
    print("=" * 50)


def run_extract(args) -> int:
    t0 = time.perf_counter()
    pdf_path = Path(args.pdf_path).resolve()
    if not pdf_path.exists():
        print(f"[FAIL] Không tìm thấy file: {pdf_path}", file=sys.stderr)
        return 1

    out_format = _infer_format(Path(args.output) if args.output else None, args.format)
    output_path = (
        Path(args.output).resolve()
        if args.output
        else pdf_path.with_suffix(f".{out_format}")
    )

    processing_dir = pdf_path.parent / f"{pdf_path.stem}_processing"
    process_dir = processing_dir / "02.process"

    # ── MODE: FAITHFUL ───────────────────────────────────────────────────────
    if args.mode == "faithful":
        base_dir = setup_and_render(str(pdf_path), forced_dpi=args.dpi, pages_str=args.pages)
        if base_dir is None:
            return 1

        _run_script("preprocess_images.py", str(base_dir))

        import fitz

        doc = fitz.open(str(pdf_path))
        total_pages = len(doc)
        doc.close()
        target_pages = parse_pages_arg(args.pages, total_pages)

        existing_mds = [
            p for p in target_pages if (process_dir / f"page_{p:03d}.png.md").exists()
        ]
        pending = [p for p in target_pages if p not in existing_mds]

        if not pending:
            merged_path = merge_md(str(base_dir))
            if not merged_path:
                return 1
            merged_text = Path(merged_path).read_text(encoding="utf-8")
            ok = _export_final(merged_text, pdf_path, output_path, out_format, processing_dir)
            elapsed = time.perf_counter() - t0
            _print_report(
                "faithful",
                total_pages,
                0,
                len(target_pages),
                0 if ok else 1,
                elapsed,
                output_path,
            )
            return 0 if ok else 1

        elapsed = time.perf_counter() - t0
        print(
            f"\n[INFO] Đã render {len(target_pages)} ảnh vào {processing_dir / '01.input'}. "
            f"Cần Vision OCR {len(pending)} trang: {pending}"
        )
        print(
            "[NEXT] Đọc ảnh bằng view_file (3-5 trang/batch), lưu vào "
            f"{process_dir}/page_NNN.png.md rồi chạy lại lệnh này để merge & xuất {out_format.upper()}."
        )
        _print_report(
            "faithful",
            total_pages,
            0,
            len(existing_mds),
            0,
            elapsed,
            output_path,
            pending_vision_pages=pending,
        )
        return 0

    # ── MODE: FAST ───────────────────────────────────────────────────────────
    fast_res = fast_extract_pdf(
        pdf_path,
        pages_str=args.pages,
        keep_page_numbers=args.keep_page_numbers,
        use_cache=not args.no_cache,
        workers=args.workers,
    )

    if args.mode == "fast":
        ok = _export_final(
            fast_res["merged_md"],
            pdf_path,
            output_path,
            out_format,
            processing_dir if out_format != "md" else None,
        )
        elapsed = time.perf_counter() - t0
        _print_report(
            "fast",
            fast_res["total_pages"],
            fast_res["processed_pages"],
            0,
            0 if ok else 1,
            elapsed,
            output_path,
        )
        return 0 if ok else 1

    # ── MODE: SMART ──────────────────────────────────────────────────────────
    page_metrics = [
        assess_page_text(
            entry["raw_text"],
            page_num=entry["page"],
            has_full_image=entry["has_full_image"],
        )
        for entry in fast_res["pages"]
    ]
    doc_report = assess_document(page_metrics, [e["raw_text"] for e in fast_res["pages"]])
    ocr_pages = doc_report["ocr_pages"]

    if args.report_json:
        Path(args.report_json).write_text(
            json.dumps(doc_report, ensure_ascii=False, indent=2),
            encoding="utf-8",
        )

    if not ocr_pages:
        ok = _export_final(
            fast_res["merged_md"],
            pdf_path,
            output_path,
            out_format,
            processing_dir if out_format != "md" else None,
        )
        elapsed = time.perf_counter() - t0
        _print_report(
            "smart",
            fast_res["total_pages"],
            fast_res["processed_pages"],
            0,
            0 if ok else 1,
            elapsed,
            output_path,
        )
        return 0 if ok else 1

    # Có một số trang cần OCR fallback -> chuẩn bị checkpoint + chỉ render các trang đó
    process_dir.mkdir(parents=True, exist_ok=True)
    ocr_set = set(ocr_pages)
    fast_count = 0
    ocr_resolved = 0
    pending_vision = []

    # Lưu các trang fast tốt thành checkpoint
    for entry in fast_res["pages"]:
        pnum = entry["page"]
        ckpt = process_dir / f"page_{pnum:03d}.png.md"
        if pnum not in ocr_set:
            ckpt.write_text(entry.get("cleaned_md", entry["md"]), encoding="utf-8")
            fast_count += 1

    # Render CHỈ các trang cần OCR
    pages_csv = ",".join(str(p) for p in ocr_pages)
    setup_and_render(str(pdf_path), forced_dpi=args.dpi, pages_str=pages_csv)
    _run_script("preprocess_images.py", str(processing_dir))

    # Kiểm tra checkpoint đã có hoặc thử OCR cục bộ (Tesseract)
    final_blocks = []
    for entry in fast_res["pages"]:
        pnum = entry["page"]
        ckpt = process_dir / f"page_{pnum:03d}.png.md"
        if pnum not in ocr_set:
            body = entry.get("cleaned_md", entry["md"])
        elif ckpt.exists() and ckpt.read_text(encoding="utf-8").strip():
            body = ckpt.read_text(encoding="utf-8").strip()
            ocr_resolved += 1
        else:
            img_path = processing_dir / "01.input" / f"page_{pnum:03d}.png"
            local_txt = _try_local_tesseract(img_path)
            if local_txt:
                ckpt.write_text(local_txt, encoding="utf-8")
                body = local_txt
                ocr_resolved += 1
            else:
                pending_vision.append(pnum)
                body = f"[OCR_PENDING: page {pnum} — xem {img_path}]"

        final_blocks.append(f"<!-- page: {pnum} -->\n\n{body}".strip())

    merged_text = "\n\n".join(final_blocks).strip() + "\n"

    if pending_vision:
        (process_dir / "ocr_needed.json").write_text(
            json.dumps(
                {
                    "ocr_pages": pending_vision,
                    "reasons": {
                        str(m["page"]): m["reasons"]
                        for m in page_metrics
                        if m["page"] in pending_vision
                    },
                },
                ensure_ascii=False,
                indent=2,
            ),
            encoding="utf-8",
        )

    # Nếu chỉ xuất MD hoặc đã OCR xong hết -> xuất file đầu ra
    if out_format == "md" or not pending_vision:
        ok = _export_final(
            merged_text,
            pdf_path,
            output_path,
            out_format,
            processing_dir,
        )
    else:
        # Lưu tạm MERGED.md để sẵn sàng khi Vision OCR xong
        (process_dir / "MERGED.md").write_text(merged_text, encoding="utf-8")
        ok = True
        print(
            f"\n[INFO] Còn {len(pending_vision)} trang cần Vision OCR trước khi xuất {out_format.upper()}: "
            f"{pending_vision}"
        )

    elapsed = time.perf_counter() - t0
    _print_report(
        "smart",
        fast_res["total_pages"],
        fast_count,
        ocr_resolved,
        0 if ok else 1,
        elapsed,
        output_path,
        pending_vision_pages=pending_vision or None,
    )
    return 0 if ok else 1


def main():
    parser = argparse.ArgumentParser(
        description="Bóc tách PDF đa tầng (fast / smart / faithful)"
    )
    parser.add_argument("pdf_path", help="Đường dẫn file PDF đầu vào")
    parser.add_argument("-o", "--output", default=None, help="Đường dẫn file đầu ra (.md/.docx/.xlsx)")
    parser.add_argument(
        "--mode",
        choices=["fast", "smart", "faithful"],
        default="smart",
        help="Chế độ xử lý: fast | smart (mặc định) | faithful",
    )
    parser.add_argument(
        "--format",
        choices=["md", "docx", "xlsx"],
        default=None,
        help="Định dạng đầu ra (mặc định suy ra từ -o hoặc md)",
    )
    parser.add_argument("--pages", default=None, help="Chỉ xử lý các trang chỉ định (vd: 3,7,12 hoặc 1-5)")
    parser.add_argument("--keep-page-numbers", action="store_true", help="Giữ lại số trang đơn độc")
    parser.add_argument("--no-cache", action="store_true", help="Tắt cache theo hash từng trang")
    parser.add_argument("--workers", type=int, default=0, help="Số tiến trình song song cho fast path")
    parser.add_argument("--dpi", type=int, default=None, help="Override DPI khi render ảnh OCR")
    parser.add_argument("--report-json", default=None, help="Lưu báo cáo chất lượng ra file JSON")
    args = parser.parse_args()

    sys.exit(run_extract(args))


if __name__ == "__main__":
    main()
