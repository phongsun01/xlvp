#!/usr/bin/env python3
"""
qa_linux.py — Kiểm định chất lượng (QA) đa nền tảng (Linux / Windows fallback khi không có OfficeCLI).

Chức năng:
- DOCX:
  1. Chạy scripts/vietnamese_office_linter.py (--mode nd30 | corporate)
  2. Kiểm tra em dash (—) và ký tự tiếng Việt chưa chuẩn hóa Unicode NFC
  3. (Tùy chọn --render) Chuyển sang PDF bằng LibreOffice (soffice) và render ảnh PNG (pdftoppm/PyMuPDF) để kiểm tra bằng mắt
- XLSX:
  1. Quét các ô lỗi công thức (#REF!, #DIV/0!, #VALUE!, #NAME?, #N/A, #NUM!) bằng openpyxl
- PPTX:
  1. (Tùy chọn --render) Chuyển sang PDF qua LibreOffice và render ảnh PNG từng slide

Usage:
    python scripts/qa_linux.py <file> [--mode nd30|corporate] [--strict] [--render] [--out-dir <dir>]
"""
import argparse
import shutil
import subprocess
import sys
import unicodedata
from pathlib import Path

SCRIPT_DIR = Path(__file__).resolve().parent
EXCEL_ERRORS = ("#REF!", "#DIV/0!", "#VALUE!", "#NAME?", "#N/A", "#NUM!")


def qa_docx(file_path: Path, mode: str, strict: bool) -> list[str]:
    issues: list[str] = []
    linter = SCRIPT_DIR / "vietnamese_office_linter.py"
    if linter.exists():
        cmd = [sys.executable, str(linter), str(file_path), "--mode", mode]
        if strict:
            cmd.append("--strict")
        res = subprocess.run(cmd, capture_output=True, text=True, encoding="utf-8", errors="replace")
        if res.stdout:
            print(res.stdout.rstrip())
        if res.stderr:
            print(res.stderr.rstrip(), file=sys.stderr)
        if res.returncode != 0:
            issues.append("vietnamese_office_linter phát hiện lỗi BLOCKER.")

    # Kiểm tra em dash và Unicode NFC
    try:
        from docx import Document

        doc = Document(str(file_path))
        em_dash_count = 0
        non_nfc_count = 0

        def _scan_text(txt: str):
            nonlocal em_dash_count, non_nfc_count
            if "—" in txt:
                em_dash_count += txt.count("—")
            if txt and unicodedata.normalize("NFC", txt) != txt:
                non_nfc_count += 1

        for p in doc.paragraphs:
            _scan_text(p.text)
        for tbl in doc.tables:
            for row in tbl.rows:
                for cell in row.cells:
                    _scan_text(cell.text)

        if em_dash_count > 0:
            issues.append(f"Phát hiện {em_dash_count} dấu em dash '—' (cần thay bằng ' - ' hoặc từ nối).")
        if non_nfc_count > 0:
            issues.append(f"Phát hiện {non_nfc_count} đoạn/ô chưa chuẩn hóa Unicode NFC.")
        if em_dash_count == 0 and non_nfc_count == 0:
            print("[OK] Không có em dash '—'; toàn bộ văn bản đạt chuẩn Unicode NFC.")
    except ImportError:
        print("[WARN] Chưa cài python-docx — bỏ qua kiểm tra em dash & NFC.")

    return issues


def qa_xlsx(file_path: Path) -> list[str]:
    issues: list[str] = []
    try:
        import openpyxl

        wb = openpyxl.load_workbook(str(file_path), data_only=True)
        for sheet_name in wb.sheetnames:
            ws = wb[sheet_name]
            for row in ws.iter_rows(values_only=False):
                for cell in row:
                    val = cell.value
                    if isinstance(val, str) and any(err in val for err in EXCEL_ERRORS):
                        issues.append(f"Lỗi công thức tại {sheet_name}!{cell.coordinate}: {val}")
        wb.close()
        if not issues:
            print("[OK] Không phát hiện lỗi công thức (#REF!, #DIV/0!, #VALUE!, #NAME?...) trong XLSX.")
    except ImportError:
        issues.append("Thiếu thư viện openpyxl để kiểm tra XLSX.")
    return issues


def render_visual_preview(file_path: Path, out_dir: Path) -> list[Path]:
    soffice = shutil.which("soffice") or shutil.which("libreoffice")
    if not soffice:
        print("[WARN] Không tìm thấy LibreOffice (soffice) — bỏ qua render PDF/PNG.")
        return []

    out_dir.mkdir(parents=True, exist_ok=True)
    res = subprocess.run(
        [soffice, "--headless", "--convert-to", "pdf", "--outdir", str(out_dir), str(file_path)],
        capture_output=True,
        text=True,
        encoding="utf-8",
        errors="replace",
    )
    pdf_path = out_dir / f"{file_path.stem}.pdf"
    if res.returncode != 0 or not pdf_path.exists():
        print(f"[WARN] LibreOffice convert PDF thất bại: {res.stderr.strip()}")
        return []

    print(f"[OK] Đã xuất PDF preview: {pdf_path}")
    images: list[Path] = []
    pdftoppm = shutil.which("pdftoppm")
    if pdftoppm:
        prefix = out_dir / f"{file_path.stem}_page"
        subprocess.run(
            [pdftoppm, "-png", "-r", "150", str(pdf_path), str(prefix)],
            capture_output=True,
            text=True,
        )
        images = sorted(out_dir.glob(f"{file_path.stem}_page-*.png"))
    else:
        try:
            import fitz

            doc = fitz.open(str(pdf_path))
            for i, page in enumerate(doc, 1):
                pix = page.get_pixmap(dpi=150)
                img_p = out_dir / f"{file_path.stem}_page-{i:03d}.png"
                pix.save(str(img_p))
                images.append(img_p)
            doc.close()
        except ImportError:
            print("[WARN] Không có pdftoppm hoặc PyMuPDF để render PNG từ PDF.")

    if images:
        print(f"[OK] Đã render {len(images)} ảnh PNG tại: {out_dir}")
    return images


def main():
    parser = argparse.ArgumentParser(description="QA đa nền tảng (Linux/Windows fallback) cho DOCX/XLSX/PPTX")
    parser.add_argument("file", help="Đường dẫn file cần kiểm tra (.docx / .xlsx / .pptx)")
    parser.add_argument("--mode", choices=["nd30", "corporate"], default="nd30", help="Chế độ linter DOCX")
    parser.add_argument("--strict", action="store_true", help="Chặn cả cảnh báo")
    parser.add_argument("--render", action="store_true", help="Render PDF + PNG qua LibreOffice để kiểm tra thị giác")
    parser.add_argument("--out-dir", default=None, help="Thư mục lưu file preview PDF/PNG")
    args = parser.parse_args()

    file_path = Path(args.file).resolve()
    if not file_path.exists():
        print(f"[FAIL] Không tìm thấy file: {file_path}", file=sys.stderr)
        sys.exit(1)

    ext = file_path.suffix.lower()
    issues: list[str] = []
    if ext == ".docx":
        issues.extend(qa_docx(file_path, args.mode, args.strict))
    elif ext == ".xlsx":
        issues.extend(qa_xlsx(file_path))
    elif ext == ".pptx":
        print("[INFO] PPTX: kiểm tra trực quan qua --render LibreOffice PDF/PNG.")
    else:
        print(f"[WARN] Định dạng chưa hỗ trợ QA tự động: {ext}")

    if args.render:
        out_dir = Path(args.out_dir).resolve() if args.out_dir else file_path.parent / f"{file_path.stem}_qa_preview"
        render_visual_preview(file_path, out_dir)

    if issues:
        print("\n[FAIL] Phát hiện vấn đề QA:")
        for item in issues:
            print(f"  - {item}")
        sys.exit(1)

    print("\n[PASS] QA hoàn tất, không phát hiện lỗi.")


if __name__ == "__main__":
    main()
