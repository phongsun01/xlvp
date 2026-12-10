"""Kiểm định trang in đã render (PDF): đếm trang, phát hiện trang trắng và trang cuối chỉ còn vài dòng rơi."""
import sys, json
from pathlib import Path


def audit_render_pages(pdf_path: Path, min_lines: int = 3):
    import pymupdf as fitz
    pdf = fitz.open(str(pdf_path))
    blank, sparse = [], []
    for i, page in enumerate(pdf, 1):
        lines = [ln for ln in page.get_text("text").splitlines() if ln.strip()]
        has_media = bool(page.get_images()) or bool(page.get_drawings())
        if not lines and not has_media:
            blank.append(i)
        elif i == len(pdf) > 1 and 0 < len(lines) < min_lines and not has_media:
            sparse.append(i)
    return not blank and not sparse, {"pages": len(pdf), "blank_pages": blank, "sparse_last_page": sparse}


if __name__ == "__main__":
    ok, detail = audit_render_pages(Path(sys.argv[1]))
    print(json.dumps({"passed": ok, "detail": detail}, ensure_ascii=False, indent=1))
    sys.exit(0 if ok else 1)
