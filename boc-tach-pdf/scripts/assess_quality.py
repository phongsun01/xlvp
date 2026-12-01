"""
assess_quality.py — Đánh giá chất lượng text layer của PDF theo từng trang và toàn tài liệu.
Dùng cho chế độ `smart` để quyết định trang nào dùng fast extraction, trang nào cần OCR fallback.

Usage:
    python assess_quality.py <pdf_path> [--pages 1,3,5-8] [--json]
"""
import argparse
import json
import re
import sys
import unicodedata
from collections import Counter
from pathlib import Path

VIETNAMESE_DIACRITICS = set(
    "àáảãạăằắẳẵặâầấẩẫậèéẻẽẹêềếểễệìíỉĩị"
    "òóỏõọôồốổỗộơờớởỡợùúủũụưừứửữựỳýỷỹỵđ"
    "ÀÁẢÃẠĂẰẮẲẴẶÂẦẤẨẪẬÈÉẺẼẸÊỀẾỂỄỆÌÍỈĨỊ"
    "ÒÓỎÕỌÔỒỐỔỖỘƠỜỚỞỠỢÙÚỦŨỤƯỪỨỬỮỰỲÝỶỸỴĐ"
)

# Ký tự hợp lệ phổ biến trong văn bản tiếng Việt / tiếng Anh / kỹ thuật
READABLE_PUNCT = set(".,;:!?()[]{}\"'`-–—/\\@#$%&*+=<>|~^°²³×÷…“”‘’•·\t\n\r ")


def _is_garbled_char(ch: str) -> bool:
    """Kiểm tra ký tự lỗi mã hóa / control / private-use."""
    if ch == "\ufffd":
        return True
    cat = unicodedata.category(ch)
    if cat in ("Cc", "Cs", "Co", "Cn") and ch not in ("\n", "\r", "\t"):
        return True
    return False


def assess_page_text(
    text: str,
    page_num: int = 1,
    has_full_image: bool = False,
) -> dict:
    """Đánh giá chất lượng text của một trang.

    Returns:
        dict chứa các chỉ số chất lượng, `score` (0.0-1.0), `status` ('good'|'ocr_needed'),
        và `reasons` (danh sách lý do nếu cần OCR).
    """
    normalized = unicodedata.normalize("NFC", text or "")
    stripped = normalized.strip()
    non_ws = [c for c in stripped if not c.isspace()]
    total_chars = len(non_ws)

    words = re.findall(r"\S+", stripped)
    word_count = len(words)

    if total_chars == 0 or word_count < 5:
        return {
            "page": page_num,
            "total_chars": total_chars,
            "word_count": word_count,
            "readable_ratio": 0.0,
            "garbled_ratio": 0.0,
            "broken_line_ratio": 0.0,
            "vietnamese_diacritic_ratio": 0.0,
            "is_empty": True,
            "has_full_image": has_full_image,
            "score": 0.0,
            "status": "ocr_needed",
            "reasons": ["empty_or_sparse"],
        }

    readable_count = 0
    garbled_count = 0
    alpha_count = 0
    vn_diacritic_count = 0

    for ch in non_ws:
        if _is_garbled_char(ch):
            garbled_count += 1
        elif ch.isalnum() or ch in READABLE_PUNCT:
            readable_count += 1
        if ch.isalpha():
            alpha_count += 1
            if ch in VIETNAMESE_DIACRITICS:
                vn_diacritic_count += 1

    # Phát hiện dấu hỏi '?' bị chèn giữa chữ cái (lỗi font/encoding phổ biến)
    mid_word_qmarks = len(re.findall(r"[A-Za-zÀ-ỹ]\?[A-Za-zÀ-ỹ]", stripped))
    garbled_count += mid_word_qmarks

    readable_ratio = readable_count / total_chars
    garbled_ratio = garbled_count / total_chars
    vn_ratio = (vn_diacritic_count / alpha_count) if alpha_count > 0 else 0.0

    # Đánh giá tỷ lệ dòng bị ngắt bất thường
    lines = [ln.strip() for ln in stripped.splitlines() if ln.strip()]
    broken_lines = 0
    if len(lines) >= 3:
        for ln in lines[:-1]:
            if len(ln) < 25 and not re.match(r"^(?:#{1,6}\s|[-*•]|\d+[.)]|[|])", ln):
                if ln[-1] not in ".!?:;…\"”')":
                    broken_lines += 1
    broken_line_ratio = (broken_lines / len(lines)) if lines else 0.0

    reasons = []
    score = 1.0

    if word_count < 15 and has_full_image:
        reasons.append("sparse_text_with_image")
        score -= 0.6
    elif word_count < 12:
        reasons.append("very_few_words")
        score -= 0.35

    if readable_ratio < 0.85:
        reasons.append("low_readable_ratio")
        score -= 0.45

    if garbled_ratio > 0.02:
        reasons.append("high_garbled_ratio")
        score -= min(0.6, garbled_ratio * 10)

    if broken_line_ratio > 0.65 and word_count > 20:
        reasons.append("excessive_broken_lines")
        score -= 0.25

    score = max(0.0, min(1.0, round(score, 3)))
    status = "good" if (score >= 0.6 and not (has_full_image and word_count < 15)) else "ocr_needed"

    return {
        "page": page_num,
        "total_chars": total_chars,
        "word_count": word_count,
        "readable_ratio": round(readable_ratio, 3),
        "garbled_ratio": round(garbled_ratio, 3),
        "broken_line_ratio": round(broken_line_ratio, 3),
        "vietnamese_diacritic_ratio": round(vn_ratio, 3),
        "is_empty": False,
        "has_full_image": has_full_image,
        "score": score,
        "status": status,
        "reasons": reasons,
    }


def _detect_header_footer_repetition(pages_text: list[str]) -> float:
    """Ước lượng mức độ lặp lại của dòng đầu/cuối trang (header/footer)."""
    if len(pages_text) < 3:
        return 0.0
    edge_lines = []
    for txt in pages_text:
        lines = [ln.strip() for ln in (txt or "").splitlines() if ln.strip()]
        if not lines:
            continue
        first = re.sub(r"\d+", "#", lines[0])
        last = re.sub(r"\d+", "#", lines[-1])
        edge_lines.append(first)
        if len(lines) > 1:
            edge_lines.append(last)
    if not edge_lines:
        return 0.0
    counts = Counter(edge_lines)
    repeated = sum(c for c in counts.values() if c >= max(3, len(pages_text) * 0.4))
    return round(min(1.0, repeated / (len(pages_text) * 2)), 3)


def assess_document(page_metrics: list[dict], pages_text: list[str] | None = None) -> dict:
    """Tổng hợp báo cáo chất lượng toàn tài liệu."""
    total = len(page_metrics)
    if total == 0:
        return {
            "total_pages": 0,
            "good_pages": [],
            "ocr_pages": [],
            "empty_pages": [],
            "avg_words_per_page": 0.0,
            "empty_page_ratio": 0.0,
            "header_footer_repetition": 0.0,
            "recommended_mode": "faithful",
        }

    good_pages = [m["page"] for m in page_metrics if m["status"] == "good"]
    ocr_pages = [m["page"] for m in page_metrics if m["status"] != "good"]
    empty_pages = [m["page"] for m in page_metrics if m["is_empty"]]

    avg_words = sum(m["word_count"] for m in page_metrics) / total
    empty_ratio = len(empty_pages) / total
    ocr_ratio = len(ocr_pages) / total
    hf_rep = _detect_header_footer_repetition(pages_text) if pages_text else 0.0

    if ocr_ratio == 0:
        recommended = "fast"
    elif ocr_ratio <= 0.6:
        recommended = "smart"
    else:
        recommended = "faithful"

    return {
        "total_pages": total,
        "good_pages": good_pages,
        "ocr_pages": ocr_pages,
        "empty_pages": empty_pages,
        "avg_words_per_page": round(avg_words, 1),
        "empty_page_ratio": round(empty_ratio, 3),
        "header_footer_repetition": hf_rep,
        "recommended_mode": recommended,
        "pages": page_metrics,
    }


def parse_pages_arg(pages_str: str | None, total_pages: int) -> list[int]:
    """Parse chuỗi trang dạng '1,3,5-8' thành danh sách số trang 1-based."""
    if not pages_str:
        return list(range(1, total_pages + 1))
    result = set()
    for part in pages_str.split(","):
        part = part.strip()
        if not part:
            continue
        if "-" in part:
            a, b = part.split("-", 1)
            start = max(1, int(a.strip()))
            end = min(total_pages, int(b.strip()))
            result.update(range(start, end + 1))
        else:
            p = int(part)
            if 1 <= p <= total_pages:
                result.add(p)
    return sorted(result)


def assess_pdf(pdf_path: str, pages_str: str | None = None) -> dict:
    """Đọc PDF bằng PyMuPDF và đánh giá chất lượng text layer."""
    import fitz

    doc = fitz.open(str(pdf_path))
    total_pages = len(doc)
    selected = parse_pages_arg(pages_str, total_pages)

    metrics = []
    texts = []
    for pnum in selected:
        page = doc.load_page(pnum - 1)
        txt = page.get_text("text")
        rect = page.rect
        page_area = max(1.0, rect.width * rect.height)
        has_full_image = False
        for img in page.get_images(full=True):
            try:
                bbox = page.get_image_bbox(img)
                if (bbox.width * bbox.height) / page_area > 0.5:
                    has_full_image = True
                    break
            except Exception:
                continue
        metrics.append(assess_page_text(txt, page_num=pnum, has_full_image=has_full_image))
        texts.append(txt)

    doc.close()
    return assess_document(metrics, texts)


def main():
    parser = argparse.ArgumentParser(description="Đánh giá chất lượng text layer của PDF")
    parser.add_argument("pdf_path", help="Đường dẫn file PDF")
    parser.add_argument("--pages", default=None, help="Danh sách trang (vd: 1,3,5-8)")
    parser.add_argument("--json", action="store_true", help="Xuất kết quả dạng JSON")
    args = parser.parse_args()

    if not Path(args.pdf_path).exists():
        print(f"[FAIL] Không tìm thấy file: {args.pdf_path}", file=sys.stderr)
        sys.exit(1)

    report = assess_pdf(args.pdf_path, args.pages)
    if args.json:
        print(json.dumps(report, ensure_ascii=False, indent=2))
        return

    print(f"File: {args.pdf_path}")
    print(f"Total pages assessed: {report['total_pages']}")
    print(f"Good text layer: {len(report['good_pages'])} pages")
    print(f"OCR needed: {len(report['ocr_pages'])} pages {report['ocr_pages'] or ''}")
    print(f"Avg words/page: {report['avg_words_per_page']}")
    print(f"Empty page ratio: {report['empty_page_ratio']}")
    print(f"Header/footer repetition: {report['header_footer_repetition']}")
    print(f"Recommended mode: {report['recommended_mode']}")


if __name__ == "__main__":
    main()
