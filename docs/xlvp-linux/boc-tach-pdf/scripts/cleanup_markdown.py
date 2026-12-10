"""
cleanup_markdown.py — Làm sạch Markdown sau khi bóc tách nhanh hoặc OCR:
- Chuẩn hóa Unicode NFC cho tiếng Việt
- Xóa header/footer lặp lại giữa các trang
- Xóa số trang đơn độc (tùy chọn giữ lại với --keep-page-numbers)
- Ghép các dòng bị ngắt giữa câu
- Chuẩn hóa khoảng trắng và dấu câu tiếng Việt

Usage:
    python cleanup_markdown.py <input.md> [-o output.md] [--keep-page-numbers]
"""
import argparse
import re
import sys
import unicodedata
from collections import Counter
from pathlib import Path

_PAGE_NUM_RE = re.compile(
    r"^\s*(?:[-–—]?\s*\d{1,4}\s*[-–—]?|[Tt]rang\s+\d{1,4}(?:\s*/\s*\d{1,4})?)\s*$"
)
_BLOCK_PREFIX_RE = re.compile(
    r"^\s*(?:#{1,6}\s|[-*•]\s|\d+[.)]\s|[a-zA-Z]\)\s|\||>|<!--|---|===|\*\*\*|```|<center|<div)"
)
_SENTENCE_END_RE = re.compile(r"[.!?:;…\"”')\]\}]$")


def _normalize_edge_key(line: str) -> str:
    """Chuẩn hóa dòng đầu/cuối trang để phát hiện header/footer lặp lại."""
    s = re.sub(r"\d+", "#", line.strip())
    s = re.sub(r"\s+", " ", s)
    return s.lower()


def detect_repeated_headers_footers(pages_md: list[str]) -> set[str]:
    """Tìm các dòng header/footer lặp lại ở đầu hoặc cuối nhiều trang."""
    if len(pages_md) < 3:
        return set()

    threshold = max(3, int(len(pages_md) * 0.4 + 0.5))
    top_counts: Counter[str] = Counter()
    bottom_counts: Counter[str] = Counter()

    for page_text in pages_md:
        lines = [ln.strip() for ln in page_text.splitlines() if ln.strip()]
        lines = [ln for ln in lines if not ln.startswith("<!--")]
        if not lines:
            continue
        for ln in lines[:2]:
            if not _BLOCK_PREFIX_RE.match(ln) and len(ln) <= 120:
                top_counts[_normalize_edge_key(ln)] += 1
        for ln in lines[-2:]:
            if not _BLOCK_PREFIX_RE.match(ln) and len(ln) <= 120:
                bottom_counts[_normalize_edge_key(ln)] += 1

    repeated = {k for k, v in top_counts.items() if v >= threshold}
    repeated |= {k for k, v in bottom_counts.items() if v >= threshold}
    # Không xóa dòng quá ngắn dạng "#" (số trang xử lý riêng)
    repeated.discard("#")
    return repeated


def _strip_page_edges(
    page_text: str,
    repeated_keys: set[str],
    keep_page_numbers: bool,
) -> str:
    """Xóa header/footer lặp lại và số trang đơn độc ở đầu/cuối trang."""
    lines = page_text.splitlines()

    def should_drop_edge(line: str) -> bool:
        s = line.strip()
        if not s:
            return False
        if not keep_page_numbers and _PAGE_NUM_RE.match(s):
            return True
        if repeated_keys and _normalize_edge_key(s) in repeated_keys:
            return True
        return False

    # Lọc tối đa 2 dòng không rỗng ở đầu trang
    cleaned_top = []
    checked = 0
    for ln in lines:
        if checked < 2 and ln.strip() and not ln.strip().startswith("<!--"):
            checked += 1
            if should_drop_edge(ln):
                continue
        cleaned_top.append(ln)

    # Lọc tối đa 2 dòng không rỗng ở cuối trang
    checked = 0
    idx = len(cleaned_top) - 1
    drop_indices = set()
    while idx >= 0 and checked < 2:
        ln = cleaned_top[idx]
        if ln.strip() and not ln.strip().startswith("<!--"):
            checked += 1
            if should_drop_edge(ln):
                drop_indices.add(idx)
        idx -= 1

    result_lines = [ln for i, ln in enumerate(cleaned_top) if i not in drop_indices]
    return "\n".join(result_lines)


def unwrap_paragraph_lines(text: str) -> str:
    """Ghép các dòng bị ngắt giữa câu thành đoạn văn liên tục."""
    lines = text.splitlines()
    out: list[str] = []
    i = 0
    while i < len(lines):
        curr = lines[i]
        stripped = curr.strip()

        if not stripped:
            out.append("")
            i += 1
            continue

        # Giữ nguyên block đặc biệt (heading, list, table, comment, hr)
        if _BLOCK_PREFIX_RE.match(stripped):
            out.append(curr)
            i += 1
            continue

        # Gom các dòng thuộc cùng một đoạn văn
        buf = stripped
        while i + 1 < len(lines):
            nxt = lines[i + 1].strip()
            if not nxt or _BLOCK_PREFIX_RE.match(nxt):
                break
            if _SENTENCE_END_RE.search(buf):
                break
            # Nếu dòng hiện tại kết thúc bằng dấu gạch nối từ (tiếng Anh/Việt)
            if buf.endswith("-") and not buf.endswith(" -"):
                buf = buf[:-1] + nxt
            else:
                buf = buf + " " + nxt
            i += 1

        out.append(buf)
        i += 1

    return "\n".join(out)


def normalize_vietnamese_spacing(text: str) -> str:
    """Chuẩn hóa Unicode NFC, khoảng trắng và dấu câu tiếng Việt."""
    text = unicodedata.normalize("NFC", text).replace("\u00a0", " ")
    lines = []
    for ln in text.splitlines():
        stripped = ln.strip()
        # Không đụng vào bảng markdown hoặc HTML comment
        if stripped.startswith("|") or stripped.startswith("<!--") or stripped.startswith("```"):
            lines.append(ln)
            continue
        # Thu gọn nhiều khoảng trắng liên tiếp (giữ nguyên thụt đầu dòng nếu có)
        leading = ln[: len(ln) - len(ln.lstrip(" "))]
        body = re.sub(r"[ \t]{2,}", " ", ln.lstrip(" "))
        # Xóa khoảng trắng thừa trước dấu câu
        body = re.sub(r"\s+([,.;:?!])", r"\1", body)
        # Thêm khoảng trắng sau dấu phẩy/chấm phẩy nếu dính chữ (tránh số thập phân 1,5)
        body = re.sub(r"([,;])([^\s\d\"”')\]])", r"\1 \2", body)
        lines.append(leading + body)

    joined = "\n".join(lines)
    joined = re.sub(r"\n{3,}", "\n\n", joined)
    return joined.strip()


def clean_page_markdown(
    page_text: str,
    repeated_keys: set[str] | None = None,
    keep_page_numbers: bool = False,
    unwrap_lines: bool = True,
) -> str:
    """Làm sạch nội dung Markdown của một trang."""
    text = unicodedata.normalize("NFC", page_text or "")
    text = _strip_page_edges(text, repeated_keys or set(), keep_page_numbers)
    if unwrap_lines:
        text = unwrap_paragraph_lines(text)
    text = normalize_vietnamese_spacing(text)
    return text


def clean_pages(
    pages_md: list[str],
    keep_page_numbers: bool = False,
    unwrap_lines: bool = True,
    remove_headers_footers: bool = True,
) -> list[str]:
    """Làm sạch danh sách các trang Markdown (phát hiện header/footer lặp lại chéo trang)."""
    repeated = detect_repeated_headers_footers(pages_md) if remove_headers_footers else set()
    return [
        clean_page_markdown(
            p,
            repeated_keys=repeated,
            keep_page_numbers=keep_page_numbers,
            unwrap_lines=unwrap_lines,
        )
        for p in pages_md
    ]


def clean_merged_markdown(
    md_text: str,
    keep_page_numbers: bool = False,
    unwrap_lines: bool = True,
    remove_headers_footers: bool = True,
) -> str:
    """Làm sạch file Markdown đã merge có <!-- page: N -->."""
    parts = re.split(r"(<!--\s*page:\s*\d+\s*-->)", md_text)
    if len(parts) == 1:
        return clean_page_markdown(
            md_text,
            keep_page_numbers=keep_page_numbers,
            unwrap_lines=unwrap_lines,
        )

    markers = []
    bodies = []
    prefix = parts[0].strip()
    for idx in range(1, len(parts), 2):
        markers.append(parts[idx])
        bodies.append(parts[idx + 1] if idx + 1 < len(parts) else "")

    cleaned_bodies = clean_pages(
        bodies,
        keep_page_numbers=keep_page_numbers,
        unwrap_lines=unwrap_lines,
        remove_headers_footers=remove_headers_footers,
    )

    chunks = []
    if prefix:
        chunks.append(normalize_vietnamese_spacing(prefix))
    for marker, body in zip(markers, cleaned_bodies):
        chunks.append(marker)
        if body:
            chunks.append(body)

    return "\n\n".join(chunks).strip() + "\n"


def main():
    parser = argparse.ArgumentParser(description="Làm sạch Markdown trích xuất từ PDF")
    parser.add_argument("input_md", help="File Markdown đầu vào")
    parser.add_argument("-o", "--output", default=None, help="File Markdown đầu ra (mặc định ghi đè)")
    parser.add_argument("--keep-page-numbers", action="store_true", help="Giữ lại số trang đơn độc")
    parser.add_argument("--no-unwrap", action="store_true", help="Không ghép dòng ngắt giữa câu")
    parser.add_argument("--keep-headers", action="store_true", help="Không xóa header/footer lặp lại")
    args = parser.parse_args()

    in_path = Path(args.input_md)
    if not in_path.exists():
        print(f"[FAIL] Không tìm thấy file: {in_path}", file=sys.stderr)
        sys.exit(1)

    raw = in_path.read_text(encoding="utf-8")
    cleaned = clean_merged_markdown(
        raw,
        keep_page_numbers=args.keep_page_numbers,
        unwrap_lines=not args.no_unwrap,
        remove_headers_footers=not args.keep_headers,
    )

    out_path = Path(args.output) if args.output else in_path
    out_path.write_text(cleaned, encoding="utf-8")
    print(f"[OK] Đã làm sạch Markdown: {out_path}")


if __name__ == "__main__":
    main()
