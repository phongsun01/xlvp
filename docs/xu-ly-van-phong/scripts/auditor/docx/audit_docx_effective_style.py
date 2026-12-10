"""Đo lường thuộc tính style hiệu lực sau chuỗi kế thừa docDefaults -> styles.xml -> pPr.
Kiểm lề trang in và font/cỡ chữ Normal theo NĐ 30 (mode=nd30) hoặc khung doanh nghiệp (mode=corporate)."""
import sys, json
from docx import Document
from pathlib import Path

ND30_MARGINS = {"top": (20, 25.5), "bottom": (20, 25.5), "left": (30, 35.5), "right": (15, 20.5)}
W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"


def _doc_defaults(doc):
    """Font/cỡ chữ mặc định trong w:docDefaults (dùng khi style Normal không khai báo)."""
    rpr = doc.styles.element.find(f"{W}docDefaults/{W}rPrDefault/{W}rPr")
    font, size = None, None
    if rpr is not None:
        rf = rpr.find(f"{W}rFonts")
        if rf is not None:
            font = rf.get(f"{W}ascii") or rf.get(f"{W}hAnsi")
        sz = rpr.find(f"{W}sz")
        if sz is not None:
            size = int(sz.get(f"{W}val")) / 2
    return font, size


def audit_effective_style(docx_path: Path, mode: str = "nd30"):
    doc = Document(str(docx_path))
    normal = doc.styles["Normal"]
    d_font, d_size = _doc_defaults(doc)
    font = normal.font.name or d_font
    size = normal.font.size.pt if normal.font.size else d_size
    issues, sections = [], []
    for i, s in enumerate(doc.sections, 1):
        m = {k: round(getattr(s, k + "_margin").mm, 1) for k in ND30_MARGINS}
        sections.append(m)
        if mode == "nd30":
            for k, (lo, hi) in ND30_MARGINS.items():
                if not lo <= m[k] <= hi:
                    issues.append(f"Section {i}: lề {k} {m[k]}mm ngoài khoảng NĐ 30 {lo}-{hi}mm")
        elif m["left"] < 25 or min(m["top"], m["bottom"], m["right"]) < 15:
            issues.append(f"Section {i}: lề an toàn nhỏ ({m})")
    if mode == "nd30":
        if font and font != "Times New Roman":
            issues.append(f"Font Normal là '{font}', NĐ 30 yêu cầu Times New Roman")
        if size and not 13 <= size <= 14:
            issues.append(f"Cỡ chữ Normal {size}pt, NĐ 30 yêu cầu 13-14pt")
    return not issues, {"font": font, "size_pt": size, "margins_mm": sections, "issues": issues}


if __name__ == "__main__":
    ok, detail = audit_effective_style(Path(sys.argv[1]), sys.argv[2] if len(sys.argv) > 2 else "nd30")
    sys.stdout.reconfigure(encoding="utf-8")
    print(json.dumps({"passed": ok, "detail": detail}, ensure_ascii=False, indent=1))
    sys.exit(0 if ok else 1)
