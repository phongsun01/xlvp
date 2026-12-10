"""Kiểm định vi typographic PPTX: giãn dòng < 1.30x ở đoạn nhiều dòng, từ mồ côi <= 3 ký tự cuối đoạn,
và tỷ lệ khoảng thở (Whitespace) mỗi slide >= 35% (đo trên lưới chiếm chỗ 96x54 ô)."""
import sys, json
from pptx import Presentation
from pathlib import Path

GRID_W, GRID_H = 96, 54


def _whitespace_ratio(slide, sw, sh):
    occ = [[False] * GRID_W for _ in range(GRID_H)]
    for shape in slide.shapes:
        if shape.width is None or shape.height is None:
            continue
        has_ink = shape.has_text_frame and shape.text_frame.text.strip()
        has_ink = has_ink or shape.shape_type in (13, 14) or getattr(shape, "has_chart", False) \
            or getattr(shape, "has_table", False)
        if not has_ink:
            continue
        x0 = max(0, int(shape.left / sw * GRID_W)); x1 = min(GRID_W, int((shape.left + shape.width) / sw * GRID_W) + 1)
        y0 = max(0, int(shape.top / sh * GRID_H)); y1 = min(GRID_H, int((shape.top + shape.height) / sh * GRID_H) + 1)
        for y in range(y0, y1):
            for x in range(x0, x1):
                occ[y][x] = True
    used = sum(sum(r) for r in occ)
    return 1 - used / (GRID_W * GRID_H)


def audit_micro_typography(pptx_path: Path, min_whitespace: float = 0.35, min_line_spacing: float = 1.30):
    prs = Presentation(str(pptx_path))
    issues = []
    for s_idx, slide in enumerate(prs.slides, 1):
        ws = _whitespace_ratio(slide, prs.slide_width, prs.slide_height)
        if ws < min_whitespace and s_idx > 1:
            issues.append({"slide": s_idx, "issue": "low_whitespace", "ratio": round(ws, 3)})
        for shape in slide.shapes:
            if not shape.has_text_frame:
                continue
            for p in shape.text_frame.paragraphs:
                words = p.text.split()
                if words and len(words[-1]) <= 3 and len(words) > 3:
                    issues.append({"slide": s_idx, "issue": "orphan_word", "word": words[-1]})
                ls = p.line_spacing
                if len(p.text) > 60 and isinstance(ls, float) and ls < min_line_spacing:
                    issues.append({"slide": s_idx, "issue": "tight_line_spacing", "value": ls})
    return not issues, issues


if __name__ == "__main__":
    ok, detail = audit_micro_typography(Path(sys.argv[1]))
    sys.stdout.reconfigure(encoding="utf-8")
    print(json.dumps({"passed": ok, "detail": detail}, ensure_ascii=False, indent=1))
    sys.exit(0 if ok else 1)
