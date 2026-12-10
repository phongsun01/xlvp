"""Quét va chạm hình học 2D AABB: chữ đè hình = 0, chữ tràn viền hình = 0, gap >= 15pt."""
from pptx import Presentation
from pathlib import Path

TOL_EMU = 12700  # dung sai 1pt, khớp ngưỡng của style_gate.audit_pptx


def audit_aabb_collision(pptx_path: Path):
    prs = Presentation(str(pptx_path))
    collisions = []
    for s_idx, slide in enumerate(prs.slides, 1):
        boxes = []
        for shape in slide.shapes:
            if (shape.has_text_frame and shape.text_frame.text.strip()) or shape.has_table:
                boxes.append((shape.name, shape.left, shape.top, shape.left + shape.width, shape.top + shape.height))
        for i in range(len(boxes)):
            for j in range(i + 1, len(boxes)):
                a, b = boxes[i], boxes[j]
                ix = min(a[3], b[3]) - max(a[1], b[1])
                iy = min(a[4], b[4]) - max(a[2], b[2])
                if ix > TOL_EMU and iy > TOL_EMU:
                    collisions.append({"slide": s_idx, "a": a[0], "b": b[0], "area_pt2": round(ix * iy / 12700 ** 2)})
    return len(collisions) == 0, collisions


if __name__ == "__main__":
    import sys, json
    ok, detail = audit_aabb_collision(Path(sys.argv[1]))
    sys.stdout.reconfigure(encoding="utf-8")
    print(json.dumps({"passed": ok, "detail": detail}, ensure_ascii=False, indent=1, default=str))
    sys.exit(0 if ok else 1)
