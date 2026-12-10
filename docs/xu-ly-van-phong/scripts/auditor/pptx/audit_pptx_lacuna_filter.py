"""Bộ lọc chống khuôn mẫu rác: phát hiện hình bo tròn tùy tiện và bóng đổ lòe loẹt trên từng slide."""
import sys, json
from pptx import Presentation
from pathlib import Path

A = "{http://schemas.openxmlformats.org/drawingml/2006/main}"


def audit_lacuna(pptx_path: Path):
    prs = Presentation(str(pptx_path))
    issues = []
    for si, slide in enumerate(prs.slides, 1):
        for sh in slide.shapes:
            try:
                ast = sh.auto_shape_type
            except (ValueError, NotImplementedError):
                ast = None
            if ast is not None and "ROUND" in str(ast):
                issues.append({"slide": si, "shape": sh.name, "issue": "rounded_corner"})
            if sh._element.find(f".//{A}outerShdw") is not None or sh._element.find(f".//{A}prstShdw") is not None:
                issues.append({"slide": si, "shape": sh.name, "issue": "drop_shadow"})
    return not issues, issues


if __name__ == "__main__":
    ok, detail = audit_lacuna(Path(sys.argv[1]))
    sys.stdout.reconfigure(encoding="utf-8")
    print(json.dumps({"passed": ok, "detail": detail}, ensure_ascii=False, indent=1))
    sys.exit(0 if ok else 1)
