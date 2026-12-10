"""Soi thị giác render thực tế: xuất PNG từng slide (PowerPoint COM, hoặc LibreOffice khi không có COM)."""
import os, sys, json
from pathlib import Path

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
from style_gate import render_pptx


def audit_render_preview(pptx_path: Path, out_dir: Path = Path("preview")):
    files = render_pptx(str(pptx_path), str(out_dir))
    return bool(files), {"out_dir": str(out_dir), "png": files}


if __name__ == "__main__":
    ok, detail = audit_render_preview(Path(sys.argv[1]), Path(sys.argv[2]) if len(sys.argv) > 2 else Path("preview"))
    print(json.dumps({"passed": ok, "detail": detail}, ensure_ascii=False, indent=1))
    sys.exit(0 if ok else 1)
