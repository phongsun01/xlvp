"""Quét tràn chữ: đo chiều cao chữ cần thiết bằng font metrics thật so với khung chứa, cấm tràn khung.
Dùng chung động cơ đo của style_gate.audit_pptx để kết quả hai nơi luôn khớp nhau."""
import os, sys, json
from pathlib import Path

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
from style_gate import audit_pptx


def audit_bound_overflow(pptx_path: Path):
    li = audit_pptx(str(pptx_path))["layout_integrity"]
    return li["text_overflow"] == 0, {"text_overflow": li["text_overflow"], "examples": li["overflow_examples"]}


if __name__ == "__main__":
    ok, detail = audit_bound_overflow(Path(sys.argv[1]))
    sys.stdout.reconfigure(encoding="utf-8")
    print(json.dumps({"passed": ok, "detail": detail}, ensure_ascii=False, indent=1))
    sys.exit(0 if ok else 1)
