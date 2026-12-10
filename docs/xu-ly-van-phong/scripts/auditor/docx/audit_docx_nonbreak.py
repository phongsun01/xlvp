"""Kiểm tra rách số: phát hiện ngắt dòng giữa con số và ký hiệu đơn vị/tiền tệ."""
import re
from docx import Document
from pathlib import Path

def audit_non_breaking(docx_path: Path):
    doc = Document(str(docx_path))
    bad_breaks = 0
    pattern = re.compile(r'\d+\s+(VNĐ|đồng|USD|tỷ|triệu|%)')
    for p in doc.paragraphs:
        if pattern.search(p.text):
            # Check if space is non-breaking
            for match in pattern.finditer(p.text):
                matched_str = match.group(0)
                if "\u00a0" not in matched_str and "\u202f" not in matched_str:
                    bad_breaks += 1
    return bad_breaks == 0, f"Found {bad_breaks} breakable numbers"


if __name__ == "__main__":
    import sys, json
    ok, detail = audit_non_breaking(Path(sys.argv[1]))
    sys.stdout.reconfigure(encoding="utf-8")
    print(json.dumps({"passed": ok, "detail": detail}, ensure_ascii=False, indent=1, default=str))
    sys.exit(0 if ok else 1)
