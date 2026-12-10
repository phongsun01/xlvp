"""Kiểm tra phình cột STT: đo độ rộng cột A, cảnh báo nếu cột STT bị kéo phình > 12.0."""
import openpyxl
from pathlib import Path

def audit_stt_column(xlsx_path: Path):
    wb = openpyxl.load_workbook(str(xlsx_path))
    inflated = []
    for sheet in wb.sheetnames:
        ws = wb[sheet]
        w = ws.column_dimensions['A'].width
        if w and w > 12.0:
            inflated.append((sheet, w))
    return len(inflated) == 0, inflated


if __name__ == "__main__":
    import sys, json
    ok, detail = audit_stt_column(Path(sys.argv[1]))
    sys.stdout.reconfigure(encoding="utf-8")
    print(json.dumps({"passed": ok, "detail": detail}, ensure_ascii=False, indent=1, default=str))
    sys.exit(0 if ok else 1)
