"""Kiểm tra luật trộn ô: quét merged_cells, cấm merge trong vùng thân bảng dữ liệu."""
import openpyxl
from pathlib import Path

def audit_merge_rules(xlsx_path: Path, header_row: int = 5):
    wb = openpyxl.load_workbook(str(xlsx_path))
    violations = []
    for sheet in wb.sheetnames:
        ws = wb[sheet]
        for m_range in ws.merged_cells.ranges:
            if m_range.min_row > header_row:
                violations.append((sheet, str(m_range)))
    return len(violations) == 0, violations


if __name__ == "__main__":
    import sys, json
    ok, detail = audit_merge_rules(Path(sys.argv[1]))
    sys.stdout.reconfigure(encoding="utf-8")
    print(json.dumps({"passed": ok, "detail": detail}, ensure_ascii=False, indent=1, default=str))
    sys.exit(0 if ok else 1)
