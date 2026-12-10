"""Kiểm tra vị trí Freeze Panes: sheet dữ liệu lớn bắt buộc khóa ngay sau Header Row (dòng 3-10)."""
import re, sys, json
import openpyxl
from pathlib import Path


def audit_freeze_panes(xlsx_path: Path, min_rows: int = 10, min_cols: int = 4):
    wb = openpyxl.load_workbook(str(xlsx_path))
    results, issues = {}, []
    for ws in wb.worksheets:
        fp = ws.freeze_panes
        results[ws.title] = fp
        if (ws.max_row or 0) <= min_rows or (ws.max_column or 0) <= min_cols:
            continue
        if not fp:
            issues.append({"sheet": ws.title, "error": "MISSING_FREEZE_PANES"})
            continue
        m = re.match(r"[A-Z]+(\d+)", str(fp))
        row = int(m.group(1)) if m else 0
        if row <= 2:
            issues.append({"sheet": ws.title, "error": "FREEZE_TOO_HIGH", "coord": fp})
        elif row > 10:
            issues.append({"sheet": ws.title, "error": "FREEZE_TOO_LOW", "coord": fp})
    return not issues, {"freeze": results, "issues": issues}


if __name__ == "__main__":
    ok, detail = audit_freeze_panes(Path(sys.argv[1]))
    sys.stdout.reconfigure(encoding="utf-8")
    print(json.dumps({"passed": ok, "detail": detail}, ensure_ascii=False, indent=1))
    sys.exit(0 if ok else 1)
