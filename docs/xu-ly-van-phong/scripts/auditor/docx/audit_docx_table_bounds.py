"""Kiểm tra biên bảng biểu: tổng độ rộng cột <= vùng in (mặc định 8900 dxa, dung sai 20 dxa),
100% hàng có cantSplit và hàng đầu có tblHeader."""
import sys, json
from docx import Document
from pathlib import Path

W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"


def audit_table_bounds(docx_path: Path, max_dxa: int = 8900, tol_dxa: int = 20):
    doc = Document(str(docx_path))
    issues = []
    for i, t in enumerate(doc.tables):
        grid = t._tbl.find(f"{W}tblGrid")
        if grid is not None:
            width = sum(int(g.get(f"{W}w") or 0) for g in grid.findall(f"{W}gridCol"))
            if width > max_dxa + tol_dxa:
                issues.append(f"Table {i} rộng {width} dxa > {max_dxa} dxa")
        for r_idx, row in enumerate(t.rows):
            xml_str = row._tr.xml
            if "cantSplit" not in xml_str:
                issues.append(f"Table {i} Row {r_idx} missing cantSplit")
            if r_idx == 0 and "tblHeader" not in xml_str:
                issues.append(f"Table {i} Row 0 missing tblHeader")
    return len(issues) == 0, issues


if __name__ == "__main__":
    ok, detail = audit_table_bounds(Path(sys.argv[1]))
    sys.stdout.reconfigure(encoding="utf-8")
    print(json.dumps({"passed": ok, "detail": detail}, ensure_ascii=False, indent=1))
    sys.exit(0 if ok else 1)
