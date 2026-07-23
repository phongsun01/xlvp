import os
import sys
from pathlib import Path

# Add parent dir to path so we can import xlvp
sys.path.append(str(Path(__file__).resolve().parent.parent))
from xlvp import XLVPClient

def main():
    client = XLVPClient()
    test_dir = Path(__file__).resolve().parent
    md_path = test_dir / "test_manual_nd30.md"
    docx_path = test_dir / "nd30_draft_v2.docx"

    md_content = """---
nd30_header: true
org_parent: "ỦY BAN NHÂN DÂN TỈNH QUẢNG NINH"
org_name: "SỞ THÔNG TIN VÀ TRUYỀN THÔNG"
so_ky_hieu: "Số: 102/STTTT-VP"
date: "Quảng Ninh, ngày 20 tháng 07 năm 2026"
---

# KẾ HOẠCH
## Về việc triển khai chuyển đổi số năm 2026

Căn cứ Quyết định số 123/QĐ-UBND ngày 01/01/2026 của Ủy ban nhân dân tỉnh Quảng Ninh về việc phê duyệt kế hoạch chuyển đổi số tỉnh Quảng Ninh.

Sở Thông tin và Truyền thông xây dựng kế hoạch triển khai chuyển đổi số năm 2026 với các nội dung trọng tâm như sau:

- Phát triển hạ tầng số đồng bộ, hiện đại;
- Xây dựng dữ liệu số dùng chung an toàn;
- Nâng cao năng lực số cho công chức, viên chức.

Trên đây là kế hoạch triển khai chuyển đổi số năm 2026 của Sở Thông tin và Truyền thông.

**Nơi nhận:**
- Như trên;
- Lưu: VT, CNTT.

**KT. GIÁM ĐỐC**
**PHÓ GIÁM ĐỐC**
*(Ký tên, đóng dấu)*
**Nguyễn Văn B**
"""
    with open(md_path, "w", encoding="utf-8") as f:
        f.write(md_content)

    print(f"Creating DOCX from {md_path}...")
    client.convert_markdown_to_docx(md_path, docx_path)
    print(f"DOCX created successfully at: {docx_path}")

    # Remove temporary markdown
    if md_path.exists():
        md_path.unlink()

if __name__ == "__main__":
    main()
