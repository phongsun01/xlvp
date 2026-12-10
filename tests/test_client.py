import os
import unittest
from pathlib import Path
from xlvp import XLVPClient

class TestXLVPClient(unittest.TestCase):
    def setUp(self):
        self.client = XLVPClient()
        self.test_dir = Path(__file__).resolve().parent
        self.md_path = self.test_dir / "temp_test.md"
        self.docx_path = self.test_dir / "temp_test.docx"

        # Create dummy Markdown file conforming to NĐ 30
        self.md_content = """---
nd30_header: true
org_parent: "ỦY BAN NHÂN DÂN TỈNH QUẢNG NINH"
org_name: "SỞ THÔNG TIN VÀ TRUYỀN THÔNG"
so_ky_hieu: "Số: 99/STTTT-VP"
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
        with open(self.md_path, "w", encoding="utf-8") as f:
            f.write(self.md_content)

    def tearDown(self):
        # Clean up temporary files
        if self.md_path.exists():
            self.md_path.unlink()
        if self.docx_path.exists():
            self.docx_path.unlink()

    def test_version(self):
        # Verify that officecli can run and output version
        version = self.client.execute(["--version"])
        self.assertTrue(len(version.strip()) > 0)
        print(f"OfficeCLI Version Verified: {version.strip()}")

    def test_markdown_conversion(self):
        # Convert Markdown to DOCX
        output_path = self.client.convert_markdown_to_docx(self.md_path, self.docx_path)
        self.assertTrue(output_path.exists())
        self.assertTrue(output_path.stat().st_size > 0)
        print(f"DOCX Document Successfully Created: {self.docx_path}")

        # Run validate command via CLI to double check structure
        validation = self.client.execute(["validate", str(self.docx_path)])
        self.assertIn("valid", validation.lower())
        print("OOXML Validation Successful!")

if __name__ == "__main__":
    unittest.main()
