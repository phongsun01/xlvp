import shutil
import tempfile
import unittest
from pathlib import Path

from xlvp import XLVPClient
from xlvp.utils import resolve_binary_path


def _officecli_available() -> bool:
    bin_path = resolve_binary_path()
    if bin_path in ("officecli", "officecli.exe"):
        return shutil.which(bin_path) is not None
    return Path(bin_path).exists()


@unittest.skipUnless(_officecli_available(), "officecli binary not installed (expected on Linux)")
class TestXLVPClient(unittest.TestCase):
    def setUp(self):
        self.client = XLVPClient()
        self._tmp = tempfile.TemporaryDirectory(ignore_cleanup_errors=True)
        self.test_dir = Path(self._tmp.name)
        self.md_path = self.test_dir / "temp_test.md"
        self.docx_path = self.test_dir / "temp_test.docx"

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
        self.md_path.write_text(self.md_content, encoding="utf-8")

    def tearDown(self):
        self._tmp.cleanup()

    def test_version(self):
        version = self.client.execute(["--version"])
        self.assertTrue(len(version.strip()) > 0)

    def test_markdown_conversion(self):
        try:
            output_path = self.client.convert_markdown_to_docx(self.md_path, self.docx_path)
        except RuntimeError as exc:
            if "System.Private.Xml" in str(exc) or "FileNotFoundException" in str(exc):
                self.skipTest(f"Bundled officecli.exe missing .NET runtime assembly: {exc}")
            raise
        self.assertTrue(output_path.exists())
        self.assertTrue(output_path.stat().st_size > 0)
        validation = self.client.execute(["validate", str(self.docx_path)])
        self.assertIn("valid", validation.lower())


if __name__ == "__main__":
    unittest.main()
