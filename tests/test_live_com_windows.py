import sys
import unittest

from xlvp import LiveExcelComAdapter, detect_live_office


def _has_pywin32() -> bool:
    if sys.platform != "win32":
        return False
    try:
        import pythoncom  # noqa: F401
        import win32com.client  # noqa: F401
        return True
    except ImportError:
        return False


@unittest.skipUnless(_has_pywin32(), "Windows + pywin32 required for real Live COM tests")
class TestLiveComWindows(unittest.TestCase):
    def test_detect_live_office_supported(self) -> None:
        status = detect_live_office()
        self.assertTrue(status["supported"])
        self.assertEqual(status["platform"], "win32")
        self.assertIsNone(status["reason"])

    def test_excel_get_selection_readonly_if_workbook_open(self) -> None:
        status = detect_live_office()
        if not status["excel"]["available"] or not status["excel"]["workbooks"]:
            self.skipTest("No open Excel workbook in desktop session")
        sel = LiveExcelComAdapter().get_selection()
        self.assertIn("workbook", sel)
        self.assertIn("sheet", sel)
        self.assertIn("address", sel)
        self.assertIn("values", sel)


if __name__ == "__main__":
    unittest.main()
