import io
import json
import sys
import unittest
from contextlib import redirect_stdout
from unittest.mock import patch

import xlvp.live_com as live_com
from xlvp import (
    LiveComUnavailableError,
    LiveExcelComAdapter,
    LiveWordComAdapter,
    detect_live_office,
)
from xlvp.cli import main as cli_main


class TestLiveComFallback(unittest.TestCase):
    def test_module_does_not_import_win32com_at_top_level(self) -> None:
        # Ensure importing xlvp.live_com never requires win32com on Linux
        self.assertTrue(hasattr(live_com, "detect_live_office"))
        self.assertTrue(hasattr(live_com, "LiveExcelComAdapter"))
        self.assertTrue(hasattr(live_com, "LiveWordComAdapter"))

    def test_detect_live_office_on_linux_returns_clean_status(self) -> None:
        with patch.object(live_com.sys, "platform", "linux"):
            status = detect_live_office()
        self.assertFalse(status["supported"])
        self.assertEqual(status["platform"], "linux")
        self.assertIn("Direct OOXML", status["reason"])
        self.assertFalse(status["excel"]["available"])
        self.assertFalse(status["word"]["available"])

    def test_detect_live_office_without_pywin32_returns_clean_status(self) -> None:
        with patch.object(live_com.sys, "platform", "win32"), patch.object(
            live_com,
            "_import_com_modules",
            side_effect=LiveComUnavailableError("Chưa cài pywin32"),
        ):
            status = detect_live_office()
        self.assertFalse(status["supported"])
        self.assertIn("pywin32", status["reason"])

    def test_adapters_raise_clean_unavailable_error_on_linux(self) -> None:
        excel = LiveExcelComAdapter()
        word = LiveWordComAdapter()
        with patch.object(live_com.sys, "platform", "linux"):
            with self.assertRaises(LiveComUnavailableError):
                excel.get_selection()
            with self.assertRaises(LiveComUnavailableError):
                word.get_selection()

    def test_cli_live_status_runs_cleanly(self) -> None:
        buf = io.StringIO()
        with patch.object(live_com.sys, "platform", "linux"), redirect_stdout(buf):
            rc = cli_main(["live-status", "--json"])
        self.assertEqual(rc, 0)
        parsed = json.loads(buf.getvalue())
        self.assertIn("supported", parsed)
        self.assertFalse(parsed["supported"])

    def test_sta_runner_times_out_cleanly(self) -> None:
        import time
        from types import SimpleNamespace

        fake_com = SimpleNamespace(CoInitialize=lambda: None, CoUninitialize=lambda: None)
        with patch.object(live_com, "_import_com_modules", return_value=(fake_com, None)):
            with self.assertRaises(TimeoutError):
                live_com._run_in_sta(lambda: time.sleep(0.5), timeout_sec=0.05)


if __name__ == "__main__":
    unittest.main()
