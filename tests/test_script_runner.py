import io
import json
import tempfile
import unittest
from contextlib import redirect_stdout
from pathlib import Path

import openpyxl

from xlvp import CheckpointManager, read_range, run_excel_script
from xlvp.cli import main as cli_main


class TestScriptRunner(unittest.TestCase):
    def setUp(self) -> None:
        self._tmp = tempfile.TemporaryDirectory()
        self.tmp_path = Path(self._tmp.name)
        self.cp_dir = self.tmp_path / "cp"

    def tearDown(self) -> None:
        self._tmp.cleanup()

    def _make_xlsx(self, path: Path) -> Path:
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "Sales"
        ws["A1"] = "Item"
        ws["B1"] = "Amount"
        ws["A2"] = "Pen"
        ws["B2"] = 10
        ws["A3"] = "Book"
        ws["B3"] = 25
        wb.save(str(path))
        return path

    def test_valid_script_transform_dates_and_undo(self) -> None:
        xlsx_path = self._make_xlsx(self.tmp_path / "sales.xlsx")
        before_bytes = xlsx_path.read_bytes()

        code = """
sheets = list_sheets()
rows = read_range("Sales", "A2:B3")
total = sum(r[1] for r in rows)
d_iso = from_serial_date(46000)
d_ser = to_serial_date(d_iso)
create_sheet("Summary")
write_range("Summary", "A1:C1", [["Total", total, d_iso]])
write_range("Summary", "D1:D1", [[d_ser]])
print("Done:", total)
"""
        res = run_excel_script(
            xlsx_path,
            code,
            read_only=False,
            timeout_sec=10,
            checkpoint=True,
            checkpoint_dir=self.cp_dir,
        )
        self.assertTrue(res["ok"], res)
        self.assertEqual(res["reads"], 2)
        self.assertEqual(res["writes"], 5)
        self.assertEqual(res["logs"], ["Done: 35"])

        summary = read_range(xlsx_path, sheet="Summary", range_addr="A1:D1")
        self.assertEqual(summary["rows"][0][0], "Total")
        self.assertEqual(summary["rows"][0][1], 35)
        self.assertEqual(summary["rows"][0][3], 46000)

        mgr = CheckpointManager(checkpoint_dir=self.cp_dir)
        mgr.undo(xlsx_path)
        self.assertEqual(xlsx_path.read_bytes(), before_bytes)

    def test_read_only_mode_does_not_modify_disk(self) -> None:
        xlsx_path = self._make_xlsx(self.tmp_path / "ro.xlsx")
        before_bytes = xlsx_path.read_bytes()

        res = run_excel_script(
            xlsx_path,
            'write_range("Sales", "B2:B2", [[999]])',
            read_only=True,
        )
        self.assertTrue(res["ok"], res)
        self.assertTrue(res["readOnly"])
        self.assertEqual(res["writes"], 1)
        self.assertEqual(len(res["previewWrites"]), 1)
        self.assertEqual(xlsx_path.read_bytes(), before_bytes)

    def test_infinite_loop_terminated_on_timeout(self) -> None:
        xlsx_path = self._make_xlsx(self.tmp_path / "loop.xlsx")
        res = run_excel_script(
            xlsx_path,
            "while True:\n    pass\n",
            read_only=True,
            timeout_sec=1,
        )
        self.assertFalse(res["ok"])
        self.assertEqual(res["errorType"], "TimeoutError")

    def test_ast_rejects_disallowed_import(self) -> None:
        xlsx_path = self._make_xlsx(self.tmp_path / "sec.xlsx")
        res = run_excel_script(
            xlsx_path,
            "import os\nprint(os.getcwd())\n",
            read_only=True,
        )
        self.assertFalse(res["ok"])
        self.assertEqual(res["errorType"], "ScriptValidationError")
        self.assertIn("os", res["message"])

    def test_sandbox_blocks_module_private_and_codecs_escapes(self) -> None:
        xlsx_path = self._make_xlsx(self.tmp_path / "escape.xlsx")
        res1 = run_excel_script(
            xlsx_path,
            "import collections\nprint(collections._sys.modules['os'].getcwd())\n",
            read_only=True,
        )
        self.assertFalse(res1["ok"])
        self.assertEqual(res1["errorType"], "ScriptValidationError")

        res2 = run_excel_script(
            xlsx_path,
            "import json\nprint(json.codecs)\n",
            read_only=True,
        )
        self.assertFalse(res2["ok"])
        self.assertEqual(res2["errorType"], "AttributeError")

    def test_cli_run_script(self) -> None:
        xlsx_path = self._make_xlsx(self.tmp_path / "cli_script.xlsx")
        buf = io.StringIO()
        with redirect_stdout(buf):
            rc = cli_main(
                [
                    "run-script",
                    str(xlsx_path),
                    "--code",
                    'write_range("Sales", "C1:C1", [["Checked"]])',
                    "--checkpoint-dir",
                    str(self.cp_dir),
                ]
            )
        self.assertEqual(rc, 0)
        parsed = json.loads(buf.getvalue())
        self.assertTrue(parsed["ok"])
        self.assertEqual(read_range(xlsx_path, sheet="Sales", range_addr="C1:C1")["rows"][0][0], "Checked")


if __name__ == "__main__":
    unittest.main()
