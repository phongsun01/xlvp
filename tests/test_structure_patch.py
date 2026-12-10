import io
import json
import tempfile
import unittest
from contextlib import redirect_stdout
from pathlib import Path

import openpyxl
from docx import Document
from docx.enum.section import WD_ORIENT
from docx.shared import Pt

from xlvp import (
    CheckpointManager,
    excel_apply_patch,
    get_document_outline,
    get_structure_map,
    get_workbook_overview,
    read_paragraphs,
    read_range,
    read_tables,
    word_apply_patch,
)
from xlvp.cli import main as cli_main


class TestStructureAndPatch(unittest.TestCase):
    def setUp(self) -> None:
        self._tmp = tempfile.TemporaryDirectory()
        self.tmp_path = Path(self._tmp.name)
        self.cp_dir = self.tmp_path / "cp"

    def tearDown(self) -> None:
        self._tmp.cleanup()

    def _make_sample_docx(self, path: Path) -> Path:
        doc = Document()
        doc.add_heading("CHƯƠNG I. QUY ĐỊNH CHUNG", level=1)
        p1 = doc.add_paragraph("Điều 1. Phạm vi điều chỉnh")
        r1 = p1.runs[0]
        r1.bold = True
        r1.font.name = "Times New Roman"
        r1.font.size = Pt(13)

        tbl = doc.add_table(rows=2, cols=2)
        tbl.cell(0, 0).text = "STT"
        tbl.cell(0, 1).text = "Nội dung"
        tbl.cell(1, 0).text = "1"
        tbl.cell(1, 1).text = "Dữ liệu bảng"

        doc.add_paragraph("Đoạn sau bảng ở section 1.")

        # Second section (landscape)
        sec2 = doc.add_section()
        sec2.orientation = WD_ORIENT.LANDSCAPE
        sec2.page_width, sec2.page_height = sec2.page_height, sec2.page_width
        doc.add_paragraph("Đoạn ở section 2 trang ngang.")

        doc.save(str(path))
        return path

    def _make_sample_xlsx(self, path: Path) -> Path:
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "BaoCao"
        ws["A1"] = "Hạng mục"
        ws["B1"] = "Giá trị"
        ws["A2"] = "Mục A"
        ws["B2"] = 100
        ws["A3"] = "Tổng"
        ws["B3"] = "=SUM(B2:B2)"
        wb.save(str(path))
        return path

    def test_docx_paragraph_index_matches_python_docx_1_to_1(self) -> None:
        docx_path = self._make_sample_docx(self.tmp_path / "nd30.docx")
        smap = get_structure_map(docx_path)
        doc = Document(str(docx_path))

        para_blocks = [b for b in smap["blocks"] if b["type"] == "paragraph"]
        self.assertEqual(len(para_blocks), len(doc.paragraphs))
        self.assertEqual(smap["summary"]["total_tables"], 1)
        self.assertEqual(smap["summary"]["total_sections"], 2)

        for idx, blk in enumerate(para_blocks):
            self.assertEqual(blk["paragraphIndex"], idx)
            self.assertTrue(doc.paragraphs[idx].text.startswith(blk["preview"][:20]))

    def test_docx_outline_and_readers(self) -> None:
        docx_path = self._make_sample_docx(self.tmp_path / "outline.docx")
        outline = get_document_outline(docx_path)
        texts = [item["text"] for item in outline["outline"]]
        self.assertIn("CHƯƠNG I. QUY ĐỊNH CHUNG", texts)
        self.assertIn("Điều 1. Phạm vi điều chỉnh", texts)

        paras = read_paragraphs(docx_path, start=1, count=2)
        self.assertEqual(len(paras["paragraphs"]), 2)
        self.assertEqual(paras["paragraphs"][0]["paragraphIndex"], 1)

        tbl = read_tables(docx_path, table_index=0)
        self.assertEqual(tbl["total_rows"], 2)
        self.assertEqual(tbl["rows"][1][1], "Dữ liệu bảng")

    def test_word_apply_patch_preserves_table_sections_and_supports_undo(self) -> None:
        docx_path = self._make_sample_docx(self.tmp_path / "patch.docx")
        before_bytes = docx_path.read_bytes()

        res = word_apply_patch(
            docx_path,
            [
                {
                    "action": "replace_substring",
                    "paragraphIndex": 1,
                    "old": "Phạm vi điều chỉnh",
                    "new": "Phạm vi áp dụng",
                },
                {
                    "action": "replace_text",
                    "paragraphIndex": 2,
                    "text": "Đoạn sau bảng đã được cập nhật.",
                },
            ],
            checkpoint=True,
            checkpoint_dir=self.cp_dir,
        )
        self.assertEqual(res["applied"], 2)

        doc_after = Document(str(docx_path))
        self.assertEqual(doc_after.paragraphs[1].text, "Điều 1. Phạm vi áp dụng")
        self.assertTrue(doc_after.paragraphs[1].runs[0].bold)
        self.assertEqual(doc_after.paragraphs[2].text, "Đoạn sau bảng đã được cập nhật.")
        self.assertEqual(len(doc_after.tables), 1)
        self.assertEqual(doc_after.tables[0].cell(1, 1).text, "Dữ liệu bảng")
        self.assertEqual(len(doc_after.sections), 2)
        self.assertEqual(doc_after.sections[1].orientation, WD_ORIENT.LANDSCAPE)

        # Undo via CheckpointManager restores exact original bytes
        mgr = CheckpointManager(checkpoint_dir=self.cp_dir)
        mgr.undo(docx_path)
        self.assertEqual(docx_path.read_bytes(), before_bytes)

    def test_xlsx_overview_read_range_and_patch_fallback(self) -> None:
        xlsx_path = self._make_sample_xlsx(self.tmp_path / "data.xlsx")
        overview = get_workbook_overview(xlsx_path)
        self.assertEqual(overview["sheet_count"], 1)
        self.assertEqual(overview["sheets"][0]["name"], "BaoCao")
        self.assertEqual(overview["sheets"][0]["header_preview"], ["Hạng mục", "Giá trị"])

        rng = read_range(xlsx_path, sheet="BaoCao", range_addr="A1:B3")
        self.assertEqual(rng["rows"][1], ["Mục A", 100])
        self.assertEqual(rng["formulas"]["B3"], "=SUM(B2:B2)")

        res = excel_apply_patch(
            xlsx_path,
            [
                {"address": "B2", "value": 250},
                {"address": "C2", "formula": "=B2*2"},
            ],
            sheet="BaoCao",
            checkpoint=True,
            checkpoint_dir=self.cp_dir,
            use_officecli=False,
        )
        self.assertEqual(res["backend"], "openpyxl")
        self.assertEqual(res["applied"], 2)

        rng_after = read_range(xlsx_path, sheet="BaoCao", range_addr="B2:C2")
        self.assertEqual(rng_after["rows"][0][0], 250)
        self.assertEqual(rng_after["formulas"]["C2"], "=B2*2")

        mgr = CheckpointManager(checkpoint_dir=self.cp_dir)
        mgr.undo(xlsx_path)
        rng_restored = read_range(xlsx_path, sheet="BaoCao", range_addr="B2:B2")
        self.assertEqual(rng_restored["rows"][0][0], 100)

    def test_cli_outline_map_read(self) -> None:
        docx_path = self._make_sample_docx(self.tmp_path / "cli_doc.docx")
        buf = io.StringIO()
        with redirect_stdout(buf):
            rc = cli_main(["map", str(docx_path), "--json"])
        self.assertEqual(rc, 0)
        parsed = json.loads(buf.getvalue())
        self.assertEqual(parsed["summary"]["total_tables"], 1)

    def test_word_apply_patch_insert_then_replace_uses_original_indices(self) -> None:
        docx_path = self.tmp_path / "shift.docx"
        doc = Document()
        for i in range(5):
            doc.add_paragraph(f"P{i}")
        doc.save(str(docx_path))

        res = word_apply_patch(
            docx_path,
            [
                {"action": "insert_after", "paragraphIndex": 1, "text": "INSERTED"},
                {"action": "replace_text", "paragraphIndex": 3, "text": "P3-UPDATED"},
            ],
            checkpoint=False,
        )
        self.assertEqual(res["applied"], 2)
        texts = [p.text for p in Document(str(docx_path)).paragraphs]
        self.assertEqual(texts, ["P0", "P1", "INSERTED", "P2", "P3-UPDATED", "P4"])

    def test_outline_recognizes_quyet_dinh_and_skips_deltext(self) -> None:
        import zipfile
        import xml.etree.ElementTree as ET

        docx_path = self.tmp_path / "qd.docx"
        doc = Document()
        doc.add_paragraph("QUYẾT ĐỊNH")
        doc.add_paragraph("Live text")
        doc.save(str(docx_path))

        # Inject a Track-Changes w:del/w:delText into paragraph 1
        with zipfile.ZipFile(docx_path, "r") as zin:
            xml_bytes = zin.read("word/document.xml")
            other_files = {n: zin.read(n) for n in zin.namelist() if n != "word/document.xml"}

        ns = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
        ET.register_namespace("w", ns)
        root = ET.fromstring(xml_bytes)
        body = root.find(f"{{{ns}}}body")
        ps = body.findall(f"{{{ns}}}p")
        del_el = ET.SubElement(ps[1], f"{{{ns}}}del")
        r_el = ET.SubElement(del_el, f"{{{ns}}}r")
        dt_el = ET.SubElement(r_el, f"{{{ns}}}delText")
        dt_el.text = "DELETED_TRACK_CHANGE"

        with zipfile.ZipFile(docx_path, "w") as zout:
            for name, data in other_files.items():
                zout.writestr(name, data)
            zout.writestr("word/document.xml", ET.tostring(root, encoding="utf-8", xml_declaration=True))

        outline = get_document_outline(docx_path)
        self.assertTrue(any(o["text"] == "QUYẾT ĐỊNH" and o["level"] == 1 for o in outline["outline"]))
        paras = read_paragraphs(docx_path, start=1, count=1)
        self.assertEqual(paras["paragraphs"][0]["text"], "Live text")

    def test_xlsx_date_cell_returns_iso_date(self) -> None:
        import datetime as dt

        xlsx_path = self.tmp_path / "dates.xlsx"
        wb = openpyxl.Workbook()
        ws = wb.active
        ws["A1"] = dt.date(2026, 12, 10)
        ws["A1"].number_format = "dd/mm/yyyy"
        wb.save(str(xlsx_path))

        rng = read_range(xlsx_path, range_addr="A1:A1")
        self.assertEqual(rng["rows"][0][0], "2026-12-10")

    def test_read_tables_includes_nested_tables_and_rejects_unknown_patch_keys(self) -> None:
        docx_path = self.tmp_path / "nested.docx"
        doc = Document()
        outer = doc.add_table(rows=1, cols=1)
        cell = outer.cell(0, 0)
        cell.text = "Outer"
        nested = cell.add_table(rows=1, cols=2)
        nested.cell(0, 0).text = "N1"
        nested.cell(0, 1).text = "N2"
        doc.save(str(docx_path))

        tbl = read_tables(docx_path, table_index=0)
        self.assertIn("Outer", tbl["rows"][0][0])
        self.assertIn("N1 | N2", tbl["rows"][0][0])

        with self.assertRaises(ValueError):
            word_apply_patch(
                docx_path,
                [{"op": "replace_text", "paragraphIndex": 0, "text": "x"}],
                checkpoint=False,
            )


if __name__ == "__main__":
    unittest.main()
