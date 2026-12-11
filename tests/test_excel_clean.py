import subprocess
import sys
from datetime import datetime
from pathlib import Path

from openpyxl import Workbook, load_workbook
from openpyxl.styles import NamedStyle
from openpyxl.workbook.defined_name import DefinedName

from xlvp.excel_clean import (
    clean_workbook_junk,
    inspect_workbook_junk,
    merge_vietnamese_name,
    normalize_cccd,
    normalize_date_vn,
    normalize_phone_vn,
    parse_float_vn,
    split_vietnamese_name,
)


def test_normalize_cccd_and_phone():
    # Mất số 0 đầu do Excel lưu integer
    assert normalize_cccd(12345678901) == ("012345678901", True)
    assert normalize_cccd("012 345-678.901") == ("012345678901", True)
    assert normalize_cccd("12345")[1] is False

    assert normalize_phone_vn(912345678) == ("0912345678", True)
    assert normalize_phone_vn("+84 912.345.678") == ("0912345678", True)
    assert normalize_phone_vn("0912-345-678") == ("0912345678", True)
    assert normalize_phone_vn("12345")[1] is False


def test_normalize_date_and_parse_float():
    assert normalize_date_vn("1990-05-09") == ("09/05/1990", True)
    assert normalize_date_vn("9/5/90") == ("09/05/1990", True)
    assert normalize_date_vn(datetime(2026, 12, 11)) == ("11/12/2026", True)
    assert normalize_date_vn("không rõ")[1] is False

    assert parse_float_vn("1.500.000,25") == 1500000.25
    assert parse_float_vn("1,500,000.25") == 1500000.25
    assert parse_float_vn("250.000 VNĐ") == 250000.0
    assert parse_float_vn("12,5%") == 0.125
    assert parse_float_vn("abc") is None


def test_split_and_merge_vietnamese_names():
    assert split_vietnamese_name("  Nguyễn   Văn   An ") == ("Nguyễn Văn", "An")
    assert split_vietnamese_name("An") == ("", "An")
    assert merge_vietnamese_name("Nguyễn Văn", "An") == "Nguyễn Văn An"
    assert merge_vietnamese_name("", "An") == "An"


def test_clean_workbook_junk(tmp_path):
    wb = Workbook()
    ws = wb.active
    ws["A1"] = "Tên"
    ws["A2"] = "Liên kết"
    ws["A2"].hyperlink = "https://example.com"
    ws.print_area = "A1:Z1048576"

    wb.defined_names.add(DefinedName("BrokenRef", attr_text="Sheet1!#REF!"))
    wb.defined_names.add(DefinedName("HiddenJunk", attr_text="Sheet1!$A$1", hidden=True))
    wb.defined_names.add(DefinedName("ValidRange", attr_text="Sheet1!$A$1:$A$2"))

    custom_style = NamedStyle(name="JunkStyle")
    wb.add_named_style(custom_style)

    before = inspect_workbook_junk(wb)
    assert set(before["broken_or_hidden_names"]) == {"BrokenRef", "HiddenJunk"}
    assert "JunkStyle" in before["custom_styles"]
    assert before["hyperlinks"] == 1
    assert ws.title in before["oversized_print_areas"]

    stats = clean_workbook_junk(wb)
    assert stats["removed_names"] == 2
    assert stats["removed_styles"] >= 1
    assert stats["removed_hyperlinks"] == 1
    assert stats["fixed_print_areas"] == 1
    assert "ValidRange" in wb.defined_names
    assert "$A$1:$A$2" in ws.print_area


def test_clean_xlsx_and_names_cli_end_to_end(tmp_path):
    src = tmp_path / "data.xlsx"
    out = tmp_path / "data_cleaned.xlsx"
    wb = Workbook()
    ws = wb.active
    ws.append(["Họ và tên", "CCCD", "SĐT", "Ngày sinh", "Số tiền"])
    ws.append(["  nguyễn   văn an ", 12345678901, "+84 912.345.678", "1995-03-08", "1.250.000,50"])
    ws["A2"].hyperlink = "https://example.com"
    wb.save(src)

    repo_root = Path(__file__).resolve().parent.parent
    clean_xlsx = repo_root / "clean-data-xls" / "scripts" / "clean_xlsx.py"
    res = subprocess.run(
        [
            sys.executable,
            str(clean_xlsx),
            "--input",
            str(src),
            "--output",
            str(out),
            "--trim",
            "--normalize-cccd",
            "B",
            "--normalize-phone",
            "C",
            "--normalize-date",
            "D",
            "--cast-float",
            "E",
            "--clean-junk",
            "--yes",
        ],
        capture_output=True,
        text=True,
        check=True,
    )
    assert out.exists()

    wb2 = load_workbook(out)
    ws2 = wb2.active
    assert ws2["A2"].value == "nguyễn văn an"
    assert ws2["A2"].hyperlink is None
    assert ws2["B2"].value == "012345678901"
    assert ws2["B2"].number_format == "@"
    assert ws2["C2"].value == "0912345678"
    assert ws2["D2"].value == "08/03/1995"
    assert ws2["E2"].value == 1250000.5

    # Test tách họ tên
    names_out = tmp_path / "names_split.xlsx"
    clean_names = repo_root / "clean-data-xls" / "scripts" / "clean_vietnamese_names.py"
    subprocess.run(
        [
            sys.executable,
            str(clean_names),
            "--input",
            str(out),
            "--col",
            "A",
            "--split-to",
            "F",
            "G",
            "--output",
            str(names_out),
            "--yes",
        ],
        capture_output=True,
        text=True,
        check=True,
    )
    wb3 = load_workbook(names_out)
    ws3 = wb3.active
    assert ws3["F2"].value == "Nguyễn Văn"
    assert ws3["G2"].value == "An"
