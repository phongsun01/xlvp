"""Phân loại kiểu dữ liệu ô: Number, Shared Strings, Date, Boolean, Formula, Blank."""
import openpyxl
from pathlib import Path

def scan_cell_types(xlsx_path: Path):
    wb = openpyxl.load_workbook(str(xlsx_path), data_only=False)
    stats = {"number": 0, "string": 0, "formula": 0, "date": 0, "blank": 0}
    for name in wb.sheetnames:
        ws = wb[name]
        for row in ws.iter_rows():
            for cell in row:
                if cell.value is None:
                    stats["blank"] += 1
                elif str(cell.value).startswith("="):
                    stats["formula"] += 1
                elif isinstance(cell.value, (int, float)):
                    stats["number"] += 1
                else:
                    stats["string"] += 1
    return stats
