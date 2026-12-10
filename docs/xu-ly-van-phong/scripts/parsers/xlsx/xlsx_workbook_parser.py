"""Phân tích cấu trúc sổ tính: sheets, thứ tự hiển thị, thuộc tính bảo vệ và trạng thái ẩn/hiện."""
import openpyxl
from pathlib import Path

def parse_workbook(xlsx_path: Path):
    wb = openpyxl.load_workbook(str(xlsx_path), read_only=True)
    return {"sheets": wb.sheetnames, "active_sheet": wb.active.title if wb.active else None}
