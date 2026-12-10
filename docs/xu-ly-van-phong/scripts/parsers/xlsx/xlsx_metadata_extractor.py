"""Bóc tách cấu trúc mở rộng: Named Ranges, Data Validation, Conditional Formatting, Table defs."""
import openpyxl
from pathlib import Path

def extract_metadata(xlsx_path: Path):
    wb = openpyxl.load_workbook(str(xlsx_path))
    return {
        "defined_names": list(wb.defined_names.keys()) if hasattr(wb, 'defined_names') else []
    }
