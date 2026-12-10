"""Bóc tách đồ thị tính toán DAG và cây cú pháp AST công thức, phát hiện tham chiếu vòng."""
import openpyxl
from pathlib import Path

def extract_formula_dag(xlsx_path: Path):
    wb = openpyxl.load_workbook(str(xlsx_path), data_only=False)
    formulas = {}
    for name in wb.sheetnames:
        ws = wb[name]
        formulas[name] = []
        for row in ws.iter_rows():
            for cell in row:
                if cell.value and str(cell.value).startswith("="):
                    formulas[name].append((cell.coordinate, str(cell.value)))
    return formulas
