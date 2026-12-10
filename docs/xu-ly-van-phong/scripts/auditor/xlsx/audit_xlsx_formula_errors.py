"""Quét và bắt lỗi công thức runtime và lỗi XML formula syntax.
Phát hiện:
1. Lỗi runtime Excel: #DIV/0!, #REF!, #VALUE!, #N/A, #NAME?, #NULL!, #NUM!
2. Lỗi cú pháp công thức do chuỗi text bắt đầu bằng '=' chưa qua Sanitizer (gây hỏng XML thẻ <f>).
"""
import re
import openpyxl
from pathlib import Path

ERR_TOKENS = {"#DIV/0!", "#REF!", "#VALUE!", "#N/A", "#NAME?", "#NULL!", "#NUM!"}

def audit_formula_errors(xlsx_path: Path):
    """Kiểm tra toàn diện tính hợp lệ của công thức và dữ liệu ô."""
    # Quét dữ liệu đã tính toán (data_only=True) để bắt runtime error
    wb_data = openpyxl.load_workbook(str(xlsx_path), data_only=True)
    # Quét công thức nguồn (data_only=False) để bắt lỗi cú pháp công thức
    wb_code = openpyxl.load_workbook(str(xlsx_path), data_only=False)
    
    errors = []
    
    for sheet in wb_code.sheetnames:
        ws_code = wb_code[sheet]
        ws_data = wb_data[sheet]
        
        for row in ws_code.iter_rows():
            for cell_code in row:
                coord = cell_code.coordinate
                cell_data = ws_data[coord]
                
                # 1. Bắt lỗi runtime
                val_data_str = str(cell_data.value) if cell_data.value is not None else ""
                if val_data_str in ERR_TOKENS:
                    errors.append({
                        "sheet": sheet,
                        "cell": coord,
                        "type": "RUNTIME_ERROR",
                        "detail": val_data_str
                    })
                
                # 2. Bắt lỗi chuỗi ghi chú bắt đầu bằng '=' bị gán nhầm thành formula thẻ <f>
                val_code_str = str(cell_code.value) if cell_code.value is not None else ""
                if cell_code.data_type == 'f' or val_code_str.startswith("="):
                    clean = val_code_str[1:].strip()
                    # Nếu có khoảng trắng ngay sau dấu '=' hoặc chứa tiếng Việt có dấu ở token đầu -> hỏng XML
                    if val_code_str.startswith("= ") or re.search(r"[àáạảãâầấậẩẫăằắặẳẵèéẹẻẽêềếệểễìíịỉĩòóọỏõôồốộổỗơờớợởỡùúụủũưừứựửữỳýỵỷỹđ]", clean.split()[0] if clean else ""):
                        errors.append({
                            "sheet": sheet,
                            "cell": coord,
                            "type": "CORRUPTED_XML_FORMULA_TEXT",
                            "detail": f"Chuỗi ghi chú bắt đầu bằng '=' bị gán thành công thức: {val_code_str[:40]}..."
                        })

    return len(errors) == 0, errors
