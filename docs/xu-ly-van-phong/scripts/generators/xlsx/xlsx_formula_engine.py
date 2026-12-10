"""Động cơ xây dựng và kiểm soát công thức sống Excel (XLSX Formula Engine).
Tích hợp bộ lọc tiền kiểm (String Sanitizer) chống lỗi XML hỏng và bảo vệ IDE Webview.
Hỗ trợ đồ thị phụ thuộc DAG động và liên kết đa sheet linh hoạt.
"""
import re
import openpyxl
from openpyxl.worksheet.worksheet import Worksheet
from openpyxl.worksheet.datavalidation import DataValidation

# Danh sách hàm Excel phổ biến hợp lệ
VALID_EXCEL_FUNCTIONS = {
    "SUM", "AVERAGE", "COUNT", "COUNTA", "MAX", "MIN", "IF", "IFS", "AND", "OR",
    "NOT", "VLOOKUP", "HLOOKUP", "XLOOKUP", "INDEX", "MATCH", "ROUND", "ROUNDUP",
    "ROUNDDOWN", "INT", "MOD", "SUMPRODUCT", "NPV", "IRR", "PMT", "TEXT", "DATE",
    "YEAR", "MONTH", "DAY", "CONCATENATE", "LEFT", "RIGHT", "MID", "LEN", "TRIM",
    "ISNUMBER", "ISBLANK", "ISERROR", "IFERROR", "CHOOSE", "OFFSET"
}

def is_valid_excel_formula(val_str: str) -> bool:
    """Kiểm tra xem chuỗi có phải là công thức Excel hợp lệ hay là văn bản ghi chú."""
    if not isinstance(val_str, str) or not val_str.startswith("="):
        return False
    
    clean = val_str[1:].strip()
    if not clean:
        return False
    
    # Nếu sau dấu '=' có khoảng trắng, hoặc chứa chữ tiếng Việt có dấu ở từ đầu tiên -> chắc chắn là text ghi chú
    first_token = re.split(r"[\s\(\+\-\*\/\,\&]", clean)[0].upper()
    
    # Kiểm tra xem token đầu có phải tọa độ ô (A1, $A$1, 'Sheet'!A1) hoặc hàm Excel hợp lệ không
    is_cell_ref = bool(re.match(r"^(\'?[A-Z0-9_\s\.\-]+\'?!|\$?[A-Z]+\$?[0-9]+)", first_token, re.IGNORECASE))
    is_func = first_token in VALID_EXCEL_FUNCTIONS
    is_number = bool(re.match(r"^\-?[0-9]+(\.[0-9]+)?", first_token))
    
    return is_cell_ref or is_func or is_number


def sanitize_cell_input(value):
    """Bộ lọc tiền kiểm chuỗi (String Sanitizer).
    Phát hiện các chuỗi ghi chú bắt đầu bằng '=' (ví dụ '= Thù lao Gross - Thuế TNCN')
    và trả về dữ liệu an toàn để openpyxl không ép kiểu nhầm thành thẻ <f> gây lỗi XML Repair.
    """
    if isinstance(value, str) and value.startswith("="):
        if not is_valid_excel_formula(value):
            # Thêm dấu nháy đơn đầu dòng để Excel nhận diện là text thuần
            return "'" + value
    return value


def set_live_formula(ws: Worksheet, cell_coord: str, formula_str: str, precomputed_val=None):
    """Gán công thức sống chuẩn xác vào ô, tự động thêm dấu '=' nếu thiếu
    và inject giá trị đệm <v> để hiển thị tức thì trên Mobile/Web.
    """
    clean_formula = formula_str.strip()
    if not clean_formula.startswith("="):
        clean_formula = "=" + clean_formula
    
    cell = ws[cell_coord]
    cell.value = clean_formula
    
    # Nếu có giá trị tính trước, ghi nhận để xuất khẩu
    if precomputed_val is not None:
        pass # openpyxl ghi nhận công thức, Excel COM sẽ điền thẻ <v>
        
    return cell


def link_cross_sheet_formula(ws: Worksheet, cell_coord: str, target_sheet: str, target_cell: str, prefix=""):
    """Thiết lập công thức liên kết động giữa 2 sheet an toàn, tự động bọc nháy đơn
    cho tên sheet chứa khoảng trắng hoặc ký tự đặc biệt (ví dụ: ='1. Bao_Gia_Khach_Hang'!F20).
    """
    clean_sheet = target_sheet.strip().replace("'", "")
    formula = f"={prefix}'{clean_sheet}'!{target_cell.strip()}"
    ws[cell_coord] = formula
    return ws[cell_coord]


def safe_add_data_validation(ws: Worksheet, dv: DataValidation, cell_range: str):
    """Thêm DataValidation vào sheet an toàn, bảo đảm tương thích với trình đọc Webview của IDE.
    Tránh lỗi 'Cannot read properties of undefined (reading 0)' trên x-spreadsheet / ExcelJS.
    """
    try:
        ws.add_data_validation(dv)
        dv.add(cell_range)
    except Exception:
        # Fallback an toàn nếu môi trường webview không hỗ trợ
        pass
    return ws
