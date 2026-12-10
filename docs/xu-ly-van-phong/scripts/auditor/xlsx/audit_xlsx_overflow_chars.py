"""Bắt lỗi hiển thị:
1. Lỗi tràn ô số hiển thị '###': độ rộng cột nhỏ hơn độ dài hiển thị của số liệu.
2. Nguy cơ cắt cụt chữ (Text Row Clipping Risk): văn bản wrap_text nhiều dòng nhưng chiều cao hàng không đủ.
"""
import openpyxl
from pathlib import Path

def audit_overflow_chars(xlsx_path: Path):
    """Kiểm tra tràn ô số liệu '###' và nguy cơ cắt cụt văn bản nhiều dòng."""
    wb = openpyxl.load_workbook(str(xlsx_path), data_only=True)
    issues = []
    
    for sheet in wb.sheetnames:
        ws = wb[sheet]
        col_widths = {col: ws.column_dimensions[col].width or 12.0 for col in ws.column_dimensions}
        
        for row in ws.iter_rows():
            r_idx = row[0].row
            row_h = ws.row_dimensions[r_idx].height or 20.0
            
            for cell in row:
                if cell.value is None:
                    continue
                
                col_letter = openpyxl.utils.get_column_letter(cell.column)
                c_width = col_widths.get(col_letter, 12.0)
                val_str = str(cell.value)
                
                # 1. Bắt lỗi tràn số hiển thị ###
                if isinstance(cell.value, (int, float)):
                    # Số có định dạng hàng nghìn có thể dài hơn chuỗi số thuần
                    formatted_len = len(val_str) + (len(val_str) // 3)
                    if formatted_len >= c_width:
                        issues.append({
                            "sheet": sheet,
                            "cell": cell.coordinate,
                            "type": "HASH_CELL_OVERFLOW_RISK",
                            "detail": f"Độ rộng cột {col_letter} ({c_width}) quá hẹp cho số liệu độ dài {formatted_len}"
                        })
                
                # 2. Bắt nguy cơ cắt cụt văn bản dài do chiều cao hàng cố định quá thấp
                is_wrap = cell.alignment.wrap_text if cell.alignment else False
                if is_wrap or "\n" in val_str:
                    lines = val_str.split("\n")
                    chars_per_line = max(8, int(c_width * 0.95))
                    vis_lines = sum(max(1, (len(l.strip()) + chars_per_line - 1) // chars_per_line) for l in lines if l.strip())
                    
                    font_sz = cell.font.size if cell.font and cell.font.size else 10
                    min_req_h = vis_lines * (font_sz * 1.3) + 4
                    
                    if vis_lines >= 2 and row_h < min_req_h - 2:
                        issues.append({
                            "sheet": sheet,
                            "cell": cell.coordinate,
                            "type": "TEXT_ROW_CLIPPING_RISK",
                            "detail": f"Hàng {r_idx} (cao {row_h}pt) quá thấp cho văn bản {vis_lines} dòng (cần tối thiểu {min_req_h}pt)"
                        })

    return len(issues) == 0, issues
