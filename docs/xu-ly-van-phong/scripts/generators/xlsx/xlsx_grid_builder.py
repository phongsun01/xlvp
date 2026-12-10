"""Động cơ xây dựng lưới sổ tính Excel (XLSX Grid Engine).
Tính toán độ rộng cột an toàn và chiều cao hàng công thái học (Ergonomic Row Height).
Khắc phục triệt để lỗi cắt cụt chữ tiếng Việt khi wrap_text=True và merged cells.
"""
import openpyxl
from openpyxl.worksheet.worksheet import Worksheet

def estimate_row_height(text, col_width, font_size=10, is_merged=False, min_height=22, padding=8):
    """Ước lượng chiều cao hàng cần thiết (đơn vị pt) dựa trên độ dài văn bản và độ rộng cột.
    
    Tham số:
        text: Nội dung văn bản trong ô (kể cả chứa ký tự ngắt dòng '\n').
        col_width: Độ rộng thực tế của cột (hoặc tổng độ rộng các cột nếu merge).
        font_size: Cỡ chữ của ô (mặc định 10pt).
        is_merged: True nếu ô nằm trong vùng merge cells.
        min_height: Chiều cao tối thiểu của hàng (mặc định 22pt).
        padding: Khoảng đệm an toàn trên dưới (mặc định 8pt).
    """
    if not text:
        return min_height
    
    # 1 đơn vị width xấp xỉ 1 ký tự chuẩn; tiếng Việt có dấu chiếm diện tích lớn hơn
    chars_per_line = max(8, int(col_width * 0.95))
    
    lines = str(text).split("\n")
    total_visual_lines = 0
    for line in lines:
        line_clean = line.strip()
        if not line_clean:
            total_visual_lines += 1
        else:
            line_len = len(line_clean)
            visual_lines = max(1, (line_len + chars_per_line - 1) // chars_per_line)
            total_visual_lines += visual_lines
            
    # Chiều cao một dòng chữ (font_size * 1.35x line spacing)
    line_height = font_size * 1.35
    calc_height = int(total_visual_lines * line_height + padding)
    return max(min_height, calc_height)


def auto_fit_all_text_rows(ws: Worksheet, min_height=22, padding=8):
    """Duyệt qua toàn bộ ô trong worksheet, tự động tính và gán chiều cao công thái học
    cho tất cả các hàng có wrap_text=True hoặc nội dung nhiều dòng, chống cắt cụt chữ.
    """
    # Lấy thông tin độ rộng cột
    col_widths = {}
    for col_letter, col_dim in ws.column_dimensions.items():
        col_widths[col_letter] = col_dim.width or 12.0

    # Lập bản đồ merged cells để biết độ rộng gộp
    merged_map = {}
    for rng in ws.merged_cells.ranges:
        min_col, min_row, max_col, max_row = rng.min_col, rng.min_row, rng.max_col, rng.max_row
        if min_row == max_row: # Merge ngang cùng 1 hàng
            total_w = sum(col_widths.get(openpyxl.utils.get_column_letter(c), 12.0) for c in range(min_col, max_col + 1))
            coord = f"{openpyxl.utils.get_column_letter(min_col)}{min_row}"
            merged_map[coord] = total_w

    row_max_heights = {}
    for row in ws.iter_rows():
        r_idx = row[0].row
        for cell in row:
            if cell.value is not None:
                val_str = str(cell.value)
                col_letter = openpyxl.utils.get_column_letter(cell.column)
                c_width = merged_map.get(cell.coordinate, col_widths.get(col_letter, 12.0))
                font_sz = cell.font.size if cell.font and cell.font.size else 10
                is_wrap = cell.alignment.wrap_text if cell.alignment else False
                
                # Nếu ô có wrap_text hoặc chứa '\n' hoặc độ dài vượt quá độ rộng cột
                if is_wrap or "\n" in val_str or len(val_str) > c_width:
                    req_h = estimate_row_height(val_str, c_width, font_size=font_sz, min_height=min_height, padding=padding)
                    row_max_heights[r_idx] = max(row_max_heights.get(r_idx, min_height), req_h)

    # Gán chiều cao tối ưu vào worksheet
    for r_idx, h in row_max_heights.items():
        current_h = ws.row_dimensions[r_idx].height or 0
        if h > current_h:
            ws.row_dimensions[r_idx].height = h

    return ws


def init_grid(ws: Worksheet, default_row_height=24, header_row_height=28):
    """Khởi tạo cấu hình hiển thị lưới chuẩn cho worksheet."""
    if hasattr(ws, "sheet_view") and ws.sheet_view:
        ws.sheet_view.showGridLines = True
    if hasattr(ws, "views") and ws.views and ws.views.sheetView:
        ws.views.sheetView[0].showGridLines = True
    return ws
