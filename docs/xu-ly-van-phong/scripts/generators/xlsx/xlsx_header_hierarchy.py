"""Merge ngang tiêu đề A1:N1 triệt tiêu phình cột STT, khóa cứng thân bảng ô nguyên tử."""
def format_header_hierarchy(ws, title_text: str, subtitle_text: str, end_col: str = "N"):
    # Merge ngang dòng 1 và 2
    ws.merge_cells(f"A1:{end_col}1")
    ws.merge_cells(f"A2:{end_col}2")
    ws["A1"] = title_text
    ws["A2"] = subtitle_text
    # Dòng 3 để trống, Dòng 4 tiêu chí lọc, Dòng 5 Header bảng
    # Cấm merge từ dòng 6 trở đi
    return ws
