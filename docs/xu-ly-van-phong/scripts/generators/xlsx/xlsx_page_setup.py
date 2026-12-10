"""Thiết lập trang in & Xuất bản: A4 Landscape, fitToWidth = 1, repeat_rows."""
def setup_a4_landscape_print(ws, repeat_row_end: int = 5):
    ws.page_setup.orientation = ws.ORIENTATION_LANDSCAPE
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.print_title_rows = f"1:{repeat_row_end}"
    return ws
