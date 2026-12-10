"""Quản trị điều hướng: Tự động kích hoạt Freeze Panes ngay dưới dòng Header Row."""
def apply_freeze_panes(ws, split_cell: str = "A6"):
    ws.freeze_panes = split_cell
    return ws
