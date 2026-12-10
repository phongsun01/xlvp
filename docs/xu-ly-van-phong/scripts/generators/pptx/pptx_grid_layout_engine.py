"""Động cơ lưới hình học 12 cột 16:9, Bento Cards, Whitespace >= 35%."""
from pptx.util import Inches

def get_12_col_grid():
    slide_width = Inches(13.333)
    slide_height = Inches(7.5)
    margin_x = Inches(0.8)
    margin_top = Inches(1.5)
    margin_bottom = Inches(0.8)
    available_width = slide_width - (margin_x * 2)
    col_width = (available_width - (Inches(0.2) * 11)) / 12
    return {
        "width": slide_width, "height": slide_height,
        "margin_x": margin_x, "margin_top": margin_top, "margin_bottom": margin_bottom, "col_width": col_width
    }
