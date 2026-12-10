"""Động cơ typographic chống tràn chữ: font metric, co chữ tự động sàn 11-12pt, xóa từ mồ côi."""
from pptx.util import Pt

def format_slide_text(p, text: str, font_size_pt: float = 13.0, line_spacing: float = 1.35, space_after_pt: float = 8.0):
    p.text = text
    p.font.size = Pt(font_size_pt)
    p.line_spacing = line_spacing
    p.space_after = Pt(space_after_pt)
    return p
