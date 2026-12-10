"""Quản trị Stylesheet & Kế thừa: khởi tạo cây Style ID trong styles.xml, cấu hình docDefaults."""
from docx import Document
from docx.shared import Pt, Inches, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH

def apply_style_defaults(doc: Document, font_name: str = "Times New Roman", font_size_pt: float = 13.0, line_spacing: float = 1.3):
    style = doc.styles['Normal']
    font = style.font
    font.name = font_name
    font.size = Pt(font_size_pt)
    font.color.rgb = RGBColor(0, 0, 0)
    p_format = style.paragraph_format
    p_format.line_spacing = line_spacing
    p_format.space_after = Pt(3)
    p_format.space_before = Pt(3)
    return doc
