"""Dàn trang dòng chảy văn bản: căn đều 2 bên, thụt đầu dòng, kiểm soát widowControl và keepWithNext."""
from docx.shared import Inches, Pt
from docx.enum.text import WD_ALIGN_PARAGRAPH

def format_flow_paragraph(p, text: str = "", first_line_indent_in: float = 0.5, keep_with_next: bool = False):
    if text:
        p.text = text
    p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    p.paragraph_format.first_line_indent = Inches(first_line_indent_in)
    p.paragraph_format.widow_control = True
    if keep_with_next:
        p.paragraph_format.keep_with_next = True
    return p
