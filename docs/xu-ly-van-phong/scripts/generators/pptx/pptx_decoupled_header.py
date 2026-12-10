"""Kiến trúc Header 4 phân tầng độc lập: Tracker, Action Title, Subtitle, Divider."""
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE

def insert_decoupled_header(slide, tracker="DỰ ÁN ĐẦU TƯ", action="KẾT QUẢ ĐÁNH GIÁ ĐẠT 100% TIÊU CHÍ", subtitle="Chi tiết các hạng mục"):
    # 1. Tracker
    tb_track = slide.shapes.add_textbox(Inches(0.8), Inches(0.4), Inches(11.7), Inches(0.3))
    p1 = tb_track.text_frame.paragraphs[0]
    p1.text = tracker.upper()
    p1.font.size = Pt(10)
    p1.font.bold = True
    p1.font.color.rgb = RGBColor(120, 120, 120)
    # 2. Action Title
    tb_action = slide.shapes.add_textbox(Inches(0.8), Inches(0.7), Inches(11.7), Inches(0.5))
    p2 = tb_action.text_frame.paragraphs[0]
    p2.text = action
    p2.font.size = Pt(20)
    p2.font.bold = True
    # 3. Line Divider
    line = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0.8), Inches(1.3), Inches(11.7), Pt(1))
    line.fill.solid()
    line.fill.fore_color.rgb = RGBColor(220, 220, 220)
    line.line.color.rgb = RGBColor(220, 220, 220)
    return slide
