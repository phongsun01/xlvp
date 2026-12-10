"""Dựng thẻ thông số Metric Card số liệu lớn 24-28pt và nhãn giải thích."""
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE

def add_metric_card(slide, left, top, width, height, value_text: str, label_text: str, bg_rgb=(245, 247, 250)):
    # Container box
    card = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, left, top, width, height)
    card.fill.solid()
    card.fill.fore_color.rgb = RGBColor(*bg_rgb)
    card.line.color.rgb = RGBColor(210, 215, 225)
    # Big Number
    tf = card.text_frame
    tf.word_wrap = True
    p1 = tf.paragraphs[0]
    p1.text = value_text
    p1.font.size = Pt(28)
    p1.font.bold = True
    p1.font.color.rgb = RGBColor(20, 35, 60)
    # Label
    p2 = tf.add_paragraph()
    p2.text = label_text
    p2.font.size = Pt(11)
    p2.font.color.rgb = RGBColor(100, 110, 125)
    return card
