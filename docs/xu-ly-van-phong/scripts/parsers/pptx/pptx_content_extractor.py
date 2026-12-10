"""Phân giải đối tượng trên từng slide: Hộp chữ, Bảng biểu, Ảnh minh họa, Biểu đồ, Native Connectors."""
from pptx import Presentation
from pathlib import Path

def extract_contents(pptx_path: Path):
    prs = Presentation(str(pptx_path))
    slides_data = []
    for idx, slide in enumerate(prs.slides):
        shapes_info = []
        for shape in slide.shapes:
            shape_type = "textbox" if shape.has_text_frame else "table" if shape.has_table else "other"
            shapes_info.append({"id": shape.shape_id, "type": shape_type, "left": shape.left, "top": shape.top})
        slides_data.append({"slide_index": idx, "shapes": shapes_info})
    return slides_data
