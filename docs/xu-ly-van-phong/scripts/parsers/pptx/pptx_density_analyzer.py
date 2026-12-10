"""Phân tích mật độ nhận thức: đếm số từ, số ký tự, số khối shape trên từng slide để nhận diện slideument."""
from pptx import Presentation
from pathlib import Path

def analyze_density(pptx_path: Path):
    prs = Presentation(str(pptx_path))
    density_report = []
    for idx, slide in enumerate(prs.slides):
        total_words = 0
        for shape in slide.shapes:
            if shape.has_text_frame:
                for p in shape.text_frame.paragraphs:
                    total_words += len(p.text.split())
        density_report.append({
            "slide_index": idx + 1,
            "word_count": total_words,
            "status": "PASS" if total_words <= 140 else "OVERFLOW"
        })
    return density_report
