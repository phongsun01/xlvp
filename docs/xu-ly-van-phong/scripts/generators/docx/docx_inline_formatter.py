"""Định dạng nội dòng & Chống rách số: cấy khoảng trắng không ngắt \u00a0, \u202f và noWrap."""
import re

def protect_non_breaking(text: str, is_iso: bool = False) -> str:
    space_char = "\u202f" if is_iso else "\u00a0"
    # Tiền tệ, tỷ lệ, số âm
    text = re.sub(r'(\d+)\s+(VNĐ|đồng|USD|tỷ|triệu|%)', f'\\1{space_char}\\2', text)
    text = re.sub(r'-\s*(\d+)', f'-{space_char}\\1', text)
    return text
