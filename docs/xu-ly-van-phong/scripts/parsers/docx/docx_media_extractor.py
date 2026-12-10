"""Trích xuất media, drawings, bookmarks, hyperlinks từ gói OpenXML."""
import zipfile
from pathlib import Path

def extract_media(docx_path: Path, output_dir: Path):
    output_dir.mkdir(parents=True, exist_ok=True)
    extracted = []
    with zipfile.ZipFile(docx_path, 'r') as z:
        for name in z.namelist():
            if name.startswith("word/media/"):
                z.extract(name, output_dir)
                extracted.append(name)
    return extracted
