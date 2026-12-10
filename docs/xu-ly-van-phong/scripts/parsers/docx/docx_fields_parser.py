"""Giải mã mã trường logic động (TOC, cross-references, số trang PAGE/NUMPAGES)."""
import zipfile
import xml.etree.ElementTree as ET
from pathlib import Path

def parse_fields(docx_path: Path):
    fields = []
    with zipfile.ZipFile(docx_path, 'r') as z:
        if "word/document.xml" in z.namelist():
            tree = ET.fromstring(z.read("word/document.xml"))
            for elem in tree.iter():
                if elem.tag.endswith("instrText"):
                    fields.append(elem.text)
    return fields
