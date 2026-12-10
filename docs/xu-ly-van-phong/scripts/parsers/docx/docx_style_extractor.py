"""Bóc tách Stylesheet & Theme từ word/styles.xml và word/theme/theme1.xml."""
import zipfile
import xml.etree.ElementTree as ET
from pathlib import Path

def extract_docx_styles(docx_path: Path):
    with zipfile.ZipFile(docx_path, 'r') as z:
        styles_xml = z.read("word/styles.xml") if "word/styles.xml" in z.namelist() else None
        theme_xml = z.read("word/theme/theme1.xml") if "word/theme/theme1.xml" in z.namelist() else None
    return {"has_styles": styles_xml is not None, "has_theme": theme_xml is not None}
