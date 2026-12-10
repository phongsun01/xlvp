"""Biên dịch công thức toán học LaTeX sang native Microsoft OMML Cambria Math."""
from docx.oxml import parse_xml

def insert_omml_equation(paragraph, omml_xml_str: str):
    omml_elem = parse_xml(omml_xml_str)
    paragraph._p.append(omml_elem)
    return paragraph
