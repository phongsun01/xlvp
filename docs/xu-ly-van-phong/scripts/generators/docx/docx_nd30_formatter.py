"""Định dạng thể thức hành chính Nhà nước 10 thành phần theo Nghị định 30/2020/NĐ-CP."""
from docx.oxml import parse_xml
from docx.oxml.ns import nsdecls
from docx.shared import Inches, Pt
from docx.enum.text import WD_ALIGN_PARAGRAPH

def insert_nd30_header(doc, agency_name="ỦY BAN NHÂN DÂN TỈNH", doc_number="Số: 128/QĐ-UBND"):
    tbl = doc.add_table(rows=1, cols=2)
    tbl.autofit = False
    for cell in tbl.rows[0].cells:
        tcPr = cell._tc.get_or_add_tcPr()
        tcBorders = parse_xml(f'<w:tcBorders {nsdecls("w")}><w:top w:val="none"/><w:left w:val="none"/><w:bottom w:val="none"/><w:right w:val="none"/></w:tcBorders>')
        tcPr.append(tcBorders)
    # Left agency
    p_left = tbl.cell(0, 0).paragraphs[0]
    p_left.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r1 = p_left.add_run(agency_name + "\n")
    r1.bold = True
    p_left.add_run(doc_number)
    # Right motto
    p_right = tbl.cell(0, 1).paragraphs[0]
    p_right.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r3 = p_right.add_run("CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM\n")
    r3.bold = True
    r4 = p_right.add_run("Độc lập - Tự do - Hạnh phúc")
    r4.bold = True
    return tbl
