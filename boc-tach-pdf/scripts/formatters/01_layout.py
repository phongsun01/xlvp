import sys
import json
import re
from pathlib import Path
from docx import Document
from docx.shared import Mm
from docx.enum.section import WD_ORIENT
from ooxml_helpers import parse_xml, nsdecls, qn

def apply_landscape_sections(docx_path, format_spec):
    """
    Tìm marker [PAGE_MARKER_N], nếu N nằm trong nhóm landscape thì 
    áp dụng section break landscape.
    """
    orientations = format_spec.get("page_orientations", {})
    if not orientations:
        print("[INFO] Không có trang landscape. Bỏ qua.")
        return
    
    # Chuyển key từ string (JSON) sang int
    orientations = {int(k): v for k, v in orientations.items()}
    landscape_pages = sorted(orientations.keys())
    print(f"[INFO] Xử lý landscape cho trang: {landscape_pages}")

    doc = Document(str(docx_path))
    
    page_markers = {}  # {page_num: paragraph_index}
    for idx, para in enumerate(doc.paragraphs):
        text = para.text.strip()
        match = re.match(r"\[PAGE_MARKER_(\d+)\]", text)
        if match:
            page_markers[int(match.group(1))] = idx
            
    print(f"[INFO] Tìm thấy {len(page_markers)} page markers trong DOCX")
    
    if not page_markers:
        for idx, para in enumerate(doc.paragraphs):
            text = para.text.strip()
            if text.startswith("PAGE_MARKER_"):
                try:
                    num = int(text.replace("PAGE_MARKER_", "").strip("[]"))
                    page_markers[num] = idx
                except ValueError:
                    continue
                    
    if not page_markers:
        print("[WARN] Không tìm thấy page markers. Áp dụng fallback...")
        last_section = doc.sections[-1]
        last_section.orientation = WD_ORIENT.LANDSCAPE
        last_section.page_width = Mm(297)
        last_section.page_height = Mm(210)
        print(f"[OK] Section cuối → landscape (fallback)")
        doc.save(str(docx_path))
        return
        
    # Nhóm landscape pages liên tục
    groups = []
    current_group = [landscape_pages[0]]
    for i in range(1, len(landscape_pages)):
        if landscape_pages[i] == landscape_pages[i-1] + 1:
            current_group.append(landscape_pages[i])
        else:
            groups.append(current_group)
            current_group = [landscape_pages[i]]
    groups.append(current_group)
    print(f"[INFO] Nhóm landscape: {groups}")
    
    def add_sect_pr_to_para(doc_obj, marker_page, is_landscape):
        """Thêm section break vào paragraph trước marker (an toàn với mọi vị trí)."""
        if marker_page not in page_markers:
            return False
        marker_idx = page_markers[marker_page]
        if marker_idx == 0:
            # Marker ở đầu tài liệu → chèn section mới ở đầu
            section = doc_obj.sections[0]
            if is_landscape:
                section.orientation = WD_ORIENT.LANDSCAPE
                section.page_width = Mm(297)
                section.page_height = Mm(210)
            print(f"[INFO] Section break {'landscape' if is_landscape else 'portrait'} ở đầu document")
            return True
        if marker_idx >= len(doc_obj.paragraphs):
            return False
        
        prev_para = doc_obj.paragraphs[marker_idx - 1]
        pPr = prev_para._element.find(qn('w:pPr'))
        if pPr is None:
            pPr = parse_xml(f'<w:pPr {nsdecls("w")}/>')
            prev_para._element.insert(0, pPr)
        
        for old in pPr.findall(qn('w:sectPr')):
            pPr.remove(old)
        
        margins_pt = format_spec.get("margins_pt", {})
        top_tw = int(round(margins_pt.get("top", 56.7) * 20))
        bottom_tw = int(round(margins_pt.get("bottom", 56.7) * 20))
        left_tw = int(round(margins_pt.get("left", 85.05) * 20))
        right_tw = int(round(margins_pt.get("right", 56.7) * 20))

        if is_landscape:
            sectPr = parse_xml(f'''<w:sectPr {nsdecls("w")}>
                <w:pgSz w:w="16838" w:h="11906" w:orient="landscape"/>
                <w:pgMar w:top="{top_tw}" w:right="{left_tw}" w:bottom="{bottom_tw}" 
                         w:left="{right_tw}" w:header="454" w:footer="454"/>
            </w:sectPr>''')
        else:
            sectPr = parse_xml(f'''<w:sectPr {nsdecls("w")}>
                <w:pgSz w:w="11906" w:h="16838"/>
                <w:pgMar w:top="{top_tw}" w:right="{right_tw}" w:bottom="{bottom_tw}" 
                         w:left="{left_tw}" w:header="454" w:footer="454"/>
            </w:sectPr>''')
        pPr.append(sectPr)
        print(f"[OK] Section break {'landscape' if is_landscape else 'portrait'} KẾT THÚC trước trang {marker_page}")
        return True
    
    for group in groups:
        first_page = group[0]
        last_page = group[-1]
        
        # Kết thúc khối portrait trước landscape group
        if first_page in page_markers:
            add_sect_pr_to_para(doc, first_page, is_landscape=False)
        
        # Kết thúc khối landscape trước trang tiếp theo
        next_page = last_page + 1
        if next_page in page_markers:
            add_sect_pr_to_para(doc, next_page, is_landscape=True)
        else:
            last_section = doc.sections[-1]
            last_section.orientation = WD_ORIENT.LANDSCAPE
            last_section.page_width = Mm(297)
            last_section.page_height = Mm(210)
            print(f"[OK] Section cuối → landscape")
            
    # Xóa markers và số trang thừa
    markers_to_remove = []
    for idx, para in enumerate(doc.paragraphs):
        text = para.text.strip()
        match = re.match(r"\[?PAGE_MARKER_(\d+)\]?", text)
        if match:
            markers_to_remove.append(para)
            page_num = int(match.group(1))
            
            # Kiểm tra xem đoạn không rỗng tiếp theo có phải là số trang tương ứng hay không
            next_idx = idx + 1
            while next_idx < len(doc.paragraphs) and not doc.paragraphs[next_idx].text.strip():
                next_idx += 1
            if next_idx < len(doc.paragraphs):
                next_para = doc.paragraphs[next_idx]
                next_text = next_para.text.strip()
                if next_text == str(page_num):
                    markers_to_remove.append(next_para)
            
    for para in markers_to_remove:
        parent = para._element.getparent()
        if parent is not None:
            parent.remove(para._element)
            
    print(f"[INFO] Đã xóa {len(markers_to_remove)} page markers và số trang thừa")
    doc.save(str(docx_path))

if __name__ == '__main__':
    if len(sys.argv) < 3:
        print("Usage: python 01_layout.py <input_docx> <format_spec.json>")
        sys.exit(1)
        
    input_docx = Path(sys.argv[1])
    format_spec_path = Path(sys.argv[2])
    
    with open(format_spec_path, "r", encoding="utf-8") as f:
        format_spec = json.load(f)
        
    print("[INFO] Bước 1: Áp dụng layout trang (Orientation, Page Markers)...")
    apply_landscape_sections(input_docx, format_spec)
    print("[OK] Xong Layer 1.")
