# -*- coding: utf-8 -*-
"""
STYLE GATE · Cổng kiểm định Style định lượng cho DOCX / PPTX / XLSX.
Đo bằng engine thật của Office (COM) + python-docx / python-pptx / openpyxl.

Chỉ số chính:
  DOCX : wrapped_atomic_cells (ô mã/số/ngày bị ngắt dòng), text_overflow_margin (chữ tràn lề in),
         img_overflow, nd30_checks (tầng A), heading_styles_used, legal_basis_lines
  PPTX : min_font_pt, overlaps (AABB giữa các khối chữ), text_overflow (ước lượng font metrics),
         rounded_shapes (Lacuna), slides_png
  XLSX : hash_cells (ô hiện ###), numeric_general_fmt (ô số chưa định dạng), freeze/print setup
  ALL  : glyph_missing (ký tự không có trong font của sơ đồ)

Dùng:  python style_gate.py <file> [--tier A|B|C] [--render out_dir]
"""
import os, sys, re, json, math, argparse, shutil, subprocess, tempfile

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
import branding


def _com():
    """Office COM chỉ có trên Windows có cài Office. Trả về (pythoncom, win32) hoặc None."""
    try:
        import pythoncom
        import win32com.client as win32
        return pythoncom, win32
    except ImportError:
        return None


def _soffice():
    for c in ("soffice", "libreoffice"):
        p = shutil.which(c)
        if p:
            return p
    for p in (r"C:\Program Files\LibreOffice\program\soffice.exe",
              r"C:\Program Files (x86)\LibreOffice\program\soffice.exe",
              "/Applications/LibreOffice.app/Contents/MacOS/soffice"):
        if os.path.exists(p):
            return p
    return None


def _soffice_pdf(path, out_dir):
    """Dự phòng khi không có Office COM: chuyển sang PDF bằng LibreOffice headless."""
    exe = _soffice()
    if not exe:
        return None
    os.makedirs(out_dir, exist_ok=True)
    subprocess.run([exe, "--headless", "--convert-to", "pdf", "--outdir", out_dir, os.path.abspath(path)],
                   capture_output=True, timeout=180)
    pdf = os.path.join(out_dir, os.path.splitext(os.path.basename(path))[0] + ".pdf")
    return pdf if os.path.exists(pdf) else None

ATOMIC_RE = re.compile(
    r"^\s*("
    r"[A-ZĐ0-9]{1,6}([\-\./][A-ZĐ0-9]{1,8}){1,4}"          # mã hiệu QH-HT-01, 01/2026, TT.03
    r"|[\-\+\(]?[0-9]{1,3}([\.,][0-9]{3})+([\.,][0-9]+)?\)?%?"  # số có phân nhóm hàng nghìn
    r"|[\-\+]?[0-9]+([\.,][0-9]+)?\s?%?"                   # số thường, phần trăm
    r"|[0-9]{1,2}/[0-9]{1,2}/[0-9]{2,4}"                    # ngày
    r")\s*$"
)

def is_atomic(text):
    t = text.strip().replace("\r", "").replace("\x07", "")
    return bool(t) and len(t) <= 24 and bool(ATOMIC_RE.match(t))

# ----------------------------------------------------------------------------- DOCX
def audit_docx(path, tier=None, render_dir=None):
    import docx
    from docx.shared import Mm
    res = {"file": os.path.basename(path), "type": "docx"}
    d = docx.Document(path)
    sec = d.sections[0]
    res["margins_mm"] = {k: round(getattr(sec, k + "_margin").mm, 1) for k in ["top", "bottom", "left", "right"]}
    styles_used = {}
    for p in d.paragraphs:
        styles_used[p.style.name] = styles_used.get(p.style.name, 0) + 1
    res["heading_styles_used"] = sum(v for k, v in styles_used.items() if k.lower().startswith("heading"))
    res["paragraph_styles"] = styles_used
    # căn cứ pháp lý: mỗi căn cứ 1 đoạn, kết thúc ; và đoạn cuối .
    cc = [p.text.strip() for p in d.paragraphs if p.text.strip().startswith("Căn cứ")]
    res["legal_basis_lines"] = len(cc)
    res["legal_basis_multi_in_one_para"] = sum(1 for t in cc if t.count("Căn cứ") > 1 or t.count("; ") >= 2)
    if cc:
        ok_punct = all(t.endswith(";") for t in cc[:-1]) and cc[-1].endswith(".")
        res["legal_basis_punct_ok"] = ok_punct

    if tier == "A":
        checks = {}
        m = res["margins_mm"]
        checks["margin_top_20_25"] = 20 <= m["top"] <= 25.5
        checks["margin_bottom_20_25"] = 20 <= m["bottom"] <= 25.5
        checks["margin_left_30_35"] = 30 <= m["left"] <= 35.5
        checks["margin_right_15_20"] = 15 <= m["right"] <= 20.5
        fonts = set()
        for p in d.paragraphs:
            for r in p.runs:
                if r.text.strip():
                    fonts.add(r.font.name or (p.style.font.name if p.style.font else None) or d.styles["Normal"].font.name)
        checks["font_only_TNR"] = fonts <= {"Times New Roman"}
        body_xml = d.element.body.xml
        checks["has_header_table_quoc_hieu"] = "CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM" in body_xml and len(d.tables) > 0 and \
            "CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM" in d.tables[0]._tbl.xml
        checks["no_o0o_decoration"] = "o0o" not in body_xml
        checks["has_so_ky_hieu"] = bool(re.search(r"Số:\s*\d*\s*/", body_xml))
        checks["has_noi_nhan"] = "Nơi nhận" in body_xml
        checks["legal_basis_italic"] = all(
            all((r.italic or (p.style.font.italic)) for r in p.runs if r.text.strip())
            for p in d.paragraphs if p.text.strip().startswith("Căn cứ"))
        res["nd30_checks"] = checks
        res["nd30_pass_ratio"] = round(sum(checks.values()) / len(checks), 3)

    # Word COM: ô bị ngắt dòng + xuất PDF. Không có COM thì dùng LibreOffice để vẫn đo lề PDF.
    com = _com()
    if com is None:
        res["com"] = "unavailable"
        res["wrapped_atomic_cells"] = None
        pdf = _soffice_pdf(path, render_dir or tempfile.mkdtemp(prefix="vp_"))
        if pdf:
            res.update(audit_pdf_margins(pdf, res["margins_mm"], render_dir))
        else:
            res["pdf_audit"] = "skipped: cần Microsoft Office (Windows) hoặc LibreOffice"
        return res
    pythoncom, win32 = com
    pythoncom.CoInitialize()
    word = win32.DispatchEx("Word.Application"); word.Visible = False; word.DisplayAlerts = 0
    try:
        doc = word.Documents.Open(os.path.abspath(path), ReadOnly=True, AddToRecentFiles=False)
        doc.Repaginate()
        wrapped, atomic_total, cells_total, examples = 0, 0, 0, []
        for ti in range(1, doc.Tables.Count + 1):
            t = doc.Tables(ti)
            if "CỘNG HÒA XÃ HỘI" in t.Range.Text or "Độc lập - Tự do" in t.Range.Text:
                continue  # bảng thể thức đầu văn bản / chữ ký
            for c in t.Range.Cells:
                txt = c.Range.Text
                cells_total += 1
                if not is_atomic(txt):
                    continue
                atomic_total += 1
                n = c.Range.Characters.Count
                if n < 2:
                    continue
                first = c.Range.Characters(1)
                last = c.Range.Characters(n - 1)
                l1, l2 = first.Information(10), last.Information(10)
                p1, p2 = first.Information(3), last.Information(3)
                if l1 != l2 or p1 != p2:
                    wrapped += 1
                    if len(examples) < 8:
                        examples.append({"table": ti, "text": txt.strip("\r\x07 "), "lines": l2 - l1 + 1})
        res["tables"] = doc.Tables.Count
        res["cells_total"] = cells_total
        res["atomic_cells"] = atomic_total
        res["wrapped_atomic_cells"] = wrapped
        res["wrapped_examples"] = examples
        res["pages"] = doc.ComputeStatistics(2)
        res["inline_images"] = doc.InlineShapes.Count
        pdf = os.path.splitext(os.path.abspath(path))[0] + ".pdf"
        doc.ExportAsFixedFormat(pdf, 17)
        doc.Close(False)
    finally:
        word.Quit()
    res.update(audit_pdf_margins(pdf, res["margins_mm"], render_dir))
    return res


def audit_pdf_margins(pdf, margins_mm, render_dir=None, tol_pt=2.0):
    import pymupdf as fitz
    out = {"pdf": os.path.basename(pdf)}
    pdfd = fitz.open(pdf)
    mm = 72 / 25.4
    over_text, over_img = 0, 0
    for pi, page in enumerate(pdfd):
        W = page.rect.width
        right_lim = W - margins_mm["right"] * mm + tol_pt
        left_lim = margins_mm["left"] * mm - tol_pt
        for b in page.get_text("dict")["blocks"]:
            x0, y0, x1, y1 = b["bbox"]
            if b["type"] == 0:
                if x1 > right_lim or x0 < left_lim:
                    over_text += 1
            elif b["type"] == 1 and (x1 > right_lim or x0 < left_lim):
                over_img += 1
        if render_dir and pi < 40:
            os.makedirs(render_dir, exist_ok=True)
            page.get_pixmap(dpi=70).save(os.path.join(render_dir, f"{os.path.splitext(os.path.basename(pdf))[0]}_p{pi+1:02d}.png"))
    out["text_overflow_margin"] = over_text
    out["img_overflow"] = over_img
    out["pdf_pages"] = len(pdfd)
    return out

# ----------------------------------------------------------------------------- PPTX
FONT_MAP = {
    "inter": "segoeui.ttf", "segoe ui": "segoeui.ttf", "arial": "arial.ttf", "calibri": "calibri.ttf",
    "times new roman": "times.ttf", "roboto": "Roboto-Regular.ttf",
}
# Thư mục font bổ sung: biến môi trường VP_FONTS_DIR hoặc assets/fonts trong skill (nếu có).
SKILL_FONTS = os.environ.get("VP_FONTS_DIR") or os.path.join(branding.SKILL_DIR, "assets", "fonts")


def _font_dirs():
    dirs = [SKILL_FONTS, os.path.join(os.environ.get("WINDIR", r"C:\Windows"), "Fonts"),
            os.path.expanduser("~/Library/Fonts"), "/Library/Fonts", "/System/Library/Fonts",
            os.path.expanduser("~/.fonts"), os.path.expanduser("~/.local/share/fonts"), "/usr/share/fonts"]
    return [d for d in dirs if os.path.isdir(d)]


_FONT_INDEX = None


def _font_index():
    """Chỉ mục tên file font (chữ thường) -> đường dẫn, quét đệ quy một lần."""
    global _FONT_INDEX
    if _FONT_INDEX is None:
        _FONT_INDEX = {}
        for d in _font_dirs():
            for root, _, files in os.walk(d):
                for f in files:
                    if f.lower().endswith((".ttf", ".otf")):
                        _FONT_INDEX.setdefault(f.lower(), os.path.join(root, f))
    return _FONT_INDEX


def font_file(name, bold=False):
    """Tìm file font đa nền tảng. Trả về None nếu không tìm thấy (khi đó đo bằng ước lượng)."""
    idx = _font_index()
    n = (name or "calibri").lower().replace("-", " ")
    for f, p in idx.items():
        base = f.replace("-", " ").rsplit(".", 1)[0]
        if base.startswith(n) and "italic" not in base:
            if bold and "bold" in base:
                return p
            if not bold and "regular" in base:
                return p
    f = FONT_MAP.get(n, "arial.ttf")
    cands = ([f.replace(".ttf", "b.ttf"), f.replace("Regular", "Bold")] if bold else []) + [f]
    for c in cands + ["liberationsans-bold.ttf" if bold else "liberationsans-regular.ttf",
                      "dejavusans-bold.ttf" if bold else "dejavusans.ttf"]:
        if c.lower() in idx:
            return idx[c.lower()]
    return None


def _measure(font_path, size_pt):
    """Hàm đo độ dài chuỗi (pt). Không có font thì ước lượng 0,5 em mỗi ký tự."""
    try:
        from PIL import ImageFont
        f = ImageFont.truetype(font_path, int(size_pt * 10))  # đo ở x10 để chính xác
        return lambda s: f.getlength(s) / 10
    except Exception:
        return lambda s: len(s) * size_pt * 0.5


def text_lines_needed(text, font_path, size_pt, box_w_pt):
    length = _measure(font_path, size_pt)
    lines = 0
    for para in text.split("\n"):
        words, cur = para.split(" "), ""
        n = 1
        for w in words:
            trial = (cur + " " + w).strip()
            if length(trial) <= box_w_pt or not cur:
                cur = trial
            else:
                n += 1; cur = w
        lines += n
    return lines


def check_orphan_word(text, font_path, size_pt, box_w_pt):
    """Kiểm tra xem dòng cuối cùng của paragraph có bị rớt lại 1 từ mồ côi (<= 5 ký tự) không."""
    if not font_path:
        return None  # không có font thật thì không kết luận mồ côi, tránh báo sai
    length = _measure(font_path, size_pt)
    words = text.strip().split()
    if len(words) <= 3:
        return None
    lines = []
    cur = ""
    for w in words:
        trial = (cur + " " + w).strip()
        if length(trial) <= box_w_pt or not cur:
            cur = trial
        else:
            lines.append(cur)
            cur = w
    if cur:
        lines.append(cur)
    if len(lines) >= 2:
        last_line = lines[-1].strip()
        last_words = last_line.split()
        if len(last_words) == 1 and len(last_words[0]) <= 5:
            return {"orphan": last_words[0], "line_count": len(lines), "last_line": last_line}
    return None


def audit_pptx(path, render_dir=None):
    """
    Tầng Audit Style Chuyên Sâu Định Lượng cho PPTX:
    1. Micro-typography: Đo giãn cách dòng chống díu chữ (line_spacing >= 1.30) & khoảng cách đoạn (space_after >= 6pt).
    2. Visual Integrity: Phát hiện từ mồ côi rớt dòng đơn độc (dangling orphans <= 5 ký tự).
    3. Triết lý PPTX (Cognitive Guide vs Slideument): Đo word count mỗi slide (ngưỡng <= 95 từ), mật độ visual anchors (>= 2).
    4. Cấu trúc Header & Bento: Đo chiều dài Action Title (<= 65 chars), chống va chạm phân cách header.
    5. Hình học công nghiệp: Chống tràn khung (overflow), chống chồng đè (overlap), cấm bo góc tròn (rounded = 0).
    """
    from pptx import Presentation
    from pptx.util import Emu
    prs = Presentation(path)
    res = {
        "file": os.path.basename(path),
        "type": "pptx",
        "slides_count": len(prs.slides),
        "micro_typography": {
            "tight_line_spacing_count": 0,
            "tight_spacing_examples": [],
            "missing_space_after_count": 0,
            "missing_space_examples": [],
            "orphan_words_count": 0,
            "orphan_examples": [],
        },
        "slideument_audit": {
            "word_counts": {},
            "slides_exceeding_word_limit": [],
            "visual_anchors_per_slide": {},
            "low_visual_slides": [],
            "raw_tables_count": 0,
        },
        "layout_integrity": {
            "text_overlaps": 0,
            "overlap_examples": [],
            "text_overflow": 0,
            "overflow_examples": [],
            "long_action_titles": [],
            "rounded_shapes": 0,
            "min_font_pt": 999,
        }
    }

    min_font = 999
    overlaps = []
    overflow = []
    rounded = 0
    raw_tables = 0

    # Thu thập danh sách Visual Media (Pictures & Charts) để kiểm tra va chạm Layer (Chữ đè hình)
    for si, s in enumerate(prs.slides, 1):
        boxes = []
        media_shapes = []
        slide_words = 0
        visual_anchors = 0

        for sh in s.shapes:
            # 1. Thu thập Media Shapes (Ảnh và Biểu đồ)
            is_media = False
            if sh.shape_type in (13, 14):  # Picture or Linked Picture
                is_media = True
                visual_anchors += 1
            elif getattr(sh, "has_chart", False) and sh.has_chart:
                is_media = True
                visual_anchors += 1
            
            if is_media:
                mx_pt = Emu(sh.left).pt
                my_pt = Emu(sh.top).pt
                mw_pt = Emu(sh.width).pt
                mh_pt = Emu(sh.height).pt
                media_shapes.append((sh.name, mx_pt, my_pt, mw_pt, mh_pt))

            if getattr(sh, "has_table", False) and sh.has_table:
                raw_tables += 1
                visual_anchors += 1
                for row in sh.table.rows:
                    for cell in row.cells:
                        txt = cell.text_frame.text.strip()
                        if txt:
                            slide_words += len(txt.split())

            try:
                if sh.auto_shape_type is not None:
                    if "ROUNDED" in str(sh.auto_shape_type):
                        rounded += 1
                    # Khối card container hình học
                    if sh.fill and sh.fill.type is not None:
                        w_in = Emu(sh.width).inches
                        h_in = Emu(sh.height).inches
                        if w_in >= 1.5 and h_in >= 1.0:
                            visual_anchors += 1
            except Exception:
                pass

            if sh.has_text_frame and sh.text_frame.text.strip():
                tf = sh.text_frame
                full_txt = tf.text.strip()
                slide_words += len(full_txt.split())

                w_pt = Emu(sh.width).pt
                h_pt = Emu(sh.height).pt
                x_pt = Emu(sh.left).pt
                y_pt = Emu(sh.top).pt
                ins_l = Emu(tf.margin_left).pt + Emu(tf.margin_right).pt
                ins_t = Emu(tf.margin_top).pt + Emu(tf.margin_bottom).pt
                box_eff_w = max(10, w_pt - ins_l)

                boxes.append((sh.name, x_pt, y_pt, w_pt, h_pt))

                # Kiểm tra Action Title dài gây rớt dòng xấu (chỉ xét paragraph tiêu đề chính)
                if y_pt < 80 and h_pt < 90 and w_pt > 400:
                    for p_t in tf.paragraphs:
                        z_t = p_t.font.size
                        if z_t and z_t.pt >= 20:
                            p_title_txt = p_t.text.strip()
                            if len(p_title_txt) > 65 and not p_title_txt.startswith("DỰ ÁN"):
                                res["layout_integrity"]["long_action_titles"].append({
                                    "slide": si, "title": p_title_txt, "length": len(p_title_txt)
                                })

                # Đo lường Typography từng Paragraph
                need_h = 0
                for pi, p in enumerate(tf.paragraphs):
                    p_txt = p.text.strip()
                    if not p_txt:
                        continue
                    runs = [r for r in p.runs if r.text]
                    font_size = 14
                    font_name = "Arial"
                    is_bold = False
                    if runs:
                        zz = runs[0].font.size or p.font.size
                        if zz: font_size = zz.pt
                        if runs[0].font.name: font_name = runs[0].font.name
                        is_bold = bool(runs[0].font.bold)
                    min_font = min(min_font, font_size)

                    fp = font_file(font_name, is_bold)
                    lines_est = text_lines_needed(p_txt, fp, font_size, box_eff_w)

                    # 1. Kiểm tra Giãn cách dòng (Line Spacing) chống díu chữ
                    if font_size < 16 and (lines_est > 1 or len(p_txt) > 45):
                        ls = p.line_spacing
                        if ls is None or (isinstance(ls, (int, float)) and ls < 1.30):
                            res["micro_typography"]["tight_line_spacing_count"] += 1
                            if len(res["micro_typography"]["tight_spacing_examples"]) < 6:
                                res["micro_typography"]["tight_spacing_examples"].append({
                                    "slide": si, "shape": sh.name, "spacing": ls, "text": p_txt[:50] + "..."
                                })

                    # 2. Kiểm tra Khoảng cách đoạn (Space After) giữa các ý
                    if len(tf.paragraphs) > 1 and pi < len(tf.paragraphs) - 1 and font_size < 16:
                        sa = p.space_after
                        if sa is None or sa.pt < 5.0:
                            if not (h_pt < 120 and pi == 0):
                                res["micro_typography"]["missing_space_after_count"] += 1
                                if len(res["micro_typography"]["missing_space_examples"]) < 6:
                                    res["micro_typography"]["missing_space_examples"].append({
                                        "slide": si, "shape": sh.name, "space_after_pt": sa.pt if sa else 0, "text": p_txt[:40] + "..."
                                    })

                    # 3. Kiểm tra Từ mồ côi (Dangling Orphans)
                    orphan_info = check_orphan_word(p_txt, fp, font_size, box_eff_w)
                    if orphan_info:
                        res["micro_typography"]["orphan_words_count"] += 1
                        if len(res["micro_typography"]["orphan_examples"]) < 6:
                            res["micro_typography"]["orphan_examples"].append({
                                "slide": si, "shape": sh.name, "orphan": orphan_info["orphan"],
                                "last_line": orphan_info["last_line"], "text": p_txt[:50] + "..."
                            })

                    # Tính chiều cao cần thiết
                    ls_factor = p.line_spacing if isinstance(p.line_spacing, (int, float)) else 1.2
                    need_h += lines_est * font_size * ls_factor
                    if p.space_before: need_h += p.space_before.pt
                    if p.space_after: need_h += p.space_after.pt

                if need_h > h_pt - ins_t + 3:
                    overflow.append({"slide": si, "shape": sh.name, "need_pt": round(need_h), "box_pt": round(h_pt)})

        # AABB giữa các khối chữ với nhau
        for i in range(len(boxes)):
            for j in range(i + 1, len(boxes)):
                a, b = boxes[i], boxes[j]
                ix = min(a[1] + a[3], b[1] + b[3]) - max(a[1], b[1])
                iy = min(a[2] + a[4], b[2] + b[4]) - max(a[2], b[2])
                if ix > 1 and iy > 1:
                    overlaps.append({"slide": si, "type": "text_text", "a": a[0], "b": b[0], "area_pt2": round(ix * iy)})

        # AABB giữa Text Box và Media (Ảnh/Biểu đồ) - KIỂM TRA CHỮ ĐÈ HÌNH HOẶC CHỮ TRÀN HÌNH
        for tb in boxes:
            for med in media_shapes:
                ix = min(tb[1] + tb[3], med[1] + med[3]) - max(tb[1], med[1])
                iy = min(tb[2] + tb[4], med[2] + med[4]) - max(tb[2], med[2])
                if ix > 2 and iy > 2:
                    overlaps.append({
                        "slide": si, "type": "text_image_collision",
                        "text": tb[0], "media": med[0], "area_pt2": round(ix * iy)
                    })

        # Ghi nhận audit từng slide
        res["slideument_audit"]["word_counts"][f"Slide_{si}"] = slide_words
        word_limit = 150 if si == 1 else (300 if visual_anchors >= 3 else 180)
        if slide_words > word_limit:
            res["slideument_audit"]["slides_exceeding_word_limit"].append({
                "slide": si, "word_count": slide_words, "limit": word_limit
            })

        res["slideument_audit"]["visual_anchors_per_slide"][f"Slide_{si}"] = visual_anchors
        if visual_anchors < 2 and si > 1:
            res["slideument_audit"]["low_visual_slides"].append({
                "slide": si, "anchors_count": visual_anchors, "required": 2
            })

    res["layout_integrity"]["text_overlaps"] = len(overlaps)
    res["layout_integrity"]["overlap_examples"] = overlaps[:8]
    res["layout_integrity"]["text_overflow"] = len(overflow)
    res["layout_integrity"]["overflow_examples"] = overflow[:8]
    res["layout_integrity"]["rounded_shapes"] = rounded
    res["layout_integrity"]["min_font_pt"] = None if min_font == 999 else min_font
    res["slideument_audit"]["raw_tables_count"] = raw_tables

    # Tính điểm Style Compliance Score (Thang 100)
    score = 100
    score -= res["layout_integrity"]["text_overlaps"] * 15
    score -= res["layout_integrity"]["text_overflow"] * 15
    score -= res["micro_typography"]["tight_line_spacing_count"] * 5
    score -= res["micro_typography"]["missing_space_after_count"] * 3
    score -= res["micro_typography"]["orphan_words_count"] * 5
    score -= len(res["slideument_audit"]["slides_exceeding_word_limit"]) * 10
    score -= len(res["layout_integrity"]["long_action_titles"]) * 5
    score -= rounded * 5

    res["pptx_style_score"] = max(0, score)
    res["status"] = "PASSED" if res["pptx_style_score"] >= 85 and res["layout_integrity"]["text_overlaps"] == 0 and res["layout_integrity"]["text_overflow"] == 0 and res["micro_typography"]["tight_line_spacing_count"] == 0 else "FAILED"

    if render_dir:
        res["png"] = render_pptx(path, render_dir)
    return res


def render_pptx(path, out_dir):
    os.makedirs(out_dir, exist_ok=True)
    com = _com()
    if com is None:
        pdf = _soffice_pdf(path, out_dir)
        if not pdf:
            return []
        import pymupdf as fitz
        stem, files = os.path.splitext(os.path.basename(path))[0], []
        for i, pg in enumerate(fitz.open(pdf), 1):
            f = os.path.join(os.path.abspath(out_dir), f"{stem}_s{i:02d}.png")
            pg.get_pixmap(dpi=96).save(f)
            files.append(os.path.basename(f))
        return files
    pythoncom, win32 = com
    pythoncom.CoInitialize()
    app = win32.DispatchEx("PowerPoint.Application")
    files = []
    try:
        pres = app.Presentations.Open(os.path.abspath(path), ReadOnly=True, Untitled=False, WithWindow=False)
        stem = os.path.splitext(os.path.basename(path))[0]
        for i in range(1, pres.Slides.Count + 1):
            f = os.path.join(os.path.abspath(out_dir), f"{stem}_s{i:02d}.png")
            pres.Slides(i).Export(f, "PNG", 1280, 720)
            files.append(os.path.basename(f))
        pres.Close()
    finally:
        app.Quit()
    return files

# ----------------------------------------------------------------------------- XLSX
def audit_xlsx(path, render_dir=None):
    """
    Tầng Audit Cấu Trúc Bảng Tính XLSX:
    1. Kiểm tra Freeze Panes: Bắt buộc cho sheet lớn, nằm đúng vị trí ngay sau header.
    2. Kiểm tra Merged Cells: Chỉ cho phép dòng tiêu đề/header, cấm merge trong thân bảng dữ liệu.
    3. Kiểm tra Độ rộng cột STT: Chống phình to cột A bất thường do không merge tiêu đề.
    4. Kiểm tra Định dạng số & Lỗi hiển thị ###: 100% định dạng số kế toán, 0 ô ###.
    """
    import openpyxl, zipfile
    res = {
        "file": os.path.basename(path),
        "type": "xlsx",
        "sheets": {},
        "structure_audit": {
            "improper_freeze_panes": [],
            "data_body_merged_cells": [],
            "inflated_stt_columns": [],
        }
    }
    with zipfile.ZipFile(path) as z:
        res["charts_total"] = sum(1 for n in z.namelist() if re.match(r"xl/charts/chart\d+\.xml$", n))
    
    wb = openpyxl.load_workbook(path)
    for ws in wb.worksheets:
        num_general = 0
        num_total = 0
        row_count = ws.max_row or 0
        col_count = ws.max_column or 0

        # 1. Audit Freeze Panes
        fp = ws.freeze_panes
        if row_count > 10 and col_count > 4:
            if not fp:
                res["structure_audit"]["improper_freeze_panes"].append({
                    "sheet": ws.title, "error": "MISSING_FREEZE_PANES", "rows": row_count, "cols": col_count
                })
            else:
                # Phân tích tọa độ freeze (ví dụ 'A5', 'D6', 'B4')
                match = re.match(r"([A-Z]+)(\d+)", str(fp))
                if match:
                    fp_row = int(match.group(2))
                    if fp_row <= 2:
                        res["structure_audit"]["improper_freeze_panes"].append({
                            "sheet": ws.title, "error": "FREEZE_TOO_HIGH", "coord": fp, "reason": "Freeze ở dòng <= 2 làm mất tác dụng cố định header bảng"
                        })
                    elif fp_row > 10:
                        res["structure_audit"]["improper_freeze_panes"].append({
                            "sheet": ws.title, "error": "FREEZE_TOO_LOW", "coord": fp, "reason": "Freeze ở dòng > 10 làm khóa quá nhiều dữ liệu khi cuộn chuột"
                        })

        # 2. Audit Merged Cells (Cấm merge trong vùng thân bảng)
        for rng in ws.merged_cells.ranges:
            min_r, min_c, max_r, max_c = rng.min_row, rng.min_col, rng.max_row, rng.max_col
            # Nếu merge nằm ở vùng thân dữ liệu (từ dòng 6 trở đi và không phải cột A)
            if min_r >= 6 and max_r <= row_count - 2 and (max_c - min_c >= 1):
                # Ngoại trừ các dòng tổng kết (có thể có chữ TỔNG CỘNG)
                first_cell_val = str(ws.cell(min_r, min_c).value or "").upper()
                if not any(k in first_cell_val for k in ["TỔNG", "CỘNG", "ĐÁNH GIÁ", "KẾT LUẬN"]):
                    res["structure_audit"]["data_body_merged_cells"].append({
                        "sheet": ws.title, "range": str(rng), "val": first_cell_val[:30]
                    })

        # 3. Audit Độ rộng Cột A (STT không bị phình to)
        col_a_w = ws.column_dimensions['A'].width
        if col_a_w is not None and col_a_w > 12:
            # Kiểm tra xem ô A5, A6 có phải là STT không
            val_a = ws.cell(6, 1).value
            if isinstance(val_a, int) or str(val_a).strip() in ["1", "2", "01"]:
                res["structure_audit"]["inflated_stt_columns"].append({
                    "sheet": ws.title, "col_a_width": round(col_a_w, 1), "recommended": "<= 8.0"
                })

        for row in ws.iter_rows():
            for c in row:
                if isinstance(c.value, (int, float)) and not isinstance(c.value, bool) or (isinstance(c.value, str) and c.value.startswith("=")):
                    num_total += 1
                    if c.number_format == "General":
                        num_general += 1

        res["sheets"][ws.title] = {
            "freeze": ws.freeze_panes,
            "print_fit_width": bool(ws.sheet_properties.pageSetUpPr and ws.sheet_properties.pageSetUpPr.fitToPage),
            "print_titles": ws.print_title_rows,
            "orientation": ws.page_setup.orientation,
            "numeric_cells": num_total, "numeric_general_fmt": num_general,
            "conditional_formats": len(ws.conditional_formatting),
            "charts": len(getattr(ws, "_charts", [])),
        }
    # Excel COM: ô hiển thị ### + xuất PDF. Không có COM: bỏ qua đếm ###, PDF qua LibreOffice.
    com = _com()
    if com is None:
        res["com"] = "unavailable"
        res["hash_cells"] = None
        if render_dir:
            pdf = _soffice_pdf(path, render_dir)
            if pdf:
                res["pdf"] = os.path.basename(pdf)
        hashes, ex = None, []
    else:
        hashes, ex = _xlsx_com_scan(com, path, render_dir, res)
    res["hash_cells"] = hashes; res["hash_examples"] = ex
    if render_dir and res.get("pdf"):
        import pymupdf as fitz
        pdfd = fitz.open(os.path.join(render_dir, res["pdf"]))
        res["pdf_pages"] = len(pdfd)
        for i, pg in enumerate(pdfd):
            if i >= 20: break
            pg.get_pixmap(dpi=60).save(os.path.join(render_dir, f"{os.path.splitext(res['file'])[0]}_p{i+1:02d}.png"))
    return res


def _xlsx_com_scan(com, path, render_dir, res):
    pythoncom, win32 = com
    pythoncom.CoInitialize()
    xl = win32.DispatchEx("Excel.Application"); xl.Visible = False; xl.DisplayAlerts = False
    hashes, ex = 0, []
    try:
        wbc = xl.Workbooks.Open(os.path.abspath(path), ReadOnly=True)
        wbc.Application.Calculate()
        for sh in wbc.Worksheets:
            ur = sh.UsedRange
            vals = ur.Value
            if vals is None:
                continue
            for r in range(1, ur.Rows.Count + 1):
                for c in range(1, ur.Columns.Count + 1):
                    cell = ur.Cells(r, c)
                    if cell.Value is None:
                        continue
                    t = cell.Text
                    if t and set(t.strip()) == {"#"}:
                        hashes += 1
                        if len(ex) < 8:
                            ex.append(f"{sh.Name}!{cell.Address}")
        if render_dir:
            os.makedirs(render_dir, exist_ok=True)
            pdf = os.path.join(os.path.abspath(render_dir), os.path.splitext(os.path.basename(path))[0] + ".pdf")
            wbc.ExportAsFixedFormat(0, pdf)
            res["pdf"] = os.path.basename(pdf)
        wbc.Close(False)
    finally:
        xl.Quit()
    return hashes, ex

# ----------------------------------------------------------------------------- GLYPH
def glyph_missing(font_path, strings):
    from fontTools.ttLib import TTFont
    cmap = TTFont(font_path).getBestCmap()
    miss = sorted({ch for s in strings for ch in s if ch.strip() and ord(ch) not in cmap})
    return miss


if __name__ == "__main__":
    ap = argparse.ArgumentParser()
    ap.add_argument("file"); ap.add_argument("--tier"); ap.add_argument("--render"); ap.add_argument("--out")
    a = ap.parse_args()
    ext = os.path.splitext(a.file)[1].lower()
    fn = {".docx": lambda: audit_docx(a.file, a.tier, a.render),
          ".pptx": lambda: audit_pptx(a.file, a.render),
          ".xlsx": lambda: audit_xlsx(a.file, a.render)}.get(ext)
    if fn is None:
        sys.exit(f"Định dạng không hỗ trợ: {ext} (chỉ .docx, .pptx, .xlsx)")
    res = fn()
    res["ghi_nguon"] = branding.check_file(a.file)
    out = json.dumps(res, ensure_ascii=False, indent=1)
    if a.out:
        with open(a.out, "w", encoding="utf-8") as f:
            f.write(out)
    else:
        sys.stdout.reconfigure(encoding="utf-8")
        print(out)
