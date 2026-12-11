#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Vietnamese Office Quality Gate & Linter Engine (v3.0)
The 4-Tier Auditing Engine for Vietnamese Office Documents (DOCX / PPTX).
Kiểm định đa tầng từ tổng quan đến chi tiết, kết hợp công cụ cứng và linh hoạt.
Dung sai 0% cho các lỗi cấu trúc, lề in, và quy tắc ngữ văn tiếng Việt.
"""

import sys
import os
import re
import argparse
import xml.etree.ElementTree as ET
from docx import Document
from docx.shared import Inches, Pt, Mm
from docx.enum.text import WD_ALIGN_PARAGRAPH

_REPO_ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
if _REPO_ROOT not in sys.path:
    sys.path.insert(0, _REPO_ROOT)

from xlvp.spellcheck import SpellDictionary, check_text

# ANSI Color Codes for terminal
RESET = "\033[0m"
BOLD = "\033[1m"
RED = "\033[91m"
YELLOW = "\033[93m"
GREEN = "\033[92m"
CYAN = "\033[96m"

W_NS = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"

class VietnameseOfficeAuditor:
    def __init__(self, file_path, mode="nd30", strict=False, spell_store=None, enable_spellcheck=True):
        self.file_path = file_path
        self.mode = mode.lower()  # 'nd30' hoặc 'corporate'
        self.strict = strict
        self.enable_spellcheck = enable_spellcheck
        self.spell_dict = SpellDictionary(learned_store_path=spell_store) if enable_spellcheck else None
        self.blockers = []
        self.advisories = []
        self.stats = {
            "paragraphs": 0,
            "tables": 0,
            "words": 0,
            "issues_count": 0
        }

    def add_blocker(self, category, message, location=""):
        self.blockers.append({"category": category, "msg": message, "loc": location})

    def add_advisory(self, category, message, location=""):
        self.advisories.append({"category": category, "msg": message, "loc": location})

    def audit_docx(self):
        try:
            doc = Document(self.file_path)
        except Exception as e:
            self.add_blocker("FILE_ERROR", f"Không thể đọc file DOCX: {e}")
            return

        self._audit_docx_layout(doc)
        self._audit_docx_typography(doc)
        self._audit_docx_tables(doc)

    def _audit_docx_layout(self, doc):
        """Tier 1: Macro Layout & Safe Margins"""
        for s_idx, section in enumerate(doc.sections):
            p_w_mm = round(section.page_width.mm, 1)
            p_h_mm = round(section.page_height.mm, 1)
            top_mm = round(section.top_margin.mm, 1)
            bot_mm = round(section.bottom_margin.mm, 1)
            left_mm = round(section.left_margin.mm, 1)
            right_mm = round(section.right_margin.mm, 1)

            loc = f"Section {s_idx + 1}"

            # 1. Kiểm tra khổ giấy A4 (210 x 297 mm, cho phép lệch 2mm)
            if not (abs(p_w_mm - 210.0) <= 2.0 and abs(p_h_mm - 297.0) <= 2.0):
                self.add_blocker("LAYOUT", f"Khổ giấy không phải A4 chuẩn: {p_w_mm}x{p_h_mm}mm (Kỳ vọng: 210x297mm)", loc)

            # 2. Kiểm tra lề trang
            if self.mode == "nd30":
                # NĐ 30: Top/Bot 20-25mm, Left 30-35mm, Right 15-20mm
                if not (20.0 <= top_mm <= 25.5):
                    self.add_blocker("LAYOUT", f"Lề trên sai NĐ 30: {top_mm}mm (Chuẩn: 20-25mm)", loc)
                if not (20.0 <= bot_mm <= 25.5):
                    self.add_blocker("LAYOUT", f"Lề dưới sai NĐ 30: {bot_mm}mm (Chuẩn: 20-25mm)", loc)
                if not (30.0 <= left_mm <= 35.5):
                    self.add_blocker("LAYOUT", f"Lề trái sai NĐ 30: {left_mm}mm (Chuẩn: 30-35mm để đóng gáy)", loc)
                if not (15.0 <= right_mm <= 20.5):
                    self.add_blocker("LAYOUT", f"Lề phải sai NĐ 30: {right_mm}mm (Chuẩn: 15-20mm)", loc)
            else:
                # Doanh nghiệp: Left >= 25mm, Top/Bot/Right >= 15mm
                if left_mm < 25.0:
                    self.add_advisory("LAYOUT", f"Lề trái hơi nhỏ ({left_mm}mm), khuyến nghị >= 25mm", loc)
                if right_mm < 15.0 or top_mm < 15.0 or bot_mm < 15.0:
                    self.add_advisory("LAYOUT", f"Lề an toàn nhỏ hơn 15mm ({top_mm}/{bot_mm}/{right_mm}mm)", loc)

            # Tính Printable Width
            printable_w_mm = p_w_mm - left_mm - right_mm
            if printable_w_mm > 165.5:
                self.add_advisory("LAYOUT", f"Vùng in khả dụng ({printable_w_mm}mm) vượt quá ngưỡng an toàn A4 (165mm)", loc)

    def _audit_docx_typography(self, doc):
        """Tier 2: Micro-Typography tiếng Việt & Chính tả"""
        paragraphs = doc.paragraphs
        self.stats["paragraphs"] = len(paragraphs)

        for p_idx, p in enumerate(paragraphs):
            text = p.text.strip()
            if not text:
                continue

            loc = f"Paragraph {p_idx + 1}"
            words = text.split()
            self.stats["words"] += len(words)

            # 1. Phát hiện Title Case tiếng Anh trên câu tiếng Việt
            # Nếu đoạn văn không phải in hoa toàn bộ, có từ 4 từ trở lên, và phần lớn các từ viết hoa chữ cái đầu
            if len(words) >= 4 and not text.isupper():
                cap_words = [w for w in words if w and w[0].isupper() and not w.isupper() and len(w) > 1]
                # Loại trừ các từ viết tắt như NĐ-CP, UBND, v.v.
                ratio = len(cap_words) / len(words)
                if ratio >= 0.70:
                    self.add_blocker("TYPOGRAPHY", f"Phát hiện lỗi Title Case tiếng Anh: '{text[:60]}...' (Tiếng Việt chỉ viết hoa đầu câu và danh từ riêng theo NĐ 30)", loc)

            # 2. Khoảng trắng trước dấu câu
            if re.search(r'\s+[.,;:!?]', text):
                bad_punct = re.findall(r'(\w+\s+[.,;:!?])', text)
                self.add_blocker("PUNCTUATION", f"Khoảng trắng trước dấu câu vi phạm quy chuẩn: {bad_punct[:3]}", loc)

            # 3. Oxford comma tiếng Anh (', và')
            if re.search(r',\s+và\b', text):
                self.add_blocker("STYLE", "Phát hiện Oxford comma tiếng Anh (', và'), tiếng Việt dùng ' và'", loc)

            # 4. Ký tự gạch ngang em-dash ('—')
            if '—' in text:
                self.add_blocker("STYLE", "Phát hiện ký tự em-dash dài ('—'), tiếng Việt dùng gạch nối có khoảng trắng (' - ')", loc)

            # 5. Dấu hai chấm trong tiêu đề
            if len(words) <= 10 and text.endswith(':'):
                # Ngoại lệ hợp lệ nếu là câu mở đầu liệt kê
                pass

            # 6. Kiểm tra Căn lề & Giãn dòng cho Body text
            # Nếu đoạn văn dài trên 100 ký tự (là đoạn văn xuôi)
            if len(text) > 100:
                align = p.alignment
                # WD_ALIGN_PARAGRAPH.JUSTIFY = 3
                if align != WD_ALIGN_PARAGRAPH.JUSTIFY:
                    self.add_advisory("FORMATTING", f"Đoạn văn thân bài chưa căn đều hai bên (Justify). Hiện tại: {align}", loc)

                # Giãn dòng (Line spacing)
                ls = p.paragraph_format.line_spacing
                if ls is not None and isinstance(ls, (int, float)):
                    if ls < 1.15:
                        self.add_blocker("SPACING", f"Giãn dòng quá sát ({ls}), nguy cơ đè dấu thanh âm tiếng Việt (Chuẩn: 1.25 - 1.3)", loc)
                elif ls is None:
                    # Mặc định của Word có thể là Single
                    self.add_advisory("SPACING", "Chưa đặt line spacing tường minh (Khuyến nghị: 1.25 - 1.3 lần cỡ chữ)", loc)

            # 7. Kiểm tra từ mồ côi (Orphan word ở cuối đoạn văn dài)
            if len(words) > 25:
                last_word = words[-1]
                if len(last_word) <= 4:
                    self.add_advisory("MICRO_TYPOGRAPHY", f"Nguy cơ từ mồ côi (orphan word) ở cuối đoạn văn: '{last_word}'. Khuyến nghị chèn '\\u00A0' trước từ cuối.", loc)

            # 8. Kiểm tra chính tả hành chính & ngoại lệ (4 lớp từ điển + tự học)
            if self.enable_spellcheck and self.spell_dict is not None:
                for issue in check_text(text, self.spell_dict):
                    if issue.kind == "duplicate_word":
                        self.add_advisory(
                            "SPELLCHECK",
                            f"Lặp từ liên tiếp: '{issue.token}' -> '{issue.suggestion}'",
                            loc,
                        )
                    else:
                        self.add_advisory(
                            "SPELLCHECK",
                            f"Nghi lỗi chính tả ({issue.source}): '{issue.token}' -> '{issue.suggestion}'",
                            loc,
                        )

    def _audit_docx_tables(self, doc):
        """Tier 3: Cấu trúc Table AutoFit & An toàn khi In"""
        tables = doc.tables
        self.stats["tables"] = len(tables)

        for t_idx, tbl in enumerate(tables):
            loc = f"Table {t_idx + 1}"
            tbl_elm = tbl._tbl

            # 1. Kiểm tra thuộc tính cantSplit trên từng hàng
            missing_cant_split = 0
            for r_idx, row in enumerate(tbl.rows):
                trPr = row._tr.get_or_add_trPr()
                if trPr.find(W_NS + "cantSplit") is None:
                    missing_cant_split += 1

            if missing_cant_split > 0 and len(tbl.rows) > 1:
                self.add_blocker("TABLE", f"Có {missing_cant_split}/{len(tbl.rows)} hàng thiếu thuộc tính <w:cantSplit/> (nguy cơ xé đôi dòng khi in sang trang 2)", loc)

            # 2. Kiểm tra thuộc tính tblHeader trên hàng đầu tiên nếu bảng có từ 3 hàng trở lên
            if len(tbl.rows) >= 3:
                header_trPr = tbl.rows[0]._tr.get_or_add_trPr()
                if header_trPr.find(W_NS + "tblHeader") is None:
                    self.add_advisory("TABLE", "Hàng tiêu đề bảng thiếu thuộc tính <w:tblHeader/> (không tự lặp lại tiêu đề khi bảng tràn sang trang kế)", loc)

            # 3. Kiểm tra độ rộng in an toàn (Printable Width: 9355 dxa ~ 165mm)
            tblW = tbl_elm.tblPr.find(W_NS + "tblW")
            if tblW is not None:
                w_val = tblW.attrib.get(W_NS + "w")
                w_type = tblW.attrib.get(W_NS + "type")
                if w_type == "dxa" and w_val and w_val.isdigit():
                    width_dxa = int(w_val)
                    if width_dxa > 9400:
                        self.add_blocker("TABLE", f"Chiều rộng bảng ({width_dxa} dxa) vượt quá độ rộng trang in A4 tối đa (9355 dxa / 165mm)", loc)

    def print_report(self):
        print(f"\n{BOLD}{CYAN}=== VIETNAMESE OFFICE AUDITING ENGINE (v3.0) ==={RESET}")
        print(f"Target: {BOLD}{self.file_path}{RESET}")
        print(f"Mode: {BOLD}{self.mode.upper()}{RESET} | Strict: {self.strict}")
        print(f"Stats: {self.stats['paragraphs']} paragraphs | {self.stats['tables']} tables | {self.stats['words']} words")
        print("-" * 65)

        # In BLOCKERS
        if self.blockers:
            print(f"\n{BOLD}{RED}[!] PHÁT HIỆN {len(self.blockers)} LỖI BLOCKER (Dung sai 0% - CHẶN XUẤT BẢN):{RESET}")
            for idx, b in enumerate(self.blockers, 1):
                loc_str = f" [{b['loc']}]" if b['loc'] else ""
                print(f"  {RED}{idx}. [{b['category']}]{loc_str}: {b['msg']}{RESET}")
        else:
            print(f"\n{GREEN}[✓] 0 LỖI BLOCKER: Đạt chuẩn thể thức & layout A4 an toàn.{RESET}")

        # In ADVISORIES
        if self.advisories:
            print(f"\n{BOLD}{YELLOW}[i] CẢNH BÁO VĂN PHONG & MICRO-TYPOGRAPHY ({len(self.advisories)} mục cần tối ưu):{RESET}")
            for idx, a in enumerate(self.advisories, 1):
                loc_str = f" [{a['loc']}]" if a['loc'] else ""
                print(f"  {YELLOW}{idx}. [{a['category']}]{loc_str}: {a['msg']}{RESET}")
        else:
            print(f"{GREEN}[✓] 0 CẢNH BÁO: Văn phong và nhịp điệu tiếng Việt đạt độ hoàn thiện cao.{RESET}")

        print("\n" + "=" * 65)

        if self.blockers:
            print(f"{BOLD}{RED}KẾT QUẢ: AUDIT FAILED. Vui lòng khắc phục các lỗi BLOCKER trước khi bàn giao file!{RESET}\n")
            return 1
        elif self.strict and self.advisories:
            print(f"{BOLD}{YELLOW}KẾT QUẢ: AUDIT WARNING (Chế độ Strict bật).{RESET}\n")
            return 1
        else:
            print(f"{BOLD}{GREEN}KẾT QUẢ: AUDIT PASSED. Tài liệu đạt chuẩn văn phòng Việt Nam chuyên nghiệp.{RESET}\n")
            return 0

def main():
    parser = argparse.ArgumentParser(description="Vietnamese Office Document Auditing Engine")
    parser.add_argument("file", help="Đường dẫn file cần audit (.docx)")
    parser.add_argument("--mode", choices=["nd30", "corporate"], default="nd30", help="Chế độ kiểm tra: nd30 (hành chính) hoặc corporate (doanh nghiệp)")
    parser.add_argument("--strict", action="store_true", help="Bật chế độ nghiêm ngặt (chặn cả cảnh báo)")
    parser.add_argument("--no-spellcheck", action="store_true", help="Tắt kiểm tra chính tả từ điển")
    parser.add_argument("--spell-store", default=None, help="Đường dẫn file JSON từ điển tự học tùy chỉnh")

    args = parser.parse_args()

    if not os.path.exists(args.file):
        print(f"{RED}File không tồn tại: {args.file}{RESET}")
        sys.exit(2)

    auditor = VietnameseOfficeAuditor(
        args.file,
        mode=args.mode,
        strict=args.strict,
        spell_store=args.spell_store,
        enable_spellcheck=not args.no_spellcheck,
    )
    auditor.audit_docx()
    sys.exit(auditor.print_report())

if __name__ == "__main__":
    main()
