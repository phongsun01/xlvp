# -*- coding: utf-8 -*-
"""
STYLE PROFILE 3 TẦNG — token trình bày tách khỏi Data/Logic.
  A  · Hành chính Nhà nước  : Phụ lục I NĐ 30/2020/NĐ-CP (bắt buộc)
  B  · Doanh nghiệp nội địa : khung NĐ30 nới lỏng + nhận diện thương hiệu
  C  · Quốc tế chuyên nghiệp: IBCS 2.0 / ISO 24896 (bảng, biểu đồ), tiêu đề hành động kiểu tư vấn
                              chiến lược, ISO 80000-1 (nhóm chữ số bằng khoảng trắng hẹp),
                              skill thiết kế đồ họa công nghiệp (lưới 8pt, Major Third, 90/10, Lacuna)
Font chọn theo 2 điều kiện đo được: (1) có sẵn trên Windows/Office, (2) đủ glyph tiếng Việt (kiểm cmap).
"""
import json, os

WIN = os.path.join(os.environ.get("WINDIR", r"C:\Windows"), "Fonts")
# Font thay thế cùng số đo (metric-compatible) khi chạy trên Linux/macOS không có font Windows.
_FALLBACK = {
    "times.ttf": ["LiberationSerif-Regular.ttf", "Times New Roman.ttf", "DejaVuSerif.ttf"],
    "timesbd.ttf": ["LiberationSerif-Bold.ttf", "Times New Roman Bold.ttf", "DejaVuSerif-Bold.ttf"],
    "arial.ttf": ["LiberationSans-Regular.ttf", "Arial.ttf", "DejaVuSans.ttf"],
    "arialbd.ttf": ["LiberationSans-Bold.ttf", "Arial Bold.ttf", "DejaVuSans-Bold.ttf"],
    "segoeui.ttf": ["NotoSans-Regular.ttf", "DejaVuSans.ttf"],
    "seguisb.ttf": ["NotoSans-SemiBold.ttf", "NotoSans-Bold.ttf", "DejaVuSans-Bold.ttf"],
}
_FONT_DIRS = [WIN, os.path.expanduser("~/Library/Fonts"), "/Library/Fonts", "/System/Library/Fonts/Supplemental",
              "/usr/share/fonts", os.path.expanduser("~/.local/share/fonts"), os.path.expanduser("~/.fonts")]


def _ttf(name):
    """Đường dẫn font đa nền tảng: ưu tiên font Windows gốc, sau đó font thay thế cùng số đo."""
    wanted = [name] + _FALLBACK.get(name, [])
    for w in wanted:
        for d in _FONT_DIRS:
            if not os.path.isdir(d):
                continue
            for root, _, files in os.walk(d):
                for f in files:
                    if f.lower() == w.lower():
                        return os.path.join(root, f)
    return os.path.join(WIN, name)

PROFILES = {
    "A": {
        "label": "Hành chính Nhà nước (NĐ 30/2020/NĐ-CP)",
        "font": "Times New Roman", "font_head": "Times New Roman", "font_num": "Times New Roman",
        "ttf": _ttf("times.ttf"), "ttf_bold": _ttf("timesbd.ttf"),
        "size": {"body": 14, "h1": 14, "h2": 14, "h3": 14, "table": 12, "caption": 13, "small": 12, "title": 14},
        "line": 1.15, "space_after": 6, "first_indent_cm": 1.27,
        "margins_mm": {"top": 20, "bottom": 20, "left": 30, "right": 15},
        "color": {"text": "000000", "muted": "000000", "accent": "000000", "rule": "000000",
                  "head_fill": None, "zebra": None, "pos": "000000", "neg": "000000"},
        "heading_case": {"h1": "upper", "h2": "sentence", "h3": "sentence"},
        "numbering": {"h1": "upperRoman", "h1_fmt": "%1.", "h2": "decimal", "h2_fmt": "%2.",
                      "h3": "lowerLetter", "h3_fmt": "%3)"},
        "bullet": "-",
        "table": {"style": "grid", "border_sz": 4, "header_bold": True, "header_fill": None,
                  "align_head": "center", "pad_tb": 40, "pad_lr": 80},
        "caption": {"prefix_table": "Bảng", "prefix_fig": "Hình", "pos_table": "above", "bold": True, "align": "center"},
        "number_style": "vn",
        "page_number": "top_center_skip_first",
        "diagram": {"bg": "FFFFFF", "ink": "000000", "fill": "FFFFFF", "fill2": "F2F2F2", "accent": "000000",
                    "line_w": 2, "ttf": _ttf("times.ttf"), "ttf_bold": _ttf("timesbd.ttf")},
    },
    "B": {
        "label": "Doanh nghiệp nội địa (khung NĐ30 + thương hiệu)",
        "font": "Arial", "font_head": "Arial", "font_num": "Arial",
        "ttf": _ttf("arial.ttf"), "ttf_bold": _ttf("arialbd.ttf"),
        "size": {"body": 11, "h1": 15, "h2": 13, "h3": 11.5, "table": 9.5, "caption": 9.5, "small": 8.5, "title": 22},
        "line": 1.2, "space_after": 6, "first_indent_cm": 0,
        "margins_mm": {"top": 25, "bottom": 20, "left": 30, "right": 20},
        "color": {"text": "1F2933", "muted": "52606D", "accent": "0F5B66", "accent2": "D98E04", "rule": "9AA5B1",
                  "head_fill": "0F5B66", "zebra": "EEF4F5", "pos": "1E7B34", "neg": "B42318"},
        "heading_case": {"h1": "upper", "h2": "sentence", "h3": "sentence"},
        "numbering": {"h1": "decimal", "h1_fmt": "%1.", "h2": "decimal", "h2_fmt": "%1.%2.",
                      "h3": "decimal", "h3_fmt": "%1.%2.%3."},
        "bullet": "•",
        "table": {"style": "brand", "border_sz": 4, "header_bold": True, "header_fill": "0F5B66",
                  "align_head": "center", "pad_tb": 50, "pad_lr": 90},
        "caption": {"prefix_table": "Bảng", "prefix_fig": "Hình", "pos_table": "above", "bold": True, "align": "left"},
        "number_style": "vn",
        "page_number": "bottom_right",
        "diagram": {"bg": "FFFFFF", "ink": "1F2933", "fill": "EEF4F5", "fill2": "FFFFFF", "accent": "0F5B66",
                    "accent2": "D98E04", "line_w": 3, "ttf": _ttf("arial.ttf"), "ttf_bold": _ttf("arialbd.ttf")},
    },
    "C": {
        "label": "Quốc tế chuyên nghiệp (IBCS · Consulting · ISO 80000-1)",
        "font": "Segoe UI", "font_head": "Segoe UI Semibold", "font_num": "Segoe UI",
        "ttf": _ttf("segoeui.ttf"), "ttf_bold": _ttf("seguisb.ttf"),
        # Major Third 1.25: 10.5 -> 13.1 -> 16.4 -> 20.5 -> 25.6 -> 32
        "size": {"body": 10.5, "h1": 20.5, "h2": 13.1, "h3": 10.5, "table": 9, "caption": 9, "small": 8, "title": 32},
        "line": 1.3, "space_after": 8, "first_indent_cm": 0,
        "margins_mm": {"top": 25, "bottom": 25, "left": 25, "right": 25},
        "color": {"text": "111827", "muted": "4B5563", "accent": "1F3A5F", "accent2": "FF4500", "rule": "D1D5DB",
                  "rule_strong": "111827", "head_fill": None, "zebra": None, "pos": "3C8D2F", "neg": "C0392B",
                  "ibcs_ac": "404040", "ibcs_py": "A6A6A6", "ibcs_pl": "FFFFFF"},
        "heading_case": {"h1": "sentence", "h2": "sentence", "h3": "sentence"},
        "numbering": {"h1": "decimal", "h1_fmt": "%1", "h2": "decimal", "h2_fmt": "%1.%2",
                      "h3": "decimal", "h3_fmt": "%1.%2.%3"},
        "bullet": "–",
        "table": {"style": "ibcs", "border_sz": 2, "header_bold": True, "header_fill": None,
                  "align_head": "auto", "pad_tb": 50, "pad_lr": 100},
        "caption": {"prefix_table": "Bảng", "prefix_fig": "Hình", "pos_table": "above", "bold": True, "align": "left"},
        "number_style": "iso",
        "page_number": "bottom_right_with_doc_id",
        "diagram": {"bg": "FFFFFF", "ink": "111827", "fill": "F8F9FA", "fill2": "FFFFFF", "accent": "1F3A5F",
                    "accent2": "FF4500", "line_w": 2, "ttf": _ttf("segoeui.ttf"), "ttf_bold": _ttf("seguisb.ttf")},
    },
}

NNBSP = "\u202f"  # khoảng trắng hẹp không ngắt (ISO 80000-1)

def fmt_num(x, dec=0, style="vn"):
    """Định dạng số theo tầng: vn = 1.234,5 ; iso = 1 234,5 (khoảng trắng hẹp)."""
    if x is None:
        return "—"
    neg = x < 0
    s = f"{abs(x):,.{dec}f}"          # 1,234.5
    if style == "vn":
        s = s.replace(",", "#").replace(".", ",").replace("#", ".")
    else:
        s = s.replace(",", NNBSP).replace(".", ",")
    return ("−" if style == "iso" else "-") + s if neg else s

def fmt_pct(x, dec=1, style="vn"):
    # Dùng non-breaking space (\u00a0 hoặc \u202f) để Word/Excel/PPTX không bao giờ tách số và dấu %
    sp = NNBSP if style == "iso" else "\u00a0"
    return fmt_num(x * 100, dec, style) + sp + "%"


if __name__ == "__main__":
    print(json.dumps(PROFILES, ensure_ascii=False, indent=1)[:600])
    print(fmt_num(3986049.12, 1, "vn"), "|", fmt_num(3986049.12, 1, "iso"), "|", fmt_pct(0.1803, 1, "iso"))
    for t, p in PROFILES.items():
        for k in ("ttf", "ttf_bold"):
            print(t, k, os.path.exists(p[k]), p[k])
