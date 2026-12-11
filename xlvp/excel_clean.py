"""Các hàm chuẩn hóa dữ liệu hành chính Việt Nam và dọn rác bảng tính Excel (openpyxl)."""

from __future__ import annotations

import re
import unicodedata
from datetime import date, datetime
from typing import Any, Dict, Iterable, List, Optional, Sequence, Tuple

EXCEL_ERRORS = ("#REF!", "#N/A", "#VALUE!", "#DIV/0!", "#NAME?", "#NULL!", "#NUM!")

_CCCD_HINT_RE = re.compile(r"(cccd|cmnd|căn\s*cước|chứng\s*minh)", re.IGNORECASE)
_PHONE_HINT_RE = re.compile(r"(sđt|sdt|điện\s*thoại|phone|mobile|tel)", re.IGNORECASE)
_DOB_HINT_RE = re.compile(r"(ngày\s*sinh|năm\s*sinh|dob|birth|ngay\s*sinh)", re.IGNORECASE)


def _nfc(text: str) -> str:
    return unicodedata.normalize("NFC", text)


def normalize_whitespace(val: Any) -> Any:
    if not isinstance(val, str):
        return val
    return " ".join(_nfc(val).strip().split())


def normalize_cccd(val: Any) -> Tuple[Optional[str], bool]:
    """Chuẩn hóa CCCD về chuỗi 12 chữ số. Trả về (giá_trị_chuẩn, hợp_lệ)."""
    if val is None or val == "":
        return None, False
    if isinstance(val, bool):
        return None, False
    if isinstance(val, int):
        digits = str(val)
    elif isinstance(val, float) and val.is_integer():
        digits = str(int(val))
    else:
        raw = str(val).strip()
        digits = re.sub(r"[\s.\-']", "", raw)
        if not digits.isdigit():
            return raw, False

    # Excel thường làm mất số 0 ở đầu khi lưu CCCD dạng số (còn 11 chữ số)
    if len(digits) == 11:
        digits = "0" + digits
    if len(digits) == 12:
        return digits, True
    return digits, False


def normalize_phone_vn(val: Any) -> Tuple[Optional[str], bool]:
    """Chuẩn hóa SĐT di động/cố định VN về chuỗi 10 chữ số bắt đầu bằng 0."""
    if val is None or val == "":
        return None, False
    if isinstance(val, bool):
        return None, False
    if isinstance(val, int):
        digits = str(val)
    elif isinstance(val, float) and val.is_integer():
        digits = str(int(val))
    else:
        raw = str(val).strip()
        digits = re.sub(r"[\s.\-+()]", "", raw)
        if not digits.isdigit():
            return raw, False

    if digits.startswith("84") and len(digits) == 11:
        digits = "0" + digits[2:]
    elif len(digits) == 9 and not digits.startswith("0"):
        digits = "0" + digits

    valid = len(digits) == 10 and digits.startswith("0")
    return digits, valid


def normalize_date_vn(val: Any) -> Tuple[Optional[str], bool]:
    """Chuẩn hóa ngày sinh / ngày tháng về DD/MM/YYYY."""
    if val is None or val == "":
        return None, False
    if isinstance(val, (datetime, date)):
        return val.strftime("%d/%m/%Y"), True

    raw = str(val).strip()
    if not raw:
        return None, False

    # Thử các định dạng phổ biến: YYYY-MM-DD, DD/MM/YYYY, DD-MM-YYYY, DD.MM.YYYY, D/M/YY
    for fmt in ("%Y-%m-%d", "%Y/%m/%d", "%d/%m/%Y", "%d-%m-%Y", "%d.%m.%Y", "%d/%m/%y", "%d-%m-%y"):
        try:
            dt = datetime.strptime(raw.split()[0], fmt)
            return dt.strftime("%d/%m/%Y"), True
        except ValueError:
            continue
    return raw, False


def parse_float_vn(val: Any) -> Optional[float]:
    """Ép kiểu chuỗi số (hỗ trợ cả định dạng VN 1.500.000,25 và EN 1,500,000.25) về float."""
    if val is None or isinstance(val, bool):
        return None
    if isinstance(val, (int, float)):
        return float(val)
    if not isinstance(val, str):
        return None

    s = val.strip()
    if not s:
        return None
    is_pct = s.endswith("%")
    s = re.sub(r"(?i)(vnđ|vnd|đ|\$|%)", "", s).strip()
    s = s.replace(" ", "")
    if not s:
        return None

    # Phân biệt dấu thập phân và dấu hàng nghìn
    if "," in s and "." in s:
        if s.rfind(",") > s.rfind("."):
            # Kiểu VN: 1.500.000,25
            s = s.replace(".", "").replace(",", ".")
        else:
            # Kiểu EN: 1,500,000.25
            s = s.replace(",", "")
    elif "," in s:
        parts = s.split(",")
        if len(parts) == 2 and len(parts[1]) != 3:
            s = s.replace(",", ".")
        elif all(len(p) == 3 for p in parts[1:]):
            s = s.replace(",", "")
        else:
            s = s.replace(",", ".")
    elif "." in s:
        parts = s.split(".")
        head = parts[0].lstrip("-")
        if len(parts) > 2 and all(len(p) == 3 for p in parts[1:]):
            s = s.replace(".", "")
        elif len(parts) == 2 and len(parts[1]) == 3 and 1 <= len(head) <= 3 and head != "0":
            # Số nguyên phân cách hàng nghìn kiểu VN: 250.000, 10.000
            s = s.replace(".", "")

    try:
        num = float(s)
        return num / 100.0 if is_pct else num
    except ValueError:
        return None


def split_vietnamese_name(full_name: Any) -> Tuple[str, str]:
    """Tách họ tên tiếng Việt thành (Họ đệm, Tên)."""
    if not isinstance(full_name, str):
        return "", ""
    cleaned = " ".join(_nfc(full_name).strip().split())
    if not cleaned:
        return "", ""
    parts = cleaned.split(" ")
    if len(parts) == 1:
        return "", parts[0]
    return " ".join(parts[:-1]), parts[-1]


def merge_vietnamese_name(ho_dem: Any, ten: Any) -> str:
    """Gộp Họ đệm và Tên thành Họ và tên đầy đủ."""
    left = normalize_whitespace(ho_dem) if isinstance(ho_dem, str) else (str(ho_dem).strip() if ho_dem is not None else "")
    right = normalize_whitespace(ten) if isinstance(ten, str) else (str(ten).strip() if ten is not None else "")
    return " ".join(part for part in (left, right) if part)


def detect_formula_errors(col_values: Sequence[Any]) -> List[int]:
    issues: List[int] = []
    for i, val in enumerate(col_values):
        if isinstance(val, str) and any(err in val for err in EXCEL_ERRORS):
            issues.append(i)
    return issues


def detect_cccd_issues(col_values: Sequence[Any]) -> List[int]:
    issues: List[int] = []
    for i, val in enumerate(col_values):
        if val is None or val == "":
            continue
        norm, valid = normalize_cccd(val)
        if not valid or str(val) != norm or isinstance(val, (int, float)):
            issues.append(i)
    return issues


def detect_phone_issues(col_values: Sequence[Any]) -> List[int]:
    issues: List[int] = []
    for i, val in enumerate(col_values):
        if val is None or val == "":
            continue
        norm, valid = normalize_phone_vn(val)
        if not valid or str(val) != norm or isinstance(val, (int, float)):
            issues.append(i)
    return issues


def detect_date_issues(col_values: Sequence[Any]) -> List[int]:
    issues: List[int] = []
    for i, val in enumerate(col_values):
        if val is None or val == "":
            continue
        norm, valid = normalize_date_vn(val)
        if not valid or (isinstance(val, str) and val.strip() != norm):
            issues.append(i)
    return issues


def infer_column_kind(header: Any) -> Optional[str]:
    if not isinstance(header, str):
        return None
    h = _nfc(header).strip()
    if _CCCD_HINT_RE.search(h):
        return "cccd"
    if _PHONE_HINT_RE.search(h):
        return "phone"
    if _DOB_HINT_RE.search(h):
        return "date"
    return None


def inspect_workbook_junk(wb: Any) -> Dict[str, Any]:
    """Kiểm kê rác bảng tính: DefinedName ẩn/lỗi, Style tùy biến, Hyperlink, Shape/Image, PrintArea thừa."""
    broken_or_hidden_names: List[str] = []
    for name_key in list(wb.defined_names.keys()):
        dn = wb.defined_names[name_key]
        attr = getattr(dn, "attr_text", "") or ""
        if getattr(dn, "hidden", False) or any(err in attr for err in EXCEL_ERRORS):
            broken_or_hidden_names.append(name_key)

    custom_styles = [
        getattr(st, "name", str(st))
        for st in getattr(wb, "_named_styles", [])
        if getattr(st, "name", str(st)) != "Normal"
    ]

    hyperlinks = 0
    shapes = 0
    oversized_print_areas: List[str] = []
    for ws in wb.worksheets:
        shapes += len(getattr(ws, "_images", [])) + len(getattr(ws, "_charts", []))
        for row in ws.iter_rows():
            for cell in row:
                if cell.hyperlink is not None:
                    hyperlinks += 1
        pa = getattr(ws, "print_area", None)
        if pa:
            # Nếu print_area vượt xa max_row/max_column thực tế hoặc có nhiều hơn 1 vùng
            if ws.max_row and "1048576" in str(pa):
                oversized_print_areas.append(ws.title)

    return {
        "broken_or_hidden_names": broken_or_hidden_names,
        "custom_styles": custom_styles,
        "hyperlinks": hyperlinks,
        "shapes": shapes,
        "oversized_print_areas": oversized_print_areas,
    }


def clean_workbook_junk(
    wb: Any,
    *,
    remove_broken_hidden_names: bool = True,
    remove_custom_styles: bool = True,
    remove_hyperlinks: bool = True,
    remove_shapes: bool = False,
    fix_print_area: bool = True,
) -> Dict[str, int]:
    """Dọn rác bảng tính trực tiếp trên đối tượng Workbook của openpyxl."""
    removed_names = 0
    if remove_broken_hidden_names:
        for name_key in list(wb.defined_names.keys()):
            dn = wb.defined_names[name_key]
            attr = getattr(dn, "attr_text", "") or ""
            if getattr(dn, "hidden", False) or any(err in attr for err in EXCEL_ERRORS):
                del wb.defined_names[name_key]
                removed_names += 1

    removed_styles = 0
    if remove_custom_styles and hasattr(wb, "_named_styles"):
        kept = [st for st in wb._named_styles if getattr(st, "name", str(st)) == "Normal"]
        removed_styles = len(wb._named_styles) - len(kept)
        wb._named_styles = kept

    removed_hyperlinks = 0
    removed_shapes = 0
    fixed_print_areas = 0
    for ws in wb.worksheets:
        if remove_hyperlinks:
            for row in ws.iter_rows():
                for cell in row:
                    if cell.hyperlink is not None:
                        cell.hyperlink = None
                        removed_hyperlinks += 1

        if remove_shapes:
            imgs = len(getattr(ws, "_images", []))
            charts = len(getattr(ws, "_charts", []))
            if imgs:
                ws._images.clear()
            if charts:
                ws._charts.clear()
            removed_shapes += imgs + charts

        if fix_print_area:
            # Xóa các dòng/cột hoàn toàn trống ở cuối sheet và đặt lại print_area gọn
            last_row = 0
            last_col = 0
            for r in range(1, (ws.max_row or 0) + 1):
                for c in range(1, (ws.max_column or 0) + 1):
                    v = ws.cell(row=r, column=c).value
                    if v is not None and str(v).strip() != "":
                        if r > last_row:
                            last_row = r
                        if c > last_col:
                            last_col = c
            if last_row > 0 and last_col > 0:
                from openpyxl.utils import get_column_letter
                ws.print_area = f"A1:{get_column_letter(last_col)}{last_row}"
                fixed_print_areas += 1
            elif ws.print_area:
                ws.print_area = None
                fixed_print_areas += 1

    return {
        "removed_names": removed_names,
        "removed_styles": removed_styles,
        "removed_hyperlinks": removed_hyperlinks,
        "removed_shapes": removed_shapes,
        "fixed_print_areas": fixed_print_areas,
    }
