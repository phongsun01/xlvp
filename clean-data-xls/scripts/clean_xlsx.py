"""
clean_xlsx.py - Script làm sạch dữ liệu file Excel (.xlsx) độc lập
Skill: clean-data-xls

Cách dùng:
    python clean_xlsx.py --input path/to/file.xlsx --sheet "Sheet1" --range "A1:F200"
    python clean_xlsx.py --input path/to/file.xlsx --normalize-cccd C --normalize-phone D --clean-junk --yes

Yêu cầu: pip install openpyxl
"""

import argparse
import os
import sys
from openpyxl import load_workbook
from openpyxl.utils import column_index_from_string, get_column_letter

_REPO_ROOT = os.path.dirname(os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
if _REPO_ROOT not in sys.path:
    sys.path.insert(0, _REPO_ROOT)

from xlvp.excel_clean import (  # noqa: E402
    clean_workbook_junk,
    detect_cccd_issues,
    detect_date_issues,
    detect_formula_errors,
    detect_phone_issues,
    infer_column_kind,
    inspect_workbook_junk,
    normalize_cccd,
    normalize_date_vn,
    normalize_phone_vn,
    normalize_whitespace,
    parse_float_vn,
)


def profile_column(col_values):
    """Phân tích kiểu dữ liệu chính của một cột."""
    counts = {"text": 0, "number": 0, "date": 0, "empty": 0, "error": 0}
    errors = ["#REF!", "#N/A", "#VALUE!", "#DIV/0!", "#NAME?", "#NULL!", "#NUM!"]

    for val in col_values:
        if val is None or val == "":
            counts["empty"] += 1
        elif isinstance(val, str) and any(e in str(val) for e in errors):
            counts["error"] += 1
        elif isinstance(val, (int, float)):
            counts["number"] += 1
        elif hasattr(val, "year"):
            counts["date"] += 1
        else:
            counts["text"] += 1

    return counts


def detect_whitespace_issues(col_values):
    """Phát hiện ô có khoảng trắng thừa."""
    issues = []
    for i, val in enumerate(col_values):
        if isinstance(val, str) and normalize_whitespace(val) != val:
            issues.append(i)
    return issues


def detect_case_issues(col_values):
    """Phát hiện cột có kiểu chữ không nhất quán."""
    raw_unique = set(v for v in col_values if isinstance(v, str) and v.strip())
    issues = []
    for val in col_values:
        if isinstance(val, str):
            variants = [v for v in raw_unique if v.upper() == val.upper() and v != val]
            if variants:
                issues.append(val)
    return list(set(issues))


def detect_number_as_text(col_values):
    """Phát hiện số lưu dưới dạng text (hỗ trợ cả định dạng VN và EN)."""
    issues = []
    for i, val in enumerate(col_values):
        if isinstance(val, str) and parse_float_vn(val) is not None:
            issues.append(i)
    return issues


def detect_duplicate_rows(ws, min_row, max_row, min_col, max_col):
    """Phát hiện dòng trùng lặp."""
    seen = {}
    duplicates = []
    for row in ws.iter_rows(
        min_row=min_row, max_row=max_row, min_col=min_col, max_col=max_col, values_only=True
    ):
        key = tuple(str(v).strip().lower() if v is not None else "" for v in row)
        if key in seen:
            duplicates.append({"original": seen[key], "duplicate": row})
        else:
            seen[key] = row
    return duplicates


def generate_report(issues_summary):
    """Tạo bảng tóm tắt vấn đề phát hiện được."""
    print("\n" + "=" * 78)
    print("BÁO CÁO PHÁT HIỆN VẤN ĐỀ DỮ LIỆU & BẢNG TÍNH")
    print("=" * 78)
    print(f"{'Phạm vi':<12} {'Loại vấn đề':<32} {'Số lượng':<10} {'Đề xuất'}")
    print("-" * 78)
    for item in issues_summary:
        print(f"{item['col']:<12} {item['issue']:<32} {item['count']:<10} {item['fix']}")
    print("=" * 78)
    print("\nBẠN CÓ MUỐN ÁP DỤNG CÁC SỬA CHỮA TRÊN KHÔNG? (y/n): ", end="")


def _apply_column_transform(ws, col_letter, min_row, max_row, kind):
    col_idx = column_index_from_string(col_letter.upper())
    changed = 0
    for r in range(min_row + 1, max_row + 1):
        cell = ws.cell(row=r, column=col_idx)
        val = cell.value
        if val is None or val == "":
            continue
        if kind == "cccd":
            norm, valid = normalize_cccd(val)
            if valid and (str(val) != norm or isinstance(val, (int, float))):
                cell.value = norm
                cell.number_format = "@"
                changed += 1
        elif kind == "phone":
            norm, valid = normalize_phone_vn(val)
            if valid and (str(val) != norm or isinstance(val, (int, float))):
                cell.value = norm
                cell.number_format = "@"
                changed += 1
        elif kind == "date":
            norm, valid = normalize_date_vn(val)
            if valid and str(val) != norm:
                cell.value = norm
                changed += 1
        elif kind == "float":
            if isinstance(val, str):
                num = parse_float_vn(val)
                if num is not None:
                    cell.value = num
                    changed += 1
    return changed


def main():
    parser = argparse.ArgumentParser(description="Làm sạch dữ liệu file Excel")
    parser.add_argument("--input", required=True, help="Đường dẫn file .xlsx")
    parser.add_argument("--sheet", default=None, help="Tên sheet (mặc định: sheet đầu tiên)")
    parser.add_argument("--range", default=None, help="Vùng xử lý, ví dụ: A1:F200")
    parser.add_argument("--output", default=None, help="File output (mặc định: <tên>_cleaned.xlsx)")
    parser.add_argument("--trim", action="store_true", help="Tự động chuẩn hóa khoảng trắng thừa")
    parser.add_argument("--normalize-cccd", nargs="*", default=[], help="Cột cần chuẩn hóa CCCD 12 số (vd: C)")
    parser.add_argument("--normalize-phone", nargs="*", default=[], help="Cột cần chuẩn hóa SĐT 10 số (vd: D)")
    parser.add_argument("--normalize-date", nargs="*", default=[], help="Cột cần chuẩn hóa ngày sinh DD/MM/YYYY")
    parser.add_argument("--cast-float", nargs="*", default=[], help="Cột cần ép kiểu số thực (VN/EN)")
    parser.add_argument("--clean-junk", action="store_true", help="Dọn rác bảng tính (Name ẩn/lỗi, Style rác, Hyperlink, PrintArea)")
    parser.add_argument("--remove-shapes", action="store_true", help="Xóa ảnh/biểu đồ rác khi --clean-junk")
    parser.add_argument("--yes", action="store_true", help="Bỏ qua yêu cầu xác nhận (dùng cho bot)")
    args = parser.parse_args()

    if not os.path.exists(args.input):
        print(f"[LỖI] Không tìm thấy file: {args.input}")
        return

    print(f"[INFO] Đang mở file: {args.input}")
    wb = load_workbook(args.input)

    sheet_name = args.sheet or wb.sheetnames[0]
    ws = wb[sheet_name]
    print(f"[INFO] Sheet: {sheet_name}")

    if args.range:
        from openpyxl.utils.cell import range_boundaries
        min_col, min_row, max_col, max_row = range_boundaries(args.range)
    else:
        min_row, max_row = ws.min_row, ws.max_row
        min_col, max_col = ws.min_column, ws.max_column

    print(f"[INFO] Phạm vi: hàng {min_row}-{max_row}, cột {min_col}-{max_col}")

    issues_summary = []

    for col_idx in range(min_col, max_col + 1):
        col_letter = get_column_letter(col_idx)
        header = ws.cell(row=min_row, column=col_idx).value
        col_values = [ws.cell(row=r, column=col_idx).value for r in range(min_row + 1, max_row + 1)]

        ws_issues = detect_whitespace_issues(col_values)
        if ws_issues:
            issues_summary.append({
                "col": col_letter,
                "issue": "Khoảng trắng thừa",
                "count": len(ws_issues),
                "fix": f"=TRIM({col_letter}2) / --trim",
            })

        inferred = infer_column_kind(header)
        if inferred == "cccd" or col_letter in [c.upper() for c in args.normalize_cccd]:
            cccd_issues = detect_cccd_issues(col_values)
            if cccd_issues:
                issues_summary.append({
                    "col": col_letter,
                    "issue": "CCCD chưa chuẩn 12 số",
                    "count": len(cccd_issues),
                    "fix": f"--normalize-cccd {col_letter}",
                })
        elif inferred == "phone" or col_letter in [c.upper() for c in args.normalize_phone]:
            phone_issues = detect_phone_issues(col_values)
            if phone_issues:
                issues_summary.append({
                    "col": col_letter,
                    "issue": "SĐT chưa chuẩn 10 số",
                    "count": len(phone_issues),
                    "fix": f"--normalize-phone {col_letter}",
                })
        elif inferred == "date" or col_letter in [c.upper() for c in args.normalize_date]:
            date_issues = detect_date_issues(col_values)
            if date_issues:
                issues_summary.append({
                    "col": col_letter,
                    "issue": "Ngày tháng chưa chuẩn DD/MM/YYYY",
                    "count": len(date_issues),
                    "fix": f"--normalize-date {col_letter}",
                })
        else:
            num_issues = detect_number_as_text(col_values)
            if num_issues:
                issues_summary.append({
                    "col": col_letter,
                    "issue": "Số lưu dạng text",
                    "count": len(num_issues),
                    "fix": f"--cast-float {col_letter}",
                })

        err_issues = detect_formula_errors(col_values)
        if err_issues:
            issues_summary.append({
                "col": col_letter,
                "issue": "Lỗi công thức (#REF!/#VALUE!...)",
                "count": len(err_issues),
                "fix": "Kiểm tra lại công thức nguồn",
            })

        empty_count = sum(1 for v in col_values if v is None or v == "")
        if 0 < empty_count < len(col_values):
            issues_summary.append({
                "col": col_letter,
                "issue": "Ô trống",
                "count": empty_count,
                "fix": "Điền thủ công hoặc forward-fill",
            })

    dupes = detect_duplicate_rows(ws, min_row + 1, max_row, min_col, max_col)
    if dupes:
        issues_summary.append({
            "col": "Toàn bộ",
            "issue": "Dòng trùng lặp",
            "count": len(dupes),
            "fix": "Xóa dòng trùng (cần xác nhận)",
        })

    junk = inspect_workbook_junk(wb)
    if junk["broken_or_hidden_names"]:
        issues_summary.append({
            "col": "Workbook",
            "issue": "Defined Name ẩn/lỗi",
            "count": len(junk["broken_or_hidden_names"]),
            "fix": "--clean-junk",
        })
    if junk["custom_styles"]:
        issues_summary.append({
            "col": "Workbook",
            "issue": "Style tùy biến dư thừa",
            "count": len(junk["custom_styles"]),
            "fix": "--clean-junk",
        })
    if junk["hyperlinks"]:
        issues_summary.append({
            "col": "Workbook",
            "issue": "Hyperlink gắn trong ô",
            "count": junk["hyperlinks"],
            "fix": "--clean-junk",
        })
    if junk["oversized_print_areas"]:
        issues_summary.append({
            "col": "Workbook",
            "issue": "Vùng in thừa (1048576 dòng)",
            "count": len(junk["oversized_print_areas"]),
            "fix": "--clean-junk",
        })

    has_actions = any([
        args.trim,
        args.normalize_cccd,
        args.normalize_phone,
        args.normalize_date,
        args.cast_float,
        args.clean_junk,
    ])

    if not issues_summary and not has_actions:
        print("\n[OK] Không phát hiện vấn đề dữ liệu nào!")
        return

    if issues_summary:
        generate_report(issues_summary)
        if not args.yes:
            confirm = input().strip().lower()
            if confirm != "y":
                print("[HỦY] Không có thay đổi nào được thực hiện.")
                return

    print("\n[INFO] Đang áp dụng sửa chữa...")
    if args.trim:
        for r in range(min_row + 1, max_row + 1):
            for c in range(min_col, max_col + 1):
                cell = ws.cell(row=r, column=c)
                if isinstance(cell.value, str):
                    cell.value = normalize_whitespace(cell.value)

    for col in args.normalize_cccd:
        _apply_column_transform(ws, col, min_row, max_row, "cccd")
    for col in args.normalize_phone:
        _apply_column_transform(ws, col, min_row, max_row, "phone")
    for col in args.normalize_date:
        _apply_column_transform(ws, col, min_row, max_row, "date")
    for col in args.cast_float:
        _apply_column_transform(ws, col, min_row, max_row, "float")

    if args.clean_junk:
        stats = clean_workbook_junk(wb, remove_shapes=args.remove_shapes)
        print(f"[INFO] Dọn rác bảng tính: {stats}")

    output_path = args.output or args.input.replace(".xlsx", "_cleaned.xlsx")
    try:
        from xlvp.checkpoint import CheckpointManager
        cp_mgr = CheckpointManager()
        with cp_mgr.checkpoint(output_path, label="clean_xlsx"):
            wb.save(output_path)
    except ImportError:
        wb.save(output_path)
    print(f"[DONE] Đã lưu file sạch tại: {output_path}")


if __name__ == "__main__":
    main()
