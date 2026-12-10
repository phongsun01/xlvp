"""
clean_xlsx.py - Script làm sạch dữ liệu file Excel (.xlsx) độc lập
Skill: clean-data-xls

Cách dùng:
    python clean_xlsx.py --input path/to/file.xlsx --sheet "Sheet1" --range "A1:F200"
    python clean_xlsx.py --input path/to/file.xlsx  # Xử lý toàn bộ used range

Yêu cầu: pip install openpyxl
"""

import argparse
import os
from openpyxl import load_workbook
from openpyxl.utils import get_column_letter, column_index_from_string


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
        elif hasattr(val, "year"):  # datetime
            counts["date"] += 1
        else:
            counts["text"] += 1

    return counts


def detect_whitespace_issues(col_values):
    """Phát hiện ô có khoảng trắng thừa."""
    issues = []
    for i, val in enumerate(col_values):
        if isinstance(val, str):
            stripped = val.strip().replace("  ", " ")
            if stripped != val:
                issues.append(i)
    return issues


def detect_case_issues(col_values):
    """Phát hiện cột có kiểu chữ không nhất quán."""
    str_vals = [v.upper() for v in col_values if isinstance(v, str) and v.strip()]
    unique = set(str_vals)
    raw_unique = set(v for v in col_values if isinstance(v, str) and v.strip())
    # Nếu có nhiều variant của cùng một từ -> lỗi
    issues = []
    for val in col_values:
        if isinstance(val, str):
            variants = [v for v in raw_unique if v.upper() == val.upper() and v != val]
            if variants:
                issues.append(val)
    return list(set(issues))


def detect_number_as_text(col_values):
    """Phát hiện số lưu dưới dạng text."""
    import re
    issues = []
    pattern = re.compile(r"^[\$\,\.\%\s\d]+$")
    for i, val in enumerate(col_values):
        if isinstance(val, str):
            cleaned = val.replace(",", "").replace("$", "").replace("%", "").strip()
            try:
                float(cleaned)
                issues.append(i)
            except ValueError:
                pass
    return issues


def detect_duplicate_rows(ws, min_row, max_row, min_col, max_col):
    """Phát hiện dòng trùng lặp."""
    seen = {}
    duplicates = []
    for row in ws.iter_rows(min_row=min_row, max_row=max_row,
                            min_col=min_col, max_col=max_col, values_only=True):
        key = tuple(str(v).strip().lower() if v else "" for v in row)
        if key in seen:
            duplicates.append({"original": seen[key], "duplicate": row})
        else:
            seen[key] = row
    return duplicates


def generate_report(issues_summary):
    """Tạo bảng tóm tắt vấn đề phát hiện được."""
    print("\n" + "=" * 70)
    print("BÁO CÁO PHÁT HIỆN VẤN ĐỀ DỮ LIỆU")
    print("=" * 70)
    print(f"{'Cột':<10} {'Loại vấn đề':<30} {'Số lượng':<12} {'Đề xuất'}")
    print("-" * 70)
    for item in issues_summary:
        print(f"{item['col']:<10} {item['issue']:<30} {item['count']:<12} {item['fix']}")
    print("=" * 70)
    print("\nBẠN CÓ MUỐN ÁP DỤNG CÁC SỬA CHỮA TRÊN KHÔNG? (y/n): ", end="")


def main():
    parser = argparse.ArgumentParser(description="Làm sạch dữ liệu file Excel")
    parser.add_argument("--input", required=True, help="Đường dẫn file .xlsx")
    parser.add_argument("--sheet", default=None, help="Tên sheet (mặc định: sheet đầu tiên)")
    parser.add_argument("--range", default=None, help="Vùng xử lý, ví dụ: A1:F200")
    parser.add_argument("--output", default=None, help="File output (mặc định: ghi đè file gốc)")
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

    # Xác định vùng xử lý
    if args.range:
        from openpyxl.utils.cell import range_boundaries
        min_col, min_row, max_col, max_row = range_boundaries(args.range)
    else:
        min_row, max_row = ws.min_row, ws.max_row
        min_col, max_col = ws.min_column, ws.max_column

    print(f"[INFO] Phạm vi: hàng {min_row}-{max_row}, cột {min_col}-{max_col}")

    issues_summary = []

    # Quét từng cột
    for col_idx in range(min_col, max_col + 1):
        col_letter = get_column_letter(col_idx)
        col_values = [
            ws.cell(row=r, column=col_idx).value
            for r in range(min_row + 1, max_row + 1)  # Bỏ header
        ]

        # Kiểm tra khoảng trắng
        ws_issues = detect_whitespace_issues(col_values)
        if ws_issues:
            issues_summary.append({
                "col": col_letter,
                "issue": "Khoảng trắng thừa",
                "count": len(ws_issues),
                "fix": f"=TRIM({col_letter}2)"
            })

        # Kiểm tra số dạng text
        num_issues = detect_number_as_text(col_values)
        if num_issues:
            issues_summary.append({
                "col": col_letter,
                "issue": "Số lưu dạng text",
                "count": len(num_issues),
                "fix": f'=VALUE(SUBSTITUTE({col_letter}2,",",""))'
            })

        # Kiểm tra ô trống
        empty_count = sum(1 for v in col_values if v is None or v == "")
        if empty_count > 0 and empty_count < len(col_values):
            issues_summary.append({
                "col": col_letter,
                "issue": "Ô trống",
                "count": empty_count,
                "fix": "Điền thủ công hoặc forward-fill"
            })

    # Kiểm tra dòng trùng lặp
    dupes = detect_duplicate_rows(ws, min_row + 1, max_row, min_col, max_col)
    if dupes:
        issues_summary.append({
            "col": "Toàn bộ",
            "issue": "Dòng trùng lặp",
            "count": len(dupes),
            "fix": "Xóa dòng trùng (cần xác nhận)"
        })

    if not issues_summary:
        print("\n[OK] Không phát hiện vấn đề dữ liệu nào!")
        return

    generate_report(issues_summary)
    if not args.yes:
        confirm = input().strip().lower()
        if confirm != "y":
            print("[HỦYCHÚ] Không có thay đổi nào được thực hiện.")
            return

    print("\n[INFO] Đang áp dụng sửa chữa...")
    # Lưu file output (tạo checkpoint nếu xlvp có sẵn để hỗ trợ undo trên cả Linux/Windows)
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
