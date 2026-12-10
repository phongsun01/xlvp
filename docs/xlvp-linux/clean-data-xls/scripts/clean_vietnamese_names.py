"""
clean_vietnamese_names.py - Chuẩn hóa tên người Việt Nam trong cột Excel
Skill: clean-data-xls | Workspace: d:/1_MINH DO

Lưu ý: Không dùng =PROPER() của Excel cho tên tiếng Việt vì
Excel không hiểu dấu thanh điệu và sẽ sai cách viết hoa.

Cách dùng:
    python clean_vietnamese_names.py --input file.xlsx --col "A" --sheet "Sheet1"

Yêu cầu: pip install openpyxl
"""

import argparse
import os
from openpyxl import load_workbook
from openpyxl.utils import get_column_letter, column_index_from_string


def title_case_vietnamese(name: str) -> str:
    """
    Viết hoa đúng chuẩn tên người Việt:
    - Mỗi từ viết hoa chữ đầu
    - Giữ nguyên dấu thanh điệu UTF-8
    """
    if not isinstance(name, str):
        return name
    words = name.strip().split()
    result = []
    for word in words:
        if not word:
            continue
        # Viết hoa ký tự đầu, giữ nguyên phần còn lại (có dấu)
        result.append(word[0].upper() + word[1:].lower())
    return " ".join(result)


def normalize_whitespace(name: str) -> str:
    """Xóa khoảng trắng thừa trong tên."""
    if not isinstance(name, str):
        return name
    return " ".join(name.strip().split())


def main():
    parser = argparse.ArgumentParser(description="Chuẩn hóa tên người Việt trong Excel")
    parser.add_argument("--input", required=True, help="Đường dẫn file .xlsx")
    parser.add_argument("--col", required=True, help="Cột chứa tên, ví dụ: A")
    parser.add_argument("--sheet", default=None, help="Tên sheet (mặc định: sheet đầu tiên)")
    parser.add_argument("--output", default=None, help="File output")
    parser.add_argument("--preview", action="store_true", help="Xem trước không ghi file")
    parser.add_argument("--yes", action="store_true", help="Bỏ qua xác nhận (dùng cho bot)")
    args = parser.parse_args()

    if not os.path.exists(args.input):
        print(f"[LỖI] Không tìm thấy file: {args.input}")
        return

    wb = load_workbook(args.input)
    sheet_name = args.sheet or wb.sheetnames[0]
    ws = wb[sheet_name]
    col_idx = column_index_from_string(args.col.upper())

    print(f"\n{'='*60}")
    print(f"XEM TRƯỚC THAY ĐỔI - Cột {args.col.upper()}, Sheet: {sheet_name}")
    print(f"{'='*60}")
    print(f"{'Dòng':<8} {'Gốc':<30} {'Sau khi sửa'}")
    print(f"{'-'*60}")

    changes = []
    for row in ws.iter_rows(min_row=2, max_row=ws.max_row):
        cell = row[col_idx - 1]
        original = cell.value
        if not original or not isinstance(original, str):
            continue

        cleaned = normalize_whitespace(original)
        cleaned = title_case_vietnamese(cleaned)

        if cleaned != original:
            changes.append((cell.row, original, cleaned, cell))
            print(f"{cell.row:<8} {repr(original):<30} {repr(cleaned)}")

    print(f"\nTổng số ô cần sửa: {len(changes)}")

    if args.preview or not changes:
        print("[PREVIEW MODE] Không có thay đổi nào được ghi.")
        return

    if not args.yes:
        confirm = input("\nÁp dụng tất cả thay đổi? (y/n): ").strip().lower()
        if confirm != "y":
            print("[HỦY] Không có thay đổi nào được thực hiện.")
            return

    for row_num, original, cleaned, cell in changes:
        cell.value = cleaned

    output_path = args.output or args.input.replace(".xlsx", "_names_cleaned.xlsx")
    wb.save(output_path)
    print(f"[DONE] Đã lưu tại: {output_path}")


if __name__ == "__main__":
    main()
