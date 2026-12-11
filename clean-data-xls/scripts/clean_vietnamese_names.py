"""
clean_vietnamese_names.py - Chuẩn hóa tên người Việt Nam trong cột Excel
Skill: clean-data-xls

Lưu ý: Không dùng =PROPER() của Excel cho tên tiếng Việt vì
Excel không hiểu dấu thanh điệu và sẽ sai cách viết hoa.

Cách dùng:
    python clean_vietnamese_names.py --input file.xlsx --col "A" --sheet "Sheet1"

Yêu cầu: pip install openpyxl
"""

import argparse
import os
import sys
from openpyxl import load_workbook
from openpyxl.utils import column_index_from_string

_REPO_ROOT = os.path.dirname(os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
if _REPO_ROOT not in sys.path:
    sys.path.insert(0, _REPO_ROOT)

from xlvp.excel_clean import merge_vietnamese_name, split_vietnamese_name  # noqa: E402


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
    parser = argparse.ArgumentParser(description="Chuẩn hóa, tách hoặc gộp tên người Việt trong Excel")
    parser.add_argument("--input", required=True, help="Đường dẫn file .xlsx")
    parser.add_argument("--col", required=True, help="Cột Họ và tên (nguồn khi chuẩn hóa/tách, hoặc đích khi --merge)")
    parser.add_argument("--sheet", default=None, help="Tên sheet (mặc định: sheet đầu tiên)")
    parser.add_argument("--output", default=None, help="File output")
    parser.add_argument("--split-to", nargs=2, metavar=("HO_COL", "TEN_COL"), default=None, help="Tách Họ đệm và Tên sang 2 cột")
    parser.add_argument("--merge-from", nargs=2, metavar=("HO_COL", "TEN_COL"), default=None, help="Gộp 2 cột Họ đệm và Tên vào --col")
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

    if args.merge_from:
        ho_idx = column_index_from_string(args.merge_from[0].upper())
        ten_idx = column_index_from_string(args.merge_from[1].upper())
        merged_count = 0
        for r in range(2, ws.max_row + 1):
            merged = title_case_vietnamese(merge_vietnamese_name(ws.cell(r, ho_idx).value, ws.cell(r, ten_idx).value))
            if merged:
                ws.cell(r, col_idx).value = merged
                merged_count += 1
        print(f"[INFO] Đã gộp {merged_count} dòng vào cột {args.col.upper()}")
        if args.preview:
            print("[PREVIEW MODE] Không có thay đổi nào được ghi.")
            return
        output_path = args.output or args.input.replace(".xlsx", "_names_cleaned.xlsx")
        wb.save(output_path)
        print(f"[DONE] Đã lưu tại: {output_path}")
        return

    if args.split_to:
        ho_idx = column_index_from_string(args.split_to[0].upper())
        ten_idx = column_index_from_string(args.split_to[1].upper())
        split_count = 0
        for r in range(2, ws.max_row + 1):
            raw = ws.cell(r, col_idx).value
            if isinstance(raw, str) and raw.strip():
                ho, ten = split_vietnamese_name(title_case_vietnamese(normalize_whitespace(raw)))
                ws.cell(r, ho_idx).value = ho
                ws.cell(r, ten_idx).value = ten
                split_count += 1
        print(f"[INFO] Đã tách {split_count} dòng sang {args.split_to[0].upper()} & {args.split_to[1].upper()}")
        if args.preview:
            print("[PREVIEW MODE] Không có thay đổi nào được ghi.")
            return
        output_path = args.output or args.input.replace(".xlsx", "_names_cleaned.xlsx")
        wb.save(output_path)
        print(f"[DONE] Đã lưu tại: {output_path}")
        return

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
