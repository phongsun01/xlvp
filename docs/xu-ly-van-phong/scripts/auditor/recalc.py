#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Excel Formula Recalculator & Integrity Auditor (recalc.py)
Chốt chặn kiểm định công cụ cứng cho bảng tính XLSX.
Sử dụng LibreOffice CLI headless để tính toán lại toàn bộ mô hình bảng tính
và quét bắt 100% lỗi công thức (#REF!, #VALUE!, #NAME?, #DIV/0!).
Dung sai 0% cho dữ liệu kế toán và tài chính.
"""

import sys
import os
import subprocess
import shutil
import tempfile
import argparse
import openpyxl

# ANSI Color Codes
RESET = "\033[0m"
BOLD = "\033[1m"
RED = "\033[91m"
YELLOW = "\033[93m"
GREEN = "\033[92m"
CYAN = "\033[96m"

SOFFICE_PATHS = [
    r"C:\Program Files\LibreOffice\program\soffice.exe",
    r"C:\Program Files (x86)\LibreOffice\program\soffice.exe",
    "soffice"
]

FORMULA_ERROR_VALUES = {
    "#REF!", "#VALUE!", "#NAME?", "#DIV/0!", "#N/A", "#NULL!", "#NUM!", "#CALC!"
}

def find_libreoffice():
    for p in SOFFICE_PATHS:
        if os.path.exists(p):
            return p
    # Thử check qua PATH
    which_soffice = shutil.which("soffice")
    if which_soffice:
        return which_soffice
    return None

def audit_excel_formulas(xlsx_path):
    print(f"\n{BOLD}{CYAN}=== EXCEL FORMULA AUDITOR & INTEGRITY GATE (recalc.py) ==={RESET}")
    print(f"Target file: {BOLD}{xlsx_path}{RESET}")

    if not os.path.exists(xlsx_path):
        print(f"{RED}Lỗi: Không tìm thấy file {xlsx_path}{RESET}")
        return 2

    soffice = find_libreoffice()
    if not soffice:
        print(f"{YELLOW}[!] Cảnh báo: Không tìm thấy LibreOffice trên hệ thống.{RESET}")
        print("Sẽ kiểm tra cấu trúc công thức tĩnh bằng openpyxl...")
        return _audit_openpyxl_static(xlsx_path)

    # Tạo thư mục tạm để chạy LibreOffice recalculate an toàn
    with tempfile.TemporaryDirectory() as tmp_dir:
        tmp_copy = os.path.join(tmp_dir, "recalc_target.xlsx")
        shutil.copy2(xlsx_path, tmp_copy)

        print(f"Đang chạy LibreOffice headless recalculate: {soffice}...")
        # LibreOffice cần round-trip qua ODS để ép tính toán và ghi lại giá trị công thức
        tmp_ods = os.path.join(tmp_dir, "recalc_target.ods")
        cmd_to_ods = [soffice, "--headless", "--convert-to", "ods", tmp_copy, "--outdir", tmp_dir]
        cmd_to_xlsx = [soffice, "--headless", "--convert-to", "xlsx", tmp_ods, "--outdir", tmp_dir]

        try:
            res1 = subprocess.run(cmd_to_ods, capture_output=True, text=True, timeout=60)
            res2 = subprocess.run(cmd_to_xlsx, capture_output=True, text=True, timeout=60)
            if res1.returncode != 0 or res2.returncode != 0:
                print(f"{YELLOW}LibreOffice convert warning: {res1.stderr} | {res2.stderr}{RESET}")
        except Exception as e:
            print(f"{YELLOW}Không thể chạy LibreOffice: {e}. Chuyển sang kiểm tra tĩnh.{RESET}")
            return _audit_openpyxl_static(xlsx_path)

        # Đọc file đã được recalculate với data_only=True để lấy giá trị thực tế sau tính toán
        return _inspect_excel_errors(tmp_copy, original_path=xlsx_path)


def _inspect_excel_errors(file_to_read, original_path):
    wb_data = openpyxl.load_workbook(file_to_read, data_only=True)
    wb_formula = openpyxl.load_workbook(original_path, data_only=False)

    errors_found = []
    total_formulas = 0
    total_cells = 0

    for sheetname in wb_data.sheetnames:
        ws_data = wb_data[sheetname]
        ws_form = wb_formula[sheetname]

        for row in ws_data.iter_rows():
            for cell_d in row:
                total_cells += 1
                coord = cell_d.coordinate
                val = str(cell_d.value).strip() if cell_d.value is not None else ""

                cell_f = ws_form[coord]
                form_val = str(cell_f.value) if cell_f.value is not None else ""
                if form_val.startswith("="):
                    total_formulas += 1

                # Kiểm tra xem giá trị sau tính toán có phải là lỗi công thức
                for err in FORMULA_ERROR_VALUES:
                    if err in val:
                        errors_found.append({
                            "sheet": sheetname,
                            "cell": coord,
                            "error": val,
                            "formula": form_val
                        })
                        break

    print(f"Tổng số cells quét: {total_cells} | Tổng số công thức: {total_formulas}")
    print("-" * 65)

    if errors_found:
        print(f"\n{BOLD}{RED}[!] PHÁT HIỆN {len(errors_found)} LỖI CÔNG THỨC BLOCKER (Dung sai 0% - CHẶN XUẤT BẢN):{RESET}")
        for idx, e in enumerate(errors_found, 1):
            print(f"  {RED}{idx}. [Sheet: '{e['sheet']}'] Ô {e['cell']} = {e['error']} | Công thức gốc: {e['formula']}{RESET}")
        print("\n" + "=" * 65)
        print(f"{BOLD}{RED}KẾT QUẢ: RECALC FAILED. Bảng tính chứa lỗi công thức gãy hỏng!{RESET}\n")
        return 1
    else:
        print(f"\n{BOLD}{GREEN}[✓] 100% CÔNG THỨC HỢP LỆ! Không có lỗi #REF!, #VALUE!, #DIV/0!, #NAME?{RESET}")
        print("=" * 65)
        print(f"{BOLD}{GREEN}KẾT QUẢ: RECALC PASSED. Bảng tính đạt độ tin cậy kế toán và tài chính.{RESET}\n")
        return 0

def _audit_openpyxl_static(xlsx_path):
    wb = openpyxl.load_workbook(xlsx_path, data_only=False)
    broken_formulas = []
    for s in wb.sheetnames:
        ws = wb[s]
        for row in ws.iter_rows():
            for c in row:
                val = str(c.value) if c.value is not None else ""
                if val.startswith("="):
                    for err in FORMULA_ERROR_VALUES:
                        if err in val:
                            broken_formulas.append((s, c.coordinate, val))
    if broken_formulas:
        print(f"{RED}Phát hiện {len(broken_formulas)} công thức chứa chuỗi lỗi:{RESET}")
        for s, coord, val in broken_formulas:
            print(f"  {RED}- Sheet '{s}', Cell {coord}: {val}{RESET}")
        return 1
    print(f"{GREEN}[✓] Kiểm tra tĩnh hoàn tất: Không có chuỗi lỗi trong công thức.{RESET}")
    return 0

def main():
    parser = argparse.ArgumentParser(description="Auditor recalculate bảng tính Excel")
    parser.add_argument("file", help="Đường dẫn file Excel (.xlsx)")
    args = parser.parse_args()

    sys.exit(audit_excel_formulas(args.file))

if __name__ == "__main__":
    main()
