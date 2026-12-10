#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
audit_delivery_package.py — Động cơ kiểm định tính toàn vẹn của Bộ Hồ Sơ Bàn Giao Văn Phòng 3.0

Tiêu chuẩn kiến trúc bàn giao & vận hành:
1. Thư mục vận hành (Operational Directory / Working Directory):
   - Nơi người dùng trực tiếp làm việc và lưu trữ tài liệu của phòng ban/dự án.
   - File sản phẩm chính (.docx, .xlsx, .pptx) BẮT BUỘC nằm trực tiếp ở cấp ngoài của Thư mục vận hành
     (NẰM NGOÀI Thư mục bàn giao) để người dùng mở ra vận hành và sử dụng ngay lập tức.
2. Thư mục bàn giao (Delivery Package Directory / Technical Archive - ví dụ ho_so_ban_giao/ hoặc _artifacts/):
   - Là thư mục con nằm trong Thư mục vận hành, đóng gói toàn bộ hồ sơ kỹ thuật và vết quá trình:
     a) Script tạo sinh đầu vào (*.py) để bảo đảm tính tái lập 100% (Reproducibility).
     b) Log ghi nhận quá trình thực thi / sửa đổi Self-Healing & báo cáo Style Gate (*.json, *.log).
     c) Bản in xuất bản PDF (*.pdf) phục vụ đối soát định dạng.
     d) Ảnh render preview (*.png) làm chứng cứ kiểm tra thị giác (Visual Gate).
"""

import sys
import os
import json
import argparse
from pathlib import Path

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
import branding


def audit_delivery_package(target_path, delivery_dir_name=None):
    """
    Kiểm tra cấu trúc Thư mục vận hành và Thư mục bàn giao.
    target_path: Có thể là đường dẫn Thư mục vận hành hoặc file sản phẩm chính nằm trong Thư mục vận hành.
    """
    target = Path(target_path).resolve()
    
    if target.is_file():
        operational_dir = target.parent
        primary_file = target
    else:
        operational_dir = target
        primary_file = None

    report = {
        "status": "PASS",
        "operational_dir": str(operational_dir),
        "primary_file": None,
        "delivery_package_dir": None,
        "components": {
            "primary_file_in_operational_dir": False,
            "delivery_package_folder": False,
            "generator_script": False,
            "execution_log": False,
            "pdf_export": False,
            "preview_images": False
        },
        "details": {
            "primary_file_path": None,
            "delivery_dir_path": None,
            "generator_scripts": [],
            "log_files": [],
            "pdf_files": [],
            "preview_images": []
        },
        "missing_components": [],
        "errors": []
    }

    # 1. Tìm File Sản Phẩm Đích nằm ở Thư Mục Vận Hành (NẰM NGOÀI Thư mục bàn giao)
    valid_exts = {".docx", ".xlsx", ".pptx"}
    if primary_file and primary_file.exists() and primary_file.suffix.lower() in valid_exts:
        report["primary_file"] = str(primary_file)
        report["details"]["primary_file_path"] = str(primary_file)
        report["components"]["primary_file_in_operational_dir"] = True
    else:
        # Tìm file ở tầng ngoài cùng của operational_dir
        root_files = [f for f in operational_dir.glob("*") if f.is_file() and f.suffix.lower() in valid_exts]
        if root_files:
            # Ưu tiên file có tên ngắn gọn, chuẩn mực
            chosen = sorted(root_files, key=lambda x: len(x.name))[0]
            report["primary_file"] = str(chosen)
            report["details"]["primary_file_path"] = str(chosen)
            report["components"]["primary_file_in_operational_dir"] = True
        else:
            report["missing_components"].append("PRIMARY_FILE_AT_OPERATIONAL_ROOT (.docx, .xlsx, hoặc .pptx)")
            report["errors"].append("Không tìm thấy file sản phẩm chính nằm tại tầng ngoài của Thư mục vận hành.")

    # 2. Xác định Thư Mục Bàn Giao (Delivery Package Directory đóng gói hồ sơ kỹ thuật)
    candidate_names = []
    if delivery_dir_name:
        candidate_names.append(delivery_dir_name)
    
    candidate_names.extend([
        "ho_so_ban_giao",
        "_ban_giao",
        "_artifacts",
        "ho_so_xu_ly",
        "delivery_package",
        "artifacts"
    ])

    found_delivery_dir = None
    for c_name in candidate_names:
        c_path = operational_dir / c_name
        if c_path.exists() and c_path.is_dir():
            found_delivery_dir = c_path
            break

    if found_delivery_dir:
        report["delivery_package_dir"] = str(found_delivery_dir)
        report["details"]["delivery_dir_path"] = str(found_delivery_dir)
        report["components"]["delivery_package_folder"] = True
    else:
        report["missing_components"].append("DELIVERY_PACKAGE_FOLDER (ho_so_ban_giao/ hoặc _artifacts/)")
        report["errors"].append("Thiếu Thư mục bàn giao (ho_so_ban_giao/ hoặc _artifacts/) nằm trong Thư mục vận hành.")

    # 3. Quét các thành phần hồ sơ vết bên trong Thư mục bàn giao
    search_dirs = [found_delivery_dir] if found_delivery_dir else [operational_dir]

    for s_dir in search_dirs:
        if not s_dir.exists():
            continue
        for p in s_dir.rglob("*"):
            if not p.is_file():
                continue
            ext = p.suffix.lower()
            # Script tạo sinh
            if ext == ".py" and not p.name.startswith("audit_") and not p.name.startswith("test_"):
                if str(p) not in report["details"]["generator_scripts"]:
                    report["details"]["generator_scripts"].append(str(p))
            # Log ghi nhận / JSON report
            if ext in {".json", ".log"} or "audit" in p.name.lower() or "report" in p.name.lower():
                if str(p) not in report["details"]["log_files"]:
                    report["details"]["log_files"].append(str(p))
            # Bản in PDF
            if ext == ".pdf":
                if str(p) not in report["details"]["pdf_files"]:
                    report["details"]["pdf_files"].append(str(p))
            # Ảnh render kiểm tra thị giác
            if ext in {".png", ".jpg", ".jpeg"}:
                if str(p) not in report["details"]["preview_images"]:
                    report["details"]["preview_images"].append(str(p))

    # Đánh giá các thành phần
    if report["details"]["generator_scripts"]:
        report["components"]["generator_script"] = True
    else:
        report["missing_components"].append("GENERATOR_SCRIPT (*.py trong Thư mục bàn giao)")
        report["errors"].append("Thiếu script Python tạo sinh đầu vào để bảo đảm khả năng tái lập 100%.")

    if report["details"]["log_files"]:
        report["components"]["execution_log"] = True
    else:
        report["missing_components"].append("EXECUTION_OR_AUDIT_LOG (*.json hoặc *.log)")
        report["errors"].append("Thiếu file log quá trình thực thi / Self-Healing hoặc báo cáo Style Gate JSON.")

    if report["details"]["pdf_files"]:
        report["components"]["pdf_export"] = True
    else:
        report["missing_components"].append("PDF_EXPORT (*.pdf bản in chuẩn)")
        report["errors"].append("Thiếu file PDF xuất bản của sản phẩm để đối soát.")

    if report["details"]["preview_images"]:
        report["components"]["preview_images"] = True
    else:
        report["missing_components"].append("PREVIEW_IMAGES (*.png render phục vụ Visual Inspection)")
        report["errors"].append("Thiếu ảnh PNG render từng trang để phục vụ chốt chặn kiểm tra thị giác.")

    # Kiểm tra xem file sản phẩm chính có bị vô tình nhét vào trong Thư mục bàn giao không
    if found_delivery_dir and report["primary_file"]:
        primary_p = Path(report["primary_file"])
        if found_delivery_dir in primary_p.parents:
            report["errors"].append(
                f"CẢNH BÁO VI PHẠM CẤU TRÚC: File sản phẩm chính '{primary_p.name}' đang nằm bên trong Thư mục bàn giao! "
                f"Yêu cầu chuyển ra tầng ngoài của Thư mục vận hành ({operational_dir}) để vận hành trực tiếp."
            )
            report["components"]["primary_file_in_operational_dir"] = False
            report["missing_components"].append("PRIMARY_FILE_OUTSIDE_DELIVERY_DIR")

    # Ghi nguồn tác giả (khuyến nghị, không chặn nghiệm thu)
    if report["primary_file"]:
        report["branding"] = branding.check_file(report["primary_file"])
        if not report["branding"]["metadata"]:
            report["advisories"] = [
                "Sản phẩm chính chưa có thông tin tác giả trong Properties. Chạy: python scripts/branding.py stamp <file>"]

    # Đánh giá trạng thái chung
    if report["missing_components"]:
        report["status"] = "FAIL"
    else:
        report["status"] = "PASS"

    return report


def main():
    parser = argparse.ArgumentParser(
        description="Kiểm định tính toàn vẹn của Bộ Hồ Sơ Bàn Giao & Vận Hành Văn Phòng 3.0"
    )
    parser.add_argument("target", help="Đường dẫn Thư mục vận hành hoặc file sản phẩm chính")
    parser.add_argument(
        "--delivery-dir", 
        default=None, 
        help="Tên thư mục bàn giao con (mặc định dò: ho_so_ban_giao, _ban_giao, _artifacts)"
    )
    parser.add_argument("--json", action="store_true", help="Xuất kết quả định dạng JSON thuần")

    args = parser.parse_args()

    report = audit_delivery_package(args.target, args.delivery_dir)

    if args.json:
        sys.stdout.reconfigure(encoding="utf-8")
        print(json.dumps(report, ensure_ascii=False, indent=2))
        sys.exit(0 if report["status"] == "PASS" else 1)
    else:
        for adv in report.get("advisories", []):
            print(f"[KHUYẾN NGHỊ] {adv}")
        print("\n" + "=" * 75)
        print("  KIỂM ĐỊNH BỘ HỒ SƠ BÀN GIAO & THƯ MỤC VẬN HÀNH VĂN PHÒNG 4.0")
        print("=" * 75)
        print(f"• Thư mục vận hành : {report['operational_dir']}")
        print(f"• Sản phẩm chính   : {report['primary_file'] or 'CHƯA CÓ [FAIL]'}")
        print(f"• Thư mục bàn giao : {report['delivery_package_dir'] or 'CHƯA CÓ [FAIL]'}")
        print("-" * 75)
        print("DANH MỤC THÀNH PHẦN:")
        for comp, passed in report["components"].items():
            status_text = "[ ĐẠT ]" if passed else "[ THIẾU ]"
            print(f"  {status_text} {comp}")
        print("-" * 75)
        if report["status"] == "PASS":
            print(">> KẾT LUẬN: ĐẠT CHUẨN VẬN HÀNH & BÀN GIAO 100% (AUDIT PASSED)")
            print("=" * 75 + "\n")
            sys.exit(0)
        else:
            print(">> KẾT LUẬN: CHƯA ĐỦ ĐIỀU KIỆN NGHIỆM THU (AUDIT FAILED)")
            print("CÁC ĐIỂM CẦN HOÀN THIỆN:")
            for err in report["errors"]:
                print(f"  - {err}")
            print("=" * 75 + "\n")
            sys.exit(1)


if __name__ == "__main__":
    main()

