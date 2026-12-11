from __future__ import annotations

import argparse
import json
import sys
from datetime import datetime
from pathlib import Path
from typing import List, Optional

from .checkpoint import CheckpointManager
from .live_com import detect_live_office
from .patch import excel_apply_patch, word_apply_patch
from .script_runner import run_excel_script
from .spellcheck import SpellDictionary, audit_paragraphs
from .structure import (
    get_document_outline,
    get_structure_map,
    get_workbook_overview,
    read_paragraphs,
    read_range,
    read_tables,
)


def _format_ts(ts: float) -> str:
    return datetime.fromtimestamp(ts).strftime("%Y-%m-%d %H:%M:%S")


def build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(
        prog="xlvp",
        description="CLI quản lý checkpoint/undo cho tài liệu văn phòng XLVP",
    )
    sub = parser.add_subparsers(dest="command", required=True)

    p_undo = sub.add_parser("undo", help="Hoàn tác các thay đổi gần nhất trên file")
    p_undo.add_argument("file", help="Đường dẫn file tài liệu (.docx, .xlsx, .pptx)")
    p_undo.add_argument("--steps", type=int, default=1, help="Số bước hoàn tác (mặc định: 1)")
    p_undo.add_argument("--checkpoint-dir", default=None, help="Thư mục lưu checkpoint tùy chỉnh")
    p_undo.add_argument("--json", action="store_true", help="Xuất kết quả dạng JSON")

    p_hist = sub.add_parser("history", help="Xem lịch sử checkpoint của file")
    p_hist.add_argument("file", help="Đường dẫn file tài liệu")
    p_hist.add_argument("--checkpoint-dir", default=None, help="Thư mục lưu checkpoint tùy chỉnh")
    p_hist.add_argument("--json", action="store_true", help="Xuất kết quả dạng JSON")

    p_clear = sub.add_parser("clear-history", help="Xóa toàn bộ checkpoint của file")
    p_clear.add_argument("file", help="Đường dẫn file tài liệu")
    p_clear.add_argument("--checkpoint-dir", default=None, help="Thư mục lưu checkpoint tùy chỉnh")

    p_outline = sub.add_parser("outline", help="Xem mục lục / cấu trúc NĐ 30 của file DOCX")
    p_outline.add_argument("file", help="Đường dẫn file .docx")
    p_outline.add_argument("--json", action="store_true", help="Xuất kết quả dạng JSON")

    p_map = sub.add_parser("map", help="Xem bản đồ cấu trúc gọn (DOCX hoặc XLSX)")
    p_map.add_argument("file", help="Đường dẫn file .docx hoặc .xlsx")
    p_map.add_argument("--json", action="store_true", help="Xuất kết quả dạng JSON")

    p_read = sub.add_parser("read", help="Đọc đoạn/bảng DOCX hoặc dải ô XLSX")
    p_read.add_argument("file", help="Đường dẫn file .docx hoặc .xlsx")
    p_read.add_argument("--start", type=int, default=0, help="paragraphIndex bắt đầu (DOCX)")
    p_read.add_argument("--count", type=int, default=20, help="Số đoạn cần đọc (DOCX)")
    p_read.add_argument("--table", type=int, default=None, help="tableIndex cần đọc (DOCX)")
    p_read.add_argument("--sheet", default=None, help="Tên sheet (XLSX)")
    p_read.add_argument("--range", dest="range_addr", default="A1:Z50", help="Dải ô (XLSX)")
    p_read.add_argument("--json", action="store_true", help="Xuất kết quả dạng JSON")

    p_script = sub.add_parser("run-script", help="Chạy script biến đổi bảng tính XLSX trong sandbox")
    p_script.add_argument("file", help="Đường dẫn file .xlsx")
    grp = p_script.add_mutually_exclusive_group(required=True)
    grp.add_argument("--code", help="Đoạn mã Python chạy trên bridge")
    grp.add_argument("--script", help="Đường dẫn file script .py")
    p_script.add_argument("--read-only", action="store_true", help="Chạy thử không ghi xuống đĩa")
    p_script.add_argument("--timeout", type=int, default=10, help="Giới hạn thời gian (giây, mặc định 10)")
    p_script.add_argument("--checkpoint-dir", default=None, help="Thư mục lưu checkpoint tùy chỉnh")

    p_live = sub.add_parser("live-status", help="Kiểm tra trạng thái Live COM (Windows) hoặc Direct OOXML")
    p_live.add_argument("--json", action="store_true", help="Xuất kết quả dạng JSON")

    p_spell = sub.add_parser("spellcheck", help="Kiểm tra chính tả hành chính hoặc quản lý từ điển tự học")
    p_spell.add_argument("file", nargs="?", default=None, help="Đường dẫn file .docx cần soát chính tả")
    p_spell.add_argument("--learn-typo", nargs=2, metavar=("WRONG", "CORRECT"), help="Dạy thêm cặp lỗi -> sửa đúng")
    p_spell.add_argument("--ignore", metavar="TERM", help="Thêm ngoại lệ hợp lệ vào từ điển tự học")
    p_spell.add_argument("--clear-learned", action="store_true", help="Xóa toàn bộ mục tự học")
    p_spell.add_argument("--stats", action="store_true", help="Xem thống kê từ điển")
    p_spell.add_argument("--store", default=None, help="Đường dẫn file JSON lưu từ điển tự học")
    p_spell.add_argument("--json", action="store_true", help="Xuất kết quả dạng JSON")

    p_pw = sub.add_parser("patch-word", help="Áp dụng patch cục bộ lên file DOCX theo paragraphIndex")
    p_pw.add_argument("file", help="Đường dẫn file .docx")
    pw_grp = p_pw.add_mutually_exclusive_group(required=True)
    pw_grp.add_argument("--patch-json", help="Chuỗi JSON mảng các patch")
    pw_grp.add_argument("--patch-file", help="Đường dẫn file JSON mảng các patch")
    p_pw.add_argument("--checkpoint-dir", default=None, help="Thư mục lưu checkpoint tùy chỉnh")

    p_pe = sub.add_parser("patch-excel", help="Áp dụng patch cục bộ lên file XLSX/XLSM")
    p_pe.add_argument("file", help="Đường dẫn file .xlsx/.xlsm")
    pe_grp = p_pe.add_mutually_exclusive_group(required=True)
    pe_grp.add_argument("--patch-json", help="Chuỗi JSON mảng các patch")
    pe_grp.add_argument("--patch-file", help="Đường dẫn file JSON mảng các patch")
    p_pe.add_argument("--sheet", default=None, help="Tên sheet đích")
    p_pe.add_argument("--checkpoint-dir", default=None, help="Thư mục lưu checkpoint tùy chỉnh")

    return parser


def main(argv: Optional[List[str]] = None) -> int:
    parser = build_parser()
    args = parser.parse_args(argv)
    mgr = CheckpointManager(checkpoint_dir=getattr(args, "checkpoint_dir", None))

    try:
        if args.command == "undo":
            result = mgr.undo(args.file, steps=args.steps)
            if args.json:
                print(json.dumps(result, ensure_ascii=False, indent=2))
            elif result["deleted"]:
                print(f"[UNDO] Đã xóa file mới tạo: {result['target_path']} (lùi {result['steps_undone']} bước)")
            else:
                print(
                    f"[UNDO] Đã khôi phục {result['target_path']} "
                    f"(lùi {result['steps_undone']} bước, sha256={result['sha256'][:12]}...)"
                )
            return 0

        if args.command == "history":
            entries = mgr.history(args.file)
            if args.json:
                print(json.dumps(entries, ensure_ascii=False, indent=2))
            elif not entries:
                print(f"Không có checkpoint nào cho: {args.file}")
            else:
                print(f"Lịch sử checkpoint ({len(entries)} bước) cho {args.file}:")
                for idx, entry in enumerate(reversed(entries), start=1):
                    sha_info = (entry.get("sha256_before") or "new-file")[:12]
                    print(
                        f"  {idx}. [{_format_ts(entry['timestamp'])}] "
                        f"{entry['label']} (id={entry['checkpoint_id']}, before={sha_info})"
                    )
            return 0

        if args.command == "clear-history":
            mgr.clear_history(args.file)
            print(f"Đã xóa lịch sử checkpoint cho: {args.file}")
            return 0

        if args.command == "outline":
            data = get_document_outline(args.file)
            if args.json:
                print(json.dumps(data, ensure_ascii=False, indent=2))
            else:
                print(f"Outline ({len(data['outline'])} mục / {data['total_paragraphs']} đoạn):")
                for item in data["outline"]:
                    indent = "  " * (item["level"] - 1)
                    print(f"  {indent}[p:{item['paragraphIndex']}] {item['text']}")
            return 0

        if args.command == "map":
            ext = Path(args.file).suffix.lower()
            data = get_workbook_overview(args.file) if ext == ".xlsx" else get_structure_map(args.file)
            print(json.dumps(data, ensure_ascii=False, indent=2))
            return 0

        if args.command == "read":
            ext = Path(args.file).suffix.lower()
            if ext == ".xlsx":
                data = read_range(args.file, sheet=args.sheet, range_addr=args.range_addr)
            elif args.table is not None:
                data = read_tables(args.file, table_index=args.table)
            else:
                data = read_paragraphs(args.file, start=args.start, count=args.count)
            print(json.dumps(data, ensure_ascii=False, indent=2))
            return 0

        if args.command == "run-script":
            code = args.code if args.code is not None else Path(args.script).read_text(encoding="utf-8")
            result = run_excel_script(
                args.file,
                code,
                read_only=args.read_only,
                timeout_sec=args.timeout,
                checkpoint_dir=args.checkpoint_dir,
            )
            print(json.dumps(result, ensure_ascii=False, indent=2))
            return 0 if result.get("ok") else 1

        if args.command == "live-status":
            status = detect_live_office()
            print(json.dumps(status, ensure_ascii=False, indent=2))
            return 0

        if args.command == "spellcheck":
            dic = SpellDictionary(learned_store_path=args.store)
            if args.learn_typo:
                dic.learned.learn_typo(args.learn_typo[0], args.learn_typo[1])
            if args.ignore:
                dic.learned.learn_exception(args.ignore)
            if args.clear_learned:
                dic.learned.clear()
            if args.file:
                data = read_paragraphs(args.file, start=0, count=10000)
                texts = [p.get("text", "") for p in data.get("paragraphs", [])]
                findings = [
                    {"paragraphIndex": idx, **issue.to_dict()}
                    for idx, issue in audit_paragraphs(texts, dic)
                ]
                if args.json:
                    print(json.dumps({"file": args.file, "issues": findings, "stats": dic.stats()}, ensure_ascii=False, indent=2))
                else:
                    print(f"Tìm thấy {len(findings)} gợi ý chính tả trong {args.file}:")
                    for f in findings:
                        print(f"  [p:{f['paragraphIndex']}] '{f['token']}' -> '{f['suggestion']}' ({f['source']})")
                return 0
            print(json.dumps(dic.stats(), ensure_ascii=False, indent=2))
            return 0

        if args.command == "patch-word":
            raw = args.patch_json if args.patch_json is not None else Path(args.patch_file).read_text(encoding="utf-8")
            patches = json.loads(raw)
            result = word_apply_patch(args.file, patches, checkpoint_dir=args.checkpoint_dir)
            print(json.dumps(result, ensure_ascii=False, indent=2))
            return 0

        if args.command == "patch-excel":
            raw = args.patch_json if args.patch_json is not None else Path(args.patch_file).read_text(encoding="utf-8")
            patches = json.loads(raw)
            result = excel_apply_patch(args.file, patches, sheet=args.sheet, checkpoint_dir=args.checkpoint_dir)
            print(json.dumps(result, ensure_ascii=False, indent=2))
            return 0

    except Exception as exc:
        print(f"Lỗi: {exc}", file=sys.stderr)
        return 1

    return 0


if __name__ == "__main__":
    raise SystemExit(main())
