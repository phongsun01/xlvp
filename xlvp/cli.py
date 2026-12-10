from __future__ import annotations

import argparse
import json
import sys
from datetime import datetime
from typing import List, Optional

from .checkpoint import CheckpointManager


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

    return parser


def main(argv: Optional[List[str]] = None) -> int:
    parser = build_parser()
    args = parser.parse_args(argv)
    mgr = CheckpointManager(checkpoint_dir=args.checkpoint_dir)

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

    except Exception as exc:
        print(f"Lỗi: {exc}", file=sys.stderr)
        return 1

    return 0


if __name__ == "__main__":
    raise SystemExit(main())
