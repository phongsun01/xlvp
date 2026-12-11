"""detect_tables.py — Tiền xử lý nhận diện cấu trúc bảng biểu trước khi OCR (A.7).

Mặc định dùng OpenCV (morphological horizontal/vertical line detection) để phát hiện
vùng bảng có kẻ khung, số hàng/cột và tọa độ lưới, xuất ra JSON trong `02.process/`.
Chừa sẵn tham số `backend` để cắm thêm model ONNX (`tsr.onnx`) cho bảng không viền sau này.

Usage:
    python detect_tables.py <thư_mục_processing>
"""

from __future__ import annotations

import argparse
import json
from pathlib import Path
from typing import Any, Dict, List


def _cluster_positions(indices: List[int], gap: int = 8) -> List[int]:
    """Gom nhóm các tọa độ đường kẻ liền kề thành một vị trí đại diện (trung bình)."""
    if not indices:
        return []
    groups: List[List[int]] = [[indices[0]]]
    for val in indices[1:]:
        if val - groups[-1][-1] <= gap:
            groups[-1].append(val)
        else:
            groups.append([val])
    return [int(sum(g) / len(g)) for g in groups]


def detect_tables_opencv(image_path: str | Path) -> Dict[str, Any]:
    """Phát hiện bảng có kẻ khung bằng OpenCV morphology (không cần model nặng)."""
    try:
        import cv2
        import numpy as np
    except ImportError:
        return {"backend": "unavailable", "tables": [], "error": "opencv-python chưa được cài đặt"}

    img = cv2.imread(str(image_path), cv2.IMREAD_GRAYSCALE)
    if img is None:
        return {"backend": "opencv", "tables": [], "error": f"Không đọc được ảnh: {image_path}"}

    img_h, img_w = img.shape[:2]
    _, binary = cv2.threshold(img, 0, 255, cv2.THRESH_BINARY_INV | cv2.THRESH_OTSU)

    # Tách đường kẻ ngang và đường kẻ dọc
    h_len = max(25, img_w // 40)
    v_len = max(25, img_h // 40)
    h_kernel = cv2.getStructuringElement(cv2.MORPH_RECT, (h_len, 1))
    v_kernel = cv2.getStructuringElement(cv2.MORPH_RECT, (1, v_len))

    horiz = cv2.dilate(cv2.erode(binary, h_kernel, iterations=1), h_kernel, iterations=1)
    vert = cv2.dilate(cv2.erode(binary, v_kernel, iterations=1), v_kernel, iterations=1)

    grid = cv2.add(horiz, vert)
    grid = cv2.dilate(grid, cv2.getStructuringElement(cv2.MORPH_RECT, (3, 3)), iterations=1)

    contours, _ = cv2.findContours(grid, cv2.RETR_EXTERNAL, cv2.CHAIN_APPROX_SIMPLE)

    tables: List[Dict[str, Any]] = []
    for cnt in contours:
        x, y, w, h = cv2.boundingRect(cnt)
        if w < 80 or h < 40:
            continue

        roi_h = horiz[y : y + h, x : x + w]
        roi_v = vert[y : y + h, x : x + w]

        # Đường kẻ ngang thực sự phải trải rộng đáng kể theo chiều ngang của bảng
        row_proj = (roi_h > 0).sum(axis=1)
        col_proj = (roi_v > 0).sum(axis=0)

        h_indices = [int(i) for i, count in enumerate(row_proj) if count >= max(20, int(w * 0.35))]
        v_indices = [int(i) for i, count in enumerate(col_proj) if count >= max(15, int(h * 0.35))]

        row_ys = _cluster_positions(h_indices, gap=max(6, h // 100))
        col_xs = _cluster_positions(v_indices, gap=max(6, w // 100))

        # Cần ít nhất 2 đường ngang và 2 đường dọc (tối thiểu 1 ô có viền khép kín)
        if len(row_ys) < 2 or len(col_xs) < 2:
            continue

        num_rows = len(row_ys) - 1
        num_cols = len(col_xs) - 1
        if num_rows < 1 or num_cols < 2:
            continue

        tables.append(
            {
                "bbox": [int(x), int(y), int(w), int(h)],
                "rows": num_rows,
                "cols": num_cols,
                "row_ys": [int(y + ry) for ry in row_ys],
                "col_xs": [int(x + cx) for cx in col_xs],
            }
        )

    tables.sort(key=lambda t: (t["bbox"][1], t["bbox"][0]))
    return {"backend": "opencv", "image_size": [int(img_w), int(img_h)], "tables": tables}


def detect_tables_in_image(image_path: str | Path, backend: str = "opencv") -> Dict[str, Any]:
    """Entry point nhận diện cấu trúc bảng; chừa hook cho `onnx` (`tsr.onnx`) sau này."""
    if backend == "opencv":
        return detect_tables_opencv(image_path)
    raise ValueError(f"Backend nhận diện bảng chưa được hỗ trợ: {backend}")


def process_tables_for_dir(processing_dir: str | Path, backend: str = "opencv") -> Dict[str, Any]:
    """Quét toàn bộ `01.input/page_*.png` và ghi metadata bảng ra `02.process/`."""
    base_dir = Path(processing_dir)
    input_dir = base_dir / "01.input"
    process_dir = base_dir / "02.process"
    process_dir.mkdir(parents=True, exist_ok=True)

    images = sorted(input_dir.glob("page_*.png"))
    summary: Dict[str, Any] = {"backend": backend, "total_pages": len(images), "pages_with_tables": {}}

    for img_path in images:
        res = detect_tables_in_image(img_path, backend=backend)
        tables = res.get("tables", [])
        if tables:
            out_file = process_dir / f"{img_path.stem}_tables.json"
            payload = {"image": img_path.name, **res}
            out_file.write_text(json.dumps(payload, ensure_ascii=False, indent=2), encoding="utf-8")
            summary["pages_with_tables"][img_path.name] = [
                {"bbox": t["bbox"], "rows": t["rows"], "cols": t["cols"]} for t in tables
            ]

    (process_dir / "tables_summary.json").write_text(
        json.dumps(summary, ensure_ascii=False, indent=2),
        encoding="utf-8",
    )
    return summary


def main() -> None:
    parser = argparse.ArgumentParser(description="Nhận diện cấu trúc bảng biểu trước khi OCR")
    parser.add_argument("processing_dir", help="Thư mục *_processing")
    parser.add_argument("--backend", default="opencv", choices=["opencv"], help="Backend nhận diện bảng")
    args = parser.parse_args()

    summary = process_tables_for_dir(args.processing_dir, backend=args.backend)
    print(
        f"[OK] Đã quét {summary['total_pages']} trang — phát hiện bảng ở "
        f"{len(summary['pages_with_tables'])} trang."
    )


if __name__ == "__main__":
    main()
