import json
import sys
from pathlib import Path

from PIL import Image, ImageDraw

_SCRIPTS_DIR = Path(__file__).resolve().parent.parent / "boc-tach-pdf" / "scripts"
if str(_SCRIPTS_DIR) not in sys.path:
    sys.path.insert(0, str(_SCRIPTS_DIR))

from detect_tables import detect_tables_in_image, process_tables_for_dir  # noqa: E402
from preprocess_images import process_all  # noqa: E402


def _make_sample_table_page(path: Path) -> None:
    img = Image.new("RGB", (800, 1000), "white")
    draw = ImageDraw.Draw(img)

    # Vẽ bảng 3 hàng x 4 cột (từ x=80..720, y=120..360)
    xs = [80, 180, 380, 560, 720]
    ys = [120, 200, 280, 360]
    for y in ys:
        draw.line([(xs[0], y), (xs[-1], y)], fill="black", width=3)
    for x in xs:
        draw.line([(x, ys[0]), (x, ys[-1])], fill="black", width=3)

    # Vẽ một dòng text giả bên dưới không phải bảng
    draw.rectangle([80, 450, 420, 470], fill="black")
    img.save(path)


def test_detect_tables_in_image_3x4(tmp_path):
    img_path = tmp_path / "page_001.png"
    _make_sample_table_page(img_path)

    res = detect_tables_in_image(img_path, backend="opencv")
    assert res["backend"] == "opencv"
    assert len(res["tables"]) == 1
    tbl = res["tables"][0]
    assert tbl["rows"] == 3
    assert tbl["cols"] == 4
    assert len(tbl["row_ys"]) == 4
    assert len(tbl["col_xs"]) == 5


def test_process_tables_and_preprocess_integration(tmp_path):
    proc_dir = tmp_path / "doc_processing"
    in_dir = proc_dir / "01.input"
    in_dir.mkdir(parents=True)

    _make_sample_table_page(in_dir / "page_001.png")
    # Trang 2 không có bảng
    Image.new("RGB", (800, 1000), "white").save(in_dir / "page_002.png")

    process_all(str(proc_dir), enhance=False, detect_tables=True)

    summary_file = proc_dir / "02.process" / "tables_summary.json"
    p1_file = proc_dir / "02.process" / "page_001_tables.json"
    p2_file = proc_dir / "02.process" / "page_002_tables.json"

    assert summary_file.exists()
    assert p1_file.exists()
    assert not p2_file.exists()

    summary = json.loads(summary_file.read_text(encoding="utf-8"))
    assert summary["total_pages"] == 2
    assert "page_001.png" in summary["pages_with_tables"]
    assert summary["pages_with_tables"]["page_001.png"][0]["rows"] == 3
    assert summary["pages_with_tables"]["page_001.png"][0]["cols"] == 4
