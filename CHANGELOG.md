# Nhật Ký Thay Đổi (Changelog) - Bộ Công Cụ XLVP

Toàn bộ lịch sử nâng cấp, sửa lỗi và cải tiến của dự án.

## [2.5.0] - 2026-12-11

### 📌 Tính năng Mới (Features)
* **Từ điển chính tả hành chính 4 lớp & tự học (`xlvp/spellcheck.py`, A.1)**:
  * Xây dựng bộ kiểm tra chính tả thuần Python stdlib gồm lỗi hay gặp/dính chữ/Telex (`xlvp/spellcheck_data/common_typos.json`), ngoại lệ hành chính (`exceptions.json`: `30/2020/nđ-cp`, `05-hd/vptw`, `bch`, `bhxh`, `ubnd`, `cccd`...), thuật ngữ hành chính (`office_terms.txt`) và cơ chế tự học bền vững (`LearnedSpellStore` tại `~/.xlvp/spellcheck_learned.json`).
  * Tích hợp vào `scripts/vietnamese_office_linter.py` (Tier 2 `SPELLCHECK`), lệnh CLI `xlvp spellcheck` (`--learn-typo`, `--ignore`, `--clear-learned`, `--stats`, `--json`), cập nhật `standards/micro_typography_vn.md` và `nd30-sualoi/SKILL.md`.
* **Mở rộng làm sạch & chuẩn hóa dữ liệu Excel (`xlvp/excel_clean.py`, A.4)**:
  * Bổ sung chuẩn hóa CCCD 12 số (khôi phục số `0` đầu), SĐT 10 số (`+84`/`84`/thiếu `0`), ngày sinh `DD/MM/YYYY`, ép kiểu số thực hỗ trợ cả định dạng VN/EN (`parse_float_vn`), tách/gộp họ tên tiếng Việt, và dọn rác bảng tính (`clean_workbook_junk`: xóa Defined Name ẩn/lỗi, Style tùy biến dư thừa, Hyperlink, Shape/Image và thu gọn `print_area`).
  * Tích hợp vào `clean-data-xls/scripts/clean_xlsx.py`, `clean_vietnamese_names.py` (`--split-to`, `--merge-from`) và `clean-data-xls/SKILL.md`.
* **Nhận diện cấu trúc bảng trước khi OCR (`boc-tach-pdf/scripts/detect_tables.py`, A.7)**:
  * Triển khai bộ phát hiện lưới bảng có kẻ khung bằng OpenCV (`morphology` ngang/dọc, **0 MB** cài thêm) tích hợp vào `preprocess_images.py`, xuất `02.process/tables_summary.json` và `page_NNN_tables.json` cho tầng `faithful` của `boc-tach-pdf` (chừa sẵn hook `backend` cho `tsr.onnx` sau này).

### 🛠️ Kiểm thử
* Bổ sung `tests/test_spellcheck.py`, `tests/test_excel_clean.py`, `tests/test_table_detect.py`: **46 passed, 2 deselected** (bằng `-k "not windows"` trên Windows).

## [2.4.1] - 2026-12-10

### 🛡️ Bảo mật & Vá lỗi (Security & Bug Fixes)
* **Siết sandbox `xlvp/script_runner.py`**: Thay thế việc trả về module Python thật bằng `SimpleNamespace` allowlist cho từng module (`math`, `re`, `datetime`, `json`, `statistics`, `collections`, `itertools`, `decimal` — không còn `_sys`/`codecs`), chặn thuộc tính `_` trong AST, và tự động truyền `PYTHONPATH` cho worker subprocess.
* **Sửa lệch chỉ số `word_apply_patch` (`xlvp/patch.py`)**: Resolve toàn bộ tham chiếu `Paragraph` trên tài liệu gốc trước khi chèn/xóa để `insert_after`/`delete` không làm lệch `paragraphIndex` của các patch sau.
* **An toàn Excel & log fallback (`xlvp/patch.py`)**: Hỗ trợ `keep_vba=True` cho `.xlsm`, cảnh báo khi file có PivotTable lúc fallback `openpyxl`, và ghi log ra `stderr` khi `officecli` lỗi thay vì nuốt lỗi.
* **Sửa `xlvp/structure.py`, `xlvp/checkpoint.py`, `xlvp/patch.py`, `xlvp/live_com.py`, `xlvp/cli.py`**:
  * `structure.py`: Nhận diện tiêu đề NĐ 30 (`QUYẾT ĐỊNH`, `NGHỊ QUYẾT`...), bỏ qua `w:delText` (Track Changes), đọc cả bảng lồng nhau trong `read_tables()`, và parse `xl/styles.xml` để trả ngày Excel dạng ISO `YYYY-MM-DD`.
  * `checkpoint.py`: Chuẩn hóa `normcase` trên Windows, chịu lỗi khi `manifest.json` hỏng, bỏ qua không ghi checkpoint rỗng khi file không đổi, và chỉ xóa snapshot trung gian sau khi khôi phục + kiểm tra SHA-256 thành công.
  * `patch.py`: Kiểm tra và báo lỗi khi dict patch chứa key lạ (như `"op"`), nhánh `officecli` tự lấy tên sheet đầu tiên trong workbook thay vì mặc định cứng `"Sheet1"`.
  * `live_com.py`: Thêm `timeout_sec=15.0` cho `thread.join()` để tránh treo khi Office hiện hộp thoại.
  * `cli.py`: Xóa khối `run-script`/`live-status` bị lặp và bổ sung lệnh `xlvp patch-word`, `xlvp patch-excel`.
* **Sửa `pyproject.toml`, `xlvp/client.py`, `tests/test_client.py`**: Khai báo `python-docx>=1.0.0` và `openpyxl>=3.1.0` trong `dependencies`, truyền twips số cho `/body/sectPr` của `officecli`, skip `test_client.py` khi thiếu `officecli` trên Linux, và dùng `TemporaryDirectory`.
* **Kiểm thử**: **35/35 unit test pass** trên Windows có MS Office & OfficeCLI (**31 pass + 4 skip** trên Linux không có OfficeCLI/COM).

## [2.4.0] - 2026-12-10

### 📌 Tính năng Mới (Features)
* **Structure Map, Outline & Dual-Backend Patch (`xlvp/structure.py`, `xlvp/patch.py`)**:
  * Đọc mục lục/cấu trúc NĐ 30 (`get_document_outline`, `get_structure_map`, `read_paragraphs`, `read_tables`, `get_workbook_overview`, `read_range`) hoàn toàn bằng Python stdlib (`zipfile` + `ElementTree`), thống nhất 1 định nghĩa `paragraphIndex` (0-based `<w:p>` cấp 1 trong `<w:body>`) khớp 1-1 với `python-docx`.
  * `word_apply_patch` dùng `python-docx` trên cả Windows & Linux; `excel_apply_patch` ưu tiên `officecli` khi có sẵn trên Windows và tự động fallback sang `openpyxl` trên Linux. Cả hai tự động tạo checkpoint trước khi sửa.
* **Script Runner Sandbox cho Excel (`xlvp/script_runner.py`)**:
  * Chạy script biến đổi bảng tính trong subprocess cô lập với Workbook Bridge API (`list_sheets`, `get_used_range`, `read_range`, `write_range`, `create_sheet`, `from_serial_date`, `to_serial_date`), chế độ `read_only=True` (preview), lọc AST sơ bộ, giới hạn `resource.setrlimit` + `killpg` trên Linux và `taskkill /F /T` trên Windows.
* **Chế độ Live COM tùy chọn trên Windows (`xlvp/live_com.py`)**:
  * Bổ sung extra `windows-com` (`pywin32>=306`) trong `pyproject.toml`, dùng lazy import theo `sys.platform == "win32"` và luồng STA riêng để đọc `Selection`, tạo Chart/PivotTable và xuất PDF từ Excel/Word đang mở; trả trạng thái fallback sạch trên Linux.
* **CLI mở rộng (`xlvp/cli.py`)**: Bổ sung các lệnh `xlvp outline`, `xlvp map`, `xlvp read`, `xlvp run-script`, `xlvp live-status`, `xlvp patch-word`, `xlvp patch-excel`.

### 🛠️ Kiểm thử & Tài liệu
* Bổ sung `tests/test_structure_patch.py`, `tests/test_script_runner.py`, `tests/test_live_com_fallback.py`, `tests/test_live_com_windows.py` (27/27 unit test tại thời điểm phát hành `v2.4.0`).
* Cập nhật `SKILL.md`, `nd30-sualoi/SKILL.md`, `clean-data-xls/SKILL.md`, `README.md` và chốt hướng Tauri cho Mục 5 trong `docs/ke-hoach-nang-cap-tu-rainyai.md`.

## [2.3.0] - 2026-12-10

### 📌 Tính năng Mới (Features)
* **Hệ thống `Checkpoint / Undo` đa nền tảng (`xlvp/checkpoint.py`)**: Tự động chụp snapshot trước khi sửa tài liệu (`.docx`, `.xlsx`, `.pptx`) vào `tempfile.gettempdir()/xlvp_checkpoints`, chuẩn hóa đường dẫn bằng `Path.resolve()` (tương thích symlink và case-sensitive trên Linux), kiểm tra toàn vẹn bằng SHA-256 và giới hạn mặc định 20 bước gần nhất.
* **CLI `xlvp` (`xlvp/cli.py`)**: Bổ sung `[project.scripts]` trong `pyproject.toml` với các lệnh `xlvp undo <file> [--steps N]`, `xlvp history <file>`, `xlvp clear-history <file>`.
* **Tích hợp Dual-Path**: Gắn checkpoint tự động vào `XLVPClient.execute_batch()` / `convert_markdown_to_docx()` (kèm `client.undo()` / `client.history()`) và đường Python fallback trong `clean-data-xls/scripts/clean_xlsx.py` khi chạy trên Linux hoặc không có `officecli`.

### 🛠️ Cải tiến & Kiểm thử
* **Cập nhật `scripts/install_linux.sh`**: Tự động chạy `pip install -e .` để kích hoạt lệnh CLI `xlvp` trên Linux.
* **Khôi phục `tests/`**: Bổ sung `tests/test_checkpoint.py` (8 unit test đa nền tảng dùng `tempfile.TemporaryDirectory`) và cập nhật kế hoạch nâng cấp tại `docs/ke-hoach-nang-cap-tu-rainyai.md`.

## [2.2.0] - 2026-10-22

### 📌 Cải tiến Tài liệu & Đồng bộ Hệ sinh thái
* **Viết lại toàn diện README.md**: Trình bày chi tiết kiến trúc dự án, hướng dẫn tích hợp Dual-Track (Chuẩn NĐ 30 & Chuẩn Thẩm mỹ Doanh nghiệp), tài liệu hóa 5 phân hệ cốt lõi (`xlvp`, `boc-tach-pdf`, `nd30-document-drafter`, `nd30-sualoi`, `clean-data-xls`), cẩm nang OfficeCLI và hướng dẫn tích hợp AI Agent.
* **Đồng bộ hóa phiên bản thư viện Python**: Cập nhật `pyproject.toml` lên phiên bản `2.2.0`.

## [2.1.1] - 2026-08-10

### 🛠️ Sửa lỗi (Bug Fixes)
* **Khắc phục lỗi chạy tự động không tương tác**: Bổ sung cờ `--non-interactive` (hoặc `-y`) cho các script trong `clean-data-xls` (`clean_xlsx.py`, `clean_vietnamese_names.py`) để tránh treo khi chạy nền qua Agent.
* Chuẩn hóa tham số CLI đầu vào và dọn dẹp các tệp ảnh tạm.

## [2.1.0] - 2026-08-10

### 📌 Nâng cấp & Tính năng Mới (Features)
* **Tích hợp Sub-skill `clean-data-xls`**: Bổ sung bộ công cụ làm sạch và chuẩn hóa dữ liệu bảng tính Excel. Hỗ trợ tự động phát hiện và sửa 9 loại lỗi phổ biến (khoảng trắng thừa, số dạng text, lỗi định dạng ngày tiếng Việt...).
* Đăng ký slash command mới `/cc donxls <đường_dẫn>` trong lõi Agent giúp gọi nhanh bộ công cụ chuẩn hóa Excel thông qua dynamic skill routing.

## [2.0.0] - 2026-07-23

### 📌 Nâng cấp & Đồng bộ Kiến trúc
* **Hội quân các Engine**: Di chuyển toàn bộ mã nguồn của bộ **Bóc tách PDF (boc-tach-pdf)** từ repository Hermes sang `D:\Antigravity\xlvp` để quản lý tập trung và giải phóng cấu hình volume mount trong docker-compose.
* **Đồng bộ hóa Layout NĐ 30**: Chuẩn hóa cách thức xử lý loại văn bản "Công văn" (trích yếu nằm bên trái dưới Số/Ký hiệu) và các loại văn bản khác (trích yếu căn giữa) trên tất cả các công cụ soạn thảo và hiệu đính.
* **Tự động đánh số trang**: Bổ sung cơ chế tự động chèn số trang `PAGE` chân trang (Times New Roman, 13pt) cho cả script soạn thảo lẫn script hiệu đính.

### 🛠️ Vá lỗi quan trọng (Bug Fixes)
* **`extract_docx.js`**: Sửa lỗi nghiêm trọng chỉ đọc các thẻ `w:p` cấp ngoài làm mất sạch dữ liệu trong bảng (`w:tbl`) (như Quốc hiệu, Địa danh, Nơi nhận, Chức danh ký). Đã đệ quy sâu vào `w:tbl` để bóc tách 100% dữ liệu chính xác kèm cờ `in_table`.
* **`extract_images.py`**: Sửa lỗi đường dẫn `"input"` sai làm hỏng tính năng crop ảnh dự phòng (đổi thành `"01.input"`). Sửa lỗi scale ảnh do đọc sai biến `page_width_pt`. Vá lỗi khử trùng lặp ảnh nhúng (như logo/con dấu lặp lại giữa các trang) làm mất ảnh ở các trang sau.
* **`00_pandoc.py`**: Sửa lỗi xử lý `image_map.json` khiến ảnh minh họa không bao giờ được chèn vào văn bản Word đầu ra. Vá lỗi thụt lề thụt dòng gây NameError crash khi không có ảnh.
* **`01_layout.py`**: Sửa lỗi crash khi paragraph đầu tiên chứa page marker, tối ưu hóa cơ chế thiết lập section break an toàn cho trang dọc/ngang xen kẽ.
* **`02_structure.py`**: Vá lỗi số ký hiệu bị cắt mất chữ Đ, sửa đổi vị trí "V/v" của Công văn in trong cùng ô với số ký hiệu, và cập nhật regex nhận dạng viết tắt "V/v".
* **`04_typography.py`**: Tự động bỏ qua bảng header NĐ30 khi ép font toàn cục để giữ nguyên các định dạng tinh chỉnh ở Layer 2.
* **`analyze_format.py`**: Sửa lỗi logic gán sai vị trí reset biến `prev_span_bottom` khiến `line_spacing` luôn bị đưa về mặc định 1.5.
* **`core_merge_md.py`**: Tích hợp chuẩn hóa Unicode NFC tại điểm hợp nhất để tránh sai lệch khớp regex tiếng Việt; bổ sung cảnh báo trang thiếu file `.md`.
* **`check_deps.py`**: Cải tiến cơ chế kiểm tra dependency để chạy thử thực tế và lấy phiên bản binary của Pandoc thay vì chỉ import thư viện.
* **`optional_export_xlsx.py`**: Sửa lỗi hàm đổi tên cột Excel bị tràn/hỏng khi bảng dữ liệu có hơn 26 cột (hỗ trợ định dạng AA, AB...). Vá lỗi quét gom nhầm dữ liệu của các bảng phía sau và bổ sung cảnh báo khi bỏ qua các bảng phụ.
* **`generate_reference.py`**: Vá lỗi tính toán kích cỡ font Heading 1 bị phóng to hơn giá trị thực tế đo từ PDF gốc.
* **Segment Highlight**: Nâng cấp bộ hiệu đính `generate_nd30_editor.js` để chỉ tô đỏ (highlight) chính xác các từ/cụm từ bị sửa lỗi chính tả hoặc nâng cấp thay vì bôi đỏ cả đoạn văn dài.

---

## [1.0.0] - 2026-06-01
* Phát hành phiên bản đầu tiên của bộ công cụ soạn thảo tài liệu chuẩn NĐ 30 và hiệu đính văn bản hành chính cơ bản.
