# Kế hoạch nâng cấp XLVP (Học hỏi từ kiến trúc RainyAI 2.0.0.0)

Ngày lập: **10/12/2026**  
Đối tượng áp dụng: `D:\Antigravity\xlvp` (`xlvp` v2.2.0 → hướng tới `2.3.0`, `requires-python >= 3.8`, zero-dependency core)  
Nguồn tham khảo: [Báo cáo dịch ngược RainyAI 2.0.0.0](file:///D:/Antigravity/REA/REA-project/docs-reverse-rainyai/bao-cao-dich-nguoc.md)

> [!IMPORTANT]
> **Nguyên tắc đa nền tảng (Windows + Linux):**
> 1. **Cấm đường dẫn cứng**: Không dùng `D:\...`, `C:\...`, `%TEMP%` hay dấu `\` trong code mới; dùng `pathlib.Path` và `tempfile.gettempdir()` (tiếp nối dọn dẹp từ commit `54530b3`).
> 2. **Không mặc định có `officecli` trên Linux**: Mọi tính năng lõi (Mục 1–3) phải chạy được bằng Python stdlib hoặc fallback `python-docx` / `openpyxl` trên Linux.
> 3. **Khôi phục & chuẩn hóa `tests/`**: Thư mục `tests/` đã bị gỡ theo dõi từ commit `3931677`; cần khôi phục lại vào git để chứa test đa nền tảng (dùng `tmp_path`, không hardcode ổ đĩa, chạy được qua `scripts/install_linux.sh` + `scripts/qa_linux.py`).
> 4. **Quản lý dependency & phát hành**: Mọi thư viện mới của Mục 1–3 phải cài được qua `pip` trên Linux và bổ sung vào `scripts/install_linux.sh`. Hoàn thành Đợt 1 sẽ nâng version lên **`2.3.0`** trong `pyproject.toml` và cập nhật `CHANGELOG.md`.

---

## Bảng theo dõi tiến độ tổng quan

| Giai đoạn | Hạng mục chính | Hỗ trợ OS | Ưu tiên | Trạng thái |
|---|---|---|---|---|
| **Mục 1** | Cơ chế `Checkpoint / Undo` theo lượt & CLI `xlvp undo` | Windows + Linux | Cao (Nền tảng an toàn) | [x] Hoàn thành lõi & test (chờ Mục 2 để bump 2.3.0) |
| **Mục 2** | `Structure Map / Outline` & `Apply Patch` (Dual Backend) | Windows + Linux | Cao (Tối ưu LLM/NĐ 30) | [x] Hoàn thành & đã test |
| **Mục 3** | Sandbox chạy script bảng tính (`run_script`) | Windows + Linux | Trung bình (`clean-data-xls`) | [x] Hoàn thành & đã test |
| **Mục 4** | Chế độ **Live COM** tùy chọn (Fallback sạch trên Linux) | Windows-only (Linux fallback Direct) | Trung bình (`Selection`, Chart, Pivot) | [x] Hoàn thành & đã test Live COM thật |
| **Mục 5** | Đóng gói Desktop App (**Đã chốt Tauri**, chưa triển khai) | Windows + Linux | Thấp / Mở rộng dài hạn | [ ] Đã chốt Tauri (chờ làm rõ trước khi code) |

---

## Mục 1: Cơ chế `Checkpoint / Undo` theo lượt (Reversible Edits)

**Mục tiêu**: Mọi thao tác sửa `.docx` / `.xlsx` / `.pptx` (dù đi qua `officecli` trên Windows hay qua `python-docx` / `openpyxl` fallback trên Linux) đều tạo snapshot tự động để hoàn tác nguyên trạng.

### Thiết kế kỹ thuật
- Tạo `xlvp/checkpoint.py` thuần thư viện chuẩn Python (`pathlib`, `tempfile`, `shutil`, `hashlib`, `json`, `time`).
- **Thư mục lưu snapshot mặc định**: `Path(tempfile.gettempdir()) / "xlvp_checkpoints"` (tự động trỏ `/tmp/xlvp_checkpoints` trên Linux và thư mục Temp của user trên Windows). Không tự tạo `.xlvp_checkpoints/` trong thư mục tài liệu để tránh làm bẩn workspace người dùng (chỉ dùng thư mục tùy chỉnh khi caller truyền tham số `checkpoint_dir`).
- **Chuẩn hóa khóa đường dẫn (Linux case-sensitive & symlink)**: Mọi khóa trong `manifest.json` phải qua `str(Path(target_path).resolve())` để cùng một file không bị tách thành 2 stack undo khác nhau.
- **Gắn hook vào cả 2 đường thực thi**:
  1. `XLVPClient.execute_batch()` (đường `officecli`).
  2. Lớp wrapper/helper sửa file bằng `python-docx` / `openpyxl` (đường fallback dùng trên Linux trong `nd30-sualoi` và `clean-data-xls`).
- **CLI Entrypoint**: Bổ sung `[project.scripts]` trong `pyproject.toml` (`xlvp = "xlvp.cli:main"`) để cài qua `pip install -e .` (trên cả Windows và Linux) là gọi được trực tiếp `xlvp undo` / `xlvp history`.

### Danh sách công việc
- [x] **1.1. Thiết kế `xlvp/checkpoint.py`**
  - [x] Định nghĩa `manifest.json` lưu stack theo `resolved_path`: `checkpoint_id`, `sha256_before`, `sha256_after`, `timestamp`, `label`, `existed_before`.
  - [x] Cài đặt `begin_checkpoint()`, `commit_checkpoint()`, `undo(target_path, steps=1)` (kiểm tra `sha256_before` sau khi khôi phục; nếu `existed_before=False` thì xóa file mới tạo).
  - [x] Giới hạn mặc định 20 snapshot / file, tự động dọn snapshot cũ nhất.
- [x] **1.2. Gắn hook vào cả hai đường OfficeCLI và Python fallback**
  - [x] Tích hợp `begin_checkpoint()` vào `XLVPClient.execute_batch()` (mặc định `checkpoint=True`).
  - [x] Tạo context manager / helper dùng chung cho các script `nd30-sualoi` và `clean-data-xls` khi sửa trực tiếp bằng `python-docx` / `openpyxl` (đảm bảo Linux kích hoạt checkpoint đầy đủ).
- [x] **1.3. Thêm CLI `xlvp` trong `pyproject.toml`**
  - [x] Tạo `xlvp/cli.py` hỗ trợ `xlvp undo <file> [--steps N]` và `xlvp history <file>`.
  - [x] Khai báo `[project.scripts]` trong `pyproject.toml`; cập nhật `scripts/install_linux.sh` cài `pip install -e .` để lệnh `xlvp` hoạt động trên Linux.
- [x] **1.4. Kiểm thử & phát hành 2.3.0**
  - [x] Khôi phục `tests/` khỏi `.gitignore` và viết `tests/test_checkpoint.py` dùng `tmp_path` (chạy sạch trên cả Windows và Linux, test cả symlink trên Linux).
  - [x] Nâng version `pyproject.toml` lên `2.3.0` và ghi `CHANGELOG.md` (phát hành tag `v2.3.0`).

---

## Mục 2: `Structure Map / Outline` & `Apply Patch` (Dual Backend)

**Mục tiêu**: Giảm token khi Agent đọc/sửa văn bản NĐ 30 dài hoặc file Excel lớn, đồng thời chạy đồng nhất trên cả Windows (`officecli` / Python) và Linux (`python-docx` / `openpyxl`).

### Thiết kế kỹ thuật
- **Tầng Đọc (`xlvp/structure.py`)**: Dùng **Python stdlib (`zipfile` + `xml.etree.ElementTree`) làm backend chính bắt buộc** trên cả Windows và Linux; `officecli view` chỉ là tùy chọn tăng tốc trên Windows nếu có sẵn, tuyệt đối không phụ thuộc `officecli` để xuất structure map.
- **Chuẩn hóa `paragraphIndex` duy nhất**: Quy định thống nhất cho cả 2 engine (`officecli` và `python-docx`): `paragraphIndex` là chỉ số **0-based của các thẻ `<w:p>` cấp 1 nằm trực tiếp trong `<w:body>`** (không đếm đoạn nằm bên trong bảng, header, footer hay textbox). Các bảng đánh số riêng theo `tableIndex` (0-based cho `<w:tbl>` cấp 1 trong `<w:body>`). Nhờ đó patch trên Windows và Linux luôn trỏ đúng cùng một đoạn.
- **Tầng Ghi (`apply_patch`) Dual Backend**:
  - Windows (khi có `officecli`): ưu tiên `XLVPClient.execute_batch()`.
  - Linux (hoặc khi thiếu `officecli`): tự động fallback sang `python-docx` (Word) và `openpyxl` (Excel).

### Danh sách công việc
- [x] **2.1. Xây dựng `xlvp/structure.py` (thuần stdlib)**
  - [x] `get_document_outline(docx_path)`: trích xuất cấu trúc Heading, Chương/Mục/Điều/Khoản, số La Mã, Quốc hiệu/Tiêu ngữ NĐ 30 kèm `paragraphIndex`.
  - [x] `get_structure_map(docx_path)`: trả về JSON gọn gồm các block cấp 1 (`paragraph`, `table`, `section_break`) kèm index và tóm tắt thuộc tính.
  - [x] `read_paragraphs(docx_path, start, count)` và `read_tables(docx_path, table_index, max_rows)`.
  - [x] `get_workbook_overview(xlsx_path)` & `read_range(xlsx_path, sheet, range_addr)` (dùng `zipfile` + `ElementTree` hoặc `openpyxl` trên Linux).
- [x] **2.2. Xây dựng `apply_patch` với Dual Backend**
  - [x] `word_apply_patch(docx_path, patches)`: sửa theo `paragraphIndex` giữ nguyên run style, font Times New Roman và lề section (Windows ưu tiên `officecli`, Linux dùng `python-docx`).
  - [x] `excel_apply_patch(xlsx_path, sheet, patches)`: cập nhật danh sách ô/công thức (Windows ưu tiên `officecli`, Linux dùng `openpyxl`).
  - [x] Bắt buộc gắn `Checkpoint` (Mục 1) trước khi ghi.
- [x] **2.3. Cập nhật `SKILL.md` và `nd30-sualoi`**
  - [x] Ghi rõ trong `SKILL.md` (theo cấu trúc Mục 0) đường đi của Windows (`officecli`) vs Linux (`python-docx` / `openpyxl`) và quy tắc luôn gọi `get_structure_map` trước khi sửa tài liệu dài.
- [x] **2.4. Kiểm thử**
  - [x] Viết `tests/test_structure_patch.py` dùng `tmp_path` kiểm tra: `paragraphIndex` khớp giữa stdlib parser và `python-docx`, patch đoạn giữa văn bản có bảng và nhiều section mà không hỏng bố cục, chạy qua `scripts/qa_linux.py`.

---

## Mục 3: Sandbox chạy script biến đổi bảng tính (`run_script`)

**Mục tiêu**: Cho phép Agent chạy script biến đổi dữ liệu bảng tính phức tạp trong 1 lượt, có cơ chế cô lập subprocess và giới hạn tài nguyên phù hợp từng hệ điều hành.

### Thiết kế kỹ thuật
- **Bridge Backend theo OS**:
  - **Windows**: ưu tiên `officecli` (fallback `openpyxl`).
  - **Linux**: **bắt buộc `openpyxl`** (thêm `openpyxl` vào `scripts/install_linux.sh` và kiểm tra trong `check_deps`).
- **Cô lập tiến trình & diệt process tree theo OS**:
  - **Linux**: chạy `subprocess.Popen(..., start_new_session=True)`; khi quá timeout gọi `os.killpg(os.getpgid(proc.pid), signal.SIGKILL)` để diệt sạch tiến trình con. Bổ sung thêm `resource.setrlimit` (`RLIMIT_AS`, `RLIMIT_CPU`) ở `preexec_fn` (ghi rõ đây là lớp bảo vệ **chỉ có trên Linux**).
  - **Windows**: chạy subprocess bình thường; khi quá timeout gọi `taskkill /F /T /PID <pid>` để diệt cả cây tiến trình.
- **Phạm vi an toàn của AST check**: AST whitelist chỉ đóng vai trò **lớp lọc sơ bộ** (ngăn lỗi vô ý/import trực tiếp `os`, `subprocess`, `socket`, `open`), **không phải sandbox bảo mật tuyệt đối** (Python vẫn có thể lách qua `getattr`, `__class__`, `__subclasses__`). Bảo vệ thực tế dựa vào subprocess timeout, `read_only=True` (dry-run trong bộ nhớ), `Checkpoint` (Mục 1) và `setrlimit` trên Linux.

### Danh sách công việc
- [x] **3.1. Xây dựng Workbook Bridge API (`xlvp/script_runner.py`)**
  - [x] Cung cấp các hàm: `list_sheets()`, `get_used_range()`, `read_range()`, `write_range()`, `create_sheet()`, `from_serial_date()`, `to_serial_date()`.
  - [x] Hỗ trợ `read_only=True` (mọi lệnh ghi chỉ lưu vào buffer để preview thay đổi) và trả về `{elapsedMs, readOnly, errorType, message, line, reads, writes, logs}`.
- [x] **3.2. Thực thi subprocess đa nền tảng**
  - [x] Cài đặt nhánh timeout + kill process tree riêng cho Linux (`start_new_session` + `killpg` + `resource.setrlimit`) và Windows (`taskkill /F /T`).
  - [x] Cài đặt AST pre-check lọc `Import` / `ImportFrom` và builtin nguy hiểm (`eval`, `exec`, `open`, `__import__`).
- [x] **3.3. Tích hợp `clean-data-xls` & Linux setup**
  - [x] Đảm bảo `openpyxl` có mặt trong `scripts/install_linux.sh`.
  - [x] Tích hợp `run_script` vào `clean-data-xls` cho các bài toán làm sạch/tổng hợp ngoài 9 rule có sẵn.
- [x] **3.4. Kiểm thử**
  - [x] Viết `tests/test_script_runner.py` (dùng `tmp_path`): test script hợp lệ, test chế độ `read_only=True`, test vòng lặp vô tận bị diệt đúng timeout (xác nhận không còn tiến trình con sót lại), và test AST từ chối `import os`.

---

## Mục 4: Chế độ **Live COM** tùy chọn trên Windows (Fallback sạch trên Linux)

**Mục tiêu**: Hỗ trợ đọc `Selection`, tạo Chart/PivotTable và xuất PDF qua Office trên Windows khi người dùng đang mở sẵn Excel/Word, nhưng **tuyệt đối không làm vỡ import hoặc skill khi chạy trên Linux**.

### Thiết kế kỹ thuật
- Khai báo optional extra trong `pyproject.toml`:
  ```toml
  [project.optional-dependencies]
  windows-com = ["pywin32>=306; sys_platform == 'win32'"]
  ```
- **Quy tắc import an toàn trên Linux**: Trong `xlvp/live_com.py`, **cấm** `import win32com` hoặc `import pythoncom` ở đầu file (top-level). Chỉ thực hiện lazy import bên trong hàm sau khi đã kiểm tra `sys.platform == "win32"`.
- **Hàm `detect_live_office()`**: Trên Linux (hoặc khi Windows chưa cài `pywin32`), trả về dict trạng thái rõ ràng `{"supported": False, "reason": "Live COM chỉ hỗ trợ trên Windows, tự động dùng chế độ Direct OOXML"}`, **không ném exception**.

### Danh sách công việc
- [x] **4.1. Khung `xlvp/live_com.py` an toàn đa nền tảng**
  - [x] Viết `detect_live_office()` với guard `sys.platform == "win32"` và lazy import `win32com.client` / `pythoncom`.
  - [x] Khởi tạo luồng STA riêng (`pythoncom.CoInitialize()`) khi gọi COM trên Windows.
- [x] **4.2. Cài đặt `LiveExcelComAdapter` & `LiveWordComAdapter`**
  - [x] Excel: `get_selection()`, `read_range()`, `write_range()`, `create_chart()`, `create_pivot_table()`, `export_pdf()`.
  - [x] Word: `get_selection()`, `insert_content()`, `replace_selection()`, `export_pdf()`.
- [x] **4.3. Kiểm thử tách biệt theo môi trường**
  - [x] Test chạy được trên Linux (`tests/test_live_com_fallback.py`): kiểm tra `import xlvp.live_com` không lỗi, `detect_live_office()` trả `supported=False`, và luồng xử lý tự rơi về Direct OOXML sạch sẽ.
  - [x] Test Live COM thật trên Windows: chỉ chạy trong phiên desktop Windows có cài Microsoft Office (không chạy qua SSH headless).

---

## Mục 5: Lộ trình mở rộng thành Desktop App (Chốt kiến trúc trước khi code)

**Mục tiêu**: Chuẩn bị phương án đóng gói GUI cho người dùng văn phòng không rành CLI.

### Quyết định kiến trúc bắt buộc trước khi triển khai
- [x] **5.0. Chốt nền tảng GUI**:
  - **Đã chốt: Phương án A — Tauri (đa nền tảng Windows + Linux)**: Dùng WebView2 trên Windows và WebKitGTK trên Linux; Tauri có sẵn custom protocol (`tauri://`), không cần tự dựng virtual host như RainyAI. Gọi xuống lõi Python `xlvp` qua sidecar/IPC.
  - *(Loại bỏ Phương án B — .NET 8 WPF vì chỉ chạy Windows).*

### Danh sách công việc (theo hướng đa nền tảng)
- [ ] **5.1. Bảo vệ API Key đa nền tảng (`xlvp/vault.py`)**
  - [ ] Backend Windows: Windows DPAPI (`CryptProtectData` / `CryptUnprotectData`).
  - [ ] Backend Linux: Keyring hệ thống (`secretstorage` / `libsecret`) hoặc file mã hóa gắn khóa máy khi chạy môi trường không có keyring daemon.
- [ ] **5.2. Tiện ích trải nghiệm Windows-only (Tách khỏi lõi)**
  - [ ] `DockToOffice` (theo dõi cửa sổ Excel/Word đang focus qua Win32 API để tự neo cửa sổ trợ lý bên cạnh): đóng gói thành plugin/module riêng cho Windows, không đưa vào lõi đa nền tảng.
  - [ ] Phím nóng toàn cục mở nhanh trợ lý NĐ 30 / làm sạch Excel.
