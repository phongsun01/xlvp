# Bộ Công Cụ Xử Lý Văn Phòng Hành Chính (XLVP)

Hệ sinh thái công cụ mã nguồn mở và Agent Skill chuyên dụng cho xử lý, tự động hóa, bóc tách và soạn thảo tài liệu văn phòng (**Word, Excel, PowerPoint, PDF**) theo tiêu chuẩn **Nghị định 30/2020/NĐ-CP** và **Chuẩn Thẩm mỹ Hiện đại (Doanh nghiệp)**.

Dự án có thể chạy độc lập qua dòng lệnh (CLI/Script), dùng như thư viện Python (`xlvp`), hoặc tích hợp làm bộ kỹ năng (Skill) cho AI Agent (Antigravity IDE, Hermes Agent...).

---

## 🌟 Điểm Nổi Bật & Kiến Trúc Dự Án

1. **OfficeCLI Engine & Python Wrapper (`xlvp`)**: Thao tác trực tiếp OOXML (`DOCX`, `XLSX`, `PPTX`) qua single binary không cần cài Microsoft Office, hỗ trợ Resident Mode và live preview (`officecli watch`).
2. **Dual-Track Thông Minh**:
   - **Track 1 — Chuẩn Hành chính Quốc gia (NĐ 30/2020/NĐ-CP)**: Tự động áp dụng mặc định cho công văn, quyết định, tờ trình, thông báo, biên bản... (đen trắng nghiêm ngặt, Times New Roman, bảng header 2 cột không viền, giữ nguyên lề riêng từng section).
   - **Track 2 — Chuẩn Thẩm mỹ Hiện đại (Doanh nghiệp)**: Áp dụng Brand Kit, theme colors (`accent1`–`accent6`), biểu đồ sống, slide trình diễn hiện đại khi tạo báo cáo/proposal/deck mới.
3. **Bóc Tách PDF Phân Tầng 3 Chế Độ (`boc-tach-pdf` v4)**:
   - `fast`: Bóc trực tiếp text layer bằng PyMuPDF (có fallback `pdftotext`), cache theo hash từng trang, xử lý song song → xuất Markdown/DOCX/XLSX siêu nhanh.
   - `smart` *(mặc định)*: Tự đánh giá chất lượng text layer từng trang; chỉ render ảnh & OCR đúng những trang scan/lỗi.
   - `faithful`: Render ảnh HD, tiền xử lý (autocontrast/deskew), Vision OCR song song có checkpoint → dựng DOCX giữ bố cục gốc.
4. **Soạn Thảo & Soát Lỗi Chuẩn NĐ 30 (`nd30-document-drafter/`, `nd30-sualoi/`)**:
   - Tự động dựng văn bản hành chính từ JSON hoặc hiệu đính 2 bản (Chuẩn hóa & Tối ưu) với cơ chế tô đỏ đúng cụm từ sửa (**Segment Highlight**), chuẩn hóa Unicode **NFC**.
   - **Quy tắc bảo toàn cấu trúc**: Văn bản có bảng dữ liệu, phụ lục hoặc nhiều section được sửa trực tiếp trên bản copy bằng `python-docx` / `officecli` để không mất bảng biểu hay lề riêng từng section.
5. **Làm Sạch Dữ Liệu Bảng Tính (`clean-data-xls/`)**: Phát hiện và xử lý 9 nhóm lỗi dữ liệu Excel phổ biến, chuẩn hóa họ tên tiếng Việt, ưu tiên thêm cột phụ an toàn.

---

## 📂 Cơ Cấu Thư Mục Dự Án

```text
xlvp/
├── SKILL.md                          # Skill chính (/xlvp) điều phối OfficeCLI, Python/LibreOffice & các sub-skill
├── skill.yaml                        # Metadata đăng ký skill cho Linux / Muse
├── README.md                         # Tài liệu tổng quan dự án
├── CHANGELOG.md                      # Lịch sử nâng cấp
├── NOTICE.txt                        # Thông tin bản quyền và giấy phép
├── pyproject.toml                    # Cấu hình gói Python xlvp
│
├── xlvp/                             # Thư viện Python wrapper cho OfficeCLI & công cụ đa nền tảng
│   ├── __init__.py
│   ├── checkpoint.py                 # Quản lý snapshot & hoàn tác đa nền tảng (SHA-256)
│   ├── cli.py                        # CLI `xlvp` (undo, history, outline, map, read, run-script, live-status)
│   ├── client.py                     # XLVPClient điều khiển OfficeCLI, chuyển MD -> NĐ30 DOCX
│   ├── live_com.py                   # Live COM tùy chọn trên Windows (fallback sạch trên Linux)
│   ├── patch.py                      # word_apply_patch & excel_apply_patch (Dual Backend + Checkpoint)
│   ├── script_runner.py              # Sandbox subprocess chạy script biến đổi XLSX
│   ├── structure.py                  # Đọc cấu trúc gọn DOCX/XLSX thuần stdlib (tiết kiệm token)
│   └── utils.py                      # Tự động tìm binary OfficeCLI trên Windows / Linux / macOS
│
├── scripts/                          # Công cụ kiểm định & cài đặt đa nền tảng
│   ├── vietnamese_office_linter.py   # Linter kiểm định DOCX chuẩn NĐ 30 / Corporate
│   ├── qa_linux.py                   # QA đa nền tảng (linter + NFC/em-dash + LibreOffice PDF/PNG)
│   └── install_linux.sh              # Script cài dependencies trên Linux (Debian/Ubuntu/Muse)
│
├── resources/bin/                    # Binary OfficeCLI (Windows x64) & script kiểm tra/cập nhật
├── references/                       # Tài liệu lệnh OfficeCLI, JSON schemas & 10 sub-skills chuyên sâu
├── standards/                        # Quy chuẩn NĐ 30 (nd30.md), micro_typography_vn.md & Brand Kits
├── templates/                        # Mẫu văn bản hành chính
├── examples/                         # Ví dụ tài liệu mẫu
├── tests/                            # Unit tests cho XLVPClient & OOXML
│
├── boc-tach-pdf/                     # Bóc tách PDF phân tầng (fast / smart / faithful)
│   ├── SKILL.md
│   └── scripts/
│       ├── extract.py                # CLI thống nhất chọn mode, pages, format (md/docx/xlsx)
│       ├── fast_extract.py           # PyMuPDF + pdftotext fallback, cache hash trang, đa tiến trình
│       ├── assess_quality.py         # Đánh giá chất lượng text layer từng trang
│       ├── cleanup_markdown.py       # Làm sạch MD: NFC, unwrap dòng, xóa header/footer & số trang
│       ├── core_pdf_to_images.py     # Render ảnh HD (hỗ trợ --pages)
│       ├── preprocess_images.py      # Tiền xử lý ảnh 2 tầng (Pillow / OpenCV)
│       ├── core_merge_md.py          # Hợp nhất checkpoint MD
│       ├── analyze_format.py         # Nhận diện NĐ 30 / văn bản dài & trang ngang
│       ├── generate_reference.py     # Tạo reference.docx
│       ├── export_docx.py            # Pipeline 5 layer xuất DOCX chuẩn layout
│       ├── optional_export_xlsx.py   # Xuất bảng sang Excel
│       └── check_deps.py             # Kiểm tra dependencies
│
├── nd30-document-drafter/            # Soạn thảo DOCX chuẩn NĐ 30 từ JSON
├── nd30-sualoi/                      # Soát lỗi & hiệu đính 2 bản (Standard / Optimized)
└── clean-data-xls/                   # Làm sạch dữ liệu Excel & danh xưng tiếng Việt
```

---

## 🛠️ Hướng Dẫn Sử Dụng Nhanh

### 1. OfficeCLI & Thư viện Python `xlvp`

```powershell
# Kiểm tra / sử dụng binary tích hợp sẵn tại resources/bin/officecli.exe
officecli create bao-cao.docx
officecli add bao-cao.docx /body --type paragraph --prop text="Báo cáo tiến độ" --prop style=Heading1
officecli validate bao-cao.docx
officecli view bao-cao.docx issues
officecli watch bao-cao.docx
officecli close bao-cao.docx
```

```python
from xlvp import XLVPClient

client = XLVPClient()
client.convert_markdown_to_docx("van_ban.md", "van_ban.docx")
print(client.execute(["view", "van_ban.docx", "stats"]))

# Hoàn tác thay đổi gần nhất (Checkpoint / Undo đa nền tảng)
client.undo("van_ban.docx", steps=1)
```

```bash
# Cài đặt gói xlvp ở chế độ editable để dùng lệnh CLI `xlvp`
pip install -e .

# Xem cấu trúc gọn, mục lục NĐ 30, đọc đoạn/range & chạy script Excel
xlvp map van_ban.docx
xlvp outline van_ban.docx
xlvp read van_ban.docx --start 0 --count 20
xlvp run-script data.xlsx --code 'write_range("Sheet1", "C1:C1", [["OK"]])' --read-only
xlvp live-status --json

# Xem lịch sử checkpoint và hoàn tác trực tiếp từ dòng lệnh
xlvp history van_ban.docx
xlvp undo van_ban.docx --steps 1
```

### 2. Bóc Tách PDF Phân Tầng (`boc-tach-pdf/`)

```bash
# Kiểm tra môi trường
python boc-tach-pdf/scripts/check_deps.py

# Nhanh nhất cho PDF có text layer (không render ảnh)
python boc-tach-pdf/scripts/extract.py input.pdf -o output.md --mode fast

# Tự động đánh giá chất lượng từng trang, chỉ OCR trang lỗi (mặc định)
python boc-tach-pdf/scripts/extract.py input.pdf -o output.md --mode smart

# Độ trung thực bố cục cao nhất cho PDF scan (hoặc chỉ định trang)
python boc-tach-pdf/scripts/extract.py input.pdf -o output.docx --mode faithful --pages 3,7,12

# Tùy chọn giữ số trang đơn độc
python boc-tach-pdf/scripts/extract.py input.pdf -o output.md --mode fast --keep-page-numbers
```

> **Fallback khi thiếu thư viện:** Nếu máy chưa cài `PyMuPDF`, `fast_extract.py` tự chuyển sang CLI `pdftotext` (Poppler) cho PDF chữ. Nếu thiếu `pypandoc-binary`, `00_pandoc.py` tự fallback sang `python-docx`.

### 3. Soạn Thảo & Soát Lỗi NĐ 30 (`nd30-document-drafter/`, `nd30-sualoi/`)

```bash
# Cài dependencies Node.js
npm install --prefix nd30-document-drafter
npm install --prefix nd30-sualoi

# Soạn mới văn bản NĐ 30 từ JSON
node nd30-document-drafter/scripts/generate_nd30_docx.js input_data.json output.docx

# Soát lỗi văn bản thuần (chỉ text + header/chữ ký NĐ 30)
node nd30-sualoi/scripts/extract_docx.js input.docx temp_extracted.json
node nd30-sualoi/scripts/generate_nd30_editor.js data_standard.json out_standard.docx
```

> **Lưu ý quan trọng:** Với văn bản có **bảng dữ liệu, phụ lục hoặc nhiều section**, không dùng `generate_nd30_editor.js`; hãy sửa trực tiếp trên bản copy `.docx` bằng `python-docx` / `officecli` để bảo toàn toàn bộ bảng biểu và lề riêng từng section.

### 4. Làm Sạch Bảng Tính Excel (`clean-data-xls/`)

```bash
python clean-data-xls/scripts/clean_xlsx.py --input data.xlsx --sheet "Sheet1" --range "A1:F200"
python clean-data-xls/scripts/clean_vietnamese_names.py --input data.xlsx --column "Họ và tên"
```

---

## ✅ Quy Tắc Chất Lượng & Kiểm Thử

- **Chuẩn NĐ 30 trước khi giao Word:** Kiểm tra khổ A4, lề chuẩn (giữ nguyên lề riêng từng section/trang ngang), phông Times New Roman, quốc hiệu/tiêu ngữ, nơi nhận, khối chữ ký.
- **Toàn vẹn dữ liệu:** Chuẩn hóa Unicode **NFC**, rà soát lại phép tính trong bảng, và **không** copy chữ ký tay/con dấu/chữ ký số từ PDF đã ký sang file Word.

### Cài đặt & Chạy Tests

**Trên Windows:**
```bash
pip install PyMuPDF Pillow python-docx pypandoc-binary openpyxl python-pptx
pip install -e ".[windows-com]"   # Tùy chọn thêm pywin32 cho Live COM với MS Office
python -m unittest discover -s tests -v
```

**Trên Linux (Ubuntu / Debian / Muse):**
```bash
# Cài nhanh dependencies Python và kiểm tra LibreOffice / Poppler / Node.js
bash scripts/install_linux.sh

# Chạy QA không cần OfficeCLI (linter NĐ 30 + NFC/em-dash + render LibreOffice PDF/PNG)
python3 scripts/qa_linux.py output.docx --mode nd30 --render
```

---

## 📜 Giấy Phép

- Phát hành theo các điều khoản tại [NOTICE.txt](NOTICE.txt).
- Dựa trên nền tảng [OfficeCLI](https://github.com/iOfficeAI/OfficeCLI) (Apache License 2.0).
