# Bộ Công Cụ Xử Lý Văn Phòng Hành Chính (XLVP)

Hệ sinh thái công cụ mã nguồn mở và Agent Skill chuyên dụng cho xử lý, tự động hóa, bóc tách và soạn thảo tài liệu văn phòng (Word, Excel, PowerPoint, PDF) theo tiêu chuẩn **Nghị định 30/2020/NĐ-CP** và **Chuẩn Doanh nghiệp Hiện đại**.

Dự án có thể chạy độc lập qua dòng lệnh (CLI/Script), đóng vai trò thư viện Python (`xlvp`), hoặc tích hợp làm Động cơ nghiệp vụ (Engine/Skill) cho các hệ thống AI Agent (Antigravity IDE, Hermes Agent...).

---

## 🌟 Điểm Nổi Bật & Kiến Trúc Dự Án

XLVP kết hợp giữa các engine CLI hiệu năng cao và các sub-skill AI chuyên sâu:

1. **OfficeCLI Engine**: Xử lý trực tiếp OOXML (DOCX, XLSX, PPTX) qua single binary, không cần cài đặt Microsoft Office, không phụ thuộc COM, hỗ trợ Resident Mode và real-time web preview (`watch`).
2. **Dual-Track Workflow (Đường ray đôi)**:
   - **Track 1 - Chuẩn Hành chính Quốc gia (NĐ 30/2020/NĐ-CP)**: Đen/trắng nghiêm ngặt, bảng ẩn 2 cột Header, font Times New Roman, canh lề và cỡ chữ chính xác theo quy định công tác văn thư nhà nước.
   - **Track 2 - Chuẩn Thẩm mỹ Hiện đại (Doanh nghiệp)**: Tự do áp dụng Brand Kit, theme colors (`accent1`–`accent6`), biểu đồ trực tiếp, slide trình diễn hiện đại (Morph, Bento Grid...).
3. **Pipeline Bóc tách PDF Scan Đa Tầng**: Render độ phân giải cao gốc, tiền xử lý hình ảnh (khử nghiêng, tương phản), Vision LLM OCR có checkpoint và chuyển sang Word/Excel giữ nguyên cấu trúc.
4. **Chuẩn hóa & Soát lỗi Văn bản**: Tự động rà soát chính tả, hiệu đính câu từ hành chính, tô màu theo cơ chế Word Segment (chỉ highlight đúng từ sai).
5. **Làm sạch Dữ liệu Bảng tính Excel**: Tự động phát hiện và xử lý 9 nhóm lỗi dữ liệu phổ biến, hỗ trợ chuẩn hóa danh xưng tiếng Việt.

---

## 📂 Cơ Cấu Thư Mục Dự Án

```text
xlvp/
├── SKILL.md                          # Skill chính cho AI Agent (OfficeCLI Edition & Dual-Track)
├── CHANGELOG.md                      # Lịch sử nâng cấp và cập nhật phiên bản
├── NOTICE.txt                        # Thông tin bản quyền và giấy phép
├── pyproject.toml                    # Cấu hình gói thư viện Python xlvp
│
├── xlvp/                             # Thư viện Python wrapper cho OfficeCLI
│   ├── __init__.py
│   ├── client.py                     # XLVPClient điều khiển OfficeCLI, chuyển đổi MD -> NĐ30 DOCX
│   └── utils.py                      # Hàm tiện ích tìm binary, nạp quy chuẩn NĐ30
│
├── resources/                        # Tài nguyên nhúng thực thi
│   └── bin/
│       ├── officecli.exe             # Binary OfficeCLI độc lập (Windows x64)
│       └── check-version.ps1         # Script kiểm tra phiên bản binary
│
├── references/                       # Tài liệu tham chiếu & Thư viện Sub-skills mở rộng
│   ├── officecli-command-guide.md    # Cẩm nang tra cứu toàn diện lệnh OfficeCLI
│   ├── schemas/                      # JSON schemas cho docx, pptx, xlsx
│   └── skills/                       # 10 Sub-skills chuyên sâu (Word, Pitch Deck, Dashboard...)
│
├── standards/                        # Bộ tiêu chuẩn kỹ thuật
│   ├── nd30.md                       # Chi tiết quy cách lề, font, cỡ chữ theo NĐ 30/2020/NĐ-CP
│   └── brand_kits/                   # Bộ màu, typography doanh nghiệp hiện đại
│
├── templates/                        # Mẫu văn bản hành chính (Quyết định, Công văn, Tờ trình...)
├── examples/                         # Ví dụ mẫu về tài liệu tạo từ OfficeCLI
├── tests/                            # Bộ kiểm thử tự động (Unit tests cho XLVPClient & OOXML)
│
├── boc-tach-pdf/                     # Bộ công cụ số hóa PDF Scan toàn diện sang DOCX/XLSX
│   ├── SKILL.md                      # Agent Prompt hướng dẫn quy trình số hóa 5 bước
│   └── scripts/                      # Bộ script Python (render ảnh, tiền xử lý, OCR, pandoc...)
│
├── nd30-document-drafter/            # Bộ công cụ tự động soạn thảo Word chuẩn NĐ 30 từ JSON
│   ├── SKILL.md                      # Quy trình đóng vai chuyên gia pháp chế soạn thảo
│   ├── package.json                  # Cấu hình Node.js (thư viện docx)
│   └── scripts/                      # Script tạo DOCX từ JSON
│
├── nd30-sualoi/                      # Bộ soát lỗi chính tả & hiệu đính (Bản Chuẩn hóa & Tối ưu)
│   ├── SKILL.md                      # Prompt kiểm tra lỗi và kỹ thuật Segment Highlight
│   ├── package.json                  # Cấu hình Node.js
│   └── scripts/                      # Script trích xuất docx và sinh bản hiệu đính
│
└── clean-data-xls/                   # Bộ chuẩn hóa và làm sạch bảng tính Excel
    ├── SKILL.md                      # Agent skill làm sạch dữ liệu
    ├── README.md                     # Tài liệu chi tiết của clean-data-xls
    ├── scripts/                      # Script Python làm sạch xlsx độc lập & chuẩn hóa tên tiếng Việt
    ├── resources/                    # Requirements & template báo cáo
    └── references/                   # Phân tích kỹ thuật
```

---

## 🛠️ Chi Tiết Các Phân Hệ & Cách Sử Dụng

### 1. Phân hệ Cốt lõi: OfficeCLI & Thư viện `xlvp`
Sử dụng binary độc lập không cần cài Office.

#### Cài đặt OfficeCLI:
- **Tự động/Online**:
  ```powershell
  irm https://d.officecli.ai/install.ps1 | iex
  ```
- **Ngoại tuyến (Offline)**: Sử dụng trực tiếp file có sẵn trong repo tại `resources/bin/officecli.exe` hoặc chạy script [resources/bin/check-version.ps1](file:///d:/Antigravity/xlvp/resources/bin/check-version.ps1).

#### Sử dụng qua dòng lệnh (CLI):
```powershell
# 1. Tạo file DOCX/XLSX/PPTX
officecli create bao-cao.docx

# 2. Thêm nội dung và bảng biểu
officecli add bao-cao.docx /body --type paragraph --prop text="Báo cáo tiến độ" --prop style=Heading1
officecli add bao-cao.docx /body --type table --prop rows=4 --prop cols=3

# 3. Kiểm tra chất lượng (QA) và xem trước trực tiếp (Live Preview)
officecli validate bao-cao.docx
officecli view bao-cao.docx issues
officecli watch bao-cao.docx            # Mở preview trên trình duyệt tại http://localhost:26315
officecli close bao-cao.docx
```

#### Sử dụng qua Python Client (`xlvp`):
```python
from xlvp import XLVPClient

client = XLVPClient()

# Chuyển đổi Markdown sang Word chuẩn Nghị định 30
client.convert_markdown_to_docx("van_ban.md", "van_ban.docx")

# Chạy lệnh OfficeCLI bất kỳ
output = client.execute(["view", "van_ban.docx", "stats"])
print(output)
```

---

### 2. Phân hệ Bóc Tách PDF Scan (`boc-tach-pdf/`)
Chuyên dụng cho các văn bản PDF scan chất lượng thấp, nhiều trang, chứa con dấu và bảng biểu phức tạp.

- **Quy trình 5 bước**:
  1. `core_pdf_to_images.py`: Render PDF sang ảnh HD ở DPI gốc (tối đa 600 DPI) vào thư mục `01.input/`.
  2. `preprocess_images.py`: Khử nhiễu, cân bằng tương phản và nắn thẳng dòng (deskew).
  3. `AI Vision OCR Song Song`: Nhận diện bố cục, bảng biểu, xuất Markdown checkpoint vào `02.process/`.
  4. `00_pandoc.py` & chuỗi hiệu chỉnh `01` - `04`: Ghép file, canh lề trang dọc/ngang, ép kiểu chữ và nhúng ảnh minh họa.
  5. `optional_export_xlsx.py`: Tách bảng biểu ra Excel (nếu cần).
- **Lệnh kiểm tra môi trường**:
  ```bash
  python boc-tach-pdf/scripts/check_deps.py
  ```

---

### 3. Phân hệ Soạn Thảo Văn Bản Chuẩn NĐ 30 (`nd30-document-drafter/`)
Biến các ý chính hoặc bản tóm tắt thành văn bản hành chính hoàn chỉnh chuẩn 100% thể thức NĐ 30/2020/NĐ-CP.

- **Đặc tính kỹ thuật**:
  - Tự động dựng Header 2 cột không đường viền (Cơ quan ban hành bên trái, Quốc hiệu & Tiêu ngữ bên phải).
  - Tự động căn vị trí Trích yếu: nằm bên trái dưới Số/Ký hiệu (đối với Công văn) hoặc căn giữa (đối với Quyết định, Tờ trình...).
  - Đánh số trang tự động ở chân trang giữa (Times New Roman 13pt).
- **Cách dùng**:
  ```bash
  # Cài đặt thư viện Node.js
  npm install --prefix nd30-document-drafter

  # Sinh file DOCX từ file JSON chuẩn hóa
  node nd30-document-drafter/scripts/generate_nd30_docx.js input_data.json output_document.docx
  ```

---

### 4. Phân hệ Soát Lỗi & Hiệu Đính (`nd30-sualoi/`)
Phát hiện sai sót chính tả, lỗi dùng từ và nâng cấp văn phong hành chính.

- **Xuất 2 phiên bản song song**:
  - **Bản Chuẩn hóa (Standard)**: Giữ nguyên văn ý, chỉ sửa lỗi chính tả, đánh máy và căn chỉnh lề phông chuẩn NĐ 30.
  - **Bản Tối ưu (Optimized)**: Nâng cấp diễn đạt, hành văn pháp lý chuẩn mực, sắp xếp các điều khoản logic hơn.
- **Cơ chế Segment Highlight**: Chỉ tô màu đỏ chính xác từ/cụm từ được sửa chữa, không bôi đỏ toàn bộ đoạn văn.
- **Cách dùng**:
  ```bash
  # Cài đặt thư viện Node.js
  npm install --prefix nd30-sualoi

  # 1. Trích xuất nội dung DOCX sang JSON (bao gồm cả bảng ẩn Header)
  node nd30-sualoi/scripts/extract_docx.js input.docx temp_extracted.json

  # 2. Sinh văn bản hiệu đính có highlight từ JSON
  node nd30-sualoi/scripts/generate_nd30_editor.js data_standard.json out_standard.docx
  node nd30-sualoi/scripts/generate_nd30_editor.js data_optimized.json out_optimized.docx
  ```

---

### 5. Phân hệ Chuẩn Hóa Dữ Liệu Excel (`clean-data-xls/`)
Giải quyết 9 nhóm lỗi dữ liệu phổ biến: khoảng trắng thừa, kiểu chữ lộn xộn, số lưu dạng text, ngày tháng sai định dạng, dòng trùng lặp, ô rỗng, kiểu hỗn hợp, lỗi encoding (mojibake), và lỗi công thức (`#REF!`, `#N/A`...).

- **An toàn dữ liệu**: Luôn lập bảng báo cáo đề xuất sửa đổi và ưu tiên thêm cột phụ (helper column) thay vì ghi đè thô bạo lên dữ liệu gốc.
- **Cách dùng**:
  ```bash
  # Làm sạch toàn bộ hoặc một vùng dữ liệu cụ thể trong sheet
  python clean-data-xls/scripts/clean_xlsx.py --input data.xlsx --sheet "Sheet1" --range "A1:F200"

  # Chuẩn hóa họ tên người Việt (viết hoa chữ cái đầu, khử khoảng trắng dư)
  python clean-data-xls/scripts/clean_vietnamese_names.py --input data.xlsx --column "Họ và tên"
  ```

---

## ⚡ Hướng Dẫn Cài Đặt Môi Trường Toàn Diện

### 1. Yêu cầu Hệ thống
- Hệ điều hành: Windows, Linux hoặc macOS (OfficeCLI có sẵn binary Windows x64 tại `resources/bin/`).
- Python: `>= 3.8`
- Node.js: `>= 16.x`

### 2. Cài đặt Python Dependencies
```bash
# Cài đặt các thư viện lõi cho xlvp, OCR và xử lý ảnh/bảng tính
pip install PyMuPDF Pillow python-docx pypandoc-binary openpyxl
```

### 3. Cài đặt Node.js Dependencies
```bash
npm install --prefix nd30-document-drafter
npm install --prefix nd30-sualoi
```

### 4. Kiểm tra Bộ Kiểm Thử (Tests)
Chạy bộ kiểm thử tự động của thư viện Python `xlvp`:
```bash
python -m unittest discover -s tests -v
```

---

## 📋 Tích Hợp Với AI Agent (Antigravity & Hermes)

- **Đăng ký Skill**: Thư mục dự án đã có sẵn [SKILL.md](file:///d:/Antigravity/xlvp/SKILL.md) ở thư mục gốc và các sub-skill trong từng thư mục con (`boc-tach-pdf/SKILL.md`, `clean-data-xls/SKILL.md`, `nd30-document-drafter/SKILL.md`, `nd30-sualoi/SKILL.md`).
- **Slash Commands hỗ trợ**:
  - `/cc donxls <đường_dẫn>`: Kích hoạt làm sạch và chuẩn hóa bảng tính Excel.
  - Các lệnh xử lý văn bản hành chính theo NĐ 30 hoặc thiết kế slide/báo cáo doanh nghiệp hiện đại.

---

## 📜 Giấy Phép & Đóng Góp

- Dự án phát hành theo các điều khoản tại [NOTICE.txt](file:///d:/Antigravity/xlvp/NOTICE.txt).
- Dựa trên nền tảng [OfficeCLI](https://github.com/iOfficeAI/OfficeCLI) (Apache License 2.0).
