# Bộ Công Cụ Xử Lý Văn Phòng Hành Chính (XLVP)

Bộ công cụ mã nguồn mở tối ưu hóa các nghiệp vụ văn phòng hành chính nhà nước theo tiêu chuẩn **Nghị định 30/2020/NĐ-CP** về công tác văn thư. 

Được thiết kế để chạy độc lập hoặc tích hợp trực tiếp làm Động cơ nghiệp vụ (Engine) cho các AI Agent (như Hermes Agent).

---

## 📂 Cơ Cấu Thư Mục Dự Án

```text
xlvp/
├── boc-tach-pdf/          # Bộ công cụ bóc tách PDF (scan/text) sang Markdown/DOCX sạch
├── nd30-document-drafter/ # Bộ công cụ tự động soạn thảo và dựng văn bản Word chuẩn NĐ 30
├── nd30-sualoi/           # Bộ công cụ soát lỗi chính tả, hiệu đính và tối ưu hóa văn phong
├── xlvp/                  # Bộ module Python hỗ trợ, client liên kết
├── standards/             # Các quy định tiêu chuẩn kỹ thuật (schema JSON, mẫu thể thức)
├── templates/             # File mẫu văn bản hành chính (Quyết định, Công văn, Tờ trình...)
└── tests/                 # Bộ test kiểm thử tự động
```

---

## 🛠️ Các Thành Phần Chính

### 1. Bóc Tách PDF (`boc-tach-pdf/`)
Giải quyết bài toán trích xuất văn bản từ tệp PDF (đặc biệt là PDF scan mờ, nghiêng).
* **Quy trình**: Chuyển PDF thành ảnh ➡️ Tối ưu chất lượng ảnh (khử nhiễu, căn thẳng dòng) ➡️ Vision LLM phân tích bố cục và bảng biểu ➡️ Ghép thành Markdown hoàn chỉnh ➡️ Xuất Word/Excel.
* **Cách sử dụng**:
  ```bash
  python boc-tach-pdf/scripts/check_deps.py # Kiểm tra môi trường
  ```

### 2. Soạn Thảo Văn Bản Chuẩn NĐ 30 (`nd30-document-drafter/`)
Dựng tự động các tệp tin Word (.docx) đúng 100% thể thức trình bày của Nghị định 30.
* **Tính năng**: 
  * Quốc hiệu, Tiêu ngữ và tên Cơ quan ban hành được xếp chuẩn qua bảng ẩn chia đôi Header.
  * Tự động đặt vị trí trích yếu (dưới Số/Ký hiệu cho Công văn, căn giữa dưới tên loại cho các loại văn bản khác).
  * Tự động đánh số trang trung tâm chân trang cho văn bản nhiều trang.
* **Cách sử dụng**:
  ```bash
  node nd30-document-drafter/scripts/generate_nd30_docx.js <input_json> <output_docx>
  ```

### 3. Soát Lỗi & Hiệu Đính (`nd30-sualoi/`)
Phát hiện lỗi chính tả, lỗi hành văn và đề xuất viết lại câu chữ chuyên nghiệp hơn.
* **Tính năng**:
  * Trích xuất đệ quy nội dung văn bản gốc (kể cả văn bản nằm trong bảng ẩn).
  * Hỗ trợ 2 chế độ: **Chuẩn hóa** (chỉ sửa chính tả) và **Tối ưu** (viết lại câu chữ hành chính).
  * Tự động tô đỏ (highlight) chính xác các từ/cụm từ được chỉnh sửa bằng cơ chế Word Segment thay vì bôi đỏ cả đoạn văn.
* **Cách sử dụng**:
  ```bash
  node nd30-sualoi/scripts/generate_nd30_editor.js <input_json> <output_docx>
  ```

---

## 🚀 Hướng Dẫn Cài Đặt Dependencies

### 🟢 Node.js Dependencies
Các bộ sinh Word dựa trên thư viện `docx`. Chạy lệnh sau trong các thư mục tương ứng:
```bash
npm install --prefix nd30-document-drafter
npm install --prefix nd30-sualoi
```

### 🐍 Python Dependencies
Sử dụng cho bộ bóc tách PDF và các script hỗ trợ:
```bash
pip install PyMuPDF Pillow python-docx pypandoc-binary
```

---

## 📜 Giấy Phép (License)
Dự án được phát hành dưới giấy phép mã nguồn mở. Mọi chi tiết vui lòng xem tại [NOTICE.txt](file:///D:/Antigravity/xlvp/NOTICE.txt).
