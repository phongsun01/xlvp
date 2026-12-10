# Chuyển đổi Tài liệu (Convert)

Pipeline chuyển đổi giữa các định dạng.

---

## MD → DOCX (Pandoc + Format)

```powershell
# Bước 1: Pandoc convert
pandoc input.md -o output.docx --markdown-headings=atx -f markdown+raw_attribute --wrap=none

# Bước 2: Post-process (font, margin, heading colors, bullet, code block)
python scripts/extractor/format/format_docx.py output.docx
```

### Nhiều file MD (xuất bản sách)

```powershell
$files = Get-ChildItem "chapters\*.md" | Sort-Object Name
$merged = ($files | ForEach-Object { Get-Content $_ -Raw -Encoding UTF8 }) -join "`n`n"
$merged | Out-File "_merged.md" -Encoding UTF8
pandoc _merged.md -o output.docx
python scripts/extractor/format/format_docx.py output.docx
```

**Lưu ý Track 2:** nếu tài liệu cần mang Brand Kit, ưu tiên đưa content vào Generator Node.js (`template_docx.js`) thay vì Pandoc — Pandoc chỉ phù hợp tài liệu đen trắng hoặc format đơn giản.

---

## PDF → DOCX

| Loại | Cách làm |
|---|---|
| PDF digital | `python scripts/extractor/convert/convert_pdf_to_docx.py input.pdf output.docx` |
| PDF scan | AI Vision phân tích → tái tạo bằng Generator. Xem `pdf.md` |

---

## DOCX → PDF

```powershell
python scripts/extractor/office/soffice.py --headless --convert-to pdf input.docx
```

---

## HTML → PDF (Offline/Headless)

Áp dụng tiêu chuẩn công nghiệp nhúng font dạng Base64 để tránh lỗi trình duyệt ảo (Chromium Headless) bỏ qua file font Web (như Google Fonts) trên môi trường Windows.

```powershell
# Bước 1: Quét HTML, tải toàn bộ Web Fonts và mã hóa Base64 thành file CSS
node scripts/extractor/convert/html_to_pdf/base64_font_embedder.js input.html

# Bước 2: Dùng Puppeteer nhúng CSS vừa tạo vào HTML và chụp xuất ra PDF
node scripts/extractor/convert/html_to_pdf/pdf_generator.js input.html output.pdf
```

---

## Dependencies

```
pip install python-docx pdf2docx
winget install pandoc
```
