# Sổ Tay Kỹ Thuật DOCX: Quy Chuẩn Dòng Chảy Tuyến Tính & Thể Thức Bản Địa

Tài liệu này xác lập quy chuẩn kỹ thuật toàn diện cho động cơ sinh văn bản Word (DOCX) chuẩn công nghiệp và thể thức hành chính Việt Nam, vận hành dưới sự điều phối của Master Coordinator (`SKILL.md`).

---

## 1. NGUYÊN LÝ CỐT TỬ: DATA-FIRST & BẢN THỂ HỌC BA CHIỀU (DOCX ONTOLOGY)

- **Thứ tự ưu tiên bất biến:** `DATA ➔ STYLE ➔ LOGIC` (Data-First).
- **Bảo toàn 100% câu chữ:** Khi văn bản dài, số trang tự nhiên tăng lên. Tuyệt đối không cắt câu bẻ chữ hoặc co font tùy tiện để ép trang.
- **Phân định bản thể học 3 chiều độc lập:**
  - **Lớp Data (Nội dung & Ngữ nghĩa thuần túy):** Toàn văn câu từ, cấu trúc các đoạn văn (paragraphs), các đề mục nội dung (heading texts), trích dẫn văn bản pháp luật nguyên văn (kèm số hiệu, ngày ban hành), bảng số liệu thô (raw data values), danh sách mục (bullets/numbering), chú thích cuối trang (footnotes). Bắt buộc chuẩn hóa khoảng trắng không ngắt (`\u00a0`) cho cụm số + đơn vị tính ("100.000.000 VNĐ", "15 %"), làm sạch ký tự điều khiển rác (`\r`, `\f`).
  - **Lớp Style (Hình thức thể hiện & Thể thức in ấn):** Lề trang in A4 chuẩn Nghị định 30/2020/NĐ-CP (Top/Bottom 20-25mm, Left 30-35mm để đóng gáy hồ sơ, Right 15-20mm), Typography quy chuẩn (Times New Roman cho Tier A, Inter cho Tier B; cỡ chữ 13-14pt, line spacing 1.25x-1.3x, paragraph space after 3-6pt, thụt đầu dòng 1.27cm), Bảng P95 khít lề in 8.900 dxa (độ lệch <= 20 dxa), cấy `cantSplit` 100% hàng, cấy `tblHeader` hàng đầu, kiểu viền đường kẻ Quốc hiệu / Tiêu ngữ (kẻ ngang 1/3 đến 1/2 độ dài dòng chữ).
  - **Lớp Logic (Cấu trúc phân cấp, Đánh số & Liên kết vận hành):** Cây thứ bậc văn bản (Heading hierarchy: H1 ➔ H2 ➔ H3 không nhảy cóc), đánh số tự động phân cấp (I ➔ 1 ➔ a ➔ -) chuẩn thể thức Việt Nam, trường mã động (Field codes: số trang `PAGE`/`NUMPAGES`, ngày tháng `DATE`), mục lục động liên kết sống (`TOC`), tham chiếu chéo (Cross-references: "xem Bảng 2.1"), phân vùng Section (Portrait cho văn bản thường, Landscape cho bảng rộng >= 8 cột), công thức toán học Microsoft OMML native.

---

## 2. QUY TRÌNH CONTINUOUS STAGED AUDIT (KIỂM ĐỊNH LUỸ TIẾN TỪNG TẦNG)

Trong quá trình tạo sinh văn bản DOCX, Agent kích hoạt kiểm định ngay sau mỗi tầng trước khi bước tiếp:

```
[Stage 1: Nạp Data]  ──► Audit Data ngay (Text hygiene, \u00a0 non-breaking, trích dẫn) ──► Pass mới sang Stage 2
          │
[Stage 2: Phủ Style] ──► Audit Style ngay (Lề in NĐ 30, Bảng P95 8.900 dxa, cantSplit)  ──► Pass mới sang Stage 3
          │
[Stage 3: Gài Logic] ──► Audit Logic ngay (Heading hierarchy, dynamic TOC, section break) ──► Pass sang Master Gate
```

1. **Staged Audit 1 (Data Audit):**
   - Chạy [audit_docx_nonbreak.py](../scripts/auditor/docx/audit_docx_nonbreak.py): Không còn bất kỳ cụm số và đơn vị nào bị rách dòng (`\u00a0`).
   - Chạy [audit_docx_xml_schema.py](../scripts/auditor/docx/audit_docx_xml_schema.py): Không chứa ký tự rác `\r`, `\f`.
2. **Staged Audit 2 (Style Audit):**
   - Chạy [audit_docx_table_bounds.py](../scripts/auditor/docx/audit_docx_table_bounds.py): Bảng vừa khít lề in 8.900 dxa (độ lệch <= 20 dxa).
   - Kiểm tra 100% hàng bảng có thuộc tính `<w:cantSplit/>`, hàng tiêu đề có `<w:tblHeader/>`.
   - Chạy [audit_docx_effective_style.py](../scripts/auditor/docx/audit_docx_effective_style.py): Căn lề trang in chuẩn NĐ 30 (Lề trái 30-35mm).
3. **Staged Audit 3 (Logic Audit):**
   - Chạy [docx_fields_parser.py](../scripts/parsers/docx/docx_fields_parser.py): Trường số trang `PAGE`/`NUMPAGES` và mục lục TOC hoạt động chính xác.
   - Kiểm tra Heading hierarchy không bị nhảy cóc (ví dụ Heading 1 nhảy thẳng xuống Heading 3).
   - Chạy [audit_omml_equation.py](../scripts/auditor/docx/audit_omml_equation.py): Công thức OMML hiển thị đúng cấu trúc toán học.

---

## 3. ĐỘNG CƠ BẢNG BIỂU P95 SOFT-CLAMPING & CHỐNG XÉ TRANG

- **Phân bổ bề rộng cột P95 Soft-Clamping:**
  $$L_{\text{effective}} = L_{P95} + C \cdot \tanh\left(\frac{L_i - L_{P95}}{C}\right)$$
  Bảo đảm cột chứa văn bản dài không chèn ép các cột số liệu ngắn, bảng luôn vừa khít 100% lề in 8.900 dxa.
- **Chống xé dòng khi sang trang:** Bắt buộc cấy `<w:cantSplit/>` vào mọi thẻ hàng `<w:trPr>`.
- **Lặp lại tiêu đề bảng:** Bắt buộc cấy `<w:tblHeader/>` vào dòng tiêu đề bảng để tự động lặp lại khi sang trang mới.
- **Xoay ngang khổ giấy tự động:** Nếu bảng có từ 8 cột trở lên hoặc độ rộng vượt quá 16.5 cm, tự động ngắt Section và xoay khổ giấy Landscape A4.

---

## 4. HỒ SƠ MẪU FEW-SHOT BASELINES (`examples/`)

Khi nhận yêu cầu, Subskill DOCX đối soát và kế thừa bộ khung cấu trúc từ các mẫu:
- **Tier A (Hành chính Nhà nước):**
  - [docx-cong-van-mau.docx](../examples/docx-cong-van-mau.docx): Mẫu công văn chuẩn NĐ 30.
  - [docx-quyet-dinh-mau.docx](../examples/docx-quyet-dinh-mau.docx): Mẫu quyết định ban hành quy chế.
  - [A_DOCX_Quy_Hoach_Ha_Tang_Giao_Thong.docx](../examples/tier_a_hanh_chinh/A_DOCX_Quy_Hoach_Ha_Tang_Giao_Thong.docx): Mẫu tờ trình đề án hạ tầng quy mô lớn.
- **Tier B (Doanh nghiệp Nội địa):**
  - [B_DOCX_Nhuong_Quyen_Ban_Le_FNB.docx](../examples/tier_b_doanh_nghiep/B_DOCX_Nhuong_Quyen_Ban_Le_FNB.docx): Đề xuất hợp tác kinh doanh, bảng phụ lục tài chính.
- **Tier C (Quốc tế & IBCS):**
  - [C_DOCX_Tham_Dinh_M&A_Nang_Luong.docx](../examples/tier_c_quoc_te/C_DOCX_Tham_Dinh_M&A_Nang_Luong.docx): Báo cáo thẩm định điều hành cấp cao.

---

## 5. CHỐT CHẶN KIỂM TRA THỊ GIÁC (VISUAL INSPECTION TRÊN PDF/PNG)

Sau khi kiểm định mã nguồn đạt 100/100, Subskill DOCX bắt buộc phối hợp với Word COM:
1. Xuất văn bản sang định dạng PDF: `Word.ActiveDocument.ExportAsFixedFormat(..., wdExportFormatPDF)`.
2. Render các trang PDF thành ảnh PNG 300 DPI.
3. **Agent trực tiếp mở ảnh bằng `view_file` để soi bằng mắt:**
   - Tiêu đề mục (Heading) có bị rơi xuống dòng cuối cùng trơ trọi (Orphan Heading) không?
   - Bảng biểu khi ngắt sang trang 2 có hiển thị dòng tiêu đề lặp lại (`tblHeader`) không?
   - Đường kẻ phân cách Quốc hiệu/Tiêu ngữ có bị lệch hoặc vỡ tỷ lệ không?
4. Nếu phát hiện lỗi thị giác, quay lại điều chỉnh script tạo sinh (thêm `keep_with_next=True`, chỉnh padding).

---

## 6. BẢN ĐỒ ĐIỀU HƯỚNG KỸ THUẬT (DOCX TOOLBOX)

### 6.1. Động Cơ Tạo Sinh (Generators)
- [docx_table_engine.py](../scripts/generators/docx/docx_table_engine.py): Động cơ dựng bảng chuẩn P95, cấy cantSplit và tblHeader.
- [docx_inline_formatter.py](../scripts/generators/docx/docx_inline_formatter.py): Xử lý khoảng trắng không ngắt `\u00a0`.
- [docx_omml_builder.py](../scripts/generators/docx/docx_omml_builder.py): Dựng công thức toán học Microsoft OMML vector.
- [docx_section_manager.py](../scripts/generators/docx/docx_section_manager.py): Quản lý ngắt Section Portrait / Landscape.
- [docx_brand_applicator.py](../scripts/generators/docx/docx_brand_applicator.py): Áp dụng Brand Kit và bảng màu theo phân tầng.
- [docx_toc_engine.py](../scripts/generators/docx/docx_toc_engine.py): Tự động sinh mục lục đa cấp liên kết sống.

### 6.2. Bộ Công Cụ Bóc Tách (Parsers)
- [docx_structure_parser.py](../scripts/parsers/docx/docx_structure_parser.py): Bóc tách cây ngữ nghĩa AST, sections, margins, styles.
- [docx_table_scanner.py](../scripts/parsers/docx/docx_table_scanner.py): Quét ma trận bảng biểu, phát hiện ô merge và đo bề rộng cột dxa.
- [docx_style_extractor.py](../scripts/parsers/docx/docx_style_extractor.py): Trích xuất bộ style thực tế của file tài liệu nguồn.
