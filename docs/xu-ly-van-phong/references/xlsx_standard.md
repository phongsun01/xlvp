# Subskill Chuyên Môn: Kỹ Sư Trưởng Mô Hình Dữ Liệu & Bảng Tính XLSX

> **CHÂN DUNG & SỨ MỆNH NHÂN SỰ SỐ:**  
> Đây là Nhân sự số chuyên môn tối cao chịu trách nhiệm về toàn bộ cấu trúc logic, tính toán số học, đồ thị DAG, thiết kế lưới công thái học và trực quan hóa dữ liệu trên Microsoft Excel (XLSX).  
> Subskill này được Master Coordinator (`SKILL.md`) điều động khi có yêu cầu liên quan đến bảng tính, bảng giá, mô hình tài chính, kế hoạch ngân sách hoặc đối soát số liệu đa chiều.

---

## 1. NGUYÊN LÝ BẤT BIẾN: LOGIC-FIRST & BẢN THỂ HỌC BA CHIỀU (XLSX ONTOLOGY)

- **Thứ tự ưu tiên tối thượng:** `LOGIC ➔ DATA ➔ STYLE` (Logic-First).  
  Không bao giờ thiết kế bảng tính từ màu sắc hay trang trí trước. Cấu trúc logic và đồ thị tính toán DAG phải được xác lập hoàn chỉnh trước khi đổ dữ liệu và phủ lớp trình bày.
- **Phân định bản thể học 3 chiều độc lập:**
  - **Lớp Logic (Mô hình quan hệ, Đồ thị tính toán DAG & Ràng buộc toàn vẹn):**
    + *Bảng Giả định/Tham số (Assumptions/Parameters block):* Tập trung các biến số động ($N$ nhân sự, số buổi, thuế suất, định mức thù lao, quỹ dự phòng) ở các ô riêng biệt để khi người dùng thay đổi thì toàn bộ mô hình tự động nhảy số đồng bộ.
    + *Đồ thị tính toán DAG (Directed Acyclic Graph):* 100% công thức sống (`SUM`, `AVERAGE`, `IF`, `VLOOKUP`/`XLOOKUP`, `INDEX/MATCH`, `PMT`).
    + *Liên kết chéo đa sheet (Cross-sheet linkages an toàn).*
    + *Khóa góc nhìn cố định (Freeze Panes):* Cố định hàng tiêu đề từ A6 hoặc dưới header để cuộn trang không mất phương hướng.
    + *Bộ lọc tiền kiểm Sanitizer:* Bắt buộc kiểm tra chuỗi ghi chú tiếng Việt bắt đầu bằng `=` để thêm dấu nháy đơn `'`, chống hỏng thẻ XML `<f>`.
    + *Ràng buộc dữ liệu Safe Data Validation* và *Định dạng có điều kiện Conditional Formatting*.
  - **Lớp Data (Thực thể dữ liệu số học & Thuộc tính nguyên tử):**
    + Giá trị số học thô (số tiền, số lượng, tỷ lệ phần trăm, định mức).
    + Chuỗi định danh (mã nhân sự, mã hợp đồng, mã danh mục, họ và tên).
    + Nhãn cột / hàng thô (raw header labels).
    + Dữ liệu thời gian thô (ngày bắt đầu, ngày kết thúc).
    + **Quy tắc nguyên tử bất biến:** 100% các ô trong thân bảng dữ liệu phải là ô đơn nguyên tử (Atomic cells - cấm merge thân bảng để bảo toàn cấu trúc bảng phẳng Database/Table).
  - **Lớp Style (Thiết kế lưới công thái học & Trực quan số liệu):**
    + Bảng màu tài chính / kế toán (Zebra striping cho bảng > 15 dòng; Header xanh navy/xám đậm, chữ trắng bold).
    + Định dạng hiển thị số (Number formatting: `#,##0 "VNĐ"`, `0.0%`, `DD/MM/YYYY`, hiển thị số âm `(#,##0)` màu đỏ).
    + Độ rộng cột công thái học: `ColWidth >= MaxCharLength + 3.0`, cột số tiền tối thiểu 18-24 ký tự, cột STT cố định 5.5-7.0 ký tự (chống phình cột STT).
    + Chiều cao hàng công thái học tự động co dãn theo nội dung khi `wrap_text=True` (`auto_fit_all_text_rows`), chống cắt cụt chữ.
    + Đường viền ô công thái học (hairline gridlines mỏng thanh thoát, double bottom border cho dòng tổng cộng).

---

## 2. QUY TRÌNH CONTINUOUS STAGED AUDIT (KIỂM ĐỊNH LUỸ TIẾN TỪNG TẦNG)

Trong quá trình tạo sinh bảng tính XLSX, Agent kích hoạt kiểm định ngay sau mỗi tầng trước khi bước tiếp:

```
[Stage 1: Dựng Logic] ──► Audit Logic ngay (Sanitizer chuỗi '=', DAG, Freeze Panes) ──► Pass mới sang Stage 2
           │
[Stage 2: Đổ Data]    ──► Audit Data ngay (100% Atomic cells, cấm merge thân bảng)  ──► Pass mới sang Stage 3
           │
[Stage 3: Dựng Style] ──► Audit Style ngay (auto_fit_all_text_rows, Safe ColWidth)   ──► Pass sang Master Gate
```

1. **Staged Audit 1 (Logic Audit):**
   - Quét 100% ô công thức qua bộ lọc [xlsx_formula_engine.py](../scripts/generators/xlsx/xlsx_formula_engine.py): Xác nhận `CORRUPTED_XML_FORMULA_TEXT = 0`. Mọi chuỗi ghi chú tiếng Việt bắt đầu bằng `=` phải được bọc nháy đơn `'`.
   - Kiểm tra đồ thị DAG không có tham chiếu vòng (Circular Reference).
   - Chạy [audit_xlsx_freeze_panes.py](../scripts/auditor/xlsx/audit_xlsx_freeze_panes.py): Xác nhận Freeze Panes đã được gán cố định dưới dòng tiêu đề.
2. **Staged Audit 2 (Data Audit):**
   - Chạy [audit_xlsx_merge_rules.py](../scripts/auditor/xlsx/audit_xlsx_merge_rules.py): Quét toàn bộ thân bảng, bảo đảm 100% là ô đơn nguyên tử (Atomic cells), không có bất kỳ ô merge nào trong vùng dữ liệu tính toán.
   - Chạy [audit_xlsx_stt_column.py](../scripts/auditor/xlsx/audit_xlsx_stt_column.py): Độ rộng cột STT nằm trong khoảng 5.5 - 7.0 ký tự, không vượt quá 12.0.
3. **Staged Audit 3 (Style Audit):**
   - Chạy [audit_xlsx_overflow_chars.py](../scripts/auditor/xlsx/audit_xlsx_overflow_chars.py):
     + Xác nhận `TEXT_ROW_CLIPPING_RISK = 0`: Chiều cao hàng đã được auto-fit công thái học (`auto_fit_all_text_rows`), không có nét chữ nào bị cắt cụt.
     + Xác nhận `HASH_CELL_OVERFLOW_RISK = 0`: Mọi cột số tiền lớn đều có độ rộng an toàn `ColWidth >= MaxLen + 3.0`, không còn nguy cơ hiển thị `###`.

---

## 3. BỘ BÀI HỌC THỰC CHỨNG CHỐNG LỖI VĂN PHÒNG (BẢNG GIÁ ĐÀO TẠO & TÀI CHÍNH)

Rút ra từ ca xử lý thực tế, Subskill XLSX bắt buộc tuân thủ 4 quy chuẩn phòng chống lỗi:

### 3.1. Chống Lỗi Cắt Cụt Chữ Bằng Chiều Cao Công Thái Học (`TEXT_ROW_CLIPPING_RISK`)
- **Nguyên nhân:** `openpyxl` không có rendering engine nội tại; nếu gán cứng `height = 20` hoặc `26` mà ô có nội dung văn bản dài 3-4 dòng tiếng Việt (`wrap_text=True`), Excel sẽ cắt cụt toàn bộ phần chữ bên dưới. Vùng merge cells cũng không tự động auto-fit height.
- **Biện pháp bắt buộc:** Bắt buộc gọi module [xlsx_grid_builder.py](../scripts/generators/xlsx/xlsx_grid_builder.py) với hàm `auto_fit_all_text_rows(ws)` ngay trước khi lưu file. Thuật toán sẽ tính toán độ dài văn bản theo độ rộng cột và cấp phát chiều cao tối ưu (ví dụ 44pt - 72pt cho các dòng mô tả).

### 3.2. Chống Hỏng XML Thẻ `<f>` Bằng Bộ Lọc Tiền Kiểm (`CORRUPTED_XML_FORMULA_TEXT`)
- **Nguyên nhân:** `openpyxl` tự động ép kiểu chuỗi bắt đầu bằng `=` thành công thức. Nếu người dùng ghi chú thích giải trình dạng `= Thù lao Gross - Thuế TNCN`, XML sinh thẻ `<f>` không hợp lệ khiến Excel kích hoạt hộp thoại Repair và xóa sạch công thức.
- **Biện pháp bắt buộc:** Bắt buộc sử dụng hàm `sanitize_cell_input(value)` trong [xlsx_formula_engine.py](../scripts/generators/xlsx/xlsx_formula_engine.py). Hàm này tự động thêm dấu nháy đơn `'` đầu dòng cho các chuỗi ghi chú tiếng Việt bắt đầu bằng `=` để Excel lưu dưới dạng văn bản thuần.

### 3.3. Chống Lỗi Tràn Ô `###` & Chuẩn Hóa Phân Tầng Tiêu Đề (`HASH_CELL_OVERFLOW_RISK`)
- **Tránh tràn `###`:** Độ rộng cột luôn tuân thủ công thức: `ColWidth >= MaxCharLength + 3.0`. Cột chứa số tiền lớn phải có độ rộng tối thiểu từ 18 đến 24 ký tự.
- **Triệt tiêu phình cột STT:** Tiêu đề báo cáo (hàng 1 đến 3) bắt buộc merge ngang từ cột A đến cột cuối cùng (ví dụ `A1:F1`). Cột STT (cột A) giữ độ rộng cố định từ 5.5 đến 7.0 ký tự, tuyệt đối không để vượt quá 12.0 ký tự.
- **Khóa góc nhìn cố định (Freeze Panes):** Bắt buộc thiết lập `ws.freeze_panes = "A6"` hoặc ngay dưới dòng Header để người dùng không mất phương hướng khi cuộn trang.
- **Giá trị đệm Precomputed `<v>`:** Tích hợp giá trị tính trước vào cạnh thẻ công thức qua [xlsx_precomputed_evaluator.py](../scripts/generators/xlsx/xlsx_precomputed_evaluator.py) để hiển thị tức thì trên Web và Mobile.

---

## 4. HỒ SƠ MẪU FEW-SHOT BASELINES (`examples/`)

Khi nhận yêu cầu, Subskill XLSX đối soát và kế thừa bộ khung công thức từ các mẫu:
- **Tier A (Ngân sách & Đầu tư công):**
  - [A_XLSX_Phan_Bo_Von_Dau_Tu_Cong.xlsx](../examples/tier_a_hanh_chinh/A_XLSX_Phan_Bo_Von_Dau_Tu_Cong.xlsx): Mô hình phân bổ vốn đầu tư công, ràng buộc danh mục chi tiêu.
- **Tier B (Quản trị Chuỗi cung ứng & Báo giá B2B):**
  - [B_XLSX_Quan_Tri_Chuoi_Cung_Ung_Gantt.xlsx](../examples/tier_b_doanh_nghiep/B_XLSX_Quan_Tri_Chuoi_Cung_Ung_Gantt.xlsx): Mô hình chuỗi cung ứng kết hợp biểu đồ WBS Gantt sống.
  - [xlsx-mau-tracking.xlsx](../examples/xlsx-mau-tracking.xlsx): Bảng theo dõi tiến độ và KPI phòng ban.
- **Tier C (Phân tích Phương sai Quốc tế & IBCS):**
  - [C_XLSX_Phan_Tich_Phuong_Sai_IBCS.xlsx](../examples/tier_c_quoc_te/C_XLSX_Phan_Tich_Phuong_Sai_IBCS.xlsx): Mô hình phân tích phương sai tài chính IBCS 2.0.

---

## 5. CHỐT CHẶN KIỂM TRA THỊ GIÁC (VISUAL INSPECTION TRÊN PDF/PNG)

Sau khi code audit đạt 100/100, Subskill XLSX bắt buộc phối hợp với Excel COM:
1. Xuất toàn bộ workbook hoặc vùng in (Print Area) sang PDF: `Workbook.ExportAsFixedFormat(..., xlTypePDF)`.
2. Render các trang PDF thành ảnh PNG 300 DPI.
3. **Agent trực tiếp mở ảnh bằng `view_file` để soi bằng mắt:**
   - Các dòng ghi chú mô tả dài có hiển thị trọn vẹn từng chữ không, có dòng nào bị khuất mép dưới không?
   - Cột số tiền có bị dính sát đường kẻ viền bảng không?
   - Các đường viền mỏng (hairline gridlines) có hiển thị thanh thoát, chuẩn màu kế toán không?
4. Nếu phát hiện lỗi thị giác, quay lại điều chỉnh script tạo sinh (tăng padding, tăng row height hoặc column width).

---

## 6. BẢN ĐỒ ĐỒ NGHỀ CHUYÊN MÔN (XLSX TOOLBOX)

### 6.1. Động Cơ Tạo Sinh (Generators)
- [xlsx_grid_builder.py](../scripts/generators/xlsx/xlsx_grid_builder.py): Tự động tính chiều cao công thái học (`auto_fit_all_text_rows`) và độ rộng cột an toàn.
- [xlsx_formula_engine.py](../scripts/generators/xlsx/xlsx_formula_engine.py): Bộ lọc tiền kiểm `sanitize_cell_input`, gán công thức sống và liên kết cross-sheet.
- [xlsx_header_hierarchy.py](../scripts/generators/xlsx/xlsx_header_hierarchy.py): Dựng banner tiêu đề đa tầng A1:N1, khóa Freeze Panes.
- [xlsx_precomputed_evaluator.py](../scripts/generators/xlsx/xlsx_precomputed_evaluator.py): Tính trước số học và inject giá trị đệm `<v>`.
- [xlsx_chart_engine.py](../scripts/generators/xlsx/xlsx_chart_engine.py): Dựng biểu đồ WBS Gantt, Waterfall, Column IBCS.
- [xlsx_data_formatter.py](../scripts/generators/xlsx/xlsx_data_formatter.py): Định dạng tiền tệ `#,##0 "VNĐ"`, tỷ lệ `0.0%`.

### 6.2. Bộ Công Cụ Bóc Tách (Parsers)
- [xlsx_workbook_parser.py](../scripts/parsers/xlsx/xlsx_workbook_parser.py): Phân tích workbook nguồn, danh sách sheets, used_range.
- [xlsx_formula_dag_extractor.py](../scripts/parsers/xlsx/xlsx_formula_dag_extractor.py): Bóc tách đồ thị DAG, truy vết phụ thuộc công thức.
- [xlsx_cell_type_scanner.py](../scripts/parsers/xlsx/xlsx_cell_type_scanner.py): Quét định dạng và kiểu dữ liệu các ô.
