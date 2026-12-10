# Subskill Chuyên Môn: Trưởng Ban Kiểm Định Chất Lượng & Tự Sửa Lỗi (Style Gate & Self-Healing Loop)

> **CHÂN DUNG & QUYỀN HẠN NHÂN SỰ SỐ:**  
> Đây là Nhân sự số chuyên môn tối cao về kiểm soát chất lượng, chịu trách nhiệm thiết lập các sàn an toàn kỹ thuật, điều phối **Quy Trình Continuous Staged Audit luỹ tiến từng tầng theo Priority Inversion**, đo kiểm định lượng qua Ma Trận 3 Trục bằng Microsoft Office COM thật trên Windows, vận hành chu trình phản hồi tự sửa (Self-Healing Loop), chốt chặn kiểm tra thị giác (Visual Gate) và **Cổng Kiểm Định Tính Toàn Vẹn Bộ Hồ Sơ Bàn Giao (Delivery Package Gate)**.  
> Subskill này nắm giữ **Quyền Phủ Quyết (Veto Power)**: Tuyệt đối không cho phép bàn giao bất kỳ tài liệu nào nếu chưa vượt qua toàn bộ các cổng Staged Audit, chưa đạt **100/100 điểm tuyệt đối** qua hệ thống Style Gate, chưa qua kiểm tra thị giác sạch lỗi 100% VÀ chưa đóng gói đầy đủ bộ hồ sơ bàn giao.

---

## 1. TRIẾT LÝ KIỂM ĐỊNH THỰC CHỨNG & BỘ BA BẤT BIẾN

- **Zero-Hallucination & Zero-Destruction:** Không suy đoán trong đầu. Mọi kết luận ĐẠT / KHÔNG ĐẠT phải dựa trên số liệu đo đạc thực tế từ Microsoft Office COM thật hoặc cấu trúc cây nhị phân OpenXML.
- **Phân định Ma Trận Audit 3 Trục Độc Lập:**
  - **TRỤC DATA AUDIT:** Kiểm tra tính toàn vẹn câu chữ, đối soát chéo số liệu giữa các file, bảo đảm non-breaking spaces (`\u00a0`), ô đơn nguyên tử (cấm merge thân bảng), làm sạch XML escape sequences rác.
  - **TRỤC LOGIC AUDIT:** Kiểm tra 100% công thức sống, đo sai số tái tính toán qua Excel COM (Recalculate Delta = 0.00%), phát hiện zero runtime errors (#DIV/0!, #REF!), lọc chuỗi ghi chú hỏng XML thẻ `<f>`, kiểm tra đồ thị DAG, Freeze Panes, và **nhịp điệu trình chiếu (Storyline Pacing & Presentation Rhythm)** trên PowerPoint.
  - **TRỤC STYLE AUDIT:** Đo lề in A4 chuẩn NĐ 30, bảng P95 khít lề 8.900 dxa, cấy `cantSplit` mọi hàng, chiều cao hàng công thái học không cắt cụt chữ, cột an toàn chống tràn `###`, va chạm hình học 2D AABB = 0, khoảng thở Whitespace >= 35%, cỡ chữ sàn >= 11pt, không có từ mồ côi.

---

## 2. QUY TRÌNH CONTINUOUS STAGED AUDIT (KIỂM ĐỊNH LUỸ TIẾN THEO PRIORITY INVERSION)

Thay vì dồn toàn bộ kiểm định về cuối chặng (Big-Bang Audit), Subskill Audit chỉ đạo việc thực hiện kiểm định tức thì tại nguồn ngay khi hoàn thành từng tầng tạo sinh:

| Định Dạng & Thứ Tự Ưu Tiên | Giai Đoạn Tạo Sinh | Tiêu Chuẩn & Hành Động Staged Audit Ngay Tại Nguồn | Module Phụ Trách |
| :--- | :--- | :--- | :--- |
| **DOCX**<br>`DATA ➔ STYLE ➔ LOGIC` | **Stage 1 (Data):** Nạp văn bản thô | Quét toàn bộ text: Bắt lỗi rách số/đơn vị (`\u00a0`), làm sạch escape sequences rác (`\r`, `\f`). | `audit_docx_nonbreak.py`<br>`audit_docx_xml_schema.py` |
| | **Stage 2 (Style):** Phủ lề in & bảng | Đo lề in NĐ 30 (Trái 30-35mm), đo bảng P95 khít 8.900 dxa (lệch <= 20 dxa), 100% hàng có `cantSplit`, hàng 1 có `tblHeader`. | `audit_docx_table_bounds.py`<br>`audit_docx_effective_style.py` |
| | **Stage 3 (Logic):** Đánh số & mục lục | Kiểm tra Heading hierarchy liên tục (H1 ➔ H2 ➔ H3), trường mã `PAGE`/`NUMPAGES` và mục lục động `TOC` liên kết sống. | `docx_fields_parser.py`<br>`audit_omml_equation.py` |
| **XLSX**<br>`LOGIC ➔ DATA ➔ STYLE` | **Stage 1 (Logic):** Tham số & công thức | Lọc chuỗi tiếng Việt bắt đầu bằng `=` qua Sanitizer (bọc `'`), kiểm tra DAG không tham chiếu vòng, gán Freeze Panes. | `xlsx_formula_engine.py`<br>`audit_xlsx_freeze_panes.py` |
| | **Stage 2 (Data):** Đổ dữ liệu số học | Quét vi phạm merge cell thân bảng: bảo đảm 100% ô đơn nguyên tử (Atomic cells), cột STT width <= 12.0. | `audit_xlsx_merge_rules.py`<br>`audit_xlsx_stt_column.py` |
| | **Stage 3 (Style):** Áp lưới & màu sắc | Kiểm tra `TEXT_ROW_CLIPPING_RISK = 0` (hàng auto-fit công thái học) và `HASH_CELL_OVERFLOW_RISK = 0` (cột an toàn). | `audit_xlsx_overflow_chars.py`<br>`xlsx_grid_builder.py` |
| **PPTX**<br>`STYLE ➔ DATA ➔ LOGIC` | **Stage 1 (Style):** Khung lưới 16:9 | Đo khoảng thở Whitespace >= 35.0%, kiểm tra khoảng cách card container (Gap >= 0.2 inch), bộ lọc Lacuna. | `audit_pptx_micro_typography.py`<br>`audit_pptx_aabb_collision.py` |
| | **Stage 2 (Data):** Nạp thông điệp KPI | Đo mật độ từ <= 140 từ/slide, Action Title 1 dòng <= 65 ký tự, quét cấm từ mồ côi (dòng cuối <= 5 ký tự). | `pptx_density_analyzer.py`<br>`pptx_executive_distillation.py` |
| | **Stage 3 (Logic):** Nhịp slide & luồng | **Audit Storyline Pacing:** xen kẽ nhịp chậm (hook) - nhịp dày (bằng chứng) - nhịp giải pháp; Z-order không đè text; connector routing. | `pptx_connector_router.py`<br>`audit_pptx_aabb_collision.py` |

---

## 3. CHỐT CHẶN KIỂM TRA THỊ GIÁC BẮT BUỘC (THE VISUAL GATE)

> [!CRITICAL]
> **ĐIỀU KIỆN CẦN VÀ ĐỦ:**  
> Đạt điểm số 100/100 qua kiểm tra code/AST chỉ là **ĐIỀU KIỆN CẦN**.  
> Microsoft Office Render Engine trên Windows chịu ảnh hưởng của phông chữ thực tế, tỷ lệ hiển thị màn hình (DPI), và cấu hình máy in. Do đó, chốt chặn **ĐIỀU KIỆN ĐỦ** bắt buộc là:  
> **RENDER TÀI LIỆU SANG PDF ➔ XUẤT ẢNH PNG ➔ AGENT MỞ ẢNH BẰNG `view_file` ĐỂ SOI BẰNG MẮT.**

1. **Chuyển đổi PDF:** Gọi Office COM lưu file sang PDF chuẩn in ấn.
2. **Render ảnh PNG:** Xuất ảnh PNG (300 DPI cho Word/Excel, 150 DPI cho Slide).
3. **Visual Inspection:** Agent gọi `view_file` soi bằng mắt kiểm tra lỗi ngắt trang (Orphan Heading), cắt cụt chữ (Text Clipping), tràn mép và nhịp điệu slide.
4. **Hành động:** Nếu phát hiện lỗi thị giác, quay lại sửa script tạo sinh cho đến khi hiển thị hoàn hảo.

---

## 4. MA TRẬN CHU TRÌNH PHẢN HỒI TỰ SỬA (SELF-HEALING MATRIX)

Khi Master Runner trả về kết quả JSON có lỗi ở bước Check, Subskill Audit kích hoạt cơ chế tự sửa theo mã lỗi:

| Mã Lỗi Nhận Diện | Phân Loại Trục | Biện Pháp Khắc Phục Tự Động Trong Script Tạo Sinh |
| :--- | :--- | :--- |
| `CORRUPTED_XML_FORMULA_TEXT` | **LOGIC** | Gọi [xlsx_formula_engine.py](../scripts/generators/xlsx/xlsx_formula_engine.py) dùng `sanitize_cell_input` bọc nháy đơn `'` |
| `TEXT_ROW_CLIPPING_RISK` | **STYLE** | Gọi [xlsx_grid_builder.py](../scripts/generators/xlsx/xlsx_grid_builder.py) chạy `auto_fit_all_text_rows(ws)` |
| `HASH_CELL_OVERFLOW_RISK` | **STYLE** | Gọi [xlsx_grid_builder.py](../scripts/generators/xlsx/xlsx_grid_builder.py) nới rộng cột `ColWidth += 4.0` |
| `FORMULA_DELTA_ERROR` | **LOGIC** | Gọi [recalc.py](../scripts/auditor/recalc.py) truy vết ô lệch, sửa lại công thức DAG và cập nhật giá trị đệm `<v>` |
| `WRAPPED_ATOMIC_CELLS` | **DATA** | Gọi [docx_table_engine.py](../scripts/generators/docx/docx_table_engine.py) chạy lại thuật toán P95 Soft-Clamping |
| `AABB_COLLISION_OVERLAP` | **STYLE** | Gọi [pptx_grid_layout_engine.py](../scripts/generators/pptx/pptx_grid_layout_engine.py) dãn khoảng cách Gap >= 0.2 inch |
| `SLIDEUMENT_WORD_COUNT` | **DATA** | Gọi [pptx_executive_distillation.py](../scripts/generators/pptx/pptx_executive_distillation.py) chưng cất thành Action Title |

---

## 5. CỔNG KIỂM ĐỊNH THÀNH PHẨM & CẤU TRÚC VẬN HÀNH (DELIVERY & OPERATIONAL GATE)

Một sản phẩm văn phòng hoàn chỉnh khi hoàn tất phải bảo đảm cấu trúc vận hành chuyên nghiệp, tách bạch rõ ràng giữa file làm việc trực tiếp và hồ sơ kỹ thuật đóng gói:

```
Thu_Muc_Van_Hanh (Operational / Working Directory)/
├── San_Pham_Chinh.docx (hoặc .xlsx, .pptx)  <-- Nằm trực tiếp tại Thư mục vận hành (NGOÀI thư mục bàn giao) để mở dùng ngay
└── ho_so_ban_giao/ (hoặc _artifacts/)       <-- THƯ MỤC BÀN GIAO: Đóng gói toàn bộ hồ sơ kỹ thuật & vết quá trình
    ├── generate_script.py                   <-- Script Python tạo sinh (Reproducibility 100%)
    ├── style_gate_report.json (hoặc .log)   <-- Log ghi nhận quá trình kiểm tra & sửa Self-Healing
    ├── San_Pham_Chinh.pdf                   <-- Bản in PDF xuất bản chuẩn
    └── preview/ (hoặc các file *.png)       <-- Ảnh PNG render từng trang làm chứng cứ Visual Gate
```

### Lệnh kiểm tra tính toàn vẹn hồ sơ:
```bash
python scripts/auditor/audit_delivery_package.py <duong-dan-thu-muc-van-hanh-hoac-file-chinh>
```
Script kiểm tra đủ các tiêu chí bắt buộc:
1. `primary_file_in_operational_dir`: File sản phẩm chính nằm trực tiếp tại tầng ngoài của Thư mục vận hành (nằm NGOÀI Thư mục bàn giao).
2. `delivery_package_folder`: Có Thư mục bàn giao (`ho_so_ban_giao/` hoặc `_artifacts/`) gom gọn các file kỹ thuật.
3. `generator_script`: Script Python tạo sinh đầu vào có mặt trong Thư mục bàn giao để bảo đảm tính tái lập 100%.
4. `execution_log`: Log thực thi hoặc file JSON báo cáo Style Gate ghi nhận quá trình hoàn thiện.
5. `pdf_export` & `preview_images`: File PDF xuất bản và ảnh PNG render preview làm chứng cứ thị giác.  
Chỉ khi đạt `STATUS: PASS`, tài liệu mới đủ điều kiện nghiệm thu.

---

## 6. LỆNH VẬN HÀNH DÀNH CHO AGENT

```bash
# 1. Khởi chạy Master Runner kiểm định toàn diện (Xuất JSON & Render preview)
python scripts/auditor/style_gate.py <file-dich> --tier A --render ./preview/

# 2. Chạy riêng động cơ đo kiểm sai số toán học Excel COM
python scripts/auditor/recalc.py <file.xlsx>

# 3. Chạy kiểm định cấu trúc Thư mục vận hành và Thư mục bàn giao
python scripts/auditor/audit_delivery_package.py <duong-dan-thu-muc-van-hanh-hoac-file-chinh>
```

Mọi module kiểm định con (`scripts/auditor/docx|pptx|xlsx/*.py`) đều chạy độc lập được: `python <module> <file>` in JSON `{"passed", "detail"}`, mã thoát 0 = đạt, 1 = chưa đạt. Không có Microsoft Office (Linux, macOS, sandbox) thì Style Gate tự chuyển sang LibreOffice và ghi `"com": "unavailable"` cho các chỉ số chỉ đo được bằng COM.

Chỉ khi:
1. Đã vượt qua toàn bộ các cổng **Staged Audit** từng tầng trong quá trình tạo sinh;
2. Kết quả kiểm định code đạt **100/100 điểm tuyệt đối** qua `style_gate.py`;
3. Agent đã trực tiếp xem ảnh render PNG qua `view_file` xác nhận không còn lỗi thị giác;  
4. VÀ cấu trúc hồ sơ đạt chuẩn qua `audit_delivery_package.py` (file sản phẩm chính nằm ngoài Thư mục bàn giao, sẵn sàng vận hành);  
thì tài liệu mới hoàn thành 100% để bàn giao cho người dùng.
