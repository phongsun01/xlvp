# Báo Cáo Làm Sạch Dữ Liệu Excel

**File xử lý:** `{filename}`
**Sheet:** `{sheet_name}`
**Phạm vi:** `{data_range}`
**Ngày thực hiện:** `{date}`

---

## Tóm Tắt Vấn Đề Phát Hiện

| Cột | Loại vấn đề | Số lượng ô | Đề xuất xử lý |
|-----|-------------|------------|---------------|
| ... | ...         | ...        | ...           |

---

## Chi Tiết Từng Nhóm Lỗi

### Khoảng Trắng Thừa
- Số ô ảnh hưởng: `{whitespace_count}`
- Phương pháp: Dùng `=TRIM()` vào cột helper

### Số Lưu Dạng Text
- Số ô ảnh hưởng: `{number_as_text_count}`
- Phương pháp: Dùng `=VALUE(SUBSTITUTE())` vào cột helper

### Định Dạng Ngày Hỗn Hợp
- Số ô ảnh hưởng: `{date_format_count}`
- Phương pháp: Chuẩn hóa về `DD/MM/YYYY` (chuẩn Việt Nam)

### Dòng Trùng Lặp
- Số dòng trùng: `{duplicate_count}`
- Phương pháp: Xóa sau khi xác nhận

### Ô Trống
- Số ô trống: `{blank_count}`
- Phương pháp: Forward-fill hoặc điền thủ công

---

## Kết Quả Sau Khi Sửa

| Chỉ số | Trước | Sau |
|--------|-------|-----|
| Tổng số ô | ... | ... |
| Ô có vấn đề | ... | 0 |
| Dòng trùng | ... | 0 |
| Tỉ lệ sạch | ...% | 100% |

---

## Lưu Ý

- File gốc được giữ nguyên, file sạch lưu tại: `{output_path}`
- Các cột helper công thức (nếu có) đặt sau cột cuối cùng của dữ liệu gốc
- Xem lại và xóa cột helper sau khi đã paste-as-value nếu cần
