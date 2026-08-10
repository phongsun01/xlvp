# Tài Liệu Tham Chiếu: Skill clean-data-xls

## Nguồn Gốc

Skill này được port và Việt hóa từ skill `clean-data-xls` trong bộ
[anthropics/financial-services](https://github.com/anthropics/financial-services/blob/main/plugins/vertical-plugins/financial-analysis/skills/clean-data-xls/SKILL.md),
thuộc plugin `financial-analysis` (Core).

Ngày port: 2026-08-05

---

## Triết Lý Thiết Kế Gốc (Anthropic)

Skill gốc được thiết kế theo 4 nguyên tắc cốt lõi:

### 1. "Propose before apply"
Luôn hiển thị bảng tóm tắt vấn đề và đề xuất sửa **trước khi thực hiện bất kỳ thay đổi nào**.
Đây là rào chắn an toàn chống mất dữ liệu không mong muốn.

### 2. "Formulas over hardcodes"
Ưu tiên viết công thức Excel vào cột helper thay vì tính toán trong Python rồi ghi đè.
Lý do: công thức có thể đọc được, kiểm tra được, và chỉnh sửa được.

### 3. "Confirm before destroy"
Mọi thao tác không thể hoàn tác (xóa dòng, ghi đè gốc) phải có xác nhận tường minh.

### 4. "Step-by-step confirmation"
Xử lý tuần tự theo nhóm lỗi, hiển thị mẫu trước/sau và xin phép từng bước.

---

## Điểm Khác Biệt: Bản Việt Hóa vs Bản Gốc

| Điểm | Bản gốc (Anthropic) | Bản Việt hóa |
|---|---|---|
| Ngôn ngữ UI | Tiếng Anh | Tiếng Việt |
| Định dạng ngày | MM/DD/YYYY (US) | DD/MM/YYYY (VN) |
| Ký hiệu tiền | USD ($) | VND (đ hoặc VND) |
| Xử lý tên người | `=PROPER()` Excel | Script Python riêng (dấu thanh điệu) |
| Encoding mặc định | Latin-1 / Windows | UTF-8 (tiếng Việt) |
| Dấu phân cách số | `,` hàng nghìn, `.` thập phân | `.` hàng nghìn, `,` thập phân |

---

## Phân Tích Chi Tiết Đầy Đủ

Xem: `d:/1_MINH DO/3_Resources/LLM_Wiki/outputs/reports/skill-clean-data-xls-analysis.md`

---

## 9 Loại Lỗi Được Xử Lý

| STT | Loại lỗi | Công thức Excel tương ứng |
|-----|----------|---------------------------|
| 1 | Khoảng trắng thừa | `=TRIM(A2)` |
| 2 | Kiểu chữ không nhất quán | `=UPPER()` / `=LOWER()` / `=PROPER()` |
| 3 | Số lưu dạng text | `=VALUE(SUBSTITUTE(B2,"$",""))` |
| 4 | Định dạng ngày hỗn hợp | `=DATEVALUE(D2)` |
| 5 | Dòng trùng lặp | Xóa thủ công sau khi phát hiện |
| 6 | Ô trống | Forward-fill hoặc điền thủ công |
| 7 | Kiểu dữ liệu hỗn hợp | Tách thành 2 cột riêng |
| 8 | Lỗi encoding (mojibake) | Script Python (không có công thức Excel tương đương) |
| 9 | Lỗi công thức Excel | Thay bằng 0 hoặc chuỗi rỗng tùy ngữ cảnh |
