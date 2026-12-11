---
name: clean-data-xls
description: >
  Làm sạch và chuẩn hóa dữ liệu bảng tính Excel. Tự động phát hiện và sửa 9 loại lỗi phổ biến:
  khoảng trắng thừa, kiểu chữ không nhất quán, số lưu dạng text, định dạng ngày hỗn hợp, dòng
  trùng lặp, ô trống, kiểu dữ liệu hỗn hợp, lỗi encoding, lỗi công thức Excel. Dùng khi:
  "làm sạch dữ liệu", "clean data", "chuẩn hóa excel", "xóa trùng lặp", "normalize this data",
  "fix formatting", "dedupe", "standardize column", "dữ liệu bị lộn xộn", "sửa file excel bị lỗi".
---

# Clean Data XLS

Làm sạch và chuẩn hóa dữ liệu trong file Excel hoặc sheet đang mở.

## Môi Trường Thực Thi

Xác định môi trường trước khi bắt đầu:

- **Trong Excel (Office Add-in / Office JS):** Dùng `Excel.run(async (context) => {...})`. Đọc qua `range.values`, ghi công thức qua `range.formulas = [["=TRIM(A2)"]]`.
- **File .xlsx độc lập:** Dùng Python + `openpyxl`. Script được tích hợp vào Hermes qua lệnh `/cc donxls <đường_dẫn_file>`.

## Quy Trình 4 Bước

### Bước 1: Xác Định Phạm Vi (Scope)

- Nếu người dùng chỉ định vùng (ví dụ `A1:F200`): dùng vùng đó.
- Nếu không: dùng toàn bộ `used range` của sheet đang mở.
- Phân tích từng cột: xác định kiểu dữ liệu chính (text / số / ngày) và phát hiện outliers.

### Bước 2: Phát Hiện Vấn Đề (Detect Issues)

Quét và phân loại theo bảng 9 loại lỗi:

| Loại lỗi | Dấu hiệu nhận biết |
|---|---|
| Khoảng trắng thừa | Dấu cách đầu/cuối, khoảng trắng kép |
| Kiểu chữ không nhất quán | `usa` / `USA` / `Usa` trong cùng cột |
| Số lưu dạng text | `"1,500"`, `"$200"`, `"%50"` không tính được |
| Định dạng ngày hỗn hợp | `3/8/26` vs `2026-03-08` vs `March 8 2026` |
| Dòng trùng lặp | Trùng chính xác và gần-trùng (whitespace/case) |
| Ô trống | Rỗng giữa cột có dữ liệu liên tục |
| Kiểu dữ liệu hỗn hợp | 98% số nhưng có vài ô chứa text |
| Lỗi encoding | Mojibake: `Ã©`, `€™`, ký tự không in được |
| Lỗi công thức Excel | `#REF!`, `#N/A`, `#VALUE!`, `#DIV/0!` |

**Với dữ liệu tiếng Việt:** Lưu ý thêm encoding UTF-8 và định dạng ngày DD/MM/YYYY.

### Bước 3: Đề Xuất Trước, KHÔNG Sửa Ngay (Propose)

**BẮT BUỘC** hiển thị bảng tóm tắt và đợi người dùng xác nhận trước khi thực hiện bất kỳ thay đổi nào:

```
| Cột   | Vấn đề phát hiện     | Số lượng | Đề xuất sửa                   |
|-------|----------------------|----------|-------------------------------|
| Cột A | Khoảng trắng thừa   | 47 ô     | =TRIM(A2)                     |
| Cột B | Số lưu dạng text    | 23 ô     | =VALUE(SUBSTITUTE(B2,"$","")) |
| Cột C | Kiểu chữ hỗn hợp   | 31 ô     | =UPPER(C2)                    |
| Cột D | Định dạng ngày lẫn  | 15 ô     | =DATEVALUE(D2)                |
```

### Bước 4: Áp Dụng (Apply)

Tuân thủ 4 nguyên tắc sau theo thứ tự ưu tiên:

#### Nguyên tắc 1: Công thức trước, ghi đè sau

Ưu tiên viết công thức vào **cột helper liền kề** thay vì ghi đè dữ liệu gốc:

| Vấn đề | Công thức helper column |
|---|---|
| Khoảng trắng | `=TRIM(A2)` |
| Số dạng text | `=VALUE(SUBSTITUTE(B2,"$",""))` |
| Chuẩn hóa hoa thường | `=UPPER(C2)` / `=LOWER(C2)` / `=PROPER(C2)` |
| Chuẩn hóa ngày | `=DATEVALUE(D2)` |

Chỉ ghi đè trực tiếp khi: (a) người dùng yêu cầu rõ, hoặc (b) không có công thức tương đương (sửa mojibake).

#### Nguyên tắc 2: Xác nhận trước thao tác phá hủy

Với các thao tác KHÔNG THỂ hoàn tác (xóa dòng trùng, điền ô trống, ghi đè gốc): **bắt buộc xin xác nhận trước**.

#### Nguyên tắc 3: Xử lý từng nhóm

Thứ tự xử lý: khoảng trắng -> casing -> số -> ngày -> dedupe.
Sau mỗi nhóm: hiển thị mẫu trước/sau và **đợi xác nhận** trước khi sang nhóm tiếp.

#### Nguyên tắc 4: Báo cáo trước/sau

Kết thúc bằng bảng tóm tắt: số ô đã sửa theo từng loại lỗi.

## Lưu Ý Dữ Liệu Việt Nam

- **Encoding:** Kiểm tra UTF-8, tránh lẫn lộn với ANSI/Windows-1252 khi mở file cũ.
- **Định dạng ngày:** Chuẩn VN là `DD/MM/YYYY`, không phải `MM/DD/YYYY` như mặc định Excel tiếng Anh (hỗ trợ chuẩn hóa qua `--normalize-date`).
- **Số tiền VND & Ép kiểu số thực:** Dấu phân cách hàng nghìn dùng dấu chấm (`.`), thập phân dùng dấu phẩy (`,`); dùng `parse_float_vn()` / `--cast-float` để chuyển đúng cả `1.500.000,25` và `1,500,000.25`.
- **CCCD 12 số & SĐT 10 số:** Excel thường làm mất số `0` đầu khi lưu dạng số. Dùng `--normalize-cccd` và `--normalize-phone` (đặt `number_format = "@"` dạng text) để khôi phục đủ 12 số CCCD và 10 số SĐT.
- **Tên người (Chuẩn hóa / Tách / Gộp):** Không dùng `=PROPER()` cho tiếng Việt. Dùng `scripts/clean_vietnamese_names.py` (hỗ trợ `--split-to HO TEN` để tách Họ đệm/Tên và `--merge-from HO TEN` để gộp).
- **Dọn rác bảng tính (`--clean-junk`):** Hỗ trợ xóa Defined Name ẩn hoặc lỗi (`#REF!`, `#NAME?`), Style tùy biến dư thừa, Hyperlink gắn trong ô, Shape/Image rác (`--remove-shapes`) và thu gọn vùng in (`print_area`).

## Tài Nguyên

- Script xử lý file .xlsx: `/opt/xlvp/clean-data-xls/scripts/clean_xlsx.py`
- Script xử lý tên tiếng Việt: `/opt/xlvp/clean-data-xls/scripts/clean_vietnamese_names.py`
- Chạy biến đổi bảng tính tùy biến (sandbox + checkpoint): `xlvp run-script <file.xlsx> --code "..." [--read-only]`
- Template báo cáo kết quả: `resources/report_template.md`
- Tài liệu phân tích gốc từ Anthropic: `references/anthropic-skill-analysis.md`
