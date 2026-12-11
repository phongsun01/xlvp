# Cẩm Nang Micro-Typography & Thể Thức Bản Địa Hóa Văn Phòng Việt Nam (v3.0)

> **Tài liệu tham chiếu chuẩn mực cho kỹ năng `xu-ly-van-phong`**
> Khóa chặt dung sai 0% về thể thức, chính tả, dấu câu và an toàn in ấn theo pháp luật Việt Nam (Nghị định 30/2020/NĐ-CP) và thông lệ xử lý văn bản chuyên nghiệp.

---

## 1. Quy Tắc Viết Hoa Tiếng Việt (Phụ lục II Nghị định 30/2020/NĐ-CP)

### 1.1. CẤM TUYỆT ĐỐI Title Case Của Tiếng Anh
Trong tiếng Anh, tiêu đề bài viết và đề mục thường viết hoa chữ cái đầu cho hàng loạt từ (`Financial Report For The First Quarter`). 
**Trong tiếng Việt hoàn toàn KHÔNG CÓ quy tắc này.** Việc viết hoa tràn lan là lỗi nghiêm trọng làm biến dạng ngữ pháp và mất đi tính trang nghiêm của văn bản.

- ❌ **SAI (Title Case ngoại lai):** 
  - `Báo Cáo Tình Hình Hoạt Động Kinh Doanh Năm 2026`
  - `Kế Hoạch Triển Khai Chuyển Đổi Số Cho Doanh Nghiệp`
- ✅ **ĐÚNG (Chuẩn tiếng Việt):** 
  - `Báo cáo tình hình hoạt động kinh doanh năm 2026`
  - `Kế hoạch triển khai chuyển đổi số cho doanh nghiệp`

### 1.2. Quy Tắc Viết Hoa Tên Cơ Quan, Tổ Chức
Chỉ viết hoa chữ cái đầu của các từ/cụm từ chỉ loại hình cơ quan, chức năng, nhiệm vụ và tên địa danh/tên riêng đi kèm.
- ❌ **SAI:** `Ủy Ban Nhân Dân Thành Phố Hà Nội`, `Bộ Tài Chính`, `Tổng Cục Thuế`
- ✅ **ĐÚNG:** `Ủy ban nhân dân thành phố Hà Nội`, `Bộ Tài chính`, `Tổng cục Thuế`, `Sở Kế hoạch và Đầu tư`, `Ngân hàng Nông nghiệp và Phát triển nông thôn Việt Nam`

### 1.3. Quy Tắc Viết Hoa Chức Vụ, Học Vị, Danh Hiệu
Chỉ viết hoa khi đi liền với tên một cá nhân cụ thể hoặc trong các trường hợp tôn xưng đặc biệt theo quy định nhà nước.
- ❌ **SAI:** `Theo quyết định của Tổng Giám Đốc...`
- ✅ **ĐÚNG:** `Theo quyết định của Tổng giám đốc...`, `Tổng Giám đốc Nguyễn Văn A`, `Chủ tịch Hội đồng Quản trị`, `Thủ tướng Chính phủ`.

### 1.4. Quy Tắc Viết Hoa Tên Địa Lý
- Tên địa lý cấu tạo từ danh từ chung kết hợp với danh từ riêng: Chỉ viết hoa danh từ riêng (`thành phố Hà Nội`, `tỉnh Quảng Ninh`, `sông Đáy`, `cầu Long Biên`).
- Trường hợp danh từ chung đã hợp thành một thể thống nhất với danh từ riêng: Viết hoa cả hai (`Quận 1`, `Thị xã Sơn Tây`).

---

## 2. Nghệ Thuật Ngắt Dòng & Bảo Toàn Từ Đôi (Orphan / Widow Control)

Tiếng Việt là ngôn ngữ đơn lập với đặc trưng phần lớn khái niệm mang nghĩa được tạo nên bởi **từ ghép hai âm tiết (từ đôi)**: *quản lý, doanh nghiệp, thị trường, giải pháp, ngân sách, giám đốc*.

### 2.1. Hiện tượng "Gãy từ ghép" và "Từ mồ côi" (Orphans)
Khi văn bản tự động căn đều (Justify), nếu phần mềm ngắt dòng cắt đôi từ ghép (ví dụ từ `"doanh"` nằm ở cuối dòng trên, từ `"nghiệp"` rơi xuống đầu dòng dưới) hoặc để lại đúng một từ/âm tiết ngắn ở dòng cuối cùng của đoạn văn, nhịp điệu đọc sẽ bị khựng lại, gây cảm giác cẩu thả.

### 2.2. Giải pháp Kỹ thuật với Non-Breaking Space (`\u00A0`)
1. **Bật chế độ chống từ mồ côi:** Mọi đoạn văn trong OpenXML bắt buộc có thẻ `<w:widowControl w:val="true"/>`.
2. **Khóa chặt cụm từ nòng cốt ở cuối câu:** Thay khoảng trắng thông thường bằng khoảng trắng không ngắt dòng (Non-breaking space: mã Unicode `\u00A0` hoặc XML `&#160;`) giữa 2 âm tiết của từ ghép cuối câu:
   - Thay `"doanh nghiệp."` $\rightarrow$ `"doanh\u00A0nghiệp."`
3. **Khóa chặt Số lượng và Đơn vị tính/Tiền tệ:**
   - ❌ Dễ bị ngắt dòng: `100` ở cuối dòng, `tỷ đồng` ở đầu dòng sau.
   - ✅ Chuẩn hóa với `\u00A0`: `"100\u00A0tỷ\u00A0đồng"`, `"25\u00A0%"`, `"năm\u00A02026"`, `"Điều\u00A05"`.

---

## 3. Khoảng Thở & Giãn Dòng Chống Đè Dấu Thanh Âm

### 3.1. Đặc thù Dấu Thanh Tiếng Việt
Chữ Quốc ngữ sở hữu hệ thống dấu thanh âm (sắc, huyền, hỏi, ngã, nặng) đặt trên các nguyên âm có mũ hoặc móc (Ắ, Ẳ, Ễ, Ổ, Ứ). Các dấu này đẩy chiều cao thực tế của ký tự lên cao hơn nhiều so với bảng chữ cái tiếng Anh.

### 3.2. Thông số Giãn dòng Vàng (Golden Spacing Rules)
- **CẤM dùng Single Spacing (1.0):** Single spacing khiến dấu thanh âm dòng dưới chạm hoặc đè lên chân chữ của dòng trên, gây lem mực và nhòe chữ khi in.
- **Chuẩn Giãn Dòng (Line Spacing):** Đặt từ **1.25 đến 1.3 lần cỡ chữ**.
  - Trong OpenXML: `<w:spacing w:line="300" w:lineRule="auto"/>` (tương đương 1.25x - 1.3x cho cỡ chữ 12-14pt).
- **Khoảng cách khổ (Paragraph Spacing):**
  - `Spacing Before`: 0 đến 2pt.
  - `Spacing After`: 3 đến 6pt.
  - **CẤM nhấn Enter 2 lần:** Không được bấm Enter 2 lần liên tiếp để tạo khoảng cách giữa các đoạn văn.
- **Căn lề (Alignment):** Thân văn bản luôn luôn căn đều hai bên (`<w:jc w:val="both"/>` - Justify), lùi đầu dòng 1.0cm - 1.27cm (`w:firstLine="720"`).

---

## 4. Bảng Biểu AutoFit To Window Khổ In A4 (9355 dxa)

### 4.1. Khổ In Khả Dụng Tuyệt Đối
Kích thước trang A4: $210\text{mm} \times 297\text{mm}$.
Theo chuẩn Nghị định 30, lề trái tối thiểu là 30mm (để đóng gáy) và lề phải là 15mm.
$$\text{Printable Width} = 210\text{mm} - 30\text{mm} - 15\text{mm} = 165\text{mm} = 9355\text{ dxa}$$

> **Nguyên tắc Sống còn:** Bề rộng tổng thể của bảng biểu không bao giờ được vượt quá **9355 dxa (165mm)**. Nếu vượt quá, khi in ra mép giấy sẽ bị xén cụt cột số liệu.

### 4.2. Hai Thuộc Tính OpenXML Bắt Buộc
1. **Chống xé đôi dòng qua 2 trang (`<w:cantSplit/>`):**
   Mỗi hàng bảng `<w:tr>` bắt buộc phải chứa `<w:trPr><w:cantSplit/></w:trPr>`. Không cho phép một hàng dữ liệu bị cắt đôi nửa trên ở trang 1 và nửa dưới ở trang 2.
2. **Lặp lại Tiêu đề Bảng (`<w:tblHeader/>`):**
   Hàng đầu tiên của bảng phải chứa `<w:trPr><w:tblHeader/></w:trPr>`. Khi bảng dữ liệu dài tràn sang các trang 2, 3, 4, tiêu đề các cột tự động lặp lại giúp người đọc không bị mất phương hướng.

### 4.3. Quy Chuẩn Căn Lề Ô Bảng Theo Kế Toán Việt Nam
- **Cột STT / Mã số:** Chiều rộng 5-7%, căn giữa cả ngang và dọc.
- **Cột Tên danh mục / Nội dung / Diễn giải:** Chiều rộng 40-60%, căn trái, padding trên/dưới 4-6pt.
- **Cột Số lượng / Đơn giá / Thành tiền / Tỷ lệ:** Chiều rộng 15-20%, **căn phải 100%**.
- **Định dạng số chuẩn Việt Nam:**
  - Dấu chấm (`.`) phân cách hàng nghìn: `1.500.000`
  - Dấu phẩy (`,`) phân cách số thập phân: `12,5%`
- **Hàng Header:** In đậm, nền xám nhạt dịu mắt (`#F2F2F2`), căn giữa, cấm gạch chân tiêu đề hoặc dùng màu chói.

---

## 5. Hệ Thống Đánh Số Heading Phân Cấp

Hệ thống cung cấp 2 mô hình phân cấp đề mục chuẩn hóa:

### 5.1. Mô hình Hành chính Quốc gia (Nghị định 30)
- **Phần thứ:** `PHẦN THỨ NHẤT`, in hoa, đứng giữa.
- **Mục:** `Mục 1`, in hoa, đứng giữa.
- **Tiểu mục lớn:** `I.`, `II.`, `III.`, in hoa, in đậm, căn trái.
- **Đề mục số:** `1.`, `2.`, `3.`, chữ thường, in đậm.
- **Tiểu mục chữ:** `a)`, `b)`, `c)`, chữ thường, nghiêng hoặc đứng.
- **Chi tiết:** Dấu gạch ngang đầu dòng (`-`), dấu cộng (`+`).

### 5.2. Mô hình Báo Cáo Quản Trị Doanh Nghiệp (Modern Corporate)
- **Cấp 1 (Heading 1):** `1.`, `2.`, `3.` (Cỡ 16-18pt, Bold, Accent Color).
- **Cấp 2 (Heading 2):** `1.1.`, `1.2.`, `1.3.` (Cỡ 13-14pt, Bold, Dk1 Color).
- **Cấp 3 (Heading 3):** `1.1.1.`, `1.1.2.` (Cỡ 12-13pt, Semi-bold/Italic).
- **Cấp 4 (Heading 4):** `1.1.1.1.` (Cỡ 11-12pt, Regular/Italic).

---

## 6. Bộ Chốt Chặn Kiểm Tra Tự Động (Quality Gate Checkpoint)

Trước khi gửi file cho người dùng, **BẮT BUỘC** chạy kiểm tra:
1. **Đối với Word (.docx):**
   ```bash
   python scripts/vietnamese_office_linter.py <file.docx> --mode nd30
   # Hoặc chạy QA tổng hợp (linter + NFC/em-dash + render PDF/PNG qua LibreOffice):
   python scripts/qa_linux.py <file.docx> --mode nd30 --render
   ```
   - Exit code 0: Đạt chuẩn.
   - Exit code 1: Có lỗi BLOCKER (Title Case, lề in, table overflow) $\rightarrow$ Sửa ngay lập tức.
2. **Đối với Excel (.xlsx):**
   - Kiểm tra công thức bằng `openpyxl` (hoặc `python scripts/qa_linux.py <file.xlsx>`) để phát hiện `#REF!`, `#VALUE!`, `#NAME?`, `#DIV/0!`, hoặc dùng `officecli validate <file.xlsx>` nếu có OfficeCLI.

---

## 7. Từ điển chính tả hành chính 4 lớp & Ngoại lệ (`xlvp/spellcheck.py`)

Hệ thống linter (`scripts/vietnamese_office_linter.py`) và CLI (`xlvp spellcheck`) tích hợp bộ kiểm tra chính tả 4 lớp thuần Python stdlib:
1. **Lỗi hay gặp / dính chữ / Telex (`common_typos.json`)**: Tự động bắt các lỗi thường gặp trong văn bản hành chính (`baocao` → `báo cáo`, `bàn dao` → `bàn giao`, `qui định` → `quy định`, `sử lý` → `xử lý`, `nghị quyêt` → `nghị quyết`, `bik` → `biết`...) và lỗi lặp từ liên tiếp.
2. **Ngoại lệ hành chính (`exceptions.json`)**: Bỏ qua các ký hiệu trông giống lỗi nhưng hợp lệ như `05-hd/vptw`, `30/2020/nđ-cp`, `bch`, `bhxh`, `bhyt`, `ubnd`, `cccd`, cùng các số hiệu văn bản dạng `<số>/<ký-hiệu>`.
3. **Thuật ngữ hành chính chuẩn (`office_terms.txt`)**: Danh mục thuật ngữ nền phục vụ đối chiếu.
4. **Cơ chế tự học (`~/.xlvp/spellcheck_learned.json`)**: Cho phép dạy thêm cặp sửa lỗi (`xlvp spellcheck --learn-typo <sai> <đúng>`) hoặc thêm ngoại lệ (`xlvp spellcheck --ignore <từ>`) qua các lần soát văn bản.
