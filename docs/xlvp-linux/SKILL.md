---
name: xlvp
description: TẠO, SỬA, PHÂN TÍCH VÀ CHUYỂN ĐỔI FILE VĂN PHÒNG (WORD, EXCEL, POWERPOINT) BẰNG OFFICECLI - CÔNG CỤ CLI CHUYÊN DỤNG CHO AI AGENT. Thay thế pipeline Node.js/Python bằng single binary không cần cài Office. Hỗ trợ 2 luồng xuất bản - Chuẩn Hành chính NĐ 30 (đen trắng, nghiêm ngặt) và Chuẩn Thẩm mỹ Hiện đại (Brand Kit linh hoạt), đồng thời điều phối các sub-skill chuyên biệt trong bộ xlvp (boc-tach-pdf, nd30-sualoi, nd30-document-drafter, clean-data-xls). Kích hoạt khi user đề cập '/xlvp', 'officecli', 'soạn công văn', 'tạo file word', 'làm slide', 'tạo bảng tính'; yêu cầu 'tạo báo cáo', 'làm đề xuất', 'bóc tách format file này', 'bắt chước format file này', 'chuyển sang word', 'sửa file docx/xlsx/pptx'; nói 'gộp file', 'tách trang', 'format cho đẹp', 'chuyển file md này thành word/excel/slide'; trong tình huống user gửi file Word/Excel/Slide/PDF kèm yêu cầu chỉnh sửa, trích xuất, gửi file MD/text thô cần chuyển thành tài liệu chuyên nghiệp, hoặc cần tạo tài liệu từ đầu. KHÔNG dùng cho viết nội dung bài viết, lập trình phần mềm, đăng bài mạng xã hội. Khi gặp PDF scan hoặc PDF cần bóc tách nội dung, điều phối sang sub-skill `boc-tach-pdf` tích hợp sẵn. Dùng cho MỌI nghiệp vụ tạo và xử lý file văn phòng - kể cả khi user chỉ gửi 1 file và nói 'xử lý giúp tôi'.
---

## Thích ứng cho Muse (bản cài tại Muse ngày 01/12/2026, từ main HEAD `3931677` — sau tag v2.2.0, chưa có tag mới; chỉ sửa ở bản local này, không đẩy lên GitHub)

- **Bản mới có gì:** upstream ngày 01/12/2026 đã đưa vào bản chính các góp ý trước đó — Dual-Track mặc định Track 1 cho văn bản hành chính, rà NĐ 30 trước khi gửi Word (quy tắc 30/11), cấm copy chữ ký/con dấu từ PDF đã ký, chuẩn hóa Unicode NFC, quy tắc cứng bảo toàn bảng/phụ lục ở `nd30-sualoi`, pipeline PDF phân tầng `fast/smart/faithful` ở `boc-tach-pdf`, và thêm `scripts/vietnamese_office_linter.py` + `standards/micro_typography_vn.md`. Vì vậy phần thích ứng ở đây chỉ còn lo phần chạy trên Linux.
- **Cách gọi:** Trong chat Muse, gõ dạng text thuần `/xlvp ...` (giống `/tvpl`, `/luat-su`; Muse không hiện menu gợi ý slash cho skill tùy chỉnh). Tên trong frontmatter nay đã là `xlvp`, khớp với tên gọi.
- **Lệnh gốc đổi tên:** Lệnh `/cc donxls <đường_dẫn>` trong README/CHANGELOG và trong `clean-data-xls/SKILL.md` (gốc viết cho Hermes/Antigravity) ở Muse dùng là `/xlvp donxls <đường_dẫn>`.
- **Dịch tool sang Muse:** Skill gốc viết cho Antigravity/Hermes, không dùng tên tool riêng của Muse. Khi chạy ở Muse, dịch tương đương: đọc/ghi file bằng `muse.read` / `muse.write`, chạy script Python/Node bằng `muse.exec`, tạo và sửa tài liệu theo skill `documents` của hệ thống, tìm kiếm web bằng `browser.search` / `browser.open` khi cần. Không tự bịa tên tool khác.
- **Giới hạn OfficeCLI trên máy Muse (quan trọng):** `resources/bin/officecli.exe` là binary **Windows x64 duy nhất** (32 MB), còn máy chủ Muse đang chạy **Linux**, nên các lệnh `officecli ...` trong skill **không chạy trực tiếp được ở đây**. Bản cài Muse này đã **gỡ `officecli.exe`** (skill còn 3,9 MB thay vì 36 MB); cần dùng lại trên Windows thì lấy file từ repo gốc `phongsun01/xlvp` (`resources/bin/officecli.exe`) hoặc cài theo mục 0 trong SKILL.md. Cách làm ở Muse:
  1. Nếu user đang dùng máy Windows và đã cài OfficeCLI thì giữ nguyên quy trình OfficeCLI trong skill.
  2. Nếu làm việc ngay trong Muse (Linux), dùng phương án thay thế đã kiểm chứng ngày 01/12/2026: DOCX bằng `python-docx` 1.1.0, XLSX bằng `openpyxl` 3.1.2, PPTX bằng `python-pptx` 1.0.2, PDF bằng PyMuPDF + `pdftotext`/`pdftoppm` (Poppler) + LibreOffice, linter NĐ 30 bằng `scripts/vietnamese_office_linter.py` (`--mode nd30`), bóc tách PDF bằng `boc-tach-pdf/scripts/extract.py --mode fast/smart/faithful`; tuân thủ `standards/nd30.md`, `standards/micro_typography_vn.md` và mẫu trong `templates/`. `check_deps.py` của boc-tach-pdf đã báo đủ core dependencies (chỉ thiếu `opencv-python` tùy chọn cho deskew/denoise).
  3. Luôn nói rõ với user là đang dùng phương án nào (OfficeCLI hay phương án thay thế), không được ghi “đã chạy officecli” khi thực ra chưa chạy.
- **QA thay thế trên Linux (vì `officecli watch/validate/view issues/screenshot` không chạy được):** chuyển DOCX sang PDF bằng LibreOffice (`soffice --headless --convert-to pdf`) rồi xem lại bằng mắt từng trang; chạy `scripts/vietnamese_office_linter.py <file.docx> --mode nd30` trước khi giao file Word hành chính; kiểm tra em dash `—` bằng tìm chuỗi trong `python-docx` thay cho `officecli set ... --find`. Lưu ý: đường dẫn linter trong `standards/micro_typography_vn.md` bản gốc ghi sai thành `scripts/auditor/vietnamese_office_linter.py` — đường dẫn đúng ở bản Muse này là `scripts/vietnamese_office_linter.py`; còn `scripts/auditor/recalc.py` chưa có trong skill nên không dùng được, kiểm tra công thức Excel bằng `openpyxl` thay thế.
- **Quy tắc Dual-Track (bản mới đã sửa):** Văn bản hành chính đã rõ loại thì mặc định Track 1 (NĐ 30), không hỏi lại; chỉ hỏi [1]/[2]/[3] khi tạo tài liệu mới từ đầu hoặc chưa rõ phong cách. Track 1 cấm màu sắc/Brand Kit.
- **Đường dẫn đã sửa:** Các link gốc dạng `file:///d:/Antigravity/xlvp/...` đã đổi thành đường dẫn tương đối trong repo này, để Muse đọc được.

# Xử lý Văn phòng - OfficeCLI Edition

Skill xử lý toàn diện file văn phòng (DOCX, XLSX, PPTX) bằng **OfficeCLI** - CLI chuyên dụng cho AI Agent. Single binary, không cần cài Office, không dependency.

> **Khác biệt với skill `xu-ly-van-phong` gốc:** Skill gốc dùng Python (Extractor) + Node.js (Generator). Skill này thay toàn bộ bằng `officecli` CLI thuần - nhanh hơn, ít lỗi hơn, có preview HTML real-time.

---

## 0. Cài đặt OfficeCLI (chạy một lần)

### Lựa chọn A: Cài đặt trực tuyến (Khuyến nghị)
```powershell
# Windows (PowerShell)
irm https://d.officecli.ai/install.ps1 | iex
```

### Lựa chọn B: Cài đặt ngoại tuyến (Fallback - Đã tích hợp sẵn trong Skill)
Trong trường hợp mạng bị lỗi hoặc không tải được binary từ GitHub:
```powershell
# Chạy script PowerShell sau để copy binary từ thư mục tài nguyên của Skill vào system path:
$dest = "$env:USERPROFILE\.officecli\bin"
New-Item -ItemType Directory -Path $dest -Force | Out-Null
Copy-Item -Path ".\resources\bin\officecli.exe" -Destination "$dest\officecli.exe" -Force
[Environment]::SetEnvironmentVariable("Path", "$dest;" + [Environment]::GetEnvironmentVariable("Path", "User"), "User")
$env:Path = "$dest;$env:Path"
```

Xác nhận: `officecli --version`. Nếu chưa nhận, mở terminal mới hoặc chỉ định đường dẫn trực tiếp: `& "$env:USERPROFILE\.officecli\bin\officecli.exe" --version`.

---

## 1. Nguyên lý Hoạt động

Mọi tài liệu đi qua hệ thống phân tách rõ **Tầng Đọc** và **Tầng Ghi**. Không sửa trực tiếp file xấu - bóc tách Data rồi sinh file mới.

### Chiều Đọc & Bóc tách

| Nghiệp vụ | Lệnh OfficeCLI |
|---|---|
| Xem cấu trúc tài liệu | `officecli view <file> outline` |
| Thống kê (trang, từ, shapes) | `officecli view <file> stats` |
| Trích text thuần | `officecli view <file> text` |
| Phát hiện lỗi format | `officecli view <file> issues` |
| Lấy thuộc tính element | `officecli get <file> <path> --depth N --json` |
| Truy vấn CSS-like | `officecli query <file> '<selector>'` |
| Bóc toàn bộ (round-trip) | `officecli dump <file> [<path>]` → JSON batch |
| Validate schema | `officecli validate <file>` |
| Bóc theme/brand | `officecli get <file> / --json` → đọc theme colors |

### Chiều Ghi & Tái tạo

| Nghiệp vụ | Lệnh OfficeCLI |
|---|---|
| Tạo file trống | `officecli create <file>` |
| Thêm element | `officecli add <file> <parent> --type <type> [--prop ...]` |
| Sửa thuộc tính | `officecli set <file> <path> --prop key=value` |
| Tìm & thay text | `officecli set <file> / --find X --replace Y` |
| Di chuyển/hoán đổi | `officecli move/swap <file> ...` |
| Xóa element | `officecli remove <file> '<path>'` |
| Clone element | `officecli add <file> / --from '<path>'` |
| Batch nhiều lệnh | `officecli batch <file> --commands '[...]' --json` |
| Set document props | `officecli set <file> / --prop docDefaults.font=Arial` |
| Raw XML (L3) | `officecli raw-set <file> <part> --xpath "..." --action replace --xml '...'` |

### QA Loop - Kiểm tra Trước khi Giao

```powershell
# 1. Preview HTML real-time
officecli watch <file>                    # Mở http://localhost:26315

# 2. Kiểm tra lỗi tự động
officecli view <file> issues              # format | content | structure
officecli validate <file>                 # Schema validation

# 3. Screenshot kiểm tra visual
officecli view <file> screenshot -o preview.png

# 4. Save và close
officecli close <file>
```

---

## 2. Đường ray Đôi (Dual-Track) & Agent Workflow

**Quy tắc chọn luồng mặc định:**
- **Văn bản hành chính đã rõ loại** (Công văn, Quyết định, Tờ trình, Thông báo, Báo cáo hành chính, Biên bản...): **Mặc định chạy luôn Track 1 (NĐ 30)**, KHÔNG hỏi lại người dùng chọn `[1]/[2]/[3]`.
- **Tạo tài liệu mới từ đầu** (slide, đề xuất kinh doanh, báo cáo doanh nghiệp...) hoặc khi **chưa rõ người dùng muốn phong cách nào**: Hỏi người dùng chọn 1 trong 3 tùy chọn bên dưới trước khi tạo file.

| Lựa chọn | Luồng Thực thi | Ứng dụng | Kỹ thuật OfficeCLI |
|:---:|---|---|---|
| **[1]** | **Chuẩn Hành chính Quốc gia (NĐ 30)** | Công văn, Tờ trình, Quyết định nhà nước | **Đen/Trắng tuyệt đối.** Cấm Brand Kit. `--prop font="Times New Roman"`, lề chuẩn (Trái 3cm, Phải 1.5cm, Trên/Dưới 2cm). Theo file chuẩn nội bộ `standards/nd30.md` |
| **[2]** | **Chuẩn Thẩm mỹ Hiện đại (Doanh nghiệp)** | Đề xuất, Pitch Deck, Báo cáo nội bộ | **Kích hoạt Brand Kit.** Dùng theme colors (`accent1..accent6`), bảng zebra, callout box. Load sub-skill phù hợp |
| **[3]** | **Đọc & Bóc tách (chỉ phân tích)** | Cào file mẫu lấy format | Chỉ chạy `view`, `get`, `query`, `dump`. Xuất báo cáo thông số |

### Nhánh đặc biệt: User chỉ đưa CONTENT (file MD, text) - không có file mẫu

Quy trình 3 bước:

1. **Phân tích content** → lập Kế hoạch Thiết kế (chia slide/sheet/heading, bảng nào thành chart, số nào thành callout) và trình user duyệt.
2. **Chốt Brand Kit** → đề xuất 2-3 palette (dùng theme colors `accent1..accent6` của officecli), hoặc nhận màu/logo user cung cấp.
3. **Generate + QA loop** → `officecli create` → `add/set` → `view issues` → fix → `close`.

---

## 3. Kiến trúc Vật lý của Skill

### Tầng 1: Tài liệu Hướng dẫn (`references/`)

| Thư mục | Nội dung | Khi nào đọc |
|---|---|---|
| `references/officecli-command-guide.md` | **Hướng dẫn lệnh tổng hợp** - cú pháp, ví dụ, pitfalls | Đọc khi cần tra cứu cú pháp cụ thể |
| `references/schemas/docx/` | 44 file JSON schema cho Word | Đọc file cụ thể khi cần biết properties chi tiết (VD: `paragraph.json`) |
| `references/schemas/pptx/` | 34 file JSON schema cho PowerPoint | Tương tự |
| `references/schemas/xlsx/` | 41 file JSON schema cho Excel | Tương tự |

### Tầng 2: Sub-Skills Chuyên biệt (`references/skills/`)

Agent **PHẢI** chọn đúng sub-skill dựa trên nghiệp vụ và đọc SKILL.md tương ứng trước khi bắt tay vào làm:

| Nghiệp vụ | Sub-skill cần đọc | Dung lượng |
|---|---|---|
| Word - báo cáo, thư, đề xuất | `references/skills/officecli-docx/SKILL.md` | 43 KB |
| Word - luận văn, bài báo khoa học | `references/skills/officecli-academic-paper/SKILL.md` | 45 KB |
| Word - form fields | `references/skills/officecli-word-form/SKILL.md` | 46 KB |
| PowerPoint - slide thông thường | `references/skills/officecli-pptx/SKILL.md` | 44 KB |
| PowerPoint - pitch deck gọi vốn | `references/skills/officecli-pitch-deck/SKILL.md` | 66 KB |
| PowerPoint - Morph animation | `references/skills/morph-ppt/SKILL.md` | 48 KB |
| PowerPoint - 3D Morph | `references/skills/morph-ppt-3d/SKILL.md` | (trong morph-ppt-3d/) |
| Excel - bảng tính chung | `references/skills/officecli-xlsx/SKILL.md` | 35 KB |
| Excel - mô hình tài chính | `references/skills/officecli-financial-model/SKILL.md` | 48 KB |
| Excel - dashboard KPI | `references/skills/officecli-data-dashboard/SKILL.md` | 29 KB |

> **Quy tắc chọn sub-skill:** Chọn sub-skill **chuyên biệt nhất** khớp nghiệp vụ. Nếu không khớp, dùng mặc định format (docx/pptx/xlsx). Mỗi artifact chỉ load **một** sub-skill, không xếp chồng.

### Tầng 3: Tiêu chuẩn & Templates

Tài nguyên tiêu chuẩn và mẫu được tích hợp sẵn:
- NĐ 30: Xem [standards/nd30.md](standards/nd30.md)
- Brand Kits: Xem thư mục [standards/brand_kits/](standards/brand_kits/)
- Templates hành chính: Xem thư mục [templates/](templates/)

### Tầng 4: Examples

- `examples/README.md` - Mô tả các file mẫu tạo bằng OfficeCLI (tham khảo cấu trúc lệnh)

---

## 4. Resident Mode - Hiệu suất

OfficeCLI tự khởi động resident process khi truy cập file đầu tiên. Để tối ưu:

```powershell
# Mở phiên dài (12 phút idle timeout)
officecli open report.docx

# Thao tác liên tục - không cần save giữa chừng
officecli set report.docx ...
officecli add report.docx ...
officecli get report.docx ...         # Luôn thấy edit mới nhất

# Save khi cần đưa file cho tool khác đọc
officecli save report.docx            # Flush, giữ resident

# Hoặc đóng hoàn toàn
officecli close report.docx           # Flush + giải phóng
```

> **Quan trọng:** Chỉ cần `save`/`close` khi chuyển file sang tool khác (viewer, upload, email). Các lệnh officecli nội bộ (`get`/`query`/`view`) luôn đọc dữ liệu mới nhất từ memory.

---

## 5. Nguyên tắc Tuân thủ Tuyệt đối

1. **CHỌN LUỒNG THÔNG MINH:** Văn bản hành chính (Công văn, Quyết định, Tờ trình...) mặc định chạy Track 1 (NĐ 30), không hỏi thừa. Chỉ dùng Bảng 3 Lựa chọn khi tạo tài liệu mới từ đầu hoặc chưa rõ phong cách.
2. **TRACK 1 CẤM MÀU SẮC:** Track 1 → nghiêm cấm theme colors, callout, font nghệ thuật. Tuân thủ tuyệt đối NĐ 30. Không trộn format NĐ 30 với format doanh nghiệp.
3. **TRACK 2 PHẢI DÙNG OFFICECLI:** User chọn [2] → dùng `officecli` cho mọi thao tác. Load sub-skill phù hợp từ `references/skills/`.
4. **HELP TRƯỚC KHI ĐOÁN:** Khi không chắc property name hay value format → chạy `officecli help <format> <element>` thay vì đoán. Một lệnh help tốt hơn 3 lần retry.
5. **SƠ ĐỒ PHẢI SỐNG:** Cấm copy chart/diagram cũ bằng ảnh. Bóc Data (`dump`) rồi tái tạo bằng `add --type chart/diagram`.
6. **EXCEL PHẢI SỐNG:** Mọi ô tính toán dùng Live Formula, không hardcode kết quả.
7. **QA TRƯỚC KHI GIAO:** Chạy `validate` + `view issues` ít nhất 1 vòng. Dùng `view html` hoặc `watch` để kiểm tra visual.
8. **RÀ NĐ 30 TRƯỚC KHI GỬI WORD (Quy tắc 30/11):** Trước khi giao file Word hành chính, luôn rà lại: khổ A4, lề chuẩn (Trái 30mm, Phải 15-20mm, Trên/Dưới 20mm — **giữ nguyên lề riêng của từng section** như trang ngang/phụ lục), phông Times New Roman, quốc hiệu/tiêu ngữ, nơi nhận, khối chữ ký.
9. **KHÔNG COPY CHỮ KÝ / CON DẤU TỪ PDF ĐÃ KÝ:** Tuyệt đối không cắt/dán ảnh chữ ký tay, con dấu đỏ, hoặc chữ ký số từ PDF đã ký sang file Word.
10. **CHUẨN HÓA UNICODE NFC & KIỂM TRA PHÉP TÍNH BẢNG:** Chuẩn hóa toàn bộ văn bản tiếng Việt sang Unicode dựng sẵn (`NFC`, tránh lỗi tách dấu tổ hợp) và rà soát lại mọi phép tính trong bảng (tổng cộng, tỷ lệ %, thành tiền) trước khi xuất bản.
11. **CONTENT-ONLY PHẢI QUA PHÂN TÍCH:** User chỉ đưa MD/text → bắt buộc phân tích content (chia section, map sang element type) trước khi generate. Cấm nhồi 100% văn xuôi vào Excel/Slide.
12. **DOCX PHẢI THEO KHUNG MẶC ĐỊNH:** Body justify + first-line indent 1.25cm + spacing 3pt/3pt + line atLeast 1.3 lần cỡ chữ; bullet dấu gạch `-`, không dùng `•`. Bảng full khổ nội dung. Brand Kit (Track 2) chỉ đắp lớp màu lên khung, không thay đổi thông số khung.
13. **KHỬ DẤU VẾT AI TRONG DẤU CÂU:** Cấm em dash `—` (thay ` - ` hoặc từ nối), cấm dấu hai chấm trong tiêu đề, cấm Oxford comma `, và`. Sau generate phải kiểm tra bằng `officecli set <file> / --find "—"` (phải 0 kết quả).

---

## 6. Workflow Tham chiếu Nhanh

### Tạo Word mới (Track 2 - Thẩm mỹ)

```powershell
# 1. Tạo file + set document defaults
officecli create report.docx
officecli set report.docx / --prop docDefaults.font=Arial --prop docDefaults.fontSize=11pt

# 2. Thêm nội dung
officecli add report.docx /body --type paragraph --prop text="Báo cáo Quý 4" --prop style=Heading1
officecli add report.docx /body --type paragraph --prop text="Doanh thu tăng 25% so với cùng kỳ."

# 3. Thêm bảng
officecli add report.docx /body --type table --prop rows=3 --prop cols=4

# 4. QA
officecli view report.docx issues
officecli validate report.docx
officecli close report.docx
```

### Tạo Slide mới (Track 2)

```powershell
# 1. Tạo + thêm slide
officecli create deck.pptx
officecli add deck.pptx / --type slide --prop title="Q4 Report" --prop background=1A1A2E

# 2. Thêm shape
officecli add deck.pptx '/slide[1]' --type shape --prop text="Revenue grew 25%" --prop x=2cm --prop y=5cm --prop font=Arial --prop size=24 --prop color=FFFFFF

# 3. Thêm chart
officecli add deck.pptx '/slide[1]' --type chart --prop chartType=bar --prop title="Revenue"

# 4. Preview real-time
officecli watch deck.pptx
```

### Tạo Excel mới (Track 2)

```powershell
# 1. Tạo + đổ data
officecli create data.xlsx
officecli set data.xlsx /Sheet1/A1 --prop value="Tên" --prop bold=true
officecli set data.xlsx /Sheet1/B1 --prop value="Doanh thu" --prop bold=true
officecli set data.xlsx /Sheet1/A2 --prop value="Sản phẩm A"
officecli set data.xlsx /Sheet1/B2 --prop value=15000000

# 2. Thêm formula
officecli set data.xlsx /Sheet1/B10 --prop value="=SUM(B2:B9)"

# 3. Thêm chart
officecli add data.xlsx /Sheet1 --type chart --prop chartType=bar --prop source="Sheet1!A1:B9"

# 4. QA
officecli validate data.xlsx
officecli close data.xlsx
```

### Bóc tách file có sẵn (Track 3)

```powershell
# Xem cấu trúc
officecli view existing.docx outline
officecli view existing.docx stats

# Lấy chi tiết element
officecli get existing.docx '/body/p[1]' --depth 2 --json

# Dump toàn bộ (có thể replay bằng batch)
officecli dump existing.docx > backup.json

# Tìm element cụ thể
officecli query existing.docx 'paragraph[style=Heading1]'
officecli query existing.docx 'run[font!=Arial]'
```

---

## Tác giả

**Nguyễn Duy Tùng**
Tư vấn xây dựng Song sinh số Doanh nghiệp (EDT) & Lực lượng Lao động AI (AI Workforce)
Liên hệ: 0904.004.920

Dựa trên [OfficeCLI](https://github.com/iOfficeAI/OfficeCLI) - Apache 2.0 License

---

## 4. Lưu ý & Hạn chế Kỹ thuật của Engine OOXML

Gói skill này đóng vai trò giao tiếp và điều khiển, không thay đổi engine xử lý OOXML cốt lõi của OfficeCLI. Vì vậy, các giới hạn sau vẫn áp dụng:
- **Ngôn ngữ từ phải sang trái (RTL):** Chưa hỗ trợ hoàn hảo hoặc có thể gặp lỗi hiển thị bố cục với các ngôn ngữ RTL.
- **Tiếng Việt có dấu:** Cần lưu ý khi sử dụng các font chữ không hỗ trợ Unicode đầy đủ hoặc các ký tự tiếng Việt đặc biệt. Hãy luôn thực hiện QA (chạy `officecli view <file> screenshot` hoặc `officecli watch <file>`) để kiểm tra hiển thị visual trước khi xuất bản.
- **Đồng bộ phiên bản:** Khi OfficeCLI gốc phát hành phiên bản mới, cần cập nhật song song file binary trong `resources/bin/officecli.exe` và schemas trong `references/schemas` để tránh lỗi lệch cấu trúc schema khi validate.
