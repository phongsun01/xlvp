---
name: xu-ly-van-phong
description: TẠO, SỬA VÀ KIỂM ĐỊNH FILE VĂN PHÒNG CHUẨN VIỆT NAM theo kiến trúc module hóa ba giai đoạn. Hỗ trợ Word thể thức NĐ 30 và bảng P95, Excel công thức DAG và freeze panes, PowerPoint Bento grid và kiểm định va chạm AABB. Kích hoạt khi user đề cập 'xử lý văn phòng', 'tạo file word', 'soạn thảo công văn', 'lập bảng excel', 'làm slide pptx', 'kiểm định style gate'; yêu cầu 'xuất báo cáo docx', 'tính toán tài chính xlsx', 'thiết kế presentation'; nói 'định dạng văn bản', 'tối ưu bảng biểu'. KHÔNG DÙNG cho viết nội dung bài viết dài (→ viet-chuyen-nghiep), lập trình ứng dụng phần mềm (→ lap-trinh-ung-dung), nén và cắt file pdf chuyên sâu (→ nen-cat-pdf). Dùng cho MỌI yêu cầu tạo mới, chuẩn hóa thể thức hoặc kiểm định tài liệu văn phòng kể cả khi user chỉ gửi file thô và nói 'chỉnh lại file này cho đẹp'.
---

# Kỹ Năng Tổng Chỉ Huy Xử Lý Văn Phòng (Office Master Coordinator)

> **VỊ THẾ & TRIẾT LÝ VẬN HÀNH:**  
> `SKILL.md` đóng vai trò là **Tổng Điều Phối Viên Trưởng (Master Coordinator)** nắm giữ **Quy Trình Gốc (Root Workflow Pipeline)** và khung tư duy chiến lược.  
> `SKILL.md` không can thiệp vào các API OpenXML hay chi tiết thuật toán của các module con, mà ủy quyền toàn diện cho các **Nhân Sự Số Chuyên Môn (Specialist Subskills)** trong thư mục `references/`, vận dụng kho hồ sơ mẫu Few-shot, và giám sát chu trình **PDCA Kép (Dual-Verification PDCA)** kết hợp giữa **Kiểm Định Luỹ Tiến Từng Tầng (Continuous Staged Audit theo Priority Inversion)**, Kiểm định Đo lường Office COM thật (Code Audit 100/100) và Kiểm tra Thị giác bằng mắt (Visual Inspection qua PDF/PNG) trước khi bàn giao.

---

## 1. ĐỘI NGŨ NHÂN SỰ SỐ CHUYÊN MÔN (SPECIALIST SUBSKILLS)

Toàn bộ tri thức nghiệp vụ, quy chuẩn kỹ thuật, danh mục module mã nguồn và hồ sơ mẫu được đóng gói độc lập trong thư mục `references/`:

| Nhân Sự Số Chuyên Môn | File Điều Phối (Subskill) | Thẩm Quyền & Lĩnh Vực Chuyên Sâu |
| :--- | :--- | :--- |
| **Kỹ Sư Trưởng Văn Bản DOCX** | [references/docx_standard.md](references/docx_standard.md) | Dòng chảy tuyến tính (Data-First), bảng P95 khít lề in A4 8.900 dxa, thể thức hành chính NĐ 30, vi typography tiếng Việt, công thức Microsoft OMML. |
| **Kỹ Sư Trưởng Bảng Tính XLSX** | [references/xlsx_standard.md](references/xlsx_standard.md) | Mô hình quan hệ 2D (Logic-First), đồ thị DAG động, tham số hóa linh hoạt, thân bảng atomic không merge, Freeze Panes, chiều cao hàng công thái học. |
| **Giám Đốc Nghệ Thuật PPTX** | [references/pptx_standard.md](references/pptx_standard.md) | Khung vẽ hình học (Layout-First), Bento Grid 16:9, Whitespace >= 35%, định luật 140 từ, nhịp điệu trình chiếu (Storyline Pacing), 11 bộ Brand Kits. |
| **Trưởng Ban Kiểm Định STYLE GATE** | [references/style_gate_audit.md](references/style_gate_audit.md) | Đo kiểm định lượng bằng Office COM thật, Ma trận Staged Audit luỹ tiến từng tầng, Self-Healing Loop tự sửa code, và Visual Gate qua PDF/PNG. |

---

## 2. NGUYÊN LÝ BỘ BA BẤT BIẾN & QUY LUẬT PRIORITY INVERSION

Mọi tài liệu xử lý qua hệ thống đều phải tuân thủ 2 nguyên tắc kiến trúc nền tảng:

### 2.1. Phân Lập Ba Trụ Cột Độc Lập (Data, Style, Logic)
Trước khi tạo sinh, Agent phân rã yêu cầu thành 3 lớp riêng biệt:
- **Lớp Data:** Dữ liệu ngữ nghĩa thuần túy (văn bản thô, trích dẫn, bảng số liệu thô, nhãn mục). Cấm rách số/đơn vị (`\u00a0`), sạch escape sequences rác.
- **Lớp Style:** Bố cục và thẩm mỹ hiển thị (lề trang in, hệ thống lưới, bảng màu, typography, khoảng thở). Độc lập với giá trị dữ liệu và công thức.
- **Lớp Logic:** Cấu trúc phân cấp, quan hệ phụ thuộc và nhịp điệu vận hành (công thức sống DAG, liên kết chéo, thứ bậc đề mục, nhịp điệu trình chiếu Storyline Pacing).

### 2.2. Quy Luật Tráo Đổi Ưu Tiên (Priority Inversion)
Thứ tự tạo sinh và kiểm định được quyết định bởi đặc thù phương tiện biểu đạt:
- **DOCX (`DATA ➔ STYLE ➔ LOGIC`):** Data-First. Bảo toàn 100% câu chữ, văn bản tự dãn trang. Chi tiết tại [references/docx_standard.md](references/docx_standard.md).
- **XLSX (`LOGIC ➔ DATA ➔ STYLE`):** Logic-First. Bảng tham số và DAG công thức sống là cốt tử. Chi tiết tại [references/xlsx_standard.md](references/xlsx_standard.md).
- **PPTX (`STYLE ➔ DATA ➔ LOGIC`):** Layout-First. Khóa khung vẽ hình học 16:9 và khoảng thở trước khi nạp thông điệp. Chi tiết tại [references/pptx_standard.md](references/pptx_standard.md).

---

## 3. QUY TRÌNH PHỐI HỢP THEO CHU TRÌNH PDCA KÉP

Quy trình gốc gồm 4 pha khép kín, kết hợp giữa kiểm định in-flight từng tầng và kiểm định thị giác:

```
              [ PLAN ]
     Bóc tách Data, Style, Logic
     Kế thừa hồ sơ mẫu Few-shot (examples/)
     Lập Generator Script (Python)
                 │
                 ▼
               [ DO ]
     Thực thi tạo sinh luỹ tiến từng tầng:
     • Stage 1 Generation ➔ Staged Audit 1
     • Stage 2 Generation ➔ Staged Audit 2
     • Stage 3 Generation ➔ Staged Audit 3
     Sinh file nhị phân OpenXML hoàn tất
                 │
                 ▼
              [ CHECK ]
     Chạy Master Style Gate (19 modules)
     Đo kiểm Office COM thật (Delta = 0.00%)
                 │
       ┌─────────┴─────────┐
    [FAIL]               [PASS]
       │                   │
       ▼                   ▼
  [ ACT 1: Code Fix ]   [ ACT 2: Visual Gate ]
  Phân lập lỗi tầng nào? Chuyển đổi file sang PDF
  Tự sửa Generator      Render từng trang/slide sang PNG
  Script & lặp lại DO   Agent trực tiếp quan sát bằng view_file
                           │
                           ├───────────────┐
                     [Lỗi thị giác]   [Chuẩn đẹp 100%]
                           │               │
                           ▼               ▼
                      Sửa script    BÀN GIAO THÀNH PHẨM
                      Layout/Style  CHO NGƯỜI DÙNG
```

### Pha 1: Plan (Lập Kế Hoạch & Soạn Thảo Script)
1. Bóc tách yêu cầu thành 3 lớp Data - Style - Logic.
2. Tra cứu kho 9 hồ sơ mẫu trong `examples/` (được định tuyến tại các Subskill chuyên môn) để kế thừa bộ khung cấu trúc, style tokens và ma trận công thức.
3. Soạn script tạo sinh Python độc lập, tích hợp các chốt chặn kiểm định luỹ tiến.

### Pha 2: Do (Thực Thi Luỹ Tiến & Continuous Staged Audit)
Agent kích hoạt kiểm định ngay sau mỗi tầng theo đúng thứ tự Priority Inversion, dập tắt lỗi ngay tại nguồn:
- **DOCX:** Nạp Data ➔ Audit Data ngay (`\u00a0`) | Phủ Style ➔ Audit Style ngay (P95, cantSplit) | Gài Logic ➔ Audit Logic ngay (TOC).
- **XLSX:** Dựng Logic ➔ Audit Logic ngay (Sanitizer, DAG, Freeze Panes) | Đổ Data ➔ Audit Data ngay (Atomic cells) | Dựng Style ➔ Audit Style ngay (Auto-fit row, Safe ColWidth).
- **PPTX:** Khóa Style ➔ Audit Style ngay (Whitespace >= 35%, Gap) | Nạp Data ➔ Audit Data ngay (Word count <= 140, Action Title) | Phối Logic ➔ Audit Logic ngay (Storyline Pacing, Z-order).  
*Quy chuẩn kỹ thuật và mã lỗi từng tầng xem chi tiết tại [references/style_gate_audit.md](references/style_gate_audit.md).*

### Pha 3: Check (Đo Kiểm Thuật Toán Bằng Office COM Thật)
1. Kích hoạt Master Runner kiểm định tổng thể: `python scripts/auditor/style_gate.py <file>`.
2. Đối soát sai số toán học qua Excel COM thật: Yêu cầu Recalculate Delta = **0.00%**.

### Pha 4: Act (Chu Trình Kép: Self-Healing & Visual Gate)
- **Nhánh Fail Code Audit:** Đọc báo cáo JSON từ Style Gate. Xác định tầng phát sinh lỗi, tự sửa script tạo sinh (Self-Healing Loop tối đa 3 vòng) và quay lại pha DO.
- **Nhánh Pass Code Audit (100/100 Điểm):** **BẮT BUỘC KÍCH HOẠT VISUAL GATE.**
  1. Chuyển đổi tài liệu sang PDF qua Microsoft Office COM thật.
  2. Xuất các trang văn bản / slide thành file ảnh PNG (300 DPI cho DOCX/XLSX, 150 DPI cho PPTX).
  3. **Agent trực tiếp gọi công cụ `view_file` để soi ảnh render bằng mắt:** Soát lỗi ngắt trang (Orphan Heading), cắt cụt chữ (Text Clipping), tràn mép hoặc mất cân đối nhịp điệu slide.
  4. Nếu phát hiện lỗi thị giác: Tinh chỉnh lại script tạo sinh cho đến khi hình ảnh hiển thị hoàn hảo.

---

## 4. DEFINITION OF DONE (TIÊU CHUẨN NGHIỆM THU TỐI THƯỢNG)

Một tài liệu văn phòng chỉ được bàn giao khi thỏa mãn đủ các tiêu chí tối cao sau:
1. Đã vượt qua toàn bộ các cổng kiểm định luỹ tiến **Staged Audit** từng tầng trong quá trình tạo sinh.
2. Đạt **100/100 điểm tuyệt đối** qua Động cơ Kiểm định [scripts/auditor/style_gate.py](scripts/auditor/style_gate.py) và Recalculate Delta = 0.00%.
3. Thỏa mãn 100% tiêu chuẩn chuyên môn của từng định dạng được quy định tại các file `references/`.
4. Thống nhất số liệu đối soát chéo 100% giữa các định dạng trong cùng gói hồ sơ.
5. **Đã render PDF -> Image PNG và kiểm tra thị giác (Visual Inspection) bằng `view_file` xác nhận không có bất kỳ lỗi hiển thị thực tế nào.**
6. Đạt chuẩn cấu trúc vận hành & bàn giao qua [scripts/auditor/audit_delivery_package.py](scripts/auditor/audit_delivery_package.py) (File sản phẩm chính nằm ở Thư mục vận hành ngoài Thư mục bàn giao; toàn bộ script/log/pdf/preview đóng gói trong thư mục bàn giao con).

---

## Khi nào kích hoạt

- Soạn thảo hoặc chuẩn hóa văn bản hành chính Nhà nước theo Nghị định 30/2020/NĐ-CP.
- Xây dựng bảng dự toán, bảng báo giá, kế hoạch ngân sách, mô hình tài chính động với công thức DAG và biểu đồ Gantt WBS.
- Thiết kế bài trình chiếu PowerPoint chuyên nghiệp, Pitch Deck gọi vốn hoặc Board Deck điều hành cấp cao.
- Chuyển đổi liên định dạng giữa Markdown, DOCX, XLSX, PPTX và xuất bản PDF công nghiệp.
- Kiểm định tự động chất lượng và sửa lỗi định dạng văn phòng bằng công cụ Style Gate.
