# Sổ Tay Kỹ Thuật PPTX: Khung Vẽ Hình Học & Trực Quan Hóa Điều Hành

Tài liệu này xác lập quy chuẩn kỹ thuật toàn diện cho động cơ sinh bài trình chiếu PowerPoint (PPTX) chuẩn điều hành cấp cao, Pitch Deck gọi vốn và thẩm mỹ công nghiệp, vận hành dưới sự điều phối của Master Coordinator (`SKILL.md`).

---

## 1. NGUYÊN LÝ CỐT TỬ: LAYOUT-FIRST & BẢN THỂ HỌC BA CHIỀU (PPTX ONTOLOGY)

- **Thứ tự ưu tiên bất biến:** `STYLE ➔ DATA ➔ LOGIC` (Layout-First).  
  Trong không gian cố định 16:9 (13.333 x 7.5 inches), bố cục thị giác và khoảng thở quyết định sự chú ý của người xem.
- **Phân định bản thể học 3 chiều độc lập:**
  - **Lớp Style (Khung vẽ hình học, Hệ thống lưới & Brand Kit):**
    + Khung vẽ hình học chuẩn 16:9 (13.333 x 7.5 inches).
    + Hệ thống lưới Bento Grid 12 cột (phân bổ thẻ card container, khoảng cách Gap an toàn >= 0.2 inch / 15pt).
    + Brand Kit nhận diện thương hiệu (Bảng màu Primary, Secondary, Accent, Neutral Dark, Neutral Light; Typography Header font, Body font).
    + Khoảng thở thị giác tối thượng (Whitespace ratio >= 35.0%).
    + Cỡ chữ sàn công thái học (Floor font size >= 11pt, không bao giờ nhỏ hơn để bảo đảm đọc rõ từ xa).
    + Bộ lọc Lacuna: Triệt tiêu bóng đổ lòe loẹt, góc bo tùy tiện, hiệu ứng 3D thô thiển; bảo đảm tương phản WCAG 2.1 AAA.
  - **Lớp Data (Thông điệp điều hành chắt lọc & Chỉ số cốt lõi):**
    + Action Title 1 dòng khẳng định kết luận hoặc quyết sách chiến lược (<= 65 ký tự).
    + Subtitle giải thích ngữ cảnh phụ (1 dòng, 12-13pt).
    + Nội dung gạch đầu dòng cô đọng theo định luật 140 từ (Executive distillation: 80 - 140 từ/slide).
    + Các con số KPI ấn tượng (Big Numbers / Metrics: ví dụ "45%", "2.5 TỶ", "3 TUẦN").
    + Nhãn điều hướng danh mục (Category tracker: ví dụ "TÀI CHÍNH QUÝ III", "CHIẾN LƯỢC GO-TO-MARKET").
    + Chống từ mồ côi: Dòng cuối cùng không có từ <= 5 ký tự đứng lẻ loi.
  - **Lớp Logic (Nhịp điệu trình chiếu, Luồng thị giác & Cấu trúc phân tầng):**
    + **Nhịp điệu trình chiếu (Storyline Pacing & Presentation Rhythm):** Sắp xếp chuỗi slide có nhịp thở co dãn tự nhiên:
      * *Slide Nhịp Chậm / Định vị (Hook / Context):* Bố cục thoáng, chỉ 1 thông điệp lớn và hình ảnh ẩn dụ để người nghe tập trung suy ngẫm.
      * *Slide Nhịp Dày / Bằng chứng (Evidence / Data Density):* Bento grid 3-4 card phân tích đa chiều số liệu thực trạng, biểu đồ phương sai để thuyết phục bằng chứng cứ.
      * *Slide Nhịp Đột Phá / Giải pháp (Pivot / Solution):* Sơ đồ luồng phân nhánh rõ ràng, 3 trụ cột giải pháp nổi bật.
      * *Slide Nhịp Hành động / Quyết nghị (Call-to-Action / Next Steps):* Bảng tiến độ mốc son (Milestones), bảng phân bổ trách nhiệm rõ ràng, dứt khoát.
    + **Luồng dẫn dắt thị giác (Visual Hierarchy):** Thiết kế hướng mắt người xem di chuyển theo luồng tự nhiên (Z-pattern cho slide so sánh ngang, F-pattern cho slide danh mục phân cấp).
    + **Phân tầng lớp không gian Z-order:** Canvas nền ➔ Bento Card Container ➔ Media/Charts ➔ Text Box/KPI.
    + **Định tuyến đường nối thông minh (Connector Routing):** Các mũi tên liên kết tiến trình không cắt đè lên văn bản hay viền card.

---

## 2. QUY TRÌNH CONTINUOUS STAGED AUDIT (KIỂM ĐỊNH LUỸ TIẾN TỪNG TẦNG)

Trong quá trình tạo sinh bài trình chiếu PPTX, Agent kích hoạt kiểm định ngay sau mỗi tầng trước khi bước tiếp:

```
[Stage 1: Khóa Style] ──► Audit Style ngay (Lưới 12 cột, Whitespace >= 35%, Gap, Lacuna) ──► Pass mới sang Stage 2
           │
[Stage 2: Nạp Data]    ──► Audit Data ngay (Word count <= 140, Action Title, No orphans) ──► Pass mới sang Stage 3
           │
[Stage 3: Phối Logic]  ──► Audit Logic ngay (Storyline Pacing xen kẽ, Visual flow, Z-order) ──► Pass sang Master Gate
```

1. **Staged Audit 1 (Style Audit):**
   - Chạy [audit_pptx_micro_typography.py](../scripts/auditor/pptx/audit_pptx_micro_typography.py): Xác nhận khoảng thở Whitespace đạt >= 35.0%.
   - Chạy [audit_pptx_aabb_collision.py](../scripts/auditor/pptx/audit_pptx_aabb_collision.py): Kiểm tra khoảng cách giữa các card container (Gap >= 0.2 inch), không có card nào đè lên card khác.
   - Chạy [audit_pptx_lacuna_filter.py](../scripts/auditor/pptx/audit_pptx_lacuna_filter.py): Bộ lọc loại bỏ hoàn toàn hiệu ứng bóng đổ và góc bo rác.
2. **Staged Audit 2 (Data Audit):**
   - Chạy [pptx_density_analyzer.py](../scripts/parsers/pptx/pptx_density_analyzer.py): Đo mật độ từ ngữ, bảo đảm <= 140 từ/slide (chống slideument).
   - Kiểm tra Action Title nằm trọn trên 1 dòng duy nhất và độ dài <= 65 ký tự.
   - Quét kiểm tra từ mồ côi: Dòng cuối cùng của mọi hộp văn bản không có từ ngắn <= 5 ký tự đứng một mình.
3. **Staged Audit 3 (Logic Audit):**
   - **Audit Storyline Pacing:** Kiểm tra toàn bộ chuỗi slide để đảm bảo nhịp thở trình chiếu (không có quá 2 slide dày đặc dữ liệu đứng liền nhau; luôn có slide nhịp chậm hoặc slide giải pháp thoáng xen kẽ để khán giả tiếp nhận).
   - Kiểm tra Z-order: Xác nhận văn bản và KPI nằm ở tầng cao nhất, không bị che khuất bởi container hoặc ảnh.
   - [pptx_connector_router.py](../scripts/generators/pptx/pptx_connector_router.py): Xác nhận các đường nối tiến trình không cắt đè lên khối chữ.

---

## 3. PHÂN TẦNG LỚP Z-ORDER & CHỐNG CHỒNG ĐÈ HÌNH HỌC

- **Thứ tự Z-Order nghiêm ngặt:** Canvas nền ➔ Bento Card Container ➔ Media/Charts ➔ Text Box/KPI.
- **Khoảng cách an toàn giữa các khối:** Gap >= 0.2 inch (15pt).
- **Kiểm định hình học 2D AABB:** Chữ đè lên hình = 0; Chữ tràn mép viền hình = 0.

---

## 4. HỒ SƠ MẪU FEW-SHOT BASELINES (`examples/`)

Khi nhận yêu cầu, Subskill PPTX đối soát và kế thừa bộ khung bố cục từ các mẫu:
- **Tier A (Hành chính & Dự án công):**
  - [A_PPTX_Tham_Dinh_Tien_Kha_Thi.pptx](../examples/tier_a_hanh_chinh/A_PPTX_Tham_Dinh_Tien_Kha_Thi.pptx): Mẫu slide thẩm định dự án tiền khả thi, thẻ KPI và bảng phân tích rủi ro.
- **Tier B (Doanh nghiệp & Startup Pitch Deck):**
  - [B_PPTX_Pitch_Deck_Goi_Von_Series_A.pptx](../examples/tier_b_doanh_nghiep/B_PPTX_Pitch_Deck_Goi_Von_Series_A.pptx): Mẫu Pitch Deck gọi vốn Series A chuẩn Silicon Valley.
  - [pptx-mau-brand.pptx](../examples/pptx-mau-brand.pptx): File bài trình chiếu chuẩn nhận diện thương hiệu.
- **Tier C (Quốc tế & Điều Hành Cấp Cao IBCS):**
  - [C_PPTX_Board_Deck_Tai_Cau_Truc.pptx](../examples/tier_c_quoc_te/C_PPTX_Board_Deck_Tai_Cau_Truc.pptx): Mẫu Board Deck điều hành cấp cao, biểu đồ phương sai.

---

## 5. CHỐT CHẶN KIỂM TRA THỊ GIÁC (VISUAL INSPECTION TRÊN PDF/PNG)

Sau khi code audit đạt 100/100, Subskill PPTX bắt buộc phối hợp với PowerPoint COM:
1. Xuất toàn bộ bài thuyết trình sang PDF hoặc ảnh PNG trực tiếp qua PowerPoint COM: `Presentation.Export(..., "PNG")`.
2. **Agent trực tiếp mở ảnh slide bằng `view_file` để soi bằng mắt:**
   - Các thẻ Bento Card có cân đối và thẳng hàng theo hệ trục lưới 12 cột không?
   - Độ tương phản giữa chữ và nền có đạt chuẩn WCAG (đọc rõ ràng trong điều kiện ánh sáng phòng họp) không?
   - Biểu đồ và hình minh họa có bị bóp méo tỷ lệ (aspect ratio) không?
   - Nhịp điệu trực quan (Storyline Pacing) khi lướt qua các slide có tạo cảm giác mạch lạc, cuốn hút không?
3. Nếu phát hiện lỗi thị giác, quay lại điều chỉnh script tạo sinh (tinh chỉnh tọa độ left/top/width/height của card).

---

## 6. BẢN ĐỒ ĐIỀU HƯỚNG KỸ THUẬT (PPTX TOOLBOX)

### 6.1. Động Cơ Tạo Sinh (Generators)
- [pptx_grid_layout_engine.py](../scripts/generators/pptx/pptx_grid_layout_engine.py): Chia lưới 12 cột, bố trí thẻ Bento Grid và tính Gap an toàn.
- [pptx_executive_distillation.py](../scripts/generators/pptx/pptx_executive_distillation.py): Thuật toán chưng cất văn bản dài thành Action Title cô đọng.
- [pptx_connector_router.py](../scripts/generators/pptx/pptx_connector_router.py): Định tuyến đường nối thông minh giữa các card.

### 6.2. Thư Viện Brand Kits Độc Bản (11 Presets)
- [preset-formal-navy](../standards/brand_kits/preset-formal-navy/brand_kit.json): Phong cách hành chính - doanh nghiệp trang trọng.
- [preset-modern-blue](../standards/brand_kits/preset-modern-blue/brand_kit.json): Phong cách công nghệ hiện đại.
- [preset-dark-tech](../standards/brand_kits/preset-dark-tech/brand_kit.json): Phong cách công nghệ nền tối.
- [preset-neutral-minimal](../standards/brand_kits/preset-neutral-minimal/brand_kit.json): Phong cách tối giản Thụy Sỹ.
- [preset-luxury-dark-gold](../standards/brand_kits/preset-luxury-dark-gold/brand_kit.json): Phong cách bất động sản / đầu tư xa xỉ.
- [README.md](../standards/brand_kits/README.md): Hướng dẫn nạp và tùy biến Brand Kit.
