# Thích ứng xlvp cho Muse — bản cài ngày 01/12/2026 (main HEAD `3931677`, sau tag v2.2.0, chưa có tag mới)

Bản này chỉ sửa ở local `~/workspace/custom-skills/xlvp/`, không đẩy lên GitHub `phongsun01/xlvp`.
Bản cũ (v2.2.0 + thích ứng Muse ngày 22/10/2026) được sao lưu nguyên tại `~/workspace/backups/xlvp-v2.2.0-muse-20261201/`.

## Bản mới có gì (upstream 01/12/2026, 3 commit sau v2.2.0)
- `5027d33` — pipeline PDF phân tầng `fast/smart/faithful` + ND30 safeguards (boc-tach-pdf v4: `extract.py`, `fast_extract.py`, `assess_quality.py`, `cleanup_markdown.py`).
- `7105ca3` — thêm chuẩn micro-typography tiếng Việt (`standards/micro_typography_vn.md`) và linter DOCX (`scripts/vietnamese_office_linter.py`, `--mode nd30/corporate`).
- `3931677` — gỡ thư mục `tests/` khỏi git (bản cài Muse vì thế nhẹ hơn).
- Upstream đã đưa vào bản chính các góp ý Muse gửi trước đó: Dual-Track mặc định Track 1 cho văn bản hành chính, rà NĐ 30 trước khi gửi Word (quy tắc 30/11), cấm copy chữ ký/con dấu từ PDF đã ký, chuẩn hóa Unicode NFC, quy tắc cứng bảo toàn bảng/phụ lục ở `nd30-sualoi` (sửa trực tiếp bản copy bằng `python-docx`, không dùng `generate_nd30_editor.js` khi có bảng/phụ lục/nhiều section), frontmatter đổi tên thành `xlvp` và mô tả nhắc tới `/xlvp` + các sub-skill.

## Đã làm ở bản cài Muse này
- Tải main HEAD `3931677` về, thay toàn bộ nội dung skill cũ (giữ lại `skill.yaml` và ghi chú này dưới dạng file mới, vì upstream không có 2 file đó).
- **Gỡ `resources/bin/officecli.exe` (32 MB, Windows x64 duy nhất):** skill còn **3,9 MB** thay vì 36 MB. Cần dùng lại trên Windows thì lấy file từ repo gốc `phongsun01/xlvp` (`resources/bin/officecli.exe`) hoặc cài theo mục 0 trong SKILL.md. Thư mục `references/schemas` (3,3 MB) vẫn giữ vì SKILL.md còn trỏ tới đó.
- Thêm lại mục “Thích ứng cho Muse” vào đầu `SKILL.md` (sau frontmatter), cập nhật ngày 01/12/2026 và phương án Linux đã kiểm chứng.
- Sửa lại 3 link `file:///d:/Antigravity/xlvp/...` trong `SKILL.md` thành đường dẫn tương đối (upstream sửa từ bản gốc nên các link này quay lại dạng cũ).
- Thêm lại ghi chú Muse vào cuối `clean-data-xls/SKILL.md`: lệnh gốc `/cc donxls` thành `/xlvp donxls`.
- Sửa đường dẫn linter trong `standards/micro_typography_vn.md`: `scripts/auditor/vietnamese_office_linter.py` → `scripts/vietnamese_office_linter.py` (đường dẫn đúng trong skill); ghi chú `scripts/auditor/recalc.py` chưa có trong skill nên kiểm tra công thức Excel bằng `openpyxl` thay thế.

## Cách gọi ở Muse
- Gõ text thuần: `/xlvp ...` (không có menu gợi ý slash cho skill tùy chỉnh, giống `/tvpl`, `/luat-su`).
- Ví dụ: `/xlvp donxls <đường_dẫn_file.xlsx>` để làm sạch Excel.

## Môi trường Linux trên máy Muse (đã kiểm chứng ngày 01/12/2026)
- `python-docx` 1.1.0, `openpyxl` 3.1.2, `python-pptx` 1.0.2, PyMuPDF (`fitz`), `pypandoc-binary` (pandoc 3.9), Pillow 10.2.0, LibreOffice + Poppler (`pdftotext`, `pdftoppm`) đều có sẵn. `check_deps.py` của boc-tach-pdf báo đủ core dependencies; chỉ thiếu `opencv-python` (tùy chọn, deskew/denoise tầng 2).
- Lưu ý: `pip install` trên máy này cần thêm `--break-system-packages` (PEP 668); các thư viện trên đã cài bằng cách đó ngày 01/12/2026, nhưng sau mỗi lần máy chủ thay mới có thể phải cài lại — kiểm tra bằng `check_deps.py` trước khi chạy pipeline PDF.
- `fitz` hiện báo `FutureWarning` (API cũ, khuyên dùng `import pymupdf`) nhưng vẫn chạy được; các script trong skill vẫn dùng `import fitz`.

## Giới hạn quan trọng cần nhớ
- `officecli` không chạy được trên Linux; mọi lệnh `officecli ...` trong skill phải dịch sang phương án Python/LibreOffice ở trên. Không được ghi “đã chạy officecli” khi thực ra chưa chạy.
- QA trên Linux: chuyển DOCX sang PDF bằng LibreOffice rồi xem lại bằng mắt; chạy `scripts/vietnamese_office_linter.py <file.docx> --mode nd30` trước khi giao file Word hành chính.
- Quy tắc Dual-Track (bản mới): văn bản hành chính đã rõ loại mặc định Track 1 (NĐ 30), không hỏi lại; chỉ hỏi [1]/[2]/[3] khi tạo tài liệu mới từ đầu hoặc chưa rõ phong cách.
- `nd30-sualoi`: văn bản có bảng dữ liệu, phụ lục hoặc từ 2 section trở lên thì tuyệt đối không dùng `generate_nd30_editor.js`; sửa trực tiếp trên bản copy bằng `python-docx`, giữ nguyên cấu trúc, tô đỏ (`FF0000`) đúng chỗ sửa, chuẩn hóa NFC.
- Không copy chữ ký tay, con dấu đỏ, chữ ký số từ PDF đã ký sang file Word.
