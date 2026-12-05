---
name: doan
description: Viết và xuất báo cáo ĐỒ ÁN MÔN HỌC (Word .docx + PDF) đúng chuẩn mẫu của Khoa Điện tử - Viễn thông, Trường ĐH Khoa học Tự nhiên – ĐHQG TP.HCM (fetel@HCMUS) - trang bìa, lời cảm ơn, tóm tắt, mục lục, danh sách chữ viết tắt/hình/bảng, 5 chương, tài liệu tham khảo IEEE, phụ lục - dựng trên chính file mẫu Word của Khoa rồi tự soát lỗi theo quy định trình bày. Dùng khi người dùng gõ /doan hoặc nhờ viết, làm, trình bày, sửa báo cáo đồ án môn học / báo cáo đề tài theo mẫu Khoa ĐT-VT.
argument-hint: "[tên đề tài | thư mục hoặc tài liệu của đồ án]"
allowed-tools:
  - Bash(python "${CLAUDE_SKILL_DIR}/scripts/baocao.py" *)
  - Bash(python3 "${CLAUDE_SKILL_DIR}/scripts/baocao.py" *)
---

# /doan — Báo cáo đồ án môn học (mẫu Khoa ĐT-VT, ĐH KHTN – ĐHQG TP.HCM)

Đầu vào của người dùng: $ARGUMENTS

Kết quả phải là file `.docx` + `.pdf` **giống hệt `Mau_BaoCao_DoAnMonHoc.docx` về hình thức**, nội dung
viết từ tài liệu, mã nguồn, số liệu **thật** của người dùng.

**Chỉ được dựng file Word bằng `scripts/baocao.py` của skill này.** Script mở chính file mẫu của Khoa
(`templates/Mau_BaoCao_DoAnMonHoc.docx`) rồi đổ nội dung vào nên trang bìa, style, lề, số trang,
đánh số CHƯƠNG/mục/hình/bảng/công thức đều đúng mẫu. Không dùng skill docx khác, pandoc hay tự viết
python-docx; không chỉnh định dạng thủ công. Bạn chỉ viết nội dung vào `baocao.md`.

Tài liệu đi kèm (đọc khi cần):
- `reference/quy-dinh.md` — quy định trình bày của Khoa (bố cục, bìa, hình/bảng, IEEE, checklist, barem).
- `reference/cu-phap.md` — cú pháp `baocao.md` (tiêu đề, hình, bảng, công thức, tham chiếu, TLTK).
- `reference/huong-dan-viet.md` — viết gì trong từng chương, văn phong, nguyên tắc trung thực.

## Quy trình (làm đủ, đúng thứ tự)

1. **Đọc tài liệu.** Đọc mọi thứ người dùng đưa (đề tài trong $ARGUMENTS, thư mục dự án, mã nguồn,
   số liệu, ảnh, đề cương, slide, báo cáo cũ). Nếu $ARGUMENTS trống và thư mục làm việc không có gì
   liên quan, hỏi đề tài và tài liệu trước khi làm tiếp.

2. **Hỏi thông tin còn thiếu — gộp trong MỘT tin nhắn**, chỉ hỏi cái chưa biết:
   tên môn học; học kỳ, năm học; tên đề tài; GVHD (học hàm/học vị + họ tên); mã lớp; số nhóm (hoặc
   làm cá nhân); thành viên: họ tên, MSSV, nhiệm vụ, ai là trưởng nhóm; kết quả/số liệu/ảnh thật đã có;
   yêu cầu riêng của giảng viên (độ dài, Abstract...). Không bịa họ tên, MSSV, số liệu. Người dùng
   bảo bỏ qua thì giữ nguyên `[...]` và nhắc lại ở bước 7.

3. **Tạo khung đúng bố cục mẫu** (thư mục mặc định `baocao/` trong thư mục làm việc, ảnh để ở `baocao/hinh/`):
   ```
   python "${CLAUDE_SKILL_DIR}/scripts/baocao.py" init --loai doan -o baocao/baocao.md
   ```
   (Windows dùng `python`, macOS/Linux có thể là `python3`.) File đã tồn tại thì đọc và sửa tiếp, không tạo lại.

4. **Viết nội dung vào `baocao.md`** theo `reference/huong-dan-viet.md` và `reference/cu-phap.md`:
   - Điền phần thông tin trang bìa ở đầu file.
   - Giữ bố cục: LỜI CẢM ƠN → TÓM TẮT → DANH SÁCH CHỮ VIẾT TẮT → Chương 1 → … → Chương 5 →
     TÀI LIỆU THAM KHẢO → PHỤ LỤC (xóa mục Phụ lục nếu không có).
   - Chương 1 đúng 6 mục: Bối cảnh, Lý do chọn đề tài, Mục tiêu đề tài, Đối tượng và phạm vi thực hiện,
     Phương pháp thực hiện, Bố cục báo cáo. Chương cuối đúng 3 mục: Kết luận, Hạn chế, Hướng phát triển.
   - Chương 2–4 đổi tên mục/tách/gộp theo đề tài nhưng phải đủ: lý thuyết liên quan – thiết kế/thực
     hiện (có Phân công công việc nếu làm nhóm) – kết quả và đánh giá so với mục tiêu.
   - Xóa hết ghi chú `<!-- -->` hướng dẫn khi đã viết xong mục đó (không bắt buộc, script tự bỏ qua).

5. **Dựng báo cáo:**
   ```
   python "${CLAUDE_SKILL_DIR}/scripts/baocao.py" build baocao/baocao.md --pdf
   ```
   Script điền bìa, đánh số, tạo Mục lục/Danh sách hình/bảng, gọi Microsoft Word cập nhật số trang và
   căn trang bìa, xuất PDF, rồi tự chạy bộ soát lỗi theo PHẦN 8 của quy định.

6. **Sửa đến khi sạch.** Mọi dòng `✗ LỖI` phải sửa trong `baocao.md` rồi build lại; `⚠ CẢNH BÁO` sửa
   khi hợp lý. Chỉ được để lại lỗi phụ thuộc người dùng (thông tin bìa chưa cung cấp, ảnh/số liệu thật
   chưa có). Sau đó mở PDF (đọc vài trang bằng công cụ đọc file nếu có) để chắc hình rõ, không trang trắng thừa.

7. **Báo cho người dùng:** đường dẫn `.docx`, `.pdf`, `.md`; số trang; những gì họ phải bổ sung (ảnh
   `[Chèn hình tại đây]`, số liệu, thông tin bìa) và nơi đặt ảnh; cách sửa: sửa `baocao.md` rồi chạy
   lại lệnh build; nhắc tự kiểm tra chính tả và nội dung chuyên môn trước khi nộp.

## Luật cứng
- Không tự đặt font/cỡ/màu/lề; không gõ "CHƯƠNG 1", "1.1." vào tiêu đề; tối đa 4 cấp tiêu đề.
- Không bịa số liệu, kết quả đo, ảnh, nguồn tham khảo. Thiếu thì để chỗ trống và báo.
- Mọi hình/bảng được nhắc trong văn bản (`@fig:`/`@tbl:`) trước khi xuất hiện; hình/bảng lấy từ
  nguồn ngoài ghi `[n]` cuối chú thích.
- Mọi công thức có `{#eq:...}` và đoạn "trong đó: ..." giải thích ký hiệu + đơn vị ngay sau.
- Thuật ngữ dịch kèm tiếng Anh lần đầu; chữ viết tắt định nghĩa lần đầu và có trong danh sách.
- Mỗi tài liệu tham khảo đều được trích dẫn, đánh số theo thứ tự xuất hiện, đúng IEEE.
- Giảng viên có yêu cầu riêng (người dùng nêu) thì ưu tiên yêu cầu đó.

## Sự cố thường gặp
- `ModuleNotFoundError`: `pip install python-docx latex2mathml` (Windows thêm `pywin32`), rồi chạy lại.
- "Không ghi được ... đang mở trong Word": nhờ người dùng đóng file rồi build lại.
- Máy không có Microsoft Word: file `.docx` vẫn đúng mẫu nhưng Mục lục chưa có số trang — người dùng mở
  bằng Word, chọn Yes khi được hỏi cập nhật trường (hoặc Ctrl+A → F9), rồi Save As PDF.
- Trang bìa tràn sang trang 2: rút gọn tên đề tài hoặc nhiệm vụ thành viên.
