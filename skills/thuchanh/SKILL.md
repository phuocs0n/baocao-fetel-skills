---
name: thuchanh
description: Viết và xuất BÁO CÁO THỰC HÀNH hoặc BÁO CÁO BÀI TẬP (người dùng chọn) dạng Word .docx + PDF, hình thức lấy hoàn toàn từ mẫu Mau_BaoCao_ThucHanh của Khoa Điện tử - Viễn thông, Trường ĐH Khoa học Tự nhiên – ĐHQG TP.HCM (fetel@HCMUS) - trang bìa, mục lục, danh sách hình/bảng, BÀI 1, BÀI 2... mỗi bài đủ 8 mục, tài liệu tham khảo IEEE, phụ lục - dựng trên chính file mẫu Word rồi tự soát lỗi. Dùng khi người dùng gõ /thuchanh hoặc nhờ làm báo cáo thực hành, báo cáo thí nghiệm, báo cáo lab, báo cáo bài tập theo mẫu Khoa ĐT-VT.
argument-hint: "[thuchanh|baitap] [tên bài | thư mục, đề bài, số liệu đo]"
allowed-tools:
  - Bash(python "${CLAUDE_SKILL_DIR}/scripts/baocao.py" *)
  - Bash(python3 "${CLAUDE_SKILL_DIR}/scripts/baocao.py" *)
---

# /thuchanh — Báo cáo thực hành / báo cáo bài tập (mẫu Khoa ĐT-VT, ĐH KHTN – ĐHQG TP.HCM)

Đầu vào của người dùng: $ARGUMENTS

Kết quả là file `.docx` + `.pdf` có hình thức **giống hệt `Mau_BaoCao_ThucHanh.docx`** (bìa, style, lề,
số trang, "BÀI n."), nội dung viết từ đề bài, hướng dẫn thí nghiệm, số liệu, mã nguồn **thật** của người dùng.

**Chỉ được dựng file Word bằng `scripts/baocao.py` của skill này** — script đổ nội dung vào chính file
mẫu của Khoa (`templates/Mau_BaoCao_ThucHanh.docx`). Không dùng skill docx khác, pandoc, tự viết
python-docx hay chỉnh định dạng thủ công. Bạn chỉ viết nội dung vào `baocao.md`.

Tài liệu đi kèm:
- `reference/quy-dinh.md` — quy định trình bày của Khoa (bố cục 4.2, bìa, hình/bảng, IEEE, checklist, barem).
- `reference/cu-phap.md` — cú pháp `baocao.md`.
- `reference/huong-dan-viet.md` — viết gì trong 8 mục của mỗi bài, khác biệt thực hành / bài tập.

## Quy trình (làm đủ, đúng thứ tự)

0. **Chọn loại báo cáo — người dùng quyết định.**
   - $ARGUMENTS có "bài tập", "baitap", "homework", "BT" → `baitap`.
   - $ARGUMENTS có "thực hành", "thuchanh", "thí nghiệm", "lab", "TH" → `thuchanh`.
   - Không rõ → hỏi bằng công cụ hỏi người dùng (AskUserQuestion) với đúng 2 lựa chọn:
     "Báo cáo thực hành" (bìa: BÁO CÁO THỰC HÀNH / BÀI THỰC HÀNH:) và
     "Báo cáo bài tập" (bìa: BÁO CÁO BÀI TẬP / BÀI TẬP:). Không tự đoán.

1. **Đọc tài liệu**: đề bài/hướng dẫn thực hành (PDF, ảnh, docx), file số liệu đo, ảnh chụp mạch/dao
   động ký/màn hình, mã nguồn, file mô phỏng, câu hỏi cuối bài.

2. **Hỏi thông tin còn thiếu — gộp trong MỘT tin nhắn**, chỉ hỏi cái chưa biết: tên môn học; học kỳ,
   năm học; GVHD (học hàm/học vị + họ tên); mã lớp; số nhóm hoặc cá nhân; thành viên (họ tên, MSSV,
   nhiệm vụ, trưởng nhóm); báo cáo gồm những bài nào (số bài, số thứ tự bài đầu tiên, tên từng bài);
   số liệu/ảnh thật đã có. Không bịa họ tên, MSSV, số liệu. Người dùng bảo bỏ qua thì giữ `[...]`.

3. **Tạo khung** (N = số bài; thư mục mặc định `baocao/`, ảnh ở `baocao/hinh/`):
   ```
   python "${CLAUDE_SKILL_DIR}/scripts/baocao.py" init --loai thuchanh --so-bai N -o baocao/baocao.md
   python "${CLAUDE_SKILL_DIR}/scripts/baocao.py" init --loai baitap --so-bai N -o baocao/baocao.md
   ```
   (chọn một dòng theo bước 0; macOS/Linux có thể là `python3`). File đã có thì đọc và sửa tiếp.
   Báo cáo riêng cho bài số k (ví dụ chỉ Bài 3): đặt `bai_bat_dau: 3` để đánh số "BÀI 3.", "Hình 3.1".

4. **Viết nội dung vào `baocao.md`** theo `reference/huong-dan-viet.md` + `reference/cu-phap.md`:
   - Điền phần thông tin bìa; `de_tai` là dòng dưới "BÀI THỰC HÀNH:"/"BÀI TẬP:", dạng
     "BÀI 1 – TÊN BÀI" (nhiều bài: ví dụ "BÀI 1 – BÀI 3: TÊN CHUNG"; chỉ 1 bài thì để trống, tự sinh).
   - Mỗi `# Tên bài` có **đúng 8 mục theo thứ tự**: Mục tiêu · Cơ sở lý thuyết · Thiết bị, dụng cụ và
     phần mềm · Trình tự thực hiện · Kết quả · Phân tích và nhận xét · Trả lời câu hỏi · Kết luận.
     Không thêm, bỏ, đổi tên mục cấp 2 (dùng `###` nếu cần chia nhỏ).
   - Sau các bài: `# TÀI LIỆU THAM KHẢO`, `# PHỤ LỤC` (xóa Phụ lục nếu không có).

5. **Dựng báo cáo:**
   ```
   python "${CLAUDE_SKILL_DIR}/scripts/baocao.py" build baocao/baocao.md --pdf
   ```
   Script điền bìa, đánh số BÀI/mục/hình/bảng/công thức, tạo Mục lục/Danh sách hình/bảng, gọi Word cập
   nhật số trang và căn trang bìa, xuất PDF, rồi tự soát lỗi theo quy định.

6. **Sửa đến khi sạch.** Mọi `✗ LỖI` phải sửa trong `baocao.md` rồi build lại; `⚠ CẢNH BÁO` sửa khi hợp
   lý. Chỉ để lại lỗi phụ thuộc người dùng (thông tin bìa, ảnh/số liệu thật chưa có). Xem lại PDF.

7. **Báo cho người dùng:** đường dẫn `.docx`, `.pdf`, `.md`; loại báo cáo đã dùng; số trang; những gì
   cần bổ sung (ảnh `[Chèn hình tại đây]`, số liệu đo, thông tin bìa) và nơi đặt ảnh; cách sửa: sửa
   `baocao.md` rồi chạy lại lệnh build; nhắc tự kiểm tra chính tả, số liệu trước khi nộp.

## Luật cứng
- Không tự đặt font/cỡ/màu/lề; không gõ "BÀI 1", "1.1." vào tiêu đề; tối đa 4 cấp tiêu đề.
- Không bịa số đo, dạng sóng, ảnh, đáp số chưa kiểm chứng, nguồn tham khảo.
- Mọi hình/bảng được nhắc trong văn bản (`@fig:`/`@tbl:`); mọi bảng số liệu có đơn vị.
- Mọi công thức có `{#eq:...}` và đoạn "trong đó: ..." giải thích ký hiệu + đơn vị ngay sau.
- Mỗi tài liệu tham khảo đều được trích dẫn, đúng IEEE, đánh số theo thứ tự xuất hiện.
- Giảng viên có yêu cầu riêng (người dùng nêu) thì ưu tiên yêu cầu đó.

## Sự cố thường gặp
- `ModuleNotFoundError`: `pip install python-docx latex2mathml` (Windows thêm `pywin32`), rồi chạy lại.
- "Không ghi được ... đang mở trong Word": nhờ người dùng đóng file rồi build lại.
- Máy không có Microsoft Word: `.docx` vẫn đúng mẫu nhưng Mục lục chưa có số trang — mở bằng Word,
  chọn Yes khi được hỏi cập nhật trường (hoặc Ctrl+A → F9), rồi Save As PDF.
