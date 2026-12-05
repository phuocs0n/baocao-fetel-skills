# Hướng dẫn viết báo cáo thực hành / báo cáo bài tập

Hai loại dùng CHUNG file mẫu `Mau_BaoCao_ThucHanh.docx` và CHUNG bố cục. Khác nhau:

| | Thực hành (`loai: thuchanh`) | Bài tập (`loai: baitap`) |
|---|---|---|
| Dòng loại báo cáo trên bìa | BÁO CÁO THỰC HÀNH | BÁO CÁO BÀI TẬP |
| Nhãn trên bìa | BÀI THỰC HÀNH: | BÀI TẬP: |
| Cấp 1 | BÀI 1., BÀI 2., ... | BÀI 1., BÀI 2., ... |

Không có Lời cảm ơn, Tóm tắt, Danh sách chữ viết tắt (mẫu thực hành không có các mục này).

## Mỗi BÀI gồm đúng 8 mục, đúng tên, đúng thứ tự

| Mục | Thực hành (đo đạc, thí nghiệm, mô phỏng) | Bài tập (giải bài, lập trình, mô phỏng tại nhà) |
|---|---|---|
| Mục tiêu | "Sau bài thực hành, sinh viên có thể: ..." 2–4 ý | "Sau bài tập, sinh viên có thể: ..." |
| Cơ sở lý thuyết | Tóm tắt lý thuyết, công thức tính toán cần dùng (đánh số + "trong đó") | Kiến thức/công thức dùng để giải |
| Thiết bị, dụng cụ và phần mềm | Bảng: STT, tên thiết bị/phần mềm, số lượng/phiên bản, ghi chú | Bảng công cụ dùng để giải: phần mềm (MATLAB, Python, LTspice, Packet Tracer...) kèm phiên bản; bài thuần tính tay ghi "Máy tính cầm tay" |
| Trình tự thực hiện | Các bước theo thứ tự (1. 2. 3.), sơ đồ kết nối/mạch đo/lưu đồ | Đề bài (tóm tắt) + các bước giải chi tiết, mã nguồn chính, sơ đồ |
| Kết quả | Bảng số liệu đo THẬT có đơn vị, ảnh chụp, dạng sóng, kết quả mô phỏng | Đáp số, đồ thị, ảnh kết quả chạy chương trình |
| Phân tích và nhận xét | So sánh đo với lý thuyết, tính sai số %, giải thích nguyên nhân | Kiểm chứng đáp số (so tính tay – mô phỏng), nhận xét ý nghĩa |
| Trả lời câu hỏi | Câu hỏi chuẩn bị/cuối bài: **Câu 1.** ... | Các câu hỏi của đề: **Câu 1.** ... |
| Kết luận | Những gì đạt được, rút ra sau bài | Những gì rút ra sau bài tập |

Không có câu hỏi nào thì vẫn giữ mục "Trả lời câu hỏi" và ghi một câu nêu rõ bài không có câu hỏi.

## Văn phong và trung thực
- Tiếng Việt khoa học, khách quan; ngôi "nhóm"/"sinh viên" hoặc câu bị động; không "em", "mình".
- Số thập phân dấu phẩy, có khoảng trắng giữa số và đơn vị (5 V, 1 kHz). Thuật ngữ dịch kèm tiếng
  Anh trong ngoặc lần đầu.
- Barem thực hành dồn 5/10 điểm vào **Kết quả (3,0)** và **Phân tích (2,0)**: số liệu đầy đủ, trung thực,
  có đơn vị; phân tích so với lý thuyết và giải thích sai số cụ thể.
- **Không bịa số đo, ảnh dao động ký, ảnh mạch.** Số liệu phải đến từ người dùng (file đo, ảnh chụp,
  ghi chép) hoặc từ việc chạy chính mã/mô phỏng của họ. Thiếu thì để `[...]` / `![...](?)` và báo lại.
- Kết quả mô phỏng/lập trình: nếu có mã và công cụ chạy được (Python, MATLAB, LTspice...), hãy chạy để
  lấy kết quả và đồ thị thật (PNG, dpi ≥ 200, trục có tên và đơn vị) rồi đưa vào `hinh/`.
- Sai số: $\delta = \frac{|x_{đo} - x_{lt}|}{x_{lt}} \cdot 100\,\%$ — ghi rõ công thức nếu dùng.
- Tài liệu tham khảo phải có thật (giáo trình/hướng dẫn thí nghiệm của môn, datasheet, sách); mỗi tài
  liệu đều được trích dẫn trong bài. Đề cương/hướng dẫn thực hành của môn thường là tài liệu [1].
