# baocao-fetel-skills

Bộ **skill cho Claude Code** để AI viết báo cáo **đúng chuẩn mẫu của Khoa Điện tử - Viễn thông,
Trường ĐH Khoa học Tự nhiên – ĐHQG TP.HCM (fetel@HCMUS)**:

| Lệnh | Báo cáo | Mẫu gốc |
|---|---|---|
| `/doan` | Báo cáo **đồ án môn học**: bìa, lời cảm ơn, tóm tắt, mục lục, danh sách chữ viết tắt/hình/bảng, 5 chương, tài liệu tham khảo IEEE, phụ lục | `Mau_BaoCao_DoAnMonHoc.docx` |
| `/thuchanh` | Báo cáo **thực hành** *hoặc* **bài tập** (người dùng chọn): bìa, mục lục, danh sách hình/bảng, BÀI 1, BÀI 2… mỗi bài 8 mục, tài liệu tham khảo, phụ lục | `Mau_BaoCao_ThucHanh.docx` |

Kết quả: file **Word `.docx` + PDF** và file nội dung `baocao.md` (sửa rồi dựng lại bất cứ lúc nào).

## Vì sao "đúng form"?

AI **không tự định dạng Word**. Skill kèm script `baocao.py` mở **chính file mẫu .docx của Khoa** rồi
đổ nội dung vào, nên mọi thứ giữ nguyên 100%:

- Trang bìa: logo Khoa, khối tên đơn vị, cỡ chữ 13/18, bảng thành viên nền xám, dòng
  "TP. Hồ Chí Minh, tháng/năm" ở cuối trang (Word tự căn để bìa không tràn trang).
- A4, lề 2 – 2 – 2,5 – 2 cm (bìa lề trên 3 cm); Times New Roman 13, giãn dòng 1,5, thụt đầu dòng 1 cm.
- Tiêu đề Heading 1/2/3/4 tự đánh số `CHƯƠNG 1.` / `BÀI 1.`, `1.1.`, `1.1.1.`.
- Số trang: bìa không số, phần đầu i, ii, iii…, phần chính 1, 2, 3….
- Hình (chú thích dưới), bảng (chú thích trên, tiêu đề cột đậm nền xám D9D9D9, lặp khi sang trang),
  công thức là Word Equation thật, đánh số `Hình 2.1`, `Bảng 3.1`, `(2.1)` theo chương; tham chiếu
  chéo là trường REF tự cập nhật.
- Mục lục, Danh sách hình, Danh sách bảng là trường TOC thật; trên Windows có Microsoft Word thì
  script tự cập nhật số trang và xuất PDF.
- Bộ soát lỗi `check` dò theo **danh sách kiểm tra trước khi nộp** của quy định: còn `[ ]`, đoạn hướng
  dẫn xám, sai font/lề/số trang, thiếu/sai thứ tự mục bắt buộc, mục trống, hình/bảng chưa được dẫn
  chiếu, công thức thiếu "trong đó", trích dẫn ↔ danh mục IEEE, chữ viết tắt, GVHD thiếu học vị…

## Cài đặt

Yêu cầu: [Claude Code](https://claude.com/claude-code), Python 3.9+. Khuyến nghị Windows + Microsoft
Word (để tự cập nhật mục lục và xuất PDF).

```powershell
git clone https://github.com/phuocs0n/baocao-fetel-skills.git
cd baocao-fetel-skills
.\install.ps1              # cài cho mọi dự án (~\.claude\skills)
# .\install.ps1 -Project   # hoặc chỉ cho thư mục hiện tại (.\.claude\skills)
```

macOS / Linux: `./install.sh` (hoặc `./install.sh --project`).

Cài tay: chép `skills/doan` và `skills/thuchanh` vào `~/.claude/skills/` rồi
`pip install -r requirements.txt`.

## Sử dụng

Mở Claude Code trong thư mục chứa tài liệu đồ án (mã nguồn, số liệu, ảnh, đề cương…):

```
/doan Thiết kế hệ thống giám sát nhiệt độ không dây dùng ESP32
/thuchanh thuchanh Bài 3 – Mạch khuếch đại dùng op-amp, số liệu đo ở thư mục data/
/thuchanh baitap Bài tập DFT, đề bài ở de_bai.pdf
/thuchanh            (AI sẽ hỏi: báo cáo thực hành hay báo cáo bài tập)
```

AI sẽ: đọc tài liệu → hỏi gọn thông tin bìa còn thiếu (môn, HK, GVHD, lớp, nhóm, thành viên/MSSV) →
tạo `baocao/baocao.md` đúng bố cục → viết nội dung → dựng `.docx` + `.pdf` → soát lỗi và sửa đến khi
sạch → báo những gì bạn còn phải bổ sung (ảnh thật, số liệu đo…).

Muốn sửa sau đó: sửa `baocao/baocao.md` (hoặc nhờ AI sửa) rồi dựng lại:

```powershell
python ~/.claude/skills/doan/scripts/baocao.py build baocao/baocao.md --pdf
python ~/.claude/skills/doan/scripts/baocao.py check baocao/baocao.docx
```

Ảnh thật (ảnh mạch, dao động ký, giao diện) đặt vào `baocao/hinh/` và khai báo
`![Chú thích](hinh/ten.png){#fig:ten}`. Cú pháp đầy đủ: [`skills/doan/reference/cu-phap.md`](skills/doan/reference/cu-phap.md).
Ví dụ hoàn chỉnh: [`examples/`](examples/).

## Cấu trúc repo

```
skills/
  doan/                      skill /doan
    SKILL.md                 quy trình bắt buộc cho AI
    scripts/baocao.py        init | build | check  (dùng chung, giống hệt ở 2 skill)
    templates/Mau_BaoCao_DoAnMonHoc.docx   file mẫu gốc của Khoa
    reference/quy-dinh.md    quy định trình bày (dùng chung)
    reference/cu-phap.md     cú pháp baocao.md (dùng chung)
    reference/huong-dan-viet.md   viết gì trong từng chương
  thuchanh/                  skill /thuchanh (cùng cấu trúc, mẫu Mau_BaoCao_ThucHanh.docx)
examples/                    báo cáo mẫu (nội dung minh họa, tên người hư cấu)
install.ps1 / install.sh     cài vào ~/.claude/skills
```

Mỗi skill tự đủ (cài riêng được). `scripts/baocao.py`, `reference/quy-dinh.md`, `reference/cu-phap.md`
giống hệt nhau ở hai skill: sửa ở `skills/doan` thì chép sang `skills/thuchanh`.

## Lưu ý

- Quy định của Khoa cho phép giảng viên có yêu cầu riêng: nói rõ cho AI, AI sẽ ưu tiên yêu cầu đó.
- AI được dặn **không bịa số liệu, kết quả đo, ảnh hay tài liệu tham khảo**; chỗ thiếu sẽ để `[...]`
  và bộ soát lỗi báo lại. Bạn vẫn phải tự đọc lại nội dung chuyên môn và chính tả trước khi nộp.
- Không có Microsoft Word: `.docx` vẫn đúng mẫu; mở bằng Word chọn **Yes** khi được hỏi cập nhật
  trường (hoặc `Ctrl + A` → `F9`) rồi *Save As PDF*.
- File mẫu `.docx` và quy định trình bày thuộc Khoa Điện tử - Viễn thông, ĐH KHTN – ĐHQG TP.HCM.
