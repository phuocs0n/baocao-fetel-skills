# Cú pháp file nội dung `baocao.md`

`baocao.py build` đọc file này và dựng báo cáo trên chính file mẫu `.docx` của Khoa.
Mọi định dạng (font, cỡ chữ, lề, đánh số) do file mẫu quyết định: **chỉ viết nội dung**.

## 1. Phần thông tin (đầu file, giữa hai dòng `---`)

```
---
loai: doan                 # doan | thuchanh | baitap
mon_hoc: Hệ thống nhúng
hoc_ky: 1                  # in ra "HK1"
nam_hoc: 2026-2027
de_tai: Thiết kế hệ thống ...      # thực hành/bài tập: "BÀI 1 – Tên bài" (bỏ trống nếu chỉ 1 bài: tự sinh)
gvhd: TS. Nguyễn Văn A, ThS. Trần Thị B   # luôn có học hàm/học vị viết tắt
lop: 23DTV_CLC1
nhom: 3                    # bỏ trống nếu làm cá nhân -> xóa dòng "Nhóm số"
thoi_gian: 12/2026         # dòng cuối bìa; bỏ trống = tháng hiện tại
ngay_ky: 05/12/2026        # (đồ án) ngày cuối Lời cảm ơn; bỏ trống = hôm nay
ky_ten: Nhóm thực hiện     # (đồ án, tùy chọn) mặc định tự chọn Nhóm/Sinh viên thực hiện
bai_bat_dau: 3             # (thực hành/bài tập) số của BÀI đầu tiên, mặc định 1
thanh_vien:
- Lê Văn C (Trưởng nhóm) | 23200001 | Phần cứng, Báo cáo
- Phạm Thị D | 23200002 | Phần mềm
---
```

Dòng bắt đầu bằng `#` trong phần này là ghi chú.

## 2. Tiêu đề

| Viết | Kết quả |
|---|---|
| `# Giới thiệu đề tài` | `CHƯƠNG 1. GIỚI THIỆU ĐỀ TÀI` (thực hành/bài tập: `BÀI 1. ...`), tự IN HOA, sang trang mới |
| `## Bối cảnh` | `1.1. Bối cảnh` |
| `### Nguyên lý đo` | `2.1.1. Nguyên lý đo` |
| `#### Ý nhỏ` | Tiêu đề cấp 4 (đậm nghiêng, không đánh số). Không có cấp 5. |

**Không** gõ số (`Chương 1`, `1.1.`) vào tiêu đề — script tự đánh và tự bỏ nếu lỡ gõ.

Các tiêu đề cấp 1 đặc biệt (không đánh số, script đặt đúng chỗ):
`# LỜI CẢM ƠN`, `# TÓM TẮT`, `# ABSTRACT` (chỉ khi GV yêu cầu), `# DANH SÁCH CHỮ VIẾT TẮT`
(ba mục này chỉ có ở đồ án), `# TÀI LIỆU THAM KHẢO`, `# PHỤ LỤC`.
`MỤC LỤC`, `DANH SÁCH HÌNH`, `DANH SÁCH BẢNG` do script tự sinh — không viết.

## 3. Đoạn văn và định dạng trong dòng

- Đoạn văn: các dòng liền nhau; cách đoạn bằng một dòng trống. Tự thụt đầu dòng 1 cm, căn đều.
- `**đậm**`, `*nghiêng*`, `m^2^` (chỉ số trên), `V~out~` (chỉ số dưới). Không gạch chân, không tô màu.
- Toán trong dòng: `$V_{out} = 3{,}3\ \mathrm{V}$` (LaTeX).
- Trích dẫn: `[1]`, `[1], [3]`, `[2]–[4]` — số khớp với danh mục tài liệu tham khảo.
- Ghi chú không in ra: `<!-- ... -->`.

## 4. Danh sách

```
- Gạch đầu dòng (in ra dấu –)
  - Cấp 2 (thụt 2 khoảng trắng)
1. Đánh số
a) Đánh chữ
```

## 5. Hình

```
Sơ đồ khối của hệ thống được trình bày ở @fig:sodokhoi.

![Sơ đồ khối tổng quát của hệ thống](hinh/sodokhoi.png){#fig:sodokhoi}
![Dạng sóng ngõ ra đo bằng dao động ký](hinh/dangsong.png){#fig:dangsong width=12cm}
![Cấu trúc khung MQTT [2]](hinh/mqtt.png){#fig:mqtt width=80%}
![Ảnh mạch thực tế](?){#fig:anhmach}
```

- Chú thích tự thành `Hình 3.1: ...`, đặt DƯỚI hình, vào Danh sách hình.
- Đường dẫn tính từ thư mục chứa `baocao.md`. Hỗ trợ PNG/JPG/GIF/BMP/TIFF (SVG phải đổi sang PNG).
- Mặc định rộng tối đa 15 cm; `width=` theo cm hoặc % bề rộng trang.
- `(?)` hoặc file không tồn tại → khung `[Chèn hình tại đây: ...]` (bộ soát lỗi sẽ nhắc).
- Hình lấy từ tài liệu khác: thêm `[n]` cuối chú thích.

## 6. Bảng

```
Thông số chính được liệt kê ở @tbl:thongso.

Bảng: Thông số cảm biến DS18B20 {#tbl:thongso}
| STT | Thông số | Giá trị | Đơn vị |
|---|:---|---|---|
| 1 | Dải đo | −55 đến 125 | °C |
| 2 | Sai số | ±0,5 | °C |
```

- Dòng `Bảng: ...` ngay TRÊN bảng → `Bảng 2.1: ...`, chú thích TRÊN bảng, vào Danh sách bảng.
- Hàng đầu là tiêu đề cột: đậm, nền xám D9D9D9, tự lặp lại khi bảng sang trang.
- Căn: mặc định giữa (như mẫu); `:---` căn trái (dùng cho cột chữ dài), `---:` căn phải.
- Xuống dòng trong ô: `<br>`. Dấu `|` trong ô: viết `\|` (trong `$...$` thì không cần).

## 7. Công thức

```
Điện áp ngõ ra được tính theo công thức @eq:chiaap.

$$ V_{out} = V_{in} \cdot \frac{R_2}{R_1 + R_2} $$ {#eq:chiaap}

trong đó: $V_{in}$ là điện áp vào (V); $R_1$, $R_2$ là điện trở (Ω).
```

- Thành Word Equation thật, căn giữa, số `(2.1)` căn phải.
- Đoạn ngay sau phải bắt đầu bằng `trong đó:` (hoặc `với`) giải thích ký hiệu và đơn vị.
- `@eq:id` in ra `(2.1)` → viết "công thức @eq:id".

## 8. Tham chiếu chéo

`@fig:id` → "Hình 3.1", `@tbl:id` → "Bảng 3.1", `@eq:id` → "(3.1)". Là trường REF của Word nên
tự cập nhật khi thêm/bớt hình. Mỗi hình/bảng phải được nhắc trong văn bản (quy định PHẦN 5).

## 9. Khối mã (thường đặt ở Phụ lục)

````
```c
int main(void) { ... }
```
````

In trong khung một ô, Times New Roman 11, giữ nguyên thụt lề.

## 10. Tài liệu tham khảo (IEEE)

Mỗi tài liệu một dòng, bắt đầu bằng `[n]`, đánh số theo thứ tự trích dẫn lần đầu:

```
# TÀI LIỆU THAM KHẢO
[1] A. Author, B. Author, and C. Author, “Tên bài báo,” *Tên tạp chí*, vol. 17, no. 4, pp. 2347–2376, 2015.
[2] A. Author, *Tên sách*, 3rd ed. Nơi XB: Nhà XB, 2010, pp. 68–73.
[3] Tên tổ chức, “Tên trang,” Tên website. [Online]. Available: https://... [Truy cập: 01/12/2026].
[4] Tên hãng, “Tên datasheet,” Mã tài liệu, 2019.
```

Tên tạp chí/sách in nghiêng bằng `*...*`. Tên tác giả nước ngoài giữ nguyên.

## 11. Phụ lục

```
# PHỤ LỤC
## Mã nguồn chương trình chính        -> "Phụ lục A. Mã nguồn chương trình chính"
## Phụ lục B. Bảng số liệu đầy đủ      -> giữ nguyên
```
