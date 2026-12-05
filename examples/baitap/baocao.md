---
loai: baitap
mon_hoc: Xử lý tín hiệu số
hoc_ky: 2
nam_hoc: 2026-2027
gvhd: ThS. Trần Thị B
lop: 24DTV1
thanh_vien:
- Nguyễn Văn F | 24200010 | Thực hiện toàn bộ
bai_bat_dau: 3
---

# Biến đổi Fourier rời rạc
## Mục tiêu
Sau bài tập, sinh viên có thể:
1. Tính DFT của dãy hữu hạn theo @eq:dft.
2. Vẽ phổ biên độ bằng Python.
## Cơ sở lý thuyết
DFT của dãy $x[n]$ có $N$ điểm được định nghĩa bởi @eq:dft [1].

$$ X[k] = \sum_{n=0}^{N-1} x[n]\, e^{-j 2\pi k n / N} $$ {#eq:dft}

trong đó: $x[n]$ là dãy vào; $X[k]$ là hệ số phổ thứ $k$; $N$ là số điểm.
## Thiết bị, dụng cụ và phần mềm
Các công cụ được liệt kê ở @tbl:cc.

Bảng: Danh sách thiết bị, dụng cụ và phần mềm {#tbl:cc}
| STT | Tên thiết bị / phần mềm | Số lượng / Phiên bản | Ghi chú |
|---|---|---|---|
| 1 | Python + NumPy | 3.13 / 2.1 | Tính toán |
## Trình tự thực hiện
1. Tạo tín hiệu sin 1 kHz.
2. Tính DFT và vẽ đồ thị ở @fig:ds.

![Tín hiệu sin 1 kHz](hinh/dangsong.png){#fig:ds width=80%}
## Kết quả
Kết quả tính được tóm tắt ở @tbl:kq.

Bảng: Kết quả tính DFT {#tbl:kq}
| k | $|X[k]|$ | Ghi chú |
|---|---|---|
| 1 | 250 | Đỉnh phổ |
## Phân tích và nhận xét
Đỉnh phổ đúng tần số 1 kHz như lý thuyết.
## Trả lời câu hỏi
**Câu 1.** Độ phân giải tần số là $f_s/N$.
## Kết luận
Đã tính được DFT và kiểm chứng bằng Python.

# TÀI LIỆU THAM KHẢO
[1] A. V. Oppenheim and R. W. Schafer, *Discrete-Time Signal Processing*, 3rd ed. Upper Saddle River, NJ: Pearson, 2010.
